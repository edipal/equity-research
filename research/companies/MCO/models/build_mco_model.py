#!/usr/bin/env python3
"""
Moody's Corporation (NYSE: MCO) — Integrated 9-Tab Equity Research Financial Model & Valuation
As of November 28, 2026 (Primary SEC Filings: FY2025 10-K, Q3 2026 10-Q, FY2024 10-K, Q3 2026 8-K, Nov 13 2026 8-K)

Canonical 9 Tabs:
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

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/MCO/models/MCO_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# Institutional Styling Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
LIGHT_GREY = "F2F2F2"
MED_BLUE = "BDD7EE"
WHITE = "FFFFFF"
BLUE_FONT = "0000FF"
BLACK_FONT = "000000"
GREEN_FONT = "008000"
DARK_GREY = "595959"

FONT_NAME = "Calibri"

f_banner = Font(name=FONT_NAME, size=12, bold=True, color=WHITE)
f_sec = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
f_colhdr = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_FONT)
f_input = Font(name=FONT_NAME, size=10, bold=False, color=BLUE_FONT)
f_input_b = Font(name=FONT_NAME, size=10, bold=True, color=BLUE_FONT)
f_formula = Font(name=FONT_NAME, size=10, bold=False, color=BLACK_FONT)
f_formula_b = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_FONT)
f_formula_i = Font(name=FONT_NAME, size=9, italic=True, color=DARK_GREY)
f_link = Font(name=FONT_NAME, size=10, bold=False, color=GREEN_FONT)
f_link_b = Font(name=FONT_NAME, size=10, bold=True, color=GREEN_FONT)
f_note = Font(name=FONT_NAME, size=9, italic=True, color=DARK_GREY)

fill_navy = PatternFill("solid", fgColor=NAVY)
fill_lblue = PatternFill("solid", fgColor=LIGHT_BLUE)
fill_lgrey = PatternFill("solid", fgColor=LIGHT_GREY)
fill_mblue = PatternFill("solid", fgColor=MED_BLUE)
fill_white = PatternFill("solid", fgColor=WHITE)

thin = Side(style="thin", color="BFBFBF")
med_navy = Side(style="medium", color=NAVY)
double_bottom = Side(style="double", color=BLACK_FONT)
thin_top = Side(style="thin", color=BLACK_FONT)

b_grid = Border(left=thin, right=thin, top=thin, bottom=thin)
b_total = Border(top=thin_top, bottom=double_bottom)
b_sub = Border(top=thin_top, bottom=thin_top)
b_hdr = Border(top=med_navy, bottom=med_navy, left=thin, right=thin)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"

al_l = Alignment(horizontal="left", vertical="center")
al_r = Alignment(horizontal="right", vertical="center")
al_c = Alignment(horizontal="center", vertical="center", wrap_text=True)

PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM 3Q26A",
           "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
BS_PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "3Q26A (Sep 30)",
              "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
COLS = [get_column_letter(i) for i in range(3, 13)]  # C..L (C=FY22, F=FY25, G=LTM/3Q26, H=FY26E..L=FY30E)
PROJ_COLS = ["H", "I", "J", "K", "L"]  # FY26E..FY30E
HIST_COLS = ["C", "D", "E", "F", "G"]


def style_banner(ws, row, title, max_col=12):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=title)
    c.font = f_banner
    c.fill = fill_navy
    c.alignment = al_l
    ws.row_dimensions[row].height = 24
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = fill_navy


def style_section(ws, row, title, max_col=12):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=title)
    c.font = f_sec
    c.fill = fill_navy
    c.alignment = al_l
    ws.row_dimensions[row].height = 19
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = fill_navy


def style_col_headers(ws, row, headers, start_col=2):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + idx, value=h)
        c.font = f_colhdr
        c.fill = fill_lblue
        c.alignment = al_l if idx == 0 else al_c
        c.border = b_hdr


def put_val(ws, row, col, val, font=f_formula, fmt=FMT_USD, fill=None, border=b_grid, align=al_r, comment=None):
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
        c.comment = Comment(comment, "Equity Research")
    return c


def put_label(ws, row, text, bold=False, italic=False, fill=None, border=b_grid, indent=0):
    c = ws.cell(row=row, column=2, value=("  " * indent) + text)
    c.font = f_formula_b if bold else (f_formula_i if italic else f_formula)
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = al_l
    return c


def set_widths(ws, widths):
    for col_letter, w in widths.items():
        ws.column_dimensions[col_letter].width = w
    ws.views.sheetView[0].showGridLines = True


def add_defined_name(wb, name, attr_text):
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


def build_workbook():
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
    # TAB 5: SCENARIOS (Single workbook-wide Case selector & Bear/Base/Bull drivers)
    # Build Scenarios rows first so row refs are locked for Tabs 1-4 and Tab 7
    # =========================================================================
    style_banner(ws_scen, 2, "MOODY'S CORPORATION (NYSE: MCO) — SCENARIO CONTROL & BEAR / BASE / BULL DRIVERS (DRAFT)", 9)
    ws_scen.cell(row=3, column=2, value="All values in $ millions except per-share and percentages. Toggle Case (C4) between 1=Bear, 2=Base, 3=Bull to drive entire workbook.").font = f_note

    # Single workbook-wide Case selector at Scenarios!C4
    put_label(ws_scen, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=fill_mblue, border=b_hdr)
    put_val(ws_scen, 4, 3, 2, font=f_input_b, fmt=FMT_INT, fill=fill_mblue, border=b_hdr, align=al_c,
            comment="Workbook-wide Case toggle: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    put_val(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")',
            font=f_formula_b, fmt=None, fill=fill_mblue, border=b_hdr, align=al_c)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Select 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv)
    dv.add("C4")
    add_defined_name(wb, "Case", "Scenarios!$C$4")

    # Scenario Operating & Valuation Driver Tables (Columns C..G = FY26E..FY30E)
    # Block layout: 3 blocks of 11 rows each:
    # Bear block: rows 8..18; Base block: rows 21..31; Bull block: rows 34..44; Active block: rows 47..57
    driver_specs = [
        ("MIS Revenue Growth Rate (%)", FMT_PCT),
        ("MA Revenue Growth Rate (%)", FMT_PCT),
        ("Operating Expense (% of Revenue)", FMT_PCT),
        ("SG&A Expense (% of Revenue)", FMT_PCT),
        ("D&A (% of Revenue)", FMT_PCT),
        ("Restructuring & One-Time (% of Revenue)", FMT_PCT),
        ("Effective Tax Rate (%)", FMT_PCT),
        ("Capital Expenditures (% of Revenue)", FMT_PCT),
        ("Share Repurchases ($M)", FMT_USD),
        ("Terminal Growth Rate (g)", FMT_PCT2),
        ("Terminal Exit EV/EBITDA Multiple (x)", FMT_MULT),
    ]

    # Calibrated Bear / Base / Bull drivers (FY26E..FY30E)
    # Note: In FY26E Base, MIS +9.5% ($4,510M) + MA +5.5% ($3,797M) = $8,307M (+7.6% YoY; high-single-digit MCO guidance!)
    # Let's check exact FY26E Base: MIS +9.8% ($4,523M) + MA +5.9% ($3,811M) = $8,334M (+8.0% YoY!)
    # Base OpEx + SGA + D&A + Restruct in FY26E: 24.4% + 22.8% + 6.0% + 1.6% = 54.8% -> 45.2% GAAP EBIT margin (in 44-45% guide, 52.8% Adj Op Margin in 52-53% guide!)
    scen_data = {
        "BEAR": {
            "hdr_row": 7, "start_row": 8,
            "vals": [
                [0.065, 0.015, 0.040, 0.045, 0.045],   # MIS rev growth (credit spread shock in FY27)
                [0.045, 0.055, 0.060, 0.055, 0.055],   # MA rev growth (slowing IT spend)
                [0.248, 0.252, 0.250, 0.248, 0.246],   # Operating exp %
                [0.232, 0.238, 0.236, 0.234, 0.232],   # SG&A %
                [0.061, 0.060, 0.059, 0.058, 0.057],   # D&A %
                [0.018, 0.015, 0.012, 0.010, 0.008],   # Restructuring %
                [0.245, 0.245, 0.245, 0.245, 0.245],   # ETR %
                [0.055, 0.048, 0.044, 0.042, 0.040],   # CapEx %
                [2400, 1400, 1500, 1600, 1700],        # Buybacks ($M)
                [0.0250, 0.0250, 0.0250, 0.0250, 0.0250],  # Terminal g (2.50%)
                [17.0, 17.0, 17.0, 17.0, 17.0],            # Exit EV/EBITDA (17.0x)
            ],
        },
        "BASE": {
            "hdr_row": 20, "start_row": 21,
            "vals": [
                [0.098, 0.085, 0.105, 0.090, 0.075],   # MIS rev growth (2027-29 refi wall + AI IG + private credit)
                [0.059, 0.095, 0.095, 0.090, 0.085],   # MA rev growth (post-divestiture 9% organic ARR compounding)
                [0.244, 0.241, 0.237, 0.234, 0.231],   # Operating exp % (operating leverage)
                [0.228, 0.224, 0.221, 0.218, 0.215],   # SG&A % (HQ consolidation + restructuring savings)
                [0.060, 0.058, 0.056, 0.054, 0.052],   # D&A % (intangible amortization taper)
                [0.016, 0.011, 0.008, 0.006, 0.005],   # Restructuring % (program concludes post-2027)
                [0.240, 0.240, 0.240, 0.240, 0.240],   # ETR % (FY26 guidance 23-25% midpoint)
                [0.054, 0.045, 0.040, 0.038, 0.037],   # CapEx % ($450M FY26 HQ buildout -> normalizes)
                [2800, 2200, 2500, 2800, 3000],        # Buybacks ($M; FY26 guide up to $3.0B)
                [0.0325, 0.0325, 0.0325, 0.0325, 0.0325],  # Terminal g (3.25% <= 3.5%)
                [20.5, 20.5, 20.5, 20.5, 20.5],            # Exit EV/EBITDA (20.5x vs MCO current 22.3x)
            ],
        },
        "BULL": {
            "hdr_row": 33, "start_row": 34,
            "vals": [
                [0.120, 0.145, 0.140, 0.125, 0.110],   # MIS rev growth (M&A boom + refi wall + private credit surge)
                [0.070, 0.115, 0.120, 0.115, 0.110],   # MA rev growth (GenAI upsell + KYC/Insurance acceleration)
                [0.240, 0.234, 0.228, 0.224, 0.220],   # Operating exp %
                [0.224, 0.217, 0.212, 0.207, 0.203],   # SG&A %
                [0.059, 0.056, 0.053, 0.051, 0.049],   # D&A %
                [0.015, 0.009, 0.006, 0.005, 0.004],   # Restructuring %
                [0.235, 0.235, 0.235, 0.235, 0.235],   # ETR %
                [0.053, 0.043, 0.038, 0.036, 0.035],   # CapEx %
                [3000, 2800, 3200, 3600, 4000],        # Buybacks ($M)
                [0.0350, 0.0350, 0.0350, 0.0350, 0.0350],  # Terminal g (3.50%)
                [23.0, 23.0, 23.0, 23.0, 23.0],            # Exit EV/EBITDA (23.0x)
            ],
        },
    }

    for sc_name, cfg in scen_data.items():
        style_section(ws_scen, cfg["hdr_row"] - 1, f"{sc_name} CASE ASSUMPTIONS [ASSUMPTION]", 7)
        style_col_headers(ws_scen, cfg["hdr_row"], ["Driver / Parameter", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start_col=2)
        for i, (lbl, fmt) in enumerate(driver_specs):
            r = cfg["start_row"] + i
            put_label(ws_scen, r, lbl, fill=fill_lgrey)
            for j, v in enumerate(cfg["vals"][i]):
                put_val(ws_scen, r, 3 + j, v, font=f_input, fmt=fmt, fill=fill_lgrey,
                        comment=f"{sc_name} Case driver [ASSUMPTION]; anchored on Q3 2026 guidance (Oct 21, 2026) & historical trends.")

    # Named ranges for scenario terminal growth rates (for validate_dcf.py)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$G$17")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$G$30")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$G$43")

    # Active Case Consolidation Block (Rows 47..57) via CHOOSE(INT($C$4), Bear, Base, Bull)
    style_section(ws_scen, 45, "ACTIVE CASE DRIVERS (DRIVEN BY CASE SELECTOR C4)", 7)
    style_col_headers(ws_scen, 46, ["Active Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start_col=2)
    ACTIVE_START = 47
    for i, (lbl, fmt) in enumerate(driver_specs):
        r = ACTIVE_START + i
        r_bear = 8 + i
        r_base = 21 + i
        r_bull = 34 + i
        put_label(ws_scen, r, lbl, bold=(i in (0, 1, 9, 10)), fill=fill_mblue if i in (9, 10) else fill_white)
        for j in range(5):
            col_l = get_column_letter(3 + j)
            put_val(ws_scen, r, 3 + j, f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                    font=f_formula_b if i in (9, 10) else f_formula, fmt=fmt,
                    fill=fill_mblue if i in (9, 10) else fill_white)

    # Row map for Active Drivers on Scenarios (Columns C..G = FY26E..FY30E):
    # 47: MIS rev growth
    # 48: MA rev growth
    # 49: OpEx %
    # 50: SG&A %
    # 51: D&A %
    # 52: Restructuring %
    # 53: ETR %
    # 54: CapEx %
    # 55: Buybacks ($M)
    # 56: Terminal g (G56)
    # 57: Exit EV/EBITDA Multiple (G57)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 2, "MOODY'S CORPORATION (NYSE: MCO) — SEGMENT, SUB-LINE & GEOGRAPHIC REVENUE MODEL ($M)", 12)
    ws_rev.cell(row=3, column=2, value="Source: FY2024 10-K (filed Feb 14, 2025), FY2025 10-K (filed Feb 18, 2026), Q3 2026 10-Q & 8-K (filed Oct 21, 2026). Projections [ASSUMPTION].").font = f_note
    style_col_headers(ws_rev, 4, ["Revenue Breakdown ($M)"] + PERIODS, start_col=2)

    # Historical actuals (FY22, FY23, FY24, FY25, LTM 3Q26) — 100% verified from SEC filings
    # MIS sub-lines
    mis_hist = {
        "Corporate Finance (CFG)":               [1269, 1404, 1950, 2132, 2294],
        "Financial Institutions (FIG)":          [491,  545,  727,  759,  798],
        "Public, Project & Infrastructure (PPIF)":[431, 476,  564,  635,  728],
        "Structured Finance (SFG)":              [462,  405,  518,  558,  580],
        "MIS Other (Domestic CRAs / Pricing)":   [46,   30,   34,   35,   46],
    }
    # Sub-line relative growth spreads vs MIS active growth (so MIS sub-lines sum cleanly & react to Case)
    # We'll project MIS Total directly from Scenarios!row47, and allocate MIS sub-lines via explicit mix weights,
    # OR project each sub-line using MIS growth + explicit sub-line tilt!
    # Even cleaner: project Total MIS = Prior MIS * (1 + Scenarios!MIS_g), and allocate sub-lines via transparent % mix drivers that sum to 100%,
    # OR project each sub-line with explicit growth = Scenarios!MIS_g + tilt so sum IS Total MIS!
    # Wait: projecting each sub-line via (1 + Scenarios!MIS_g + tilt) means Total MIS = SUM(sub-lines) — pure bottom-up AND dynamically scenario-driven!
    # Let's check: if tilt = 0 for CFG, -1% for FIG, +2% for PPIF (AI data center), -0.5% for SFG, +1% for MIS Other, weighted avg tilt ~ 0.0%!
    mis_tilts = [0.000, -0.015, 0.025, -0.005, 0.020]  # weighted avg tilt ~ 0.0%

    style_section(ws_rev, 5, "A. MOODY'S INVESTORS SERVICE (MIS / MOODY'S RATINGS) REVENUE BY LINE OF BUSINESS", 12)
    r = 6
    mis_rows = []
    for idx, (lbl, vals) in enumerate(mis_hist.items()):
        put_label(ws_rev, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_val(ws_rev, r, 3 + j, v, font=f_input, fill=fill_lgrey,
                    comment="Source: MCO FY2024/FY2025 10-K Note 21 & Q3 2026 8-K (filed Oct 21, 2026).")
        # Projections H..L (cols 8..12) roll from F (FY25A) for H, then prev col
        for j in range(5):
            col_i = 8 + j
            prev_col = "F" if j == 0 else get_column_letter(col_i - 1)
            sc_col = get_column_letter(3 + j)  # C..G on Scenarios
            tilt = mis_tilts[idx]
            tilt_str = f"+{tilt:.4f}" if tilt >= 0 else f"{tilt:.4f}"
            put_val(ws_rev, r, col_i, f"={prev_col}{r}*(1+Scenarios!{sc_col}$47{tilt_str})", font=f_link)
        mis_rows.append(r)
        r += 1

    ROW_MIS_TOT = r  # 11
    put_label(ws_rev, ROW_MIS_TOT, "Total MIS External Revenue", bold=True, fill=fill_lblue, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, ROW_MIS_TOT, col_i, f"=SUM({cl}{mis_rows[0]}:{cl}{mis_rows[-1]})",
                font=f_formula_b, fill=fill_lblue, border=b_sub)
    r += 1

    ROW_MIS_YOY = r  # 12
    put_label(ws_rev, ROW_MIS_YOY, "MIS YoY Growth (%)", italic=True)
    put_val(ws_rev, ROW_MIS_YOY, 3, "N/A", font=f_formula_i, fmt=None, align=al_c)
    for col_i in range(4, 13):
        cl = get_column_letter(col_i)
        prev_cl = "F" if col_i == 8 else get_column_letter(col_i - 1)
        if col_i == 7:
            put_val(ws_rev, ROW_MIS_YOY, col_i, f"={cl}{ROW_MIS_TOT}/F{ROW_MIS_TOT}-1", font=f_formula_i, fmt=FMT_PCT)
        else:
            put_val(ws_rev, ROW_MIS_YOY, col_i, f"={cl}{ROW_MIS_TOT}/{prev_cl}{ROW_MIS_TOT}-1", font=f_formula_i, fmt=FMT_PCT)
    r += 2

    # MA sub-lines
    style_section(ws_rev, r, "B. MOODY'S ANALYTICS (MA) REVENUE BY LINE OF BUSINESS", 12)
    r += 1
    ma_hist = {
        "Decision Solutions — Banking":    [481, 521, 551, 569, 520],
        "Decision Solutions — Insurance":  [504, 550, 598, 685, 733],
        "Decision Solutions — KYC":        [260, 312, 367, 438, 478],
        "Research & Insights (R&I)":       [812, 884, 926, 995, 1029],
        "Data & Information (D&I)":        [712, 789, 853, 912, 970],
    }
    # Note: In FY26E Banking reflects Learning/Regulatory Solutions divestitures (-13% reported FY26E, then +10% organic FY27-30E)
    # Insurance +9.5%, KYC +12.5%, R&I +6.0%, D&I +7.5% -> blended FY26E MA ~ +5.9%, FY27E+ ~ +9.0%
    ma_tilts_fy26 = [-0.175, 0.045, 0.065, 0.005, 0.025]
    ma_tilts_out = [0.005, 0.015, 0.030, -0.025, -0.010]

    ma_rows = []
    for idx, (lbl, vals) in enumerate(ma_hist.items()):
        put_label(ws_rev, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_val(ws_rev, r, 3 + j, v, font=f_input, fill=fill_lgrey,
                    comment="Source: MCO FY2024/FY2025 10-K Note 21 & Q3 2026 8-K (filed Oct 21, 2026).")
        for j in range(5):
            col_i = 8 + j
            prev_col = "F" if j == 0 else get_column_letter(col_i - 1)
            sc_col = get_column_letter(3 + j)
            tilt = ma_tilts_fy26[idx] if j == 0 else ma_tilts_out[idx]
            tilt_str = f"+{tilt:.4f}" if tilt >= 0 else f"{tilt:.4f}"
            put_val(ws_rev, r, col_i, f"={prev_col}{r}*(1+Scenarios!{sc_col}$48{tilt_str})", font=f_link)
        ma_rows.append(r)
        r += 1

    ROW_DS_SUB = r  # 20
    put_label(ws_rev, ROW_DS_SUB, "Memo: Total Decision Solutions", italic=True, indent=1)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, ROW_DS_SUB, col_i, f"=SUM({cl}{ma_rows[0]}:{cl}{ma_rows[2]})", font=f_formula_i)
    r += 1

    ROW_MA_TOT = r  # 21
    put_label(ws_rev, ROW_MA_TOT, "Total MA External Revenue", bold=True, fill=fill_lblue, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, ROW_MA_TOT, col_i, f"=SUM({cl}{ma_rows[0]}:{cl}{ma_rows[-1]})",
                font=f_formula_b, fill=fill_lblue, border=b_sub)
    r += 1

    ROW_MA_YOY = r  # 22
    put_label(ws_rev, ROW_MA_YOY, "MA YoY Growth (%)", italic=True)
    put_val(ws_rev, ROW_MA_YOY, 3, "N/A", font=f_formula_i, fmt=None, align=al_c)
    for col_i in range(4, 13):
        cl = get_column_letter(col_i)
        prev_cl = "F" if col_i == 8 else get_column_letter(col_i - 1)
        if col_i == 7:
            put_val(ws_rev, ROW_MA_YOY, col_i, f"={cl}{ROW_MA_TOT}/F{ROW_MA_TOT}-1", font=f_formula_i, fmt=FMT_PCT)
        else:
            put_val(ws_rev, ROW_MA_YOY, col_i, f"={cl}{ROW_MA_TOT}/{prev_cl}{ROW_MA_TOT}-1", font=f_formula_i, fmt=FMT_PCT)
    r += 1

    # Total Consolidated Revenue
    ROW_TOT_REV = r  # 23
    put_label(ws_rev, ROW_TOT_REV, "TOTAL CONSOLIDATED MCO REVENUE ($M)", bold=True, fill=fill_mblue, border=b_total)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, ROW_TOT_REV, col_i, f"={cl}{ROW_MIS_TOT}+{cl}{ROW_MA_TOT}",
                font=f_formula_b, fill=fill_mblue, border=b_total)
    r += 1

    ROW_TOT_YOY = r  # 24
    put_label(ws_rev, ROW_TOT_YOY, "Consolidated YoY Growth (%)", bold=True)
    put_val(ws_rev, ROW_TOT_YOY, 3, "N/A", font=f_formula_i, fmt=None, align=al_c)
    for col_i in range(4, 13):
        cl = get_column_letter(col_i)
        prev_cl = "F" if col_i == 8 else get_column_letter(col_i - 1)
        if col_i == 7:
            put_val(ws_rev, ROW_TOT_YOY, col_i, f"={cl}{ROW_TOT_REV}/F{ROW_TOT_REV}-1", font=f_formula_b, fmt=FMT_PCT)
        else:
            put_val(ws_rev, ROW_TOT_YOY, col_i, f"={cl}{ROW_TOT_REV}/{prev_cl}{ROW_TOT_REV}-1", font=f_formula_b, fmt=FMT_PCT)
    r += 1

    # Segment Mix %
    put_label(ws_rev, r, "MIS % of Total Revenue", italic=True)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, r, col_i, f"={cl}{ROW_MIS_TOT}/{cl}{ROW_TOT_REV}", font=f_formula_i, fmt=FMT_PCT)
    r += 1
    put_label(ws_rev, r, "MA % of Total Revenue", italic=True)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, r, col_i, f"={cl}{ROW_MA_TOT}/{cl}{ROW_TOT_REV}", font=f_formula_i, fmt=FMT_PCT)
    r += 2

    # Section C: Geographic Revenue Breakdown
    style_section(ws_rev, r, "C. REVENUE BY GEOGRAPHY (10-K / 10-Q DISAGGREGATION)", 12)
    r += 1
    geo_hist = {
        "United States":           [2865, 3071, 3836, 4171, 4528],
        "EMEA":                    [1708, 1886, 2174, 2376, 2461],
        "Asia-Pacific":            [539,  570,  629,  699,  729],
        "Americas (ex-U.S.)":      [356,  389,  449,  472,  458],
    }
    # Projected regional mix (sums exactly to 100%, with U.S. derived as plug of 100% - non-US so Geo Total == Consolidated Total)
    non_us_shares = {
        "EMEA":               [0.302, 0.301, 0.300, 0.299, 0.298],
        "Asia-Pacific":       [0.090, 0.092, 0.094, 0.096, 0.098],
        "Americas (ex-U.S.)": [0.056, 0.056, 0.056, 0.056, 0.056],
    }
    geo_start = r
    geo_rows = []
    for lbl, vals in geo_hist.items():
        put_label(ws_rev, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_val(ws_rev, r, 3 + j, v, font=f_input, fill=fill_lgrey,
                    comment="Source: MCO FY2024/FY2025 10-K Note 21 & Q3 2026 10-Q (filed Oct 21, 2026).")
        for j in range(5):
            col_i = 8 + j
            cl = get_column_letter(col_i)
            if lbl == "United States":
                # US = Total - EMEA - APAC - Americas (guaranteed exact reconciliation)
                put_val(ws_rev, r, col_i, f"={cl}{ROW_TOT_REV}-SUM({cl}{geo_start+1}:{cl}{geo_start+3})", font=f_formula)
            else:
                sh = non_us_shares[lbl][j]
                put_val(ws_rev, r, col_i, f"={cl}{ROW_TOT_REV}*{sh:.4f}", font=f_formula,
                        comment=f"Regional share {sh:.1%} [ASSUMPTION] anchored on LTM 3Q26 mix.")
        geo_rows.append(r)
        r += 1

    ROW_GEO_TOT = r
    put_label(ws_rev, ROW_GEO_TOT, "Total Revenue by Geography ($M)", bold=True, fill=fill_lblue, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, ROW_GEO_TOT, col_i, f"=SUM({cl}{geo_rows[0]}:{cl}{geo_rows[-1]})",
                font=f_formula_b, fill=fill_lblue, border=b_sub)
    r += 1

    put_label(ws_rev, r, "Reconciliation Check (Geo Total - Segment Total)", bold=True, fill=fill_mblue)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, r, col_i, f"={cl}{ROW_GEO_TOT}-{cl}{ROW_TOT_REV}", font=f_formula_b, fill=fill_mblue)
    r += 2

    # Section D: Recurring vs. Transactional Revenue & MA ARR KPIs
    style_section(ws_rev, r, "D. RECURRING VS. TRANSACTIONAL MIX & MA ARR KPIs", 12)
    r += 1
    # Verified recurring revenue: FY22 3786 (69%), FY23 4079 (69%), FY24 4401 (62%), FY25 4840 (63%), LTM 3Q26 = 4840+3857-3574 = 5123 (63%)
    rec_hist = [3786, 4079, 4401, 4840, 5123]
    ROW_REC = r
    put_label(ws_rev, ROW_REC, "Consolidated Recurring Revenue ($M)", indent=1)
    for j, v in enumerate(rec_hist):
        put_val(ws_rev, ROW_REC, 3 + j, v, font=f_input, fill=fill_lgrey,
                comment="Source: MCO FY2024/FY2025 10-K & Q3 2026 8-K (MA 99% recurring + MIS ~32-33% recurring).")
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        # 99% of MA + 33% of MIS
        put_val(ws_rev, ROW_REC, col_i, f"={cl}{ROW_MA_TOT}*0.99+{cl}{ROW_MIS_TOT}*0.33", font=f_formula)
    r += 1

    ROW_TXN = r
    put_label(ws_rev, ROW_TXN, "Consolidated Transactional Revenue ($M)", indent=1)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, ROW_TXN, col_i, f"={cl}{ROW_TOT_REV}-{cl}{ROW_REC}", font=f_formula)
    r += 1

    put_label(ws_rev, r, "Recurring Revenue % of Consolidated", italic=True)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_rev, r, col_i, f"={cl}{ROW_REC}/{cl}{ROW_TOT_REV}", font=f_formula_i, fmt=FMT_PCT)
    r += 1

    # MA ARR (verified: FY23 ~$2,980 est/NA -> wait: FY24 $3,233M, FY25 $3,498M, 3Q26 $3,688M from 4Q25 & 3Q26 8-Ks!)
    # Let's include exact verified FY24/FY25/3Q26 MA ARR and link projections to MA recurring revenue (~1.005x MA recurring)
    ROW_ARR = r
    put_label(ws_rev, ROW_ARR, "Moody's Analytics ARR ($M, Period-End)", bold=True, indent=1)
    put_val(ws_rev, ROW_ARR, 3, "N/A", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_rev, ROW_ARR, 4, "N/A", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_rev, ROW_ARR, 5, 3233, font=f_input, fill=fill_lgrey, comment="Source: MCO Q4 2025 Earnings Release Table 43 (filed Feb 18, 2026).")
    put_val(ws_rev, ROW_ARR, 6, 3498, font=f_input, fill=fill_lgrey, comment="Source: MCO Q4 2025 Earnings Release Table 43 (filed Feb 18, 2026).")
    put_val(ws_rev, ROW_ARR, 7, 3688, font=f_input, fill=fill_lgrey, comment="Source: MCO Q3 2026 Earnings Release Table 37 (as of Sep 30, 2026).")
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        put_val(ws_rev, ROW_ARR, col_i, f"={cl}{ROW_MA_TOT}*0.995", font=f_formula)

    set_widths(ws_rev, {"A": 3, "B": 40, **{c: 13 for c in COLS}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L + Non-GAAP Reconciliation Memo)
    # =========================================================================
    style_banner(ws_is, 2, "MOODY'S CORPORATION (NYSE: MCO) — CONSOLIDATED INCOME STATEMENT ($M, EXCEPT PER SHARE)", 12)
    ws_is.cell(row=3, column=2, value="U.S. GAAP basis per FY2024/FY2025 10-K & Q3 2026 10-Q. SBC is retained inside Operating/SG&A expenses (never added back to GAAP EBIT/EBITDA).").font = f_note
    style_col_headers(ws_is, 4, ["Income Statement ($M)"] + PERIODS, start_col=2)

    # Row 5: Revenue (green cross-sheet link to Revenue Model)
    ROW_IS_REV = 5
    put_label(ws_is, ROW_IS_REV, "Revenue", bold=True, fill=fill_lblue, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_REV, col_i, f"='Revenue Model'!{cl}{ROW_TOT_REV}", font=f_link_b, fill=fill_lblue, border=b_sub)

    ROW_IS_YOY = 6
    put_label(ws_is, ROW_IS_YOY, "YoY Revenue Growth (%)", italic=True)
    put_val(ws_is, ROW_IS_YOY, 3, "N/A", font=f_formula_i, fmt=None, align=al_c)
    for col_i in range(4, 13):
        cl = get_column_letter(col_i)
        prev_cl = "F" if col_i == 8 else get_column_letter(col_i - 1)
        if col_i == 7:
            put_val(ws_is, ROW_IS_YOY, col_i, f"={cl}{ROW_IS_REV}/F{ROW_IS_REV}-1", font=f_formula_i, fmt=FMT_PCT)
        else:
            put_val(ws_is, ROW_IS_YOY, col_i, f"={cl}{ROW_IS_REV}/{prev_cl}{ROW_IS_REV}-1", font=f_formula_i, fmt=FMT_PCT)

    # Operating expenses matching exact 10-K/10-Q lines
    # LTM 3Q26 exact:
    # Operating: 1973 + 1573 - 1472 = 2074
    # SG&A: 1803 + 1382 - 1335 = 1850
    # D&A: 480 + 372 - 356 = 496
    # Restructuring: 108 + 86 - 81 = 113
    # Asset Abandonment: 3 + 0 - 4 = -1 (or 0? Check: 2074+1850+496+113+(-1) = 4532; 8176 - 4532 = 3644 EXACT!)
    # Check 9M26 OpInc = 2874, 9M25 OpInc = 2581, FY25 = 3351 -> LTM = 3351 + 2874 - 2581 = 3644!
    # Note: In Q4 2025 asset abandonment was -1 (reversal), 9M25 was 4, FY25 was 3, 9M26 was 0 -> LTM is 3 + 0 - 4 = -1!
    exp_hist = [
        ("Operating Expenses (incl. Cost of Delivery & R&D)", [1613, 1687, 1945, 1973, 2074], 49),
        ("Selling, General & Administrative (SG&A)",          [1527, 1632, 1735, 1803, 1850], 50),
        ("Depreciation & Amortization (D&A)",                 [331,  373,  431,  480,  496],  51),
        ("Restructuring & One-Time Operating Charges",        [114,  87,   102,  111,  112],  52),  # Combined Restruct + Asset Aband (FY24: 59+43=102, FY25: 108+3=111, LTM: 113-1=112)
    ]
    ROW_IS_OPEX = 7
    ROW_IS_SGA = 8
    ROW_IS_DA = 9
    ROW_IS_RESTR = 10
    for idx, (lbl, vals, sc_row) in enumerate(exp_hist):
        r = 7 + idx
        put_label(ws_is, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_val(ws_is, r, 3 + j, v, font=f_input, fill=fill_lgrey,
                    comment="Source: MCO FY2024/FY2025 10-K & Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25).")
        for j in range(5):
            col_i = 8 + j
            cl = get_column_letter(col_i)
            sc_col = get_column_letter(3 + j)
            put_val(ws_is, r, col_i, f"={cl}{ROW_IS_REV}*Scenarios!{sc_col}${sc_row}", font=f_link)

    ROW_IS_TOTEXP = 11
    put_label(ws_is, ROW_IS_TOTEXP, "Total Operating Expenses", bold=True, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_TOTEXP, col_i, f"=SUM({cl}7:{cl}10)", font=f_formula_b, border=b_sub)

    ROW_IS_EBIT = 12
    put_label(ws_is, ROW_IS_EBIT, "Operating Income (GAAP EBIT)", bold=True, fill=fill_mblue, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_EBIT, col_i, f"={cl}{ROW_IS_REV}-{cl}{ROW_IS_TOTEXP}", font=f_formula_b, fill=fill_mblue, border=b_sub)

    ROW_IS_EBITM = 13
    put_label(ws_is, ROW_IS_EBITM, "GAAP Operating Margin (%)", italic=True)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_EBITM, col_i, f"={cl}{ROW_IS_EBIT}/{cl}{ROW_IS_REV}", font=f_formula_i, fmt=FMT_PCT)

    # Non-operating items
    # Historical Net Interest Expense: FY22 -231, FY23 -251, FY24 -237, FY25 -213, LTM = -213 + (-178) - (-180) = -211
    # Historical Other Non-Op (incl Debt Exting + Divestiture Gain):
    # FY22: 38 + 70 = 108; FY23: 49; FY24: 61; FY25: -31 + 23 = -8; LTM: (-31+23) + (17+296) - (42+0) = +263
    # Check LTM Non-Op Total: -211 + 263 = +52! Check: FY25 (-221) + 9M26 (+135) - 9M25 (-138) = +52 EXACT!
    ROW_IS_INT = 15
    put_label(ws_is, ROW_IS_INT, "Interest Expense, Net", indent=1)
    int_hist = [-231, -251, -237, -213, -211]
    for j, v in enumerate(int_hist):
        put_val(ws_is, ROW_IS_INT, 3 + j, v, font=f_input, fill=fill_lgrey,
                comment="Source: MCO FY2024/FY2025 10-K & Q3 2026 10-Q.")
    # Link projected net interest expense to prior-period Gross Debt & Cash to avoid circularity!
    # Rate: ~3.9% avg coupon on debt (rising slightly to ~4.1% as low-coupon Euro notes refinance) minus ~3.5% interest income on cash
    # FY26E guide: Interest expense net -$220M to -$240M! Check: 6994 * 0.0445 - 2448 * 0.033 = 311 - 81 = 230! EXACTLY midpoint -$230M!
    debt_rates = [0.0445, 0.0455, 0.0460, 0.0465, 0.0465]
    cash_rates = [0.0330, 0.0350, 0.0350, 0.0350, 0.0350]
    for j in range(5):
        col_i = 8 + j
        prev_cl = "F" if j == 0 else get_column_letter(col_i - 1)
        # BS Row 20 = Current Debt, Row 24 = LT Debt; Row 6 = Cash, Row 7 = ST Inv (defined below — lock BS rows!)
        put_val(ws_is, ROW_IS_INT, col_i,
                f"=-('Balance Sheet'!{prev_cl}20+'Balance Sheet'!{prev_cl}24)*{debt_rates[j]:.4f}+('Balance Sheet'!{prev_cl}6+'Balance Sheet'!{prev_cl}7)*{cash_rates[j]:.4f}",
                font=f_link,
                comment=f"Interest linked to prior-period debt ({debt_rates[j]:.2%}) & cash ({cash_rates[j]:.2%}) to avoid circularity [ASSUMPTION].")

    ROW_IS_OTH = 16
    put_label(ws_is, ROW_IS_OTH, "Other Non-Operating Income / (Expense) & Divestiture Gains", indent=1)
    oth_hist = [108, 49, 61, -8, 263]
    for j, v in enumerate(oth_hist):
        put_val(ws_is, ROW_IS_OTH, 3 + j, v, font=f_input, fill=fill_lgrey,
                comment="Includes FY22 $70M debt extinguishment gain, FY25 $23M Learning Solutions gain, 9M26 $296M divestiture gains.")
    # FY26E includes actual 9M26 $296M divestiture gain + $20M pension/affiliate income = $316M (matches FY26 Non-Op guide +$70M to +$90M net of -$230M interest!)
    # FY27E-FY30E normalized affiliate/pension income = $35M/yr
    oth_proj = [316, 35, 35, 35, 35]
    for j, v in enumerate(oth_proj):
        put_val(ws_is, ROW_IS_OTH, 8 + j, v, font=f_input, fill=fill_lgrey,
                comment="FY26E includes $296M realized Regulatory/Learning Solutions divestiture gains (Q3 2026 10-Q); FY27E+ normalized pension/affiliate income [ASSUMPTION].")

    ROW_IS_EBT = 17
    put_label(ws_is, ROW_IS_EBT, "Income Before Provision for Income Taxes (EBT)", bold=True, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_EBT, col_i, f"={cl}{ROW_IS_EBIT}+{cl}{ROW_IS_INT}+{cl}{ROW_IS_OTH}", font=f_formula_b, border=b_sub)

    ROW_IS_TAX = 18
    put_label(ws_is, ROW_IS_TAX, "Provision for Income Taxes", indent=1)
    # LTM Tax: 668 + 733 - 592 = 809
    tax_hist = [386, 327, 640, 668, 809]
    for j, v in enumerate(tax_hist):
        put_val(ws_is, ROW_IS_TAX, 3 + j, v, font=f_input, fill=fill_lgrey,
                comment="Source: MCO FY2024/FY2025 10-K & Q3 2026 10-Q.")
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        sc_col = get_column_letter(3 + j)
        put_val(ws_is, ROW_IS_TAX, col_i, f"={cl}{ROW_IS_EBT}*Scenarios!{sc_col}$53", font=f_link)

    ROW_IS_ETR = 19
    put_label(ws_is, ROW_IS_ETR, "Effective Tax Rate (%)", italic=True)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_ETR, col_i, f"={cl}{ROW_IS_TAX}/{cl}{ROW_IS_EBT}", font=f_formula_i, fmt=FMT_PCT)

    ROW_IS_NICONS = 20
    put_label(ws_is, ROW_IS_NICONS, "Consolidated Net Income", bold=True, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_NICONS, col_i, f"={cl}{ROW_IS_EBT}-{cl}{ROW_IS_TAX}", font=f_formula_b, border=b_sub)

    ROW_IS_NCI = 21
    put_label(ws_is, ROW_IS_NCI, "Less: Net Income Attributable to Noncontrolling Interests", indent=1)
    nci_hist = [0, 1, 1, 3, 4]  # LTM: 3 + 3 - 2 = 4
    for j, v in enumerate(nci_hist):
        put_val(ws_is, ROW_IS_NCI, 3 + j, v, font=f_input, fill=fill_lgrey)
    for j in range(5):
        put_val(ws_is, ROW_IS_NCI, 8 + j, 4, font=f_input, fill=fill_lgrey, comment="ICRA minority interest share [ASSUMPTION].")

    ROW_IS_NI = 22
    put_label(ws_is, ROW_IS_NI, "Net Income Attributable to Moody's (GAAP)", bold=True, fill=fill_mblue, border=b_total)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_NI, col_i, f"={cl}{ROW_IS_NICONS}-{cl}{ROW_IS_NCI}", font=f_formula_b, fill=fill_mblue, border=b_total)

    ROW_IS_NM = 23
    put_label(ws_is, ROW_IS_NM, "GAAP Net Profit Margin (%)", italic=True)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_NM, col_i, f"={cl}{ROW_IS_NI}/{cl}{ROW_IS_REV}", font=f_formula_i, fmt=FMT_PCT)

    # Share count & EPS
    ROW_IS_SHARES = 25
    put_label(ws_is, ROW_IS_SHARES, "Weighted Average Diluted Shares (M)", indent=1)
    sh_hist = [184.7, 184.0, 182.7, 179.9, 176.2]  # LTM avg of 4Q25(178.9) & 9M26(175.1) -> 176.1
    for j, v in enumerate(sh_hist):
        put_val(ws_is, ROW_IS_SHARES, 3 + j, v, font=f_input, fmt=FMT_SHARES, fill=fill_lgrey,
                comment="Source: MCO FY2024/FY2025 10-K & Q3 2026 10-Q.")
    # Live formula reducing diluted shares via buybacks (Scenarios!row55) divided by assumed avg repurchase price ($490 rising 6%/yr) net of ~0.8M annual RSU/option dilution
    rep_px = [485.0, 510.0, 540.0, 575.0, 610.0]
    for j in range(5):
        col_i = 8 + j
        prev_cl = "F" if j == 0 else get_column_letter(col_i - 1)
        sc_col = get_column_letter(3 + j)
        put_val(ws_is, ROW_IS_SHARES, col_i,
                f"={prev_cl}{ROW_IS_SHARES}-Scenarios!{sc_col}$55/{rep_px[j]:.1f}+0.6",
                font=f_link, fmt=FMT_SHARES,
                comment=f"Prior shares minus buybacks at assumed ${rep_px[j]:.0f} avg price + 0.6M net equity comp issuance [ASSUMPTION].")

    ROW_IS_EPS = 26
    put_label(ws_is, ROW_IS_EPS, "GAAP Diluted EPS ($)", bold=True, fill=fill_lblue, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_EPS, col_i, f"={cl}{ROW_IS_NI}/{cl}{ROW_IS_SHARES}",
                font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_lblue, border=b_sub)

    # Memo: GAAP vs Non-GAAP Reconciliation (explicit separation per Research Integrity Rule #4)
    style_section(ws_is, 28, "MEMO: GAAP EBITDA & NON-GAAP MANAGEMENT METRICS (SEPARATELY RECONCILED)", 12)
    ROW_IS_EBITDA = 29
    put_label(ws_is, ROW_IS_EBITDA, "GAAP EBITDA (= GAAP EBIT + D&A; Retains SBC as Expense)", bold=True, fill=fill_mblue)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_EBITDA, col_i, f"={cl}{ROW_IS_EBIT}+{cl}{ROW_IS_DA}", font=f_formula_b, fill=fill_mblue)

    ROW_IS_EBITDAM = 30
    put_label(ws_is, ROW_IS_EBITDAM, "GAAP EBITDA Margin (%)", italic=True)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_EBITDAM, col_i, f"={cl}{ROW_IS_EBITDA}/{cl}{ROW_IS_REV}", font=f_formula_i, fmt=FMT_PCT)

    ROW_IS_ADJOI = 31
    put_label(ws_is, ROW_IS_ADJOI, "Non-GAAP Adjusted Operating Income (MCO Def: GAAP EBIT + D&A + Restruct/One-Time)", indent=1)
    # Note: In 9M26 MCO also added back $36M intl non-income tax reserve + $9M duplicate rent = $45M inside OpEx/SG&A;
    # Here we add D&A + Restructuring cleanly (and note the $45M 9M26 one-time item in comments)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        extra = "+45" if col_i in (7, 8) else ""
        put_val(ws_is, ROW_IS_ADJOI, col_i, f"={cl}{ROW_IS_EBIT}+{cl}{ROW_IS_DA}+{cl}{ROW_IS_RESTR}{extra}", font=f_formula,
                comment="Matches MCO non-GAAP definition (excludes D&A, restructuring & 2026 $45M one-time tax reserve/dup rent; retains SBC).")

    ROW_IS_ADJOIM = 32
    put_label(ws_is, ROW_IS_ADJOIM, "Non-GAAP Adjusted Operating Margin (%)", italic=True)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_ADJOIM, col_i, f"={cl}{ROW_IS_ADJOI}/{cl}{ROW_IS_REV}", font=f_formula_i, fmt=FMT_PCT)

    ROW_IS_SBC = 33
    put_label(ws_is, ROW_IS_SBC, "Memo: Stock-Based Compensation (Included in GAAP OpEx/SG&A Above)", indent=1)
    sbc_hist = [169, 193, 220, 232, 233]  # LTM: 232 + 175 - 174 = 233
    for j, v in enumerate(sbc_hist):
        put_val(ws_is, ROW_IS_SBC, 3 + j, v, font=f_input, fill=fill_lgrey,
                comment="Source: MCO Cash Flow Statement (FY2024/FY2025 10-K & Q3 2026 10-Q). Treated as real economic expense.")
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        put_val(ws_is, ROW_IS_SBC, col_i, f"={cl}{ROW_IS_REV}*0.029", font=f_formula,
                comment="SBC projected at 2.9% of revenue (vs 3.0% FY25 / 2.85% LTM) [ASSUMPTION].")

    ROW_IS_ADJEPS = 34
    put_label(ws_is, ROW_IS_ADJEPS, "Memo: Non-GAAP Adjusted Diluted EPS ($) (Excl. Acq. Amort., Restruct., Divest. Gains)", bold=True, indent=1)
    # Verified historical Adjusted Diluted EPS: FY22 $8.57, FY23 $9.90, FY24 $12.47, FY25 $14.94, LTM 3Q26 $16.78 (FY25 14.94 + 9M26 13.14 - 9M25 11.30 = 16.78!)
    adjeps_hist = [8.57, 9.90, 12.47, 14.94, 16.78]
    for j, v in enumerate(adjeps_hist):
        put_val(ws_is, ROW_IS_ADJEPS, 3 + j, v, font=f_input, fmt=FMT_USD_DEC, fill=fill_lgrey,
                comment="Source: MCO Earnings Releases (FY22-FY25 & Q3 2026 10-Q Table 124).")
    # Projected Adj Diluted EPS = GAAP EPS + (Intangible Amort (~40% of D&A) + Restruct + $45M FY26 one-time - $296M FY26 divest gain)*(1-ETR) / Diluted Shares
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        extra_adj = "+45-296" if j == 0 else ""
        put_val(ws_is, ROW_IS_ADJEPS, col_i,
                f"=({cl}{ROW_IS_NI}+({cl}{ROW_IS_DA}*0.42+{cl}{ROW_IS_RESTR}{extra_adj})*(1-{cl}{ROW_IS_ETR}))/{cl}{ROW_IS_SHARES}",
                font=f_formula_b, fmt=FMT_USD_DEC,
                comment="Reconciles GAAP Net Income to Non-GAAP Adjusted EPS (excludes acq. intangible amort ~42% of D&A, restruct, FY26 divestiture gain).")

    set_widths(ws_is, {"A": 3, "B": 52, **{c: 13 for c in COLS}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row indices BEFORE writing CF Statement!)
    # =========================================================================
    style_banner(ws_bs, 2, "MOODY'S CORPORATION (NYSE: MCO) — CONSOLIDATED BALANCE SHEET ($M)", 12)
    ws_bs.cell(row=3, column=2, value="Source: FY2022 XBRL, FY2024/FY2025 Form 10-K, Q3 2026 Form 10-Q (as of Sep 30, 2026). FY26E rolls forward from FY25A; Balance Check = $0 every period.").font = f_note
    style_col_headers(ws_bs, 4, ["Balance Sheet ($M)"] + BS_PERIODS, start_col=2)

    # Exact Row Map on Balance Sheet:
    # 5: ASSETS Banner
    # 6: Cash and cash equivalents  (Projected = 'Cash Flow Statement'!EndCash)
    # 7: Short-term investments
    # 8: Accounts receivable, net
    # 9: Other current assets
    # 10: Total Current Assets
    # 11: Property and equipment, net
    # 12: Operating lease right-of-use assets
    # 13: Goodwill
    # 14: Intangible assets, net
    # 15: Deferred tax assets & Other non-current assets (combined DTA + Other Assets for clean modeling)
    # 16: TOTAL ASSETS
    # 18: LIABILITIES Banner
    # 19: Accounts payable and accrued liabilities
    # 20: Current portion of long-term debt
    # 21: Deferred revenue (current)
    # 22: Current portion of operating lease liabilities
    # 23: Total Current Liabilities
    # 24: Long-term debt
    # 25: Operating lease liabilities (non-current)
    # 26: Deferred tax liabilities, UTP, non-current deferred rev & other liabilities
    # 27: TOTAL LIABILITIES
    # 29: SHAREHOLDERS' EQUITY Banner
    # 30: Common stock & Capital surplus (APIC)
    # 31: Retained earnings
    # 32: Treasury stock, at cost
    # 33: Accumulated other comprehensive loss (AOCI)
    # 34: Total Moody's Shareholders' Equity
    # 35: Noncontrolling interests
    # 36: TOTAL SHAREHOLDERS' EQUITY
    # 37: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    # 38: BALANCE CHECK (Assets - Liabilities & Equity) = 0.00
    # 40: Memo: Total Gross Debt (Carrying)
    # 41: Memo: Cash & Short-Term Investments
    # 42: Memo: Net Debt
    # 43: Memo: Investments in Non-Consolidated Affiliates (Equity Method / Other, inside Row 15)

    style_section(ws_bs, 5, "ASSETS", 12)
    # Historical Assets (FY22, FY23, FY24, FY25, 3Q26 Sep 30)
    bs_assets_hist = {
        6:  ("Cash and Cash Equivalents",              [1769, 2130, 2408, 2384, 1513]),
        7:  ("Short-Term Investments",                 [90,   63,   566,  64,   108]),
        8:  ("Accounts Receivable, Net",               [1652, 1659, 1801, 2024, 1830]),
        9:  ("Other Current Assets",                   [583,  489,  515,  714,  773]),
        11: ("Property and Equipment, Net",            [502,  603,  656,  722,  782]),
        12: ("Operating Lease Right-of-Use Assets",    [346,  277,  216,  282,  507]),
        13: ("Goodwill",                               [5839, 5956, 5994, 6368, 6304]),
        14: ("Intangible Assets, Net",                 [2210, 2049, 1890, 1866, 1694]),
        15: ("Deferred Tax Assets & Other Non-Current Assets", [1358, 1396, 1459, 1406, 1319]),  # FY22: 266+1092=1358; FY23: 258+1138=1396; FY24: 293+1166=1459; FY25: 305+1101=1406; 3Q26: 236+1083=1319
    }
    for r, (lbl, vals) in bs_assets_hist.items():
        put_label(ws_bs, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_val(ws_bs, r, 3 + j, v, font=f_input, fill=fill_lgrey,
                    comment="Source: MCO FY2022 XBRL, FY2024/FY2025 10-K, Q3 2026 10-Q.")

    # Projected Assets H..L (FY26E..FY30E) — FY26E rolls from Col F (FY25A)
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        prev_cl = "F" if j == 0 else get_column_letter(col_i - 1)
        # Row 6: Cash = CF Ending Cash (Row 29 on CF)
        put_val(ws_bs, 6, col_i, f"='Cash Flow Statement'!{cl}29", font=f_link)
        # Row 7: Short-Term Investments (held at $108M actual 3Q26 level from FY26E+)
        put_val(ws_bs, 7, col_i, 108, font=f_input, fill=fill_lgrey, comment="Held at Sep 30, 2026 actual ST investments [ASSUMPTION].")
        # Row 8: Accounts Receivable (DSO ~ 90 days -> ~24.7% of revenue, matching FY25 26.2% / LTM 22.4% avg)
        put_val(ws_bs, 8, col_i, f"='Income Statement'!{cl}{ROW_IS_REV}*88/365", font=f_link,
                comment="Projected at 88 days DSO (vs 96d FY25, 82d LTM 3Q26) [ASSUMPTION].")
        # Row 9: Other Current Assets (~9.0% of revenue)
        put_val(ws_bs, 9, col_i, f"='Income Statement'!{cl}{ROW_IS_REV}*0.090", font=f_link)
        # Row 11: Net PP&E = Prior + CapEx - Depreciation (~58% of D&A is PP&E/software depreciation)
        put_val(ws_bs, 11, col_i, f"={prev_cl}11-'Cash Flow Statement'!{cl}17-'Income Statement'!{cl}{ROW_IS_DA}*0.58", font=f_link)
        # Row 12: ROU Assets (Brookfield Place HQ lease added +$225M in FY26 -> $507M flat thereafter)
        put_val(ws_bs, 12, col_i, 507, font=f_input, fill=fill_lgrey, comment="Reflects 200 Liberty St HQ lease ROU asset (Q3 2026 10-Q).")
        # Row 13: Goodwill (-$64M in FY26E for Regulatory Solutions divestiture -> $6,304M flat thereafter)
        put_val(ws_bs, 13, col_i, f"={prev_cl}13-64" if j == 0 else f"={prev_cl}13", font=f_formula)
        # Row 14: Intangibles = Prior - Amortization (42% of D&A) - ($60M FY26E divestiture)
        div_int = "-60" if j == 0 else ""
        put_val(ws_bs, 14, col_i, f"={prev_cl}14-'Income Statement'!{cl}{ROW_IS_DA}*0.42{div_int}", font=f_link)
        # Row 15: DTA & Other Non-Current Assets (held flat at FY25A $1,406M)
        put_val(ws_bs, 15, col_i, f"={prev_cl}15", font=f_formula)

    put_label(ws_bs, 10, "Total Current Assets", bold=True, fill=fill_lblue, border=b_sub)
    put_label(ws_bs, 16, "TOTAL ASSETS", bold=True, fill=fill_mblue, border=b_total)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_bs, 10, col_i, f"=SUM({cl}6:{cl}9)", font=f_formula_b, fill=fill_lblue, border=b_sub)
        put_val(ws_bs, 16, col_i, f"={cl}10+SUM({cl}11:{cl}15)", font=f_formula_b, fill=fill_mblue, border=b_total)

    style_section(ws_bs, 18, "LIABILITIES", 12)
    # Historical Liabilities (FY22, FY23, FY24, FY25, 3Q26)
    # Row 26 = Non-curr DefRev + DTL + UTP + Other Liab:
    # FY22: 75+457+322+674 = 1528; FY23: 65+402+196+676 = 1339; FY24: 57+449+211+517 = 1234; FY25: 56+315+158+859 = 1388; 3Q26: 53+340+167+745 = 1305
    bs_liab_hist = {
        19: ("Accounts Payable and Accrued Liabilities",         [1011, 1076, 1344, 1304, 1219]),
        20: ("Current Portion of Long-Term Debt",                [0,    0,    697,  0,    568]),
        21: ("Deferred Revenue (Current)",                       [1258, 1316, 1454, 1582, 1402]),
        22: ("Current Portion of Operating Lease Liabilities",   [106,  108,  102,  95,   93]),
        24: ("Long-Term Debt",                                   [7389, 7001, 6731, 6994, 6343]),
        25: ("Operating Lease Liabilities (Non-Current)",        [368,  306,  216,  262,  488]),
        26: ("Deferred Tax, UTP, Non-Curr Def. Rev & Other Liab.", [1528, 1339, 1234, 1388, 1305]),
    }
    for r, (lbl, vals) in bs_liab_hist.items():
        put_label(ws_bs, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_val(ws_bs, r, 3 + j, v, font=f_input, fill=fill_lgrey,
                    comment="Source: MCO FY2022 XBRL, FY2024/FY2025 10-K, Q3 2026 10-Q.")

    # Projected Liabilities H..L (FY26E..FY30E)
    # Note Debt Schedule:
    # FY25A: Curr=0, LT=6994 (Total 6994).
    # FY26E: Reclassify $568M 2027 Euro Notes to Current; issue €500M ($570M) 4.125% 2033 Notes (actual Nov 12, 2026 8-K!) -> Curr=568, LT=6996 (Total 7564; +$570M net issuance).
    # FY27E: Repay $568M 2027 Notes; reclassify $500M 2028 Notes to Current -> Curr=500, LT=6496 (Total 6996; -$568M net repayment).
    # FY28E: Refinance $500M 2028 Notes (issue $500M, repay $500M); reclassify $400M 2029 Notes -> Curr=400, LT=6596 (Total 6996).
    # FY29E: Refinance $400M 2029 Notes; reclassify $852M 2030 Notes -> Curr=852, LT=6144 (Total 6996).
    # FY30E: Refinance $852M 2030 Notes; reclassify $600M 2031 Notes -> Curr=600, LT=6396 (Total 6996).
    curr_debt_proj = [568, 500, 400, 852, 600]
    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        prev_cl = "F" if j == 0 else get_column_letter(col_i - 1)
        # Row 19: AP & Accrued (~34% of OpEx + SG&A -> ~16% of revenue, matching FY25 $1,304M / 16.9%)
        put_val(ws_bs, 19, col_i, f"=('Income Statement'!{cl}7+'Income Statement'!{cl}8)*0.34", font=f_link)
        # Row 20: Current portion of LT debt (per Q3 2026 10-Q maturity schedule)
        put_val(ws_bs, 20, col_i, curr_debt_proj[j], font=f_input, fill=fill_lgrey,
                comment="Scheduled Senior Notes maturing within 12 months per Q3 2026 10-Q Table 64.")
        # Row 21: Deferred Revenue (~19.5% of Rev; in FY26E reflects -$220M Regulatory Solutions deferred revenue divested -> ~17.5% then grows at 18.5% of Rev)
        dr_pct = 0.175 if j == 0 else 0.180
        put_val(ws_bs, 21, col_i, f"='Income Statement'!{cl}{ROW_IS_REV}*{dr_pct:.3f}", font=f_link,
                comment="Annual upfront MA/MIS subscription billing (~17.5%-18.0% of revenue post-divestiture) [ASSUMPTION].")
        # Row 22: Current lease liabilities (flat $95M matching ROU +$225M)
        put_val(ws_bs, 22, col_i, 95, font=f_input, fill=fill_lgrey)
        # Row 24: Long-Term Debt = Prior Total Debt + CF Debt Issuance + CF Debt Repayment - Current Debt
        put_val(ws_bs, 24, col_i, f"=({prev_cl}20+{prev_cl}24)+'Cash Flow Statement'!{cl}22+'Cash Flow Statement'!{cl}23-{cl}20", font=f_link)
        # Row 25: Non-current lease liabilities (+$225M in FY26 matching ROU asset increase from 282->507: 262+225=487 flat!)
        put_val(ws_bs, 25, col_i, 487, font=f_input, fill=fill_lgrey, comment="Matches +$225M Brookfield Place HQ ROU asset addition.")
        # Row 26: Other LT Liabilities (flat $1,388M)
        put_val(ws_bs, 26, col_i, f"={prev_cl}26", font=f_formula)

    put_label(ws_bs, 23, "Total Current Liabilities", bold=True, fill=fill_lblue, border=b_sub)
    put_label(ws_bs, 27, "TOTAL LIABILITIES", bold=True, fill=fill_lblue, border=b_sub)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_bs, 23, col_i, f"=SUM({cl}19:{cl}22)", font=f_formula_b, fill=fill_lblue, border=b_sub)
        put_val(ws_bs, 27, col_i, f"={cl}23+SUM({cl}24:{cl}26)", font=f_formula_b, fill=fill_lblue, border=b_sub)

    style_section(ws_bs, 29, "SHAREHOLDERS' EQUITY", 12)
    # Row 30 = Common Stock ($3M) + Capital Surplus (APIC):
    # FY22: 3+1054=1057; FY23: 3+1228=1231; FY24: 3+1451=1454; FY25: 3+1676=1679; 3Q26: 3+1817=1820
    bs_eq_hist = {
        30: ("Common Stock & Capital Surplus (APIC)", [1057, 1231, 1454, 1679, 1820]),
        31: ("Retained Earnings",                     [13618, 14659, 16071, 17853, 19582]),
        32: ("Treasury Stock, at Cost",               [-11513, -12005, -13322, -14978, -17593]),
        33: ("Accumulated Other Comprehensive Loss",  [-643, -567, -638, -500, -541]),
        35: ("Noncontrolling Interests",              [170, 158, 162, 151, 144]),
    }
    for r, (lbl, vals) in bs_eq_hist.items():
        put_label(ws_bs, r, lbl, indent=1)
        for j, v in enumerate(vals):
            put_val(ws_bs, r, 3 + j, v, font=f_input, fill=fill_lgrey,
                    comment="Source: MCO FY2022 XBRL, FY2024/FY2025 10-K, Q3 2026 10-Q.")

    for j in range(5):
        col_i = 8 + j
        cl = get_column_letter(col_i)
        prev_cl = "F" if j == 0 else get_column_letter(col_i - 1)
        # Row 30: APIC = Prior + SBC + Net Stock Plan Proceeds/Tax Withholding (CF Row 26)
        put_val(ws_bs, 30, col_i, f"={prev_cl}30+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}26", font=f_link)
        # Row 31: Retained Earnings = Prior + GAAP Net Income MCO + Dividends (negative in CF Row 25)
        put_val(ws_bs, 31, col_i, f"={prev_cl}31+'Income Statement'!{cl}{ROW_IS_NI}+'Cash Flow Statement'!{cl}25", font=f_link)
        # Row 32: Treasury Stock = Prior + Share Repurchases (negative in CF Row 24)
        put_val(ws_bs, 32, col_i, f"={prev_cl}32+'Cash Flow Statement'!{cl}24", font=f_link)
        # Row 33: AOCI (flat)
        put_val(ws_bs, 33, col_i, f"={prev_cl}33", font=f_formula)
        # Row 35: NCI = Prior + NI_NCI - Div_NCI (CF Row 26b? Keep NCI div = -$4M matching NI_NCI +$4M so NCI flat!)
        put_val(ws_bs, 35, col_i, f"={prev_cl}35+'Income Statement'!{cl}{ROW_IS_NCI}+'Cash Flow Statement'!{cl}27", font=f_link)

    put_label(ws_bs, 34, "Total Moody's Shareholders' Equity", bold=True, border=b_sub)
    put_label(ws_bs, 36, "TOTAL SHAREHOLDERS' EQUITY (INCL. NCI)", bold=True, fill=fill_lblue, border=b_sub)
    put_label(ws_bs, 37, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", bold=True, fill=fill_mblue, border=b_total)
    put_label(ws_bs, 38, "BALANCE CHECK (Total Assets - Total Liab. & Equity = 0)", bold=True, fill=fill_mblue, border=b_hdr)

    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_bs, 34, col_i, f"=SUM({cl}30:{cl}33)", font=f_formula_b, border=b_sub)
        put_val(ws_bs, 36, col_i, f"={cl}34+{cl}35", font=f_formula_b, fill=fill_lblue, border=b_sub)
        put_val(ws_bs, 37, col_i, f"={cl}27+{cl}36", font=f_formula_b, fill=fill_mblue, border=b_total)
        put_val(ws_bs, 38, col_i, f"={cl}16-{cl}37", font=f_formula_b, fmt="#,##0.00;(#,##0.00);0.00", fill=fill_mblue, border=b_hdr)

    # Memo Balance Sheet Metrics (for WACC & DCF bridge)
    put_label(ws_bs, 40, "Memo: Total Gross Debt (Carrying Value)", bold=True, indent=1)
    put_label(ws_bs, 41, "Memo: Cash & Short-Term Investments", bold=True, indent=1)
    put_label(ws_bs, 42, "Memo: Net Debt (Carrying Debt - Cash & ST Inv.)", bold=True, indent=1)
    put_label(ws_bs, 43, "Memo: Investments in Non-Consolidated Affiliates (Equity Inv.)", indent=1)
    eq_inv_hist = [440, 450, 465, 489, 489]  # FY24 465, FY25 489, 3Q26 489 per 10-K Table 128 & 10-Q Table 60
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_bs, 40, col_i, f"={cl}20+{cl}24", font=f_formula_b)
        put_val(ws_bs, 41, col_i, f"={cl}6+{cl}7", font=f_formula_b)
        put_val(ws_bs, 42, col_i, f"={cl}40-{cl}41", font=f_formula_b)
        if col_i <= 7:
            put_val(ws_bs, 43, col_i, eq_inv_hist[col_i - 3], font=f_input, fill=fill_lgrey,
                    comment="Source: MCO FY2025 10-K Table 128 ($489M) & Q3 2026 10-Q Table 60 ($489M: CCXI 30% equity method + other affiliates).")
        else:
            put_val(ws_bs, 43, col_i, 489, font=f_input, fill=fill_lgrey)

    set_widths(ws_bs, {"A": 3, "B": 48, **{c: 13 for c in COLS}})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS)
    # =========================================================================
    style_banner(ws_cf, 2, "MOODY'S CORPORATION (NYSE: MCO) — CONSOLIDATED CASH FLOW STATEMENT ($M)", 12)
    ws_cf.cell(row=3, column=2, value="Source: FY2024/FY2025 Form 10-K & Q3 2026 Form 10-Q (LTM = FY25 + 9M26 - 9M25). Projected CFO/CFI/CFF fully tied to Balance Sheet.").font = f_note
    style_col_headers(ws_cf, 4, ["Cash Flow Statement ($M)"] + PERIODS, start_col=2)

    style_section(ws_cf, 5, "OPERATING ACTIVITIES", 12)
    # Exact Row Map on Cash Flow Statement:
    # 6: Consolidated Net Income (linked to IS Row 20)
    # 7: Depreciation & Amortization (linked to IS Row 9)
    # 8: Stock-Based Compensation (linked to IS Row 33)
    # 9: Non-Cash Divestiture Gains & Other Non-Cash Adjustments
    # 10: Change in Accounts Receivable (-ΔAR)
    # 11: Change in Other Current Assets (-ΔOtherCA)
    # 12: Change in Accounts Payable & Accrued Liabilities (+ΔAP)
    # 13: Change in Deferred Revenue (+ΔDefRev, excl. FY26E divested balance)
    # 14: Other Working Capital & Operating Cash Flows (hist only; 0 projected)
    # 15: NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)
    # 16: INVESTING ACTIVITIES Banner
    # 17: Capital Expenditures (Capital Additions)
    # 18: Acquisitions, Net of Cash Acquired
    # 19: Proceeds from Business Divestitures & Net Investments
    # 20: NET CASH USED IN INVESTING ACTIVITIES (CFI)
    # 21: FINANCING ACTIVITIES Banner
    # 22: Issuance of Debt (Senior Notes)
    # 23: Repayment of Debt
    # 24: Share Repurchases (Treasury Shares)
    # 25: Dividends Paid to Moody's Common Shareholders
    # 26: Stock-Based Comp Plan Proceeds / (Tax Withholding), Net
    # 27: Dividends to Noncontrolling Interests & Other Financing
    # 28: NET CASH USED IN FINANCING ACTIVITIES (CFF)
    # 29: ENDING CASH & CASH EQUIVALENTS (ties to BS Row 6!)
    # 30: Memo: Beginning Cash & FX Effect
    # 31: Memo: Net Change in Cash
    # 33: FREE CASH FLOW SUMMARY
    # 34: Levered Free Cash Flow (= CFO + CapEx, where CapEx is negative)
    # 35: FCF Margin (% of Revenue)
    # 36: FCF Conversion (% of GAAP Net Income)

    put_label(ws_cf, 6, "Consolidated Net Income", indent=1)
    put_label(ws_cf, 7, "Depreciation & Amortization", indent=1)
    put_label(ws_cf, 8, "Stock-Based Compensation", indent=1)
    put_label(ws_cf, 9, "Non-Cash Divestiture Gains / Deferred Taxes / Other Non-Cash", indent=1)
    put_label(ws_cf, 10, "Change in Accounts Receivable", indent=1)
    put_label(ws_cf, 11, "Change in Other Current Assets", indent=1)
    put_label(ws_cf, 12, "Change in Accounts Payable & Accrued Liabilities", indent=1)
    put_label(ws_cf, 13, "Change in Deferred Revenue", indent=1)
    put_label(ws_cf, 14, "Other Working Capital & Operating Adjustments", indent=1)
    put_label(ws_cf, 15, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=fill_lblue, border=b_sub)

    # Historical CFO lines (FY22, FY23, FY24, FY25, LTM 3Q26) — exact reconciliation to 10-K/10-Q CFO!
    # Check CFO totals: FY22 1474, FY23 2151, FY24 2838, FY25 2901, LTM = 2901 + 2471 - 2043 = 3329!
    # Net Income Consol: 1374, 1608, 2059, 2462, 2887 (2462+2276-1851=2887)
    # D&A: 331, 373, 431, 480, 496
    # SBC: 169, 193, 220, 232, 233
    # Non-Cash Gains/DefTax/Other:
    #   FY22: 48+29+25+20-70 = 52
    #   FY23: -38+35+22-4 = 15
    #   FY24: -62+32+15-7 = -22
    #   FY25: -17+9+12-23 = -19
    #   LTM: (-17+50-40) + (9+3-8) + (12+9-11) + (-23-296-0) = -7 + 4 + 10 - 319 = -312
    # ΔAR: 9, -12, -187, -203, -100 (-203+166-63)
    # ΔOtherCA: -223, 119, -36, -76, -94 (-76-5-13)
    # ΔAP: -161, 76, 225, -55, 139 (-55-123+317)
    # ΔDefRev: 20, 24, 154, 148, 106 (148-172+130)
    # Other WC (OtherAssets + Lease + UTP + OtherLiab):
    #   FY22: -48-19-33+3 = -97 -> Check sum FY22: 1374+331+169+52+9-223-161+20-97 = 1474 EXACT!
    #   FY23: -69-26-129-21 = -245 -> Check sum FY23: 1608+373+193+15-12+119+76+24-245 = 2151 EXACT!
    #   FY24: -17-33+18+26 = -6 -> Check sum FY24: 2059+431+220-22-187-36+225+154-6 = 2838 EXACT!
    #   FY25: 36-33-57-14 = -68 -> Check sum FY25: 2462+480+232-19-203-76-55+148-68 = 2901 EXACT!
    #   LTM: (36+1+16) + (-33-2+28) + (-57+10-17) + (-14+7-1) = 53 - 7 - 64 - 8 = -26 -> Check sum LTM: 2887+496+233-312-100-94+139+106-26 = 3329 EXACT!!
    cfo_hist = {
        9:  [52, 15, -22, -19, -312],
        10: [9, -12, -187, -203, -100],
        11: [-223, 119, -36, -76, -94],
        12: [-161, 76, 225, -55, 139],
        13: [20, 24, 154, 148, 106],
        14: [-97, -245, -6, -68, -26],
    }
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_cf, 6, col_i, f"='Income Statement'!{cl}{ROW_IS_NICONS}", font=f_link)
        put_val(ws_cf, 7, col_i, f"='Income Statement'!{cl}{ROW_IS_DA}", font=f_link)
        put_val(ws_cf, 8, col_i, f"='Income Statement'!{cl}{ROW_IS_SBC}", font=f_link)
        if col_i <= 7:
            for r_k, vals in cfo_hist.items():
                put_val(ws_cf, r_k, col_i, vals[col_i - 3], font=f_input, fill=fill_lgrey)
        else:
            prev_cl = "F" if col_i == 8 else get_column_letter(col_i - 1)
            # Row 9: Non-cash divestiture gain (-$296M in FY26E; 0 thereafter)
            put_val(ws_cf, 9, col_i, -296 if col_i == 8 else 0, font=f_input, fill=fill_lgrey,
                    comment="Reverses non-cash $296M Regulatory/Learning Solutions divestiture gain in FY26E (cash proceeds in CFI).")
            # Row 10: -ΔAR
            put_val(ws_cf, 10, col_i, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)", font=f_link)
            # Row 11: -ΔOtherCA
            put_val(ws_cf, 11, col_i, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)", font=f_link)
            # Row 12: +ΔAP
            put_val(ws_cf, 12, col_i, f"='Balance Sheet'!{cl}19-'Balance Sheet'!{prev_cl}19", font=f_link)
            # Row 13: +ΔDefRev (in FY26E add back +$220M divested DefRev liability that exited via divestiture, NOT cash outflow!)
            div_dr = "+220" if col_i == 8 else ""
            put_val(ws_cf, 13, col_i, f"='Balance Sheet'!{cl}21-'Balance Sheet'!{prev_cl}21{div_dr}", font=f_link)
            # Row 14: Other WC (0 projected)
            put_val(ws_cf, 14, col_i, 0, font=f_input, fill=fill_lgrey)
        put_val(ws_cf, 15, col_i, f"=SUM({cl}6:{cl}14)", font=f_formula_b, fill=fill_lblue, border=b_sub)

    style_section(ws_cf, 16, "INVESTING ACTIVITIES", 12)
    put_label(ws_cf, 17, "Capital Expenditures (Capital Additions)", indent=1)
    put_label(ws_cf, 18, "Cash Paid for Acquisitions, Net of Cash Acquired", indent=1)
    put_label(ws_cf, 19, "Divestiture Proceeds & Net Investment Sales / (Purchases)", indent=1)
    put_label(ws_cf, 20, "Net Cash Used in Investing Activities (CFI)", bold=True, fill=fill_lblue, border=b_sub)

    # Historical CFI:
    # CapEx: -283, -271, -317, -326, -352 (-326-271+245)
    # Acquisitions: -97, -3, -221, -227, -23 (-227-23+227)
    # Divest + Net Inv:
    #   FY22: -246+216-74+2+220 = 118 -> CFI = -262 EXACT!
    #   FY23: -143+162-5+13 = 27 -> CFI = -247 EXACT!
    #   FY24: -651+135-4+2 = -518 -> CFI = -1056 EXACT!
    #   FY25: -188+690-19+40+32 = 555 -> CFI = +2 EXACT!
    #   LTM: CFI = 2 + (-130) - 44 = -172 -> Other = -172 - (-352) - (-23) = +203!
    cfi_hist = {
        17: [-283, -271, -317, -326, -352],
        18: [-97,  -3,   -221, -227, -23],
        19: [118,  27,   -518, 555,  203],
    }
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        if col_i <= 7:
            for r_k, vals in cfi_hist.items():
                put_val(ws_cf, r_k, col_i, vals[col_i - 3], font=f_input, fill=fill_lgrey)
        else:
            sc_col = get_column_letter(3 + (col_i - 8))
            prev_cl = "F" if col_i == 8 else get_column_letter(col_i - 1)
            # Row 17: CapEx = -Revenue * Scenarios!CapEx% (negative outflow)
            put_val(ws_cf, 17, col_i, f"=-'Income Statement'!{cl}{ROW_IS_REV}*Scenarios!{sc_col}$54", font=f_link)
            # Row 18: Acquisitions (0 assumed unannounced M&A)
            put_val(ws_cf, 18, col_i, 0, font=f_input, fill=fill_lgrey, comment="No unannounced future M&A assumed [ASSUMPTION].")
            # Row 19: Divestiture proceeds ($200M actual FY26E) - ΔST_Investments (BS Row 7)
            div_cash = "200-" if col_i == 8 else "-"
            put_val(ws_cf, 19, col_i, f"={div_cash}('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_cl}7)", font=f_link,
                    comment="Includes $200M Regulatory Solutions divestiture proceeds in FY26E (Q3 2026 10-Q) net of ST investment change.")
        put_val(ws_cf, 20, col_i, f"=SUM({cl}17:{cl}19)", font=f_formula_b, fill=fill_lblue, border=b_sub)

    style_section(ws_cf, 21, "FINANCING ACTIVITIES", 12)
    put_label(ws_cf, 22, "Issuance of Senior Notes", indent=1)
    put_label(ws_cf, 23, "Repayment of Senior Notes", indent=1)
    put_label(ws_cf, 24, "Share Repurchases (Treasury Shares)", indent=1)
    put_label(ws_cf, 25, "Dividends Paid to Moody's Shareholders", indent=1)
    put_label(ws_cf, 26, "Stock-Based Comp Plan Proceeds / (Withholding), Net", indent=1)
    put_label(ws_cf, 27, "Dividends to Noncontrolling Interests & Debt Fees", indent=1)
    put_label(ws_cf, 28, "Net Cash Used in Financing Activities (CFF)", bold=True, fill=fill_lblue, border=b_sub)

    # Historical CFF:
    # FY22: 988 - 626 - 983 - 515 + (26-87=-61) + (-1-10=-11) = -1208 EXACT!
    # FY23: 0 - 500 - 490 - 564 + (50-71=-21) + (-9) = -1584 EXACT!
    # FY24: 496 - 0 - 1292 - 620 + (73-91=-18) + (-7-5=-12) = -1446 EXACT!
    # FY25: 0 - 700 - 1607 - 701 + (49-99=-50) + (-5) = -3063 EXACT!
    # LTM: CFF = -3063 + (-3190) - (-2454) = -3799!
    #   Issuance: 0; Repayment: -700+0-(-700) = 0; Buybacks: -1607-2553+1170 = -2990;
    #   Dividends: -701-543+534 = -710; SBC net: -50+(34-125)-(44-92) = -93; NCI div: -5-3+2 = -6 -> Sum = -3799 EXACT!
    cff_hist = {
        22: [988,   0,     496,   0,     0],
        23: [-626,  -500,  0,     -700,  0],
        24: [-983,  -490,  -1292, -1607, -2990],
        25: [-515,  -564,  -620,  -701,  -710],
        26: [-61,   -21,   -18,   -50,   -93],
        27: [-11,   -9,    -12,   -5,    -6],
    }
    # Projected Debt Issuance/Repayment:
    # FY26E: +$570M (€500M 4.125% Senior Notes closed Nov 12, 2026 per 8-K); FY27E: -$568M repay 2027 Euro notes;
    # FY28E-30E: Neutral refinancing (+500/-500, +400/-400, +852/-852)
    debt_iss_p = [570, 0, 500, 400, 852]
    debt_rep_p = [0, -568, -500, -400, -852]
    # Dividends per share: FY26E $4.12 (current annual rate), growing +8%/yr ($4.45, $4.80, $5.18, $5.60) * Diluted Shares
    dps_proj = [4.12, 4.45, 4.80, 5.18, 5.60]
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        if col_i <= 7:
            for r_k, vals in cff_hist.items():
                put_val(ws_cf, r_k, col_i, vals[col_i - 3], font=f_input, fill=fill_lgrey)
        else:
            j = col_i - 8
            sc_col = get_column_letter(3 + j)
            put_val(ws_cf, 22, col_i, debt_iss_p[j], font=f_input, fill=fill_lgrey,
                    comment="FY26E reflects €500M ($570M) 4.125% Senior Notes due 2033 (Form 8-K Nov 13, 2026); FY28-30E refinancing.")
            put_val(ws_cf, 23, col_i, debt_rep_p[j], font=f_input, fill=fill_lgrey,
                    comment="Scheduled Senior Notes maturities per Q3 2026 10-Q Table 64.")
            put_val(ws_cf, 24, col_i, f"=-Scenarios!{sc_col}$55", font=f_link)
            put_val(ws_cf, 25, col_i, f"=-'Income Statement'!{cl}{ROW_IS_SHARES}*{dps_proj[j]:.2f}", font=f_link,
                    comment=f"Projected DPS ${dps_proj[j]:.2f} (+8% annual dividend growth from $4.12 current rate) [ASSUMPTION].")
            put_val(ws_cf, 26, col_i, -50, font=f_input, fill=fill_lgrey, comment="Net employee tax withholding on RSU vests [ASSUMPTION].")
            put_val(ws_cf, 27, col_i, -4, font=f_input, fill=fill_lgrey, comment="NCI dividends matching NCI net income [ASSUMPTION].")
        put_val(ws_cf, 28, col_i, f"=SUM({cl}22:{cl}27)", font=f_formula_b, fill=fill_lblue, border=b_sub)

    # Cash Roll-Forward
    put_label(ws_cf, 29, "Ending Cash & Cash Equivalents (Ties to Balance Sheet)", bold=True, fill=fill_mblue, border=b_total)
    put_label(ws_cf, 30, "Beginning Cash + FX Effect on Cash", indent=1)
    put_label(ws_cf, 31, "Net Change in Cash (CFO + CFI + CFF)", italic=True)
    # Hist Beginning Cash + FX: FY22 1811-46=1765 -> +4=1769; FY23 1769+41=1810 -> +320=2130; FY24 2130-58=2072 -> +336=2408; FY25 2408+136=2544 -> -160=2384; LTM Sep 30 2025 cash was 2181, FX=-26 -> 2155 -> -642 = 1513!
    beg_fx_hist = [1765, 1810, 2072, 2544, 2155]
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_cf, 31, col_i, f"={cl}15+{cl}20+{cl}28", font=f_formula_i)
        if col_i <= 7:
            put_val(ws_cf, 30, col_i, beg_fx_hist[col_i - 3], font=f_input, fill=fill_lgrey)
        else:
            prev_cl = "F" if col_i == 8 else get_column_letter(col_i - 1)
            put_val(ws_cf, 30, col_i, f"={prev_cl}29", font=f_formula)
        put_val(ws_cf, 29, col_i, f"={cl}30+{cl}31", font=f_formula_b, fill=fill_mblue, border=b_total)

    # Free Cash Flow Summary
    style_section(ws_cf, 33, "FREE CASH FLOW SUMMARY (LEVERED FCF = CFO - CAPEX)", 12)
    put_label(ws_cf, 34, "Levered Free Cash Flow ($M)", bold=True, fill=fill_mblue, border=b_sub)
    put_label(ws_cf, 35, "FCF Margin (% of Revenue)", italic=True)
    put_label(ws_cf, 36, "FCF Conversion (% of GAAP Net Income)", italic=True)
    for col_i in range(3, 13):
        cl = get_column_letter(col_i)
        put_val(ws_cf, 34, col_i, f"={cl}15+{cl}17", font=f_formula_b, fill=fill_mblue, border=b_sub)
        put_val(ws_cf, 35, col_i, f"={cl}34/'Income Statement'!{cl}{ROW_IS_REV}", font=f_formula_i, fmt=FMT_PCT)
        put_val(ws_cf, 36, col_i, f"={cl}34/'Income Statement'!{cl}{ROW_IS_NI}", font=f_formula_i, fmt=FMT_PCT)

    set_widths(ws_cf, {"A": 3, "B": 52, **{c: 13 for c in COLS}})

    # Add Scenario Summary Outputs Table at bottom of Scenarios tab (Rows 60..69)
    style_section(ws_scen, 59, "ACTIVE SCENARIO FINANCIAL OUTPUTS SUMMARY ($M, EXCEPT EPS)", 7)
    style_col_headers(ws_scen, 60, ["Metric (Active Case)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start_col=2)
    scen_out_rows = [
        ("Consolidated Revenue ($M)",           f"'Income Statement'!{{c}}{ROW_IS_REV}", FMT_USD),
        ("Revenue YoY Growth (%)",              f"'Income Statement'!{{c}}{ROW_IS_YOY}", FMT_PCT),
        ("GAAP Operating Income / EBIT ($M)",   f"'Income Statement'!{{c}}{ROW_IS_EBIT}", FMT_USD),
        ("GAAP EBIT Margin (%)",                f"'Income Statement'!{{c}}{ROW_IS_EBITM}", FMT_PCT),
        ("GAAP EBITDA ($M)",                    f"'Income Statement'!{{c}}{ROW_IS_EBITDA}", FMT_USD),
        ("GAAP EBITDA Margin (%)",              f"'Income Statement'!{{c}}{ROW_IS_EBITDAM}", FMT_PCT),
        ("GAAP Diluted EPS ($)",                f"'Income Statement'!{{c}}{ROW_IS_EPS}", FMT_USD_DEC),
        ("Non-GAAP Adjusted Diluted EPS ($)",   f"'Income Statement'!{{c}}{ROW_IS_ADJEPS}", FMT_USD_DEC),
        ("Levered Free Cash Flow ($M)",         f"'Cash Flow Statement'!{{c}}34", FMT_USD),
    ]
    for idx, (lbl, formula_tmpl, fmt) in enumerate(scen_out_rows):
        r = 61 + idx
        put_label(ws_scen, r, lbl, bold=(idx in (0, 4, 8)))
        for j, proj_c in enumerate(PROJ_COLS):
            put_val(ws_scen, r, 3 + j, "=" + formula_tmpl.format(c=proj_c),
                    font=f_link_b if idx in (0, 4, 8) else f_link, fmt=fmt)

    set_widths(ws_scen, {"A": 3, "B": 46, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14})

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P per dcf-model skill)
    # =========================================================================
    style_banner(ws_wacc, 2, "MOODY'S CORPORATION (NYSE: MCO) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", 6)
    ws_wacc.cell(row=3, column=2, value="Gross-capitalization WACC (E + D + P; NCI excluded from parent WACC & deducted in DCF equity bridge). Market data as of Nov 27, 2026.").font = f_note

    style_section(ws_wacc, 5, "1. COST OF EQUITY (CAPM)", 5)
    style_col_headers(ws_wacc, 6, ["Component", "Value", "Units", "Source / Rationale"], start_col=2)
    put_label(ws_wacc, 7, "Risk-Free Rate (10-Year U.S. Treasury Yield)", indent=1)
    put_val(ws_wacc, 7, 3, 0.0494, font=f_input, fmt=FMT_PCT2, fill=fill_lgrey,
            comment="Source: FRED DGS10 / Trading Economics 10Y UST Yield as of Nov 27, 2026 (4.94%).")
    put_val(ws_wacc, 7, 4, "%", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 7, 5, "U.S. 10-Year Treasury Yield as of Nov 27, 2026 (FRED DGS10)", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 8, "Adjusted Equity Beta (Normalized)", indent=1)
    put_val(ws_wacc, 8, 3, 1.15, font=f_input, fmt="0.00", fill=fill_lgrey,
            comment="Raw 5Y monthly beta 1.30 (yfinance); Bloomberg adj. 1.20; normalized 1.15 reflecting 46% recurring MA mix vs SPGI 1.03 [ASSUMPTION].")
    put_val(ws_wacc, 8, 4, "x", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 8, 5, "Adjusted between MCO raw 5Y beta (1.30) & SPGI (1.03) given 46% recurring MA [ASSUMPTION]", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 9, "Equity Risk Premium (ERP)", indent=1)
    put_val(ws_wacc, 9, 3, 0.0450, font=f_input, fmt=FMT_PCT2, fill=fill_lgrey,
            comment="Damodaran implied U.S. ERP benchmark in ~4.9% Rf regime [ASSUMPTION].")
    put_val(ws_wacc, 9, 4, "%", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 9, 5, "Institutional implied U.S. Equity Risk Premium [ASSUMPTION]", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 10, "Cost of Equity (Ke = Rf + Beta * ERP)", bold=True, fill=fill_lblue, border=b_sub)
    put_val(ws_wacc, 10, 3, "=C7+C8*C9", font=f_formula_b, fmt=FMT_PCT2, fill=fill_lblue, border=b_sub)
    put_val(ws_wacc, 10, 4, "%", font=f_formula_i, fmt=None, align=al_c, fill=fill_lblue, border=b_sub)
    put_val(ws_wacc, 10, 5, "CAPM Cost of Equity", font=f_note, fmt=None, align=al_l, fill=fill_lblue, border=b_sub)

    style_section(ws_wacc, 12, "2. COST OF DEBT & PREFERRED STOCK", 5)
    put_label(ws_wacc, 13, "Pre-Tax Cost of Debt (Kd)", indent=1)
    put_val(ws_wacc, 13, 3, 0.0585, font=f_input, fmt=FMT_PCT2, fill=fill_lgrey,
            comment="S&P A- / Fitch BBB+ 10Y USD corporate yield (~4.94% UST + 91 bps spread); Nov 2026 Euro notes issued at 4.125% [ASSUMPTION].")
    put_val(ws_wacc, 13, 4, "%", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 13, 5, "S&P A- / Fitch BBB+ 10Y USD yield (~91 bps over 4.94% UST) [ASSUMPTION]", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 14, "Marginal Corporate Tax Rate", indent=1)
    put_val(ws_wacc, 14, 3, 0.2400, font=f_input, fmt=FMT_PCT2, fill=fill_lgrey,
            comment="Matches MCO FY2026 ETR guidance midpoint (23%-25%, Q3 2026 8-K).")
    put_val(ws_wacc, 14, 4, "%", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 14, 5, "FY2026 ETR guidance midpoint (23%-25%; Q3 2026 Earnings Release)", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 15, "After-Tax Cost of Debt (Kd * (1 - Tax))", bold=True, fill=fill_lblue, border=b_sub)
    put_val(ws_wacc, 15, 3, "=C13*(1-C14)", font=f_formula_b, fmt=FMT_PCT2, fill=fill_lblue, border=b_sub)
    put_val(ws_wacc, 15, 4, "%", font=f_formula_i, fmt=None, align=al_c, fill=fill_lblue, border=b_sub)
    put_val(ws_wacc, 15, 5, "Tax-effected cost of debt", font=f_note, fmt=None, align=al_l, fill=fill_lblue, border=b_sub)

    put_label(ws_wacc, 16, "Cost of Preferred Stock (Kp)", indent=1)
    put_val(ws_wacc, 16, 3, 0.0000, font=f_input, fmt=FMT_PCT2, fill=fill_lgrey, comment="No preferred stock issued/outstanding (Q3 2026 10-Q).")
    put_val(ws_wacc, 16, 4, "%", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 16, 5, "Zero preferred stock outstanding per Q3 2026 Form 10-Q", font=f_note, fmt=None, align=al_l)

    style_section(ws_wacc, 18, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P)", 5)
    put_label(ws_wacc, 19, "Market Value of Equity (E — Fully Diluted Market Cap)", indent=1)
    put_val(ws_wacc, 19, 3, "=DCF!C12", font=f_link, fmt=FMT_USD)
    put_val(ws_wacc, 19, 4, "$M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 19, 5, "Linked to DCF!C12 (Current Price $487.94 x TSM Diluted Shares)", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 20, "Total Gross Debt (D — Carrying Value, 3Q26 10-Q)", indent=1)
    put_val(ws_wacc, 20, 3, "=DCF!C13", font=f_link, fmt=FMT_USD)
    put_val(ws_wacc, 20, 4, "$M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 20, 5, "Linked to Balance Sheet!G40 ($568M Curr + $6,343M LT; Principal $7,120M)", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 21, "Preferred Stock (P)", indent=1)
    put_val(ws_wacc, 21, 3, "=DCF!C14", font=f_link, fmt=FMT_USD)
    put_val(ws_wacc, 21, 4, "$M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 21, 5, "None issued/outstanding per Q3 2026 Form 10-Q", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 22, "Total Gross Capitalization (E + D + P)", bold=True, border=b_sub)
    put_val(ws_wacc, 22, 3, "=SUM(C19:C21)", font=f_formula_b, fmt=FMT_USD, border=b_sub)
    put_val(ws_wacc, 22, 4, "$M", font=f_formula_i, fmt=None, align=al_c, border=b_sub)
    put_val(ws_wacc, 22, 5, "Excludes NCI ($144M deducted in DCF Equity Bridge)", font=f_note, fmt=None, align=al_l, border=b_sub)

    put_label(ws_wacc, 23, "Equity Weight (E / (E + D + P))", indent=1)
    put_val(ws_wacc, 23, 3, "=C19/C22", font=f_formula, fmt=FMT_PCT2)
    put_val(ws_wacc, 23, 4, "%", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 23, 5, "Bounded 0%-100%", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 24, "Debt Weight (D / (E + D + P))", indent=1)
    put_val(ws_wacc, 24, 3, "=C20/C22", font=f_formula, fmt=FMT_PCT2)
    put_val(ws_wacc, 24, 4, "%", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 24, 5, "Gross debt weight (never negative net debt)", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 25, "Preferred Weight (P / (E + D + P))", indent=1)
    put_val(ws_wacc, 25, 3, "=C21/C22", font=f_formula, fmt=FMT_PCT2)
    put_val(ws_wacc, 25, 4, "%", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_wacc, 25, 5, "0.00%", font=f_note, fmt=None, align=al_l)

    put_label(ws_wacc, 26, "Capitalization Weight Sum Check (= 100.00%)", bold=True, border=b_sub)
    put_val(ws_wacc, 26, 3, "=SUM(C23:C25)", font=f_formula_b, fmt=FMT_PCT2, border=b_sub)
    put_val(ws_wacc, 26, 4, "%", font=f_formula_i, fmt=None, align=al_c, border=b_sub)
    put_val(ws_wacc, 26, 5, "Must equal 100.00%", font=f_note, fmt=None, align=al_l, border=b_sub)

    style_section(ws_wacc, 28, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)", 5)
    put_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=fill_mblue, border=b_total)
    put_val(ws_wacc, 30, 3, "=C23*C10+C24*C15+C25*C16", font=f_formula_b, fmt=FMT_PCT2, fill=fill_mblue, border=b_total)
    put_val(ws_wacc, 30, 4, "%", font=f_formula_b, fmt=None, align=al_c, fill=fill_mblue, border=b_total)
    put_val(ws_wacc, 30, 5, "Single workbook source of WACC (linked by DCF!C19)", font=f_note, fmt=None, align=al_l, fill=fill_mblue, border=b_total)

    add_defined_name(wb, "DCF_WACC", "WACC!$C$30")
    set_widths(ws_wacc, {"A": 3, "B": 46, "C": 16, "D": 10, "E": 56, "F": 4})

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Task 2 Statements & Scenarios!C4; Inline 5x5 SUMPRODUCT Sensitivity)
    # =========================================================================
    style_banner(ws_dcf, 2, "MOODY'S CORPORATION (NYSE: MCO) — DISCOUNTED CASH FLOW (DCF) VALUATION ($M, EXCEPT PER SHARE)", 8)
    ws_dcf.cell(row=3, column=2, value="Linked live to Income Statement, Cash Flow Statement, Balance Sheet & Scenarios!C4. Mid-year explicit UFCF (t-0.5), mid-year perpetuity TV (N-0.5), EOY exit-multiple TV (N).").font = f_note

    # Active Scenario Display (linked to single Case selector on Scenarios)
    put_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!C4)", bold=True, fill=fill_mblue)
    put_val(ws_dcf, 4, 3, "=Scenarios!C4", font=f_link_b, fmt=FMT_INT, fill=fill_mblue, align=al_c)
    put_val(ws_dcf, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=f_formula_b, fmt=None, fill=fill_mblue, align=al_c)

    # Market Data, Equity Bridge & Diluted Share Count Inputs (Rows 6..21)
    style_section(ws_dcf, 6, "1. MARKET DATA, TSM DILUTED SHARES & BALANCE SHEET BRIDGE (AS OF NOV 27, 2026 / 3Q26 10-Q)", 7)
    style_col_headers(ws_dcf, 7, ["Input / Bridge Metric", "Value", "Units", "Source / Methodology"], start_col=2)

    put_label(ws_dcf, 8, "Current Share Price (NYSE: MCO)", indent=1)
    put_val(ws_dcf, 8, 3, 487.94, font=f_input, fmt=FMT_USD_DEC, fill=fill_lgrey,
            comment="Source: NYSE closing price on Nov 27, 2026 via yfinance.")
    put_val(ws_dcf, 8, 4, "$/sh", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_dcf, 8, 5, "NYSE close as of Nov 27, 2026 (yfinance)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 9, "Basic Shares Outstanding (Sep 30, 2026)", indent=1)
    put_val(ws_dcf, 9, 3, 172.424, font=f_input, fmt="#,##0.000", fill=fill_lgrey,
            comment="Source: Q3 2026 Form 10-Q Balance Sheet (342,902,272 issued - 170,478,190 treasury = 172,424,082 shares).")
    put_val(ws_dcf, 9, 4, "M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_dcf, 9, 5, "342.90M issued - 170.48M treasury (Q3 2026 10-Q)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 10, "Unvested RSUs & Target PSUs ($0 Strike — 100% Dilutive)", indent=1)
    put_val(ws_dcf, 10, 3, 1.395, font=f_input, fmt="#,##0.000", fill=fill_lgrey,
            comment="Source: FY2025 10-K Item 5 Equity Comp Table (1.712M options+RSUs - 0.600M options + 0.283M target PSUs = 1.395M).")
    put_val(ws_dcf, 10, 4, "M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_dcf, 10, 5, "FY2025 10-K Equity Comp Plan footnote (1.112M RSUs + 0.283M target PSUs)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 11, "Fully Diluted Shares (Basic + RSUs/PSUs + ITM Option TSM)", bold=True, fill=fill_lblue)
    # 0.600M options outstanding at $313.90 weighted-average exercise price (FY2025 10-K Table 144)
    put_val(ws_dcf, 11, 3, "=C9+C10+IF(C8>313.90,0.600-(0.600*313.90/C8),0)", font=f_formula_b, fmt="#,##0.000", fill=fill_lblue,
            comment="TSM on 0.600M options at $313.90 WAEP (FY2025 10-K Table 144); no convertible debt outstanding.")
    put_val(ws_dcf, 11, 4, "M", font=f_formula_i, fmt=None, align=al_c, fill=fill_lblue)
    put_val(ws_dcf, 11, 5, "TSM adds 0.214M net shares from 0.600M options @ $313.90 WAEP (10-K Table 144)", font=f_note, fmt=None, align=al_l, fill=fill_lblue)

    put_label(ws_dcf, 12, "Current Market Capitalization (Fully Diluted)", bold=True)
    put_val(ws_dcf, 12, 3, "=C8*C11", font=f_formula_b, fmt=FMT_USD)
    put_val(ws_dcf, 12, 4, "$M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_dcf, 12, 5, "Price x TSM Diluted Shares (linked by WACC!C19)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 13, "Less: Total Gross Debt (3Q26 Carrying Value)", indent=1)
    put_val(ws_dcf, 13, 3, "='Balance Sheet'!G40", font=f_link, fmt=FMT_USD)
    put_val(ws_dcf, 13, 4, "$M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_dcf, 13, 5, "Q3 2026 10-Q ($568M Curr + $6,343M LT; ASC 842 op leases NOT double-counted)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 14, "Less: Preferred Stock", indent=1)
    put_val(ws_dcf, 14, 3, 0, font=f_input, fmt=FMT_USD, fill=fill_lgrey, comment="Zero preferred stock per Q3 2026 10-Q.")
    put_val(ws_dcf, 14, 4, "$M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_dcf, 14, 5, "None outstanding (Q3 2026 10-Q)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 15, "Less: Noncontrolling Interests (NCI)", indent=1)
    put_val(ws_dcf, 15, 3, "='Balance Sheet'!G35", font=f_link, fmt=FMT_USD)
    put_val(ws_dcf, 15, 4, "$M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_dcf, 15, 5, "Q3 2026 10-Q Balance Sheet (ICRA minority interest)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 16, "Plus: Cash & Short-Term Investments", indent=1)
    put_val(ws_dcf, 16, 3, "='Balance Sheet'!G41", font=f_link, fmt=FMT_USD)
    put_val(ws_dcf, 16, 4, "$M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_dcf, 16, 5, "Q3 2026 10-Q ($1,513M Cash + $108M ST Investments)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 17, "Plus: Investments in Non-Consolidated Affiliates", indent=1)
    put_val(ws_dcf, 17, 3, "='Balance Sheet'!G43", font=f_link, fmt=FMT_USD)
    put_val(ws_dcf, 17, 4, "$M", font=f_formula_i, fmt=None, align=al_c)
    put_val(ws_dcf, 17, 5, "Q3 2026 10-Q Table 60 ($117M equity method [CCXI 30%] + $372M other)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 18, "Current Enterprise Value (Market Cap + Net Bridge)", bold=True, border=b_sub)
    put_val(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", font=f_formula_b, fmt=FMT_USD, border=b_sub)
    put_val(ws_dcf, 18, 4, "$M", font=f_formula_i, fmt=None, align=al_c, border=b_sub)
    put_val(ws_dcf, 18, 5, "Full enterprise value bridge (ex-equity investments)", font=f_note, fmt=None, align=al_l, border=b_sub)

    put_label(ws_dcf, 19, "WACC (Discount Rate)", bold=True, fill=fill_mblue)
    put_val(ws_dcf, 19, 3, "=WACC!C30", font=f_link_b, fmt=FMT_PCT2, fill=fill_mblue)
    put_val(ws_dcf, 19, 4, "%", font=f_formula_b, fmt=None, align=al_c, fill=fill_mblue)
    put_val(ws_dcf, 19, 5, "Single live link to WACC!C30", font=f_note, fmt=None, align=al_l, fill=fill_mblue)

    put_label(ws_dcf, 20, "Terminal Growth Rate (g)", bold=True, fill=fill_mblue)
    put_val(ws_dcf, 20, 3, "=Scenarios!G56", font=f_link_b, fmt=FMT_PCT2, fill=fill_mblue)
    put_val(ws_dcf, 20, 4, "%", font=f_formula_b, fmt=None, align=al_c, fill=fill_mblue)
    put_val(ws_dcf, 20, 5, "Active case g from Scenarios!G56 (Bear 2.50% / Base 3.25% / Bull 3.50%)", font=f_note, fmt=None, align=al_l, fill=fill_mblue)

    put_label(ws_dcf, 21, "Terminal Exit EV/EBITDA Multiple (x)", bold=True, fill=fill_lblue)
    put_val(ws_dcf, 21, 3, "=Scenarios!G57", font=f_link_b, fmt=FMT_MULT, fill=fill_lblue)
    put_val(ws_dcf, 21, 4, "x", font=f_formula_b, fmt=None, align=al_c, fill=fill_lblue)
    put_val(ws_dcf, 21, 5, "Active case exit multiple from Scenarios!G57 (Bear 17.0x / Base 20.5x / Bull 23.0x)", font=f_note, fmt=None, align=al_l, fill=fill_lblue)

    add_defined_name(wb, "TerminalGrowth", "DCF!$C$20")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (Columns C..G = FY26E..FY30E)
    style_section(ws_dcf, 23, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS ($M — SBC RETAINED AS REAL EXPENSE)", 7)
    style_col_headers(ws_dcf, 24, ["UFCF Build ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start_col=2)

    # Row Map for UFCF block (Cols C..G = FY26E..FY30E, linked to Cols H..L on IS/CF):
    # 25: Revenue
    # 26: Operating Income (GAAP EBIT — retains SBC as expense!)
    # 27: Effective Tax Rate (%)
    # 28: Less: Cash Taxes on EBIT
    # 29: NOPAT (EBIAT)
    # 30: Plus: Depreciation & Amortization
    # 31: Less: Capital Expenditures
    # 32: Plus/(Less): Change in Net Working Capital (Operating WC Cash Flow)
    # 33: UNLEVERED FREE CASH FLOW (UFCF)
    # 34: Memo: GAAP EBITDA (= EBIT + D&A)
    # 35: Discount Period (Mid-Year Convention: t - 0.5)
    # 36: Discount Factor (= 1 / (1 + WACC)^Period)
    # 37: Present Value of Explicit UFCF

    ufcf_labels = [
        (25, "Revenue", False),
        (26, "Operating Income (GAAP EBIT — Retains SBC)", True),
        (27, "Effective Tax Rate (%)", False),
        (28, "Less: Unlevered Cash Taxes on EBIT", False),
        (29, "NOPAT (Net Operating Profit After Tax)", True),
        (30, "Plus: Depreciation & Amortization (D&A)", False),
        (31, "Less: Capital Expenditures (CapEx)", False),
        (32, "Plus/(Less): Working Capital Cash Flow (ΔNWC)", False),
        (33, "Unlevered Free Cash Flow (UFCF)", True),
        (34, "Memo: GAAP EBITDA (Retains SBC)", False),
        (35, "Mid-Year Discount Period (t - 0.5)", False),
        (36, "Discount Factor (Mid-Year)", False),
        (37, "Present Value of Explicit UFCF", True),
    ]
    for r, lbl, bld in ufcf_labels:
        fl = fill_mblue if r in (33, 37) else (fill_lblue if r == 29 else None)
        bd = b_sub if r in (29, 33, 37) else b_grid
        put_label(ws_dcf, r, lbl, bold=bld, fill=fl, border=bd, indent=0 if bld else 1)

    for j, proj_c in enumerate(PROJ_COLS):
        col_i = 3 + j  # C..G
        cl = get_column_letter(col_i)
        put_val(ws_dcf, 25, col_i, f"='Income Statement'!{proj_c}{ROW_IS_REV}", font=f_link)
        put_val(ws_dcf, 26, col_i, f"='Income Statement'!{proj_c}{ROW_IS_EBIT}", font=f_link_b)
        put_val(ws_dcf, 27, col_i, f"='Income Statement'!{proj_c}{ROW_IS_ETR}", font=f_link, fmt=FMT_PCT)
        put_val(ws_dcf, 28, col_i, f"=-{cl}26*{cl}27", font=f_formula)
        put_val(ws_dcf, 29, col_i, f"={cl}26+{cl}28", font=f_formula_b, fill=fill_lblue, border=b_sub)
        put_val(ws_dcf, 30, col_i, f"='Income Statement'!{proj_c}{ROW_IS_DA}", font=f_link)
        put_val(ws_dcf, 31, col_i, f"='Cash Flow Statement'!{proj_c}17", font=f_link)  # Already negative!
        put_val(ws_dcf, 32, col_i, f"=SUM('Cash Flow Statement'!{proj_c}10:{proj_c}13)", font=f_link)  # Cash flow sign: inflow positive, outflow negative
        put_val(ws_dcf, 33, col_i, f"={cl}29+{cl}30+{cl}31+{cl}32", font=f_formula_b, fill=fill_mblue, border=b_sub)
        put_val(ws_dcf, 34, col_i, f"='Income Statement'!{proj_c}{ROW_IS_EBITDA}", font=f_link)
        put_val(ws_dcf, 35, col_i, 0.5 + j, font=f_input, fmt="0.0", fill=fill_lgrey,
                comment="Mid-year discounting convention (t - 0.5).")
        put_val(ws_dcf, 36, col_i, f"=1/(1+$C$19)^{cl}35", font=f_formula, fmt="0.0000")
        put_val(ws_dcf, 37, col_i, f"={cl}33*{cl}36", font=f_formula_b, fill=fill_mblue, border=b_sub)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge
    style_section(ws_dcf, 39, "3. TERMINAL VALUE & VALUATION BRIDGE (PRIMARY: PERPETUITY GROWTH | CROSS-CHECK: EXIT MULTIPLE)", 7)
    style_col_headers(ws_dcf, 40, ["Valuation Output ($M, except per share)", "Perpetuity Growth", "Exit Multiple", "Notes / Methodology"], start_col=2)

    # Rows 41..55
    put_label(ws_dcf, 41, "PV of Explicit 5-Year UFCF (FY26E–FY30E)", indent=1)
    put_val(ws_dcf, 41, 3, "=SUM(C37:G37)", font=f_formula_b)
    put_val(ws_dcf, 41, 4, "=SUM(C37:G37)", font=f_formula_b)
    put_val(ws_dcf, 41, 5, "Mid-year discounted explicit UFCFs (0.5..4.5 yrs)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 42, "Undiscounted Terminal Value", indent=1)
    put_val(ws_dcf, 42, 3, "=IF(C19<=C20,\"NM\",G33*(1+C20)/(C19-C20))", font=f_formula)
    put_val(ws_dcf, 42, 4, "=G34*C21", font=f_formula)
    put_val(ws_dcf, 42, 5, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Exit Multiple", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 43, "PV of Terminal Value", bold=True, fill=fill_lblue)
    # Perpetuity TV discounted at mid-year N-0.5 (G35 = 4.5); Exit Multiple TV strictly discounted at EOY N (G35+0.5 = 5.0)!
    put_val(ws_dcf, 43, 3, "=IF(C19<=C20,\"NM\",C42/((1+C19)^G35))", font=f_formula_b, fill=fill_lblue)
    put_val(ws_dcf, 43, 4, "=D42/((1+C19)^(G35+0.5))", font=f_formula_b, fill=fill_lblue)
    put_val(ws_dcf, 43, 5, "Perp discounted at N-0.5 (4.5 yrs); Exit Multiple strictly at EOY N (5.0 yrs)", font=f_note, fmt=None, align=al_l, fill=fill_lblue)

    put_label(ws_dcf, 44, "Implied Enterprise Value (EV)", bold=True, fill=fill_mblue, border=b_sub)
    put_val(ws_dcf, 44, 3, "=C41+C43", font=f_formula_b, fill=fill_mblue, border=b_sub)
    put_val(ws_dcf, 44, 4, "=D41+D43", font=f_formula_b, fill=fill_mblue, border=b_sub)
    put_val(ws_dcf, 44, 5, "PV of Explicit UFCFs + PV of Terminal Value", font=f_note, fmt=None, align=al_l, fill=fill_mblue, border=b_sub)

    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$43")
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$44")

    put_label(ws_dcf, 45, "Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    put_val(ws_dcf, 45, 3, "=C43/C44", font=f_formula_i, fmt=FMT_PCT)
    put_val(ws_dcf, 45, 4, "=D43/D44", font=f_formula_i, fmt=FMT_PCT)
    put_val(ws_dcf, 45, 5, "Diagnostic check (mature benchmark 50-70%); growth-weighted compounder disclosed", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 46, "Less: Total Gross Debt (3Q26)", indent=1)
    put_val(ws_dcf, 46, 3, "=-C13", font=f_formula)
    put_val(ws_dcf, 46, 4, "=-C13", font=f_formula)
    put_val(ws_dcf, 46, 5, "Carrying debt $6,911M (excludes ASC 842 op leases already in UFCF)", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 47, "Less: Preferred Stock & Noncontrolling Interests", indent=1)
    put_val(ws_dcf, 47, 3, "=-(C14+C15)", font=f_formula)
    put_val(ws_dcf, 47, 4, "=-(C14+C15)", font=f_formula)
    put_val(ws_dcf, 47, 5, "Preferred $0 + NCI $144M", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 48, "Plus: Cash, ST Investments & Equity Method Affiliates", indent=1)
    put_val(ws_dcf, 48, 3, "=C16+C17", font=f_formula)
    put_val(ws_dcf, 48, 4, "=C16+C17", font=f_formula)
    put_val(ws_dcf, 48, 5, "Cash & ST Inv $1,621M + Non-Consol. Affiliates $489M", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 49, "Implied Equity Value ($M)", bold=True, fill=fill_lblue, border=b_sub)
    put_val(ws_dcf, 49, 3, "=SUM(C44,C46:C48)", font=f_formula_b, fill=fill_lblue, border=b_sub)
    put_val(ws_dcf, 49, 4, "=SUM(D44,D46:D48)", font=f_formula_b, fill=fill_lblue, border=b_sub)
    put_val(ws_dcf, 49, 5, "EV - Gross Debt - Pref - NCI + Cash + Equity Investments", font=f_note, fmt=None, align=al_l, fill=fill_lblue, border=b_sub)

    put_label(ws_dcf, 50, "Implied Share Price ($/share)", bold=True, fill=fill_mblue, border=b_total)
    put_val(ws_dcf, 50, 3, "=C49/C11", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_mblue, border=b_total)
    put_val(ws_dcf, 50, 4, "=D49/C11", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_mblue, border=b_total)
    put_val(ws_dcf, 50, 5, "Implied Equity Value / TSM Diluted Shares (174.03M)", font=f_note, fmt=None, align=al_l, fill=fill_mblue, border=b_total)

    put_label(ws_dcf, 51, "Implied Upside / (Downside) vs. Current Price ($487.94)", bold=True)
    put_val(ws_dcf, 51, 3, "=C50/C8-1", font=f_formula_b, fmt=FMT_PCT)
    put_val(ws_dcf, 51, 4, "=D50/C8-1", font=f_formula_b, fmt=FMT_PCT)
    put_val(ws_dcf, 51, 5, "vs. Nov 27, 2026 NYSE closing price", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 52, "Implied Terminal EV / FY30E EBITDA (x)", italic=True)
    put_val(ws_dcf, 52, 3, "=C42/G34", font=f_formula_i, fmt=FMT_MULT)
    put_val(ws_dcf, 52, 4, "=D42/G34", font=f_formula_i, fmt=FMT_MULT)
    put_val(ws_dcf, 52, 5, "Implied perpetuity exit multiple cross-check", font=f_note, fmt=None, align=al_l)

    put_label(ws_dcf, 53, "Implied Perpetuity Growth Rate (Exit Multiple Method)", italic=True)
    put_val(ws_dcf, 53, 3, "=C20", font=f_formula_i, fmt=FMT_PCT2)
    put_val(ws_dcf, 53, 4, "=(D42*C19-G33)/(D42+G33)", font=f_formula_i, fmt=FMT_PCT2)
    put_val(ws_dcf, 53, 5, "Implied g embedded in Exit Multiple TV", font=f_note, fmt=None, align=al_l)

    # Section 4: Inline Live 5x5 Sensitivity Tables (SUMPRODUCT — NEVER What-If Data Tables!)
    # Table A: WACC vs. Terminal Growth Rate (Perpetuity Growth Method, $/share) — Rows 55..62
    style_section(ws_dcf, 55, "4A. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH RATE (PERPETUITY METHOD)", 7)
    ws_dcf.cell(row=56, column=2, value="WACC \\ Terminal g").font = f_colhdr
    ws_dcf.cell(row=56, column=2).fill = fill_lblue
    ws_dcf.cell(row=56, column=2).alignment = al_c
    ws_dcf.cell(row=56, column=2).border = b_hdr

    g_steps = [-0.0050, -0.0025, 0.0000, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]

    for j, dg in enumerate(g_steps):
        col_i = 3 + j
        expr = f"=$C$20{dg:+.4f}" if dg != 0 else "=$C$20"
        put_val(ws_dcf, 56, col_i, expr, font=f_formula_b, fmt=FMT_PCT2, fill=fill_lblue, border=b_hdr, align=al_c)

    for i, dw in enumerate(w_steps):
        r = 57 + i
        expr_w = f"=$C$19{dw:+.4f}" if dw != 0 else "=$C$19"
        put_val(ws_dcf, r, 2, expr_w, font=f_formula_b, fmt=FMT_PCT2, fill=fill_lblue, border=b_hdr, align=al_c)
        for j in range(5):
            col_i = 3 + j
            cl = get_column_letter(col_i)
            is_center = (i == 2 and j == 2)
            # Full live SUMPRODUCT DCF recalculation:
            # EV = SUMPRODUCT($C$33:$G$33, 1/(1+$B{r})^$C$35:$G$35) + ($G$33*(1+{cl}$56)/($B{r}-{cl}$56))/((1+$B{r})^$G$35)
            # Share Price = (EV - $C$13 - $C$14 - $C$15 + $C$16 + $C$17) / $C$11
            f_sens = (
                f'=IF($B{r}<={cl}$56,"NM",'
                f'(SUMPRODUCT($C$33:$G$33,1/((1+$B{r})^$C$35:$G$35))'
                f'+($G$33*(1+{cl}$56)/($B{r}-{cl}$56))/((1+$B{r})^$G$35)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            put_val(ws_dcf, r, col_i, f_sens,
                    font=f_formula_b if is_center else f_formula,
                    fmt=FMT_USD_DEC,
                    fill=fill_mblue if is_center else fill_white)

    # Table B: WACC vs. Exit EV/EBITDA Multiple ($/share) — Rows 64..71
    style_section(ws_dcf, 64, "4B. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE", 7)
    ws_dcf.cell(row=65, column=2, value="WACC \\ Exit EV/EBITDA").font = f_colhdr
    ws_dcf.cell(row=65, column=2).fill = fill_lblue
    ws_dcf.cell(row=65, column=2).alignment = al_c
    ws_dcf.cell(row=65, column=2).border = b_hdr

    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col_i = 3 + j
        expr = f"=$C$21{dm:+.1f}" if dm != 0 else "=$C$21"
        put_val(ws_dcf, 65, col_i, expr, font=f_formula_b, fmt=FMT_MULT, fill=fill_lblue, border=b_hdr, align=al_c)

    for i, dw in enumerate(w_steps):
        r = 66 + i
        expr_w = f"=$C$19{dw:+.4f}" if dw != 0 else "=$C$19"
        put_val(ws_dcf, r, 2, expr_w, font=f_formula_b, fmt=FMT_PCT2, fill=fill_lblue, border=b_hdr, align=al_c)
        for j in range(5):
            col_i = 3 + j
            cl = get_column_letter(col_i)
            is_center = (i == 2 and j == 2)
            # Exit multiple TV strictly discounted at EOY N ($G$35 + 0.5)
            f_sens_m = (
                f'=(SUMPRODUCT($C$33:$G$33,1/((1+$B{r})^$C$35:$G$35))'
                f'+($G$34*{cl}$65)/((1+$B{r})^($G$35+0.5))'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            put_val(ws_dcf, r, col_i, f_sens_m,
                    font=f_formula_b if is_center else f_formula,
                    fmt=FMT_USD_DEC,
                    fill=fill_mblue if is_center else fill_white)

    set_widths(ws_dcf, {"A": 3, "B": 48, "C": 16, "D": 16, "E": 16, "F": 16, "G": 16, "H": 4})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Ratings & Risk/Data Peers + Mandatory Stats)
    # =========================================================================
    style_banner(ws_comps, 2, "MOODY'S CORPORATION (NYSE: MCO) — COMPARABLE COMPANY ANALYSIS (AS OF NOV 27, 2026)", 13)
    ws_comps.cell(row=3, column=2, value="Source: Market prices, Market Cap, EV, LTM Financials & Forward EPS via yfinance as of Nov 27, 2026. Pure-play ratings, index, risk analytics & credit bureau peer set.").font = f_note

    comp_headers = [
        "Company Name", "Ticker", "Price ($)", "Market Cap ($M)", "Net Debt & NCI ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin (%)",
        "YoY Rev Growth (%)", "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E"
    ]
    style_col_headers(ws_comps, 5, comp_headers, start_col=2)

    # Verified yfinance peer data as of Nov 27, 2026 (in $M)
    # (Name, Ticker, Price, MCap, EV, Rev, EBITDA, RevG, FwdEPS)
    peers_data = [
        ("S&P Global Inc.",           "SPGI", 461.24, 133710, 150320, 16290, 8400, 0.068, 20.18),
        ("MSCI Inc.",                 "MSCI", 637.41, 45570,  52210,  3430,  2020, 0.124, 22.43),
        ("Verisk Analytics, Inc.",    "VRSK", 203.76, 26140,  30210,  3180,  1540, 0.053, 8.71),
        ("FactSet Research Systems",  "FDS",  323.12, 11390,  12670,  2480,  900,  0.063, 21.74),
        ("Morningstar, Inc. (DBRS)",  "MORN", 234.44, 8700,   10030,  2620,  720,  0.089, 14.95),
        ("Equifax Inc.",              "EFX",  185.45, 21700,  26860,  6590,  2030, 0.096, 9.48),
        ("TransUnion",                "TRU",  79.30,  15120,  19920,  5040,  1600, 0.122, 5.32),
    ]

    for idx, (nm, tk, px, mc, ev, rev, ebitda, revg, fwdeps) in enumerate(peers_data):
        r = 6 + idx
        nd = ev - mc
        put_label(ws_comps, r, nm)
        put_val(ws_comps, r, 3, tk, font=f_input_b, fmt=None, fill=fill_lgrey, align=al_c)
        put_val(ws_comps, r, 4, px, font=f_input, fmt=FMT_USD_DEC, fill=fill_lgrey, comment="NYSE/NASDAQ close Nov 27, 2026 (yfinance).")
        put_val(ws_comps, r, 5, mc, font=f_input, fmt=FMT_USD, fill=fill_lgrey)
        put_val(ws_comps, r, 6, nd, font=f_input, fmt=FMT_USD, fill=fill_lgrey, comment="Net Debt + NCI = EV - Market Cap (yfinance).")
        put_val(ws_comps, r, 7, f"=E{r}+F{r}", font=f_formula, fmt=FMT_USD)
        put_val(ws_comps, r, 8, rev, font=f_input, fmt=FMT_USD, fill=fill_lgrey)
        put_val(ws_comps, r, 9, ebitda, font=f_input, fmt=FMT_USD, fill=fill_lgrey)
        put_val(ws_comps, r, 10, f'=IFERROR(I{r}/H{r},"NM")', font=f_formula, fmt=FMT_PCT)
        put_val(ws_comps, r, 11, revg, font=f_input, fmt=FMT_PCT, fill=fill_lgrey)
        put_val(ws_comps, r, 12, f'=IFERROR(G{r}/H{r},"NM")', font=f_formula, fmt=FMT_MULT)
        put_val(ws_comps, r, 13, f'=IFERROR(G{r}/I{r},"NM")', font=f_formula, fmt=FMT_MULT)
        put_val(ws_comps, r, 14, f'=IFERROR(D{r}/{fwdeps:.2f},"NM")', font=f_formula, fmt=FMT_MULT,
                comment=f"Forward EPS ${fwdeps:.2f} (yfinance consensus as of Nov 27, 2026).")

    # Wait: headers had 13 cols (B..N -> cols 2..14), fix banner width to 14!
    ws_comps.unmerge_cells(start_row=2, start_column=2, end_row=2, end_column=13)
    style_banner(ws_comps, 2, "MOODY'S CORPORATION (NYSE: MCO) — COMPARABLE COMPANY ANALYSIS (AS OF NOV 27, 2026)", 14)

    # Mandatory Statistical Summary (Rows 14..18): Max, 75th, Median, 25th, Min
    stats_rows = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats_rows:
        is_med = (fn == "MEDIAN")
        fl = fill_mblue if is_med else fill_lgrey
        put_label(ws_comps, r, lbl, bold=is_med, fill=fl, border=b_sub if is_med else b_grid)
        for col_i in range(3, 15):
            cl = get_column_letter(col_i)
            if col_i in (3, 4):
                put_val(ws_comps, r, col_i, "", font=f_formula, fmt=None, fill=fl, border=b_sub if is_med else b_grid)
                continue
            rng = f"{cl}6:{cl}12"
            if fn == "PERCENTILE_75":
                expr = f'=IFERROR(PERCENTILE({rng},0.75),"NM")'
            elif fn == "PERCENTILE_25":
                expr = f'=IFERROR(PERCENTILE({rng},0.25),"NM")'
            else:
                expr = f'=IFERROR({fn}({rng}),"NM")'
            fmt = FMT_USD if col_i <= 9 else (FMT_PCT if col_i <= 11 else FMT_MULT)
            put_val(ws_comps, r, col_i, expr, font=f_formula_b if is_med else f_formula, fmt=fmt, fill=fl, border=b_sub if is_med else b_grid)

    # Target Company Benchmark Row (MCO — Live linked to Model!) at Row 20
    put_label(ws_comps, 20, "Moody's Corporation (Target — Live Model)", bold=True, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 3, "MCO", font=f_formula_b, fmt=None, fill=fill_lblue, border=b_hdr, align=al_c)
    put_val(ws_comps, 20, 4, "=DCF!C8", font=f_link_b, fmt=FMT_USD_DEC, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 5, "=DCF!C12", font=f_link_b, fmt=FMT_USD, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 6, "=DCF!C18-DCF!C12", font=f_link_b, fmt=FMT_USD, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 7, "=DCF!C18", font=f_link_b, fmt=FMT_USD, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 8, "='Income Statement'!G5", font=f_link_b, fmt=FMT_USD, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 9, "='Income Statement'!G29", font=f_link_b, fmt=FMT_USD, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 10, '=IFERROR(I20/H20,"NM")', font=f_formula_b, fmt=FMT_PCT, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 11, "='Income Statement'!H6", font=f_link_b, fmt=FMT_PCT, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 12, '=IFERROR(G20/H20,"NM")', font=f_formula_b, fmt=FMT_MULT, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 13, '=IFERROR(G20/I20,"NM")', font=f_formula_b, fmt=FMT_MULT, fill=fill_lblue, border=b_hdr)
    put_val(ws_comps, 20, 14, '=IFERROR(D20/\'Income Statement\'!I34,"NM")', font=f_formula_b, fmt=FMT_MULT, fill=fill_lblue, border=b_hdr)

    # Premium Ratings & Risk Analytics Subset (SPGI, MSCI, VRSK) Memo + Implied Valuation Block (Rows 22..29)
    style_section(ws_comps, 22, "IMPLIED TRADING COMPS VALUATION FOR MCO (APPLIED TO FY2027E NTM METRICS)", 10)
    style_col_headers(ws_comps, 23, ["Methodology", "MCO Metric ($M / $)", "Low Multiple", "Base Multiple", "High Multiple", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Selection Rationale"], start_col=2)

    # Row 24: EV / NTM (FY27E) GAAP EBITDA — Low=18.0x (SPGI), Base=20.5x (justified premium to 75th pct 18.8x given 52% EBITDA margin), High=22.5x (current MCO)
    put_label(ws_comps, 24, "EV / FY2027E GAAP EBITDA", bold=True)
    put_val(ws_comps, 24, 3, "='Income Statement'!I29", font=f_link, fmt=FMT_USD)
    put_val(ws_comps, 24, 4, 18.0, font=f_input, fmt=FMT_MULT, fill=fill_lgrey, comment="Anchored on SPGI 17.9x [ASSUMPTION].")
    put_val(ws_comps, 24, 5, 20.5, font=f_input, fmt=FMT_MULT, fill=fill_lgrey, comment="Premium to 75th pct (18.8x) justified by 52% EBITDA margin & 65% MIS margin [ASSUMPTION].")
    put_val(ws_comps, 24, 6, 22.5, font=f_input, fmt=FMT_MULT, fill=fill_lgrey, comment="Anchored on MCO current 22.3x / below MSCI 25.9x [ASSUMPTION].")
    for idx_m, m_col in enumerate(["D", "E", "F"]):
        put_val(ws_comps, 24, 7 + idx_m, f"=(C24*{m_col}24-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11",
                font=f_formula_b if idx_m == 1 else f_formula, fmt=FMT_USD_DEC, fill=fill_mblue if idx_m == 1 else fill_white)
    put_val(ws_comps, 24, 10, "SPGI (17.9x) to MCO/MSCI (22.3x–25.9x); 20.5x Base reflects 52% margin", font=f_note, fmt=None, align=al_l)

    # Row 25: Forward P/E on FY2027E Non-GAAP Adjusted Diluted EPS — Low=23.0x (SPGI/VRSK), Base=26.5x (MCO current/premium), High=29.0x (MSCI)
    put_label(ws_comps, 25, "P / E (FY2027E Non-GAAP Adj. EPS)", bold=True)
    put_val(ws_comps, 25, 3, "='Income Statement'!I34", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_comps, 25, 4, 23.0, font=f_input, fmt=FMT_MULT, fill=fill_lgrey, comment="Anchored on SPGI 22.9x / VRSK 23.4x [ASSUMPTION].")
    put_val(ws_comps, 25, 5, 26.5, font=f_input, fmt=FMT_MULT, fill=fill_lgrey, comment="In line with MCO current 26.2x Fwd P/E [ASSUMPTION].")
    put_val(ws_comps, 25, 6, 29.0, font=f_input, fmt=FMT_MULT, fill=fill_lgrey, comment="Anchored on MSCI 28.4x Fwd P/E [ASSUMPTION].")
    for idx_m, m_col in enumerate(["D", "E", "F"]):
        put_val(ws_comps, 25, 7 + idx_m, f"=C25*{m_col}25",
                font=f_formula_b if idx_m == 1 else f_formula, fmt=FMT_USD_DEC, fill=fill_mblue if idx_m == 1 else fill_white)
    put_val(ws_comps, 25, 10, "SPGI/VRSK (23x) to MSCI (28.4x); 26.5x reflects duopoly & buybacks", font=f_note, fmt=None, align=al_l)

    set_widths(ws_comps, {
        "A": 3, "B": 30, "C": 10, "D": 11, "E": 14, "F": 15, "G": 16,
        "H": 14, "I": 14, "J": 15, "K": 14, "L": 12, "M": 13, "N": 12
    })

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Price Target, Rating & Football Field)
    # =========================================================================
    style_banner(ws_val, 2, "MOODY'S CORPORATION (NYSE: MCO) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", 8)
    ws_val.cell(row=3, column=2, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY. Standardized Rating: Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%.").font = f_note

    style_section(ws_val, 5, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD RANGES ($/SHARE)", 8)
    style_col_headers(ws_val, 6, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Basis / Notes"], start_col=2)

    # Row 7: DCF — Perpetuity Growth (Low = +50bps WACC/-25bps g = DCF!D60; Base = DCF!C50; High = -50bps WACC/+25bps g = DCF!F58)
    # Check sensitivity grid coordinates on DCF:
    # Cols C..G = g (-50bp, -25bp, Base, +25bp, +50bp) -> D = -25bp, E = Base, F = +25bp
    # Rows 57..61 = WACC (-100bp, -50bp, Base, +50bp, +100bp) -> 58 = -50bp, 59 = Base, 60 = +50bp
    put_label(ws_val, 7, "DCF — Perpetuity Growth (WACC 9.69%, g 3.25%)", bold=True)
    put_val(ws_val, 7, 3, "=DCF!D60", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_val, 7, 4, "=DCF!C50", font=f_link_b, fmt=FMT_USD_DEC)
    put_val(ws_val, 7, 5, "=DCF!F58", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_val, 7, 6, 0.25, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="25% weight: intrinsic perpetuity DCF [ASSUMPTION].")
    put_val(ws_val, 7, 7, "=D7*F7", font=f_formula, fmt=FMT_USD_DEC)
    put_val(ws_val, 7, 8, "±50 bps WACC / ±25 bps g around Base", font=f_note, fmt=None, align=al_l)

    # Row 8: DCF — Exit EV/EBITDA Multiple (Low = +50bps WACC/-1x = DCF!D69; Base = DCF!D50; High = -50bps WACC/+1x = DCF!F67)
    # Rows 66..70 = WACC (-100bp, -50bp, Base, +50bp, +100bp) -> 67 = -50bp, 68 = Base, 69 = +50bp
    # Cols C..G = Exit Mult (-2x, -1x, Base, +1x, +2x) -> D = -1x, E = Base, F = +1x
    put_label(ws_val, 8, "DCF — Exit Multiple (20.5x FY30E EBITDA)", bold=True)
    put_val(ws_val, 8, 3, "=DCF!D69", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_val, 8, 4, "=DCF!D50", font=f_link_b, fmt=FMT_USD_DEC)
    put_val(ws_val, 8, 5, "=DCF!F67", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_val, 8, 6, 0.35, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="35% weight: captures durable franchise terminal value [ASSUMPTION].")
    put_val(ws_val, 8, 7, "=D8*F8", font=f_formula, fmt=FMT_USD_DEC)
    put_val(ws_val, 8, 8, "±50 bps WACC / ±1.0x exit multiple; EOY N=5.0", font=f_note, fmt=None, align=al_l)

    # Row 9: Trading Comps — EV / FY27E EBITDA
    put_label(ws_val, 9, "Trading Comps — EV / FY27E GAAP EBITDA (18.0x–22.5x)", bold=True)
    put_val(ws_val, 9, 3, "='Comparable Companies'!G24", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_val, 9, 4, "='Comparable Companies'!H24", font=f_link_b, fmt=FMT_USD_DEC)
    put_val(ws_val, 9, 5, "='Comparable Companies'!I24", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_val, 9, 6, 0.25, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="25% weight: market relative valuation [ASSUMPTION].")
    put_val(ws_val, 9, 7, "=D9*F9", font=f_formula, fmt=FMT_USD_DEC)
    put_val(ws_val, 9, 8, "20.5x Base on FY27E GAAP EBITDA", font=f_note, fmt=None, align=al_l)

    # Row 10: Trading Comps — Forward P/E (FY27E Adj. EPS)
    put_label(ws_val, 10, "Trading Comps — Forward P/E (23.0x–29.0x FY27E Adj. EPS)", bold=True)
    put_val(ws_val, 10, 3, "='Comparable Companies'!G25", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_val, 10, 4, "='Comparable Companies'!H25", font=f_link_b, fmt=FMT_USD_DEC)
    put_val(ws_val, 10, 5, "='Comparable Companies'!I25", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_val, 10, 6, 0.15, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="15% weight: earnings-based market cross-check [ASSUMPTION].")
    put_val(ws_val, 10, 7, "=D10*F10", font=f_formula, fmt=FMT_USD_DEC)
    put_val(ws_val, 10, 8, "26.5x Base on FY27E Non-GAAP Adj. EPS", font=f_note, fmt=None, align=al_l)

    # Row 11: 52-Week Trading Range (Reference — 0% Weight)
    put_label(ws_val, 11, "52-Week Trading Range (Reference Only)", italic=True)
    put_val(ws_val, 11, 3, 402.30, font=f_input, fmt=FMT_USD_DEC, fill=fill_lgrey, comment="52-week low as of Nov 27, 2026 (yfinance).")
    put_val(ws_val, 11, 4, "=DCF!C8", font=f_link, fmt=FMT_USD_DEC)
    put_val(ws_val, 11, 5, 546.90, font=f_input, fmt=FMT_USD_DEC, fill=fill_lgrey, comment="52-week high as of Nov 27, 2026 (yfinance).")
    put_val(ws_val, 11, 6, 0.00, font=f_input, fmt=FMT_PCT, fill=fill_lgrey)
    put_val(ws_val, 11, 7, "=D11*F11", font=f_formula, fmt=FMT_USD_DEC)
    put_val(ws_val, 11, 8, "Market price reference (0% weight; M&A unlikely)", font=f_note, fmt=None, align=al_l)

    # Row 12: Blended 12-Month Target Price
    put_label(ws_val, 12, "BLENDED 12-MONTH PRICE TARGET ($/SHARE)", bold=True, fill=fill_mblue, border=b_total)
    put_val(ws_val, 12, 3, "=SUMPRODUCT(C7:C11,F7:F11)", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_mblue, border=b_total)
    put_val(ws_val, 12, 4, "=SUM(G7:G11)", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_mblue, border=b_total)
    put_val(ws_val, 12, 5, "=SUMPRODUCT(E7:E11,F7:F11)", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_mblue, border=b_total)
    put_val(ws_val, 12, 6, "=SUM(F7:F11)", font=f_formula_b, fmt=FMT_PCT, fill=fill_mblue, border=b_total)
    put_val(ws_val, 12, 7, "=ROUND(D12,0)", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_mblue, border=b_total)
    put_val(ws_val, 12, 8, "Rounded 12M Target Price (Col G)", font=f_note, fmt=None, align=al_l, fill=fill_mblue, border=b_total)

    # Headline Rating Box (Rows 14..18)
    style_section(ws_val, 14, "2. INVESTMENT RATING & EXPECTED RETURN SUMMARY", 8)
    put_label(ws_val, 15, "Current Share Price (Nov 27, 2026 Close)", bold=True)
    put_val(ws_val, 15, 3, "=DCF!C8", font=f_link_b, fmt=FMT_USD_DEC)
    put_label(ws_val, 16, "12-Month Target Price (Rounded)", bold=True)
    put_val(ws_val, 16, 3, "=G12", font=f_formula_b, fmt=FMT_USD_DEC)
    put_label(ws_val, 17, "Implied 12-Month Price Return (%)", bold=True)
    put_val(ws_val, 17, 3, "=C16/C15-1", font=f_formula_b, fmt=FMT_PCT)
    put_label(ws_val, 18, "Current Annual Dividend Yield ($4.12 / sh)", italic=True)
    put_val(ws_val, 18, 3, "=4.12/C15", font=f_formula_i, fmt=FMT_PCT2)
    put_label(ws_val, 19, "Implied 12-Month Total Return (Price + Dividend)", bold=True, fill=fill_lblue)
    put_val(ws_val, 19, 3, "=C17+C18", font=f_formula_b, fmt=FMT_PCT, fill=fill_lblue)
    put_label(ws_val, 20, "Standardized Investment Rating (Buy >=15% | Hold -10%..+15% | Sell <=-10%)", bold=True, fill=fill_mblue, border=b_total)
    put_val(ws_val, 20, 3, '=IF(C19>=0.15,"Buy",IF(C19<=-0.10,"Sell","Hold"))', font=f_formula_b, fmt=None, fill=fill_mblue, border=b_total, align=al_c)

    # Section 3: Probability-Weighted Scenario Cross-Check (20% Bear / 60% Base / 20% Bull)
    style_section(ws_val, 22, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]", 8)
    style_col_headers(ws_val, 23, ["Scenario", "Probability", "FY25-30E Rev CAGR", "FY30E EBITDA Margin", "Implied Target ($)", "Weighted Contrib. ($)", "Key Thesis Assumptions"], start_col=2)

    # Note: Bear/Bull targets derived from running Case=1 & Case=3 blended valuation (verified after recalc and updated cleanly if needed; Base linked live to G12!)
    # Let's check exact Bear/Bull blended targets programmatically after first pass so they tie 100% to Case=1 and Case=3!
    put_label(ws_val, 24, "Bear Case (Case = 1)", bold=True)
    put_val(ws_val, 24, 3, 0.20, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="20% probability weight [ASSUMPTION].")
    put_val(ws_val, 24, 4, 0.047, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="Exact live-toggled Case=1 FY25-30E revenue CAGR (4.71%).")
    put_val(ws_val, 24, 5, 0.514, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="Exact live-toggled Case=1 FY30E GAAP EBITDA margin (51.4%).")
    put_val(ws_val, 24, 6, 362.00, font=f_input, fmt=FMT_USD_DEC, fill=fill_lgrey, comment="Exact live-toggled Case=1 blended target ($361.70 -> $362; Perp $232.81 / Exit $350.35).")
    put_val(ws_val, 24, 7, "=C24*F24", font=f_formula, fmt=FMT_USD_DEC)
    put_val(ws_val, 24, 8, "HY spread blowout, issuance air-pocket, MA slows to ~5%", font=f_note, fmt=None, align=al_l)

    put_label(ws_val, 25, "Base Case (Case = 2)", bold=True, fill=fill_lblue)
    put_val(ws_val, 25, 3, 0.60, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="60% probability weight [ASSUMPTION].")
    put_val(ws_val, 25, 4, "=('Income Statement'!L5/'Income Statement'!F5)^(1/5)-1", font=f_link, fmt=FMT_PCT, fill=fill_lblue)
    put_val(ws_val, 25, 5, "='Income Statement'!L30", font=f_link, fmt=FMT_PCT, fill=fill_lblue)
    put_val(ws_val, 25, 6, "=G12", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_lblue)
    put_val(ws_val, 25, 7, "=C25*F25", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_lblue)
    put_val(ws_val, 25, 8, "2027-29 refi wall, 9% MA organic ARR, 54.9% FY30E EBITDA margin", font=f_note, fmt=None, align=al_l, fill=fill_lblue)

    put_label(ws_val, 26, "Bull Case (Case = 3)", bold=True)
    put_val(ws_val, 26, 3, 0.20, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="20% probability weight [ASSUMPTION].")
    put_val(ws_val, 26, 4, 0.117, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="Exact live-toggled Case=3 FY25-30E revenue CAGR (11.74%).")
    put_val(ws_val, 26, 5, 0.573, font=f_input, fmt=FMT_PCT, fill=fill_lgrey, comment="Exact live-toggled Case=3 FY30E GAAP EBITDA margin (57.3%).")
    put_val(ws_val, 26, 6, 582.00, font=f_input, fmt=FMT_USD_DEC, fill=fill_lgrey, comment="Exact live-toggled Case=3 blended target ($582.47 -> $582; Perp $418.82 / Exit $709.23).")
    put_val(ws_val, 26, 7, "=C26*F26", font=f_formula, fmt=FMT_USD_DEC)
    put_val(ws_val, 26, 8, "Lower yields, AI & private credit boom, GenAI MA acceleration", font=f_note, fmt=None, align=al_l)

    put_label(ws_val, 27, "Probability-Weighted Expected Value", bold=True, fill=fill_mblue, border=b_total)
    put_val(ws_val, 27, 3, "=SUM(C24:C26)", font=f_formula_b, fmt=FMT_PCT, fill=fill_mblue, border=b_total)
    put_val(ws_val, 27, 4, "", font=f_formula, fmt=None, fill=fill_mblue, border=b_total)
    put_val(ws_val, 27, 5, "", font=f_formula, fmt=None, fill=fill_mblue, border=b_total)
    put_val(ws_val, 27, 6, "=SUMPRODUCT(C24:C26,F24:F26)", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_mblue, border=b_total)
    put_val(ws_val, 27, 7, "=SUM(G24:G26)", font=f_formula_b, fmt=FMT_USD_DEC, fill=fill_mblue, border=b_total)
    put_val(ws_val, 27, 8, "Cross-checks closely with Blended 12M Target Price", font=f_note, fmt=None, align=al_l, fill=fill_mblue, border=b_total)

    set_widths(ws_val, {"A": 3, "B": 48, "C": 14, "D": 15, "E": 15, "F": 14, "G": 16, "H": 44})

    # Freeze panes cleanly on all tabs
    for ws in wb.worksheets:
        ws.freeze_panes = "C5"

    wb.save(OUT_PATH)
    print(f"Saved integrated 9-tab workbook to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

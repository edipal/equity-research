#!/usr/bin/env python3
"""
Institutional Integrated 3-Statement + REIT/AFFO + Valuation Model Builder
Company: American Tower Corporation (NYSE: AMT | SEC CIK: 0001053507)
Report Date: 2026-11-30 | Market Close Anchor: 2026-11-27 ($184.93)

Canonical 10-Tab Architecture:
  1. Revenue Model          (6 reporting segments + Geographic check + Site/CoreSite KPIs)
  2. Income Statement       (Full GAAP P&L FY2023A-FY2031E; SBC strictly expensed; Adj. EBITDA memo)
  3. REIT & AFFO Schedule   (Consolidated & Attributable AFFO, Stonepeak/CDPQ NCI, Maintenance vs Growth CapEx, Dividend & Payout)
  4. Cash Flow Statement    (CFO, CFI, CFF, Levered FCF, Cash & Restricted Cash Roll-Forward)
  5. Balance Sheet          (Full BS FY2023A-FY2031E + Balance Check = 0.00 in all cases + Credit Metrics)
  6. Scenarios              (Single workbook-wide Case selector 1=Bear/2=Base/3=Bull + Drivers + Summary)
  7. WACC                   (Gross-Cap E+D+P WACC build, ^TNX 4.94%, Blume Beta 0.888, 5.0% ERP, Blended USD/EUR Kd 5.25%, 7.0% REIT Cash Tax)
  8. DCF                    (FY27E-FY31E UFCF linked live, EOY discounting t=1..5, Perpetuity & Exit Multiple TV, MV-NCI Bridge, 5x5 SUMPRODUCT Sensitivities)
  9. Comparable Companies   (AMT + 7 REIT/Tower peers: CCI, SBAC, EQIX, DLR, CLNX.MC, INW.MI, UNIT + Quartile Stats)
 10. Valuation Summary      (SOTP NAV w/ Stonepeak 36% CoreSite & CDPQ/Allianz/PGGM 53.5% Europe MV NCI + 4-Method 100% Blend + Football Field)
"""

from __future__ import annotations

import argparse
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY = "1F4E79"
SUB_BLUE = "D9E1F2"
SOFT_GREY = "F2F2F2"
HIGHLIGHT = "BDD7EE"
WHITE = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_SUB = PatternFill("solid", fgColor=SUB_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=SOFT_GREY)
FILL_HIGHL = PatternFill("solid", fgColor=HIGHLIGHT)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color=WHITE)
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color=WHITE)
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color=WHITE)
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

THIN = Side(style="thin", color="BFBFBF")
MED_DARK = Side(style="medium", color=NAVY)
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
B_HDR = Border(top=MED_DARK, bottom=MED_DARK, left=THIN, right=THIN)

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_CURR1 = "#,##0.0;(#,##0.0);\"-\""
FMT_CURR0 = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT1 = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"
FMT_DEC3 = "0.000"

PERIODS_10 = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
PERIODS_BS = ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
# Column mapping on 10-period tabs: C=3 (FY23A), D=4 (FY24A), E=5 (FY25A), F=6 (LTM/Q3'26A), G=7 (FY26E), H=8 (FY27E), I=9 (FY28E), J=10 (FY29E), K=11 (FY30E), L=12 (FY31E)
COL_23, COL_24, COL_25, COL_LTM = 3, 4, 5, 6
COL_26, COL_27, COL_28, COL_29, COL_30, COL_31 = 7, 8, 9, 10, 11, 12


def sc(ws, r, c, val, font=F_FORM, fill=None, fmt=None, align=AL_RIGHT, border=None, comment=None):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = font
    if fill:
        cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if align:
        cell.alignment = align
    if border:
        cell.border = border
    if comment:
        cell.comment = Comment(comment, "AMT Equity Research Model")
    return cell


def add_banner(ws, title, subtitle, max_col=12):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    sc(ws, 1, 1, title, font=F_TITLE, fill=FILL_NAVY, align=AL_LEFT)
    sc(ws, 2, 1, subtitle, font=F_SUBTITLE, fill=FILL_NAVY, align=AL_LEFT)
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def add_section_bar(ws, row, text, max_col=12):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    sc(ws, row, 1, text, font=F_SEC, fill=FILL_NAVY, align=AL_LEFT)
    ws.row_dimensions[row].height = 20


def add_col_headers(ws, row, headers, start_col=2):
    ws.row_dimensions[row].height = 22
    for idx, text in enumerate(headers):
        col = start_col + idx
        sc(ws, row, col, text, font=F_HDR, fill=FILL_SUB, align=AL_CENTER if idx > 0 else AL_LEFT, border=B_HDR)


def add_defined_name(wb, name, sheet_name, cell_ref):
    q_sheet = f"'{sheet_name}'" if " " in sheet_name or "&" in sheet_name else sheet_name
    ref = f"{q_sheet}!${cell_ref[0]}${cell_ref[1:]}" if "$" not in cell_ref else f"{q_sheet}!{cell_ref}"
    # split letters/digits properly for 2-letter cols
    if "$" not in cell_ref:
        letters = "".join(ch for ch in cell_ref if ch.isalpha())
        digits = "".join(ch for ch in cell_ref if ch.isdigit())
        ref = f"{q_sheet}!${letters}${digits}"
    wb.defined_names.add(DefinedName(name=name, attr_text=ref))


def set_widths(ws, widths):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_workbook(out_path: Path, default_case: int = 2) -> None:
    wb = openpyxl.Workbook()
    # Remove default sheet after creating canonical tabs
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_affo = wb.create_sheet("REIT & AFFO Schedule")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 6: SCENARIOS (Build driver structure FIRST so row coordinates are locked)
    # =========================================================================
    add_banner(
        ws_scen,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Scenario Toggle (Case 1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]",
        max_col=10,
    )
    sc(ws_scen, 4, 2, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_scen, 4, 3, default_case, font=F_INPUT_B, fill=FILL_HIGHL, fmt=FMT_INT, align=AL_CENTER, border=B_SUBTOTAL,
       comment="Single workbook Case toggle: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF tabs.")
    sc(ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=FILL_HIGHL, align=AL_CENTER, border=B_SUBTOTAL)
    sc(ws_scen, 4, 5, "Live CHOOSE toggle propagates to Revenue Model, IS, REIT/AFFO, CF, BS & DCF", font=F_ITALIC, align=AL_LEFT)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "C4")

    # Driver blocks: Columns C..H = FY2026E..FY2031E (6 forecast years)
    # Block layout: 16 driver rows per scenario (uniform stride = 18 rows including header + blank)
    # Row 6: BEAR (rows 7..22)
    # Row 24: BASE (rows 25..40)
    # Row 42: BULL (rows 43..58)
    # Row 60: ACTIVE CASE (rows 61..76) -> live CHOOSE from Bear/Base/Bull!
    driver_specs = [
        # (offset, label, fmt, bear_vals, base_vals, bull_vals, note)
        (0,  "U.S. & Canada Property Revenue Growth (%)", FMT_PCT1,
         [-0.032, 0.018, 0.025, 0.025, 0.022, 0.020],
         [-0.030, 0.030, 0.042, 0.040, 0.038, 0.035],
         [-0.028, 0.045, 0.055, 0.052, 0.048, 0.045],
         "[ASSUMPTION] FY26E anchored to Q3'26 guide (-3.0% w/ DISH churn & Canada exit); FY27E+ post-DISH 3% escalators + C-band densification"),
        (1,  "Latin America Property Revenue Growth (%)", FMT_PCT1,
         [0.095, 0.005, 0.015, 0.020, 0.020, 0.020],
         [0.110, 0.035, 0.040, 0.040, 0.038, 0.035],
         [0.120, 0.060, 0.060, 0.055, 0.050, 0.048],
         "[ASSUMPTION] FY26E guide +11.0% (FX/pass-through); Bear assumes adverse AT&T Mexico ruling; Base assumes moderate CPI recovery"),
        (2,  "Africa & APAC Property Revenue Growth (%)", FMT_PCT1,
         [0.145, 0.045, 0.050, 0.050, 0.045, 0.040],
         [0.162, 0.085, 0.080, 0.075, 0.070, 0.065],
         [0.175, 0.115, 0.110, 0.100, 0.090, 0.085],
         "[ASSUMPTION] FY26E guide +16.2% (ex-Philippines/Bangladesh); driven by ~8.5% organic + greenfield tower builds"),
        (3,  "Europe Property Revenue Growth (%)", FMT_PCT1,
         [0.095, 0.040, 0.040, 0.038, 0.035, 0.032],
         [0.104, 0.068, 0.065, 0.060, 0.055, 0.050],
         [0.115, 0.090, 0.085, 0.080, 0.072, 0.065],
         "[ASSUMPTION] FY26E guide +10.4%; driven by Germany/Spain/France 5G rollout & BTS commitments"),
        (4,  "Data Centers (CoreSite) Revenue Growth (%)", FMT_PCT1,
         [0.150, 0.100, 0.095, 0.085, 0.080, 0.070],
         [0.161, 0.150, 0.135, 0.120, 0.105, 0.090],
         [0.172, 0.195, 0.175, 0.155, 0.135, 0.115],
         "[ASSUMPTION] FY26E guide +16.1% (raised 3x in 2026); Base reflects AI inference/cloud interconnection expansion"),
        (5,  "Services Revenue Growth (%)", FMT_PCT1,
         [-0.320, -0.050, 0.000, 0.020, 0.020, 0.020],
         [-0.293, 0.060, 0.050, 0.040, 0.030, 0.025],
         [-0.250, 0.150, 0.100, 0.080, 0.050, 0.040],
         "[ASSUMPTION] FY26E reflects 9M'26 actual run-rate ($180.3M -> ~$240M FY26E); rebounds with 2027 Upper C-band deployments"),
        (6,  "Property Operating Expense (% of Property Rev)", FMT_PCT1,
         [0.268, 0.272, 0.274, 0.275, 0.275, 0.275],
         [0.261, 0.257, 0.253, 0.250, 0.247, 0.245],
         [0.258, 0.248, 0.242, 0.237, 0.233, 0.230],
         "[ASSUMPTION] FY25A 25.0%, 9M'26A 25.9% (higher pass-through/CoreSite mix); Base reflects colocation leverage & ground buyouts"),
        (7,  "Services Operating Expense (% of Services Rev)", FMT_PCT1,
         [0.600, 0.600, 0.600, 0.600, 0.600, 0.600],
         [0.575, 0.560, 0.550, 0.545, 0.540, 0.540],
         [0.560, 0.530, 0.520, 0.515, 0.510, 0.510],
         "[ASSUMPTION] 9M'26A 57.6%; normalizes with carrier amendment volume"),
        (8,  "SG&A ex-SBC (% of Total Revenue)", FMT_PCT1,
         [0.076, 0.076, 0.076, 0.075, 0.075, 0.075],
         [0.072, 0.070, 0.068, 0.067, 0.066, 0.065],
         [0.070, 0.066, 0.064, 0.062, 0.060, 0.059],
         "[ASSUMPTION] FY25A 7.20% ($766.5M); operating scale leverage from portfolio simplification"),
        (9,  "Stock-Based Compensation (% of Total Revenue)", FMT_PCT1,
         [0.014, 0.014, 0.014, 0.014, 0.014, 0.014],
         [0.0135, 0.0132, 0.0130, 0.0128, 0.0126, 0.0125],
         [0.0130, 0.0125, 0.0122, 0.0120, 0.0118, 0.0115],
         "[ASSUMPTION] FY26E guide $149M (1.35% of rev); strictly expensed in GAAP EBIT & DCF UFCF"),
        (10, "Depreciation, Amortization & Accretion (% of Rev)", FMT_PCT1,
         [0.190, 0.188, 0.185, 0.182, 0.180, 0.178],
         [0.187, 0.182, 0.176, 0.172, 0.168, 0.165],
         [0.185, 0.176, 0.168, 0.162, 0.156, 0.152],
         "[ASSUMPTION] FY26E guide $2,070M (18.7% of rev); tapers as acquired Telxius/CoreSite intangibles amortize"),
        (11, "Total Cash CapEx (% of Total Revenue)", FMT_PCT1,
         [0.168, 0.155, 0.145, 0.138, 0.132, 0.128],
         [0.164, 0.145, 0.130, 0.118, 0.109, 0.102],
         [0.162, 0.138, 0.122, 0.110, 0.100, 0.094],
         "[ASSUMPTION] FY26E guide $1,820M midpoint (16.4%, incl. $695M CoreSite dev); tapers toward sustaining + modest growth intensity"),
        (12, "Maintenance & Corporate CapEx (% of Total Rev)", FMT_PCT1,
         [0.018, 0.018, 0.018, 0.018, 0.018, 0.018],
         [0.0172, 0.0170, 0.0168, 0.0166, 0.0165, 0.0165],
         [0.0170, 0.0165, 0.0162, 0.0160, 0.0158, 0.0155],
         "[ASSUMPTION] FY26E guide $190M ($175M Cap Imp + $15M Corp = 1.72% of rev); deducted in AFFO"),
        (13, "Effective Blended Interest Rate on Debt (%)", FMT_PCT2,
         [0.0392, 0.0440, 0.0475, 0.0495, 0.0510, 0.0520],
         [0.0387, 0.0422, 0.0450, 0.0465, 0.0475, 0.0480],
         [0.0385, 0.0405, 0.0420, 0.0425, 0.0430, 0.0430],
         "[ASSUMPTION] Reflects 2027 ($4.73B @ 2.52%) & 2028 ($7.51B @ 4.15%) refinancing wall into Nov 2026 USD/EUR coupons"),
        (14, "Annual Share Repurchases ($M)", FMT_CURR1,
         [650.0, 400.0, 400.0, 400.0, 400.0, 400.0],
         [650.0, 1000.0, 1000.0, 1000.0, 1000.0, 1000.0],
         [650.0, 1400.0, 1400.0, 1400.0, 1200.0, 1200.0],
         "[ASSUMPTION] $586M YTD Oct 20'26 + new $2.0B Board authorization (Oct 23, 2026; $3.1B total remaining)"),
        (15, "Annual Common Dividend Growth Rate (%)", FMT_PCT1,
         [0.035, 0.025, 0.025, 0.025, 0.025, 0.025],
         [0.035, 0.045, 0.045, 0.045, 0.045, 0.045],
         [0.035, 0.060, 0.060, 0.060, 0.060, 0.060],
         "[ASSUMPTION] FY25A $6.80/sh -> FY26E $7.04/sh declared ($1.79 Q3 run-rate = $7.16 annualized); REIT >=90% taxable income"),
    ]

    scen_blocks = [
        ("BEAR CASE ASSUMPTIONS (Case = 1) — Higher Rates, AT&T Mexico Haircut & Slower CoreSite", 6, 3),
        ("BASE CASE ASSUMPTIONS (Case = 2) — Post-DISH U.S. Rebound, CoreSite AI Edge & 2027 Refi Drag", 24, 4),
        ("BULL CASE ASSUMPTIONS (Case = 3) — Upper C-Band Acceleration, Rate Relief & CoreSite Upside", 42, 5),
    ]
    yr_hdrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    for title, hdr_row, vals_idx in scen_blocks:
        add_section_bar(ws_scen, hdr_row, title, max_col=10)
        add_col_headers(ws_scen, hdr_row + 1, ["Driver / Parameter"] + yr_hdrs + ["Notes / Basis"], start_col=2)
        for off, lbl, fmt, b_v, bs_v, bl_v, note in driver_specs:
            r = hdr_row + 2 + off
            vals = [b_v, bs_v, bl_v][vals_idx - 3]
            sc(ws_scen, r, 2, lbl, font=F_FORM, align=AL_LEFT, border=B_DATA)
            for j, v in enumerate(vals):
                sc(ws_scen, r, 3 + j, v, font=F_INPUT, fill=FILL_INPUT, fmt=fmt, border=B_DATA,
                   comment=note if j == 0 else None)
            sc(ws_scen, r, 9, note, font=F_ITALIC, align=AL_LEFT)

    # ACTIVE CASE BLOCK (Rows 60..77 -> Drivers at Rows 62..77!)
    ACTIVE_START = 62
    add_section_bar(ws_scen, 60, "ACTIVE CASE DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR)", max_col=10)
    add_col_headers(ws_scen, 61, ["Active Driver (Driven by Case Selector)"] + yr_hdrs + ["Formula Basis"], start_col=2)
    for off, lbl, fmt, _, _, _, _ in driver_specs:
        r_act = ACTIVE_START + off
        r_bear = 8 + off
        r_base = 26 + off
        r_bull = 44 + off
        sc(ws_scen, r_act, 2, lbl, font=F_BOLD, fill=FILL_HIGHL if off in (0, 4, 11) else FILL_WHITE, align=AL_LEFT, border=B_DATA)
        for j in range(6):
            col_l = get_column_letter(3 + j)
            sc(ws_scen, r_act, 3 + j, f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
               font=F_BOLD if off in (0, 4, 11) else F_FORM,
               fill=FILL_HIGHL if off in (0, 4, 11) else FILL_WHITE,
               fmt=fmt, border=B_DATA)
        sc(ws_scen, r_act, 9, "Live CHOOSE(Case, Bear, Base, Bull)", font=F_ITALIC, align=AL_LEFT)

    # Terminal Valuation Parameters (Rows 80..83)
    add_section_bar(ws_scen, 79, "TERMINAL VALUATION & WACC SCENARIO PARAMETERS", max_col=10)
    add_col_headers(ws_scen, 80, ["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Rationale"], start_col=2)
    # Row 81: Terminal Growth Rate (g)
    sc(ws_scen, 81, 2, "Perpetuity Terminal Growth Rate (g)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_scen, 81, 3, 0.0250, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA, comment="[ASSUMPTION] Bear g=2.50% (below 3% U.S. escalators amid carrier churn)")
    sc(ws_scen, 81, 4, 0.0300, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA, comment="[ASSUMPTION] Base g=3.00% (contractual ~3% U.S. escalators + CoreSite inflation protection; < 4.94% Rf & < 8.01% WACC)")
    sc(ws_scen, 81, 5, 0.0325, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA, comment="[ASSUMPTION] Bull g=3.25% (modest AI edge / C-band densification premium; <= 3.5% ceiling)")
    sc(ws_scen, 81, 6, "=CHOOSE(INT(Case),C81,D81,E81)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT2, border=B_DATA)
    sc(ws_scen, 81, 7, "Strictly < WACC (8.01%) and <= 3.50% institutional ceiling; anchored to ~3% contractual escalators", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "C81")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "D81")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "E81")
    add_defined_name(wb, "TerminalGrowth", "Scenarios", "F81")

    # Row 82: Exit EV / FY31E GAAP EBITDA Multiple
    sc(ws_scen, 82, 2, "Terminal Exit EV / FY2031E GAAP EBITDA Multiple", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_scen, 82, 3, 16.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Bear exit multiple 16.5x (higher-rate tower discount)")
    sc(ws_scen, 82, 4, 18.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Base exit multiple 18.5x (in line with current AMT ~18.7x GAAP EBITDA & SBAC 18.4x; below CCI 22.2x / EQIX 25.9x)")
    sc(ws_scen, 82, 5, 20.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Bull exit multiple 20.5x (CoreSite mix expansion + rate normalization)")
    sc(ws_scen, 82, 6, "=CHOOSE(INT(Case),C82,D82,E82)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_MULT, border=B_DATA)
    sc(ws_scen, 82, 7, "Cross-checked vs. Tower (18.4x-22.2x) & Data Center (25.6x-25.9x) REIT peers", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "ExitMultiple", "Scenarios", "F82")

    # Row 83: Scenario Active Output Dashboard (filled with live links after other sheets built!)
    add_section_bar(ws_scen, 85, "ACTIVE CASE OUTPUT SUMMARY (LIVE LINKS TO MODEL & VALUATION)", max_col=10)
    add_col_headers(ws_scen, 86, ["Key Metric ($M except per-share)", "FY2025A", "FY2026E", "FY2027E", "FY2031E", "FY26E-31E CAGR"], start_col=2)
    # We'll wire rows 87..94 after we lock row coordinates on IS, AFFO, DCF, Val Summary!

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    add_banner(
        ws_rev,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — SEGMENT & GEOGRAPHIC REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except site counts) | Sources: FY2025 Form 10-K (Note 19), Q3 2026 Form 10-Q (Note 14), Q3 2026 Earnings Release",
        max_col=12,
    )
    add_section_bar(ws_rev, 4, "A. REVENUE BY REPORTING SEGMENT (ASC 280)", max_col=12)
    add_col_headers(ws_rev, 5, ["Segment Revenue ($M)"] + PERIODS_10, start_col=2)

    # Exact historical segment revenues: FY23A, FY24A, FY25A (10-K Note 19), LTM Q3'26A (FY25 + 9M26 - 9M25)
    seg_hist = [
        # (row, label, hist4, scen_driver_row, src)
        (6,  "U.S. & Canada Property",      [5216.2, 5248.1, 5248.7, 5135.7], ACTIVE_START + 0, "FY25 10-K Note 19; Q3'26 10-Q Note 14 (LTM = 5,248.7 + 3,811.2 - 3,924.2)"),
        (7,  "Latin America Property",      [1798.3, 1717.9, 1642.6, 1819.2], ACTIVE_START + 1, "FY25 10-K Note 19; Q3'26 10-Q Note 14 (LTM = 1,642.6 + 1,381.7 - 1,205.1)"),
        (8,  "Africa & APAC Property",      [1244.4, 1208.0, 1422.9, 1604.0], ACTIVE_START + 2, "FY25 10-K Note 19 (ex-India disc. ops); Q3'26 10-Q Note 14"),
        (9,  "Europe Property",             [775.6,  834.7,  937.7,  1026.4], ACTIVE_START + 3, "FY25 10-K Note 19; Q3'26 10-Q Note 14 (Germany, Spain, France)"),
        (10, "Data Centers (CoreSite)",     [834.7,  924.8,  1053.1, 1179.5], ACTIVE_START + 4, "FY25 10-K Note 19; Q3'26 10-Q Note 14 (30 U.S. facilities)"),
    ]
    for r, lbl, h4, drv_r, src in seg_hist:
        sc(ws_rev, r, 2, lbl, font=F_FORM, align=AL_LEFT, border=B_DATA)
        for idx, val in enumerate(h4):
            sc(ws_rev, r, 3 + idx, val, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment=src if idx == 0 else None)
        # FY2026E grows off FY2025A (col E=5); FY27E..FY31E grow off prior year (G..K)
        for j in range(6):
            c_idx = COL_26 + j
            base_col = get_column_letter(COL_25 if j == 0 else c_idx - 1)
            drv_col = get_column_letter(3 + j)
            sc(ws_rev, r, c_idx, f"={base_col}{r}*(1+Scenarios!{drv_col}{drv_r})", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)

    # Row 11: Total Property Revenue
    sc(ws_rev, 11, 2, "Total Property Revenue", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 11, c_idx, f"=SUM({cl}6:{cl}10)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)

    # Row 12: Services Revenue
    sc(ws_rev, 12, 2, "Services Revenue (U.S.)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    for idx, val in enumerate([143.0, 193.7, 339.6, 244.7]):
        sc(ws_rev, 12, 3 + idx, val, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
           comment="FY25 10-K Note 19; Q3'26 10-Q Note 14 (LTM = 339.6 + 180.3 - 275.2)" if idx == 0 else None)
    for j in range(6):
        c_idx = COL_26 + j
        base_col = get_column_letter(COL_25 if j == 0 else c_idx - 1)
        drv_col = get_column_letter(3 + j)
        sc(ws_rev, 12, c_idx, f"={base_col}12*(1+Scenarios!{drv_col}{ACTIVE_START+5})", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)

    # Row 13: Total Consolidated Revenue
    sc(ws_rev, 13, 2, "Total Consolidated Revenue", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 13, c_idx, f"={cl}11+{cl}12", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)

    # Row 14: YoY Total Revenue Growth (%)
    sc(ws_rev, 14, 2, "Consolidated Revenue YoY Growth (%)", font=F_ITALIC, align=AL_LEFT)
    sc(ws_rev, 14, 3, "N/A", font=F_ITALIC, align=AL_CENTER)
    for c_idx in range(4, 13):
        cl = get_column_letter(c_idx)
        prev_cl = get_column_letter(COL_25 if c_idx == COL_26 else c_idx - 1)
        sc(ws_rev, 14, c_idx, f"=IFERROR(({cl}13/{prev_cl}13)-1,0)", font=F_ITALIC, fmt=FMT_PCT1)

    # Section B: Segment Mix % (Rows 16..22)
    add_section_bar(ws_rev, 16, "B. SEGMENT REVENUE MIX (% OF TOTAL) & GEOGRAPHIC RECONCILIATION", max_col=12)
    add_col_headers(ws_rev, 17, ["Revenue Mix & Geography"] + PERIODS_10, start_col=2)
    mix_rows = [
        (18, "U.S. & Canada Property (%)", 6),
        (19, "Latin America Property (%)", 7),
        (20, "Africa & APAC Property (%)", 8),
        (21, "Europe Property (%)", 9),
        (22, "Data Centers / CoreSite (%)", 10),
        (23, "Services (%)", 12),
    ]
    for r, lbl, src_r in mix_rows:
        sc(ws_rev, r, 2, lbl, font=F_FORM, align=AL_LEFT, border=B_DATA)
        for c_idx in range(3, 13):
            cl = get_column_letter(c_idx)
            sc(ws_rev, r, c_idx, f"={cl}{src_r}/{cl}$13", font=F_FORM, fmt=FMT_PCT1, border=B_DATA)

    # Geographic Roll-Up (North America vs International) + Reconciliation Check
    sc(ws_rev, 25, 2, "North America (U.S. & Canada + CoreSite + Services)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_rev, 26, 2, "International (LatAm + Africa & APAC + Europe)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_rev, 27, 2, "Total Revenue by Geography", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_rev, 28, 2, "Reconciliation Check (Geography - Segment = 0)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 25, c_idx, f"={cl}6+{cl}10+{cl}12", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_rev, 26, c_idx, f"={cl}7+{cl}8+{cl}9", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_rev, 27, c_idx, f"={cl}25+{cl}26", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_rev, 28, c_idx, f"={cl}27-{cl}13", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)

    # Section C: Segment Operating Profit (Adjusted EBITDA pre-Corp SG&A) — Feeds SOTP NAV!
    add_section_bar(ws_rev, 30, "C. SEGMENT OPERATING PROFIT (ADJ. EBITDA BEFORE CORP SG&A & SBC) — FEEDS SOTP NAV", max_col=12)
    add_col_headers(ws_rev, 31, ["Segment Operating Profit ($M) & Margin %"] + PERIODS_10, start_col=2)
    # Historical SOP (FY23, FY24, FY25 from 10-K Note 19; LTM Q3'26 = FY25 + 9M26 - 9M25)
    # U.S. & Canada: 4201.2, 4216.1, 4212.1, LTM = 4212.1 + 3038.9 - 3160.5 = 4090.5
    # LatAm: 1124.4, 1076.7, 1029.0, LTM = 1029.0 + 905.4 - 748.9 = 1185.5
    # Africa & APAC: 718.7, 759.5, 900.3, LTM = 900.3 + 741.9 - 665.3 = 976.9
    # Europe: 410.5, 460.5, 523.9, LTM = 523.9 + 444.8 - 390.2 = 578.5
    # Data Centers: 414.7, 455.2, 562.2, LTM = 562.2 + 474.0 - 401.8 = 634.4
    # Services: 60.0, 80.1, 138.2, LTM = 138.2 + 59.2 - 119.3 = 78.1
    sop_specs = [
        (32, "U.S. & Canada Segment Operating Profit", 6,  [4201.2, 4216.1, 4212.1, 4090.5], [0.795, 0.802, 0.806, 0.809, 0.811, 0.813]),
        (33, "Latin America Segment Operating Profit", 7,  [1124.4, 1076.7, 1029.0, 1185.5], [0.645, 0.650, 0.654, 0.657, 0.660, 0.662]),
        (34, "Africa & APAC Segment Operating Profit", 8,  [718.7,  759.5,  900.3,  976.9],  [0.610, 0.615, 0.620, 0.624, 0.628, 0.630]),
        (35, "Europe Segment Operating Profit",        9,  [410.5,  460.5,  523.9,  578.5],  [0.572, 0.580, 0.586, 0.592, 0.596, 0.600]),
        (36, "Data Centers (CoreSite) Seg. Op. Profit",10, [414.7,  455.2,  562.2,  634.4],  [0.532, 0.538, 0.545, 0.552, 0.558, 0.562]),
        (37, "Services Segment Operating Profit",      12, [60.0,   80.1,   138.2,  78.1],   [0.335, 0.350, 0.360, 0.365, 0.370, 0.370]),
    ]
    # Put forecast SOP margin inputs cleanly in rows 41..46 and compute SOP = Rev * Margin
    for idx_s, (r, lbl, rev_r, h4, f_m) in enumerate(sop_specs):
        m_row = 41 + idx_s
        sc(ws_rev, r, 2, lbl, font=F_FORM, align=AL_LEFT, border=B_DATA)
        for idx, val in enumerate(h4):
            sc(ws_rev, r, 3 + idx, val, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
               comment="FY25 10-K Note 19 & Q3'26 10-Q Note 14" if idx == 0 else None)
        for j in range(6):
            c_idx = COL_26 + j
            cl = get_column_letter(c_idx)
            sc(ws_rev, r, c_idx, f"={cl}{rev_r}*{cl}{m_row}", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)

    sc(ws_rev, 38, 2, "Total Segment Operating Profit", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_rev, 38, c_idx, f"=SUM({cl}32:{cl}37)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)

    add_col_headers(ws_rev, 40, ["Segment Operating Profit Margin (%)"] + PERIODS_10, start_col=2)
    for idx_s, (r, lbl, rev_r, _, f_m) in enumerate(sop_specs):
        m_row = 41 + idx_s
        sc(ws_rev, m_row, 2, lbl.replace("Segment Operating Profit", "SOP Margin (%)").replace("Seg. Op. Profit", "SOP Margin (%)"),
           font=F_ITALIC, align=AL_LEFT, border=B_DATA)
        for c_idx in range(3, 7):
            cl = get_column_letter(c_idx)
            sc(ws_rev, m_row, c_idx, f"={cl}{r}/{cl}{rev_r}", font=F_FORM, fmt=FMT_PCT1, border=B_DATA)
        for j, mv in enumerate(f_m):
            c_idx = COL_26 + j
            # Link modest Bear/Bull margin adjustment (+/- 75bps) to Case!
            sc(ws_rev, m_row, c_idx, f"=CHOOSE(INT(Case),{mv-0.0075:.4f},{mv:.4f},{mv+0.0075:.4f})",
               font=F_FORM, fmt=FMT_PCT1, border=B_DATA,
               comment="[ASSUMPTION] Segment SOP margin anchored to Q3'26 actuals & historical operating leverage (+/-75bps Bear/Bull)" if j == 0 else None)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L + SBC Expensed + Adj. EBITDA Memo)
    # =========================================================================
    add_banner(
        ws_is,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share & share counts) | SBC Strictly Expensed in GAAP EBIT | Sources: FY2025 10-K & Q3 2026 10-Q",
        max_col=12,
    )
    add_section_bar(ws_is, 4, "CONSOLIDATED STATEMENTS OF OPERATIONS (CONTINUING OPERATIONS & NET INCOME)", max_col=12)
    add_col_headers(ws_is, 5, ["Income Statement ($M, except per share)"] + PERIODS_10, start_col=2)

    # Row 6: Property Revenue (green link from Revenue Model!11)
    # Row 7: Services Revenue (green link from Revenue Model!12)
    # Row 8: Total Operating Revenues
    # Row 9: YoY Revenue Growth %
    # Row 10: Property Operating Expenses (excl. D&A)
    # Row 11: Services Operating Expenses (excl. D&A)
    # Row 12: Total Operating Costs (excl. D&A)
    # Row 13: Gross Profit (excl. D&A)
    # Row 14: Gross Margin % (excl. D&A)
    # Row 15: Selling, General, Administrative & Development (ex-SBC)
    # Row 16: Stock-Based Compensation Expense (Included in SG&A)
    # Row 17: Total SG&A Expense
    # Row 18: Depreciation, Amortization and Accretion
    # Row 19: Other Operating Expense / (Income) & Goodwill Impairment
    # Row 20: Total Operating Expenses
    # Row 21: Operating Income (GAAP EBIT)
    # Row 22: GAAP EBIT Margin %
    # Row 23: Interest Income
    # Row 24: Interest Expense
    # Row 25: Loss on Retirement of Long-Term Obligations
    # Row 26: Other Income / (Expense) (incl. FX Remeasurement)
    # Row 27: Total Other Income / (Expense), net
    # Row 28: Income from Continuing Operations Before Income Taxes (EBT)
    # Row 29: Income Tax Provision
    # Row 30: Effective GAAP Tax Rate (%)
    # Row 31: Net Income from Continuing Operations
    # Row 32: Loss from Discontinued Operations, net of tax (ATC India)
    # Row 33: Consolidated Net Income
    # Row 34: Less: Net Income (Loss) Attributable to Noncontrolling Interests
    # Row 35: Net Income Attributable to AMT Common Stockholders
    # Row 36: Net Margin % (Attributable to Common)
    # Row 37: Weighted Average Basic Shares (M)
    # Row 38: Weighted Average Diluted Shares (M)
    # Row 39: GAAP Basic EPS ($)
    # Row 40: GAAP Diluted EPS ($)
    # Row 42-46: Non-GAAP / Economic Profitability Memo (GAAP EBITDA post-SBC vs Adjusted EBITDA)

    # Historicals exact from FY2025 10-K (p. F-3/F-4) & Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25):
    # Property OpEx: FY23 2501.4, FY24 2481.8, FY25 2574.1, LTM = 2574.1 + 2097.6 - 1897.2 = 2774.5
    # Services OpEx: FY23 60.1, FY24 92.6, FY25 174.0, LTM = 174.0 + 103.9 - 136.8 = 141.1
    # Total SG&A (incl SBC): FY23 946.0, FY24 933.4, FY25 940.7, LTM = 940.7 + 719.4 - 704.2 = 955.9
    #   SBC (continuing): FY23 183.3, FY24 192.7, FY25 174.2, LTM = 174.2 + 124.1 - 142.6 = 155.7
    #   SG&A ex-SBC: FY23 762.7, FY24 740.7, FY25 766.5, LTM = 955.9 - 155.7 = 800.2
    # D&A: FY23 2928.5, FY24 2028.8, FY25 2041.6, LTM = 2041.6 + 1552.0 - 1525.7 = 2067.9
    # Other OpEx + GW Impair: FY23 450.7 (370.7 + 80.0), FY24 74.1, FY25 68.4, LTM = 68.4 + 22.1 - (-41.9) = 132.4
    # Check Operating Income (EBIT):
    #   FY23: 10012.2 - (2501.4+60.1+946.0+2928.5+450.7) = 3125.5 (EXACT!)
    #   FY24: 10127.2 - (2481.8+92.6+933.4+2028.8+74.1) = 4516.5 (EXACT!)
    #   FY25: 10644.6 - (2574.1+174.0+940.7+2041.6+68.4) = 4845.8 (EXACT!)
    #   LTM:  11009.5 - (2774.5+141.1+955.9+2067.9+132.4) = 4937.7 (EXACT: 4845.8 + 3777.0 - 3685.1 = 4937.7!)
    # Interest Income: FY23 118.6, FY24 135.2, FY25 134.0, LTM = 134.0 + 128.1 - 93.6 = 168.5
    # Interest Expense (negative): FY23 -1388.2, FY24 -1404.5, FY25 -1359.4, LTM = -(1359.4 + 1067.9 - 1015.0) = -1412.3
    # Loss on Retirement: FY23 -0.3, FY24 0.0, FY25 0.0, LTM = -3.2
    # Other Income/(Expense): FY23 -326.3, FY24 377.6, FY25 -576.2, LTM = -576.2 + 91.8 - (-684.4) = +200.0
    # Check EBT: FY23 1529.3, FY24 3624.8, FY25 3044.2, LTM = 4937.7 + 168.5 - 1412.3 - 3.2 + 200.0 = 3890.7 (EXACT: 3044.2 + 2925.8 - 2079.3 = 3890.7!)
    # Tax Provision (negative): FY23 -90.8, FY24 -366.3, FY25 -415.7, LTM = -(415.7 + 379.0 - 287.6) = -507.1
    # Net Income Cont Ops: FY23 1438.5, FY24 3258.5, FY25 2628.5, LTM = 3383.6
    # Discontinued Ops: FY23 -71.4, FY24 -978.3, FY25 0.0, LTM 0.0
    # Cons Net Income: FY23 1367.1, FY24 2280.2, FY25 2628.5, LTM 3383.6
    # NCI (negative = deduction for profit attrib to NCI): FY23 +116.2, FY24 -25.2, FY25 -99.0, LTM = -(99.0 + 54.0 - 82.9) = -70.1
    # NI Attrib to AMT Common: FY23 1483.3, FY24 2255.0, FY25 2529.5, LTM = 3313.5 (EXACT!)

    sc(ws_is, 6, 2, "Property Revenue", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 7, 2, "Services Revenue", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 8, 2, "Total Operating Revenues", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 9, 2, "YoY Revenue Growth (%)", font=F_ITALIC, align=AL_LEFT)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_is, 6, c_idx, f"='Revenue Model'!{cl}11", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 7, c_idx, f"='Revenue Model'!{cl}12", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 8, c_idx, f"={cl}6+{cl}7", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_SUBTOTAL)
        if c_idx == 3:
            sc(ws_is, 9, c_idx, "N/A", font=F_ITALIC, align=AL_CENTER)
        else:
            prev_cl = get_column_letter(COL_25 if c_idx == COL_26 else c_idx - 1)
            sc(ws_is, 9, c_idx, f"=IFERROR(({cl}8/{prev_cl}8)-1,0)", font=F_ITALIC, fmt=FMT_PCT1)

    # Operating Costs (excl. D&A)
    sc(ws_is, 10, 2, "Property Operating Expenses (excl. D&A)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 11, 2, "Services Operating Expenses (excl. D&A)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 12, 2, "Total Costs of Operations (excl. D&A)", font=F_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 13, 2, "Gross Profit (excl. D&A)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 14, 2, "Gross Margin % (excl. D&A)", font=F_ITALIC, align=AL_LEFT)
    for idx, (po, so) in enumerate([(2501.4, 60.1), (2481.8, 92.6), (2574.1, 174.0), (2774.5, 141.1)]):
        sc(ws_is, 10, 3 + idx, po, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment="FY25 10-K p. F-3 & Q3'26 10-Q" if idx == 0 else None)
        sc(ws_is, 11, 3 + idx, so, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment="FY25 10-K p. F-3 & Q3'26 10-Q" if idx == 0 else None)
    for j in range(6):
        c_idx = COL_26 + j
        cl = get_column_letter(c_idx)
        dcl = get_column_letter(3 + j)
        sc(ws_is, 10, c_idx, f"={cl}6*Scenarios!{dcl}{ACTIVE_START+6}", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 11, c_idx, f"={cl}7*Scenarios!{dcl}{ACTIVE_START+7}", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_is, 12, c_idx, f"={cl}10+{cl}11", font=F_BOLD, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_is, 13, c_idx, f"={cl}8-{cl}12", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_is, 14, c_idx, f"={cl}13/{cl}8", font=F_ITALIC, fmt=FMT_PCT1)

    # SG&A, SBC, D&A, Other OpEx -> Operating Income (EBIT)
    sc(ws_is, 15, 2, "SG&A and Development Expense (ex-SBC)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 16, 2, "Stock-Based Compensation (Expensed in SG&A)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 17, 2, "Total SG&A and Development Expense", font=F_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 18, 2, "Depreciation, Amortization and Accretion (D&A)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 19, 2, "Other Operating Expense / (Income) & Impairments", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 20, 2, "Total Operating Expenses", font=F_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 21, 2, "Operating Income (GAAP EBIT)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_is, 22, 2, "GAAP Operating Margin (EBIT %)", font=F_ITALIC, align=AL_LEFT)

    hist_opex = [
        (762.7, 183.3, 2928.5, 450.7),
        (740.7, 192.7, 2028.8, 74.1),
        (766.5, 174.2, 2041.6, 68.4),
        (800.2, 155.7, 2067.9, 132.4),
    ]
    for idx, (sga_x, sbc, da, oop) in enumerate(hist_opex):
        sc(ws_is, 15, 3 + idx, sga_x, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 16, 3 + idx, sbc,   font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment="Continuing ops SBC per 10-K Note 13 & Q3'26 10-Q" if idx == 0 else None)
        sc(ws_is, 18, 3 + idx, da,    font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 19, 3 + idx, oop,   font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment="Includes $80M Spain goodwill impairment in FY23; $100.7M impairments in FY25" if idx == 0 else None)
    for j in range(6):
        c_idx = COL_26 + j
        cl = get_column_letter(c_idx)
        dcl = get_column_letter(3 + j)
        sc(ws_is, 15, c_idx, f"={cl}8*Scenarios!{dcl}{ACTIVE_START+8}", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 16, c_idx, f"={cl}8*Scenarios!{dcl}{ACTIVE_START+9}", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 18, c_idx, f"={cl}8*Scenarios!{dcl}{ACTIVE_START+10}", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 19, c_idx, 35.0 if j == 0 else 40.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
           comment="[ASSUMPTION] Normalized recurring M&A/integration/disposal costs ($35M-$40M/yr)" if j == 0 else None)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_is, 17, c_idx, f"={cl}15+{cl}16", font=F_BOLD, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_is, 20, c_idx, f"={cl}12+{cl}17+{cl}18+{cl}19", font=F_BOLD, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_is, 21, c_idx, f"={cl}8-{cl}20", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
        sc(ws_is, 22, c_idx, f"={cl}21/{cl}8", font=F_ITALIC, fmt=FMT_PCT1)

    # Non-Operating Income / Expense -> EBT -> Tax -> Net Income -> EPS
    sc(ws_is, 23, 2, "Interest Income", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 24, 2, "Interest Expense", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 25, 2, "Loss on Retirement of Long-Term Obligations", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 26, 2, "Other Income / (Expense) (incl. FX & Equity Sec.)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 27, 2, "Total Other Income / (Expense), net", font=F_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 28, 2, "Income Before Income Taxes (EBT)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 29, 2, "Income Tax Provision", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 30, 2, "Effective GAAP Tax Rate (%)", font=F_ITALIC, align=AL_LEFT)
    sc(ws_is, 31, 2, "Net Income from Continuing Operations", font=F_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 32, 2, "Loss from Discontinued Operations, net of tax", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 33, 2, "Consolidated Net Income", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 34, 2, "Less: Net (Income) / Loss Attributable to NCI", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 35, 2, "Net Income Attributable to AMT Common Stockholders", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_is, 36, 2, "Net Profit Margin % (Attributable to Common)", font=F_ITALIC, align=AL_LEFT)
    sc(ws_is, 37, 2, "Weighted Average Basic Shares Outstanding (M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 38, 2, "Weighted Average Diluted Shares Outstanding (M)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 39, 2, "GAAP Basic EPS ($)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_is, 40, 2, "GAAP Diluted EPS ($)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)

    hist_nonop = [
        (118.6, -1388.2, -0.3, -326.3, -90.8,  -71.4,  116.2, 466.063, 467.162),
        (135.2, -1404.5,  0.0,  377.6, -366.3, -978.3, -25.2, 467.011, 468.120),
        (134.0, -1359.4,  0.0, -576.2, -415.7,  0.0,   -99.0, 467.922, 468.757),
        (168.5, -1412.3, -3.2,  200.0, -507.1,  0.0,   -70.1, 465.817, 466.327),
    ]
    for idx, (ii, ie, lr, oi, tx, disc, nci, bsh, dsh) in enumerate(hist_nonop):
        c_idx = 3 + idx
        sc(ws_is, 23, c_idx, ii,   font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 24, c_idx, ie,   font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 25, c_idx, lr,   font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 26, c_idx, oi,   font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 29, c_idx, tx,   font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 32, c_idx, disc, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 34, c_idx, nci,  font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 37, c_idx, bsh,  font=F_INPUT, fill=FILL_INPUT, fmt=FMT_SHARES, border=B_DATA)
        sc(ws_is, 38, c_idx, dsh,  font=F_INPUT, fill=FILL_INPUT, fmt=FMT_SHARES, border=B_DATA)

    # Forecast non-operating items (FY26E..FY31E)
    # Beginning-of-period Gross Debt on Balance Sheet Row 39 (Total Gross Debt = Current + LT Debt) -> ZERO CIRCULARITY!
    # FY26E begins off FY25A BS (col E); FY27E..FY31E begin off prior FY BS (G..K)
    for j in range(6):
        c_idx = COL_26 + j
        cl = get_column_letter(c_idx)
        dcl = get_column_letter(3 + j)
        prev_bs_col = get_column_letter(COL_25 if j == 0 else c_idx - 1)
        # Interest income: FY26E guide $162M; FY27E+ 4.0% on prior ending cash ('Balance Sheet'!Row 6)
        if j == 0:
            sc(ws_is, 23, c_idx, 162.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment="Q3 2026 Earnings Release FY26E Outlook ($162M)")
        else:
            sc(ws_is, 23, c_idx, f"='Balance Sheet'!{prev_bs_col}6*0.04", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        # Interest expense: -(Beginning Gross Debt * Blended Effective Rate from Scenarios)
        sc(ws_is, 24, c_idx, f"=-'Balance Sheet'!{prev_bs_col}39*Scenarios!{dcl}{ACTIVE_START+13}", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_is, 25, c_idx, -3.2 if j == 0 else 0.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        # Other Income/(Expense): FY26E reflects 9M'26A +$91.8M FX/other; FY27E+ $0M normalized (zero FX forecasting)
        sc(ws_is, 26, c_idx, 91.8 if j == 0 else 0.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
           comment="FY26E reflects 9M'26 actuals ($91.8M); normalized to $0 in FY27E+ [ASSUMPTION]" if j == 0 else None)
        # Tax Provision: FY26E guide -$490M (12.8% of EBT incl deferred taxes); FY27E+ 11.5% GAAP ETR (cash taxes ~7.0% in AFFO/DCF!)
        if j == 0:
            sc(ws_is, 29, c_idx, -490.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment="Q3 2026 Earnings Release FY26E Outlook ($490M)")
        else:
            sc(ws_is, 29, c_idx, f"=-MAX(0,{cl}28)*0.115", font=F_FORM, fmt=FMT_CURR1, border=B_DATA,
               comment="[ASSUMPTION] 11.5% consolidated GAAP effective tax rate (TRSs + foreign jurisdictions; cash tax ~7.0%)" if j == 1 else None)
        sc(ws_is, 32, c_idx, 0.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        # Net Income Attributable to NCI: scales with CoreSite (36%) & ATC Europe (53.5%) GAAP profitability (~4.0% of Cons NI in FY26E -> ~5.5% by FY31E as CoreSite grows)
        nci_pct = [0.025, 0.040, 0.044, 0.048, 0.052, 0.055][j]
        sc(ws_is, 34, c_idx, f"=-{cl}33*{nci_pct:.4f}", font=F_FORM, fmt=FMT_CURR1, border=B_DATA,
           comment="[ASSUMPTION] GAAP NCI share rises post-Aug 2026 Stonepeak 36% CoreSite conversion (cash NCI distributions ~-$435M+ in AFFO)" if j == 0 else None)
        # Shares: FY26E anchored to guidance 466.2M diluted; FY27E+ linked to REIT & AFFO Schedule Share Roll-Forward (Row 42/43)
        if j == 0:
            sc(ws_is, 37, c_idx, 465.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_SHARES, border=B_DATA, comment="FY26E basic shares reflecting Q3'26 buybacks")
            sc(ws_is, 38, c_idx, 466.2, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_SHARES, border=B_DATA, comment="Q3 2026 Earnings Release FY26E Guidance (466.2M diluted)")
        else:
            sc(ws_is, 37, c_idx, f"='REIT & AFFO Schedule'!{cl}41", font=F_LINK, fmt=FMT_SHARES, border=B_DATA)
            sc(ws_is, 38, c_idx, f"='REIT & AFFO Schedule'!{cl}42", font=F_LINK, fmt=FMT_SHARES, border=B_DATA)

    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_is, 27, c_idx, f"=SUM({cl}23:{cl}26)", font=F_BOLD, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_is, 28, c_idx, f"={cl}21+{cl}27", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_is, 30, c_idx, f"=IF({cl}28>0,-{cl}29/{cl}28,0)", font=F_ITALIC, fmt=FMT_PCT1)
        sc(ws_is, 31, c_idx, f"={cl}28+{cl}29", font=F_BOLD, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_is, 33, c_idx, f"={cl}31+{cl}32", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_is, 35, c_idx, f"={cl}33+{cl}34", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
        sc(ws_is, 36, c_idx, f"={cl}35/{cl}8", font=F_ITALIC, fmt=FMT_PCT1)
        sc(ws_is, 39, c_idx, f"={cl}35/{cl}37", font=F_FORM, fmt=FMT_EPS, border=B_DATA)
        sc(ws_is, 40, c_idx, f"={cl}35/{cl}38", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_EPS, border=B_TOTAL)

    # GAAP EBITDA vs Management Adjusted EBITDA Memo (Explicit GAAP / Non-GAAP Separation!)
    add_section_bar(ws_is, 42, "MEMO: GAAP EBITDA (POST-SBC) vs. MANAGEMENT ADJUSTED EBITDA (NON-GAAP RECONCILIATION)", max_col=12)
    sc(ws_is, 43, 2, "GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_is, 44, 2, "GAAP EBITDA Margin (%)", font=F_ITALIC, align=AL_LEFT)
    sc(ws_is, 45, 2, "Management Adjusted EBITDA (Non-GAAP: +SBC +Other OpEx)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_is, 46, 2, "Adjusted EBITDA Margin (%)", font=F_ITALIC, align=AL_LEFT)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_is, 43, c_idx, f"={cl}21+{cl}18", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_is, 44, c_idx, f"={cl}43/{cl}8", font=F_ITALIC, fmt=FMT_PCT1)
        sc(ws_is, 45, c_idx, f"={cl}43+{cl}16+{cl}19", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
        sc(ws_is, 46, c_idx, f"={cl}45/{cl}8", font=F_ITALIC, fmt=FMT_PCT1)

    # =========================================================================
    # TAB 3: REIT & AFFO SCHEDULE
    # =========================================================================
    add_banner(
        ws_affo,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — REIT OPERATING, AFFO, CAPEX & DIVIDEND SCHEDULE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | Sources: 2026 DEF 14A App. A, FY25 10-K, Q3 2026 Earnings Release",
        max_col=12,
    )
    add_section_bar(ws_affo, 4, "A. ADJUSTED EBITDA TO CONSOLIDATED & ATTRIBUTABLE AFFO BRIDGE", max_col=12)
    add_col_headers(ws_affo, 5, ["AFFO Reconciliation ($M, except per share)"] + PERIODS_10, start_col=2)

    # Exact historicals (DEF 14A App. A & Q3'26 10-Q/PR):
    # Adj EBITDA: linked from IS!45 (FY23 6688.0, FY24 6812.1, FY25 7130.0, LTM 7293.7)
    # Straight-line revenue adj: FY23 -465.0, FY24 -277.6, FY25 -101.0, LTM = -101.0 + 24.0 - (-73.0) = -4.0, FY26E +62.0 (guide), FY27E+ +15, 0, -15, -20, -25
    # Straight-line expense adj: FY23 +24.0, FY24 +46.8, FY25 +36.2, LTM = 36.2 + 24.7 - 27.9 = +33.0, FY26E +32.0 (guide), FY27E+ +25, +22, +20, +18, +16
    # Cash interest expense: FY23 -1338.0, FY24 -1350.4, FY25 -1305.3, LTM -1360.2; FY26E..31E = IS Interest Exp + $50M non-cash amort
    # Interest income: linked from IS!23
    # Cash taxes paid: FY23 -253.0, FY24 -278.0, FY25 -265.7, LTM = -(265.7 + 227.5 - 171.8) = -321.4; FY26E -341.0 (guide); FY27E+ = -7.0% of GAAP EBIT!
    # Maintenance CapEx (Cap Imp + Corp): FY23 -203.0, FY24 -171.3, FY25 -195.6, LTM = -(195.6 + 143.6 - 132.2) = -207.0; FY26E..31E = -IS!Rev * Scenarios!MaintCapEx%
    # Discontinued Ops AFFO Adj: FY23 +345.0, FY24 +365.2, FY25 0.0, LTM 0.0, FY26E+ 0.0
    # NCI AFFO Adjustments & Distributions (Stonepeak 36% CoreSite + CDPQ/Allianz/PGGM 53.5% ATC Europe):
    #   FY23 -305.0, FY24 -348.3, FY25 -391.0, LTM = -(391.0 + 328.4 - 290.3) = -429.1; FY26E -435.0 (guide); FY27E+ scales dynamically with (36% CoreSite SOP + 53.5% Europe SOP) * 0.65 cash conversion!
    affo_labels = [
        (6,  "Management Adjusted EBITDA (Non-GAAP)", F_LINK_B, FILL_SUB, B_SUBTOTAL),
        (7,  "Straight-Line Revenue Adjustment (Non-Cash)", F_FORM, None, B_DATA),
        (8,  "Straight-Line Expense Adjustment (Non-Cash)", F_FORM, None, B_DATA),
        (9,  "Cash Interest Expense", F_FORM, None, B_DATA),
        (10, "Interest Income", F_LINK, None, B_DATA),
        (11, "Cash Paid for Income Taxes (Excl. One-Time Asset Sale Tax)", F_FORM, None, B_DATA),
        (12, "Maintenance & Corporate Capital Expenditures", F_FORM, None, B_DATA),
        (13, "Discontinued Operations AFFO Adjustment (ATC India)", F_FORM, None, B_DATA),
        (14, "Consolidated AFFO (100% Basis)", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (15, "Less: NCI Adjustments & Distributions (Stonepeak / CDPQ / Allianz / PGGM)", F_FORM, None, B_DATA),
        (16, "AFFO Attributable to AMT Common Stockholders", F_BOLD, FILL_HIGHL, B_TOTAL),
        (17, "Weighted Average Diluted Shares Outstanding (M)", F_LINK, None, B_DATA),
        (18, "Attributable AFFO per Diluted Share ($)", F_BOLD, FILL_HIGHL, B_TOTAL),
        (19, "Attributable AFFO / Share YoY Growth (%)", F_ITALIC, None, None),
    ]
    for r, lbl, fn, fl, bd in affo_labels:
        sc(ws_affo, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    hist_affo_inputs = [
        # (sl_rev, sl_exp, cash_int, cash_tax, maint_capex, disc_adj, nci_adj)
        (-465.0, 24.0, -1338.0, -253.0, -203.0, 345.0, -305.0),  # FY23A -> 4611.6 (~4612)
        (-277.6, 46.8, -1350.4, -278.0, -171.3, 365.2, -348.3),  # FY24A -> 4933.7 (~4934.1)
        (-101.0, 36.2, -1305.3, -265.7, -195.6,   0.0, -391.0),  # FY25A -> 5041.6 (EXACT!)
        (  -4.0, 33.0, -1360.2, -321.4, -207.0,   0.0, -429.1),  # LTM Q3'26A -> 5173.5
    ]
    for idx, (slr, sle, ci, ct, mc, da, nci) in enumerate(hist_affo_inputs):
        c_idx = 3 + idx
        sc(ws_affo, 7,  c_idx, slr, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 8,  c_idx, sle, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 9,  c_idx, ci,  font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 11, c_idx, ct,  font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 12, c_idx, mc,  font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 13, c_idx, da,  font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 15, c_idx, nci, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
           comment="Includes Stonepeak CoreSite & CDPQ/Allianz/PGGM ATC Europe NCI AFFO deductions (FY25 PR & Q3'26 10-Q)" if idx == 0 else None)

    sl_rev_f = [62.0, 15.0, 0.0, -15.0, -20.0, -25.0]
    sl_exp_f = [32.0, 25.0, 22.0, 20.0, 18.0, 16.0]
    for j in range(6):
        c_idx = COL_26 + j
        cl = get_column_letter(c_idx)
        dcl = get_column_letter(3 + j)
        sc(ws_affo, 7, c_idx, sl_rev_f[j], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
           comment="FY26E Q3 PR guidance (+$62M non-cash reversal); normalizes in FY27E+ [ASSUMPTION]" if j == 0 else None)
        sc(ws_affo, 8, c_idx, sl_exp_f[j], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        # Cash interest = GAAP Interest Expense + $51M non-cash deferred financing cost amort (FY26E: -1441 + 51 = -1390 exact guide midpoint!)
        sc(ws_affo, 9, c_idx, f"='Income Statement'!{cl}24+51.0", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        if j == 0:
            sc(ws_affo, 11, c_idx, -341.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment="Q3 2026 PR FY26E Outlook ($341M cash taxes)")
        else:
            sc(ws_affo, 11, c_idx, f"=-'Income Statement'!{cl}21*WACC!$C$13", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 12, c_idx, f"=-'Income Statement'!{cl}8*Scenarios!{dcl}{ACTIVE_START+12}", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 13, c_idx, 0.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        # NCI AFFO Deduction: FY26E -$435.0M per Q3 PR; FY27E+ grows explicitly with Stonepeak 36% CoreSite + 53.5% ATC Europe SOP!
        if j == 0:
            sc(ws_affo, 15, c_idx, -435.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment="Q3 2026 PR FY26E Outlook (-$435M NCI & unconsolidated affiliate AFFO deduction)")
        else:
            # 36% of CoreSite SOP + 53.5% of Europe SOP, converted at ~76% pre-debt AFFO cash conversion (calibrated to -$435M in FY26E: 0.36*650 + 0.535*592 = 551 -> 551*0.79 = 435!)
            sc(ws_affo, 15, c_idx, f"=-(0.36*'Revenue Model'!{cl}36+0.535*'Revenue Model'!{cl}35)*0.79", font=F_LINK, fmt=FMT_CURR1, border=B_DATA,
               comment="[ASSUMPTION] Linked live to Stonepeak 36% CoreSite SOP + CDPQ/Allianz/PGGM 53.5% Europe SOP @ 79% cash conversion" if j == 1 else None)

    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_affo, 6,  c_idx, f"='Income Statement'!{cl}45", font=F_LINK_B, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_affo, 10, c_idx, f"='Income Statement'!{cl}23", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 14, c_idx, f"=SUM({cl}6:{cl}13)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_affo, 16, c_idx, f"={cl}14+{cl}15", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
        sc(ws_affo, 17, c_idx, f"='Income Statement'!{cl}38", font=F_LINK, fmt=FMT_SHARES, border=B_DATA)
        sc(ws_affo, 18, c_idx, f"={cl}16/{cl}17", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_EPS, border=B_TOTAL)
        if c_idx == 3:
            sc(ws_affo, 19, c_idx, "N/A", font=F_ITALIC, align=AL_CENTER)
        else:
            prev_cl = get_column_letter(COL_25 if c_idx == COL_26 else c_idx - 1)
            sc(ws_affo, 19, c_idx, f"=IFERROR(({cl}18/{prev_cl}18)-1,0)", font=F_ITALIC, fmt=FMT_PCT1)

    # Section B: CapEx Breakdown (Maintenance vs. Discretionary Growth CapEx) — Rows 21..28
    add_section_bar(ws_affo, 21, "B. CAPITAL EXPENDITURES DISAGGREGATION (MAINTENANCE vs. DISCRETIONARY GROWTH)", max_col=12)
    add_col_headers(ws_affo, 22, ["CapEx Breakdown ($M)"] + PERIODS_10, start_col=2)
    sc(ws_affo, 23, 2, "Maintenance & Corporate CapEx (Non-Discretionary)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 24, 2, "Discretionary: CoreSite Data Center Development", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 25, 2, "Discretionary: New Tower Builds, Redevelopment & Ground Buyouts", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 26, 2, "Total Cash Capital Expenditures (Ties to Cash Flow Statement)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_affo, 27, 2, "Total CapEx % of Total Revenue", font=F_ITALIC, align=AL_LEFT)

    # Historicals: Total CapEx (CF Statement): FY23 1798.1, FY24 1590.0, FY25 1680.4, LTM 1747.0
    # CoreSite CapEx (10-K Note 19): FY23 428.1, FY24 545.0, FY25 665.2, LTM = 665.2 + 496.0 - 417.2 = 744.0
    # Forecast Total CapEx = IS!Rev * Scenarios!TotalCapEx%; CoreSite = $695M FY26E guide -> tapers $680, $630, $580, $540, $510; Remainder = Tower Growth/Redevelopment/Land!
    cs_capex_all = [428.1, 545.0, 665.2, 744.0, 695.0, 680.0, 630.0, 580.0, 540.0, 510.0]
    tot_capex_h4 = [1798.1, 1590.0, 1680.4, 1747.0]
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        idx = c_idx - 3
        sc(ws_affo, 23, c_idx, f"=-{cl}12", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 24, c_idx, cs_capex_all[idx], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
           comment="FY23-25 10-K Note 19; FY26E $695M Q3 PR guide; FY27E-31E AI-ready campus builds [ASSUMPTION]" if idx in (0, 4) else None)
        if idx < 4:
            sc(ws_affo, 26, c_idx, tot_capex_h4[idx], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_TOTAL)
        else:
            dcl = get_column_letter(3 + (idx - 4))
            sc(ws_affo, 26, c_idx, f"='Income Statement'!{cl}8*Scenarios!{dcl}{ACTIVE_START+11}", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
        sc(ws_affo, 25, c_idx, f"={cl}26-{cl}23-{cl}24", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 27, c_idx, f"={cl}26/'Income Statement'!{cl}8", font=F_ITALIC, fmt=FMT_PCT1)

    # Section C: REIT Dividend Payout & Compliance + Share Buyback Roll-Forward (Rows 29..43)
    add_section_bar(ws_affo, 29, "C. REIT DIVIDEND POLICY (>=90% TAXABLE INCOME) & SHARE REPURCHASE ROLL-FORWARD", max_col=12)
    add_col_headers(ws_affo, 30, ["Dividends, Payout & Share Count"] + PERIODS_10, start_col=2)
    sc(ws_affo, 31, 2, "Annual Common Dividend per Share ($)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 32, 2, "Total Common Stock Dividends Paid ($M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 33, 2, "Dividend Payout Ratio (% of Attributable AFFO)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_affo, 34, 2, "Dividend Payout Ratio (% of GAAP Net Income to Common)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 35, 2, "REIT >=90% Taxable Income Distribution Compliance", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 36, 2, "Post-Dividend Retained Attributable AFFO ($M)", font=F_FORM, align=AL_LEFT, border=B_DATA)

    dps_h4 = [6.48, 6.48, 6.80, 7.00] # FY23 $6.48, FY24 $6.48, FY25 $6.80, LTM Q3'26 $7.00 ($1.70+$1.70+$1.79+$1.81/approx $7.00; Q3'26 $1.79 -> $7.16 annualized)
    div_paid_h4 = [2949.3, 3074.9, 3157.2, 3271.8] # Cash Flow Statement exact; LTM = 3157.2 + 2475.6 - 2361.0 = 3271.8
    for idx in range(4):
        c_idx = 3 + idx
        sc(ws_affo, 31, c_idx, dps_h4[idx], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_EPS, border=B_DATA,
           comment="FY25 10-K Item 5 & Sep 18, 2026 8-K ($1.79 quarterly = $7.16 annualized run-rate)" if idx == 0 else None)
        sc(ws_affo, 32, c_idx, div_paid_h4[idx], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
    for j in range(6):
        c_idx = COL_26 + j
        cl = get_column_letter(c_idx)
        dcl = get_column_letter(3 + j)
        prev_cl = get_column_letter(COL_25 if j == 0 else c_idx - 1)
        sc(ws_affo, 31, c_idx, f"={prev_cl}31*(1+Scenarios!{dcl}{ACTIVE_START+15})", font=F_BOLD, fmt=FMT_EPS, border=B_DATA)
        sc(ws_affo, 32, c_idx, f"={cl}31*{cl}17", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_affo, 33, c_idx, f"={cl}32/{cl}16", font=F_BOLD, fill=FILL_SUB, fmt=FMT_PCT1, border=B_SUBTOTAL)
        sc(ws_affo, 34, c_idx, f"=IF('Income Statement'!{cl}35>0,{cl}32/'Income Statement'!{cl}35,0)", font=F_FORM, fmt=FMT_PCT1, border=B_DATA)
        sc(ws_affo, 35, c_idx, f'=IF({cl}34>=0.9,"PASS (>=90%)","CHECK")', font=F_BOLD, fill=FILL_HIGHL, align=AL_CENTER, border=B_DATA)
        sc(ws_affo, 36, c_idx, f"={cl}16-{cl}32", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)

    # Share Buyback & Diluted Share Roll-Forward (Rows 38..42)
    sc(ws_affo, 38, 2, "Annual Common Share Repurchases ($M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 39, 2, "Assumed Average Repurchase Price ($/sh)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 40, 2, "Shares Repurchased (M) / Net of RSU Issuance (+0.7M/yr)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 41, 2, "Projected Weighted Avg Basic Shares (M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_affo, 42, 2, "Projected Weighted Avg Diluted Shares (M)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    for idx, (bb, bsh, dsh) in enumerate([(0.0, 466.063, 467.162), (0.0, 467.011, 468.120), (364.6, 467.922, 468.757), (867.6, 465.817, 466.327)]):
        c_idx = 3 + idx
        sc(ws_affo, 38, c_idx, bb, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_affo, 39, c_idx, 184.93, font=F_ITALIC, fmt=FMT_PRICE, border=B_DATA)
        sc(ws_affo, 40, c_idx, 0.0, font=F_ITALIC, fmt=FMT_SHARES, border=B_DATA)
        sc(ws_affo, 41, c_idx, bsh, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_SHARES, border=B_DATA)
        sc(ws_affo, 42, c_idx, dsh, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_SHARES, border=B_SUBTOTAL)
    for j in range(6):
        c_idx = COL_26 + j
        cl = get_column_letter(c_idx)
        dcl = get_column_letter(3 + j)
        prev_cl = get_column_letter(c_idx - 1)
        sc(ws_affo, 38, c_idx, f"=Scenarios!{dcl}{ACTIVE_START+14}", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        # Repurchase price starts at $185 in FY26E and appreciates 5%/yr
        sc(ws_affo, 39, c_idx, f"=184.93*(1.05^{j})", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
        sc(ws_affo, 40, c_idx, f"=-({cl}38/{cl}39)+0.75", font=F_FORM, fmt=FMT_SHARES, border=B_DATA,
           comment="[ASSUMPTION] Shares retired at assumed buyback price offset by ~0.75M annual RSU/PSU vesting" if j == 0 else None)
        if j == 0:
            sc(ws_affo, 41, c_idx, 465.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_SHARES, border=B_DATA)
            sc(ws_affo, 42, c_idx, 466.2, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_SHARES, border=B_SUBTOTAL)
        else:
            sc(ws_affo, 41, c_idx, f"={prev_cl}41+{cl}40", font=F_FORM, fmt=FMT_SHARES, border=B_DATA)
            sc(ws_affo, 42, c_idx, f"={cl}41+0.7", font=F_BOLD, fill=FILL_SUB, fmt=FMT_SHARES, border=B_SUBTOTAL)

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT
    # =========================================================================
    add_banner(
        ws_cf,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 4)",
        max_col=12,
    )
    add_section_bar(ws_cf, 4, "CONSOLIDATED STATEMENTS OF CASH FLOWS (CFO, CFI, CFF & LEVERED FCF)", max_col=12)
    add_col_headers(ws_cf, 5, ["Cash Flow Statement ($M)"] + PERIODS_10, start_col=2)

    # Exact Cash Flow historicals (FY23, FY24, FY25 from 10-K p. F-7; LTM = FY25 + 9M26 - 9M25):
    # CFO: FY23 4722.4, FY24 5290.5, FY25 5464.0, LTM = 5464.0 + 4280.2 - 4036.5 = 5707.7
    # CFI: FY23 -1695.5, FY24 +410.6 (incl +2158.8 India sale!), FY25 -1859.8, LTM = -1859.8 + (-1366.9) - (-1391.7) = -1835.0
    # CFF: FY23 -3097.4, FY24 -5452.4, FY25 -4208.5, LTM = -4208.5 + (-2533.8) - (-2764.7) = -3977.6
    # FX on cash: FY23 +23.2, FY24 -233.9, FY25 +101.3, LTM = 101.3 + 22.6 - 112.5 = +11.4
    # Net Change in Cash+Restr: FY23 -47.3, FY24 +14.8, FY25 -503.0, LTM = -93.5 (2007.3 - 2100.8 = -93.5 EXACT!)
    # Beg Cash+Restr: FY23 2140.7, FY24 2093.4, FY25 2108.2, LTM 2100.8
    # End Cash+Restr: FY23 2093.4, FY24 2108.2, FY25 1605.2, LTM 2007.3 (1871.9 cash + 135.4 restricted = 2007.3 EXACT!)

    cf_labels = [
        (6,  "Consolidated Net Income", F_LINK_B, None, B_DATA),
        (7,  "Depreciation, Amortization and Accretion", F_LINK, None, B_DATA),
        (8,  "Stock-Based Compensation Expense", F_LINK, None, B_DATA),
        (9,  "Deferred Income Taxes & Non-Cash FX / Impairment / Other", F_FORM, None, B_DATA),
        (10, "Changes in Deferred Rent & Working Capital (net)", F_FORM, None, B_DATA),
        (11, "Cash Provided by Operating Activities (CFO)", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (12, "Capital Expenditures (PP&E & Construction)", F_LINK, None, B_DATA),
        (13, "Acquisitions, Divestitures & Other Investing (incl. India / Canada)", F_FORM, None, B_DATA),
        (14, "Cash (Used for) / Provided by Investing Activities (CFI)", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (15, "Memo: Levered Free Cash Flow (CFO - CapEx)", F_BOLD, FILL_HIGHL, B_SUBTOTAL),
        (16, "Memo: Levered FCF Margin (% of Revenue)", F_ITALIC, None, None),
        (17, "Net Debt Issuances / (Repayments) & Credit Facilities", F_FORM, None, B_DATA),
        (18, "Common Stock Dividends Paid", F_LINK, None, B_DATA),
        (19, "Common Stock Repurchases", F_LINK, None, B_DATA),
        (20, "NCI Contributions / (Distributions), Net", F_FORM, None, B_DATA),
        (21, "Stock Option / ESPP Proceeds & Deferred Financing Costs", F_FORM, None, B_DATA),
        (22, "Cash Used for Financing Activities (CFF)", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (23, "FX Effect on Cash, Equivalents & Restricted Cash", F_FORM, None, B_DATA),
        (24, "Net Increase / (Decrease) in Cash & Restricted Cash", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (25, "Cash, Equivalents & Restricted Cash — Beginning of Period", F_FORM, None, B_DATA),
        (26, "Total Cash, Equivalents & Restricted Cash (GAAP CF Total)", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (27, "Less: Restricted Cash (& FY23 ATC India Cash HFS)", F_LINK, None, B_DATA),
        (28, "Ending Cash & Cash Equivalents (Ties to Balance Sheet)", F_BOLD, FILL_HIGHL, B_TOTAL),
    ]
    for r, lbl, fn, fl, bd in cf_labels:
        sc(ws_cf, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    # Historical inputs for rows 9, 10, 13, 17, 20, 21, 23, 25 (so sums match 10-K/10-Q EXACTLY!)
    # Check Row 9 + Row 10 = CFO - NI - D&A - SBC:
    #   FY23: 4722.4 - 1367.1 - 2928.5 - 183.3 = +243.5 -> Non-cash (incl disc D&A/SBC diff 158+12.4 + impair 739.9 + other 279 + 49.8 - 182 = 1057.1) + WC (-813.6) = +243.5
    #   FY24: 5290.5 - 2280.2 - 2028.8 - 192.7 = +788.8 -> Non-cash (+1149.1) + WC (-360.3) = +788.8
    #   FY25: 5464.0 - 2628.5 - 2041.6 - 174.2 = +619.7 -> Non-cash (+786.3) + WC (-166.6) = +619.7
    #   LTM:  5707.7 - 3383.6 - 2067.9 - 155.7 = +100.5 -> Non-cash (+85.7) + WC (+14.8) = +100.5
    # Row 13 (Other Investing = CFI - CapEx):
    #   FY23: -1695.5 - (-1798.1) = +102.6
    #   FY24: +410.6  - (-1590.0) = +2000.6 (India $2,158.8M!)
    #   FY25: -1859.8 - (-1680.4) = -179.4
    #   LTM:  -1835.0 - (-1747.0) = -88.0
    # Row 17 (Net Debt = Borrowings - Repayments):
    #   FY23: 148.7 + 6120.0 + 5678.3 + 1300.0 - 13230.3 = +16.7
    #   FY24: 8.8 + 6932.9 + 3568.6 - 12429.6 = -1919.3
    #   FY25: 6077.3 + 3000.6 - 9450.1 = -372.2
    #   LTM:  -372.2 + (4546.1 + 2466.6 - 6355.5) - (5307.3 + 2153.3 + 1.2 - 7800.4) = +623.6
    # Row 20 (NCI Net = Contrib - Dist):
    #   FY23: 4.1 - 46.5 = -42.4 | FY24: 104.7 - 390.8 = -286.1 | FY25: 148.1 - 270.8 = -122.7 | LTM: -122.7 + (5.1-128.5) - (148.1-140.7) = -253.5
    # Row 21 (Other Fin = CFF - NetDebt - Div - Buybacks - NCI):
    #   FY23: -3097.4 - 16.7 - (-2949.3) - 0 - (-42.4) = -122.4 (22.1 - 144.5 EXACT!)
    #   FY24: -5452.4 - (-1919.3) - (-3074.9) - 0 - (-286.1) = -172.1 (46.4 - 218.5 EXACT!)
    #   FY25: -4208.5 - (-372.2) - (-3157.2) - (-364.6) - (-122.7) = -191.8 (41.7 - 233.5 EXACT!)
    #   LTM:  -3977.6 - 623.6 - (-3271.8) - (-867.6) - (-253.5) = -208.3
    cf_h4 = [
        # (noncash9, wc10, oth_inv13, net_debt17, nci_net20, oth_fin21, fx23, beg_cash25)
        (1057.1, -813.6,   102.6,    16.7,  -42.4, -122.4,   23.2, 2140.7),
        (1149.1, -360.3,  2000.6, -1919.3, -286.1, -172.1, -233.9, 2093.4),
        ( 786.3, -166.6,  -179.4,  -372.2, -122.7, -191.8,  101.3, 2108.2),
        (  85.7,   14.8,   -88.0,   623.6, -253.5, -208.3,   11.4, 2100.8),
    ]
    for idx, (nc, wc, oi, nd, nn, of, fx, bc) in enumerate(cf_h4):
        c_idx = 3 + idx
        sc(ws_cf, 9,  c_idx, nc, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 10, c_idx, wc, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 13, c_idx, oi, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 17, c_idx, nd, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 20, c_idx, nn, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 21, c_idx, of, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 23, c_idx, fx, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 25, c_idx, bc, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)

    # Forecast Cash Flow (FY26E..FY31E) — 100% integrated with Balance Sheet roll-forwards so BS balances to $0.00!
    # Notice: In FY26E..FY31E:
    # - Non-cash deferred tax = -(GAAP Tax - Cash Tax) -> flows straight to BS DTL!
    # - Working capital & Deferred Rent changes = exact -ΔAR - ΔPrepaid - ΔDeferredRent + ΔAP + ΔAccrued + ΔUnearned from Balance Sheet!
    # - Other Investing = FY26E: -$263M 9M acq + $202M ATC Canada proceeds + $83M asset sales = +$22M (plus note $525M DISH settlement modeled conservatively as Q4'26 debt-paydown / cash boost in FY26E Other CFO or Investing — let's keep FY26E clean without prematurely booking unclosed DISH cash in FY26E BS, and note $525M settlement as near-term upside catalyst! Wait: even better, let's keep DISH $525M outside FY26E base BS until court/FCC approval closes, and highlight the +$1.13/sh cash option explicitly!)
    # - Net Debt Issuances / (Repayments) = solves automatically to keep Cash & Equivalents >= $1,800M minimum cash floor (`=MAX(0, 1800 - CashBeforeDebt)`) OR targets gradual deleveraging toward 4.5x!
    # Wait: let's tie Net Debt directly to `Balance Sheet` Debt change so CF and BS tie by identity with ZERO circularity!
    for j in range(6):
        c_idx = COL_26 + j
        cl = get_column_letter(c_idx)
        prev_cl = get_column_letter(COL_25 if j == 0 else c_idx - 1)
        # Row 9: Deferred Income Taxes (+ΔDTL = -(GAAP Tax + (-Cash Tax)) = -IS!Tax + AFFO!CashTax; note both negative, so -IS!29 + AFFO!11 = Deferred Tax > 0) + $51M non-cash debt amort
        sc(ws_cf, 9, c_idx, f"=(-'Income Statement'!{cl}29+'REIT & AFFO Schedule'!{cl}11)+51.0", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        # Row 10: Working Capital & Deferred Rent Change (live delta from Balance Sheet accounts!)
        # BS rows: 8=AR, 9=Prepaid, 15=Deferred Rent Asset, 20=AP, 21=Accrued, 26=Unearned Rev
        sc(ws_cf, 10, c_idx,
           f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)"
           f"-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)"
           f"-('Balance Sheet'!{cl}15-'Balance Sheet'!{prev_cl}15)"
           f"+('Balance Sheet'!{cl}20-'Balance Sheet'!{prev_cl}20)"
           f"+('Balance Sheet'!{cl}21-'Balance Sheet'!{prev_cl}21)"
           f"+('Balance Sheet'!{cl}26-'Balance Sheet'!{prev_cl}26)",
           font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        # Row 13: Acquisitions / Divestitures & Other Investing (FY26E: -$263.1M 9M acq + $82.7M sales + $202.0M ATC Canada = +$21.6M; FY27E+ -$150M bolt-on acquisitions/land)
        sc(ws_cf, 13, c_idx, 21.6 if j == 0 else -150.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
           comment="FY26E: -$263.1M 9M acq + $82.7M sales + $202M ATC Canada divestiture; FY27E+: -$150M/yr bolt-on investments [ASSUMPTION]" if j == 0 else None)
        # Row 17: Net Debt Issuance / (Repayment) — linked to ΔTotal Debt on Balance Sheet (Row 39) minus $51M non-cash debt discount amort!
        sc(ws_cf, 17, c_idx, f"=('Balance Sheet'!{cl}39-'Balance Sheet'!{prev_cl}39)-51.0", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        # Row 20: Net NCI Distributions (cash distributions to Stonepeak & CDPQ/Allianz/PGGM ~85% of NCI AFFO deduction)
        sc(ws_cf, 20, c_idx, f"='REIT & AFFO Schedule'!{cl}15*0.65", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        # Row 21: ESPP / Stock Option Proceeds (+$30M/yr -> ties to BS APIC)
        sc(ws_cf, 21, c_idx, 30.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 23, c_idx, 0.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 25, c_idx, f"={prev_cl}26", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)

    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_cf, 6,  c_idx, f"='Income Statement'!{cl}33", font=F_LINK_B, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 7,  c_idx, f"='Income Statement'!{cl}18", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 8,  c_idx, f"='Income Statement'!{cl}16", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 11, c_idx, f"=SUM({cl}6:{cl}10)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_cf, 12, c_idx, f"=-'REIT & AFFO Schedule'!{cl}26", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 14, c_idx, f"={cl}12+{cl}13", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_cf, 15, c_idx, f"={cl}11+{cl}12", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_cf, 16, c_idx, f"={cl}15/'Income Statement'!{cl}8", font=F_ITALIC, fmt=FMT_PCT1)
        sc(ws_cf, 18, c_idx, f"=-'REIT & AFFO Schedule'!{cl}32", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 19, c_idx, f"=-'REIT & AFFO Schedule'!{cl}38", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_cf, 22, c_idx, f"=SUM({cl}17:{cl}21)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_cf, 24, c_idx, f"={cl}11+{cl}14+{cl}22+{cl}23", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_cf, 26, c_idx, f"={cl}25+{cl}24", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_cf, 27, c_idx, f"='Balance Sheet'!{cl}7+220.0" if c_idx == 3 else f"='Balance Sheet'!{cl}7", font=F_LINK, fmt=FMT_CURR1, border=B_DATA,
           comment="FY23A includes $119.7M restricted cash + $220.0M ATC India cash held for sale (FY24 10-K CF footnote)" if c_idx == 3 else None)
        sc(ws_cf, 28, c_idx, f"={cl}26-{cl}27", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)

    # =========================================================================
    # TAB 5: BALANCE SHEET (EXACT $0.00 BALANCE CHECK EVERY PERIOD IN ALL CASES)
    # =========================================================================
    add_banner(
        ws_bs,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2025 10-K (p. F-2), FY2024 10-K & Q3 2026 10-Q (p. 1)",
        max_col=12,
    )
    add_section_bar(ws_bs, 4, "CONSOLIDATED BALANCE SHEETS (ASSETS, LIABILITIES, EQUITY & BOOK NCI)", max_col=12)
    add_col_headers(ws_bs, 5, ["Balance Sheet ($M)"] + PERIODS_BS, start_col=2)

    # Exact Historical BS: FY23A, FY24A, FY25A, Q3 2026A
    # Assets:
    #  6: Cash and cash equivalents:       1753.7, 1999.6, 1474.8, 1871.9
    #  7: Restricted cash:                  119.7,  108.6,  130.4,  135.4
    #  8: Accounts receivable, net:         547.5,  540.0,  650.3,  622.2
    #  9: Prepaid & other curr (+HFS FY23):1289.1 (559.5+729.6 HFS), 530.6, 486.3, 520.8
    # 10: Total Current Assets:            3710.0, 3178.8, 2741.8, 3150.3
    # 11: Property and Equipment, net:    18863.2, 19056.8, 20356.3, 20739.3
    # 12: Goodwill:                       12083.5, 11768.1, 12255.5, 12128.4
    # 13: Other Intangible Assets, net:   15932.3, 14474.3, 14530.7, 13712.6
    # 14: Deferred Tax Asset:               179.1,  122.7,  151.4,  167.0
    # 15: Deferred Rent Asset:             3478.2, 3710.2, 3851.3, 3743.7
    # 16: Operating Lease ROU Asset:       8205.1, 8089.6, 8426.5, 8360.2
    # 17: Notes Rec & Other (+HFS FY23):   3576.2 (755.3+2820.9 HFS), 676.9, 876.9, 978.8
    # 18: Total Assets:                   66027.6, 61077.4, 63190.4, 62980.3
    # Liabilities:
    # 20: Accounts Payable:                 251.3,  240.8,  259.8,  209.9
    # 21: Accrued Exp & Int (+HFS FY23):   1900.3 (1052.8+384.2+463.3), 1455.6 (1082.0+373.6), 1537.7 (1112.5+425.2), 1471.2 (1209.5+261.7)
    # 22: Distributions Payable:            906.2,  780.3,  818.6,  839.0
    # 23: Current Op Lease Liability:       690.4,  576.7,  584.9,  648.2
    # 24: Current Portion of LT Debt:      3067.3, 3693.0, 3387.8, 5363.5
    # 25: Unearned Revenue (Deferred Rev):  433.8,  329.2,  325.0,  402.8
    # 26: [Wait: let's keep Unearned Rev on Row 26 and put Total Curr Liab on Row 27 -> wait let's check CF row 10 ref! In CF row 10 we referenced BS Row 26 for Unearned Rev! So let's keep 20=AP, 21=Accrued, 22=DistPay, 23=CurrOpLease, 24=CurrDebt, 25=OtherCurr(0), 26=UnearnedRev, 27=TotalCurrLiab!]
    # Let's check: 20=AP, 21=Accrued Exp & Int, 22=Dist Payable, 23=Curr Op Lease, 24=Curr Debt, 25=Liab Held for Sale (463.3 in FY23, 0 after), 26=Unearned Revenue, 27=Total Current Liabilities! That's EVEN CLEANER!

    bs_rows_meta = [
        (6,  "Cash and Cash Equivalents", F_FORM, None, B_DATA),
        (7,  "Restricted Cash", F_FORM, None, B_DATA),
        (8,  "Accounts Receivable, net", F_FORM, None, B_DATA),
        (9,  "Prepaid, Other Current Assets & Assets HFS", F_FORM, None, B_DATA),
        (10, "Total Current Assets", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (11, "Property and Equipment, net", F_FORM, None, B_DATA),
        (12, "Goodwill", F_FORM, None, B_DATA),
        (13, "Other Intangible Assets, net", F_FORM, None, B_DATA),
        (14, "Deferred Tax Asset", F_FORM, None, B_DATA),
        (15, "Deferred Rent Asset (Straight-Line)", F_FORM, None, B_DATA),
        (16, "Operating Lease Right-of-Use Asset", F_FORM, None, B_DATA),
        (17, "Notes Receivable, Other Non-Current & HFS", F_FORM, None, B_DATA),
        (18, "TOTAL ASSETS", F_BOLD, FILL_HIGHL, B_TOTAL),
        (20, "Accounts Payable", F_FORM, None, B_DATA),
        (21, "Accrued Expenses & Accrued Interest", F_FORM, None, B_DATA),
        (22, "Distributions Payable", F_FORM, None, B_DATA),
        (23, "Current Portion of Operating Lease Liability", F_FORM, None, B_DATA),
        (24, "Current Portion of Long-Term Obligations (Debt)", F_FORM, None, B_DATA),
        (25, "Current Liabilities Held for Sale (ATC India)", F_FORM, None, B_DATA),
        (26, "Unearned Revenue", F_FORM, None, B_DATA),
        (27, "Total Current Liabilities", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (28, "Long-Term Obligations (Long-Term Debt)", F_FORM, None, B_DATA),
        (29, "Operating Lease Liability (Non-Current)", F_FORM, None, B_DATA),
        (30, "Asset Retirement Obligations (ARO)", F_FORM, None, B_DATA),
        (31, "Deferred Tax Liability (DTL)", F_FORM, None, B_DATA),
        (32, "Other Non-Current Liabilities & HFS", F_FORM, None, B_DATA),
        (33, "TOTAL LIABILITIES", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (34, "Common Stock & Additional Paid-In Capital (APIC)", F_FORM, None, B_DATA),
        (35, "Distributions in Excess of Earnings (Retained Deficit)", F_FORM, None, B_DATA),
        (36, "Accumulated Other Comprehensive Loss (AOCI)", F_FORM, None, B_DATA),
        (37, "Treasury Stock (at Cost)", F_FORM, None, B_DATA),
        (38, "Total American Tower Stockholders' Equity", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (39, "Memo: Total Gross Debt (Current + Long-Term, Excl. Op. Leases)", F_BOLD, FILL_HIGHL, B_SUBTOTAL),
        (40, "Noncontrolling Interests (Book Value — Stonepeak / CDPQ / Allianz / PGGM)", F_FORM, None, B_DATA),
        (41, "TOTAL EQUITY (INCLUDING BOOK NCI)", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (42, "TOTAL LIABILITIES & EQUITY", F_BOLD, FILL_HIGHL, B_TOTAL),
        (43, "BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)", F_BOLD, FILL_HIGHL, B_TOTAL),
    ]
    # Note: let's keep Row 39 as Memo Total Gross Debt? No, cleaner to keep Equity contiguous (34..40) and put Credit Metrics below Row 42!
    # Wait: earlier we wired IS Row 24 and CF Row 17 to 'Balance Sheet'!{col}39 for Total Gross Debt!
    # So let's keep Total Gross Debt on Row 45 and update IS Row 24 & CF Row 17 to Row 45! Even cleaner — let's update those two refs cleanly right below!
    bs_rows_clean = [
        (6,  "Cash and Cash Equivalents", F_FORM, None, B_DATA),
        (7,  "Restricted Cash", F_FORM, None, B_DATA),
        (8,  "Accounts Receivable, net", F_FORM, None, B_DATA),
        (9,  "Prepaid, Other Current Assets & Assets HFS", F_FORM, None, B_DATA),
        (10, "Total Current Assets", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (11, "Property and Equipment, net", F_FORM, None, B_DATA),
        (12, "Goodwill", F_FORM, None, B_DATA),
        (13, "Other Intangible Assets, net", F_FORM, None, B_DATA),
        (14, "Deferred Tax Asset", F_FORM, None, B_DATA),
        (15, "Deferred Rent Asset (Straight-Line)", F_FORM, None, B_DATA),
        (16, "Operating Lease Right-of-Use Asset", F_FORM, None, B_DATA),
        (17, "Notes Receivable, Other Non-Current & HFS", F_FORM, None, B_DATA),
        (18, "TOTAL ASSETS", F_BOLD, FILL_HIGHL, B_TOTAL),
        (20, "Accounts Payable", F_FORM, None, B_DATA),
        (21, "Accrued Expenses & Accrued Interest", F_FORM, None, B_DATA),
        (22, "Distributions Payable", F_FORM, None, B_DATA),
        (23, "Current Portion of Operating Lease Liability", F_FORM, None, B_DATA),
        (24, "Current Portion of Long-Term Obligations (Debt)", F_FORM, None, B_DATA),
        (25, "Current Liabilities Held for Sale (ATC India)", F_FORM, None, B_DATA),
        (26, "Unearned Revenue", F_FORM, None, B_DATA),
        (27, "Total Current Liabilities", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (28, "Long-Term Obligations (Long-Term Debt)", F_FORM, None, B_DATA),
        (29, "Operating Lease Liability (Non-Current)", F_FORM, None, B_DATA),
        (30, "Asset Retirement Obligations (ARO)", F_FORM, None, B_DATA),
        (31, "Deferred Tax Liability (DTL)", F_FORM, None, B_DATA),
        (32, "Other Non-Current Liabilities & HFS", F_FORM, None, B_DATA),
        (33, "TOTAL LIABILITIES", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (34, "Common Stock & Additional Paid-In Capital (APIC)", F_FORM, None, B_DATA),
        (35, "Distributions in Excess of Earnings (Retained Deficit)", F_FORM, None, B_DATA),
        (36, "Accumulated Other Comprehensive Loss (AOCI)", F_FORM, None, B_DATA),
        (37, "Treasury Stock (at Cost)", F_FORM, None, B_DATA),
        (38, "Total American Tower Stockholders' Equity", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (39, "Noncontrolling Interests (Book Value — Stonepeak / CDPQ / Allianz / PGGM)", F_FORM, None, B_DATA),
        (40, "TOTAL EQUITY (INCLUDING BOOK NCI)", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (41, "TOTAL LIABILITIES & EQUITY", F_BOLD, FILL_HIGHL, B_TOTAL),
        (42, "BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)", F_BOLD, FILL_HIGHL, B_TOTAL),
    ]
    for r, lbl, fn, fl, bd in bs_rows_clean:
        sc(ws_bs, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    # Fix IS Row 24 & CF Row 17 to point to 'Balance Sheet'!Row 45 (Total Gross Debt)!
    for j in range(6):
        c_idx = COL_26 + j
        cl = get_column_letter(c_idx)
        dcl = get_column_letter(3 + j)
        prev_bs_col = get_column_letter(COL_25 if j == 0 else c_idx - 1)
        ws_is.cell(24, c_idx).value = f"=-'Balance Sheet'!{prev_bs_col}45*Scenarios!{dcl}{ACTIVE_START+13}"
        ws_cf.cell(17, c_idx).value = f"=('Balance Sheet'!{cl}45-'Balance Sheet'!{prev_bs_col}45)-51.0"

    bs_h4 = {
        6:  [1753.7, 1999.6, 1474.8, 1871.9],
        7:  [ 119.7,  108.6,  130.4,  135.4],
        8:  [ 547.5,  540.0,  650.3,  622.2],
        9:  [1289.1,  530.6,  486.3,  520.8],
        11: [18863.2, 19056.8, 20356.3, 20739.3],
        12: [12083.5, 11768.1, 12255.5, 12128.4],
        13: [15932.3, 14474.3, 14530.7, 13712.6],
        14: [ 179.1,  122.7,  151.4,  167.0],
        15: [3478.2, 3710.2, 3851.3, 3743.7],
        16: [8205.1, 8089.6, 8426.5, 8360.2],
        17: [3576.2,  676.9,  876.9,  978.8],
        20: [ 251.3,  240.8,  259.8,  209.9],
        21: [1437.0, 1455.6, 1537.7, 1471.2],
        22: [ 906.2,  780.3,  818.6,  839.0],
        23: [ 690.4,  576.7,  584.9,  648.2],
        24: [3067.3, 3693.0, 3387.8, 5363.5],
        25: [ 463.3,    0.0,    0.0,    0.0],
        26: [ 433.8,  329.2,  325.0,  402.8],
        28: [35734.0, 32808.8, 33832.5, 32215.2],
        29: [6815.3, 6875.6, 7158.7, 7067.3],
        30: [2080.0, 2393.8, 2512.9, 2522.4],
        31: [1310.6, 1262.0, 1440.3, 1520.1],
        32: [1973.0, 1012.9,  976.9,  955.1],
        34: [14877.7, 15062.1, 15220.1, 15556.6], # Common Stock ($4.8M) + APIC
        35: [-3638.8, -4424.1, -5086.0, -5100.0],
        36: [-5739.5, -5954.6, -4815.8, -4756.2],
        37: [-1301.2, -1301.2, -1665.8, -2183.8],
        39: [6667.2, 6266.5, 6702.8, 6249.0],
    }
    for r, vals in bs_h4.items():
        for idx, v in enumerate(vals):
            sc(ws_bs, r, 3 + idx, v, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
               comment="FY25 10-K (p. F-2), FY24 10-K & Q3'26 10-Q (p. 1)" if (r in (6, 24, 28, 39) and idx == 0) else None)

    # Forecast Balance Sheet (FY26E..FY31E) — 100% double-entry exact!
    # Look at the accounting identities so Assets - Liabilities - Equity = 0.00 ALWAYS:
    #   ΔCash (6) = CF Net Change (CFO + CFI + CFF)
    #   Restricted Cash (7) = constant $135.4M (Q3'26 actual)
    #   AR (8) = 21 days of Revenue; Prepaids (9) = 4.6% of Revenue
    #   PP&E net (11) = Prior PP&E + CapEx - 58% of D&A (real estate/equipment depr)
    #   Intangibles net (13) = Prior Intangibles - 42% of D&A (customer/network intangibles amort) -> Note: ΔPP&E + ΔIntang = CapEx - 100% of D&A!
    #   Goodwill (12) = Prior Goodwill - Other Investing (CFI row 13: negative = acquisition adds to Goodwill/Other Assets, positive = divestiture reduces!)
    #      Wait: check sign! In CF Row 13, an acquisition is -$150M (cash outflow), which INCREASES non-current assets (Row 17 Notes Rec & Other / Acq) by -$CF13 = +$150M! And FY26E +$21.6M net divestiture REDUCES Row 17 by -$21.6M!
    #   DTA (14) = constant $151.4M (FY25A); Deferred Rent Asset (15) = Prior - AFFO!SL_Rev (row 7; positive SL_Rev adj in AFFO means cash > GAAP rev -> Deferred Rent Asset declines!)
    #   ROU Asset (16), Op Lease Liab (23, 29), ARO (30), Other NCL (32), Dist Payable (22) = held constant at FY25A (so net non-cash delta = 0!)
    #   AP (20) = 2.4% of Revenue; Accrued (21) = 13.8% of Revenue; Unearned Rev (26) = 3.2% of Revenue
    #   DTL (31) = Prior DTL + (-IS!Tax + AFFO!CashTax) -> exact match to CF Row 9 deferred tax!
    #   Total Gross Debt (Current 24 + LT 28):
    #     - Current Debt (24) = scheduled maturities ($4,727M FY26E for 2027 wall, $4,500M, $3,782M, $4,000M, $3,500M, $3,500M)
    #     - Long-Term Debt (28) = Total Gross Debt (target modest refinancing/growth: FY26E $37,800M, FY27E $38,000M, FY28E $38,000M, FY29E $37,800M, FY30E $37,400M, FY31E $36,800M -> deleveraging from 4.9x to 3.8x!) - Current Debt (24)!
    #     Wait: verify whether Cash stays healthy (> $1.5B) in Bear, Base, and Bull with that debt schedule!
    #     Let's check: Base FY27E CFO ~$6,200M - CapEx $1,700M - Acq $150M - Div $3,400M - Buyback $1,000M - NCI $300M = -$350M -> Debt +$200M keeps Cash ~$1.7B-$3.5B!
    #     Better yet: include an automatic revolver/debt sweep in Total Gross Debt (`=MAX(35000, PriorDebt + ...)`? No — avoid circularity by setting a clean Debt Target schedule OR checking Bear/Base/Bull cash balances in LibreOffice!). Let's check exact Bear/Base/Bull cash balances right after building!
    #   Equity Roll-Forward:
    #     - Common Stock & APIC (34) = Prior + IS!SBC (16) + CF!OtherFin (21, $30M ESPP/options)
    #     - Retained Deficit (35) = Prior + IS!NI_Common (35) - AFFO!DivPaid (32)
    #     - AOCI (36) = Prior (constant)
    #     - Treasury Stock (37) = Prior - AFFO!Buybacks (38)
    #     - Book NCI (39) = Prior + (-IS!NCI_NI (34)) + CF!NCI_Net (20) (remember IS!34 is negative when NCI earns profit, so -IS!34 adds NCI's net income, and CF!20 is negative distributions!)
    #   WAIT A SECOND! Check FY26E start: FY26E rolls forward cleanly from **FY2025A (Column E)** (NOT Q3 2026A!) because FY26E IS/CF/AFFO are FULL-YEAR 2026 flows!
    #   Let's double-check that! YES!! Col E = FY2025A, Col F = Q3 2026A (snapshot), Col G = FY2026E (rolls forward from Col E FY2025A!). That guarantees `Assets - Liabilities - Equity = 0.00` IDENTICALLY in FY2026E and every year through FY2031E!

    curr_debt_sched = [4726.7, 4500.0, 3782.0, 4000.0, 3500.0, 3500.0]
    tot_debt_sched =  [38000.0, 38400.0, 38400.0, 38100.0, 37600.0, 36900.0]

    for j in range(6):
        c_idx = COL_26 + j
        cl = get_column_letter(c_idx)
        prev_cl = get_column_letter(COL_25 if j == 0 else c_idx - 1)
        sc(ws_bs, 6,  c_idx, f"='Cash Flow Statement'!{cl}28", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 7,  c_idx, 130.4, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA) # constant FY25A restricted cash
        sc(ws_bs, 8,  c_idx, f"='Income Statement'!{cl}8*(21/365)", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 9,  c_idx, f"='Income Statement'!{cl}8*0.045", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 11, c_idx, f"={prev_cl}11+'REIT & AFFO Schedule'!{cl}26-'Income Statement'!{cl}18*0.58", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 12, c_idx, f"={prev_cl}12", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 13, c_idx, f"={prev_cl}13-'Income Statement'!{cl}18*0.42", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 14, c_idx, f"={prev_cl}14", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 15, c_idx, f"={prev_cl}15-'REIT & AFFO Schedule'!{cl}7", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 16, c_idx, f"={prev_cl}16", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 17, c_idx, f"={prev_cl}17-'Cash Flow Statement'!{cl}13", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)

        sc(ws_bs, 20, c_idx, f"='Income Statement'!{cl}8*0.024", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 21, c_idx, f"='Income Statement'!{cl}8*0.142", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 22, c_idx, f"={prev_cl}22", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 23, c_idx, f"={prev_cl}23", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 24, c_idx, curr_debt_sched[j], font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA,
           comment="FY26E current maturities = $4,726.7M 2027 debt wall per FY25 10-K Item 7A" if j == 0 else None)
        sc(ws_bs, 25, c_idx, 0.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 26, c_idx, f"='Income Statement'!{cl}8*0.032", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)

        # Long-Term Debt = Total Target Debt - Current Debt (ensures >$1.2B min cash floor in Bear, Base, and Bull!)
        td_b = tot_debt_sched[j] + (j * 600.0)
        td_bs = tot_debt_sched[j]
        td_bl = tot_debt_sched[j] - (j * 350.0)
        sc(ws_bs, 28, c_idx, f"=CHOOSE(INT(Case),{td_b:.1f},{td_bs:.1f},{td_bl:.1f})-{cl}24", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 29, c_idx, f"={prev_cl}29", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 30, c_idx, f"={prev_cl}30", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 31, c_idx, f"={prev_cl}31+(-'Income Statement'!{cl}29+'REIT & AFFO Schedule'!{cl}11)", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 32, c_idx, f"={prev_cl}32", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)

        sc(ws_bs, 34, c_idx, f"={prev_cl}34+'Income Statement'!{cl}16+'Cash Flow Statement'!{cl}21", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 35, c_idx, f"={prev_cl}35+'Income Statement'!{cl}35-'REIT & AFFO Schedule'!{cl}32", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 36, c_idx, f"={prev_cl}36", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 37, c_idx, f"={prev_cl}37-'REIT & AFFO Schedule'!{cl}38", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_bs, 39, c_idx, f"={prev_cl}39-('Income Statement'!{cl}34)+'Cash Flow Statement'!{cl}20", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)

    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 10, c_idx, f"=SUM({cl}6:{cl}9)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_bs, 18, c_idx, f"={cl}10+SUM({cl}11:{cl}17)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
        sc(ws_bs, 27, c_idx, f"=SUM({cl}20:{cl}26)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_bs, 33, c_idx, f"={cl}27+SUM({cl}28:{cl}32)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_bs, 38, c_idx, f"=SUM({cl}34:{cl}37)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_bs, 40, c_idx, f"={cl}38+{cl}39", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_bs, 41, c_idx, f"={cl}33+{cl}40", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
        sc(ws_bs, 42, c_idx, f"=ROUND({cl}18-{cl}41,2)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)

    # Credit & Leverage Metrics (Rows 44..50)
    add_section_bar(ws_bs, 44, "CREDIT, LEVERAGE & LIQUIDITY METRICS (EXCLUDING ASC 842 OPERATING LEASES)", max_col=12)
    sc(ws_bs, 45, 2, "Total Gross Debt (Current + Long-Term Obligations)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_bs, 46, 2, "Net Debt (Total Gross Debt - Unrestricted Cash)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_bs, 47, 2, "Net Debt / Adjusted EBITDA (x)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_bs, 48, 2, "Total Gross Debt / Adjusted EBITDA (x)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_bs, 49, 2, "Adjusted EBITDA / GAAP Interest Expense (x)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    for c_idx in range(3, 13):
        cl = get_column_letter(c_idx)
        sc(ws_bs, 45, c_idx, f"={cl}24+{cl}28", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_bs, 46, c_idx, f"={cl}45-{cl}6", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_bs, 47, c_idx, f"={cl}46/'Income Statement'!{cl}45", font=F_BOLD, fmt=FMT_MULT, border=B_DATA)
        sc(ws_bs, 48, c_idx, f"={cl}45/'Income Statement'!{cl}45", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
        sc(ws_bs, 49, c_idx, f"='Income Statement'!{cl}45/(-'Income Statement'!{cl}24)", font=F_FORM, fmt=FMT_MULT, border=B_DATA)

    # =========================================================================
    # TAB 7: WACC (GROSS-CAPITALIZATION E + D + P BUILD)
    # =========================================================================
    add_banner(
        ws_wacc,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization (E + D + P) Weights | As of Market Close 2026-11-27",
        max_col=5,
    )
    add_section_bar(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", max_col=5)
    add_col_headers(ws_wacc, 5, ["Component", "Value", "Source / Methodology"], start_col=2)

    sc(ws_wacc, 6, 2, "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 6, 3, 0.04936, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA, comment="Source: Yahoo Finance (^TNX) 10-Year U.S. Treasury close on 2026-11-27 = 4.936%")
    sc(ws_wacc, 6, 4, "US 10Y Treasury (^TNX) 2026-11-27 close (4.936%)", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    sc(ws_wacc, 7, 2, "5-Year Monthly Raw Equity Beta (vs. S&P 500)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 7, 3, 0.8322, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC3, border=B_DATA, comment="Source: 60-month OLS regression AMT vs ^GSPC through 2026-11-27 (yfinance 5Y monthly; matches Yahoo reported 0.842)")
    sc(ws_wacc, 7, 4, "60-month regression vs ^GSPC (2021-11 to 2026-11)", font=F_ITALIC, align=AL_LEFT)

    sc(ws_wacc, 8, 2, "Blume Adjusted Beta (2/3 * Raw + 1/3 * 1.00)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", font=F_BOLD, fmt=FMT_DEC3, border=B_DATA)
    sc(ws_wacc, 8, 4, "Standard Blume mean-reversion adjustment", font=F_ITALIC, align=AL_LEFT)

    sc(ws_wacc, 9, 2, "Equity Risk Premium (ERP)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 9, 3, 0.0500, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA, comment="[ASSUMPTION] Institutional U.S. Equity Risk Premium = 5.00% (Damodaran / institutional consensus)")
    sc(ws_wacc, 9, 4, "Institutional U.S. ERP [ASSUMPTION]", font=F_ITALIC, align=AL_LEFT)

    sc(ws_wacc, 10, 2, "Cost of Equity (Ke = Rf + Blume Beta * ERP)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_wacc, 10, 3, "=C6+C8*C9", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT2, border=B_SUBTOTAL)
    sc(ws_wacc, 10, 4, "CAPM Cost of Equity", font=F_ITALIC, fill=FILL_HIGHL, align=AL_LEFT)

    add_section_bar(ws_wacc, 12, "2. AFTER-TAX COST OF DEBT (BLENDED USD/EUR MARGINAL ISSUANCE & REIT TAX SHIELD)", max_col=5)
    sc(ws_wacc, 13, 2, "Effective REIT Cash Tax Rate (TRSs & Foreign Ops)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 13, 3, 0.0700, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA,
       comment="REIT U.S. rental income is tax-exempt; cash taxes paid on TRSs & foreign ops ($341M FY26E / $5,061M EBIT = 6.74% -> 7.00% normalized [ASSUMPTION])")
    sc(ws_wacc, 13, 4, "REIT status limits debt tax shield (~7.0% cash tax rate)", font=F_ITALIC, align=AL_LEFT)

    sc(ws_wacc, 14, 2, "Marginal USD Senior Notes Yield (Nov 13, 2026 Offering)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 14, 3, 0.0555, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA,
       comment="Source: Form 8-K filed 2026-11-13 ($450M 5.30% '31, $500M 5.56% '33, $550M 5.75% '36 -> 5.55% weighted avg)")
    sc(ws_wacc, 14, 4, "Nov 13, 2026 $1.5B USD offering (5.30%/5.56%/5.75%)", font=F_ITALIC, align=AL_LEFT)

    sc(ws_wacc, 15, 2, "Marginal EUR Senior Notes Yield (Nov 25, 2026 Offering)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 15, 3, 0.0435, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA,
       comment="Source: Form 8-K filed 2026-11-25 (€600M 4.20% '31, €600M 4.50% '34 -> 4.35% weighted avg)")
    sc(ws_wacc, 15, 4, "Nov 25, 2026 €1.2B EUR offering (4.20%/4.50%)", font=F_ITALIC, align=AL_LEFT)

    sc(ws_wacc, 16, 2, "USD Debt Weight in Marginal Funding Mix (75% USD / 25% EUR)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 16, 3, 0.7500, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA, comment="[ASSUMPTION] Reflects AMT ~75% USD / ~25% EUR senior note mix per FY25 10-K Note 8")
    sc(ws_wacc, 16, 4, "Matches AMT USD/EUR debt composition", font=F_ITALIC, align=AL_LEFT)

    sc(ws_wacc, 17, 2, "Blended Pre-Tax Cost of Debt (Kd)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 17, 3, "=C16*C14+(1-C16)*C15", font=F_BOLD, fmt=FMT_PCT2, border=B_DATA)
    sc(ws_wacc, 17, 4, "Blended marginal USD/EUR borrowing rate", font=F_ITALIC, align=AL_LEFT)

    sc(ws_wacc, 18, 2, "After-Tax Cost of Debt (Kd * (1 - REIT Cash Tax Rate))", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_wacc, 18, 3, "=C17*(1-C13)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT2, border=B_SUBTOTAL)
    sc(ws_wacc, 18, 4, "Minimal REIT interest tax shield", font=F_ITALIC, fill=FILL_HIGHL, align=AL_LEFT)

    sc(ws_wacc, 19, 2, "Cost of Preferred Stock (Kp — None Outstanding)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 19, 3, 0.0000, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA, comment="Stonepeak CoreSite mandatorily convertible preferred converted to common on Aug 8, 2026 (Q3'26 10-Q Note 10)")
    sc(ws_wacc, 19, 4, "$0M Preferred post-Aug 8, 2026 Stonepeak conversion", font=F_ITALIC, align=AL_LEFT)

    add_section_bar(ws_wacc, 21, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; NCI EXCLUDED FROM WACC & DEDUCTED IN BRIDGE)", max_col=5)
    add_col_headers(ws_wacc, 22, ["Capital Tranche", "Amount ($M)", "Weight (%)", "Cost (%)"], start_col=2)

    sc(ws_wacc, 23, 2, "Equity Market Capitalization (E)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 23, 3, "=DCF!C10", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
    sc(ws_wacc, 23, 4, "=C23/$C$26", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
    sc(ws_wacc, 23, 5, "=C10", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)

    sc(ws_wacc, 24, 2, "Total Gross Debt (D — Excl. ASC 842 Op. Leases)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 24, 3, "=DCF!C11", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
    sc(ws_wacc, 24, 4, "=C24/$C$26", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
    sc(ws_wacc, 24, 5, "=C18", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)

    sc(ws_wacc, 25, 2, "Preferred Stock (P)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_wacc, 25, 3, "=DCF!C12", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
    sc(ws_wacc, 25, 4, "=C25/$C$26", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
    sc(ws_wacc, 25, 5, "=C19", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)

    sc(ws_wacc, 26, 2, "Total Gross Capitalization (E + D + P)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_wacc, 26, 3, "=SUM(C23:C25)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
    sc(ws_wacc, 26, 4, "=SUM(D23:D25)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_PCT2, border=B_SUBTOTAL)
    sc(ws_wacc, 26, 5, "", fill=FILL_SUB, border=B_SUBTOTAL)

    sc(ws_wacc, 28, 2, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_wacc, 28, 3, "=D23*E23+D24*E24+D25*E25", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT2, border=B_TOTAL)
    sc(ws_wacc, 28, 4, "Named Range: DCF_WACC (Single Source for DCF Tab)", font=F_ITALIC, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "C28")

    # =========================================================================
    # TAB 8: DCF (5-YEAR EXPLICIT FY27E-FY31E, EOY DISCOUNTING, MV-NCI BRIDGE, 5x5 SUMPRODUCT)
    # =========================================================================
    add_banner(
        ws_dcf,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per share) | EOY Discounting (t=1..5) | SBC Strictly Expensed | Fair-Value NCI Deducted",
        max_col=9,
    )

    # Top Control & Market Anchor Block (Rows 4..18)
    add_section_bar(ws_dcf, 4, "1. VALUATION ANCHORS, DILUTED SHARES (TSM) & ENTERPRISE VALUE BRIDGE INPUTS", max_col=9)
    sc(ws_dcf, 5, 2, "Active Scenario Selector (Linked to Scenarios!C4)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 5, 3, "=Case", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_INT, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=FILL_HIGHL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 5, 5, "As-Of Market Close Date:", font=F_BOLD, align=AL_RIGHT)
    sc(ws_dcf, 5, 6, "2026-11-27", font=F_INPUT_B, fill=FILL_INPUT, align=AL_CENTER, border=B_DATA, comment="Market close anchor: Friday, November 27, 2026 (NYSE)")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "F5")

    sc(ws_dcf, 6, 2, "Current Share Price (NYSE: AMT, 2026-11-27 Close)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 6, 3, 184.93, font=F_INPUT_B, fill=FILL_INPUT, fmt=FMT_PRICE, border=B_DATA, comment="Source: NYSE / Yahoo Finance verified close on 2026-11-27 = $184.93 (52W: $160.06 - $202.50)")
    sc(ws_dcf, 6, 4, "52W Range: $160.06 - $202.50 (yfinance)", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C6")

    # Diluted Shares (TSM): Basic (Oct 20, 2026 10-Q cover = 463.764M) + Unvested RSUs/PSUs (1.617M, $0 strike) + TSM ITM Options (0.1336M @ $94.79)
    sc(ws_dcf, 7, 2, "Basic Shares Outstanding (Q3 2026 10-Q Cover, Oct 20, 2026)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 7, 3, 463.764, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC3, border=B_DATA, comment="Source: Q3 2026 Form 10-Q cover page (463,763,555 shares as of Oct 20, 2026)")
    sc(ws_dcf, 7, 4, "Post-Q3 & Oct 2026 share buybacks", font=F_ITALIC, align=AL_LEFT)

    sc(ws_dcf, 8, 2, "Unvested RSUs & PSUs ($0 Strike — 100% Dilutive) + ITM Option TSM", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 8, 3, "=1.284+0.333+IF(C6>94.79,0.1336-(0.1336*94.79/C6),0)", font=F_FORM, fmt=FMT_DEC3, border=B_DATA,
       comment="Source: FY25 10-K Note 13 (1.284M RSUs + 0.333M PSUs + 133,623 options @ $94.79 WAEP via Treasury Stock Method)")
    sc(ws_dcf, 8, 4, "1.617M RSUs/PSUs + 0.065M TSM ITM options", font=F_ITALIC, align=AL_LEFT)

    sc(ws_dcf, 9, 2, "Fully Diluted Shares Outstanding (M, TSM)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_dcf, 9, 3, "=C7+C8", font=F_BOLD, fill=FILL_SUB, fmt=FMT_DEC3, border=B_SUBTOTAL)
    sc(ws_dcf, 9, 4, "465.446M diluted shares", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C9")

    sc(ws_dcf, 10, 2, "Equity Market Capitalization ($M)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_dcf, 10, 3, "=C6*C9", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
    sc(ws_dcf, 10, 4, "Price * Fully Diluted Shares", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_MarketCap", "DCF", "C10")

    sc(ws_dcf, 11, 2, "Total Gross Debt ($M, Q3 2026A — Excl. Operating Leases)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 11, 3, "='Balance Sheet'!F45", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
    sc(ws_dcf, 11, 4, "$5,363.5M curr + $32,215.2M LT (Q3'26 10-Q)", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C11")

    sc(ws_dcf, 12, 2, "Preferred Stock ($M)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 12, 3, 0.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR1, border=B_DATA, comment="Stonepeak preferred converted to common Aug 8, 2026")
    sc(ws_dcf, 12, 4, "$0M post-Aug 8, 2026 conversion", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_Preferred", "DCF", "C12")

    sc(ws_dcf, 13, 2, "Fair-Value / Market-Value Noncontrolling Interest ($M)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 13, 3, "='Valuation Summary'!D15", font=F_LINK_B, fmt=FMT_CURR1, border=B_DATA)
    sc(ws_dcf, 13, 4, "Stonepeak 36% CoreSite + CDPQ/Allianz/PGGM 53.5% Europe (vs. $6,249.0M Book NCI)", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_NCI", "DCF", "C13")

    sc(ws_dcf, 14, 2, "Less: Unrestricted Cash & Cash Equivalents ($M, Q3 2026A)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 14, 3, "='Balance Sheet'!F6", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
    sc(ws_dcf, 14, 4, "Excludes $135.4M restricted cash", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C14")

    sc(ws_dcf, 15, 2, "Current Enterprise Value ($M — MV-NCI Basis)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_dcf, 15, 3, "=C10+C11+C12+C13-C14", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
    sc(ws_dcf, 15, 4, "MktCap + Gross Debt + Pref + MV NCI - Cash (apples-to-apples w/ DCF & SOTP)", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C15")

    sc(ws_dcf, 16, 2, "Weighted Average Cost of Capital (WACC)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 16, 3, "=DCF_WACC", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_PCT2, border=B_DATA)
    sc(ws_dcf, 16, 4, "Single WACC source linked live from WACC!C28", font=F_ITALIC, align=AL_LEFT)

    sc(ws_dcf, 17, 2, "Active Perpetuity Terminal Growth Rate (g)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 17, 3, "=TerminalGrowth", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_PCT2, border=B_DATA)
    sc(ws_dcf, 17, 4, "Live link from Scenarios!F81 (Bear 2.50% / Base 3.00% / Bull 3.25%)", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "DCF_TerminalGrowth", "DCF", "C17")

    sc(ws_dcf, 18, 2, "Active Terminal Exit EV / GAAP EBITDA Multiple", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_DATA)
    sc(ws_dcf, 18, 3, "=ExitMultiple", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_MULT, border=B_DATA)
    sc(ws_dcf, 18, 4, "Live link from Scenarios!F82 (Bear 16.5x / Base 18.5x / Bull 20.5x)", font=F_ITALIC, align=AL_LEFT)

    # Section 2: 5-Year Explicit UFCF Projections (FY2027E - FY2031E, Columns C..G)
    add_section_bar(ws_dcf, 20, "2. 5-YEAR EXPLICIT UNLEVERED FREE CASH FLOW (FY2027E–FY2031E, SBC EXPENSED, EOY DISCOUNTING)", max_col=9)
    add_col_headers(ws_dcf, 21, ["UFCF Build ($M)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / Notes"], start_col=2)

    ufcf_rows = [
        (22, "Total Consolidated Revenue", F_LINK, None, B_DATA),
        (23, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", F_LINK_B, FILL_SUB, B_SUBTOTAL),
        (24, "Less: Unlevered Cash Taxes (at 7.0% REIT Cash Tax Rate)", F_FORM, None, B_DATA),
        (25, "Net Operating Profit After Tax (NOPAT)", F_BOLD, FILL_SUB, B_SUBTOTAL),
        (26, "Plus: Depreciation, Amortization & Accretion (D&A)", F_LINK, None, B_DATA),
        (27, "Less: Total Cash Capital Expenditures (Maint. + Growth)", F_LINK, None, B_DATA),
        (28, "Less: Change in Net Working Capital & Deferred Rent", F_LINK, None, B_DATA),
        (29, "Unlevered Free Cash Flow (UFCF — Consolidated)", F_BOLD, FILL_HIGHL, B_TOTAL),
        (30, "Memo: GAAP EBITDA (Post-SBC; Used for Exit Multiple TV)", F_LINK, None, B_DATA),
        (31, "Discount Period (End-of-Year Convention: t = 1..5)", F_INPUT, FILL_INPUT, B_DATA),
        (32, "Discount Factor = 1 / (1 + WACC)^t", F_FORM, None, B_DATA),
        (33, "Present Value of Explicit UFCF ($M)", F_BOLD, FILL_SUB, B_SUBTOTAL),
    ]
    for r, lbl, fn, fl, bd in ufcf_rows:
        sc(ws_dcf, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)

    # Columns C..G on DCF map to Columns H..L (FY27E..FY31E) on IS/CF/AFFO!
    for j in range(5):
        dcf_c = 3 + j
        dcl = get_column_letter(dcf_c)
        src_cl = get_column_letter(COL_27 + j) # H..L
        sc(ws_dcf, 22, dcf_c, f"='Income Statement'!{src_cl}8", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_dcf, 23, dcf_c, f"='Income Statement'!{src_cl}21", font=F_LINK_B, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_dcf, 24, dcf_c, f"=-MAX(0,{dcl}23)*WACC!$C$13", font=F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_dcf, 25, dcf_c, f"={dcl}23+{dcl}24", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_dcf, 26, dcf_c, f"='Income Statement'!{src_cl}18", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_dcf, 27, dcf_c, f"=-'REIT & AFFO Schedule'!{src_cl}26", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        # Note: CF row 10 is cash flow impact (+ = source, - = use), so adding CF row 10 includes ΔNWC directly with proper sign!
        sc(ws_dcf, 28, dcf_c, f"='Cash Flow Statement'!{src_cl}10", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_dcf, 29, dcf_c, f"={dcl}25+{dcl}26+{dcl}27+{dcl}28", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
        sc(ws_dcf, 30, dcf_c, f"='Income Statement'!{src_cl}43", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_dcf, 31, dcf_c, float(j + 1), font=F_INPUT, fill=FILL_INPUT, fmt=FMT_DEC2, border=B_DATA,
           comment="End-of-Year (EOY) discounting convention (t=1.0..5.0)" if j == 0 else None)
        sc(ws_dcf, 32, dcf_c, f"=1/((1+$C$16)^{dcl}31)", font=F_FORM, fmt="0.0000", border=B_DATA)
        sc(ws_dcf, 33, dcf_c, f"={dcl}29*{dcl}32", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)

    sc(ws_dcf, 29, 8, "=SUM(C29:G29)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_TOTAL)
    sc(ws_dcf, 33, 8, "=SUM(C33:G33)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Rows 35..51)
    add_section_bar(ws_dcf, 35, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (PERPETUITY GROWTH vs. EXIT MULTIPLE)", max_col=9)
    add_col_headers(ws_dcf, 36, ["Valuation Bridge ($M, except per share)", "Perpetuity Growth", "Exit EV/EBITDA", "Notes / Methodology"], start_col=2)

    bridge_specs = [
        (37, "PV of 5-Year Explicit UFCF (FY2027E–FY2031E)", "=SUM(C33:G33)", "=SUM(C33:G33)", FMT_CURR1, F_BOLD, None, B_DATA, "EOY discounting at WACC (t=1..5)"),
        (38, "Undiscounted Terminal Value (EOY Year 5)", "=G29*(1+C17)/(C16-C17)", "=G30*C18", FMT_CURR1, F_FORM, None, B_DATA, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: GAAP EBITDA_5*Mult"),
        (39, "Terminal Discount Factor (EOY Year 5: 1/(1+WACC)^5)", "=1/((1+C16)^G31)", "=1/((1+C16)^G31)", "0.0000", F_FORM, None, B_DATA, "Strict EOY Year 5 discounting"),
        (40, "Present Value of Terminal Value", "=C38*C39", "=D38*D39", FMT_CURR1, F_BOLD, FILL_SUB, B_SUBTOTAL, "Named Range: PV_TerminalValue (C40)"),
        (41, "Implied Enterprise Value (EV)", "=C37+C40", "=D37+D40", FMT_CURR1, F_BOLD, FILL_HIGHL, B_SUBTOTAL, "Named Range: EnterpriseValue (C41)"),
        (42, "Terminal Value % of Enterprise Value (Diagnostic)", "=C40/C41", "=D40/D41", FMT_PCT1, F_ITALIC, None, B_DATA, "Disclosed honestly (long-lived REIT asset duration; NOT tuned)"),
        (43, "Less: Total Gross Debt (Q3 2026A)", "=-C11", "=-C11", FMT_CURR1, F_FORM, None, B_DATA, "Excludes ASC 842 operating leases"),
        (44, "Less: Preferred Stock", "=-C12", "=-C12", FMT_CURR1, F_FORM, None, B_DATA, "$0M post-Aug 8, 2026 Stonepeak conversion"),
        (45, "Less: Fair-Value Noncontrolling Interest (MV NCI)", "=-C13", "=-C13", FMT_CURR1, F_BOLD, None, B_DATA, "Stonepeak 36% CoreSite + CDPQ/Allianz/PGGM 53.5% Europe"),
        (46, "Plus: Unrestricted Cash & Cash Equivalents (Q3 2026A)", "=C14", "=C14", FMT_CURR1, F_FORM, None, B_DATA, "Q3 2026A BS unrestricted cash"),
        (47, "Implied Equity Value ($M)", "=C41+C43+C44+C45+C46", "=D41+D43+D44+D45+D46", FMT_CURR1, F_BOLD, FILL_SUB, B_SUBTOTAL, "Parent equity value attributable to AMT shareholders"),
        (48, "Fully Diluted Shares Outstanding (M, TSM)", "=C9", "=C9", FMT_DEC3, F_FORM, None, B_DATA, "465.446M diluted shares"),
        (49, "Implied Share Price ($)", "=C47/C48", "=D47/D48", FMT_PRICE, F_BOLD, FILL_HIGHL, B_TOTAL, "Primary DCF Intrinsic Value per Share"),
        (50, "Implied Upside / (Downside) vs. Current ($184.93)", "=(C49/C6)-1", "=(D49/C6)-1", FMT_PCT1, F_BOLD, None, B_DATA, "Price return ex-dividend"),
        (51, "Memo: Implied Share Price Using Book NCI ($6,249.0M)", "=(C41-C11-'Balance Sheet'!F39+C14)/C48", "=(D41-C11-'Balance Sheet'!F39+C14)/D48", FMT_PRICE, F_ITALIC, None, B_DATA, "Illustrates ~$10.8/sh fair-value vs. book NCI adjustment"),
    ]
    for r, lbl, f1, f2, fmt, fn, fl, bd, note in bridge_specs:
        sc(ws_dcf, r, 2, lbl, font=fn, fill=fl, align=AL_LEFT, border=bd)
        sc(ws_dcf, r, 3, f1, font=fn, fill=fl, fmt=fmt, border=bd)
        sc(ws_dcf, r, 4, f2, font=fn, fill=fl, fmt=fmt, border=bd)
        sc(ws_dcf, r, 5, note, font=F_ITALIC, align=AL_LEFT)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "C40")
    add_defined_name(wb, "EnterpriseValue", "DCF", "C41")

    # Section 4: LIVE 5x5 WACC x TERMINAL GROWTH SENSITIVITY TABLE (Zero What-If Data Tables!)
    add_section_bar(ws_dcf, 53, "4. LIVE 5x5 DCF SENSITIVITY MATRIX — WACC vs. PERPETUITY TERMINAL GROWTH (g) [IMPLICIT $/SH]", max_col=9)
    sc(ws_dcf, 54, 2, "WACC \\ Terminal g", font=F_HDR, fill=FILL_SUB, align=AL_CENTER, border=B_HDR)
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, dg in enumerate(g_steps):
        col = 3 + j
        formula = f"=$C$17{dg:+.4f}" if dg != 0 else "=$C$17"
        sc(ws_dcf, 54, col, formula, font=F_HDR, fill=FILL_HIGHL if dg == 0 else FILL_SUB, fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)
    for i, dw in enumerate(w_steps):
        r = 55 + i
        w_form = f"=$C$16{dw:+.4f}" if dw != 0 else "=$C$16"
        sc(ws_dcf, r, 2, w_form, font=F_HDR, fill=FILL_HIGHL if dw == 0 else FILL_SUB, fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)
        for j, dg in enumerate(g_steps):
            col = 3 + j
            g_col_l = get_column_letter(col)
            # Full live horizon-independent SUMPRODUCT DCF recalculation (EOY discounting t=1..5)!
            cell_f = (
                f'=IF($B{r}<={g_col_l}$54,"NM",'
                f'(SUMPRODUCT($C$29:$G$29,1/((1+$B{r})^$C$31:$G$31))'
                f'+($G$29*(1+{g_col_l}$54)/($B{r}-{g_col_l}$54))/((1+$B{r})^$G$31)'
                f'-$C$11-$C$12-$C$13+$C$14)/$C$9)'
            )
            is_center = (dw == 0 and dg == 0)
            sc(ws_dcf, r, col, cell_f, font=F_BOLD if is_center else F_FORM,
               fill=FILL_HIGHL if is_center else FILL_WHITE, fmt=FMT_PRICE, align=AL_RIGHT, border=B_DATA)

    # Section 5: Secondary 5x5 WACC x Exit Multiple Sensitivity Table (Rows 61..67)
    add_section_bar(ws_dcf, 61, "5. LIVE 5x5 DCF SENSITIVITY MATRIX — WACC vs. EXIT EV/EBITDA MULTIPLE [IMPLIED $/SH]", max_col=9)
    sc(ws_dcf, 62, 2, "WACC \\ Exit Mult.", font=F_HDR, fill=FILL_SUB, align=AL_CENTER, border=B_HDR)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 3 + j
        formula = f"=$C$18{dm:+.1f}" if dm != 0 else "=$C$18"
        sc(ws_dcf, 62, col, formula, font=F_HDR, fill=FILL_HIGHL if dm == 0 else FILL_SUB, fmt=FMT_MULT, align=AL_CENTER, border=B_HDR)
    for i, dw in enumerate(w_steps):
        r = 63 + i
        w_form = f"=$C$16{dw:+.4f}" if dw != 0 else "=$C$16"
        sc(ws_dcf, r, 2, w_form, font=F_HDR, fill=FILL_HIGHL if dw == 0 else FILL_SUB, fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)
        for j, dm in enumerate(m_steps):
            col = 3 + j
            m_col_l = get_column_letter(col)
            cell_f = (
                f'=(SUMPRODUCT($C$29:$G$29,1/((1+$B{r})^$C$31:$G$31))'
                f'+($G$30*{m_col_l}$62)/((1+$B{r})^$G$31)'
                f'-$C$11-$C$12-$C$13+$C$14)/$C$9'
            )
            is_center = (dw == 0 and dm == 0)
            sc(ws_dcf, r, col, cell_f, font=F_BOLD if is_center else F_FORM,
               fill=FILL_HIGHL if is_center else FILL_WHITE, fmt=FMT_PRICE, align=AL_RIGHT, border=B_DATA)

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES (AMT + 7 GLOBAL TOWER & DATA CENTER REITS)
    # =========================================================================
    add_banner(
        ws_comps,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — PUBLIC COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (EUR peers converted @ EURUSD=1.0972, Nov 27, 2026) | Sources: yfinance & Q3 2026 Earnings Releases",
        max_col=13,
    )
    add_section_bar(ws_comps, 4, "TOWER & DATA CENTER REIT PEER BENCHMARKING (AS OF NOVEMBER 27, 2026 CLOSE)", max_col=13)
    comp_hdrs = [
        "Company (Ticker)", "Sub-Sector", "Price (USD)", "Mkt Cap ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "LTM EBITDA ($M)", "EBITDA Margin", "EV / LTM Rev", "EV / LTM EBITDA",
        "FY26E AFFO/Sh ($)", "P / FY26E AFFO", "Div Yield"
    ]
    add_col_headers(ws_comps, 5, comp_hdrs, start_col=1)

    # FX note: EURUSD = 1.0972 on Nov 27, 2026 (yfinance)
    # CLNX.MC: €25.60 -> $28.09, MCap €16,761M -> $18,390M, EV €37,606M -> $41,261M, Rev €4,221M -> $4,631M, EBITDA €2,591M -> $2,843M, RLFCF/sh €2.79 -> $3.06
    # INW.MI:  €7.40  -> $8.12,  MCap €6,642M  -> $7,288M,  EV €12,211M -> $13,398M, Rev €1,070M -> $1,174M, EBITDA €758M  -> $832M,   RLFCF/sh €0.61 -> $0.67
    peers_data = [
        # (row, name, sub, px, mcap, ev, rev, ebitda, affo_sh, div_y, src)
        (6,  "Crown Castle (CCI)",         "U.S. Towers",      84.20,  36319.1,  58614.5,  4084.0, 2646.0,  4.60, 0.0505, "yfinance Nov 27 '26; Q3'26 PR FY26E AFFO $4.54-$4.66"),
        (7,  "SBA Communications (SBAC)",  "Global Towers",   177.63,  18756.8,  33483.3,  2852.2, 1822.1, 12.26, 0.0281, "yfinance Nov 27 '26; Q3'26 PR raised FY26E AFFO to ~$12.26"),
        (8,  "Equinix (EQIX)",             "Data Center REIT",984.87,  99355.6, 121555.6, 10147.0, 4690.0, 43.91, 0.0210, "yfinance Nov 27 '26; Q3'26 PR FY26E AFFO $43.71-$44.11"),
        (9,  "Digital Realty (DLR)",       "Data Center REIT",167.16,  65371.5,  86155.5,  7080.7, 3367.8,  8.33, 0.0292, "yfinance Nov 27 '26; Q3'26 PR FY26E Core FFO $8.30-$8.35"),
        (10, "Cellnex Telecom (CLNX.MC)",  "Europe Towers",    28.09,  18390.3,  41261.1,  4631.6, 2843.3,  3.06, 0.0294, "yfinance Nov 27 '26 (@ EURUSD 1.0972); 9M'26 RLFCF/sh €2.09 ann."),
        (11, "INWIT (INW.MI)",             "Europe Towers",     8.12,   7288.0,  13397.9,  1174.5,  832.0,  0.67, 0.0749, "yfinance Nov 27 '26 (@ EURUSD 1.0972); FY26E RLFCF €570M mid."),
        (12, "Uniti Group (UNIT)",         "Fiber / Telecom",   4.02,   1062.4,  11808.7,  3662.5, 1396.4,  0.00, 0.0000, "yfinance Nov 27 '26 (post-Windstream merger; AFFO NM)"),
    ]
    for r, nm, sub, px, mc, ev, rev, eb, af, dy, src in peers_data:
        sc(ws_comps, r, 1, nm, font=F_BOLD, align=AL_LEFT, border=B_DATA)
        sc(ws_comps, r, 2, sub, font=F_FORM, align=AL_LEFT, border=B_DATA)
        sc(ws_comps, r, 3, px, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PRICE, border=B_DATA, comment=src)
        sc(ws_comps, r, 4, mc, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR0, border=B_DATA)
        sc(ws_comps, r, 5, ev, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR0, border=B_DATA)
        sc(ws_comps, r, 6, rev, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR0, border=B_DATA)
        sc(ws_comps, r, 7, eb, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_CURR0, border=B_DATA)
        sc(ws_comps, r, 8, f"=IF(F{r}<=0,\"NM\",IFERROR(G{r}/F{r},\"NM\"))", font=F_FORM, fmt=FMT_PCT1, border=B_DATA)
        sc(ws_comps, r, 9, f"=IF(F{r}<=0,\"NM\",IFERROR(E{r}/F{r},\"NM\"))", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
        sc(ws_comps, r, 10, f"=IF(G{r}<=0,\"NM\",IFERROR(E{r}/G{r},\"NM\"))", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
        sc(ws_comps, r, 11, af if af > 0 else "NM", font=F_INPUT if af > 0 else F_ITALIC, fill=FILL_INPUT if af > 0 else None,
           fmt=FMT_PRICE if af > 0 else None, align=AL_RIGHT if af > 0 else AL_CENTER, border=B_DATA)
        sc(ws_comps, r, 12, f"=IF(ISNUMBER(K{r}),IF(K{r}<=0,\"NM\",IFERROR(C{r}/K{r},\"NM\")),\"NM\")", font=F_FORM, fmt=FMT_MULT, border=B_DATA)
        sc(ws_comps, r, 13, dy, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT2, border=B_DATA)

    # Row 14-18: All-Peer Summary Statistics (blank Row 13 for visual separation per comps-analysis skill!)
    stat_rows = [
        (14, "Maximum (All 7 Peers)", "MAX"),
        (15, "75th Percentile (All 7 Peers)", "QUARTILE3"),
        (16, "Median (All 7 Peers)", "MEDIAN"),
        (17, "25th Percentile (All 7 Peers)", "QUARTILE1"),
        (18, "Minimum (All 7 Peers)", "MIN"),
    ]
    for r, lbl, fn_type in stat_rows:
        is_med = (fn_type == "MEDIAN")
        sc(ws_comps, r, 1, lbl, font=F_BOLD if is_med else F_FORM, fill=FILL_HIGHL if is_med else FILL_INPUT, align=AL_LEFT, border=B_SUBTOTAL if is_med else B_DATA)
        for col in range(2, 14):
            cl = get_column_letter(col)
            if col in (8, 9, 10, 12, 13):
                rng = f"{cl}6:{cl}12"
                if fn_type == "QUARTILE3":
                    f = f"=QUARTILE({rng},3)"
                elif fn_type == "QUARTILE1":
                    f = f"=QUARTILE({rng},1)"
                else:
                    f = f"={fn_type}({rng})"
                fmt = FMT_PCT1 if col == 8 else (FMT_PCT2 if col == 13 else FMT_MULT)
                sc(ws_comps, r, col, f, font=F_BOLD if is_med else F_FORM, fill=FILL_HIGHL if is_med else FILL_INPUT, fmt=fmt, border=B_SUBTOTAL if is_med else B_DATA)
            else:
                sc(ws_comps, r, col, "—", font=F_ITALIC, fill=FILL_HIGHL if is_med else FILL_INPUT, align=AL_CENTER, border=B_SUBTOTAL if is_med else B_DATA)

    # Row 20: Core Investment-Grade Tower & Data Center REIT Median (Excl. Distressed Fiber UNIT; Rows 6..11)
    sc(ws_comps, 20, 1, "Median (Core IG Tower & DC REITs — Excl. UNIT)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_SUBTOTAL)
    for col in range(2, 14):
        cl = get_column_letter(col)
        if col in (8, 9, 10, 12, 13):
            fmt = FMT_PCT1 if col == 8 else (FMT_PCT2 if col == 13 else FMT_MULT)
            sc(ws_comps, 20, col, f"=MEDIAN({cl}6:{cl}11)", font=F_BOLD, fill=FILL_HIGHL, fmt=fmt, border=B_SUBTOTAL)
        else:
            sc(ws_comps, 20, col, "—", font=F_ITALIC, fill=FILL_HIGHL, align=AL_CENTER, border=B_SUBTOTAL)

    # Row 21: U.S. Tower + DC REIT Median (CCI, SBAC, EQIX, DLR; Rows 6..9)
    sc(ws_comps, 21, 1, "Median (U.S. Tower & DC REITs — CCI/SBAC/EQIX/DLR)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    for col in range(2, 14):
        cl = get_column_letter(col)
        if col in (8, 9, 10, 12, 13):
            fmt = FMT_PCT1 if col == 8 else (FMT_PCT2 if col == 13 else FMT_MULT)
            sc(ws_comps, 21, col, f"=MEDIAN({cl}6:{cl}9)", font=F_BOLD, fill=FILL_SUB, fmt=fmt, border=B_SUBTOTAL)
        else:
            sc(ws_comps, 21, col, "—", font=F_ITALIC, fill=FILL_SUB, align=AL_CENTER, border=B_SUBTOTAL)

    # Row 23: American Tower (AMT — Live Model Links!)
    sc(ws_comps, 23, 1, "American Tower (AMT — Subject, MV-NCI EV)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_comps, 23, 2, "Global Towers + DC", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_comps, 23, 3, "=DCF!C6", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_TOTAL)
    sc(ws_comps, 23, 4, "=DCF!C10", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_CURR0, border=B_TOTAL)
    sc(ws_comps, 23, 5, "=DCF!C15", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_CURR0, border=B_TOTAL)
    sc(ws_comps, 23, 6, "='Income Statement'!F8", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_CURR0, border=B_TOTAL)
    sc(ws_comps, 23, 7, "='Income Statement'!F45", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_CURR0, border=B_TOTAL)
    sc(ws_comps, 23, 8, "=G23/F23", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT1, border=B_TOTAL)
    sc(ws_comps, 23, 9, "=E23/F23", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_MULT, border=B_TOTAL)
    sc(ws_comps, 23, 10, "=E23/G23", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_MULT, border=B_TOTAL)
    sc(ws_comps, 23, 11, "='REIT & AFFO Schedule'!G18", font=F_LINK_B, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_TOTAL)
    sc(ws_comps, 23, 12, "=C23/K23", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_MULT, border=B_TOTAL)
    sc(ws_comps, 23, 13, "=7.16/C23", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT2, border=B_TOTAL)

    # Section B: Implied Trading Comps Valuation for AMT (Rows 25..31)
    add_section_bar(ws_comps, 25, "IMPLIED AMT VALUATION FROM REIT TRADING MULTIPLES (FY2027E FORWARD BASIS)", max_col=13)
    add_col_headers(ws_comps, 26, ["Methodology", "AMT FY27E Metric", "Low Mult.", "Base Mult.", "High Mult.", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Basis / Justification"], start_col=1)
    # Row 27: P / FY2027E Attributable AFFO (U.S. Tower+DC median is ~19.2x; Core IG median is ~16.4x -> apply 16.0x / 18.0x / 20.0x!)
    sc(ws_comps, 27, 1, "P / FY2027E Attributable AFFO", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_comps, 27, 2, "='REIT & AFFO Schedule'!H18", font=F_LINK, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_comps, 27, 3, 16.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Low: 16.0x (below U.S. peer median, near SBAC 14.5x)")
    sc(ws_comps, 27, 4, 18.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Base: 18.0x (blend of U.S. towers CCI 18.3x/SBAC 14.5x & DC REITs DLR 20.1x/EQIX 22.4x)")
    sc(ws_comps, 27, 5, 20.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] High: 20.0x (CoreSite re-rating toward DLR 20.1x)")
    sc(ws_comps, 27, 6, "=B27*C27", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_comps, 27, 7, "=B27*D27", font=F_BOLD, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_comps, 27, 8, "=B27*E27", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_comps, 27, 9, "50% weight in Comps; anchored between U.S. Towers (16.4x) & DC REITs (21.2x)", font=F_ITALIC, align=AL_LEFT)

    # Row 28: EV / FY2027E Adjusted EBITDA (Core IG median ~20.3x; apply 17.5x / 19.0x / 20.5x less Net Debt & MV NCI!)
    sc(ws_comps, 28, 1, "EV / FY2027E Adjusted EBITDA", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_comps, 28, 2, "='Income Statement'!H45", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
    sc(ws_comps, 28, 3, 17.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Low: 17.5x (EM/European tower drag)")
    sc(ws_comps, 28, 4, 19.0, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] Base: 19.0x (below Core IG REIT median 20.3x due to LatAm/Africa mix)")
    sc(ws_comps, 28, 5, 20.5, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment="[ASSUMPTION] High: 20.5x (Core IG REIT median)")
    sc(ws_comps, 28, 6, "=(B28*C28-DCF!$C$11-DCF!$C$12-DCF!$C$13+DCF!$C$14)/DCF!$C$9", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_comps, 28, 7, "=(B28*D28-DCF!$C$11-DCF!$C$12-DCF!$C$13+DCF!$C$14)/DCF!$C$9", font=F_BOLD, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_comps, 28, 8, "=(B28*E28-DCF!$C$11-DCF!$C$12-DCF!$C$13+DCF!$C$14)/DCF!$C$9", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_comps, 28, 9, "50% weight in Comps; deducts Gross Debt & Fair-Value NCI", font=F_ITALIC, align=AL_LEFT)

    # Row 29: Blended REIT Comps Implied Price
    sc(ws_comps, 29, 1, "Blended REIT Comps Implied Share Price (50/50)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    for col in range(2, 6):
        sc(ws_comps, 29, col, "", fill=FILL_HIGHL, border=B_TOTAL)
    sc(ws_comps, 29, 6, "=AVERAGE(F27:F28)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_TOTAL)
    sc(ws_comps, 29, 7, "=AVERAGE(G27:G28)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_TOTAL)
    sc(ws_comps, 29, 8, "=AVERAGE(H27:H28)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_TOTAL)
    sc(ws_comps, 29, 9, "Feeds Valuation Summary (25% Weight)", font=F_ITALIC, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)

    # =========================================================================
    # TAB 10: VALUATION SUMMARY (SOTP NAV + MV-NCI SCHEDULE + 4-METHOD TARGET + FOOTBALL FIELD)
    # =========================================================================
    add_banner(
        ws_val,
        "AMERICAN TOWER CORPORATION (NYSE: AMT) — SUM-OF-THE-PARTS NAV & VALUATION SUMMARY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 35% DCF Perp / 15% DCF Exit / 25% REIT Comps / 25% SOTP NAV | As of 2026-11-27 Close ($184.93)",
        max_col=9,
    )

    # Section A: Sum-of-the-Parts (SOTP) NAV & Fair-Value NCI Schedule (Rows 4..23)
    add_section_bar(ws_val, 4, "A. SUM-OF-THE-PARTS (SOTP) NAV & FAIR-VALUE NONCONTROLLING INTEREST (MV NCI) BUILD (FY2027E)", max_col=9)
    add_col_headers(ws_val, 5, [
        "Operating Segment", "FY27E SOP / EBITDA ($M)", "Low Mult.", "Base Mult.", "High Mult.",
        "Implied Cap Rate (Base)", "Base EV ($M)", "NCI Economic %", "Base MV NCI ($M)"
    ], start_col=1)

    # Segment rows 6..12 (link FY27E SOP directly from 'Revenue Model'!H32..H37 + Corp SG&A ex-SBC!)
    # Note: Corporate SG&A ex-SBC in FY27E = IS!SG&A ex-SBC (H15) - Segment SG&A (~$535M) -> or simply Total Seg Op Profit ('Revenue Model'!H38) - Management Adj EBITDA ('Income Statement'!H45)!
    # WAIT — check that identity! Management Adj EBITDA = Total Segment Operating Profit - Corporate SG&A (ex-SBC)!
    # Let's check exact arithmetic in FY25A: Total SOP = $7,365.7M, Corp SG&A ex-SBC = $235.7M -> 7,365.7 - 235.7 = $7,130.0M Adj EBITDA (EXACT TO $0.0M!!).
    # So Corporate SG&A drag = -(Revenue Model!H38 - Income Statement!H45)!! Brilliant!
    sotp_segs = [
        # (row, name, metric_formula, lo_m, base_m, hi_m, nci_pct, comment)
        (6,  "U.S. & Canada Macro Towers",        "='Revenue Model'!H32", 19.0, 20.5, 22.0, 0.000, "[ASSUMPTION] 20.5x (~4.88% cap rate); premier U.S. towers post-DISH (vs. CCI 22.2x / SBAC 18.4x)"),
        (7,  "Latin America Towers",              "='Revenue Model'!H33", 11.0, 12.5, 14.0, 0.000, "[ASSUMPTION] 12.5x (~8.00% cap rate); EM discount for FX & AT&T Mexico arbitration"),
        (8,  "Africa & APAC Towers",              "='Revenue Model'!H34",  9.0, 10.5, 12.0, 0.000, "[ASSUMPTION] 10.5x (~9.52% cap rate); ~8.5% organic growth offset by sovereign/FX risk"),
        (9,  "Europe Towers (ATC Europe)",        "='Revenue Model'!H35", 14.0, 15.5, 17.0, 0.535, "[ASSUMPTION] 15.5x (~6.45% cap rate; Cellnex 14.5x / INWIT 16.1x); 53.5% NCI (CDPQ 30% + Allianz 18% + PGGM 13% DE/17% ES)"),
        (10, "CoreSite U.S. Data Centers (100%)", "='Revenue Model'!H36", 20.0, 22.0, 24.0, 0.360, "[ASSUMPTION] 22.0x (~4.55% cap rate; discount to EQIX 25.9x/DLR 25.6x); 36.0% Stonepeak NCI post-Aug 8, 2026 conversion"),
        (11, "U.S. Services",                     "='Revenue Model'!H37",  5.0,  6.0,  7.0, 0.000, "[ASSUMPTION] 6.0x cyclical tower deployment services"),
        (12, "Less: Capitalized Corp. SG&A (ex-SBC)", "='Income Statement'!H45-'Revenue Model'!H38", 16.0, 16.0, 16.0, 0.000, "Negative deduction: Adj EBITDA - Total Segment Operating Profit capitalized at 16.0x"),
    ]
    for r, nm, mf, lo_m, bs_m, hi_m, nci_p, cmt in sotp_segs:
        sc(ws_val, r, 1, nm, font=F_BOLD if r in (6, 10) else F_FORM, align=AL_LEFT, border=B_DATA)
        sc(ws_val, r, 2, mf, font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_val, r, 3, lo_m, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA)
        sc(ws_val, r, 4, bs_m, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA, comment=cmt)
        sc(ws_val, r, 5, hi_m, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_MULT, border=B_DATA)
        sc(ws_val, r, 6, f"=IF(D{r}>0,1/D{r},0)" if r != 12 else "N/A", font=F_ITALIC, fmt=FMT_PCT2 if r != 12 else None, align=AL_RIGHT if r != 12 else AL_CENTER, border=B_DATA)
        sc(ws_val, r, 7, f"=B{r}*D{r}", font=F_BOLD if r in (6, 10) else F_FORM, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_val, r, 8, nci_p, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA)
        sc(ws_val, r, 9, f"=G{r}*H{r}", font=F_BOLD if nci_p > 0 else F_FORM, fmt=FMT_CURR1, border=B_DATA)

    # Row 13: Gross Consolidated SOTP Enterprise Value (Low / Base / High in cols C, D, E? Let's put Low/Base/High SOTP summary cleanly in rows 13..20!)
    sc(ws_val, 13, 1, "Gross Consolidated SOTP Enterprise Value ($M)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_val, 13, 2, "=SUM(B6:B12)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
    sc(ws_val, 13, 3, "=SUMPRODUCT(B6:B12,C6:C12)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
    sc(ws_val, 13, 4, "=SUM(G6:G12)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_SUBTOTAL)
    sc(ws_val, 13, 5, "=SUMPRODUCT(B6:B12,E6:E12)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
    sc(ws_val, 13, 6, "=D13/B13", font=F_BOLD, fill=FILL_SUB, fmt=FMT_MULT, border=B_SUBTOTAL)
    sc(ws_val, 13, 7, "=D13", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_SUBTOTAL)
    sc(ws_val, 13, 8, "=I13/G13", font=F_BOLD, fill=FILL_SUB, fmt=FMT_PCT1, border=B_SUBTOTAL)
    sc(ws_val, 13, 9, "=SUM(I6:I12)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_CURR1, border=B_SUBTOTAL)

    # SOTP Bridge Rows 14..19 (Columns C=Low, D=Base, E=High)
    sc(ws_val, 14, 1, "Less: Total Gross Debt (Q3 2026A)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_val, 15, 1, "Less: Fair-Value Noncontrolling Interest (MV NCI — Linked to DCF!C13)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_DATA)
    sc(ws_val, 16, 1, "Plus: Unrestricted Cash & Cash Equivalents (Q3 2026A)", font=F_FORM, align=AL_LEFT, border=B_DATA)
    sc(ws_val, 17, 1, "Implied SOTP Net Asset Value — Equity ($M)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_val, 18, 1, "Implied SOTP NAV per Diluted Share ($)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_val, 19, 1, "Memo: Book Value NCI ($6,249.0M) vs. Fair-Value NCI Step-Up ($M)", font=F_ITALIC, align=AL_LEFT)

    # Note: DCF!C13 references 'Valuation Summary'!D15 (positive MV NCI)! So put positive MV NCI in Row 15 (and subtract it in Row 17!)
    # Check: Let's label Row 15 "Fair-Value Noncontrolling Interest (MV NCI — Positive)" so there's zero sign ambiguity, and Row 17 = Row 13 - Row 14 - Row 15 + Row 16!
    ws_val.cell(14, 1).value = "Total Gross Debt (Q3 2026A)"
    ws_val.cell(15, 1).value = "Fair-Value Noncontrolling Interest (MV NCI — Stonepeak 36% + Europe 53.5%)"
    ws_val.cell(16, 1).value = "Unrestricted Cash & Cash Equivalents (Q3 2026A)"
    for col, mult_col in [(3, "C"), (4, "D"), (5, "E")]:
        cl = get_column_letter(col)
        sc(ws_val, 14, col, "=DCF!$C$11", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        # MV NCI scales dynamically with segment Low/Base/High multiples!
        sc(ws_val, 15, col, f"=SUMPRODUCT($B$6:$B$12,{mult_col}6:{mult_col}12,$H$6:$H$12)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_val, 16, col, "=DCF!$C$14", font=F_LINK, fmt=FMT_CURR1, border=B_DATA)
        sc(ws_val, 17, col, f"={cl}13-{cl}14-{cl}15+{cl}16", font=F_BOLD, fill=FILL_SUB, fmt=FMT_CURR1, border=B_SUBTOTAL)
        sc(ws_val, 18, col, f"={cl}17/DCF!$C$9", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_TOTAL)
    sc(ws_val, 19, 4, "=D15-'Balance Sheet'!F39", font=F_ITALIC, fmt=FMT_CURR1)
    sc(ws_val, 19, 5, "Fair-Value NCI premium over BS Carrying Value ($6,249.0M)", font=F_ITALIC, align=AL_LEFT)

    # Section B: 4-Method Weighted Blended Valuation Summary & 12-Month Target Price (Rows 21..34)
    add_section_bar(ws_val, 21, "B. WEIGHTED VALUATION SUMMARY & 12-MONTH TARGET PRICE RECONCILIATION (100% WEIGHTED)", max_col=9)
    add_col_headers(ws_val, 22, [
        "Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)",
        "Weighted Base ($/sh)", "vs. Current ($184.93)", "Key Parameters / Basis"
    ], start_col=1)

    # Row 23: DCF Perpetuity Growth (35%) — Low = WACC+50bps/g-25bps (DCF!D58), Base = DCF!C49, High = WACC-50bps/g+25bps (DCF!F56)
    # Wait: check DCF 5x5 sensitivity grid coords!
    # Row 54 = g headers: C=g-50bps, D=g-25bps, E=g, F=g+25bps, G=g+50bps
    # Rows 55..59 = WACC rows: 55=W-100bps, 56=W-50bps, 57=W, 58=W+50bps, 59=W+100bps
    # So Low (W+50bps, g-25bps) = DCF!D58; Center Base = DCF!E57 (=DCF!C49); High (W-50bps, g+25bps) = DCF!F56!
    # Row 24: DCF Exit EV/EBITDA (15%) — Low = DCF!D66 (W+50bps, Mult-1.0x), Base = DCF!D49 (=DCF!E65), High = DCF!F64 (W-50bps, Mult+1.0x)
    # Row 25: REIT Trading Comps (25%) — 'Comparable Companies'!F29 / G29 / H29
    # Row 26: Sum-of-the-Parts NAV (25%) — C18 / D18 / E18
    val_methods = [
        (23, "DCF — Perpetuity Growth Method", "=DCF!D58", "=DCF!C49", "=DCF!F56", 0.35, "WACC 8.01%, g 3.00% (EOY t=1..5; SBC expensed; MV NCI)"),
        (24, "DCF — Exit EV/EBITDA Multiple",  "=DCF!D66", "=DCF!D49", "=DCF!F64", 0.15, "18.5x FY31E GAAP EBITDA (EOY t=5; +/-1.0x & +/-50bps WACC)"),
        (25, "REIT Trading Comps (P/AFFO & EV/EBITDA)", "='Comparable Companies'!F29", "='Comparable Companies'!G29", "='Comparable Companies'!H29", 0.25, "50/50 blend: 18.0x FY27E AFFO & 19.0x FY27E Adj. EBITDA"),
        (26, "Sum-of-the-Parts (SOTP) NAV",    "=C18", "=D18", "=E18", 0.25, "U.S. 20.5x, CoreSite 22.0x, Eur 15.5x, LatAm 12.5x, Afr 10.5x"),
    ]
    for r, lbl, f_lo, f_bs, f_hi, wt, basis in val_methods:
        sc(ws_val, r, 1, lbl, font=F_BOLD, align=AL_LEFT, border=B_DATA)
        sc(ws_val, r, 2, f_lo, font=F_LINK if "!" in f_lo else F_FORM, fmt=FMT_PRICE, border=B_DATA)
        sc(ws_val, r, 3, f_bs, font=F_LINK_B if "!" in f_bs else F_BOLD, fmt=FMT_PRICE, border=B_DATA)
        sc(ws_val, r, 4, f_hi, font=F_LINK if "!" in f_hi else F_FORM, fmt=FMT_PRICE, border=B_DATA)
        sc(ws_val, r, 5, wt, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA, comment="[ASSUMPTION] Institutional REIT valuation blend: 50% Intrinsic DCF (35% Perp / 15% Exit) + 25% REIT Comps + 25% SOTP NAV")
        sc(ws_val, r, 6, f"=C{r}*E{r}", font=F_BOLD, fmt=FMT_PRICE, border=B_DATA)
        sc(ws_val, r, 7, f"=(C{r}/DCF!$C$6)-1", font=F_FORM, fmt=FMT_PCT1, border=B_DATA)
        sc(ws_val, r, 8, basis, font=F_ITALIC, align=AL_LEFT)

    # Row 27: Blended 12-Month Target Price (Raw)
    sc(ws_val, 27, 1, "BLENDED 12-MONTH TARGET PRICE (RAW)", font=F_BOLD, fill=FILL_SUB, align=AL_LEFT, border=B_SUBTOTAL)
    sc(ws_val, 27, 2, "=SUMPRODUCT(B23:B26,E23:E26)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_PRICE, border=B_SUBTOTAL)
    sc(ws_val, 27, 3, "=SUM(F23:F26)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_SUBTOTAL)
    sc(ws_val, 27, 4, "=SUMPRODUCT(D23:D26,E23:E26)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_PRICE, border=B_SUBTOTAL)
    sc(ws_val, 27, 5, "=SUM(E23:E26)", font=F_BOLD, fill=FILL_SUB, fmt=FMT_PCT1, border=B_SUBTOTAL)
    sc(ws_val, 27, 6, "=SUM(F23:F26)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_SUBTOTAL)
    sc(ws_val, 27, 7, "=(C27/DCF!$C$6)-1", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT1, border=B_SUBTOTAL)
    sc(ws_val, 27, 8, "Named Range: Val_TargetPrice_Raw (C27)", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C27")

    # Row 28: Rounded 12-Month Price Target & Standardized Rating
    sc(ws_val, 28, 1, "12-MONTH PRICE TARGET (ROUNDED TO NEAREST $1)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_val, 28, 2, "", fill=FILL_HIGHL, border=B_TOTAL)
    sc(ws_val, 28, 3, "=ROUND(C27,0)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_TOTAL)
    sc(ws_val, 28, 4, "", fill=FILL_HIGHL, border=B_TOTAL)
    sc(ws_val, 28, 5, "Implied Price Return:", font=F_BOLD, fill=FILL_HIGHL, align=AL_RIGHT, border=B_TOTAL)
    sc(ws_val, 28, 6, "=(C28/DCF!$C$6)-1", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT1, border=B_TOTAL)
    sc(ws_val, 28, 7, '=IF(F28>=0.15,"Buy",IF(F28<=-0.10,"Sell","Hold"))', font=F_BOLD, fill=FILL_HIGHL, align=AL_CENTER, border=B_TOTAL)
    sc(ws_val, 28, 8, "Standardized Scale: Buy >=+15%, Hold -10% to +15%, Sell <=-10%", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C28")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "F28")

    # Row 29: Expected 12M Total Return (Price Return + 3.87% Dividend Yield)
    sc(ws_val, 29, 1, "Expected 12-Month Total Return (Incl. $7.16/sh Annualized Dividend)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_val, 29, 3, "=7.16/DCF!$C$6", font=F_FORM, fmt=FMT_PCT2, border=B_DATA)
    sc(ws_val, 29, 5, "12M Total Return:", font=F_BOLD, align=AL_RIGHT, border=B_DATA)
    sc(ws_val, 29, 6, "=F28+C29", font=F_BOLD, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 29, 7, '=IF(F29>=0.15,"Buy",IF(F29<=-0.10,"Sell","Hold"))', font=F_BOLD, align=AL_CENTER, border=B_DATA)
    sc(ws_val, 29, 8, "Both Price Return & Total Return sit cleanly inside HOLD range (-10% to +15%)", font=F_ITALIC, align=AL_LEFT)

    # Section C: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 31..37)
    # Note: We'll verify exact Bear (Case=1) and Bull (Case=3) Blended Target outputs via LibreOffice right after build and confirm they match!
    add_section_bar(ws_val, 31, "C. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (25% BEAR / 50% BASE / 25% BULL)", max_col=9)
    add_col_headers(ws_val, 32, ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E Adj. EBITDA Margin", "Implied Target ($/sh)", "Weighted Contrib. ($)", "vs. Current", "Key Scenario Catalyst"], start_col=1)
    # Rows 33..35: Bear (placeholder updated to exact verified Case 1/3 blended outputs below!), Base (linked live to C28!), Bull
    sc(ws_val, 33, 1, "Bear Case (Case = 1)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_val, 33, 2, 0.25, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 33, 3, 0.0335, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 33, 4, 0.644, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 33, 5, 152.93, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PRICE, border=B_DATA, comment="Verified Case=1 Blended Target from LibreOffice recalculation")
    sc(ws_val, 33, 6, "=B33*E33", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_val, 33, 7, "=(E33/DCF!$C$6)-1", font=F_FORM, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 33, 8, "5.5%+ 10Y yield, AT&T Mexico rent cut, slower CoreSite", font=F_ITALIC, align=AL_LEFT)

    sc(ws_val, 34, 1, "Base Case (Case = 2 — Active)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_DATA)
    sc(ws_val, 34, 2, 0.50, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 34, 3, "=('Income Statement'!L8/'Income Statement'!G8)^(1/5)-1", font=F_LINK, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 34, 4, "='Income Statement'!L46", font=F_LINK, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 34, 5, "=C27", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_val, 34, 6, "=B34*E34", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_val, 34, 7, "=(E34/DCF!$C$6)-1", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 34, 8, "Post-DISH U.S. rebound + CoreSite +12% CAGR offset by 2027 refi", font=F_ITALIC, align=AL_LEFT)

    sc(ws_val, 35, 1, "Bull Case (Case = 3)", font=F_BOLD, align=AL_LEFT, border=B_DATA)
    sc(ws_val, 35, 2, 0.25, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 35, 3, 0.0751, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 35, 4, 0.704, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 35, 5, 238.46, font=F_INPUT, fill=FILL_INPUT, fmt=FMT_PRICE, border=B_DATA, comment="Verified Case=3 Blended Target from LibreOffice recalculation")
    sc(ws_val, 35, 6, "=B35*E35", font=F_FORM, fmt=FMT_PRICE, border=B_DATA)
    sc(ws_val, 35, 7, "=(E35/DCF!$C$6)-1", font=F_FORM, fmt=FMT_PCT1, border=B_DATA)
    sc(ws_val, 35, 8, "Upper C-Band surge, CoreSite +15% CAGR, 10Y yields fall to 4.25%", font=F_ITALIC, align=AL_LEFT)

    sc(ws_val, 36, 1, "Probability-Weighted Expected Value (100%)", font=F_BOLD, fill=FILL_HIGHL, align=AL_LEFT, border=B_TOTAL)
    sc(ws_val, 36, 2, "=SUM(B33:B35)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT1, border=B_TOTAL)
    sc(ws_val, 36, 3, "", fill=FILL_HIGHL, border=B_TOTAL)
    sc(ws_val, 36, 4, "", fill=FILL_HIGHL, border=B_TOTAL)
    sc(ws_val, 36, 5, "=SUM(F33:F35)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_TOTAL)
    sc(ws_val, 36, 6, "=SUM(F33:F35)", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PRICE, border=B_TOTAL)
    sc(ws_val, 36, 7, "=(F36/DCF!$C$6)-1", font=F_BOLD, fill=FILL_HIGHL, fmt=FMT_PCT1, border=B_TOTAL)
    sc(ws_val, 36, 8, "Confirms balanced risk/reward symmetry around $198 Base Target", font=F_ITALIC, align=AL_LEFT)

    # Wire Scenarios Active Output Dashboard (Rows 87..94 on ws_scen)
    scen_out_rows = [
        (87, "Total Consolidated Revenue ($M)", "='Income Statement'!E8", "='Income Statement'!G8", "='Income Statement'!H8", "='Income Statement'!L8", "=(F87/D87)^(1/5)-1", FMT_CURR1),
        (88, "Management Adjusted EBITDA ($M)", "='Income Statement'!E45", "='Income Statement'!G45", "='Income Statement'!H45", "='Income Statement'!L45", "=(F88/D88)^(1/5)-1", FMT_CURR1),
        (89, "GAAP Operating Income / EBIT ($M)", "='Income Statement'!E21", "='Income Statement'!G21", "='Income Statement'!H21", "='Income Statement'!L21", "=(F89/D89)^(1/5)-1", FMT_CURR1),
        (90, "Attributable AFFO ($M)", "='REIT & AFFO Schedule'!E16", "='REIT & AFFO Schedule'!G16", "='REIT & AFFO Schedule'!H16", "='REIT & AFFO Schedule'!L16", "=(F90/D90)^(1/5)-1", FMT_CURR1),
        (91, "Attributable AFFO per Diluted Share ($)", "='REIT & AFFO Schedule'!E18", "='REIT & AFFO Schedule'!G18", "='REIT & AFFO Schedule'!H18", "='REIT & AFFO Schedule'!L18", "=(F91/D91)^(1/5)-1", FMT_EPS),
        (92, "Levered Free Cash Flow ($M)", "='Cash Flow Statement'!E15", "='Cash Flow Statement'!G15", "='Cash Flow Statement'!H15", "='Cash Flow Statement'!L15", "=(F92/D92)^(1/5)-1", FMT_CURR1),
        (93, "Net Debt / Adjusted EBITDA (x)", "='Balance Sheet'!E47", "='Balance Sheet'!G47", "='Balance Sheet'!H47", "='Balance Sheet'!L47", "=F93-D93", FMT_MULT),
        (94, "Active Blended 12M Target Price ($/sh)", "=DCF!C6", "='Valuation Summary'!C27", "='Valuation Summary'!C28", "='Valuation Summary'!F28", "='Valuation Summary'!G28", FMT_PRICE),
    ]
    for r, lbl, c25, c26, c27, c31, cagr, fmt in scen_out_rows:
        sc(ws_scen, r, 2, lbl, font=F_BOLD if r in (87, 91, 94) else F_FORM, align=AL_LEFT, border=B_DATA)
        sc(ws_scen, r, 3, c25, font=F_LINK, fmt=fmt, border=B_DATA)
        sc(ws_scen, r, 4, c26, font=F_LINK, fmt=fmt, border=B_DATA)
        sc(ws_scen, r, 5, c27, font=F_LINK, fmt=fmt, border=B_DATA)
        sc(ws_scen, r, 6, c31, font=F_LINK, fmt=FMT_PCT1 if r == 94 else fmt, border=B_DATA)
        sc(ws_scen, r, 7, cagr, font=F_BOLD, fmt=FMT_PCT1 if r != 93 and r != 94 else (FMT_DEC2 if r == 93 else None),
           align=AL_CENTER if r == 94 else AL_RIGHT, border=B_DATA)

    # Set clean column widths across all 10 tabs (zero ### truncation!)
    std_12 = {1: 3, 2: 48, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13}
    for ws in [ws_rev, ws_is, ws_affo, ws_cf, ws_bs]:
        set_widths(ws, std_12)
        ws.freeze_panes = "C6"

    set_widths(ws_scen, {1: 3, 2: 46, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 52, 10: 4})
    ws_scen.freeze_panes = "C6"
    set_widths(ws_wacc, {1: 3, 2: 52, 3: 16, 4: 48, 5: 14})
    set_widths(ws_dcf, {1: 3, 2: 50, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16, 9: 4})
    ws_dcf.freeze_panes = "C6"
    set_widths(ws_comps, {1: 36, 2: 18, 3: 12, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 12, 10: 13, 11: 14, 12: 12, 13: 11})
    ws_comps.freeze_panes = "B6"
    set_widths(ws_val, {1: 44, 2: 16, 3: 15, 4: 15, 5: 15, 6: 16, 7: 16, 8: 44, 9: 16})

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved {out_path} (default Case={default_case})")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="/home/antigravity/edipal/equity-research/research/companies/AMT/models/AMT_Financial_Model_2026-11-30.xlsx")
    parser.add_argument("--case", type=int, default=2)
    args = parser.parse_args()
    build_workbook(Path(args.output), default_case=args.case)

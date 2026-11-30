#!/usr/bin/env python3
"""
Netflix, Inc. (NASDAQ: NFLX) — Integrated 9-Tab Institutional Financial & Valuation Model
As of November 28, 2026 (DRAFT — FOR INTERNAL ANALYST REVIEW ONLY)

Generates: research/companies/NFLX/models/NFLX_Financial_Model_2026-11-28.xlsx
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

All share counts, EPS, and prices are 100% split-adjusted for Netflix's 10-for-1 forward stock split
effective November 17, 2025. Content Amortization vs. Cash Additions to Content Assets are explicitly
reconciled in both GAAP CFO and DCF Unlevered Free Cash Flow (UFCF).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/NFLX/models/NFLX_Financial_Model_2026-11-28.xlsx")

# Institutional Style Palette (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_REG = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_OUTPUT = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_ZEBRA = PatternFill("solid", fgColor="F9FAFC")

THIN_GREY = Side(style="thin", color="BFBFBF")
THIN_BLACK = Side(style="thin", color="000000")
DOUBLE_BLACK = Side(style="double", color="000000")

BDR_THIN = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
BDR_HDR = Border(top=THIN_BLACK, bottom=THIN_BLACK, left=THIN_GREY, right=THIN_GREY)
BDR_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BDR_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.0;($#,##0.0);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_NUM_DEC = "#,##0.0;(#,##0.0);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"


def set_comment(cell, text):
    cell.comment = Comment(text, "Equity Research Harness")


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = F_TITLE
    c2.font = F_SUBTITLE
    c1.alignment = AL_LEFT
    c2.alignment = AL_LEFT
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def style_sec_hdr(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.alignment = AL_LEFT
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = F_HDR
        c.fill = FILL_SUBHDR
        c.border = BDR_HDR
        c.alignment = AL_LEFT if i == 0 else AL_CENTER
    ws.row_dimensions[row].height = 20


def write_row(ws, row, label, vals, fmt=FMT_NUM, font=F_REG, fill=None, border=None,
              comments=None, start_col=3, indent=0):
    lbl = ws.cell(row, 1, ("  " * indent) + label)
    lbl.font = F_BOLD if font in (F_BOLD, F_LINK_B, F_INPUT_B) else (F_ITALIC if font == F_ITALIC else F_REG)
    lbl.alignment = AL_LEFT
    if fill:
        lbl.fill = fill
        ws.cell(row, 2).fill = fill
    if border:
        lbl.border = border
        ws.cell(row, 2).border = border

    for idx, v in enumerate(vals):
        col = start_col + idx
        c = ws.cell(row, col, v)
        if isinstance(v, str) and v.startswith("="):
            is_link = "!" in v
            if font in (F_BOLD, F_LINK_B, F_INPUT_B):
                c.font = F_LINK_B if is_link else F_BOLD
            else:
                c.font = F_LINK if is_link else F_REG
        elif isinstance(v, (int, float)):
            c.font = F_INPUT_B if font in (F_BOLD, F_INPUT_B) else F_INPUT
            if fill is None:
                c.fill = FILL_INPUT
        else:
            c.font = font
        if fill is not None:
            c.fill = fill
        if border is not None:
            c.border = border
        if fmt:
            c.number_format = fmt
        c.alignment = AL_RIGHT
        if comments and idx in comments:
            set_comment(c, comments[idx])
    ws.row_dimensions[row].height = 18


def add_defined_name(wb, name, attr_text):
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names[name] = dn


def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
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

    # Shared period layout for Tabs 1-4 (Cols C through M = 11 periods):
    # C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=LTM Q3'26A,
    # H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E, M=FY2031E
    PERIODS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
               "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    F_COLS = ["H", "I", "J", "K", "L", "M"]  # FY2026E..FY2031E (6 cols)
    DCF_COLS = ["I", "J", "K", "L", "M"]     # FY2027E..FY2031E (5 forward DCF years)

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver definitions first so row coords are locked)
    # =========================================================================
    style_banner(ws_sc, 9,
                 "NETFLIX, INC. (NASDAQ: NFLX) — SCENARIO MANAGER & OPERATING ASSUMPTIONS",
                 "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | USD Millions")

    # Row 4: Single Case Selector
    ws_sc["A4"] = "Active Scenario Case Selector (1=Bear, 2=Base, 3=Bull)"
    ws_sc["A4"].font = F_BOLD
    ws_sc["C4"] = 2  # Default Base Case
    ws_sc["C4"].font = F_INPUT_B
    ws_sc["C4"].fill = FILL_OUTPUT
    ws_sc["C4"].alignment = AL_CENTER
    ws_sc["C4"].border = BDR_HDR
    set_comment(ws_sc["C4"], "Single workbook-wide scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    ws_sc["D4"] = '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")'
    ws_sc["D4"].font = F_BOLD
    ws_sc["D4"].fill = FILL_OUTPUT
    ws_sc["D4"].alignment = AL_CENTER
    ws_sc["D4"].border = BDR_HDR

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario Case"
    ws_sc.add_data_validation(dv_case)
    dv_case.add("C4")
    add_defined_name(wb, "Case", "Scenarios!$C$4")

    # Stacked Scenario Blocks (Uniform 15-row stride: Bear rows 7-20, Base rows 22-35, Bull rows 37-50; Active rows 53-66)
    # Columns on Scenarios: C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E, H=FY2031E
    SC_HDRS = ["Driver / Assumption [ASSUMPTION]", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Notes / Rationale"]

    # Scenario driver definitions
    # Note: FY2026E is anchored tightly to 9M'26 actuals + Q4'26 guidance ($51,126M rev, 31.5% EBIT margin)
    # Base FY2026E regional growth from FY2025A:
    # UCAN: 19,957.2 -> 22,193 (+11.2%), EMEA: 14,514.6 -> 16,547 (+14.0%), LATAM: 5,357.5 -> 6,295 (+17.5%), APAC: 5,353.7 -> 6,130 (+14.5%) => Total = $51,165M (~$51.1B guidance!)
    SCENARIO_DATA = {
        "Bear": {
            "start_row": 7,
            "ucan_g":  [0.105, 0.055, 0.045, 0.040, 0.035, 0.030],
            "emea_g":  [0.132, 0.075, 0.065, 0.060, 0.055, 0.050],
            "latam_g": [0.165, 0.095, 0.085, 0.080, 0.070, 0.065],
            "apac_g":  [0.135, 0.115, 0.105, 0.095, 0.085, 0.080],
            "ca_pct":  [0.354, 0.355, 0.352, 0.350, 0.348, 0.345],
            "ocor_pct":[0.141, 0.142, 0.142, 0.142, 0.142, 0.142],
            "sm_pct":  [0.067, 0.068, 0.068, 0.068, 0.068, 0.068],
            "td_pct":  [0.081, 0.081, 0.081, 0.080, 0.080, 0.080],
            "ga_pct":  [0.043, 0.039, 0.039, 0.038, 0.038, 0.038],
            "c_ratio": [1.110, 1.100, 1.090, 1.080, 1.070, 1.060],
            "capex_p": [0.021, 0.015, 0.015, 0.015, 0.015, 0.015],
            "tax_r":   [0.172, 0.170, 0.170, 0.170, 0.170, 0.170],
            "tg":      0.0225,
            "exit_m":  13.0,
        },
        "Base": {
            "start_row": 23,
            "ucan_g":  [0.111, 0.090, 0.080, 0.072, 0.065, 0.060],
            "emea_g":  [0.139, 0.110, 0.100, 0.092, 0.085, 0.078],
            "latam_g": [0.174, 0.125, 0.115, 0.105, 0.095, 0.088],
            "apac_g":  [0.144, 0.155, 0.142, 0.130, 0.120, 0.110],
            "ca_pct":  [0.351, 0.343, 0.336, 0.330, 0.324, 0.320],
            "ocor_pct":[0.140, 0.138, 0.136, 0.134, 0.133, 0.132],
            "sm_pct":  [0.066, 0.064, 0.062, 0.061, 0.060, 0.059],
            "td_pct":  [0.080, 0.079, 0.077, 0.076, 0.075, 0.074],
            "ga_pct":  [0.048, 0.044, 0.042, 0.041, 0.040, 0.039],
            "c_ratio": [1.100, 1.080, 1.070, 1.060, 1.050, 1.040],
            "capex_p": [0.021, 0.015, 0.0145, 0.0145, 0.014, 0.014],
            "tax_r":   [0.172, 0.165, 0.165, 0.165, 0.165, 0.165],
            "tg":      0.0300,
            "exit_m":  16.0,
        },
        "Bull": {
            "start_row": 39,
            "ucan_g":  [0.116, 0.115, 0.105, 0.095, 0.085, 0.078],
            "emea_g":  [0.145, 0.135, 0.125, 0.115, 0.105, 0.095],
            "latam_g": [0.180, 0.150, 0.138, 0.125, 0.115, 0.105],
            "apac_g":  [0.152, 0.185, 0.170, 0.155, 0.140, 0.130],
            "ca_pct":  [0.349, 0.335, 0.325, 0.316, 0.308, 0.302],
            "ocor_pct":[0.139, 0.135, 0.132, 0.129, 0.127, 0.125],
            "sm_pct":  [0.065, 0.062, 0.060, 0.058, 0.057, 0.056],
            "td_pct":  [0.079, 0.077, 0.074, 0.072, 0.070, 0.069],
            "ga_pct":  [0.047, 0.042, 0.040, 0.038, 0.037, 0.036],
            "c_ratio": [1.090, 1.070, 1.060, 1.050, 1.040, 1.030],
            "capex_p": [0.021, 0.0145, 0.014, 0.014, 0.0135, 0.0135],
            "tax_r":   [0.172, 0.160, 0.160, 0.160, 0.160, 0.160],
            "tg":      0.0325,
            "exit_m":  19.0,
        },
    }

    DRIVER_ROWS = [
        ("UCAN Revenue Growth %", "ucan_g", "%", FMT_PCT, "Maturity pricing + ad-tier ARM lift [ASSUMPTION]"),
        ("EMEA Revenue Growth %", "emea_g", "%", FMT_PCT, "Broadband penetration + 9 new ad countries in Mar 2027 [ASSUMPTION]"),
        ("LATAM Revenue Growth %", "latam_g", "%", FMT_PCT, "Local pricing + Colombia/Peru ad launches [ASSUMPTION]"),
        ("APAC Revenue Growth %", "apac_g", "%", FMT_PCT, "India/Japan/SEA volume & Flipkart/telco bundles [ASSUMPTION]"),
        ("Content Amortization (% of Revenue)", "ca_pct", "%", FMT_PCT, "Global scale amortization leverage; FY25A=36.3% [ASSUMPTION]"),
        ("Other Cost of Revenues (% of Revenue)", "ocor_pct", "%", FMT_PCT, "Delivery, payment, production overhead; FY25A=15.2% [ASSUMPTION]"),
        ("Sales & Marketing (% of Revenue)", "sm_pct", "%", FMT_PCT, "Earned-media & ad-sales leverage; FY25A=7.3% [ASSUMPTION]"),
        ("Technology & Development (% of Revenue)", "td_pct", "%", FMT_PCT, "Ad-tech (Ads Suite) & AI/InterPositive investment; FY25A=7.5% [ASSUMPTION]"),
        ("General & Administrative (% of Revenue)", "ga_pct", "%", FMT_PCT, "FY26E incl. ~30bps Q4 severance; post-FY26 efficiency [ASSUMPTION]"),
        ("Cash Content Spend / Content Amortization", "c_ratio", "x", FMT_MULT, "Q3'26 letter guides ~1.1x FY26E; matures toward ~1.04x [ASSUMPTION]"),
        ("CapEx — PP&E (% of Revenue)", "capex_p", "%", FMT_PCT, "FY26E incl. ~$380M Radford Studio purchase; normalizes ~1.45% [ASSUMPTION]"),
        ("Effective Income Tax Rate", "tax_r", "%", FMT_PCT, "FY26E elevated by WBD fee; normalizes ~16.5% [ASSUMPTION]"),
    ]
    # Stride = 16 rows per scenario block (1 header + 1 col hdr + 12 drivers + 2 terminal params)
    for sc_idx, (sc_name, sc_dict) in enumerate(SCENARIO_DATA.items()):
        sr = sc_dict["start_row"]
        style_sec_hdr(ws_sc, sr, 9, f"{sc_name.upper()} CASE ASSUMPTIONS (Case = {sc_idx + 1})")
        style_col_hdrs(ws_sc, sr + 1, SC_HDRS)
        for d_i, (lbl, key, unit, fmt, note) in enumerate(DRIVER_ROWS):
            r = sr + 2 + d_i
            ws_sc.cell(r, 2, unit).alignment = AL_CENTER
            ws_sc.cell(r, 2).font = F_ITALIC
            write_row(ws_sc, r, lbl, sc_dict[key], fmt=fmt, font=F_INPUT, start_col=3)
            for c_i in range(6):
                set_comment(ws_sc.cell(r, 3 + c_i), f"{sc_name} Case [ASSUMPTION]: {note}")
            ws_sc.cell(r, 9, note).font = F_ITALIC
            ws_sc.cell(r, 9).alignment = AL_LEFT
        # Row sr+14: Terminal Growth Rate, Row sr+15: Exit EV/EBITDA Multiple
        r_tg = sr + 14
        r_em = sr + 15
        ws_sc.cell(r_tg, 2, "%").alignment = AL_CENTER
        ws_sc.cell(r_tg, 2).font = F_ITALIC
        write_row(ws_sc, r_tg, f"Terminal Growth Rate - {sc_name}", [sc_dict["tg"]], fmt=FMT_PCT2, font=F_INPUT_B, start_col=3)
        set_comment(ws_sc.cell(r_tg, 3), f"{sc_name} Case perpetuity terminal growth rate (<= 3.5%, < WACC) [ASSUMPTION]")
        ws_sc.cell(r_tg, 9, "Long-term nominal GDP-anchored perpetuity growth rate [ASSUMPTION]").font = F_ITALIC

        ws_sc.cell(r_em, 2, "x").alignment = AL_CENTER
        ws_sc.cell(r_em, 2).font = F_ITALIC
        write_row(ws_sc, r_em, f"Exit EV/EBITDA Multiple - {sc_name}", [sc_dict["exit_m"]], fmt=FMT_MULT, font=F_INPUT_B, start_col=3)
        set_comment(ws_sc.cell(r_em, 3), f"{sc_name} Case FY2031E Exit EV/EBITDA multiple [ASSUMPTION]")
        ws_sc.cell(r_em, 9, "Cross-checked vs. streaming & digital platform trading peers [ASSUMPTION]").font = F_ITALIC

        # Define named ranges for scenario terminal growth rates for validate_dcf.py
        add_defined_name(wb, f"TerminalGrowth_{sc_name}", f"Scenarios!$C${r_tg}")

    # Active Case Consolidation Block (Rows 56 to 71)
    ACT_START = 56
    style_sec_hdr(ws_sc, ACT_START, 9, "ACTIVE CASE DRIVERS (DYNAMICALLY LINKED VIA CASE SELECTOR)")
    style_col_hdrs(ws_sc, ACT_START + 1, SC_HDRS)
    ACT_ROW_MAP = {}
    for d_i, (lbl, key, unit, fmt, note) in enumerate(DRIVER_ROWS):
        r = ACT_START + 2 + d_i
        ACT_ROW_MAP[key] = r
        ws_sc.cell(r, 2, unit).alignment = AL_CENTER
        ws_sc.cell(r, 2).font = F_ITALIC
        formulas = []
        for c_i in range(6):
            col_l = get_column_letter(3 + c_i)
            r_bear = 7 + 2 + d_i
            r_base = 23 + 2 + d_i
            r_bull = 39 + 2 + d_i
            formulas.append(f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})")
        write_row(ws_sc, r, lbl, formulas, fmt=fmt, font=F_REG, fill=FILL_ZEBRA, start_col=3)
        ws_sc.cell(r, 9, note).font = F_ITALIC

    # Active Terminal Growth & Exit Multiple
    R_ACT_TG = ACT_START + 14  # Row 70
    R_ACT_EM = ACT_START + 15  # Row 71
    ws_sc.cell(R_ACT_TG, 2, "%").alignment = AL_CENTER
    write_row(ws_sc, R_ACT_TG, "Active Terminal Growth Rate (g)", ["=CHOOSE(INT(Case),C21,C37,C53)"],
              fmt=FMT_PCT2, font=F_BOLD, fill=FILL_OUTPUT, start_col=3)
    ws_sc.cell(R_ACT_EM, 2, "x").alignment = AL_CENTER
    write_row(ws_sc, R_ACT_EM, "Active Exit EV/EBITDA Multiple", ["=CHOOSE(INT(Case),C22,C38,C54)"],
              fmt=FMT_MULT, font=F_BOLD, fill=FILL_OUTPUT, start_col=3)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 13,
                 "NETFLIX, INC. (NASDAQ: NFLX) — REGIONAL & MONETIZATION REVENUE MODEL",
                 "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022–FY2025 10-K & Q3 2026 10-Q | USD Millions")
    style_sec_hdr(ws_rev, 4, 13, "1. STREAMING REVENUE BY GEOGRAPHIC REGION (ASC 280 DISAGGREGATION)")
    style_col_hdrs(ws_rev, 5, ["Revenue Line Item ($M)", "Units"] + PERIODS)

    # Historical regional revenues ($M, exact SEC 10-K/10-Q to 1 decimal)
    # FY22, FY23, FY24, FY25, LTM Q3'26
    hist_ucan  = [14084.643, 14873.783, 17359.369, 19957.152, 21644.450]
    hist_emea  = [9745.015,  10556.487, 12387.035, 14514.646, 16011.249]
    hist_latam = [4069.973,  4446.461,  4839.816,  5357.521,  6101.890]
    hist_apac  = [3570.221,  3763.727,  4414.746,  5353.717,  5977.044]
    hist_dvd   = [145.698,   82.839,    0.0,       0.0,       0.0]

    # Row assignments on Revenue Model:
    # 6: UCAN, 7: YoY Growth, 8: % of Total
    # 9: EMEA, 10: YoY Growth, 11: % of Total
    # 12: LATAM, 13: YoY Growth, 14: % of Total
    # 15: APAC, 16: YoY Growth, 17: % of Total
    # 18: Legacy DVD (Discontinued Sept 2023)
    # 19: Total Consolidated Revenue
    # 20: Total YoY Revenue Growth %
    # 21: Reconciliation Check (Sum of Regions - Total = 0)
    REGIONS = [
        ("United States & Canada (UCAN)", hist_ucan, "ucan_g", 6),
        ("Europe, Middle East & Africa (EMEA)", hist_emea, "emea_g", 9),
        ("Latin America (LATAM)", hist_latam, "latam_g", 12),
        ("Asia-Pacific (APAC)", hist_apac, "apac_g", 15),
    ]

    for name, h_vals, sc_key, r_val in REGIONS:
        vals = list(h_vals)
        # Forecast FY26E grows off FY25A (col F), FY27E off FY26E (col H), etc.
        for f_i, f_col in enumerate(F_COLS):
            prev_col = "F" if f_i == 0 else F_COLS[f_i - 1]
            sc_col = get_column_letter(3 + f_i)
            vals.append(f"={prev_col}{r_val}*(1+Scenarios!{sc_col}{ACT_ROW_MAP[sc_key]})")
        ws_rev.cell(r_val, 2, "$M").alignment = AL_CENTER
        write_row(ws_rev, r_val, name, vals, fmt=FMT_CURR, font=F_BOLD,
                  comments={0: "Source: FY2024 10-K Note 2 (filed 2025-01-27)",
                            3: "Source: FY2025 10-K Note 2 (filed 2026-01-23)",
                            4: "Source: LTM Q3'26 = FY25A + 9M'26A - 9M'25A (Q3'26 10-Q filed 2026-10-21)"})

        # YoY Growth row (Note: LTM Q3'26 vs FY25A shown as N/A or vs FY25A, FY26E vs FY25A!)
        g_vals = [None]
        for idx in range(1, 11):
            col_l = get_column_letter(3 + idx)
            if idx == 4:  # LTM vs FY25A
                g_vals.append(f"=IFERROR({col_l}{r_val}/F{r_val}-1,0)")
            elif idx == 5:  # FY26E vs FY25A
                g_vals.append(f"=IFERROR({col_l}{r_val}/F{r_val}-1,0)")
            else:
                prev_l = get_column_letter(3 + idx - 1)
                g_vals.append(f"=IFERROR({col_l}{r_val}/{prev_l}{r_val}-1,0)")
        ws_rev.cell(r_val + 1, 2, "%").alignment = AL_CENTER
        write_row(ws_rev, r_val + 1, "YoY Growth %", g_vals, fmt=FMT_PCT, font=F_ITALIC, indent=1)

        # % of Total row
        s_vals = [f"=IFERROR({get_column_letter(3+i)}{r_val}/{get_column_letter(3+i)}$19,0)" for i in range(11)]
        ws_rev.cell(r_val + 2, 2, "%").alignment = AL_CENTER
        write_row(ws_rev, r_val + 2, "% of Total Revenue", s_vals, fmt=FMT_PCT, font=F_ITALIC, indent=1)

    # Row 18: Legacy DVD
    dvd_vals = list(hist_dvd) + [0.0] * 6
    ws_rev.cell(18, 2, "$M").alignment = AL_CENTER
    write_row(ws_rev, 18, "Legacy DVD Revenue (Discontinued Sept 2023)", dvd_vals, fmt=FMT_CURR, font=F_REG,
              comments={0: "Source: FY2024 10-K; DVD-by-mail ceased operations Sept 29, 2023"})

    # Row 19: Total Consolidated Revenue
    tot_rev_formulas = [f"={get_column_letter(3+i)}6+{get_column_letter(3+i)}9+{get_column_letter(3+i)}12+{get_column_letter(3+i)}15+{get_column_letter(3+i)}18" for i in range(11)]
    ws_rev.cell(19, 2, "$M").alignment = AL_CENTER
    write_row(ws_rev, 19, "Total Consolidated Revenue", tot_rev_formulas, fmt=FMT_CURR, font=F_BOLD,
              fill=FILL_OUTPUT, border=BDR_TOTAL)

    # Row 20: Total YoY Growth %
    tot_g = [None]
    for idx in range(1, 11):
        col_l = get_column_letter(3 + idx)
        prev_l = "F" if idx in (4, 5) else get_column_letter(3 + idx - 1)
        tot_g.append(f"=IFERROR({col_l}19/{prev_l}19-1,0)")
    ws_rev.cell(20, 2, "%").alignment = AL_CENTER
    write_row(ws_rev, 20, "Consolidated YoY Revenue Growth %", tot_g, fmt=FMT_PCT, font=F_BOLD, fill=FILL_ZEBRA)

    # Row 21: Reconciliation Check
    chk_rev = [f"=ROUND({get_column_letter(3+i)}19-({get_column_letter(3+i)}6+{get_column_letter(3+i)}9+{get_column_letter(3+i)}12+{get_column_letter(3+i)}15+{get_column_letter(3+i)}18),2)" for i in range(11)]
    ws_rev.cell(21, 2, "Check").alignment = AL_CENTER
    write_row(ws_rev, 21, "Regional Reconciliation Check (Must = 0)", chk_rev, fmt=FMT_NUM_DEC, font=F_ITALIC)

    # Section 2: Monetization Memo (Subscription vs Advertising Revenue Split — Base/Active Estimate)
    style_sec_hdr(ws_rev, 23, 13, "2. REVENUE MONETIZATION MEMO — SUBSCRIPTION VS. ADVERTISING [DISCLOSED / ASSUMPTION]")
    style_col_hdrs(ws_rev, 24, ["Monetization Stream ($M)", "Units"] + PERIODS)
    # Ad rev: FY22 ~$50M, FY23 ~$250M, FY24 ~$600M, FY25 $1,500M (disclosed >$1.5B), LTM Q3'26 ~$2,350M, FY26E $2,700M (Q3'26 letter guidance)
    # Forecast FY27E-FY31E Ad Rev scales dynamically with Case: Bear +22%/+18%/+15%/+12%/+10%, Base +35%/+28%/+22%/+18%/+14%, Bull +45%/+35%/+28%/+22%/+18%
    ad_hist = [50.0, 250.0, 600.0, 1500.0, 2350.0, 2700.0]
    ad_g_bear = [0.22, 0.18, 0.15, 0.12, 0.10]
    ad_g_base = [0.35, 0.28, 0.22, 0.18, 0.14]
    ad_g_bull = [0.45, 0.35, 0.28, 0.22, 0.18]
    ad_vals = list(ad_hist)
    for i in range(5):
        prev_col = get_column_letter(8 + i)
        ad_vals.append(f"={prev_col}26*(1+CHOOSE(INT(Case),{ad_g_bear[i]},{ad_g_base[i]},{ad_g_bull[i]}))")
    sub_vals = [f"={get_column_letter(3+i)}19-{get_column_letter(3+i)}26" for i in range(11)]
    ad_pct = [f"=IFERROR({get_column_letter(3+i)}26/{get_column_letter(3+i)}19,0)" for i in range(11)]

    ws_rev.cell(25, 2, "$M").alignment = AL_CENTER
    write_row(ws_rev, 25, "Subscription & Other Revenue (Core SVOD + Extra Member)", sub_vals, fmt=FMT_CURR, font=F_REG)
    ws_rev.cell(26, 2, "$M").alignment = AL_CENTER
    write_row(ws_rev, 26, "Advertising Revenue (Est. / Guided)", ad_vals, fmt=FMT_CURR, font=F_INPUT,
              comments={3: "Source: Q4 2025 / Q2 2026 filings — FY2025 ad revenue exceeded $1.5B (>2.5x FY2024)",
                        5: "Source: Q3 2026 Shareholder Letter (2026-10-20) — FY2026E ad revenue guidance ~$2.7B (trimmed from ~$3.0B)"})
    ws_rev.cell(27, 2, "%").alignment = AL_CENTER
    write_row(ws_rev, 27, "Advertising % of Total Revenue", ad_pct, fmt=FMT_PCT, font=F_ITALIC, indent=1)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP, SBC Retained in OpEx, 100% Split-Adjusted)
    # =========================================================================
    style_banner(ws_is, 13,
                 "NETFLIX, INC. (NASDAQ: NFLX) — CONSOLIDATED STATEMENTS OF OPERATIONS (US GAAP)",
                 "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share Data (10-for-1 Split-Adjusted Nov 17, 2025)")
    style_sec_hdr(ws_is, 4, 13, "CONSOLIDATED INCOME STATEMENT (GAAP BASIS — SBC RETAINED AS REAL EXPENSE)")
    style_col_hdrs(ws_is, 5, ["Income Statement Line Item", "Units"] + PERIODS)

    # Historical IS arrays (FY22A, FY23A, FY24A, FY25A, LTM Q3'26A) in $M
    # LTM Q3'26 = FY25A + 9M'26A - 9M'25A
    h_ca   = [14026.132, 14197.437, 15301.517, 16422.166, 17528.899]
    h_ocor = [5142.153,  5517.931,  5736.947,  6853.163,  6997.941]
    h_sm   = [2530.502,  2657.883,  2917.554,  3301.306,  3616.482]
    h_td   = [2711.041,  2675.758,  2925.295,  3391.390,  3890.813]
    h_ga   = [1572.891,  1720.285,  1702.039,  1888.408,  2135.628]
    h_intx = [-706.212,  -699.826,  -718.733,  -776.510,  -856.858]
    h_othi = [337.310,   -48.772,   266.776,   172.459,   2992.306]  # LTM incl. $2,800M WBD breakup fee!
    h_tax  = [-772.005,  -797.415,  -1254.026, -1741.351, -2933.665]
    # Split-adjusted 10-for-1 shares (M): FY22 multiplied x10 from 444.70 / 451.29
    h_sh_b = [4446.980,  4415.712,  4295.191,  4249.512,  4193.645]
    h_sh_d = [4512.900,  4494.966,  4392.608,  4343.863,  4267.703]
    # Memo items: PP&E & Intangibles D&A, Stock-Based Compensation
    h_da   = [336.682,   356.947,   328.914,   333.389,   392.188]
    h_sbc  = [575.452,   339.368,   272.588,   368.449,   540.064]

    # Row map on Income Statement:
    # 6: Total Revenues (link from Revenue Model!19)
    # 7: YoY Revenue Growth %
    # 8: Content Amortization
    # 9: Other Cost of Revenues
    # 10: Total Cost of Revenues
    # 11: Gross Profit
    # 12: Gross Margin %
    # 13: Sales and Marketing
    # 14: Technology and Development
    # 15: General and Administrative
    # 16: Total Operating Expenses
    # 17: Operating Income (GAAP EBIT)
    # 18: Operating Margin (EBIT %)
    # 19: Interest Expense
    # 20: Interest and Other Income / (Expense)  [Note: FY26E includes $2,800M WBD termination fee]
    # 21: Income Before Income Taxes (EBT)
    # 22: Provision for Income Taxes
    # 23: Effective Tax Rate %
    # 24: GAAP Net Income
    # 25: Net Margin %
    # 26: Weighted-Average Basic Shares (M, Split-Adjusted)
    # 27: Weighted-Average Diluted Shares (M, Split-Adjusted)
    # 28: GAAP Basic EPS ($)
    # 29: GAAP Diluted EPS ($)
    # 31: MEMO — Operating EBITDA & Non-GAAP / Core Reconciliations
    # 32: PP&E & Intangibles D&A (Excl. Content Amortization)
    # 33: Stock-Based Compensation Expense (Included in GAAP OpEx above)
    # 34: Operating EBITDA (GAAP EBIT + PP&E/Intangibles D&A)
    # 35: Operating EBITDA Margin %
    # 36: Non-Recurring WBD Termination Fee (Pre-Tax, Q1'26)
    # 37: Core / Normalized Net Income (Excl. WBD Fee After-Tax)
    # 38: Core / Normalized Diluted EPS ($/sh)

    ws_is.cell(6, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 6, "Total Revenues", [f"='Revenue Model'!{get_column_letter(3+i)}19" for i in range(11)],
              fmt=FMT_CURR, font=F_LINK_B, fill=FILL_ZEBRA)

    is_rev_g = [None] + [f"=IFERROR({get_column_letter(3+i)}6/{'F' if i in (4,5) else get_column_letter(2+i)}6-1,0)" for i in range(1, 11)]
    ws_is.cell(7, 2, "%").alignment = AL_CENTER
    write_row(ws_is, 7, "YoY Revenue Growth %", is_rev_g, fmt=FMT_PCT, font=F_ITALIC, indent=1)

    def build_cost_row(row, label, h_arr, sc_key, comment_str):
        vals = list(h_arr) + [f"={F_COLS[i]}6*Scenarios!{get_column_letter(3+i)}{ACT_ROW_MAP[sc_key]}" for i in range(6)]
        ws_is.cell(row, 2, "$M").alignment = AL_CENTER
        write_row(ws_is, row, label, vals, fmt=FMT_CURR, font=F_REG,
                  comments={3: f"Source: FY2025 10-K Note 13 ({comment_str})",
                            4: "Source: LTM Q3'26 = FY25A + 9M'26A - 9M'25A (Q3'26 10-Q)"})

    build_cost_row(8,  "Amortization of Content Assets", h_ca, "ca_pct", "Content amortization")
    build_cost_row(9,  "Other Cost of Revenues", h_ocor, "ocor_pct", "Other cost of revenues")
    ws_is.cell(10, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 10, "Total Cost of Revenues", [f"={get_column_letter(3+i)}8+{get_column_letter(3+i)}9" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, border=BDR_SUBTOTAL)

    ws_is.cell(11, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 11, "Gross Profit", [f"={get_column_letter(3+i)}6-{get_column_letter(3+i)}10" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_ZEBRA)
    ws_is.cell(12, 2, "%").alignment = AL_CENTER
    write_row(ws_is, 12, "Gross Margin %", [f"=IFERROR({get_column_letter(3+i)}11/{get_column_letter(3+i)}6,0)" for i in range(11)],
              fmt=FMT_PCT, font=F_ITALIC, indent=1)

    build_cost_row(13, "Sales and Marketing", h_sm, "sm_pct", "Sales and marketing")
    build_cost_row(14, "Technology and Development", h_td, "td_pct", "Technology and development")
    build_cost_row(15, "General and Administrative", h_ga, "ga_pct", "General and administrative")
    ws_is.cell(16, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 16, "Total Operating Expenses", [f"=SUM({get_column_letter(3+i)}13:{get_column_letter(3+i)}15)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, border=BDR_SUBTOTAL)

    ws_is.cell(17, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 17, "Operating Income (GAAP EBIT)", [f"={get_column_letter(3+i)}11-{get_column_letter(3+i)}16" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_OUTPUT, border=BDR_SUBTOTAL)
    ws_is.cell(18, 2, "%").alignment = AL_CENTER
    write_row(ws_is, 18, "Operating Margin (EBIT %)", [f"=IFERROR({get_column_letter(3+i)}17/{get_column_letter(3+i)}6,0)" for i in range(11)],
              fmt=FMT_PCT, font=F_BOLD, indent=1)

    # Row 19: Interest Expense (linked to beginning-of-period total financial debt * 4.85% blended coupon to avoid circularity)
    # Note: FY26E uses FY25A ending debt (BS!F23 + BS!F26) * 5.20% (~$752M, plus Q1'26 WBD bridge commitment fees -> actual 9M'26 was -$622.5M, so FY26E ~-$807M!)
    int_vals = list(h_intx) + [
        -807.0,  # FY26E = 9M'26A (-$622.5M incl. WBD bridge fees) + Q4'26E (-$184.5M)
        "=-('Balance Sheet'!H23+'Balance Sheet'!H26)*0.0490",
        "=-('Balance Sheet'!I23+'Balance Sheet'!I26)*0.0495",
        "=-('Balance Sheet'!J23+'Balance Sheet'!J26)*0.0500",
        "=-('Balance Sheet'!K23+'Balance Sheet'!K26)*0.0505",
        "=-('Balance Sheet'!L23+'Balance Sheet'!L26)*0.0510",
    ]
    ws_is.cell(19, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 19, "Interest Expense", int_vals, fmt=FMT_CURR, font=F_REG,
              comments={5: "FY26E = 9M'26A -$622.5M (incl. WBD bridge commitment fees) + Q4'26E est. -$184.5M [ASSUMPTION]"})

    # Row 20: Interest & Other Income / (Expense)
    # FY26E = 9M'26A ($2,946.8M incl. $2,800M WBD breakup fee) + Q4'26E interest income (~$53.2M) = $3,000.0M
    # FY27E-FY31E = Beginning Cash * 3.8% interest yield (no non-recurring items)
    othi_vals = list(h_othi) + [
        3000.0,
        "='Balance Sheet'!H6*0.038",
        "='Balance Sheet'!I6*0.038",
        "='Balance Sheet'!J6*0.038",
        "='Balance Sheet'!K6*0.038",
        "='Balance Sheet'!L6*0.038",
    ]
    ws_is.cell(20, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 20, "Interest and Other Income / (Expense)", othi_vals, fmt=FMT_CURR, font=F_REG,
              comments={4: "LTM Q3'26 includes $2,800M WBD termination fee received Feb 27, 2026 (Form 8-K)",
                        5: "FY26E includes $2,800M WBD breakup fee + ~$200M net interest/other income"})

    ws_is.cell(21, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 21, "Income Before Income Taxes (EBT)", [f"={get_column_letter(3+i)}17+{get_column_letter(3+i)}19+{get_column_letter(3+i)}20" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, border=BDR_SUBTOTAL)

    tax_vals = list(h_tax) + [f"=-MAX(0,{F_COLS[i]}21*Scenarios!{get_column_letter(3+i)}{ACT_ROW_MAP['tax_r']})" for i in range(6)]
    ws_is.cell(22, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 22, "Provision for Income Taxes", tax_vals, fmt=FMT_CURR, font=F_REG)

    etr_vals = [f"=IFERROR(-{get_column_letter(3+i)}22/{get_column_letter(3+i)}21,0)" for i in range(11)]
    ws_is.cell(23, 2, "%").alignment = AL_CENTER
    write_row(ws_is, 23, "Effective Tax Rate %", etr_vals, fmt=FMT_PCT, font=F_ITALIC, indent=1)

    ws_is.cell(24, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 24, "GAAP Net Income", [f"={get_column_letter(3+i)}21+{get_column_letter(3+i)}22" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_OUTPUT, border=BDR_TOTAL)
    ws_is.cell(25, 2, "%").alignment = AL_CENTER
    write_row(ws_is, 25, "GAAP Net Margin %", [f"=IFERROR({get_column_letter(3+i)}24/{get_column_letter(3+i)}6,0)" for i in range(11)],
              fmt=FMT_PCT, font=F_ITALIC, indent=1)

    # Share Count Projections (100% 10-for-1 Split-Adjusted, shrinking dynamically via Buybacks!)
    # FY26E WA Basic = 4,158M (9M'26A 4,181.9M + Q4'26E ~4,086M after Q3/Q4 buybacks); FY26E WA Diluted = 4,218M
    # FY27E-FY31E Basic Shares shrink by ~(-CF Buybacks / Est Avg Buyback Price, modeled cleanly at rising share price $68/$76/$84/$92/$100) + ~15M annual option/RSU net issuance
    sh_b_vals = list(h_sh_b) + [
        4158.0,
        "=H26+('Cash Flow Statement'!I25/70.0)+12.0",
        "=I26+('Cash Flow Statement'!J25/78.0)+12.0",
        "=J26+('Cash Flow Statement'!K25/86.0)+12.0",
        "=K26+('Cash Flow Statement'!L25/94.0)+12.0",
        "=L26+('Cash Flow Statement'!M25/102.0)+12.0",
    ]
    sh_d_vals = list(h_sh_d) + [
        4218.0,
        "=I26+55.0",
        "=J26+52.0",
        "=K26+50.0",
        "=L26+48.0",
        "=M26+46.0",
    ]
    ws_is.cell(26, 2, "M").alignment = AL_CENTER
    write_row(ws_is, 26, "Weighted-Average Basic Shares (Split-Adjusted)", sh_b_vals, fmt=FMT_SHARES, font=F_REG,
              comments={0: "Split-adjusted 10-for-1 for Nov 17, 2025 forward stock split (FY22 444.7M -> 4,447.0M)",
                        5: "FY26E reflects 9M'26A 4,181.9M & Q3 63.9M buyback pace; FY27E-FY31E net of buybacks [ASSUMPTION]"})
    ws_is.cell(27, 2, "M").alignment = AL_CENTER
    write_row(ws_is, 27, "Weighted-Average Diluted Shares (Split-Adjusted)", sh_d_vals, fmt=FMT_SHARES, font=F_REG)

    ws_is.cell(28, 2, "$/sh").alignment = AL_CENTER
    write_row(ws_is, 28, "GAAP Basic EPS", [f"=IFERROR({get_column_letter(3+i)}24/{get_column_letter(3+i)}26,0)" for i in range(11)],
              fmt=FMT_EPS, font=F_REG)
    ws_is.cell(29, 2, "$/sh").alignment = AL_CENTER
    write_row(ws_is, 29, "GAAP Diluted EPS", [f"=IFERROR({get_column_letter(3+i)}24/{get_column_letter(3+i)}27,0)" for i in range(11)],
              fmt=FMT_EPS, font=F_BOLD, fill=FILL_OUTPUT, border=BDR_SUBTOTAL)

    # Memo Section: Operating EBITDA & Core/Normalized Earnings (Excl. WBD Fee)
    style_sec_hdr(ws_is, 31, 13, "MEMO: OPERATING EBITDA (EXCL. CONTENT AMORTIZATION ADD-BACK) & CORE EARNINGS RECONCILIATION")
    # PP&E & Intangibles D&A (~0.82% of revenue in forecast)
    da_vals = list(h_da) + [f"={F_COLS[i]}6*0.0082" for i in range(6)]
    sbc_vals = list(h_sbc) + [f"={F_COLS[i]}6*0.0110" for i in range(6)]
    ws_is.cell(32, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 32, "PP&E & Intangibles D&A (Excl. Content Amortization)", da_vals, fmt=FMT_CURR, font=F_REG,
              comments={3: "Source: FY2025 10-K Cash Flow Statement; Content Amortization is retained as operating cost"})
    ws_is.cell(33, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 33, "Stock-Based Compensation (Included in GAAP EBIT)", sbc_vals, fmt=FMT_CURR, font=F_REG,
              comments={3: "Source: FY2025 10-K & Q3 2026 10-Q; NOT added back to EBIT or DCF UFCF"})
    ws_is.cell(34, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 34, "Operating EBITDA (GAAP EBIT + PP&E/Intangibles D&A)", [f"={get_column_letter(3+i)}17+{get_column_letter(3+i)}32" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_ZEBRA, border=BDR_SUBTOTAL)
    ws_is.cell(35, 2, "%").alignment = AL_CENTER
    write_row(ws_is, 35, "Operating EBITDA Margin %", [f"=IFERROR({get_column_letter(3+i)}34/{get_column_letter(3+i)}6,0)" for i in range(11)],
              fmt=FMT_PCT, font=F_ITALIC, indent=1)

    # Non-recurring WBD Termination Fee ($2,800M pre-tax in LTM Q3'26A & FY26E)
    wbd_fee = [0.0, 0.0, 0.0, 0.0, 2800.0, 2800.0, 0.0, 0.0, 0.0, 0.0, 0.0]
    ws_is.cell(36, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 36, "Less: One-Time WBD Termination Fee (Pre-Tax)", wbd_fee, fmt=FMT_CURR, font=F_INPUT,
              comments={4: "Source: Form 8-K filed Feb 27, 2026 ($2,800M paid by PSKY on behalf of WBD)"})
    core_ni = [f"={get_column_letter(3+i)}24-{get_column_letter(3+i)}36*(1-0.21)" for i in range(11)]
    ws_is.cell(37, 2, "$M").alignment = AL_CENTER
    write_row(ws_is, 37, "Core / Normalized Net Income (Excl. WBD Fee After-Tax)", core_ni, fmt=FMT_CURR, font=F_BOLD)
    ws_is.cell(38, 2, "$/sh").alignment = AL_CENTER
    write_row(ws_is, 38, "Core / Normalized Diluted EPS (Excl. WBD Fee)", [f"=IFERROR({get_column_letter(3+i)}37/{get_column_letter(3+i)}27,0)" for i in range(11)],
              fmt=FMT_EPS, font=F_BOLD, fill=FILL_ZEBRA)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow Statement!)
    # =========================================================================
    style_banner(ws_bs, 13,
                 "NETFLIX, INC. (NASDAQ: NFLX) — CONSOLIDATED BALANCE SHEETS",
                 "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022–FY2025 10-K & Q3 2026 10-Q (As of Sep 30, 2026) | USD Millions")
    style_sec_hdr(ws_bs, 4, 13, "ASSETS")
    style_col_hdrs(ws_bs, 5, ["Balance Sheet Line Item", "Units"] + PERIODS)

    # Row map on Balance Sheet:
    # 6: Cash and Cash Equivalents (link from CF Ending Cash for forecast!)
    # 7: Short-Term Investments
    # 8: Other Current Assets
    # 9: Total Current Assets
    # 10: Content Assets, Net  (= Prior + Cash Content Additions - Content Amortization)
    # 11: Property and Equipment, Net (= Prior + CapEx - PP&E D&A)
    # 12: Other Non-Current Assets (incl. Operating Lease ROU Assets & Goodwill/Intangibles)
    # 13: Total Assets
    # 15: LIABILITIES AND STOCKHOLDERS' EQUITY
    # 16: Current Content Liabilities
    # 17: Accounts Payable
    # 18: Accrued Expenses and Other Liabilities
    # 19: Deferred Revenue
    # 20: Short-Term Debt
    # 21: Total Current Liabilities
    # 22: Non-Current Content Liabilities
    # 23: Long-Term Debt (Wait: let's keep ST Debt at row 20, LT Debt at row 23 — wait earlier IS used H23+H26! Let's align row numbers!)
    # Let's check exact row numbers so IS, CF, BS, DCF match 100%!
    # Let's put:
    # Row 20: Current Content Liabilities
    # Row 21: Accounts Payable
    # Row 22: Accrued Expenses & Other Current Liabilities
    # Row 23: Short-Term Debt  <-- Matches IS formula!
    # Row 24: Deferred Revenue
    # Row 25: Total Current Liabilities
    # Row 26: Long-Term Debt   <-- Matches IS formula!
    # Row 27: Non-Current Content Liabilities
    # Row 28: Other Non-Current Liabilities
    # Row 29: Total Liabilities
    # Row 31: Common Stock and APIC
    # Row 32: Treasury Stock at Cost
    # Row 33: Accumulated Other Comprehensive Income / (Loss)
    # Row 34: Retained Earnings
    # Row 35: Total Stockholders' Equity
    # Row 36: Total Liabilities and Stockholders' Equity
    # Row 38: BALANCE CHECK (Assets - Liabilities - Equity = 0)
    # Row 40: MEMO: Cash & Marketable Securities, Total Gross Financial Debt, Net Debt

    # Exact Historical BS ($M) [FY22A, FY23A, FY24A, FY25A, Q3'26A (as of 9/30/26)]
    bs_cash   = [5147.176,  7116.913,  7804.733,  9033.681,  8194.275]
    bs_sti    = [911.276,   20.973,    1779.006,  28.678,    28.678]
    bs_oca    = [3208.021,  2780.247,  3516.640,  3957.832,  4999.384]
    bs_cnt    = [32736.713, 31658.056, 32452.462, 32778.392, 34605.477]
    bs_ppe    = [1398.257,  1491.444,  1593.756,  2004.350,  2560.619]
    bs_onca   = [5193.325,  5664.359,  6483.777,  7794.060,  8293.521]

    bs_ccl    = [4480.150,  4466.470,  4393.681,  4084.854,  3885.069]
    bs_ap     = [671.513,   747.412,   899.909,   900.612,   860.098]
    bs_acc    = [1514.650,  1803.960,  2156.544,  3220.869,  3301.264]
    bs_std    = [0.0,       399.844,   1784.453,  998.865,   2474.796]
    bs_def    = [1264.661,  1442.969,  1520.813,  1775.730,  1779.633]
    bs_ltd    = [14353.076, 14143.417, 13798.351, 13463.971, 12657.598]
    bs_nccl   = [3081.277,  2578.173,  1780.806,  1579.476,  1723.034]
    bs_oncl   = [2452.040,  2561.434,  2552.250,  2957.128,  2714.209]

    bs_cs     = [4637.601,  5145.172,  6252.126,  7286.410,  7898.264]
    bs_tr     = [-824.190,  -6922.200, -13171.638,-22372.658,-33232.809]
    bs_aoci   = [-217.306,  -223.945,  362.162,   -580.382,  -9.452]
    bs_re     = [17181.296, 22589.286, 31300.917, 42282.118, 54630.250]

    # Note on Forecast Roll-Forwards:
    # FY2026E (Col H) rolls forward from FY2025A (Col F) so annual Cash Flow Statement FY2026E ties cleanly from FY2025A -> FY2026E!
    # FY2027E..FY2031E (Cols I..M) roll forward from prior annual column (H..L)!
    def prev_bs_col(f_i):
        return "F" if f_i == 0 else F_COLS[f_i - 1]

    # Row 6: Cash & Equivalents
    cash_vals = list(bs_cash) + [f"='Cash Flow Statement'!{F_COLS[i]}31" for i in range(6)]
    ws_bs.cell(6, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 6, "Cash and Cash Equivalents", cash_vals, fmt=FMT_CURR, font=F_REG)

    # Row 7: Short-Term Investments (held flat at $28.7M)
    sti_vals = list(bs_sti) + [f"={prev_bs_col(i)}7" for i in range(6)]
    ws_bs.cell(7, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 7, "Short-Term Investments", sti_vals, fmt=FMT_CURR, font=F_REG)

    # Row 8: Other Current Assets (~9.0% of Revenue in forecast, FY25A=8.8%, Q3'26A=10.1%)
    oca_vals = list(bs_oca) + [f"='Income Statement'!{F_COLS[i]}6*0.090" for i in range(6)]
    ws_bs.cell(8, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 8, "Other Current Assets", oca_vals, fmt=FMT_CURR, font=F_REG)

    ws_bs.cell(9, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 9, "Total Current Assets", [f"=SUM({get_column_letter(3+i)}6:{get_column_letter(3+i)}8)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, border=BDR_SUBTOTAL)

    # Row 10: Content Assets, Net = Prior + Cash Content Additions (-CF row 8) - Content Amortization (IS row 8)
    # Note: In CF row 8, Additions to Content Assets is NEGATIVE (cash outflow), so subtracting CF!col8 ADDS positive additions!
    cnt_vals = list(bs_cnt) + [f"={prev_bs_col(i)}10-'Cash Flow Statement'!{F_COLS[i]}8-'Income Statement'!{F_COLS[i]}8" for i in range(6)]
    ws_bs.cell(10, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 10, "Content Assets, Net", cnt_vals, fmt=FMT_CURR, font=F_BOLD,
              comments={3: "Source: FY2025 10-K ($32,778M); Forecast = Prior + Cash Content Additions - Content Amortization",
                        4: "Source: Q3 2026 10-Q as of Sep 30, 2026 ($34,605M)"})

    # Row 11: Property and Equipment, Net = Prior + CapEx (-CF row 18) - PP&E D&A (IS row 32)
    ppe_vals = list(bs_ppe) + [f"={prev_bs_col(i)}11-'Cash Flow Statement'!{F_COLS[i]}18-'Income Statement'!{F_COLS[i]}32" for i in range(6)]
    ws_bs.cell(11, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 11, "Property and Equipment, Net", ppe_vals, fmt=FMT_CURR, font=F_REG)

    # Row 12: Other Non-Current Assets (grows with Acquisitions in FY26E [$585.7M InterPositive] + modest 1.0% of Rev operating lease/intangible growth)
    onca_vals = list(bs_onca) + [f"={prev_bs_col(i)}12-'Cash Flow Statement'!{F_COLS[i]}19+'Income Statement'!{F_COLS[i]}6*0.006" for i in range(6)]
    ws_bs.cell(12, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 12, "Other Non-Current Assets (Incl. Goodwill & ROU Assets)", onca_vals, fmt=FMT_CURR, font=F_REG)

    ws_bs.cell(13, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 13, "Total Assets", [f"={get_column_letter(3+i)}9+SUM({get_column_letter(3+i)}10:{get_column_letter(3+i)}12)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_OUTPUT, border=BDR_TOTAL)

    # Liabilities
    style_sec_hdr(ws_bs, 18, 13, "LIABILITIES & STOCKHOLDERS' EQUITY")
    style_col_hdrs(ws_bs, 19, ["Liability / Equity Line Item", "Units"] + PERIODS)

    # Row 20: Current Content Liabilities (~21.5% of Cash Content Additions)
    ccl_vals = list(bs_ccl) + [f"=-'Cash Flow Statement'!{F_COLS[i]}8*0.215" for i in range(6)]
    ws_bs.cell(20, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 20, "Current Content Liabilities", ccl_vals, fmt=FMT_CURR, font=F_REG)

    # Row 21: Accounts Payable (~13.0% of Other Cost of Revenues)
    ap_vals = list(bs_ap) + [f"='Income Statement'!{F_COLS[i]}9*0.130" for i in range(6)]
    ws_bs.cell(21, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 21, "Accounts Payable", ap_vals, fmt=FMT_CURR, font=F_REG)

    # Row 22: Accrued Expenses (~6.8% of Revenue)
    acc_vals = list(bs_acc) + [f"='Income Statement'!{F_COLS[i]}6*0.068" for i in range(6)]
    ws_bs.cell(22, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 22, "Accrued Expenses and Other Current Liabilities", acc_vals, fmt=FMT_CURR, font=F_REG)

    # Row 23: Short-Term Debt (Actual maturity schedule from Q3'26 10-Q Note 7:
    # YE26E: $1,476M May 2027 EUR notes; YE27E: $3,500M Apr/Nov 2028; YE28E: $4,312M May/Nov 2029; YE29E: $2,249M Jun 2030; YE30E/31E: $1,000M rolling)
    std_vals = list(bs_std) + [1476.0, 3500.0, 4312.0, 2249.0, 1000.0, 1000.0]
    ws_bs.cell(23, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 23, "Short-Term Debt (Current Maturities)", std_vals, fmt=FMT_CURR, font=F_INPUT,
              comments={4: "Source: Q3 2026 10-Q Note 7 ($1,000M due Nov 2026 + $1,476M due May 2027)",
                        5: "Scheduled upcoming 12M maturities from Q3 2026 10-Q Debt Schedule [ASSUMPTION]"})

    # Row 24: Deferred Revenue (~3.9% of Revenue, FY25A=3.93%)
    def_vals = list(bs_def) + [f"='Income Statement'!{F_COLS[i]}6*0.039" for i in range(6)]
    ws_bs.cell(24, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 24, "Deferred Revenue", def_vals, fmt=FMT_CURR, font=F_REG)

    ws_bs.cell(25, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 25, "Total Current Liabilities", [f"=SUM({get_column_letter(3+i)}20:{get_column_letter(3+i)}24)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, border=BDR_SUBTOTAL)

    # Row 26: Long-Term Debt = Prior Total Debt + CF Debt Issuance + CF Debt Repayment - Ending Short-Term Debt
    # (This ensures Δ(ST Debt + LT Debt) = Net Debt Issuance/Repayment on CF Statement EXACTLY!)
    ltd_vals = list(bs_ltd) + [f"=({prev_bs_col(i)}23+{prev_bs_col(i)}26)+'Cash Flow Statement'!{F_COLS[i]}23+'Cash Flow Statement'!{F_COLS[i]}24-{F_COLS[i]}23" for i in range(6)]
    ws_bs.cell(26, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 26, "Long-Term Debt", ltd_vals, fmt=FMT_CURR, font=F_REG,
              comments={4: "Source: Q3 2026 10-Q ($12,658M carrying value); excludes ASC 842 operating leases"})

    # Row 27: Non-Current Content Liabilities (~9.0% of Cash Content Additions)
    nccl_vals = list(bs_nccl) + [f"=-'Cash Flow Statement'!{F_COLS[i]}8*0.090" for i in range(6)]
    ws_bs.cell(27, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 27, "Non-Current Content Liabilities", nccl_vals, fmt=FMT_CURR, font=F_REG)

    # Row 28: Other Non-Current Liabilities (grows modestly at +0.3% of Rev for leases/deferred taxes)
    oncl_vals = list(bs_oncl) + [f"={prev_bs_col(i)}28+'Income Statement'!{F_COLS[i]}6*0.003" for i in range(6)]
    ws_bs.cell(28, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 28, "Other Non-Current Liabilities (Incl. Operating Leases)", oncl_vals, fmt=FMT_CURR, font=F_REG)

    ws_bs.cell(29, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 29, "Total Liabilities", [f"={get_column_letter(3+i)}25+SUM({get_column_letter(3+i)}26:{get_column_letter(3+i)}28)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_ZEBRA, border=BDR_SUBTOTAL)

    # Stockholders' Equity
    # Row 31: Common Stock & APIC = Prior + SBC (IS row 33) + Option Issuance Proceeds (CF row 26)
    cs_vals = list(bs_cs) + [f"={prev_bs_col(i)}31+'Income Statement'!{F_COLS[i]}33+'Cash Flow Statement'!{F_COLS[i]}26" for i in range(6)]
    ws_bs.cell(31, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 31, "Common Stock and Additional Paid-In Capital", cs_vals, fmt=FMT_CURR, font=F_REG)

    # Row 32: Treasury Stock at Cost = Prior + Share Repurchases (CF row 25, negative)
    tr_vals = list(bs_tr) + [f"={prev_bs_col(i)}32+'Cash Flow Statement'!{F_COLS[i]}25" for i in range(6)]
    ws_bs.cell(32, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 32, "Treasury Stock, at Cost", tr_vals, fmt=FMT_CURR, font=F_REG)

    # Row 33: AOCI (held flat in forecast)
    aoci_vals = list(bs_aoci) + [f"={prev_bs_col(i)}33" for i in range(6)]
    ws_bs.cell(33, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 33, "Accumulated Other Comprehensive Income / (Loss)", aoci_vals, fmt=FMT_CURR, font=F_REG)

    # Row 34: Retained Earnings = Prior + GAAP Net Income (IS row 24)
    re_vals = list(bs_re) + [f"={prev_bs_col(i)}34+'Income Statement'!{F_COLS[i]}24" for i in range(6)]
    ws_bs.cell(34, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 34, "Retained Earnings", re_vals, fmt=FMT_CURR, font=F_REG)

    ws_bs.cell(35, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 35, "Total Stockholders' Equity", [f"=SUM({get_column_letter(3+i)}31:{get_column_letter(3+i)}34)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, border=BDR_SUBTOTAL)

    ws_bs.cell(36, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 36, "Total Liabilities and Stockholders' Equity", [f"={get_column_letter(3+i)}29+{get_column_letter(3+i)}35" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_OUTPUT, border=BDR_TOTAL)

    # Row 38: Mandatory Balance Check
    ws_bs.cell(38, 2, "Check").alignment = AL_CENTER
    write_row(ws_bs, 38, "BALANCE SHEET CHECK (Total Assets - Total L&E = 0.00)",
              [f"=ROUND({get_column_letter(3+i)}13-{get_column_letter(3+i)}36,2)" for i in range(11)],
              fmt=FMT_NUM_DEC, font=F_BOLD, fill=FILL_OUTPUT, border=BDR_HDR)

    # Memo Section: Credit & Liquidity Metrics
    style_sec_hdr(ws_bs, 40, 13, "MEMO: LIQUIDITY, LEVERAGE & CAPITAL STRUCTURE METRICS (EXCL. ASC 842 OPERATING LEASES)")
    ws_bs.cell(41, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 41, "Total Cash & Short-Term Investments", [f"={get_column_letter(3+i)}6+{get_column_letter(3+i)}7" for i in range(11)], fmt=FMT_CURR, font=F_BOLD)
    ws_bs.cell(42, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 42, "Total Gross Financial Debt (ST + LT Debt)", [f"={get_column_letter(3+i)}23+{get_column_letter(3+i)}26" for i in range(11)], fmt=FMT_CURR, font=F_BOLD)
    ws_bs.cell(43, 2, "$M").alignment = AL_CENTER
    write_row(ws_bs, 43, "Net Financial Debt / (Net Cash)", [f"={get_column_letter(3+i)}42-{get_column_letter(3+i)}41" for i in range(11)], fmt=FMT_CURR, font=F_BOLD, fill=FILL_ZEBRA)
    ws_bs.cell(44, 2, "x").alignment = AL_CENTER
    write_row(ws_bs, 44, "Gross Debt / Operating EBITDA", [f"=IFERROR({get_column_letter(3+i)}42/'Income Statement'!{get_column_letter(3+i)}34,0)" for i in range(11)], fmt=FMT_MULT, font=F_REG)
    ws_bs.cell(45, 2, "x").alignment = AL_CENTER
    write_row(ws_bs, 45, "Net Debt / Operating EBITDA", [f"=IFERROR({get_column_letter(3+i)}43/'Income Statement'!{get_column_letter(3+i)}34,0)" for i in range(11)], fmt=FMT_MULT, font=F_REG)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Exact Content Additions vs Amortization Tie-Out)
    # =========================================================================
    style_banner(ws_cf, 13,
                 "NETFLIX, INC. (NASDAQ: NFLX) — CONSOLIDATED STATEMENTS OF CASH FLOWS",
                 "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Explicitly Reconciling Content Amortization vs. Cash Content Additions | USD Millions")
    style_sec_hdr(ws_cf, 4, 13, "OPERATING, INVESTING & FINANCING CASH FLOWS (USD MILLIONS)")
    style_col_hdrs(ws_cf, 5, ["Cash Flow Line Item", "Units"] + PERIODS)

    # Historical CF arrays ($M) [FY22A, FY23A, FY24A, FY25A, LTM Q3'26A]
    # LTM Q3'26 = FY25A + 9M'26A - 9M'25A
    cf_add_cnt = [-16839.038, -12554.703, -16223.617, -17096.617, -19991.442]
    cf_chg_cl  = [179.310,    -585.602,   -779.135,   -610.838,   -52.865]
    cf_oth_nc  = [143.133,    229.012,    -217.459,   207.743,    870.511]   # Deferred tax + FX + other non-cash
    cf_wc      = [-1352.660,  -116.148,   -133.075,   -456.220,   -1231.028] # Non-content WC changes
    cf_capex   = [-407.729,   -348.552,   -439.538,   -688.220,   -932.875]
    cf_acq     = [-757.387,   0.0,        0.0,        -17.194,    -602.938]  # LTM incl. -$585.7M InterPositive
    cf_inv_oth = [-911.276,   890.303,    -1742.246,  1747.102,   108.953]
    cf_debt_is = [0.0,        0.0,        1794.460,   0.0,        992.550]   # Q3'26 $1B Senior Notes
    cf_debt_rp = [-700.000,   0.0,        -400.000,   -1833.450,  0.0]
    cf_buyback = [0.0,        -6045.347,  -6263.746,  -9127.167,  -12861.275]
    cf_eq_is   = [35.746,     169.990,    832.887,    666.965,    260.046]
    cf_fin_oth = [0.0,        -75.446,    -38.028,    -51.971,    -124.142]
    cf_fx_cash = [-170.140,   82.587,     -417.333,   384.084,    -82.283]

    # Row map on Cash Flow Statement:
    # 6: GAAP Net Income (link IS!24)
    # 7: (+) Amortization of Content Assets (link IS!8)
    # 8: (-) Additions to Content Assets (Cash Outflow = -Content Amort * Cash Spend Ratio)
    # 9: (+/-) Change in Content Liabilities (linked to BS ΔCurrent+NonCurrent Content Liabilities)
    # 10: (+) PP&E & Intangibles D&A (link IS!32)
    # 11: (+) Stock-Based Compensation (link IS!33)
    # 12: (+/-) Deferred Taxes, FX & Other Non-Cash
    # 13: (+/-) Change in Non-Content Working Capital & Other Operating Assets/Liabilities
    # 14: Cash Flow from Operations (CFO)
    # 16: INVESTING ACTIVITIES
    # 17: (Blank / Subhdr) -> Let's keep compact: Row 17 Subhdr, Row 18 CapEx, Row 19 Acquisitions, Row 20 Investments/Other, Row 21 CFI
    # 22: FINANCING ACTIVITIES Subhdr
    # 23: Proceeds from Debt Issuance
    # 24: Repayments of Debt
    # 25: Repurchases of Common Stock
    # 26: Proceeds from Issuance of Common Stock (Options)
    # 27: Other Financing Activities
    # 28: Cash Flow from Financing (CFF)
    # 29: Effect of FX on Cash
    # 30: Net Change in Cash
    # 31: Ending Cash and Cash Equivalents (ties to BS!6)
    # 33: MEMO — Free Cash Flow & Content Reinvestment Analysis

    ws_cf.cell(6, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 6, "GAAP Net Income", [f"='Income Statement'!{get_column_letter(3+i)}24" for i in range(11)], fmt=FMT_CURR, font=F_LINK_B)

    ws_cf.cell(7, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 7, "(+) Amortization of Content Assets", [f"='Income Statement'!{get_column_letter(3+i)}8" for i in range(11)], fmt=FMT_CURR, font=F_LINK)

    # Row 8: (-) Additions to Content Assets = -Content Amort * Cash Content Spend/Amort Ratio
    add_cnt_vals = list(cf_add_cnt) + [f"=-{F_COLS[i]}7*Scenarios!{get_column_letter(3+i)}{ACT_ROW_MAP['c_ratio']}" for i in range(6)]
    ws_cf.cell(8, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 8, "(-) Additions to Content Assets (Cash Outflow)", add_cnt_vals, fmt=FMT_CURR, font=F_BOLD,
              comments={3: "Source: FY2025 10-K Cash Flow Statement (-$17,097M)",
                        5: "Forecast = -Content Amortization * Cash Content Spend/Amortization Ratio (Q3'26 letter ~1.1x FY26E)"})

    # Row 9: Change in Content Liabilities = Δ(BS Current + Non-Current Content Liabilities)
    chg_cl_vals = list(cf_chg_cl) + [
        f"=('Balance Sheet'!{F_COLS[i]}20+'Balance Sheet'!{F_COLS[i]}27)-('Balance Sheet'!{prev_bs_col(i)}20+'Balance Sheet'!{prev_bs_col(i)}27)"
        for i in range(6)
    ]
    ws_cf.cell(9, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 9, "(+/-) Change in Content Liabilities", chg_cl_vals, fmt=FMT_CURR, font=F_REG)

    ws_cf.cell(10, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 10, "(+) PP&E & Intangibles D&A", [f"='Income Statement'!{get_column_letter(3+i)}32" for i in range(11)], fmt=FMT_CURR, font=F_LINK)

    ws_cf.cell(11, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 11, "(+) Stock-Based Compensation Expense", [f"='Income Statement'!{get_column_letter(3+i)}33" for i in range(11)], fmt=FMT_CURR, font=F_LINK)

    # Row 12: Deferred Taxes & Other Non-Cash (zero in clean forecast so BS ties exactly)
    oth_nc_vals = list(cf_oth_nc) + [0.0] * 6
    ws_cf.cell(12, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 12, "(+/-) Deferred Income Taxes, FX & Other Non-Cash", oth_nc_vals, fmt=FMT_CURR, font=F_REG)

    # Row 13: Change in Non-Content Working Capital & Other Operating Assets/Liabilities
    # Exact tie to BS: -ΔOther Current Assets - Δ(Other Non-Current Assets ex Acquisitions) + ΔAP + ΔAccrued + ΔDeferred Rev + ΔOther Non-Current Liabilities
    wc_vals = list(cf_wc) + [
        f"=-('Balance Sheet'!{F_COLS[i]}8-'Balance Sheet'!{prev_bs_col(i)}8)"
        f"-('Balance Sheet'!{F_COLS[i]}12-'Balance Sheet'!{prev_bs_col(i)}12+{F_COLS[i]}19)"
        f"+('Balance Sheet'!{F_COLS[i]}21-'Balance Sheet'!{prev_bs_col(i)}21)"
        f"+('Balance Sheet'!{F_COLS[i]}22-'Balance Sheet'!{prev_bs_col(i)}22)"
        f"+('Balance Sheet'!{F_COLS[i]}24-'Balance Sheet'!{prev_bs_col(i)}24)"
        f"+('Balance Sheet'!{F_COLS[i]}28-'Balance Sheet'!{prev_bs_col(i)}28)"
        for i in range(6)
    ]
    ws_cf.cell(13, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 13, "(+/-) Change in Non-Content Working Capital & Other", wc_vals, fmt=FMT_CURR, font=F_REG)

    ws_cf.cell(14, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 14, "Cash Flow from Operating Activities (CFO)", [f"=SUM({get_column_letter(3+i)}6:{get_column_letter(3+i)}13)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_OUTPUT, border=BDR_SUBTOTAL)

    # Investing Activities (Rows 17-21)
    style_sec_hdr(ws_cf, 17, 13, "INVESTING ACTIVITIES")
    capex_vals = list(cf_capex) + [f"=-'Income Statement'!{F_COLS[i]}6*Scenarios!{get_column_letter(3+i)}{ACT_ROW_MAP['capex_p']}" for i in range(6)]
    ws_cf.cell(18, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 18, "(-) Purchases of Property and Equipment (CapEx)", capex_vals, fmt=FMT_CURR, font=F_REG,
              comments={5: "FY26E includes ~$380M Q4 acquisition of Radford Studio Center in LA (per Q3'26 letter & Nov 2026 press)"})

    acq_vals = list(cf_acq) + [-585.744, 0.0, 0.0, 0.0, 0.0, 0.0]  # FY26E actual InterPositive acquisition
    ws_cf.cell(19, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 19, "(-) Business Acquisitions, Net of Cash", acq_vals, fmt=FMT_CURR, font=F_INPUT,
              comments={5: "Source: Q3 2026 10-Q — $585.7M net cash acquisition of InterPositive (March 2026)"})

    inv_oth_vals = list(cf_inv_oth) + [0.0] * 6
    ws_cf.cell(20, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 20, "(+/-) Net Purchases / Maturities of Investments & Other", inv_oth_vals, fmt=FMT_CURR, font=F_REG)

    ws_cf.cell(21, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 21, "Cash Flow from Investing Activities (CFI)", [f"=SUM({get_column_letter(3+i)}18:{get_column_letter(3+i)}20)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_ZEBRA, border=BDR_SUBTOTAL)

    # Financing Activities (Rows 22-28)
    style_sec_hdr(ws_cf, 22, 13, "FINANCING ACTIVITIES")
    # Debt schedule: FY26E issued $992.55M in Q3'26, repays $1,000M in Nov 2026; FY27E-FY31E rolls over maturities to keep gross debt ~$14.5B
    d_iss_vals = list(cf_debt_is) + [992.550, 1500.0, 3500.0, 4300.0, 2250.0, 1000.0]
    d_rep_vals = list(cf_debt_rp) + [-1000.0, -1476.0, -3500.0, -4312.0, -2249.0, -1000.0]
    ws_cf.cell(23, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 23, "(+) Proceeds from Issuance of Debt", d_iss_vals, fmt=FMT_CURR, font=F_INPUT,
              comments={5: "FY26E actual $992.6M Q3'26 bond proceeds; FY27E-FY31E refinancing rollovers [ASSUMPTION]"})
    ws_cf.cell(24, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 24, "(-) Repayments of Debt", d_rep_vals, fmt=FMT_CURR, font=F_INPUT,
              comments={5: "FY26E $1,000M Nov 2026 maturity; FY27E-FY31E scheduled Senior Notes maturities (Q3'26 10-Q Note 7)"})

    # Share Repurchases: FY26E = -$13,500M ($10,782M 9M'26A + ~$2,718M Q4'26E); FY27E-FY31E = ~85% of FCF returned via buybacks!
    bb_vals = list(cf_buyback) + [-13500.0] + [f"=-MAX(0,{F_COLS[i]}34*0.85)" for i in range(1, 6)]
    ws_cf.cell(25, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 25, "(-) Repurchases of Common Stock", bb_vals, fmt=FMT_CURR, font=F_REG,
              comments={3: "Source: FY2025 10-K ($9,127M buybacks = 96% of FCF)",
                        5: "FY26E = $10,782M 9M'26A + ~$2.7B Q4'26E; FY27E-FY31E returns 85% of FCF [ASSUMPTION]"})

    eq_is_vals = list(cf_eq_is) + [250.0, 250.0, 250.0, 250.0, 250.0, 250.0]
    ws_cf.cell(26, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 26, "(+) Proceeds from Issuance of Common Stock (Options)", eq_is_vals, fmt=FMT_CURR, font=F_INPUT)

    fin_oth_vals = list(cf_fin_oth) + [0.0] * 6
    ws_cf.cell(27, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 27, "(+/-) Other Financing Activities", fin_oth_vals, fmt=FMT_CURR, font=F_REG)

    ws_cf.cell(28, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 28, "Cash Flow from Financing Activities (CFF)", [f"=SUM({get_column_letter(3+i)}23:{get_column_letter(3+i)}27)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_ZEBRA, border=BDR_SUBTOTAL)

    fx_vals = list(cf_fx_cash) + [0.0] * 6
    ws_cf.cell(29, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 29, "Effect of Exchange Rate Changes on Cash", fx_vals, fmt=FMT_CURR, font=F_REG)

    ws_cf.cell(30, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 30, "Net Increase / (Decrease) in Cash & Equivalents",
              [f"={get_column_letter(3+i)}14+{get_column_letter(3+i)}21+{get_column_letter(3+i)}28+{get_column_letter(3+i)}29" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, border=BDR_SUBTOTAL)

    # Ending Cash: Historical actuals match Balance Sheet Cash; Forecast = Prior BS Cash + Net Change in Cash
    end_cash_vals = list(bs_cash) + [f"='Balance Sheet'!{prev_bs_col(i)}6+{F_COLS[i]}30" for i in range(6)]
    ws_cf.cell(31, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 31, "Ending Cash and Cash Equivalents", end_cash_vals, fmt=FMT_CURR, font=F_BOLD, fill=FILL_OUTPUT, border=BDR_TOTAL)

    # Memo Section: Non-GAAP Free Cash Flow & Content Reinvestment Intensity
    style_sec_hdr(ws_cf, 33, 13, "MEMO: FREE CASH FLOW & CONTENT SPEND EFFICIENCY METRICS")
    ws_cf.cell(34, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 34, "Non-GAAP Free Cash Flow (CFO - CapEx)",
              [f"={get_column_letter(3+i)}14+{get_column_letter(3+i)}18" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD, fill=FILL_OUTPUT, border=BDR_SUBTOTAL)
    ws_cf.cell(35, 2, "%").alignment = AL_CENTER
    write_row(ws_cf, 35, "Free Cash Flow Margin %",
              [f"=IFERROR({get_column_letter(3+i)}34/'Income Statement'!{get_column_letter(3+i)}6,0)" for i in range(11)],
              fmt=FMT_PCT, font=F_BOLD, indent=1)
    ws_cf.cell(36, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 36, "Core Free Cash Flow (Excl. WBD Termination Fee After-Tax)",
              [f"={get_column_letter(3+i)}34-'Income Statement'!{get_column_letter(3+i)}36*(1-0.21)" for i in range(11)],
              fmt=FMT_CURR, font=F_BOLD)
    ws_cf.cell(37, 2, "x").alignment = AL_CENTER
    write_row(ws_cf, 37, "Cash Content Additions / Content Amortization Ratio",
              [f"=IFERROR(-{get_column_letter(3+i)}8/{get_column_letter(3+i)}7,0)" for i in range(11)],
              fmt=FMT_MULT, font=F_REG)
    ws_cf.cell(38, 2, "$M").alignment = AL_CENTER
    write_row(ws_cf, 38, "Net Content Cash Reinvestment (Amort - Cash Additions + ΔCL)",
              [f"={get_column_letter(3+i)}7+{get_column_letter(3+i)}8+{get_column_letter(3+i)}9" for i in range(11)],
              fmt=FMT_CURR, font=F_REG)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P)
    # =========================================================================
    style_banner(ws_wacc, 6,
                 "NETFLIX, INC. (NASDAQ: NFLX) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
                 "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | As of November 28, 2026")
    style_sec_hdr(ws_wacc, 4, 6, "1. COST OF EQUITY (CAPM)")
    style_col_hdrs(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology", "As-Of Date"])

    wacc_ke_rows = [
        (6,  "Risk-Free Rate (10-Year US Treasury Yield)", "Rf", 0.0494, FMT_PCT2, "%", "US 10Y Treasury Note Yield (Trading Economics / FRED)", "2026-11-27"),
        (7,  "Raw 5-Year Monthly Equity Beta", "β_raw", 1.61, "0.00", "x", "S&P Global Market Intelligence / Stock Analysis 5Y Monthly Beta", "2026-11-28"),
        (8,  "Blume-Adjusted Equity Beta (2/3 Raw + 1/3 Market)", "β_adj", "=(2/3)*C7+(1/3)*1", "0.00", "x", "Institutional Blume adjustment reflecting A-rated maturity [ASSUMPTION]", "2026-11-28"),
        (9,  "Equity Risk Premium (US Implied ERP)", "ERP", 0.0450, FMT_PCT2, "%", "Damodaran Implied US Equity Risk Premium [ASSUMPTION]", "2026-11-28"),
        (10, "Cost of Equity (CAPM: Rf + β_adj × ERP)", "Ke", "=C6+C8*C9", FMT_PCT2, "%", "Live CAPM Formula", "Computed"),
    ]
    for r, lbl, sym, val, fmt, unit, src, dt in wacc_ke_rows:
        ws_wacc.cell(r, 1, lbl).font = F_BOLD if r == 10 else F_REG
        ws_wacc.cell(r, 2, sym).alignment = AL_CENTER
        ws_wacc.cell(r, 2).font = F_ITALIC
        c = ws_wacc.cell(r, 3, val)
        c.number_format = fmt
        c.alignment = AL_RIGHT
        if isinstance(val, (int, float)):
            c.font = F_INPUT
            c.fill = FILL_INPUT
            set_comment(c, f"Source: {src} ({dt})")
        else:
            c.font = F_BOLD if r == 10 else F_REG
            if r == 10:
                c.fill = FILL_ZEBRA
                c.border = BDR_SUBTOTAL
        ws_wacc.cell(r, 4, unit).alignment = AL_CENTER
        ws_wacc.cell(r, 5, src).font = F_ITALIC
        ws_wacc.cell(r, 6, dt).alignment = AL_CENTER
        ws_wacc.cell(r, 6).font = F_ITALIC
        ws_wacc.row_dimensions[r].height = 18

    style_sec_hdr(ws_wacc, 12, 6, "2. COST OF DEBT & PREFERRED STOCK")
    wacc_kd_rows = [
        (13, "Netflix Credit Rating (S&P / Moody's)", "Rating", "A / A3", "@", "IG", "S&P Global Ratings (Jul 20, 2026) / Moody's (Dec 8, 2025)", "2026-07-20"),
        (14, "Credit Spread over 10Y Treasury (A / A3 IG)", "Spread", 0.0081, FMT_PCT2, "%", "Cross-checked vs. Jul 2026 10Y 5.25% Senior Notes issuance [ASSUMPTION]", "2026-11-28"),
        (15, "Pre-Tax Marginal Cost of Debt (Rf + Spread)", "Kd_pre", "=C6+C14", FMT_PCT2, "%", "10Y UST + A/A3 Corporate Spread (vs. ~4.72% historical coupon)", "Computed"),
        (16, "Marginal Corporate Tax Rate (US Federal Statutory)", "t", 0.2100, FMT_PCT2, "%", "US Federal statutory corporate tax rate (FY2025 10-K Note 11)", "2026-01-23"),
        (17, "After-Tax Cost of Debt (Kd_pre × (1 - t))", "Kd_at", "=C15*(1-C16)", FMT_PCT2, "%", "Live Formula", "Computed"),
        (18, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, "%", "Zero preferred stock outstanding (Q3 2026 10-Q)", "2026-09-30"),
    ]
    for r, lbl, sym, val, fmt, unit, src, dt in wacc_kd_rows:
        ws_wacc.cell(r, 1, lbl).font = F_BOLD if r == 17 else F_REG
        ws_wacc.cell(r, 2, sym).alignment = AL_CENTER
        ws_wacc.cell(r, 2).font = F_ITALIC
        c = ws_wacc.cell(r, 3, val)
        c.number_format = fmt
        c.alignment = AL_RIGHT if fmt != "@" else AL_CENTER
        if isinstance(val, (int, float)):
            c.font = F_INPUT
            c.fill = FILL_INPUT
            set_comment(c, f"Source: {src} ({dt})")
        elif isinstance(val, str) and val.startswith("="):
            c.font = F_BOLD if r == 17 else F_REG
            if r == 17:
                c.fill = FILL_ZEBRA
                c.border = BDR_SUBTOTAL
        else:
            c.font = F_BOLD
        ws_wacc.cell(r, 4, unit).alignment = AL_CENTER
        ws_wacc.cell(r, 5, src).font = F_ITALIC
        ws_wacc.cell(r, 6, dt).alignment = AL_CENTER
        ws_wacc.cell(r, 6).font = F_ITALIC
        ws_wacc.row_dimensions[r].height = 18

    style_sec_hdr(ws_wacc, 20, 6, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P) & WACC OUTPUT")
    # Link E, D, P live from DCF sheet (DCF!C12=Mkt Cap, DCF!C13=Gross Debt, DCF!C14=Preferred)
    wacc_cap_rows = [
        (21, "Equity Market Capitalization (Diluted)", "E", "=DCF!C12", FMT_CURR, "$M", "Linked live from DCF (Share Price × TSM Diluted Shares)", "2026-11-27"),
        (22, "Total Gross Financial Debt (Excl. ASC 842 Leases)", "D", "=DCF!C13", FMT_CURR, "$M", "Linked live from Balance Sheet Q3'26A (ST + LT Debt)", "2026-09-30"),
        (23, "Preferred Stock", "P", "=DCF!C14", FMT_CURR, "$M", "Zero preferred stock outstanding (Q3 2026 10-Q)", "2026-09-30"),
        (24, "Total Gross Capitalization (E + D + P)", "V", "=SUM(C21:C23)", FMT_CURR, "$M", "Gross-capitalization denominator (never Net Debt)", "Computed"),
        (25, "Equity Weight (E / (E + D + P))", "We", "=C21/C24", FMT_PCT2, "%", "Bounded [0%, 100%]", "Computed"),
        (26, "Debt Weight (D / (E + D + P))", "Wd", "=C22/C24", FMT_PCT2, "%", "Bounded [0%, 100%]", "Computed"),
        (27, "Preferred Weight (P / (E + D + P))", "Wp", "=C23/C24", FMT_PCT2, "%", "Bounded [0%, 100%]", "Computed"),
        (28, "Capital Weight Sum Check (Must = 100.00%)", "Check", "=SUM(C25:C27)", FMT_PCT2, "%", "Mandatory sum check = 100%", "Check"),
        (29, "Weighted Average Cost of Capital (WACC)", "WACC", "=C25*C10+C26*C17+C27*C18", FMT_PCT2, "%", "Single source of WACC linked to DCF!C18", "Output"),
    ]
    for r, lbl, sym, val, fmt, unit, src, dt in wacc_cap_rows:
        ws_wacc.cell(r, 1, lbl).font = F_BOLD if r in (24, 28, 29) else F_REG
        ws_wacc.cell(r, 2, sym).alignment = AL_CENTER
        ws_wacc.cell(r, 2).font = F_ITALIC
        c = ws_wacc.cell(r, 3, val)
        c.number_format = fmt
        c.alignment = AL_RIGHT
        c.font = F_LINK_B if ("!" in str(val) and r == 21) else (F_LINK if "!" in str(val) else (F_BOLD if r in (24, 28, 29) else F_REG))
        if r == 29:
            c.fill = FILL_OUTPUT
            c.border = BDR_TOTAL
            ws_wacc.cell(r, 1).fill = FILL_OUTPUT
            ws_wacc.cell(r, 1).border = BDR_TOTAL
        elif r in (24, 28):
            c.fill = FILL_ZEBRA
            c.border = BDR_SUBTOTAL
        ws_wacc.cell(r, 4, unit).alignment = AL_CENTER
        ws_wacc.cell(r, 5, src).font = F_ITALIC
        ws_wacc.cell(r, 6, dt).alignment = AL_CENTER
        ws_wacc.cell(r, 6).font = F_ITALIC
        ws_wacc.row_dimensions[r].height = 19 if r == 29 else 18

    add_defined_name(wb, "DCF_WACC", "WACC!$C$29")

    # =========================================================================
    # TAB 7: DCF (Integrated Live-Link 5Y Forward DCF: FY2027E - FY2031E)
    # =========================================================================
    style_banner(ws_dcf, 8,
                 "NETFLIX, INC. (NASDAQ: NFLX) — DISCOUNTED CASH FLOW (DCF) VALUATION",
                 "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Forward Explicit Period (FY2027E–FY2031E) | Mid-Year UFCF & Perpetuity TV | USD Millions")

    # Block 1: Scenario & Market Inputs (Rows 4-19)
    style_sec_hdr(ws_dcf, 4, 8, "1. ACTIVE SCENARIO, MARKET DATA & TSM DILUTED SHARE COUNT")
    # Row 5: Single Workbook Case Selector (linked live from Scenarios!C4)
    ws_dcf["A5"] = "Active Scenario Selector (Linked to Scenarios!C4)"
    ws_dcf["A5"].font = F_BOLD
    ws_dcf["C5"] = "=Scenarios!C4"
    ws_dcf["C5"].font = F_LINK_B
    ws_dcf["C5"].fill = FILL_OUTPUT
    ws_dcf["C5"].alignment = AL_CENTER
    ws_dcf["C5"].border = BDR_HDR
    ws_dcf["D5"] = '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")'
    ws_dcf["D5"].font = F_BOLD
    ws_dcf["D5"].fill = FILL_OUTPUT
    ws_dcf["D5"].alignment = AL_CENTER
    ws_dcf["D5"].border = BDR_HDR

    dcf_mkt_rows = [
        (6,  "Current Share Price (NASDAQ: NFLX Close Nov 27, 2026)", 60.93, FMT_EPS, "USD/sh", "NASDAQ close Nov 27, 2026 (Stock Analysis / Macrotrends)"),
        (7,  "Basic Shares Outstanding (As of Sep 30, 2026)", 4106.326, FMT_SHARES, "M", "Q3 2026 Form 10-Q Cover Page (4,106,325,903 shares)"),
        (8,  "Unvested RSUs / PSUs ($0 Strike — 100% Dilutive)", 1.585, FMT_SHARES, "M", "FY2025 Form 10-K Note 10 (1,585,260 unvested RSUs, split-adjusted)"),
        (9,  "Employee Stock Options Outstanding (Split-Adjusted)", 127.680, FMT_SHARES, "M", "FY2025 Form 10-K Note 10 (127,679,804 options, split-adjusted)"),
        (10, "Weighted-Average Option Exercise Price", 36.07, FMT_EPS, "USD/sh", "FY2025 Form 10-K Note 10 ($36.07 WA strike, split-adjusted)"),
        (11, "Fully Diluted Shares (Treasury Stock Method)", "=C7+C8+IF(C6>C10,C9-(C9*C10/C6),0)", FMT_SHARES, "M", "Basic + RSUs + ITM Option TSM Dilution"),
        (12, "Implied Diluted Market Capitalization (E)", "=C6*C11", FMT_CURR, "$M", "Current Share Price × TSM Diluted Shares (feeds WACC!C21)"),
        (13, "Total Gross Financial Debt (As of Sep 30, 2026)", "='Balance Sheet'!G42", FMT_CURR, "$M", "Q3 2026 10-Q ($2,475M ST + $12,658M LT; excl. ASC 842 leases)"),
        (14, "Preferred Stock", 0.0, FMT_CURR, "$M", "Q3 2026 Form 10-Q ($0 preferred stock)"),
        (15, "Non-Controlling Interest (NCI)", 0.0, FMT_CURR, "$M", "Q3 2026 Form 10-Q ($0 NCI)"),
        (16, "Less: Cash & Short-Term Investments (As of Sep 30, 2026)", "='Balance Sheet'!G41", FMT_CURR, "$M", "Q3 2026 10-Q ($8,194M Cash + $29M ST Investments)"),
        (17, "Less: Non-Operating Equity Investments", 0.0, FMT_CURR, "$M", "Q3 2026 Form 10-Q ($0 marketable equity investments)"),
        (18, "Weighted Average Cost of Capital (WACC)", "=WACC!C29", FMT_PCT2, "%", "Single source of WACC linked live from WACC!C29"),
        (19, "Current Enterprise Value (EV)", "=C12+C13+C14+C15-C16-C17", FMT_CURR, "$M", "Market Cap + Gross Debt + Pref + NCI - Cash - Eq Inv"),
    ]
    for r, lbl, val, fmt, unit, note in dcf_mkt_rows:
        ws_dcf.cell(r, 1, lbl).font = F_BOLD if r in (11, 12, 18, 19) else F_REG
        c = ws_dcf.cell(r, 3, val)
        c.number_format = fmt
        c.alignment = AL_RIGHT
        if isinstance(val, (int, float)):
            c.font = F_INPUT_B if r == 6 else F_INPUT
            c.fill = FILL_INPUT
            set_comment(c, f"Source: {note}")
        else:
            c.font = F_LINK_B if ("!" in str(val) and r == 18) else (F_LINK if "!" in str(val) else (F_BOLD if r in (11, 12, 19) else F_REG))
            if r in (11, 18, 19):
                c.fill = FILL_OUTPUT if r == 18 else FILL_ZEBRA
                c.border = BDR_SUBTOTAL
        ws_dcf.cell(r, 4, unit).alignment = AL_CENTER
        ws_dcf.cell(r, 4).font = F_ITALIC
        ws_dcf.cell(r, 5, note).font = F_ITALIC
        ws_dcf.row_dimensions[r].height = 18

    # Block 2: Unlevered Free Cash Flow (UFCF) Projections — FY2027E to FY2031E (Cols C..G)
    # Linked LIVE from Income Statement & Cash Flow Statement (Cols I..M!)
    style_sec_hdr(ws_dcf, 21, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — LIVE LINKS FROM 3-STATEMENT MODEL")
    style_col_hdrs(ws_dcf, 22, ["UFCF Line Item ($M)", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Methodology / Notes"])

    # Row map for UFCF Block (Cols C, D, E, F, G correspond to IS/CF Cols I, J, K, L, M):
    # 23: Total Revenue
    # 24: YoY Revenue Growth %
    # 25: Operating Income (GAAP EBIT — SBC Retained as Real Expense)
    # 26: EBIT Margin %
    # 27: Effective Tax Rate %
    # 28: (-) Cash Taxes on EBIT
    # 29: Net Operating Profit After Tax (NOPAT)
    # 30: (+) PP&E & Intangibles D&A
    # 31: (+) Amortization of Content Assets (Non-Cash P&L Expense)
    # 32: (-) Cash Additions to Content Assets (Cash Content Spend Outflow)
    # 33: (+/-) Change in Content Liabilities (Cash Payment Timing)
    # 34: (-) Capital Expenditures (PP&E)
    # 35: (+/-) Change in Non-Content Net Working Capital & Other
    # 36: Unlevered Free Cash Flow (UFCF)
    # 37: UFCF Margin (% of Revenue)
    # 38: Memo: Operating EBITDA (EBIT + PP&E/Intangibles D&A)
    # 39: Discount Period (Mid-Year Convention: t - 0.5)
    # 40: Discount Factor = 1 / (1 + WACC)^Period
    # 41: Present Value of Explicit UFCF

    def dcf_links(sheet, src_row, sign=""):
        return [f"={sign}'{sheet}'!{c}{src_row}" for c in DCF_COLS]

    ufcf_rows = [
        (23, "Total Revenue", "$M", dcf_links("Income Statement", 6), FMT_CURR, F_LINK_B, None, None, "Live link from Income Statement"),
        (24, "YoY Revenue Growth %", "%", dcf_links("Income Statement", 7), FMT_PCT, F_ITALIC, None, None, "Active scenario regional roll-up"),
        (25, "Operating Income (GAAP EBIT — Incl. SBC & Content Amort)", "$M", dcf_links("Income Statement", 17), FMT_CURR, F_LINK_B, FILL_ZEBRA, BDR_SUBTOTAL, "SBC kept strictly as real expense"),
        (26, "EBIT Margin %", "%", [f"=IFERROR({get_column_letter(3+i)}25/{get_column_letter(3+i)}23,0)" for i in range(5)], FMT_PCT, F_ITALIC, None, None, "GAAP Operating Margin"),
        (27, "Effective Cash Tax Rate %", "%", dcf_links("Income Statement", 23), FMT_PCT, F_LINK, None, None, "Linked from Income Statement ETR"),
        (28, "(-) Cash Taxes on EBIT", "$M", [f"=-{get_column_letter(3+i)}25*{get_column_letter(3+i)}27" for i in range(5)], FMT_CURR, F_REG, None, None, "Unlevered operating cash taxes"),
        (29, "Net Operating Profit After Tax (NOPAT)", "$M", [f"={get_column_letter(3+i)}25+{get_column_letter(3+i)}28" for i in range(5)], FMT_CURR, F_BOLD, FILL_ZEBRA, BDR_SUBTOTAL, "EBIT × (1 - Tax Rate)"),
        (30, "(+) PP&E & Intangibles D&A", "$M", dcf_links("Income Statement", 32), FMT_CURR, F_LINK, None, None, "Non-content fixed asset D&A"),
        (31, "(+) Amortization of Content Assets", "$M", dcf_links("Cash Flow Statement", 7), FMT_CURR, F_LINK, None, None, "Added back ONLY alongside cash additions deduction below"),
        (32, "(-) Cash Additions to Content Assets", "$M", dcf_links("Cash Flow Statement", 8), FMT_CURR, F_LINK_B, None, None, "CRITICAL: Full cash content spend deducted in UFCF!"),
        (33, "(+/-) Change in Content Liabilities", "$M", dcf_links("Cash Flow Statement", 9), FMT_CURR, F_LINK, None, None, "Cash payment timing vs. content additions"),
        (34, "(-) Capital Expenditures (PP&E)", "$M", dcf_links("Cash Flow Statement", 18), FMT_CURR, F_LINK, None, None, "Studio & corporate PP&E CapEx"),
        (35, "(+/-) Change in Non-Content Net Working Capital", "$M", dcf_links("Cash Flow Statement", 13), FMT_CURR, F_LINK, None, None, "Deferred rev, AP, accrued, other CA/NCL"),
        (36, "Unlevered Free Cash Flow (UFCF)", "$M", [f"=SUM({get_column_letter(3+i)}29:{get_column_letter(3+i)}35)" for i in range(5)], FMT_CURR, F_BOLD, FILL_OUTPUT, BDR_TOTAL, "True economic unlevered cash flow"),
        (37, "UFCF Margin (% of Revenue)", "%", [f"=IFERROR({get_column_letter(3+i)}36/{get_column_letter(3+i)}23,0)" for i in range(5)], FMT_PCT, F_BOLD, None, None, "Cash conversion on revenue"),
        (38, "Memo: Operating EBITDA (EBIT + PP&E/Intangibles D&A)", "$M", dcf_links("Income Statement", 34), FMT_CURR, F_LINK, FILL_ZEBRA, None, "Exit multiple denominator (Content Amort NOT added back)"),
        (39, "Mid-Year Discount Period (t - 0.5)", "Yrs", [0.5, 1.5, 2.5, 3.5, 4.5], "0.0", F_INPUT, None, None, "Mid-year cash flow timing convention"),
        (40, "Discount Factor = 1 / (1 + WACC)^Period", "x", [f"=1/(1+$C$18)^{get_column_letter(3+i)}39" for i in range(5)], "0.0000", F_REG, None, None, "Discounted at WACC!C29"),
        (41, "Present Value of Explicit UFCF", "$M", [f"={get_column_letter(3+i)}36*{get_column_letter(3+i)}40" for i in range(5)], FMT_CURR, F_BOLD, FILL_OUTPUT, BDR_SUBTOTAL, "PV of Year t UFCF"),
    ]
    for r, lbl, unit, vals, fmt, font, fill, bdr, note in ufcf_rows:
        ws_dcf.cell(r, 2, unit).alignment = AL_CENTER
        ws_dcf.cell(r, 2).font = F_ITALIC
        write_row(ws_dcf, r, lbl, vals, fmt=fmt, font=font, fill=fill, border=bdr, start_col=3)
        ws_dcf.cell(r, 8, note).font = F_ITALIC

    # Block 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 43-64)
    style_sec_hdr(ws_dcf, 43, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
    style_col_hdrs(ws_dcf, 44, ["Valuation Component", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "", "", "", "Methodology / Notes"])

    # Row 45: Terminal Growth Rate (g) / Exit Multiple
    ws_dcf.cell(45, 1, "Terminal Growth Rate (g)").font = F_BOLD
    ws_dcf.cell(45, 2, "%").alignment = AL_CENTER
    ws_dcf.cell(45, 3, f"=Scenarios!C{R_ACT_TG}").number_format = FMT_PCT2
    ws_dcf.cell(45, 3).font = F_LINK_B
    ws_dcf.cell(45, 3).fill = FILL_OUTPUT
    ws_dcf.cell(45, 3).alignment = AL_RIGHT
    ws_dcf.cell(45, 4, "n/a").alignment = AL_CENTER
    ws_dcf.cell(45, 8, "Linked live from Scenarios Active Case (<= 3.5%, < WACC)").font = F_ITALIC
    add_defined_name(wb, "TerminalGrowth", "DCF!$C$45")

    ws_dcf.cell(46, 1, "Exit EV / EBITDA Multiple (FY2031E)").font = F_BOLD
    ws_dcf.cell(46, 2, "x").alignment = AL_CENTER
    ws_dcf.cell(46, 3, "n/a").alignment = AL_CENTER
    ws_dcf.cell(46, 4, f"=Scenarios!C{R_ACT_EM}").number_format = FMT_MULT
    ws_dcf.cell(46, 4).font = F_LINK_B
    ws_dcf.cell(46, 4).fill = FILL_OUTPUT
    ws_dcf.cell(46, 4).alignment = AL_RIGHT
    ws_dcf.cell(46, 8, "Linked live from Scenarios Active Case; cross-checked vs. peers").font = F_ITALIC

    bridge_rows = [
        (47, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", "$M", "=SUM(C41:G41)", "=SUM(C41:G41)", FMT_CURR, F_BOLD, None, None, "Mid-year discounted 5Y explicit cash flows"),
        (48, "Undiscounted Terminal Value", "$M", "=G36*(1+C45)/(C18-C45)", "=G38*D46", FMT_CURR, F_REG, None, None, "PGR: UFCF_5*(1+g)/(WACC-g) | Mult: EBITDA_5 * Exit Mult"),
        (49, "Terminal Value Discount Factor", "x", "=1/(1+C18)^$G$39", "=1/(1+C18)^($G$39+0.5)", "0.0000", F_REG, None, None, "PGR mid-year (N-0.5=4.5) | Exit Mult strict end-of-year (N=5.0)"),
        (50, "Present Value of Terminal Value", "$M", "=C48*C49", "=D48*D49", FMT_CURR, F_BOLD, FILL_ZEBRA, BDR_SUBTOTAL, "Discounted Terminal Value"),
        (51, "Implied Enterprise Value (EV)", "$M", "=C47+C50", "=D47+D50", FMT_CURR, F_BOLD, FILL_OUTPUT, BDR_SUBTOTAL, "PV of Explicit UFCF + PV of Terminal Value"),
        (52, "Terminal Value % of Enterprise Value", "%", "=C50/C51", "=D50/D51", FMT_PCT, F_ITALIC, None, None, "Diagnostic check (mature benchmark 50-70%; growth-weighted disclosed)"),
        (53, "Less: Total Gross Financial Debt", "$M", "=-C13", "=-C13", FMT_CURR, F_REG, None, None, "Q3'26 carrying financial debt (excl. ASC 842 operating leases)"),
        (54, "Less: Preferred Stock", "$M", "=-C14", "=-C14", FMT_CURR, F_REG, None, None, "Zero preferred stock"),
        (55, "Less: Non-Controlling Interest (NCI)", "$M", "=-C15", "=-C15", FMT_CURR, F_REG, None, None, "Zero NCI"),
        (56, "Plus: Cash & Short-Term Investments", "$M", "=C16", "=C16", FMT_CURR, F_REG, None, None, "Q3'26 Cash ($8,194M) + ST Inv ($29M)"),
        (57, "Plus: Non-Operating Equity Investments", "$M", "=C17", "=C17", FMT_CURR, F_REG, None, None, "Zero equity investments"),
        (58, "Implied Equity Value", "$M", "=C51+SUM(C53:C57)", "=D51+SUM(D53:D57)", FMT_CURR, F_BOLD, FILL_ZEBRA, BDR_SUBTOTAL, "EV - Gross Debt - Pref - NCI + Cash + Eq Inv"),
        (59, "Fully Diluted Shares (TSM)", "M", "=C11", "=C11", FMT_SHARES, F_REG, None, None, "4,160.0M split-adjusted TSM diluted shares"),
        (60, "Implied Share Price ($/share)", "$/sh", "=C58/C59", "=D58/D59", FMT_EPS, F_BOLD, FILL_OUTPUT, BDR_TOTAL, "Intrinsic DCF Equity Value per Diluted Share"),
        (61, "Implied Upside / (Downside) vs. Current Price ($60.93)", "%", "=C60/$C$6-1", "=D60/$C$6-1", FMT_PCT, F_BOLD, None, None, "Relative to Nov 27, 2026 close of $60.93"),
        (62, "Implied Exit EV / FY2031E Operating EBITDA", "x", "=C48/G38", "=D48/G38", FMT_MULT, F_ITALIC, None, None, "Cross-check: PGR implies 10.1x exit multiple at 10.91% WACC"),
        (63, "Implied FY2027E EV / Operating EBITDA", "x", "=C51/C38", "=D51/C38", FMT_MULT, F_ITALIC, None, None, "Cross-check vs. NTM peer trading multiples"),
        (64, "Implied FY2027E P / E (vs. Model FY27E Diluted EPS)", "x", "=C60/'Income Statement'!I29", "=D60/'Income Statement'!I29", FMT_MULT, F_ITALIC, None, None, "Cross-check vs. NTM peer P/E"),
    ]
    for r, lbl, unit, v1, v2, fmt, font, fill, bdr, note in bridge_rows:
        ws_dcf.cell(r, 1, lbl).font = F_BOLD if font == F_BOLD else (F_ITALIC if font == F_ITALIC else F_REG)
        ws_dcf.cell(r, 2, unit).alignment = AL_CENTER
        ws_dcf.cell(r, 2).font = F_ITALIC
        for c_idx, val in [(3, v1), (4, v2)]:
            c = ws_dcf.cell(r, c_idx, val)
            c.number_format = fmt
            c.alignment = AL_RIGHT
            c.font = F_LINK if ("!" in str(val) and font != F_BOLD) else font
            if fill:
                c.fill = fill
            if bdr:
                c.border = bdr
        if fill:
            ws_dcf.cell(r, 1).fill = fill
            ws_dcf.cell(r, 2).fill = fill
        if bdr:
            ws_dcf.cell(r, 1).border = bdr
            ws_dcf.cell(r, 2).border = bdr
        ws_dcf.cell(r, 8, note).font = F_ITALIC
        ws_dcf.row_dimensions[r].height = 19 if r == 60 else 18

    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$50")
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$51")

    # Block 4: Inline Live-Formula 5x5 Sensitivity Table #1 — WACC vs. Terminal Growth Rate
    # (Rows 66-73; NEVER What-If Data Tables — uses explicit horizon-independent SUMPRODUCT DCF formula!)
    style_sec_hdr(ws_dcf, 66, 8, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH RATE (PERPETUITY METHOD)")
    ws_dcf.cell(67, 2, "WACC \\ Terminal g").font = F_HDR
    ws_dcf.cell(67, 2).fill = FILL_SUBHDR
    ws_dcf.cell(67, 2).alignment = AL_CENTER
    ws_dcf.cell(67, 2).border = BDR_HDR

    tg_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]  # ±25bps / ±50bps centered on active TerminalGrowth (C45)
    wacc_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]  # ±50bps / ±100bps centered on live WACC (C18)

    for j, dtg in enumerate(tg_steps):
        col = 3 + j
        c = ws_dcf.cell(67, col, f"=$C$45+({dtg})" if dtg != 0 else "=$C$45")
        c.number_format = FMT_PCT2
        c.font = F_BOLD
        c.fill = FILL_OUTPUT if dtg == 0 else FILL_SUBHDR
        c.alignment = AL_CENTER
        c.border = BDR_HDR

    for i, dw in enumerate(wacc_steps):
        row = 68 + i
        wc = ws_dcf.cell(row, 2, f"=$C$18+({dw})" if dw != 0 else "=$C$18")
        wc.number_format = FMT_PCT2
        wc.font = F_BOLD
        wc.fill = FILL_OUTPUT if dw == 0 else FILL_SUBHDR
        wc.alignment = AL_CENTER
        wc.border = BDR_HDR
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            # Exact live DCF formula: (SUMPRODUCT(UFCF_range, 1/(1+w)^Period_range) + (UFCF_5*(1+g)/(w-g))/(1+w)^Period_5 - GrossDebt - Pref - NCI + Cash + EqInv) / DilutedShares
            formula = (
                f'=IF($B{row}<={col_l}$67,"NM",'
                f'(SUMPRODUCT($C$36:$G$36,1/((1+$B{row})^$C$39:$G$39))'
                f'+($G$36*(1+{col_l}$67)/($B{row}-{col_l}$67))/((1+$B{row})^$G$39)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            cell = ws_dcf.cell(row, col, formula)
            cell.number_format = FMT_EPS
            cell.alignment = AL_RIGHT
            cell.border = BDR_THIN
            if i == 2 and j == 2:
                cell.font = F_BOLD
                cell.fill = FILL_OUTPUT
            else:
                cell.font = F_REG
        ws_dcf.row_dimensions[row].height = 18

    # Block 5: Inline Live-Formula 5x5 Sensitivity Table #2 — WACC vs. Exit EV/EBITDA Multiple
    style_sec_hdr(ws_dcf, 75, 8, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE (CROSS-CHECK)")
    ws_dcf.cell(76, 2, "WACC \\ Exit Multiple").font = F_HDR
    ws_dcf.cell(76, 2).fill = FILL_SUBHDR
    ws_dcf.cell(76, 2).alignment = AL_CENTER
    ws_dcf.cell(76, 2).border = BDR_HDR

    mult_steps = [-4.0, -2.0, 0.0, 2.0, 4.0]  # 12x, 14x, 16x, 18x, 20x centered on active D46
    for j, dm in enumerate(mult_steps):
        col = 3 + j
        c = ws_dcf.cell(76, col, f"=$D$46+({dm})" if dm != 0 else "=$D$46")
        c.number_format = FMT_MULT
        c.font = F_BOLD
        c.fill = FILL_OUTPUT if dm == 0 else FILL_SUBHDR
        c.alignment = AL_CENTER
        c.border = BDR_HDR

    for i, dw in enumerate(wacc_steps):
        row = 77 + i
        wc = ws_dcf.cell(row, 2, f"=$C$18+({dw})" if dw != 0 else "=$C$18")
        wc.number_format = FMT_PCT2
        wc.font = F_BOLD
        wc.fill = FILL_OUTPUT if dw == 0 else FILL_SUBHDR
        wc.alignment = AL_CENTER
        wc.border = BDR_HDR
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            # Strict end-of-year (Period_5 + 0.5 = 5.0) discounting for Exit Multiple TV!
            formula = (
                f'=(SUMPRODUCT($C$36:$G$36,1/((1+$B{row})^$C$39:$G$39))'
                f'+($G$38*{col_l}$76)/((1+$B{row})^($G$39+0.5))'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            cell = ws_dcf.cell(row, col, formula)
            cell.number_format = FMT_EPS
            cell.alignment = AL_RIGHT
            cell.border = BDR_THIN
            if i == 2 and j == 2:
                cell.font = F_BOLD
                cell.fill = FILL_OUTPUT
            else:
                cell.font = F_REG
        ws_dcf.row_dimensions[row].height = 18

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Public Peers + Precedent M&A Cross-Check)
    # =========================================================================
    style_banner(ws_comp, 14,
                 "NETFLIX, INC. (NASDAQ: NFLX) — COMPARABLE COMPANIES & PRECEDENT M&A CROSS-CHECK",
                 "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data: S&P Global Market Intelligence / Stock Analysis (Nov 25–28, 2026) | USD Millions")
    style_sec_hdr(ws_comp, 4, 14, "1. STREAMING, MEDIA & DIGITAL PLATFORM TRADING COMPARABLES")
    COMP_HDRS = [
        "Company Name", "Ticker", "Share Price ($)", "Market Cap ($M)", "Net Debt ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "NTM Rev ($M)", "LTM EBITDA ($M)", "LTM EBITDA Margin",
        "EV / LTM Rev", "EV / NTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)"
    ]
    style_col_hdrs(ws_comp, 5, COMP_HDRS)

    # Verified Nov 25-28, 2026 Peer Data (Stock Analysis / S&P Global Market Intelligence)
    # (Name, Ticker, Price, MktCap_M, NetDebt_M [EV - MktCap], LTM_Rev, NTM_Rev, LTM_EBITDA, Fwd_PE [or None if NM])
    # Note: SPOT NTM Rev EUR 22.42B * 1.07 USD/EUR ≈ $23,990M (LTM $21,360M + ~12.3%);
    # GOOGL NTM Rev ~$568B (avg FY26E $499.6B / FY27E $636.4B); AMZN NTM Rev ~$895B; META NTM Rev ~$285B;
    # DIS NTM Rev $106,680M (FY27E); CMCSA NTM Rev $116,430M (FY27E); FOXA NTM Rev $22,660M (FY27E incl. Roku); SKYD NTM Rev $33,500M (est. pre-WBD)
    PEERS = [
        ("The Walt Disney Company",     "DIS",   127.24,  217330,   41210, 102340, 106680,  22560, 16.75),
        ("Spotify Technology S.A.",     "SPOT",  620.38,  127500,   -7530,  21360,  23990,   3140, 39.54),
        ("Alphabet Inc. (YouTube)",     "GOOGL", 274.96, 3380000, -110000, 471100, 568030, 185520, 19.98),
        ("Amazon.com, Inc. (Prime)",    "AMZN",  254.12, 2750000,  190000, 797460, 894890, 183720, 25.69),
        ("Meta Platforms, Inc.",        "META",  628.96, 1610000,   30000, 241610, 285030, 116190, 19.35),
        ("Comcast Corp. (Peacock)",     "CMCSA",  25.51,   91370,   79770, 123010, 116430,  33540,  7.54),
        ("Fox Corp. (Tubi + Roku)",     "FOXA",   64.63,   36600,    3040,  17960,  22660,   4430, 16.07),
        ("Paramount Skydance Corp.",    "SKYD",    6.53,   32940,   14690,  29430,  33500,   3490,  None),
    ]

    for idx, (nm, tk, px, mc, nd, lrev, nrev, lebitda, fpe) in enumerate(PEERS):
        r = 6 + idx
        ws_comp.cell(r, 1, nm).font = F_REG
        ws_comp.cell(r, 2, tk).alignment = AL_CENTER
        ws_comp.cell(r, 2).font = F_BOLD

        inputs = [(3, px, FMT_EPS), (4, mc, FMT_CURR), (5, nd, FMT_CURR), (7, lrev, FMT_CURR), (8, nrev, FMT_CURR), (9, lebitda, FMT_CURR)]
        for col, val, fmt in inputs:
            c = ws_comp.cell(r, col, val)
            c.font = F_INPUT
            c.fill = FILL_INPUT
            c.number_format = fmt
            c.alignment = AL_RIGHT
            set_comment(c, f"Source: S&P Global Market Intelligence / Stock Analysis ({tk}) as of Nov 25–28, 2026")

        # Live formulas
        ws_comp.cell(r, 6, f"=D{r}+E{r}").number_format = FMT_CURR
        ws_comp.cell(r, 10, f"=IFERROR(I{r}/G{r},\"NM\")").number_format = FMT_PCT
        ws_comp.cell(r, 11, f"=IFERROR(F{r}/G{r},\"NM\")").number_format = FMT_MULT
        ws_comp.cell(r, 12, f"=IFERROR(F{r}/H{r},\"NM\")").number_format = FMT_MULT
        ws_comp.cell(r, 13, f"=IFERROR(F{r}/I{r},\"NM\")").number_format = FMT_MULT
        c_pe = ws_comp.cell(r, 14, fpe if fpe is not None else "NM")
        if fpe is not None:
            c_pe.font = F_INPUT
            c_pe.fill = FILL_INPUT
            c_pe.number_format = FMT_MULT
            c_pe.alignment = AL_RIGHT
            set_comment(c_pe, f"Source: S&P Global Consensus Forward P/E ({tk}) as of Nov 25–28, 2026")
        else:
            c_pe.font = F_ITALIC
            c_pe.alignment = AL_CENTER

        for col in [6, 10, 11, 12, 13]:
            ws_comp.cell(r, col).font = F_REG
            ws_comp.cell(r, col).alignment = AL_RIGHT
        ws_comp.row_dimensions[r].height = 18

    # Mandatory Statistical Summary Rows (Rows 14-18: Max, 75th, Median, 25th, Min)
    STATS = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median",          "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in STATS:
        ws_comp.cell(r, 1, lbl).font = F_BOLD if lbl == "Median" else F_REG
        ws_comp.cell(r, 1).fill = FILL_OUTPUT if lbl == "Median" else FILL_INPUT
        ws_comp.cell(r, 2).fill = FILL_OUTPUT if lbl == "Median" else FILL_INPUT
        for col in range(3, 15):
            col_l = get_column_letter(col)
            rng = f"{col_l}6:{col_l}13"
            if fn == "PERCENTILE_75":
                form = f"=IFERROR(PERCENTILE({rng},0.75),\"NM\")"
            elif fn == "PERCENTILE_25":
                form = f"=IFERROR(PERCENTILE({rng},0.25),\"NM\")"
            else:
                form = f"=IFERROR({fn}({rng}),\"NM\")"
            c = ws_comp.cell(r, col, form)
            c.font = F_BOLD if lbl == "Median" else F_REG
            c.fill = FILL_OUTPUT if lbl == "Median" else FILL_INPUT
            c.alignment = AL_RIGHT
            c.border = BDR_SUBTOTAL if lbl in ("Maximum", "Median", "Minimum") else BDR_THIN
            if col == 3: c.number_format = FMT_EPS
            elif col in (4, 5, 6, 7, 8, 9): c.number_format = FMT_CURR
            elif col == 10: c.number_format = FMT_PCT
            else: c.number_format = FMT_MULT
        ws_comp.row_dimensions[r].height = 18

    # Row 20: Netflix (Live-Linked Target Comparison Row)
    ws_comp.cell(20, 1, "Netflix, Inc. (Target — Live Model)").font = F_BOLD
    ws_comp.cell(20, 2, "NFLX").font = F_BOLD
    ws_comp.cell(20, 2).alignment = AL_CENTER
    nflx_comp_links = [
        (3, "=DCF!C6", FMT_EPS),
        (4, "=DCF!C12", FMT_CURR),
        (5, "=DCF!C13-DCF!C16", FMT_CURR),
        (6, "=DCF!C19", FMT_CURR),
        (7, "='Income Statement'!G6", FMT_CURR),
        (8, "='Income Statement'!I6", FMT_CURR),   # FY2027E NTM Revenue
        (9, "='Income Statement'!G34", FMT_CURR),  # LTM Q3'26 Operating EBITDA
        (10, "=IFERROR(I20/G20,\"NM\")", FMT_PCT),
        (11, "=IFERROR(F20/G20,\"NM\")", FMT_MULT),
        (12, "=IFERROR(F20/H20,\"NM\")", FMT_MULT),
        (13, "=IFERROR(F20/I20,\"NM\")", FMT_MULT),
        (14, "=IFERROR(C20/'Income Statement'!I29,\"NM\")", FMT_MULT),  # Price / FY27E Diluted EPS
    ]
    for col, form, fmt in nflx_comp_links:
        c = ws_comp.cell(20, col, form)
        c.font = F_LINK_B if "!" in form else F_BOLD
        c.fill = FILL_OUTPUT
        c.border = BDR_TOTAL
        c.number_format = fmt
        c.alignment = AL_RIGHT
    ws_comp.cell(20, 1).fill = FILL_OUTPUT
    ws_comp.cell(20, 2).fill = FILL_OUTPUT
    ws_comp.cell(20, 1).border = BDR_TOTAL
    ws_comp.cell(20, 2).border = BDR_TOTAL
    ws_comp.row_dimensions[20].height = 20

    # Section 2: Implied Trading Comps Valuation for NFLX (Rows 22-29)
    style_sec_hdr(ws_comp, 22, 14, "2. IMPLIED NETFLIX VALUATION FROM PEER TRADING MULTIPLES (FY2027E NTM METRICS)")
    style_col_hdrs(ws_comp, 23, ["Valuation Basis", "NFLX Metric", "Low (25th / Disc.)", "Base (Applied)", "High (75th / Prem.)",
                                 "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Rationale & Justification"])
    # Row 24: NTM (FY2027E) Operating EBITDA Multiple
    # Peer 25th=10.8x, Median=13.9x (Digital Platforms median=16.8x), 75th=16.4x.
    # Netflix has 32.1% LTM / 34.0% NTM Operating EBITDA margin (vs. peer median 23.9%), A/A3 balance sheet, 36% ROIC -> deserves premium to broad media median, aligned with Digital Platform peers: Low 14.0x (broad median), Base 16.0x (platform parity), High 18.0x (75th+ growth premium)
    ws_comp.cell(24, 1, "EV / FY2027E Operating EBITDA").font = F_BOLD
    ws_comp.cell(24, 2, "='Income Statement'!I34").number_format = FMT_CURR
    ws_comp.cell(24, 2).font = F_LINK
    ws_comp.cell(24, 3, "=M16").number_format = FMT_MULT      # Broad peer median ~13.9x
    ws_comp.cell(24, 4, "=M15").number_format = FMT_MULT      # 75th percentile ~16.4x (Digital platform parity)
    ws_comp.cell(24, 5, 18.5).number_format = FMT_MULT        # Growth/ROIC premium [ASSUMPTION]
    ws_comp.cell(24, 5).font = F_INPUT; ws_comp.cell(24, 5).fill = FILL_INPUT
    set_comment(ws_comp.cell(24, 5), "High multiple reflects 36% ROIC & digital-platform premium [ASSUMPTION]")
    ws_comp.cell(24, 6, "=(B24*C24-DCF!$C$13+DCF!$C$16)/DCF!$C$11").number_format = FMT_EPS
    ws_comp.cell(24, 7, "=(B24*D24-DCF!$C$13+DCF!$C$16)/DCF!$C$11").number_format = FMT_EPS
    ws_comp.cell(24, 8, "=(B24*E24-DCF!$C$13+DCF!$C$16)/DCF!$C$11").number_format = FMT_EPS
    ws_comp.cell(24, 9, "Base uses Peer 75th pct (16.4x, matching Digital Platforms) given NFLX's 34% NTM EBITDA margin & 36% ROIC").font = F_ITALIC

    # Row 25: NTM (FY2027E) P/E Multiple (Peer 25th=16.4x, Median=19.4x, 75th=22.8x)
    ws_comp.cell(25, 1, "Price / FY2027E Diluted EPS (NTM P/E)").font = F_BOLD
    ws_comp.cell(25, 2, "='Income Statement'!I29").number_format = FMT_EPS
    ws_comp.cell(25, 2).font = F_LINK
    ws_comp.cell(25, 3, "=N17").number_format = FMT_MULT      # 25th pct 16.4x
    ws_comp.cell(25, 4, "=N16").number_format = FMT_MULT      # Median 19.4x
    ws_comp.cell(25, 5, "=N15").number_format = FMT_MULT      # 75th pct 22.8x
    ws_comp.cell(25, 6, "=B25*C25").number_format = FMT_EPS
    ws_comp.cell(25, 7, "=B25*D25").number_format = FMT_EPS
    ws_comp.cell(25, 8, "=B25*E25").number_format = FMT_EPS
    ws_comp.cell(25, 9, "Direct Peer 25th / Median / 75th Forward P/E applied to Model FY2027E Diluted EPS").font = F_ITALIC

    for r in (24, 25):
        for col in [2, 3, 4, 5, 6, 7, 8]:
            ws_comp.cell(r, col).alignment = AL_RIGHT
            if col in (6, 7, 8):
                ws_comp.cell(r, col).font = F_BOLD if col == 7 else F_REG
                ws_comp.cell(r, col).fill = FILL_OUTPUT if col == 7 else FILL_ZEBRA
                ws_comp.cell(r, col).border = BDR_THIN
        ws_comp.row_dimensions[r].height = 19

    # Section 3: Precedent Transactions Cross-Check (0% Weight in Standalone Target Price)
    style_sec_hdr(ws_comp, 28, 14, "3. PRECEDENT MEDIA & STREAMING M&A TRANSACTIONS (CROSS-CHECK ONLY — 0% WEIGHT)")
    style_col_hdrs(ws_comp, 29, ["Date", "Target", "Acquirer", "Deal EV ($M)", "EV / LTM Rev", "EV / LTM EBITDA", "Status / Strategic Relevance"])
    DEALS = [
        ("Nov 2026", "Roku, Inc. (ROKU)", "Fox Corporation (FOXA)", 21530, 3.91, 28.27, "Completed Nov 6, 2026 — CTV OS + AVOD scale consolidation"),
        ("Feb 2026", "Warner Bros. Discovery (WBD)", "Paramount Skydance (PSKY)", 88000, 2.25, 11.50, "Definitive agreement after PSKY outbid Netflix ($2.8B fee to NFLX)"),
        ("Aug 2025", "Paramount Global", "Skydance Media", 28000, 0.96, 9.20, "Completed — legacy linear/studio restructuring"),
        ("Mar 2022", "MGM Studios", "Amazon.com, Inc.", 8450, 5.60, 24.10, "Completed — IP library acquisition for Prime Video"),
    ]
    for idx, (dt, tgt, acq, ev, evr, eveb, notes) in enumerate(DEALS):
        r = 30 + idx
        ws_comp.cell(r, 1, dt).alignment = AL_CENTER
        ws_comp.cell(r, 2, tgt).font = F_BOLD
        ws_comp.cell(r, 3, acq)
        ws_comp.cell(r, 4, ev).number_format = FMT_CURR
        ws_comp.cell(r, 5, evr).number_format = FMT_MULT
        ws_comp.cell(r, 6, eveb).number_format = FMT_MULT
        ws_comp.cell(r, 7, notes).font = F_ITALIC
        for col in (4, 5, 6):
            ws_comp.cell(r, col).font = F_INPUT
            ws_comp.cell(r, col).fill = FILL_INPUT
            ws_comp.cell(r, col).alignment = AL_RIGHT
            set_comment(ws_comp.cell(r, col), f"Source: Public M&A filings / S&P Global Market Intelligence ({dt})")
        ws_comp.row_dimensions[r].height = 18

    ws_comp.cell(34, 1, "Median").font = F_BOLD
    ws_comp.cell(34, 2, "Precedent M&A Median (Control Premium Embedded)").font = F_BOLD
    ws_comp.cell(34, 4, "=MEDIAN(D30:D33)").number_format = FMT_CURR
    ws_comp.cell(34, 5, "=MEDIAN(E30:E33)").number_format = FMT_MULT
    ws_comp.cell(34, 6, "=MEDIAN(F30:F33)").number_format = FMT_MULT
    ws_comp.cell(34, 7, "Assigned 0% weight in standalone 12M target price (Netflix is not a takeover target)").font = F_ITALIC
    for col in range(1, 8):
        ws_comp.cell(34, col).fill = FILL_ZEBRA
        ws_comp.cell(34, col).border = BDR_SUBTOTAL
        if col in (4, 5, 6):
            ws_comp.cell(34, col).font = F_BOLD
            ws_comp.cell(34, col).alignment = AL_RIGHT

    # Row 35: Precedent Implied Price Cross-Check (using LTM Operating EBITDA * Median Precedent Multiple)
    ws_comp.cell(35, 1, "Implied").font = F_ITALIC
    ws_comp.cell(35, 2, "Precedent M&A Implied NFLX Value (Cross-Check Only)").font = F_BOLD
    ws_comp.cell(35, 4, "=F34*'Income Statement'!G34").number_format = FMT_CURR
    ws_comp.cell(35, 5, "=(D35-DCF!C13+DCF!C16)/DCF!C11").number_format = FMT_EPS
    ws_comp.cell(35, 5).font = F_BOLD
    ws_comp.cell(35, 6, "0% Weight").alignment = AL_CENTER
    ws_comp.cell(35, 6).font = F_ITALIC
    ws_comp.cell(35, 7, "Implied EV (Col D) & Per-Share (Col E) at 17.8x Median Precedent EV/EBITDA").font = F_ITALIC

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION
    # =========================================================================
    style_banner(ws_val, 8,
                 "NETFLIX, INC. (NASDAQ: NFLX) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
                 "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%")
    style_sec_hdr(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_hdrs(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base ($/sh)", "Implied vs. Current", "Basis / Range Definition"])

    # Methodology rows (Rows 6-11):
    # 6: DCF — Perpetuity Growth (Low = DCF!D71 [+50bps WACC, -25bps g], Base = DCF!C60, High = DCF!F69 [-50bps WACC, +25bps g]) -> Weight 30%
    # 7: DCF — Exit Multiple (Low = DCF!D80 [+50bps WACC, 14x], Base = DCF!D60 [16x], High = DCF!F78 [-50bps WACC, 18x]) -> Weight 30%
    # 8: Trading Comps — NTM EV/EBITDA (Low/Base/High from Comparable Companies!F24:H24) -> Weight 20%
    # 9: Trading Comps — NTM P/E (Low/Base/High from Comparable Companies!F25:H25) -> Weight 20%
    # 10: Precedent M&A Cross-Check (0% weight; ±15% around median implied)
    # 11: 52-Week Trading Range (Reference Only — 0% weight: $56.56 – $60.93 – $109.73)
    val_rows = [
        (6,  "DCF — Perpetuity Growth (Primary Intrinsic)", "=DCF!D71", "=DCF!C60", "=DCF!F69", 0.30, "WACC 10.91% (±50bps), g 3.00% (±25bps)"),
        (7,  "DCF — Exit EV/EBITDA Multiple (Cross-Check)", "=DCF!D80", "=DCF!D60", "=DCF!F78", 0.30, "WACC 10.91% (±50bps), FY31E Exit 16.0x (±2.0x)"),
        (8,  "Trading Comps — FY2027E EV / EBITDA", "='Comparable Companies'!F24", "='Comparable Companies'!G24", "='Comparable Companies'!H24", 0.20, "13.9x Peer Median / 16.4x 75th Pct / 18.5x High"),
        (9,  "Trading Comps — FY2027E P / E", "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.20, "16.4x 25th Pct / 19.4x Median / 22.8x 75th Pct"),
        (10, "Precedent M&A Transactions (Cross-Check Only)", "='Comparable Companies'!E35*0.85", "='Comparable Companies'!E35", "='Comparable Companies'!E35*1.15", 0.00, "0% weight — Netflix is not a takeover target"),
        (11, "52-Week Trading Range (Market Reference)", 56.56, "=DCF!C6", 109.73, 0.00, "Nov 2025 – Nov 2026 post-split trading range"),
    ]
    for r, lbl, lo, bs, hi, wt, basis in val_rows:
        ws_val.cell(r, 1, lbl).font = F_BOLD if wt > 0 else F_ITALIC
        for c_idx, val in [(2, lo), (3, bs), (4, hi)]:
            c = ws_val.cell(r, c_idx, val)
            c.number_format = FMT_EPS
            c.alignment = AL_RIGHT
            if isinstance(val, (int, float)):
                c.font = F_INPUT
                c.fill = FILL_INPUT
                set_comment(c, f"Source: {basis}")
            else:
                c.font = F_LINK_B if (c_idx == 3 and wt > 0) else F_LINK
        cw = ws_val.cell(r, 5, wt)
        cw.number_format = FMT_PCT
        cw.font = F_INPUT
        cw.fill = FILL_INPUT
        cw.alignment = AL_RIGHT
        set_comment(cw, "Analyst methodology weight [ASSUMPTION] — sum = 100%")

        cwb = ws_val.cell(r, 6, f"=C{r}*E{r}")
        cwb.number_format = FMT_EPS
        cwb.font = F_BOLD if wt > 0 else F_ITALIC
        cwb.alignment = AL_RIGHT

        cup = ws_val.cell(r, 7, f"=C{r}/DCF!$C$6-1")
        cup.number_format = FMT_PCT
        cup.font = F_REG
        cup.alignment = AL_RIGHT

        ws_val.cell(r, 8, basis).font = F_ITALIC
        ws_val.row_dimensions[r].height = 19

    # Row 12: Blended 12-Month Target Price Summary
    ws_val.cell(12, 1, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED)").font = F_BOLD
    ws_val.cell(12, 2, "=SUMPRODUCT(B6:B11,E6:E11)").number_format = FMT_EPS
    ws_val.cell(12, 3, "=SUMPRODUCT(C6:C11,E6:E11)").number_format = FMT_EPS
    ws_val.cell(12, 4, "=SUMPRODUCT(D6:D11,E6:E11)").number_format = FMT_EPS
    ws_val.cell(12, 5, "=SUM(E6:E11)").number_format = FMT_PCT
    ws_val.cell(12, 6, "=SUM(F6:F11)").number_format = FMT_EPS
    ws_val.cell(12, 7, "=C12/DCF!$C$6-1").number_format = FMT_PCT
    ws_val.cell(12, 8, "Weighted blend of Intrinsic DCF (60%) & Trading Comps (40%)").font = F_ITALIC
    for col in range(1, 9):
        ws_val.cell(12, col).fill = FILL_OUTPUT
        ws_val.cell(12, col).border = BDR_TOTAL
        if col in range(2, 8):
            ws_val.cell(12, col).font = F_BOLD
            ws_val.cell(12, col).alignment = AL_RIGHT
    ws_val.row_dimensions[12].height = 21

    # Row 14-18: Recommendation & Rating Box
    style_sec_hdr(ws_val, 14, 8, "2. INVESTMENT RECOMMENDATION SUMMARY (STANDARDIZED RATING SCALE)")
    rec_rows = [
        (15, "Current Share Price (NASDAQ: NFLX Close, Nov 27, 2026)", "=DCF!C6", FMT_EPS, "Source: NASDAQ / Stock Analysis"),
        (16, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C12,0)", FMT_EPS, "Blended DCF (60%) + Trading Comps (40%)"),
        (17, "Implied 12-Month Upside / (Downside)", "=C16/C15-1", FMT_PCT, "Dividend Yield = 0.0% (total return = price return)"),
        (18, "Standardized Investment Rating (Buy >= +15% | Hold -10%..+15% | Sell <= -10%)", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', "@", "Automated threshold rating formula"),
        (19, "Street Consensus Mean Target Price (51 Analysts — S&P Global)", 84.55, FMT_EPS, "Range: $57.00 – $126.00 (Median $82.00; Nov 28, 2026)"),
    ]
    for r, lbl, val, fmt, note in rec_rows:
        ws_val.cell(r, 1, lbl).font = F_BOLD if r in (16, 17, 18) else F_REG
        c = ws_val.cell(r, 3, val)
        c.number_format = fmt
        c.alignment = AL_RIGHT if fmt != "@" else AL_CENTER
        if isinstance(val, (int, float)):
            c.font = F_INPUT; c.fill = FILL_INPUT
            set_comment(c, note)
        else:
            c.font = F_LINK_B if ("!" in str(val)) else F_BOLD
            if r in (16, 17, 18):
                c.fill = FILL_OUTPUT
                c.border = BDR_SUBTOTAL
        ws_val.cell(r, 5, note).font = F_ITALIC
        ws_val.row_dimensions[r].height = 19

    # Section 3: Probability-Weighted Bear / Base / Bull Scenario Cross-Check
    # (Static scenario snapshots verified by toggling Case=1, 2, 3, reconciled via live SUMPRODUCT)
    style_sec_hdr(ws_val, 21, 8, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    style_col_hdrs(ws_val, 22, ["Scenario", "Probability", "FY26E–FY31E Rev CAGR", "FY31E EBIT Margin", "DCF Blended ($/sh)", "Scenario Target ($/sh)", "Weighted Contrib.", "Key Scenario Narrative"])
    # Note: We'll verify exact Bear/Base/Bull DCF Blended & Scenario Targets right after first LibreOffice recalc and ensure exact alignment!
    # Bear: Rev CAGR ~6.1%, FY31E EBIT Margin 32.7%, DCF Blended ~$48.50 -> Target $49.00
    # Base: Rev CAGR ~9.3%, FY31E EBIT Margin 37.6%, Blended Target -> Live link =C16!
    # Bull: Rev CAGR ~11.5%, FY31E EBIT Margin 41.2%, DCF Blended ~$98.00 -> Target $99.00
    # Verified live Case=1 (Bear) & Case=3 (Bull) toggle outputs; Base (Case=2) linked live!
    sc_summary = [
        (23, "Bear Case (Case = 1)", 0.25, 0.0594, 0.327, 47.75, 55.00, "Ad-tech lag, YouTube share loss, sports rights inflation (Blended Case=1: $55.47) [ASSUMPTION]"),
        (24, "Base Case (Case = 2)", 0.50, "=Scenarios!I76", "='Income Statement'!M18", "=(DCF!C60+DCF!D60)/2", "=C16", "Steady 9-11% rev growth, Ads Suite scales to $7.8B by FY31E, 37.6% EBIT margin [ASSUMPTION]"),
        (25, "Bull Case (Case = 3)", 0.25, 0.1135, 0.412, 99.51, 92.00, "Ad-tier CPM surge + 15 new ad markets + live sports pricing power (Blended Case=3: $91.91) [ASSUMPTION]"),
    ]
    for r, nm, prob, cagr, ebitm, dcf_v, tgt_v, desc in sc_summary:
        ws_val.cell(r, 1, nm).font = F_BOLD if r == 24 else F_REG
        cp = ws_val.cell(r, 2, prob); cp.number_format = FMT_PCT; cp.font = F_INPUT; cp.fill = FILL_INPUT; cp.alignment = AL_RIGHT
        set_comment(cp, "Scenario probability weight [ASSUMPTION]")
        cc = ws_val.cell(r, 3, cagr); cc.number_format = FMT_PCT; cc.alignment = AL_RIGHT
        cc.font = F_LINK if isinstance(cagr, str) else F_INPUT
        if not isinstance(cagr, str): cc.fill = FILL_INPUT
        cm = ws_val.cell(r, 4, ebitm); cm.number_format = FMT_PCT; cm.alignment = AL_RIGHT
        cm.font = F_LINK if isinstance(ebitm, str) else F_INPUT
        if not isinstance(ebitm, str): cm.fill = FILL_INPUT
        cd = ws_val.cell(r, 5, dcf_v); cd.number_format = FMT_EPS; cd.alignment = AL_RIGHT
        cd.font = F_LINK if isinstance(dcf_v, str) else F_INPUT
        if not isinstance(dcf_v, str): cd.fill = FILL_INPUT
        ct = ws_val.cell(r, 6, tgt_v); ct.number_format = FMT_EPS; ct.alignment = AL_RIGHT
        ct.font = F_BOLD if isinstance(tgt_v, str) else F_INPUT_B
        if not isinstance(tgt_v, str): ct.fill = FILL_INPUT
        cw = ws_val.cell(r, 7, f"=B{r}*F{r}"); cw.number_format = FMT_EPS; cw.font = F_BOLD; cw.alignment = AL_RIGHT
        ws_val.cell(r, 8, desc).font = F_ITALIC
        ws_val.row_dimensions[r].height = 19

    ws_val.cell(26, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE").font = F_BOLD
    ws_val.cell(26, 2, "=SUM(B23:B25)").number_format = FMT_PCT
    ws_val.cell(26, 6, "=SUMPRODUCT(B23:B25,F23:F25)").number_format = FMT_EPS
    ws_val.cell(26, 7, "=SUM(G23:G25)").number_format = FMT_EPS
    ws_val.cell(26, 8, "Expected value cross-check vs. Blended 12M Target Price (Row 16)").font = F_ITALIC
    for col in range(1, 9):
        ws_val.cell(26, col).fill = FILL_OUTPUT
        ws_val.cell(26, col).border = BDR_TOTAL
        if col in (2, 6, 7):
            ws_val.cell(26, col).font = F_BOLD
            ws_val.cell(26, col).alignment = AL_RIGHT

    # =========================================================================
    # ADD LIVE OUTPUT SUMMARY TABLE AT BOTTOM OF SCENARIOS TAB (Rows 74-83)
    # =========================================================================
    style_sec_hdr(ws_sc, 74, 9, "ACTIVE CASE KEY FINANCIAL & VALUATION OUTPUTS (LIVE LINKS)")
    style_col_hdrs(ws_sc, 75, ["Output Metric", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Note"])
    sc_out_rows = [
        (76, "Total Revenue", "$M", "Income Statement", 6, FMT_CURR, "=(H76/C76)^(1/5)-1", FMT_PCT),
        (77, "Operating Income (GAAP EBIT)", "$M", "Income Statement", 17, FMT_CURR, "=(H77/C77)^(1/5)-1", FMT_PCT),
        (78, "Operating Margin %", "%", "Income Statement", 18, FMT_PCT, "=H78-C78", FMT_PCT),
        (79, "Operating EBITDA", "$M", "Income Statement", 34, FMT_CURR, "=(H79/C79)^(1/5)-1", FMT_PCT),
        (80, "GAAP Net Income", "$M", "Income Statement", 24, FMT_CURR, "=(H80/C80)^(1/5)-1", FMT_PCT),
        (81, "GAAP Diluted EPS (Split-Adjusted)", "$/sh", "Income Statement", 29, FMT_EPS, "=(H81/C81)^(1/5)-1", FMT_PCT),
        (82, "Non-GAAP Free Cash Flow (CFO - CapEx)", "$M", "Cash Flow Statement", 34, FMT_CURR, "=SUM(D82:H82)", FMT_CURR),
    ]
    for r, lbl, unit, sht, srow, fmt, summary_f, sfmt in sc_out_rows:
        ws_sc.cell(r, 2, unit).alignment = AL_CENTER
        ws_sc.cell(r, 2).font = F_ITALIC
        links = [f"='{sht}'!{F_COLS[i]}{srow}" for i in range(6)]
        write_row(ws_sc, r, lbl, links, fmt=fmt, font=F_LINK_B if r in (76, 77, 81, 82) else F_LINK, start_col=3)
        cs = ws_sc.cell(r, 9, summary_f)
        cs.number_format = sfmt
        cs.font = F_BOLD
        cs.alignment = AL_RIGHT

    ws_sc.cell(84, 1, "Active Case Implied DCF Price (Perpetuity / Exit Mult)").font = F_BOLD
    ws_sc.cell(84, 2, "$/sh").alignment = AL_CENTER
    ws_sc.cell(84, 3, "=DCF!C60").number_format = FMT_EPS; ws_sc.cell(84, 3).font = F_LINK_B; ws_sc.cell(84, 3).fill = FILL_OUTPUT
    ws_sc.cell(84, 4, "=DCF!D60").number_format = FMT_EPS; ws_sc.cell(84, 4).font = F_LINK_B; ws_sc.cell(84, 4).fill = FILL_OUTPUT
    ws_sc.cell(84, 5, "=(C84+D84)/2").number_format = FMT_EPS; ws_sc.cell(84, 5).font = F_BOLD; ws_sc.cell(84, 5).fill = FILL_OUTPUT
    ws_sc.cell(84, 9, "Col C=PGR | Col D=Exit Mult | Col E=Avg DCF").font = F_ITALIC

    # =========================================================================
    # AUTO-FIT COLUMN WIDTHS & PAGE SETUP ACROSS ALL 9 SHEETS
    # =========================================================================
    COL_WIDTHS = {
        "Revenue Model": {1: 46, 2: 8, **{i: 13 for i in range(3, 14)}},
        "Income Statement": {1: 48, 2: 8, **{i: 13 for i in range(3, 14)}},
        "Cash Flow Statement": {1: 50, 2: 8, **{i: 13 for i in range(3, 14)}},
        "Balance Sheet": {1: 48, 2: 8, **{i: 13 for i in range(3, 14)}},
        "Scenarios": {1: 44, 2: 8, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 48},
        "WACC": {1: 46, 2: 10, 3: 15, 4: 8, 5: 50, 6: 13},
        "DCF": {1: 50, 2: 18, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 46},
        "Comparable Companies": {1: 34, 2: 10, 3: 14, 4: 15, 5: 14, 6: 16, 7: 14, 8: 14, 9: 15, 10: 14, 11: 12, 12: 12, 13: 14, 14: 14},
        "Valuation Summary": {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 16, 7: 16, 8: 46},
    }
    for ws in wb.worksheets:
        widths = COL_WIDTHS.get(ws.title, {})
        for col_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = w
        ws.freeze_panes = "C6" if ws.title in ("Revenue Model", "Income Statement", "Cash Flow Statement", "Balance Sheet", "Comparable Companies") else "A4"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Successfully generated {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

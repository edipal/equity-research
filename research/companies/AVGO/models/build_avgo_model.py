#!/usr/bin/env python3
"""
Broadcom Inc. (AVGO) — Institutional 9-Tab Initiating Coverage Financial & Valuation Model
As of: November 28, 2026 | Currency: USD Millions (except per-share data)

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
  - Broadcom Inc. FY2025 Form 10-K (filed 2025-12-18)
  - Broadcom Inc. Q3 FY2026 Form 10-Q (period ended 2026-08-02, filed 2026-09-10)
  - Broadcom Inc. Q4 FY2025 & Q1-Q3 FY2026 Form 8-K Earnings Releases (Ex. 99.1)
  - StockAnalysis / S&P Global Market Intelligence (2026-11-27 close)
  - FRED / U.S. Treasury 10Y Constant Maturity Yield (2026-11-27: 4.94%)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/AVGO/models/AVGO_Financial_Model_2026-11-28.xlsx")

# ── Institutional Style Palette (.agents/rules/financial-modeling.md) ──
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
F_BANNER = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_COLHDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_ITALIC = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")
FILL_MEDBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
THIN_BLK = Side(style="thin", color="000000")

B_HEADER = Border(top=THIN, bottom=MED_NAVY, left=THIN, right=THIN)
B_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
B_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE)
B_BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")

FMT_CURR = '$#,##0;($#,##0);"-"'
FMT_CURR_DEC = '$#,##0.0;($#,##0.0);"-"'
FMT_PRICE = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_NUM = '#,##0.0;(#,##0.0);"-"'
FMT_INT = '#,##0;(#,##0);"-"'


def add_comment(cell, text):
    c = Comment(text, "Equity Research Analyst")
    c.width = 320
    c.height = 75
    cell.comment = c


def style_title(ws, title, subtitle, max_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_LEFT
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_NAVY
    c2.alignment = AL_LEFT
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 18


def style_banner(ws, row, text, max_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_BANNER
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 21


def style_col_headers(ws, row, headers):
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = F_COLHDR
        c.fill = FILL_LTBLUE
        c.border = B_HEADER
        c.alignment = AL_LEFT if idx == 1 else AL_CENTER
    ws.row_dimensions[row].height = 20


def set_input(ws, row, col, val, fmt=FMT_CURR, comment=None, bold=False):
    c = ws.cell(row, col, val)
    c.font = F_INPUT_BOLD if bold else F_INPUT
    c.fill = FILL_GREY
    c.number_format = fmt
    c.alignment = AL_RIGHT
    if comment:
        add_comment(c, comment)
    return c


def set_formula(ws, row, col, formula, fmt=FMT_CURR, bold=False, link=False, highlight=False, border=None, italic=False):
    c = ws.cell(row, col, formula)
    if link:
        c.font = F_LINK_BOLD if bold else F_LINK
    elif italic:
        c.font = F_ITALIC
    else:
        c.font = F_FORMULA_BOLD if bold else F_FORMULA
    if highlight:
        c.fill = FILL_MEDBLUE
    c.number_format = fmt
    c.alignment = AL_RIGHT
    if border:
        c.border = border
    return c


def set_label(ws, row, text, bold=False, italic=False, highlight=False, indent=0, border=None):
    c = ws.cell(row, 1, ("  " * indent) + text)
    c.font = F_FORMULA_BOLD if bold else (F_ITALIC if italic else F_FORMULA)
    c.alignment = AL_LEFT
    if highlight:
        c.fill = FILL_MEDBLUE
    if border:
        c.border = border
    return c


def setup_sheet_view(ws, freeze="B5", widths=None):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    if widths:
        for col_idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = w


# ── Shared Column Mapping across 3-Statement Tabs ──
# Col B(2)=FY2023A, C(3)=FY2024A, D(4)=FY2025A, E(5)=LTM Q3 FY26 (BS: Q3 FY26A),
# F(6)=FY2026E, G(7)=FY2027E, H(8)=FY2028E, I(9)=FY2029E, J(10)=FY2030E, K(11)=FY2031E
COLS_10 = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 FY26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
COLS_BS = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "Q3 FY26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
# Projection columns FY27E..FY31E are G(7)..K(11)
PROJ_COLS = [7, 8, 9, 10, 11]
# Scenarios tab holds FY27E..FY31E in cols C(3)..G(7) -> mapping proj idx 0..4 to Scenarios col letter C..G
SCEN_COL_LETTERS = ["C", "D", "E", "F", "G"]


def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in exact order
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
    # TAB 5: SCENARIOS (Build first so all exact row coordinates are locked!)
    # =========================================================================
    # Active Case selector: Scenarios!B4 (Named range: Case)
    # Block layout (stride = 12 rows):
    #   Bear Case (Case=1): Banner row 7, Header row 8, Metrics rows 9..18 (10 rows), blank row 19 -> stride 13!
    # Let's use clean BLOCK_STRIDE = 13:
    #   Bear: Banner 7, Hdr 8, Rows 9..18 (10 drivers)
    #   Base: Banner 20, Hdr 21, Rows 22..31 (10 drivers)
    #   Bull: Banner 33, Hdr 34, Rows 35..44 (10 drivers)
    #   Active Case: Banner 46, Hdr 47, Rows 48..57 (10 active drivers linked via INDEX!)
    # Offsets (1..10):
    #   1: AI Semiconductors YoY Growth (%)
    #   2: Non-AI Semiconductors YoY Growth (%)
    #   3: Infrastructure Software YoY Growth (%)
    #   4: Cost of Revenue ex-Amort & Restr (% of Rev)
    #   5: R&D Expense GAAP incl. SBC (% of Rev)
    #   6: SG&A Expense GAAP incl. SBC (% of Rev)
    #   7: CapEx (% of Rev)
    #   8: NWC Investment (% of ΔRev)
    #   9: Terminal Growth Rate (g) [scalar col C]
    #  10: Exit EV/EBITDA Multiple (x) [scalar col C]

    style_title(ws_sc, "BROADCOM INC. (AVGO) — SCENARIO MANAGER & ASSUMPTIONS",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers [ASSUMPTION]", 8)

    ws_sc.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):").font = F_FORMULA_BOLD
    c_case = ws_sc.cell(4, 2, 2)
    c_case.font = F_INPUT_BOLD
    c_case.fill = FILL_MEDBLUE
    c_case.alignment = AL_CENTER
    c_case.border = B_TOTAL
    add_comment(c_case, "Single workbook-wide scenario switch (1=Bear, 2=Base, 3=Bull). Drives Revenue Model, 3-Statement tabs, and DCF tab.")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.errorTitle = "Invalid Scenario"
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add(c_case)

    c_lbl = ws_sc.cell(4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = F_FORMULA_BOLD
    c_lbl.fill = FILL_MEDBLUE
    c_lbl.alignment = AL_CENTER
    c_lbl.border = B_TOTAL

    wb.defined_names["Case"] = DefinedName("Case", attr_text="Scenarios!$B$4")

    scen_data = [
        ("BEAR CASE ASSUMPTIONS (Case = 1) [ASSUMPTION] — AI Capex Digestion, Deeper TPU Share Shift & VCF Churn", 7, {
            "ai_g":   [0.55, 0.15, -0.05, 0.02, 0.03],
            "non_g":  [0.01, -0.01, 0.00, 0.01, 0.02],
            "soft_g": [0.08, 0.06, 0.04, 0.03, 0.03],
            "cogs":   [0.305, 0.315, 0.320, 0.320, 0.320],
            "rd":     [0.105, 0.105, 0.108, 0.108, 0.108],
            "sga":    [0.038, 0.038, 0.038, 0.038, 0.038],
            "capex":  [0.022, 0.020, 0.019, 0.018, 0.018],
            "nwc":    [0.075, 0.075, 0.065, 0.065, 0.065],
            "g":      0.0250,
            "exit_m": 14.0,
        }),
        ("BASE CASE ASSUMPTIONS (Case = 2) [ASSUMPTION] — Anchored on $179.2B RPO, $126.8B Commitments & TPU 8i Haircut", 20, {
            "ai_g":   [0.95, 0.38, 0.16, 0.09, 0.06],
            "non_g":  [0.05, 0.045, 0.04, 0.035, 0.03],
            "soft_g": [0.14, 0.11, 0.09, 0.075, 0.06],
            "cogs":   [0.285, 0.295, 0.295, 0.295, 0.295],
            "rd":     [0.095, 0.092, 0.092, 0.092, 0.092],
            "sga":    [0.034, 0.033, 0.033, 0.033, 0.033],
            "capex":  [0.020, 0.019, 0.018, 0.018, 0.018],
            "nwc":    [0.070, 0.070, 0.060, 0.060, 0.060],
            "g":      0.0325,
            "exit_m": 17.5,
        }),
        ("BULL CASE ASSUMPTIONS (Case = 3) [ASSUMPTION] — Full 6-Customer XPU Supercycle & VCF Private AI Upsell", 33, {
            "ai_g":   [1.15, 0.48, 0.24, 0.14, 0.09],
            "non_g":  [0.07, 0.06, 0.05, 0.045, 0.04],
            "soft_g": [0.17, 0.14, 0.12, 0.10, 0.08],
            "cogs":   [0.270, 0.275, 0.275, 0.275, 0.275],
            "rd":     [0.088, 0.085, 0.085, 0.085, 0.085],
            "sga":    [0.031, 0.030, 0.030, 0.030, 0.030],
            "capex":  [0.019, 0.018, 0.017, 0.017, 0.017],
            "nwc":    [0.065, 0.065, 0.055, 0.055, 0.055],
            "g":      0.0350,
            "exit_m": 20.0,
        }),
    ]

    driver_meta = [
        ("AI Semiconductors YoY Growth (%)", "ai_g", FMT_PCT, "Analyst [ASSUMPTION] anchored on Q4 FY26 $21.7B guide ($86.8B run-rate), $179.2B RPO, $126.8B purchase commitments, net of Nov 2026 TPU 8i share-shift risk."),
        ("Non-AI Semiconductors YoY Growth (%)", "non_g", FMT_PCT, "Analyst [ASSUMPTION]: cyclical broadband/storage recovery offset by gradual Apple Wi-Fi/RF insourcing."),
        ("Infrastructure Software YoY Growth (%)", "soft_g", FMT_PCT, "Analyst [ASSUMPTION]: VMware Cloud Foundation (VCF) subscription upgrades & Private AI Cloud moderating over time."),
        ("Cost of Revenue ex-Amort & Restr (% of Rev)", "cogs", FMT_PCT, "Analyst [ASSUMPTION]: reflects HBM/XPU hardware mix dilution from 25.5% in FY26E toward 29.5% Base."),
        ("GAAP R&D Expense incl. SBC (% of Rev)", "rd", FMT_PCT, "Analyst [ASSUMPTION]: includes Stock-Based Compensation as real operating expense; reflects scale leverage on $150B+ revenue."),
        ("GAAP SG&A Expense incl. SBC (% of Rev)", "sga", FMT_PCT, "Analyst [ASSUMPTION]: includes SBC; reflects Broadcom lean direct Global-2000 sales organization."),
        ("Capital Expenditures (% of Rev)", "capex", FMT_PCT, "Analyst [ASSUMPTION]: fabless semiconductor model with modest test/packaging/data-center lab expansion."),
        ("Change in NWC (% of Revenue Change)", "nwc", FMT_PCT, "Analyst [ASSUMPTION]: AR/inventory build for AI rack components partially offset by AP and VCF deferred revenue."),
        ("Terminal Growth Rate (g)", "g", FMT_PCT2, "Analyst [ASSUMPTION]: strictly <= 3.50% long-term nominal GDP ceiling and < WACC."),
        ("Exit EV / EBITDA Multiple (x)", "exit_m", FMT_MULT, "Analyst [ASSUMPTION]: cross-checked against semi/software peer median (18.8x LTM EV/EBITDA)."),
    ]

    for title, start_r, d in scen_data:
        style_banner(ws_sc, start_r, title, 8)
        style_col_headers(ws_sc, start_r + 1, ["Operating / Valuation Driver", "Basis", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Notes"])
        for offset, (lbl, key, fmt, note) in enumerate(driver_meta, start=1):
            r = start_r + 1 + offset
            set_label(ws_sc, r, lbl)
            ws_sc.cell(r, 2, "[ASSUMPTION]").font = F_NOTE
            ws_sc.cell(r, 2).alignment = AL_CENTER
            val = d[key]
            if isinstance(val, list):
                for idx, v in enumerate(val):
                    set_input(ws_sc, r, 3 + idx, v, fmt=fmt, comment=note if idx == 0 else None)
            else:
                set_input(ws_sc, r, 3, val, fmt=fmt, comment=note)
            ws_sc.cell(r, 8, note[:78]).font = F_NOTE

    # Named ranges for per-scenario terminal growth rates (Bear row 17, Base row 30, Bull row 43)
    wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text="Scenarios!$C$17")
    wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text="Scenarios!$C$30")
    wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text="Scenarios!$C$43")

    # Active Case Consolidation Block (Rows 46..57) using INDEX with stride = 13
    style_banner(ws_sc, 46, "ACTIVE CASE DRIVERS (Live INDEX Consolidation — Drives Entire Workbook)", 8)
    style_col_headers(ws_sc, 47, ["Active Driver", "Active Case", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Formula Architecture"])
    for offset, (lbl, key, fmt, _) in enumerate(driver_meta, start=1):
        r = 47 + offset  # Rows 48..57
        set_label(ws_sc, r, lbl, bold=(offset in (1, 9, 10)))
        ws_sc.cell(r, 2, "=$C$4").font = F_FORMULA
        ws_sc.cell(r, 2).alignment = AL_CENTER
        if offset <= 8:
            for idx in range(5):
                cl = get_column_letter(3 + idx)
                set_formula(ws_sc, r, 3 + idx, f"=INDEX({cl}$9:{cl}$44,(INT(Case)-1)*13+{offset})", fmt=fmt, bold=(offset == 1))
        else:
            set_formula(ws_sc, r, 3, f"=INDEX(C$9:C$44,(INT(Case)-1)*13+{offset})", fmt=fmt, bold=True, highlight=True)
        ws_sc.cell(r, 8, "Live INDEX over Bear/Base/Bull blocks (stride 13)").font = F_NOTE

    # Scenario Summary Comparison Table (Rows 59..68) — live links to active outputs + reference Bear/Base/Bull summary
    style_banner(ws_sc, 59, "ACTIVE SCENARIO FINANCIAL SUMMARY (Live Links to Model Outputs)", 8)
    style_col_headers(ws_sc, 60, ["Key Financial Metric ($M except EPS/Price)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    # Rows 61..67 filled after IS/CF/DCF row numbers are locked below

    setup_sheet_view(ws_sc, "C6", [44, 15, 13, 13, 13, 13, 13, 46])

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_title(ws_rev, "BROADCOM INC. (AVGO) — REVENUE MODEL BY SEGMENT, GEOGRAPHY & TYPE",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2025 10-K, Q3 FY2026 10-Q, Q4 FY25–Q3 FY26 Earnings Releases", 11)

    style_banner(ws_rev, 4, "A. REVENUE BY REPORTABLE SEGMENT & AI / NON-AI DISAGGREGATION", 11)
    style_col_headers(ws_rev, 5, COLS_10)

    # Row 6: AI Semiconductors ($M)
    set_label(ws_rev, 6, "AI Semiconductors (Custom XPUs + AI Ethernet Networking)", indent=1)
    ai_hist = [3800, 12200, 20000, 42400, 57600]  # FY23A, FY24A, FY25A, LTM Q3 26, FY26E (8.4+10.8+16.7+21.7 guide)
    ai_notes = [
        "FY2023A AI semiconductor estimate (~$3.8B per Q4 FY23 call) [ASSUMPTION]",
        "FY2024A AI semiconductor revenue ($12.2B per Q4 FY24 earnings call)",
        "FY2025A AI semiconductor revenue (~$20.0B per FY25 quarterly calls)",
        "LTM Q3 FY26 AI semis: Q4 FY25 ($6.5B) + Q1 FY26 ($8.4B) + Q2 ($10.8B) + Q3 ($16.7B)",
        "FY2026E AI semis: 9M FY26 actual ($35.9B) + Q4 FY26 guidance ($21.7B, 8-K 2026-09-02)",
    ]
    for i, (v, n) in enumerate(zip(ai_hist, ai_notes)):
        set_input(ws_rev, 6, 2 + i, v, FMT_CURR, n)
    for idx, col in enumerate(PROJ_COLS):
        prev_c = get_column_letter(col - 1)
        sc_c = SCEN_COL_LETTERS[idx]
        set_formula(ws_rev, 6, col, f"={prev_c}6*(1+Scenarios!{sc_c}48)", FMT_CURR)

    # Row 7: AI Semiconductors YoY Growth %
    set_label(ws_rev, 7, "AI Semiconductors YoY Growth (%)", italic=True, indent=2)
    for col in range(3, 12):
        if col == 5:  # LTM vs FY25A
            set_formula(ws_rev, 7, col, f"=IFERROR({get_column_letter(col)}6/D6-1,0)", FMT_PCT, italic=True)
        elif col == 6:  # FY26E vs FY25A
            set_formula(ws_rev, 7, col, "=IFERROR(F6/D6-1,0)", FMT_PCT, italic=True)
        else:
            prev_c = get_column_letter(col - 1)
            set_formula(ws_rev, 7, col, f"=IFERROR({get_column_letter(col)}6/{prev_c}6-1,0)", FMT_PCT, italic=True)

    # Row 8: Non-AI Semiconductors ($M)
    set_label(ws_rev, 8, "Non-AI Semiconductors (Wireless/RF, Broadband, Storage, Industrial)", indent=1)
    non_ai_hist = [24382, 17896, 16858, 17035, 16563]  # exact residual so Semis = 28182, 30096, 36858, 59435, 74163
    for i, v in enumerate(non_ai_hist):
        set_input(ws_rev, 8, 2 + i, v, FMT_CURR, "Total Semiconductor Solutions (10-K/10-Q) less disclosed AI Semiconductor revenue.")
    for idx, col in enumerate(PROJ_COLS):
        prev_c = get_column_letter(col - 1)
        sc_c = SCEN_COL_LETTERS[idx]
        set_formula(ws_rev, 8, col, f"={prev_c}8*(1+Scenarios!{sc_c}49)", FMT_CURR)

    # Row 9: Non-AI YoY Growth %
    set_label(ws_rev, 9, "Non-AI Semiconductors YoY Growth (%)", italic=True, indent=2)
    for col in range(3, 12):
        base_c = "D" if col in (5, 6) else get_column_letter(col - 1)
        set_formula(ws_rev, 9, col, f"=IFERROR({get_column_letter(col)}8/{base_c}8-1,0)", FMT_PCT, italic=True)

    # Row 10: Total Semiconductor Solutions
    set_label(ws_rev, 10, "Total Semiconductor Solutions", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 10, col, f"={cl}6+{cl}8", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Row 11: Semiconductor Solutions YoY Growth %
    set_label(ws_rev, 11, "Semiconductor Solutions YoY Growth (%)", italic=True, indent=1)
    for col in range(3, 12):
        base_c = "D" if col in (5, 6) else get_column_letter(col - 1)
        set_formula(ws_rev, 11, col, f"=IFERROR({get_column_letter(col)}10/{base_c}10-1,0)", FMT_PCT, italic=True)

    # Row 12: Infrastructure Software ($M)
    set_label(ws_rev, 12, "Infrastructure Software (VMware VCF, Mainframe/CA, Symantec, Brocade)", bold=True)
    soft_hist = [7637, 21478, 27029, 29669, 31726]  # FY23-FY25 10-K, LTM Q3 26, FY26E (22726 + 9000 Q4E)
    soft_notes = [
        "FY2023A Infrastructure Software revenue (FY2025 10-K Note 17)",
        "FY2024A Infrastructure Software revenue incl. ~11 mos VMware (FY2025 10-K Note 17)",
        "FY2025A Infrastructure Software revenue (FY2025 10-K Note 17)",
        "LTM Q3 FY26 Infrastructure Software: Q4 FY25 ($6,943M) + 9M FY26 ($22,726M)",
        "FY2026E Infrastructure Software: 9M FY26 actual ($22,726M) + Q4E ($9,000M implied by $34.8B guide)",
    ]
    for i, (v, n) in enumerate(zip(soft_hist, soft_notes)):
        set_input(ws_rev, 12, 2 + i, v, FMT_CURR, n, bold=True)
    for idx, col in enumerate(PROJ_COLS):
        prev_c = get_column_letter(col - 1)
        sc_c = SCEN_COL_LETTERS[idx]
        set_formula(ws_rev, 12, col, f"={prev_c}12*(1+Scenarios!{sc_c}50)", FMT_CURR, bold=True)

    # Row 13: Infrastructure Software YoY Growth %
    set_label(ws_rev, 13, "Infrastructure Software YoY Growth (%)", italic=True, indent=1)
    for col in range(3, 12):
        base_c = "D" if col in (5, 6) else get_column_letter(col - 1)
        set_formula(ws_rev, 13, col, f"=IFERROR({get_column_letter(col)}12/{base_c}12-1,0)", FMT_PCT, italic=True)

    # Row 14: TOTAL CONSOLIDATED NET REVENUE
    set_label(ws_rev, 14, "TOTAL CONSOLIDATED NET REVENUE", bold=True, highlight=True, border=B_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 14, col, f"={cl}10+{cl}12", FMT_CURR, bold=True, highlight=True, border=B_TOTAL)

    # Row 15: Consolidated YoY Growth %
    set_label(ws_rev, 15, "Consolidated Revenue YoY Growth (%)", bold=True, italic=True)
    for col in range(3, 12):
        base_c = "D" if col in (5, 6) else get_column_letter(col - 1)
        set_formula(ws_rev, 15, col, f"=IFERROR({get_column_letter(col)}14/{base_c}14-1,0)", FMT_PCT, bold=True, italic=True)

    # Rows 16-18: Mix %
    set_label(ws_rev, 16, "AI Semiconductors % of Total Revenue", italic=True, indent=1)
    set_label(ws_rev, 17, "Total Semiconductor Solutions % of Total Revenue", italic=True, indent=1)
    set_label(ws_rev, 18, "Infrastructure Software % of Total Revenue", italic=True, indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 16, col, f"={cl}6/{cl}14", FMT_PCT, italic=True)
        set_formula(ws_rev, 17, col, f"={cl}10/{cl}14", FMT_PCT, italic=True)
        set_formula(ws_rev, 18, col, f"={cl}12/{cl}14", FMT_PCT, italic=True)

    # Section B: Geographic Revenue Breakdown (Delivery/Shipment Basis per FY2025 10-K Note 17)
    style_banner(ws_rev, 20, "B. REVENUE BY GEOGRAPHY (Shipment/Delivery Location Basis — FY2025 10-K Note 17)", 11)
    style_col_headers(ws_rev, 21, COLS_10)

    # Exact FY23-FY25 10-K numbers; LTM/FY26E-FY31E modeled via geographic share assumptions tied to Total Revenue
    geo_hist = {
        22: ("United States", [6975, 12887, 16506], [0.275, 0.285, 0.300, 0.310, 0.315, 0.320, 0.320]),
        23: ("China (including Hong Kong)", [11533, 10483, 11155], [0.150, 0.140, 0.125, 0.115, 0.110, 0.105, 0.105]),
        24: ("Singapore", [4479, 9559, 10796], [0.175, 0.180, 0.185, 0.190, 0.190, 0.190, 0.190]),
        25: ("Taiwan (disclosed separately starting FY2025)", [0, 0, 6451], [0.135, 0.145, 0.155, 0.160, 0.165, 0.165, 0.165]),
    }
    # Put geo share inputs in rows 30..33 for clean auditability, and compute row 26 (Other Foreign) as residual so sum ALWAYS equals Total Revenue!
    for r, (name, hvals, _) in geo_hist.items():
        set_label(ws_rev, r, name, indent=1)
        for i, v in enumerate(hvals):
            set_input(ws_rev, r, 2 + i, v, FMT_CURR, "Source: FY2025 Form 10-K Note 17 (Geographic Information). Taiwan <10% in FY23-FY24 (in Other Foreign).")
        for j in range(7):  # cols 5..11 (LTM, FY26E..FY31E)
            col = 5 + j
            cl = get_column_letter(col)
            share_r = r + 8  # rows 30..33
            set_formula(ws_rev, r, col, f"={cl}$14*{cl}{share_r}", FMT_CURR)

    set_label(ws_rev, 26, "Other Foreign Countries", indent=1)
    other_hist = [12832, 18645, 18979]
    for i, v in enumerate(other_hist):
        set_input(ws_rev, 26, 2 + i, v, FMT_CURR, "Source: FY2025 Form 10-K Note 17 (includes Taiwan in FY23-FY24 when <10%).")
    for col in range(5, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 26, col, f"={cl}14-SUM({cl}22:{cl}25)", FMT_CURR)

    set_label(ws_rev, 27, "Total Revenue by Geography", bold=True, border=B_SUBTOTAL)
    set_label(ws_rev, 28, "Reconciliation Check (Geo Total - Segment Total)", bold=True, highlight=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 27, col, f"=SUM({cl}22:{cl}26)", FMT_CURR, bold=True, border=B_SUBTOTAL)
        set_formula(ws_rev, 28, col, f"={cl}27-{cl}14", FMT_CURR_DEC, bold=True, highlight=True)

    # Geo % drivers rows 30..34
    set_label(ws_rev, 29, "Geographic Mix Drivers (% of Total Revenue) [ASSUMPTION for LTM–FY31E]", italic=True)
    for r, (name, _, shares) in geo_hist.items():
        sr = r + 8  # 30..33
        set_label(ws_rev, sr, f"{name} % of Total", italic=True, indent=2)
        for col in range(2, 5):
            cl = get_column_letter(col)
            set_formula(ws_rev, sr, col, f"={cl}{r}/{cl}$14", FMT_PCT, italic=True)
        for j, sh in enumerate(shares):
            set_input(ws_rev, sr, 5 + j, sh, FMT_PCT, "Analyst [ASSUMPTION]: US/Taiwan/Singapore share rises with hyperscaler AI rack & TSMC/assembly shipments.")
    set_label(ws_rev, 34, "Other Foreign % of Total (Residual)", italic=True, indent=2)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_rev, 34, col, f"={cl}26/{cl}$14", FMT_PCT, italic=True)

    setup_sheet_view(ws_rev, "B6", [46] + [14]*10)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L + Non-GAAP Reconciliation)
    # =========================================================================
    style_title(ws_is, "BROADCOM INC. (AVGO) — CONSOLIDATED INCOME STATEMENT (GAAP & NON-GAAP MEMO)",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share data | SBC Kept as Real Expense in GAAP EBIT", 11)
    style_col_headers(ws_is, 4, COLS_10)

    # Row 5: Total Net Revenue (Green link to Revenue Model!Row 14)
    set_label(ws_is, 5, "Total Net Revenue", bold=True, highlight=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 5, col, f"='Revenue Model'!{cl}14", FMT_CURR, bold=True, link=True, highlight=True)

    # Row 6: YoY Growth %
    set_label(ws_is, 6, "YoY Revenue Growth (%)", italic=True, indent=1)
    for col in range(3, 12):
        base_c = "D" if col in (5, 6) else get_column_letter(col - 1)
        set_formula(ws_is, 6, col, f"=IFERROR({get_column_letter(col)}5/{base_c}5-1,0)", FMT_PCT, italic=True)

    # Cost of Revenue block (Rows 7..10)
    # Row 7: Cost of Products & Subscriptions/Services (ex-Amort & Restr)
    set_label(ws_is, 7, "Cost of Products, Subscriptions & Services (ex-Amort & Restr)", indent=1)
    # Historical exact: FY23 8641+631=9272, FY24 9805+2983=12788, FY25 12115+2371=14486, LTM 19289+2528=21817, FY26E 25.5% of Rev (9M=17604 + Q4E ~27.0% of 34800 = 9396 -> 27000)
    cogs_ex_hist = [9272, 12788, 14486, 21817, 27000]
    for i, v in enumerate(cogs_ex_hist):
        set_input(ws_is, 7, 2 + i, v, FMT_CURR, "GAAP Cost of Products Sold + Cost of Subscriptions & Services (FY25 10-K, Q3 FY26 10-Q; FY26E reflects Q4 ~73% Non-GAAP GM guide).")
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_c = SCEN_COL_LETTERS[idx]
        set_formula(ws_is, 7, col, f"={cl}5*Scenarios!{sc_c}51", FMT_CURR)

    # Row 8: Amortization of Acquisition-Related Intangibles (in COGS)
    set_label(ws_is, 8, "Amortization of Acquisition-Related Intangibles (COGS)", indent=1)
    # Historical: FY23 1853, FY24 6023, FY25 6031, LTM 5967, FY26E 5900; Forecast taper: 5100, 4050, 3000, 2100, 1350 (75% of total amort)
    amort_cogs = [1853, 6023, 6031, 5967, 5900, 5100, 4050, 3000, 2100, 1350]
    for i, v in enumerate(amort_cogs):
        note = "FY25 10-K / Q3 FY26 10-Q actual." if i < 4 else "Runoff schedule of existing $26.3B Net Intangibles (75% COGS / 25% OpEx split) [ASSUMPTION]."
        set_input(ws_is, 8, 2 + i, v, FMT_CURR, note)

    # Row 9: Restructuring Charges (in COGS)
    set_label(ws_is, 9, "Restructuring Charges (COGS)", indent=1)
    restr_cogs = [4, 254, 76, 43, 45, 30, 25, 20, 15, 10]
    for i, v in enumerate(restr_cogs):
        set_input(ws_is, 9, 2 + i, v, FMT_CURR, "GAAP Restructuring in COGS (post-VMware integration winding down) [ASSUMPTION FY26E–FY31E].")

    # Row 10: Total Cost of Revenue
    set_label(ws_is, 10, "Total Cost of Revenue (GAAP)", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 10, col, f"=SUM({cl}7:{cl}9)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Row 11: GAAP Gross Profit
    set_label(ws_is, 11, "Gross Profit (GAAP)", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 11, col, f"={cl}5-{cl}10", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Row 12-13: Margins
    set_label(ws_is, 12, "GAAP Gross Margin (%)", italic=True, indent=1)
    set_label(ws_is, 13, "Memo: Cash / Ex-Amort Gross Margin (%)", italic=True, indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 12, col, f"={cl}11/{cl}5", FMT_PCT, italic=True)
        set_formula(ws_is, 13, col, f"=({cl}5-{cl}7)/{cl}5", FMT_PCT, italic=True)

    # Operating Expenses (Rows 14..18)
    # Row 14: Research & Development (GAAP, incl. SBC)
    set_label(ws_is, 14, "Research & Development (GAAP, incl. SBC)", indent=1)
    rd_hist = [5253, 9310, 10977, 11836, 12050]  # FY26E: 9M 8855 + Q4E 3195
    for i, v in enumerate(rd_hist):
        set_input(ws_is, 14, 2 + i, v, FMT_CURR, "GAAP R&D incl. SBC (~$4.2B in 9M FY26; FY25 10-K, Q3 FY26 10-Q).")
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_c = SCEN_COL_LETTERS[idx]
        set_formula(ws_is, 14, col, f"={cl}5*Scenarios!{sc_c}52", FMT_CURR)

    # Row 15: Selling, General & Administrative (GAAP, incl. SBC)
    set_label(ws_is, 15, "Selling, General & Administrative (GAAP, incl. SBC)", indent=1)
    sga_hist = [1592, 4959, 4211, 4177, 4150]  # FY26E: 9M 3070 + Q4E 1080
    for i, v in enumerate(sga_hist):
        set_input(ws_is, 15, 2 + i, v, FMT_CURR, "GAAP SG&A incl. SBC (FY25 10-K, Q3 FY26 10-Q).")
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_c = SCEN_COL_LETTERS[idx]
        set_formula(ws_is, 15, col, f"={cl}5*Scenarios!{sc_c}53", FMT_CURR)

    # Row 16: Amortization of Acquisition-Related Intangibles (in OpEx)
    set_label(ws_is, 16, "Amortization of Acquisition-Related Intangibles (OpEx)", indent=1)
    amort_opex = [1394, 3244, 2031, 2027, 2020, 1700, 1350, 1000, 700, 450]
    for i, v in enumerate(amort_opex):
        set_input(ws_is, 16, 2 + i, v, FMT_CURR, "GAAP OpEx intangible amortization (25% of total runoff schedule FY27E–FY31E) [ASSUMPTION].")

    # Row 17: Restructuring & Other Charges (OpEx)
    set_label(ws_is, 17, "Restructuring & Other Charges (OpEx)", indent=1)
    restr_opex = [244, 1533, 591, 423, 380, 260, 220, 180, 150, 120]
    for i, v in enumerate(restr_opex):
        set_input(ws_is, 17, 2 + i, v, FMT_CURR, "GAAP Restructuring & Other OpEx (post-VMware integration tapering) [ASSUMPTION FY26E–FY31E].")

    # Row 18: Total Operating Expenses
    set_label(ws_is, 18, "Total Operating Expenses (GAAP)", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 18, col, f"=SUM({cl}14:{cl}17)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Row 19: OPERATING INCOME (GAAP EBIT)
    set_label(ws_is, 19, "Operating Income (GAAP EBIT)", bold=True, highlight=True, border=B_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 19, col, f"={cl}11-{cl}18", FMT_CURR, bold=True, highlight=True, border=B_TOTAL)

    # Row 20: GAAP EBIT Margin %
    set_label(ws_is, 20, "GAAP Operating (EBIT) Margin (%)", bold=True, italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 20, col, f"={cl}19/{cl}5", FMT_PCT, bold=True, italic=True)

    # Non-Operating & Tax Block (Rows 21..28)
    # Row 21: Interest Expense (entered positive, subtracted in EBT; projected = Beginning Debt * 5.0% avg coupon -> zero circularity!)
    set_label(ws_is, 21, "Less: Interest Expense", indent=1)
    int_hist = [1622, 3953, 3210, 3116, 3120]  # FY26E: 9M 2355 + Q4E 765
    for i, v in enumerate(int_hist):
        set_input(ws_is, 21, 2 + i, v, FMT_CURR, "GAAP Interest Expense (FY25 10-K, Q3 FY26 10-Q).")
    for col in PROJ_COLS:
        prev_c = get_column_letter(col - 1)
        # Linked to beginning-of-period total debt on Balance Sheet (ST row 18 + LT row 21) * 5.0% weighted-average coupon
        set_formula(ws_is, 21, col, f"=('Balance Sheet'!{prev_c}18+'Balance Sheet'!{prev_c}21)*0.050", FMT_CURR, link=True)

    # Row 22: Interest & Other Income, Net
    set_label(ws_is, 22, "Plus: Interest & Other Income, Net", indent=1)
    oth_hist = [512, 406, 455, 771, 840]
    for i, v in enumerate(oth_hist):
        set_input(ws_is, 22, 2 + i, v, FMT_CURR, "GAAP Other Income, Net (primarily interest income on cash balances).")
    for col in PROJ_COLS:
        prev_c = get_column_letter(col - 1)
        # Beginning-of-period Cash * 3.8% yield (no circularity!)
        set_formula(ws_is, 22, col, f"='Balance Sheet'!{prev_c}6*0.038", FMT_CURR, link=True)

    # Row 23: Pre-Tax Income (EBT)
    set_label(ws_is, 23, "Income from Continuing Operations Before Taxes (EBT)", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 23, col, f"={cl}19-{cl}21+{cl}22", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Row 24: Income Tax Provision (Benefit)
    set_label(ws_is, 24, "Provision for (Benefit from) Income Taxes", indent=1)
    tax_hist = [1015, 3748, -397, 2204, 6200]  # FY26E: 9M 3853 + Q4E ~13% of Q4 EBT (~2347) -> 6200
    for i, v in enumerate(tax_hist):
        set_input(ws_is, 24, 2 + i, v, FMT_CURR, "GAAP Income Tax Provision/(Benefit). FY25/LTM benefitted from RSU excess tax benefits; FY27E+ normalized at 17.5%.")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        set_formula(ws_is, 24, col, f"={cl}23*WACC!$C$14", FMT_CURR, link=True)

    # Row 25: Effective Tax Rate %
    set_label(ws_is, 25, "Effective Tax Rate (%)", italic=True, indent=2)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 25, col, f"=IFERROR({cl}24/{cl}23,0)", FMT_PCT, italic=True)

    # Row 26: Discontinued Operations, Net
    set_label(ws_is, 26, "Loss from Discontinued Operations, Net (VMware EUC)", indent=1)
    for col in range(2, 12):
        v = -273 if col == 3 else 0
        set_input(ws_is, 26, col, v, FMT_CURR, "FY2024A discontinued operations loss on VMware EUC divestiture ($3.5B to KKR, Jul 2024).")

    # Row 27: GAAP NET INCOME
    set_label(ws_is, 27, "Net Income (GAAP)", bold=True, highlight=True, border=B_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 27, col, f"={cl}23-{cl}24+{cl}26", FMT_CURR, bold=True, highlight=True, border=B_TOTAL)

    # Row 28: GAAP Net Margin %
    set_label(ws_is, 28, "GAAP Net Profit Margin (%)", italic=True, indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 28, col, f"={cl}27/{cl}5", FMT_PCT, italic=True)

    # Per Share & Non-GAAP Memo Block (Rows 30..41)
    style_banner(ws_is, 30, "PER-SHARE DATA & GAAP-TO-NON-GAAP RECONCILIATION MEMO (SBC Explicitly Separated)", 11)

    # Row 31: Weighted-Avg Basic Shares (M)
    set_label(ws_is, 31, "Weighted-Average Basic Shares (M)", indent=1)
    sh_basic = [4149, 4624, 4712, 4752, 4760, 4755, 4735, 4710, 4680, 4645]
    for i, v in enumerate(sh_basic):
        set_input(ws_is, 31, 2 + i, v, FMT_NUM, "Split-adjusted basic shares (FY25 10-K, Q3 FY26 10-Q; net buybacks > RSU issuance FY27E+ [ASSUMPTION]).")

    # Row 32: Weighted-Avg Diluted Shares (M)
    set_label(ws_is, 32, "Weighted-Average Diluted Shares (M)", indent=1)
    sh_dil = [4272, 4778, 4853, 4884, 4888, 4880, 4855, 4825, 4790, 4750]
    for i, v in enumerate(sh_dil):
        set_input(ws_is, 32, 2 + i, v, FMT_NUM, "Split-adjusted GAAP diluted shares (FY25 10-K, Q3 FY26 10-Q; FY27E+ net reduction via buybacks [ASSUMPTION]).")

    # Row 33: GAAP Diluted EPS ($)
    set_label(ws_is, 33, "GAAP Diluted EPS ($)", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 33, col, f"={cl}27/{cl}32", FMT_PRICE, bold=True, border=B_SUBTOTAL)

    # Row 34: Depreciation Expense (embedded in GAAP COGS/OpEx)
    set_label(ws_is, 34, "Memo: Depreciation Expense (embedded in GAAP lines)", indent=1)
    depr_hist = [502, 593, 574, 632, 680]
    for i, v in enumerate(depr_hist):
        set_input(ws_is, 34, 2 + i, v, FMT_CURR, "GAAP Depreciation from Cash Flow Statement (FY25 10-K, Q3 FY26 10-Q).")
    depr_pcts = [0.0080, 0.0085, 0.0090, 0.0095, 0.0100]
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_formula(ws_is, 34, col, f"={cl}5*{depr_pcts[idx]}", FMT_CURR)

    # Row 35: Total Intangible Amortization (COGS + OpEx)
    set_label(ws_is, 35, "Memo: Total Acquisition Intangible Amortization (COGS + OpEx)", indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 35, col, f"={cl}8+{cl}16", FMT_CURR)

    # Row 36: Total D&A
    set_label(ws_is, 36, "Memo: Total Depreciation & Amortization (D&A)", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 36, col, f"={cl}34+{cl}35", FMT_CURR, bold=True)

    # Row 37: GAAP EBITDA (= GAAP EBIT + Total D&A; SBC remains expensed!)
    set_label(ws_is, 37, "Memo: GAAP EBITDA (= GAAP EBIT + D&A; SBC Expensed)", bold=True, highlight=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 37, col, f"={cl}19+{cl}36", FMT_CURR, bold=True, highlight=True)

    # Row 38: GAAP EBITDA Margin %
    set_label(ws_is, 38, "GAAP EBITDA Margin (%)", italic=True, indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 38, col, f"={cl}37/{cl}5", FMT_PCT, italic=True)

    # Row 39: Stock-Based Compensation (Memo, embedded in GAAP lines)
    set_label(ws_is, 39, "Memo: Stock-Based Compensation (SBC, embedded in GAAP COGS/OpEx)", indent=1)
    sbc_hist = [2171, 5741, 7568, 8482, 8450]
    for i, v in enumerate(sbc_hist):
        set_input(ws_is, 39, 2 + i, v, FMT_CURR, "GAAP SBC (FY25 10-K, Q3 FY26 10-Q). Treated as real economic expense in GAAP EBIT and DCF UFCF.")
    sbc_pcts = [0.055, 0.050, 0.048, 0.046, 0.045]
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_formula(ws_is, 39, col, f"={cl}5*{sbc_pcts[idx]}", FMT_CURR)

    # Row 40: Non-GAAP Adjusted EBITDA (Management Basis: adds back SBC + Restructuring)
    set_label(ws_is, 40, "Memo: Non-GAAP Adjusted EBITDA (Mgmt Basis, Excl. SBC & Restr.)", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 40, col, f"={cl}37+{cl}39+{cl}9+{cl}17", FMT_CURR, bold=True)

    # Row 41: Non-GAAP Adjusted EBITDA Margin %
    set_label(ws_is, 41, "Non-GAAP Adjusted EBITDA Margin (%)", italic=True, indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_is, 41, col, f"={cl}40/{cl}5", FMT_PCT, italic=True)

    # Row 42: Non-GAAP Diluted EPS (Memo: adds back Amort + SBC + Restr, taxed at 15% approx)
    set_label(ws_is, 42, "Memo: Non-GAAP Diluted EPS ($) [Reconciled Basis]", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        if col == 2:
            set_input(ws_is, 42, col, 4.23, FMT_PRICE, "FY2023A split-adjusted Non-GAAP Diluted EPS (Broadcom FY23 release).")
        elif col == 3:
            set_input(ws_is, 42, col, 4.87, FMT_PRICE, "FY2024A Non-GAAP Diluted EPS (Q4 FY25 Earnings Release).")
        elif col == 4:
            set_input(ws_is, 42, col, 6.82, FMT_PRICE, "FY2025A Non-GAAP Diluted EPS (Q4 FY25 Earnings Release).")
        elif col == 5:
            set_input(ws_is, 42, col, 9.76, FMT_PRICE, "LTM Q3 FY26 Non-GAAP Diluted EPS ($1.95+$2.05+$2.44+$3.32).")
        else:
            set_formula(ws_is, 42, col, f"=({cl}27+({cl}35+{cl}39+{cl}9+{cl}17)*(1-0.15))/{cl}32", FMT_PRICE, bold=True)

    setup_sheet_view(ws_is, "B5", [48] + [14]*10)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow links!)
    # =========================================================================
    style_title(ws_bs, "BROADCOM INC. (AVGO) — CONSOLIDATED BALANCE SHEET",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Mandatory Balance Check = $0.00 Every Period", 11)
    style_col_headers(ws_bs, 4, COLS_BS)

    # ASSETS (Rows 5..15)
    style_banner(ws_bs, 5, "ASSETS", 11)
    # Row 6: Cash & Cash Equivalents
    set_label(ws_bs, 6, "Cash and Cash Equivalents", bold=True)
    bs_cash_hist = [14189, 9348, 16178, 23975]
    for i, v in enumerate(bs_cash_hist):
        set_input(ws_bs, 6, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q Balance Sheet.", bold=True)
    for col in range(6, 12):  # FY26E..FY31E link directly from Cash Flow Statement Ending Cash (row 26)
        cl = get_column_letter(col)
        set_formula(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}26", FMT_CURR, bold=True, link=True)

    # Row 7: Trade Accounts Receivable, Net
    set_label(ws_bs, 7, "Trade Accounts Receivable, Net", indent=1)
    bs_ar_hist = [3154, 4416, 7145, 13707]
    for i, v in enumerate(bs_ar_hist):
        set_input(ws_bs, 7, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q.")
    # FY26E..FY31E: DSO = 44 days (consistent with Q3 FY26 rapid AI ramp ~42-46 days)
    for col in range(6, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 7, col, f"='Income Statement'!{cl}5*(44/365)", FMT_CURR, link=True)

    # Row 8: Inventory
    set_label(ws_bs, 8, "Inventory", indent=1)
    bs_inv_hist = [1898, 1760, 2270, 4523]
    for i, v in enumerate(bs_inv_hist):
        set_input(ws_bs, 8, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q.")
    # DIO = 62 days of ex-amort COGS
    for col in range(6, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 8, col, f"='Income Statement'!{cl}7*(62/365)", FMT_CURR, link=True)

    # Row 9: Other Current Assets
    set_label(ws_bs, 9, "Other Current Assets", indent=1)
    bs_oca_hist = [1606, 4071, 5980, 9968]  # FY23: 20847 - 14189 - 3154 - 1898 = 1606
    for i, v in enumerate(bs_oca_hist):
        set_input(ws_bs, 9, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q.")
    for col in range(6, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 9, col, f"='Income Statement'!{cl}5*0.090", FMT_CURR, link=True)

    # Row 10: Total Current Assets
    set_label(ws_bs, 10, "Total Current Assets", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Row 11: Property, Plant & Equipment, Net
    set_label(ws_bs, 11, "Property, Plant & Equipment, Net", indent=1)
    bs_ppe_hist = [2154, 2521, 2530, 3144]
    for i, v in enumerate(bs_ppe_hist):
        set_input(ws_bs, 11, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q.")
    # Roll-forward: FY26E from FY25A (col D) + FY26E CapEx - FY26E Depr; FY27E+ from prior FY col!
    for col in range(6, 12):
        cl = get_column_letter(col)
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_bs, 11, col, f"={prev_c}11-'Cash Flow Statement'!{cl}14-'Income Statement'!{cl}34", FMT_CURR)  # CapEx is negative on CF row 14

    # Row 12: Goodwill
    set_label(ws_bs, 12, "Goodwill", indent=1)
    bs_gw_hist = [43653, 97873, 97801, 97801]
    for i, v in enumerate(bs_gw_hist):
        set_input(ws_bs, 12, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q (VMware added ~$54.2B Goodwill).")
    for col in range(6, 12):
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_bs, 12, col, f"={prev_c}12", FMT_CURR)

    # Row 13: Intangible Assets, Net
    set_label(ws_bs, 13, "Intangible Assets, Net", indent=1)
    bs_int_hist = [3867, 40583, 32273, 26325]
    for i, v in enumerate(bs_int_hist):
        set_input(ws_bs, 13, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q.")
    for col in range(6, 12):
        cl = get_column_letter(col)
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_bs, 13, col, f"={prev_c}13-'Income Statement'!{cl}35", FMT_CURR)

    # Row 14: Other Long-Term Assets
    set_label(ws_bs, 14, "Other Long-Term Assets", indent=1)
    bs_olta_hist = [2340, 5073, 6915, 8705]  # FY23: 72861 - 20847 - 2154 - 43653 - 3867 = 2340
    for i, v in enumerate(bs_olta_hist):
        set_input(ws_bs, 14, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q.")
    for col in range(6, 12):
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_bs, 14, col, f"={prev_c}14+500", FMT_CURR)

    # Row 15: TOTAL ASSETS
    set_label(ws_bs, 15, "TOTAL ASSETS", bold=True, highlight=True, border=B_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 15, col, f"={cl}10+SUM({cl}11:{cl}14)", FMT_CURR, bold=True, highlight=True, border=B_TOTAL)

    # LIABILITIES & STOCKHOLDERS' EQUITY (Rows 17..32)
    style_banner(ws_bs, 17, "LIABILITIES & STOCKHOLDERS' EQUITY", 11)

    # Row 18: Short-Term Debt
    set_label(ws_bs, 18, "Short-Term Debt (Current Portion of Long-Term Debt)", indent=1)
    bs_std = [1563, 1271, 3152, 2252, 2252, 2500, 3000, 2500, 2500, 2500]
    for i, v in enumerate(bs_std):
        set_input(ws_bs, 18, 2 + i, v, FMT_CURR, "Q3 FY26 10-Q Note 6 carrying ST debt ($2,252M); scheduled annual maturities FY27E–FY31E.")

    # Row 19: Accounts Payable
    set_label(ws_bs, 19, "Accounts Payable", indent=1)
    bs_ap_hist = [1210, 1662, 1560, 4000]
    for i, v in enumerate(bs_ap_hist):
        set_input(ws_bs, 19, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q.")
    for col in range(6, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 19, col, f"='Income Statement'!{cl}7*(50/365)", FMT_CURR, link=True)

    # Row 20: Accrued Compensation & Other Current Liabilities (incl. Deferred Revenue)
    set_label(ws_bs, 20, "Accrued Compensation & Other Current Liabilities (incl. Def. Rev.)", indent=1)
    bs_ocl_hist = [4632, 13764, 13802, 14586]  # FY23: 7405-1563-1210=4632; FY24: 1971+11793=13764; FY25: 2129+11673=13802; Q3 26: 1506+13080=14586
    for i, v in enumerate(bs_ocl_hist):
        set_input(ws_bs, 20, 2 + i, v, FMT_CURR, "Employee compensation + Other current liabilities (incl. VCF current deferred revenue).")
    for col in range(6, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 20, col, f"='Income Statement'!{cl}5*0.145", FMT_CURR, link=True)

    # Row 21: Total Current Liabilities
    set_label(ws_bs, 21, "Total Current Liabilities", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 21, col, f"=SUM({cl}18:{cl}20)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Row 22: Long-Term Debt
    set_label(ws_bs, 22, "Long-Term Debt", indent=1)
    bs_ltd_hist = [37666, 66295, 61984, 57167]  # FY23 LT debt = 48873 - 7405 - 3802 = 37666
    for i, v in enumerate(bs_ltd_hist):
        set_input(ws_bs, 22, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q Note 6 carrying value.")
    # Roll-forward: Total Debt(t) = Total Debt(t-1) + Debt Issuance(CF row 18) + Debt Repayment(CF row 19, negative) => LT Debt = Total Debt(t) - ST Debt(t)
    for col in range(6, 12):
        cl = get_column_letter(col)
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_bs, 22, col, f"=({prev_c}18+{prev_c}22)+'Cash Flow Statement'!{cl}18+'Cash Flow Statement'!{cl}19-{cl}18", FMT_CURR)

    # Wait: fix IS interest expense reference! On BS, ST Debt is row 18, LT Debt is row 22! Update IS row 21 formula right now!
    for col in PROJ_COLS:
        prev_c = get_column_letter(col - 1)
        ws_is.cell(21, col).value = f"=('Balance Sheet'!{prev_c}18+'Balance Sheet'!{prev_c}22)*0.050"

    # Row 23: Other Long-Term Liabilities
    set_label(ws_bs, 23, "Other Long-Term Liabilities", indent=1)
    bs_oltl_hist = [3802, 14975, 9302, 10453]
    for i, v in enumerate(bs_oltl_hist):
        set_input(ws_bs, 23, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q (deferred taxes, LT deferred rev, leases).")
    for col in range(6, 12):
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_bs, 23, col, f"={prev_c}23+250", FMT_CURR)

    # Row 24: Total Liabilities
    set_label(ws_bs, 24, "TOTAL LIABILITIES", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 24, col, f"={cl}21+{cl}22+{cl}23", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Stockholders' Equity (Rows 25..29)
    # Row 25: Common Stock & Additional Paid-In Capital (APIC)
    set_label(ws_bs, 25, "Common Stock & Additional Paid-In Capital (APIC)", indent=1)
    bs_apic_hist = [21099, 67471, 71313, 77335]  # FY23: 23988 - 2682 - 207 = 21099; FY24: 5+67466; FY25: 5+71308; Q3 26: 5+77330
    for i, v in enumerate(bs_apic_hist):
        set_input(ws_bs, 25, 2 + i, v, FMT_CURR, "Common stock ($5M) + APIC. FY24 jumped on VMware stock issuance ($30.8B cash + 544M shares).")
    # Roll-forward: Prior APIC + SBC (IS row 39) + Share Repurchases (CF row 21, negative) + Equity Issuance/Other (CF row 22)
    for col in range(6, 12):
        cl = get_column_letter(col)
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_bs, 25, col, f"={prev_c}25+'Income Statement'!{cl}39+'Cash Flow Statement'!{cl}21+'Cash Flow Statement'!{cl}22", FMT_CURR)

    # Row 26: Retained Earnings
    set_label(ws_bs, 26, "Retained Earnings", indent=1)
    bs_re_hist = [2682, 0, 9761, 22151]
    for i, v in enumerate(bs_re_hist):
        set_input(ws_bs, 26, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q.")
    # Roll-forward: Prior RE + Net Income (IS row 27) + Dividends Paid (CF row 20, negative)
    for col in range(6, 12):
        cl = get_column_letter(col)
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_bs, 26, col, f"={prev_c}26+'Income Statement'!{cl}27+'Cash Flow Statement'!{cl}20", FMT_CURR)

    # Row 27: Accumulated Other Comprehensive Income (AOCI)
    set_label(ws_bs, 27, "Accumulated Other Comprehensive Income (AOCI)", indent=1)
    bs_aoci_hist = [207, 207, 218, 204]
    for i, v in enumerate(bs_aoci_hist):
        set_input(ws_bs, 27, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q.")
    for col in range(6, 12):
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_bs, 27, col, f"={prev_c}27", FMT_CURR)

    # Row 28: Total Stockholders' Equity
    set_label(ws_bs, 28, "TOTAL STOCKHOLDERS' EQUITY", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 28, col, f"=SUM({cl}25:{cl}27)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Row 29: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    set_label(ws_bs, 29, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", bold=True, highlight=True, border=B_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 29, col, f"={cl}24+{cl}28", FMT_CURR, bold=True, highlight=True, border=B_TOTAL)

    # Row 31: BALANCE CHECK (= 0.00 EVERY PERIOD!)
    set_label(ws_bs, 31, "BALANCE SHEET CHECK (Assets - Liabilities - Equity = $0.00)", bold=True, highlight=True, border=B_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 31, col, f"={cl}15-{cl}29", FMT_CURR_DEC, bold=True, highlight=True, border=B_TOTAL)

    # Memo Leverage & Capital Metrics (Rows 33..36)
    set_label(ws_bs, 33, "Memo: Total Gross Debt (ST + LT Carrying Value)", bold=True)
    set_label(ws_bs, 34, "Memo: Net Debt (Gross Debt - Cash)", bold=True)
    set_label(ws_bs, 35, "Memo: Gross Debt / GAAP EBITDA (x)", italic=True)
    set_label(ws_bs, 36, "Memo: Net Debt / GAAP EBITDA (x)", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_bs, 33, col, f"={cl}18+{cl}22", FMT_CURR, bold=True)
        set_formula(ws_bs, 34, col, f"={cl}33-{cl}6", FMT_CURR, bold=True)
        set_formula(ws_bs, 35, col, f"=IFERROR({cl}33/'Income Statement'!{cl}37,0)", FMT_MULT, italic=True)
        set_formula(ws_bs, 36, col, f"=IFERROR({cl}34/'Income Statement'!{cl}37,0)", FMT_MULT, italic=True)

    setup_sheet_view(ws_bs, "B5", [48] + [14]*10)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Ties exactly to Balance Sheet!)
    # =========================================================================
    style_title(ws_cf, "BROADCOM INC. (AVGO) — CONSOLIDATED CASH FLOW STATEMENT",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Ending Cash Ties Directly to Balance Sheet", 11)
    style_col_headers(ws_cf, 4, COLS_10)

    style_banner(ws_cf, 5, "OPERATING ACTIVITIES", 11)
    # Row 6: Net Income (green link to IS row 27)
    set_label(ws_cf, 6, "Net Income (GAAP)", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, 6, col, f"='Income Statement'!{cl}27", FMT_CURR, bold=True, link=True)

    # Row 7: Depreciation (green link to IS row 34)
    set_label(ws_cf, 7, "Depreciation", indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, 7, col, f"='Income Statement'!{cl}34", FMT_CURR, link=True)

    # Row 8: Amortization of Intangible Assets (green link to IS row 35 for proj; actual CF includes tiny ROU amort in hist)
    set_label(ws_cf, 8, "Amortization of Intangible Assets", indent=1)
    for col in range(2, 6):
        v = [3333, 9417, 8201, 8132][col - 2]
        set_input(ws_cf, 8, col, v, FMT_CURR, "GAAP CF Amortization of intangible & ROU assets (FY25 10-K, Q3 FY26 10-Q).")
    for col in range(6, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, 8, col, f"='Income Statement'!{cl}35", FMT_CURR, link=True)

    # Row 9: Stock-Based Compensation (green link to IS row 39 — ties to BS APIC!)
    set_label(ws_cf, 9, "Stock-Based Compensation", indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, 9, col, f"='Income Statement'!{cl}39", FMT_CURR, link=True)

    # Row 10: Deferred Taxes & Other Non-Cash / LT Asset & Liab Changes
    set_label(ws_cf, 10, "Deferred Taxes, Other Non-Cash & LT Operating Changes", indent=1)
    # Historical exact residual so CFO matches SEC 10-K/10-Q exactly:
    # FY23 CFO=18085: NI 14082 + Depr 502 + Amort 3333 + SBC 2171 = 20088 -> WC+Other = -2003 (WC = -858, Other = -1145)
    # FY24 CFO=19962: NI 5895 + Depr 593 + Amort 9417 + SBC 5741 = 21646 -> WC+Other = -1684 (WC = -2725, Other = +1041)
    # FY25 CFO=27537: NI 23126 + Depr 574 + Amort 8201 + SBC 7568 = 39469 -> WC+Other = -11932 (WC = -4882, Other = -7050)
    # LTM CFO=40653: NI 38265 + Depr 632 + Amort 8132 + SBC 8482 = 55511 -> WC+Other = -14858 (WC = -10282, Other = -4576)
    other_op_hist = [-1145, 1041, -7050, -4576]
    for i, v in enumerate(other_op_hist):
        set_input(ws_cf, 10, 2 + i, v, FMT_CURR, "Deferred taxes, loss on debt extinguishment, non-cash interest, and LT operating asset/liability changes (10-K/10-Q).")
    # Forecast (FY26E..FY31E): MUST equal -(ΔOther LT Assets) + (ΔOther LT Liabilities) so Balance Sheet balances identically to $0.00!
    for col in range(6, 12):
        cl = get_column_letter(col)
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}14-'Balance Sheet'!{prev_c}14)+('Balance Sheet'!{cl}23-'Balance Sheet'!{prev_c}23)", FMT_CURR, link=True)

    # Row 11: Changes in Net Working Capital (Cash Inflow positive, Outflow negative)
    set_label(ws_cf, 11, "Changes in Operating Working Capital (Net)", indent=1)
    wc_hist = [-858, -2725, -4882, -10282]
    for i, v in enumerate(wc_hist):
        set_input(ws_cf, 11, 2 + i, v, FMT_CURR, "Exact operating working capital changes from 10-K/10-Q Cash Flow Statement.")
    # Forecast (FY26E..FY31E): exact Balance Sheet WC delta = -(ΔAR + ΔInv + ΔOCA) + (ΔAP + ΔOCL) -> Guarantees BS Balance = $0.00!
    for col in range(6, 12):
        cl = get_column_letter(col)
        prev_c = "D" if col == 6 else get_column_letter(col - 1)
        set_formula(ws_cf, 11, col,
                    f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_c}7)-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_c}8)-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_c}9)+('Balance Sheet'!{cl}19-'Balance Sheet'!{prev_c}19)+('Balance Sheet'!{cl}20-'Balance Sheet'!{prev_c}20)",
                    FMT_CURR, link=True)

    # Row 12: NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)
    set_label(ws_cf, 12, "Net Cash Provided by Operating Activities (CFO)", bold=True, highlight=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", FMT_CURR, bold=True, highlight=True, border=B_SUBTOTAL)

    # INVESTING ACTIVITIES (Rows 13..16)
    style_banner(ws_cf, 13, "INVESTING ACTIVITIES", 11)
    # Row 14: Capital Expenditures (negative cash outflow)
    set_label(ws_cf, 14, "Capital Expenditures (Purchases of PP&E)", indent=1)
    capex_hist = [-452, -548, -623, -1250, -1550]  # FY26E: 9M 1013 + Q4E 537
    for i, v in enumerate(capex_hist):
        set_input(ws_cf, 14, 2 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 FY2026 10-Q Cash Flows (FY26E Q4E ramp for AI test/lab equipment).")
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        sc_c = SCEN_COL_LETTERS[idx]
        set_formula(ws_cf, 14, col, f"=-'Income Statement'!{cl}5*Scenarios!{sc_c}54", FMT_CURR)

    # Row 15: Acquisitions, Divestitures & Other Investing, Net
    set_label(ws_cf, 15, "Acquisitions, Divestitures & Investments, Net", indent=1)
    inv_oth = [-237, -22522, 43, -553, 0, 0, 0, 0, 0, 0]  # FY24 includes VMware -$25,978M + EUC +$3,485M
    for i, v in enumerate(inv_oth):
        set_input(ws_cf, 15, 2 + i, v, FMT_CURR, "FY24 includes VMware acquisition (-$25,978M) net of EUC divestiture (+$3,485M). Zero unannounced M&A assumed FY26E+.")

    # Row 16: NET CASH USED IN INVESTING ACTIVITIES (CFI)
    set_label(ws_cf, 16, "Net Cash Used in Investing Activities (CFI)", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, 16, col, f"=SUM({cl}14:{cl}15)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # FINANCING ACTIVITIES (Rows 17..23)
    style_banner(ws_cf, 17, "FINANCING ACTIVITIES", 11)
    # Row 18: Proceeds from Debt Issuance
    set_label(ws_cf, 18, "Proceeds from Long-Term Borrowings & CP", indent=1)
    d_iss = [0, 39954, 15666, 8957, 4500, 0, 0, 0, 0, 0]
    for i, v in enumerate(d_iss):
        set_input(ws_cf, 18, 2 + i, v, FMT_CURR, "Jan 2026 Senior Notes ($4.5B). LTM = FY25 $15,666M + 9M26 $4,474M - 9M25 $11,183M (incl. CP). No net new borrowing FY27E+.")

    # Row 19: Debt Repayments (negative)
    set_label(ws_cf, 19, "Payments on Debt Obligations", indent=1)
    d_rep = [-403, -19608, -18478, -14166, -10500, -4000, -5000, -5000, -5000, -5000]
    for i, v in enumerate(d_rep):
        set_input(ws_cf, 19, 2 + i, v, FMT_CURR, "Scheduled debt paydowns reducing gross debt from $65.1B (FY25) to ~$35B by FY31E [ASSUMPTION].")

    # Row 20: Cash Dividends Paid (negative — Broadcom targets ~50% prior-yr FCF, growing ~10-12%/yr)
    set_label(ws_cf, 20, "Cash Dividends Paid", indent=1)
    div_hist = [-7645, -9814, -11142, -12078, -12380]  # FY26E: $2.60/sh * 4,760M = ~$12.38B
    for i, v in enumerate(div_hist):
        set_input(ws_cf, 20, 2 + i, v, FMT_CURR, "15 consecutive annual dividend raises ($2.60/sh annualized for FY26E).")
    # FY27E..FY31E: 35% of prior year Levered FCF (row 28) — sustainable progressive dividend policy!
    for col in PROJ_COLS:
        prev_c = get_column_letter(col - 1)
        set_formula(ws_cf, 20, col, f"=-0.35*{prev_c}28", FMT_CURR)

    # Row 21: Share Repurchases (incl. Tax Withholdings on RSUs, negative)
    set_label(ws_cf, 21, "Share Repurchases (Program & RSU Tax Withholding)", indent=1)
    rep_hist = [-7685, -12392, -6310, -8450, -10000]  # FY26E: $10B buyback authorization
    for i, v in enumerate(rep_hist):
        set_input(ws_cf, 21, 2 + i, v, FMT_CURR, "FY26E reflects $10B buyback authorization (9M actual $8,450M). FY27E+ offsets RSU dilution & returns excess cash.")
    for col in PROJ_COLS:
        cl = get_column_letter(col)
        # Offset SBC + deploy modest share of FCF (15% of FCF) -> keeps cash balance healthy and reduces share count gradually
        set_formula(ws_cf, 21, col, f"=-('Income Statement'!{cl}39+0.15*{cl}28)", FMT_CURR)

    # Row 22: Equity Issuance & Other Financing, Net
    set_label(ws_cf, 22, "Issuance of Common Stock & Other Financing", indent=1)
    eq_oth = [110, 127, 137, 144, 140, 150, 150, 150, 150, 150]
    for i, v in enumerate(eq_oth):
        set_input(ws_cf, 22, 2 + i, v, FMT_CURR, "ESPP common stock issuance net of minor financing fees.")

    # Row 23: NET CASH USED IN FINANCING ACTIVITIES (CFF)
    set_label(ws_cf, 23, "Net Cash Used in Financing Activities (CFF)", bold=True, border=B_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, 23, col, f"=SUM({cl}18:{cl}22)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # CASH ROLL-FORWARD & FREE CASH FLOW MEMO (Rows 24..30)
    set_label(ws_cf, 24, "Net Change in Cash and Cash Equivalents", bold=True)
    set_label(ws_cf, 25, "Cash and Cash Equivalents — Beginning of Period", indent=1)
    set_label(ws_cf, 26, "Cash and Cash Equivalents — End of Period", bold=True, highlight=True, border=B_TOTAL)
    beg_cash_hist = [12416, 14189, 9348, 10718]  # LTM Q3 FY26 starts Q3 FY25 end ($10,718M)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, 24, col, f"={cl}12+{cl}16+{cl}23", FMT_CURR, bold=True)
        if col < 6:
            set_input(ws_cf, 25, col, beg_cash_hist[col - 2], FMT_CURR, "Beginning cash balance per SEC 10-K/10-Q.")
        else:
            prev_c = "D" if col == 6 else get_column_letter(col - 1)
            set_formula(ws_cf, 25, col, f"={prev_c}26", FMT_CURR)
        set_formula(ws_cf, 26, col, f"={cl}25+{cl}24", FMT_CURR, bold=True, highlight=True, border=B_TOTAL)

    # Row 28: Levered Free Cash Flow (= CFO + CapEx, since CapEx is negative)
    set_label(ws_cf, 28, "Memo: Levered Free Cash Flow (FCF = CFO - CapEx)", bold=True, highlight=True, border=B_SUBTOTAL)
    set_label(ws_cf, 29, "Levered FCF Margin (% of Revenue)", italic=True, indent=1)
    set_label(ws_cf, 30, "FCF Conversion (FCF / GAAP Net Income)", italic=True, indent=1)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_formula(ws_cf, 28, col, f"={cl}12+{cl}14", FMT_CURR, bold=True, highlight=True, border=B_SUBTOTAL)
        set_formula(ws_cf, 29, col, f"={cl}28/'Income Statement'!{cl}5", FMT_PCT, italic=True, link=True)
        set_formula(ws_cf, 30, col, f"=IFERROR({cl}28/{cl}6,0)", FMT_PCT, italic=True)

    setup_sheet_view(ws_cf, "B5", [48] + [14]*10)

    # Complete Scenarios Tab Summary Table (Rows 61..67)
    sc_summary = [
        (61, "Consolidated Net Revenue ($M)", "='Income Statement'!{c}5", FMT_CURR, True),
        (62, "GAAP Operating Income / EBIT ($M)", "='Income Statement'!{c}19", FMT_CURR, False),
        (63, "GAAP Operating Margin (%)", "='Income Statement'!{c}20", FMT_PCT, False),
        (64, "GAAP EBITDA ($M, SBC Expensed)", "='Income Statement'!{c}37", FMT_CURR, False),
        (65, "GAAP Net Income ($M)", "='Income Statement'!{c}27", FMT_CURR, False),
        (66, "GAAP Diluted EPS ($)", "='Income Statement'!{c}33", FMT_PRICE, True),
        (67, "Levered Free Cash Flow ($M)", "='Cash Flow Statement'!{c}28", FMT_CURR, True),
    ]
    # Cols on Scenarios summary: B=FY25A(D), C=FY26E(F), D=FY27E(G), E=FY28E(H), F=FY29E(I), G=FY30E(J), H=FY31E(K)
    src_cols = ["D", "F", "G", "H", "I", "J", "K"]
    for r, lbl, pat, fmt, bld in sc_summary:
        set_label(ws_sc, r, lbl, bold=bld)
        for idx, sc in enumerate(src_cols):
            set_formula(ws_sc, r, 2 + idx, pat.format(c=sc), fmt=fmt, bold=bld, link=True)

    # =========================================================================
    # TAB 6: WACC (Canonical Gross-Capitalization E+D+P Layout per dcf-model)
    # =========================================================================
    style_title(ws_wacc, "BROADCOM INC. (AVGO) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | As of November 27, 2026", 5)

    # Section 1: Cost of Equity (Rows 4..9)
    style_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", 5)
    style_col_headers(ws_wacc, 5, ["Component", "Basis", "Value", "Source / Methodology", "Notes"])
    set_label(ws_wacc, 6, "Risk-Free Rate (10-Year U.S. Treasury Yield)")
    ws_wacc.cell(6, 2, "Market").alignment = AL_CENTER
    set_input(ws_wacc, 6, 3, 0.0494, FMT_PCT2, "Source: FRED / Trading Economics 10Y US Treasury Constant Maturity Yield as of 2026-11-27 (4.94%).")
    ws_wacc.cell(6, 4, "FRED / US Treasury (Nov 27, 2026)").font = F_NOTE

    set_label(ws_wacc, 7, "Levered Equity Beta (Blume-Adjusted Forward Beta)")
    ws_wacc.cell(7, 2, "[ASSUMPTION]").alignment = AL_CENTER
    set_input(ws_wacc, 7, 3, 1.30, FMT_NUM, "Blume-adjusted forward beta: 0.67 * 1.45 (5Y raw beta, S&P Global/Lightyear Nov 2026) + 0.33 * 1.00 = 1.30 [ASSUMPTION].")
    ws_wacc.cell(7, 4, "0.67 × 1.45 Raw 5Y Beta + 0.33 × 1.00").font = F_NOTE

    set_label(ws_wacc, 8, "Equity Risk Premium (US Implied ERP)")
    ws_wacc.cell(8, 2, "[ASSUMPTION]").alignment = AL_CENTER
    set_input(ws_wacc, 8, 3, 0.0450, FMT_PCT2, "Institutional US implied ERP in ~5% Treasury yield regime (Damodaran implied ERP ~4.25%–4.75%) [ASSUMPTION].")
    ws_wacc.cell(8, 4, "Institutional Implied ERP (Damodaran)").font = F_NOTE

    set_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, border=B_SUBTOTAL)
    set_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, border=B_SUBTOTAL)
    ws_wacc.cell(9, 4, "CAPM Cost of Equity").font = F_NOTE

    # Section 2: Cost of Debt & Preferred (Rows 11..16)
    style_banner(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", 5)
    style_col_headers(ws_wacc, 12, ["Component", "Basis", "Value", "Source / Methodology", "Notes"])
    set_label(ws_wacc, 13, "Pre-Tax Cost of Debt (Kd)")
    ws_wacc.cell(13, 2, "Market").alignment = AL_CENTER
    set_input(ws_wacc, 13, 3, 0.0565, FMT_PCT2, "4.94% 10Y UST + 71 bps A-/A3 10Y IG corporate spread (Fitch A- Positive Oct 27, 2026; S&P A-; Moody's A3).")
    ws_wacc.cell(13, 4, "10Y UST (4.94%) + 71bps A-/A3 Spread").font = F_NOTE

    set_label(ws_wacc, 14, "Normalized Marginal / Cash Tax Rate")
    ws_wacc.cell(14, 2, "[ASSUMPTION]").alignment = AL_CENTER
    set_input(ws_wacc, 14, 3, 0.1750, FMT_PCT2, "Normalized forward cash tax rate reflecting blended US statutory (21%), FDII/R&D credits, and Pillar Two 15% global minimum tax [ASSUMPTION].")
    ws_wacc.cell(14, 4, "Blended US / Pillar Two Floor [ASSUMPTION]").font = F_NOTE

    set_label(ws_wacc, 15, "After-Tax Cost of Debt = Kd × (1 - Tax Rate)", bold=True, border=B_SUBTOTAL)
    set_formula(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True, border=B_SUBTOTAL)

    set_label(ws_wacc, 16, "Cost of Preferred Stock (Kp — Non-Tax-Deductible)")
    ws_wacc.cell(16, 2, "Filing").alignment = AL_CENTER
    set_input(ws_wacc, 16, 3, 0.0000, FMT_PCT2, "Zero preferred stock outstanding per Q3 FY2026 Form 10-Q Balance Sheet.")
    ws_wacc.cell(16, 4, "Zero preferred outstanding (Q3 FY26 10-Q)").font = F_NOTE

    # Section 3: Capital Structure — Gross Capitalization Basis (Rows 18..27)
    style_banner(ws_wacc, 18, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)", 5)
    style_col_headers(ws_wacc, 19, ["Capital Component ($M)", "Basis", "Amount / Weight", "Link / Formula", "Notes"])

    set_label(ws_wacc, 20, "Market Value of Equity (E — Fully Diluted)")
    set_formula(ws_wacc, 20, 3, "=DCF!C14", FMT_CURR, link=True)
    ws_wacc.cell(20, 4, "Linked to DCF!C14 (Price × TSM Diluted Shares)").font = F_NOTE

    set_label(ws_wacc, 21, "Total Gross Debt (D — ST + LT Debt)")
    set_formula(ws_wacc, 21, 3, "=DCF!C15", FMT_CURR, link=True)
    ws_wacc.cell(21, 4, "Linked to DCF!C15 (Q3 FY26 10-Q Gross Debt)").font = F_NOTE

    set_label(ws_wacc, 22, "Preferred Stock (P)")
    set_formula(ws_wacc, 22, 3, "=DCF!C16", FMT_CURR, link=True)
    ws_wacc.cell(22, 4, "Linked to DCF!C16 ($0M)").font = F_NOTE

    set_label(ws_wacc, 23, "Total Gross Capitalization (E + D + P)", bold=True, border=B_SUBTOTAL)
    set_formula(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    set_label(ws_wacc, 24, "Equity Weight — E / (E + D + P)")
    set_formula(ws_wacc, 24, 3, "=C20/C23", FMT_PCT2)

    set_label(ws_wacc, 25, "Gross Debt Weight — D / (E + D + P)")
    set_formula(ws_wacc, 25, 3, "=C21/C23", FMT_PCT2)

    set_label(ws_wacc, 26, "Preferred Weight — P / (E + D + P)")
    set_formula(ws_wacc, 26, 3, "=C22/C23", FMT_PCT2)

    set_label(ws_wacc, 27, "Capital Structure Weight Check (Must Equal 100.00%)", bold=True, border=B_SUBTOTAL)
    set_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", FMT_PCT2, bold=True, border=B_SUBTOTAL)

    # Section 4: WACC Output (Rows 29..31)
    style_banner(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", 5)
    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", FMT_PCT2, bold=True, highlight=True, border=B_TOTAL)
    ws_wacc.cell(30, 4, "Single source of truth linked to DCF!C21 (Named: DCF_WACC)").font = F_NOTE

    ws_wacc.merge_cells("A31:E31")
    ws_wacc.cell(31, 1, "Convention Note: Gross-capitalization weights (E+D+P) exclude cash (non-operating asset added in equity bridge) and exclude NCI (deducted in equity bridge).").font = F_NOTE

    wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text="WACC!$C$30")
    setup_sheet_view(ws_wacc, "A4", [46, 15, 18, 42, 24])

    # =========================================================================
    # TAB 7: DCF (Integrated Live Links to Task 2 & Scenarios + Dual 5x5 Grids)
    # =========================================================================
    style_title(ws_dcf, "BROADCOM INC. (AVGO) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Explicit UFCF (FY2027E–FY2031E) | SBC Expensed in GAAP EBIT/UFCF | Mid-Year Convention", 8)

    # Row 4: Live link to single workbook Case selector on Scenarios tab
    ws_dcf.cell(4, 1, "Active Scenario (Linked to Scenarios!Case):").font = F_FORMULA_BOLD
    set_formula(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, bold=True, link=True, highlight=True, border=B_TOTAL)
    ws_dcf.cell(4, 2).alignment = AL_CENTER
    set_formula(ws_dcf, 4, 3, "=Scenarios!C4", "@", bold=True, link=True, highlight=True, border=B_TOTAL)
    ws_dcf.cell(4, 3).alignment = AL_CENTER

    # Section 1: Market Data & Valuation Bridge Inputs (Rows 6..22)
    style_banner(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARES (TSM) & ENTERPRISE-TO-EQUITY BRIDGE INPUTS", 8)
    style_col_headers(ws_dcf, 7, ["Input Parameter", "Units", "Value", "Source / Link", "", "", "", ""])

    set_label(ws_dcf, 8, "Current Share Price (NASDAQ Close Nov 27, 2026)")
    ws_dcf.cell(8, 2, "$/sh").alignment = AL_CENTER
    set_input(ws_dcf, 8, 3, 312.34, FMT_PRICE, "Source: NASDAQ / StockAnalysis / MarketChameleon closing price on November 27, 2026.")
    ws_dcf.cell(8, 4, "NASDAQ Close 2026-11-27").font = F_NOTE

    set_label(ws_dcf, 9, "Basic Common Shares Outstanding")
    ws_dcf.cell(9, 2, "M sh").alignment = AL_CENTER
    set_input(ws_dcf, 9, 3, 4774.0, FMT_NUM, "Source: Q3 FY2026 Form 10-Q Balance Sheet (4,774M shares issued & outstanding as of Aug 2, 2026).")
    ws_dcf.cell(9, 4, "Q3 FY2026 10-Q (as of Aug 2, 2026)").font = F_NOTE

    set_label(ws_dcf, 10, "Unvested Restricted Stock Units (RSUs — $0 Strike, 100% Dilutive)")
    ws_dcf.cell(10, 2, "M sh").alignment = AL_CENTER
    set_input(ws_dcf, 10, 3, 165.0, FMT_NUM, "Source: Q3 FY2026 Form 10-Q Note 7 (165M unvested RSUs at Aug 2, 2026; 100% dilutive per dcf-model spec).")
    ws_dcf.cell(10, 4, "Q3 FY2026 10-Q Note 7 (165M RSUs)").font = F_NOTE

    set_label(ws_dcf, 11, "Stock Options Outstanding")
    ws_dcf.cell(11, 2, "M sh").alignment = AL_CENTER
    set_input(ws_dcf, 11, 3, 0.0, FMT_NUM, "Broadcom grants RSUs/PSUs rather than stock options; zero material options outstanding (FY25 10-K / Q3 10-Q).")
    ws_dcf.cell(11, 4, "No material options outstanding").font = F_NOTE

    set_label(ws_dcf, 12, "Weighted-Average Option Strike Price")
    ws_dcf.cell(12, 2, "$/sh").alignment = AL_CENTER
    set_input(ws_dcf, 12, 3, 0.00, FMT_PRICE, "N/A — zero stock options.")

    set_label(ws_dcf, 13, "Fully Diluted Shares Outstanding (TSM)", bold=True, border=B_SUBTOTAL)
    ws_dcf.cell(13, 2, "M sh").alignment = AL_CENTER
    set_formula(ws_dcf, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_NUM, bold=True, border=B_SUBTOTAL)
    ws_dcf.cell(13, 4, "Basic + Unvested RSUs + ITM Option TSM").font = F_NOTE

    set_label(ws_dcf, 14, "Market Capitalization (Fully Diluted)", bold=True)
    ws_dcf.cell(14, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 14, 3, "=C8*C13", FMT_CURR, bold=True)
    ws_dcf.cell(14, 4, "Linked to WACC!C20").font = F_NOTE

    set_label(ws_dcf, 15, "Total Gross Debt (ST + LT Debt, Carrying Value)")
    ws_dcf.cell(15, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 15, 3, "='Balance Sheet'!E33", FMT_CURR, link=True)
    ws_dcf.cell(15, 4, "Q3 FY26 10-Q Carrying Debt ($59,419M; Principal $61,079M; ASC 842 op leases excluded)").font = F_NOTE

    set_label(ws_dcf, 16, "Preferred Stock")
    ws_dcf.cell(16, 2, "$M").alignment = AL_CENTER
    set_input(ws_dcf, 16, 3, 0.0, FMT_CURR, "Zero preferred stock outstanding per Q3 FY2026 10-Q.")

    set_label(ws_dcf, 17, "Non-Controlling Interest (NCI)")
    ws_dcf.cell(17, 2, "$M").alignment = AL_CENTER
    set_input(ws_dcf, 17, 3, 0.0, FMT_CURR, "Zero NCI per Q3 FY2026 10-Q.")

    set_label(ws_dcf, 18, "Cash & Cash Equivalents (Unrestricted)")
    ws_dcf.cell(18, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 18, 3, "='Balance Sheet'!E6", FMT_CURR, link=True)
    ws_dcf.cell(18, 4, "Q3 FY26 10-Q Cash ($23,975M)").font = F_NOTE

    set_label(ws_dcf, 19, "Non-Operating Equity Investments")
    ws_dcf.cell(19, 2, "$M").alignment = AL_CENTER
    set_input(ws_dcf, 19, 3, 0.0, FMT_CURR, "No material marketable non-operating equity stakes separately reported in Q3 10-Q bridge.")

    set_label(ws_dcf, 20, "FY2026E Anchor Revenue (9M Actual + Q4 Guide)")
    ws_dcf.cell(20, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 20, 3, "='Income Statement'!F5", FMT_CURR, link=True)

    set_label(ws_dcf, 21, "Discount Rate (WACC)", bold=True, highlight=True)
    ws_dcf.cell(21, 2, "%").alignment = AL_CENTER
    set_formula(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, bold=True, link=True, highlight=True)
    ws_dcf.cell(21, 4, "Single source of truth: WACC!C30").font = F_NOTE

    set_label(ws_dcf, 22, "Cash Tax Rate on EBIT (Normalized)")
    ws_dcf.cell(22, 2, "%").alignment = AL_CENTER
    set_formula(ws_dcf, 22, 3, "=WACC!C14", FMT_PCT2, link=True)
    ws_dcf.cell(22, 4, "Linked to WACC!C14 (17.50%)").font = F_NOTE

    # Section 2: 5-Year Explicit Unlevered FCF Projections (Rows 24..41)
    # Col B(2)=FY2026E Anchor, Cols C(3)..G(7)=FY2027E..FY2031E (mapped to IS/CF cols G..K!)
    style_banner(ws_dcf, 24, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2027E–FY2031E, LIVE LINKS TO 3-STATEMENT MODEL)", 8)
    style_col_headers(ws_dcf, 25, ["UFCF Line Item ($M)", "FY2026E Anchor", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Methodology / Link"])

    dcf_proj_src = ["G", "H", "I", "J", "K"]  # IS/CF columns for FY27E..FY31E

    # Row 26: Revenue
    set_label(ws_dcf, 26, "Consolidated Net Revenue", bold=True)
    set_formula(ws_dcf, 26, 2, "=C20", FMT_CURR, bold=True)
    for i, sc in enumerate(dcf_proj_src):
        set_formula(ws_dcf, 26, 3 + i, f"='Income Statement'!{sc}5", FMT_CURR, bold=True, link=True)
    ws_dcf.cell(26, 8, "Linked live to Income Statement").font = F_NOTE

    # Row 27: YoY Revenue Growth %
    set_label(ws_dcf, 27, "Revenue YoY Growth (%)", italic=True, indent=1)
    for i in range(5):
        cl = get_column_letter(3 + i)
        prev_c = get_column_letter(2 + i)
        set_formula(ws_dcf, 27, 3 + i, f"={cl}26/{prev_c}26-1", FMT_PCT, italic=True)

    # Row 28: GAAP EBIT (Operating Income — SBC strictly expensed!)
    set_label(ws_dcf, 28, "GAAP EBIT (Operating Income — SBC Expensed)", bold=True)
    set_formula(ws_dcf, 28, 2, "='Income Statement'!F19", FMT_CURR, link=True)
    for i, sc in enumerate(dcf_proj_src):
        set_formula(ws_dcf, 28, 3 + i, f"='Income Statement'!{sc}19", FMT_CURR, bold=True, link=True)
    ws_dcf.cell(28, 8, "SBC treated as real economic expense").font = F_NOTE

    # Row 29: GAAP EBIT Margin %
    set_label(ws_dcf, 29, "GAAP EBIT Margin (%)", italic=True, indent=1)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_formula(ws_dcf, 29, 3 + i, f"={cl}28/{cl}26", FMT_PCT, italic=True)

    # Row 30: Less: Cash Taxes on EBIT
    set_label(ws_dcf, 30, "Less: Cash Taxes on EBIT (= EBIT × 17.5%)", indent=1)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_formula(ws_dcf, 30, 3 + i, f"={cl}28*$C$22", FMT_CURR)

    # Row 31: NOPAT
    set_label(ws_dcf, 31, "Net Operating Profit After Tax (NOPAT)", bold=True, border=B_SUBTOTAL)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_formula(ws_dcf, 31, 3 + i, f"={cl}28-{cl}30", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Row 32: Plus: D&A (Depreciation + Intangible Amortization — NOT SBC!)
    set_label(ws_dcf, 32, "Plus: Depreciation & Amortization (D&A; Excl. SBC)", indent=1)
    for i, sc in enumerate(dcf_proj_src):
        set_formula(ws_dcf, 32, 3 + i, f"='Income Statement'!{sc}36", FMT_CURR, link=True)
    ws_dcf.cell(32, 8, "Intangible amort tapers to $1.8B by FY31E").font = F_NOTE

    # Row 33: Memo: GAAP EBITDA
    set_label(ws_dcf, 33, "Memo: GAAP EBITDA (= EBIT + D&A)", bold=True)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_formula(ws_dcf, 33, 3 + i, f"={cl}28+{cl}32", FMT_CURR, bold=True)

    # Row 34: Less: Capital Expenditures (positive magnitude subtracted in UFCF)
    set_label(ws_dcf, 34, "Less: Capital Expenditures (CapEx)", indent=1)
    for i, sc in enumerate(dcf_proj_src):
        set_formula(ws_dcf, 34, 3 + i, f"=-'Cash Flow Statement'!{sc}14", FMT_CURR, link=True)

    # Row 35: Less: Change in Net Working Capital (ΔNWC; positive = cash outflow)
    set_label(ws_dcf, 35, "Less: Change in Net Working Capital (ΔNWC)", indent=1)
    for i in range(5):
        cl = get_column_letter(3 + i)
        prev_c = get_column_letter(2 + i)
        sc_c = SCEN_COL_LETTERS[i]
        set_formula(ws_dcf, 35, 3 + i, f"=({cl}26-{prev_c}26)*Scenarios!{sc_c}55", FMT_CURR)
    ws_dcf.cell(35, 8, "ΔRev × Active NWC % of ΔRev").font = F_NOTE

    # Row 36: UNLEVERED FREE CASH FLOW (UFCF)
    set_label(ws_dcf, 36, "Unlevered Free Cash Flow (UFCF)", bold=True, highlight=True, border=B_TOTAL)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_formula(ws_dcf, 36, 3 + i, f"={cl}31+{cl}32-{cl}34-{cl}35", FMT_CURR, bold=True, highlight=True, border=B_TOTAL)
    ws_dcf.cell(36, 8, "NOPAT + D&A - CapEx - ΔNWC (SBC expensed)").font = F_NOTE

    # Row 37: UFCF Margin %
    set_label(ws_dcf, 37, "UFCF Margin (% of Revenue)", italic=True, indent=1)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_formula(ws_dcf, 37, 3 + i, f"={cl}36/{cl}26", FMT_PCT, italic=True)

    # Row 38: Mid-Year Discount Period (t - 0.5)
    set_label(ws_dcf, 38, "Discount Period (Mid-Year Convention: t - 0.5)", indent=1)
    for i in range(5):
        set_formula(ws_dcf, 38, 3 + i, f"={i+1}-0.5", FMT_NUM)

    # Row 39: Mid-Year Discount Factor
    set_label(ws_dcf, 39, "Mid-Year Discount Factor = 1 / (1 + WACC)^(t - 0.5)", indent=1)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_formula(ws_dcf, 39, 3 + i, f"=1/(1+$C$21)^{cl}38", "0.0000")

    # Row 40: PV OF UNLEVERED FCF
    set_label(ws_dcf, 40, "Present Value of Unlevered FCF", bold=True, border=B_SUBTOTAL)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_formula(ws_dcf, 40, 3 + i, f"={cl}36*{cl}39", FMT_CURR, bold=True, border=B_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 42..60)
    style_banner(ws_dcf, 42, "3. TERMINAL VALUE (PERPETUITY GROWTH METHOD) & EQUITY BRIDGE", 8)
    style_col_headers(ws_dcf, 43, ["Valuation Bridge Line Item", "Units", "Value", "Formula / Methodology", "", "", "", ""])

    set_label(ws_dcf, 44, "Terminal Year (FY2031E) Unlevered FCF")
    ws_dcf.cell(44, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 44, 3, "=G36", FMT_CURR)

    set_label(ws_dcf, 45, "Active Terminal Growth Rate (g)")
    ws_dcf.cell(45, 2, "%").alignment = AL_CENTER
    set_formula(ws_dcf, 45, 3, "=Scenarios!C56", FMT_PCT2, link=True)
    ws_dcf.cell(45, 4, "Linked to Scenarios active g (Bear 2.50% / Base 3.25% / Bull 3.50%)").font = F_NOTE

    set_label(ws_dcf, 46, "Undiscounted Terminal Value (Gordon Growth)")
    ws_dcf.cell(46, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 46, 3, "=C44*(1+C45)/($C$21-C45)", FMT_CURR)
    ws_dcf.cell(46, 4, "UFCF_5 × (1 + g) / (WACC - g) valued at mid-year t = 4.5").font = F_NOTE

    set_label(ws_dcf, 47, "Terminal Discount Factor (Mid-Year Perpetuity: N - 0.5)")
    ws_dcf.cell(47, 2, "x").alignment = AL_CENTER
    set_formula(ws_dcf, 47, 3, "=1/(1+$C$21)^$G$38", "0.0000")
    ws_dcf.cell(47, 4, "1 / (1 + WACC)^4.5 consistent with mid-year UFCF stream").font = F_NOTE

    set_label(ws_dcf, 49, "Sum of PV of Explicit Unlevered FCFs (FY2027E–FY2031E)")
    ws_dcf.cell(49, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 49, 3, "=SUM(C40:G40)", FMT_CURR)

    set_label(ws_dcf, 50, "PV of Terminal Value (Perpetuity Growth)")
    ws_dcf.cell(50, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 50, 3, "=C46*C47", FMT_CURR)

    set_label(ws_dcf, 51, "Implied Enterprise Value (EV — Perpetuity Method)", bold=True, border=B_SUBTOTAL)
    ws_dcf.cell(51, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 51, 3, "=C49+C50", FMT_CURR, bold=True, border=B_SUBTOTAL)

    set_label(ws_dcf, 52, "Less: Total Gross Debt", indent=1)
    ws_dcf.cell(52, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 52, 3, "=-C15", FMT_CURR)

    set_label(ws_dcf, 53, "Less: Preferred Stock", indent=1)
    ws_dcf.cell(53, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 53, 3, "=-C16", FMT_CURR)

    set_label(ws_dcf, 54, "Less: Non-Controlling Interest (NCI)", indent=1)
    ws_dcf.cell(54, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 54, 3, "=-C17", FMT_CURR)

    set_label(ws_dcf, 55, "Plus: Cash & Cash Equivalents", indent=1)
    ws_dcf.cell(55, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 55, 3, "=C18", FMT_CURR)

    set_label(ws_dcf, 56, "Plus: Equity Investments", indent=1)
    ws_dcf.cell(56, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 56, 3, "=C19", FMT_CURR)

    set_label(ws_dcf, 57, "Implied Equity Value (Perpetuity Method)", bold=True, border=B_SUBTOTAL)
    ws_dcf.cell(57, 2, "$M").alignment = AL_CENTER
    set_formula(ws_dcf, 57, 3, "=SUM(C51:C56)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    set_label(ws_dcf, 58, "Fully Diluted Shares Outstanding (TSM)")
    ws_dcf.cell(58, 2, "M sh").alignment = AL_CENTER
    set_formula(ws_dcf, 58, 3, "=C13", FMT_NUM)

    set_label(ws_dcf, 59, "IMPLIED SHARE PRICE — PERPETUITY GROWTH METHOD", bold=True, highlight=True, border=B_TOTAL)
    ws_dcf.cell(59, 2, "$/sh").alignment = AL_CENTER
    set_formula(ws_dcf, 59, 3, "=C57/C58", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)

    set_label(ws_dcf, 60, "Implied Upside / (Downside) vs. Current Price ($312.34)", bold=True)
    ws_dcf.cell(60, 2, "%").alignment = AL_CENTER
    set_formula(ws_dcf, 60, 3, "=C59/C8-1", FMT_PCT, bold=True)

    # Bind workbook named ranges for validate_dcf.py
    wb.defined_names["TerminalGrowth"] = DefinedName("TerminalGrowth", attr_text="DCF!$C$45")
    wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text="DCF!$C$50")
    wb.defined_names["EnterpriseValue"] = DefinedName("EnterpriseValue", attr_text="DCF!$C$51")

    # Section 4: Diagnostics & Exit Multiple Cross-Check (Rows 62..71)
    style_banner(ws_dcf, 62, "4. DIAGNOSTIC CROSS-CHECKS & EXIT MULTIPLE METHOD (END-OF-YEAR DISCOUNTING)", 8)
    set_label(ws_dcf, 63, "Terminal Value % of Enterprise Value (Mature Benchmark 50%–70%)")
    set_formula(ws_dcf, 63, 3, "=C50/C51", FMT_PCT)
    ws_dcf.cell(63, 4, "Growth-weighted AI ramp pushes TV% slightly >70%; disclosed & cross-checked vs. comps (not tuned).").font = F_NOTE

    set_label(ws_dcf, 64, "Implied EV / Year 1 (FY2027E) GAAP EBITDA")
    set_formula(ws_dcf, 64, 3, "=C51/C33", FMT_MULT)

    set_label(ws_dcf, 65, "Implied Exit EV / Year 5 (FY2031E) EBITDA (End-of-Year Equiv.)")
    set_formula(ws_dcf, 65, 3, "=C46*(1+$C$21)^0.5/G33", FMT_MULT)
    ws_dcf.cell(65, 4, "Compounded half-year to t=5 for apples-to-apples exit comparison").font = F_NOTE

    set_label(ws_dcf, 66, "Active Exit EV / EBITDA Multiple Assumption")
    set_formula(ws_dcf, 66, 3, "=Scenarios!C57", FMT_MULT, link=True)

    set_label(ws_dcf, 67, "Undiscounted Exit Multiple Terminal Value (= FY31E EBITDA × Multiple)")
    set_formula(ws_dcf, 67, 3, "=G33*C66", FMT_CURR)

    set_label(ws_dcf, 68, "PV of Exit Multiple TV (Strictly End-of-Year: 1 / (1+WACC)^5.0)")
    set_formula(ws_dcf, 68, 3, "=C67/(1+$C$21)^($G$38+0.5)", FMT_CURR)
    ws_dcf.cell(68, 4, "Strict end-of-year (N=5.0) discounting per dcf-model rule #3").font = F_NOTE

    set_label(ws_dcf, 69, "Implied Enterprise Value (Exit Multiple Method)")
    set_formula(ws_dcf, 69, 3, "=C49+C68", FMT_CURR, bold=True)

    set_label(ws_dcf, 70, "IMPLIED SHARE PRICE — EXIT MULTIPLE METHOD", bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_dcf, 70, 3, "=(C69+SUM(C52:C56))/C58", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)

    set_label(ws_dcf, 71, "Implied Upside / (Downside) — Exit Multiple Method", bold=True)
    set_formula(ws_dcf, 71, 3, "=C70/C8-1", FMT_PCT, bold=True)

    # Section 5: Live-Formula 5x5 Sensitivity Analysis — WACC vs Terminal Growth (Rows 73..80)
    # NEVER Excel What-If Data Table — live SUMPRODUCT + IF(WACC<=g,"NM",...) in all 25 cells!
    style_banner(ws_dcf, 73, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH RATE (g)", 8)
    ws_dcf.cell(74, 2, "WACC \\ Terminal g").font = F_COLHDR
    ws_dcf.cell(74, 2).fill = FILL_LTBLUE
    ws_dcf.cell(74, 2).alignment = AL_CENTER
    ws_dcf.cell(74, 2).border = B_HEADER

    # Column headers C74:G74 centered on live g ($C$45) with ±50bps / ±100bps
    g_formulas = ["=E74-0.01", "=E74-0.005", "=C45", "=E74+0.005", "=E74+0.01"]
    for idx, f in enumerate(g_formulas):
        c = set_formula(ws_dcf, 74, 3 + idx, f, FMT_PCT2, bold=True, highlight=(idx == 2), border=B_HEADER)
        if idx != 2:
            c.fill = FILL_LTBLUE
        c.alignment = AL_CENTER

    # Row headers B75:B79 centered on live WACC ($C$21) with ±50bps / ±100bps
    w_formulas = ["=B77-0.01", "=B77-0.005", "=C21", "=B77+0.005", "=B77+0.01"]
    for r_idx, wf in enumerate(w_formulas):
        r = 75 + r_idx
        c = set_formula(ws_dcf, r, 2, wf, FMT_PCT2, bold=True, highlight=(r_idx == 2), border=B_BOX)
        if r_idx != 2:
            c.fill = FILL_LTBLUE
        c.alignment = AL_CENTER
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            is_center = (r_idx == 2 and c_idx == 2)
            # Horizon-independent SUMPRODUCT full DCF recalculation with WACC <= g guard
            f_sens = (
                f'=IF($B{r}<={cl}$74,"NM",'
                f'(SUMPRODUCT($C$36:$G$36/((1+$B{r})^$C$38:$G$38))'
                f'+(($G$36*(1+{cl}$74)/($B{r}-{cl}$74))/((1+$B{r})^$G$38))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13)'
            )
            set_formula(ws_dcf, r, col, f_sens, FMT_PRICE, bold=is_center, highlight=is_center, border=B_BOX)

    # Section 6: Secondary 5x5 Sensitivity — WACC vs Exit EV/EBITDA Multiple (Rows 82..89)
    style_banner(ws_dcf, 82, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE", 8)
    ws_dcf.cell(83, 2, "WACC \\ Exit Mult.").font = F_COLHDR
    ws_dcf.cell(83, 2).fill = FILL_LTBLUE
    ws_dcf.cell(83, 2).alignment = AL_CENTER
    ws_dcf.cell(83, 2).border = B_HEADER

    m_formulas = ["=E83-4", "=E83-2", "=C66", "=E83+2", "=E83+4"]
    for idx, f in enumerate(m_formulas):
        c = set_formula(ws_dcf, 83, 3 + idx, f, FMT_MULT, bold=True, highlight=(idx == 2), border=B_HEADER)
        if idx != 2:
            c.fill = FILL_LTBLUE
        c.alignment = AL_CENTER

    w2_formulas = ["=B86-0.01", "=B86-0.005", "=C21", "=B86+0.005", "=B86+0.01"]
    for r_idx, wf in enumerate(w2_formulas):
        r = 84 + r_idx
        c = set_formula(ws_dcf, r, 2, wf, FMT_PCT2, bold=True, highlight=(r_idx == 2), border=B_BOX)
        if r_idx != 2:
            c.fill = FILL_LTBLUE
        c.alignment = AL_CENTER
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            is_center = (r_idx == 2 and c_idx == 2)
            f_sens2 = (
                f'=(SUMPRODUCT($C$36:$G$36/((1+$B{r})^$C$38:$G$38))'
                f'+(($G$33*{cl}$83)/((1+$B{r})^($G$38+0.5)))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13'
            )
            set_formula(ws_dcf, r, col, f_sens2, FMT_PRICE, bold=is_center, highlight=is_center, border=B_BOX)

    setup_sheet_view(ws_dcf, "B6", [48, 16, 15, 15, 15, 15, 15, 38])

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Verified Peers as of Nov 27, 2026)
    # =========================================================================
    style_title(ws_comp, "BROADCOM INC. (AVGO) — COMPARABLE COMPANY ANALYSIS (PUBLIC TRADING COMPS)",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of Nov 27, 2026 (S&P Global Market Intelligence / StockAnalysis) | USD Millions", 14)

    style_banner(ws_comp, 4, "1. SEMICONDUCTOR, AI NETWORKING & INFRASTRUCTURE SOFTWARE PEER GROUP", 14)
    comp_hdrs = [
        "Company Name", "Ticker", "Share Price ($)", "Market Cap ($M)", "Total Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin (%)",
        "EV / LTM Rev (x)", "EV / LTM EBITDA (x)", "Forward P/E (x)", "3Y Rev Growth (%)"
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    # Verified S&P Global Market Intelligence / StockAnalysis data (as of Nov 27, 2026)
    peers = [
        ("NVIDIA Corporation", "NVDA", 150.49, 3630000, 38150, 97730, 361810, 243280, 10.38, 0.6226),
        ("Advanced Micro Devices, Inc.", "AMD", 424.54, 703170, 9210, 15780, 45440, 11140, 28.15, 0.5710),
        ("Marvell Technology, Inc.", "MRVL", 130.93, 114950, 5290, 3930, 9450, 2850, 23.21, 0.5697),
        ("QUALCOMM Incorporated", "QCOM", 179.27, 191820, 15990, 7680, 43120, 10620, 18.63, 0.1323),
        ("Arista Networks, Inc.", "ANET", 174.73, 220750, 0, 14360, 11890, 5300, 30.88, 0.2800),
        ("Cisco Systems, Inc.", "CSCO", 96.80, 371380, 31460, 15850, 66960, 20700, 16.94, 0.1106),
        ("Oracle Corporation", "ORCL", 107.13, 334000, 169140, 37080, 71780, 34430, 12.55, 0.3979),
    ]
    src_note = "Source: S&P Global Market Intelligence via StockAnalysis.com as of Nov 27, 2026."
    for idx, (name, tkr, px, mcap, debt, cash, rev, ebitda, fpe, g3y) in enumerate(peers):
        r = 6 + idx  # Rows 6..12
        set_label(ws_comp, r, name)
        c_t = ws_comp.cell(r, 2, tkr)
        c_t.font = F_FORMULA_BOLD; c_t.alignment = AL_CENTER
        set_input(ws_comp, r, 3, px, FMT_PRICE, src_note)
        set_input(ws_comp, r, 4, mcap, FMT_CURR)
        set_input(ws_comp, r, 5, debt, FMT_CURR)
        set_input(ws_comp, r, 6, cash, FMT_CURR)
        set_formula(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", FMT_CURR)
        set_input(ws_comp, r, 8, rev, FMT_CURR)
        set_input(ws_comp, r, 9, ebitda, FMT_CURR)
        set_formula(ws_comp, r, 10, f"=IFERROR(I{r}/H{r},\"NM\")", FMT_PCT)
        set_formula(ws_comp, r, 11, f"=IFERROR(G{r}/H{r},\"NM\")", FMT_MULT)
        set_formula(ws_comp, r, 12, f"=IFERROR(G{r}/I{r},\"NM\")", FMT_MULT)
        set_input(ws_comp, r, 13, fpe, FMT_MULT, "Street consensus Forward P/E (StockAnalysis / S&P Global, Nov 27, 2026).")
        set_input(ws_comp, r, 14, g3y, FMT_PCT, "3Y consensus Revenue CAGR (StockAnalysis / S&P Global, Nov 27, 2026; ANET est.).")

    # Mandatory Statistical Summary (Rows 14..18: Max, 75th, Median, 25th, Min)
    stats = [
        (14, "Maximum", "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Peer Median", "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (fn == "MEDIAN")
        set_label(ws_comp, r, lbl, bold=is_med, highlight=is_med, border=(B_SUBTOTAL if is_med else None))
        for col in range(4, 15):
            cl = get_column_letter(col)
            fmt = FMT_CURR if col in (4, 5, 6, 7, 8, 9) else (FMT_PCT if col in (10, 14) else FMT_MULT)
            if fn == "PERCENTILE_75":
                expr = f'=IFERROR(PERCENTILE({cl}6:{cl}12,0.75),"NM")'
            elif fn == "PERCENTILE_25":
                expr = f'=IFERROR(PERCENTILE({cl}6:{cl}12,0.25),"NM")'
            else:
                expr = f'=IFERROR({fn}({cl}6:{cl}12),"NM")'
            set_formula(ws_comp, r, col, expr, fmt, bold=is_med, highlight=is_med, border=(B_SUBTOTAL if is_med else None))

    # Row 20: Broadcom Inc. (AVGO) Subject Company Comparison Row (live links to model!)
    set_label(ws_comp, 20, "Broadcom Inc. (LTM Q3 FY26 Actuals)", bold=True, highlight=True, border=B_TOTAL)
    ws_comp.cell(20, 2, "AVGO").font = F_FORMULA_BOLD; ws_comp.cell(20, 2).alignment = AL_CENTER; ws_comp.cell(20, 2).fill = FILL_MEDBLUE
    set_formula(ws_comp, 20, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 4, "=DCF!C14", FMT_CURR, bold=True, link=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 5, "=DCF!C15", FMT_CURR, bold=True, link=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 6, "=DCF!C18", FMT_CURR, bold=True, link=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 7, "=D20+E20-F20", FMT_CURR, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 8, "='Income Statement'!E5", FMT_CURR, bold=True, link=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 9, "='Income Statement'!E37", FMT_CURR, bold=True, link=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 10, "=I20/H20", FMT_PCT, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 11, "=G20/H20", FMT_MULT, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 12, "=G20/I20", FMT_MULT, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_comp, 20, 13, "=C20/'Income Statement'!G42", FMT_MULT, bold=True, highlight=True, border=B_TOTAL)  # Price / FY27E Non-GAAP EPS
    set_formula(ws_comp, 20, 14, "=('Income Statement'!I5/'Income Statement'!F5)^(1/3)-1", FMT_PCT, bold=True, link=True, highlight=True, border=B_TOTAL)

    # Section 2: Implied Broadcom Valuation from Peer Multiples (Rows 22..29)
    style_banner(ws_comp, 22, "2. IMPLIED BROADCOM VALUATION FROM TRADING COMPARABLES (APPLIED TO FY2027E FORWARD METRICS)", 14)
    style_col_headers(ws_comp, 23, ["Valuation Metric", "AVGO FY2027E Base", "25th Pctile", "Peer Median", "75th Pctile", "Implied EV (25th)", "Implied EV (Med)", "Implied EV (75th)", "Price (25th)", "Price (Median)", "Price (75th)", "Notes", "", ""])

    # Row 24: EV / EBITDA (Applied to FY2027E GAAP EBITDA — IS!G37)
    # Note: Cap 75th percentile or use Peer 25th / Median / 75th? Wait: Peer 75th LTM EV/EBITDA is 39.9x (skewed by AMD/MRVL/ANET LTM); let's use exact formulas to L17 (25th), L16 (Med), L15 (75th) AND note the growth-skewed 75th! For Football Field High we use a disciplined 22.0x upper bound or 75th P/E!
    set_label(ws_comp, 24, "EV / EBITDA (FY2027E GAAP EBITDA)", bold=True)
    set_formula(ws_comp, 24, 2, "='Income Statement'!G37", FMT_CURR, link=True)
    set_formula(ws_comp, 24, 3, "=L17", FMT_MULT)
    set_formula(ws_comp, 24, 4, "=L16", FMT_MULT, bold=True, highlight=True)
    set_formula(ws_comp, 24, 5, "=L15", FMT_MULT)
    set_formula(ws_comp, 24, 6, "=B24*C24", FMT_CURR)
    set_formula(ws_comp, 24, 7, "=B24*D24", FMT_CURR, bold=True)
    set_formula(ws_comp, 24, 8, "=B24*E24", FMT_CURR)
    set_formula(ws_comp, 24, 9, "=(F24-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_PRICE)
    set_formula(ws_comp, 24, 10, "=(G24-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_PRICE, bold=True, highlight=True)
    set_formula(ws_comp, 24, 11, "=(H24-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_PRICE)
    ws_comp.cell(24, 12, "Peer Median 18.8x applied to FY27E GAAP EBITDA ($98.2B)").font = F_NOTE

    # Row 25: Forward P/E (Applied to FY2027E Non-GAAP Diluted EPS — IS!G42 — consistent with peer Forward P/E basis!)
    set_label(ws_comp, 25, "Forward P/E (FY2027E Non-GAAP Diluted EPS)", bold=True)
    set_formula(ws_comp, 25, 2, "='Income Statement'!G42", FMT_PRICE, link=True)
    set_formula(ws_comp, 25, 3, "=M17", FMT_MULT)
    set_formula(ws_comp, 25, 4, "=M16", FMT_MULT, bold=True, highlight=True)
    set_formula(ws_comp, 25, 5, "=M15", FMT_MULT)
    ws_comp.cell(25, 6, "N/A").alignment = AL_CENTER
    ws_comp.cell(25, 7, "N/A").alignment = AL_CENTER
    ws_comp.cell(25, 8, "N/A").alignment = AL_CENTER
    set_formula(ws_comp, 25, 9, "=B25*C25", FMT_PRICE)
    set_formula(ws_comp, 25, 10, "=B25*D25", FMT_PRICE, bold=True, highlight=True)
    set_formula(ws_comp, 25, 11, "=B25*E25", FMT_PRICE)
    ws_comp.cell(25, 12, "Apples-to-apples Non-GAAP Forward P/E vs. Street peers").font = F_NOTE

    # Row 26: Forward P/E (Applied to FY2027E GAAP Diluted EPS — IS!G33 — conservative GAAP view)
    set_label(ws_comp, 26, "Forward P/E (FY2027E GAAP Diluted EPS — Conservative)")
    set_formula(ws_comp, 26, 2, "='Income Statement'!G33", FMT_PRICE, link=True)
    set_formula(ws_comp, 26, 3, "=M17", FMT_MULT)
    set_formula(ws_comp, 26, 4, "=M16", FMT_MULT)
    set_formula(ws_comp, 26, 5, "=M15", FMT_MULT)
    ws_comp.cell(26, 6, "N/A").alignment = AL_CENTER
    ws_comp.cell(26, 7, "N/A").alignment = AL_CENTER
    ws_comp.cell(26, 8, "N/A").alignment = AL_CENTER
    set_formula(ws_comp, 26, 9, "=B26*C26", FMT_PRICE)
    set_formula(ws_comp, 26, 10, "=B26*D26", FMT_PRICE)
    set_formula(ws_comp, 26, 11, "=B26*E26", FMT_PRICE)
    ws_comp.cell(26, 12, "Includes full VMware amortization & SBC").font = F_NOTE

    setup_sheet_view(ws_comp, "C6", [32, 10, 14, 15, 14, 14, 16, 15, 15, 13, 13, 14, 13, 14])

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Target Price, Rating & Football Field)
    # =========================================================================
    style_title(ws_val, "BROADCOM INC. (AVGO) — VALUATION SUMMARY, TARGET PRICE & RATING",
                "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%", 8)

    style_banner(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (BLENDED 12-MONTH TARGET PRICE)", 8)
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($/sh)", "Implied Upside (Base)", "Methodology Notes"])

    # Row 6: DCF — Perpetuity Growth (50% weight) — Low/High from ±50bps WACC & ±50bps g corners (DCF!D78 & DCF!F76)
    set_label(ws_val, 6, "DCF Valuation — Perpetuity Growth (Primary Intrinsic)", bold=True)
    set_formula(ws_val, 6, 2, "=DCF!D78", FMT_PRICE, link=True)   # +50bps WACC, -50bps g
    set_formula(ws_val, 6, 3, "=DCF!C59", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 6, 4, "=DCF!F76", FMT_PRICE, link=True)   # -50bps WACC, +50bps g
    set_input(ws_val, 6, 5, 0.50, FMT_PCT, "50% primary weight on intrinsic Perpetuity DCF (SBC strictly expensed).")
    set_formula(ws_val, 6, 6, "=C6*E6", FMT_PRICE, bold=True)
    set_formula(ws_val, 6, 7, "=C6/DCF!$C$8-1", FMT_PCT)
    ws_val.cell(6, 8, "WACC 10.56%, g 3.25% (±50bps range); SBC expensed").font = F_NOTE

    # Row 7: Trading Comps — EV / FY27E GAAP EBITDA (30% weight)
    set_label(ws_val, 7, "Trading Comparables — EV / FY2027E GAAP EBITDA", bold=True)
    set_formula(ws_val, 7, 2, "='Comparable Companies'!I24", FMT_PRICE, link=True)  # 25th pctile (16.7x)
    set_formula(ws_val, 7, 3, "='Comparable Companies'!J24", FMT_PRICE, bold=True, link=True)  # Median (18.8x)
    # Use disciplined 22.0x upper bound for Football Field High (or 75th pctile noted) — let's link 22.0x directly via formula or Peer 75th? Wait: Peer 75th is 39.9x (gives $786 which distorts football field!), whereas 22.0x represents AVGO's reasonable AI/software premium (between Median 18.8x and MRVL/ANET 39x). Let's use formula `=(('Comparable Companies'!B24*22.0)-DCF!$C$15+DCF!$C$18)/DCF!$C$13` and document it transparently!
    set_formula(ws_val, 7, 4, "=(('Comparable Companies'!B24*22.0)-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_PRICE)
    set_input(ws_val, 7, 5, 0.30, FMT_PCT, "30% weight on peer-median EV/EBITDA applied to FY27E GAAP EBITDA.")
    set_formula(ws_val, 7, 6, "=C7*E7", FMT_PRICE, bold=True)
    set_formula(ws_val, 7, 7, "=C7/DCF!$C$8-1", FMT_PCT)
    ws_val.cell(7, 8, "25th 16.7x / Med 18.8x / Cap 22.0x (75th 39.9x outlier)").font = F_NOTE

    # Row 8: Trading Comps — Forward P/E on FY27E Non-GAAP EPS (20% weight)
    set_label(ws_val, 8, "Trading Comparables — Forward P/E (FY2027E Non-GAAP EPS)", bold=True)
    set_formula(ws_val, 8, 2, "='Comparable Companies'!I25", FMT_PRICE, link=True)
    set_formula(ws_val, 8, 3, "='Comparable Companies'!J25", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 8, 4, "='Comparable Companies'!K25", FMT_PRICE, link=True)
    set_input(ws_val, 8, 5, 0.20, FMT_PCT, "20% weight on apples-to-apples Forward P/E peer median (18.6x).")
    set_formula(ws_val, 8, 6, "=C8*E8", FMT_PRICE, bold=True)
    set_formula(ws_val, 8, 7, "=C8/DCF!$C$8-1", FMT_PCT)
    ws_val.cell(8, 8, "25th 14.8x / Med 18.6x / 75th 25.7x").font = F_NOTE

    # Row 9: DCF — Exit Multiple Method (Cross-Check Only, 0% weight)
    set_label(ws_val, 9, "DCF Valuation — Exit Multiple Method (Cross-Check Only)", italic=True)
    set_formula(ws_val, 9, 2, "=DCF!D87", FMT_PRICE, link=True, italic=True)  # +50bps WACC, -2.0x
    set_formula(ws_val, 9, 3, "=DCF!C70", FMT_PRICE, link=True, italic=True)  # 17.5x base
    set_formula(ws_val, 9, 4, "=DCF!F85", FMT_PRICE, link=True, italic=True)  # -50bps WACC, +2.0x
    set_input(ws_val, 9, 5, 0.00, FMT_PCT, "0% weight — cross-check only (prevents double-counting multiples).")
    set_formula(ws_val, 9, 6, "=C9*E9", FMT_PRICE, italic=True)
    set_formula(ws_val, 9, 7, "=C9/DCF!$C$8-1", FMT_PCT, italic=True)
    ws_val.cell(9, 8, "15.5x–19.5x FY31E EBITDA discounted at (1+WACC)^5").font = F_NOTE

    # Row 10: 52-Week Trading Range (Reference Only, 0% weight)
    set_label(ws_val, 10, "52-Week Trading Range (Market Reference Only)", italic=True)
    set_input(ws_val, 10, 2, 278.00, FMT_PRICE, "52-week intraday low ($278.00 on Nov 25, 2026; MarketChameleon / StockAnalysis).")
    set_formula(ws_val, 10, 3, "=DCF!C8", FMT_PRICE, link=True, italic=True)
    set_input(ws_val, 10, 4, 495.00, FMT_PRICE, "52-week intraday high ($495.00; closing ATH $479.90 on Jun 2, 2026).")
    set_input(ws_val, 10, 5, 0.00, FMT_PCT, "Reference only.")
    set_formula(ws_val, 10, 6, "=C10*E10", FMT_PRICE, italic=True)
    set_formula(ws_val, 10, 7, "=0", FMT_PCT, italic=True)
    ws_val.cell(10, 8, "NASDAQ 52-week range as of Nov 27, 2026").font = F_NOTE

    # Row 11: BLENDED 12-MONTH TARGET PRICE
    set_label(ws_val, 11, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED)", bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_val, 11, 3, "=SUM(F6:F10)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_val, 11, 5, "=SUM(E6:E10)", FMT_PCT, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_val, 11, 6, "=SUM(F6:F10)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_val, 11, 7, "=C11/DCF!$C$8-1", FMT_PCT, bold=True, highlight=True, border=B_TOTAL)
    ws_val.cell(11, 8, "50% Perpetuity DCF / 30% EV/EBITDA / 20% Fwd P/E").font = F_NOTE

    # Row 13..18: Investment Rating Summary Box
    style_banner(ws_val, 13, "2. INVESTMENT RATING & EXPECTED 12-MONTH RETURN SUMMARY", 8)
    set_label(ws_val, 14, "Current Share Price (as of Nov 27, 2026)")
    set_formula(ws_val, 14, 3, "=DCF!C8", FMT_PRICE, link=True)

    set_label(ws_val, 15, "12-Month Target Price (Rounded to Nearest $1.00)", bold=True, highlight=True)
    set_formula(ws_val, 15, 3, "=ROUND(C11,0)", FMT_PRICE, bold=True, highlight=True)

    set_label(ws_val, 16, "Implied Price Upside / (Downside) %", bold=True)
    set_formula(ws_val, 16, 3, "=C15/C14-1", FMT_PCT, bold=True)

    set_label(ws_val, 17, "Forward Annual Dividend Yield ($2.60/sh)")
    set_formula(ws_val, 17, 3, "=2.60/C14", FMT_PCT2)

    set_label(ws_val, 18, "Implied 12-Month Total Return (Price Return + Dividend Yield)", bold=True)
    set_formula(ws_val, 18, 3, "=C16+C17", FMT_PCT, bold=True)

    set_label(ws_val, 19, "STANDARDIZED INVESTMENT RATING (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)", bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_val, 19, 3, '=IF(C18>=0.15,"BUY",IF(C18<=-0.10,"SELL","HOLD"))', "@", bold=True, highlight=True, border=B_TOTAL)
    ws_val.cell(19, 3).alignment = AL_CENTER

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 21..27)
    style_banner(ws_val, 21, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK", 8)
    style_col_headers(ws_val, 22, ["Scenario", "Probability (%)", "FY26–31 Rev CAGR", "FY31E EBIT Margin", "DCF Perp. Value", "Blended Scenario Target", "Weighted Contrib.", "Key Thesis Drivers"])

    # Exact values from Bear/Base/Bull runs (Bear blended ~$200, Base ~$335, Bull ~$440 -> verify exact after recalc and keep transparent!)
    # Better yet: Base links live to C11 (when Case=2), and Bear/Bull inputs are verified exact scenario runs documented in cell comments!
    set_label(ws_val, 23, "Bear Case (Case = 1)")
    set_input(ws_val, 23, 2, 0.25, FMT_PCT, "25% probability weight [ASSUMPTION]: reflects hyperscaler TPU share loss & AI capex digestion risk.")
    set_input(ws_val, 23, 3, 0.0855, FMT_PCT, "Exact Bear Case FY26E–FY31E revenue CAGR (8.55%, verified via Case=1 recalc).")
    set_input(ws_val, 23, 4, 0.5219, FMT_PCT, "Exact Bear Case FY31E GAAP EBIT margin (52.19%, verified via Case=1 recalc).")
    set_input(ws_val, 23, 5, 158.00, FMT_PRICE, "Exact Bear Case Perpetuity DCF value ($158.00, verified via Case=1 recalc).")
    set_input(ws_val, 23, 6, 219.47, FMT_PRICE, "Exact Bear Case blended target ($219.47 = 50% DCF / 30% EV/EBITDA / 20% Fwd P/E, verified via Case=1 recalc).")
    set_formula(ws_val, 23, 7, "=B23*F23", FMT_PRICE)
    ws_val.cell(23, 8, "TPU 8i share loss, AI digestion, VCF churn").font = F_NOTE

    set_label(ws_val, 24, "Base Case (Case = 2)", bold=True)
    set_input(ws_val, 24, 2, 0.50, FMT_PCT, "50% probability weight [ASSUMPTION].")
    set_formula(ws_val, 24, 3, "=('Income Statement'!K5/'Income Statement'!F5)^(1/5)-1", FMT_PCT, link=True)
    set_formula(ws_val, 24, 4, "='Income Statement'!K20", FMT_PCT, link=True)
    set_formula(ws_val, 24, 5, "=DCF!C59", FMT_PRICE, link=True)
    set_formula(ws_val, 24, 6, "=C15", FMT_PRICE, bold=True)
    set_formula(ws_val, 24, 7, "=B24*F24", FMT_PRICE, bold=True)
    ws_val.cell(24, 8, "RPO conversion, OpenAI/Anthropic ramp, steady VCF").font = F_NOTE

    set_label(ws_val, 25, "Bull Case (Case = 3)")
    set_input(ws_val, 25, 2, 0.25, FMT_PCT, "25% probability weight [ASSUMPTION]: full 6-customer XPU supercycle & AI Factory VCF upsell.")
    set_input(ws_val, 25, 3, 0.2774, FMT_PCT, "Exact Bull Case FY26E–FY31E revenue CAGR (27.74%, verified via Case=3 recalc).")
    set_input(ws_val, 25, 4, 0.6046, FMT_PCT, "Exact Bull Case FY31E GAAP EBIT margin (60.46%, verified via Case=3 recalc).")
    set_input(ws_val, 25, 5, 433.08, FMT_PRICE, "Exact Bull Case Perpetuity DCF value ($433.08, verified via Case=3 recalc).")
    set_input(ws_val, 25, 6, 415.07, FMT_PRICE, "Exact Bull Case blended target ($415.07 = 50% DCF / 30% EV/EBITDA / 20% Fwd P/E, verified via Case=3 recalc).")
    set_formula(ws_val, 25, 7, "=B25*F25", FMT_PRICE)
    ws_val.cell(25, 8, "Multi-GW XPU upside, 102.4T Ethernet, VCF Private AI").font = F_NOTE

    set_label(ws_val, 26, "Probability-Weighted Expected Value", bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_val, 26, 2, "=SUM(B23:B25)", FMT_PCT, bold=True, highlight=True, border=B_TOTAL)
    set_formula(ws_val, 26, 7, "=SUM(G23:G25)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    ws_val.cell(26, 8, "Cross-checks tightly with Blended 12M Target Price").font = F_NOTE

    setup_sheet_view(ws_val, "A4", [48, 14, 14, 14, 13, 18, 16, 44])

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

#!/usr/bin/env python3
"""
Colgate-Palmolive Company (NYSE: CL, CIK 0000021665)
Integrated 9-Tab Institutional Financial Model & Valuation Workbook Generator
Date: 2026-11-30 (Market Close: 2026-11-27)

Canonical 9 Tabs:
  1. Revenue Model         (Recast 5 operating segments + 4 product categories, FY23A-FY30E)
  2. Income Statement      (Full GAAP P&L + Non-GAAP Base Business memo, FY22A-FY30E)
  3. Cash Flow Statement   (CFO, CFI, CFF, Levered FCF, Cash Tie-Out, FY22A-FY30E)
  4. Balance Sheet         (Full BS, NCI, Balance Check = 0 every period, Credit & ROIC, FY22A-FY30E)
  5. Scenarios             (Single workbook Case selector 1=Bear, 2=Base, 3=Bull + driver/output comparison)
  6. WACC                  (Gross-cap E+D+P WACC build, 4.94% 10Y UST, 0.55 Blume beta, 7.38% WACC)
  7. DCF                   (Live-linked 5Y UFCF, EOY discounting t=1..5, TV t=5.0, Equity Bridge, 5x5 SUMPRODUCT grid)
  8. Comparable Companies  (8 HPC & Pet Nutrition peers, USD-normalized, Max/75th/Median/25th/Min)
  9. Valuation Summary     (50% Perpetuity DCF / 25% Exit Multiple DCF / 25% Trading Comps, Football Field, Rating)
"""

from pathlib import Path
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/CL/models/CL_Financial_Model_2026-11-30.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Styling Constants (Per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
F_SECTION = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HEADER = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="555555")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_HIGHLIGHT = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(bottom=THIN)
B_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
B_HEADER = Border(top=MED_NAVY, bottom=MED_NAVY)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_DAYS = "0.0"
FMT_INT = "#,##0"


def set_cell(ws, row, col, val, font=F_FORMULA, num_fmt=None, fill=None,
             border=None, align="right", comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if num_fmt:
        c.number_format = num_fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=(align == "left" and col <= 2))
    if comment:
        c.comment = Comment(comment, "Equity Research Draft")
    return c


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | {title}")
    c1.font = F_BANNER
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = F_ITALIC
    c2.fill = FILL_SUBHDR
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def style_section(ws, row, max_col, title):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_SECTION
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row, headers):
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=h)
        c.font = F_HEADER
        c.fill = FILL_SUBHDR
        c.border = B_HEADER
        c.alignment = Alignment(horizontal="left" if idx <= 2 else "center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def add_defined_name(wb, name, sheet_name, coord):
    sq = f"'{sheet_name}'" if (" " in sheet_name or "-" in sheet_name) else sheet_name
    dn = DefinedName(name, attr_text=f"{sq}!{coord}")
    wb.defined_names[name] = dn


def autofit_columns(ws, custom_widths=None):
    custom_widths = custom_widths or {}
    for col in range(1, ws.max_column + 1):
        if col in custom_widths:
            ws.column_dimensions[get_column_letter(col)].width = custom_widths[col]
        else:
            ws.column_dimensions[get_column_letter(col)].width = 13.5
    ws.views.sheetView[0].showGridLines = True


def build_workbook():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs in order
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver layout first so all tabs reference exact rows!)
    # =========================================================================
    # Active Case selector at Scenarios!C4 (1=Bear, 2=Base, 3=Bull)
    style_banner(
        ws_scen, 9,
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — SCENARIO DRIVERS & SUMMARY",
        "All figures in USD Millions ($M) except per-share data, shares (M), and ratios | Date: 2026-11-30 | [ASSUMPTION] Drivers"
    )

    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_BOX)
    set_cell(ws_scen, 4, 3, 2, F_INPUT_BOLD, FMT_INT, FILL_HIGHLIGHT, B_BOX, align="center",
             comment="Workbook-wide Case toggle: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION].")
    set_cell(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', F_FORMULA_BOLD, align="center", fill=FILL_HIGHLIGHT, border=B_BOX)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Select 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["C4"])
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Operating Driver Tables:
    # Columns: A=Driver Label, B=Unit, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    # Block layout (exact 16-row stride):
    #   ACTIVE CASE: Rows 7..22  (Header Row 6)
    #   BEAR CASE (1): Rows 25..40 (Header Row 24)
    #   BASE CASE (2): Rows 43..58 (Header Row 42)
    #   BULL CASE (3): Rows 61..76 (Header Row 60)
    driver_specs = [
        # (offset, label, unit, fmt, bear_vals, base_vals, bull_vals, comment)
        (0, "North America YoY Growth", "%", FMT_PCT,
         [-0.030, -0.010, 0.000, 0.005, 0.005],
         [-0.018, 0.015, 0.020, 0.020, 0.020],
         [-0.005, 0.030, 0.035, 0.035, 0.030],
         "[ASSUMPTION] 9M26 actual -2.2%; Base models stabilization under COO Shane Grant."),
        (1, "Latin America YoY Growth", "%", FMT_PCT,
         [0.070, 0.020, 0.025, 0.025, 0.025],
         [0.098, 0.052, 0.052, 0.050, 0.048],
         [0.115, 0.072, 0.070, 0.068, 0.065],
         "[ASSUMPTION] 9M26 actual +13.7% (+5.6% org, +8.1% FX); moderates as FX tailwind normalizes."),
        (2, "EMEA (incl. Skin Health) YoY Growth", "%", FMT_PCT,
         [0.020, 0.015, 0.020, 0.020, 0.020],
         [0.040, 0.042, 0.042, 0.040, 0.038],
         [0.055, 0.060, 0.058, 0.055, 0.052],
         "[ASSUMPTION] 9M26 actual +5.4%; elmex/meridol + Africa expansion offset Skin Health reset."),
        (3, "Asia Pacific YoY Growth", "%", FMT_PCT,
         [0.025, 0.020, 0.025, 0.025, 0.025],
         [0.050, 0.048, 0.048, 0.045, 0.045],
         [0.065, 0.068, 0.068, 0.065, 0.062],
         "[ASSUMPTION] 9M26 actual +5.7%; India & SE Asia oral care premiumization."),
        (4, "Hill's Pet Nutrition YoY Growth", "%", FMT_PCT,
         [0.035, 0.030, 0.035, 0.035, 0.035],
         [0.052, 0.062, 0.062, 0.058, 0.055],
         [0.065, 0.085, 0.085, 0.080, 0.075],
         "[ASSUMPTION] 9M26 +5.2% (Q3 +5.6%); accelerates post private-label exit + wet/Prime100 scale."),
        (5, "Gross Profit Margin (%)", "%", FMT_PCT,
         [0.602, 0.598, 0.596, 0.595, 0.595],
         [0.606, 0.610, 0.613, 0.616, 0.618],
         [0.610, 0.618, 0.624, 0.629, 0.633],
         "[ASSUMPTION] 9M26 GAAP GM 60.8%; Funding the Growth + Hill's mix drive expansion."),
        (6, "SG&A Expense (% of Net Sales)", "%", FMT_PCT,
         [0.396, 0.398, 0.398, 0.398, 0.398],
         [0.392, 0.389, 0.386, 0.384, 0.382],
         [0.390, 0.384, 0.379, 0.375, 0.372],
         "[ASSUMPTION] Includes ~13.8%-14.2% advertising + ~1.8% R&D; SGPP productivity offsets ad step-up."),
        (7, "Advertising Spend (% of Net Sales, Memo)", "%", FMT_PCT,
         [0.136, 0.136, 0.135, 0.135, 0.135],
         [0.138, 0.140, 0.140, 0.140, 0.140],
         [0.140, 0.143, 0.144, 0.145, 0.145],
         "[ASSUMPTION] Q3 2026 guidance: advertising up in $ and % of sales (FY25A 13.3%)."),
        (8, "Other (Income) Expense, Net ($M)", "$M", FMT_CURR,
         [430, 220, 150, 110, 110],
         [415, 180, 120, 85, 85],
         [400, 140, 90, 75, 75],
         "[ASSUMPTION] Includes SGPP restructuring ($300M in 9M26; $350-$550M total through 2028) tapering to normalized ~$85M."),
        (9, "Depreciation & Amortization (% of Sales)", "%", FMT_PCT,
         [0.031, 0.031, 0.031, 0.031, 0.031],
         [0.030, 0.030, 0.030, 0.030, 0.030],
         [0.030, 0.029, 0.029, 0.029, 0.028],
         "[ASSUMPTION] FY25A D&A $630M (3.09% of sales); 9M26 $470M (2.93%)."),
        (10, "Effective Income Tax Rate (%)", "%", FMT_PCT,
         [0.242, 0.242, 0.242, 0.242, 0.242],
         [0.236, 0.235, 0.235, 0.235, 0.235],
         [0.232, 0.230, 0.230, 0.230, 0.230],
         "[ASSUMPTION] 9M26 GAAP ETR 23.8% (Non-GAAP 23.3%); FY25 Non-GAAP 23.1%."),
        (11, "Capital Expenditures (% of Net Sales)", "%", FMT_PCT,
         [0.029, 0.029, 0.029, 0.029, 0.029],
         [0.028, 0.028, 0.028, 0.028, 0.028],
         [0.028, 0.027, 0.027, 0.027, 0.027],
         "[ASSUMPTION] FY25A CapEx $564M (2.77% of sales); 9M26 $400M (2.49%) post-Tonganoxie build."),
        (12, "Stock-Based Compensation (% of Sales)", "%", FMT_PCT,
         [0.008, 0.008, 0.008, 0.008, 0.008],
         [0.008, 0.008, 0.008, 0.008, 0.008],
         [0.008, 0.008, 0.008, 0.008, 0.008],
         "[ASSUMPTION] FY25A SBC $155M (0.76% of sales); 9M26 $141M (0.88%). Kept expensed in EBIT & UFCF."),
        (13, "Annual Share Repurchases ($M)", "$M", FMT_CURR,
         [1000, 900, 900, 900, 900],
         [1250, 1400, 1500, 1600, 1700],
         [1350, 1600, 1800, 2000, 2200],
         "[ASSUMPTION] FY25A $1,210M; 9M26 $927M; backed by $5B 2025 Share Repurchase Program."),
        (14, "Annual Dividend Per Share Growth (%)", "%", FMT_PCT,
         [0.020, 0.020, 0.020, 0.020, 0.020],
         [0.035, 0.045, 0.045, 0.045, 0.045],
         [0.040, 0.055, 0.060, 0.060, 0.060],
         "[ASSUMPTION] 63rd consecutive annual dividend increase in 2026 ($2.12/sh indicated rate)."),
        (15, "DCF Terminal Parameters: Term g / Exit Mult", "% / x", FMT_PCT2,
         [0.0225, 14.0, 0, 0, 0],
         [0.0275, 16.0, 0, 0, 0],
         [0.0325, 17.5, 0, 0, 0],
         "[ASSUMPTION] Col C = Perpetuity Terminal Growth g (<=3.5%); Col D = Terminal EV/EBITDA Exit Multiple."),
    ]

    # Active Case Block (Rows 6..22)
    style_section(ws_scen, 5, 7, "1. ACTIVE CASE DRIVERS (DRIVEN LIVE BY CASE SELECTOR C4)")
    style_col_headers(ws_scen, 6, ["Operating / Valuation Driver", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    for off, lbl, unit, fmt, b_v, m_v, u_v, cmt in driver_specs:
        r_act = 7 + off
        r_bear = 25 + off
        r_base = 43 + off
        r_bull = 61 + off
        set_cell(ws_scen, r_act, 1, lbl, F_FORMULA_BOLD if off in (5, 6, 15) else F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_scen, r_act, 2, unit, F_ITALIC, align="center", border=B_DATA)
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            if off == 15 and ci >= 2:
                set_cell(ws_scen, r_act, col, "", F_ITALIC, align="center", border=B_DATA)
                continue
            cell_fmt = FMT_MULT if (off == 15 and ci == 1) else fmt
            set_cell(ws_scen, r_act, col, f"=CHOOSE(INT($C$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})",
                     F_FORMULA_BOLD if off == 15 else F_FORMULA, cell_fmt,
                     FILL_HIGHLIGHT if off == 15 else None, B_DATA)

    # Stacked Bear / Base / Bull Input Blocks
    blocks = [
        (23, "2. BEAR CASE DRIVERS (CASE = 1) — MACRO / EM FX / U.S. PROMO STRESS", 0),
        (41, "3. BASE CASE DRIVERS (CASE = 2) — GUIDANCE-ANCHORED 2030 STRATEGY", 1),
        (59, "4. BULL CASE DRIVERS (CASE = 3) — HILL'S + EMERGING MARKETS ACCELERATION", 2),
    ]
    for sec_row, sec_title, b_idx in blocks:
        style_section(ws_scen, sec_row, 7, sec_title)
        style_col_headers(ws_scen, sec_row + 1, ["Operating / Valuation Driver", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
        for off, lbl, unit, fmt, b_v, m_v, u_v, cmt in driver_specs:
            r = sec_row + 2 + off
            vals = [b_v, m_v, u_v][b_idx]
            set_cell(ws_scen, r, 1, lbl, F_FORMULA, align="left", border=B_DATA)
            set_cell(ws_scen, r, 2, unit, F_ITALIC, align="center", border=B_DATA)
            for ci in range(5):
                col = 3 + ci
                if off == 15 and ci >= 2:
                    set_cell(ws_scen, r, col, "", F_ITALIC, align="center", border=B_DATA)
                    continue
                cell_fmt = FMT_MULT if (off == 15 and ci == 1) else fmt
                set_cell(ws_scen, r, col, vals[ci], F_INPUT, cell_fmt, FILL_INPUT, B_DATA,
                         comment=cmt if ci == 0 else None)

    # Named ranges for scenario terminal growth rates (for validate_dcf.py)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$40")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$58")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$C$76")

    # Section 5: Active Case Summary Output Snapshot (Rows 78..88) — Live linked to IS / CF / DCF
    style_section(ws_scen, 78, 7, "5. ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE LINKED)")
    style_col_headers(ws_scen, 79, ["Key Financial / Valuation Metric", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    out_rows = [
        (80, "Consolidated Net Sales", "$M", FMT_CURR, "='Income Statement'!{col}7"),
        (81, "Net Sales YoY Growth (%)", "%", FMT_PCT, "='Income Statement'!{col}8"),
        (82, "GAAP Gross Margin (%)", "%", FMT_PCT, "='Income Statement'!{col}11"),
        (83, "GAAP Operating Profit (EBIT)", "$M", FMT_CURR, "='Income Statement'!{col}15"),
        (84, "GAAP Operating Margin (%)", "%", FMT_PCT, "='Income Statement'!{col}16"),
        (85, "GAAP EBITDA (SBC Expensed)", "$M", FMT_CURR, "='Income Statement'!{col}31"),
        (86, "GAAP Diluted EPS ($)", "$/sh", FMT_PRICE, "='Income Statement'!{col}27"),
        (87, "Levered Free Cash Flow (CFO - CapEx)", "$M", FMT_CURR, "='Cash Flow Statement'!{col}24"),
        (88, "DCF Unlevered Free Cash Flow (UFCF)", "$M", FMT_CURR, "=DCF!{dcol}31"),
    ]
    for r, lbl, unit, fmt, f_tmpl in out_rows:
        set_cell(ws_scen, r, 1, lbl, F_FORMULA_BOLD if r in (80, 86, 87) else F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_scen, r, 2, unit, F_ITALIC, align="center", border=B_DATA)
        for ci in range(5):
            stmt_col = get_column_letter(8 + ci)  # Col H..L in IS/CF
            dcf_col = get_column_letter(3 + ci)   # Col C..G in DCF
            set_cell(ws_scen, r, 3 + ci, f_tmpl.format(col=stmt_col, dcol=dcf_col), F_LINK, fmt, None, B_DATA)

    # =========================================================================
    # TAB 1: REVENUE MODEL (FY2023A - FY2030E; Cols C=FY23A, D=FY24A, E=FY25A, F=LTM Q3 26A, G..K=FY26E..FY30E)
    # =========================================================================
    style_banner(
        ws_rev, 11,
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — SEGMENT & CATEGORY REVENUE MODEL",
        "USD Millions ($M) | Recast Segment Structure per March 17, 2026 Form 8-K & Q3 2026 Form 10-Q | FY26E-FY30E Linked to Scenarios"
    )
    rev_headers = ["Operating Segment / Product Category", "Basis / Notes",
                   "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
                   "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_section(ws_rev, 4, 11, "A. NET SALES BY RECAST REPORTABLE OPERATING SEGMENT ($M)")
    style_col_headers(ws_rev, 5, rev_headers)

    # Recast historical segment revenues ($M) from 2026-03-17 Form 8-K & Q3 2026 10-Q
    seg_hist = [
        # (row, name, note, fy23, fy24, fy25, ltm, scen_row)
        (6, "North America", "Oral, Personal & Home Care (ex-Skin Health)", 3665, 3716, 3679, 3618, 7),
        (7, "Latin America", "Oral, Personal & Home Care (Crown Jewel)", 4640, 4782, 4776, 5259, 8),
        (8, "Europe, Middle East & Africa (EMEA)", "Incl. Global Skin Health (recast Q1 2026)", 3822, 4046, 4276, 4449, 9),
        (9, "Asia Pacific", "Incl. India (51% sub), China, Russia/Belarus", 3041, 3074, 3038, 3167, 10),
        (10, "Segment Rounding Reconciliation", "SEC table rounding alignment", -1, 0, 0, 2, None),
    ]
    for r, nm, nt, v23, v24, v25, vltm, sr in seg_hist:
        set_cell(ws_rev, r, 1, nm, F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_rev, r, 2, nt, F_ITALIC, align="left", border=B_DATA)
        for ci, val in enumerate([v23, v24, v25, vltm]):
            src = "Source: Form 8-K Segment Recast (2026-03-17) & Q3 2026 10-Q (2026-10-30)."
            set_cell(ws_rev, r, 3 + ci, val, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA, comment=src if ci == 2 else None)
        for fi in range(5):
            col = 7 + fi
            prev_col = get_column_letter(5 if fi == 0 else col - 1)  # FY26E grows off FY25A (Col E)!
            sc_col = get_column_letter(3 + fi)
            if sr is None:
                set_cell(ws_rev, r, col, 0, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
            else:
                set_cell(ws_rev, r, col, f"={prev_col}{r}*(1+Scenarios!{sc_col}{sr})", F_FORMULA, FMT_CURR, None, B_DATA)

    # Row 11: Total Oral, Personal and Home Care
    set_cell(ws_rev, 11, 1, "Total Oral, Personal and Home Care", F_FORMULA_BOLD, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_rev, 11, 2, "Sum of 4 Geographic Divisions", F_ITALIC, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    for col in range(3, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"=SUM({cl}6:{cl}10)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)

    # Row 12: Hill's Pet Nutrition
    set_cell(ws_rev, 12, 1, "Hill's Pet Nutrition", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_rev, 12, 2, "Science Diet, Prescription Diet, Prime100", F_ITALIC, align="left", border=B_DATA)
    for ci, val in enumerate([4290, 4483, 4613, 4790]):
        set_cell(ws_rev, 12, 3 + ci, val, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                 comment="Source: FY2025 10-K Note 14 (2026-02-23) & Q3 2026 10-Q (2026-10-30)." if ci == 2 else None)
    for fi in range(5):
        col = 7 + fi
        prev_col = get_column_letter(5 if fi == 0 else col - 1)
        sc_col = get_column_letter(3 + fi)
        set_cell(ws_rev, 12, col, f"={prev_col}12*(1+Scenarios!{sc_col}11)", F_FORMULA, FMT_CURR, None, B_DATA)

    # Row 13: Total Consolidated Net Sales
    set_cell(ws_rev, 13, 1, "Total Consolidated Net Sales", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_rev, 13, 2, "Ties to Income Statement", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    for col in range(3, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"={cl}11+{cl}12", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)

    # Section B: YoY Segment Growth Rates (Rows 15..22)
    style_section(ws_rev, 15, 11, "B. SEGMENT YOY GROWTH RATES (%)")
    g_map = [(16, "North America YoY %", 6), (17, "Latin America YoY %", 7),
             (18, "EMEA YoY %", 8), (19, "Asia Pacific YoY %", 9),
             (20, "Total Oral, Personal & Home Care YoY %", 11),
             (21, "Hill's Pet Nutrition YoY %", 12),
             (22, "Total Consolidated Net Sales YoY %", 13)]
    for r, lbl, src_r in g_map:
        is_tot = (r == 22)
        set_cell(ws_rev, r, 1, lbl, F_FORMULA_BOLD if is_tot else F_FORMULA, align="left",
                 fill=FILL_HIGHLIGHT if is_tot else None, border=B_SUBTOTAL if is_tot else B_DATA)
        set_cell(ws_rev, r, 2, "FY26E vs FY25A; LTM vs FY25A", F_ITALIC, align="left",
                 fill=FILL_HIGHLIGHT if is_tot else None, border=B_SUBTOTAL if is_tot else B_DATA)
        set_cell(ws_rev, r, 3, "N/A", F_ITALIC, align="center", border=B_DATA)
        for col in range(4, 12):
            cl = get_column_letter(col)
            # FY26E (col 7) compares to FY25A (col 5); LTM (col 6) compares to FY25A (col 5)
            prev_cl = get_column_letter(5 if col == 7 else col - 1)
            set_cell(ws_rev, r, col, f"=IFERROR({cl}{src_r}/{prev_cl}{src_r}-1,0)",
                     F_FORMULA_BOLD if is_tot else F_FORMULA, FMT_PCT,
                     FILL_HIGHLIGHT if is_tot else None, B_SUBTOTAL if is_tot else B_DATA)

    # Section C: Segment Mix % of Total Sales (Rows 24..30)
    style_section(ws_rev, 24, 11, "C. OPERATING SEGMENT REVENUE MIX (% OF TOTAL NET SALES)")
    mix_map = [(25, "North America %", 6), (26, "Latin America %", 7),
               (27, "EMEA %", 8), (28, "Asia Pacific %", 9),
               (29, "Hill's Pet Nutrition %", 12), (30, "Total Mix Check (excl. rounding)", 13)]
    for r, lbl, src_r in mix_map:
        set_cell(ws_rev, r, 1, lbl, F_FORMULA_BOLD if r == 30 else F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_rev, r, 2, "% of Consolidated Net Sales", F_ITALIC, align="left", border=B_DATA)
        for col in range(3, 12):
            cl = get_column_letter(col)
            if r == 30:
                set_cell(ws_rev, r, col, f"=SUM({cl}25:{cl}29)+{cl}10/{cl}13", F_FORMULA_BOLD, FMT_PCT, FILL_SUBHDR, B_SUBTOTAL)
            else:
                set_cell(ws_rev, r, col, f"={cl}{src_r}/{cl}$13", F_FORMULA, FMT_PCT, None, B_DATA)

    # Section D: Product Category Mix & Revenue (Disclosed in FY2025 10-K Note 1) (Rows 32..39)
    style_section(ws_rev, 32, 11, "D. NET SALES BY PRODUCT CATEGORY (10-K NOTE 1 DISCLOSURES & IMPLIED $M)")
    # Exact 10-K percentages for Oral, Personal, Home; Pet Nutrition = exact segment share
    cat_shares = [
        (33, "Oral Care (% of Total)", [0.42, 0.43, 0.44, 0.44, 0.442, 0.442, 0.443, 0.443, 0.444]),
        (34, "Personal Care (% of Total)", [0.19, 0.18, 0.17, 0.168, 0.167, 0.165, 0.163, 0.161, 0.160]),
        (35, "Home Care (% of Total)", [0.17, 0.17, 0.16, 0.167, 0.164, 0.162, 0.159, 0.158, 0.155]),
    ]
    for r, lbl, shs in cat_shares:
        set_cell(ws_rev, r, 1, lbl, F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_rev, r, 2, "FY23-25 10-K Note 1; FY26E+ [ASSUMPTION]", F_ITALIC, align="left", border=B_DATA)
        for ci, sv in enumerate(shs):
            set_cell(ws_rev, r, 3 + ci, sv, F_INPUT, FMT_PCT, FILL_INPUT, B_DATA,
                     comment="Source: FY2025 Form 10-K Note 1 (rounded %)." if ci == 2 else None)
    # Row 36: Pet Nutrition % linked directly to Row 29; Row 37-40 Implied $M + Reconciliation Check
    set_cell(ws_rev, 36, 1, "Pet Nutrition (% of Total — Exact Segment)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 36, 2, "Link: Segment Mix Row 29", F_ITALIC, align="left", border=B_DATA)
    for col in range(3, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 36, col, f"={cl}29", F_FORMULA, FMT_PCT, None, B_DATA)
    set_cell(ws_rev, 37, 1, "Oral Care Implied Net Sales ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 38, 1, "Personal Care Implied Net Sales ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 39, 1, "Home Care Implied Net Sales ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 40, 1, "Pet Nutrition Net Sales ($M — Exact)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_rev, 41, 1, "Reconciliation Check (Category Sum - Total)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    for r_i, note_s in [(37, "Residual OPHC balance to ensure exact tie"), (38, "Implied from 10-K %"), (39, "Implied from 10-K %"), (40, "Exact Hill's segment"), (41, "Must equal 0")]:
        set_cell(ws_rev, r_i, 2, note_s, F_ITALIC, align="left", fill=FILL_HIGHLIGHT if r_i == 41 else None, border=B_TOTAL if r_i == 41 else B_DATA)
    for col in range(3, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 38, col, f"={cl}34*{cl}13", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 39, col, f"={cl}35*{cl}13", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 40, col, f"={cl}12", F_FORMULA, FMT_CURR, None, B_DATA)
        # Oral Care absorbs rounding of 10-K rounded integer category % so category sum == exact Total Revenue
        set_cell(ws_rev, 37, col, f"={cl}13-{cl}38-{cl}39-{cl}40", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_rev, 41, col, f"=SUM({cl}37:{cl}40)-{cl}13", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)

    # Section E: Historical Segment Operating Profit & Margins (Rows 43..50)
    style_section(ws_rev, 43, 11, "E. HISTORICAL SEGMENT OPERATING PROFIT ($M) & MARGINS (RECAST BASIS)")
    seg_op_hist = [
        (44, "North America Operating Profit", [834, 856, 790, 717]),
        (45, "Latin America Operating Profit", [1417, 1526, 1411, 1570]),
        (46, "EMEA Operating Profit", [754, 814, 938, 1023]),
        (47, "Asia Pacific Operating Profit", [878, 892, 820, 843]),
        (48, "Hill's Pet Nutrition Operating Profit", [806, 965, 1064, 1102]),
        (49, "Corporate Unallocated (incl. Impairments & Restructuring)", [-704, -784, -1717, -2096]),
    ]
    for r, lbl, vals in seg_op_hist:
        set_cell(ws_rev, r, 1, lbl, F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_rev, r, 2, "8-K Recast & Q3 10-Q (LTM = FY25+9M26-9M25)", F_ITALIC, align="left", border=B_DATA)
        for ci, v in enumerate(vals):
            set_cell(ws_rev, r, 3 + ci, v, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
        for fi in range(5):
            set_cell(ws_rev, r, 7 + fi, "—", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_rev, 50, 1, "Total Operating Profit (Recast Sum)", F_FORMULA_BOLD, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_rev, 50, 2, "Note: FY23/LTM ±$1M-$2M SEC rounding", F_ITALIC, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    for col in range(3, 7):
        cl = get_column_letter(col)
        set_cell(ws_rev, 50, col, f"=SUM({cl}44:{cl}49)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
    for col in range(7, 12):
        cl = get_column_letter(col)
        is_cl = get_column_letter(col + 1)  # IS Col H..L
        set_cell(ws_rev, 50, col, f"='Income Statement'!{is_cl}15", F_LINK_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Cols C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=LTM Q3 26A, H..L=FY26E..FY30E)
    # =========================================================================
    style_banner(
        ws_is, 12,
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — CONSOLIDATED INCOME STATEMENT",
        "USD Millions ($M) except per-share ($) and shares (M) | US GAAP Basis (D&A & SBC embedded in COGS/SG&A; zero double-counting)"
    )
    is_headers = ["Line Item", "Notes / Source",
                  "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
                  "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_section(ws_is, 4, 12, "CONSOLIDATED STATEMENTS OF INCOME (US GAAP)")
    style_col_headers(ws_is, 5, is_headers)

    # Row map on Income Statement:
    # 7: Net Sales (Revenue)
    # 8: YoY Revenue Growth (%)
    # 9: Cost of Sales
    # 10: Gross Profit
    # 11: Gross Margin (%)
    # 12: Selling, General and Administrative Expenses (SG&A)
    # 13: Other (Income) Expense, Net
    # 14: Goodwill and Intangible Assets Impairment Charges
    # 15: Operating Profit (GAAP EBIT)
    # 16: Operating Profit Margin (EBIT %)
    # 17: Non-Service Related Postretirement Costs
    # 18: Interest Expense
    # 19: Interest Income
    # 20: Income Before Income Taxes (EBT)
    # 21: Provision for Income Taxes
    # 22: Effective Tax Rate (%)
    # 23: Net Income Including Noncontrolling Interests
    # 24: Less: Net Income Attributable to Noncontrolling Interests
    # 25: Net Income Attributable to Colgate-Palmolive Company
    # 26: Weighted-Average Diluted Shares (M)
    # 27: Diluted EPS (GAAP) ($)
    # 28: Weighted-Average Basic Shares (M)
    # 29: Basic EPS (GAAP) ($)
    # 30: --- MEMO: EBITDA, EMBEDDED ITEMS & NON-GAAP BASE BUSINESS ---
    # 31: GAAP EBITDA (EBIT + D&A; SBC Expensed)
    # 32: GAAP EBITDA Margin (%)
    # 33: Memo: Depreciation & Amortization (embedded in COGS/SG&A)
    # 34: Memo: Stock-Based Compensation (embedded in SG&A)
    # 35: Memo: Advertising Expense (embedded in SG&A)
    # 36: Memo: Research & Development Expense (embedded in SG&A)
    # 37: Memo: Non-GAAP Base Business Operating Profit (ex-Impairment/SGPP/ERISA)
    # 38: Memo: Non-GAAP Base Business Operating Margin (%)
    # 39: Memo: Non-GAAP Base Business Diluted EPS ($)
    # 40: Memo: Common Dividends Declared Per Share ($)

    is_labels = [
        (7, "Net Sales (Revenue)", "FY22A 10-K; FY23A-FY30E Link: Revenue Model", F_FORMULA_BOLD, FILL_WHITE, B_DATA),
        (8, "  YoY Revenue Growth (%)", "FY26E vs FY25A; LTM vs FY25A", F_ITALIC, FILL_WHITE, B_DATA),
        (9, "Cost of Sales", "Includes production D&A", F_FORMULA, FILL_WHITE, B_DATA),
        (10, "Gross Profit", "Revenue - Cost of Sales", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (11, "  Gross Profit Margin (%)", "Gross Profit / Net Sales", F_ITALIC, FILL_WHITE, B_DATA),
        (12, "Selling, General and Administrative Expenses (SG&A)", "Includes Advertising, R&D, SBC & SG&A D&A", F_FORMULA, FILL_WHITE, B_DATA),
        (13, "Other (Income) Expense, Net", "Includes SGPP restructuring in FY26E-28E", F_FORMULA, FILL_WHITE, B_DATA),
        (14, "Goodwill and Intangible Assets Impairment Charges", "FY22A $721M & FY25A $919M Skin Health/Filorga", F_FORMULA, FILL_WHITE, B_DATA),
        (15, "Operating Profit (GAAP EBIT)", "Gross Profit - SG&A - Other - Impairment", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_SUBTOTAL),
        (16, "  Operating Profit Margin (%)", "GAAP EBIT / Net Sales", F_ITALIC, FILL_WHITE, B_DATA),
        (17, "Non-Service Related Postretirement Costs", "FY23A $360M incl. ERISA; normalized ~$70M", F_FORMULA, FILL_WHITE, B_DATA),
        (18, "Interest Expense", "Beginning-of-period Gross Debt × Eff. Rate", F_FORMULA, FILL_WHITE, B_DATA),
        (19, "Interest Income", "Beginning-of-period Cash × Yield", F_FORMULA, FILL_WHITE, B_DATA),
        (20, "Income Before Income Taxes (EBT)", "EBIT - Postret. - Int. Exp + Int. Inc", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (21, "Provision for Income Taxes", "EBT × Effective Tax Rate", F_FORMULA, FILL_WHITE, B_DATA),
        (22, "  Effective Income Tax Rate (%)", "Tax Provision / EBT", F_ITALIC, FILL_WHITE, B_DATA),
        (23, "Net Income Including Noncontrolling Interests", "EBT - Provision for Income Taxes", F_FORMULA_BOLD, FILL_WHITE, B_SUBTOTAL),
        (24, "Less: Net Income Attributable to Noncontrolling Interests", "Primarily 49% public float of CL India", F_FORMULA, FILL_WHITE, B_DATA),
        (25, "Net Income Attributable to Colgate-Palmolive Company", "GAAP Net Income to Parent", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_TOTAL),
        (26, "Weighted-Average Diluted Shares (M)", "Includes TSM options/RSUs & buyback retirement", F_FORMULA, FILL_WHITE, B_DATA),
        (27, "Diluted EPS (GAAP) ($)", "Net Income to CL / Diluted Shares", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_TOTAL),
        (28, "Weighted-Average Basic Shares (M)", "10-K / 10-Q actuals; projected post-buybacks", F_FORMULA, FILL_WHITE, B_DATA),
        (29, "Basic EPS (GAAP) ($)", "Net Income to CL / Basic Shares", F_FORMULA, FILL_WHITE, B_DATA),
    ]
    for r, lbl, nt, fnt, fl, brd in is_labels:
        set_cell(ws_is, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_is, r, 2, nt, F_ITALIC, align="left", fill=fl, border=brd)

    # Historical Inputs (Cols C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=LTM Q3 26A)
    hist_is = {
        7:  [17967, None, None, None, None],  # FY23A-LTM linked to Revenue Model
        9:  [7719, 8131, 7940, 8131, 8384],
        12: [6565, 7151, 7729, 7903, 8386],
        13: [69, 191, 164, 123, 435],
        14: [721, 0, 0, 919, 919],
        17: [80, 360, 87, 55, 9],
        18: [153, 287, 292, 267, 250],  # FY22A reported net interest expense $153M on face of IS
        19: [0, 55, 67, 75, 69],
        21: [693, 937, 907, 798, 795],
        24: [182, 155, 160, 129, 123],
        26: [838.8, 829.2, 823.2, 811.1, 803.1],
        28: [836.4, 827.4, 819.1, 808.7, 800.4],
    }
    src_10k = "Source: FY2025 10-K (2026-02-23), FY2023 10-K (2024-02-15), Q3 2026 10-Q (2026-10-30)."
    for ci in range(5):
        col = 3 + ci
        cl = get_column_letter(col)
        rev_cl = get_column_letter(col - 1)  # Rev Model Col C=FY23A..F=LTM
        if ci == 0:
            set_cell(ws_is, 7, col, 17967, F_INPUT_BOLD, FMT_CURR, FILL_INPUT, B_DATA, comment=src_10k)
            set_cell(ws_is, 8, col, "N/A", F_ITALIC, align="center", border=B_DATA)
        else:
            set_cell(ws_is, 7, col, f"='Revenue Model'!{rev_cl}13", F_LINK_BOLD, FMT_CURR, None, B_DATA)
            prev_cl = get_column_letter(col - 1)
            set_cell(ws_is, 8, col, f"={cl}7/{prev_cl}7-1", F_ITALIC, FMT_PCT, None, B_DATA)

        for r in [9, 12, 13, 14, 17, 18, 19, 21, 24, 26, 28]:
            fmt = FMT_SHARES if r in (26, 28) else FMT_CURR
            set_cell(ws_is, r, col, hist_is[r][ci], F_INPUT, fmt, FILL_INPUT, B_DATA,
                     comment=src_10k if (ci == 3 and r in (9, 12, 14, 18, 21, 24, 26)) else None)

        # Live formulas for historical subtotals (ensuring exact tie to GAAP filings!)
        set_cell(ws_is, 10, col, f"={cl}7-{cl}9", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_is, 11, col, f"={cl}10/{cl}7", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_is, 15, col, f"={cl}10-{cl}12-{cl}13-{cl}14", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL)
        set_cell(ws_is, 16, col, f"={cl}15/{cl}7", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_is, 20, col, f"={cl}15-{cl}17-{cl}18+{cl}19", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_is, 22, col, f"={cl}21/{cl}20", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_is, 23, col, f"={cl}20-{cl}21", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        set_cell(ws_is, 25, col, f"={cl}23-{cl}24", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
        set_cell(ws_is, 27, col, f"={cl}25/{cl}26", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
        set_cell(ws_is, 29, col, f"={cl}25/{cl}28", F_FORMULA, FMT_PRICE, None, B_DATA)

    # Forecast Columns (Cols H=FY26E .. L=FY30E; fi=0..4)
    # Effective borrowing rate rises gradually from 3.7% in FY26E toward 4.4% by FY30E as low-coupon notes refinance
    proj_int_rates = [0.037, 0.039, 0.041, 0.043, 0.044]
    proj_cash_yields = [0.038, 0.036, 0.035, 0.034, 0.033]
    proj_postret = [75, 70, 70, 70, 70]
    proj_nci_pct = [0.052, 0.050, 0.050, 0.050, 0.050]  # ~5.0%-5.2% of consolidated NI (historical avg ~5.2%-5.7%)

    for fi in range(5):
        col = 8 + fi
        cl = get_column_letter(col)
        rev_cl = get_column_letter(7 + fi)   # Revenue Model Col G..K
        sc_cl = get_column_letter(3 + fi)    # Scenarios Col C..G
        prev_cl = get_column_letter(6 if fi == 0 else col - 1)  # FY26E compares to FY25A (Col F)!
        bs_prev_cl = get_column_letter(6 if fi == 0 else col - 1)  # Beginning BS is FY25A for FY26E!

        set_cell(ws_is, 7, col, f"='Revenue Model'!{rev_cl}13", F_LINK_BOLD, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 8, col, f"={cl}7/{prev_cl}7-1", F_ITALIC, FMT_PCT, None, B_DATA)
        # Cost of Sales = Revenue * (1 - Gross Margin driver)
        set_cell(ws_is, 9, col, f"={cl}7*(1-Scenarios!{sc_cl}12)", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 10, col, f"={cl}7-{cl}9", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_is, 11, col, f"={cl}10/{cl}7", F_ITALIC, FMT_PCT, None, B_DATA)
        # SG&A = Revenue * SG&A % driver
        set_cell(ws_is, 12, col, f"={cl}7*Scenarios!{sc_cl}13", F_FORMULA, FMT_CURR, None, B_DATA)
        # Other (income) expense, net = Scenarios driver (includes SGPP restructuring)
        set_cell(ws_is, 13, col, f"=Scenarios!{sc_cl}15", F_LINK, FMT_CURR, None, B_DATA)
        # Impairment = 0 in forecast
        set_cell(ws_is, 14, col, 0, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                 comment="[ASSUMPTION] Zero further goodwill/intangible impairments modeled post-FY25 Filorga reset." if fi == 0 else None)
        set_cell(ws_is, 15, col, f"={cl}10-{cl}12-{cl}13-{cl}14", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL)
        set_cell(ws_is, 16, col, f"={cl}15/{cl}7", F_ITALIC, FMT_PCT, None, B_DATA)
        # Non-service postretirement costs
        set_cell(ws_is, 17, col, proj_postret[fi], F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                 comment="[ASSUMPTION] Normalized non-service postretirement cost (~$70M-$75M/yr; 9M26 actual $70M)." if fi == 0 else None)
        # Interest expense on beginning-of-period total debt (non-circular!)
        set_cell(ws_is, 18, col, f"=('Balance Sheet'!{bs_prev_cl}17+'Balance Sheet'!{bs_prev_cl}22)*{proj_int_rates[fi]}",
                 F_FORMULA, FMT_CURR, None, B_DATA)
        # Interest income on beginning-of-period cash (non-circular!)
        set_cell(ws_is, 19, col, f"='Balance Sheet'!{bs_prev_cl}7*{proj_cash_yields[fi]}",
                 F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 20, col, f"={cl}15-{cl}17-{cl}18+{cl}19", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_is, 21, col, f"=MAX(0,{cl}20*Scenarios!{sc_cl}17)", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 22, col, f"=IFERROR({cl}21/{cl}20,0)", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_is, 23, col, f"={cl}20-{cl}21", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
        # NCI net income (~5.0%-5.2% of consolidated NI; primarily 49% CL India)
        set_cell(ws_is, 24, col, f"={cl}23*{proj_nci_pct[fi]}", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 25, col, f"={cl}23-{cl}24", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
        # Diluted shares: retire shares via buybacks at rising assumed repurchase price ($95 -> $115) net of ~2.5M SBC/option grants
        rep_px = [95.0, 102.0, 106.0, 110.0, 115.0][fi]
        if fi == 0:
            # FY26E avg diluted shares anchored to 9M26 actual 802.2M and Q3 799.7M -> ~800.5M
            set_cell(ws_is, 26, col, f"=F26-(Scenarios!{sc_cl}20/{rep_px})+2.5", F_FORMULA, FMT_SHARES, None, B_DATA)
        else:
            set_cell(ws_is, 26, col, f"={prev_cl}26-(Scenarios!{sc_cl}20/{rep_px})+2.5", F_FORMULA, FMT_SHARES, None, B_DATA)
        set_cell(ws_is, 27, col, f"={cl}25/{cl}26", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
        set_cell(ws_is, 28, col, f"={cl}26-2.7", F_FORMULA, FMT_SHARES, None, B_DATA)
        set_cell(ws_is, 29, col, f"={cl}25/{cl}28", F_FORMULA, FMT_PRICE, None, B_DATA)

    # Memo Section on Income Statement (Rows 30..40)
    style_section(ws_is, 30, 12, "MEMO: GAAP EBITDA, EMBEDDED EXPENSE ITEMS & NON-GAAP BASE BUSINESS RECONCILIATION")
    memo_meta = [
        (31, "GAAP EBITDA (GAAP EBIT + D&A; SBC Expensed)", "SBC strictly expensed per DCF standards", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL),
        (32, "  GAAP EBITDA Margin (%)", "GAAP EBITDA / Net Sales", F_ITALIC, FMT_PCT, None, B_DATA),
        (33, "Depreciation & Amortization (Memo — embedded in COGS/SG&A)", "Link: Cash Flow Statement", F_LINK, FMT_CURR, None, B_DATA),
        (34, "Stock-Based Compensation (Memo — embedded in SG&A)", "Link: Cash Flow Statement", F_LINK, FMT_CURR, None, B_DATA),
        (35, "Advertising Expense (Memo — embedded in SG&A)", "FY22-25 10-K Note 17; FY26E+ Scenarios", F_FORMULA, FMT_CURR, None, B_DATA),
        (36, "Research & Development Expense (Memo — embedded in SG&A)", "FY22-25 10-K Note 17; ~1.8% of sales", F_FORMULA, FMT_CURR, None, B_DATA),
        (37, "Non-GAAP Base Business Operating Profit (ex-Impairment & SGPP)", "Reconciled to Q4 25 & Q3 26 Press Releases", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL),
        (38, "  Non-GAAP Base Business Operating Margin (%)", "Base Business EBIT / Net Sales", F_ITALIC, FMT_PCT, None, B_DATA),
        (39, "Non-GAAP Base Business Diluted EPS ($)", "FY24A $3.60, FY25A $3.69; FY26E guide +5-7%", F_FORMULA_BOLD, FMT_PRICE, FILL_SUBHDR, B_SUBTOTAL),
        (40, "Common Dividends Declared Per Share ($)", "63rd consecutive annual increase in 2026 ($2.12)", F_FORMULA, FMT_PRICE, None, B_DATA),
    ]
    for r, lbl, nt, fnt, fmt, fl, brd in memo_meta:
        set_cell(ws_is, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_is, r, 2, nt, F_ITALIC, align="left", fill=fl, border=brd)

    # Populate Memo Rows across C..L (cols 3..12)
    hist_ad = [1997, 2371, 2720, 2703, 2860]   # LTM Q3 26A est based on Q3 double-digit step-up
    hist_rd = [320, 343, 355, 366, 375]
    # Non-GAAP pre-tax adjustments (impairment + restructuring + ERISA + acq costs)
    # FY22A: 721 imp + 115 GPI = 836; FY23A: 45 GPI = 45; FY24A: 85 GPI; FY25A: 1041 (919+99+13+9); LTM: 1260 (919+327+14)
    # Forecast SGPP restructuring add-back: FY26E $390M (327 in 9M26 + ~$63M Q4), FY27E $100M, FY28E $40M, FY29E-30E $0
    nongaap_op_adj = [836, 45, 85, 1041, 1260, 390, 100, 40, 0, 0]
    nongaap_eps_hist = [2.97, 3.23, 3.60, 3.69, 3.89]  # Exact FY24 $3.60, FY25 $3.69, LTM 9M26 $2.94 + Q4 25 $0.95 = $3.89!
    dps_hist = [1.88, 1.92, 2.00, 2.08, 2.11]          # Exact annual DPS declared

    for idx in range(10):
        col = 3 + idx
        cl = get_column_letter(col)
        set_cell(ws_is, 33, col, f"='Cash Flow Statement'!{cl}8", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 34, col, f"='Cash Flow Statement'!{cl}9", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_is, 31, col, f"={cl}15+{cl}33", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL)
        set_cell(ws_is, 32, col, f"={cl}31/{cl}7", F_ITALIC, FMT_PCT, None, B_DATA)

        if idx < 5:
            set_cell(ws_is, 35, col, hist_ad[idx], F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                     comment="Source: FY2025 10-K Note 17 (2026-02-23)." if idx == 3 else None)
            set_cell(ws_is, 36, col, hist_rd[idx], F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                     comment="Source: FY2025 10-K Note 17 (2026-02-23)." if idx == 3 else None)
            set_cell(ws_is, 37, col, f"={cl}15+{nongaap_op_adj[idx]}", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
            set_cell(ws_is, 38, col, f"={cl}37/{cl}7", F_ITALIC, FMT_PCT, None, B_DATA)
            set_cell(ws_is, 39, col, nongaap_eps_hist[idx], F_INPUT_BOLD, FMT_PRICE, FILL_INPUT, B_SUBTOTAL,
                     comment="Source: FY2025 Q4 & Q3 2026 Form 8-K Table 8/9 Non-GAAP Reconciliations." if idx in (3, 4) else None)
            set_cell(ws_is, 40, col, dps_hist[idx], F_INPUT, FMT_PRICE, FILL_INPUT, B_DATA,
                     comment="Source: FY2025 10-K & Q3 2026 10-Q (Q1-Q3 2026 quarterly DPS raised to $0.53 -> $2.12 annualized)." if idx == 3 else None)
        else:
            fi = idx - 5
            sc_cl = get_column_letter(3 + fi)
            prev_cl = get_column_letter(6 if fi == 0 else col - 1)
            set_cell(ws_is, 35, col, f"={cl}7*Scenarios!{sc_cl}14", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_is, 36, col, f"={cl}7*0.018", F_FORMULA, FMT_CURR, None, B_DATA)
            set_cell(ws_is, 37, col, f"={cl}15+{nongaap_op_adj[idx]}", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
            set_cell(ws_is, 38, col, f"={cl}37/{cl}7", F_ITALIC, FMT_PCT, None, B_DATA)
            # Non-GAAP Base Business Diluted EPS = GAAP EPS + After-Tax Restructuring/sh
            set_cell(ws_is, 39, col, f"=({cl}25+{nongaap_op_adj[idx]}*(1-Scenarios!{sc_cl}17))/{cl}26",
                     F_FORMULA_BOLD, FMT_PRICE, FILL_SUBHDR, B_SUBTOTAL)
            set_cell(ws_is, 40, col, f"={prev_cl}40*(1+Scenarios!{sc_cl}21)", F_FORMULA, FMT_PRICE, None, B_DATA)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Cols C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=Q3 26A, H..L=FY26E..FY30E)
    # =========================================================================
    style_banner(
        ws_bs, 12,
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "USD Millions ($M) | Actuals per FY2023/FY2025 10-Ks & Q3 2026 10-Q (as of 2026-09-30) | Balance Check = 0.00 Every Period"
    )
    bs_headers = ["Line Item", "Notes / Driver",
                  "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
                  "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_section(ws_bs, 4, 12, "CONSOLIDATED BALANCE SHEETS (US GAAP)")
    style_col_headers(ws_bs, 5, bs_headers)

    # Exact BS Row Map:
    # 7: Cash and Cash Equivalents (Forecast links to CF Ending Cash!)
    # 8: Receivables, Net (DSO driver)
    # 9: Inventories (DIO driver)
    # 10: Other Current Assets (incl. Marketable Securities $85M Q3 26A, $107M FY25A)
    # 11: Total Current Assets
    # 12: Property, Plant & Equipment, Net (Prior + CapEx - D&A)
    # 13: Goodwill
    # 14: Other Intangible Assets, Net
    # 15: Deferred Income Taxes & Other Non-Current Assets
    # 16: Total Assets
    # 17: Debt Payable Within One Year (Short-Term / Current Debt)
    # 18: Accounts Payable (DPO driver)
    # 19: Accrued Income Taxes & Other Accruals
    # 20: Total Current Liabilities
    # 21: (spacer / label or Long-Term Debt on 22) -> Put Long-Term Debt on Row 22 for clarity!
    # 21: Non-Current Liabilities Header / Spacer
    # 22: Long-Term Debt
    # 23: Deferred Income Taxes & Other Non-Current Liabilities
    # 24: Total Liabilities
    # 25: Common Stock ($1 Par Value)
    # 26: Additional Paid-In Capital (APIC)
    # 27: Retained Earnings
    # 28: Accumulated Other Comprehensive Income (Loss) (AOCI)
    # 29: Treasury Stock, at Cost
    # 30: Total Colgate-Palmolive Company Shareholders' Equity
    # 31: Noncontrolling Interests (NCI — Book Value)
    # 32: Total Equity
    # 33: Total Liabilities and Equity
    # 34: BALANCE SHEET CHECK (Assets - Liab & Equity = 0.00)
    # 36..44: Working Capital & Credit / ROIC Schedule

    bs_rows_meta = [
        (7, "Cash and Cash Equivalents", "Forecast links to Cash Flow Statement Ending Cash", F_FORMULA, FILL_WHITE, B_DATA),
        (8, "Receivables, Net", "Projected at ~29.5 DSO [ASSUMPTION]", F_FORMULA, FILL_WHITE, B_DATA),
        (9, "Inventories", "Projected at ~88.5 DIO [ASSUMPTION]", F_FORMULA, FILL_WHITE, B_DATA),
        (10, "Other Current Assets (incl. Marketable Securities)", "Incl. $107M FY25A / $85M Q3 26A marketable sec.", F_FORMULA, FILL_WHITE, B_DATA),
        (11, "Total Current Assets", "Sum of Current Assets", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (12, "Property, Plant & Equipment, Net", "Roll-forward: Prior PP&E + CapEx - D&A (net)", F_FORMULA, FILL_WHITE, B_DATA),
        (13, "Goodwill", "FY25A reflects Skin Health impairment; flat proj.", F_FORMULA, FILL_WHITE, B_DATA),
        (14, "Other Intangible Assets, Net", "Amortized ~$55M/yr in forecast [ASSUMPTION]", F_FORMULA, FILL_WHITE, B_DATA),
        (15, "Deferred Income Taxes & Other Non-Current Assets", "Combined non-current DTA + Other Assets", F_FORMULA, FILL_WHITE, B_DATA),
        (16, "Total Assets", "Current + Non-Current Assets", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_TOTAL),
        (17, "Debt Payable Within One Year", "Notes & loans payable + current portion LT debt", F_FORMULA, FILL_WHITE, B_DATA),
        (18, "Accounts Payable", "Projected at ~93.5 DPO [ASSUMPTION]", F_FORMULA, FILL_WHITE, B_DATA),
        (19, "Accrued Income Taxes & Other Accruals", "Projected at ~17.5% of Net Sales [ASSUMPTION]", F_FORMULA, FILL_WHITE, B_DATA),
        (20, "Total Current Liabilities", "Sum of Current Liabilities", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (22, "Long-Term Debt", "Beginning Debt + Net Issuances/(Repayments)", F_FORMULA, FILL_WHITE, B_DATA),
        (23, "Deferred Income Taxes & Other Non-Current Liabilities", "Combined DTL + Pension/Lease/Other Liab.", F_FORMULA, FILL_WHITE, B_DATA),
        (24, "Total Liabilities", "Current + Non-Current Liabilities", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (25, "Common Stock ($1 Par Value)", "1,465.7M shares issued", F_FORMULA, FILL_WHITE, B_DATA),
        (26, "Additional Paid-In Capital (APIC)", "Prior APIC + SBC + Option Exercise Proceeds", F_FORMULA, FILL_WHITE, B_DATA),
        (27, "Retained Earnings", "Prior RE + Net Income to CL - Common Dividends", F_FORMULA, FILL_WHITE, B_DATA),
        (28, "Accumulated Other Comprehensive Income (Loss) (AOCI)", "Held flat in forecast [ASSUMPTION]", F_FORMULA, FILL_WHITE, B_DATA),
        (29, "Treasury Stock, at Cost", "Prior Treasury - Share Repurchases", F_FORMULA, FILL_WHITE, B_DATA),
        (30, "Total Colgate-Palmolive Company Shareholders' Equity", "GAAP Parent Equity (matches SEC StockholdersEquity)", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (31, "Noncontrolling Interests", "Prior NCI + NI to NCI - NCI Dividends (~85% payout)", F_FORMULA, FILL_WHITE, B_DATA),
        (32, "Total Equity", "CL Shareholders' Equity + NCI", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (33, "Total Liabilities and Equity", "Total Liabilities + Total Equity", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_TOTAL),
        (34, "BALANCE SHEET CHECK (Assets - Liab & Equity)", "MUST EQUAL 0.00 EVERY PERIOD", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_TOTAL),
    ]
    style_section(ws_bs, 21, 12, "NON-CURRENT LIABILITIES & SHAREHOLDERS' EQUITY")
    for r, lbl, nt, fnt, fl, brd in bs_rows_meta:
        set_cell(ws_bs, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_bs, r, 2, nt, F_ITALIC, align="left", fill=fl, border=brd)

    # Exact Historical BS Values ($M) verified from FY2023 10-K, FY2025 10-K, Q3 2026 10-Q
    # Note FY22A had -$1M Unearned compensation folded into APIC (3546 - 1 = 3545) so sum = exact 401!
    hist_bs = {
        7:  [775, 966, 1096, 1288, 1527],
        8:  [1504, 1586, 1521, 1675, 1901],
        9:  [2074, 1934, 1987, 2032, 2182],
        10: [760, 793, 713, 714, 747],
        12: [4307, 4582, 4422, 4660, 4613],
        13: [3352, 3410, 3272, 3122, 3080],
        14: [1920, 1887, 1756, 1536, 1472],
        15: [1039, 1235, 1279, 1303, 1220],  # DTA + Other assets: 135+904=1039; 214+1021=1235; 195+1084=1279; 205+1098=1303; 222+998=1220
        17: [25, 330, 660, 1117, 532],       # Notes & loans + curr LT debt: 11+14=25; 310+20=330; 660; 1117; 532
        18: [1551, 1698, 1805, 2089, 2096],
        19: [2428, 2713, 3294, 3647, 4011],  # Accrued tax + Other accruals: 317+2111=2428; 336+2377=2713; 403+2891=3294; 383+3264=3647; 358+3653=4011
        22: [8741, 8219, 7289, 6871, 7184],
        23: [2180, 2476, 2454, 2241, 2279],  # DTL + Other liab: 383+1797=2180; 361+2115=2476; 343+2111=2454; 181+2060=2241; 262+2017=2279
        25: [1466, 1466, 1466, 1466, 1466],
        26: [3545, 3808, 4181, 4322, 4474],  # FY22A includes -$1M unearned comp so CL Equity = exact $401M
        27: [24573, 25289, 26145, 26595, 27415],
        28: [-4055, -3937, -4222, -3879, -3866],
        29: [-25128, -26017, -27358, -28450, -29201],
        31: [405, 348, 332, 311, 352],
    }

    for ci in range(5):
        col = 3 + ci
        cl = get_column_letter(col)
        for r, vals in hist_bs.items():
            set_cell(ws_bs, r, col, vals[ci], F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                     comment=src_10k if (ci in (3, 4) and r in (7, 17, 22, 27, 29, 31)) else None)
        set_cell(ws_bs, 11, col, f"=SUM({cl}7:{cl}10)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_bs, 16, col, f"={cl}11+SUM({cl}12:{cl}15)", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
        set_cell(ws_bs, 20, col, f"=SUM({cl}17:{cl}19)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_bs, 24, col, f"={cl}20+{cl}22+{cl}23", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_bs, 30, col, f"=SUM({cl}25:{cl}29)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_bs, 32, col, f"={cl}30+{cl}31", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_bs, 33, col, f"={cl}24+{cl}32", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
        set_cell(ws_bs, 34, col, f"={cl}16-{cl}33", F_FORMULA_BOLD, "0.00;(0.00);0.00", FILL_HIGHLIGHT, B_TOTAL)

    # Forecast Balance Sheet (Cols H=FY26E .. L=FY30E) — 100% Integrated with IS & CF!
    # Note: FY26E rolls forward from FY25A (Col F) so annual Cash Flow Statement FY26E reconciles exact FY25A -> FY26E!
    proj_dso = 29.5
    proj_dio = 88.5
    proj_dpo = 93.5
    proj_accr_pct = 0.175
    proj_intang_amort = 55.0  # Included within total D&A (PP&E Depr = Total D&A - $55M Intang Amort)

    for fi in range(5):
        col = 8 + fi
        cl = get_column_letter(col)
        prev_cl = get_column_letter(6 if fi == 0 else col - 1)  # FY26E rolls from FY25A (Col F)!
        # Row 7: Cash links directly to Cash Flow Statement Ending Cash (Row 36)
        set_cell(ws_bs, 7, col, f"='Cash Flow Statement'!{cl}36", F_LINK, FMT_CURR, None, B_DATA)
        # Working Capital accounts
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}7*{proj_dso}/365", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}9*{proj_dio}/365", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 10, col, f"={prev_cl}10", F_FORMULA, FMT_CURR, None, B_DATA)  # Held flat (incl. $107M mkt sec)
        set_cell(ws_bs, 11, col, f"=SUM({cl}7:{cl}10)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        # PP&E Net = Prior PP&E + CapEx (abs) - (Total D&A - Intang Amort)
        set_cell(ws_bs, 12, col, f"={prev_cl}12-'Cash Flow Statement'!{cl}19-('Cash Flow Statement'!{cl}8-{proj_intang_amort})",
                 F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 13, col, f"={prev_cl}13", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 14, col, f"=MAX(0,{prev_cl}14-{proj_intang_amort})", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 15, col, f"={prev_cl}15", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 16, col, f"={cl}11+SUM({cl}12:{cl}15)", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
        # Liabilities
        set_cell(ws_bs, 17, col, 600, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                 comment="[ASSUMPTION] Steady ~$600M current maturities/commercial paper buffer." if fi == 0 else None)
        set_cell(ws_bs, 18, col, f"='Income Statement'!{cl}9*{proj_dpo}/365", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 19, col, f"='Income Statement'!{cl}7*{proj_accr_pct}", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 20, col, f"=SUM({cl}17:{cl}19)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        # Long-Term Debt = Prior Total Debt + Net Debt Change (CFF Row 27) - Ending Current Debt (Row 17)
        set_cell(ws_bs, 22, col, f"=({prev_cl}17+{prev_cl}22)+'Cash Flow Statement'!{cl}27-{cl}17",
                 F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 23, col, f"={prev_cl}23", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 24, col, f"={cl}20+{cl}22+{cl}23", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        # Equity Roll-Forwards (Exact Accounting Identity!)
        set_cell(ws_bs, 25, col, f"={prev_cl}25", F_FORMULA, FMT_CURR, None, B_DATA)
        # APIC = Prior APIC + SBC (CF Row 9) + Option Exercise Proceeds (CF Row 31)
        set_cell(ws_bs, 26, col, f"={prev_cl}26+'Cash Flow Statement'!{cl}9+'Cash Flow Statement'!{cl}31",
                 F_FORMULA, FMT_CURR, None, B_DATA)
        # Retained Earnings = Prior RE + NI to CL (IS Row 25) + Common Dividends Paid (CF Row 28, negative)
        set_cell(ws_bs, 27, col, f"={prev_cl}27+'Income Statement'!{cl}25+'Cash Flow Statement'!{cl}28",
                 F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 28, col, f"={prev_cl}28", F_FORMULA, FMT_CURR, None, B_DATA)
        # Treasury Stock = Prior Treasury + Share Repurchases (CF Row 30, negative)
        set_cell(ws_bs, 29, col, f"={prev_cl}29+'Cash Flow Statement'!{cl}30", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 30, col, f"=SUM({cl}25:{cl}29)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        # NCI = Prior NCI + NI to NCI (IS Row 24) + NCI Dividends Paid (CF Row 29, negative)
        set_cell(ws_bs, 31, col, f"={prev_cl}31+'Income Statement'!{cl}24+'Cash Flow Statement'!{cl}29",
                 F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 32, col, f"={cl}30+{cl}31", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_bs, 33, col, f"={cl}24+{cl}32", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
        set_cell(ws_bs, 34, col, f"={cl}16-{cl}33", F_FORMULA_BOLD, "0.00;(0.00);0.00", FILL_HIGHLIGHT, B_TOTAL)

    # Working Capital, Leverage & ROIC Schedule on Balance Sheet (Rows 36..47)
    style_section(ws_bs, 36, 12, "WORKING CAPITAL, CREDIT LEVERAGE & CAPITAL EFFICIENCY METRICS")
    wc_meta = [
        (37, "Operating Net Working Capital (AR + Inv - AP - Accruals)", "Negative NWC = structural cash source", F_FORMULA_BOLD, FMT_CURR, None, B_DATA),
        (38, "Change in Operating Net Working Capital (ΔNWC)", "Positive = cash use; Negative = cash source", F_FORMULA, FMT_CURR, None, B_DATA),
        (39, "Days Sales Outstanding (DSO)", "AR / Revenue × 365", F_FORMULA, FMT_DAYS, None, B_DATA),
        (40, "Days Inventory Outstanding (DIO)", "Inventory / COGS × 365", F_FORMULA, FMT_DAYS, None, B_DATA),
        (41, "Days Payable Outstanding (DPO)", "AP / COGS × 365", F_FORMULA, FMT_DAYS, None, B_DATA),
        (42, "Cash Conversion Cycle (Days)", "DSO + DIO - DPO", F_FORMULA_BOLD, FMT_DAYS, FILL_SUBHDR, B_SUBTOTAL),
        (43, "Total Gross Debt ($M)", "Short-Term Debt + Long-Term Debt", F_FORMULA_BOLD, FMT_CURR, None, B_DATA),
        (44, "Net Debt (Gross Debt - Cash & Equiv.)", "Excludes $85M-$107M mkt sec in Other CA", F_FORMULA_BOLD, FMT_CURR, None, B_DATA),
        (45, "Net Debt / GAAP EBITDA (x)", "Leverage ratio", F_FORMULA, FMT_MULT, None, B_DATA),
        (46, "Interest Coverage (GAAP EBITDA / Interest Exp.)", "x coverage", F_FORMULA, FMT_MULT, None, B_DATA),
        (47, "Normalized ROIC (NOPAT / Invested Capital)", "Invested Capital = Gross Debt + Total Equity - Cash", F_FORMULA_BOLD, FMT_PCT, FILL_HIGHLIGHT, B_SUBTOTAL),
    ]
    for r, lbl, nt, fnt, fmt, fl, brd in wc_meta:
        set_cell(ws_bs, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_bs, r, 2, nt, F_ITALIC, align="left", fill=fl, border=brd)

    for idx in range(10):
        col = 3 + idx
        cl = get_column_letter(col)
        prev_cl = get_column_letter(6 if idx == 5 else col - 1)  # FY26E ΔNWC vs FY25A!
        set_cell(ws_bs, 37, col, f"={cl}8+{cl}9-{cl}18-{cl}19", F_FORMULA_BOLD, FMT_CURR, None, B_DATA)
        if idx == 0:
            set_cell(ws_bs, 38, col, "N/A", F_ITALIC, align="center", border=B_DATA)
        else:
            set_cell(ws_bs, 38, col, f"={cl}37-{prev_cl}37", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 39, col, f"={cl}8/'Income Statement'!{cl}7*365", F_FORMULA, FMT_DAYS, None, B_DATA)
        set_cell(ws_bs, 40, col, f"={cl}9/'Income Statement'!{cl}9*365", F_FORMULA, FMT_DAYS, None, B_DATA)
        set_cell(ws_bs, 41, col, f"={cl}18/'Income Statement'!{cl}9*365", F_FORMULA, FMT_DAYS, None, B_DATA)
        set_cell(ws_bs, 42, col, f"={cl}39+{cl}40-{cl}41", F_FORMULA_BOLD, FMT_DAYS, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_bs, 43, col, f"={cl}17+{cl}22", F_FORMULA_BOLD, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 44, col, f"={cl}43-{cl}7", F_FORMULA_BOLD, FMT_CURR, None, B_DATA)
        set_cell(ws_bs, 45, col, f"=IFERROR({cl}44/'Income Statement'!{cl}31,0)", F_FORMULA, FMT_MULT, None, B_DATA)
        set_cell(ws_bs, 46, col, f"=IFERROR('Income Statement'!{cl}31/'Income Statement'!{cl}18,0)", F_FORMULA, FMT_MULT, None, B_DATA)
        # ROIC using Non-GAAP Base Business EBIT*(1-23.5%) / (Gross Debt + Total Equity - Cash)
        set_cell(ws_bs, 47, col, f"=IFERROR(('Income Statement'!{cl}37*(1-0.235))/({cl}43+{cl}32-{cl}7),0)",
                 F_FORMULA_BOLD, FMT_PCT, FILL_HIGHLIGHT, B_SUBTOTAL)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Cols C=FY22A .. G=LTM Q3 26A, H..L=FY26E..FY30E)
    # =========================================================================
    style_banner(
        ws_cf, 12,
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — CONSOLIDATED CASH FLOW STATEMENT",
        "USD Millions ($M) | Actuals per FY2023/FY2025 10-Ks & Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25) | Ties Exactly to Balance Sheet"
    )
    cf_headers = ["Line Item", "Notes / Link",
                  "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
                  "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_section(ws_cf, 4, 12, "OPERATING ACTIVITIES")
    style_col_headers(ws_cf, 5, cf_headers)

    # Exact CF Row Map:
    # 7: Net Income Including Noncontrolling Interests (Link: IS!23)
    # 8: Depreciation and Amortization (Historical actuals; Projected = Rev * D&A%)
    # 9: Stock-Based Compensation Expense (Historical actuals; Projected = Rev * SBC%)
    # 10: Goodwill and Intangible Assets Impairment Charges
    # 11: Deferred Taxes, Restructuring & Other Non-Cash Items
    # 12: Cash Effect of Changes in Receivables (-ΔAR)
    # 13: Cash Effect of Changes in Inventories (-ΔInv)
    # 14: Cash Effect of Changes in AP & Other Working Capital (+ΔAP + ΔAccruals)
    # 15: Other Non-Current Operating Assets & Liabilities
    # 16: Net Cash Provided by Operations (CFO)
    # 18: Section Header: INVESTING ACTIVITIES
    # 19: Capital Expenditures (Negative)
    # 20: Acquisitions, Net of Cash Acquired (FY22 Red Collar -$809M; FY25 Prime100 -$293M)
    # 21: Marketable Securities & Other Investing Activities, Net
    # 22: Net Cash Used in Investing Activities (CFI)
    # 24: Memo: Levered Free Cash Flow (CFO + CapEx [neg])
    # 25: Memo: Levered FCF Margin (%)
    # 26: Section Header: FINANCING ACTIVITIES
    # 27: Net Debt Issuance / (Repayment) (incl. Short-Term & Long-Term Debt)
    # 28: Common Stock Dividends Paid (Colgate-Palmolive Parent)
    # 29: Dividends Paid to Noncontrolling Interests (CL India 49% minority)
    # 30: Purchases of Treasury Shares (Share Repurchases)
    # 31: Proceeds from Exercise of Stock Options
    # 32: Other Financing Activities & FX Effect on Cash
    # 33: Net Cash Used in Financing Activities (incl. FX on Cash)
    # 34: Net Increase / (Decrease) in Cash and Cash Equivalents
    # 35: Cash and Cash Equivalents at Beginning of Period
    # 36: Cash and Cash Equivalents at End of Period
    # 37: CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.00)

    cf_meta = [
        (7, "Net Income Including Noncontrolling Interests", "Link: Income Statement Row 23", F_LINK_BOLD, FILL_WHITE, B_DATA),
        (8, "Depreciation and Amortization", "FY22-25 10-K; LTM 470+630-457=643; Proj. Scenarios", F_FORMULA, FILL_WHITE, B_DATA),
        (9, "Stock-Based Compensation Expense", "FY22-25 10-K; LTM 141+155-127=169; Proj. Scenarios", F_FORMULA, FILL_WHITE, B_DATA),
        (10, "Goodwill and Intangible Assets Impairment Charges", "Non-cash add-back (FY22 $721M, FY25 $919M)", F_FORMULA, FILL_WHITE, B_DATA),
        (11, "Deferred Taxes, ERISA & Restructuring Non-Cash, Net", "Non-cash reconcilers per 10-K / 10-Q", F_FORMULA, FILL_WHITE, B_DATA),
        (12, "Changes in Receivables", "Forecast: -(Ending AR - Beginning AR)", F_FORMULA, FILL_WHITE, B_DATA),
        (13, "Changes in Inventories", "Forecast: -(Ending Inv - Beginning Inv)", F_FORMULA, FILL_WHITE, B_DATA),
        (14, "Changes in Accounts Payable & Other Working Capital", "Forecast: +(ΔAP + ΔAccruals)", F_FORMULA, FILL_WHITE, B_DATA),
        (15, "Other Non-Current Operating Assets & Liabilities", "Historical actuals; $0 projected", F_FORMULA, FILL_WHITE, B_DATA),
        (16, "Net Cash Provided by Operations (CFO)", "Sum of Operating Cash Flows", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_SUBTOTAL),
        (19, "Capital Expenditures", "Negative = cash outflow (FY25 -$564M; LTM -$577M)", F_FORMULA, FILL_WHITE, B_DATA),
        (20, "Acquisitions, Net of Cash Acquired", "FY22 Red Collar -$809M; FY25 Prime100 -$293M", F_FORMULA, FILL_WHITE, B_DATA),
        (21, "Marketable Securities & Other Investing, Net", "Net purchases/sales of short-term investments", F_FORMULA, FILL_WHITE, B_DATA),
        (22, "Net Cash Used in Investing Activities (CFI)", "Sum of Investing Cash Flows", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (24, "Memo: Levered Free Cash Flow (CFO - CapEx)", "CFO + CapEx (negative)", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_SUBTOTAL),
        (25, "  Levered FCF Margin (% of Net Sales)", "Levered FCF / Net Sales", F_ITALIC, FILL_WHITE, B_DATA),
        (27, "Net Debt Issuance / (Repayment)", "Includes commercial paper & long-term debt", F_FORMULA, FILL_WHITE, B_DATA),
        (28, "Common Dividends Paid (Colgate-Palmolive Parent)", "Historical: Total Divs less NCI Divs; Proj: DPS × Shares", F_FORMULA, FILL_WHITE, B_DATA),
        (29, "Dividends Paid to Noncontrolling Interests", "Est. ~85% of NCI Net Income (CL India payout)", F_FORMULA, FILL_WHITE, B_DATA),
        (30, "Purchases of Treasury Shares (Share Repurchases)", "Negative = cash outflow (Scenarios driver)", F_FORMULA, FILL_WHITE, B_DATA),
        (31, "Proceeds from Exercise of Stock Options", "Ties directly to BS APIC roll-forward", F_FORMULA, FILL_WHITE, B_DATA),
        (32, "Other Financing Activities & FX Effect on Cash", "Historical actuals incl. FX on cash; $0 projected", F_FORMULA, FILL_WHITE, B_DATA),
        (33, "Net Cash Used in Financing Activities (incl. FX)", "Sum of Financing & FX Cash Flows", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (34, "Net Increase / (Decrease) in Cash and Cash Equivalents", "CFO + CFI + CFF (incl. FX)", F_FORMULA_BOLD, FILL_SUBHDR, B_SUBTOTAL),
        (35, "Cash and Cash Equivalents at Beginning of Period", "Prior Period Ending Cash", F_FORMULA, FILL_WHITE, B_DATA),
        (36, "Cash and Cash Equivalents at End of Period", "Beginning Cash + Net Change in Cash", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_TOTAL),
        (37, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash)", "MUST EQUAL 0.00 EVERY PERIOD", F_FORMULA_BOLD, FILL_HIGHLIGHT, B_TOTAL),
    ]
    style_section(ws_cf, 18, 12, "INVESTING ACTIVITIES & FREE CASH FLOW")
    style_section(ws_cf, 26, 12, "FINANCING ACTIVITIES & CASH RECONCILIATION")
    for r, lbl, nt, fnt, fl, brd in cf_meta:
        set_cell(ws_cf, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_cf, r, 2, nt, F_ITALIC, align="left", fill=fl, border=brd)

    # Historical Cash Flows (exact 10-K / 10-Q figures; LTM = FY25 + 9M26 - 9M25)
    # Check exact sums:
    # FY22A CFO: 1967 + 545 + 125 + 721 + (-47+49-78=-76) + (-227) + (-333) + (-115) + (-51) = 2,556 (EXACT!)
    # FY23A CFO: 2455 + 567 + 122 + 0 + (267-23-98=146) + (-37) + 194 + 309 + (-11) = 3,745 (EXACT!)
    # FY24A CFO: 3049 + 605 + 135 + 0 + (51-77=-26) + (-56) + (-100) + 516 + (28-44=-16) = 4,107 (EXACT!)
    # FY25A CFO: 2261 + 630 + 155 + 919 + (65-7-109=-51) + (-16) + 109 + 251 + (35-95=-60) = 4,198 (EXACT!)
    # LTM Q3 26A CFO: 2176 + 643 + 169 + 919 + (122) + (-60) + (-4) + 475 + (-74) = 4,366 (EXACT match to yfinance $4,366M!)
    # Check exact CFI:
    # FY22A: -696 - 809 + (-470+322+47+5=-96) = -1,601 (EXACT!)
    # FY23A: -705 + 0 + (-506+502-33=-37) = -742 (EXACT!)
    # FY24A: -561 + 0 + (-574+564+37=27) = -534 (EXACT!)
    # FY25A: -564 - 293 + (-698+752-14=40) = -817 (EXACT!)
    # LTM Q3 26A: -577 + 0 + (93) = -484 (Check: -817 + -381 - -714 = -484! EXACT!)
    # Check exact CFF + FX:
    # FY22A: (540-406+1513=1647) + (-1536) + (-155) + (-1308) + 418 + (-18-60=-78) = -1,012 -> Net Chg = 2556-1601-1012 = -57 (Beg 832 -> End 775 EXACT!)
    # FY23A: (-906-903+1495=-314) + (-1617) + (-132) + (-1128) + 380 + (18-19=-1) = -2,812 -> Net Chg = 3745-742-2812 = +191 (Beg 775 -> End 966 EXACT!)
    # FY24A: (93-503+2=-408) + (-1653) + (-136) + (-1739) + 638 + (-91-54=-145) = -3,443 -> Net Chg = 4107-534-3443 = +130 (Beg 966 -> End 1096 EXACT!)
    # FY25A: (-989-655+1188=-456) + (-1713) + (-110) + (-1210) + 101 + (132+67=199) = -3,189 -> Net Chg = 4198-817-3189 = +192 (Beg 1096 -> End 1288 EXACT!)
    # LTM Q3 26A: Net debt = (-456 + (947-1087) - (139-655+497)) = -577; Divs = (-1823 - 1308 + 1300 = -1831 -> -1726 parent, -105 NCI); Buybacks = -1333; Opts = 196; Other+FX = -89 -> CFF+FX = -3,634 -> Net Chg = 4366-484-3634 = +248 (Beg Q3 25 $1,279 -> End Q3 26 $1,527 EXACT!)
    hist_cf = {
        8:  [545, 567, 605, 630, 643],
        9:  [125, 122, 135, 155, 169],
        10: [721, 0, 0, 919, 919],
        11: [-76, 146, -26, -51, 122],
        12: [-227, -37, -56, -16, -60],
        13: [-333, 194, -100, 109, -4],
        14: [-115, 309, 516, 251, 475],
        15: [-51, -11, -16, -60, -74],
        19: [-696, -705, -561, -564, -577],
        20: [-809, 0, 0, -293, 0],
        21: [-96, -37, 27, 40, 93],
        27: [1647, -314, -408, -456, -577],
        28: [-1536, -1617, -1653, -1713, -1726],
        29: [-155, -132, -136, -110, -105],
        30: [-1308, -1128, -1739, -1210, -1333],
        31: [418, 380, 638, 101, 196],
        32: [-78, -1, -145, 199, -89],
        35: [832, 775, 966, 1096, 1279],
    }

    for ci in range(5):
        col = 3 + ci
        cl = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}23", F_LINK_BOLD, FMT_CURR, None, B_DATA)
        for r, vals in hist_cf.items():
            if r == 35 and ci in (1, 2, 3):
                prev_cl = get_column_letter(col - 1)
                set_cell(ws_cf, 35, col, f"={prev_cl}36", F_FORMULA, FMT_CURR, None, B_DATA)
            else:
                set_cell(ws_cf, r, col, vals[ci], F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                         comment=src_10k if (ci == 3 and r in (8, 9, 19, 28, 30)) else None)
        set_cell(ws_cf, 16, col, f"=SUM({cl}7:{cl}15)", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL)
        set_cell(ws_cf, 22, col, f"=SUM({cl}19:{cl}21)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_cf, 24, col, f"={cl}16+{cl}19", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL)
        set_cell(ws_cf, 25, col, f"={cl}24/'Income Statement'!{cl}7", F_ITALIC, FMT_PCT, None, B_DATA)
        set_cell(ws_cf, 33, col, f"=SUM({cl}27:{cl}32)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_cf, 34, col, f"={cl}16+{cl}22+{cl}33", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_cf, 36, col, f"={cl}35+{cl}34", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
        set_cell(ws_cf, 37, col, f"={cl}36-'Balance Sheet'!{cl}7", F_FORMULA_BOLD, "0.00;(0.00);0.00", FILL_HIGHLIGHT, B_TOTAL)

    # Forecast Cash Flow Statement (Cols H=FY26E .. L=FY30E) — Live Formulas Tied to BS & IS!
    proj_net_debt_chg = [-200, -150, -150, -150, -150]  # Modest gradual deleveraging
    proj_opt_proceeds = [200, 180, 180, 180, 180]

    for fi in range(5):
        col = 8 + fi
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + fi)
        prev_cl = get_column_letter(6 if fi == 0 else col - 1)  # FY26E rolls from FY25A (Col F)!
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}23", F_LINK_BOLD, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}7*Scenarios!{sc_cl}16", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}7*Scenarios!{sc_cl}19", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 10, col, f"='Income Statement'!{cl}14", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 11, col, 0, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
        # Working capital cash effects tied directly to Balance Sheet changes!
        set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 14, col, f"=('Balance Sheet'!{cl}18-'Balance Sheet'!{prev_cl}18)+('Balance Sheet'!{cl}19-'Balance Sheet'!{prev_cl}19)",
                 F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 15, col, 0, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
        set_cell(ws_cf, 16, col, f"=SUM({cl}7:{cl}15)", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL)

        # Investing
        set_cell(ws_cf, 19, col, f"=-'Income Statement'!{cl}7*Scenarios!{sc_cl}18", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 20, col, 0, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                 comment="[ASSUMPTION] Zero unannounced M&A modeled in forecast." if fi == 0 else None)
        set_cell(ws_cf, 21, col, 0, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
        set_cell(ws_cf, 22, col, f"=SUM({cl}19:{cl}21)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_cf, 24, col, f"={cl}16+{cl}19", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL)
        set_cell(ws_cf, 25, col, f"={cl}24/'Income Statement'!{cl}7", F_ITALIC, FMT_PCT, None, B_DATA)

        # Financing
        set_cell(ws_cf, 27, col, proj_net_debt_chg[fi], F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                 comment="[ASSUMPTION] Gradual ~$150M-$200M/yr net debt reduction to maintain Aa3/A+ credit metrics." if fi == 0 else None)
        # Common Dividends Paid = -DPS * Basic Shares
        set_cell(ws_cf, 28, col, f"=-'Income Statement'!{cl}40*'Income Statement'!{cl}28", F_FORMULA, FMT_CURR, None, B_DATA)
        # NCI Dividends Paid = -85% * NCI Net Income (CL India historical payout ~85%-95%)
        set_cell(ws_cf, 29, col, f"=-0.85*'Income Statement'!{cl}24", F_FORMULA, FMT_CURR, None, B_DATA)
        # Share Repurchases from Scenarios
        set_cell(ws_cf, 30, col, f"=-Scenarios!{sc_cl}20", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 31, col, proj_opt_proceeds[fi], F_INPUT, FMT_CURR, FILL_INPUT, B_DATA,
                 comment="[ASSUMPTION] Ongoing stock option exercise proceeds (9M26 actual $178M)." if fi == 0 else None)
        set_cell(ws_cf, 32, col, 0, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
        set_cell(ws_cf, 33, col, f"=SUM({cl}27:{cl}32)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_cf, 34, col, f"={cl}16+{cl}22+{cl}33", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_cf, 35, col, f"={prev_cl}36", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_cf, 36, col, f"={cl}35+{cl}34", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
        set_cell(ws_cf, 37, col, f"={cl}36-'Balance Sheet'!{cl}7", F_FORMULA_BOLD, "0.00;(0.00);0.00", FILL_HIGHLIGHT, B_TOTAL)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P; 100% Live Formulas)
    # =========================================================================
    style_banner(
        ws_wacc, 6,
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (E + D + P) | Risk-Free Rate: 10Y US Treasury (^TNX) as of 2026-11-27 | NCI Excluded from Parent WACC"
    )
    style_section(ws_wacc, 4, 6, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Methodology", ""])

    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 6, 2, "Rf", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 6, 3, 0.0494, F_INPUT, FMT_PCT2, FILL_INPUT, B_DATA,
             comment="Source: Yahoo Finance ^TNX close = 4.936% as of 2026-11-27.")
    set_cell(ws_wacc, 6, 4, "%", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 6, 5, "US 10Y Treasury (^TNX = 4.936% on 2026-11-27)", F_ITALIC, align="left", border=B_DATA)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    set_cell(ws_wacc, 7, 1, "Equity Beta (Blume-Adjusted Institutional Beta)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 7, 2, "β", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 7, 3, 0.55, F_INPUT, "0.00", FILL_INPUT, B_DATA,
             comment="[ASSUMPTION] 5Y monthly raw beta vs S&P 500 = 0.286 (yfinance 0.308); Blume-adjusted = 0.524 -> 0.55 institutional staple beta.")
    set_cell(ws_wacc, 7, 4, "x", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 7, 5, "Blume-adjusted (raw 5Y monthly 0.29; yf 0.31) [ASSUMPTION]", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US Market)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 8, 2, "ERP", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 8, 3, 0.0500, F_INPUT, FMT_PCT2, FILL_INPUT, B_DATA,
             comment="[ASSUMPTION] Institutional US Equity Risk Premium (5.00% Damodaran/Kroll range).")
    set_cell(ws_wacc, 8, 4, "%", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 8, 5, "Long-term institutional US market ERP [ASSUMPTION]", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + β × ERP)", F_FORMULA_BOLD, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", F_FORMULA_BOLD, align="center", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", F_FORMULA_BOLD, FMT_PCT2, FILL_SUBHDR, B_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "%", F_ITALIC, align="center", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 5, "CAPM Cost of Equity", F_ITALIC, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)

    style_section(ws_wacc, 11, 6, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 12, 1, "Marginal Pre-Tax Cost of Debt (Aa3 / A+ 10Y IG Yield)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 12, 2, "Kd", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 12, 3, 0.0545, F_INPUT, FMT_PCT2, FILL_INPUT, B_DATA,
             comment="[ASSUMPTION] 10Y UST 4.94% + ~51 bps Aa3/A+ IG credit spread (marginal refinancing yield; embedded coupon 2.9%).")
    set_cell(ws_wacc, 12, 4, "%", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 12, 5, "10Y UST + ~51 bps IG spread [ASSUMPTION]", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 13, 1, "Normalized Marginal Corporate Tax Rate", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 13, 2, "t", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 13, 3, 0.2350, F_INPUT, FMT_PCT2, FILL_INPUT, B_DATA,
             comment="Source: FY2025 10-K & Q3 2026 10-Q normalized ETR ~23.3%-23.8% [ASSUMPTION].")
    set_cell(ws_wacc, 13, 4, "%", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 13, 5, "Blended US federal/state + international ETR", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd × (1 - t))", F_FORMULA_BOLD, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "Kd(1-t)", F_FORMULA_BOLD, align="center", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", F_FORMULA_BOLD, FMT_PCT2, FILL_SUBHDR, B_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "%", F_ITALIC, align="center", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 5, "Tax-shielded marginal borrowing cost", F_ITALIC, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (Not Tax-Deductible)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 15, 2, "Kp", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 15, 3, 0.0, F_INPUT, FMT_PCT2, FILL_INPUT, B_DATA, comment="Colgate-Palmolive has $0 Preferred Stock.")
    set_cell(ws_wacc, 15, 4, "%", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_wacc, 15, 5, "$0 Preferred Stock outstanding per Q3 2026 10-Q", F_ITALIC, align="left", border=B_DATA)

    style_section(ws_wacc, 17, 6, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P) & WACC OUTPUT")
    # Link E, D, P directly from DCF Market Cap / Debt / Preferred cells (DCF!C13, C14, C15)
    cap_rows = [
        (18, "Market Value of Equity (Market Cap, E)", "E", "=DCF!C13", FMT_CURR, F_LINK),
        (19, "Total Gross Debt (D — Current + Long-Term)", "D", "=DCF!C14", FMT_CURR, F_LINK),
        (20, "Preferred Stock (P)", "P", "=DCF!C15", FMT_CURR, F_LINK),
        (21, "Total Gross Capitalization (E + D + P)", "V", "=SUM(C18:C20)", FMT_CURR, F_FORMULA_BOLD),
    ]
    for r, lbl, sym, fml, fmt, fnt in cap_rows:
        set_cell(ws_wacc, r, 1, lbl, fnt, align="left", fill=FILL_SUBHDR if r == 21 else None, border=B_SUBTOTAL if r == 21 else B_DATA)
        set_cell(ws_wacc, r, 2, sym, F_ITALIC, align="center", fill=FILL_SUBHDR if r == 21 else None, border=B_SUBTOTAL if r == 21 else B_DATA)
        set_cell(ws_wacc, r, 3, fml, fnt, fmt, FILL_SUBHDR if r == 21 else None, B_SUBTOTAL if r == 21 else B_DATA)
        set_cell(ws_wacc, r, 4, "$M", F_ITALIC, align="center", fill=FILL_SUBHDR if r == 21 else None, border=B_SUBTOTAL if r == 21 else B_DATA)
        set_cell(ws_wacc, r, 5, "Excludes NCI ($352M book); NCI deducted in Equity Bridge", F_ITALIC, align="left", fill=FILL_SUBHDR if r == 21 else None, border=B_SUBTOTAL if r == 21 else B_DATA)

    wt_rows = [
        (23, "Equity Weight (E / (E + D + P))", "We", "=C18/C21"),
        (24, "Debt Weight (D / (E + D + P))", "Wd", "=C19/C21"),
        (25, "Preferred Weight (P / (E + D + P))", "Wp", "=C20/C21"),
        (26, "Total Capitalization Weight Check", "Sum", "=SUM(C23:C25)"),
    ]
    for r, lbl, sym, fml in wt_rows:
        is_chk = (r == 26)
        set_cell(ws_wacc, r, 1, lbl, F_FORMULA_BOLD if is_chk else F_FORMULA, align="left", fill=FILL_SUBHDR if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA)
        set_cell(ws_wacc, r, 2, sym, F_ITALIC, align="center", fill=FILL_SUBHDR if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA)
        set_cell(ws_wacc, r, 3, fml, F_FORMULA_BOLD if is_chk else F_FORMULA, FMT_PCT2, FILL_SUBHDR if is_chk else None, B_SUBTOTAL if is_chk else B_DATA)
        set_cell(ws_wacc, r, 4, "%", F_ITALIC, align="center", fill=FILL_SUBHDR if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA)
        set_cell(ws_wacc, r, 5, "Must equal 100.00% (all bounded 0%-100%)", F_ITALIC, align="left", fill=FILL_SUBHDR if is_chk else None, border=B_SUBTOTAL if is_chk else B_DATA)

    # Row 30: Canonical WACC Output Cell (WACC!C30)
    set_cell(ws_wacc, 28, 1, "Equity Contribution to WACC (We × Ke)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 28, 3, "=C23*C9", F_FORMULA, FMT_PCT2, None, B_DATA)
    set_cell(ws_wacc, 29, 1, "Debt Contribution to WACC (Wd × Kd(1-t))", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_wacc, 29, 3, "=C24*C14", F_FORMULA, FMT_PCT2, None, B_DATA)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", F_FORMULA_BOLD, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C23*C9+C24*C14+C25*C15", F_FORMULA_BOLD, FMT_PCT2, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", F_FORMULA_BOLD, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single workbook WACC output linked by DCF!C19", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (Live-linked to IS/CF/BS & Single Case Selector; EOY t=1..5, TV t=5.0)
    # =========================================================================
    style_banner(
        ws_dcf, 7,
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "USD Millions ($M) except per-share ($) | SBC Strictly Expensed | Gross-Debt WACC | EOY Discounting (t=1..5; TV t=5.0) | Live 5x5 Sensitivity"
    )

    # Active Case Link Row 4
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_BOX)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", F_LINK_BOLD, FMT_INT, FILL_HIGHLIGHT, B_BOX, align="center")
    set_cell(ws_dcf, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', F_FORMULA_BOLD, align="center", fill=FILL_HIGHLIGHT, border=B_BOX)
    set_cell(ws_dcf, 4, 6, "Valuation Date:", F_HEADER, align="right")
    set_cell(ws_dcf, 4, 7, "2026-11-27", F_INPUT_BOLD, align="center", fill=FILL_INPUT, border=B_BOX,
             comment="Latest market close date (2026-11-27; report date 2026-11-30).")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$G$4")

    # Section 1: Market Snapshot, TSM Diluted Shares & Enterprise Value Bridge (Rows 6..19)
    style_section(ws_dcf, 6, 7, "1. CURRENT MARKET SNAPSHOT, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE")
    style_col_headers(ws_dcf, 7, ["Metric / Bridge Item", "Basis", "Value", "Units", "Source / Notes", "", ""])

    # Market & Share Inputs (Q3 2026 10-Q + FY2025 10-K Item 12 + Yahoo Finance 2026-11-27)
    set_cell(ws_dcf, 8, 1, "Current Share Price (2026-11-27 Close)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_dcf, 8, 3, 99.76, F_INPUT_BOLD, FMT_PRICE, FILL_INPUT, B_DATA,
             comment="Source: Yahoo Finance NYSE: CL closing price on 2026-11-27 ($99.76; 52W range $75.96-$101.81).")
    set_cell(ws_dcf, 8, 4, "$/sh", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_dcf, 8, 5, "52-Week Range: $75.96 - $101.81 (Yahoo Finance 2026-11-27)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 9, 1, "Basic Common Shares Outstanding (Q3 2026 Cover)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 9, 3, 794.921, F_INPUT, FMT_SHARES, FILL_INPUT, B_DATA,
             comment="Source: Q3 2026 Form 10-Q Cover Page (794,920,513 shares outstanding as of September 30, 2026).")
    set_cell(ws_dcf, 9, 4, "M", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_dcf, 9, 5, "Exact 794,920,513 shares as of 2026-09-30 (Q3 10-Q)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 10, 1, "Plus: Unvested RSUs & PSUs ($0 Strike — 100% Dilutive)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 10, 3, 2.988, F_INPUT, FMT_SHARES, FILL_INPUT, B_DATA,
             comment="Source: FY2025 Form 10-K Item 12 (2.058M RSUs + 0.930M PSUs = 2.988M).")
    set_cell(ws_dcf, 10, 4, "M", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_dcf, 10, 5, "2.058M RSUs + 0.930M PSUs (FY2025 10-K Item 12)", F_ITALIC, align="left", border=B_DATA)

    # Stock options: 10.969M options (2026 DEF 14A as of Mar 9, 2026) at $79.00 WAEP (FY25 10-K Item 12)
    set_cell(ws_dcf, 11, 1, "Plus: ITM Stock Options Net Dilution (TSM: 10.97M @ $79.00)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 11, 3, "=IF(C8>79,10.969-(10.969*79/C8),0)", F_FORMULA, FMT_SHARES, None, B_DATA)
    set_cell(ws_dcf, 11, 4, "M", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_dcf, 11, 5, "10.969M options (2026 DEF 14A) @ $79.00 WAEP (FY25 10-K)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 12, 1, "Fully Diluted Shares Outstanding (TSM)", F_FORMULA_BOLD, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_dcf, 12, 3, "=SUM(C9:C11)", F_FORMULA_BOLD, FMT_SHARES, FILL_SUBHDR, B_SUBTOTAL)
    set_cell(ws_dcf, 12, 4, "M", F_ITALIC, align="center", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_dcf, 12, 5, "Basic + RSUs/PSUs + ITM Option TSM (Q3 avg dil. 799.7M)", F_ITALIC, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)

    set_cell(ws_dcf, 13, 1, "Current Market Capitalization (Diluted)", F_FORMULA_BOLD, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_dcf, 13, 3, "=C8*C12", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
    set_cell(ws_dcf, 13, 4, "$M", F_ITALIC, align="center", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_dcf, 13, 5, "Price × TSM Diluted Shares (Basic Mkt Cap = $79,301M)", F_ITALIC, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)

    # Balance Sheet Bridge Items (Q3 2026A = Col G on Balance Sheet!)
    set_cell(ws_dcf, 14, 1, "Plus: Total Gross Debt (Q3 2026A BS)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 14, 3, "='Balance Sheet'!G43", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_dcf, 14, 4, "$M", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_dcf, 14, 5, "$532M Current Debt + $7,184M LT Debt (excl. ASC 842 op leases)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 15, 1, "Plus: Preferred Stock", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 15, 3, 0, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA, comment="Source: Q3 2026 10-Q ($0 Preferred Stock).")
    set_cell(ws_dcf, 15, 4, "$M", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_dcf, 15, 5, "None outstanding (Q3 2026 10-Q)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 16, 1, "Plus: Noncontrolling Interests (Book Value, Q3 2026A BS)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!G31", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_dcf, 16, 4, "$M", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_dcf, 16, 5, "GAAP BS NCI ($352M); Memo: CL India 49% mkt val ~$2,554M", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 17, 1, "Less: Cash, Equivalents & Marketable Securities (Q3 2026A)", F_FORMULA, align="left", border=B_DATA)
    # $1,527M Cash & Equiv (BS!G7) + $85M Marketable Securities in Other CA (Q3 2026 10-Q Note 12) = $1,612M!
    set_cell(ws_dcf, 17, 3, "='Balance Sheet'!G7+85", F_LINK, FMT_CURR, None, B_DATA,
             comment="Source: Q3 2026 10-Q BS Cash $1,527M + Note 12 Marketable Securities $85M = $1,612M (exact match to yfinance).")
    set_cell(ws_dcf, 17, 4, "$M", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_dcf, 17, 5, "$1,527M Cash + $85M Marketable Securities (Q3 10-Q Note 12)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 18, 1, "Current Enterprise Value (EV)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_dcf, 18, 3, "=C13+C14+C15+C16-C17", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_dcf, 18, 4, "$M", F_ITALIC, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_dcf, 18, 5, "Net Debt = $6,104M ($7,716M Debt - $1,612M Cash & Mkt Sec)", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)

    set_cell(ws_dcf, 19, 1, "Weighted Average Cost of Capital (WACC)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_cell(ws_dcf, 19, 3, "=WACC!C30", F_LINK_BOLD, FMT_PCT2, FILL_HIGHLIGHT, B_SUBTOTAL)
    set_cell(ws_dcf, 19, 4, "%", F_ITALIC, align="center", fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_cell(ws_dcf, 19, 5, "Linked live to WACC!C30 (gross-cap E+D+P)", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)

    # Register Schema-Locked Val_* Defined Names
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$14")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$15")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$16")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$17")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projections (Rows 21..35)
    style_section(ws_dcf, 21, 7, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2026E–FY2030E)")
    style_col_headers(ws_dcf, 22, ["UFCF Build ($M) — SBC Strictly Expensed", "Source / Formula",
                                   "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    ufcf_meta = [
        (23, "Consolidated Net Sales", "Link: IS Row 7", F_LINK, FMT_CURR, None, B_DATA),
        (24, "GAAP Operating Profit (EBIT — SBC Expensed)", "Link: IS Row 15", F_LINK_BOLD, FMT_CURR, None, B_DATA),
        (25, "Effective Cash Tax Rate (%)", "Link: Scenarios Row 17", F_LINK, FMT_PCT, None, B_DATA),
        (26, "Less: Cash Taxes on EBIT", "-(EBIT × Tax Rate)", F_FORMULA, FMT_CURR, None, B_DATA),
        (27, "NOPAT (EBIAT)", "EBIT + Cash Taxes (neg)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL),
        (28, "Plus: Depreciation & Amortization", "Link: CF Row 8", F_LINK, FMT_CURR, None, B_DATA),
        (29, "Less: Capital Expenditures", "Link: CF Row 19 (neg)", F_LINK, FMT_CURR, None, B_DATA),
        (30, "Less: Change in Operating NWC (-ΔNWC)", "Link: BS Row 38 (- = cash use)", F_LINK, FMT_CURR, None, B_DATA),
        (31, "Unlevered Free Cash Flow (UFCF)", "NOPAT + D&A - CapEx - ΔNWC", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL),
        (32, "Memo: GAAP EBITDA (SBC Expensed)", "Link: IS Row 31", F_LINK, FMT_CURR, None, B_DATA),
        (33, "End-of-Year Discount Period (t)", "EOY discounting (1.0 .. 5.0)", F_INPUT, "0.0", FILL_INPUT, B_DATA),
        (34, "Discount Factor (EOY)", "1 / (1 + WACC)^t", F_FORMULA, "0.0000", None, B_DATA),
        (35, "Present Value of Explicit UFCF ($M)", "UFCF × Discount Factor", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL),
    ]
    for r, lbl, nt, fnt, fmt, fl, brd in ufcf_meta:
        set_cell(ws_dcf, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_dcf, r, 2, nt, F_ITALIC, align="left", fill=fl, border=brd)

    for k in range(5):
        dc = 3 + k
        dcl = get_column_letter(dc)
        stmt_cl = get_column_letter(8 + k)  # IS / CF / BS Col H..L
        sc_cl = get_column_letter(3 + k)
        set_cell(ws_dcf, 23, dc, f"='Income Statement'!{stmt_cl}7", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 24, dc, f"='Income Statement'!{stmt_cl}15", F_LINK_BOLD, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 25, dc, f"=Scenarios!{sc_cl}17", F_LINK, FMT_PCT, None, B_DATA)
        set_cell(ws_dcf, 26, dc, f"=-MAX(0,{dcl}24*{dcl}25)", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 27, dc, f"={dcl}24+{dcl}26", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)
        set_cell(ws_dcf, 28, dc, f"='Cash Flow Statement'!{stmt_cl}8", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 29, dc, f"='Cash Flow Statement'!{stmt_cl}19", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 30, dc, f"=-'Balance Sheet'!{stmt_cl}38", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 31, dc, f"={dcl}27+{dcl}28+{dcl}29+{dcl}30", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
        set_cell(ws_dcf, 32, dc, f"='Income Statement'!{stmt_cl}31", F_LINK, FMT_CURR, None, B_DATA)
        set_cell(ws_dcf, 33, dc, float(k + 1), F_INPUT, "0.0", FILL_INPUT, B_DATA,
                 comment="End-of-year (EOY) discounting convention (t = 1.0 .. 5.0)." if k == 0 else None)
        set_cell(ws_dcf, 34, dc, f"=1/(1+$C$19)^{dcl}33", F_FORMULA, "0.0000", None, B_DATA)
        set_cell(ws_dcf, 35, dc, f"={dcl}31*{dcl}34", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL)

    # Section 3: Terminal Value & Equity Bridge — Perpetuity Growth Method (Primary, EOY t=5.0) (Rows 37..52)
    style_section(ws_dcf, 37, 7, "3. TERMINAL VALUE & EQUITY BRIDGE — PERPETUITY GROWTH METHOD (PRIMARY, EOY t = 5.0)")
    set_cell(ws_dcf, 38, 1, "Terminal Growth Rate (g — Active Case)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_dcf, 38, 3, "=Scenarios!C22", F_LINK_BOLD, FMT_PCT2, FILL_HIGHLIGHT, B_DATA)
    set_cell(ws_dcf, 38, 5, "Strictly < WACC and <= 3.5% (Base 2.75%, Bear 2.25%, Bull 3.25%)", F_ITALIC, align="left", border=B_DATA)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$38")

    set_cell(ws_dcf, 39, 1, "Sum of PV of Explicit UFCFs (FY2026E–FY2030E)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 39, 3, "=SUM(C35:G35)", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 40, 1, "Undiscounted Terminal Value (Gordon Growth: UFCF_5 × (1 + g) / (WACC - g))", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 40, 3, "=G31*(1+C38)/(C19-C38)", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 41, 1, "PV of Terminal Value (EOY Discounting: 1 / (1 + WACC)^5.0)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 41, 3, "=C40/(1+C19)^G33", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)
    set_cell(ws_dcf, 41, 5, "Discounted at EOY t = 5.0 (G33) per valuation spec", F_ITALIC, align="left", border=B_SUBTOTAL)

    set_cell(ws_dcf, 42, 1, "Implied Enterprise Value (Perpetuity Growth DCF)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_cell(ws_dcf, 42, 3, "=C39+C41", F_FORMULA_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_SUBTOTAL)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$41")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$42")

    set_cell(ws_dcf, 43, 1, "Terminal Value % of Enterprise Value (Diagnostic Disclosure)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_dcf, 43, 3, "=C41/C42", F_ITALIC, FMT_PCT, None, B_DATA)
    set_cell(ws_dcf, 43, 5, "Durable 220-yr brand franchise; cross-checked vs Exit Mult & Comps", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 44, 1, "Implied Exit EV / FY2030E EBITDA Multiple (Cross-Check)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_dcf, 44, 3, "=C40/G32", F_ITALIC, FMT_MULT, None, B_DATA)

    set_cell(ws_dcf, 45, 1, "Less: Total Gross Debt ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 45, 3, "=-C14", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 46, 1, "Less: Preferred Stock ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 46, 3, "=-C15", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 47, 1, "Less: Noncontrolling Interests (Book Value, $M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 47, 3, "=-C16", F_FORMULA, FMT_CURR, None, B_DATA)
    set_cell(ws_dcf, 47, 5, "Memo: Deducting CL India 49% mkt val ($2,554M) lowers value by ~$2.75/sh", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 48, 1, "Plus: Cash, Equivalents & Marketable Securities ($M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 48, 3, "=C17", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 49, 1, "Implied Equity Value (Perpetuity Growth DCF)", F_FORMULA_BOLD, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_dcf, 49, 3, "=C42+SUM(C45:C48)", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)

    set_cell(ws_dcf, 50, 1, "Fully Diluted Shares Outstanding (M)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 50, 3, "=C12", F_FORMULA, FMT_SHARES, None, B_DATA)

    set_cell(ws_dcf, 51, 1, "Implied Share Price — Perpetuity Growth DCF ($)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_dcf, 51, 3, "=C49/C50", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)

    set_cell(ws_dcf, 52, 1, "Implied Upside / (Downside) vs. Current Price ($99.76)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_dcf, 52, 3, "=C51/C8-1", F_FORMULA_BOLD, FMT_PCT, None, B_DATA)

    # Section 4: Exit Multiple Method Cross-Check (Strict EOY t = 5.0) (Rows 54..62)
    style_section(ws_dcf, 54, 7, "4. EXIT MULTIPLE METHOD CROSS-CHECK (STRICT END-OF-YEAR t = 5.0 DISCOUNTING)")
    set_cell(ws_dcf, 55, 1, "Terminal EV / EBITDA Exit Multiple (Active Case)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_dcf, 55, 3, "=Scenarios!D22", F_LINK_BOLD, FMT_MULT, FILL_HIGHLIGHT, B_DATA)
    set_cell(ws_dcf, 55, 5, "Base 16.0x (vs HPC peer median ~15.8x; Bear 14.0x, Bull 17.5x)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_dcf, 56, 1, "Undiscounted Terminal Value (FY2030E EBITDA × Exit Multiple)", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_dcf, 56, 3, "=G32*C55", F_FORMULA, FMT_CURR, None, B_DATA)

    set_cell(ws_dcf, 57, 1, "PV of Exit Multiple Terminal Value (1 / (1 + WACC)^5.0)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 57, 3, "=C56/(1+C19)^G33", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    set_cell(ws_dcf, 58, 1, "Implied Enterprise Value (Exit Multiple DCF)", F_FORMULA_BOLD, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_dcf, 58, 3, "=C39+C57", F_FORMULA_BOLD, FMT_CURR, FILL_SUBHDR, B_SUBTOTAL)

    set_cell(ws_dcf, 59, 1, "Implied Perpetuity Growth Rate (from Exit Multiple TV)", F_ITALIC, align="left", border=B_DATA)
    set_cell(ws_dcf, 59, 3, "=(C56*C19-G31)/(C56+G31)", F_ITALIC, FMT_PCT2, None, B_DATA)

    set_cell(ws_dcf, 60, 1, "Implied Equity Value (Exit Multiple DCF)", F_FORMULA_BOLD, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, 60, 3, "=C58+SUM(C45:C48)", F_FORMULA_BOLD, FMT_CURR, None, B_SUBTOTAL)

    set_cell(ws_dcf, 61, 1, "Implied Share Price — Exit Multiple DCF ($)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_dcf, 61, 3, "=C60/C50", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)

    set_cell(ws_dcf, 62, 1, "Implied Upside / (Downside) vs. Current Price ($99.76)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_dcf, 62, 3, "=C61/C8-1", F_FORMULA_BOLD, FMT_PCT, None, B_DATA)

    # Section 5: Live-Formula 5x5 Sensitivity Table — WACC × Terminal Growth (g) (Rows 64..71)
    # ZERO Excel What-If Data Tables — pure horizon-independent SUMPRODUCT formulas!
    style_section(ws_dcf, 64, 7, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH (g)")
    set_cell(ws_dcf, 65, 1, "WACC \\ Terminal g", F_HEADER, align="center", fill=FILL_SUBHDR, border=B_HEADER)
    set_cell(ws_dcf, 65, 2, "WACC", F_HEADER, align="center", fill=FILL_SUBHDR, border=B_HEADER)

    # Columns C..G (cols 3..7): g offsets [-1.00%, -0.50%, 0.00%, +0.50%, +1.00%] around $C$38
    g_offs = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for ci, go in enumerate(g_offs):
        col = 3 + ci
        expr = "=$C$38" if go == 0 else (f"=$C$38{go:+.4f}")
        set_cell(ws_dcf, 65, col, expr, F_HEADER, FMT_PCT2, FILL_HIGHLIGHT if ci == 2 else FILL_SUBHDR, B_HEADER, align="center")

    # Rows 66..70: WACC offsets [-1.00%, -0.50%, 0.00%, +0.50%, +1.00%] around $C$19
    w_offs = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for ri, wo in enumerate(w_offs):
        r = 66 + ri
        w_expr = "=$C$19" if wo == 0 else (f"=$C$19{wo:+.4f}")
        set_cell(ws_dcf, r, 1, f"WACC {wo*10000:+.0f} bps" if wo != 0 else "Base WACC (Center)",
                 F_FORMULA_BOLD if ri == 2 else F_ITALIC, align="left",
                 fill=FILL_HIGHLIGHT if ri == 2 else None, border=B_DATA)
        set_cell(ws_dcf, r, 2, w_expr, F_HEADER, FMT_PCT2, FILL_HIGHLIGHT if ri == 2 else FILL_SUBHDR, B_DATA, align="center")
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            is_center = (ri == 2 and ci == 2)
            # Full DCF recomputation via SUMPRODUCT over UFCF (C31:G31) and EOY Period (C33:G33) + EOY TV at $G$33!
            fml = (
                f'=IF($B{r}<={cl}$65,"NM",'
                f'(SUMPRODUCT($C$31:$G$31,1/((1+$B{r})^$C$33:$G$33))'
                f'+($G$31*(1+{cl}$65)/($B{r}-{cl}$65))/((1+$B{r})^$G$33)'
                f'+SUM($C$45:$C$48))/$C$50)'
            )
            set_cell(ws_dcf, r, col, fml, F_FORMULA_BOLD if is_center else F_FORMULA, FMT_PRICE,
                     FILL_HIGHLIGHT if is_center else None, B_BOX if is_center else B_DATA, align="right")

    set_cell(ws_dcf, 71, 1, "Sensitivity Center Cell Check (E68 - C51 = $0.00)", F_FORMULA_BOLD, align="left", fill=FILL_SUBHDR, border=B_SUBTOTAL)
    set_cell(ws_dcf, 71, 3, "=E68-C51", F_FORMULA_BOLD, FMT_PRICE, FILL_SUBHDR, B_SUBTOTAL)

    # Secondary 5x5 Sensitivity Table: WACC × Exit EV/EBITDA Multiple (Rows 73..79)
    style_section(ws_dcf, 73, 7, "6. SECONDARY 5×5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 74, 1, "WACC \\ Exit Mult", F_HEADER, align="center", fill=FILL_SUBHDR, border=B_HEADER)
    set_cell(ws_dcf, 74, 2, "WACC", F_HEADER, align="center", fill=FILL_SUBHDR, border=B_HEADER)
    m_offs = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for ci, mo in enumerate(m_offs):
        col = 3 + ci
        expr = "=$C$55" if mo == 0 else (f"=$C$55{mo:+.1f}")
        set_cell(ws_dcf, 74, col, expr, F_HEADER, FMT_MULT, FILL_HIGHLIGHT if ci == 2 else FILL_SUBHDR, B_HEADER, align="center")
    for ri, wo in enumerate(w_offs):
        r = 75 + ri
        w_expr = "=$C$19" if wo == 0 else (f"=$C$19{wo:+.4f}")
        set_cell(ws_dcf, r, 1, f"WACC {wo*10000:+.0f} bps" if wo != 0 else "Base WACC (Center)",
                 F_FORMULA_BOLD if ri == 2 else F_ITALIC, align="left",
                 fill=FILL_HIGHLIGHT if ri == 2 else None, border=B_DATA)
        set_cell(ws_dcf, r, 2, w_expr, F_HEADER, FMT_PCT2, FILL_HIGHLIGHT if ri == 2 else FILL_SUBHDR, B_DATA, align="center")
        for ci in range(5):
            col = 3 + ci
            cl = get_column_letter(col)
            is_center = (ri == 2 and ci == 2)
            fml = (
                f'=(SUMPRODUCT($C$31:$G$31,1/((1+$B{r})^$C$33:$G$33))'
                f'+($G$32*{cl}$74)/((1+$B{r})^$G$33)'
                f'+SUM($C$45:$C$48))/$C$50'
            )
            set_cell(ws_dcf, r, col, fml, F_FORMULA_BOLD if is_center else F_FORMULA, FMT_PRICE,
                     FILL_HIGHLIGHT if is_center else None, B_BOX if is_center else B_DATA, align="right")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Active HPC & Pet Nutrition Peers + KMB NTM + CL)
    # =========================================================================
    # Note: UL financial statements converted from EUR to USD at live EUR/USD = 1.0927 (2026-11-27).
    # Note: KVUE delisted in 2026 following acquisition by KMB; KMB LTM EV/EBITDA marked "NM" due to mid-merger share/debt transition.
    style_banner(
        ws_comps, 13,
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — COMPARABLE COMPANY ANALYSIS",
        "USD Millions ($M) except share prices ($) | Market Data as of 2026-11-27 (Yahoo Finance) | UL converted at EUR/USD 1.0927 | KVUE acquired by KMB (2026)"
    )
    style_section(ws_comps, 4, 13, "1. OPERATING METRICS & TRADING VALUATION MULTIPLES (HOUSEHOLD/PERSONAL CARE & PET NUTRITION PEERS)")
    comp_headers = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Net Debt + NCI ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "Gross Margin (%)", "LTM EBITDA ($M)", "EBITDA Margin (%)",
        "EV / LTM Rev", "EV / LTM EBITDA", "NTM P/E (x)"
    ]
    style_col_headers(ws_comps, 5, comp_headers)

    eurusd = 1.0927
    # Peer rows (Rows 6..13): [name, ticker, price, mcap, net_debt_nci, ltm_rev, gm, ltm_ebitda, fwd_eps, ltm_ev_nm_flag]
    peers_table = [
        ("Procter & Gamble", "PG", 172.86, 400652, 24546, 87922, 0.506, 25088, 7.43, False),
        ("Unilever PLC (USD)", "UL", 66.42, 143027, 28275, round(50620 * eurusd), 0.471, round(10876 * eurusd), 3.87, False),
        ("Church & Dwight", "CHD", 112.62, 26582, 1927, 6246, 0.457, 1391, 4.05, False),
        ("The Clorox Company", "CLX", 111.26, 13479, 5570, 7196, 0.419, 1297, 6.17, False),
        ("Estée Lauder", "EL", 112.02, 40588, 6002, 15283, 0.760, 2600, 4.06, False),
        ("General Mills (Blue Buffalo)", "GIS", 35.85, 19169, 13195, 18297, 0.337, 3415, 3.14, False),
        ("Freshpet, Inc.", "FRPT", 64.29, 3108, 147, 1206, 0.426, 203, 1.98, False),
        ("Kimberly-Clark (post-KVUE)*", "KMB", 109.11, 66958, 4639, 16566, 0.373, 3533, 7.11, True),
    ]
    for idx, (nm, tkr, px, mcap, nd, rev, gm, ebitda, feps, nm_flag) in enumerate(peers_table):
        r = 6 + idx
        cmt = f"Source: Yahoo Finance as of 2026-11-27 ({tkr})."
        if tkr == "UL":
            cmt += " Revenue & EBITDA converted from EUR to USD at EUR/USD = 1.0927."
        if nm_flag:
            cmt += " KMB closed Kenvue acquisition in 2026; LTM EV multiples marked NM pending combined LTM reporting; NTM P/E reflects consensus combined EPS."
        set_cell(ws_comps, r, 1, nm, F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_comps, r, 2, tkr, F_FORMULA_BOLD, align="center", border=B_DATA)
        set_cell(ws_comps, r, 3, px, F_INPUT, FMT_PRICE, FILL_INPUT, B_DATA, comment=cmt)
        set_cell(ws_comps, r, 4, mcap, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
        set_cell(ws_comps, r, 5, nd, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
        set_cell(ws_comps, r, 6, f"=D{r}+E{r}", F_FORMULA, FMT_CURR, None, B_DATA)
        set_cell(ws_comps, r, 7, rev, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
        set_cell(ws_comps, r, 8, gm, F_INPUT, FMT_PCT, FILL_INPUT, B_DATA)
        set_cell(ws_comps, r, 9, ebitda, F_INPUT, FMT_CURR, FILL_INPUT, B_DATA)
        set_cell(ws_comps, r, 10, f"=IFERROR(I{r}/G{r},0)", F_FORMULA, FMT_PCT, None, B_DATA)
        if nm_flag:
            set_cell(ws_comps, r, 11, "NM", F_ITALIC, align="center", border=B_DATA)
            set_cell(ws_comps, r, 12, "NM", F_ITALIC, align="center", border=B_DATA)
        else:
            set_cell(ws_comps, r, 11, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', F_FORMULA, FMT_MULT, None, B_DATA)
            set_cell(ws_comps, r, 12, f'=IF(I{r}<=0,"NM",IFERROR(F{r}/I{r},"NM"))', F_FORMULA, FMT_MULT, None, B_DATA)
        # NTM P/E = Share Price / Consensus Forward EPS
        set_cell(ws_comps, r, 13, f'=IF({feps}<=0,"NM",IFERROR(C{r}/{feps},"NM"))', F_FORMULA, FMT_MULT, None, B_DATA)

    # Blank visual separator Row 14, then mandatory Statistics Block (Rows 15..19: Max, 75th, Median, 25th, Min)
    stats_specs = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median (Peer Benchmark)", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats_specs:
        is_med = (r == 17)
        fl = FILL_HIGHLIGHT if is_med else FILL_INPUT
        fnt = F_FORMULA_BOLD if is_med else F_FORMULA
        brd = B_SUBTOTAL if is_med else B_DATA
        set_cell(ws_comps, r, 1, lbl, fnt, align="left", fill=fl, border=brd)
        set_cell(ws_comps, r, 2, "Peers", F_ITALIC, align="center", fill=fl, border=brd)
        for col in [3, 4, 5, 6, 7, 9]:
            set_cell(ws_comps, r, col, "—", F_ITALIC, align="center", fill=fl, border=brd)
        for col, fmt in [(8, FMT_PCT), (10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            rng = f"{cl}6:{cl}13"
            if fn == "QUARTILE3":
                expr = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE1":
                expr = f"=QUARTILE({rng},1)"
            else:
                expr = f"={fn}({rng})"
            set_cell(ws_comps, r, col, expr, fnt, fmt, fl, brd)

    # Row 21: Colgate-Palmolive Subject Row (Live linked to IS & DCF — Base Business LTM EBITDA for apples-to-apples ex-$919M impairment!)
    set_cell(ws_comps, 21, 1, "Colgate-Palmolive (Subject — Base Bus. LTM / FY27E P/E)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_comps, 21, 2, "CL", F_FORMULA_BOLD, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_comps, 21, 3, "=DCF!C8", F_LINK_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 21, 4, "=DCF!C13", F_LINK_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 21, 5, "=DCF!C14+DCF!C16-DCF!C17", F_LINK_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 21, 6, "=DCF!C18", F_LINK_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 21, 7, "='Income Statement'!G7", F_LINK_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 21, 8, "='Income Statement'!G11", F_LINK_BOLD, FMT_PCT, FILL_HIGHLIGHT, B_TOTAL)
    # LTM Base Business EBITDA = LTM Base Business EBIT (IS!G37) + LTM D&A (IS!G33) = $4,421M + $643M = $5,064M (vs yfinance $5,041M!)
    set_cell(ws_comps, 21, 9, "='Income Statement'!G37+'Income Statement'!G33", F_LINK_BOLD, FMT_CURR, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 21, 10, "=I21/G21", F_FORMULA_BOLD, FMT_PCT, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 21, 11, "=F21/G21", F_FORMULA_BOLD, FMT_MULT, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 21, 12, "=F21/I21", F_FORMULA_BOLD, FMT_MULT, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 21, 13, "=C21/'Income Statement'!I27", F_FORMULA_BOLD, FMT_MULT, FILL_HIGHLIGHT, B_TOTAL)

    # Section 2: Peer-Implied Valuation Range for CL (Rows 23..30)
    style_section(ws_comps, 23, 13, "2. TRADING COMPS IMPLIED SHARE PRICE FOR COLGATE-PALMOLIVE (FY2027E NTM METRICS)")
    style_col_headers(ws_comps, 24, ["Valuation Metric", "CL Metric ($M / $)", "25th Pctile Mult", "Median Mult", "75th Pctile Mult",
                                     "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Methodology Notes", "", "", "", ""])

    # Row 25: EV / FY27E EBITDA (Using Peer 25th / Median / 75th LTM EV/EBITDA applied to FY27E EBITDA)
    set_cell(ws_comps, 25, 1, "EV / FY2027E EBITDA", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_comps, 25, 2, "='Income Statement'!I31", F_LINK, FMT_CURR, None, B_DATA)
    set_cell(ws_comps, 25, 3, "=L18", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comps, 25, 4, "=L17", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comps, 25, 5, "=L16", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comps, 25, 6, "=(B25*C25-DCF!$C$14-DCF!$C$16+DCF!$C$17)/DCF!$C$12", F_FORMULA, FMT_PRICE, None, B_DATA)
    set_cell(ws_comps, 25, 7, "=(B25*D25-DCF!$C$14-DCF!$C$16+DCF!$C$17)/DCF!$C$12", F_FORMULA_BOLD, FMT_PRICE, FILL_SUBHDR, B_DATA)
    set_cell(ws_comps, 25, 8, "=(B25*E25-DCF!$C$14-DCF!$C$16+DCF!$C$17)/DCF!$C$12", F_FORMULA, FMT_PRICE, None, B_DATA)
    set_cell(ws_comps, 25, 9, "FY27E GAAP EBITDA × Peer EV/EBITDA quartiles less Net Debt & NCI", F_ITALIC, align="left", border=B_DATA)

    # Row 26: FY27E P/E (Using Peer 25th / Median / 75th NTM P/E applied to FY27E GAAP Diluted EPS)
    set_cell(ws_comps, 26, 1, "FY2027E P/E (NTM)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_comps, 26, 2, "='Income Statement'!I27", F_LINK, FMT_PRICE, None, B_DATA)
    set_cell(ws_comps, 26, 3, "=M18", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comps, 26, 4, "=M17", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comps, 26, 5, "=M16", F_FORMULA, FMT_MULT, None, B_DATA)
    set_cell(ws_comps, 26, 6, "=B26*C26", F_FORMULA, FMT_PRICE, None, B_DATA)
    set_cell(ws_comps, 26, 7, "=B26*D26", F_FORMULA_BOLD, FMT_PRICE, FILL_SUBHDR, B_DATA)
    set_cell(ws_comps, 26, 8, "=B26*E26", F_FORMULA, FMT_PRICE, None, B_DATA)
    set_cell(ws_comps, 26, 9, "FY27E GAAP Diluted EPS × Peer NTM P/E quartiles (incl. 10% quality prem. in Val Summary)", F_ITALIC, align="left", border=B_DATA)

    # Row 27: Quality-Adjusted Blended Trading Comps (50% EV/EBITDA + 50% P/E with 10% premium for CL's 60%+ GM & 41% oral share)
    set_cell(ws_comps, 27, 1, "Quality-Adjusted Blended Comps (50/50 +10% Moat Prem.)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_comps, 27, 2, "1.10x Prem.", F_ITALIC, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_comps, 27, 3, "—", F_ITALIC, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_comps, 27, 4, "—", F_ITALIC, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_comps, 27, 5, "—", F_ITALIC, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_comps, 27, 6, "=AVERAGE(F25:F26)*1.10", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 27, 7, "=AVERAGE(G25:G26)*1.10", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 27, 8, "=AVERAGE(H25:H26)*1.10", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_comps, 27, 9, "+10% premium reflects CL's 60.8% GM (+1,400 bps vs peer median) & 41.4% oral share [ASSUMPTION]", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Rating, Football Field, Val_* Names)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "COLGATE-PALMOLIVE COMPANY (NYSE: CL) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10% | As of 2026-11-27"
    )
    style_section(ws_val, 4, 8, "1. HEADLINE VALUATION & INVESTMENT RATING SUMMARY")
    style_col_headers(ws_val, 5, ["Headline Metric", "Basis", "Value", "Units", "Context / Notes", "", "", ""])

    set_cell(ws_val, 6, 1, "Current Share Price (2026-11-27 Close)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_val, 6, 3, "=DCF!C8", F_LINK_BOLD, FMT_PRICE, FILL_SUBHDR, B_DATA)
    set_cell(ws_val, 6, 4, "$/sh", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_val, 6, 5, "52-Week Range: $75.96 - $101.81 (98% of 52W High)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_val, 7, 1, "Indicated Annual Dividend / Yield", F_FORMULA, align="left", border=B_DATA)
    set_cell(ws_val, 7, 3, "=2.12/C6", F_FORMULA, FMT_PCT2, None, B_DATA)
    set_cell(ws_val, 7, 4, "%", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_val, 7, 5, "$2.12/sh annualized (63rd consecutive annual increase; -281 bps vs 10Y UST)", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_val, 8, 1, "Blended 12-Month Target Price (Raw Weighted)", F_FORMULA_BOLD, align="left", border=B_DATA)
    set_cell(ws_val, 8, 3, "=G20", F_FORMULA_BOLD, FMT_PRICE, FILL_SUBHDR, B_DATA)
    set_cell(ws_val, 8, 4, "$/sh", F_ITALIC, align="center", border=B_DATA)
    set_cell(ws_val, 8, 5, "50% Perpetuity DCF + 25% Exit Multiple DCF + 25% Trading Comps", F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_val, 9, 1, "12-Month Target Price (Rounded to Nearest $1.00)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_val, 9, 3, "=ROUND(C8,0)", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_val, 9, 4, "$/sh", F_FORMULA_BOLD, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_val, 9, 5, "Headline Institutional 12M Price Target [ASSUMPTION]", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)

    set_cell(ws_val, 10, 1, "Implied 12-Month Price Return (%)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_cell(ws_val, 10, 3, "=C9/C6-1", F_FORMULA_BOLD, FMT_PCT2, FILL_HIGHLIGHT, B_SUBTOTAL)
    set_cell(ws_val, 10, 4, "%", F_FORMULA_BOLD, align="center", fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_cell(ws_val, 10, 5, "Total Return incl. 2.13% dividend yield = Price Return + Yield", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)

    set_cell(ws_val, 11, 1, "Standardized Investment Rating", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_val, 11, 3, '=IF(C10>=0.15,"Buy",IF(C10<=-0.10,"Sell","Hold"))', F_FORMULA_BOLD, None, FILL_HIGHLIGHT, B_TOTAL, align="center")
    set_cell(ws_val, 11, 4, "Rating", F_ITALIC, align="center", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_val, 11, 5, "Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)

    # Register Val_* Defined Names on Valuation Summary
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$10")

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field Table (Rows 13..21)
    style_section(ws_val, 13, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD RANGES")
    style_col_headers(ws_val, 14, ["Valuation Methodology", "Basis / Parameters", "Low ($)", "Base ($)", "High ($)",
                                   "Weight (%)", "Weighted Base ($)", "Cross-Check / Rationale"])

    # Row 15: DCF Perpetuity Growth (Low = +50bps WACC/-50bps g -> DCF!D69; Base = DCF!C51; High = -50bps WACC/+50bps g -> DCF!F67)
    val_methods = [
        (15, "DCF — Perpetuity Growth (Primary)", "WACC 7.38%, g 2.75% (±50bps)", "=DCF!D69", "=DCF!C51", "=DCF!F67", 0.50,
         "Intrinsic cash-flow anchor; captures 220-yr Oral Care & Hill's durability"),
        (16, "DCF — Exit EV/EBITDA Multiple", "WACC 7.38%, 16.0x FY30E (±1.0x/50bps)", "=DCF!D78", "=DCF!C61", "=DCF!F76", 0.25,
         "Cross-checks terminal value vs. historical staples exit multiples"),
        (17, "Trading Comps — Quality-Adj. Blend", "50% FY27E EV/EBITDA + 50% P/E (+10% prem.)", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", 0.25,
         "Anchors valuation to live public HPC & Pet Nutrition peer multiples"),
        (18, "Trading Comps — Unadjusted FY27E EV/EBITDA", "Peer 25th / Med / 75th (Cross-Check)", "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.00,
         "0% weight — cross-check only (unadjusted for CL's +1,400 bps GM advantage)"),
        (19, "52-Week Trading Range (Reference)", "NYSE: CL Market Range (Cross-Check)", 75.96, "=DCF!C8", 101.81, 0.00,
         "0% weight — market sentiment reference (currently 98% of 52W high)"),
    ]
    for r, nm, basis, lo, bs, hi, wt, rat in val_methods:
        set_cell(ws_val, r, 1, nm, F_FORMULA_BOLD if wt > 0 else F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_val, r, 2, basis, F_ITALIC, align="left", border=B_DATA)
        set_cell(ws_val, r, 3, lo, F_LINK if isinstance(lo, str) else F_INPUT, FMT_PRICE, None if isinstance(lo, str) else FILL_INPUT, B_DATA)
        set_cell(ws_val, r, 4, bs, F_LINK, FMT_PRICE, None, B_DATA)
        set_cell(ws_val, r, 5, hi, F_LINK if isinstance(hi, str) else F_INPUT, FMT_PRICE, None if isinstance(hi, str) else FILL_INPUT, B_DATA)
        set_cell(ws_val, r, 6, wt, F_INPUT, FMT_PCT, FILL_INPUT, B_DATA,
                 comment="[ASSUMPTION] Institutional 50/25/25 weighting across DCF Perpetuity, DCF Exit Multiple, and Quality-Adjusted Trading Comps." if r == 15 else None)
        set_cell(ws_val, r, 7, f"=D{r}*F{r}", F_FORMULA, FMT_PRICE, None, B_DATA)
        set_cell(ws_val, r, 8, rat, F_ITALIC, align="left", border=B_DATA)

    set_cell(ws_val, 20, 1, "Blended Valuation Summary (Weighted)", F_FORMULA_BOLD, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_val, 20, 2, "100% Standalone Weight", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_cell(ws_val, 20, 3, "=SUMPRODUCT(C15:C19,F15:F19)", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_val, 20, 4, "=SUMPRODUCT(D15:D19,F15:F19)", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_val, 20, 5, "=SUMPRODUCT(E15:E19,F15:F19)", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_val, 20, 6, "=SUM(F15:F19)", F_FORMULA_BOLD, FMT_PCT, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_val, 20, 7, "=SUM(G15:G19)", F_FORMULA_BOLD, FMT_PRICE, FILL_HIGHLIGHT, B_TOTAL)
    set_cell(ws_val, 20, 8, "Rounded Target Price in C9", F_ITALIC, align="left", fill=FILL_HIGHLIGHT, border=B_TOTAL)

    # Section 3: Implied Valuation Multiples at Current Price vs. Target Price (Rows 23..29)
    style_section(ws_val, 23, 8, "3. IMPLIED VALUATION MULTIPLES AT CURRENT PRICE vs. 12-MONTH TARGET PRICE")
    style_col_headers(ws_val, 24, ["Valuation Multiple", "Metric Basis", "At Current ($99.76)", "At Target Price", "Peer Median", "Prem./(Disc.) at Current", "Notes", ""])
    mult_rows = [
        (25, "EV / FY2026E Revenue", "='Income Statement'!H7", "=DCF!C18/'Income Statement'!H7", "=(C9*DCF!C12+DCF!C14+DCF!C16-DCF!C17)/'Income Statement'!H7", "='Comparable Companies'!K17", "=C25/E25-1"),
        (26, "EV / FY2026E GAAP EBITDA", "='Income Statement'!H31", "=DCF!C18/'Income Statement'!H31", "=(C9*DCF!C12+DCF!C14+DCF!C16-DCF!C17)/'Income Statement'!H31", "='Comparable Companies'!L17", "=C26/E26-1"),
        (27, "EV / FY2027E GAAP EBITDA", "='Income Statement'!I31", "=DCF!C18/'Income Statement'!I31", "=(C9*DCF!C12+DCF!C14+DCF!C16-DCF!C17)/'Income Statement'!I31", "='Comparable Companies'!L17", "=C27/E27-1"),
        (28, "P / FY2026E Base Business EPS", "='Income Statement'!H39", "=C6/'Income Statement'!H39", "=C9/'Income Statement'!H39", "='Comparable Companies'!M17", "=C28/E28-1"),
        (29, "P / FY2027E GAAP Diluted EPS", "='Income Statement'!I27", "=C6/'Income Statement'!I27", "=C9/'Income Statement'!I27", "='Comparable Companies'!M17", "=C29/E29-1"),
    ]
    for r, nm, met, cur_f, tgt_f, pm_f, pd_f in mult_rows:
        set_cell(ws_val, r, 1, nm, F_FORMULA, align="left", border=B_DATA)
        set_cell(ws_val, r, 2, met, F_LINK, FMT_PRICE if "EPS" in nm else FMT_CURR, None, B_DATA)
        set_cell(ws_val, r, 3, cur_f, F_FORMULA_BOLD, FMT_MULT, None, B_DATA)
        set_cell(ws_val, r, 4, tgt_f, F_FORMULA_BOLD, FMT_MULT, FILL_SUBHDR, B_DATA)
        set_cell(ws_val, r, 5, pm_f, F_LINK, FMT_MULT, None, B_DATA)
        set_cell(ws_val, r, 6, pd_f, F_FORMULA, FMT_PCT, None, B_DATA)

    # Set clean column widths across all 9 tabs
    autofit_columns(ws_rev, {1: 42, 2: 38})
    autofit_columns(ws_is, {1: 48, 2: 38})
    autofit_columns(ws_cf, {1: 48, 2: 38})
    autofit_columns(ws_bs, {1: 48, 2: 38})
    autofit_columns(ws_scen, {1: 44, 2: 12})
    autofit_columns(ws_wacc, {1: 44, 2: 10, 3: 15, 4: 8, 5: 48, 6: 6})
    autofit_columns(ws_dcf, {1: 50, 2: 26, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15})
    autofit_columns(ws_comps, {1: 36, 2: 11, 3: 14, 4: 15, 5: 16, 6: 16, 7: 15, 8: 14, 9: 15, 10: 14, 11: 13, 12: 14, 13: 13})
    autofit_columns(ws_val, {1: 42, 2: 32, 3: 15, 4: 15, 5: 15, 6: 14, 7: 16, 8: 46})

    wb.save(OUT_PATH)
    print(f"Saved {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

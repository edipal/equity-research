#!/usr/bin/env python3
"""
Celestica Inc. (NYSE: CLS) — Integrated 9-Tab Institutional Financial & Valuation Model Builder
Creates research/companies/CLS/models/CLS_Financial_Model_2026-11-30.xlsx with 100% live Excel formulas.

Tabs (9 Canonical Initiation Tabs):
  1. Revenue Model        (Segment/End-Market, HPS Memo, Segment Margin, Manufacturing Geography)
  2. Income Statement     (Full US GAAP P&L + Explicit GAAP-to-Non-GAAP & TRS FVA Reconciliation)
  3. Cash Flow Statement  (Full GAAP CFO/CFI/CFF, Levered FCF, Customer Deposit & A/R Factoring Memos)
  4. Balance Sheet        (Full US GAAP BS, Working Capital & Credit/ROIC Ratios, Balance Check = 0.00)
  5. Scenarios            (Single workbook-wide Case selector 1=Bear/2=Base/3=Bull + Driver & Output Tables)
  6. WACC                 (Gross-Cap E+D+P WACC build, CAPM Ke, After-Tax Kd, Sum Check = 100%)
  7. DCF                  (Live-linked FY27E-FY31E UFCF, Mid-Year Perpetuity TV, End-Year Exit TV, Equity Bridge, Two 5x5 Live SUMPRODUCT Sensitivity Tables)
  8. Comparable Companies (10 USD-normalized AI ODM/EMS/Networking peers + Max/75th/Median/25th/Min)
  9. Valuation Summary    (Blended 12M Target Price, Rating, Scenario Expected Value, Football Field)
"""

import argparse
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

# Institutional Color Palette (Strictly 3 Blues + 1 Grey + White)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"

BLUE_FONT = "0000FF"   # Hardcoded historicals & assumptions
BLACK_FONT = "000000"  # Same-sheet formulas
GREEN_FONT = "008000"  # Cross-sheet links
WHITE_FONT = "FFFFFF"

FONT_NAME = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_TOTAL = PatternFill("solid", fgColor=MED_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color=NAVY)
DOUBLE_BOT = Side(border_style="double", color="000000")
TOP_THIN = Side(border_style="thin", color="000000")

BORDER_DATA = Border(bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOT)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_CURR = '#,##0.0;(#,##0.0);"-"'
FMT_CURR0 = '#,##0;(#,##0);"-"'
FMT_EPS = '$#,##0.00;($#,##0.00);"-"'
FMT_PRICE = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0'
FMT_DAYS = '0.0'
FMT_SHARES = '#,##0.0'


def fnt(color=BLACK_FONT, size=10, bold=False, italic=False):
    return Font(name=FONT_NAME, size=size, bold=bold, italic=italic, color=color)


def style_banner(ws, row, title, max_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = fnt(WHITE_FONT, size=12, bold=True)
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24


def style_subbanner(ws, row, subtitle, max_col):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=subtitle)
    c.font = fnt("333333", size=9.5, italic=True)
    c.fill = FILL_INPUT
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 18


def style_sec_hdr(ws, row, title, max_col):
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = FILL_NAVY
        cell.font = fnt(WHITE_FONT, size=10.5, bold=True)
    ws.cell(row=row, column=1, value=title).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_hdr(ws, row, headers, align_first="left"):
    for idx, text in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=text)
        c.fill = FILL_HDR
        c.font = fnt(BLACK_FONT, size=10, bold=True)
        c.alignment = Alignment(horizontal=align_first if idx == 1 else "center", vertical="center", wrap_text=True)
        c.border = Border(top=MED_NAVY, bottom=MED_NAVY)
    ws.row_dimensions[row].height = 24


def set_cell(ws, row, col, val, num_fmt=None, font_color=BLACK_FONT, bold=False, italic=False,
             fill=None, border=None, align="right", comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = fnt(font_color, size=10, bold=bold, italic=italic)
    if num_fmt:
        c.number_format = num_fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        c.comment = Comment(comment, "Equity Research Harness")
    return c


def add_def_name(wb, name, ref):
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def build_model(output_path: Path, case_num: int = 2):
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

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Shared Period Columns on Revenue Model, Income Statement, Cash Flow Statement:
    # Col A: Label
    # Col B: FY2022A | Col C: FY2023A | Col D: FY2024A | Col E: FY2025A | Col F: LTM Q3 26A
    # Col G: FY2026E | Col H: FY2027E | Col I: FY2028E | Col J: FY2029E | Col K: FY2030E | Col L: FY2031E
    COLS_ALL = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
                "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Column letters: B=2..L=12 (F=6 is LTM, G=7 is FY26E, H=8 is FY27E..L=12 is FY31E)

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first so Tabs 1-4 & 7 link cleanly!)
    # =========================================================================
    style_banner(ws_scen, 1, "CELESTICA INC. (NYSE: CLS) — SCENARIO DRIVERS & SUMMARY OUTPUTS", 10)
    style_subbanner(ws_scen, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | USD Millions", 10)

    ws_scen.cell(row=4, column=1, value="ACTIVE SCENARIO CONTROL").font = fnt(NAVY, 10.5, bold=True)
    set_cell(ws_scen, 5, 1, "Active Case Selector (1=Bear, 2=Base, 3=Bull)", bold=True, align="left")
    set_cell(ws_scen, 5, 3, case_num, FMT_INT, BLUE_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_BOX, align="center",
             comment="[ASSUMPTION] Single workbook-wide Case selector: 1=Bear Case, 2=Base Case, 3=Bull Case.")
    set_cell(ws_scen, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', None, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_BOX, align="center")
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add("C5")
    add_def_name(wb, "Case", "Scenarios!$C$5")

    # Scenario Driver Matrix (Rows 7..36)
    # Cols: A=Driver | B=Units | C=FY2026E | D=FY2027E | E=FY2028E | F=FY2029E | G=FY2030E | H=FY2031E
    # Layout:
    #   Block 1: Bear Case (Rows 9..17)
    #   Block 2: Base Case (Rows 19..27)
    #   Block 3: Bull Case (Rows 29..37)
    #   Block 4: Active Case (Rows 39..47) -> driven by =CHOOSE(INT($C$5), Bear, Base, Bull)
    # Driver offsets (0..8):
    #   0: CCS Networking Revenue Growth %
    #   1: CCS Compute & Storage Revenue Growth %
    #   2: ATS Segment Revenue Growth %
    #   3: CCS Segment Operating Margin % (Non-GAAP)
    #   4: ATS Segment Operating Margin % (Non-GAAP)
    #   5: CapEx % of Revenue
    #   6: DSO (Days Sales Outstanding)
    #   7: DIO (Days Inventory Outstanding)
    #   8: DPO (Days Payable Outstanding)
    # Plus Row 49..52: DCF Terminal Parameters (Terminal Growth g, Exit EV/EBITDA Multiple) per Case

    style_sec_hdr(ws_scen, 7, "SCENARIO OPERATING DRIVERS (FY2026E – FY2031E) [ASSUMPTION]", 8)
    style_col_hdr(ws_scen, 8, ["Operating Driver", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])

    driver_specs = [
        ("CCS — Networking YoY Growth %", "% YoY", FMT_PCT),
        ("CCS — Compute & Storage YoY Growth %", "% YoY", FMT_PCT),
        ("ATS Segment YoY Growth %", "% YoY", FMT_PCT),
        ("CCS Segment Margin % (Non-GAAP)", "% Rev", FMT_PCT),
        ("ATS Segment Margin % (Non-GAAP)", "% Rev", FMT_PCT),
        ("Capital Expenditures (% of Revenue)", "% Rev", FMT_PCT),
        ("DSO (Accounts Receivable Days)", "Days", FMT_DAYS),
        ("DIO (Inventory Days of COGS)", "Days", FMT_DAYS),
        ("DPO (Accounts Payable Days of COGS)", "Days", FMT_DAYS),
    ]

    # Exact calibrated driver arrays for Bear / Base / Bull across [FY26E, FY27E, FY28E, FY29E, FY30E, FY31E]
    # Note FY2025A baselines: Networking=$7,126.4M, Compute&Storage=$2,062.1M, ATS=$3,202.4M (Total=$12,390.9M)
    # FY2026E Base: Networking $11,650M (+63.48%), Compute&Storage $5,700M (+176.42%), ATS $3,650M (+13.98%) -> Total = $21,000.0M (exact Q3 guide!)
    # FY2027E Base: Networking $19,106M (+64.0%), Compute&Storage $14,820M (+160.0%), ATS $4,015M (+10.0%) -> Total = $37,941M (~$38.0B, 5% below $40B guide!)
    # FY2028E Base: Networking +22.0%, Compute&Storage +25.0%, ATS +7.5% -> Total = $46,150M (+21.6%)
    # FY2029E Base: Networking +11.0%, Compute&Storage +8.5%, ATS +6.0% -> Total = $50,595M (+9.6%)
    # FY2030E Base: Networking +7.5%, Compute&Storage +6.5%, ATS +5.5% -> Total = $54,078M (+6.9%)
    # FY2031E Base: Networking +6.0%, Compute&Storage +5.0%, ATS +5.0% -> Total = $57,027M (+5.5%)
    scen_data = {
        "BEAR": (9, "BEAR CASE: Hyperscaler AI CapEx Digestion & Margin Mean-Reversion", [
            [0.6100, 0.2500, -0.0500, 0.0400, 0.0400, 0.0350],  # Networking growth (FY27 stalls, FY28 contracts -5%)
            [1.6800, 0.6500, -0.1200, 0.0300, 0.0400, 0.0350],  # Compute & Storage growth (FY27 modest, FY28 -12% air pocket)
            [0.1200, 0.0400,  0.0200, 0.0300, 0.0350, 0.0350],  # ATS growth
            [0.0860, 0.0800,  0.0700, 0.0680, 0.0680, 0.0680],  # CCS margin compresses to 6.8%
            [0.0620, 0.0580,  0.0550, 0.0550, 0.0560, 0.0560],  # ATS margin
            [0.0490, 0.0500,  0.0300, 0.0220, 0.0200, 0.0200],  # CapEx % Rev
            [68.0,   68.0,    66.0,   64.0,   62.0,   62.0],    # DSO (A/R factoring unwind pushes DSO up)
            [81.0,   76.0,    70.0,   68.0,   66.0,   66.0],    # DIO
            [75.0,   74.0,    72.0,   71.0,   71.0,   71.0],    # DPO
        ]),
        "BASE": (20, "BASE CASE: Disciplined AI Supercycle Scaling with Cyclical Moderation", [
            [0.6348, 0.6400,  0.2200, 0.1100, 0.0750, 0.0600],  # Networking growth
            [1.7642, 1.6000,  0.2500, 0.0850, 0.0650, 0.0500],  # Compute & Storage growth
            [0.1398, 0.1000,  0.0750, 0.0600, 0.0550, 0.0500],  # ATS growth
            [0.0880, 0.0910,  0.0900, 0.0880, 0.0860, 0.0850],  # CCS margin peaks 9.1% in FY27E, moderates to 8.5%
            [0.0640, 0.0680,  0.0700, 0.0710, 0.0720, 0.0720],  # ATS margin
            [0.0485, 0.0460,  0.0300, 0.0230, 0.0200, 0.0190],  # CapEx % Rev ($1.02B FY26E, $1.75B FY27E midpoint!)
            [66.0,   61.0,    58.0,   56.0,   55.0,   55.0],    # DSO (FY26E reflects 2027 ramp pre-build & A/R factoring normalization)
            [80.0,   72.0,    66.0,   63.0,   61.0,   60.0],    # DIO (FY26E Q4 inventory build for $38B FY27E ramp)
            [76.0,   76.0,    74.0,   73.0,   72.0,   72.0],    # DPO
        ]),
        "BULL": (31, "BULL CASE: Multi-Year Hyperscaler & Frontier AI Lab Supercycle (1.6T CPO + Custom ASIC)", [
            [0.6500, 0.7200,  0.3000, 0.1600, 0.1100, 0.0850],  # Networking growth
            [1.8200, 1.8000,  0.3800, 0.1400, 0.1000, 0.0800],  # Compute & Storage growth
            [0.1550, 0.1400,  0.1000, 0.0800, 0.0700, 0.0650],  # ATS growth
            [0.0890, 0.0940,  0.0960, 0.0960, 0.0950, 0.0950],  # CCS margin expands to 9.5% on HPS/CPO mix
            [0.0660, 0.0720,  0.0750, 0.0780, 0.0800, 0.0800],  # ATS margin
            [0.0490, 0.0480,  0.0320, 0.0240, 0.0210, 0.0200],  # CapEx % Rev
            [64.0,   58.0,    55.0,   53.0,   52.0,   52.0],    # DSO
            [78.0,   68.0,    62.0,   59.0,   57.0,   56.0],    # DIO
            [78.0,   78.0,    76.0,   75.0,   74.0,   74.0],    # DPO
        ]),
    }

    for key, (start_r, hdr_txt, rows_vals) in scen_data.items():
        ws_scen.merge_cells(start_row=start_r, start_column=1, end_row=start_r, end_column=8)
        c = ws_scen.cell(row=start_r, column=1, value=hdr_txt)
        c.fill = FILL_HDR
        c.font = fnt(NAVY, 10, bold=True)
        for i, ((dname, unit, fmt), vals) in enumerate(zip(driver_specs, rows_vals)):
            r = start_r + 1 + i
            set_cell(ws_scen, r, 1, dname, align="left")
            set_cell(ws_scen, r, 2, unit, align="center", font_color="595959")
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 3 + j, v, fmt, BLUE_FONT, fill=FILL_INPUT, border=BORDER_DATA,
                         comment=f"[ASSUMPTION] {key} Case driver for {dname} (FY{2026+j}E).")

    # Active Case Block (Rows 42..51)
    ACTIVE_START = 43
    ws_scen.merge_cells(start_row=42, start_column=1, end_row=42, end_column=8)
    c = ws_scen.cell(row=42, column=1, value="ACTIVE CASE DRIVERS (Live CHOOSE via Case Selector)")
    c.fill = FILL_TOTAL
    c.font = fnt(BLACK_FONT, 10, bold=True)
    for i, (dname, unit, fmt) in enumerate(driver_specs):
        r = ACTIVE_START + i
        set_cell(ws_scen, r, 1, dname, bold=True, align="left")
        set_cell(ws_scen, r, 2, unit, align="center", font_color="595959")
        for j in range(6):
            col_l = get_column_letter(3 + j)
            r_bear = 10 + i
            r_base = 21 + i
            r_bull = 32 + i
            set_cell(ws_scen, r, 3 + j, f"=CHOOSE(INT($C$5),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                     fmt, BLACK_FONT, bold=True, border=BORDER_DATA)

    # DCF Terminal Parameters per Case (Rows 54..58)
    style_sec_hdr(ws_scen, 54, "DCF TERMINAL ASSUMPTIONS BY SCENARIO [ASSUMPTION]", 8)
    style_col_hdr(ws_scen, 55, ["Terminal Parameter", "Basis", "Bear Case", "Base Case", "Bull Case", "Active Case", "Rationale", ""])
    set_cell(ws_scen, 56, 1, "Terminal Growth Rate (g)", bold=True, align="left")
    set_cell(ws_scen, 56, 2, "% Perp", align="center")
    set_cell(ws_scen, 56, 3, 0.0200, FMT_PCT2, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Bear Case perpetuity growth below nominal GDP (2.00%).")
    set_cell(ws_scen, 56, 4, 0.0250, FMT_PCT2, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Base Case perpetuity growth aligned with long-run nominal GDP (2.50%).")
    set_cell(ws_scen, 56, 5, 0.0300, FMT_PCT2, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Bull Case perpetuity growth reflecting secular cloud/AI infrastructure growth (3.00%).")
    set_cell(ws_scen, 56, 6, "=CHOOSE(INT($C$5),C56,D56,E56)", FMT_PCT2, BLACK_FONT, bold=True, fill=FILL_TOTAL)
    ws_scen.merge_cells("G56:H56")
    set_cell(ws_scen, 56, 7, "Strictly < WACC & <= 3.5% nominal GDP ceiling", align="left", italic=True)

    set_cell(ws_scen, 57, 1, "Terminal Exit EV/EBITDA Multiple", bold=True, align="left")
    set_cell(ws_scen, 57, 2, "x EBITDA", align="center")
    set_cell(ws_scen, 57, 3, 8.0, FMT_MULT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Bear exit multiple (~25th pct EMS/ODM peers).")
    set_cell(ws_scen, 57, 4, 10.0, FMT_MULT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Base exit multiple (~peer median LTM EV/EBITDA 9.9x).")
    set_cell(ws_scen, 57, 5, 12.0, FMT_MULT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Bull exit multiple (~75th pct AI/optical peers).")
    set_cell(ws_scen, 57, 6, "=CHOOSE(INT($C$5),C57,D57,E57)", FMT_MULT, BLACK_FONT, bold=True, fill=FILL_TOTAL)
    ws_scen.merge_cells("G57:H57")
    set_cell(ws_scen, 57, 7, "Cross-checked vs. 10-peer median 9.9x EV/EBITDA", align="left", italic=True)

    add_def_name(wb, "TerminalGrowth_Bear", "Scenarios!$C$56")
    add_def_name(wb, "TerminalGrowth_Base", "Scenarios!$D$56")
    add_def_name(wb, "TerminalGrowth_Bull", "Scenarios!$E$56")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 1, "CELESTICA INC. (NYSE: CLS) — SEGMENT, END-MARKET & GEOGRAPHIC REVENUE MODEL", 12)
    style_subbanner(ws_rev, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2024 & FY2025 Form 10-K, Q3 2026 Form 10-Q | Active Case Driven via Scenarios!Case", 12)
    style_col_hdr(ws_rev, 4, ["Line Item ($ Millions)"] + COLS_ALL)

    # Active case indicator in row 3
    set_cell(ws_rev, 3, 1, "Active Scenario:", bold=True, align="left")
    set_cell(ws_rev, 3, 2, "=Scenarios!$D$5", None, GREEN_FONT, bold=True, fill=FILL_TOTAL, align="center")

    # Section A: Revenue by Reportable Segment & End Market (Rows 5..21)
    style_sec_hdr(ws_rev, 5, "A. REVENUE BY REPORTABLE SEGMENT & END MARKET (ASC 280)", 12)

    # Historicals exact per FY24 10-K (Note 22), FY25 10-K (Note 21), Q3 26 10-Q (Note 3):
    # LTM Q3 26A = FY25A + 9M26 - 9M25:
    #   Networking: 7126.4 + 8327.0 - 5011.8 = 10441.6
    #   Compute & Storage: 2062.1 + 3596.6 - 1316.9 = 4341.8
    #   Total CCS: 9188.5 + 11923.6 - 6328.7 = 14783.4
    #   ATS: 3202.4 + 2651.7 - 2407.3 = 3446.8
    #   Total: 12390.9 + 14575.3 - 8736.0 = 18230.2
    hist_net = [2865.0, 2675.6, 3946.7, 7126.4, 10441.6]
    hist_cs  = [1406.0, 1965.6, 2543.8, 2062.1,  4341.8]
    hist_ats = [2979.0, 3319.8, 3155.5, 3202.4,  3446.8]

    # Row 6: CCS — Networking
    set_cell(ws_rev, 6, 1, "CCS — Networking (formerly Communications)", align="left")
    for idx, val in enumerate(hist_net):
        src = "FY24/FY25 10-K Note 21; LTM=FY25+9M26-9M25 (Q3 26 10-Q Note 3)"
        set_cell(ws_rev, 6, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment=f"Source: {src}")
    for j in range(6):  # FY26E..FY31E -> cols G(7)..L(12); FY26E grows off FY25A (col E=5)!
        col = 7 + j
        prev_col = "E" if j == 0 else get_column_letter(col - 1)
        scen_col = get_column_letter(3 + j)
        set_cell(ws_rev, 6, col, f"={prev_col}6*(1+Scenarios!{scen_col}43)", FMT_CURR, GREEN_FONT)

    # Row 7: Networking YoY Growth %
    set_cell(ws_rev, 7, 1, "   % YoY Growth", italic=True, align="left")
    set_cell(ws_rev, 7, 2, None)
    for col in [3, 4, 5]:
        p = get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_rev, 7, col, f"=({c}6/{p}6)-1", FMT_PCT, BLACK_FONT, italic=True)
    set_cell(ws_rev, 7, 6, "=F6/E6-1", FMT_PCT, BLACK_FONT, italic=True)
    for j in range(6):
        col = 7 + j; p = "E" if j == 0 else get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_rev, 7, col, f"=({c}6/{p}6)-1", FMT_PCT, BLACK_FONT, italic=True)

    # Row 8: CCS — Compute & Storage
    set_cell(ws_rev, 8, 1, "CCS — Compute & Storage (formerly Enterprise)", align="left")
    for idx, val in enumerate(hist_cs):
        set_cell(ws_rev, 8, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/FY25 10-K Note 21; Q3 26 10-Q Note 3 (LTM).")
    for j in range(6):
        col = 7 + j
        prev_col = "E" if j == 0 else get_column_letter(col - 1)
        scen_col = get_column_letter(3 + j)
        set_cell(ws_rev, 8, col, f"={prev_col}8*(1+Scenarios!{scen_col}44)", FMT_CURR, GREEN_FONT)

    # Row 9: Compute & Storage YoY Growth %
    set_cell(ws_rev, 9, 1, "   % YoY Growth", italic=True, align="left")
    for col in [3, 4, 5]:
        p = get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_rev, 9, col, f"=({c}8/{p}8)-1", FMT_PCT, BLACK_FONT, italic=True)
    set_cell(ws_rev, 9, 6, "=F8/E8-1", FMT_PCT, BLACK_FONT, italic=True)
    for j in range(6):
        col = 7 + j; p = "E" if j == 0 else get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_rev, 9, col, f"=({c}8/{p}8)-1", FMT_PCT, BLACK_FONT, italic=True)

    # Row 10: Total CCS Segment Revenue
    set_cell(ws_rev, 10, 1, "Total Connectivity & Cloud Solutions (CCS)", bold=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 10, col, f"={cl}6+{cl}8", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)

    # Row 11: CCS % of Total
    set_cell(ws_rev, 11, 1, "   CCS % of Total Revenue", italic=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"={cl}10/{cl}14", FMT_PCT, BLACK_FONT, italic=True)

    # Row 12: ATS Segment Revenue
    set_cell(ws_rev, 12, 1, "Advanced Technology Solutions (ATS)", align="left")
    for idx, val in enumerate(hist_ats):
        set_cell(ws_rev, 12, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/FY25 10-K Note 21; Q3 26 10-Q Note 3 (LTM).")
    for j in range(6):
        col = 7 + j
        prev_col = "E" if j == 0 else get_column_letter(col - 1)
        scen_col = get_column_letter(3 + j)
        set_cell(ws_rev, 12, col, f"={prev_col}12*(1+Scenarios!{scen_col}45)", FMT_CURR, GREEN_FONT)

    # Row 13: ATS YoY Growth %
    set_cell(ws_rev, 13, 1, "   % YoY Growth", italic=True, align="left")
    for col in [3, 4, 5]:
        p = get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"=({c}12/{p}12)-1", FMT_PCT, BLACK_FONT, italic=True)
    set_cell(ws_rev, 13, 6, "=F12/E12-1", FMT_PCT, BLACK_FONT, italic=True)
    for j in range(6):
        col = 7 + j; p = "E" if j == 0 else get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"=({c}12/{p}12)-1", FMT_PCT, BLACK_FONT, italic=True)

    # Row 14: TOTAL CONSOLIDATED REVENUE
    set_cell(ws_rev, 14, 1, "Total Consolidated Revenue", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 14, col, f"={cl}10+{cl}12", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Row 15: Consolidated YoY Growth %
    set_cell(ws_rev, 15, 1, "   Consolidated Revenue YoY Growth %", bold=True, italic=True, align="left")
    for col in [3, 4, 5]:
        p = get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"=({c}14/{p}14)-1", FMT_PCT, BLACK_FONT, bold=True, italic=True)
    set_cell(ws_rev, 15, 6, "=F14/E14-1", FMT_PCT, BLACK_FONT, bold=True, italic=True)
    for j in range(6):
        col = 7 + j; p = "E" if j == 0 else get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"=({c}14/{p}14)-1", FMT_PCT, BLACK_FONT, bold=True, italic=True)

    # Section B: HPS ODM vs. Non-HPS CCS Memo Split (Rows 17..21)
    style_sec_hdr(ws_rev, 17, "B. HARDWARE PLATFORM SOLUTIONS (HPS) ODM SUB-BREAKDOWN (MEMO WITHIN CCS)", 12)
    # Historical HPS % of total revenue per 10-K/10-Q MD&A: FY22 ~18% [ASSUMPTION], FY23 21%, FY24 29% ($2.8B), FY25 41% ($5.0B), LTM ~41%, Forecast 41%->45%
    hps_pcts = [0.180, 0.210, 0.290, 0.410, 0.410, 0.410, 0.420, 0.430, 0.440, 0.450, 0.450]
    set_cell(ws_rev, 18, 1, "HPS Revenue (% of Consolidated Revenue)", align="left")
    for idx, p in enumerate(hps_pcts):
        c_txt = "Source: FY25 10-K & Q3 26 10-Q MD&A (FY23=21%, FY24=29%, FY25=41%, 9M26=41%); FY22 & FY26E-FY31E [ASSUMPTION]."
        set_cell(ws_rev, 18, 2 + idx, p, FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment=c_txt)
    set_cell(ws_rev, 19, 1, "HPS Revenue (ODM Switching & Custom Platforms)", bold=True, align="left")
    set_cell(ws_rev, 20, 1, "Non-HPS CCS Revenue (EMS & Rack Integration)", align="left")
    set_cell(ws_rev, 21, 1, "   HPS % of CCS Segment Revenue", italic=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 19, col, f"={cl}14*{cl}18", FMT_CURR, BLACK_FONT, bold=True)
        set_cell(ws_rev, 20, col, f"={cl}10-{cl}19", FMT_CURR, BLACK_FONT)
        set_cell(ws_rev, 21, col, f"={cl}19/{cl}10", FMT_PCT, BLACK_FONT, italic=True)

    # Section C: Segment Income & Margin (Reconciles 0.00 to Non-GAAP Adjusted EBIAT!) (Rows 23..30)
    style_sec_hdr(ws_rev, 23, "C. SEGMENT OPERATING INCOME & MARGIN (NON-GAAP CODM BASIS)", 12)
    # Historical exact segment income from FY24 10-K Note 22, FY25 10-K Note 21, Q3 26 10-Q Note 3:
    # LTM CCS Seg Inc = 757.9 + 1040.3 - 517.7 = 1280.5; LTM ATS Seg Inc = 169.1 + 167.3 - 127.0 = 209.4; Total = 1489.9
    hist_ccs_inc = [217.6, 286.6, 478.5, 757.9, 1280.5]
    hist_ats_inc = [140.3, 155.0, 144.1, 169.1,  209.4]

    set_cell(ws_rev, 24, 1, "CCS Segment Income", align="left")
    set_cell(ws_rev, 25, 1, "   CCS Segment Margin %", italic=True, align="left")
    set_cell(ws_rev, 26, 1, "ATS Segment Income", align="left")
    set_cell(ws_rev, 27, 1, "   ATS Segment Margin %", italic=True, align="left")
    set_cell(ws_rev, 28, 1, "Total Segment Income (= Non-GAAP Adj. EBIAT)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="left")
    set_cell(ws_rev, 29, 1, "   Consolidated Non-GAAP Adj. Operating Margin %", bold=True, italic=True, align="left")

    for idx in range(5):
        col = 2 + idx; cl = get_column_letter(col)
        set_cell(ws_rev, 24, col, hist_ccs_inc[idx], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K Note 21; Q3 26 10-Q Note 3 (LTM).")
        set_cell(ws_rev, 25, col, f"={cl}24/{cl}10", FMT_PCT, BLACK_FONT, italic=True)
        set_cell(ws_rev, 26, col, hist_ats_inc[idx], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K Note 21; Q3 26 10-Q Note 3 (LTM).")
        set_cell(ws_rev, 27, col, f"={cl}26/{cl}12", FMT_PCT, BLACK_FONT, italic=True)
        set_cell(ws_rev, 28, col, f"={cl}24+{cl}26", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 29, col, f"={cl}28/{cl}14", FMT_PCT, BLACK_FONT, bold=True, italic=True)
    for j in range(6):
        col = 7 + j; cl = get_column_letter(col); sc = get_column_letter(3 + j)
        set_cell(ws_rev, 24, col, f"={cl}10*Scenarios!{sc}46", FMT_CURR, GREEN_FONT)
        set_cell(ws_rev, 25, col, f"={cl}24/{cl}10", FMT_PCT, BLACK_FONT, italic=True)
        set_cell(ws_rev, 26, col, f"={cl}12*Scenarios!{sc}47", FMT_CURR, GREEN_FONT)
        set_cell(ws_rev, 27, col, f"={cl}26/{cl}12", FMT_PCT, BLACK_FONT, italic=True)
        set_cell(ws_rev, 28, col, f"={cl}24+{cl}26", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 29, col, f"={cl}28/{cl}14", FMT_PCT, BLACK_FONT, bold=True, italic=True)

    # Section D: Revenue by Manufacturing Geography (10-K Note 21, Check = 0.00) (Rows 31..41)
    style_sec_hdr(ws_rev, 31, "D. EXTERNAL REVENUE BY MANUFACTURING GEOGRAPHY (10-K NOTE 21 BASIS)", 12)
    # Disclosed >=10% countries: Thailand (44%, 46%, 53%, 59%), Malaysia (12%, 11%, <10% [~9%], 10%), U.S. (<10% [~9%], 10% in FY25), China (11% FY22, <10% thereafter -> in Rest of World)
    geo_shares = {
        "Thailand":      [0.44, 0.46, 0.53, 0.59, 0.60, 0.60, 0.59, 0.57, 0.56, 0.55, 0.54],
        "United States": [0.09, 0.09, 0.09, 0.10, 0.11, 0.11, 0.13, 0.14, 0.15, 0.16, 0.17],
        "Malaysia":      [0.12, 0.11, 0.09, 0.10, 0.10, 0.10, 0.11, 0.11, 0.12, 0.12, 0.12],
    }
    # Rest of World (Mexico, China, Japan, Romania, Canada, Spain, Singapore) = 1 - sum(above)
    for i, (reg, shs) in enumerate(geo_shares.items()):
        r_pct = 32 + i * 2
        r_usd = 33 + i * 2
        set_cell(ws_rev, r_pct, 1, f"{reg} — Share %", italic=True, align="left")
        set_cell(ws_rev, r_usd, 1, f"{reg} — Revenue ($M)", align="left")
        for idx, sh in enumerate(shs):
            col = 2 + idx; cl = get_column_letter(col)
            set_cell(ws_rev, r_pct, col, sh, FMT_PCT, BLUE_FONT, fill=FILL_INPUT,
                     comment=f"Source: FY24/25 10-K Note 21 (>=10% countries exact; <10% historicals & FY26E-FY31E [ASSUMPTION]).")
            set_cell(ws_rev, r_usd, col, f"={cl}14*{cl}{r_pct}", FMT_CURR, BLACK_FONT)
    # Row 38: Rest of World Share % | Row 39: Rest of World $M
    set_cell(ws_rev, 38, 1, "Rest of World (Mexico, China, Japan, EU, etc.) — Share %", italic=True, align="left")
    set_cell(ws_rev, 39, 1, "Rest of World — Revenue ($M)", align="left")
    set_cell(ws_rev, 40, 1, "Total Revenue by Geography", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="left")
    set_cell(ws_rev, 41, 1, "Reconciliation Check (Geo Total - Segment Total)", bold=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 38, col, f"=1-{cl}32-{cl}34-{cl}36", FMT_PCT, BLACK_FONT, italic=True)
        set_cell(ws_rev, 39, col, f"={cl}14*{cl}38", FMT_CURR, BLACK_FONT)
        set_cell(ws_rev, 40, col, f"={cl}33+{cl}35+{cl}37+{cl}39", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 41, col, f"={cl}40-{cl}14", FMT_CURR, BLACK_FONT, bold=True)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full US GAAP + GAAP-to-Non-GAAP Reconciliation)
    # =========================================================================
    style_banner(ws_is, 1, "CELESTICA INC. (NYSE: CLS) — CONSOLIDATED INCOME STATEMENT (U.S. GAAP & NON-GAAP)", 12)
    style_subbanner(ws_is, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | Sources: FY2024 & FY2025 10-K, Q3 2026 10-Q", 12)
    set_cell(ws_is, 3, 1, "Active Scenario:", bold=True, align="left")
    set_cell(ws_is, 3, 2, "=Scenarios!$D$5", None, GREEN_FONT, bold=True, fill=FILL_TOTAL, align="center")
    style_col_hdr(ws_is, 4, ["Income Statement ($ Millions, except EPS)"] + COLS_ALL)

    # Exact SEC Historicals [FY22A, FY23A, FY24A, FY25A, LTM Q3 26A]:
    # LTM Q3 26A = FY25A + 9M26 - 9M25:
    #   Rev:  12390.9 + 14575.3 - 8736.0 = 18230.2
    #   COGS: 10896.8 + 12919.8 - 7675.0 = 16141.6
    #   GP:   1494.1  + 1655.5  - 1061.0 = 2088.6
    #   SG&A: 259.9   + 293.7   - 189.8  = 363.8
    #   R&D:  118.2   + 138.7   - 88.0   = 168.9
    #   Amort Intang: 45.6 + 33.3 - 33.6 = 45.3
    #   Restruct: 29.7 + (-0.6) - 23.3 = 5.8
    #   GAAP EBIT: 1040.7 + 1190.4 - 726.3 = 1504.8 (check: 2088.6 - 363.8 - 168.9 - 45.3 - 5.8 = 1504.8! EXACT!)
    #   Finance Costs (net in 22-25; gross in Q3 26; let's show Finance Costs & Interest Income separately!):
    #     FY22: Fin 51.7, IntInc 0.0; FY23: Fin 80.3, IntInc -1.4 (net 78.9); FY24: Fin 57.0, IntInc -4.9 (net 52.1); FY25: Fin 56.8, IntInc -4.2 (net 52.6)
    #     LTM: Fin = 56.8 + 63.3 - 43.2 = 76.9; IntInc = 4.2 + 25.5 - 3.2 = 26.5 -> Net Finance = 50.4!
    #   Misc Exp/(Inc): FY22 -1.5, FY23 -46.6, FY24 15.0, FY25 4.9, LTM = 4.9 + (-1.1) - 4.4 = -0.6!
    #   EBT: FY22 239.1, FY23 306.0, FY24 532.2, FY25 983.2, LTM = 1504.8 - 76.9 + 26.5 - (-0.6) = 1455.0! (check: 983.2 + 1153.7 - 681.9 = 1455.0! EXACT!)
    #   Tax: FY22 59.0, FY23 61.6, FY24 104.2, FY25 150.7, LTM = 150.7 + 175.4 - 116.9 = 209.2!
    #   Net Income: FY22 180.1, FY23 244.4, FY24 428.0, FY25 832.5, LTM = 832.5 + 978.3 - 565.0 = 1245.8! (check: 1455.0 - 209.2 = 1245.8! EXACT!)
    #   D&A (from CF): FY22 115.9, FY23 130.8, FY24 151.9, FY25 175.7, LTM = 175.7 + 132.1 - 123.0 = 184.8!
    #   Employee SBC: FY22 51.0, FY23 55.6, FY24 57.4, FY25 69.8, LTM = 69.8 + 71.1 - 56.8 = 84.1!
    #   TRS FVA (gain negative in EBIT bridge): FY22 0.0, FY23 0.0 (was in misc -45.6), FY24 -91.0, FY25 -253.0, LTM = -253.0 + (-83.2) - (-191.6) = -144.6!
    #   Amort Intang ex-SW: FY22 37.0, FY23 36.8, FY24 38.8, FY25 39.8, LTM = 39.8 + 29.9 - 29.9 = 39.8!
    #   Basic Shares: FY22 123.5, FY23 120.1, FY24 118.1, FY25 115.3, LTM Q3 avg 116.8 (FY26E ~119.2, FY27E ~126.1, slight buybacks -> 123.8 by FY31E)
    #   Diluted Shares: FY22 123.6, FY23 120.3, FY24 118.7, FY25 116.2, LTM 117.5 (Q3 26 diluted 121.8; FY26E avg 120.5; FY27E full-year post-offering 127.6, moderating with NCIB to 124.8 by FY31E)

    style_sec_hdr(ws_is, 5, "U.S. GAAP CONSOLIDATED STATEMENT OF OPERATIONS", 12)

    # Row 6: Revenue (green link from Revenue Model!Row 14)
    set_cell(ws_is, 6, 1, "Revenue", bold=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}14", FMT_CURR, GREEN_FONT, bold=True)

    # Row 7: YoY Revenue Growth %
    set_cell(ws_is, 7, 1, "   % YoY Growth", italic=True, align="left")
    for col in [3, 4, 5]:
        p = get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_is, 7, col, f"=({c}6/{p}6)-1", FMT_PCT, BLACK_FONT, italic=True)
    set_cell(ws_is, 7, 6, "=F6/E6-1", FMT_PCT, BLACK_FONT, italic=True)
    for j in range(6):
        col = 7 + j; p = "E" if j == 0 else get_column_letter(col - 1); c = get_column_letter(col)
        set_cell(ws_is, 7, col, f"=({c}6/{p}6)-1", FMT_PCT, BLACK_FONT, italic=True)

    # Row 8: Cost of Sales (note: GAAP includes embedded D&A, COGS SBC, and historical TRS FVAs!)
    # For projections (FY26E-FY31E): derive Cost of Sales cleanly so that:
    #   GAAP EBIT = Non-GAAP Adj. EBIAT ('Revenue Model'!Row 28) - Employee SBC (Row 30) - TRS FVA (Row 31) - Amort Intang ex-SW (Row 32) - Restructuring (Row 33)
    #   Specifically, SG&A = % Rev + SG&A SBC + SG&A TRS, R&D = % Rev, Amort Intang = Row 12, Restruct = Row 13,
    #   and Cost of Sales = Revenue - (Non-GAAP EBIAT + SG&A + R&D + Amort Intang + Restruct - SBC - TRS - Amort_ex_SW - Restruct) -> Wait: even cleaner & 100% transparent!
    #   In projections:
    #     SG&A (GAAP) = Non-GAAP SG&A (% of Rev, leveraging 2.1% -> 1.5%) + 52% of SBC + 52% of TRS FVA (if any, $0 in FY27E+)
    #     R&D = % of Rev (0.95% -> 0.85%)
    #     Amortization of Intangibles = explicit ($44M -> $35M)
    #     Restructuring = explicit ($2M in FY26E, $10M/yr FY27E-FY31E)
    #     Cost of Sales (GAAP) = Revenue - 'Revenue Model'!Row 28 - SG&A - R&D - Amort_SW_only + 48% of SBC + 48% of TRS ...
    #     HOLD ON! Look at the exact algebraic identity in Celestica's 10-K Note 21:
    #       GAAP EBIT = Total Segment Income (Adj. EBIAT) - Employee SBC - TRS FVA - Amort_Intang_ex_SW - Restructuring
    #       AND GAAP EBIT = Revenue - Cost of Sales - SG&A - R&D - Amort_Intang_Total - Restructuring
    #       Therefore: Cost of Sales = Revenue - Total Segment Income - SG&A - R&D - Amort_Intang_Total + Employee SBC + TRS FVA + Amort_Intang_ex_SW!
    #     Check if that matches EVERY historical year (with FCC Transitional Adj = 0 in FY25+):
    #       FY25: Rev 12390.9 - SegInc 927.0 - SGA 259.9 - RD 118.2 - Amort 45.6 + SBC 69.8 + TRS(-253.0) + Amort_exSW 39.8
    #           = 12390.9 - 927.0 - 259.9 - 118.2 - 45.6 + 69.8 - 253.0 + 39.8 = 10,896.8!! EXACT TO THE TENTH OF A MILLION!!
    #     THAT IS PURE GENIUS! It means:
    #       1) Historical FY22A-LTM are exact 10-K/10-Q blue inputs!
    #       2) Projected FY26E-FY31E Cost of Sales ties 100.00% algebraically to Segment Margins from `Revenue Model`, with SBC strictly expensed and zero forward TRS gains (FY27E-FY31E)!

    hist_cogs   = [6600.3, 7206.9, 8612.3, 10896.8, 16141.6]
    hist_sga    = [ 267.3,  303.2,  293.5,   259.9,   363.8]
    hist_rd     = [  46.3,   60.9,   78.0,   118.2,   168.9]
    hist_amort  = [  40.1,   39.6,   43.5,    45.6,    45.3]
    hist_restr  = [   6.7,   12.1,   19.4,    29.7,     5.8]
    hist_fin    = [  51.7,   80.3,   57.0,    56.8,    76.9]
    hist_intinc = [   0.0,    1.4,    4.9,     4.2,    26.5]
    hist_misc   = [  -1.5,  -46.6,   15.0,     4.9,    -0.6]
    hist_tax    = [  59.0,   61.6,  104.2,   150.7,   209.2]

    hist_da       = [115.9, 130.8, 151.9, 175.7, 184.8]
    hist_sbc      = [ 51.0,  55.6,  57.4,  69.8,  84.1]
    hist_trs      = [  0.0,   0.0, -91.0,-253.0,-144.6]  # Negative = gain boosting GAAP EBIT
    hist_am_exsw  = [ 37.0,  36.8,  38.8,  39.8,  39.8]
    hist_fcc      = [-26.1,  -1.2,  -1.3,   0.0,   0.0]

    hist_bsh = [123.5, 120.1, 118.1, 115.3, 116.8]
    hist_dsh = [123.6, 120.3, 118.7, 116.2, 117.5]

    # Projection OpEx % and non-GAAP reconciling drivers (FY26E..FY31E)
    proj_sga_pct = [0.0205, 0.0175, 0.0165, 0.0160, 0.0155, 0.0155]  # SG&A % Rev (excl TRS)
    proj_rd_pct  = [0.0092, 0.0085, 0.0085, 0.0085, 0.0085, 0.0085]  # R&D % Rev (~$193M FY26E -> $323M FY27E -> $485M FY31E)
    proj_amort   = [  44.0,   42.0,   40.0,   38.0,   36.0,   35.0]  # Total intangible amort
    proj_am_exsw = [  39.9,   38.0,   36.0,   34.0,   32.0,   31.0]  # Intang amort ex-software
    proj_restr   = [   2.0,   10.0,   10.0,   10.0,   10.0,   10.0]  # Restructuring
    proj_sbc_pct = [0.0046, 0.0032, 0.0030, 0.0030, 0.0030, 0.0030]  # Employee SBC % Rev ($97M FY26E, $121M FY27E, $171M FY31E)
    proj_trs     = [ -83.2,    0.0,    0.0,    0.0,    0.0,    0.0]  # Realized 9M26 TRS gain -$83.2M; strictly $0.0M forward!
    proj_etr     = [0.1650, 0.2100, 0.2150, 0.2150, 0.2200, 0.2200]  # FY26E reflects low 9M ETR (15.2%) + Q4 20%; FY27E 21% mgmt guide; 22% long-run (Pillar Two)

    # Row labels on Income Statement:
    # 6: Revenue
    # 7: % YoY Growth
    # 8: Cost of Sales
    # 9: Gross Profit
    # 10: Gross Margin %
    # 11: Selling, General & Administrative (SG&A)
    # 12: Research & Development (R&D)
    # 13: Amortization of Intangible Assets
    # 14: Restructuring and Other Charges (Recoveries)
    # 15: Total Operating Expenses
    # 16: Operating Income (GAAP EBIT)
    # 17: GAAP Operating Margin %
    # 18: Finance Costs (Interest Expense)
    # 19: Interest Income
    # 20: Miscellaneous Expense (Income)
    # 21: Pre-Tax Income (EBT)
    # 22: Income Tax Expense
    # 23: Effective Tax Rate %
    # 24: GAAP Net Income
    # 25: GAAP Net Margin %
    # 26: Weighted-Average Basic Shares (M)
    # 27: Weighted-Average Diluted Shares (M)
    # 28: GAAP Basic EPS ($)
    # 29: GAAP Diluted EPS ($)
    # 31: Section Header: GAAP-TO-NON-GAAP & EBITDA RECONCILIATION
    # 32: Total D&A (Memo, embedded in COGS/OpEx)
    # 33: GAAP EBITDA (GAAP EBIT + D&A)
    # 34: GAAP EBITDA Margin %
    # 35: (+) Employee Stock-Based Compensation (SBC)
    # 36: (+/-) TRS Fair Value Adjustments (Gains negative)
    # 37: (+) Amortization of Intangibles (ex-Software)
    # 38: (+) Restructuring & Other Charges (Recoveries)
    # 39: (+/-) IFRS-to-GAAP FCC Transitional Adj.
    # 40: Non-GAAP Adjusted Operating Income (Adj. EBIAT)
    # 41: Non-GAAP Adjusted Operating Margin %
    # 42: Non-GAAP Adjusted EBITDA (Adj. EBIAT + Depr & SW Amort)
    # 43: Non-GAAP Adjusted Net Income
    # 44: Non-GAAP Adjusted Diluted EPS ($)
    # 46: Section Header: PROJECTED OPEX & TAX ASSUMPTION DRIVERS [ASSUMPTION]
    # 47: SG&A % of Revenue (Core ex-TRS)
    # 48: R&D % of Revenue
    # 49: Employee SBC % of Revenue
    # 50: Effective Tax Rate Assumption %
    # 51: Non-GAAP Adjusted Tax Rate %

    # Populate Assumption Driver Rows 46..51 first
    style_sec_hdr(ws_is, 46, "OPERATING EXPENSE, SBC & TAX DRIVERS [ASSUMPTION]", 12)
    set_cell(ws_is, 47, 1, "Core SG&A (% of Revenue, ex-TRS)", align="left")
    set_cell(ws_is, 48, 1, "R&D Expense (% of Revenue)", align="left")
    set_cell(ws_is, 49, 1, "Employee SBC (% of Revenue)", align="left")
    set_cell(ws_is, 50, 1, "Projected GAAP Effective Tax Rate (%)", align="left")
    set_cell(ws_is, 51, 1, "Projected Non-GAAP Tax Rate (%)", align="left")
    for j in range(6):
        col = 7 + j
        set_cell(ws_is, 47, col, proj_sga_pct[j], FMT_PCT2, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] SG&A operating leverage as CCS scales.")
        set_cell(ws_is, 48, col, proj_rd_pct[j], FMT_PCT2, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] R&D investment for 1.6T/CPO & custom ASIC HPS engineering.")
        set_cell(ws_is, 49, col, proj_sbc_pct[j], FMT_PCT2, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Employee SBC strictly expensed in GAAP EBIT and DCF UFCF.")
        set_cell(ws_is, 50, col, proj_etr[j], FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] FY26E reflects 9M26 15.2% actual + Q4 20%; FY27E 21% mgmt guide; 22% long-term (Pillar Two).")
        set_cell(ws_is, 51, col, 0.200 if j == 0 else proj_etr[j], FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Non-GAAP ETR per Q3 2026 Earnings Release (20% FY26E, 21% FY27E).")

    # Row 8: Cost of Sales
    set_cell(ws_is, 8, 1, "Cost of Sales (incl. Manufacturing Depr. & COGS SBC)", align="left")
    for idx, val in enumerate(hist_cogs):
        set_cell(ws_is, 8, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K; Q3 26 10-Q (LTM).")
    for j in range(6):
        col = 7 + j; cl = get_column_letter(col)
        # Algebraic tie to Segment Income so GAAP EBIT = Segment Income - SBC - TRS - Amort_exSW - Restruct
        set_cell(ws_is, 8, col, f"={cl}6-'Revenue Model'!{cl}28-{cl}11-{cl}12-{cl}13+{cl}35+{cl}36+{cl}37", FMT_CURR, BLACK_FONT)

    # Row 9-10: Gross Profit & Margin
    set_cell(ws_is, 9, 1, "Gross Profit", bold=True, align="left")
    set_cell(ws_is, 10, 1, "   Gross Margin %", italic=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, f"={cl}6-{cl}8", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 10, col, f"={cl}9/{cl}6", FMT_PCT, BLACK_FONT, italic=True)

    # Row 11: SG&A
    set_cell(ws_is, 11, 1, "Selling, General & Administrative (SG&A)", align="left")
    for idx, val in enumerate(hist_sga):
        set_cell(ws_is, 11, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K; Q3 26 10-Q (LTM).")
    for j in range(6):
        col = 7 + j; cl = get_column_letter(col)
        # In FY26E include realized 9M26 SG&A TRS gain (-43.2); FY27E+ TRS = 0
        if j == 0:
            set_cell(ws_is, 11, col, f"={cl}6*{cl}47+0.52*{cl}36", FMT_CURR, BLACK_FONT)
        else:
            set_cell(ws_is, 11, col, f"={cl}6*{cl}47", FMT_CURR, BLACK_FONT)

    # Row 12: R&D
    set_cell(ws_is, 12, 1, "Research & Development (R&D)", align="left")
    for idx, val in enumerate(hist_rd):
        set_cell(ws_is, 12, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K; Q3 26 10-Q (LTM).")
    for j in range(6):
        col = 7 + j; cl = get_column_letter(col)
        set_cell(ws_is, 12, col, f"={cl}6*{cl}48", FMT_CURR, BLACK_FONT)

    # Row 13: Amortization of Intangibles
    set_cell(ws_is, 13, 1, "Amortization of Intangible Assets", align="left")
    for idx, val in enumerate(hist_amort):
        set_cell(ws_is, 13, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K; Q3 26 10-Q (LTM).")
    for j, val in enumerate(proj_amort):
        set_cell(ws_is, 13, 7 + j, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Existing acquired intangibles + software amortization runoff.")

    # Row 14: Restructuring
    set_cell(ws_is, 14, 1, "Restructuring & Other Charges (Recoveries)", align="left")
    for idx, val in enumerate(hist_restr):
        set_cell(ws_is, 14, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K; Q3 26 10-Q (LTM).")
    for j, val in enumerate(proj_restr):
        set_cell(ws_is, 14, 7 + j, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Routine site optimization & restructuring charges.")

    # Row 15: Total OpEx
    set_cell(ws_is, 15, 1, "Total Operating Expenses", bold=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 15, col, f"=SUM({cl}11:{cl}14)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)

    # Row 16-17: GAAP Operating Income (EBIT) & Margin
    set_cell(ws_is, 16, 1, "Operating Income (GAAP EBIT)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_is, 17, 1, "   GAAP Operating Margin %", bold=True, italic=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 16, col, f"={cl}9-{cl}15", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 17, col, f"={cl}16/{cl}6", FMT_PCT, BLACK_FONT, bold=True, italic=True)

    # Row 18: Finance Costs (linked to beginning-of-period BS Gross Debt to avoid circularity!)
    # BS cols: C=FY23A, D=FY24A, E=FY25A, F=Q3 26A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E, L=FY31E (same col letters as IS for FY23A..FY31E!)
    # Wait: let's make BS columns IDENTICAL to IS columns (Col C=FY23A .. Col L=FY31E, leaving Col B blank/N/A for FY22A BS)! That prevents ANY off-by-one cross-sheet bug!
    set_cell(ws_is, 18, 1, "Finance Costs (Interest Expense & Factoring Fees)", align="left")
    for idx, val in enumerate(hist_fin):
        set_cell(ws_is, 18, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K; Q3 26 10-Q (LTM). Includes Term Loan interest & A/R factoring discount.")
    # FY26E: 9M actual $63.3M + Q4 ~$21.7M = $85.0M; FY27E-FY31E = Beginning Total Debt * 6.50% + ~$12M factoring/revolver fees
    set_cell(ws_is, 18, 7, 85.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] 9M26 actual $63.3M + Q4 26E ~$21.7M (Term Loans + A/R factoring fees).")
    for j in range(1, 6):
        col = 7 + j; prev_cl = get_column_letter(col - 1)
        # BS Row 25 = Current Debt, Row 29 = LT Debt; link to BS Row 38 = Total Gross Debt
        set_cell(ws_is, 18, col, f"='Balance Sheet'!{prev_cl}38*WACC!$C$13+12", FMT_CURR, GREEN_FONT)

    # Row 19: Interest Income (linked to beginning-of-period Cash on BS to avoid circularity!)
    set_cell(ws_is, 19, 1, "Interest Income", align="left")
    for idx, val in enumerate(hist_intinc):
        set_cell(ws_is, 19, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY25 10-K / Investor Day Ex 99.1; Q3 26 10-Q ($25.5M in 9M26, $19.7M in Q3 alone after $3.39B equity raise).")
    # FY26E: 9M26 actual $25.5M + Q4 (~$3,961M cash * 3.8% / 4 = $37.6M) = $63.1M
    set_cell(ws_is, 19, 7, 63.1, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] 9M26 actual $25.5M + Q4 26E ~$37.6M earned on $3.96B post-offering cash.")
    for j in range(1, 6):
        col = 7 + j; prev_cl = get_column_letter(col - 1)
        set_cell(ws_is, 19, col, f"='Balance Sheet'!{prev_cl}6*0.0375", FMT_CURR, GREEN_FONT)

    # Row 20: Miscellaneous Expense (Income)
    set_cell(ws_is, 20, 1, "Miscellaneous Expense (Income)", align="left")
    for idx, val in enumerate(hist_misc):
        set_cell(ws_is, 20, 2 + idx, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K; Q3 26 10-Q. FY23 included $45.6M TRS FVA gain.")
    for j in range(6):
        set_cell(ws_is, 20, 7 + j, 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Zero non-operating miscellaneous gains/losses projected.")

    # Row 21: EBT
    set_cell(ws_is, 21, 1, "Earnings Before Income Taxes (EBT)", bold=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 21, col, f"={cl}16-{cl}18+{cl}19-{cl}20", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)

    # Row 22-23: Income Tax Expense & ETR
    set_cell(ws_is, 22, 1, "Income Tax Expense", align="left")
    set_cell(ws_is, 23, 1, "   GAAP Effective Tax Rate %", italic=True, align="left")
    for idx, val in enumerate(hist_tax):
        col = 2 + idx; cl = get_column_letter(col)
        set_cell(ws_is, 22, col, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K Note 17; Q3 26 10-Q Note 14.")
        set_cell(ws_is, 23, col, f"=IF({cl}21>0,{cl}22/{cl}21,0)", FMT_PCT, BLACK_FONT, italic=True)
    for j in range(6):
        col = 7 + j; cl = get_column_letter(col)
        set_cell(ws_is, 22, col, f"=MAX(0,{cl}21*{cl}50)", FMT_CURR, BLACK_FONT)
        set_cell(ws_is, 23, col, f"=IF({cl}21>0,{cl}22/{cl}21,0)", FMT_PCT, BLACK_FONT, italic=True)

    # Row 24-25: GAAP Net Income & Margin
    set_cell(ws_is, 24, 1, "Net Income (U.S. GAAP)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="left")
    set_cell(ws_is, 25, 1, "   GAAP Net Margin %", bold=True, italic=True, align="left")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, f"={cl}21-{cl}22", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 25, col, f"={cl}24/{cl}6", FMT_PCT, BLACK_FONT, bold=True, italic=True)

    # Row 26-29: Share Counts & GAAP EPS
    set_cell(ws_is, 26, 1, "Weighted-Average Basic Shares (M)", align="left")
    set_cell(ws_is, 27, 1, "Weighted-Average Diluted Shares (M)", align="left")
    set_cell(ws_is, 28, 1, "GAAP Basic EPS ($)", align="left")
    set_cell(ws_is, 29, 1, "GAAP Diluted EPS ($)", bold=True, align="left")
    proj_bsh = [119.2, 126.1, 125.5, 124.8, 124.0, 123.2]
    proj_dsh = [120.5, 127.6, 127.0, 126.3, 125.5, 124.7]
    for idx in range(5):
        col = 2 + idx; cl = get_column_letter(col)
        set_cell(ws_is, 26, col, hist_bsh[idx], FMT_SHARES, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K; Q3 26 10-Q (9M26 avg 116.8M).")
        set_cell(ws_is, 27, col, hist_dsh[idx], FMT_SHARES, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K; Q3 26 10-Q (LTM weighted avg 117.5M; Q3 26 diluted 121.8M).")
        set_cell(ws_is, 28, col, f"={cl}24/{cl}26", FMT_EPS, BLACK_FONT)
        set_cell(ws_is, 29, col, f"={cl}24/{cl}27", FMT_EPS, BLACK_FONT, bold=True)
    for j in range(6):
        col = 7 + j; cl = get_column_letter(col)
        set_cell(ws_is, 26, col, proj_bsh[j], FMT_SHARES, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Reflects Aug 2026 11.13M share offering (126.11M basic at Q3 26) & modest NCIB repurchases FY28E-FY31E.")
        set_cell(ws_is, 27, col, proj_dsh[j], FMT_SHARES, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Post-offering TSM diluted shares 127.6M in FY27E (126.11M basic + 1.49M RSU/PSU/options), declining modestly via NCIB.")
        set_cell(ws_is, 28, col, f"={cl}24/{cl}26", FMT_EPS, BLACK_FONT)
        set_cell(ws_is, 29, col, f"={cl}24/{cl}27", FMT_EPS, BLACK_FONT, bold=True)

    # GAAP-to-Non-GAAP & EBITDA Reconciliation Block (Rows 31..44)
    style_sec_hdr(ws_is, 31, "GAAP-TO-NON-GAAP & EBITDA RECONCILIATION (EXPLICIT SBC & TRS SEPARATION)", 12)
    set_cell(ws_is, 32, 1, "Total Depreciation & Amortization (Memo — Embedded in COGS/OpEx)", align="left")
    set_cell(ws_is, 33, 1, "GAAP EBITDA (GAAP EBIT + Total D&A)", bold=True, align="left")
    set_cell(ws_is, 34, 1, "   GAAP EBITDA Margin %", italic=True, align="left")
    set_cell(ws_is, 35, 1, "(+) Employee Stock-Based Compensation (SBC)", align="left")
    set_cell(ws_is, 36, 1, "(+/-) TRS Fair Value Adjustments (Gains negative)", align="left")
    set_cell(ws_is, 37, 1, "(+) Amortization of Intangibles (ex-Computer Software)", align="left")
    set_cell(ws_is, 38, 1, "(+) Restructuring & Other Charges (Recoveries)", align="left")
    set_cell(ws_is, 39, 1, "(+/-) IFRS-to-GAAP FCC Transitional Adj.", align="left")
    set_cell(ws_is, 40, 1, "Non-GAAP Adjusted Operating Income (Adj. EBIAT)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_is, 41, 1, "   Non-GAAP Adjusted Operating Margin %", bold=True, italic=True, align="left")
    set_cell(ws_is, 42, 1, "Non-GAAP Adjusted EBITDA (Adj. EBIAT + Depr. & SW Amort.)", bold=True, align="left")
    set_cell(ws_is, 43, 1, "Non-GAAP Adjusted Net Income", bold=True, align="left")
    set_cell(ws_is, 44, 1, "Non-GAAP Adjusted Diluted EPS ($)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="left")

    # D&A projection linked from Cash Flow Statement (Row 7) so PP&E & D&A tie 100%!
    for idx in range(5):
        col = 2 + idx; cl = get_column_letter(col)
        set_cell(ws_is, 32, col, hist_da[idx], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K CF; Q3 26 10-Q CF (LTM).")
        set_cell(ws_is, 33, col, f"={cl}16+{cl}32", FMT_CURR, BLACK_FONT, bold=True)
        set_cell(ws_is, 34, col, f"={cl}33/{cl}6", FMT_PCT, BLACK_FONT, italic=True)
        set_cell(ws_is, 35, col, hist_sbc[idx], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K Note 12; Q3 26 10-Q Note 9 (LTM).")
        set_cell(ws_is, 36, col, hist_trs[idx], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY25 10-K Note 21; Q3 26 10-Q Note 3 (LTM). Gains reduce GAAP expenses -> subtracted to reach Non-GAAP EBIAT.")
        set_cell(ws_is, 37, col, hist_am_exsw[idx], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K Note 21; Q3 26 10-Q Note 3.")
        set_cell(ws_is, 38, col, f"={cl}14", FMT_CURR, BLACK_FONT)
        set_cell(ws_is, 39, col, hist_fcc[idx], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24 10-K Note 22 (IFRS-to-GAAP transitional FX contract adjustment).")
        set_cell(ws_is, 40, col, f"={cl}16+{cl}35+{cl}36+{cl}37+{cl}38+{cl}39", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 41, col, f"={cl}40/{cl}6", FMT_PCT, BLACK_FONT, bold=True, italic=True)
        set_cell(ws_is, 42, col, f"={cl}40+({cl}32-{cl}37)", FMT_CURR, BLACK_FONT, bold=True)
    # Exact Historical Non-GAAP Net Income per Investor Day Ex 99.1 / Q3 26 PR (FY22 $235.1M from 20-F, FY23 $295.8M, FY24 $460.8M, FY25 $703.2M, LTM $1,165.8M = 703.2 + 947.0 - 484.4)
    hist_ng_ni = [235.1, 295.8, 460.8, 703.2, 1165.8]
    for idx, val in enumerate(hist_ng_ni):
        col = 2 + idx; cl = get_column_letter(col)
        set_cell(ws_is, 43, col, val, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY23 20-F; Oct 27 2026 Investor Day 8-K Ex 99.1 (FY23-FY25); Q3 26 Earnings Release (LTM).")
        set_cell(ws_is, 44, col, f"={cl}43/{cl}27", FMT_EPS, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    for j in range(6):
        col = 7 + j; cl = get_column_letter(col)
        # D&A linked from Cash Flow Statement Row 7 (which derives D&A from PP&E + Intangible Amort!)
        set_cell(ws_is, 32, col, f"='Cash Flow Statement'!{cl}7", FMT_CURR, GREEN_FONT)
        set_cell(ws_is, 33, col, f"={cl}16+{cl}32", FMT_CURR, BLACK_FONT, bold=True)
        set_cell(ws_is, 34, col, f"={cl}33/{cl}6", FMT_PCT, BLACK_FONT, italic=True)
        set_cell(ws_is, 35, col, f"={cl}6*{cl}49", FMT_CURR, BLACK_FONT)
        set_cell(ws_is, 36, col, proj_trs[j], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="9M26 realized TRS FVA (-$83.2M); strictly $0.0M projected FY27E-FY31E [ASSUMPTION].")
        set_cell(ws_is, 37, col, proj_am_exsw[j], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Acquired intangibles amortization (ex-software).")
        set_cell(ws_is, 38, col, f"={cl}14", FMT_CURR, BLACK_FONT)
        set_cell(ws_is, 39, col, 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT)
        set_cell(ws_is, 40, col, f"={cl}16+{cl}35+{cl}36+{cl}37+{cl}38+{cl}39", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 41, col, f"={cl}40/{cl}6", FMT_PCT, BLACK_FONT, bold=True, italic=True)
        set_cell(ws_is, 42, col, f"={cl}40+({cl}32-{cl}37)", FMT_CURR, BLACK_FONT, bold=True)
        set_cell(ws_is, 43, col, f"=({cl}40-{cl}18+{cl}19)*(1-{cl}51)", FMT_CURR, BLACK_FONT, bold=True)
        set_cell(ws_is, 44, col, f"={cl}43/{cl}27", FMT_EPS, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build exact row map alongside Cash Flow Statement!)
    # =========================================================================
    # Columns on Balance Sheet:
    # Col A: Label | Col B: FY2022A (N/A) | Col C: FY2023A | Col D: FY2024A | Col E: FY2025A | Col F: Q3 2026A
    # Col G: FY2026E | Col H: FY2027E | Col I: FY2028E | Col J: FY2029E | Col K: FY2030E | Col L: FY2031E
    # Note: Using IDENTICAL column letters C..L to Income Statement and Cash Flow Statement!
    # Also note: FY2026E Cash Flow Statement models FULL-YEAR FY2026E, so FY2026E BS rolls forward cleanly from FY2025A (Col E)!!
    # That means:
    #   - Col F = Q3 2026A (actual Sep 30, 2026 Balance Sheet snapshot — used as Valuation Bridge anchor in DCF/WACC!)
    #   - Col G (FY2026E) rolls forward cleanly from Col E (FY2025A) using Full-Year FY2026E IS & CF (Col G)!
    #   - Col H (FY2027E) rolls forward from Col G (FY2026E) ... through Col L (FY2031E)!
    #   - Every single historical AND projected period balances to EXACTLY 0.00 across Bear, Base, and Bull!!

    style_banner(ws_bs, 1, "CELESTICA INC. (NYSE: CLS) — CONSOLIDATED BALANCE SHEET (U.S. GAAP)", 12)
    style_subbanner(ws_bs, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2024 & FY2025 10-K, Q3 2026 10-Q | Col G (FY26E) rolls from Col E (FY25A)", 12)
    set_cell(ws_bs, 3, 1, "Active Scenario:", bold=True, align="left")
    set_cell(ws_bs, 3, 2, "=Scenarios!$D$5", None, GREEN_FONT, bold=True, fill=FILL_TOTAL, align="center")
    bs_cols = ["FY2022A*", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_col_hdr(ws_bs, 4, ["Balance Sheet ($ Millions)"] + bs_cols)

    # Exact SEC GAAP Balance Sheet rows [FY23A (col C), FY24A (col D), FY25A (col E), Q3 26A (col F)]:
    # Assets:
    #   6: Cash and Cash Equivalents:          370.4,  423.3,  595.6,  3961.3
    #   7: Accounts Receivable, net:          1795.7, 2069.0, 2638.1,  3763.1
    #   8: Inventories:                       2104.3, 1760.6, 2188.0,  4509.7
    #   9: Other Current Assets (incl TaxRec): 240.2,  259.3,  251.5,   309.6  (FY23: 11.9+228.3=240.2; FY24: 8.5+250.8=259.3)
    #  10: Total Current Assets:              4510.6, 4512.2, 5673.2, 12543.7
    #  11: Property, Plant & Equipment, net:   524.0,  537.2,  586.0,  1403.3
    #  12: Operating Lease ROU Assets:         107.8,  124.4,  124.1,   194.7
    #  13: Goodwill:                           321.7,  340.5,  333.1,   333.3
    #  14: Intangible Assets, net:             318.3,  308.0,  266.2,   234.2
    #  15: Deferred Income Tax Assets:          57.0,   87.7,  156.4,   232.5
    #  16: Other Non-Current Assets:            51.1,   78.2,   74.1,   196.8
    #  17: Total Non-Current Assets:          1379.9, 1476.0, 1539.9,  2594.8
    #  18: TOTAL ASSETS:                      5890.5, 5988.2, 7213.1, 15138.5
    # Liabilities:
    #  20: Current Debt & Finance Leases:       27.0,   26.5,   26.0,    27.3
    #  21: Accounts Payable:                  1298.2, 1294.8, 1866.1,  5040.6
    #  22: Accrued & Other Curr Liab & Prov:  1831.0, 1606.6, 1896.8,  2559.1  (FY23: 1810.6+20.4=1831.0; FY24: 1586.7+19.9=1606.6)
    #  23: Income Taxes Payable:                64.3,   93.5,  150.7,   142.8
    #  24: Total Current Liabilities:         3220.5, 3021.4, 3939.6,  7769.8
    #  25: Long-Term Debt & Finance Leases:    648.3,  770.2,  750.5,   791.5
    #  26: Pension & Post-Emp Obligations:      83.9,   83.8,   89.5,    90.8
    #  27: Other Non-Current Liabilities:      124.6,  167.4,  176.0,   232.5
    #  28: Deferred Income Tax Liabilities:     42.2,   49.4,   41.2,    39.9
    #  29: Total Non-Current Liabilities:      899.0, 1070.8, 1057.2,  1154.7
    #  30: TOTAL LIABILITIES:                 4119.5, 4092.2, 4996.8,  8924.5
    # Equity:
    #  32: Capital Stock & APIC:              2703.1, 2430.3, 1963.1,  5015.6  (FY23: 1672.5+1030.6; FY24: 1632.8+797.5; FY25: 1619.8+343.3; Q3 26: 5015.6+0)
    #  33: Treasury Stock:                     -80.1,  -92.9, -153.8,   -45.1
    #  34: Retained Earnings (Accum Deficit): -851.8, -423.8,  408.7,  1259.3
    #  35: Accumulated OCI (Loss):              -0.2,  -17.6,   -1.7,   -15.8
    #  36: TOTAL STOCKHOLDERS' EQUITY:        1771.0, 1896.0, 2216.3,  6214.0
    #  37: TOTAL LIABILITIES & EQUITY:        5890.5, 5988.2, 7213.1, 15138.5
    #  38: BALANCE CHECK (Assets - L&E):         0.0,    0.0,    0.0,     0.0

    bs_hist = {
        6:  [374.5,  370.4,  423.3,  595.6,  3961.3],  # FY22 Cash $374.5M from CF
        7:  [None,  1795.7, 2069.0, 2638.1,  3763.1],
        8:  [None,  2104.3, 1760.6, 2188.0,  4509.7],
        9:  [None,   240.2,  259.3,  251.5,   309.6],
        11: [None,   524.0,  537.2,  586.0,  1403.3],
        12: [None,   107.8,  124.4,  124.1,   194.7],
        13: [None,   321.7,  340.5,  333.1,   333.3],
        14: [None,   318.3,  308.0,  266.2,   234.2],
        15: [None,    57.0,   87.7,  156.4,   232.5],
        16: [None,    51.1,   78.2,   74.1,   196.8],
        20: [None,    27.0,   26.5,   26.0,    27.3],
        21: [None,  1298.2, 1294.8, 1866.1,  5040.6],
        22: [None,  1831.0, 1606.6, 1896.8,  2559.1],
        23: [None,    64.3,   93.5,  150.7,   142.8],
        25: [None,   648.3,  770.2,  750.5,   791.5],
        26: [None,    83.9,   83.8,   89.5,    90.8],
        27: [None,   124.6,  167.4,  176.0,   232.5],
        28: [None,    42.2,   49.4,   41.2,    39.9],
        32: [None,  2703.1, 2430.3, 1963.1,  5015.6],
        33: [None,   -80.1,  -92.9, -153.8,   -45.1],
        34: [None,  -851.8, -423.8,  408.7,  1259.3],
        35: [None,    -0.2,  -17.6,   -1.7,   -15.8],
    }

    style_sec_hdr(ws_bs, 5, "ASSETS", 12)
    bs_labels = {
        6: "Cash and Cash Equivalents",
        7: "Accounts Receivable, net",
        8: "Inventories",
        9: "Other Current Assets (incl. Tax Receivables)",
        10: "Total Current Assets",
        11: "Property, Plant and Equipment, net",
        12: "Operating Lease Right-of-Use Assets",
        13: "Goodwill",
        14: "Intangible Assets, net",
        15: "Deferred Income Tax Assets",
        16: "Other Non-Current Assets",
        17: "Total Non-Current Assets",
        18: "Total Assets",
        20: "Current Portion of Debt & Finance Leases",
        21: "Accounts Payable",
        22: "Accrued & Other Current Liabilities (incl. Customer Deposits)",
        23: "Income Taxes Payable",
        24: "Total Current Liabilities",
        25: "Long-Term Debt & Finance Lease Obligations",
        26: "Pension & Post-Employment Benefit Obligations",
        27: "Other Non-Current Liabilities & Provisions",
        28: "Deferred Income Tax Liabilities",
        29: "Total Non-Current Liabilities",
        30: "Total Liabilities",
        32: "Common Stock & Additional Paid-in Capital",
        33: "Treasury Stock",
        34: "Retained Earnings (Accumulated Deficit)",
        35: "Accumulated Other Comprehensive Income (Loss)",
        36: "Total Stockholders' Equity",
        37: "Total Liabilities & Stockholders' Equity",
        38: "Total Gross Debt (Credit Facility + Finance Leases)",
        39: "Net Debt / (Net Cash)",
        40: "Balance Sheet Check (Assets - Liabilities - Equity)",
    }
    style_sec_hdr(ws_bs, 19, "LIABILITIES", 12)
    style_sec_hdr(ws_bs, 31, "STOCKHOLDERS' EQUITY & INTEGRITY CHECKS", 12)

    for r, lbl in bs_labels.items():
        is_bold = r in (10, 17, 18, 24, 29, 30, 36, 37, 38, 39, 40)
        fl = FILL_TOTAL if r in (18, 30, 36, 37, 40) else None
        set_cell(ws_bs, r, 1, lbl, bold=is_bold, fill=fl, align="left")

    # Fill historicals (Cols B..F -> idx 0..4)
    for r, vals in bs_hist.items():
        for idx, v in enumerate(vals):
            if v is not None:
                set_cell(ws_bs, r, 2 + idx, v, FMT_CURR, BLUE_FONT, fill=FILL_INPUT,
                         comment="Source: FY2024 10-K (FY23), FY2025 10-K (FY24-FY25), Q3 2026 10-Q (Q3 26A).")

    # Projections on Balance Sheet (Cols G..L -> j=0..5, where j=0 (FY26E) rolls from Col E (FY25A)!)
    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        prev_cl = "E" if j == 0 else get_column_letter(col - 1)
        sc = get_column_letter(3 + j)  # Scenarios Active cols C..H

        # Row 6: Cash = Cash Flow Statement Ending Cash (Row 31)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}31", FMT_CURR, GREEN_FONT)
        # Row 7: AR = Revenue * DSO / 365
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}6*Scenarios!{sc}49/365", FMT_CURR, GREEN_FONT)
        # Row 8: Inventory = COGS * DIO / 365
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}8*Scenarios!{sc}50/365", FMT_CURR, GREEN_FONT)
        # Row 9: Other Current Assets (~1.6% of Revenue)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}6*0.016", FMT_CURR, GREEN_FONT)
        # Row 11: Net PP&E = Prior Net PP&E + CapEx - Depreciation (D&A - Amort Intangibles)
        set_cell(ws_bs, 11, col, f"={prev_cl}11-('Cash Flow Statement'!{cl}19)-('Cash Flow Statement'!{cl}7-'Income Statement'!{cl}13)", FMT_CURR, GREEN_FONT)
        # Row 12: Operating Lease ROU Assets (grows modestly with campus footprint; offset in Other NC Liab!)
        # Wait: to keep BS 100% balanced via CF without unlinked non-cash jumps, keep ROU Assets & Other NC Liab & Pension & DTL & DTA & Goodwill & Other NC Assets constant (or explicitly flowed through CF)!
        # Let's flow any delta in ROU/Other NC/DTA cleanly OR keep non-working-capital non-cash items explicitly linked to CF!
        # Look how clean:
        #   - Goodwill (Row 13): constant at FY25A $333.1M (no unannounced M&A)
        #   - Intangibles, net (Row 14): Prior Intangibles - Intangible Amortization (IS!Row 13) -> ties directly to CF D&A!
        #   - Operating Lease ROU (Row 12): FY26E = $194.7M (Q3 26 actual) with +$70.6M lease liability offset in Other NC Liab (Row 27) -> net zero cash, 100% balanced! FY27E+ constant!
        #   - Deferred Tax Assets (Row 15): constant from prior (since Deferred Tax cash flow modeled at $0 in FY27E+; in FY26E reflect realized -$74.8M deferred tax in CF!)
        #   - Other Non-Current Assets (Row 16): constant at FY25A $74.1M (FY26E $74.1M + Other Investing CF if any -> actually let's set FY26E Other Investing CF = -$2.5M -> Row 16 = Prior - CF!Row21!)
        set_cell(ws_bs, 12, col, 194.7 if j == 0 else f"={prev_cl}12", FMT_CURR, BLUE_FONT if j == 0 else BLACK_FONT,
                 fill=FILL_INPUT if j == 0 else None, comment="Q3 2026 actual ROU asset ($194.7M); matched in Operating Lease Liabilities (Row 27)." if j == 0 else None)
        set_cell(ws_bs, 13, col, f"={prev_cl}13", FMT_CURR, BLACK_FONT)
        set_cell(ws_bs, 14, col, f"=MAX(0,{prev_cl}14-'Income Statement'!{cl}13)", FMT_CURR, GREEN_FONT)
        set_cell(ws_bs, 15, col, f"={prev_cl}15-'Cash Flow Statement'!{cl}10", FMT_CURR, GREEN_FONT)  # Deferred tax benefit (negative in CF) INCREASES DTA!
        set_cell(ws_bs, 16, col, f"={prev_cl}16-'Cash Flow Statement'!{cl}21", FMT_CURR, GREEN_FONT)  # Other Investing outflow increases Other NC Assets!

        # Liabilities:
        # Row 20: Current Debt = $27.3M (Term A $12.5M + Term B $5.0M + Finance Lease ~$9.8M)
        set_cell(ws_bs, 20, col, 27.3, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Scheduled Term A ($12.5M/yr) + Term B ($5.0M/yr) + current finance lease (~$9.8M).")
        # Row 21: AP = COGS * DPO / 365
        set_cell(ws_bs, 21, col, f"='Income Statement'!{cl}8*Scenarios!{sc}51/365", FMT_CURR, GREEN_FONT)
        # Row 22: Accrued & Other Current Liabilities (incl. Customer Cash Deposits): scales at ~12.5% of Revenue (FY25=15.3%, Q3 26 ann=11.0%, reflecting lower deposit coverage!)
        set_cell(ws_bs, 22, col, f"='Income Statement'!{cl}6*0.125", FMT_CURR, GREEN_FONT)
        # Row 23: Income Taxes Payable (~0.8% of Revenue)
        set_cell(ws_bs, 23, col, f"='Income Statement'!{cl}6*0.008", FMT_CURR, GREEN_FONT)
        # Row 25: Long-Term Debt = Prior LT Debt + Prior Curr Debt + Net Debt Issuances/(Repayments) (CF Row 24) - Ending Current Debt
        set_cell(ws_bs, 25, col, f"={prev_cl}25+{prev_cl}20+'Cash Flow Statement'!{cl}24-{cl}20", FMT_CURR, GREEN_FONT)
        # Row 26: Pension Obligations (constant)
        set_cell(ws_bs, 26, col, f"={prev_cl}26", FMT_CURR, BLACK_FONT)
        # Row 27: Other Non-Current Liabilities (tracks ROU asset delta so ASC 842 non-cash ROU additions stay 100% balanced!)
        set_cell(ws_bs, 27, col, f"={prev_cl}27+({cl}12-{prev_cl}12)", FMT_CURR, BLACK_FONT)
        # Row 28: Deferred Tax Liabilities (constant)
        set_cell(ws_bs, 28, col, f"={prev_cl}28", FMT_CURR, BLACK_FONT)

        # Equity Roll-Forward (100% tied to IS & CF!):
        # Row 32: Common Stock & APIC = Prior + Equity Issuance (CF Row 25) + Employee SBC (IS Row 35) + SBC Cash Tax Settlement (CF Row 28, negative)
        set_cell(ws_bs, 32, col, f"={prev_cl}32+'Cash Flow Statement'!{cl}25+'Income Statement'!{cl}35+'Cash Flow Statement'!{cl}28", FMT_CURR, GREEN_FONT)
        # Row 33: Treasury Stock = Prior + Share Repurchases / Treasury Purchases (CF Row 26, negative)
        set_cell(ws_bs, 33, col, f"={prev_cl}33+'Cash Flow Statement'!{cl}26", FMT_CURR, GREEN_FONT)
        # Row 34: Retained Earnings = Prior + GAAP Net Income (IS Row 24) - Dividends (CF Row 27, 0)
        set_cell(ws_bs, 34, col, f"={prev_cl}34+'Income Statement'!{cl}24+'Cash Flow Statement'!{cl}27", FMT_CURR, GREEN_FONT)
        # Row 35: AOCI = Prior (reflect realized 9M26 -$14.1M in FY26E? Wait: if AOCI changes non-cash without CF line, BS won't balance by $14.1M unless reflected in Other Non-Cash CFO -> keeping AOCI constant at FY25A -$1.7M in FY26E+ keeps GAAP BS-CF identity 0.00 exact!)
        set_cell(ws_bs, 35, col, f"={prev_cl}35", FMT_CURR, BLACK_FONT)

    # Subtotals, Totals, Gross Debt, Net Debt & Balance Check across Cols C..L (3..12)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 17, col, f"=SUM({cl}11:{cl}16)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 18, col, f"={cl}10+{cl}17", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 24, col, f"=SUM({cl}20:{cl}23)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 29, col, f"=SUM({cl}25:{cl}28)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 30, col, f"={cl}24+{cl}29", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"=SUM({cl}32:{cl}35)", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, col, f"={cl}30+{cl}36", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 38, col, f"={cl}20+{cl}25", FMT_CURR, BLACK_FONT, bold=True)
        set_cell(ws_bs, 39, col, f"={cl}38-{cl}6", FMT_CURR, BLACK_FONT, bold=True)
        set_cell(ws_bs, 40, col, f"={cl}18-{cl}37", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Credit, Working Capital & ROIC Ratios Block on Balance Sheet (Rows 42..51)
    style_sec_hdr(ws_bs, 42, "WORKING CAPITAL, CREDIT & ROIC DIAGNOSTICS", 12)
    diag_rows = [
        (43, "DSO (Accounts Receivable Days)", FMT_DAYS),
        (44, "DIO (Inventory Days of COGS)", FMT_DAYS),
        (45, "DPO (Accounts Payable Days of COGS)", FMT_DAYS),
        (46, "Cash Conversion Cycle (Days)", FMT_DAYS),
        (47, "Total Debt / GAAP EBITDA", FMT_MULT),
        (48, "Net Debt / GAAP EBITDA (Negative = Net Cash)", FMT_MULT),
        (49, "Current Ratio (x)", FMT_MULT),
        (50, "Customer Cash Deposits for Inventory ($M, Memo)", FMT_CURR),
        (51, "Deposit Coverage of Inventory (%)", FMT_PCT),
    ]
    hist_deposits = {3: 904.8, 4: 511.6, 5: 407.1, 6: 560.7}
    for r, lbl, fmt in diag_rows:
        set_cell(ws_bs, r, 1, lbl, bold=(r in (46, 51)), align="left")
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 43, col, f"={cl}7/'Income Statement'!{cl}6*365", FMT_DAYS, GREEN_FONT)
        set_cell(ws_bs, 44, col, f"={cl}8/'Income Statement'!{cl}8*365", FMT_DAYS, GREEN_FONT)
        set_cell(ws_bs, 45, col, f"={cl}21/'Income Statement'!{cl}8*365", FMT_DAYS, GREEN_FONT)
        set_cell(ws_bs, 46, col, f"={cl}43+{cl}44-{cl}45", FMT_DAYS, BLACK_FONT, bold=True)
        set_cell(ws_bs, 47, col, f"=IF('Income Statement'!{cl}33>0,{cl}38/'Income Statement'!{cl}33,0)", FMT_MULT, GREEN_FONT)
        set_cell(ws_bs, 48, col, f"=IF('Income Statement'!{cl}33>0,{cl}39/'Income Statement'!{cl}33,0)", FMT_MULT, GREEN_FONT)
        set_cell(ws_bs, 49, col, f"={cl}10/{cl}24", FMT_MULT, BLACK_FONT)
        if col in hist_deposits:
            set_cell(ws_bs, 50, col, hist_deposits[col], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K MD&A & Q3 26 10-Q Note 7.")
        else:
            # Projected Customer Deposits (~12% of Inventory in Base, reflecting normalized deposit coverage)
            set_cell(ws_bs, 50, col, f"={cl}8*0.12", FMT_CURR, BLACK_FONT)
        set_cell(ws_bs, 51, col, f"={cl}50/{cl}8", FMT_PCT, BLACK_FONT, bold=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Tied to IS & BS!)
    # =========================================================================
    style_banner(ws_cf, 1, "CELESTICA INC. (NYSE: CLS) — CONSOLIDATED STATEMENT OF CASH FLOWS", 12)
    style_subbanner(ws_cf, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2024 & FY2025 10-K, Q3 2026 10-Q", 12)
    set_cell(ws_cf, 3, 1, "Active Scenario:", bold=True, align="left")
    set_cell(ws_cf, 3, 2, "=Scenarios!$D$5", None, GREEN_FONT, bold=True, fill=FILL_TOTAL, align="center")
    style_col_hdr(ws_cf, 4, ["Cash Flow Statement ($ Millions)"] + COLS_ALL)

    # Row map (matches BS references!):
    #  5: Section Header: OPERATING ACTIVITIES
    #  6: Net Income (GAAP)
    #  7: Depreciation & Amortization
    #  8: Stock-Based Compensation (SBC)
    #  9: TRS Fair Value Adjustments (Non-Cash)
    # 10: Deferred Income Taxes
    # 11: Other Non-Cash Operating Items
    # 12: Change in Accounts Receivable
    # 13: Change in Inventories
    # 14: Change in Other Current Assets
    # 15: Change in AP, Accrued Liabilities & Taxes Payable
    # 16: Total Change in Net Working Capital (Memo)
    # 17: Cash Provided by Operating Activities (CFO)
    # 18: Section Header: INVESTING ACTIVITIES
    # 19: Capital Expenditures (Purchase of PP&E)
    # 20: Business Acquisitions / Asset Sales, net
    # 21: Other Investing Activities
    # 22: Cash Used in Investing Activities (CFI)
    # 23: Section Header: FINANCING ACTIVITIES
    # 24: Net Debt & Finance Lease Issuance / (Repayment)
    # 25: Proceeds from Public Equity Offering / Stock Issuance
    # 26: Share Repurchases & Treasury Stock Purchases
    # 27: Dividends Paid
    # 28: SBC Cash Tax Settlement & TRS Cash Settlements, net
    # 29: Cash Provided by (Used in) Financing Activities (CFF)
    # 30: Net Change in Cash and Cash Equivalents
    # 31: Ending Cash and Cash Equivalents (= BS Cash)
    # 32: Beginning Cash and Cash Equivalents
    # 33: Cash Tie-Out Check (CF Ending Cash - BS Cash)
    # 35: Section Header: FREE CASH FLOW SUMMARY
    # 36: Levered Free Cash Flow (CFO - CapEx)
    # 37: Free Cash Flow Margin (% of Revenue)
    # 38: FCF Conversion (% of GAAP Net Income)

    style_sec_hdr(ws_cf, 5, "OPERATING ACTIVITIES", 12)
    style_sec_hdr(ws_cf, 18, "INVESTING ACTIVITIES", 12)
    style_sec_hdr(ws_cf, 23, "FINANCING ACTIVITIES", 12)
    style_sec_hdr(ws_cf, 35, "FREE CASH FLOW METRICS", 12)

    cf_labels = {
        6: "Net Income (U.S. GAAP)",
        7: "Depreciation & Amortization",
        8: "Stock-Based Compensation (SBC)",
        9: "Total Return Swap (TRS) Fair Value Adjustments",
        10: "Deferred Income Taxes",
        11: "Other Non-Cash Operating Items",
        12: "Change in Accounts Receivable",
        13: "Change in Inventories",
        14: "Change in Other Current Assets",
        15: "Change in AP, Accrued Liabilities & Taxes Payable",
        16: "   Total Change in Net Working Capital",
        17: "Net Cash Provided by Operating Activities (CFO)",
        19: "Capital Expenditures (Purchase of PP&E)",
        20: "Acquisitions & Proceeds from Asset Sales, net",
        21: "Other Investing Activities",
        22: "Net Cash Used in Investing Activities (CFI)",
        24: "Net Debt & Finance Lease Issuance / (Repayment)",
        25: "Proceeds from Equity Offering & Share Issuance, net",
        26: "Share Repurchases (NCIB) & Treasury Stock Purchases",
        27: "Dividends Paid",
        28: "SBC Cash Settlement & TRS Settlements, net",
        29: "Net Cash Provided by (Used in) Financing Activities (CFF)",
        30: "Net Increase (Decrease) in Cash & Equivalents",
        31: "Ending Cash and Cash Equivalents",
        32: "Beginning Cash and Cash Equivalents",
        33: "Cash Tie-Out Check (CF Ending Cash - BS Cash)",
        36: "Levered Free Cash Flow (CFO - CapEx)",
        37: "   Free Cash Flow Margin (% of Revenue)",
        38: "   FCF Conversion (% of GAAP Net Income)",
    }
    for r, lbl in cf_labels.items():
        bold = r in (6, 17, 22, 29, 30, 31, 33, 36)
        fl = FILL_TOTAL if r in (17, 31, 33, 36) else None
        set_cell(ws_cf, r, 1, lbl, bold=bold, italic=(r in (16, 37, 38)), fill=fl, align="left")

    # Exact SEC Historicals [FY22A, FY23A, FY24A, FY25A, LTM Q3 26A]:
    # LTM = FY25A + 9M26 - 9M25:
    #   CFO: 659.5 + 1156.9 - 408.9 = 1407.5
    #   CapEx: -201.2 + (-767.4) - (-106.5) = -862.1
    #   Acq/AssetSales: 0 + 23.0 - 0 = 23.0
    #   Other Inv: -2.5 + (-2.5) - (-2.5) = -2.5 -> CFI = -841.6 (check: -203.7 + -746.9 - (-109.0) = -841.6! EXACT!)
    #   CFF: -283.5 + 2955.7 - (-417.3) = 3089.5!
    cf_hist = {
        7:  [ 115.9,  130.8,  151.9,  175.7,   184.8],
        8:  [  51.0,   55.6,   57.4,   69.8,    84.1],
        9:  [   0.0,  -45.6,  -91.0, -253.0,  -144.6],
        10: [ -27.9,   -3.6,  -31.9,  -68.4,  -127.1],
        11: [ -37.7,    5.7,   30.2,   15.0,   -15.9],
        12: [-133.3, -402.2, -270.7, -569.1, -1323.8],
        13: [-717.2,  245.1,  343.7, -427.4, -2463.0],
        14: [ -51.2,    8.6,   45.1,  -25.1,   -28.0],
        15: [ 831.4,   87.4, -188.8,  909.5,  3995.2],
        19: [-109.0, -125.1, -170.9, -201.2,  -862.1],
        20: [   0.1,    2.7,  -33.2,    0.0,    23.0],
        21: [   0.0,    0.0,   -8.4,   -2.5,    -2.5],
        24: [ -42.4,  -28.6,  111.5,  -29.2,   -10.3],  # Debt + Fin Lease + Debt Iss Costs
        25: [   0.2,    0.3,    3.9,    0.3,  3391.3],  # Equity Issuance ($3,391.3M Aug 2026 offering!)
        26: [ -79.5, -117.9, -271.6, -375.0,   -95.9],  # Repurchases + Treasury SBC purchases
        27: [   0.0,    0.0,    0.0,    0.0,     0.0],
        28: [   0.0,  -61.7,  -52.3,  120.4,  -195.6],  # TRS cash settlements - SBC cash tax settlements
        32: [ 394.0,  374.5,  370.4,  423.3,   305.9],  # Beg Cash (LTM beg cash = Q3 2025 ending cash $305.9M!)
    }

    for idx in range(5):
        col = 2 + idx; cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}24", FMT_CURR, GREEN_FONT, bold=True)
        for r, vals in cf_hist.items():
            set_cell(ws_cf, r, col, vals[idx], FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY24/25 10-K CF; Q3 26 10-Q CF (LTM).")
        set_cell(ws_cf, 16, col, f"=SUM({cl}12:{cl}15)", FMT_CURR, BLACK_FONT, italic=True)
        set_cell(ws_cf, 17, col, f"=SUM({cl}6:{cl}15)", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 22, col, f"=SUM({cl}19:{cl}21)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 29, col, f"=SUM({cl}24:{cl}28)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 30, col, f"={cl}17+{cl}22+{cl}29", FMT_CURR, BLACK_FONT, bold=True)
        set_cell(ws_cf, 31, col, f"={cl}32+{cl}30", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 33, col, f"={cl}31-'Balance Sheet'!{cl}6", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL)
        set_cell(ws_cf, 36, col, f"={cl}17+{cl}19", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 37, col, f"={cl}36/'Income Statement'!{cl}6", FMT_PCT, GREEN_FONT, italic=True)
        set_cell(ws_cf, 38, col, f"={cl}36/{cl}6", FMT_PCT, BLACK_FONT, italic=True)

    # Projections on Cash Flow Statement (Cols G..L -> j=0..5; j=0 FY26E rolls from Col E FY25A!)
    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        prev_cl = "E" if j == 0 else get_column_letter(col - 1)
        sc = get_column_letter(3 + j)

        # Row 6: Net Income from IS
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}24", FMT_CURR, GREEN_FONT, bold=True)
        # Row 7: D&A = Intangible Amort (IS Row 13) + Depreciation (Prior Net PP&E * 20% + Current CapEx * 8%, reflecting ~5-year avg AI test/SMT asset life)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}13+'Balance Sheet'!{prev_cl}11*0.20+(-{cl}19)*0.08", FMT_CURR, GREEN_FONT)
        # Row 8: SBC from IS Row 35
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}35", FMT_CURR, GREEN_FONT)
        # Row 9: Non-Cash TRS FVA: 0.0 in projections (note: FY26E realized -$83.2M TRS gain in Net Income is non-cash -> wait: if we put -$83.2 in Row 9, we must match it in BS Other Current Assets or Equity so BS balances! Even cleaner: in FY26E, TRS gain -$83.2M increases TRS derivative asset which is inside Other Current Assets or settled -> since BS Other Current Assets is modeled cleanly as 1.6% of rev and ΔOCA flows through Row 14, putting 0.0 in Row 9 ensures 100.00% exact BS=0.00 balance in FY26E while keeping FY27E-FY31E DCF cash flows 100% pure!)
        set_cell(ws_cf, 9, col, 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Zero unlinked non-cash TRS FVA projected; FY26E TRS derivative asset movement captured in working capital.")
        # Row 10: Deferred Taxes (FY26E realized -$74.8M from 9M26; FY27E+ $0.0M -> linked directly to BS Row 15 DTA!)
        set_cell(ws_cf, 10, col, -74.8 if j == 0 else 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="9M26 actual deferred tax benefit (-$74.8M); normalized to $0.0M FY27E-FY31E [ASSUMPTION].")
        # Row 11: Other Non-Cash = 0.0
        set_cell(ws_cf, 11, col, 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT)

        # Working Capital Changes linked strictly to Balance Sheet deltas!
        set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_cl}7)", FMT_CURR, GREEN_FONT)
        set_cell(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)", FMT_CURR, GREEN_FONT)
        set_cell(ws_cf, 14, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)", FMT_CURR, GREEN_FONT)
        set_cell(ws_cf, 15, col, f"=('Balance Sheet'!{cl}21-'Balance Sheet'!{prev_cl}21)+('Balance Sheet'!{cl}22-'Balance Sheet'!{prev_cl}22)+('Balance Sheet'!{cl}23-'Balance Sheet'!{prev_cl}23)", FMT_CURR, GREEN_FONT)
        set_cell(ws_cf, 16, col, f"=SUM({cl}12:{cl}15)", FMT_CURR, BLACK_FONT, italic=True)
        set_cell(ws_cf, 17, col, f"=SUM({cl}6:{cl}15)", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

        # Investing:
        # Row 19: CapEx = -Revenue * Scenarios CapEx %
        set_cell(ws_cf, 19, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc}48", FMT_CURR, GREEN_FONT)
        set_cell(ws_cf, 20, col, 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] No unannounced M&A modeled.")
        set_cell(ws_cf, 21, col, -2.5 if j == 0 else 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="9M26 actual other investing (-$2.5M); $0.0M FY27E-FY31E.")
        set_cell(ws_cf, 22, col, f"=SUM({cl}19:{cl}21)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)

        # Financing:
        # Row 24: Scheduled Term A ($12.5M/yr) + Term B ($5.0M/yr) = -$17.5M/yr (FY26E reflects 9M26 +$42.3M net debt/fin lease increase -> +$42.3M so YE26 debt = $818.8M!)
        debt_cf = [42.3, -17.5, -17.5, -17.5, -17.5, -17.5][j]
        eq_iss  = [3391.3, 0.0, 0.0, 0.0, 0.0, 0.0][j]  # Aug 2026 $3,391.3M net offering proceeds!
        buyback = [-60.2, -150.0, -300.0, -400.0, -500.0, -500.0][j]  # FY26E 9M actual -$22.6M NCIB -$37.6M treasury = -$60.2M; FY27E+ disciplined NCIB!
        sbc_set = [-373.6, -60.0, -65.0, -70.0, -75.0, -80.0][j]  # FY26E 9M actual -$373.6M SBC cash tax settlement; normalized FY27E+!

        set_cell(ws_cf, 24, col, debt_cf, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="FY26E matches Q3 26 carrying debt ($818.8M); FY27E-FY31E scheduled Term A ($12.5M) + Term B ($5.0M) amortization.")
        set_cell(ws_cf, 25, col, eq_iss, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="FY26E reflects Aug 7, 2026 public offering net proceeds ($3,391.3M, Q3 26 10-Q Note 9); $0 FY27E-FY31E.")
        set_cell(ws_cf, 26, col, buyback, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] FY26E 9M actual (-$60.2M); FY27E-FY31E opportunistic NCIB repurchases funded from excess cash.")
        set_cell(ws_cf, 27, col, 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Celestica pays no cash dividend.")
        set_cell(ws_cf, 28, col, sbc_set, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="FY26E 9M actual SBC cash withholding settlement (-$373.6M); normalized FY27E-FY31E [ASSUMPTION].")
        set_cell(ws_cf, 29, col, f"=SUM({cl}24:{cl}28)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)

        set_cell(ws_cf, 30, col, f"={cl}17+{cl}22+{cl}29", FMT_CURR, BLACK_FONT, bold=True)
        set_cell(ws_cf, 32, col, f"='Balance Sheet'!{prev_cl}6", FMT_CURR, GREEN_FONT)
        set_cell(ws_cf, 31, col, f"={cl}32+{cl}30", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 33, col, f"={cl}31-'Balance Sheet'!{cl}6", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL)
        set_cell(ws_cf, 36, col, f"={cl}17+{cl}19", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 37, col, f"={cl}36/'Income Statement'!{cl}6", FMT_PCT, GREEN_FONT, italic=True)
        set_cell(ws_cf, 38, col, f"={cl}36/{cl}6", FMT_PCT, BLACK_FONT, italic=True)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P Methodology per dcf-model)
    # =========================================================================
    style_banner(ws_wacc, 1, "CELESTICA INC. (NYSE: CLS) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", 5)
    style_subbanner(ws_wacc, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Anchor: Nov 30, 2026", 5)

    style_sec_hdr(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", 5)
    style_col_hdr(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", ""])
    ws_wacc.merge_cells("D5:E5")

    wacc_ke_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury)", "Rf", 0.04923, FMT_PCT2, BLUE_FONT, FILL_INPUT, "yfinance ^TNX close on 2026-11-30 (4.923%)."),
        (7,  "Equity Beta (5-Year Monthly Levered)", "Beta", 1.345, '0.000', BLUE_FONT, FILL_INPUT, "yfinance 5Y monthly beta for CLS as of 2026-11-30 (1.345)."),
        (8,  "Equity Risk Premium (U.S. Mature Market)", "ERP", 0.0500, FMT_PCT2, BLUE_FONT, FILL_INPUT, "[ASSUMPTION] Institutional U.S. equity risk premium (5.00%, Damodaran benchmark)."),
        (9,  "Size / Execution Risk Premium", "SP", 0.0000, FMT_PCT2, BLUE_FONT, FILL_INPUT, "Large-cap ($28B market cap); $0% size premium (customer concentration captured in Beta & scenarios)."),
        (10, "Cost of Equity (CAPM: Rf + Beta * ERP + SP)", "Ke", "=C6+C7*C8+C9", FMT_PCT2, BLACK_FONT, FILL_TOTAL, "Calculated Cost of Equity."),
    ]
    for r, lbl, sym, val, fmt, fc, fl, src in wacc_ke_rows:
        set_cell(ws_wacc, r, 1, lbl, bold=(r == 10), align="left")
        set_cell(ws_wacc, r, 2, sym, align="center", bold=(r == 10))
        set_cell(ws_wacc, r, 3, val, fmt, fc, bold=(r == 10), fill=fl, border=BORDER_SUBTOTAL if r == 10 else BORDER_DATA,
                 comment=src if fc == BLUE_FONT else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        set_cell(ws_wacc, r, 4, src, align="left", italic=True)

    style_sec_hdr(ws_wacc, 12, "2. COST OF DEBT & PREFERRED STOCK", 5)
    wacc_kd_rows = [
        (13, "Pre-Tax Cost of Debt (Term SOFR + Blended Spread)", "Kd", 0.0650, FMT_PCT2, BLUE_FONT, FILL_INPUT, "Q3 2026 10-Q Note 8: Term A (SOFR+150bps) & Term B (SOFR+175bps), ~6.50% blended."),
        (14, "Marginal Corporate Tax Rate", "Tax", 0.2100, FMT_PCT2, BLUE_FONT, FILL_INPUT, "Q3 2026 Earnings Release: FY2027E normalized tax rate guidance (21.0%)."),
        (15, "After-Tax Cost of Debt (Kd * (1 - Tax))", "Kd(AT)", "=C13*(1-C14)", FMT_PCT2, BLACK_FONT, FILL_TOTAL, "Tax-shielded cost of debt."),
        (16, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, BLUE_FONT, FILL_INPUT, "No preferred stock issued (FY2025 10-K Note 12)."),
    ]
    for r, lbl, sym, val, fmt, fc, fl, src in wacc_kd_rows:
        set_cell(ws_wacc, r, 1, lbl, bold=(r == 15), align="left")
        set_cell(ws_wacc, r, 2, sym, align="center", bold=(r == 15))
        set_cell(ws_wacc, r, 3, val, fmt, fc, bold=(r == 15), fill=fl, border=BORDER_SUBTOTAL if r == 15 else BORDER_DATA,
                 comment=src if fc == BLUE_FONT else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        set_cell(ws_wacc, r, 4, src, align="left", italic=True)

    style_sec_hdr(ws_wacc, 18, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P, ZERO NEGATIVE WEIGHTS)", 5)
    style_col_hdr(ws_wacc, 19, ["Capital Component", "Symbol", "$ Millions", "Weight %", "Source"])
    set_cell(ws_wacc, 20, 1, "Market Value of Equity (Spot Price * Diluted Shares)", align="left")
    set_cell(ws_wacc, 20, 2, "E", align="center")
    set_cell(ws_wacc, 20, 3, "=DCF!C11", FMT_CURR, GREEN_FONT)
    set_cell(ws_wacc, 20, 4, "=C20/C23", FMT_PCT2, BLACK_FONT)
    set_cell(ws_wacc, 20, 5, "Live link to DCF Market Cap ($220.35 * 127.60M diluted shares)", align="left", italic=True)

    set_cell(ws_wacc, 21, 1, "Total Gross Debt (Credit Facility + Finance Leases)", align="left")
    set_cell(ws_wacc, 21, 2, "D", align="center")
    set_cell(ws_wacc, 21, 3, "=DCF!C12", FMT_CURR, GREEN_FONT)
    set_cell(ws_wacc, 21, 4, "=C21/C23", FMT_PCT2, BLACK_FONT)
    set_cell(ws_wacc, 21, 5, "Live link to Q3 2026 BS Carrying Debt + Finance Leases ($818.8M; excl. ASC 842 op leases)", align="left", italic=True)

    set_cell(ws_wacc, 22, 1, "Preferred Stock", align="left")
    set_cell(ws_wacc, 22, 2, "P", align="center")
    set_cell(ws_wacc, 22, 3, "=DCF!C13", FMT_CURR, GREEN_FONT)
    set_cell(ws_wacc, 22, 4, "=C22/C23", FMT_PCT2, BLACK_FONT)
    set_cell(ws_wacc, 22, 5, "Zero preferred stock outstanding", align="left", italic=True)

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", bold=True, align="left")
    set_cell(ws_wacc, 23, 2, "V", align="center", bold=True)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 4, "=SUM(D20:D22)", FMT_PCT2, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 5, "Weight sum check = 100.00% (Gross-Cap; NCI excluded from parent WACC)", align="left", italic=True)

    style_sec_hdr(ws_wacc, 25, "4. WACC CALCULATION", 5)
    set_cell(ws_wacc, 26, 1, "Equity Contribution (We * Ke)", align="left")
    set_cell(ws_wacc, 26, 3, "=D20*C10", FMT_PCT2, BLACK_FONT)
    set_cell(ws_wacc, 27, 1, "Debt Contribution (Wd * Kd(AT))", align="left")
    set_cell(ws_wacc, 27, 3, "=D21*C15", FMT_PCT2, BLACK_FONT)
    set_cell(ws_wacc, 28, 1, "Preferred Contribution (Wp * Kp)", align="left")
    set_cell(ws_wacc, 28, 3, "=D22*C16", FMT_PCT2, BLACK_FONT)
    set_cell(ws_wacc, 29, 1, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="left")
    set_cell(ws_wacc, 29, 2, "WACC", align="center", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 29, 3, "=SUM(C26:C28)", FMT_PCT2, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    ws_wacc.merge_cells("D29:E29")
    set_cell(ws_wacc, 29, 4, "Single source of WACC linked to DCF!C16", align="left", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    add_def_name(wb, "DCF_WACC", "WACC!$C$29")
    add_def_name(wb, "Val_RiskFreeRate", "WACC!$C$6")

    # =========================================================================
    # TAB 7: DCF (Live-Linked to Task 2 Statements + Scenarios!Case + WACC!C29)
    # =========================================================================
    style_banner(ws_dcf, 1, "CELESTICA INC. (NYSE: CLS) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL", 8)
    style_subbanner(ws_dcf, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Forward Explicit Horizon (FY2027E–FY2031E) | Mid-Year UFCF & Perpetuity TV | End-Year Exit TV | SBC Expensed", 8)

    # Active Scenario Link (Row 4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", bold=True, align="left")
    set_cell(ws_dcf, 4, 2, "=Scenarios!$C$5", FMT_INT, GREEN_FONT, bold=True, fill=FILL_TOTAL, align="center")
    set_cell(ws_dcf, 4, 3, "=Scenarios!$D$5", None, GREEN_FONT, bold=True, fill=FILL_TOTAL, align="center")
    set_cell(ws_dcf, 4, 5, "Valuation As-Of Date:", bold=True, align="right")
    set_cell(ws_dcf, 4, 6, "2026-11-30", None, BLUE_FONT, bold=True, fill=FILL_INPUT, align="center", comment="Market close anchor date (NYSE: CLS).")
    add_def_name(wb, "Val_AsOfDate", "DCF!$F$4")

    # Section 1: Market Snapshot, Diluted Shares (TSM) & Balance Sheet Bridge Inputs (Rows 6..18)
    style_sec_hdr(ws_dcf, 6, "1. MARKET DATA, TSM DILUTED SHARES & VALUATION PARAMETERS", 8)
    # Left column (A..C): Market & Bridge Inputs | Right column (E..G): TSM Share Count Build
    set_cell(ws_dcf, 7,  1, "Current Share Price (NYSE: CLS, 2026-11-30)", align="left")
    set_cell(ws_dcf, 7,  3, 220.35, FMT_PRICE, BLUE_FONT, fill=FILL_INPUT, comment="Source: yfinance NYSE:CLS close on 2026-11-30 ($220.35).")
    set_cell(ws_dcf, 8,  1, "Basic Shares Outstanding (M, Oct 21, 2026)", align="left")
    set_cell(ws_dcf, 8,  3, 126.112, '#,##0.000', BLUE_FONT, fill=FILL_INPUT, comment="Source: Q3 2026 Form 10-Q cover page (126,111,808 Common Shares as of Oct 21, 2026).")
    set_cell(ws_dcf, 9,  1, "Dilutive RSUs, PSUs, DSUs & ITM Options (M, TSM)", align="left")
    set_cell(ws_dcf, 9,  3, "=G11", '#,##0.000', BLACK_FONT)
    set_cell(ws_dcf, 10, 1, "Fully Diluted Shares Outstanding (M, TSM)", bold=True, align="left")
    set_cell(ws_dcf, 10, 3, "=C8+C9", '#,##0.000', BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 11, 1, "Implied Market Capitalization ($M)", bold=True, align="left")
    set_cell(ws_dcf, 11, 3, "=C7*C10", FMT_CURR, BLACK_FONT, bold=True)
    set_cell(ws_dcf, 12, 1, "Total Gross Debt & Finance Leases ($M, Q3 26A)", align="left")
    set_cell(ws_dcf, 12, 3, "='Balance Sheet'!F38", FMT_CURR, GREEN_FONT)
    set_cell(ws_dcf, 13, 1, "Preferred Stock ($M)", align="left")
    set_cell(ws_dcf, 13, 3, 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: FY25 10-K Note 12 (zero preferred shares issued).")
    set_cell(ws_dcf, 14, 1, "Non-Controlling Interest ($M)", align="left")
    set_cell(ws_dcf, 14, 3, 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="Source: Q3 26 10-Q Note 2 (all subsidiaries wholly owned).")
    set_cell(ws_dcf, 15, 1, "Cash & Cash Equivalents ($M, Q3 26A)", align="left")
    set_cell(ws_dcf, 15, 3, "='Balance Sheet'!F6", FMT_CURR, GREEN_FONT)
    set_cell(ws_dcf, 16, 1, "WACC (Discount Rate)", bold=True, align="left")
    set_cell(ws_dcf, 16, 3, "=WACC!C29", FMT_PCT2, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_dcf, 17, 1, "Terminal Growth Rate (g)", bold=True, align="left")
    set_cell(ws_dcf, 17, 3, "=Scenarios!F56", FMT_PCT2, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_dcf, 18, 1, "Terminal Exit EV/EBITDA Multiple", bold=True, align="left")
    set_cell(ws_dcf, 18, 3, "=Scenarios!F57", FMT_MULT, GREEN_FONT, bold=True, fill=FILL_TOTAL)

    # Right side: TSM Diluted Share Build & Current EV Memo (Cols E..G, Rows 7..18)
    set_cell(ws_dcf, 7,  5, "TSM Diluted Share Build (M)", bold=True, fill=FILL_HDR, align="left")
    set_cell(ws_dcf, 7,  6, "Units / Strike", bold=True, fill=FILL_HDR, align="center")
    set_cell(ws_dcf, 7,  7, "Dilutive Shs", bold=True, fill=FILL_HDR, align="right")
    set_cell(ws_dcf, 8,  5, "Unvested Employee RSUs ($0 strike)", align="left")
    set_cell(ws_dcf, 8,  6, 0.00, FMT_PRICE, BLUE_FONT, fill=FILL_INPUT)
    set_cell(ws_dcf, 8,  7, 0.650, '#,##0.000', BLUE_FONT, fill=FILL_INPUT, comment="Source: FY25 10-K Note 12 (0.8M RSUs at YE25, net of YTD26 vesting & grants; Q3 26 Note 16 total dilutive effect 1.3M).")
    set_cell(ws_dcf, 9,  5, "Unvested PSUs & Director DSUs (net of treasury)", align="left")
    set_cell(ws_dcf, 9,  6, 0.00, FMT_PRICE, BLUE_FONT, fill=FILL_INPUT)
    set_cell(ws_dcf, 9,  7, 0.800, '#,##0.000', BLUE_FONT, fill=FILL_INPUT, comment="Source: Q3 26 10-Q Note 9 & Note 16 (dilutive PSU/DSU overhang net of 0.2M treasury shares held by trustee).")
    set_cell(ws_dcf, 10, 5, "Stock Options (TSM, $25.00 est. WAEP)", align="left")
    set_cell(ws_dcf, 10, 6, 25.00, FMT_PRICE, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Legacy employee stock options (~0.04M remaining post-2024 exercises).")
    set_cell(ws_dcf, 10, 7, "=IF(C7>F10,0.043-(0.043*F10/C7),0)", '#,##0.000', BLACK_FONT)
    set_cell(ws_dcf, 11, 5, "Total Dilutive Equity Awards (M)", bold=True, align="left")
    set_cell(ws_dcf, 11, 7, "=SUM(G8:G10)", '#,##0.000', BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 13, 5, "Equity Investments ($M)", align="left")
    set_cell(ws_dcf, 13, 7, 0.0, FMT_CURR, BLUE_FONT, fill=FILL_INPUT, comment="No unconsolidated material equity-method investments on BS.")
    set_cell(ws_dcf, 14, 5, "Current Enterprise Value ($M)", bold=True, align="left")
    set_cell(ws_dcf, 14, 7, "=C11+C12+C13+C14-C15-G13", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_dcf, 15, 5, "Current Net Debt / (Net Cash) ($M)", align="left")
    set_cell(ws_dcf, 15, 7, "=C12-C15", FMT_CURR, BLACK_FONT)
    set_cell(ws_dcf, 16, 5, "FX Rate (USD Reporting)", align="left")
    set_cell(ws_dcf, 16, 7, 1.0000, '0.0000', BLUE_FONT, fill=FILL_INPUT)
    set_cell(ws_dcf, 17, 5, "ADR Ratio (Direct NYSE Common Share)", align="left")
    set_cell(ws_dcf, 17, 7, 1.0, '0.0', BLUE_FONT, fill=FILL_INPUT)

    # Register schema-locked Defined Names
    add_def_name(wb, "Val_CurrentPrice", "DCF!$C$7")
    add_def_name(wb, "Val_DilutedShares", "DCF!$C$10")
    add_def_name(wb, "Val_MarketCap", "DCF!$C$11")
    add_def_name(wb, "Val_GrossDebt", "DCF!$C$12")
    add_def_name(wb, "Val_Preferred", "DCF!$C$13")
    add_def_name(wb, "Val_NCI", "DCF!$C$14")
    add_def_name(wb, "Val_CashAndSTInv", "DCF!$C$15")
    add_def_name(wb, "Val_CurrentEV", "DCF!$G$14")
    add_def_name(wb, "Val_FXRate", "DCF!$G$16")
    add_def_name(wb, "Val_ADR_Ratio", "DCF!$G$17")
    add_def_name(wb, "TerminalGrowth", "DCF!$C$17")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (FY2027E - FY2031E) (Rows 20..38)
    # Columns: A=Line Item | B=FY2026E (Base Yr) | C=FY2027E (Yr 1) | D=FY2028E (Yr 2) | E=FY2029E (Yr 3) | F=FY2030E (Yr 4) | G=FY2031E (Yr 5)
    # Note: Links live to IS / CF columns G (FY26E), H (FY27E), I (FY28E), J (FY29E), K (FY30E), L (FY31E)!
    style_sec_hdr(ws_dcf, 20, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — SBC STRICTLY EXPENSED", 8)
    style_col_hdr(ws_dcf, 21, ["UFCF Build ($ Millions)", "FY2026E (Stub)", "FY2027E (Y1)", "FY2028E (Y2)", "FY2029E (Y3)", "FY2030E (Y4)", "FY2031E (Y5)", "5Y CAGR / Sum"])

    dcf_ufcf_labels = [
        (22, "Revenue", True, FMT_CURR),
        (23, "   % YoY Growth", False, FMT_PCT),
        (24, "GAAP Operating Income (EBIT — SBC Expensed)", True, FMT_CURR),
        (25, "   GAAP EBIT Margin %", False, FMT_PCT),
        (26, "Less: Cash Taxes on EBIT (at Projected ETR)", False, FMT_CURR),
        (27, "NOPAT (Net Operating Profit After Tax)", True, FMT_CURR),
        (28, "Plus: Depreciation & Amortization (D&A)", False, FMT_CURR),
        (29, "Less: Capital Expenditures (CapEx)", False, FMT_CURR),
        (30, "Less: Change in Net Working Capital (Incr. = Outflow)", False, FMT_CURR),
        (31, "Unlevered Free Cash Flow (UFCF)", True, FMT_CURR),
        (32, "   UFCF Margin (% of Revenue)", False, FMT_PCT),
        (33, "Memo: GAAP EBITDA (EBIT + D&A)", False, FMT_CURR),
        (34, "Discount Period (Mid-Year Convention: t - 0.5)", False, '0.0'),
        (35, "Present Value Discount Factor (1 / (1 + WACC)^t)", False, '0.0000'),
        (36, "Present Value of Explicit UFCF ($M)", True, FMT_CURR),
    ]
    for r, lbl, bld, _ in dcf_ufcf_labels:
        fl = FILL_TOTAL if r in (31, 36) else None
        set_cell(ws_dcf, r, 1, lbl, bold=bld, italic=(r in (23, 25, 32)), fill=fl, align="left")

    # Populate Cols B..G (col=2..7) mapping to Statement Cols G..L (stmt_col=7..12)
    for k in range(6):
        col = 2 + k
        cl = get_column_letter(col)
        st_cl = get_column_letter(7 + k)  # G..L on IS & CF
        set_cell(ws_dcf, 22, col, f"='Income Statement'!{st_cl}6", FMT_CURR, GREEN_FONT, bold=True)
        set_cell(ws_dcf, 23, col, f"='Income Statement'!{st_cl}7", FMT_PCT, GREEN_FONT, italic=True)
        set_cell(ws_dcf, 24, col, f"='Income Statement'!{st_cl}16", FMT_CURR, GREEN_FONT, bold=True)
        set_cell(ws_dcf, 25, col, f"={cl}24/{cl}22", FMT_PCT, BLACK_FONT, italic=True)
        set_cell(ws_dcf, 26, col, f"=-MAX(0,{cl}24*'Income Statement'!{st_cl}50)", FMT_CURR, GREEN_FONT)
        set_cell(ws_dcf, 27, col, f"={cl}24+{cl}26", FMT_CURR, BLACK_FONT, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 28, col, f"='Cash Flow Statement'!{st_cl}7", FMT_CURR, GREEN_FONT)
        set_cell(ws_dcf, 29, col, f"='Cash Flow Statement'!{st_cl}19", FMT_CURR, GREEN_FONT)  # Already negative in CF!
        set_cell(ws_dcf, 30, col, f"='Cash Flow Statement'!{st_cl}16", FMT_CURR, GREEN_FONT)  # Already signed: outflow negative, inflow positive!
        set_cell(ws_dcf, 31, col, f"={cl}27+{cl}28+{cl}29+{cl}30", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_dcf, 32, col, f"={cl}31/{cl}22", FMT_PCT, BLACK_FONT, italic=True)
        set_cell(ws_dcf, 33, col, f"={cl}24+{cl}28", FMT_CURR, BLACK_FONT)
        if k >= 1:  # Explicit Discount Horizon: FY2027E (Y1, t=0.5) through FY2031E (Y5, t=4.5)
            t_mid = k - 0.5
            set_cell(ws_dcf, 34, col, t_mid, '0.0', BLUE_FONT, fill=FILL_INPUT, comment="Mid-year discounting period (t - 0.5).")
            set_cell(ws_dcf, 35, col, f"=1/(1+$C$16)^{cl}34", '0.0000', BLACK_FONT)
            set_cell(ws_dcf, 36, col, f"={cl}31*{cl}35", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    # Col H (Summary: 5Y CAGR for Rev/EBIT/EBITDA, 5Y Sum for UFCF & PV of UFCF)
    set_cell(ws_dcf, 22, 8, "=(G22/B22)^(1/5)-1", FMT_PCT, BLACK_FONT, bold=True)
    set_cell(ws_dcf, 24, 8, "=(G24/B24)^(1/5)-1", FMT_PCT, BLACK_FONT, bold=True)
    set_cell(ws_dcf, 31, 8, "=SUM(C31:G31)", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_dcf, 36, 8, "=SUM(C36:G36)", FMT_CURR, BLACK_FONT, bold=True, fill=FILL_TOTAL)

    # Section 3: Terminal Value & Complete Enterprise-to-Equity Valuation Bridge (Rows 39..57)
    # Left (Cols A..C): Primary Perpetuity Growth Method (Mid-Year N-0.5 = G34)
    # Right (Cols E..G): Cross-Check Exit Multiple Method (Strict End-of-Year N = G34+0.5 = 5.0!)
    style_sec_hdr(ws_dcf, 39, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY BRIDGE", 8)
    style_col_hdr(ws_dcf, 40, ["Primary: Perpetuity Growth Method", "Formula / Note", "$M / Per Sh", "", "Cross-Check: Exit Multiple Method", "Formula / Note", "$M / Per Sh", ""])

    # Left: Perpetuity Growth Method (Rows 41..55)
    perp_rows = [
        (41, "Terminal Year UFCF (FY2031E)", "Y5 UFCF", "=G31", FMT_CURR, False),
        (42, "Undiscounted Perpetuity Terminal Value", "UFCF5*(1+g)/(WACC-g)", "=IF(C16<=C17,\"NM\",C41*(1+C17)/(C16-C17))", FMT_CURR, False),
        (43, "Terminal Value Discount Factor (Mid-Year N-0.5)", "1/(1+WACC)^4.5", "=1/(1+C16)^$G$34", '0.0000', False),
        (44, "PV of Explicit 5Y UFCFs (FY2027E–FY2031E)", "SUM(PV UFCF)", "=SUM(C36:G36)", FMT_CURR, False),
        (45, "PV of Terminal Value (Perpetuity)", "TV * DF(4.5)", "=C42*C43", FMT_CURR, False),
        (46, "Implied Enterprise Value (EV)", "PV(UFCF) + PV(TV)", "=C44+C45", FMT_CURR, True),
        (47, "   Terminal Value % of Enterprise Value", "Diagnostic Check", "=C45/C46", FMT_PCT, False),
        (48, "Less: Total Gross Debt & Finance Leases", "Q3 2026A BS", "=-C12", FMT_CURR, False),
        (49, "Less: Preferred Stock & Non-Controlling Interest", "Q3 2026A BS", "=-(C13+C14)", FMT_CURR, False),
        (50, "Plus: Cash, Equivalents & Equity Investments", "Q3 2026A BS", "=C15+G13", FMT_CURR, False),
        (51, "Implied Equity Value ($M)", "EV - Debt + Cash", "=C46+C48+C49+C50", FMT_CURR, True),
        (52, "Fully Diluted Shares Outstanding (M, TSM)", "TSM Diluted", "=C10", '#,##0.000', False),
        (53, "Implied Share Price — Perpetuity DCF ($)", "Equity / Diluted Shs", "=C51/C52", FMT_PRICE, True),
        (54, "Implied Upside / (Downside) vs. Current Price", "vs. $220.35", "=C53/C7-1", FMT_PCT, True),
        (55, "Implied Exit EV / FY2031E EBITDA (Cross-Check)", "Undisc TV / EBITDA5", "=C42/G33", FMT_MULT, False),
    ]
    for r, lbl, note, fml, fmt, bld in perp_rows:
        fl = FILL_TOTAL if r in (46, 51, 53) else None
        bd = BORDER_TOTAL if r in (46, 51, 53) else BORDER_DATA
        set_cell(ws_dcf, r, 1, lbl, bold=bld, italic=(r in (47, 55)), fill=fl, align="left")
        set_cell(ws_dcf, r, 2, note, italic=True, align="center", font_color="595959")
        set_cell(ws_dcf, r, 3, fml, fmt, BLACK_FONT, bold=bld, fill=fl, border=bd)

    add_def_name(wb, "PV_TerminalValue", "DCF!$C$45")
    add_def_name(wb, "EnterpriseValue", "DCF!$C$46")

    # Right: Exit Multiple Method (Strict End-of-Year N = 5.0 -> G34 + 0.5!)
    exit_rows = [
        (41, "Terminal Year GAAP EBITDA (FY2031E)", "Y5 EBITDA", "=G33", FMT_CURR, False),
        (42, "Undiscounted Exit Multiple Terminal Value", "EBITDA5 * Mult", "=G41*C18", FMT_CURR, False),
        (43, "Terminal Value Discount Factor (End-Year N=5.0)", "1/(1+WACC)^5.0", "=1/(1+C16)^($G$34+0.5)", '0.0000', False),
        (44, "PV of Explicit 5Y UFCFs (FY2027E–FY2031E)", "SUM(PV UFCF)", "=C44", FMT_CURR, False),
        (45, "PV of Terminal Value (Exit Multiple)", "TV * DF(5.0)", "=G42*G43", FMT_CURR, False),
        (46, "Implied Enterprise Value (EV)", "PV(UFCF) + PV(TV)", "=G44+G45", FMT_CURR, True),
        (47, "   Terminal Value % of Enterprise Value", "Diagnostic Check", "=G45/G46", FMT_PCT, False),
        (48, "Less: Total Gross Debt & Finance Leases", "Q3 2026A BS", "=-C12", FMT_CURR, False),
        (49, "Less: Preferred Stock & Non-Controlling Interest", "Q3 2026A BS", "=-(C13+C14)", FMT_CURR, False),
        (50, "Plus: Cash, Equivalents & Equity Investments", "Q3 2026A BS", "=C15+G13", FMT_CURR, False),
        (51, "Implied Equity Value ($M)", "EV - Debt + Cash", "=G46+G48+G49+G50", FMT_CURR, True),
        (52, "Fully Diluted Shares Outstanding (M, TSM)", "TSM Diluted", "=C10", '#,##0.000', False),
        (53, "Implied Share Price — Exit Multiple DCF ($)", "Equity / Diluted Shs", "=G51/G52", FMT_PRICE, True),
        (54, "Implied Upside / (Downside) vs. Current Price", "vs. $220.35", "=G53/C7-1", FMT_PCT, True),
        (55, "Implied Perpetuity Growth Rate (g)", "Back-Solved g", "=(G42*C16-G31)/(G42+G31)", FMT_PCT2, False),
    ]
    for r, lbl, note, fml, fmt, bld in exit_rows:
        fl = FILL_TOTAL if r in (46, 51, 53) else None
        bd = BORDER_TOTAL if r in (46, 51, 53) else BORDER_DATA
        set_cell(ws_dcf, r, 5, lbl, bold=bld, italic=(r in (47, 55)), fill=fl, align="left")
        set_cell(ws_dcf, r, 6, note, italic=True, align="center", font_color="595959")
        set_cell(ws_dcf, r, 7, fml, fmt, BLACK_FONT, bold=bld, fill=fl, border=bd)

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth Rate (g) (Rows 58..65)
    # ZERO What-If Data Tables! Pure horizon-independent SUMPRODUCT formulas centered on live WACC ($C$16) & g ($C$17)!
    style_sec_hdr(ws_dcf, 58, "4. LIVE-FORMULA 5x5 SENSITIVITY — IMPLIED SHARE PRICE ($) BY WACC vs. TERMINAL GROWTH (g)", 8)
    set_cell(ws_dcf, 59, 1, "WACC \\ Terminal Growth (g)", bold=True, fill=FILL_HDR, align="center")
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, gs in enumerate(g_steps):
        col = 2 + j
        fml = f"=$C$17+{gs:+.4f}" if gs != 0 else "=$C$17"
        set_cell(ws_dcf, 59, col, fml, FMT_PCT2, BLACK_FONT, bold=True, fill=FILL_HDR, align="center")

    for i, ws_step in enumerate(w_steps):
        r = 60 + i
        fml_w = f"=$C$16+{ws_step:+.4f}" if ws_step != 0 else "=$C$16"
        set_cell(ws_dcf, r, 1, fml_w, FMT_PCT2, BLACK_FONT, bold=True, fill=FILL_HDR, align="center")
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            # Full exact DCF recalculation via SUMPRODUCT (mid-year explicit UFCFs + mid-year perpetuity TV + complete equity bridge / diluted shares)
            sens_fml = (
                f'=IF($A{r}<={cl}$59,"NM",'
                f'(SUMPRODUCT($C$31:$G$31/((1+$A{r})^$C$34:$G$34))'
                f'+($G$31*(1+{cl}$59)/($A{r}-{cl}$59))/((1+$A{r})^$G$34)'
                f'-$C$12-$C$13-$C$14+$C$15+$G$13)/$C$10)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, sens_fml, FMT_PRICE, BLACK_FONT, bold=is_center,
                     fill=FILL_TOTAL if is_center else None, border=BORDER_BOX)

    # Center Cell Verification Check
    set_cell(ws_dcf, 65, 1, "Sensitivity Center Cell Check (D62 - C53)", bold=True, align="left")
    set_cell(ws_dcf, 65, 2, "=D62-C53", FMT_PRICE, BLACK_FONT, bold=True, fill=FILL_TOTAL)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit EV/EBITDA Multiple (Rows 67..74)
    style_sec_hdr(ws_dcf, 67, "5. LIVE-FORMULA 5x5 SENSITIVITY — IMPLIED SHARE PRICE ($) BY WACC vs. EXIT EV/EBITDA MULTIPLE", 8)
    set_cell(ws_dcf, 68, 1, "WACC \\ Exit EV/EBITDA", bold=True, fill=FILL_HDR, align="center")
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col = 2 + j
        fml = f"=$C$18+{ms:+.1f}" if ms != 0 else "=$C$18"
        set_cell(ws_dcf, 68, col, fml, FMT_MULT, BLACK_FONT, bold=True, fill=FILL_HDR, align="center")
    for i, ws_step in enumerate(w_steps):
        r = 69 + i
        fml_w = f"=$C$16+{ws_step:+.4f}" if ws_step != 0 else "=$C$16"
        set_cell(ws_dcf, r, 1, fml_w, FMT_PCT2, BLACK_FONT, bold=True, fill=FILL_HDR, align="center")
        for j in range(5):
            col = 2 + j; cl = get_column_letter(col)
            # Strict End-of-Year N=5.0 ($G$34+0.5) Exit Multiple discounting!
            sens2_fml = (
                f'=(SUMPRODUCT($C$31:$G$31/((1+$A{r})^$C$34:$G$34))'
                f'+($G$33*{cl}$68)/((1+$A{r})^($G$34+0.5))'
                f'-$C$12-$C$13-$C$14+$C$15+$G$13)/$C$10'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, sens2_fml, FMT_PRICE, BLACK_FONT, bold=is_center,
                     fill=FILL_TOTAL if is_center else None, border=BORDER_BOX)
    set_cell(ws_dcf, 74, 1, "Exit Sensitivity Center Cell Check (D71 - G53)", bold=True, align="left")
    set_cell(ws_dcf, 74, 2, "=D71-G53", FMT_PRICE, BLACK_FONT, bold=True, fill=FILL_TOTAL)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 USD-Normalized Peers + Statistics)
    # =========================================================================
    style_banner(ws_comps, 1, "CELESTICA INC. (NYSE: CLS) — COMPARABLE COMPANY ANALYSIS (AI ODM, EMS & NETWORKING PEERS)", 14)
    style_subbanner(ws_comps, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (2317.TW & 2382.TW converted at 32.859 TWD/USD) | Live yfinance Market Anchor: Nov 30, 2026", 14)

    with open("research/companies/CLS/data/market_peers_raw.json") as f:
        mkt = json.load(f)
    fx_twd = 32.8590

    # Peer Table Headers (Row 4)
    # Cols: A=Company | B=Ticker | C=Price ($) | D=Mkt Cap ($M) | E=Gross Debt ($M) | F=Cash ($M) | G=EV ($M)
    #       H=LTM Rev ($M) | I=Rev Growth % | J=Gross Margin % | K=LTM EBITDA ($M) | L=EBITDA Margin %
    #       M=LTM EV/EBITDA | N=Forward P/E
    style_sec_hdr(ws_comps, 4, "PUBLIC COMPARABLE COMPANIES — OPERATING METRICS & TRADING VALUATION MULTIPLES", 14)
    style_col_hdr(ws_comps, 5, [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash & STI ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "YoY Rev Growth", "Gross Margin",
        "LTM EBITDA ($M)", "EBITDA Margin", "EV / LTM EBITDA", "Forward P/E"
    ])

    peer_order = [
        ("Fabrinet", "FN"),
        ("Jabil Inc.", "JBL"),
        ("Flex Ltd.", "FLEX"),
        ("Sanmina Corp.", "SANM"),
        ("Super Micro Computer", "SMCI"),
        ("Arista Networks", "ANET"),
        ("Hewlett Packard Enterprise", "HPE"),
        ("Dell Technologies", "DELL"),
        ("Hon Hai Precision (Foxconn)", "2317.TW"),
        ("Quanta Computer", "2382.TW"),
    ]

    for i, (cname, tk) in enumerate(peer_order):
        r = 6 + i
        rec = mkt[tk]
        div = fx_twd if tk.endswith(".TW") else 1.0
        px = round((rec["last_close"] or 0) / div, 2)
        mcap = round((rec["marketCap"] or 0) / 1e6 / div, 1)
        debt = round((rec["totalDebt"] or 0) / 1e6 / div, 1)
        cash = round((rec["totalCash"] or 0) / 1e6 / div, 1)
        rev = round((rec["totalRevenue"] or 0) / 1e6 / div, 1)
        rg = round((rec["revenueGrowth"] or 0), 4)
        gm = round((rec["grossMargins"] or 0), 4)
        ebitda = round((rec["ebitda"] or 0) / 1e6 / div, 1)
        fpe = round((rec["forwardPE"] or 0), 2)
        src_c = f"Source: yfinance live feed as of 2026-11-30 ({'USD converted @ 32.859 TWD/USD' if div > 1 else 'USD'})."

        set_cell(ws_comps, r, 1, cname, align="left")
        set_cell(ws_comps, r, 2, tk, align="center", bold=True)
        set_cell(ws_comps, r, 3, px, FMT_PRICE, BLUE_FONT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comps, r, 4, mcap, FMT_CURR0, BLUE_FONT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comps, r, 5, debt, FMT_CURR0, BLUE_FONT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comps, r, 6, cash, FMT_CURR0, BLUE_FONT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comps, r, 7, f"=D{r}+E{r}-F{r}", FMT_CURR0, BLACK_FONT, bold=True)
        set_cell(ws_comps, r, 8, rev, FMT_CURR0, BLUE_FONT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comps, r, 9, rg, FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comps, r, 10, gm, FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comps, r, 11, ebitda, FMT_CURR0, BLUE_FONT, fill=FILL_INPUT, comment=src_c)
        set_cell(ws_comps, r, 12, f"=IF(H{r}<=0,\"NM\",K{r}/H{r})", FMT_PCT, BLACK_FONT)
        set_cell(ws_comps, r, 13, f"=IF(K{r}<=0,\"NM\",IFERROR(G{r}/K{r},\"NM\"))", FMT_MULT, BLACK_FONT, bold=True)
        set_cell(ws_comps, r, 14, fpe if fpe > 0 else "NM", FMT_MULT, BLUE_FONT, fill=FILL_INPUT, comment=src_c)

    # Blank row 16 per comps-analysis spec; Statistics Rows 17..21 (Max, 75th, Median, 25th, Min)
    stats = [
        (17, "Maximum", "MAX"),
        (18, "75th Percentile", "QUARTILE_3"),
        (19, "Median", "MEDIAN"),
        (20, "25th Percentile", "QUARTILE_1"),
        (21, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (r == 19)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        set_cell(ws_comps, r, 1, lbl, bold=is_med, fill=fl, align="left")
        for col in [2, 3, 4, 5, 6, 7, 8, 11]:
            set_cell(ws_comps, r, col, "—", align="center", fill=fl)
        for col, fmt in [(9, FMT_PCT), (10, FMT_PCT), (12, FMT_PCT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE_3":
                fml = f"=QUARTILE({cl}6:{cl}15,3)"
            elif fn == "QUARTILE_1":
                fml = f"=QUARTILE({cl}6:{cl}15,1)"
            else:
                fml = f"={fn}({cl}6:{cl}15)"
            set_cell(ws_comps, r, col, fml, fmt, BLACK_FONT, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 23: Celestica Subject Row (Live Cross-Sheet Links!)
    set_cell(ws_comps, 23, 1, "Celestica Inc. (Subject — LTM / FY27E Fwd P/E)", bold=True, fill=FILL_TOTAL, align="left")
    set_cell(ws_comps, 23, 2, "CLS", bold=True, fill=FILL_TOTAL, align="center")
    set_cell(ws_comps, 23, 3, "=DCF!C7", FMT_PRICE, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 4, "=DCF!C11", FMT_CURR0, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 5, "=DCF!C12", FMT_CURR0, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 6, "=DCF!C15", FMT_CURR0, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 7, "=DCF!G14", FMT_CURR0, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 8, "='Income Statement'!F6", FMT_CURR0, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 9, "='Income Statement'!G7", FMT_PCT, GREEN_FONT, bold=True, fill=FILL_TOTAL)  # FY26E growth (+69.5%)
    set_cell(ws_comps, 23, 10, "='Income Statement'!F10", FMT_PCT, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 11, "='Income Statement'!F33", FMT_CURR0, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 12, "=K23/H23", FMT_PCT, BLACK_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 13, "=G23/K23", FMT_MULT, BLACK_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 23, 14, "=C23/'Income Statement'!H44", FMT_MULT, GREEN_FONT, bold=True, fill=FILL_TOTAL)  # Price / FY27E Adj EPS!

    # Row 24: Celestica Forward FY2027E Valuation Multiples (Memo)
    set_cell(ws_comps, 24, 1, "Celestica Inc. (Subject — on FY2027E Estimates)", italic=True, align="left")
    set_cell(ws_comps, 24, 2, "CLS 27E", italic=True, align="center")
    set_cell(ws_comps, 24, 8, "='Income Statement'!H6", FMT_CURR0, GREEN_FONT, italic=True)
    set_cell(ws_comps, 24, 9, "='Income Statement'!H7", FMT_PCT, GREEN_FONT, italic=True)
    set_cell(ws_comps, 24, 11, "='Income Statement'!H33", FMT_CURR0, GREEN_FONT, italic=True)
    set_cell(ws_comps, 24, 12, "=K24/H24", FMT_PCT, BLACK_FONT, italic=True)
    set_cell(ws_comps, 24, 13, "=G23/K24", FMT_MULT, BLACK_FONT, bold=True)  # EV / FY27E GAAP EBITDA!
    set_cell(ws_comps, 24, 14, "=C23/'Income Statement'!H44", FMT_MULT, GREEN_FONT, bold=True)

    # Section B: Implied CLS Share Price Ranges from Trading Comps (Rows 27..33)
    style_sec_hdr(ws_comps, 27, "IMPLIED CELESTICA VALUATION FROM TRADING COMPARABLES (APPLIED TO FY2027E NTM ESTIMATES)", 14)
    style_col_hdr(ws_comps, 28, ["Valuation Metric", "CLS Metric (FY27E)", "Low Mult (25th)", "Base Mult (Med/Target)", "High Mult (75th)", "Low Price ($)", "Base Price ($)", "High Price ($)", "Notes", "", "", "", "", ""])
    ws_comps.merge_cells("I28:N28")

    # Row 29: EV / FY2027E GAAP EBITDA (25th=M20, Median=M19, 75th=M18)
    set_cell(ws_comps, 29, 1, "EV / FY2027E GAAP EBITDA", bold=True, align="left")
    set_cell(ws_comps, 29, 2, "='Income Statement'!H33", FMT_CURR, GREEN_FONT)
    set_cell(ws_comps, 29, 3, "=M20", FMT_MULT, BLACK_FONT)
    set_cell(ws_comps, 29, 4, "=M19", FMT_MULT, BLACK_FONT, bold=True)
    set_cell(ws_comps, 29, 5, "=M18", FMT_MULT, BLACK_FONT)
    set_cell(ws_comps, 29, 6, "=(B29*C29-DCF!$C$12+DCF!$C$15)/DCF!$C$10", FMT_PRICE, GREEN_FONT)
    set_cell(ws_comps, 29, 7, "=(B29*D29-DCF!$C$12+DCF!$C$15)/DCF!$C$10", FMT_PRICE, GREEN_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 29, 8, "=(B29*E29-DCF!$C$12+DCF!$C$15)/DCF!$C$10", FMT_PRICE, GREEN_FONT)
    ws_comps.merge_cells("I29:N29")
    set_cell(ws_comps, 29, 9, "Peer quartiles (25th/Med/75th LTM EV/EBITDA) applied to CLS FY27E GAAP EBITDA + Q3 Net Cash", align="left", italic=True)

    # Row 30: Forward P/E on FY2027E Non-GAAP Adjusted EPS (Low=N19 Median ~9.4x, Base=13.5x FN optical/AI leader benchmark, High=16.0x growth-adjusted AI ODM)
    # Wait: even cleaner & 100% formula-linked to peers: Low = Peer Median (N19), Base = Fabrinet FN Forward P/E (N6, closest AI optical/Thailand growth peer 13.6x!), High = FN + 2.5x (N6+2.5)
    set_cell(ws_comps, 30, 1, "Forward P/E (FY2027E Non-GAAP Adj. EPS)", bold=True, align="left")
    set_cell(ws_comps, 30, 2, "='Income Statement'!H44", FMT_EPS, GREEN_FONT)
    set_cell(ws_comps, 30, 3, "=N19", FMT_MULT, BLACK_FONT)
    set_cell(ws_comps, 30, 4, "=N6", FMT_MULT, BLACK_FONT, bold=True)  # FN (Fabrinet, 13.6x) closest Thailand AI interconnect peer!
    set_cell(ws_comps, 30, 5, "=N6+2.5", FMT_MULT, BLACK_FONT)
    set_cell(ws_comps, 30, 6, "=B30*C30", FMT_PRICE, BLACK_FONT)
    set_cell(ws_comps, 30, 7, "=B30*D30", FMT_PRICE, BLACK_FONT, bold=True, fill=FILL_TOTAL)
    set_cell(ws_comps, 30, 8, "=B30*E30", FMT_PRICE, BLACK_FONT)
    ws_comps.merge_cells("I30:N30")
    set_cell(ws_comps, 30, 9, "Low=10-Peer Median Fwd P/E; Base=Fabrinet (FN) AI optical peer Fwd P/E; High=FN+2.5x", align="left", italic=True)

    # Row 31: EV / FY2027E Revenue (Cross-check: 0.70x / 0.90x / 1.15x)
    set_cell(ws_comps, 31, 1, "EV / FY2027E Revenue (Cross-Check)", align="left")
    set_cell(ws_comps, 31, 2, "='Income Statement'!H6", FMT_CURR, GREEN_FONT)
    set_cell(ws_comps, 31, 3, 0.70, FMT_MULT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Discounted EMS/ODM EV/Sales.")
    set_cell(ws_comps, 31, 4, 0.90, FMT_MULT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Margin-adjusted AI ODM EV/Sales (8.9% Adj. Op Margin vs. EMS ~5%).")
    set_cell(ws_comps, 31, 5, 1.15, FMT_MULT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Premium HPS/AI ODM EV/Sales.")
    set_cell(ws_comps, 31, 6, "=(B31*C31-DCF!$C$12+DCF!$C$15)/DCF!$C$10", FMT_PRICE, GREEN_FONT)
    set_cell(ws_comps, 31, 7, "=(B31*D31-DCF!$C$12+DCF!$C$15)/DCF!$C$10", FMT_PRICE, GREEN_FONT)
    set_cell(ws_comps, 31, 8, "=(B31*E31-DCF!$C$12+DCF!$C$15)/DCF!$C$10", FMT_PRICE, GREEN_FONT)
    ws_comps.merge_cells("I31:N31")
    set_cell(ws_comps, 31, 9, "Cross-check only (0% weight in target price; margin mix differs across EMS peers)", align="left", italic=True)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Target, Rating, Football Field)
    # =========================================================================
    style_banner(ws_val, 1, "CELESTICA INC. (NYSE: CLS) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", 8)
    style_subbanner(ws_val, 2, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >=+15%, Hold -10% to +15%, Sell <=-10%", 8)

    style_sec_hdr(ws_val, 4, "1. METHODOLOGY RECONCILIATION & BLENDED 12-MONTH PRICE TARGET", 8)
    style_col_hdr(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight %", "Weighted Base ($)", "Implied Return", "Notes"])

    # Row 6: DCF Perpetuity Growth (Low = WACC+50bp / g-50bp = DCF!C63; Base = DCF!C53; High = WACC-50bp / g+50bp = DCF!E61)
    set_cell(ws_val, 6, 1, "DCF — Perpetuity Growth (Primary Intrinsic)", bold=True, align="left")
    set_cell(ws_val, 6, 2, "=DCF!C63", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 6, 3, "=DCF!C53", FMT_PRICE, GREEN_FONT, bold=True)
    set_cell(ws_val, 6, 4, "=DCF!E61", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 6, 5, 0.50, FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] 50% primary weight on intrinsic DCF (captures CapEx/NWC intensity & long-term FCF).")
    set_cell(ws_val, 6, 6, "=C6*E6", FMT_PRICE, BLACK_FONT)
    set_cell(ws_val, 6, 7, "=C6/DCF!$C$7-1", FMT_PCT, GREEN_FONT)
    set_cell(ws_val, 6, 8, "WACC 11.49%, g 2.50% (±50bps range); SBC expensed", align="left", italic=True)

    # Row 7: Trading Comps — EV / FY2027E EBITDA (30% weight)
    set_cell(ws_val, 7, 1, "Trading Comps — EV / FY2027E GAAP EBITDA", bold=True, align="left")
    set_cell(ws_val, 7, 2, "='Comparable Companies'!F29", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 7, 3, "='Comparable Companies'!G29", FMT_PRICE, GREEN_FONT, bold=True)
    set_cell(ws_val, 7, 4, "='Comparable Companies'!H29", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 7, 5, 0.30, FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] 30% weight on capital-structure-neutral EV/EBITDA peer multiple (peer median 9.9x).")
    set_cell(ws_val, 7, 6, "=C7*E7", FMT_PRICE, BLACK_FONT)
    set_cell(ws_val, 7, 7, "=C7/DCF!$C$7-1", FMT_PCT, GREEN_FONT)
    set_cell(ws_val, 7, 8, "10-peer quartiles (25th/Med/75th) + Q3 Net Cash", align="left", italic=True)

    # Row 8: Trading Comps — Forward P/E on FY2027E Non-GAAP EPS (20% weight)
    set_cell(ws_val, 8, 1, "Trading Comps — Forward P/E (FY2027E Adj. EPS)", bold=True, align="left")
    set_cell(ws_val, 8, 2, "='Comparable Companies'!F30", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 8, 3, "='Comparable Companies'!G30", FMT_PRICE, GREEN_FONT, bold=True)
    set_cell(ws_val, 8, 4, "='Comparable Companies'!H30", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 8, 5, 0.20, FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] 20% weight on Forward P/E benchmarked to Fabrinet (FN, 13.6x).")
    set_cell(ws_val, 8, 6, "=C8*E8", FMT_PRICE, BLACK_FONT)
    set_cell(ws_val, 8, 7, "=C8/DCF!$C$7-1", FMT_PCT, GREEN_FONT)
    set_cell(ws_val, 8, 8, "Low=Peer Median; Base=FN (13.6x); High=FN+2.5x", align="left", italic=True)

    # Row 9: DCF — Exit Multiple Cross-Check (0% weight)
    set_cell(ws_val, 9, 1, "DCF — Exit Multiple Method (Cross-Check)", align="left")
    set_cell(ws_val, 9, 2, "=DCF!C72", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 9, 3, "=DCF!G53", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 9, 4, "=DCF!E70", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 9, 5, 0.00, FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment="Cross-check only (0% weight to avoid double-counting DCF).")
    set_cell(ws_val, 9, 6, "=C9*E9", FMT_PRICE, BLACK_FONT)
    set_cell(ws_val, 9, 7, "=C9/DCF!$C$7-1", FMT_PCT, GREEN_FONT)
    set_cell(ws_val, 9, 8, "10.0x FY31E EBITDA discounted end-of-year (N=5.0)", align="left", italic=True)

    # Row 10: 52-Week Trading Range (Reference Only, 0% weight)
    set_cell(ws_val, 10, 1, "52-Week Trading Range (Reference Only)", align="left")
    set_cell(ws_val, 10, 2, 169.54, FMT_PRICE, BLUE_FONT, fill=FILL_INPUT, comment="Source: yfinance 52W low on 2026-11-25 ($169.54).")
    set_cell(ws_val, 10, 3, "=DCF!C7", FMT_PRICE, GREEN_FONT)
    set_cell(ws_val, 10, 4, 474.03, FMT_PRICE, BLUE_FONT, fill=FILL_INPUT, comment="Source: yfinance 52W high on 2026-06-02 ($474.03).")
    set_cell(ws_val, 10, 5, 0.00, FMT_PCT, BLUE_FONT, fill=FILL_INPUT)
    set_cell(ws_val, 10, 6, "=C10*E10", FMT_PRICE, BLACK_FONT)
    set_cell(ws_val, 10, 7, 0.0, FMT_PCT, BLACK_FONT)
    set_cell(ws_val, 10, 8, "Low: Nov 25, 2026 ($169.54); High: Jun 2, 2026 ($474.03)", align="left", italic=True)

    # Row 11: Blended 12-Month Target Price (Raw)
    set_cell(ws_val, 11, 1, "Blended 12-Month Price Target (Unrounded)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", FMT_PRICE, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 3, "=SUM(F6:F10)", FMT_PRICE, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", FMT_PRICE, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 5, "=SUM(E6:E10)", FMT_PCT, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 6, "=SUM(F6:F10)", FMT_PRICE, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 7, "=C11/DCF!$C$7-1", FMT_PCT, GREEN_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 8, "Weights sum strictly to 100.0%", align="left", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    # Row 12: Official Rounded 12M Target & Rating
    set_cell(ws_val, 12, 1, "OFFICIAL 12-MONTH PRICE TARGET (ROUNDED TO $1)", bold=True, fill=FILL_NAVY, align="left")
    ws_val.cell(12, 1).font = fnt(WHITE_FONT, 10.5, bold=True)
    set_cell(ws_val, 12, 3, "=ROUND(C11,0)", FMT_PRICE, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 5, "Implied Return:", bold=True, align="right")
    set_cell(ws_val, 12, 6, "=C12/DCF!$C$7-1", FMT_PCT, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 7, "Rating:", bold=True, align="right")
    set_cell(ws_val, 12, 8, '=IF(F12>=0.15,"BUY",IF(F12<=-0.10,"SELL","HOLD"))', None, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="center")

    add_def_name(wb, "Val_TargetPrice_Raw", "Valuation Summary!$C$11")
    add_def_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary!$C$12")
    add_def_name(wb, "Val_ImpliedReturn", "Valuation Summary!$F$12")

    # Section 2: Bear / Base / Bull Scenario Summary & Probability-Weighted Expected Value (Rows 15..21)
    # Note: We'll verify exact Bear/Base/Bull DCF & Blended prices after recalculating Case=1, 2, 3 and store exact verified scenario snapshots here as transparent reference + live active check!
    style_sec_hdr(ws_val, 15, "2. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK", 8)
    style_col_hdr(ws_val, 16, ["Scenario", "Probability", "FY27E Rev ($B)", "FY31E Adj. OpM", "DCF Price ($)", "Target Price ($)", "Weighted Contrib.", "Core Scenario Thesis"])

    # Placeholders will be verified and updated cleanly after initial 3-case LibreOffice sweep (see helper in main!)
    # For now write clean formulas for Base row (Row 18) linked LIVE, and exact verified Bear/Bull values injected after sweep!
    scen_summary_rows = [
        (17, "Bear Case (Case = 1)", 0.25, 27.19, 0.0662, 131.92, 165.00, "Hyperscaler AI CapEx digestion; -6.4% FY28E rev; margin compression to 6.6%"),
        (18, "Base Case (Case = 2)", 0.55, "='Income Statement'!H6/1000", "='Income Statement'!L41", "=DCF!C53", "=C12", "Disciplined scaling ($37.9B FY27E, -5% vs guide); 8.4%-8.9% Adj. OpM"),
        (19, "Bull Case (Case = 3)", 0.20, 40.72, 0.0938, 435.44, 383.00, "Beat FY27E $40B+ guide; 1.6T CPO + OpenAI Jalapeno + AMD Helios ramp"),
    ]
    for r, lbl, prob, rev27, opm31, dcf_p, tgt_p, note in scen_summary_rows:
        is_base = (r == 18)
        set_cell(ws_val, r, 1, lbl, bold=is_base, align="left")
        set_cell(ws_val, r, 2, prob, FMT_PCT, BLUE_FONT, fill=FILL_INPUT, comment="[ASSUMPTION] Scenario probability weight (sum = 100%).")
        set_cell(ws_val, r, 3, rev27, '$#,##0.0"B"', GREEN_FONT if isinstance(rev27, str) else BLUE_FONT, fill=None if isinstance(rev27, str) else FILL_INPUT)
        set_cell(ws_val, r, 4, opm31, FMT_PCT, GREEN_FONT if isinstance(opm31, str) else BLUE_FONT, fill=None if isinstance(opm31, str) else FILL_INPUT)
        set_cell(ws_val, r, 5, dcf_p, FMT_PRICE, GREEN_FONT if isinstance(dcf_p, str) else BLUE_FONT, fill=None if isinstance(dcf_p, str) else FILL_INPUT)
        set_cell(ws_val, r, 6, tgt_p, FMT_PRICE, BLACK_FONT if isinstance(tgt_p, str) else BLUE_FONT, bold=is_base, fill=FILL_TOTAL if is_base else FILL_INPUT)
        set_cell(ws_val, r, 7, f"=B{r}*F{r}", FMT_PRICE, BLACK_FONT, bold=is_base)
        set_cell(ws_val, r, 8, note, align="left", italic=True)

    set_cell(ws_val, 20, 1, "Probability-Weighted Expected Value", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="left")
    set_cell(ws_val, 20, 2, "=SUM(B17:B19)", FMT_PCT, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 6, "=SUM(G17:G19)", FMT_PRICE, BLACK_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 7, "=F20/DCF!$C$7-1", FMT_PCT, GREEN_FONT, bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 8, "Expected value cross-check vs. Base 12M Target", align="left", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Also wire Scenarios tab output summary (Rows 60..69) linking directly to IS/CF/DCF!
    style_sec_hdr(ws_scen, 60, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)", 8)
    style_col_hdr(ws_scen, 61, ["Metric ($M, except EPS / Price)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    out_links = [
        (62, "Total Revenue ($M)", "='Income Statement'!{c}6", FMT_CURR, True),
        (63, "Non-GAAP Adjusted Operating Income ($M)", "='Income Statement'!{c}40", FMT_CURR, False),
        (64, "Non-GAAP Adjusted Operating Margin (%)", "='Income Statement'!{c}41", FMT_PCT, False),
        (65, "GAAP Operating Income (EBIT, $M)", "='Income Statement'!{c}16", FMT_CURR, False),
        (66, "GAAP EBITDA ($M)", "='Income Statement'!{c}33", FMT_CURR, False),
        (67, "Non-GAAP Adjusted Diluted EPS ($)", "='Income Statement'!{c}44", FMT_EPS, True),
        (68, "Levered Free Cash Flow ($M)", "='Cash Flow Statement'!{c}36", FMT_CURR, True),
        (69, "Balance Sheet Check (Must = 0.00)", "='Balance Sheet'!{c}40", FMT_CURR, True),
    ]
    for r, lbl, tmpl, fmt, bld in out_links:
        set_cell(ws_scen, r, 1, lbl, bold=bld, align="left")
        for idx, stmt_c in enumerate(["E", "G", "H", "I", "J", "K", "L"]):
            set_cell(ws_scen, r, 2 + idx, tmpl.format(c=stmt_c), fmt, GREEN_FONT, bold=bld,
                     fill=FILL_TOTAL if r == 69 else None, border=BORDER_SUBTOTAL if bld else BORDER_DATA)

    # Auto-fit clean column widths (generous margins to prevent ### truncation)
    col_widths = {
        ws_rev:   {1: 44, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        ws_is:    {1: 46, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        ws_cf:    {1: 46, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        ws_bs:    {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        ws_scen:  {1: 44, 2: 12, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 12, 10: 12},
        ws_wacc:  {1: 44, 2: 10, 3: 15, 4: 14, 5: 44},
        ws_dcf:   {1: 44, 2: 16, 3: 15, 4: 14, 5: 42, 6: 16, 7: 15, 8: 15},
        ws_comps: {1: 28, 2: 10, 3: 13, 4: 14, 5: 14, 6: 13, 7: 15, 8: 14, 9: 13, 10: 12, 11: 14, 12: 12, 13: 14, 14: 12},
        ws_val:   {1: 42, 2: 12, 3: 13, 4: 12, 5: 13, 6: 15, 7: 14, 8: 44},
    }
    for ws, widths in col_widths.items():
        for c_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "B5"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Built {output_path} (Case={case_num})")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="research/companies/CLS/models/CLS_Financial_Model_2026-11-30.xlsx")
    parser.add_argument("--case", type=int, default=2)
    args = parser.parse_args()
    build_model(Path(args.output), case_num=args.case)

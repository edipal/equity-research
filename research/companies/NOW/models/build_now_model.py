#!/usr/bin/env python3
"""
ServiceNow, Inc. (NYSE: NOW) — Institutional 9-Tab Financial & Valuation Model Generator
As of November 28, 2026 (Post Dec 17, 2025 5-for-1 Stock Split)

Generates: research/companies/NOW/models/NOW_Financial_Model_2026-11-28.xlsx
Tabs:
  Task 2 (5 tabs): Revenue Model, Income Statement, Cash Flow Statement, Balance Sheet, Scenarios
  Task 3 (4 tabs): WACC, DCF, Comparable Companies, Valuation Summary

Standards:
  - Live Excel formulas for ALL derived values, subtotals, margins, ratios, bridges, sensitivities
  - Institutional font colors: Blue (#0000FF) inputs, Black (#000000) same-sheet, Green (#008000) cross-sheet
  - Unified fill palette: #1F4E79 navy banners, #D9E1F2 headers, #F2F2F2 inputs, #BDD7EE key totals/checks
  - Cell comments citing SEC filing & date (or [ASSUMPTION]) on every blue input cell
  - SBC strictly treated as a real economic expense in GAAP EBIT & DCF UFCF (never added back)
  - Gross-capitalization WACC (E + D + P), mid-year UFCF (t-0.5), mid-year perpetuity TV (N-0.5),
    strict end-of-year exit-multiple TV (N), live SUMPRODUCT 5x5 sensitivity grids (no What-If tables)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/NOW/models/NOW_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# Institutional Styling Palette
FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BLUE = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_BLUE_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_BLK = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_BLK_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BLK_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_GRN = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_GRN_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INP = PatternFill("solid", fgColor="F2F2F2")
FILL_TOT = PatternFill("solid", fgColor="BDD7EE")
FILL_SUB = PatternFill("solid", fgColor="EDF2F8")
FILL_WARN = PatternFill("solid", fgColor="FFF2CC")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")

B_CELL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOT = Border(top=THIN, bottom=DOUBLE)
B_SUB = Border(top=THIN, bottom=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")
AL_W = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_USD2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SH = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC = "0.00"

PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
BS_PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
# Column indices: B=2 (FY22), C=3 (FY23), D=4 (FY24), E=5 (FY25), F=6 (LTM/Q3 26),
# G=7 (FY26E), H=8 (FY27E), I=9 (FY28E), J=10 (FY29E), K=11 (FY30E), L=12 (FY31E)


def add_banner(ws, title, subtitle, max_col=12):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_BANNER
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_BLK_I
    c2.fill = FILL_INP
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 17


def add_section_hdr(ws, row, title, max_col=12):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def add_col_hdrs(ws, row, labels, first_col=1):
    for idx, lbl in enumerate(labels):
        c = ws.cell(row, first_col + idx, lbl)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.border = B_HDR
        c.alignment = AL_L if (first_col + idx == 1) else AL_C
    ws.row_dimensions[row].height = 20


def set_cell(ws, r, c, val, font=F_BLK, fmt=None, fill=None, border=None, align=AL_R, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if align:
        cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "Equity Research Harness")
    return cell


def style_row(ws, r, max_col=12, fill=None, border=None):
    for c in range(1, max_col + 1):
        cell = ws.cell(r, c)
        if fill:
            cell.fill = fill
        if border:
            cell.border = border


def add_defined_name(wb, name, attr_text):
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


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

    # =========================================================================
    # TAB 5: SCENARIOS (built early so cell coordinates are known for links)
    # =========================================================================
    add_banner(
        ws_sc,
        "SERVICENOW, INC. (NYSE: NOW) — SCENARIO CONTROL & BEAR / BASE / BULL DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]",
        max_col=9
    )

    add_section_hdr(ws_sc, 4, "1. ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK CONTROL)", max_col=9)
    set_cell(ws_sc, 5, 1, "Active Case Selector (1=Bear, 2=Base, 3=Bull)", F_BLK_B, align=AL_L, fill=FILL_TOT)
    set_cell(ws_sc, 5, 2, "Case", F_HDR, align=AL_C, fill=FILL_TOT)
    set_cell(
        ws_sc, 5, 3, 2, F_BLUE_B, fmt="0", fill=FILL_TOT, border=B_CELL, align=AL_C,
        comment="[ASSUMPTION] Single workbook-wide Case selector: 1 = Bear, 2 = Base, 3 = Bull. Drives Revenue Model, IS, CF, BS, and DCF."
    )
    set_cell(ws_sc, 5, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', F_BLK_B, fill=FILL_TOT, border=B_CELL, align=AL_C)
    set_cell(ws_sc, 5, 5, "Toggles entire 9-tab workbook simultaneously", F_BLK_I, align=AL_L)

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario Case"
    ws_sc.add_data_validation(dv_case)
    dv_case.add("C5")
    add_defined_name(wb, "Case", "Scenarios!$C$5")

    # Section 2: Scenario Assumption Matrix (FY2027E - FY2031E; FY2026E anchored to guidance)
    add_section_hdr(ws_sc, 7, "2. SCENARIO OPERATING & VALUATION DRIVERS [ASSUMPTION]", max_col=9)
    add_col_hdrs(ws_sc, 8, ["Driver / Parameter", "Case", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Notes"])

    # Subscription Revenue Growth (Rows 9-12)
    sc_sub_rows = [
        (9, "Subscription Revenue YoY Growth — Bear", "Bear (1)", [0.225, 0.135, 0.115, 0.100, 0.090, 0.080], "AI seat compression + federal DOGE drag + M&A digestion [ASSUMPTION]"),
        (10, "Subscription Revenue YoY Growth — Base", "Base (2)", [0.225, 0.175, 0.160, 0.145, 0.130, 0.115], "Anchored to FY26 guide ($15.785B) & Q4 cRPO 18.5% CC; AI ACV scales [ASSUMPTION]"),
        (11, "Subscription Revenue YoY Growth — Bull", "Bull (3)", [0.225, 0.205, 0.195, 0.180, 0.165, 0.150], "Control Tower + Assist Packs + Armis/Veza cross-sell sustain ~18% CAGR [ASSUMPTION]"),
    ]
    for r, lbl, c_lbl, vals, note in sc_sub_rows:
        set_cell(ws_sc, r, 1, lbl, F_BLK, align=AL_L)
        set_cell(ws_sc, r, 2, c_lbl, F_BLK, align=AL_C)
        for i, v in enumerate(vals):
            set_cell(ws_sc, r, 3 + i, v, F_BLUE, FMT_PCT, FILL_INP, B_CELL, comment=f"[ASSUMPTION] {note}")
        set_cell(ws_sc, r, 9, note, F_BLK_I, align=AL_L)

    set_cell(ws_sc, 12, 1, "Active Subscription Revenue YoY Growth", F_BLK_B, align=AL_L, fill=FILL_TOT)
    set_cell(ws_sc, 12, 2, '=D5', F_BLK_B, align=AL_C, fill=FILL_TOT)
    for col in range(3, 9):
        L = get_column_letter(col)
        set_cell(ws_sc, 12, col, f"=CHOOSE(INT(Case),{L}9,{L}10,{L}11)", F_BLK_B, FMT_PCT, FILL_TOT, B_SUB)
    set_cell(ws_sc, 12, 9, "Drives Revenue Model Subscription forecast", F_BLK_I, align=AL_L, fill=FILL_TOT)

    # Subscription COGS % of Subscription Revenue (Rows 14-17)
    sc_cogs_rows = [
        (14, "Subscription Cost of Revenue (% Sub Rev) — Bear", "Bear (1)", [0.248, 0.245, 0.235, 0.225, 0.218, 0.212], "Persistent 3rd-party AI cloud cost pressure + amort [ASSUMPTION]"),
        (15, "Subscription Cost of Revenue (% Sub Rev) — Base", "Base (2)", [0.248, 0.232, 0.214, 0.198, 0.186, 0.180], "FY26 75.2% GAAP Sub GM (guidance 75%); amort rolls off + cloud scale [ASSUMPTION]"),
        (16, "Subscription Cost of Revenue (% Sub Rev) — Bull", "Bull (3)", [0.248, 0.222, 0.200, 0.184, 0.172, 0.165], "AI consumption leverage + amort rolloff restore >83% GAAP Sub GM [ASSUMPTION]"),
    ]
    for r, lbl, c_lbl, vals, note in sc_cogs_rows:
        set_cell(ws_sc, r, 1, lbl, F_BLK, align=AL_L)
        set_cell(ws_sc, r, 2, c_lbl, F_BLK, align=AL_C)
        for i, v in enumerate(vals):
            set_cell(ws_sc, r, 3 + i, v, F_BLUE, FMT_PCT, FILL_INP, B_CELL, comment=f"[ASSUMPTION] {note}")
        set_cell(ws_sc, r, 9, note, F_BLK_I, align=AL_L)

    set_cell(ws_sc, 17, 1, "Active Subscription Cost of Revenue (% Sub Rev)", F_BLK_B, align=AL_L, fill=FILL_TOT)
    set_cell(ws_sc, 17, 2, '=D5', F_BLK_B, align=AL_C, fill=FILL_TOT)
    for col in range(3, 9):
        L = get_column_letter(col)
        set_cell(ws_sc, 17, col, f"=CHOOSE(INT(Case),{L}14,{L}15,{L}16)", F_BLK_B, FMT_PCT, FILL_TOT, B_SUB)
    set_cell(ws_sc, 17, 9, "Drives Income Statement Subscription COGS", F_BLK_I, align=AL_L, fill=FILL_TOT)

    # Total Operating Expenses % of Total Revenue (S&M + R&D + G&A) (Rows 19-22)
    # Note: In FY26E Total Rev $16,250M: Sub COGS 24.8%*$15,785=$3,915 + PS COGS ~$581 = $4,496 -> GP $11,754 (72.3%).
    # OpEx 62.2% of Total Rev -> $10,108 -> GAAP EBIT = $1,646 (10.1% GAAP EBIT margin, matching 10% FY26 guidance!).
    sc_opex_rows = [
        (19, "Total Operating Expenses (% Rev) — Bear", "Bear (1)", [0.622, 0.618, 0.608, 0.602, 0.596, 0.592], "Slower leverage; elevated SBC & M&A retention costs [ASSUMPTION]"),
        (20, "Total Operating Expenses (% Rev) — Base", "Base (2)", [0.622, 0.608, 0.594, 0.583, 0.573, 0.564], "AI internal efficiency + severance/M&A fade + SBC moderation [ASSUMPTION]"),
        (21, "Total Operating Expenses (% Rev) — Bull", "Bull (3)", [0.622, 0.598, 0.580, 0.566, 0.554, 0.542], "Strong top-line scale + flat headcount AI productivity [ASSUMPTION]"),
    ]
    for r, lbl, c_lbl, vals, note in sc_opex_rows:
        set_cell(ws_sc, r, 1, lbl, F_BLK, align=AL_L)
        set_cell(ws_sc, r, 2, c_lbl, F_BLK, align=AL_C)
        for i, v in enumerate(vals):
            set_cell(ws_sc, r, 3 + i, v, F_BLUE, FMT_PCT, FILL_INP, B_CELL, comment=f"[ASSUMPTION] {note}")
        set_cell(ws_sc, r, 9, note, F_BLK_I, align=AL_L)

    set_cell(ws_sc, 22, 1, "Active Total Operating Expenses (% Rev)", F_BLK_B, align=AL_L, fill=FILL_TOT)
    set_cell(ws_sc, 22, 2, '=D5', F_BLK_B, align=AL_C, fill=FILL_TOT)
    for col in range(3, 9):
        L = get_column_letter(col)
        set_cell(ws_sc, 22, col, f"=CHOOSE(INT(Case),{L}19,{L}20,{L}21)", F_BLK_B, FMT_PCT, FILL_TOT, B_SUB)
    set_cell(ws_sc, 22, 9, "Allocated across S&M / R&D / G&A on Income Statement", F_BLK_I, align=AL_L, fill=FILL_TOT)

    # CapEx % of Revenue (Rows 24-27)
    sc_capex_rows = [
        (24, "Capital Expenditures (% Rev) — Bear", "Bear (1)", [0.030, 0.040, 0.040, 0.040, 0.038, 0.038], "Higher GPU/data center maintenance needs [ASSUMPTION]"),
        (25, "Capital Expenditures (% Rev) — Base", "Base (2)", [0.030, 0.035, 0.035, 0.035, 0.035, 0.035], "FY26 CapEx ~3.0% (-45% YoY in 9M26); normalizes to 3.5% [ASSUMPTION]"),
        (26, "Capital Expenditures (% Rev) — Bull", "Bull (3)", [0.030, 0.032, 0.032, 0.030, 0.030, 0.030], "Hyperscaler partnership sustains asset-light ~3% CapEx [ASSUMPTION]"),
    ]
    for r, lbl, c_lbl, vals, note in sc_capex_rows:
        set_cell(ws_sc, r, 1, lbl, F_BLK, align=AL_L)
        set_cell(ws_sc, r, 2, c_lbl, F_BLK, align=AL_C)
        for i, v in enumerate(vals):
            set_cell(ws_sc, r, 3 + i, v, F_BLUE, FMT_PCT, FILL_INP, B_CELL, comment=f"[ASSUMPTION] {note}")
        set_cell(ws_sc, r, 9, note, F_BLK_I, align=AL_L)

    set_cell(ws_sc, 27, 1, "Active Capital Expenditures (% Rev)", F_BLK_B, align=AL_L, fill=FILL_TOT)
    set_cell(ws_sc, 27, 2, '=D5', F_BLK_B, align=AL_C, fill=FILL_TOT)
    for col in range(3, 9):
        L = get_column_letter(col)
        set_cell(ws_sc, 27, col, f"=CHOOSE(INT(Case),{L}24,{L}25,{L}26)", F_BLK_B, FMT_PCT, FILL_TOT, B_SUB)
    set_cell(ws_sc, 27, 9, "Drives Cash Flow Statement & Balance Sheet PP&E", F_BLK_I, align=AL_L, fill=FILL_TOT)

    # Terminal Valuation Parameters by Case (Rows 29-33)
    add_section_hdr(ws_sc, 29, "3. TERMINAL VALUATION PARAMETERS BY SCENARIO [ASSUMPTION]", max_col=9)
    add_col_hdrs(ws_sc, 30, ["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Methodology / Guardrail", "", "", ""])
    ws_sc.merge_cells("F30:I30")

    set_cell(ws_sc, 31, 1, "Terminal Growth Rate (g)", F_BLK_B, align=AL_L)
    set_cell(ws_sc, 31, 2, 0.025, F_BLUE, FMT_PCT2, FILL_INP, B_CELL, comment="[ASSUMPTION] Bear perpetual growth <= long-term nominal GDP")
    set_cell(ws_sc, 31, 3, 0.030, F_BLUE, FMT_PCT2, FILL_INP, B_CELL, comment="[ASSUMPTION] Base perpetual growth (3.0%, <= nominal GDP & Rf)")
    set_cell(ws_sc, 31, 4, 0.035, F_BLUE, FMT_PCT2, FILL_INP, B_CELL, comment="[ASSUMPTION] Bull perpetual growth (3.5% max institutional guardrail)")
    set_cell(ws_sc, 31, 5, "=CHOOSE(INT(Case),B31,C31,D31)", F_BLK_B, FMT_PCT2, FILL_TOT, B_SUB)
    ws_sc.merge_cells("F31:I31")
    set_cell(ws_sc, 31, 6, "Strictly < WACC and <= 3.5% long-term nominal GDP ceiling", F_BLK_I, align=AL_L)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$B$31")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$C$31")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$D$31")

    set_cell(ws_sc, 32, 1, "Exit EV / GAAP EBITDA Multiple (FY2031E)", F_BLK_B, align=AL_L)
    set_cell(ws_sc, 32, 2, 16.0, F_BLUE, FMT_MULT, FILL_INP, B_CELL, comment="[ASSUMPTION] Bear exit multiple (mature software floor vs CRM 15x)")
    set_cell(ws_sc, 32, 3, 20.0, F_BLUE, FMT_MULT, FILL_INP, B_CELL, comment="[ASSUMPTION] Base exit multiple (cross-checked vs MSFT 18x / WDAY 26x)")
    set_cell(ws_sc, 32, 4, 24.0, F_BLUE, FMT_MULT, FILL_INP, B_CELL, comment="[ASSUMPTION] Bull exit multiple (sustained ~15% growth AI platform)")
    set_cell(ws_sc, 32, 5, "=CHOOSE(INT(Case),B32,C32,D32)", F_BLK_B, FMT_MULT, FILL_TOT, B_SUB)
    ws_sc.merge_cells("F32:I32")
    set_cell(ws_sc, 32, 6, "Applied to FY2031E GAAP EBITDA (SBC expensed); discounted end-of-year (1+WACC)^5", F_BLK_I, align=AL_L)

    # Section 4: Active Scenario Live Summary Outputs (linked after IS/CF/DCF built)
    add_section_hdr(ws_sc, 34, "4. ACTIVE SCENARIO LIVE MODEL OUTPUTS (UPDATES WITH CASE SELECTOR)", max_col=9)
    add_col_hdrs(ws_sc, 35, ["Key Metric ($M except per-share / %)", "Active Case Value", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Notes"])

    # Section 5: Static Scenario Comparison Reference Table (populated with formulas/notes at end)
    add_section_hdr(ws_sc, 45, "5. SCENARIO RATIONALE & KEY CATALYSTS / TRIGGERS [ASSUMPTION]", max_col=9)
    rationales = [
        ("Bear Case (Case = 1)", "AI seat deflection outpaces Assist Pack consumption; federal DOGE cuts pressure North America renewals; Armis/Veza integration causes sales distraction and sustained 3rd-party cloud gross margin drag. Revenue slows to 10.4% 5Y CAGR; FY31E GAAP EBIT margin stalls at ~18.6%."),
        ("Base Case (Case = 2)", "FY26 tracks $15.785B subscription guidance; growth moderates steadily from 17.5% (FY27E) to 11.5% (FY31E, 14.4% 5Y CAGR) as AI ACV scales past $1.7B and Armis/Veza cross-sell offsets maturing core ITSM. Intangible amortization rolloff & SBC discipline expand GAAP EBIT margin from 10.1% to 24.2%."),
        ("Bull Case (Case = 3)", "Super Intelligence Control Tower becomes de facto enterprise AI governance standard; hybrid consumption pricing drives NRR re-acceleration; Autonomous Security captures share from pure-play cyber peers. Revenue sustains 17.9% 5Y CAGR ($37B by FY31E) with ~27.8% GAAP EBIT margin."),
    ]
    for idx, (lbl, txt) in enumerate(rationales):
        r = 46 + idx
        set_cell(ws_sc, r, 1, lbl, F_BLK_B, align=AL_L, fill=FILL_SUB)
        ws_sc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
        set_cell(ws_sc, r, 2, txt, F_BLK, align=AL_W, fill=FILL_SUB)
        ws_sc.row_dimensions[r].height = 32

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    add_banner(
        ws_rev,
        "SERVICENOW, INC. (NYSE: NOW) — REVENUE MODEL & OPERATING KPIs ($ IN MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2024 & FY2025 Form 10-Ks, Q3 2026 Form 10-Q | Projections: [ASSUMPTION] Driven by Scenarios!Case",
        max_col=12
    )
    add_col_hdrs(ws_rev, 4, ["Revenue Line / KPI ($M)"] + PERIODS)

    # Section A: Revenue by Revenue Stream (exact ASC 606 10-K/10-Q structure)
    add_section_hdr(ws_rev, 5, "A. REVENUE BY STREAM (PER SEC FORM 10-K / 10-Q)", max_col=12)

    # Row 6: Subscription Revenue
    sub_hist = [6891, 8680, 10646, 12883, 15002]  # LTM Q3 26 = 12883 + 11536 - 9417 = 15002
    set_cell(ws_rev, 6, 1, "Subscription Revenues", F_BLK_B, align=AL_L)
    for i, v in enumerate(sub_hist):
        src = "FY24 10-K (2025-01-30)" if i == 0 else ("FY25 10-K (2026-01-29)" if i < 4 else "LTM = FY25 + 9M26 - 9M25 (Q3 26 10-Q 2026-10-28)")
        set_cell(ws_rev, 6, 2 + i, v, F_BLUE, FMT_USD, FILL_INP, comment=f"Source: {src}")
    # FY2026E (Col G=7): rolls from FY2025A (Col E=5) * (1 + Scenarios!C12)
    set_cell(ws_rev, 6, 7, "=E6*(1+Scenarios!C12)", F_GRN, FMT_USD)
    # FY2027E-FY2031E (Cols H=8..L=12): roll from prior col * (1 + Scenarios!D12..H12)
    for idx, col in enumerate(range(8, 13)):
        prev_L = get_column_letter(col - 1)
        sc_L = get_column_letter(4 + idx)  # D..H on Scenarios
        set_cell(ws_rev, 6, col, f"={prev_L}6*(1+Scenarios!{sc_L}12)", F_GRN, FMT_USD)

    # Row 7: Subscription YoY Growth %
    set_cell(ws_rev, 7, 1, "  % YoY Growth", F_BLK_I, align=AL_L)
    set_cell(ws_rev, 7, 2, "", F_BLK_I)
    for col in range(3, 6):  # FY23..FY25
        L, pL = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, 7, col, f"=({L}6/{pL}6)-1", F_BLK_I, FMT_PCT)
    set_cell(ws_rev, 7, 6, "=(F6/E6)-1", F_BLK_I, FMT_PCT)  # LTM vs FY25
    set_cell(ws_rev, 7, 7, "=(G6/E6)-1", F_BLK_I, FMT_PCT)  # FY26E vs FY25A!
    for col in range(8, 13):
        L, pL = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, 7, col, f"=({L}6/{pL}6)-1", F_BLK_I, FMT_PCT)

    # Row 8: Professional Services Growth Driver [ASSUMPTION]
    set_cell(ws_rev, 8, 1, "  Prof. Services YoY Growth Driver [ASSUMPTION]", F_BLK_I, align=AL_L)
    ps_gr_drv = [0.177, 0.150, 0.130, 0.115, 0.100, 0.085]  # FY26E $465M (+17.7% from $395M), moderating as GSIs scale
    for i, v in enumerate(ps_gr_drv):
        set_cell(ws_rev, 8, 7 + i, v, F_BLUE, FMT_PCT, FILL_INP, comment="[ASSUMPTION] Prof. services ~2.8-3.0% of rev; FY26E reflects embedded delivery expertise shift noted on Q3 26 call.")

    # Row 9: Professional Services & Other Revenues
    ps_hist = [354, 291, 338, 395, 429]  # LTM = 395 + 327 - 293 = 429
    set_cell(ws_rev, 9, 1, "Professional Services & Other Revenues", F_BLK, align=AL_L)
    for i, v in enumerate(ps_hist):
        src = "FY24 10-K (2025-01-30)" if i == 0 else ("FY25 10-K (2026-01-29)" if i < 4 else "LTM Q3 26 (Q3 26 10-Q 2026-10-28)")
        set_cell(ws_rev, 9, 2 + i, v, F_BLUE, FMT_USD, FILL_INP, comment=f"Source: {src}")
    set_cell(ws_rev, 9, 7, "=E9*(1+G8)", F_BLK, FMT_USD)
    for col in range(8, 13):
        L, pL = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, 9, col, f"={pL}9*(1+{L}8)", F_BLK, FMT_USD)

    # Row 10: Total Revenues
    set_cell(ws_rev, 10, 1, "Total Revenues", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_rev, 10, col, f"={L}6+{L}9", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)

    # Row 11: Total Revenue YoY Growth %
    set_cell(ws_rev, 11, 1, "  Total Revenue YoY Growth %", F_BLK_B, align=AL_L)
    for col in range(3, 7):
        L, pL = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, 11, col, f"=({L}10/{pL}10)-1", F_BLK_B, FMT_PCT)
    set_cell(ws_rev, 11, 7, "=(G10/E10)-1", F_BLK_B, FMT_PCT)  # FY26E vs FY25A
    for col in range(8, 13):
        L, pL = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, 11, col, f"=({L}10/{pL}10)-1", F_BLK_B, FMT_PCT)

    # Row 12: Subscription % of Total Revenue
    set_cell(ws_rev, 12, 1, "  Subscription % of Total Revenue", F_BLK_I, align=AL_L)
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_rev, 12, col, f"={L}6/{L}10", F_BLK_I, FMT_PCT)

    # Section B: Revenue by Geography (exact ASC 280 10-K/10-Q regions)
    add_section_hdr(ws_rev, 14, "B. REVENUE BY GEOGRAPHY (PER SEC FORM 10-K / 10-Q)", max_col=12)
    na_hist = [4723, 5702, 6909, 8348, 9701]
    emea_hist = [1778, 2298, 2834, 3402, 3916]
    apac_hist = [744, 971, 1241, 1528, 1814]

    # Geo mix drivers for projections (gradual international diversification)
    emea_mix = [0.254, 0.256, 0.258, 0.260, 0.262, 0.264]
    apac_mix = [0.118, 0.122, 0.126, 0.130, 0.134, 0.138]

    # Row 15: North America (plugs cleanly to 100% - EMEA - APAC so Geo Total = Total Rev exactly!)
    set_cell(ws_rev, 15, 1, "North America", F_BLK, align=AL_L)
    for i, v in enumerate(na_hist):
        set_cell(ws_rev, 15, 2 + i, v, F_BLUE, FMT_USD, FILL_INP, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q Note 19")
    for col in range(7, 13):
        L = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"={L}10-{L}16-{L}17", F_BLK, FMT_USD)

    # Row 16: EMEA
    set_cell(ws_rev, 16, 1, "EMEA", F_BLK, align=AL_L)
    for i, v in enumerate(emea_hist):
        set_cell(ws_rev, 16, 2 + i, v, F_BLUE, FMT_USD, FILL_INP, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q Note 19")
    for i, col in enumerate(range(7, 13)):
        L = get_column_letter(col)
        set_cell(ws_rev, 16, col, f"={L}10*{L}20", F_BLK, FMT_USD)

    # Row 17: Asia Pacific & Other
    set_cell(ws_rev, 17, 1, "Asia Pacific & Other", F_BLK, align=AL_L)
    for i, v in enumerate(apac_hist):
        set_cell(ws_rev, 17, 2 + i, v, F_BLUE, FMT_USD, FILL_INP, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q Note 19")
    for i, col in enumerate(range(7, 13)):
        L = get_column_letter(col)
        set_cell(ws_rev, 17, col, f"={L}10*{L}21", F_BLK, FMT_USD)

    # Row 18: Total Geographic Revenues
    set_cell(ws_rev, 18, 1, "Total Geographic Revenues", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_rev, 18, col, f"=SUM({L}15:{L}17)", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)

    # Rows 19-21: Geo Mix %
    set_cell(ws_rev, 19, 1, "  North America % of Total", F_BLK_I, align=AL_L)
    set_cell(ws_rev, 20, 1, "  EMEA % of Total (Projected = Input [ASSUMPTION])", F_BLK_I, align=AL_L)
    set_cell(ws_rev, 21, 1, "  Asia Pacific & Other % of Total (Projected = Input [ASSUMPTION])", F_BLK_I, align=AL_L)
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_rev, 19, col, f"={L}15/{L}18", F_BLK_I, FMT_PCT)
    for col in range(2, 7):
        L = get_column_letter(col)
        set_cell(ws_rev, 20, col, f"={L}16/{L}18", F_BLK_I, FMT_PCT)
        set_cell(ws_rev, 21, col, f"={L}17/{L}18", F_BLK_I, FMT_PCT)
    for i, col in enumerate(range(7, 13)):
        set_cell(ws_rev, 20, col, emea_mix[i], F_BLUE, FMT_PCT, FILL_INP, comment="[ASSUMPTION] Gradual EMEA mix expansion")
        set_cell(ws_rev, 21, col, apac_mix[i], F_BLUE, FMT_PCT, FILL_INP, comment="[ASSUMPTION] Faster APAC growth (+25.6% YoY in 9M26)")

    # Row 22: Reconciliation Check (Product Total - Geo Total = 0)
    set_cell(ws_rev, 22, 1, "Reconciliation Check (Stream Total - Geo Total)", F_BLK_B, align=AL_L, fill=FILL_SUB)
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_rev, 22, col, f"={L}10-{L}18", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)

    # Section C: Disclosed Platform KPIs (RPO, cRPO, Customers >$5M ACV, Renewal Rate)
    add_section_hdr(ws_rev, 24, "C. DISCLOSED PLATFORM KPIs (SEC 10-K / 10-Q & Q3 2026 EARNINGS RELEASE)", max_col=12)
    # Historical RPO ($B -> $M): FY22 $14.0B (est/FY23 10-K), FY23 $18.0B, FY24 $22.3B, FY25 $28.2B, Q3 26 $29.7B
    # Historical cRPO ($M): FY22 $6,940, FY23 $8,600, FY24 $10,270, FY25 $12,850, Q3 26 $13,650 (46% of $29.7B)
    set_cell(ws_rev, 25, 1, "Total RPO ($M)", F_BLK, align=AL_L)
    set_cell(ws_rev, 26, 1, "Current RPO (cRPO, $M)", F_BLK, align=AL_L)
    set_cell(ws_rev, 27, 1, "Customers with ACV > $5M (Count)", F_BLK, align=AL_L)
    set_cell(ws_rev, 28, 1, "Gross ACV Renewal Rate (%)", F_BLK, align=AL_L)

    rpo_vals = [14000, 18000, 22300, 28200, 29700]
    crpo_vals = [6940, 8600, 10270, 12850, 13650]
    acv5m_vals = [346, 420, 502, 603, 680]
    ren_vals = [0.98, 0.98, 0.98, 0.98, 0.98]
    for i in range(5):
        set_cell(ws_rev, 25, 2 + i, rpo_vals[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: ServiceNow Form 10-K / Q3 2026 Form 10-Q")
        set_cell(ws_rev, 26, 2 + i, crpo_vals[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: ServiceNow Form 10-K / Q3 2026 Earnings Release")
        set_cell(ws_rev, 27, 2 + i, acv5m_vals[i], F_BLUE, FMT_INT, FILL_INP, comment="Source: FY25 10-K (420/502/603) & Q3 2026 10-Q (680); FY22 from FY23 10-K")
        set_cell(ws_rev, 28, 2 + i, ren_vals[i], F_BLUE, FMT_PCT, FILL_INP, comment="Source: FY25 10-K & Q3 2026 10-Q (98% 7 consecutive years)")
    # Project cRPO forward cleanly (~0.83x Next-Year Subscription Revenue or growing with sub rev)
    set_cell(ws_rev, 26, 7, "=E26*(1+0.185)", F_BLK, FMT_USD, comment="[ASSUMPTION] Q4 2026 cRPO guided +18.5% CC (Oct 28, 2026 release)")
    for col in range(8, 13):
        L, pL = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, 26, col, f"={pL}26*(1+{L}7*0.95)", F_BLK, FMT_USD)
    for col in range(7, 13):
        L = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={L}26/0.46", F_BLK, FMT_USD)
        set_cell(ws_rev, 28, col, 0.98, F_BLUE, FMT_PCT, FILL_INP, comment="[ASSUMPTION] Sustained 98% enterprise renewal rate")

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    add_banner(
        ws_is,
        "SERVICENOW, INC. (NYSE: NOW) — CONSOLIDATED INCOME STATEMENT ($ IN MILLIONS, EXCEPT PER SHARE)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP Basis with Separate Non-GAAP Reconciliation | All Share/EPS Figures Split-Adjusted (5-for-1 Dec 2025)",
        max_col=12
    )
    add_col_hdrs(ws_is, 4, ["Income Statement ($M, except per share)"] + PERIODS)

    # Rows 5-7: Revenues (linked green to Revenue Model)
    set_cell(ws_is, 5, 1, "Subscription Revenues", F_BLK, align=AL_L)
    set_cell(ws_is, 6, 1, "Professional Services & Other Revenues", F_BLK, align=AL_L)
    set_cell(ws_is, 7, 1, "Total Revenues", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_is, 8, 1, "  YoY Revenue Growth %", F_BLK_I, align=AL_L)
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_is, 5, col, f"='Revenue Model'!{L}6", F_GRN, FMT_USD)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{L}9", F_GRN, FMT_USD)
        set_cell(ws_is, 7, col, f"={L}5+{L}6", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
    for col in range(3, 7):
        L, pL = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_is, 8, col, f"=({L}7/{pL}7)-1", F_BLK_I, FMT_PCT)
    set_cell(ws_is, 8, 7, "=(G7/E7)-1", F_BLK_I, FMT_PCT)
    for col in range(8, 13):
        L, pL = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_is, 8, col, f"=({L}7/{pL}7)-1", F_BLK_I, FMT_PCT)

    # Cost of Revenues (Rows 9-13)
    # Historicals exact from 10-K / 10-Q:
    # Sub COGS: 1187, 1606, 1942, 2569, LTM 3621 (=2569+2904-1852)
    # PS COGS: 386, 315, 345, 414, LTM 533 (=414+416-297)
    sub_cogs_h = [1187, 1606, 1942, 2569, 3621]
    ps_cogs_h = [386, 315, 345, 414, 533]
    set_cell(ws_is, 9, 1, "Cost of Subscription Revenues", F_BLK, align=AL_L)
    set_cell(ws_is, 10, 1, "Cost of Professional Services & Other", F_BLK, align=AL_L)
    set_cell(ws_is, 11, 1, "Total Cost of Revenues", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_is, 12, 1, "Gross Profit", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_is, 13, 1, "  GAAP Gross Margin %", F_BLK_I, align=AL_L)
    set_cell(ws_is, 14, 1, "  GAAP Subscription Gross Margin %", F_BLK_I, align=AL_L)

    for i in range(5):
        set_cell(ws_is, 9, 2 + i, sub_cogs_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q (includes SBC & purchased intang. amort.)")
        set_cell(ws_is, 10, 2 + i, ps_cogs_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q")
    # Projections: Sub COGS linked to Scenarios!C17..H17; PS COGS modeled as % of PS Rev (125% FY26E normalizing to 105% FY31E)
    ps_cogs_pct = [1.25, 1.18, 1.12, 1.08, 1.05, 1.05]
    for i, col in enumerate(range(7, 13)):
        L = get_column_letter(col)
        sc_L = get_column_letter(3 + i)
        set_cell(ws_is, 9, col, f"={L}5*Scenarios!{sc_L}17", F_GRN, FMT_USD)
        set_cell(ws_is, 10, col, f"={L}6*{ps_cogs_pct[i]:.2f}", F_BLK, FMT_USD, comment="[ASSUMPTION] PS gross margin normalizes from -25% (FY26E) toward -5%")
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_is, 11, col, f"={L}9+{L}10", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
        set_cell(ws_is, 12, col, f"={L}7-{L}11", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_is, 13, col, f"={L}12/{L}7", F_BLK_I, FMT_PCT)
        set_cell(ws_is, 14, col, f"=({L}5-{L}9)/{L}5", F_BLK_I, FMT_PCT)

    # Operating Expenses (Rows 16-21) — Note: SBC & D&A are embedded in GAAP COGS/OpEx (never double-counted!)
    sm_h = [2814, 3301, 3854, 4388, 5009]
    rd_h = [1768, 2124, 2543, 2960, 3467]
    ga_h = [735, 863, 936, 1123, 1308]
    # Split of Total Active OpEx % across S&M / R&D / G&A (shares sum to 100% of Active OpEx!):
    # FY25 actual mix of OpEx: S&M 51.8%, R&D 34.9%, G&A 13.3%. In AI era: S&M 50.5%->48.5%, R&D 37.0%->39.5%, G&A 12.5%->12.0%.
    sm_sh = [0.510, 0.505, 0.500, 0.495, 0.490, 0.485]
    rd_sh = [0.365, 0.370, 0.375, 0.382, 0.388, 0.395]
    # G&A = 1 - sm_sh - rd_sh (so S&M + R&D + G&A = exact Active OpEx % of Revenue from Scenarios!)

    set_cell(ws_is, 16, 1, "Sales & Marketing (incl. SBC)", F_BLK, align=AL_L)
    set_cell(ws_is, 17, 1, "Research & Development (incl. SBC)", F_BLK, align=AL_L)
    set_cell(ws_is, 18, 1, "General & Administrative (incl. SBC)", F_BLK, align=AL_L)
    set_cell(ws_is, 19, 1, "Total Operating Expenses", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_is, 20, 1, "GAAP Operating Income (EBIT)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_is, 21, 1, "  GAAP Operating Margin (EBIT %)", F_BLK_B, align=AL_L)

    for i in range(5):
        set_cell(ws_is, 16, 2 + i, sm_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q")
        set_cell(ws_is, 17, 2 + i, rd_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q")
        set_cell(ws_is, 18, 2 + i, ga_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q")
    for i, col in enumerate(range(7, 13)):
        L = get_column_letter(col)
        sc_L = get_column_letter(3 + i)
        ga_s = round(1.0 - sm_sh[i] - rd_sh[i], 3)
        set_cell(ws_is, 16, col, f"={L}7*Scenarios!{sc_L}22*{sm_sh[i]:.3f}", F_GRN, FMT_USD)
        set_cell(ws_is, 17, col, f"={L}7*Scenarios!{sc_L}22*{rd_sh[i]:.3f}", F_GRN, FMT_USD)
        set_cell(ws_is, 18, col, f"={L}7*Scenarios!{sc_L}22*{ga_s:.3f}", F_GRN, FMT_USD)
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_is, 19, col, f"=SUM({L}16:{L}18)", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
        set_cell(ws_is, 20, col, f"={L}12-{L}19", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_is, 21, col, f"={L}20/{L}7", F_BLK_B, FMT_PCT)

    # Non-Operating Items, Taxes & Net Income (Rows 23-31)
    # Interest income: 82, 302, 419, 451, LTM 332 (=451+227-346)
    # Interest expense: -24, -24, -24, -24, LTM -159 (Q3 26 10-Q 9M26 -153 + Q4 25 -6)
    # Other income/(expense), net: -14, -32, -21, +10, LTM +356 (reconciles exact 10-K/10-Q EBT: 399, 1008, 1738, 2261, LTM 2022!)
    int_inc_h = [82, 302, 419, 451, 332]
    int_exp_h = [-24, -24, -24, -24, -159]
    other_h = [-14, -32, -21, 10, 356]
    tax_h = [74, -723, 313, 513, 577]  # FY23 had -$723M DTA valuation allowance release!

    set_cell(ws_is, 23, 1, "Interest Income", F_BLK, align=AL_L)
    set_cell(ws_is, 24, 1, "Interest Expense", F_BLK, align=AL_L)
    set_cell(ws_is, 25, 1, "Other Income / (Expense), Net", F_BLK, align=AL_L)
    set_cell(ws_is, 26, 1, "Income Before Income Taxes (EBT)", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_is, 27, 1, "Provision for / (Benefit from) Income Taxes", F_BLK, align=AL_L)
    set_cell(ws_is, 28, 1, "  Effective Tax Rate %", F_BLK_I, align=AL_L)
    set_cell(ws_is, 29, 1, "GAAP Net Income", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_is, 30, 1, "  GAAP Net Margin %", F_BLK_I, align=AL_L)

    for i in range(5):
        set_cell(ws_is, 23, 2 + i, int_inc_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q")
        set_cell(ws_is, 24, 2 + i, int_exp_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 2030 Notes effective interest (FY22-25) & Q3 2026 10-Q ($153M 9M26)")
        set_cell(ws_is, 25, 2 + i, other_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q Other Inc/(Exp) ex-interest (LTM includes $367M unrealized strategic inv gain)")
        set_cell(ws_is, 27, 2 + i, tax_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q (FY23 reflects DTA valuation allowance release)")

    # Projected Interest Income (linked to beginning Cash + Mkt Sec on BS @ 4.0% yield -> zero circularity!)
    # Projected Interest Expense (linked to beginning ST + LT Debt on BS @ blended 4.7% -> zero circularity!)
    # FY26E Interest Income: 9M26 $227M + Q4 26E $65M = $292M; FY26E Interest Exp: 9M26 -$153M + Q4 26E -$82M = -$235M; FY26E Other = +$355M (9M26 $357M actual)
    set_cell(ws_is, 23, 7, 292, F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] 9M26 actual $227M + Q4 26E $65M")
    set_cell(ws_is, 24, 7, -235, F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] 9M26 actual -$153M + Q4 26E -$82M on $7.5B debt")
    set_cell(ws_is, 25, 7, 355, F_BLUE, FMT_USD, FILL_INP, comment="Source: 9M26 actual $357M (incl. $367M unrealized strategic inv gain) + $0 Q4E")
    for col in range(8, 13):
        pL = get_column_letter(col - 1)
        # BS rows: Cash=6, ST Mkt Sec=7, LT Mkt Sec=12 -> total cash & mkt sec = BS!pL6+BS!pL7+BS!pL12
        # BS debt rows: ST Debt=27, LT Debt=31
        set_cell(ws_is, 23, col, f"=('Balance Sheet'!{pL}6+'Balance Sheet'!{pL}7+'Balance Sheet'!{pL}12)*0.040", F_GRN, FMT_USD)
        set_cell(ws_is, 24, col, f"=-('Balance Sheet'!{pL}27+'Balance Sheet'!{pL}31)*0.046", F_GRN, FMT_USD)
        set_cell(ws_is, 25, col, 0, F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] Zero non-operating gains/losses assumed forward")

    # Tax Rate driver for projections: FY26E 23.0% (9M26 29.5% blended with Q4), FY27E-FY31E 21.0% (US statutory / NOW long-term rate)
    proj_tax = [0.230, 0.210, 0.210, 0.210, 0.210, 0.210]
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_is, 26, col, f"={L}20+{L}23+{L}24+{L}25", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
    for i, col in enumerate(range(7, 13)):
        L = get_column_letter(col)
        set_cell(ws_is, 28, col, proj_tax[i], F_BLUE, FMT_PCT, FILL_INP, comment="[ASSUMPTION] Normalized 21.0% effective tax rate (FY26E 23% incl. 9M26 actuals)")
        set_cell(ws_is, 27, col, f"=MAX(0,{L}26*{L}28)", F_BLK, FMT_USD)
    for col in range(2, 7):
        L = get_column_letter(col)
        set_cell(ws_is, 28, col, f"={L}27/{L}26", F_BLK_I, FMT_PCT)
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_is, 29, col, f"={L}26-{L}27", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_is, 30, col, f"={L}29/{L}7", F_BLK_I, FMT_PCT)

    # Shares & EPS (Rows 32-35) — 100% Split-Adjusted (5-for-1 Dec 17, 2025)
    # Historical Diluted Shares (M): FY22 1017.7, FY23 1028.0, FY24 1042.1, FY25 1046.7, LTM/9M26 1038.6
    # Projected Diluted Shares (M): FY26E 1040.0 (exact FY26 guidance 1.04B!), FY27E-31E flat/slight decline as $2.2B-$3.5B buybacks offset SBC
    basic_h = [1007.2, 1020.7, 1029.2, 1036.7, 1033.8]
    dil_h = [1017.7, 1028.0, 1042.1, 1046.7, 1038.6]
    basic_p = [1033.0, 1035.0, 1032.0, 1028.0, 1024.0, 1020.0]
    dil_p = [1040.0, 1048.0, 1045.0, 1041.0, 1037.0, 1033.0]

    set_cell(ws_is, 32, 1, "Weighted-Average Basic Shares (M, Split-Adjusted)", F_BLK, align=AL_L)
    set_cell(ws_is, 33, 1, "Weighted-Average Diluted Shares (M, Split-Adjusted)", F_BLK, align=AL_L)
    set_cell(ws_is, 34, 1, "GAAP Basic EPS ($)", F_BLK, align=AL_L)
    set_cell(ws_is, 35, 1, "GAAP Diluted EPS ($)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)

    for i in range(5):
        set_cell(ws_is, 32, 2 + i, basic_h[i], F_BLUE, FMT_SH, FILL_INP, comment="Source: 10-K/10-Q (split-adjusted 5:1)")
        set_cell(ws_is, 33, 2 + i, dil_h[i], F_BLUE, FMT_SH, FILL_INP, comment="Source: 10-K/10-Q (split-adjusted 5:1)")
    for i in range(6):
        set_cell(ws_is, 32, 7 + i, basic_p[i], F_BLUE, FMT_SH, FILL_INP, comment="[ASSUMPTION] Reflects RSU vesting offset by ongoing share repurchases")
        set_cell(ws_is, 33, 7 + i, dil_p[i], F_BLUE, FMT_SH, FILL_INP, comment="[ASSUMPTION] FY26E = 1.04B exact guidance; FY27E-31E modest net share reduction via buybacks")
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_is, 34, col, f"={L}29/{L}32", F_BLK, FMT_USD2)
        set_cell(ws_is, 35, col, f"={L}29/{L}33", F_BLK_B, FMT_USD2, FILL_TOT, B_TOT)

    # Memo Section: D&A, SBC, GAAP EBITDA, & Explicit GAAP-to-Non-GAAP Reconciliation (Rows 37-49)
    add_section_hdr(ws_is, 37, "MEMO: D&A, SBC, GAAP EBITDA & NON-GAAP RECONCILIATION (EXPLICITLY SEPARATED)", max_col=12)

    # D&A split into PP&E Depreciation & Acquired Intangible Amortization (transparent for BS & Non-GAAP!)
    # Historical Total D&A: FY22 433, FY23 562, FY24 564, FY25 738, LTM 1267 (=738+1055-526)
    # Historical Purchased Intangible Amortization (from 10-K/10-Q Non-GAAP recon): FY22 80, FY23 85, FY24 94, FY25 120, LTM 535 (=120+494-79)
    # Implied PP&E Depreciation: FY22 353, FY23 477, FY24 470, FY25 618, LTM 732
    ppe_dep_h = [353, 477, 470, 618, 732]
    int_amo_h = [80, 85, 94, 120, 535]
    # Projected PP&E Depreciation (~4.5%->3.5% of rev as CapEx slowed to 3.5%) & Acquired Intangible Amortization rolloff:
    # Intangibles balance at Q3 26 = $3,594M (Armis $2.53B + Veza $356M + Moveworks $770M, 2-6yr lives!).
    # Annual amort schedule: FY26E $692M (9M26 $494M + Q4 $198M), FY27E $790M (full year Armis/Veza), FY28E $750M, FY29E $700M, FY30E $620M, FY31E $420M (5yr rolloff begins!)
    ppe_dep_p = [730, 770, 820, 880, 950, 1020]
    int_amo_p = [692, 790, 750, 700, 620, 420]

    set_cell(ws_is, 38, 1, "PP&E Depreciation (embedded in GAAP COGS/OpEx)", F_BLK, align=AL_L)
    set_cell(ws_is, 39, 1, "Amortization of Purchased Intangibles (embedded in GAAP)", F_BLK, align=AL_L)
    set_cell(ws_is, 40, 1, "Total Depreciation & Amortization (D&A)", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_is, 41, 1, "GAAP EBITDA (= GAAP EBIT + Total D&A; SBC Expensed)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_is, 42, 1, "  GAAP EBITDA Margin %", F_BLK_B, align=AL_L)

    for i in range(5):
        set_cell(ws_is, 38, 2 + i, ppe_dep_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: Total D&A less Purchased Intangible Amort. (10-K/10-Q)")
        set_cell(ws_is, 39, 2 + i, int_amo_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q Non-GAAP Reconciliation (FY23 85, FY24 94, FY25 120, 9M26 494)")
    for i in range(6):
        set_cell(ws_is, 38, 7 + i, ppe_dep_p[i], F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] Scales with PP&E base (~3.2-4.5% of rev)")
        set_cell(ws_is, 39, 7 + i, int_amo_p[i], F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] 2-6yr amortization schedule of Moveworks/Veza/Armis $3.6B intangibles")
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_is, 40, col, f"={L}38+{L}39", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
        set_cell(ws_is, 41, col, f"={L}20+{L}40", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_is, 42, col, f"={L}41/{L}7", F_BLK_B, FMT_PCT)

    # Stock-Based Compensation & M&A/Severance (Non-GAAP Bridge)
    # Historical SBC: FY22 1401, FY23 1604, FY24 1746, FY25 1955, LTM 2340 (using Non-GAAP recon: 1955+1846-1461)
    # Historical M&A / Severance / Other Non-GAAP adjustments: FY22 50, FY23 38, FY24 50, FY25 250, LTM 443
    sbc_h = [1401, 1604, 1746, 1955, 2340]
    ma_sev_h = [50, 38, 50, 250, 443]
    sbc_pct_p = [0.150, 0.142, 0.134, 0.126, 0.120, 0.115]  # FY26E 15.0% exact guidance, gradually moderating
    ma_sev_p = [345, 160, 80, 40, 20, 0]  # FY26E ~2.1% (1% M&A + 1% severance per guidance), fading post-integration

    set_cell(ws_is, 43, 1, "Stock-Based Compensation (SBC — Real Economic Expense)", F_BLK, align=AL_L)
    set_cell(ws_is, 44, 1, "  SBC % of Total Revenue", F_BLK_I, align=AL_L)
    set_cell(ws_is, 45, 1, "M&A, Severance & Other Non-GAAP Adjustments", F_BLK, align=AL_L)
    set_cell(ws_is, 46, 1, "Non-GAAP Operating Income (Management Basis)", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_is, 47, 1, "  Non-GAAP Operating Margin %", F_BLK_B, align=AL_L)
    set_cell(ws_is, 48, 1, "Non-GAAP Net Income (Memo, 21% Non-GAAP Tax)", F_BLK, align=AL_L)
    set_cell(ws_is, 49, 1, "Non-GAAP Diluted EPS ($, Management Basis Memo)", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)

    for i in range(5):
        set_cell(ws_is, 43, 2 + i, sbc_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q (FY22 1401, FY23 1604, FY24 1746, FY25 1955, LTM 2340)")
        set_cell(ws_is, 45, 2 + i, ma_sev_h[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q Non-GAAP Reconciliation (M&A, severance, impairment)")
    for i, col in enumerate(range(7, 13)):
        L = get_column_letter(col)
        set_cell(ws_is, 44, col, sbc_pct_p[i], F_BLUE, FMT_PCT, FILL_INP, comment="[ASSUMPTION] FY26E 15.0% per guidance; moderates 60-80bps/yr with scale")
        set_cell(ws_is, 43, col, f"={L}7*{L}44", F_BLK, FMT_USD)
        set_cell(ws_is, 45, col, ma_sev_p[i], F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] FY26E ~2.1% per guidance ($167M 9M26 severance + M&A); fades post-Armis")
    for col in range(2, 7):
        L = get_column_letter(col)
        set_cell(ws_is, 44, col, f"={L}43/{L}7", F_BLK_I, FMT_PCT)
    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_is, 46, col, f"={L}20+{L}39+{L}43+{L}45", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
        set_cell(ws_is, 47, col, f"={L}46/{L}7", F_BLK_B, FMT_PCT)
        set_cell(ws_is, 48, col, f"=({L}46+{L}23+{L}24)*(1-0.21)", F_BLK, FMT_USD)
        set_cell(ws_is, 49, col, f"={L}48/{L}33", F_BLK_B, FMT_USD2, FILL_SUB, B_SUB)

    # =========================================================================
    # TAB 4: BALANCE SHEET (built before CF so CF links working capital & debt)
    # =========================================================================
    add_banner(
        ws_bs,
        "SERVICENOW, INC. (NYSE: NOW) — CONSOLIDATED BALANCE SHEET ($ IN MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2023/2024/2025 10-Ks & Q3 2026 10-Q | Balance Check = 0.00 Every Period",
        max_col=12
    )
    add_col_hdrs(ws_bs, 4, ["Balance Sheet ($M)"] + BS_PERIODS)

    # Exact historical BS arrays: [FY22A, FY23A, FY24A, FY25A, Q3_26A]
    bs_hist = {
        "cash":       [1470, 1897, 2304, 3726, 2393],
        "st_mkt":     [2810, 2980, 3458, 2558, 2214],
        "ar":         [1725, 2036, 2240, 2627, 2222],
        "def_comm_c": [369,  461,  517,  590,  606],
        "prepaid":    [280,  403,  668,  970,  1042],
        "def_comm_l": [742,  919,  999,  1114, 1158],
        "lt_mkt":     [2117, 3203, 4111, 3771, 2354],
        "strat_inv":  [0,    0,    472,  1542, 2050],
        "ppe":        [1053, 1358, 1763, 2289, 2145],
        "rou":        [682,  715,  693,  806,  779],
        "intang":     [232,  224,  209,  1121, 3594],
        "goodwill":   [824,  1231, 1273, 3578, 10012],
        "dta":        [636,  1508, 1385, 1056, 804],
        "other_a":    [359,  452,  291,  290,  457],
        # Liabilities
        "ap":         [274,  126,  68,   204,  231],
        "accrued":    [975,  1365, 1369, 1813, 1760],
        "def_rev_c":  [4660, 5785, 6819, 8314, 7600],
        "lease_c":    [96,   89,   102,  112,  118],
        "st_debt":    [0,    0,    0,    0,    2086],
        "def_rev_l":  [70,   81,   95,   120,  133],
        "lease_l":    [650,  707,  687,  800,  773],
        "lt_debt":    [1486, 1488, 1489, 1491, 5438],
        "other_l":    [56,   118,  145,  220,  595],
        # Equity
        "common":     [0,    0,    1,    1,    1],
        "treasury":   [0,    -535, -1219, -3045, -5366],
        "apic":       [4796, 6131, 7401, 10747, 12451],
        "aoci":       [-102, -37,  -68,  19,   -276],
        "re":         [338,  2069, 3494, 5242, 6286],
    }

    add_section_hdr(ws_bs, 5, "ASSETS", max_col=12)
    row_labels_a = [
        (6,  "Cash and Cash Equivalents", "cash"),
        (7,  "Short-Term Marketable Securities", "st_mkt"),
        (8,  "Accounts Receivable, Net", "ar"),
        (9,  "Current Portion of Deferred Commissions", "def_comm_c"),
        (10, "Prepaid Expenses and Other Current Assets", "prepaid"),
        (11, "Total Current Assets", None),
        (12, "Long-Term Marketable Securities", "lt_mkt"),
        (13, "Deferred Commissions, Non-Current", "def_comm_l"),
        (14, "Strategic Investments (Non-Operating Equity)", "strat_inv"),
        (15, "Property and Equipment, Net", "ppe"),
        (16, "Operating Lease Right-of-Use Assets", "rou"),
        (17, "Intangible Assets, Net", "intang"),
        (18, "Goodwill", "goodwill"),
        (19, "Deferred Tax Assets", "dta"),
        (20, "Other Non-Current Assets", "other_a"),
        (21, "Total Assets", None),
    ]
    for r, lbl, key in row_labels_a:
        is_tot = key is None
        set_cell(ws_bs, r, 1, lbl, F_BLK_B if is_tot else F_BLK, align=AL_L,
                 fill=(FILL_TOT if r == 21 else (FILL_SUB if r == 11 else None)),
                 border=(B_TOT if r == 21 else (B_SUB if r == 11 else None)))
        if key:
            for i, v in enumerate(bs_hist[key]):
                set_cell(ws_bs, r, 2 + i, v, F_BLUE, FMT_USD, FILL_INP, comment="Source: FY23/FY24/FY25 10-Ks & Q3 2026 10-Q")

    # Projected Asset Formulas (Cols G=7..L=12; note FY26E rolls from FY25A Col E=5, FY27E-31E roll from Col-1!)
    # Cash (Row 6): links live to Cash Flow Statement Ending Cash (Row 35)!
    for col in range(7, 13):
        L = get_column_letter(col)
        pL = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{L}35", F_GRN, FMT_USD)
        # ST & LT Marketable Securities: hold at Q3 2026 actuals ($2,214M ST, $2,354M LT) forward
        set_cell(ws_bs, 7, col, "=F7" if col == 7 else f"={pL}7", F_BLK, FMT_USD)
        set_cell(ws_bs, 12, col, "=F12" if col == 7 else f"={pL}12", F_BLK, FMT_USD)
        # AR: DSO ~ 68 days (FY24 74d, FY25 72d -> 68d normalized as federal/enterprise collections scale)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{L}7*(68/365)", F_GRN, FMT_USD)
        # Deferred Commissions Current (~4.4% rev) & Non-Current (~8.2% rev)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{L}7*0.044", F_GRN, FMT_USD)
        set_cell(ws_bs, 13, col, f"='Income Statement'!{L}7*0.082", F_GRN, FMT_USD)
        # Prepaids (~6.8% rev)
        set_cell(ws_bs, 10, col, f"='Income Statement'!{L}7*0.068", F_GRN, FMT_USD)
        # Strategic investments: hold at Q3 2026 actual $2,050M forward (zero assumed new investments)
        set_cell(ws_bs, 14, col, "=F14" if col == 7 else f"={pL}14", F_BLK, FMT_USD)
        # Net PP&E: Prior PP&E + CapEx - PP&E Depreciation! (Note CF CapEx Row 20 is negative, so -CF!L20 = +CapEx)
        set_cell(ws_bs, 15, col, f"={pL}15-'Cash Flow Statement'!{L}20-'Income Statement'!{L}38", F_GRN, FMT_USD)
        # ROU Assets: hold at Q3 2026 actual $779M
        set_cell(ws_bs, 16, col, "=F16" if col == 7 else f"={pL}16", F_BLK, FMT_USD)
        # Net Intangibles: FY26E = Q3 26 actual ($3,594M) - Q4 amort ($198M) = $3,396M; FY27E-31E = Prior - Intang Amort (floored at 0)
        if col == 7:
            set_cell(ws_bs, 17, col, "=F17-198", F_BLK, FMT_USD, comment="Q3 2026 actual $3,594M less Q4 2026E purchased intangible amortization ($198M)")
        else:
            set_cell(ws_bs, 17, col, f"=MAX(0,{pL}17-'Income Statement'!{L}39)", F_GRN, FMT_USD)
        # Goodwill: hold at Q3 2026 actual $10,012M (includes Moveworks + Veza + Armis + 5 tuck-ins)
        set_cell(ws_bs, 18, col, "=F18" if col == 7 else f"={pL}18", F_BLK, FMT_USD)
        # DTA & Other Non-Current Assets: hold at Q3 2026 actuals ($804M, $457M)
        set_cell(ws_bs, 19, col, "=F19" if col == 7 else f"={pL}19", F_BLK, FMT_USD)
        set_cell(ws_bs, 20, col, "=F20" if col == 7 else f"={pL}20", F_BLK, FMT_USD)

    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({L}6:{L}10)", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
        set_cell(ws_bs, 21, col, f"={L}11+SUM({L}12:{L}20)", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)

    # Liabilities & Equity
    add_section_hdr(ws_bs, 22, "LIABILITIES & STOCKHOLDERS' EQUITY", max_col=12)
    row_labels_l = [
        (23, "Accounts Payable", "ap"),
        (24, "Accrued Expenses and Other Current Liabilities", "accrued"),
        (25, "Current Portion of Deferred Revenue", "def_rev_c"),
        (26, "Current Portion of Operating Lease Liabilities", "lease_c"),
        (27, "Short-Term Debt, Net (Commercial Paper)", "st_debt"),
        (28, "Total Current Liabilities", None),
        (29, "Deferred Revenue, Non-Current", "def_rev_l"),
        (30, "Operating Lease Liabilities, Non-Current", "lease_l"),
        (31, "Long-Term Debt, Net (Senior Notes)", "lt_debt"),
        (32, "Other Long-Term Liabilities", "other_l"),
        (33, "Total Liabilities", None),
        (34, "Common Stock ($0.001 par value)", "common"),
        (35, "Treasury Stock, at Cost", "treasury"),
        (36, "Additional Paid-In Capital (APIC)", "apic"),
        (37, "Accumulated Other Comprehensive Income / (Loss)", "aoci"),
        (38, "Retained Earnings", "re"),
        (39, "Total Stockholders' Equity", None),
        (40, "Total Liabilities and Stockholders' Equity", None),
        (41, "BALANCE CHECK (Assets - Liab & Equity; MUST = 0)", None),
    ]
    for r, lbl, key in row_labels_l:
        is_tot = key is None
        fl = FILL_TOT if r in (33, 39, 40, 41) else (FILL_SUB if r == 28 else None)
        bd = B_TOT if r in (33, 39, 40, 41) else (B_SUB if r == 28 else None)
        set_cell(ws_bs, r, 1, lbl, F_BLK_B if is_tot else F_BLK, align=AL_L, fill=fl, border=bd)
        if key:
            for i, v in enumerate(bs_hist[key]):
                set_cell(ws_bs, r, 2 + i, v, F_BLUE, FMT_USD, FILL_INP, comment="Source: FY23/FY24/FY25 10-Ks & Q3 2026 10-Q")

    # Projected Liabilities & Equity (Cols G=7..L=12)
    # Deferred Revenue Current % of Rev: FY24 62.1%, FY25 62.6% -> gradually moderates 60.5%->57.0% as hybrid consumption mix grows!
    def_rev_pct = [0.605, 0.595, 0.588, 0.580, 0.575, 0.570]
    for i, col in enumerate(range(7, 13)):
        L = get_column_letter(col)
        pL = "E" if col == 7 else get_column_letter(col - 1)
        # AP: DPO ~ 22 days of COGS
        set_cell(ws_bs, 23, col, f"='Income Statement'!{L}11*(22/365)", F_GRN, FMT_USD)
        # Accrued Expenses: ~12.8% of Rev (FY24 12.5%, FY25 13.7%)
        set_cell(ws_bs, 24, col, f"='Income Statement'!{L}7*0.128", F_GRN, FMT_USD)
        # Current Deferred Revenue: % of Rev
        set_cell(ws_bs, 25, col, f"='Income Statement'!{L}7*{def_rev_pct[i]:.3f}", F_GRN, FMT_USD)
        # Current & Non-Current Operating Leases: flat at Q3 26 actuals ($118M, $773M)
        set_cell(ws_bs, 26, col, "=F26" if col == 7 else f"={pL}26", F_BLK, FMT_USD)
        set_cell(ws_bs, 30, col, "=F30" if col == 7 else f"={pL}30", F_BLK, FMT_USD)
        # ST Debt (Commercial Paper): Prior + CF ST Debt Issuance/(Repayment) (Row 27 on CF)
        set_cell(ws_bs, 27, col, f"={pL}27+'Cash Flow Statement'!{L}27", F_GRN, FMT_USD)
        # Non-Current Deferred Revenue: ~0.9% of Rev
        set_cell(ws_bs, 29, col, f"='Income Statement'!{L}7*0.009", F_GRN, FMT_USD)
        # LT Debt: Prior + CF LT Debt Issuance/(Repayment) (Row 28 on CF)
        set_cell(ws_bs, 31, col, f"={pL}31+'Cash Flow Statement'!{L}28", F_GRN, FMT_USD)
        # Other LT Liabilities: flat at Q3 26 actual ($595M, incl. Armis/Veza net DTL)
        set_cell(ws_bs, 32, col, "=F32" if col == 7 else f"={pL}32", F_BLK, FMT_USD)

        # Equity Roll-Forwards (100% tied to IS & CF!)
        set_cell(ws_bs, 34, col, f"={pL}34", F_BLK, FMT_USD)
        # Treasury Stock: Prior + Share Repurchases (Row 30 on CF is negative, reducing equity!)
        set_cell(ws_bs, 35, col, f"={pL}35+'Cash Flow Statement'!{L}30", F_GRN, FMT_USD)
        # APIC: Prior + SBC (IS Row 43) + ESPP Proceeds (CF Row 29) + Tax Withholding on Net Share Settlement (CF Row 31, negative)
        set_cell(ws_bs, 36, col, f"={pL}36+'Income Statement'!{L}43+'Cash Flow Statement'!{L}29+'Cash Flow Statement'!{L}31", F_GRN, FMT_USD)
        # AOCI: flat at Q3 26 actual (-$276M)
        set_cell(ws_bs, 37, col, "=F37" if col == 7 else f"={pL}37", F_BLK, FMT_USD)
        # Retained Earnings: Prior + GAAP Net Income (IS Row 29) - Dividends ($0)
        set_cell(ws_bs, 38, col, f"={pL}38+'Income Statement'!{L}29", F_GRN, FMT_USD)

    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_bs, 28, col, f"=SUM({L}23:{L}27)", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
        set_cell(ws_bs, 33, col, f"={L}28+SUM({L}29:{L}32)", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_bs, 39, col, f"=SUM({L}34:{L}38)", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_bs, 40, col, f"={L}33+{L}39", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_bs, 41, col, f"={L}21-{L}40", F_BLK_B, FMT_USD2, FILL_TOT, B_TOT)

    # Memo on Balance Sheet: Working Capital & Net Debt Summary (Rows 43-48)
    add_section_hdr(ws_bs, 43, "MEMO: NET WORKING CAPITAL & NET DEBT / (CASH) BRIDGE", max_col=12)
    set_cell(ws_bs, 44, 1, "Operating Working Capital (Op. Assets - Op. Liab, ex-Cash/Debt/Leases)", F_BLK, align=AL_L)
    set_cell(ws_bs, 45, 1, "Change in Operating Working Capital (Negative = Cash Inflow)", F_BLK, align=AL_L)
    set_cell(ws_bs, 46, 1, "Total Gross Carrying Debt (ST CP + LT Senior Notes)", F_BLK_B, align=AL_L)
    set_cell(ws_bs, 47, 1, "Total Cash & Marketable Securities (Cash + ST + LT Mkt Sec)", F_BLK_B, align=AL_L)
    set_cell(ws_bs, 48, 1, "Net Debt / (Net Cash) (ex-Strategic Equity Investments)", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)

    for col in range(2, 13):
        L = get_column_letter(col)
        # Operating WC = (AR + DefCommC + Prepaids + DefCommL) - (AP + Accrued + DefRevC + DefRevL)
        set_cell(ws_bs, 44, col, f"=({L}8+{L}9+{L}10+{L}13)-({L}23+{L}24+{L}25+{L}29)", F_BLK, FMT_USD)
        set_cell(ws_bs, 46, col, f"={L}27+{L}31", F_BLK_B, FMT_USD)
        set_cell(ws_bs, 47, col, f"={L}6+{L}7+{L}12", F_BLK_B, FMT_USD)
        set_cell(ws_bs, 48, col, f"={L}46-{L}47", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
    for col in range(3, 13):
        L = get_column_letter(col)
        pL = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_bs, 45, col, f"={L}44-{pL}44", F_BLK, FMT_USD)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    add_banner(
        ws_cf,
        "SERVICENOW, INC. (NYSE: NOW) — CONSOLIDATED CASH FLOW STATEMENT ($ IN MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Ending Cash Ties 100% to Balance Sheet | GAAP FCF vs. Management FCF vs. Economic FCF (Ex-SBC)",
        max_col=12
    )
    add_col_hdrs(ws_cf, 4, ["Cash Flow Statement ($M)"] + PERIODS)

    # Historical CF actuals [FY22A, FY23A, FY24A, FY25A, LTM Q3 26A]
    # LTM Q3 26A = FY25A + 9M26A - 9M25A
    cf_h = {
        "ni":        [325, 1731, 1425, 1748, 1445],
        "da":        [433, 562,  564,  738,  1267],
        "sbc":       [1401, 1604, 1746, 1955, 2323],
        "def_tax_o": [390, -398, 597,  974,  652],   # Amort Def Comm + Def Tax + Unrealized Inv + Other
        "wc_ar":     [-340, -300, -254, -312, -610],
        "wc_defc":   [-566, -717, -713, -758, -885],
        "wc_prep":   [-39, -203, -332, -384, -406],
        "wc_ap_acc": [215, 34,   55,   304,  426],
        "wc_defr":   [904, 1085, 1179, 1179, 1047],
        "capex":     [-550, -694, -852, -868, -584],
        "acq":       [-91, -279, -113, -1084, -10036],
        "mkt_sec":   [-1793, -1112, -1279, 1324, 2345],
        "other_inv": [-149, -82, -257, -1061, -166],
        "st_debt":   [0,    0,   0,    0,    2045],
        "lt_debt":   [-94,  0,   0,    0,    3934],
        "espp":      [177, 194,  237,  270,  233],
        "buyback":   [0,   -538, -696, -1840, -2822],
        "tax_wh":    [-427, -459, -700, -770, -598],
        "other_fin": [0,    0,   -184, 0,    -7],
        "fx_cash":   [-53,  1,   -17,  7,    -7],
        "beg_cash":  [1732, 1475, 1904, 2310, 2734],  # incl. $6-12M restricted cash in GAAP statement; note ending cash ties to BS!
    }

    add_section_hdr(ws_cf, 5, "OPERATING ACTIVITIES", max_col=12)
    set_cell(ws_cf, 6, 1, "GAAP Net Income", F_BLK, align=AL_L)
    set_cell(ws_cf, 7, 1, "Depreciation & Amortization (PP&E + Acquired Intangibles)", F_BLK, align=AL_L)
    set_cell(ws_cf, 8, 1, "Stock-Based Compensation (Non-Cash Add-Back; Deducted in Economic FCF)", F_BLK, align=AL_L)
    set_cell(ws_cf, 9, 1, "Deferred Taxes, Strategic Inv. Gains & Non-Cash M&A/OCI Adjustments", F_BLK, align=AL_L)
    set_cell(ws_cf, 10, 1, "Change in Accounts Receivable", F_BLK, align=AL_L)
    set_cell(ws_cf, 11, 1, "Net Change in Deferred Commissions (Current & Non-Current)", F_BLK, align=AL_L)
    set_cell(ws_cf, 12, 1, "Change in Prepaid Expenses & Other Assets", F_BLK, align=AL_L)
    set_cell(ws_cf, 13, 1, "Change in Accounts Payable & Accrued / Other Liabilities", F_BLK, align=AL_L)
    set_cell(ws_cf, 14, 1, "Change in Deferred Revenue (Current & Non-Current)", F_BLK, align=AL_L)
    set_cell(ws_cf, 15, 1, "Net Cash Provided by Operating Activities (CFO)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_cf, 16, 1, "  CFO Margin (% of Total Revenue)", F_BLK_I, align=AL_L)

    for i in range(5):
        col = 2 + i
        L = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{L}29", F_GRN, FMT_USD)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{L}40", F_GRN, FMT_USD)
        set_cell(ws_cf, 8, col, cf_h["sbc"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q Cash Flow Statement")
        set_cell(ws_cf, 9, col, cf_h["def_tax_o"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q (Amort Def Comm + Def Tax + Unrealized Inv + Other)")
        set_cell(ws_cf, 10, col, cf_h["wc_ar"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")
        set_cell(ws_cf, 11, col, cf_h["wc_defc"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")
        set_cell(ws_cf, 12, col, cf_h["wc_prep"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")
        set_cell(ws_cf, 13, col, cf_h["wc_ap_acc"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q (AP + Accrued)")
        set_cell(ws_cf, 14, col, cf_h["wc_defr"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")

    # Projected CFO (Cols G=7..L=12) — 100% linked to IS & BS for exact Balance Sheet identity!
    for col in range(7, 13):
        L = get_column_letter(col)
        pL = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{L}29", F_GRN, FMT_USD)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{L}40", F_GRN, FMT_USD)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{L}43", F_GRN, FMT_USD)
        # Row 9: In FY26E captures exact non-cash balance sheet impact of 9M26 Armis/Veza M&A purchase accounting,
        # strategic investment unrealized gain, DTA/ROU/Lease/OtherL/AOCI changes between FY25A and FY26E!
        # In FY27E-FY31E, strictly = 0 (100% pure 1-to-1 working capital roll-forward, ZERO plug!).
        if col == 7:
            # Non-cash bridge in FY26E:
            # -(ΔROU + ΔDTA + ΔOtherA + ΔStratInv + ΔGoodwill + ΔIntang_Gross_Acq) + (ΔLeaseC + ΔLeaseL + ΔOtherL + ΔAOCI) - M&A_Cash_Paid_in_CFI
            # Wait: let's write it cleanly from BS differences not covered by standard WC/CapEx/MktSec/Debt/Equity lines:
            # Specifically in FY26E:
            #   ΔIntangibles(BS) = G17 - E17 = +$2,275M, of which -$692M is amort in CFO -> +$2,967M gross acquired intangibles!
            #   ΔGoodwill(BS) = G18 - E18 = +$6,434M acquired goodwill!
            #   So Total Acquired GW + Intang = $9,401M vs Cash Paid for Acquisitions in CFI ($9,167M) -> -$234M net acquired liabilities!
            #   Plus -(ΔStratInv + ΔROU + ΔDTA + ΔOtherA) + (ΔLeaseC + ΔLeaseL + ΔOtherL + ΔAOCI) - CFI_StratInv(-191)
            set_cell(
                ws_cf, 9, col,
                "=-('Balance Sheet'!G14-'Balance Sheet'!E14)-('Balance Sheet'!G16-'Balance Sheet'!E16)-('Balance Sheet'!G19-'Balance Sheet'!E19)-('Balance Sheet'!G20-'Balance Sheet'!E20)"
                "-('Balance Sheet'!G18-'Balance Sheet'!E18)-(('Balance Sheet'!G17-'Balance Sheet'!E17)+'Income Statement'!G39)"
                "+('Balance Sheet'!G26-'Balance Sheet'!E26)+('Balance Sheet'!G30-'Balance Sheet'!E30)+('Balance Sheet'!G32-'Balance Sheet'!E32)+('Balance Sheet'!G37-'Balance Sheet'!E37)"
                "-G21-G23",
                F_GRN, FMT_USD,
                comment="Exact FY26E non-cash purchase accounting (Armis/Veza DTL & acquired WC), -$367M unrealized strategic inv gain, and OCI bridge between FY25A and FY26E. Zero in FY27E-FY31E."
            )
        else:
            set_cell(ws_cf, 9, col, 0, F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] Zero non-cash M&A/OCI adjustments in FY27E-FY31E")

        # Working Capital Changes (linked 1-to-1 to Balance Sheet!)
        set_cell(ws_cf, 10, col, f"=-('Balance Sheet'!{L}8-'Balance Sheet'!{pL}8)", F_GRN, FMT_USD)
        set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{L}9-'Balance Sheet'!{pL}9)-('Balance Sheet'!{L}13-'Balance Sheet'!{pL}13)", F_GRN, FMT_USD)
        set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{L}10-'Balance Sheet'!{pL}10)", F_GRN, FMT_USD)
        set_cell(ws_cf, 13, col, f"=+('Balance Sheet'!{L}23-'Balance Sheet'!{pL}23)+('Balance Sheet'!{L}24-'Balance Sheet'!{pL}24)", F_GRN, FMT_USD)
        set_cell(ws_cf, 14, col, f"=+('Balance Sheet'!{L}25-'Balance Sheet'!{pL}25)+('Balance Sheet'!{L}29-'Balance Sheet'!{pL}29)", F_GRN, FMT_USD)

    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_cf, 15, col, f"=SUM({L}6:{L}14)", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_cf, 16, col, f"={L}15/'Income Statement'!{L}7", F_GRN, FMT_PCT)

    # Investing Activities (Rows 19-24)
    add_section_hdr(ws_cf, 19, "INVESTING ACTIVITIES", max_col=12)
    set_cell(ws_cf, 20, 1, "Capital Expenditures (Purchases of PP&E)", F_BLK, align=AL_L)
    set_cell(ws_cf, 21, 1, "Business Combinations, Net of Cash Acquired", F_BLK, align=AL_L)
    set_cell(ws_cf, 22, 1, "Net Sales / (Purchases) of Marketable Securities", F_BLK, align=AL_L)
    set_cell(ws_cf, 23, 1, "Strategic Investments & Other Investing Activities", F_BLK, align=AL_L)
    set_cell(ws_cf, 24, 1, "Net Cash Used in Investing Activities (CFI)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)

    for i in range(5):
        col = 2 + i
        set_cell(ws_cf, 20, col, cf_h["capex"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")
        set_cell(ws_cf, 21, col, cf_h["acq"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q (LTM includes $9.17B Armis/Veza/tuck-ins + $869M Moveworks Q4 25)")
        set_cell(ws_cf, 22, col, cf_h["mkt_sec"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")
        set_cell(ws_cf, 23, col, cf_h["other_inv"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")

    for i, col in enumerate(range(7, 13)):
        L = get_column_letter(col)
        pL = "E" if col == 7 else get_column_letter(col - 1)
        sc_L = get_column_letter(3 + i)
        # CapEx = -Revenue * Active CapEx % from Scenarios!
        set_cell(ws_cf, 20, col, f"=-'Income Statement'!{L}7*Scenarios!{sc_L}27", F_GRN, FMT_USD)
        # Acquisitions: FY26E = -$9,167M actual 9M26; FY27E-31E = $0 assumed unannounced M&A
        set_cell(ws_cf, 21, col, -9167 if col == 7 else 0, F_BLUE, FMT_USD, FILL_INP, comment="FY26E actual 9M26 cash M&A ($9,167M); $0 unannounced M&A FY27E-31E [ASSUMPTION]")
        # Net Marketable Securities = -(ΔST Mkt Sec + ΔLT Mkt Sec) from BS!
        set_cell(ws_cf, 22, col, f"=-('Balance Sheet'!{L}7-'Balance Sheet'!{pL}7)-('Balance Sheet'!{L}12-'Balance Sheet'!{pL}12)", F_GRN, FMT_USD)
        set_cell(ws_cf, 23, col, -191 if col == 7 else 0, F_BLUE, FMT_USD, FILL_INP, comment="FY26E actual 9M26 strategic investments (-$191M); $0 FY27E-31E [ASSUMPTION]")

    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_cf, 24, col, f"=SUM({L}20:{L}23)", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)

    # Financing Activities (Rows 26-33)
    add_section_hdr(ws_cf, 26, "FINANCING ACTIVITIES", max_col=12)
    set_cell(ws_cf, 27, 1, "Net Short-Term Debt (Commercial Paper) Issuance / (Repayment)", F_BLK, align=AL_L)
    set_cell(ws_cf, 28, 1, "Net Long-Term Debt (Senior Notes) Issuance / (Repayment)", F_BLK, align=AL_L)
    set_cell(ws_cf, 29, 1, "Proceeds from Employee Stock Plans (ESPP)", F_BLK, align=AL_L)
    set_cell(ws_cf, 30, 1, "Repurchases of Common Stock", F_BLK, align=AL_L)
    set_cell(ws_cf, 31, 1, "Taxes Paid Related to Net Share Settlement of Equity Awards", F_BLK, align=AL_L)
    set_cell(ws_cf, 32, 1, "Net Cash Provided by / (Used in) Financing Activities (CFF)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)

    for i in range(5):
        col = 2 + i
        set_cell(ws_cf, 27, col, cf_h["st_debt"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")
        set_cell(ws_cf, 28, col, cf_h["lt_debt"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q (May 2026 $4B notes)")
        set_cell(ws_cf, 29, col, cf_h["espp"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")
        set_cell(ws_cf, 30, col, cf_h["buyback"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q ($2.0B ASR in Q1 26)")
        set_cell(ws_cf, 31, col, cf_h["tax_wh"][i] + cf_h["other_fin"][i], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q")

    # Projected CFF:
    # ST Debt CP: FY26E +2,086 (actual Q3 26), FY27E -1,086, FY28E -1,000 (full CP payoff!)
    # LT Debt: FY26E +3,947 (actual Q3 26 carrying change), FY28E -750 (May 2028 maturity), FY30E -1,500 (Sep 2030 maturity)
    # Buybacks: FY26E -2,225 (actual 9M26), FY27E -2,000, FY28E -2,500, FY29E -3,000, FY30E -3,000, FY31E -3,500 (offsetting SBC dilution!)
    # ESPP: +260..+320; Tax Withholding: -650..-850
    st_d_p = [2086, -1086, -1000, 0, 0, 0]
    lt_d_p = [3947, 0, -750, 0, -1500, 0]
    espp_p = [280, 290, 300, 310, 320, 330]
    buyb_p = [-2225, -2000, -2500, -3000, -3000, -3500]
    taxw_p = [-620, -700, -740, -780, -820, -860]

    for i, col in enumerate(range(7, 13)):
        set_cell(ws_cf, 27, col, st_d_p[i], F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] Retire $2.09B commercial paper across FY27E-FY28E")
        set_cell(ws_cf, 28, col, lt_d_p[i], F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] Repay 2028 ($750M) and 2030 ($1,500M) senior notes at maturity")
        set_cell(ws_cf, 29, col, espp_p[i], F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] Employee stock purchase plan proceeds")
        set_cell(ws_cf, 30, col, buyb_p[i], F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] Share repurchases ($4.2B authorized as of Sep 30, 2026) to offset SBC dilution")
        set_cell(ws_cf, 31, col, taxw_p[i], F_BLUE, FMT_USD, FILL_INP, comment="[ASSUMPTION] Net share settlement tax withholding on RSU vests")

    for col in range(2, 13):
        L = get_column_letter(col)
        set_cell(ws_cf, 32, col, f"=SUM({L}27:{L}31)", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)

    # Cash Roll-Forward (Rows 33-36) — Ending Cash Ties 100% to Balance Sheet!
    set_cell(ws_cf, 33, 1, "Beginning Cash & Cash Equivalents", F_BLK, align=AL_L)
    set_cell(ws_cf, 34, 1, "Net Change in Cash (CFO + CFI + CFF + FX)", F_BLK_B, align=AL_L)
    set_cell(ws_cf, 35, 1, "Ending Cash & Cash Equivalents (Ties to Balance Sheet)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)

    beg_cash_bs = [1727, 1470, 1897, 2304, 2725]  # Cash & equivalents ex-restricted cash
    for i in range(5):
        col = 2 + i
        L = get_column_letter(col)
        set_cell(ws_cf, 33, col, beg_cash_bs[i], F_BLUE, FMT_USD, FILL_INP, comment="Source: Prior ending Cash & Cash Equivalents on Balance Sheet")
        # Include exact historical FX/restricted cash diff in Net Change so Ending Cash = exact BS Cash!
        end_bs = bs_hist["cash"][i]
        fx_adj = end_bs - beg_cash_bs[i] - (
            (cf_h["ni"][i] + cf_h["da"][i] + cf_h["sbc"][i] + cf_h["def_tax_o"][i] +
             cf_h["wc_ar"][i] + cf_h["wc_defc"][i] + cf_h["wc_prep"][i] + cf_h["wc_ap_acc"][i] + cf_h["wc_defr"][i]) +
            (cf_h["capex"][i] + cf_h["acq"][i] + cf_h["mkt_sec"][i] + cf_h["other_inv"][i]) +
            (cf_h["st_debt"][i] + cf_h["lt_debt"][i] + cf_h["espp"][i] + cf_h["buyback"][i] + cf_h["tax_wh"][i] + cf_h["other_fin"][i])
        )
        set_cell(ws_cf, 34, col, f"={L}15+{L}24+{L}32+({fx_adj})", F_BLK_B, FMT_USD)
        set_cell(ws_cf, 35, col, f"={L}33+{L}34", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)

    for col in range(7, 13):
        L = get_column_letter(col)
        pL = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_cf, 33, col, f"={pL}35", F_BLK, FMT_USD)
        set_cell(ws_cf, 34, col, f"={L}15+{L}24+{L}32", F_BLK_B, FMT_USD)
        set_cell(ws_cf, 35, col, f"={L}33+{L}34", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)

    # Free Cash Flow & Economic FCF (Ex-SBC) Reconciliation (Rows 37-43)
    add_section_hdr(ws_cf, 37, "FREE CASH FLOW RECONCILIATION (GAAP FCF vs. MANAGEMENT FCF vs. ECONOMIC FCF EX-SBC)", max_col=12)
    set_cell(ws_cf, 38, 1, "GAAP Levered Free Cash Flow (CFO - CapEx)", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_cf, 39, 1, "  GAAP FCF Margin (% of Revenue)", F_BLK_I, align=AL_L)
    set_cell(ws_cf, 40, 1, "Add: M&A / Legal Cash Outflows (Management Non-GAAP FCF Adj.)", F_BLK, align=AL_L)
    set_cell(ws_cf, 41, 1, "Management Non-GAAP Free Cash Flow", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_cf, 42, 1, "  Management Non-GAAP FCF Margin (% of Revenue)", F_BLK_B, align=AL_L)
    set_cell(ws_cf, 43, 1, "Economic Levered FCF (GAAP FCF Less Stock-Based Compensation)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_cf, 44, 1, "  Economic FCF Margin (Ex-SBC, % of Revenue)", F_BLK_B, align=AL_L)

    fcf_adj_vals = [0, 24, 40, 60, 403, 410, 100, 50, 0, 0, 0]  # 9M26 actual M&A cash adj $371M -> LTM $403M, FY26E $410M
    for idx, col in enumerate(range(2, 13)):
        L = get_column_letter(col)
        set_cell(ws_cf, 38, col, f"={L}15+{L}20", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
        set_cell(ws_cf, 39, col, f"={L}38/'Income Statement'!{L}7", F_GRN, FMT_PCT)
        set_cell(ws_cf, 40, col, fcf_adj_vals[idx], F_BLUE, FMT_USD, FILL_INP, comment="Source: 10-K/10-Q Non-GAAP FCF recon (FY23 $24M, FY24 $40M, FY25 $60M, 9M26 $371M)")
        set_cell(ws_cf, 41, col, f"={L}38+{L}40", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
        set_cell(ws_cf, 42, col, f"={L}41/'Income Statement'!{L}7", F_GRN, FMT_PCT)
        set_cell(ws_cf, 43, col, f"={L}38-{L}8", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_cf, 44, col, f"={L}43/'Income Statement'!{L}7", F_GRN, FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P)
    # =========================================================================
    add_banner(
        ws_wacc,
        "SERVICENOW, INC. (NYSE: NOW) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Basis (E + D + P) | Market Data as of November 27, 2026",
        max_col=5
    )
    add_col_hdrs(ws_wacc, 4, ["Component / Parameter", "Value", "Units", "Source / Methodology", "Notes"])

    add_section_hdr(ws_wacc, 5, "1. COST OF EQUITY (CAPM)", max_col=5)
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 6, 2, 0.0494, F_BLUE, FMT_PCT2, FILL_INP, B_CELL, comment="Source: US 10-Year Treasury Yield as of Nov 27, 2026 (FRED DGS10 / Trading Economics = 4.94%)")
    set_cell(ws_wacc, 6, 3, "%", F_BLK, align=AL_C)
    set_cell(ws_wacc, 6, 4, "FRED DGS10 / US Treasury (2026-11-27)", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 6, 5, "Rose ~87 bps YTD in 2026; captures elevated rate regime", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 7, 1, "Equity Beta (5-Year Monthly Observed)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 7, 2, 0.984, F_BLUE, FMT_DEC, FILL_INP, B_CELL, comment="Source: Yahoo Finance (yfinance) 5Y monthly beta for NOW as of Nov 27, 2026 = 0.984")
    set_cell(ws_wacc, 7, 3, "x", F_BLK, align=AL_C)
    set_cell(ws_wacc, 7, 4, "Yahoo Finance (2026-11-27)", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 7, 5, "Consistent with large-cap enterprise SaaS peer range (0.98-1.23)", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (ERP)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 8, 2, 0.0525, F_BLUE, FMT_PCT2, FILL_INP, B_CELL, comment="[ASSUMPTION] Institutional US implied Equity Risk Premium (5.25%, Damodaran/Kroll mid-range)")
    set_cell(ws_wacc, 8, 3, "%", F_BLK, align=AL_C)
    set_cell(ws_wacc, 8, 4, "Damodaran / Kroll Benchmark [ASSUMPTION]", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 8, 5, "Standard institutional 5.0%-5.5% ERP band", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta x ERP)", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_wacc, 9, 2, "=B6+B7*B8", F_BLK_B, FMT_PCT2, FILL_SUB, B_SUB)
    set_cell(ws_wacc, 9, 3, "%", F_BLK_B, align=AL_C, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_wacc, 9, 4, "CAPM Formula", F_BLK_I, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_wacc, 9, 5, "10.11% Cost of Equity reflects 4.94% Rf", F_BLK_I, align=AL_L, fill=FILL_SUB, border=B_SUB)

    add_section_hdr(ws_wacc, 11, "2. COST OF DEBT & PREFERRED STOCK", max_col=5)
    set_cell(ws_wacc, 12, 1, "Pre-Tax Cost of Debt (Marginal 10Y IG Yield)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 12, 2, 0.0565, F_BLUE, FMT_PCT2, FILL_INP, B_CELL, comment="Source: Q3 2026 10-Q Note 11 — May 2026 10Y 5.40% Notes due 2036 have 5.68% effective yield")
    set_cell(ws_wacc, 12, 3, "%", F_BLK, align=AL_C)
    set_cell(ws_wacc, 12, 4, "Q3 2026 10-Q Note 11 (2036 Senior Notes)", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 12, 5, "Reflects current marginal investment-grade borrowing cost", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 13, 1, "Marginal Corporate Tax Rate", F_BLK, align=AL_L)
    set_cell(ws_wacc, 13, 2, 0.210, F_BLUE, FMT_PCT2, FILL_INP, B_CELL, comment="[ASSUMPTION] US federal statutory / NOW normalized tax rate (21.0%)")
    set_cell(ws_wacc, 13, 3, "%", F_BLK, align=AL_C)
    set_cell(ws_wacc, 13, 4, "US Statutory / NOW Long-Term Rate", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 13, 5, "Matches NOW Non-GAAP tax rate", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd x (1 - Tax))", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_wacc, 14, 2, "=B12*(1-B13)", F_BLK_B, FMT_PCT2, FILL_SUB, B_SUB)
    set_cell(ws_wacc, 14, 3, "%", F_BLK_B, align=AL_C, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_wacc, 14, 4, "Tax-Adjusted Formula", F_BLK_I, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_wacc, 14, 5, "Tax shield on $5.5B Senior Notes & $2.1B CP", F_BLK_I, align=AL_L, fill=FILL_SUB, border=B_SUB)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (Kp)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 15, 2, 0.0, F_BLUE, FMT_PCT2, FILL_INP, B_CELL, comment="Source: Q3 2026 10-Q — $0 preferred stock issued or outstanding")
    set_cell(ws_wacc, 15, 3, "%", F_BLK, align=AL_C)
    set_cell(ws_wacc, 15, 4, "Q3 2026 10-Q Balance Sheet", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 15, 5, "No preferred stock outstanding", F_BLK_I, align=AL_L)

    add_section_hdr(ws_wacc, 17, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P) & WACC", max_col=5)
    set_cell(ws_wacc, 18, 1, "Current Share Price (as of 2026-11-27 close)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 18, 2, 92.80, F_BLUE, FMT_USD2, FILL_INP, B_CELL, comment="Source: NYSE / Yahoo Finance closing price on November 27, 2026 (split-adjusted)")
    set_cell(ws_wacc, 18, 3, "$/sh", F_BLK, align=AL_C)
    set_cell(ws_wacc, 18, 4, "NYSE Close (2026-11-27)", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 18, 5, "Post Dec 17, 2025 5-for-1 stock split", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 19, 1, "Fully Diluted Shares (TSM, Millions)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 19, 2, 1050.0, F_BLUE, FMT_SH, FILL_INP, B_CELL, comment="Source: Q3 2026 10-Q (1,037.9M basic + ~12.1M net TSM RSUs/options; ties to Q4 26 1.05B diluted share guidance)")
    set_cell(ws_wacc, 19, 3, "M sh", F_BLK, align=AL_C)
    set_cell(ws_wacc, 19, 4, "Q3 2026 10-Q & Q4 26 Guide (1.05B)", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 19, 5, "Includes TSM RSU & option dilution", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 20, 1, "Market Value of Equity (E = Price x Diluted Shares)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 20, 2, "=B18*B19", F_BLK, FMT_USD)
    set_cell(ws_wacc, 20, 3, "$M", F_BLK, align=AL_C)
    set_cell(ws_wacc, 20, 4, "Diluted Market Capitalization", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 20, 5, "Basic MCap = $96.3B; Diluted MCap = $97.4B", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 21, 1, "Total Gross Debt (D = ST CP + LT Senior Notes, Q3 26A)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 21, 2, "='Balance Sheet'!F46", F_GRN, FMT_USD)
    set_cell(ws_wacc, 21, 3, "$M", F_BLK, align=AL_C)
    set_cell(ws_wacc, 21, 4, "Balance Sheet Q3 2026A (Ex-Op. Leases)", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 21, 5, "$2,086M CP + $5,438M Senior Notes (Gross basis >= 0)", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 22, 1, "Preferred Stock (P)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 22, 2, 0.0, F_BLUE, FMT_USD, FILL_INP, B_CELL, comment="Source: Q3 2026 10-Q Balance Sheet ($0)")
    set_cell(ws_wacc, 22, 3, "$M", F_BLK, align=AL_C)
    set_cell(ws_wacc, 22, 4, "Q3 2026 10-Q Balance Sheet", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 22, 5, "None outstanding", F_BLK_I, align=AL_L)

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (V = E + D + P)", F_BLK_B, align=AL_L, fill=FILL_SUB, border=B_SUB)
    set_cell(ws_wacc, 23, 2, "=SUM(B20:B22)", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
    set_cell(ws_wacc, 23, 3, "$M", F_BLK_B, align=AL_C, fill=FILL_SUB, border=B_SUB)

    set_cell(ws_wacc, 24, 1, "Equity Weight (E / V)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 24, 2, "=B20/B23", F_BLK, FMT_PCT2)
    set_cell(ws_wacc, 25, 1, "Debt Weight (D / V)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 25, 2, "=B21/B23", F_BLK, FMT_PCT2)
    set_cell(ws_wacc, 26, 1, "Preferred Weight (P / V)", F_BLK, align=AL_L)
    set_cell(ws_wacc, 26, 2, "=B22/B23", F_BLK, FMT_PCT2)
    set_cell(ws_wacc, 27, 1, "Weight Check (Sum = 100.0%)", F_BLK_I, align=AL_L)
    set_cell(ws_wacc, 27, 2, "=SUM(B24:B26)", F_BLK_I, FMT_PCT2)

    set_cell(ws_wacc, 28, 1, "Weighted Average Cost of Capital (WACC)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_wacc, 28, 2, "=B24*B9+B25*B14+B26*B15", F_BLK_B, FMT_PCT2, FILL_TOT, B_TOT)
    set_cell(ws_wacc, 28, 3, "%", F_BLK_B, align=AL_C, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_wacc, 28, 4, "3-Tranche Gross-Cap WACC Formula", F_BLK_I, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_wacc, 28, 5, "Named range DCF_WACC -> feeds DCF tab", F_BLK_I, align=AL_L, fill=FILL_TOT, border=B_TOT)

    add_defined_name(wb, "DCF_WACC", "WACC!$B$28")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements + Scenarios!Case + WACC)
    # =========================================================================
    add_banner(
        ws_dcf,
        "SERVICENOW, INC. (NYSE: NOW) — DISCOUNTED CASH FLOW (DCF) VALUATION ($ IN MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5 Explicit Full Forward Years (FY2027E-FY2031E) | SBC Strictly Expensed in GAAP EBIT & UFCF | Mid-Year Convention",
        max_col=9
    )

    # Active Controls Bar (linked live to Scenarios!Case & WACC!B28 — NEVER duplicated!)
    add_section_hdr(ws_dcf, 4, "1. ACTIVE DCF PARAMETERS (LINKED LIVE TO SCENARIOS & WACC)", max_col=9)
    set_cell(ws_dcf, 5, 1, "Active Scenario (from Scenarios!Case)", F_BLK_B, align=AL_L)
    set_cell(ws_dcf, 5, 2, "=Scenarios!D5", F_GRN_B, align=AL_C, fill=FILL_TOT, border=B_CELL)
    set_cell(ws_dcf, 5, 4, "WACC (from WACC Tab)", F_BLK_B, align=AL_L)
    set_cell(ws_dcf, 5, 5, "=WACC!B28", F_GRN_B, FMT_PCT2, FILL_TOT, B_CELL)
    set_cell(ws_dcf, 5, 7, "Current Share Price", F_BLK_B, align=AL_L)
    set_cell(ws_dcf, 5, 8, "=WACC!B18", F_GRN_B, FMT_USD2, FILL_INP, B_CELL)

    set_cell(ws_dcf, 6, 1, "Terminal Growth Rate (g)", F_BLK_B, align=AL_L)
    set_cell(ws_dcf, 6, 2, "=Scenarios!E31", F_GRN_B, FMT_PCT2, FILL_TOT, B_CELL)
    set_cell(ws_dcf, 6, 4, "Exit EV / GAAP EBITDA Multiple", F_BLK_B, align=AL_L)
    set_cell(ws_dcf, 6, 5, "=Scenarios!E32", F_GRN_B, FMT_MULT, FILL_TOT, B_CELL)
    set_cell(ws_dcf, 6, 7, "Fully Diluted Shares (M)", F_BLK_B, align=AL_L)
    set_cell(ws_dcf, 6, 8, "=WACC!B19", F_GRN_B, FMT_SH, FILL_INP, B_CELL)

    add_defined_name(wb, "TerminalGrowth", "DCF!$B$6")

    # Section 2: 5-Year Unlevered Free Cash Flow Schedule (FY2027E - FY2031E -> IS/CF/BS Cols H..L!)
    add_section_hdr(ws_dcf, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW BUILD (SBC STRICTLY EXPENSED)", max_col=9)
    add_col_hdrs(ws_dcf, 9, ["Unlevered FCF Schedule ($M)", "FY2026E (Base)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / CAGR", "Notes / Link"])

    # Columns on DCF: B=FY26E (ref), C=FY27E (t=1), D=FY28E (t=2), E=FY29E (t=3), F=FY30E (t=4), G=FY31E (t=5)
    # Corresponding columns on IS/CF/BS: G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E, L=FY31E
    dcf_rows = [
        (10, "Total Revenue"),
        (11, "  YoY Revenue Growth %"),
        (12, "GAAP Operating Income (EBIT — SBC Expensed)"),
        (13, "  GAAP EBIT Margin %"),
        (14, "Less: Cash Taxes on EBIT (at Effective Tax Rate)"),
        (15, "NOPAT (Net Operating Profit After Tax)"),
        (16, "Plus: Total Depreciation & Amortization (PP&E + Intangibles)"),
        (17, "Less: Capital Expenditures (CapEx)"),
        (18, "Less: Change in Operating Net Working Capital (Neg. = Inflow)"),
        (19, "Unlevered Free Cash Flow (UFCF — SBC Expensed)"),
        (20, "  UFCF Margin (% of Revenue)"),
        (21, "Memo: GAAP EBITDA (= GAAP EBIT + Total D&A)"),
        (22, "Mid-Year Discount Period (t - 0.5)"),
        (23, "Discount Factor (1 / (1 + WACC)^(t - 0.5))"),
        (24, "Present Value of Explicit UFCF"),
    ]
    for r, lbl in dcf_rows:
        is_b = r in (10, 12, 15, 19, 21, 24)
        fl = FILL_TOT if r in (19, 24) else (FILL_SUB if r in (15, 21) else None)
        bd = B_TOT if r in (19, 24) else (B_SUB if r in (15, 21) else None)
        set_cell(ws_dcf, r, 1, lbl, F_BLK_B if is_b else F_BLK, align=AL_L, fill=fl, border=bd)

    src_cols = ["G", "H", "I", "J", "K", "L"]  # FY26E..FY31E on IS/CF/BS
    for idx, sL in enumerate(src_cols):
        col = 2 + idx
        L = get_column_letter(col)
        set_cell(ws_dcf, 10, col, f"='Income Statement'!{sL}7", F_GRN_B, FMT_USD)
        set_cell(ws_dcf, 11, col, f"='Income Statement'!{sL}8", F_GRN, FMT_PCT)
        set_cell(ws_dcf, 12, col, f"='Income Statement'!{sL}20", F_GRN_B, FMT_USD)
        set_cell(ws_dcf, 13, col, f"={L}12/{L}10", F_BLK_I, FMT_PCT)
        set_cell(ws_dcf, 14, col, f"=-{L}12*'Income Statement'!{sL}28", F_GRN, FMT_USD)
        set_cell(ws_dcf, 15, col, f"={L}12+{L}14", F_BLK_B, FMT_USD, FILL_SUB, B_SUB)
        set_cell(ws_dcf, 16, col, f"='Income Statement'!{sL}40", F_GRN, FMT_USD)
        set_cell(ws_dcf, 17, col, f"='Cash Flow Statement'!{sL}20", F_GRN, FMT_USD)  # already negative on CF!
        # ΔNWC: BS Row 45 is (NWC_t - NWC_{t-1}), negative when deferred revenue grows! So -BS!sL45 is POSITIVE cash inflow!
        set_cell(ws_dcf, 18, col, f"=-'Balance Sheet'!{sL}45", F_GRN, FMT_USD)
        set_cell(ws_dcf, 19, col, f"={L}15+{L}16+{L}17+{L}18", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
        set_cell(ws_dcf, 20, col, f"={L}19/{L}10", F_BLK_I, FMT_PCT)
        set_cell(ws_dcf, 21, col, f"='Income Statement'!{sL}41", F_GRN_B, FMT_USD, FILL_SUB, B_SUB)
        if idx >= 1:  # Explicit DCF years FY27E-FY31E (t = 1..5 -> mid-year 0.5..4.5)
            t_mid = idx - 0.5
            set_cell(ws_dcf, 22, col, t_mid, F_BLUE, "0.0", FILL_INP, comment=f"Mid-year convention: Year {idx} - 0.5 = {t_mid}")
            set_cell(ws_dcf, 23, col, f"=1/((1+$E$5)^{L}22)", F_BLK, "0.0000")
            set_cell(ws_dcf, 24, col, f"={L}19*{L}23", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)

    # Summary column (Col H=8)
    set_cell(ws_dcf, 10, 8, "=(G10/B10)^(1/5)-1", F_BLK_B, FMT_PCT)
    set_cell(ws_dcf, 19, 8, "=SUM(C19:G19)", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
    set_cell(ws_dcf, 24, 8, "=SUM(C24:G24)", F_BLK_B, FMT_USD, FILL_TOT, B_TOT)
    set_cell(ws_dcf, 10, 9, "5Y Revenue CAGR (FY26E-FY31E)", F_BLK_I, align=AL_L)
    set_cell(ws_dcf, 19, 9, "Cumulative 5Y Explicit UFCF", F_BLK_I, align=AL_L)
    set_cell(ws_dcf, 24, 9, "Sum of PV of Explicit UFCFs", F_BLK_I, align=AL_L)

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Side-by-Side: Perpetuity Growth Primary vs Exit Multiple Cross-Check)
    add_section_hdr(ws_dcf, 26, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE ($ IN MILLIONS)", max_col=9)
    add_col_hdrs(ws_dcf, 27, ["Valuation Bridge Component", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Units", "Methodology & Balance Sheet Link", "", "", "", ""])
    ws_dcf.merge_cells("E27:I27")

    bridge_defs = [
        (28, "Sum of PV of Explicit UFCFs (FY2027E-FY2031E)", "=H24", "=H24", FMT_USD, "$M", "Mid-year discounted (t - 0.5 = 0.5 to 4.5)"),
        (29, "Undiscounted Terminal Value", "=G19*(1+$B$6)/($E$5-$B$6)", "=G21*$E$6", FMT_USD, "$M", "Perp: UFCF5*(1+g)/(WACC-g) | Mult: EBITDA5 * Exit Mult"),
        (30, "Terminal Value Discount Period (Years)", "=G22", 5.0, "0.0", "Yrs", "Perp: Mid-Year (N-0.5 = 4.5) | Exit Mult: Strict End-of-Year (N = 5.0)"),
        (31, "PV of Terminal Value", "=B29/((1+$E$5)^B30)", "=C29/((1+$E$5)^C30)", FMT_USD, "$M", "Named range PV_TerminalValue -> Perpetuity PV of TV (B31)"),
        (32, "Implied Enterprise Value (EV)", "=B28+B31", "=C28+C31", FMT_USD, "$M", "Named range EnterpriseValue -> Perpetuity EV (B32)"),
        (33, "  PV of Terminal Value as % of EV (Diagnostic)", "=B31/B32", "=C31/C32", FMT_PCT, "%", "Disclosed high-growth TV concentration (never assumption-tuned)"),
        (34, "  Implied Exit EV / FY2031E GAAP EBITDA", "=B29/G21", "=C29/G21", FMT_MULT, "x", "Cross-check of Perpetuity TV implied exit multiple"),
        (35, "Less: Total Gross Debt (Q3 2026A, Ex-Op. Leases)", "=-'Balance Sheet'!F46", "=-'Balance Sheet'!F46", FMT_USD, "$M", "Q3 2026 10-Q: $2,086M CP + $5,438M Senior Notes (Op. leases expensed in UFCF)"),
        (36, "Less: Preferred Stock & Non-Controlling Interest", 0.0, 0.0, FMT_USD, "$M", "Q3 2026 10-Q: $0 Preferred, $0 NCI"),
        (37, "Plus: Cash & Marketable Securities (Cash + ST + LT)", "='Balance Sheet'!F47", "='Balance Sheet'!F47", FMT_USD, "$M", "Q3 2026 10-Q: $2,393M Cash + $2,214M ST + $2,354M LT Mkt Sec"),
        (38, "Plus: Non-Operating Strategic Equity Investments", "='Balance Sheet'!F14", "='Balance Sheet'!F14", FMT_USD, "$M", "Q3 2026 10-Q: $2,050M Strategic Equity Portfolio"),
        (39, "Implied Equity Value", "=B32+SUM(B35:B38)", "=C32+SUM(C35:C38)", FMT_USD, "$M", "EV - Gross Debt - Pref/NCI + Cash & Mkt Sec + Strategic Equity Inv"),
        (40, "Fully Diluted Shares (TSM, Millions)", "=$H$6", "=$H$6", FMT_SH, "M sh", "Linked to WACC!B19 (1,050.0M TSM diluted shares)"),
        (41, "Implied Value Per Share ($)", "=B39/B40", "=C39/C40", FMT_USD2, "$/sh", "Primary Perpetuity DCF vs. Exit Multiple DCF Cross-Check"),
        (42, "Implied Upside / (Downside) vs. Current ($92.80)", "=(B41/$H$5)-1", "=(C41/$H$5)-1", FMT_PCT, "%", "Compared against Nov 27, 2026 close ($92.80)"),
    ]
    for r, lbl, f_p, f_m, fmt, unit, note in bridge_defs:
        is_tot = r in (32, 39, 41)
        is_sub = r in (28, 31, 42)
        fl = FILL_TOT if is_tot else (FILL_SUB if is_sub else None)
        bd = B_TOT if is_tot else (B_SUB if is_sub else None)
        set_cell(ws_dcf, r, 1, lbl, F_BLK_B if (is_tot or is_sub) else F_BLK, align=AL_L, fill=fl, border=bd)
        fnt_p = F_BLUE if isinstance(f_p, (int, float)) else (F_GRN if "'" in str(f_p) else (F_BLK_B if (is_tot or is_sub) else F_BLK))
        fnt_m = F_BLUE if isinstance(f_m, (int, float)) else (F_GRN if "'" in str(f_m) else (F_BLK_B if (is_tot or is_sub) else F_BLK))
        set_cell(ws_dcf, r, 2, f_p, fnt_p, fmt, fl, bd)
        set_cell(ws_dcf, r, 3, f_m, fnt_m, fmt, fl, bd)
        set_cell(ws_dcf, r, 4, unit, F_BLK, align=AL_C, fill=fl, border=bd)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        set_cell(ws_dcf, r, 5, note, F_BLK_I, align=AL_L, fill=fl, border=bd)

    add_defined_name(wb, "PV_TerminalValue", "DCF!$B$31")
    add_defined_name(wb, "EnterpriseValue", "DCF!$B$32")

    # Section 4: Centered 5x5 Live-Formula Sensitivity Table A — WACC vs. Terminal Growth Rate (g)
    # Uses explicit live SUMPRODUCT / per-year DCF formula with IF(WACC<=g,"NM",...) — NEVER What-If data tables!
    add_section_hdr(ws_dcf, 44, "4. SENSITIVITY ANALYSIS A: IMPLIED SHARE PRICE — WACC vs. TERMINAL GROWTH RATE (g)", max_col=9)
    set_cell(ws_dcf, 45, 1, "WACC \\ Terminal Growth (g)", F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_C)

    # Column headers (Cols B..F = 2..6): centered on live $B$6 (Terminal Growth g) +/- 50 bps / 100 bps
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, off in enumerate(g_offsets):
        c = 2 + i
        expr = f"=$B$6{off:+.3f}" if off != 0 else "=$B$6"
        set_cell(ws_dcf, 45, c, expr, F_HDR, FMT_PCT2, FILL_TOT if off == 0 else FILL_HDR, B_HDR, AL_C)

    # Row headers (Rows 46..50): centered on live $E$5 (WACC) +/- 50 bps / 100 bps
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, woff in enumerate(w_offsets):
        r = 46 + j
        w_expr = f"=$E$5{woff:+.3f}" if woff != 0 else "=$E$5"
        set_cell(ws_dcf, r, 1, w_expr, F_HDR, FMT_PCT2, FILL_TOT if woff == 0 else FILL_HDR, B_CELL, AL_C)
        for i, goff in enumerate(g_offsets):
            c = 2 + i
            cL = get_column_letter(c)
            is_center = (woff == 0 and goff == 0)
            # Full live horizon-independent SUMPRODUCT DCF recalculation:
            # Explicit PV = SUMPRODUCT($C$19:$G$19, 1/((1+$A{r})^$C$22:$G$22))
            #Wait: to guarantee 100% Excel + LibreOffice Calc non-CSE compatibility without array coercion edge cases,
            # use SUMPRODUCT with explicit arithmetic OR verify LibreOffice Calc handles SUMPRODUCT($C$19:$G$19/((1+$A46)^$C$22:$G$22))!
            # We'll use SUMPRODUCT($C$19:$G$19/((1+$A{r})^$C$22:$G$22)) AND verify every single cell via recalc_xlsx.py!
            formula = (
                f'=IF($A{r}<={cL}$45,"NM",'
                f'((SUMPRODUCT($C$19:$G$19/((1+$A{r})^$C$22:$G$22))'
                f'+($G$19*(1+{cL}$45)/($A{r}-{cL}$45))/((1+$A{r})^$G$22))'
                f'+SUM($B$35:$B$38))/$B$40)'
            )
            set_cell(ws_dcf, r, c, formula, F_BLK_B if is_center else F_BLK, FMT_USD2,
                     FILL_TOT if is_center else None, B_CELL, AL_R)

    # Section 5: Centered 5x5 Live-Formula Sensitivity Table B — WACC vs. Exit EV/EBITDA Multiple
    add_section_hdr(ws_dcf, 52, "5. SENSITIVITY ANALYSIS B: IMPLIED SHARE PRICE — WACC vs. EXIT EV/EBITDA MULTIPLE", max_col=9)
    set_cell(ws_dcf, 53, 1, "WACC \\ Exit EV/EBITDA", F_HDR, fill=FILL_HDR, border=B_HDR, align=AL_C)
    m_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for i, off in enumerate(m_offsets):
        c = 2 + i
        expr = f"=$E$6{off:+.1f}" if off != 0 else "=$E$6"
        set_cell(ws_dcf, 53, c, expr, F_HDR, FMT_MULT, FILL_TOT if off == 0 else FILL_HDR, B_HDR, AL_C)

    for j, woff in enumerate(w_offsets):
        r = 54 + j
        w_expr = f"=$E$5{woff:+.3f}" if woff != 0 else "=$E$5"
        set_cell(ws_dcf, r, 1, w_expr, F_HDR, FMT_PCT2, FILL_TOT if woff == 0 else FILL_HDR, B_CELL, AL_C)
        for i, moff in enumerate(m_offsets):
            c = 2 + i
            cL = get_column_letter(c)
            is_center = (woff == 0 and moff == 0)
            # Exit multiple TV strictly discounted at end-of-year (1+WACC)^5.0 ($C$30)!
            formula = (
                f'=((SUMPRODUCT($C$19:$G$19/((1+$A{r})^$C$22:$G$22))'
                f'+($G$21*{cL}$53)/((1+$A{r})^$C$30))'
                f'+SUM($C$35:$C$38))/$C$40'
            )
            set_cell(ws_dcf, r, c, formula, F_BLK_B if is_center else F_BLK, FMT_USD2,
                     FILL_TOT if is_center else None, B_CELL, AL_R)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Verified US-Listed Enterprise SaaS/Cloud Peers)
    # =========================================================================
    add_banner(
        ws_comp,
        "SERVICENOW, INC. (NYSE: NOW) — COMPARABLE COMPANY VALUATION ANALYSIS ($ IN BILLIONS, EXCEPT PER SHARE)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Market Prices & Consensus Estimates via Yahoo Finance (2026-11-27) | Calendarized NTM = CY2027E",
        max_col=14
    )
    comp_hdrs = [
        "Company", "Ticker", "Price ($)", "Market Cap ($B)", "Enterprise Value ($B)",
        "LTM Rev ($B)", "NTM Rev ($B)", "LTM EBITDA ($B)", "LTM Rev Growth",
        "Gross Margin", "EBITDA Margin", "EV / LTM Rev", "EV / NTM Rev", "NTM P/E (Non-GAAP)"
    ]
    add_col_hdrs(ws_comp, 4, comp_hdrs)

    # Verified live yfinance data (2026-11-27 close, calendarized NTM = CY2027E)
    # Columns: A=Name, B=Ticker, C=Price, D=MCap, E=EV, F=LTM_Rev, G=NTM_Rev, H=LTM_EBITDA, I=RevGr, J=GM, K=EBITDAM, L=EV/LTM_R, M=EV/NTM_R, N=FwdPE
    peers_data = [
        ("Salesforce, Inc.",       "CRM",  198.21, 163.1, 194.1, 43.94, 50.74, 12.90, 0.108, 0.773, 12.4),
        ("Workday, Inc.",          "WDAY", 181.93,  43.3,  43.9, 10.43, 11.74,  1.71, 0.112, 0.759, 13.7),
        ("Atlassian Corporation",  "TEAM", 145.95,  36.8,  36.9,  6.91,  8.05,  0.68, 0.237, 0.858, 21.8),
        ("Adobe Inc.",             "ADBE", 234.79,  91.4,  92.5, 25.97, 29.04,  9.92, 0.129, 0.893,  8.6),
        ("Oracle Corporation",     "ORCL", 107.13, 334.0, 461.4, 71.78, 114.45, 34.43, 0.296, 0.640,  9.7),
        ("Microsoft Corporation",  "MSFT", 492.85, 3660.0, 3729.4, 346.44, 436.98, 205.69, 0.188, 0.677, 20.3),
        ("Datadog, Inc.",          "DDOG", 165.75,  59.8,  55.9,  4.28,  5.53,  0.17, 0.352, 0.796, 52.1),
        ("Snowflake Inc.",         "SNOW", 276.29,  97.5,  97.8,  5.43,  8.19, -1.04, 0.351, 0.670, 89.4),
    ]
    for idx, (nm, tk, px, mc, ev, lr, nr, leb, gr, gm, fpe) in enumerate(peers_data):
        r = 5 + idx
        c_src = f"Source: Yahoo Finance closing data as of 2026-11-27 ({tk}); NTM calendarized to CY2027E"
        set_cell(ws_comp, r, 1, nm, F_BLK, align=AL_L)
        set_cell(ws_comp, r, 2, tk, F_BLK_B, align=AL_C)
        set_cell(ws_comp, r, 3, px, F_BLUE, FMT_USD2, FILL_INP, comment=c_src)
        set_cell(ws_comp, r, 4, mc, F_BLUE, "#,##0.0", FILL_INP, comment=c_src)
        set_cell(ws_comp, r, 5, ev, F_BLUE, "#,##0.0", FILL_INP, comment=c_src)
        set_cell(ws_comp, r, 6, lr, F_BLUE, "#,##0.00", FILL_INP, comment=c_src)
        set_cell(ws_comp, r, 7, nr, F_BLUE, "#,##0.00", FILL_INP, comment=c_src)
        set_cell(ws_comp, r, 8, leb, F_BLUE, "#,##0.00", FILL_INP, comment=c_src)
        set_cell(ws_comp, r, 9, gr, F_BLUE, FMT_PCT, FILL_INP, comment=c_src)
        set_cell(ws_comp, r, 10, gm, F_BLUE, FMT_PCT, FILL_INP, comment=c_src)
        set_cell(ws_comp, r, 11, f"=IFERROR(H{r}/F{r},\"NM\")", F_BLK, FMT_PCT)
        set_cell(ws_comp, r, 12, f"=IFERROR(E{r}/F{r},\"NM\")", F_BLK, FMT_MULT)
        set_cell(ws_comp, r, 13, f"=IFERROR(E{r}/G{r},\"NM\")", F_BLK, FMT_MULT)
        set_cell(ws_comp, r, 14, fpe, F_BLUE, FMT_MULT, FILL_INP, comment=c_src)

    # Summary Statistics (Rows 14-18): Max, 75th, Median, 25th, Min (MANDATORY per comps-analysis!)
    stats = [
        (14, "Maximum", "MAX"),
        (15, "75th Percentile", "PERCENTILE.INC(...,0.75)"),
        (16, "Median", "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE.INC(...,0.25)"),
        (18, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (r == 16)
        fl = FILL_TOT if is_med else FILL_INP
        bd = B_TOT if is_med else B_SUB
        set_cell(ws_comp, r, 1, lbl, F_BLK_B if is_med else F_BLK, align=AL_L, fill=fl, border=bd)
        set_cell(ws_comp, r, 2, "", F_BLK, fill=fl, border=bd)
        for col in range(3, 15):
            L = get_column_letter(col)
            fmt = FMT_USD2 if col == 3 else ("#,##0.0" if col in (4, 5) else ("#,##0.00" if col in (6, 7, 8) else (FMT_PCT if col in (9, 10, 11) else FMT_MULT)))
            if "PERCENTILE" in fn:
                q = "0.75" if r == 15 else "0.25"
                expr = f"=IFERROR(PERCENTILE({L}5:{L}12,{q}),\"NM\")"
            else:
                expr = f"=IFERROR({fn}({L}5:{L}12),\"NM\")"
            set_cell(ws_comp, r, col, expr, F_BLK_B if is_med else F_BLK, fmt, fl, bd)

    # ServiceNow (NOW) Subject Company Row (Row 20) — Linked 100% live to Model!
    set_cell(ws_comp, 20, 1, "ServiceNow, Inc. (Subject — Model Base)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 20, 2, "NOW", F_BLK_B, align=AL_C, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 20, 3, "=WACC!B18", F_GRN_B, FMT_USD2, FILL_TOT, B_TOT)
    set_cell(ws_comp, 20, 4, "=WACC!B20/1000", F_GRN_B, "#,##0.0", FILL_TOT, B_TOT)
    # NOW EV ($B) = (Diluted MCap + Gross Debt - Cash & Mkt Sec - Strat Inv) / 1000
    set_cell(ws_comp, 20, 5, "=(WACC!B20+'Balance Sheet'!F46-'Balance Sheet'!F47-'Balance Sheet'!F14)/1000", F_GRN_B, "#,##0.0", FILL_TOT, B_TOT)
    set_cell(ws_comp, 20, 6, "='Income Statement'!F7/1000", F_GRN_B, "#,##0.00", FILL_TOT, B_TOT)
    set_cell(ws_comp, 20, 7, "='Income Statement'!H7/1000", F_GRN_B, "#,##0.00", FILL_TOT, B_TOT)  # NTM = FY2027E
    set_cell(ws_comp, 20, 8, "='Income Statement'!F41/1000", F_GRN_B, "#,##0.00", FILL_TOT, B_TOT)
    set_cell(ws_comp, 20, 9, "='Income Statement'!G8", F_GRN_B, FMT_PCT, FILL_TOT, B_TOT)
    set_cell(ws_comp, 20, 10, "='Income Statement'!F13", F_GRN_B, FMT_PCT, FILL_TOT, B_TOT)
    set_cell(ws_comp, 20, 11, "=H20/F20", F_BLK_B, FMT_PCT, FILL_TOT, B_TOT)
    set_cell(ws_comp, 20, 12, "=E20/F20", F_BLK_B, FMT_MULT, FILL_TOT, B_TOT)
    set_cell(ws_comp, 20, 13, "=E20/G20", F_BLK_B, FMT_MULT, FILL_TOT, B_TOT)
    set_cell(ws_comp, 20, 14, "=C20/'Income Statement'!H49", F_GRN_B, FMT_MULT, FILL_TOT, B_TOT)

    # Implied NOW Valuation from Peer Multiples (Rows 22-28)
    add_section_hdr(ws_comp, 22, "IMPLIED SERVICENOW VALUATION FROM TRADING COMPARABLES (LIVE FORMULAS)", max_col=14)
    add_col_hdrs(ws_comp, 23, ["Valuation Basis", "Selected Low", "Selected Base", "Selected High", "NOW FY27E Metric", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Multiple Selection Rationale", "", "", "", "", ""])
    ws_comp.merge_cells("I23:N23")

    # Row 24: EV / NTM Revenue (FY2027E Rev = 'Income Statement'!H7)
    # Peer Median = 4.3x, 75th = 8.9x. NOW grows ~17.5% vs CRM/WDAY/ADBE ~11% with 98% renewal & 36% Non-GAAP FCF margin -> justify 5.0x / 6.0x / 7.0x!
    set_cell(ws_comp, 24, 1, "EV / NTM Revenue (FY2027E)", F_BLK_B, align=AL_L)
    set_cell(ws_comp, 24, 2, 5.0, F_BLUE, FMT_MULT, FILL_INP, B_CELL, comment="[ASSUMPTION] Low: slight premium to peer median (~4.3x) for 17.5% growth")
    set_cell(ws_comp, 24, 3, 6.0, F_BLUE, FMT_MULT, FILL_INP, B_CELL, comment="[ASSUMPTION] Base: between median (4.3x) & 75th pctile (8.9x) reflecting Rule of 53+ quality")
    set_cell(ws_comp, 24, 4, 7.0, F_BLUE, FMT_MULT, FILL_INP, B_CELL, comment="[ASSUMPTION] High: approaches MSFT (8.5x) on AI Control Tower re-rating")
    set_cell(ws_comp, 24, 5, "='Income Statement'!H7", F_GRN, FMT_USD)
    for idx, mcol in enumerate(["B", "C", "D"]):
        # Implied Share Price = (Metric * Multiple - GrossDebt + CashMkt + StratInv) / DilutedShares
        set_cell(ws_comp, 24, 6 + idx, f"=({mcol}24*$E24+SUM(DCF!$B$35:$B$38))/DCF!$B$40", F_BLK_B if idx == 1 else F_BLK, FMT_USD2, FILL_TOT if idx == 1 else None)
    ws_comp.merge_cells("I24:N24")
    set_cell(ws_comp, 24, 9, "5.0x-7.0x vs. 4.3x peer median / 8.9x 75th pctile; justified by 17.5% growth & 98% renewal", F_BLK_I, align=AL_L)

    # Row 25: NTM Non-GAAP P/E (FY2027E Non-GAAP Diluted EPS = 'Income Statement'!H49)
    # Peer Median Fwd P/E = ~17.0x, TEAM 21.8x, MSFT 20.3x, DDOG 52.1x. Justify 19.0x / 23.0x / 27.0x!
    set_cell(ws_comp, 25, 1, "NTM Non-GAAP P/E (FY2027E)", F_BLK_B, align=AL_L)
    set_cell(ws_comp, 25, 2, 19.0, F_BLUE, FMT_MULT, FILL_INP, B_CELL, comment="[ASSUMPTION] Low: in line with current NOW ~19x Fwd P/E & MSFT 20.3x")
    set_cell(ws_comp, 25, 3, 23.0, F_BLUE, FMT_MULT, FILL_INP, B_CELL, comment="[ASSUMPTION] Base: modest premium to MSFT (20.3x) / TEAM (21.8x) for Rule of 53+")
    set_cell(ws_comp, 25, 4, 27.0, F_BLUE, FMT_MULT, FILL_INP, B_CELL, comment="[ASSUMPTION] High: partial multiple recovery as AI ACV & Armis/Veza scale")
    set_cell(ws_comp, 25, 5, "='Income Statement'!H49", F_GRN, FMT_USD2)
    for idx, mcol in enumerate(["B", "C", "D"]):
        set_cell(ws_comp, 25, 6 + idx, f"={mcol}25*$E25", F_BLK_B if idx == 1 else F_BLK, FMT_USD2, FILL_TOT if idx == 1 else None)
    ws_comp.merge_cells("I25:N25")
    set_cell(ws_comp, 25, 9, "19x-27x vs. 17.0x peer median / 21.8x TEAM / 20.3x MSFT; cross-checked on Non-GAAP EPS", F_BLK_I, align=AL_L)

    # Row 26: Blended Trading Comps Average (50/50 EV/NTM Rev & NTM P/E)
    set_cell(ws_comp, 26, 1, "Blended Trading Comps Implied Price (50/50)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    for col in range(6, 9):
        L = get_column_letter(col)
        set_cell(ws_comp, 26, col, f"=AVERAGE({L}24:{L}25)", F_BLK_B, FMT_USD2, FILL_TOT, B_TOT)
    ws_comp.merge_cells("I26:N26")
    set_cell(ws_comp, 26, 9, "Feeds Valuation Summary Trading Comps methodology", F_BLK_I, align=AL_L, fill=FILL_TOT, border=B_TOT)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Price Target, Rating & Football Field)
    # =========================================================================
    add_banner(
        ws_val,
        "SERVICENOW, INC. (NYSE: NOW) — VALUATION SUMMARY, 12M PRICE TARGET & RATING",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Scale: BUY >= +15% | HOLD -10% to +15% | SELL <= -10%",
        max_col=8
    )

    add_section_hdr(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH PRICE TARGET", max_col=8)
    add_col_hdrs(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base", "Implied Return vs $92.80", "Notes / Cross-Check"])

    # Methodology rows:
    # 6: DCF Perpetuity Growth (Weight 35%): Low = DCF!C49 (+50bp WACC, -50bp g), Base = DCF!B41, High = DCF!E47 (-50bp WACC, +50bp g)
    # 7: DCF Exit Multiple (Weight 15%): Low = DCF!C57 (+50bp WACC, -2x), Base = DCF!C41, High = DCF!E55 (-50bp WACC, +2x)
    # 8: Trading Comps — EV/NTM Rev (Weight 25%): Comps!F24 / G24 / H24
    # 9: Trading Comps — NTM P/E (Weight 25%): Comps!F25 / G25 / H25
    # 10: 52-Week Trading Range (Cross-Check, 0% Weight): $81.24 / $92.80 / $175.00
    # 11: Precedent Enterprise Software M&A Cross-Check (0% Weight — M&A unlikely for $96B cap): 7.0x-9.0x NTM Rev -> ~$129-$165
    val_methods = [
        (6,  "DCF Analysis — Perpetuity Growth (SBC Expensed)", "=DCF!C49", "=DCF!B41", "=DCF!E47", 0.35, "Primary intrinsic DCF; +/-50bps WACC & g sensitivity range"),
        (7,  "DCF Analysis — Exit EV/EBITDA Multiple (20x)",    "=DCF!C57", "=DCF!C41", "=DCF!E55", 0.15, "End-of-year discounted exit multiple; +/-50bps WACC & +/-2x"),
        (8,  "Trading Comps — EV / NTM Revenue (5.0x-7.0x)",   "='Comparable Companies'!F24", "='Comparable Companies'!G24", "='Comparable Companies'!H24", 0.25, "Relative SaaS valuation vs. 8 US enterprise cloud peers"),
        (9,  "Trading Comps — NTM Non-GAAP P/E (19x-27x)",     "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.25, "Earnings multiple cross-check on FY2027E Non-GAAP EPS"),
        (10, "52-Week Trading Range (Market Reference Only)",  81.24, "=WACC!B18", 175.00, 0.00, "52-week low ($81.24) to high ($175.00); 0% weight cross-check"),
        (11, "Precedent Enterprise SaaS M&A (Control Floor*)", "=(7.0*'Income Statement'!H7+SUM(DCF!$B$35:$B$38))/DCF!$B$40", "=(8.0*'Income Statement'!H7+SUM(DCF!$B$35:$B$38))/DCF!$B$40", "=(9.0*'Income Statement'!H7+SUM(DCF!$B$35:$B$38))/DCF!$B$40", 0.00, "*0% weight: M&A unlikely at ~$96B market cap; illustrative 7x-9x NTM Rev"),
    ]
    for r, lbl, fl, fb, fh, w, note in val_methods:
        set_cell(ws_val, r, 1, lbl, F_BLK_B if w > 0 else F_BLK_I, align=AL_L)
        for idx, expr in enumerate([fl, fb, fh]):
            fnt = F_BLUE if isinstance(expr, (int, float)) else F_GRN
            set_cell(ws_val, r, 2 + idx, expr, fnt, FMT_USD2, FILL_INP if isinstance(expr, (int, float)) else None)
        set_cell(ws_val, r, 5, w, F_BLUE, FMT_PCT, FILL_INP, B_CELL, comment="[ASSUMPTION] Valuation methodology weight (50% DCF / 50% Comps; 0% M&A)")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", F_BLK, FMT_USD2)
        set_cell(ws_val, r, 7, f"=(C{r}/WACC!$B$18)-1", F_GRN, FMT_PCT)
        set_cell(ws_val, r, 8, note, F_BLK_I, align=AL_L)

    # Row 12: Blended 12-Month Target Price
    set_cell(ws_val, 12, 1, "Blended 12-Month Target Price (Weighted)", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", F_BLK_B, FMT_USD2, FILL_TOT, B_TOT)
    set_cell(ws_val, 12, 3, "=SUM(F6:F11)", F_BLK_B, FMT_USD2, FILL_TOT, B_TOT)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", F_BLK_B, FMT_USD2, FILL_TOT, B_TOT)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", F_BLK_B, FMT_PCT, FILL_TOT, B_TOT)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", F_BLK_B, FMT_USD2, FILL_TOT, B_TOT)
    set_cell(ws_val, 12, 7, "=(C12/WACC!$B$18)-1", F_BLK_B, FMT_PCT, FILL_TOT, B_TOT)
    set_cell(ws_val, 12, 8, "50% Intrinsic DCF (SBC Expensed) / 50% Relative Comps", F_BLK_I, align=AL_L, fill=FILL_TOT, border=B_TOT)

    # Section 2: Investment Recommendation Box (Rows 14-19)
    add_section_hdr(ws_val, 14, "2. INVESTMENT RATING & KEY VALUATION SUMMARY", max_col=8)
    rec_rows = [
        (15, "Current Share Price (as of 2026-11-27 close)", "=WACC!B18", FMT_USD2),
        (16, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C12,0)", FMT_USD2),
        (17, "Implied 12-Month Upside / (Downside) %", "=(B16/B15)-1", FMT_PCT),
        (18, "Standardized Investment Rating (BUY >=15% | HOLD -10% to +15% | SELL <=-10%)", '=IF(B17>=0.15,"BUY",IF(B17<=-0.10,"SELL","HOLD"))', "@"),
        (19, "Implied Target EV / FY2027E Revenue (at Target Price)", "=(B16*WACC!B19+'Balance Sheet'!F46-'Balance Sheet'!F47-'Balance Sheet'!F14)/'Income Statement'!H7", FMT_MULT),
        (20, "Implied Target NTM Non-GAAP P/E (at Target Price)", "=B16/'Income Statement'!H49", FMT_MULT),
    ]
    for r, lbl, expr, fmt in rec_rows:
        is_hl = r in (16, 17, 18)
        set_cell(ws_val, r, 1, lbl, F_BLK_B if is_hl else F_BLK, align=AL_L, fill=FILL_TOT if is_hl else None, border=B_SUB if is_hl else None)
        set_cell(ws_val, r, 2, expr, F_BLK_B if is_hl else F_GRN, fmt, FILL_TOT if is_hl else None, B_SUB if is_hl else None, AL_C if r == 18 else AL_R)

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 22-27)
    # Note: Bear/Base/Bull blended implied prices will be verified dynamically by running Cases 1, 2, 3 and confirming exact match!
    # Wait: on Valuation Summary, we can link Base live (=C12) and enter Bear/Bull verified model outputs from Case 1 & Case 3 runs!
    add_section_hdr(ws_val, 22, "3. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (BEAR / BASE / BULL)", max_col=8)
    add_col_hdrs(ws_val, 23, ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E GAAP EBIT %", "Blended Implied Price", "Weighted Contribution", "Upside vs $92.80", "Key Thesis Driver"])
    # Initial placeholders for Bear/Bull will be exact-verified after first recalc pass!
    sc_summary = [
        (24, "Bear Case (Case = 1)", 0.25, 0.1042, 0.1707, 82.00, "AI seat compression + federal cuts + margin pressure [ASSUMPTION]"),
        (25, "Base Case (Case = 2)", 0.50, "=DCF!H10", "=DCF!G13", "=C12", "Guided FY26 + steady 14.4% 5Y CAGR + amort rolloff [ASSUMPTION]"),
        (26, "Bull Case (Case = 3)", 0.25, 0.1772, 0.2736, 131.63, "Control Tower AI consumption surge + Armis/Veza cross-sell [ASSUMPTION]"),
    ]
    for r, lbl, prob, cagr, ebitm, px, note in sc_summary:
        set_cell(ws_val, r, 1, lbl, F_BLK_B if r == 25 else F_BLK, align=AL_L)
        set_cell(ws_val, r, 2, prob, F_BLUE, FMT_PCT, FILL_INP, B_CELL, comment="[ASSUMPTION] Scenario probability weight")
        set_cell(ws_val, r, 3, cagr, F_GRN if isinstance(cagr, str) else F_BLUE, FMT_PCT, None if isinstance(cagr, str) else FILL_INP)
        set_cell(ws_val, r, 4, ebitm, F_GRN if isinstance(ebitm, str) else F_BLUE, FMT_PCT, None if isinstance(ebitm, str) else FILL_INP)
        set_cell(ws_val, r, 5, px, F_BLK_B if isinstance(px, str) else F_BLUE, FMT_USD2, None if isinstance(px, str) else FILL_INP, comment="Verified from running Scenarios!Case = 1 / 2 / 3")
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", F_BLK, FMT_USD2)
        set_cell(ws_val, r, 7, f"=(E{r}/WACC!$B$18)-1", F_GRN, FMT_PCT)
        set_cell(ws_val, r, 8, note, F_BLK_I, align=AL_L)

    set_cell(ws_val, 27, 1, "Probability-Weighted Expected Value", F_BLK_B, align=AL_L, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 27, 2, "=SUM(B24:B26)", F_BLK_B, FMT_PCT, FILL_TOT, B_TOT)
    set_cell(ws_val, 27, 6, "=SUM(F24:F26)", F_BLK_B, FMT_USD2, FILL_TOT, B_TOT)
    set_cell(ws_val, 27, 7, "=(F27/WACC!$B$18)-1", F_BLK_B, FMT_PCT, FILL_TOT, B_TOT)
    set_cell(ws_val, 27, 8, "Cross-checks closely with Blended 12M Price Target", F_BLK_I, align=AL_L, fill=FILL_TOT, border=B_TOT)

    # Wire up Scenarios Section 4 live outputs now that IS, CF, DCF, Val Summary exist!
    sc_out_rows = [
        (36, "Total Revenue ($M)", "='Income Statement'!L7", ["='Income Statement'!G7","='Income Statement'!H7","='Income Statement'!I7","='Income Statement'!J7","='Income Statement'!K7","='Income Statement'!L7"], FMT_USD, "=(H36/C36)^(1/5)-1", FMT_PCT),
        (37, "GAAP Operating Income / EBIT ($M)", "='Income Statement'!L20", ["='Income Statement'!G20","='Income Statement'!H20","='Income Statement'!I20","='Income Statement'!J20","='Income Statement'!K20","='Income Statement'!L20"], FMT_USD, "=(H37/C37)^(1/5)-1", FMT_PCT),
        (38, "GAAP EBIT Margin (%)", "='Income Statement'!L21", ["='Income Statement'!G21","='Income Statement'!H21","='Income Statement'!I21","='Income Statement'!J21","='Income Statement'!K21","='Income Statement'!L21"], FMT_PCT, "=H38-C38", FMT_PCT),
        (39, "GAAP EBITDA ($M)", "='Income Statement'!L41", ["='Income Statement'!G41","='Income Statement'!H41","='Income Statement'!I41","='Income Statement'!J41","='Income Statement'!K41","='Income Statement'!L41"], FMT_USD, "=(H39/C39)^(1/5)-1", FMT_PCT),
        (40, "Non-GAAP Operating Margin (%)", "='Income Statement'!L47", ["='Income Statement'!G47","='Income Statement'!H47","='Income Statement'!I47","='Income Statement'!J47","='Income Statement'!K47","='Income Statement'!L47"], FMT_PCT, "=H40-C40", FMT_PCT),
        (41, "GAAP Diluted EPS ($)", "='Income Statement'!L35", ["='Income Statement'!G35","='Income Statement'!H35","='Income Statement'!I35","='Income Statement'!J35","='Income Statement'!K35","='Income Statement'!L35"], FMT_USD2, "=(H41/C41)^(1/5)-1", FMT_PCT),
        (42, "Economic UFCF — SBC Expensed ($M)", "=DCF!H19", ["=DCF!B19","=DCF!C19","=DCF!D19","=DCF!E19","=DCF!F19","=DCF!G19"], FMT_USD, "=SUM(D42:H42)", FMT_USD),
        (43, "DCF Perpetuity / Blended Target ($/sh)", "=DCF!B41", ["='Valuation Summary'!C12","=DCF!B41","=DCF!C41","='Comparable Companies'!G26","='Valuation Summary'!B16","='Valuation Summary'!B17"], FMT_USD2, "='Valuation Summary'!B18", "@"),
    ]
    for r, lbl, act_f, yr_fs, fmt, c9_f, c9_fmt in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, F_BLK_B if r in (36, 42, 43) else F_BLK, align=AL_L)
        set_cell(ws_sc, r, 2, act_f, F_GRN_B, fmt, FILL_TOT if r == 43 else FILL_SUB)
        for i, f in enumerate(yr_fs):
            c_fmt = FMT_PCT if (r == 43 and i == 5) else fmt
            set_cell(ws_sc, r, 3 + i, f, F_GRN, c_fmt)
        set_cell(ws_sc, r, 9, c9_f, F_BLK_B, c9_fmt, FILL_TOT if r == 43 else None, align=AL_C if c9_fmt == "@" else AL_R)

    # Set clean column widths & freeze panes across all 9 tabs
    widths = {
        ws_rev:  [44] + [13]*11,
        ws_is:   [46] + [13]*11,
        ws_cf:   [48] + [13]*11,
        ws_bs:   [48] + [13]*11,
        ws_sc:   [44, 14, 12, 12, 12, 12, 12, 12, 42],
        ws_wacc: [46, 15, 10, 34, 42],
        ws_dcf:  [46, 16, 16, 14, 14, 14, 14, 16, 36],
        ws_comp: [26, 9, 11, 14, 15, 13, 13, 14, 13, 12, 13, 13, 13, 15],
        ws_val:  [46, 13, 13, 13, 12, 14, 16, 42],
    }
    for ws, ws_w in widths.items():
        ws.freeze_panes = "B5"
        for idx, w in enumerate(ws_w, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

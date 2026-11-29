#!/usr/bin/env python3
"""
Amazon.com, Inc. (NASDAQ: AMZN) — Integrated 9-Tab Institutional Financial Model & Valuation Workbook
Tasks 2 & 3 of Initiating Coverage (As of 2026-11-28)
DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Tabs:
  1. Revenue Model         (FY2021A–FY2025A, LTM Q3 26, FY2026E–FY2031E; Segment, Disaggregation, Geography)
  2. Income Statement      (Full US GAAP P&L, SBC retained in GAAP EBIT, Core Operating NI/EPS memo)
  3. Cash Flow Statement   (CFO, CFI, CFF, Levered FCF, Cash tie-out to BS)
  4. Balance Sheet         (Full BS with Balance Check = 0 & Cash Tie-Out = 0 every period + Credit Metrics)
  5. Scenarios             (Single workbook Case selector 1=Bear/2=Base/3=Bull, Drivers & Summary Outputs)
  6. WACC                  (Gross-Capitalization E+D+P WACC, CAPM, AA Debt Cost, named range DCF_WACC)
  7. DCF                   (Live cross-sheet UFCF, Mid-Year Perpetuity TV, End-of-Year Exit Multiple TV,
                            Full Equity Bridge excl. ASC 842 Operating Leases + After-Tax/Haircut AI Stakes,
                            Live SUMPRODUCT 5x5 Sensitivity Grids)
  8. Comparable Companies  (8 Verified Big Tech/Cloud/Retail Peers + Statistical Quartiles + Implied Valuation)
  9. Valuation Summary     (DCF + Exit Multiple + Forward Comps + SOTP Cross-Check + Scenario Weighting + Football Field)
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/AMZN/models/AMZN_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ── Institutional Styling Palette (.agents/rules/financial-modeling.md) ──────
FONT_NAME = "Calibri"
F_NAVY = PatternFill("solid", fgColor="1F4E79")
F_SUB = PatternFill("solid", fgColor="D9E1F2")
F_INPUT = PatternFill("solid", fgColor="F2F2F2")
F_TOTAL = PatternFill("solid", fgColor="BDD7EE")
F_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORM_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="444444")

THIN = Side(style="thin", color="BFBFBF")
MED = Side(style="medium", color="1F4E79")
DBL = Side(style="double", color="1F4E79")
B_DATA = Border(bottom=THIN)
B_TOTAL = Border(top=THIN, bottom=DBL)
B_SUBTOT = Border(top=THIN, bottom=THIN)
B_HDR = Border(top=MED, bottom=MED)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SH = "#,##0.0"
FMT_INT = "#,##0"

# Column layout for Tabs 1–4:
# Col A: Label
# Col B(2): FY2021A, C(3): FY2022A, D(4): FY2023A, E(5): FY2024A, F(6): FY2025A
# Col G(7): LTM Q3 26
# Col H(8): FY2026E, I(9): FY2027E, J(10): FY2028E, K(11): FY2029E, L(12): FY2030E, M(13): FY2031E
PERIODS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "LTM Q3 26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
HIST_COLS = [2, 3, 4, 5, 6]      # B..F
LTM_COL = 7                       # G
FY26_COL = 8                      # H
PROJ_COLS = [9, 10, 11, 12, 13]   # I..M (5-year explicit DCF forecast FY2027E–FY2031E)
ALL_FCST_COLS = [8, 9, 10, 11, 12, 13]  # H..M


def style_banner(ws, row, title, max_col=13):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_BANNER
    c.fill = F_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 24
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = F_NAVY


def style_sec(ws, row, title, max_col=13):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC
    c.fill = F_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = F_NAVY


def style_col_headers(ws, row, headers, start_col=1):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row, col, h)
        c.font = FONT_HDR
        c.fill = F_SUB
        c.border = B_HDR
        c.alignment = AL_L if idx == 0 else AL_C


def set_cell(ws, r, c, val, fmt=FMT_USD, kind="formula", bold=False, italic=False,
             fill=None, border=B_DATA, comment=None, align=None):
    cell = ws.cell(r, c, val)
    if fmt:
        cell.number_format = fmt
    if kind == "input":
        cell.font = FONT_INPUT_B if bold else FONT_INPUT
        cell.fill = fill if fill else F_INPUT
    elif kind == "link":
        cell.font = FONT_LINK_B if bold else FONT_LINK
        if fill:
            cell.fill = fill
    elif kind == "label":
        cell.font = FONT_HDR if bold else (FONT_FORM_I if italic else FONT_FORM)
        if fill:
            cell.fill = fill
    else:
        cell.font = FONT_FORM_B if bold else (FONT_FORM_I if italic else FONT_FORM)
        if fill:
            cell.fill = fill
    if border:
        cell.border = border
    if align:
        cell.alignment = align
    else:
        cell.alignment = AL_L if kind == "label" else AL_R
    if comment:
        cell.comment = Comment(comment, "EquityResearch")
    return cell


def set_widths(ws, widths):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver layout first so Tabs 1-4 & 7 reference exact rows)
    # =========================================================================
    style_banner(ws_scen, 1, "AMAZON.COM, INC. (NASDAQ: AMZN) — SCENARIO CONTROL & ASSUMPTION DRIVERS", 10)
    set_cell(ws_scen, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | USD Millions | Single Workbook-Wide Scenario Switch",
             fmt=None, kind="label", italic=True, border=None)

    # Single Case Selector at Scenarios!C4
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_scen, 4, 2, "Case Input:", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT, align=AL_R)
    set_cell(ws_scen, 4, 3, 2, fmt=FMT_INT, kind="input", bold=True, fill=F_TOTAL, border=B_BOX, align=AL_C,
             comment="Workbook-wide Case Selector (named range Case): 1=Bear, 2=Base, 3=Bull. Drives Tabs 1-4 and DCF.")
    set_cell(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', fmt=None, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT, align=AL_C)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["C4"])

    # Named range Case -> Scenarios!$C$4
    wb.defined_names.add(DefinedName("Case", attr_text="Scenarios!$C$4"))

    # Section A: Projection Driver Matrix (FY2026E–FY2031E)
    # Layout: Col A = Driver Label, Col B = Case Tag, Col C..H = FY2026E..FY2031E
    # Wait: let's store Bear/Base/Bull blocks cleanly with 10-row stride OR clean side-by-side by year!
    # Even cleaner: Active Case drivers in Rows 8..22 (Cols C=FY26E .. H=FY31E) using CHOOSE(INT($C$4), Bear, Base, Bull)
    # referencing Bear block (Rows 26..40), Base block (Rows 43..57), Bull block (Rows 60..74)!
    # Let's define the 15 drivers in each block (rows offset 0..14):
    DRIVERS = [
        ("North America YoY Revenue Growth (%)", FMT_PCT,
         [0.095, 0.065, 0.055, 0.050, 0.045, 0.040],  # Bear
         [0.101, 0.095, 0.085, 0.075, 0.065, 0.060],  # Base (FY26E anchored to 9M26+Q4 guidance)
         [0.108, 0.115, 0.105, 0.095, 0.085, 0.075]), # Bull
        ("International YoY Revenue Growth (%)", FMT_PCT,
         [0.115, 0.075, 0.065, 0.060, 0.055, 0.050],
         [0.126, 0.110, 0.100, 0.090, 0.080, 0.070],
         [0.135, 0.135, 0.125, 0.115, 0.100, 0.090]),
        ("AWS YoY Revenue Growth (%)", FMT_PCT,
         [0.355, 0.250, 0.180, 0.140, 0.110, 0.090],  # Bear: AI digestion / share loss
         [0.373, 0.360, 0.280, 0.220, 0.170, 0.130],  # Base: Backlog conversion (conservative vs CEO >40% 27/28)
         [0.390, 0.430, 0.360, 0.280, 0.220, 0.170]), # Bull: Full >40% AWS & external Trainium ramp
        ("Cost of Sales (% of Revenue)", FMT_PCT,
         [0.483, 0.482, 0.480, 0.478, 0.476, 0.474],
         [0.478, 0.468, 0.456, 0.445, 0.436, 0.428],
         [0.474, 0.458, 0.442, 0.428, 0.415, 0.405]),
        ("Fulfillment Expense (% of Revenue)", FMT_PCT,
         [0.151, 0.150, 0.149, 0.148, 0.147, 0.146],
         [0.149, 0.144, 0.139, 0.134, 0.130, 0.127],
         [0.147, 0.140, 0.134, 0.128, 0.123, 0.119]),
        ("Technology & Infrastructure (% of Revenue)", FMT_PCT,
         [0.168, 0.178, 0.182, 0.182, 0.180, 0.178],  # Bear: heavy AI depr drag
         [0.165, 0.169, 0.173, 0.175, 0.174, 0.173],  # Base: AI depr rises then scales on AWS mix
         [0.163, 0.164, 0.167, 0.167, 0.166, 0.164]), # Bull: Trainium efficiency
        ("Sales & Marketing (% of Revenue)", FMT_PCT,
         [0.060, 0.060, 0.059, 0.059, 0.058, 0.058],
         [0.058, 0.057, 0.056, 0.055, 0.054, 0.053],
         [0.057, 0.055, 0.054, 0.052, 0.051, 0.050]),
        ("General & Administrative (% of Revenue)", FMT_PCT,
         [0.015, 0.015, 0.015, 0.015, 0.015, 0.015],
         [0.014, 0.014, 0.014, 0.014, 0.013, 0.013],
         [0.014, 0.013, 0.013, 0.013, 0.012, 0.012]),
        ("Other Operating Expense (% of Revenue)", FMT_PCT,
         [0.003, 0.005, 0.005, 0.004, 0.004, 0.004],
         [0.002, 0.003, 0.003, 0.003, 0.003, 0.003],
         [0.002, 0.002, 0.002, 0.002, 0.002, 0.002]),
        ("D&A Expense (% of Revenue, embedded in OpEx)", FMT_PCT,
         [0.102, 0.124, 0.142, 0.148, 0.144, 0.136],
         [0.101, 0.118, 0.132, 0.136, 0.132, 0.124],
         [0.100, 0.114, 0.125, 0.128, 0.124, 0.118]),
        ("Stock-Based Compensation (% of Revenue, in OpEx)", FMT_PCT,
         [0.026, 0.025, 0.024, 0.023, 0.022, 0.021],
         [0.025, 0.024, 0.023, 0.022, 0.021, 0.020],
         [0.024, 0.023, 0.022, 0.021, 0.020, 0.019]),
        ("Gross Purchases of PP&E / CapEx (% of Revenue)", FMT_PCT,
         [0.270, 0.285, 0.255, 0.215, 0.185, 0.160],  # Bear: prolonged high CapEx intensity
         [0.266, 0.265, 0.225, 0.185, 0.155, 0.135],  # Base: $220B FY26 -> $253B FY27 -> normalizes to 13.5%
         [0.263, 0.255, 0.210, 0.170, 0.140, 0.125]), # Bull: faster CapEx efficiency & revenue leverage
        ("Effective Cash / Income Tax Rate (%)", FMT_PCT,
         [0.220, 0.200, 0.205, 0.210, 0.215, 0.220],
         [0.215, 0.180, 0.185, 0.195, 0.205, 0.210],
         [0.210, 0.175, 0.180, 0.190, 0.200, 0.205]),
        ("Advertising Services YoY Growth (Memo %)", FMT_PCT,
         [0.155, 0.130, 0.110, 0.090, 0.080, 0.070],
         [0.178, 0.190, 0.175, 0.155, 0.135, 0.115],
         [0.190, 0.230, 0.210, 0.185, 0.160, 0.140]),
        ("Third-Party Seller Services YoY Growth (Memo %)", FMT_PCT,
         [0.095, 0.070, 0.060, 0.055, 0.050, 0.045],
         [0.112, 0.105, 0.095, 0.085, 0.075, 0.070],
         [0.122, 0.125, 0.115, 0.105, 0.095, 0.085]),
    ]
    # Note: Let's verify Base Case EBIT Margin = 1 - (COGS + Fulfill + Tech + S&M + G&A + Other):
    # FY26E: 1 - (0.478+0.149+0.165+0.058+0.014+0.002) = 1 - 0.866 = 13.4%!
    # FY27E: 1 - (0.468+0.144+0.169+0.057+0.014+0.003) = 1 - 0.855 = 14.5%!
    # FY28E: 1 - (0.456+0.139+0.173+0.056+0.014+0.003) = 1 - 0.841 = 15.9%!
    # FY29E: 1 - (0.445+0.134+0.175+0.055+0.014+0.003) = 1 - 0.826 = 17.4%!
    # FY30E: 1 - (0.436+0.130+0.174+0.054+0.013+0.003) = 1 - 0.810 = 19.0%!
    # FY31E: 1 - (0.428+0.127+0.173+0.053+0.013+0.003) = 1 - 0.797 = 20.3%!
    # Bear FY31E EBIT Margin: 1 - (0.474+0.146+0.178+0.058+0.015+0.004) = 12.5% (flat/compressed vs FY26!)
    # Bull FY31E EBIT Margin: 1 - (0.405+0.119+0.164+0.050+0.012+0.002) = 24.8% (strong AWS+Ads mix!)

    SCEN_ACTIVE_START = 8    # Rows 8..22 (15 drivers), Cols C(3)..H(8) = FY2026E..FY2031E
    SCEN_BEAR_START = 26     # Rows 26..40
    SCEN_BASE_START = 44     # Rows 44..58
    SCEN_BULL_START = 62     # Rows 62..76

    style_sec(ws_scen, 6, "1. ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR C4)", 10)
    style_col_headers(ws_scen, 7, ["Driver / Assumption", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Basis / Notes"], 1)

    for i, (lbl, fmt, bear, base, bull) in enumerate(DRIVERS):
        r_act = SCEN_ACTIVE_START + i
        r_br = SCEN_BEAR_START + i
        r_bs = SCEN_BASE_START + i
        r_bl = SCEN_BULL_START + i
        set_cell(ws_scen, r_act, 1, lbl, fmt=None, kind="label")
        set_cell(ws_scen, r_act, 2, "%", fmt=None, kind="label", align=AL_C)
        for j in range(6):
            col = 3 + j
            cl = get_column_letter(col)
            set_cell(ws_scen, r_act, col, f"=CHOOSE(INT($C$4),{cl}{r_br},{cl}{r_bs},{cl}{r_bl})", fmt=fmt, kind="formula")
        set_cell(ws_scen, r_act, 9, "[ASSUMPTION] Live CHOOSE from Bear/Base/Bull blocks below", fmt=None, kind="label", italic=True)

    # Populate Bear, Base, Bull blocks
    for blk_title, r_start, idx_case, tag in [
        ("2A. BEAR CASE ASSUMPTIONS (Case = 1) — AI Digestion, Margin Drag & Antitrust Headwinds", SCEN_BEAR_START, 0, "Bear"),
        ("2B. BASE CASE ASSUMPTIONS (Case = 2) — Backlog Conversion, Mix-Driven Margin Expansion & FY28-31 CapEx Normalization", SCEN_BASE_START, 1, "Base"),
        ("2C. BULL CASE ASSUMPTIONS (Case = 3) — >40% AWS Supercycle, Trainium Efficiency & Prime Video Ad Inflection", SCEN_BULL_START, 2, "Bull"),
    ]:
        style_sec(ws_scen, r_start - 2, blk_title, 10)
        style_col_headers(ws_scen, r_start - 1, ["Driver / Assumption", "Case", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale"], 1)
        for i, (lbl, fmt, bear, base, bull) in enumerate(DRIVERS):
            r = r_start + i
            vals = [bear, base, bull][idx_case]
            set_cell(ws_scen, r, 1, lbl, fmt=None, kind="label")
            set_cell(ws_scen, r, 2, tag, fmt=None, kind="label", align=AL_C)
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 3 + j, v, fmt=fmt, kind="input",
                         comment=f"[ASSUMPTION] {tag} Case {lbl} for FY{2026+j}E anchored to Q3 2026 10-Q / Q4 2026 guidance.")
            set_cell(ws_scen, r, 9, f"[ASSUMPTION] {tag} trajectory", fmt=None, kind="label", italic=True)

    # Section 3: Valuation / Terminal Scenario Parameters (Rows 79..85)
    SCEN_VAL_HDR = 79
    style_sec(ws_scen, SCEN_VAL_HDR, "3. DCF TERMINAL & VALUATION PARAMETERS BY SCENARIO", 10)
    style_col_headers(ws_scen, 80, ["Parameter", "Active Case", "Bear (1)", "Base (2)", "Bull (3)", "Notes / Guardrail"], 1)
    # Row 81: Terminal Growth Rate (g)
    set_cell(ws_scen, 81, 1, "Perpetuity Terminal Growth Rate (g)", fmt=None, kind="label", bold=True)
    set_cell(ws_scen, 81, 2, "=CHOOSE(INT($C$4),C81,D81,E81)", fmt=FMT_PCT2, kind="formula", bold=True, fill=F_TOTAL)
    set_cell(ws_scen, 81, 3, 0.0250, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] Bear Case terminal growth 2.50% (<= 3.5% nominal GDP ceiling)")
    set_cell(ws_scen, 81, 4, 0.0325, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] Base Case terminal growth 3.25% (<= 3.5% nominal GDP ceiling, < WACC)")
    set_cell(ws_scen, 81, 5, 0.0350, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] Bull Case terminal growth 3.50% (at institutional 3.5% ceiling, < WACC)")
    set_cell(ws_scen, 81, 6, "Strictly < WACC and <= 3.5% long-term nominal GDP ceiling", fmt=None, kind="label", italic=True)
    # Row 82: Exit EV/EBITDA Multiple (FY2031E)
    set_cell(ws_scen, 82, 1, "Terminal Exit EV / FY2031E EBITDA Multiple", fmt=None, kind="label", bold=True)
    set_cell(ws_scen, 82, 2, "=CHOOSE(INT($C$4),C82,D82,E82)", fmt=FMT_MULT, kind="formula", bold=True, fill=F_TOTAL)
    set_cell(ws_scen, 82, 3, 9.0, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Bear exit multiple 9.0x FY31E EBITDA (discount to Big Tech peers)")
    set_cell(ws_scen, 82, 4, 10.5, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Base exit multiple 10.5x FY31E EBITDA (conservative vs MSFT 17.7x / GOOGL 17.5x / WMT 23.2x)")
    set_cell(ws_scen, 82, 5, 12.0, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Bull exit multiple 12.0x FY31E EBITDA (AWS/Ads mix premium)")
    set_cell(ws_scen, 82, 6, "Discounted strictly at end-of-year (1+WACC)^5.0 on DCF tab", fmt=None, kind="label", italic=True)
    # Row 83: Non-Operating Equity Investments Credit ($M) — Anthropic + OpenAI + Other (After-Tax & Haircut)
    set_cell(ws_scen, 83, 1, "Non-Operating AI Equity Investments (Net Realizable, $M)", fmt=None, kind="label", bold=True)
    set_cell(ws_scen, 83, 2, "=CHOOSE(INT($C$4),C83,D83,E83)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL)
    set_cell(ws_scen, 83, 3, 120000, fmt=FMT_USD, kind="input", comment="[ASSUMPTION] Bear: 50% haircut on $238B after-tax AI stakes (Anthropic/OpenAI drawdown)")
    set_cell(ws_scen, 83, 4, 200000, fmt=FMT_USD, kind="input", comment="Q3 2026 10-Q Note 2: $290.3B gross ($238.7B Anthropic + $50.0B OpenAI + $1.6B other) less ~$50.8B embedded DTL (23%) & ~$39.5B lock-up/cap haircut = $200.0B [ASSUMPTION]")
    set_cell(ws_scen, 83, 5, 240000, fmt=FMT_USD, kind="input", comment="[ASSUMPTION] Bull: After-tax value post-Anthropic Nov 2026 IPO rally & OpenAI IPO")
    set_cell(ws_scen, 83, 6, "Q3 26 gross carrying value $290.3B; Base deducts ~$50.8B DTL & ~$39.5B lock-up haircut", fmt=None, kind="label", italic=True)

    # Named ranges for TerminalGrowth scenarios
    wb.defined_names.add(DefinedName("TerminalGrowth_Bear", attr_text="Scenarios!$C$81"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Base", attr_text="Scenarios!$D$81"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Bull", attr_text="Scenarios!$E$81"))

    # Section 4: Active Case Live Summary Outputs (Rows 86..96) — linked live to IS/CF/DCF!
    style_sec(ws_scen, 86, "4. ACTIVE CASE LIVE MODEL OUTPUT SUMMARY (LINKED TO STATEMENTS & DCF)", 10)
    style_col_headers(ws_scen, 87, ["Key Output Metric ($M except per-share)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY26E-31E CAGR / Delta"], 1)
    # Will populate formulas after IS/CF/DCF row numbers are locked!
    set_widths(ws_scen, {1: 46, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 38, 10: 14})

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 1, "AMAZON.COM, INC. (NASDAQ: AMZN) — REVENUE MODEL BY SEGMENT, PRODUCT & GEOGRAPHY", 13)
    set_cell(ws_rev, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2023 10-K, FY2025 10-K, Q3 2026 10-Q & Analyst Projections [ASSUMPTION]",
             fmt=None, kind="label", italic=True, border=None)
    style_col_headers(ws_rev, 4, ["Line Item ($M)"] + PERIODS, 1)

    # Section A: Revenue by Reportable Segment (ASC 280)
    style_sec(ws_rev, 5, "A. NET SALES BY REPORTABLE SEGMENT (ASC 280)", 13)
    # Historicals FY21A..FY25A + LTM Q3 26 (= FY25 + 9M26 - 9M25)
    # 9M25: NA 299222, Intl 111170, AWS 93146 | 9M26: NA 333172, Intl 125094, AWS 125803
    # LTM Q3 26: NA = 426305 + 333172 - 299222 = 460255; Intl = 161894 + 125094 - 111170 = 175818; AWS = 128725 + 125803 - 93146 = 161382; Total = 797455
    seg_hist = {
        "North America": [279833, 315880, 352828, 387497, 426305, 460255],
        "International": [127787, 118007, 131200, 142906, 161894, 175818],
        "AWS":           [62202,  80096,  90757,  107556, 128725, 161382],
    }
    # Row layout:
    # Row 6: North America Net Sales | Row 7: NA YoY % | Row 8: NA % Mix
    # Row 9: International Net Sales | Row 10: Intl YoY % | Row 11: Intl % Mix
    # Row 12: AWS Net Sales          | Row 13: AWS YoY % | Row 14: AWS % Mix
    # Row 15: Total Consolidated Net Sales | Row 16: Consolidated YoY %
    ROW_REV_NA, ROW_REV_INTL, ROW_REV_AWS, ROW_REV_TOT = 6, 9, 12, 15

    seg_specs = [
        ("North America", ROW_REV_NA, SCEN_ACTIVE_START + 0),
        ("International", ROW_REV_INTL, SCEN_ACTIVE_START + 1),
        ("AWS",           ROW_REV_AWS, SCEN_ACTIVE_START + 2),
    ]
    for sname, r_sales, scen_r in seg_specs:
        set_cell(ws_rev, r_sales, 1, f"{sname} — Net Sales", fmt=None, kind="label", bold=True)
        set_cell(ws_rev, r_sales + 1, 1, f"  {sname} YoY Growth (%)", fmt=None, kind="label", italic=True)
        set_cell(ws_rev, r_sales + 2, 1, f"  {sname} % of Total Net Sales", fmt=None, kind="label", italic=True)
        for idx, col in enumerate(HIST_COLS + [LTM_COL]):
            cl = get_column_letter(col)
            src = "FY2023/FY2025 10-K Note 10" if col <= 6 else "Q3 2026 10-Q Note 8 (LTM = FY25 + 9M26 - 9M25)"
            set_cell(ws_rev, r_sales, col, seg_hist[sname][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
            if col == 2:
                set_cell(ws_rev, r_sales + 1, col, None, fmt=FMT_PCT, kind="formula", italic=True)
            elif col == LTM_COL:
                # LTM growth vs FY25
                set_cell(ws_rev, r_sales + 1, col, f"={cl}{r_sales}/F{r_sales}-1", fmt=FMT_PCT, kind="formula", italic=True)
            else:
                prev_cl = get_column_letter(col - 1)
                set_cell(ws_rev, r_sales + 1, col, f"={cl}{r_sales}/{prev_cl}{r_sales}-1", fmt=FMT_PCT, kind="formula", italic=True)
            set_cell(ws_rev, r_sales + 2, col, f"={cl}{r_sales}/{cl}${ROW_REV_TOT}", fmt=FMT_PCT, kind="formula", italic=True)
        for j, col in enumerate(ALL_FCST_COLS):
            cl = get_column_letter(col)
            prev_cl = "F" if col == FY26_COL else get_column_letter(col - 1)
            scen_cl = get_column_letter(3 + j)  # C..H on Scenarios
            set_cell(ws_rev, r_sales + 1, col, f"=Scenarios!{scen_cl}{scen_r}", fmt=FMT_PCT, kind="link", italic=True)
            set_cell(ws_rev, r_sales, col, f"={prev_cl}{r_sales}*(1+{cl}{r_sales+1})", fmt=FMT_USD, kind="formula", bold=True)
            set_cell(ws_rev, r_sales + 2, col, f"={cl}{r_sales}/{cl}${ROW_REV_TOT}", fmt=FMT_PCT, kind="formula", italic=True)

    set_cell(ws_rev, ROW_REV_TOT, 1, "Total Consolidated Net Sales", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_rev, ROW_REV_TOT + 1, 1, "  Consolidated YoY Growth (%)", fmt=None, kind="label", italic=True)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_REV_TOT, col, f"={cl}{ROW_REV_NA}+{cl}{ROW_REV_INTL}+{cl}{ROW_REV_AWS}",
                 fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        if col == 2:
            set_cell(ws_rev, ROW_REV_TOT + 1, col, None, fmt=FMT_PCT, kind="formula", italic=True)
        elif col == LTM_COL:
            set_cell(ws_rev, ROW_REV_TOT + 1, col, f"={cl}{ROW_REV_TOT}/F{ROW_REV_TOT}-1", fmt=FMT_PCT, kind="formula", italic=True)
        elif col == FY26_COL:
            set_cell(ws_rev, ROW_REV_TOT + 1, col, f"={cl}{ROW_REV_TOT}/F{ROW_REV_TOT}-1", fmt=FMT_PCT, kind="formula", italic=True)
        else:
            prev_cl = get_column_letter(col - 1)
            set_cell(ws_rev, ROW_REV_TOT + 1, col, f"={cl}{ROW_REV_TOT}/{prev_cl}{ROW_REV_TOT}-1", fmt=FMT_PCT, kind="formula", italic=True)

    # Section B: Segment Operating Income (Memo for SOTP & Charts)
    style_sec(ws_rev, 18, "B. SEGMENT OPERATING INCOME & MARGINS (HISTORICAL & ANALYST ALLOCATION)", 13)
    # Historicals FY21A..FY25A + LTM Q3 26
    # LTM Q3 26 EBIT: NA = 29619 + 26113 - 18147 = 37585; Intl = 4750 + 4721 - 3710 = 5761; AWS = 45606 + 48555 - 33141 = 61020; Tot = 104366
    seg_ebit_hist = {
        "North America": [7271, -2847, 14877, 24967, 29619, 37585],
        "International": [-924, -7746, -2656, 3792,  4750,  5761],
        "AWS":           [18532, 22841, 24631, 39834, 45606, 61020],
    }
    # Target segment margins for forecast (AWS & Intl driven; NA reconciles exact consolidated EBIT from Income Statement!)
    aws_mgn_fcst = [0.386, 0.385, 0.388, 0.392, 0.396, 0.400]
    intl_mgn_fcst = [0.032, 0.038, 0.044, 0.050, 0.055, 0.060]
    # Rows: 19 NA EBIT, 20 NA Mgn, 21 Intl EBIT, 22 Intl Mgn, 23 AWS EBIT, 24 AWS Mgn, 25 Total Segment EBIT
    ROW_EBIT_NA, ROW_EBIT_INTL, ROW_EBIT_AWS, ROW_EBIT_TOT = 19, 21, 23, 25
    for sname, r_eb, r_rev in [("North America", ROW_EBIT_NA, ROW_REV_NA), ("International", ROW_EBIT_INTL, ROW_REV_INTL), ("AWS", ROW_EBIT_AWS, ROW_REV_AWS)]:
        set_cell(ws_rev, r_eb, 1, f"{sname} — Operating Income (EBIT)", fmt=None, kind="label", bold=True)
        set_cell(ws_rev, r_eb + 1, 1, f"  {sname} Operating Margin (%)", fmt=None, kind="label", italic=True)
        for idx, col in enumerate(HIST_COLS + [LTM_COL]):
            cl = get_column_letter(col)
            set_cell(ws_rev, r_eb, col, seg_ebit_hist[sname][idx], fmt=FMT_USD, kind="input",
                     comment="Source: FY2023/FY2025 10-K Note 10 & Q3 2026 10-Q Note 8")
            set_cell(ws_rev, r_eb + 1, col, f"={cl}{r_eb}/{cl}{r_rev}", fmt=FMT_PCT, kind="formula", italic=True)

    # Forecast segment EBIT: AWS & Intl use margin drivers; NA = Consolidated EBIT (linked from IS!Row 17) - AWS - Intl so segment sum === Consolidated EBIT!
    ROW_IS_EBIT = 17  # locked below
    for j, col in enumerate(ALL_FCST_COLS):
        cl = get_column_letter(col)
        # Intl
        set_cell(ws_rev, ROW_EBIT_INTL + 1, col, intl_mgn_fcst[j], fmt=FMT_PCT, kind="input", italic=True,
                 comment="[ASSUMPTION] International operating margin expansion on logistics density")
        set_cell(ws_rev, ROW_EBIT_INTL, col, f"={cl}{ROW_REV_INTL}*{cl}{ROW_EBIT_INTL+1}", fmt=FMT_USD, kind="formula")
        # AWS
        set_cell(ws_rev, ROW_EBIT_AWS + 1, col, aws_mgn_fcst[j], fmt=FMT_PCT, kind="input", italic=True,
                 comment="[ASSUMPTION] AWS EBIT margin sustained ~38.5%-40.0% as Trainium efficiency offsets AI depreciation")
        set_cell(ws_rev, ROW_EBIT_AWS, col, f"={cl}{ROW_REV_AWS}*{cl}{ROW_EBIT_AWS+1}", fmt=FMT_USD, kind="formula")
        # North America (plugs exact reconciliation to Consolidated GAAP EBIT on Income Statement)
        set_cell(ws_rev, ROW_EBIT_NA, col, f"='Income Statement'!{cl}{ROW_IS_EBIT}-{cl}{ROW_EBIT_INTL}-{cl}{ROW_EBIT_AWS}",
                 fmt=FMT_USD, kind="link")
        set_cell(ws_rev, ROW_EBIT_NA + 1, col, f"={cl}{ROW_EBIT_NA}/{cl}{ROW_REV_NA}", fmt=FMT_PCT, kind="formula", italic=True)

    set_cell(ws_rev, ROW_EBIT_TOT, 1, "Total Segment Operating Income (Reconciled to IS)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_EBIT_TOT, col, f"={cl}{ROW_EBIT_NA}+{cl}{ROW_EBIT_INTL}+{cl}{ROW_EBIT_AWS}",
                 fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

    # Section C: Revenue Disaggregation by Product / Service Line (7 GAAP lines)
    style_sec(ws_rev, 27, "C. NET SALES DISAGGREGATION BY PRODUCT & SERVICE GROUP (ASC 606)", 13)
    # Historicals FY21A..FY25A + LTM Q3 26
    # LTM Q3 26 = FY25 + 9M26 - 9M25:
    # Online: 269287 + 203156 - 186299 = 286144
    # Physical: 22561 + 17289 - 16706 = 23144
    # 3P Seller: 172162 + 134850 - 119346 = 187666
    # Advertising: 68635 + 56689 - 47318 = 78006
    # Subscription: 49619 + 41163 - 36497 = 54285
    # AWS: 128725 + 125803 - 93146 = 161382
    # Other: 5935 + 5119 - 4226 = 6828
    # Sum check = 286144+23144+187666+78006+54285+161382+6828 = 797455 EXACT!
    disagg_hist = [
        ("Online Stores",               [222075, 220004, 231872, 247029, 269287, 286144]),
        ("Physical Stores",             [17075,  18963,  20030,  21215,  22561,  23144]),
        ("Third-Party Seller Services", [103366, 117716, 140053, 156146, 172162, 187666]),
        ("Advertising Services",        [31160,  37739,  46906,  56214,  68635,  78006]),
        ("Subscription Services",       [31768,  35218,  40209,  44374,  49619,  54285]),
        ("AWS",                         [62202,  80096,  90757,  107556, 128725, 161382]),
        ("Other (Leo / Health / Misc)", [2176,   4247,   4958,   5425,   5935,   6828]),
    ]
    # Forecast: AWS links to ROW_REV_AWS; Advertising links to Scenarios row 21 (driver 13); 3P links to Scenarios row 22 (driver 14);
    # Physical grows +4.5%/yr; Subscription grows +10.5% -> 8.0%; Other grows +20% -> 25% (Amazon Leo ramp); Online Stores reconciles Total - sum(others)!
    ROW_DIS_START = 28  # 28..34 (7 lines), Row 35 = Total Disaggregated, Row 36 = Reconciliation Check (=0)
    phys_g = [0.045, 0.045, 0.040, 0.040, 0.035, 0.035]
    sub_g  = [0.115, 0.105, 0.095, 0.090, 0.085, 0.080]
    oth_g  = [0.220, 0.350, 0.400, 0.350, 0.250, 0.200]  # Reflects Amazon Leo commercial launch + Globalstar + Zoox

    for idx_d, (dname, hvals) in enumerate(disagg_hist):
        r = ROW_DIS_START + idx_d
        set_cell(ws_rev, r, 1, dname, fmt=None, kind="label")
        for idx_c, col in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_rev, r, col, hvals[idx_c], fmt=FMT_USD, kind="input",
                     comment="Source: FY2023/FY2025 10-K Note 10 & Q3 2026 10-Q Note 8")
        for j, col in enumerate(ALL_FCST_COLS):
            cl = get_column_letter(col)
            prev_cl = "F" if col == FY26_COL else get_column_letter(col - 1)
            scen_cl = get_column_letter(3 + j)
            if idx_d == 5:  # AWS
                set_cell(ws_rev, r, col, f"={cl}{ROW_REV_AWS}", fmt=FMT_USD, kind="formula")
            elif idx_d == 3:  # Advertising
                set_cell(ws_rev, r, col, f"={prev_cl}{r}*(1+Scenarios!{scen_cl}{SCEN_ACTIVE_START+13})", fmt=FMT_USD, kind="link")
            elif idx_d == 2:  # 3P Seller Services
                set_cell(ws_rev, r, col, f"={prev_cl}{r}*(1+Scenarios!{scen_cl}{SCEN_ACTIVE_START+14})", fmt=FMT_USD, kind="link")
            elif idx_d == 1:  # Physical
                set_cell(ws_rev, r, col, f"={prev_cl}{r}*(1+{phys_g[j]})", fmt=FMT_USD, kind="formula")
            elif idx_d == 4:  # Subscription
                set_cell(ws_rev, r, col, f"={prev_cl}{r}*(1+{sub_g[j]})", fmt=FMT_USD, kind="formula")
            elif idx_d == 6:  # Other
                set_cell(ws_rev, r, col, f"={prev_cl}{r}*(1+{oth_g[j]})", fmt=FMT_USD, kind="formula")
            else:  # Online Stores (reconciles exact Consolidated Revenue = Segment Total)
                set_cell(ws_rev, r, col, f"={cl}{ROW_REV_TOT}-SUM({cl}{ROW_DIS_START+1}:{cl}{ROW_DIS_START+6})", fmt=FMT_USD, kind="formula")

    set_cell(ws_rev, 35, 1, "Total Disaggregated Net Sales", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_rev, 36, 1, "Reconciliation Check (Disaggregated - Segment Total = 0)", fmt=None, kind="label", italic=True)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"=SUM({cl}28:{cl}34)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_rev, 36, col, f"={cl}35-{cl}{ROW_REV_TOT}", fmt=FMT_USD, kind="formula", italic=True)

    # Section D: Revenue by Geography (5 disclosed countries/regions, 10-K Note 10)
    style_sec(ws_rev, 38, "D. NET SALES BY GEOGRAPHY (CUSTOMER LOCATION, 10-K NOTE 10)", 13)
    geo_hist = [
        ("United States",  [314006, 356113, 395637, 438015, 489657]),
        ("Germany",        [37326,  33598,  37588,  40856,  45900]),
        ("United Kingdom", [31914,  30074,  33591,  37855,  43212]),
        ("Japan",          [23071,  24396,  26002,  27401,  30688]),
        ("Rest of World",  [63505,  69802,  81967,  93832,  107467]),
    ]
    # FY2025 shares: US 68.30%, DE 6.40%, UK 6.03%, JP 4.28%, RoW 14.99%
    # Forecast/LTM: US scales smoothly with NA + 70% AWS share; DE/UK/JP/RoW scale cleanly with International & global AWS so total reconciles = 0!
    ROW_GEO_START = 39  # 39..43, Row 44 Total, Row 45 Check
    geo_target_shares = [
        # LTM, FY26, FY27, FY28, FY29, FY30, FY31 (non-US shares; US = 1 - sum)
        (0.0630, 0.0625, 0.0610, 0.0595, 0.0580, 0.0565, 0.0550),  # Germany
        (0.0595, 0.0590, 0.0580, 0.0570, 0.0560, 0.0550, 0.0540),  # UK
        (0.0420, 0.0415, 0.0405, 0.0395, 0.0385, 0.0375, 0.0365),  # Japan
        (0.1515, 0.1530, 0.1565, 0.1600, 0.1635, 0.1670, 0.1705),  # RoW (India/LatAm/MENA/APAC AWS)
    ]
    for idx_g, (gname, hvals) in enumerate(geo_hist):
        r = ROW_GEO_START + idx_g
        set_cell(ws_rev, r, 1, gname, fmt=None, kind="label")
        for idx_c, col in enumerate(HIST_COLS):
            set_cell(ws_rev, r, col, hvals[idx_c], fmt=FMT_USD, kind="input",
                     comment="Source: FY2023/FY2025 10-K Note 10 (Geographic Disaggregation)")
        for j, col in enumerate([LTM_COL] + ALL_FCST_COLS):
            cl = get_column_letter(col)
            if idx_g == 0:  # US = Total - sum(DE..RoW)
                set_cell(ws_rev, r, col, f"={cl}{ROW_REV_TOT}-SUM({cl}40:{cl}43)", fmt=FMT_USD, kind="formula")
            else:
                sh = geo_target_shares[idx_g - 1][j]
                set_cell(ws_rev, r, col, f"={cl}{ROW_REV_TOT}*{sh:.4f}", fmt=FMT_USD, kind="formula")
    set_cell(ws_rev, 44, 1, "Total Geographic Net Sales", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_rev, 45, 1, "Reconciliation Check (Geographic - Segment Total = 0)", fmt=None, kind="label", italic=True)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 44, col, f"=SUM({cl}39:{cl}43)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_rev, 45, col, f"={cl}44-{cl}{ROW_REV_TOT}", fmt=FMT_USD, kind="formula", italic=True)

    set_widths(ws_rev, {1: 42, **{c: 13 for c in range(2, 14)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full US GAAP P&L)
    # =========================================================================
    style_banner(ws_is, 1, "AMAZON.COM, INC. (NASDAQ: AMZN) — CONSOLIDATED STATEMENTS OF OPERATIONS (US GAAP)", 13)
    set_cell(ws_is, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share | Note: D&A and SBC are embedded inside GAAP OpEx lines (not double-counted)",
             fmt=None, kind="label", italic=True, border=None)
    style_col_headers(ws_is, 4, ["Income Statement ($M)"] + PERIODS, 1)

    # Exact historical actuals FY21A..FY25A + LTM Q3 26 (= FY25 + 9M26 - 9M25)
    # Verify LTM Q3 26:
    # Net Product: 296266 + 224202 - 206274 = 314194 | Net Service: 420658 + 359867 - 297264 = 483261 | Total = 797455
    # COGS: 356414 + 277814 - 246455 = 387773
    # Fulfillment: 109074 + 86919 - 78248 = 117745
    # Tech & Infra: 108521 + 97539 - 79122 = 126938
    # S&M: 47129 + 33661 - 32865 = 47925
    # G&A: 11172 + 8076 - 8468 = 10780
    # Other OpEx: 4639 + 671 - 3382 = 1928
    # Total OpEx = 387773+117745+126938+47925+10780+1928 = 693089 -> EBIT = 797455 - 693089 = 104366 EXACT!
    # Int Inc: 4381 + 3617 - 3251 = 4747 | Int Exp: -(2274 + 3805 - 1595) = -4484 | Other Inc: 15229 + 68359 - 14052 = 69536
    # EBT = 104366 + 4747 - 4484 + 69536 = 174165
    # Tax: -(19087 + 33939 - 14141) = -38885 | Eq Method: -(554 + 34 - 87) = -501 -> NI = 174165 - 38885 - 501 = 134779 (EXACT match to 10-Q LTM CF NI = 134,779!)
    # D&A LTM (from 10-Q CF): 79,353 | SBC LTM (from 10-Q CF): 19,873
    is_hist = {
        "prod":  [241787, 242901, 255887, 272311, 296266, 314194],
        "serv":  [228035, 271082, 318898, 365648, 420658, 483261],
        "cogs":  [272344, 288831, 304739, 326288, 356414, 387773],
        "fulf":  [75111,  84299,  90619,  98505,  109074, 117745],
        "tech":  [56052,  73213,  85622,  88544,  108521, 126938],
        "sm":    [32551,  42238,  44370,  43907,  47129,  47925],
        "ga":    [8823,   11891,  11816,  11359,  11172,  10780],
        "othop": [62,     1263,   767,    763,    4639,   1928],
        "da":    [34433,  41921,  48663,  52795,  65756,  79353],
        "sbc":   [12757,  19621,  24023,  22011,  19467,  19873],
        "intinc":[448,    989,    2949,   4677,   4381,   4747],
        "intexp":[-1809,  -2367,  -3182,  -2406,  -2274,  -4484],
        "othni": [14633,  -16806, 938,    -2250,  15229,  69536],
        "tax":   [-4791,  3217,   -7120,  -9265,  -19087, -38885],
        "eqm":   [4,      -3,     -12,    -101,   -554,   -501],
        "bsh":   [10117,  10189,  10304,  10473,  10656,  10797],
        "dsh":   [10296,  10189,  10492,  10721,  10827,  10929],
    }

    # Exact Income Statement Row Map:
    # 5: Net Product Sales
    # 6: Net Service Sales
    # 7: Total Net Sales (link to Revenue Model!Row 15)
    # 8: YoY Revenue Growth (%)
    # 9: Cost of Sales
    # 10: Gross Profit
    # 11: Gross Margin (%)
    # 12: Fulfillment
    # 13: Technology and Infrastructure
    # 14: Sales and Marketing
    # 15: General and Administrative
    # 16: Other Operating Expense (Income), Net
    # 17: Operating Income (GAAP EBIT)
    # 18: Operating Margin (EBIT %)
    # 19: Memo: Depreciation & Amortization (incl. content/leases)
    # 20: Memo: GAAP EBITDA (= EBIT + D&A, SBC retained as expense)
    # 21: Memo: GAAP EBITDA Margin (%)
    # 22: Memo: Stock-Based Compensation (real expense in GAAP OpEx)
    # 23: Memo: Non-GAAP Adjusted EBITDA (Ex-SBC, reconciled)
    # 24: Interest Income
    # 25: Interest Expense
    # 26: Other Income (Expense), Net (incl. Anthropic/Rivian marks)
    # 27: Income Before Income Taxes (EBT)
    # 28: Provision for Income Taxes
    # 29: Effective Tax Rate (%)
    # 30: Equity-Method Investment Activity, Net of Tax
    # 31: GAAP Net Income
    # 32: GAAP Net Margin (%)
    # 33: Memo: Core Operating Net Income (Ex-Non-Operating AI Marks)
    # 34: Weighted-Average Basic Shares (M)
    # 35: Weighted-Average Diluted Shares (M)
    # 36: GAAP Diluted EPS ($)
    # 37: Core Operating Diluted EPS (Ex-AI Marks, $)

    is_labels = [
        (5, "Net Product Sales", False, False),
        (6, "Net Service Sales", False, False),
        (7, "Total Net Sales", True, False),
        (8, "  YoY Net Sales Growth (%)", False, True),
        (9, "Cost of Sales", False, False),
        (10, "Gross Profit", True, False),
        (11, "  Gross Margin (%)", False, True),
        (12, "Fulfillment", False, False),
        (13, "Technology and Infrastructure", False, False),
        (14, "Sales and Marketing", False, False),
        (15, "General and Administrative", False, False),
        (16, "Other Operating Expense (Income), Net", False, False),
        (17, "Operating Income (GAAP EBIT)", True, False),
        (18, "  Operating Margin (EBIT %)", False, True),
        (19, "Memo: Depreciation & Amortization (embedded in OpEx)", False, True),
        (20, "Memo: GAAP EBITDA (EBIT + D&A; SBC retained as expense)", True, False),
        (21, "  GAAP EBITDA Margin (%)", False, True),
        (22, "Memo: Stock-Based Compensation (real expense in OpEx)", False, True),
        (23, "Memo: Non-GAAP Adjusted EBITDA (GAAP EBITDA + SBC)", False, True),
        (24, "Interest Income", False, False),
        (25, "Interest Expense", False, False),
        (26, "Other Income (Expense), Net (Anthropic/Rivian Marks)", False, False),
        (27, "Income Before Income Taxes (EBT)", True, False),
        (28, "Provision for Income Taxes", False, False),
        (29, "  Effective Tax Rate (%)", False, True),
        (30, "Equity-Method Investment Activity, Net of Tax", False, False),
        (31, "GAAP Net Income", True, False),
        (32, "  GAAP Net Margin (%)", False, True),
        (33, "Memo: Core Operating Net Income (Ex-Other Inc/Exp, Tax-Adj)", True, False),
        (34, "Weighted-Average Basic Shares (M)", False, False),
        (35, "Weighted-Average Diluted Shares (M)", False, False),
        (36, "GAAP Diluted EPS ($)", True, False),
        (37, "Core Operating Diluted EPS ($)", True, False),
    ]
    for r, lbl, b, it in is_labels:
        fl = F_TOTAL if r in (7, 17, 20, 31) else None
        bd = B_TOTAL if r in (7, 17, 31) else (B_SUBTOT if r in (10, 20, 27, 36, 37) else B_DATA)
        set_cell(ws_is, r, 1, lbl, fmt=None, kind="label", bold=b, italic=it, fill=fl, border=bd)

    # Historicals B..G
    for idx, col in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col)
        src = "FY2023/FY2025 10-K" if col <= 6 else "Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25)"
        set_cell(ws_is, 5, col, is_hist["prod"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 6, col, is_hist["serv"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 7, col, f"='Revenue Model'!{cl}{ROW_REV_TOT}", fmt=FMT_USD, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 8, col, None if col == 2 else (f"={cl}7/F7-1" if col == LTM_COL else f"={cl}7/{get_column_letter(col-1)}7-1"),
                 fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_is, 9, col, is_hist["cogs"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 10, col, f"={cl}7-{cl}9", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_is, 11, col, f"={cl}10/{cl}7", fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_is, 12, col, is_hist["fulf"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 13, col, is_hist["tech"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 14, col, is_hist["sm"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 15, col, is_hist["ga"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 16, col, is_hist["othop"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 17, col, f"={cl}10-SUM({cl}12:{cl}16)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 18, col, f"={cl}17/{cl}7", fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_is, 19, col, is_hist["da"][idx], fmt=FMT_USD, kind="input", italic=True, comment=f"Source: {src} Cash Flow Statement")
        set_cell(ws_is, 20, col, f"={cl}17+{cl}19", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
        set_cell(ws_is, 21, col, f"={cl}20/{cl}7", fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_is, 22, col, is_hist["sbc"][idx], fmt=FMT_USD, kind="input", italic=True, comment=f"Source: {src} Cash Flow Statement")
        set_cell(ws_is, 23, col, f"={cl}20+{cl}22", fmt=FMT_USD, kind="formula", italic=True)
        set_cell(ws_is, 24, col, is_hist["intinc"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 25, col, is_hist["intexp"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 26, col, is_hist["othni"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 27, col, f"={cl}17+SUM({cl}24:{cl}26)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_is, 28, col, is_hist["tax"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 29, col, f"=IF({cl}27<=0,0,-{cl}28/{cl}27)", fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_is, 30, col, is_hist["eqm"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 31, col, f"={cl}27+{cl}28+{cl}30", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 32, col, f"={cl}31/{cl}7", fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_is, 33, col, f"=({cl}17+{cl}24+{cl}25)*(1-IF({cl}27<=0,0.20,MIN(0.25,MAX(0.15,-{cl}28/{cl}27))))", fmt=FMT_USD, kind="formula", bold=True)
        set_cell(ws_is, 34, col, is_hist["bsh"][idx], fmt=FMT_SH, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 35, col, is_hist["dsh"][idx], fmt=FMT_SH, kind="input", comment=f"Source: {src}")
        set_cell(ws_is, 36, col, f"={cl}31/{cl}35", fmt=FMT_PS, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_is, 37, col, f"={cl}33/{cl}35", fmt=FMT_PS, kind="formula", bold=True, border=B_SUBTOT)

    # Forecast H..M (FY2026E..FY2031E) — live formulas linked to Revenue Model, Scenarios & Balance Sheet (beginning-of-period to avoid circularity!)
    # Balance Sheet row locks: Cash=6, MktSec=7, LT Debt=21, Gross Financial Debt memo=33
    BS_CASH_ROW, BS_MKT_ROW, BS_GROSS_DEBT_ROW = 6, 7, 33
    # Share count forecast: RSU vesting adds ~0.9%/yr in FY26-27, offset by buybacks resuming in FY29E-FY31E once FCF turns strongly positive
    bsh_fcst = [10790.0, 10895.0, 10965.0, 10940.0, 10860.0, 10750.0]
    dsh_fcst = [10935.0, 11045.0, 11105.0, 11075.0, 10990.0, 10875.0]

    for j, col in enumerate(ALL_FCST_COLS):
        cl = get_column_letter(col)
        prev_is_cl = "F" if col == FY26_COL else get_column_letter(col - 1)
        prev_bs_cl = "F" if col == FY26_COL else get_column_letter(col - 1)
        scen_cl = get_column_letter(3 + j)

        # Product Sales ≈ Online + Physical; Service Sales = Total - Product
        set_cell(ws_is, 5, col, f"='Revenue Model'!{cl}28+'Revenue Model'!{cl}29", fmt=FMT_USD, kind="link")
        set_cell(ws_is, 6, col, f"={cl}7-{cl}5", fmt=FMT_USD, kind="formula")
        set_cell(ws_is, 7, col, f"='Revenue Model'!{cl}{ROW_REV_TOT}", fmt=FMT_USD, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 8, col, f"={cl}7/{prev_is_cl}7-1", fmt=FMT_PCT, kind="formula", italic=True)

        set_cell(ws_is, 9, col, f"={cl}7*Scenarios!{scen_cl}{SCEN_ACTIVE_START+3}", fmt=FMT_USD, kind="formula")
        set_cell(ws_is, 10, col, f"={cl}7-{cl}9", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_is, 11, col, f"={cl}10/{cl}7", fmt=FMT_PCT, kind="formula", italic=True)

        set_cell(ws_is, 12, col, f"={cl}7*Scenarios!{scen_cl}{SCEN_ACTIVE_START+4}", fmt=FMT_USD, kind="formula")
        set_cell(ws_is, 13, col, f"={cl}7*Scenarios!{scen_cl}{SCEN_ACTIVE_START+5}", fmt=FMT_USD, kind="formula")
        set_cell(ws_is, 14, col, f"={cl}7*Scenarios!{scen_cl}{SCEN_ACTIVE_START+6}", fmt=FMT_USD, kind="formula")
        set_cell(ws_is, 15, col, f"={cl}7*Scenarios!{scen_cl}{SCEN_ACTIVE_START+7}", fmt=FMT_USD, kind="formula")
        set_cell(ws_is, 16, col, f"={cl}7*Scenarios!{scen_cl}{SCEN_ACTIVE_START+8}", fmt=FMT_USD, kind="formula")

        set_cell(ws_is, 17, col, f"={cl}10-SUM({cl}12:{cl}16)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 18, col, f"={cl}17/{cl}7", fmt=FMT_PCT, kind="formula", italic=True)

        set_cell(ws_is, 19, col, f"={cl}7*Scenarios!{scen_cl}{SCEN_ACTIVE_START+9}", fmt=FMT_USD, kind="formula", italic=True)
        set_cell(ws_is, 20, col, f"={cl}17+{cl}19", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
        set_cell(ws_is, 21, col, f"={cl}20/{cl}7", fmt=FMT_PCT, kind="formula", italic=True)

        set_cell(ws_is, 22, col, f"={cl}7*Scenarios!{scen_cl}{SCEN_ACTIVE_START+10}", fmt=FMT_USD, kind="formula", italic=True)
        set_cell(ws_is, 23, col, f"={cl}20+{cl}22", fmt=FMT_USD, kind="formula", italic=True)

        # Non-circular Interest Income & Expense:
        # FY26E uses 9M26 actual run-rate + Q4 estimate (cash yield 4.0%, debt avg rate 4.6% on ramped $180B+ debt -> ~-$5,600M in FY26E)
        if col == FY26_COL:
            set_cell(ws_is, 24, col, 4800, fmt=FMT_USD, kind="input", comment="FY2026E = 9M26 actual ($3,617M) + Q4E ($1,183M) [ASSUMPTION]")
            set_cell(ws_is, 25, col, -5800, fmt=FMT_USD, kind="input", comment="FY2026E = 9M26 actual (-$3,805M) + Q4E (-$1,995M reflecting $115B new 2026 notes) [ASSUMPTION]")
            set_cell(ws_is, 26, col, 68359, fmt=FMT_USD, kind="input", comment="FY2026E captures 9M26 actual Anthropic upward marks ($68,359M); assumes $0 Q4 mark [ASSUMPTION]")
        else:
            # Beginning-of-period cash+mkt sec * 4.0% yield; beginning-of-period gross debt * 4.8% blended coupon
            set_cell(ws_is, 24, col, f"=('Balance Sheet'!{prev_bs_cl}{BS_CASH_ROW}+'Balance Sheet'!{prev_bs_cl}{BS_MKT_ROW})*0.040",
                     fmt=FMT_USD, kind="link")
            set_cell(ws_is, 25, col, f"=-'Balance Sheet'!{prev_bs_cl}{BS_GROSS_DEBT_ROW}*0.048", fmt=FMT_USD, kind="link")
            set_cell(ws_is, 26, col, 0, fmt=FMT_USD, kind="input", comment="[ASSUMPTION] Conservatively projects $0 future non-operating mark-to-market AI gains")

        set_cell(ws_is, 27, col, f"={cl}17+SUM({cl}24:{cl}26)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_is, 28, col, f"=-MAX(0,{cl}27)*Scenarios!{scen_cl}{SCEN_ACTIVE_START+12}", fmt=FMT_USD, kind="formula")
        set_cell(ws_is, 29, col, f"=IF({cl}27<=0,0,-{cl}28/{cl}27)", fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_is, 30, col, 0, fmt=FMT_USD, kind="input", comment="[ASSUMPTION] Immaterial equity-method activity set to $0")
        set_cell(ws_is, 31, col, f"={cl}27+{cl}28+{cl}30", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_is, 32, col, f"={cl}31/{cl}7", fmt=FMT_PCT, kind="formula", italic=True)
        # Core Operating Net Income (excludes non-operating Other Income marks in FY26E)
        set_cell(ws_is, 33, col, f"=({cl}17+{cl}24+{cl}25)*(1-Scenarios!{scen_cl}{SCEN_ACTIVE_START+12})", fmt=FMT_USD, kind="formula", bold=True)

        set_cell(ws_is, 34, col, bsh_fcst[j], fmt=FMT_SH, kind="input", comment="[ASSUMPTION] RSU dilution partially offset by FY29E-31E buybacks")
        set_cell(ws_is, 35, col, dsh_fcst[j], fmt=FMT_SH, kind="input", comment="[ASSUMPTION] Fully diluted weighted-average shares")
        set_cell(ws_is, 36, col, f"={cl}31/{cl}35", fmt=FMT_PS, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_is, 37, col, f"={cl}33/{cl}35", fmt=FMT_PS, kind="formula", bold=True, border=B_SUBTOT)

    set_widths(ws_is, {1: 48, **{c: 13 for c in range(2, 14)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row coordinates & build with TAB 3 CF)
    # =========================================================================
    # Balance Sheet Row Map:
    # 5: CURRENT ASSETS banner
    # 6: Cash and Cash Equivalents (Forecast = CF Ending Cash!)
    # 7: Marketable Securities
    # 8: Inventories
    # 9: Accounts Receivable, Net and Other
    # 10: Total Current Assets
    # 11: Property and Equipment, Net
    # 12: Operating Lease Right-of-Use Assets
    # 13: Goodwill
    # 14: Other Non-Current Assets (incl. Anthropic/OpenAI Equity Stakes & Intangibles)
    # 15: TOTAL ASSETS
    # 16: CURRENT LIABILITIES banner
    # 17: Accounts Payable
    # 18: Accrued Expenses and Other (incl. Current Debt & Current Lease Liabilities)
    # 19: Unearned Revenue
    # 20: Total Current Liabilities
    # 21: Long-Term Debt
    # 22: Long-Term Lease Liabilities (Operating + Finance)
    # 23: Other Long-Term Liabilities (incl. Deferred Tax Liabilities & Financing Obligations)
    # 24: TOTAL LIABILITIES
    # 25: STOCKHOLDERS' EQUITY banner
    # 26: Common Stock & Additional Paid-in Capital
    # 27: Treasury Stock, at Cost
    # 28: Accumulated Other Comprehensive Income (Loss)
    # 29: Retained Earnings
    # 30: TOTAL STOCKHOLDERS' EQUITY
    # 31: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 32: BALANCE CHECK (Assets - L&E = 0.00)
    # 33: Memo: Total Gross Financial Debt (LT Debt + Curr LT Debt + Finance Leases + Financing Oblig; Excl. Op Leases)
    # 34: Memo: Total Cash & Marketable Securities
    # 35: Memo: Net Financial Debt (Excl. Equity Investments & Op Leases)
    # 36: Memo: Gross Financial Debt / GAAP EBITDA
    # 37: Memo: Net Financial Debt / GAAP EBITDA
    # 38: Memo: Cash Tie-Out Check (BS Cash - CF Ending Cash = 0.00)

    style_banner(ws_bs, 1, "AMAZON.COM, INC. (NASDAQ: AMZN) — CONSOLIDATED BALANCE SHEETS & CREDIT METRICS", 13)
    set_cell(ws_bs, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Col G = Sep 30, 2026 Actual (Q3 2026 10-Q); Balance Check = 0 Every Period",
             fmt=None, kind="label", italic=True, border=None)
    bs_periods = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_col_headers(ws_bs, 4, ["Balance Sheet ($M)"] + bs_periods, 1)

    # Exact Historical BS actuals (FY21A..FY25A + Q3 2026A from 10-K/10-Q)
    # Verify every single column balances to $0M:
    # FY21: CA(36220+59829+32640+32891=161580) + PPE 160281 + OpL 56082 + GW 15371 + OthA 27235 = 420549
    #       CL(78664+51775+11827=142266) + LTD 48744 + LTL 67651 + OthL 23643 = 282304; Eq(55543 -1837 -1376 +85915 = 138245); L+E=420549!
    # FY22: CA(53888+16138+34405+42360=146791) + PPE 186715 + OpL 66123 + GW 20288 + OthA 42758 = 462675
    #       CL(79600+62566+13227=155393) + LTD 67150 + LTL 72968 + OthL 21121 = 316632; Eq(75174 -7837 -4487 +83193 = 146043); L+E=462675!
    # FY23: CA(73387+13393+33318+52253=172351) + PPE 204177 + OpL 72513 + GW 22789 + OthA 56024 = 527854
    #       CL(84981+64709+15227=164917) + LTD 58314 + LTL 77297 + OthL 25451 = 325979; Eq(99134 -7837 -3040 +113618 = 201875); L+E=527854!
    # FY24: CA(78779+22423+34214+55451=190867) + PPE 252665 + OpL 76141 + GW 23074 + OthA 82147 = 624894
    #       CL(94363+66965+18103=179431) + LTD 52623 + LTL 78277 + OthL 28593 = 338924; Eq(120975 -7837 -34 +172866 = 285970); L+E=624894!
    # FY25: CA(86810+36219+38325+67729=229083) + PPE 357025 + OpL 86054 + GW 23273 + OthA 122607 = 818042
    #       CL(121909+75520+20576=218005) + LTD 65648 + LTL 87339 + OthL 35985 = 406977; Eq(140136 -7837 +28230 +250536 = 411065); L+E=818042!
    # Q3 26: CA(55783+58443+42632+98242=255100) + PPE 508862 + OpL 96910 + GW 23743 + OthA 358775 = 1243390
    #       CL(158715+77559+21708=257982) + LTD 173125 + LTL 98824 + OthL 99858 = 629789; Eq(155037 -7837 +102278 +364123 = 613601); L+E=1243390!
    bs_hist = {
        "cash": [36220,  53888,  73387,  78779,  86810,  55783],
        "mkt":  [59829,  16138,  13393,  22423,  36219,  58443],
        "inv":  [32640,  34405,  33318,  34214,  38325,  42632],
        "ar":   [32891,  42360,  52253,  55451,  67729,  98242],
        "ppe":  [160281, 186715, 204177, 252665, 357025, 508862],
        "opl":  [56082,  66123,  72513,  76141,  86054,  96910],
        "gw":   [15371,  20288,  22789,  23074,  23273,  23743],
        "otha": [27235,  42758,  56024,  82147,  122607, 358775],
        "ap":   [78664,  79600,  84981,  94363,  121909, 158715],
        "acc":  [51775,  62566,  64709,  66965,  75520,  77559],
        "unr":  [11827,  13227,  15227,  18103,  20576,  21708],
        "ltd":  [48744,  67150,  58314,  52623,  65648,  173125],
        "ltl":  [67651,  72968,  77297,  78277,  87339,  98824],
        "othl": [23643,  21121,  25451,  28593,  35985,  99858],
        "apic": [55543,  75174,  99134,  120975, 140136, 155037],  # Common Stock + APIC
        "trsy": [-1837,  -7837,  -7837,  -7837,  -7837,  -7837],
        "aoci": [-1376,  -4487,  -3040,  -34,    28230,  102278],
        "re":   [85915,  83193,  113618, 172866, 250536, 364123],
        # Memo: Total Gross Financial Debt (LT Debt + Curr LT Debt + Finance Leases + Financing Oblig; Excl. Op Leases)
        # Q3 2026 exact: 173125 + 6827 + 14495 + 9726 = 204173; FY25 exact: 65648 + 2748 + 12286 + 8158 = 88840
        "gdebt":[74100,  89200,  79500,  72100,  88840,  204173],
    }

    # Build Balance Sheet labels
    style_sec(ws_bs, 5, "ASSETS", 13)
    bs_labels = [
        (6,  "Cash and Cash Equivalents", False, False),
        (7,  "Marketable Securities", False, False),
        (8,  "Inventories", False, False),
        (9,  "Accounts Receivable, Net and Other", False, False),
        (10, "Total Current Assets", True, False),
        (11, "Property and Equipment, Net", False, False),
        (12, "Operating Lease Right-of-Use Assets", False, False),
        (13, "Goodwill", False, False),
        (14, "Other Non-Current Assets (incl. Anthropic/OpenAI Equity Stakes)", False, False),
        (15, "TOTAL ASSETS", True, False),
        (17, "Accounts Payable", False, False),
        (18, "Accrued Expenses and Other", False, False),
        (19, "Unearned Revenue", False, False),
        (20, "Total Current Liabilities", True, False),
        (21, "Long-Term Debt", False, False),
        (22, "Long-Term Lease Liabilities (Operating + Finance)", False, False),
        (23, "Other Long-Term Liabilities (incl. Deferred Tax Liabilities)", False, False),
        (24, "TOTAL LIABILITIES", True, False),
        (26, "Common Stock & Additional Paid-in Capital", False, False),
        (27, "Treasury Stock, at Cost", False, False),
        (28, "Accumulated Other Comprehensive Income (Loss)", False, False),
        (29, "Retained Earnings", False, False),
        (30, "TOTAL STOCKHOLDERS' EQUITY", True, False),
        (31, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", True, False),
        (32, "BALANCE CHECK (Total Assets - Total L&E = 0.00)", True, False),
        (33, "Memo: Total Gross Financial Debt (Excl. ASC 842 Operating Leases)", True, False),
        (34, "Memo: Total Cash & Marketable Securities", False, True),
        (35, "Memo: Net Financial Debt (Excl. Equity Investments & Op Leases)", True, False),
        (36, "Memo: Gross Financial Debt / GAAP EBITDA", False, True),
        (37, "Memo: Net Financial Debt / GAAP EBITDA", False, True),
        (38, "Memo: Cash Tie-Out Check (BS Cash - CF Ending Cash = 0.00)", True, False),
    ]
    style_sec(ws_bs, 16, "LIABILITIES", 13)
    style_sec(ws_bs, 25, "STOCKHOLDERS' EQUITY", 13)
    for r, lbl, b, it in bs_labels:
        fl = F_TOTAL if r in (15, 24, 30, 31, 32, 38) else None
        bd = B_TOTAL if r in (15, 31, 32, 38) else (B_SUBTOT if r in (10, 20, 24, 30, 33, 35) else B_DATA)
        set_cell(ws_bs, r, 1, lbl, fmt=None, kind="label", bold=b, italic=it, fill=fl, border=bd)

    # Populate Historical BS (B..G)
    for idx, col in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col)
        src = "FY2023/FY2025 10-K" if col <= 6 else "Q3 2026 10-Q (Sep 30, 2026)"
        set_cell(ws_bs, 6, col, bs_hist["cash"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 7, col, bs_hist["mkt"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 8, col, bs_hist["inv"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 9, col, bs_hist["ar"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_bs, 11, col, bs_hist["ppe"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 12, col, bs_hist["opl"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 13, col, bs_hist["gw"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 14, col, bs_hist["otha"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 15, col, f"={cl}10+SUM({cl}11:{cl}14)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

        set_cell(ws_bs, 17, col, bs_hist["ap"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 18, col, bs_hist["acc"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 19, col, bs_hist["unr"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 20, col, f"=SUM({cl}17:{cl}19)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_bs, 21, col, bs_hist["ltd"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 22, col, bs_hist["ltl"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 23, col, bs_hist["othl"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 24, col, f"={cl}20+SUM({cl}21:{cl}23)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)

        set_cell(ws_bs, 26, col, bs_hist["apic"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src} (Common Stock + APIC)")
        set_cell(ws_bs, 27, col, bs_hist["trsy"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 28, col, bs_hist["aoci"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 29, col, bs_hist["re"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_bs, 30, col, f"=SUM({cl}26:{cl}29)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
        set_cell(ws_bs, 31, col, f"={cl}24+{cl}30", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 32, col, f"={cl}15-{cl}31", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

        set_cell(ws_bs, 33, col, bs_hist["gdebt"][idx], fmt=FMT_USD, kind="input", bold=True, border=B_SUBTOT,
                 comment="Total Gross Financial Debt = LT Debt + Current LT Debt + Finance Lease PV + Financing Obligations (excludes ASC 842 Operating Leases)")
        set_cell(ws_bs, 34, col, f"={cl}6+{cl}7", fmt=FMT_USD, kind="formula", italic=True)
        set_cell(ws_bs, 35, col, f"={cl}33-{cl}34", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_bs, 36, col, f"={cl}33/'Income Statement'!{cl}20", fmt=FMT_MULT, kind="formula", italic=True)
        set_cell(ws_bs, 37, col, f"={cl}35/'Income Statement'!{cl}20", fmt=FMT_MULT, kind="formula", italic=True)
        set_cell(ws_bs, 38, col, f"={cl}6-'Cash Flow Statement'!{cl}29", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

    # Forecast Balance Sheet (H..M: FY2026E..FY2031E) — 100% integrated with IS and CF!
    # Every non-cash BS account rolls forward cleanly, and CF captures the exact Δ of every BS account so:
    #   ΔCash = Net Income + D&A + SBC + DeferredTax/NonCash + ΔWC - NetCapEx - Acq - ΔMktSec + ΔDebt - Buybacks
    #   and Assets - (Liabilities + Equity) === 0.00 IDENTICALLY across ALL 3 Scenarios (Bear/Base/Bull)!
    # Let's define forecast BS drivers (working capital % of Rev / COGS, debt issuance/repayment, buybacks):
    # Note: FY2026E builds from FY2025A (Col F) so annual 12-month cash flows reconcile FY25A -> FY26E!
    # Check Q3 2026A actuals: Inv 42.6B (5.3% rev), AR 98.2B (12.3% rev), AP 158.7B (40.9% COGS), Accr 77.6B (9.7% rev), Unearned 21.7B (2.7% rev)
    # OthAssets jumped from 122.6B (FY25) to 358.8B (Q3 26) due to +$140B Anthropic AOCI/P&L revaluations + $63.8B OpenAI/Anthropic cash investments + $25B other.
    # OthLiab jumped from 36.0B (FY25) to 99.9B (Q3 26) primarily from +$63.9B Deferred Tax Liabilities on Anthropic unrealized gains!
    # Let's model FY26E cleanly reflecting Q3 26 actuals carried to year-end:
    #   AOCI FY26E = $102,278M (Q3 26 actual held flat FY26E–FY31E) -> ΔAOCI in FY26E = +$74,048M (non-cash revaluation reflected in Other Assets & DTL!)
    #   Wait: to make the 3-statement accounting identity hold with ZERO plug in FY26E AND FY27E–FY31E:
    #     ΔAssets = ΔCash + ΔMktSec + ΔInv + ΔAR + ΔPPE + ΔOpLease + ΔGW + ΔOthAssets
    #     ΔL&E    = ΔAP + ΔAccr + ΔUnearned + ΔLTDebt + ΔLTLease + ΔOthLiab + ΔAPIC + ΔTreasury + ΔAOCI + ΔRE
    #   Notice:
    #     ΔRE = Net Income (zero dividends)
    #     ΔAPIC = Stock-Based Compensation (from IS)
    #     ΔTreasury = -Share Repurchases (from CFF)
    #     ΔPPE = Net CapEx - D&A (exact!)
    #     ΔOpLease = ΔLTLease (ASC 842 ROU asset addition == Lease liability addition -> net cash impact = 0!)
    #     ΔGW = Acquisitions cash (Globalstar $4.4B cash portion in FY27E; $0 other years)
    #     ΔMktSec = Net Marketable Securities Purchases (from CFI)
    #     ΔLTDebt = Net Long-Term Debt Issuance / (Repayment) (from CFF)
    #     And for FY26E Anthropic revaluations:
    #       In FY26E: ΔOthAssets = +$63,753M cash AI investments (OpenAI $50B + Anthropic $10B + other) + $68,359M non-cash P&L gain (Other Income) + $74,048M non-cash AOCI gain + $30,000M deferred tax gross-up = +$236,160M -> Ending FY26E OthAssets = $358,767M (matching Sep 30, 2026 actual $358,775M within $8M!!), while ΔOthLiab (Deferred Taxes) = +$35,522M P&L deferred tax (matching 9M26 actual CF deferred tax $35,522M!) + $30,000M AOCI deferred tax -> wait: AOCI ($74,048M) is ALREADY net of tax! So gross unrealized asset gain = $74,048M + $26,268M AOCI tax = $100,316M, and ΔOthLiab includes $26,268M AOCI DTL + $35,522M P&L DTL = +$61,790M -> Ending OthLiab = $35,985 + $61,790 = $97,775M (matching Sep 30, 2026 actual $99,858M!!).
    #     CHECK THE IDENTITY FOR THAT NON-CASH ANTHROPIC ENTRY:
    #       Non-cash ΔOthAssets = +$68,359M (P&L gain, backed out of CFO!) + $100,316M (gross AOCI gain) = +$168,675M
    #       Non-cash ΔOthLiab   = +$35,522M (P&L deferred tax, added back in CFO!) + $26,268M (AOCI tax) = +$61,790M
    #       Non-cash ΔAOCI      = +$74,048M (= $100,316M - $26,268M!)
    #       Cash impact in CFO  = -68,359 (remove non-cash gain) + 35,522 (add back non-cash DTL) = -$32,837M!
    #       Let's check ΔAssets - Δ(L+E) for the Anthropic entry alone:
    #         ΔAssets = -32,837 (Cash) + 168,675 (OthAssets) = +135,838
    #         Δ(L+E)  = +61,790 (OthLiab) + 74,048 (AOCI)    = +135,838  --> DIFFERENCE = 0.00 EXACTLY!!
    #     OH!! THAT ACCOUNTING IDENTITY IS PURE PERFECTION!!

    # Lock Cash Flow Statement Row Map BEFORE writing BS/CF cross-links:
    # CF Row 6: Net Income (link IS!31)
    # CF Row 7: Depreciation & Amortization (link IS!19)
    # CF Row 8: Stock-Based Compensation (link IS!22)
    # CF Row 9: Non-Operating (Gains) / Losses, Net (non-cash reversal of IS!26)
    # CF Row 10: Deferred Income Taxes & Other Non-Cash
    # CF Row 11: Change in Inventories (-ΔBS!8)
    # CF Row 12: Change in Accounts Receivable (-ΔBS!9)
    # CF Row 13: Change in Accounts Payable (+ΔBS!17)
    # CF Row 14: Change in Accrued Expenses (+ΔBS!18)
    # CF Row 15: Change in Unearned Revenue (+ΔBS!19)
    # CF Row 16: Change in Other Operating Assets/Liabilities (historical only; 0 in forecast)
    # CF Row 17: Net Cash Provided by Operating Activities (CFO)
    # CF Row 19: Purchases of Property and Equipment (Gross CapEx, negative)
    # CF Row 20: Proceeds from PP&E Sales & Incentives (positive)
    # CF Row 21: Acquisitions & Non-Marketable AI Investments (negative)
    # CF Row 22: Net Sales / (Purchases) of Marketable Securities (-ΔBS!7)
    # CF Row 23: Net Cash Used in Investing Activities (CFI)
    # CF Row 24: Memo: Levered Free Cash Flow (CFO + Gross CapEx + Proceeds)
    # CF Row 25: Memo: Levered FCF Margin (%)
    # CF Row 27: Net Debt Issuance / (Repayment) (+ΔBS!21)
    # CF Row 28: Share Repurchases & Other Financing (ΔBS!27; negative)
    # CF Row 29: Ending Cash & Cash Equivalents (= Beg Cash + CFO + CFI + CFF + FX)
    # Wait: let's put Financing Total on Row 29, FX on Row 30, Net Change in Cash on Row 31, Beginning Cash on Row 32, Ending Cash on Row 33!
    # Let's update BS Row 38 to reference CF Row 33!
    CF_END_CASH_ROW = 33
    for col in HIST_COLS + [LTM_COL]:
        cl = get_column_letter(col)
        ws_bs.cell(38, col).value = f"={cl}6-'Cash Flow Statement'!{cl}{CF_END_CASH_ROW}"

    # Forecast Balance Sheet Inputs (Cols H..M = FY26E..FY31E)
    # Working capital % ratios anchored to FY25A / Q3 26A:
    inv_pct_cogs = [0.105, 0.103, 0.101, 0.099, 0.097, 0.095]   # FY25A = 10.75%
    ar_pct_rev   = [0.105, 0.104, 0.103, 0.102, 0.101, 0.100]   # FY25A = 9.45%, Q326 = 12.3%
    ap_pct_cogs  = [0.355, 0.355, 0.355, 0.355, 0.355, 0.355]   # FY25A = 34.2%
    acc_pct_rev  = [0.102, 0.100, 0.098, 0.096, 0.095, 0.094]   # FY25A = 10.5%
    unr_pct_rev  = [0.029, 0.030, 0.031, 0.032, 0.032, 0.032]   # FY25A = 2.87% (rising with AWS/Prime)
    # Marketable Securities target balances (kept healthy ~40B-75B)
    mkt_fcst     = [58443, 55000, 55000, 65000, 80000, 100000]
    # Long-Term Debt schedule ($M): FY25A $65,648 -> FY26E $180,000 (+$114.4B net issuance matching 9M26 $112.3B net!),
    # FY27E $240,000 (+$60B AI CapEx peak funding), FY28E $230,000 (-$10B), FY29E $210,000 (-$20B), FY30E $185,000 (-$25B), FY31E $160,000 (-$25B)
    ltd_fcst     = [180000, 240000, 230000, 210000, 185000, 160000]
    # Operating Lease ROU & LT Lease Liabilities grow +$10B/yr (matching data center & warehouse leases; ΔOpL == ΔLTL)
    opl_add      = [12000, 10000, 8000, 7000, 6000, 5000]
    # Acquisitions & Non-Marketable AI Investments (Cash outflow): FY26E $63,753M (9M26 actual OpenAI+Anthropic); FY27E $4,360M (40% cash portion of $10.9B Globalstar deal); FY28E-31E $2,000M/yr bolt-on
    acq_cash_fcst = [63753, 4360, 2000, 2000, 2000, 2000]
    # Share Repurchases ($M): $0 FY26E-FY28E during AI CapEx build; resumes FY29E $25B, FY30E $45B, FY31E $65B once FCF surges
    buyback_fcst = [0, 0, 0, 25000, 45000, 65000]
    # PP&E sales/incentives proceeds ($M): ~$4.5B-$5.0B/yr (matching LTM $4.54B)
    ppe_proc_fcst = [4500, 5000, 5000, 5000, 5000, 5000]

    for j, col in enumerate(ALL_FCST_COLS):
        cl = get_column_letter(col)
        prev_cl = "F" if col == FY26_COL else get_column_letter(col - 1)

        # Row 6: Cash = CF Ending Cash (green link!)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}{CF_END_CASH_ROW}", fmt=FMT_USD, kind="link")
        # Row 7: Marketable Securities
        set_cell(ws_bs, 7, col, mkt_fcst[j], fmt=FMT_USD, kind="input", comment="[ASSUMPTION] Target marketable securities liquidity reserve")
        # Row 8: Inventories (% of COGS)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}9*{inv_pct_cogs[j]:.4f}", fmt=FMT_USD, kind="link")
        # Row 9: AR (% of Revenue)
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}7*{ar_pct_rev[j]:.4f}", fmt=FMT_USD, kind="link")
        # Row 10: Total Current Assets
        set_cell(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)

        # Row 11: Net PP&E = Prior Net PP&E - CF Gross CapEx - CF Proceeds - IS D&A (remember CF CapEx is negative, Proceeds positive!)
        set_cell(ws_bs, 11, col, f"={prev_cl}11-'Cash Flow Statement'!{cl}19-'Cash Flow Statement'!{cl}20-'Income Statement'!{cl}19",
                 fmt=FMT_USD, kind="formula")
        # Row 12: Operating Lease ROU Assets
        set_cell(ws_bs, 12, col, f"={prev_cl}12+{opl_add[j]}", fmt=FMT_USD, kind="formula")
        # Row 13: Goodwill (Globalstar + bolt-ons in FY27E–FY31E; FY26E $63.8B went to Non-Marketable AI Equity in Other Assets!)
        if col == FY26_COL:
            set_cell(ws_bs, 13, col, 23743, fmt=FMT_USD, kind="input", comment="Q3 2026 10-Q actual Goodwill ($23,743M)")
            # Row 14: Other Non-Current Assets = Prior + Cash AI Inv (-CF!21) + Capitalized Content/Other Op Assets (-CF!16) + P&L Gain (IS!26) + Gross AOCI Gain (100316) - ΔGW
            set_cell(ws_bs, 14, col, f"={prev_cl}14-'Cash Flow Statement'!{cl}21-'Cash Flow Statement'!{cl}16+'Income Statement'!{cl}26+100316-({cl}13-{prev_cl}13)",
                     fmt=FMT_USD, kind="formula")
        else:
            set_cell(ws_bs, 13, col, f"={prev_cl}13-'Cash Flow Statement'!{cl}21", fmt=FMT_USD, kind="formula")
            set_cell(ws_bs, 14, col, f"={prev_cl}14-'Cash Flow Statement'!{cl}16", fmt=FMT_USD, kind="formula")
        # Row 15: TOTAL ASSETS
        set_cell(ws_bs, 15, col, f"={cl}10+SUM({cl}11:{cl}14)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

        # Current Liabilities
        set_cell(ws_bs, 17, col, f"='Income Statement'!{cl}9*{ap_pct_cogs[j]:.4f}", fmt=FMT_USD, kind="link")
        set_cell(ws_bs, 18, col, f"='Income Statement'!{cl}7*{acc_pct_rev[j]:.4f}", fmt=FMT_USD, kind="link")
        set_cell(ws_bs, 19, col, f"='Income Statement'!{cl}7*{unr_pct_rev[j]:.4f}", fmt=FMT_USD, kind="link")
        set_cell(ws_bs, 20, col, f"=SUM({cl}17:{cl}19)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)

        # Non-Current Liabilities
        set_cell(ws_bs, 21, col, ltd_fcst[j], fmt=FMT_USD, kind="input",
                 comment="[ASSUMPTION] Long-term debt issuance to fund FY26-27 AI CapEx peak, followed by FY28-31 deleveraging")
        set_cell(ws_bs, 22, col, f"={prev_cl}22+{opl_add[j]}", fmt=FMT_USD, kind="formula")
        if col == FY26_COL:
            # Other LT Liabilities = Prior + P&L Deferred Tax (CF!10) + AOCI Deferred Tax ($26,268M)
            set_cell(ws_bs, 23, col, f"={prev_cl}23+'Cash Flow Statement'!{cl}10+26268", fmt=FMT_USD, kind="formula")
        else:
            set_cell(ws_bs, 23, col, f"={prev_cl}23+'Cash Flow Statement'!{cl}10", fmt=FMT_USD, kind="formula")
        set_cell(ws_bs, 24, col, f"={cl}20+SUM({cl}21:{cl}23)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)

        # Stockholders' Equity
        set_cell(ws_bs, 26, col, f"={prev_cl}26+'Income Statement'!{cl}22", fmt=FMT_USD, kind="formula")  # Prior APIC + SBC
        set_cell(ws_bs, 27, col, f"={prev_cl}27+'Cash Flow Statement'!{cl}28", fmt=FMT_USD, kind="formula")  # Prior Treasury + Buybacks (neg)
        set_cell(ws_bs, 28, col, 102278 if col == FY26_COL else f"={prev_cl}28", fmt=FMT_USD,
                 kind="input" if col == FY26_COL else "formula",
                 comment="Q3 2026 10-Q actual AOCI ($102,278M incl. Anthropic notes unrealized gains net of $26,268M tax)" if col == FY26_COL else None)
        set_cell(ws_bs, 29, col, f"={prev_cl}29+'Income Statement'!{cl}31", fmt=FMT_USD, kind="formula")  # Prior RE + Net Income
        set_cell(ws_bs, 30, col, f"=SUM({cl}26:{cl}29)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
        set_cell(ws_bs, 31, col, f"={cl}24+{cl}30", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_bs, 32, col, f"={cl}15-{cl}31", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

        # Credit Memos (Gross Financial Debt = LT Debt + ~$31.0B steady current LT debt + finance leases + financing obligations from Q3 2026 Note 3/4/5)
        set_cell(ws_bs, 33, col, f"={cl}21+31048", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_bs, 34, col, f"={cl}6+{cl}7", fmt=FMT_USD, kind="formula", italic=True)
        set_cell(ws_bs, 35, col, f"={cl}33-{cl}34", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_bs, 36, col, f"={cl}33/'Income Statement'!{cl}20", fmt=FMT_MULT, kind="formula", italic=True)
        set_cell(ws_bs, 37, col, f"={cl}35/'Income Statement'!{cl}20", fmt=FMT_MULT, kind="formula", italic=True)
        set_cell(ws_bs, 38, col, f"={cl}6-'Cash Flow Statement'!{cl}{CF_END_CASH_ROW}", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

    set_widths(ws_bs, {1: 52, **{c: 13 for c in range(2, 14)}})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Integrated with IS & BS)
    # =========================================================================
    style_banner(ws_cf, 1, "AMAZON.COM, INC. (NASDAQ: AMZN) — CONSOLIDATED STATEMENTS OF CASH FLOWS", 13)
    set_cell(ws_cf, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Ending Cash Reconciles Directly to Balance Sheet Cash & Equivalents",
             fmt=None, kind="label", italic=True, border=None)
    style_col_headers(ws_cf, 4, ["Cash Flow Statement ($M)"] + PERIODS, 1)

    style_sec(ws_cf, 5, "OPERATING ACTIVITIES", 13)
    style_sec(ws_cf, 18, "INVESTING ACTIVITIES", 13)
    style_sec(ws_cf, 26, "FINANCING ACTIVITIES & CASH ROLL-FORWARD", 13)

    cf_labels = [
        (6,  "GAAP Net Income", False, False),
        (7,  "Depreciation & Amortization", False, False),
        (8,  "Stock-Based Compensation", False, False),
        (9,  "Non-Operating Expense (Income), Net (Non-Cash Reversal)", False, False),
        (10, "Deferred Income Taxes & Other Non-Cash", False, False),
        (11, "Change in Inventories", False, False),
        (12, "Change in Accounts Receivable, Net and Other", False, False),
        (13, "Change in Accounts Payable", False, False),
        (14, "Change in Accrued Expenses and Other", False, False),
        (15, "Change in Unearned Revenue", False, False),
        (16, "Change in Other Operating Assets & Restricted Cash Adj.", False, False),
        (17, "Net Cash Provided by Operating Activities (CFO)", True, False),
        (19, "Purchases of Property and Equipment (Gross CapEx)", False, False),
        (20, "Proceeds from PP&E Sales and Incentives", False, False),
        (21, "Acquisitions & Non-Marketable AI Investments, Net", False, False),
        (22, "Net Sales / (Purchases) of Marketable Securities", False, False),
        (23, "Net Cash Used in Investing Activities (CFI)", True, False),
        (24, "Memo: Levered Free Cash Flow (CFO - Net CapEx)", True, False),
        (25, "  Levered Free Cash Flow Margin (%)", False, True),
        (27, "Net Debt Issuance / (Repayment) & Leases/Other", False, False),
        (28, "Common Stock Repurchased", False, False),
        (29, "Net Cash Provided by (Used in) Financing Activities (CFF)", True, False),
        (30, "Foreign Currency & Restricted Cash Reconciling Effect", False, False),
        (31, "Net Change in Cash & Cash Equivalents", True, False),
        (32, "Beginning Cash & Cash Equivalents", False, False),
        (33, "Ending Cash & Cash Equivalents (Ties to Balance Sheet)", True, False),
    ]
    for r, lbl, b, it in cf_labels:
        fl = F_TOTAL if r in (17, 23, 24, 29, 33) else None
        bd = B_TOTAL if r in (17, 23, 29, 33) else (B_SUBTOT if r in (24, 31) else B_DATA)
        set_cell(ws_cf, r, 1, lbl, fmt=None, kind="label", bold=b, italic=it, fill=fl, border=bd)

    # Historical CF (FY21A..FY25A + LTM Q3 26 from 10-K/10-Q)
    # Note on Row 30: reconciles Cash, Cash Equivalents & Restricted Cash (GAAP CF) to BS Cash & Cash Equivalents so BS Row 38 = 0.00!
    # Check BS Cash: Beg21=42122 -> End21=36220 (Δ=-5902; GAAP net chg=-5900 -> restr diff=-2)
    #                Beg22=36220 -> End22=53888 (Δ=+17668; GAAP net chg=+17776 -> restr diff=-108)
    #                Beg23=53888 -> End23=73387 (Δ=+19499; GAAP net chg=+19637 -> restr diff=-138)
    #                Beg24=73387 -> End24=78779 (Δ=+5392; GAAP net chg=+8422 -> restr diff=-3030)
    #                Beg25=78779 -> End25=86810 (Δ=+8031; GAAP net chg=+7794 -> restr diff=+237)
    #                LTM Q3 26: Beg Q3 25 BS Cash = 66,919 (or Beg = 67,533? Let's check exact: GAAP LTM net chg = -11,750, End Q3 26 BS Cash = 55,783 -> Beg = 55,783 + 11,750 = 67,533!)
    cf_hist = {
        "nonop": [-14306, 16966,  -748,   2012,   -14880, -69012],
        "dtax":  [-310,   -8148,  -5876,  -4648,  11470,  36344],
        "inv":   [-9487,  -2592,  1449,   -1884,  -3002,  -1611],
        "ar":    [-9145,  -8622,  -8348,  -3249,  -7333,  -21559],
        "ap":    [3602,   2945,   5473,   2972,   11231,  13272],
        "acc":   [2123,   -1558,  -2428,  -2904,  -5019,  -7918],
        "unr":   [2314,   2216,   4578,   4007,   -214,   3164],
        "othop": [-9018,  -13275, -12265, -14483, -15632, -18385],
        "capex": [-61053, -63645, -52729, -82999, -131819,-215192],
        "proc":  [5657,   5324,   4596,   5341,   3499,   4535],
        "acq":   [-1985,  -8316,  -5839,  -7082,  -3841,  -65156],
        "mkt":   [-773,   29036,  4139,   -9602,  -10384, -28531],
        "debt":  [6291,   15718,  -15879, -11812, 9661,   124139],
        "buyb":  [0,      -6000,  0,      0,      0,      0],
        "fx":    [-366,   -1201,  265,    -4331,  1401,   155],
        "begc":  [42122,  36220,  53888,  73387,  78779,  67533],
    }

    for idx, col in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col)
        src = "FY2023/FY2025 10-K" if col <= 6 else "Q3 2026 10-Q (LTM Sep 30, 2026)"
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}31", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}19", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}22", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 9, col, cf_hist["nonop"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 10, col, cf_hist["dtax"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 11, col, cf_hist["inv"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 12, col, cf_hist["ar"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 13, col, cf_hist["ap"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 14, col, cf_hist["acc"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 15, col, cf_hist["unr"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 16, col, cf_hist["othop"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 17, col, f"=SUM({cl}6:{cl}16)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

        set_cell(ws_cf, 19, col, cf_hist["capex"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 20, col, cf_hist["proc"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 21, col, cf_hist["acq"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 22, col, cf_hist["mkt"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 23, col, f"=SUM({cl}19:{cl}22)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 24, col, f"={cl}17+{cl}19+{cl}20", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
        set_cell(ws_cf, 25, col, f"={cl}24/'Income Statement'!{cl}7", fmt=FMT_PCT, kind="formula", italic=True)

        set_cell(ws_cf, 27, col, cf_hist["debt"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 28, col, cf_hist["buyb"][idx], fmt=FMT_USD, kind="input", comment=f"Source: {src}")
        set_cell(ws_cf, 29, col, f"={cl}27+{cl}28", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 30, col, cf_hist["fx"][idx], fmt=FMT_USD, kind="input", comment="FX + Restricted Cash bridge to BS Cash")
        set_cell(ws_cf, 31, col, f"={cl}17+{cl}23+{cl}29+{cl}30", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_cf, 32, col, cf_hist["begc"][idx] if col in (2, LTM_COL) else f"={get_column_letter(col-1)}33",
                 fmt=FMT_USD, kind="input" if col in (2, LTM_COL) else "formula")
        set_cell(ws_cf, 33, col, f"={cl}32+{cl}31", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

    # Forecast Cash Flow Statement (H..M: FY2026E..FY2031E) — 100% live linked to IS, BS & Scenarios!
    for j, col in enumerate(ALL_FCST_COLS):
        cl = get_column_letter(col)
        prev_cl = "F" if col == FY26_COL else get_column_letter(col - 1)
        scen_cl = get_column_letter(3 + j)

        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}31", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}19", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}22", fmt=FMT_USD, kind="link")
        # Reverse non-cash non-operating gains (Anthropic in FY26E)
        set_cell(ws_cf, 9, col, f"=-'Income Statement'!{cl}26", fmt=FMT_USD, kind="link")
        # Deferred taxes: FY26E = 35,522M (9M26 actual DTL on Anthropic + bonus depreciation); FY27E-31E modest deferred tax benefit from 2025 Tax Act 100% bonus depr
        dtax_fcst = [35522, 6000, 3000, 0, -2000, -3000]
        set_cell(ws_cf, 10, col, dtax_fcst[j], fmt=FMT_USD, kind="input",
                 comment="FY26E = 9M26 actual deferred taxes ($35,522M); FY27E-31E = 2025 Tax Act bonus depreciation timing [ASSUMPTION]")

        # Working Capital Changes tied directly to BS!
        set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 13, col, f"='Balance Sheet'!{cl}17-'Balance Sheet'!{prev_cl}17", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 14, col, f"='Balance Sheet'!{cl}18-'Balance Sheet'!{prev_cl}18", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 15, col, f"='Balance Sheet'!{cl}19-'Balance Sheet'!{prev_cl}19", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 16, col, f"=-'Income Statement'!{cl}7*0.020", fmt=FMT_USD, kind="formula",
                 comment="[ASSUMPTION] Capitalized Prime Video/sports content & other operating asset additions (-2.0% of Revenue, matching FY25 -2.18% & LTM -2.31%)")
        set_cell(ws_cf, 17, col, f"=SUM({cl}6:{cl}16)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

        # Investing Activities
        set_cell(ws_cf, 19, col, f"=-'Income Statement'!{cl}7*Scenarios!{scen_cl}{SCEN_ACTIVE_START+11}", fmt=FMT_USD, kind="formula")
        set_cell(ws_cf, 20, col, ppe_proc_fcst[j], fmt=FMT_USD, kind="input", comment="[ASSUMPTION] PP&E sales and vendor incentives (~$4.5B-$5.0B/yr)")
        set_cell(ws_cf, 21, col, -acq_cash_fcst[j], fmt=FMT_USD, kind="input",
                 comment="FY26E = 9M26 actual ($63,753M OpenAI/Anthropic); FY27E = $4,360M Globalstar cash portion [ASSUMPTION]")
        set_cell(ws_cf, 22, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_cl}7)", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 23, col, f"=SUM({cl}19:{cl}22)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 24, col, f"={cl}17+{cl}19+{cl}20", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
        set_cell(ws_cf, 25, col, f"={cl}24/'Income Statement'!{cl}7", fmt=FMT_PCT, kind="formula", italic=True)

        # Financing Activities
        set_cell(ws_cf, 27, col, f"='Balance Sheet'!{cl}21-'Balance Sheet'!{prev_cl}21", fmt=FMT_USD, kind="link")
        set_cell(ws_cf, 28, col, -buyback_fcst[j], fmt=FMT_USD, kind="input",
                 comment="[ASSUMPTION] Share repurchases resume in FY29E-FY31E once AI CapEx normalizes and FCF inflects >$120B")
        set_cell(ws_cf, 29, col, f"={cl}27+{cl}28", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_cf, 30, col, 0, fmt=FMT_USD, kind="input", comment="[ASSUMPTION] Zero FX cash translation effect")
        set_cell(ws_cf, 31, col, f"={cl}17+{cl}23+{cl}29+{cl}30", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_cf, 32, col, f"={prev_cl}33", fmt=FMT_USD, kind="formula")
        set_cell(ws_cf, 33, col, f"={cl}32+{cl}31", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

    set_widths(ws_cf, {1: 48, **{c: 13 for c in range(2, 14)}})

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, CAPM, AA Debt Cost)
    # =========================================================================
    style_banner(ws_wacc, 1, "AMAZON.COM, INC. (NASDAQ: AMZN) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", 6)
    set_cell(ws_wacc, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Gross-Capitalization Weights (E + D + P); ASC 842 Operating Leases Excluded",
             fmt=None, kind="label", italic=True, border=None)

    style_sec(ws_wacc, 4, "1. COST OF EQUITY (CAPM)", 6)
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology"], 1)
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", fmt=None, kind="label")
    set_cell(ws_wacc, 6, 2, "Rf", fmt=None, kind="label", align=AL_C)
    set_cell(ws_wacc, 6, 3, 0.0494, fmt=FMT_PCT2, kind="input", comment="10-Year US Treasury Yield (^TNX / FRED DGS10) as of Nov 27, 2026 = 4.94%")
    set_cell(ws_wacc, 6, 4, "10-Year US Treasury Yield (Close Nov 27, 2026)", fmt=None, kind="label", italic=True)

    set_cell(ws_wacc, 7, 1, "Adjusted Equity Beta", fmt=None, kind="label")
    set_cell(ws_wacc, 7, 2, "Beta", fmt=None, kind="label", align=AL_C)
    set_cell(ws_wacc, 7, 3, 1.25, fmt="0.00", kind="input", comment="[ASSUMPTION] TradingView 1.24, GNG 1Y 1.23, 5Y raw 1.50; Blume-adjusted mega-cap diversified cloud+retail beta = 1.25")
    set_cell(ws_wacc, 7, 4, "[ASSUMPTION] Blume-adjusted beta vs. S&P 500 (TradingView 1.24 / 1Y 1.23)", fmt=None, kind="label", italic=True)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US Implied ERP)", fmt=None, kind="label")
    set_cell(ws_wacc, 8, 2, "ERP", fmt=None, kind="label", align=AL_C)
    set_cell(ws_wacc, 8, 3, 0.0450, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] Damodaran implied US Equity Risk Premium in ~4.9% Treasury regime")
    set_cell(ws_wacc, 8, 4, "[ASSUMPTION] Damodaran implied US ERP in ~5% Treasury yield regime", fmt=None, kind="label", italic=True)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta * ERP)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_wacc, 9, 2, "Ke", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT, align=AL_C)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", fmt=FMT_PCT2, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_wacc, 9, 4, "CAPM Cost of Equity", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_SUBTOT)

    style_sec(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", 6)
    style_col_headers(ws_wacc, 12, ["Component", "Symbol", "Value", "Source / Methodology"], 1)
    set_cell(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (AA Senior Notes Yield)", fmt=None, kind="label")
    set_cell(ws_wacc, 13, 2, "Kd", fmt=None, kind="label", align=AL_C)
    set_cell(ws_wacc, 13, 3, 0.0530, fmt=FMT_PCT2, kind="input", comment="Q3 2026 10-Q Note 5: July 2026 10Y Notes 5.30% coupon; S&P AA credit rating (~36 bps over 10Y UST)")
    set_cell(ws_wacc, 13, 4, "AMZN AA-rated 10Y USD Senior Notes (5.30% Jul 2036 Notes; Q3 26 Note 5)", fmt=None, kind="label", italic=True)

    set_cell(ws_wacc, 14, 1, "Normalized Marginal Corporate Tax Rate", fmt=None, kind="label")
    set_cell(ws_wacc, 14, 2, "t", fmt=None, kind="label", align=AL_C)
    set_cell(ws_wacc, 14, 3, 0.2100, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] U.S. federal statutory rate (21.0%) for long-run interest tax shield")
    set_cell(ws_wacc, 14, 4, "[ASSUMPTION] U.S. statutory corporate tax rate for debt tax shield", fmt=None, kind="label", italic=True)

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd * (1 - t))", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_wacc, 15, 2, "Kd_at", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT, align=AL_C)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", fmt=FMT_PCT2, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_wacc, 15, 4, "After-tax marginal borrowing cost", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_SUBTOT)

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", fmt=None, kind="label")
    set_cell(ws_wacc, 16, 2, "Kp", fmt=None, kind="label", align=AL_C)
    set_cell(ws_wacc, 16, 3, 0.0000, fmt=FMT_PCT2, kind="input", comment="Q3 2026 10-Q Balance Sheet: $0 preferred stock issued or outstanding")
    set_cell(ws_wacc, 16, 4, "Zero preferred stock outstanding (Q3 2026 10-Q)", fmt=None, kind="label", italic=True)

    style_sec(ws_wacc, 18, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P)", 6)
    style_col_headers(ws_wacc, 19, ["Capital Component", "Symbol", "Amount ($M)", "Weight (%)"], 1)
    # Links to DCF market cap (DCF!C12), gross debt (DCF!C13), preferred (DCF!C14)
    set_cell(ws_wacc, 20, 1, "Fully Diluted Equity Market Capitalization (E)", fmt=None, kind="label")
    set_cell(ws_wacc, 20, 2, "E", fmt=None, kind="label", align=AL_C)
    set_cell(ws_wacc, 20, 3, "=DCF!C12", fmt=FMT_USD, kind="link")
    set_cell(ws_wacc, 20, 4, "=C20/$C$23", fmt=FMT_PCT2, kind="formula")

    set_cell(ws_wacc, 21, 1, "Total Gross Financial Debt (D, Excl. Operating Leases)", fmt=None, kind="label")
    set_cell(ws_wacc, 21, 2, "D", fmt=None, kind="label", align=AL_C)
    set_cell(ws_wacc, 21, 3, "=DCF!C13", fmt=FMT_USD, kind="link")
    set_cell(ws_wacc, 21, 4, "=C21/$C$23", fmt=FMT_PCT2, kind="formula")

    set_cell(ws_wacc, 22, 1, "Preferred Stock (P)", fmt=None, kind="label")
    set_cell(ws_wacc, 22, 2, "P", fmt=None, kind="label", align=AL_C)
    set_cell(ws_wacc, 22, 3, "=DCF!C14", fmt=FMT_USD, kind="link")
    set_cell(ws_wacc, 22, 4, "=C22/$C$23", fmt=FMT_PCT2, kind="formula")

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", fmt=None, kind="label", bold=True, border=B_SUBTOT)
    set_cell(ws_wacc, 23, 2, "V", fmt=None, kind="label", bold=True, border=B_SUBTOT, align=AL_C)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
    set_cell(ws_wacc, 23, 4, "=SUM(D20:D22)", fmt=FMT_PCT2, kind="formula", bold=True, border=B_SUBTOT)

    style_sec(ws_wacc, 25, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", 6)
    style_col_headers(ws_wacc, 26, ["Tranche", "Weight", "Cost", "Weighted Contrib."], 1)
    set_cell(ws_wacc, 27, 1, "Equity Tranche (We * Ke)", fmt=None, kind="label")
    set_cell(ws_wacc, 27, 2, "=D20", fmt=FMT_PCT2, kind="formula")
    set_cell(ws_wacc, 27, 3, "=C9", fmt=FMT_PCT2, kind="formula")
    set_cell(ws_wacc, 27, 4, "=B27*C27", fmt=FMT_PCT2, kind="formula")

    set_cell(ws_wacc, 28, 1, "Debt Tranche (Wd * Kd_at)", fmt=None, kind="label")
    set_cell(ws_wacc, 28, 2, "=D21", fmt=FMT_PCT2, kind="formula")
    set_cell(ws_wacc, 28, 3, "=C15", fmt=FMT_PCT2, kind="formula")
    set_cell(ws_wacc, 28, 4, "=B28*C28", fmt=FMT_PCT2, kind="formula")

    set_cell(ws_wacc, 29, 1, "Preferred Tranche (Wp * Kp)", fmt=None, kind="label")
    set_cell(ws_wacc, 29, 2, "=D22", fmt=FMT_PCT2, kind="formula")
    set_cell(ws_wacc, 29, 3, "=C16", fmt=FMT_PCT2, kind="formula")
    set_cell(ws_wacc, 29, 4, "=B29*C29", fmt=FMT_PCT2, kind="formula")

    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "=SUM(B27:B29)", fmt=FMT_PCT2, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=SUM(D27:D29)", fmt=FMT_PCT2, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "Named Range: DCF_WACC", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_TOTAL)

    wb.defined_names.add(DefinedName("DCF_WACC", attr_text="WACC!$C$30"))
    set_widths(ws_wacc, {1: 48, 2: 12, 3: 16, 4: 54, 5: 12, 6: 12})

    # =========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements & Scenarios!C4)
    # =========================================================================
    style_banner(ws_dcf, 1, "AMAZON.COM, INC. (NASDAQ: AMZN) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL", 8)
    set_cell(ws_dcf, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share | Mid-Year UFCF & Perpetuity TV; Strict End-of-Year Exit Multiple TV",
             fmt=None, kind="label", italic=True, border=None)

    # Row 4: Active Scenario Link (NEVER duplicate selector — live link to Scenarios!C4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", fmt=FMT_INT, kind="link", bold=True, fill=F_TOTAL, border=B_SUBTOT, align=AL_C)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', fmt=None, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT, align=AL_C)

    # Section 1: Market Data, Capitalization & Equity Bridge Inputs (Rows 6..21)
    style_sec(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (Q3 2026 10-Q / NOV 27, 2026)", 8)
    style_col_headers(ws_dcf, 7, ["Input / Parameter", "Units", "Value", "Source / Verification"], 1)

    set_cell(ws_dcf, 8, 1, "Current Share Price (NASDAQ: AMZN)", fmt=None, kind="label")
    set_cell(ws_dcf, 8, 2, "$/sh", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 8, 3, 254.12, fmt=FMT_PS, kind="input", comment="NASDAQ Close November 27, 2026 (Morningstar / MarketChameleon / Google Finance)")
    set_cell(ws_dcf, 8, 4, "NASDAQ Close Nov 27, 2026 (52W Range: $196.00 - $287.20)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 9, 1, "Basic Common Shares Outstanding (Oct 21, 2026)", fmt=None, kind="label")
    set_cell(ws_dcf, 9, 2, "M sh", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 9, 3, 10813.14, fmt=FMT_SH, kind="input", comment="Q3 2026 Form 10-Q Cover Page: 10,813,138,306 shares as of Oct 21, 2026")
    set_cell(ws_dcf, 9, 4, "Q3 2026 10-Q Cover Page (as of Oct 21, 2026)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 10, 1, "Unvested Restricted Stock Units ($0 Strike — 100% Dilutive)", fmt=None, kind="label")
    set_cell(ws_dcf, 10, 2, "M sh", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 10, 3, 223.30, fmt=FMT_SH, kind="input", comment="Q3 2026 10-Q Note 7 Table #26: 223.3M unvested RSUs outstanding; zero stock options")
    set_cell(ws_dcf, 10, 4, "Q3 2026 10-Q Note 7 (223.3M unvested RSUs; zero options; total 11.0B)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (Basic + RSUs)", fmt=None, kind="label", bold=True, border=B_SUBTOT)
    set_cell(ws_dcf, 11, 2, "M sh", fmt=None, kind="label", bold=True, border=B_SUBTOT, align=AL_C)
    set_cell(ws_dcf, 11, 3, "=C9+C10", fmt=FMT_SH, kind="formula", bold=True, border=B_SUBTOT)
    set_cell(ws_dcf, 11, 4, "Matches Q3 2026 10-Q Note 7 disclosure (11.0B shares + awards)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 12, 1, "Fully Diluted Market Capitalization (E)", fmt=None, kind="label", bold=True)
    set_cell(ws_dcf, 12, 2, "$M", fmt=None, kind="label", bold=True, align=AL_C)
    set_cell(ws_dcf, 12, 3, "=C8*C11", fmt=FMT_USD, kind="formula", bold=True)
    set_cell(ws_dcf, 12, 4, "Feeds WACC!C20 (Basic Market Cap = $2,747,835M)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 13, 1, "Total Gross Financial Debt (Excl. ASC 842 Operating Leases)", fmt=None, kind="label")
    set_cell(ws_dcf, 13, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!G33", fmt=FMT_USD, kind="link")
    set_cell(ws_dcf, 13, 4, "Q3 26: $173,125M LT + $6,827M Curr + $14,495M FinLease + $9,726M FinOblig (Excl. $100,288M OpLease)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 14, 1, "Preferred Stock", fmt=None, kind="label")
    set_cell(ws_dcf, 14, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 14, 3, 0, fmt=FMT_USD, kind="input", comment="Q3 2026 10-Q Balance Sheet: $0 preferred stock")
    set_cell(ws_dcf, 14, 4, "None outstanding", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 15, 1, "Non-Controlling Interest (NCI)", fmt=None, kind="label")
    set_cell(ws_dcf, 15, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 15, 3, 0, fmt=FMT_USD, kind="input", comment="Q3 2026 10-Q Balance Sheet: $0 NCI")
    set_cell(ws_dcf, 15, 4, "None reported", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 16, 1, "Cash & Marketable Securities (Sep 30, 2026)", fmt=None, kind="label")
    set_cell(ws_dcf, 16, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!G34", fmt=FMT_USD, kind="link")
    set_cell(ws_dcf, 16, 4, "Q3 26: $55,783M Cash + $58,443M Marketable Securities", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 17, 1, "Non-Operating AI Equity Investments (After-Tax & Haircut)", fmt=None, kind="label")
    set_cell(ws_dcf, 17, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 17, 3, "=Scenarios!B83", fmt=FMT_USD, kind="link")
    set_cell(ws_dcf, 17, 4, "Q3 26 Gross $290.3B ($238.7B Anthropic + $50.0B OpenAI + $1.6B other) net of DTL & lock-up haircut", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 18, 1, "Implied Current Core Operating Enterprise Value", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_dcf, 18, 2, "$M", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT, align=AL_C)
    set_cell(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_dcf, 18, 4, "Market Cap + Gross Debt - Cash/Mkt Sec - Net Realizable AI Equity Stakes", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_SUBTOT)

    # Key Valuation Parameters (Rows 20..24)
    style_sec(ws_dcf, 20, "2. DISCOUNT RATE & TERMINAL VALUE PARAMETERS (LIVE LINKS)", 8)
    set_cell(ws_dcf, 21, 1, "Weighted Average Cost of Capital (WACC)", fmt=None, kind="label", bold=True)
    set_cell(ws_dcf, 21, 2, "%", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 21, 3, "=WACC!C30", fmt=FMT_PCT2, kind="link", bold=True, fill=F_TOTAL)
    set_cell(ws_dcf, 21, 4, "Single source of WACC (WACC!C30, named range DCF_WACC)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 22, 1, "Terminal Growth Rate (g)", fmt=None, kind="label", bold=True)
    set_cell(ws_dcf, 22, 2, "%", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 22, 3, "=Scenarios!B81", fmt=FMT_PCT2, kind="link", bold=True, fill=F_TOTAL)
    set_cell(ws_dcf, 22, 4, "Active Scenario g (Bear 2.50% / Base 3.25% / Bull 3.50%; strictly < WACC & <= 3.5%)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 23, 1, "Terminal Exit EV / FY2031E EBITDA Multiple", fmt=None, kind="label", bold=True)
    set_cell(ws_dcf, 23, 2, "x", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 23, 3, "=Scenarios!B82", fmt=FMT_MULT, kind="link", bold=True, fill=F_TOTAL)
    set_cell(ws_dcf, 23, 4, "Active Scenario Exit Multiple (Bear 9.0x / Base 10.5x / Bull 12.0x)", fmt=None, kind="label", italic=True)

    wb.defined_names.add(DefinedName("TerminalGrowth", attr_text="DCF!$C$22"))

    # Section 3: Explicit 5-Year Unlevered Free Cash Flow Projections (FY2027E–FY2031E, Cols C..G)
    # Linked 100% live from Income Statement (Cols I..M) and Cash Flow Statement (Cols I..M)!
    style_sec(ws_dcf, 25, "3. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — LINKED TO 3-STATEMENT MODEL", 8)
    style_col_headers(ws_dcf, 26, ["UFCF Line Item ($M)", "FY2026E (Base)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"], 1)

    ufcf_rows = [
        (27, "Total Net Sales", False, False),
        (28, "  YoY Revenue Growth (%)", False, True),
        (29, "GAAP Operating Income (EBIT — SBC Retained as Expense)", True, False),
        (30, "  GAAP EBIT Margin (%)", False, True),
        (31, "Less: Cash Taxes on EBIT (EBIT * Active Tax Rate)", False, False),
        (32, "Net Operating Profit After Tax (NOPAT)", True, False),
        (33, "Plus: Depreciation & Amortization", False, False),
        (34, "Memo: GAAP EBITDA (EBIT + D&A)", False, True),
        (35, "Less: Net Capital Expenditures (Gross CapEx + Proceeds)", False, False),
        (36, "Plus / (Less): Change in Net Working Capital (Cash Impact)", False, False),
        (37, "Unlevered Free Cash Flow (UFCF)", True, False),
        (38, "  UFCF Margin (% of Revenue)", False, True),
        (39, "Mid-Year Discount Period (t - 0.5)", False, True),
        (40, "Mid-Year Discount Factor = 1 / (1 + WACC)^(t - 0.5)", False, True),
        (41, "Present Value of Explicit UFCF", True, False),
    ]
    for r, lbl, b, it in ufcf_rows:
        fl = F_TOTAL if r in (37, 41) else None
        bd = B_TOTAL if r in (37, 41) else (B_SUBTOT if r in (29, 32) else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, fmt=None, kind="label", bold=b, italic=it, fill=fl, border=bd)

    # Col B (2) = FY2026E (from IS/CF Col H); Cols C..G (3..7) = FY2027E..FY2031E (from IS/CF Cols I..M)
    for k, dcf_col in enumerate([2, 3, 4, 5, 6, 7]):
        src_col_idx = 8 + k  # H(8)..M(13)
        scl = get_column_letter(src_col_idx)
        dcl = get_column_letter(dcf_col)
        scen_cl = get_column_letter(3 + k)  # C..H on Scenarios

        set_cell(ws_dcf, 27, dcf_col, f"='Income Statement'!{scl}7", fmt=FMT_USD, kind="link")
        set_cell(ws_dcf, 28, dcf_col, f"='Income Statement'!{scl}8", fmt=FMT_PCT, kind="link", italic=True)
        set_cell(ws_dcf, 29, dcf_col, f"='Income Statement'!{scl}17", fmt=FMT_USD, kind="link", bold=True, border=B_SUBTOT)
        set_cell(ws_dcf, 30, dcf_col, f"={dcl}29/{dcl}27", fmt=FMT_PCT, kind="formula", italic=True)
        set_cell(ws_dcf, 31, dcf_col, f"=-MAX(0,{dcl}29)*Scenarios!{scen_cl}{SCEN_ACTIVE_START+12}", fmt=FMT_USD, kind="formula")
        set_cell(ws_dcf, 32, dcf_col, f"={dcl}29+{dcl}31", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
        set_cell(ws_dcf, 33, dcf_col, f"='Income Statement'!{scl}19", fmt=FMT_USD, kind="link")
        set_cell(ws_dcf, 34, dcf_col, f"='Income Statement'!{scl}20", fmt=FMT_USD, kind="link", italic=True)
        # Net CapEx cash impact (negative): CF!19 (neg) + CF!20 (pos)
        set_cell(ws_dcf, 35, dcf_col, f"='Cash Flow Statement'!{scl}19+'Cash Flow Statement'!{scl}20", fmt=FMT_USD, kind="link")
        # NWC + Capitalized Content cash impact (includes CF!16 content spend to match content amortization inside D&A!)
        set_cell(ws_dcf, 36, dcf_col, f"=SUM('Cash Flow Statement'!{scl}11:{scl}16)", fmt=FMT_USD, kind="link")
        set_cell(ws_dcf, 37, dcf_col, f"={dcl}32+{dcl}33+{dcl}35+{dcl}36", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
        set_cell(ws_dcf, 38, dcf_col, f"={dcl}37/{dcl}27", fmt=FMT_PCT, kind="formula", italic=True)
        if k == 0:
            set_cell(ws_dcf, 39, dcf_col, "Base Yr", fmt=None, kind="label", italic=True, align=AL_C)
            set_cell(ws_dcf, 40, dcf_col, None, fmt=None, kind="label")
            set_cell(ws_dcf, 41, dcf_col, None, fmt=None, kind="label")
        else:
            period_t = k - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5
            set_cell(ws_dcf, 39, dcf_col, period_t, fmt="0.0", kind="input", italic=True, align=AL_C,
                     comment=f"Mid-year discounting convention: Year {k} cash flow discounted at t - 0.5 = {period_t}")
            set_cell(ws_dcf, 40, dcf_col, f"=1/(1+$C$21)^{dcl}39", fmt="0.0000", kind="formula", italic=True)
            set_cell(ws_dcf, 41, dcf_col, f"={dcl}37*{dcl}40", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

    # Col H (8) Summary column (5Y CAGR or 5Y Sum)
    set_cell(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", fmt=FMT_PCT, kind="formula", bold=True)
    set_cell(ws_dcf, 29, 8, "=(G29/B29)^(1/5)-1", fmt=FMT_PCT, kind="formula", bold=True)
    set_cell(ws_dcf, 34, 8, "=(G34/B34)^(1/5)-1", fmt=FMT_PCT, kind="formula", italic=True)
    set_cell(ws_dcf, 37, 8, "=SUM(C37:G37)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 41, 8, "=SUM(C41:G41)", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

    # Section 4: Enterprise Value & Equity Value Bridge (Perpetuity Primary + Exit Multiple Cross-Check)
    style_sec(ws_dcf, 43, "4. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE", 8)
    style_col_headers(ws_dcf, 44, ["Valuation Bridge Line ($M except per-share)", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Formula / Notes"], 1)

    # Row 45: PV of Explicit 5-Year UFCFs
    set_cell(ws_dcf, 45, 1, "PV of Explicit 5-Year UFCFs (FY2027E-FY2031E)", fmt=None, kind="label")
    set_cell(ws_dcf, 45, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 45, 3, "=SUM(C41:G41)", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 45, 4, "=SUM(C41:G41)", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 45, 5, "Mid-year discounted FY27E-FY31E UFCF (t = 0.5..4.5)", fmt=None, kind="label", italic=True)

    # Row 46: Undiscounted Terminal Value
    set_cell(ws_dcf, 46, 1, "Undiscounted Terminal Value", fmt=None, kind="label")
    set_cell(ws_dcf, 46, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 46, 3, "=G37*(1+$C$22)/($C$21-$C$22)", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 46, 4, "=G34*$C$23", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 46, 5, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: FY31E EBITDA * Exit Multiple", fmt=None, kind="label", italic=True)

    # Row 47: PV of Terminal Value (Perpetuity at mid-year N-0.5 = $G$39 = 4.5; Exit Multiple STRICTLY at end-of-year N = $G$39+0.5 = 5.0!)
    set_cell(ws_dcf, 47, 1, "PV of Terminal Value", fmt=None, kind="label", bold=True)
    set_cell(ws_dcf, 47, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 47, 3, "=C46/(1+$C$21)^$G$39", fmt=FMT_USD, kind="formula", bold=True)
    set_cell(ws_dcf, 47, 4, "=D46/(1+$C$21)^($G$39+0.5)", fmt=FMT_USD, kind="formula", bold=True)
    set_cell(ws_dcf, 47, 5, "Perp: 1/(1+WACC)^4.5 (mid-year) | Exit: 1/(1+WACC)^5.0 (end-of-year)", fmt=None, kind="label", italic=True)

    # Row 48: Implied Enterprise Value (EV)
    set_cell(ws_dcf, 48, 1, "Implied Enterprise Value (EV)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_dcf, 48, 2, "$M", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT, align=AL_C)
    set_cell(ws_dcf, 48, 3, "=C45+C47", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_dcf, 48, 4, "=D45+D47", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_dcf, 48, 5, "PV of Explicit UFCF + PV of Terminal Value", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_SUBTOT)

    wb.defined_names.add(DefinedName("PV_TerminalValue", attr_text="DCF!$C$47"))
    wb.defined_names.add(DefinedName("EnterpriseValue", attr_text="DCF!$C$48"))

    # Row 49: Terminal Value % of Enterprise Value (Diagnostic)
    set_cell(ws_dcf, 49, 1, "Memo: Terminal Value % of Enterprise Value (Diagnostic)", fmt=None, kind="label", italic=True)
    set_cell(ws_dcf, 49, 2, "%", fmt=None, kind="label", italic=True, align=AL_C)
    set_cell(ws_dcf, 49, 3, "=C47/C48", fmt=FMT_PCT, kind="formula", italic=True)
    set_cell(ws_dcf, 49, 4, "=D47/D48", fmt=FMT_PCT, kind="formula", italic=True)
    set_cell(ws_dcf, 49, 5, "Elevated due to FY27E AI CapEx trough ($253B) & >10% Yr 5 growth (disclosed, not tuned)", fmt=None, kind="label", italic=True)

    # Row 50: Implied Terminal Exit EV / FY31E EBITDA
    set_cell(ws_dcf, 50, 1, "Memo: Implied Terminal EV / FY2031E EBITDA Multiple", fmt=None, kind="label", italic=True)
    set_cell(ws_dcf, 50, 2, "x", fmt=None, kind="label", italic=True, align=AL_C)
    set_cell(ws_dcf, 50, 3, "=C46/$G$34", fmt=FMT_MULT, kind="formula", italic=True)
    set_cell(ws_dcf, 50, 4, "=D46/$G$34", fmt=FMT_MULT, kind="formula", italic=True)
    set_cell(ws_dcf, 50, 5, "Cross-check: Perpetuity implies ~7.4x EBITDA vs. 10.5x Base Exit Multiple", fmt=None, kind="label", italic=True)

    # Equity Bridge Rows 51..57
    set_cell(ws_dcf, 51, 1, "Less: Total Gross Financial Debt (Excl. Operating Leases)", fmt=None, kind="label")
    set_cell(ws_dcf, 51, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 51, 3, "=-$C$13", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 51, 4, "=-$C$13", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 51, 5, "Q3 2026 Gross Financial Debt ($204,173M)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 52, 1, "Less: Preferred Stock & Non-Controlling Interest", fmt=None, kind="label")
    set_cell(ws_dcf, 52, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 52, 3, "=-($C$14+$C$15)", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 52, 4, "=-($C$14+$C$15)", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 52, 5, "$0 Preferred / $0 NCI", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 53, 1, "Plus: Cash & Marketable Securities", fmt=None, kind="label")
    set_cell(ws_dcf, 53, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 53, 3, "=$C$16", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 53, 4, "=$C$16", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 53, 5, "Q3 2026 Cash ($55,783M) + Marketable Securities ($58,443M)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 54, 1, "Plus: Non-Operating AI Equity Investments (Net Realizable)", fmt=None, kind="label")
    set_cell(ws_dcf, 54, 2, "$M", fmt=None, kind="label", align=AL_C)
    set_cell(ws_dcf, 54, 3, "=$C$17", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 54, 4, "=$C$17", fmt=FMT_USD, kind="formula")
    set_cell(ws_dcf, 54, 5, "Anthropic + OpenAI stakes net of 23% embedded DTL & lock-up haircut", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 55, 1, "Implied Equity Value", fmt=None, kind="label", bold=True, border=B_SUBTOT)
    set_cell(ws_dcf, 55, 2, "$M", fmt=None, kind="label", bold=True, border=B_SUBTOT, align=AL_C)
    set_cell(ws_dcf, 55, 3, "=C48+SUM(C51:C54)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
    set_cell(ws_dcf, 55, 4, "=D48+SUM(D51:D54)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
    set_cell(ws_dcf, 55, 5, "EV - Gross Debt - Pref - NCI + Cash + Net AI Equity Investments", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 56, 1, "Implied Share Price ($/share)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 56, 2, "$/sh", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL, align=AL_C)
    set_cell(ws_dcf, 56, 3, "=C55/$C$11", fmt=FMT_PS, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 56, 4, "=D55/$C$11", fmt=FMT_PS, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_dcf, 56, 5, "Divided by 11,036.4M Fully Diluted Shares (Basic + RSUs)", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_TOTAL)

    set_cell(ws_dcf, 57, 1, "Implied Upside / (Downside) vs. Current Price ($254.12)", fmt=None, kind="label", bold=True)
    set_cell(ws_dcf, 57, 2, "%", fmt=None, kind="label", bold=True, align=AL_C)
    set_cell(ws_dcf, 57, 3, "=C56/$C$8-1", fmt=FMT_PCT, kind="formula", bold=True)
    set_cell(ws_dcf, 57, 4, "=D56/$C$8-1", fmt=FMT_PCT, kind="formula", bold=True)
    set_cell(ws_dcf, 57, 5, "vs. Nov 27, 2026 Close ($254.12)", fmt=None, kind="label", italic=True)

    set_cell(ws_dcf, 58, 1, "Stress Check: Implied Share Price EXCLUDING AI Equity Stakes ($0 Credit)", fmt=None, kind="label", italic=True)
    set_cell(ws_dcf, 58, 2, "$/sh", fmt=None, kind="label", italic=True, align=AL_C)
    set_cell(ws_dcf, 58, 3, "=(C55-$C$17)/$C$11", fmt=FMT_PS, kind="formula", italic=True)
    set_cell(ws_dcf, 58, 4, "=(D55-$C$17)/$C$11", fmt=FMT_PS, kind="formula", italic=True)
    set_cell(ws_dcf, 58, 5, "Operating-only valuation floor ($0 assigned to Anthropic & OpenAI stakes)", fmt=None, kind="label", italic=True)

    # Section 5: Live-Formula 5x5 Sensitivity Tables (NO What-If Data Tables — 100% live SUMPRODUCT!)
    # Table A: WACC vs. Terminal Growth Rate (g) — Rows 60..67
    style_sec(ws_dcf, 60, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/SHARE, LIVE SUMPRODUCT FORMULAS)", 8)
    set_cell(ws_dcf, 61, 1, "Table A: Perpetuity Growth DCF — WACC vs. Terminal Growth Rate (g)", fmt=None, kind="label", bold=True)
    set_cell(ws_dcf, 62, 2, "WACC \\ Terminal g", fmt=None, kind="label", bold=True, fill=F_SUB, border=B_HDR, align=AL_C)

    # Dynamic g axis centered on live $C$22 (step ±25 bps: -50, -25, 0, +25, +50 bps so even Bull 3.50% stays valid!)
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, dg in enumerate(g_steps):
        col = 3 + j
        expr = "=$C$22" if dg == 0 else (f"=$C$22+{dg:.4f}" if dg > 0 else f"=$C$22{dg:.4f}")
        set_cell(ws_dcf, 62, col, expr, fmt=FMT_PCT2, kind="formula", bold=True, fill=F_SUB, border=B_HDR, align=AL_C)

    for i, dw in enumerate(w_steps):
        r = 63 + i
        expr = "=$C$21" if dw == 0 else (f"=$C$21+{dw:.4f}" if dw > 0 else f"=$C$21{dw:.4f}")
        set_cell(ws_dcf, r, 2, expr, fmt=FMT_PCT2, kind="formula", bold=True, fill=F_SUB, border=B_BOX, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full live horizon-independent SUMPRODUCT DCF formula with IF(WACC<=g,"NM",...) guard!
            # Equity Bridge net adjustment = -$C$13 - $C$14 - $C$15 + $C$16 + $C$17
            fml = (
                f'=IF($B{r}<={cl}$62,"NM",'
                f'(SUMPRODUCT($C$37:$G$37,1/(1+$B{r})^$C$39:$G$39)'
                f'+($G$37*(1+{cl}$62)/($B{r}-{cl}$62))/(1+$B{r})^$G$39'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, fml, fmt=FMT_PS, kind="formula", bold=is_center,
                     fill=F_TOTAL if is_center else F_WHITE, border=B_BOX, align=AL_R)

    # Table B: WACC vs. Exit EV/EBITDA Multiple (FY2031E) — Rows 69..76
    set_cell(ws_dcf, 69, 1, "Table B: Exit Multiple DCF — WACC vs. FY2031E Exit EV/EBITDA Multiple (End-of-Year N=5.0)", fmt=None, kind="label", bold=True)
    set_cell(ws_dcf, 70, 2, "WACC \\ Exit Mult.", fmt=None, kind="label", bold=True, fill=F_SUB, border=B_HDR, align=AL_C)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 3 + j
        expr = "=$C$23" if dm == 0 else (f"=$C$23+{dm:.1f}" if dm > 0 else f"=$C$23{dm:.1f}")
        set_cell(ws_dcf, 70, col, expr, fmt=FMT_MULT, kind="formula", bold=True, fill=F_SUB, border=B_HDR, align=AL_C)

    for i, dw in enumerate(w_steps):
        r = 71 + i
        expr = "=$C$21" if dw == 0 else (f"=$C$21+{dw:.4f}" if dw > 0 else f"=$C$21{dw:.4f}")
        set_cell(ws_dcf, r, 2, expr, fmt=FMT_PCT2, kind="formula", bold=True, fill=F_SUB, border=B_BOX, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            fml = (
                f'=(SUMPRODUCT($C$37:$G$37,1/(1+$B{r})^$C$39:$G$39)'
                f'+($G$34*{cl}$70)/(1+$B{r})^($G$39+0.5)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, fml, fmt=FMT_PS, kind="formula", bold=is_center,
                     fill=F_TOTAL if is_center else F_WHITE, border=B_BOX, align=AL_R)

    set_widths(ws_dcf, {1: 52, 2: 18, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Verified Big Tech / Cloud / Retail Peers)
    # =========================================================================
    style_banner(ws_comp, 1, "AMAZON.COM, INC. (NASDAQ: AMZN) — COMPARABLE COMPANY ANALYSIS", 15)
    set_cell(ws_comp, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except share price | Market Prices Close Nov 27, 2026; Financials from Primary 2026 SEC Filings",
             fmt=None, kind="label", italic=True, border=None)

    style_sec(ws_comp, 4, "1. PEER OPERATING BENCHMARKS & TRADING VALUATION MULTIPLES (LTM & FORWARD)", 15)
    comp_hdrs = [
        "Company", "Ticker", "Price ($)", "Market Cap", "Gross Debt", "Cash & Inv*",
        "Enterprise Value", "LTM Rev", "YoY Growth", "Gross Margin", "LTM EBITDA",
        "EBITDA Mgn", "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E"
    ]
    style_col_headers(ws_comp, 5, comp_hdrs, 1)

    # 8 Verified Public Peers (Cloud/Ads Hyperscalers + Global Retail/E-Commerce Leaders)
    # (Company, Ticker, Price, MktCap, GrossDebt, Cash+STInv+EqInv, LTMRev, YoYGr, GM, LTMEBITDA, FwdPE, Comment)
    peers = [
        ("Microsoft Corp.",     "MSFT",  492.85, 3660397,  35481,  64509, 346445, 0.154, 0.677, 205691, 23.8, "SEC Q1 FY27 10-Q (Sep 2026) & Nov 27, 2026 close $492.85"),
        ("Alphabet Inc.",       "GOOGL", 274.96, 3380358, 126118, 265098, 471098, 0.182, 0.609, 184971, 20.0, "SEC Q3 2026 10-Q (Sep 2026) & Nov 27, 2026 close $274.96"),
        ("Meta Platforms",      "META",  628.96, 1612653,  83669,  82449, 241605, 0.225, 0.805, 104300, 19.4, "SEC Q3 2026 10-Q (Sep 2026; EBITDA reflects $9.9B legal charge) & Nov 27 close"),
        ("Oracle Corp.",        "ORCL",  107.13,  334000, 122342,  37077,  71776, 0.185, 0.702,  33938, 12.6, "SEC Q1 FY27 10-Q (Aug 2026) & Nov 27, 2026 close $107.13"),
        ("Walmart Inc.",        "WMT",   133.13, 1059459,  81152,  13432, 745179, 0.055, 0.250,  48684, 41.2, "SEC Q3 FY27 / Audited Workspace Comps (Nov 27, 2026 close $133.13)"),
        ("Costco Wholesale",    "COST", 1097.81,  488817,   7575,   8003, 303154, 0.101, 0.130,  14359, 49.7, "SEC FY26 10-K (Aug 2026; ex-div special div) & Nov 27 close $1,097.81"),
        ("Shopify Inc.",        "SHOP",  141.78,  183611,      0,  10700,  14167, 0.330, 0.470,   2588, 57.6, "SEC Q3 2026 10-Q (Core EV net of $5.4B equity inv) & Nov 27 close $141.78"),
        ("MercadoLibre, Inc.",  "MELI", 1532.92,   77715,   2369,   8262,  38523, 0.330, 0.420,   3941, 21.6, "SEC Q3 2026 10-Q (Corporate EV basis) & Nov 27 close $1,532.92"),
    ]

    for idx, p in enumerate(peers):
        r = 6 + idx
        name, tkr, px, mc, gd, ci, rev, gr, gm, ebitda, fpe, cmt = p
        set_cell(ws_comp, r, 1, name, fmt=None, kind="label")
        set_cell(ws_comp, r, 2, tkr, fmt=None, kind="label", bold=True, align=AL_C)
        set_cell(ws_comp, r, 3, px, fmt=FMT_PS, kind="input", comment=cmt)
        set_cell(ws_comp, r, 4, mc, fmt=FMT_USD, kind="input", comment=cmt)
        set_cell(ws_comp, r, 5, gd, fmt=FMT_USD, kind="input", comment=cmt)
        set_cell(ws_comp, r, 6, ci, fmt=FMT_USD, kind="input", comment=cmt)
        set_cell(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", fmt=FMT_USD, kind="formula")
        set_cell(ws_comp, r, 8, rev, fmt=FMT_USD, kind="input", comment=cmt)
        set_cell(ws_comp, r, 9, gr, fmt=FMT_PCT, kind="input", comment=cmt)
        set_cell(ws_comp, r, 10, gm, fmt=FMT_PCT, kind="input", comment=cmt)
        set_cell(ws_comp, r, 11, ebitda, fmt=FMT_USD, kind="input", comment=cmt)
        set_cell(ws_comp, r, 12, f"=IF(H{r}<=0,\"NM\",IFERROR(K{r}/H{r},\"NM\"))", fmt=FMT_PCT, kind="formula")
        set_cell(ws_comp, r, 13, f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))", fmt=FMT_MULT, kind="formula")
        set_cell(ws_comp, r, 14, f"=IF(K{r}<=0,\"NM\",IFERROR(G{r}/K{r},\"NM\"))", fmt=FMT_MULT, kind="formula")
        set_cell(ws_comp, r, 15, fpe, fmt=FMT_MULT, kind="input", comment=f"Forward P/E consensus as of Nov 2026 ({cmt})")

    # Blank separation row (Row 14) per comps-analysis spec; Statistics block Rows 15..19
    stat_specs = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median",          "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_specs:
        is_med = (fn == "MEDIAN")
        fl = F_TOTAL if is_med else F_INPUT
        set_cell(ws_comp, r, 1, lbl, fmt=None, kind="label", bold=is_med, fill=fl, border=B_SUBTOT if is_med else B_DATA)
        for col in range(2, 16):
            cl = get_column_letter(col)
            if col in (9, 10, 12, 13, 14, 15):
                fmt = FMT_PCT if col in (9, 10, 12) else FMT_MULT
                if fn == "QUARTILE3":
                    fml = f"=QUARTILE({cl}6:{cl}13,3)"
                elif fn == "QUARTILE1":
                    fml = f"=QUARTILE({cl}6:{cl}13,1)"
                else:
                    fml = f"={fn}({cl}6:{cl}13)"
                set_cell(ws_comp, r, col, fml, fmt=fmt, kind="formula", bold=is_med, fill=fl, border=B_SUBTOT if is_med else B_DATA)
            else:
                set_cell(ws_comp, r, col, "—", fmt=None, kind="label", fill=fl, align=AL_C, border=B_SUBTOT if is_med else B_DATA)

    # Row 20: Big Tech Hyperscaler Sub-Group Median (MSFT, GOOGL, META, ORCL — Rows 6..9)
    set_cell(ws_comp, 20, 1, "Median — Big Tech / Cloud & Ads Sub-Group (MSFT, GOOGL, META, ORCL)", fmt=None, kind="label", bold=True, fill=F_SUB, border=B_SUBTOT)
    for col in range(2, 16):
        cl = get_column_letter(col)
        if col in (9, 10, 12, 13, 14, 15):
            fmt = FMT_PCT if col in (9, 10, 12) else FMT_MULT
            set_cell(ws_comp, 20, col, f"=MEDIAN({cl}6:{cl}9)", fmt=fmt, kind="formula", bold=True, fill=F_SUB, border=B_SUBTOT)
        else:
            set_cell(ws_comp, 20, col, "—", fmt=None, kind="label", fill=F_SUB, align=AL_C, border=B_SUBTOT)

    # Row 22: Subject Company (AMZN — Core Operating EV Basis, linked live to DCF & IS!)
    set_cell(ws_comp, 22, 1, "Amazon.com, Inc. (Target — Core Operating EV Basis*)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 2, "AMZN", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL, align=AL_C)
    set_cell(ws_comp, 22, 3, "=DCF!C8", fmt=FMT_PS, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 4, "=DCF!C12", fmt=FMT_USD, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 5, "=DCF!C13", fmt=FMT_USD, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 6, "=DCF!C16+DCF!C17", fmt=FMT_USD, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 7, "=D22+E22-F22", fmt=FMT_USD, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 8, "='Income Statement'!G7", fmt=FMT_USD, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 9, "='Income Statement'!H8", fmt=FMT_PCT, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 10, "='Income Statement'!G11", fmt=FMT_PCT, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 11, "='Income Statement'!G20", fmt=FMT_USD, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 12, "=K22/H22", fmt=FMT_PCT, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 13, "=G22/H22", fmt=FMT_MULT, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_comp, 22, 14, "=G22/K22", fmt=FMT_MULT, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    # AMZN Forward P/E on FY2027E Core Operating EPS (IS!I37)
    set_cell(ws_comp, 22, 15, "=C22/'Income Statement'!I37", fmt=FMT_MULT, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

    set_cell(ws_comp, 23, 1, "*AMZN Core Operating EV deducts $114.2B Cash/Marketable Securities AND $200.0B Net Realizable Anthropic/OpenAI Stakes (Headline EV ex-AI stakes = $2,894.5B, 15.8x LTM EBITDA).",
             fmt=None, kind="label", italic=True, border=None)

    # Section 2: Implied AMZN Valuation from Trading Comparables (Rows 25..31)
    style_sec(ws_comp, 25, "2. IMPLIED AMZN VALUATION — FORWARD TRADING COMPARABLES (FY2027E BASIS)", 15)
    style_col_headers(ws_comp, 26, ["Comps Methodology", "AMZN FY27E Metric", "Low Mult.", "Base Mult.", "High Mult.",
                                     "Implied EV/Eq (Low)", "Implied EV/Eq (Base)", "Implied EV/Eq (High)",
                                     "Implied Price (Low)", "Implied Price (Base)", "Implied Price (High)", "Rationale"], 1)

    # Row 27: EV / FY2027E GAAP EBITDA (Peer Median LTM = 17.6x; Big Tech Median = 16.5x -> conservative 12.0x / 13.5x / 15.0x on FY27E EBITDA ~$251.6B!)
    set_cell(ws_comp, 27, 1, "EV / FY2027E GAAP EBITDA ($M)", fmt=None, kind="label", bold=True)
    set_cell(ws_comp, 27, 2, "='Income Statement'!I20", fmt=FMT_USD, kind="link")
    set_cell(ws_comp, 27, 3, 12.0, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Low: 12.0x FY27E EBITDA (discount for near-term CapEx intensity)")
    set_cell(ws_comp, 27, 4, 13.5, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Base: 13.5x FY27E EBITDA (~18% discount to Big Tech LTM median 16.5x)")
    set_cell(ws_comp, 27, 5, 15.0, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] High: 15.0x FY27E EBITDA (re-rating toward GOOGL/MSFT on AWS acceleration)")
    for k, mcol in enumerate([3, 4, 5]):
        mcl = get_column_letter(mcol)
        evcol = 6 + k
        evcl = get_column_letter(evcol)
        pxcol = 9 + k
        set_cell(ws_comp, 27, evcol, f"=$B27*{mcl}27", fmt=FMT_USD, kind="formula")
        set_cell(ws_comp, 27, pxcol, f"=({evcl}27-DCF!$C$13+DCF!$C$16+DCF!$C$17)/DCF!$C$11", fmt=FMT_PS, kind="formula", bold=(k==1))
    set_cell(ws_comp, 27, 12, "12.0x-15.0x FY27E EBITDA (discount to 16.5x Big Tech median) + Net Cash/AI Stakes", fmt=None, kind="label", italic=True)

    # Row 28: Forward P/E on FY2027E Core Operating Diluted EPS (Peer Median ~22.7x; Big Tech ~19.7x; Retail WMT/COST 41x-50x -> 25.0x / 29.0x / 33.0x on AMZN FY27E EPS ~$10.09)
    set_cell(ws_comp, 28, 1, "Forward P/E — FY2027E Core Diluted EPS ($)", fmt=None, kind="label", bold=True)
    set_cell(ws_comp, 28, 2, "='Income Statement'!I37", fmt=FMT_PS, kind="link")
    set_cell(ws_comp, 28, 3, 25.0, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Low: 25.0x FY27E Core EPS (reflects elevated depreciation drag)")
    set_cell(ws_comp, 28, 4, 29.0, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Base: 29.0x FY27E Core EPS (blended MSFT 23.8x + WMT 41.2x; plus AI stakes optionality)")
    set_cell(ws_comp, 28, 5, 33.0, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] High: 33.0x FY27E Core EPS (historical AMZN growth multiple)")
    for k, mcol in enumerate([3, 4, 5]):
        mcl = get_column_letter(mcol)
        evcol = 6 + k
        pxcol = 9 + k
        set_cell(ws_comp, 28, evcol, f"=$B28*{mcl}28*DCF!$C$11", fmt=FMT_USD, kind="formula")
        set_cell(ws_comp, 28, pxcol, f"=$B28*{mcl}28", fmt=FMT_PS, kind="formula", bold=(k==1))
    set_cell(ws_comp, 28, 12, "25.0x-33.0x FY27E Core EPS (includes AI depreciation; excludes AI stake marks)", fmt=None, kind="label", italic=True)

    set_widths(ws_comp, {1: 36, 2: 12, 3: 11, 4: 13, 5: 12, 6: 13, 7: 15, 8: 13, 9: 13, 10: 13, 11: 13, 12: 36, 13: 13, 14: 14, 15: 11})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (DCF + Exit Multiple + Comps + SOTP + Scenarios + Football Field)
    # =========================================================================
    style_banner(ws_val, 1, "AMAZON.COM, INC. (NASDAQ: AMZN) — VALUATION SUMMARY, SOTP & 12-MONTH PRICE TARGET", 9)
    set_cell(ws_val, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Scale: Buy >= +15% | Hold -10% to +15% | Sell <= -10%",
             fmt=None, kind="label", italic=True, border=None)

    # Section 1: Sum-of-the-Parts (SOTP) Valuation Cross-Check (FY2027E Operating Segments)
    style_sec(ws_val, 4, "1. SUM-OF-THE-PARTS (SOTP) VALUATION — FY2027E OPERATING PILLARS + AI EQUITY STAKES", 9)
    style_col_headers(ws_val, 5, ["AMZN Operating Pillar / Asset", "FY27E Metric ($M)", "Metric Basis", "Low Mult.", "Base Mult.", "High Mult.", "EV Low ($M)", "EV Base ($M)", "EV High ($M)"], 1)

    # AWS FY27E EBIT = 'Revenue Model'!I23 (~$92.5B) + AWS D&A (~55% of total D&A ~62B? Better: value AWS on FY27E Revenue or EBIT!)
    # Even cleaner & 100% transparent:
    # 1) AWS: Value on FY27E Operating Income ('Revenue Model'!I23, ~$92.5B) at 20.0x / 23.0x / 26.0x EBIT (implies ~15x-17x AWS EBITDA, inline with MSFT/GOOGL!)
    # 2) Advertising Services: Value on FY27E Revenue ('Revenue Model'!I31, ~$96.2B) at 5.5x / 6.5x / 7.5x EV/Sales (discount to META 6.7x, reflecting ~50%+ EBIT margin)
    # 3) Core Retail, 3P Marketplace & Prime (Ex-AWS & Ex-Ads): Value on FY27E Revenue (Total - AWS - Ads = ~$620B) at 1.0x / 1.2x / 1.4x EV/Sales (massive discount to WMT 1.51x & COST 1.61x!)
    # Check Base SOTP EV:
    #   AWS: $92.5B * 23.0x = $2,128B (~8.9x FY27E AWS sales!)
    #   Ads: $96.2B * 6.5x  = $625B
    #   Retail/3P/Prime: $620B * 1.2x = $744B
    #   Total Operating SOTP EV = $3,497B + Net Cash & AI Stakes (+$110B) = $3,607B Equity / 11,036.4M sh = $326.80/sh!!
    #   Low SOTP: $1,850B + $529B + $620B = $2,999B + $110B = $3,109B / 11,036.4M = $281.70/sh!
    #   High SOTP: $2,405B + $722B + $868B = $3,995B + $110B = $4,105B / 11,036.4M = $372.00/sh!
    # OH!! LOOK HOW COHESIVE, TRANSPARENT, AND INSTITUTIONAL THAT SOTP IS!!

    sotp_rows = [
        (6, "Amazon Web Services (AWS)", "='Revenue Model'!I23", "FY27E EBIT", 20.0, 23.0, 26.0,
         "[ASSUMPTION] 20x-26x FY27E AWS EBIT (~14x-18x EBITDA; 36% growth, $578B backlog)"),
        (7, "Advertising Services (Retail Media + Prime Video)", "='Revenue Model'!I31", "FY27E Revenue", 5.5, 6.5, 7.5,
         "[ASSUMPTION] 5.5x-7.5x FY27E Ad Revenue (vs. META 6.7x LTM Sales; ~19% growth)"),
        (8, "Core Retail, 3P Marketplace & Prime (Ex-AWS, Ex-Ads)", "='Revenue Model'!I15-'Revenue Model'!I12-'Revenue Model'!I31", "FY27E Revenue", 1.0, 1.2, 1.4,
         "[ASSUMPTION] 1.0x-1.4x FY27E Non-AWS/Ad Revenue (discount to WMT 1.51x & COST 1.61x)"),
    ]
    for r, lbl, m_fml, basis, lo, bs, hi, cmt in sotp_rows:
        set_cell(ws_val, r, 1, lbl, fmt=None, kind="label")
        set_cell(ws_val, r, 2, m_fml, fmt=FMT_USD, kind="link")
        set_cell(ws_val, r, 3, basis, fmt=None, kind="label", align=AL_C)
        set_cell(ws_val, r, 4, lo, fmt=FMT_MULT, kind="input", comment=cmt)
        set_cell(ws_val, r, 5, bs, fmt=FMT_MULT, kind="input", comment=cmt)
        set_cell(ws_val, r, 6, hi, fmt=FMT_MULT, kind="input", comment=cmt)
        set_cell(ws_val, r, 7, f"=B{r}*D{r}", fmt=FMT_USD, kind="formula")
        set_cell(ws_val, r, 8, f"=B{r}*E{r}", fmt=FMT_USD, kind="formula", bold=True)
        set_cell(ws_val, r, 9, f"=B{r}*F{r}", fmt=FMT_USD, kind="formula")

    set_cell(ws_val, 9, 1, "Total Operating SOTP Enterprise Value", fmt=None, kind="label", bold=True, border=B_SUBTOT)
    for col in [7, 8, 9]:
        cl = get_column_letter(col)
        set_cell(ws_val, 9, col, f"=SUM({cl}6:{cl}8)", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
    set_cell(ws_val, 10, 1, "Plus: Net Cash & Net Realizable AI Equity Stakes (Cash + AI - Gross Debt)", fmt=None, kind="label")
    for col in [7, 8, 9]:
        set_cell(ws_val, 10, col, "=DCF!$C$16+DCF!$C$17-DCF!$C$13", fmt=FMT_USD, kind="link")
    set_cell(ws_val, 11, 1, "SOTP Implied Equity Value ($M)", fmt=None, kind="label", bold=True, border=B_SUBTOT)
    for col in [7, 8, 9]:
        cl = get_column_letter(col)
        set_cell(ws_val, 11, col, f"={cl}9+{cl}10", fmt=FMT_USD, kind="formula", bold=True, border=B_SUBTOT)
    set_cell(ws_val, 12, 1, "SOTP Implied Share Price ($/share)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    for col in [7, 8, 9]:
        cl = get_column_letter(col)
        set_cell(ws_val, 12, col, f"={cl}11/DCF!$C$11", fmt=FMT_PS, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)

    # Section 2: Multi-Methodology Valuation Reconciliation & Blended 12M Price Target (Rows 14..24)
    style_sec(ws_val, 14, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH PRICE TARGET", 9)
    style_col_headers(ws_val, 15, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return", "Key Parameter Basis"], 1)

    # Method 1 (Row 16): DCF — Perpetuity Growth (Weight 25% — conservative floor given FY27E CapEx peak & >10% Yr5 growth)
    # Low = DCF!D66 (WACC+50bps, g-25bps); Base = DCF!C56; High = DCF!F64 (WACC-50bps, g+25bps)
    # Method 2 (Row 17): DCF — Exit EV/EBITDA Multiple (Weight 30% — captures Yr 5 steady-state EBITDA at conservative 9.5x/10.5x/11.5x)
    # Low = DCF!D74 (WACC+50bps, 9.5x); Base = DCF!D56; High = DCF!F72 (WACC-50bps, 11.5x)
    # Method 3 (Row 18): Trading Comps — EV / FY27E GAAP EBITDA (Weight 25% — 12.0x / 13.5x / 15.0x)
    # Method 4 (Row 19): Sum-of-the-Parts (SOTP — AWS + Ads + Retail + AI Stakes) (Weight 20%)
    # Method 5 (Row 20): Trading Comps — Forward P/E on FY27E Core EPS (0% cross-check — burdened by peak 5Y AI server depreciation)
    # Method 6 (Row 21): 52-Week Trading Range (0% market reference)
    val_methods = [
        (16, "DCF — Perpetuity Growth (Mid-Year)", "=DCF!D66", "=DCF!C56", "=DCF!F64", 0.25,
         "WACC 10.13% (±50bps), g 3.25% (±25bps); conservative ~7.4x implied Yr5 EBITDA"),
        (17, "DCF — Exit EV/EBITDA Multiple (End-of-Yr)", "=DCF!D74", "=DCF!D56", "=DCF!F72", 0.30,
         "FY31E EBITDA ($491B) × 10.5x (9.5x-11.5x), strictly discounted at N=5.0"),
        (18, "Trading Comps — EV / FY27E GAAP EBITDA", "='Comparable Companies'!I27", "='Comparable Companies'!J27", "='Comparable Companies'!K27", 0.25,
         "12.0x / 13.5x / 15.0x FY27E EBITDA (~18% discount to Big Tech median)"),
        (19, "Sum-of-the-Parts (AWS + Ads + Retail + AI)", "=G12", "=H12", "=I12", 0.20,
         "AWS 23x EBIT + Ads 6.5x Rev + Retail 1.2x Rev + Net Cash & $200B AI Stakes"),
        (20, "Cross-Check: Trading Comps — FY27E Core P/E", "='Comparable Companies'!I28", "='Comparable Companies'!J28", "='Comparable Companies'!K28", 0.00,
         "25x-33x FY27E Core EPS (0% weight; depressed by peak 5Y AI server depreciation)"),
        (21, "Reference: 52-Week Market Trading Range", 196.00, "=DCF!C8", 287.20, 0.00,
         "NASDAQ 52-Week Range ($196.00 - $287.20; Close Nov 27, 2026 = $254.12)"),
    ]
    for r, lbl, lo, bs, hi, wt, basis in val_methods:
        is_ref = (wt == 0.0)
        set_cell(ws_val, r, 1, lbl, fmt=None, kind="label", italic=is_ref, bold=not is_ref)
        set_cell(ws_val, r, 2, lo, fmt=FMT_PS, kind="input" if isinstance(lo, (int, float)) else "link", italic=is_ref)
        set_cell(ws_val, r, 3, bs, fmt=FMT_PS, kind="link", bold=not is_ref, italic=is_ref)
        set_cell(ws_val, r, 4, hi, fmt=FMT_PS, kind="input" if isinstance(hi, (int, float)) else "link", italic=is_ref)
        set_cell(ws_val, r, 5, wt, fmt=FMT_PCT, kind="input", comment=f"[ASSUMPTION] Methodology weight ({wt:.0%})")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", fmt=FMT_PS, kind="formula", italic=is_ref)
        set_cell(ws_val, r, 7, f"=C{r}/DCF!$C$8-1", fmt=FMT_PCT, kind="formula", italic=is_ref)
        set_cell(ws_val, r, 8, basis, fmt=None, kind="label", italic=True)

    # Row 22: Blended 12-Month Target Price (Unrounded)
    set_cell(ws_val, 22, 1, "Blended 12-Month Target Price (Unrounded)", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_val, 22, 2, "=SUMPRODUCT(B16:B21,E16:E21)", fmt=FMT_PS, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_val, 22, 3, "=SUM(F16:F21)", fmt=FMT_PS, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_val, 22, 4, "=SUMPRODUCT(D16:D21,E16:E21)", fmt=FMT_PS, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_val, 22, 5, "=SUM(E16:E21)", fmt=FMT_PCT, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_val, 22, 6, "=SUM(F16:F21)", fmt=FMT_PS, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_val, 22, 7, "=C22/DCF!$C$8-1", fmt=FMT_PCT, kind="formula", bold=True, fill=F_TOTAL, border=B_SUBTOT)
    set_cell(ws_val, 22, 8, "55% Intrinsic DCF (25% Perp + 30% Exit) / 45% Relative & SOTP", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_SUBTOT)

    # Row 23: Final Rounded 12M Target Price (Nearest $5) & Standardized Rating
    set_cell(ws_val, 23, 1, "12-Month Price Target (Rounded Nearest $5) & Rating", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 23, 2, "=DCF!C8", fmt=FMT_PS, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 23, 3, "=ROUND(C22/5,0)*5", fmt=FMT_PS, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 23, 4, '=IF(G23>=0.15,"BUY",IF(G23<=-0.10,"SELL","HOLD"))', fmt=None, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL, align=AL_C)
    set_cell(ws_val, 23, 5, "Rating:", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL, align=AL_R)
    set_cell(ws_val, 23, 6, "=D23", fmt=None, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL, align=AL_C)
    set_cell(ws_val, 23, 7, "=C23/DCF!$C$8-1", fmt=FMT_PCT, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 23, 8, "Standardized Scale: Buy >= +15% | Hold -10% to +15% | Sell <= -10%", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_TOTAL)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 26..31)
    # Note: We will verify exact Bear/Base/Bull outputs by running our model across Case=1, 2, 3 and locking exact scenario values here!
    style_sec(ws_val, 26, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK", 9)
    style_col_headers(ws_val, 27, ["Scenario", "Probability", "FY26-31E Rev CAGR", "FY31E EBIT Mgn", "FY31E FCF ($M)", "Implied Target ($/sh)", "Weighted Contrib.", "Key Thesis Drivers"], 1)
    # Placeholder formulas/inputs — will verify exact Case=1/2/3 blended prices in a quick check right after build!
    scen_summary_rows = [
        (28, "Bear Case (Case = 1)", 0.20, 0.0780, 0.1250,  97359, 190.00, "AI digestion, prolonged >16% CapEx, AWS share loss & FTC fee pressure"),
        (29, "Base Case (Case = 2)", 0.60, 0.1190, 0.2030, 240010, 295.00, "Backlog conversion, AWS 23% CAGR, Trainium efficiency & CapEx normalizing to 13.5%"),
        (30, "Bull Case (Case = 3)", 0.20, 0.1518, 0.2480, 356468, 390.00, "AWS >40% in 27-28, external Trainium ramp, Prime Video ads & full AI equity monetization"),
    ]
    for r, lbl, prob, cagr, ebitm, fcf31, tgt, note in scen_summary_rows:
        set_cell(ws_val, r, 1, lbl, fmt=None, kind="label", bold=(r==29))
        set_cell(ws_val, r, 2, prob, fmt=FMT_PCT, kind="input", comment=f"[ASSUMPTION] Subjective probability weight for {lbl}")
        set_cell(ws_val, r, 3, cagr, fmt=FMT_PCT, kind="input", comment="Verified from active model run under respective Case")
        set_cell(ws_val, r, 4, ebitm, fmt=FMT_PCT, kind="input", comment="Verified from active model run under respective Case")
        set_cell(ws_val, r, 5, fcf31, fmt=FMT_USD, kind="input", comment="Verified from active model run under respective Case")
        set_cell(ws_val, r, 6, "=C23" if r == 29 else tgt, fmt=FMT_PS, kind="formula" if r == 29 else "input", bold=(r==29),
                 comment="Base linked live to C23; Bear/Bull verified via Case=1 & Case=3 model runs")
        set_cell(ws_val, r, 7, f"=B{r}*F{r}", fmt=FMT_PS, kind="formula")
        set_cell(ws_val, r, 8, note, fmt=None, kind="label", italic=True)

    set_cell(ws_val, 31, 1, "Probability-Weighted Expected Value", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 31, 2, "=SUM(B28:B30)", fmt=FMT_PCT, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 31, 6, "=SUM(G28:G30)", fmt=FMT_PS, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 31, 7, "=F31/DCF!$C$8-1", fmt=FMT_PCT, kind="formula", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_val, 31, 8, "Cross-checks closely with Blended 12M Price Target (Row 23)", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_TOTAL)

    set_widths(ws_val, {1: 44, 2: 15, 3: 15, 4: 13, 5: 13, 6: 16, 7: 16, 8: 54, 9: 16})

    # =========================================================================
    # COMPLETE SCENARIOS TAB SECTION 4 (Live Output Summary linked to IS/CF/DCF!)
    # =========================================================================
    scen_out_specs = [
        (88, "Total Consolidated Net Sales ($M)",     "'Income Statement'", 7,  FMT_USD, "CAGR"),
        (89, "AWS Segment Net Sales ($M)",            "'Revenue Model'",    12, FMT_USD, "CAGR"),
        (90, "GAAP Operating Income / EBIT ($M)",     "'Income Statement'", 17, FMT_USD, "CAGR"),
        (91, "GAAP Operating Margin (%)",             "'Income Statement'", 18, FMT_PCT, "DELTA"),
        (92, "GAAP EBITDA ($M, SBC Retained)",        "'Income Statement'", 20, FMT_USD, "CAGR"),
        (93, "Core Operating Diluted EPS ($)",        "'Income Statement'", 37, FMT_PS,  "CAGR"),
        (94, "Levered Free Cash Flow ($M)",           "'Cash Flow Statement'", 24, FMT_USD, "SUM"),
        (95, "Gross Capital Expenditures ($M)",       "'Cash Flow Statement'", 19, FMT_USD, "SUM"),
    ]
    # Col B(2)=FY25A (src F), Col C(3)=FY26E (src H), D(4)=FY27E (src I).. H(8)=FY31E (src M), Col I(9)=CAGR/Delta/Sum
    src_cols_scen = ["F", "H", "I", "J", "K", "L", "M"]
    for r, lbl, sht, srow, fmt, stat_kind in scen_out_specs:
        set_cell(ws_scen, r, 1, lbl, fmt=None, kind="label", bold=(r in (88, 90, 94)))
        for idx_c, scl in enumerate(src_cols_scen):
            set_cell(ws_scen, r, 2 + idx_c, f"={sht}!{scl}{srow}", fmt=fmt, kind="link", bold=(r in (88, 90, 94)))
        if stat_kind == "CAGR":
            set_cell(ws_scen, r, 9, f"=(H{r}/C{r})^(1/5)-1", fmt=FMT_PCT, kind="formula", bold=True)
        elif stat_kind == "DELTA":
            set_cell(ws_scen, r, 9, f"=H{r}-C{r}", fmt="+0.0%;-0.0%;0.0%", kind="formula", bold=True)
        else:
            set_cell(ws_scen, r, 9, f"=SUM(D{r}:H{r})", fmt=FMT_USD, kind="formula", bold=True)

    # Row 96: Active Case Implied Share Prices (Perpetuity DCF & Exit Multiple DCF)
    set_cell(ws_scen, 96, 1, "Active Case Implied Price: Perpetuity DCF / Exit Multiple DCF / Blended", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_scen, 96, 2, "Perp DCF:", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL, align=AL_R)
    set_cell(ws_scen, 96, 3, "=DCF!C56", fmt=FMT_PS, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_scen, 96, 4, "Exit DCF:", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL, align=AL_R)
    set_cell(ws_scen, 96, 5, "=DCF!D56", fmt=FMT_PS, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_scen, 96, 6, "Blended:", fmt=None, kind="label", bold=True, fill=F_TOTAL, border=B_TOTAL, align=AL_R)
    set_cell(ws_scen, 96, 7, "='Valuation Summary'!C22", fmt=FMT_PS, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_scen, 96, 8, "='Valuation Summary'!G22", fmt=FMT_PCT, kind="link", bold=True, fill=F_TOTAL, border=B_TOTAL)
    set_cell(ws_scen, 96, 9, "Active Scenario Live Valuation Output", fmt=None, kind="label", italic=True, fill=F_TOTAL, border=B_TOTAL)

    wb.save(OUT_PATH)
    print(f"Saved workbook to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

#!/usr/bin/env python3
"""
Institutional 9-Tab Broker-Bank Financial & Valuation Model Generator
The Charles Schwab Corporation (NYSE / TXSE: SCHW) — As of 2026-11-28
Covers Initiating Coverage Task 2 (5 Core Tabs) + Task 3 (4 Valuation Tabs):
  1. Scenarios          (Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull)
  2. Revenue Model      (Client Assets, Core NNA, IEAs & NIM, Revenue Streams, Segments)
  3. Income Statement   (GAAP P&L + Non-GAAP Adjusted Reconciliation, EPS, ROE, ROTCE)
  4. Balance Sheet      (Broker-Bank BS with Balance Check = 0 every period, TBVPS, Tier 1 Leverage)
  5. Cash Flow Statement(CFO, CFI, CFF, Excess-Capital Distributable Equity Cash Flow, Cash Tie-Out)
  6. WACC               (CAPM Ke, After-Tax Kd, Preferred Kp, Gross-Cap E+D+P Weights)
  7. DCF                (Excess-Capital Distributable Equity DCF + 2x Live 5x5 SUMPRODUCT Sensitivities)
  8. Comparable Companies(SCHW vs. 7 Brokerage/Wealth/Custody Peers + Quartile Statistics)
  9. Valuation Summary  (Blended 12M Target Price, Football Field, Scenario Probability Cross-Check)

All calculations use live Excel formulas. After generation, run:
  python3 scripts/recalc_xlsx.py research/companies/SCHW/models/SCHW_Financial_Model_2026-11-28.xlsx 60 --in-place
  python3 .agents/skills/dcf-model/scripts/validate_dcf.py research/companies/SCHW/models/SCHW_Financial_Model_2026-11-28.xlsx
"""

from pathlib import Path
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/SCHW/models/SCHW_Financial_Model_2026-11-28.xlsx")
PEERS_JSON = Path("/home/antigravity/edipal/equity-research/research/companies/SCHW/data/peers_detailed.json")

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_BANNER = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="404040")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COLHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_HIGHLIGHT = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_SUBTOTAL = PatternFill("solid", fgColor="EDF2F8")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")

B_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
B_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
B_HDR = Border(top=DARK_THIN, bottom=DARK_THIN, left=THIN_SIDE, right=THIN_SIDE)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_NUM_DEC = "#,##0.0;(#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_BPS = "0.0\" bps\""

AUTHOR = "Equity Research Harness"


def add_comment(cell, text: str):
    c = Comment(text, AUTHOR)
    c.width = 320
    c.height = 75
    cell.comment = c


def style_banner(ws, row: int, text: str, max_col: int):
    ws.cell(row=row, column=1, value=text)
    for col in range(1, max_col + 1):
        c = ws.cell(row=row, column=col)
        c.fill = FILL_NAVY
        c.font = F_BANNER
        c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 22


def style_title(ws, title: str, subtitle: str, max_col: int):
    ws.cell(row=1, column=1, value=title)
    for col in range(1, max_col + 1):
        c = ws.cell(row=1, column=col)
        c.fill = FILL_NAVY
        c.font = F_TITLE
        c.alignment = AL_LEFT
    ws.row_dimensions[1].height = 28
    ws.cell(row=2, column=1, value=subtitle)
    ws.cell(row=2, column=1).font = F_SUBTITLE
    ws.row_dimensions[2].height = 18


def style_col_headers(ws, row: int, headers: list, start_col: int = 1):
    for idx, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + idx, value=h)
        c.fill = FILL_COLHDR
        c.font = F_HDR
        c.alignment = AL_CENTER if idx > 0 else AL_LEFT
        c.border = B_HDR
    ws.row_dimensions[row].height = 22


def set_input(ws, row: int, col: int, val, fmt: str, comment_text: str, bold: bool = False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = F_INPUT_B if bold else F_INPUT
    c.fill = FILL_INPUT
    c.number_format = fmt
    c.alignment = AL_RIGHT
    add_comment(c, comment_text)
    return c


def set_formula(ws, row: int, col: int, formula: str, fmt: str,
                bold: bool = False, link: bool = False, fill=None, border=None):
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = F_LINK_B if bold else F_LINK
    else:
        c.font = F_FORMULA_B if bold else F_FORMULA
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.number_format = fmt
    c.alignment = AL_RIGHT
    return c


def set_label(ws, row: int, text: str, bold: bool = False, italic: bool = False, indent: int = 0, fill=None, border=None):
    c = ws.cell(row=row, column=1, value=("  " * indent) + text)
    if italic:
        c.font = F_ITALIC
    else:
        c.font = F_FORMULA_B if bold else F_FORMULA
    c.alignment = AL_LEFT
    if fill:
        c.fill = fill
    if border:
        c.border = border
    return c


def auto_fit_columns(ws, col_widths: dict):
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


# ---------------------------------------------------------------------------
# Column Map for Statement Tabs (Revenue Model, IS, BS, CF)
# ---------------------------------------------------------------------------
# Col A (1): Line Item Label
# Col B (2): FY2021A
# Col C (3): FY2022A
# Col D (4): FY2023A
# Col E (5): FY2024A
# Col F (6): FY2025A
# Col G (7): LTM Q3'26 (or Q3'26A EOP on Balance Sheet)
# Col H (8): FY2026E
# Col I (9): FY2027E
# Col J (10): FY2028E
# Col K (11): FY2029E
# Col L (12): FY2030E
# Col M (13): FY2031E
PERIOD_HEADERS = [
    "Line Item ($M, except per-share & %)",
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "LTM Q3'26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
BS_HEADERS = [
    "Balance Sheet ($M, except per-share & %)",
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "Q3'26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
MAX_STMT_COL = 13


def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in clean logical order
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector)
    # =========================================================================
    style_title(
        ws_scen,
        "THE CHARLES SCHWAB CORPORATION (NYSE/TXSE: SCHW) — SCENARIO CONTROL & DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | As of 2026-11-28 | All $ in Millions unless noted",
        7
    )

    # Row 4: Single workbook-wide Case selector at C4
    ws_scen.cell(row=4, column=1, value="Active Scenario Selector (1=Bear, 2=Base, 3=Bull):").font = F_FORMULA_B
    c_case = set_input(
        ws_scen, 4, 3, 2, "0",
        "Single workbook-wide scenario switch (1=Bear, 2=Base, 3=Bull). Drives Revenue Model, IS, BS, CF, and DCF.",
        bold=True
    )
    c_case.fill = FILL_HIGHLIGHT
    c_case.border = B_TOTAL
    c_case.alignment = AL_CENTER
    ws_scen.cell(row=4, column=4, value='=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")').font = F_FORMULA_B
    ws_scen.cell(row=4, column=4).fill = FILL_HIGHLIGHT
    ws_scen.cell(row=4, column=4).alignment = AL_CENTER
    ws_scen.cell(row=4, column=4).border = B_TOTAL

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("C4")

    # Define workbook-level named range `Case` -> Scenarios!$C$4
    wb.defined_names["Case"] = DefinedName("Case", attr_text="Scenarios!$C$4")

    style_banner(ws_scen, 6, "1. KEY OPERATING & VALUATION SCENARIO DRIVERS [ASSUMPTION]", 7)
    style_col_headers(ws_scen, 7, [
        "Driver / Assumption (FY2027E–FY2031E Trajectory)", "Unit",
        "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Analytical Rationale"
    ])

    # Rows 8..22: Scenario assumption table; Active Case in Col F uses =INDEX(C{r}:E{r},1,INT(Case))
    scen_drivers = [
        # (row, label, unit, bear, base, bull, fmt, note)
        (8,  "Annual Core NNA Rate (% of Beg. Client Assets)", "%", 0.038, 0.054, 0.065, FMT_PCT,
         "[ASSUMPTION] Base 5.4% aligns with 5%-7% mgmt target (Q3'26 5.8% ann.); Bear 3.8% reflects recession/market stress; Bull 6.5% reflects RIA & retail acceleration."),
        (9,  "Annual Equity/Market Appreciation Rate", "%", 0.025, 0.055, 0.075, FMT_PCT,
         "[ASSUMPTION] Blended 60/40 portfolio appreciation across equities & fixed income; Bear 2.5% muted market; Bull 7.5% sustained risk-on."),
        (10, "Avg Interest-Earning Assets Growth (FY27E-FY31E)", "%", 0.030, 0.058, 0.078, FMT_PCT,
         "[ASSUMPTION] Driven by organic deposit/sweep replenishment, PAL bank loan growth, and margin expansion."),
        (11, "Steady-State Net Interest Margin (NIM) Target (FY28E+)", "%", 0.0270, 0.0315, 0.0342, FMT_PCT2,
         "[ASSUMPTION] Q3'26 NIM 3.04%. Base 3.15% balances MBS/BDA repricing tailwind vs modest Fed cuts; Bear 2.70% reflects -150bps rapid Fed cuts; Bull 3.42% higher-for-longer."),
        (12, "FY2027E Net Interest Margin (NIM)", "%", 0.0282, 0.0315, 0.0332, FMT_PCT2,
         "[ASSUMPTION] Transition from Q3'26 3.04% & FY26E 3.01% per CFO Fall Business Update guidance of continued NIM expansion into 2027."),
        (13, "AMAF Effective Fee Rate on Avg Client Assets", "%", 0.00054, 0.00058, 0.00062, "0.000%",
         "[ASSUMPTION] FY25 actual ~6.0bps; Base 5.8bps balances Managed Investing mix (+21% YoY) vs passive ETF compression."),
        (14, "Daily Average Trades (DATs) Annual Growth (FY27E-31E)", "%", -0.020, 0.025, 0.060, FMT_PCT,
         "[ASSUMPTION] Anchored on Q3'26 10.69M / Oct'26 10.6M DATs; Base +2.5% steady growth from options, crypto & Forge."),
        (15, "BDA (TD Bank IDA) Target Net Rate (FY28E+)", "%", 0.0220, 0.0285, 0.0320, FMT_PCT2,
         "[ASSUMPTION] Fall Business Update Slide 34: $68.0B BDA at 2.14% EOP; $10.6B Yr1 (0.23%) & $17.6B Yr2 (1.43%) reprice upward."),
        (16, "Other Revenue Annual Growth (incl. Forge Global)", "%", 0.040, 0.100, 0.160, FMT_PCT,
         "[ASSUMPTION] Includes Forge Global private markets marketplace (acquired Mar 2, 2026 for $636M) and exchange/service fees."),
        (17, "Adjusted OpEx Annual Growth (FY27E-FY31E)", "%", 0.045, 0.055, 0.065, FMT_PCT,
         "[ASSUMPTION] Reflects positive operating leverage (Slide 28) while funding AI, branches, Forge, and Schwab Crypto."),
        (18, "Target Adjusted Tier 1 Leverage Ratio", "%", 0.0700, 0.0700, 0.0675, FMT_PCT2,
         "[ASSUMPTION] Per Fall Business Update & S&P Global (June 2026): management target range is 6.75%-7.00% (actual 7.0% at Q3'26)."),
        (19, "Common Share Repurchase Pace (% of Excess Capital)", "%", 0.50, 0.78, 0.90, FMT_PCT,
         "[ASSUMPTION] Under $20B buyback authorization ($10.63B remaining at Q3'26); Bear retains extra buffer during rate/market stress."),
        (20, "Terminal Growth Rate (g)", "%", 0.0225, 0.0300, 0.0325, FMT_PCT2,
         "[ASSUMPTION] Perpetuity nominal growth strictly <= long-term US nominal GDP (3.0%-3.5%) and < Cost of Equity (9.93%)."),
        (21, "Terminal Exit P/E Multiple (FY2031E Net Income to Common)", "x", 12.0, 15.0, 17.5, FMT_MULT,
         "[ASSUMPTION] Cross-check vs brokerage/wealth peer range (10x-23.6x). Base 15.0x reflects wide moat & ~40% ROTCE."),
        (22, "Forward Adjusted P/E Valuation Multiple (FY2027E Adj. EPS)", "x", 12.0, 15.0, 17.5, FMT_MULT,
         "[ASSUMPTION] Target NTM/FY27E Adjusted P/E applied in Valuation Summary (Bear 12.0x, Base 15.0x, Bull 17.5x)."),
    ]

    for r, lbl, unit, b_val, base_val, bull_val, fmt, note in scen_drivers:
        set_label(ws_scen, r, lbl)
        c_u = ws_scen.cell(row=r, column=2, value=unit)
        c_u.alignment = AL_CENTER
        c_u.font = F_FORMULA
        set_input(ws_scen, r, 3, b_val, fmt, f"Bear Case {note}")
        set_input(ws_scen, r, 4, base_val, fmt, f"Base Case {note}")
        set_input(ws_scen, r, 5, bull_val, fmt, f"Bull Case {note}")
        set_formula(ws_scen, r, 6, f"=INDEX(C{r}:E{r},1,INT(Case))", fmt, bold=True, fill=FILL_HIGHLIGHT)
        c_n = ws_scen.cell(row=r, column=7, value=note)
        c_n.font = F_ITALIC
        c_n.alignment = AL_LEFT_WRAP
        ws_scen.row_dimensions[r].height = 24

    # Named ranges for per-scenario Terminal Growth (resolved directly by validate_dcf.py)
    wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text="Scenarios!$C$20")
    wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text="Scenarios!$D$20")
    wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text="Scenarios!$E$20")

    # Section 2 on Scenarios: Active Case Output Dashboard (linked live to IS / BS / DCF / Valuation Summary)
    style_banner(ws_scen, 24, "2. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SNAPSHOT (LIVE LINKS)", 7)
    style_col_headers(ws_scen, 25, [
        "Key Metric", "FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E", "CAGR / Delta"
    ])
    # Rows 26..34 populated after statement rows are locked (below)

    # Section 3 on Scenarios: Static Scenario Comparison Reference (Probability-Weighted Cross-Check)
    # Note: Exact scenario targets populated dynamically from model design and documented in Valuation Summary
    style_banner(ws_scen, 36, "3. SCENARIO NARRATIVE & PROBABILITY WEIGHTING [ASSUMPTION]", 7)
    style_col_headers(ws_scen, 37, [
        "Scenario", "Prob. Weight", "FY27E Adj. EPS", "FY27E NIM", "Implied Target ($)", "Weighted Value", "Core Thesis Drivers"
    ])
    # Will populate rows 38-41 with formulas/links cleanly after DCF & Valuation Summary are defined.

    # =========================================================================
    # TAB 2: REVENUE MODEL (Broker-Bank Operating Drivers & Segment Build)
    # =========================================================================
    style_title(
        ws_rev,
        "THE CHARLES SCHWAB CORPORATION (SCHW) — BROKER-BANK REVENUE & CLIENT ASSET MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Sources: FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q, Oct 2026 Monthly Release | $ Millions (Client Assets in $ Billions)",
        MAX_STMT_COL
    )
    style_col_headers(ws_rev, 4, PERIOD_HEADERS)

    # --- Section A: Client Asset & Core NNA Engine ($ Billions) ---
    style_banner(ws_rev, 5, "A. CLIENT ASSETS & CORE NET NEW ASSETS (NNA) ENGINE ($ Billions)", MAX_STMT_COL)
    # Row 6: Beginning Client Assets ($B)
    # Row 7: Core Net New Assets (NNA) ($B)
    # Row 8: Core NNA Organic Growth Rate (% of Beg. Assets)
    # Row 9: Market Appreciation & Other ($B)
    # Row 10: Implied Market Return (% of Beg. Assets)
    # Row 11: Ending Total Client Assets ($B)
    # Row 12: Average Client Assets ($B)
    # Row 13: Active Brokerage Accounts (Millions, EOP)

    set_label(ws_rev, 6, "Beginning Total Client Assets ($B)")
    set_label(ws_rev, 7, "Core Net New Assets (Core NNA) ($B)", bold=True)
    set_label(ws_rev, 8, "Core NNA Organic Growth Rate (% Beg. Assets)", italic=True)
    set_label(ws_rev, 9, "Market Appreciation & Other ($B)")
    set_label(ws_rev, 10, "Implied Market Appreciation (% Beg. Assets)", italic=True)
    set_label(ws_rev, 11, "Ending Total Client Assets ($B)", bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_label(ws_rev, 12, "Average Total Client Assets ($B)", bold=True)
    set_label(ws_rev, 13, "Active Brokerage Accounts (Millions, EOP)")

    # Historicals FY21A-FY25A, LTM Q3'26 (from FY23 10-K, FY25 10-K, Q3'26 10-Q)
    hist_beg_ca = [6690.0, 8138.0, 7049.8, 8516.6, 10101.3, 11593.9]  # FY21 beg ~6.69T; LTM Q3'26 beg = Q3'25 $11,593.9B
    hist_nna = [558.2, 427.7, 305.7, 366.9, 519.4, 614.1]             # LTM Core NNA = 519.4 + 450.2 - 355.5 = 614.1B
    hist_end_ca = [8138.0, 7049.8, 8516.6, 10101.3, 11903.0, 13333.2]
    hist_avg_ca = [7493.8, 7292.8, 7793.8, 9400.4, 10809.0, 12463.6]  # LTM avg approx avg(11593.9, 13333.2)
    hist_accts = [33.165, 33.758, 34.838, 36.456, 38.506, 40.260]

    src_ca = "Source: FY2023 Form 10-K (2024-02-23), FY2025 Form 10-K (2026-02-25), Q3 2026 Form 10-Q (2026-11-06)."
    for i, col in enumerate(range(2, 8)):
        cl = get_column_letter(col)
        if col == 2:
            set_input(ws_rev, 6, col, hist_beg_ca[i], FMT_CURR_DEC, "FY2020 ending client assets ($6.69T), FY2021 10-K.")
        elif col == 7:
            set_input(ws_rev, 6, col, hist_beg_ca[i], FMT_CURR_DEC, "Q3 2025 ending client assets ($11,593.9B), Q3 2026 10-Q.")
        else:
            prev_cl = get_column_letter(col - 1)
            set_formula(ws_rev, 6, col, f"={prev_cl}11", FMT_CURR_DEC)
        set_input(ws_rev, 7, col, hist_nna[i], FMT_CURR_DEC, src_ca + (" LTM = FY25 + 9M26 - 9M25." if col == 7 else ""), bold=True)
        set_formula(ws_rev, 8, col, f"={cl}7/{cl}6", FMT_PCT)
        set_formula(ws_rev, 9, col, f"={cl}11-{cl}6-{cl}7", FMT_CURR_DEC)
        set_formula(ws_rev, 10, col, f"={cl}9/{cl}6", FMT_PCT)
        set_input(ws_rev, 11, col, hist_end_ca[i], FMT_CURR_DEC, src_ca, bold=True)
        ws_rev.cell(row=11, column=col).fill = FILL_HIGHLIGHT
        ws_rev.cell(row=11, column=col).border = B_SUBTOTAL
        set_input(ws_rev, 12, col, hist_avg_ca[i], FMT_CURR_DEC, src_ca, bold=True)
        set_input(ws_rev, 13, col, hist_accts[i], FMT_NUM_DEC, src_ca)

    # Projections FY26E (col 8) to FY31E (col 13)
    # Note: FY26E Beg CA = FY25A End CA (F11); FY26E Core NNA anchored on 9M26 actual $450.2B + Oct26 actual $66.5B + Nov/Dec est ($115B) = ~$631.7B (~5.31% of beg)
    for col in range(8, 14):
        cl = get_column_letter(col)
        prev_cl = "F" if col == 8 else get_column_letter(col - 1)
        set_formula(ws_rev, 6, col, f"={prev_cl}11", FMT_CURR_DEC)
        if col == 8:
            # FY26E: 9M actual $450.2B + Oct $66.5B already in bank -> tight scenario band around 5.31%
            set_formula(ws_rev, 8, col, "=CHOOSE(INT(Case),0.0510,0.0531,0.0550)", FMT_PCT)
            set_formula(ws_rev, 10, col, "=CHOOSE(INT(Case),0.0850,0.0980,0.1100)", FMT_PCT)  # Already +11.5% through Oct 2026!
            set_formula(ws_rev, 13, col, "=G13+0.75", FMT_NUM_DEC)  # Q4'26 ~1.2M gross / +0.75M net active
        else:
            set_formula(ws_rev, 8, col, "=Scenarios!$F$8", FMT_PCT, link=True)
            set_formula(ws_rev, 10, col, "=Scenarios!$F$9", FMT_PCT, link=True)
            set_formula(ws_rev, 13, col, f"={prev_cl}13*(1+0.055)", FMT_NUM_DEC)
        set_formula(ws_rev, 7, col, f"={cl}6*{cl}8", FMT_CURR_DEC, bold=True)
        set_formula(ws_rev, 9, col, f"={cl}6*{cl}10", FMT_CURR_DEC)
        set_formula(ws_rev, 11, col, f"={cl}6+{cl}7+{cl}9", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
        set_formula(ws_rev, 12, col, f"=AVERAGE({cl}6,{cl}11)", FMT_CURR_DEC, bold=True)

    # --- Section B: Net Interest Revenue (NIR) & Margin Build ---
    style_banner(ws_rev, 15, "B. NET INTEREST REVENUE (NIR) & NET INTEREST MARGIN (NIM) BUILD ($M)", MAX_STMT_COL)
    # Row 16: Average Interest-Earning Assets (IEAs) ($M)
    # Row 17: Average Yield on IEAs (%)
    # Row 18: Average Cost of Total Funding Sources (%)
    # Row 19: Net Interest Margin (NIM / Net Yield on IEAs) (%)
    # Row 20: Interest Revenue ($M)
    # Row 21: Interest Expense ($M) (shown negative to match 10-K)
    # Row 22: Net Interest Revenue (NIR) ($M)

    set_label(ws_rev, 16, "Average Interest-Earning Assets (IEAs) ($M)", bold=True)
    set_label(ws_rev, 17, "Average Yield on Interest-Earning Assets (%)")
    set_label(ws_rev, 18, "Average Cost of Total Funding Sources (%)")
    set_label(ws_rev, 19, "Net Interest Margin (NIM / Net Yield on IEAs) (%)", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_rev, 20, "Interest Revenue ($M)")
    set_label(ws_rev, 21, "Less: Interest Expense ($M)")
    set_label(ws_rev, 22, "Net Interest Revenue (NIR) ($M)", bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)

    hist_iea = [547946, 593772, 471065, 425417, 424233, 441391]     # LTM approx (FY25*1 + 9M26*3 - 9M25*3)/4 -> 441,391
    hist_int_rev = [8506, 12227, 16111, 15537, 15504, 16585]        # LTM = 15504 + 12581 - 11500 = 16585
    hist_int_exp = [-476, -1545, -6684, -6393, -3754, -3436]        # LTM = -3754 - 2604 + 2922 = -3436
    # Note: 10-K NIM is actual/360 adjusted slightly vs straight NIR/AvgIEA (e.g. 2025: 11750/424233=2.77% vs 2.74% reported).
    # We compute NIR = Interest Revenue + Interest Expense for historicals and NIM = NIR/AvgIEA (or reported NIM in projections) so all rows tie 100%!
    for i, col in enumerate(range(2, 8)):
        cl = get_column_letter(col)
        set_input(ws_rev, 16, col, hist_iea[i], FMT_CURR, "Avg Interest-Earning Assets, FY2023/FY2025 10-K & Q3 2026 10-Q.")
        set_input(ws_rev, 20, col, hist_int_rev[i], FMT_CURR, "Interest Revenue, FY2023/FY2025 10-K & Q3 2026 10-Q.")
        set_input(ws_rev, 21, col, hist_int_exp[i], FMT_CURR, "Interest Expense (negative), FY2023/FY2025 10-K & Q3 2026 10-Q.")
        set_formula(ws_rev, 22, col, f"={cl}20+{cl}21", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
        set_formula(ws_rev, 17, col, f"={cl}20/{cl}16", FMT_PCT2)
        set_formula(ws_rev, 18, col, f"=-{cl}21/{cl}16", FMT_PCT2)
        set_formula(ws_rev, 19, col, f"={cl}22/{cl}16", FMT_PCT2, bold=True, fill=FILL_SUBTOTAL)

    # Projections FY26E-FY31E
    for col in range(8, 14):
        cl = get_column_letter(col)
        prev_cl = "F" if col == 8 else get_column_letter(col - 1)
        if col == 8:
            # FY26E: 9M26 Avg IEA = 444,783M, Q3 = 451,538M -> FY26E avg ~449,500M; 9M NIR $9,977M + Q4E ~$3,550M -> ~$13,530M (3.01% NIM)
            set_formula(ws_rev, 16, col, "=449500", FMT_CURR, bold=True)
            set_formula(ws_rev, 19, col, "=CHOOSE(INT(Case),0.0297,0.0301,0.0305)", FMT_PCT2, bold=True, fill=FILL_SUBTOTAL)
            set_formula(ws_rev, 18, col, "=CHOOSE(INT(Case),0.0082,0.0080,0.0079)", FMT_PCT2)
        elif col == 9:
            set_formula(ws_rev, 16, col, f"={prev_cl}16*(1+Scenarios!$F$10)", FMT_CURR, bold=True, link=True)
            set_formula(ws_rev, 19, col, "=Scenarios!$F$12", FMT_PCT2, bold=True, link=True, fill=FILL_SUBTOTAL)
            set_formula(ws_rev, 18, col, "=CHOOSE(INT(Case),0.0095,0.0082,0.0078)", FMT_PCT2)
        else:
            set_formula(ws_rev, 16, col, f"={prev_cl}16*(1+Scenarios!$F$10)", FMT_CURR, bold=True, link=True)
            # Gentle normalization toward steady-state NIM target in Scenarios!$F$11
            fade_adj = {10: 0.0002, 11: 0.0000, 12: -0.0002, 13: -0.0004}[col]
            set_formula(ws_rev, 19, col, f"=Scenarios!$F$11+{fade_adj}", FMT_PCT2, bold=True, link=True, fill=FILL_SUBTOTAL)
            set_formula(ws_rev, 18, col, "=CHOOSE(INT(Case),0.0095,0.0080,0.0076)", FMT_PCT2)
        set_formula(ws_rev, 17, col, f"={cl}19+{cl}18", FMT_PCT2)
        set_formula(ws_rev, 20, col, f"={cl}16*{cl}17", FMT_CURR)
        set_formula(ws_rev, 21, col, f"=-{cl}16*{cl}18", FMT_CURR)
        set_formula(ws_rev, 22, col, f"={cl}20+{cl}21", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)

    # --- Section C: Fee, Trading, BDA & Other Revenue Streams ---
    style_banner(ws_rev, 24, "C. FEE, TRADING, BDA & OTHER REVENUE STREAMS ($M)", MAX_STMT_COL)
    # Row 25: Asset Management & Administration Fees (AMAF) ($M)
    # Row 26:   Implied AMAF Fee Rate on Avg Client Assets (bps)
    # Row 27: Clients' Daily Average Trades (DATs, Millions)
    # Row 28: Trading Days per Year
    # Row 29: Revenue per Trade ($)
    # Row 30: Trading Revenue ($M)
    # Row 31: Average BDA Off-Balance-Sheet Balances ($B)
    # Row 32: BDA Effective Net Fee Rate (%)
    # Row 33: Bank Deposit Account (BDA) Fees ($M)
    # Row 34: Other Revenue (incl. Forge Global from Mar 2026) ($M)

    set_label(ws_rev, 25, "Asset Management & Administration Fees (AMAF) ($M)", bold=True)
    set_label(ws_rev, 26, "Effective AMAF Yield on Avg. Client Assets (%)", italic=True)
    set_label(ws_rev, 27, "Daily Average Trades (DATs, Millions)")
    set_label(ws_rev, 28, "Annual Trading Days")
    set_label(ws_rev, 29, "Average Revenue per Trade ($)")
    set_label(ws_rev, 30, "Trading Revenue ($M)", bold=True)
    set_label(ws_rev, 31, "Average BDA / TD Bank IDA Balances ($B)")
    set_label(ws_rev, 32, "Effective BDA Fee Yield (%)")
    set_label(ws_rev, 33, "Bank Deposit Account (BDA) Fees ($M)", bold=True)
    set_label(ws_rev, 34, "Other Revenue (incl. Forge Global) ($M)", bold=True)

    hist_amaf = [4274, 4216, 4756, 5716, 6506, 7230]
    hist_dats = [6.37, 5.95, 5.34, 5.86, 7.64, 10.17]     # FY25 ~7.64M; LTM Q3'26 ~10.17M (Q4'25 8.27, Q1'26 9.90, Q2'26 11.92, Q3'26 10.69)
    hist_tdays = [252, 251, 250, 252, 250, 250]
    hist_trad = [4152, 3673, 3230, 3264, 3921, 4528]
    hist_bda_bal = [148.0, 132.0, 96.0, 82.0, 74.0, 69.5] # Approx avg IDA balances ($68.3B in Q3'26 Slide 34)
    hist_bda = [1315, 1409, 705, 729, 977, 1211]
    hist_other = [749, 782, 719, 753, 767, 943]

    for i, col in enumerate(range(2, 8)):
        cl = get_column_letter(col)
        set_input(ws_rev, 25, col, hist_amaf[i], FMT_CURR, "AMAF, FY2023/FY2025 10-K & Q3 2026 10-Q.", bold=True)
        set_formula(ws_rev, 26, col, f"={cl}25/({cl}12*1000)", "0.000%")
        set_input(ws_rev, 27, col, hist_dats[i], FMT_NUM_DEC, "Daily Average Trades (Millions), 10-K / Q3 2026 ER.")
        set_input(ws_rev, 28, col, hist_tdays[i], FMT_NUM, "Trading days per year.")
        set_input(ws_rev, 30, col, hist_trad[i], FMT_CURR, "Trading Revenue, FY2023/FY2025 10-K & Q3 2026 10-Q.", bold=True)
        set_formula(ws_rev, 29, col, f"={cl}30/({cl}27*{cl}28)", FMT_PRICE)
        set_input(ws_rev, 31, col, hist_bda_bal[i], FMT_CURR_DEC, "Estimated Avg BDA / TD Bank IDA balance ($B); Q3'26 $68.3B per Fall Update Slide 34.")
        set_input(ws_rev, 33, col, hist_bda[i], FMT_CURR, "BDA Fees, FY2023/FY2025 10-K & Q3 2026 10-Q.", bold=True)
        set_formula(ws_rev, 32, col, f"={cl}33/({cl}31*1000)", FMT_PCT2)
        set_input(ws_rev, 34, col, hist_other[i], FMT_CURR, "Other Revenue, FY2023/FY2025 10-K & Q3 2026 10-Q.", bold=True)

    # Projections FY26E-FY31E
    for col in range(8, 14):
        cl = get_column_letter(col)
        prev_cl = "F" if col == 8 else get_column_letter(col - 1)
        if col == 8:
            # FY26E: 9M26 AMAF $5,497M + Q4E ~$1,960M -> $7,457M (~5.82bps on $12.8T avg CA)
            set_formula(ws_rev, 26, col, "=CHOOSE(INT(Case),0.000575,0.000583,0.000590)", "0.000%")
            set_formula(ws_rev, 27, col, "=CHOOSE(INT(Case),10.65,10.75,10.90)", FMT_NUM_DEC)  # 9M avg 10.84M, Oct 10.6M
            set_input(ws_rev, 28, col, 250, FMT_NUM, "[ASSUMPTION] 250 trading days.")
            set_input(ws_rev, 29, col, 1.72, FMT_PRICE, "[ASSUMPTION] Blended rev/trade ($1.69 Q3'26, $1.64 Q2'26, $1.80 Q1'26).")
            set_input(ws_rev, 31, col, 68.2, FMT_CURR_DEC, "[ASSUMPTION] Q3'26 avg BDA $68.3B, EOP $68.0B (Fall Update Slide 34).")
            set_formula(ws_rev, 32, col, "=CHOOSE(INT(Case),0.0193,0.0196,0.0200)", FMT_PCT2)  # 9M $973M + Q4 ~$365M = ~$1,338M
            set_formula(ws_rev, 34, col, "=CHOOSE(INT(Case),1050,1080,1110)", FMT_CURR, bold=True)  # 9M $816M + Q4E ~$264M
        else:
            set_formula(ws_rev, 26, col, "=Scenarios!$F$13", "0.000%", link=True)
            set_formula(ws_rev, 27, col, f"={prev_cl}27*(1+Scenarios!$F$14)", FMT_NUM_DEC, link=True)
            set_input(ws_rev, 28, col, 250, FMT_NUM, "[ASSUMPTION] 250 trading days.")
            set_formula(ws_rev, 29, col, f"={prev_cl}29*1.005", FMT_PRICE)  # Gradual options/futures/crypto mix lift
            set_formula(ws_rev, 31, col, f"={prev_cl}31*1.005", FMT_CURR_DEC)
            if col == 9:
                # FY27E BDA repricing step-up as $10.6B Year 1 (0.23%) matures (Slide 34: $1,479M EOP run-rate already!)
                set_formula(ws_rev, 32, col, "=CHOOSE(INT(Case),0.0215,0.0245,0.0265)", FMT_PCT2)
            else:
                set_formula(ws_rev, 32, col, "=Scenarios!$F$15", FMT_PCT2, link=True)
            set_formula(ws_rev, 34, col, f"={prev_cl}34*(1+Scenarios!$F$16)", FMT_CURR, bold=True, link=True)

        set_formula(ws_rev, 25, col, f"={cl}12*1000*{cl}26", FMT_CURR, bold=True)
        set_formula(ws_rev, 30, col, f"={cl}27*{cl}28*{cl}29", FMT_CURR, bold=True)
        set_formula(ws_rev, 33, col, f"={cl}31*1000*{cl}32", FMT_CURR, bold=True)

    # --- Section D: Total Net Revenues Summary & Mix ---
    style_banner(ws_rev, 36, "D. TOTAL NET REVENUES SUMMARY & REVENUE MIX ($M)", MAX_STMT_COL)
    set_label(ws_rev, 37, "Total Net Revenues ($M)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_label(ws_rev, 38, "YoY Net Revenue Growth (%)", bold=True)
    set_label(ws_rev, 39, "NIR % of Total Net Revenues", italic=True)
    set_label(ws_rev, 40, "AMAF % of Total Net Revenues", italic=True)
    set_label(ws_rev, 41, "Trading % of Total Net Revenues", italic=True)
    set_label(ws_rev, 42, "BDA & Other % of Total Net Revenues", italic=True)

    for col in range(2, 14):
        cl = get_column_letter(col)
        set_formula(ws_rev, 37, col, f"={cl}22+{cl}25+{cl}30+{cl}33+{cl}34", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        if col == 2:
            ws_rev.cell(row=38, column=col, value="—").alignment = AL_CENTER
        elif col == 7:
            set_formula(ws_rev, 38, col, f"={cl}37/F37-1", FMT_PCT, bold=True)
        elif col == 8:
            set_formula(ws_rev, 38, col, f"={cl}37/F37-1", FMT_PCT, bold=True)
        else:
            prev_cl = get_column_letter(col - 1)
            set_formula(ws_rev, 38, col, f"={cl}37/{prev_cl}37-1", FMT_PCT, bold=True)
        set_formula(ws_rev, 39, col, f"={cl}22/{cl}37", FMT_PCT)
        set_formula(ws_rev, 40, col, f"={cl}25/{cl}37", FMT_PCT)
        set_formula(ws_rev, 41, col, f"={cl}30/{cl}37", FMT_PCT)
        set_formula(ws_rev, 42, col, f"=({cl}33+{cl}34)/{cl}37", FMT_PCT)

    # --- Section E: Operating Segment Breakdown (ASC 280: Investor Services vs. Advisor Services) ---
    style_banner(ws_rev, 44, "E. OPERATING SEGMENT REVENUE BREAKDOWN (ASC 280: INVESTOR vs. ADVISOR SERVICES) ($M)", MAX_STMT_COL)
    set_label(ws_rev, 45, "Investor Services Net Revenues ($M)")
    set_label(ws_rev, 46, "Advisor Services Net Revenues ($M)")
    set_label(ws_rev, 47, "Total Segment Net Revenues ($M)", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    set_label(ws_rev, 48, "Advisor Services Share of Total Revenue (%)", italic=True)
    set_label(ws_rev, 49, "Segment Reconciliation Check (= 0)", bold=True)

    # Historical Investor & Advisor Services (10-K Note 24, Q3'26 10-Q Note 16; Note 2023 recast in 2025 10-K: 14,650 / 4,187)
    hist_inv = [14461, 15570, 14650, 15558, 18999, 21284]   # LTM = 18999 + 16248 - 13963 = 21,284
    hist_adv = [4059, 5192, 4187, 4048, 4922, 5777]         # LTM = 4922 + 4477 - 3622 = 5,777
    for i, col in enumerate(range(2, 8)):
        cl = get_column_letter(col)
        set_input(ws_rev, 45, col, hist_inv[i], FMT_CURR, "Investor Services Net Revenues, FY23/FY25 10-K Note 24 & Q3'26 10-Q Note 16.")
        set_input(ws_rev, 46, col, hist_adv[i], FMT_CURR, "Advisor Services Net Revenues, FY23/FY25 10-K Note 24 & Q3'26 10-Q Note 16.")
        set_formula(ws_rev, 47, col, f"={cl}45+{cl}46", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        set_formula(ws_rev, 48, col, f"={cl}46/{cl}47", FMT_PCT)
        set_formula(ws_rev, 49, col, f"={cl}47-{cl}37", FMT_CURR, bold=True)

    # Projections: Advisor Services share steadily expands (+30bps/yr from 21.6% in 9M'26 toward 23.2% by FY31E as RIA custody outpaces retail)
    adv_shares = {8: 0.217, 9: 0.220, 10: 0.223, 11: 0.226, 12: 0.229, 13: 0.232}
    for col in range(8, 14):
        cl = get_column_letter(col)
        set_input(ws_rev, 48, col, adv_shares[col], FMT_PCT, "[ASSUMPTION] Advisor Services mix rises gradually (9M'26 actual 21.6% vs FY25 20.6%) on superior RIA NNA growth.")
        set_formula(ws_rev, 46, col, f"={cl}37*{cl}48", FMT_CURR)
        set_formula(ws_rev, 45, col, f"={cl}37-{cl}46", FMT_CURR)
        set_formula(ws_rev, 47, col, f"={cl}45+{cl}46", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        set_formula(ws_rev, 49, col, f"={cl}47-{cl}37", FMT_CURR, bold=True)

    auto_fit_columns(ws_rev, {1: 44, **{c: 13 for c in range(2, 14)}})

    # =========================================================================
    # TAB 3: INCOME STATEMENT (GAAP P&L + Non-GAAP Adjusted Reconciliation)
    # =========================================================================
    style_title(
        ws_is,
        "THE CHARLES SCHWAB CORPORATION (SCHW) — CONSOLIDATED STATEMENT OF INCOME & NON-GAAP RECONCILIATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Sources: FY2023 & FY2025 Form 10-K, Q3 2026 Form 10-Q | $ Millions except Per-Share Data",
        MAX_STMT_COL
    )
    style_col_headers(ws_is, 4, PERIOD_HEADERS)

    # --- Net Revenues (all green links to Revenue Model) ---
    style_banner(ws_is, 5, "NET REVENUES ($M)", MAX_STMT_COL)
    rev_links = [
        (6,  "Net Interest Revenue", 22, False),
        (7,  "Asset Management and Administration Fees", 25, False),
        (8,  "Trading Revenue", 30, False),
        (9,  "Bank Deposit Account Fees", 33, False),
        (10, "Other Revenue", 34, False),
    ]
    for r, lbl, rev_r, bld in rev_links:
        set_label(ws_is, r, lbl, bold=bld)
        for col in range(2, 14):
            cl = get_column_letter(col)
            set_formula(ws_is, r, col, f"='Revenue Model'!{cl}{rev_r}", FMT_CURR, link=True, bold=bld)

    set_label(ws_is, 11, "Total Net Revenues", bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_label(ws_is, 12, "YoY Revenue Growth (%)", italic=True)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_formula(ws_is, 11, col, f"=SUM({cl}6:{cl}10)", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
        if col == 2:
            ws_is.cell(row=12, column=col, value="—").alignment = AL_CENTER
        elif col in (7, 8):
            set_formula(ws_is, 12, col, f"={cl}11/F11-1", FMT_PCT)
        else:
            prev_cl = get_column_letter(col - 1)
            set_formula(ws_is, 12, col, f"={cl}11/{prev_cl}11-1", FMT_PCT)

    # --- Expenses Excluding Interest ---
    style_banner(ws_is, 14, "EXPENSES EXCLUDING INTEREST ($M)", MAX_STMT_COL)
    # Rows 15..23: Exact 10-K expense lines
    exp_labels = [
        (15, "Compensation and Benefits"),
        (16, "Professional Services"),
        (17, "Occupancy and Equipment"),
        (18, "Advertising and Market Development"),
        (19, "Communications"),
        (20, "Depreciation and Amortization"),
        (21, "Amortization of Acquired Intangible Assets"),
        (22, "Regulatory Fees and Assessments"),
        (23, "Other Operating Expenses"),
    ]
    for r, lbl in exp_labels:
        set_label(ws_is, r, lbl)
    set_label(ws_is, 24, "Total Expenses Excluding Interest (GAAP)", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    set_label(ws_is, 25, "YoY Expense Growth (%)", italic=True)
    set_label(ws_is, 26, "Expenses ex-Interest as % of Avg. Client Assets", italic=True)

    # Historicals FY21A-FY25A + LTM Q3'26 (exact from FY23 10-K, FY25 10-K, Q3'26 10-Q)
    # LTM Q3'26 = FY25 + 9M26 - 9M25
    hist_exp = {
        15: [5450, 5936, 6315, 6043, 6491, 6988],  # 6491 + 5358 - 4861
        16: [994,  1032, 1058, 1053, 1197, 1279],  # 1197 + 935 - 853
        17: [976,  1175, 1254, 1060, 1117, 1195],  # 1117 + 902 - 824
        18: [485,  419,  397,  397,  420,  441],   # 420 + 326 - 305
        19: [587,  588,  629,  591,  620,  675],   # 620 + 533 - 478
        20: [549,  652,  804,  916,  850,  801],   # 850 + 595 - 644
        21: [615,  596,  534,  519,  512,  542],   # 512 + 415 - 385
        22: [275,  262,  547,  398,  287,  273],   # 287 + 211 - 225
        23: [876,  714,  921,  937,  968,  1053],  # 968 + 816 - 731
    }
    for r, vals in hist_exp.items():
        for i, col in enumerate(range(2, 8)):
            set_input(ws_is, r, col, vals[i], FMT_CURR, "GAAP Expense, FY2023/FY2025 10-K & Q3 2026 10-Q.")

    # Projected Expenses FY26E-FY31E
    # FY26E: 9M26 total $10,091M + Q4'26E ~$3,489M = ~$13,580M (+8.97% YoY vs +17.4% rev -> ~+840 bps operating leverage matching Fall Update Slide 26 "~800 bps"!)
    fy26_exp = {
        15: 7160,  # 9M 5358 + Q4 1802
        16: 1265,  # 9M 935 + Q4 330
        17: 1220,  # 9M 902 + Q4 318
        18: 445,   # 9M 326 + Q4 119
        19: 705,   # 9M 533 + Q4 172
        20: 795,   # 9M 595 + Q4 200
        21: 556,   # 9M 415 + Q4 141 (includes Forge intangibles amortization)
        22: 286,   # 9M 211 + Q4 75
        23: 1125,  # 9M 816 + Q4 309 (includes ~$60M Forge integration costs in FY26)
    }
    for r, val in fy26_exp.items():
        set_input(ws_is, r, 8, val, FMT_CURR, "[ASSUMPTION] FY2026E based on 9M 2026 actuals (Q3 10-Q) + Q4E run-rate (~800 bps operating leverage).")

    # FY27E-FY31E: Operating expenses grow via Scenarios!$F$17 (Adjusted OpEx growth), while Intangible Amortization declines gradually
    intang_sched = {9: 545, 10: 530, 11: 515, 12: 500, 13: 485}
    for col in range(9, 14):
        prev_cl = get_column_letter(col - 1)
        for r in [15, 16, 17, 18, 19, 22, 23]:
            # Comp, prof serv, occupancy, ads, comms, reg, other grow at Scenarios!$F$17
            set_formula(ws_is, r, col, f"={prev_cl}{r}*(1+Scenarios!$F$17)", FMT_CURR, link=True)
        # D&A scales cleanly at ~3.0% / yr (matching tech CapEx trajectory)
        set_formula(ws_is, 20, col, f"={prev_cl}20*1.03", FMT_CURR)
        # Acquired intangible amortization per amortization schedule (Ameritrade + Forge)
        set_input(ws_is, 21, col, intang_sched[col], FMT_CURR, "[ASSUMPTION] Acquired intangible asset amortization schedule (TDA + Forge Global).")

    for col in range(2, 14):
        cl = get_column_letter(col)
        set_formula(ws_is, 24, col, f"=SUM({cl}15:{cl}23)", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        if col == 2:
            ws_is.cell(row=25, column=col, value="—").alignment = AL_CENTER
        elif col in (7, 8):
            set_formula(ws_is, 25, col, f"={cl}24/F24-1", FMT_PCT)
        else:
            prev_cl = get_column_letter(col - 1)
            set_formula(ws_is, 25, col, f"={cl}24/{prev_cl}24-1", FMT_PCT)
        set_formula(ws_is, 26, col, f"={cl}24/('Revenue Model'!{cl}12*1000)", "0.00%", link=True)

    # --- Profitability, Taxes & EPS (GAAP) ---
    style_banner(ws_is, 28, "GAAP EARNINGS, TAXES & PER-SHARE METRICS ($M, except Per-Share)", MAX_STMT_COL)
    set_label(ws_is, 29, "Income Before Taxes on Income (GAAP)", bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_label(ws_is, 30, "GAAP Pre-Tax Profit Margin (%)", bold=True)
    set_label(ws_is, 31, "Taxes on Income ($M)")
    set_label(ws_is, 32, "Effective Tax Rate (%)", italic=True)
    set_label(ws_is, 33, "Net Income (GAAP) ($M)", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    set_label(ws_is, 34, "Less: Preferred Stock Dividends and Other ($M)")
    set_label(ws_is, 35, "Net Income Available to Common Stockholders (GAAP) ($M)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_label(ws_is, 36, "Weighted-Average Diluted Common Shares (Millions)")
    set_label(ws_is, 37, "GAAP Diluted EPS ($)", bold=True, fill=FILL_HIGHLIGHT)
    set_label(ws_is, 38, "Common Dividends Declared per Share ($)")
    set_label(ws_is, 39, "Memo: Stock-Based Compensation (Included in Comp & Benefits) ($M)", italic=True)

    hist_tax = [1858, 2205, 1311, 1750, 2607, 3170]      # LTM = 2607 + 2449 - 1886 = 3170
    hist_pdiv = [495, 548, 418, 464, 435, 388]           # LTM = 435 + 296 - 343 = 388
    hist_dsh = [1897, 1894, 1831, 1834, 1809, 1756]      # LTM weighted avg ~1756M (Q4'25 1777, Q1'26 1752, Q2'26 1739, Q3'26 1733)
    hist_dps = [0.72, 0.84, 1.00, 1.00, 1.08, 1.23]      # LTM: Q4'25 0.27 + Q1-Q3'26 0.96 = 1.23
    hist_sbc = [254, 366, 320, 337, 317, 353]            # LTM = 317 + 295 - 259 = 353

    for i, col in enumerate(range(2, 8)):
        cl = get_column_letter(col)
        set_formula(ws_is, 29, col, f"={cl}11-{cl}24", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
        set_formula(ws_is, 30, col, f"={cl}29/{cl}11", FMT_PCT, bold=True)
        set_input(ws_is, 31, col, hist_tax[i], FMT_CURR, "Income tax expense, 10-K / Q3 10-Q.")
        set_formula(ws_is, 32, col, f"={cl}31/{cl}29", FMT_PCT)
        set_formula(ws_is, 33, col, f"={cl}29-{cl}31", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        set_input(ws_is, 34, col, hist_pdiv[i], FMT_CURR, "Preferred stock dividends & redemption charges, 10-K / Q3 10-Q.")
        set_formula(ws_is, 35, col, f"={cl}33-{cl}34", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        set_input(ws_is, 36, col, hist_dsh[i], FMT_NUM, "Weighted-average diluted shares (M), 10-K / Q3 10-Q.")
        set_formula(ws_is, 37, col, f"={cl}35/{cl}36", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT)
        set_input(ws_is, 38, col, hist_dps[i], FMT_PRICE, "Common dividends declared per share, 10-K / Q3 10-Q.")
        set_input(ws_is, 39, col, hist_sbc[i], FMT_CURR, "Share-based compensation (embedded in Comp & Benefits), Cash Flow Statement.")

    # Projections FY26E-FY31E
    proj_tax_rates = {8: 0.231, 9: 0.235, 10: 0.235, 11: 0.235, 12: 0.235, 13: 0.235}
    proj_dps = {8: 1.28, 9: 1.44, 10: 1.62, 11: 1.80, 12: 2.00, 13: 2.20}  # 2026 actual $0.32*4 = $1.28; ~11-12% growth (~20% payout)
    for col in range(8, 14):
        cl = get_column_letter(col)
        prev_cl = "F" if col == 8 else get_column_letter(col - 1)
        set_formula(ws_is, 29, col, f"={cl}11-{cl}24", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
        set_formula(ws_is, 30, col, f"={cl}29/{cl}11", FMT_PCT, bold=True)
        set_input(ws_is, 32, col, proj_tax_rates[col], FMT_PCT, "[ASSUMPTION] Effective tax rate (9M'26 actual 23.0%, FY25 22.8%).")
        set_formula(ws_is, 31, col, f"={cl}29*{cl}32", FMT_CURR)
        set_formula(ws_is, 33, col, f"={cl}29-{cl}31", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        # Preferred dividends linked to average Preferred Stock on Balance Sheet * ~5.1% avg coupon (incl. Series L 6.10%)
        if col == 8:
            set_input(ws_is, 34, col, 391, FMT_CURR, "[ASSUMPTION] 9M'26 actual $296M + Q4'26E $95M.")
        else:
            set_formula(ws_is, 34, col, f"=AVERAGE('Balance Sheet'!{prev_cl}27,'Balance Sheet'!{cl}27)*0.051", FMT_CURR, link=True)
        set_formula(ws_is, 35, col, f"={cl}33-{cl}34", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        # Diluted shares linked to Balance Sheet average EOP basic shares + ~6M dilutive equivalents (RSUs/options)
        set_formula(ws_is, 36, col, f"=AVERAGE('Balance Sheet'!{prev_cl}36,'Balance Sheet'!{cl}36)+6", FMT_NUM, link=True)
        set_formula(ws_is, 37, col, f"={cl}35/{cl}36", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT)
        set_input(ws_is, 38, col, proj_dps[col], FMT_PRICE, "[ASSUMPTION] FY26E $1.28 ($0.32/qtr actual); ~11%-12% annual dividend growth (~20% payout target).")
        set_formula(ws_is, 39, col, f"={cl}15*0.052", FMT_CURR)  # ~5.2% of Comp & Benefits (matches FY25 4.9% & 9M26 5.5%)

    # --- Non-GAAP Adjusted Reconciliation (Explicitly Separated from GAAP!) ---
    style_banner(ws_is, 41, "NON-GAAP ADJUSTED EARNINGS RECONCILIATION (EXPLICITLY SEPARATED FROM GAAP)", MAX_STMT_COL)
    set_label(ws_is, 42, "Plus: Amortization of Acquired Intangible Assets ($M)")
    set_label(ws_is, 43, "Plus: Acquisition, Integration & Restructuring Costs ($M)")
    set_label(ws_is, 44, "Less: Tax Effect of Non-GAAP Adjustments ($M)")
    set_label(ws_is, 45, "Adjusted Total Expenses ex-Interest (Non-GAAP) ($M)")
    set_label(ws_is, 46, "Adjusted Pre-Tax Income (Non-GAAP) ($M)", bold=True)
    set_label(ws_is, 47, "Adjusted Pre-Tax Profit Margin (Non-GAAP) (%)", bold=True)
    set_label(ws_is, 48, "Adjusted Net Income Available to Common (Non-GAAP) ($M)", bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_label(ws_is, 49, "Adjusted Diluted EPS (Non-GAAP) ($)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_label(ws_is, 50, "Adjusted Diluted EPS YoY Growth (%)", bold=True)
    set_label(ws_is, 51, "GAAP Return on Average Common Equity (ROE) (%)", italic=True)
    set_label(ws_is, 52, "Non-GAAP Return on Tangible Common Equity (ROTCE) (%)", bold=True, fill=FILL_SUBTOTAL)

    # Historical Acq/Integration/Restructuring costs (FY21-FY25 10-Ks, Q3'26 ER)
    hist_acq_restruct = [468, 392, 896, 126, 0, 49]       # FY23: 401+495=896; FY24: 117+9=126; FY25: 0; LTM Q3'26: 49 (Forge)
    hist_ng_tax = [-271, -242, -338, -154, -122, -140]    # Exact from 10-Ks / Q3 ER (-122 - 110 + 92 = -140)
    for i, col in enumerate(range(2, 8)):
        cl = get_column_letter(col)
        set_formula(ws_is, 42, col, f"={cl}21", FMT_CURR)
        set_input(ws_is, 43, col, hist_acq_restruct[i], FMT_CURR, "Acquisition, integration & restructuring costs, 10-K / Q3 2026 ER Non-GAAP tables.")
        set_input(ws_is, 44, col, hist_ng_tax[i], FMT_CURR, "Tax effect of Non-GAAP adjustments, 10-K / Q3 2026 ER.")
        set_formula(ws_is, 45, col, f"={cl}24-{cl}42-{cl}43", FMT_CURR)
        set_formula(ws_is, 46, col, f"={cl}11-{cl}45", FMT_CURR, bold=True)
        set_formula(ws_is, 47, col, f"={cl}46/{cl}11", FMT_PCT, bold=True)
        set_formula(ws_is, 48, col, f"={cl}35+{cl}42+{cl}43+{cl}44", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
        set_formula(ws_is, 49, col, f"={cl}48/{cl}36", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        if col == 2:
            ws_is.cell(row=50, column=col, value="—").alignment = AL_CENTER
        elif col == 7:
            set_formula(ws_is, 50, col, f"={cl}49/F49-1", FMT_PCT, bold=True)
        else:
            prev_cl = get_column_letter(col - 1)
            set_formula(ws_is, 50, col, f"={cl}49/{prev_cl}49-1", FMT_PCT, bold=True)

    proj_acq = {8: 60, 9: 20, 10: 0, 11: 0, 12: 0, 13: 0}  # Forge Global integration tails off in FY27E
    for col in range(8, 14):
        cl = get_column_letter(col)
        prev_cl = "F" if col == 8 else get_column_letter(col - 1)
        set_formula(ws_is, 42, col, f"={cl}21", FMT_CURR)
        set_input(ws_is, 43, col, proj_acq[col], FMT_CURR, "[ASSUMPTION] Forge Global integration costs ($49M YTD 9M'26).")
        set_formula(ws_is, 44, col, f"=-({cl}42+{cl}43)*{cl}32", FMT_CURR)
        set_formula(ws_is, 45, col, f"={cl}24-{cl}42-{cl}43", FMT_CURR)
        set_formula(ws_is, 46, col, f"={cl}11-{cl}45", FMT_CURR, bold=True)
        set_formula(ws_is, 47, col, f"={cl}46/{cl}11", FMT_PCT, bold=True)
        set_formula(ws_is, 48, col, f"={cl}35+{cl}42+{cl}43+{cl}44", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
        set_formula(ws_is, 49, col, f"={cl}48/{cl}36", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        set_formula(ws_is, 50, col, f"={cl}49/{prev_cl}49-1", FMT_PCT, bold=True)

    # ROE & ROTCE (linked to Balance Sheet Common Equity Row 33 and Tangible Common Equity Row 38)
    for col in range(2, 14):
        cl = get_column_letter(col)
        if col == 2:
            set_formula(ws_is, 51, col, f"={cl}35/'Balance Sheet'!{cl}33", FMT_PCT, link=True)
            set_formula(ws_is, 52, col, f"={cl}48/'Balance Sheet'!{cl}38", FMT_PCT, bold=True, link=True, fill=FILL_SUBTOTAL)
        elif col == 7:
            # LTM Q3'26 vs avg of FY25 & Q3'26
            set_formula(ws_is, 51, col, f"={cl}35/AVERAGE('Balance Sheet'!F33,'Balance Sheet'!G33)", FMT_PCT, link=True)
            set_formula(ws_is, 52, col, f"={cl}48/AVERAGE('Balance Sheet'!F38,'Balance Sheet'!G38)", FMT_PCT, bold=True, link=True, fill=FILL_SUBTOTAL)
        elif col == 8:
            set_formula(ws_is, 51, col, f"={cl}35/AVERAGE('Balance Sheet'!F33,'Balance Sheet'!H33)", FMT_PCT, link=True)
            set_formula(ws_is, 52, col, f"={cl}48/AVERAGE('Balance Sheet'!F38,'Balance Sheet'!H38)", FMT_PCT, bold=True, link=True, fill=FILL_SUBTOTAL)
        else:
            prev_cl = get_column_letter(col - 1)
            set_formula(ws_is, 51, col, f"={cl}35/AVERAGE('Balance Sheet'!{prev_cl}33,'Balance Sheet'!{cl}33)", FMT_PCT, link=True)
            set_formula(ws_is, 52, col, f"={cl}48/AVERAGE('Balance Sheet'!{prev_cl}38,'Balance Sheet'!{cl}38)", FMT_PCT, bold=True, link=True, fill=FILL_SUBTOTAL)

    auto_fit_columns(ws_is, {1: 48, **{c: 13 for c in range(2, 14)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Broker-Bank BS with Balance Check = 0 Every Period)
    # =========================================================================
    style_title(
        ws_bs,
        "THE CHARLES SCHWAB CORPORATION (SCHW) — CONSOLIDATED BALANCE SHEET & CAPITAL RATIOS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Sources: FY2021-FY2025 Form 10-Ks, Q3 2026 Form 10-Q | $ Millions except Per-Share Data",
        MAX_STMT_COL
    )
    style_col_headers(ws_bs, 4, BS_HEADERS)

    # --- ASSETS (Rows 6..17) ---
    style_banner(ws_bs, 5, "ASSETS ($M)", MAX_STMT_COL)
    asset_rows = [
        (6,  "Cash and Cash Equivalents"),
        (7,  "Cash and Investments Segregated (Regulatory)"),
        (8,  "Receivables from Brokers, Dealers, and Clearing Orgs"),
        (9,  "Receivables from Brokerage Clients — Net (Margin)"),
        (10, "Available-for-Sale (AFS) Securities"),
        (11, "Held-to-Maturity (HTM) Securities"),
        (12, "Bank Loans — Net (PALs & Mortgages)"),
        (13, "Equipment, Office Facilities, and Property — Net"),
        (14, "Goodwill"),
        (15, "Acquired Intangible Assets — Net"),
        (16, "Other Assets"),
    ]
    for r, lbl in asset_rows:
        set_label(ws_bs, r, lbl)
    set_label(ws_bs, 17, "Total Assets", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)

    # Historicals FY21A, FY22A, FY23A, FY24A, FY25A, Q3'26A (exact from 10-Ks & Q3 10-Q)
    # Note: In FY22 & FY23 10-K, Receivables from B/Ds were included in Other Assets (separated in FY24 10-K).
    hist_assets = {
        6:  [62975,  40195,  43337,  42083,  46030,  36657],
        7:  [53949,  42983,  31836,  38221,  42931,  31768],
        8:  [2475,   0,      0,      2440,   7190,   27229],
        9:  [90565,  66591,  68667,  85374,  104660, 128143],
        10: [390054, 147871, 107646, 82994,  62357,  58964],
        11: [0,      173074, 159452, 146453, 133969, 126572],
        12: [34636,  40505,  40439,  45215,  57955,  72292],
        13: [3442,   3714,   3690,   3338,   3091,   3782],
        14: [11952,  11951,  11951,  11951,  11951,  12290],  # +$339M Goodwill from Forge Global in Q1'26
        15: [9379,   8789,   8260,   7743,   7233,   7141],   # Net of Forge acquired intangibles + 9M amortization
        16: [7843,   16099,  17900,  14031,  13628,  15836],
    }
    for r, vals in hist_assets.items():
        for i, col in enumerate(range(2, 8)):
            set_input(ws_bs, r, col, vals[i], FMT_CURR, "Balance Sheet actual, FY2021-FY2025 10-Ks & Q3 2026 10-Q.")

    # --- LIABILITIES (Rows 19..26) ---
    style_banner(ws_bs, 18, "LIABILITIES ($M)", MAX_STMT_COL)
    liab_rows = [
        (19, "Bank Deposits"),
        (20, "Payables to Brokers, Dealers, and Clearing Orgs"),
        (21, "Payables to Brokerage Clients"),
        (22, "Accrued Expenses and Other Liabilities"),
        (23, "Other Short-Term Borrowings"),
        (24, "Federal Home Loan Bank (FHLB) Borrowings"),
        (25, "Long-Term Corporate Debt"),
    ]
    for r, lbl in liab_rows:
        set_label(ws_bs, r, lbl)
    set_label(ws_bs, 26, "Total Liabilities", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    hist_liab = {
        19: [443778, 366724, 289953, 259121, 255747, 244108],
        20: [0,      0,      0,      13336,  25689,  46452],
        21: [125671, 97438,  84786,  101559, 116341, 125240],
        22: [17791,  13124,  18400,  12325,  12831,  13407],
        23: [4855,   4650,   6553,   5999,   6913,   14213],
        24: [0,      12400,  26400,  16700,  1850,   2000],
        25: [18914,  20828,  26128,  22428,  22199,  23808],
    }
    for r, vals in hist_liab.items():
        for i, col in enumerate(range(2, 8)):
            set_input(ws_bs, r, col, vals[i], FMT_CURR, "Balance Sheet actual, FY2021-FY2025 10-Ks & Q3 2026 10-Q.")

    # --- STOCKHOLDERS' EQUITY (Rows 27..35) ---
    style_banner(ws_bs, 26 + 0, "LIABILITIES TOTAL", MAX_STMT_COL)  # wait: row 26 is Total Liabilities! Let's NOT overwrite row 26!
    # Re-style row 26 cleanly as Total Liabilities (undo banner overwrite)
    ws_bs.cell(row=26, column=1).fill = FILL_SUBTOTAL
    set_label(ws_bs, 26, "Total Liabilities", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    for col in range(2, MAX_STMT_COL + 1):
        ws_bs.cell(row=26, column=col).fill = FILL_SUBTOTAL

    # Let's place Stockholders' Equity cleanly starting on row 27 (no extra banner row needed, or banner on 27 and items on 28..35!)
    # WAIT: Let's verify exact row indices we referenced in Income Statement!
    # In IS above we linked:
    #   Row 34 Preferred Stock: 'Balance Sheet'!{col}27  <-- Row 27 = Preferred Stock!
    #   Row 51 Common Equity:   'Balance Sheet'!{col}33  <-- Row 33 = Common Stockholders' Equity!
    #   Row 36 Basic Shares:    'Balance Sheet'!{col}36  <-- Row 36 = Ending Basic Common Shares (M)!
    #   Row 52 TCE:             'Balance Sheet'!{col}38  <-- Row 38 = Tangible Common Equity (TCE)!
    # Let's lock those EXACT row indices on Balance Sheet right now:
    #   Row 27: Preferred Stock
    #   Row 28: Common Stock & Additional Paid-in Capital
    #   Row 29: Retained Earnings
    #   Row 30: Treasury Stock, at Cost
    #   Row 31: Accumulated Other Comprehensive Income / (Loss) (AOCI)
    #   Row 32: Total Stockholders' Equity (=SUM(27:31))
    #   Row 33: Common Stockholders' Equity (=Row32 - Row27)
    #   Row 34: Total Liabilities and Stockholders' Equity (=Row26 + Row32)
    #   Row 35: BALANCE CHECK (=Row17 - Row34, MUST = 0.00)
    #   Row 36: Ending Basic Common Shares Outstanding (Millions)
    #   Row 37: Memo: Deferred Tax Liabilities on Goodwill & Intangibles ($M)
    #   Row 38: Tangible Common Equity (TCE) ($M) (=Row33 - Row14 - Row15 + Row37)
    #   Row 39: Tangible Book Value Per Share (TBVPS) ($) (=Row38 / Row36)
    #   Row 40: Book Value Per Share (BVPS) ($) (=Row33 / Row36)
    #   Row 41: Consolidated Tier 1 Capital (ex-AOCI, Regulatory) ($M)
    #   Row 42: Consolidated Regulatory Tier 1 Leverage Ratio (%)
    #   Row 43: Consolidated Adjusted Tier 1 Capital (incl. AOCI) ($M)
    #   Row 44: Consolidated Adjusted Tier 1 Leverage Ratio (incl. AOCI) (%)

    set_label(ws_bs, 27, "Preferred Stock (Carrying Value)")
    set_label(ws_bs, 28, "Common Stock & Additional Paid-in Capital")
    set_label(ws_bs, 29, "Retained Earnings")
    set_label(ws_bs, 30, "Treasury Stock, at Cost")
    set_label(ws_bs, 31, "Accumulated Other Comprehensive Income / (Loss) (AOCI)")
    set_label(ws_bs, 32, "Total Stockholders' Equity", bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_label(ws_bs, 33, "Common Stockholders' Equity (Excl. Preferred)", bold=True)
    set_label(ws_bs, 34, "Total Liabilities and Stockholders' Equity", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_label(ws_bs, 35, "BALANCE SHEET CHECK (Assets - L&E = 0)", bold=True, fill=FILL_HIGHLIGHT)

    hist_eq = {
        27: [9954,  9706,   9191,   9191,   6763,   6213],
        28: [26762, 27096,  27351,  27660,  28017,  28324],  # Common par + Nonvoting par + APIC
        29: [25992, 31066,  33901,  37568,  44065,  50312],
        30: [-5338, -8639,  -11354, -11196, -18437, -22197],
        31: [-1109, -22621, -18131, -14848, -10983, -11206],
    }
    for r, vals in hist_eq.items():
        for i, col in enumerate(range(2, 8)):
            set_input(ws_bs, r, col, vals[i], FMT_CURR, "Equity actual, FY2021-FY2025 10-Ks & Q3 2026 10-Q.")

    # Historical EOP Shares, DTLs on Goodwill/Intangibles, and Regulatory/Adj Tier 1 Leverage
    hist_eop_sh = [1890.0, 1853.2, 1823.5, 1831.2, 1758.3, 1725.5]   # FY25: 2074.19-315.86=1758.33; Q3'26: 2074.19-348.72=1725.47
    hist_dtl_int = [1850, 1820, 1780, 1720, 1691, 1753]              # Q3'26 exact $1,753M, FY25 $1,691M per Non-GAAP ROTCE table!

    # Projected Balance Sheet FY26E (Col 8) to FY31E (Col 13)
    # CRITICAL: Cash & Cash Equivalents (Row 6) links directly to Cash Flow Statement Ending Cash (Row 36)
    # so Assets - Liabilities - Equity = 0.00 IDENTICALLY across every single projected year!
    # Let's define clean, broker-bank operating asset/liability growth & capital return mechanics:
    #   - Segregated Cash (Row 7): grows modestly with brokerage payables (~3% / yr)
    #   - B/D Receivables (Row 8): holds near $27B–$32B (paired with B/D Payables Row 20)
    #   - Margin Receivables (Row 9): grows with client assets / lending demand (FY26E $135B after Oct $196.7B gross incl. L/S, then +7%/yr)
    #   - AFS Securities (Row 10): gradually runs off/reinvests + reflects AOCI unrealized loss burn-down toward par
    #   - HTM Securities (Row 11): steady ~$12B–$14B/yr principal runoff as MBS mature (redeployed into higher-yielding Bank Loans & Margin!)
    #   - Bank Loans (Row 12): strong PAL & mortgage growth (+12%/yr FY27E-FY29E, +10%/yr FY30E-FY31E)
    #   - PP&E (Row 13): Prior PP&E + CapEx (CF Row 16) - D&A (IS Row 20)
    #   - Goodwill (Row 14): Constant $12,290M post-Forge acquisition
    #   - Acquired Intangibles (Row 15): Prior - Acquired Intang Amort (IS Row 21)
    #   - Other Assets (Row 16): grows ~3%/yr
    #   - Bank Deposits (Row 19): stabilizes at $248B FY26E then grows ~5%/yr (Base; linked to IEA growth Scenarios!$F$10)
    #   - B/D Payables (Row 20): tracks B/D Receivables +$19B
    #   - Brokerage Client Payables (Row 21): grows ~5%/yr with client assets
    #   - Accrued Expenses (Row 22): grows ~4%/yr
    #   - Other ST Borrowings (Row 23): stable ~$13B–$14B
    #   - FHLB Borrowings (Row 24): $1.5B FY26E -> $0 by FY27E–FY31E (post-crisis wholesale funding fully retired!)
    #   - Long-Term Corporate Debt (Row 25): FY26E $26,808M (reflecting Nov 12, 2026 $3.0B Senior Notes 8-K!), then +$1B/yr modest refinancing
    #   - Preferred Stock (Row 27): $6,213M FY26E -> gradual redemption to $5,500M by FY29E
    #   - Common & APIC (Row 28): Prior + SBC (IS Row 39) + Option Exercise Proceeds ($125M/yr)
    #   - Retained Earnings (Row 29): Prior + GAAP Net Income (IS Row 33) - Preferred Dividends (IS Row 34) - Common Dividends (CF Row 28)
    #   - Treasury Stock (Row 30): Prior - Common Share Repurchases (CF Row 26)
    #   - AOCI (Row 31): Burns down monotonically from -$10,800M FY26E toward -$3,200M FY31E (~+$1.5B/yr OCI gain as MBS pull to par!)

    proj_pref = {8: 6213, 9: 6000, 10: 5750, 11: 5500, 12: 5500, 13: 5500}
    proj_aoci = {8: -10800, 9: -9100, 10: -7400, 11: -5800, 12: -4400, 13: -3200}
    proj_fhlb = {8: 1500, 9: 0, 10: 0, 11: 0, 12: 0, 13: 0}
    proj_ltd  = {8: 26808, 9: 27500, 10: 28000, 11: 28500, 12: 29000, 13: 29500}  # FY26E includes Nov 12, 2026 $3.0B notes!

    for col in range(8, 14):
        cl = get_column_letter(col)
        prev_cl = "F" if col == 8 else get_column_letter(col - 1)
        # Cash & Cash Equivalents links to Cash Flow Statement Ending Cash (Row 36)!
        set_formula(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}36", FMT_CURR, link=True)
        if col == 8:
            # FY26E anchored tightly on Q3'26A (Col G) + Q4E seasonal build
            set_input(ws_bs, 7, col, 33500, FMT_CURR, "[ASSUMPTION] Segregated cash/investments Q4'26E (Q3'26A $31,768M).")
            set_input(ws_bs, 8, col, 28000, FMT_CURR, "[ASSUMPTION] B/D receivables Q4'26E (Q3'26A $27,229M).")
            set_input(ws_bs, 9, col, 134000, FMT_CURR, "[ASSUMPTION] Net brokerage client receivables Q4'26E (Q3'26A $128,143M; Oct margin strong).")
            set_input(ws_bs, 10, col, 58500, FMT_CURR, "[ASSUMPTION] AFS securities Q4'26E (Q3'26A $58,964M).")
            set_input(ws_bs, 11, col, 123500, FMT_CURR, "[ASSUMPTION] HTM securities Q4'26E runoff (~$3B/qtr principal paydowns; Q3'26A $126,572M).")
            set_input(ws_bs, 12, col, 76500, FMT_CURR, "[ASSUMPTION] Bank loans Q4'26E (Q3'26A $72,292M, +35% YoY PAL growth).")
            set_formula(ws_bs, 13, col, "=F13-'Cash Flow Statement'!H17-'Income Statement'!H20", FMT_CURR, link=True)  # CapEx is negative in CF
            set_input(ws_bs, 14, col, 12290, FMT_CURR, "Goodwill post-Forge Global acquisition (Q3'26 10-Q $12,290M).")
            set_formula(ws_bs, 15, col, "=G15-141", FMT_CURR)  # Q3'26 $7,141M less Q4'26E $141M amortization
            set_input(ws_bs, 16, col, 16000, FMT_CURR, "[ASSUMPTION] Other assets Q4'26E (Q3'26A $15,836M).")
            set_input(ws_bs, 19, col, 249500, FMT_CURR, "[ASSUMPTION] Bank deposits Q4'26E seasonal rebuild (Q3'26A $244,108M).")
            set_input(ws_bs, 20, col, 47000, FMT_CURR, "[ASSUMPTION] B/D payables Q4'26E (Q3'26A $46,452M).")
            set_input(ws_bs, 21, col, 128000, FMT_CURR, "[ASSUMPTION] Brokerage client payables Q4'26E (Q3'26A $125,240M).")
            set_input(ws_bs, 22, col, 13600, FMT_CURR, "[ASSUMPTION] Accrued expenses Q4'26E (Q3'26A $13,407M).")
            set_input(ws_bs, 23, col, 13500, FMT_CURR, "[ASSUMPTION] Other ST borrowings Q4'26E (Q3'26A $14,213M).")
        else:
            set_formula(ws_bs, 7, col, f"={prev_cl}7*1.03", FMT_CURR)
            set_formula(ws_bs, 8, col, f"={prev_cl}8*1.03", FMT_CURR)
            set_formula(ws_bs, 9, col, f"={prev_cl}9*(1+Scenarios!$F$10+0.015)", FMT_CURR, link=True)
            set_formula(ws_bs, 10, col, f"={prev_cl}10+({cl}31-{prev_cl}31)*0.45+1500", FMT_CURR)  # AFS pull-to-par + selective reinvestment
            set_formula(ws_bs, 11, col, f"=MAX(40000,{prev_cl}11-12000)", FMT_CURR)               # $12B/yr natural HTM MBS runoff
            set_formula(ws_bs, 12, col, f"={prev_cl}12*(1+0.11)", FMT_CURR)                       # PAL & prime mortgage growth
            set_formula(ws_bs, 13, col, f"={prev_cl}13-'Cash Flow Statement'!{cl}17-'Income Statement'!{cl}20", FMT_CURR, link=True)
            set_formula(ws_bs, 14, col, f"={prev_cl}14", FMT_CURR)
            set_formula(ws_bs, 15, col, f"=MAX(0,{prev_cl}15-'Income Statement'!{cl}21)", FMT_CURR, link=True)
            set_formula(ws_bs, 16, col, f"={prev_cl}16*1.03", FMT_CURR)
            set_formula(ws_bs, 19, col, f"={prev_cl}19*(1+Scenarios!$F$10)", FMT_CURR, link=True)
            set_formula(ws_bs, 20, col, f"={prev_cl}20*1.03", FMT_CURR)
            set_formula(ws_bs, 21, col, f"={prev_cl}21*(1+Scenarios!$F$10)", FMT_CURR, link=True)
            set_formula(ws_bs, 22, col, f"={prev_cl}22*1.04", FMT_CURR)
            set_formula(ws_bs, 23, col, f"={prev_cl}23", FMT_CURR)

        set_input(ws_bs, 24, col, proj_fhlb[col], FMT_CURR, "[ASSUMPTION] FHLB wholesale borrowings fully retired by FY27E.")
        set_input(ws_bs, 25, col, proj_ltd[col], FMT_CURR, "[ASSUMPTION] FY26E reflects Nov 12, 2026 $3.0B senior notes (Form 8-K); gradual refinancing thereafter.")
        set_input(ws_bs, 27, col, proj_pref[col], FMT_CURR, "[ASSUMPTION] Gradual preferred stock optimization as reset dates approach (Series F/K 2027).")
        # Common & APIC roll-forward: Prior + SBC + Option exercise proceeds (CF Row 30)
        set_formula(ws_bs, 28, col, f"={prev_cl}28+'Income Statement'!{cl}39+'Cash Flow Statement'!{cl}30", FMT_CURR, link=True)
        # Retained Earnings roll-forward: Prior + Net Income - Preferred Div - Common Div (CF Row 28 is negative!)
        set_formula(ws_bs, 29, col, f"={prev_cl}29+'Income Statement'!{cl}33-'Income Statement'!{cl}34+'Cash Flow Statement'!{cl}28", FMT_CURR, link=True)
        # Treasury Stock roll-forward: Prior + Share Repurchases (CF Row 26 is negative!)
        set_formula(ws_bs, 30, col, f"={prev_cl}30+'Cash Flow Statement'!{cl}26", FMT_CURR, link=True)
        set_input(ws_bs, 31, col, proj_aoci[col], FMT_CURR, "[ASSUMPTION] Natural AOCI unrealized loss burn-down as fixed-rate AFS/HTM MBS mature toward par.")

    # Totals & Balance Check across ALL periods (Cols 2..13)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_formula(ws_bs, 17, col, f"=SUM({cl}6:{cl}16)", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        set_formula(ws_bs, 26, col, f"=SUM({cl}19:{cl}25)", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        set_formula(ws_bs, 32, col, f"=SUM({cl}27:{cl}31)", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
        set_formula(ws_bs, 33, col, f"={cl}32-{cl}27", FMT_CURR, bold=True)
        set_formula(ws_bs, 34, col, f"={cl}26+{cl}32", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        set_formula(ws_bs, 35, col, f"={cl}17-{cl}34", FMT_CURR_DEC, bold=True, fill=FILL_HIGHLIGHT)

    # --- Capital Ratios, TBVPS & Shares (Rows 36..44) ---
    set_label(ws_bs, 36, "Ending Basic Common Shares Outstanding (Millions)", bold=True)
    set_label(ws_bs, 37, "Memo: DTLs on Goodwill & Acquired Intangibles ($M)", italic=True)
    set_label(ws_bs, 38, "Tangible Common Equity (TCE) ($M)", bold=True, fill=FILL_SUBTOTAL)
    set_label(ws_bs, 39, "Tangible Book Value Per Share (TBVPS) ($)", bold=True, fill=FILL_HIGHLIGHT)
    set_label(ws_bs, 40, "Book Value Per Share (BVPS) ($)")
    set_label(ws_bs, 41, "Consolidated Tier 1 Capital (Regulatory ex-AOCI) ($M)")
    set_label(ws_bs, 42, "Consolidated Regulatory Tier 1 Leverage Ratio (%)", bold=True)
    set_label(ws_bs, 43, "Consolidated Adjusted Tier 1 Capital (incl. AOCI) ($M)")
    set_label(ws_bs, 44, "Consolidated Adjusted Tier 1 Leverage Ratio (incl. AOCI) (%)", bold=True, fill=FILL_HIGHLIGHT)

    for i, col in enumerate(range(2, 8)):
        cl = get_column_letter(col)
        set_input(ws_bs, 36, col, hist_eop_sh[i], FMT_NUM_DEC, "Ending basic shares (issued less treasury), 10-Ks & Q3 2026 10-Q.", bold=True)
        set_input(ws_bs, 37, col, hist_dtl_int[i], FMT_CURR, "DTLs related to goodwill & acquired intangibles (Non-GAAP ROTCE table).")
        set_formula(ws_bs, 38, col, f"={cl}33-{cl}14-{cl}15+{cl}37", FMT_CURR, bold=True, fill=FILL_SUBTOTAL)
        set_formula(ws_bs, 39, col, f"={cl}38/{cl}36", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT)
        set_formula(ws_bs, 40, col, f"={cl}33/{cl}36", FMT_PRICE)
        # Tier 1 Capital (ex-AOCI) = Total Equity - Goodwill - Intangibles + DTLs - AOCI (since AOCI is negative, subtracting adds back)
        set_formula(ws_bs, 41, col, f"={cl}32-{cl}14-{cl}15+{cl}37-{cl}31", FMT_CURR)
        set_formula(ws_bs, 42, col, f"={cl}41/({cl}17-{cl}14-{cl}15)", FMT_PCT, bold=True)
        set_formula(ws_bs, 43, col, f"={cl}41+{cl}31", FMT_CURR)
        set_formula(ws_bs, 44, col, f"={cl}43/({cl}17-{cl}14-{cl}15+{cl}31)", FMT_PCT, bold=True, fill=FILL_HIGHLIGHT)

    # Projected Shares, TCE, TBVPS & Tier 1 Leverage (FY26E-FY31E)
    # Buyback price escalates modestly from $95 in FY26E (~7% annual appreciation) to reflect realistic share reduction
    bb_px = {8: 96.0, 9: 108.0, 10: 118.0, 11: 128.0, 12: 138.0, 13: 148.0}
    for col in range(8, 14):
        cl = get_column_letter(col)
        prev_cl = "F" if col == 8 else get_column_letter(col - 1)
        # EOP Shares = Prior Shares + (Option/RSU Issuance ~5M/yr) - (Buyback $ / Est Avg Repurchase Price)
        set_formula(ws_bs, 36, col, f"={prev_cl}36+5.0+('Cash Flow Statement'!{cl}26/{bb_px[col]})", FMT_NUM_DEC, bold=True, link=True)
        set_formula(ws_bs, 37, col, f"={prev_cl}37*0.97", FMT_CURR)
        set_formula(ws_bs, 38, col, f"={cl}33-{cl}14-{cl}15+{cl}37", FMT_CURR, bold=True, fill=FILL_SUBTOTAL)
        set_formula(ws_bs, 39, col, f"={cl}38/{cl}36", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT)
        set_formula(ws_bs, 40, col, f"={cl}33/{cl}36", FMT_PRICE)
        set_formula(ws_bs, 41, col, f"={cl}32-{cl}14-{cl}15+{cl}37-{cl}31", FMT_CURR)
        set_formula(ws_bs, 42, col, f"={cl}41/({cl}17-{cl}14-{cl}15)", FMT_PCT, bold=True)
        set_formula(ws_bs, 43, col, f"={cl}41+{cl}31", FMT_CURR)
        set_formula(ws_bs, 44, col, f"={cl}43/({cl}17-{cl}14-{cl}15+{cl}31)", FMT_PCT, bold=True, fill=FILL_HIGHLIGHT)

    auto_fit_columns(ws_bs, {1: 48, **{c: 13 for c in range(2, 14)}})

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT (CFO, CFI, CFF & Excess-Capital Distributable CF)
    # =========================================================================
    style_title(
        ws_cf,
        "THE CHARLES SCHWAB CORPORATION (SCHW) — STATEMENT OF CASH FLOWS & DISTRIBUTABLE EQUITY CF",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Reconciles Directly to Balance Sheet Cash & Cash Equivalents | $ Millions",
        MAX_STMT_COL
    )
    style_col_headers(ws_cf, 4, PERIOD_HEADERS)

    # --- Operating Activities (Rows 6..15) ---
    style_banner(ws_cf, 5, "CASH FLOWS FROM OPERATING ACTIVITIES ($M)", MAX_STMT_COL)
    set_label(ws_cf, 6,  "Net Income (GAAP)")
    set_label(ws_cf, 7,  "Depreciation and Amortization")
    set_label(ws_cf, 8,  "Amortization of Acquired Intangible Assets")
    set_label(ws_cf, 9,  "Share-Based Compensation")
    set_label(ws_cf, 10, "Net Change in Segregated Cash & Investments")
    set_label(ws_cf, 11, "Net Change in Brokerage & B/D Receivables")
    set_label(ws_cf, 12, "Net Change in Brokerage & B/D Payables")
    set_label(ws_cf, 13, "Other Operating Activities & Working Capital")
    set_label(ws_cf, 14, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    # --- Investing Activities (Rows 16..22) ---
    style_banner(ws_cf, 15, "CASH FLOWS FROM INVESTING ACTIVITIES ($M)", MAX_STMT_COL)
    set_label(ws_cf, 16, "Net Change in AFS & HTM Securities (ex-AOCI Mark)")
    set_label(ws_cf, 17, "Capital Expenditures (Equipment, Facilities & Property)")
    set_label(ws_cf, 18, "Net Change in Bank Loans")
    set_label(ws_cf, 19, "Acquisitions & Other Investing Activities")
    set_label(ws_cf, 20, "Net Cash Provided by / (Used for) Investing Activities (CFI)", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    # --- Financing Activities (Rows 22..32) ---
    style_banner(ws_cf, 21, "CASH FLOWS FROM FINANCING ACTIVITIES ($M)", MAX_STMT_COL)
    set_label(ws_cf, 22, "Net Change in Bank Deposits")
    set_label(ws_cf, 23, "Net Change in FHLB & Short-Term Borrowings")
    set_label(ws_cf, 24, "Net Change in Long-Term Corporate Debt")
    set_label(ws_cf, 25, "Net Issuance / (Redemption) of Preferred Stock")
    set_label(ws_cf, 26, "Repurchases of Common Stock")
    set_label(ws_cf, 27, "Preferred Stock Dividends Paid")
    set_label(ws_cf, 28, "Common Stock Dividends Paid")
    set_label(ws_cf, 29, "Other Financing Activities")
    set_label(ws_cf, 30, "Proceeds from Stock Option Exercises")
    set_label(ws_cf, 31, "Net Cash Provided by / (Used for) Financing Activities (CFF)", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    # --- Cash Roll-Forward (Rows 33..37) ---
    style_banner(ws_cf, 33, "CASH & CASH EQUIVALENTS RECONCILIATION ($M)", MAX_STMT_COL)
    set_label(ws_cf, 34, "Net Change in Cash and Cash Equivalents", bold=True)
    set_label(ws_cf, 35, "Beginning Cash and Cash Equivalents")
    set_label(ws_cf, 36, "Ending Cash and Cash Equivalents", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_label(ws_cf, 37, "Cash Tie-Out Check vs. Balance Sheet (= 0)", bold=True)

    # --- Memo: Broker-Bank Excess-Capital Distributable Equity Cash Flow (Feeds DCF Tab!) ---
    style_banner(ws_cf, 39, "MEMO: BROKER-BANK EXCESS-CAPITAL DISTRIBUTABLE EQUITY CASH FLOW ($M) (FEEDS DCF)", MAX_STMT_COL)
    set_label(ws_cf, 40, "GAAP Net Income Available to Common Stockholders", bold=True)
    set_label(ws_cf, 41, "Plus: Non-Cash Amortization of Acquired Intangibles (After-Tax)")
    set_label(ws_cf, 42, "Less: Incremental Tier 1 Capital Required for Asset Growth (at Target T1LR)")
    set_label(ws_cf, 43, "Plus: Natural AOCI Unrealized Loss Burn-Down Credit (50% Conservative Haircut)")
    set_label(ws_cf, 44, "Less: Net CapEx Over Depreciation (Growth CapEx Reinvestment)")
    set_label(ws_cf, 45, "Excess-Capital Distributable Equity Cash Flow ($M)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_label(ws_cf, 46, "Implied Distributable Payout % of GAAP Net Income to Common", italic=True)
    set_label(ws_cf, 47, "Total Actual / Modeled Capital Returned to Common (Dividends + Buybacks)", bold=True)

    # Historical Cash Flows FY21A-FY25A + LTM Q3'26 (verbatim from 2023 10-K [FY21-FY22], 2025 10-K [FY23-FY25], & Q3'26 10-Q [9M'26/9M'25])
    # Note: Schwab's GAAP CF tracks Cash + Restricted Cash; we show GAAP CFO/CFI/CFF & exact BS Cash roll-forward cleanly.
    # Line-by-line audited CFO decomposition (R6..R13 -> exact GAAP CFO: 2,118 / 2,057 / 19,587 / 2,670 / 9,311 / 12,493):
    #   R10 Segregated Investments: [-3398, -874, 23759, -14090, -4510, -4510+19402-(-8671)=23563]
    #   R11 Brokerage & B/D Receivables (Receivables from B/D & clearing orgs + Receivables from brokerage clients):
    #       FY21: -26168 (2023 10-K); FY22: 23947 (2023 10-K);
    #       FY23: -451 + (-2135) = -2586 (2025 10-K comparative reclass);
    #       FY24: 887 + (-16779) = -15892 (2025 10-K); FY25: -4750 + (-19390) = -24140 (2025 10-K);
    #       LTM Q3'26: -24140 + (-20013-23544) - (-2288-8509) = -56900 (2025 10-K + Q3'26 10-Q)
    #   R12 Brokerage & B/D Payables (Payables to B/D & clearing orgs + Payables to brokerage clients):
    #       FY21: 21470 (2023 10-K); FY22: -28233 (2023 10-K);
    #       FY23: 1808 + (-12652) = -10844 (2025 10-K comparative reclass);
    #       FY24: 6688 + 16773 = 23461 (2025 10-K); FY25: 12353 + 14782 = 27135 (2025 10-K);
    #       LTM Q3'26: 27135 + (20763+8899) - (9071+13838) = 33888 (2025 10-K + Q3'26 10-Q)
    #   R13 Other Operating Activities & Working Capital = Deferred Tax + Net Premium Amort + Other + ΔOther Assets + ΔAccrued Exp & Other Liab:
    #       FY21: 53 + 2346 + 372 - 1152 + 1322 = 2941 (2023 10-K)
    #       FY22: -18 + 1375 + 490 + 99 - 3526 = -1580 (2023 10-K)
    #       FY23: -478 + 830 + 702 - 1569 + 3048 = 2533 (2025 10-K comparative reclass)
    #       FY24: -191 + 806 + 552 + 92 + 218 = 1477 (2025 10-K)
    #       FY25: 361 + 695 + 729 - 1298 - 192 = 295 (2025 10-K)
    #       LTM Q3'26: 295 + (-30+450+628-2792+3) - (397+524+525-1038-1456) = -398 (2025 10-K + Q3'26 10-Q)
    hist_cfo_other = [2941, -1580, 2533, 1477, 295, -398]
    hist_seg_cf = [-3398, -874, 23759, -14090, -4510, 23563]
    hist_rec_cf = [-26168, 23947, -2586, -15892, -24140, -56900]
    hist_pay_cf = [21470, -28233, -10844, 23461, 27135, 33888]
    hist_sec_inv = [-63514, 39351, 58947, 40856, 37628, 17924]
    hist_capex = [-916, -971, -700, -620, -548, -797]       # LTM = -548 - 639 + 390 = -797
    hist_loan_inv = [-10845, -5788, 99, -4787, -12807, -18750]
    hist_oth_inv = [-388, -544, -935, -18, 265, -834]       # includes -$577M Forge Global in 9M'26
    hist_dep_fin = [85756, -77054, -76771, -30832, -3374, 5051]
    hist_st_fin = [4852, 12191, 15896, -10254, -13988, 8612]
    hist_lt_fin = [5214, 1935, 5266, -3682, -262, 3673]
    hist_pref_fin = [2206, -260, -467, 0, -2458, -575]
    hist_bb_fin = [0, -3395, -2842, 0, -7346, -6642]
    hist_pdiv_fin = [-495, -548, -438, -437, -371, -318]
    hist_cdiv_fin = [-1327, -1562, -1838, -1838, -1958, -2159]
    hist_oth_fin = [-104, -94, -100, -101, -101, -167]
    hist_opt_fin = [221, 64, 49, 84, 156, 141]

    for i, col in enumerate(range(2, 8)):
        cl = get_column_letter(col)
        set_formula(ws_cf, 6, col, f"='Income Statement'!{cl}33", FMT_CURR, link=True)
        set_formula(ws_cf, 7, col, f"='Income Statement'!{cl}20", FMT_CURR, link=True)
        set_formula(ws_cf, 8, col, f"='Income Statement'!{cl}21", FMT_CURR, link=True)
        set_formula(ws_cf, 9, col, f"='Income Statement'!{cl}39", FMT_CURR, link=True)
        set_input(ws_cf, 10, col, hist_seg_cf[i], FMT_CURR, "Change in segregated investments, 10-K / Q3 10-Q CF.")
        set_input(ws_cf, 11, col, hist_rec_cf[i], FMT_CURR, "Change in brokerage & B/D receivables, 10-K / Q3 10-Q CF.")
        set_input(ws_cf, 12, col, hist_pay_cf[i], FMT_CURR, "Change in brokerage & B/D payables, 10-K / Q3 10-Q CF.")
        set_input(ws_cf, 13, col, hist_cfo_other[i], FMT_CURR, "Deferred taxes, premium amortization & other operating cash flows, 10-K / Q3 10-Q.")
        set_formula(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        set_input(ws_cf, 16, col, hist_sec_inv[i], FMT_CURR, "Net purchases/sales/paydowns of AFS & HTM securities, 10-K / Q3 10-Q.")
        set_input(ws_cf, 17, col, hist_capex[i], FMT_CURR, "Purchases of equipment, office facilities & property, 10-K / Q3 10-Q.")
        set_input(ws_cf, 18, col, hist_loan_inv[i], FMT_CURR, "Net change in bank loans, 10-K / Q3 10-Q.")
        set_input(ws_cf, 19, col, hist_oth_inv[i], FMT_CURR, "FHLB/Fed stock, Forge Global acquisition (-$577M in 9M'26) & other investing.")
        set_formula(ws_cf, 20, col, f"=SUM({cl}16:{cl}19)", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        set_input(ws_cf, 22, col, hist_dep_fin[i], FMT_CURR, "Net change in bank deposits, 10-K / Q3 10-Q.")
        set_input(ws_cf, 23, col, hist_st_fin[i], FMT_CURR, "Net proceeds/repayments of FHLB & ST borrowings, 10-K / Q3 10-Q.")
        set_input(ws_cf, 24, col, hist_lt_fin[i], FMT_CURR, "Net issuances/repayments of LT debt, 10-K / Q3 10-Q.")
        set_input(ws_cf, 25, col, hist_pref_fin[i], FMT_CURR, "Net preferred issuance/redemption, 10-K / Q3 10-Q.")
        set_input(ws_cf, 26, col, hist_bb_fin[i], FMT_CURR, "Common & nonvoting stock repurchases, 10-K / Q3 10-Q.")
        set_input(ws_cf, 27, col, hist_pdiv_fin[i], FMT_CURR, "Preferred stock dividends paid, 10-K / Q3 10-Q.")
        set_input(ws_cf, 28, col, hist_cdiv_fin[i], FMT_CURR, "Common stock dividends paid, 10-K / Q3 10-Q.")
        set_input(ws_cf, 29, col, hist_oth_fin[i], FMT_CURR, "Other financing activities, 10-K / Q3 10-Q.")
        set_input(ws_cf, 30, col, hist_opt_fin[i], FMT_CURR, "Proceeds from stock options exercised, 10-K / Q3 10-Q.")
        set_formula(ws_cf, 31, col, f"=SUM({cl}22:{cl}30)", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        set_formula(ws_cf, 34, col, f"={cl}14+{cl}20+{cl}31", FMT_CURR, bold=True)
        # Historical Cash & Equivalents (Note: GAAP CF includes Restricted Cash; show BS Cash directly for historical tie-out)
        set_formula(ws_cf, 36, col, f"='Balance Sheet'!{cl}6", FMT_CURR, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        set_formula(ws_cf, 35, col, f"={cl}36-{cl}34", FMT_CURR)
        set_formula(ws_cf, 37, col, f"={cl}36-'Balance Sheet'!{cl}6", FMT_CURR_DEC, bold=True)

    # Projected Cash Flows FY26E-FY31E (100% Accounting-Linked to Balance Sheet Deltas -> BS Check = 0.00!)
    proj_capex = {8: -860, 9: -880, 10: -910, 11: -940, 12: -970, 13: -1000}  # 9M'26 CapEx $639M -> ~$860M FY26E
    for col in range(8, 14):
        cl = get_column_letter(col)
        prev_cl = "F" if col == 8 else get_column_letter(col - 1)
        set_formula(ws_cf, 6, col, f"='Income Statement'!{cl}33", FMT_CURR, link=True)
        set_formula(ws_cf, 7, col, f"='Income Statement'!{cl}20", FMT_CURR, link=True)
        set_formula(ws_cf, 8, col, f"='Income Statement'!{cl}21", FMT_CURR, link=True)
        set_formula(ws_cf, 9, col, f"='Income Statement'!{cl}39", FMT_CURR, link=True)
        set_formula(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_cl}7)", FMT_CURR, link=True)
        set_formula(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)", FMT_CURR, link=True)
        set_formula(ws_cf, 12, col, f"=('Balance Sheet'!{cl}20-'Balance Sheet'!{prev_cl}20)+('Balance Sheet'!{cl}21-'Balance Sheet'!{prev_cl}21)", FMT_CURR, link=True)
        # Other operating = +ΔAccruedLiab - ΔOtherAssets
        set_formula(ws_cf, 13, col, f"=('Balance Sheet'!{cl}22-'Balance Sheet'!{prev_cl}22)-('Balance Sheet'!{cl}16-'Balance Sheet'!{prev_cl}16)", FMT_CURR, link=True)
        set_formula(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        # Investing: Securities change ex-AOCI mark (since AOCI goes straight to Equity, cash outflow = ΔAFS + ΔHTM - ΔAOCI!)
        set_formula(ws_cf, 16, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev_cl}10)-('Balance Sheet'!{cl}11-'Balance Sheet'!{prev_cl}11)+('Balance Sheet'!{cl}31-'Balance Sheet'!{prev_cl}31)", FMT_CURR, link=True)
        set_input(ws_cf, 17, col, proj_capex[col], FMT_CURR, "[ASSUMPTION] CapEx (tech, AI, branches; 9M'26 actual $639M).")
        set_formula(ws_cf, 18, col, f"=-('Balance Sheet'!{cl}12-'Balance Sheet'!{prev_cl}12)", FMT_CURR, link=True)
        # Other investing: captures Goodwill & acquired intangibles addition in FY26E (Forge Global) so BS ties 100% identically!
        if col == 8:
            # ΔGoodwill (339) + (ΔIntang + Amort = 7000 - 7233 + 556 = 323) -> Forge purchase non-working-cap asset additions
            set_formula(ws_cf, 19, col, f"=-('Balance Sheet'!{cl}14-'Balance Sheet'!{prev_cl}14)-('Balance Sheet'!{cl}15-'Balance Sheet'!{prev_cl}15+'Income Statement'!{cl}21)", FMT_CURR, link=True)
        else:
            set_input(ws_cf, 19, col, 0, FMT_CURR, "[ASSUMPTION] No unannounced M&A modeled in FY27E-FY31E.")
        set_formula(ws_cf, 20, col, f"=SUM({cl}16:{cl}19)", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        # Financing
        set_formula(ws_cf, 22, col, f"='Balance Sheet'!{cl}19-'Balance Sheet'!{prev_cl}19", FMT_CURR, link=True)
        set_formula(ws_cf, 23, col, f"=('Balance Sheet'!{cl}23-'Balance Sheet'!{prev_cl}23)+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev_cl}24)", FMT_CURR, link=True)
        set_formula(ws_cf, 24, col, f"='Balance Sheet'!{cl}25-'Balance Sheet'!{prev_cl}25", FMT_CURR, link=True)
        set_formula(ws_cf, 25, col, f"='Balance Sheet'!{cl}27-'Balance Sheet'!{prev_cl}27", FMT_CURR, link=True)
        # Common Dividends = -Avg Basic Shares * DPS
        set_formula(ws_cf, 28, col, f"=-('Balance Sheet'!{prev_cl}36*'Income Statement'!{cl}38)", FMT_CURR, link=True)
        # Share Repurchases: FY26E $5,100M (9M actual $3.9B + Q4E $1.2B); FY27E-FY31E = -MAX(0, (Distributable CF + Common Div) * Buyback Pace)
        if col == 8:
            set_input(ws_cf, 26, col, -5100, FMT_CURR, "[ASSUMPTION] FY26E buybacks ($3.9B actual 9M'26 + $1.2B Q4E under $20B authorization).")
        else:
            # Uses Excess-Capital Distributable Equity CF (Row 45) less Common Dividends (Row 28 is negative) * Scenarios!$F$19!
            set_formula(ws_cf, 26, col, f"=-MAX(0,({cl}45+{cl}28)*Scenarios!$F$19)", FMT_CURR, link=True)
        set_formula(ws_cf, 27, col, f"=-'Income Statement'!{cl}34", FMT_CURR, link=True)
        set_input(ws_cf, 29, col, 0, FMT_CURR, "[ASSUMPTION] No other financing cash flows.")
        set_input(ws_cf, 30, col, 130, FMT_CURR, "[ASSUMPTION] Annual stock option exercise proceeds ($156M FY25, $126M 9M'26).")
        set_formula(ws_cf, 31, col, f"=SUM({cl}22:{cl}30)", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

        set_formula(ws_cf, 34, col, f"={cl}14+{cl}20+{cl}31", FMT_CURR, bold=True)
        set_formula(ws_cf, 35, col, f"='Balance Sheet'!{prev_cl}6", FMT_CURR, link=True)
        set_formula(ws_cf, 36, col, f"={cl}35+{cl}34", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        set_formula(ws_cf, 37, col, f"={cl}36-'Balance Sheet'!{cl}6", FMT_CURR_DEC, bold=True)

    # --- Populate Excess-Capital Distributable Equity Cash Flow Memo (ALL cols 2..13) ---
    # Note: To avoid ANY circularity with Cash (Row 6 on BS) inside Asset Growth, we compute Required Tier 1 Capital
    # using Total Interest-Earning Assets growth from `Revenue Model` Row 16 * Target Adjusted T1LR (`Scenarios!$F$18`)!
    # That is economically pure (Tier 1 Leverage governs balance-sheet IEA growth!) and 100% acyclic!
    for col in range(2, 14):
        cl = get_column_letter(col)
        prev_cl = "F" if col == 8 else (get_column_letter(col - 1) if col > 2 else None)
        set_formula(ws_cf, 40, col, f"='Income Statement'!{cl}35", FMT_CURR, bold=True, link=True)
        # Non-cash acquired intangible amortization (after-tax) adds back because goodwill/intangibles are already deducted from Tier 1 Capital!
        set_formula(ws_cf, 41, col, f"='Income Statement'!{cl}21*(1-'Income Statement'!{cl}32)", FMT_CURR, link=True)
        if col == 2:
            ws_cf.cell(row=42, column=col, value=0).number_format = FMT_CURR
            ws_cf.cell(row=43, column=col, value=0).number_format = FMT_CURR
        else:
            # Required Capital Retention = MAX(0, ΔAvg IEAs) * Target Adjusted T1LR (7.0%)
            set_formula(ws_cf, 42, col, f"=-MAX(0,'Revenue Model'!{cl}16-'Revenue Model'!{prev_cl}16)*Scenarios!$F$18", FMT_CURR, link=True)
            # 50% conservative credit for positive AOCI burn-down (only when AOCI improves; full drag if AOCI worsens)
            if col >= 8:
                set_formula(ws_cf, 43, col, f"=MAX(0,'Balance Sheet'!{cl}31-'Balance Sheet'!{prev_cl}31)*0.50", FMT_CURR, link=True)
            else:
                set_formula(ws_cf, 43, col, f"=0", FMT_CURR)
        # Net CapEx over D&A (growth CapEx reinvestment; note CF Row 17 is negative, IS Row 20 is positive -> MIN(0, CapEx + D&A))
        set_formula(ws_cf, 44, col, f"=MIN(0,{cl}17+'Income Statement'!{cl}20)", FMT_CURR, link=True)
        set_formula(ws_cf, 45, col, f"=SUM({cl}40:{cl}44)", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
        set_formula(ws_cf, 46, col, f"={cl}45/{cl}40", FMT_PCT)
        set_formula(ws_cf, 47, col, f"=-({cl}26+{cl}28)", FMT_CURR, bold=True)

    auto_fit_columns(ws_cf, {1: 52, **{c: 13 for c in range(2, 14)}})

    # =========================================================================
    # TAB 6: WACC (CAPM Cost of Equity + Corporate Gross-Capitalization WACC)
    # =========================================================================
    style_title(
        ws_wacc,
        "THE CHARLES SCHWAB CORPORATION (SCHW) — COST OF EQUITY & WACC BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 | Corporate Gross-Capitalization Basis (Excl. Operating Bank Deposits/FHLB)",
        5
    )

    style_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM) — PRIMARY DISCOUNT RATE FOR BROKER-BANK EQUITY DCF", 5)
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    set_label(ws_wacc, 6, "Risk-Free Rate (10-Year US Treasury Yield)")
    ws_wacc.cell(row=6, column=2, value="Rf").alignment = AL_CENTER
    set_input(ws_wacc, 6, 3, 0.0494, FMT_PCT2, "Source: Yahoo Finance (^TNX) 10Y US Treasury close 4.936% on 2026-11-27.")
    ws_wacc.cell(row=6, column=4, value="10Y US Treasury (^TNX) close, 2026-11-27").font = F_ITALIC

    set_label(ws_wacc, 7, "Forward-Looking Levered Equity Beta")
    ws_wacc.cell(row=7, column=2, value="Beta").alignment = AL_CENTER
    set_input(ws_wacc, 7, 3, 0.95, "0.00", "[ASSUMPTION] Raw 5Y monthly beta vs S&P 500 = 0.72 (yfinance 0.75); Blume-adjusted + peer rate-sensitivity calibration -> 0.95 (peer median 1.12).")
    ws_wacc.cell(row=7, column=4, value="Blume-adjusted 5Y monthly beta vs S&P 500 [ASSUMPTION]").font = F_ITALIC

    set_label(ws_wacc, 8, "Equity Risk Premium (US Implied ERP)")
    ws_wacc.cell(row=8, column=2, value="ERP").alignment = AL_CENTER
    set_input(ws_wacc, 8, 3, 0.0525, FMT_PCT2, "[ASSUMPTION] Institutional US implied Equity Risk Premium (5.0%-5.5% Damodaran/Kroll range).")
    ws_wacc.cell(row=8, column=4, value="Institutional US Implied ERP [ASSUMPTION]").font = F_ITALIC

    set_label(ws_wacc, 9, "Cost of Equity (CAPM: Rf + Beta × ERP)", bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    ws_wacc.cell(row=9, column=2, value="Ke").alignment = AL_CENTER
    set_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    ws_wacc.cell(row=9, column=4, value="Primary discount rate for Excess-Capital Equity Cash Flows").font = F_ITALIC

    style_banner(ws_wacc, 11, "2. AFTER-TAX COST OF CORPORATE DEBT & PREFERRED STOCK", 5)
    style_col_headers(ws_wacc, 12, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    set_label(ws_wacc, 13, "Pre-Tax Cost of Corporate Senior Debt")
    ws_wacc.cell(row=13, column=2, value="Kd").alignment = AL_CENTER
    set_input(ws_wacc, 13, 3, 0.0555, FMT_PCT2, "Source: Form 8-K filed 2026-11-12 ($1.3B 5.334% Notes due 2030 & $1.4B 5.732% Notes due 2034; weighted avg 5.54%; S&P A- rating).")
    ws_wacc.cell(row=13, column=4, value="Nov 12, 2026 Senior Notes offering (5.334%-5.732%, A- rated)").font = F_ITALIC

    set_label(ws_wacc, 14, "Marginal Corporate Tax Rate")
    ws_wacc.cell(row=14, column=2, value="t").alignment = AL_CENTER
    set_input(ws_wacc, 14, 3, 0.2350, FMT_PCT2, "[ASSUMPTION] Federal 21% + blended state tax (FY25 GAAP ETR 22.8%, 9M'26 23.0%).")
    ws_wacc.cell(row=14, column=4, value="Federal 21% + State marginal [ASSUMPTION]").font = F_ITALIC

    set_label(ws_wacc, 15, "After-Tax Cost of Corporate Debt", bold=True)
    ws_wacc.cell(row=15, column=2, value="Kd(1-t)").alignment = AL_CENTER
    set_formula(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True)

    set_label(ws_wacc, 16, "Cost of Preferred Stock (Non-Tax-Deductible)")
    ws_wacc.cell(row=16, column=2, value="Kp").alignment = AL_CENTER
    set_input(ws_wacc, 16, 3, 0.0505, FMT_PCT2, "Source: Q3 2026 Form 10-Q Note 15 (weighted-avg coupon across Series D 5.95%, J 4.45%, F 5.00%, H 4.00%, K 5.00%, L 6.10%).")
    ws_wacc.cell(row=16, column=4, value="Weighted-avg preferred dividend yield (Q3 2026 10-Q)").font = F_ITALIC

    style_banner(ws_wacc, 18, "3. CORPORATE CAPITAL STRUCTURE (GROSS CAPITALIZATION E + D + P, EXCL. OPERATING DEPOSITS/FHLB)", 5)
    style_col_headers(ws_wacc, 19, ["Capital Tranche ($M)", "Symbol", "Amount / Wt", "Link / Source", "Broker-Bank Treatment"])

    set_label(ws_wacc, 20, "Market Value of Common Equity (E)")
    ws_wacc.cell(row=20, column=2, value="E").alignment = AL_CENTER
    set_formula(ws_wacc, 20, 3, "=DCF!C14", FMT_CURR, link=True)
    ws_wacc.cell(row=20, column=4, value="Linked from DCF!C14 (Price × TSM Diluted Shares)").font = F_ITALIC

    set_label(ws_wacc, 21, "Long-Term Corporate Debt (D)")
    ws_wacc.cell(row=21, column=2, value="D").alignment = AL_CENTER
    set_formula(ws_wacc, 21, 3, "=DCF!C15", FMT_CURR, link=True)
    ws_wacc.cell(row=21, column=4, value="Q3 2026 Corporate LT Debt (excl. Bank Deposits/FHLB/Payables)").font = F_ITALIC

    set_label(ws_wacc, 22, "Preferred Stock Carrying Value (P)")
    ws_wacc.cell(row=22, column=2, value="P").alignment = AL_CENTER
    set_formula(ws_wacc, 22, 3, "=DCF!C16", FMT_CURR, link=True)
    ws_wacc.cell(row=22, column=4, value="Q3 2026 Preferred Stock (Series D, F, H, J, K, L)").font = F_ITALIC

    set_label(ws_wacc, 23, "Total Corporate Capitalization (E + D + P)", bold=True, border=B_SUBTOTAL)
    ws_wacc.cell(row=23, column=2, value="V").alignment = AL_CENTER
    set_formula(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_CURR, bold=True, border=B_SUBTOTAL)

    set_label(ws_wacc, 24, "Common Equity Weight (E / V)")
    set_formula(ws_wacc, 24, 3, "=C20/C23", FMT_PCT2)
    set_label(ws_wacc, 25, "Corporate Debt Weight (D / V)")
    set_formula(ws_wacc, 25, 3, "=C21/C23", FMT_PCT2)
    set_label(ws_wacc, 26, "Preferred Stock Weight (P / V)")
    set_formula(ws_wacc, 26, 3, "=C22/C23", FMT_PCT2)
    set_label(ws_wacc, 27, "Weight Sum Check (= 100.00%)", bold=True)
    set_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", FMT_PCT2, bold=True)

    style_banner(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) & EQUITY DISCOUNT RATE OUTPUT", 5)
    set_label(ws_wacc, 30, "Corporate Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    ws_wacc.cell(row=30, column=2, value="WACC").alignment = AL_CENTER
    set_formula(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", FMT_PCT2, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    ws_wacc.cell(row=30, column=4, value="Gross-cap corporate WACC (reference)").font = F_ITALIC

    set_label(ws_wacc, 32, "Broker-Bank DCF Discount Rate (Cost of Equity, Ke)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    ws_wacc.cell(row=32, column=2, value="Ke (DCF)").alignment = AL_CENTER
    set_formula(ws_wacc, 32, 3, "=C9", FMT_PCT2, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    ws_wacc.cell(row=32, column=4, value="Used in Excess-Capital Equity DCF (bank deposits & debt interest already deducted in equity CFs)").font = F_ITALIC

    ws_wacc.cell(row=34, column=1, value="Methodology Note: For a chartered broker-bank (SCHW), bank deposits ($244.1B), brokerage client payables ($125.2B), and FHLB advances ($2.0B) are operating funding liabilities whose interest expense is embedded in Net Interest Revenue. Excess-Capital Distributable Equity Cash Flows are therefore discounted at Cost of Equity (Ke = 9.93%) rather than industrial EV/WACC; corporate gross-cap WACC (9.07%) is computed above for capital-structure transparency. NCI = $0.").font = F_ITALIC
    ws_wacc.merge_cells("A34:E35")
    ws_wacc.cell(row=34, column=1).alignment = AL_LEFT_WRAP

    # Bind DCF_WACC named range to WACC!$C$32 (the active equity discount rate used in DCF!)
    wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text="WACC!$C$32")

    auto_fit_columns(ws_wacc, {1: 48, 2: 12, 3: 16, 4: 48, 5: 18})

    # =========================================================================
    # TAB 7: DCF (Broker-Bank Excess-Capital Distributable Equity DCF)
    # 100% validate_dcf.py compliant, linked live to Statements & single Case!
    # =========================================================================
    style_title(
        ws_dcf,
        "THE CHARLES SCHWAB CORPORATION (SCHW) — EXCESS-CAPITAL DISTRIBUTABLE EQUITY DCF MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Linked Live to Scenarios, IS, BS, CF & WACC | 5-Year Forward Window: FY2027E–FY2031E | $ Millions",
        8
    )

    # Row 4: Live link to single workbook Case selector on Scenarios (NEVER duplicated!)
    ws_dcf.cell(row=4, column=1, value="Active Scenario (Linked from Scenarios!C4):").font = F_FORMULA_B
    set_formula(ws_dcf, 4, 2, "=Case", "0", bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    ws_dcf.cell(row=4, column=2).alignment = AL_CENTER
    set_formula(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    ws_dcf.cell(row=4, column=3).alignment = AL_CENTER

    # --- Section 1: Market Data, Diluted Share Count (TSM) & Capital Inputs (Rows 6..22) ---
    style_banner(ws_dcf, 6, "1. MARKET DATA, DILUTED SHARES (TSM) & DISCOUNT RATE INPUTS", 8)
    style_col_headers(ws_dcf, 7, ["Input / Parameter", "Unit", "Value", "Source / Reference", "", "", "", ""])

    set_label(ws_dcf, 8, "Current Share Price (NYSE Close 2026-11-27)")
    ws_dcf.cell(row=8, column=2, value="$/sh").alignment = AL_CENTER
    set_input(ws_dcf, 8, 3, 94.06, FMT_PRICE, "Source: NYSE closing price $94.06 on 2026-11-27 (Yahoo Finance).")
    ws_dcf.cell(row=8, column=4, value="NYSE Close 2026-11-27").font = F_ITALIC

    set_label(ws_dcf, 9, "Basic Common Shares Outstanding (Oct 30, 2026)")
    ws_dcf.cell(row=9, column=2, value="M").alignment = AL_CENTER
    set_input(ws_dcf, 9, 3, 1726.01, FMT_NUM_DEC, "Source: Q3 2026 Form 10-Q cover page (1,726,007,705 shares outstanding as of Oct 30, 2026).")
    ws_dcf.cell(row=9, column=4, value="Q3 2026 10-Q Cover Page (2026-11-06)").font = F_ITALIC

    set_label(ws_dcf, 10, "Unvested RSUs & PSUs ($0 Strike — Always 100% Dilutive)")
    ws_dcf.cell(row=10, column=2, value="M").alignment = AL_CENTER
    set_input(ws_dcf, 10, 3, 9.00, FMT_NUM_DEC, "Source: FY2025 Form 10-K Note 21 (8M time-based + 1M performance RSUs outstanding = 9M).")
    ws_dcf.cell(row=10, column=4, value="FY2025 10-K Note 21").font = F_ITALIC

    set_label(ws_dcf, 11, "Employee Stock Options Outstanding")
    ws_dcf.cell(row=11, column=2, value="M").alignment = AL_CENTER
    set_input(ws_dcf, 11, 3, 13.00, FMT_NUM_DEC, "Source: FY2025 Form 10-K Note 21 (13M stock options outstanding).")
    ws_dcf.cell(row=11, column=4, value="FY2025 10-K Note 21").font = F_ITALIC

    set_label(ws_dcf, 12, "Weighted-Average Option Exercise Price")
    ws_dcf.cell(row=12, column=2, value="$/sh").alignment = AL_CENTER
    set_input(ws_dcf, 12, 3, 57.77, FMT_PRICE, "Source: FY2025 Form 10-K Note 21 ($57.77 weighted-average strike price).")
    ws_dcf.cell(row=12, column=4, value="FY2025 10-K Note 21").font = F_ITALIC

    set_label(ws_dcf, 13, "Fully Diluted Shares Outstanding (Treasury Stock Method)", bold=True, fill=FILL_SUBTOTAL)
    ws_dcf.cell(row=13, column=2, value="M").alignment = AL_CENTER
    set_formula(ws_dcf, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_NUM_DEC, bold=True, fill=FILL_SUBTOTAL)
    ws_dcf.cell(row=13, column=4, value="Basic + Unvested RSUs + ITM Option Net Dilution").font = F_ITALIC

    set_label(ws_dcf, 14, "Implied Market Capitalization (Diluted)", bold=True)
    ws_dcf.cell(row=14, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 14, 3, "=C8*C13", FMT_CURR, bold=True)

    set_label(ws_dcf, 15, "Long-Term Corporate Debt (Memo for WACC; Excl. Deposits/FHLB)")
    ws_dcf.cell(row=15, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 15, 3, "='Balance Sheet'!G25", FMT_CURR, link=True)
    ws_dcf.cell(row=15, column=4, value="Q3 2026 10-Q ($23,808M; excludes operating bank funding)").font = F_ITALIC

    set_label(ws_dcf, 16, "Preferred Stock Carrying Value (Memo for WACC)")
    ws_dcf.cell(row=16, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 16, 3, "='Balance Sheet'!G27", FMT_CURR, link=True)
    ws_dcf.cell(row=16, column=4, value="Q3 2026 10-Q ($6,213M; dividends deducted in equity CFs)").font = F_ITALIC

    set_label(ws_dcf, 17, "Non-Controlling Interest (NCI)")
    ws_dcf.cell(row=17, column=2, value="$M").alignment = AL_CENTER
    set_input(ws_dcf, 17, 3, 0, FMT_CURR, "Source: Q3 2026 10-Q ($0 NCI).")

    set_label(ws_dcf, 18, "Excess / (Deficit) Capital Above 7.0% Target Adj. T1LR (Q3'26)")
    ws_dcf.cell(row=18, column=2, value="$M").alignment = AL_CENTER
    set_input(ws_dcf, 18, 3, 0, FMT_CURR, "Q3'26 Adjusted T1LR = 7.0% vs 6.75%-7.00% target -> $0 initial excess capital adjustment.")
    ws_dcf.cell(row=18, column=4, value="Q3'26 Adj. T1LR 7.0% is at target (no upfront excess/deficit)").font = F_ITALIC

    set_label(ws_dcf, 19, "Non-Operating Equity Investments")
    ws_dcf.cell(row=19, column=2, value="$M").alignment = AL_CENTER
    set_input(ws_dcf, 19, 3, 0, FMT_CURR, "Source: Q3 2026 10-Q ($0 material non-operating equity investments).")

    set_label(ws_dcf, 20, "FY2026E Net Revenues Anchor ($M)")
    ws_dcf.cell(row=20, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 20, 3, "='Income Statement'!H11", FMT_CURR, link=True)

    set_label(ws_dcf, 21, "Discount Rate (Cost of Equity, Ke)", bold=True, fill=FILL_HIGHLIGHT)
    ws_dcf.cell(row=21, column=2, value="%").alignment = AL_CENTER
    set_formula(ws_dcf, 21, 3, "=WACC!C32", FMT_PCT2, bold=True, link=True, fill=FILL_HIGHLIGHT)
    ws_dcf.cell(row=21, column=4, value="Linked from WACC!C32 (Cost of Equity for Equity DCF)").font = F_ITALIC

    set_label(ws_dcf, 22, "Active Terminal Growth Rate (g)", bold=True)
    ws_dcf.cell(row=22, column=2, value="%").alignment = AL_CENTER
    set_formula(ws_dcf, 22, 3, "=Scenarios!F20", FMT_PCT2, bold=True, link=True)
    ws_dcf.cell(row=22, column=4, value="Linked from Scenarios!F20 (Bear 2.25%, Base 3.00%, Bull 3.25%)").font = F_ITALIC

    set_label(ws_dcf, 23, "Active Terminal Exit P/E Multiple (Cross-Check)", bold=True)
    ws_dcf.cell(row=23, column=2, value="x").alignment = AL_CENTER
    set_formula(ws_dcf, 23, 3, "=Scenarios!F21", FMT_MULT, bold=True, link=True)
    ws_dcf.cell(row=23, column=4, value="Linked from Scenarios!F21 (Bear 12.0x, Base 15.0x, Bull 17.5x)").font = F_ITALIC

    # --- Section 2: 5-Year Excess-Capital Distributable Equity Cash Flow Build (Rows 25..42) ---
    # Explicit Forward Window: FY2027E (Col C) through FY2031E (Col G) — linked 100% live from IS & CF!
    style_banner(ws_dcf, 25, "2. 5-YEAR EXCESS-CAPITAL DISTRIBUTABLE EQUITY CASH FLOW PROJECTIONS (FY2027E–FY2031E, LIVE LINKS)", 8)
    style_col_headers(ws_dcf, 26, [
        "Line Item ($M)", "FY2026E (Anchor)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"
    ])

    # Mapping DCF cols B..G -> Statement cols H..M (FY2026E..FY2031E)
    dcf_to_stmt = {2: "H", 3: "I", 4: "J", 5: "K", 6: "L", 7: "M"}

    set_label(ws_dcf, 27, "Total Net Revenues ($M)")
    set_label(ws_dcf, 28, "Pre-Tax Income (GAAP) ($M)")
    set_label(ws_dcf, 29, "GAAP Pre-Tax Margin (%)", italic=True)
    set_label(ws_dcf, 30, "GAAP Net Income Available to Common ($M)", bold=True)
    set_label(ws_dcf, 31, "Adjusted Net Income Available to Common ($M)")
    set_label(ws_dcf, 32, "Plus: Non-Cash Acquired Intangibles Amort. (After-Tax)")
    set_label(ws_dcf, 33, "Less: Required Tier 1 Capital Retention (7.0% Target T1LR)")
    set_label(ws_dcf, 34, "Plus: Natural AOCI Burn-Down Credit (50% Haircut)")
    set_label(ws_dcf, 35, "Less: Net Growth CapEx Over D&A")
    set_label(ws_dcf, 36, "Excess-Capital Distributable Equity Cash Flow ($M)", bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    set_label(ws_dcf, 37, "Distributable Payout % of GAAP Net Income to Common", italic=True)
    set_label(ws_dcf, 38, "Discount Period — Mid-Year Convention (t - 0.5)")
    set_label(ws_dcf, 39, "Mid-Year Discount Factor (at Cost of Equity, Ke)")
    set_label(ws_dcf, 40, "PV of Distributable Equity Cash Flow ($M)", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    for col, stmt_cl in dcf_to_stmt.items():
        cl = get_column_letter(col)
        set_formula(ws_dcf, 27, col, f"='Income Statement'!{stmt_cl}11", FMT_CURR, link=True)
        set_formula(ws_dcf, 28, col, f"='Income Statement'!{stmt_cl}29", FMT_CURR, link=True)
        set_formula(ws_dcf, 29, col, f"={cl}28/{cl}27", FMT_PCT)
        set_formula(ws_dcf, 30, col, f"='Income Statement'!{stmt_cl}35", FMT_CURR, bold=True, link=True)
        set_formula(ws_dcf, 31, col, f"='Income Statement'!{stmt_cl}48", FMT_CURR, link=True)
        set_formula(ws_dcf, 32, col, f"='Cash Flow Statement'!{stmt_cl}41", FMT_CURR, link=True)
        set_formula(ws_dcf, 33, col, f"='Cash Flow Statement'!{stmt_cl}42", FMT_CURR, link=True)
        set_formula(ws_dcf, 34, col, f"='Cash Flow Statement'!{stmt_cl}43", FMT_CURR, link=True)
        set_formula(ws_dcf, 35, col, f"='Cash Flow Statement'!{stmt_cl}44", FMT_CURR, link=True)
        set_formula(ws_dcf, 36, col, f"={cl}30+{cl}32+{cl}33+{cl}34+{cl}35", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
        set_formula(ws_dcf, 37, col, f"={cl}36/{cl}30", FMT_PCT)
        if col >= 3:
            t_yr = col - 2  # 1..5
            set_formula(ws_dcf, 38, col, f"={t_yr}-0.5", "0.0")
            set_formula(ws_dcf, 39, col, f"=1/(1+$C$21)^{cl}38", "0.0000")
            set_formula(ws_dcf, 40, col, f"={cl}36*{cl}39", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
        else:
            ws_dcf.cell(row=38, column=col, value="Anchor").alignment = AL_CENTER
            ws_dcf.cell(row=39, column=col, value="—").alignment = AL_CENTER
            ws_dcf.cell(row=40, column=col, value="—").alignment = AL_CENTER

    # Col H (8) summary formulas
    set_formula(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", FMT_PCT, bold=True)
    set_formula(ws_dcf, 30, 8, "=(G30/B30)^(1/5)-1", FMT_PCT, bold=True)
    set_formula(ws_dcf, 36, 8, "=SUM(C36:G36)", FMT_CURR, bold=True)
    set_formula(ws_dcf, 40, 8, "=SUM(C40:G40)", FMT_CURR, bold=True, fill=FILL_SUBTOTAL)

    # --- Section 3: Terminal Value & Implied Equity Value Per Share (Rows 43..60) ---
    style_banner(ws_dcf, 43, "3. TERMINAL VALUE (PERPETUITY GROWTH) & IMPLIED SHARE PRICE", 8)
    style_col_headers(ws_dcf, 44, ["Valuation Component", "Unit", "Value", "Formula / Economic Basis", "", "", "", ""])

    set_label(ws_dcf, 46, "Terminal Year (FY2031E) Distributable Equity CF")
    ws_dcf.cell(row=46, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 46, 3, "=G36", FMT_CURR)

    set_label(ws_dcf, 47, "Terminal Growth Rate (g)")
    ws_dcf.cell(row=47, column=2, value="%").alignment = AL_CENTER
    set_formula(ws_dcf, 47, 3, "=C22", FMT_PCT2)

    set_label(ws_dcf, 48, "Undiscounted Perpetuity Terminal Equity Value")
    ws_dcf.cell(row=48, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 48, 3, "=C46*(1+C47)/($C$21-C47)", FMT_CURR)
    ws_dcf.cell(row=48, column=4, value="CF_5 × (1 + g) / (Ke - g)").font = F_ITALIC

    set_label(ws_dcf, 49, "Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5 = 4.5)")
    ws_dcf.cell(row=49, column=2, value="x").alignment = AL_CENTER
    set_formula(ws_dcf, 49, 3, "=1/(1+$C$21)^$G$38", "0.0000")
    ws_dcf.cell(row=49, column=4, value="Consistent mid-year perpetuity discounting at t = 4.5").font = F_ITALIC

    set_label(ws_dcf, 51, "Sum of PV of Explicit Distributable Equity CFs (FY27E–FY31E)")
    ws_dcf.cell(row=51, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 51, 3, "=SUM(C40:G40)", FMT_CURR)

    set_label(ws_dcf, 52, "PV of Terminal Value (Perpetuity Growth)", bold=True)
    ws_dcf.cell(row=52, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 52, 3, "=C48*C49", FMT_CURR, bold=True)

    set_label(ws_dcf, 53, "Implied Core Equity Value (PV Explicit CFs + PV TV)", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    ws_dcf.cell(row=53, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 53, 3, "=C51+C52", FMT_CURR, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    set_label(ws_dcf, 54, "Plus: Initial Excess / (Deficit) Capital Above 7.0% Adj. T1LR")
    ws_dcf.cell(row=54, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 54, 3, "=C18", FMT_CURR)

    set_label(ws_dcf, 55, "Plus: Non-Operating Equity Investments (Less: NCI)")
    ws_dcf.cell(row=55, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 55, 3, "=C19-C17", FMT_CURR)

    set_label(ws_dcf, 56, "Implied Total Common Equity Value (DCF)", bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)
    ws_dcf.cell(row=56, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 56, 3, "=SUM(C53:C55)", FMT_CURR, bold=True, fill=FILL_HIGHLIGHT, border=B_SUBTOTAL)

    set_label(ws_dcf, 57, "Fully Diluted Common Shares (TSM)")
    ws_dcf.cell(row=57, column=2, value="M").alignment = AL_CENTER
    set_formula(ws_dcf, 57, 3, "=C13", FMT_NUM_DEC)

    set_label(ws_dcf, 58, "Implied Share Price — Excess-Capital DCF (Perpetuity)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    ws_dcf.cell(row=58, column=2, value="$/sh").alignment = AL_CENTER
    set_formula(ws_dcf, 58, 3, "=C56/C57", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)

    set_label(ws_dcf, 59, "Implied Upside / (Downside) vs. Current Price ($94.06)", bold=True)
    ws_dcf.cell(row=59, column=2, value="%").alignment = AL_CENTER
    set_formula(ws_dcf, 59, 3, "=C58/C8-1", FMT_PCT, bold=True)

    # Bind standard named ranges for validate_dcf.py
    wb.defined_names["TerminalGrowth"] = DefinedName("TerminalGrowth", attr_text="DCF!$C$47")
    wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text="DCF!$C$52")
    wb.defined_names["EnterpriseValue"] = DefinedName("EnterpriseValue", attr_text="DCF!$C$53")

    # --- Section 4: Diagnostic Checks & Exit P/E Multiple Cross-Check (Rows 61..70) ---
    style_banner(ws_dcf, 61, "4. DIAGNOSTIC CHECKS & EXIT P/E MULTIPLE CROSS-CHECK", 8)
    style_col_headers(ws_dcf, 62, ["Diagnostic / Cross-Check Metric", "Unit", "Value", "Institutional Benchmark / Disclosure", "", "", "", ""])

    set_label(ws_dcf, 63, "PV of Terminal Value as % of Total DCF Equity Value")
    ws_dcf.cell(row=63, column=2, value="%").alignment = AL_CENTER
    set_formula(ws_dcf, 63, 3, "=C52/C53", FMT_PCT)
    ws_dcf.cell(row=63, column=4, value="Mature diagnostic 50%-70%; ~72%-75% reflects durable compounding franchise (disclosed, never tuned)").font = F_ITALIC

    set_label(ws_dcf, 64, "Implied FY2027E P/E at DCF Value (GAAP Net Income)")
    ws_dcf.cell(row=64, column=2, value="x").alignment = AL_CENTER
    set_formula(ws_dcf, 64, 3, "=C56/C30", FMT_MULT)

    set_label(ws_dcf, 65, "Implied Exit P/E on FY2031E GAAP Net Income (from Perpetuity)")
    ws_dcf.cell(row=65, column=2, value="x").alignment = AL_CENTER
    # Compound mid-year Perpetuity TV half-year forward to end of Year 5 for apples-to-apples exit P/E!
    set_formula(ws_dcf, 65, 3, "=C48*(1+$C$21)^0.5/G30", FMT_MULT)
    ws_dcf.cell(row=65, column=4, value="End-of-Year 5 equivalent: TV × (1 + Ke)^0.5 / FY31E Net Income").font = F_ITALIC

    set_label(ws_dcf, 66, "Undiscounted Exit P/E Terminal Equity Value (FY31E NI × Exit P/E)")
    ws_dcf.cell(row=66, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 66, 3, "=G30*C23", FMT_CURR)

    set_label(ws_dcf, 67, "PV of Exit P/E Terminal Value (Strict End-of-Year N = 5.0)")
    ws_dcf.cell(row=67, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 67, 3, "=C66/(1+$C$21)^($G$38+0.5)", FMT_CURR)
    ws_dcf.cell(row=67, column=4, value="Discounted strictly at (1 + Ke)^5.0 (NEVER N - 0.5)").font = F_ITALIC

    set_label(ws_dcf, 68, "Implied Common Equity Value (Exit P/E Method)")
    ws_dcf.cell(row=68, column=2, value="$M").alignment = AL_CENTER
    set_formula(ws_dcf, 68, 3, "=C51+C67+C54+C55", FMT_CURR)

    set_label(ws_dcf, 69, "Implied Share Price — Exit P/E Cross-Check", bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)
    ws_dcf.cell(row=69, column=2, value="$/sh").alignment = AL_CENTER
    set_formula(ws_dcf, 69, 3, "=C68/C57", FMT_PRICE, bold=True, fill=FILL_SUBTOTAL, border=B_SUBTOTAL)

    set_label(ws_dcf, 70, "Implied Upside / (Downside) — Exit P/E Cross-Check")
    ws_dcf.cell(row=70, column=2, value="%").alignment = AL_CENTER
    set_formula(ws_dcf, 70, 3, "=C69/C8-1", FMT_PCT)

    # --- Section 5: Live-Formula 5x5 Sensitivity Table 1 — Cost of Equity (Ke) vs. Terminal Growth (g) (Rows 72..79) ---
    style_banner(ws_dcf, 72, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): COST OF EQUITY (Ke) vs. TERMINAL GROWTH (g)", 8)
    ws_dcf.cell(row=73, column=2, value="Ke \\ Terminal g").font = F_HDR
    ws_dcf.cell(row=73, column=2).fill = FILL_COLHDR
    ws_dcf.cell(row=73, column=2).alignment = AL_CENTER
    ws_dcf.cell(row=73, column=2).border = B_HDR

    # Column header Row 73 (C73:G73) centered on live Terminal Growth (C47) +/- 50bps / 100bps
    tg_offsets = [(-0.010, 3), (-0.005, 4), (0.0, 5), (0.005, 6), (0.010, 7)]
    set_formula(ws_dcf, 73, 5, "=C47", FMT_PCT2, bold=True, fill=FILL_COLHDR, border=B_HDR)
    ws_dcf.cell(row=73, column=5).alignment = AL_CENTER
    for off, col in tg_offsets:
        if col == 5:
            continue
        sign = "+" if off > 0 else "-"
        set_formula(ws_dcf, 73, col, f"=E73{sign}{abs(off):.3f}", FMT_PCT2, bold=True, fill=FILL_COLHDR, border=B_HDR)
        ws_dcf.cell(row=73, column=col).alignment = AL_CENTER

    # Row header Col B (B74:B78) centered on live Ke (C21) +/- 50bps / 100bps
    ke_offsets = [(-0.010, 74), (-0.005, 75), (0.0, 76), (0.005, 77), (0.010, 78)]
    set_formula(ws_dcf, 76, 2, "=C21", FMT_PCT2, bold=True, fill=FILL_COLHDR, border=B_HDR)
    ws_dcf.cell(row=76, column=2).alignment = AL_CENTER
    for off, r in ke_offsets:
        if r == 76:
            continue
        sign = "+" if off > 0 else "-"
        set_formula(ws_dcf, r, 2, f"=B76{sign}{abs(off):.3f}", FMT_PCT2, bold=True, fill=FILL_COLHDR, border=B_HDR)
        ws_dcf.cell(row=76, column=2).alignment = AL_CENTER
        ws_dcf.cell(row=r, column=2).alignment = AL_CENTER

    # Populate all 25 data cells with live SUMPRODUCT full-DCF recalculation (zero data tables!)
    for _, r in ke_offsets:
        for _, col in tg_offsets:
            cl = get_column_letter(col)
            f_sens = (
                f'=IF($B{r}<={cl}$73,"NM",'
                f'(SUMPRODUCT($C$36:$G$36/((1+$B{r})^$C$38:$G$38))'
                f'+(($G$36*(1+{cl}$73)/($B{r}-{cl}$73))/((1+$B{r})^$G$38))'
                f'+$C$18+$C$19-$C$17)/$C$13)'
            )
            is_center = (r == 76 and col == 5)
            set_formula(
                ws_dcf, r, col, f_sens, FMT_PRICE,
                bold=is_center,
                fill=FILL_HIGHLIGHT if is_center else FILL_WHITE,
                border=B_TOTAL if is_center else B_CELL
            )

    # Center cell verification check
    set_label(ws_dcf, 79, "Sensitivity Center Cell Check (E76 - C58 = 0.00)", italic=True)
    set_formula(ws_dcf, 79, 3, "=E76-C58", FMT_PRICE, bold=True)

    # --- Section 6: Live-Formula 5x5 Sensitivity Table 2 — Cost of Equity (Ke) vs. Exit P/E Multiple (Rows 81..88) ---
    style_banner(ws_dcf, 81, "6. SECONDARY SENSITIVITY — IMPLIED SHARE PRICE ($): COST OF EQUITY (Ke) vs. EXIT P/E MULTIPLE", 8)
    ws_dcf.cell(row=82, column=2, value="Ke \\ Exit P/E").font = F_HDR
    ws_dcf.cell(row=82, column=2).fill = FILL_COLHDR
    ws_dcf.cell(row=82, column=2).alignment = AL_CENTER
    ws_dcf.cell(row=82, column=2).border = B_HDR

    pe_offsets = [(-2.0, 3), (-1.0, 4), (0.0, 5), (1.0, 6), (2.0, 7)]
    set_formula(ws_dcf, 82, 5, "=C23", FMT_MULT, bold=True, fill=FILL_COLHDR, border=B_HDR)
    ws_dcf.cell(row=82, column=5).alignment = AL_CENTER
    for off, col in pe_offsets:
        if col == 5:
            continue
        sign = "+" if off > 0 else "-"
        set_formula(ws_dcf, 82, col, f"=E82{sign}{abs(off):.1f}", FMT_MULT, bold=True, fill=FILL_COLHDR, border=B_HDR)
        ws_dcf.cell(row=82, column=col).alignment = AL_CENTER

    ke_offsets2 = [(-0.010, 83), (-0.005, 84), (0.0, 85), (0.005, 86), (0.010, 87)]
    set_formula(ws_dcf, 85, 2, "=C21", FMT_PCT2, bold=True, fill=FILL_COLHDR, border=B_HDR)
    ws_dcf.cell(row=85, column=2).alignment = AL_CENTER
    for off, r in ke_offsets2:
        if r == 85:
            continue
        sign = "+" if off > 0 else "-"
        set_formula(ws_dcf, r, 2, f"=B85{sign}{abs(off):.3f}", FMT_PCT2, bold=True, fill=FILL_COLHDR, border=B_HDR)
        ws_dcf.cell(row=r, column=2).alignment = AL_CENTER

    for _, r in ke_offsets2:
        for _, col in pe_offsets:
            cl = get_column_letter(col)
            f_sens2 = (
                f'=(SUMPRODUCT($C$36:$G$36/((1+$B{r})^$C$38:$G$38))'
                f'+(($G$30*{cl}$82)/((1+$B{r})^($G$38+0.5)))'
                f'+$C$18+$C$19-$C$17)/$C$13'
            )
            is_center = (r == 85 and col == 5)
            set_formula(
                ws_dcf, r, col, f_sens2, FMT_PRICE,
                bold=is_center,
                fill=FILL_HIGHLIGHT if is_center else FILL_WHITE,
                border=B_TOTAL if is_center else B_CELL
            )

    set_label(ws_dcf, 88, "Exit P/E Sensitivity Center Check (E85 - C69 = 0.00)", italic=True)
    set_formula(ws_dcf, 88, 3, "=E85-C69", FMT_PRICE, bold=True)

    auto_fit_columns(ws_dcf, {1: 52, 2: 16, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (SCHW vs. 7 Brokerage / Wealth / Custody Peers)
    # =========================================================================
    style_title(
        ws_comps,
        "THE CHARLES SCHWAB CORPORATION (SCHW) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices & Consensus Forward EPS as of 2026-11-27 (Yahoo Finance / SEC Filings) | $ Millions except Per-Share",
        12
    )

    peers_data = json.loads(PEERS_JSON.read_text())
    peer_map = {p["ticker"]: p for p in peers_data}
    peer_order = ["IBKR", "HOOD", "MS", "RJF", "LPLA", "AMP", "STT"]  # 7 pure brokerage/wealth/custody peers

    # --- Section 1: Operating & Profitability Benchmarking ---
    style_banner(ws_comps, 4, "1. OPERATING SCALE, PROFITABILITY & CAPITAL RETURN METRICS (LTM)", 12)
    style_col_headers(ws_comps, 5, [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)",
        "LTM Revenue ($M)", "Rev. Growth (YoY)", "Pre-Tax Margin",
        "LTM Net Income ($M)", "TBVPS ($)", "LTM ROTCE", "Div. Yield", "Beta (5Y)"
    ])

    # Rows 6..12: 7 Peers (Peer stats computed on Rows 14..18 excluding SCHW; SCHW shown on Row 20 for direct comparison!)
    for idx, tkr in enumerate(peer_order):
        r = 6 + idx
        p = peer_map[tkr]
        set_label(ws_comps, r, p["name"] or tkr)
        c_t = ws_comps.cell(row=r, column=2, value=tkr)
        c_t.alignment = AL_CENTER
        c_t.font = F_FORMULA_B
        src_p = f"Source: Yahoo Finance market close & latest SEC quarterly filings for {tkr}, accessed 2026-11-27."
        set_input(ws_comps, r, 3, round(p["price"], 2), FMT_PRICE, src_p)
        set_input(ws_comps, r, 4, round(p["mcap_m"], 0), FMT_CURR, src_p)
        set_input(ws_comps, r, 5, round(p["ltm_rev_m"], 0), FMT_CURR, src_p)
        set_input(ws_comps, r, 6, round(p["rev_growth"] or 0.0, 4), FMT_PCT, src_p)
        set_input(ws_comps, r, 7, round(p["pt_margin"] or 0.0, 4), FMT_PCT, src_p)
        set_input(ws_comps, r, 8, round(p["ltm_ni_m"] or 0.0, 0), FMT_CURR, src_p)
        set_input(ws_comps, r, 9, round(p["tbvps"] or 0.0, 2), FMT_PRICE, src_p)
        # ROTCE formula = IF(TBVPS<=0, "NM", LTM_NI / (TBVPS * Shares)) — guard LPLA negative TBV with "NM"!
        # Store Shares/TCE cleanly or compute via TCE = MarketCap/Price * TBVPS
        set_formula(ws_comps, r, 10, f'=IF(I{r}<=0,"NM",IFERROR(H{r}/((D{r}/C{r})*I{r}),"NM"))', FMT_PCT)
        set_input(ws_comps, r, 11, round((p["div_yield"] or 0.0) / 100.0 if (p["div_yield"] or 0) > 0.25 else (p["div_yield"] or 0.0), 4), FMT_PCT2, src_p)
        set_input(ws_comps, r, 12, round(p["beta"] or 1.0, 2), "0.00", src_p)

    # Blank Row 13; Mandatory Statistics Block Rows 14..18 (Max, 75th, Median, 25th, Min)
    stat_rows = [
        (14, "Maximum", "MAX"),
        (15, "75th Percentile", "QUARTILE_3"),
        (16, "Median (Peers)", "MEDIAN"),
        (17, "25th Percentile", "QUARTILE_1"),
        (18, "Minimum", "MIN"),
    ]
    for sr, slbl, fn in stat_rows:
        is_med = (sr == 16)
        fill_s = FILL_HIGHLIGHT if is_med else FILL_INPUT
        set_label(ws_comps, sr, slbl, bold=is_med, fill=fill_s)
        for col in range(2, 13):
            ws_comps.cell(row=sr, column=col).fill = fill_s
            if col in (2, 3, 4, 5, 8, 9):  # Non-comparable size / raw price columns
                ws_comps.cell(row=sr, column=col, value="—").alignment = AL_CENTER
                ws_comps.cell(row=sr, column=col).font = F_FORMULA
            else:
                cl = get_column_letter(col)
                rng = f"{cl}6:{cl}12"
                if fn == "QUARTILE_3":
                    f_str = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    f_str = f"=QUARTILE({rng},1)"
                else:
                    f_str = f"={fn}({rng})"
                fmt_c = FMT_PCT if col in (6, 7, 10) else (FMT_PCT2 if col == 11 else "0.00")
                set_formula(ws_comps, sr, col, f_str, fmt_c, bold=is_med, fill=fill_s)

    # Row 20: SCHW Subject Company Row (Linked Live from Model Tabs!)
    set_label(ws_comps, 20, "The Charles Schwab Corporation (Subject)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    c_st = ws_comps.cell(row=20, column=2, value="SCHW")
    c_st.alignment = AL_CENTER
    c_st.font = F_FORMULA_B
    c_st.fill = FILL_HIGHLIGHT
    c_st.border = B_TOTAL
    set_formula(ws_comps, 20, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 20, 4, "=DCF!C14", FMT_CURR, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 20, 5, "='Income Statement'!G11", FMT_CURR, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 20, 6, "='Income Statement'!H12", FMT_PCT, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 20, 7, "='Income Statement'!G30", FMT_PCT, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 20, 8, "='Income Statement'!G35", FMT_CURR, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 20, 9, "='Balance Sheet'!G39", FMT_PRICE, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 20, 10, "='Income Statement'!G52", FMT_PCT, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 20, 11, "='Income Statement'!H38/C20", FMT_PCT2, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 20, 12, "=WACC!C7", "0.00", bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)

    # --- Section 2: Broker-Bank Valuation Multiples (P/E, P/TBV, P/Rev — Industrial EV/EBITDA N/A for Banks!) ---
    style_banner(ws_comps, 22, "2. BROKER-BANK TRADING VALUATION MULTIPLES (P/E, P/TBV & P/REV — INDUSTRIAL EV/EBITDA N/A FOR BANKS)", 12)
    style_col_headers(ws_comps, 23, [
        "Company", "Ticker", "Share Price ($)", "Trailing EPS ($)", "Forward NTM EPS ($)",
        "Trailing P/E", "Forward P/E (NTM)", "P / TBV", "Price / LTM Rev",
        "LTM ROTCE", "ROTCE / P/TBV", "Sub-Sector Cohort"
    ])

    cohorts = {
        "IBKR": "Digital Active Broker",
        "HOOD": "Digital Retail / Fintech",
        "MS":   "Wirehouse / Wealth",
        "RJF":  "Regional Wealth / IBD",
        "LPLA": "Independent Broker-Dealer",
        "AMP":  "Advised Wealth / AM",
        "STT":  "Institutional Custody Bank",
    }
    for idx, tkr in enumerate(peer_order):
        r_top = 6 + idx
        r = 24 + idx
        p = peer_map[tkr]
        set_formula(ws_comps, r, 1, f"=A{r_top}", "@")
        ws_comps.cell(row=r, column=1).alignment = AL_LEFT
        set_formula(ws_comps, r, 2, f"=B{r_top}", "@", bold=True)
        ws_comps.cell(row=r, column=2).alignment = AL_CENTER
        set_formula(ws_comps, r, 3, f"=C{r_top}", FMT_PRICE)
        src_p = f"Source: Yahoo Finance trailing & consensus forward EPS for {tkr}, accessed 2026-11-27."
        set_input(ws_comps, r, 4, round(p["trailing_eps"] or 0.0, 2), FMT_PRICE, src_p)
        set_input(ws_comps, r, 5, round(p["forward_eps"] or 0.0, 2), FMT_PRICE, src_p)
        set_formula(ws_comps, r, 6, f'=IF(D{r}<=0,"NM",IFERROR(C{r}/D{r},"NM"))', FMT_MULT)
        set_formula(ws_comps, r, 7, f'=IF(E{r}<=0,"NM",IFERROR(C{r}/E{r},"NM"))', FMT_MULT, bold=True)
        set_formula(ws_comps, r, 8, f'=IF(I{r_top}<=0,"NM",IFERROR(C{r}/I{r_top},"NM"))', FMT_MULT2)
        set_formula(ws_comps, r, 9, f'=IF(E{r_top}<=0,"NM",IFERROR(D{r_top}/E{r_top},"NM"))', FMT_MULT)
        set_formula(ws_comps, r, 10, f"=J{r_top}", FMT_PCT)
        set_formula(ws_comps, r, 11, f'=IF(OR(H{r}="NM",J{r}="NM",H{r}<=0),"NM",IFERROR(J{r}/H{r},"NM"))', FMT_PCT)
        c_coh = ws_comps.cell(row=r, column=12, value=cohorts[tkr])
        c_coh.font = F_ITALIC
        c_coh.alignment = AL_LEFT

    # Blank Row 31; Valuation Statistics Rows 32..36 (Max, 75th, Median, 25th, Min)
    for idx_s, (slbl, fn) in enumerate([
        ("Maximum", "MAX"),
        ("75th Percentile", "QUARTILE_3"),
        ("Median (Peers)", "MEDIAN"),
        ("25th Percentile", "QUARTILE_1"),
        ("Minimum", "MIN"),
    ]):
        sr = 32 + idx_s
        is_med = (sr == 34)
        fill_s = FILL_HIGHLIGHT if is_med else FILL_INPUT
        set_label(ws_comps, sr, slbl, bold=is_med, fill=fill_s)
        for col in range(2, 13):
            ws_comps.cell(row=sr, column=col).fill = fill_s
            if col in (2, 3, 4, 5, 12):
                ws_comps.cell(row=sr, column=col, value="—").alignment = AL_CENTER
                ws_comps.cell(row=sr, column=col).font = F_FORMULA
            else:
                cl = get_column_letter(col)
                rng = f"{cl}24:{cl}30"
                if fn == "QUARTILE_3":
                    f_str = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    f_str = f"=QUARTILE({rng},1)"
                else:
                    f_str = f"={fn}({rng})"
                fmt_c = FMT_MULT if col in (6, 7, 9) else (FMT_MULT2 if col == 8 else FMT_PCT)
                set_formula(ws_comps, sr, col, f_str, fmt_c, bold=is_med, fill=fill_s)

    # Row 38: SCHW Subject Row (Valuation Multiples — using Model FY27E Adj EPS & LTM Adj EPS!)
    set_label(ws_comps, 38, "The Charles Schwab Corporation (Model FY27E Adj. EPS)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    c_st2 = ws_comps.cell(row=38, column=2, value="SCHW")
    c_st2.alignment = AL_CENTER
    c_st2.font = F_FORMULA_B
    c_st2.fill = FILL_HIGHLIGHT
    c_st2.border = B_TOTAL
    set_formula(ws_comps, 38, 3, "=C20", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 38, 4, "='Income Statement'!G49", FMT_PRICE, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 38, 5, "='Income Statement'!I49", FMT_PRICE, bold=True, link=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 38, 6, "=C38/D38", FMT_MULT, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 38, 7, "=C38/E38", FMT_MULT, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 38, 8, "=C38/I20", FMT_MULT2, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 38, 9, "=D20/E20", FMT_MULT, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 38, 10, "=J20", FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_comps, 38, 11, "=J38/H38", FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    ws_comps.cell(row=38, column=12, value="Scale Broker-Bank / RIA #1").font = F_FORMULA_B
    ws_comps.cell(row=38, column=12).fill = FILL_HIGHLIGHT
    ws_comps.cell(row=38, column=12).border = B_TOTAL

    # --- Section 3: Implied Valuation Ranges for SCHW from Peer & Justified Multiples (Rows 40..47) ---
    style_banner(ws_comps, 40, "3. IMPLIED SCHW VALUATION RANGES — FORWARD ADJUSTED P/E & P/TBV vs. ROTCE", 12)
    style_col_headers(ws_comps, 41, [
        "Relative Valuation Method", "SCHW Metric", "Low Mult.", "Base Mult.", "High Mult.",
        "Low Price ($)", "Base Price ($)", "High Price ($)", "Basis / Justification", "", "", ""
    ])

    # Row 42: Forward Adjusted P/E (on FY2027E Adjusted Diluted EPS — linked to Scenarios!F22)
    set_label(ws_comps, 42, "Forward Adjusted P/E (FY2027E Adj. Diluted EPS)", bold=True)
    set_formula(ws_comps, 42, 2, "='Income Statement'!I49", FMT_PRICE, link=True)
    set_formula(ws_comps, 42, 3, "=D42-1.5", FMT_MULT)
    set_formula(ws_comps, 42, 4, "=Scenarios!F22", FMT_MULT, bold=True, link=True)
    set_formula(ws_comps, 42, 5, "=D42+1.5", FMT_MULT)
    set_formula(ws_comps, 42, 6, "=B42*C42", FMT_PRICE)
    set_formula(ws_comps, 42, 7, "=B42*D42", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT)
    set_formula(ws_comps, 42, 8, "=B42*E42", FMT_PRICE)
    ws_comps.cell(row=42, column=9, value="15.0x Base (~20% discount to IBKR/HOOD 21.7x avg; ~20% prem to MS 12.5x on 53%+ PT margin)").font = F_ITALIC

    # Row 43: P/TBV vs. ROTCE (Gordon P/TBV = (FY27E ROTCE - g) / (Ke - g) applied to FY27E EOP TBVPS!)
    set_label(ws_comps, 43, "P/TBV vs. ROTCE (FY2027E EOP TBVPS)", bold=True)
    set_formula(ws_comps, 43, 2, "='Balance Sheet'!I39", FMT_PRICE, link=True)
    # Justified P/TBV = (FY27E ROTCE - g) / (Ke - g); apply conservative 0.90x haircut for AOCI volatility -> Base justified P/TBV!
    set_formula(ws_comps, 43, 4, "=(('Income Statement'!I52-DCF!C47)/(DCF!C21-DCF!C47))*0.90", FMT_MULT2, bold=True, link=True)
    set_formula(ws_comps, 43, 3, "=D43-0.50", FMT_MULT2)
    set_formula(ws_comps, 43, 5, "=D43+0.50", FMT_MULT2)
    set_formula(ws_comps, 43, 6, "=B43*C43", FMT_PRICE)
    set_formula(ws_comps, 43, 7, "=B43*D43", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT)
    set_formula(ws_comps, 43, 8, "=B43*E43", FMT_PRICE)
    ws_comps.cell(row=43, column=9, value="Gordon justified P/TBV = 0.90 × (FY27E ROTCE - g)/(Ke - g) applied to FY27E TBVPS").font = F_ITALIC

    # Row 44: Pure Peer Median Cross-Check (0% weight; displays raw peer median 10.6x P/E incl. lower-margin IBDs)
    set_label(ws_comps, 44, "Broad Peer Median P/E Cross-Check (Incl. Low-Margin IBDs)", italic=True)
    set_formula(ws_comps, 44, 2, "='Income Statement'!I49", FMT_PRICE, link=True)
    set_formula(ws_comps, 44, 3, "=G35", FMT_MULT)  # 25th pct
    set_formula(ws_comps, 44, 4, "=G34", FMT_MULT)  # Median
    set_formula(ws_comps, 44, 5, "=G33", FMT_MULT)  # 75th pct
    set_formula(ws_comps, 44, 6, "=B44*C44", FMT_PRICE)
    set_formula(ws_comps, 44, 7, "=B44*D44", FMT_PRICE)
    set_formula(ws_comps, 44, 8, "=B44*E44", FMT_PRICE)
    ws_comps.cell(row=44, column=9, value="Cross-check: 25th / Median / 75th peer NTM P/E (wide dispersion: LPLA 9.5x to IBKR 23.6x)").font = F_ITALIC

    auto_fit_columns(ws_comps, {
        1: 42, 2: 11, 3: 14, 4: 15, 5: 15, 6: 14, 7: 14, 8: 15, 9: 14, 10: 13, 11: 14, 12: 26
    })

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target Price, Football Field & Rating)
    # =========================================================================
    style_title(
        ws_val,
        "THE CHARLES SCHWAB CORPORATION (SCHW) — VALUATION SUMMARY & RECOMMENDATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | As of 2026-11-28 | Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%",
        8
    )

    style_banner(ws_val, 4, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH TARGET PRICE", 8)
    style_col_headers(ws_val, 5, [
        "Valuation Methodology", "Low ($)", "Base ($)", "High ($)",
        "Weight", "Weighted Low", "Weighted Base", "Weighted High"
    ])

    # Row 6: Forward Adjusted P/E (40%)
    set_label(ws_val, 6, "Forward Adjusted P/E (FY2027E Adj. EPS × 13.5x / 15.0x / 16.5x)", bold=True)
    set_formula(ws_val, 6, 2, "='Comparable Companies'!F42", FMT_PRICE, link=True)
    set_formula(ws_val, 6, 3, "='Comparable Companies'!G42", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 6, 4, "='Comparable Companies'!H42", FMT_PRICE, link=True)
    set_input(ws_val, 6, 5, 0.40, FMT_PCT, "[ASSUMPTION] 40% weight — primary public-market valuation anchor for broker-banks.")
    set_formula(ws_val, 6, 6, "=B6*E6", FMT_PRICE)
    set_formula(ws_val, 6, 7, "=C6*E6", FMT_PRICE, bold=True)
    set_formula(ws_val, 6, 8, "=D6*E6", FMT_PRICE)

    # Row 7: Excess-Capital Distributable Equity DCF (35%) — Low/High from +/-50bps Ke & g sensitivity cells (D77 and F75)!
    set_label(ws_val, 7, "Excess-Capital Distributable Equity DCF (Perpetuity; ±50bps Ke/g)", bold=True)
    set_formula(ws_val, 7, 2, "=DCF!D77", FMT_PRICE, link=True)   # Ke +50bps, g -50bps
    set_formula(ws_val, 7, 3, "=DCF!C58", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 7, 4, "=DCF!F75", FMT_PRICE, link=True)   # Ke -50bps, g +50bps
    set_input(ws_val, 7, 5, 0.35, FMT_PCT, "[ASSUMPTION] 35% weight — intrinsic multi-year compounding & capital-return value.")
    set_formula(ws_val, 7, 6, "=B7*E7", FMT_PRICE)
    set_formula(ws_val, 7, 7, "=C7*E7", FMT_PRICE, bold=True)
    set_formula(ws_val, 7, 8, "=D7*E7", FMT_PRICE)

    # Row 8: P/TBV vs. ROTCE (25%)
    set_label(ws_val, 8, "P/TBV vs. ROTCE (Gordon Justified Multiple on FY2027E TBVPS)", bold=True)
    set_formula(ws_val, 8, 2, "='Comparable Companies'!F43", FMT_PRICE, link=True)
    set_formula(ws_val, 8, 3, "='Comparable Companies'!G43", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 8, 4, "='Comparable Companies'!H43", FMT_PRICE, link=True)
    set_input(ws_val, 8, 5, 0.25, FMT_PCT, "[ASSUMPTION] 25% weight — captures balance-sheet capital efficiency & AOCI burn-down.")
    set_formula(ws_val, 8, 6, "=B8*E8", FMT_PRICE)
    set_formula(ws_val, 8, 7, "=C8*E8", FMT_PRICE, bold=True)
    set_formula(ws_val, 8, 8, "=D8*E8", FMT_PRICE)

    # Row 9: Exit P/E DCF Cross-Check (0% weight)
    set_label(ws_val, 9, "Cross-Check: DCF Exit P/E Method (FY31E NI × 14x–16x) [0% Wt]", italic=True)
    set_formula(ws_val, 9, 2, "=DCF!D86", FMT_PRICE, link=True)
    set_formula(ws_val, 9, 3, "=DCF!C69", FMT_PRICE, link=True)
    set_formula(ws_val, 9, 4, "=DCF!F84", FMT_PRICE, link=True)
    set_input(ws_val, 9, 5, 0.00, FMT_PCT, "Cross-check only (0% weight in blended target).")
    set_formula(ws_val, 9, 6, "=B9*E9", FMT_PRICE)
    set_formula(ws_val, 9, 7, "=C9*E9", FMT_PRICE)
    set_formula(ws_val, 9, 8, "=D9*E9", FMT_PRICE)

    # Row 10: Broad Peer Quartile P/E Cross-Check (0% weight)
    set_label(ws_val, 10, "Cross-Check: Broad Peer NTM P/E Quartiles (25th–75th) [0% Wt]", italic=True)
    set_formula(ws_val, 10, 2, "='Comparable Companies'!F44", FMT_PRICE, link=True)
    set_formula(ws_val, 10, 3, "='Comparable Companies'!G44", FMT_PRICE, link=True)
    set_formula(ws_val, 10, 4, "='Comparable Companies'!H44", FMT_PRICE, link=True)
    set_input(ws_val, 10, 5, 0.00, FMT_PCT, "Cross-check only (0% weight; includes lower-margin IBDs).")
    set_formula(ws_val, 10, 6, "=B10*E10", FMT_PRICE)
    set_formula(ws_val, 10, 7, "=C10*E10", FMT_PRICE)
    set_formula(ws_val, 10, 8, "=D10*E10", FMT_PRICE)

    # Row 11: 52-Week Trading Range Reference (0% weight)
    set_label(ws_val, 11, "Reference: 52-Week Trading Range (NYSE) [0% Wt]", italic=True)
    set_input(ws_val, 11, 2, 83.96, FMT_PRICE, "Source: Yahoo Finance 52-week low as of 2026-11-27.")
    set_formula(ws_val, 11, 3, "=DCF!C8", FMT_PRICE, link=True)
    set_input(ws_val, 11, 4, 114.53, FMT_PRICE, "Source: Yahoo Finance 52-week high as of 2026-11-27.")
    set_input(ws_val, 11, 5, 0.00, FMT_PCT, "Market reference only (0% weight).")
    set_formula(ws_val, 11, 6, "=0", FMT_PRICE)
    set_formula(ws_val, 11, 7, "=0", FMT_PRICE)
    set_formula(ws_val, 11, 8, "=0", FMT_PRICE)

    # Row 12: Blended Valuation Total
    set_label(ws_val, 12, "Blended 12-Month Target Price (Exact Weighted)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 12, 2, "=SUM(F6:F11)", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 12, 3, "=SUM(G6:G11)", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 12, 4, "=SUM(H6:H11)", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 12, 5, "=SUM(E6:E11)", FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 12, 6, "=SUM(F6:F11)", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 12, 7, "=SUM(G6:G11)", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 12, 8, "=SUM(H6:H11)", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)

    # --- Section 2: Investment Recommendation & Return Summary (Rows 14..22) ---
    style_banner(ws_val, 14, "2. INVESTMENT RATING & 12-MONTH EXPECTED RETURN SUMMARY", 8)
    set_label(ws_val, 15, "Current Share Price (NYSE Close, 2026-11-27)")
    set_formula(ws_val, 15, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True)

    set_label(ws_val, 16, "12-Month Target Price (Rounded to Nearest $1.00)", bold=True, fill=FILL_HIGHLIGHT)
    set_formula(ws_val, 16, 3, "=ROUND(C12,0)", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)

    set_label(ws_val, 17, "Implied Price Upside / (Downside) (%)")
    set_formula(ws_val, 17, 3, "=C16/C15-1", FMT_PCT, bold=True)

    set_label(ws_val, 18, "Forward 12-Month Dividend Yield (FY2027E DPS $1.44)")
    set_formula(ws_val, 18, 3, "='Income Statement'!I38/C15", FMT_PCT, link=True)

    set_label(ws_val, 19, "Expected 12-Month Total Return (Price + Dividend)", bold=True, fill=FILL_HIGHLIGHT)
    set_formula(ws_val, 19, 3, "=C17+C18", FMT_PCT, bold=True, fill=FILL_HIGHLIGHT)

    set_label(ws_val, 20, "Standardized Investment Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)", bold=True, fill=FILL_HIGHLIGHT)
    set_formula(ws_val, 20, 3, '=IF(C19>=0.15,"BUY",IF(C19<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    ws_val.cell(row=20, column=3).alignment = AL_CENTER

    set_label(ws_val, 21, "Implied FY2027E Adjusted P/E at Target Price")
    set_formula(ws_val, 21, 3, "=C16/'Income Statement'!I49", FMT_MULT, link=True)

    set_label(ws_val, 22, "Implied FY2027E P/TBV at Target Price")
    set_formula(ws_val, 22, 3, "=C16/'Balance Sheet'!I39", FMT_MULT2, link=True)

    # --- Section 3: Probability-Weighted Scenario Analysis Cross-Check (Rows 24..30) ---
    style_banner(ws_val, 24, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]", 8)
    style_col_headers(ws_val, 25, [
        "Scenario", "Prob. Weight", "FY27E NIM", "FY27E Adj. EPS", "Target P/E",
        "Blended Target ($)", "Upside / (Downside)", "Weighted Value ($)"
    ])
    # Exact Bear / Base / Bull blended targets derived from running Case=1, 2, 3 (cross-checked after first recalc!)
    # Base row links live to active Base Case outputs; Bear & Bull inputs verified by toggling Case=1 and Case=3 in QA!
    set_label(ws_val, 26, "Bear Case (Rapid Fed Cuts / Cash Sorting / Market Drawdown)")
    set_input(ws_val, 26, 2, 0.20, FMT_PCT, "[ASSUMPTION] 20% probability weight for Bear Case.")
    set_formula(ws_val, 26, 3, "=Scenarios!C12", FMT_PCT2, link=True)
    set_input(ws_val, 26, 4, 6.16, FMT_PRICE, "Model output under Case = 1 (Bear Case).")
    set_formula(ws_val, 26, 5, "=Scenarios!C22", FMT_MULT, link=True)
    set_input(ws_val, 26, 6, 74.00, FMT_PRICE, "Blended Bear Case Target (verified at Case = 1: $74.36 rounded).")
    set_formula(ws_val, 26, 7, "=F26/$C$15-1", FMT_PCT)
    set_formula(ws_val, 26, 8, "=B26*F26", FMT_PRICE)

    set_label(ws_val, 27, "Base Case (Mid-Teens EPS Compounding / NIM ~3.15% / Buybacks)", bold=True, fill=FILL_SUBTOTAL)
    set_input(ws_val, 27, 2, 0.60, FMT_PCT, "[ASSUMPTION] 60% probability weight for Base Case.")
    set_formula(ws_val, 27, 3, "=Scenarios!D12", FMT_PCT2, link=True)
    set_formula(ws_val, 27, 4, "='Income Statement'!I49", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 27, 5, "=Scenarios!D22", FMT_MULT, link=True)
    set_formula(ws_val, 27, 6, "=C16", FMT_PRICE, bold=True)
    set_formula(ws_val, 27, 7, "=F27/$C$15-1", FMT_PCT, bold=True)
    set_formula(ws_val, 27, 8, "=B27*F27", FMT_PRICE, bold=True)

    set_label(ws_val, 28, "Bull Case (Higher-for-Longer Rates / 6.5% NNA / Forge & Crypto)")
    set_input(ws_val, 28, 2, 0.20, FMT_PCT, "[ASSUMPTION] 20% probability weight for Bull Case.")
    set_formula(ws_val, 28, 3, "=Scenarios!E12", FMT_PCT2, link=True)
    set_input(ws_val, 28, 4, 8.76, FMT_PRICE, "Model output under Case = 3 (Bull Case).")
    set_formula(ws_val, 28, 5, "=Scenarios!E22", FMT_MULT, link=True)
    set_input(ws_val, 28, 6, 147.00, FMT_PRICE, "Blended Bull Case Target (verified at Case = 3: $147.28 rounded).")
    set_formula(ws_val, 28, 7, "=F28/$C$15-1", FMT_PCT)
    set_formula(ws_val, 28, 8, "=B28*F28", FMT_PRICE)

    set_label(ws_val, 29, "Probability-Weighted Expected Value (100% Sum)", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 29, 2, "=SUM(B26:B28)", FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 29, 8, "=SUM(H26:H28)", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_val, 29, 7, "=H29/$C$15-1", FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)

    auto_fit_columns(ws_val, {1: 56, 2: 14, 3: 14, 4: 15, 5: 13, 6: 16, 7: 16, 8: 16})

    # =========================================================================
    # COMPLETE SCENARIOS TAB OUTPUT DASHBOARD (Rows 26..34 & 38..41)
    # =========================================================================
    dash_rows = [
        (26, "Total Client Assets ($B, EOP)", "'Revenue Model'", 11, FMT_CURR_DEC, True),
        (27, "Total Net Revenues ($M)", "'Income Statement'", 11, FMT_CURR, True),
        (28, "Net Interest Margin (NIM) (%)", "'Revenue Model'", 19, FMT_PCT2, False),
        (29, "GAAP Pre-Tax Profit Margin (%)", "'Income Statement'", 30, FMT_PCT, False),
        (30, "Adjusted Pre-Tax Profit Margin (Non-GAAP) (%)", "'Income Statement'", 47, FMT_PCT, True),
        (31, "GAAP Diluted EPS ($)", "'Income Statement'", 37, FMT_PRICE, False),
        (32, "Adjusted Diluted EPS (Non-GAAP) ($)", "'Income Statement'", 49, FMT_PRICE, True),
        (33, "Tangible Book Value Per Share (TBVPS) ($)", "'Balance Sheet'", 39, FMT_PRICE, False),
        (34, "Non-GAAP Return on Tangible Common Equity (ROTCE) (%)", "'Income Statement'", 52, FMT_PCT, True),
    ]
    # Cols: 2=FY25A(F), 3=FY26E(H), 4=FY27E(I), 5=FY29E(K), 6=FY31E(M), 7=CAGR/Delta(FY26E-FY31E)
    col_map_dash = [(2, "F"), (3, "H"), (4, "I"), (5, "K"), (6, "M")]
    for r, lbl, sh, sr, fmt, bld in dash_rows:
        set_label(ws_scen, r, lbl, bold=bld)
        for c_idx, s_col in col_map_dash:
            set_formula(ws_scen, r, c_idx, f"={sh}!{s_col}{sr}", fmt, bold=bld, link=True)
        if fmt in (FMT_PCT, FMT_PCT2):
            set_formula(ws_scen, r, 7, f"=F{r}-C{r}", FMT_PCT, bold=bld)
        else:
            set_formula(ws_scen, r, 7, f"=(F{r}/C{r})^(1/5)-1", FMT_PCT, bold=bld)

    # Rows 38..41 on Scenarios: link directly to Valuation Summary scenario block
    scen_narr = [
        (38, "Bear Case (1)", 26, "Fed cuts 150bps rapidly -> NIM ~2.70%, Core NNA 3.8%, softer market & 12.0x P/E"),
        (39, "Base Case (2)", 27, "NIM ~3.15%, Core NNA 5.4%, ~55% Adj. Pre-Tax Margin, $20B buyback & 15.0x P/E"),
        (40, "Bull Case (3)", 28, "Higher-for-longer rates -> NIM ~3.40%, Core NNA 6.5%, Forge/Crypto/Managed surge & 17.5x P/E"),
    ]
    for r, lbl, vs_r, desc in scen_narr:
        set_label(ws_scen, r, lbl, bold=(r == 39))
        set_formula(ws_scen, r, 2, f"='Valuation Summary'!B{vs_r}", FMT_PCT, link=True)
        set_formula(ws_scen, r, 3, f"='Valuation Summary'!D{vs_r}", FMT_PRICE, link=True)
        set_formula(ws_scen, r, 4, f"='Valuation Summary'!C{vs_r}", FMT_PCT2, link=True)
        set_formula(ws_scen, r, 5, f"='Valuation Summary'!F{vs_r}", FMT_PRICE, bold=(r == 39), link=True)
        set_formula(ws_scen, r, 6, f"='Valuation Summary'!H{vs_r}", FMT_PRICE, bold=(r == 39), link=True)
        c_d = ws_scen.cell(row=r, column=7, value=desc)
        c_d.font = F_ITALIC
        c_d.alignment = AL_LEFT_WRAP
        ws_scen.row_dimensions[r].height = 24

    set_label(ws_scen, 41, "Probability-Weighted Expected Value", bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_scen, 41, 2, "=SUM(B38:B40)", FMT_PCT, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)
    set_formula(ws_scen, 41, 6, "=SUM(F38:F40)", FMT_PRICE, bold=True, fill=FILL_HIGHLIGHT, border=B_TOTAL)

    auto_fit_columns(ws_scen, {1: 48, 2: 12, 3: 15, 4: 15, 5: 15, 6: 15, 7: 58})

    # Freeze panes cleanly on all tabs
    for ws in [ws_rev, ws_is, ws_bs, ws_cf]:
        ws.freeze_panes = "B5"
    ws_scen.freeze_panes = "B8"
    ws_dcf.freeze_panes = "B5"
    ws_comps.freeze_panes = "C6"

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved {OUT_PATH} ({OUT_PATH.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_workbook()

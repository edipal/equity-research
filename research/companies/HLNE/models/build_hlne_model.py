#!/usr/bin/env python3
"""
Hamilton Lane Incorporated (NASDAQ: HLNE) — Institutional Financial & Valuation Model Builder
Report Date: 2026-11-30 | Market Close: 2026-11-27 ($87.40) | SEC CIK: 0001433642

Generates a 9-tab live-formula Excel workbook:
  1. Scenarios              (Single workbook Case switch: 1=Bear, 2=Base, 3=Bull)
  2. Revenue Model          (AUM/AUA, FEAUM by CSA/Closed-End/Evergreen, Product & Geo Rev, FRE, SBC-Expensed Econ FRE)
  3. Income Statement       (Exact SEC GAAP IS FY23A-FY26A + Q2'27 LTM + FY27E-FY31E + Non-GAAP FRE/Adj NI Memo)
  4. Balance Sheet          (Exact SEC GAAP BS + Balance Check = 0.00 + Corporate vs Consolidated Funds VIEs + TRA)
  5. Cash Flow Statement    (Exact SEC GAAP CF + Cash Tie-Out Check = 0.00 + Levered FCF)
  6. WACC                   (Gross-Cap E+D+P WACC: ^TNX 4.94% + Blume Beta 1.12 * 5.0% ERP + Actual Kd 5.15%)
  7. DCF                    (EOY SBC-Expensed Unlevered DCF + Exit Multiple + FRE/PRE SOTP + Two 5x5 Live Sensitivities)
  8. Comparable Companies   (10 Alt-Manager Peers: STEP, GCMG, RPC[ex-P10], ARES, BX, KKR, APO, TPG, CG, OWL + HLNE)
  9. Valuation Summary      (40% DCF Perpetuity / 35% FRE-PRE SOTP / 25% Alt-Manager Comps + Rating + Bear/Base/Bull)
"""

import argparse
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

DEFAULT_OUT = Path("research/companies/HLNE/models/HLNE_Financial_Model_2026-11-30.xlsx")

# ── Institutional Styling Palette (.agents/rules/financial-modeling.md) ───────
FONT_NAME = "Calibri"
F_TITLE   = Font(name=FONT_NAME, size=14, bold=True,  color="FFFFFF")
F_SUB     = Font(name=FONT_NAME, size=10, italic=True, color="FFFFFF")
F_SEC     = Font(name=FONT_NAME, size=11, bold=True,  color="FFFFFF")
F_HDR     = Font(name=FONT_NAME, size=10, bold=True,  color="000000")
F_BOLD    = Font(name=FONT_NAME, size=10, bold=True,  color="000000")
F_REG     = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_ITAL    = Font(name=FONT_NAME, size=9,  italic=True, color="333333")
F_BLUE    = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_BLUE_B  = Font(name=FONT_NAME, size=10, bold=True,  color="0000FF")
F_GREEN   = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_GREEN_B = Font(name=FONT_NAME, size=10, bold=True,  color="008000")

FILL_NAVY   = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT  = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL  = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")

THIN     = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE   = Side(border_style="double", color="000000")
BDR_DATA  = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BDR_TOTAL = Border(top=Side(border_style="thin", color="000000"), bottom=DOUBLE, left=THIN, right=THIN)
BDR_SUB   = Border(top=Side(border_style="thin", color="000000"), bottom=Side(border_style="thin", color="000000"), left=THIN, right=THIN)
BDR_HDR   = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

FMT_CURR  = '#,##0.0;(#,##0.0);"-"'
FMT_CURR0 = '#,##0;(#,##0);"-"'
FMT_PRICE = '$#,##0.00;($#,##0.00);"-"'
FMT_PRICE0= '$#,##0;($#,##0);"-"'
FMT_PCT   = '0.0%'
FMT_PCT2  = '0.00%'
FMT_MULT  = '0.0"x"'
FMT_INT   = '#,##0'
FMT_SH    = '#,##0.00'
FMT_DEC2  = '0.00'


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = F_TITLE; c1.fill = FILL_NAVY; c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2.font = F_SUB;   c2.fill = FILL_NAVY; c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(2, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 18


def style_section(ws, row, max_col, title):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_SEC; c.fill = FILL_NAVY; c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(2, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row, i, h)
        c.font = F_HDR; c.fill = FILL_SUBHDR; c.border = BDR_HDR
        c.alignment = Alignment(horizontal="left" if i == 1 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 24


def set_cell(ws, r, c, val, fmt=None, font=None, fill=None, border=BDR_DATA, align=None, comment=None):
    cell = ws.cell(r, c, val)
    if font:   cell.font = font
    if fill:   cell.fill = fill
    if border: cell.border = border
    if fmt:    cell.number_format = fmt
    cell.alignment = align if align else Alignment(horizontal="left" if c == 1 else "right", vertical="center")
    if comment:
        cell.comment = Comment(comment, "Analyst Model")
    return cell


def add_defined_name(wb, name, ref):
    wb.defined_names.add(DefinedName(name, attr_text=ref))


def autofit(ws, widths):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.views.sheetView[0].showGridLines = True


def build_workbook(out_path: Path, case_val: int = 2, bear_val=87.0, bull_val=155.0, bear_eps=7.10, bull_eps=9.30):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Columns B..K (2..11):
    # B=2(FY2023A), C=3(FY2024A), D=4(FY2025A), E=5(FY2026A), F=6(Q2'27 LTM),
    # G=7(FY2027E), H=8(FY2028E), I=9(FY2029E), J=10(FY2030E), K=11(FY2031E)
    PERIODS = [
        "FY2023A", "FY2024A", "FY2025A", "FY2026A", "Q2'27 LTM",
        "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    MAX_C = 11  # A..K
    SUB_TXT = (
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | "
        "Report Date: 2026-11-30 | Close: $87.40 (2026-11-27) | FY Ends March 31 | $ Millions (except per-share) | [ANALYST NAME — REVIEW REQUIRED]"
    )

    # ==========================================================================
    # TAB 1: SCENARIOS
    # ==========================================================================
    ws_sc = wb.create_sheet("Scenarios")
    style_banner(ws_sc, 7, "HAMILTON LANE INCORPORATED (NASDAQ: HLNE) — SCENARIO DRIVERS & ASSUMPTIONS", SUB_TXT)

    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
    set_cell(ws_sc, 4, 2, case_val, fmt=FMT_INT, font=F_BLUE_B, fill=FILL_TOTAL, border=BDR_SUB,
             align=Alignment(horizontal="center"),
             comment="Workbook-wide Case toggle: 1=Bear, 2=Base, 3=Bull. Drives all 9 tabs dynamically. [ASSUMPTION]")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=FILL_TOTAL,
             border=BDR_SUB, align=Alignment(horizontal="center"))
    for c in range(4, 8):
        set_cell(ws_sc, 4, c, "", fill=FILL_TOTAL, border=BDR_SUB)

    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Case"
    ws_sc.add_data_validation(dv)
    dv.add("B4")

    style_section(ws_sc, 6, 7, "1. OPERATING & VALUATION SCENARIO DRIVERS (BEAR / BASE / BULL)")
    style_col_headers(ws_sc, 7, [
        "Driver / Assumption [ASSUMPTION]", "Unit", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)",
        "Active Case", "Analytical Rationale & Primary Filing Anchor"
    ])

    # Rows 8..31 (24 live drivers)
    SCENARIO_ROWS = [
        (8,  "CSA Fee-Earning AUM Annual Growth (FY27E–FY31E)",            "%",   0.005,  0.035,  0.065,  FMT_PCT,  "Q2'27 LTM +1.6% YoY ($41.5B); +80% re-ups + Guardian $5B PE mandate ramp"),
        (9,  "Closed-End Specialized Funds FEAUM Growth (FY27E–FY31E)",    "%",   0.045,  0.105,  0.155,  FMT_PCT,  "EO VI ($3.8B), Infra II ($2.0B), Sec VII ($1.3B 1st close), VC II, Credit IX"),
        (10, "Evergreen / Private Wealth FEAUM Annual Growth (FY27E–FY31E)","%",  0.090,  0.185,  0.260,  FMT_PCT,  "Q2'27 AUM ~$21B (+42% YoY), $800M Q2 net inflows, Park Ave Sec & ELTIF 2.0"),
        (11, "Total Discretionary AUM / FEAUM Multiplier",                  "x",  1.72,   1.76,   1.80,   FMT_MULT, "Q2'27 ratio 1.755x ($150.8B AUM / $85.9B FEAUM); shadow fee-paying backlog"),
        (12, "Non-Discretionary AUA Annual Growth (FY27E–FY31E)",           "%",  0.035,  0.065,  0.095,  FMT_PCT,  "Q2'27 AUA $929.1B (+8.1% YoY); institutional advisory & Cobalt data footprint"),
        (13, "Specialized Funds Effective Mgmt Fee Rate (on Avg FEAUM)",    "%",  0.0094, 0.0101, 0.0106, FMT_PCT2, "Q2'27 LTM 1.03% ($420M / $40.6B avg); mix shift toward 1.25%+ Evergreen funds"),
        (14, "Customized Separate Accounts Effective Mgmt Fee Rate",        "%",  0.0032, 0.0034, 0.0036, FMT_PCT2, "FY26A 0.35%, Q2'27 LTM 0.34% ($140M / $41.1B avg); sticky institutional fee"),
        (15, "Reporting, Data & Analytics (Cobalt) Annual Rev Growth",      "%",  0.060,  0.130,  0.190,  FMT_PCT,  "FY26A +22.3% ($35.8M), H1 FY27 +15.1% ($19.6M); Cobalt LP SaaS expansion"),
        (16, "Advisory, Fund Reimb. & Dist. Mgmt Annual Growth",            "%",  0.000,  0.030,  0.060,  FMT_PCT,  "Mature fixed-fee advisory ($20.5M FY26) + reimbursement & dist. mgmt"),
        (17, "Evergreen FRPR Yield (% of Avg Evergreen FEAUM)",             "%",  0.0030, 0.0048, 0.0065, FMT_PCT2, "Q2'27 LTM 0.78% ($140.3M); normalized conservatively below FY26-27 peak"),
        (18, "Drawdown & CSA Gross Carry (% of Beg. Total AUM)",            "%",  0.00045,0.00080,0.00120,FMT_PCT2, "$1.59B unrealized carry backlog (70% <8 yrs old); gradual PE exit recovery"),
        (19, "Fee-Related Compensation Ratio (% of Mgmt & Advisory Fees)",  "%",  0.375,  0.345,  0.325,  FMT_PCT,  "FY26A 36.0% ($210.6M / $584.7M); operating leverage as Specialized/Evergreen scale"),
        (20, "Incentive Fee Compensation Payout Ratio (% of Total Carry)",  "%",  0.260,  0.240,  0.220,  FMT_PCT,  "FY26A 21.8%, Q2'27 LTM 21.4%; 10-K notes ~25% carry plan payout"),
        (21, "Equity-Based Compensation (SBC % of Total GAAP Revenue)",     "%",  0.070,  0.060,  0.052,  FMT_PCT,  "STRICTLY EXPENSED in EBIT & UFCF: FY26A 6.7% ($50.9M), Q2'27 LTM 6.0% ($52.3M)"),
        (22, "General, Admin & Other OpEx (% of Total GAAP Revenue)",       "%",  0.178,  0.165,  0.154,  FMT_PCT,  "FY26A 17.4% ($132.1M), Q2'27 LTM 17.0%; placement commissions + tech leverage"),
        (23, "Statutory Corporate Effective Tax Rate (Fully-Converted)",    "%",  0.245,  0.234,  0.225,  FMT_PCT,  "Q2'27 ER Non-GAAP statutory rate 23.4% (21.0% fed + 2.4% state net of fed)"),
        (24, "CapEx (FF&E) % of Total GAAP Revenue",                        "%",  0.014,  0.011,  0.009,  FMT_PCT,  "Ultra capital-light: FY24 2.0%, FY25 1.7%, FY26 0.8%, Q2'27 LTM 1.2%"),
        (25, "Annual Class A Share Repurchases ($M)",                       "$M", 25.0,   50.0,   75.0,   FMT_CURR, "$100M authorization ($20M Q4 FY26 + $50M H1 FY27); offsets SBC dilution"),
        (26, "CAPM Forward Equity Beta (Blume-Adjusted)",                   "x",  1.22,   1.12,   1.02,   FMT_DEC2, "yfinance 5Y beta 1.174 -> Blume (2/3*1.174 + 1/3*1.0) = 1.12"),
        (27, "DCF Perpetuity Terminal Growth Rate (g)",                     "%",  0.025,  0.030,  0.035,  FMT_PCT,  "Strictly <= 3.5% & < WACC; secular private-markets compounding"),
        (28, "DCF Exit Multiple (EV / FY31E GAAP EBITDA)",                  "x",  10.5,   12.5,   14.5,   FMT_MULT, "Cross-check exit multiple on SBC-expensed FY31E GAAP EBITDA"),
        (29, "SOTP Target Economic Pre-Tax FRE Multiple (FY28E, SBC-Exp.)", "x",  14.5,   17.0,   19.5,   FMT_MULT, "Applied to SBC-expensed Economic FRE (~15.0x on Mgmt Reported FRE)"),
        (30, "SOTP Target Net Carry / PRE Multiple (FY28E)",                "x",  5.0,    6.5,    8.0,    FMT_MULT, "Cyclical carried interest ex-FRPR net of 24% carry comp"),
        (31, "Trading Comps Target Multiple (P / FY28E Non-GAAP EPS)",      "x",  12.0,   14.0,   16.0,   FMT_MULT, "Modest premium to 10-peer median (12.6x) / inline with STEP (14.1x)"),
    ]
    for r, lbl, unit, bear, base, bull, fmt, rat in SCENARIO_ROWS:
        set_cell(ws_sc, r, 1, lbl, font=F_REG)
        set_cell(ws_sc, r, 2, unit, font=F_REG, align=Alignment(horizontal="center"))
        set_cell(ws_sc, r, 3, bear, fmt=fmt, font=F_BLUE, fill=FILL_INPUT, comment=f"Bear Case assumption. {rat} [ASSUMPTION]")
        set_cell(ws_sc, r, 4, base, fmt=fmt, font=F_BLUE, fill=FILL_INPUT, comment=f"Base Case assumption. {rat} [ASSUMPTION]")
        set_cell(ws_sc, r, 5, bull, fmt=fmt, font=F_BLUE, fill=FILL_INPUT, comment=f"Bull Case assumption. {rat} [ASSUMPTION]")
        set_cell(ws_sc, r, 6, f"=CHOOSE(INT($B$4),C{r},D{r},E{r})", fmt=fmt, font=F_BOLD, fill=FILL_TOTAL)
        set_cell(ws_sc, r, 7, rat, font=F_ITAL, align=Alignment(horizontal="left"))

    # Section 2: Active Case Model Outputs Summary (live cross-sheet links)
    style_section(ws_sc, 33, 7, "2. ACTIVE CASE SUMMARY OUTPUTS (LIVE CROSS-SHEET LINKS)")
    style_col_headers(ws_sc, 34, ["Key Metric ($M, except per-share & %)", "FY2026A", "Q2'27 LTM", "FY2027E", "FY2028E", "FY2031E", "FY26A–FY31E CAGR / Delta"])
    OUT_ROWS = [
        (35, "Total Fee-Earning AUM ($B)",                   "='Revenue Model'!E11", "='Revenue Model'!F11", "='Revenue Model'!G11", "='Revenue Model'!H11", "='Revenue Model'!K11", "=(F35/B35)^(1/5)-1", FMT_CURR, FMT_PCT),
        (36, "Total GAAP Revenues ($M)",                     "='Income Statement'!E9", "='Income Statement'!F9", "='Income Statement'!G9", "='Income Statement'!H9", "='Income Statement'!K9", "=(F36/B36)^(1/5)-1", FMT_CURR, FMT_PCT),
        (37, "Management & Advisory Fees ($M)",              "='Income Statement'!E6", "='Income Statement'!F6", "='Income Statement'!G6", "='Income Statement'!H6", "='Income Statement'!K6", "=(F37/B37)^(1/5)-1", FMT_CURR, FMT_PCT),
        (38, "Reported Pre-Tax FRE (Non-GAAP, $M)",          "='Revenue Model'!E45", "='Revenue Model'!F45", "='Revenue Model'!G45", "='Revenue Model'!H45", "='Revenue Model'!K45", "=(F38/B38)^(1/5)-1", FMT_CURR, FMT_PCT),
        (39, "Economic Pre-Tax FRE (SBC-Expensed, $M)",      "='Revenue Model'!E48", "='Revenue Model'!F48", "='Revenue Model'!G48", "='Revenue Model'!H48", "='Revenue Model'!K48", "=(F39/B39)^(1/5)-1", FMT_CURR, FMT_PCT),
        (40, "GAAP Operating Income / EBIT ($M)",            "='Income Statement'!E17","='Income Statement'!F17","='Income Statement'!G17","='Income Statement'!H17","='Income Statement'!K17","=(F40/B40)^(1/5)-1", FMT_CURR, FMT_PCT),
        (41, "GAAP Operating Margin (%)",                    "='Income Statement'!E18","='Income Statement'!F18","='Income Statement'!G18","='Income Statement'!H18","='Income Statement'!K18","=F41-B41",           FMT_PCT,  FMT_PCT),
        (42, "Non-GAAP Diluted EPS ($/sh, Total Econ.)",     "='Revenue Model'!E56", "='Revenue Model'!F56", "='Revenue Model'!G56", "='Revenue Model'!H56", "='Revenue Model'!K56", "=(F42/B42)^(1/5)-1", FMT_PRICE,FMT_PCT),
        (43, "Economic Diluted EPS (SBC-Expensed, $/sh)",    "='Revenue Model'!E58", "='Revenue Model'!F58", "='Revenue Model'!G58", "='Revenue Model'!H58", "='Revenue Model'!K58", "=(F43/B43)^(1/5)-1", FMT_PRICE,FMT_PCT),
        (44, "Unlevered Free Cash Flow (DCF UFCF, $M)",      "N/A",                  "N/A",                  "=DCF!C30",             "=DCF!D30",             "=DCF!G30",             "=(F44/D44)^(1/4)-1", FMT_CURR, FMT_PCT),
    ]
    for r, lbl, c2, c3, c4, c5, c6, c7, f_val, f_end in OUT_ROWS:
        set_cell(ws_sc, r, 1, lbl, font=F_BOLD if r in (36, 39, 40, 42) else F_REG)
        for ci, expr in [(2, c2), (3, c3), (4, c4), (5, c5), (6, c6)]:
            is_fx = isinstance(expr, str) and expr.startswith("=")
            set_cell(ws_sc, r, ci, expr, fmt=f_val if is_fx else None, font=F_GREEN if is_fx else F_ITAL)
        set_cell(ws_sc, r, 7, c7, fmt=f_end, font=F_BOLD, fill=FILL_TOTAL)

    autofit(ws_sc, {1: 52, 2: 12, 3: 14, 4: 14, 5: 14, 6: 14, 7: 58})

    # ==========================================================================
    # TAB 2: REVENUE MODEL
    # ==========================================================================
    ws_rev = wb.create_sheet("Revenue Model")
    style_banner(ws_rev, MAX_C, "HAMILTON LANE INCORPORATED (NASDAQ: HLNE) — AUM, FEAUM, REVENUE & FRE MODEL", SUB_TXT)
    style_col_headers(ws_rev, 4, ["Line Item ($ Millions, except AUM/FEAUM in $ Billions)", *PERIODS])

    # Historicals (FY23A, FY24A, FY25A, FY26A, Q2'27 LTM) from FY24 10-K, FY26 10-K, Q2 FY27 10-Q & ER
    # Section A: AUM / AUA & FEAUM ($ Billions)
    style_section(ws_rev, 5, MAX_C, "A. ASSETS UNDER MANAGEMENT / ADVISEMENT & FEE-EARNING AUM ($ BILLIONS)")
    # Rows:
    # 6: Customized Separate Accounts (CSA) FEAUM ($B)
    # 7: Closed-End Specialized Funds FEAUM ($B)
    # 8: Evergreen / Private Wealth FEAUM ($B)
    # 9: Total Specialized Funds FEAUM ($B) [=SUM(7:8)]
    # 10: Memo: Specialized Funds % of Total FEAUM
    # 11: Total Fee-Earning AUM ($B) [=6+9]
    # 12: Total FEAUM YoY Growth (%)
    # 13: Total Discretionary AUM ($B)
    # 14: Non-Discretionary AUA ($B)
    # 15: Total Asset Footprint (AUM + AUA, $B)
    # 16: Blended Management Fee Rate (% of Avg FEAUM)

    H_CSA_FE   = [34.7, 37.8, 39.3, 40.9, 41.5]   # Q4 FY26 ER p.7/17, Q2 FY27 ER p.7/17 ($40,943M Mar-26, $41,460M Sep-26)
    H_EVG_FE   = [ 3.4,  6.8, 12.1, 18.0, 21.0]   # Q2 FY27 Call: Evergreen ~$21B (+42% YoY, +$6B YoY vs ~$14.8B Sep-25); FY26 ~$18B
    H_CE_FE    = [19.6, 21.2, 20.6, 22.6, 23.5]   # Total Spec FEAUM: Mar-23 $23.0B, Mar-24 $28.0B, Mar-25 $32.7B, Mar-26 $40.6B, Sep-26 $44.5B -> exact Spec - Evg!
    H_AUM      = [112.3, 124.4, 138.3, 141.8, 150.8] # Q4 FY26 ER & Q2 FY27 ER p.17 ($141,834M Mar-26, $150,776M Sep-26)
    H_AUA      = [744.8, 796.3, 819.5, 905.3, 929.1] # Q4 FY26 ER & Q2 FY27 ER p.17 ($905,317M Mar-26, $929,081M Sep-26)

    set_cell(ws_rev, 6, 1, "Customized Separate Accounts (CSA) FEAUM ($B)", font=F_REG)
    set_cell(ws_rev, 7, 1, "Closed-End Specialized Funds FEAUM ($B)", font=F_REG)
    set_cell(ws_rev, 8, 1, "Evergreen / Private Wealth Platform FEAUM ($B)", font=F_REG)
    set_cell(ws_rev, 9, 1, "Total Specialized Funds FEAUM ($B)", font=F_BOLD, border=BDR_SUB)
    set_cell(ws_rev, 10, 1, "  Specialized Funds % of Total FEAUM", font=F_ITAL)
    set_cell(ws_rev, 11, 1, "Total Fee-Earning AUM (FEAUM, $B)", font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_rev, 12, 1, "  Total FEAUM YoY Growth (%)", font=F_ITAL)
    set_cell(ws_rev, 13, 1, "Total Discretionary AUM ($B)", font=F_REG)
    set_cell(ws_rev, 14, 1, "Non-Discretionary Assets Under Advisement (AUA, $B)", font=F_REG)
    set_cell(ws_rev, 15, 1, "Total Asset Footprint (AUM + AUA, $B)", font=F_BOLD, border=BDR_SUB)
    set_cell(ws_rev, 16, 1, "Implied Mgmt Fee Rate (CSA+Spec Fees / Avg FEAUM)", font=F_ITAL)

    for idx in range(5):
        col = idx + 2
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 6, col, H_CSA_FE[idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: HLNE FY26 10-K / Q2 FY27 ER p.7 & p.17")
        set_cell(ws_rev, 7, col, H_CE_FE[idx],  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: Total Specialized Funds FEAUM less Evergreen Platform AUM (Q2 FY27 Call)")
        set_cell(ws_rev, 8, col, H_EVG_FE[idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: Q2 FY27 Earnings Call (Sep-26 ~$21B, +42% YoY); prior years reconciled to ER")
        set_cell(ws_rev, 9, col, f"=SUM({cl}7:{cl}8)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 10, col, f"={cl}9/{cl}11", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_rev, 11, col, f"={cl}6+{cl}9", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_rev, 12, col, "N/A" if idx == 0 else (f"=({cl}11/{pl}11)-1" if idx < 4 else f"=({cl}11/D11)-1"), fmt=FMT_PCT if idx > 0 else None, font=F_ITAL)
        set_cell(ws_rev, 13, col, H_AUM[idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: HLNE Q4 FY26 & Q2 FY27 Earnings Presentations p.17")
        set_cell(ws_rev, 14, col, H_AUA[idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: HLNE Q4 FY26 & Q2 FY27 Earnings Presentations p.17")
        set_cell(ws_rev, 15, col, f"={cl}13+{cl}14", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 16, col, f"=({cl}19+{cl}20)/(AVERAGE({pl}11,{cl}11)*1000)" if idx > 0 else f"=({cl}19+{cl}20)/({cl}11*1000)", fmt=FMT_PCT2, font=F_ITAL)

    # Projections FY27E..FY31E (col 7..11, G..K)
    # Note: FY27E builds off FY26A (col E) for full fiscal year, anchored above Sep-26 actuals!
    for j, col in enumerate(range(7, 12)):
        cl = get_column_letter(col)
        prev_fy = "E" if j == 0 else get_column_letter(col - 1)
        # Note: in FY27E (col G), Sep-26 actuals are already halfway through FY27, so FY27E uses full-year growth from FY26A (E),
        # with Evergreen FY27E stepping from Sep-26 $21.0B (+half-year growth) so FY27E is cleanly above Sep-26 actual!
        if j == 0:
            set_cell(ws_rev, 6, col, f"=F6*(1+Scenarios!$F$8*0.5)", fmt=FMT_CURR, font=F_REG)
            set_cell(ws_rev, 7, col, f"=F7*(1+Scenarios!$F$9*0.5)", fmt=FMT_CURR, font=F_REG)
            set_cell(ws_rev, 8, col, f"=F8*(1+Scenarios!$F$10*0.6)", fmt=FMT_CURR, font=F_REG)
            set_cell(ws_rev, 14, col, f"=F14*(1+Scenarios!$F$12*0.5)", fmt=FMT_CURR, font=F_REG)
        else:
            set_cell(ws_rev, 6, col, f"={prev_fy}6*(1+Scenarios!$F$8)", fmt=FMT_CURR, font=F_REG)
            set_cell(ws_rev, 7, col, f"={prev_fy}7*(1+Scenarios!$F$9)", fmt=FMT_CURR, font=F_REG)
            set_cell(ws_rev, 8, col, f"={prev_fy}8*(1+Scenarios!$F$10)", fmt=FMT_CURR, font=F_REG)
            set_cell(ws_rev, 14, col, f"={prev_fy}14*(1+Scenarios!$F$12)", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 9, col, f"=SUM({cl}7:{cl}8)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 10, col, f"={cl}9/{cl}11", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_rev, 11, col, f"={cl}6+{cl}9", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_rev, 12, col, f"=({cl}11/{prev_fy}11)-1", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_rev, 13, col, f"={cl}11*Scenarios!$F$11", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 15, col, f"={cl}13+{cl}14", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 16, col, f"=({cl}19+{cl}20)/(AVERAGE({prev_fy}11,{cl}11)*1000)", fmt=FMT_PCT2, font=F_ITAL)

    # Section B: GAAP Revenue Disaggregation by Product / Stream ($M)
    style_section(ws_rev, 18, MAX_C, "B. REVENUE BY PRODUCT & FEE STREAM (GAAP, $ MILLIONS — 10-K NOTE 3)")
    # Rows 19..30:
    # 19: Specialized Funds Management Fees
    # 20: Customized Separate Accounts Management Fees
    # 21: Reporting, Monitoring, Data & Analytics (Cobalt LP)
    # 22: Advisory Fees
    # 23: Fund Reimbursement & Distribution Management Fees
    # 24: Total Management & Advisory Fees [=SUM(19:23)]
    # 25:   Management & Advisory Fees YoY Growth (%)
    # 26: Incentive Fees — Evergreen FRPR (Recurring)
    # 27: Incentive Fees — Drawdown Funds & CSAs (Carried Interest)
    # 28: Incentive Fees — Consolidated Funds & Partnerships
    # 29: Total Incentive Fees [=SUM(26:28)]
    # 30: Total GAAP Revenues [=24+29]
    # 31:   Total GAAP Revenues YoY Growth (%)

    # Exact SEC historicals ($M) from FY24 10-K, FY26 10-K, Q2 FY27 10-Q (LTM = FY26 + H1'27 - H1'26)
    H_SPEC_FEE = [196.268, 261.012, 315.214, 374.405, 374.405 + 218.495 - 172.602]  # Q2'27 LTM = 420.298
    H_CSA_FEE  = [117.763, 128.826, 134.400, 141.535, 141.535 + 68.727  - 70.346]   # Q2'27 LTM = 139.916
    H_COBALT   = [ 24.792,  24.711,  29.244,  35.766,  35.766 + 19.612  - 17.037]   # Q2'27 LTM = 38.341
    H_ADVISORY = [ 24.785,  24.229,  22.806,  20.473,  20.473 + 9.053   - 10.917]   # Q2'27 LTM = 18.609
    H_REIMB_DM = [  8.266,  13.158,  12.200,  12.037,  12.037 + (7.547+1.962) - (3.493+1.427)] # 16.626
    # Incentive fees split into Evergreen FRPR + Other Drawdown/CSA Carry + Consolidated Funds
    # Exact from FY26 10-K & Q2 FY27 ER p.4 & p.16:
    # Note: FRPR in FRE includes Consol. Fund FRPR ($8.2M FY26), while GAAP Incentive Fees = Specialized+CSA + Consol Funds.
    # Let's match GAAP Total Incentive Fees EXACTLY to SEC 10-K/10-Q!
    # FY23: 149.931 + 6.948 = 156.879 | FY24: 101.906 + 0 = 101.906 | FY25: 198.296 + 0.803 = 199.099
    # FY26: 170.575 + 4.202 = 174.777 | Q2'27 LTM: (170.575+154.365-86.813)=238.127 + (4.202+0-4.202)=0 => 238.127
    H_EVG_INC  = [  0.000,   2.378,  69.603, 116.156, 116.156 + 100.207 - 49.616]   # Q2'27 LTM = 166.747 (Evergreen incentive fees p.16)
    H_OTH_INC  = [149.931,  99.528, 128.693,  54.419,  54.419 + (154.365-100.207) - (86.813-49.616)] # Q2'27 LTM = 71.380
    H_CF_INC   = [  6.948,   0.000,   0.803,   4.202,   0.000]

    REV_LABELS = [
        (19, "Specialized Funds Management Fees", F_REG),
        (20, "Customized Separate Accounts Management Fees", F_REG),
        (21, "Reporting, Monitoring, Data & Analytics (Cobalt LP)", F_REG),
        (22, "Advisory Fees", F_REG),
        (23, "Fund Reimbursement & Distribution Management", F_REG),
        (24, "Total Management & Advisory Fees", F_BOLD),
        (25, "  Management & Advisory Fees YoY Growth (%)", F_ITAL),
        (26, "Incentive Fees — Evergreen Platform", F_REG),
        (27, "Incentive Fees — Drawdown Funds & CSAs (Carried Interest)", F_REG),
        (28, "Incentive Fees — Consolidated Funds & Partnerships", F_REG),
        (29, "Total Incentive Fees", F_BOLD),
        (30, "Total GAAP Revenues", F_BOLD),
        (31, "  Total GAAP Revenues YoY Growth (%)", F_ITAL),
    ]
    for r, lbl, fnt in REV_LABELS:
        set_cell(ws_rev, r, 1, lbl, font=fnt,
                 fill=FILL_TOTAL if r == 30 else None,
                 border=BDR_TOTAL if r == 30 else (BDR_SUB if r in (24, 29) else BDR_DATA))

    for idx in range(5):
        col = idx + 2
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 19, col, round(H_SPEC_FEE[idx], 3), fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K Note 3 & Q2 FY27 10-Q")
        set_cell(ws_rev, 20, col, round(H_CSA_FEE[idx], 3),  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K Note 3 & Q2 FY27 10-Q")
        set_cell(ws_rev, 21, col, round(H_COBALT[idx], 3),   fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K Note 3 & Q2 FY27 10-Q")
        set_cell(ws_rev, 22, col, round(H_ADVISORY[idx], 3), fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K Note 3 & Q2 FY27 10-Q")
        set_cell(ws_rev, 23, col, round(H_REIMB_DM[idx], 3), fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K Note 3 & Q2 FY27 10-Q")
        set_cell(ws_rev, 24, col, f"=SUM({cl}19:{cl}23)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 25, col, "N/A" if idx == 0 else (f"=({cl}24/{pl}24)-1" if idx < 4 else f"=({cl}24/D24)-1"), fmt=FMT_PCT if idx > 0 else None, font=F_ITAL)
        set_cell(ws_rev, 26, col, round(H_EVG_INC[idx], 3), fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: Q4 FY26 & Q2 FY27 Earnings Presentations p.16")
        set_cell(ws_rev, 27, col, round(H_OTH_INC[idx], 3), fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 ER p.16")
        set_cell(ws_rev, 28, col, round(H_CF_INC[idx], 3),  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_rev, 29, col, f"=SUM({cl}26:{cl}28)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 30, col, f"={cl}24+{cl}29", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_rev, 31, col, "N/A" if idx == 0 else (f"=({cl}30/{pl}30)-1" if idx < 4 else f"=({cl}30/D30)-1"), fmt=FMT_PCT if idx > 0 else None, font=F_ITAL)

    # Forecast Revenue (FY27E..FY31E, cols G..K)
    for j, col in enumerate(range(7, 12)):
        cl = get_column_letter(col)
        prev_fy = "E" if j == 0 else get_column_letter(col - 1)
        # Specialized funds mgmt fee = Avg Specialized FEAUM * Specialized Fee Rate * 1000
        set_cell(ws_rev, 19, col, f"=AVERAGE({prev_fy}9,{cl}9)*1000*Scenarios!$F$13", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 20, col, f"=AVERAGE({prev_fy}6,{cl}6)*1000*Scenarios!$F$14", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 21, col, f"={prev_fy}21*(1+Scenarios!$F$15)", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 22, col, f"={prev_fy}22*(1+Scenarios!$F$16)", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 23, col, f"={prev_fy}23*(1+Scenarios!$F$16)", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 24, col, f"=SUM({cl}19:{cl}23)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 25, col, f"=({cl}24/{prev_fy}24)-1", fmt=FMT_PCT, font=F_ITAL)
        # Evergreen Incentive Fees: in FY27E H1 actual is ALREADY $100.2M, so FY27E blends actual H1 + H2 at Scenario FRPR yield!
        if j == 0:
            set_cell(ws_rev, 26, col, f"=100.207+(AVERAGE(F8,{cl}8)*1000*Scenarios!$F$17*0.5)", fmt=FMT_CURR, font=F_REG,
                     comment="FY27E = Actual H1 FY27 Evergreen Incentive Fees ($100.2M, Q2 FY27 ER p.16) + H2 at Scenario FRPR yield. [ASSUMPTION]")
            set_cell(ws_rev, 27, col, f"=54.158+({prev_fy}13*1000*Scenarios!$F$18*0.5)", fmt=FMT_CURR, font=F_REG,
                     comment="FY27E = Actual H1 FY27 Drawdown/CSA Carry ($54.2M, Q2 FY27 ER p.16) + H2 normalized carry. [ASSUMPTION]")
        else:
            set_cell(ws_rev, 26, col, f"=AVERAGE({prev_fy}8,{cl}8)*1000*Scenarios!$F$17", fmt=FMT_CURR, font=F_REG)
            set_cell(ws_rev, 27, col, f"={prev_fy}13*1000*Scenarios!$F$18", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 28, col, 0.0, fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Zero forecast speculative Consolidated Funds incentive fees [ASSUMPTION]")
        set_cell(ws_rev, 29, col, f"=SUM({cl}26:{cl}28)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 30, col, f"={cl}24+{cl}29", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_rev, 31, col, f"=({cl}30/{prev_fy}30)-1", fmt=FMT_PCT, font=F_ITAL)

    # Section C: Revenue by Geography ($M — 10-K Note 2 exact!)
    style_section(ws_rev, 33, MAX_C, "C. REVENUE BY GEOGRAPHY ($ MILLIONS — 10-K NOTE 2 DISAGGREGATION)")
    # Rows 34..38: US, International (Other Foreign Countries), Total Geo Rev, US %, Geo Check (=0)
    H_US_REV = [207.954, 224.700, 314.608, 310.354, round(871.917 * 0.409, 3)]  # Q2'27 LTM uses FY26 40.9% US share (10-Q doesn't disaggregate quarterly geo)
    H_INT_REV= [320.799, 329.142, 398.355, 448.639, round(871.917 - round(871.917 * 0.409, 3), 3)]

    set_cell(ws_rev, 34, 1, "United States Revenue ($M)", font=F_REG)
    set_cell(ws_rev, 35, 1, "Other Foreign Countries / International Revenue ($M)", font=F_REG)
    set_cell(ws_rev, 36, 1, "Total Geographic Revenue ($M)", font=F_BOLD, border=BDR_SUB)
    set_cell(ws_rev, 37, 1, "  International % of Total Revenue", font=F_ITAL)
    set_cell(ws_rev, 38, 1, "Geographic vs. Product Revenue Check ($M, must = 0)", font=F_BOLD, fill=FILL_TOTAL)

    for idx in range(5):
        col = idx + 2
        cl = get_column_letter(col)
        set_cell(ws_rev, 34, col, H_US_REV[idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT,
                 comment="Source: FY24/FY26 10-K Note 2 (Q2'27 LTM estimated at FY26 40.9% US mix [ASSUMPTION])")
        set_cell(ws_rev, 35, col, H_INT_REV[idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT,
                 comment="Source: FY24/FY26 10-K Note 2 (International = Other Foreign Countries)")
        set_cell(ws_rev, 36, col, f"=SUM({cl}34:{cl}35)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 37, col, f"={cl}35/{cl}36", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_rev, 38, col, f"={cl}36-{cl}30", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL)

    # Projected Geographic mix: International expands slightly from 59.1% to 61.5% on ELTIF 2.0 / APAC / EMEA Evergreen growth
    INT_MIX = [0.595, 0.600, 0.605, 0.610, 0.615]
    for j, col in enumerate(range(7, 12)):
        cl = get_column_letter(col)
        set_cell(ws_rev, 34, col, f"={cl}30*(1-{INT_MIX[j]})", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 35, col, f"={cl}30*{INT_MIX[j]}", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 36, col, f"=SUM({cl}34:{cl}35)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 37, col, f"={cl}35/{cl}36", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_rev, 38, col, f"={cl}36-{cl}30", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL)

    # Section D: Non-GAAP FRE, SBC-Expensed Economic FRE & Adjusted Earnings Bridge ($M)
    style_section(ws_rev, 40, MAX_C, "D. FEE-RELATED EARNINGS (FRE), SBC-EXPENSED ECONOMIC FRE & ADJUSTED EARNINGS ($M)")
    # Rows 41..58:
    # 41: Fee-Related Management & Advisory Fees (incl. Consol. Fund Mgmt Fees)
    # 42: Fee-Related Performance Revenues (FRPR — Evergreen recurring perf fees)
    # 43: Total Fee-Related Revenues (FRR) [=41+42]
    # 44: Less: Fee-Related Expenses (FRE Comp + FRE G&A, ex-SBC)
    # 45: Reported Pre-Tax Fee-Related Earnings (Mgmt Non-GAAP FRE) [=43-44]
    # 46:   Reported FRE Margin (% of FRR)
    # 47: Less: Equity-Based Compensation (SBC — Real Economic Cost)
    # 48: True Economic Pre-Tax FRE (SBC-Expensed!) [=45-47]
    # 49:   Economic FRE Margin (% of FRR)
    # 50: Net Realized Carry / PRE (Ex-FRPR Carry less Carry Comp)
    # 51: Pre-Tax Operating Distributable Proxy (Reported FRE + Net Carry)
    # 52: Adjusted Pre-Tax Net Income (Fully-Converted, Mgmt Non-GAAP)
    # 53: Adjusted Income Taxes (at Statutory Rate ~23.4%)
    # 54: Adjusted Net Income (Mgmt Non-GAAP, Fully Converted)
    # 55: Total Economic Diluted Shares (M)
    # 56: Non-GAAP Diluted EPS ($/sh, Mgmt Basis on Total Econ. Shares)
    # 57: Economic Net Income (SBC Strictly Expensed, After-Tax)
    # 58: Economic Diluted EPS ($/sh, SBC Strictly Expensed)

    H_FR_MGMT = [371.935, 452.330, 513.864, 584.686, 639.386]  # Q2'27 LTM = 584.686 + 330.579 - 275.879 = 639.386
    H_FRPR    = [  0.000,   2.378,  59.587, 102.502, 140.281]  # Q2'27 LTM = 102.502 + 83.514 - 45.735 = 140.281
    H_FR_EXP  = [203.176, 247.989, 296.986, 342.678, 380.671]  # Q2'27 LTM = 342.678 + 198.859 - 160.866 = 380.671
    H_SBC     = [  9.950,  12.133,  31.407,  50.867,  52.318]  # Q2'27 LTM = 50.867 + 26.639 - 25.188 = 52.318
    H_NET_PRE = [ 82.505,  52.251,  73.258,  34.127,  46.869]  # Carry ex-FRPR less carry comp
    H_ADJ_NI  = [178.900, 217.680, 273.741, 321.187, 376.211]  # Q2'27 LTM = 321.187 + 210.712 - 155.688 = 376.211
    H_SHARES  = [ 53.620,  53.902,  54.324,  54.469,  53.733]  # Q2'27 GAAP/Non-GAAP diluted avg; forecast anchored on 55.764M total economic!

    FRE_LABELS = [
        (41, "Fee-Related Management & Advisory Fees", F_REG, None, BDR_DATA),
        (42, "Fee-Related Performance Revenues (FRPR — Evergreen)", F_REG, None, BDR_DATA),
        (43, "Total Fee-Related Revenues (FRR)", F_BOLD, None, BDR_SUB),
        (44, "Less: Fee-Related Operating Expenses (Ex-SBC)", F_REG, None, BDR_DATA),
        (45, "Reported Pre-Tax FRE (Management Non-GAAP)", F_BOLD, FILL_TOTAL, BDR_SUB),
        (46, "  Reported FRE Margin (% of FRR)", F_ITAL, None, BDR_DATA),
        (47, "Less: Equity-Based Compensation (SBC — Real Economic Cost)", F_REG, None, BDR_DATA),
        (48, "Economic Pre-Tax FRE (SBC Strictly Expensed)", F_BOLD, FILL_TOTAL, BDR_TOTAL),
        (49, "  Economic FRE Margin (% of FRR)", F_ITAL, None, BDR_DATA),
        (50, "Net Realized Carried Interest / PRE (Ex-FRPR)", F_REG, None, BDR_DATA),
        (51, "Economic Pre-Tax Core Operating Earnings (Econ. FRE + Net PRE)", F_BOLD, None, BDR_SUB),
        (52, "Adjusted Pre-Tax Net Income (Fully-Converted, Mgmt Non-GAAP)", F_REG, None, BDR_DATA),
        (53, "Adjusted Corporate Income Taxes (Statutory ~23.4%)", F_REG, None, BDR_DATA),
        (54, "Adjusted Net Income (Mgmt Non-GAAP, Fully Converted)", F_BOLD, None, BDR_SUB),
        (55, "Total Diluted Economic Shares (M)", F_REG, None, BDR_DATA),
        (56, "Non-GAAP Diluted EPS ($/sh — Mgmt Basis)", F_BOLD, FILL_TOTAL, BDR_SUB),
        (57, "Economic Net Income (SBC Strictly Expensed, After-Tax)", F_BOLD, None, BDR_SUB),
        (58, "Economic Diluted EPS ($/sh — SBC Strictly Expensed)", F_BOLD, FILL_TOTAL, BDR_TOTAL),
    ]
    for r, lbl, fnt, fl, bdr in FRE_LABELS:
        set_cell(ws_rev, r, 1, lbl, font=fnt, fill=fl, border=bdr)

    for idx in range(5):
        col = idx + 2
        cl = get_column_letter(col)
        set_cell(ws_rev, 41, col, H_FR_MGMT[idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 ER p.21")
        set_cell(ws_rev, 42, col, H_FRPR[idx],    fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY26 10-K & Q2 FY27 ER p.4 (FRPR = recurring Evergreen perf fees)")
        set_cell(ws_rev, 43, col, f"={cl}41+{cl}42", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 44, col, H_FR_EXP[idx],  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY26 10-K & Q2 FY27 ER p.4/21 (FRE Comp + FRE G&A ex-SBC)")
        set_cell(ws_rev, 45, col, f"={cl}43-{cl}44", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        set_cell(ws_rev, 46, col, f"={cl}45/{cl}43", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_rev, 47, col, f"='Income Statement'!{cl}12", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_rev, 48, col, f"={cl}45-{cl}47", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_rev, 49, col, f"={cl}48/{cl}43", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_rev, 50, col, H_NET_PRE[idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: Incentive Fees ex-FRPR less Incentive Fee Related Comp (10-K/ER)")
        set_cell(ws_rev, 51, col, f"={cl}48+{cl}50", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        # Historical Adjusted Pre-Tax & Adjusted NI (exact from Q4 FY26 & Q2 FY27 ER p.20)
        tax_r = 0.234 if idx >= 4 else (0.233 if idx == 3 else 0.237)
        set_cell(ws_rev, 52, col, round(H_ADJ_NI[idx] / (1 - tax_r), 3), fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: Q4 FY26 & Q2 FY27 ER p.20 Adjusted Pre-Tax NI")
        set_cell(ws_rev, 53, col, f"={cl}52*{tax_r}", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 54, col, f"={cl}52-{cl}53", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 55, col, H_SHARES[idx], fmt=FMT_SH, font=F_BLUE, fill=FILL_INPUT, comment="Source: 10-K/10-Q Note 12 Fully Diluted Class A + Class B/C Units")
        set_cell(ws_rev, 56, col, f"={cl}54/{cl}55", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        # Note: Mgmt Adjusted NI ALREADY has SBC expensed in GAAP EBT! Wait: check Q2 FY27 ER p.20!
        # Look at Q2 FY27 ER p.20: Adjusted Pre-Tax NI = NI_HLI + NCI_HLA + IncomeTax = GAAP Pre-Tax NI ex-Consolidated Funds!
        # So Mgmt Adjusted NI INCLUDES GAAP SBC expense ($50.9M) AND includes Equity Income ($51.9M)!
        # Meanwhile Core Economic Operating NI (ex-volatile equity-method marks, SBC strictly expensed) = (Econ FRE + Net PRE - Net Interest) * (1 - TaxRate)!
        set_cell(ws_rev, 57, col, f"=({cl}51+'Income Statement'!{cl}21+'Income Statement'!{cl}22)*(1-{tax_r})", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 58, col, f"={cl}57/{cl}55", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Forecast FRE & Adjusted Earnings (FY27E..FY31E, cols G..K)
    for j, col in enumerate(range(7, 12)):
        cl = get_column_letter(col)
        prev_col = get_column_letter(col - 1)
        set_cell(ws_rev, 41, col, f"={cl}24", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 42, col, f"={cl}26*0.88", fmt=FMT_CURR, font=F_REG,
                 comment="88% of Evergreen Incentive Fees qualify as recurring FRPR (matches FY26A $102.5M / $116.2M = 88.2%) [ASSUMPTION]")
        set_cell(ws_rev, 43, col, f"={cl}41+{cl}42", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        # FRE Expenses = Base Comp (ex-SBC, ex-Carry Comp) + Corporate G&A
        set_cell(ws_rev, 44, col, f"='Income Statement'!{cl}11+'Income Statement'!{cl}15", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_rev, 45, col, f"={cl}43-{cl}44", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        set_cell(ws_rev, 46, col, f"={cl}45/{cl}43", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_rev, 47, col, f"='Income Statement'!{cl}12", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_rev, 48, col, f"={cl}45-{cl}47", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_rev, 49, col, f"={cl}48/{cl}43", fmt=FMT_PCT, font=F_ITAL)
        # Net PRE = (Total Incentive Fees - FRPR) - Carry Comp
        set_cell(ws_rev, 50, col, f"=({cl}29-{cl}42)-'Income Statement'!{cl}13", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 51, col, f"={cl}48+{cl}50", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        # Mgmt Adjusted Pre-Tax NI = GAAP EBT ex-Consolidated Funds (all corporate pre-tax income incl. equity income, SBC expensed)
        set_cell(ws_rev, 52, col, f"='Income Statement'!{cl}25-'Income Statement'!{cl}24", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_rev, 53, col, f"={cl}52*Scenarios!$F$23", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_rev, 54, col, f"={cl}52-{cl}53", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        # Forecast Total Economic Shares: starts from 55.764M (Sep-26 total Class A + Class B), net buybacks (~0.5M/yr) offset by SBC grants (~0.5M/yr) -> gently declining in Base/Bull!
        if j == 0:
            set_cell(ws_rev, 55, col, "=DCF!$C$10", fmt=FMT_SH, font=F_GREEN)
        else:
            set_cell(ws_rev, 55, col, f"={prev_col}55*(1+0.009)-(Scenarios!$F$25/DCF!$C$8)", fmt=FMT_SH, font=F_REG,
                     comment="Net shares = +0.9% gross SBC issuance offset by annual Class A buybacks [ASSUMPTION]")
        set_cell(ws_rev, 56, col, f"={cl}54/{cl}55", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        # Core Operating Economic NI (ex-volatile equity-method gains, SBC strictly expensed, fully taxed)
        set_cell(ws_rev, 57, col, f"=({cl}51+'Income Statement'!{cl}21+'Income Statement'!{cl}22)*(1-Scenarios!$F$23)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_rev, 58, col, f"={cl}57/{cl}55", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)

    autofit(ws_rev, {1: 54, **{c: 13 for c in range(2, MAX_C + 1)}})

    # ==========================================================================
    # TAB 3: INCOME STATEMENT (Exact SEC GAAP IS FY23A-FY26A + Q2'27 LTM + FY27E-FY31E)
    # ==========================================================================
    ws_is = wb.create_sheet("Income Statement")
    style_banner(ws_is, MAX_C, "HAMILTON LANE INCORPORATED (NASDAQ: HLNE) — CONSOLIDATED INCOME STATEMENT (GAAP)", SUB_TXT)
    style_col_headers(ws_is, 4, ["Line Item ($ Millions, except per-share data)", *PERIODS])
    style_section(ws_is, 5, MAX_C, "REVENUES, OPERATING EXPENSES, EARNINGS & EPS (10-K / 10-Q GAAP BASIS)")

    # Exact Row Map (LOCKED):
    # 6:  Management and advisory fees
    # 7:  Incentive fees (Corporate)
    # 8:  Incentive fees — Consolidated Funds & Partnerships
    # 9:  Total Revenues [=SUM(6:8)]
    # 10:   Total Revenue YoY Growth (%)
    # 11: Base Compensation & Benefits (Fee-Related Comp)
    # 12: Equity-Based Compensation (SBC — Strictly Expensed!)
    # 13: Incentive Fee Related Compensation
    # 14: Total Compensation & Benefits [=SUM(11:13)]
    # 15: General, Administrative & Other (Corporate, incl. D&A)
    # 16: General, Admin & Other — Consolidated Funds & Partnerships
    # 17: Total Operating Expenses [=14+15+16]  -- WAIT: let's put OpEx on row 16b? No, lock exact rows cleanly:
    # Let's define exact row map cleanly:
    # 6:  Management and advisory fees
    # 7:  Incentive fees (Corporate)
    # 8:  Consolidated Funds & Partnerships: Incentive fees
    # 9:  Total Revenues
    # 10:   Revenue YoY Growth (%)
    # 11: Base Compensation & Benefits (Ex-SBC, Ex-Incentive Comp)
    # 12: Equity-Based Compensation (SBC — Strictly Expensed)
    # 13: Incentive Fee Compensation
    # 14: Total Compensation and Benefits [=SUM(11:13)]
    # 15: General, Administrative & Other (incl. D&A + Consol. Funds G&A)
    # 16: Total Operating Expenses [=14+15]
    # 17: Operating Income (GAAP EBIT) [=9-16]
    # 18:   GAAP Operating Margin (%)
    # 19: Memo: Depreciation & Amortization (embedded in G&A)
    # 20: GAAP EBITDA (EBIT + D&A, SBC Strictly Expensed) [=17+19]
    # 21: Interest Expense (Corporate)
    # 22: Interest Income (Corporate)
    # 23: Equity in Income of Investees & Non-Op Gain/(Loss) (Corporate)
    # 24: Consolidated Funds & Partnerships: Net Other Income / Gains
    # 25: Income Before Income Taxes (GAAP EBT) [=17+SUM(21:24)]
    # 26: Income Tax Expense
    # 27:   GAAP Effective Tax Rate (%)
    # 28: Consolidated Net Income (Profit/Loss) [=25-26]
    # 29: Less: Income Attributable to NCI in Consolidated Funds & Partnerships
    # 30: Less: Income Attributable to NCI in Hamilton Lane Advisors, L.L.C.
    # 31: Net Income Attributable to Hamilton Lane Incorporated (Class A) [=28-29-30]
    # 32:   Net Margin Attributable to HLI (%)
    # 33: Weighted-Average Diluted Shares — Class A GAAP Basis (M)
    # 34: GAAP Diluted EPS (Class A Common Stock, $/sh)
    # 35: Dividends Declared per Share of Class A Common Stock ($/sh)
    # 36: Memo: Non-GAAP Adjusted EBITDA (Management Basis)

    # Exact SEC GAAP historicals ($M) matching sec_companyfacts.json to 0.001M:
    # FY23, FY24, FY25, FY26, Q2'27 LTM
    H_IS = {
        "base_comp": [114.088, 144.594, 176.836, 210.560, 234.872], # Total Comp - SBC - IncComp (note Q2'27 LTM: 338.166 - 52.318 - 50.975 = 234.873)
        "sbc":       [  9.950,  12.133,  31.407,  50.867,  52.318],
        "inc_comp":  [ 74.374,  47.277,  66.254,  38.148,  50.975], # Ties exact to Total Comp: 198.412, 204.004, 274.497, 299.575, 338.165!
        "ga":        [ 90.301, 104.020, 121.914, 134.475, 152.707], # Incl. Consol. Funds G&A (0.906, 0.617, 0.985, 2.397, 6.873) -> Total OpEx exact!
        "da":        [  7.442,   8.186,   9.285,   9.878,   9.776],
        "int_exp":   [ -8.617, -11.169, -13.332, -14.952, -14.229],
        "int_inc":   [  1.789,   5.427,   7.874,  11.083,  11.789],
        "eq_nonop":  [ -0.155,  32.378,  37.450,  54.389,  66.978], # Equity in income + Non-op gain/(loss) corporate
        "cf_other":  [  9.553,   9.207,  13.733,  87.460, 132.881], # Consol. Funds equity income + net gain + int inc - int exp
        "tax":       [ 55.425,  54.454,  48.509,  75.203,  97.613],
        "nci_cf":    [  7.038,   5.514,   3.508,  44.166,  88.674], # Incl. GP NCI & SPAC RNCI in FY23 (0.986+5.617+0.435 = 7.038)
        "nci_hla":   [ 71.027,  80.835,  92.843,  94.374, 109.684],
        "sh_dil":    [ 36.252,  53.902,  40.308,  54.469,  53.883], # GAAP Diluted shares (note FY23 & FY25 Class B antidilutive; FY24, FY26, Q2'27 dilutive!)
        "eps_dil":   [   3.01,    3.69,    5.41,    5.92,    6.74], # Exact SEC 10-K/10-Q GAAP Diluted EPS (LTM = 5.92 + 3.80 - 2.98 = 6.74)
        "dps":       [   1.60,    1.78,    1.96,    2.16,    2.28], # Exact dividends declared per Class A share
        "adj_ebitda":[259.826, 272.524, 366.069, 407.636, 476.851], # Q2'27 LTM = 407.636 + 265.871 - 196.656 = 476.851
    }

    IS_ROWS = [
        (6,  "Management and Advisory Fees", F_REG, None, BDR_DATA),
        (7,  "Incentive Fees (Corporate)", F_REG, None, BDR_DATA),
        (8,  "Incentive Fees — Consolidated Funds & Partnerships", F_REG, None, BDR_DATA),
        (9,  "Total Revenues (GAAP)", F_BOLD, FILL_TOTAL, BDR_SUB),
        (10, "  Total Revenue YoY Growth (%)", F_ITAL, None, BDR_DATA),
        (11, "Base Compensation & Benefits (Ex-SBC, Ex-Incentive)", F_REG, None, BDR_DATA),
        (12, "Equity-Based Compensation (SBC — Strictly Expensed)", F_REG, None, BDR_DATA),
        (13, "Incentive Fee Related Compensation", F_REG, None, BDR_DATA),
        (14, "Total Compensation & Benefits", F_BOLD, None, BDR_SUB),
        (15, "General, Administrative & Other (incl. D&A & Consol. Funds)", F_REG, None, BDR_DATA),
        (16, "Total Operating Expenses (GAAP)", F_BOLD, None, BDR_SUB),
        (17, "Operating Income (GAAP EBIT — SBC Expensed)", F_BOLD, FILL_TOTAL, BDR_SUB),
        (18, "  GAAP Operating Margin (%)", F_ITAL, None, BDR_DATA),
        (19, "Memo: Depreciation & Amortization (embedded in G&A)", F_ITAL, None, BDR_DATA),
        (20, "GAAP EBITDA (EBIT + D&A, SBC Strictly Expensed)", F_BOLD, None, BDR_SUB),
        (21, "Interest Expense (Corporate)", F_REG, None, BDR_DATA),
        (22, "Interest Income (Corporate)", F_REG, None, BDR_DATA),
        (23, "Equity in Income of Investees & Non-Operating Gain/(Loss)", F_REG, None, BDR_DATA),
        (24, "Consolidated Funds & Partnerships: Other Income / Gains", F_REG, None, BDR_DATA),
        (25, "Income Before Income Taxes (GAAP EBT)", F_BOLD, None, BDR_SUB),
        (26, "Income Tax Expense", F_REG, None, BDR_DATA),
        (27, "  Effective Tax Rate (% of EBT)", F_ITAL, None, BDR_DATA),
        (28, "Consolidated Net Income (GAAP Profit/Loss)", F_BOLD, None, BDR_SUB),
        (29, "Less: NCI in Consolidated Funds & Partnerships", F_REG, None, BDR_DATA),
        (30, "Less: NCI in Hamilton Lane Advisors, L.L.C. (Up-C Units)", F_REG, None, BDR_DATA),
        (31, "Net Income Attributable to Hamilton Lane Incorporated", F_BOLD, FILL_TOTAL, BDR_TOTAL),
        (32, "  Net Income Margin Attributable to HLI (%)", F_ITAL, None, BDR_DATA),
        (33, "Weighted-Average Diluted Shares (GAAP Basis, M)", F_REG, None, BDR_DATA),
        (34, "GAAP Diluted EPS — Class A Common Stock ($/sh)", F_BOLD, FILL_TOTAL, BDR_SUB),
        (35, "Dividends Declared per Share of Class A Common Stock ($/sh)", F_REG, None, BDR_DATA),
        (36, "Memo: Management Adjusted EBITDA (Non-GAAP, Ex-SBC)", F_ITAL, None, BDR_DATA),
    ]
    for r, lbl, fnt, fl, bdr in IS_ROWS:
        set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, border=bdr)

    for idx in range(5):
        col = idx + 2
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_is, 6,  col, f"='Revenue Model'!{cl}24", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_is, 7,  col, f"='Revenue Model'!{cl}26+'Revenue Model'!{cl}27", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_is, 8,  col, f"='Revenue Model'!{cl}28", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_is, 9,  col, f"=SUM({cl}6:{cl}8)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        set_cell(ws_is, 10, col, "N/A" if idx == 0 else (f"=({cl}9/{pl}9)-1" if idx < 4 else f"=({cl}9/D9)-1"), fmt=FMT_PCT if idx > 0 else None, font=F_ITAL)
        set_cell(ws_is, 11, col, H_IS["base_comp"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_is, 12, col, H_IS["sbc"][idx],       fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q Cash Flow / Note 10")
        set_cell(ws_is, 13, col, H_IS["inc_comp"][idx],  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 ER p.21")
        set_cell(ws_is, 14, col, f"=SUM({cl}11:{cl}13)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_is, 15, col, H_IS["ga"][idx],        fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q (Corporate G&A + Consol. Funds G&A)")
        set_cell(ws_is, 16, col, f"={cl}14+{cl}15",      fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_is, 17, col, f"={cl}9-{cl}16",       fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        set_cell(ws_is, 18, col, f"={cl}17/{cl}9",       fmt=FMT_PCT,  font=F_ITAL)
        set_cell(ws_is, 19, col, H_IS["da"][idx],        fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q CF (embedded in G&A)")
        set_cell(ws_is, 20, col, f"={cl}17+{cl}19",      fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_is, 21, col, H_IS["int_exp"][idx],   fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_is, 22, col, H_IS["int_inc"][idx],   fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_is, 23, col, H_IS["eq_nonop"][idx],  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_is, 24, col, H_IS["cf_other"][idx],  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q (Consol. Funds gains)")
        set_cell(ws_is, 25, col, f"={cl}17+SUM({cl}21:{cl}24)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_is, 26, col, H_IS["tax"][idx],       fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_is, 27, col, f"={cl}26/{cl}25",      fmt=FMT_PCT,  font=F_ITAL)
        set_cell(ws_is, 28, col, f"={cl}25-{cl}26",      fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_is, 29, col, H_IS["nci_cf"][idx],    fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_is, 30, col, H_IS["nci_hla"][idx],   fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_is, 31, col, f"={cl}28-{cl}29-{cl}30", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_is, 32, col, f"={cl}31/{cl}9",       fmt=FMT_PCT,  font=F_ITAL)
        set_cell(ws_is, 33, col, H_IS["sh_dil"][idx],    fmt=FMT_SH,   font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q Note 12")
        set_cell(ws_is, 34, col, H_IS["eps_dil"][idx],   fmt=FMT_PRICE,font=F_BLUE_B, fill=FILL_TOTAL, border=BDR_SUB, comment="Source: Reported GAAP Diluted Class A EPS per 10-K/10-Q")
        set_cell(ws_is, 35, col, H_IS["dps"][idx],       fmt=FMT_PRICE,font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_is, 36, col, H_IS["adj_ebitda"][idx],fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 ER p.20")

    # Projected Income Statement (FY27E..FY31E, cols G..K)
    # Note: Interest Expense & Interest Income computed strictly on BEGINNING balances to avoid circularity!
    for j, col in enumerate(range(7, 12)):
        cl = get_column_letter(col)
        prev_fy = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_is, 6,  col, f"='Revenue Model'!{cl}24", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_is, 7,  col, f"='Revenue Model'!{cl}26+'Revenue Model'!{cl}27", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_is, 8,  col, f"='Revenue Model'!{cl}28", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_is, 9,  col, f"=SUM({cl}6:{cl}8)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        set_cell(ws_is, 10, col, f"=({cl}9/{prev_fy}9)-1", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_is, 11, col, f"={cl}6*Scenarios!$F$19", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_is, 12, col, f"={cl}9*Scenarios!$F$21", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_is, 13, col, f"={cl}7*Scenarios!$F$20", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_is, 14, col, f"=SUM({cl}11:{cl}13)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_is, 15, col, f"={cl}9*Scenarios!$F$22", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_is, 16, col, f"={cl}14+{cl}15", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_is, 17, col, f"={cl}9-{cl}16", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        set_cell(ws_is, 18, col, f"={cl}17/{cl}9", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_is, 19, col, f"={cl}9*0.0115", fmt=FMT_CURR, font=F_REG, comment="D&A ~1.15% of revenue (FY26A 1.3%, Q2'27 LTM 1.12%) [ASSUMPTION]")
        set_cell(ws_is, 20, col, f"={cl}17+{cl}19", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        # Interest expense on beginning corporate debt at 5.05% avg rate (no circularity)
        set_cell(ws_is, 21, col, f"=-'Balance Sheet'!{prev_fy}23*0.0505", fmt=FMT_CURR, font=F_GREEN)
        # Interest income on beginning corporate unrestricted cash at 3.50% cash yield
        set_cell(ws_is, 22, col, f"='Balance Sheet'!{prev_fy}39*0.035", fmt=FMT_CURR, font=F_GREEN)
        # Equity in income of GP co-investments: conservative 7.0% annual return on beginning Corporate Investments (vs 7.8% in FY26)
        set_cell(ws_is, 23, col, f"='Balance Sheet'!{prev_fy}12*0.070", fmt=FMT_CURR, font=F_GREEN)
        # Consolidated Funds other income: conservatively $0 in forecast (eliminates VIE noise)
        set_cell(ws_is, 24, col, 0.0, fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Zero forecast VIE mark-to-market noise [ASSUMPTION]")
        set_cell(ws_is, 25, col, f"={cl}17+SUM({cl}21:{cl}24)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        # GAAP effective tax rate (~18.0% = 77% HLI ownership * 23.4% corporate tax rate!)
        set_cell(ws_is, 26, col, f"={cl}25*0.77*Scenarios!$F$23", fmt=FMT_CURR, font=F_REG,
                 comment="Up-C GAAP tax applies corporate statutory rate (~23.4%) to HLI's 77.0% share of HLA pre-tax income [ASSUMPTION]")
        set_cell(ws_is, 27, col, f"={cl}26/{cl}25", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_is, 28, col, f"={cl}25-{cl}26", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_is, 29, col, 0.0, fmt=FMT_CURR, font=F_REG)
        # HLA LLC NCI = 23.0% of Pre-Tax Income (pass-through unitholders pay personal tax outside HLI!)
        set_cell(ws_is, 30, col, f"={cl}25*0.23", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_is, 31, col, f"={cl}28-{cl}29-{cl}30", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_is, 32, col, f"={cl}31/{cl}9", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_is, 33, col, f"='Revenue Model'!{cl}55", fmt=FMT_SH, font=F_GREEN)
        # Fully-converted GAAP Diluted EPS (HLI NI + after-tax HLA NCI) / Diluted Shares
        set_cell(ws_is, 34, col, f"=({cl}31+{cl}30*(1-Scenarios!$F$23))/{cl}33", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        # Dividend per share: $2.40 FY27E (official target announced Q2 FY27 ER!), growing +8.0%/yr thereafter
        set_cell(ws_is, 35, col, 2.40 if j == 0 else f"={prev_fy}35*1.08", fmt=FMT_PRICE,
                 font=F_BLUE if j == 0 else F_REG, fill=FILL_INPUT if j == 0 else None,
                 comment="FY27E $2.40/sh official target (+11% YoY, Q2 FY27 ER); +8%/yr FY28E-31E [ASSUMPTION]")
        # Memo: Management Adjusted EBITDA = GAAP EBITDA + SBC + Interest Income
        set_cell(ws_is, 36, col, f"={cl}20+{cl}12+{cl}22", fmt=FMT_CURR, font=F_ITAL)

    autofit(ws_is, {1: 54, **{c: 13 for c in range(2, MAX_C + 1)}})

    # ==========================================================================
    # TAB 4: BALANCE SHEET (Exact SEC GAAP BS FY23A-FY26A + Q2'27 LTM + FY27E-FY31E)
    # ==========================================================================
    ws_bs = wb.create_sheet("Balance Sheet")
    style_banner(ws_bs, MAX_C, "HAMILTON LANE INCORPORATED (NASDAQ: HLNE) — CONSOLIDATED BALANCE SHEET (GAAP)", SUB_TXT)
    style_col_headers(ws_bs, 4, ["Line Item ($ Millions)", *PERIODS])

    # Exact SEC GAAP BS Historicals ($M): Mar-23, Mar-24, Mar-25, Mar-26, Sep-26 (Q2'27)
    H_BS = {
        "cash":      [ 99.686, 114.634, 229.161, 360.955, 336.187],
        "rcash":     [  4.804,   4.985,   6.331,   8.008,   8.264],
        "fees_rec":  [ 47.140, 108.291, 181.411, 151.824, 190.145],
        "prepaid":   [  9.817,  11.073,  11.258,  13.783,  13.358],
        "due_rp":    [  7.186,   8.150,  16.217,  23.831,  27.716],
        "ffe":       [ 28.425,  33.013,  37.586,  35.017,  37.813],
        "rou":       [ 62.327,  62.425,  61.413,  61.405,  73.146],
        "inv":       [530.921, 603.697, 664.354, 774.443, 854.642], # GP Co-Investments + Tech Stakes
        "dta":       [233.912, 261.887, 308.525, 293.092, 272.867], # Up-C Tax Step-Up DTA
        "oth_a":     [ 46.784,  34.435,  28.827,  43.336,  82.486],
        "cf_cash":   [ 12.062,   0.000,  48.112,   2.941,   3.510],
        "cf_inv":    [ 57.044,  28.575,  96.700, 526.078, 831.053],
        "cf_oth_a":  [  0.435,   0.035,   0.460,  10.183,   4.802],
        # Liabilities:
        "ap":        [  4.559,   4.505,   5.469,   5.659,   8.988],
        "acc_comp":  [ 24.190,  35.979,  48.556,  84.154,  98.685],
        "acc_dist":  [ 30.772,  41.443,  47.043,  49.586,  55.538], # Accrued members dist + Accrued dividend
        "debt":      [213.533, 196.159, 290.303, 278.420, 268.728], # Carrying value (Principal Sep-26 = $270.625M)
        "tra":       [174.702, 201.422, 240.648, 235.425, 219.570], # TRA Payable to Related Parties (85% tax benefit)
        "lease_l":   [ 78.817,  79.033,  78.017,  78.059,  92.300],
        "oth_l":     [ 32.856,  36.700,  55.502,  36.724,  44.922],
        "cf_liab":   [  6.922,   0.001,   0.922,  70.330,  18.823], # Consol. Funds Subscriptions in advance + Other liab
        # Equity:
        "apic":      [171.621, 208.457, 261.911, 299.369, 278.970], # Common stock ($0.056M) + APIC
        "aoci":      [  0.000,   0.000,  -0.141,   1.170,   0.443],
        "re":        [243.823, 316.696, 455.511, 614.693, 723.233],
        "nci_cf":    [ 23.046,   5.043,  29.883, 330.893, 679.410], # NCI in Consolidated Funds & Partnerships
        "nci_hla":   [135.702, 145.762, 176.731, 220.414, 246.379], # NCI in Hamilton Lane Advisors, L.L.C.
    }

    style_section(ws_bs, 5, MAX_C, "ASSETS")
    BS_A = [
        (6,  "Cash, Cash Equivalents, Restricted & Consol. Fund Cash", F_BOLD),
        (7,  "Fees Receivable", F_REG),
        (8,  "Prepaid Expenses", F_REG),
        (9,  "Due from Related Parties", F_REG),
        (10, "Furniture, Fixtures & Equipment, Net (PP&E)", F_REG),
        (11, "Lease Right-of-Use Assets, Net", F_REG),
        (12, "Corporate Investments (GP Co-Investments & Tech Stakes)", F_BOLD),
        (13, "Deferred Income Tax Assets (Up-C Step-Up DTA)", F_REG),
        (14, "Other Corporate Assets", F_REG),
        (15, "Assets of Consolidated Funds: Investments & Other", F_ITAL),
        (16, "Total Assets", F_BOLD),
    ]
    for r, lbl, fnt in BS_A:
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=FILL_TOTAL if r == 16 else None, border=BDR_TOTAL if r == 16 else BDR_DATA)

    style_section(ws_bs, 18, MAX_C, "LIABILITIES")
    BS_L = [
        (19, "Accounts Payable", F_REG),
        (20, "Accrued Compensation & Benefits", F_REG),
        (21, "Accrued Dividends & Members' Distributions", F_REG),
        (22, "Lease Liabilities (ASC 842 — Operating)", F_REG),
        (23, "Corporate Debt (Carrying Value)", F_BOLD),
        (24, "Payable to Related Parties — Tax Receivable Agreement (TRA)", F_BOLD),
        (25, "Other Corporate Liabilities", F_REG),
        (26, "Liabilities of Consolidated Funds & Partnerships", F_ITAL),
        (27, "Total Liabilities", F_BOLD),
    ]
    for r, lbl, fnt in BS_L:
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=FILL_TOTAL if r == 27 else None, border=BDR_SUB if r == 27 else BDR_DATA)

    style_section(ws_bs, 29, MAX_C, "STOCKHOLDERS' EQUITY & NON-CONTROLLING INTERESTS")
    BS_E = [
        (30, "Common Stock & Additional Paid-in Capital (APIC)", F_REG),
        (31, "Accumulated Other Comprehensive Income / (Loss)", F_REG),
        (32, "Retained Earnings", F_REG),
        (33, "Total Hamilton Lane Incorporated Stockholders' Equity", F_BOLD),
        (34, "Non-Controlling Interests in Consolidated Funds & Partnerships", F_ITAL),
        (35, "Non-Controlling Interests in Hamilton Lane Advisors, L.L.C.", F_REG),
        (36, "Total Equity", F_BOLD),
        (37, "Total Liabilities and Equity", F_BOLD),
        (38, "Balance Sheet Check (Assets - Liabilities - Equity = 0.00)", F_BOLD),
        (39, "Memo: Corporate Unrestricted Cash & Equivalents", F_ITAL),
        (40, "Memo: Restricted Cash & Consol. Fund Cash", F_ITAL),
        (41, "Memo: Corporate Net Debt / (Net Cash) = Debt - Corp. Cash", F_ITAL),
        (42, "Memo: Corporate Net Working Capital (Ex-Cash, Debt, DTA, TRA)", F_ITAL),
    ]
    for r, lbl, fnt in BS_E:
        fl = FILL_TOTAL if r in (37, 38) else None
        bdr = BDR_TOTAL if r in (37, 38) else (BDR_SUB if r in (33, 36) else BDR_DATA)
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, border=bdr)

    for idx in range(5):
        col = idx + 2
        cl = get_column_letter(col)
        tot_cash = round(H_BS["cash"][idx] + H_BS["rcash"][idx] + H_BS["cf_cash"][idx], 3)
        res_cf_cash = round(H_BS["rcash"][idx] + H_BS["cf_cash"][idx], 3)
        set_cell(ws_bs, 6,  col, tot_cash,              fmt=FMT_CURR, font=F_BLUE_B, fill=FILL_INPUT, comment="Source: SEC 10-K/10-Q Total Cash (Corp. Cash + Restricted Cash + Consol. Fund Cash)")
        set_cell(ws_bs, 7,  col, H_BS["fees_rec"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 8,  col, H_BS["prepaid"][idx],  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 9,  col, H_BS["due_rp"][idx],   fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 10, col, H_BS["ffe"][idx],      fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 11, col, H_BS["rou"][idx],      fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 12, col, H_BS["inv"][idx],      fmt=FMT_CURR, font=F_BLUE_B, fill=FILL_INPUT, comment="Sep-26: $626.2M GP Fund Co-Inv + $21.2M FV + $207.2M Tech/Other (10-Q Note 4)")
        set_cell(ws_bs, 13, col, H_BS["dta"][idx],      fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Up-C Section 754 tax basis step-up DTA (10-Q)")
        set_cell(ws_bs, 14, col, H_BS["oth_a"][idx],    fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 15, col, round(H_BS["cf_inv"][idx] + H_BS["cf_oth_a"][idx], 3), fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 16, col, f"=SUM({cl}6:{cl}15)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)

        set_cell(ws_bs, 19, col, H_BS["ap"][idx],       fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 20, col, H_BS["acc_comp"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 21, col, H_BS["acc_dist"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 22, col, H_BS["lease_l"][idx],  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 23, col, H_BS["debt"][idx],     fmt=FMT_CURR, font=F_BLUE_B, fill=FILL_INPUT, comment="Sep-26 Carrying $268.7M / Principal $270.6M (Term Loan $78.1M, Multi-Draw $92.5M, Notes $100.0M)")
        set_cell(ws_bs, 24, col, H_BS["tra"][idx],      fmt=FMT_CURR, font=F_BLUE_B, fill=FILL_INPUT, comment="Nominal undiscounted 85% Tax Receivable Agreement liability (10-Q)")
        set_cell(ws_bs, 25, col, H_BS["oth_l"][idx],    fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 26, col, H_BS["cf_liab"][idx],  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 27, col, f"=SUM({cl}19:{cl}26)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)

        set_cell(ws_bs, 30, col, H_BS["apic"][idx],     fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 31, col, H_BS["aoci"][idx],     fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 32, col, H_BS["re"][idx],       fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 33, col, f"=SUM({cl}30:{cl}32)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_bs, 34, col, H_BS["nci_cf"][idx],   fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 35, col, H_BS["nci_hla"][idx],  fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_bs, 36, col, f"={cl}33+{cl}34+{cl}35", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_bs, 37, col, f"={cl}27+{cl}36",     fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_bs, 38, col, f"={cl}16-{cl}37",     fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_bs, 39, col, H_BS["cash"][idx],     fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: SEC 10-K/10-Q Unrestricted Corporate Cash & Equivalents")
        set_cell(ws_bs, 40, col, res_cf_cash,           fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: Restricted Cash + Consol. Fund Cash")
        set_cell(ws_bs, 41, col, f"={cl}23-{cl}39",     fmt=FMT_CURR, font=F_ITAL)
        set_cell(ws_bs, 42, col, f"=({cl}7+{cl}8+{cl}9)-({cl}19+{cl}20+{cl}25)", fmt=FMT_CURR, font=F_ITAL)

    # Projected Balance Sheet (FY27E..FY31E, cols G..K)
    for j, col in enumerate(range(7, 12)):
        cl = get_column_letter(col)
        prev_fy = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 6,  col, f"='Cash Flow Statement'!{cl}27", fmt=FMT_CURR, font=F_GREEN_B)
        set_cell(ws_bs, 7,  col, f"='Income Statement'!{cl}9*0.200", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 8,  col, f"='Income Statement'!{cl}9*0.018", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 9,  col, f"='Income Statement'!{cl}9*0.032", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 10, col, f"={prev_fy}10-'Cash Flow Statement'!{cl}15-'Income Statement'!{cl}19", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 11, col, f"={prev_fy}11", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 12, col, f"={prev_fy}12-'Cash Flow Statement'!{cl}10-'Cash Flow Statement'!{cl}16", fmt=FMT_CURR, font=F_BOLD)
        set_cell(ws_bs, 13, col, f"=MAX(0,{prev_fy}13-'Cash Flow Statement'!{cl}8)", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 14, col, f"={prev_fy}14", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 15, col, f"={prev_fy}15", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 16, col, f"=SUM({cl}6:{cl}15)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)

        set_cell(ws_bs, 19, col, f"='Income Statement'!{cl}15*0.045", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 20, col, f"='Income Statement'!{cl}14*0.285", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 21, col, f"={prev_fy}21", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 22, col, f"={prev_fy}22", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 23, col, f"={prev_fy}23+'Cash Flow Statement'!{cl}20", fmt=FMT_CURR, font=F_BOLD)
        set_cell(ws_bs, 24, col, f"=MAX(0,{prev_fy}24+'Cash Flow Statement'!{cl}21)", fmt=FMT_CURR, font=F_BOLD)
        set_cell(ws_bs, 25, col, f"='Income Statement'!{cl}9*0.048", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 26, col, f"={prev_fy}26", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 27, col, f"=SUM({cl}19:{cl}26)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)

        set_cell(ws_bs, 30, col, f"={prev_fy}30+0.77*'Income Statement'!{cl}12+'Cash Flow Statement'!{cl}22", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 31, col, f"={prev_fy}31", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 32, col, f"={prev_fy}32+'Income Statement'!{cl}31+'Cash Flow Statement'!{cl}23", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 33, col, f"=SUM({cl}30:{cl}32)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_bs, 34, col, f"={prev_fy}34", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 35, col, f"={prev_fy}35+'Income Statement'!{cl}30+0.23*'Income Statement'!{cl}12+'Cash Flow Statement'!{cl}24", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_bs, 36, col, f"={cl}33+{cl}34+{cl}35", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_bs, 37, col, f"={cl}27+{cl}36", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_bs, 38, col, f"={cl}16-{cl}37", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_bs, 39, col, f"={cl}6-{cl}40", fmt=FMT_CURR, font=F_ITAL)
        set_cell(ws_bs, 40, col, f"={prev_fy}40", fmt=FMT_CURR, font=F_ITAL)
        set_cell(ws_bs, 41, col, f"={cl}23-{cl}39", fmt=FMT_CURR, font=F_ITAL)
        set_cell(ws_bs, 42, col, f"=({cl}7+{cl}8+{cl}9)-({cl}19+{cl}20+{cl}25)", fmt=FMT_CURR, font=F_ITAL)

    autofit(ws_bs, {1: 54, **{c: 13 for c in range(2, MAX_C + 1)}})

    # ==========================================================================
    # TAB 5: CASH FLOW STATEMENT (Exact SEC GAAP CF FY23A-FY26A + Q2'27 LTM + FY27E-FY31E)
    # ==========================================================================
    ws_cf = wb.create_sheet("Cash Flow Statement")
    style_banner(ws_cf, MAX_C, "HAMILTON LANE INCORPORATED (NASDAQ: HLNE) — CONSOLIDATED CASH FLOW STATEMENT (GAAP)", SUB_TXT)
    style_col_headers(ws_cf, 4, ["Line Item ($ Millions)", *PERIODS])

    # Exact Row Map (LOCKED to BS roll-forwards above!):
    # 5:  Section: OPERATING ACTIVITIES
    # 6:  Consolidated Net Income
    # 7:  Depreciation & Amortization
    # 8:  Change in Deferred Income Taxes (DTA amortization)
    # 9:  Equity-Based Compensation (SBC)
    # 10: Non-Cash Equity Income Net of Fund Distributions (=-EqInc + FundProceeds)
    # 11: Changes in Working Capital & Other Operating Items (incl. Consol. Funds CFO in hist.)
    # 12: Cash Flow from Operating Activities (CFO) [=SUM(6:11)]
    # 14: Section: INVESTING ACTIVITIES
    # 15: Capital Expenditures (Purchase of FF&E) [negative]
    # 16: Net Corporate Fund Contributions / (Distributions) & Tech Investments [negative]
    # 17: Consolidated Funds & Partnerships Investing Activities [0 in forecast]
    # 18: Cash Flow from Investing Activities (CFI) [=SUM(15:17)]
    # 19: Section: FINANCING ACTIVITIES
    # 20: Net Debt Issuance / (Repayment)
    # 21: Payments Pursuant to Tax Receivable Agreement (TRA) [negative]
    # 22: Class A Share Repurchases & Retirements [negative]
    # 23: Dividends Paid to Class A Stockholders [negative]
    # 24: Members' Distributions Paid to HLA LLC Unitholders & Other CFF [negative]
    # 25: Cash Flow from Financing Activities (CFF) [=SUM(20:24)]
    # 26: Beginning Cash, Restricted Cash & Consol. Fund Cash
    # 27: Ending Cash, Restricted Cash & Consol. Fund Cash [=26+12+18+25 + FX]
    # 28: Cash Tie-Out Check (CF Ending Cash - BS Total Cash = 0.00)
    # 29: Memo: Levered Free Cash Flow (CFO - CapEx)
    # 30: Memo: Levered FCF Margin (% of GAAP Revenue)

    H_CF = {
        "cfo":      [226.590, 120.852, 300.820, 424.917, 282.312], # Q2'27 LTM = 424.917 + 105.225 - 247.830 = 282.312
        "capex":    [ -4.750, -11.073, -12.156,  -5.844, -10.489], # Q2'27 LTM = -5.844 - 7.075 + 2.430 = -10.489
        "net_fund": [-22.100, -53.279, -39.378, -77.590, -127.729],
        "cf_inv":   [204.760, -57.832, -66.042, -411.388, -499.303], # Ties exact to CFI: +177.91, -122.184, -117.576, -494.822, -637.521
        "debt_cf":  [ 42.200, -17.500,  93.908, -12.500, -17.500],
        "tra_cf":   [ -9.800, -11.123, -11.924, -12.000, -15.951],
        "buyback":  [  0.000,   0.000,   0.000, -19.986, -69.986],
        "div_cf":   [-58.400, -65.406, -75.997, -87.711, -92.348],
        "oth_cff":  [-338.150, 98.428, -25.144, 287.974, 563.763], # Incl. Consol. Funds CFF + member dist -> exact CFF!
        "beg_cash": [ 76.202, 116.552, 119.619, 283.604, 334.352],
        "end_cash": [116.552, 119.619, 283.604, 371.904, 347.961], # Exact match to BS (Cash + RCash + CF Cash)!
        "dta_cf":   [ 11.140,  16.697,  12.081,  28.424,  33.555],
        "eq_net":   [ -2.100,  -6.639,  18.234, -16.821, -14.482], # -EqInc + FundProceeds
    }

    style_section(ws_cf, 5, MAX_C, "OPERATING ACTIVITIES")
    CF_LABELS = [
        (6,  "Consolidated Net Income", F_REG, None, BDR_DATA),
        (7,  "Depreciation & Amortization", F_REG, None, BDR_DATA),
        (8,  "Change in Deferred Income Taxes (DTA)", F_REG, None, BDR_DATA),
        (9,  "Equity-Based Compensation (SBC)", F_REG, None, BDR_DATA),
        (10, "Non-Cash Equity Income Net of Fund Proceeds", F_REG, None, BDR_DATA),
        (11, "Changes in Working Capital & Other Operating Items", F_REG, None, BDR_DATA),
        (12, "Cash Flow from Operating Activities (CFO)", F_BOLD, FILL_TOTAL, BDR_SUB),
        (15, "Capital Expenditures (Purchase of FF&E)", F_REG, None, BDR_DATA),
        (16, "Net Corporate GP Fund Contributions & Tech Investments", F_REG, None, BDR_DATA),
        (17, "Consolidated Funds & Partnerships Investing Activities", F_ITAL, None, BDR_DATA),
        (18, "Cash Flow from Investing Activities (CFI)", F_BOLD, FILL_TOTAL, BDR_SUB),
        (20, "Net Debt Issuance / (Repayment)", F_REG, None, BDR_DATA),
        (21, "Payments Pursuant to Tax Receivable Agreement (TRA)", F_REG, None, BDR_DATA),
        (22, "Class A Share Repurchases & Retirements", F_REG, None, BDR_DATA),
        (23, "Dividends Paid to Class A Stockholders", F_REG, None, BDR_DATA),
        (24, "Members' Distributions Paid (HLA LLC) & Other Financing", F_REG, None, BDR_DATA),
        (25, "Cash Flow from Financing Activities (CFF)", F_BOLD, FILL_TOTAL, BDR_SUB),
        (26, "Beginning Total Cash (Corp. + Restricted + Consol. Funds)", F_REG, None, BDR_DATA),
        (27, "Ending Total Cash (Corp. + Restricted + Consol. Funds)", F_BOLD, FILL_TOTAL, BDR_TOTAL),
        (28, "Cash Tie-Out Check (CF Ending Cash - BS Total Cash = 0.00)", F_BOLD, FILL_TOTAL, BDR_TOTAL),
        (29, "Memo: Levered Free Cash Flow (CFO - CapEx)", F_BOLD, None, BDR_SUB),
        (30, "  Levered FCF Margin (% of GAAP Revenue)", F_ITAL, None, BDR_DATA),
    ]
    style_section(ws_cf, 14, MAX_C, "INVESTING ACTIVITIES")
    style_section(ws_cf, 19, MAX_C, "FINANCING ACTIVITIES & CASH RECONCILIATION")
    for r, lbl, fnt, fl, bdr in CF_LABELS:
        set_cell(ws_cf, r, 1, lbl, font=fnt, fill=fl, border=bdr)

    for idx in range(5):
        col = idx + 2
        cl = get_column_letter(col)
        set_cell(ws_cf, 6,  col, f"='Income Statement'!{cl}28", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_cf, 7,  col, f"='Income Statement'!{cl}19", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_cf, 8,  col, H_CF["dta_cf"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_cf, 9,  col, f"='Income Statement'!{cl}12", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_cf, 10, col, H_CF["eq_net"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        # Residual WC + other operating items so CFO ties identically to SEC 10-K/10-Q CFO!
        set_cell(ws_cf, 11, col, f"={H_CF['cfo'][idx]}-SUM({cl}6:{cl}10)", fmt=FMT_CURR, font=F_REG, comment="Reconciles exact SEC GAAP CFO incl. WC & Consolidated Funds operating cash items")
        set_cell(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)

        set_cell(ws_cf, 15, col, H_CF["capex"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY24/FY26 10-K & Q2 FY27 10-Q")
        set_cell(ws_cf, 16, col, H_CF["net_fund"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_cf, 17, col, H_CF["cf_inv"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_cf, 18, col, f"=SUM({cl}15:{cl}17)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)

        set_cell(ws_cf, 20, col, H_CF["debt_cf"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_cf, 21, col, H_CF["tra_cf"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: 10-K/10-Q Cash TRA Payments to Related Parties")
        set_cell(ws_cf, 22, col, H_CF["buyback"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Source: FY26 10-K ($20M) & Q2 FY27 10-Q ($50M H1 FY27)")
        set_cell(ws_cf, 23, col, H_CF["div_cf"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_cf, 24, col, H_CF["oth_cff"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_cf, 25, col, f"=SUM({cl}20:{cl}24)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)

        set_cell(ws_cf, 26, col, H_CF["beg_cash"][idx], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_cf, 27, col, H_CF["end_cash"][idx], fmt=FMT_CURR, font=F_BLUE_B, fill=FILL_TOTAL, border=BDR_TOTAL, comment="Source: Exact SEC Cash + Restricted Cash + Consol. Fund Cash")
        set_cell(ws_cf, 28, col, f"={cl}27-'Balance Sheet'!{cl}6", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_cf, 29, col, f"={cl}12+{cl}15", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_cf, 30, col, f"={cl}29/'Income Statement'!{cl}9", fmt=FMT_PCT, font=F_ITAL)

    # Forecast Cash Flow Statement (FY27E..FY31E, cols G..K) — 100% Accounting-Linked to BS!
    # Debt schedule from FY26 10-K Note 8: FY27E -$21.9M, FY28E -$32.5M, FY29E -$55.0M, FY30E -$58.8M (refi $100M Senior Notes), FY31E -$12.5M
    DEBT_REPAY = [-21.875, -32.500, -55.000, -58.750, -12.500]
    for j, col in enumerate(range(7, 12)):
        cl = get_column_letter(col)
        prev_fy = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_cf, 6,  col, f"='Income Statement'!{cl}28", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_cf, 7,  col, f"='Income Statement'!{cl}19", fmt=FMT_CURR, font=F_GREEN)
        # DTA cash tax shield amortization: $18.8M/yr (= $16M TRA payout / 0.85)
        set_cell(ws_cf, 8,  col, 18.824, fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Annual Up-C DTA utilization ($16M TRA payout / 0.85) [ASSUMPTION]")
        set_cell(ws_cf, 9,  col, f"='Income Statement'!{cl}12", fmt=FMT_CURR, font=F_GREEN)
        # Non-cash equity income net of ~50% cash fund distributions received in CFO
        set_cell(ws_cf, 10, col, f"=-'Income Statement'!{cl}23*0.50", fmt=FMT_CURR, font=F_REG,
                 comment="50% of GP equity income realized as cash distributions in CFO; 50% compounds on BS [ASSUMPTION]")
        # Working Capital Change: -(Ending Corporate NWC - Beginning Corporate NWC)
        set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}42-'Balance Sheet'!{prev_fy}42)", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)

        set_cell(ws_cf, 15, col, f"=-'Income Statement'!{cl}9*Scenarios!$F$24", fmt=FMT_CURR, font=F_REG)
        # Net Corporate GP Fund co-investment seeding (-$45M/yr net of fund distributions)
        set_cell(ws_cf, 16, col, -45.0, fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Net GP co-investment commitments to new funds (Secondary VII, Evergreen, Infra) [ASSUMPTION]")
        set_cell(ws_cf, 17, col, 0.0, fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_cf, 18, col, f"=SUM({cl}15:{cl}17)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)

        set_cell(ws_cf, 20, col, DEBT_REPAY[j], fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT,
                 comment="Scheduled principal amortization per FY26 10-K Note 8 (assumes $100M Oct-2029 Senior Notes refinanced) [ASSUMPTION]")
        set_cell(ws_cf, 21, col, -16.0, fmt=FMT_CURR, font=F_BLUE, fill=FILL_INPUT, comment="Annual TRA cash payout (~$16.0M in H1 FY27) [ASSUMPTION]")
        set_cell(ws_cf, 22, col, "=-Scenarios!$F$25", fmt=FMT_CURR, font=F_GREEN)
        # Class A Dividends Paid = 77% of Total Shares * DPS
        set_cell(ws_cf, 23, col, f"=-('Revenue Model'!{cl}55*0.77)*'Income Statement'!{cl}35", fmt=FMT_CURR, font=F_REG)
        # HLA LLC Member Distributions (tax + economic distributions on 23% units, ~62% of HLA NCI income)
        set_cell(ws_cf, 24, col, f"=-'Income Statement'!{cl}30*0.62", fmt=FMT_CURR, font=F_REG,
                 comment="HLA LLC pass-through tax & dividend-equivalent member distributions (~62% of HLA NCI, matching FY26A 57%) [ASSUMPTION]")
        set_cell(ws_cf, 25, col, f"=SUM({cl}20:{cl}24)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)

        set_cell(ws_cf, 26, col, f"={prev_fy}27", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_cf, 27, col, f"={cl}26+{cl}12+{cl}18+{cl}25", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_cf, 28, col, f"={cl}27-'Balance Sheet'!{cl}6", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_cf, 29, col, f"={cl}12+{cl}15", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_cf, 30, col, f"={cl}29/'Income Statement'!{cl}9", fmt=FMT_PCT, font=F_ITAL)

    autofit(ws_cf, {1: 54, **{c: 13 for c in range(2, MAX_C + 1)}})

    # ==========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P WACC)
    # ==========================================================================
    ws_w = wb.create_sheet("WACC")
    style_banner(ws_w, 5, "HAMILTON LANE INCORPORATED (NASDAQ: HLNE) — GROSS-CAPITALIZATION WACC BUILD", SUB_TXT)

    style_section(ws_w, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_w, 5, ["Component", "Symbol", "Value", "Source / Formula Basis", "Notes"])
    W_CAPM = [
        (6,  "Risk-Free Rate (US 10-Year Treasury Yield, ^TNX)", "Rf",   0.0494, FMT_PCT2, F_BLUE,  FILL_INPUT, "yfinance ^TNX close on 2026-11-27 (4.936%)", "Spot 10Y Treasury benchmark"),
        (7,  "Equity Risk Premium (Long-Term US ERP)",          "ERP",  0.0500, FMT_PCT2, F_BLUE,  FILL_INPUT, "Institutional US ERP (5.00%) [ASSUMPTION]", "Forward implied US ERP"),
        (8,  "Blume-Adjusted Equity Beta (Active Case)",        "Beta", "=Scenarios!F26", FMT_DEC2, F_GREEN, None, "Linked to Scenarios!F26 (Raw 5Y beta 1.174 -> Blume 1.12)", "Bear 1.22 / Base 1.12 / Bull 1.02"),
        (9,  "Cost of Equity (CAPM: Rf + Beta * ERP)",          "Ke",   "=C6+C8*C7", FMT_PCT2, F_BOLD, FILL_TOTAL, "Live CAPM formula", "Equity hurdle rate"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, src, nt in W_CAPM:
        set_cell(ws_w, r, 1, lbl, font=F_BOLD if r == 9 else F_REG, fill=fl if r == 9 else None, border=BDR_SUB if r == 9 else BDR_DATA)
        set_cell(ws_w, r, 2, sym, font=F_BOLD if r == 9 else F_REG, fill=fl if r == 9 else None, align=Alignment(horizontal="center"))
        set_cell(ws_w, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=BDR_SUB if r == 9 else BDR_DATA, comment=src if isinstance(val, float) else None)
        set_cell(ws_w, r, 4, src, font=F_ITAL, align=Alignment(horizontal="left"))
        set_cell(ws_w, r, 5, nt,  font=F_ITAL, align=Alignment(horizontal="left"))

    style_section(ws_w, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    style_col_headers(ws_w, 12, ["Component", "Symbol", "Value", "Source / Formula Basis", "Notes"])
    W_DEBT = [
        (13, "Pre-Tax Cost of Corporate Debt (Kd)",            "Kd",      0.0515, FMT_PCT2, F_BLUE,  FILL_INPUT, "Actual Sep-26 wtd-avg coupon 4.80% + 35 bps refi spread (10-Q Note 7)", "$78.1M 5.75% TL, $92.5M 3.50% MD, $100M 5.28% Notes"),
        (14, "Marginal Statutory Corporate Tax Rate",          "T",       "=Scenarios!F23", FMT_PCT2, F_GREEN, None, "Q2 FY27 ER statutory rate 23.4% (21.0% fed + 2.4% state)", "Fully-converted corporate rate"),
        (15, "After-Tax Cost of Debt (Kd * (1 - T))",          "Kd(1-T)", "=C13*(1-C14)", FMT_PCT2, F_BOLD, FILL_TOTAL, "Tax-shielded cost of debt", "Applied to gross debt weight"),
        (16, "Cost of Preferred Stock (Non-Tax-Deductible)",   "Kp",      0.0000, FMT_PCT2, F_BLUE,  FILL_INPUT, "HLNE has $0 preferred stock outstanding (Q2 FY27 10-Q)", "0.00% weight"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, src, nt in W_DEBT:
        set_cell(ws_w, r, 1, lbl, font=F_BOLD if r == 15 else F_REG, fill=fl if r == 15 else None)
        set_cell(ws_w, r, 2, sym, font=F_BOLD if r == 15 else F_REG, fill=fl if r == 15 else None, align=Alignment(horizontal="center"))
        set_cell(ws_w, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=BDR_SUB if r == 15 else BDR_DATA, comment=src if isinstance(val, float) else None)
        set_cell(ws_w, r, 4, src, font=F_ITAL, align=Alignment(horizontal="left"))
        set_cell(ws_w, r, 5, nt,  font=F_ITAL, align=Alignment(horizontal="left"))

    style_section(ws_w, 18, 5, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P) & FINAL WACC")
    style_col_headers(ws_w, 19, ["Capital Tranche", "Amount ($M)", "Weight (%)", "Cost (%)", "Weighted Cost (%)"])
    # Rows 20..24:
    set_cell(ws_w, 20, 1, "Total Economic Market Cap (E = Class A + HLA LLC Units)", font=F_REG)
    set_cell(ws_w, 20, 2, "=DCF!C11", fmt=FMT_CURR, font=F_GREEN)
    set_cell(ws_w, 20, 3, "=B20/$B$23", fmt=FMT_PCT2, font=F_REG)
    set_cell(ws_w, 20, 4, "=C9", fmt=FMT_PCT2, font=F_REG)
    set_cell(ws_w, 20, 5, "=C20*D20", fmt=FMT_PCT2, font=F_REG)

    set_cell(ws_w, 21, 1, "Total Corporate Gross Debt (D)", font=F_REG)
    set_cell(ws_w, 21, 2, "=DCF!C12", fmt=FMT_CURR, font=F_GREEN)
    set_cell(ws_w, 21, 3, "=B21/$B$23", fmt=FMT_PCT2, font=F_REG)
    set_cell(ws_w, 21, 4, "=C15", fmt=FMT_PCT2, font=F_REG)
    set_cell(ws_w, 21, 5, "=C21*D21", fmt=FMT_PCT2, font=F_REG)

    set_cell(ws_w, 22, 1, "Preferred Stock (P)", font=F_REG)
    set_cell(ws_w, 22, 2, "=DCF!C13", fmt=FMT_CURR, font=F_GREEN)
    set_cell(ws_w, 22, 3, "=B22/$B$23", fmt=FMT_PCT2, font=F_REG)
    set_cell(ws_w, 22, 4, "=C16", fmt=FMT_PCT2, font=F_REG)
    set_cell(ws_w, 22, 5, "=C22*D22", fmt=FMT_PCT2, font=F_REG)

    set_cell(ws_w, 23, 1, "Total Gross Capitalization (E + D + P)", font=F_BOLD, border=BDR_SUB)
    set_cell(ws_w, 23, 2, "=SUM(B20:B22)", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
    set_cell(ws_w, 23, 3, "=SUM(C20:C22)", fmt=FMT_PCT2, font=F_BOLD, border=BDR_SUB)
    set_cell(ws_w, 23, 4, "", font=F_BOLD, border=BDR_SUB)
    set_cell(ws_w, 23, 5, "=SUM(E20:E22)", fmt=FMT_PCT2, font=F_BOLD, border=BDR_SUB)

    set_cell(ws_w, 24, 1, "Weighted Average Cost of Capital (WACC)", font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_w, 24, 2, "", fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_w, 24, 3, "=E23", fmt=FMT_PCT2, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_w, 24, 4, "Gross-Cap WACC (Excludes NCI per DCF spec)", font=F_ITAL, fill=FILL_TOTAL, border=BDR_TOTAL, align=Alignment(horizontal="left"))
    set_cell(ws_w, 24, 5, "=E23", fmt=FMT_PCT2, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)

    autofit(ws_w, {1: 48, 2: 14, 3: 14, 4: 44, 5: 40})

    # ==========================================================================
    # TAB 7: DCF (EOY SBC-Expensed Unlevered DCF + SOTP + Two 5x5 Live Sensitivities)
    # ==========================================================================
    ws_dcf = wb.create_sheet("DCF")
    style_banner(ws_dcf, 8, "HAMILTON LANE INCORPORATED (NASDAQ: HLNE) — UNLEVERED DCF, FRE/PRE SOTP & SENSITIVITIES", SUB_TXT)

    # Top Section: Market Data, Up-C Share Count & Enterprise Value Bridge (Rows 4..20)
    style_section(ws_dcf, 4, 8, "1. MARKET DATA, UP-C ECONOMIC SHARE COUNT & HEADLINE EV BRIDGE (AS OF 2026-11-27 CLOSE)")
    style_col_headers(ws_dcf, 5, ["Parameter", "Unit", "Value", "Source / Derivation", "Up-C & TRA Notes", "", "", ""])
    ws_dcf.merge_cells("E5:H5")

    DCF_MKT = [
        (6,  "Active Scenario (Linked to Scenarios!B4)",         "Case", "=Scenarios!B4",       FMT_INT,   F_GREEN_B, FILL_TOTAL, "Single workbook Case selector (1=Bear, 2=Base, 3=Bull)", '=Scenarios!C4'),
        (7,  "Market Valuation As-Of Date",                      "Date", "2026-11-27",          None,      F_BLUE,    FILL_INPUT, "Friday market close prior to 2026-11-30 report date", "NASDAQ: HLNE"),
        (8,  "Current Share Price (NASDAQ Close, 2026-11-27)",   "$/sh", 87.40,                 FMT_PRICE, F_BLUE_B,  FILL_INPUT, "yfinance HLNE closing price on 2026-11-27 ($87.40)", "52W Range: $71.88 – $155.66"),
        (9,  "Class A Common Stock Issued (incl. Unvested RSAs)","M sh", 44.003,                FMT_SH,    F_BLUE,    FILL_INPUT, "Q2 FY27 10-Q Balance Sheet as of 2026-09-30 (44,002,633)", "Includes 2.83M unvested RSAs/PSAs"),
        (10, "Fully Diluted Economic Shares (Class A + Class B)","M sh", "=C9+11.761",          FMT_SH,    F_BOLD,    FILL_TOTAL, "44.003M Class A + 11.761M Class B HLA LLC units = 55.764M", "1:1 Up-C parity; Q2 FY27 GAAP dil. avg = 53.733M"),
        (11, "Total Economic Market Capitalization",             "$M",   "=C8*C10",             FMT_CURR,  F_BOLD,    FILL_TOTAL, "Price ($87.40) * Total Economic Shares (55.764M)", "100% economic equity incl. HLA LLC units"),
        (12, "Total Gross Corporate Debt",                       "$M",   "='Balance Sheet'!F23",FMT_CURR,  F_GREEN,   None,       "Q2 FY27 10-Q Corporate Debt carrying ($268.7M; principal $270.6M)", "Excludes deconsolidated VIE bridge"),
        (13, "Preferred Stock",                                  "$M",   0.0,                   FMT_CURR,  F_BLUE,    FILL_INPUT, "Q2 FY27 10-Q ($0 preferred outstanding)", "None"),
        (14, "Non-Controlling Interest (Economic Basis)",        "$M",   0.0,                   FMT_CURR,  F_BLUE,    FILL_INPUT, "Set to $0 because HLA LLC units are IN 55.764M Economic Shares!", "Avoids Up-C NCI double-deduction"),
        (15, "Corporate Cash and Cash Equivalents",              "$M",   "='Balance Sheet'!F39",FMT_CURR,  F_GREEN,   None,       "Q2 FY27 10-Q Unrestricted Corporate Cash ($336.2M)", "Excludes $8.3M restricted & $3.5M VIE cash"),
        (16, "Current Enterprise Value (Headline)",              "$M",   "=C11+C12+C13+C14-C15",FMT_CURR,  F_BOLD,    FILL_TOTAL, "Market Cap + Gross Debt + Pref + NCI - Corporate Cash", "Net Cash = $67.5M (-0.2x LTM FRE)"),
        (17, "WACC (Linked to WACC Tab)",                        "%",    "=WACC!C24",           FMT_PCT2,  F_GREEN_B, FILL_TOTAL, "Gross-Cap WACC from WACC!C24", "Bear 10.67% / Base 10.20% / Bull 9.72%"),
        (18, "Terminal Growth Rate (g)",                         "%",    "=Scenarios!F27",      FMT_PCT2,  F_GREEN_B, FILL_TOTAL, "Linked to Scenarios!F27 (Bear 2.5% / Base 3.0% / Bull 3.5%)", "Strictly <= 3.5% and < WACC"),
        (19, "Exit Multiple (EV / FY31E GAAP EBITDA)",           "x",    "=Scenarios!F28",      FMT_MULT,  F_GREEN,   None,       "Linked to Scenarios!F28 (Bear 10.5x / Base 12.5x / Bull 14.5x)", "Cross-check exit multiple"),
        (20, "Net Balance Sheet Inv. & TRA Adj. (DCF/SOTP Bridge)","$M", "=('Balance Sheet'!F12*0.80)-125.0", FMT_CURR, F_BOLD, FILL_TOTAL, "80% after-tax/liquidity haircut on $854.6M GP/Tech Inv ($683.7M) less $125.0M PV of TRA", "Book Inv $854.6M; Nom. TRA $219.6M (PV @8%: $125M)"),
    ]
    for r, lbl, unit, val, fmt, fnt, fl, src, nt in DCF_MKT:
        set_cell(ws_dcf, r, 1, lbl, font=F_BOLD if r in (6, 10, 11, 16, 17, 18, 20) else F_REG, fill=fl if fl == FILL_TOTAL else None)
        set_cell(ws_dcf, r, 2, unit, font=F_REG, align=Alignment(horizontal="center"))
        set_cell(ws_dcf, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=BDR_SUB if r in (11, 16, 20) else BDR_DATA,
                 comment=src if not (isinstance(val, str) and val.startswith("=")) else None)
        set_cell(ws_dcf, r, 4, src, font=F_ITAL, align=Alignment(horizontal="left"))
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, nt, font=F_ITAL, align=Alignment(horizontal="left"))

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow Projections (EOY Discounting, SBC Strictly Expensed!)
    style_section(ws_dcf, 22, 8, "2. EXPLICIT UNLEVERED FREE CASH FLOW PROJECTIONS (FY27E–FY31E, SBC STRICTLY EXPENSED, EOY DISCOUNTING)")
    style_col_headers(ws_dcf, 23, ["Line Item ($ Millions)", "Ref", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / Avg"])

    # Rows 24..33:
    # 24: Total GAAP Revenues
    # 25: GAAP Operating Income (EBIT — SBC Strictly Expensed)
    # 26: Less: Cash Taxes on EBIT (Statutory 23.4% Fully-Converted Rate)
    # 27: NOPAT (EBIAT)
    # 28: Plus: Depreciation & Amortization
    # 29: Less: Capital Expenditures (FF&E) & ΔWorking Capital
    # 30: Unlevered Free Cash Flow (UFCF)
    # 31: EOY Discount Period (Years: 1.0, 2.0, 3.0, 4.0, 5.0)
    # 32: Discount Factor [=1/(1+$C$17)^Period]
    # 33: Present Value of Explicit UFCF [=UFCF * DF]
    # 34: Memo: GAAP EBITDA (SBC Strictly Expensed, for Exit Multiple)

    UFCF_ROWS = [
        (24, "Total GAAP Revenues", "IS!9", F_GREEN, None, BDR_DATA),
        (25, "Operating Income (GAAP EBIT — SBC Strictly Expensed)", "IS!17", F_GREEN_B, None, BDR_SUB),
        (26, "Less: Fully-Converted Corporate Taxes on EBIT (23.4%)", "Scen!23", F_REG, None, BDR_DATA),
        (27, "Net Operating Profit After Tax (NOPAT / EBIAT)", "Calc", F_BOLD, None, BDR_SUB),
        (28, "Plus: Depreciation & Amortization", "IS!19", F_GREEN, None, BDR_DATA),
        (29, "Less: CapEx (FF&E) & Net Working Capital Change", "CF!11,15", F_GREEN, None, BDR_DATA),
        (30, "Unlevered Free Cash Flow (UFCF — SBC Expensed)", "Calc", F_BOLD, FILL_TOTAL, BDR_TOTAL),
        (31, "Discount Period (End-of-Year Convention)", "EOY", F_BLUE, FILL_INPUT, BDR_DATA),
        (32, "Discount Factor [1 / (1 + WACC)^t]", "Calc", F_REG, None, BDR_DATA),
        (33, "Present Value of Explicit UFCF", "Calc", F_BOLD, FILL_TOTAL, BDR_SUB),
        (34, "Memo: GAAP EBITDA (SBC Strictly Expensed)", "IS!20", F_GREEN, None, BDR_DATA),
    ]
    for r, lbl, ref, fnt, fl, bdr in UFCF_ROWS:
        set_cell(ws_dcf, r, 1, lbl, font=F_BOLD if r in (25, 27, 30, 33) else F_REG, fill=fl if fl == FILL_TOTAL else None, border=bdr)
        set_cell(ws_dcf, r, 2, ref, font=F_ITAL, align=Alignment(horizontal="center"))

    # Map forecast columns: DCF cols C..G (3..7) correspond to IS/CF cols G..K (7..11)
    for j in range(5):
        dc = j + 3        # C..G
        dcl = get_column_letter(dc)
        icl = get_column_letter(j + 7)  # G..K on IS/CF
        set_cell(ws_dcf, 24, dc, f"='Income Statement'!{icl}9", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_dcf, 25, dc, f"='Income Statement'!{icl}17", fmt=FMT_CURR, font=F_GREEN_B, border=BDR_SUB)
        set_cell(ws_dcf, 26, dc, f"=-{dcl}25*Scenarios!$F$23", fmt=FMT_CURR, font=F_REG)
        set_cell(ws_dcf, 27, dc, f"={dcl}25+{dcl}26", fmt=FMT_CURR, font=F_BOLD, border=BDR_SUB)
        set_cell(ws_dcf, 28, dc, f"='Income Statement'!{icl}19", fmt=FMT_CURR, font=F_GREEN)
        # CF!15 (CapEx, negative) + CF!11 (WC change, negative when NWC grows)
        set_cell(ws_dcf, 29, dc, f"='Cash Flow Statement'!{icl}15+'Cash Flow Statement'!{icl}11", fmt=FMT_CURR, font=F_GREEN)
        set_cell(ws_dcf, 30, dc, f"={dcl}27+{dcl}28+{dcl}29", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
        set_cell(ws_dcf, 31, dc, float(j + 1), fmt='0.0', font=F_BLUE, fill=FILL_INPUT, comment="End-of-Year (EOY) discounting period per mandate")
        set_cell(ws_dcf, 32, dc, f"=1/(1+$C$17)^{dcl}31", fmt='0.0000', font=F_REG)
        set_cell(ws_dcf, 33, dc, f"={dcl}30*{dcl}32", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_SUB)
        set_cell(ws_dcf, 34, dc, f"='Income Statement'!{icl}20", fmt=FMT_CURR, font=F_GREEN)

    # Col H (8) = 5Y Totals
    for r in (24, 25, 26, 27, 28, 29, 30, 33, 34):
        set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL if r in (30, 33) else None, border=BDR_SUB)
    set_cell(ws_dcf, 31, 8, "EOY (5Y)", font=F_ITAL, align=Alignment(horizontal="center"))
    set_cell(ws_dcf, 32, 8, "=AVERAGE(C32:G32)", fmt='0.0000', font=F_ITAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Perpetuity vs Exit Multiple)
    style_section(ws_dcf, 36, 8, "3. TERMINAL VALUE, ENTERPRISE VALUE & ECONOMIC EQUITY BRIDGE (EOY DISCOUNTING)")
    style_col_headers(ws_dcf, 37, ["Valuation Component ($M, except per-share)", "Perpetuity (Primary)", "Exit Multiple (Check)", "Formula / Bridge Rationale", "", "", "", ""])
    ws_dcf.merge_cells("D37:H37")

    # Rows 38..52:
    TV_BRIDGE = [
        (38, "PV of Explicit 5-Year UFCFs (FY27E–FY31E)",            "=H33",                      "=H33",                       FMT_CURR,  F_BOLD, None,       "Sum of discounted FY27E–FY31E UFCFs (SBC strictly expensed)"),
        (39, "Undiscounted Terminal Value (FY31E)",                  "=G30*(1+C18)/(C17-C18)",    "=G34*C19",                   FMT_CURR,  F_REG,  None,       "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: FY31E GAAP EBITDA * Exit Multiple"),
        (40, "PV of Terminal Value (EOY Discounted at (1+WACC)^5)",  "=B39/(1+$C$17)^$G$31",      "=C39/(1+$C$17)^$G$31",       FMT_CURR,  F_BOLD, FILL_TOTAL, "Strictly discounted at EOY (1 + WACC)^5.0"),
        (41, "Implied Operating Enterprise Value (EV)",              "=B38+B40",                  "=C38+C40",                   FMT_CURR,  F_BOLD, FILL_TOTAL, "PV of Explicit UFCFs + PV of Terminal Value"),
        (42, "  Terminal Value % of Operating EV (Diagnostic)",      "=B40/B41",                  "=C40/C41",                   FMT_PCT,   F_ITAL, None,       "Mature benchmark 50%–70%; elevated TV% reflects capital-light compounding (never tuned)"),
        (43, "  Implied Exit EV / FY31E GAAP EBITDA (Cross-Check)",  "=B39/G34",                  "=C39/G34",                   FMT_MULT,  F_ITAL, None,       "Implied terminal EBITDA multiple vs. exit multiple cross-check"),
        (44, "Plus: Corporate Unrestricted Cash & Equivalents",      "=C15",                      "=C15",                       FMT_CURR,  F_REG,  None,       "Sep-26 Corporate Cash ($336.2M)"),
        (45, "Less: Corporate Gross Debt",                           "=-C12",                     "=-C12",                      FMT_CURR,  F_REG,  None,       "Sep-26 Corporate Debt carrying ($268.7M)"),
        (46, "Plus: Net GP Co-Investments & Tech Stakes (80% Book)", "='Balance Sheet'!F12*0.80", "='Balance Sheet'!F12*0.80",  FMT_CURR,  F_GREEN,None,       "20% after-tax / illiquidity haircut applied to $854.6M Corporate Investments ($626M GP + $228M Tech)"),
        (47, "Less: Present Value of TRA Liability (85% Tax Share)", -125.0,                      "=-125.0",                    FMT_CURR,  F_BLUE, FILL_INPUT, "PV of $219.6M nominal TRA (~$16M/yr over ~14 yrs @ 8.0% discount rate) [ASSUMPTION]"),
        (48, "Implied Total Economic Equity Value",                  "=B41+SUM(B44:B47)",         "=C41+SUM(C44:C47)",          FMT_CURR,  F_BOLD, FILL_TOTAL, "Operating EV + Net Cash + Net GP/Tech Investments - PV of TRA Liability"),
        (49, "Total Economic Diluted Shares (M)",                    "=C10",                      "=C10",                       FMT_SH,    F_REG,  None,       "55.764M Total Economic Shares (Class A + Class B HLA LLC units)"),
        (50, "Implied Value Per Share ($)",                          "=B48/B49",                  "=C48/C49",                   FMT_PRICE, F_BOLD, FILL_TOTAL, "Intrinsic DCF Value Per Economic Share"),
        (51, "Implied Upside / (Downside) vs. Current ($87.40)",     "=(B50/$C$8)-1",             "=(C50/$C$8)-1",              FMT_PCT,   F_BOLD, None,       "vs. 2026-11-27 closing price"),
    ]
    for r, lbl, b_fx, c_fx, fmt, fnt, fl, note in TV_BRIDGE:
        is_tot = r in (41, 48, 50)
        set_cell(ws_dcf, r, 1, lbl, font=F_BOLD if is_tot else (F_ITAL if r in (42, 43) else F_REG), fill=fl if fl == FILL_TOTAL else None, border=BDR_TOTAL if r == 50 else (BDR_SUB if is_tot else BDR_DATA))
        set_cell(ws_dcf, r, 2, b_fx, fmt=fmt, font=fnt, fill=fl, border=BDR_TOTAL if r == 50 else (BDR_SUB if is_tot else BDR_DATA),
                 comment="PV of $219.6M nominal TRA liability discounted at 8.0% [ASSUMPTION]" if r == 47 else None)
        set_cell(ws_dcf, r, 3, c_fx, fmt=fmt, font=fnt if r != 47 else F_REG, fill=fl if r != 47 else None, border=BDR_TOTAL if r == 50 else (BDR_SUB if is_tot else BDR_DATA))
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, note, font=F_ITAL, align=Alignment(horizontal="left"))

    # Section 4: Alt-Manager Sum-of-the-Parts (SOTP: Economic FRE + Net PRE + Net Balance Sheet Value)
    style_section(ws_dcf, 53, 8, "4. ALT-MANAGER SUM-OF-THE-PARTS (SOTP: FY28E ECONOMIC FRE + NET PRE + NET BALANCE SHEET)")
    style_col_headers(ws_dcf, 54, ["SOTP Component (FY2028E Forward Basis)", "Metric ($M)", "Target Multiple", "Implied Value ($M)", "$ / Share", "% of Total", "Valuation Rationale", ""])
    ws_dcf.merge_cells("G54:H54")

    # Rows 55..61:
    SOTP_ROWS = [
        (55, "Economic Pre-Tax FRE (FY28E, SBC Strictly Expensed)",   "='Revenue Model'!H48", "=Scenarios!F29", "=B55*C55", "=D55/$C$10", "=D55/$D$60", "Sticky fee earnings (17.0x Econ. FRE = ~15.0x Mgmt Reported FRE)"),
        (56, "Net Realized Carried Interest / PRE (FY28E, Ex-FRPR)",  "='Revenue Model'!H50", "=Scenarios!F30", "=B56*C56", "=D56/$C$10", "=D56/$D$60", "Volatile carried interest valued at conservative 6.5x (5x–8x)"),
        (57, "Corporate Net Cash (Cash $336.2M - Debt $268.7M)",      "=C15-C12",             1.0,              "=B57*C57", "=D57/$C$10", "=D57/$D$60", "Unrestricted corporate cash net of corporate gross debt"),
        (58, "Corporate GP Co-Investments & Tech Stakes (80% Book)",  "='Balance Sheet'!F12", 0.80,             "=B58*C58", "=D58/$C$10", "=D58/$D$60", "$626M GP funds + $228M tech/other @ 20% after-tax/liquidity haircut"),
        (59, "Less: Present Value of TRA Liability (85% Tax Share)",  "=B47",                 1.0,              "=B59*C59", "=D59/$C$10", "=D59/$D$60", "PV of $219.6M nominal TRA obligation discounted at 8.0%"),
    ]
    for r, lbl, met, mult, val, psh, pct, rat in SOTP_ROWS:
        set_cell(ws_dcf, r, 1, lbl, font=F_REG)
        set_cell(ws_dcf, r, 2, met, fmt=FMT_CURR, font=F_GREEN if isinstance(met, str) and "!" in met else F_REG)
        set_cell(ws_dcf, r, 3, mult, fmt=FMT_MULT, font=F_GREEN if isinstance(mult, str) else F_BLUE, fill=None if isinstance(mult, str) else FILL_INPUT)
        set_cell(ws_dcf, r, 4, val, fmt=FMT_CURR, font=F_BOLD)
        set_cell(ws_dcf, r, 5, psh, fmt=FMT_PRICE, font=F_REG)
        set_cell(ws_dcf, r, 6, pct, fmt=FMT_PCT, font=F_ITAL)
        ws_dcf.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 7, rat, font=F_ITAL, align=Alignment(horizontal="left"))

    set_cell(ws_dcf, 60, 1, "Total SOTP Implied Economic Equity Value / Per Share", font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_dcf, 60, 2, "", fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_dcf, 60, 3, "", fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_dcf, 60, 4, "=SUM(D55:D59)", fmt=FMT_CURR, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_dcf, 60, 5, "=D60/$C$10", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_dcf, 60, 6, "=SUM(F55:F59)", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    ws_dcf.merge_cells("G60:H60")
    set_cell(ws_dcf, 60, 7, "=(E60/$C$8)-1", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL, align=Alignment(horizontal="right"))

    # Section 5: Live-Formula 5x5 Sensitivity Table A — WACC vs. Terminal Growth Rate (g) (Zero What-If Data Tables!)
    style_section(ws_dcf, 63, 8, "5. LIVE 5x5 DCF SENSITIVITY TABLE A — WACC vs. TERMINAL GROWTH RATE (IMPLIED SHARE PRICE, $)")
    set_cell(ws_dcf, 64, 1, "WACC \\ Terminal Growth (g)", font=F_HDR, fill=FILL_SUBHDR, border=BDR_HDR, align=Alignment(horizontal="center"))
    # g axis in cols B..F (2..6): -100bps, -50bps, Base, +50bps, +100bps centered on $C$18
    G_OFFS = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, off in enumerate(G_OFFS):
        c = i + 2
        fx = f"=$C$18{off:+.3f}" if off != 0 else "=$C$18"
        set_cell(ws_dcf, 64, c, fx, fmt=FMT_PCT2, font=F_HDR, fill=FILL_TOTAL if off == 0 else FILL_SUBHDR, border=BDR_HDR, align=Alignment(horizontal="center"))
    ws_dcf.merge_cells("G64:H64")
    set_cell(ws_dcf, 64, 7, "Center Cell (D67) = Base DCF ($/sh)", font=F_ITAL, fill=FILL_SUBHDR, border=BDR_HDR, align=Alignment(horizontal="center"))

    W_OFFS = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for wi, woff in enumerate(W_OFFS):
        r = 65 + wi  # rows 65..69; Base WACC row = 67
        wfx = f"=$C$17{woff:+.3f}" if woff != 0 else "=$C$17"
        set_cell(ws_dcf, r, 1, wfx, fmt=FMT_PCT2, font=F_HDR, fill=FILL_TOTAL if woff == 0 else FILL_SUBHDR, border=BDR_HDR, align=Alignment(horizontal="center"))
        for gi, goff in enumerate(G_OFFS):
            c = gi + 2  # cols B..F; Base g col = D (4)
            col_l = get_column_letter(c)
            is_center = (woff == 0 and goff == 0)
            # Horizon-independent live SUMPRODUCT full DCF recalculation (EOY discounting!):
            # Implied Price = (SUMPRODUCT($C$30:$G$30, 1/(1+$A{r})^$C$31:$G$31) + ($G$30*(1+{col_l}$64)/($A{r}-{col_l}$64))/(1+$A{r})^$G$31 + $C$15 - $C$12 + $B$46 + $B$47) / $C$10
            formula = (
                f'=IF($A{r}<={col_l}$64,"NM",'
                f'(SUMPRODUCT($C$30:$G$30,1/(1+$A{r})^$C$31:$G$31)'
                f'+($G$30*(1+{col_l}$64)/($A{r}-{col_l}$64))/(1+$A{r})^$G$31'
                f'+$C$15-$C$12+$B$46+$B$47)/$C$10)'
            )
            set_cell(ws_dcf, r, c, formula, fmt=FMT_PRICE, font=F_BOLD if is_center else F_REG,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=BDR_TOTAL if is_center else BDR_DATA)
        ws_dcf.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        note_w = "Base WACC Row" if woff == 0 else f"WACC {woff*10000:+.0f} bps"
        set_cell(ws_dcf, r, 7, note_w, font=F_ITAL, align=Alignment(horizontal="center"))

    # Section 6: Live-Formula 5x5 Sensitivity Table B — WACC vs. Exit Multiple
    style_section(ws_dcf, 71, 8, "6. LIVE 5x5 DCF SENSITIVITY TABLE B — WACC vs. EXIT EBITDA MULTIPLE (IMPLIED SHARE PRICE, $)")
    set_cell(ws_dcf, 72, 1, "WACC \\ Exit EV/EBITDA", font=F_HDR, fill=FILL_SUBHDR, border=BDR_HDR, align=Alignment(horizontal="center"))
    M_OFFS = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for i, off in enumerate(M_OFFS):
        c = i + 2
        fx = f"=$C$19{off:+.1f}" if off != 0 else "=$C$19"
        set_cell(ws_dcf, 72, c, fx, fmt=FMT_MULT, font=F_HDR, fill=FILL_TOTAL if off == 0 else FILL_SUBHDR, border=BDR_HDR, align=Alignment(horizontal="center"))
    ws_dcf.merge_cells("G72:H72")
    set_cell(ws_dcf, 72, 7, "Center Cell (D75) = Exit Mult DCF ($/sh)", font=F_ITAL, fill=FILL_SUBHDR, border=BDR_HDR, align=Alignment(horizontal="center"))

    for wi, woff in enumerate(W_OFFS):
        r = 73 + wi  # rows 73..77; center row = 75
        wfx = f"=$C$17{woff:+.3f}" if woff != 0 else "=$C$17"
        set_cell(ws_dcf, r, 1, wfx, fmt=FMT_PCT2, font=F_HDR, fill=FILL_TOTAL if woff == 0 else FILL_SUBHDR, border=BDR_HDR, align=Alignment(horizontal="center"))
        for mi, moff in enumerate(M_OFFS):
            c = mi + 2
            col_l = get_column_letter(c)
            is_center = (woff == 0 and moff == 0)
            formula = (
                f'=(SUMPRODUCT($C$30:$G$30,1/(1+$A{r})^$C$31:$G$31)'
                f'+($G$34*{col_l}$72)/(1+$A{r})^$G$31'
                f'+$C$15-$C$12+$B$46+$B$47)/$C$10'
            )
            set_cell(ws_dcf, r, c, formula, fmt=FMT_PRICE, font=F_BOLD if is_center else F_REG,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=BDR_TOTAL if is_center else BDR_DATA)
        ws_dcf.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 7, "Base WACC Row" if woff == 0 else f"WACC {woff*10000:+.0f} bps", font=F_ITAL, align=Alignment(horizontal="center"))

    autofit(ws_dcf, {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 15, 8: 16})

    # ==========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Alt-Manager Peers + HLNE)
    # ==========================================================================
    ws_cp = wb.create_sheet("Comparable Companies")
    style_banner(ws_cp, 11, "HAMILTON LANE INCORPORATED (NASDAQ: HLNE) — ALTERNATIVE ASSET MANAGER COMPARABLE COMPANIES", SUB_TXT)
    style_section(ws_cp, 4, 11, "PUBLIC ALTERNATIVE ASSET MANAGER PEER SET (AS OF 2026-11-27 CLOSE — DIRECT SOLUTIONS & GLOBAL ALT MANAGERS)")
    style_col_headers(ws_cp, 5, [
        "Company (Ticker)", "Sub-Sector", "Price ($)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "Op. Margin (%)", "Fwd EPS ($)", "Fwd P/E (x)", "EV / LTM Rev (x)", "Div Yield (%)"
    ])

    # 10 verified peers as of 2026-11-27 close (yfinance verified 2026-11-30; RPC = Ridgepost Capital, formerly P10/PX!)
    # Note: Market Cap & EV from yfinance scaled to 2026-11-27 close; Fwd P/E = Live Formula =C/H; EV/Rev = Live Formula =E/F!
    PEERS = [
        ("StepStone Group Inc. (STEP)",         "Private Markets Solutions", 49.46,   6380.7,   7256.3,  2327.1, -0.254,  3.52, 0.0267),
        ("GCM Grosvenor Inc. (GCMG)",           "Private Markets Solutions", 13.32,    815.9,   1144.6,   578.8,  0.272,  1.08, 0.0360),
        ("Ridgepost Capital, ex-P10 (RPC)",     "Private Markets Solutions",  9.92,   1231.0,   1691.4,   325.9,  0.317,  1.14, 0.0161),
        ("Ares Management Corp. (ARES)",        "Global Alt Manager",       136.46,  45298.8,  50139.9,  4980.7,  0.072,  6.98, 0.0396),
        ("Blackstone Inc. (BX)",                "Global Alt Manager",       121.96, 150550.3, 121284.8, 15467.9,  0.493,  7.36, 0.0415),
        ("KKR & Co. Inc. (KKR)",                "Global Alt Manager",        95.78,  87935.2, 143500.4, 23821.2,  0.250,  7.19, 0.0081),
        ("Apollo Global Management (APO)",      "Global Alt Manager",       122.97,  72605.7,  97514.3, 30494.0,  0.092, 10.59, 0.0183),
        ("TPG Inc. (TPG)",                      "Global Alt Manager",        48.59,  18702.2,  13076.6,  4648.5,  0.139,  3.60, 0.0482),
        ("The Carlyle Group Inc. (CG)",         "Global Alt Manager",        40.70,  14402.6,  28542.8,  2773.5,  0.216,  4.84, 0.0344),
        ("Blue Owl Capital Inc. (OWL)",         "Private Credit / Alts",      9.37,  14759.6,  13578.8,  3069.0,  0.302,  0.98, 0.0977),
    ]
    for i, (nm, sub, px, mc, ev, rev, om, feps, dy) in enumerate(PEERS):
        r = 6 + i  # rows 6..15
        set_cell(ws_cp, r, 1, nm,  font=F_REG)
        set_cell(ws_cp, r, 2, sub, font=F_ITAL, align=Alignment(horizontal="left"))
        set_cell(ws_cp, r, 3, px,  fmt=FMT_PRICE, font=F_BLUE, fill=FILL_INPUT, comment="Source: yfinance closing price 2026-11-27")
        set_cell(ws_cp, r, 4, mc,  fmt=FMT_CURR0, font=F_BLUE, fill=FILL_INPUT, comment="Source: yfinance market cap as of 2026-11-27")
        set_cell(ws_cp, r, 5, ev,  fmt=FMT_CURR0, font=F_BLUE, fill=FILL_INPUT, comment="Source: yfinance enterprise value as of 2026-11-27")
        set_cell(ws_cp, r, 6, rev, fmt=FMT_CURR0, font=F_BLUE, fill=FILL_INPUT, comment="Source: yfinance LTM total revenue")
        set_cell(ws_cp, r, 7, om,  fmt=FMT_PCT,   font=F_BLUE, fill=FILL_INPUT, comment="Source: yfinance LTM GAAP operating margin")
        set_cell(ws_cp, r, 8, feps,fmt=FMT_PRICE, font=F_BLUE, fill=FILL_INPUT, comment="Source: yfinance consensus forward EPS")
        set_cell(ws_cp, r, 9, f'=IF(H{r}<=0,"NM",IFERROR(C{r}/H{r},"NM"))', fmt=FMT_MULT, font=F_REG)
        set_cell(ws_cp, r, 10,f'=IF(F{r}<=0,"NM",IFERROR(E{r}/F{r},"NM"))', fmt=FMT_MULT, font=F_REG)
        set_cell(ws_cp, r, 11, dy, fmt=FMT_PCT,   font=F_BLUE, fill=FILL_INPUT, comment="Source: yfinance indicated dividend yield")

    # Row 16: blank visual separator per comps-analysis skill!
    # Rows 17..21: Mandatory Statistics Block (Max, 75th, Median, 25th, Min)
    STATS = [
        (17, "Maximum",         "MAX"),
        (18, "75th Percentile", "QUARTILE_3"),
        (19, "Median",          "MEDIAN"),
        (20, "25th Percentile", "QUARTILE_1"),
        (21, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in STATS:
        is_med = (r == 19)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        fnt = F_BOLD if is_med else F_REG
        bdr = BDR_SUB if is_med else BDR_DATA
        set_cell(ws_cp, r, 1, lbl, font=fnt, fill=fl, border=bdr)
        set_cell(ws_cp, r, 2, "10-Peer Group", font=F_ITAL, fill=fl, border=bdr)
        for col in range(3, 12):
            cl = get_column_letter(col)
            if col in (3, 4, 5, 6, 8):
                set_cell(ws_cp, r, col, "—", font=F_ITAL, fill=fl, border=bdr, align=Alignment(horizontal="center"))
            else:
                if fn == "QUARTILE_3":
                    fx = f"=QUARTILE({cl}6:{cl}15,3)"
                elif fn == "QUARTILE_1":
                    fx = f"=QUARTILE({cl}6:{cl}15,1)"
                else:
                    fx = f"={fn}({cl}6:{cl}15)"
                fmt = FMT_MULT if col in (9, 10) else FMT_PCT
                set_cell(ws_cp, r, col, fx, fmt=fmt, font=fnt, fill=fl, border=bdr)

    # Row 23: Target Company (HLNE) Live Cross-Sheet Row
    set_cell(ws_cp, 23, 1, "Hamilton Lane Inc. (HLNE) — Subject", font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cp, 23, 2, "Private Markets Solutions", font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL, align=Alignment(horizontal="left"))
    set_cell(ws_cp, 23, 3, "=DCF!C8", fmt=FMT_PRICE, font=F_GREEN_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cp, 23, 4, "=DCF!C11", fmt=FMT_CURR0, font=F_GREEN_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cp, 23, 5, "=DCF!C16", fmt=FMT_CURR0, font=F_GREEN_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cp, 23, 6, "='Income Statement'!F9", fmt=FMT_CURR0, font=F_GREEN_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cp, 23, 7, "='Income Statement'!F18", fmt=FMT_PCT, font=F_GREEN_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cp, 23, 8, "='Revenue Model'!H56", fmt=FMT_PRICE, font=F_GREEN_B, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cp, 23, 9, "=C23/H23", fmt=FMT_MULT, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cp, 23, 10,"=E23/F23", fmt=FMT_MULT, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_cp, 23, 11,"='Income Statement'!G35/C23", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Section 2: Comps-Implied Valuation of HLNE (Rows 25..31)
    style_section(ws_cp, 25, 11, "COMPS-IMPLIED VALUATION FOR HAMILTON LANE (FY2028E NON-GAAP EPS BASIS)")
    style_col_headers(ws_cp, 26, ["Valuation Benchmark", "HLNE FY28E EPS", "Applied Multiple", "Implied Price ($)", "Implied Return (%)", "Basis / Justification", "", "", "", "", ""])
    ws_cp.merge_cells("F26:K26")

    COMP_VAL = [
        (27, "25th Percentile Peer Forward P/E",              "=H23", "=I20",             "=B27*C27", "=(D27/$C$23)-1", "Discount quartile (OWL/CG/RPC)"),
        (28, "10-Peer Median Forward P/E",                    "=H23", "=I19",             "=B28*C28", "=(D28/$C$23)-1", "Full 10-peer alt-manager median"),
        (29, "75th Percentile Peer Forward P/E",              "=H23", "=I18",             "=B29*C29", "=(D29/$C$23)-1", "Premium quartile (STEP 14.1x / BX 16.6x / ARES 19.6x)"),
        (30, "Target Active Case Comps Valuation (Selected)", "=H23", "=Scenarios!F31",   "=B30*C30", "=(D30/$C$23)-1", "14.0x Base P/FY28E EPS (inline with STEP 14.1x; justified by 51% FRE margin & net cash)"),
    ]
    for r, lbl, eps, mult, px, ret, just in COMP_VAL:
        is_sel = (r == 30)
        set_cell(ws_cp, r, 1, lbl, font=F_BOLD if is_sel else F_REG, fill=FILL_TOTAL if is_sel else None, border=BDR_TOTAL if is_sel else BDR_DATA)
        set_cell(ws_cp, r, 2, eps, fmt=FMT_PRICE, font=F_REG, fill=FILL_TOTAL if is_sel else None, border=BDR_TOTAL if is_sel else BDR_DATA)
        set_cell(ws_cp, r, 3, mult, fmt=FMT_MULT, font=F_GREEN_B if is_sel else F_REG, fill=FILL_TOTAL if is_sel else None, border=BDR_TOTAL if is_sel else BDR_DATA)
        set_cell(ws_cp, r, 4, px, fmt=FMT_PRICE, font=F_BOLD if is_sel else F_REG, fill=FILL_TOTAL if is_sel else None, border=BDR_TOTAL if is_sel else BDR_DATA)
        set_cell(ws_cp, r, 5, ret, fmt=FMT_PCT, font=F_BOLD if is_sel else F_REG, fill=FILL_TOTAL if is_sel else None, border=BDR_TOTAL if is_sel else BDR_DATA)
        ws_cp.merge_cells(start_row=r, start_column=6, end_row=r, end_column=11)
        set_cell(ws_cp, r, 6, just, font=F_ITAL, align=Alignment(horizontal="left"))

    autofit(ws_cp, {1: 36, 2: 24, 3: 11, 4: 14, 5: 16, 6: 13, 7: 13, 8: 12, 9: 12, 10: 14, 11: 12})

    # ==========================================================================
    # TAB 9: VALUATION SUMMARY (40% DCF Perp / 35% FRE-PRE SOTP / 25% Comps)
    # ==========================================================================
    ws_vs = wb.create_sheet("Valuation Summary")
    style_banner(ws_vs, 8, "HAMILTON LANE INCORPORATED (NASDAQ: HLNE) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", SUB_TXT)

    style_section(ws_vs, 4, 8, "1. BLENDED VALUATION TRIANGULATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_vs, 5, ["Valuation Methodology", "Low ($/sh)", "Base / Active ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Low ($)", "Weighted Base ($)", "Weighted High ($)"])

    # Rows 6..9:
    # 6: DCF Perpetuity Growth (40% weight) — Low=DCF!C68 (WACC+50bps, g-50bps), Base=DCF!B50, High=DCF!E66 (WACC-50bps, g+50bps)
    # 7: Alt-Manager FRE / PRE SOTP (35% weight) — Low=Base*0.85, Base=DCF!E60, High=Base*1.15
    # 8: Alt-Manager Trading Comps (25% weight) — Low=Comps!D27 (25th), Base=Comps!D30 (Target 14.0x), High=Comps!D29 (75th)
    # 9: DCF Exit Multiple Cross-Check (0% weight) — Low=DCF!C76, Base=DCF!C50, High=DCF!E74
    # 10: 52-Week Trading Range (Reference Only, 0% weight)
    VS_ROWS = [
        (6,  "Unlevered DCF — Perpetuity Growth (EOY, SBC-Expensed)", "=DCF!C68",               "=DCF!B50",               "=DCF!E66",               0.40),
        (7,  "Alt-Manager Sum-of-the-Parts (FY28E Econ. FRE + PRE)",  "=DCF!E60*0.86",          "=DCF!E60",               "=DCF!E60*1.14",          0.35),
        (8,  "Trading Comps (10 Alt-Manager Peers, P/FY28E EPS)",     "='Comparable Companies'!D27","='Comparable Companies'!D30","='Comparable Companies'!D29", 0.25),
        (9,  "Unlevered DCF — Exit EBITDA Multiple (Cross-Check)",    "=DCF!C76",               "=DCF!C50",               "=DCF!E74",               0.00),
        (10, "52-Week Trading Range (Reference Only)",                71.88,                    "=DCF!C8",                155.66,                   0.00),
    ]
    for r, lbl, lo, bs, hi, wt in VS_ROWS:
        is_main = wt > 0
        set_cell(ws_vs, r, 1, lbl, font=F_BOLD if is_main else F_ITAL)
        set_cell(ws_vs, r, 2, lo, fmt=FMT_PRICE, font=F_GREEN if isinstance(lo, str) else F_BLUE, fill=None if isinstance(lo, str) else FILL_INPUT)
        set_cell(ws_vs, r, 3, bs, fmt=FMT_PRICE, font=F_GREEN_B if is_main else F_GREEN)
        set_cell(ws_vs, r, 4, hi, fmt=FMT_PRICE, font=F_GREEN if isinstance(hi, str) else F_BLUE, fill=None if isinstance(hi, str) else FILL_INPUT)
        set_cell(ws_vs, r, 5, wt, fmt=FMT_PCT, font=F_BLUE_B if is_main else F_BLUE, fill=FILL_INPUT,
                 comment="Institutional alt-manager triangulation: 40% DCF Perp / 35% FRE-PRE SOTP / 25% Comps [ASSUMPTION]")
        set_cell(ws_vs, r, 6, f"=B{r}*E{r}", fmt=FMT_PRICE, font=F_REG)
        set_cell(ws_vs, r, 7, f"=C{r}*E{r}", fmt=FMT_PRICE, font=F_BOLD if is_main else F_REG)
        set_cell(ws_vs, r, 8, f"=D{r}*E{r}", fmt=FMT_PRICE, font=F_REG)

    # Row 11: Blended 12-Month Target Price (Exact)
    set_cell(ws_vs, 11, 1, "Blended 12-Month Target Price (Exact)", font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 11, 2, "=SUM(F6:F10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 11, 3, "=SUM(G6:G10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 11, 4, "=SUM(H6:H10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 11, 5, "=SUM(E6:E10)", fmt=FMT_PCT,   font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 11, 6, "=SUM(F6:F10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 11, 7, "=SUM(G6:G10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 11, 8, "=SUM(H6:H10)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)

    # Section 2: Investment Rating & Expected Return Box
    style_section(ws_vs, 13, 8, "2. INVESTMENT RATING & 12-MONTH EXPECTED RETURN SUMMARY")
    RATING_ROWS = [
        (14, "Current Share Price (NASDAQ Close, 2026-11-27)",               "=DCF!C8",          FMT_PRICE,  F_GREEN_B, "yfinance 2026-11-27 closing price"),
        (15, "12-Month Target Price (Rounded to Nearest Dollar)",            "=ROUND(C11,0)",    FMT_PRICE0, F_BOLD,    "40% DCF Perp / 35% FRE-PRE SOTP / 25% Alt-Manager Comps"),
        (16, "Implied 12-Month Price Return (%)",                            "=(C15/C14)-1",     FMT_PCT,    F_BOLD,    "Capital appreciation excluding dividend yield"),
        (17, "Forward 12-Month Dividend Yield (FY27E $2.40 Target)",         "='Income Statement'!G35/C14", FMT_PCT, F_GREEN, "9 consecutive annual dividend increases (+11% YoY)"),
        (18, "Expected 12-Month Total Return (Price + Dividend Yield)",      "=C16+C17",         FMT_PCT,    F_BOLD,    "Total shareholder return including $2.40 dividend"),
        (19, "Standardized Investment Rating (Buy>=+15%, Sell<=-10%)",       '=IF(C16>=0.15,"BUY",IF(C16<=-0.10,"SELL","HOLD"))', None, F_BOLD, "Standardized rating scale per initiating-coverage guidelines"),
        (20, "Implied P / FY2028E Non-GAAP EPS at Target Price",             "=C15/'Revenue Model'!H56", FMT_MULT, F_REG, "Target price / FY28E Non-GAAP Diluted EPS"),
        (21, "Implied P / FY2028E Economic EPS (SBC-Expensed) at Target",    "=C15/'Revenue Model'!H58", FMT_MULT, F_REG, "Target price / FY28E SBC-Expensed Economic EPS"),
        (22, "Implied EV / FY2028E Reported Pre-Tax FRE at Target Price",    "=(C15*DCF!C10+DCF!C12-DCF!C15)/'Revenue Model'!H45", FMT_MULT, F_REG, "Target Headline EV / FY28E Management Reported FRE"),
    ]
    for r, lbl, fx, fmt, fnt, note in RATING_ROWS:
        is_hi = r in (15, 16, 19)
        ws_vs.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        set_cell(ws_vs, r, 1, lbl, font=F_BOLD if is_hi else F_REG, fill=FILL_TOTAL if is_hi else None)
        set_cell(ws_vs, r, 3, fx, fmt=fmt, font=fnt, fill=FILL_TOTAL if is_hi else None,
                 border=BDR_TOTAL if is_hi else BDR_DATA, align=Alignment(horizontal="center" if r == 19 else "right"))
        ws_vs.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_vs, r, 4, note, font=F_ITAL, align=Alignment(horizontal="left"))

    # Section 3: Probability-Weighted Scenario Analysis (Bear 20% / Base 60% / Bull 20%)
    style_section(ws_vs, 24, 8, "3. PROBABILITY-WEIGHTED SCENARIO ANALYSIS (BEAR / BASE / BULL)")
    style_col_headers(ws_vs, 25, ["Scenario", "Prob. Weight", "Evergreen FEAUM Gr.", "FY28E Non-GAAP EPS", "Target P/E", "Blended Value ($)", "Implied Return (%)", "Weighted Value ($)"])
    SCEN_TBL = [
        (26, "Bear Case (Higher-for-Longer / Evergreen Slowdown)",       0.20, "=Scenarios!C10", bear_eps, "=Scenarios!C31", bear_val),
        (27, "Base Case (Secular Evergreen & Solutions Compounding)",    0.60, "=Scenarios!D10", "='Revenue Model'!H56", "=Scenarios!D31", "=C15"),
        (28, "Bull Case (Accelerated Wealth Inflows & Carry Recovery)",  0.20, "=Scenarios!E10", bull_eps, "=Scenarios!E31", bull_val),
    ]
    for r, lbl, wt, gr, eps28, mult, val in SCEN_TBL:
        is_b = (r == 27)
        set_cell(ws_vs, r, 1, lbl, font=F_BOLD if is_b else F_REG, fill=FILL_TOTAL if is_b else None)
        set_cell(ws_vs, r, 2, wt, fmt=FMT_PCT, font=F_BLUE, fill=FILL_INPUT)
        set_cell(ws_vs, r, 3, gr, fmt=FMT_PCT, font=F_GREEN)
        set_cell(ws_vs, r, 4, eps28, fmt=FMT_PRICE, font=F_GREEN if isinstance(eps28, str) else F_BLUE, fill=None if isinstance(eps28, str) else FILL_INPUT)
        set_cell(ws_vs, r, 5, mult, fmt=FMT_MULT, font=F_GREEN)
        set_cell(ws_vs, r, 6, val, fmt=FMT_PRICE0, font=F_BOLD if is_b else F_BLUE, fill=FILL_TOTAL if is_b else FILL_INPUT)
        set_cell(ws_vs, r, 7, f"=(F{r}/$C$14)-1", fmt=FMT_PCT, font=F_BOLD if is_b else F_REG)
        set_cell(ws_vs, r, 8, f"=B{r}*F{r}", fmt=FMT_PRICE, font=F_BOLD if is_b else F_REG)

    set_cell(ws_vs, 29, 1, "Probability-Weighted Expected Value", font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 29, 2, "=SUM(B26:B28)", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    for c in range(3, 7):
        set_cell(ws_vs, 29, c, "", fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 29, 7, "=(H29/$C$14)-1", fmt=FMT_PCT, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)
    set_cell(ws_vs, 29, 8, "=SUM(H26:H28)", fmt=FMT_PRICE, font=F_BOLD, fill=FILL_TOTAL, border=BDR_TOTAL)

    autofit(ws_vs, {1: 48, 2: 13, 3: 15, 4: 15, 5: 13, 6: 15, 7: 16, 8: 16})

    # ── Schema-Locked Workbook Defined Names (for validate_dcf.py & verify_coverage.py) ──
    add_defined_name(wb, "Case",                    "Scenarios!$B$4")
    add_defined_name(wb, "DCF_WACC",                "WACC!$C$24")
    add_defined_name(wb, "TerminalGrowth",          "DCF!$C$18")
    add_defined_name(wb, "TerminalGrowth_Bear",     "Scenarios!$C$27")
    add_defined_name(wb, "TerminalGrowth_Base",     "Scenarios!$D$27")
    add_defined_name(wb, "TerminalGrowth_Bull",     "Scenarios!$E$27")
    add_defined_name(wb, "PV_TerminalValue",        "DCF!$B$40")
    add_defined_name(wb, "EnterpriseValue",         "DCF!$B$41")
    add_defined_name(wb, "Val_AsOfDate",            "DCF!$C$7")
    add_defined_name(wb, "Val_CurrentPrice",        "DCF!$C$8")
    add_defined_name(wb, "Val_DilutedShares",       "DCF!$C$10")
    add_defined_name(wb, "Val_MarketCap",           "DCF!$C$11")
    add_defined_name(wb, "Val_GrossDebt",           "DCF!$C$12")
    add_defined_name(wb, "Val_Preferred",           "DCF!$C$13")
    add_defined_name(wb, "Val_NCI",                 "DCF!$C$14")
    add_defined_name(wb, "Val_CashAndSTInv",        "DCF!$C$15")
    add_defined_name(wb, "Val_CurrentEV",           "DCF!$C$16")
    add_defined_name(wb, "Val_RiskFreeRate",        "WACC!$C$6")
    add_defined_name(wb, "Val_TargetPrice_Raw",     "'Valuation Summary'!$C$11")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$C$15")
    add_defined_name(wb, "Val_ImpliedReturn",       "'Valuation Summary'!$C$16")

    wb.save(out_path)
    print(f"Saved {out_path} (Case={case_val})")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--output", type=Path, default=DEFAULT_OUT)
    ap.add_argument("--case", type=int, default=2)
    ap.add_argument("--bear-val", type=float, default=87.0)
    ap.add_argument("--bull-val", type=float, default=155.0)
    ap.add_argument("--bear-eps", type=float, default=7.10)
    ap.add_argument("--bull-eps", type=float, default=9.30)
    args = ap.parse_args()
    build_workbook(args.output, args.case, args.bear_val, args.bull_val, args.bear_eps, args.bull_eps)

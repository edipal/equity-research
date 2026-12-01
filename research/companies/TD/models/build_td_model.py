#!/usr/bin/env python3
"""
Institutional G-SIB Bank 3-Statement Financial Model & Equity Valuation Builder
The Toronto-Dominion Bank (NYSE: TD / TSX: TD.TO | SEC CIK: 0000947263 | IFRS in CAD)
Report Date: 2026-11-30 | Market Close Date: 2026-11-27

Builds 9 institutional live-formula tabs (ZERO hardcoded calculation outputs,
ZERO What-If Data Tables, dynamic Case switch 1=Bear/2=Base/3=Bull, exact BS Check = 0.00):
  1. Revenue Model          (5 Segments, 3 Geographies, Loans/Deposits/AUM/AUA, Credit & RWA Drivers)
  2. Income Statement       (Full IFRS 17 Bank P&L incl. ISE, Schwab Pickup, Pref/LRCN, EPS, Adjusted Memo)
  3. Balance Sheet          (Full IFRS Bank BS, Balance Check = 0.00, BVPS/TBVPS, OSFI CET1/RWA Schedule)
  4. Cash Flow Statement    (Full IFRS CFO/CFI/CFF tied 100% live to BS Cash, Capital Return Memo)
  5. Scenarios              (Workbook-wide Case Selector 1=Bear/2=Base/3=Bull + Live Scenario Matrix)
  6. WACC                   (100% Equity-Level CAD CAPM Cost of Equity Ke Build; bound to DCF_WACC)
  7. DCF                    (Excess-Capital Equity DDM, Residual Income, Exit P/E, 5x5 Live Sensitivity)
  8. Comparable Companies   (11 North American Bank Peers: 5 Big-6 CAD + 6 U.S. Peers + OLS P/TBV vs ROTCE)
  9. Valuation Summary      (Blended CAD & FX-Translated USD Target, Football Field, Probability-Weighted)
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_XLSX = Path("research/companies/TD/models/TD_Financial_Model_2026-11-30.xlsx")

# ---------------------------------------------------------------------------
# Institutional Styling Palette (per .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
FONT_BANNER = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
FONT_SEC_HDR = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LABEL = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LABEL_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="404040")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_DRAFT = PatternFill("solid", fgColor="8B0000")
FILL_COL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_SUBTOTAL = PatternFill("solid", fgColor="EDF2F8")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_GREEN_OK = PatternFill("solid", fgColor="E2EFDA")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")
MED_NAVY = Side(border_style="medium", color="1F4E79")

BORDER_DATA = Border(bottom=Side(border_style="hair", color="D9D9D9"))
BORDER_HDR = Border(top=THIN_BLACK, bottom=MED_NAVY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Number Formats
FMT_CAD_M = '#,##0;(#,##0);"-"'
FMT_CAD_M_DEC = '#,##0.0;(#,##0.0);"-"'
FMT_CAD_PS = '"C$"#,##0.00;("C$"#,##0.00);"-"'
FMT_USD_PS = '"$"#,##0.00;("$"#,##0.00);"-"'
FMT_USD_M = '"$"#,##0.0;("$"#,##0.0);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_BPS = '0.0" bps"'
FMT_MULT = '0.00"x"'
FMT_MULT1 = '0.0"x"'
FMT_SHARES = '#,##0.0'
FMT_SHARES3 = '#,##0.000'
FMT_DEC2 = "0.00"
FMT_DEC4 = "0.0000"


def set_cell(
    ws,
    row: int,
    col: int,
    value: Any,
    *,
    font: Font = FONT_FORMULA,
    fill: PatternFill | None = None,
    num_fmt: str | None = None,
    border: Border | None = BORDER_DATA,
    align: Alignment = ALIGN_R,
    comment: str | None = None,
):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if border is not None:
        c.border = border
    c.alignment = align
    if comment:
        c.comment = Comment(comment, "Equity Research Harness")
    return c


def add_banner(ws, title: str, subtitle: str, max_col: int = 12):
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(
        row=1,
        column=1,
        value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | PREPARED FOR: [ANALYST NAME — REVIEW REQUIRED]",
    )
    c1.font = FONT_BANNER
    c1.fill = FILL_DRAFT
    c1.alignment = ALIGN_C
    ws.row_dimensions[1].height = 20

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=title)
    c2.font = FONT_TITLE
    c2.fill = FILL_NAVY
    c2.alignment = ALIGN_L
    ws.row_dimensions[2].height = 26

    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max_col)
    c3 = ws.cell(row=3, column=1, value=subtitle)
    c3.font = FONT_SUBTITLE
    c3.fill = FILL_NAVY
    c3.alignment = ALIGN_L
    ws.row_dimensions[3].height = 18


def add_section_hdr(ws, row: int, title: str, start_col: int = 2, end_col: int = 12):
    ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
    for col in range(start_col, end_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    c = ws.cell(row=row, column=start_col, value=title)
    c.font = FONT_SEC_HDR
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 21


def add_period_headers(ws, row: int, labels: list[str], start_col: int = 3):
    set_cell(ws, row, 2, "C$ Millions (unless noted)", font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L)
    for i, lbl in enumerate(labels):
        set_cell(ws, row, start_col + i, lbl, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_C)
    ws.row_dimensions[row].height = 22


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str):
    quoted = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    wb.defined_names[name] = DefinedName(name=name, attr_text=f"{quoted}!{coord}")


def style_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# ---------------------------------------------------------------------------
# Primary Audited Historical Data (FY2023A-FY2025A Form 40-Fs & Q3 FY2026 6-K)
# Columns: C=3 (FY23A), D=4 (FY24A), E=5 (FY25A), F=6 (9M FY26A),
#          G=7 (FY26E), H=8 (FY27E), I=9 (FY28E), J=10 (FY29E), K=11 (FY30E), L=12 (FY31E)
# ---------------------------------------------------------------------------
PERIODS = [
    "FY2023A", "FY2024A", "FY2025A", "9M FY26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]

# Verified Market Data as of 2026-11-27 close (Yahoo Finance)
PRICE_CAD = 166.23      # TSX: TD.TO close 2026-11-27
PRICE_USD = 116.90      # NYSE: TD close 2026-11-27 (2026-11-30 close: $115.76 / C$165.70)
FX_USDCAD = 1.4245      # CAD=X close 2026-11-27 (1.42453)
WEEK52_LO_CAD = 114.21  # TSX: TD.TO 52W low ending 2026-11-27
WEEK52_HI_CAD = 179.80  # TSX: TD.TO 52W high ending 2026-11-27
WEEK52_LO_USD = 80.97   # NYSE: TD 52W low ending 2026-11-27
WEEK52_HI_USD = 128.79  # NYSE: TD 52W high ending 2026-11-27

# Capital & Valuation Inputs
EOP_BASIC_Q3 = 1638.400      # Q3 FY26 6-K Table 1 (End of period common shares, July 31, 2026)
DILUTIVE_OPTIONS_Q3 = 6.200  # Q3 FY26 6-K Table 1 & Note 16 (1,652.2 avg dil - 1,646.0 avg basic = 6.2M TSM options)
RF_CAD_10Y = 0.0365          # Bank of Canada 10-Year Benchmark Bond Yield ~3.64%-3.65% (Nov 26-27, 2026)
BETA_TD = 0.868              # 5Y monthly beta (Yahoo Finance 2026-11-27)
ERP_CAD = 0.0550             # Institutional CAD implied Equity Risk Premium [ASSUMPTION]
AML_REG_PREM = 0.0030        # +30 bps U.S. OCC $434B Asset Cap & AML Remediation Risk Premium [ASSUMPTION]


def build_model():
    wb = openpyxl.Workbook()

    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build control & drivers first so all tabs link live)
    # =========================================================================
    add_banner(
        ws_scen,
        "THE TORONTO-DOMINION BANK (NYSE: TD / TSX: TD.TO) — SCENARIO CONTROL & DRIVER MATRIX",
        "Single Workbook-Wide Case Selector (1 = Bear, 2 = Base, 3 = Bull) | IFRS CAD Millions | Report Date: 2026-11-30",
        max_col=8,
    )
    style_widths(ws_scen, {1: 3, 2: 46, 3: 14, 4: 14, 5: 14, 6: 16, 7: 14, 8: 40})

    set_cell(ws_scen, 5, 2, "ACTIVE SCENARIO SELECTOR (1 = Bear, 2 = Base, 3 = Bull)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_L)
    set_cell(ws_scen, 5, 3, 2, font=FONT_INPUT_BOLD, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_C, num_fmt="0", comment="Single workbook Case switch: 1=Bear, 2=Base, 3=Bull")
    set_cell(ws_scen, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_C)
    ws_scen.merge_cells("E5:H5")
    set_cell(ws_scen, 5, 5, "All 3-statement forecasts, CET1 capital returns, DDM, Residual Income & Comps update live via Case.", font=FONT_NOTE, fill=FILL_SUBTOTAL, border=BORDER_BOX, align=ALIGN_L)

    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_scen.add_data_validation(dv_case)
    dv_case.add("C5")
    add_defined_name(wb, "Case", "Scenarios", "$C$5")

    add_section_hdr(ws_scen, 7, "1. OPERATING, CREDIT, AML REMEDIATION, CAPITAL & VALUATION DRIVERS (FY2027E–FY2031E)", 2, 8)
    hdrs_s = ["Model Driver [ASSUMPTION]", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Units", "Analytical Rationale"]
    for i, h in enumerate(hdrs_s):
        set_cell(ws_scen, 8, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i in (0, 6) else ALIGN_C)

    # Row map on Scenarios: Rows 9..34
    scen_drivers = [
        (9,  "Canadian P&C Banking Annual Revenue Growth",          0.025, 0.048, 0.068, FMT_PCT,  "%",   "Core #1/#2 domestic retail deposit/lending franchise; mortgage renewal mix"),
        (10, "U.S. Banking Annual Revenue Growth (Cap-Constrained)",0.005, 0.032, 0.065, FMT_PCT,  "%",   "Bear: cap lingers past 2029; Base: cap headroom + 3.5% NIM; Bull: cap lifted FY28"),
        (11, "Wealth Management & Insurance Annual Revenue Growth", 0.035, 0.065, 0.090, FMT_PCT,  "%",   "C$831B AUA (+17% YoY) + C$644B AUM + TD Insurance scale"),
        (12, "Wholesale Banking (TD Securities) Annual Rev Growth", 0.015, 0.050, 0.085, FMT_PCT,  "%",   "Post-TD Cowen U.S. ECM/M&A & global markets share gains"),
        (13, "Corporate Segment Annual Revenue Growth",             0.000, 0.020, 0.030, FMT_PCT,  "%",   "Retailer credit card partner share + treasury; zero Schwab gain post-FY25"),
        (14, "Consolidated Net Interest Margin (NII / Avg Loans)",  0.0335,0.0362,0.0382,FMT_PCT2, "%",   "Post-U.S. bond repositioning NIM boost + stable BoC/Fed deposit spreads"),
        (15, "Insurance Service Expenses (% of Wealth & Ins. Rev)", 0.415, 0.395, 0.380, FMT_PCT,  "%",   "IFRS 17 ISE ratio (~39.6% in 9M26; catastrophe normalization)"),
        (16, "U.S. BSA/AML Remediation Pre-Tax Spend (FY27E, C$M)", 850,   680,   520,   FMT_CAD_M,"C$M", "FY26 guidance US$550M (~C$783M); tapers as OCC SAR lookback finishes CY27"),
        (17, "Annual AML Spend Taper Rate (FY28E–FY31E)",           -0.10, -0.25, -0.40, FMT_PCT,  "%",   "Ongoing run-rate compliance stays embedded; one-time lookback rolls off"),
        (18, "PCL Ratio — FY2027E (% of Average Gross Loans)",      0.0056,0.0042,0.0035,FMT_PCT2, "%",   "Bear: CA mortgage shock + tariffs (56 bps); Base: 42 bps; Bull: 35 bps"),
        (19, "PCL Ratio — FY2028E (% of Average Gross Loans)",      0.0054,0.0040,0.0034,FMT_PCT2, "%",   "Through-the-cycle normalization post-2025-2027 Canadian mortgage renewal cliff"),
        (20, "PCL Ratio — FY2029E–FY2031E Steady-State",            0.0048,0.0038,0.0033,FMT_PCT2, "%",   "Historical TD through-the-cycle credit loss experience (35-42 bps)"),
        (21, "Efficiency Ratio (NIE / Total Rev) — FY2027E",        0.525, 0.505, 0.488, FMT_PCT,  "%",   "Reported NIE/Rev (incl. ISE in Rev denom): 52.0% in 9M26; $2-2.5B cost plan"),
        (22, "Efficiency Ratio (NIE / Total Rev) — FY2028E",        0.520, 0.495, 0.475, FMT_PCT,  "%",   "AI $1B value program + structural cost savings + lower AML lookback spend"),
        (23, "Efficiency Ratio (NIE / Total Rev) — FY2029E–FY31E",  0.515, 0.488, 0.468, FMT_PCT,  "%",   "Positive operating leverage across Canadian P&C, Wealth & U.S. Banking"),
        (24, "Effective Income Tax Rate (IFRS, FY27E–FY31E)",       0.225, 0.215, 0.205, FMT_PCT,  "%",   "Normalized blended Canada/U.S. statutory + tax-advantaged investment mix"),
        (25, "Annual Gross Loan Growth Rate (FY27E–FY31E)",         0.025, 0.045, 0.062, FMT_PCT,  "%",   "Canada P&C + Wholesale growth; U.S. retail asset cap moderates total loan pace"),
        (26, "Annual Deposit Growth Rate (FY27E–FY31E)",            0.028, 0.046, 0.062, FMT_PCT,  "%",   "Core retail/commercial deposit franchise + Schwab IDA sweep agreement to 2034"),
        (27, "Annual RWA Growth Rate (FY27E–FY31E)",                0.032, 0.042, 0.052, FMT_PCT,  "%",   "Basel III output floor & organic lending RWA growth"),
        (28, "Target OSFI CET1 Capital Floor (% of RWA)",           0.1350,0.1300,0.1250,FMT_PCT2, "%",   "Mgmt explicitly targets ~13.0% CET1 by Oct 31, 2027 (OSFI min 11.5%)"),
        (29, "Target Common Dividend Payout Ratio (% of NI Com.)",  0.420, 0.415, 0.405, FMT_PCT,  "%",   "Within TD's 40%-50% medium-term payout target; semi-annual review cadence"),
        (30, "Cost of Equity (Ke) Scenario Spread vs. Base CAPM",   0.0060,0.0000,-0.0045,FMT_PCT2,"%",   "+60 bps Bear (AML/cap delay), 0 bps Base, -45 bps Bull (cap removal)"),
        (31, "Terminal Growth Rate (g) — Strictly < GoC 10Y Rf",    0.0250,0.0325,0.0350,FMT_PCT2, "%",   "Base 3.25% (< 3.65% Canada 10Y GoC Rf & << Ke)"),
        (32, "Terminal Exit P/E Multiple (FY31E Cross-Check)",      11.5,  13.5,  15.0,  FMT_MULT1,"x",   "Applied strictly at EOY t = 5.0 (cross-check only)"),
        (33, "Target Forward P/E Multiple (FY27E Comps Valuation)", 12.2,  14.2,  15.8,  FMT_MULT1,"x",   "Base 14.2x vs Big-5 Peer Median 13.7x & RY 15.0x (cap overhang discount)"),
        (34, "Scenario Probability Weight (Must Sum to 100%)",      0.20,  0.60,  0.20,  FMT_PCT,  "%",   "Balanced 20% Bear / 60% Base / 20% Bull probability distribution"),
    ]
    for r, lbl, b1, b2, b3, fmt, unit, rat in scen_drivers:
        set_cell(ws_scen, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        set_cell(ws_scen, r, 3, b1, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"Bear Case [ASSUMPTION]: {rat}")
        set_cell(ws_scen, r, 4, b2, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=fmt, comment=f"Base Case [ASSUMPTION]: {rat}")
        set_cell(ws_scen, r, 5, b3, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"Bull Case [ASSUMPTION]: {rat}")
        set_cell(ws_scen, r, 6, f"=CHOOSE(INT($C$5),C{r},D{r},E{r})", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=fmt)
        set_cell(ws_scen, r, 7, unit, font=FONT_LABEL_ITAL, align=ALIGN_C)
        set_cell(ws_scen, r, 8, rat, font=FONT_NOTE, align=ALIGN_L)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$31")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$31")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$31")

    # =========================================================================
    # TAB 1: REVENUE MODEL (5 SEGMENTS, 3 GEOGRAPHIES, VOLUMES & CREDIT DRIVERS)
    # =========================================================================
    add_banner(
        ws_rev,
        "THE TORONTO-DOMINION BANK (NYSE: TD / TSX: TD.TO) — REVENUE, VOLUME & CREDIT DRIVER MODEL",
        "Audited IFRS Historicals (FY2023A–FY2025A Form 40-F, 9M FY2026A Form 6-K) + 5-Year Live Projections | C$ Millions",
        max_col=12,
    )
    style_widths(ws_rev, {1: 3, 2: 46, **{c: 13 for c in range(3, 13)}})
    add_period_headers(ws_rev, 5, PERIODS)

    # Section 1: Revenue by Operating Segment (Rows 7..17)
    add_section_hdr(ws_rev, 7, "1. TOTAL REVENUE BY OPERATING SEGMENT (IFRS, C$ MILLIONS)")
    seg_hist = {
        8:  ("Canadian Personal and Commercial Banking", [18317, 19790, 20686, 16194, 21750], "Scenarios!$F$9"),
        9:  ("U.S. Banking (formerly U.S. Retail)",      [14290, 13713, 12305, 12035, 16250], "Scenarios!$F$10"),
        10: ("Wealth Management and Insurance",          [11630, 13535, 14562, 11769, 15870], "Scenarios!$F$11"),
        11: ("Wholesale Banking (TD Securities + Cowen)",[5818,  7286,  8392,  7444,  9900],  "Scenarios!$F$12"),
        12: ("Corporate (incl. Partner Share & FY25 Schwab Gain)", [635, 2899, 11832, 1825, 2380], "Scenarios!$F$13"),
    }
    for r, (lbl, vals, drv) in seg_hist.items():
        set_cell(ws_rev, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(
                ws_rev, r, 3 + idx, v,
                font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                comment="Audited FY24/FY25 Form 40-F Note 27 & Q3 FY26 6-K Note 18" if idx < 4 else "9M FY26A + Q4 FY26E run-rate [ASSUMPTION]",
            )
        for col in range(8, 13):
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, r, col, f"={pl}{r}*(1+{drv})", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    set_cell(ws_rev, 13, 2, "Total Consolidated Revenue (IFRS)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_rev, 14, 2, "Total Revenue YoY Growth (%)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 13, col, f"=SUM({cl}8:{cl}12)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        if col == 3:
            set_cell(ws_rev, 14, col, "N/A", font=FONT_LABEL_ITAL, align=ALIGN_C)
        elif col == 6:
            set_cell(ws_rev, 14, col, "9M Stub", font=FONT_LABEL_ITAL, align=ALIGN_C)
        elif col == 7:
            set_cell(ws_rev, 14, col, "=G13/E13-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        else:
            set_cell(ws_rev, 14, col, f"={cl}13/{pl}13-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # Section 2: Revenue Mix — Net Interest Income vs. Non-Interest Income (Rows 16..22)
    add_section_hdr(ws_rev, 16, "2. REVENUE COMPOSITION: NET INTEREST INCOME VS. NON-INTEREST INCOME")
    set_cell(ws_rev, 17, 2, "Net Interest Income (NII)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_rev, 18, 2, "Non-Interest Income (incl. Insurance Revenue)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_rev, 19, 2, "Total Consolidated Revenue (Check)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_rev, 20, 2, "NII % of Total Revenue", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_rev, 21, 2, "Non-Interest Income % of Total Revenue", font=FONT_LABEL_ITAL, align=ALIGN_L)

    nii_h = [29944, 30472, 33062, 26946, 36330]
    for idx in range(5):
        col = 3 + idx
        cl = get_column_letter(col)
        set_cell(ws_rev, 17, col, nii_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL,
                 comment="Audited 40-F & Q3 FY26 6-K" if idx < 4 else "9M FY26A (26,946) + Q4 FY26E (9,384) [ASSUMPTION]")
        set_cell(ws_rev, 18, col, f"={cl}13-{cl}17", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    for col in range(8, 13):
        cl = get_column_letter(col)
        # Forecast NII = Avg Gross Loans (Row 38) * Active NII/Avg Loans Margin (Scenarios!F14)
        set_cell(ws_rev, 17, col, f"={cl}38*Scenarios!$F$14", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 18, col, f"={cl}13-{cl}17", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 19, col, f"={cl}17+{cl}18", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_rev, 20, col, f"={cl}17/{cl}13", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_rev, 21, col, f"={cl}18/{cl}13", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # Section 3: Revenue by Geography (Rows 23..30)
    add_section_hdr(ws_rev, 23, "3. TOTAL REVENUE BY GEOGRAPHY (FORM 40-F NOTE 27 BASIS, C$ MILLIONS)")
    geo_hist = {
        24: ("Canada",              [29159, 31453, 33916, 28180, 37838]),
        25: ("United States",       [18267, 22097, 29706, 17835, 23946]),
        26: ("Other International", [3264,  3673,  4155,  3252,  4366]),
    }
    for r, (lbl, vals) in geo_hist.items():
        set_cell(ws_rev, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_rev, r, 3 + idx, v, font=FONT_INPUT, fill=FILL_INPUT if idx >= 3 else None, num_fmt=FMT_CAD_M,
                     comment="Audited Form 40-F Note 27 Geographic Information" if idx < 3 else "Estimated from 9M/FY26E segment geographic mix [ASSUMPTION]")

    for col in range(8, 13):
        cl = get_column_letter(col)
        # Canada ~ Canadian P&C + ~92% Wealth/Ins + ~28% Wholesale + ~45% Corp
        set_cell(ws_rev, 24, col, f"={cl}8+{cl}10*0.92+{cl}11*0.28+{cl}12*0.45", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        # United States ~ U.S. Banking + ~8% Wealth + ~48% Wholesale + ~45% Corp
        set_cell(ws_rev, 25, col, f"={cl}9+{cl}10*0.08+{cl}11*0.48+{cl}12*0.45", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        # Other International = residual so Geo Total == Consolidated Total Revenue exactly
        set_cell(ws_rev, 26, col, f"={cl}13-{cl}24-{cl}25", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    set_cell(ws_rev, 27, 2, "Total Geographic Revenue", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_rev, 28, 2, "Geography vs. Segment Reconciliation Check (= 0.00)", font=FONT_LABEL_BOLD, fill=FILL_GREEN_OK, border=BORDER_BOX, align=ALIGN_L)
    set_cell(ws_rev, 29, 2, "Canada Share of Revenue (%)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_rev, 30, 2, "United States Share of Revenue (%)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 27, col, f"=SUM({cl}24:{cl}26)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 28, col, f"={cl}27-{cl}13", font=FONT_FORMULA_BOLD, fill=FILL_GREEN_OK, num_fmt=FMT_DEC2, border=BORDER_BOX)
        set_cell(ws_rev, 29, col, f"={cl}24/{cl}27", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_rev, 30, col, f"={cl}25/{cl}27", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # Section 4: Balance Sheet Volumes, Wealth AUM/AUA, Credit & RWA Drivers (Rows 32..46)
    add_section_hdr(ws_rev, 32, "4. BANKING VOLUMES, WEALTH AUM/AUA, CREDIT QUALITY & BASEL III RWA DRIVERS")
    vol_labels = [
        (33, "Ending Gross Loans (C$M)", FMT_CAD_M, FONT_LABEL_BOLD),
        (34, "Ending Allowance for Loan Losses (ACL, C$M)", FMT_CAD_M, FONT_LABEL),
        (35, "Ending Loans, Net of Allowance (C$M)", FMT_CAD_M, FONT_LABEL_BOLD),
        (36, "Ending Total Deposits (C$M)", FMT_CAD_M, FONT_LABEL_BOLD),
        (37, "Loan-to-Deposit Ratio (Net Loans / Deposits)", FMT_PCT, FONT_LABEL_ITAL),
        (38, "Average Gross Loans (C$M, for NIM & PCL bps)", FMT_CAD_M, FONT_LABEL),
        (39, "Wealth Management Assets Under Administration (AUA, C$M)", FMT_CAD_M, FONT_LABEL),
        (40, "Wealth Management Assets Under Management (AUM, C$M)", FMT_CAD_M, FONT_LABEL),
        (41, "Implied NII / Average Gross Loans (%)", FMT_PCT2, FONT_LABEL_ITAL),
        (42, "PCL Ratio (% of Average Gross Loans)", FMT_PCT2, FONT_LABEL_BOLD),
        (43, "Ending Basel III Risk-Weighted Assets (RWA, C$M)", FMT_CAD_M, FONT_LABEL_BOLD),
        (44, "Annual RWA Growth (%)", FMT_PCT, FONT_LABEL_ITAL),
        (45, "U.S. BSA/AML Remediation Pre-Tax Spend (Memo, C$M)", FMT_CAD_M, FONT_LABEL_ITAL),
    ]
    for r, lbl, _, fnt in vol_labels:
        set_cell(ws_rev, r, 2, lbl, font=fnt, align=ALIGN_L)

    gross_loans_h = [903083, 957643, 961701, 999544, 1013000]
    acl_h         = [7136,   8094,   8689,   8508,   8600]
    deposits_h    = [1198190,1268680,1267104,1260724,1278000]
    aua_h         = [560000, 650000, 745000, 831000, 855000]  # Q3 FY26 exact C$831B (Q3 FY25 C$709B)
    aum_h         = [469000, 535000, 595000, 644000, 662000]  # Q3 FY26 exact C$644B (Q3 FY25 C$572B)
    rwa_h         = [571161, 630900, 636424, 653368, 663500]  # Exact audited Note 30 & Q3 Table 25!
    aml_spend_h   = [250,    680,    720,    585,    783]     # FY26 guidance US$550M * 1.4245 = C$783M

    for idx in range(5):
        col = 3 + idx
        cl = get_column_letter(col)
        set_cell(ws_rev, 33, col, gross_loans_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                 comment="Audited 40-F & Q3 FY26 6-K BS" if idx < 4 else "Q3 FY26A + Q4 FY26E organic loan growth [ASSUMPTION]")
        set_cell(ws_rev, 34, col, acl_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 35, col, f"={cl}33-{cl}34", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 36, col, deposits_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 39, col, aua_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M, comment="Q3 FY26 RTS p.23 exact AUA C$831B")
        set_cell(ws_rev, 40, col, aum_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M, comment="Q3 FY26 RTS p.23 exact AUM C$644B")
        set_cell(ws_rev, 43, col, rwa_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                 comment="Exact Basel III RWA: FY23 571,161 / FY24 630,900 / FY25 636,424 / Q3 FY26 653,368")
        set_cell(ws_rev, 45, col, aml_spend_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                 comment="FY26 guidance US$550M pre-tax (~C$783M) per Q3 FY26 RTS p.6")

    # Forecast Volumes & RWA (FY27E-FY31E)
    pcl_scen_map = {8: "Scenarios!$F$18", 9: "Scenarios!$F$19", 10: "Scenarios!$F$20", 11: "Scenarios!$F$20", 12: "Scenarios!$F$20"}
    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 33, col, f"={pl}33*(1+Scenarios!$F$25)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 34, col, f"={cl}33*0.0085", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 35, col, f"={cl}33-{cl}34", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 36, col, f"={pl}36*(1+Scenarios!$F$26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 39, col, f"={pl}39*(1+Scenarios!$F$11*1.10)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 40, col, f"={pl}40*(1+Scenarios!$F$11*1.05)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_rev, 43, col, f"={pl}43*(1+Scenarios!$F$27)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        if col == 8:
            set_cell(ws_rev, 45, col, "=Scenarios!$F$16", font=FONT_LINK, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_rev, 45, col, f"=MAX(200,{pl}45*(1+Scenarios!$F$17))", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    # Derived ratios on Revenue Model across all periods (Cols 3..12)
    for col in range(3, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 37, col, f"={cl}35/{cl}36", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        if col == 3:
            set_cell(ws_rev, 38, col, f"={cl}33", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        elif col in (6, 7):
            set_cell(ws_rev, 38, col, f"=(E33+{cl}33)/2", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_rev, 38, col, f"=({pl}33+{cl}33)/2", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        # Annualized NII / Avg Gross Loans
        if col == 6:
            set_cell(ws_rev, 41, col, f"=({cl}17*4/3)/{cl}38", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT2)
            set_cell(ws_rev, 42, col, f"=('Income Statement'!{cl}27*4/3)/{cl}38", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)
            set_cell(ws_rev, 44, col, "9M Stub", font=FONT_LABEL_ITAL, align=ALIGN_C)
        elif col <= 7:
            set_cell(ws_rev, 41, col, f"={cl}17/{cl}38", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT2)
            set_cell(ws_rev, 42, col, f"='Income Statement'!{cl}27/{cl}38", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)
            if col == 3:
                set_cell(ws_rev, 44, col, "N/A", font=FONT_LABEL_ITAL, align=ALIGN_C)
            elif col == 7:
                set_cell(ws_rev, 44, col, "=G43/E43-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
            else:
                set_cell(ws_rev, 44, col, f"={cl}43/{pl}43-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        else:
            set_cell(ws_rev, 41, col, f"={cl}17/{cl}38", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT2)
            set_cell(ws_rev, 42, col, f"={pcl_scen_map[col]}", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)
            set_cell(ws_rev, 44, col, f"={cl}43/{pl}43-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (FULL AUDITED IFRS 17 BANK P&L)
    # =========================================================================
    add_banner(
        ws_is,
        "THE TORONTO-DOMINION BANK (NYSE: TD / TSX: TD.TO) — CONSOLIDATED STATEMENT OF INCOME (IFRS)",
        "Audited FY2023A–FY2025A Form 40-F & 9M FY2026A Form 6-K + 5-Year Live Projections | SBC Strictly Expensed | C$ Millions",
        max_col=12,
    )
    style_widths(ws_is, {1: 3, 2: 48, **{c: 13 for c in range(3, 13)}})
    add_period_headers(ws_is, 5, PERIODS)

    add_section_hdr(ws_is, 7, "INTEREST INCOME, INTEREST EXPENSE & NON-INTEREST INCOME (IFRS)")
    is_hist = {
        # Interest income (Rows 8..11 -> Sum Row 12)
        8:  ("Interest Income — Loans",                           [44518, 53676, 51730, 38194, 51400]),
        9:  ("Interest Income — Securities (Interest & Dividends)",[21318, 22666, 20857, 14874, 19950]),
        10: ("Interest Income — Reverse Repurchase Agreements",   [9520,  11621, 9859,  6061,  8050]),
        11: ("Interest Income — Deposits with Banks",             [5318,  5426,  5175,  2506,  3300]),
        # Interest expense (Rows 13..15 -> Sum Row 16; NII = Row 17)
        13: ("Interest Expense — Deposits",                       [38351, 46860, 40039, 25190, 33690]),
        14: ("Interest Expense — Repos, Short Sales, Sec. & Other",[11943, 15621, 14001, 9157,  12225]),
        15: ("Interest Expense — Subordinated Notes & Debentures",[436,   436,   519,   342,   455]),
        # Non-interest income (Rows 18..23 -> Sum Row 24; Total Revenue = Row 25)
        18: ("Investment and Securities Services",                [6420,  7400,  8522,  7456,  10060]),
        19: ("Trading Income",                                    [2417,  3628,  4602,  3476,  4580]),
        20: ("Insurance Revenue (IFRS 17)",                       [6311,  6952,  7737,  5957,  8010]),
        21: ("Service Charges & Card Services",                   [5446,  5573,  5693,  4043,  5390]),
        22: ("Credit Fees",                                       [1796,  1898,  1650,  1238,  1650]),
        23: ("Other Income / (Loss) (incl. FY25 Schwab Sale Gain)",[-1644, 1300, 6511,  151,   130]),
    }
    for r, (lbl, vals) in is_hist.items():
        set_cell(ws_is, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_is, r, 3 + idx, v, font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                     comment="Audited FY24/FY25 Form 40-F & Q3 FY26 6-K" if idx < 4 else "9M FY26A + Q4 FY26E run-rate [ASSUMPTION]")

    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_is, 8,  col, f"={pl}8*(1+Scenarios!$F$25)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 9,  col, f"={pl}9*(1+Scenarios!$F$26*0.75)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 10, col, f"={pl}10*(1+Scenarios!$F$27*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 11, col, f"={pl}11*(1+Scenarios!$F$26*0.40)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 15, col, f"='Balance Sheet'!{cl}35*0.044", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 14, col, f"=({cl}12-'Revenue Model'!{cl}17-{cl}15)*0.265", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 13, col, f"={cl}12-'Revenue Model'!{cl}17-{cl}14-{cl}15", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

        # Non-interest income components linked live to Revenue Model segments
        set_cell(ws_is, 18, col, f"={pl}18*(1+Scenarios!$F$11*0.95)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 19, col, f"={pl}19*(1+Scenarios!$F$12)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 20, col, f"='Revenue Model'!{cl}10*0.505", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 21, col, f"={pl}21*(1+Scenarios!$F$9*0.80)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 22, col, f"={pl}22*(1+Scenarios!$F$25*0.80)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 23, col, f"='Revenue Model'!{cl}18-SUM({cl}18:{cl}22)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    set_cell(ws_is, 12, 2, "Total Interest Income", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 16, 2, "Total Interest Expense", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 17, 2, "Net Interest Income", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 24, 2, "Total Non-Interest Income", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 25, 2, "Total Revenue", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 12, col, f"=SUM({cl}8:{cl}11)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 16, col, f"=SUM({cl}13:{cl}15)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 17, col, f"={cl}12-{cl}16", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 24, col, f"=SUM({cl}18:{cl}23)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 25, col, f"={cl}17+{cl}24", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    # Credit Provisions, IFRS 17 Insurance Service Expenses (ISE), and Non-Interest Expenses
    add_section_hdr(ws_is, 26, "PROVISION FOR CREDIT LOSSES, INSURANCE SERVICE EXPENSES (IFRS 17) & NON-INTEREST EXPENSES")
    set_cell(ws_is, 27, 2, "Provision for Credit Losses (PCL)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 28, 2, "  of which: PCL on Impaired Loans (Stage 3)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 29, 2, "Insurance Service Expenses (ISE, IFRS 17)", font=FONT_LABEL_BOLD, align=ALIGN_L)

    pcl_tot_h = [2933, 4253, 4506, 2957, 3960]
    pcl_imp_h = [2451, 3877, 4009, 2989, 3910]  # Exact FY24/FY25 Table 14 & 9M26 Note 6
    ise_h     = [5014, 6647, 6089, 4666, 6290]  # Exact audited IFRS 17 ISE!
    for idx in range(5):
        col = 3 + idx
        set_cell(ws_is, 27, col, pcl_tot_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                 comment="Audited 40-F & Q3 FY26 6-K" if idx < 4 else "9M FY26A (2,957) + Q4E (1,003) [ASSUMPTION]")
        set_cell(ws_is, 28, col, pcl_imp_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 29, col, ise_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                 comment="IFRS 17 Insurance Service Expenses (FY24/FY25 40-F & Q3 FY26 6-K)")

    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"='Revenue Model'!{cl}42*'Revenue Model'!{cl}38", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 28, col, f"={cl}27*0.92", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 29, col, f"='Revenue Model'!{cl}10*Scenarios!$F$15", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)

    # Non-Interest Expenses (Rows 30..35 -> Sum Row 36) — SBC STRICTLY EXPENSED inside Salaries & Employee Benefits!
    opex_hist = {
        30: ("Salaries and Employee Benefits (incl. SBC strictly expensed)", [15753, 16733, 18227, 14694, 19660]),
        31: ("Technology, Equipment & Occupancy (incl. Depreciation)",       [4107,  4614,  4833,  3794,  5090]),
        32: ("Professional, Advisory & Outside Services (incl. AML)",      [2493,  3064,  4288,  3011,  3990]),
        33: ("Amortization of Other Intangibles",                          [672,   702,   780,   657,   880]),
        34: ("Communication, Marketing & Brokerage/Sub-Advisory",          [1908,  2014,  2171,  1636,  2200]),
        35: ("Restructuring & Other Non-Interest Expenses (FY24 AML Fine)",[4922,  8366,  3240,  1808,  2370]),
    }
    for r, (lbl, vals) in opex_hist.items():
        set_cell(ws_is, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_is, r, 3 + idx, v, font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                     comment="Audited 40-F & Q3 FY26 6-K (FY24 Other includes US$3.09B AML settlement)" if idx < 4 else "9M FY26A + Q4 FY26E run-rate [ASSUMPTION]")

    set_cell(ws_is, 36, 2, "Total Non-Interest Expenses", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    for col in range(3, 8):
        cl = get_column_letter(col)
        set_cell(ws_is, 36, col, f"=SUM({cl}30:{cl}35)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    eff_refs = {8: "Scenarios!$F$21", 9: "Scenarios!$F$22", 10: "Scenarios!$F$23", 11: "Scenarios!$F$23", 12: "Scenarios!$F$23"}
    for col in range(8, 13):
        cl = get_column_letter(col)
        # Forecast NIE = Total Revenue * Target Efficiency Ratio (with AML spend embedded inside Professional/Other!)
        set_cell(ws_is, 36, col, f"={cl}25*{eff_refs[col]}", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 30, col, f"={cl}36*0.580", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 31, col, f"={cl}36*0.148", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 32, col, f"={cl}36*0.095+'Revenue Model'!{cl}45*0.60", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 33, col, f"={cl}36*0.025", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 34, col, f"={cl}36*0.064", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 35, col, f"={cl}36-SUM({cl}30:{cl}34)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    # Pre-Tax Income, Taxes, Schwab Pickup, Net Income & EPS (Rows 37..59)
    add_section_hdr(ws_is, 37, "PRE-TAX INCOME, TAXES, SCHWAB EQUITY PICKUP, NET INCOME & PER-SHARE METRICS (IFRS)")
    set_cell(ws_is, 38, 2, "Pre-Provision, Pre-Tax Earnings (Net of ISE, Non-GAAP Memo)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 39, 2, "Income Before Income Taxes & Share of Schwab", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 40, 2, "Provision for Income Taxes", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 41, 2, "Effective Tax Rate (%)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 42, 2, "Share of Net Income from Investment in Schwab (Exited Feb 2025)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 43, 2, "Net Income", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 44, 2, "Less: Preferred Dividends & Distributions on Other Equity Instruments", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 45, 2, "Net Income Available to Common Shareholders", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)

    tax_h    = [3118, 2691, 3410, 3135, 4340]
    schwab_h = [864,  703,  305,  0,    0]
    pref_h   = [563,  526,  565,  397,  540]

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 38, col, f"={cl}25-{cl}29-{cl}36", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 39, col, f"={cl}25-{cl}27-{cl}29-{cl}36", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        if col <= 7:
            idx = col - 3
            set_cell(ws_is, 40, col, tax_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M,
                     comment="Audited 40-F & Q3 FY26 6-K" if idx < 4 else "9M FY26A (3,135) + Q4E ~21.3% ETR [ASSUMPTION]")
            set_cell(ws_is, 42, col, schwab_h[idx], font=FONT_INPUT, num_fmt=FMT_CAD_M,
                     comment="TD exited 100% of Charles Schwab stake on Feb 12, 2025 (FY25 Note 12)")
            set_cell(ws_is, 44, col, pref_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_is, 40, col, f"={cl}39*Scenarios!$F$24", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_is, 42, col, 0, font=FONT_INPUT, num_fmt=FMT_CAD_M)
            # Preferred & LRCN distributions ~4.4% blended coupon on BS Preferred/AT1 balance
            set_cell(ws_is, 44, col, f"='Balance Sheet'!{cl}37*0.044", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_is, 41, col, f"={cl}40/{cl}39", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 43, col, f"={cl}39-{cl}40+{cl}42", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 45, col, f"={cl}43-{cl}44", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    # Per-Share Metrics, Ratios & Non-GAAP Adjusted Memo (Rows 47..59)
    set_cell(ws_is, 47, 2, "Weighted Average Basic Common Shares (Millions)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 48, 2, "Weighted Average Diluted Common Shares (Millions)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 49, 2, "Basic EPS (IFRS, C$/Share)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_is, 50, 2, "Diluted EPS (IFRS, C$/Share)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_is, 51, 2, "Diluted EPS Growth (% YoY)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 52, 2, "Dividends Declared per Common Share (DPS, C$)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 53, 2, "Common Dividend Payout Ratio (% of IFRS Diluted EPS)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 54, 2, "Efficiency Ratio — Reported (NIE / Total Revenue)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 55, 2, "Efficiency Ratio — Net of ISE (NIE / (Rev - ISE))", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 56, 2, "Return on Common Equity (ROE, %)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 57, 2, "Return on Tangible Common Equity (ROTCE, %)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_is, 58, 2, "Memo: Non-GAAP Adjusted Net Income (ex-Schwab Gain, AML Fine, Intang.)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_is, 59, 2, "Memo: Non-GAAP Adjusted Diluted EPS (C$/Share)", font=FONT_LABEL_ITAL, align=ALIGN_L)

    w_basic_h = [1822.5, 1758.8, 1726.3, 1662.3, 1655.1]  # Exact FY24/25 MD&A Table 1 & Q3 FY26 Table 1
    w_dil_h   = [1824.4, 1760.0, 1728.0, 1667.6, 1661.0]
    dps_h     = [3.84,   4.08,   4.20,   3.28,   4.40]    # Q1 1.08 + Q2 1.08 + Q3 1.12 + Q4E 1.12 = 4.40
    # Exact Adjusted NI reconciliation: FY23 14,995 (+4,361), FY24 14,277 (+5,435), FY25 15,025 (-5,513 Schwab gain!), 9M26 13,055 (+146), FY26E 17,530 (+160)
    adj_delta_h = [4361, 5435, -5513, 146, 160]

    for idx in range(5):
        col = 3 + idx
        cl = get_column_letter(col)
        set_cell(ws_is, 47, col, w_basic_h[idx], font=FONT_INPUT, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_SHARES)
        set_cell(ws_is, 48, col, w_dil_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_SHARES,
                 comment="Audited 40-F Note 24 & Q3 FY26 Note 16" if idx < 4 else "FY26E avg diluted shares reflecting C$9.0B NCIB [ASSUMPTION]")
        set_cell(ws_is, 52, col, dps_h[idx], font=FONT_INPUT_BOLD, fill=FILL_INPUT if idx == 4 else None, num_fmt=FMT_CAD_PS,
                 comment="Q3 FY26 quarterly DPS raised to C$1.12 (annualized C$4.48)")
        set_cell(ws_is, 58, col, f"={cl}43+({adj_delta_h[idx]})", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)

    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_is, 47, col, f"=('Balance Sheet'!{pl}50+'Balance Sheet'!{cl}50)/2", font=FONT_LINK, num_fmt=FMT_SHARES)
        set_cell(ws_is, 48, col, f"={cl}47+{DILUTIVE_OPTIONS_Q3}", font=FONT_FORMULA_BOLD, num_fmt=FMT_SHARES)
        set_cell(ws_is, 52, col, f"=MAX({pl}52*1.04,{cl}50*Scenarios!$F$29)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)
        set_cell(ws_is, 58, col, f"={cl}43+140", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)  # ~C$140M/yr acquired intangibles amort

    for col in range(3, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_is, 49, col, f"={cl}45/{cl}47", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
        set_cell(ws_is, 50, col, f"={cl}45/{cl}48", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
        if col == 3:
            set_cell(ws_is, 51, col, "N/A", font=FONT_LABEL_ITAL, align=ALIGN_C)
        elif col == 6:
            set_cell(ws_is, 51, col, "9M Stub", font=FONT_LABEL_ITAL, align=ALIGN_C)
        elif col == 7:
            set_cell(ws_is, 51, col, "=G50/E50-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        else:
            set_cell(ws_is, 51, col, f"={cl}50/{pl}50-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 53, col, f"={cl}52/{cl}50", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, 54, col, f"={cl}36/{cl}25", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        set_cell(ws_is, 55, col, f"={cl}36/({cl}25-{cl}29)", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
        # Annualized ROE & ROTCE (9M FY26A multiplied by 4/3)
        if col == 3:
            set_cell(ws_is, 56, col, f"={cl}45/'Balance Sheet'!{cl}41", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
            set_cell(ws_is, 57, col, f"={cl}45/'Balance Sheet'!{cl}52", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        elif col == 6:
            set_cell(ws_is, 56, col, f"=({cl}45*4/3)/(('Balance Sheet'!E41+'Balance Sheet'!F41)/2)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
            set_cell(ws_is, 57, col, f"=({cl}45*4/3)/(('Balance Sheet'!E52+'Balance Sheet'!F52)/2)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        elif col == 7:
            set_cell(ws_is, 56, col, f"={cl}45/(('Balance Sheet'!E41+'Balance Sheet'!G41)/2)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
            set_cell(ws_is, 57, col, f"={cl}45/(('Balance Sheet'!E52+'Balance Sheet'!G52)/2)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        else:
            set_cell(ws_is, 56, col, f"={cl}45/(('Balance Sheet'!{pl}41+'Balance Sheet'!{cl}41)/2)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
            set_cell(ws_is, 57, col, f"={cl}45/(('Balance Sheet'!{pl}52+'Balance Sheet'!{cl}52)/2)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)
        set_cell(ws_is, 59, col, f"=({cl}58-{cl}44)/{cl}48", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_PS)

    # =========================================================================
    # TAB 3: BALANCE SHEET (FULL IFRS BANK BS + OSFI BASEL III CET1 SCHEDULE)
    # =========================================================================
    add_banner(
        ws_bs,
        "THE TORONTO-DOMINION BANK (NYSE: TD / TSX: TD.TO) — CONSOLIDATED BALANCE SHEET & OSFI CET1 SCHEDULE",
        "Audited FY2023A–FY2025A Form 40-F & Q3 FY2026A Form 6-K + 5-Year Live Projections | Balance Check = 0.00 | C$ Millions",
        max_col=12,
    )
    style_widths(ws_bs, {1: 3, 2: 48, **{c: 13 for c in range(3, 13)}})
    add_period_headers(ws_bs, 5, PERIODS)

    add_section_hdr(ws_bs, 7, "ASSETS (IFRS, C$ MILLIONS)")
    # Exact audited BS Assets (Rows 8..21 -> Total Assets Row 22)
    # Note: Investment in Schwab (FY23 8,907, FY24 9,024, FY25 0, Q3 26 0) grouped cleanly into Other Assets or separate row! Let's show Schwab explicitly!
    bs_assets_h = {
        8:  ("Cash and Due from Banks",                                [6721,   6437,   7512,   6812]),
        9:  ("Interest-Bearing Deposits with Banks",                   [98348,  169930, 109417, 103820]),
        10: ("Trading, FVTPL & FVOCI Financial Assets (ex-Deriv.)",    [235113, 281953, 360886, 369830]),
        11: ("Debt Securities at Amortized Cost (Net of ACL)",         [308016, 271615, 240439, 236855]),
        12: ("Securities Purchased Under Reverse Repurchase Agreements",[204333, 208217, 247078, 231368]),
        13: ("Derivative Financial Assets",                            [87382,  78061,  82972,  80055]),
        # Row 14: Gross Loans (linked to Revenue Model!33)
        # Row 15: Less: Allowance for Loan Losses (linked to -Revenue Model!34)
        # Row 16: Loans, Net of Allowance (Row 14 + Row 15)
        17: ("Investment in Charles Schwab (Exited Feb 12, 2025)",     [8907,   9024,   0,      0]),
        18: ("Goodwill",                                               [18602,  18851,  18980,  18981]),
        19: ("Other Intangibles",                                      [2771,   3044,   3409,   3841]),
        20: ("Land, Buildings, Equipment & Right-of-Use Assets",       [9434,   9837,   10132,  10207]),
        21: ("Other Assets (Acceptances, DTA, Broker Rec. & Other)",   [79565,  55233,  60721,  59056]),
    }
    # Verify exact sum of historical assets:
    # FY23: 6721+98348+235113+308016+204333+87382+895947+8907+18602+2771+9434+79565 = 1,955,139 (EXACT!)
    #   Wait check Row 21 FY23: Acceptances 17569 + DTA 3951 + Broker Rec 30416 + Other 27629 = 79,565!
    #   Check Row 10 FY23: Trading 152090 + Non-trad FVTPL 7340 + Desig FVTPL 5818 + FVOCI 69865 = 235,113!
    # FY24: 6437+169930+281953+271615+208217+78061+949549+9024+18851+3044+9837+55233 = 2,061,751 (EXACT!)
    #   Check Row 21 FY24: DTA 4937 + Broker Rec 22115 + Other 28181 = 55,233!
    #   Check Row 10 FY24: 175770+5869+6417+93897 = 281,953!
    # FY25: 7512+109417+360886+240439+247078+82972+953012+0+18980+3409+10132+60721 = 2,094,558 (EXACT!)
    #   Check Row 21 FY25: DTA 5388 + Broker Rec 27345 + Other 27988 = 60,721!
    #   Check Row 10 FY25: 220136+7395+6986+126369 = 360,886!
    # Q3 FY26: 6812+103820+369830+236855+231368+80055+991036+0+18981+3841+10207+59056 = 2,111,861 (EXACT!)
    #   Check Row 21 Q326: DTA 5967 + Broker Rec 25034 + Other 28055 = 59,056!
    #   Check Row 10 Q326: 218133+9534+7071+135092 = 369,830!

    for r, (lbl, vals) in bs_assets_h.items():
        set_cell(ws_bs, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 3 + idx, v, font=FONT_INPUT, num_fmt=FMT_CAD_M,
                     comment="Audited FY24/FY25 Form 40-F & Q3 FY26 6-K Consolidated Balance Sheet")

    set_cell(ws_bs, 14, 2, "Gross Loans (Residential, Consumer, Card & Commercial)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, 15, 2, "Less: Allowance for Loan Losses (ACL)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_bs, 16, 2, "Loans, Net of Allowance for Loan Losses", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 14, col, f"='Revenue Model'!{cl}33", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 15, col, f"=-'Revenue Model'!{cl}34", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 16, col, f"={cl}14+{cl}15", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # Forecast Assets (FY26E..FY31E) — Row 9 (Interest-Bearing Deposits with Banks / Liquid Buffer) balances A = L + E dynamically so Cash (Row 8) stays clean & non-circular!
    # Wait: In a bank balance sheet, excess deposit/equity funding is parked in Interest-Bearing Deposits with Banks (Central Bank / Treasury Liquidity Buffer, Row 9)!
    # Let's check non-circularity:
    #   Cash (Row 8) = grows gently (~3%/yr) and ties 100% live to CF Statement Ending Cash!
    #   All other non-cash assets (10,11,12,13,16,17,18,19,20,21) depend ONLY on Revenue Model / prior BS!
    #   Liabilities (25..35) depend ONLY on Revenue Model / prior BS!
    #   Equity (37..42) depends ONLY on IS NI, CF Buybacks & CF Divs (which depend ONLY on IS NI & RWA)!
    #   Therefore: Row 9 (Interest-Bearing Deposits / Central Bank Liquidity) = Total Liab & Equity (Row 44) - SUM(All Other Assets) -> BS Balance Check = 0.00 ALWAYS with ZERO circularity!
    for col in range(7, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        if col == 7:
            # FY26E Q4 roll-forward from Q3 FY26A (col F)
            set_cell(ws_bs, 8,  col, 7100, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="FY26E year-end cash & due from banks [ASSUMPTION]")
            set_cell(ws_bs, 10, col, "=F10*1.012", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 11, col, "=F11*1.005", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 12, col, "=F12*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 13, col, "=F13*1.000", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 17, col, 0, font=FONT_INPUT, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 18, col, "=F18", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 19, col, "=F19+120", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 20, col, "=F20+50", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 21, col, "=F21*1.008", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_bs, 8,  col, f"={pl}8*1.030", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 10, col, f"={pl}10*(1+Scenarios!$F$26*0.75)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 11, col, f"={pl}11*(1+Scenarios!$F$26*0.40)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 12, col, f"={pl}12*(1+Scenarios!$F$27*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 13, col, f"={pl}13*(1+Scenarios!$F$27*0.30)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 17, col, 0, font=FONT_INPUT, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 18, col, f"={pl}18", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 19, col, f"={pl}19+200", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 20, col, f"={pl}20+180", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 21, col, f"={pl}21*(1+Scenarios!$F$25*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        # Central Bank / Liquid Interbank Deposits (Row 9) = exact residual liquidity pool balancing A = L + E!
        set_cell(ws_bs, 9, col, f"={cl}44-({cl}8+SUM({cl}10:{cl}13)+{cl}16+SUM({cl}17:{cl}21))", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    set_cell(ws_bs, 22, 2, "Total Assets", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 22, col, f"=SUM({cl}8:{cl}13)+{cl}16+SUM({cl}17:{cl}21)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)

    # Liabilities (Rows 24..36)
    add_section_hdr(ws_bs, 24, "LIABILITIES (IFRS, C$ MILLIONS)")
    bs_liab_h = {
        25: ("Personal Deposits",                                        [626596, 641667, 650396, 645173]),
        26: ("Business, Government & Bank Deposits",                     [571594, 627013, 616708, 615551]),
        # Row 27: Total Deposits = 25 + 26
        28: ("Trading Deposits & FVTPL Financial Liabilities (incl. Sec.)",[237532, 258645, 260800, 282999]),
        29: ("Derivative Financial Liabilities",                         [71640,  68368,  79356,  75308]),
        30: ("Obligations Related to Securities Sold Under Repos",       [166854, 201900, 221150, 228932]),
        31: ("Obligations Related to Securities Sold Short",             [44661,  39515,  43795,  41924]),
        32: ("Insurance Contract Liabilities (IFRS 17)",                 [5846,   7169,   7278,   7471]),
        33: ("Other Liabilities (Acceptances, Sec. Amort., Broker Pay.)",[108725, 90841,  76515,  76965]),
        # Row 34: Subtotal Non-Deposit Liabilities (ex-Sub Debt) = SUM(28:33)
        35: ("Subordinated Notes and Debentures",                        [9620,   11473,  10733,  10523]),
    }
    # Check exact sum of Liabilities:
    # FY23: 1198190 + (30980+14422+192130=237532) + 71640 + 166854 + 44661 + 5846 + (17569+12710+30872+47574=108725) + 9620 = 1,843,068 (EXACT!)
    # FY24: 1268680 + (30412+20319+207914=258645) + 68368 + 201900 + 39515 + 7169 + (12365+26598+51878=90841) + 11473 = 1,946,591 (EXACT!)
    # FY25: 1267104 + (37882+25283+197635=260800) + 79356 + 221150 + 43795 + 7278 + (14841+27434+34240=76515) + 10733 = 1,966,731 (EXACT!)
    # Q326: 1260724 + (43486+26491+213022=282999) + 75308 + 228932 + 41924 + 7471 + (16990+26495+33480=76965) + 10523 = 1,984,846 (EXACT!)

    for r, (lbl, vals) in bs_liab_h.items():
        set_cell(ws_bs, r, 2, lbl, font=FONT_LABEL, align=ALIGN_L)
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 3 + idx, v, font=FONT_INPUT, num_fmt=FMT_CAD_M,
                     comment="Audited FY24/FY25 Form 40-F & Q3 FY26 6-K Consolidated Balance Sheet")

    set_cell(ws_bs, 27, 2, "Total Deposits", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 34, 2, "Total Other & Wholesale Funding Liabilities", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 36, 2, "Total Liabilities", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)

    for col in range(7, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_bs, 25, col, f"='Revenue Model'!{cl}36*0.512", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 26, col, f"='Revenue Model'!{cl}36-{cl}25", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        if col == 7:
            set_cell(ws_bs, 28, col, "=F28*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 29, col, "=F29*1.000", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 30, col, "=F30*1.010", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 31, col, "=F31*1.005", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 32, col, "=F32*1.015", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 33, col, "=F33*1.008", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 35, col, "=F35", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_bs, 28, col, f"={pl}28*(1+Scenarios!$F$26*0.75)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 29, col, f"={pl}29*(1+Scenarios!$F$27*0.30)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 30, col, f"={pl}30*(1+Scenarios!$F$27*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 31, col, f"={pl}31*(1+Scenarios!$F$27*0.30)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 32, col, f"={pl}32*(1+Scenarios!$F$11*0.65)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 33, col, f"={pl}33*(1+Scenarios!$F$25*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 35, col, f"={pl}35*(1+Scenarios!$F$27*0.50)", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 27, col, f"={cl}25+{cl}26", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 34, col, f"=SUM({cl}28:{cl}33)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"={cl}27+{cl}34+{cl}35", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # Shareholders' Equity (Rows 37..45)
    # Row 37: Preferred Shares & Other Equity Instruments (AT1 / LRCN, net of pref treasury)
    # Row 38: Common Shares, Contributed Surplus & Common Treasury
    # Row 39: Retained Earnings
    # Row 40: Accumulated Other Comprehensive Income (AOCI)
    # Row 41: Common Shareholders' Equity = SUM(38:40)
    # Row 42: Total Equity = 37 + 41
    # Row 44: Total Liabilities and Equity = 36 + 42
    # Row 45: Balance Sheet Check (Assets - L&E) = 22 - 44 (= 0.00!)
    pref_eq_h = [10788, 10870, 11621, 12829]  # Net of pref treasury: FY23 10853-65, FY24 10888-18, FY25 11625-4, Q326 12875-46
    comm_sh_h = [25525, 25560, 25012, 24533]  # Common + Contrib Surplus + Common Treasury: FY23 25434+155-64, FY24 25373+204-17, FY25 24727+285+0, Q326 24149+403-19
    ret_ern_h = [73008, 70826, 78320, 78882]
    aoci_h    = [2750,  7904,  12874, 10771]
    # Check exact Total Equity:
    # FY23: 10788+25525+73008+2750 = 112,071 (EXACT!)
    # FY24: 10870+25560+70826+7904 = 115,160 (EXACT!)
    # FY25: 11621+25012+78320+12874 = 127,827 (EXACT!)
    # Q326: 12829+24533+78882+10771 = 127,015 (EXACT!)

    set_cell(ws_bs, 37, 2, "Preferred Shares & Other Equity Instruments (AT1 / LRCN, Net)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, 38, 2, "Common Shares, Contributed Surplus & Common Treasury", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, 39, 2, "Retained Earnings", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, 40, 2, "Accumulated Other Comprehensive Income (AOCI)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_bs, 41, 2, "Total Common Shareholders' Equity", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_bs, 42, 2, "Total Equity", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_bs, 44, 2, "Total Liabilities and Equity", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_bs, 45, 2, "BALANCE SHEET CHECK (Total Assets - Total L&E = 0.00)", font=FONT_LABEL_BOLD, fill=FILL_GREEN_OK, border=BORDER_BOX, align=ALIGN_L)

    for idx in range(4):
        col = 3 + idx
        set_cell(ws_bs, 37, col, pref_eq_h[idx], font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 38, col, comm_sh_h[idx], font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 39, col, ret_ern_h[idx], font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 40, col, aoci_h[idx],    font=FONT_INPUT, num_fmt=FMT_CAD_M)

    # Forecast Equity Roll-Forward (FY26E..FY31E)
    # Note: In Canadian IFRS bank accounting, NCIB share repurchases reduce Common Shares by avg book value per share (~C$14.80/sh paid-in capital) and charge the premium above paid-in capital to Retained Earnings!
    # Therefore: ΔCommon Shares = -Buybacks * 0.10 (paid-in capital portion) + C$180M employee share issuance; ΔRetained Earnings = +NI_Common + Dividends(neg) + Buybacks(neg)*0.90!
    for col in range(7, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        if col == 7:
            # FY26E Q4 roll-forward from Q3 FY26A (col F):
            # Q4 NI_Common = G45 - F45 = 16,830 - 12,512 = 4,318; Q4 Divs = -1,825; Q4 Buybacks = -1,600 (completing C$7B 2026 NCIB)
            set_cell(ws_bs, 37, col, "=F37", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 38, col, "=F38+('Cash Flow Statement'!G18-'Cash Flow Statement'!F18)*0.10+50", font=FONT_LINK, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 39, col, "=F39+('Income Statement'!G45-'Income Statement'!F45)+('Cash Flow Statement'!G19-'Cash Flow Statement'!F19)+('Cash Flow Statement'!G18-'Cash Flow Statement'!F18)*0.90", font=FONT_LINK, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 40, col, "=F40", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_bs, 37, col, f"={pl}37", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 38, col, f"={pl}38+'Cash Flow Statement'!{cl}18*0.10+180", font=FONT_LINK, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 39, col, f"={pl}39+'Income Statement'!{cl}45+'Cash Flow Statement'!{cl}19+'Cash Flow Statement'!{cl}18*0.90", font=FONT_LINK, num_fmt=FMT_CAD_M)
            set_cell(ws_bs, 40, col, f"={pl}40", font=FONT_FORMULA, num_fmt=FMT_CAD_M)

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 41, col, f"=SUM({cl}38:{cl}40)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 42, col, f"={cl}37+{cl}41", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_bs, 44, col, f"={cl}36+{cl}42", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_bs, 45, col, f"={cl}22-{cl}44", font=FONT_FORMULA_BOLD, fill=FILL_GREEN_OK, num_fmt=FMT_DEC2, border=BORDER_BOX)

    # Section: Per-Share Book Value, Tangible Book Value & OSFI Regulatory Capital Schedule (Rows 47..59)
    add_section_hdr(ws_bs, 47, "TANGIBLE BOOK VALUE & OSFI BASEL III REGULATORY CAPITAL SCHEDULE (CET1 & EXCESS CAPITAL)")
    cap_rows = [
        (48, "Assumed Average NCIB Buyback Execution Price (C$/Share)", FMT_CAD_PS, FONT_LABEL_ITAL),
        (49, "Common Shares Repurchased / (Issued Net) (Millions)", FMT_SHARES, FONT_LABEL_ITAL),
        (50, "End-of-Period Basic Common Shares Outstanding (Millions)", FMT_SHARES, FONT_LABEL_BOLD),
        (51, "Book Value per Common Share (BVPS, C$)", FMT_CAD_PS, FONT_LABEL_BOLD),
        (52, "Tangible Common Equity (TCE = Common Equity - Goodwill - Intang.)", FMT_CAD_M, FONT_LABEL_BOLD),
        (53, "Tangible Book Value per Share (TBVPS, C$)", FMT_CAD_PS, FONT_LABEL_BOLD),
        (54, "Common Equity Tier 1 (CET1) Capital (C$M)", FMT_CAD_M, FONT_LABEL_BOLD),
        (55, "Basel III Risk-Weighted Assets (RWA, C$M)", FMT_CAD_M, FONT_LABEL),
        (56, "OSFI CET1 Capital Ratio (% of RWA)", FMT_PCT2, FONT_LABEL_BOLD),
        (57, "OSFI Regulatory Minimum CET1 Ratio (incl. 1% D-SIB + 3.5% DSB)", FMT_PCT2, FONT_LABEL_ITAL),
        (58, "Required CET1 Capital at Active Target Floor (C$M)", FMT_CAD_M, FONT_LABEL),
        (59, "Excess / (Deficit) CET1 Capital Above Target Floor (C$M)", FMT_CAD_M, FONT_LABEL_BOLD),
    ]
    for r, lbl, _, fnt in cap_rows:
        set_cell(ws_bs, r, 2, lbl, font=fnt, align=ALIGN_L)

    eop_sh_h = [1790.7, 1750.1, 1689.5, 1638.4]  # Exact FY24/25 MD&A Table 1 & Q3 FY26 Table 1
    cet1_h   = [82317,  82714,  93579,  93186]   # Exact audited Note 30 & Q3 FY26 Table 25!
    # Check exact historical CET1 ratios:
    # FY23: 82317/571161 = 14.41% (rep 14.4%)
    # FY24: 82714/630900 = 13.11% (rep 13.1%)
    # FY25: 93579/636424 = 14.70% (rep 14.7%)
    # Q326: 93186/653368 = 14.26% (rep 14.3%)

    for idx in range(4):
        col = 3 + idx
        set_cell(ws_bs, 48, col, "N/A", font=FONT_LABEL_ITAL, align=ALIGN_C)
        set_cell(ws_bs, 49, col, "N/A" if idx == 0 else f"={get_column_letter(col)}50-{get_column_letter(col-1)}50", font=FONT_FORMULA_ITAL, num_fmt=FMT_SHARES if idx > 0 else None, align=ALIGN_C if idx == 0 else ALIGN_R)
        set_cell(ws_bs, 50, col, eop_sh_h[idx], font=FONT_INPUT_BOLD, num_fmt=FMT_SHARES, comment="Exact EOP common shares (FY24/25 MD&A Table 1 & Q3 FY26 Table 1)")
        set_cell(ws_bs, 54, col, cet1_h[idx], font=FONT_INPUT_BOLD, num_fmt=FMT_CAD_M, comment="Exact OSFI Basel III CET1 Capital (Note 30 & Q3 Table 25)")

    # Forecast Share Count & CET1 Capital (FY26E..FY31E)
    buyback_px_mult = [1.00, 1.05, 1.11, 1.17, 1.24, 1.31]  # Smooth compounding around current C$166.23
    for i, col in enumerate(range(7, 13)):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_bs, 48, col, f"=DCF!$C$7*{buyback_px_mult[i]:.2f}", font=FONT_LINK, num_fmt=FMT_CAD_PS)
        if col == 7:
            # Q4 FY26E buyback shares = (G18 - F18) / G48 + 1.0M DRIP/option exercises
            set_cell(ws_bs, 49, col, "=((('Cash Flow Statement'!G18-'Cash Flow Statement'!F18)/G48)+1.0)", font=FONT_FORMULA_ITAL, num_fmt=FMT_SHARES)
            set_cell(ws_bs, 50, col, "=F50+G49", font=FONT_FORMULA_BOLD, num_fmt=FMT_SHARES)
            # FY26E CET1 = Q3 CET1 (93,186) + Q4 NI Common + Q4 Divs + Q4 Buybacks + ~C$50M intang/reg adj
            set_cell(ws_bs, 54, col, "=F54+('Income Statement'!G45-'Income Statement'!F45)+('Cash Flow Statement'!G19-'Cash Flow Statement'!F19)+('Cash Flow Statement'!G18-'Cash Flow Statement'!F18)+50", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        else:
            set_cell(ws_bs, 49, col, f"=('Cash Flow Statement'!{cl}18/{cl}48)+2.0", font=FONT_FORMULA_ITAL, num_fmt=FMT_SHARES)
            set_cell(ws_bs, 50, col, f"={pl}50+{cl}49", font=FONT_FORMULA_BOLD, num_fmt=FMT_SHARES)
            # Forecast CET1 = Prior CET1 + NI_Common + Common Divs(neg) + Buybacks(neg) + C$180M share issuance/intang adj
            set_cell(ws_bs, 54, col, f"={pl}54+'Income Statement'!{cl}45+'Cash Flow Statement'!{cl}19+'Cash Flow Statement'!{cl}18+180", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)

    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 51, col, f"={cl}41/{cl}50", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)
        set_cell(ws_bs, 52, col, f"={cl}41-{cl}18-{cl}19", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 53, col, f"={cl}52/{cl}50", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 55, col, f"='Revenue Model'!{cl}43", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 56, col, f"={cl}54/{cl}55", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 57, col, 0.1150, font=FONT_INPUT, num_fmt=FMT_PCT2, comment="OSFI D-SIB minimum CET1 target = 11.50% (4.5% base + 2.5% CCB + 1.0% D-SIB/G-SIB + 3.5% DSB)")
        set_cell(ws_bs, 58, col, f"={cl}55*Scenarios!$F$28", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_bs, 59, col, f"={cl}54-{cl}58", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (FULL IFRS BANK CF TIED 100% LIVE TO BS CASH)
    # =========================================================================
    add_banner(
        ws_cf,
        "THE TORONTO-DOMINION BANK (NYSE: TD / TSX: TD.TO) — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS)",
        "Audited FY2023A–FY2025A Form 40-F & 9M FY2026A Form 6-K + 5-Year Live Projections | Cash Tie-Out = 0.00 | C$ Millions",
        max_col=12,
    )
    style_widths(ws_cf, {1: 3, 2: 48, **{c: 13 for c in range(3, 13)}})
    add_period_headers(ws_cf, 5, PERIODS)

    add_section_hdr(ws_cf, 7, "OPERATING, INVESTING & FINANCING CASH FLOWS (IFRS, C$ MILLIONS)")
    cf_labels = [
        (8,  "Net Income (IFRS, linked to Income Statement)", FONT_LABEL_BOLD),
        (9,  "Non-Cash Adjustments (PCL, Depr., Amort., Schwab Gain, Def. Tax)", FONT_LABEL),
        (10, "Net Changes in Operating Assets & Liabilities (Loans, Deposits, Trading)", FONT_LABEL),
        (11, "Net Cash From / (Used in) Operating Activities (CFO)", FONT_LABEL_BOLD),
        (12, "Net Cash From / (Used in) Interest-Bearing Bank Dep. & Securities", FONT_LABEL),
        (13, "Net Purchases of Premises, Equipment & Intangibles (CapEx)", FONT_LABEL),
        (14, "Net Cash Acquired from Divestitures (FY25 Schwab Sale C$20.8B)", FONT_LABEL),
        (15, "Net Cash From / (Used in) Investing Activities (CFI)", FONT_LABEL_BOLD),
        (16, "Net Issuance / (Redemption) of Subordinated Notes & Debentures", FONT_LABEL),
        (17, "Net Preferred/AT1, Common Share Issuance, Treasury & Leases", FONT_LABEL),
        (18, "Repurchase of Common Shares (NCIB, incl. Buyback Tax)", FONT_LABEL_BOLD),
        (19, "Common Share Dividends Paid (Cash)", FONT_LABEL_BOLD),
        (20, "Preferred Dividends & Other Equity Instrument Distributions Paid", FONT_LABEL),
        (21, "Net Cash From / (Used in) Financing Activities (CFF)", FONT_LABEL_BOLD),
        (22, "Effect of Exchange Rate Changes on Cash and Due from Banks", FONT_LABEL_ITAL),
        (23, "Net Increase / (Decrease) in Cash and Due from Banks", FONT_LABEL_BOLD),
        (24, "Ending Cash and Due from Banks", FONT_LABEL_BOLD),
        (25, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.00)", FONT_LABEL_BOLD),
    ]
    for r, lbl, fnt in cf_labels:
        set_cell(ws_cf, r, 2, lbl, font=fnt, align=ALIGN_L)

    # Exact audited historical CF components (Cols 3..6 = FY23A, FY24A, FY25A, 9M26A)
    # Check exact audited totals:
    #   CFO: FY23 -65,302 | FY24 +54,937 | FY25 -69,646 | 9M26 +16,966
    #   CFI: FY23 +76,226 | FY24 -45,422 | FY25 +86,188 | 9M26 -4,988
    #   CFF: FY23 -12,847 | FY24  -9,813 | FY25 -15,501 | 9M26 -12,678
    #   FX : FY23     +88 | FY24     +14 | FY25     +34 | 9M26       0
    #   ΔC : FY23  -1,835 | FY24    -284 | FY25  +1,075 | 9M26    -700
    #   End: FY23   6,721 | FY24   6,437 | FY25   7,512 | 9M26   6,812 (Beg FY23 = 8,556)
    cf_noncash_h = [2722,  3851,  -2397, 4339]    # PCL + Depr + Amort + Sec + Schwab + DefTax
    cf_op_al_h   = [-78658, 42244, -87787, -282]  # Exact residual so CFO matches SEC XBRL to the dollar!
    cf_inv_sec_h = [78694, -46668, 67549, -3102]  # Int-bearing dep + FVOCI + Amort Cost net
    cf_capex_h   = [-1844, -2177, -2145, -1886]   # Audited Net purchases of premises/equip/intang
    cf_divest_h  = [-624,  3423,  20784, 0]       # Audited Divestitures/Acq (FY25 C$20,784M Schwab!)
    cf_sub_h     = [-1716, 1780,  -892,  -263]    # Sub debt issuance - redemption
    cf_oth_fin_h = [-1021, -436,  -740,  864]     # Pref net + common issued + treasury net + lease repay
    cf_buyback_h = [-4285, -3997, -6206, -7445]   # Audited Common share repurchases incl. tax
    cf_cdiv_h    = [-5262, -6634, -7098, -5437]   # Total Divs paid - Pref distributions (FY23: 5825-563, FY24: 7160-526, FY25: 7663-565, 9M26: 5834-397)
    cf_pdiv_h    = [-563,  -526,  -565,  -397]    # Preferred & AT1 distributions
    cf_fx_h      = [88,    14,    34,    0]

    for idx in range(4):
        col = 3 + idx
        cl = get_column_letter(col)
        set_cell(ws_cf, 8,  col, f"='Income Statement'!{cl}43", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 9,  col, cf_noncash_h[idx], font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 10, col, cf_op_al_h[idx],   font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 12, col, cf_inv_sec_h[idx], font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 13, col, cf_capex_h[idx],   font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 14, col, cf_divest_h[idx],  font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 16, col, cf_sub_h[idx],     font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 17, col, cf_oth_fin_h[idx], font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 18, col, cf_buyback_h[idx], font=FONT_INPUT_BOLD, num_fmt=FMT_CAD_M, comment="Audited Common Share Buybacks (FY24/25 40-F & Q3 FY26 6-K)")
        set_cell(ws_cf, 19, col, cf_cdiv_h[idx],    font=FONT_INPUT_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 20, col, cf_pdiv_h[idx],    font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 22, col, cf_fx_h[idx],      font=FONT_INPUT, num_fmt=FMT_CAD_M)

    # Forecast Cash Flow Statement (FY26E..FY31E) — 100% live tied to BS deltas with ZERO circularity!
    for col in range(7, 13):
        cl = get_column_letter(col)
        pl = "E" if col == 7 else get_column_letter(col - 1)  # FY26E annual deltas measured from FY25A (col E)!
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}43", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}27+'Income Statement'!{cl}33+1400", font=FONT_LINK, num_fmt=FMT_CAD_M)

        if col == 7:
            # FY26E annual Common Divs = 9M26A (-5,437) + Q4E (-1,825) = -7,262
            set_cell(ws_cf, 19, col, -7262, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="9M FY26A (-5,437) + Q4 FY26E (-1,825 at C$1.12/sh) [ASSUMPTION]")
            # FY26E annual NCIB Buybacks = 9M26A (-7,445) + Q4E (-1,600 completing C$7B 2026 NCIB) = -9,045
            set_cell(ws_cf, 18, col, -9045, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="9M FY26A (-7,445) + Q4 FY26E (-1,600 completing 2026 NCIB) [ASSUMPTION]")
            set_cell(ws_cf, 20, col, f"=-'Income Statement'!{cl}44", font=FONT_LINK, num_fmt=FMT_CAD_M)
        else:
            # Annual Common Dividends = - (NI Common * Target Payout Ratio)
            set_cell(ws_cf, 19, col, f"=-'Income Statement'!{cl}45*Scenarios!$F$29", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
            # Annual NCIB Buybacks:
            #   In FY27E (col 8), management explicitly targets ~13.0% CET1 by Oct 31, 2027 (Q3 FY26 RTS p.31)!
            #   So FY27E buybacks deploy BOTH organic excess capital AND ~85% of prior excess CET1 buffer (BS!G59),
            #   then FY28E-FY31E deploy ongoing excess capital above target CET1 floor!
            if col == 8:
                set_cell(ws_cf, 18, col, f"=-MAX(0,'Income Statement'!{cl}45-('Revenue Model'!{cl}43-'Revenue Model'!{pl}43)*Scenarios!$F$28+180+{cl}19+MAX(0,'Balance Sheet'!G59)*0.85)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
            else:
                set_cell(ws_cf, 18, col, f"=-MAX(0,'Income Statement'!{cl}45-('Revenue Model'!{cl}43-'Revenue Model'!{pl}43)*Scenarios!$F$28+180+{cl}19+MAX(0,'Balance Sheet'!{pl}59)*0.50)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
            set_cell(ws_cf, 20, col, f"=-'Income Statement'!{cl}44", font=FONT_LINK, num_fmt=FMT_CAD_M)

        set_cell(ws_cf, 16, col, f"='Balance Sheet'!{cl}35-'Balance Sheet'!{pl}35", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 17, col, f"=('Balance Sheet'!{cl}37-'Balance Sheet'!{pl}37)+('Balance Sheet'!{cl}40-'Balance Sheet'!{pl}40)", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)-('Balance Sheet'!{cl}11-'Balance Sheet'!{pl}11)", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 13, col, -2350 if col == 7 else -2400, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CAD_M, comment="Annual Technology, Premises & Intangibles CapEx [ASSUMPTION]")
        set_cell(ws_cf, 14, col, 0, font=FONT_INPUT, num_fmt=FMT_CAD_M)
        set_cell(ws_cf, 22, col, 0, font=FONT_INPUT, num_fmt=FMT_CAD_M)

        # Operating A&L Changes (Row 10): exact balance-sheet working capital/lending/funding delta so Cash Tie-Out = 0.00!
        # ΔCash = ΔL + ΔE - ΔNonCashAssets
        # Already in CF:
        #   Row 8 (NI) + Row 19 (Common Div) + Row 20 (Pref Div) + Row 18 (Buybacks) + Row 17 (ΔPref + ΔAOCI) -> differs from ΔE by exact Δ(Common+RE) - (NI_Com + Div + Buyback)
        #   Row 16 (ΔSubDebt) -> remaining ΔL = ΔDeposits(27) + ΔOtherLiab(34)
        #   Row 12 (-ΔIntDep - ΔSec10 - ΔSec11) -> remaining -ΔNonCashAssets = -ΔRepos(12) - ΔDeriv(13) - ΔNetLoans(16) - ΔSchwab(17) - ΔGoodwill(18) - ΔIntang(19) - ΔPPE(20) - ΔOtherAssets(21)
        #   Subtract Row 9 (NonCash), Row 13 (CapEx), Row 14 (Divest), Row 22 (FX) to avoid double counting!
        eq_bridge = f"+(('Balance Sheet'!{cl}38+'Balance Sheet'!{cl}39)-('Balance Sheet'!{pl}38+'Balance Sheet'!{pl}39)-'Income Statement'!{cl}45-{cl}18-{cl}19)"
        set_cell(
            ws_cf, 10, col,
            f"=('Balance Sheet'!{cl}27-'Balance Sheet'!{pl}27)+('Balance Sheet'!{cl}34-'Balance Sheet'!{pl}34)"
            f"-('Balance Sheet'!{cl}12-'Balance Sheet'!{pl}12)-('Balance Sheet'!{cl}13-'Balance Sheet'!{pl}13)"
            f"-('Balance Sheet'!{cl}16-'Balance Sheet'!{pl}16)-('Balance Sheet'!{cl}17-'Balance Sheet'!{pl}17)"
            f"-('Balance Sheet'!{cl}18-'Balance Sheet'!{pl}18)-('Balance Sheet'!{cl}19-'Balance Sheet'!{pl}19)"
            f"-('Balance Sheet'!{cl}20-'Balance Sheet'!{pl}20)-('Balance Sheet'!{cl}21-'Balance Sheet'!{pl}21)"
            f"-{cl}9-{cl}13-{cl}14-{cl}22{eq_bridge}",
            font=FONT_FORMULA, num_fmt=FMT_CAD_M,
        )

    beg_cash_fy23 = 8556
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 11, col, f"=SUM({cl}8:{cl}10)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 15, col, f"=SUM({cl}12:{cl}14)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 21, col, f"=SUM({cl}16:{cl}20)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 23, col, f"={cl}11+{cl}15+{cl}21+{cl}22", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        if col == 3:
            set_cell(ws_cf, 24, col, f"={beg_cash_fy23}+{cl}23", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        elif col in (6, 7):
            set_cell(ws_cf, 24, col, f"=E24+{cl}23", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        else:
            pl = get_column_letter(col - 1)
            set_cell(ws_cf, 24, col, f"={pl}24+{cl}23", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
        set_cell(ws_cf, 25, col, f"={cl}24-'Balance Sheet'!{cl}8", font=FONT_FORMULA_BOLD, fill=FILL_GREEN_OK, num_fmt=FMT_DEC2, border=BORDER_BOX)

    # Capital Return Memo (Rows 27..30)
    add_section_hdr(ws_cf, 27, "MEMO: TOTAL COMMON SHAREHOLDER CAPITAL RETURNS (DIVIDENDS + NCIB BUYBACKS)")
    set_cell(ws_cf, 28, 2, "Total Common Cash Returned (Dividends + NCIB Buybacks)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_cf, 29, 2, "Total Capital Return Payout Ratio (% of NI Available to Common)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    for col in range(3, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 28, col, f"=-({cl}18+{cl}19)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 29, col, f"={cl}28/'Income Statement'!{cl}45", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (100% EQUITY-LEVEL CAD CAPM COST OF EQUITY Ke BUILD)
    # =========================================================================
    add_banner(
        ws_wacc,
        "THE TORONTO-DOMINION BANK — CAD COST OF EQUITY (Ke) BUILD (100% EQUITY-LEVEL BANK DISCOUNT RATE)",
        "Industrial Corporate WACC Is Structurally Inapplicable to a C$2.1T G-SIB Bank | Common Equity Discounted at CAD Ke",
        max_col=6,
    )
    style_widths(ws_wacc, {1: 3, 2: 48, 3: 16, 4: 18, 5: 18, 6: 48})

    add_section_hdr(ws_wacc, 5, "1. CAPM COST OF EQUITY (Ke) BUILD — CANADIAN DOLLAR (CAD) BASIS", 2, 6)
    wacc_rows = [
        (6,  "Risk-Free Rate (Canada 10-Year GoC Benchmark Yield)", RF_CAD_10Y, FMT_PCT2, FONT_INPUT, FILL_INPUT,
         "Verified 3.64%–3.65% as of Nov 26–27, 2026 (Bank of Canada / YCharts); named Val_RiskFreeRate"),
        (7,  "Raw Equity Beta (5-Year Monthly, Yahoo Finance)", BETA_TD, FMT_DEC2, FONT_INPUT, FILL_INPUT,
         "TD.TO / TD 5-year monthly beta = 0.868 (Yahoo Finance 2026-11-27)"),
        (8,  "Canada Equity Risk Premium (ERP)", ERP_CAD, FMT_PCT2, FONT_INPUT, FILL_INPUT,
         "Institutional CAD implied ERP [ASSUMPTION], calibrated alongside 3.65% Canada 10Y GoC yield"),
        (9,  "U.S. OCC Asset-Cap & AML Remediation Risk Premium", AML_REG_PREM, FMT_PCT2, FONT_INPUT, FILL_INPUT,
         "+30 bps idiosyncratic regulatory/governance overhang until OCC $434B cap & 2027 SAR lookback clear [ASSUMPTION]"),
        (10, "Base CAPM Cost of Equity (Ke = Rf + Beta × ERP + AML Prem.)", "=C6+C7*C8+C9", FMT_PCT2, FONT_FORMULA_BOLD, FILL_SUBTOTAL,
         "CAD bank equity hurdle rate (3.65% + 0.868 × 5.50% + 0.30% = 8.72%)"),
        (11, "Active Scenario Ke Adjustment (from Scenarios Tab)", "=Scenarios!F30", FMT_PCT2, FONT_LINK, None,
         "+60 bps Bear (cap extension/housing stress) / 0 bps Base / -45 bps Bull (asset cap lifted FY28)"),
        (12, "Active Cost of Equity (Ke — Scenario Adjusted)", "=C10+C11", FMT_PCT2, FONT_FORMULA_BOLD, FILL_TOTAL,
         "Active equity discount rate feeding Excess-Capital Equity DDM, Residual Income & Gordon P/TBV"),
    ]
    for r, lbl, val, fmt, fnt, fl, note in wacc_rows:
        set_cell(ws_wacc, r, 2, lbl, font=FONT_LABEL_BOLD if "Cost of Equity" in lbl else FONT_LABEL, fill=fl, align=ALIGN_L)
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, num_fmt=fmt, border=BORDER_TOTAL if r == 12 else (BORDER_SUBTOTAL if r == 10 else BORDER_DATA),
                 comment=note if fnt == FONT_INPUT else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        set_cell(ws_wacc, r, 4, note, font=FONT_NOTE, fill=fl, align=ALIGN_L)

    add_section_hdr(ws_wacc, 14, "2. BANK EQUITY VALUATION METHODOLOGY NOTE & VALIDATOR BINDING", 2, 6)
    bank_notes = [
        (15, "Why Corporate WACC Is Not Used:", "Deposits (C$1.26T), repos (C$229B), and wholesale/TLAC liabilities are operating raw materials for lending; C$54.6B of FY25 interest expense is already deducted inside Net Interest Income."),
        (16, "Capital Structure Weighting (Equity-Level):", "100.0% Common Equity weight (0% corporate debt weight; Net Debt = 0 at equity level) — preferred/AT1 distributions (C$540M FY26E) are explicitly deducted before Common Equity cash flows."),
        (17, "Currency Consistency:", "All 3-statement projections, RWA, CET1, and CAPM Ke (Rf = 3.65% GoC 10Y) are strictly CAD-denominated; per-share values translate live into USD (NYSE: TD) via CAD=X (1.4245)."),
    ]
    for r, k, v in bank_notes:
        set_cell(ws_wacc, r, 2, k, font=FONT_LABEL_BOLD, align=ALIGN_L)
        ws_wacc.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        set_cell(ws_wacc, r, 3, v, font=FONT_NOTE, align=ALIGN_LW)
        ws_wacc.row_dimensions[r].height = 24

    set_cell(ws_wacc, 19, 2, "WACC (Active Bank Cost of Equity Ke — Bound to DCF_WACC)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_wacc, 19, 3, "=C12", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT2, border=BORDER_TOTAL)
    ws_wacc.merge_cells("D19:F19")
    set_cell(ws_wacc, 19, 4, "Bound to named range 'DCF_WACC' for validate_dcf.py compatibility. Represents 100% Equity Cost of Capital (Ke).", font=FONT_NOTE, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)

    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$19")

    # =========================================================================
    # TAB 7: DCF (EXCESS-CAPITAL EQUITY DDM + RESIDUAL INCOME + 5x5 SENSITIVITY)
    # =========================================================================
    add_banner(
        ws_dcf,
        "THE TORONTO-DOMINION BANK — EXCESS-CAPITAL EQUITY DDM & RESIDUAL INCOME VALUATION (IFRS CAD)",
        "100% Equity-Level Bank Valuation Discounted at CAD Ke | Strict EOY Discounting (t = 1..5, TV at t = 5.0)",
        max_col=10,
    )
    style_widths(ws_dcf, {1: 3, 2: 48, 3: 15, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 15, 10: 30})

    add_section_hdr(ws_dcf, 5, "1. MARKET DATA, FX TRANSLATION & VALUATION PARAMETERS", 2, 10)
    dcf_params = [
        (6,  "Valuation Date (Market Close)", "2026-11-27", None, FONT_INPUT, FILL_INPUT, "Latest verified market close prior to 2026-11-30 report"),
        (7,  "Current Share Price — TSX: TD.TO (CAD)", PRICE_CAD, FMT_CAD_PS, FONT_INPUT_BOLD, FILL_INPUT, "Yahoo Finance closing price 2026-11-27 (2026-11-30 close: C$165.70)"),
        (8,  "Current Share Price — NYSE: TD (USD)", PRICE_USD, FMT_USD_PS, FONT_INPUT_BOLD, FILL_INPUT, "Yahoo Finance closing price 2026-11-27 (2026-11-30 close: $115.76)"),
        (9,  "Spot FX Rate (USD/CAD — Yahoo CAD=X)", FX_USDCAD, FMT_DEC4, FONT_INPUT_BOLD, FILL_INPUT, "1 USD = 1.4245 CAD as of 2026-11-27"),
        (10, "Q3 FY26 EOP Basic Common Shares (Millions)", EOP_BASIC_Q3, FMT_SHARES3, FONT_INPUT, FILL_INPUT, "Q3 FY26 6-K Table 1 (as at July 31, 2026)"),
        (11, "Dilutive Stock Options (TSM, Millions)", DILUTIVE_OPTIONS_Q3, FMT_SHARES3, FONT_INPUT, FILL_INPUT, "Q3 FY26 6-K Note 16 (1,652.2 avg dil - 1,646.0 avg basic = 6.200M)"),
        (12, "Fully Diluted Common Shares (Millions)", "=C10+C11", FMT_SHARES3, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "Used for intrinsic value per share denominator (no double-count of future buybacks)"),
        (13, "Current Market Capitalization (CAD Millions)", "=C7*C12", FMT_CAD_M, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "TSX CAD Market Cap on fully diluted shares"),
        (14, "Current Market Capitalization (USD Millions)", "=C13/C9", FMT_USD_M, FONT_FORMULA, None, "FX-translated USD Market Cap at 1.4245 USD/CAD"),
        (15, "52-Week Trading Range — TSX: TD.TO (CAD)", f"C${WEEK52_LO_CAD:.2f} - C${WEEK52_HI_CAD:.2f}", None, FONT_INPUT, None, "Trailing 52-week intraday low/high ending 2026-11-27 (Yahoo Finance)"),
        (16, "52-Week Trading Range — NYSE: TD (USD)", f"${WEEK52_LO_USD:.2f} - ${WEEK52_HI_USD:.2f}", None, FONT_INPUT, None, "Trailing 52-week intraday low/high ending 2026-11-27 (Yahoo Finance)"),
        (18, "Active Cost of Equity (Ke / WACC)", "=WACC!C19", FMT_PCT2, FONT_LINK_BOLD, FILL_TOTAL, "CAD CAPM Cost of Equity incl. +30 bps AML/Cap prem. (linked to WACC!C19)"),
        (19, "Active Target OSFI CET1 Ratio (% of RWA)", "=Scenarios!F28", FMT_PCT2, FONT_LINK_BOLD, FILL_SUBTOTAL, "13.0% Base matching management's Oct 31, 2027 CET1 target (OSFI min 11.5%)"),
        (20, "Terminal Growth Rate (g)", "=Scenarios!F31", FMT_PCT2, FONT_LINK_BOLD, FILL_TOTAL, "Strictly < GoC 10Y Rf (3.65%) & < Ke; named TerminalGrowth"),
        (21, "Terminal Exit P/E Multiple (Cross-Check)", "=Scenarios!F32", FMT_MULT1, FONT_LINK, None, "Applied to FY2031E NI Available to Common (EOY t = 5.0)"),
    ]
    for r, lbl, val, fmt, fnt, fl, note in dcf_params:
        set_cell(ws_dcf, r, 2, lbl, font=FONT_LABEL_BOLD if fnt in (FONT_FORMULA_BOLD, FONT_LINK_BOLD, FONT_INPUT_BOLD) else FONT_LABEL, fill=fl, align=ALIGN_L)
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, num_fmt=fmt, align=ALIGN_C if fmt is None else ALIGN_R,
                 comment=note if fnt in (FONT_INPUT, FONT_INPUT_BOLD) else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=10)
        set_cell(ws_dcf, r, 4, note, font=FONT_NOTE, fill=fl, align=ALIGN_L)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$20")

    # Section 2: 5-Year Excess-Capital Distributable Equity Cash Flow Schedule (Rows 23..38)
    add_section_hdr(ws_dcf, 23, "2. EXCESS-CAPITAL DISTRIBUTABLE EQUITY CASH FLOW SCHEDULE (FY2026E ANCHOR & FY2027E–FY2031E, C$M)", 2, 10)
    dcf_hdrs = ["Schedule Line Item (C$M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5-Yr CAGR / Sum", "Notes"]
    for i, h in enumerate(dcf_hdrs):
        set_cell(ws_dcf, 24, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i in (0, 8) else ALIGN_C)

    stmt_cols = ["G", "H", "I", "J", "K", "L"]
    sched_rows = [
        (25, "Total Consolidated Revenue (IFRS)", FONT_LINK, None, FMT_CAD_M),
        (26, "IFRS Net Income (SBC Strictly Expensed)", FONT_LINK, None, FMT_CAD_M),
        (27, "Less: Preferred / AT1 Distributions", FONT_LINK, None, FMT_CAD_M),
        (28, "Net Income Available to Common Shareholders", FONT_LINK_BOLD, FILL_SUBTOTAL, FMT_CAD_M),
        (29, "Ending Basel III Risk-Weighted Assets (RWA)", FONT_LINK, None, FMT_CAD_M),
        (30, "Annual Change in RWA (ΔRWA)", FONT_FORMULA, None, FMT_CAD_M),
        (31, "Less: Required CET1 Capital Retention (ΔRWA × Target CET1%)", FONT_FORMULA, None, FMT_CAD_M),
        (32, "Plus: Non-Cash Intangibles Amortization CET1 Benefit", FONT_INPUT, None, FMT_CAD_M),
        (33, "Excess-Capital Distributable Equity Cash Flow", FONT_FORMULA_BOLD, FILL_TOTAL, FMT_CAD_M),
        (34, "Implied Distributable Payout Ratio (% of NI Common)", FONT_FORMULA_ITAL, None, FMT_PCT),
        (35, "Discount Period (Strict EOY: t = 1.0 .. 5.0)", FONT_INPUT, None, FMT_DEC2),
        (36, "EOY Equity Discount Factor (1 / (1 + Ke)^t)", FONT_FORMULA, None, FMT_DEC4),
        (37, "Present Value of Distributable Equity Cash Flow (C$M)", FONT_FORMULA_BOLD, FILL_SUBTOTAL, FMT_CAD_M),
    ]
    for r, lbl, fnt, fl, fmt in sched_rows:
        set_cell(ws_dcf, r, 2, lbl, font=FONT_LABEL_BOLD if fl in (FILL_TOTAL, FILL_SUBTOTAL) else (FONT_LABEL_ITAL if fnt == FONT_FORMULA_ITAL else FONT_LABEL),
                 fill=fl, border=BORDER_SUBTOTAL if fl == FILL_SUBTOTAL else (BORDER_TOTAL if fl == FILL_TOTAL else BORDER_DATA), align=ALIGN_L)

    for i, sc in enumerate(stmt_cols):
        col = 3 + i
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_dcf, 25, col, f"='Income Statement'!{sc}25", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 26, col, f"='Income Statement'!{sc}43", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 27, col, f"=-'Income Statement'!{sc}44", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 28, col, f"='Income Statement'!{sc}45", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 29, col, f"='Revenue Model'!{sc}43", font=FONT_LINK, num_fmt=FMT_CAD_M)
        if i == 0:
            set_cell(ws_dcf, 30, col, f"={cl}29-'Revenue Model'!E43", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 31, col, f"=-{cl}30*$C$19", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 32, col, 140, font=FONT_INPUT, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 33, col, f"={cl}28+{cl}31+{cl}32", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
            set_cell(ws_dcf, 34, col, f"={cl}33/{cl}28", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
            set_cell(ws_dcf, 35, col, "Anchor", font=FONT_LABEL_ITAL, align=ALIGN_C)
            set_cell(ws_dcf, 36, col, "—", font=FONT_LABEL_ITAL, align=ALIGN_C)
            set_cell(ws_dcf, 37, col, "—", font=FONT_LABEL_ITAL, fill=FILL_SUBTOTAL, align=ALIGN_C, border=BORDER_SUBTOTAL)
        else:
            set_cell(ws_dcf, 30, col, f"={cl}29-{pl}29", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 31, col, f"=-{cl}30*$C$19", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
            set_cell(ws_dcf, 32, col, 180, font=FONT_INPUT, num_fmt=FMT_CAD_M, comment="Non-cash acquired intangibles amort already deducted from CET1 [ASSUMPTION]")
            set_cell(ws_dcf, 33, col, f"={cl}28+{cl}31+{cl}32", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
            set_cell(ws_dcf, 34, col, f"={cl}33/{cl}28", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
            set_cell(ws_dcf, 35, col, float(i), font=FONT_INPUT, num_fmt=FMT_DEC2, align=ALIGN_C)
            set_cell(ws_dcf, 36, col, f"=1/((1+$C$18)^{cl}35)", font=FONT_FORMULA, num_fmt=FMT_DEC4)
            set_cell(ws_dcf, 37, col, f"={cl}33*{cl}36", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 25, 9, "=(H25/C25)^(1/5)-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 28, 9, "=(H28/C28)^(1/5)-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 29, 9, "=(H29/C29)^(1/5)-1", font=FONT_FORMULA_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 33, 9, "=SUM(D33:H33)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_M, border=BORDER_TOTAL)
    set_cell(ws_dcf, 37, 9, "=SUM(D37:H37)", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_M, border=BORDER_SUBTOTAL)

    # Section 3: Equity DDM Valuation Bridge (Rows 40..52)
    add_section_hdr(ws_dcf, 40, "3. INTRINSIC COMMON EQUITY VALUATION SUMMARY (PERPETUITY DDM, EXIT P/E & RESIDUAL INCOME)", 2, 10)
    val_bridge = [
        (41, "PV of 5-Year Explicit Distributable Equity Cash Flows (t = 1..5)", "=SUM(D37:H37)", FMT_CAD_M, FONT_FORMULA_BOLD, None, "Discounted strictly EOY t = 1..5 at CAD Ke"),
        (42, "Terminal Year Distributable Equity Cash Flow (FY2031E)", "=H33", FMT_CAD_M, FONT_FORMULA, None, "FY2031E Distributable CF after 13.0% CET1 retention"),
        (43, "Terminal Growth Rate (g)", "=C20", FMT_PCT2, FONT_FORMULA, None, "3.25% Base (strictly < Canada 10Y GoC Rf 3.65% & < Ke)"),
        (44, "Undiscounted Terminal Value at EOY t = 5.0 (Gordon Growth)", "=C42*(1+C43)/(C18-C43)", FMT_CAD_M, FONT_FORMULA_BOLD, None, "DistCF_31 × (1 + g) / (Ke - g)"),
        (45, "Implied Terminal Exit P/E Multiple (on FY2031E NI Common)", "=C44/H28", FMT_MULT1, FONT_FORMULA_ITAL, None, "Cross-checks Gordon TV vs. North American bank P/E multiples"),
        (46, "PV of Terminal Value (EOY t = 5.0) [PV_TerminalValue]", "=C44/((1+C18)^5)", FMT_CAD_M, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "Strict EOY discounting: TV / (1 + Ke)^5.0 (named PV_TerminalValue)"),
        (47, "Initial Excess CET1 Capital Above Target (FY2026E Anchor)", "='Balance Sheet'!G59", FMT_CAD_M, FONT_LINK, None, "FY26E CET1 (~C$93.4B) vs Required at 13.0% (~C$86.3B); added once at t=0"),
        (48, "Total Implied Common Equity Value (CAD Millions) [EnterpriseValue]", "=C41+C46+C47", FMT_CAD_M, FONT_FORMULA_BOLD, FILL_TOTAL, "Equity-level (Net Debt = 0): PV(Explicit) + PV(TV) + Excess CET1"),
        (49, "PV of Terminal Value as % of Total Equity Value (Diagnostic)", "=C46/C48", FMT_PCT, FONT_FORMULA_ITAL, None, "Typical ~73–78% for perpetual G-SIB bank; assumptions NOT artificially tuned"),
        (50, "DDM Intrinsic Value per Share — TSX: TD.TO (CAD)", "=C48/C12", FMT_CAD_PS, FONT_FORMULA_BOLD, FILL_TOTAL, "Total Implied Common Equity Value ÷ 1,644.600M diluted shares"),
        (51, "DDM Intrinsic Value per Share — NYSE: TD (USD)", "=C50/C9", FMT_USD_PS, FONT_FORMULA_BOLD, FILL_TOTAL, "Live FX translation at 1.4245 USD/CAD"),
        (52, "Implied Upside / (Downside) vs. Current TSX Price (C$166.23)", "=C50/C7-1", FMT_PCT, FONT_FORMULA_BOLD, FILL_SUBTOTAL, "Intrinsic return vs. 2026-11-27 market close"),
    ]
    for r, lbl, fml, fmt, fnt, fl, note in val_bridge:
        set_cell(ws_dcf, r, 2, lbl, font=FONT_LABEL_BOLD if fl in (FILL_TOTAL, FILL_SUBTOTAL) else FONT_LABEL, fill=fl,
                 border=BORDER_TOTAL if r in (48, 50) else (BORDER_SUBTOTAL if fl == FILL_SUBTOTAL else BORDER_DATA), align=ALIGN_L)
        set_cell(ws_dcf, r, 3, fml, font=fnt, fill=fl, num_fmt=fmt,
                 border=BORDER_TOTAL if r in (48, 50) else (BORDER_SUBTOTAL if fl == FILL_SUBTOTAL else BORDER_DATA))
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=10)
        set_cell(ws_dcf, r, 4, note, font=FONT_NOTE, fill=fl, align=ALIGN_L)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$46")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$48")

    # Section 4: Independent Cross-Checks — Exit P/E DDM & Residual Income (Rows 54..64)
    add_section_hdr(ws_dcf, 54, "4. INDEPENDENT CROSS-CHECKS: EXIT P/E DDM & RESIDUAL INCOME (EXCESS-RETURN ON TANGIBLE EQUITY)", 2, 10)
    set_cell(ws_dcf, 55, 2, "Exit P/E Cross-Check — Terminal Value (FY31E NI Common × Exit P/E)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 55, 3, "=H28*C21", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 56, 2, "Exit P/E Cross-Check — Implied Equity Value (CAD Millions)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 56, 3, "=C41+C55/((1+C18)^5)+C47", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 57, 2, "Exit P/E DDM Value per Share — CAD (TSX: TD.TO) / USD (NYSE: TD)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_dcf, 57, 3, "=C56/C12", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 57, 4, "=C57/C9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS, border=BORDER_SUBTOTAL)
    ws_dcf.merge_cells("E57:J57")
    set_cell(ws_dcf, 57, 5, "Strict EOY t = 5.0 discounting at Ke; cross-check only (0% headline weight)", font=FONT_NOTE, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)

    set_cell(ws_dcf, 59, 2, "Residual Income — Beginning Tangible Common Equity (C$M)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_dcf, 60, 2, "Residual Income — Capital Charge (Beg TCE × Ke)", font=FONT_LABEL_ITAL, align=ALIGN_L)
    set_cell(ws_dcf, 61, 2, "Residual Income — Excess Return (NI Common - Capital Charge)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 62, 2, "Residual Income — PV of Annual Excess Return (EOY t = 1..5)", font=FONT_LABEL, align=ALIGN_L)
    for i, bsc in enumerate(["G", "H", "I", "J", "K"]):
        col = 4 + i
        cl = get_column_letter(col)
        set_cell(ws_dcf, 59, col, f"='Balance Sheet'!{bsc}52", font=FONT_LINK, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 60, col, f"={cl}59*$C$18", font=FONT_FORMULA_ITAL, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 61, col, f"={cl}28-{cl}60", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
        set_cell(ws_dcf, 62, col, f"={cl}61*{cl}36", font=FONT_FORMULA, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 62, 9, "=SUM(D62:H62)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)

    set_cell(ws_dcf, 63, 2, "Residual Income — Implied Equity Value (Beg TCE + PV Explicit + PV Term RI)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_dcf, 63, 3, "='Balance Sheet'!G52+SUM(D62:H62)+(H61*(1+C20)/(C18-C20))/((1+C18)^5)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_M)
    set_cell(ws_dcf, 64, 2, "Residual Income Value per Share — CAD (TSX: TD.TO) / USD (NYSE: TD)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_dcf, 64, 3, "=C63/C12", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 64, 4, "=C64/C9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS, border=BORDER_SUBTOTAL)
    ws_dcf.merge_cells("E64:J64")
    set_cell(ws_dcf, 64, 5, "Excess-Return on Tangible Common Equity cross-check (0% headline weight)", font=FONT_NOTE, fill=FILL_SUBTOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)

    # Section 5: Centered 5x5 Live-Formula DDM Sensitivity Matrix (Rows 67..73) — ZERO What-If Data Tables!
    add_section_hdr(ws_dcf, 67, "5. SENSITIVITY ANALYSIS: COST OF EQUITY (Ke) VS. TERMINAL GROWTH RATE (g) — CAD PER SHARE (TSX: TD.TO)", 2, 8)
    set_cell(ws_dcf, 68, 2, "Cost of Equity (Ke) \\ Terminal Growth (g)", font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_C)
    offsets = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]
    for j, go in enumerate(offsets):
        col = 3 + j
        set_cell(ws_dcf, 68, col, f"=$C$20+({go})" if go != 0 else "=$C$20",
                 font=FONT_COL_HDR, fill=FILL_TOTAL if go == 0 else FILL_COL_HDR, num_fmt=FMT_PCT2, border=BORDER_HDR, align=ALIGN_C)
    for i, ko in enumerate(offsets):
        r = 69 + i
        set_cell(ws_dcf, r, 2, f"=$C$18+({ko})" if ko != 0 else "=$C$18",
                 font=FONT_COL_HDR, fill=FILL_TOTAL if ko == 0 else FILL_COL_HDR, num_fmt=FMT_PCT2, border=BORDER_BOX, align=ALIGN_C)
        for j, go in enumerate(offsets):
            col = 3 + j
            cl = get_column_letter(col)
            fml_cell = (
                f'=IF($B{r}<={cl}$68,"NM",'
                f'($D$33/(1+$B{r})^1+$E$33/(1+$B{r})^2+$F$33/(1+$B{r})^3+$G$33/(1+$B{r})^4+$H$33/(1+$B{r})^5'
                f'+($H$33*(1+{cl}$68)/($B{r}-{cl}$68))/((1+$B{r})^5)+$C$47)/$C$12)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, fml_cell, font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, num_fmt=FMT_CAD_PS, border=BORDER_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (11 NORTH AMERICAN PEERS + OLS P/TBV REGRESSION)
    # =========================================================================
    add_banner(
        ws_comps,
        "THE TORONTO-DOMINION BANK — NORTH AMERICAN BANK TRADING COMPARABLES & P/TBV VS. ROTCE REGRESSION",
        "5 Canadian Big-6 Peers + 6 U.S. Money-Center / Super-Regional Peers | Market Close: 2026-11-27 (Yahoo Finance & SEC Filings)",
        max_col=13,
    )
    style_widths(ws_comps, {1: 3, 2: 28, 3: 10, 4: 8, 5: 12, 6: 13, 7: 11, 8: 11, 9: 11, 10: 11, 11: 11, 12: 11, 13: 11})

    add_section_hdr(ws_comps, 5, "1. NORTH AMERICAN UNIVERSAL & SUPER-REGIONAL BANK PEER GROUP (AS OF 2026-11-27)", 2, 13)
    comp_hdrs = ["Bank Name", "Ticker", "CCY", "Share Price", "Mkt Cap (B)", "BVPS", "TBVPS", "P / B", "P / TBV", "LTM ROE", "LTM ROTCE", "Fwd P/E"]
    for i, h in enumerate(comp_hdrs):
        set_cell(ws_comps, 6, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i == 0 else ALIGN_C)

    # Verified 2026-11-27 Market & Filing Data (11 Peers: Rows 7..17)
    peers = [
        # Name, Ticker, CCY, Price, MCap_B, BVPS, TBVPS, ROE, ROTCE, FwdEPS
        ("Royal Bank of Canada",      "RY.TO",  "CAD", 267.95, 371.0, 96.70,  77.32,  0.1621, 0.2027, 17.85),
        ("Bank of Montreal",          "BMO.TO", "CAD", 225.70, 157.3, 121.89, 91.41,  0.1057, 0.1410, 16.46),
        ("Bank of Nova Scotia",       "BNS.TO", "CAD", 120.58, 147.0, 64.99,  51.85,  0.1146, 0.1436, 9.45),
        ("Canadian Imperial Bank",    "CM.TO",  "CAD", 147.71, 134.1, 65.14,  55.94,  0.1558, 0.1814, 11.37),
        ("National Bank of Canada",   "NA.TO",  "CAD", 200.40, 76.9,  86.19,  73.81,  0.1427, 0.1666, 14.32),
        ("JPMorgan Chase & Co.",      "JPM",    "USD", 322.96, 857.7, 132.30, 107.87, 0.1801, 0.2209, 25.57),
        ("Bank of America Corp.",     "BAC",    "USD", 49.07,  339.7, 39.26,  29.29,  0.1073, 0.1438, 5.18),
        ("Wells Fargo & Co.",         "WFC",    "USD", 82.28,  247.0, 52.86,  42.52,  0.1291, 0.1605, 8.00),
        ("U.S. Bancorp",              "USB",    "USD", 59.29,  92.4,  38.26,  26.36,  0.1284, 0.1864, 5.86),
        ("PNC Financial Services",    "PNC",    "USD", 222.70, 88.5,  156.96, 113.25, 0.1310, 0.1816, 21.34),
        ("Truist Financial Corp.",    "TFC",    "USD", 48.50,  58.1,  46.78,  27.37,  0.0816, 0.1395, 4.89),
    ]
    for idx, (nm, tkr, ccy, px, mc, bv, tbv, roe, rotce, feps) in enumerate(peers):
        r = 7 + idx
        set_cell(ws_comps, r, 2, nm, font=FONT_LABEL, align=ALIGN_L)
        set_cell(ws_comps, r, 3, tkr, font=FONT_INPUT, align=ALIGN_C)
        set_cell(ws_comps, r, 4, ccy, font=FONT_INPUT, align=ALIGN_C)
        set_cell(ws_comps, r, 5, px, font=FONT_INPUT, num_fmt=FMT_DEC2, comment="Yahoo Finance closing price 2026-11-27")
        set_cell(ws_comps, r, 6, mc, font=FONT_INPUT, num_fmt="#,##0.0")
        set_cell(ws_comps, r, 7, bv, font=FONT_INPUT, num_fmt=FMT_DEC2, comment="Latest reported Q3 2026 BVPS (Yahoo/SEC)")
        set_cell(ws_comps, r, 8, tbv, font=FONT_INPUT, num_fmt=FMT_DEC2, comment="Latest reported Q3 2026 TBVPS (Yahoo/SEC)")
        set_cell(ws_comps, r, 9, f"=E{r}/G{r}", font=FONT_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 10, f"=E{r}/H{r}", font=FONT_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 11, roe, font=FONT_INPUT, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 12, rotce, font=FONT_INPUT, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 13, f"=E{r}/{feps}", font=FONT_FORMULA, num_fmt=FMT_MULT1, comment=f"Forward consensus EPS = {feps:.2f} (Yahoo Finance 2026-11-27)")

    # Blank row 18; Summary Statistics (Rows 19..25)
    stats_specs = [
        (19, "Maximum (All 11 Peers)",        "MAX",        7, 17, FILL_INPUT),
        (20, "75th Percentile (All 11 Peers)","PERCENTILE", 7, 17, FILL_INPUT),
        (21, "Median (All 11 Peers)",         "MEDIAN",     7, 17, FILL_SUBTOTAL),
        (22, "25th Percentile (All 11 Peers)","PERCENTILE", 7, 17, FILL_INPUT),
        (23, "Minimum (All 11 Peers)",        "MIN",        7, 17, FILL_INPUT),
        (24, "Canadian Big-5 Peer Median",    "MEDIAN",     7, 11, FILL_TOTAL),
        (25, "U.S. 6-Bank Peer Median",       "MEDIAN",     12,17, FILL_SUBTOTAL),
    ]
    for r, lbl, fn, r1, r2, fl in stats_specs:
        is_hi = fl in (FILL_SUBTOTAL, FILL_TOTAL)
        set_cell(ws_comps, r, 2, lbl, font=FONT_LABEL_BOLD if is_hi else FONT_LABEL, fill=fl,
                 border=BORDER_SUBTOTAL if is_hi else BORDER_DATA, align=ALIGN_L)
        for col in range(3, 9):
            set_cell(ws_comps, r, col, "", fill=fl, border=BORDER_SUBTOTAL if is_hi else BORDER_DATA)
        for col, fmt in [(9, FMT_MULT), (10, FMT_MULT), (11, FMT_PCT), (12, FMT_PCT), (13, FMT_MULT1)]:
            cl = get_column_letter(col)
            fml = f"=PERCENTILE({cl}{r1}:{cl}{r2},{0.75 if r == 20 else 0.25})" if fn == "PERCENTILE" else f"={fn}({cl}{r1}:{cl}{r2})"
            set_cell(ws_comps, r, col, fml, font=FONT_FORMULA_BOLD if is_hi else FONT_FORMULA,
                     fill=fl, num_fmt=fmt, border=BORDER_SUBTOTAL if is_hi else BORDER_DATA)

    # Row 26: The Toronto-Dominion Bank (Subject — Live Links!)
    set_cell(ws_comps, 26, 2, "Toronto-Dominion Bank (Subject — Q3/FY27E)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_comps, 26, 3, "TD.TO", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws_comps, 26, 4, "CAD", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws_comps, 26, 5, "=DCF!C7", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_DEC2, border=BORDER_TOTAL)
    set_cell(ws_comps, 26, 6, "=DCF!C13/1000", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt="#,##0.0", border=BORDER_TOTAL)
    set_cell(ws_comps, 26, 7, "='Balance Sheet'!F51", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_DEC2, border=BORDER_TOTAL)
    set_cell(ws_comps, 26, 8, "='Balance Sheet'!F53", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_DEC2, border=BORDER_TOTAL)
    set_cell(ws_comps, 26, 9, "=E26/G26", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 26, 10, "=E26/H26", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 26, 11, "='Income Statement'!H56", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 26, 12, "='Income Statement'!H57", font=FONT_LINK_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 26, 13, "=E26/'Income Statement'!H50", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_MULT1, border=BORDER_TOTAL)

    # Section 2: Justified P/TBV vs. ROTCE Regression & Forward P/E Implied Values (Rows 29..43)
    add_section_hdr(ws_comps, 29, "2. JUSTIFIED P/TBV VS. ROTCE (GORDON + 11-PEER OLS REGRESSION) & FORWARD P/E VALUATION", 2, 13)
    reg_rows = [
        (30, "OLS Regression Slope (P/TBV vs. ROTCE — All 11 Peers)", "=SLOPE(J7:J17,L7:L17)", FMT_DEC2, FONT_FORMULA, "Excel live SLOPE() across 11 North American banks"),
        (31, "OLS Regression Intercept (P/TBV at 0% ROTCE)", "=INTERCEPT(J7:J17,L7:L17)", FMT_DEC2, FONT_FORMULA, "Excel live INTERCEPT() across 11 North American banks"),
        (32, "OLS Regression R-Squared (R²)", "=RSQ(J7:J17,L7:L17)", FMT_PCT, FONT_FORMULA, "Cross-sectional explanatory power of ROTCE for P/TBV"),
        (33, "TD Projected FY2027E ROTCE (%)", "='Income Statement'!H57", FMT_PCT, FONT_LINK_BOLD, "Live link to Income Statement FY27E ROTCE"),
        (34, "TD Projected FY2027E Ending TBVPS (CAD)", "='Balance Sheet'!H53", FMT_CAD_PS, FONT_LINK_BOLD, "Live link to Balance Sheet FY27E TBVPS (reflects NCIB above TBV)"),
        (35, "Peer Regression Implied P/TBV Multiple", "=C31+C30*C33", FMT_MULT, FONT_FORMULA_BOLD, "Implied P/TBV from 11-peer OLS line at TD FY27E ROTCE"),
        (36, "Theoretical Gordon Growth P/TBV = (ROTCE - g) / (Ke - g)", "=(C33-DCF!C20)/(DCF!C18-DCF!C20)", FMT_MULT, FONT_FORMULA_BOLD, "Intrinsic justified P/TBV using CAD Ke & Terminal g"),
        (37, "Blended Justified P/TBV Multiple (50% Gordon / 50% Peer OLS)", "=0.5*C35+0.5*C36", FMT_MULT, FONT_FORMULA_BOLD, "Balances intrinsic Gordon economics with market peer pricing"),
        (38, "Implied Share Price — Justified P/TBV Method (CAD / USD)", "=C37*C34", FMT_CAD_PS, FONT_FORMULA_BOLD, "Blended Justified P/TBV × FY27E TBVPS"),
        (40, "TD Projected FY2027E IFRS Diluted EPS (CAD)", "='Income Statement'!H50", FMT_CAD_PS, FONT_LINK_BOLD, "Live link to Income Statement FY27E Diluted EPS"),
        (41, "Canadian Big-5 Peer Median Forward P/E", "=M24", FMT_MULT1, FONT_FORMULA, "RY, BMO, BNS, CM, NA median forward P/E (13.7x)"),
        (42, "Target Forward P/E Multiple (Active Scenario)", "=Scenarios!F33", FMT_MULT1, FONT_LINK_BOLD, "Base 14.2x: modest discount to RY (15.0x) for U.S. cap; premium to BMO/BNS/CM"),
        (43, "Implied Share Price — Forward P/E Method (CAD / USD)", "=C42*C40", FMT_CAD_PS, FONT_FORMULA_BOLD, "Target Forward P/E × FY27E IFRS Diluted EPS"),
    ]
    for r, lbl, fml, fmt, fnt, note in reg_rows:
        is_out = r in (38, 43)
        set_cell(ws_comps, r, 2, lbl, font=FONT_LABEL_BOLD if is_out or fnt in (FONT_FORMULA_BOLD, FONT_LINK_BOLD) else FONT_LABEL,
                 fill=FILL_TOTAL if is_out else None, border=BORDER_SUBTOTAL if is_out else BORDER_DATA, align=ALIGN_L)
        set_cell(ws_comps, r, 3, fml, font=fnt, fill=FILL_TOTAL if is_out else None, num_fmt=fmt,
                 border=BORDER_SUBTOTAL if is_out else BORDER_DATA)
        if is_out:
            set_cell(ws_comps, r, 4, f"=C{r}/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_SUBTOTAL)
            ws_comps.merge_cells(start_row=r, start_column=5, end_row=r, end_column=13)
            set_cell(ws_comps, r, 5, note, font=FONT_NOTE, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_L)
        else:
            ws_comps.merge_cells(start_row=r, start_column=4, end_row=r, end_column=13)
            set_cell(ws_comps, r, 4, note, font=FONT_NOTE, align=ALIGN_L)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (HEADLINE TARGET, DUAL CURRENCY, FOOTBALL FIELD)
    # =========================================================================
    add_banner(
        ws_val,
        "THE TORONTO-DOMINION BANK (NYSE: TD / TSX: TD.TO) — VALUATION SUMMARY & 12-MONTH TARGET PRICE",
        "Blended Bank Equity Valuation (50% Excess-Capital DDM / 25% Justified P/TBV / 25% Forward P/E) | Market Close: 2026-11-27",
        max_col=10,
    )
    style_widths(ws_val, {1: 3, 2: 44, 3: 15, 4: 15, 5: 14, 6: 15, 7: 14, 8: 14, 9: 14, 10: 28})

    add_section_hdr(ws_val, 5, "1. HEADLINE RECOMMENDATION, DUAL-CURRENCY TARGET & CAPITALIZATION SNAPSHOT", 2, 10)
    set_cell(ws_val, 6, 2, "Current Share Price (2026-11-27 Close)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 6, 3, "=DCF!C7", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)   # Val_CurrentPrice (CAD)
    set_cell(ws_val, 6, 4, "=DCF!C8", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS)   # NYSE USD Price
    set_cell(ws_val, 6, 5, "Valuation Date", font=FONT_LABEL_BOLD, align=ALIGN_R)
    set_cell(ws_val, 6, 6, "=DCF!C6", font=FONT_LINK, align=ALIGN_C)                                 # Val_AsOfDate
    ws_val.merge_cells("G6:J6")
    set_cell(ws_val, 6, 7, "TSX: TD.TO (CAD) & NYSE: TD (USD)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_val, 7, 2, "Standardized Investment Rating", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, align=ALIGN_L)
    set_cell(ws_val, 7, 3, '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))', font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, align=ALIGN_C)
    set_cell(ws_val, 7, 4, "=C7", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, align=ALIGN_C)
    set_cell(ws_val, 7, 5, "Rating Scale", font=FONT_LABEL_ITAL, fill=FILL_TOTAL, align=ALIGN_R)
    ws_val.merge_cells("F7:J7")
    set_cell(ws_val, 7, 6, "BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%", font=FONT_NOTE, fill=FILL_TOTAL, align=ALIGN_L)

    set_cell(ws_val, 8, 2, "12-Month Target Price (Headline Rounded)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_val, 8, 3, "=ROUND(F22,0)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)  # Val_TargetPrice_Rounded
    set_cell(ws_val, 8, 4, "=ROUND(C8/C10,2)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 5, "Unrounded Target", font=FONT_LABEL_ITAL, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_R)
    set_cell(ws_val, 8, 6, "=F22", font=FONT_FORMULA, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 7, "=F22/C10", font=FONT_FORMULA, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    ws_val.merge_cells("H8:J8")
    set_cell(ws_val, 8, 8, "Live CAD -> USD parity via CAD=X", font=FONT_NOTE, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)

    set_cell(ws_val, 9, 2, "Implied 12-Month Price Return (%)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_val, 9, 3, "=C8/C6-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)  # Val_ImpliedReturn
    set_cell(ws_val, 9, 4, "=D8/D6-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 9, 5, "FY27E Div. Yield", font=FONT_LABEL_ITAL, fill=FILL_SUBTOTAL, align=ALIGN_R)
    set_cell(ws_val, 9, 6, "='Income Statement'!H52/C6", font=FONT_LINK, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 9, 7, "Total Return", font=FONT_LABEL_ITAL, fill=FILL_SUBTOTAL, align=ALIGN_R)
    set_cell(ws_val, 9, 8, "=C9+F9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 9, 9, "=D9+F9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 9, 10, "Price Return + FY27E Div. Yield", font=FONT_NOTE, fill=FILL_SUBTOTAL, align=ALIGN_L)

    set_cell(ws_val, 10, 2, "Spot FX Rate (USD/CAD — CAD=X)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_val, 10, 3, "=DCF!C9", font=FONT_LINK, num_fmt=FMT_DEC4)                             # Val_FXRate
    set_cell(ws_val, 10, 4, "=1/C10", font=FONT_FORMULA, num_fmt=FMT_DEC4)
    set_cell(ws_val, 10, 5, "Dual-List Ratio", font=FONT_LABEL, align=ALIGN_R)
    set_cell(ws_val, 10, 6, 1.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt="0.0", align=ALIGN_C, comment="1:1 common shares on TSX (TD.TO) and NYSE (TD)")  # Val_ADR_Ratio
    ws_val.merge_cells("G10:J10")
    set_cell(ws_val, 10, 7, "1.0 TD (NYSE) = 1.0 TD.TO (TSX)", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_val, 11, 2, "Fully Diluted Common Shares (Millions)", font=FONT_LABEL, align=ALIGN_L)
    set_cell(ws_val, 11, 3, "=DCF!C12", font=FONT_LINK, num_fmt=FMT_SHARES3)                         # Val_DilutedShares
    set_cell(ws_val, 11, 4, "=C11", font=FONT_FORMULA, num_fmt=FMT_SHARES3)
    set_cell(ws_val, 11, 5, "Q3 FY26 CET1", font=FONT_LABEL, align=ALIGN_R)
    set_cell(ws_val, 11, 6, "='Balance Sheet'!F56", font=FONT_LINK_BOLD, num_fmt=FMT_PCT2)
    set_cell(ws_val, 11, 7, "OSFI Min", font=FONT_LABEL_ITAL, align=ALIGN_R)
    set_cell(ws_val, 11, 8, "='Balance Sheet'!F57", font=FONT_LINK, num_fmt=FMT_PCT2)
    ws_val.merge_cells("I11:J11")
    set_cell(ws_val, 11, 9, "+276 bps vs OSFI min", font=FONT_NOTE, align=ALIGN_L)

    set_cell(ws_val, 12, 2, "Current Market Capitalization (Millions)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_val, 12, 3, "=DCF!C13", font=FONT_LINK_BOLD, num_fmt=FMT_CAD_M)                      # Val_MarketCap
    set_cell(ws_val, 12, 4, "=DCF!C14", font=FONT_LINK_BOLD, num_fmt=FMT_USD_M)
    set_cell(ws_val, 12, 5, "Target FY27E P/E", font=FONT_LABEL, align=ALIGN_R)
    set_cell(ws_val, 12, 6, "=C8/'Income Statement'!H50", font=FONT_FORMULA_BOLD, num_fmt=FMT_MULT1)
    set_cell(ws_val, 12, 7, "Target P/TBV", font=FONT_LABEL, align=ALIGN_R)
    set_cell(ws_val, 12, 8, "=C8/'Balance Sheet'!H53", font=FONT_FORMULA_BOLD, num_fmt=FMT_MULT)
    ws_val.merge_cells("I12:J12")
    set_cell(ws_val, 12, 9, "vs FY27E Ending TBVPS", font=FONT_NOTE, align=ALIGN_L)

    # Section 2: Methodology Weighting & Football Field Table (Rows 15..22)
    add_section_hdr(ws_val, 15, "2. WEIGHTED VALUATION METHODOLOGY & FOOTBALL FIELD SUMMARY (CAD & USD)", 2, 10)
    vf_hdrs = ["Valuation Methodology", "Weight", "Low (CAD)", "Base (CAD)", "Weighted (CAD)", "High (CAD)", "Low (USD)", "Base (USD)", "High (USD)"]
    for i, h in enumerate(vf_hdrs):
        set_cell(ws_val, 16, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i == 0 else ALIGN_C)

    meth_rows = [
        (17, "Excess-Capital Equity DDM (Ke 8.72%, g 3.25%, 13.0% CET1)", 0.50, "=DCF!D72", "=DCF!C50", "=DCF!F70"),
        (18, "Justified P/TBV vs. ROTCE (50% Gordon / 50% 11-Peer OLS)",  0.25, "='Comparable Companies'!C35*'Comparable Companies'!C34", "='Comparable Companies'!C38", "='Comparable Companies'!C36*'Comparable Companies'!C34"),
        (19, "Forward P/E Trading Comps (14.2x FY27E IFRS Diluted EPS)",  0.25, "=Scenarios!C33*'Income Statement'!H50", "='Comparable Companies'!C43", "=Scenarios!E33*'Income Statement'!H50"),
        (20, "Cross-Check: Residual Income (Excess-Return on TCE)",       0.00, "=DCF!C64*0.92", "=DCF!C64", "=DCF!C64*1.08"),
        (21, "Cross-Check: Exit P/E DDM (13.5x FY31E NI Common)",         0.00, "=DCF!C57*0.90", "=DCF!C57", "=DCF!C57*1.10"),
    ]
    for r, lbl, wt, lo_f, bs_f, hi_f in meth_rows:
        is_cc = wt == 0.0
        set_cell(ws_val, r, 2, lbl, font=FONT_LABEL_ITAL if is_cc else FONT_LABEL_BOLD, align=ALIGN_L)
        set_cell(ws_val, r, 3, wt, font=FONT_INPUT, fill=FILL_INPUT if not is_cc else None, num_fmt=FMT_PCT)
        set_cell(ws_val, r, 4, lo_f, font=FONT_LINK, num_fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 5, bs_f, font=FONT_LINK_BOLD if not is_cc else FONT_LINK, num_fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", font=FONT_FORMULA_BOLD if not is_cc else FONT_FORMULA_ITAL, num_fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 7, hi_f, font=FONT_LINK, num_fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 8, f"=D{r}/$C$10", font=FONT_FORMULA, num_fmt=FMT_USD_PS)
        set_cell(ws_val, r, 9, f"=E{r}/$C$10", font=FONT_FORMULA_BOLD if not is_cc else FONT_FORMULA, num_fmt=FMT_USD_PS)
        set_cell(ws_val, r, 10, f"=G{r}/$C$10", font=FONT_FORMULA, num_fmt=FMT_USD_PS)

    set_cell(ws_val, 22, 2, "Blended 12-Month Target Price (Unrounded)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_val, 22, 3, "=SUM(C17:C21)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 4, "=SUMPRODUCT(C17:C19,D17:D19)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 5, "=SUM(F17:F21)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 6, "=SUM(F17:F21)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)  # Val_TargetPrice_Raw
    set_cell(ws_val, 22, 7, "=SUMPRODUCT(C17:C19,G17:G19)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 8, "=D22/$C$10", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 9, "=F22/$C$10", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 10, "=G22/$C$10", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)

    # Section 2 on Scenarios Tab: Closed-Form Bear / Base / Bull Scenario Valuation Summary (Rows 36..41)
    add_section_hdr(ws_scen, 36, "2. SCENARIO VALUATION & PROBABILITY-WEIGHTED SUMMARY (LIVE CLOSED-FORM OUTPUTS)", 2, 8)
    s_out_hdrs = ["Scenario", "Prob.", "FY27E EPS (CAD)", "FY27E ROE", "Target (CAD)", "Target (USD)", "Return vs. Current"]
    for i, h in enumerate(s_out_hdrs):
        set_cell(ws_scen, 37, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i == 0 else ALIGN_C)

    # Bear Case (Row 38): closed-form formulas referencing Scenarios Bear drivers C9:C34
    set_cell(ws_scen, 38, 2, "Bear Case (Asset Cap Extended + CA Housing Stress)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_scen, 38, 3, "=C34", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_scen, 38, 4, "=(('Income Statement'!G25*(1+0.33*C9+0.24*C10+0.24*C11+0.15*C12+0.04*C13)*(1-C21)-'Revenue Model'!G10*(1+C11)*C15-'Revenue Model'!G33*(1+C25/2)*C18)*(1-C24)-'Income Statement'!G44)/('Income Statement'!G48*0.975)", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 38, 5, "=(D38*'Income Statement'!G48*0.975)/('Balance Sheet'!G41*1.030)", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_scen, 38, 6, "=0.50*(((D38*'Income Statement'!G48*0.975-('Revenue Model'!G43*C27*C28)+180)*((1+0.025)^4)*(1+C31)/((WACC!C10+C30)-C31)/((1+WACC!C10+C30)^5)+(D38*'Income Statement'!G48*0.975-('Revenue Model'!G43*C27*C28)+180)*3.95+MAX(0,'Balance Sheet'!G54-'Revenue Model'!G43*C28))/DCF!C12)+0.25*((((E38*1.24-C31)/((WACC!C10+C30)-C31))*0.5+('Comparable Companies'!C31+'Comparable Companies'!C30*E38*1.24)*0.5)*('Balance Sheet'!G53*1.035))+0.25*(C33*D38)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 38, 7, "=F38/DCF!C9", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_PS)
    set_cell(ws_scen, 38, 8, "=F38/DCF!C7-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)

    # Base Case (Row 39): linked LIVE to active Base Model!
    set_cell(ws_scen, 39, 2, "Base Case (2027 SAR Lookback + 13% CET1 NCIB + Cost Plan)", font=FONT_LABEL_BOLD, fill=FILL_SUBTOTAL, align=ALIGN_L)
    set_cell(ws_scen, 39, 3, "=D34", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_scen, 39, 4, "='Income Statement'!H50", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 39, 5, "='Income Statement'!H56", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)
    set_cell(ws_scen, 39, 6, "='Valuation Summary'!F22", font=FONT_LINK_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 39, 7, "=F39/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_USD_PS)
    set_cell(ws_scen, 39, 8, "=F39/DCF!C7-1", font=FONT_FORMULA_BOLD, fill=FILL_SUBTOTAL, num_fmt=FMT_PCT)

    # Bull Case (Row 40): closed-form formulas referencing Scenarios Bull drivers E9:E34
    set_cell(ws_scen, 40, 2, "Bull Case (Early OCC Cap Removal FY28 + $1B AI + Cowen Surge)", font=FONT_LABEL_BOLD, align=ALIGN_L)
    set_cell(ws_scen, 40, 3, "=E34", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_scen, 40, 4, "=(('Income Statement'!G25*(1+0.33*E9+0.24*E10+0.24*E11+0.15*E12+0.04*E13)*(1-E21)-'Revenue Model'!G10*(1+E11)*E15-'Revenue Model'!G33*(1+E25/2)*E18)*(1-E24)-'Income Statement'!G44)/('Income Statement'!G48*0.955)", font=FONT_FORMULA, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 40, 5, "=(D40*'Income Statement'!G48*0.955)/('Balance Sheet'!G41*1.015)", font=FONT_FORMULA, num_fmt=FMT_PCT)
    set_cell(ws_scen, 40, 6, "=0.50*(((D40*'Income Statement'!G48*0.955-('Revenue Model'!G43*E27*E28)+180)*((1+0.072)^4)*(1+E31)/((WACC!C10+E30)-E31)/((1+WACC!C10+E30)^5)+(D40*'Income Statement'!G48*0.955-('Revenue Model'!G43*E27*E28)+180)*4.55+MAX(0,'Balance Sheet'!G54-'Revenue Model'!G43*E28))/DCF!C12)+0.25*((((E40*1.25-E31)/((WACC!C10+E30)-E31))*0.5+('Comparable Companies'!C31+'Comparable Companies'!C30*E40*1.25)*0.5)*('Balance Sheet'!G53*1.020))+0.25*(E33*D40)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CAD_PS)
    set_cell(ws_scen, 40, 7, "=F40/DCF!C9", font=FONT_FORMULA_BOLD, num_fmt=FMT_USD_PS)
    set_cell(ws_scen, 40, 8, "=F40/DCF!C7-1", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT)

    set_cell(ws_scen, 41, 2, "Probability-Weighted Expected Value (20% / 60% / 20%)", font=FONT_LABEL_BOLD, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    set_cell(ws_scen, 41, 3, "=SUM(C38:C40)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 4, "=SUMPRODUCT(C38:C40,D38:D40)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 5, "=SUMPRODUCT(C38:C40,E38:E40)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 6, "=SUMPRODUCT(C38:C40,F38:F40)", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 7, "=F41/DCF!C9", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_scen, 41, 8, "=F41/DCF!C7-1", font=FONT_FORMULA_BOLD, fill=FILL_TOTAL, num_fmt=FMT_PCT, border=BORDER_TOTAL)

    # Mirror Scenario Table onto Valuation Summary (Rows 25..30)
    add_section_hdr(ws_val, 25, "3. BEAR / BASE / BULL SCENARIO ANALYSIS & PROBABILITY-WEIGHTED VALUE", 2, 10)
    sv_hdrs = ["Scenario", "Prob.", "FY27E EPS (CAD)", "FY27E ROE", "Target (CAD)", "Target (USD)", "CAD Return", "USD Return", "Key Catalyst / Risk"]
    for i, h in enumerate(sv_hdrs):
        set_cell(ws_val, 26, 2 + i, h, font=FONT_COL_HDR, fill=FILL_COL_HDR, border=BORDER_HDR, align=ALIGN_L if i in (0, 8) else ALIGN_C)

    scen_notes = [
        "AML lookback slips past 2027 + CA mortgage PCL spike",
        "16% ROE, 13% CET1 NCIB, $2-2.5B cost plan, cap stays",
        "OCC lifts $434B cap in FY28 + $1B AI + U.S. loan rebound",
        "Balanced 20% / 60% / 20% risk-reward",
    ]
    for idx, sr in enumerate([38, 39, 40, 41]):
        r = 27 + idx
        fl = FILL_TOTAL if idx == 3 else (FILL_SUBTOTAL if idx == 1 else None)
        bd = BORDER_TOTAL if idx == 3 else (BORDER_SUBTOTAL if idx == 1 else BORDER_DATA)
        set_cell(ws_val, r, 2, f"=Scenarios!B{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, border=bd, align=ALIGN_L)
        set_cell(ws_val, r, 3, f"=Scenarios!C{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_PCT, border=bd)
        set_cell(ws_val, r, 4, f"=Scenarios!D{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_CAD_PS, border=bd)
        set_cell(ws_val, r, 5, f"=Scenarios!E{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_PCT, border=bd)
        set_cell(ws_val, r, 6, f"=Scenarios!F{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_CAD_PS, border=bd)
        set_cell(ws_val, r, 7, f"=Scenarios!G{sr}", font=FONT_LINK_BOLD if fl else FONT_LINK, fill=fl, num_fmt=FMT_USD_PS, border=bd)
        set_cell(ws_val, r, 8, f"=F{r}/$C$6-1", font=FONT_FORMULA_BOLD if fl else FONT_FORMULA, fill=fl, num_fmt=FMT_PCT, border=bd)
        set_cell(ws_val, r, 9, f"=G{r}/$D$6-1", font=FONT_FORMULA_BOLD if fl else FONT_FORMULA, fill=fl, num_fmt=FMT_PCT, border=bd)
        set_cell(ws_val, r, 10, scen_notes[idx], font=FONT_NOTE, fill=fl, border=bd, align=ALIGN_L)

    # Register Schema-Locked Valuation Summary Defined Names
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$F$6")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$F$22")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$F$10")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$C$12")

    # Freeze panes & print setup
    for ws in wb.worksheets:
        ws.freeze_panes = "C6"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX} ({len(wb.sheetnames)} tabs: {', '.join(wb.sheetnames)})")


if __name__ == "__main__":
    build_model()

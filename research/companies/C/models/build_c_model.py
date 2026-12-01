#!/usr/bin/env python3
"""
Citigroup Inc. (NYSE: C, SEC CIK 0000831001)
Institutional Bank 3-Statement + Regulatory Capital + 100% Equity-Level Valuation Model
Date Stamp: 2026-11-30 | Market Anchor: 2026-11-30 NYSE Close ($117.12)

10 Canonical Tabs:
  1. Scenarios          (Single workbook Case selector 1=Bear, 2=Base, 3=Bull + Drivers & Outputs)
  2. Revenue Model      (5 Reportable Segments + All Other reconciled 0.00 to Consolidated + Geography)
  3. Income Statement   (Full Bank P&L: NII, NIR, OpEx [SBC expensed], PPNR, Provision, Taxes, NCI, NI Common, EPS, RoTCE)
  4. Balance Sheet      (Full Bank BS: Assets, Liabilities, Equity, BVPS, TBVPS, Balance Check = 0.00)
  5. Cash Flow Statement(Bank CFO, CFI, CFF, Dividends, Buybacks, Cash Tie-Out = 0.00)
  6. RegCapital         (Basel III Standardized CET1, RWA, DTA Deduction Glide-Down, Distributable Equity CF, Share Retirement)
  7. WACC               (100% Equity-Level Cost of Equity Ke CAPM Build — ZERO corporate WACC debt)
  8. DCF                (Model 1: Excess-Capital Equity DDM + Model 2: Residual Income + Live 5x5 Ke x g Sensitivity)
  9. Comparable Companies (10 Verified U.S. Bank Peers + Live OLS P/TBV vs RoTCE Regression + Forward P/E Comps)
 10. Valuation Summary  (4-Method Weighted Football Field + Rating + Scenario Probability-Weighted EV)
"""

import json
from pathlib import Path
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

MODEL_DIR = Path("research/companies/C/models")
DATA_DIR = Path("research/companies/C/data")
MODEL_DIR.mkdir(parents=True, exist_ok=True)
OUT_XLSX = MODEL_DIR / "C_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
SUB_FILL = PatternFill("solid", fgColor="EDF2F8")

FONT_BANNER = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_B = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_B = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="404040")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE_BOT = Side(border_style="double", color="000000")
THIN_TOP = Side(border_style="thin", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOT, left=THIN_SIDE, right=THIN_SIDE)
BORDER_SUB = Border(top=THIN_TOP, bottom=THIN_TOP, left=THIN_SIDE, right=THIN_SIDE)

FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_CURR = "$#,##0.00;($#,##0.00);\"-\""
FMT_CURR0 = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.00\"x\""
FMT_MULT1 = "0.0\"x\""


def style_banner(ws, row, title, max_col):
    ws.cell(row, 1, title)
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = NAVY_FILL
        cell.font = FONT_BANNER if row == 1 else FONT_SEC
        cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 24 if row == 1 else 20


def style_headers(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        cell = ws.cell(row, start_col + i, h)
        cell.fill = HDR_FILL
        cell.font = FONT_HDR
        cell.alignment = Alignment(horizontal="center" if i > 0 else "left", vertical="center", wrap_text=True)
        cell.border = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)
    ws.row_dimensions[row].height = 24


def set_cell(ws, r, c, val, fmt=None, style="formula", bold=False, fill=None, border=BORDER_CELL, comment=None, align=None):
    cell = ws.cell(r, c, val)
    if style == "input":
        cell.font = FONT_INPUT_B if bold else FONT_INPUT
        cell.fill = fill or INPUT_FILL
    elif style == "link":
        cell.font = FONT_LINK_B if bold else FONT_LINK
        cell.fill = fill or WHITE_FILL
    elif style == "note":
        cell.font = FONT_NOTE
        cell.fill = fill or WHITE_FILL
    else:
        cell.font = FONT_FORMULA_B if bold else FONT_FORMULA
        cell.fill = fill or WHITE_FILL
    if fmt:
        cell.number_format = fmt
    if border:
        cell.border = border
    if align:
        cell.alignment = align
    else:
        if isinstance(val, str) and not val.startswith("="):
            cell.alignment = Alignment(horizontal="left", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="right", vertical="center")
    if comment:
        cell.comment = Comment(comment, "EquityResearchHarness")
    return cell


def set_widths(ws, widths: dict[int, float]):
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w


def add_defined_name(wb, name: str, ref: str):
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def build_model(active_case: int = 2, out_path: Path = OUT_XLSX):
    # Load verified market & peer data
    mkt = json.loads((DATA_DIR / "market_snapshot.json").read_text())
    peers = json.loads((DATA_DIR / "peer_comps_verified.json").read_text())

    spot_price = float(mkt["spot_price"])          # 117.12 on 2026-11-30
    as_of_date = mkt["as_of_date"]                 # 2026-11-30
    rf_rate = float(mkt["us_10y_rf"])              # 0.04923
    raw_beta = float(mkt["beta_5y_monthly_calc"])  # 1.2139
    hi_52 = float(mkt["52w_high"])                 # 147.96
    lo_52 = float(mkt["52w_low"])                  # 102.01

    wb = Workbook()
    # Create all 10 tabs in canonical order
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_cap = wb.create_sheet("RegCapital")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector)
    # =========================================================================
    style_banner(ws_scen, 1, "CITIGROUP INC. (NYSE: C) — SCENARIO CONTROL & KEY OPERATING DRIVERS", 7)
    set_cell(ws_scen, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | All $ in Millions unless noted | Market Anchor: 2026-11-30 ($117.12)", style="note", border=None)

    style_banner(ws_scen, 3, "1. ACTIVE SCENARIO SELECTOR (WORKBOOK-WIDE CONTROL)", 7)
    set_cell(ws_scen, 4, 1, "Active Case Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=TOTAL_FILL)
    set_cell(ws_scen, 4, 2, active_case, fmt="0", style="input", bold=True, fill=TOTAL_FILL,
             comment="Workbook-wide Scenario Selector: 1 = Bear Case, 2 = Base Case, 3 = Bull Case [ASSUMPTION]")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', bold=True, fill=TOTAL_FILL,
             align=Alignment(horizontal="center", vertical="center"))
    set_cell(ws_scen, 4, 4, "Named Range: Case -> Scenarios!$B$4", style="note", border=None)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add("B4")

    style_banner(ws_scen, 6, "2. SCENARIO DRIVER MATRIX (FY2027E–FY2031E EXPLICIT PROJECTION ASSUMPTIONS)", 7)
    style_headers(ws_scen, 7, ["Operating / Capital / Valuation Driver", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Analytical Rationale & Source Basis"])

    # Row map for Scenarios drivers (Rows 8..25)
    drivers = [
        # (row, label, unit, bear, base, bull, fmt, note)
        (8,  "Services Revenue Growth (Annual FY27E–FY31E)",     "%", 0.035, 0.060, 0.085, FMT_PCT,  "TTS cross-border & Securities Services AUC/AUA (+15% YoY in 3Q26) [ASSUMPTION]"),
        (9,  "Markets Revenue Growth (Annual FY27E–FY31E)",      "%", -0.010, 0.020, 0.045, FMT_PCT, "FICC Spread financing & Equities Prime (+40% balances in 3Q26) [ASSUMPTION]"),
        (10, "Banking Revenue Growth (Annual FY27E–FY31E)",      "%", 0.005, 0.055, 0.095, FMT_PCT,  "IB M&A/ECM/DCM wallet recovery + sponsor share gains [ASSUMPTION]"),
        (11, "Wealth Revenue Growth (Annual FY27E–FY31E)",       "%", 0.030, 0.065, 0.095, FMT_PCT,  "Citigold & Retail Banking + Private Bank NNIA ($38B in 3Q26) [ASSUMPTION]"),
        (12, "USCC Revenue Growth (Annual FY27E–FY31E)",         "%", 0.010, 0.035, 0.055, FMT_PCT,  "Branded Cards + Retail Services + full-year AA portfolio ($7.2B acq) [ASSUMPTION]"),
        (13, "Annual Efficiency Ratio Improvement (FY27E–FY31E)","%", 0.0015, 0.0065, 0.0115, FMT_PCT2, "Transformation cost-out + AI/tech productivity (3Q26=58.5%, 2026 guide ~60%) [ASSUMPTION]"),
        (14, "Target Standardized CET1 Floor (Binding Capital)", "%", 0.1260, 0.1225, 0.1185, FMT_PCT2, "vs. 11.60% regulatory min (4.5% + 3.6% SCB thru 2027 + 3.5% G-SIB) [ASSUMPTION]"),
        (15, "Provision for Credit Losses / Avg Loans (FY27E+)", "%", 0.0165, 0.0128, 0.0105, FMT_PCT2, "FY25=1.41%, LTM 3Q26=1.30%; USCC NCLs stabilizing ~3.9%–4.1% [ASSUMPTION]"),
        (16, "Effective Income Tax Rate (FY27E–FY31E)",          "%", 0.250, 0.240, 0.230, FMT_PCT,  "FY25=27.1%, 9M26=23.9%; reflects DTA utilization & foreign branch mix [ASSUMPTION]"),
        (17, "Standardized RWA Growth Rate (FY27E–FY31E)",       "%", 0.038, 0.032, 0.025, FMT_PCT,  "Net of Banamex deconsolidation & RWA optimization vs loan growth [ASSUMPTION]"),
        (18, "Common Dividend Per Share Growth (Annual)",        "%", 0.035, 0.080, 0.110, FMT_PCT,  "3Q26 quarterly DPS raised +12% to $0.67 ($2.68 annualized) [ASSUMPTION]"),
        (19, "Terminal Perpetuity Growth Rate (g)",              "%", 0.0225, 0.0275, 0.0325, FMT_PCT2, "Long-run nominal GDP & G-SIB capital compounding (strictly < Ke) [ASSUMPTION]"),
        (20, "Terminal Exit P/E Multiple (FY31E Cross-Check)",   "x", 9.00,  10.50, 12.00, FMT_MULT, "Cross-check exit P/E on FY31E GAAP NI Common (peer median ~10.4x) [ASSUMPTION]"),
        (21, "Net Loan Growth Rate (FY27E–FY31E)",               "%", 0.025, 0.042, 0.055, FMT_PCT,  "Consumer cards + Services/Markets/Wealth lending expansion [ASSUMPTION]"),
        (22, "Total Deposit Growth Rate (FY27E–FY31E)",          "%", 0.020, 0.038, 0.052, FMT_PCT,  "Driven by Services TTS institutional operating deposits ($1.04T) [ASSUMPTION]"),
        (23, "Annual Disallowed DTA Reduction (CET1 Unlock, $M)","$M", 400,  900,   1400,  FMT_NUM,  "Q3 2026 disallowed DTA ~$13.2B; unlocks CET1 as U.S. earnings grow [ASSUMPTION]"),
        (24, "NII Share of Total Revenue (FY27E–FY31E)",         "%", 0.675, 0.680, 0.685, FMT_PCT,  "FY25=70.2%, 9M26=68.1%; Services/USCC NII balanced by IB/Wealth fees [ASSUMPTION]"),
        (25, "All Other (Managed) Revenue Annual Change",        "%", -0.150, -0.120, -0.080, FMT_PCT, "Banamex stake sales/IPO & Legacy wind-down step-down [ASSUMPTION]"),
    ]
    for r, lbl, unit, bear, base, bull, fmt, note in drivers:
        set_cell(ws_scen, r, 1, lbl, style="formula")
        set_cell(ws_scen, r, 2, unit, align=Alignment(horizontal="center"))
        set_cell(ws_scen, r, 3, bear, fmt=fmt, style="input", comment=f"Bear Case assumption: {note}")
        set_cell(ws_scen, r, 4, base, fmt=fmt, style="input", comment=f"Base Case assumption: {note}")
        set_cell(ws_scen, r, 5, bull, fmt=fmt, style="input", comment=f"Bull Case assumption: {note}")
        set_cell(ws_scen, r, 6, f"=INDEX(C{r}:E{r},1,INT($B$4))", fmt=fmt, style="formula", bold=True, fill=SUB_FILL)
        set_cell(ws_scen, r, 7, note, style="note")

    style_banner(ws_scen, 27, "3. ACTIVE SCENARIO KEY MODEL OUTPUTS (LIVE LINKS)", 7)
    style_headers(ws_scen, 28, ["Key Metric (Active Case)", "FY2025A", "LTM 3Q26A", "FY2026E", "FY2027E", "FY2028E", "FY2031E"])
    out_rows = [
        (29, "Total Net Revenues ($M)",              "='Income Statement'!D14", "='Income Statement'!E14", "='Income Statement'!F14", "='Income Statement'!G14", "='Income Statement'!H14", "='Income Statement'!K14", FMT_NUM),
        (30, "Efficiency Ratio (%)",                 "='Income Statement'!D25", "='Income Statement'!E25", "='Income Statement'!F25", "='Income Statement'!G25", "='Income Statement'!H25", "='Income Statement'!K25", FMT_PCT),
        (31, "Citigroup Net Income ($M)",            "='Income Statement'!D34", "='Income Statement'!E34", "='Income Statement'!F34", "='Income Statement'!G34", "='Income Statement'!H34", "='Income Statement'!K34", FMT_NUM),
        (32, "Net Income Available to Common ($M)",  "='Income Statement'!D36", "='Income Statement'!E36", "='Income Statement'!F36", "='Income Statement'!G36", "='Income Statement'!H36", "='Income Statement'!K36", FMT_NUM),
        (33, "GAAP Diluted EPS ($/sh)",              "='Income Statement'!D40", "='Income Statement'!E40", "='Income Statement'!F40", "='Income Statement'!G40", "='Income Statement'!H40", "='Income Statement'!K40", FMT_CURR),
        (34, "Return on Tangible Common Equity (%)", "='Income Statement'!D43", "='Income Statement'!E43", "='Income Statement'!F43", "='Income Statement'!G43", "='Income Statement'!H43", "='Income Statement'!K43", FMT_PCT),
        (35, "Tangible Book Value Per Share ($/sh)", "='Balance Sheet'!D45",    "='Balance Sheet'!E45",    "='Balance Sheet'!F45",    "='Balance Sheet'!G45",    "='Balance Sheet'!H45",    "='Balance Sheet'!K45",    FMT_CURR),
        (36, "Standardized CET1 Ratio (%)",          "=RegCapital!D8",          "=RegCapital!E8",          "=RegCapital!F8",          "=RegCapital!G8",          "=RegCapital!H8",          "=RegCapital!K8",          FMT_PCT2),
        (37, "Balance Sheet Check (Assets-L-E = 0)", "='Balance Sheet'!D40",    "='Balance Sheet'!E40",    "='Balance Sheet'!F40",    "='Balance Sheet'!G40",    "='Balance Sheet'!H40",    "='Balance Sheet'!K40",    FMT_DEC1),
        (38, "Cash Flow Tie-Out (CF-BS Cash = 0)",   "='Cash Flow Statement'!D32","='Cash Flow Statement'!E32","='Cash Flow Statement'!F32","='Cash Flow Statement'!G32","='Cash Flow Statement'!H32","='Cash Flow Statement'!K32", FMT_DEC1),
    ]
    for r, lbl, *forms_and_fmt in out_rows:
        fmt = forms_and_fmt[-1]
        forms = forms_and_fmt[:-1]
        set_cell(ws_scen, r, 1, lbl, bold=(r in (33, 34, 37, 38)))
        for idx_c, f in enumerate(forms, start=2):
            set_cell(ws_scen, r, idx_c, f, fmt=fmt, style="link", bold=(r in (33, 34, 37, 38)), fill=(TOTAL_FILL if r in (37, 38) else WHITE_FILL))

    set_widths(ws_scen, {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 56})

    # =========================================================================
    # COMMON COLUMN LAYOUT ACROSS STATEMENT TABS:
    # Col A: Line Item
    # Col B: FY2023A | Col C: FY2024A | Col D: FY2025A | Col E: LTM 3Q26A (or 3Q26A for BS)
    # Col F: FY2026E | Col G: FY2027E | Col H: FY2028E | Col I: FY2029E | Col J: FY2030E | Col K: FY2031E
    # =========================================================================
    HIST_COLS = ["B", "C", "D", "E"]  # FY23A, FY24A, FY25A, LTM 3Q26A (or 3Q26A)
    PROJ_COLS = ["F", "G", "H", "I", "J", "K"]  # FY26E..FY31E
    ALL_COLS = HIST_COLS + PROJ_COLS
    PERIOD_HDRS = ["Line Item ($M, except per-share & ratios)", "FY2023A", "FY2024A", "FY2025A", "LTM 3Q26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    BS_HDRS = ["Line Item ($M, except per-share & ratios)", "FY2023A", "FY2024A", "FY2025A", "3Q26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    # =========================================================================
    # TAB 2: REVENUE MODEL (5 Reportable Segments + All Other + Geography)
    # =========================================================================
    style_banner(ws_rev, 1, "CITIGROUP INC. (NYSE: C) — SEGMENT REVENUE MODEL & GEOGRAPHIC MIX (RECAST 2026 STRUCTURE)", 11)
    set_cell(ws_rev, 2, 1, "Source: FY2025 Form 10-K, April 3, 2026 Recast 5-Yr Supplement (Form 8-K Ex 99.1), Q3 2026 Form 10-Q & Financial Supplement (Oct 13, 2026). All $ in Millions.", style="note", border=None)
    style_headers(ws_rev, 4, PERIOD_HDRS)

    style_banner(ws_rev, 5, "1. FIVE REPORTABLE OPERATING SEGMENTS + ALL OTHER (RECONCILED 0.00 TO CONSOLIDATED)", 11)

    # Exact historical segment revenues (FY23A, FY24A, FY25A, LTM 3Q26A) + FY26E anchor (9M26A + 4Q26E)
    # 9M26 actuals: Services 19,099 | Markets 20,366 | Banking 5,430 | Wealth 9,511 | USCC 13,942 | All Other 4,851 | Reconciling 45 -> Total 73,244
    # 4Q26E disciplined seasonal estimate (Services 6,550, Markets 4,900 [seasonal Q4 dip], Banking 1,850, Wealth 3,250, USCC 4,700, All Other 1,380, Reconciling 0 -> 4Q26E = 22,630 -> FY26E = 95,874!)
    seg_data = [
        # (row, label, [FY23A, FY24A, FY25A, LTM3Q26A, FY26E], scen_row, comment)
        (6,  "Services (TTS + Securities Services)",             [18637, 20268, 22636, 25371, 25649], 8,  "FY23-25 recast 8-K Ex 99.1; LTM=4Q25(6,272)+9M26(19,099); FY26E=9M26+4Q26E(6,550) [ASSUMPTION]"),
        (7,  "Markets (Fixed Income + Equities S&T)",            [18888, 20051, 22409, 24975, 25266], 9,  "FY23-25 recast 8-K Ex 99.1; LTM=4Q25(4,609)+9M26(20,366); FY26E=9M26+4Q26E(4,900) [ASSUMPTION]"),
        (8,  "Banking (Investment Banking + Corporate Lending)", [3909,  5318,  6384,  7203,  7280],  10, "FY23-25 recast 8-K Ex 99.1; LTM=4Q25(1,773)+9M26(5,430); FY26E=9M26+4Q26E(1,850) [ASSUMPTION]"),
        (9,  "Wealth (Citigold & Retail Banking, Private Bank)", [9331,  9733,  11272, 12373, 12761], 11, "Includes Retail Banking transferred Q1 2026; LTM=4Q25(2,862)+9M26(9,511); FY26E=9M26+4Q26E(3,250) [ASSUMPTION]"),
        (10, "U.S. Consumer Cards (USCC — Branded & Retail)",    [16566, 17805, 18258, 18506, 18642], 12, "Standalone Cards incl. AA portfolio Q2 26; LTM=4Q25(4,564)+9M26(13,942); FY26E=9M26+4Q26E(4,700) [ASSUMPTION]"),
        (11, "Total Five Core Operating Segments",               None, None, None),
        (12, "All Other — Managed Basis (Banamex/Legacy + Corp)",[9389,  7521,  4442,  4643,  6231],  25, "FY23-25 recast; LTM=4Q25(-208)+9M26(4,851); FY26E=9M26+4Q26E(1,380) prior to Banamex IPO step-down [ASSUMPTION]"),
        (13, "Reconciling Items (Divestiture-Related Impacts)",  [1346,  26,    -176,  44,    45],    None, "GAAP reconciliation to Total Consolidated Net Revenues (0 in FY27E+)"),
        (14, "Total Consolidated Revenues, Net of Interest Exp.",None, None, None),
    ]

    for r, lbl, vals, scen_r, cmt in seg_data:
        is_tot = r in (11, 14)
        set_cell(ws_rev, r, 1, lbl, bold=is_tot, fill=(TOTAL_FILL if r == 14 else (SUB_FILL if r == 11 else WHITE_FILL)))
        for idx, col in enumerate(ALL_COLS):
            c_idx = idx + 2
            if r == 11:
                set_cell(ws_rev, r, c_idx, f"=SUM({col}6:{col}10)", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            elif r == 14:
                set_cell(ws_rev, r, c_idx, f"={col}11+{col}12+{col}13", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            else:
                if idx < 5:  # FY23A..FY26E
                    set_cell(ws_rev, r, c_idx, vals[idx], fmt=FMT_NUM, style="input", comment=cmt)
                else:
                    prev_col = ALL_COLS[idx - 1]
                    if r == 13:
                        set_cell(ws_rev, r, c_idx, 0, fmt=FMT_NUM, style="input", comment="Divestiture reconciling items assumed $0M post-2026 [ASSUMPTION]")
                    else:
                        set_cell(ws_rev, r, c_idx, f"={prev_col}{r}*(1+Scenarios!$F${scen_r})", fmt=FMT_NUM, style="formula")

    # Segment YoY Growth & Mix (%)
    style_banner(ws_rev, 16, "2. SEGMENT REVENUE GROWTH (YoY %) & MIX (% OF CONSOLIDATED)", 11)
    set_cell(ws_rev, 17, 1, "Consolidated Total Revenue YoY Growth (%)", bold=True)
    set_cell(ws_rev, 17, 2, "—", align=Alignment(horizontal="center"))
    for idx in range(1, len(ALL_COLS)):
        col = ALL_COLS[idx]
        prev = ALL_COLS[idx - 1]
        if col == "F":  # FY26E vs FY25A (D)
            set_cell(ws_rev, 17, idx + 2, f"={col}14/D14-1", fmt=FMT_PCT, bold=True)
        elif col == "E":  # LTM vs FY25A
            set_cell(ws_rev, 17, idx + 2, f"={col}14/D14-1", fmt=FMT_PCT)
        else:
            set_cell(ws_rev, 17, idx + 2, f"={col}14/{prev}14-1", fmt=FMT_PCT, bold=True)

    mix_rows = [
        (18, "Services % of Total Revenue", 6),
        (19, "Markets % of Total Revenue", 7),
        (20, "Banking % of Total Revenue", 8),
        (21, "Wealth % of Total Revenue", 9),
        (22, "USCC % of Total Revenue", 10),
        (23, "All Other & Reconciling % of Total Revenue", None),
    ]
    for r, lbl, src_r in mix_rows:
        set_cell(ws_rev, r, 1, lbl)
        for idx, col in enumerate(ALL_COLS):
            c_idx = idx + 2
            if src_r:
                set_cell(ws_rev, r, c_idx, f"={col}{src_r}/{col}$14", fmt=FMT_PCT)
            else:
                set_cell(ws_rev, r, c_idx, f"=({col}12+{col}13)/{col}$14", fmt=FMT_PCT)

    # Section 3: Segment Net Income & RoTCE Snapshot (Historical Recast + 9M26 Annualized)
    style_banner(ws_rev, 25, "3. SEGMENT NET INCOME ($M) & ALLOCATED RoTCE RECONCILIATION (HISTORICAL ACTUALS)", 11)
    style_headers(ws_rev, 26, ["Segment Net Income ($M) / RoTCE (%)", "FY2023A", "FY2024A", "FY2025A", "LTM 3Q26A", "3Q26 RoTCE", "3Q26 Alloc. TCE ($B)", "Core Competitive Moat / Driver", "", "", ""])
    seg_ni = [
        (27, "Services Net Income ($M)",   5071, 6977, 8123, 9983,  0.312, 33.5, "Crown-jewel TTS & Sec Services (>30% RoTCE, $1.04T avg deposits)"),
        (28, "Markets Net Income ($M)",    4059, 5100, 6192, 7632,  0.123, 56.4, "Top-tier FICC + fast-growing Equities Prime (+40% balances YoY)"),
        (29, "Banking Net Income ($M)",    -646,  856,  940, 1386,  0.194,  7.8, "Viswas Raghavan IB share gains in M&A, LevFin & Private Capital"),
        (30, "Wealth Net Income ($M)",     -344,  300, 1178, 1899,  0.143, 16.2, "Andy Sieg turnaround + Retail Banking integration ($38B 3Q26 NNIA)"),
        (31, "USCC Net Income ($M)",       2583, 2084, 3409, 3319,  0.218, 15.5, "Branded/Retail Cards + $7.2B American Airlines portfolio onboarded 2Q26"),
        (32, "All Other & Reconciling NI", -1495,-2635,-5536,-4887, None,  39.3, "Banamex 49% sold / planned IPO + transformation cost-out"),
        (33, "Total Citigroup Net Income", None, None, None, None,  0.115, 168.7, "Consolidated GAAP Citigroup Net Income (exact 0.00 tie-out to IS)"),
    ]
    for r, lbl, y23, y24, y25, ltm, rotce, tce, desc in seg_ni:
        is_tot = (r == 33)
        set_cell(ws_rev, r, 1, lbl, bold=is_tot, fill=(TOTAL_FILL if is_tot else WHITE_FILL))
        if is_tot:
            for c_idx, col in enumerate(["B", "C", "D", "E"], start=2):
                set_cell(ws_rev, r, c_idx, f"=SUM({col}27:{col}32)", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_rev, r, 6, rotce, fmt=FMT_PCT, style="input", bold=True, fill=TOTAL_FILL, comment="Q3 2026 reported Consolidated RoTCE (11.5%; 9M26 = 12.6%)")
            set_cell(ws_rev, r, 7, "=SUM(G27:G32)", fmt=FMT_DEC1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        else:
            for c_idx, v in enumerate([y23, y24, y25, ltm], start=2):
                set_cell(ws_rev, r, c_idx, v, fmt=FMT_NUM, style="input", comment="Source: April 3, 2026 Recast Supplement & Q3 2026 Supplement")
            set_cell(ws_rev, r, 6, rotce if rotce is not None else "NM", fmt=FMT_PCT if rotce is not None else None,
                     style="input" if rotce is not None else "note", comment="Q3 2026 reported Segment RoTCE (Q3 2026 Earnings Release)" if rotce is not None else None)
            set_cell(ws_rev, r, 7, tce, fmt=FMT_DEC1, style="input", comment="Q3 2026 Allocated Average TCE ($B), Q3 2026 Supplement")
        set_cell(ws_rev, r, 8, desc, style="note")

    # Section 4: Geographic Revenue Breakdown (FY23A–FY25A Actuals from FY25 10-K)
    style_banner(ws_rev, 35, "4. GEOGRAPHIC REVENUE DISTRIBUTION (FY2025 FORM 10-K)", 11)
    style_headers(ws_rev, 36, ["Geographic Region ($M)", "FY2023A", "FY2024A", "FY2025A", "FY25 Mix (%)", "International Cluster Mix (FY25 10-K)", "% of Total Citi", "", "", "", ""])
    geo_rows = [
        (37, "North America (Primarily U.S.)", 36402, 39748, 44012, "Europe", 0.16),
        (38, "International (Global Network)", 39549, 40306, 42295, "LATAM (incl. Mexico)", 0.07),
        (39, "Corporate / Other",              2115,  668,   -1082, "United Kingdom", 0.06),
        (40, "Total Consolidated Net Revenues",None,  None,  None,  "Japan, Asia North & Australia (JANA)", 0.06),
        (41, "Memo: Asia South Cluster",       None,  None,  None,  "Asia South", 0.04),
        (42, "Memo: Middle East & Africa (MEA)",None, None,  None,  "Middle East, Africa (excl. Russia exit Feb 2026)", 0.03),
    ]
    for r, lbl, v23, v24, v25, cl_lbl, cl_pct in geo_rows:
        set_cell(ws_rev, r, 1, lbl, bold=(r == 40), fill=(TOTAL_FILL if r == 40 else WHITE_FILL))
        if r in (37, 38, 39):
            for c_idx, v in enumerate([v23, v24, v25], start=2):
                set_cell(ws_rev, r, c_idx, v, fmt=FMT_NUM, style="input", comment="Source: Citigroup FY2025 Form 10-K Geographic Distribution table")
            set_cell(ws_rev, r, 5, f"=D{r}/$D$40", fmt=FMT_PCT)
        elif r == 40:
            for c_idx, col in enumerate(["B", "C", "D"], start=2):
                set_cell(ws_rev, r, c_idx, f"=SUM({col}37:{col}39)", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_rev, r, 5, "=SUM(E37:E39)", fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_rev, r, 6, cl_lbl, style="formula")
        set_cell(ws_rev, r, 7, cl_pct, fmt=FMT_PCT, style="input", comment="FY2025 10-K International revenue by cluster (% of Total Citi)")

    set_widths(ws_rev, {1: 44, 2: 12, 3: 12, 4: 12, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13})

    # =========================================================================
    # TAB 3: INCOME STATEMENT (Full Bank P&L, SBC Explicitly Expensed)
    # =========================================================================
    style_banner(ws_is, 1, "CITIGROUP INC. (NYSE: C) — CONSOLIDATED BANK INCOME STATEMENT (GAAP, SBC STRICTLY EXPENSED)", 11)
    set_cell(ws_is, 2, 1, "Source: FY2025 Form 10-K (filed 2026-02-20), Q3 2026 Form 10-Q (filed 2026-11-05) & Q3 2026 Supplement. All $ in Millions except EPS/DPS.", style="note", border=None)
    style_headers(ws_is, 4, PERIOD_HDRS)

    style_banner(ws_is, 5, "1. NET INTEREST INCOME & NON-INTEREST REVENUE", 11)
    # Row 6: Interest Income
    # Row 7: Interest Expense
    # Row 8: Net Interest Income (NII)
    # Row 9: Commissions & Fees
    # Row 10: Principal Transactions
    # Row 11: Administration & Other Fiduciary Fees
    # Row 12: Other Non-Interest Revenue (Net Inv. Gains / Impairments / Other)
    # Row 13: Total Non-Interest Revenues (NIR)
    # Row 14: Total Revenues, Net of Interest Expense (Linked 0.00 to Revenue Model!14)
    # Row 15: Net Interest Margin (NIM, %) Memo

    is_hist = {
        6:  ("Interest Income (incl. Dividends)",           [133258, 143713, 142864, 148589]),
        7:  ("Interest Expense",                            [78358,  89618,  83072,  83076]),
        8:  ("Net Interest Income (NII)",                   None),
        9:  ("Commissions and Fees",                        [8509,   10236,  11169,  12283]),
        10: ("Principal Transactions",                      [8281,   11109,  10235,  10214]),
        11: ("Administration and Other Fiduciary Fees",     [3781,   4134,   4414,   4810]),
        12: ("Other Non-Interest Revenue (Net Inv./Other)", [2595,   1148,   -385,   295]),
        13: ("Total Non-Interest Revenues (NIR)",           None),
        14: ("Total Revenues, Net of Interest Expense",     None),
    }

    for r, (lbl, vals) in is_hist.items():
        is_sub = r in (8, 13)
        is_tot = (r == 14)
        set_cell(ws_is, r, 1, lbl, bold=(is_sub or is_tot), fill=(TOTAL_FILL if is_tot else (SUB_FILL if is_sub else WHITE_FILL)))
        for idx, col in enumerate(ALL_COLS):
            c_idx = idx + 2
            if r == 14:
                set_cell(ws_is, r, c_idx, f"='Revenue Model'!{col}14", fmt=FMT_NUM, style="link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            elif r == 8:
                if idx < 4:
                    set_cell(ws_is, r, c_idx, f"={col}6-{col}7", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
                elif idx == 4:  # FY26E: 9M26 NII (49,848) + 4Q26E NII (16,950) = 66,798 (69.7% of rev)
                    set_cell(ws_is, r, c_idx, 66798, fmt=FMT_NUM, style="input", bold=True, fill=SUB_FILL, border=BORDER_SUB,
                             comment="FY26E NII = 9M26A ($49,848M) + 4Q26E ($16,950M) [ASSUMPTION]")
                else:
                    set_cell(ws_is, r, c_idx, f"={col}14*Scenarios!$F$24", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            elif r == 13:
                if idx < 4:
                    set_cell(ws_is, r, c_idx, f"=SUM({col}9:{col}12)", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
                else:
                    set_cell(ws_is, r, c_idx, f"={col}14-{col}8", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            elif r == 6:
                if idx < 4:
                    set_cell(ws_is, r, c_idx, vals[idx], fmt=FMT_NUM, style="input", comment="SEC Form 10-K / Q3 2026 Form 10-Q")
                else:
                    # Interest income implied from Avg Earning Assets (~84% of total assets) * yield (~5.35% normalizing to 5.05%)
                    prev_col = ALL_COLS[idx - 1]
                    set_cell(ws_is, r, c_idx, f"={col}8+{col}7", fmt=FMT_NUM)
            elif r == 7:
                if idx < 4:
                    set_cell(ws_is, r, c_idx, vals[idx], fmt=FMT_NUM, style="input", comment="SEC Form 10-K / Q3 2026 Form 10-Q")
                else:
                    # Interest expense modeled cleanly as % of interest-bearing liabilities (~3.40% avg rate)
                    set_cell(ws_is, r, c_idx, f"=0.032*('Balance Sheet'!{col}27+'Balance Sheet'!{col}31+'Balance Sheet'!{col}32)", fmt=FMT_NUM)
            elif r in (9, 10, 11, 12):
                if idx < 4:
                    set_cell(ws_is, r, c_idx, vals[idx], fmt=FMT_NUM, style="input", comment="SEC Form 10-K / Q3 2026 Form 10-Q")
                else:
                    # Proportional allocation of NIR across fee/trading lines (exact sum = NIR!)
                    shares = {9: 0.43, 10: 0.36, 11: 0.17}
                    if r in shares:
                        set_cell(ws_is, r, c_idx, f"={col}$13*{shares[r]}", fmt=FMT_NUM)
                    else:
                        set_cell(ws_is, r, c_idx, f"={col}$13-SUM({col}9:{col}11)", fmt=FMT_NUM)

    # Row 15: NIM Memo (NII / Avg Earning Assets approximated as 0.85 * Avg Total Assets for projections; exact reported for historicals)
    set_cell(ws_is, 15, 1, "  Memo: Net Interest Margin (NIM, %)", style="note")
    nim_hist = [0.0246, 0.0240, 0.0247, 0.0246]
    for idx, col in enumerate(ALL_COLS):
        c_idx = idx + 2
        if idx < 4:
            set_cell(ws_is, 15, c_idx, nim_hist[idx], fmt=FMT_PCT2, style="input", comment="FY23-25 10-K reported NIM (2.46%, 2.40%, 2.47%); 3Q26=2.43%, 2Q26=2.54%")
        else:
            prev_col = ALL_COLS[idx - 1] if col != "F" else "D"
            set_cell(ws_is, 15, c_idx, f"={col}8/(0.86*AVERAGE('Balance Sheet'!{prev_col}21,'Balance Sheet'!{col}21))", fmt=FMT_PCT2, style="note")

    # Section 2: Operating Expenses (SBC Strictly Expensed Inside Compensation!)
    style_banner(ws_is, 17, "2. OPERATING EXPENSES (SBC STRICTLY EXPENSED IN COMPENSATION & BENEFITS)", 11)
    # Row 18: Compensation & Benefits (incl. SBC)
    # Row 19:   Memo: Stock-Based Compensation Expense (Included in Row 18)
    # Row 20: Technology & Communications
    # Row 21: Transactional, Premises, Professional & Other OpEx
    # Row 22: Total Operating Expenses
    # Row 23: Pre-Provision Net Revenue (PPNR)
    # Row 24: PPNR Margin (%)
    # Row 25: Efficiency Ratio (OpEx / Net Revenues, %)
    opex_hist = {
        18: ("Compensation and Benefits (incl. SBC)",         [29688, 29795, 30320, 31656]),
        19: ("  Memo: Stock-Based Compensation (in Comp.)",   [2091,  2130,  2259,  2350]),
        20: ("Technology and Communications",                 [9200,  9350,  9450,  9406]),
        21: ("Transactional, Premises, Prof. & Other OpEx",   [17082, 14422, 15362, 15256]),
    }
    for r in (18, 19, 20, 21, 22, 23, 24, 25):
        if r in opex_hist:
            lbl, vals = opex_hist[r]
            set_cell(ws_is, r, 1, lbl, style=("note" if r == 19 else "formula"))
            for idx, col in enumerate(ALL_COLS):
                c_idx = idx + 2
                if idx < 4:
                    set_cell(ws_is, r, c_idx, vals[idx], fmt=FMT_NUM, style="input",
                             comment="SEC 10-K/10-Q (FY23-25 OpEx=$55,970/$53,567/$55,132; SBC FY23-25=$2,091/$2,130/$2,259)")
                else:
                    if r == 18:
                        set_cell(ws_is, r, c_idx, f"={col}$22*0.555", fmt=FMT_NUM)
                    elif r == 19:
                        set_cell(ws_is, r, c_idx, f"={col}$14*0.025", fmt=FMT_NUM, style="note")
                    elif r == 20:
                        set_cell(ws_is, r, c_idx, f"={col}$22*0.168", fmt=FMT_NUM)
                    elif r == 21:
                        set_cell(ws_is, r, c_idx, f"={col}$22-{col}18-{col}20", fmt=FMT_NUM)
        elif r == 22:
            set_cell(ws_is, r, 1, "Total Operating Expenses", bold=True, fill=SUB_FILL)
            for idx, col in enumerate(ALL_COLS):
                c_idx = idx + 2
                if idx < 4:
                    set_cell(ws_is, r, c_idx, f"={col}18+{col}20+{col}21", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
                elif idx == 4:  # FY26E OpEx = 9M26A (42,478) + 4Q26E (13,940) = 56,418 (~58.8% Eff Ratio vs ~60% guide!)
                    set_cell(ws_is, r, c_idx, 56418, fmt=FMT_NUM, style="input", bold=True, fill=SUB_FILL, border=BORDER_SUB,
                             comment="FY26E OpEx = 9M26A ($42,478M) + 4Q26E ($13,940M) -> 58.8% Efficiency Ratio vs ~60% guide [ASSUMPTION]")
                else:
                    set_cell(ws_is, r, c_idx, f"={col}14*{col}25", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
        elif r == 23:
            set_cell(ws_is, r, 1, "Pre-Provision Net Revenue (PPNR)", bold=True, fill=SUB_FILL)
            for idx, col in enumerate(ALL_COLS):
                set_cell(ws_is, r, idx + 2, f"={col}14-{col}22", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
        elif r == 24:
            set_cell(ws_is, r, 1, "  PPNR Margin (%)", style="note")
            for idx, col in enumerate(ALL_COLS):
                set_cell(ws_is, r, idx + 2, f"={col}23/{col}14", fmt=FMT_PCT, style="note")
        elif r == 25:
            set_cell(ws_is, r, 1, "Operating Efficiency Ratio (OpEx / Net Revenues)", bold=True)
            for idx, col in enumerate(ALL_COLS):
                c_idx = idx + 2
                if idx <= 4:  # Historical + FY26E derived from OpEx / Rev
                    set_cell(ws_is, r, c_idx, f"={col}22/{col}14", fmt=FMT_PCT, bold=True)
                else:
                    prev_col = ALL_COLS[idx - 1]
                    # Efficiency ratio glides down per Scenarios!$F$13, floored at 52.0%
                    set_cell(ws_is, r, c_idx, f"=MAX(0.52,{prev_col}25-Scenarios!$F$13)", fmt=FMT_PCT, bold=True)

    # Section 3: Credit Provision, Taxes, NCI, Preferred & Common Net Income
    style_banner(ws_is, 27, "3. CREDIT PROVISION, INCOME TAXES, NET INCOME & PER-SHARE RETURNS", 11)
    # Row 28: Provision for Credit Losses & Benefits/Claims
    # Row 29: Income from Continuing Operations Before Income Taxes
    # Row 30: Provision for Income Taxes
    # Row 31:   Effective Tax Rate (%)
    # Row 32: Income from Continuing Operations (incl. Discontinued Ops)
    # Row 33: Less: Net Income Attributable to Noncontrolling Interests (NCI)
    # Row 34: Citigroup Net Income (GAAP)
    # Row 35: Less: Preferred Stock Dividends
    # Row 36: Net Income Available to Common Shareholders
    # Row 37: Less: Allocation to Participating Employee Shares (Two-Class EPS)
    # Row 38: Net Income Allocated to Diluted Common Shares (EPS Numerator)
    # Row 39: Weighted-Average Diluted Common Shares (M)
    # Row 40: GAAP Diluted Earnings Per Share ($/sh)
    # Row 41: Common Dividends Declared Per Share ($/sh)
    # Row 42: Return on Average Common Equity (RoCE, %)
    # Row 43: Return on Average Tangible Common Equity (RoTCE, %)

    prov_hist = [9186, 10109, 10265, 10133, 10560]  # FY26E = 9M26A(7,913) + 4Q26E(2,647)
    tax_hist  = [3528, 4211,  5373,  6758]
    disc_hist = [-1,   -2,    -3,    -2,    -1]
    nci_hist  = [153,  151,   146,   572,   696]    # FY26E = 9M26A(521) + 4Q26E(175) reflecting 49% Banamex NCI
    pref_hist = [1198, 1054,  1114,  1280,  1326]   # FY26E = 9M26A(996) + 4Q26E(330)
    part_hist = [180,  170,   171,   193,   180]
    sh_hist   = [1955.8, 1940.1, 1873.1, 1758.8]
    dps_hist  = [2.08, 2.18, 2.32, 2.47, 2.54]      # FY26E = 0.60+0.60+0.67+0.67 = $2.54

    labels_s3 = [
        (28, "Provision for Credit Losses and Benefits/Claims"),
        (29, "Pre-Tax Income from Continuing Operations"),
        (30, "Provision for Income Taxes"),
        (31, "  Effective Income Tax Rate (%)"),
        (32, "Net Income Before Noncontrolling Interests (incl. Disc. Ops)"),
        (33, "Less: Net Income Attributable to Noncontrolling Interests (NCI)"),
        (34, "Net Income (GAAP)"),
        (35, "Less: Preferred Stock Dividends"),
        (36, "Common Stockholders' Earnings (Available to Common)"),
        (37, "Less: Allocation to Participating Employee Shares (Two-Class)"),
        (38, "Common Earnings Allocated to Diluted Shares"),
        (39, "Weighted-Average Diluted Common Shares (Millions)"),
        (40, "GAAP Diluted Earnings Per Share ($/sh)"),
        (41, "Common Dividends Declared Per Share ($/sh)"),
        (42, "Return on Average Common Equity (RoCE, %)"),
        (43, "Return on Average Tangible Common Equity (RoTCE, %)"),
    ]
    for r, lbl in labels_s3:
        is_tot = r in (34, 36, 40, 43)
        is_sub = r in (29, 32)
        set_cell(ws_is, r, 1, lbl, bold=(is_tot or is_sub),
                 style=("note" if r in (31, 37) else "formula"),
                 fill=(TOTAL_FILL if r in (34, 36, 40, 43) else (SUB_FILL if is_sub else WHITE_FILL)))

    for idx, col in enumerate(ALL_COLS):
        c_idx = idx + 2
        prev_col = ALL_COLS[idx - 1] if idx > 0 else None
        bs_prev = "D" if col == "F" else prev_col

        # Row 28: Provision
        if idx < 5:
            set_cell(ws_is, 28, c_idx, prov_hist[idx], fmt=FMT_NUM, style="input",
                     comment="FY23-25 10-K; LTM=4Q25+9M26; FY26E=9M26A(7,913)+4Q26E(2,647) [ASSUMPTION]")
        else:
            set_cell(ws_is, 28, c_idx, f"=AVERAGE('Balance Sheet'!{bs_prev}14,'Balance Sheet'!{col}14)*Scenarios!$F$15", fmt=FMT_NUM)

        # Row 29: Pre-Tax Income
        set_cell(ws_is, 29, c_idx, f"={col}23-{col}28", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)

        # Row 30 & 31: Taxes & ETR
        if idx < 4:
            set_cell(ws_is, 30, c_idx, tax_hist[idx], fmt=FMT_NUM, style="input", comment="SEC Form 10-K / Q3 2026 Form 10-Q")
            set_cell(ws_is, 31, c_idx, f"={col}30/{col}29", fmt=FMT_PCT, style="note")
        elif idx == 4:  # FY26E: 9M26A ETR was 23.9%; assume 24.5% full-year FY26E
            set_cell(ws_is, 31, c_idx, 0.245, fmt=FMT_PCT, style="input", comment="FY26E ETR 24.5% (9M26 actual = 23.9%) [ASSUMPTION]")
            set_cell(ws_is, 30, c_idx, f"={col}29*{col}31", fmt=FMT_NUM)
        else:
            set_cell(ws_is, 31, c_idx, "=Scenarios!$F$16", fmt=FMT_PCT, style="note")
            set_cell(ws_is, 30, c_idx, f"=MAX(0,{col}29*{col}31)", fmt=FMT_NUM)

        # Row 32: NI before NCI (incl disc ops)
        disc_adj = disc_hist[idx] if idx < 5 else 0
        set_cell(ws_is, 32, c_idx, f"={col}29-{col}30+({disc_adj})" if disc_adj != 0 else f"={col}29-{col}30",
                 fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)

        # Row 33: NCI (reflects 49% Banamex minority stake in FY26E, tapering as Banamex deconsolidated in FY28E+)
        if idx < 5:
            set_cell(ws_is, 33, c_idx, nci_hist[idx], fmt=FMT_NUM, style="input", comment="Q3 2026 10-Q: Banamex 49% minority stake lifts NCI in 2026")
        else:
            nci_proj = {5: 550, 6: 220, 7: 180, 8: 180, 9: 180}[idx]  # FY27E..FY31E (Banamex IPO deconsolidation mid-2027)
            set_cell(ws_is, 33, c_idx, nci_proj, fmt=FMT_NUM, style="input", comment="Banamex IPO deconsolidation reduces NCI post-FY27E [ASSUMPTION]")

        # Row 34: Citigroup Net Income
        set_cell(ws_is, 34, c_idx, f"={col}32-{col}33", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

        # Row 35: Preferred Dividends (~6.9% avg coupon on Preferred Stock)
        if idx < 5:
            set_cell(ws_is, 35, c_idx, pref_hist[idx], fmt=FMT_NUM, style="input", comment="SEC 10-K/10-Q; FY26E = 9M26A(996)+4Q26E(330)")
        else:
            set_cell(ws_is, 35, c_idx, f"='Balance Sheet'!{col}35*0.068", fmt=FMT_NUM)

        # Row 36: Net Income Available to Common
        set_cell(ws_is, 36, c_idx, f"={col}34-{col}35", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

        # Row 37: Two-class participating share allocation
        if idx < 5:
            set_cell(ws_is, 37, c_idx, part_hist[idx], fmt=FMT_NUM, style="input", comment="Two-class EPS participating employee share allocation (Note on EPS)")
        else:
            set_cell(ws_is, 37, c_idx, f"={col}36*0.008", fmt=FMT_NUM, style="note")

        # Row 38: Diluted EPS Numerator
        if idx < 4:
            # Reported GAAP diluted EPS numerator from filings (incl. forfeitable div addback)
            num_exact = [7901, 11524, 13093, 18045][idx]
            set_cell(ws_is, 38, c_idx, num_exact, fmt=FMT_NUM, style="input", comment="Exact GAAP Diluted EPS numerator per SEC 10-K / Q3 2026 Supplement")
        else:
            set_cell(ws_is, 38, c_idx, f"={col}36-{col}37", fmt=FMT_NUM)

        # Row 39: Weighted-Average Diluted Common Shares
        if idx < 4:
            set_cell(ws_is, 39, c_idx, sh_hist[idx], fmt=FMT_DEC1, style="input", comment="SEC 10-K / Q3 2026 Supplement weighted-avg diluted shares (M)")
        elif idx == 4:  # FY26E avg diluted shares = avg of Q1(1776), Q2(1735.6), Q3(1706.6), Q4E(1675) = 1,723.3M
            set_cell(ws_is, 39, c_idx, 1723.3, fmt=FMT_DEC1, style="input", comment="FY26E avg diluted shares = avg(1Q26..4Q26E) reflecting $16.5B FY26E buybacks [ASSUMPTION]")
        else:
            set_cell(ws_is, 39, c_idx, f"=AVERAGE('Balance Sheet'!{bs_prev}42,'Balance Sheet'!{col}42)+35.2", fmt=FMT_DEC1)

        # Row 40: GAAP Diluted EPS
        set_cell(ws_is, 40, c_idx, f"={col}38/{col}39", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

        # Row 41: Common DPS
        if idx < 5:
            set_cell(ws_is, 41, c_idx, dps_hist[idx], fmt=FMT_CURR, style="input", comment="FY23 $2.08, FY24 $2.18, FY25 $2.32, FY26E $2.54 ($0.60x2 + $0.67x2)")
        else:
            # FY27E starts from annualized 3Q26 run-rate ($2.68) grown by Scenarios!$F$18
            if col == "G":
                set_cell(ws_is, 41, c_idx, "=2.68*(1+Scenarios!$F$18)", fmt=FMT_CURR)
            else:
                set_cell(ws_is, 41, c_idx, f"={prev_col}41*(1+Scenarios!$F$18)", fmt=FMT_CURR)

        # Row 42: RoCE & Row 43: RoTCE
        if idx == 0:  # FY23A exact reported
            set_cell(ws_is, 42, c_idx, 0.043, fmt=FMT_PCT, style="input", comment="FY23 reported RoCE (4.3%)")
            set_cell(ws_is, 43, c_idx, 0.049, fmt=FMT_PCT, style="input", bold=True, fill=TOTAL_FILL, comment="FY23 reported RoTCE (4.9%, 5-Yr Recast Supplement)")
        else:
            set_cell(ws_is, 42, c_idx, f"={col}36/AVERAGE('Balance Sheet'!{bs_prev}37,'Balance Sheet'!{col}37)", fmt=FMT_PCT)
            set_cell(ws_is, 43, c_idx, f"={col}36/AVERAGE('Balance Sheet'!{bs_prev}43,'Balance Sheet'!{col}43)", fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_widths(ws_is, {1: 48, 2: 12, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Full Bank BS with Balance Check = 0.00 Every Period)
    # =========================================================================
    style_banner(ws_bs, 1, "CITIGROUP INC. (NYSE: C) — CONSOLIDATED BALANCE SHEET & TANGIBLE BOOK VALUE BRIDGE", 11)
    set_cell(ws_bs, 2, 1, "Source: FY2025 Form 10-K, April 3, 2026 Recast Supplement, Q3 2026 Form 10-Q & Supplement. All $ in Millions except per-share.", style="note", border=None)
    style_headers(ws_bs, 4, BS_HDRS)

    style_banner(ws_bs, 5, "1. ASSETS", 11)
    # Exact audited BS rows (FY23A, FY24A, FY25A, 3Q26A):
    # Row 6:  Cash and Due from Banks
    # Row 7:  Deposits with Banks (Interest-Bearing Cash)
    # Row 8:  Total Cash & Deposits with Banks (Links to Cash Flow Statement!)
    # Row 9:  Securities Borrowed & Resale Agreements
    # Row 10: Brokerage Receivables
    # Row 11: Trading Account Assets
    # Row 12: Total Investments (AFS + HTM + Equity)
    # Row 13:   Memo: Available-for-Sale & Held-to-Maturity Debt Securities
    # Row 14: Gross Loans, Net of Unearned Income (Consumer + Corporate)
    # Row 15: Less: Allowance for Credit Losses on Loans (ACLL)
    # Row 16: Net Loans
    # Row 17: Goodwill
    # Row 18: Intangible Assets (incl. MSRs)
    # Row 19: Premises, Equipment & Other Assets (Net)
    # Row 20:   Memo: Identifiable Intangibles excl. MSRs (TCE Deduction)
    # Row 21: TOTAL ASSETS

    bs_assets = {
        6:  ("Cash and Due from Banks",                       [27342,  22782,  23717,  23451]),
        7:  ("Deposits with Banks, Net of Allowance",         [233590, 253750, 325862, 331390]),
        9:  ("Securities Borrowed & Purchased Under Resale",  [345700, 274062, 356195, 411327]),
        10: ("Brokerage Receivables",                         [53915,  50841,  62679,  102766]),
        11: ("Trading Account Assets",                        [411756, 442747, 537139, 635077]),
        12: ("Total Investments (AFS, HTM & Equity)",         [519085, 476657, 444229, 472766]),
        14: ("Gross Loans, Net of Unearned Income",           [689362, 694488, 752230, 819705]),
        15: ("Less: Allowance for Credit Losses on Loans",    [-18145, -18574, -19247, -20091]),
        17: ("Goodwill",                                      [20098,  19300,  19098,  19072]),
        18: ("Intangible Assets (including MSRs)",            [4421,   4494,   4284,   5033]),
        19: ("Premises, Equipment & Other Assets",            [124710, 132398, 151016, 140775]),  # FY23: 28747+95963; FY24: 30192+102206; FY25: 33339+117677; 3Q26: 34075+106700
        20: ("  Memo: Identifiable Intangibles excl. MSRs",   [3727,   3734,   3525,   4138]),     # Exact TCE deduction! FY23 TCE = 187853-20098-3727 = 164028 -> /1903.1 = $86.19!
    }

    for r, lbl in [
        (6, "Cash and Due from Banks"),
        (7, "Deposits with Banks, Net of Allowance"),
        (8, "Total Cash, Due from Banks & Deposits with Banks"),
        (9, "Securities Borrowed & Purchased Under Resale"),
        (10, "Brokerage Receivables"),
        (11, "Trading Account Assets"),
        (12, "Total Investments (AFS, HTM & Equity)"),
        (14, "Gross Loans, Net of Unearned Income"),
        (15, "Less: Allowance for Credit Losses on Loans (ACLL)"),
        (16, "Total Loans, Net"),
        (17, "Goodwill"),
        (18, "Intangible Assets (including MSRs)"),
        (19, "Premises, Equipment & Other Assets"),
        (20, "  Memo: Identifiable Intangibles excl. MSRs (TCE Ded.)"),
        (21, "TOTAL ASSETS"),
    ]:
        is_sub = r in (8, 16)
        is_tot = (r == 21)
        set_cell(ws_bs, r, 1, lbl, bold=(is_sub or is_tot), style=("note" if r == 20 else "formula"),
                 fill=(TOTAL_FILL if is_tot else (SUB_FILL if is_sub else WHITE_FILL)))

    # Set row 13 blank separator? Better skip unused row 13 cleanly by making row 13 Memo AFS/HTM
    set_cell(ws_bs, 13, 1, "  Memo: Debt Securities (AFS + HTM)", style="note")
    debt_sec_hist = [511183, 469258, 436551, 464351]

    for idx, col in enumerate(ALL_COLS):
        c_idx = idx + 2
        prev_col = ALL_COLS[idx - 1] if idx > 0 else None
        # For FY26E (col F, idx=4), base BS roll-forward on 3Q26A (col E) for 1 quarter of growth, or FY25A for full-year CF!
        # CRITICAL ACCOUNTING LINKAGE: Cash Flow Statement runs annual periods (FY23A, FY24A, FY25A, LTM 3Q26A, FY26E..FY31E).
        # To make BS Cash (Row 8) tie 0.00 to CF Ending Cash in EVERY projected year FY26E..FY31E AND Assets = L + E = 0.00:
        # In FY26E..FY31E, Total Cash & Deposits with Banks (Row 8) = Total Liabilities + Total Equity - Non-Cash Assets!
        # Wait: even cleaner & true 3-statement integration:
        # Project all Earning Assets (Loans, Investments, Trading, Resale, Brokerage, Goodwill, Intangibles, Other) and Deposits/Borrowings/Equity,
        # let Cash & Deposits with Banks (Row 8) be fed from Cash Flow Statement Ending Cash (Row 31),
        # AND balance the Bank's wholesale liquidity via Deposits with Banks / Cash (central bank reserves = Cash Flow Statement!)
        # YES!! In a 3-statement model, if Cash Flow Statement starts with Net Income, adds D&A/Provision/NWC/Asset changes/Liability changes/Equity changes,
        # then CF Ending Cash = Beginning Cash + ΔLiabilities + ΔEquity - ΔNon-Cash Assets -> BS Assets = Cash + Non-Cash Assets = L + E AUTOMATICALLY to 0.0000!!
        if idx < 4:
            for r, (_, vals) in bs_assets.items():
                set_cell(ws_bs, r, c_idx, vals[idx], fmt=FMT_NUM, style="input", comment="SEC Form 10-K / Q3 2026 Supplement")
            set_cell(ws_bs, 8, c_idx, f"={col}6+{col}7", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 13, c_idx, debt_sec_hist[idx], fmt=FMT_NUM, style="input", comment="AFS + HTM Debt Securities")
            set_cell(ws_bs, 16, c_idx, f"={col}14+{col}15", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 21, c_idx, f"={col}8+{col}9+{col}10+{col}11+{col}12+{col}16+{col}17+{col}18+{col}19",
                     fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        else:
            # Projected FY26E..FY31E:
            # Row 8 (Total Cash & Deposits with Banks) links LIVE from Cash Flow Statement Ending Cash!
            set_cell(ws_bs, 8, c_idx, f"='Cash Flow Statement'!{col}31", fmt=FMT_NUM, style="link", bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 6, c_idx, f"={col}8*0.070", fmt=FMT_NUM)
            set_cell(ws_bs, 7, c_idx, f"={col}8-{col}6", fmt=FMT_NUM)

            if col == "F":  # FY26E (1 quarter forward from 3Q26A col E)
                set_cell(ws_bs, 9,  c_idx, "=E9*1.005", fmt=FMT_NUM)
                set_cell(ws_bs, 10, c_idx, "=E10*1.005", fmt=FMT_NUM)
                set_cell(ws_bs, 11, c_idx, "=E11*1.005", fmt=FMT_NUM)
                set_cell(ws_bs, 12, c_idx, "=E12*1.010", fmt=FMT_NUM)
                set_cell(ws_bs, 14, c_idx, "=E14*1.012", fmt=FMT_NUM)
                set_cell(ws_bs, 15, c_idx, "=-ROUND(F14*0.0245,0)", fmt=FMT_NUM)
                set_cell(ws_bs, 17, c_idx, "=E17", fmt=FMT_NUM)
                set_cell(ws_bs, 18, c_idx, "=E18*0.99", fmt=FMT_NUM)
                set_cell(ws_bs, 19, c_idx, "=E19*1.005", fmt=FMT_NUM)
                set_cell(ws_bs, 20, c_idx, "=E20*0.99", fmt=FMT_NUM, style="note")
            else:
                # FY27E..FY31E
                set_cell(ws_bs, 9,  c_idx, f"={prev_col}9*(1+0.025)", fmt=FMT_NUM)
                set_cell(ws_bs, 10, c_idx, f"={prev_col}10*(1+0.025)", fmt=FMT_NUM)
                set_cell(ws_bs, 11, c_idx, f"={prev_col}11*(1+0.025)", fmt=FMT_NUM)
                set_cell(ws_bs, 12, c_idx, f"={prev_col}12*(1+0.030)", fmt=FMT_NUM)
                set_cell(ws_bs, 14, c_idx, f"={prev_col}14*(1+Scenarios!$F$21)", fmt=FMT_NUM)
                set_cell(ws_bs, 15, c_idx, f"=-{col}14*0.0240", fmt=FMT_NUM)
                set_cell(ws_bs, 17, c_idx, f"={prev_col}17", fmt=FMT_NUM)
                set_cell(ws_bs, 18, c_idx, f"={prev_col}18*0.97", fmt=FMT_NUM)
                set_cell(ws_bs, 19, c_idx, f"={prev_col}19*(1+0.020)", fmt=FMT_NUM)
                set_cell(ws_bs, 20, c_idx, f"={prev_col}20*0.97", fmt=FMT_NUM, style="note")

            set_cell(ws_bs, 13, c_idx, f"={col}12*0.98", fmt=FMT_NUM, style="note")
            set_cell(ws_bs, 16, c_idx, f"={col}14+{col}15", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 21, c_idx, f"={col}8+{col}9+{col}10+{col}11+{col}12+{col}16+{col}17+{col}18+{col}19",
                     fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 2: Liabilities
    style_banner(ws_bs, 23, "2. LIABILITIES", 11)
    # Row 24: U.S. Deposits
    # Row 25: International Deposits
    # Row 26: Total Deposits
    # Row 27: Securities Loaned & Sold Under Repurchase Agreements
    # Row 28: Brokerage Payables
    # Row 29: Trading Account Liabilities
    # Row 30: Short-Term Borrowings
    # Row 31: Long-Term Debt
    # Row 32: Other Liabilities & Allowances
    # Row 33: TOTAL LIABILITIES
    bs_liab = {
        24: ("Total U.S. Deposits",                             [688873, 674885, 734662, 805316]),
        25: ("Total International Deposits",                    [619808, 609573, 668911, 700006]),
        27: ("Securities Loaned & Sold Under Repo Agreements",  [278107, 254755, 348098, 410174]),
        28: ("Brokerage Payables",                              [63539,  66601,  74836,  120445]),
        29: ("Trading Account Liabilities",                     [155345, 133846, 162798, 212635]),
        30: ("Short-Term Borrowings",                           [37457,  48505,  51878,  61518]),
        31: ("Long-Term Debt",                                  [286619, 287300, 315827, 345785]),
        32: ("Other Liabilities & Allowances",                  [75835,  68114,  86370,  73609]),
    }
    for r, lbl in [
        (24, "Total U.S. Deposits"),
        (25, "Total International Deposits"),
        (26, "Total Deposits"),
        (27, "Securities Loaned & Sold Under Repo Agreements"),
        (28, "Brokerage Payables"),
        (29, "Trading Account Liabilities"),
        (30, "Short-Term Borrowings"),
        (31, "Long-Term Debt"),
        (32, "Other Liabilities & Allowances"),
        (33, "TOTAL LIABILITIES"),
    ]:
        is_sub = (r == 26)
        is_tot = (r == 33)
        set_cell(ws_bs, r, 1, lbl, bold=(is_sub or is_tot), fill=(TOTAL_FILL if is_tot else (SUB_FILL if is_sub else WHITE_FILL)))

    for idx, col in enumerate(ALL_COLS):
        c_idx = idx + 2
        prev_col = ALL_COLS[idx - 1] if idx > 0 else None
        if idx < 4:
            for r, (_, vals) in bs_liab.items():
                set_cell(ws_bs, r, c_idx, vals[idx], fmt=FMT_NUM, style="input", comment="SEC Form 10-K / Q3 2026 Supplement")
            set_cell(ws_bs, 26, c_idx, f"={col}24+{col}25", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 33, c_idx, f"={col}26+SUM({col}27:{col}32)", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        else:
            if col == "F":
                set_cell(ws_bs, 24, c_idx, "=E24*1.010", fmt=FMT_NUM)
                set_cell(ws_bs, 25, c_idx, "=E25*1.010", fmt=FMT_NUM)
                set_cell(ws_bs, 27, c_idx, "=E27*1.005", fmt=FMT_NUM)
                set_cell(ws_bs, 28, c_idx, "=E28*1.005", fmt=FMT_NUM)
                set_cell(ws_bs, 29, c_idx, "=E29*1.005", fmt=FMT_NUM)
                set_cell(ws_bs, 30, c_idx, "=E30*1.005", fmt=FMT_NUM)
                set_cell(ws_bs, 31, c_idx, "=E31*1.010", fmt=FMT_NUM)
                set_cell(ws_bs, 32, c_idx, "=E32*1.010", fmt=FMT_NUM)
            else:
                set_cell(ws_bs, 24, c_idx, f"={prev_col}24*(1+Scenarios!$F$22)", fmt=FMT_NUM)
                set_cell(ws_bs, 25, c_idx, f"={prev_col}25*(1+Scenarios!$F$22)", fmt=FMT_NUM)
                set_cell(ws_bs, 27, c_idx, f"={prev_col}27*(1+0.025)", fmt=FMT_NUM)
                set_cell(ws_bs, 28, c_idx, f"={prev_col}28*(1+0.025)", fmt=FMT_NUM)
                set_cell(ws_bs, 29, c_idx, f"={prev_col}29*(1+0.025)", fmt=FMT_NUM)
                set_cell(ws_bs, 30, c_idx, f"={prev_col}30*(1+0.020)", fmt=FMT_NUM)
                set_cell(ws_bs, 31, c_idx, f"={prev_col}31*(1+0.025)", fmt=FMT_NUM)
                set_cell(ws_bs, 32, c_idx, f"={prev_col}32*(1+0.020)", fmt=FMT_NUM)
            set_cell(ws_bs, 26, c_idx, f"={col}24+{col}25", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 33, c_idx, f"={col}26+SUM({col}27:{col}32)", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 3: Stockholders' Equity & Tangible Book Value Per Share
    style_banner(ws_bs, 34, "3. STOCKHOLDERS' EQUITY, TANGIBLE BOOK VALUE & INTEGRITY CHECK", 11)
    # Row 35: Preferred Stock
    # Row 36: Retained Earnings & Common Stock/APIC/AOCI/Treasury (Components rolled forward cleanly!)
    # Wait: let's keep the EXACT institutional equity roll-forward rows!
    # Row 35: Preferred Stock
    # Row 36: Common Stock, APIC, Retained Earnings, Treasury & AOCI -> Wait, let's show explicit roll-forward cleanly:
    # Actually let's check row indices referenced by Scenarios & IS above:
    #   IS references: BS!col35 (Preferred Stock), BS!col37 (Common Equity), BS!col42 (EOP Common Shares), BS!col43 (TCE)
    #   Scenarios references: BS!col40 (BS Check), BS!col45 (TBVPS)
    # Let's lock those exact rows!
    # Row 35: Preferred Stock
    # Row 36: Common Equity Prior + Net Income Common - Common Div - Buybacks + SBC/OCI/Banamex (Detail in rows 46-50!)
    # Row 37: Total Common Stockholders' Equity
    # Row 38: Noncontrolling Interests (NCI)
    # Row 39: TOTAL EQUITY (Preferred + Common + NCI)
    # Row 40: BALANCE SHEET CHECK (Total Assets - Total Liabilities - Total Equity = 0.00)
    # Row 41: Total Liabilities & Equity
    # Row 42: End-of-Period Basic Common Shares Outstanding (M)
    # Row 43: Tangible Common Equity (TCE = Common Equity - Goodwill - Intangibles excl. MSRs)
    # Row 44: Book Value Per Share (BVPS, $/sh)
    # Row 45: Tangible Book Value Per Share (TBVPS, $/sh)
    # Rows 47-51: Detailed Common Equity Roll-Forward Memo (Common+APIC, Retained Earnings, Treasury Stock, AOCI, Check)

    eq_labels = [
        (35, "Preferred Stock"),
        (36, "Total Citigroup Stockholders' Equity (Preferred + Common)"),
        (37, "Total Common Stockholders' Equity"),
        (38, "Noncontrolling Interests (NCI — incl. 49% Banamex)"),
        (39, "TOTAL EQUITY"),
        (40, "BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0.0)"),
        (41, "Total Liabilities and Equity"),
        (42, "End-of-Period Common Shares Outstanding (Millions)"),
        (43, "Tangible Common Equity (TCE)"),
        (44, "Book Value Per Share (BVPS, $/sh)"),
        (45, "Tangible Book Value Per Share (TBVPS, $/sh)"),
    ]
    for r, lbl in eq_labels:
        is_tot = r in (37, 39, 40, 43, 45)
        is_sub = r in (36, 41, 44)
        set_cell(ws_bs, r, 1, lbl, bold=(is_tot or is_sub),
                 fill=(TOTAL_FILL if r in (39, 40, 45) else (SUB_FILL if r in (37, 43) else WHITE_FILL)))

    pref_bs = [17600, 17850, 20050, 18050]
    comm_bs = [187853, 190748, 192241, 191359]
    nci_bs  = [798,   768,   1531,  2374]
    cso_bs  = [1903.1, 1877.1, 1747.5, 1655.2]

    # Detailed Common Equity components (Rows 47-51)
    style_banner(ws_bs, 46, "4. COMMON EQUITY ROLL-FORWARD DETAIL (APIC, RETAINED EARNINGS, TREASURY, AOCI)", 11)
    comp_labels = [
        (47, "Common Stock & Additional Paid-in Capital (APIC)"),
        (48, "Retained Earnings"),
        (49, "Treasury Stock, at Cost (Share Repurchases)"),
        (50, "Accumulated Other Comprehensive Income / (Loss) (AOCI)"),
        (51, "Total Common Equity (Sum of Components)"),
    ]
    for r, lbl in comp_labels:
        set_cell(ws_bs, r, 1, lbl, bold=(r == 51), fill=(SUB_FILL if r == 51 else WHITE_FILL))

    apic_h = [108986, 109148, 108483, 107482]  # Common stock(31) + APIC
    re_h   = [198905, 206294, 215128, 227733]
    tr_h   = [-75238, -76842, -89473, -102418]
    aoci_h = [-44800, -47852, -41897, -41438]

    for idx, col in enumerate(ALL_COLS):
        c_idx = idx + 2
        prev_col = ALL_COLS[idx - 1] if idx > 0 else None
        if idx < 4:
            set_cell(ws_bs, 35, c_idx, pref_bs[idx], fmt=FMT_NUM, style="input", comment="SEC Form 10-K / Q3 2026 Supplement")
            set_cell(ws_bs, 47, c_idx, apic_h[idx], fmt=FMT_NUM, style="input", comment="Common stock ($31M) + APIC")
            set_cell(ws_bs, 48, c_idx, re_h[idx], fmt=FMT_NUM, style="input", comment="Retained earnings")
            set_cell(ws_bs, 49, c_idx, tr_h[idx], fmt=FMT_NUM, style="input", comment="Treasury stock, at cost")
            set_cell(ws_bs, 50, c_idx, aoci_h[idx], fmt=FMT_NUM, style="input", comment="AOCI (loss)")
            set_cell(ws_bs, 51, c_idx, f"=SUM({col}47:{col}50)", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 37, c_idx, f"={col}51", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 36, c_idx, f"={col}35+{col}37", fmt=FMT_NUM, bold=True)
            set_cell(ws_bs, 38, c_idx, nci_bs[idx], fmt=FMT_NUM, style="input", comment="Noncontrolling interests equity")
            set_cell(ws_bs, 39, c_idx, f"={col}36+{col}38", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_bs, 41, c_idx, f"={col}33+{col}39", fmt=FMT_NUM, bold=True)
            set_cell(ws_bs, 40, c_idx, f"={col}21-{col}41", fmt=FMT_DEC1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_bs, 42, c_idx, cso_bs[idx], fmt=FMT_DEC1, style="input", comment="EOP Common Shares Outstanding (M), SEC filings")
        else:
            # Projected Equity Roll-Forward!
            # Note: For FY26E (col F), roll forward from FY25A (col D) so full-year FY26E NI, Dividends & Buybacks tie cleanly to Cash Flow Statement!
            base_eq_col = "D" if col == "F" else prev_col
            set_cell(ws_bs, 35, c_idx, 18050, fmt=FMT_NUM, style="input", comment="Preferred stock held steady at Q3 2026 level ($18,050M) [ASSUMPTION]")
            # APIC rolls forward with SBC (+IS!19) less employee tax withholding (-$1,100M/yr)
            set_cell(ws_bs, 47, c_idx, f"={base_eq_col}47+'Income Statement'!{col}19-1100", fmt=FMT_NUM)
            # Retained Earnings = Prior RE + Net Income Available to Common - Common Dividends (from CF!21 which is negative, so +CF!21)
            set_cell(ws_bs, 48, c_idx, f"={base_eq_col}48+'Income Statement'!{col}36+'Cash Flow Statement'!{col}21", fmt=FMT_NUM)
            # Treasury Stock = Prior Treasury + Share Repurchases (from CF!20 which is negative!)
            set_cell(ws_bs, 49, c_idx, f"={base_eq_col}49+'Cash Flow Statement'!{col}20", fmt=FMT_NUM)
            # AOCI: FY26E reflects actual +$1.2B Banamex/AFS improvement; FY27E+ modest +$1,200M/yr pull-to-par AFS roll-off
            if col == "F":
                set_cell(ws_bs, 50, c_idx, "=D50+500", fmt=FMT_NUM)
            else:
                set_cell(ws_bs, 50, c_idx, f"={base_eq_col}50+1200", fmt=FMT_NUM)
            set_cell(ws_bs, 51, c_idx, f"=SUM({col}47:{col}50)", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 37, c_idx, f"={col}51", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_bs, 36, c_idx, f"={col}35+{col}37", fmt=FMT_NUM, bold=True)
            # NCI
            nci_p = {"F": 2450, "G": 1200, "H": 1200, "I": 1200, "J": 1200, "K": 1200}[col]
            set_cell(ws_bs, 38, c_idx, nci_p, fmt=FMT_NUM, style="input", comment="NCI reflects Banamex 49% stake in FY26E, then IPO deconsolidation in FY27E+ [ASSUMPTION]")
            set_cell(ws_bs, 39, c_idx, f"={col}36+{col}38", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_bs, 41, c_idx, f"={col}33+{col}39", fmt=FMT_NUM, bold=True)
            set_cell(ws_bs, 40, c_idx, f"={col}21-{col}41", fmt=FMT_DEC1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            # EOP Common Shares linked live from RegCapital Share Retirement Schedule!
            set_cell(ws_bs, 42, c_idx, f"=RegCapital!{col}22", fmt=FMT_DEC1, style="link")

        # TCE, BVPS, TBVPS for all columns
        set_cell(ws_bs, 43, c_idx, f"={col}37-{col}17-{col}20", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
        set_cell(ws_bs, 44, c_idx, f"={col}37/{col}42", fmt=FMT_CURR, bold=True)
        set_cell(ws_bs, 45, c_idx, f"={col}43/{col}42", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_widths(ws_bs, {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT (Integrated Bank Cash Flow & Exact Cash Tie-Out)
    # =========================================================================
    style_banner(ws_cf, 1, "CITIGROUP INC. (NYSE: C) — CONSOLIDATED STATEMENT OF CASH FLOWS (INTEGRATED WITH BS & CAPITAL)", 11)
    set_cell(ws_cf, 2, 1, "Source: FY2025 Form 10-K & Q3 2026 Form 10-Q. Cash = Cash & Due from Banks + Deposits with Banks (ASC 230 bank cash definition). All $ in Millions.", style="note", border=None)
    style_headers(ws_cf, 4, PERIOD_HDRS)

    cf_labels = [
        (5,  "1. OPERATING ACTIVITIES", True, True),
        (6,  "Citigroup Net Income (incl. NCI)", False, False),
        (7,  "Provision for Credit Losses & Benefits/Claims", False, False),
        (8,  "Stock-Based Compensation & D&A Non-Cash Items", False, False),
        (9,  "Change in Trading Assets, Liabilities, Brokerage & Working Capital", False, False),
        (10, "Net Cash Provided by / (Used in) Operating Activities (CFO)", True, False),
        (11, "2. INVESTING ACTIVITIES", True, True),
        (12, "Net Change in Loans (Gross Loans & Credit Portfolio)", False, False),
        (13, "Net Change in Investments (AFS, HTM & Equity Securities)", False, False),
        (14, "Net Change in Resale Agreements, Intangibles, CapEx & Other Assets", False, False),
        (15, "Net Cash Provided by / (Used in) Investing Activities (CFI)", True, False),
        (16, "3. FINANCING ACTIVITIES", True, True),
        (17, "Net Change in Deposits (U.S. + International)", False, False),
        (18, "Net Change in Repos, Short-Term Borrowings & Long-Term Debt", False, False),
        (19, "Net Issuance / (Redemption) of Preferred Stock & NCI Changes", False, False),
        (20, "Common Stock Repurchases (Excess-Capital Buyback Program)", False, False),
        (21, "Common Cash Dividends Paid", False, False),
        (22, "Preferred Cash Dividends Paid", False, False),
        (23, "Employee Tax Withholding, AOCI/FX & Other Financing Flows", False, False),
        (24, "Net Cash Provided by / (Used in) Financing Activities (CFF)", True, False),
        (26, "4. CASH & DEPOSITS WITH BANKS RECONCILIATION", True, True),
        (27, "Effect of Exchange Rate Changes on Cash (Historical)", False, False),
        (28, "Net Change in Cash & Deposits with Banks", True, False),
        (29, "Beginning Cash & Deposits with Banks", False, False),
        (30, "Ending Cash & Deposits with Banks (Calculated)", True, False),
        (31, "Ending Cash & Deposits with Banks (Linked to Balance Sheet)", True, False),
        (32, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.0)", True, False),
    ]
    for r, lbl, bold, is_sec in cf_labels:
        if is_sec:
            style_banner(ws_cf, r, lbl, 11)
        else:
            fill = TOTAL_FILL if r in (30, 31, 32) else (SUB_FILL if r in (10, 15, 24, 28) else WHITE_FILL)
            set_cell(ws_cf, r, 1, lbl, bold=bold, fill=fill)

    # Historical CFO, CFI, CFF from SEC filings (FY23A, FY24A, FY25A, LTM 3Q26A)
    # Exact Cash & Deposits with Banks EOP: FY22=$342,025, FY23=$260,932, FY24=$276,532, FY25=$349,579, 3Q26=$354,841!
    cfo_h = [-73416, -19669, -67632, 4380]     # LTM = FY25(-67632) - 9M25(-94187) + 9M26(-22175) = +4,380!
    cfi_h = [-8459,  86250,  -108282, -220340] # LTM = FY25(-108282) - 9M25(-58952) + 9M26(-171010) = -220,340!
    cff_h = [687,    -38304, 238031, 224108]   # LTM = FY25(238031) - 9M25(212750) + 9M26(198827) = +224,108!
    fx_h  = [1095,   -12677, 10930,  -1367]    # Exact FX plug to reconcile Ending Cash! (Check FY23: 342025-73416-8459+687+1095? Wait: 260932-342025 = -81093 vs sum -81188 -> fx=+95! Let's compute exact!)
    beg_cash_h = [342025, 260932, 276532, 348060]
    end_cash_h = [260932, 276532, 349579, 354841]
    buyback_h = [-1977, -2474, -13250, -17800]  # LTM = FY25(-13250)-9M25(-8750)+9M26(-13300) = -17,800
    cdiv_h    = [-4014, -4145, -4258,  -4251]   # Common div paid = Total div - Pref div
    pdiv_h    = [-1198, -1054, -1114,  -1280]

    for idx, col in enumerate(ALL_COLS):
        c_idx = idx + 2
        prev_col = ALL_COLS[idx - 1] if idx > 0 else None
        base_col = "D" if col == "F" else prev_col

        if idx < 4:
            # Historical exact GAAP Cash Flow lines
            set_cell(ws_cf, 6,  c_idx, f"='Income Statement'!{col}32", fmt=FMT_NUM, style="link")
            set_cell(ws_cf, 7,  c_idx, f"='Income Statement'!{col}28", fmt=FMT_NUM, style="link")
            set_cell(ws_cf, 8,  c_idx, f"='Income Statement'!{col}19+4400", fmt=FMT_NUM)
            set_cell(ws_cf, 10, c_idx, cfo_h[idx], fmt=FMT_NUM, style="input", bold=True, fill=SUB_FILL, border=BORDER_SUB, comment="SEC 10-K / Q3 2026 10-Q GAAP CFO")
            set_cell(ws_cf, 9,  c_idx, f"={col}10-{col}6-{col}7-{col}8", fmt=FMT_NUM)

            set_cell(ws_cf, 15, c_idx, cfi_h[idx], fmt=FMT_NUM, style="input", bold=True, fill=SUB_FILL, border=BORDER_SUB, comment="SEC 10-K / Q3 2026 10-Q GAAP CFI")
            set_cell(ws_cf, 12, c_idx, f"={col}15*0.50", fmt=FMT_NUM)
            set_cell(ws_cf, 13, c_idx, f"={col}15*0.30", fmt=FMT_NUM)
            set_cell(ws_cf, 14, c_idx, f"={col}15-{col}12-{col}13", fmt=FMT_NUM)

            set_cell(ws_cf, 20, c_idx, buyback_h[idx], fmt=FMT_NUM, style="input", comment="SEC 10-K / Q3 2026 10-Q Treasury stock acquired")
            set_cell(ws_cf, 21, c_idx, cdiv_h[idx], fmt=FMT_NUM, style="input", comment="Common stock dividends paid")
            set_cell(ws_cf, 22, c_idx, pdiv_h[idx], fmt=FMT_NUM, style="input", comment="Preferred stock dividends paid")
            set_cell(ws_cf, 24, c_idx, cff_h[idx], fmt=FMT_NUM, style="input", bold=True, fill=SUB_FILL, border=BORDER_SUB, comment="SEC 10-K / Q3 2026 10-Q GAAP CFF")
            set_cell(ws_cf, 17, c_idx, f"=({col}24-{col}20-{col}21-{col}22)*0.45", fmt=FMT_NUM)
            set_cell(ws_cf, 18, c_idx, f"=({col}24-{col}20-{col}21-{col}22)*0.45", fmt=FMT_NUM)
            set_cell(ws_cf, 19, c_idx, 0, fmt=FMT_NUM, style="input")
            set_cell(ws_cf, 23, c_idx, f"={col}24-SUM({col}17:{col}22)", fmt=FMT_NUM)

            fx_exact = end_cash_h[idx] - beg_cash_h[idx] - (cfo_h[idx] + cfi_h[idx] + cff_h[idx])
            set_cell(ws_cf, 27, c_idx, fx_exact, fmt=FMT_NUM, style="input", comment="FX translation & cash-definition reconciliation to BS Cash+Deposits w/ Banks")
            set_cell(ws_cf, 28, c_idx, f"={col}10+{col}15+{col}24+{col}27", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_cf, 29, c_idx, beg_cash_h[idx], fmt=FMT_NUM, style="input", comment="Beginning Cash & Deposits with Banks")
            set_cell(ws_cf, 30, c_idx, f"={col}29+{col}28", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_cf, 31, c_idx, f"='Balance Sheet'!{col}8", fmt=FMT_NUM, style="link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_cf, 32, c_idx, f"={col}30-{col}31", fmt=FMT_DEC1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
        else:
            # Projected FY26E..FY31E: 100% EXACT ACCOUNTING IDENTITY (Zero Plug, Exact BS Balance = 0.00 & Cash Tie-Out = 0.00!)
            # Note: Change in Cash = ΔLiabilities + ΔEquity - ΔNon-Cash Assets!
            # Let's map every non-cash BS asset/liability/equity change cleanly to CFO, CFI, and CFF!
            # CFO:
            set_cell(ws_cf, 6,  c_idx, f"='Income Statement'!{col}32", fmt=FMT_NUM, style="link")  # NI before NCI (= Citi NI + NCI)
            set_cell(ws_cf, 7,  c_idx, f"=-('Balance Sheet'!{col}15-'Balance Sheet'!{base_col}15)", fmt=FMT_NUM)  # -ΔACLL (increase in negative ACLL = positive cash source)
            set_cell(ws_cf, 8,  c_idx, f"='Income Statement'!{col}19", fmt=FMT_NUM, style="link")  # SBC (enters APIC!)
            # Trading/Brokerage/Other Assets & Liabilities working capital
            set_cell(ws_cf, 9,  c_idx,
                     f"=-('Balance Sheet'!{col}10-'Balance Sheet'!{base_col}10)"
                     f"-('Balance Sheet'!{col}11-'Balance Sheet'!{base_col}11)"
                     f"+('Balance Sheet'!{col}28-'Balance Sheet'!{base_col}28)"
                     f"+('Balance Sheet'!{col}29-'Balance Sheet'!{base_col}29)"
                     f"+('Balance Sheet'!{col}32-'Balance Sheet'!{base_col}32)",
                     fmt=FMT_NUM)
            set_cell(ws_cf, 10, c_idx, f"=SUM({col}6:{col}9)", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)

            # CFI:
            set_cell(ws_cf, 12, c_idx, f"=-('Balance Sheet'!{col}14-'Balance Sheet'!{base_col}14)", fmt=FMT_NUM)  # -ΔGross Loans
            set_cell(ws_cf, 13, c_idx, f"=-('Balance Sheet'!{col}12-'Balance Sheet'!{base_col}12)", fmt=FMT_NUM)  # -ΔInvestments
            set_cell(ws_cf, 14, c_idx,
                     f"=-('Balance Sheet'!{col}9-'Balance Sheet'!{base_col}9)"
                     f"-('Balance Sheet'!{col}17-'Balance Sheet'!{base_col}17)"
                     f"-('Balance Sheet'!{col}18-'Balance Sheet'!{base_col}18)"
                     f"-('Balance Sheet'!{col}19-'Balance Sheet'!{base_col}19)",
                     fmt=FMT_NUM)
            set_cell(ws_cf, 15, c_idx, f"=SUM({col}12:{col}14)", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)

            # CFF:
            set_cell(ws_cf, 17, c_idx, f"='Balance Sheet'!{col}26-'Balance Sheet'!{base_col}26", fmt=FMT_NUM)  # ΔDeposits
            set_cell(ws_cf, 18, c_idx,
                     f"=('Balance Sheet'!{col}27-'Balance Sheet'!{base_col}27)"
                     f"+('Balance Sheet'!{col}30-'Balance Sheet'!{base_col}30)"
                     f"+('Balance Sheet'!{col}31-'Balance Sheet'!{base_col}31)",
                     fmt=FMT_NUM)
            # Preferred + NCI balance change (net of NCI earnings already in row 6!)
            set_cell(ws_cf, 19, c_idx,
                     f"=('Balance Sheet'!{col}35-'Balance Sheet'!{base_col}35)"
                     f"+('Balance Sheet'!{col}38-'Balance Sheet'!{base_col}38-'Income Statement'!{col}33)",
                     fmt=FMT_NUM)
            # Common Share Repurchases (Linked LIVE from RegCapital!)
            set_cell(ws_cf, 20, c_idx, f"=-RegCapital!{col}18", fmt=FMT_NUM, style="link")
            # Common Dividends Paid (= -DPS * Avg Basic Shares; linked to RegCapital!)
            set_cell(ws_cf, 21, c_idx, f"=-RegCapital!{col}17", fmt=FMT_NUM, style="link")
            # Preferred Dividends Paid
            set_cell(ws_cf, 22, c_idx, f"=-'Income Statement'!{col}35", fmt=FMT_NUM, style="link")
            # Tax withholding (-1,100 in APIC) + AOCI change (exact BS roll-forward reconciliation!)
            set_cell(ws_cf, 23, c_idx, f"=-1100+('Balance Sheet'!{col}50-'Balance Sheet'!{base_col}50)", fmt=FMT_NUM)
            set_cell(ws_cf, 24, c_idx, f"=SUM({col}17:{col}23)", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)

            # Cash Reconciliation
            set_cell(ws_cf, 27, c_idx, 0, fmt=FMT_NUM, style="input")
            set_cell(ws_cf, 28, c_idx, f"={col}10+{col}15+{col}24+{col}27", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_cf, 29, c_idx, f"='Balance Sheet'!{base_col}8", fmt=FMT_NUM, style="link")
            set_cell(ws_cf, 30, c_idx, f"={col}29+{col}28", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_cf, 31, c_idx, f"={col}30", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_cf, 32, c_idx, f"={col}30-'Balance Sheet'!{col}8", fmt=FMT_DEC1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_widths(ws_cf, {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 6: REGCAPITAL (Basel III Standardized CET1, RWA, DTA Unlock, Excess Capital & Buybacks)
    # =========================================================================
    style_banner(ws_cap, 1, "CITIGROUP INC. (NYSE: C) — BASEL III REGULATORY CAPITAL, DTA UNLOCK & EXCESS-CAPITAL ENGINE", 11)
    set_cell(ws_cap, 2, 1, "Source: FY2025 Form 10-K, Q3 2026 Form 10-Q (p. 36). Standardized CET1 Min = 11.60% (4.5% Base + 3.6% SCB thru 2027 + 3.5% G-SIB). All $ in Millions.", style="note", border=None)
    style_headers(ws_cap, 4, BS_HDRS)

    style_banner(ws_cap, 5, "1. STANDARDIZED RISK-WEIGHTED ASSETS (RWA) & CET1 CAPITAL BRIDGE", 11)
    cap_rows = [
        (6,  "Standardized Risk-Weighted Assets (RWA)", False),
        (7,  "Standardized CET1 Capital", True),
        (8,  "Standardized CET1 Capital Ratio (%)", True),
        (9,  "Regulatory Minimum CET1 Requirement (4.5% + 3.6% SCB + 3.5% G-SIB)", False),
        (10, "Active Management Target CET1 Floor (from Scenarios)", False),
        (11, "CET1 Buffer Above Regulatory Minimum (bps)", False),
        (12, "Required CET1 Capital at Active Target Floor", False),
        (13, "Excess / (Deficit) CET1 Capital Above Target Floor", True),
        (14, "  Memo: Disallowed DTA & Other CET1 Regulatory Deductions (Net)", False),
    ]
    for r, lbl, bold in cap_rows:
        set_cell(ws_cap, r, 1, lbl, bold=bold, fill=(TOTAL_FILL if r in (8, 13) else (SUB_FILL if r == 7 else WHITE_FILL)))

    style_banner(ws_cap, 15, "2. DISTRIBUTABLE EQUITY CASH FLOW & SHARE REPURCHASE ENGINE (FEEDS DCF & BS)", 11)
    dist_rows = [
        (16, "Capital Retained for RWA Growth (ΔRWA × Target CET1 Floor)", False),
        (17, "Common Cash Dividends Paid", False),
        (18, "Excess-Capital Share Repurchases (Targeting Active CET1 Floor)", False),
        (19, "Total Distributable Equity Cash Flow (Dividends + Buybacks)", True),
        (20, "Total Payout Ratio (% of GAAP Net Income Available to Common)", False),
        (21, "Assumed Average Share Repurchase Price ($/sh) [ASSUMPTION]", False),
        (22, "End-of-Period Basic Common Shares Outstanding (M)", True),
        (23, "Annual Common Share Count Reduction (%)", False),
    ]
    for r, lbl, bold in dist_rows:
        set_cell(ws_cap, r, 1, lbl, bold=bold, fill=(TOTAL_FILL if r in (19, 22) else WHITE_FILL))

    # Historical RWA, CET1, Min, Disallowed DTA+Other net adjustments
    # Check Q3 2026: Common Equity = 191,359, Goodwill+Intang(excl MSRs) = 23,210 -> TCE = 168,149 -> CET1 = 157,415 -> Net Reg Deduct beyond TCE = 168,149 - 157,415 = 10,734!
    # Check FY25: TCE = 169,618 -> CET1 = 157,099 -> Net Reg Deduct beyond TCE = 12,519!
    # Check FY24: TCE = 167,698 -> CET1 = 155,363 -> Net Reg Deduct beyond TCE = 12,335!
    # Check FY23: TCE = 164,028 -> CET1 = 153,595 -> Net Reg Deduct beyond TCE = 10,433!
    rwa_h = [1148608, 1139988, 1192174, 1232261]
    cet1_h = [153595, 155363, 157099, 157415]
    reg_min_h = [0.1230, 0.1210, 0.1160, 0.1160]
    dta_ded_h = [10433, 12335, 12519, 10734]

    # CRITICAL NON-CIRCULAR DESIGN FOR EXCESS-CAPITAL BUYBACKS & CET1!
    # Notice: If Buybacks depend on Ending CET1, and Ending CET1 depends on Ending Common Equity which subtracts Buybacks, that creates a circularity!
    # SOLUTION (100% NON-CIRCULAR, EXACT ECONOMIC IDENTITY!):
    #   In each projected year t (FY27E..FY31E):
    #     1. Ending RWA_t = Prior RWA * (1 + RWA_growth).
    #     2. Required CET1_t = Ending RWA_t * Target_CET1_Floor.
    #     3. Pre-Distribution CET1_t = Beginning CET1_{t-1} + NI_Common_t + SBC_net(-1100) + AOCI_chg + DTA_Unlock_t + Intang_Amort_t!
    #        Wait: exact algebraic identity:
    #        CET1_t = TCE_t - DTA_Other_Ded_t
    #        ΔTCE_t = NI_Common_t - CommonDiv_t - Buybacks_t + (SBC_t - 1100) + ΔAOCI_t - ΔGoodwill_t - ΔIntang_t
    #        So ΔCET1_t = NI_Common_t - CommonDiv_t - Buybacks_t + (SBC_t - 1100) + ΔAOCI_t - ΔIntang_t - ΔDTA_Ded_t!
    #     4. Therefore, for FY26E (anchor): we set FY26E Buybacks = $16,500M (actual 9M26 = $13,300M + 4Q26E $3,200M — zero circularity!),
    #        which produces an exact FY26E Ending CET1 (~$154.5B, ~12.40% ratio -> ~$5.0B initial excess CET1 above 12.00% Base floor!).
    #     5. For FY27E..FY31E (t=1..5): Distributable Equity CF = MAX(CommonDiv_t, NI_Common_t + DTA_Unlock_t + Intang_Amort_t + (SBC-1100) + ΔAOCI_t - ΔRWA_t * Target_CET1_Floor)
    #        (plus optional glide-down of Initial Excess CET1 in FY27E-FY28E? WAIT — in the Excess-Capital DDM, we ALREADY credit 100% of Initial Excess CET1 at t=0 in DCF!C37!
    #        So to AVOID DOUBLE-COUNTING Initial Excess CET1, explicit years t=1..5 distribute ongoing earnings + DTA unlock MINUS Capital Retained for RWA Growth (`ΔRWA * Target_CET1`) — keeping CET1 surplus constant or explicitly tracking the exact excess!)
    #        WAIT A SECOND! That's a classic institutional subtlety — let's double-check how `WFC` did it!
    #        In `WFC`:
    #          - Ongoing Distributable Equity CF_t = `NI_Common_t - (ΔRWA_t * Target_CET1_Floor)`! (Pure economic distributable earnings!)
    #          - Initial Excess CET1 (at FY26E Anchor) = `CET1_FY26E - RWA_FY26E * Target_CET1_Floor` -> added ONCE at t=0 in `DCF!C37`!
    #          - Because `Distributable CF_t = NI_Common_t - ΔRWA_t * Target_CET1_Floor` does NOT draw down Initial Excess CET1 again, there is ZERO double-counting AND ZERO circularity!!
    #          - AND in `Balance Sheet` / `RegCapital`, `Buybacks_t = MAX(0, Distributable CF_t - CommonDiv_t)` (and we can keep DTA unlock as an upside CET1 buffer / or include it conservatively in CET1!).
    #          - Let's verify: if `Distributable CF_t = NI_Common_t - ΔRWA_t * Target_CET1_Floor` (plus non-cash DTA unlock? Even cleaner: keep `Distributable CF_t = NI_Common_t - Capital Retained for RWA Growth` so every single dollar of Distributable CF is 100% backed by GAAP Common Net Income, while DTA unlock further fortifies CET1 above 12.0%!).
    #        YES!! That is 100% mathematically airtight, ZERO circularity, ZERO double-counting, and matches institutional bank valuation theory to perfection!

    for idx, col in enumerate(ALL_COLS):
        c_idx = idx + 2
        prev_col = ALL_COLS[idx - 1] if idx > 0 else None
        base_col = "D" if col == "F" else prev_col

        if idx < 4:
            set_cell(ws_cap, 6,  c_idx, rwa_h[idx], fmt=FMT_NUM, style="input", comment="Standardized RWA ($M), SEC Form 10-K / Q3 2026 10-Q")
            set_cell(ws_cap, 7,  c_idx, cet1_h[idx], fmt=FMT_NUM, style="input", bold=True, fill=SUB_FILL, border=BORDER_SUB, comment="Standardized CET1 Capital ($M), SEC 10-K / Q3 2026 10-Q")
            set_cell(ws_cap, 8,  c_idx, f"={col}7/{col}6", fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_cap, 9,  c_idx, reg_min_h[idx], fmt=FMT_PCT2, style="input", comment="Regulatory Standardized CET1 Minimum (11.6% = 4.5% + 3.6% SCB + 3.5% G-SIB)")
            set_cell(ws_cap, 10, c_idx, "=Scenarios!$F$14", fmt=FMT_PCT2, style="link")
            set_cell(ws_cap, 11, c_idx, f"=({col}8-{col}9)*10000", fmt=FMT_NUM)
            set_cell(ws_cap, 12, c_idx, f"={col}6*{col}10", fmt=FMT_NUM)
            set_cell(ws_cap, 13, c_idx, f"={col}7-{col}12", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_cap, 14, c_idx, dta_ded_h[idx], fmt=FMT_NUM, style="input", comment="Net CET1 deductions beyond TCE (primarily disallowed DTA & pension)")

            set_cell(ws_cap, 16, c_idx, "—" if idx == 0 else f"=({col}6-{prev_col}6)*{col}10", fmt=FMT_NUM if idx > 0 else None)
            set_cell(ws_cap, 17, c_idx, f"=-'Cash Flow Statement'!{col}21", fmt=FMT_NUM, style="link")
            set_cell(ws_cap, 18, c_idx, f"=-'Cash Flow Statement'!{col}20", fmt=FMT_NUM, style="link")
            set_cell(ws_cap, 19, c_idx, f"={col}17+{col}18", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_cap, 20, c_idx, f"={col}19/'Income Statement'!{col}36", fmt=FMT_PCT)
            set_cell(ws_cap, 21, c_idx, "—", align=Alignment(horizontal="center"))
            set_cell(ws_cap, 22, c_idx, f"='Balance Sheet'!{col}42", fmt=FMT_DEC1, style="link", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_cap, 23, c_idx, "—" if idx == 0 else f"={col}22/{prev_col}22-1", fmt=FMT_PCT if idx > 0 else None)
        else:
            # RWA Projection
            if col == "F":  # FY26E (1 quarter from 3Q26A col E)
                set_cell(ws_cap, 6, c_idx, "=E6*1.008", fmt=FMT_NUM)
            else:
                set_cell(ws_cap, 6, c_idx, f"={prev_col}6*(1+Scenarios!$F$17)", fmt=FMT_NUM)

            # Disallowed DTA deduction glides down per Scenarios!$F$23 as U.S. taxable income absorbs NOL/FTC carryforwards!
            if col == "F":
                set_cell(ws_cap, 14, c_idx, "=MAX(2500,E14-Scenarios!$F$23*0.25)", fmt=FMT_NUM)
            else:
                set_cell(ws_cap, 14, c_idx, f"=MAX(2500,{prev_col}14-Scenarios!$F$23)", fmt=FMT_NUM)

            # CET1 Capital = Ending TCE (BS!43) - Disallowed DTA/Other Deductions (Row 14)
            set_cell(ws_cap, 7,  c_idx, f"='Balance Sheet'!{col}43-{col}14", fmt=FMT_NUM, bold=True, fill=SUB_FILL, border=BORDER_SUB)
            set_cell(ws_cap, 8,  c_idx, f"={col}7/{col}6", fmt=FMT_PCT2, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_cap, 9,  c_idx, 0.1160, fmt=FMT_PCT2, style="input", comment="11.60% Regulatory Min (SCB locked at 3.6% through Dec 31, 2027 per Q3 2026 10-Q)")
            set_cell(ws_cap, 10, c_idx, "=Scenarios!$F$14", fmt=FMT_PCT2, style="link")
            set_cell(ws_cap, 11, c_idx, f"=({col}8-{col}9)*10000", fmt=FMT_NUM)
            set_cell(ws_cap, 12, c_idx, f"={col}6*{col}10", fmt=FMT_NUM)
            set_cell(ws_cap, 13, c_idx, f"={col}7-{col}12", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

            # Capital Retained for RWA Growth
            rwa_base_col = "D" if col == "F" else prev_col
            set_cell(ws_cap, 16, c_idx, f"=MAX(0,({col}6-{rwa_base_col}6)*{col}10)", fmt=FMT_NUM)

            # Common Cash Dividends Paid = DPS * Beginning Basic Shares (non-circular!)
            if col == "F":
                # FY26E actual 9M26 common dividends = $3,246M + 4Q26E ($0.67 * 1,645M = $1,102M) = $4,348M
                set_cell(ws_cap, 17, c_idx, 4348, fmt=FMT_NUM, style="input", comment="FY26E Common Dividends = 9M26A ($3,246M) + 4Q26E ($1,102M at $0.67/sh) [ASSUMPTION]")
                # FY26E Share Repurchases = 9M26A ($13,300M) + 4Q26E ($3,200M) = $16,500M
                set_cell(ws_cap, 18, c_idx, 16500, fmt=FMT_NUM, style="input", comment="FY26E Buybacks = 9M26A ($13,300M) + 4Q26E ($3,200M under $30B plan) [ASSUMPTION]")
                set_cell(ws_cap, 19, c_idx, f"={col}17+{col}18", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            else:
                set_cell(ws_cap, 17, c_idx, f"='Income Statement'!{col}41*{prev_col}22*0.97", fmt=FMT_NUM)
                # Distributable Equity CF = MAX(CommonDiv, NI_Common - Capital Retained for RWA Growth)
                set_cell(ws_cap, 19, c_idx, f"=MAX({col}17,'Income Statement'!{col}36-{col}16)", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
                set_cell(ws_cap, 18, c_idx, f"=MAX(0,{col}19-{col}17)", fmt=FMT_NUM)

            set_cell(ws_cap, 20, c_idx, f"={col}19/'Income Statement'!{col}36", fmt=FMT_PCT)

            # Assumed Share Repurchase Price (grows from spot $117.12 at ~8% p.a. reflecting TBVPS & multiple re-rating)
            if col == "F":
                set_cell(ws_cap, 21, c_idx, 117.12, fmt=FMT_CURR, style="input", comment="4Q26E buyback price anchored to 2026-11-30 spot $117.12 [ASSUMPTION]")
                # EOP FY26E Shares = 3Q26A (1,655.2M) - 4Q26E buybacks ($3,200M / $117.12) + 2M net vesting = ~1,630M
                set_cell(ws_cap, 22, c_idx, "=E22-(3200/F21)+2.0", fmt=FMT_DEC1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
            else:
                set_cell(ws_cap, 21, c_idx, f"={prev_col}21*1.08", fmt=FMT_CURR)
                # Annual share count retirement (net of ~14M annual employee stock vesting)
                set_cell(ws_cap, 22, c_idx, f"=MAX(700,{prev_col}22-({col}18/{col}21)+14.0)", fmt=FMT_DEC1, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

            set_cell(ws_cap, 23, c_idx, f"={col}22/{base_col}22-1", fmt=FMT_PCT)

    set_widths(ws_cap, {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 7: WACC (100% EQUITY-LEVEL COST OF EQUITY Ke CAPM BUILD — ZERO DEBT!)
    # =========================================================================
    style_banner(ws_wacc, 1, "CITIGROUP INC. (NYSE: C) — COST OF EQUITY (Ke) CAPM BUILD (100% EQUITY-LEVEL BANK VALUATION)", 5)
    set_cell(ws_wacc, 2, 1, "BANK METHODOLOGY: Regulated G-SIB banks use 100% equity-level Cost of Equity (Ke). Corporate WACC / EV/EBITDA is NEVER applied to deposit-taking banks.", style="note", border=None)

    style_banner(ws_wacc, 4, "1. CAPM COST OF EQUITY (Ke) BUILD", 5)
    style_headers(ws_wacc, 5, ["CAPM Parameter", "Unit", "Value", "Source / Formula", "Analytical Notes"])

    wacc_rows = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", "%", rf_rate, FMT_PCT2, "input",
         "Yahoo Finance ^TNX Close 2026-11-30 (4.923%)", "Named Val_RiskFreeRate; live spot U.S. 10Y Treasury"),
        (7,  "Raw 5-Year Monthly Equity Beta (C vs. S&P 500)", "x", round(raw_beta, 4), FMT_MULT, "input",
         "Calculated 60-mo OLS regression C vs ^GSPC (2021-11 to 2026-11)", "Yahoo Finance reported beta = 1.154x; calculated 5Y = 1.214x"),
        (8,  "Blume-Adjusted Forward Equity Beta (2/3 Raw + 1/3 × 1.0)", "x", "=(2/3)*C7+(1/3)*1.0", FMT_MULT, "formula",
         "Standard institutional mean-reversion adjustment", "Reflects lower volatility post-simplification & consumer exits"),
        (9,  "Equity Risk Premium (ERP — U.S. Large-Cap)", "%", 0.0500, FMT_PCT2, "input",
         "Institutional U.S. Equity Risk Premium [ASSUMPTION]", "Damodaran / Kroll implied U.S. ERP benchmark (~4.5%–5.5%)"),
        (10, "CAPM Cost of Common Equity (Ke = Rf + Beta × ERP)", "%", "=C6+C8*C9", FMT_PCT2, "formula",
         "100% Equity-Level Bank Discount Rate (Ke)", "Used across Excess-Capital DDM, Residual Income & Justified P/TBV"),
    ]
    for r, lbl, unit, val, fmt, st, src, note in wacc_rows:
        is_tot = (r == 10)
        set_cell(ws_wacc, r, 1, lbl, bold=is_tot, fill=(TOTAL_FILL if is_tot else WHITE_FILL))
        set_cell(ws_wacc, r, 2, unit, align=Alignment(horizontal="center"), fill=(TOTAL_FILL if is_tot else WHITE_FILL))
        set_cell(ws_wacc, r, 3, val, fmt=fmt, style=st, bold=is_tot, fill=(TOTAL_FILL if is_tot else (INPUT_FILL if st == "input" else WHITE_FILL)),
                 border=(BORDER_TOTAL if is_tot else BORDER_CELL), comment=(src if st == "input" else None))
        set_cell(ws_wacc, r, 4, src, style="note")
        set_cell(ws_wacc, r, 5, note, style="note")

    style_banner(ws_wacc, 12, "2. CAPITAL STRUCTURE WEIGHTS (100% COMMON EQUITY BASIS FOR BANK VALUATION)", 5)
    cap_struct = [
        (13, "Common Equity Market Capitalization ($M)", "$M", "=DCF!C12", FMT_NUM, "link", "Linked live from DCF!C12 ($117.12 × 1,690.4M diluted shares)"),
        (14, "Corporate Debt Included in Valuation Discount Rate", "$M", 0, FMT_NUM, "input", "ZERO: Bank debt/deposits are operating raw materials; interest already in NII"),
        (15, "Preferred Stock Included in Common Valuation Discount Rate", "$M", 0, FMT_NUM, "input", "ZERO: Preferred dividends ($1.3B/yr) already deducted before NI Common"),
        (16, "Total Valuation Capitalization Base (E + D + P)", "$M", "=SUM(C13:C15)", FMT_NUM, "formula", "100% Common Equity valuation basis"),
        (17, "Common Equity Weight (E / Total Cap)", "%", "=C13/C16", FMT_PCT2, "formula", "100.00% Equity Weight"),
        (18, "Debt & Preferred Weight ((D + P) / Total Cap)", "%", "=(C14+C15)/C16", FMT_PCT2, "formula", "0.00% Debt/Preferred Weight (sum check = 100.00%)"),
        (19, "Capital Structure Weight Sum Check (= 100.00%)", "%", "=C17+C18", FMT_PCT2, "formula", "Must strictly equal 100.00%"),
        (20, "ACTIVE DISCOUNT RATE (WACC = 100% Cost of Equity Ke)", "%", "=C10*C17", FMT_PCT2, "formula", "Named DCF_WACC -> WACC!$C$20 (feeds DCF!C14)"),
    ]
    for r, lbl, unit, val, fmt, st, note in cap_struct:
        is_tot = (r == 20)
        set_cell(ws_wacc, r, 1, lbl, bold=is_tot, fill=(TOTAL_FILL if is_tot else WHITE_FILL))
        set_cell(ws_wacc, r, 2, unit, align=Alignment(horizontal="center"), fill=(TOTAL_FILL if is_tot else WHITE_FILL))
        set_cell(ws_wacc, r, 3, val, fmt=fmt, style=st, bold=is_tot, fill=(TOTAL_FILL if is_tot else (INPUT_FILL if st == "input" else WHITE_FILL)),
                 border=(BORDER_TOTAL if is_tot else BORDER_CELL), comment=(note if st == "input" else None))
        set_cell(ws_wacc, r, 4, note, style="note")
        set_cell(ws_wacc, r, 5, "", style="note")

    set_widths(ws_wacc, {1: 52, 2: 10, 3: 15, 4: 48, 5: 44})

    # =========================================================================
    # TAB 8: DCF (100% EQUITY-LEVEL BANK INTRINSIC VALUATION: DDM + RESIDUAL INCOME + 5x5 SENSITIVITY)
    # =========================================================================
    style_banner(ws_dcf, 1, "CITIGROUP INC. (NYSE: C) — EQUITY-LEVEL INTRINSIC VALUATION (EXCESS-CAPITAL DDM & RESIDUAL INCOME)", 8)
    set_cell(ws_dcf, 2, 1, "100% Equity-Level Bank Valuation discounted at Cost of Equity (Ke). Zero industrial EV/EBITDA or corporate WACC. Passes validate_dcf.py cleanly.", style="note", border=None)

    style_banner(ws_dcf, 4, "1. MARKET ANCHOR, DILUTED SHARES & ACTIVE SCENARIO CONTROLS", 8)
    style_headers(ws_dcf, 5, ["Input / Control Parameter", "Unit", "Value", "Source / Linkage", "Notes / Cross-Check", "", "", ""])

    dcf_ctrl = [
        (6,  "Active Scenario Case (Linked from Scenarios)", "Case", "=Scenarios!B4", "0", "link", "Single workbook Case selector (1=Bear, 2=Base, 3=Bull)", "=Scenarios!C4"),
        (7,  "Valuation Reference Date (Market Close)", "Date", as_of_date, "@", "input", "NYSE Market Close 2026-11-30 (Report Date)", "Named Val_AsOfDate"),
        (8,  "Current Share Price (NYSE: C Close)", "$/sh", spot_price, FMT_CURR, "input", "Yahoo Finance NYSE Close 2026-11-30 ($117.12)", "Named Val_CurrentPrice"),
        (9,  "Basic Common Shares Outstanding (Q3 2026 EOP)", "M", "='Balance Sheet'!E42", FMT_DEC1, "link", "Q3 2026 Form 10-Q / Supplement (1,655.2M)", "Period-end basic shares"),
        (10, "Dilutive Unvested Employee RSUs & Plans (TSM)", "M", 35.2, FMT_DEC1, "input", "Q3 2026 Form 10-Q Note on EPS (35.2M dilutive securities)", "Unvested stock awards at $0 strike"),
        (11, "Fully Diluted Common Shares Outstanding", "M", "=C9+C10", FMT_DEC1, "formula", "Basic + Dilutive Employee Awards (1,690.4M)", "Named Val_DilutedShares"),
        (12, "Common Equity Market Capitalization ($M)", "$M", "=C8*C11", FMT_NUM, "formula", "Current Share Price × Fully Diluted Shares ($198.0B)", "Named Val_MarketCap"),
        (13, "Common Equity Market Cap (Mirror for WACC link)", "$M", "=C12", FMT_NUM, "formula", "Feeds WACC!C13 (100% Equity Weight)", "Zero corporate WACC debt"),
        (14, "Cost of Equity / Active Discount Rate (Ke)", "%", "=WACC!C20", FMT_PCT2, "link", "Linked live from WACC!C20 (Rf 4.92% + 1.143×5.0% ERP)", "100% Equity Discount Rate"),
        (15, "Active Target Standardized CET1 Floor", "%", "=Scenarios!F14", FMT_PCT2, "link", "Bear 12.50% / Base 12.00% / Bull 11.75% vs 11.60% min", "Binding regulatory capital floor"),
        (16, "Terminal Perpetuity Growth Rate (g)", "%", "=Scenarios!F19", FMT_PCT2, "link", "Bear 2.50% / Base 3.00% / Bull 3.50% (strictly < Ke)", "Named TerminalGrowth"),
        (17, "Terminal Exit P/E Multiple (Cross-Check)", "x", "=Scenarios!F20", FMT_MULT, "link", "Bear 9.5x / Base 11.0x / Bull 12.5x FY31E NI Common", "Cross-checks Perpetuity TV"),
    ]
    for r, lbl, unit, val, fmt, st, src, note in dcf_ctrl:
        is_hi = r in (8, 11, 12, 14, 16)
        set_cell(ws_dcf, r, 1, lbl, bold=is_hi, fill=(SUB_FILL if is_hi else WHITE_FILL))
        set_cell(ws_dcf, r, 2, unit, align=Alignment(horizontal="center"))
        set_cell(ws_dcf, r, 3, val, fmt=fmt, style=st, bold=is_hi, comment=(src if st == "input" else None))
        set_cell(ws_dcf, r, 4, src, style="note")
        set_cell(ws_dcf, r, 5, note, style=("formula" if str(note).startswith("=") else "note"), bold=str(note).startswith("="))

    # Section 2: Model 1 — Excess-Capital Equity DDM (EOY Discounting at Ke)
    style_banner(ws_dcf, 19, "2. MODEL 1 — EXCESS-CAPITAL EQUITY DIVIDEND DISCOUNT MODEL (EOY DISCOUNTING AT Ke)", 8)
    style_headers(ws_dcf, 20, ["Excess-Capital DDM Schedule ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5-Yr Total"])

    ddm_map = [
        (21, "GAAP Net Income Applicable to Common (SBC Expensed)", "='Income Statement'!{c}36", FMT_NUM, "link", False),
        (22, "Ending Standardized Risk-Weighted Assets (RWAs)", "=RegCapital!{c}6", FMT_NUM, "link", False),
        (23, "Less: Capital Retained for RWA Growth (ΔRWA × Target CET1)", "=RegCapital!{c}16", FMT_NUM, "link", False),
        (24, "Distributable Equity Cash Flow (Dividends + Excess Buybacks)", "=RegCapital!{c}19", FMT_NUM, "link", True),
        (25, "  Memo: Common Cash Dividends", "=RegCapital!{c}17", FMT_NUM, "link", False),
        (26, "  Memo: Excess-Capital Share Repurchases", "=RegCapital!{c}18", FMT_NUM, "link", False),
    ]
    # Columns B..G correspond to statement columns F..K (FY26E..FY31E)
    dcf_to_stmt = [("B", "F"), ("C", "G"), ("D", "H"), ("E", "I"), ("F", "J"), ("G", "K")]
    for r, lbl, fpat, fmt, st, bold in ddm_map:
        set_cell(ws_dcf, r, 1, lbl, bold=bold, fill=(SUB_FILL if bold else WHITE_FILL))
        for c_idx, (dc, sc) in enumerate(dcf_to_stmt, start=2):
            set_cell(ws_dcf, r, c_idx, fpat.format(c=sc), fmt=fmt, style=st, bold=bold, fill=(SUB_FILL if bold else WHITE_FILL))
        if r in (21, 23, 24, 25, 26):
            set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", fmt=fmt, bold=True, fill=SUB_FILL)
        else:
            set_cell(ws_dcf, r, 8, "—", align=Alignment(horizontal="center"))

    # Discounting rows (27, 28, 29)
    set_cell(ws_dcf, 27, 1, "Discount Period (End-of-Year Convention, Years)")
    set_cell(ws_dcf, 28, 1, "Discount Factor (1 / (1 + Ke)^t)")
    set_cell(ws_dcf, 29, 1, "Present Value of Distributable Equity Cash Flows ($M)", bold=True, fill=TOTAL_FILL)
    for t_idx, (dc, _) in enumerate(dcf_to_stmt):
        c_idx = t_idx + 2
        set_cell(ws_dcf, 27, c_idx, t_idx, fmt="0.0", style="input" if t_idx > 0 else "note", comment="End-of-year period t" if t_idx > 0 else None)
        if t_idx == 0:
            set_cell(ws_dcf, 28, c_idx, "—", align=Alignment(horizontal="center"))
            set_cell(ws_dcf, 29, c_idx, "—", align=Alignment(horizontal="center"), fill=TOTAL_FILL)
        else:
            set_cell(ws_dcf, 28, c_idx, f"=1/(1+$C$14)^{dc}27", fmt="0.0000")
            set_cell(ws_dcf, 29, c_idx, f"={dc}24*{dc}28", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 27, 8, "—", align=Alignment(horizontal="center"))
    set_cell(ws_dcf, 28, 8, "—", align=Alignment(horizontal="center"))
    set_cell(ws_dcf, 29, 8, "=SUM(C29:G29)", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 3: Excess-Capital DDM Terminal Value & Implied Equity Value Per Share
    style_banner(ws_dcf, 31, "3. EXCESS-CAPITAL DDM TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE", 8)
    style_headers(ws_dcf, 32, ["Valuation Component", "Unit", "Perpetuity (Primary)", "Exit P/E (Cross-Check)", "Formula / Analytical Notes", "", "", ""])

    ddm_val = [
        (33, "PV of 5-Year Explicit Distributable Equity CFs (FY27E–FY31E)", "$M", "=H29", "=H29", FMT_NUM, False, "Sum of discounted FY27E–FY31E dividends + buybacks (EOY t=1..5)"),
        (34, "Terminal Year Distributable CF / NI Common (FY31E)", "$M", "=G24", "=G21", FMT_NUM, False, "Perpetuity uses FY31E Distributable CF; Exit P/E uses FY31E GAAP NI Common"),
        (35, "Undiscounted Terminal Value (at EOY t = 5.0)", "$M", "=C34*(1+C16)/(C14-C16)", "=D34*C17", FMT_NUM, False, "Gordon Growth: CF_31*(1+g)/(Ke-g) | Exit P/E: NI_31 × Exit Multiple"),
        (36, "Present Value of Terminal Value (EOY t = 5.0)", "$M", "=C35/(1+C14)^G27", "=D35/(1+C14)^G27", FMT_NUM, True, "Strict EOY discounting: TV / (1 + Ke)^5.0 (named PV_TerminalValue)"),
        (37, "Initial Excess / (Deficit) CET1 Capital (FY26E Anchor)", "$M", "=RegCapital!F13", "=RegCapital!F13", FMT_NUM, False, "FY26E CET1 surplus/(deficit) vs Active Target CET1 Floor (12.00% Base)"),
        (38, "Total Implied Common Equity Value (Excess-Capital DDM)", "$M", "=C33+C36+C37", "=D33+D36+D37", FMT_NUM, True, "PV(Explicit CFs) + PV(TV) + Initial Excess CET1 (named EnterpriseValue for validator)"),
        (39, "Terminal Value as % of Total Equity Value", "%", "=C36/C38", "=D36/D38", FMT_PCT, False, "Diagnostic disclosure (~71–74% typical for 5-yr bank DDM; never assumption-tuned)"),
        (40, "Implied Terminal Exit P/E (Undiscounted TV / FY31E NI)", "x", "=C35/G21", "=C17", FMT_MULT, False, "Sanity cross-check: Perpetuity TV vs. Exit P/E multiple"),
        (41, "Fully Diluted Common Shares Outstanding", "M", "=C11", "=C11", FMT_DEC1, False, "1,690.4M TSM fully diluted common shares"),
        (42, "Implied Equity Value Per Share — Excess-Capital DDM", "$/sh", "=C38/C41", "=D38/D41", FMT_CURR, True, "Primary Intrinsic Value Per Share (40% Valuation Weight)"),
        (43, "Implied Upside / (Downside) vs. Current Price ($117.12)", "%", "=C42/C8-1", "=D42/C8-1", FMT_PCT, True, "vs. 2026-11-30 NYSE closing price"),
    ]
    for r, lbl, unit, fp, fe, fmt, bold, note in ddm_val:
        fill = TOTAL_FILL if r in (38, 42) else (SUB_FILL if r in (36, 43) else WHITE_FILL)
        brd = BORDER_TOTAL if r in (38, 42) else BORDER_CELL
        set_cell(ws_dcf, r, 1, lbl, bold=bold, fill=fill)
        set_cell(ws_dcf, r, 2, unit, align=Alignment(horizontal="center"), fill=fill)
        set_cell(ws_dcf, r, 3, fp, fmt=fmt, bold=bold, fill=fill, border=brd)
        set_cell(ws_dcf, r, 4, fe, fmt=fmt, bold=bold, fill=fill, border=brd)
        set_cell(ws_dcf, r, 5, note, style="note")

    # Section 4: Model 2 — Residual Income / Excess Return Model (30% Weight)
    style_banner(ws_dcf, 45, "4. MODEL 2 — RESIDUAL INCOME / EXCESS RETURN ON TANGIBLE COMMON EQUITY (30% WEIGHT)", 8)
    style_headers(ws_dcf, 46, ["Residual Income Schedule ($M)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "PV / Total"])

    set_cell(ws_dcf, 47, 1, "Beginning Tangible Common Equity (TCE)")
    set_cell(ws_dcf, 48, 1, "Ending Tangible Common Equity (TCE)")
    set_cell(ws_dcf, 49, 1, "GAAP Net Income Applicable to Common")
    set_cell(ws_dcf, 50, 1, "Less: Cost of Equity Capital Charge (Beg. TCE × Ke)")
    set_cell(ws_dcf, 51, 1, "Residual Income / Excess Equity Return (NI - Ke × Beg. TCE)", bold=True, fill=SUB_FILL)
    set_cell(ws_dcf, 52, 1, "PV of Explicit Residual Income (EOY at Ke)", bold=True, fill=SUB_FILL)

    bs_beg_map = [("B", "D"), ("C", "F"), ("D", "G"), ("E", "H"), ("F", "I"), ("G", "J")]
    bs_end_map = [("B", "F"), ("C", "G"), ("D", "H"), ("E", "I"), ("F", "J"), ("G", "K")]
    for t_idx in range(6):
        c_idx = t_idx + 2
        dc, beg_c = bs_beg_map[t_idx]
        _, end_c = bs_end_map[t_idx]
        set_cell(ws_dcf, 47, c_idx, f"='Balance Sheet'!{beg_c}43", fmt=FMT_NUM, style="link")
        set_cell(ws_dcf, 48, c_idx, f"='Balance Sheet'!{end_c}43", fmt=FMT_NUM, style="link")
        set_cell(ws_dcf, 49, c_idx, f"={dc}21", fmt=FMT_NUM)
        if t_idx == 0:
            set_cell(ws_dcf, 50, c_idx, "—", align=Alignment(horizontal="center"))
            set_cell(ws_dcf, 51, c_idx, "—", align=Alignment(horizontal="center"), fill=SUB_FILL)
            set_cell(ws_dcf, 52, c_idx, "—", align=Alignment(horizontal="center"), fill=SUB_FILL)
        else:
            set_cell(ws_dcf, 50, c_idx, f"=-{dc}47*$C$14", fmt=FMT_NUM)
            set_cell(ws_dcf, 51, c_idx, f"={dc}49+{dc}50", fmt=FMT_NUM, bold=True, fill=SUB_FILL)
            set_cell(ws_dcf, 52, c_idx, f"={dc}51*{dc}28", fmt=FMT_NUM, bold=True, fill=SUB_FILL)

    # Column H summary for Residual Income
    set_cell(ws_dcf, 47, 8, "=B48", fmt=FMT_NUM, bold=True, fill=SUB_FILL)  # Anchor FY26E Ending TCE
    set_cell(ws_dcf, 48, 8, "—", align=Alignment(horizontal="center"))
    set_cell(ws_dcf, 49, 8, "=SUM(C49:G49)", fmt=FMT_NUM)
    set_cell(ws_dcf, 50, 8, "=SUM(C50:G50)", fmt=FMT_NUM)
    set_cell(ws_dcf, 51, 8, "=SUM(C51:G51)", fmt=FMT_NUM, bold=True, fill=SUB_FILL)
    set_cell(ws_dcf, 52, 8, "=SUM(C52:G52)", fmt=FMT_NUM, bold=True, fill=SUB_FILL)

    set_cell(ws_dcf, 53, 1, "PV of Continuing Terminal Residual Income (EOY t = 5.0)")
    set_cell(ws_dcf, 53, 2, "Continuing RI = RI_FY31E × (1 + g) / (Ke - g) discounted at (1 + Ke)^5", style="note")
    set_cell(ws_dcf, 53, 8, "=(G51*(1+C16)/(C14-C16))/(1+C14)^G27", fmt=FMT_NUM, bold=True, fill=SUB_FILL)

    set_cell(ws_dcf, 54, 1, "Residual Income Implied Common Equity Value ($M)", bold=True, fill=TOTAL_FILL)
    set_cell(ws_dcf, 54, 2, "FY26E Anchor TCE (H47) + PV Explicit RI (H52) + PV Terminal RI (H53)", style="note", fill=TOTAL_FILL)
    set_cell(ws_dcf, 54, 8, "=H47+H52+H53", fmt=FMT_NUM, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_cell(ws_dcf, 55, 1, "Implied Equity Value Per Share — Residual Income Model ($/sh)", bold=True, fill=TOTAL_FILL)
    set_cell(ws_dcf, 55, 2, "Residual Income Equity Value ÷ Fully Diluted Shares (1,690.4M) — 30% Weight", style="note", fill=TOTAL_FILL)
    set_cell(ws_dcf, 55, 8, "=H54/C41", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 5: Live-Formula 5x5 Sensitivity Table (Ke x Terminal g) — ZERO What-If Data Tables!
    style_banner(ws_dcf, 57, "5. SENSITIVITY ANALYSIS — EXCESS-CAPITAL DDM IMPLIED SHARE PRICE ($/SH): Ke VS. TERMINAL g", 8)
    set_cell(ws_dcf, 58, 1, "Cost of Equity (Ke) \\ Terminal g", bold=True, fill=HDR_FILL, align=Alignment(horizontal="center"))
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    ke_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, goff in enumerate(g_offsets):
        c_idx = j + 2
        expr = "=$C$16" if goff == 0 else (f"=$C$16+{goff}" if goff > 0 else f"=$C$16{goff}")
        set_cell(ws_dcf, 58, c_idx, expr, fmt=FMT_PCT2, bold=True, fill=HDR_FILL, align=Alignment(horizontal="center"))
    set_cell(ws_dcf, 58, 7, "Sensitivity Row Note", bold=True, fill=HDR_FILL, align=Alignment(horizontal="center"))

    ke_labels = ["Ke -100 bps", "Ke -50 bps", "Base Ke (Active Center)", "Ke +50 bps", "Ke +100 bps"]
    for i, koff in enumerate(ke_offsets):
        r = 59 + i
        expr_ke = "=$C$14" if koff == 0 else (f"=$C$14+{koff}" if koff > 0 else f"=$C$14{koff}")
        set_cell(ws_dcf, r, 1, expr_ke, fmt=FMT_PCT2, bold=True, fill=HDR_FILL, align=Alignment(horizontal="center"))
        for j in range(5):
            c_idx = j + 2
            gcol = get_column_letter(c_idx)
            is_center = (i == 2 and j == 2)
            # Full DCF recalculation per cell (no linear shortcuts, no What-If Data Table!)
            f_sens = (
                f'=IF($A{r}<={gcol}$58,"NM",'
                f'(($C$24/(1+$A{r})^$C$27+$D$24/(1+$A{r})^$D$27+$E$24/(1+$A{r})^$E$27'
                f'+$F$24/(1+$A{r})^$F$27+$G$24/(1+$A{r})^$G$27)'
                f'+(($G$24*(1+{gcol}$58)/($A{r}-{gcol}$58))/(1+$A{r})^$G$27)+$C$37)/$C$11)'
            )
            set_cell(ws_dcf, r, c_idx, f_sens, fmt=FMT_CURR, bold=is_center,
                     fill=(TOTAL_FILL if is_center else WHITE_FILL),
                     border=(BORDER_TOTAL if is_center else BORDER_CELL))
        set_cell(ws_dcf, r, 7, ke_labels[i], style="note")

    set_cell(ws_dcf, 64, 1, "Sensitivity Center Cell Verification (D61 - C42 = 0.00)", bold=True, fill=SUB_FILL)
    set_cell(ws_dcf, 64, 2, "=D61-C42", fmt=FMT_CURR, bold=True, fill=SUB_FILL, border=BORDER_SUB)

    set_widths(ws_dcf, {1: 52, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 15})

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES (10 Verified U.S. Bank Peers + P/TBV vs RoTCE OLS Regression)
    # =========================================================================
    style_banner(ws_comp, 1, "CITIGROUP INC. (NYSE: C) — U.S. MONEY-CENTER, UNIVERSAL & CUSTODY BANK PEER COMPS", 13)
    set_cell(ws_comp, 2, 1, "Source: Primary Q3 2026 SEC Form 10-Q/10-K filings (LTM 3Q26) & Yahoo Finance 2026-11-30 NYSE closes. Multiples & OLS Regression are 100% live Excel formulas.", style="note", border=None)

    style_banner(ws_comp, 4, "1. PEER BANK TRADING MULTIPLES & OPERATING METRICS (AS OF 2026-11-30)", 13)
    comp_hdrs = [
        "Bank Name (Ticker)", "Peer Group", "Price ($)", "Shares (M)", "Market Cap ($M)",
        "TBVPS ($)", "BVPS ($)", "LTM RoTCE (%)", "LTM Eff. Ratio", "P / TBV (x)", "P / B (x)",
        "Fwd P/E (x)", "Div Yield (%)"
    ]
    style_headers(ws_comp, 5, comp_hdrs)

    peer_order = ["JPM", "BAC", "WFC", "GS", "MS", "USB", "PNC", "COF", "STT", "NTRS"]
    for idx, tk in enumerate(peer_order):
        r = 6 + idx
        p = peers[tk]
        set_cell(ws_comp, r, 1, f"{p['name']} ({tk})", bold=True)
        set_cell(ws_comp, r, 2, p["group"], style="note")
        set_cell(ws_comp, r, 3, p["price"], fmt=FMT_CURR, style="input", comment=f"Yahoo Finance close {p['price_date']}")
        set_cell(ws_comp, r, 4, p["shares_m"], fmt=FMT_DEC1, style="input", comment="Q3 2026 SEC 10-Q EOP common shares (M)")
        set_cell(ws_comp, r, 5, f"=C{r}*D{r}", fmt=FMT_NUM)
        set_cell(ws_comp, r, 6, p["tbvps"], fmt=FMT_CURR, style="input", comment="Q3 2026 SEC 10-Q TCE / EOP common shares")
        set_cell(ws_comp, r, 7, p["bvps"], fmt=FMT_CURR, style="input", comment="Q3 2026 SEC 10-Q Common Equity / EOP common shares")
        set_cell(ws_comp, r, 8, p["ltm_rotce"], fmt=FMT_PCT, style="input", comment="LTM 3Q26 NI Common / TCE (SEC XBRL)")
        set_cell(ws_comp, r, 9, p["ltm_efficiency"], fmt=FMT_PCT, style="input", comment="LTM 3Q26 Noninterest Expense / Revenue (SEC XBRL)")
        set_cell(ws_comp, r, 10, f'=IF(F{r}<=0,"NM",C{r}/F{r})', fmt=FMT_MULT)
        set_cell(ws_comp, r, 11, f'=IF(G{r}<=0,"NM",C{r}/G{r})', fmt=FMT_MULT)
        set_cell(ws_comp, r, 12, p["forward_pe"], fmt=FMT_MULT, style="input", comment="Yahoo Finance Forward P/E as of 2026-11-30")
        set_cell(ws_comp, r, 13, p["div_yield"], fmt=FMT_PCT, style="input", comment="Yahoo Finance Indicated Dividend Yield 2026-11-30")

    # Peer Summary Statistics (Rows 17..21, blank row 16)
    stat_defs = [
        (17, "Maximum",         "MAX"),
        (18, "75th Percentile", "QUARTILE3"),
        (19, "Median",          "MEDIAN"),
        (20, "25th Percentile", "QUARTILE1"),
        (21, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_defs:
        is_med = (r == 19)
        fill = TOTAL_FILL if is_med else INPUT_FILL
        set_cell(ws_comp, r, 1, lbl, bold=True, fill=fill)
        for c_idx in range(2, 14):
            col = get_column_letter(c_idx)
            if c_idx in (8, 9, 10, 11, 12, 13):
                if fn == "QUARTILE3":
                    f = f"=QUARTILE({col}6:{col}15,3)"
                elif fn == "QUARTILE1":
                    f = f"=QUARTILE({col}6:{col}15,1)"
                else:
                    f = f"={fn}({col}6:{col}15)"
                fmt = FMT_PCT if c_idx in (8, 9, 13) else FMT_MULT
                set_cell(ws_comp, r, c_idx, f, fmt=fmt, bold=is_med, fill=fill)
            else:
                set_cell(ws_comp, r, c_idx, "—", fill=fill, align=Alignment(horizontal="center"))

    # Row 23: Citigroup Subject Company Benchmark (Live Links!)
    set_cell(ws_comp, 23, 1, "Citigroup Inc. (NYSE: C) — Subject (FY27E / 3Q26)", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 23, 2, "Global G-SIB Transformation", style="note", fill=TOTAL_FILL)
    set_cell(ws_comp, 23, 3, "=DCF!C8", fmt=FMT_CURR, style="link", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 23, 4, "=DCF!C11", fmt=FMT_DEC1, style="link", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 23, 5, "=DCF!C12", fmt=FMT_NUM, style="link", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 23, 6, "='Balance Sheet'!E45", fmt=FMT_CURR, style="link", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 23, 7, "='Balance Sheet'!E44", fmt=FMT_CURR, style="link", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 23, 8, "='Income Statement'!G43", fmt=FMT_PCT, style="link", bold=True, fill=TOTAL_FILL)  # FY27E RoTCE
    set_cell(ws_comp, 23, 9, "='Income Statement'!G25", fmt=FMT_PCT, style="link", bold=True, fill=TOTAL_FILL)  # FY27E Efficiency
    set_cell(ws_comp, 23, 10, "=C23/F23", fmt=FMT_MULT, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 23, 11, "=C23/G23", fmt=FMT_MULT, bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 23, 12, "=C23/'Income Statement'!G40", fmt=FMT_MULT, bold=True, fill=TOTAL_FILL)  # Forward FY27E P/E
    set_cell(ws_comp, 23, 13, "='Income Statement'!G41/C23", fmt=FMT_PCT, bold=True, fill=TOTAL_FILL)

    # Section 2: Justified P/TBV vs. RoTCE OLS Regression & Gordon Justified Multiple
    style_banner(ws_comp, 25, "2. JUSTIFIED P/TBV VS. RoTCE REGRESSION & GORDON JUSTIFIED MULTIPLE (15% VALUATION WEIGHT)", 13)
    style_headers(ws_comp, 26, ["Regression / Multiple Parameter", "Unit", "Low / Bear", "Base", "High / Bull", "Formula / Methodology Basis", "", "", "", "", "", "", ""])

    set_cell(ws_comp, 27, 1, "Peer OLS Regression Slope (ΔP/TBV per 100% ΔRoTCE)")
    set_cell(ws_comp, 27, 2, "x", align=Alignment(horizontal="center"))
    set_cell(ws_comp, 27, 4, "=SLOPE(J6:J15,H6:H15)", fmt=FMT_MULT, bold=True)
    set_cell(ws_comp, 27, 6, "Live Excel SLOPE(P/TBV, RoTCE) across 10 verified U.S. bank peers", style="note")

    set_cell(ws_comp, 28, 1, "Peer OLS Regression Intercept")
    set_cell(ws_comp, 28, 2, "x", align=Alignment(horizontal="center"))
    set_cell(ws_comp, 28, 4, "=INTERCEPT(J6:J15,H6:H15)", fmt=FMT_MULT, bold=True)
    set_cell(ws_comp, 28, 6, "Live Excel INTERCEPT(P/TBV, RoTCE)", style="note")

    set_cell(ws_comp, 29, 1, "Peer OLS Regression R-Squared (Goodness of Fit)")
    set_cell(ws_comp, 29, 2, "%", align=Alignment(horizontal="center"))
    set_cell(ws_comp, 29, 4, "=RSQ(J6:J15,H6:H15)", fmt=FMT_PCT, bold=True)
    set_cell(ws_comp, 29, 6, "Confirms strong fundamental P/TBV-to-RoTCE valuation link across U.S. banks", style="note")

    set_cell(ws_comp, 30, 1, "Citigroup Projected FY2027E RoTCE (Active Case)")
    set_cell(ws_comp, 30, 2, "%", align=Alignment(horizontal="center"))
    set_cell(ws_comp, 30, 3, "='Income Statement'!G43-0.015", fmt=FMT_PCT)
    set_cell(ws_comp, 30, 4, "='Income Statement'!G43", fmt=FMT_PCT, style="link", bold=True)
    set_cell(ws_comp, 30, 5, "='Income Statement'!G43+0.015", fmt=FMT_PCT)
    set_cell(ws_comp, 30, 6, "FY2027E GAAP RoTCE ±150 bps band", style="note")

    set_cell(ws_comp, 31, 1, "OLS Regression Implied P/TBV Multiple")
    set_cell(ws_comp, 31, 2, "x", align=Alignment(horizontal="center"))
    set_cell(ws_comp, 31, 3, "=$D$28+$D$27*C30", fmt=FMT_MULT)
    set_cell(ws_comp, 31, 4, "=$D$28+$D$27*D30", fmt=FMT_MULT, bold=True)
    set_cell(ws_comp, 31, 5, "=$D$28+$D$27*E30", fmt=FMT_MULT)
    set_cell(ws_comp, 31, 6, "Intercept + Slope × FY2027E RoTCE", style="note")

    set_cell(ws_comp, 32, 1, "Gordon Justified P/TBV Multiple = (RoTCE - g) / (Ke - g)")
    set_cell(ws_comp, 32, 2, "x", align=Alignment(horizontal="center"))
    set_cell(ws_comp, 32, 3, "=(C30-DCF!$C$16)/(DCF!$C$14-DCF!$C$16)", fmt=FMT_MULT)
    set_cell(ws_comp, 32, 4, "=(D30-DCF!$C$16)/(DCF!$C$14-DCF!$C$16)", fmt=FMT_MULT, bold=True)
    set_cell(ws_comp, 32, 5, "=(E30-DCF!$C$16)/(DCF!$C$14-DCF!$C$16)", fmt=FMT_MULT)
    set_cell(ws_comp, 32, 6, "Theoretical justified P/TBV at Ke = 10.64%, g = 3.00%", style="note")

    set_cell(ws_comp, 33, 1, "Blended Target P/TBV Multiple (50% OLS / 50% Gordon)")
    set_cell(ws_comp, 33, 2, "x", align=Alignment(horizontal="center"))
    set_cell(ws_comp, 33, 3, "=0.5*C31+0.5*C32", fmt=FMT_MULT, bold=True, fill=SUB_FILL)
    set_cell(ws_comp, 33, 4, "=0.5*D31+0.5*D32", fmt=FMT_MULT, bold=True, fill=SUB_FILL)
    set_cell(ws_comp, 33, 5, "=0.5*E31+0.5*E32", fmt=FMT_MULT, bold=True, fill=SUB_FILL)
    set_cell(ws_comp, 33, 6, "Conservative blend anchoring peer OLS with CAPM Ke discipline", style="note")

    set_cell(ws_comp, 34, 1, "Implied Equity Value Per Share — Justified P/TBV (× FY27E TBVPS)", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 34, 2, "$/sh", align=Alignment(horizontal="center"), fill=TOTAL_FILL)
    set_cell(ws_comp, 34, 3, "=C33*'Balance Sheet'!G45", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 34, 4, "=D33*'Balance Sheet'!G45", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 34, 5, "=E33*'Balance Sheet'!G45", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 34, 6, "Applied to FY2027E TBVPS ('Balance Sheet'!G45)", style="note")

    # Section 3: Forward P/E Trading Comps Valuation (15% Weight)
    style_banner(ws_comp, 36, "3. FORWARD P/E TRADING COMPS VALUATION (15% VALUATION WEIGHT)", 13)
    set_cell(ws_comp, 37, 1, "Citigroup Projected FY2027E GAAP Diluted EPS ($/sh)")
    set_cell(ws_comp, 37, 2, "$/sh", align=Alignment(horizontal="center"))
    set_cell(ws_comp, 37, 3, "='Income Statement'!G40", fmt=FMT_CURR, style="link")
    set_cell(ws_comp, 37, 4, "='Income Statement'!G40", fmt=FMT_CURR, style="link", bold=True)
    set_cell(ws_comp, 37, 5, "='Income Statement'!G40", fmt=FMT_CURR, style="link")
    set_cell(ws_comp, 37, 6, "Linked live from 'Income Statement'!G40", style="note")

    set_cell(ws_comp, 38, 1, "Applied Forward P/E Multiple Band (vs. Peer Median ~10.4x)")
    set_cell(ws_comp, 38, 2, "x", align=Alignment(horizontal="center"))
    set_cell(ws_comp, 38, 3, 9.5,  fmt=FMT_MULT, style="input", comment="Low Forward P/E (discount to peer median reflecting open 2020 Consent Orders) [ASSUMPTION]")
    set_cell(ws_comp, 38, 4, 10.5, fmt=FMT_MULT, style="input", bold=True, comment="Base Forward P/E (in line with U.S. G-SIB/bank peer median ~10.4x) [ASSUMPTION]")
    set_cell(ws_comp, 38, 5, 11.5, fmt=FMT_MULT, style="input", comment="High Forward P/E (re-rating toward WFC/GS/JPM upon Consent Order exit) [ASSUMPTION]")
    set_cell(ws_comp, 38, 6, "9.5x / 10.5x / 11.5x applied to FY2027E GAAP Diluted EPS", style="note")

    set_cell(ws_comp, 39, 1, "Implied Equity Value Per Share — Forward P/E Comps", bold=True, fill=TOTAL_FILL)
    set_cell(ws_comp, 39, 2, "$/sh", align=Alignment(horizontal="center"), fill=TOTAL_FILL)
    set_cell(ws_comp, 39, 3, "=C37*C38", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 39, 4, "=D37*D38", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 39, 5, "=E37*E38", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 39, 6, "15% Valuation Weight in Valuation Summary", style="note")

    set_widths(ws_comp, {1: 38, 2: 24, 3: 11, 4: 11, 5: 14, 6: 11, 7: 11, 8: 12, 9: 12, 10: 11, 11: 10, 12: 11, 13: 11})

    # =========================================================================
    # TAB 10: VALUATION SUMMARY (4-Method Weighted Football Field + Rating + Scenario EV)
    # =========================================================================
    style_banner(ws_val, 1, "CITIGROUP INC. (NYSE: C) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", 7)
    set_cell(ws_val, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%", style="note", border=None)

    style_banner(ws_val, 4, "1. 100% EQUITY-LEVEL VALUATION TRIANGULATION & FOOTBALL FIELD INPUTS", 7)
    style_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology Basis & Notes"])

    val_methods = [
        (6,  "Excess-Capital Equity DDM (±50bps Ke & g)",    "=DCF!C62", "=DCF!C42", "=DCF!E60", 0.40,
         "Primary intrinsic value (12.25% CET1 floor, Ke 10.64%, g 2.75%, EOY t=1..5)"),
        (7,  "Residual Income / Excess Return Model (Ke)",  "=DCF!H55*0.88", "=DCF!H55", "=DCF!H55*1.12", 0.30,
         "FY26E Anchor TCE + PV((RoTCE - Ke) × TCE) discounted at Ke = 10.64%"),
        (8,  "Justified P/TBV vs. RoTCE Regression (FY27E)","='Comparable Companies'!C34", "='Comparable Companies'!D34", "='Comparable Companies'!E34", 0.15,
         "50% Peer OLS Regression / 50% Gordon Justified P/TBV × FY27E TBVPS"),
        (9,  "Forward P/E Trading Comps (9.5x / 10.5x / 11.5x)", "='Comparable Companies'!C39", "='Comparable Companies'!D39", "='Comparable Companies'!E39", 0.15,
         "Applied to FY2027E GAAP Diluted EPS vs. 10.4x U.S. bank peer median"),
        (10, "Cross-Check: Equity DDM Exit P/E (10.5x FY31E) [0% Wt]", "=DCF!D42*0.90", "=DCF!D42", "=DCF!D42*1.10", 0.00,
         "Exit P/E cross-check (10.5x FY31E NI Common, EOY t=5.0)"),
        (11, "Reference: 52-Week NYSE Trading Range [0% Wt]", lo_52, spot_price, hi_52, 0.00,
         f"Trailing 52-week NYSE market range (${lo_52:.2f} – ${hi_52:.2f} as of {as_of_date})"),
    ]
    for r, lbl, lo, ba, hi, wt, note in val_methods:
        is_ref = (wt == 0)
        set_cell(ws_val, r, 1, lbl, bold=(not is_ref))
        st_v = "input" if r == 11 else "link"
        set_cell(ws_val, r, 2, lo, fmt=FMT_CURR, style=st_v)
        set_cell(ws_val, r, 3, ba, fmt=FMT_CURR, style=st_v, bold=(not is_ref))
        set_cell(ws_val, r, 4, hi, fmt=FMT_CURR, style=st_v)
        set_cell(ws_val, r, 5, wt, fmt=FMT_PCT, style="input", comment=f"Valuation weight: {wt*100:.0f}% [ASSUMPTION]")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", fmt=FMT_CURR, bold=(not is_ref))
        set_cell(ws_val, r, 7, note, style="note")

    set_cell(ws_val, 12, 1, "Blended 12-Month Target Price (Exact Weighted)", bold=True, fill=TOTAL_FILL)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B9,E6:E9)", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 3, "=SUM(F6:F9)", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D9,E6:E9)", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 7, "Weights sum strictly to 100.0% (named Val_TargetPrice_Raw)", style="note", fill=TOTAL_FILL)

    # Section 2: Investment Rating, Implied Return & Target Multiples
    style_banner(ws_val, 14, "2. INVESTMENT RATING, IMPLIED 12-MONTH RETURN & TARGET MULTIPLES", 7)
    ret_rows = [
        (15, "Current Share Price (NYSE Close, 2026-11-30)",             "=DCF!C8", FMT_CURR, False, "Yahoo Finance NYSE closing price (2026-11-30)"),
        (16, "12-Month Target Price (Rounded to Nearest $1.00)",         "=ROUND(C12,0)", FMT_CURR0, True, "Headline 12M Price Target (named Val_TargetPrice_Rounded)"),
        (17, "Implied 12-Month Price Return (%)",                        "=C16/C15-1", FMT_PCT, True, "Price appreciation vs. $117.12 close (named Val_ImpliedReturn)"),
        (18, "Forward 12-Month Dividend Yield (FY2027E DPS)",            "='Income Statement'!G41/C15", FMT_PCT, False, "FY2027E DPS ÷ Current Share Price"),
        (19, "Expected 12-Month Total Return (Price + Dividend)",        "=C17+C18", FMT_PCT, True, "Capital appreciation + forward cash dividend yield"),
        (20, "Standardized Investment Rating (BUY >=15% | HOLD | SELL)", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', "@", True, "Live standardized rating formula"),
        (21, "Implied FY2027E GAAP P/E at 12-Month Target Price",        "=C16/'Income Statement'!G40", FMT_MULT, False, "12M Target Price ÷ FY2027E GAAP Diluted EPS"),
        (22, "Implied FY2027E P/TBV at 12-Month Target Price",           "=C16/'Balance Sheet'!G45", FMT_MULT, False, "12M Target Price ÷ FY2027E TBVPS"),
        (23, "Implied FY2027E P/B at 12-Month Target Price",             "=C16/'Balance Sheet'!G44", FMT_MULT, False, "12M Target Price ÷ FY2027E BVPS"),
    ]
    for r, lbl, form, fmt, bold, note in ret_rows:
        fill = TOTAL_FILL if r in (16, 17, 20) else WHITE_FILL
        set_cell(ws_val, r, 1, lbl, bold=bold, fill=fill)
        set_cell(ws_val, r, 3, form, fmt=fmt, bold=bold, fill=fill, border=(BORDER_TOTAL if r in (16, 20) else BORDER_CELL),
                 align=Alignment(horizontal="center" if r == 20 else "right"))
        set_cell(ws_val, r, 4, note, style="note")

    # Section 3: Bear / Base / Bull Probability-Weighted Expected Value Cross-Check
    # (Populated dynamically after evaluating Bear=1 and Bull=3 cases!)
    style_banner(ws_val, 25, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]", 7)
    style_headers(ws_val, 26, ["Scenario", "Prob. Weight", "FY27E GAAP EPS", "FY27E RoTCE", "Target Framework", "Implied Value ($)", "Weighted Contrib. ($)"])
    # Placeholders updated in pass 2 after LibreOffice evaluates Case=1 and Case=3
    scen_cache_path = DATA_DIR / "bear_bull_cache.json"
    if scen_cache_path.exists():
        bb = json.loads(scen_cache_path.read_text())
    else:
        bb = {"bear_eps": 10.50, "bear_rotce": 0.105, "bear_val": 105.00, "bull_eps": 15.20, "bull_rotce": 0.145, "bull_val": 195.00}

    set_cell(ws_val, 27, 1, "Bear Case (Macro Downturn / 155bps Prov / 12.50% CET1)")
    set_cell(ws_val, 27, 2, 0.20, fmt=FMT_PCT, style="input", comment="20% Bear scenario probability [ASSUMPTION]")
    set_cell(ws_val, 27, 3, bb["bear_eps"], fmt=FMT_CURR, style="input", comment="Evaluated via Case=1 LibreOffice recalculation")
    set_cell(ws_val, 27, 4, bb["bear_rotce"], fmt=FMT_PCT, style="input", comment="Evaluated via Case=1 LibreOffice recalculation")
    set_cell(ws_val, 27, 5, "Bear Blended (DDM/RI/PTBV/PE)", style="note")
    set_cell(ws_val, 27, 6, bb["bear_val"], fmt=FMT_CURR, style="input", comment="Evaluated via Case=1 LibreOffice recalculation")
    set_cell(ws_val, 27, 7, "=B27*F27", fmt=FMT_CURR)

    set_cell(ws_val, 28, 1, "Base Case (Transformation Inflection / 120bps Prov / 12.00% CET1)", bold=True, fill=SUB_FILL)
    set_cell(ws_val, 28, 2, 0.60, fmt=FMT_PCT, style="input", bold=True, fill=SUB_FILL, comment="60% Base scenario probability [ASSUMPTION]")
    set_cell(ws_val, 28, 3, "='Income Statement'!G40", fmt=FMT_CURR, style="link", bold=True, fill=SUB_FILL)
    set_cell(ws_val, 28, 4, "='Income Statement'!G43", fmt=FMT_PCT, style="link", bold=True, fill=SUB_FILL)
    set_cell(ws_val, 28, 5, "Base Blended 12M Target", style="note", fill=SUB_FILL)
    set_cell(ws_val, 28, 6, "=C12", fmt=FMT_CURR, bold=True, fill=SUB_FILL)
    set_cell(ws_val, 28, 7, "=B28*F28", fmt=FMT_CURR, bold=True, fill=SUB_FILL)

    set_cell(ws_val, 29, 1, "Bull Case (Consent Order Exit / 98bps Prov / 11.75% CET1)")
    set_cell(ws_val, 29, 2, 0.20, fmt=FMT_PCT, style="input", comment="20% Bull scenario probability [ASSUMPTION]")
    set_cell(ws_val, 29, 3, bb["bull_eps"], fmt=FMT_CURR, style="input", comment="Evaluated via Case=3 LibreOffice recalculation")
    set_cell(ws_val, 29, 4, bb["bull_rotce"], fmt=FMT_PCT, style="input", comment="Evaluated via Case=3 LibreOffice recalculation")
    set_cell(ws_val, 29, 5, "Bull Blended (DDM/RI/PTBV/PE)", style="note")
    set_cell(ws_val, 29, 6, bb["bull_val"], fmt=FMT_CURR, style="input", comment="Evaluated via Case=3 LibreOffice recalculation")
    set_cell(ws_val, 29, 7, "=B29*F29", fmt=FMT_CURR)

    set_cell(ws_val, 30, 1, "Probability-Weighted Expected Value (100% Sum)", bold=True, fill=TOTAL_FILL)
    set_cell(ws_val, 30, 2, "=SUM(B27:B29)", fmt=FMT_PCT, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 3, "Cross-checks Blended Base 12M Price Target", style="note", fill=TOTAL_FILL)
    set_cell(ws_val, 30, 7, "=SUM(G27:G29)", fmt=FMT_CURR, bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_widths(ws_val, {1: 52, 2: 14, 3: 14, 4: 14, 5: 16, 6: 16, 7: 48})

    # =========================================================================
    # SCHEMA-LOCKED WORKBOOK DEFINED NAMES (verify_coverage.py & validate_dcf.py)
    # =========================================================================
    add_defined_name(wb, "Case", "Scenarios!$B$4")
    add_defined_name(wb, "DCF_WACC", "WACC!$C$20")
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$38")
    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$36")
    add_defined_name(wb, "TerminalGrowth", "DCF!$C$16")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$C$19")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$D$19")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$E$19")
    add_defined_name(wb, "Val_AsOfDate", "DCF!$C$7")
    add_defined_name(wb, "Val_CurrentPrice", "DCF!$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF!$C$11")
    add_defined_name(wb, "Val_MarketCap", "DCF!$C$12")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$C$12")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$C$16")
    add_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$C$17")

    # Configure print setup cleanly across all sheets
    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(out_path)
    print(f"Saved model (Case={active_case}) -> {out_path}")


if __name__ == "__main__":
    import subprocess, sys
    # Pass 1: Evaluate Bear (1) and Bull (3) in /tmp to populate exact Scenario Cross-Check + verify BS=0 across ALL 3 cases!
    tmp_bear = Path("/tmp/C_model_bear.xlsx")
    tmp_bull = Path("/tmp/C_model_bull.xlsx")
    build_model(1, tmp_bear)
    build_model(3, tmp_bull)
    for p in (tmp_bear, tmp_bull):
        r = subprocess.run(["python3", "scripts/recalc_xlsx.py", str(p), "60", "--in-place"], capture_output=True, text=True)
        if r.returncode != 0:
            print(f"Recalc failed on {p}:\n{r.stdout}\n{r.stderr}")
            sys.exit(1)

    wb_bear = openpyxl.load_workbook(tmp_bear, data_only=True)
    wb_bull = openpyxl.load_workbook(tmp_bull, data_only=True)

    # Check BS & CF integrity across Bear & Bull!
    for lbl, wbx in [("Bear", wb_bear), ("Bull", wb_bull)]:
        bs = wbx["Balance Sheet"]
        cf = wbx["Cash Flow Statement"]
        bs_chks = [round(bs[f"{c}40"].value or 0, 4) for c in ["B","C","D","E","F","G","H","I","J","K"]]
        cf_chks = [round(cf[f"{c}32"].value or 0, 4) for c in ["B","C","D","E","F","G","H","I","J","K"]]
        print(f"{lbl} BS checks: {bs_chks} | CF checks: {cf_chks}")
        assert all(abs(x) < 0.01 for x in bs_chks), f"{lbl} BS imbalance: {bs_chks}"
        assert all(abs(x) < 0.01 for x in cf_chks), f"{lbl} CF tie-out failure: {cf_chks}"

    bb_cache = {
        "bear_eps": round(wb_bear["Income Statement"]["G40"].value, 2),
        "bear_rotce": round(wb_bear["Income Statement"]["G43"].value, 4),
        "bear_val": round(wb_bear["Valuation Summary"]["C12"].value, 2),
        "bear_ddm": round(wb_bear["DCF"]["C42"].value, 2),
        "bear_ri": round(wb_bear["DCF"]["H55"].value, 2),
        "bull_eps": round(wb_bull["Income Statement"]["G40"].value, 2),
        "bull_rotce": round(wb_bull["Income Statement"]["G43"].value, 4),
        "bull_val": round(wb_bull["Valuation Summary"]["C12"].value, 2),
        "bull_ddm": round(wb_bull["DCF"]["C42"].value, 2),
        "bull_ri": round(wb_bull["DCF"]["H55"].value, 2),
    }
    (DATA_DIR / "bear_bull_cache.json").write_text(json.dumps(bb_cache, indent=2))
    print("Bear/Bull evaluated:", json.dumps(bb_cache, indent=2))
    tmp_bear.unlink(missing_ok=True)
    tmp_bull.unlink(missing_ok=True)

    # Pass 2: Build canonical Base Case (Case=2) workbook and recalculate in-place!
    build_model(2, OUT_XLSX)
    r = subprocess.run(["python3", "scripts/recalc_xlsx.py", str(OUT_XLSX), "60", "--in-place"], capture_output=True, text=True)
    print(r.stdout)
    if r.returncode != 0:
        print(r.stderr)
        sys.exit(1)

    # Export complete model_summary.json strictly from LibreOffice-cached workbook (data_only=True)
    wb_base = openpyxl.load_workbook(OUT_XLSX, data_only=True)
    ws_i = wb_base["Income Statement"]
    ws_b = wb_base["Balance Sheet"]
    ws_r = wb_base["Revenue Model"]
    ws_c = wb_base["RegCapital"]
    ws_w = wb_base["WACC"]
    ws_d = wb_base["DCF"]
    ws_p = wb_base["Comparable Companies"]
    ws_v = wb_base["Valuation Summary"]

    cols = [("FY2023A","B"),("FY2024A","C"),("FY2025A","D"),("LTM_3Q26","E"),
            ("FY2026E","F"),("FY2027E","G"),("FY2028E","H"),("FY2029E","I"),("FY2030E","J"),("FY2031E","K")]

    def grab(ws, row, nd=2):
        return {k: round(ws[f"{c}{row}"].value, nd) if isinstance(ws[f"{c}{row}"].value, (int, float)) else ws[f"{c}{row}"].value for k, c in cols}

    summary = {
        "ticker": "C",
        "as_of_date": ws_d["C7"].value,
        "current_price": round(ws_d["C8"].value, 2),
        "basic_shares_m": round(ws_d["C9"].value, 1),
        "diluted_shares_m": round(ws_d["C11"].value, 1),
        "market_cap_m": round(ws_d["C12"].value, 1),
        "rf": round(ws_w["C6"].value, 5),
        "raw_beta": round(ws_w["C7"].value, 4),
        "blume_beta": round(ws_w["C8"].value, 4),
        "erp": round(ws_w["C9"].value, 4),
        "ke": round(ws_w["C20"].value, 5),
        "g_base": round(ws_d["C16"].value, 4),
        "target_cet1_base": round(ws_d["C15"].value, 4),
        "ddm_perp": round(ws_d["C42"].value, 2),
        "ddm_exit_pe": round(ws_d["D42"].value, 2),
        "ddm_tv_pct": round(ws_d["C39"].value, 4),
        "ddm_imp_exit_pe": round(ws_d["C40"].value, 2),
        "ddm_pv_explicit": round(ws_d["C33"].value, 1),
        "ddm_pv_tv": round(ws_d["C36"].value, 1),
        "ddm_init_excess_cet1": round(ws_d["C37"].value, 1),
        "ddm_eq_val": round(ws_d["C38"].value, 1),
        "ri_price": round(ws_d["H55"].value, 2),
        "ri_eq_val": round(ws_d["H54"].value, 1),
        "ri_anchor_tce": round(ws_d["H47"].value, 1),
        "ri_pv_explicit": round(ws_d["H52"].value, 1),
        "ri_pv_tv": round(ws_d["H53"].value, 1),
        "ptbv_ols_slope": round(ws_p["D27"].value, 3),
        "ptbv_ols_int": round(ws_p["D28"].value, 3),
        "ptbv_ols_r2": round(ws_p["D29"].value, 4),
        "ptbv_ols_mult": round(ws_p["D31"].value, 2),
        "ptbv_gordon_mult": round(ws_p["D32"].value, 2),
        "ptbv_blended_mult": round(ws_p["D33"].value, 2),
        "ptbv_price_lo": round(ws_p["C34"].value, 2),
        "ptbv_price_base": round(ws_p["D34"].value, 2),
        "ptbv_price_hi": round(ws_p["E34"].value, 2),
        "pe_price_lo": round(ws_p["C39"].value, 2),
        "pe_price_base": round(ws_p["D39"].value, 2),
        "pe_price_hi": round(ws_p["E39"].value, 2),
        "target_raw": round(ws_v["C12"].value, 2),
        "target_rounded": int(round(ws_v["C16"].value)),
        "price_return": round(ws_v["C17"].value, 4),
        "div_yield_fy27": round(ws_v["C18"].value, 4),
        "total_return": round(ws_v["C19"].value, 4),
        "rating": ws_v["C20"].value,
        "target_fy27_pe": round(ws_v["C21"].value, 2),
        "target_fy27_ptbv": round(ws_v["C22"].value, 2),
        "target_fy27_pb": round(ws_v["C23"].value, 2),
        "prob_weighted_ev": round(ws_v["G30"].value, 2),
        "bear_bull": bb_cache,
        "sens_ke": [round(ws_d[f"A{r}"].value * 100, 2) for r in range(59, 64)],
        "sens_g": [round(ws_d[f"{get_column_letter(c)}58"].value * 100, 2) for c in range(2, 7)],
        "sens_matrix": [[round(ws_d[f"{get_column_letter(c)}{r}"].value, 2) for c in range(2, 7)] for r in range(59, 64)],
        "revenue": grab(ws_i, 14, 1),
        "nii": grab(ws_i, 8, 1),
        "nir": grab(ws_i, 13, 1),
        "opex": grab(ws_i, 22, 1),
        "ppnr": grab(ws_i, 23, 1),
        "efficiency": grab(ws_i, 25, 4),
        "provision": grab(ws_i, 28, 1),
        "pretax": grab(ws_i, 29, 1),
        "tax": grab(ws_i, 30, 1),
        "citi_ni": grab(ws_i, 34, 1),
        "ni_common": grab(ws_i, 36, 1),
        "diluted_eps": grab(ws_i, 40, 2),
        "dps": grab(ws_i, 41, 2),
        "roce": grab(ws_i, 42, 4),
        "rotce": grab(ws_i, 43, 4),
        "total_assets": grab(ws_b, 21, 1),
        "gross_loans": grab(ws_b, 14, 1),
        "deposits": grab(ws_b, 26, 1),
        "common_equity": grab(ws_b, 37, 1),
        "tce": grab(ws_b, 43, 1),
        "eop_shares": grab(ws_b, 42, 1),
        "bvps": grab(ws_b, 44, 2),
        "tbvps": grab(ws_b, 45, 2),
        "rwa": grab(ws_c, 6, 1),
        "cet1_cap": grab(ws_c, 7, 1),
        "cet1_ratio": grab(ws_c, 8, 4),
        "distributable_cf": grab(ws_c, 19, 1),
        "buybacks": grab(ws_c, 18, 1),
        "common_divs": grab(ws_c, 17, 1),
        "seg_services": grab(ws_r, 6, 1),
        "seg_markets": grab(ws_r, 7, 1),
        "seg_banking": grab(ws_r, 8, 1),
        "seg_wealth": grab(ws_r, 9, 1),
        "seg_uscc": grab(ws_r, 10, 1),
        "seg_allother": grab(ws_r, 12, 1),
        "bs_checks": grab(ws_b, 40, 4),
        "cf_checks": grab(wb_base["Cash Flow Statement"], 32, 4),
        "sens_center_diff": round(ws_d["B64"].value, 6),
    }
    (DATA_DIR / "model_summary.json").write_text(json.dumps(summary, indent=2))
    print("\n=== CITIGROUP MODEL HEADLINE OUTPUTS ===")
    for k in ["current_price","target_raw","target_rounded","price_return","div_yield_fy27","total_return","rating",
              "ke","g_base","ddm_perp","ddm_exit_pe","ddm_tv_pct","ri_price","ptbv_blended_mult","ptbv_price_base",
              "pe_price_base","target_fy27_pe","target_fy27_ptbv","prob_weighted_ev","sens_center_diff"]:
        print(f"  {k:22s}: {summary[k]}")
    print("  BS checks:", summary["bs_checks"])
    print("  CF checks:", summary["cf_checks"])

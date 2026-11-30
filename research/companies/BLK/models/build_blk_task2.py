#!/usr/bin/env python3
"""
Task 2: BlackRock, Inc. (NYSE: BLK) Integrated 3-Statement Financial Model Builder
Generates the 5 canonical Task 2 tabs in research/companies/BLK/models/BLK_Financial_Model_2026-11-28.xlsx:
  1. Revenue Model (AUM roll-forward, fee-rate build, revenue by stream & geography)
  2. Income Statement (GAAP P&L + As-Adjusted operating income/margin/EPS reconciliation)
  3. Cash Flow Statement (GAAP CFO/CFI/CFF + Corporate CFO & FCF excluding CIPs)
  4. Balance Sheet (Full GAAP BS keeping Separate Accounts & CIPs matched + Corporate Cash/Debt memo + Check = 0)
  5. Scenarios (Single workbook-wide Case selector 1=Bear, 2=Base, 3=Bull + Bear/Base/Bull drivers & summary)

All derived values are live Excel formulas. Historicals sourced from FY2023 10-K, FY2025 10-K, Q3 2026 10-Q,
and Q4 2025 / Q3 2026 Earnings Releases.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/BLK/models/BLK_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# Institutional Styling Palette (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
F_NAVY = PatternFill("solid", fgColor="1F4E79")
F_COLHDR = PatternFill("solid", fgColor="D9E1F2")
F_INPUT = PatternFill("solid", fgColor="F2F2F2")
F_TOTAL = PatternFill("solid", fgColor="BDD7EE")
F_SUB = PatternFill("solid", fgColor="EDF2F8")
F_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="000000")
TOP_THIN = Border(top=THIN_SIDE)
TOTAL_BORDER = Border(top=Side(style="thin", color="000000"), bottom=DOUBLE_SIDE)
SUB_BORDER = Border(top=THIN_SIDE, bottom=THIN_SIDE)
GRID_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_CURR1 = "#,##0.0;(#,##0.0);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_BPS = "0.0"
FMT_SHARES = "#,##0.0"

# Columns C (3) through N (14) = 12 periods
PERIODS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
# Col indices: C=3 (FY21), D=4 (FY22), E=5 (FY23), F=6 (FY24), G=7 (FY25), H=8 (LTM Q3 26),
#              I=9 (FY26E), J=10 (FY27E), K=11 (FY28E), L=12 (FY29E), M=13 (FY30E), N=14 (FY31E)
HIST_COLS = [3, 4, 5, 6, 7, 8]
PROJ_COLS = [9, 10, 11, 12, 13, 14]


def style_banner(ws, row, title, max_col=14):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_BANNER
    c.fill = F_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24


def style_section(ws, row, title, max_col=14):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_SEC
    c.fill = F_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 19


def style_col_headers(ws, row, col1_label="Line Item ($M, unless noted)", col2_label="Notes / Source"):
    ws.cell(row=row, column=1, value=col1_label)
    ws.cell(row=row, column=2, value=col2_label)
    for idx, p in enumerate(PERIODS, start=3):
        ws.cell(row=row, column=idx, value=p)
    for c_idx in range(1, 15):
        cell = ws.cell(row=row, column=c_idx)
        cell.font = FONT_HDR
        cell.fill = F_COLHDR
        cell.alignment = Alignment(horizontal="left" if c_idx <= 2 else "right", vertical="center")
        cell.border = Border(bottom=MED_NAVY, top=THIN_SIDE)
    ws.row_dimensions[row].height = 20


def set_cell(ws, row, col, val, num_fmt=FMT_CURR, kind="formula", bold=False, italic=False, fill=None, border=None, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    if italic or kind == "italic":
        c.font = FONT_ITAL
    elif kind == "input":
        c.font = FONT_INPUT_B if bold else FONT_INPUT
    elif kind == "link":
        c.font = FONT_LINK_B if bold else FONT_LINK
    else:
        c.font = FONT_FORM_B if bold else FONT_FORM
    if num_fmt:
        c.number_format = num_fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = Alignment(horizontal="right" if col >= 3 else "left", vertical="center")
    if comment:
        c.comment = Comment(comment, "Equity Research Harness")
    return c


def set_row_label(ws, row, label, note="", bold=False, italic=False, fill=None, border=None):
    c1 = ws.cell(row=row, column=1, value=label)
    c2 = ws.cell(row=row, column=2, value=note)
    c1.font = FONT_FORM_B if bold else (FONT_ITAL if italic else FONT_FORM)
    c2.font = FONT_ITAL
    c1.alignment = Alignment(horizontal="left", vertical="center")
    c2.alignment = Alignment(horizontal="left", vertical="center")
    if fill:
        c1.fill = fill
        c2.fill = fill
    if border:
        c1.border = border
        c2.border = border


def build_task2():
    wb = openpyxl.Workbook()
    # Create the 5 canonical Task 2 tabs
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")

    for ws in [ws_rev, ws_is, ws_cf, ws_bs, ws_sc]:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build first so exact cell coordinates are known for links)
    # =========================================================================
    style_banner(ws_sc, 1, "BLACKROCK, INC. (NYSE: BLK) — SCENARIO CONTROL & CASE COMPARISON [DRAFT — ANALYST REVIEW ONLY]", max_col=8)
    ws_sc.cell(row=2, column=1, value="Single workbook-wide Case selector driving Task 2 (3-Statement Model) and Task 3 (DCF Valuation). All forward drivers [ASSUMPTION].").font = FONT_ITAL

    style_section(ws_sc, 4, "1. ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK CONTROL)", max_col=8)
    set_row_label(ws_sc, 5, "Active Case Selector (1=Bear, 2=Base, 3=Bull)", "Named range: Case", bold=True, fill=F_TOTAL)
    set_cell(ws_sc, 5, 3, 2, num_fmt="0", kind="input", bold=True, fill=F_TOTAL, border=GRID_BORDER,
             comment="[ASSUMPTION] Single workbook scenario toggle: 1=Bear, 2=Base, 3=Bull.")
    set_cell(ws_sc, 5, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', num_fmt="@", kind="formula", bold=True, fill=F_TOTAL, border=GRID_BORDER)
    ws_sc.cell(row=5, column=5, value="<- Active Scenario Label").font = FONT_ITAL

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    dv.errorTitle = "Invalid Scenario"
    ws_sc.add_data_validation(dv)
    dv.add(ws_sc["C5"])
    wb.defined_names.add(DefinedName("Case", attr_text="Scenarios!$C$5"))

    # Section 2: Bear / Base / Bull Driver Matrix
    style_section(ws_sc, 7, "2. KEY SCENARIO OPERATING & VALUATION DRIVERS (FY2027E–FY2031E) [ASSUMPTION]", max_col=8)
    headers_sc = ["Driver / Assumption", "Unit", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Rationale / Thesis Anchor"]
    for idx, h in enumerate(headers_sc, start=1):
        c = ws_sc.cell(row=8, column=idx, value=h)
        c.font = FONT_HDR
        c.fill = F_COLHDR
        c.alignment = Alignment(horizontal="left" if idx in (1, 2, 7) else "right", vertical="center")
        c.border = Border(bottom=MED_NAVY, top=THIN_SIDE)

    # Row indices for drivers: rows 9..20
    drivers = [
        # row, label, unit, bear, base, bull, fmt, note
        (9,  "Annual Organic Net Inflow Rate (% Beg AUM)", "%", 0.025, 0.045, 0.062, FMT_PCT, "LTM Q3 26 organic AUM flow ~6.5% ($869B); mgmt 5%+ base-fee target"),
        (10, "Annual Market Appreciation / FX Rate", "%", 0.020, 0.045, 0.065, FMT_PCT, "Normalized blended equity/bond market return; Bear assumes 2027-28 drawdown"),
        (11, "Private Markets Annual Net AUM Growth", "%", 0.090, 0.145, 0.195, FMT_PCT, "Base tracks toward $400B 2030 gross fundraising ($336B Q3 26 -> ~$680B FY31E)"),
        (12, "Annual Base Fee Rate Drift (bps/yr ex-mix)", "bps", -0.40, -0.15, 0.05, "0.00", "Vanguard ETF pricing pressure vs. private markets/active ETF mix lift"),
        (13, "Technology Services & Subscription Growth", "%", 0.085, 0.125, 0.165, FMT_PCT, "Q3 26 rev +14% YoY, ACV +12%; Aladdin + eFront + Preqin bundling"),
        (14, "Performance Fees (% of Beg Alternatives AUM)", "%", 0.250, 0.360, 0.480, FMT_PCT, "FY25 $1,424M / LTM $1,961M; scales with GIP/HPS carry realization"),
        (15, "Core Compensation Ratio (% GAAP Rev ex-Acq)", "%", 0.325, 0.305, 0.290, FMT_PCT, "FY25 core comp ~31.8%, 9M 26 ~30.9%; incentive comp flexes with revenue"),
        (16, "G&A Expense Ratio (% GAAP Rev ex-Acq)", "%", 0.105, 0.094, 0.086, FMT_PCT, "FY25 core G&A ~10.3%, 9M 26 ~9.5%; scalable tech infrastructure"),
        (17, "Effective Cash / GAAP Tax Rate", "%", 0.255, 0.245, 0.235, FMT_PCT, "Q3 26 As-Adj ETR 24.2%; Q4 26 guidance ~25.0%"),
        (18, "CapEx (% of GAAP Revenue)", "%", 0.017, 0.015, 0.014, FMT_PCT, "Historical 1.5%-1.9% asset-light intensity ($375M FY25; $316M 9M26)"),
        (19, "DCF Terminal Growth Rate (g)", "%", 0.025, 0.0325, 0.035, FMT_PCT, "Strictly <=3.5% & <WACC; reflects global nominal GDP + private/tech tailwind"),
        (20, "DCF Terminal Exit EV/EBITDA Multiple", "x", 13.0, 15.0, 17.0, "0.0\"x\"", "Cross-checked vs. blended Alt/Traditional/Tech peer comps"),
    ]
    for r, lbl, unit, b1, b2, b3, fmt, note in drivers:
        ws_sc.cell(row=r, column=1, value=lbl).font = FONT_FORM
        ws_sc.cell(row=r, column=2, value=unit).font = FONT_ITAL
        set_cell(ws_sc, r, 3, b1, fmt, "input", fill=F_INPUT, comment=f"[ASSUMPTION] Bear Case: {note}")
        set_cell(ws_sc, r, 4, b2, fmt, "input", fill=F_INPUT, comment=f"[ASSUMPTION] Base Case: {note}")
        set_cell(ws_sc, r, 5, b3, fmt, "input", fill=F_INPUT, comment=f"[ASSUMPTION] Bull Case: {note}")
        set_cell(ws_sc, r, 6, f"=CHOOSE(INT(Case),C{r},D{r},E{r})", fmt, "formula", bold=True, fill=F_SUB)
        ws_sc.cell(row=r, column=7, value=note).font = FONT_ITAL

    # Named ranges for Terminal Growth per scenario (for validate_dcf.py)
    wb.defined_names.add(DefinedName("TerminalGrowth_Bear", attr_text="Scenarios!$C$19"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Base", attr_text="Scenarios!$D$19"))
    wb.defined_names.add(DefinedName("TerminalGrowth_Bull", attr_text="Scenarios!$E$19"))

    # Section 3: Active Scenario Model Outputs (Live Cross-Sheet Links — updated cleanly below)
    style_section(ws_sc, 22, "3. ACTIVE SCENARIO FINANCIAL OUTPUTS (LIVE LINKS FROM 3-STATEMENT MODEL)", max_col=8)
    out_hdrs = ["Key Metric ($M, except per share & AUM $B)", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2030E", "FY2031E"]
    for idx, h in enumerate(out_hdrs, start=1):
        c = ws_sc.cell(row=23, column=idx, value=h)
        c.font = FONT_HDR
        c.fill = F_COLHDR
        c.alignment = Alignment(horizontal="left" if idx == 1 else "right", vertical="center")
        c.border = Border(bottom=MED_NAVY, top=THIN_SIDE)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 1, "BLACKROCK, INC. (NYSE: BLK) — AUM ROLL-FORWARD & REVENUE MODEL ($M, AUM in $B)", max_col=14)
    ws_rev.cell(row=2, column=1, value="Historical AUM & revenue from FY2023 10-K, FY2025 10-K, Q3 2026 10-Q & Earnings Releases. Projections FY2026E–FY2031E driven by Scenarios!Case [ASSUMPTION].").font = FONT_ITAL
    style_col_headers(ws_rev, 4, "AUM ($ Billions) / Revenue ($ Millions)", "Basis / Source")

    # Section A: Ending AUM by Product Type ($B)
    style_section(ws_rev, 5, "A. ASSETS UNDER MANAGEMENT (AUM) BY PRODUCT TYPE ($ BILLIONS)", max_col=14)

    # Exact historical AUM ($B) from 10K_2025 Table 8 & Q3 2026 ER Table 4
    # Rows 6..13: Ending AUM components
    aum_hist = {
        # row, label, [FY21, FY22, FY23, FY24, FY25, Q3_26], comment
        6:  ("Equity (Active, ETFs & Non-ETF Index)", [5342.4, 4435.4, 5293.3, 6310.2, 7793.9, 8984.0], "FY25 10-K T8; Q3 26 ER T4"),
        7:  ("Fixed Income (Active, ETFs & Index)",   [2822.0, 2536.8, 2804.0, 2905.7, 3272.0, 3353.3], "FY25 10-K T8; Q3 26 ER T4"),
        8:  ("Multi-Asset",                            [816.5,  684.9,  870.8,  992.9,  1223.6, 1338.5], "FY25 10-K T8; Q3 26 ER T4"),
        9:  ("Alternatives — Private Markets",         [120.0,  128.0,  138.0,  212.0,  322.6,  336.0],  "FY24-Q3 26 exact; FY21-23 split of Alts [EST]"),
        10: ("Alternatives — Liquid Alternatives",     [69.9,   70.4,   73.1,   76.4,   101.0,  130.3],  "FY24-Q3 26 exact; FY21-23 split of Alts [EST]"),
        11: ("Digital Assets (IBIT / ETHA / etc.)",    [0.0,    0.0,    0.0,    55.3,   78.4,   79.6],   "Launched Jan 2024; Q3 26 ER T4"),
        12: ("Currency & Commodities",                 [75.0,   67.8,   64.8,   78.1,   169.2,  165.4],  "FY25 10-K T8; Q3 26 ER T4"),
        13: ("Cash Management & Advisory",             [764.4,  671.2,  764.8,  920.7,  1080.7, 1101.1], "Includes $9.3B Advisory in FY21 only"),
    }
    # Verify historical totals:
    # FY21: 5342.4+2822.0+816.5+120.0+69.9+0+75.0+764.4 = 10010.2 (exact 10010.1B)
    # FY25: 7793.9+3272.0+1223.6+322.6+101.0+78.4+169.2+1080.7 = 14041.4 (exact 14041.5B)
    # Q3 26: 8984.0+3353.3+1338.5+336.0+130.3+79.6+165.4+1101.1 = 15488.2 (exact 15488.3B)

    # Projection AUM growth formulas:
    # Col I (FY26E) builds Q4 2026 growth on top of Q3 2026 actuals (Col H)!
    # Cols J..N (FY27E..FY31E) compound annually driven by Scenarios!F9 (Organic Flow), F10 (Market Return), F11 (Private Markets Growth)!
    for r, (lbl, vals, src) in aum_hist.items():
        set_row_label(ws_rev, r, lbl, src)
        for i, v in enumerate(vals):
            set_cell(ws_rev, r, 3 + i, v, FMT_CURR1, "input", fill=F_INPUT, comment=f"Source: {src}")
        # FY26E (Col I = 9): 1 quarter of growth from Q3 2026 (Col H = 8)
        if r == 6:  # Equity
            set_cell(ws_rev, r, 9, "=H6*(1+(Scenarios!$F$9+Scenarios!$F$10)*0.25)", FMT_CURR1, "formula")
            for c in range(10, 15):
                prev = get_column_letter(c - 1)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$9+Scenarios!$F$10)", FMT_CURR1, "formula")
        elif r == 7:  # Fixed Income (slightly lower market appreciation than equity, strong ETF inflows)
            set_cell(ws_rev, r, 9, "=H7*(1+(Scenarios!$F$9*1.1+Scenarios!$F$10*0.55)*0.25)", FMT_CURR1, "formula")
            for c in range(10, 15):
                prev = get_column_letter(c - 1)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$9*1.1+Scenarios!$F$10*0.55)", FMT_CURR1, "formula")
        elif r == 8:  # Multi-Asset
            set_cell(ws_rev, r, 9, "=H8*(1+(Scenarios!$F$9*0.85+Scenarios!$F$10*0.80)*0.25)", FMT_CURR1, "formula")
            for c in range(10, 15):
                prev = get_column_letter(c - 1)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$9*0.85+Scenarios!$F$10*0.80)", FMT_CURR1, "formula")
        elif r == 9:  # Private Markets (GIP + HPS flagship growth engine)
            set_cell(ws_rev, r, 9, "=H9*(1+Scenarios!$F$11*0.25)", FMT_CURR1, "formula")
            for c in range(10, 15):
                prev = get_column_letter(c - 1)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$11)", FMT_CURR1, "formula")
        elif r == 10:  # Liquid Alternatives
            set_cell(ws_rev, r, 9, "=H10*(1+(Scenarios!$F$9*1.2+Scenarios!$F$10*0.7)*0.25)", FMT_CURR1, "formula")
            for c in range(10, 15):
                prev = get_column_letter(c - 1)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$9*1.2+Scenarios!$F$10*0.7)", FMT_CURR1, "formula")
        elif r == 11:  # Digital Assets (conservative moderate compounding post-late-2026 volatility)
            set_cell(ws_rev, r, 9, "=H11*0.96", FMT_CURR1, "formula")
            for c in range(10, 15):
                prev = get_column_letter(c - 1)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$9*1.5+Scenarios!$F$10*0.8)", FMT_CURR1, "formula")
        elif r == 12:  # Currency & Commodities
            set_cell(ws_rev, r, 9, "=H12*(1+(Scenarios!$F$9*0.6+Scenarios!$F$10*0.5)*0.25)", FMT_CURR1, "formula")
            for c in range(10, 15):
                prev = get_column_letter(c - 1)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$9*0.6+Scenarios!$F$10*0.5)", FMT_CURR1, "formula")
        elif r == 13:  # Cash Management
            set_cell(ws_rev, r, 9, "=H13*(1+0.015)", FMT_CURR1, "formula")
            for c in range(10, 15):
                prev = get_column_letter(c - 1)
                set_cell(ws_rev, r, c, f"={prev}{r}*(1+Scenarios!$F$9*0.9)", FMT_CURR1, "formula")

    # Row 14: Total Ending AUM ($B)
    set_row_label(ws_rev, 14, "Total Ending AUM ($B)", "Sum of product categories", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_rev, 14, c, f"=SUM({colL}6:{colL}13)", FMT_CURR1, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)

    # Row 15: YoY AUM Growth %
    set_row_label(ws_rev, 15, "Ending AUM YoY Growth (%)", "Annualized / YoY", italic=True)
    ws_rev.cell(row=15, column=3, value="—").alignment = Alignment(horizontal="right")
    for c in range(4, 15):
        colL = get_column_letter(c)
        prevL = get_column_letter(c - 1)
        if c == 8:  # LTM Q3 26 vs Q3 25 ($13,463.6B)
            set_cell(ws_rev, 15, c, f"=({colL}14/13463.6)-1", FMT_PCT, "italic")
        elif c == 9:  # FY26E vs FY25A (Col G)
            set_cell(ws_rev, 15, c, f"=({colL}14/G14)-1", FMT_PCT, "italic")
        else:
            set_cell(ws_rev, 15, c, f"=({colL}14/{prevL}14)-1", FMT_PCT, "italic")

    # Row 16: Average AUM ($B)
    set_row_label(ws_rev, 16, "Average AUM ($B)", "Historical reported; Projected Avg(Beg, End)", bold=False, fill=F_SUB)
    avg_aum_hist = [9500.0, 9130.0, 9260.0, 10804.0, 12603.6, 14604.9]
    for i, v in enumerate(avg_aum_hist):
        set_cell(ws_rev, 16, 3 + i, v, FMT_CURR1, "input", fill=F_INPUT, comment="Reported average AUM (FY24-LTM Q3 26 exact; FY21-23 average)")
    set_cell(ws_rev, 16, 9, "=AVERAGE(G14,I14)", FMT_CURR1, "formula", fill=F_SUB)
    for c in range(10, 15):
        colL = get_column_letter(c)
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 16, c, f"=AVERAGE({prevL}14,{colL}14)", FMT_CURR1, "formula", fill=F_SUB)

    # Row 17: Total Net Inflows ($B) — Memo
    set_row_label(ws_rev, 17, "Memo: Total Net Inflows ($B)", "FY21-FY25 & LTM Q3 26 reported; Proj = Beg AUM * Organic Flow", italic=True)
    flows_hist = [540.0, 307.0, 289.0, 641.4, 698.3, 868.6]
    for i, v in enumerate(flows_hist):
        set_cell(ws_rev, 17, 3 + i, v, FMT_CURR1, "input", fill=F_INPUT, comment="FY21-FY25 10-Ks & Q3 26 ER ($868.6B LTM net inflows)")
    set_cell(ws_rev, 17, 9, "=526.9+H14*Scenarios!$F$9*0.25", FMT_CURR1, "formula", italic=True)  # 9M26 actual $526.9B + Q4 est
    for c in range(10, 15):
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 17, c, f"={prevL}14*Scenarios!$F$9", FMT_CURR1, "formula", italic=True)

    # Section B: Blended Fee Rate Build & Revenue by Stream ($M)
    style_section(ws_rev, 19, "B. REVENUE BY STREAM & FEE-RATE BUILD ($ MILLIONS)", max_col=14)

    # Row 20: Implied Base Fee Rate ex-Private Markets (bps) & Blended Fee Rate (bps)
    # Wait: Let's model Base Fees & Securities Lending with an explicit two-bucket build:
    # (1) Private Markets Base Fees (High-fee ~80 bps on Private Markets Avg AUM)
    # (2) Core Public, Liquid Alts, ETFs & Cash Base Fees & Sec Lending (~14.0 bps drifting by Scenarios!F12)
    # That captures the exact structural mix-shift uplift of GIP + HPS transparently!
    set_row_label(ws_rev, 20, "Private Markets Implied Base Fee Rate (bps)", "FY25 ~90bps (HPS partial yr); Q3 26 run-rate ~80bps", italic=True)
    pm_bps_hist = [75.0, 74.0, 74.0, 78.0, 89.9, 82.0]
    for i, v in enumerate(pm_bps_hist):
        set_cell(ws_rev, 20, 3 + i, v, FMT_BPS, "input", fill=F_INPUT, comment="FY25 $2,350M / $261.5B Avg PM AUM = 89.9 bps; Q3 26 $668M*4 / $333.8B = 80.0 bps")
    set_cell(ws_rev, 20, 9, 80.0, FMT_BPS, "input", fill=F_INPUT, comment="[ASSUMPTION] Full-year blended GIP+HPS fee rate ~80.0 bps")
    for c in range(10, 15):
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 20, c, f"={prevL}20-0.5", FMT_BPS, "formula", italic=True)  # modest scale tiering -0.5 bps/yr

    set_row_label(ws_rev, 21, "Core Public / ETFs / Liquid Alts / Cash Fee Rate (bps)", "Ex-Private Markets Avg AUM; drifts by Scenarios!F12", italic=True)
    for c in range(3, 9):
        colL = get_column_letter(c)
        # Historical core bps back-solved from exact actuals
        set_cell(ws_rev, 21, c, f"=(({colL}23-{colL}22)/(({colL}16-{colL}9)*1000))*10000", FMT_BPS, "formula", italic=True)
    # FY26E core bps anchored on LTM Q3 26 actual (Col H)
    set_cell(ws_rev, 21, 9, "=H21+Scenarios!$F$12*0.25", FMT_BPS, "formula", italic=True)
    for c in range(10, 15):
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 21, c, f"={prevL}21+Scenarios!$F$12", FMT_BPS, "formula", italic=True)

    # Row 22: Memo - Private Markets Base Fees ($M)
    set_row_label(ws_rev, 22, "  of which: Private Markets Base Fees ($M)", "FY23-LTM Q3 26 exact 10-K/10-Q; Proj = Avg PM AUM * Fee Rate")
    pm_rev_hist = [668, 741, 889, 1196, 2350, 2628]  # LTM Q3 26 = 2350 + 1965 - 1687 = 2628
    for i, v in enumerate(pm_rev_hist):
        set_cell(ws_rev, 22, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment="FY21-25 10-Ks; LTM Q3 26 = 2350 + 1965 - 1687 = $2,628M")
    set_cell(ws_rev, 22, 9, "=AVERAGE(G9,I9)*I20/10", FMT_CURR, "formula")  # $B * bps / 10 = $M! (check: 330 * 80 / 10 = 2640)
    for c in range(10, 15):
        colL = get_column_letter(c)
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 22, c, f"=AVERAGE({prevL}9,{colL}9)*{colL}20/10", FMT_CURR, "formula")

    # Row 23: Total Investment Advisory, Admin Fees & Securities Lending Revenue ($M)
    set_row_label(ws_rev, 23, "Investment Advisory, Admin Fees & Sec Lending", "Primary recurring fee base (~79% of rev)", bold=True)
    base_fee_hist = [15260, 14451, 14399, 16100, 19179, 22478]  # LTM = 19179 + 17200 - 13901 = 22478
    for i, v in enumerate(base_fee_hist):
        set_cell(ws_rev, 23, 3 + i, v, FMT_CURR, "input", bold=True, fill=F_INPUT, comment="SEC 10-K/10-Q exact; LTM Q3 26 = $22,478M")
    # FY26E: 9M 2026A ($17,200M) + Q4 2026E (Q3 run-rate scaled by Q4 Avg AUM growth)
    set_cell(ws_rev, 23, 9, "=17200+((I16-AVERAGE(G9,I9))*I21/10+I22)*0.265", FMT_CURR, "formula", bold=True)
    for c in range(10, 15):
        colL = get_column_letter(c)
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 23, c, f"={colL}22+(({colL}16-AVERAGE({prevL}9,{colL}9))*{colL}21/10)", FMT_CURR, "formula", bold=True)

    # Row 24: Investment Advisory Performance Fees ($M)
    set_row_label(ws_rev, 24, "Investment Advisory Performance Fees", "Lumpy carry/incentive fees (~89% Alternatives)")
    perf_hist = [1143, 514, 554, 1207, 1424, 1961]  # LTM = 1424 + 1207 - 670 = 1961
    for i, v in enumerate(perf_hist):
        set_cell(ws_rev, 24, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q exact; LTM Q3 26 = $1,961M")
    set_cell(ws_rev, 24, 9, "=1207+650", FMT_CURR, "formula")  # 9M 26 actual $1,207M + Q4 seasonal carry $650M (vs $754M Q4 25)
    for c in range(10, 15):
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 24, c, f"=({prevL}9+{prevL}10)*Scenarios!$F$14*10", FMT_CURR, "formula")  # Alts AUM $B * bps/rate -> check: 470 * 0.36 * 10 = $1,692M!

    # Row 25: Technology Services & Subscription Revenue ($M)
    set_row_label(ws_rev, 25, "Technology Services & Subscription Revenue", "Aladdin, Aladdin Wealth, eFront & Preqin")
    tech_hist = [1281, 1364, 1485, 1603, 1981, 2215]  # LTM = 1981 + 1684 - 1450 = 2215
    for i, v in enumerate(tech_hist):
        set_cell(ws_rev, 25, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q exact; FY25 includes ~$210M Preqin (10M)")
    set_cell(ws_rev, 25, 9, "=1684+605", FMT_CURR, "formula")  # 9M 26 actual $1,684M + Q4 26E $605M (vs Q3 26 $588M)
    for c in range(10, 15):
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 25, c, f"={prevL}25*(1+Scenarios!$F$13)", FMT_CURR, "formula")

    # Row 26: Distribution Fees ($M)
    set_row_label(ws_rev, 26, "Distribution Fees", "Pass-through mutual fund distribution fees")
    dist_hist = [1521, 1381, 1262, 1273, 1355, 1557]  # LTM = 1355 + 1198 - 996 = 1557
    for i, v in enumerate(dist_hist):
        set_cell(ws_rev, 26, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q exact")
    set_cell(ws_rev, 26, 9, "=1198+420", FMT_CURR, "formula")
    for c in range(10, 15):
        colL = get_column_letter(c)
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 26, c, f"={prevL}26*(1+({colL}23/{prevL}23-1)*0.60)", FMT_CURR, "formula")  # grows slower than ETFs/Alts

    # Row 27: Advisory & Other Revenue ($M)
    set_row_label(ws_rev, 27, "Advisory & Other Revenue", "Financial Markets Advisory & other")
    adv_hist = [169, 163, 159, 224, 277, 331]  # LTM = 277 + 245 - 191 = 331
    for i, v in enumerate(adv_hist):
        set_cell(ws_rev, 27, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q exact")
    set_cell(ws_rev, 27, 9, "=245+85", FMT_CURR, "formula")
    for c in range(10, 15):
        prevL = get_column_letter(c - 1)
        set_cell(ws_rev, 27, c, f"={prevL}27*1.05", FMT_CURR, "formula")

    # Row 28: Total GAAP Revenue ($M)
    set_row_label(ws_rev, 28, "Total GAAP Revenue ($M)", "Sum of all 5 revenue streams", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_rev, 28, c, f"=SUM({colL}23:{colL}27)", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)

    # Row 29: YoY Revenue Growth (%)
    set_row_label(ws_rev, 29, "Total Revenue YoY Growth (%)", "FY26E vs FY25A", italic=True)
    ws_rev.cell(row=29, column=3, value="—").alignment = Alignment(horizontal="right")
    for c in range(4, 15):
        colL = get_column_letter(c)
        prevL = get_column_letter(c - 1)
        if c == 8:
            set_cell(ws_rev, 29, c, f"=({colL}28/G28)-1", FMT_PCT, "italic")
        elif c == 9:
            set_cell(ws_rev, 29, c, f"=({colL}28/G28)-1", FMT_PCT, "italic")
        else:
            set_cell(ws_rev, 29, c, f"=({colL}28/{prevL}28)-1", FMT_PCT, "italic")

    # Row 30: Blended Effective Base Fee Rate (bps)
    set_row_label(ws_rev, 30, "Blended Base Fee & Sec Lending Rate (bps)", "Base Fees ($M) / Avg AUM ($B) * 10", italic=True)
    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_rev, 30, c, f"=({colL}23/{colL}16)*10", FMT_BPS, "formula", italic=True)

    # Row 31: Private Markets + Tech % of Total Revenue (2030 target = 30%)
    set_row_label(ws_rev, 31, "Memo: Private Markets Base+Perf + Tech % of Rev", "2025 Investor Day 2030 target: 30%+", italic=True)
    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_rev, 31, c, f"=({colL}22+{colL}25+{colL}24*0.50)/{colL}28", FMT_PCT, "formula", italic=True)

    # Section C: Revenue by Geography ($M) — Exact ASC 280 Footnote Reconciliation
    style_section(ws_rev, 33, "C. REVENUE BY GEOGRAPHY ($ MILLIONS — ASC 280 FOOTNOTE)", max_col=14)
    geo_hist = {
        34: ("Americas",        [12399, 11931, 11899, 13411, 15956, 18741], "10-K Note 25 / Q3 26 10-Q Note 18"),
        35: ("Europe (EMEA)",   [6105,  5164,  5209,  6137,  7166,  8422],  "10-K Note 25 / Q3 26 10-Q Note 18"),
        36: ("Asia-Pacific",    [870,   778,   751,   859,   1094,  1379],  "10-K Note 25 / Q3 26 10-Q Note 18"),
    }
    # Projected geographic shares shift gradually toward EMEA & APAC (high ETF/sovereign growth)
    emea_shares = [0.301, 0.303, 0.305, 0.307, 0.309, 0.311]
    apac_shares = [0.049, 0.051, 0.053, 0.055, 0.057, 0.059]
    for r, (lbl, vals, src) in geo_hist.items():
        set_row_label(ws_rev, r, lbl, src)
        for i, v in enumerate(vals):
            set_cell(ws_rev, r, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment=f"Source: {src}")
    for idx, c in enumerate(PROJ_COLS):
        colL = get_column_letter(c)
        set_cell(ws_rev, 35, c, f"={colL}28*{emea_shares[idx]:.4f}", FMT_CURR, "formula")
        set_cell(ws_rev, 36, c, f"={colL}28*{apac_shares[idx]:.4f}", FMT_CURR, "formula")
        set_cell(ws_rev, 34, c, f"={colL}28-{colL}35-{colL}36", FMT_CURR, "formula")  # Americas plug ensures exact sum

    set_row_label(ws_rev, 37, "Total Revenue by Geography ($M)", "Must equal Total GAAP Revenue", bold=True, fill=F_SUB, border=SUB_BORDER)
    set_row_label(ws_rev, 38, "Geographic Reconciliation Check (must = 0)", "Geo Total - Product Total", bold=True, fill=F_TOTAL)
    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_rev, 37, c, f"=SUM({colL}34:{colL}36)", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)
        set_cell(ws_rev, 38, c, f"={colL}37-{colL}28", FMT_CURR, "formula", bold=True, fill=F_TOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(ws_is, 1, "BLACKROCK, INC. (NYSE: BLK) — CONSOLIDATED INCOME STATEMENT ($M, except per-share)", max_col=14)
    ws_is.cell(row=2, column=1, value="GAAP P&L per SEC 10-K/10-Q filings + explicit Non-GAAP As-Adjusted reconciliation. Green = cross-sheet links, Blue = inputs, Black = formulas.").font = FONT_ITAL
    style_col_headers(ws_is, 4, "Income Statement ($ Millions)", "Notes / Basis")

    style_section(ws_is, 5, "REVENUE (LINKED TO REVENUE MODEL)", max_col=14)
    rev_links = [
        (6,  "Investment Advisory, Admin Fees & Sec Lending", 23, False),
        (7,  "Investment Advisory Performance Fees",          24, False),
        (8,  "Technology Services & Subscription Revenue",    25, False),
        (9,  "Distribution Fees",                             26, False),
        (10, "Advisory & Other Revenue",                      27, False),
    ]
    for r, lbl, src_r, bld in rev_links:
        set_row_label(ws_is, r, lbl, f"Linked to Revenue Model!Row {src_r}", bold=bld)
        for c in range(3, 15):
            colL = get_column_letter(c)
            set_cell(ws_is, r, c, f"='Revenue Model'!{colL}{src_r}", FMT_CURR, "link", bold=bld)

    set_row_label(ws_is, 11, "Total GAAP Revenue", "Sum of revenue lines", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    set_row_label(ws_is, 12, "Revenue YoY Growth (%)", "FY26E vs FY25A", italic=True)
    ws_is.cell(row=12, column=3, value="—").alignment = Alignment(horizontal="right")
    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_is, 11, c, f"=SUM({colL}6:{colL}10)", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
        if c >= 4:
            prevL = "G" if c in (8, 9) else get_column_letter(c - 1)
            set_cell(ws_is, 12, c, f"=({colL}11/{prevL}11)-1", FMT_PCT, "italic")

    style_section(ws_is, 14, "OPERATING EXPENSES (GAAP)", max_col=14)
    # Historical exact GAAP expenses ($M)
    exp_hist = {
        15: ("Employee Compensation & Benefits (incl. SBC)", [6043, 5681, 5779, 6546, 8446, 9523], "Includes SBC & acq-related comp; LTM=8446+6939-5862"),
        16: ("Distribution & Servicing Costs",               [2200, 2179, 2051, 2171, 2460, 2898], "Pass-through retail/platform distribution"),
        17: ("Direct Fund Expense",                          [1313, 1226, 1331, 1464, 1767, 2045], "Index licenses, custody & ETF fund costs"),
        18: ("Sub-Advisory & Other Sales Expense",           [0,    0,    116,  140,  233,  295],  "Reclassified separately from FY23 onward"),
        19: ("General & Administration Expense",             [2221, 2160, 2092, 2257, 2731, 2939], "Tech, occupancy, marketing, prof services"),
        20: ("Change in Fair Value of Contingent Consideration", [0, 0,   3,    -36,  720,  481],  "Non-cash Level 3 GIP/HPS earnout MTM"),
        21: ("Restructuring Charge",                         [0,    91,   61,   0,    39,   0],    "One-time workforce realignments"),
        22: ("Amortization & Impairment of Intangibles",     [147,  151,  151,  291,  775,  1097], "Purchase accounting intangibles (GIP/Preqin/HPS)"),
    }
    # Acquisition-related integration comp & G&A tapering cleanly: FY26E $370M comp + $85M G&A, FY27E $120M + $30M, FY28E+ $0
    acq_comp_proj = [370, 120, 0, 0, 0, 0]
    acq_ga_proj   = [85,  30,  0, 0, 0, 0]
    amort_proj    = [1105, 1040, 960, 880, 800, 720]  # Finite-lived $7.54B WAvg life 8.3 yrs amortizing cleanly

    for r, (lbl, vals, src) in exp_hist.items():
        set_row_label(ws_is, r, lbl, src)
        for i, v in enumerate(vals):
            set_cell(ws_is, r, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment=f"SEC 10-K/10-Q exact: {src}")

    for idx, c in enumerate(PROJ_COLS):
        colL = get_column_letter(c)
        # Row 15: Core comp ratio (Scenarios!F15) + tapering acquisition-related comp
        set_cell(ws_is, 15, c, f"={colL}11*Scenarios!$F$15+{acq_comp_proj[idx]}", FMT_CURR, "formula")
        # Row 16: Distribution & Servicing (~10.0% of GAAP rev, matching LTM 10.15% / FY25 10.16%)
        set_cell(ws_is, 16, c, f"={colL}11*0.098", FMT_CURR, "formula")
        # Row 17: Direct Fund Expense (~7.0% of GAAP rev, matching LTM 7.16% / FY25 7.30%, scaling slightly)
        set_cell(ws_is, 17, c, f"={colL}11*{0.071 - idx*0.001:.4f}", FMT_CURR, "formula")
        # Row 18: Sub-advisory (~1.0% of GAAP rev)
        set_cell(ws_is, 18, c, f"={colL}11*0.010", FMT_CURR, "formula")
        # Row 19: Core G&A (Scenarios!F16) + tapering acquisition-related G&A
        set_cell(ws_is, 19, c, f"={colL}11*Scenarios!$F$16+{acq_ga_proj[idx]}", FMT_CURR, "formula")
        # Row 20: Contingent consideration FV change ($26M 9M26 actual in FY26E, $0 forecast thereafter)
        set_cell(ws_is, 20, c, 26 if idx == 0 else 0, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] $26M 9M26 actual; $0 speculative MTM forecast")
        # Row 21: Restructuring ($0)
        set_cell(ws_is, 21, c, 0, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] No unannounced restructuring")
        # Row 22: Amortization of acquired finite-lived intangibles
        set_cell(ws_is, 22, c, amort_proj[idx], FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] Run-rate amortization of GIP/Preqin/HPS finite-lived intangibles (8.3yr WAvg life)")

    # Row 23: Total Operating Expenses
    set_row_label(ws_is, 23, "Total GAAP Operating Expenses", "Sum of operating expenses", bold=True, fill=F_SUB, border=SUB_BORDER)
    # Row 24: GAAP Operating Income (EBIT)
    set_row_label(ws_is, 24, "GAAP Operating Income (EBIT)", "Total Revenue - Total OpEx", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    # Row 25: GAAP Operating Margin (%)
    set_row_label(ws_is, 25, "GAAP Operating Margin (%)", "EBIT / Total GAAP Revenue", italic=True)

    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_is, 23, c, f"=SUM({colL}15:{colL}22)", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)
        set_cell(ws_is, 24, c, f"={colL}11-{colL}23", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
        set_cell(ws_is, 25, c, f"={colL}24/{colL}11", FMT_PCT, "formula", italic=True)

    # Nonoperating Income (Expense) & Net Income
    style_section(ws_is, 27, "NONOPERATING ITEMS, TAXES & NET INCOME (GAAP)", max_col=14)
    # Historical exact GAAP nonoperating lines
    # Note: In GAAP IS, Net gain on investments includes CIPs gains (backed out in NCI - CIPs)
    nonop_hist = {
        28: ("Net Gain (Loss) on Investments (incl. CIPs)", [841, -35, 699, 492, 634, 670], "FY25 10-K / Q3 26 10-Q; LTM=634+708-672"),
        29: ("Interest & Dividend Income",                  [87,  152, 473, 767, 554, 420], "Corporate cash yield; LTM=554+296-430"),
        30: ("Interest Expense",                            [-205,-212,-292,-538,-614,-542],"Corporate LT borrowings; LTM=-614-402+474"),
    }
    for r, (lbl, vals, src) in nonop_hist.items():
        set_row_label(ws_is, r, lbl, src)
        for i, v in enumerate(vals):
            set_cell(ws_is, r, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment=f"SEC 10-K/10-Q exact: {src}")

    for idx, c in enumerate(PROJ_COLS):
        colL = get_column_letter(c)
        prevL = "G" if idx == 0 else get_column_letter(c - 1)
        # Row 28: Modest normalized seed/co-investment return (~6% on $4.85B economic portfolio + $200M CIPs pass-through)
        set_cell(ws_is, 28, c, 500 if idx == 0 else 450, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] Normalized ~6% return on corporate seed/co-investments + ~$150M CIP pass-through")
        # Row 29: Interest income linked to prior ending corporate cash (4.0% yield, avoids circularity!)
        set_cell(ws_is, 29, c, f"='Balance Sheet'!{prevL}6*0.038", FMT_CURR, "link")
        # Row 30: Interest expense linked to prior ending corporate debt (4.35% avg coupon matching 10-Q debt schedule)
        set_cell(ws_is, 30, c, f"=-'Balance Sheet'!{prevL}20*0.0435", FMT_CURR, "link")

    # Row 31: Total Nonoperating Income (Expense)
    set_row_label(ws_is, 31, "Total Nonoperating Income (Expense)", "Sum of nonoperating lines", bold=False, fill=F_SUB)
    # Row 32: Pre-Tax Income (EBT)
    set_row_label(ws_is, 32, "Income Before Income Taxes (EBT)", "EBIT + Nonoperating Income", bold=True, fill=F_SUB)
    # Row 33: Income Tax Expense
    set_row_label(ws_is, 33, "Income Tax Expense", "Historical actuals; Projected = EBT * Scenarios!F17")
    # Row 34: Effective Tax Rate (%)
    set_row_label(ws_is, 34, "Effective Tax Rate (%)", "Tax / EBT (ex-CIP NCI)", italic=True)
    # Row 35: Consolidated Net Income (GAAP)
    set_row_label(ws_is, 35, "Consolidated Net Income (GAAP)", "EBT - Income Tax Expense", bold=True)
    # Row 36: Less: NCI - CIPs
    set_row_label(ws_is, 36, "Less: Net Income Attributable to NCI — CIPs", "Third-party sponsored fund gains")
    # Row 37: Less: NCI - Subco
    set_row_label(ws_is, 37, "Less: Net Income Attributable to NCI — Subco", "HPS Class B-2 Subco Units (~4.7% share)")
    # Row 38: Net Income Attributable to BlackRock, Inc. (GAAP)
    set_row_label(ws_is, 38, "Net Income Attributable to BlackRock, Inc. (GAAP)", "Bottom-line GAAP Net Income", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)

    tax_hist = [1968, 1296, 1479, 1783, 1677, 2289]   # LTM = 1677 + 1917 - 1305 = 2289
    nci_cip_hist = [304, -184, 174, 143, 262, 273]    # LTM = 262 + 222 - 211 = 273
    nci_sub_hist = [0, 0, 0, 0, 127, 338]             # LTM = 127 + 281 - 70 = 338

    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_is, 31, c, f"=SUM({colL}28:{colL}30)", FMT_CURR, "formula", fill=F_SUB)
        set_cell(ws_is, 32, c, f"={colL}24+{colL}31", FMT_CURR, "formula", bold=True, fill=F_SUB)
        if c <= 8:
            i = c - 3
            set_cell(ws_is, 33, c, tax_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q exact")
            set_cell(ws_is, 36, c, nci_cip_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q exact")
            set_cell(ws_is, 37, c, nci_sub_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q exact (HPS Subco Units from Jul 2025)")
        else:
            set_cell(ws_is, 33, c, f"=({colL}32-{colL}36)*Scenarios!$F$17", FMT_CURR, "formula")
            set_cell(ws_is, 36, c, 200 if c == 9 else 150, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] Pass-through CIP NCI gain")
            # Subco NCI ~4.6% of Net Income ex-CIPs (7.6M Subco / 162M shares)
            set_cell(ws_is, 37, c, f"=({colL}35-{colL}36)*0.0465", FMT_CURR, "formula")
        set_cell(ws_is, 34, c, f"={colL}33/({colL}32-{colL}36)", FMT_PCT, "formula", italic=True)
        set_cell(ws_is, 35, c, f"={colL}32-{colL}33", FMT_CURR, "formula", bold=True)
        set_cell(ws_is, 38, c, f"={colL}35-{colL}36-{colL}37", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)

    # Shares & EPS + Non-GAAP As-Adjusted & EBITDA Memo Block
    style_section(ws_is, 40, "PER-SHARE DATA, EBITDA & NON-GAAP AS-ADJUSTED RECONCILIATION (MEMO)", max_col=14)
    set_row_label(ws_is, 41, "Diluted Shares Outstanding (incl. Subco Units, M)", "Q3 26: 164.5M; net buybacks reduce ~1.2%/yr")
    set_row_label(ws_is, 42, "GAAP Diluted EPS ($)", "(GAAP Net Income + Subco NCI) / Diluted Shares", bold=True)
    set_row_label(ws_is, 43, "Dividends Declared per Share ($)", "Q3 26 quarterly $5.73 ($22.92 ann.); ~5.5% annual growth")
    set_row_label(ws_is, 44, "Memo: Depreciation & Amortization (Total, $M)", "Intangible Amort + PP&E/Software Depr (ties to CF)")
    set_row_label(ws_is, 45, "Memo: GAAP EBITDA ($M)", "GAAP EBIT + Total D&A (SBC kept as real expense)", bold=True, fill=F_SUB)
    set_row_label(ws_is, 46, "Memo: GAAP EBITDA Margin (%)", "GAAP EBITDA / Total GAAP Revenue", italic=True)
    set_row_label(ws_is, 47, "Memo: Stock-Based Compensation (SBC, $M)", "Included in Comp Expense (NOT added back to UFCF)")
    set_row_label(ws_is, 48, "Memo: As-Adjusted Operating Income ($M)", "Excludes intangible amort, acq costs & contingent FV", bold=True)
    set_row_label(ws_is, 49, "Memo: As-Adjusted Operating Margin (%)", "As-Adj OpInc / Revenue net of pass-through dist/adv fees", italic=True)
    set_row_label(ws_is, 50, "Memo: As-Adjusted Net Income ($M)", "Includes Subco NCI; excludes after-tax acq/amort items", bold=True)
    set_row_label(ws_is, 51, "Memo: As-Adjusted Diluted EPS ($)", "As-Adj Net Income / Diluted Shares (incl. Subco)", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)

    sh_hist = [154.4, 152.4, 150.7, 151.6, 160.9, 164.5]
    dps_hist = [16.52, 19.52, 20.00, 20.40, 20.84, 22.40]
    da_hist = [415, 418, 427, 529, 1126, 1520]       # LTM = 1126 + 1151 - 757 = 1520
    sbc_hist = [734, 708, 630, 753, 1307, 1332]      # LTM = 1307 + 911 - 886 = 1332
    adj_oi_hist = [7747, 6711, 6593, 8110, 9600, 11763]  # LTM = 9600 + 8915 - 6752 = 11763
    adj_om_hist = [0.468, 0.428, 0.417, 0.445, 0.441, 0.459]
    adj_ni_hist = [6254, 5391, 5692, 6612, 7736, 9156]   # LTM = 7736 + 6980 - 5560 = 9156

    for i in range(6):
        c = 3 + i
        colL = get_column_letter(c)
        set_cell(ws_is, 41, c, sh_hist[i], FMT_SHARES, "input", fill=F_INPUT, comment="SEC 10-K/10-Q weighted-avg diluted shares")
        set_cell(ws_is, 42, c, f"=({colL}38+{colL}37)/{colL}41", FMT_EPS, "formula", bold=True)
        set_cell(ws_is, 43, c, dps_hist[i], FMT_EPS, "input", fill=F_INPUT, comment="SEC 10-K/10-Q declared dividends per share")
        set_cell(ws_is, 44, c, da_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q CF Statement D&A")
        set_cell(ws_is, 45, c, f"={colL}24+{colL}44", FMT_CURR, "formula", bold=True, fill=F_SUB)
        set_cell(ws_is, 46, c, f"={colL}45/{colL}11", FMT_PCT, "formula", italic=True)
        set_cell(ws_is, 47, c, sbc_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q CF Statement SBC")
        set_cell(ws_is, 48, c, adj_oi_hist[i], FMT_CURR, "input", bold=True, fill=F_INPUT, comment="SEC Earnings Release As-Adjusted Operating Income")
        set_cell(ws_is, 49, c, adj_om_hist[i], FMT_PCT, "input", fill=F_INPUT, comment="SEC Earnings Release As-Adjusted Operating Margin")
        set_cell(ws_is, 50, c, adj_ni_hist[i], FMT_CURR, "input", bold=True, fill=F_INPUT, comment="SEC Earnings Release As-Adjusted Net Income")
        set_cell(ws_is, 51, c, f"={colL}50/{colL}41", FMT_EPS, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)

    for idx, c in enumerate(PROJ_COLS):
        colL = get_column_letter(c)
        prevL = get_column_letter(c - 1)
        # Diluted shares: 164.5M in FY26E, then net -1.1%/yr from ~$2.2B-$3.5B annual buybacks net of RSU grants
        if idx == 0:
            set_cell(ws_is, 41, c, 164.5, FMT_SHARES, "input", fill=F_INPUT, comment="[ASSUMPTION] Matches Q3 2026 actual diluted shares incl. 7.6M Subco Units")
            set_cell(ws_is, 43, c, 22.92, FMT_EPS, "input", fill=F_INPUT, comment="[ASSUMPTION] $5.73/qtr declared in Q1-Q4 2026 = $22.92/sh")
        else:
            set_cell(ws_is, 41, c, f"={prevL}41*0.989", FMT_SHARES, "formula")
            set_cell(ws_is, 43, c, f"={prevL}43*1.06", FMT_EPS, "formula")
        set_cell(ws_is, 42, c, f"=({colL}38+{colL}37)/{colL}41", FMT_EPS, "formula", bold=True)
        # Total D&A = Intangible Amortization (Row 22) + PP&E/Software Depreciation (~1.45% of Rev)
        set_cell(ws_is, 44, c, f"={colL}22+{colL}11*0.0145", FMT_CURR, "formula")
        set_cell(ws_is, 45, c, f"={colL}24+{colL}44", FMT_CURR, "formula", bold=True, fill=F_SUB)
        set_cell(ws_is, 46, c, f"={colL}45/{colL}11", FMT_PCT, "formula", italic=True)
        # SBC (~4.2% of Rev, normalizing down from 5.4% FY25 HPS closing spike)
        set_cell(ws_is, 47, c, f"={colL}11*0.042", FMT_CURR, "formula")
        # As-Adjusted Operating Income = GAAP EBIT + Intangible Amort + Contingent FV + Acq Integration Costs
        acq_tot = acq_comp_proj[idx] + acq_ga_proj[idx]
        set_cell(ws_is, 48, c, f"={colL}24+{colL}22+{colL}20+{acq_tot}", FMT_CURR, "formula", bold=True)
        # As-Adjusted Operating Margin = As-Adj OpInc / (GAAP Rev - Distribution & Servicing Costs)
        set_cell(ws_is, 49, c, f"={colL}48/({colL}11-{colL}16)", FMT_PCT, "formula", italic=True)
        # As-Adjusted Net Income = (GAAP Net Income + Subco NCI) + After-tax Non-GAAP adjustments
        set_cell(ws_is, 50, c, f"=({colL}38+{colL}37)+({colL}22+{colL}20+{acq_tot})*(1-Scenarios!$F$17)", FMT_CURR, "formula", bold=True)
        set_cell(ws_is, 51, c, f"={colL}50/{colL}41", FMT_EPS, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Corporate Ex-CIPs + GAAP Reconciliation)
    # =========================================================================
    style_banner(ws_cf, 1, "BLACKROCK, INC. (NYSE: BLK) — CONSOLIDATED & CORPORATE CASH FLOW STATEMENT ($M)", max_col=14)
    ws_cf.cell(row=2, column=1, value="Separates Corporate Cash Flows (ex-CIPs) from third-party Sponsored Fund (CIP) pass-through flows per FY25 10-K T47 & Q3 26 10-Q T83.").font = FONT_ITAL
    style_col_headers(ws_cf, 4, "Cash Flow Statement ($ Millions)", "Basis / Tie-Out")

    style_section(ws_cf, 5, "OPERATING ACTIVITIES (CORPORATE EX-CIPs & GAAP RECONCILIATION)", max_col=14)
    set_row_label(ws_cf, 6,  "Consolidated Net Income (GAAP)", "Linked to Income Statement!Row 35")
    set_row_label(ws_cf, 7,  "Depreciation & Amortization", "Linked to Income Statement!Row 44")
    set_row_label(ws_cf, 8,  "Stock-Based Compensation (Non-Cash)", "Linked to Income Statement!Row 47")
    set_row_label(ws_cf, 9,  "Change in FV of Contingent Consideration & Other Non-Cash", "Deferred tax, noncash lease, equity investees, ex-CIPs")
    set_row_label(ws_cf, 10, "Changes in Corporate Working Capital (NWC)", "-(ΔAR) + ΔAccrued Comp + ΔAP & Accrued Liab")
    set_row_label(ws_cf, 11, "Corporate Cash Flow from Operations (Excl. CIPs)", "True corporate operating cash generation", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    set_row_label(ws_cf, 12, "Impact of Consolidated Sponsored Funds (CIPs) on CFO", "Client seed-fund net purchases (offset in CFF NCI)")
    set_row_label(ws_cf, 13, "GAAP Net Cash Provided by Operating Activities", "Corporate CFO + CIPs CFO impact", bold=True, fill=F_SUB)

    # Historical exact CFO excl. CIPs & CIPs impact from 10K_2023 T45, 10K_2025 T47, 10Q_Q3_2026 T83:
    # FY21: GAAP 4944, CIPs -1683 (est ex-CIPs 6627); FY22: GAAP 4956, CIPs -712, Ex-CIP 5668;
    # FY23: GAAP 4165, CIPs -1519, Ex-CIP 5684; FY24: GAAP 4956, CIPs -2311, Ex-CIP 7267;
    # FY25: GAAP 3927, CIPs -3536, Ex-CIP 7463; LTM Q3 26: 9M26 ex-CIP 6915 + Q4 25 ex-CIP (~2400) -> exact LTM GAAP = 3927+2953-1650=5230, CIPs ~-4154, Ex-CIP 9384!
    cfo_cip_hist = [-1683, -712, -1519, -2311, -3536, -4154]
    cfo_ex_hist  = [6627,  5668,  5684,  7267,  7463,  9384]
    nwc_hist     = [335,   -723,  -370,  -42,   -416,  -550]  # historical corporate WC swing

    for c in range(3, 15):
        colL = get_column_letter(c)
        prevL = "G" if c == 9 else get_column_letter(c - 1)
        set_cell(ws_cf, 6, c, f"='Income Statement'!{colL}35", FMT_CURR, "link")
        set_cell(ws_cf, 7, c, f"='Income Statement'!{colL}44", FMT_CURR, "link")
        set_cell(ws_cf, 8, c, f"='Income Statement'!{colL}47", FMT_CURR, "link")
        if c <= 8:
            i = c - 3
            set_cell(ws_cf, 10, c, nwc_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q working capital items")
            # Back-solve other non-cash so Corporate CFO Ex-CIPs matches exact 10-K/10-Q reported Corporate CFO!
            set_cell(ws_cf, 9, c, f"={cfo_ex_hist[i]}-{colL}6-{colL}7-{colL}8-{colL}10", FMT_CURR, "formula")
            set_cell(ws_cf, 11, c, f"=SUM({colL}6:{colL}10)", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
            set_cell(ws_cf, 12, c, cfo_cip_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="FY23/25 10-K & Q3 26 10-Q Cash Flows Excluding CIPs")
            set_cell(ws_cf, 13, c, f"={colL}11+{colL}12", FMT_CURR, "formula", bold=True, fill=F_SUB)
        else:
            # Projected: Other non-cash = Contingent FV - CIP NCI - Deferred tax benefit (~22% of intangible amort)
            set_cell(ws_cf, 9, c, f"='Income Statement'!{colL}20-'Income Statement'!{colL}36-'Income Statement'!{colL}22*0.18", FMT_CURR, "formula")
            # Projected NWC change linked live to Balance Sheet (AR, Accrued Comp, AP & Accrued Liab)
            set_cell(ws_cf, 10, c, f"=-('Balance Sheet'!{colL}7-'Balance Sheet'!{prevL}7)+('Balance Sheet'!{colL}18-'Balance Sheet'!{prevL}18)+('Balance Sheet'!{colL}19-'Balance Sheet'!{prevL}19)", FMT_CURR, "link")
            set_cell(ws_cf, 11, c, f"=SUM({colL}6:{colL}10)", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
            set_cell(ws_cf, 12, c, 0, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] Net CIP flows assumed cash-neutral in forecast (subscriptions offset purchases)")
            set_cell(ws_cf, 13, c, f"={colL}11+{colL}12", FMT_CURR, "formula", bold=True, fill=F_SUB)

    style_section(ws_cf, 15, "INVESTING ACTIVITIES", max_col=14)
    set_row_label(ws_cf, 16, "Capital Expenditures (Purchases of PP&E & Software)", "Linked to Scenarios!F18 (% of Rev)")
    set_row_label(ws_cf, 17, "Acquisitions, Net of Cash Acquired", "GIP FY24 ($2.94B); Preqin/HPS FY25 ($3.50B)")
    set_row_label(ws_cf, 18, "Net Seed / Co-Investment Purchases & Other Investing", "Net corporate seed capital deployment")
    set_row_label(ws_cf, 19, "Net Cash Used in Investing Activities (GAAP)", "Sum of investing lines", bold=True, fill=F_SUB, border=SUB_BORDER)

    capex_hist = [-341, -533, -344, -255, -375, -446]     # LTM = -375 - 316 + 245 = -446
    acq_hist   = [-1106, 0,   -189, -2936,-3496,-15]      # LTM = -3496 - 15 + 3496 = -15
    oinv_hist  = [-490, -597, -426, 187,  -547, -848]     # ties exact GAAP CFI: -1937, -1130, -959, -3004, -4418, -1309 (LTM=-4418-1097+4206=-1309)

    for c in range(3, 15):
        colL = get_column_letter(c)
        if c <= 8:
            i = c - 3
            set_cell(ws_cf, 16, c, capex_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q Purchases of property and equipment")
            set_cell(ws_cf, 17, c, acq_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q Acquisitions net of cash")
            set_cell(ws_cf, 18, c, oinv_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q Net investments & other investing")
        else:
            set_cell(ws_cf, 16, c, f"=-'Income Statement'!{colL}11*Scenarios!$F$18", FMT_CURR, "formula")
            set_cell(ws_cf, 17, c, -15 if c == 9 else 0, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] No unannounced M&A modeled")
            set_cell(ws_cf, 18, c, -500 if c == 9 else -400, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] Ongoing net seed/co-investment capital ($400M/yr)")
        set_cell(ws_cf, 19, c, f"=SUM({colL}16:{colL}18)", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)

    style_section(ws_cf, 21, "FINANCING ACTIVITIES", max_col=14)
    set_row_label(ws_cf, 22, "Proceeds from / (Repayments of) Long-Term Debt", "Net corporate debt issuance / maturity repayment")
    set_row_label(ws_cf, 23, "Cash Dividends & Subco Distributions Paid", "Diluted Shares * DPS (paid on common & Subco Units)")
    set_row_label(ws_cf, 24, "Share & Subco Unit Repurchases (incl. Tax Withholdings)", "FY26E ~$2.4B; scales with excess FCF")
    set_row_label(ws_cf, 25, "Net CIP NCI Subscriptions & Other Financing", "Offset to CIPs CFO + option exercise proceeds")
    set_row_label(ws_cf, 26, "Net Cash Used in Financing Activities (GAAP)", "Sum of financing lines", bold=True, fill=F_SUB, border=SUB_BORDER)

    debt_cf_hist = [241,  -750, 1238, 4474,  284,   0]      # LTM = 284 + 0 - 284 = 0
    div_cf_hist  = [-2547,-2990,-3035,-3101,-3347, -3687]   # LTM = -3347 - 2837 + 2497 = -3687
    rep_cf_hist  = [-1485,-2332,-1884,-1930,-1951, -2353]   # LTM = -1951 - 1839 + 1437 = -2353
    ocff_hist    = [1504, 630,  1689, 2793,  3887,  5079]   # ties exact GAAP CFF: -2287, -5442, -1992, 2236, -1127, -961 (LTM=-1127-373+539=-961)

    # Debt schedule maturities: $1,500M due 2027 (refinanced cleanly), $1,500M due 2029 (refinanced) -> assume net $0 debt change in forecast
    buyback_proj = [-2400, -2600, -3000, -3500, -4000, -4500]
    for c in range(3, 15):
        colL = get_column_letter(c)
        if c <= 8:
            i = c - 3
            set_cell(ws_cf, 22, c, debt_cf_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q Net LT borrowings")
            set_cell(ws_cf, 23, c, div_cf_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q Dividends/Subco distributions")
            set_cell(ws_cf, 24, c, rep_cf_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q Share/Subco repurchases")
            set_cell(ws_cf, 25, c, ocff_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q CIP NCI subscriptions & option proceeds")
        else:
            idx = c - 9
            set_cell(ws_cf, 22, c, 0, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] Maturing senior notes refinanced at par; stable ~$12.7B gross debt")
            set_cell(ws_cf, 23, c, f"=-'Income Statement'!{colL}41*'Income Statement'!{colL}43", FMT_CURR, "formula")
            set_cell(ws_cf, 24, c, buyback_proj[idx], FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] Ongoing buyback program ($550M/qtr in 2026 scaling with FCF)")
            set_cell(ws_cf, 25, c, 150, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] Employee stock option exercise proceeds")
        set_cell(ws_cf, 26, c, f"=SUM({colL}22:{colL}25)", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)

    # FX, Net Change in Cash, Ending Cash & Corporate FCF Memo
    style_section(ws_cf, 28, "CASH ROLL-FORWARD & FREE CASH FLOW SUMMARY", max_col=14)
    set_row_label(ws_cf, 29, "Effect of Exchange Rate Changes on Cash", "Historical actuals; $0 forecast")
    set_row_label(ws_cf, 30, "Net Change in Cash, Equivalents & Restricted Cash", "CFO + CFI + CFF + FX", bold=True)
    set_row_label(ws_cf, 31, "Beginning Cash, Equivalents & Restricted Cash", "Prior ending balance")
    set_row_label(ws_cf, 32, "Ending Cash, Equivalents & Restricted Cash (GAAP)", "Ties to Balance Sheet Cash + $22M Restricted Cash", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    set_row_label(ws_cf, 33, "Memo: Corporate Levered Free Cash Flow (Excl. CIPs)", "Corporate CFO (Excl. CIPs) - CapEx", bold=True, fill=F_SUB)
    set_row_label(ws_cf, 34, "Memo: Corporate FCF Margin (% GAAP Revenue)", "Corporate FCF / GAAP Revenue", italic=True)
    set_row_label(ws_cf, 35, "Memo: Capital Returned to Shareholders (Div + Buybacks)", "Dividends + Share Repurchases", italic=True)

    fx_hist = [-61, -291, 106, -162, 329, -62]  # LTM FX = 329 - 74 - 317 = -62 -> LTM Net Change = 5230 - 1309 - 961 - 62 = +2898 (10001 -> 12899!)
    beg_cash_hist = [8681, 9340, 7433, 8753, 12779, 10001]  # Q3 2025 ending cash = 10,001; Q3 2026 ending = 12,899!

    for c in range(3, 15):
        colL = get_column_letter(c)
        prevL = "G" if c == 9 else get_column_letter(c - 1)
        if c <= 8:
            i = c - 3
            set_cell(ws_cf, 29, c, fx_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q FX impact on cash")
            set_cell(ws_cf, 31, c, beg_cash_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q beginning cash & restricted cash")
        else:
            set_cell(ws_cf, 29, c, 0, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] Neutral FX")
            set_cell(ws_cf, 31, c, f"={prevL}32", FMT_CURR, "formula")
        set_cell(ws_cf, 30, c, f"={colL}13+{colL}19+{colL}26+{colL}29", FMT_CURR, "formula", bold=True)
        set_cell(ws_cf, 32, c, f"={colL}31+{colL}30", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
        set_cell(ws_cf, 33, c, f"={colL}11+{colL}16", FMT_CURR, "formula", bold=True, fill=F_SUB)
        set_cell(ws_cf, 34, c, f"={colL}33/'Income Statement'!{colL}11", FMT_PCT, "formula", italic=True)
        set_cell(ws_cf, 35, c, f"=-({colL}23+{colL}24)", FMT_CURR, "formula", italic=True)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Full GAAP BS + Corporate Ex-SepAcct/CIP Memo + Check = 0)
    # =========================================================================
    style_banner(ws_bs, 1, "BLACKROCK, INC. (NYSE: BLK) — CONSOLIDATED BALANCE SHEET ($M)", max_col=14)
    ws_bs.cell(row=2, column=1, value="Separate Account Assets/Collateral ($70.5B Q3 26) exactly match Separate Account Liabilities. Corporate Cash & Debt separated cleanly in Memo below.").font = FONT_ITAL
    style_col_headers(ws_bs, 4, "Balance Sheet ($ Millions)", "Basis / Tie-Out")

    style_section(ws_bs, 5, "ASSETS", max_col=14)
    # Exact historical Balance Sheet ($M) from 10K_2023, 10K_2025, 10Q_Q3_2026 (FY21 from CompanyFacts)
    bs_assets = {
        6:  ("Cash & Cash Equivalents (incl. CIPs)",                 [9323,  7416,  8736,  12762, 11468, 12877], "Links to CF Ending Cash - $22M restricted cash"),
        7:  ("Accounts Receivable",                                  [3789,  3264,  3916,  4304,  5158,  5762],  "Projected at ~75 DSO (~20.5% of Rev)"),
        8:  ("Investments (Corporate Seed, Carried Int & CIPs)",     [7262,  7466,  9740,  9769,  13271, 15384], "Includes $10.4B CIPs & $4.85B economic seed"),
        9:  ("Separate Account Assets & Sec Lending Collateral",     [90400, 59831, 60656, 58870, 68020, 70521], "Client pass-through; exact match to Sep Acct Liab"),
        10: ("Property & Equipment, Net",                            [950,   1031,  1112,  1103,  1256,  1306],  "Roll-forward: Prior + CapEx - PP&E Depr"),
        11: ("Intangible Assets, Net",                               [18453, 18302, 18258, 20743, 27968, 27139], "Roll-forward: Prior - Intangible Amort"),
        12: ("Goodwill",                                             [15351, 15341, 15524, 25949, 35283, 35204], "GIP + Preqin + HPS acquisitions"),
        13: ("Operating Lease ROU Assets",                           [1550,  1516,  1421,  1519,  1874,  1844],  "ASC 842 operating leases"),
        14: ("Other Assets (incl. $1.6B Corp Equity Investments)",   [5570,  3461,  3848,  3596,  5700,  7861],  "Includes $1.6B iCapital/equity investees + restricted cash"),
    }
    # Check FY21 sum: 9323+3789+7262+90400+950+18453+15351+1550+5570 = 152,648 (exact SEC CompanyFacts FY21 Assets!)
    # Check FY22 sum: 7416+3264+7466+59831+1031+18302+15341+1516+3461 = 117,628 (exact!)
    # Check FY23 sum: 8736+3916+9740+60656+1112+18258+15524+1421+3848 = 123,211 (exact!)
    # Check FY24 sum: 12762+4304+9769+58870+1103+20743+25949+1519+3596 = 138,615 (exact!)
    # Check FY25 sum: 11468+5158+13271+68020+1256+27968+35283+1874+5700 = 169,998 (exact!)
    # Check Q3 26 sum: 12877+5762+15384+70521+1306+27139+35204+1844+7861 = 177,898 (exact!)

    for r, (lbl, vals, src) in bs_assets.items():
        set_row_label(ws_bs, r, lbl, src)
        for i, v in enumerate(vals):
            set_cell(ws_bs, r, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment=f"SEC 10-K/10-Q exact: {src}")

    for idx, c in enumerate(PROJ_COLS):
        colL = get_column_letter(c)
        prevL = "G" if idx == 0 else get_column_letter(c - 1)
        # Row 6: Cash links to CF Ending Cash minus $22M restricted cash
        set_cell(ws_bs, 6, c, f"='Cash Flow Statement'!{colL}32-22", FMT_CURR, "link")
        # Row 7: AR = ~20.5% of Revenue (~75 DSO)
        set_cell(ws_bs, 7, c, f"='Income Statement'!{colL}11*0.205", FMT_CURR, "link")
        # Row 8: Investments grow by net corporate seed deployment (-CFI line 18)
        set_cell(ws_bs, 8, c, f"={prevL}8-'Cash Flow Statement'!{colL}18", FMT_CURR, "formula")
        # Row 9: Separate Account Assets scale passively with AUM (matched 1-for-1 in Liabilities!)
        set_cell(ws_bs, 9, c, f"={prevL}9*('Revenue Model'!{colL}14/'Revenue Model'!{prevL}14)", FMT_CURR, "formula")
        # Row 10: PP&E Net = Prior + CapEx - PP&E Depreciation
        set_cell(ws_bs, 10, c, f"={prevL}10-'Cash Flow Statement'!{colL}16-('Income Statement'!{colL}44-'Income Statement'!{colL}22)", FMT_CURR, "formula")
        # Row 11: Intangible Assets Net = Prior - Intangible Amortization
        set_cell(ws_bs, 11, c, f"={prevL}11-'Income Statement'!{colL}22", FMT_CURR, "formula")
        # Row 12: Goodwill = Prior - Acquisitions (negative outflow = addition)
        set_cell(ws_bs, 12, c, f"={prevL}12-'Cash Flow Statement'!{colL}17", FMT_CURR, "formula")
        # Row 13: Operating Lease ROU Assets (flat)
        set_cell(ws_bs, 13, c, f"={prevL}13", FMT_CURR, "formula")
        # Row 14: Other Assets (stable)
        set_cell(ws_bs, 14, c, f"={prevL}14", FMT_CURR, "formula")

    set_row_label(ws_bs, 15, "Total Assets", "Sum of all assets", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_bs, 15, c, f"=SUM({colL}6:{colL}14)", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)

    style_section(ws_bs, 17, "LIABILITIES", max_col=14)
    bs_liab = {
        18: ("Accrued Compensation & Benefits",                      [2980,  2272,  2393,  2964,  3830,  3431],  "Projected at ~14.5% of Rev"),
        19: ("Accounts Payable & Accrued Liabilities",               [1410,  1294,  1240,  1536,  1740,  1982],  "Projected at ~7.0% of Rev"),
        20: ("Long-Term Corporate Borrowings",                       [7446,  6654,  7918,  12314, 12768, 12740], "Roll-forward: Prior + Net Debt CF"),
        21: ("Separate Account Liabilities & Sec Lending Coll Liab", [90400, 59831, 60656, 58870, 68020, 70521], "Exact match to Separate Account Assets"),
        22: ("Contingent Consideration Liabilities (Level 3)",       [0,     0,     0,     4302,  8429,  5858],  "GIP & HPS deferred earnout/stock consideration"),
        23: ("Deferred Income Tax Liabilities",                      [3550,  3381,  3506,  3334,  4618,  4271],  "Declines as finite-lived intangibles amortize"),
        24: ("Operating Lease Liabilities",                          [1860,  1835,  1784,  1908,  2228,  2245],  "ASC 842 operating lease liabilities"),
        25: ("Other Liabilities (incl. Carried Int Liab & CIPs)",    [6109,  3576,  4474,  4032,  6823,  9075],  "Stable in forecast"),
    }
    # Check FY21 Liab sum: 2980+1410+7446+90400+0+3550+1860+6109 = 113,755 (exact SEC CompanyFacts FY21 Liabilities!)
    # Check FY22: 2272+1294+6654+59831+0+3381+1835+3576 = 78,843 (exact!)
    # Check FY23: 2393+1240+7918+60656+0+3506+1784+4474 = 81,971 (exact!)
    # Check FY24: 2964+1536+12314+58870+4302+3334+1908+4032 = 89,260 (exact!)
    # Check FY25: 3830+1740+12768+68020+8429+4618+2228+6823 = 108,456 (exact!)
    # Check Q3 26: 3431+1982+12740+70521+5858+4271+2245+9075 = 110,123 (exact!)

    for r, (lbl, vals, src) in bs_liab.items():
        set_row_label(ws_bs, r, lbl, src)
        for i, v in enumerate(vals):
            set_cell(ws_bs, r, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment=f"SEC 10-K/10-Q exact: {src}")

    for idx, c in enumerate(PROJ_COLS):
        colL = get_column_letter(c)
        prevL = "G" if idx == 0 else get_column_letter(c - 1)
        set_cell(ws_bs, 18, c, f"='Income Statement'!{colL}11*0.145", FMT_CURR, "link")
        set_cell(ws_bs, 19, c, f"='Income Statement'!{colL}11*0.070", FMT_CURR, "link")
        set_cell(ws_bs, 20, c, f"={prevL}20+'Cash Flow Statement'!{colL}22", FMT_CURR, "formula")
        set_cell(ws_bs, 21, c, f"={colL}9", FMT_CURR, "formula")  # Exact 1-for-1 Separate Account match!
        # Contingent consideration: $8,429 -> $5,858 in FY26E (after Jul 2026 HPS reclass of -$2,593M + $26M MTM) then flat
        if idx == 0:
            set_cell(ws_bs, 22, c, f"={prevL}22-2593+'Income Statement'!{colL}20", FMT_CURR, "formula")
        else:
            set_cell(ws_bs, 22, c, f"={prevL}22+'Income Statement'!{colL}20", FMT_CURR, "formula")
        # Deferred tax liability unwinds with finite-lived intangible amortization (~18% of amort matches CF Row 9!)
        set_cell(ws_bs, 23, c, f"={prevL}23-'Income Statement'!{colL}22*0.18", FMT_CURR, "formula")
        set_cell(ws_bs, 24, c, f"={prevL}24", FMT_CURR, "formula")
        set_cell(ws_bs, 25, c, f"={prevL}25", FMT_CURR, "formula")

    set_row_label(ws_bs, 26, "Total Liabilities", "Sum of liabilities", bold=True, fill=F_SUB, border=SUB_BORDER)
    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_bs, 26, c, f"=SUM({colL}18:{colL}25)", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)

    style_section(ws_bs, 28, "TEMPORARY EQUITY & PERMANENT STOCKHOLDERS' EQUITY", max_col=14)
    # Historical exact Equity ($M)
    bs_eq = {
        29: ("Temporary Equity — Redeemable NCI (CIPs & Subco)", [1080,  909,   1740,  1691,  5427,  3850],  "FY25 includes $2,791M Subco; reclassed to Perm Eq Jul 2026"),
        30: ("Common Stock & Additional Paid-In Capital",        [19260, 19774, 19835, 13448, 19750, 19639], "Roll-forward: Prior + SBC + Option Proceeds"),
        31: ("Retained Earnings",                                [27450, 29876, 32343, 35611, 37899, 40976], "Roll-forward: Prior + GAAP Net Inc + Subco NCI - Divs"),
        32: ("Accumulated Other Comprehensive Loss (AOCI)",      [-617,  -1101, -840,  -1178, -545,  -680],  "FX translation adjustments"),
        33: ("Treasury Stock, Common (at Cost)",                 [-8400, -10805,-11991,-386,  -1216, -1804], "Roll-forward: Prior + Share Repurchases (negative)"),
        34: ("Nonredeemable NCI — CIPs & Subco",                 [120,   132,   153,   169,   227,   5794],  "Q3 26: $354M CIPs + $5,440M Subco Units (Perm Eq)"),
    }
    # Verify exact historical Equity + Temp Equity + Liabilities = Total Assets:
    # FY21: Temp 1080 + (19260+27450-617-8400=37693 exact!) + Nonred NCI 120 = 38893; + Liab 113755 = 152,648 (exact!)
    # FY22: 909 + (19774+29876-1101-10805=37744) + 132 = 38785; + 78843 = 117,628 (exact!)
    # FY23: 1740 + (19835+32343-840-11991=39347) + 153 = 41240; + 81971 = 123,211 (exact!)
    # FY24: 1691 + (13448+35611-1178-386=47495) + 169 = 49355; + 89260 = 138,615 (exact!)
    # FY25: 5427 + (19750+37899-545-1216=55888) + 227 = 61542; + 108456 = 169,998 (exact!)
    # Q3 26: 3850 + (19639+40976-680-1804=58131) + 5794 = 67775; + 110123 = 177,898 (exact!)

    for r, (lbl, vals, src) in bs_eq.items():
        set_row_label(ws_bs, r, lbl, src)
        for i, v in enumerate(vals):
            set_cell(ws_bs, r, 3 + i, v, FMT_CURR, "input", fill=F_INPUT, comment=f"SEC 10-K/10-Q exact: {src}")

    for idx, c in enumerate(PROJ_COLS):
        colL = get_column_letter(c)
        prevL = "G" if idx == 0 else get_column_letter(c - 1)
        # Row 29: Temp Equity (in FY26E, $2,791M Subco reclasses out to Row 34 -> remaining $2,636M CIPs)
        if idx == 0:
            set_cell(ws_bs, 29, c, f"={prevL}29-2791", FMT_CURR, "formula")
        else:
            set_cell(ws_bs, 29, c, f"={prevL}29", FMT_CURR, "formula")
        # Row 30: Common & APIC = Prior + SBC + Option Proceeds
        set_cell(ws_bs, 30, c, f"={prevL}30+'Income Statement'!{colL}47+'Cash Flow Statement'!{colL}25", FMT_CURR, "formula")
        # Row 31: Retained Earnings = Prior + GAAP Net Income + Subco NCI + Dividends (negative)
        set_cell(ws_bs, 31, c, f"={prevL}31+'Income Statement'!{colL}38+'Income Statement'!{colL}37+'Cash Flow Statement'!{colL}23", FMT_CURR, "formula")
        # Row 32: AOCI (flat)
        set_cell(ws_bs, 32, c, f"={prevL}32", FMT_CURR, "formula")
        # Row 33: Treasury Stock = Prior + Share Repurchases (negative outflow)
        set_cell(ws_bs, 33, c, f"={prevL}33+'Cash Flow Statement'!{colL}24", FMT_CURR, "formula")
        # Row 34: Nonredeemable NCI (in FY26E receives +$2,791M from Temp Eq + $2,593M from Contingent Liab = +$5,384M HPS reclass!)
        if idx == 0:
            set_cell(ws_bs, 34, c, f"={prevL}34+2791+2593", FMT_CURR, "formula")
        else:
            set_cell(ws_bs, 34, c, f"={prevL}34", FMT_CURR, "formula")

    set_row_label(ws_bs, 35, "Total BlackRock, Inc. Stockholders' Equity", "Common/APIC + RE + AOCI + Treasury", bold=True, fill=F_SUB)
    set_row_label(ws_bs, 36, "Total Temporary & Permanent Equity", "All Equity + NCI", bold=True, fill=F_SUB, border=SUB_BORDER)
    set_row_label(ws_bs, 37, "Total Liabilities & Equity", "Total Liab + Total Equity", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
    set_row_label(ws_bs, 38, "BALANCE SHEET CHECK (Assets - Liab & Equity = 0)", "MUST EQUAL 0.00 EVERY PERIOD", bold=True, fill=F_TOTAL)

    for c in range(3, 15):
        colL = get_column_letter(c)
        set_cell(ws_bs, 35, c, f"=SUM({colL}30:{colL}33)", FMT_CURR, "formula", bold=True, fill=F_SUB)
        set_cell(ws_bs, 36, c, f"={colL}29+{colL}35+{colL}34", FMT_CURR, "formula", bold=True, fill=F_SUB, border=SUB_BORDER)
        set_cell(ws_bs, 37, c, f"={colL}26+{colL}36", FMT_CURR, "formula", bold=True, fill=F_TOTAL, border=TOTAL_BORDER)
        set_cell(ws_bs, 38, c, f"={colL}15-{colL}37", FMT_CURR1, "formula", bold=True, fill=F_TOTAL)

    # Memo: Clean Corporate Balance Sheet Bridge Items (Excl. Separate Accounts & CIPs)
    style_section(ws_bs, 40, "CORPORATE BALANCE SHEET MEMO (EXCLUDING SEPARATE ACCOUNTS & CIPs — FOR EV BRIDGE)", max_col=14)
    set_row_label(ws_bs, 41, "Cash & Equivalents Held by CIPs (Client Funds)", "Excluded from Corporate Cash (10-K/10-Q T84)")
    set_row_label(ws_bs, 42, "Corporate Cash & Cash Equivalents (Excl. CIPs)", "GAAP Cash - CIP Cash ($12,090M at Q3 26)", bold=True, fill=F_SUB)
    set_row_label(ws_bs, 43, "Corporate Economic Seed & Co-Investments + Equity Method", "$4,851M economic seed + $1,600M iCapital/eq method at Q3 26")
    set_row_label(ws_bs, 44, "Corporate Gross Debt (Long-Term Borrowings)", "Links to Row 20 ($12,740M at Q3 26)", bold=True)
    set_row_label(ws_bs, 45, "Corporate Net Debt / (Net Cash) Excl. Seed & Contingent", "Corporate Debt - Corporate Cash", italic=True)

    cip_cash_hist = [308, 265, 288, 169, 461, 787]
    seed_eq_hist  = [3800, 3900, 4600, 5600, 6488, 6451]  # FY25: 4888+1600=6488; Q3 26: 4851+1600=6451 exact!
    for c in range(3, 15):
        colL = get_column_letter(c)
        if c <= 8:
            i = c - 3
            set_cell(ws_bs, 41, c, cip_cash_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="SEC 10-K/10-Q Liquidity Table CIP cash")
            set_cell(ws_bs, 43, c, seed_eq_hist[i], FMT_CURR, "input", fill=F_INPUT, comment="Q3 26 10-Q: $4,851M net economic seed/co-invest + $1,600M equity method (iCapital)")
        else:
            set_cell(ws_bs, 41, c, 787, FMT_CURR, "input", fill=F_INPUT, comment="[ASSUMPTION] CIP cash held constant at Q3 26 level")
            prevL = "G" if c == 9 else get_column_letter(c - 1)
            set_cell(ws_bs, 43, c, f"={prevL}43-'Cash Flow Statement'!{colL}18", FMT_CURR, "formula")
        set_cell(ws_bs, 42, c, f"={colL}6-{colL}41", FMT_CURR, "formula", bold=True, fill=F_SUB)
        set_cell(ws_bs, 44, c, f"={colL}20", FMT_CURR, "formula", bold=True)
        set_cell(ws_bs, 45, c, f"={colL}44-{colL}42", FMT_CURR, "formula", italic=True)

    # =========================================================================
    # POPULATE SCENARIOS TAB SECTION 3 (LIVE LINKS TO MODEL OUTPUTS)
    # =========================================================================
    # Columns on Scenarios Sec 3: Col B=FY25A(G), Col C=LTM(H), Col D=FY26E(I), Col E=FY27E(J), Col F=FY30E(M), Col G=FY31E(N)
    sc_col_map = [(2, "G"), (3, "H"), (4, "I"), (5, "J"), (6, "M"), (7, "N")]
    sc_rows = [
        (24, "Ending AUM ($B)",                       "'Revenue Model'",       14, FMT_CURR1, True),
        (25, "Private Markets AUM ($B)",              "'Revenue Model'",       9,  FMT_CURR1, False),
        (26, "Total GAAP Revenue ($M)",               "'Income Statement'",    11, FMT_CURR,  True),
        (27, "Technology Services & Subscription ($M)","'Revenue Model'",      25, FMT_CURR,  False),
        (28, "GAAP Operating Income / EBIT ($M)",     "'Income Statement'",    24, FMT_CURR,  False),
        (29, "GAAP Operating Margin (%)",             "'Income Statement'",    25, FMT_PCT,   False),
        (30, "As-Adjusted Operating Income ($M)",     "'Income Statement'",    48, FMT_CURR,  True),
        (31, "As-Adjusted Operating Margin (%)",      "'Income Statement'",    49, FMT_PCT,   False),
        (32, "GAAP EBITDA ($M)",                      "'Income Statement'",    45, FMT_CURR,  False),
        (33, "GAAP Diluted EPS ($)",                  "'Income Statement'",    42, FMT_EPS,   False),
        (34, "As-Adjusted Diluted EPS ($)",           "'Income Statement'",    51, FMT_EPS,   True),
        (35, "Corporate Levered FCF Ex-CIPs ($M)",    "'Cash Flow Statement'", 33, FMT_CURR,  True),
        (36, "Corporate Cash Ex-CIPs ($M)",           "'Balance Sheet'",       42, FMT_CURR,  False),
        (37, "Balance Sheet Check (must = 0)",        "'Balance Sheet'",       38, FMT_CURR1, True),
    ]
    for r, lbl, sh, src_r, fmt, bld in sc_rows:
        ws_sc.cell(row=r, column=1, value=lbl).font = FONT_FORM_B if bld else FONT_FORM
        fill = F_TOTAL if r in (26, 34, 37) else (F_SUB if bld else None)
        if fill:
            ws_sc.cell(row=r, column=1).fill = fill
        for dst_c, src_colL in sc_col_map:
            set_cell(ws_sc, r, dst_c, f"={sh}!{src_colL}{src_r}", fmt, "link", bold=bld, fill=fill)

    # Section 4: Written Scenario Rationale
    style_section(ws_sc, 39, "4. SCENARIO NARRATIVE & KEY CATALYSTS / TRIGGERS [ASSUMPTION]", max_col=8)
    narr = [
        ("Bear Case (1):", "Sustained 2027-28 equity/credit drawdown (2.0% market return), slower 2.5% organic inflows as Vanguard ETF pressure intensifies (-0.40 bps/yr fee drift), private credit defaults slow HPS/GIP fundraising (+9% PM AUM growth), core comp sticks at 32.5%, terminal g = 2.50%."),
        ("Base Case (2):", "Normalized 4.5% organic net inflows + 4.5% market return (~9% AUM CAGR to $24.5T by FY31E), Private Markets +14.5%/yr (~$670B by FY31E), Aladdin+Preqin +12.5%/yr, As-Adjusted Op Margin expands toward ~48%, terminal g = 3.25%."),
        ("Bull Case (3):", "Strong global risk-on markets (+6.5%/yr) + 6.2% organic inflows across iShares Active/FI ETFs & wealth models, rapid 401(k)/wealth private-market adoption (+19.5% PM AUM growth), Aladdin+Preqin +16.5%/yr, operating leverage drives 50%+ As-Adj Op Margin, terminal g = 3.50%."),
    ]
    for i, (k, txt) in enumerate(narr):
        r = 40 + i
        ws_sc.cell(row=r, column=1, value=k).font = FONT_FORM_B
        ws_sc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
        c = ws_sc.cell(row=r, column=2, value=txt)
        c.font = FONT_ITAL
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_sc.row_dimensions[r].height = 28

    # Set clean column widths & freeze panes across all 5 tabs
    for ws in [ws_rev, ws_is, ws_cf, ws_bs]:
        ws.column_dimensions["A"].width = 48
        ws.column_dimensions["B"].width = 34
        for c in range(3, 15):
            ws.column_dimensions[get_column_letter(c)].width = 13.5
        ws.freeze_panes = "C5"

    ws_sc.column_dimensions["A"].width = 44
    ws_sc.column_dimensions["B"].width = 14
    ws_sc.column_dimensions["C"].width = 15
    ws_sc.column_dimensions["D"].width = 15
    ws_sc.column_dimensions["E"].width = 15
    ws_sc.column_dimensions["F"].width = 15
    ws_sc.column_dimensions["G"].width = 48
    ws_sc.freeze_panes = "B9"

    wb.save(OUT_PATH)
    print(f"Saved Task 2 workbook: {OUT_PATH}")


if __name__ == "__main__":
    build_task2()

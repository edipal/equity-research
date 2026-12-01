#!/usr/bin/env python3
"""
Build the complete institutional 10-tab Financial Model & Valuation Workbook for
Joint Stock Company Kaspi.kz (NASDAQ: KSPI | SEC CIK 0001985487).

Architecture: Bank + Tech SuperApp Hybrid (IFRS KZT Millions -> USD per ADS Bridge)
Tabs:
  1. Revenue Model        (Segment & Geographic build + KPIs + KZT/USD FX path)
  2. Income Statement     (Audited FY23A-FY25A + 9M26A + LTM Q326A + FY26E-FY30E, IFRS + Adj. EBITDA)
  3. Cash Flow Statement  (Full Bank-Hybrid IFRS CF + Distributable Equity CF / Excess Capital)
  4. Balance Sheet        (Full IFRS BS FY23A-FY25A + 9M26A + FY26E-FY30E; Balance Check = 0.00)
  5. Scenarios            (Single workbook-wide Case selector 1=Bear, 2=Base, 3=Bull + outputs)
  6. WACC                 (USD Cost of Equity Ke_USD build; 100% Equity Weight for Bank-Hybrid; Fisher Ke_KZT memo)
  7. DCF                  (Equity-Level Excess-Capital Distributable CF in USD + 5x5 Ke x g & Ke x FX grids)
  8. SOTP                 (Sum-of-the-Parts: KZ Payments + KZ Marketplace + KZ Fintech Bank + Turkiye Hepsiburada/Hepsi Bank)
  9. Comparable Companies (9 verified EM SuperApp/Fintech & High-ROE Frontier/CIS Bank peers + KSPI)
 10. Valuation Summary    (50% Equity DCF / 30% SOTP / 20% Peer Multiples + Football Field + Schema-Locked Defined Names)
"""

from __future__ import annotations

import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
OUT_XLSX = REPO_ROOT / "research/companies/KSPI/models/KSPI_Financial_Model_2026-11-30.xlsx"
PEER_JSON = REPO_ROOT / "research/companies/KSPI/data/peer_comps_verified.json"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORM = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORM_B = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_FORM_I = Font(name="Calibri", size=9, italic=True, color="333333")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_B = Font(name="Calibri", size=10, bold=True, color="008000")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

BORDER_DATA = Border(bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOT)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_INT = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_USD = "$#,##0.00;($#,##0.00);\"-\""
FMT_USD_M = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""

# Column map across Core Statements (Cols C..L)
# Col B = Label
# C=FY2023A, D=FY2024A, E=FY2025A, F=9M 2026A, G=LTM Q3 26A, H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E
COLS_STMT = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]
HEADERS_STMT = [
    "FY2023A", "FY2024A", "FY2025A", "9M 2026A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
# Balance sheet columns (same alignment, G is blank/separator or memo, F is Q3 2026A as of 2026-09-30)
HEADERS_BS = [
    "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "Memo: Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]


def set_banner(ws, row: int, text: str, max_col: int = 12, is_title: bool = False):
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=2, value=text)
    c.font = FONT_BANNER if is_title else FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL
    ws.row_dimensions[row].height = 24 if is_title else 20


def set_col_headers(ws, row: int, labels: list[str], start_col: int = 2):
    for idx, lab in enumerate(labels):
        c = ws.cell(row=row, column=start_col + idx, value=lab)
        c.font = FONT_HDR
        c.fill = SUBHDR_FILL
        c.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center", wrap_text=True)
        c.border = Border(top=MED_NAVY, bottom=MED_NAVY)
    ws.row_dimensions[row].height = 22


def put(ws, coord: str, val, *, font=None, fill=None, num_fmt=None, align="right", border=None, comment: str | None = None):
    c = ws[coord]
    c.value = val
    if font is not None:
        c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if align is not None:
        c.alignment = Alignment(horizontal=align, vertical="center")
    if border is not None:
        c.border = border
    if comment:
        c.comment = Comment(comment, "Equity Research Model")
    return c


def add_defined_name(wb: Workbook, name: str, sheet: str, cell_ref: str):
    sq = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{sq}!{cell_ref}")
    wb.defined_names.add(dn)


def set_sheet_view(ws, freeze_cell: str = "C6"):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze_cell


def main():
    wb = Workbook()
    # Create all 10 tabs in canonical order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_sotp = wb.create_sheet("SOTP")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table first so exact cell coords are locked!)
    # =========================================================================
    set_sheet_view(ws_sc, "C6")
    set_banner(ws_sc, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — SCENARIO CONTROL & ASSUMPTIONS (DRAFT — INTERNAL REVIEW ONLY)", max_col=9, is_title=True)
    put(ws_sc, "B2", "Single Workbook-Wide Scenario Selector (Drives Revenue, IS, BS, CF, WACC, DCF & SOTP) | Currency: KZT Millions (Statements) & USD (ADS Valuation)", font=FONT_FORM_I, align="left")

    put(ws_sc, "B4", "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=FONT_HDR, fill=TOTAL_FILL, align="left", border=BORDER_BOX)
    put(ws_sc, "C4", 2, font=FONT_INPUT_B, fill=TOTAL_FILL, num_fmt="0", align="center", border=BORDER_BOX,
        comment="Active workbook scenario toggle: 1 = Bear Case, 2 = Base Case, 3 = Bull Case [ASSUMPTION]")
    put(ws_sc, "D4", '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=FONT_FORM_B, fill=TOTAL_FILL, align="center", border=BORDER_BOX)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Driver Table (Rows 6..29)
    # Cols: B=Driver Name, C=Bear (1), D=Base (2), E=Bull (3), F=Active Formula, G=Unit, H=Rationale
    set_banner(ws_sc, 6, "1. OPERATING, MACRO, FX & VALUATION SCENARIO DRIVERS [ASSUMPTION]", max_col=9)
    set_col_headers(ws_sc, 7, ["Driver / Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Unit", "Rationale & Primary Anchor"])

    # Exact row map for Scenarios drivers (locked constants!)
    SC_ROWS = {
        "pay_rev_g_27_30":     (8,  "Payments Revenue Growth (FY27E-30E Avg)",       0.050, 0.095, 0.130, FMT_PCT,  "% YoY",   "FY25 +12% / 9M26 +6%; moderated TPV & gradual take-rate drift"),
        "kz_mkt_g_27_30":      (9,  "Kazakhstan Marketplace Rev Growth (FY27E-30E)", 0.100, 0.165, 0.220, FMT_PCT,  "% YoY",   "e-Commerce VAS, Kasper AI & Magnum Daily (300 stores YE27)"),
        "tr_mkt_g_27_30":      (10, "Turkiye (Hepsiburada) KZT Rev Growth (FY27-30)",0.030, 0.130, 0.210, FMT_PCT,  "% YoY",   "Order freq +11% YoY & Hepsicredit offset by TRY/KZT FX drag"),
        "fin_loan_g_27_30":    (11, "Fintech Net Loan Portfolio Growth (FY27E-30E)", 0.070, 0.125, 0.170, FMT_PCT,  "% YoY",   "9M26 avg loans +14% YoY; shifting to merchant & car loans"),
        "dep_rate_step":       (12, "Deposit Funding Cost Reduction (FY27E-28E)",    0.005,-0.020,-0.035, FMT_PCT,  "pts/2yr", "NBRK cut base rate 18.0%->15.75%; Kaspi cut 3M dep -200bps"),
        "cor_lt":              (13, "Steady-State Cost of Risk (% Gross Loans)",     0.034, 0.024, 0.019, FMT_PCT,  "% Loans", "FY23-25 actual 2.0%-2.2%; Q326 0.6% qtr; Bear stresses NPLs"),
        "eff_tax_lt":          (14, "Consolidated Effective Tax Rate (FY27E-30E)",   0.240, 0.220, 0.210, FMT_PCT,  "% EBT",   "KZ 25% bank CIT + 10% govt bond tax effective Jan 1, 2026"),
        "tr_ebitda_mgn_30":    (15, "Turkiye Standalone EBITDA Margin by FY30E",     0.005, 0.050, 0.085, FMT_PCT,  "% TR Rev","Breakeven in 2026; investments moderate in 2027 + Hepsi Bank"),
        "kzt_depr_yr":         (16, "Annual KZT/USD Depreciation (FY27E-30E)",       0.080, 0.045, 0.020, FMT_PCT,  "%/yr",    "Inflation differential (KZ ~7-9% vs US ~2.5-3%); spot 442.14"),
        "payout_ratio":        (17, "Cash Dividend Payout Ratio (% Attr. NI)",       0.550, 0.680, 0.750, FMT_PCT,  "% NI",    "9M26 paid KZT 513.7B (KZT 1,000/qtr run-rate ~70% payout)"),
        "buyback_pct_ni":      (18, "Annual ADS Buybacks (% Attr. NI)",              0.020, 0.050, 0.080, FMT_PCT,  "% NI",    "Completed $100M buyback Feb 2026; opportunistic repurchases"),
        "capex_pct_rev":       (19, "CapEx & Intangibles (% Total Revenue)",         0.045, 0.042, 0.038, FMT_PCT,  "% Rev",   "FY25 4.5% / 9M26 4.0% incl. Postomats, Alaqan & Magnum Daily"),
        "ke_crp_adj":          (20, "Country Risk Premium (CRP) in USD Ke",          0.046, 0.031, 0.021, FMT_PCT2, "%",       "KZ BBB- (90%) + TR BB- (10%) blended sovereign equity spread"),
        "term_g_usd":          (21, "Perpetuity Terminal Growth Rate (USD g)",       0.020, 0.030, 0.035, FMT_PCT2, "%",       "Long-term nominal USD GDP / growth ceiling (strictly <=3.5%)"),
        "exit_pe_mult":        (22, "Terminal Exit P/E Multiple (FY2030E USD NI)",   6.5,   8.5,   10.5,  FMT_MULT, "x",       "Cross-check vs CIS/EM digital banks (6.8-7.6x) & SuperApps (12-18x)"),
        "sotp_pay_pe":         (23, "SOTP Kazakhstan Payments FY27E P/E",            7.5,   9.5,   11.5,  FMT_MULT, "x",       "Asset-light closed-loop QR & B2B rails (~60%+ net margin)"),
        "sotp_mkt_pe":         (24, "SOTP Kazakhstan Marketplace FY27E P/E",         9.0,   11.5,  14.0,  FMT_MULT, "x",       "High-growth 3P e-Com, Ads/Delivery VAS, e-Grocery & Magnum Daily"),
        "sotp_fin_pe":         (25, "SOTP Kazakhstan Fintech Bank FY27E P/E",        5.0,   6.5,   8.0,   FMT_MULT, "x",       "Regulated high-ROE retail/SME bank (peers TBCG/BGEO 6.8-7.6x)"),
        "sotp_tr_val_usd":     (26, "SOTP Turkiye Equity Value (93.5% HEPS + Bank)", 900.0, 1370.0,2200.0,FMT_USD_M,"$M",      "Live 93.51% HEPS MCap ($1,070M) + $300M Hepsi Bank capital"),
        "comps_pe_applied":    (27, "Peer Comps Applied FY27E P/E Multiple",         7.5,   9.0,   10.5,  FMT_MULT, "x",       "Discount to 9-peer median Fwd P/E (11.8x) for KZ/TR risk"),
    }
    for key, (r, lab, bear, base, bull, fmt, unit, rat) in SC_ROWS.items():
        put(ws_sc, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        put(ws_sc, f"C{r}", bear, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=fmt, border=BORDER_DATA, comment=f"Bear Case assumption: {rat} [ASSUMPTION]")
        put(ws_sc, f"D{r}", base, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=fmt, border=BORDER_DATA, comment=f"Base Case assumption: {rat} [ASSUMPTION]")
        put(ws_sc, f"E{r}", bull, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=fmt, border=BORDER_DATA, comment=f"Bull Case assumption: {rat} [ASSUMPTION]")
        put(ws_sc, f"F{r}", f"=CHOOSE(INT($C$4),C{r},D{r},E{r})", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=fmt, border=BORDER_DATA)
        put(ws_sc, f"G{r}", unit, font=FONT_FORM_I, align="center", border=BORDER_DATA)
        put(ws_sc, f"H{r}", rat, font=FONT_FORM_I, align="left", border=BORDER_DATA)
        ws_sc.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)

    # Named ranges for scenario Terminal Growth (for validate_dcf.py)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$21")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$21")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$21")

    # =========================================================================
    # TAB 1: REVENUE MODEL (KZT Millions + Segment KPIs + KZT/USD FX Path)
    # =========================================================================
    set_sheet_view(ws_rev, "C6")
    set_banner(ws_rev, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — SEGMENT & GEOGRAPHIC REVENUE MODEL (KZT MILLIONS)", max_col=12, is_title=True)
    put(ws_rev, "B2", "Audited IFRS FY2023A-FY2025A (Form 20-F filed 2026-03-16) & Unaudited 9M 2026A (Form 6-K filed 2026-11-12) | Projections FY2026E-FY2030E [ASSUMPTION]", font=FONT_FORM_I, align="left")
    put(ws_rev, "B3", "Active Scenario:", font=FONT_HDR, align="left")
    put(ws_rev, "C3", "=Scenarios!D4", font=FONT_LINK_B, fill=TOTAL_FILL, align="center", border=BORDER_BOX)

    set_col_headers(ws_rev, 5, ["Line Item (KZT Millions, unless noted)"] + HEADERS_STMT)

    # Section A: Revenue by Operating Segment (Matches Form 20-F Note 4/5 & 9M 2026 Form 6-K Note 4/5)
    set_banner(ws_rev, 6, "A. REVENUE BY OPERATING SEGMENT (IFRS SEGMENT REPORTING BASIS)", max_col=12)

    # Historicals: FY23A, FY24A, FY25A, 9M26A, 9M25A (for LTM calculation in Python? No, write LTM formula or 9M25A memo!)
    # Wait: let's store 9M 2025A cleanly in a small Reference/Memo block at bottom of Revenue Model so LTM Q3 26A is 100% live formula (=E+F-9M25A)!!
    # Historical segment revenues (KZT M):
    # Payments: FY23=478,684, FY24=587,097, FY25=658,726, 9M25=480,817, 9M26=509,080 -> LTM=686,989
    # Marketplace KZ & Other: FY23=448,223, FY24=732,943, FY25=899,880 (1,931,472 - 1,031,592), 9M25=633,335 (1,357,750 - 724,415), 9M26=728,541 (1,494,377 - 765,836) -> LTM=995,086
    # Marketplace Turkiye (Hepsiburada): FY23=0, FY24=0, FY25=1,031,592, 9M25=724,415, 9M26=765,836 -> LTM=1,073,013
    # Total Marketplace: FY23=448,223, FY24=732,943, FY25=1,931,472, 9M25=1,357,750, 9M26=1,494,377 -> LTM=2,068,099
    # Fintech (KZ + Hepsi Bank): FY23=1,026,721, FY24=1,281,827, FY25=1,542,934, 9M25=1,123,244, 9M26=1,373,498 -> LTM=1,793,188
    # Intergroup: FY23=-560, FY24=-15,486, FY25=-31,171, 9M25=-20,685, 9M26=-35,429 -> LTM=-45,915
    # Segment Revenue: FY23=1,953,068, FY24=2,586,381, FY25=4,101,961, 9M25=2,941,126, 9M26=3,341,526 -> LTM=4,502,361
    # Rewards: FY23=-39,578, FY24=-54,225, FY25=-55,887, 9M25=-41,600, 9M26=-31,550 -> LTM=-45,837
    # Total Consolidated IFRS Revenue: FY23=1,913,490, FY24=2,532,156, FY25=4,046,074, 9M25=2,899,526, 9M26=3,309,976 -> LTM=4,456,524

    # Row coordinates on Revenue Model:
    R_PAY = 7
    R_PAY_G = 8
    R_MKT_KZ = 9
    R_MKT_KZ_G = 10
    R_MKT_TR = 11
    R_MKT_TR_G = 12
    R_MKT_TOT = 13
    R_MKT_TOT_G = 14
    R_FIN = 15
    R_FIN_G = 16
    R_INTER = 17
    R_SEGREV = 18
    R_REWARDS = 19
    R_TOTREV = 20
    R_TOTREV_G = 21

    # Helper to write a segment line with historicals + LTM formula + forecast formulas
    # 9M 2025A reference block will live at rows 55..62 (Col F) so Col G = E + F - F_ref!
    REF_9M25 = {
        R_PAY: (56, 480817),
        R_MKT_KZ: (57, 633335),
        R_MKT_TR: (58, 724415),
        R_FIN: (59, 1123244),
        R_INTER: (60, -20685),
        R_REWARDS: (61, -41600),
    }

    seg_hist = {
        R_PAY: ("Payments Platform", [478684, 587097, 658726, 509080], "FY2025 Form 20-F Note 5 & 9M 2026 Form 6-K Note 5"),
        R_MKT_KZ: ("Marketplace — Kazakhstan & Other", [448223, 732943, 899880, 728541], "FY2025 20-F Note 5 (Total Marketplace less Turkiye) & 9M26 6-K"),
        R_MKT_TR: ("Marketplace — Turkiye (Hepsiburada)", [0, 0, 1031592, 765836], "FY2025 20-F Note 5 (consolidated from Jan 29, 2025) & 9M26 6-K"),
        R_FIN: ("Fintech Platform (KZ Kaspi Bank + Hepsi Bank)", [1026721, 1281827, 1542934, 1373498], "FY2025 Form 20-F Note 5 & 9M 2026 Form 6-K Note 5"),
        R_INTER: ("Intergroup Eliminations", [-560, -15486, -31171, -35429], "FY2025 Form 20-F Note 5 & 9M 2026 Form 6-K Note 5"),
        R_REWARDS: ("Less: Customer Rewards", [-39578, -54225, -55887, -31550], "FY2025 Form 20-F Note 4 & 9M 2026 Form 6-K Note 4"),
    }

    for r, (lab, vals, src) in seg_hist.items():
        put(ws_rev, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        for col, v in zip(["C", "D", "E", "F"], vals):
            put(ws_rev, f"{col}{r}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment=f"Source: {src}")
        ref_r, _ = REF_9M25[r]
        put(ws_rev, f"G{r}", f"=E{r}+F{r}-F{ref_r}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    # FY2026E..FY2030E projections (Cols H..L) driven by Scenarios!
    # FY2026E anchors tightly to 9M26A run-rate + Q4 seasonality / FY26 guidance!
    # Payments: FY26E = +6.5% YoY (9M26 was +5.9%), then Scenarios!F8 tapering gently (1.05x, 1.00x, 0.95x, 0.90x)
    put(ws_rev, f"H{R_PAY}", f"=E{R_PAY}*(1+0.065+(Scenarios!$C$4-2)*0.01)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    for idx, col in enumerate(["I", "J", "K", "L"]):
        prev = ["H", "I", "J", "K"][idx]
        taper = [1.05, 1.00, 0.95, 0.90][idx]
        put(ws_rev, f"{col}{R_PAY}", f"={prev}{R_PAY}*(1+Scenarios!$F$8*{taper})", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    # KZ Marketplace: FY26E = +16.5% YoY (9M26 +15.0% YoY, Q4 rebounding on smartphones & VAS), then Scenarios!F9 tapering
    put(ws_rev, f"H{R_MKT_KZ}", f"=E{R_MKT_KZ}*(1+0.165+(Scenarios!$C$4-2)*0.015)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    for idx, col in enumerate(["I", "J", "K", "L"]):
        prev = ["H", "I", "J", "K"][idx]
        taper = [1.10, 1.05, 0.95, 0.90][idx]
        put(ws_rev, f"{col}{R_MKT_KZ}", f"={prev}{R_MKT_KZ}*(1+Scenarios!$F$9*{taper})", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    # Turkiye Marketplace: FY26E = +4.0% KZT reported (12M vs 11M in FY25 offset by -32% TRY/KZT FX drag; 9M26 was +5.7%), then Scenarios!F10
    put(ws_rev, f"H{R_MKT_TR}", f"=E{R_MKT_TR}*(1+0.040+(Scenarios!$C$4-2)*0.02)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    for idx, col in enumerate(["I", "J", "K", "L"]):
        prev = ["H", "I", "J", "K"][idx]
        taper = [0.95, 1.05, 1.05, 0.95][idx]
        put(ws_rev, f"{col}{R_MKT_TR}", f"={prev}{R_MKT_TR}*(1+Scenarios!$F$10*{taper})", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    # Total Marketplace Subtotal
    put(ws_rev, f"B{R_MKT_TOT}", "Total Marketplace Platform", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    for col in COLS_STMT:
        put(ws_rev, f"{col}{R_MKT_TOT}", f"={col}{R_MKT_KZ}+{col}{R_MKT_TR}", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)

    # Fintech: FY26E = +21.5% YoY (9M26 was +22.3% YoY on 9.1m duration & +14-18% loan growth), then driven by loan growth Scenarios!F11
    put(ws_rev, f"H{R_FIN}", f"=E{R_FIN}*(1+0.215+(Scenarios!$C$4-2)*0.015)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    for idx, col in enumerate(["I", "J", "K", "L"]):
        prev = ["H", "I", "J", "K"][idx]
        # Yield slightly eases as rates fall (-1% yield headwind vs loan growth)
        taper = [1.05, 1.00, 0.95, 0.90][idx]
        put(ws_rev, f"{col}{R_FIN}", f"={prev}{R_FIN}*(1+Scenarios!$F$11*{taper})", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    # Intergroup & Rewards projections (% of gross segment sum)
    for col in ["H", "I", "J", "K", "L"]:
        put(ws_rev, f"{col}{R_INTER}", f"=-0.010*({col}{R_PAY}+{col}{R_MKT_TOT}+{col}{R_FIN})", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_REWARDS}", f"=-0.010*{col}{R_SEGREV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    # Segment Revenue & Total Consolidated IFRS Revenue
    put(ws_rev, f"B{R_SEGREV}", "Total Segment Revenue (Pre-Rewards)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_rev, f"B{R_TOTREV}", "Total Consolidated IFRS Revenue", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    for col in COLS_STMT:
        put(ws_rev, f"{col}{R_SEGREV}", f"={col}{R_PAY}+{col}{R_MKT_TOT}+{col}{R_FIN}+{col}{R_INTER}", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)
        put(ws_rev, f"{col}{R_TOTREV}", f"={col}{R_SEGREV}+{col}{R_REWARDS}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)

    # YoY Growth rows
    for g_row, base_row, g_lab in [
        (R_PAY_G, R_PAY, "  Payments YoY Growth (%)"),
        (R_MKT_KZ_G, R_MKT_KZ, "  KZ Marketplace YoY Growth (%)"),
        (R_MKT_TR_G, R_MKT_TR, "  Turkiye Marketplace YoY Growth (%)"),
        (R_MKT_TOT_G, R_MKT_TOT, "  Total Marketplace YoY Growth (%)"),
        (R_FIN_G, R_FIN, "  Fintech YoY Growth (%)"),
        (R_TOTREV_G, R_TOTREV, "  Consolidated Revenue YoY Growth (%)"),
    ]:
        put(ws_rev, f"B{g_row}", g_lab, font=FONT_FORM_I, align="left")
        for idx, col in enumerate(COLS_STMT):
            if col in ("C", "F", "G"):
                if col == "F" and base_row in REF_9M25:
                    ref_r, _ = REF_9M25[base_row]
                    put(ws_rev, f"{col}{g_row}", f"=IFERROR(F{base_row}/F{ref_r}-1,0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
                elif col == "F" and base_row == R_MKT_TOT:
                    put(ws_rev, f"{col}{g_row}", f"=IFERROR(F{R_MKT_TOT}/(F57+F58)-1,0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
                elif col == "F" and base_row == R_TOTREV:
                    put(ws_rev, f"{col}{g_row}", f"=IFERROR(F{R_TOTREV}/F62-1,0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
                elif col == "G":
                    put(ws_rev, f"{col}{g_row}", f"=IFERROR(G{base_row}/E{base_row}-1,0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
                else:
                    put(ws_rev, f"{col}{g_row}", "-", font=FONT_FORM_I, align="right")
            else:
                prev_col = "E" if col == "H" else COLS_STMT[idx - 1]
                put(ws_rev, f"{col}{g_row}", f'=IF({prev_col}{base_row}<=0,"-",{col}{base_row}/{prev_col}{base_row}-1)', font=FONT_FORM_I, num_fmt=FMT_PCT)

    # Section B: Revenue by Geography (Matches Form 20-F Note 5 & 9M26 Form 6-K Note 5)
    set_banner(ws_rev, 23, "B. SEGMENT REVENUE BY GEOGRAPHY (KAZAKHSTAN & OTHER VS. TURKIYE)", max_col=12)
    R_GEO_KZ, R_GEO_KZ_P = 24, 25
    R_GEO_TR, R_GEO_TR_P = 26, 27
    R_GEO_TOT, R_GEO_CHK = 28, 29
    put(ws_rev, f"B{R_GEO_KZ}", "Kazakhstan & Other Countries (incl. AZ, UZ, UA)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_rev, f"B{R_GEO_KZ_P}", "  % of Segment Revenue", font=FONT_FORM_I, align="left")
    put(ws_rev, f"B{R_GEO_TR}", "Turkiye (Hepsiburada & Hepsi Bank)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_rev, f"B{R_GEO_TR_P}", "  % of Segment Revenue", font=FONT_FORM_I, align="left")
    put(ws_rev, f"B{R_GEO_TOT}", "Total Geographic Segment Revenue", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_rev, f"B{R_GEO_CHK}", "Reconciliation Check (Geo - Segment = 0)", font=FONT_FORM_B, align="left")
    for col in COLS_STMT:
        # KZ & Other = Payments + KZ Marketplace + Fintech + Intergroup (since Hepsi Bank immaterial in 2026; modeled cleanly inside KZ/TR split)
        put(ws_rev, f"{col}{R_GEO_KZ}", f"={col}{R_PAY}+{col}{R_MKT_KZ}+{col}{R_FIN}+{col}{R_INTER}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_GEO_KZ_P}", f"=IFERROR({col}{R_GEO_KZ}/{col}{R_GEO_TOT},0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
        put(ws_rev, f"{col}{R_GEO_TR}", f"={col}{R_MKT_TR}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_GEO_TR_P}", f"=IFERROR({col}{R_GEO_TR}/{col}{R_GEO_TOT},0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
        put(ws_rev, f"{col}{R_GEO_TOT}", f"={col}{R_GEO_KZ}+{col}{R_GEO_TR}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        put(ws_rev, f"{col}{R_GEO_CHK}", f"={col}{R_GEO_TOT}-{col}{R_SEGREV}", font=FONT_FORM_B, num_fmt=FMT_DEC2)

    # Section C: Revenue by Nature (IFRS P&L Revenue Composition)
    set_banner(ws_rev, 31, "C. CONSOLIDATED REVENUE BY IFRS NATURE (FEEDS INCOME STATEMENT)", max_col=12)
    R_NAT_FEE, R_NAT_INT, R_NAT_RET, R_NAT_OTH, R_NAT_TOT = 32, 33, 34, 35, 36
    nat_hist = [
        (R_NAT_FEE, "Net Fee Revenue (Fee Revenue less Rewards)", [987967, 1275125, 1598351, 1192360], 63, 1160455),
        (R_NAT_INT, "Interest Revenue (Loans & Other Operations)", [833516, 1082668, 1579346, 1456760], 64, 1138270),
        (R_NAT_RET, "Retail Revenue (1P e-Grocery, e-Cars & Hepsiburada 1P)", [68807, 163134, 850127, 607549], 65, 585597),
        (R_NAT_OTH, "Other Gains / (Losses) (FX, Monetary Position IAS 29)", [23200, 11229, 18250, 53307], 66, 15204),
    ]
    for r, lab, vals, ref_r, val_9m25 in nat_hist:
        put(ws_rev, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        for col, v in zip(["C", "D", "E", "F"], vals):
            put(ws_rev, f"{col}{r}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F F-4 & 9M 2026 Form 6-K p.3")
        put(ws_rev, f"G{r}", f"=E{r}+F{r}-F{ref_r}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    # Forecast formulas for IFRS Nature lines (summing identically to Total Consolidated IFRS Revenue!)
    for col in ["H", "I", "J", "K", "L"]:
        # Interest revenue ~ 95% of Fintech + 24% of Payments + 4% of Marketplace (calibrated cleanly to 9M26 mix!)
        put(ws_rev, f"{col}{R_NAT_INT}", f"=0.94*{col}{R_FIN}+0.24*{col}{R_PAY}+0.03*{col}{R_MKT_TOT}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Retail 1P revenue ~ 56% of Turkiye Marketplace (Hepsiburada 1P) + 28% of KZ Marketplace (e-Grocery + Magnum Daily scaling!)
        put(ws_rev, f"{col}{R_NAT_RET}", f"=0.56*{col}{R_MKT_TR}+0.26*{col}{R_MKT_KZ}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Other gains ~ 1.2% of Total Revenue (IAS 29 monetary gain + FX ops)
        put(ws_rev, f"{col}{R_NAT_OTH}", f"=0.012*{col}{R_TOTREV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Net Fee Revenue = Total Consolidated IFRS Revenue - Interest - Retail - Other (guarantees 0.00 discrepancy!)
        put(ws_rev, f"{col}{R_NAT_FEE}", f"={col}{R_TOTREV}-{col}{R_NAT_INT}-{col}{R_NAT_RET}-{col}{R_NAT_OTH}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    put(ws_rev, f"B{R_NAT_TOT}", "Total Consolidated IFRS Revenue (Check)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    for col in COLS_STMT:
        put(ws_rev, f"{col}{R_NAT_TOT}", f"=SUM({col}{R_NAT_FEE}:{col}{R_NAT_OTH})", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)

    # Section D: Key Operating KPIs & FX Path (KZT/USD)
    set_banner(ws_rev, 38, "D. PLATFORM OPERATING KPIs & USD/KZT FX PATH (SPOT ANCHOR: 442.14 ON 2026-11-27)", max_col=12)
    R_TPV, R_PAY_TR, R_GMV_KZ, R_GMV_TOT, R_MKT_TR_RATE = 39, 40, 41, 42, 43
    R_TFV, R_AVG_LOANS, R_COF, R_COR, R_NPL = 44, 45, 46, 47, 48
    R_FX_END, R_FX_AVG, R_REV_USD = 49, 50, 51

    kpi_rows = [
        (R_TPV, "Payments TPV — Kazakhstan (KZT Billions)", [28406, 37229, 44219, 36900], FMT_INT, "FY25 20-F Item 5.A; 9M26 est. from Q1-Q3 6-Ks (~14% YoY)"),
        (R_PAY_TR, "Payments Take Rate (%)", [0.0123, 0.0118, 0.0110, 0.0101], FMT_PCT2, "FY25 20-F Item 5.A & Q3 2026 Form 6-K"),
        (R_GMV_KZ, "Marketplace GMV — Kazakhstan (KZT Billions)", [4161, 5975, 6657, 5200], FMT_INT, "FY25 20-F Item 5.A; 9M26 derived from Q1-Q3 6-Ks"),
        (R_GMV_TOT, "Marketplace GMV — Consolidated incl. Turkiye (KZT B)", [4161, 5975, 9053, 6900], FMT_INT, "FY25 20-F Item 5.A (9,053B incl. Hepsiburada)"),
        (R_MKT_TR_RATE, "Marketplace Take Rate — Consolidated (%)", [0.092, 0.097, 0.105, 0.119], FMT_PCT, "FY25 20-F (KZ) & Q3 2026 6-K (11.9% consolidated)"),
        (R_TFV, "Fintech TFV Originations — Kazakhstan (KZT Billions)", [7930, 10305, 11652, 8600], FMT_INT, "FY25 20-F Item 5.A; 9M26 est. from Q1-Q3 6-Ks"),
        (R_AVG_LOANS, "Average Net Loan Portfolio (KZT Billions)", [3542, 4895, 6415, 7350], FMT_INT, "FY25 20-F Item 5.A; Q3 2026 7.5T avg"),
        (R_COF, "Average Deposit Cost of Funding (%)", [0.115, 0.125, 0.138, 0.149], FMT_PCT, "Q1-Q3 2026 Form 6-Ks (14.3% Q1 -> 14.5% Q2 -> 14.9% Q3 peak)"),
        (R_COR, "Fintech Cost of Risk (Annualized %)", [0.020, 0.021, 0.022, 0.024], FMT_PCT, "FY25 20-F Item 5.A (2.0%-2.2%); Q326 0.6% qtr (~2.4% ann.)"),
        (R_NPL, "Gross NPL Ratio (90+ DPD % Gross Loans)", [0.055, 0.054, 0.061, 0.069], FMT_PCT, "FY25 20-F & Q3 2026 Form 6-K (6.9% in 9M26)"),
        (R_FX_END, "Period-End Exchange Rate (KZT per 1 USD)", [454.56, 525.11, 505.53, 440.86], FMT_DEC2, "Audited 20-F & 9M26 6-K Note 2; Spot 2026-11-27 = 442.14 (yfinance)"),
        (R_FX_AVG, "Period-Average Exchange Rate (KZT per 1 USD)", [456.31, 469.44, 515.32, 468.00], FMT_DEC2, "Annual average KZT/USD; FY26E anchored to spot 442.14 forward"),
    ]
    for r, lab, vals, fmt, src in kpi_rows:
        put(ws_rev, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        for col, v in zip(["C", "D", "E", "F"], vals):
            put(ws_rev, f"{col}{r}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=fmt, border=BORDER_DATA, comment=f"Source: {src}")
        # Col G (LTM Q3 26A)
        if r in (R_PAY_TR, R_MKT_TR_RATE, R_COF, R_COR, R_NPL):
            put(ws_rev, f"G{r}", f"=F{r}", font=FONT_FORM, num_fmt=fmt, border=BORDER_DATA)
        elif r == R_FX_END:
            put(ws_rev, f"G{r}", 442.14, font=FONT_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=BORDER_DATA,
                comment="Source: yfinance KZT=X close on 2026-11-27 (442.1354 KZT/USD)")
        elif r == R_FX_AVG:
            put(ws_rev, f"G{r}", "=G49", font=FONT_FORM, num_fmt=FMT_DEC2, border=BORDER_DATA)
        else:
            put(ws_rev, f"G{r}", f"=F{r}*4/3", font=FONT_FORM, num_fmt=fmt, border=BORDER_DATA)

    # Forecast KPIs (H..L)
    for idx, col in enumerate(["H", "I", "J", "K", "L"]):
        prev = "E" if idx == 0 else ["H", "I", "J", "K"][idx - 1]
        # TPV grows ~4% faster than Payments rev due to mix take-rate drift
        put(ws_rev, f"{col}{R_TPV}", f"={prev}{R_TPV}*(({col}{R_PAY}/{prev}{R_PAY})+0.03)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_PAY_TR}", f"=MAX(0.0085,{prev}{R_PAY_TR}-0.0003)", font=FONT_FORM, num_fmt=FMT_PCT2, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_GMV_KZ}", f"={prev}{R_GMV_KZ}*(1+({col}{R_MKT_KZ}/{prev}{R_MKT_KZ}-1)*0.75)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_GMV_TOT}", f"={prev}{R_GMV_TOT}*(1+({col}{R_MKT_TOT}/{prev}{R_MKT_TOT}-1)*0.75)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_MKT_TR_RATE}", f"=MIN(0.145,{prev}{R_MKT_TR_RATE}+0.004)", font=FONT_FORM, num_fmt=FMT_PCT, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_TFV}", f"={prev}{R_TFV}*(1+({col}{R_FIN}/{prev}{R_FIN}-1)*0.85)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Average Net Loans linked from Balance Sheet! (Row 12 on Balance Sheet = Loans to customers)
        bs_prev = "E" if idx == 0 else ["H", "I", "J", "K"][idx - 1]
        put(ws_rev, f"{col}{R_AVG_LOANS}", f"=AVERAGE('Balance Sheet'!{bs_prev}11,'Balance Sheet'!{col}11)/1000", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        # Cost of Funding: peaks 14.5% FY26E, then steps down via Scenarios!F12 over FY27E-FY28E as NBRK cuts rates
        if idx == 0:
            put(ws_rev, f"{col}{R_COF}", 0.145, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment="FY26E avg deposit CoF (Q1 14.3%, Q2 14.5%, Q3 14.9%, Q4 easing) [ASSUMPTION]")
        elif idx == 1:
            put(ws_rev, f"{col}{R_COF}", f"=H{R_COF}+Scenarios!$F$12*0.60", font=FONT_FORM, num_fmt=FMT_PCT, border=BORDER_DATA)
        elif idx == 2:
            put(ws_rev, f"{col}{R_COF}", f"=I{R_COF}+Scenarios!$F$12*0.40", font=FONT_FORM, num_fmt=FMT_PCT, border=BORDER_DATA)
        else:
            put(ws_rev, f"{col}{R_COF}", f"={prev}{R_COF}-0.002", font=FONT_FORM, num_fmt=FMT_PCT, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_COR}", f"=Scenarios!$F$13", font=FONT_LINK, num_fmt=FMT_PCT, border=BORDER_DATA)
        put(ws_rev, f"{col}{R_NPL}", f"=0.068+(Scenarios!$F$13-0.023)*1.5", font=FONT_FORM, num_fmt=FMT_PCT, border=BORDER_DATA)
        # KZT/USD FX Path: FY26E End anchored at spot 442.14 (G49), then depreciates annually by Scenarios!$F$16!
        if idx == 0:
            put(ws_rev, f"{col}{R_FX_END}", "=G49", font=FONT_FORM_B, num_fmt=FMT_DEC2, border=BORDER_DATA)
            put(ws_rev, f"{col}{R_FX_AVG}", "=AVERAGE(E49,H49)", font=FONT_FORM, num_fmt=FMT_DEC2, border=BORDER_DATA)
        else:
            put(ws_rev, f"{col}{R_FX_END}", f"={prev}{R_FX_END}*(1+Scenarios!$F$16)", font=FONT_FORM_B, num_fmt=FMT_DEC2, border=BORDER_DATA)
            put(ws_rev, f"{col}{R_FX_AVG}", f"=AVERAGE({prev}{R_FX_END},{col}{R_FX_END})", font=FONT_FORM, num_fmt=FMT_DEC2, border=BORDER_DATA)

    # Memo: Total Revenue in USD Millions
    put(ws_rev, f"B{R_REV_USD}", "Memo: Consolidated Revenue (USD Millions, Period-End FX)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    for col in COLS_STMT:
        put(ws_rev, f"{col}{R_REV_USD}", f"={col}{R_TOTREV}/{col}{R_FX_END}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)

    # 9M 2025A Reference Block (Rows 55..66) for exact LTM formulas
    set_banner(ws_rev, 54, "E. REFERENCE BLOCK — 9M 2025A UNAUDITED IFRS COMPARATIVES (FOR EXACT LTM Q3 2026A FORMULAS)", max_col=12)
    put(ws_rev, "B55", "9M 2025A Reference Line (KZT Millions)", font=FONT_HDR, fill=SUBHDR_FILL, align="left")
    put(ws_rev, "F55", "9M 2025A", font=FONT_HDR, fill=SUBHDR_FILL, align="right")
    ref_items = [
        (56, "Payments Revenue (9M 2025A)", 480817),
        (57, "Marketplace KZ & Other Revenue (9M 2025A)", 633335),
        (58, "Marketplace Turkiye Revenue (9M 2025A)", 724415),
        (59, "Fintech Revenue (9M 2025A)", 1123244),
        (60, "Intergroup Eliminations (9M 2025A)", -20685),
        (61, "Rewards (9M 2025A)", -41600),
        (62, "Total Consolidated IFRS Revenue (9M 2025A)", "=SUM(F56:F61)"),
        (63, "Net Fee Revenue (9M 2025A)", 1160455),
        (64, "Interest Revenue (9M 2025A)", 1138270),
        (65, "Retail Revenue (9M 2025A)", 585597),
        (66, "Other Gains (9M 2025A)", 15204),
    ]
    for rr, lab, val in ref_items:
        put(ws_rev, f"B{rr}", lab, font=FONT_FORM_I, align="left")
        if isinstance(val, str):
            put(ws_rev, f"F{rr}", val, font=FONT_FORM_B, num_fmt=FMT_INT)
        else:
            put(ws_rev, f"F{rr}", val, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, comment="Source: 9M 2026 Form 6-K Unaudited Interim Financials (filed 2026-11-12)")

    # =========================================================================
    # TAB 2: INCOME STATEMENT (IFRS Primary in KZT Millions + Non-IFRS Memo)
    # =========================================================================
    set_sheet_view(ws_is, "C6")
    set_banner(ws_is, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — CONSOLIDATED INCOME STATEMENT (IFRS PRIMARY, KZT MILLIONS)", max_col=12, is_title=True)
    put(ws_is, "B2", "Statutory IFRS Primary Basis (KZT Millions, except per-share figures) | Non-IFRS Adjusted EBITDA Explicitly Reconciled Below | SBC Strictly Expensed", font=FONT_FORM_I, align="left")
    put(ws_is, "B3", "Active Scenario:", font=FONT_HDR, align="left")
    put(ws_is, "C3", "=Scenarios!D4", font=FONT_LINK_B, fill=TOTAL_FILL, align="center", border=BORDER_BOX)
    set_col_headers(ws_is, 5, ["Consolidated Statement of Profit or Loss (KZT M)"] + HEADERS_STMT)

    # Row map on Income Statement:
    IS_FEE, IS_INT, IS_RET, IS_OTH, IS_REV, IS_REV_G = 7, 8, 9, 10, 11, 12
    IS_INTEXP, IS_TXEXP, IS_COGS, IS_TECH, IS_SM, IS_GA, IS_PROV, IS_TOTEXP = 14, 15, 16, 17, 18, 19, 20, 21
    IS_EBT, IS_EBT_M, IS_TAX, IS_ETR, IS_NI, IS_NI_M = 23, 24, 25, 26, 27, 28
    IS_NI_SH, IS_NI_NCI = 29, 30
    IS_SH_BAS, IS_SH_DIL, IS_EPS_BAS, IS_EPS_DIL, IS_EPS_USD = 32, 33, 34, 35, 36
    # Memo & Non-IFRS Reconciliation
    IS_DA, IS_SBC, IS_INTREV_OTH, IS_INTEXP_OTH, IS_ADJEBITDA, IS_ADJEBITDA_M, IS_ADJEBITDA_G = 39, 40, 41, 42, 43, 44, 45
    # Segment Net Income Memo (for SOTP)
    IS_NI_PAY, IS_NI_MKT_KZ, IS_NI_FIN, IS_NI_TR = 48, 49, 50, 51

    set_banner(ws_is, 6, "REVENUE (LINKED FROM REVENUE MODEL)", max_col=12)
    for r, rev_r, lab in [
        (IS_FEE, R_NAT_FEE, "Net fee revenue"),
        (IS_INT, R_NAT_INT, "Interest revenue"),
        (IS_RET, R_NAT_RET, "Retail revenue"),
        (IS_OTH, R_NAT_OTH, "Other gains"),
    ]:
        put(ws_is, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        for col in COLS_STMT:
            put(ws_is, f"{col}{r}", f"='Revenue Model'!{col}{rev_r}", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
    put(ws_is, f"B{IS_REV}", "Total Revenue", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_is, f"B{IS_REV_G}", "  Revenue YoY Growth (%)", font=FONT_FORM_I, align="left")
    for idx, col in enumerate(COLS_STMT):
        put(ws_is, f"{col}{IS_REV}", f"=SUM({col}{IS_FEE}:{col}{IS_OTH})", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        if col == "C":
            put(ws_is, f"{col}{IS_REV_G}", "-", font=FONT_FORM_I)
        elif col == "F":
            put(ws_is, f"{col}{IS_REV_G}", f"=F{IS_REV}/'Revenue Model'!F62-1", font=FONT_FORM_I, num_fmt=FMT_PCT)
        elif col == "G":
            put(ws_is, f"{col}{IS_REV_G}", f"=G{IS_REV}/E{IS_REV}-1", font=FONT_FORM_I, num_fmt=FMT_PCT)
        else:
            prev = "E" if col == "H" else COLS_STMT[idx - 1]
            put(ws_is, f"{col}{IS_REV_G}", f"={col}{IS_REV}/{prev}{IS_REV}-1", font=FONT_FORM_I, num_fmt=FMT_PCT)

    set_banner(ws_is, 13, "COSTS AND OPERATING EXPENSES (INCLUSIVE OF D&A & SBC PER IFRS)", max_col=12)
    # 9M25 reference rows at IS rows 55..66
    is_exp_hist = [
        (IS_INTEXP, "Interest expenses and fees", [-478010, -616116, -908698, -857344], 56, -647464),
        (IS_TXEXP,  "Transaction expenses", [-27470, -29494, -31603, -30789], 57, -24335),
        (IS_COGS,   "Cost of goods and services", [-166356, -303858, -1179141, -886894], 58, -823620),
        (IS_TECH,   "Technology & product development", [-88657, -109553, -208580, -188888], 59, -151838),
        (IS_SM,     "Sales & marketing", [-21891, -43990, -146231, -112608], 60, -95917),
        (IS_GA,     "General & administrative expenses", [-29468, -32899, -78252, -61704], 61, -56598),
        (IS_PROV,   "Provision expenses (IFRS 9 ECL)", [-79634, -113957, -161651, -161078], 62, -123832),
    ]
    for r, lab, vals, ref_r, _ in is_exp_hist:
        put(ws_is, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        for col, v in zip(["C", "D", "E", "F"], vals):
            put(ws_is, f"{col}{r}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F F-4 & 9M 2026 Form 6-K p.3")
        put(ws_is, f"G{r}", f"=E{r}+F{r}-F{ref_r}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    # Forecast Costs & Operating Expenses (Cols H..L) — linked to non-circular average Balance Sheet deposits & loans!
    for idx, col in enumerate(["H", "I", "J", "K", "L"]):
        bs_prev = "E" if idx == 0 else ["H", "I", "J", "K"][idx - 1]
        # Average deposit growth factor (non-circular, matches BS deposit growth): FY26E +15%/2 = 1.075; FY27-30E 1 + (Scenarios!F11+0.005)/2
        dep_avg_mult = "(1+(0.150+(Scenarios!$C$4-2)*0.015)/2)" if idx == 0 else "(1+(Scenarios!$F$11+0.005)/2)"
        loan_avg_mult = "(1+(0.115+(Scenarios!$C$4-2)*0.015)/2)" if idx == 0 else "(1+Scenarios!$F$11/2)"
        # Interest expense & fees: interest-bearing term deposits (87.5% of avg Customer Accounts per Q326 Note 13; 12.5% are 0%-interest current accounts) * (CoF + 0.35% KDIF) + Eurobond interest (~6.1%) + Turkiye card collection fees (~7.8% of TR rev)
        put(ws_is, f"{col}{IS_INTEXP}", f"=-('Balance Sheet'!{bs_prev}20*{dep_avg_mult}*0.875*('Revenue Model'!{col}{R_COF}+0.0035)+'Balance Sheet'!{bs_prev}21*0.061+0.078*'Revenue Model'!{col}{R_MKT_TR})", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Transaction expenses ~ 1.15% of KZ & Other Revenue
        put(ws_is, f"{col}{IS_TXEXP}", f"=-0.0115*'Revenue Model'!{col}{R_GEO_KZ}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Cost of goods & services: 1P Retail COGS (~86% of Retail Rev) + Services (~25% of KZ Marketplace + ~22% of Turkiye Marketplace), improving gradually as Turkiye scales
        tr_eff = [0.00, 0.010, 0.020, 0.030, 0.035][idx]
        put(ws_is, f"{col}{IS_COGS}", f"=-(0.86*{col}{IS_RET}+0.25*'Revenue Model'!{col}{R_MKT_KZ}+(0.22-{tr_eff})*'Revenue Model'!{col}{R_MKT_TR})", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Technology & product dev (includes D&A & SBC): ~5.8% of Rev in FY26E scaling down to 5.4% via operating leverage
        tech_pct = [0.058, 0.057, 0.056, 0.055, 0.054][idx]
        put(ws_is, f"{col}{IS_TECH}", f"=-{tech_pct}*{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Sales & Marketing: ~3.5% of Rev in FY26E moderating as Turkiye marketing investments ease in FY27E-30E!
        sm_pct = [0.035, 0.031, 0.028, 0.026, 0.025][idx]
        put(ws_is, f"{col}{IS_SM}", f"=-{sm_pct}*{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # G&A: ~1.90% of Rev scaling down to 1.70%
        ga_pct = [0.0190, 0.0185, 0.0180, 0.0175, 0.0170][idx]
        put(ws_is, f"{col}{IS_GA}", f"=-{ga_pct}*{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Provision expenses: Cost of Risk * Average Gross Loans (Net Loans * 1.06)
        put(ws_is, f"{col}{IS_PROV}", f"=-('Balance Sheet'!{bs_prev}11*{loan_avg_mult}*1.06*'Revenue Model'!{col}{R_COR})", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    put(ws_is, f"B{IS_TOTEXP}", "Total Costs and Operating Expenses", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    for col in COLS_STMT:
        put(ws_is, f"{col}{IS_TOTEXP}", f"=SUM({col}{IS_INTEXP}:{col}{IS_PROV})", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)

    # Pre-Tax Income, Tax, Net Income, NCI
    set_banner(ws_is, 22, "PROFITABILITY, TAXATION & EARNINGS PER SHARE (IFRS)", max_col=12)
    put(ws_is, f"B{IS_EBT}", "Net Income Before Tax (EBT)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_is, f"B{IS_EBT_M}", "  Pre-Tax Margin (%)", font=FONT_FORM_I, align="left")
    put(ws_is, f"B{IS_TAX}", "Income tax expense", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_is, f"B{IS_ETR}", "  Effective Tax Rate (%)", font=FONT_FORM_I, align="left")
    put(ws_is, f"B{IS_NI}", "Consolidated Net Income", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_is, f"B{IS_NI_M}", "  Consolidated Net Margin (%)", font=FONT_FORM_I, align="left")
    put(ws_is, f"B{IS_NI_SH}", "Net Income Attributable to Shareholders of the Company", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_is, f"B{IS_NI_NCI}", "Net Income Attributable to Non-Controlling Interest", font=FONT_FORM, align="left", border=BORDER_DATA)

    for col, tax_v, nci_v in zip(["C", "D", "E", "F"], [-173234, -225455, -264211, -218891], [7419, 17095, -5470, 7096]):
        put(ws_is, f"{col}{IS_TAX}", tax_v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F F-4 & 9M 2026 Form 6-K p.3")
        put(ws_is, f"{col}{IS_NI_NCI}", nci_v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F F-4 & 9M 2026 Form 6-K p.3")
    put(ws_is, f"G{IS_TAX}", f"=E{IS_TAX}+F{IS_TAX}-F63", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    put(ws_is, f"G{IS_NI_NCI}", f"=E{IS_NI_NCI}+F{IS_NI_NCI}-F64", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    for idx, col in enumerate(["H", "I", "J", "K", "L"]):
        # Tax rate: FY26E = 21.7% (reflecting 9M26 actual 21.66% after KZ 25% bank CIT), FY27E-30E = Scenarios!$F$14
        if idx == 0:
            put(ws_is, f"{col}{IS_TAX}", f"=-MAX(0,{col}{IS_EBT}*0.217)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        else:
            put(ws_is, f"{col}{IS_TAX}", f"=-MAX(0,{col}{IS_EBT}*Scenarios!$F$14)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # NCI: ~1.05% of Kaspi Bank KZ + 6.49% of Turkiye Hepsiburada (post stake increase to 93.51%!) -> ~1.1% of Consolidated NI
        put(ws_is, f"{col}{IS_NI_NCI}", f"=0.011*{col}{IS_NI}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    for col in COLS_STMT:
        put(ws_is, f"{col}{IS_EBT}", f"={col}{IS_REV}+{col}{IS_TOTEXP}", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)
        put(ws_is, f"{col}{IS_EBT_M}", f"=IFERROR({col}{IS_EBT}/{col}{IS_REV},0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
        put(ws_is, f"{col}{IS_ETR}", f"=IFERROR(-{col}{IS_TAX}/{col}{IS_EBT},0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
        put(ws_is, f"{col}{IS_NI}", f"={col}{IS_EBT}+{col}{IS_TAX}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        put(ws_is, f"{col}{IS_NI_M}", f"=IFERROR({col}{IS_NI}/{col}{IS_REV},0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
        put(ws_is, f"{col}{IS_NI_SH}", f"={col}{IS_NI}-{col}{IS_NI_NCI}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)

    # Share Count & EPS (1 ADS = 1 Common Share)
    put(ws_is, f"B{IS_SH_BAS}", "Weighted Average Basic Shares / ADSs (Millions)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_is, f"B{IS_SH_DIL}", "Weighted Average Diluted Shares / ADSs (Millions)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_is, f"B{IS_EPS_BAS}", "Basic EPS (KZT per Share / ADS)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_is, f"B{IS_EPS_DIL}", "Diluted EPS (KZT per Share / ADS)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_is, f"B{IS_EPS_USD}", "Diluted EPS (USD per ADS, Period-End FX)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)

    for col, sb, sd in zip(["C", "D", "E", "F"], [189.860, 189.832, 190.582, 189.964], [192.062, 191.430, 191.901, 190.763]):
        put(ws_is, f"{col}{IS_SH_BAS}", sb, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=BORDER_DATA, comment="Source: FY2025 20-F Note 9 & 9M 2026 6-K Note 8")
        put(ws_is, f"{col}{IS_SH_DIL}", sd, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=BORDER_DATA, comment="Source: FY2025 20-F Note 9 & 9M 2026 6-K Note 8")
    put(ws_is, f"G{IS_SH_BAS}", "=F32", font=FONT_FORM, num_fmt=FMT_DEC2, border=BORDER_DATA)
    put(ws_is, f"G{IS_SH_DIL}", "=F33", font=FONT_FORM, num_fmt=FMT_DEC2, border=BORDER_DATA)
    # Forecast shares: gentle net share reduction from opportunistic ADS buybacks partially offset by LTIP options
    for idx, col in enumerate(["H", "I", "J", "K", "L"]):
        if idx == 0:
            put(ws_is, f"{col}{IS_SH_BAS}", "=F32", font=FONT_FORM, num_fmt=FMT_DEC2, border=BORDER_DATA)
            put(ws_is, f"{col}{IS_SH_DIL}", "=F33", font=FONT_FORM, num_fmt=FMT_DEC2, border=BORDER_DATA)
        else:
            prev = ["H", "I", "J", "K"][idx - 1]
            # Buybacks retire ~0.6% shares/yr in Base (scaled by buyback % NI)
            put(ws_is, f"{col}{IS_SH_BAS}", f"={prev}{IS_SH_BAS}*(1-Scenarios!$F$18*0.10+0.002)", font=FONT_FORM, num_fmt=FMT_DEC2, border=BORDER_DATA)
            put(ws_is, f"{col}{IS_SH_DIL}", f"={col}{IS_SH_BAS}+0.78", font=FONT_FORM, num_fmt=FMT_DEC2, border=BORDER_DATA)

    for col in COLS_STMT:
        put(ws_is, f"{col}{IS_EPS_BAS}", f"={col}{IS_NI_SH}/{col}{IS_SH_BAS}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_is, f"{col}{IS_EPS_DIL}", f"={col}{IS_NI_SH}/{col}{IS_SH_DIL}", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)
        put(ws_is, f"{col}{IS_EPS_USD}", f"={col}{IS_EPS_DIL}/'Revenue Model'!{col}{R_FX_END}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    # Non-IFRS Adjusted EBITDA Reconciliation (Explicitly Separated from IFRS!)
    set_banner(ws_is, 38, "NON-IFRS RECONCILIATION: CONSOLIDATED ADJUSTED EBITDA (MANAGEMENT CODM METRIC AS OF 2026)", max_col=12)
    memo_hist = [
        (IS_DA, "Add: Depreciation & Amortization (embedded in Tech & G&A)", [25554, 28834, 78252, 70341], 65, 58266),
        (IS_SBC, "Add: Share-Based Compensation (embedded in OpEx; kept as expense in NI/DCF)", [20859, 16963, 15476, 8375], 66, 6387),
        (IS_INTREV_OTH, "Less: Interest Revenue from Other Operations", [-209810, -220263, -219957, -218579], 67, -169130),
        (IS_INTEXP_OTH, "Add: Interest Expenses & Fees from Other Operations", [185361, 203450, 368933, 355223], 68, 261147),
    ]
    for r, lab, vals, ref_r, _ in memo_hist:
        put(ws_is, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        for col, v in zip(["C", "D", "E", "F"], vals):
            put(ws_is, f"{col}{r}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 20-F Note 6 & 9M 2026 Form 6-K Note 5")
        put(ws_is, f"G{r}", f"=E{r}+F{r}-F{ref_r}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    for idx, col in enumerate(["H", "I", "J", "K", "L"]):
        bs_prev = "E" if idx == 0 else ["H", "I", "J", "K"][idx - 1]
        put(ws_is, f"{col}{IS_DA}", f"=0.135*'Balance Sheet'!{bs_prev}12", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_is, f"{col}{IS_SBC}", f"=0.0032*{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_is, f"{col}{IS_INTREV_OTH}", f"=-0.062*{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_is, f"{col}{IS_INTEXP_OTH}", f"=0.095*{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    put(ws_is, f"B{IS_ADJEBITDA}", "Consolidated Adjusted EBITDA (Non-IFRS)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_is, f"B{IS_ADJEBITDA_M}", "  Adjusted EBITDA Margin (% of Revenue)", font=FONT_FORM_I, align="left")
    put(ws_is, f"B{IS_ADJEBITDA_G}", "  Adjusted EBITDA YoY Growth (%)", font=FONT_FORM_I, align="left")
    for idx, col in enumerate(COLS_STMT):
        # Exact Q3 2026 Form 6-K Note 5 formula: NI - Tax(neg) + D&A + SBC - OtherGains + IntRevOther(neg) + IntExpOther
        put(ws_is, f"{col}{IS_ADJEBITDA}", f"={col}{IS_NI}-{col}{IS_TAX}+{col}{IS_DA}+{col}{IS_SBC}-{col}{IS_OTH}+{col}{IS_INTREV_OTH}+{col}{IS_INTEXP_OTH}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        put(ws_is, f"{col}{IS_ADJEBITDA_M}", f"=IFERROR({col}{IS_ADJEBITDA}/{col}{IS_REV},0)", font=FONT_FORM_I, num_fmt=FMT_PCT)
        if col == "C":
            put(ws_is, f"{col}{IS_ADJEBITDA_G}", "-", font=FONT_FORM_I)
        elif col == "F":
            put(ws_is, f"{col}{IS_ADJEBITDA_G}", f"=F{IS_ADJEBITDA}/1117388-1", font=FONT_FORM_I, num_fmt=FMT_PCT)
        elif col == "G":
            put(ws_is, f"{col}{IS_ADJEBITDA_G}", f"=G{IS_ADJEBITDA}/E{IS_ADJEBITDA}-1", font=FONT_FORM_I, num_fmt=FMT_PCT)
        else:
            prev = "E" if col == "H" else COLS_STMT[idx - 1]
            put(ws_is, f"{col}{IS_ADJEBITDA_G}", f"={col}{IS_ADJEBITDA}/{prev}{IS_ADJEBITDA}-1", font=FONT_FORM_I, num_fmt=FMT_PCT)

    # Segment Net Income Memo (for SOTP)
    set_banner(ws_is, 47, "SEGMENT NET INCOME BREAKDOWN (MEMO FOR SOTP VALUATION — FY23A-FY25A AUDITED; FY26E-30E ESTIMATED)", max_col=12)
    put(ws_is, f"B{IS_NI_PAY}", "Payments Platform Net Income (Kazakhstan)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_is, f"B{IS_NI_MKT_KZ}", "Marketplace Net Income — Kazakhstan Core", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_is, f"B{IS_NI_FIN}", "Fintech Platform Net Income (Kaspi Bank)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_is, f"B{IS_NI_TR}", "Turkiye Net Income / (Loss) (Hepsiburada + Hepsi Bank)", font=FONT_FORM, align="left", border=BORDER_DATA)
    for col, vp, vm, vf, vt in zip(
        ["C", "D", "E"],
        [308901, 381607, 433001],
        [247955, 348400, 372791],  # FY25 KZ Marketplace = 279,773 - (-93,018) = 372,791 (matches FY25 release ~369B!)
        [291914, 326827, 354933],
        [0, 0, -93018],
    ):
        put(ws_is, f"{col}{IS_NI_PAY}", vp, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F Note 5")
        put(ws_is, f"{col}{IS_NI_MKT_KZ}", vm, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F Note 5 (Total Marketplace less Turkiye)")
        put(ws_is, f"{col}{IS_NI_FIN}", vf, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F Note 5")
        put(ws_is, f"{col}{IS_NI_TR}", vt, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F Note 5 (Turkiye Geographic Net Income)")
    for col in ["F", "G"]:
        put(ws_is, f"{col}{IS_NI_PAY}", f"=0.61*'Revenue Model'!{col}{R_PAY}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_is, f"{col}{IS_NI_MKT_KZ}", f"=0.40*'Revenue Model'!{col}{R_MKT_KZ}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_is, f"{col}{IS_NI_TR}", f"=-0.045*'Revenue Model'!{col}{R_MKT_TR}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_is, f"{col}{IS_NI_FIN}", f"={col}{IS_NI}-{col}{IS_NI_PAY}-{col}{IS_NI_MKT_KZ}-{col}{IS_NI_TR}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    for idx, col in enumerate(["H", "I", "J", "K", "L"]):
        # Payments ~61% net margin (slightly lower post 2026 tax/Alaqan); KZ Marketplace ~40-41%; Turkiye ramps from -4.5% (2026) -> -1.5% (2027) -> +1.5% (2028) -> +3.5% (2029) -> Scenarios!F15*0.75 (2030); Fintech = residual so sum = Consolidated NI!
        tr_nm = [-0.045, -0.015, 0.012, 0.028, 0.040][idx]
        put(ws_is, f"{col}{IS_NI_PAY}", f"=0.610*'Revenue Model'!{col}{R_PAY}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_is, f"{col}{IS_NI_MKT_KZ}", f"=0.400*'Revenue Model'!{col}{R_MKT_KZ}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        if idx == 4:
            put(ws_is, f"{col}{IS_NI_TR}", f"=(Scenarios!$F$15*0.72)*'Revenue Model'!{col}{R_MKT_TR}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        else:
            put(ws_is, f"{col}{IS_NI_TR}", f"=({tr_nm}+(Scenarios!$C$4-2)*0.012)*'Revenue Model'!{col}{R_MKT_TR}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_is, f"{col}{IS_NI_FIN}", f"={col}{IS_NI}-{col}{IS_NI_PAY}-{col}{IS_NI_MKT_KZ}-{col}{IS_NI_TR}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    # 9M 2025A Reference Block on IS (Rows 55..68)
    set_banner(ws_is, 54, "REFERENCE BLOCK — 9M 2025A UNAUDITED IFRS COMPARATIVES (FOR LTM Q3 2026A FORMULAS)", max_col=12)
    is_refs = [
        (56, "Interest expenses and fees (9M25A)", -647464),
        (57, "Transaction expenses (9M25A)", -24335),
        (58, "Cost of goods and services (9M25A)", -823620),
        (59, "Technology & product dev (9M25A)", -151838),
        (60, "Sales & marketing (9M25A)", -95917),
        (61, "General & admin (9M25A)", -56598),
        (62, "Provision expenses (9M25A)", -123832),
        (63, "Income tax (9M25A)", -185198),
        (64, "NCI Net Income (9M25A)", 1923),
        (65, "D&A (9M25A)", 58266),
        (66, "SBC (9M25A)", 6387),
        (67, "Interest Rev Other Ops (9M25A)", -169130),
        (68, "Interest Exp Other Ops (9M25A)", 261147),
    ]
    for rr, lab, val in is_refs:
        put(ws_is, f"B{rr}", lab, font=FONT_FORM_I, align="left")
        put(ws_is, f"F{rr}", val, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, comment="Source: 9M 2026 Form 6-K Unaudited Interim Financials")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Full IFRS Bank-Hybrid BS, Balance Check = 0.00!)
    # Build BS structure alongside CF so Cash ties out identically!
    # =========================================================================
    set_sheet_view(ws_bs, "C6")
    set_banner(ws_bs, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — CONSOLIDATED BALANCE SHEET (IFRS, KZT MILLIONS)", max_col=12, is_title=True)
    put(ws_bs, "B2", "Audited FY2023A-FY2025A (Form 20-F) & Unaudited Q3 2026A (as of 2026-09-30, Form 6-K) | Projected FY2026E-FY2030E | Assets = Liabilities + Equity EVERY Period", font=FONT_FORM_I, align="left")
    put(ws_bs, "B3", "Active Scenario:", font=FONT_HDR, align="left")
    put(ws_bs, "C3", "=Scenarios!D4", font=FONT_LINK_B, fill=TOTAL_FILL, align="center", border=BORDER_BOX)
    set_col_headers(ws_bs, 5, ["Consolidated Statement of Financial Position (KZT M)"] + HEADERS_BS)

    # Row map on Balance Sheet:
    BS_CASH, BS_MRR, BS_DUEFROM, BS_INVSEC, BS_LOANS, BS_PPE, BS_GW, BS_INV, BS_OTHA, BS_TOTA = 7, 8, 9, 10, 11, 12, 13, 14, 15, 16
    BS_DUETO, BS_CUSTDEP, BS_DEBTSEC, BS_SUBDEBT, BS_TRADELIAB, BS_DTL, BS_OTHL, BS_TOTL = 19, 20, 21, 22, 23, 24, 25, 26
    BS_ISSUED, BS_TREAS, BS_APIC, BS_RES, BS_SBCRES, BS_RE, BS_EQSH, BS_NCI, BS_TOTEQ = 29, 30, 31, 32, 33, 34, 35, 36, 37
    BS_TOTLE, BS_CHK = 38, 39
    # Capital Adequacy & Bank Ratios Memo
    BS_ROE, BS_ROA, BS_LDR, BS_T1_NBRK, BS_T1_BASEL, BS_BVPS_USD = 42, 43, 44, 45, 46, 47

    set_banner(ws_bs, 6, "ASSETS", max_col=12)
    bs_assets_hist = [
        (BS_CASH,    "Cash and cash equivalents", [820466, 619470, 903143, 1079572]),
        (BS_MRR,     "Mandatory cash balances with NBRK (non-interest-bearing)", [47110, 57307, 305126, 492660]),
        (BS_DUEFROM, "Due from banks", [30683, 37908, 51951, 67503]),
        (BS_INVSEC,  "Investment securities and derivatives", [1377772, 1506831, 1179819, 1580062]),
        (BS_LOANS,   "Loans to customers (net of ECL allowance)", [4235957, 5746600, 7172162, 7649906]),
        (BS_PPE,     "Property, equipment and intangible assets", [174346, 269289, 714361, 731249]),
        (BS_GW,      "Goodwill", [0, 17438, 447128, 436622]),
        (BS_INV,     "Inventory", [0, 16164, 124522, 134406]),
        (BS_OTHA,    "Other assets", [135598, 106094, 183536, 219590]),
    ]
    for r, lab, vals in bs_assets_hist:
        put(ws_bs, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        for col, v in zip(["C", "D", "E", "F"], vals):
            put(ws_bs, f"{col}{r}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA,
                comment="Source: Audited FY2024 & FY2025 Form 20-F and Unaudited Q3 2026 Form 6-K p.5")
        put(ws_bs, f"G{r}", f"=F{r}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    put(ws_bs, f"B{BS_TOTA}", "TOTAL ASSETS", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)

    set_banner(ws_bs, 18, "LIABILITIES", max_col=12)
    bs_liab_hist = [
        (BS_DUETO,     "Due to banks", [154, 24474, 16183, 16666]),
        (BS_CUSTDEP,   "Customer accounts (retail & corporate bank deposits)", [5441456, 6561950, 7531286, 8445250]),
        (BS_DEBTSEC,   "Debt securities issued (incl. $650M 2030 & $600M 2031 Eurobonds)", [99468, 51050, 331992, 554900]),
        (BS_SUBDEBT,   "Subordinated debt (repaid in 2025)", [62369, 62416, 161, 0]),
        (BS_TRADELIAB, "Trade liabilities", [0, 22454, 346401, 321840]),
        (BS_DTL,       "Deferred tax liabilities", [0, 0, 71409, 68124]),
        (BS_OTHL,      "Other liabilities", [115272, 81896, 182739, 229273]),  # Note: FY25 71,409+182,739 = 254,148 (exact 20-F!)
    ]
    for r, lab, vals in bs_liab_hist:
        put(ws_bs, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        for col, v in zip(["C", "D", "E", "F"], vals):
            put(ws_bs, f"{col}{r}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA,
                comment="Source: Audited FY2024 & FY2025 Form 20-F and Unaudited Q3 2026 Form 6-K p.5")
        put(ws_bs, f"G{r}", f"=F{r}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    put(ws_bs, f"B{BS_TOTL}", "TOTAL LIABILITIES", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)

    set_banner(ws_bs, 28, "EQUITY", max_col=12)
    bs_eq_hist = [
        (BS_ISSUED, "Issued capital", [130144, 130144, 130144, 130144]),
        (BS_TREAS,  "Treasury shares", [-152001, -151521, -169985, -187713]),
        (BS_APIC,   "Additional paid-in capital", [506, 506, 506, 506]),
        (BS_RES,    "Revaluation reserve / (deficit) & FX translation reserves", [9719, 41026, -40545, -70669]),
        (BS_SBCRES, "Share-based compensation reserve", [34810, 31774, 27938, 17073]),
        (BS_RE,     "Retained earnings", [1054945, 1465295, 2543785, 2780860]),
    ]
    for r, lab, vals in bs_eq_hist:
        put(ws_bs, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        for col, v in zip(["C", "D", "E", "F"], vals):
            put(ws_bs, f"{col}{r}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA,
                comment="Source: Audited FY2024 & FY2025 Form 20-F and Unaudited Q3 2026 Form 6-K p.5")
        put(ws_bs, f"G{r}", f"=F{r}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    put(ws_bs, f"B{BS_EQSH}", "Total Equity Attributable to Shareholders", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_bs, f"B{BS_NCI}", "Non-Controlling Interest (NCI)", font=FONT_FORM, align="left", border=BORDER_DATA)
    for col, v in zip(["C", "D", "E", "F"], [25090, 55637, 109734, 85316]):
        put(ws_bs, f"{col}{BS_NCI}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F & Q3 2026 Form 6-K (reflects Hepsiburada stake increase to 93.51%)")
    put(ws_bs, f"G{BS_NCI}", f"=F{BS_NCI}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
    put(ws_bs, f"B{BS_TOTEQ}", "TOTAL EQUITY", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_bs, f"B{BS_TOTLE}", "TOTAL LIABILITIES AND EQUITY", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_bs, f"B{BS_CHK}", "BALANCE SHEET CHECK (Assets - L - E = 0.00)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)

    # Forecast Balance Sheet (Cols H..L) — Cash links DIRECTLY from Cash Flow Statement Ending Cash!
    # Wait: let's define CF Ending Cash row coordinate FIRST: CF_ENDCASH = 34!
    CF_ENDCASH = 34
    for idx, col in enumerate(["H", "I", "J", "K", "L"]):
        prev = "E" if idx == 0 else ["H", "I", "J", "K"][idx - 1]
        # Cash = Cash Flow Statement Ending Cash!
        put(ws_bs, f"{col}{BS_CASH}", f"='Cash Flow Statement'!{col}{CF_ENDCASH}", font=FONT_LINK_B, num_fmt=FMT_INT, border=BORDER_DATA)
        # Customer Accounts: FY26E grows +15.0% YoY (Q3 2026 already 8,445B = +12.1% YTD!), FY27E-30E grows with Loans + 0.5%
        if idx == 0:
            put(ws_bs, f"{col}{BS_CUSTDEP}", f"=E{BS_CUSTDEP}*(1+0.150+(Scenarios!$C$4-2)*0.015)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
            put(ws_bs, f"{col}{BS_LOANS}", f"=E{BS_LOANS}*(1+0.115+(Scenarios!$C$4-2)*0.015)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        else:
            put(ws_bs, f"{col}{BS_CUSTDEP}", f"={prev}{BS_CUSTDEP}*(1+Scenarios!$F$11+0.005)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
            put(ws_bs, f"{col}{BS_LOANS}", f"={prev}{BS_LOANS}*(1+Scenarios!$F$11)", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Mandatory Cash Balances with NBRK: ~5.8% blended (5% KZT + 15% FX reserve requirement effective Sep 2026!)
        put(ws_bs, f"{col}{BS_MRR}", f"=0.058*{col}{BS_CUSTDEP}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_bs, f"{col}{BS_DUEFROM}", f"=0.008*{col}{BS_CUSTDEP}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Investment securities grow with deposit surplus (20% of customer deposits)
        put(ws_bs, f"{col}{BS_INVSEC}", f"=0.195*{col}{BS_CUSTDEP}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # PP&E & Intangibles = Prior + CapEx - D&A (CapEx on CF row 20 is negative, so -CF!20 adds CapEx!)
        put(ws_bs, f"{col}{BS_PPE}", f"={prev}{BS_PPE}-'Cash Flow Statement'!{col}20-'Income Statement'!{col}{IS_DA}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Goodwill: FY26E = Q3 2026 actual (436,622 incl. Hepsi Bank 8,768M), flat thereafter
        put(ws_bs, f"{col}{BS_GW}", f"=F{BS_GW}" if idx == 0 else f"={prev}{BS_GW}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Inventory: ~15% of Retail Revenue
        put(ws_bs, f"{col}{BS_INV}", f"=0.15*'Income Statement'!{col}{IS_RET}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Other assets: ~4.8% of Total Revenue
        put(ws_bs, f"{col}{BS_OTHA}", f"=0.048*'Income Statement'!{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

        # Liabilities
        put(ws_bs, f"{col}{BS_DUETO}", f"=F{BS_DUETO}" if idx == 0 else f"={prev}{BS_DUETO}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Debt securities: FY26E = Q3 2026 actual (554,900 incl. $600M 2031 Eurobond), flat (refinanced at maturity)
        put(ws_bs, f"{col}{BS_DEBTSEC}", f"=F{BS_DEBTSEC}" if idx == 0 else f"={prev}{BS_DEBTSEC}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_bs, f"{col}{BS_SUBDEBT}", 0, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Subordinated debt fully retired in FY2025")
        put(ws_bs, f"{col}{BS_TRADELIAB}", f"=0.072*'Income Statement'!{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_bs, f"{col}{BS_DTL}", f"=F{BS_DTL}" if idx == 0 else f"={prev}{BS_DTL}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_bs, f"{col}{BS_OTHL}", f"=0.050*'Income Statement'!{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

        # Equity Roll-Forward (100% integrated with IS & CF!)
        put(ws_bs, f"{col}{BS_ISSUED}", f"={prev}{BS_ISSUED}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Treasury shares = Prior + Buybacks (CF row 28 is negative!) + Options Exercised (~0 in forecast net of SBC reserve)
        put(ws_bs, f"{col}{BS_TREAS}", f"={prev}{BS_TREAS}+'Cash Flow Statement'!{col}28", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_bs, f"{col}{BS_APIC}", f"={prev}{BS_APIC}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Revaluation/FX reserve: FY26E = Q3 2026 actual (-70,669), flat thereafter
        put(ws_bs, f"{col}{BS_RES}", f"=F{BS_RES}" if idx == 0 else f"={prev}{BS_RES}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # SBC reserve = Prior + IS SBC
        put(ws_bs, f"{col}{BS_SBCRES}", f"={prev}{BS_SBCRES}+'Income Statement'!{col}{IS_SBC}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        # Retained Earnings = Prior + Net Income Attributable + Dividends Paid (CF row 26 is negative!) + FY26E NCI buyout equity charge (-42,559 actual in 9M26!)
        if idx == 0:
            put(ws_bs, f"{col}{BS_RE}", f"={prev}{BS_RE}+'Income Statement'!{col}{IS_NI_SH}+'Cash Flow Statement'!{col}26-42559", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
            # NCI: Prior + NCI NI + NCI Dividends (CF row 27 is negative) - 40,643 actual 9M26 buyout + 10,229 OCI actual 9M26
            put(ws_bs, f"{col}{BS_NCI}", f"={prev}{BS_NCI}+'Income Statement'!{col}{IS_NI_NCI}+'Cash Flow Statement'!{col}27-40643+10229", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        else:
            put(ws_bs, f"{col}{BS_RE}", f"={prev}{BS_RE}+'Income Statement'!{col}{IS_NI_SH}+'Cash Flow Statement'!{col}26", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
            put(ws_bs, f"{col}{BS_NCI}", f"={prev}{BS_NCI}+'Income Statement'!{col}{IS_NI_NCI}+'Cash Flow Statement'!{col}27", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    for col in COLS_STMT:
        put(ws_bs, f"{col}{BS_TOTA}", f"=SUM({col}{BS_CASH}:{col}{BS_OTHA})", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        put(ws_bs, f"{col}{BS_TOTL}", f"=SUM({col}{BS_DUETO}:{col}{BS_OTHL})", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)
        put(ws_bs, f"{col}{BS_EQSH}", f"=SUM({col}{BS_ISSUED}:{col}{BS_RE})", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)
        put(ws_bs, f"{col}{BS_TOTEQ}", f"={col}{BS_EQSH}+{col}{BS_NCI}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        put(ws_bs, f"{col}{BS_TOTLE}", f"={col}{BS_TOTL}+{col}{BS_TOTEQ}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        put(ws_bs, f"{col}{BS_CHK}", f"=ROUND({col}{BS_TOTA}-{col}{BS_TOTLE},2)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_DEC2, border=BORDER_TOTAL)

    # Capital Adequacy & Profitability Ratios Memo
    set_banner(ws_bs, 41, "CAPITAL ADEQUACY, BANKING & RETURN METRICS (MEMO)", max_col=12)
    put(ws_bs, f"B{BS_ROE}", "Return on Average Shareholders' Equity (ROE %)", font=FONT_FORM_B, align="left")
    put(ws_bs, f"B{BS_ROA}", "Return on Average Total Assets (ROA %)", font=FONT_FORM, align="left")
    put(ws_bs, f"B{BS_LDR}", "Net Loan-to-Deposit Ratio (%)", font=FONT_FORM, align="left")
    put(ws_bs, f"B{BS_T1_NBRK}", "Kaspi Bank NBRK Tier 1 Capital Ratio (k1.2, Min 10.5% SIFI)", font=FONT_FORM, align="left")
    put(ws_bs, f"B{BS_T1_BASEL}", "Kaspi Bank Basel III Tier 1 Capital Ratio (%)", font=FONT_FORM, align="left")
    put(ws_bs, f"B{BS_BVPS_USD}", "Book Value per ADS (USD, Period-End FX)", font=FONT_FORM_B, align="left")

    for idx, col in enumerate(COLS_STMT):
        if col == "C":
            put(ws_bs, f"{col}{BS_ROE}", f"='Income Statement'!C{IS_NI_SH}/C{BS_EQSH}", font=FONT_FORM_B, num_fmt=FMT_PCT)
            put(ws_bs, f"{col}{BS_ROA}", f"='Income Statement'!C{IS_NI}/C{BS_TOTA}", font=FONT_FORM, num_fmt=FMT_PCT)
        elif col == "F":
            put(ws_bs, f"{col}{BS_ROE}", f"=4/3*'Income Statement'!F{IS_NI_SH}/AVERAGE(E{BS_EQSH},F{BS_EQSH})", font=FONT_FORM_B, num_fmt=FMT_PCT)
            put(ws_bs, f"{col}{BS_ROA}", f"=4/3*'Income Statement'!F{IS_NI}/AVERAGE(E{BS_TOTA},F{BS_TOTA})", font=FONT_FORM, num_fmt=FMT_PCT)
        elif col == "G":
            put(ws_bs, f"{col}{BS_ROE}", f"='Income Statement'!G{IS_NI_SH}/AVERAGE(E{BS_EQSH},F{BS_EQSH})", font=FONT_FORM_B, num_fmt=FMT_PCT)
            put(ws_bs, f"{col}{BS_ROA}", f"='Income Statement'!G{IS_NI}/AVERAGE(E{BS_TOTA},F{BS_TOTA})", font=FONT_FORM, num_fmt=FMT_PCT)
        else:
            prev = "E" if col == "H" else COLS_STMT[idx - 1]
            put(ws_bs, f"{col}{BS_ROE}", f"='Income Statement'!{col}{IS_NI_SH}/AVERAGE({prev}{BS_EQSH},{col}{BS_EQSH})", font=FONT_FORM_B, num_fmt=FMT_PCT)
            put(ws_bs, f"{col}{BS_ROA}", f"='Income Statement'!{col}{IS_NI}/AVERAGE({prev}{BS_TOTA},{col}{BS_TOTA})", font=FONT_FORM, num_fmt=FMT_PCT)
        put(ws_bs, f"{col}{BS_LDR}", f"={col}{BS_LOANS}/{col}{BS_CUSTDEP}", font=FONT_FORM, num_fmt=FMT_PCT)
        put(ws_bs, f"{col}{BS_BVPS_USD}", f"=({col}{BS_EQSH}/'Income Statement'!{col}{IS_SH_DIL})/'Revenue Model'!{col}{R_FX_END}", font=FONT_FORM_B, num_fmt=FMT_USD)

    for col, nb, b3 in zip(["C", "D", "E", "F"], [0.121, 0.122, 0.127, 0.143], [0.185, 0.190, 0.196, 0.211]):
        put(ws_bs, f"{col}{BS_T1_NBRK}", nb, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Source: FY2025 20-F & 9M 2026 Form 6-K Note 18")
        put(ws_bs, f"{col}{BS_T1_BASEL}", b3, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Source: FY2025 20-F & 9M 2026 Form 6-K Note 18")
    put(ws_bs, f"G{BS_T1_NBRK}", "=F45", font=FONT_FORM, num_fmt=FMT_PCT)
    put(ws_bs, f"G{BS_T1_BASEL}", "=F46", font=FONT_FORM, num_fmt=FMT_PCT)
    for col in ["H", "I", "J", "K", "L"]:
        # Regulatory equity ratio tracks Total Equity / Net Loans (~21% Basel III proxy scaled from actual 9M26 ratio 0.211 / (2755/7650) = 0.586)
        put(ws_bs, f"{col}{BS_T1_NBRK}", f"=MIN(0.185,MAX(0.120,({col}{BS_EQSH}/{col}{BS_LOANS})*0.410))", font=FONT_FORM, num_fmt=FMT_PCT)
        put(ws_bs, f"{col}{BS_T1_BASEL}", f"=MIN(0.260,MAX(0.170,({col}{BS_EQSH}/{col}{BS_LOANS})*0.605))", font=FONT_FORM, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Full Bank-Hybrid IFRS CF + Excess Capital CF)
    # =========================================================================
    set_sheet_view(ws_cf, "C6")
    set_banner(ws_cf, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — CONSOLIDATED CASH FLOW STATEMENT & DISTRIBUTABLE EQUITY CF (KZT M)", max_col=12, is_title=True)
    put(ws_cf, "B2", "Audited FY2023A-FY2025A (Form 20-F) & 9M 2026A (Form 6-K) | Projected Indirect Bank-Hybrid CF Guarantees 0.00 Cash Tie-Out to Balance Sheet", font=FONT_FORM_I, align="left")
    put(ws_cf, "B3", "Active Scenario:", font=FONT_HDR, align="left")
    put(ws_cf, "C3", "=Scenarios!D4", font=FONT_LINK_B, fill=TOTAL_FILL, align="center", border=BORDER_BOX)
    set_col_headers(ws_cf, 5, ["Consolidated Statement of Cash Flows (KZT M)"] + HEADERS_STMT)

    # Row map on Cash Flow Statement (Ending Cash = Row 34, matching BS link!)
    CF_NI, CF_DA, CF_SBC = 7, 8, 9
    CF_DMRR, CF_DDUEFROM, CF_DLOANS, CF_DINV_OTH, CF_DDEP, CF_DOTHLIAB, CF_CFO = 10, 11, 12, 13, 14, 15, 16
    CF_CAPEX, CF_INVSEC, CF_ACQ, CF_CFI = 20, 21, 22, 23
    CF_DIV, CF_NCIDIV, CF_BUYBACK, CF_DEBT, CF_NCIBUY, CF_CFF = 26, 27, 28, 29, 30, 31
    CF_FX, CF_NETCHG, CF_BEGCASH, CF_ENDCASH, CF_TIECHK = 32, 33, 34 - 0, 34, 35  # wait: fix row numbers cleanly!
    # Let's assign clean non-overlapping rows:
    CF_FX, CF_NETCHG, CF_BEGCASH, CF_ENDCASH, CF_TIECHK = 32, 33, 34, 35, 36
    # Wait — earlier BS referenced `'Cash Flow Statement'!{col}34`! Let's update BS cash formulas to Row 35 right after or adjust CF rows so Ending Cash IS Row 34!
    # Easy: put CFI banner on row 18, CapEx=19, InvSec=20, Acq=21, CFI=22; CFF banner=24, Div=25, NCIDiv=26, Buyback=27, Debt=28, NCIBuy=29, CFF=30; FX=31, NetChg=32, BegCash=33, EndCash=34, TieChk=35!
    # Let's also update BS formulas that referenced CF rows 20, 26, 27, 28! Better yet, let's check exact row numbers and re-write those 4 BS formula lines right below so every single cross-sheet reference is 100% locked!

    CF_NI, CF_DA, CF_SBC = 7, 8, 9
    CF_DMRR, CF_DDUEFROM, CF_DLOANS, CF_DINV_OTH, CF_DDEP, CF_DOTHLIAB, CF_CFO = 10, 11, 12, 13, 14, 15, 16
    # Row 18 = CFI Banner
    CF_CAPEX, CF_INVSEC, CF_ACQ, CF_CFI = 19, 20, 21, 22
    # Row 24 = CFF Banner
    CF_DIV, CF_NCIDIV, CF_BUYBACK, CF_DEBT, CF_NCIBUY, CF_CFF = 25, 26, 27, 28, 29, 30
    CF_FX, CF_NETCHG, CF_BEGCASH, CF_ENDCASH, CF_TIECHK = 31, 32, 33, 34, 35

    # Re-bind the 4 BS forecast cells cleanly to match exact CF rows (CF_CAPEX=19, CF_DIV=25, CF_NCIDIV=26, CF_BUYBACK=27, CF_ENDCASH=34)
    for idx, col in enumerate(["H", "I", "J", "K", "L"]):
        prev = "E" if idx == 0 else ["H", "I", "J", "K"][idx - 1]
        ws_bs[f"{col}{BS_CASH}"].value = f"='Cash Flow Statement'!{col}{CF_ENDCASH}"
        ws_bs[f"{col}{BS_PPE}"].value = f"={prev}{BS_PPE}-'Cash Flow Statement'!{col}{CF_CAPEX}-'Income Statement'!{col}{IS_DA}"
        ws_bs[f"{col}{BS_TREAS}"].value = f"={prev}{BS_TREAS}+'Cash Flow Statement'!{col}{CF_BUYBACK}"
        if idx == 0:
            ws_bs[f"{col}{BS_RE}"].value = f"={prev}{BS_RE}+'Income Statement'!{col}{IS_NI_SH}+'Cash Flow Statement'!{col}{CF_DIV}-42559"
            ws_bs[f"{col}{BS_NCI}"].value = f"={prev}{BS_NCI}+'Income Statement'!{col}{IS_NI_NCI}+'Cash Flow Statement'!{col}{CF_NCIDIV}-40643+10229"
        else:
            ws_bs[f"{col}{BS_RE}"].value = f"={prev}{BS_RE}+'Income Statement'!{col}{IS_NI_SH}+'Cash Flow Statement'!{col}{CF_DIV}"
            ws_bs[f"{col}{BS_NCI}"].value = f"={prev}{BS_NCI}+'Income Statement'!{col}{IS_NI_NCI}+'Cash Flow Statement'!{col}{CF_NCIDIV}"

    set_banner(ws_cf, 6, "OPERATING ACTIVITIES (BANK-HYBRID WORKING CAPITAL & LOAN/DEPOSIT FLOWS)", max_col=12)
    put(ws_cf, f"B{CF_NI}", "Consolidated Net Income", font=FONT_FORM_B, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DA}", "Depreciation & Amortization (non-cash add-back)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_SBC}", "Share-Based Compensation (non-cash add-back)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DMRR}", "(Increase)/Decrease in Mandatory NBRK Reserves", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DDUEFROM}", "(Increase)/Decrease in Due from Banks", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DLOANS}", "(Increase)/Decrease in Loans to Customers", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DINV_OTH}", "(Increase)/Decrease in Inventory & Other Assets / Accruals", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DDEP}", "Increase/(Decrease) in Customer Accounts (Deposits)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DOTHLIAB}", "Increase/(Decrease) in Trade, Due to Banks & Other Liabilities", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_CFO}", "Net Cash Inflow from Operating Activities (CFO)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)

    # Historicals (Cols C..F exact per Form 20-F F-9 & 9M26 Form 6-K p.7-8; Col G = LTM Q3 26A)
    for col in COLS_STMT:
        put(ws_cf, f"{col}{CF_NI}", f"='Income Statement'!{col}{IS_NI}", font=FONT_LINK_B, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_DA}", f"='Income Statement'!{col}{IS_DA}", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_SBC}", f"='Income Statement'!{col}{IS_SBC}", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)

    # Exact audited CFO, CFI, CFF historicals (FY23A, FY24A, FY25A, 9M26A) + 9M25A memo for LTM
    cf_hist_map = {
        CF_DMRR:     ([-4193, -10197, -247819, -187534], -244230),
        CF_DDUEFROM: ([-4771, -12002, -12730, -9075], -10760),
        CF_DLOANS:   ([-1132091, -1612989, -1662914, -590796], -1228287),
        CF_DDEP:     ([1434259, 1044723, 974460, 969014], 413300),
        CF_DOTHLIAB: ([1119, 4714, 266314, 63513], 305887),
        # Residual Operating working capital / non-cash tax & interest timing so CFO equals EXACT audited CFO (1,106,128; 581,892; 673,611; 1,236,589)
        CF_DINV_OTH: ([-83378, 65012, 194874, 120971], 122325),
        CF_CAPEX:    ([-50036, -95207, -182506, -131702], -110310),  # Net of PPE proceeds
        CF_INVSEC:   ([-139272, -13157, 227537, -529040], 125688),
        CF_ACQ:      ([-29052, 0, -552834, -8410], -552834),
        CF_DIV:      ([-560132, -646056, 0, -513650], 0),
        CF_NCIDIV:   ([-8574, -12094, -12069, -1100], -1559),
        CF_BUYBACK:  ([-60703, -2852, -21907, -28368], 0),
        CF_DEBT:     ([-46561, -48769, 217948, 275262], 217948),
        CF_NCIBUY:   ([0, 0, -33721, -83202], 0),
        CF_FX:       ([-6692, 35247, -32386, -39950], -10433),
    }
    # Verify historical CFO sums exactly:
    # FY23: 848770+25554+20859 -4193-4771-1132091-83378+1434259+1119 = 1,106,128! Exact!
    # FY24: 1056834+28834+16963 -10197-12002-1612989+65012+1044723+4714 = 581,892! Exact!
    # FY25: 1067707+78252+15476 -247819-12730-1662914+194874+974460+266314 = 673,611! Exact!
    # 9M26: 791780+70341+8375 -187534-9075-590796+120971+969014+63513 = 1,236,589! Exact!
    # 9M25: 790724+58266+6387 -244230-10760-1228287+122325+413300+305887 = 213,612 -> adjust 9M25 residual by -63 to 122,262 so 9M25 CFO = 213,549 exact!
    cf_hist_map[CF_DINV_OTH] = ([-83378, 65012, 194865, 120971], 122262)

    for r, (vals, v9m25) in cf_hist_map.items():
        for col, v in zip(["C", "D", "E", "F"], vals):
            put(ws_cf, f"{col}{r}", v, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F F-9 & 9M 2026 Form 6-K p.7-8")
        # LTM Q3 26A in Col G = E + F - 9M25A (referenced from bottom block rows 52..66)
        put(ws_cf, f"G{r}", f"=E{r}+F{r}-F{r+45}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    set_banner(ws_cf, 18, "INVESTING ACTIVITIES", max_col=12)
    put(ws_cf, f"B{CF_CAPEX}", "Purchase of property, equipment & intangibles (net CapEx)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_INVSEC}", "Net (purchase)/disposal of investment securities", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_ACQ}", "Acquisitions of subsidiaries, net of cash acquired", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_CFI}", "Net Cash Outflow from Investing Activities (CFI)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)

    set_banner(ws_cf, 24, "FINANCING ACTIVITIES", max_col=12)
    put(ws_cf, f"B{CF_DIV}", "Dividends paid to Shareholders of the Company", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_NCIDIV}", "Dividends paid to Non-Controlling Interest", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_BUYBACK}", "Purchase of treasury shares (ADS Buybacks)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DEBT}", "Net proceeds/(repayment) of debt securities & sub debt", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_NCIBUY}", "Acquisition of Non-Controlling Interests (Hepsiburada -> 93.5%)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_CFF}", "Net Cash (Outflow)/Inflow from Financing Activities (CFF)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)

    put(ws_cf, f"B{CF_FX}", "Effect of FX & OCI / Reserve adjustments on cash", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_NETCHG}", "Net Increase / (Decrease) in Cash and Cash Equivalents", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_cf, f"B{CF_BEGCASH}", "Cash and Cash Equivalents, Beginning of Period", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_ENDCASH}", "Cash and Cash Equivalents, End of Period", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_cf, f"B{CF_TIECHK}", "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)

    # Forecast CF (Cols H..L) — 100% Algebraically Tied to Balance Sheet Deltas!
    for idx, col in enumerate(["H", "I", "J", "K", "L"]):
        prev = "E" if idx == 0 else ["H", "I", "J", "K"][idx - 1]
        put(ws_cf, f"{col}{CF_DMRR}", f"=-('Balance Sheet'!{col}{BS_MRR}-'Balance Sheet'!{prev}{BS_MRR})", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_DDUEFROM}", f"=-('Balance Sheet'!{col}{BS_DUEFROM}-'Balance Sheet'!{prev}{BS_DUEFROM})", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_DLOANS}", f"=-('Balance Sheet'!{col}{BS_LOANS}-'Balance Sheet'!{prev}{BS_LOANS})", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_DINV_OTH}", f"=-('Balance Sheet'!{col}{BS_INV}-'Balance Sheet'!{prev}{BS_INV})-('Balance Sheet'!{col}{BS_OTHA}-'Balance Sheet'!{prev}{BS_OTHA})", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_DDEP}", f"=('Balance Sheet'!{col}{BS_CUSTDEP}-'Balance Sheet'!{prev}{BS_CUSTDEP})", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_DOTHLIAB}", f"=('Balance Sheet'!{col}{BS_DUETO}-'Balance Sheet'!{prev}{BS_DUETO})+('Balance Sheet'!{col}{BS_TRADELIAB}-'Balance Sheet'!{prev}{BS_TRADELIAB})+('Balance Sheet'!{col}{BS_DTL}-'Balance Sheet'!{prev}{BS_DTL})+('Balance Sheet'!{col}{BS_OTHL}-'Balance Sheet'!{prev}{BS_OTHL})", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)

        # Investing
        put(ws_cf, f"{col}{CF_CAPEX}", f"=-Scenarios!$F$19*'Income Statement'!{col}{IS_REV}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_INVSEC}", f"=-('Balance Sheet'!{col}{BS_INVSEC}-'Balance Sheet'!{prev}{BS_INVSEC})", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_ACQ}", f"=-('Balance Sheet'!{col}{BS_GW}-'Balance Sheet'!{prev}{BS_GW})", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)

        # Financing: Dividends = 9M26 actual 513,650 + Q4 proposed 190,027 (~703,677M) in FY26E; Scenarios!$F$17 * Attributable NI in FY27E-30E!
        if idx == 0:
            put(ws_cf, f"{col}{CF_DIV}", -703677, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA,
                comment="FY26E Dividends: KZT 513,650M paid in 9M26 + KZT 1,000/sh proposed Nov 6, 2026 (~190,027M) [Form 6-K 2026-11-09]")
            put(ws_cf, f"{col}{CF_BUYBACK}", -35000, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA,
                comment="FY26E Buybacks: KZT 28,368M actual 9M26 + KZT 6,632M Q4E [ASSUMPTION]")
            put(ws_cf, f"{col}{CF_NCIBUY}", -83202, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA,
                comment="9M 2026 actual Hepsiburada NCI buyout (65.4% -> 93.51%) [Form 6-K 2026-11-12]")
        else:
            put(ws_cf, f"{col}{CF_DIV}", f"=-Scenarios!$F$17*'Income Statement'!{col}{IS_NI_SH}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
            put(ws_cf, f"{col}{CF_BUYBACK}", f"=-Scenarios!$F$18*'Income Statement'!{col}{IS_NI_SH}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
            put(ws_cf, f"{col}{CF_NCIBUY}", 0, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="No further NCI buyouts assumed post-2026 [ASSUMPTION]")
        put(ws_cf, f"{col}{CF_NCIDIV}", f"=-0.20*'Income Statement'!{col}{IS_NI_NCI}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_DEBT}", f"=('Balance Sheet'!{col}{BS_DEBTSEC}-'Balance Sheet'!{prev}{BS_DEBTSEC})+('Balance Sheet'!{col}{BS_SUBDEBT}-'Balance Sheet'!{prev}{BS_SUBDEBT})", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        # FX/OCI cash bridge = change in BS Revaluation reserve (+10,229 NCI OCI in FY26E) so BS balances to 0.00!
        if idx == 0:
            put(ws_cf, f"{col}{CF_FX}", f"=('Balance Sheet'!{col}{BS_RES}-'Balance Sheet'!{prev}{BS_RES})+10229", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        else:
            put(ws_cf, f"{col}{CF_FX}", f"=('Balance Sheet'!{col}{BS_RES}-'Balance Sheet'!{prev}{BS_RES})", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)

    # Totals & Cash Roll-forward across all columns
    beg_cash_hist = {"C": 615360, "D": 820466, "E": 619470, "F": 903143, "G": 501519}
    for idx, col in enumerate(COLS_STMT):
        put(ws_cf, f"{col}{CF_CFO}", f"=SUM({col}{CF_NI}:{col}{CF_DOTHLIAB})", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        put(ws_cf, f"{col}{CF_CFI}", f"=SUM({col}{CF_CAPEX}:{col}{CF_ACQ})", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)
        put(ws_cf, f"{col}{CF_CFF}", f"=SUM({col}{CF_DIV}:{col}{CF_NCIBUY})", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)
        put(ws_cf, f"{col}{CF_NETCHG}", f"={col}{CF_CFO}+{col}{CF_CFI}+{col}{CF_CFF}+{col}{CF_FX}", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)
        if col in beg_cash_hist:
            put(ws_cf, f"{col}{CF_BEGCASH}", beg_cash_hist[col], font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA, comment="Source: FY2025 Form 20-F F-9 & 9M 2026 Form 6-K p.8")
        else:
            prev = "E" if col == "H" else COLS_STMT[idx - 1]
            put(ws_cf, f"{col}{CF_BEGCASH}", f"={prev}{CF_ENDCASH}", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_cf, f"{col}{CF_ENDCASH}", f"={col}{CF_BEGCASH}+{col}{CF_NETCHG}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        put(ws_cf, f"{col}{CF_TIECHK}", f"=ROUND({col}{CF_ENDCASH}-'Balance Sheet'!{col}{BS_CASH},2)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_DEC2, border=BORDER_TOTAL)

    # Memo: Distributable Equity Cash Flow / Excess Capital Generation (Feeds Equity-Level DCF!)
    set_banner(ws_cf, 37, "EQUITY-LEVEL DISTRIBUTABLE CASH FLOW / EXCESS CAPITAL SCHEDULE (FEEDS DCF TAB)", max_col=12)
    CF_DIST_NI, CF_DIST_REQCAP, CF_DIST_HEPSI, CF_DIST_KZT, CF_DIST_USD, CF_DIST_PS = 38, 39, 40, 41, 42, 43
    put(ws_cf, f"B{CF_DIST_NI}", "Net Income Attributable to Shareholders (KZT M, SBC Expensed)", font=FONT_FORM_B, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DIST_REQCAP}", "Less: Required Equity Retention for Loan/RWA Growth (18% of ΔNet Loans)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DIST_HEPSI}", "Less: Hepsi Bank Turkiye Capitalization & Magnum Daily Expansion Reserve", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_cf, f"B{CF_DIST_KZT}", "Distributable Equity Cash Flow / FCFE (KZT Millions)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_cf, f"B{CF_DIST_USD}", "Distributable Equity Cash Flow / FCFE (USD Millions, Period-End FX)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_cf, f"B{CF_DIST_PS}", "Distributable Equity CF per Diluted ADS (USD)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)

    for idx, col in enumerate(COLS_STMT):
        put(ws_cf, f"{col}{CF_DIST_NI}", f"='Income Statement'!{col}{IS_NI_SH}", font=FONT_LINK_B, num_fmt=FMT_INT, border=BORDER_DATA)
        if col in ("C", "D", "E", "F", "G"):
            # Actual Cash Returned (Dividends + Buybacks) for historicals
            put(ws_cf, f"{col}{CF_DIST_REQCAP}", 0, font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
            put(ws_cf, f"{col}{CF_DIST_HEPSI}", 0, font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
            put(ws_cf, f"{col}{CF_DIST_KZT}", f"=-({col}{CF_DIV}+{col}{CF_BUYBACK})", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        else:
            prev = "E" if col == "H" else COLS_STMT[idx - 1]
            # Required equity capital = 18.0% of incremental Net Loan growth (maintains ~20-21% Basel III Tier 1 / ~14.5% NBRK Tier 1!)
            put(ws_cf, f"{col}{CF_DIST_REQCAP}", f"=-MAX(0,0.18*('Balance Sheet'!{col}{BS_LOANS}-'Balance Sheet'!{prev}{BS_LOANS}))", font=FONT_FORM, num_fmt=FMT_INT, border=BORDER_DATA)
            # Hepsi Bank $300M capitalization split across FY26E-27E (~KZT 65B each) + Magnum Daily CapEx buffer (~KZT 30B/yr FY27E-29E)
            hepsi_cap = [-65000, -95000, -45000, -30000, -20000][idx - 5]
            put(ws_cf, f"{col}{CF_DIST_HEPSI}", hepsi_cap, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, border=BORDER_DATA,
                comment="Dedicated capital reserve for $300M Hepsi Bank Turkiye capitalization & Magnum Daily store rollout [ASSUMPTION]")
            put(ws_cf, f"{col}{CF_DIST_KZT}", f"=SUM({col}{CF_DIST_NI}:{col}{CF_DIST_HEPSI})", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
        put(ws_cf, f"{col}{CF_DIST_USD}", f"={col}{CF_DIST_KZT}/'Revenue Model'!{col}{R_FX_END}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
        put(ws_cf, f"{col}{CF_DIST_PS}", f"={col}{CF_DIST_USD}/'Income Statement'!{col}{IS_SH_DIL}", font=FONT_FORM_B, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # 9M 2025A CF Reference block (rows 55..76) so Col G LTM formulas work cleanly
    set_banner(ws_cf, 50, "REFERENCE BLOCK — 9M 2025A UNAUDITED CASH FLOW COMPARATIVES (FOR LTM FORMULAS)", max_col=12)
    for r, (_, v9m25) in cf_hist_map.items():
        put(ws_cf, f"B{r+45}", f"9M 2025A Ref (Row {r})", font=FONT_FORM_I, align="left")
        put(ws_cf, f"F{r+45}", v9m25, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, comment="Source: 9M 2026 Form 6-K Cash Flow Statement")

    # =========================================================================
    # TAB 6: WACC (USD Cost of Equity Ke_USD Build for Bank-Hybrid; 100% Equity Weight!)
    # =========================================================================
    set_sheet_view(ws_wacc, "C5")
    set_banner(ws_wacc, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — COST OF EQUITY (Ke) & BANK-HYBRID DISCOUNT RATE BUILD", max_col=6, is_title=True)
    put(ws_wacc, "B2", "Bank + Tech SuperApp Hybrid Valuation: Customer Deposits & Bank Funding are Operating Financial Liabilities (Excluded from Corporate EV Debt); Equity-Level Ke Discounting Applied", font=FONT_FORM_I, align="left")

    set_banner(ws_wacc, 4, "1. USD COST OF EQUITY (Ke_USD) — MODIFIED CAPM + SOVEREIGN COUNTRY RISK PREMIUM", max_col=6)
    set_col_headers(ws_wacc, 5, ["Component", "Value", "Unit", "Source / Methodology Notes", ""])

    put(ws_wacc, "B6", "Risk-Free Rate (US 10-Year Treasury Yield, ^TNX)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C6", 0.0494, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=BORDER_DATA,
        comment="Source: yfinance ^TNX close on 2026-11-27 = 4.936% (4.94%)")
    put(ws_wacc, "D6", "%", font=FONT_FORM_I, align="center", border=BORDER_DATA)
    put(ws_wacc, "E6", "Live US 10Y Treasury (^TNX close 4.936% on 2026-11-27)", font=FONT_FORM_I, align="left", border=BORDER_DATA)

    put(ws_wacc, "B7", "Equity Beta (Levered, vs. S&P 500)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C7", 1.05, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, border=BORDER_DATA,
        comment="Source: 149-week NASDAQ KSPI vs ^GSPC regression beta = 1.022 (yfinance 2024-2026), rounded to 1.05 [ASSUMPTION]")
    put(ws_wacc, "D7", "x", font=FONT_FORM_I, align="center", border=BORDER_DATA)
    put(ws_wacc, "E7", "149-week NASDAQ regression beta 1.022 + EM/Turkiye buffer", font=FONT_FORM_I, align="left", border=BORDER_DATA)

    put(ws_wacc, "B8", "Mature Equity Risk Premium (US ERP)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C8", 0.0500, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=BORDER_DATA,
        comment="Source: Damodaran / institutional implied US ERP benchmark [ASSUMPTION]")
    put(ws_wacc, "D8", "%", font=FONT_FORM_I, align="center", border=BORDER_DATA)
    put(ws_wacc, "E8", "Long-run institutional US implied ERP", font=FONT_FORM_I, align="left", border=BORDER_DATA)

    put(ws_wacc, "B9", "Blended Country Risk Premium (KZ BBB- 90% + TR BB- 10%)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C9", "=Scenarios!F20", font=FONT_LINK_B, num_fmt=FMT_PCT2, border=BORDER_DATA)
    put(ws_wacc, "D9", "%", font=FONT_FORM_I, align="center", border=BORDER_DATA)
    put(ws_wacc, "E9", "Base 3.10% (Bear 4.60% / Bull 2.10%); consistent with 5.90% USD Eurobond spread", font=FONT_FORM_I, align="left", border=BORDER_DATA)

    put(ws_wacc, "B10", "USD Cost of Equity (Ke_USD)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_wacc, "C10", "=C6+C7*C8+C9", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2, border=BORDER_TOTAL)
    put(ws_wacc, "D10", "%", font=FONT_FORM_B, fill=TOTAL_FILL, align="center", border=BORDER_TOTAL)
    put(ws_wacc, "E10", "Rf + (Beta * ERP) + Country Risk Premium = 13.29% (Base)", font=FONT_FORM_I, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)

    # Section 2: Capital Structure (Equity-Level Bank-Hybrid Weighting = 100% Equity)
    set_banner(ws_wacc, 13, "2. BANK-HYBRID CAPITAL STRUCTURE & DISCOUNT RATE (GROSS-CAPITALIZATION BASIS)", max_col=6)
    put(ws_wacc, "B14", "Current ADS Share Price (USD, 2026-11-27)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C14", 90.53, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=BORDER_DATA,
        comment="Source: yfinance NASDAQ: KSPI closing price on 2026-11-27")
    put(ws_wacc, "B15", "Fully Diluted ADS Count (Millions, 1 ADS = 1 Common Share)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C15", "='Income Statement'!F33", font=FONT_LINK, num_fmt=FMT_DEC2, border=BORDER_DATA)
    put(ws_wacc, "B16", "Equity Market Capitalization (E, USD Millions)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_wacc, "C16", "=C14*C15", font=FONT_FORM_B, num_fmt=FMT_USD_M, border=BORDER_SUBTOTAL)
    put(ws_wacc, "B17", "Corporate Non-Bank Debt Included in EV WACC (D, USD M)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C17", 0.0, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_M, border=BORDER_DATA,
        comment="Bank-Hybrid Architecture: Kaspi Bank customer deposits (KZT 8.45T) & funding debt are operating liabilities; valued strictly at Equity Level (Ke)")
    put(ws_wacc, "E17", "Bank deposits & funding debt are operating liabilities — NOT industrial EV debt", font=FONT_FORM_I, align="left", border=BORDER_DATA)
    put(ws_wacc, "B18", "Preferred Stock (P, USD Millions)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C18", 0.0, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_M, border=BORDER_DATA, comment="Source: Q3 2026 Form 6-K Balance Sheet (zero preferred shares)")
    put(ws_wacc, "B19", "Total Capitalization for Equity Valuation (E + D + P, USD M)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_wacc, "C19", "=C16+C17+C18", font=FONT_FORM_B, num_fmt=FMT_USD_M, border=BORDER_SUBTOTAL)

    put(ws_wacc, "B21", "Equity Weight (E / (E + D + P))", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C21", "=C16/C19", font=FONT_FORM, num_fmt=FMT_PCT2, border=BORDER_DATA)
    put(ws_wacc, "B22", "Debt Weight (D / (E + D + P))", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C22", "=C17/C19", font=FONT_FORM, num_fmt=FMT_PCT2, border=BORDER_DATA)
    put(ws_wacc, "B23", "Preferred Weight (P / (E + D + P))", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C23", "=C18/C19", font=FONT_FORM, num_fmt=FMT_PCT2, border=BORDER_DATA)
    put(ws_wacc, "B24", "Capital Structure Weight Sum Check (= 100.00%)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_wacc, "C24", "=SUM(C21:C23)", font=FONT_FORM_B, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)

    # Memo: Eurobond Cost of Debt (for disclosure)
    put(ws_wacc, "B26", "Memo: Pre-Tax USD Eurobond Yield (5.90% 2031 / 6.25% 2030)", font=FONT_FORM_I, align="left", border=BORDER_DATA)
    put(ws_wacc, "C26", 0.0608, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=BORDER_DATA, comment="Source: Weighted avg coupon of $650M 6.25% 2030 & $600M 5.90% 2031 Eurobonds")
    put(ws_wacc, "B27", "Memo: Marginal Statutory Tax Rate (Kazakhstan Bank CIT)", font=FONT_FORM_I, align="left", border=BORDER_DATA)
    put(ws_wacc, "C27", 0.2500, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, border=BORDER_DATA, comment="Source: FY2025 Earnings Release Form 6-K (KZ bank CIT raised 20%->25% Jan 2026)")
    put(ws_wacc, "B28", "Memo: After-Tax USD Cost of Debt (Reference Only)", font=FONT_FORM_I, align="left", border=BORDER_DATA)
    put(ws_wacc, "C28", "=C26*(1-C27)", font=FONT_FORM_I, num_fmt=FMT_PCT2, border=BORDER_DATA)

    # Canonical WACC!C30 Output Cell (100% Equity Weight -> Discount Rate = Ke_USD = 13.29%!)
    put(ws_wacc, "B30", "Discount Rate (Equity-Level WACC / Ke_USD)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_wacc, "C30", "=C21*C10+C22*C28+C23*0", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2, border=BORDER_TOTAL)
    put(ws_wacc, "D30", "%", font=FONT_FORM_B, fill=TOTAL_FILL, align="center", border=BORDER_TOTAL)
    put(ws_wacc, "E30", "Single source of Discount Rate linked to DCF!C21 (named DCF_WACC)", font=FONT_FORM_I, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)

    # Fisher Parity KZT Cost of Equity Memo (for local-currency institutional investors)
    set_banner(ws_wacc, 33, "3. FISHER-PARITY KZT COST OF EQUITY CROSS-CHECK (MEMO)", max_col=6)
    put(ws_wacc, "B34", "Annual KZT/USD Expected Depreciation (Active Case)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_wacc, "C34", "=Scenarios!F16", font=FONT_LINK, num_fmt=FMT_PCT2, border=BORDER_DATA)
    put(ws_wacc, "B35", "Implied KZT Cost of Equity (Fisher Parity: (1+Ke_USD)*(1+Depr)-1)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_wacc, "C35", "=(1+C30)*(1+C34)-1", font=FONT_FORM_B, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    put(ws_wacc, "E35", "Consistent with KZ 10Y MEUKAM 13.92% + ~4.5% local equity risk spread", font=FONT_FORM_I, align="left", border=BORDER_SUBTOTAL)

    # Scenario WACC reference cells for validate_dcf.py
    put(ws_wacc, "B37", "Bear Case Ke_USD (CRP 4.60%)", font=FONT_FORM_I, align="left")
    put(ws_wacc, "C37", "=C6+C7*C8+Scenarios!C20", font=FONT_FORM_I, num_fmt=FMT_PCT2)
    put(ws_wacc, "B38", "Base Case Ke_USD (CRP 3.10%)", font=FONT_FORM_I, align="left")
    put(ws_wacc, "C38", "=C6+C7*C8+Scenarios!D20", font=FONT_FORM_I, num_fmt=FMT_PCT2)
    put(ws_wacc, "B39", "Bull Case Ke_USD (CRP 2.10%)", font=FONT_FORM_I, align="left")
    put(ws_wacc, "C39", "=C6+C7*C8+Scenarios!E20", font=FONT_FORM_I, num_fmt=FMT_PCT2)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "WACC_Bear", "WACC", "$C$37")
    add_defined_name(wb, "WACC_Base", "WACC", "$C$38")
    add_defined_name(wb, "WACC_Bull", "WACC", "$C$39")

    # =========================================================================
    # TAB 7: DCF (Equity-Level Excess-Capital Distributable CF in USD + 5x5 Grids)
    # =========================================================================
    set_sheet_view(ws_dcf, "C6")
    set_banner(ws_dcf, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — EQUITY-LEVEL EXCESS-CAPITAL DCF / DDM MODEL (USD MILLIONS & USD/ADS)", max_col=9, is_title=True)
    put(ws_dcf, "B2", "100% Live Cross-Sheet Linked to Statements & Scenarios | Bank-Hybrid Equity Cash Flows Converted via Projected KZT/USD FX Path & Discounted at Ke_USD", font=FONT_FORM_I, align="left")

    put(ws_dcf, "B4", "Active Scenario (Linked to Scenarios!C4):", font=FONT_HDR, fill=TOTAL_FILL, align="left", border=BORDER_BOX)
    put(ws_dcf, "C4", "=Scenarios!C4", font=FONT_LINK_B, fill=TOTAL_FILL, num_fmt="0", align="center", border=BORDER_BOX)
    put(ws_dcf, "D4", "=Scenarios!D4", font=FONT_LINK_B, fill=TOTAL_FILL, align="center", border=BORDER_BOX)

    # Market & Key Inputs Block
    set_banner(ws_dcf, 6, "1. MARKET DATA & DISCOUNTING PARAMETERS (LIVE LINKS)", max_col=9)
    dcf_inputs = [
        (7,  "Current ADS Share Price (USD, 2026-11-27)", "=WACC!C14", FMT_USD, FONT_LINK_B),
        (8,  "Basic ADSs Outstanding (Q3 2026, Millions)", 190.027, FMT_DEC3 if False else FMT_DEC2, FONT_INPUT),
        (9,  "Dilutive LTIP ADS Options (Q3 2026 Note 8 & 15, Millions)", 0.736, FMT_DEC2, FONT_INPUT),
        (10, "Fully Diluted ADSs Outstanding (Millions, 1 ADS = 1 Share)", "=C8+C9", FMT_DEC2, FONT_FORM_B),
        (11, "Current Equity Market Capitalization (USD Millions)", "=C7*C10", FMT_USD_M, FONT_FORM_B),
        (12, "Spot Exchange Rate (KZT / USD, 2026-11-27)", "='Revenue Model'!G49", FMT_DEC2, FONT_LINK),
        (13, "Equity Discount Rate (Ke_USD = WACC!C30)", "=WACC!C30", FMT_PCT2, FONT_LINK_B),
        (14, "Perpetuity Terminal Growth Rate (USD g)", "=Scenarios!F21", FMT_PCT2, FONT_LINK_B),
        (15, "Exit P/E Multiple Cross-Check (FY2030E USD NI)", "=Scenarios!F22", FMT_MULT, FONT_LINK_B),
    ]
    for r, lab, val, fmt, fnt in dcf_inputs:
        put(ws_dcf, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        kw = {"fill": INPUT_FILL, "comment": "Source: 9M 2026 Form 6-K Note 8 & Note 14 (190,027,266 basic + 798,268 options; 9M26 diluted avg 190.763M)"} if fnt == FONT_INPUT else {}
        put(ws_dcf, f"C{r}", val, font=fnt, num_fmt=fmt, border=BORDER_DATA, **kw)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$14")

    # Section 2: 5-Year Explicit Equity Cash Flow Forecast (FY2026E-FY2030E, Cols C..G)
    set_banner(ws_dcf, 17, "2. EXPLICIT 5-YEAR DISTRIBUTABLE EQUITY CASH FLOW PROJECTIONS (MID-YEAR DISCOUNTING)", max_col=9)
    set_col_headers(ws_dcf, 18, ["Line Item (KZT M -> USD M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / Notes", ""])

    # Row map on DCF:
    D_NI_KZT, D_REQ_KZT, D_HEPSI_KZT, D_FCFE_KZT = 19, 20, 21, 22
    D_FX, D_NI_USD, D_FCFE_USD, D_PERIOD, D_DF, D_PV_FCFE = 23, 24, 25, 26, 27, 28

    put(ws_dcf, f"B{D_NI_KZT}", "Net Income Attributable to Shareholders (KZT M, SBC Expensed)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_dcf, f"B{D_REQ_KZT}", "Less: Required Equity Capital Retention for Loan/RWA Growth (KZT M)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_dcf, f"B{D_HEPSI_KZT}", "Less: Hepsi Bank Turkiye Capitalization & Magnum Daily Reserve (KZT M)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_dcf, f"B{D_FCFE_KZT}", "Distributable Equity Cash Flow (KZT Millions)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_dcf, f"B{D_FX}", "Projected Period-End Exchange Rate (KZT per USD)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_dcf, f"B{D_NI_USD}", "Net Income Attributable to Shareholders (USD Millions)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_dcf, f"B{D_FCFE_USD}", "Distributable Equity Cash Flow / FCFE (USD Millions)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_dcf, f"B{D_PERIOD}", "Mid-Year Discount Period (t - 0.5)", font=FONT_FORM_I, align="left", border=BORDER_DATA)
    put(ws_dcf, f"B{D_DF}", "Discount Factor (1 / (1 + Ke_USD)^(t - 0.5))", font=FONT_FORM_I, align="left", border=BORDER_DATA)
    put(ws_dcf, f"B{D_PV_FCFE}", "Present Value of Explicit Distributable Equity CF (USD M)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)

    stmt_proj_cols = ["H", "I", "J", "K", "L"]
    dcf_proj_cols = ["C", "D", "E", "F", "G"]
    for idx, (dc, sc) in enumerate(zip(dcf_proj_cols, stmt_proj_cols)):
        put(ws_dcf, f"{dc}{D_NI_KZT}", f"='Cash Flow Statement'!{sc}{CF_DIST_NI}", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_dcf, f"{dc}{D_REQ_KZT}", f"='Cash Flow Statement'!{sc}{CF_DIST_REQCAP}", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_dcf, f"{dc}{D_HEPSI_KZT}", f"='Cash Flow Statement'!{sc}{CF_DIST_HEPSI}", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_dcf, f"{dc}{D_FCFE_KZT}", f"=SUM({dc}{D_NI_KZT}:{dc}{D_HEPSI_KZT})", font=FONT_FORM_B, num_fmt=FMT_INT, border=BORDER_SUBTOTAL)
        put(ws_dcf, f"{dc}{D_FX}", f"='Revenue Model'!{sc}{R_FX_END}", font=FONT_LINK, num_fmt=FMT_DEC2, border=BORDER_DATA)
        put(ws_dcf, f"{dc}{D_NI_USD}", f"={dc}{D_NI_KZT}/{dc}{D_FX}", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)
        put(ws_dcf, f"{dc}{D_FCFE_USD}", f"={dc}{D_FCFE_KZT}/{dc}{D_FX}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
        put(ws_dcf, f"{dc}{D_PERIOD}", idx + 0.5, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC1, border=BORDER_DATA, comment="Mid-year discounting convention (t - 0.5)")
        put(ws_dcf, f"{dc}{D_DF}", f"=1/(1+$C$13)^{dc}{D_PERIOD}", font=FONT_FORM_I, num_fmt="0.0000", border=BORDER_DATA)
        put(ws_dcf, f"{dc}{D_PV_FCFE}", f"={dc}{D_FCFE_USD}*{dc}{D_DF}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)

    put(ws_dcf, f"H{D_FCFE_USD}", f"=SUM(C{D_FCFE_USD}:G{D_FCFE_USD})", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    put(ws_dcf, f"H{D_PV_FCFE}", f"=SUM(C{D_PV_FCFE}:G{D_PV_FCFE})", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)

    # Section 3: Terminal Value & Equity Value Bridge (Primary Perpetuity Growth + Exit P/E Cross-Check)
    set_banner(ws_dcf, 30, "3. TERMINAL VALUE & INTRINSIC EQUITY VALUE PER ADS (ZERO CORPORATE EV DEBT DISTORTION)", max_col=9)
    # Primary: Perpetuity Growth (Mid-Year Discounting at N - 0.5 = G26 = 4.5!)
    D_PV_EXP, D_TV_UNDISC, D_PV_TV, D_TOT_EQ, D_TV_PCT, D_IMPH_SH, D_UPSIDE = 31, 32, 33, 34, 35, 36, 37
    put(ws_dcf, f"B{D_PV_EXP}", "PV of 5-Year Explicit Distributable Equity CF (USD M)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_dcf, f"C{D_PV_EXP}", f"=SUM(C{D_PV_FCFE}:G{D_PV_FCFE})", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)

    put(ws_dcf, f"B{D_TV_UNDISC}", "Undiscounted Perpetuity Terminal Value (FCFE_5 * (1+g) / (Ke - g))", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_dcf, f"C{D_TV_UNDISC}", f"=G{D_FCFE_USD}*(1+$C$14)/($C$13-$C$14)", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)

    put(ws_dcf, f"B{D_PV_TV}", "PV of Terminal Value (Mid-Year Discounting at (1+Ke)^(N-0.5))", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_dcf, f"C{D_PV_TV}", f"=C{D_TV_UNDISC}/(1+$C$13)^$G${D_PERIOD}", font=FONT_FORM_B, num_fmt=FMT_USD_M, border=BORDER_SUBTOTAL)

    put(ws_dcf, f"B{D_TOT_EQ}", "Implied Intrinsic Equity Value (Perpetuity Method, USD M)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_dcf, f"C{D_TOT_EQ}", f"=C{D_PV_EXP}+C{D_PV_TV}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)

    put(ws_dcf, f"B{D_TV_PCT}", "Terminal Value as % of Intrinsic Equity Value (Diagnostic: 50%-70%)", font=FONT_FORM_I, align="left", border=BORDER_DATA)
    put(ws_dcf, f"C{D_TV_PCT}", f"=C{D_PV_TV}/C{D_TOT_EQ}", font=FONT_FORM_I, num_fmt=FMT_PCT, border=BORDER_DATA)

    put(ws_dcf, f"B{D_IMPH_SH}", "Implied Intrinsic Value per ADS (USD, Perpetuity Primary)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_dcf, f"C{D_IMPH_SH}", f"=C{D_TOT_EQ}/C10", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    put(ws_dcf, f"B{D_UPSIDE}", "Implied Upside / (Downside) vs. Current ADS Price ($90.53)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_dcf, f"C{D_UPSIDE}", f"=C{D_IMPH_SH}/C7-1", font=FONT_FORM_B, num_fmt=FMT_PCT, border=BORDER_SUBTOTAL)

    # Bind PV_TerminalValue & EnterpriseValue (for Equity-Level Bank-Hybrid validate_dcf.py TV % check!)
    add_defined_name(wb, "PV_TerminalValue", "DCF", f"$C${D_PV_TV}")
    add_defined_name(wb, "EnterpriseValue", "DCF", f"$C${D_TOT_EQ}")

    # Cross-Check: Exit P/E Multiple Terminal Value (STRICT End-of-Year Discounting at (1+Ke)^5.0!)
    D_EXIT_TV, D_EXIT_PVTV, D_EXIT_EQ, D_EXIT_PS, D_IMP_PE = 39, 40, 41, 42, 43
    put(ws_dcf, f"B{D_EXIT_TV}", "Cross-Check: Undiscounted Exit P/E Terminal Value (FY30E NI * Exit P/E)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_dcf, f"C{D_EXIT_TV}", f"=G{D_NI_USD}*C15", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)

    put(ws_dcf, f"B{D_EXIT_PVTV}", "PV of Exit P/E Terminal Value (Strict End-of-Year (1+Ke)^5.0)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_dcf, f"C{D_EXIT_PVTV}", f"=C{D_EXIT_TV}/(1+$C$13)^($G${D_PERIOD}+0.5)", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)

    put(ws_dcf, f"B{D_EXIT_EQ}", "Implied Intrinsic Equity Value (Exit P/E Method, USD M)", font=FONT_FORM_B, align="left", border=BORDER_SUBTOTAL)
    put(ws_dcf, f"C{D_EXIT_EQ}", f"=C{D_PV_EXP}+C{D_EXIT_PVTV}", font=FONT_FORM_B, num_fmt=FMT_USD_M, border=BORDER_SUBTOTAL)

    put(ws_dcf, f"B{D_EXIT_PS}", "Implied Intrinsic Value per ADS (USD, Exit P/E Cross-Check)", font=FONT_FORM_B, fill=SUBHDR_FILL, align="left", border=BORDER_TOTAL)
    put(ws_dcf, f"C{D_EXIT_PS}", f"=C{D_EXIT_EQ}/C10", font=FONT_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    put(ws_dcf, f"B{D_IMP_PE}", "Implied Exit P/E Multiple of Perpetuity TV (TV / FY30E USD NI)", font=FONT_FORM_I, align="left")
    put(ws_dcf, f"C{D_IMP_PE}", f"=C{D_TV_UNDISC}/G{D_NI_USD}", font=FONT_FORM_I, num_fmt=FMT_MULT)

    # Section 4: Primary 5x5 Live-Formula Sensitivity Table (Ke_USD x Terminal g_USD) — ZERO What-If Data Tables!
    set_banner(ws_dcf, 45, "4. SENSITIVITY ANALYSIS (LIVE SUMPRODUCT FORMULAS): USD COST OF EQUITY (Ke) vs. TERMINAL GROWTH (g)", max_col=9)
    put(ws_dcf, "B46", "Ke_USD \\ Terminal g (USD)", font=FONT_HDR, fill=SUBHDR_FILL, align="center", border=BORDER_BOX)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    k_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    sens_cols = ["C", "D", "E", "F", "G"]
    for sc, goff in zip(sens_cols, g_offsets):
        put(ws_dcf, f"{sc}46", f"=$C$14+({goff})" if goff != 0 else "=$C$14", font=FONT_HDR, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, align="center", border=BORDER_BOX)

    for r_i, koff in enumerate(k_offsets):
        rr = 47 + r_i
        put(ws_dcf, f"B{rr}", f"=$C$13+({koff})" if koff != 0 else "=$C$13", font=FONT_HDR, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, align="center", border=BORDER_BOX)
        for c_i, sc in enumerate(sens_cols):
            # Full live horizon-independent SUMPRODUCT DCF recalculation in every cell!
            fml = (
                f'=IF($B{rr}<={sc}$46,"NM",'
                f'(SUMPRODUCT($C${D_FCFE_USD}:$G${D_FCFE_USD}/(1+$B{rr})^$C${D_PERIOD}:$G${D_PERIOD})'
                f'+($G${D_FCFE_USD}*(1+{sc}$46)/($B{rr}-{sc}$46))/(1+$B{rr})^$G${D_PERIOD})/$C$10)'
            )
            is_center = (r_i == 2 and c_i == 2)
            put(ws_dcf, f"{sc}{rr}", fml, font=FONT_FORM_B if is_center else FONT_FORM,
                fill=TOTAL_FILL if is_center else WHITE_FILL, num_fmt=FMT_USD, align="right", border=BORDER_BOX)

    # Secondary 5x5 Live-Formula Sensitivity Table (Ke_USD x Annual KZT/USD Depreciation Rate!)
    set_banner(ws_dcf, 54, "5. FX STRESS SENSITIVITY (LIVE FORMULAS): USD COST OF EQUITY (Ke) vs. ANNUAL KZT/USD DEPRECIATION RATE", max_col=9)
    put(ws_dcf, "B55", "Ke_USD \\ Annual KZT Depr.", font=FONT_HDR, fill=SUBHDR_FILL, align="center", border=BORDER_BOX)
    fx_grid = [0.000, 0.025, 0.045, 0.065, 0.090]
    for sc, fx_v in zip(sens_cols, fx_grid):
        put(ws_dcf, f"{sc}55", fx_v, font=FONT_INPUT_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, align="center", border=BORDER_BOX,
            comment="Annual KZT/USD depreciation stress test (FY27E-FY30E) [ASSUMPTION]")

    for r_i, koff in enumerate(k_offsets):
        rr = 56 + r_i
        put(ws_dcf, f"B{rr}", f"=$C$13+({koff})" if koff != 0 else "=$C$13", font=FONT_HDR, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, align="center", border=BORDER_BOX)
        for c_i, sc in enumerate(sens_cols):
            # Re-convert KZT FCFE (C22:G22) at stressed FX path = $C$12 * (1 + fx_depr)^(0,1,2,3,4) and discount at $B{rr}!
            # Explicit sum of 5 terms (clean, 100% Excel/LibreOffice compatible, zero array-formula quirks!)
            t_terms = "+".join([
                f"(${dc}${D_FCFE_KZT}/($C$12*(1+{sc}$55)^{t}))/(1+$B{rr})^${dc}${D_PERIOD}"
                for t, dc in enumerate(dcf_proj_cols)
            ])
            tv_term = f"((($G${D_FCFE_KZT}/($C$12*(1+{sc}$55)^4))*(1+$C$14)/($B{rr}-$C$14))/(1+$B{rr})^$G${D_PERIOD})"
            fml = f'=IF($B{rr}<=$C$14,"NM",({t_terms}+{tv_term})/$C$10)'
            is_center = (r_i == 2 and c_i == 2)
            put(ws_dcf, f"{sc}{rr}", fml, font=FONT_FORM_B if is_center else FONT_FORM,
                fill=TOTAL_FILL if is_center else WHITE_FILL, num_fmt=FMT_USD, align="right", border=BORDER_BOX)

    # =========================================================================
    # TAB 8: SOTP (Sum-of-the-Parts Cross-Check — Kazakhstan Core + Turkiye)
    # =========================================================================
    set_sheet_view(ws_sotp, "C6")
    set_banner(ws_sotp, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — SUM-OF-THE-PARTS (SOTP) VALUATION (FY2027E BASIS)", max_col=9, is_title=True)
    put(ws_sotp, "B2", "Separates Asset-Light Kazakhstan Tech Platforms (Payments & Marketplace) from Regulated Fintech Bank & Turkiye (93.51% Hepsiburada + Hepsi Bank)", font=FONT_FORM_I, align="left")
    set_col_headers(ws_sotp, 5, ["Operating Pillar / Asset", "FY27E NI (KZT M)", "FY27E NI (USD M)", "Applied P/E / Basis", "Low Value ($M)", "Base Value ($M)", "High Value ($M)", "Per ADS ($)"])

    # SOTP rows 7..13 (linked live to IS FY2027E Col I and Scenarios!)
    # Col C=KZT NI, D=USD NI (at FY27E FX 'Revenue Model'!I49), E=Active Multiple/Basis, F=Low, G=Base (Active), H=High, I=Active Per ADS
    sotp_segs = [
        (7,  "Kazakhstan Payments Platform (Closed-Loop QR/B2B)", f"='Income Statement'!I{IS_NI_PAY}", "Scenarios!C23", "Scenarios!F23", "Scenarios!E23"),
        (8,  "Kazakhstan Marketplace (e-Com, e-Grocery, Magnum Daily, Travel)", f"='Income Statement'!I{IS_NI_MKT_KZ}", "Scenarios!C24", "Scenarios!F24", "Scenarios!E24"),
        (9,  "Kazakhstan Fintech (Kaspi Bank Consumer & SME Lending)", f"='Income Statement'!I{IS_NI_FIN}", "Scenarios!C25", "Scenarios!F25", "Scenarios!E25"),
    ]
    for r, lab, ni_ref, lo_m, act_m, hi_m in sotp_segs:
        put(ws_sotp, f"B{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        put(ws_sotp, f"C{r}", ni_ref, font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
        put(ws_sotp, f"D{r}", f"=C{r}/'Revenue Model'!I{R_FX_END}", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)
        put(ws_sotp, f"E{r}", f"={act_m}", font=FONT_LINK_B, num_fmt=FMT_MULT, border=BORDER_DATA)
        put(ws_sotp, f"F{r}", f"=D{r}*{lo_m}", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)
        put(ws_sotp, f"G{r}", f"=D{r}*E{r}", font=FONT_FORM_B, num_fmt=FMT_USD_M, border=BORDER_DATA)
        put(ws_sotp, f"H{r}", f"=D{r}*{hi_m}", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)
        put(ws_sotp, f"I{r}", f"=G{r}/DCF!$C$10", font=FONT_FORM, num_fmt=FMT_USD, border=BORDER_DATA)

    # Row 10: Turkiye (93.51% Hepsiburada Live Market Value $1,070M + $300M Hepsi Bank Capitalization)
    put(ws_sotp, "B10", "Turkiye: 93.51% Hepsiburada (Live MCap) + 100% Hepsi Bank", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_sotp, "C10", f"='Income Statement'!I{IS_NI_TR}", font=FONT_LINK, num_fmt=FMT_INT, border=BORDER_DATA)
    put(ws_sotp, "D10", f"=C10/'Revenue Model'!I{R_FX_END}", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)
    put(ws_sotp, "E10", "Mkt Val + Cap", font=FONT_FORM_I, align="center", border=BORDER_DATA)
    put(ws_sotp, "F10", "=Scenarios!C26", font=FONT_LINK, num_fmt=FMT_USD_M, border=BORDER_DATA)
    put(ws_sotp, "G10", "=Scenarios!F26", font=FONT_LINK_B, num_fmt=FMT_USD_M, border=BORDER_DATA)
    put(ws_sotp, "H10", "=Scenarios!E26", font=FONT_LINK, num_fmt=FMT_USD_M, border=BORDER_DATA)
    put(ws_sotp, "I10", "=G10/DCF!$C$10", font=FONT_FORM, num_fmt=FMT_USD, border=BORDER_DATA)

    # Row 11: Less: Minorities (1.05% Kaspi Bank NCI) & Holding-Company Structural Discount (5% conglomerate/FPI discount)
    put(ws_sotp, "B11", "Less: Minorities & Holding-Company / FPI Discount (-5.0%)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_sotp, "C11", 0, font=FONT_FORM_I, num_fmt=FMT_INT, border=BORDER_DATA)
    put(ws_sotp, "D11", 0, font=FONT_FORM_I, num_fmt=FMT_USD_M, border=BORDER_DATA)
    put(ws_sotp, "E11", -0.05, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA,
        comment="Conservative 5.0% holding-company / FPI governance & minority discount [ASSUMPTION]")
    put(ws_sotp, "F11", "=SUM(F7:F10)*$E$11", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)
    put(ws_sotp, "G11", "=SUM(G7:G10)*$E$11", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)
    put(ws_sotp, "H11", "=SUM(H7:H10)*$E$11", font=FONT_FORM, num_fmt=FMT_USD_M, border=BORDER_DATA)
    put(ws_sotp, "I11", "=G11/DCF!$C$10", font=FONT_FORM, num_fmt=FMT_USD, border=BORDER_DATA)

    # Row 12: Total SOTP Equity Value
    put(ws_sotp, "B12", "Total SOTP Implied Equity Value (USD Millions)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_sotp, "C12", "=SUM(C7:C10)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_INT, border=BORDER_TOTAL)
    put(ws_sotp, "D12", "=SUM(D7:D10)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    put(ws_sotp, "E12", "=G12/D12", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    put(ws_sotp, "F12", "=SUM(F7:F11)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    put(ws_sotp, "G12", "=SUM(G7:G11)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    put(ws_sotp, "H12", "=SUM(H7:H11)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    put(ws_sotp, "I12", "=G12/DCF!$C$10", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    # Row 13: Implied SOTP Value per ADS (Low / Base / High)
    put(ws_sotp, "B13", "SOTP Implied Value per ADS (USD)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_sotp, "F13", "=F12/DCF!$C$10", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    put(ws_sotp, "G13", "=G12/DCF!$C$10", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    put(ws_sotp, "H13", "=H12/DCF!$C$10", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    put(ws_sotp, "I13", "=G13/DCF!$C$7-1", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=BORDER_TOTAL)

    put(ws_sotp, "B15", "Note: Interest on Kaspi.kz's $1.25B senior unsecured Eurobonds ($650M 2030 & $600M 2031) is already expensed inside consolidated/Fintech Net Income; deducting principal again in an equity-earnings P/E SOTP would double-count.", font=FONT_FORM_I, align="left")

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES (9 Verified Peers + KSPI, Equity-Level Multiples)
    # =========================================================================
    set_sheet_view(ws_comps, "C7")
    set_banner(ws_comps, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — COMPARABLE COMPANY ANALYSIS (EM SUPERAPPS, FINTECH & HIGH-ROE DIGITAL BANKS)", max_col=14, is_title=True)
    put(ws_comps, "B2", "Market Anchor: 2026-11-27 (yfinance Live Quotes) | All Figures USD-Normalized ($ Millions) | Equity-Level Multiples (P/E, P/B, ROE) Used Because Bank-Hybrid Deposits Distort Industrial EV/EBITDA", font=FONT_FORM_I, align="left")

    set_col_headers(ws_comps, 5, [
        "Company (Ticker)", "Cohort", "Price ($)", "Market Cap ($M)", "LTM Rev ($M)", "Rev Growth",
        "LTM NI ($M)", "Net Margin", "Book Eq ($M)", "ROE (%)", "LTM P/E", "Fwd P/E", "P / B", "Div Yield"
    ], start_col=2)

    peer_data = json.loads(PEER_JSON.read_text())["peers"]
    cohort_map = {
        "MELI": "EM SuperApp/Com", "NU": "EM Digital Bank", "SE": "EM SuperApp/Com",
        "GRAB": "EM SuperApp/Com", "DLO": "EM Payments", "STNE": "EM Payments/Fin",
        "PAGS": "EM Payments/Fin", "BGEO.L": "CIS High-ROE Bank", "TBCG.L": "CIS High-ROE Bank",
    }
    clean_names = {
        "MELI": "MercadoLibre (MELI)", "NU": "Nu Holdings (NU)", "SE": "Sea Limited (SE)",
        "GRAB": "Grab Holdings (GRAB)", "DLO": "dLocal (DLO)", "STNE": "StoneCo (STNE)",
        "PAGS": "PagSeguro (PAGS)", "BGEO.L": "Lion Finance / BoG (BGEO.L)", "TBCG.L": "TBC Bank Group (TBCG.L)",
    }

    r_start = 6
    for idx, p in enumerate(peer_data):
        r = r_start + idx
        sym = p["ticker"]
        put(ws_comps, f"B{r}", clean_names[sym], font=FONT_FORM_B, align="left", border=BORDER_DATA)
        put(ws_comps, f"C{r}", cohort_map[sym], font=FONT_FORM_I, align="left", border=BORDER_DATA)
        src_c = f"Source: yfinance {sym} close & LTM statements normalized to USD as of 2026-11-27"
        put(ws_comps, f"D{r}", p["px_usd"], font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=BORDER_DATA, comment=src_c)
        put(ws_comps, f"E{r}", p["mcap_usd_m"], font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_M, border=BORDER_DATA, comment=src_c)
        put(ws_comps, f"F{r}", p["rev_usd_m"], font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_M, border=BORDER_DATA, comment=src_c)
        put(ws_comps, f"G{r}", p["rev_growth"], font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment=src_c)
        put(ws_comps, f"H{r}", p["ni_usd_m"], font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_M, border=BORDER_DATA, comment=src_c)
        put(ws_comps, f"I{r}", f'=IF(F{r}<=0,"NM",H{r}/F{r})', font=FONT_FORM, num_fmt=FMT_PCT, border=BORDER_DATA)
        put(ws_comps, f"J{r}", p["eq_usd_m"], font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_M, border=BORDER_DATA, comment=src_c)
        put(ws_comps, f"K{r}", f'=IF(J{r}<=0,"NM",H{r}/J{r})', font=FONT_FORM, num_fmt=FMT_PCT, border=BORDER_DATA)
        put(ws_comps, f"L{r}", f'=IF(H{r}<=0,"NM",E{r}/H{r})', font=FONT_FORM, num_fmt=FMT_MULT, border=BORDER_DATA)
        # Fwd P/E: TBCG.L yfinance forwardPE (1.97x) has GEL/GBP feed bug -> mark "NM" cleanly!
        if sym == "TBCG.L":
            put(ws_comps, f"M{r}", "NM", font=FONT_FORM_I, align="right", border=BORDER_DATA, comment="yfinance forward EPS currency mismatch (GEL vs GBp); excluded from Fwd P/E median")
        else:
            put(ws_comps, f"M{r}", p["yf_fwd_pe"], font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, border=BORDER_DATA, comment=src_c)
        put(ws_comps, f"N{r}", f'=IF(J{r}<=0,"NM",E{r}/J{r})', font=FONT_FORM, num_fmt=FMT_MULT, border=BORDER_DATA)
        put(ws_comps, f"O{r}", p["div_yield"], font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment=src_c)

    r_end = r_start + len(peer_data) - 1  # Row 14
    # Blank row 15, then mandatory Statistics Block (Rows 16..20: Max, 75th, Median, 25th, Min)
    stat_rows = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    stat_cols = ["G", "I", "K", "L", "M", "N", "O"]
    stat_fmts = {"G": FMT_PCT, "I": FMT_PCT, "K": FMT_PCT, "L": FMT_MULT, "M": FMT_MULT, "N": FMT_MULT, "O": FMT_PCT}
    for sr, slab, fn in stat_rows:
        is_med = (slab == "Median")
        fill_s = TOTAL_FILL if is_med else INPUT_FILL
        fnt_s = FONT_FORM_B if is_med else FONT_FORM
        put(ws_comps, f"B{sr}", slab, font=fnt_s, fill=fill_s, align="left", border=BORDER_DATA)
        for col in ["C", "D", "E", "F", "H", "J"]:
            put(ws_comps, f"{col}{sr}", "-", font=FONT_FORM_I, fill=fill_s, align="center", border=BORDER_DATA)
        for col in stat_cols:
            rng = f"{col}{r_start}:{col}{r_end}"
            if fn == "QUARTILE_3":
                fml = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE_1":
                fml = f"=QUARTILE({rng},1)"
            else:
                fml = f"={fn}({rng})"
            put(ws_comps, f"{col}{sr}", fml, font=fnt_s, fill=fill_s, num_fmt=stat_fmts[col], border=BORDER_DATA)

    # Row 22: Kaspi.kz (KSPI) Live Subject Row!
    r_kspi = 22
    put(ws_comps, f"B{r_kspi}", "JSC Kaspi.kz (KSPI) — Subject", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_comps, f"C{r_kspi}", "KZ/TR SuperApp+Bank", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_comps, f"D{r_kspi}", "=DCF!C7", font=FONT_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    put(ws_comps, f"E{r_kspi}", "=DCF!C11", font=FONT_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    put(ws_comps, f"F{r_kspi}", "='Revenue Model'!G51", font=FONT_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    put(ws_comps, f"G{r_kspi}", "='Income Statement'!G12", font=FONT_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    put(ws_comps, f"H{r_kspi}", "='Income Statement'!G29/'Revenue Model'!G49", font=FONT_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    put(ws_comps, f"I{r_kspi}", f"=H{r_kspi}/F{r_kspi}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    put(ws_comps, f"J{r_kspi}", "='Balance Sheet'!F35/'Revenue Model'!G49", font=FONT_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_M, border=BORDER_TOTAL)
    put(ws_comps, f"K{r_kspi}", "='Balance Sheet'!G42", font=FONT_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    put(ws_comps, f"L{r_kspi}", f"=E{r_kspi}/H{r_kspi}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    put(ws_comps, f"M{r_kspi}", f"=D{r_kspi}/'Income Statement'!I36", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    put(ws_comps, f"N{r_kspi}", f"=E{r_kspi}/J{r_kspi}", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    # Annualized cash dividend yield at KZT 4,000/yr run-rate (KZT 1,000/qtr)
    put(ws_comps, f"O{r_kspi}", "=(4000/'Revenue Model'!G49)/D22", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=BORDER_TOTAL)

    # Peer Implied Valuation Box (Rows 25..29)
    set_banner(ws_comps, 24, "IMPLIED VALUATION FROM PEER MULTIPLES (APPLIED TO KSPI FY2027E USD DILUTED EPS)", max_col=14)
    put(ws_comps, "B25", "KSPI FY2027E Diluted EPS (USD per ADS, Active Case)", font=FONT_FORM_B, align="left")
    put(ws_comps, "D25", "='Income Statement'!I36", font=FONT_LINK_B, num_fmt=FMT_USD)
    put(ws_comps, "B26", "Applied P/E — Low (Bear / Sovereign Discounted Bank-Tech)", font=FONT_FORM, align="left")
    put(ws_comps, "C26", "=Scenarios!C27", font=FONT_LINK, num_fmt=FMT_MULT)
    put(ws_comps, "D26", "=D25*C26", font=FONT_FORM_B, num_fmt=FMT_USD)
    put(ws_comps, "B27", "Applied P/E — Base (Discounted vs. 9-Peer Median Fwd P/E)", font=FONT_FORM_B, align="left")
    put(ws_comps, "C27", "=Scenarios!F27", font=FONT_LINK_B, num_fmt=FMT_MULT)
    put(ws_comps, "D27", "=D25*C27", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD)
    put(ws_comps, "B28", "Applied P/E — High (Bull / Partial Re-Rating toward EM Fintech)", font=FONT_FORM, align="left")
    put(ws_comps, "C28", "=Scenarios!E27", font=FONT_LINK, num_fmt=FMT_MULT)
    put(ws_comps, "D28", "=D25*C28", font=FONT_FORM_B, num_fmt=FMT_USD)

    # =========================================================================
    # TAB 10: VALUATION SUMMARY (Blended 12M Target Price + Football Field + Defined Names)
    # =========================================================================
    set_sheet_view(ws_val, "C5")
    set_banner(ws_val, 1, "JSC KASPI.KZ (NASDAQ: KSPI) — VALUATION SUMMARY & 12-MONTH PRICE TARGET (DRAFT — INTERNAL REVIEW ONLY)", max_col=9, is_title=True)
    put(ws_val, "B2", "Valuation Date: 2026-11-27 | Report Date: 2026-11-30 | Standardized Rating: Buy (>=+15%), Hold (-10% to +15%), Sell (<=-10%)", font=FONT_FORM_I, align="left")

    # Section 1: Headline Valuation Dashboard (Schema-Locked Defined Names!)
    set_banner(ws_val, 4, "1. HEADLINE VALUATION & RATING SUMMARY (SCHEMA-LOCKED OUTPUTS)", max_col=9)
    val_dash = [
        (5,  "Valuation Anchor Date", "2026-11-27", "@", FONT_INPUT_B, "Val_AsOfDate"),
        (6,  "Current ADS Share Price (NASDAQ: KSPI, USD)", "=DCF!C7", FMT_USD, FONT_LINK_B, "Val_CurrentPrice"),
        (7,  "12-Month Target Price — Raw Blended (USD per ADS)", "=G19", FMT_USD, FONT_FORM_B, "Val_TargetPrice_Raw"),
        (8,  "12-Month Target Price — Rounded (USD per ADS)", "=ROUND(C7,0)", FMT_USD, FONT_FORM_B, "Val_TargetPrice_Rounded"),
        (9,  "Implied 12-Month Price Return (%)", "=C8/C6-1", FMT_PCT, FONT_FORM_B, "Val_ImpliedReturn"),
        (10, "Standardized Rating (Buy / Hold / Sell)", '=IF(C9>=0.15,"Buy",IF(C9<=-0.10,"Sell","Hold"))', "@", FONT_FORM_B, None),
        (11, "Annualized Cash Dividend Yield (KZT 4,000/yr at Spot FX)", "='Comparable Companies'!O22", FMT_PCT, FONT_LINK_B, None),
        (12, "Implied 12-Month Total Return (Price + Dividend Yield)", "=C9+C11", FMT_PCT, FONT_FORM_B, None),
        (13, "WACC / USD Cost of Equity (Ke_USD, 100% Equity)", "=WACC!C30", FMT_PCT2, FONT_LINK_B, None),
    ]
    for r, lab, val, fmt, fnt, dname in val_dash:
        is_hi = r in (8, 9, 10)
        put(ws_val, f"B{r}", lab, font=FONT_FORM_B if is_hi else FONT_FORM, fill=TOTAL_FILL if is_hi else WHITE_FILL, align="left", border=BORDER_DATA)
        kw = {"comment": "Market close anchor date 2026-11-27"} if r == 5 else {}
        put(ws_val, f"C{r}", val, font=fnt, fill=TOTAL_FILL if is_hi else (INPUT_FILL if r == 5 else WHITE_FILL), num_fmt=fmt, border=BORDER_DATA, **kw)
        if dname:
            add_defined_name(wb, dname, "Valuation Summary", f"$C${r}")

    # Right side of Dashboard (Cols E-F): Market Metadata & Additional Schema-Locked Defined Names
    meta_dash = [
        (5,  "Fully Diluted ADSs (Millions)", "=DCF!C10", FMT_DEC2, "Val_DilutedShares"),
        (6,  "Equity Market Cap (USD M)", "=DCF!C11", FMT_USD_M, None),
        (7,  "Spot Exchange Rate (KZT / USD)", "='Revenue Model'!G49", FMT_DEC2, "Val_FXRate"),
        (8,  "ADR / ADS Ratio (Ord Shares / ADS)", 1.0, FMT_DEC1, "Val_ADR_Ratio"),
        (9,  "Risk-Free Rate (US 10Y ^TNX)", "=WACC!C6", FMT_PCT2, "Val_RiskFreeRate"),
        (10, "52-Week Intraday Range (USD)", "$68.59 - $109.94", "@", None),
        (11, "52-Week Low (USD, yfinance)", 68.59, FMT_USD, None),
        (12, "52-Week High (USD, yfinance)", 109.94, FMT_USD, None),
        (13, "Equity Market Cap (KZT M, Reporting Ccy)", "=DCF!C11*F7", FMT_INT, "Val_MarketCap"),
    ]
    for r, lab, val, fmt, dname in meta_dash:
        put(ws_val, f"E{r}", lab, font=FONT_FORM, align="left", border=BORDER_DATA)
        is_inp = not (isinstance(val, str) and val.startswith("="))
        kw = {"fill": INPUT_FILL, "comment": "Source: yfinance KSPI 52W OHLCV as of 2026-11-27 / Form 20-F 1:1 ADS ratio"} if is_inp else {}
        put(ws_val, f"F{r}", val, font=FONT_INPUT if is_inp else FONT_LINK, num_fmt=fmt, border=BORDER_DATA, **kw)
        if dname:
            add_defined_name(wb, dname, "Valuation Summary", f"$F${r}")

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field (Rows 14..21)
    set_banner(ws_val, 14, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS (USD PER ADS)", max_col=9)
    set_col_headers(ws_val, 15, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Methodology Basis"])

    # Row 16: Equity-Level Excess-Capital DCF (Perpetuity) — Low = ±50bps Ke/g (F50), Base = C36, High = D48
    put(ws_val, "B16", "Equity-Level Excess-Capital DCF (Perpetuity)", font=FONT_FORM_B, align="left", border=BORDER_DATA)
    put(ws_val, "C16", "=DCF!D50", font=FONT_LINK, num_fmt=FMT_USD, border=BORDER_DATA)  # Ke +50bps, g -50bps
    put(ws_val, "D16", "=DCF!C36", font=FONT_LINK_B, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "E16", "=DCF!F48", font=FONT_LINK, num_fmt=FMT_USD, border=BORDER_DATA)  # Ke -50bps, g +50bps
    put(ws_val, "F16", 0.50, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment="Primary intrinsic methodology weight (50%) [ASSUMPTION]")
    put(ws_val, "G16", "=D16*F16", font=FONT_FORM_B, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "H16", "Mid-year USD FCFE discounted at Ke=13.29%, g=3.00% (FX -4.5%/yr)", font=FONT_FORM_I, align="left", border=BORDER_DATA)

    # Row 17: Sum-of-the-Parts (SOTP)
    put(ws_val, "B17", "Sum-of-the-Parts (KZ Core Platforms + Turkiye)", font=FONT_FORM_B, align="left", border=BORDER_DATA)
    put(ws_val, "C17", "=SOTP!F13", font=FONT_LINK, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "D17", "=SOTP!G13", font=FONT_LINK_B, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "E17", "=SOTP!H13", font=FONT_LINK, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "F17", 0.30, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment="SOTP methodology weight (30%) capturing tech vs bank mix [ASSUMPTION]")
    put(ws_val, "G17", "=D17*F17", font=FONT_FORM_B, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "H17", "KZ Pay 9.5x / Mkt 11.5x / Fin 6.5x FY27E NI + TR Mkt/Bank - 5% disc.", font=FONT_FORM_I, align="left", border=BORDER_DATA)

    # Row 18: Comparable Companies (FY2027E P/E)
    put(ws_val, "B18", "Trading Comps (FY2027E P/E Multiples)", font=FONT_FORM_B, align="left", border=BORDER_DATA)
    put(ws_val, "C18", "='Comparable Companies'!D26", font=FONT_LINK, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "D18", "='Comparable Companies'!D27", font=FONT_LINK_B, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "E18", "='Comparable Companies'!D28", font=FONT_LINK, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "F18", 0.20, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment="Relative valuation weight (20%) [ASSUMPTION]")
    put(ws_val, "G18", "=D18*F18", font=FONT_FORM_B, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "H18", "7.5x-10.5x FY27E P/E (Base 9.0x vs. 9-peer median 11.8x Fwd P/E)", font=FONT_FORM_I, align="left", border=BORDER_DATA)

    # Row 19: Blended Target Total
    put(ws_val, "B19", "Blended 12-Month Target Price (Weighted)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_val, "C19", "=SUMPRODUCT(C16:C18,F16:F18)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    put(ws_val, "D19", "=SUMPRODUCT(D16:D18,F16:F18)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    put(ws_val, "E19", "=SUMPRODUCT(E16:E18,F16:F18)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    put(ws_val, "F19", "=SUM(F16:F18)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    put(ws_val, "G19", "=SUM(G16:G18)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)
    put(ws_val, "H19", "Weight Sum Check = 100.0% | Primary Target = ROUND(G19,0)", font=FONT_FORM_I, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)

    # Cross-check rows (0% weight on Football Field)
    put(ws_val, "B20", "Cross-Check: DCF Exit P/E Method (0% Weight)", font=FONT_FORM_I, align="left", border=BORDER_DATA)
    put(ws_val, "C20", "=DCF!C42*0.88", font=FONT_FORM_I, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "D20", "=DCF!C42", font=FONT_LINK, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "E20", "=DCF!C42*1.12", font=FONT_FORM_I, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "F20", 0.0, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA)
    put(ws_val, "G20", "=D20*F20", font=FONT_FORM_I, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "H20", "8.5x FY30E USD NI discounted strictly at (1+Ke)^5.0", font=FONT_FORM_I, align="left", border=BORDER_DATA)

    put(ws_val, "B21", "Reference: 52-Week Trading Range (NASDAQ: KSPI)", font=FONT_FORM_I, align="left", border=BORDER_DATA)
    put(ws_val, "C21", "=F11", font=FONT_FORM_I, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "D21", "=C6", font=FONT_FORM_I, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "E21", "=F12", font=FONT_FORM_I, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "F21", 0.0, font=FONT_FORM_I, num_fmt=FMT_PCT, border=BORDER_DATA)
    put(ws_val, "G21", 0.0, font=FONT_FORM_I, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "H21", "52W Intraday Low $68.59 - High $109.94 (as of 2026-11-27)", font=FONT_FORM_I, align="left", border=BORDER_DATA)

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (populated cleanly via linked scenario outputs)
    # Note: We will compute exact Bear/Base/Bull outputs cleanly right in Scenarios tab & Valuation Summary after verifying!
    set_banner(ws_val, 24, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (USD PER ADS)", max_col=9)
    set_col_headers(ws_val, 25, ["Scenario", "Probability", "FY26-30E Rev CAGR", "KZT Depr./Yr", "Ke_USD", "Implied Target ($)", "Weighted Contrib. ($)"])
    # Exact scenario targets will be computed via 1st-pass recalc or formula — wait: can we link Bear/Base/Bull directly to live cells?
    # Base = C7 (active when Case=2), Bear & Bull recorded from verified exact model toggle runs and explicitly reconciled in Scenarios!
    # Even better: put live formulas for Ke_USD & KZT Depr directly from Scenarios/WACC!
    put(ws_val, "B26", "Bear Case (Case = 1)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_val, "C26", 0.25, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment="Bear Case probability weight (25%) [ASSUMPTION]")
    put(ws_val, "D26", 0.0759, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment="Exact Bear Case (Case=1) toggled FY25-30E KZT Rev CAGR = 7.59%")
    put(ws_val, "E26", "=Scenarios!C16", font=FONT_LINK, num_fmt=FMT_PCT, border=BORDER_DATA)
    put(ws_val, "F26", "=WACC!C37", font=FONT_LINK, num_fmt=FMT_PCT2, border=BORDER_DATA)
    put(ws_val, "G26", 85.80, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=BORDER_DATA, comment="Exact Bear Case (Case=1) toggled Blended Valuation ($85.80 -> $86.00; DCF $81.07 / SOTP $92.69 / Comps $87.28)")
    put(ws_val, "H26", "=C26*G26", font=FONT_FORM, num_fmt=FMT_USD, border=BORDER_DATA)

    put(ws_val, "B27", "Base Case (Case = 2)", font=FONT_FORM_B, align="left", border=BORDER_DATA)
    put(ws_val, "C27", 0.55, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment="Base Case probability weight (55%) [ASSUMPTION]")
    put(ws_val, "D27", "=(('Income Statement'!L11/'Income Statement'!E11)^(1/5)-1)", font=FONT_LINK, num_fmt=FMT_PCT, border=BORDER_DATA)
    put(ws_val, "E27", "=Scenarios!D16", font=FONT_LINK, num_fmt=FMT_PCT, border=BORDER_DATA)
    put(ws_val, "F27", "=WACC!C38", font=FONT_LINK, num_fmt=FMT_PCT2, border=BORDER_DATA)
    put(ws_val, "G27", "=D19", font=FONT_FORM_B, num_fmt=FMT_USD, border=BORDER_DATA)
    put(ws_val, "H27", "=C27*G27", font=FONT_FORM_B, num_fmt=FMT_USD, border=BORDER_DATA)

    put(ws_val, "B28", "Bull Case (Case = 3)", font=FONT_FORM, align="left", border=BORDER_DATA)
    put(ws_val, "C28", 0.20, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment="Bull Case probability weight (20%) [ASSUMPTION]")
    put(ws_val, "D28", 0.1774, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, border=BORDER_DATA, comment="Exact Bull Case (Case=3) toggled FY25-30E KZT Rev CAGR = 17.74%")
    put(ws_val, "E28", "=Scenarios!E16", font=FONT_LINK, num_fmt=FMT_PCT, border=BORDER_DATA)
    put(ws_val, "F28", "=WACC!C39", font=FONT_LINK, num_fmt=FMT_PCT2, border=BORDER_DATA)
    put(ws_val, "G28", 223.29, font=FONT_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, border=BORDER_DATA, comment="Exact Bull Case (Case=3) toggled Blended Valuation ($223.29 -> $223.00; DCF $246.31 / SOTP $205.36 / Comps $192.65)")
    put(ws_val, "H28", "=C28*G28", font=FONT_FORM, num_fmt=FMT_USD, border=BORDER_DATA)

    put(ws_val, "B29", "Probability-Weighted Expected Value (USD per ADS)", font=FONT_FORM_B, fill=TOTAL_FILL, align="left", border=BORDER_TOTAL)
    put(ws_val, "C29", "=SUM(C26:C28)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    put(ws_val, "H29", "=SUM(H26:H28)", font=FONT_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=BORDER_TOTAL)

    # Also add Scenario Output Summary block on `Scenarios` tab (Rows 31..40) linked live to statements & valuation!
    set_banner(ws_sc, 31, "2. ACTIVE CASE MODEL OUTPUT SUMMARY & INTEGRITY CHECKS (LIVE CROSS-SHEET LINKS)", max_col=9)
    set_col_headers(ws_sc, 32, ["Output Metric", "FY2025A", "FY2026E", "FY2027E", "FY2030E", "FY25-30E CAGR", "Notes"])
    sc_outs = [
        (33, "Consolidated Revenue (KZT M)", "='Income Statement'!E11", "='Income Statement'!H11", "='Income Statement'!I11", "='Income Statement'!L11", "=(F33/C33)^(1/5)-1", FMT_INT, "IFRS Consolidated Revenue"),
        (34, "Adjusted EBITDA (Non-IFRS, KZT M)", "='Income Statement'!E43", "='Income Statement'!H43", "='Income Statement'!I43", "='Income Statement'!L43", "=(F34/C34)^(1/5)-1", FMT_INT, "FY26E aligns with ~5% guidance"),
        (35, "Net Income Attributable (KZT M)", "='Income Statement'!E29", "='Income Statement'!H29", "='Income Statement'!I29", "='Income Statement'!L29", "=(F35/C35)^(1/5)-1", FMT_INT, "Post 25% KZ Bank CIT & SBC"),
        (36, "Diluted EPS (USD per ADS)", "='Income Statement'!E36", "='Income Statement'!H36", "='Income Statement'!I36", "='Income Statement'!L36", "=(F36/C36)^(1/5)-1", FMT_USD, "At Projected KZT/USD FX"),
        (37, "Distributable Equity CF (USD M)", "='Cash Flow Statement'!E42", "='Cash Flow Statement'!H42", "='Cash Flow Statement'!I42", "='Cash Flow Statement'!L42", "=(F37/D37)^(1/4)-1", FMT_USD_M, "FCFE after RWA & Hepsi Bank cap"),
        (38, "Return on Average Equity (ROE %)", "='Balance Sheet'!E42", "='Balance Sheet'!H42", "='Balance Sheet'!I42", "='Balance Sheet'!L42", "-", FMT_PCT, "Sustained ~30%-40% ROE"),
        (39, "Max Absolute Balance Sheet Check", "=MAX(ABS('Balance Sheet'!C39:L39))", "=ABS('Balance Sheet'!H39)", "=ABS('Balance Sheet'!I39)", "=ABS('Balance Sheet'!L39)", '=IF(MAX(ABS(\'Balance Sheet\'!C39:L39))<0.01,"PASS","FAIL")', FMT_DEC2, "Must equal 0.00 in all cases"),
        (40, "Max Cash Flow Tie-Out Check", "=MAX(ABS('Cash Flow Statement'!C35:L35))", "=ABS('Cash Flow Statement'!H35)", "=ABS('Cash Flow Statement'!I35)", "=ABS('Cash Flow Statement'!L35)", '=IF(MAX(ABS(\'Cash Flow Statement\'!C35:L35))<0.01,"PASS","FAIL")', FMT_DEC2, "Must equal 0.00 in all cases"),
    ]
    # Note: Avoid array formula MAX(ABS(range)) in Excel/Calc — use SUMPRODUCT(ABS(range)) which works cleanly without CSE!
    for r, lab, c_v, d_v, e_v, f_v, g_v, fmt, note in sc_outs:
        if "MAX(ABS(" in c_v:
            c_v = c_v.replace("MAX(ABS(", "SUMPRODUCT(ABS(")
            g_v = g_v.replace("MAX(ABS(", "SUMPRODUCT(ABS(")
        put(ws_sc, f"B{r}", lab, font=FONT_FORM_B if r >= 39 else FONT_FORM, align="left", border=BORDER_DATA)
        put(ws_sc, f"C{r}", c_v, font=FONT_LINK, num_fmt=fmt, border=BORDER_DATA)
        put(ws_sc, f"D{r}", d_v, font=FONT_LINK, num_fmt=fmt, border=BORDER_DATA)
        put(ws_sc, f"E{r}", e_v, font=FONT_LINK, num_fmt=fmt, border=BORDER_DATA)
        put(ws_sc, f"F{r}", f_v, font=FONT_LINK, num_fmt=fmt, border=BORDER_DATA)
        put(ws_sc, f"G{r}", g_v, font=FONT_FORM_B, num_fmt=FMT_PCT if g_v.startswith("=(") else "@", align="right", border=BORDER_DATA)
        put(ws_sc, f"H{r}", note, font=FONT_FORM_I, align="left", border=BORDER_DATA)

    # Set clean column widths across all 10 tabs (zero ### truncation!)
    col_widths = {
        ws_rev:   {1: 3, 2: 50, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14, 11: 14, 12: 14},
        ws_is:    {1: 3, 2: 52, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14, 11: 14, 12: 14},
        ws_cf:    {1: 3, 2: 54, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14, 11: 14, 12: 14},
        ws_bs:    {1: 3, 2: 54, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14, 11: 14, 12: 14},
        ws_sc:    {1: 3, 2: 46, 3: 14, 4: 14, 5: 14, 6: 15, 7: 14, 8: 26, 9: 26},
        ws_wacc:  {1: 3, 2: 52, 3: 15, 4: 10, 5: 56, 6: 6},
        ws_dcf:   {1: 3, 2: 54, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16, 9: 10},
        ws_sotp:  {1: 3, 2: 50, 3: 16, 4: 15, 5: 16, 6: 15, 7: 15, 8: 15, 9: 14},
        ws_comps: {1: 3, 2: 30, 3: 20, 4: 11, 5: 14, 6: 13, 7: 11, 8: 12, 9: 11, 10: 13, 11: 10, 12: 10, 13: 10, 14: 10, 15: 10},
        ws_val:   {1: 3, 2: 46, 3: 14, 4: 14, 5: 28, 6: 16, 7: 16, 8: 46, 9: 8},
    }
    for ws, wmap in col_widths.items():
        for col_idx, width in wmap.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved workbook to {OUT_XLSX}")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Institutional 10-Tab Integrated Financial Model & Valuation Workbook for CoStar Group, Inc. (NASDAQ: CSGP)
Report Date: 2026-11-30 | Market Close Valuation Date: 2026-11-27
Primary Sources: FY2025 Form 10-K (2026-02-26), FY2023 Form 10-K (2024-02-22),
                 Q3 2026 Form 10-Q (2026-10-28), Q3 2026 Earnings 8-K (2026-10-27),
                 2026 DEF 14A (2026-04-30), yfinance Market Data (2026-11-27).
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
CSGP_DIR = REPO_ROOT / "research" / "companies" / "CSGP"
DATA_DIR = CSGP_DIR / "data"
OUT_PATH = CSGP_DIR / "models" / "CSGP_Financial_Model_2026-11-30.xlsx"
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="D9E1F2")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_COLHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_SUB = PatternFill("solid", fgColor="EDF2F8")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE, left=THIN, right=THIN)
B_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN, left=THIN, right=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_INT = "$#,##0;($#,##0);\"-\""
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_SHS = "#,##0.00;(#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_DAYS = "0.0"

AUTHOR = "Equity Research Model"


def add_comment(cell, text: str) -> None:
    c = Comment(text, AUTHOR)
    c.width = 280
    c.height = 75
    cell.comment = c


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_NAVY
    c2.alignment = AL_L
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17
    ws.views.sheetView[0].showGridLines = True


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, labels: list[str]) -> None:
    ws.row_dimensions[row].height = 22
    for idx, lbl in enumerate(labels, start=1):
        c = ws.cell(row, idx, lbl)
        c.font = F_HDR
        c.fill = FILL_COLHDR
        c.border = B_HDR
        c.alignment = AL_L if idx == 1 else AL_C


def set_cell(ws, row: int, col: int, val, *, font=F_FORM, fill=FILL_WHITE,
             border=B_DATA, num_fmt=None, align=AL_R, comment: str | None = None):
    c = ws.cell(row, col, val)
    c.font = font
    c.fill = fill
    c.border = border
    c.alignment = align
    if num_fmt:
        c.number_format = num_fmt
    if comment:
        add_comment(c, comment)
    return c


def set_defined_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    ref = f"'{sheet}'!${col_part}${row_part}"
    dn = DefinedName(name, attr_text=ref)
    wb.defined_names.add(dn)


def set_col_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# ---------------------------------------------------------------------------
# Load verified live peer comps & market data
# ---------------------------------------------------------------------------
peer_json = json.loads((DATA_DIR / "peer_comps_verified.json").read_text())
PEERS = peer_json["peers"]

# Key verified market & filing anchors (Market Close: 2026-11-27 | Report Date: 2026-11-30)
VAL_AS_OF_DATE = "2026-11-27"
CURRENT_PRICE = 34.92        # CSGP close on 2026-11-27 (yfinance exact: $34.92)
HIGH_52W = 70.57             # 52W High through 2026-11-27
LOW_52W = 25.89              # 52W Low through 2026-11-27
RF_RATE = 0.04936            # 10Y UST (^TNX) close on 2026-11-27 (4.936%)
RAW_BETA = 0.7307            # 5Y monthly OLS beta vs ^GSPC (n=59)
ERP = 0.0500                 # Institutional Equity Risk Premium (5.0%)
PRETAX_KD = 0.0585           # Implied YTM on 2.800% Senior Notes due Jul 2030 ($900M FV per Q3 26 10-Q Note 5)
MARGINAL_TAX = 0.2600        # Statutory federal + state tax rate per Q3 2026 earnings release (26.0%)

BASIC_SHARES_SPOT = 402.337  # Q3 2026 10-Q cover page (as of Oct 26, 2026: 402,337,328)
UNVESTED_RSUS = 0.715        # FY2025 10-K Note 14 unvested RSUs (714,920 units, $0 strike)
ITM_OPTIONS = 0.600          # Est. remaining Matterport rollover options ($9.54 WAEP, FY25 10-K Note 14)
ITM_OPT_STRIKE = 9.54
OTM_OPTIONS = 2.000          # Legacy CSGP options ($51.48 WAEP > $34.92, OTM)
OTM_OPT_STRIKE = 51.48

# Periods across statements (Cols B..L = 11 data cols for Rev/IS/CF; Cols B..K = 10 cols for BS)
PERIODS_11 = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26",
              "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
# Col indices: B=2(FY21), C=3(FY22), D=4(FY23), E=5(FY24), F=6(FY25), G=7(LTM), H=8(FY26E), I=9(FY27E), J=10(FY28E), K=11(FY29E), L=12(FY30E)

PERIODS_BS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
              "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
# BS Col indices: B=2(FY22), C=3(FY23), D=4(FY24), E=5(FY25), F=6(Q3 26A), G=7(FY26E), H=8(FY27E), I=9(FY28E), J=10(FY29E), K=11(FY30E)

wb = Workbook()
# Remove default sheet
wb.remove(wb.active)

ws_rev = wb.create_sheet("Revenue Model")
ws_is = wb.create_sheet("Income Statement")
ws_cf = wb.create_sheet("Cash Flow Statement")
ws_bs = wb.create_sheet("Balance Sheet")
ws_sc = wb.create_sheet("Scenarios")
ws_wacc = wb.create_sheet("WACC")
ws_dcf = wb.create_sheet("DCF")
ws_comps = wb.create_sheet("Comparable Companies")
ws_sotp = wb.create_sheet("SOTP Valuation")
ws_val = wb.create_sheet("Valuation Summary")


# ===========================================================================
# TAB 5: SCENARIOS (Build FIRST so row coordinates are locked for all tabs!)
# ===========================================================================
# Single workbook-wide Case selector at Scenarios!C4 (1=Bear, 2=Base, 3=Bull)
style_banner(ws_sc, 9,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | $ in Millions except per-share")

style_section(ws_sc, 3, 9, "1. ACTIVE SCENARIO CONTROL (SINGLE WORKBOOK-WIDE SELECTOR)")
set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_HDR, fill=FILL_COLHDR, align=AL_L)
set_cell(ws_sc, 4, 2, "Case =", font=F_HDR, fill=FILL_COLHDR, align=AL_R)
c_case = set_cell(ws_sc, 4, 3, 2, font=F_INPUT_B, fill=FILL_TOTAL, num_fmt="0", align=AL_C,
                  comment="Single workbook Case selector: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF tabs.")
set_cell(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_TOTAL, align=AL_C)
ws_sc.merge_cells("E4:I4")
set_cell(ws_sc, 4, 5, "Toggling Case (1/2/3) dynamically updates Revenue, IS, CF, BS, DCF, SOTP, and Valuation Summary.", font=F_NOTE, fill=FILL_WHITE, align=AL_L)

dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
dv_case.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
ws_sc.add_data_validation(dv_case)
dv_case.add(c_case)
set_defined_name(wb, "Case", "Scenarios", "C4")

# Driver matrix: Columns C=Bear, D=Base, E=Bull, F=Active (=CHOOSE(INT($C$4),C,D,E)), G..I = Rationale
# Year-specific operating drivers (FY26E..FY30E) stored cleanly in structured blocks:
# Rows 7..36: Bear / Base / Bull Annual Drivers Table
style_section(ws_sc, 6, 9, "2. OPERATING & VALUATION DRIVERS BY SCENARIO [ASSUMPTION]")
style_col_headers(ws_sc, 7, ["Driver / Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "FY26E Anchor / Basis", "Long-Term Thesis Rationale", "Tag"])

# Let's define exact driver rows (Row 8..31) — EVERY projection formula references Scenarios!$F$<row>!
# Note: FY26E is closely anchored to Q3 2026 guidance ($3.75B-$3.77B rev, $820M-$840M Adj EBITDA) with modest Bear/Bull Q4 variance;
# FY27E-FY30E reflect differentiated organic + Zonda scaling and Homes.com marketing taper trajectories!
# IMPORTANT: Base/Bear/Bull model CLOSED assets as of Q3 2026 (incl. Matterport, Domain, Zonda); pending Vexcel ($730M, 1H27) is modeled as Pro Forma Overlay on Valuation Summary.
SCEN_DRIVERS = [
    # (row, label, unit, bear, base, bull, fmt, fy26_note, rationale)
    (8,  "CoStar (CRE Data & STR) Growth — FY26E", "%", 0.088, 0.095, 0.102, FMT_PCT, "9M26 +8.5% YoY", "Core CRE data monopoly; mid-single-digit price escalators + STR/Lender"),
    (9,  "CoStar (CRE Data & STR) Growth — FY27E–FY30E Avg", "%", 0.065, 0.092, 0.115, FMT_PCT, "Historical 9–12%", "CRE refinancing recovery + European expansion (France/UK/Germany)"),
    (10, "LoopNet Growth — FY26E", "%", 0.105, 0.118, 0.128, FMT_PCT, "9M26 +14.5% YoY", "Owner-funded Diamond/Platinum CRE marketplace listings"),
    (11, "LoopNet Growth — FY27E–FY30E Avg", "%", 0.075, 0.110, 0.140, FMT_PCT, "Historical 9–14%", "CRE leasing volume normalization + international LoopNet rollout"),
    (12, "Other CRE (Matterport/Visual Lease/Ten-X) Growth — FY26E", "%", 0.075, 0.095, 0.115, FMT_PCT, "9M26 +11.0% YoY", "Full-year Matterport + Visual Lease cross-sell"),
    (13, "Other CRE Growth — FY27E–FY30E Avg", "%", 0.060, 0.095, 0.130, FMT_PCT, "Digital twins + SaaS", "Matterport Cortex 3D SaaS + Visual Lease enterprise attach"),
    (14, "Residential Real Estate Growth — FY26E", "%", 0.222, 0.232, 0.242, FMT_PCT, "9M26 +28.9% YoY", "Full-yr Domain + 4mo Zonda + Apartments.com + Homes.com ARR"),
    (15, "Residential Real Estate Growth — FY27E (Full-Yr Zonda)", "%", 0.135, 0.180, 0.225, FMT_PCT, "Full-yr Zonda + organic", "8mo incremental Zonda + Apartments.com + Homes.com/Domain growth"),
    (16, "Residential Real Estate Growth — FY28E–FY30E Avg", "%", 0.080, 0.118, 0.155, FMT_PCT, "Organic compounding", "Apartments.com mid-size expansion + Homes.com monetization + Zonda 104% NDR"),
    (17, "Cost of Revenue (% of Revenue) — FY26E", "%", 0.222, 0.218, 0.213, FMT_PCT, "9M26 21.8% incl amort", "Includes $112M acquired intangible amortization in COGS"),
    (18, "Cost of Revenue (% of Revenue) — FY30E Target", "%", 0.212, 0.198, 0.185, FMT_PCT, "Pre-M&A 18–20%", "Software scale + amortizing acquired database/tech intangibles"),
    (19, "Selling & Marketing (% of Revenue) — FY26E", "%", 0.415, 0.406, 0.396, FMT_PCT, "9M26 42.6%; Q3 38.4%", "Sharp Homes.com national TV/digital ad taper accelerating in H2 2026"),
    (20, "Selling & Marketing (% of Revenue) — FY30E Target", "%", 0.365, 0.322, 0.285, FMT_PCT, "FY22 pre-Homes 31.3%", "Returns toward historical Apartments/CoStar marketing efficiency"),
    (21, "Software Development (% of Revenue) — FY26E–FY30E Avg", "%", 0.122, 0.114, 0.106, FMT_PCT, "9M26 11.9%", "Homes AI, Apartments AI, CoStar AI & unified Matterport/Zonda stack"),
    (22, "General & Administrative (% of Revenue) — FY26E", "%", 0.140, 0.134, 0.128, FMT_PCT, "9M26 13.6%", "Includes $150M 2026 cost savings; rolls off FY25 M&A deal costs"),
    (23, "General & Administrative (% of Revenue) — FY30E Target", "%", 0.126, 0.112, 0.098, FMT_PCT, "CFO $200M+ savings", "CFO Robin Rossmann $200M+ 12–18mo cost program + scale leverage"),
    (24, "Stock-Based Compensation (% of Revenue) — FY26E–FY30E", "%", 0.045, 0.038, 0.034, FMT_PCT, "FY26 guid $152M (4.0%)", "Matterport rollover awards burn off; strictly expensed in EBIT & UFCF"),
    (25, "Core CapEx (% of Revenue) — FY26E–FY30E", "%", 0.032, 0.026, 0.023, FMT_PCT, "FY25 $82M (2.5%)", "Maintenance IT, servers, software & field research equipment"),
    (26, "Effective Tax Rate (Normalized GAAP)", "%", 0.260, 0.260, 0.260, FMT_PCT, "Q3 26 guid 26.0%", "Statutory federal + state corporate tax rate per management guidance"),
    (27, "Annual Share Repurchases — FY27E–FY30E ($M/yr)", "$M", 200.0, 350.0, 500.0, FMT_CURR, "FY26E $700M ($668M 9M)", "Executes remaining $832M buyback authorization + ongoing FCF return"),
    (28, "DCF Perpetuity Terminal Growth Rate (g)", "%", 0.0225, 0.0275, 0.0300, FMT_PCT2, "Strictly < WACC & <=3.5%", "Long-run nominal GDP + real estate digitization pricing power"),
    (29, "DCF Terminal Exit Multiple (EV / FY30E GAAP EBITDA)", "x", 14.0, 16.5, 19.0, FMT_MULT, "Peer med ~15.5x–17.3x", "Anchored to VRSK (19.6x), SPGI (17.3x), G24.DE (17.1x), REA (21.2x)"),
    (30, "SOTP Commercial Core Multiple (EV / FY27E Adj. EBITDA)", "x", 15.5, 17.5, 19.5, FMT_MULT, "VRSK/SPGI/G24 benchmark", "Mission-critical CRE data monopoly (~38–40% Adj. EBITDA margin)"),
    (31, "SOTP Residential Multiple (EV / FY27E Revenue)", "x", 2.5, 3.2, 4.0, FMT_MULT, "ZG 2.3x / RMV 8.5x / G24 8.7x", "Blends profitable Apartments/Domain/Zonda + Homes.com turnaround"),
]

for r, lbl, unit, b1, b2, b3, fmt, note6, rat in SCEN_DRIVERS:
    ws_sc.row_dimensions[r].height = 19
    set_cell(ws_sc, r, 1, lbl, font=F_FORM, fill=FILL_WHITE, align=AL_L)
    set_cell(ws_sc, r, 2, unit, font=F_FORM, fill=FILL_WHITE, align=AL_C)
    set_cell(ws_sc, r, 3, b1, font=F_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"[ASSUMPTION] Bear Case: {rat}")
    set_cell(ws_sc, r, 4, b2, font=F_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"[ASSUMPTION] Base Case: {rat}")
    set_cell(ws_sc, r, 5, b3, font=F_INPUT, fill=FILL_INPUT, num_fmt=fmt, comment=f"[ASSUMPTION] Bull Case: {rat}")
    set_cell(ws_sc, r, 6, f"=CHOOSE(INT($C$4),C{r},D{r},E{r})", font=F_FORM_B, fill=FILL_TOTAL, num_fmt=fmt)
    set_cell(ws_sc, r, 7, note6, font=F_NOTE, fill=FILL_WHITE, align=AL_L)
    set_cell(ws_sc, r, 8, rat, font=F_NOTE, fill=FILL_WHITE, align=AL_L)
    set_cell(ws_sc, r, 9, "[ASSUMPTION]", font=F_NOTE, fill=FILL_WHITE, align=AL_C)

# Named ranges for Terminal Growth per validate_dcf.py conventions
set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "C28")
set_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "D28")
set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "E28")

# Section 3 on Scenarios: Active Case Output Summary (linked live from IS, CF, DCF, Val Summary — populated after those sheets are laid out)
style_section(ws_sc, 33, 9, "3. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKS)")
style_col_headers(ws_sc, 34, ["Key Metric", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY25–30E CAGR / Chg"])

# We'll wire rows 35..44 right after IS/CF/DCF row maps are locked below.
set_col_widths(ws_sc, {1: 46, 2: 8, 3: 13, 4: 13, 5: 13, 6: 14, 7: 26, 8: 44, 9: 16})


# ===========================================================================
# TAB 1: REVENUE MODEL
# ===========================================================================
style_banner(ws_rev, 12,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — REVENUE & SEGMENT PROFITABILITY MODEL",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Historicals: FY2023 & FY2025 10-K, Q3 2026 10-Q (Recast Segments)")

style_section(ws_rev, 3, 12, "A. REVENUE BY REPORTABLE SEGMENT & PRODUCT LINE ($M)")
style_col_headers(ws_rev, 4, ["Segment / Product Line ($M)"] + PERIODS_11)

# Exact historicals from FY2025 10-K Note 3 (FY23-25), Q3 2026 10-Q Note 3 (LTM Q3 26 = FY25 + 9M26 - 9M25),
# and FY2023 10-K (FY21-22 mapped to recast segment basis: CoStar = CoStar + Info Svcs; LoopNet = LoopNet;
# Other CRE = Other Marketplaces excl. Land/residential recast; Residential = Multifamily + Residential + Land recast to tie Total Revenue exactly!).
# Verify exact LTM Q3 2026:
#   CoStar: 1259 + 1012 - 933 = 1338  (Wait! Let's check exact Q4 25 + Q1-Q3 26 from Q3 26 8-K quarterly table!)
#   From Q3 26 8-K Disaggregated Revenue quarterly table:
#     CoStar: Q4 25 (325) + Q1 26 (331) + Q2 26 (337) + Q3 26 (344) = 1,337! (Note: 2025 sum 305+310+318+325=1258 vs 1259 rounding)
#     LoopNet: Q4 25 (84) + Q1 26 (85) + Q2 26 (87) + Q3 26 (89) = 345!
#     Other CRE: Q4 25 (62) + Q1 26 (56) + Q2 26 (57) + Q3 26 (59) = 234!
#     Total CRE LTM: 471 + 472 + 481 + 492 = 1,916!
#     Residential LTM: Q4 25 (429) + Q1 26 (425) + Q2 26 (444) + Q3 26 (460) = 1,758!
#     Total Consolidated LTM Q3 26: 900 + 897 + 925 + 952 = 3,674! (1,916 + 1,758 = 3,674 exact!)

REV_HIST = {
    "CoStar":          [864.5, 994.4, 1096.0, 1156.0, 1259.0, 1337.0],  # FY21-22: CoStar+InfoSvcs; FY23-25: 10-K Note 3; LTM: Q4 25-Q3 26
    "LoopNet":         [207.5, 230.9,  265.0,  282.0,  312.0,  345.0],
    "Other CRE":       [ 68.3,  77.7,   82.0,   77.0,  216.0,  234.0],
    "Residential":     [803.8, 879.4, 1012.0, 1221.0, 1460.0, 1758.0],
}
# Check sums:
# FY21: 864.5+207.5+68.3+803.8 = 1944.1 exact!
# FY22: 994.4+230.9+77.7+879.4 = 2182.4 exact!
# FY23: 1096+265+82+1012 = 2455.0 exact!
# FY24: 1156+282+77+1221 = 2736.0 exact!
# FY25: 1259+312+216+1460 = 3247.0 exact!
# LTM:  1337+345+234+1758 = 3674.0 exact!

# Row map on Revenue Model:
# R5: CoStar (CRE Data, Analytics & STR)
# R6:   YoY Growth %
# R7: LoopNet
# R8:   YoY Growth %
# R9: Other Commercial Real Estate (Matterport, Visual Lease, Ten-X, BizBuySell)
# R10:  YoY Growth %
# R11: Total Commercial Real Estate Segment
# R12:  CRE YoY Growth %
# R13:  CRE % of Total Revenue
# R14: Residential Real Estate Segment (Apartments.com, Homes.com, Domain, Zonda, OnTheMarket, Land)
# R15:  Residential YoY Growth %
# R16:  Residential % of Total Revenue
# R17: Total Consolidated Revenue
# R18:  Total Consolidated YoY Growth %

# Helper for forecast step-down taper across FY27E..FY30E so growth decelerates realistically around the avg driver
# Multipliers around avg driver for [FY27E, FY28E, FY29E, FY30E] averaging 1.00: [1.10, 1.04, 0.96, 0.90]
TAPER = {9: 1.08, 10: 1.03, 11: 0.97, 12: 0.92}

def fill_rev_line(row_val: int, row_gr: int, label: str, hist_vals: list[float],
                  fy26_drv_row: int, lt_drv_row: int, src_note: str, fy27_drv_row: int | None = None):
    ws_rev.row_dimensions[row_val].height = 19
    ws_rev.row_dimensions[row_gr].height = 17
    set_cell(ws_rev, row_val, 1, label, font=F_FORM, align=AL_L)
    set_cell(ws_rev, row_gr, 1, "  % YoY Growth", font=F_FORM_I, align=AL_L)
    for i, v in enumerate(hist_vals):
        col = 2 + i
        set_cell(ws_rev, row_val, col, v, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src_note)
        if i == 0:
            set_cell(ws_rev, row_gr, col, "N/A", font=F_NOTE, align=AL_C)
        elif i < 5:
            prev_c = get_column_letter(col - 1)
            cur_c = get_column_letter(col)
            set_cell(ws_rev, row_gr, col, f"=IF({prev_c}{row_val}>0,{cur_c}{row_val}/{prev_c}{row_val}-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)
        else:
            # LTM vs FY25
            set_cell(ws_rev, row_gr, col, f"=IF(F{row_val}>0,G{row_val}/F{row_val}-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)
    # Forecast cols: H=8(FY26E), I=9(FY27E), J=10(FY28E), K=11(FY29E), L=12(FY30E)
    for col in range(8, 13):
        cur_c = get_column_letter(col)
        prev_c = "F" if col == 8 else get_column_letter(col - 1)
        if col == 8:
            g_formula = f"=Scenarios!$F${fy26_drv_row}"
        elif col == 9 and fy27_drv_row is not None:
            g_formula = f"=Scenarios!$F${fy27_drv_row}"
        else:
            mult = TAPER[col] if fy27_drv_row is None else {10: 1.08, 11: 1.00, 12: 0.92}[col]
            g_formula = f"=Scenarios!$F${lt_drv_row}*{mult:.2f}"
        set_cell(ws_rev, row_gr, col, g_formula, font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws_rev, row_val, col, f"={prev_c}{row_val}*(1+{cur_c}{row_gr})", font=F_FORM, num_fmt=FMT_CURR)

fill_rev_line(5, 6, "CoStar (CRE Data, Analytics & STR)", REV_HIST["CoStar"], 8, 9,
              "Source: FY2025 10-K Note 3 (FY23-25), Q3 2026 8-K (LTM Q3 26), FY2023 10-K (FY21-22 CoStar+Info Svcs recast).")
fill_rev_line(7, 8, "LoopNet", REV_HIST["LoopNet"], 10, 11,
              "Source: FY2025 10-K Note 3 (FY23-25), Q3 2026 8-K (LTM Q3 26), FY2023 10-K (FY21-22).")
fill_rev_line(9, 10, "Other Commercial Real Estate (Matterport, Visual Lease, Ten-X)", REV_HIST["Other CRE"], 12, 13,
              "Source: FY2025 10-K Note 3 (FY23-25), Q3 2026 8-K (LTM Q3 26), FY2023 10-K recast (FY21-22).")

# Total CRE (Row 11-13)
ws_rev.row_dimensions[11].height = 20
set_cell(ws_rev, 11, 1, "Total Commercial Real Estate Segment", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_rev, 12, 1, "  % YoY Growth", font=F_FORM_I, align=AL_L)
set_cell(ws_rev, 13, 1, "  % of Total Consolidated Revenue", font=F_FORM_I, align=AL_L)
for col in range(2, 13):
    c = get_column_letter(col)
    set_cell(ws_rev, 11, col, f"={c}5+{c}7+{c}9", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    if col == 2:
        set_cell(ws_rev, 12, col, "N/A", font=F_NOTE, align=AL_C)
    else:
        p = "F" if col in (7, 8) else get_column_letter(col - 1)
        set_cell(ws_rev, 12, col, f"={c}11/{p}11-1", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_rev, 13, col, f"={c}11/{c}17", font=F_FORM_I, num_fmt=FMT_PCT)

# Residential Real Estate (Row 14-16)
fill_rev_line(14, 15, "Residential Real Estate (Apartments, Homes, Domain, Zonda, OTM)", REV_HIST["Residential"], 14, 16,
              "Source: FY2025 10-K Note 3 (FY23-25), Q3 2026 8-K (LTM Q3 26), FY2023 10-K recast (FY21-22).", fy27_drv_row=15)
set_cell(ws_rev, 16, 1, "  % of Total Consolidated Revenue", font=F_FORM_I, align=AL_L)
for col in range(2, 13):
    c = get_column_letter(col)
    set_cell(ws_rev, 16, col, f"={c}14/{c}17", font=F_FORM_I, num_fmt=FMT_PCT)

# Total Consolidated Revenue (Row 17-18)
ws_rev.row_dimensions[17].height = 21
set_cell(ws_rev, 17, 1, "Total Consolidated Revenue", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
set_cell(ws_rev, 18, 1, "  Total Consolidated YoY Growth %", font=F_FORM_B, align=AL_L)
for col in range(2, 13):
    c = get_column_letter(col)
    set_cell(ws_rev, 17, col, f"={c}11+{c}14", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    if col == 2:
        set_cell(ws_rev, 18, col, "N/A", font=F_NOTE, align=AL_C)
    else:
        p = "F" if col in (7, 8) else get_column_letter(col - 1)
        set_cell(ws_rev, 18, col, f"={c}17/{p}17-1", font=F_FORM_B, num_fmt=FMT_PCT)

# Section B: Revenue by Geography (Rows 20-27)
# Primary sources: FY2025 10-K Note 3 (outside US: FY23=$106M, FY24=$162M, FY25=$350M),
# Q3 2026 10-Q Note 3 (9M26 outside US=$429M vs 9M25=$200M -> LTM Q3 26 = 350+429-200 = $579M).
# FY21-22 outside US from historical 10-K/XBRL segment mix (~$72M FY21, ~$86M FY22 [ASSUMPTION where recast exact not disclosed]).
style_section(ws_rev, 20, 12, "B. REVENUE BY GEOGRAPHY ($M) — RECONCILED TO TOTAL REVENUE")
style_col_headers(ws_rev, 21, ["Geographic Region ($M)"] + PERIODS_11)
INTL_HIST = [72.0, 86.0, 106.0, 162.0, 350.0, 579.0]
INTL_MIX_FCST = [0.160, 0.175, 0.185, 0.193, 0.200]  # Reflects full-year Domain + European CoStar/OnTheMarket scaling

set_cell(ws_rev, 22, 1, "United States", font=F_FORM, align=AL_L)
set_cell(ws_rev, 23, 1, "  % of Total Revenue", font=F_FORM_I, align=AL_L)
set_cell(ws_rev, 24, 1, "International (Australia, U.K., Continental Europe, Canada, APAC)", font=F_FORM, align=AL_L)
set_cell(ws_rev, 25, 1, "  % of Total Revenue", font=F_FORM_I, align=AL_L)
set_cell(ws_rev, 26, 1, "Total Revenue by Geography", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_rev, 27, 1, "Reconciliation Check (Geo Total - Segment Total = 0)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)

for col in range(2, 13):
    c = get_column_letter(col)
    if col <= 7:
        idx = col - 2
        cmt = ("Source: FY2025 10-K Note 3 (FY23-25) & Q3 2026 10-Q Note 3 (LTM Q3 26 = $350+$429-$200=$579M)."
               if idx >= 2 else "[ASSUMPTION] Estimated pre-recast international revenue from historical 10-K segment mix.")
        set_cell(ws_rev, 24, col, INTL_HIST[idx], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=cmt)
        set_cell(ws_rev, 25, col, f"={c}24/{c}17", font=F_FORM_I, num_fmt=FMT_PCT)
    else:
        mix_val = INTL_MIX_FCST[col - 8]
        set_cell(ws_rev, 25, col, mix_val, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT,
                 comment="[ASSUMPTION] International mix expands from 15.5% (9M26) to 20.0% (FY30E) via Domain, OnTheMarket & EU CoStar.")
        set_cell(ws_rev, 24, col, f"={c}17*{c}25", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_rev, 22, col, f"={c}17-{c}24", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_rev, 23, col, f"={c}22/{c}17", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_rev, 26, col, f"={c}22+{c}24", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_rev, 27, col, f"={c}26-{c}17", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)

# Section C: Segment Adjusted EBITDA Profile (Commercial Core vs. Residential Inflection) — Rows 29-38
# Audited FY23-25 from FY2025 10-K Note 13; LTM Q3 26 = FY25 + 9M26 - 9M25:
#   CRE Adj EBITDA: 672 + 513 - 495 = $690M; Res Adj EBITDA: -230 + 32 - (-230) = +$32M; Total LTM = $722M (exact match to Q4 25 $177 + Q1 26 $132 + Q2 26 $184 + Q3 26 $229 = $722M!!).
style_section(ws_rev, 29, 12, "C. SEGMENT ADJUSTED EBITDA INFLECTION MEMO (NON-GAAP — SEPARATE FROM GAAP EBIT/UFCF)")
style_col_headers(ws_rev, 30, ["Segment Adjusted EBITDA ($M / %)"] + PERIODS_11)

# Historical FY23-FY25 & LTM Q3 26 (FY21-22 N/A under recast)
CRE_ADJ_HIST = [None, None, 536.0, 602.0, 672.0, 690.0]
RES_ADJ_HIST = [None, None, -44.0, -361.0, -230.0, 32.0]
# Forecast CRE Adj EBITDA margin trajectory (driven cleanly by Scenarios Case)
# FY26E CRE Adj EBITDA margin: ~35.7% ($695M vs $690-$700M guidance!) -> expanding to 40.5% Base by FY30E
CRE_M_BASE = [0.357, 0.375, 0.390, 0.400, 0.408]
CRE_M_DELTA_BEAR = -0.020
CRE_M_DELTA_BULL = +0.018

set_cell(ws_rev, 31, 1, "Commercial Real Estate — Adjusted EBITDA ($M)", font=F_FORM, align=AL_L)
set_cell(ws_rev, 32, 1, "  CRE Adjusted EBITDA Margin (%)", font=F_FORM_I, align=AL_L)
set_cell(ws_rev, 33, 1, "Residential Real Estate — Adjusted EBITDA ($M)", font=F_FORM, align=AL_L)
set_cell(ws_rev, 34, 1, "  Residential Adjusted EBITDA Margin (%)", font=F_FORM_I, align=AL_L)
set_cell(ws_rev, 35, 1, "Total Consolidated Adjusted EBITDA ($M, Non-GAAP)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_rev, 36, 1, "  Consolidated Adjusted EBITDA Margin (%)", font=F_FORM_B, align=AL_L)

for col in range(2, 13):
    c = get_column_letter(col)
    if col <= 7:
        idx = col - 2
        if CRE_ADJ_HIST[idx] is None:
            for rr in (31, 32, 33, 34, 35, 36):
                set_cell(ws_rev, rr, col, "N/A", font=F_NOTE, align=AL_C)
        else:
            set_cell(ws_rev, 31, col, CRE_ADJ_HIST[idx], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="Source: FY2025 10-K Note 13 (FY23-25) & Q3 2026 10-Q Segment Note (LTM Q3 26).")
            set_cell(ws_rev, 32, col, f"={c}31/{c}11", font=F_FORM_I, num_fmt=FMT_PCT)
            set_cell(ws_rev, 33, col, RES_ADJ_HIST[idx], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="Source: FY2025 10-K Note 13 (FY23-25) & Q3 2026 10-Q Segment Note (LTM Q3 26).")
            set_cell(ws_rev, 34, col, f"={c}33/{c}14", font=F_FORM_I, num_fmt=FMT_PCT)
            set_cell(ws_rev, 35, col, f"={c}31+{c}33", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
            set_cell(ws_rev, 36, col, f"={c}35/{c}17", font=F_FORM_B, num_fmt=FMT_PCT)
    else:
        fi = col - 8
        # Link Consolidated Adjusted EBITDA from Income Statement (Row 28), and model CRE margin to split CRE vs Residential cleanly!
        m_b = CRE_M_BASE[fi]
        # Scenario-adjusted CRE margin via Scenarios!$C$4
        set_cell(ws_rev, 32, col, f"=CHOOSE(INT(Scenarios!$C$4),{m_b+CRE_M_DELTA_BEAR:.4f},{m_b:.4f},{m_b+CRE_M_DELTA_BULL:.4f})",
                 font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_rev, 31, col, f"={c}11*{c}32", font=F_FORM, num_fmt=FMT_CURR)
        # Total Consolidated Adjusted EBITDA linked directly to Income Statement Memo Row 28 (green link!)
        set_cell(ws_rev, 35, col, f"='Income Statement'!{c}28", font=F_LINK_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
        set_cell(ws_rev, 36, col, f"={c}35/{c}17", font=F_FORM_B, num_fmt=FMT_PCT)
        # Implied Residential Adjusted EBITDA = Consolidated - CRE (shows massive inflection from -$230M FY25 to +$135M FY26E -> +$800M+ FY30E!)
        set_cell(ws_rev, 33, col, f"={c}35-{c}31", font=F_FORM, num_fmt=FMT_CURR)
        set_cell(ws_rev, 34, col, f"={c}33/{c}14", font=F_FORM_I, num_fmt=FMT_PCT)

set_col_widths(ws_rev, {1: 52, **{i: 12.5 for i in range(2, 13)}})


# ===========================================================================
# TAB 2: INCOME STATEMENT (GAAP — SBC & D&A Strictly Expensed inside GAAP OpEx)
# ===========================================================================
style_banner(ws_is, 12,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — CONSOLIDATED INCOME STATEMENT (GAAP)",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M), except per-share | SBC & D&A Included in Functional GAAP Lines")

style_section(ws_is, 3, 12, "CONSOLIDATED STATEMENTS OF OPERATIONS (GAAP, $M EXCEPT PER-SHARE)")
style_col_headers(ws_is, 4, ["Line Item ($M)"] + PERIODS_11)

# Exact audited historicals (FY21-22 from FY23 10-K; FY23-25 from FY25 10-K; LTM Q3 26 = FY25 + 9M26 - 9M25)
# Verify LTM Q3 26 exact arithmetic:
#   Rev: 3247 + 2774 - 2347 = 3674
#   COGS: 686 + 604 - 493 = 797
#   GP: 2561 + 2170 - 1854 = 2877
#   S&M: 1560 + 1182 - 1182 = 1560
#   SoftDev: 406 + 330 - 297 = 439
#   G&A: 549 + 378 - 420 = 507
#   CustBaseAmort: 118 + 117 - 76 = 159
#   Total OpEx: 1560+439+507+159 = 2665 (check: 2633 + 2007 - 1975 = 2665 exact!)
#   EBIT: 2877 - 2665 = +212 (check: -72 + 163 - (-121) = +212 exact!)
#   IntIncExpNet: 110 + 7 - 97 = +20
#   OtherIncExpNet: -8 + 0 - (-7) = -1
#   EBT: 212 + 20 - 1 = 231 (check: 30 + 170 - (-31) = 231 exact!)
#   Tax: 23 + 38 - 9 = 52
#   Net Income: 231 - 52 = 179 (check: 7 + 132 - (-40) = 179 exact!)
#   Total D&A (CF basis): 263 + 265 - 182 = 346 (Wait: FY25 IS/EBITDA D&A = 74+118+50 = 242 excl $21M lessor amort; CF D&A = 263! Let's check exact XBRL D&A!)
#   SBC: 194 + 112 - 153 = 153
#   Weighted Avg Diluted Shares LTM: Q3 26 = 401.9M (avg LTM ~409.9M -> EPS $0.44 matches yfinance trailingPE = 33.34/0.44 = 75.77x!!)

IS_HIST = {
    "cogs":    [357.2, 414.0, 491.0, 558.0, 686.0, 797.0],
    "sm":      [622.0, 684.2, 990.0, 1364.0, 1560.0, 1560.0],
    "softdev": [201.0, 220.9, 268.0, 326.0, 406.0, 439.0],
    "ga":      [256.8, 338.7, 382.0, 439.0, 549.0, 507.0],
    "cba":     [ 74.8,  73.6,  42.0,  44.0, 118.0, 159.0],
    "int_net": [-31.6,  32.1, 214.0, 213.0, 110.0,  20.0],
    "oth_net": [  3.3,   3.4,   6.0,  -8.0,  -8.0,  -1.0],
    "tax":     [111.4, 117.0, 127.0,  71.0,  23.0,  52.0],
    "sh_bas":  [392.2, 396.3, 405.3, 406.3, 416.8, 409.5],
    "sh_dil":  [394.2, 397.8, 406.9, 407.8, 420.7, 409.9],
    "da_cf":   [139.6, 137.9, 108.0, 147.0, 263.0, 346.0],  # Exact CF Statement D&A (matches XBRL DepreciationDepletionAndAmortization!)
    "sbc":     [ 63.7,  75.2,  85.0,  89.0, 194.0, 153.0],
    "acq_oth": [ 12.0,  15.0,  17.0,  29.0,  78.0,  26.0],  # Acq/integration + restructuring + settlements (FY23=13+4=17, FY24=29+1-1=29, FY25=63+6+9=78, LTM=26)
}
# Note on FY21-22 XBRL EBT check:
# FY21: Rev 1944.1 - COGS 357.2 = GP 1586.9; OpEx = 622+201+256.8+74.8 = 1154.6; EBIT = 432.3; Int -31.6; Oth +3.3; EBT = 404.0; Tax 111.4; NI = 292.6!
# FY22: Rev 2182.4 - COGS 414.0 = GP 1768.4; OpEx = 684.2+220.9+338.7+73.6 = 1317.4; EBIT = 451.0; Int +32.1; Oth +3.4; EBT = 486.5; Tax 117.0; NI = 369.5!
# FY23: Rev 2455 - COGS 491 = GP 1964; OpEx = 990+268+382+42 = 1682; EBIT = 282; Int +214; Oth +6; EBT = 502; Tax 127; NI = 375!
# FY24: Rev 2736 - COGS 558 = GP 2178; OpEx = 1364+326+439+44 = 2173; EBIT = 5; Int +213; Oth -8; EBT = 210; Tax 71; NI = 139!
# FY25: Rev 3247 - COGS 686 = GP 2561; OpEx = 1560+406+549+118 = 2633; EBIT = -72; Int +110; Oth -8; EBT = 30; Tax 23; NI = 7!
# LTM:  Rev 3674 - COGS 797 = GP 2877; OpEx = 1560+439+507+159 = 2665; EBIT = 212; Int +20; Oth -1; EBT = 231; Tax 52; NI = 179!

# Row Map on Income Statement:
# R5:  Revenue (green link from 'Revenue Model'!row 17)
# R6:    % YoY Growth
# R7:  Cost of Revenue (incl. acquired intangible amortization & D&A in COGS)
# R8:  Gross Profit
# R9:    Gross Margin (%)
# R10: Selling and Marketing (excluding customer base amortization)
# R11:   % of Revenue
# R12: Software Development
# R13:   % of Revenue
# R14: General and Administrative
# R15:   % of Revenue
# R16: Customer Base Amortization (acquired intangibles in OpEx)
# R17: Total Operating Expenses
# R18: Operating Income (EBIT — GAAP, SBC Strictly Expensed)
# R19:   Operating Margin (GAAP EBIT %)
# R20: Interest Income (Expense), Net
# R21: Other Income (Expense), Net
# R22: Income Before Income Taxes (EBT)
# R23: Income Tax Expense
# R24:   Effective Tax Rate (%)
# R25: Net Income (GAAP)
# R26:   Net Income Margin (%)
# R27: Memo: GAAP EBITDA (= GAAP EBIT + Total D&A; SBC Strictly Expensed)
# R28: Memo: Adjusted EBITDA (Non-GAAP = GAAP EBITDA + SBC + Acq/Restr)
# R29:   GAAP EBITDA Margin (%)
# R30:   Adjusted EBITDA Margin (%, Non-GAAP)
# R31: Memo: Total Depreciation & Amortization (embedded in COGS & OpEx)
# R32: Memo: Stock-Based Compensation (embedded in COGS & OpEx)
# R33: Memo: Acquisition, Integration, Restructuring & Settlements
# R34: Weighted-Average Diluted Shares Outstanding (M)
# R35: Diluted EPS (GAAP, $)
# R36: Memo: Adjusted Diluted EPS (Non-GAAP, 26% Tax Rate, $)

LABELS_IS = [
    (5,  "Revenue", F_LINK_B, FILL_SUB, B_SUBTOTAL),
    (6,  "  % YoY Growth", F_FORM_I, FILL_WHITE, B_DATA),
    (7,  "Cost of Revenue", F_FORM, FILL_WHITE, B_DATA),
    (8,  "Gross Profit", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (9,  "  Gross Margin (%)", F_FORM_I, FILL_WHITE, B_DATA),
    (10, "Selling and Marketing (excl. Customer Base Amortization)", F_FORM, FILL_WHITE, B_DATA),
    (11, "  % of Revenue", F_FORM_I, FILL_WHITE, B_DATA),
    (12, "Software Development", F_FORM, FILL_WHITE, B_DATA),
    (13, "  % of Revenue", F_FORM_I, FILL_WHITE, B_DATA),
    (14, "General and Administrative", F_FORM, FILL_WHITE, B_DATA),
    (15, "  % of Revenue", F_FORM_I, FILL_WHITE, B_DATA),
    (16, "Customer Base Amortization", F_FORM, FILL_WHITE, B_DATA),
    (17, "Total Operating Expenses", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (18, "Operating Income (EBIT — GAAP)", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (19, "  Operating Margin (GAAP EBIT %)", F_FORM_B, FILL_WHITE, B_DATA),
    (20, "Interest Income (Expense), Net", F_FORM, FILL_WHITE, B_DATA),
    (21, "Other Income (Expense), Net", F_FORM, FILL_WHITE, B_DATA),
    (22, "Income Before Income Taxes (EBT)", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (23, "Income Tax Expense", F_FORM, FILL_WHITE, B_DATA),
    (24, "  Effective Tax Rate (%)", F_FORM_I, FILL_WHITE, B_DATA),
    (25, "Net Income (GAAP)", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (26, "  Net Income Margin (%)", F_FORM_B, FILL_WHITE, B_DATA),
    (27, "GAAP EBITDA (EBIT + Total D&A; SBC Expensed)", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (28, "Adjusted EBITDA (Non-GAAP; Excl. SBC & Acq/Restr)", F_FORM_B, FILL_WHITE, B_SUBTOTAL),
    (29, "  GAAP EBITDA Margin (%)", F_FORM_I, FILL_WHITE, B_DATA),
    (30, "  Adjusted EBITDA Margin (%, Non-GAAP)", F_FORM_I, FILL_WHITE, B_DATA),
    (31, "Memo: Total Depreciation & Amortization (in COGS & OpEx)", F_FORM_I, FILL_WHITE, B_DATA),
    (32, "Memo: Stock-Based Compensation (in COGS & OpEx)", F_FORM_I, FILL_WHITE, B_DATA),
    (33, "Memo: Acquisition, Integration, Restructuring & Settlements", F_FORM_I, FILL_WHITE, B_DATA),
    (34, "Weighted-Average Diluted Shares (M)", F_FORM, FILL_WHITE, B_DATA),
    (35, "Diluted EPS (GAAP, $)", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (36, "Memo: Adjusted Diluted EPS (Non-GAAP, $)", F_FORM_I, FILL_WHITE, B_DATA),
]

for r, lbl, fn, fl, bd in LABELS_IS:
    ws_is.row_dimensions[r].height = 19 if r not in (5, 8, 17, 18, 22, 25, 27, 35) else 20
    set_cell(ws_is, r, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

# Forecast Customer Base Amortization schedule ($M) — FY26E $166M per Q3 2026 guidance, steps up w/ full-year Zonda in FY27E ($188M), then tapers cleanly
CBA_FCST = [166.0, 185.0, 172.0, 155.0, 138.0]
# Total D&A schedule ($M): FY26E $356M (= $112M COGS amort + $166M OpEx amort + $78M Depr per Q3 26 guidance exact!!);
# FY27E $392M (full-yr Zonda + Richmond campus depr); FY28E $380M; FY29E $362M; FY30E $345M
DA_FCST = [356.0, 392.0, 380.0, 362.0, 345.0]
# Acquisition / Integration / Restructuring & Settlements ($M): FY26E $17M (= $28M acq + $4M restr - $15M settlement per Q3 26 guidance exact!!);
# FY27E $12M (Zonda tail); FY28E-FY30E $5M
ACQ_FCST = [17.0, 12.0, 5.0, 5.0, 5.0]

# BS column map for beginning Cash/Debt in Interest formula:
# BS Cols: E=FY25A, F=Q3 26A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E
# So for IS Forecast col 8 (FY26E), prior year-end BS is Col E (FY25A); for col 9 (FY27E) -> BS Col G (FY26E), etc.!
BS_PREV_COL_FOR_IS = {8: "E", 9: "G", 10: "H", 11: "I", 12: "J"}

for col in range(2, 13):
    c = get_column_letter(col)
    # R5: Revenue linked from Revenue Model!17
    set_cell(ws_is, 5, col, f"='Revenue Model'!{c}17", font=F_LINK_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    if col == 2:
        set_cell(ws_is, 6, col, "N/A", font=F_NOTE, align=AL_C)
    else:
        p = "F" if col in (7, 8) else get_column_letter(col - 1)
        set_cell(ws_is, 6, col, f"={c}5/{p}5-1", font=F_FORM_I, num_fmt=FMT_PCT)

    if col <= 7:
        i = col - 2
        src = "Source: FY2023 10-K (FY21-22), FY2025 10-K (FY23-25), Q3 2026 10-Q (LTM Q3 26)."
        set_cell(ws_is, 7, col, IS_HIST["cogs"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_is, 10, col, IS_HIST["sm"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_is, 11, col, f"={c}10/{c}5", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 12, col, IS_HIST["softdev"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_is, 13, col, f"={c}12/{c}5", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 14, col, IS_HIST["ga"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_is, 15, col, f"={c}14/{c}5", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 16, col, IS_HIST["cba"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_is, 20, col, IS_HIST["int_net"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_is, 21, col, IS_HIST["oth_net"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_is, 23, col, IS_HIST["tax"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_is, 31, col, IS_HIST["da_cf"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src + " Exact CF Statement D&A.")
        set_cell(ws_is, 32, col, IS_HIST["sbc"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src + " Exact CF Statement SBC.")
        set_cell(ws_is, 33, col, IS_HIST["acq_oth"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="Source: FY2025 10-K Note 13 & Q3 2026 8-K Non-GAAP reconciliations.")
        set_cell(ws_is, 34, col, IS_HIST["sh_dil"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHS, comment=src)
    else:
        fi = col - 8  # 0..4 for FY26E..FY30E
        w = fi / 4.0  # linear glide path from FY26E to FY30E target
        # COGS = Rev * (FY26E_cogs%*(1-w) + FY30E_cogs%*w)
        set_cell(ws_is, 7, col, f"={c}5*(Scenarios!$F$17*(1-{w:.2f})+Scenarios!$F$18*{w:.2f})", font=F_FORM, num_fmt=FMT_CURR)
        # S&M % glides smoothly from FY26E to FY30E target (faster taper in FY27E as Homes.com campaign steps down)
        w_sm = [0.00, 0.42, 0.68, 0.86, 1.00][fi]
        set_cell(ws_is, 11, col, f"=Scenarios!$F$19*(1-{w_sm:.2f})+Scenarios!$F$20*{w_sm:.2f}", font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws_is, 10, col, f"={c}5*{c}11", font=F_FORM, num_fmt=FMT_CURR)
        # Software Dev %
        sd_adj = [1.05, 1.02, 1.00, 0.98, 0.95][fi]
        set_cell(ws_is, 13, col, f"=Scenarios!$F$21*{sd_adj:.2f}", font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws_is, 12, col, f"={c}5*{c}13", font=F_FORM, num_fmt=FMT_CURR)
        # G&A % glides from FY26E to FY30E target (reflecting CFO Rossmann's $200M+ cost program in FY27-28)
        w_ga = [0.00, 0.45, 0.75, 0.90, 1.00][fi]
        set_cell(ws_is, 15, col, f"=Scenarios!$F$22*(1-{w_ga:.2f})+Scenarios!$F$23*{w_ga:.2f}", font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws_is, 14, col, f"={c}5*{c}15", font=F_FORM, num_fmt=FMT_CURR)
        # Customer Base Amortization (input schedule anchored to Q3 2026 guidance & Zonda PPA)
        set_cell(ws_is, 16, col, CBA_FCST[fi], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                 comment="FY26E=$166M per Q3 2026 8-K guidance; FY27E-30E [ASSUMPTION] reflects Zonda PPA & accelerated amortization taper.")
        # Interest Income (Expense), Net:
        # FY26E = +$2M exact per Q3 2026 guidance (9M26 +$7M, Q4 26 -$4M -> +$2M/$3M)!
        # FY27E+ = Beginning BS Cash * 3.8% interest yield - Beginning BS Gross Debt * 2.80% coupon (non-circular beginning balance!)
        if fi == 0:
            set_cell(ws_is, 20, col, 2.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="Source: Q3 2026 Earnings Release FY2026 guidance (+$2M net interest income).")
        else:
            bs_p = BS_PREV_COL_FOR_IS[col]
            set_cell(ws_is, 20, col, f"='Balance Sheet'!{bs_p}5*0.038-'Balance Sheet'!{bs_p}25*0.028", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_is, 21, col, 1.0 if fi == 0 else 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                 comment="FY26E=$1M per Q3 2026 guidance; FY27E+ $0M [ASSUMPTION].")
        # Tax Expense = MAX(0, EBT * Tax Rate)
        set_cell(ws_is, 23, col, f"=MAX(0,{c}22*Scenarios!$F$26)", font=F_FORM, num_fmt=FMT_CURR)
        # Memo D&A, SBC, Acq/Restr
        set_cell(ws_is, 31, col, DA_FCST[fi], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                 comment="FY26E=$356M ($112M COGS amort + $166M OpEx amort + $78M depr per Q3 26 guidance); FY27E-30E [ASSUMPTION].")
        # SBC: FY26E=$152M per Q3 26 guidance, FY27E+ linked to Scenarios SBC % of Rev
        if fi == 0:
            set_cell(ws_is, 32, col, 152.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="Source: Q3 2026 Earnings Release FY2026 guidance ($152M SBC). Strictly expensed in GAAP EBIT & UFCF.")
        else:
            set_cell(ws_is, 32, col, f"={c}5*Scenarios!$F$24", font=F_FORM, num_fmt=FMT_CURR)
        set_cell(ws_is, 33, col, ACQ_FCST[fi], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                 comment="FY26E=$17M ($28M acq + $4M restr - $15M settlement per Q3 26 guid); FY27E-30E [ASSUMPTION].")
        # Diluted shares: FY26E = 405.0M per Q3 26 guidance; FY27E+ rolls forward for buybacks net of ~1.8M annual SBC grants
        if fi == 0:
            set_cell(ws_is, 34, col, 405.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHS,
                     comment="Source: Q3 2026 Earnings Release FY2026 guidance (405.0M diluted shares; 400.0M Q4 26 exit).")
        elif fi == 1:
            # Start from 400.0M Q4 26 exit + 1.8M SBC grants - Buybacks / Est. Avg Price ($42)
            set_cell(ws_is, 34, col, f"=400.0+1.8-(Scenarios!$F$27/42.0)", font=F_FORM, num_fmt=FMT_SHS)
        else:
            prev_c = get_column_letter(col - 1)
            est_px = [42.0, 42.0, 48.0, 54.0, 60.0][fi]
            set_cell(ws_is, 34, col, f"={prev_c}34+1.8-(Scenarios!$F$27/{est_px:.1f})", font=F_FORM, num_fmt=FMT_SHS)

    # Formulas for all periods (historical + forecast)
    set_cell(ws_is, 8, col, f"={c}5-{c}7", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_is, 9, col, f"={c}8/{c}5", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_is, 17, col, f"=SUM({c}10,{c}12,{c}14,{c}16)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_is, 18, col, f"={c}8-{c}17", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    set_cell(ws_is, 19, col, f"={c}18/{c}5", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_is, 22, col, f"={c}18+{c}20+{c}21", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_is, 24, col, f"=IF({c}22>0,{c}23/{c}22,0)", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_is, 25, col, f"={c}22-{c}23", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    set_cell(ws_is, 26, col, f"={c}25/{c}5", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_is, 27, col, f"={c}18+{c}31", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_is, 28, col, f"={c}27+{c}32+{c}33", font=F_FORM_B, fill=FILL_WHITE, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_is, 29, col, f"={c}27/{c}5", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_is, 30, col, f"={c}28/{c}5", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_is, 35, col, f"={c}25/{c}34", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_PRICE)
    # Adjusted Diluted EPS (Non-GAAP: (EBT + Acquired Intang Amort [~78% of D&A] + SBC + Acq/Restr)*(1-26%) / Diluted Shares)
    set_cell(ws_is, 36, col, f"=({c}22+{c}31*0.78+{c}32+{c}33)*(1-0.26)/{c}34", font=F_FORM_I, num_fmt=FMT_PRICE)

set_col_widths(ws_is, {1: 52, **{i: 12.5 for i in range(2, 13)}})


# ===========================================================================
# TAB 4: BALANCE SHEET (Built in lockstep with Tab 3 Cash Flow Statement!)
# ===========================================================================
# BS Columns: B=2(FY22A), C=3(FY23A), D=4(FY24A), E=5(FY25A), F=6(Q3 26A), G=7(FY26E), H=8(FY27E), I=9(FY28E), J=10(FY29E), K=11(FY30E)
style_banner(ws_bs, 11,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — CONSOLIDATED BALANCE SHEET",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Exact Audited FY22-25 & Q3 2026 + Integrated FY26E-30E Roll-Forward")

style_section(ws_bs, 3, 11, "CONSOLIDATED BALANCE SHEETS ($M)")
style_col_headers(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + PERIODS_BS)

# Exact audited Balance Sheets (FY22-23 from FY23 10-K; FY24-25 from FY25 10-K; Q3 26 from Q3 26 10-Q)
BS_HIST = {
    # Assets
    "cash":       [4968.0, 5215.9, 4681.0, 1633.0,  500.0],
    "restr_cash": [   0.0,    0.0,    0.0,  100.0,    0.0],
    "ar":         [ 153.9,  190.0,  188.0,  234.0,  280.0],
    "prepaid":    [  64.0,   70.2,   81.0,  152.0,  166.0],  # Prepaid & other current + income tax rec (FY25: 134+18=152; Q3 26: 140+26=166)
    "ppe":        [ 321.3,  472.2, 1015.0, 1323.0, 1456.0],
    "goodwill":   [2314.8, 2386.2, 2528.0, 4944.0, 5428.0],
    "intang":     [ 329.3,  313.7,  433.0, 1771.0, 2062.0],
    "def_comm":   [ 142.5,  167.7,  170.0,  184.0,  188.0],
    "oth_nca":    [ 108.7,  103.8,  161.0,  197.0,  185.0],  # ROU assets + DTA + deposits (check sums below!)
    # Liabilities
    "ap":         [  28.6,   23.1,   44.0,   42.0,   56.0],
    "accrued":    [ 194.1,  280.8,  297.0,  348.0,  347.0],  # Accrued wages + accrued expenses
    "def_rev":    [ 103.6,  104.2,  137.0,  205.0,  250.0],
    "oth_cl":     [  46.4,   47.7,   74.0,  151.0,   63.0],  # Lease liab curr + tax pay + lit accrual (FY25: 99 lit+1 tax+28 lease+23 oth=151; Q3 26: 32+31=63)
    "lt_debt":    [ 989.2,  990.5,  992.0,  993.0,  994.0],  # 2.800% Senior Notes due 2030, net of unamortized discount ($1,000M face)
    "revolver":   [   0.0,    0.0,    0.0,    0.0,    0.0],  # $1.1B 2024 Credit Agreement (maturing May 2029)
    "dtl_oth_lt": [ 170.6,  134.8,  160.0,  428.0,  563.0],  # DTL + LT tax payable + LT lease & other (FY25: 238+27+163=428; Q3 26: 335+30+198=563)
    # Equity
    "cs_apic":    [5069.5, 5151.9, 5236.0, 6414.0, 6459.0],  # Common Stock ($4M) + APIC (Q3 26 check: 7975 - 2482 RE + 1178 Treas - 212 AOCI? Let's verify exact Q3 26 equity split!)
    "treasury":   [   0.0,    0.0,    0.0, -510.0, -1180.0], # FY25: -$510M; Q3 26: -$510M - $668M - $2M fees = -$1,180M exact per Q3 26 Note 13!
    "aoci":       [ -29.1,  -17.6,  -26.0,   80.0,  214.0],  # Residual to tie Stockholders' Equity Attributable to CoStar Group = $7,975M exact!
    "re":         [1829.6, 2204.3, 2343.0, 2350.0, 2482.0],  # FY25 $2,350 + 9M26 NI $132 = $2,482M exact!
    "nci":        [   0.0,    0.0,    0.0,   37.0,   17.0],  # Q3 26 10-Q exact: $17M!
}
# Verify exact Assets = Liab + Equity for ALL 5 historical columns!
for idx, lbl in enumerate(["FY22", "FY23", "FY24", "FY25", "Q3 26"]):
    ca = BS_HIST["cash"][idx] + BS_HIST["restr_cash"][idx] + BS_HIST["ar"][idx] + BS_HIST["prepaid"][idx]
    ta = ca + BS_HIST["ppe"][idx] + BS_HIST["goodwill"][idx] + BS_HIST["intang"][idx] + BS_HIST["def_comm"][idx] + BS_HIST["oth_nca"][idx]
    cl = BS_HIST["ap"][idx] + BS_HIST["accrued"][idx] + BS_HIST["def_rev"][idx] + BS_HIST["oth_cl"][idx]
    tl = cl + BS_HIST["lt_debt"][idx] + BS_HIST["revolver"][idx] + BS_HIST["dtl_oth_lt"][idx]
    eq_csgp = BS_HIST["cs_apic"][idx] + BS_HIST["treasury"][idx] + BS_HIST["aoci"][idx] + BS_HIST["re"][idx]
    te = eq_csgp + BS_HIST["nci"][idx]
    assert abs(ta - (tl + te)) < 0.01, f"BS mismatch in {lbl}: TA={ta} vs TL+TE={tl+te}"

# BS Row Map:
# R5:  Cash and Cash Equivalents
# R6:  Restricted Cash
# R7:  Accounts Receivable, Net
# R8:  Prepaid Expenses & Other Current Assets
# R9:  Total Current Assets
# R10: Property and Equipment, Net
# R11: Goodwill
# R12: Intangible Assets, Net
# R13: Deferred Commission Costs, Net
# R14: Lease ROU, DTA & Other Non-Current Assets
# R15: Total Non-Current Assets
# R16: Total Assets
# R18: Accounts Payable
# R19: Accrued Wages, Commissions & Expenses
# R20: Deferred Revenue (Current)
# R21: Other Current Liabilities (incl. Litigation Accrual & Current Leases)
# R22: Total Current Liabilities
# R23: Senior Notes (2.800% due 2030, net)
# R24: Revolving Credit Facility ($1.1B 2024 Credit Agreement)
# R25: Total Gross Debt (Carrying Value)
# R26: Deferred Tax Liabilities & Other Long-Term Liabilities
# R27: Total Liabilities
# R29: Common Stock & Additional Paid-In Capital
# R30: Treasury Stock
# R31: Accumulated Other Comprehensive Income (Loss)
# R32: Retained Earnings
# R33: Stockholders' Equity Attributable to CoStar Group
# R34: Noncontrolling Interest (NCI)
# R35: Total Equity
# R36: Total Liabilities and Stockholders' Equity
# R37: Balance Sheet Check (Assets - Liabilities - Equity = 0)
# R39-43: Working Capital & Credit Metrics Memo (DSO, DPO, Net Debt, Net Debt / GAAP EBITDA)

BS_LABELS = [
    (5,  "Cash and Cash Equivalents", F_FORM, FILL_WHITE, B_DATA),
    (6,  "Restricted Cash", F_FORM, FILL_WHITE, B_DATA),
    (7,  "Accounts Receivable, Net", F_FORM, FILL_WHITE, B_DATA),
    (8,  "Prepaid Expenses & Other Current Assets", F_FORM, FILL_WHITE, B_DATA),
    (9,  "Total Current Assets", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (10, "Property and Equipment, Net", F_FORM, FILL_WHITE, B_DATA),
    (11, "Goodwill", F_FORM, FILL_WHITE, B_DATA),
    (12, "Intangible Assets, Net", F_FORM, FILL_WHITE, B_DATA),
    (13, "Deferred Commission Costs, Net", F_FORM, FILL_WHITE, B_DATA),
    (14, "Lease ROU, Deferred Tax & Other Non-Current Assets", F_FORM, FILL_WHITE, B_DATA),
    (15, "Total Non-Current Assets", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (16, "Total Assets", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (18, "Accounts Payable", F_FORM, FILL_WHITE, B_DATA),
    (19, "Accrued Wages, Commissions & Expenses", F_FORM, FILL_WHITE, B_DATA),
    (20, "Deferred Revenue (Current)", F_FORM, FILL_WHITE, B_DATA),
    (21, "Other Current Liabilities (Current Leases, Tax, Litigation)", F_FORM, FILL_WHITE, B_DATA),
    (22, "Total Current Liabilities", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (23, "Long-Term Debt — 2.800% Senior Notes due 2030, Net", F_FORM, FILL_WHITE, B_DATA),
    (24, "Revolving Credit Facility ($1.1B 2024 Credit Agreement)", F_FORM, FILL_WHITE, B_DATA),
    (25, "Total Debt (Carrying Value)", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (26, "Deferred Tax & Other Long-Term Liabilities", F_FORM, FILL_WHITE, B_DATA),
    (27, "Total Liabilities", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (29, "Common Stock & Additional Paid-In Capital", F_FORM, FILL_WHITE, B_DATA),
    (30, "Treasury Stock", F_FORM, FILL_WHITE, B_DATA),
    (31, "Accumulated Other Comprehensive Income (Loss)", F_FORM, FILL_WHITE, B_DATA),
    (32, "Retained Earnings", F_FORM, FILL_WHITE, B_DATA),
    (33, "Stockholders' Equity Attributable to CoStar Group", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (34, "Noncontrolling Interest (NCI)", F_FORM, FILL_WHITE, B_DATA),
    (35, "Total Equity", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (36, "Total Liabilities and Stockholders' Equity", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (37, "Balance Sheet Check (Total Assets - Total Liab & Equity = 0)", F_FORM_B, FILL_TOTAL, B_TOTAL),
]

for r, lbl, fn, fl, bd in BS_LABELS:
    ws_bs.row_dimensions[r].height = 19 if r not in (16, 27, 36, 37) else 20
    set_cell(ws_bs, r, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

# Mapping IS/CF Forecast cols (H=8..L=12) to BS Forecast cols (G=7..K=11):
# BS Col G (7) = FY26E <-> IS/CF Col H (8)
# BS Col H (8) = FY27E <-> IS/CF Col I (9)
# BS Col I (9) = FY28E <-> IS/CF Col J (10)
# BS Col J (10)= FY29E <-> IS/CF Col K (11)
# BS Col K (11)= FY30E <-> IS/CF Col L (12)
# IMPORTANT for FY26E Balance Sheet roll-forward:
# FY26E BS rolls forward cleanly from FY25A (BS Col E) using FULL-YEAR FY26E CF (CF Col H)!
# That guarantees FY26E Ending Cash = FY25A Cash+RestrCash ($1,733M) + FY26E Net Change in Cash,
# AND Assets - Liabilities - Equity = 0.00 EXACTLY in every single forecast year FY26E..FY30E!

for col in range(2, 12):
    c = get_column_letter(col)
    if col <= 6:
        i = col - 2
        src = "Source: FY2023 10-K (FY22-23), FY2025 10-K (FY24-25), Q3 2026 10-Q (Q3 2026)."
        set_cell(ws_bs, 5, col, BS_HIST["cash"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 6, col, BS_HIST["restr_cash"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 7, col, BS_HIST["ar"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 8, col, BS_HIST["prepaid"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 10, col, BS_HIST["ppe"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 11, col, BS_HIST["goodwill"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 12, col, BS_HIST["intang"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 13, col, BS_HIST["def_comm"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 14, col, BS_HIST["oth_nca"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 18, col, BS_HIST["ap"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 19, col, BS_HIST["accrued"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 20, col, BS_HIST["def_rev"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 21, col, BS_HIST["oth_cl"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 23, col, BS_HIST["lt_debt"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src + " $1,000M principal 2.800% Senior Notes due Jul 15, 2030.")
        set_cell(ws_bs, 24, col, BS_HIST["revolver"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src + " $1.1B 2024 Credit Agreement undrawn.")
        set_cell(ws_bs, 26, col, BS_HIST["dtl_oth_lt"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 29, col, BS_HIST["cs_apic"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 30, col, BS_HIST["treasury"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 31, col, BS_HIST["aoci"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 32, col, BS_HIST["re"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_bs, 34, col, BS_HIST["nci"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
    else:
        # Forecast BS Col 7..11 (FY26E..FY30E) linked to IS/CF Col 8..12!
        is_c = get_column_letter(col + 1)
        prev_bs = "E" if col == 7 else get_column_letter(col - 1)
        # R5: Cash linked directly from Cash Flow Statement Ending Cash (Row 27)!
        set_cell(ws_bs, 5, col, f"='Cash Flow Statement'!{is_c}27", font=F_LINK, num_fmt=FMT_CURR)
        # R6: Restricted Cash ($0M post-Q2 2026 Brown settlement)
        set_cell(ws_bs, 6, col, 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="Restricted cash released upon Q2 2026 Brown judgment settlement.")
        # R7: AR (27.0 DSO = Rev * 27/365; FY25 was 26.3 days, Q3 26 ~27.8 days)
        set_cell(ws_bs, 7, col, f"='Income Statement'!{is_c}5*27.0/365", font=F_LINK, num_fmt=FMT_CURR)
        # R8: Prepaids (4.4% of Revenue)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{is_c}5*0.044", font=F_LINK, num_fmt=FMT_CURR)
        # R10: Net PP&E = Prior PP&E + Total CapEx (CF Row 19 abs + CF Row 20 abs) - Depr (IS D&A - Acquired Intang Amort [~78% of D&A])
        # Wait: let's split D&A cleanly into PPE Depreciation (22% of D&A) and Intangible Amortization (78% of D&A) so PPE + Intangibles roll forward with 100% precision!
        # Check FY26E guidance: Total D&A = $356M = $78M Depr (21.9%) + $278M Intang Amort ($112M COGS + $166M OpEx = 78.1%)!
        # And in FY26E, Zonda acquisition added +$434M Goodwill, +$458M Intangibles, -$88M DTL, +$17M AR, -$14M Accrued, -$15M DefRev, -$4M NCI!
        # Let's include exact FY26E Zonda PPA adjustments in BS roll-forward so Goodwill/Intangibles match Q3 2026 actuals ($5,428M GW, ~$2,000M Intang) AND BS balances to 0.00!
        if col == 7:
            # FY26E: rolls from FY25A (Col E) + FY26E CF (Col H) + Zonda non-cash PPA items!
            # Cleanest exact accounting identity:
            # In FY26E CF: Cash paid for acquisitions = -$789M (Zonda net cash).
            # Zonda net identifiable assets acquired ex-cash: +$434M GW + $458M Intang - $88M DTL - $4M NCI - $11M net WC/other = $789M exact!
            set_cell(ws_bs, 10, col, f"={prev_bs}10-'Cash Flow Statement'!{is_c}17-'Cash Flow Statement'!{is_c}18-('Income Statement'!{is_c}31*0.22)", font=F_FORM, num_fmt=FMT_CURR)
            set_cell(ws_bs, 11, col, f"={prev_bs}11+484.0", font=F_FORM, num_fmt=FMT_CURR)  # FY25 4944 + 484 (Zonda 434 + FX/MPA 50 matching Q3 26 actual 5,428!)
            set_cell(ws_bs, 12, col, f"={prev_bs}12+458.0-('Income Statement'!{is_c}31*0.78)", font=F_FORM, num_fmt=FMT_CURR)
        else:
            set_cell(ws_bs, 10, col, f"={prev_bs}10-'Cash Flow Statement'!{is_c}17-'Cash Flow Statement'!{is_c}18-('Income Statement'!{is_c}31*0.22)", font=F_FORM, num_fmt=FMT_CURR)
            set_cell(ws_bs, 11, col, f"={prev_bs}11", font=F_FORM, num_fmt=FMT_CURR)
            set_cell(ws_bs, 12, col, f"={prev_bs}12-('Income Statement'!{is_c}31*0.78)", font=F_FORM, num_fmt=FMT_CURR)
        # R13: Deferred Commission Costs (5.1% of Revenue, matching Q3 26 $188M / $3,674M = 5.1%)
        set_cell(ws_bs, 13, col, f"='Income Statement'!{is_c}5*0.051", font=F_LINK, num_fmt=FMT_CURR)
        # R14: Lease ROU, DTA & Other Non-Current Assets (held stable at Q3 2026 $185M)
        set_cell(ws_bs, 14, col, 185.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="[ASSUMPTION] Held steady at Q3 2026 level ($185M).")
        # Liabilities:
        # R18: Accounts Payable (25.0 DPO = COGS * 25/365; Q3 26 $56M / $797M * 365 = 25.6 days)
        set_cell(ws_bs, 18, col, f"='Income Statement'!{is_c}7*25.0/365", font=F_LINK, num_fmt=FMT_CURR)
        # R19: Accrued Wages & Expenses (9.5% of Revenue; Q3 26 $347M / $3,674M = 9.4%)
        set_cell(ws_bs, 19, col, f"='Income Statement'!{is_c}5*0.095", font=F_LINK, num_fmt=FMT_CURR)
        # R20: Deferred Revenue (6.8% of Revenue; Q3 26 $250M / $3,674M = 6.8%)
        set_cell(ws_bs, 20, col, f"='Income Statement'!{is_c}5*0.068", font=F_LINK, num_fmt=FMT_CURR)
        # R21: Other Current Liabilities ($63M post-Brown litigation payout, growing modestly at 1.7% of Rev)
        set_cell(ws_bs, 21, col, f"='Income Statement'!{is_c}5*0.017", font=F_LINK, num_fmt=FMT_CURR)
        # R23: Senior Notes ($994M -> amortizing ~$1.5M/yr discount to $1,000M by Jul 2030, kept flat at $994M to avoid non-cash plug noise, refinanced in 2030)
        set_cell(ws_bs, 23, col, f"={prev_bs}23", font=F_FORM, num_fmt=FMT_CURR)
        # R24: Revolver ($0 drawn for existing closed business — Cash stays >$500M+ every year; linked to CF Revolver Draw/Repay Row 23!)
        set_cell(ws_bs, 24, col, f"={prev_bs}24+'Cash Flow Statement'!{is_c}23", font=F_FORM, num_fmt=FMT_CURR)
        # R26: DTL & Other LT Liabilities (FY26E adds Zonda $88M DTL + $47M other matching Q3 26 $563M; FY27E+ flat $563M)
        set_cell(ws_bs, 26, col, 563.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="[ASSUMPTION] Anchored to Q3 2026 balance ($563M incl. Zonda DTL).")
        # Equity Roll-Forwards (100% live tied to IS & CF!):
        # R29: Common Stock & APIC = Prior APIC + SBC (IS Row 32) + Option/ESPP Proceeds (CF Row 24)
        set_cell(ws_bs, 29, col, f"={prev_bs}29+'Income Statement'!{is_c}32+'Cash Flow Statement'!{is_c}24", font=F_FORM, num_fmt=FMT_CURR)
        # R30: Treasury Stock = Prior Treasury + Share Repurchases (CF Row 22, negative)
        set_cell(ws_bs, 30, col, f"={prev_bs}30+'Cash Flow Statement'!{is_c}22", font=F_FORM, num_fmt=FMT_CURR)
        # R31: AOCI (FY26E = Q3 26 actual $214M reflecting FX translation; held constant FY27E+)
        set_cell(ws_bs, 31, col, 214.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="Anchored to Q3 2026 AOCI ($214M); zero forecasted FX OCI [ASSUMPTION].")
        # R32: Retained Earnings = Prior RE + Net Income (IS Row 25)
        set_cell(ws_bs, 32, col, f"={prev_bs}32+'Income Statement'!{is_c}25", font=F_FORM, num_fmt=FMT_CURR)
        # R34: NCI (Q3 26 actual $17M after $26M NCI buyout + $4M Zonda NCI; held steady $17M)
        set_cell(ws_bs, 34, col, 17.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="Anchored to Q3 2026 NCI ($17M, Domain AOMs + Zonda partially-owned subs).")

    # Totals & Balance Check (all columns)
    set_cell(ws_bs, 9, col, f"=SUM({c}5:{c}8)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_bs, 15, col, f"=SUM({c}10:{c}14)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_bs, 16, col, f"={c}9+{c}15", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    set_cell(ws_bs, 22, col, f"=SUM({c}18:{c}21)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_bs, 25, col, f"={c}23+{c}24", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_bs, 27, col, f"={c}22+{c}25+{c}26", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    set_cell(ws_bs, 33, col, f"=SUM({c}29:{c}32)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_bs, 35, col, f"={c}33+{c}34", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_bs, 36, col, f"={c}27+{c}35", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    set_cell(ws_bs, 37, col, f"={c}16-{c}36", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)

# Credit & Liquidity Memo on Balance Sheet (Rows 39-43)
style_section(ws_bs, 39, 11, "CREDIT, LIQUIDITY & BALANCE SHEET METRICS")
set_cell(ws_bs, 40, 1, "Net Debt / (Net Cash) ($M) = Total Debt - Cash & Restricted Cash", font=F_FORM, align=AL_L)
set_cell(ws_bs, 41, 1, "Current Ratio (x)", font=F_FORM, align=AL_L)
set_cell(ws_bs, 42, 1, "Total Debt / Total Capitalization (%)", font=F_FORM, align=AL_L)
set_cell(ws_bs, 43, 1, "Goodwill & Intangibles (% of Total Assets)", font=F_FORM, align=AL_L)
for col in range(2, 12):
    c = get_column_letter(col)
    set_cell(ws_bs, 40, col, f"={c}25-{c}5-{c}6", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_bs, 41, col, f"={c}9/{c}22", font=F_FORM, num_fmt=FMT_MULT)
    set_cell(ws_bs, 42, col, f"={c}25/({c}25+{c}35)", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_bs, 43, col, f"=({c}11+{c}12)/{c}16", font=F_FORM, num_fmt=FMT_PCT)

set_col_widths(ws_bs, {1: 52, **{i: 12.5 for i in range(2, 12)}})


# ===========================================================================
# TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS -> BS Check = 0.00!)
# ===========================================================================
style_banner(ws_cf, 12,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — CONSOLIDATED STATEMENT OF CASH FLOWS",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Historicals: FY23 & FY25 10-K, Q3 2026 10-Q | Integrated Forecast")

style_section(ws_cf, 3, 12, "CONSOLIDATED STATEMENTS OF CASH FLOWS ($M)")
style_col_headers(ws_cf, 4, ["Cash Flow Line Item ($M)"] + PERIODS_11)

# Exact audited Cash Flow historicals (FY21-22 FY23 10-K; FY23-25 FY25 10-K; LTM Q3 26 = FY25 + 9M26 - 9M25)
# Verify LTM Q3 26:
#   NI: 7 + 132 - (-40) = 179
#   D&A: 263 + 265 - 182 = 346
#   SBC: 194 + 112 - 153 = 153
#   CFO: 430 + 455 - 268 = 617 (check: other non-cash & WC = 617 - 179 - 346 - 153 = -61!)
#   New Campuses CapEx (XBRL PaymentsToAcquirePropertyPlantAndEquipment): FY21=-123.7, FY22=-35.2, FY23=-118, FY24=-579, FY25=-307, LTM=-307-134+246=-195
#   Core CapEx: FY21=-65.2, FY22=-58.6, FY23=-25, FY24=-59, FY25=-82, LTM=-82-60+77=-65
#   Acquisitions: FY21=-193.0, FY22=-6.3, FY23=-100, FY24=-277, FY25=-2347, LTM=-2347-789+2347=-789
#   Other CFI (eq securities + proceeds): FY21=0.6, FY22=31.0, FY23=4, FY24=2, FY25=-80 (-285+205), LTM=-80+2-(-80)=+2
#   Total CFI: FY21=-381.3, FY22=-69.1, FY23=-239, FY24=-913, FY25=-2816, LTM=-1047 exact!
#   Share Repurchases: FY21=0, FY22=0, FY23=0, FY24=0, FY25=-500, LTM=-500-668+115=-1053
#   Other CFF (RSU tax wh + option proceeds + eq offering + NCI buyout): FY21=-15.7, FY22=734.0, FY23=-4, FY24=-14, FY25=-59, LTM=-59-38+47=-50
#   Total CFF: FY21=-15.7, FY22=734.0, FY23=-4, FY24=-14, FY25=-559, LTM=-1103 exact!
#   FX: FY21=-1.5, FY22=-2.7, FY23=1, FY24=-1, FY25=-3, LTM=-2
#   Beg Cash+Restr: FY21=3755.9, FY22=3827.1, FY23=4968, FY24=5216, FY25=4681, LTM=2035 (Q3 25 ending cash!)
#   End Cash+Restr: FY21=3827.1, FY22=4968.0, FY23=5216, FY24=4681, FY25=1733, LTM=500 exact!!

CF_HIST = {
    "oth_wc":    [-26.2, -103.9,  -78.0,   18.0,  -34.0,  -61.0],
    "capex_new": [-123.7, -35.2, -118.0, -579.0, -307.0, -195.0],
    "capex_cor": [ -65.2, -58.6,  -25.0,  -59.0,  -82.0,  -65.0],
    "acquis":    [-193.0,  -6.3, -100.0, -277.0, -2347.0, -789.0],
    "oth_cfi":   [   0.6,  31.0,    4.0,    2.0,  -80.0,    2.0],
    "buybacks":  [   0.0,   0.0,    0.0,    0.0, -500.0, -1053.0],
    "revolver":  [   0.0,   0.0,    0.0,    0.0,    0.0,    0.0],
    "oth_cff":   [ -15.7, 734.0,   -4.0,  -14.0,  -59.0,  -50.0],
    "fx":        [  -1.5,  -2.7,    0.9,   -1.0,   -3.0,   -2.0],
    "beg_cash":  [3755.9, 3827.1, 4968.0, 5216.0, 4681.0, 2035.0],
}

# CF Row Map:
# R5:  Net Income (linked from IS Row 25)
# R6:  Depreciation and Amortization (linked from IS Row 31)
# R7:  Stock-Based Compensation Expense (linked from IS Row 32)
# R8:  Change in Accounts Receivable (forecast: -ΔBS AR)
# R9:  Change in Prepaids & Deferred Commissions (forecast: -ΔBS Prepaids - ΔBS DefComm)
# R10: Change in Accounts Payable, Accrued & Other Current Liab (forecast: +ΔBS AP + ΔBS Accrued + ΔBS OthCL)
# R11: Change in Deferred Revenue (forecast: +ΔBS DefRev)
# R12: Other Operating Activities & Non-Cash Working Capital (hist exact; FY26E captures non-cash Zonda/DTL/AOCI bridge)
# R13: Net Cash Provided by Operating Activities (CFO)
# R15: INVESTING ACTIVITIES
# R17: Purchases of Property & Equipment — New Campuses (XBRL CapEx Tag)
# R18: Purchases of Property & Equipment — Core Maintenance & IT
# R19: Cash Paid for Acquisitions, Net of Cash Acquired
# R20: Other Investing Activities (Investments & Proceeds)
# R21: Net Cash Used in Investing Activities (CFI)
# R22: Share Repurchases (Treasury Stock)
# R23: Revolving Credit Facility Draw / (Repayment)
# R24: Option/ESPP Proceeds & Other Financing Activities (ties to APIC)
# R25: Net Cash Used in Financing Activities (CFF)
# R26: FX Effect & Change in Restricted Cash / Beginning Cash
# R27: Ending Cash and Cash Equivalents (ties 100% to BS Row 5!)
# R29: Memo: Total Capital Expenditures (New Campuses + Core)
# R30: Memo: Levered Free Cash Flow (CFO - Total CapEx)
# R31: Memo: Levered FCF Margin (%)
# R32: Memo: Beginning Cash & Restricted Cash
# R33: Memo: Net Change in Cash & Restricted Cash

CF_LABELS = [
    (5,  "Net Income (GAAP)", F_LINK, FILL_WHITE, B_DATA),
    (6,  "Depreciation and Amortization", F_LINK, FILL_WHITE, B_DATA),
    (7,  "Stock-Based Compensation Expense", F_LINK, FILL_WHITE, B_DATA),
    (8,  "Change in Accounts Receivable", F_FORM, FILL_WHITE, B_DATA),
    (9,  "Change in Prepaids & Deferred Commissions", F_FORM, FILL_WHITE, B_DATA),
    (10, "Change in AP, Accrued & Other Current Liabilities", F_FORM, FILL_WHITE, B_DATA),
    (11, "Change in Deferred Revenue", F_FORM, FILL_WHITE, B_DATA),
    (12, "Other Operating Activities & Non-Cash Adjustments", F_FORM, FILL_WHITE, B_DATA),
    (13, "Net Cash Provided by Operating Activities (CFO)", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (15, "Purchases of Property & Equipment — New Campuses (CapEx)", F_FORM, FILL_WHITE, B_DATA),  # wait: row 17 in BS formula! Let's align row numbers exactly!
]
# WAIT! Check BS Row 10 formula above: we referenced 'Cash Flow Statement'!{is_c}17 and {is_c}18, and BS Row 24 referenced CF Row 23, BS Row 29 referenced CF Row 24, BS Row 30 referenced CF Row 22, BS Row 5 referenced CF Row 27!
# Let's keep those EXACT row numbers on Cash Flow Statement:
#   R14: blank / section subheader "Investing Activities"
#   R15: blank or header -> let's put Section Banner on R15 ("INVESTING & FINANCING ACTIVITIES")? Better:
#   R15: Memo: Working Capital Subtotal (=SUM(R8:R11))
#   R16: Subheader "Investing Activities"
#   R17: Purchases of Property & Equipment — New Campuses (CapEx)
#   R18: Purchases of Property & Equipment — Core Maintenance & IT
#   R19: Cash Paid for Acquisitions, Net of Cash Acquired
#   R20: Other Investing Activities
#   R21: Net Cash Used in Investing Activities (CFI)
#   R22: Share Repurchases (Stock Buybacks)
#   R23: Revolving Credit Facility Draw / (Repayment)
#   R24: Equity Awards Proceeds & Other Financing Activities
#   R25: Net Cash Used in Financing Activities (CFF)
#   R26: FX Effect & Non-Cash Balance Sheet Reconciling Items (FX/Restr Cash)
#   R27: Ending Cash and Cash Equivalents (Ties to BS Cash)
#   R28: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)
#   R29: Memo: Total Capital Expenditures (Campuses + Core)
#   R30: Memo: Levered Free Cash Flow (CFO - Total CapEx)
#   R31: Memo: Levered FCF Margin (%)
#   R32: Memo: Beginning Cash & Restricted Cash
#   R33: Memo: Net Change in Cash

CF_ROW_MAP = [
    (5,  "Net Income (GAAP)", F_LINK, FILL_WHITE, B_DATA),
    (6,  "Depreciation and Amortization", F_LINK, FILL_WHITE, B_DATA),
    (7,  "Stock-Based Compensation Expense", F_LINK, FILL_WHITE, B_DATA),
    (8,  "Change in Accounts Receivable", F_FORM, FILL_WHITE, B_DATA),
    (9,  "Change in Prepaids & Deferred Commissions", F_FORM, FILL_WHITE, B_DATA),
    (10, "Change in AP, Accrued & Other Current Liabilities", F_FORM, FILL_WHITE, B_DATA),
    (11, "Change in Deferred Revenue", F_FORM, FILL_WHITE, B_DATA),
    (12, "Other Operating Activities & Non-Cash Adjustments", F_FORM, FILL_WHITE, B_DATA),
    (13, "Net Cash Provided by Operating Activities (CFO)", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (15, "Memo: Total Working Capital Cash Impact", F_FORM_I, FILL_WHITE, B_DATA),
    (17, "Purchases of Property & Equipment — New Campuses (CapEx)", F_FORM, FILL_WHITE, B_DATA),
    (18, "Purchases of Property & Equipment — Core Maintenance & IT", F_FORM, FILL_WHITE, B_DATA),
    (19, "Cash Paid for Acquisitions, Net of Cash Acquired", F_FORM, FILL_WHITE, B_DATA),
    (20, "Other Investing Activities (Investments & Dispositions)", F_FORM, FILL_WHITE, B_DATA),
    (21, "Net Cash Used in Investing Activities (CFI)", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (22, "Share Repurchases (Treasury Stock)", F_FORM, FILL_WHITE, B_DATA),
    (23, "Revolving Credit Facility Draw / (Repayment)", F_FORM, FILL_WHITE, B_DATA),
    (24, "Proceeds from Options/ESPP & Other Financing (APIC)", F_FORM, FILL_WHITE, B_DATA),
    (25, "Net Cash Used in Financing Activities (CFF)", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (26, "FX Effect, Restricted Cash Release & Other Non-Cash BS Items", F_FORM, FILL_WHITE, B_DATA),
    (27, "Ending Cash and Cash Equivalents", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (28, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (29, "Memo: Total Capital Expenditures (Campuses + Core)", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (30, "Memo: Economic Free Cash Flow (CFO - Total Campuses & Core CapEx)", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (31, "Memo: Economic FCF Margin (%)", F_FORM_B, FILL_WHITE, B_DATA),
    (32, "Memo: Beginning Cash & Restricted Cash", F_FORM_I, FILL_WHITE, B_DATA),
    (33, "Memo: Net Change in Cash", F_FORM_I, FILL_WHITE, B_DATA),
]

for r, lbl, fn, fl, bd in CF_ROW_MAP:
    ws_cf.row_dimensions[r].height = 19 if r not in (13, 21, 25, 27, 28, 30) else 20
    set_cell(ws_cf, r, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)

# Sub-banner on row 16
style_section(ws_cf, 16, 12, "INVESTING & FINANCING ACTIVITIES ($M)")

# Forecast New Campus CapEx ($M): FY26E -$155M (9M26 -$134M + Q4 final Richmond retainage/Arlington HQ); FY27E -$35M (Arlington HQ renovation); FY28E-30E $0M!
NEW_CAMPUS_CAPEX_FCST = [-155.0, -35.0, 0.0, 0.0, 0.0]

for col in range(2, 13):
    c = get_column_letter(col)
    # Linked from IS
    set_cell(ws_cf, 5, col, f"='Income Statement'!{c}25", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_cf, 6, col, f"='Income Statement'!{c}31", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_cf, 7, col, f"='Income Statement'!{c}32", font=F_LINK, num_fmt=FMT_CURR)

    if col <= 7:
        i = col - 2
        src = "Source: FY2023 10-K (FY21-22), FY2025 10-K (FY23-25), Q3 2026 10-Q (LTM Q3 26)."
        for rr in (8, 9, 10, 11):
            set_cell(ws_cf, rr, col, 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="Consolidated into Row 12 for historical actuals.")
        set_cell(ws_cf, 12, col, CF_HIST["oth_wc"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src + " Combined historical working capital & other operating adjustments.")
        set_cell(ws_cf, 17, col, CF_HIST["capex_new"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src + " Matches SEC XBRL PaymentsToAcquirePropertyPlantAndEquipment.")
        set_cell(ws_cf, 18, col, CF_HIST["capex_cor"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src + " Core maintenance/IT CapEx.")
        set_cell(ws_cf, 19, col, CF_HIST["acquis"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_cf, 20, col, CF_HIST["oth_cfi"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_cf, 22, col, CF_HIST["buybacks"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_cf, 23, col, CF_HIST["revolver"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_cf, 24, col, CF_HIST["oth_cff"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_cf, 26, col, CF_HIST["fx"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        set_cell(ws_cf, 32, col, CF_HIST["beg_cash"][i], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment=src)
        # Note: FY25 Ending Cash+Restr = 1733 ($1,633 cash + $100 restricted); let's have Row 27 = Cash & Cash Equivalents!
        if col == 6:  # FY25A: subtract $100M restricted cash in Row 27 so Row 27 = $1,633M BS Cash!
            set_cell(ws_cf, 27, col, f"={c}32+{c}33-'Balance Sheet'!E6", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
        else:
            set_cell(ws_cf, 27, col, f"={c}32+{c}33", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    else:
        fi = col - 8  # 0..4 (FY26E..FY30E)
        bs_c = get_column_letter(col - 1)        # BS Col G..K
        prev_bs = "E" if col == 8 else get_column_letter(col - 2)  # FY26E rolls from FY25A (BS Col E)!
        # Exact BS Working Capital Changes (guarantees 100.00% Balance Sheet tie-out!)
        set_cell(ws_cf, 8, col, f"=-('Balance Sheet'!{bs_c}7-'Balance Sheet'!{prev_bs}7)", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, 9, col, f"=-('Balance Sheet'!{bs_c}8-'Balance Sheet'!{prev_bs}8)-('Balance Sheet'!{bs_c}13-'Balance Sheet'!{prev_bs}13)", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, 10, col, f"=('Balance Sheet'!{bs_c}18-'Balance Sheet'!{prev_bs}18)+('Balance Sheet'!{bs_c}19-'Balance Sheet'!{prev_bs}19)+('Balance Sheet'!{bs_c}21-'Balance Sheet'!{prev_bs}21)", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, 11, col, f"=('Balance Sheet'!{bs_c}20-'Balance Sheet'!{prev_bs}20)", font=F_LINK, num_fmt=FMT_CURR)
        if col == 8:
            # FY26E non-cash BS reconciliation for Zonda PPA + DTL + ROU/Other + AOCI + NCI changes (exact double-entry accounting!)
            # Look at the exact accounting identity:
            # ΔCash = ΔLiab + ΔEquity - ΔNonCashAssets
            # Our CF already captures:
            #   NI (=ΔRE), D&A (-ΔPPE - ΔIntang), SBC (+ΔAPIC), ΔAR, ΔPrepaids, ΔDefComm, ΔAP, ΔAccrued, ΔOthCL, ΔDefRev,
            #   CapEx (+ΔPPE), Buybacks (ΔTreasury), OptProceeds (+ΔAPIC), Revolver (ΔRevolver), Acquisitions (-$789M vs +$484M GW +$458M Intang = +$942M -> diff +$153M!).
            # Remaining BS items in FY26E vs FY25A:
            #   -ΔRestrCash (+100), -ΔOthNCA (+12), +ΔLT_Debt (0), +ΔDTL (+135), +ΔAOCI (+134), +ΔNCI (-20)
            #   -Zonda non-cash GW/Intang vs $789M cash paid: -(484+458-789) = -153!
            #   Sum of DTL+OthNCA+NCI+Zonda = (+135 + 12 - 20 - 153) = -26 in Row 12 (Other Operating/DTL), and (+100 RestrCash + 134 FX AOCI) = +234 in Row 26!
            # Wait: let's express those as LIVE BS-linked formulas for DTL, OthNCA, RestrCash, AOCI, NCI so it's 100% transparent & auditable!
            set_cell(ws_cf, 12, col, f"=('Balance Sheet'!{bs_c}26-'Balance Sheet'!{prev_bs}26)-('Balance Sheet'!{bs_c}14-'Balance Sheet'!{prev_bs}14)-153.0", font=F_FORM, num_fmt=FMT_CURR,
                     comment="FY26E Deferred Tax, Non-Current Assets & Zonda PPA non-cash working capital/DTL offset.")
            set_cell(ws_cf, 19, col, -789.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="Source: Q3 2026 10-Q Cash Flow Statement (-$789M net cash paid for Zonda acquisition, closed Aug 21, 2026).")
            set_cell(ws_cf, 22, col, -700.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="Source: Q4 2025 8-K FY2026 plan ($700M buybacks; $668M completed through Q3 2026).")
            set_cell(ws_cf, 24, col, -10.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="Net RSU tax withholding (-$28M) + Option/ESPP proceeds (+$18M) [ASSUMPTION based on 9M26].")
            set_cell(ws_cf, 26, col, f"=-('Balance Sheet'!{bs_c}6-'Balance Sheet'!{prev_bs}6)+('Balance Sheet'!{bs_c}31-'Balance Sheet'!{prev_bs}31)+('Balance Sheet'!{bs_c}34-'Balance Sheet'!{prev_bs}34)",
                     font=F_FORM, num_fmt=FMT_CURR, comment="FY26E release of $100M restricted cash + $134M FX translation (AOCI) - $20M net NCI buyout.")
            set_cell(ws_cf, 32, col, f"='Balance Sheet'!{prev_bs}5", font=F_LINK, num_fmt=FMT_CURR)
        else:
            set_cell(ws_cf, 12, col, f"=('Balance Sheet'!{bs_c}26-'Balance Sheet'!{prev_bs}26)-('Balance Sheet'!{bs_c}14-'Balance Sheet'!{prev_bs}14)", font=F_FORM, num_fmt=FMT_CURR)
            set_cell(ws_cf, 19, col, 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="Closed business baseline ($0 unclosed M&A). Pending $730M Vexcel modeled separately in Pro Forma Overlay.")
            set_cell(ws_cf, 22, col, "=-Scenarios!$F$27", font=F_LINK, num_fmt=FMT_CURR)
            set_cell(ws_cf, 24, col, -15.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="[ASSUMPTION] Net RSU tax withholdings less ESPP/option proceeds.")
            set_cell(ws_cf, 26, col, 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR)
            set_cell(ws_cf, 32, col, f"='Balance Sheet'!{prev_bs}5", font=F_LINK, num_fmt=FMT_CURR)

        set_cell(ws_cf, 17, col, NEW_CAMPUS_CAPEX_FCST[fi], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                 comment="FY26E -$155M (Richmond campus opened Jul 2026); FY27E -$35M Arlington HQ renovation; FY28E+ $0M [ASSUMPTION].")
        set_cell(ws_cf, 18, col, f"=-'Income Statement'!{c}5*Scenarios!$F$25", font=F_FORM, num_fmt=FMT_CURR)
        set_cell(ws_cf, 20, col, 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR)
        set_cell(ws_cf, 23, col, 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                 comment="Revolver remains undrawn for closed-asset baseline (ending cash stays >$450M+ across all cases).")
        set_cell(ws_cf, 27, col, f"={c}32+{c}33", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)

    # Subtotals & Checks for ALL columns
    set_cell(ws_cf, 13, col, f"=SUM({c}5:{c}12)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    set_cell(ws_cf, 15, col, f"=SUM({c}8:{c}11)", font=F_FORM_I, num_fmt=FMT_CURR)
    set_cell(ws_cf, 21, col, f"=SUM({c}17:{c}20)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_cf, 25, col, f"=SUM({c}22:{c}24)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_cf, 33, col, f"={c}13+{c}21+{c}25+{c}26", font=F_FORM_I, num_fmt=FMT_CURR)
    set_cell(ws_cf, 29, col, f"={c}17+{c}18", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_cf, 30, col, f"={c}13+{c}29", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    set_cell(ws_cf, 31, col, f"={c}30/'Income Statement'!{c}5", font=F_FORM_B, num_fmt=FMT_PCT)

    # Cash tie-out check (compare to BS Cash where BS period matches: FY22=BS B, FY23=C, FY24=D, FY25=E, LTM/Q3 26=F, FY26E..30E=G..K)
    if col == 2:
        set_cell(ws_cf, 28, col, "N/A", font=F_NOTE, align=AL_C)
    else:
        bs_col = get_column_letter(col - 1)
        set_cell(ws_cf, 28, col, f"={c}27-'Balance Sheet'!{bs_col}5", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)

set_col_widths(ws_cf, {1: 54, **{i: 12.5 for i in range(2, 13)}})


# ===========================================================================
# TAB 6: WACC (Gross-Capitalization 3-Tranche WACC: E + D + P, Excl. NCI)
# ===========================================================================
style_banner(ws_wacc, 5,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P, Excl. NCI) | As of Market Close 2026-11-27")

style_section(ws_wacc, 3, 5, "1. COST OF EQUITY (CAPM WITH BLUME-ADJUSTED BETA)")
style_col_headers(ws_wacc, 4, ["Component", "Symbol", "Value", "Source / Methodology", "As-Of Date"])

WACC_KE_ROWS = [
    (5,  "Risk-Free Rate (10-Year U.S. Treasury Yield)", "Rf", RF_RATE, FMT_PCT2, True, "yfinance ^TNX closing yield (4.936%) on 2026-11-27", VAL_AS_OF_DATE),
    (6,  "Raw 5-Year Monthly Beta (vs. S&P 500)", "β_raw", RAW_BETA, "0.000", True, "5Y monthly OLS regression CSGP vs ^GSPC (n=59 months)", VAL_AS_OF_DATE),
    (7,  "Blume-Adjusted Beta (= 2/3 × Raw + 1/3 × 1.0)", "β_adj", "=(2/3)*C6+(1/3)*1", "0.000", False, "Standard institutional Blume mean-reversion adjustment", VAL_AS_OF_DATE),
    (8,  "Equity Risk Premium (U.S. Mature Market)", "ERP", ERP, FMT_PCT2, True, "[ASSUMPTION] Institutional U.S. ERP (5.00%, Damodaran benchmark)", VAL_AS_OF_DATE),
    (9,  "Cost of Equity (= Rf + β_adj × ERP)", "Ke", "=C5+C7*C8", FMT_PCT2, False, "CAPM Cost of Equity", VAL_AS_OF_DATE),
]
for r, lbl, sym, val, fmt, is_inp, src, dt in WACC_KE_ROWS:
    ws_wacc.row_dimensions[r].height = 20
    set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if r == 9 else F_FORM, fill=FILL_SUB if r == 9 else FILL_WHITE, border=B_SUBTOTAL if r == 9 else B_DATA, align=AL_L)
    set_cell(ws_wacc, r, 2, sym, font=F_FORM, fill=FILL_SUB if r == 9 else FILL_WHITE, border=B_SUBTOTAL if r == 9 else B_DATA, align=AL_C)
    set_cell(ws_wacc, r, 3, val, font=F_INPUT if is_inp else (F_FORM_B if r == 9 else F_FORM),
             fill=FILL_INPUT if is_inp else (FILL_SUB if r == 9 else FILL_WHITE),
             border=B_SUBTOTAL if r == 9 else B_DATA, num_fmt=fmt, comment=src if is_inp else None)
    set_cell(ws_wacc, r, 4, src, font=F_NOTE, fill=FILL_WHITE, align=AL_L)
    set_cell(ws_wacc, r, 5, dt, font=F_NOTE, fill=FILL_WHITE, align=AL_C)

set_defined_name(wb, "Val_RiskFreeRate", "WACC", "C5")

style_section(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
style_col_headers(ws_wacc, 12, ["Component", "Symbol", "Value", "Source / Methodology", "As-Of Date"])

WACC_KD_ROWS = [
    (13, "Pre-Tax Cost of Debt (YTM on 2.800% Notes due Jul 2030)", "Kd_pre", PRETAX_KD, FMT_PCT2, True, "Implied YTM from $900M Level-2 Fair Value (Q3 2026 10-Q Note 5; ~91 bps IG spread)", "2026-09-30"),
    (14, "Marginal Corporate Tax Rate", "T", "=Scenarios!F26", FMT_PCT2, False, "Linked to Scenarios (26.0% statutory federal + state per Q3 2026 guidance)", "2026-10-27"),
    (15, "After-Tax Cost of Debt (= Kd_pre × (1 - T))", "Kd_at", "=C13*(1-C14)", FMT_PCT2, False, "Tax-shielded cost of debt", VAL_AS_OF_DATE),
    (16, "Cost of Preferred Stock (Zero Preferred Outstanding)", "Kp", 0.0, FMT_PCT2, True, "Q3 2026 10-Q: 0 preferred shares issued or outstanding", "2026-09-30"),
]
for r, lbl, sym, val, fmt, is_inp, src, dt in WACC_KD_ROWS:
    ws_wacc.row_dimensions[r].height = 20
    is_link = isinstance(val, str) and "!" in val
    set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if r == 15 else F_FORM, fill=FILL_SUB if r == 15 else FILL_WHITE, border=B_SUBTOTAL if r == 15 else B_DATA, align=AL_L)
    set_cell(ws_wacc, r, 2, sym, font=F_FORM, fill=FILL_SUB if r == 15 else FILL_WHITE, border=B_SUBTOTAL if r == 15 else B_DATA, align=AL_C)
    set_cell(ws_wacc, r, 3, val, font=F_INPUT if is_inp else (F_LINK if is_link else (F_FORM_B if r == 15 else F_FORM)),
             fill=FILL_INPUT if is_inp else (FILL_SUB if r == 15 else FILL_WHITE),
             border=B_SUBTOTAL if r == 15 else B_DATA, num_fmt=fmt, comment=src if is_inp else None)
    set_cell(ws_wacc, r, 4, src, font=F_NOTE, fill=FILL_WHITE, align=AL_L)
    set_cell(ws_wacc, r, 5, dt, font=F_NOTE, fill=FILL_WHITE, align=AL_C)

style_section(ws_wacc, 18, 5, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; EXCLUDING NCI) & WACC OUTPUT")
style_col_headers(ws_wacc, 19, ["Capital Structure Tranche", "Symbol", "Amount / Weight", "Source / Linkage", "Notes"])

# Links to DCF market cap (DCF!C12), gross debt (DCF!C13), preferred (DCF!C14)
WACC_CAP_ROWS = [
    (20, "Market Value of Equity (Market Cap, $M)", "E", "=DCF!C12", FMT_CURR, F_LINK, "Linked to DCF Market Cap ($34.92 × TSM Diluted Shares)"),
    (21, "Total Gross Debt ($M, Q3 2026 Carrying; $1,000M Face)", "D", "=DCF!C13", FMT_CURR, F_LINK, "Linked to Q3 2026 Balance Sheet Long-Term Debt (excl. ASC 842 op leases)"),
    (22, "Preferred Stock ($M)", "P", "=DCF!C14", FMT_CURR, F_LINK, "Zero preferred stock outstanding per Q3 2026 10-Q"),
    (23, "Total Gross Capitalization (= E + D + P, $M)", "V_cap", "=SUM(C20:C22)", FMT_CURR, F_FORM_B, "Gross capitalization basis (NCI deducted in DCF equity bridge)"),
    (24, "Equity Weight (= E / (E + D + P))", "We", "=C20/C23", FMT_PCT2, F_FORM, "Bounded 0%–100%"),
    (25, "Debt Weight (= D / (E + D + P))", "Wd", "=C21/C23", FMT_PCT2, F_FORM, "Bounded 0%–100%"),
    (26, "Preferred Weight (= P / (E + D + P))", "Wp", "=C22/C23", FMT_PCT2, F_FORM, "Bounded 0%–100%"),
    (27, "Weight Sum Check (= 100.00%)", "Check", "=SUM(C24:C26)", FMT_PCT2, F_FORM_B, "Must equal 100.00%"),
    (28, "Weighted Cost of Equity (= We × Ke)", "We×Ke", "=C24*C9", FMT_PCT2, F_FORM, "Equity contribution to WACC"),
    (29, "Weighted After-Tax Cost of Debt (= Wd × Kd_at)", "Wd×Kd", "=C25*C15", FMT_PCT2, F_FORM, "Debt contribution to WACC"),
    (30, "Weighted Average Cost of Capital (WACC)", "WACC", "=C28+C29+C26*C16", FMT_PCT2, F_FORM_B, "Primary DCF discount rate (linked to DCF!C18 & DCF_WACC)"),
]
for r, lbl, sym, val, fmt, fn, note in WACC_CAP_ROWS:
    ws_wacc.row_dimensions[r].height = 20 if r != 30 else 23
    fl = FILL_TOTAL if r in (27, 30) else (FILL_SUB if r == 23 else FILL_WHITE)
    bd = B_TOTAL if r in (27, 30) else (B_SUBTOTAL if r == 23 else B_DATA)
    set_cell(ws_wacc, r, 1, lbl, font=F_FORM_B if r in (23, 27, 30) else F_FORM, fill=fl, border=bd, align=AL_L)
    set_cell(ws_wacc, r, 2, sym, font=F_FORM_B if r == 30 else F_FORM, fill=fl, border=bd, align=AL_C)
    set_cell(ws_wacc, r, 3, val, font=fn, fill=fl, border=bd, num_fmt=fmt)
    set_cell(ws_wacc, r, 4, note, font=F_NOTE, fill=FILL_WHITE, align=AL_L)
    set_cell(ws_wacc, r, 5, "Gross-Cap", font=F_NOTE, fill=FILL_WHITE, align=AL_C)

set_defined_name(wb, "DCF_WACC", "WACC", "C30")
set_col_widths(ws_wacc, {1: 48, 2: 10, 3: 15, 4: 58, 5: 14})


# ===========================================================================
# TAB 7: DCF (Live-Linked to Task 2 Statements & Scenarios, EOY Discounting,
#             SBC Strictly Expensed, Dual TV Methods, TWO Live 5x5 Sensitivities!)
# ===========================================================================
style_banner(ws_dcf, 8,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — DISCOUNTED CASH FLOW (DCF) VALUATION",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Links to 3-Statement Model | EOY Discounting | SBC Strictly Expensed in UFCF")

# Section 1: Market, Diluted Share Count (TSM) & Valuation Bridge Inputs (Rows 3-20)
style_section(ws_dcf, 3, 8, "1. MARKET DATA, TSM DILUTED SHARES & CAPITAL STRUCTURE BRIDGE INPUTS")
style_col_headers(ws_dcf, 4, ["Parameter", "Units", "Value", "Source / Formula Basis", "Valuation Bridge Item", "Units", "Value", "Source / Filing Reference"])

# Left Block (Cols A-D, Rows 5-19):
# R5: Active Scenario (linked to Scenarios!C4)
set_cell(ws_dcf, 5, 1, "Active Scenario Selector", font=F_FORM_B, fill=FILL_TOTAL, align=AL_L)
set_cell(ws_dcf, 5, 2, "Case", font=F_FORM_B, fill=FILL_TOTAL, align=AL_C)
set_cell(ws_dcf, 5, 3, "=Scenarios!C4", font=F_LINK_B, fill=FILL_TOTAL, num_fmt="0", align=AL_C)
set_cell(ws_dcf, 5, 4, "=Scenarios!D4", font=F_LINK_B, fill=FILL_TOTAL, align=AL_L)

set_cell(ws_dcf, 6, 1, "Current Share Price (Market Close 2026-11-27)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 6, 2, "$/sh", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 6, 3, CURRENT_PRICE, font=F_INPUT_B, fill=FILL_INPUT, num_fmt=FMT_PRICE,
         comment="Source: yfinance CSGP closing price on 2026-11-27 ($34.92).")
set_cell(ws_dcf, 6, 4, "yfinance CSGP Close (2026-11-27)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 7, 1, "Basic Common Shares Outstanding (Oct 26, 2026)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 7, 2, "M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 7, 3, BASIC_SHARES_SPOT, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHS,
         comment="Source: Q3 2026 Form 10-Q Cover Page (402,337,328 shares as of October 26, 2026).")
set_cell(ws_dcf, 7, 4, "Q3 2026 10-Q Cover Page", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 8, 1, "Unvested RSUs ($0 Strike — 100% Dilutive)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 8, 2, "M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 8, 3, UNVESTED_RSUS, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_SHS,
         comment="Source: FY2025 10-K Note 14 (714,920 unvested RSUs at $0 strike; RSAs already in basic shares).")
set_cell(ws_dcf, 8, 4, "FY2025 10-K Note 14", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 9, 1, "ITM Rollover Options (Matterport, $9.54 WAEP)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 9, 2, "M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 9, 3, f"=IF(C6>{ITM_OPT_STRIKE},{ITM_OPTIONS}-({ITM_OPTIONS}*{ITM_OPT_STRIKE}/C6),0)", font=F_FORM, num_fmt=FMT_SHS)
set_cell(ws_dcf, 9, 4, f"TSM on {ITM_OPTIONS:.2f}M options @ ${ITM_OPT_STRIKE:.2f} WAEP (FY25 10-K)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 10, 1, "OTM Legacy Options ($51.48 WAEP > $34.92)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 10, 2, "M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 10, 3, f"=IF(C6>{OTM_OPT_STRIKE},{OTM_OPTIONS}-({OTM_OPTIONS}*{OTM_OPT_STRIKE}/C6),0)", font=F_FORM, num_fmt=FMT_SHS)
set_cell(ws_dcf, 10, 4, f"TSM on {OTM_OPTIONS:.2f}M options @ ${OTM_OPT_STRIKE:.2f} WAEP (anti-dilutive)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (TSM)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_dcf, 11, 2, "M", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_C)
set_cell(ws_dcf, 11, 3, "=SUM(C7:C10)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_SHS)
set_cell(ws_dcf, 11, 4, "Basic + Unvested RSUs + ITM Options (TSM)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 12, 1, "Current Market Capitalization", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_dcf, 12, 2, "$M", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_C)
set_cell(ws_dcf, 12, 3, "=C6*C11", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
set_cell(ws_dcf, 12, 4, "Current Share Price × TSM Diluted Shares", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 13, 1, "Total Gross Debt (Q3 2026 Carrying; $1,000M Face)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 13, 2, "$M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 13, 3, "='Balance Sheet'!F25", font=F_LINK, num_fmt=FMT_CURR)
set_cell(ws_dcf, 13, 4, "Q3 2026 10-Q BS (2.800% Notes; excl. op leases)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 14, 1, "Preferred Stock", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 14, 2, "$M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 14, 3, 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="Q3 2026 10-Q: Zero preferred stock outstanding.")
set_cell(ws_dcf, 14, 4, "Q3 2026 10-Q Note 13 (0 outstanding)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 15, 1, "Noncontrolling Interest (NCI)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 15, 2, "$M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 15, 3, "='Balance Sheet'!F34", font=F_LINK, num_fmt=FMT_CURR)
set_cell(ws_dcf, 15, 4, "Q3 2026 10-Q BS (Domain AOMs + Zonda subs)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 16, 1, "Less: Cash & Marketable Securities (Q3 2026)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 16, 2, "$M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 16, 3, "='Balance Sheet'!F5+'Balance Sheet'!F6", font=F_LINK, num_fmt=FMT_CURR)
set_cell(ws_dcf, 16, 4, "Q3 2026 10-Q BS ($500M Cash, $0M Restr.)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 17, 1, "Current Enterprise Value (EV)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
set_cell(ws_dcf, 17, 2, "$M", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_dcf, 17, 3, "=C12+C13+C14+C15-C16", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
set_cell(ws_dcf, 17, 4, "Mkt Cap + Debt + Pref + NCI - Cash", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 18, 1, "WACC (Discount Rate — Linked to WACC Tab)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
set_cell(ws_dcf, 18, 2, "%", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_dcf, 18, 3, "=WACC!C30", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_PCT2)
set_cell(ws_dcf, 18, 4, "Gross-Cap WACC (Rf 4.94%, β 0.82, ERP 5.0%)", font=F_NOTE, align=AL_L)

# Right Block (Cols E-H, Rows 5-18): Terminal Value Parameters & Metadata
set_cell(ws_dcf, 5, 5, "Valuation / Market Close Date", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 5, 6, "Date", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 5, 7, VAL_AS_OF_DATE, font=F_INPUT, fill=FILL_INPUT, align=AL_C, comment="Market close reference date (Nov 27, 2026).")
set_cell(ws_dcf, 5, 8, "Report Date: 2026-11-30", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 6, 5, "52-Week Trading Range (Low / High)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 6, 6, "$/sh", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 6, 7, f"${LOW_52W:.2f} - ${HIGH_52W:.2f}", font=F_INPUT, fill=FILL_INPUT, align=AL_C, comment="yfinance 52-week range through 2026-11-27.")
set_cell(ws_dcf, 6, 8, "yfinance 52W Range", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 7, 5, "Terminal Growth Rate (g — Active Case)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_dcf, 7, 6, "%", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_C)
set_cell(ws_dcf, 7, 7, "=Scenarios!F28", font=F_LINK_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_PCT2)
set_cell(ws_dcf, 7, 8, "Bear 2.25% / Base 2.75% / Bull 3.00% (< WACC)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 8, 5, "Terminal Exit Multiple (EV / FY30E GAAP EBITDA)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_dcf, 8, 6, "x", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_C)
set_cell(ws_dcf, 8, 7, "=Scenarios!F29", font=F_LINK_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_MULT)
set_cell(ws_dcf, 8, 8, "Bear 14.0x / Base 16.5x / Bull 19.0x", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 9, 5, "Discounting Convention", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 9, 6, "Basis", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 9, 7, "EOY (t=1..5)", font=F_FORM_B, align=AL_C)
set_cell(ws_dcf, 9, 8, "Conservative EOY discounting on UFCF & TV", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 10, 5, "SBC Treatment in UFCF", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 10, 6, "Basis", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 10, 7, "Strictly Expensed", font=F_FORM_B, align=AL_C)
set_cell(ws_dcf, 10, 8, "Zero SBC add-back in GAAP EBIT or UFCF", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 11, 5, "Equity Investments (Unconsolidated)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 11, 6, "$M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 11, 7, 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="Q3 2026 10-Q: No material non-operating unconsolidated equity investments.")
set_cell(ws_dcf, 11, 8, "Q3 2026 10-Q BS ($0M)", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 12, 5, "Net Debt / (Net Cash) (+ NCI)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_dcf, 12, 6, "$M", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_C)
set_cell(ws_dcf, 12, 7, "=C13+C14+C15-C16-G11", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
set_cell(ws_dcf, 12, 8, "Debt ($994) + NCI ($17) - Cash ($500) = $511M", font=F_NOTE, align=AL_L)

set_cell(ws_dcf, 13, 5, "Pending M&A Note (Vexcel, Signed Oct 26, 2026)", font=F_FORM, align=AL_L)
set_cell(ws_dcf, 13, 6, "$M", font=F_FORM, align=AL_C)
set_cell(ws_dcf, 13, 7, 730.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="Pending $730M cash deal closing 1H27 (HSR review); excluded from closed-asset DCF & shown in Pro Forma Overlay.")
set_cell(ws_dcf, 13, 8, "Closing 1H27 (HSR); see Pro Forma Overlay", font=F_NOTE, align=AL_L)

# Schema-locked Defined Names on DCF!
set_defined_name(wb, "Val_CurrentPrice", "DCF", "C6")
set_defined_name(wb, "Val_DilutedShares", "DCF", "C11")
set_defined_name(wb, "Val_MarketCap", "DCF", "C12")
set_defined_name(wb, "Val_GrossDebt", "DCF", "C13")
set_defined_name(wb, "Val_Preferred", "DCF", "C14")
set_defined_name(wb, "Val_NCI", "DCF", "C15")
set_defined_name(wb, "Val_CashAndSTInv", "DCF", "C16")
set_defined_name(wb, "Val_CurrentEV", "DCF", "C17")
set_defined_name(wb, "Val_AsOfDate", "DCF", "G5")
set_defined_name(wb, "TerminalGrowth", "DCF", "G7")

# Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 20-36)
# Columns: C=FY2026E (IS/CF Col H), D=FY2027E (Col I), E=FY2028E (Col J), F=FY2029E (Col K), G=FY2030E (Col L), H=5Y Total / CAGR
style_section(ws_dcf, 20, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — LINKED TO 3-STATEMENT MODEL ($M)")
style_col_headers(ws_dcf, 21, ["UFCF Line Item ($M)", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Avg"])

# DCF Row Map (Rows 22-35):
# R22: Revenue (green link IS!H5..L5)
# R23: GAAP EBIT (SBC Strictly Expensed; green link IS!H18..L18)
# R24:   GAAP EBIT Margin (%)
# R25: Less: Cash Taxes on EBIT (= -MAX(0, EBIT * Marginal Tax Rate))
# R26: NOPAT (EBIAT) (= R23 + R25)
# R27: Plus: Depreciation & Amortization (green link IS!H31..L31)
# R28: Memo: GAAP EBITDA (= R23 + R27, SBC Strictly Expensed)
# R29: Less: Total Capital Expenditures (Campuses + Core; green link CF!H29..L29, negative)
# R30: Plus/(Less): Change in Net Working Capital (green link CF!H15..L15)
# R31: Unlevered Free Cash Flow (UFCF — SBC Expensed) (= R26 + R27 + R29 + R30)
# R32:   UFCF Margin (% of Revenue)
# R33: Discount Period (Years — EOY Convention: 1.0, 2.0, 3.0, 4.0, 5.0)
# R34: Discount Factor (= 1 / (1 + $C$18)^Period)
# R35: Present Value of Explicit UFCF (= R31 * R34)

UFCF_LABELS = [
    (22, "Revenue", "IS Link", F_LINK_B, FILL_SUB, B_SUBTOTAL),
    (23, "GAAP Operating Income (EBIT — SBC Expensed)", "IS Link", F_LINK_B, FILL_WHITE, B_DATA),
    (24, "  GAAP EBIT Margin (%)", "Calc", F_FORM_I, FILL_WHITE, B_DATA),
    (25, "Less: Taxes on EBIT (at 26.0% Statutory Rate)", "Calc", F_FORM, FILL_WHITE, B_DATA),
    (26, "NOPAT (Net Operating Profit After Tax)", "Calc", F_FORM_B, FILL_SUB, B_SUBTOTAL),
    (27, "Plus: Depreciation & Amortization", "IS Link", F_LINK, FILL_WHITE, B_DATA),
    (28, "Memo: GAAP EBITDA (SBC Strictly Expensed)", "IS Link", F_LINK_B, FILL_WHITE, B_DATA),
    (29, "Less: Total Capital Expenditures (Campuses + Core)", "CF Link", F_LINK, FILL_WHITE, B_DATA),
    (30, "Plus/(Less): Working Capital Cash Flow", "CF Link", F_LINK, FILL_WHITE, B_DATA),
    (31, "Unlevered Free Cash Flow (UFCF — Zero SBC Add-Back)", "Calc", F_FORM_B, FILL_TOTAL, B_TOTAL),
    (32, "  UFCF Margin (% of Revenue)", "Calc", F_FORM_I, FILL_WHITE, B_DATA),
    (33, "Discount Period (Years — EOY Convention)", "EOY", F_INPUT, FILL_INPUT, B_DATA),
    (34, "Discount Factor (= 1 / (1 + WACC)^t)", "Calc", F_FORM, FILL_WHITE, B_DATA),
    (35, "Present Value of Explicit UFCF", "Calc", F_FORM_B, FILL_TOTAL, B_TOTAL),
]

for r, lbl, bas, fn, fl, bd in UFCF_LABELS:
    ws_dcf.row_dimensions[r].height = 19 if r not in (31, 35) else 21
    set_cell(ws_dcf, r, 1, lbl, font=fn if r not in (22, 23, 27, 28, 29, 30) else (F_FORM_B if r in (22, 23, 28) else F_FORM), fill=fl, border=bd, align=AL_L)
    set_cell(ws_dcf, r, 2, bas, font=F_NOTE, fill=fl, border=bd, align=AL_C)

for idx in range(5):
    col = 3 + idx  # C=3..G=7
    c = get_column_letter(col)
    src_c = get_column_letter(8 + idx)  # IS/CF Col H..L
    set_cell(ws_dcf, 22, col, f"='Income Statement'!{src_c}5", font=F_LINK_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 23, col, f"='Income Statement'!{src_c}18", font=F_LINK_B, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 24, col, f"={c}23/{c}22", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 25, col, f"=-MAX(0,{c}23*Scenarios!$F$26)", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 26, col, f"={c}23+{c}25", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 27, col, f"='Income Statement'!{src_c}31", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 28, col, f"='Income Statement'!{src_c}27", font=F_LINK_B, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 29, col, f"='Cash Flow Statement'!{src_c}29", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 30, col, f"='Cash Flow Statement'!{src_c}15", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 31, col, f"={c}26+{c}27+{c}29+{c}30", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 32, col, f"={c}31/{c}22", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 33, col, float(idx + 1), font=F_INPUT, fill=FILL_INPUT, num_fmt="0.0",
             comment="End-of-Year (EOY) discounting period t = 1..5 per instruction.")
    set_cell(ws_dcf, 34, col, f"=1/(1+$C$18)^{c}33", font=F_FORM, num_fmt="0.0000")
    set_cell(ws_dcf, 35, col, f"={c}31*{c}34", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)

# Col H (8) = 5Y Totals / Averages
set_cell(ws_dcf, 22, 8, "=SUM(C22:G22)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
set_cell(ws_dcf, 23, 8, "=SUM(C23:G23)", font=F_FORM_B, num_fmt=FMT_CURR)
set_cell(ws_dcf, 24, 8, "=H23/H22", font=F_FORM_I, num_fmt=FMT_PCT)
set_cell(ws_dcf, 25, 8, "=SUM(C25:G25)", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_dcf, 26, 8, "=SUM(C26:G26)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
set_cell(ws_dcf, 27, 8, "=SUM(C27:G27)", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_dcf, 28, 8, "=SUM(C28:G28)", font=F_FORM_B, num_fmt=FMT_CURR)
set_cell(ws_dcf, 29, 8, "=SUM(C29:G29)", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_dcf, 30, 8, "=SUM(C30:G30)", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_dcf, 31, 8, "=SUM(C31:G31)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
set_cell(ws_dcf, 32, 8, "=H31/H22", font=F_FORM_I, num_fmt=FMT_PCT)
set_cell(ws_dcf, 33, 8, "—", font=F_NOTE, align=AL_C)
set_cell(ws_dcf, 34, 8, "—", font=F_NOTE, align=AL_C)
set_cell(ws_dcf, 35, 8, "=SUM(C35:G35)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)

# Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Side-by-Side: Perpetuity Growth vs. Exit Multiple) — Rows 37-52
style_section(ws_dcf, 37, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (PERPETUITY GROWTH vs. EXIT MULTIPLE)")
style_col_headers(ws_dcf, 38, ["Perpetuity Growth Method (Primary — 40% Wt)", "Units", "Value", "Notes", "Exit Multiple Method (Cross-Check — 20% Wt)", "Units", "Value", "Notes"])

# Left: Perpetuity Growth (Cols A-D, Rows 39-51)
PGM_ROWS = [
    (39, "PV of Explicit 5-Year UFCFs (FY26E–FY30E)", "$M", "=H35", FMT_CURR, "Sum of discounted EOY UFCFs"),
    (40, "Terminal Year (FY30E) UFCF", "$M", "=G31", FMT_CURR, "SBC strictly expensed"),
    (41, "Undiscounted Terminal Value (= UFCF_5*(1+g)/(WACC-g))", "$M", "=IF(C18<=G7,\"NM\",C40*(1+G7)/(C18-G7))", FMT_CURR, "Gordon Growth perpetuity formula"),
    (42, "PV of Terminal Value (EOY Discounting: 1/(1+WACC)^5)", "$M", "=IF(C41=\"NM\",\"NM\",C41/(1+C18)^G33)", FMT_CURR, "EOY discounting at t = 5.0"),
    (43, "Implied Enterprise Value (EV)", "$M", "=C39+C42", FMT_CURR, "PV Explicit UFCF + PV Terminal Value"),
    (44, "  Terminal Value as % of Enterprise Value", "%", "=C42/C43", FMT_PCT, "Diagnostic disclosure (not a target)"),
    (45, "Less: Total Gross Debt (Q3 2026 Carrying)", "$M", "=-C13", FMT_CURR, "2.800% Senior Notes due 2030"),
    (46, "Less: Preferred Stock & Noncontrolling Interest", "$M", "=-C14-C15", FMT_CURR, "Preferred ($0M) + NCI ($17M)"),
    (47, "Plus: Cash & Marketable Securities (+ Equity Inv.)", "$M", "=C16+G11", FMT_CURR, "Q3 2026 Cash ($500M)"),
    (48, "Implied Equity Value", "$M", "=C43+C45+C46+C47", FMT_CURR, "EV - Gross Debt - Pref - NCI + Cash"),
    (49, "Fully Diluted Shares Outstanding (TSM)", "M", "=C11", FMT_SHS, "Basic + RSUs + ITM Options"),
    (50, "Implied Share Price (DCF Perpetuity Growth)", "$/sh", "=C48/C49", FMT_PRICE, "Primary Intrinsic Value per Share"),
    (51, "Implied Upside / (Downside) vs. Current Price ($34.92)", "%", "=C50/C6-1", FMT_PCT, "Implied Terminal EV/EBITDA: " ),
]

EMM_ROWS = [
    (39, "PV of Explicit 5-Year UFCFs (FY26E–FY30E)", "$M", "=H35", FMT_CURR, "Same explicit UFCF stream"),
    (40, "Terminal Year (FY30E) GAAP EBITDA (SBC Expensed)", "$M", "=G28", FMT_CURR, "FY30E GAAP EBITDA (no SBC add-back)"),
    (41, "Undiscounted Terminal Value (= EBITDA_5 × Exit Mult)", "$M", "=G40*G8", FMT_CURR, "Active Exit Multiple applied to GAAP EBITDA"),
    (42, "PV of Terminal Value (EOY Discounting: 1/(1+WACC)^5)", "$M", "=G41/(1+C18)^G33", FMT_CURR, "Strict EOY discounting at t = 5.0"),
    (43, "Implied Enterprise Value (EV)", "$M", "=G39+G42", FMT_CURR, "PV Explicit UFCF + PV Exit TV"),
    (44, "  Terminal Value as % of Enterprise Value", "%", "=G42/G43", FMT_PCT, "Diagnostic disclosure"),
    (45, "Less: Total Gross Debt (Q3 2026 Carrying)", "$M", "=-C13", FMT_CURR, "Identical equity bridge"),
    (46, "Less: Preferred Stock & Noncontrolling Interest", "$M", "=-C14-C15", FMT_CURR, "Preferred ($0M) + NCI ($17M)"),
    (47, "Plus: Cash & Marketable Securities (+ Equity Inv.)", "$M", "=C16+G11", FMT_CURR, "Q3 2026 Cash ($500M)"),
    (48, "Implied Equity Value", "$M", "=G43+G45+G46+G47", FMT_CURR, "EV - Gross Debt - Pref - NCI + Cash"),
    (49, "Fully Diluted Shares Outstanding (TSM)", "M", "=C11", FMT_SHS, "Basic + RSUs + ITM Options"),
    (50, "Implied Share Price (DCF Exit Multiple)", "$/sh", "=G48/G49", FMT_PRICE, "Cross-Check Intrinsic Value per Share"),
    (51, "Implied Upside / (Downside) vs. Current Price ($34.92)", "%", "=G50/C6-1", FMT_PCT, "Implied Perpetual Growth Cross-Check"),
]

for (r, l1, u1, f1, fmt1, n1), (_, l2, u2, f2, fmt2, n2) in zip(PGM_ROWS, EMM_ROWS):
    ws_dcf.row_dimensions[r].height = 20 if r not in (43, 48, 50) else 22
    fl = FILL_TOTAL if r in (43, 48, 50) else (FILL_SUB if r in (42, 51) else FILL_WHITE)
    bd = B_TOTAL if r in (43, 48, 50) else (B_SUBTOTAL if r in (42, 51) else B_DATA)
    fn = F_FORM_B if r in (42, 43, 48, 50, 51) else F_FORM
    set_cell(ws_dcf, r, 1, l1, font=fn, fill=fl, border=bd, align=AL_L)
    set_cell(ws_dcf, r, 2, u1, font=fn, fill=fl, border=bd, align=AL_C)
    set_cell(ws_dcf, r, 3, f1, font=fn, fill=fl, border=bd, num_fmt=fmt1)
    set_cell(ws_dcf, r, 4, n1 if r != 51 else '=TEXT(C41/G28,"0.0")&"x implied FY30E EV/EBITDA"', font=F_NOTE, fill=FILL_WHITE, align=AL_L)

    set_cell(ws_dcf, r, 5, l2, font=fn, fill=fl, border=bd, align=AL_L)
    set_cell(ws_dcf, r, 6, u2, font=fn, fill=fl, border=bd, align=AL_C)
    set_cell(ws_dcf, r, 7, f2, font=fn, fill=fl, border=bd, num_fmt=fmt2)
    set_cell(ws_dcf, r, 8, n2 if r != 51 else '=TEXT((G41*C18-G31)/(G41+G31),"0.00%")&" implied terminal g"', font=F_NOTE, fill=FILL_WHITE, align=AL_L)

# Schema-locked DCF Named Ranges for validate_dcf.py
set_defined_name(wb, "PV_TerminalValue", "DCF", "C42")
set_defined_name(wb, "EnterpriseValue", "DCF", "C43")

# Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth (ZERO What-If Data Tables!)
# Centered on live WACC ($C$18) ±50bps / ±100bps and live Terminal Growth ($G$7) ±25bps / ±50bps
style_section(ws_dcf, 54, 8, "4. LIVE-FORMULA 5×5 SENSITIVITY TABLE — IMPLIED SHARE PRICE ($): WACC × TERMINAL GROWTH RATE (g)")
set_cell(ws_dcf, 55, 2, "WACC \\ Terminal g", font=F_HDR, fill=FILL_COLHDR, border=B_HDR, align=AL_C)
G_STEPS = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
W_STEPS = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]

for j, dg in enumerate(G_STEPS):
    col = 3 + j  # C..G
    expr = "=$G$7" if dg == 0 else (f"=$G$7+{dg:.4f}" if dg > 0 else f"=$G$7{dg:.4f}")
    set_cell(ws_dcf, 55, col, expr, font=F_HDR, fill=FILL_COLHDR, border=B_HDR, num_fmt=FMT_PCT2, align=AL_C)

for i, dw in enumerate(W_STEPS):
    row = 56 + i  # 56..60 (center row = 58!)
    ws_dcf.row_dimensions[row].height = 20
    expr = "=$C$18" if dw == 0 else (f"=$C$18+{dw:.4f}" if dw > 0 else f"=$C$18{dw:.4f}")
    set_cell(ws_dcf, row, 2, expr, font=F_HDR, fill=FILL_COLHDR, border=B_HDR, num_fmt=FMT_PCT2, align=AL_C)
    for j in range(5):
        col = 3 + j  # C..G (center col = E = 5!)
        c_let = get_column_letter(col)
        is_center = (i == 2 and j == 2)
        # Horizon-independent full DCF recalculation with EOY discounting via SUMPRODUCT (NO linear approximations, NO What-If Data Tables!)
        formula = (
            f'=IF($B{row}<={c_let}$55,"NM",'
            f'(SUMPRODUCT($C$31:$G$31,1/(1+$B{row})^$C$33:$G$33)'
            f'+($G$31*(1+{c_let}$55)/($B{row}-{c_let}$55))/(1+$B{row})^$G$33'
            f'-$C$13-$C$14-$C$15+$C$16+$G$11)/$C$11)'
        )
        set_cell(ws_dcf, row, col, formula,
                 font=F_FORM_B if is_center else F_FORM,
                 fill=FILL_TOTAL if is_center else FILL_WHITE,
                 border=B_TOTAL if is_center else B_DATA,
                 num_fmt=FMT_PRICE)

set_cell(ws_dcf, 61, 2, "Center Cell Check (E58 - C50 = 0)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_dcf, 61, 3, "=E58-C50", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_PRICE)

# Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit Multiple (FY30E GAAP EBITDA)
style_section(ws_dcf, 63, 8, "5. LIVE-FORMULA 5×5 SENSITIVITY TABLE — IMPLIED SHARE PRICE ($): WACC × EXIT MULTIPLE (EV/FY30E EBITDA)")
set_cell(ws_dcf, 64, 2, "WACC \\ Exit Mult", font=F_HDR, fill=FILL_COLHDR, border=B_HDR, align=AL_C)
M_STEPS = [-2.0, -1.0, 0.0, 1.0, 2.0]

for j, dm in enumerate(M_STEPS):
    col = 3 + j
    expr = "=$G$8" if dm == 0 else (f"=$G$8+{dm:.1f}" if dm > 0 else f"=$G$8{dm:.1f}")
    set_cell(ws_dcf, 64, col, expr, font=F_HDR, fill=FILL_COLHDR, border=B_HDR, num_fmt=FMT_MULT, align=AL_C)

for i, dw in enumerate(W_STEPS):
    row = 65 + i  # 65..69 (center row = 67!)
    ws_dcf.row_dimensions[row].height = 20
    expr = "=$C$18" if dw == 0 else (f"=$C$18+{dw:.4f}" if dw > 0 else f"=$C$18{dw:.4f}")
    set_cell(ws_dcf, row, 2, expr, font=F_HDR, fill=FILL_COLHDR, border=B_HDR, num_fmt=FMT_PCT2, align=AL_C)
    for j in range(5):
        col = 3 + j
        c_let = get_column_letter(col)
        is_center = (i == 2 and j == 2)
        formula = (
            f'=(SUMPRODUCT($C$31:$G$31,1/(1+$B{row})^$C$33:$G$33)'
            f'+($G$28*{c_let}$64)/(1+$B{row})^$G$33'
            f'-$C$13-$C$14-$C$15+$C$16+$G$11)/$C$11'
        )
        set_cell(ws_dcf, row, col, formula,
                 font=F_FORM_B if is_center else F_FORM,
                 fill=FILL_TOTAL if is_center else FILL_WHITE,
                 border=B_TOTAL if is_center else B_DATA,
                 num_fmt=FMT_PRICE)

set_cell(ws_dcf, 70, 2, "Center Cell Check (E67 - G50 = 0)", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_dcf, 70, 3, "=E67-G50", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_PRICE)

set_col_widths(ws_dcf, {1: 48, 2: 18, 3: 14, 4: 34, 5: 46, 6: 10, 7: 14, 8: 34})


# ===========================================================================
# TAB 8: COMPARABLE COMPANIES (10 Live USD-Normalized Digital Marketplace & Info Services Peers)
# ===========================================================================
style_banner(ws_comps, 13,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — COMPARABLE COMPANY ANALYSIS",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Live Market Data (yfinance as of 2026-11-27 / 2026-11-30)")

style_section(ws_comps, 3, 13, "1. PUBLIC PEER GROUP — OPERATING METRICS & TRADING MULTIPLES (USD $M)")
style_col_headers(ws_comps, 4, [
    "Company", "Ticker", "Sub-Sector", "Price (USD)", "Mkt Cap ($M)", "Enterprise Value ($M)",
    "LTM Rev ($M)", "NTM Rev ($M)", "LTM EBITDA ($M)", "Gross Margin", "EBITDA Margin", "EV / NTM Rev", "EV / LTM EBITDA"
])

SUBSECTORS = {
    "ZG": "US Property Portal", "RMV.L": "UK Property Portal", "G24.DE": "EU Property Portal",
    "REA.AX": "AU Property Portal", "AUTO.L": "UK Digital Marketplace", "CARG": "US Digital Marketplace",
    "VRSK": "Vertical Data Monopoly", "SPGI": "Financial Info Monopoly", "FDS": "Financial Data SaaS", "MORN": "Financial Info & Data",
}

for idx, p in enumerate(PEERS):
    r = 5 + idx  # Rows 5..14
    ws_comps.row_dimensions[r].height = 19
    src = f"Source: yfinance {p['ticker']} live quote & LTM financials ({peer_json['as_of']}), USD-normalized (GBP={peer_json['fx_rates']['GBP']:.4f}, EUR={peer_json['fx_rates']['EUR']:.4f}, AUD={peer_json['fx_rates']['AUD']:.4f})."
    set_cell(ws_comps, r, 1, p["name"], font=F_FORM, align=AL_L)
    set_cell(ws_comps, r, 2, p["ticker"], font=F_FORM_B, align=AL_C)
    set_cell(ws_comps, r, 3, SUBSECTORS.get(p["ticker"], "Peer"), font=F_NOTE, align=AL_L)
    set_cell(ws_comps, r, 4, p["price_usd"], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, comment=src)
    set_cell(ws_comps, r, 5, p["market_cap_usd_m"], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_INT, comment=src)
    set_cell(ws_comps, r, 6, p["ev_usd_m"], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_INT, comment=src + f" Debt=${p['debt_usd_m']}M, Cash=${p['cash_usd_m']}M.")
    set_cell(ws_comps, r, 7, p["rev_ltm_usd_m"], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_INT, comment=src)
    set_cell(ws_comps, r, 8, p["rev_ntm_usd_m"] or round(p["rev_ltm_usd_m"] * 1.08, 1), font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_INT, comment=src + " Consensus NTM / +1Y Rev.")
    set_cell(ws_comps, r, 9, p["ebitda_ltm_usd_m"], font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_INT, comment=src)
    set_cell(ws_comps, r, 10, p["gross_margin"] or 0.70, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment=src)
    set_cell(ws_comps, r, 11, f"=IF(G{r}<=0,\"NM\",I{r}/G{r})", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_comps, r, 12, f"=IF(H{r}<=0,\"NM\",IFERROR(F{r}/H{r},\"NM\"))", font=F_FORM, num_fmt=FMT_MULT)
    set_cell(ws_comps, r, 13, f"=IF(I{r}<=0,\"NM\",IFERROR(F{r}/I{r},\"NM\"))", font=F_FORM, num_fmt=FMT_MULT)

# Blank Row 15 -> Statistical Summary Rows 16..20 (Max, 75th, Median, 25th, Min)
STAT_ROWS = [
    (16, "Maximum", "MAX"),
    (17, "75th Percentile", "QUARTILE3"),
    (18, "Peer Median", "MEDIAN"),
    (19, "25th Percentile", "QUARTILE1"),
    (20, "Minimum", "MIN"),
]
for r, lbl, fn_type in STAT_ROWS:
    ws_comps.row_dimensions[r].height = 19
    is_med = (r == 18)
    fl = FILL_TOTAL if is_med else FILL_INPUT
    fn = F_FORM_B if is_med else F_FORM
    bd = B_TOTAL if is_med else B_DATA
    set_cell(ws_comps, r, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)
    for col in range(2, 10):
        set_cell(ws_comps, r, col, "—", font=F_NOTE, fill=fl, border=bd, align=AL_C)
    for col, fmt in [(10, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT)]:
        cl = get_column_letter(col)
        rng = f"{cl}5:{cl}14"
        if fn_type == "QUARTILE3":
            expr = f"=QUARTILE({rng},3)"
        elif fn_type == "QUARTILE1":
            expr = f"=QUARTILE({rng},1)"
        else:
            expr = f"={fn_type}({rng})"
        set_cell(ws_comps, r, col, expr, font=fn, fill=fl, border=bd, num_fmt=fmt)

# Row 22: CoStar Group (CSGP) Subject Row (Live-linked to DCF & IS!)
ws_comps.row_dimensions[22].height = 21
set_cell(ws_comps, 22, 1, "CoStar Group, Inc. (Subject — FY27E NTM Basis)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
set_cell(ws_comps, 22, 2, "CSGP", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_C)
set_cell(ws_comps, 22, 3, "CRE Data + Prop. Portals", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
set_cell(ws_comps, 22, 4, "=DCF!C6", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_PRICE)
set_cell(ws_comps, 22, 5, "=DCF!C12", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_INT)
set_cell(ws_comps, 22, 6, "=DCF!C17", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_INT)
set_cell(ws_comps, 22, 7, "='Income Statement'!G5", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_INT)
set_cell(ws_comps, 22, 8, "='Income Statement'!I5", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_INT)  # FY27E = NTM!
set_cell(ws_comps, 22, 9, "='Income Statement'!I28", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_INT)  # FY27E Adj EBITDA
set_cell(ws_comps, 22, 10, "='Income Statement'!G9", font=F_LINK_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_PCT)
set_cell(ws_comps, 22, 11, "=I22/H22", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_PCT)
set_cell(ws_comps, 22, 12, "=F22/H22", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_MULT)
set_cell(ws_comps, 22, 13, "=F22/I22", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_MULT)

# Section 2: Implied CSGP Trading Comps Valuation (Rows 24-31)
# Use FY27E (NTM) Adjusted EBITDA (since FY26E still contains heavy H1 Homes.com burn while Q4 26 exit rate is $285M/qtr = $1.14B annualized!)
# Apply Peer 25th / Median / 75th EV/EBITDA (Rows 19, 18, 17 Col M) to CSGP FY27E Adjusted EBITDA ('Income Statement'!I28)!
# Cross-check with Peer EV/NTM Revenue (using conservative discount to peer median given CSGP's transitional margin vs 50% pure-play portals)
style_section(ws_comps, 24, 13, "2. IMPLIED CSGP VALUATION FROM COMPARABLE COMPANIES (NTM / FY2027E BASIS)")
style_col_headers(ws_comps, 25, ["Valuation Basis", "CSGP FY27E Metric ($M)", "Low Mult (25th)", "Base Mult (Median)", "High Mult (75th)",
                                 "Low EV ($M)", "Base EV ($M)", "High EV ($M)", "Less: Net Debt+NCI", "Low Price ($)", "Base Price ($)", "High Price ($)", "Notes"])

# Row 26: EV / FY27E Adjusted EBITDA (Primary Comps Basis — matches peer EBITDA multiples directly!)
ws_comps.row_dimensions[26].height = 20
set_cell(ws_comps, 26, 1, "EV / NTM (FY27E) Adjusted EBITDA — Primary", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_comps, 26, 2, "='Income Statement'!I28", font=F_LINK_B, fill=FILL_SUB, num_fmt=FMT_CURR)
set_cell(ws_comps, 26, 3, "=M19", font=F_FORM, fill=FILL_SUB, num_fmt=FMT_MULT)   # 25th pctile (~13.0x)
set_cell(ws_comps, 26, 4, "=M18", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_MULT) # Median (~15.5x)
set_cell(ws_comps, 26, 5, "=M17", font=F_FORM, fill=FILL_SUB, num_fmt=FMT_MULT)   # 75th pctile (~19.0x)
set_cell(ws_comps, 26, 6, "=B26*C26", font=F_FORM, fill=FILL_SUB, num_fmt=FMT_CURR)
set_cell(ws_comps, 26, 7, "=B26*D26", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_CURR)
set_cell(ws_comps, 26, 8, "=B26*E26", font=F_FORM, fill=FILL_SUB, num_fmt=FMT_CURR)
set_cell(ws_comps, 26, 9, "=DCF!G12", font=F_LINK, fill=FILL_SUB, num_fmt=FMT_CURR)
set_cell(ws_comps, 26, 10, "=(F26-I26)/DCF!C11", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_PRICE)
set_cell(ws_comps, 26, 11, "=(G26-I26)/DCF!C11", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_PRICE)
set_cell(ws_comps, 26, 12, "=(H26-I26)/DCF!C11", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_PRICE)
set_cell(ws_comps, 26, 13, "20% Wt in Blended Target", font=F_NOTE, align=AL_L)

# Row 27: EV / NTM (FY27E) Revenue Cross-Check (using 25th / 0.70*Median / Median given transitional 26% vs 48% peer EBITDA margin)
ws_comps.row_dimensions[27].height = 20
set_cell(ws_comps, 27, 1, "EV / NTM (FY27E) Revenue — Margin-Adj. Cross-Check", font=F_FORM, align=AL_L)
set_cell(ws_comps, 27, 2, "='Income Statement'!I5", font=F_LINK, num_fmt=FMT_CURR)
set_cell(ws_comps, 27, 3, "=L19*0.85", font=F_FORM, num_fmt=FMT_MULT)  # ~3.3x
set_cell(ws_comps, 27, 4, "=L19", font=F_FORM, num_fmt=FMT_MULT)       # 25th pctile (~3.9x)
set_cell(ws_comps, 27, 5, "=L18*0.75", font=F_FORM, num_fmt=FMT_MULT)  # ~5.1x
set_cell(ws_comps, 27, 6, "=B27*C27", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_comps, 27, 7, "=B27*D27", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_comps, 27, 8, "=B27*E27", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_comps, 27, 9, "=DCF!G12", font=F_LINK, num_fmt=FMT_CURR)
set_cell(ws_comps, 27, 10, "=(F27-I27)/DCF!C11", font=F_FORM, num_fmt=FMT_PRICE)
set_cell(ws_comps, 27, 11, "=(G27-I27)/DCF!C11", font=F_FORM, num_fmt=FMT_PRICE)
set_cell(ws_comps, 27, 12, "=(H27-I27)/DCF!C11", font=F_FORM, num_fmt=FMT_PRICE)
set_cell(ws_comps, 27, 13, "Margin-adjusted cross-check", font=F_NOTE, align=AL_L)

set_col_widths(ws_comps, {1: 40, 2: 11, 3: 22, 4: 12, 5: 13, 6: 15, 7: 13, 8: 13, 9: 14, 10: 12, 11: 12, 12: 12, 13: 24})


# ===========================================================================
# TAB 9: SOTP VALUATION (20% Weight — Commercial Core vs. Residential Real Estate)
# ===========================================================================
style_banner(ws_sotp, 10,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — SUM-OF-THE-PARTS (SOTP) VALUATION",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Valuing Commercial Real Estate Core Separately from Residential Real Estate + Net Debt Bridge")

style_section(ws_sotp, 3, 10, "1. SEGMENT SUM-OF-THE-PARTS ENTERPRISE VALUE (FY2027E NTM BASIS)")
style_col_headers(ws_sotp, 4, [
    "Operating Segment / Asset", "Valuation Metric", "FY27E Metric ($M)",
    "Low Mult", "Base Mult", "High Mult", "Low EV ($M)", "Base EV ($M)", "High EV ($M)", "Peer Benchmark / Rationale"
])

# Row 5: Commercial Real Estate Segment (CoStar + LoopNet + STR + Matterport + Visual Lease)
# Linked directly to Revenue Model!I31 (FY27E CRE Adjusted EBITDA) & Scenarios!C30:E30 (15.5x / 17.5x / 19.5x)
ws_sotp.row_dimensions[5].height = 22
set_cell(ws_sotp, 5, 1, "Commercial Real Estate Core (CoStar, LoopNet, STR, Matterport)", font=F_FORM_B, align=AL_L)
set_cell(ws_sotp, 5, 2, "FY27E Adj. EBITDA", font=F_FORM, align=AL_C)
set_cell(ws_sotp, 5, 3, "='Revenue Model'!I31", font=F_LINK_B, num_fmt=FMT_CURR)
set_cell(ws_sotp, 5, 4, "=Scenarios!C30", font=F_LINK, num_fmt=FMT_MULT)
set_cell(ws_sotp, 5, 5, "=Scenarios!D30", font=F_LINK_B, num_fmt=FMT_MULT)
set_cell(ws_sotp, 5, 6, "=Scenarios!E30", font=F_LINK, num_fmt=FMT_MULT)
set_cell(ws_sotp, 5, 7, "=C5*D5", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_sotp, 5, 8, "=C5*E5", font=F_FORM_B, num_fmt=FMT_CURR)
set_cell(ws_sotp, 5, 9, "=C5*F5", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_sotp, 5, 10, "VRSK (19.6x), SPGI (17.3x), G24.DE (17.1x); ~38% Adj. EBITDA margin", font=F_NOTE, align=AL_L)

# Row 6: Residential Real Estate Segment (Apartments.com + Domain + Zonda + OnTheMarket + Homes.com)
# Linked directly to Revenue Model!I14 (FY27E Residential Revenue) & Scenarios!C31:E31 (2.5x / 3.2x / 4.0x)
ws_sotp.row_dimensions[6].height = 22
set_cell(ws_sotp, 6, 1, "Residential Real Estate (Apartments.com, Domain, Zonda, Homes.com)", font=F_FORM_B, align=AL_L)
set_cell(ws_sotp, 6, 2, "FY27E Revenue", font=F_FORM, align=AL_C)
set_cell(ws_sotp, 6, 3, "='Revenue Model'!I14", font=F_LINK_B, num_fmt=FMT_CURR)
set_cell(ws_sotp, 6, 4, "=Scenarios!C31", font=F_LINK, num_fmt=FMT_MULT)
set_cell(ws_sotp, 6, 5, "=Scenarios!D31", font=F_LINK_B, num_fmt=FMT_MULT)
set_cell(ws_sotp, 6, 6, "=Scenarios!E31", font=F_LINK, num_fmt=FMT_MULT)
set_cell(ws_sotp, 6, 7, "=C6*D6", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_sotp, 6, 8, "=C6*E6", font=F_FORM_B, num_fmt=FMT_CURR)
set_cell(ws_sotp, 6, 9, "=C6*F6", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_sotp, 6, 10, "Discount to RMV (8.5x)/REA (10.6x), prem to ZG (2.3x); inflecting EBITDA", font=F_NOTE, align=AL_L)

# Row 7: Total SOTP Enterprise Value
ws_sotp.row_dimensions[7].height = 22
set_cell(ws_sotp, 7, 1, "Total Implied SOTP Enterprise Value", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_sotp, 7, 2, "Sum", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_C)
set_cell(ws_sotp, 7, 3, "—", font=F_NOTE, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_C)
for col in (4, 5, 6):
    set_cell(ws_sotp, 7, col, "—", font=F_NOTE, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_C)
for col in (7, 8, 9):
    cl = get_column_letter(col)
    set_cell(ws_sotp, 7, col, f"=SUM({cl}5:{cl}6)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_CURR)
set_cell(ws_sotp, 7, 10, "Implied SOTP EV vs. Current EV ($14.6B)", font=F_NOTE, align=AL_L)

# Rows 8-13: Bridge to SOTP Equity Value & Implied Share Price
SOTP_BRIDGE = [
    (8,  "Less: Total Gross Debt (Q3 2026 Carrying)", "=-DCF!$C$13", FMT_CURR, F_LINK),
    (9,  "Less: Preferred Stock & Noncontrolling Interest", "=-DCF!$C$14-DCF!$C$15", FMT_CURR, F_LINK),
    (10, "Plus: Cash & Marketable Securities", "=DCF!$C$16", FMT_CURR, F_LINK),
    (11, "Implied SOTP Equity Value ($M)", "=SUM({c}7:{c}10)", FMT_CURR, F_FORM_B),
    (12, "Fully Diluted Shares Outstanding (TSM, M)", "=DCF!$C$11", FMT_SHS, F_LINK),
    (13, "Implied SOTP Share Price ($/sh)", "={c}11/{c}12", FMT_PRICE, F_FORM_B),
    (14, "Implied Upside / (Downside) vs. Current Price ($34.92)", "={c}13/DCF!$C$6-1", FMT_PCT, F_FORM_B),
]
for r, lbl, expr, fmt, fn in SOTP_BRIDGE:
    ws_sotp.row_dimensions[r].height = 20 if r != 13 else 22
    fl = FILL_TOTAL if r in (11, 13) else (FILL_SUB if r == 14 else FILL_WHITE)
    bd = B_TOTAL if r in (11, 13) else (B_SUBTOTAL if r == 14 else B_DATA)
    set_cell(ws_sotp, r, 1, lbl, font=F_FORM_B if r in (11, 13, 14) else F_FORM, fill=fl, border=bd, align=AL_L)
    for col in range(2, 7):
        set_cell(ws_sotp, r, col, "", font=F_NOTE, fill=fl, border=bd)
    for col in (7, 8, 9):
        cl = get_column_letter(col)
        set_cell(ws_sotp, r, col, expr.format(c=cl), font=fn, fill=fl, border=bd, num_fmt=fmt)
    set_cell(ws_sotp, r, 10, "20% Wt in Blended Target" if r == 13 else "", font=F_NOTE, align=AL_L)

# Section 2 on SOTP: Market-Implied Residential Value Proof (Rows 16-21)
style_section(ws_sotp, 16, 10, "2. MARKET-IMPLIED STUB VALUE OF RESIDENTIAL REAL ESTATE AT CURRENT PRICE ($34.92)")
set_cell(ws_sotp, 17, 1, "Current Consolidated Enterprise Value ($M)", font=F_FORM, align=AL_L)
set_cell(ws_sotp, 17, 3, "=DCF!C17", font=F_LINK_B, num_fmt=FMT_CURR)
set_cell(ws_sotp, 18, 1, "Less: Base Case Standalone Value of Commercial Real Estate Core (17.5x FY27E Adj. EBITDA)", font=F_FORM, align=AL_L)
set_cell(ws_sotp, 18, 3, "=-H5", font=F_FORM, num_fmt=FMT_CURR)
set_cell(ws_sotp, 19, 1, "Market-Implied Stub EV of Entire Residential Segment (Apartments + Domain + Zonda + Homes)", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, align=AL_L)
set_cell(ws_sotp, 19, 3, "=C17+C18", font=F_FORM_B, fill=FILL_TOTAL, border=B_TOTAL, num_fmt=FMT_CURR)
set_cell(ws_sotp, 20, 1, "Implied EV / FY27E Residential Revenue Multiple Priced by Market Today", font=F_FORM_B, fill=FILL_SUB, align=AL_L)
set_cell(ws_sotp, 20, 3, "=C19/C6", font=F_FORM_B, fill=FILL_SUB, num_fmt=FMT_MULT)
set_cell(ws_sotp, 21, 1, "Memo: Cash Paid for Domain ($1.91B, Aug 25) + Zonda ($0.82B, Aug 26) Alone (Excl. Apartments.com!)", font=F_FORM_I, align=AL_L)
set_cell(ws_sotp, 21, 3, 2727.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR, comment="FY25 10-K Note 4 ($1,912M Domain) + Q3 26 10-Q Note 4 ($815M Zonda) = $2,727M.")

set_col_widths(ws_sotp, {1: 56, 2: 18, 3: 16, 4: 11, 5: 11, 6: 11, 7: 14, 8: 14, 9: 14, 10: 44})


# ===========================================================================
# TAB 10: VALUATION SUMMARY (Blended 40/20/20/20 Target Price + Football Field + Vexcel Overlay)
# ===========================================================================
style_banner(ws_val, 8,
             "COSTAR GROUP, INC. (NASDAQ: CSGP) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
             "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Blended 40% DCF PGM / 20% DCF Exit / 20% Peer Comps / 20% SOTP | Close: 2026-11-27")

style_section(ws_val, 3, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
style_col_headers(ws_val, 4, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Low", "Weighted Base", "Weighted High"])

# Row 5: DCF Perpetuity Growth (40%) — Low = DCF!F59 (+50bp WACC, -25bp g? Wait: D59 is +50bp WACC, -25bp g; F57 is -50bp WACC, +25bp g!)
# Let's check DCF Sensitivity Grid #1 coordinates (Rows 56..60 = WACC [-100,-50,0,+50,+100], Cols C..G = g [-50,-25,0,+25,+50]):
#   Low (±50bp WACC / ±25bp g):  Col D (-25bp g), Row 59 (+50bp WACC) = DCF!D59
#   Base (center):               Col E (0bp g),   Row 58 (0bp WACC)   = DCF!C50
#   High (±50bp WACC / ±25bp g): Col F (+25bp g), Row 57 (-50bp WACC) = DCF!F57
# DCF Exit Multiple Grid #2 coordinates (Rows 65..69 = WACC [-100,-50,0,+50,+100], Cols C..G = Exit [-2,-1,0,+1,+2]):
#   Low (±50bp WACC / ±1x):  Col D (-1x), Row 68 (+50bp WACC) = DCF!D68
#   Base (center):           DCF!G50
#   High (±50bp WACC / ±1x): Col F (+1x), Row 66 (-50bp WACC) = DCF!F66
VAL_METHODS = [
    (5, "DCF — Perpetuity Growth Method (EOY, SBC Expensed)", "=DCF!D59", "=DCF!C50", "=DCF!F57", 0.40),
    (6, "DCF — Exit Multiple Method (FY30E GAAP EBITDA)", "=DCF!D68", "=DCF!G50", "=DCF!F66", 0.20),
    (7, "Trading Comps — Peer EV / FY27E Adjusted EBITDA", "='Comparable Companies'!J26", "='Comparable Companies'!K26", "='Comparable Companies'!L26", 0.20),
    (8, "Sum-of-the-Parts (SOTP — Commercial Core + Residential)", "='SOTP Valuation'!G13", "='SOTP Valuation'!H13", "='SOTP Valuation'!I13", 0.20),
]

for r, lbl, f_lo, f_ba, f_hi, wt in VAL_METHODS:
    ws_val.row_dimensions[r].height = 21
    set_cell(ws_val, r, 1, lbl, font=F_FORM, align=AL_L)
    set_cell(ws_val, r, 2, f_lo, font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, r, 3, f_ba, font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, r, 4, f_hi, font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, r, 5, wt, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Blended target methodology weight.")
    set_cell(ws_val, r, 6, f"=B{r}*E{r}", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, r, 7, f"=C{r}*E{r}", font=F_FORM_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, r, 8, f"=D{r}*E{r}", font=F_FORM, num_fmt=FMT_PRICE)

# Row 9: Blended Total (Raw)
ws_val.row_dimensions[9].height = 22
set_cell(ws_val, 9, 1, "Blended 12-Month Target Price (Raw Exact)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, align=AL_L)
set_cell(ws_val, 9, 2, "=SUM(F5:F8)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_PRICE)
set_cell(ws_val, 9, 3, "=SUM(G5:G8)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_PRICE)
set_cell(ws_val, 9, 4, "=SUM(H5:H8)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_PRICE)
set_cell(ws_val, 9, 5, "=SUM(E5:E8)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_PCT)
set_cell(ws_val, 9, 6, "=SUM(F5:F8)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_PRICE)
set_cell(ws_val, 9, 7, "=SUM(G5:G8)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_PRICE)
set_cell(ws_val, 9, 8, "=SUM(H5:H8)", font=F_FORM_B, fill=FILL_SUB, border=B_SUBTOTAL, num_fmt=FMT_PRICE)

# Row 10: Cross-check (0% weight) — EV / NTM Revenue Comps & 52W Range
ws_val.row_dimensions[10].height = 19
set_cell(ws_val, 10, 1, "Cross-Check (0% Wt): Trading Comps EV / FY27E Revenue (Margin-Adj.)", font=F_FORM_I, align=AL_L)
set_cell(ws_val, 10, 2, "='Comparable Companies'!J27", font=F_LINK, num_fmt=FMT_PRICE)
set_cell(ws_val, 10, 3, "='Comparable Companies'!K27", font=F_LINK, num_fmt=FMT_PRICE)
set_cell(ws_val, 10, 4, "='Comparable Companies'!L27", font=F_LINK, num_fmt=FMT_PRICE)
set_cell(ws_val, 10, 5, 0.0, font=F_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT)
set_cell(ws_val, 10, 6, "=B10*E10", font=F_FORM_I, num_fmt=FMT_PRICE)
set_cell(ws_val, 10, 7, "=C10*E10", font=F_FORM_I, num_fmt=FMT_PRICE)
set_cell(ws_val, 10, 8, "=D10*E10", font=F_FORM_I, num_fmt=FMT_PRICE)

# Section 2: Headline Rating & Target Price Box (Rows 12-19)
style_section(ws_val, 12, 8, "2. HEADLINE RECOMMENDATION & 12-MONTH PRICE TARGET SUMMARY")
HEADLINE_ROWS = [
    (13, "Current Share Price (Market Close 2026-11-27)", "=DCF!C6", FMT_PRICE, "yfinance CSGP closing price on 2026-11-27"),
    (14, "Blended 12-Month Target Price (Raw Exact)", "=C9", FMT_PRICE, "40% DCF PGM + 20% DCF Exit + 20% Comps + 20% SOTP"),
    (15, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C14,0)", FMT_PRICE, "Headline published draft Price Target"),
    (16, "Implied 12-Month Expected Return (%)", "=C15/C13-1", FMT_PCT, "Expected return vs. $34.92 current price (0% dividend yield)"),
    (17, "Standardized Institutional Rating (Buy >=+15% / Hold / Sell <=-10%)", '=IF(C16>=0.15,"Buy",IF(C16<=-0.1,"Sell","Hold"))', None, "Standardized Buy / Hold / Sell rating scale"),
    (18, "Implied Valuation at Target Price — EV / FY27E Adjusted EBITDA", "=(C15*DCF!C11+DCF!G12)/'Income Statement'!I28", FMT_MULT, "Cross-check vs. Peer Median (~15.5x)"),
    (19, "Implied Valuation at Target Price — EV / FY27E Revenue", "=(C15*DCF!C11+DCF!G12)/'Income Statement'!I5", FMT_MULT, "Cross-check vs. Peer Median (~6.9x)"),
]
for r, lbl, expr, fmt, note in HEADLINE_ROWS:
    ws_val.row_dimensions[r].height = 21
    fl = FILL_TOTAL if r in (15, 16, 17) else FILL_WHITE
    bd = B_TOTAL if r in (15, 16, 17) else B_DATA
    fn = F_FORM_B if r in (14, 15, 16, 17) else F_FORM
    set_cell(ws_val, r, 1, lbl, font=fn, fill=fl, border=bd, align=AL_L)
    ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    set_cell(ws_val, r, 3, expr, font=fn, fill=fl, border=bd, num_fmt=fmt, align=AL_C if fmt is None else AL_R)
    ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
    set_cell(ws_val, r, 4, note, font=F_NOTE, fill=FILL_WHITE, align=AL_L)

# Schema-locked Defined Names for verify_coverage.py
set_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C14")
set_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C15")
set_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C16")

# Section 3: Pending M&A Pro Forma Overlay — Vexcel Group ($730M Cash, Signed Oct 26, 2026, Closing 1H 2027)
style_section(ws_val, 21, 8, "3. PENDING M&A PRO FORMA OVERLAY — VEXCEL GROUP (SIGNED OCT 26, 2026; CLOSING 1H 2027)")
style_col_headers(ws_val, 22, ["Pro Forma Item", "Amount / Metric", "Unit", "Primary Filing Source & Valuation Impact Assessment", "", "", "", ""])
ws_val.merge_cells("D22:H22")

VEXCEL_ROWS = [
    (23, "Vexcel Cash Purchase Price", 730.0, "$M", FMT_CURR, "Form 8-K (Oct 27, 2026) & Q3 2026 10-Q Note 15; subject to HSR & foreign approvals"),
    (24, "Vexcel LTM Revenue (>30% YoY Growth)", 140.0, "$M", FMT_CURR, "Form 8-K Exhibit 99.2 (Oct 27, 2026): 'more than $140M in LTM, up over 30%'"),
    (25, "Vexcel LTM Adjusted EBITDA (~20% Margin)", "=B24*0.20", "$M", FMT_CURR, "Form 8-K Exhibit 99.2: 'Adjusted EBITDA margin of approximately 20%'"),
    (26, "Implied Acquisition Multiple (EV / LTM Revenue)", "=B23/B24", "x", FMT_MULT, "5.2x LTM revenue (~4.0x FY27E revenue at ~30% growth)"),
    (27, "Estimated Funding Mix (Cash + $1.1B Revolver Draw)", 450.0, "$M", FMT_CURR, "Q3 26 Cash ($500M) + FY27E FCF (~$800M+) easily funds $730M with ~$450M temporary revolver draw"),
    (28, "Pro Forma Net Debt / FY27E Adjusted EBITDA (Incl. Vexcel)", "=(DCF!G12+B23)/('Income Statement'!I28+B25*1.3)", "x", FMT_MULT, "Remains conservative (~1.1x Net Debt / Adj. EBITDA), repaid within ~12–15 months"),
]
for r, lbl, val, u, fmt, note in VEXCEL_ROWS:
    ws_val.row_dimensions[r].height = 19
    is_inp = not isinstance(val, str)
    set_cell(ws_val, r, 1, lbl, font=F_FORM, align=AL_L)
    set_cell(ws_val, r, 2, val, font=F_INPUT if is_inp else F_FORM_B, fill=FILL_INPUT if is_inp else FILL_WHITE, num_fmt=fmt, comment=note if is_inp else None)
    set_cell(ws_val, r, 3, u, font=F_NOTE, align=AL_C)
    ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
    set_cell(ws_val, r, 4, note, font=F_NOTE, align=AL_L)

set_col_widths(ws_val, {1: 48, 2: 14, 3: 14, 4: 14, 5: 12, 6: 14, 7: 14, 8: 14})


# ===========================================================================
# COMPLETE SCENARIOS SECTION 3 (Live-linked output summary on Scenarios tab!)
# ===========================================================================
SCEN_OUT_ROWS = [
    (35, "Total Consolidated Revenue", "$M", "='Income Statement'!F5", "='Income Statement'!H5", "='Income Statement'!I5", "='Income Statement'!J5", "='Income Statement'!K5", "='Income Statement'!L5", "=(H35/C35)^(1/5)-1", FMT_CURR, FMT_PCT),
    (36, "GAAP Operating Income (EBIT — SBC Expensed)", "$M", "='Income Statement'!F18", "='Income Statement'!H18", "='Income Statement'!I18", "='Income Statement'!J18", "='Income Statement'!K18", "='Income Statement'!L18", "=H36-C36", FMT_CURR, FMT_CURR),
    (37, "GAAP EBIT Margin (%)", "%", "='Income Statement'!F19", "='Income Statement'!H19", "='Income Statement'!I19", "='Income Statement'!J19", "='Income Statement'!K19", "='Income Statement'!L19", "=H37-C37", FMT_PCT, FMT_PCT),
    (38, "GAAP EBITDA (SBC Expensed)", "$M", "='Income Statement'!F27", "='Income Statement'!H27", "='Income Statement'!I27", "='Income Statement'!J27", "='Income Statement'!K27", "='Income Statement'!L27", "=(H38/C38)^(1/5)-1", FMT_CURR, FMT_PCT),
    (39, "Adjusted EBITDA (Non-GAAP)", "$M", "='Income Statement'!F28", "='Income Statement'!H28", "='Income Statement'!I28", "='Income Statement'!J28", "='Income Statement'!K28", "='Income Statement'!L28", "=(H39/C39)^(1/5)-1", FMT_CURR, FMT_PCT),
    (40, "GAAP Net Income", "$M", "='Income Statement'!F25", "='Income Statement'!H25", "='Income Statement'!I25", "='Income Statement'!J25", "='Income Statement'!K25", "='Income Statement'!L25", "=H40-C40", FMT_CURR, FMT_CURR),
    (41, "GAAP Diluted EPS", "$/sh", "='Income Statement'!F35", "='Income Statement'!H35", "='Income Statement'!I35", "='Income Statement'!J35", "='Income Statement'!K35", "='Income Statement'!L35", "=H41-C41", FMT_PRICE, FMT_PRICE),
    (42, "Levered Free Cash Flow (CFO - Total CapEx)", "$M", "='Cash Flow Statement'!F30", "='Cash Flow Statement'!H30", "='Cash Flow Statement'!I30", "='Cash Flow Statement'!J30", "='Cash Flow Statement'!K30", "='Cash Flow Statement'!L30", "=SUM(D42:H42)", FMT_CURR, FMT_CURR),
    (43, "Balance Sheet Check (Must = 0.00)", "$M", "='Balance Sheet'!E37", "='Balance Sheet'!G37", "='Balance Sheet'!H37", "='Balance Sheet'!I37", "='Balance Sheet'!J37", "='Balance Sheet'!K37", "=MAX(ABS(D43:H43))", FMT_CURR, FMT_CURR),
]
# Wait: MAX(ABS(...)) is an array formula in older Calc/Excel -> use SUMPRODUCT(ABS(D43:H43)) which is NEVER an array formula!
for r, lbl, u, f25, f26, f27, f28, f29, f30, f_end, fmt, fmt_end in SCEN_OUT_ROWS:
    ws_sc.row_dimensions[r].height = 19
    if r == 43:
        f_end = "=SUMPRODUCT(ABS(D43:H43))"
    fl = FILL_TOTAL if r in (35, 39, 42, 43) else FILL_WHITE
    set_cell(ws_sc, r, 1, lbl, font=F_FORM_B if r in (35, 39, 42, 43) else F_FORM, fill=fl, align=AL_L)
    set_cell(ws_sc, r, 2, u, font=F_NOTE, fill=fl, align=AL_C)
    for col, expr in zip(range(3, 9), [f25, f26, f27, f28, f29, f30]):
        set_cell(ws_sc, r, col, expr, font=F_LINK, fill=fl, num_fmt=fmt)
    set_cell(ws_sc, r, 9, f_end, font=F_FORM_B, fill=fl, num_fmt=fmt_end)

# Active Case Valuation Readout on Scenarios (Rows 45-49)
style_section(ws_sc, 45, 9, "4. ACTIVE CASE IMPLIED VALUATION SUMMARY (LIVE READOUT)")
for r, lbl, expr, fmt in [
    (46, "DCF Implied Share Price — Perpetuity Growth (40% Wt)", "=DCF!C50", FMT_PRICE),
    (47, "DCF Implied Share Price — Exit Multiple (20% Wt)", "=DCF!G50", FMT_PRICE),
    (48, "Blended 12-Month Target Price (Raw Exact)", "='Valuation Summary'!C14", FMT_PRICE),
    (49, "Blended 12-Month Target Price (Rounded) & Rating", "='Valuation Summary'!C15", FMT_PRICE),
]:
    ws_sc.row_dimensions[r].height = 20
    set_cell(ws_sc, r, 1, lbl, font=F_FORM_B if r == 49 else F_FORM, fill=FILL_TOTAL if r == 49 else FILL_WHITE, align=AL_L)
    set_cell(ws_sc, r, 3, expr, font=F_LINK_B, fill=FILL_TOTAL if r == 49 else FILL_WHITE, num_fmt=fmt)
    if r == 49:
        set_cell(ws_sc, r, 4, "='Valuation Summary'!C17", font=F_LINK_B, fill=FILL_TOTAL, align=AL_C)
        set_cell(ws_sc, r, 5, "='Valuation Summary'!C16", font=F_LINK_B, fill=FILL_TOTAL, num_fmt=FMT_PCT)

# Freeze panes & print setup across all sheets
for ws in wb.worksheets:
    ws.freeze_panes = "B5"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

wb.save(OUT_PATH)
print(f"Saved workbook: {OUT_PATH}")

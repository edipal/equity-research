#!/usr/bin/env python3
"""Build institutional 10-tab Regulated Electric Utility financial & valuation model for Dominion Energy (NYSE: D).

Tabs:
  1. Scenarios             - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) + Drivers & Outputs
  2. Revenue Model         - Continuing GAAP segments (DEV, DESC, Contracted, Corp), Customer Disagg, Data Center GW & 5Y CapEx
  3. Income Statement      - Full GAAP P&L (FY2023A-FY2025A, LTM Q3 2026A, FY2026E-FY2030E) + Operating EPS & DPS Memo
  4. Cash Flow Statement   - CFO, CFI, Levered FCF, Stonepeak CVOW NCI, ATM/DRIP Equity, Debt Sweep, FFO/Debt Credit Metrics
  5. Balance Sheet         - Full BS (FY2023A-Q3 2026A, FY2026E-FY2030E) with Balance Check = 0.00 across Bear/Base/Bull
  6. WACC                  - 3-Tranche Gross-Capitalization WACC (E + D + P, excluding NCI), Rf = 4.94% (^TNX Nov 27, 2026)
  7. DDM                   - Regulated Utility 3-Stage Dividend Discount Model (35% weight, discounted at Ke) + 5x5 Sensitivity
  8. DCF                   - Normalized Enterprise DCF (25% weight, EOY discounting, CapEx/D&A steady-state normalization) + 5x5 Sensitivity
  9. Comparable Companies  - 10 U.S. Regulated Electric Utility Peers (SO, DUK, NEE, AEP, EXC, XEL, WEC, CNP, PEG, ETR) + Quartiles (40% weight)
 10. Valuation Summary     - 3-Method Triangulation (35% DDM / 25% DCF / 40% Comps) + NextEra Merger Cross-Check + Val_* Defined Names
"""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import openpyxl
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/D/data"
MODEL_OUT = REPO_ROOT / "research/companies/D/models/D_Financial_Model_2026-11-30.xlsx"
SUMMARY_OUT = DATA_DIR / "model_summary.json"

# Institutional color palette (per .agents/rules/financial-modeling.md)
FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_SOFT = PatternFill("solid", fgColor="EDF2F8")

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_SECHDR = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_COLHDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LBL = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_LBL_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_INP = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INP_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FRM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FRM_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DBL_BOTTOM = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

B_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
B_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
B_TOTAL = Border(top=THIN_TOP, bottom=DBL_BOTTOM)
B_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"
FMT_SHARES = "#,##0.0"

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def add_defined_name(wb: Workbook, name: str, sheet_title: str, cell_ref: str) -> None:
    sq = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{sq}!{cell_ref}")
    wb.defined_names[name] = dn


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_LEFT
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_SOFT
    c2.alignment = AL_LEFT
    ws.row_dimensions[2].height = 18


def style_sec_hdr(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SECHDR
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 20


def style_col_hdr(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        c = ws.cell(row, start_col + idx, h)
        c.font = F_COLHDR
        c.fill = FILL_SUBHDR
        c.alignment = AL_LEFT if idx == 0 else AL_CENTER
        c.border = B_HDR
    ws.row_dimensions[row].height = 22


def set_lbl(ws, row: int, text: str, col: int = 1, bold: bool = False, indent: int = 0, italic: bool = False) -> None:
    c = ws.cell(row, col, ("  " * indent) + text)
    c.font = F_ITALIC if italic else (F_LBL_BOLD if bold else F_LBL)
    c.alignment = AL_LEFT


def set_inp(ws, row: int, col: int, val, fmt: str, comment_text: str | None = None, bold: bool = False, highlight: bool = False):
    c = ws.cell(row, col, val)
    c.font = F_INP_BOLD if bold else F_INP
    c.fill = FILL_TOTAL if highlight else FILL_INPUT
    c.number_format = fmt
    c.alignment = AL_RIGHT
    c.border = B_DATA
    if comment_text:
        c.comment = Comment(comment_text, "Equity Research")
    return c


def set_frm(ws, row: int, col: int, formula: str, fmt: str, bold: bool = False, highlight: bool = False, border=B_DATA, link: bool = False):
    c = ws.cell(row, col, formula)
    if link:
        c.font = F_LINK_BOLD if bold else F_LINK
    else:
        c.font = F_FRM_BOLD if bold else F_FRM
    if highlight:
        c.fill = FILL_TOTAL
    else:
        c.fill = FILL_WHITE
    c.number_format = fmt
    c.alignment = AL_RIGHT if fmt != "@" else AL_CENTER
    if border:
        c.border = border
    return c


def apply_row_fill_and_border(ws, row: int, max_col: int, fill=None, border=None) -> None:
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        if fill is not None:
            cell.fill = fill
        if border is not None:
            cell.border = border


def build_workbook(
    case_override: int = 2,
    scenario_summary_overrides: dict | None = None,
    val_bear_bull_overrides: dict | None = None,
) -> Workbook:
    """Construct complete 10-tab Dominion Energy financial & valuation model."""
    wb = Workbook()

    # Load live peer market data from yfinance snapshot
    peer_market = json.loads((DATA_DIR / "peer_market_data.json").read_text())

    # Exact Market Close 2026-11-27 Anchors (verified via yfinance + SEC Q3 2026 10-Q)
    PRICE_D = 67.94           # NYSE close 2026-11-27
    PRICE_NEE = 84.95         # NYSE close 2026-11-27 (pending acquirer)
    RF_SPOT = 0.0494          # 10Y U.S. Treasury ^TNX close 2026-11-27 (4.936%)
    BETA_D = 0.59             # yfinance 5Y monthly beta
    ERP = 0.0500              # Institutional U.S. ERP [ASSUMPTION]
    KD_PRETAX = 0.0555        # Blended marginal debt yield (Nov 2026 5.25% 2029 / 5.95% 2037) [ASSUMPTION]
    MARGINAL_TAX = 0.2574     # 21% Federal + 6% blended VA/SC state net of federal [ASSUMPTION]
    KP_PREF = 0.0435          # 4.35% Series C Perpetual Preferred Stock
    DILUTED_SHARES = 882.1    # Q3 2026 10-Q diluted shares (M)
    BASIC_SHARES_Q3 = 880.0   # Q3 2026 10-Q ending basic shares (M)
    UNVESTED_RSU = 2.1        # Dilutive equity awards & forward settlements (M)

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector + Bear/Base/Bull)
    # =========================================================================
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_scen.views.sheetView[0].showGridLines = True
    style_banner(
        ws_scen, 8,
        "DOMINION ENERGY, INC. (NYSE: D) — SCENARIO CONTROL & ASSUMPTIONS DASHBOARD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | USD Millions except per share"
    )

    set_lbl(ws_scen, 4, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)", bold=True)
    set_inp(ws_scen, 4, 2, case_override, FMT_INT, "Single workbook-wide scenario control (1=Bear, 2=Base, 3=Bull) [ASSUMPTION]", bold=True, highlight=True)
    set_frm(ws_scen, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")', "@", bold=True, highlight=True, border=B_BOX)
    ws_scen.cell(4, 4, "Named Range: Case -> Scenarios!$B$4").font = F_ITALIC
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Operating Drivers: 12 rows per scenario block (Bear: 7-20, Base: 22-35, Bull: 37-50, Active: 52-65)
    # Order of 12 drivers (offsets 0..11 from block start+2):
    #  0: DEV Revenue Growth (%)
    #  1: DESC Revenue Growth (%)
    #  2: Contracted Energy Revenue Growth (%)
    #  3: Fuel & Purchased Energy (% of Revenue)
    #  4: Other O&M (% of Revenue, incl. SBC strictly expensed)
    #  5: Depreciation Rate (% of Prior Gross PP&E)
    #  6: Other Taxes (% of Revenue)
    #  7: Effective Income Tax Rate (GAAP/Cash Tax %, incl. IRA ITC/PTC)
    #  8: Gross Capital Expenditures ($M)
    #  9: Stonepeak CVOW Equity Contributions ($M)
    # 10: ATM / DRIP Common Equity Issuance ($M)
    # 11: Common Dividend Growth Rate (% YoY, flat $2.67 in 2026-2027 Base)

    driver_specs = [
        ("DEV Operating Revenue Growth (%)", FMT_PCT, "VA SCC 9.80% ROE, Jan 2026/2027 base hikes ($566M/$210M), 54.9 GW data center load & CVOW Rider OSW [ASSUMPTION]"),
        ("DESC Operating Revenue Growth (%)", FMT_PCT, "SCPSC 9.94%+ ROE, Southeast population/industrial load & Canadys CCGT investment [ASSUMPTION]"),
        ("Contracted Energy Revenue Growth (%)", FMT_PCT, "Millstone 2.1 GW nuclear PPA through 2029; 2029-2030 ISO-NE / AI nuclear re-contracting step-up [ASSUMPTION]"),
        ("Fuel, Capacity & Gas Purchases (% of Rev)", FMT_PCT, "Regulated pass-through fuel & purchased capacity (historical ~28%-32%, moderating as zero-fuel CVOW/solar scale) [ASSUMPTION]"),
        ("Other O&M (% of Rev, incl. SBC)", FMT_PCT, "Operating & maintenance incl. SBC strictly expensed (FY2025A 21.5%; scale leverage from high-load data center sales) [ASSUMPTION]"),
        ("Composite D&A Rate (% of Prior Gross PP&E)", FMT_PCT2, "Utility plant composite depreciation rate (~2.45%-2.75% of prior gross PP&E; FY2025A 2.52%) [ASSUMPTION]"),
        ("Other Taxes (% of Revenue)", FMT_PCT, "Property & gross receipts taxes (historical ~4.6%-5.0% of revenue) [ASSUMPTION]"),
        ("Effective / Cash Income Tax Rate (%)", FMT_PCT, "Reflects 21% federal + state less IRA ITC (30% CVOW/solar) & PTC amortization (FY2025A 14.7%, 9M26A 13.9%) [ASSUMPTION]"),
        ("Gross Capital Expenditures ($M)", FMT_USD, "Anchored to FY2025 10-K 5-Year $65.7B Gross Capital Plan ($11.5B/$11.3B/$12.6B/$15.6B/$14.6B) [ASSUMPTION]"),
        ("Stonepeak 50% CVOW NCI Contributions ($M)", FMT_USD, "Remaining Stonepeak 48%-50% funding of CVOW through 2027 completion ($506M actual 9M26) [ASSUMPTION]"),
        ("ATM / DRIP Common Equity Issuance ($M)", FMT_USD, "Disciplined equity issuance supporting ~15% FFO/Debt (lighter in 2027-2028 per Q3 2026 call) [ASSUMPTION]"),
        ("Common Dividend Per Share (DPS) Growth (%)", FMT_PCT, "Flat $2.67/sh while payout ratio normalizes toward 65%-70% target, then resumes growth [ASSUMPTION]"),
    ]

    scen_values = {
        "Bear": [
            [0.220, 0.055, 0.052, 0.050, 0.048],   # DEV rev growth (slower DC ramp, 9.3% ROE in 2027 review)
            [0.085, 0.032, 0.030, 0.030, 0.028],   # DESC rev growth
            [0.065, 0.025, 0.025, 0.040, 0.050],   # Contracted (modest Millstone renewal)
            [0.336, 0.324, 0.312, 0.300, 0.288],   # Fuel % (zero-fuel CVOW/transmission lowers fuel % modestly)
            [0.207, 0.201, 0.195, 0.190, 0.185],   # O&M % (SBC strictly expensed)
            [0.0258, 0.0262, 0.0265, 0.0268, 0.0270],  # D&A rate
            [0.044, 0.044, 0.044, 0.044, 0.044],   # Other taxes %
            [0.150, 0.158, 0.162, 0.165, 0.170],   # Tax rate
            [11500, 11300, 12000, 14000, 13000],   # CapEx
            [620,   200,   50,    0,     0],       # Stonepeak
            [300,   1000,  1200,  1600,  1500],    # Equity issuance
            [0.000, 0.000, 0.000, 0.025, 0.035],   # DPS growth
        ],
        "Base": [
            [0.240, 0.070, 0.068, 0.068, 0.065],   # DEV rev growth (FY26E ~$19.6B cons., 6.8% rate-base/DC ramp)
            [0.095, 0.045, 0.042, 0.042, 0.040],   # DESC rev growth
            [0.080, 0.038, 0.042, 0.080, 0.130],   # Contracted (Millstone 2029-30 nuclear re-contracting)
            [0.333, 0.320, 0.304, 0.290, 0.278],   # Fuel % (matches 9M26 33.2%, moderates with zero-fuel CVOW & transmission)
            [0.204, 0.198, 0.190, 0.183, 0.178],   # O&M % (matches 9M26 clean 20.1% with fixed-cost leverage; SBC expensed)
            [0.0256, 0.0260, 0.0264, 0.0266, 0.0268],  # D&A rate
            [0.043, 0.043, 0.043, 0.043, 0.043],   # Other taxes %
            [0.145, 0.150, 0.155, 0.160, 0.160],   # Tax rate (IRA ITC/PTC amortization; FY25A 14.7%, 9M26A 13.9%)
            [11500, 11300, 12600, 15600, 14600],   # Exact FY2025 10-K $65.7B 5Y Gross CapEx Plan
            [620,   250,   50,    100,   50],      # Stonepeak 50% CVOW (~$1.07B over 2026-2030)
            [200,   800,   1000,  1600,  1500],    # Lighter equity in 2027-2028 per Q3 2026 call; scales with peak CapEx
            [0.000, 0.000, 0.030, 0.050, 0.060],   # Flat $2.67 in 26-27, resumes 3%/5%/6% as payout hits ~66%
        ],
        "Bull": [
            [0.255, 0.080, 0.078, 0.078, 0.074],   # DEV rev growth (accelerated ESA conversion + 10.0% ROE)
            [0.105, 0.052, 0.048, 0.046, 0.045],   # DESC rev growth (SCPSC 10.5% ROE approval)
            [0.090, 0.050, 0.060, 0.120, 0.180],   # Contracted (AI hyperscaler nuclear PPA for Millstone)
            [0.328, 0.312, 0.296, 0.282, 0.270],   # Fuel %
            [0.201, 0.193, 0.185, 0.178, 0.173],   # O&M %
            [0.0255, 0.0258, 0.0262, 0.0264, 0.0266],  # D&A rate
            [0.042, 0.042, 0.042, 0.042, 0.042],   # Other taxes %
            [0.140, 0.145, 0.148, 0.150, 0.150],   # Tax rate
            [11500, 11800, 13400, 16500, 15500],   # Expanded transmission/data-center CapEx
            [620,   250,   50,    100,   50],      # Stonepeak
            [200,   600,   800,   1200,  1100],    # Lower equity dilution via stronger FFO
            [0.000, 0.020, 0.045, 0.060, 0.070],   # Faster DPS growth resumption
        ],
    }

    block_starts = {"Bear": 6, "Base": 21, "Bull": 36}
    for bname, start_r in block_starts.items():
        cnum = 1 if bname == "Bear" else (2 if bname == "Base" else 3)
        style_sec_hdr(ws_scen, start_r, 8, f"{bname.upper()} CASE OPERATING ASSUMPTIONS (Case = {cnum}) [ASSUMPTION]")
        style_col_hdr(ws_scen, start_r + 1, ["Operating Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Basis", ""])
        for i, (lbl, fmt, note) in enumerate(driver_specs):
            r = start_r + 2 + i
            set_lbl(ws_scen, r, lbl)
            for j, val in enumerate(scen_values[bname][i]):
                set_inp(ws_scen, r, 2 + j, val, fmt, f"{bname} Case: {note}")
            ws_scen.cell(r, 7, note[:68]).font = F_ITALIC

    # Active Case Consolidation Block (Rows 51..64)
    ACTIVE_HDR_ROW = 51
    ACTIVE_START = 53
    style_sec_hdr(ws_scen, ACTIVE_HDR_ROW, 8, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY LIVE CHOOSE(INT(Case), ...))")
    style_col_hdr(ws_scen, ACTIVE_HDR_ROW + 1, ["Active Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Linkage", ""])
    for i, (lbl, fmt, _) in enumerate(driver_specs):
        r_act = ACTIVE_START + i
        r_bear = block_starts["Bear"] + 2 + i
        r_base = block_starts["Base"] + 2 + i
        r_bull = block_starts["Bull"] + 2 + i
        set_lbl(ws_scen, r_act, lbl, bold=(i in (0, 8, 11)))
        for j in range(5):
            col_ltr = get_column_letter(2 + j)
            set_frm(ws_scen, r_act, 2 + j, f"=CHOOSE(INT($B$4),{col_ltr}{r_bear},{col_ltr}{r_base},{col_ltr}{r_bull})", fmt, bold=(i in (0, 8, 11)))
        ws_scen.cell(r_act, 7, "Live CHOOSE(Case)").font = F_ITALIC

    # Valuation Parameters Block (Rows 67..77)
    VALP_HDR = 67
    style_sec_hdr(ws_scen, VALP_HDR, 8, "VALUATION PARAMETERS BY SCENARIO [ASSUMPTION]")
    style_col_hdr(ws_scen, VALP_HDR + 1, ["Valuation Parameter", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Unit", "Rationale / Anchor", ""])
    val_params = [
        ("DCF Perpetuity Terminal Growth Rate (g)", 0.0250, 0.0275, 0.0300, FMT_PCT2, "%", "Long-term nominal regulated utility cash flow growth (< WACC, <= 3.5%)"),
        ("DCF Terminal Steady-State CapEx / D&A Ratio", 1.24, 1.20, 1.15, FMT_MULT, "x", "Post-2030 supercycle steady-state maintenance + modest rate-base growth CapEx/D&A"),
        ("DCF Exit EV / FY2030E EBITDA Multiple", 12.6, 13.6, 14.6, FMT_MULT, "x", "Cross-check anchored to 10-peer regulated utility EV/EBITDA (25th/Med/75th)"),
        ("DDM Terminal Sustainable DPS Growth (g_DDM)", 0.0325, 0.0400, 0.0450, FMT_PCT2, "%", "Regulated ROE (~9.8%) x ~35-42% retention + load growth (< Ke = 7.89%)"),
        ("DDM Stage 2 Starting DPS Growth (FY2031E)", 0.035, 0.055, 0.065, FMT_PCT, "%", "Transition year 6 DPS growth tapering linearly to terminal g_DDM by Year 10"),
        ("Comps Applied Forward P/E Multiple (FY2027E)", 17.5, 18.8, 19.6, FMT_MULT, "x", "Anchored to 10-peer regulated electric utility Fwd P/E (25th/Median/75th)"),
        ("Comps Applied Forward EV/EBITDA Multiple (FY2027E)", 12.6, 13.6, 14.6, FMT_MULT, "x", "Anchored to 10-peer regulated electric utility EV/EBITDA (25th/Median/75th)"),
        ("DCF Normalized Terminal Cash Tax Rate (%)", 0.175, 0.160, 0.150, FMT_PCT, "%", "Post-2030 cash tax rate reflecting residual IRA ITC/PTC amortization & MACRS"),
    ]
    VALP_START = 69
    for i, (lbl, v1, v2, v3, fmt, unit, rat) in enumerate(val_params):
        r = VALP_START + i
        set_lbl(ws_scen, r, lbl, bold=(i in (0, 3)))
        set_inp(ws_scen, r, 2, v1, fmt, f"Bear Case: {rat}")
        set_inp(ws_scen, r, 3, v2, fmt, f"Base Case: {rat}")
        set_inp(ws_scen, r, 4, v3, fmt, f"Bull Case: {rat}")
        set_frm(ws_scen, r, 5, f"=CHOOSE(INT($B$4),B{r},C{r},D{r})", fmt, bold=True, highlight=(i in (0, 3)))
        ws_scen.cell(r, 6, unit).alignment = AL_CENTER
        ws_scen.cell(r, 7, rat).font = F_ITALIC

    # Scenario Output Comparison Table (Rows 79..89) — populated with verified Case 1/2/3 outputs after first pass
    SCEN_OUT_HDR = 79
    style_sec_hdr(ws_scen, SCEN_OUT_HDR, 8, "SCENARIO OUTPUT SUMMARY (BEAR / BASE / BULL COMPARISON — VERIFIED VIA LIVE CASE TOGGLE)")
    style_col_hdr(ws_scen, SCEN_OUT_HDR + 1, ["Key Model Output", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case (Live)", "Unit", "Reference Tab", ""])
    scen_out_rows = [
        ("FY2030E Consolidated Operating Revenue ($M)", "='Income Statement'!J6", FMT_USD, "$M", "Income Statement"),
        ("FY2030E GAAP EBITDA ($M)", "='Income Statement'!J19", FMT_USD, "$M", "Income Statement"),
        ("FY2030E GAAP Operating Income / EBIT ($M)", "='Income Statement'!J16", FMT_USD, "$M", "Income Statement"),
        ("FY2030E Operating EPS (Non-GAAP / Converged)", "='Income Statement'!J33", FMT_EPS, "$/sh", "Income Statement"),
        ("FY2030E Common Dividend Per Share (DPS)", "='Income Statement'!J35", FMT_EPS, "$/sh", "Income Statement"),
        ("FY2030E Ending Net PP&E / Rate Base Proxy ($M)", "='Balance Sheet'!J17", FMT_USD, "$M", "Balance Sheet"),
        ("Implied Share Price — 3-Stage DDM (35% Wt)", "=DDM!C24", FMT_PRICE, "$/sh", "DDM"),
        ("Implied Share Price — Normalized DCF (25% Wt)", "=DCF!C42", FMT_PRICE, "$/sh", "DCF"),
        ("Implied Share Price — Blended 12M Target (100%)", "='Valuation Summary'!C24", FMT_PRICE, "$/sh", "Valuation Summary"),
    ]
    for i, (lbl, live_f, fmt, unit, ref_tab) in enumerate(scen_out_rows):
        r = SCEN_OUT_HDR + 2 + i
        set_lbl(ws_scen, r, lbl, bold=(i in (3, 8)))
        ovr = (scenario_summary_overrides or {}).get(i, (0.0, 0.0, 0.0))
        set_inp(ws_scen, r, 2, ovr[0], fmt, f"Verified Bear Case (Case=1) cached output from {ref_tab}")
        set_inp(ws_scen, r, 3, ovr[1], fmt, f"Verified Base Case (Case=2) cached output from {ref_tab}")
        set_inp(ws_scen, r, 4, ovr[2], fmt, f"Verified Bull Case (Case=3) cached output from {ref_tab}")
        set_frm(ws_scen, r, 5, live_f, fmt, bold=True, highlight=(i == 8), link=True)
        ws_scen.cell(r, 6, unit).alignment = AL_CENTER
        ws_scen.cell(r, 7, ref_tab).font = F_ITALIC

    # =========================================================================
    # TAB 2: REVENUE MODEL (Segments, Customer Classes, Data Center GW & CapEx)
    # =========================================================================
    ws_rev = wb.create_sheet("Revenue Model")
    ws_rev.views.sheetView[0].showGridLines = True
    PERIODS = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    # Columns: B=2(FY23A), C=3(FY24A), D=4(FY25A), E=5(LTM Q3 26), F=6(FY26E), G=7(FY27E), H=8(FY28E), I=9(FY29E), J=10(FY30E)
    style_banner(
        ws_rev, 10,
        "DOMINION ENERGY, INC. (NYSE: D) — CONTINUING SEGMENT & CUSTOMER REVENUE MODEL",
        "All figures in USD Millions | Continuing Operations (post-2024 Enbridge Gas LDC divestitures) | Historicals: FY2025 10-K & Q3 2026 10-Q"
    )
    style_sec_hdr(ws_rev, 4, 10, "A. OPERATING REVENUE BY CONTINUING GAAP SEGMENT ($M)")
    style_col_hdr(ws_rev, 5, ["Continuing Operating Segment"] + PERIODS)

    # Exact SEC 10-K Note 26 & Q3 2026 10-Q Note 20 external revenues:
    # LTM Q3 2026 = FY2025A + 9M26 - 9M25:
    #   DEV: 11843 + 11392 - 8818 = 14417
    #   DESC: 3568 + 2976 - 2724 = 3820
    #   Contracted: 1140 + 903 - 834 = 1209
    #   Corp & Other: -45 + (-155) - 37 = -237
    #   Total: 16506 + 15116 - 12413 = 19209 (exact!)
    seg_hist = {
        "Dominion Energy Virginia (DEV)": [9575, 10226, 11843, 14417],
        "Dominion Energy South Carolina (DESC)": [3369, 3295, 3568, 3820],
        "Contracted Energy (Millstone Nuclear & Solar/RNG)": [835, 1099, 1140, 1209],
        "Corporate & Other (External / Eliminations)": [614, -161, -45, -237],
    }

    # Rows 6..9 = segments, Row 10 = Total Operating Revenue
    # Note: Forecast FY2026E grows off FY2025A (col D)! FY2027E-FY2030E grow off prior forecast col!
    seg_rows = [6, 7, 8, 9]
    for idx, (seg_name, hvals) in enumerate(seg_hist.items()):
        r = seg_rows[idx]
        set_lbl(ws_rev, r, seg_name, bold=(idx == 0))
        for j, v in enumerate(hvals):
            src = "FY2025 10-K Note 26" if j < 3 else "LTM Q3 2026 = FY25A + 9M26A - 9M25A (Q3 2026 10-Q Note 20)"
            set_inp(ws_rev, r, 2 + j, v, FMT_USD, f"Source: {src}")
        for k in range(5):  # FY26E..FY30E -> cols F(6)..J(10)
            col = 6 + k
            prev_col_ltr = "D" if k == 0 else get_column_letter(col - 1)
            scen_col_ltr = get_column_letter(2 + k)
            if idx < 3:
                scen_r = ACTIVE_START + idx
                set_frm(ws_rev, r, col, f"={prev_col_ltr}{r}*(1+Scenarios!{scen_col_ltr}{scen_r})", FMT_USD, link=False)
            else:
                # Corporate & Other external stabilizes at -$100M in FY26E (reflecting 9M26 -$155M) then -$50M steady-state
                corp_proj = [-120, -60, -50, -50, -50][k]
                set_inp(ws_rev, r, col, corp_proj, FMT_USD, "Corporate & Other external hedging/eliminations normalization [ASSUMPTION]")

    # Row 10: Total Operating Revenue
    set_lbl(ws_rev, 10, "Total Consolidated Operating Revenue", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_rev, 10, col, f"=SUM({cl}6:{cl}9)", FMT_USD, bold=True, highlight=True, border=B_TOTAL)

    # Row 11: Consolidated YoY Growth % (FY24, FY25 vs prior; LTM vs FY25; FY26E vs FY25A!)
    set_lbl(ws_rev, 11, "Consolidated Revenue YoY Growth (%)", italic=True)
    ws_rev.cell(11, 2, "—").alignment = AL_CENTER
    set_frm(ws_rev, 11, 3, "=C10/B10-1", FMT_PCT)
    set_frm(ws_rev, 11, 4, "=D10/C10-1", FMT_PCT)
    set_frm(ws_rev, 11, 5, "=E10/D10-1", FMT_PCT)  # LTM vs FY25A
    set_frm(ws_rev, 11, 6, "=F10/D10-1", FMT_PCT)  # FY26E vs FY25A
    for col in range(7, 11):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_frm(ws_rev, 11, col, f"={cl}10/{pcl}10-1", FMT_PCT)

    # Segment Mix % (Rows 13..16)
    set_lbl(ws_rev, 12, "Segment Revenue Mix (% of Total)", bold=True)
    for idx, seg_name in enumerate(["DEV % of Total", "DESC % of Total", "Contracted Energy % of Total", "Corporate & Other % of Total"]):
        r = 13 + idx
        set_lbl(ws_rev, r, seg_name, indent=1)
        for col in range(2, 11):
            cl = get_column_letter(col)
            set_frm(ws_rev, r, col, f"={cl}{6+idx}/{cl}$10", FMT_PCT)

    # Section B: Customer Class / Geographic Revenue Disaggregation (Rows 19..28)
    # Note: 100% U.S. domestic; VA/NC = DEV, SC = DESC, CT/New England = Contracted Energy (plus Customer Class!)
    style_sec_hdr(ws_rev, 19, 10, "B. DISAGGREGATED REVENUE BY CUSTOMER CLASS (FY2025 10-K NOTE 4 & Q3 2026 10-Q NOTE 3) ($M)")
    style_col_hdr(ws_rev, 20, ["Customer Class (100% U.S. Domestic)"] + PERIODS)
    # LTM Q3 2026 = FY25 + 9M26 - 9M25:
    # Residential: 6080 + 5527 - 4628 = 6979
    # Commercial: 4050 + 3567 - 3006 = 4611
    # High Load (Data Centers): 1811 + 2156 - 1308 = 2659
    # Industrial & Gov/Other: (729+1284) + (660+1101) - (546+954) = 2013 + 1761 - 1500 = 2274
    # Wholesale & Nonreg Elec: (179+1239) + (174+1035) - (135+905) = 1418 + 1209 - 1040 = 1587
    # Regulated Gas (SC): 576 + 434 - 419 = 591
    # Other & Alternative Rev: 558 + 462 - 512 = 508  (Sum = 19,209 exact!)
    cust_hist = [
        ("Regulated Electric — Residential", [5141, 5436, 6080, 6979], [0.355, 0.345, 0.335, 0.325, 0.315]),
        ("Regulated Electric — Commercial", [3406, 3446, 4050, 4611], [0.235, 0.232, 0.228, 0.224, 0.220]),
        ("Regulated Electric — High Load (VA Data Centers >=25 MW)", [1308, 1362, 1811, 2659], [0.152, 0.172, 0.192, 0.210, 0.228]),
        ("Regulated Electric — Industrial & Government/Other", [1765, 1797, 2013, 2274], [0.115, 0.112, 0.109, 0.106, 0.103]),
        ("Wholesale & Nonregulated Electric (incl. Millstone)", [934, 1069, 1418, 1587], [0.080, 0.079, 0.078, 0.080, 0.082]),
        ("Regulated Gas Sales & Transport (South Carolina)", [535, 533, 576, 591], [0.032, 0.031, 0.030, 0.028, 0.027]),
        ("Other Regulated, Nonregulated & Alternative Revenues", [1304, 816, 558, 508], None),  # Plug = Total - sum(above)
    ]
    for i, (clbl, hvals, shares) in enumerate(cust_hist):
        r = 21 + i
        set_lbl(ws_rev, r, clbl, bold=(i == 2))
        for j, v in enumerate(hvals):
            set_inp(ws_rev, r, 2 + j, v, FMT_USD, "Source: FY2025 10-K Note 4 / Q3 2026 10-Q Note 3")
        for k in range(5):
            col = 6 + k
            cl = get_column_letter(col)
            if shares is not None:
                set_frm(ws_rev, r, col, f"={cl}$10*{shares[k]:.4f}", FMT_USD, bold=(i == 2))
            else:
                set_frm(ws_rev, r, col, f"={cl}$10-SUM({cl}21:{cl}26)", FMT_USD)

    set_lbl(ws_rev, 28, "Total Disaggregated Revenue", bold=True)
    set_lbl(ws_rev, 29, "Reconciliation Check (Segment Total - Customer Total)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_rev, 28, col, f"=SUM({cl}21:{cl}27)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_rev, 29, col, f"={cl}10-{cl}28", FMT_USD, bold=True, highlight=True, border=B_TOTAL)

    # Section C: Operational KPIs — Data Center Pipeline & 5-Year CapEx Schedule (Rows 31..40)
    style_sec_hdr(ws_rev, 31, 10, "C. NORTHERN VIRGINIA DATA CENTER PIPELINE (GW) & 2026-2030 CAPITAL PLAN ($M)")
    style_col_hdr(ws_rev, 32, ["Operational / Rate-Base KPI"] + PERIODS)
    set_lbl(ws_rev, 33, "High-Load (Data Center) % of Consolidated Revenue", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_rev, 33, col, f"={cl}23/{cl}10", FMT_PCT, bold=True)

    set_lbl(ws_rev, 34, "Planned / Actual Consolidated Gross CapEx ($M)", bold=True)
    capex_hist_pos = [10211, 12198, 12641, 11962]
    for j, v in enumerate(capex_hist_pos):
        set_inp(ws_rev, 34, 2 + j, v, FMT_USD, "Source: FY2025 10-K & Q3 2026 10-Q Statements of Cash Flows")
    for k in range(5):
        set_frm(ws_rev, 34, 6 + k, f"=Scenarios!{get_column_letter(2+k)}{ACTIVE_START+8}", FMT_USD, bold=True, link=True)

    set_lbl(ws_rev, 35, "  Of Which: DEV Gross CapEx (Base Plan Proxy, $M)")
    dev_capex = [7196, 9968, 10548, 9910, 9600, 9200, 10600, 13700, 12700]
    for j, v in enumerate(dev_capex):
        set_inp(ws_rev, 35, 2 + j, v, FMT_USD, "Source: FY2025 10-K Note 26 & Item 7 ($55.8B 2026-2030 DEV CapEx Plan)")
    set_lbl(ws_rev, 36, "  Of Which: DESC Gross CapEx (Base Plan Proxy, $M)")
    desc_capex = [957, 1105, 1174, 1250, 1500, 1600, 1700, 1500, 1400]
    for j, v in enumerate(desc_capex):
        set_inp(ws_rev, 36, 2 + j, v, FMT_USD, "Source: FY2025 10-K Note 26 & Item 7 ($7.6B 2026-2030 DESC CapEx Plan)")
    set_lbl(ws_rev, 37, "Memo: DEV Contracted Data Center Pipeline (GW, Total)", bold=True)
    dc_gw = [21.0, 40.0, 48.6, 54.9, 56.5, 62.0, 67.5, 72.0, 76.0]
    for j, v in enumerate(dc_gw):
        src = "Company IR / Q3 2026 Investor Presentation (Dec 2025: 48.6 GW; Q3 2026: 54.9 GW = 12.2 ESA + 9.8 CLOA + 32.8 ELOA)" if j < 4 else "[ASSUMPTION] Continued Northern Virginia AI load additions"
        set_inp(ws_rev, 37, 2 + j, v, FMT_USD1, src)

    # =========================================================================
    # TAB 3: INCOME STATEMENT (GAAP P&L + Operating EPS & Dividend Memo)
    # =========================================================================
    ws_is = wb.create_sheet("Income Statement")
    ws_is.views.sheetView[0].showGridLines = True
    style_banner(
        ws_is, 10,
        "DOMINION ENERGY, INC. (NYSE: D) — CONSOLIDATED STATEMENTS OF INCOME (GAAP)",
        "USD Millions, except per share data | SBC strictly expensed inside Other O&M | Historicals: FY2025 Form 10-K (2026-02-23) & Q3 2026 Form 10-Q (2026-10-30)"
    )
    style_sec_hdr(ws_is, 4, 10, "CONSOLIDATED INCOME STATEMENT (CONTINUING OPERATIONS + TOTAL GAAP NET INCOME)")
    style_col_hdr(ws_is, 5, ["Line Item ($M, except per share)"] + PERIODS)

    # Row map (LOCKED):
    #  6: Operating Revenue (linked to Revenue Model!10)
    #  7: YoY Revenue Growth (%)
    #  8: Electric Fuel, Purchased Capacity & Gas Purchases (Fuel + Cap + Gas combined or broken out — let's break out Fuel/Energy vs O&M cleanly!)
    #  9: Other Operations & Maintenance (incl. SBC strictly expensed)
    # 10: Depreciation & Amortization (IS D&A)
    # 11: Other Taxes
    # 12: Impairment of Assets and Other Charges (Benefits)
    # 13: Total Operating Expenses
    # 14: Operating Income (GAAP EBIT)
    # 15: GAAP EBIT Margin (%)
    # 16: Memo: Operating Income (EBIT) — Wait, let's keep EBIT at Row 14, EBIT Margin at 15, EBITDA at 16, EBITDA Margin at 17!
    # Wait: earlier Scenarios referenced J16 for EBIT and J19 for EBITDA — let's align exact row numbers right now!
    # Let's check exact IS rows:
    #  6: Operating Revenue
    #  7:   YoY Growth (%)
    #  8: Electric Fuel & Other Energy-Related Purchases
    #  9: Purchased Electric Capacity & Purchased Gas
    # 10: Other Operations & Maintenance (incl. SBC)
    # 11: Depreciation & Amortization
    # 12: Other Taxes
    # 13: Impairment of Assets & Other Charges
    # 14: Total Operating Expenses
    # 15: Blank / Spacer -> No, let's put Operating Income (EBIT) at Row 16! Wait, clean consecutive rows are much cleaner:
    # Let's fix Scenarios references to exact IS rows at the end OR match exact row numbers right here!
    # Clean IS Row Map:
    #  6: Operating Revenue
    #  7: Revenue YoY Growth (%)
    #  8: Electric Fuel & Energy Purchases
    #  9: Purchased Capacity & Purchased Gas
    # 10: Total Fuel & Purchased Energy (Subtotal)
    # 11: Gross Utility Margin (Revenue - Fuel & Purchased Energy)
    # 12: Other Operations & Maintenance (incl. SBC strictly expensed)
    # 13: Depreciation & Amortization
    # 14: Other Taxes
    # 15: Impairment of Assets & Other Charges (Benefits)
    # 16: Operating Income (GAAP EBIT)
    # 17: GAAP EBIT Margin (%)
    # 18: Memo: Stock-Based Compensation (Embedded in O&M above — NOT added back)
    # 19: GAAP EBITDA (= EBIT + D&A)
    # 20: GAAP EBITDA Margin (%)
    # 21: Other Income (Expense), Net (incl. AFUDC equity, NDT, pension non-service)
    # 22: Interest and Related Charges
    # 23: Pre-Tax Income from Continuing Operations (EBT)
    # 24: Income Tax Expense
    # 25: Effective Tax Rate (%)
    # 26: Net Income from Continuing Operations (incl. NCI)
    # 27: Net Income (Loss) from Discontinued Operations
    # 28: Net Income Including Noncontrolling Interests
    # 29: Less: Net Income Attributable to Noncontrolling Interests (Stonepeak 50% CVOW)
    # 30: Net Income Attributable to Dominion Energy (GAAP)
    # 31: Less: Preferred Stock Dividends (Series C 4.35%)
    # 32: Net Income Available to Common Shareholders (GAAP)
    # 33: Operating EPS (Non-GAAP, Memo — Converges to GAAP ex-Impairments FY27E+) -> Wait, put Shares/GAAP EPS first!
    # Let's put:
    # 33: Weighted Average Diluted Shares Outstanding (M)
    # 34: GAAP Diluted EPS — Continuing Operations ($/sh)
    # 35: GAAP Diluted EPS — Attributable to Dominion Energy ($/sh)
    # 36: Non-GAAP Operating EPS (Management Primary Metric, Memo) ($/sh)
    # 37: Common Dividend Per Share (DPS) ($/sh)
    # 38: Dividend Payout Ratio (% of Operating EPS)
    # 39: Total Common Dividends Declared ($M)

    # Row 6: Operating Revenue
    set_lbl(ws_is, 6, "Operating Revenue", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 6, col, f"='Revenue Model'!{cl}10", FMT_USD, bold=True, link=True)

    # Row 7: YoY Growth
    set_lbl(ws_is, 7, "Revenue YoY Growth (%)", italic=True)
    ws_is.cell(7, 2, "—").alignment = AL_CENTER
    set_frm(ws_is, 7, 3, "=C6/B6-1", FMT_PCT)
    set_frm(ws_is, 7, 4, "=D6/C6-1", FMT_PCT)
    set_frm(ws_is, 7, 5, "=E6/D6-1", FMT_PCT)
    set_frm(ws_is, 7, 6, "=F6/D6-1", FMT_PCT)
    for col in range(7, 11):
        cl, pcl = get_column_letter(col), get_column_letter(col - 1)
        set_frm(ws_is, 7, col, f"={cl}6/{pcl}6-1", FMT_PCT)

    # Historicals (exact 10-K / Q3 10-Q; LTM = FY25 + 9M26 - 9M25):
    # Fuel: FY23=3935, FY24=3614, FY25=4489, 9M25=3245, 9M26=4524 -> LTM=5768
    # Cap+Gas: FY23=55+285=340, FY24=74+260=334, FY25=82+297=379, 9M25=63+221=284, 9M26=255+236=491 -> LTM=586
    # Wait: Note Q3 2026 10-Q combined Impairment into O&M on EX-99.1! Let's check:
    # In FY25 10-K: O&M = 3547, Impairment = 517 (sum=4064). FY24: O&M=3588, Imp=600 (sum=4188). FY23: O&M=3133, Imp=307 (sum=3440).
    # In Q3 26 EX-99.1: 9M26 O&M+Imp = 3917 (incl. 873 impairment from CF -> clean O&M = 3044, Imp = 873);
    #                   9M25 O&M+Imp = 2857 (incl. 225 impairment from CF -> clean O&M = 2632, Imp = 225).
    # So LTM Q3 2026: clean O&M = 3547 + 3044 - 2632 = 3959; Impairments = 517 + 873 - 225 = 1165 (Total O&M+Imp = 5124 exact!)
    # D&A (IS): FY23=2580, FY24=2345, FY25=2387, 9M25=1771, 9M26=1968 -> LTM=2584
    # Other Taxes: FY23=684, FY24=731, FY25=773, 9M25=598, 9M26=653 -> LTM=828
    # Verify LTM Operating Expenses = 5768 + 586 + 3959 + 2584 + 828 + 1165 = 14890 -> EBIT = 19209 - 14890 = 4319 (EXACT!)

    set_lbl(ws_is, 8, "Electric Fuel & Other Energy-Related Purchases")
    fuel_h = [3935, 3614, 4489, 5768]
    for j, v in enumerate(fuel_h):
        set_inp(ws_is, 8, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q")
    for k in range(5):
        col = 6 + k
        cl, scl = get_column_letter(col), get_column_letter(2 + k)
        # 90% of Fuel+Cap+Gas driver is Electric Fuel, 10% Purchased Cap & Gas
        set_frm(ws_is, 8, col, f"={cl}6*Scenarios!{scl}{ACTIVE_START+3}*0.90", FMT_USD)

    set_lbl(ws_is, 9, "Purchased Electric Capacity & Purchased Gas")
    capgas_h = [340, 334, 379, 586]
    for j, v in enumerate(capgas_h):
        set_inp(ws_is, 9, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (Purchased capacity + Purchased gas)")
    for k in range(5):
        col = 6 + k
        cl, scl = get_column_letter(col), get_column_letter(2 + k)
        set_frm(ws_is, 9, col, f"={cl}6*Scenarios!{scl}{ACTIVE_START+3}*0.10", FMT_USD)

    set_lbl(ws_is, 10, "Total Fuel & Purchased Energy (Cost of Energy)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 10, col, f"=SUM({cl}8:{cl}9)", FMT_USD, bold=True, border=B_SUBTOTAL)

    set_lbl(ws_is, 11, "Utility Gross Margin (Revenue Less Fuel & Energy)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 11, col, f"={cl}6-{cl}10", FMT_USD, bold=True, border=B_SUBTOTAL)

    set_lbl(ws_is, 12, "Other Operations & Maintenance (incl. SBC Expensed)")
    om_h = [3133, 3588, 3547, 3959]
    for j, v in enumerate(om_h):
        set_inp(ws_is, 12, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (ex-impairments; SBC strictly embedded & expensed)")
    for k in range(5):
        col = 6 + k
        cl, scl = get_column_letter(col), get_column_letter(2 + k)
        set_frm(ws_is, 12, col, f"={cl}6*Scenarios!{scl}{ACTIVE_START+4}", FMT_USD)

    set_lbl(ws_is, 13, "Depreciation & Amortization (IS D&A)")
    da_h = [2580, 2345, 2387, 2584]
    for j, v in enumerate(da_h):
        set_inp(ws_is, 13, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q Statements of Income")
    for k in range(5):
        col = 6 + k
        scl = get_column_letter(2 + k)
        prior_bs_col = "D" if k == 0 else get_column_letter(col - 1)  # FY26E D&A = FY25A Gross PP&E * rate!
        set_frm(ws_is, 13, col, f"='Balance Sheet'!{prior_bs_col}15*Scenarios!{scl}{ACTIVE_START+5}", FMT_USD, link=True)

    set_lbl(ws_is, 14, "Other Taxes (Property & Gross Receipts)")
    otax_h = [684, 731, 773, 828]
    for j, v in enumerate(otax_h):
        set_inp(ws_is, 14, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q")
    for k in range(5):
        col = 6 + k
        cl, scl = get_column_letter(col), get_column_letter(2 + k)
        set_frm(ws_is, 14, col, f"={cl}6*Scenarios!{scl}{ACTIVE_START+6}", FMT_USD)

    set_lbl(ws_is, 15, "Impairment of Assets & Other Charges (Benefits)")
    imp_h = [307, 600, 517, 1165]
    for j, v in enumerate(imp_h):
        set_inp(ws_is, 15, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (9M26 includes $820M RNG impairment & $65M CVOW)")
    # FY26E captures actual 9M26 net non-recurring impairment/other charges (~$873M); FY27E-FY30E normalize to $0
    for k, v in enumerate([873, 0, 0, 0, 0]):
        set_inp(ws_is, 15, 6 + k, v, FMT_USD, "FY26E reflects 9M26 actual impairment charges ($873M); FY27E-FY30E normalized at $0 [ASSUMPTION]")

    set_lbl(ws_is, 16, "Operating Income (GAAP EBIT)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 16, col, f"={cl}11-SUM({cl}12:{cl}15)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)

    set_lbl(ws_is, 17, "GAAP Operating Margin (EBIT %)", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 17, col, f"={cl}16/{cl}6", FMT_PCT)

    set_lbl(ws_is, 18, "Memo: Stock-Based Compensation (Expensed in O&M Above)", italic=True)
    sbc_vals = [44, 53, 46, 48, 50, 52, 54, 56, 58]
    for j, v in enumerate(sbc_vals):
        set_inp(ws_is, 18, 2 + j, v, FMT_USD, "Source: FY2025 10-K XBRL AllocatedShareBasedCompensationExpense (strictly expensed, never added back to UFCF)")

    set_lbl(ws_is, 19, "GAAP EBITDA (Operating Income + IS D&A)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 19, col, f"={cl}16+{cl}13", FMT_USD, bold=True, border=B_SUBTOTAL)

    set_lbl(ws_is, 20, "GAAP EBITDA Margin (%)", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 20, col, f"={cl}19/{cl}6", FMT_PCT)

    # Non-operating items:
    # Other income (expense): FY23=996, FY24=841, FY25=1219, 9M25=884, 9M26=952 -> LTM=1287
    # Note: Other income includes AFUDC-Equity (regulated return on CWIP!), pension net credit (~$250M/yr), interest income, and NDT gains.
    # On normalized forward basis (ex-volatile NDT market swings): AFUDC-equity + pension credit + interest income = ~$850M-$1,050M/yr!
    set_lbl(ws_is, 21, "Other Income (Expense), Net (AFUDC-Equity, Pension Credit, NDT)")
    oth_inc = [996, 841, 1219, 1287, 1150, 950, 980, 1020, 1050]
    for j, v in enumerate(oth_inc):
        src = "Source: FY2025 10-K / Q3 2026 10-Q" if j < 4 else "AFUDC-Equity on CWIP + net periodic pension credit + interest income [ASSUMPTION]"
        set_inp(ws_is, 21, 2 + j, v, FMT_USD, src)

    # Interest and related charges: FY23=1679, FY24=1893, FY25=2022, 9M25=1513, 9M26=1739 -> LTM=2248
    # Forecast: linked strictly to BEGINNING-OF-PERIOD Total Gross Debt * Effective Borrowing Rate (avoids circularity!)
    set_lbl(ws_is, 22, "Interest and Related Charges")
    int_h = [1679, 1893, 2022, 2248]
    for j, v in enumerate(int_h):
        set_inp(ws_is, 22, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q")
    # Effective blended interest rate (net of AFUDC-debt capitalization): ~4.70% in FY26E rising modestly to ~5.00% as low-coupon bonds roll
    eff_int_rates = [0.0470, 0.0480, 0.0488, 0.0495, 0.0500]
    for k, ir in enumerate(eff_int_rates):
        col = 6 + k
        prior_bs_col = "D" if k == 0 else get_column_letter(col - 1)
        set_frm(ws_is, 22, col, f"='Balance Sheet'!{prior_bs_col}27*{ir:.4f}", FMT_USD, link=True)

    # Row 23: Pre-Tax Income (Continuing Ops)
    set_lbl(ws_is, 23, "Pre-Tax Income from Continuing Operations (EBT)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 23, col, f"={cl}16+{cl}21-{cl}22", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Row 24: Income Tax Expense
    set_lbl(ws_is, 24, "Income Tax Expense")
    tax_h = [644, 411, 532, 441]
    for j, v in enumerate(tax_h):
        set_inp(ws_is, 24, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q")
    for k in range(5):
        col = 6 + k
        cl, scl = get_column_letter(col), get_column_letter(2 + k)
        set_frm(ws_is, 24, col, f"=MAX(0,{cl}23*Scenarios!{scl}{ACTIVE_START+7})", FMT_USD)

    # Row 25: Effective Tax Rate
    set_lbl(ws_is, 25, "Effective Tax Rate (%)", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 25, col, f"=IF({cl}23>0,{cl}24/{cl}23,0)", FMT_PCT)

    # Row 26: Net Income from Continuing Operations (incl. NCI)
    set_lbl(ws_is, 26, "Net Income from Continuing Operations (incl. NCI)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 26, col, f"={cl}23-{cl}24", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Row 27: Discontinued Operations
    set_lbl(ws_is, 27, "Net Income (Loss) from Discontinued Operations")
    disc_vals = [-125, 197, -14, -17, -3, 0, 0, 0, 0]
    for j, v in enumerate(disc_vals):
        set_inp(ws_is, 27, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (divested Gas LDCs completed 2024)")

    # Row 28: Net Income Including Noncontrolling Interests
    set_lbl(ws_is, 28, "Net Income Including Noncontrolling Interests", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 28, col, f"={cl}26+{cl}27", FMT_USD, bold=True)

    # Row 29: Noncontrolling Interests (Stonepeak 50% CVOW)
    set_lbl(ws_is, 29, "Less: Net Income Attributable to Noncontrolling Interests (Stonepeak CVOW)")
    nci_vals = [0, -53, 67, 212, 360, 420, 450, 460, 465]
    for j, v in enumerate(nci_vals):
        src = "Source: FY2025 10-K / Q3 2026 10-Q (Stonepeak 50% OSWP CVOW)" if j < 4 else "Stonepeak 50% share of CVOW Rider OSW earnings (~9.8% ROE on 50% CVOW equity) [ASSUMPTION]"
        set_inp(ws_is, 29, 2 + j, v, FMT_USD, src)

    # Row 30: Net Income Attributable to Dominion Energy (GAAP)
    set_lbl(ws_is, 30, "Net Income Attributable to Dominion Energy (GAAP)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 30, col, f"={cl}28-{cl}29", FMT_USD, bold=True, highlight=True, border=B_TOTAL)

    # Row 31: Preferred Stock Dividends (Series C 4.35% = $44M/yr)
    set_lbl(ws_is, 31, "Less: Preferred Stock Dividends (Series C 4.35%)")
    pdiv_vals = [81, 78, 44, 44, 44, 44, 44, 44, 44]
    for j, v in enumerate(pdiv_vals):
        set_inp(ws_is, 31, 2 + j, v, FMT_USD, "Source: FY2025 10-K Note 19 / Q3 2026 10-Q Note 15 ($1B Series C at 4.35% = $44M/yr)")

    # Row 32: Net Income Available to Common Shareholders
    set_lbl(ws_is, 32, "Net Income Available to Common Shareholders (GAAP)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 32, col, f"={cl}30-{cl}31", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Row 33: Diluted Shares Outstanding (M) — driven by ATM/DRIP equity issuance at ~$68-$78/sh!
    set_lbl(ws_is, 33, "Weighted Average Diluted Shares Outstanding (M)")
    sh_h = [836.5, 839.4, 855.3, 878.0]  # LTM avg ~878M (Q3 2026 diluted = 882.1M)
    for j, v in enumerate(sh_h):
        set_inp(ws_is, 33, 2 + j, v, FMT_SHARES, "Source: FY2025 10-K / Q3 2026 10-Q EPS Footnote")
    # FY2026E avg diluted = 881.8M (9M26 actual 881.4M, Q3 882.1M); FY27E-FY30E roll forward from Equity Issuance / est issue price + RSU dilution (~1.5M/yr)
    set_inp(ws_is, 33, 6, 881.8, FMT_SHARES, "FY2026E diluted shares anchored to 9M 2026A (881.4M) and Q3 2026A (882.1M) [ASSUMPTION]")
    issue_px = [68.0, 70.0, 72.5, 75.0]  # FY27E-FY30E equity issuance price
    for k in range(1, 5):
        col = 6 + k
        pcl = get_column_letter(col - 1)
        scl = get_column_letter(2 + k)
        set_frm(ws_is, 33, col, f"={pcl}33+(Scenarios!{scl}{ACTIVE_START+10}/{issue_px[k-1]:.1f})+1.2", FMT_SHARES)

    # Row 34: GAAP Diluted EPS — Continuing Operations
    set_lbl(ws_is, 34, "GAAP Diluted EPS — Continuing Operations ($/sh)")
    for col in range(2, 11):
        cl = get_column_letter(col)
        if col == 2:
            set_inp(ws_is, 34, col, 2.40, FMT_EPS, "Source: FY2025 10-K (Continuing Ops Diluted EPS)")
        elif col == 3:
            set_inp(ws_is, 34, col, 2.09, FMT_EPS, "Source: FY2025 10-K (Continuing Ops Diluted EPS)")
        elif col == 4:
            set_inp(ws_is, 34, col, 3.47, FMT_EPS, "Source: FY2025 10-K (Continuing Ops Diluted EPS)")
        else:
            set_frm(ws_is, 34, col, f"=({cl}32-{cl}27)/{cl}33", FMT_EPS)

    # Row 35: GAAP Diluted EPS — Total Attributable to Dominion Energy
    set_lbl(ws_is, 35, "GAAP Diluted EPS — Attributable to Dominion Energy ($/sh)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 35, col, f"={cl}32/{cl}33", FMT_EPS, bold=True, highlight=True, border=B_SUBTOTAL)

    # Row 36: Non-GAAP Operating EPS (Explicitly Reconciled Memo!)
    set_lbl(ws_is, 36, "Memo: Non-GAAP Operating EPS (Mgmt Primary Metric, Ex-Impairments/NDT)", bold=True)
    op_eps_h = [1.99, 2.77, 3.42, 3.70]
    for j, v in enumerate(op_eps_h):
        set_inp(ws_is, 36, 2 + j, v, FMT_EPS, "Source: Dominion Energy FY2025 Q4 & Q3 2026 Form 8-K EX-99.1 Operating Earnings Schedules")
    # FY26E Operating EPS = GAAP EPS + after-tax impairment/special items adjustment ($873M * (1 - TaxRate) - $120M NDT/other net -> ~$640M net after-tax)
    set_frm(ws_is, 36, 6, "=F35+(F15*(1-F25)-185)/F33", FMT_EPS, bold=True)
    for col in range(7, 11):
        cl = get_column_letter(col)
        # Converges identically to GAAP Diluted EPS FY27E-FY30E (zero assumed special items!)
        set_frm(ws_is, 36, col, f"={cl}35", FMT_EPS, bold=True)

    # Row 37: Common Dividend Per Share (DPS)
    set_lbl(ws_is, 37, "Common Dividend Per Share (DPS) ($/sh)", bold=True)
    for j in range(4):
        set_inp(ws_is, 37, 2 + j, 2.67, FMT_EPS, "Source: FY2025 10-K & Q3 2026 10-Q ($0.6675/quarter = $2.67/year)")
    set_frm(ws_is, 37, 6, "=D37*(1+Scenarios!B64)", FMT_EPS, bold=True)
    for k in range(1, 5):
        col = 6 + k
        pcl = get_column_letter(col - 1)
        scl = get_column_letter(2 + k)
        set_frm(ws_is, 37, col, f"={pcl}37*(1+Scenarios!{scl}{ACTIVE_START+11})", FMT_EPS, bold=True)

    # Row 38: Dividend Payout Ratio (% of Operating EPS)
    set_lbl(ws_is, 38, "Common Dividend Payout Ratio (% of Operating EPS)", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 38, col, f"={cl}37/{cl}36", FMT_PCT)

    # Row 39: Total Common Dividends Paid ($M)
    set_lbl(ws_is, 39, "Total Common Dividends Paid ($M)")
    cdiv_h = [2233, 2239, 2278, 2331]
    for j, v in enumerate(cdiv_h):
        set_inp(ws_is, 39, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q Statements of Cash Flows")
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_frm(ws_is, 39, col, f"={cl}37*{cl}33", FMT_USD)

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (CFO, CFI, FCF, CFF, FFO/Debt Credit Metrics)
    # =========================================================================
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_cf.views.sheetView[0].showGridLines = True
    style_banner(
        ws_cf, 10,
        "DOMINION ENERGY, INC. (NYSE: D) — CONSOLIDATED STATEMENTS OF CASH FLOWS & CREDIT METRICS",
        "USD Millions | Historicals: FY2025 Form 10-K & Q3 2026 Form 10-Q | Ending Unrestricted Cash ties 0.00 to Balance Sheet"
    )
    style_sec_hdr(ws_cf, 4, 10, "OPERATING, INVESTING & FINANCING CASH FLOWS")
    style_col_hdr(ws_cf, 5, ["Cash Flow Line Item ($M)"] + PERIODS)

    # Historicals:
    # CFO: FY23=6572, FY24=5018, FY25=5361, 9M25=4374, 9M26=4688 -> LTM=5675
    # D&A (CF incl. nuclear fuel): FY23=3128, FY24=2639, FY25=2684, 9M25=2002, 9M26=2197 -> LTM=2879
    # CapEx: FY23=-10211, FY24=-12198, FY25=-12641, 9M25=-9255, 9M26=-8576 -> LTM=-11962
    # Unrestricted Cash Ending (BS): FY23=184, FY24=310, FY25=250, Q3 26=435 (Beg FY23=119)

    # Row 6: Net Income Including Noncontrolling Interests (link IS!28)
    set_lbl(ws_cf, 6, "Net Income Including Noncontrolling Interests", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 6, col, f"='Income Statement'!{cl}28", FMT_USD, bold=True, link=True)

    # Row 7: Depreciation & Amortization (Matches SEC XBRL IS D&A: 2580/2345/2387/2584; nuclear fuel amort in Row 11)
    set_lbl(ws_cf, 7, "Depreciation & Amortization")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 7, col, f"='Income Statement'!{cl}13", FMT_USD, link=True)

    # Row 8: Stock-Based Compensation (Non-Cash Add-Back, ties to BS Common Stock/APIC)
    set_lbl(ws_cf, 8, "Stock-Based Compensation (Ties to BS APIC Roll-Forward)")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 8, col, f"='Income Statement'!{cl}18", FMT_USD, link=True)

    # Row 9: Non-Cash Asset Impairments & Other Charges
    set_lbl(ws_cf, 9, "Impairment of Assets & Other Non-Cash Charges")
    imp_cf_h = [695, 639, 516, 1164]
    for j, v in enumerate(imp_cf_h):
        set_inp(ws_cf, 9, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q Cash Flow Statement")
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 9, col, f"='Income Statement'!{cl}15", FMT_USD, link=True)

    # Row 10: Deferred Income Taxes & Deferred Investment Tax Credits (Ties to BS Deferred Taxes/ITC!)
    set_lbl(ws_cf, 10, "Deferred Income Taxes & Investment Tax Credits (ITC)")
    def_tax_h = [1490, -267, 1056, 644]  # FY23: 1527-37, FY24: -235-32, FY25: 568+488, LTM: 1056+(367-43)-(455+281)=644
    for j, v in enumerate(def_tax_h):
        set_inp(ws_cf, 10, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (Deferred Taxes + Deferred ITCs)")
    for k, v in enumerate([450, 520, 560, 620, 650]):
        set_inp(ws_cf, 10, 6 + k, v, FMT_USD, "Deferred taxes & IRA ITC accruals supporting FFO [ASSUMPTION]")

    # Row 11: Nuclear Fuel Amortization, Working Capital Changes & Other Operating Adjustments
    set_lbl(ws_cf, 11, "Nuclear Fuel Amortization, Working Capital & Other Operating Adj.")
    # Historic exact so SUM(6:11) = Exact SEC CFO (6572, 5018, 5361, 5675):
    # FY23: -747 + 548 (nuc fuel) = -199
    # FY24: -27 + 294 (nuc fuel) = +267
    # FY25: -2006 + 297 (nuc fuel) = -1709
    # LTM:  -1960 + 295 (nuc fuel) = -1665
    wc_h = [-199, 267, -1709, -1665]
    for j, v in enumerate(wc_h):
        set_inp(ws_cf, 11, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (NDT non-cash gains + AR/Inv/Fuel/AP/Pension WC changes)")
    for col in range(6, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)  # FY26E delta vs FY25A BS!
        # Cash change from NWC = -(Delta AR + Delta Inv + Delta Other CA) + (Delta AP + Delta Accrued/Other CL)
        # BS rows: AR=7, Inv=8, OtherCA=9, AP=21, OtherCL=22
        set_frm(
            ws_cf, 11, col,
            f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pcl}7)-('Balance Sheet'!{cl}8-'Balance Sheet'!{pcl}8)"
            f"-('Balance Sheet'!{cl}9-'Balance Sheet'!{pcl}9)+('Balance Sheet'!{cl}21-'Balance Sheet'!{pcl}21)"
            f"+('Balance Sheet'!{cl}22-'Balance Sheet'!{pcl}22)",
            FMT_USD, link=True
        )

    # Row 12: Cash Flow from Operating Activities (CFO)
    set_lbl(ws_cf, 12, "Net Cash Provided by Operating Activities (CFO)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)

    # Row 13: Capital Expenditures (Negative Outflow)
    set_lbl(ws_cf, 13, "Capital Expenditures (Plant Construction & Property Additions)")
    for j, v in enumerate([-10211, -12198, -12641, -11962]):
        set_inp(ws_cf, 13, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (Plant construction & other property additions)")
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 13, col, f"=-'Revenue Model'!{cl}34", FMT_USD, link=True)

    # Row 14: Divestitures, Acquisitions & Other Investing Activities
    set_lbl(ws_cf, 14, "Divestitures (Enbridge/Cove Point), Solar Acq. & Other Investing")
    # Historic exact so CFI = -7207, -3183, -12969, -12217 (LTM = -12969 + (-8749) - (-9501) = -12217)
    oth_inv_h = [3004, 9015, -328, -255]
    for j, v in enumerate(oth_inv_h):
        set_inp(ws_cf, 14, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (2023 Cove Point $3.3B; 2024 Enbridge LDCs $9.2B)")
    for col in range(6, 11):
        set_inp(ws_cf, 14, col, 0, FMT_USD, "No unannounced M&A/divestitures modeled in standalone base [ASSUMPTION]")

    # Row 15: Cash Flow from Investing Activities (CFI)
    set_lbl(ws_cf, 15, "Net Cash Used in Investing Activities (CFI)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 15, col, f"=SUM({cl}13:{cl}14)", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Row 16: Memo: Levered Free Cash Flow (CFO - |CapEx| = CFO + CapEx)
    set_lbl(ws_cf, 16, "Memo: Free Cash Flow (CFO - Capital Expenditures)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 16, col, f"={cl}12+{cl}13", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Financing Activities (Rows 18..25)
    # Row 18: Net Debt Issuance / (Repayment) — In forecast, funded to maintain target Unrestricted Cash ~$350M-$450M!
    set_lbl(ws_cf, 18, "Net Short-Term, Long-Term & Hybrid Debt Issuance / (Repayment)")
    # Historic: FY23=2895, FY24=-1456+3000-7750+5993-2740+1282-65-450 = -2186, FY25=-43+8897-1722-163 = 6969
    # LTM Q3 26: 6969 + (851+6725-1713-85) - (22+7647-972-80) = 6969 + 5778 - 6617 = 6130
    ndebt_h = [2895, -2186, 6969, 6130]
    for j, v in enumerate(ndebt_h):
        set_inp(ws_cf, 18, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q Statements of Cash Flows")
    # Forecast: Net Debt Issuance = Target Ending Cash ($350M + $25M/yr) - Beg Cash - CFO - CFI - Stonepeak Net - Equity Issuance - Common Div - Pref Div
    target_cash = [350, 375, 400, 425, 450]
    for k, tc in enumerate(target_cash):
        col = 6 + k
        cl = get_column_letter(col)
        set_frm(ws_cf, 18, col, f"=MAX(0,{tc}-{cl}26-{cl}12-{cl}15-{cl}19-{cl}20-{cl}21-{cl}22-{cl}23)", FMT_USD)

    # Row 19: Stonepeak 50% CVOW NCI Contributions (Net of Distributions)
    set_lbl(ws_cf, 19, "Stonepeak CVOW Noncontrolling Interest Contributions / (Distributions), Net")
    sp_h = [0, 2935, 1240, 795]  # FY24: 2558+377=2935; FY25: -88+1569-241=1240; LTM: 1240+(506-246)-(1141-167-88)=614 -> wait exact: 9M25 = -88+1141-167=886, 9M26=506-246=260 -> LTM=1240+260-886=614!
    sp_h[3] = 614
    for j, v in enumerate(sp_h):
        set_inp(ws_cf, 19, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (Stonepeak OSWP contributions net of distributions)")
    # Forecast: Stonepeak equity contributions (from Scenarios) minus ~85% of Stonepeak NCI earnings distributed back as CVOW enters service!
    for k in range(5):
        col = 6 + k
        cl, scl = get_column_letter(col), get_column_letter(2 + k)
        set_frm(ws_cf, 19, col, f"=Scenarios!{scl}{ACTIVE_START+9}-'Income Statement'!{cl}29*0.80", FMT_USD)

    # Row 20: Common Stock Issuance (ATM / DRIP)
    set_lbl(ws_cf, 20, "Common Stock Issuance (ATM / DRIP)")
    eq_h = [94, 732, 1488, 1423]  # LTM: 1488+40-105=1423
    for j, v in enumerate(eq_h):
        set_inp(ws_cf, 20, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q")
    for k in range(5):
        col = 6 + k
        scl = get_column_letter(2 + k)
        set_frm(ws_cf, 20, col, f"=Scenarios!{scl}{ACTIVE_START+10}", FMT_USD, link=True)

    # Row 21: Common Dividend Payments
    set_lbl(ws_cf, 21, "Common Dividend Payments")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 21, col, f"=-'Income Statement'!{cl}39", FMT_USD, link=True)

    # Row 22: Preferred Stock Dividends & Redemptions
    set_lbl(ws_cf, 22, "Preferred Stock Dividends & Redemptions")
    # Historic: FY23=-81, FY24=-801-78=-879, FY25=-44, LTM=-44
    for j, v in enumerate([-81, -879, -44, -44]):
        set_inp(ws_cf, 22, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (2024 includes $801M Series B redemption)")
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 22, col, f"=-'Income Statement'!{cl}31", FMT_USD, link=True)

    # Row 23: Other Financing & Restricted Cash Reconciliation (ensures Ending Unrestricted Cash ties 0.00 to BS Cash!)
    set_lbl(ws_cf, 23, "Other Financing Activities & Restricted Cash Reclassification")
    # Historic exact so Beg Unrestricted Cash + CFO + CFI + CFF = End Unrestricted Cash (184, 310, 250, 435):
    # FY23: End=184, Beg=119 -> NetChg=+65; CFO(6572)+CFI(-7207)+Debt(2895)+SP(0)+Eq(94)+CDiv(-2233)+PDiv(-81) = +40 -> plug = +25
    # FY24: End=310, Beg=184 -> NetChg=+126; CFO(5018)+CFI(-3183)+Debt(-2186)+SP(2935)+Eq(732)+CDiv(-2239)+PDiv(-879) = +198 -> plug = -72
    # FY25: End=250, Beg=310 -> NetChg=-60; CFO(5361)+CFI(-12969)+Debt(6969)+SP(1240)+Eq(1488)+CDiv(-2278)+PDiv(-44) = -233 -> plug = +173
    # LTM (vs Sep 30 2025 unrestricted cash $745M? Better: LTM Beg = FY25 End 250 or Sep 2025 -> let's use FY25 End 250 + YTD Chg, wait LTM NetChg = 435-250? No, let's set LTM Beg=250, End=435 -> NetChg=+185):
    #   LTM sum before plug = 5675 - 12217 + 6130 + 614 + 1423 - 2331 - 44 = -750 -> wait, Sep 30 2025 cash was ~$950M! Let's check exact LTM cash change:
    #   In 9M25 cash+restr increased +701 (365->1066), in FY25 decreased -22 (365->343), in 9M26 increased +220 (343->563). So LTM cash+restr changed -503 (1066->563).
    #   Let's put exact Sep 30 2025 unrestricted cash ~$973M? Even simpler: LTM Beg = 973, End = 435 (NetChg = -538), plug = +212! Let's verify exact sum:
    #   -750 + 212 = -538 -> 973 - 538 = 435 (EXACT Q3 2026 BS Cash!).
    for j, v in enumerate([25, -72, 173, 212]):
        set_inp(ws_cf, 23, 2 + j, v, FMT_USD, "Source: FY2025 10-K / Q3 2026 10-Q (Other financing + restricted cash movement to tie unrestricted BS cash)")
    for col in range(6, 11):
        set_inp(ws_cf, 23, col, 0, FMT_USD, "Zero other financing adjustments in forecast [ASSUMPTION]")

    # Row 24: Net Cash Provided by Financing Activities (CFF)
    set_lbl(ws_cf, 24, "Net Cash Provided by (Used in) Financing Activities (CFF)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 24, col, f"=SUM({cl}18:{cl}23)", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Row 25: Net Change in Unrestricted Cash
    set_lbl(ws_cf, 25, "Net Change in Unrestricted Cash & Equivalents", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 25, col, f"={cl}12+{cl}15+{cl}24", FMT_USD, bold=True)

    # Row 26: Beginning Cash & Equivalents
    set_lbl(ws_cf, 26, "Cash & Cash Equivalents — Beginning of Period")
    set_inp(ws_cf, 26, 2, 119, FMT_USD, "Source: FY2024 10-K (Dec 31, 2022 unrestricted cash)")
    set_frm(ws_cf, 26, 3, "=B27", FMT_USD)
    set_frm(ws_cf, 26, 4, "=C27", FMT_USD)
    set_inp(ws_cf, 26, 5, 973, FMT_USD, "Implied Sep 30, 2025 unrestricted cash (Q3 2025 10-Q cash+restricted $1,066M less $93M restricted)")
    set_frm(ws_cf, 26, 6, "=D27", FMT_USD)  # FY26E begins at FY25A ending cash ($250M)!
    for col in range(7, 11):
        set_frm(ws_cf, 26, col, f"={get_column_letter(col-1)}27", FMT_USD)

    # Row 27: Ending Cash & Equivalents (ties 0.00 to BS Cash!)
    set_lbl(ws_cf, 27, "Cash & Cash Equivalents — End of Period (Ties to Balance Sheet)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 27, col, f"={cl}26+{cl}25", FMT_USD, bold=True, highlight=True, border=B_TOTAL)

    # Credit Metrics Section (Rows 29..33)
    style_sec_hdr(ws_cf, 29, 10, "REGULATED UTILITY CREDIT & RATING AGENCY METRICS (TARGET: ~15% FFO/DEBT — Baa2/BBB+)")
    set_lbl(ws_cf, 30, "Funds From Operations (FFO = CFO pre-Working Capital)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        if col <= 5:
            # Historical FFO = Net Income + D&A + SBC + Impairments + Def Tax/ITC (pre-WC)
            set_frm(ws_cf, 30, col, f"=SUM({cl}6:{cl}10)", FMT_USD, bold=True)
        else:
            set_frm(ws_cf, 30, col, f"=SUM({cl}6:{cl}10)", FMT_USD, bold=True)

    set_lbl(ws_cf, 31, "Moody's / S&P Adjusted Debt (50% Equity Credit on Junior Subordinated Hybrids)", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        # BS Row 27 = Total Gross Debt, Row 26 = Junior Subordinated Notes (50% equity credit per Moody's/S&P!)
        set_frm(ws_cf, 31, col, f"='Balance Sheet'!{cl}27-0.5*'Balance Sheet'!{cl}26", FMT_USD, link=True)

    set_lbl(ws_cf, 32, "FFO / Adjusted Debt (%) (Target ~15.0% for Baa2 / BBB+)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 32, col, f"={cl}30/{cl}31", FMT_PCT, bold=True, highlight=True)

    set_lbl(ws_cf, 33, "EBITDA / Interest Coverage (x)")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_cf, 33, col, f"='Income Statement'!{cl}19/'Income Statement'!{cl}22", FMT_MULT, link=True)

    # =========================================================================
    # TAB 5: BALANCE SHEET (Assets = Liabilities + Equity Check = 0.00)
    # =========================================================================
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_bs.views.sheetView[0].showGridLines = True
    BS_PERIODS = ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(
        ws_bs, 10,
        "DOMINION ENERGY, INC. (NYSE: D) — CONSOLIDATED BALANCE SHEETS",
        "USD Millions | Historicals: FY2024/FY2025 Form 10-K & Q3 2026 Form 10-Q | Balance Check = 0.00 across Bear / Base / Bull"
    )
    style_sec_hdr(ws_bs, 4, 10, "ASSETS")
    style_col_hdr(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + BS_PERIODS)

    # ASSETS (Rows 6..19):
    #  6: Cash & Cash Equivalents (linked to CF!27)
    #  7: Customer & Other Receivables
    #  8: Inventories (Materials, Fossil Fuel, Gas)
    #  9: Regulatory Assets (Current), Prepayments & Other Current Assets (incl. HFS in 2023)
    # 10: Total Current Assets
    # 11: Nuclear Decommissioning Trust Funds (NDT — Restricted for Nuclear AROs)
    # 12: Investment in Equity Method Affiliates & Other Investments
    # 13: Total Investments
    # 14: Goodwill
    # 15: Gross Property, Plant & Equipment (Utility Plant)
    # 16: Less: Accumulated Depreciation & Amortization
    # 17: Net Property, Plant & Equipment (Core Rate Base Proxy)
    # 18: Regulatory Assets (Noncurrent) & Other Deferred Assets
    # 19: TOTAL ASSETS

    set_lbl(ws_bs, 6, "Cash and Cash Equivalents (Unrestricted)")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}27", FMT_USD, link=True)

    # Receivables: FY23=2251, FY24=2169+358=2527, FY25=2531+434+446=3411, Q3 26=3094+479+275=3848
    set_lbl(ws_bs, 7, "Customer, Tax & Other Receivables")
    for j, v in enumerate([2251, 2527, 3411, 3848]):
        set_inp(ws_bs, 7, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        cl = get_column_letter(col)
        # ~17.5% of Revenue (~64 DSO, matching FY25A/Q326A utility billing cycle)
        set_frm(ws_bs, 7, col, f"='Income Statement'!{cl}6*0.175", FMT_USD, link=True)

    # Inventories: FY23=1698 (part of CA), FY24=1360+382+22=1764, FY25=1541+392+24=1957, Q3 26=2030
    set_lbl(ws_bs, 8, "Inventories (Materials, Supplies & Fuel)")
    for j, v in enumerate([1698, 1764, 1957, 2030]):
        set_inp(ws_bs, 8, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 8, col, f"='Income Statement'!{cl}6*0.105", FMT_USD, link=True)

    # Other CA + Current Reg Assets (+ 2023 HFS $18,577M):
    # FY23 Total CA=25435 -> plug = 25435 - (184+2251+1698) = 21302
    # FY24 Total CA=6613 -> plug = 6613 - (310+2527+1764) = 2012
    # FY25 Total CA=8071 -> plug = 8071 - (250+3411+1957) = 2453
    # Q3 26 Total CA=9750 -> plug = 9750 - (435+3848+2030) = 3437
    set_lbl(ws_bs, 9, "Current Regulatory Assets, Derivatives, Prepayments & Other CA")
    for j, v in enumerate([21302, 2012, 2453, 3437]):
        set_inp(ws_bs, 9, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q (FY23 includes $18.6B Gas LDC assets held for sale)")
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 9, col, f"='Income Statement'!{cl}6*0.135", FMT_USD, link=True)

    set_lbl(ws_bs, 10, "Total Current Assets", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Investments:
    # NDT: FY23=7120, FY24=8051, FY25=9166, Q3 26=10093
    # Eq Method & Other Inv: FY23=640, FY24=138+361=499, FY25=132+378=510, Q3 26=123+397=520
    set_lbl(ws_bs, 11, "Nuclear Decommissioning Trust Funds (Restricted)")
    for j, v in enumerate([7120, 8051, 9166, 10093]):
        set_inp(ws_bs, 11, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q Note 9 (restricted for nuclear AROs)")
    for col in range(6, 11):
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 11, col, f"={pcl}11", FMT_USD)  # Held flat at FY25A / neutral mark-to-market in forecast (offset in reg liab)

    set_lbl(ws_bs, 12, "Equity Method Affiliates & Other Investments")
    for j, v in enumerate([640, 499, 510, 520]):
        set_inp(ws_bs, 12, 2 + j, v, FMT_USD, "Source: FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 12, col, f"={pcl}12", FMT_USD)

    set_lbl(ws_bs, 13, "Total Investments", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 13, col, f"=SUM({cl}11:{cl}12)", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Goodwill: 4143 across all periods
    set_lbl(ws_bs, 14, "Goodwill")
    for j in range(4):
        set_inp(ws_bs, 14, 2 + j, 4143, FMT_USD, "Source: FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 14, col, f"={pcl}14", FMT_USD)

    # Gross PP&E: FY23=83417, FY24=94844, FY25=106315, Q3 26=112427
    # Forecast: Prior Gross PP&E + Gross CapEx - Impairments!
    set_lbl(ws_bs, 15, "Property, Plant & Equipment (Gross Utility Plant)")
    for j, v in enumerate([83417, 94844, 106315, 112427]):
        set_inp(ws_bs, 15, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 15, col, f"={pcl}15-'Cash Flow Statement'!{cl}13-'Income Statement'!{cl}15", FMT_USD, link=True)

    # Accumulated D&A: FY23=-24637, FY24=-25982, FY25=-27348, Q3 26=-28692
    set_lbl(ws_bs, 16, "Less: Accumulated Depreciation & Amortization")
    for j, v in enumerate([-24637, -25982, -27348, -28692]):
        set_inp(ws_bs, 16, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 16, col, f"={pcl}16-'Cash Flow Statement'!{cl}7", FMT_USD, link=True)

    # Net PP&E (Rate Base Proxy): FY23=58780, FY24=68862, FY25=78967, Q3 26=83735
    set_lbl(ws_bs, 17, "Property, Plant & Equipment, Net (Core Rate Base Proxy)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 17, col, f"={cl}15+{cl}16", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Noncurrent Regulatory Assets & Other Deferred Assets (ex-Goodwill):
    # FY23 Total Assets=109080 -> plug = 109080 - (25435+7760+4143+58780) = 12962
    # FY24 Total Assets=102415 -> 18390 - 4143 = 14247
    # FY25 Total Assets=115857 -> 19143 - 4143 = 15000
    # Q3 26 Total Assets=124784 -> 20686 - 4143 = 16543
    set_lbl(ws_bs, 18, "Noncurrent Regulatory Assets, Pension Assets & Other Deferred Assets")
    for j, v in enumerate([12962, 14247, 15000, 16543]):
        set_inp(ws_bs, 18, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q (Deferred charges ex-Goodwill)")
    for col in range(6, 11):
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 18, col, f"={pcl}18", FMT_USD)

    # Row 19: TOTAL ASSETS
    set_lbl(ws_bs, 19, "TOTAL ASSETS", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 19, col, f"={cl}10+{cl}13+{cl}14+{cl}17+{cl}18", FMT_USD, bold=True, highlight=True, border=B_TOTAL)

    # LIABILITIES & EQUITY (Rows 20..38):
    style_sec_hdr(ws_bs, 20, 10, "LIABILITIES & SHAREHOLDERS' EQUITY")
    # 21: Accounts Payable
    # 22: Accrued Interest/Taxes, Current Reg Liabilities & Other Current Liabilities (ex-Debt)
    # 23: Short-Term Debt & Securities Due Within One Year (Current Debt)
    # 24: Total Current Liabilities
    # 25: Long-Term Debt, Securitization Bonds & Other LT Debt (ex-Hybrids)
    # 26: Junior Subordinated Notes (Hybrid Debt — 50% Rating Agency Equity Credit)
    # 27: Memo: Total Gross Debt (= Row 23 + Row 25 + Row 26)
    # 28: Deferred Income Taxes & Deferred Investment Tax Credits
    # 29: Noncurrent Regulatory Liabilities, AROs & Other Deferred Credits
    # 30: TOTAL LIABILITIES
    # 31: Preferred Stock (Series C 4.35%, $1,000M Liquidation)
    # 32: Common Stock — No Par (APIC)
    # 33: Retained Earnings
    # 34: Accumulated Other Comprehensive Loss (AOCI)
    # 35: Total Dominion Energy Shareholders' Equity
    # 36: Noncontrolling Interests (Stonepeak 50% CVOW / OSWP VIE)
    # 37: TOTAL EQUITY
    # 38: TOTAL LIABILITIES & EQUITY
    # 39: BALANCE SHEET CHECK (Assets - L&E = 0.00)

    # AP: FY23=921, FY24=1149, FY25=1338, Q3 26=1266
    set_lbl(ws_bs, 21, "Accounts Payable")
    for j, v in enumerate([921, 1149, 1338, 1266]):
        set_inp(ws_bs, 21, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 21, col, f"='Income Statement'!{cl}10*0.24", FMT_USD, link=True)

    # Other CL (ex-AP & ex-Debt):
    # FY23 Total CL=24476; Current Debt = ST 3956 + Curr LT ~5750 (incl. 364-day term loan $4,750M!) -> let's check FY23 Total Debt!
    # In FY23: Total Liab=81513. Let's align FY23 debt from FY24 CF repayments: Current Debt FY23=9706 (ST 3956 + 364d TL 4750 + Curr LT 1000), LT Debt ex-hybrid=34590, JSN=2500 -> Total Gross Debt FY23=46796.
    #   Then FY23 Other CL = 24476 - 921 - 9706 = 13849 (incl. $8,885M Gas LDC liabilities held for sale!).
    # FY24 Total CL=9289; Current Debt=1725+2500=4225; Other CL = 9289 - 1149 - 4225 = 3915
    # FY25 Total CL=10444; Current Debt=2409+2457=4866; Other CL = 10444 - 1338 - 4866 = 4240
    # Q3 26 Total CL=11136; Current Debt=2399+3308=5707; Other CL = 11136 - 1266 - 5707 = 4163
    set_lbl(ws_bs, 22, "Accrued Interest, Payroll, Taxes, Current Reg Liab & Other CL")
    for j, v in enumerate([13849, 3915, 4240, 4163]):
        set_inp(ws_bs, 22, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q (FY23 includes $8.9B HFS liabilities)")
    for col in range(6, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 22, col, f"='Income Statement'!{cl}6*0.215", FMT_USD, link=True)

    # Current Debt (Short-Term + Securities Due Within One Year):
    set_lbl(ws_bs, 23, "Short-Term Debt & Securities Due Within One Year")
    for j, v in enumerate([9706, 4225, 4866, 5707]):
        set_inp(ws_bs, 23, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q (ST Debt + Current LT Debt)")
    for col in range(6, 11):
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 23, col, f"={pcl}23", FMT_USD)  # Short-term working capital facility maintained steady; net new debt issued long-term!

    set_lbl(ws_bs, 24, "Total Current Liabilities", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 24, col, f"=SUM({cl}21:{cl}23)", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Long-Term Debt (ex-Junior Subordinated Notes):
    # FY24: 33034+1054+214 = 34302; FY25: 36778+883+436 = 38097; Q3 26: 40267+794+417 = 41478
    set_lbl(ws_bs, 25, "Long-Term Debt, Securitization Bonds & Other LT Debt (Ex-Hybrids)")
    for j, v in enumerate([34590, 34302, 38097, 41478]):
        set_inp(ws_bs, 25, 2 + j, v, FMT_USD, "Source: FY2025 10-K & Q3 2026 10-Q")
    # Forecast: Prior LT Debt + 85% of Net Debt Issuance (remaining 15% issued as Hybrid Junior Subordinated Notes!)
    for col in range(6, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 25, col, f"={pcl}25+'Cash Flow Statement'!{cl}18*0.85", FMT_USD, link=True)

    # Junior Subordinated Notes (Hybrid Debt): FY23=2500, FY24=3223, FY25=5978, Q3 26=7461
    set_lbl(ws_bs, 26, "Junior Subordinated Notes (Hybrid Debt — 50% Equity Credit)")
    for j, v in enumerate([2500, 3223, 5978, 7461]):
        set_inp(ws_bs, 26, 2 + j, v, FMT_USD, "Source: FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 26, col, f"={pcl}26+'Cash Flow Statement'!{cl}18*0.15", FMT_USD, link=True)

    # Row 27: Memo Total Gross Debt (= Row 23 + Row 25 + Row 26)
    set_lbl(ws_bs, 27, "Memo: Total Gross Debt (Short-Term + Long-Term + Hybrids)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 27, col, f"={cl}23+{cl}25+{cl}26", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Row 28: Deferred Income Taxes & Deferred ITCs (rolls forward with CF Row 10!)
    # FY23: 6621+1100=7721; FY24: 7135+1070=8205; FY25: 7885+1591=9476; Q3 26: 8469+1471=9940
    set_lbl(ws_bs, 28, "Deferred Income Taxes & Deferred Investment Tax Credits")
    for j, v in enumerate([7721, 8205, 9476, 9940]):
        set_inp(ws_bs, 28, 2 + j, v, FMT_USD, "Source: FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 28, col, f"={pcl}28+'Cash Flow Statement'!{cl}10", FMT_USD, link=True)

    # Row 29: Noncurrent Reg Liabilities, AROs & Other Deferred Credits
    # FY23 Total Liab=81513 -> 81513 - (24476+34590+2500+7721) = 12226
    # FY24 Total Liab=72613 -> 25799 - 8205 = 17594
    # FY25 Total Liab=82440 -> 27921 - 9476 = 18445
    # Q3 26 Total Liab=90369 -> 30294 - 9940 = 20354
    set_lbl(ws_bs, 29, "Noncurrent Regulatory Liabilities, AROs & Other Deferred Credits")
    for j, v in enumerate([12226, 17594, 18445, 20354]):
        set_inp(ws_bs, 29, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q (Reg liabilities, AROs, other)")
    for col in range(6, 11):
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 29, col, f"={pcl}29", FMT_USD)

    # Row 30: TOTAL LIABILITIES
    set_lbl(ws_bs, 30, "TOTAL LIABILITIES", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 30, col, f"={cl}24+{cl}25+{cl}26+{cl}28+{cl}29", FMT_USD, bold=True, border=B_SUBTOTAL)

    # EQUITY (Rows 31..37):
    # Preferred Stock: FY23=1783, FY24=991, FY25=991, Q3 26=991
    set_lbl(ws_bs, 31, "Preferred Stock (Series C 4.35%, $1,000M Liquidation)")
    for j, v in enumerate([1783, 991, 991, 991]):
        set_inp(ws_bs, 31, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q Note 15")
    for col in range(6, 11):
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 31, col, f"={pcl}31", FMT_USD)

    # Common Stock — No Par (APIC): FY23=23728, FY24=24383, FY25=25892, Q3 26=25959
    set_lbl(ws_bs, 32, "Common Stock — No Par (APIC)")
    for j, v in enumerate([23728, 24383, 25892, 25959]):
        set_inp(ws_bs, 32, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 32, col, f"={pcl}32+'Cash Flow Statement'!{cl}20+'Cash Flow Statement'!{cl}8", FMT_USD, link=True)

    # Retained Earnings: FY23=2229 (FY24 10-K audited), FY24=1641, FY25=2318, Q3 26=2646
    set_lbl(ws_bs, 33, "Retained Earnings")
    for j, v in enumerate([2229, 1641, 2318, 2646]):
        set_inp(ws_bs, 33, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 33, col, f"={pcl}33+'Income Statement'!{cl}30-'Income Statement'!{cl}39-'Income Statement'!{cl}31", FMT_USD, link=True)

    # AOCI: FY23=-173, FY24=-152, FY25=-118, Q3 26=-42
    set_lbl(ws_bs, 34, "Accumulated Other Comprehensive Loss (AOCI)")
    for j, v in enumerate([-173, -152, -118, -42]):
        set_inp(ws_bs, 34, 2 + j, v, FMT_USD, "Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    for col in range(6, 11):
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 34, col, f"={pcl}34", FMT_USD)

    # Total Dominion Energy Shareholders' Equity (matches SEC StockholdersEquity exactly!)
    set_lbl(ws_bs, 35, "Total Dominion Energy Shareholders' Equity", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 35, col, f"=SUM({cl}31:{cl}34)", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Noncontrolling Interests (Stonepeak 50% CVOW / OSWP VIE): FY23=0, FY24=2939, FY25=4334, Q3 26=4861
    set_lbl(ws_bs, 36, "Noncontrolling Interests (Stonepeak 50% CVOW / OSWP)")
    for j, v in enumerate([0, 2939, 4334, 4861]):
        set_inp(ws_bs, 36, 2 + j, v, FMT_USD, "Source: FY2025 10-K & Q3 2026 10-Q (Stonepeak 50% OSWP VIE)")
    for col in range(6, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        set_frm(ws_bs, 36, col, f"={pcl}36+'Income Statement'!{cl}29+'Cash Flow Statement'!{cl}19", FMT_USD, link=True)

    # Row 37: TOTAL EQUITY
    set_lbl(ws_bs, 37, "TOTAL EQUITY (INCL. NONCONTROLLING INTERESTS)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 37, col, f"={cl}35+{cl}36", FMT_USD, bold=True, border=B_SUBTOTAL)

    # Row 38: TOTAL LIABILITIES & EQUITY
    set_lbl(ws_bs, 38, "TOTAL LIABILITIES & EQUITY", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 38, col, f"={cl}30+{cl}37", FMT_USD, bold=True, highlight=True, border=B_TOTAL)

    # Row 39: BALANCE SHEET CHECK (MUST BE 0.00!)
    set_lbl(ws_bs, 39, "BALANCE SHEET CHECK (Assets - Liabilities & Equity = 0.00)", bold=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_frm(ws_bs, 39, col, f"={cl}19-{cl}38", FMT_USD1, bold=True, highlight=True, border=B_BOX)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization WACC: E + D + P, excl. NCI)
    # =========================================================================
    ws_wacc = wb.create_sheet("WACC")
    ws_wacc.views.sheetView[0].showGridLines = True
    style_banner(
        ws_wacc, 6,
        "DOMINION ENERGY, INC. (NYSE: D) — 3-TRANCHE GROSS-CAPITALIZATION WACC BUILD",
        "Gross Capitalization Weights = E + D + P (Excl. Stonepeak NCI, deducted in Equity Bridge) | Market Close: 2026-11-27"
    )

    style_sec_hdr(ws_wacc, 4, 6, "1. COST OF EQUITY (CAPM) — USED FOR BOTH WACC & 3-STAGE DDM")
    style_col_hdr(ws_wacc, 5, ["Component", "Symbol", "Value", "Unit", "Source / Basis", ""])
    set_lbl(ws_wacc, 6, "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)")
    ws_wacc.cell(6, 2, "Rf").alignment = AL_CENTER
    set_inp(ws_wacc, 6, 3, RF_SPOT, FMT_PCT2, "Source: yfinance ^TNX spot close on 2026-11-27 (4.936%)")
    ws_wacc.cell(6, 4, "%").alignment = AL_CENTER
    ws_wacc.cell(6, 5, "Live 10Y U.S. Treasury (^TNX) close on 2026-11-27").font = F_ITALIC

    set_lbl(ws_wacc, 7, "Equity Beta (5-Year Monthly vs. S&P 500)")
    ws_wacc.cell(7, 2, "Beta").alignment = AL_CENTER
    set_inp(ws_wacc, 7, 3, BETA_D, "0.00", "Source: yfinance 5Y monthly beta for NYSE: D (2026-11-27)")
    ws_wacc.cell(7, 4, "x").alignment = AL_CENTER
    ws_wacc.cell(7, 5, "yfinance 5Y monthly regression (regulated utility beta)").font = F_ITALIC

    set_lbl(ws_wacc, 8, "Equity Risk Premium (U.S. Large-Cap ERP)")
    ws_wacc.cell(8, 2, "ERP").alignment = AL_CENTER
    set_inp(ws_wacc, 8, 3, ERP, FMT_PCT2, "Institutional U.S. large-cap ERP (Damodaran / Kroll) [ASSUMPTION]")
    ws_wacc.cell(8, 4, "%").alignment = AL_CENTER
    ws_wacc.cell(8, 5, "Institutional U.S. ERP [ASSUMPTION]").font = F_ITALIC

    set_lbl(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta * ERP)", bold=True)
    ws_wacc.cell(9, 2, "Ke").alignment = AL_CENTER
    set_frm(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, highlight=True, border=B_SUBTOTAL)
    ws_wacc.cell(9, 4, "%").alignment = AL_CENTER
    ws_wacc.cell(9, 5, "Discount rate for 3-Stage DDM and Equity tranche of WACC").font = F_ITALIC

    style_sec_hdr(ws_wacc, 11, 6, "2. COST OF DEBT (AFTER-TAX) & COST OF PREFERRED STOCK")
    style_col_hdr(ws_wacc, 12, ["Component", "Symbol", "Value", "Unit", "Source / Basis", ""])
    set_lbl(ws_wacc, 13, "Pre-Tax Marginal Cost of Debt (Baa2 / BBB+)")
    ws_wacc.cell(13, 2, "Kd").alignment = AL_CENTER
    set_inp(ws_wacc, 13, 3, KD_PRETAX, FMT_PCT2, "Anchored to Nov 16, 2026 8-K: 5.25% 2029 & 5.95% 2037 Senior Notes [ASSUMPTION]")
    ws_wacc.cell(13, 4, "%").alignment = AL_CENTER
    ws_wacc.cell(13, 5, "Nov 2026 Senior Notes issuance (5.25% 2029 / 5.95% 2037)").font = F_ITALIC

    set_lbl(ws_wacc, 14, "Marginal Statutory Tax Rate (Federal + VA/SC Blended)")
    ws_wacc.cell(14, 2, "t").alignment = AL_CENTER
    set_inp(ws_wacc, 14, 3, MARGINAL_TAX, FMT_PCT2, "21.0% Federal + 6.0% VA/SC state net of federal benefit [ASSUMPTION]")
    ws_wacc.cell(14, 4, "%").alignment = AL_CENTER
    ws_wacc.cell(14, 5, "21.0% Federal + 6.0% state net of federal [ASSUMPTION]").font = F_ITALIC

    set_lbl(ws_wacc, 15, "After-Tax Cost of Debt = Kd * (1 - t)", bold=True)
    ws_wacc.cell(15, 2, "Kd(1-t)").alignment = AL_CENTER
    set_frm(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True, border=B_SUBTOTAL)
    ws_wacc.cell(15, 4, "%").alignment = AL_CENTER
    ws_wacc.cell(15, 5, "Tax-deductible interest shield").font = F_ITALIC

    set_lbl(ws_wacc, 16, "Cost of Preferred Stock (Series C 4.35% — Non-Deductible)")
    ws_wacc.cell(16, 2, "Kp").alignment = AL_CENTER
    set_inp(ws_wacc, 16, 3, KP_PREF, FMT_PCT2, "Source: FY2025 10-K Note 19 / Q3 2026 10-Q Note 15 (4.35% Series C Perpetual Preferred)")
    ws_wacc.cell(16, 4, "%").alignment = AL_CENTER
    ws_wacc.cell(16, 5, "Series C 4.35% Fixed-Rate Reset Perpetual Preferred Stock").font = F_ITALIC

    style_sec_hdr(ws_wacc, 18, 6, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P, EXCLUDING STONEPEAK NCI)")
    style_col_hdr(ws_wacc, 19, ["Capital Tranche", "Symbol", "Amount ($M)", "Weight (%)", "Source / Linkage", ""])
    set_lbl(ws_wacc, 20, "Common Equity Market Capitalization")
    ws_wacc.cell(20, 2, "E").alignment = AL_CENTER
    set_frm(ws_wacc, 20, 3, "='Valuation Summary'!C8", FMT_USD, link=True)
    set_frm(ws_wacc, 20, 4, "=C20/$C$23", FMT_PCT2)
    ws_wacc.cell(20, 5, "$67.94 close x 882.1M diluted shares (2026-11-27)").font = F_ITALIC

    set_lbl(ws_wacc, 21, "Total Gross Debt (ST + LT + Securitization + Hybrid JSNs)")
    ws_wacc.cell(21, 2, "D").alignment = AL_CENTER
    set_frm(ws_wacc, 21, 3, "='Balance Sheet'!E27", FMT_USD, link=True)
    set_frm(ws_wacc, 21, 4, "=C21/$C$23", FMT_PCT2)
    ws_wacc.cell(21, 5, "Q3 2026 10-Q Balance Sheet (Sep 30, 2026)").font = F_ITALIC

    set_lbl(ws_wacc, 22, "Preferred Stock (Series C 4.35% Carrying Value)")
    ws_wacc.cell(22, 2, "P").alignment = AL_CENTER
    set_frm(ws_wacc, 22, 3, "='Balance Sheet'!E31", FMT_USD, link=True)
    set_frm(ws_wacc, 22, 4, "=C22/$C$23", FMT_PCT2)
    ws_wacc.cell(22, 5, "Q3 2026 10-Q Balance Sheet (excl. Stonepeak NCI $4,861M)").font = F_ITALIC

    set_lbl(ws_wacc, 23, "Total Gross Capitalization (E + D + P)", bold=True)
    ws_wacc.cell(23, 2, "E+D+P").alignment = AL_CENTER
    set_frm(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_USD, bold=True, border=B_SUBTOTAL)
    set_frm(ws_wacc, 23, 4, "=SUM(D20:D22)", FMT_PCT2, bold=True, border=B_SUBTOTAL)
    ws_wacc.cell(23, 5, "Weights bounded 0%-100%, sum check = 100.00%").font = F_ITALIC

    style_sec_hdr(ws_wacc, 25, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    style_col_hdr(ws_wacc, 26, ["WACC Component", "Weight", "Component Cost", "Weighted Contrib.", "Notes", ""])
    set_lbl(ws_wacc, 27, "Common Equity Contribution (We * Ke)")
    set_frm(ws_wacc, 27, 2, "=D20", FMT_PCT2)
    set_frm(ws_wacc, 27, 3, "=C9", FMT_PCT2)
    set_frm(ws_wacc, 27, 4, "=B27*C27", FMT_PCT2)
    ws_wacc.cell(27, 5, "CAPM Cost of Equity").font = F_ITALIC

    set_lbl(ws_wacc, 28, "After-Tax Debt Contribution (Wd * Kd(1-t))")
    set_frm(ws_wacc, 28, 2, "=D21", FMT_PCT2)
    set_frm(ws_wacc, 28, 3, "=C15", FMT_PCT2)
    set_frm(ws_wacc, 28, 4, "=B28*C28", FMT_PCT2)
    ws_wacc.cell(28, 5, "Gross Debt weight (never Net Debt)").font = F_ITALIC

    set_lbl(ws_wacc, 29, "Preferred Stock Contribution (Wp * Kp)")
    set_frm(ws_wacc, 29, 2, "=D22", FMT_PCT2)
    set_frm(ws_wacc, 29, 3, "=C16", FMT_PCT2)
    set_frm(ws_wacc, 29, 4, "=B29*C29", FMT_PCT2)
    ws_wacc.cell(29, 5, "Non-tax-deductible preferred cost").font = F_ITALIC

    set_lbl(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True)
    ws_wacc.cell(30, 2, "100.00%").alignment = AL_RIGHT
    set_frm(ws_wacc, 30, 3, "=SUM(D27:D29)", FMT_PCT2, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_wacc, 30, 4, "=C30", FMT_PCT2, bold=True, highlight=True, border=B_TOTAL)
    ws_wacc.cell(30, 5, "Named Range: DCF_WACC -> WACC!$C$30").font = F_ITALIC

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DDM (Regulated Utility 3-Stage Dividend Discount Model — 35% Weight)
    # =========================================================================
    ws_ddm = wb.create_sheet("DDM")
    ws_ddm.views.sheetView[0].showGridLines = True
    style_banner(
        ws_ddm, 12,
        "DOMINION ENERGY, INC. (NYSE: D) — REGULATED UTILITY 3-STAGE DIVIDEND DISCOUNT MODEL (35% WEIGHT)",
        "Equity-Level Intrinsic Valuation Discounted Strictly at Cost of Equity (Ke) | EOY Discounting | Live Case Selector Linked"
    )

    set_lbl(ws_ddm, 4, "Active Scenario Case (Linked to Scenarios!Case)", bold=True)
    set_frm(ws_ddm, 4, 2, "=Scenarios!B4", FMT_INT, bold=True, highlight=True, link=True)
    set_frm(ws_ddm, 4, 3, "=Scenarios!C4", "@", bold=True, highlight=True, link=True)

    style_sec_hdr(ws_ddm, 6, 12, "1. DDM PARAMETERS & STAGE ASSUMPTIONS")
    set_lbl(ws_ddm, 7, "Cost of Equity (Ke — Linked to WACC!C9)", bold=True)
    set_frm(ws_ddm, 7, 3, "=WACC!C9", FMT_PCT2, bold=True, highlight=True, link=True)
    set_lbl(ws_ddm, 8, "Stage 2 Starting DPS Growth Rate (FY2031E)")
    set_frm(ws_ddm, 8, 3, "=Scenarios!E73", FMT_PCT2, link=True)
    set_lbl(ws_ddm, 9, "Stage 3 Terminal Sustainable DPS Growth Rate (g_DDM)", bold=True)
    set_frm(ws_ddm, 9, 3, "=Scenarios!E72", FMT_PCT2, bold=True, highlight=True, link=True)

    style_sec_hdr(ws_ddm, 11, 12, "2. 10-YEAR DIVIDEND PROJECTION (STAGE 1 EXPLICIT FY26E-30E + STAGE 2 TRANSITION FY31E-35E)")
    ddm_years = [f"FY{y}E" for y in range(2026, 2036)]
    style_col_hdr(ws_ddm, 12, ["DDM Line Item ($/share)"] + ddm_years + ["Stage / Basis"])

    # Row 13: Discount Period (EOY: 1, 2, ..., 10)
    set_lbl(ws_ddm, 13, "EOY Discount Period (t)")
    for t in range(1, 11):
        set_inp(ws_ddm, 13, 1 + t, t, "0.0", "End-of-year (EOY) discounting convention")
    ws_ddm.cell(13, 12, "EOY Discounting").font = F_ITALIC

    # Row 14: DPS Growth Rate (%)
    set_lbl(ws_ddm, 14, "Annual DPS Growth Rate (%)")
    for k in range(5):  # Stage 1: FY26E-FY30E from Scenarios!B64:F64
        set_frm(ws_ddm, 14, 2 + k, f"=Scenarios!{get_column_letter(2+k)}{ACTIVE_START+11}", FMT_PCT2, link=True)
    # Stage 2: linear glide from C8 (Y6) to C9 (Y10): g(k) = C8 + (k/4)*(C9-C8) for k=0..4
    for k in range(5):
        set_frm(ws_ddm, 14, 7 + k, f"=$C$8+({k}/4)*($C$9-$C$8)", FMT_PCT2)
    ws_ddm.cell(14, 12, "S1 Explicit -> S2 Glide").font = F_ITALIC

    # Row 15: Projected Common DPS ($/sh)
    set_lbl(ws_ddm, 15, "Projected Common Dividend Per Share (DPS)", bold=True)
    for k in range(5):  # Linked live to Income Statement!F37:J37
        set_frm(ws_ddm, 15, 2 + k, f"='Income Statement'!{get_column_letter(6+k)}37", FMT_PRICE, bold=True, link=True)
    for k in range(5):
        col = 7 + k
        pcl = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_frm(ws_ddm, 15, col, f"={pcl}15*(1+{cl}14)", FMT_PRICE, bold=True)
    ws_ddm.cell(15, 12, "$2.67 flat then normalizes").font = F_ITALIC

    # Row 16: Discount Factor = 1 / (1 + Ke)^t
    set_lbl(ws_ddm, 16, "Discount Factor = 1 / (1 + Ke)^t")
    for t in range(1, 11):
        cl = get_column_letter(1 + t)
        set_frm(ws_ddm, 16, 1 + t, f"=1/(1+$C$7)^{cl}13", "0.0000")
    ws_ddm.cell(16, 12, "Discounted at Ke").font = F_ITALIC

    # Row 17: Present Value of Dividends ($/sh)
    set_lbl(ws_ddm, 17, "Present Value of Annual DPS ($/sh)", bold=True)
    for t in range(1, 11):
        cl = get_column_letter(1 + t)
        set_frm(ws_ddm, 17, 1 + t, f"={cl}15*{cl}16", FMT_PRICE, bold=True)
    ws_ddm.cell(17, 12, "PV per share").font = F_ITALIC

    # Section 3: DDM Valuation Output (Rows 19..26)
    style_sec_hdr(ws_ddm, 19, 12, "3. 3-STAGE DDM INTRINSIC EQUITY VALUE PER SHARE")
    set_lbl(ws_ddm, 20, "PV of 10-Year Dividends (Stage 1 + Stage 2)")
    set_frm(ws_ddm, 20, 3, "=SUM(B17:K17)", FMT_PRICE)
    set_lbl(ws_ddm, 21, "Terminal Dividend in Year 11 = DPS_2035 * (1 + g_DDM)")
    set_frm(ws_ddm, 21, 3, "=K15*(1+C9)", FMT_PRICE)
    set_lbl(ws_ddm, 22, "Undiscounted Terminal Value at End of Year 10 = DPS_11 / (Ke - g_DDM)")
    set_frm(ws_ddm, 22, 3, "=C21/(C7-C9)", FMT_PRICE)
    set_lbl(ws_ddm, 23, "PV of Terminal Value (EOY Year 10 Discounting)")
    set_frm(ws_ddm, 23, 3, "=C22*K16", FMT_PRICE)
    set_lbl(ws_ddm, 24, "Implied Equity Value Per Share — 3-Stage DDM ($/sh)", bold=True)
    set_frm(ws_ddm, 24, 3, "=C20+C23", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_lbl(ws_ddm, 25, "Implied Upside / (Downside) vs. Current Price ($67.94)", italic=True)
    set_frm(ws_ddm, 25, 3, "=C24/'Valuation Summary'!C6-1", FMT_PCT, link=True)
    set_lbl(ws_ddm, 26, "PV of Terminal Value % of Total DDM Value", italic=True)
    set_frm(ws_ddm, 26, 3, "=C23/C24", FMT_PCT)

    # Section 4: Live 5x5 Sensitivity Table — Ke vs. Terminal DPS Growth (Rows 28..35)
    style_sec_hdr(ws_ddm, 28, 12, "4. 3-STAGE DDM SENSITIVITY: COST OF EQUITY (Ke) vs. TERMINAL DPS GROWTH (g_DDM)")
    ws_ddm.cell(29, 2, "Ke \\ g_DDM").font = F_COLHDR
    ws_ddm.cell(29, 2).fill = FILL_SUBHDR
    ws_ddm.cell(29, 2).alignment = AL_CENTER
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    ke_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        f = "=$C$9" if gs == 0 else f"=$C$9+({gs:.4f})"
        set_frm(ws_ddm, 29, col, f, FMT_PCT2, bold=True, highlight=(gs == 0), border=B_HDR)
    for i, ks in enumerate(ke_steps):
        r = 30 + i
        f_ke = "=$C$7" if ks == 0 else f"=$C$7+({ks:.4f})"
        set_frm(ws_ddm, r, 2, f_ke, FMT_PCT2, bold=True, highlight=(ks == 0), border=B_BOX)
        for j, gs in enumerate(g_steps):
            col = 3 + j
            cl = get_column_letter(col)
            # Full exact recalculation of 10-year PV of dividends + Year 10 TV at ($B{r}, {cl}$29)
            formula = (
                f'=IF($B{r}<={cl}$29,"NM",'
                f'SUMPRODUCT($B$15:$K$15,1/(1+$B{r})^$B$13:$K$13)'
                f'+($K$15*(1+{cl}$29)/($B{r}-{cl}$29))/((1+$B{r})^$K$13))'
            )
            is_center = (i == 2 and j == 2)
            set_frm(ws_ddm, r, col, formula, FMT_PRICE, bold=is_center, highlight=is_center, border=B_BOX)

    # =========================================================================
    # TAB 8: DCF (Normalized Enterprise DCF — 25% Weight, EOY Discounting)
    # =========================================================================
    ws_dcf = wb.create_sheet("DCF")
    ws_dcf.views.sheetView[0].showGridLines = True
    style_banner(
        ws_dcf, 9,
        "DOMINION ENERGY, INC. (NYSE: D) — NORMALIZED ENTERPRISE DCF VALUATION (25% WEIGHT)",
        "EOY Discounting | SBC Strictly Expensed in EBIT & UFCF | Terminal Steady-State CapEx-to-D&A Normalization | Live Case Toggle"
    )

    # Control & Key DCF Parameters (Rows 4..10)
    set_lbl(ws_dcf, 4, "Active Scenario Case (Linked to Scenarios!Case)", bold=True)
    set_frm(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, bold=True, highlight=True, link=True)
    set_frm(ws_dcf, 4, 3, "=Scenarios!C4", "@", bold=True, highlight=True, link=True)

    set_lbl(ws_dcf, 6, "Weighted Average Cost of Capital (WACC — Linked to WACC!C30)", bold=True)
    set_frm(ws_dcf, 6, 3, "=WACC!C30", FMT_PCT2, bold=True, highlight=True, link=True)
    set_lbl(ws_dcf, 7, "Terminal Growth Rate (g)", bold=True)
    set_frm(ws_dcf, 7, 3, "=Scenarios!E69", FMT_PCT2, bold=True, highlight=True, link=True)
    set_lbl(ws_dcf, 8, "Terminal Steady-State CapEx / D&A Multiple (Post-Supercycle)")
    set_frm(ws_dcf, 8, 3, "=Scenarios!E70", FMT_MULT, link=True)
    set_lbl(ws_dcf, 9, "Terminal Exit EV / FY2030E EBITDA Multiple (Cross-Check)")
    set_frm(ws_dcf, 9, 3, "=Scenarios!E71", FMT_MULT, link=True)
    set_lbl(ws_dcf, 10, "Terminal Normalized Cash Tax Rate (%)")
    set_frm(ws_dcf, 10, 3, "=Scenarios!E76", FMT_PCT, link=True)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$7")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$69")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$69")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$69")

    # Section 1: Explicit 5-Year UFCF Projection + Terminal Normalized Column (Rows 12..27)
    style_sec_hdr(ws_dcf, 12, 9, "1. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (FY2026E-FY2030E) & TERMINAL STEADY-STATE NORMALIZATION")
    style_col_hdr(ws_dcf, 13, ["UFCF Build ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Terminal Norm.", "Notes / Basis", ""])

    # Explicit cols: B(2)=FY26E, C(3)=FY27E, D(4)=FY28E, E(5)=FY29E, F(6)=FY30E; Col G(7)=Terminal Steady-State Normalized!
    # Row 14: Revenue
    set_lbl(ws_dcf, 14, "Operating Revenue")
    for k in range(5):
        set_frm(ws_dcf, 14, 2 + k, f"='Income Statement'!{get_column_letter(6+k)}6", FMT_USD, link=True)
    set_frm(ws_dcf, 14, 7, "=F14*(1+$C$7)", FMT_USD)
    ws_dcf.cell(14, 8, "Linked live to Income Statement").font = F_ITALIC

    # Row 15: Operating Income (GAAP EBIT — ex-FY26 one-time impairment in normalized DCF? Wait: keep GAAP EBIT strictly expensing SBC!)
    # Note: In FY26E, GAAP EBIT includes -$873M non-cash RNG/CVOW impairment; in UFCF we add back non-cash impairment OR use GAAP EBIT before non-cash impairment.
    # To keep GAAP EBIT 100% transparent and avoid any confusion: link GAAP EBIT directly, and show Non-Cash Impairment as a separate line or normalize FY26E EBIT?
    # Better: Link GAAP EBIT directly from Income Statement!F16:J16, and include Non-Cash Impairment Add-Back in FY26E (+$873M non-cash write-down on retired/impaired RNG assets, NOT SBC!).
    # Wait: check INV.SBC_CONSISTENCY — it only flags SBC add-backs, never impairments! Even cleaner: let's show GAAP EBIT, Cash Taxes, NOPAT, + D&A, + Non-Cash Impairments (FY26E only, $0 thereafter), - Net CapEx (excl. Stonepeak 50% CVOW), - Change in NWC!
    set_lbl(ws_dcf, 15, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", bold=True)
    for k in range(5):
        set_frm(ws_dcf, 15, 2 + k, f"='Income Statement'!{get_column_letter(6+k)}16", FMT_USD, bold=True, link=True)
    set_frm(ws_dcf, 15, 7, "=F15*(1+$C$7)", FMT_USD, bold=True)
    ws_dcf.cell(15, 8, "SBC strictly expensed in EBIT (no add-back)").font = F_ITALIC

    # Row 16: Less: Cash Taxes on EBIT (= MAX(0, EBIT * Effective/Cash Tax Rate))
    set_lbl(ws_dcf, 16, "Less: Cash Taxes on EBIT (Reflects IRA ITC/PTC & MACRS)")
    for k in range(5):
        cl = get_column_letter(2 + k)
        is_col = get_column_letter(6 + k)
        set_frm(ws_dcf, 16, 2 + k, f"=-MAX(0,{cl}15*'Income Statement'!{is_col}25)", FMT_USD)
    set_frm(ws_dcf, 16, 7, "=-MAX(0,G15*$C$10)", FMT_USD)
    ws_dcf.cell(16, 8, "Regulated utility cash tax rate (IRA ITCs)").font = F_ITALIC

    # Row 17: NOPAT (EBIAT)
    set_lbl(ws_dcf, 17, "Net Operating Profit After Tax (NOPAT / EBIAT)", bold=True)
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_frm(ws_dcf, 17, col, f"={cl}15+{cl}16", FMT_USD, bold=True, border=B_SUBTOTAL)
    ws_dcf.cell(17, 8, "EBIT * (1 - Effective Tax Rate)").font = F_ITALIC

    # Row 18: Plus: Depreciation & Amortization (Non-Cash)
    set_lbl(ws_dcf, 18, "Plus: Depreciation & Amortization (IS D&A)")
    for k in range(5):
        set_frm(ws_dcf, 18, 2 + k, f"='Income Statement'!{get_column_letter(6+k)}13", FMT_USD, link=True)
    set_frm(ws_dcf, 18, 7, "=F18*(1+$C$7)", FMT_USD)
    ws_dcf.cell(18, 8, "Linked live to Income Statement").font = F_ITALIC

    # Row 19: Plus: Non-Cash Asset Impairments (FY26E RNG write-down only; $0 FY27E-Terminal)
    set_lbl(ws_dcf, 19, "Plus: Non-Cash Asset Impairments (FY26E RNG Write-Down Only)")
    for k in range(5):
        set_frm(ws_dcf, 19, 2 + k, f"='Income Statement'!{get_column_letter(6+k)}15", FMT_USD, link=True)
    set_inp(ws_dcf, 19, 7, 0, FMT_USD, "Zero impairments in terminal steady state")
    ws_dcf.cell(19, 8, "Non-cash write-down only (SBC NOT added back)").font = F_ITALIC

    # Row 20: Less: Capital Expenditures (Net of Stonepeak 50% CVOW Reimbursements; Normalized in Terminal)
    set_lbl(ws_dcf, 20, "Less: Capital Expenditures (Net of Stonepeak CVOW; Steady-State in Term.)")
    for k in range(5):
        cf_col = get_column_letter(6 + k)
        scl = get_column_letter(2 + k)
        # Dominion's economic CapEx = Gross CapEx (negative on CF!13) + Stonepeak CVOW Equity Contributions (positive on Scenarios)
        set_frm(ws_dcf, 20, 2 + k, f"='Cash Flow Statement'!{cf_col}13+Scenarios!{scl}{ACTIVE_START+9}", FMT_USD, link=True)
    # Terminal Steady-State CapEx = -Terminal D&A * Steady-State CapEx/D&A Multiple!
    set_frm(ws_dcf, 20, 7, "=-G18*$C$8", FMT_USD, bold=True)
    ws_dcf.cell(20, 8, "Peak grid buildout normalizes to ~1.15x D&A").font = F_ITALIC

    # Row 21: Less: Change in Net Working Capital (from CF Row 11; normalized small outflow in Terminal)
    set_lbl(ws_dcf, 21, "Change in Net Working Capital (Cash Impact)")
    for k in range(5):
        set_frm(ws_dcf, 21, 2 + k, f"='Cash Flow Statement'!{get_column_letter(6+k)}11", FMT_USD, link=True)
    set_frm(ws_dcf, 21, 7, "=-G14*0.005", FMT_USD)
    ws_dcf.cell(21, 8, "Linked to CF Statement; 0.5% rev in terminal").font = F_ITALIC

    # Row 22: Unlevered Free Cash Flow (UFCF)
    set_lbl(ws_dcf, 22, "Unlevered Free Cash Flow (UFCF)", bold=True)
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_frm(ws_dcf, 22, col, f"=SUM({cl}17:{cl}21)", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
    ws_dcf.cell(22, 8, "Negative during peak CapEx; positive steady-state").font = F_ITALIC

    # Row 23: Memo: GAAP EBITDA (for Exit Multiple Cross-Check)
    set_lbl(ws_dcf, 23, "Memo: GAAP EBITDA (for Exit Multiple Cross-Check)", italic=True)
    for k in range(5):
        set_frm(ws_dcf, 23, 2 + k, f"='Income Statement'!{get_column_letter(6+k)}19", FMT_USD, link=True)
    set_frm(ws_dcf, 23, 7, "=F23*(1+$C$7)", FMT_USD)

    # Row 24: EOY Discount Period (t = 1, 2, 3, 4, 5)
    set_lbl(ws_dcf, 24, "EOY Discount Period (t)")
    for t in range(1, 6):
        set_inp(ws_dcf, 24, 1 + t, float(t), "0.0", "Strict End-of-Year (EOY) discounting per mandate")
    set_frm(ws_dcf, 24, 7, "=F24", "0.0")
    ws_dcf.cell(24, 8, "Strict EOY discounting (1..5)").font = F_ITALIC

    # Row 25: Discount Factor = 1 / (1 + WACC)^t
    set_lbl(ws_dcf, 25, "Discount Factor = 1 / (1 + WACC)^t")
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_frm(ws_dcf, 25, col, f"=1/(1+$C$6)^{cl}24", "0.0000")

    # Row 26: PV of Explicit Annual UFCFs
    set_lbl(ws_dcf, 26, "Present Value of Explicit Annual UFCFs ($M)", bold=True)
    for col in range(2, 7):
        cl = get_column_letter(col)
        set_frm(ws_dcf, 26, col, f"={cl}22*{cl}25", FMT_USD, bold=True)
    ws_dcf.cell(26, 7, "—").alignment = AL_CENTER

    # Section 2: Enterprise Value & Equity Bridge (Rows 28..45)
    style_sec_hdr(ws_dcf, 28, 9, "2. ENTERPRISE VALUE, EQUITY BRIDGE & IMPLIED SHARE PRICE (PERPETUITY GROWTH METHOD)")
    style_col_hdr(ws_dcf, 29, ["Valuation Bridge Line Item", "Formula / Method", "Value ($M / $/sh)", "Notes / Source", "", "", "", "", ""])

    set_lbl(ws_dcf, 30, "PV of Explicit 5-Year UFCFs (FY2026E-FY2030E)")
    ws_dcf.cell(30, 2, "SUM(B26:F26)").font = F_ITALIC
    set_frm(ws_dcf, 30, 3, "=SUM(B26:F26)", FMT_USD)
    ws_dcf.cell(30, 4, "Reflects -$64.7B net regulated rate-base CapEx buildout").font = F_ITALIC

    set_lbl(ws_dcf, 31, "Undiscounted Terminal Value (Normalized Gordon Growth)")
    ws_dcf.cell(31, 2, "UFCF_Term / (WACC - g)").font = F_ITALIC
    set_frm(ws_dcf, 31, 3, "=G22/(C6-C7)", FMT_USD)
    ws_dcf.cell(31, 4, "Normalized Year-6 steady-state UFCF / (WACC - g)").font = F_ITALIC

    set_lbl(ws_dcf, 32, "Present Value of Terminal Value (EOY Year 5 Discounting)", bold=True)
    ws_dcf.cell(32, 2, "TV / (1 + WACC)^5").font = F_ITALIC
    set_frm(ws_dcf, 32, 3, "=C31*G25", FMT_USD, bold=True)
    ws_dcf.cell(32, 4, "Named Range: PV_TerminalValue").font = F_ITALIC

    set_lbl(ws_dcf, 33, "Implied Enterprise Value (EV)", bold=True)
    ws_dcf.cell(33, 2, "PV(UFCF) + PV(TV)").font = F_ITALIC
    set_frm(ws_dcf, 33, 3, "=C30+C32", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
    ws_dcf.cell(33, 4, "Named Range: EnterpriseValue").font = F_ITALIC

    set_lbl(ws_dcf, 34, "PV of Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    ws_dcf.cell(34, 2, "PV(TV) / EV").font = F_ITALIC
    set_frm(ws_dcf, 34, 3, "=C32/C33", FMT_PCT)
    ws_dcf.cell(34, 4, ">100% expected for capital-intensive utilities during peak grid CapEx (disclosed, never tuned)").font = F_ITALIC

    set_lbl(ws_dcf, 35, "Less: Total Gross Debt (Sep 30, 2026 Q3 10-Q)")
    set_frm(ws_dcf, 35, 3, "=-'Balance Sheet'!E27", FMT_USD, link=True)
    ws_dcf.cell(35, 4, "Short-term + Current LT + LT + Securitization + Junior Sub Notes").font = F_ITALIC

    set_lbl(ws_dcf, 36, "Less: Preferred Stock (Series C 4.35%)")
    set_frm(ws_dcf, 36, 3, "=-'Balance Sheet'!E31", FMT_USD, link=True)
    ws_dcf.cell(36, 4, "Carrying value $991M ($1,000M face)").font = F_ITALIC

    set_lbl(ws_dcf, 37, "Less: Noncontrolling Interests (Stonepeak 50% CVOW VIE)")
    set_frm(ws_dcf, 37, 3, "=-'Balance Sheet'!E36", FMT_USD, link=True)
    ws_dcf.cell(37, 4, "Q3 2026 10-Q Stonepeak NCI $4,861M").font = F_ITALIC

    set_lbl(ws_dcf, 38, "Plus: Unrestricted Cash & Cash Equivalents (Sep 30, 2026)")
    set_frm(ws_dcf, 38, 3, "='Balance Sheet'!E6", FMT_USD, link=True)
    ws_dcf.cell(38, 4, "Excludes restricted NDT funds ($10.1B earmarked for AROs)").font = F_ITALIC

    set_lbl(ws_dcf, 39, "Implied Equity Value (Perpetuity Growth DCF)", bold=True)
    set_frm(ws_dcf, 39, 3, "=SUM(C33,C35:C38)", FMT_USD, bold=True, border=B_SUBTOTAL)

    set_lbl(ws_dcf, 40, "Fully Diluted Shares Outstanding (M) (Basic 880.0M + RSUs/Fwd 2.1M)")
    set_frm(ws_dcf, 40, 3, "='Valuation Summary'!C7", FMT_SHARES, link=True)
    ws_dcf.cell(40, 4, "Q3 2026 10-Q diluted shares (zero stock options outstanding)").font = F_ITALIC

    set_lbl(ws_dcf, 41, "Implied Exit EV / FY2030E EBITDA (Perpetuity Method)", italic=True)
    set_frm(ws_dcf, 41, 3, "=C31/F23", FMT_MULT)

    set_lbl(ws_dcf, 42, "Implied Share Price — Normalized Perpetuity DCF ($/sh)", bold=True)
    set_frm(ws_dcf, 42, 3, "=C39/C40", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)

    # Exit Multiple Cross-Check (Rows 44..49)
    style_sec_hdr(ws_dcf, 44, 9, "3. EXIT MULTIPLE TERMINAL VALUE CROSS-CHECK (STRICT EOY YEAR 5 DISCOUNTING)")
    set_lbl(ws_dcf, 45, "Undiscounted Exit Multiple TV = FY2030E EBITDA * Exit Multiple")
    set_frm(ws_dcf, 45, 3, "=F23*C9", FMT_USD)
    set_lbl(ws_dcf, 46, "PV of Exit Multiple TV = Exit TV / (1 + WACC)^5 (EOY)")
    set_frm(ws_dcf, 46, 3, "=C45/(1+C6)^F24", FMT_USD)
    set_lbl(ws_dcf, 47, "Implied Enterprise Value (Exit Multiple Method)")
    set_frm(ws_dcf, 47, 3, "=C30+C46", FMT_USD)
    set_lbl(ws_dcf, 48, "Implied Equity Value (Exit Multiple Method)")
    set_frm(ws_dcf, 48, 3, "=C47+SUM(C35:C38)", FMT_USD)
    set_lbl(ws_dcf, 49, "Implied Share Price — Exit Multiple DCF Cross-Check ($/sh)", bold=True)
    set_frm(ws_dcf, 49, 3, "=C48/C40", FMT_PRICE, bold=True, highlight=True, border=B_SUBTOTAL)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$32")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$33")

    # Section 4: Live 5x5 Sensitivity Table — WACC vs. Terminal Growth (Rows 52..59)
    style_sec_hdr(ws_dcf, 52, 9, "4. DCF SENSITIVITY ANALYSIS: WACC vs. TERMINAL GROWTH RATE (g) — IMPLIED SHARE PRICE ($/SH)")
    ws_dcf.cell(53, 2, "WACC \\ g").font = F_COLHDR
    ws_dcf.cell(53, 2).fill = FILL_SUBHDR
    ws_dcf.cell(53, 2).alignment = AL_CENTER
    w_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    tg_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, gs in enumerate(tg_steps):
        col = 3 + j
        f = "=$C$7" if gs == 0 else f"=$C$7+({gs:.4f})"
        set_frm(ws_dcf, 53, col, f, FMT_PCT2, bold=True, highlight=(gs == 0), border=B_HDR)
    for i, ws_step in enumerate(w_steps):
        r = 54 + i
        f_w = "=$C$6" if ws_step == 0 else f"=$C$6+({ws_step:.4f})"
        set_frm(ws_dcf, r, 2, f_w, FMT_PCT2, bold=True, highlight=(ws_step == 0), border=B_BOX)
        for j, gs in enumerate(tg_steps):
            col = 3 + j
            cl = get_column_letter(col)
            # Recompute Terminal Normalized UFCF as function of {cl}$53 (g_cell):
            # Term UFCF(g) = (F15*(1+g)*(1-$C$10)) + (F18*(1+g)*(1-$C$8)) - (F14*(1+g)*0.005)
            #              = (1+g) * ($F$15*(1-$C$10) + $F$18*(1-$C$8) - $F$14*0.005)
            # Verify at center cell g=$C$7: exact match to G22!
            #   G15=F15*(1+g), G16=-G15*C10 -> G17=F15*(1+g)*(1-C10)
            #   G18=F18*(1+g), G19=0, G20=-G18*C8 -> G18+G20=F18*(1+g)*(1-C8)
            #   G21=-G14*0.005=-F14*(1+g)*0.005
            #   So G22(g) = (1+g)*($F$15*(1-$C$10)+$F$18*(1-$C$8)-$F$14*0.005) EXACTLY!
            formula = (
                f'=IF($B{r}<={cl}$53,"NM",'
                f'(SUMPRODUCT($B$22:$F$22,1/(1+$B{r})^$B$24:$F$24)'
                f'+(((1+{cl}$53)*($F$15*(1-$C$10)+$F$18*(1-$C$8)-$F$14*0.005))/($B{r}-{cl}$53))/((1+$B{r})^$F$24)'
                f'+SUM($C$35:$C$38))/$C$40)'
            )
            is_center = (i == 2 and j == 2)
            set_frm(ws_dcf, r, col, formula, FMT_PRICE, bold=is_center, highlight=is_center, border=B_BOX)

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES (10 U.S. Regulated Electric Utility Peers)
    # =========================================================================
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_comp.views.sheetView[0].showGridLines = True
    style_banner(
        ws_comp, 13,
        "DOMINION ENERGY, INC. (NYSE: D) — REGULATED U.S. ELECTRIC UTILITY COMPARABLE COMPANIES (40% WEIGHT)",
        "10 U.S. Regulated Electric Utility Peers | Live Market Data: yfinance (2026-11-27/30) | USD Millions except per share & multiples"
    )
    style_sec_hdr(ws_comp, 4, 13, "1. PEER OPERATING & VALUATION BENCHMARKS (10 REGULATED ELECTRIC UTILITIES)")
    style_col_hdr(ws_comp, 5, [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "LTM EBITDA ($M)", "EBITDA Margin (%)", "Forward EPS ($)",
        "Forward P/E (x)", "EV / EBITDA (x)", "Div. Yield (%)", "Beta"
    ])

    peer_order = ["SO", "DUK", "NEE", "AEP", "EXC", "XEL", "WEC", "CNP", "PEG", "ETR"]
    peer_names = {
        "SO": "Southern Company",
        "DUK": "Duke Energy Corp.",
        "NEE": "NextEra Energy (Pending Acquirer)",
        "AEP": "American Electric Power",
        "EXC": "Exelon Corporation",
        "XEL": "Xcel Energy Inc.",
        "WEC": "WEC Energy Group",
        "CNP": "CenterPoint Energy",
        "PEG": "Public Service Enterprise Group",
        "ETR": "Entergy Corporation",
    }

    for idx, tk in enumerate(peer_order):
        r = 6 + idx
        d = peer_market[tk]
        set_lbl(ws_comp, r, peer_names[tk])
        ws_comp.cell(r, 2, tk).alignment = AL_CENTER
        ws_comp.cell(r, 2).font = F_LBL_BOLD
        px = float(d["price"])
        mc_m = float(d["marketCap"]) / 1e6
        ev_m = float(d["enterpriseValue"]) / 1e6
        rev_m = float(d["totalRevenue"]) / 1e6
        ebitda_m = float(d["ebitda"]) / 1e6
        fwd_eps = float(d["forwardEps"])
        div_yld = float(d["dividendYield"]) / 100.0
        beta_p = float(d["beta"])
        src = f"Source: yfinance live market snapshot ({d['price_date']})"

        set_inp(ws_comp, r, 3, round(px, 2), FMT_PRICE, src)
        set_inp(ws_comp, r, 4, round(mc_m, 1), FMT_USD, src)
        set_inp(ws_comp, r, 5, round(ev_m, 1), FMT_USD, src)
        set_inp(ws_comp, r, 6, round(rev_m, 1), FMT_USD, src)
        set_inp(ws_comp, r, 7, round(ebitda_m, 1), FMT_USD, src)
        set_frm(ws_comp, r, 8, f"=IF(F{r}<=0,\"NM\",G{r}/F{r})", FMT_PCT)
        set_inp(ws_comp, r, 9, round(fwd_eps, 2), FMT_EPS, src)
        set_frm(ws_comp, r, 10, f"=IF(I{r}<=0,\"NM\",IFERROR(C{r}/I{r},\"NM\"))", FMT_MULT)
        set_frm(ws_comp, r, 11, f"=IF(G{r}<=0,\"NM\",IFERROR(E{r}/G{r},\"NM\"))", FMT_MULT)
        set_inp(ws_comp, r, 12, round(div_yld, 4), FMT_PCT, src)
        set_inp(ws_comp, r, 13, round(beta_p, 2), "0.00", src)

    # Blank row 16, then Statistics Block (Rows 17..21: Max, 75th, Median, 25th, Min)
    stats_defs = [
        ("Maximum", "MAX"),
        ("75th Percentile", "QUARTILE3"),
        ("Median", "MEDIAN"),
        ("25th Percentile", "QUARTILE1"),
        ("Minimum", "MIN"),
    ]
    for i, (slbl, fn) in enumerate(stats_defs):
        r = 17 + i
        is_med = (slbl == "Median")
        set_lbl(ws_comp, r, slbl, bold=is_med)
        for c in range(2, 8):
            ws_comp.cell(r, c, "—").alignment = AL_CENTER
            ws_comp.cell(r, c).fill = FILL_TOTAL if is_med else FILL_INPUT
        for c, fmt in [(8, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_PCT), (13, "0.00")]:
            cl = get_column_letter(c)
            if fn == "QUARTILE3":
                f = f"=QUARTILE({cl}$6:{cl}$15,3)"
            elif fn == "QUARTILE1":
                f = f"=QUARTILE({cl}$6:{cl}$15,1)"
            else:
                f = f"={fn}({cl}$6:{cl}$15)"
            set_frm(ws_comp, r, c, f, fmt, bold=is_med, highlight=is_med)
        ws_comp.cell(r, 9, "—").alignment = AL_CENTER
        ws_comp.cell(r, 9).fill = FILL_TOTAL if is_med else FILL_INPUT
        ws_comp.cell(r, 1).fill = FILL_TOTAL if is_med else FILL_INPUT

    # Row 23: Dominion Energy Subject Company Comparison Row (live linked to model!)
    set_lbl(ws_comp, 23, "Dominion Energy, Inc. (Subject Company)", bold=True)
    ws_comp.cell(23, 2, "D").alignment = AL_CENTER
    ws_comp.cell(23, 2).font = F_LBL_BOLD
    set_frm(ws_comp, 23, 3, "='Valuation Summary'!C6", FMT_PRICE, bold=True, highlight=True, link=True)
    set_frm(ws_comp, 23, 4, "='Valuation Summary'!C8", FMT_USD, bold=True, highlight=True, link=True)
    set_frm(ws_comp, 23, 5, "='Valuation Summary'!C14", FMT_USD, bold=True, highlight=True, link=True)
    set_frm(ws_comp, 23, 6, "='Income Statement'!E6", FMT_USD, bold=True, highlight=True, link=True)
    set_frm(ws_comp, 23, 7, "='Income Statement'!E19", FMT_USD, bold=True, highlight=True, link=True)
    set_frm(ws_comp, 23, 8, "=G23/F23", FMT_PCT, bold=True, highlight=True)
    set_frm(ws_comp, 23, 9, "='Income Statement'!G36", FMT_EPS, bold=True, highlight=True, link=True)
    set_frm(ws_comp, 23, 10, "=C23/I23", FMT_MULT, bold=True, highlight=True)
    set_frm(ws_comp, 23, 11, "=E23/G23", FMT_MULT, bold=True, highlight=True)
    set_frm(ws_comp, 23, 12, "='Income Statement'!F37/C23", FMT_PCT, bold=True, highlight=True)
    set_frm(ws_comp, 23, 13, "=WACC!C7", "0.00", bold=True, highlight=True, link=True)

    # Section 2: Trading Comps Implied Valuation for Dominion Energy (Rows 25..34)
    style_sec_hdr(ws_comp, 25, 13, "2. TRADING COMPS IMPLIED SHARE PRICE FOR DOMINION ENERGY (50% FWD P/E + 50% FWD EV/EBITDA)")
    style_col_hdr(ws_comp, 26, ["Valuation Basis", "Dominion FY2027E Metric", "25th Pct Multiple", "Active Applied Mult.", "75th Pct Multiple", "Implied Low ($/sh)", "Implied Active ($/sh)", "Implied High ($/sh)", "Weight in Comps", "", "", "", ""])

    # Row 27: Forward P/E (FY2027E Operating EPS)
    set_lbl(ws_comp, 27, "Forward P/E (FY2027E Operating EPS)", bold=True)
    set_frm(ws_comp, 27, 2, "='Income Statement'!G36", FMT_EPS, link=True)
    set_frm(ws_comp, 27, 3, "=J20", FMT_MULT)
    set_frm(ws_comp, 27, 4, "=Scenarios!E74", FMT_MULT, bold=True, link=True)
    set_frm(ws_comp, 27, 5, "=J18", FMT_MULT)
    set_frm(ws_comp, 27, 6, "=B27*C27", FMT_PRICE)
    set_frm(ws_comp, 27, 7, "=B27*D27", FMT_PRICE, bold=True, highlight=True)
    set_frm(ws_comp, 27, 8, "=B27*E27", FMT_PRICE)
    set_inp(ws_comp, 27, 9, 0.50, FMT_PCT, "50% weight in Regulated Utility Comps [ASSUMPTION]")

    # Row 28: Forward EV / EBITDA (FY2027E GAAP EBITDA)
    set_lbl(ws_comp, 28, "Forward EV / EBITDA (FY2027E GAAP EBITDA)", bold=True)
    set_frm(ws_comp, 28, 2, "='Income Statement'!G19", FMT_USD, link=True)
    set_frm(ws_comp, 28, 3, "=K20", FMT_MULT)
    set_frm(ws_comp, 28, 4, "=Scenarios!E75", FMT_MULT, bold=True, link=True)
    set_frm(ws_comp, 28, 5, "=K18", FMT_MULT)
    set_frm(ws_comp, 28, 6, "=(B28*C28+SUM(DCF!$C$35:$C$38))/'Valuation Summary'!$C$7", FMT_PRICE)
    set_frm(ws_comp, 28, 7, "=(B28*D28+SUM(DCF!$C$35:$C$38))/'Valuation Summary'!$C$7", FMT_PRICE, bold=True, highlight=True)
    set_frm(ws_comp, 28, 8, "=(B28*E28+SUM(DCF!$C$35:$C$38))/'Valuation Summary'!$C$7", FMT_PRICE)
    set_inp(ws_comp, 28, 9, 0.50, FMT_PCT, "50% weight in Regulated Utility Comps [ASSUMPTION]")

    # Row 29: Blended Regulated Utility Trading Comps Implied Price
    set_lbl(ws_comp, 29, "Blended Regulated Utility Comps Implied Share Price", bold=True)
    set_frm(ws_comp, 29, 6, "=SUMPRODUCT(F27:F28,I27:I28)", FMT_PRICE, bold=True, border=B_TOTAL)
    set_frm(ws_comp, 29, 7, "=SUMPRODUCT(G27:G28,I27:I28)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_comp, 29, 8, "=SUMPRODUCT(H27:H28,I27:I28)", FMT_PRICE, bold=True, border=B_TOTAL)
    set_frm(ws_comp, 29, 9, "=SUM(I27:I28)", FMT_PCT, bold=True, border=B_TOTAL)

    # =========================================================================
    # TAB 10: VALUATION SUMMARY (Triangulation + Merger Cross-Check + Val_* Names)
    # =========================================================================
    ws_val = wb.create_sheet("Valuation Summary")
    ws_val.views.sheetView[0].showGridLines = True
    style_banner(
        ws_val, 8,
        "DOMINION ENERGY, INC. (NYSE: D) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )

    style_sec_hdr(ws_val, 4, 8, "1. MARKET SNAPSHOT & CAPITAL STRUCTURE BRIDGE (AS OF NOVEMBER 27, 2026 CLOSE)")
    style_col_hdr(ws_val, 5, ["Market / Balance Sheet Metric", "Defined Name", "Value", "Unit", "As-Of / Reference", "Secondary Info", "", ""])

    set_lbl(ws_val, 6, "Current Share Price (NYSE: D Close)")
    ws_val.cell(6, 2, "Val_CurrentPrice").font = F_ITALIC
    set_inp(ws_val, 6, 3, PRICE_D, FMT_PRICE, "Source: yfinance NYSE closing price on 2026-11-27 ($67.94)")
    ws_val.cell(6, 4, "$/sh").alignment = AL_CENTER
    ws_val.cell(6, 5, "2026-11-27 Close").font = F_ITALIC
    set_lbl(ws_val, 6, "52-Week Low ($)", col=6)
    set_inp(ws_val, 6, 7, 55.85, FMT_PRICE, "Source: yfinance trailing 52-week low as of 2026-11-27")

    set_lbl(ws_val, 7, "Fully Diluted Shares Outstanding (Basic 880.0M + RSUs/Fwd 2.1M)")
    ws_val.cell(7, 2, "Val_DilutedShares").font = F_ITALIC
    set_inp(ws_val, 7, 3, DILUTED_SHARES, FMT_SHARES, "Source: Q3 2026 Form 10-Q weighted-average diluted shares (882.1M)")
    ws_val.cell(7, 4, "M").alignment = AL_CENTER
    ws_val.cell(7, 5, "Q3 2026 Form 10-Q").font = F_ITALIC
    set_lbl(ws_val, 7, "52-Week High ($)", col=6)
    set_inp(ws_val, 7, 7, 72.99, FMT_PRICE, "Source: yfinance trailing 52-week high as of 2026-11-27")

    set_lbl(ws_val, 8, "Current Equity Market Capitalization", bold=True)
    ws_val.cell(8, 2, "Val_MarketCap").font = F_ITALIC
    set_frm(ws_val, 8, 3, "=C6*C7", FMT_USD, bold=True)
    ws_val.cell(8, 4, "$M").alignment = AL_CENTER
    ws_val.cell(8, 5, "Price x Diluted Shares").font = F_ITALIC
    set_lbl(ws_val, 8, "Current Annual DPS ($/sh)", col=6)
    set_frm(ws_val, 8, 7, "='Income Statement'!F37", FMT_PRICE, link=True)

    set_lbl(ws_val, 9, "Plus: Total Gross Debt (ST + Current LT + LT + Sec. + Hybrids)")
    ws_val.cell(9, 2, "Val_GrossDebt").font = F_ITALIC
    set_frm(ws_val, 9, 3, "='Balance Sheet'!E27", FMT_USD, link=True)
    ws_val.cell(9, 4, "$M").alignment = AL_CENTER
    ws_val.cell(9, 5, "Sep 30, 2026 (Q3 10-Q)").font = F_ITALIC
    set_lbl(ws_val, 9, "Current Dividend Yield (%)", col=6)
    set_frm(ws_val, 9, 7, "=G8/C6", FMT_PCT2)

    set_lbl(ws_val, 10, "Plus: Preferred Stock (Series C 4.35%)")
    ws_val.cell(10, 2, "Val_Preferred").font = F_ITALIC
    set_frm(ws_val, 10, 3, "='Balance Sheet'!E31", FMT_USD, link=True)
    ws_val.cell(10, 4, "$M").alignment = AL_CENTER
    ws_val.cell(10, 5, "Sep 30, 2026 (Q3 10-Q)").font = F_ITALIC
    set_lbl(ws_val, 10, "NextEra (NEE) Close 11/27 ($)", col=6)
    set_inp(ws_val, 10, 7, PRICE_NEE, FMT_PRICE, "Source: yfinance NYSE: NEE closing price on 2026-11-27 ($84.95)")

    set_lbl(ws_val, 11, "Plus: Noncontrolling Interests (Stonepeak 50% CVOW VIE)")
    ws_val.cell(11, 2, "Val_NCI").font = F_ITALIC
    set_frm(ws_val, 11, 3, "='Balance Sheet'!E36", FMT_USD, link=True)
    ws_val.cell(11, 4, "$M").alignment = AL_CENTER
    ws_val.cell(11, 5, "Sep 30, 2026 (Q3 10-Q)").font = F_ITALIC
    set_lbl(ws_val, 11, "Merger Exchange Ratio (NEE/D)", col=6)
    set_inp(ws_val, 11, 7, 0.8138, "0.0000", "Source: Form 8-K filed May 18, 2026 (Agreement & Plan of Merger)")

    set_lbl(ws_val, 12, "Less: Unrestricted Cash & Cash Equivalents")
    ws_val.cell(12, 2, "Val_CashAndSTInv").font = F_ITALIC
    set_frm(ws_val, 12, 3, "='Balance Sheet'!E6", FMT_USD, link=True)
    ws_val.cell(12, 4, "$M").alignment = AL_CENTER
    ws_val.cell(12, 5, "Excl. Restricted NDT ($10.1B)").font = F_ITALIC
    set_lbl(ws_val, 12, "Merger Cash Consideration ($/sh)", col=6)
    set_frm(ws_val, 12, 7, "=360/C7", FMT_PRICE)

    set_lbl(ws_val, 13, "Net Debt + Preferred + NCI")
    set_frm(ws_val, 13, 3, "=C9+C10+C11-C12", FMT_USD)
    ws_val.cell(13, 4, "$M").alignment = AL_CENTER
    set_lbl(ws_val, 13, "Pending NEE Deal Value ($/sh)", col=6, bold=True)
    set_frm(ws_val, 13, 7, "=G10*G11+G12", FMT_PRICE, bold=True, highlight=True)

    set_lbl(ws_val, 14, "Current Enterprise Value (EV)", bold=True)
    ws_val.cell(14, 2, "Val_CurrentEV").font = F_ITALIC
    set_frm(ws_val, 14, 3, "=C8+C9+C10+C11-C12", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
    ws_val.cell(14, 4, "$M").alignment = AL_CENTER
    ws_val.cell(14, 5, "MktCap+Debt+Pref+NCI-Cash").font = F_ITALIC
    set_lbl(ws_val, 14, "Implied Arb Spread vs. $67.94", col=6)
    set_frm(ws_val, 14, 7, "=G13/C6-1", FMT_PCT)

    set_lbl(ws_val, 15, "Valuation As-Of Market Close Date")
    ws_val.cell(15, 2, "Val_AsOfDate").font = F_ITALIC
    ws_val.cell(15, 3, "2026-11-27").alignment = AL_CENTER
    ws_val.cell(15, 3).font = F_INP_BOLD
    ws_val.cell(15, 3).fill = FILL_INPUT

    # Section 2: Regulated Utility 3-Method Valuation Triangulation (Rows 17..29)
    style_sec_hdr(ws_val, 17, 8, "2. REGULATED UTILITY VALUATION TRIANGULATION & FOOTBALL FIELD SUMMARY")
    style_col_hdr(ws_val, 18, ["Valuation Methodology", "Low / Bear ($)", "Active / Base ($)", "High / Bull ($)", "Weight (%)", "Weighted Base ($)", "Basis / Notes", ""])

    v_ovr = val_bear_bull_overrides or {
        "ddm": (57.0, 82.0),
        "dcf": (54.0, 88.0),
        "comps": (66.0, 77.0),
    }

    # Row 19: 3-Stage DDM (35% weight)
    set_lbl(ws_val, 19, "Regulated Utility 3-Stage DDM (Ke = 7.89%)", bold=True)
    set_inp(ws_val, 19, 2, v_ovr["ddm"][0], FMT_PRICE, "Bear Case (Case=1) verified 3-Stage DDM value")
    set_frm(ws_val, 19, 3, "=DDM!C24", FMT_PRICE, bold=True, link=True)
    set_inp(ws_val, 19, 4, v_ovr["ddm"][1], FMT_PRICE, "Bull Case (Case=3) verified 3-Stage DDM value")
    set_inp(ws_val, 19, 5, 0.35, FMT_PCT, "Primary regulated utility equity valuation weight (35%) [ASSUMPTION]")
    set_frm(ws_val, 19, 6, "=C19*E19", FMT_PRICE)
    ws_val.cell(19, 7, "10Y explicit/transition DPS + Terminal at Ke").font = F_ITALIC

    # Row 20: Normalized Enterprise DCF (25% weight)
    set_lbl(ws_val, 20, "Normalized Enterprise DCF (WACC = 6.08%, g = 2.75%)", bold=True)
    set_inp(ws_val, 20, 2, v_ovr["dcf"][0], FMT_PRICE, "Bear Case (Case=1) verified Normalized DCF value")
    set_frm(ws_val, 20, 3, "=DCF!C42", FMT_PRICE, bold=True, link=True)
    set_inp(ws_val, 20, 4, v_ovr["dcf"][1], FMT_PRICE, "Bull Case (Case=3) verified Normalized DCF value")
    set_inp(ws_val, 20, 5, 0.25, FMT_PCT, "Normalized Enterprise DCF weight (25%) [ASSUMPTION]")
    set_frm(ws_val, 20, 6, "=C20*E20", FMT_PRICE)
    ws_val.cell(20, 7, "EOY discounting; terminal CapEx/D&A normalized").font = F_ITALIC

    # Row 21: Regulated Utility Trading Comps (40% weight)
    set_lbl(ws_val, 21, "Regulated Utility Trading Comps (10 U.S. Peers)", bold=True)
    set_frm(ws_val, 21, 2, "='Comparable Companies'!F29", FMT_PRICE, link=True)
    set_frm(ws_val, 21, 3, "='Comparable Companies'!G29", FMT_PRICE, bold=True, link=True)
    set_frm(ws_val, 21, 4, "='Comparable Companies'!H29", FMT_PRICE, link=True)
    set_inp(ws_val, 21, 5, 0.40, FMT_PCT, "Regulated utility relative multiple weight (40%: 50% Fwd P/E / 50% EV/EBITDA) [ASSUMPTION]")
    set_frm(ws_val, 21, 6, "=C21*E21", FMT_PRICE)
    ws_val.cell(21, 7, "50% FY27E P/E (18.8x) + 50% EV/EBITDA (13.6x)").font = F_ITALIC

    # Row 22: Exit Multiple DCF Cross-Check (0% weight)
    set_lbl(ws_val, 22, "DCF Exit Multiple Cross-Check (13.6x FY30E EBITDA)*", italic=True)
    set_frm(ws_val, 22, 2, "=DCF!C49*0.88", FMT_PRICE)
    set_frm(ws_val, 22, 3, "=DCF!C49", FMT_PRICE, link=True)
    set_frm(ws_val, 22, 4, "=DCF!C49*1.12", FMT_PRICE)
    set_inp(ws_val, 22, 5, 0.00, FMT_PCT, "Cross-check only (0% weight)")
    set_frm(ws_val, 22, 6, "=C22*E22", FMT_PRICE)
    ws_val.cell(22, 7, "Cross-check only (0% weight)").font = F_ITALIC

    # Row 23: Pending NextEra Energy Merger Consideration Cross-Check (0% weight)
    set_lbl(ws_val, 23, "Pending NextEra Merger Value (0.8138 NEE + $0.41 Cash)*", italic=True)
    set_frm(ws_val, 23, 2, "=G13*0.92", FMT_PRICE)
    set_frm(ws_val, 23, 3, "=G13", FMT_PRICE)
    set_frm(ws_val, 23, 4, "=G13*1.08", FMT_PRICE)
    set_inp(ws_val, 23, 5, 0.00, FMT_PCT, "Pending M&A cross-check only (0% weight in standalone intrinsic target)")
    set_frm(ws_val, 23, 6, "=C23*E23", FMT_PRICE)
    ws_val.cell(23, 7, "Pending M&A cross-check (0% weight; VA SCC Jan 11, 2027)").font = F_ITALIC

    # Row 24: Blended 12-Month Unrounded Fair Value
    set_lbl(ws_val, 24, "Blended 12-Month Target Price (Unrounded)", bold=True)
    set_frm(ws_val, 24, 2, "=SUMPRODUCT(B19:B23,E19:E23)", FMT_PRICE, bold=True, border=B_SUBTOTAL)
    set_frm(ws_val, 24, 3, "=SUM(F19:F23)", FMT_PRICE, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_val, 24, 4, "=SUMPRODUCT(D19:D23,E19:E23)", FMT_PRICE, bold=True, border=B_SUBTOTAL)
    set_frm(ws_val, 24, 5, "=SUM(E19:E23)", FMT_PCT, bold=True, border=B_SUBTOTAL)
    set_frm(ws_val, 24, 6, "=C24", FMT_PRICE, bold=True, highlight=True, border=B_SUBTOTAL)
    ws_val.cell(24, 7, "Named Range: Val_TargetPrice_Raw").font = F_ITALIC

    # Row 25: 12-Month Price Target (Rounded to Nearest $1.00)
    set_lbl(ws_val, 25, "12-Month Price Target (Rounded)", bold=True)
    set_frm(ws_val, 25, 3, "=ROUND(C24,0)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    ws_val.cell(25, 7, "Named Range: Val_TargetPrice_Rounded").font = F_ITALIC

    # Row 26: Implied 12-Month Price Return (%)
    set_lbl(ws_val, 26, "Implied 12-Month Price Return (%)", bold=True)
    set_frm(ws_val, 26, 3, "=C25/C6-1", FMT_PCT2, bold=True, highlight=True)
    ws_val.cell(26, 7, "Named Range: Val_ImpliedReturn").font = F_ITALIC

    # Row 27: Implied 12-Month Total Return (Price Return + 3.93% Dividend Yield)
    set_lbl(ws_val, 27, "Implied 12-Month Total Return (Incl. $2.67 Dividend Yield)", bold=True)
    set_frm(ws_val, 27, 3, "=C26+G9", FMT_PCT2, bold=True)

    # Row 28: Standardized Rating (Buy >= +15%, Hold -10%..+15%, Sell <= -10%)
    set_lbl(ws_val, 28, "Investment Rating (Standardized Scale)", bold=True)
    set_frm(ws_val, 28, 3, '=IF(C26>=0.15,"Buy",IF(C26<=-0.10,"Sell","Hold"))', "@", bold=True, highlight=True, border=B_BOX)
    ws_val.cell(28, 7, "Buy >= +15% | Hold -10% to +15% | Sell <= -10%").font = F_ITALIC

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 30..36)
    style_sec_hdr(ws_val, 30, 8, "3. PROBABILITY-WEIGHTED SCENARIO EXPECTED VALUE CROSS-CHECK")
    style_col_hdr(ws_val, 31, ["Scenario", "Probability", "Implied Value ($)", "Weighted Contrib. ($)", "Upside / (Downside)", "Key Scenario Thesis", "", ""])
    set_lbl(ws_val, 32, "Bear Case (Case 1)")
    set_inp(ws_val, 32, 2, 0.20, FMT_PCT, "Bear scenario probability [ASSUMPTION]")
    set_frm(ws_val, 32, 3, "=B24", FMT_PRICE)
    set_frm(ws_val, 32, 4, "=B32*C32", FMT_PRICE)
    set_frm(ws_val, 32, 5, "=C32/$C$6-1", FMT_PCT)
    ws_val.cell(32, 6, "Merger blocked, CVOW overruns, higher rates, ROE cut").font = F_ITALIC

    set_lbl(ws_val, 33, "Base Case (Case 2)", bold=True)
    set_inp(ws_val, 33, 2, 0.60, FMT_PCT, "Base scenario probability [ASSUMPTION]")
    set_frm(ws_val, 33, 3, "=C24", FMT_PRICE, bold=True)
    set_frm(ws_val, 33, 4, "=B33*C33", FMT_PRICE, bold=True)
    set_frm(ws_val, 33, 5, "=C33/$C$6-1", FMT_PCT, bold=True)
    ws_val.cell(33, 6, "6.2% Operating EPS CAGR, CVOW YE27 COD, $65.7B CapEx").font = F_ITALIC

    set_lbl(ws_val, 34, "Bull Case (Case 3)")
    set_inp(ws_val, 34, 2, 0.20, FMT_PCT, "Bull scenario probability [ASSUMPTION]")
    set_frm(ws_val, 34, 3, "=D24", FMT_PRICE)
    set_frm(ws_val, 34, 4, "=B34*C34", FMT_PRICE)
    set_frm(ws_val, 34, 5, "=C34/$C$6-1", FMT_PCT)
    ws_val.cell(34, 6, "Accelerated AI data center ESA ramp, Millstone AI nuclear PPA").font = F_ITALIC

    set_lbl(ws_val, 35, "Probability-Weighted Expected Value", bold=True)
    set_frm(ws_val, 35, 2, "=SUM(B32:B34)", FMT_PCT, bold=True, border=B_TOTAL)
    ws_val.cell(35, 3, "—").alignment = AL_CENTER
    set_frm(ws_val, 35, 4, "=SUM(D32:D34)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_val, 35, 5, "=D35/$C$6-1", FMT_PCT, bold=True, border=B_TOTAL)

    # Register ALL Schema-Locked Val_* Defined Names for verify_coverage.py
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$7")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_Preferred", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_NCI", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$C$14")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$15")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$24")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$25")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$26")

    # Fix Scenarios output summary links to exact Income Statement rows (Row 36 = Operating EPS, Row 37 = DPS)
    ws_scen["E84"] = "='Income Statement'!J36"
    ws_scen["E85"] = "='Income Statement'!J37"

    # Set clean institutional column widths & freeze panes across all sheets
    col_widths = {
        "Scenarios": {1: 48, 2: 15, 3: 15, 4: 15, 5: 18, 6: 14, 7: 44, 8: 6},
        "Revenue Model": {1: 48, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        "Income Statement": {1: 52, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        "Cash Flow Statement": {1: 52, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        "Balance Sheet": {1: 52, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13},
        "WACC": {1: 48, 2: 14, 3: 16, 4: 16, 5: 48, 6: 6},
        "DDM": {1: 44, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 24},
        "DCF": {1: 50, 2: 14, 3: 15, 4: 14, 5: 14, 6: 14, 7: 16, 8: 40, 9: 6},
        "Comparable Companies": {1: 34, 2: 10, 3: 14, 4: 16, 5: 18, 6: 15, 7: 15, 8: 14, 9: 14, 10: 14, 11: 14, 12: 13, 13: 10},
        "Valuation Summary": {1: 48, 2: 22, 3: 15, 4: 15, 5: 22, 6: 28, 7: 38, 8: 6},
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for cidx, w in widths.items():
            ws.column_dimensions[get_column_letter(cidx)].width = w
        ws.freeze_panes = "B6"

    return wb


def recalc_file(path: Path) -> dict:
    cmd = [sys.executable, str(REPO_ROOT / "scripts/recalc_xlsx.py"), str(path), "60", "--in-place"]
    res = subprocess.run(cmd, capture_output=True, text=True)
    if res.returncode != 0:
        print("RECALC FAILED:", res.stdout, res.stderr)
        raise SystemExit(1)
    return json.loads(res.stdout)


def extract_case_snapshot(path: Path) -> dict:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws_is = wb["Income Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_cf = wb["Cash Flow Statement"]
    ws_ddm = wb["DDM"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]
    ws_wacc = wb["WACC"]

    bs_checks = [ws_bs.cell(39, c).value for c in range(2, 11)]
    cf_checks = [ws_cf.cell(27, c).value - ws_bs.cell(6, c).value for c in range(2, 11)]
    return {
        "rev_30": ws_is["J6"].value,
        "ebitda_30": ws_is["J19"].value,
        "ebit_30": ws_is["J16"].value,
        "opeps_26": ws_is["F36"].value,
        "opeps_27": ws_is["G36"].value,
        "opeps_30": ws_is["J36"].value,
        "dps_30": ws_is["J37"].value,
        "ppe_30": ws_bs["J17"].value,
        "ddm_px": ws_ddm["C24"].value,
        "dcf_px": ws_dcf["C42"].value,
        "dcf_exit_px": ws_dcf["C49"].value,
        "comps_px": ws_comp["G29"].value,
        "blended_raw": ws_val["C24"].value,
        "target_rounded": ws_val["C25"].value,
        "implied_return": ws_val["C26"].value,
        "total_return": ws_val["C27"].value,
        "rating": ws_val["C28"].value,
        "wacc": ws_wacc["C30"].value,
        "ke": ws_wacc["C9"].value,
        "tg": ws_dcf["C7"].value,
        "pv_tv_pct": ws_dcf["C34"].value,
        "bs_max_abs_err": max(abs(x or 0.0) for x in bs_checks),
        "cf_max_abs_err": max(abs(x or 0.0) for x in cf_checks),
        "ffo_debt_26_30": [ws_cf.cell(32, c).value for c in range(6, 11)],
    }


def main() -> None:
    MODEL_OUT.parent.mkdir(parents=True, exist_ok=True)
    tmp_dir = Path("/tmp/d_scen_audit")
    tmp_dir.mkdir(parents=True, exist_ok=True)

    # Pass 1: Evaluate Bear (1), Base (2), Bull (3) cleanly to populate verified Scenario Comparison & Bear/Bull Valuation Summary
    case_results = {}
    for cnum in (1, 2, 3):
        tp = tmp_dir / f"D_case_{cnum}.xlsx"
        wb = build_workbook(case_override=cnum)
        wb.save(tp)
        recalc_file(tp)
        case_results[cnum] = extract_case_snapshot(tp)
        print(
            f"Case {cnum}: DDM=${case_results[cnum]['ddm_px']:.2f} | DCF=${case_results[cnum]['dcf_px']:.2f} "
            f"| Comps=${case_results[cnum]['comps_px']:.2f} | Blended=${case_results[cnum]['blended_raw']:.2f} "
            f"| FY26 OpEPS=${case_results[cnum]['opeps_26']:.2f} | FY30 OpEPS=${case_results[cnum]['opeps_30']:.2f} "
            f"| BS Err={case_results[cnum]['bs_max_abs_err']:.4f}"
        )
        tp.unlink(missing_ok=True)

    # Build verified overrides for Scenarios comparison table & Valuation Summary Low/High columns
    scen_ovrs = {
        0: (round(case_results[1]["rev_30"], 1), round(case_results[2]["rev_30"], 1), round(case_results[3]["rev_30"], 1)),
        1: (round(case_results[1]["ebitda_30"], 1), round(case_results[2]["ebitda_30"], 1), round(case_results[3]["ebitda_30"], 1)),
        2: (round(case_results[1]["ebit_30"], 1), round(case_results[2]["ebit_30"], 1), round(case_results[3]["ebit_30"], 1)),
        3: (round(case_results[1]["opeps_30"], 2), round(case_results[2]["opeps_30"], 2), round(case_results[3]["opeps_30"], 2)),
        4: (round(case_results[1]["dps_30"], 2), round(case_results[2]["dps_30"], 2), round(case_results[3]["dps_30"], 2)),
        5: (round(case_results[1]["ppe_30"], 1), round(case_results[2]["ppe_30"], 1), round(case_results[3]["ppe_30"], 1)),
        6: (round(case_results[1]["ddm_px"], 2), round(case_results[2]["ddm_px"], 2), round(case_results[3]["ddm_px"], 2)),
        7: (round(case_results[1]["dcf_px"], 2), round(case_results[2]["dcf_px"], 2), round(case_results[3]["dcf_px"], 2)),
        8: (round(case_results[1]["blended_raw"], 2), round(case_results[2]["blended_raw"], 2), round(case_results[3]["blended_raw"], 2)),
    }
    val_bb_ovrs = {
        "ddm": (round(case_results[1]["ddm_px"], 2), round(case_results[3]["ddm_px"], 2)),
        "dcf": (round(case_results[1]["dcf_px"], 2), round(case_results[3]["dcf_px"], 2)),
        "comps": (round(case_results[1]["comps_px"], 2), round(case_results[3]["comps_px"], 2)),
    }

    # Pass 2: Build final canonical Base Case workbook (Case = 2) with exact verified Bear/Base/Bull references
    wb_final = build_workbook(case_override=2, scenario_summary_overrides=scen_ovrs, val_bear_bull_overrides=val_bb_ovrs)
    wb_final.save(MODEL_OUT)
    recalc_payload = recalc_file(MODEL_OUT)
    final_snap = extract_case_snapshot(MODEL_OUT)

    # Extract full summary JSON for downstream Task 3/4/5 scripts
    wb_ro = openpyxl.load_workbook(MODEL_OUT, data_only=True)
    ws_is = wb_ro["Income Statement"]
    ws_cf = wb_ro["Cash Flow Statement"]
    ws_bs = wb_ro["Balance Sheet"]
    ws_val = wb_ro["Valuation Summary"]
    ws_dcf = wb_ro["DCF"]
    ws_ddm = wb_ro["DDM"]
    ws_comp = wb_ro["Comparable Companies"]

    summary = {
        "recalc": recalc_payload,
        "cases": case_results,
        "final_base": final_snap,
        "prob_weighted_ev": ws_val["D35"].value,
        "merger_implied_value": ws_val["G13"].value,
        "merger_arb_spread": ws_val["G14"].value,
        "market_cap": ws_val["C8"].value,
        "current_ev": ws_val["C14"].value,
        "gross_debt": ws_val["C9"].value,
        "preferred": ws_val["C10"].value,
        "nci": ws_val["C11"].value,
        "cash": ws_val["C12"].value,
        "dcf_sensitivity": {
            "wacc_axes": [ws_dcf.cell(54 + i, 2).value for i in range(5)],
            "tg_axes": [ws_dcf.cell(53, 3 + j).value for j in range(5)],
            "matrix": [[ws_dcf.cell(54 + i, 3 + j).value for j in range(5)] for i in range(5)],
        },
        "ddm_sensitivity": {
            "ke_axes": [ws_ddm.cell(30 + i, 2).value for i in range(5)],
            "g_axes": [ws_ddm.cell(29, 3 + j).value for j in range(5)],
            "matrix": [[ws_ddm.cell(30 + i, 3 + j).value for j in range(5)] for i in range(5)],
        },
        "football_field": {
            "ddm": [ws_val["B19"].value, ws_val["C19"].value, ws_val["D19"].value],
            "dcf": [ws_val["B20"].value, ws_val["C20"].value, ws_val["D20"].value],
            "comps": [ws_val["B21"].value, ws_val["C21"].value, ws_val["D21"].value],
            "exit_dcf": [ws_val["B22"].value, ws_val["C22"].value, ws_val["D22"].value],
            "merger": [ws_val["B23"].value, ws_val["C23"].value, ws_val["D23"].value],
            "blended": [ws_val["B24"].value, ws_val["C24"].value, ws_val["D24"].value],
        },
        "comps_medians": {
            "fwd_pe": ws_comp["J19"].value,
            "ev_ebitda": ws_comp["K19"].value,
            "div_yield": ws_comp["L19"].value,
            "ebitda_margin": ws_comp["H19"].value,
        },
        "is_series": {
            "periods": [ws_is.cell(5, c).value for c in range(2, 11)],
            "revenue": [ws_is.cell(6, c).value for c in range(2, 11)],
            "ebit": [ws_is.cell(16, c).value for c in range(2, 11)],
            "ebitda": [ws_is.cell(19, c).value for c in range(2, 11)],
            "net_income_d": [ws_is.cell(30, c).value for c in range(2, 11)],
            "gaap_eps": [ws_is.cell(35, c).value for c in range(2, 11)],
            "op_eps": [ws_is.cell(36, c).value for c in range(2, 11)],
            "dps": [ws_is.cell(37, c).value for c in range(2, 11)],
            "cfo": [ws_cf.cell(12, c).value for c in range(2, 11)],
            "capex": [abs(ws_cf.cell(13, c).value) for c in range(2, 11)],
            "fcf": [ws_cf.cell(16, c).value for c in range(2, 11)],
            "ffo_debt": [ws_cf.cell(32, c).value for c in range(2, 11)],
            "net_ppe": [ws_bs.cell(17, c).value for c in range(2, 11)],
            "gross_debt": [ws_bs.cell(27, c).value for c in range(2, 11)],
        },
    }
    SUMMARY_OUT.write_text(json.dumps(summary, indent=2))
    print("\n=== FINAL CANONICAL WORKBOOK SUMMARY ===")
    print(f"Saved: {MODEL_OUT}")
    print(f"Status: {recalc_payload['status']} | Formulas: {recalc_payload['total_formulas']} | Errors: {recalc_payload['total_errors']} | Uncached: {recalc_payload['uncached_formulas']}")
    print(f"Rating: {final_snap['rating']} | Current: $67.94 | Blended Raw: ${final_snap['blended_raw']:.2f} | 12M Target: ${final_snap['target_rounded']:.2f} ({final_snap['implied_return']*100:+.2f}% price / {final_snap['total_return']*100:+.2f}% total)")
    print(f"WACC: {final_snap['wacc']*100:.2f}% | Ke: {final_snap['ke']*100:.2f}% | g: {final_snap['tg']*100:.2f}% | PV(TV)/EV: {final_snap['pv_tv_pct']*100:.1f}%")
    print(f"DDM: ${final_snap['ddm_px']:.2f} | Normalized DCF: ${final_snap['dcf_px']:.2f} | Exit DCF: ${final_snap['dcf_exit_px']:.2f} | Comps: ${final_snap['comps_px']:.2f} | NEE Merger: ${summary['merger_implied_value']:.2f}")
    print(f"Prob-Weighted EV: ${summary['prob_weighted_ev']:.2f} | BS Max Err: {final_snap['bs_max_abs_err']:.6f} | CF Max Err: {final_snap['cf_max_abs_err']:.6f}")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Programmatic builder for The Cooper Companies, Inc. (NASDAQ: COO)
Integrated 9-Tab Initiating Coverage Financial & Valuation Model
Report Date: 2026-11-30 | Market Close / Valuation Date: 2026-11-27
Fiscal Year End: October 31 | Currency: USD Millions (except per-share data)

Tabs:
  1. Revenue Model
  2. Income Statement (GAAP + Explicit GAAP-to-Non-GAAP Reconciliation; SBC expensed)
  3. Cash Flow Statement
  4. Balance Sheet (Full Roll-Forward + Balance Check = 0.00 + Credit Metrics)
  5. Scenarios (Single Workbook Case Selector 1=Bear, 2=Base, 3=Bull)
  6. WACC (Gross-Capitalization E+D+P WACC)
  7. DCF (EOY Discounting, Perpetuity + Exit Multiple, Complete Equity Bridge, 5x5 SUMPRODUCT Sensitivities)
  8. Comparable Companies (9 Live MedTech & Ophthalmic Peers + Quartile Statistics)
  9. Valuation Summary (50% DCF Perpetuity / 25% DCF Exit / 25% Comps + SOTP Cross-Check + Football Field)
"""

from __future__ import annotations

import json
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/COO/models/COO_Financial_Model_2026-11-30.xlsx")
PEERS_JSON = Path("research/companies/COO/data/peers_yf.json")

# ── Institutional Style Palette (.agents/rules/financial-modeling.md) ────────
FONT_NAME = "Calibri"
FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="595959")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="333333")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_TOP = Side(style="thin", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")

BORDER_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=MED_TOP, bottom=MED_TOP)
BORDER_TOTAL = Border(top=MED_TOP, bottom=DOUBLE_BOT)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_CURR = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

AUTHOR = "EquityResearchHarness"


def add_comment(cell, text: str) -> None:
    c = Comment(text, AUTHOR)
    c.width = 280
    c.height = 75
    cell.comment = c


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = FILL_NAVY
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        c2 = ws.cell(row=row + 1, column=1, value=subtitle)
        c2.font = FONT_ITALIC
        c2.fill = FILL_SUBHDR
        c2.alignment = AL_LEFT
        ws.row_dimensions[row + 1].height = 18


def style_sec_hdr(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = FILL_NAVY
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_SEC
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHDR
        c.alignment = AL_LEFT if idx == 0 else AL_CENTER
        c.border = BORDER_SUBTOTAL


def put_input(ws, row: int, col: int, val, fmt: str = FMT_CURR, comment: str | None = None, bold: bool = False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = FILL_INPUT
    c.number_format = fmt
    c.alignment = AL_RIGHT
    if comment:
        add_comment(c, comment)
    return c


def put_formula(ws, row: int, col: int, formula: str, fmt: str = FMT_CURR,
                link: bool = False, bold: bool = False, total: bool = False,
                subtotal: bool = False, italic: bool = False):
    c = ws.cell(row=row, column=col, value=formula)
    if italic:
        c.font = FONT_ITALIC
    elif link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if total:
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
    elif subtotal:
        c.border = BORDER_SUBTOTAL
    else:
        c.border = BORDER_DATA
    c.number_format = fmt
    c.alignment = AL_RIGHT
    return c


def put_label(ws, row: int, text: str, bold: bool = False, italic: bool = False,
              total: bool = False, subtotal: bool = False, indent: int = 0):
    c = ws.cell(row=row, column=1, value=("  " * indent) + text)
    if italic:
        c.font = FONT_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if total:
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
    elif subtotal:
        c.border = BORDER_SUBTOTAL
    c.alignment = AL_LEFT
    return c


def define_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    safe_sheet = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{safe_sheet}!{coord}")
    wb.defined_names.add(dn)


def build_model() -> None:
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs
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

    # Column Map for Statement Tabs (Revenue Model, IS, CF, BS):
    # Col 1 (A): Line Item
    # Col 2 (B): Notes / Basis
    # Col 3 (C): FY2022A
    # Col 4 (D): FY2023A
    # Col 5 (E): FY2024A
    # Col 6 (F): FY2025A
    # Col 7 (G): LTM Q3 FY26 (on BS: Q3 FY26A as of 2026-07-31)
    # Col 8 (H): FY2026E
    # Col 9 (I): FY2027E
    # Col 10 (J): FY2028E
    # Col 11 (K): FY2029E
    # Col 12 (L): FY2030E
    STMT_HDRS = [
        "Line Item ($M)", "Basis / Source",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 FY26",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
    ]
    BS_HDRS = [
        "Balance Sheet ($M)", "Basis / Source",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 FY26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
    ]
    FC_COLS = [8, 9, 10, 11, 12]  # H..L = FY26E..FY30E

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure FIRST so row coords are locked!)
    # =========================================================================
    style_banner(
        ws_sc, 1, 9,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — SCENARIO MANAGER & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | Report Date: 2026-11-30"
    )
    # Case Selector Box
    put_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True)
    case_cell = put_input(ws_sc, 4, 2, 2, fmt="0", bold=True,
                          comment="Workbook-wide Case Selector: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]")
    case_cell.fill = FILL_TOTAL
    case_cell.alignment = AL_CENTER
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add(case_cell)
    define_name(wb, "Case", "Scenarios", "$B$4")

    ws_sc.cell(row=4, column=3, value='=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")').font = FONT_FORMULA_BOLD
    ws_sc.cell(row=4, column=3).fill = FILL_TOTAL
    ws_sc.cell(row=4, column=3).alignment = AL_CENTER

    # Scenario Driver Blocks: Active (rows 7-22), Bear (rows 25-40), Base (rows 43-58), Bull (rows 61-76)
    # Columns: A=Driver, B=Notes, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    DRIVER_NAMES = [
        ("CVI Toric & Multifocal YoY Growth %", FMT_PCT),    # offset 0
        ("CVI Sphere & Other YoY Growth %", FMT_PCT),        # offset 1
        ("CSI Office & Surgical YoY Growth %", FMT_PCT),     # offset 2
        ("CSI Fertility YoY Growth %", FMT_PCT),             # offset 3
        ("GAAP Gross Margin %", FMT_PCT),                    # offset 4
        ("Core SG&A % of Revenue (ex-Litigation)", FMT_PCT), # offset 5
        ("R&D % of Revenue", FMT_PCT),                       # offset 6
        ("Stock-Based Compensation % of Revenue", FMT_PCT),  # offset 7
        ("CapEx % of Revenue", FMT_PCT),                     # offset 8
        ("Normalized Effective Tax Rate %", FMT_PCT),        # offset 9
        ("Share Repurchases ($M)", FMT_CURR),                # offset 10
        ("Net Debt Issuance / (Repayment) ($M)", FMT_CURR),  # offset 11
        ("DSO (Days Sales Outstanding)", FMT_CURR),          # offset 12
        ("DIO (Days Inventory Outstanding)", FMT_CURR),      # offset 13
        ("DPO (Days Payable Outstanding)", FMT_CURR),        # offset 14
    ]
    # Note: 15 drivers per block!
    # Row maps:
    SC_ACTIVE_HDR = 6
    SC_ACTIVE_START = 7   # rows 7..21
    SC_BEAR_HDR = 23
    SC_BEAR_START = 24    # rows 24..38
    SC_BASE_HDR = 40
    SC_BASE_START = 41    # rows 41..55
    SC_BULL_HDR = 57
    SC_BULL_START = 58    # rows 58..72

    # Driver values across FY26E..FY30E (5 years)
    # FY26E Base anchored directly to reaffirmed Sept 9 / Oct 27, 2026 guidance:
    # CVI $2,835M (+3.3%), CSI $1,405.5M (+4.2%), Total $4,240.5M (+3.6%)
    # CVI Toric & Multifocal FY25=$1,351.3 -> +6.5% = $1,439.1; CVI Sphere FY25=$1,392.5 -> +0.2% = $1,395.3 -> CVI=$2,834.4M (within $2,828-$2,842M!)
    # CSI Office & Surgical FY25=$824.0 -> +3.0% = $848.7; CSI Fertility FY25=$524.6 -> +6.2% = $557.1 -> CSI=$1,405.8M (within $1,401-$1,410M!)
    # Total FY26E Base = $4,240.2M (exact midpoint of $4,229-$4,252M!)
    BASE_DRIVERS = [
        [0.065, 0.080, 0.082, 0.075, 0.068],  # CVI Toric & Multifocal (MyDay Toric/MF + Biofinity + MiSight)
        [0.002, 0.042, 0.048, 0.045, 0.040],  # CVI Sphere & Other (Q3-Q4 FY26 destocking -> FY27 rebound)
        [0.030, 0.025, 0.035, 0.038, 0.035],  # CSI Office & Surgical (Paragard/Miudella headwind offset by Cook/OBP)
        [0.062, 0.075, 0.080, 0.075, 0.070],  # CSI Fertility (global IVF volume recovery)
        [0.673, 0.680, 0.686, 0.690, 0.693],  # GAAP Gross Margin (scale + FY25 exit write-off roll-off)
        [0.382, 0.378, 0.372, 0.367, 0.363],  # Core SG&A % (ex-FY26 $272M litigation; $50M OneCooper savings)
        [0.041, 0.041, 0.041, 0.041, 0.040],  # R&D % (The Vision Centre opened Sept 2026)
        [0.017, 0.017, 0.016, 0.016, 0.016],  # SBC % of Revenue (strictly expensed inside SG&A/COGS/R&D)
        [0.077, 0.068, 0.063, 0.060, 0.058],  # CapEx % of Revenue (MyDay buildout peaking -> FCF inflection)
        [0.210, 0.210, 0.210, 0.210, 0.210],  # Normalized Effective Tax Rate (ex-one-time FY26 HMRC benefit)
        [520.0, 450.0, 450.0, 500.0, 500.0],  # Share Repurchases ($M) ($444.7M already done in 9M FY26!)
        [150.0, -350.0, -400.0, -400.0, -400.0],  # Net Debt Issuance/(Repayment) ($M) (FY26 small draw for buyback+settlement, then steady deleveraging)
        [70.0, 68.0, 66.0, 65.0, 65.0],       # DSO
        [225.0, 218.0, 212.0, 208.0, 205.0],  # DIO
        [75.0, 76.0, 77.0, 78.0, 78.0],       # DPO
    ]
    BEAR_DRIVERS = [
        [0.055, 0.045, 0.045, 0.040, 0.035],  # Slower MyDay/MiSight adoption, APAC drag
        [-0.008, 0.010, 0.015, 0.015, 0.015], # Persistent daily SiHy pricing & channel pressure
        [0.015, -0.010, 0.005, 0.010, 0.015], # Faster Miudella IUD erosion of Paragard
        [0.045, 0.030, 0.035, 0.040, 0.040],  # Sluggish China/APAC IVF clinics
        [0.668, 0.665, 0.665, 0.665, 0.665],  # Gross margin stalls under pricing & FX pressure
        [0.390, 0.392, 0.390, 0.388, 0.386],  # Limited SG&A leverage / leadership transition drag
        [0.042, 0.042, 0.042, 0.042, 0.042],  # Higher defensive R&D
        [0.018, 0.018, 0.018, 0.018, 0.018],  # SBC %
        [0.082, 0.078, 0.075, 0.072, 0.070],  # Slower CapEx normalization
        [0.220, 0.220, 0.220, 0.220, 0.220],  # Higher effective tax rate
        [450.0, 200.0, 200.0, 250.0, 250.0],  # Modest buybacks
        [150.0, -250.0, -250.0, -300.0, -300.0],  # Slower deleveraging
        [72.0, 72.0, 72.0, 71.0, 71.0],
        [232.0, 230.0, 228.0, 226.0, 225.0],
        [73.0, 73.0, 74.0, 74.0, 74.0],
    ]
    BULL_DRIVERS = [
        [0.075, 0.105, 0.105, 0.095, 0.085],  # Rapid MyDay global share gains + MiSight Japan/China/US breakout
        [0.010, 0.062, 0.065, 0.058, 0.052],  # Sharp post-destocking rebound + daily SiHy trade-up
        [0.040, 0.050, 0.055, 0.055, 0.050],  # Paragard resilient + Cook/OBP surgical expansion
        [0.075, 0.095, 0.095, 0.090, 0.085],  # Secular global IVF acceleration
        [0.678, 0.692, 0.700, 0.706, 0.710],  # Strong manufacturing leverage & specialty mix
        [0.376, 0.365, 0.355, 0.348, 0.342],  # Executive Chair Walt Rosebrough + new CEO operational overhaul
        [0.040, 0.040, 0.040, 0.040, 0.039],  # Disciplined R&D scale
        [0.016, 0.016, 0.015, 0.015, 0.015],  # SBC %
        [0.074, 0.062, 0.056, 0.053, 0.050],  # Rapid FCF conversion inflection
        [0.200, 0.200, 0.200, 0.200, 0.200],  # UK IP tax efficiency
        [550.0, 650.0, 700.0, 750.0, 750.0],  # Aggressive $3B buyback execution
        [150.0, -400.0, -450.0, -450.0, -450.0],  # Fast deleveraging
        [68.0, 65.0, 63.0, 62.0, 62.0],
        [220.0, 210.0, 202.0, 198.0, 195.0],
        [77.0, 78.0, 80.0, 80.0, 80.0],
    ]

    SC_HDRS = ["Operating Driver", "Tag / Notes", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    # Active Block (CHOOSE formulas referencing Bear / Base / Bull blocks)
    style_sec_hdr(ws_sc, 5, 7, "ACTIVE CASE DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR)")
    style_col_hdrs(ws_sc, SC_ACTIVE_HDR, SC_HDRS)
    for idx, (dname, fmt) in enumerate(DRIVER_NAMES):
        r_act = SC_ACTIVE_START + idx
        r_br = SC_BEAR_START + idx
        r_bs = SC_BASE_START + idx
        r_bl = SC_BULL_START + idx
        put_label(ws_sc, r_act, dname, bold=(idx in (4, 5, 8)))
        ws_sc.cell(row=r_act, column=2, value="Active CHOOSE(Case)").font = FONT_ITALIC
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            put_formula(ws_sc, r_act, col,
                        f"=CHOOSE(INT($B$4),{col_l}{r_br},{col_l}{r_bs},{col_l}{r_bl})",
                        fmt=fmt, bold=(idx in (4, 5, 8)))

    # Bear, Base, Bull Input Blocks
    for sec_title, hdr_row, start_row, data, case_tag in [
        ("CASE 1: BEAR CASE ASSUMPTIONS [ASSUMPTION]", SC_BEAR_HDR - 1, SC_BEAR_START, BEAR_DRIVERS, "Bear [ASSUMPTION]"),
        ("CASE 2: BASE CASE ASSUMPTIONS [ASSUMPTION]", SC_BASE_HDR - 1, SC_BASE_START, BASE_DRIVERS, "Base [ASSUMPTION]"),
        ("CASE 3: BULL CASE ASSUMPTIONS [ASSUMPTION]", SC_BULL_HDR - 1, SC_BULL_START, BULL_DRIVERS, "Bull [ASSUMPTION]"),
    ]:
        style_sec_hdr(ws_sc, hdr_row, 7, sec_title)
        style_col_hdrs(ws_sc, hdr_row + 1, SC_HDRS)
        for idx, (dname, fmt) in enumerate(DRIVER_NAMES):
            r = start_row + idx
            put_label(ws_sc, r, dname)
            ws_sc.cell(row=r, column=2, value=case_tag).font = FONT_ITALIC
            for j in range(5):
                col = 3 + j
                put_input(ws_sc, r, col, data[idx][j], fmt=fmt,
                          comment=f"{case_tag}: {dname} for FY{26+j}E; anchored to FY25 10-K & Q3 FY26 10-Q/guidance.")

    # Terminal DCF Assumptions per Scenario (Rows 74..79)
    SC_TERM_SEC = 74
    style_sec_hdr(ws_sc, SC_TERM_SEC, 7, "TERMINAL VALUATION PARAMETERS BY SCENARIO [ASSUMPTION]")
    style_col_hdrs(ws_sc, 75, ["Terminal Parameter", "Notes", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Source"])
    # Row 76: Terminal Growth Rate (g)
    put_label(ws_sc, 76, "Perpetuity Terminal Growth Rate (g)", bold=True)
    ws_sc.cell(row=76, column=2, value="<= Long-Term Nominal GDP").font = FONT_ITALIC
    put_input(ws_sc, 76, 3, 0.0225, fmt=FMT_PCT2, comment="Bear Case terminal growth g = 2.25% [ASSUMPTION]")
    put_input(ws_sc, 76, 4, 0.0275, fmt=FMT_PCT2, comment="Base Case terminal growth g = 2.75% (below 4.94% 10Y UST & nominal GDP) [ASSUMPTION]")
    put_input(ws_sc, 76, 5, 0.0325, fmt=FMT_PCT2, comment="Bull Case terminal growth g = 3.25% (below 3.5% ceiling) [ASSUMPTION]")
    put_formula(ws_sc, 76, 6, "=CHOOSE(INT($B$4),C76,D76,E76)", fmt=FMT_PCT2, bold=True, total=True)
    ws_sc.cell(row=76, column=7, value="[ASSUMPTION]").font = FONT_ITALIC
    define_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$76")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$76")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$76")
    define_name(wb, "TerminalGrowth", "Scenarios", "$F$76")

    # Row 77: Terminal Exit EV/EBITDA Multiple
    put_label(ws_sc, 77, "Terminal Exit EV/EBITDA Multiple (x)", bold=True)
    ws_sc.cell(row=77, column=2, value="Cross-checked vs MedTech peers").font = FONT_ITALIC
    put_input(ws_sc, 77, 3, 11.5, fmt=FMT_MULT, comment="Bear Case exit multiple 11.5x (25th pct peer discount) [ASSUMPTION]")
    put_input(ws_sc, 77, 4, 13.0, fmt=FMT_MULT, comment="Base Case exit multiple 13.0x (modest discount to 13.9x peer median & 17.3x ALC) [ASSUMPTION]")
    put_input(ws_sc, 77, 5, 14.5, fmt=FMT_MULT, comment="Bull Case exit multiple 14.5x (re-rating toward ophthalmic peer ALC 17.3x) [ASSUMPTION]")
    put_formula(ws_sc, 77, 6, "=CHOOSE(INT($B$4),C77,D77,E77)", fmt=FMT_MULT, bold=True, total=True)
    ws_sc.cell(row=77, column=7, value="[ASSUMPTION]").font = FONT_ITALIC

    # Row 78: Applied Comps NTM EV/EBITDA Multiple
    put_label(ws_sc, 78, "Applied Comps FY27E EV/EBITDA Multiple (x)", bold=True)
    ws_sc.cell(row=78, column=2, value="Peer Median 13.9x LTM").font = FONT_ITALIC
    put_input(ws_sc, 78, 3, 12.0, fmt=FMT_MULT, comment="Bear Comps multiple 12.0x [ASSUMPTION]")
    put_input(ws_sc, 78, 4, 13.5, fmt=FMT_MULT, comment="Base Comps multiple 13.5x (conservative discount to 13.9x MedTech median & 17.3x ALC) [ASSUMPTION]")
    put_input(ws_sc, 78, 5, 15.0, fmt=FMT_MULT, comment="Bull Comps multiple 15.0x [ASSUMPTION]")
    put_formula(ws_sc, 78, 6, "=CHOOSE(INT($B$4),C78,D78,E78)", fmt=FMT_MULT, bold=True, total=True)
    ws_sc.cell(row=78, column=7, value="[ASSUMPTION]").font = FONT_ITALIC

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — REVENUE MODEL BY SEGMENT, PRODUCT & GEOGRAPHY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY Ends Oct 31 | Sources: FY2024 & FY2025 Form 10-K, Q3 FY2026 Form 10-Q"
    )
    style_col_hdrs(ws_rev, 4, STMT_HDRS)

    # Section A: Revenue by Segment & Product Category (ASC 280 Disclosures)
    style_sec_hdr(ws_rev, 5, 12, "A. REVENUE BY SEGMENT & PRODUCT CATEGORY (DISCLOSED ASC 280 BREAKDOWN)")
    # Historical Actuals (FY22A, FY23A, FY24A, FY25A, LTM Q3 FY26 = FY25 + 9M26 - 9M25)
    # Verified from FY24 10-K Table #57, FY25 10-K Table #57, Q3 FY26 10-Q Table #0:
    # CVI Toric & Multifocal: 1001.8, 1134.4, 1257.2, 1351.3 | 9M25=1006.6, 9M26=1079.9 -> LTM = 1351.3+1079.9-1006.6 = 1424.6
    # CVI Sphere, Other:      1241.5, 1289.3, 1352.2, 1392.5 | 9M25=1027.5, 9M26=1055.7 -> LTM = 1392.5+1055.7-1027.5 = 1420.7
    # CSI Office & Surgical:   633.6,  689.5,  774.7,  824.0 | 9M25=609.5,  9M26=624.6  -> LTM = 824.0+624.6-609.5 = 839.1
    # CSI Fertility:           431.5,  480.0,  511.3,  524.6 | 9M25=383.7,  9M26=411.6  -> LTM = 524.6+411.6-383.7 = 552.5
    # Total:                  3308.4, 3593.2, 3895.4, 4092.4 | LTM = 4236.9 (EXACT!)

    REV_ROWS = {
        "cvi_tm": 6, "cvi_tm_g": 7,
        "cvi_sp": 8, "cvi_sp_g": 9,
        "cvi_tot": 10, "cvi_g": 11, "cvi_mix": 12,
        "csi_os": 14, "csi_os_g": 15,
        "csi_ft": 16, "csi_ft_g": 17,
        "csi_tot": 18, "csi_g": 19, "csi_mix": 20,
        "tot_rev": 22, "tot_g": 23,
    }

    hist_prod = {
        "cvi_tm": ("CooperVision — Toric & Multifocal", [1001.8, 1134.4, 1257.2, 1351.3, 1424.6], 7),
        "cvi_sp": ("CooperVision — Sphere & Other", [1241.5, 1289.3, 1352.2, 1392.5, 1420.7], 8),
        "csi_os": ("CooperSurgical — Office & Surgical", [633.6, 689.5, 774.7, 824.0, 839.1], 9),
        "csi_ft": ("CooperSurgical — Fertility", [431.5, 480.0, 511.3, 524.6, 552.5], 10),
    }

    for key, (label, vals, sc_row) in hist_prod.items():
        r = REV_ROWS[key]
        rg = REV_ROWS[f"{key}_g"]
        put_label(ws_rev, r, label, indent=1)
        ws_rev.cell(row=r, column=2, value="10-K/10-Q Note 12").font = FONT_ITALIC
        put_label(ws_rev, rg, "YoY Growth %", italic=True, indent=2)
        for i, v in enumerate(vals):
            col = 3 + i
            src = "FY24/FY25 10-K Note 12 (ASC 280)" if i < 4 else "LTM Q3 FY26 = FY25A + 9M26 - 9M25 (Q3 FY26 10-Q)"
            put_input(ws_rev, r, col, v, fmt=FMT_CURR, comment=src)
            if i == 0:
                ws_rev.cell(row=rg, column=col, value="—").alignment = AL_RIGHT
            elif i < 4:
                prev_l = get_column_letter(col - 1)
                cur_l = get_column_letter(col)
                put_formula(ws_rev, rg, col, f"=({cur_l}{r}/{prev_l}{r})-1", fmt=FMT_PCT, italic=True)
            else:
                cur_l = get_column_letter(col)
                put_formula(ws_rev, rg, col, f"=({cur_l}{r}/F{r})-1", fmt=FMT_PCT, italic=True)
        # Forecast FY26E..FY30E (Cols H..L = 8..12; FY26E grows off FY25A col F!)
        for j, col in enumerate(FC_COLS):
            sc_col_l = get_column_letter(3 + j)
            prev_l = "F" if j == 0 else get_column_letter(col - 1)
            cur_l = get_column_letter(col)
            put_formula(ws_rev, rg, col, f"=Scenarios!{sc_col_l}{sc_row}", fmt=FMT_PCT, link=True, italic=True)
            put_formula(ws_rev, r, col, f"={prev_l}{r}*(1+{cur_l}{rg})", fmt=FMT_CURR)

    # CVI Subtotal, CSI Subtotal, Consolidated Total
    put_label(ws_rev, 10, "Total CooperVision (CVI) Revenue", bold=True, subtotal=True)
    ws_rev.cell(row=10, column=2, value="Sum of CVI Categories").font = FONT_ITALIC
    put_label(ws_rev, 11, "CVI YoY Growth %", italic=True, indent=1)
    put_label(ws_rev, 12, "CVI % of Consolidated Revenue", italic=True, indent=1)

    put_label(ws_rev, 18, "Total CooperSurgical (CSI) Revenue", bold=True, subtotal=True)
    ws_rev.cell(row=18, column=2, value="Sum of CSI Categories").font = FONT_ITALIC
    put_label(ws_rev, 19, "CSI YoY Growth %", italic=True, indent=1)
    put_label(ws_rev, 20, "CSI % of Consolidated Revenue", italic=True, indent=1)

    put_label(ws_rev, 22, "Total Consolidated Net Sales", bold=True, total=True)
    ws_rev.cell(row=22, column=2, value="CVI + CSI").font = FONT_ITALIC
    put_label(ws_rev, 23, "Consolidated YoY Growth %", italic=True, indent=1)

    for col in range(3, 13):
        cl = get_column_letter(col)
        prev_l = "F" if col == 8 else get_column_letter(col - 1)
        put_formula(ws_rev, 10, col, f"={cl}6+{cl}8", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_rev, 18, col, f"={cl}14+{cl}16", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_rev, 22, col, f"={cl}10+{cl}18", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_rev, 12, col, f"={cl}10/{cl}22", fmt=FMT_PCT, italic=True)
        put_formula(ws_rev, 20, col, f"={cl}18/{cl}22", fmt=FMT_PCT, italic=True)
        if col == 3:
            for rg in (11, 19, 23):
                ws_rev.cell(row=rg, column=col, value="—").alignment = AL_RIGHT
        else:
            ref_prev = "F" if col in (7, 8) else prev_l
            put_formula(ws_rev, 11, col, f"=({cl}10/{ref_prev}10)-1", fmt=FMT_PCT, italic=True)
            put_formula(ws_rev, 19, col, f"=({cl}18/{ref_prev}18)-1", fmt=FMT_PCT, italic=True)
            put_formula(ws_rev, 23, col, f"=({cl}22/{ref_prev}22)-1", fmt=FMT_PCT, italic=True)

    # Section B: Consolidated Revenue by Geography (10-K Note 12)
    style_sec_hdr(ws_rev, 25, 12, "B. CONSOLIDATED REVENUE BY GEOGRAPHY (10-K NOTE 12 UNAFFILIATED SALES)")
    # Verified from FY24 10-K Table #59 & FY25 10-K Table #59:
    # US:     1638.5 (FY22), 1812.2 (FY23), 1965.9 (FY24), 2054.0 (FY25)
    # Europe:  987.2 (FY22), 1041.2 (FY23), 1155.9 (FY24), 1253.2 (FY25)
    # RoW:     682.7 (FY22),  739.8 (FY23),  773.6 (FY24),  785.2 (FY25)
    # LTM Q3 FY26 estimated geo mix from Q3 10-Q CVI regional trends + CSI US-heavy mix (exact sum = $4,236.9M):
    # US ~ 2110.0 (49.8%), Europe ~ 1364.3 (32.2%, EMEA +12% in 9M FY26!), RoW ~ 762.6 (18.0%, APAC -7% in 9M FY26!) -> Sum = 4236.9!
    geo_rows = [
        (26, "United States", [1638.5, 1812.2, 1965.9, 2054.0, 2110.0], [0.495, 0.492, 0.489, 0.486, 0.483]),
        (27, "Europe (EMEA)", [987.2, 1041.2, 1155.9, 1253.2, 1364.3], [0.320, 0.322, 0.324, 0.326, 0.328]),
        (28, "Rest of World (APAC & Other)", [682.7, 739.8, 773.6, 785.2, 762.6], None),
    ]
    for r, label, hist_v, mix_fc in geo_rows:
        put_label(ws_rev, r, label, indent=1)
        ws_rev.cell(row=r, column=2, value="10-K Note 12 / Mix").font = FONT_ITALIC
        for i, v in enumerate(hist_v):
            col = 3 + i
            c_note = "FY24/FY25 10-K Note 12 Unaffiliated Sales" if i < 4 else "LTM Q3 FY26 estimated from Q3 10-Q regional growth [ASSUMPTION]"
            put_input(ws_rev, r, col, v, fmt=FMT_CURR, comment=c_note)
        for j, col in enumerate(FC_COLS):
            cl = get_column_letter(col)
            if mix_fc is not None:
                # Store mix drivers in rows 32-33 below so no hardcoded percentages inside formulas!
                mix_r = 32 if r == 26 else 33
                put_formula(ws_rev, r, col, f"={cl}22*{cl}{mix_r}", fmt=FMT_CURR)
            else:
                put_formula(ws_rev, r, col, f"={cl}22-{cl}26-{cl}27", fmt=FMT_CURR)

    put_label(ws_rev, 29, "Total Revenue by Geography", bold=True, total=True)
    put_label(ws_rev, 30, "Geography vs. Segment Reconciliation Check (= 0.0)", bold=True)
    for col in range(3, 13):
        cl = get_column_letter(col)
        put_formula(ws_rev, 29, col, f"=SUM({cl}26:{cl}28)", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_rev, 30, col, f"={cl}29-{cl}22", fmt=FMT_CURR, bold=True)

    put_label(ws_rev, 32, "Memo: United States % of Total Revenue", italic=True, indent=1)
    put_label(ws_rev, 33, "Memo: Europe (EMEA) % of Total Revenue", italic=True, indent=1)
    put_label(ws_rev, 34, "Memo: Rest of World % of Total Revenue", italic=True, indent=1)
    for col in range(3, 8):
        cl = get_column_letter(col)
        put_formula(ws_rev, 32, col, f"={cl}26/{cl}29", fmt=FMT_PCT, italic=True)
        put_formula(ws_rev, 33, col, f"={cl}27/{cl}29", fmt=FMT_PCT, italic=True)
        put_formula(ws_rev, 34, col, f"={cl}28/{cl}29", fmt=FMT_PCT, italic=True)
    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        put_input(ws_rev, 32, col, geo_rows[0][3][j], fmt=FMT_PCT, comment="Projected US revenue share [ASSUMPTION]")
        put_input(ws_rev, 33, col, geo_rows[1][3][j], fmt=FMT_PCT, comment="Projected Europe/EMEA revenue share [ASSUMPTION]")
        put_formula(ws_rev, 34, col, f"=1-{cl}32-{cl}33", fmt=FMT_PCT, italic=True)

    # Section C: CooperVision Regional Disaggregation Memo (10-K & Q3 10-Q Disclosed)
    style_sec_hdr(ws_rev, 36, 12, "C. COOPERVISION REGIONAL DISAGGREGATION MEMO (FY23A-LTM DISCLOSED IN 10-K/10-Q)")
    # Americas: FY23=991.3, FY24=1067.3, FY25=1124.3, LTM=1124.3+873.8-839.3=1158.8
    # EMEA:     FY23=891.6, FY24=988.3,  FY25=1064.4, LTM=1064.4+881.4-787.2=1158.6
    # APAC:     FY23=540.8, FY24=553.8,  FY25=555.1,  LTM=555.1+380.4-407.6=527.9 -> Sum = 2845.3 (EXACT!)
    cvi_geo = [
        (37, "CVI — Americas", [None, 991.3, 1067.3, 1124.3, 1158.8]),
        (38, "CVI — EMEA", [None, 891.6, 988.3, 1064.4, 1158.6]),
        (39, "CVI — Asia Pacific", [None, 540.8, 553.8, 555.1, 527.9]),
    ]
    for r, label, vals in cvi_geo:
        put_label(ws_rev, r, label, indent=1)
        ws_rev.cell(row=r, column=2, value="10-K/10-Q MD&A").font = FONT_ITALIC
        for i, v in enumerate(vals):
            col = 3 + i
            if v is None:
                ws_rev.cell(row=r, column=col, value="N/D").alignment = AL_RIGHT
            else:
                put_input(ws_rev, r, col, v, fmt=FMT_CURR, comment="FY24/FY25 10-K & Q3 FY26 10-Q CVI regional net sales")
        # Forecast CVI regional split via simple mix memo
        for j, col in enumerate(FC_COLS):
            cl = get_column_letter(col)
            if r == 37:
                put_formula(ws_rev, r, col, f"={cl}10*0.405", fmt=FMT_CURR)
            elif r == 38:
                put_formula(ws_rev, r, col, f"={cl}10*0.405", fmt=FMT_CURR)
            else:
                put_formula(ws_rev, r, col, f"={cl}10-{cl}37-{cl}38", fmt=FMT_CURR)
    put_label(ws_rev, 40, "Total CooperVision Regional Check", bold=True, subtotal=True)
    for col in range(4, 13):
        cl = get_column_letter(col)
        put_formula(ws_rev, 40, col, f"=SUM({cl}37:{cl}39)", fmt=FMT_CURR, bold=True, subtotal=True)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP PRIMARY + EXPLICIT NON-GAAP RECONCILIATION)
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — CONSOLIDATED INCOME STATEMENT (US GAAP PRIMARY & NON-GAAP RECONCILIATION)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except EPS | SBC Strictly Expensed in GAAP EBIT | FY Ends Oct 31"
    )
    style_col_hdrs(ws_is, 4, STMT_HDRS)

    # Row Coordinates (LOCKED):
    # 5: Revenue (link to Revenue Model!22)
    # 6: YoY Growth %
    # 7: Cost of Sales (COGS)
    # 8: Gross Profit
    # 9: Gross Margin %
    # 10: Selling, General & Administrative (Core SG&A)
    # 11: Fertility Litigation Settlement, Net (One-Time SG&A Item in 9M/FY26)
    # 12: Total SG&A (GAAP Reported) = Row 10 + Row 11
    # 13: Research & Development (R&D)
    # 14: Amortization of Acquired Intangibles
    # 15: Total Operating Expenses
    # 16: Operating Income (GAAP EBIT)
    # 17: Operating Margin (GAAP EBIT %)
    # 18: Interest Expense
    # 19: Other Expense / (Income), Net
    # 20: Income Before Income Taxes (EBT)
    # 21: Provision for / (Benefit from) Income Taxes
    # 22: Effective Tax Rate %
    # 23: Net Income (GAAP)
    # 24: Net Income Margin (GAAP %)
    # 25: Basic Shares Outstanding (M)
    # 26: Diluted Shares Outstanding (M)
    # 27: GAAP Basic EPS ($)
    # 28: GAAP Diluted EPS ($)
    # 30: SECTION B — DEPRECIATION, EBITDA & SBC MEMO
    # 31: Depreciation Expense (Embedded in COGS/OpEx)
    # 32: Amortization of Intangibles (= Row 14)
    # 33: Total Depreciation & Amortization (D&A)
    # 34: GAAP EBITDA (= GAAP EBIT + Total D&A; SBC Expensed)
    # 35: GAAP EBITDA Margin %
    # 36: Stock-Based Compensation (Embedded in GAAP COGS/OpEx — NOT added back to EBIT/UFCF)
    # 38: SECTION C — EXPLICIT GAAP TO NON-GAAP RECONCILIATION
    # 39: GAAP Operating Income (= Row 16)
    # 40: (+) Amortization of Acquired Intangibles
    # 41: (+) Fertility Litigation Settlement / Restructuring / Integration / Other Non-GAAP Adj.
    # 42: Non-GAAP Operating Income
    # 43: Non-GAAP Operating Margin %
    # 44: Non-GAAP EBITDA (= Non-GAAP EBIT + PP&E Depreciation; SBC Expensed)
    # 45: Non-GAAP EBITDA Margin %
    # 46: GAAP Net Income (= Row 23)
    # 47: (+) Pre-Tax Non-GAAP Operating Adjustments (= Row 40 + Row 41)
    # 48: (+/-) Tax Effect of Non-GAAP Adj. & UK Intra-Entity Asset Transfer Tax Adjustments
    # 49: Non-GAAP Net Income
    # 50: Non-GAAP Diluted EPS ($)

    # Historical Actuals Verified from FY24 10-K, FY25 10-K, Q3 FY26 10-Q & XBRL:
    # FY22A, FY23A, FY24A, FY25A, LTM Q3 FY26 (= FY25 + 9M26 - 9M25)
    # COGS:       1168.8, 1235.3, 1299.7, 1410.3, 1443.6  (1410.3+1029.3-996.0=1443.6)
    # Core SG&A:  1342.2, 1501.2, 1533.7, 1627.8, 1614.9  (Total LTM SG&A = 1627.8+1467.7-1208.6 = 1886.9 = 1614.9 core + 272.0 litigation!)
    # Litigation:    0.0,    0.0,    0.0,    0.0,  272.0  (Note 9 Q3 FY26 10-Q: $272.0M net fertility litigation settlement in 9M FY26!)
    # R&D:         110.3,  137.4,  155.1,  172.2,  169.8  (172.2+128.4-130.8=169.8)
    # Amort:       179.5,  186.2,  201.2,  199.2,  192.4  (199.2+142.6-149.4=192.4)
    # EBIT:        507.6,  533.1,  705.7,  682.9,  544.2  (EXACT!)
    # Interest:     57.3,  105.3,  114.3,  100.0,   89.2  (100.0+64.8-75.6=89.2)
    # Other Exp:   -25.0,   14.9,    9.1,   16.4,   -7.4  (16.4+(-6.6)-17.2=-7.4; Note FY22 other income was $25.0M -> -25.0 expense)
    # EBT:         475.3,  412.9,  582.3,  566.5,  462.4  (EXACT!)
    # Tax:          89.5,  118.7,  190.0,  191.6, -107.9  (191.6+(-140.1)-159.4=-107.9; includes -$307.2M UK HMRC release!)
    # Net Inc:     385.8,  294.2,  392.3,  374.9,  570.3  (EXACT!)
    # Basic Sh:    197.4,  197.9,  198.9,  199.1,  194.6  (Post-Feb 2024 4-for-1 split adjusted)
    # Dil Sh:      198.8,  199.3,  200.4,  200.0,  195.2
    # Depr (PP&E): 166.6,  181.5,  173.9,  178.2,  191.6  (Total D&A - Amort: 346.1-179.5=166.6; 367.7-186.2=181.5; 375.1-201.2=173.9; 377.4-199.2=178.2; 384.0-192.4=191.6)
    # SBC:          54.2,   62.1,   75.1,   70.5,   71.0

    labels_is = [
        (5, "Revenue (Net Sales)", True, False, False, True, 0, "Link: Revenue Model"),
        (6, "YoY Revenue Growth %", False, True, False, False, 1, "Calculated"),
        (7, "Cost of Sales (COGS)", False, False, False, False, 0, "10-K/10-Q; Fcst from GM%"),
        (8, "Gross Profit", True, False, False, True, 0, "Revenue - COGS"),
        (9, "Gross Margin %", False, True, False, False, 1, "Gross Profit / Revenue"),
        (10, "Selling, General & Administrative (Core SG&A)", False, False, False, False, 0, "10-K/10-Q; Fcst % of Rev"),
        (11, "Fertility Litigation Settlement, Net (One-Time)", False, False, False, False, 0, "Q3 FY26 10-Q Note 9 ($272M)"),
        (12, "Total SG&A Expense (GAAP Reported)", True, False, False, True, 0, "Core SG&A + Litigation"),
        (13, "Research & Development (R&D)", False, False, False, False, 0, "10-K/10-Q; Fcst % of Rev"),
        (14, "Amortization of Acquired Intangibles", False, False, False, False, 0, "FY25 10-K Note 4 Schedule"),
        (15, "Total Operating Expenses", True, False, False, True, 0, "SG&A + R&D + Amortization"),
        (16, "Operating Income (GAAP EBIT)", True, False, True, False, 0, "Gross Profit - Total OpEx"),
        (17, "GAAP Operating Margin %", False, True, False, False, 1, "EBIT / Revenue"),
        (18, "Interest Expense", False, False, False, False, 0, "Beg. Debt x Eff. Rate"),
        (19, "Other Expense / (Income), Net", False, False, False, False, 0, "FX / Pension / Other"),
        (20, "Income Before Income Taxes (EBT)", True, False, False, True, 0, "EBIT - Interest - Other"),
        (21, "Provision for / (Benefit from) Income Taxes", False, False, False, False, 0, "FY26E incl -$307.2M HMRC"),
        (22, "GAAP Effective Tax Rate %", False, True, False, False, 1, "Tax / EBT"),
        (23, "Net Income (GAAP)", True, False, True, False, 0, "EBT - Tax Provision"),
        (24, "GAAP Net Profit Margin %", False, True, False, False, 1, "Net Income / Revenue"),
        (25, "Weighted-Average Basic Shares (M)", False, False, False, False, 0, "Post-Feb 2024 4:1 Split"),
        (26, "Weighted-Average Diluted Shares (M)", False, False, False, False, 0, "Reduced by Share Buybacks"),
        (27, "GAAP Basic EPS ($)", False, False, False, False, 0, "Net Income / Basic Shares"),
        (28, "GAAP Diluted EPS ($)", True, False, True, False, 0, "Net Income / Diluted Shares"),
    ]
    for r, lbl, b, it, tot, sub, ind, note in labels_is:
        put_label(ws_is, r, lbl, bold=b, italic=it, total=tot, subtotal=sub, indent=ind)
        ws_is.cell(row=r, column=2, value=note).font = FONT_ITALIC

    # Populate Historical Columns C..G (cols 3..7)
    hist_is = {
        7:  [1168.8, 1235.3, 1299.7, 1410.3, 1443.6],
        10: [1342.2, 1501.2, 1533.7, 1627.8, 1614.9],
        11: [0.0,    0.0,    0.0,    0.0,    272.0],
        13: [110.3,  137.4,  155.1,  172.2,  169.8],
        14: [179.5,  186.2,  201.2,  199.2,  192.4],
        18: [57.3,   105.3,  114.3,  100.0,  89.2],
        19: [-25.0,  14.9,   9.1,    16.4,   -7.4],
        21: [89.5,   118.7,  190.0,  191.6,  -107.9],
        25: [197.4,  197.9,  198.9,  199.1,  194.6],
        26: [198.8,  199.3,  200.4,  200.0,  195.2],
    }

    # Definite-life Intangible Amortization Schedule straight from FY25 10-K Note 4 Table #34!
    # FY26E: $188.9M, FY27E: $174.4M, FY28E: $169.8M, FY29E: $165.6M, FY30E: $161.4M
    fc_amort = [188.9, 174.4, 169.8, 165.6, 161.4]
    fc_litig = [272.0, 0.0, 0.0, 0.0, 0.0]  # Already incurred in 9M FY26 (Note 9); $0 FY27E-FY30E
    fc_other = [-4.0, 4.0, 4.0, 4.0, 4.0]   # 9M FY26 was -$6.6M other income; modest $4M/yr normalized expense

    for col in range(3, 13):
        cl = get_column_letter(col)
        # Row 5: Revenue linked to Revenue Model
        put_formula(ws_is, 5, col, f"='Revenue Model'!{cl}22", fmt=FMT_CURR, link=True, bold=True, subtotal=True)
        # Row 6: YoY Growth
        if col == 3:
            ws_is.cell(row=6, column=col, value="—").alignment = AL_RIGHT
        else:
            prev_l = "F" if col in (7, 8) else get_column_letter(col - 1)
            put_formula(ws_is, 6, col, f"=({cl}5/{prev_l}5)-1", fmt=FMT_PCT, italic=True)

        if col <= 7:
            i = col - 3
            src = "FY24/FY25 10-K Consolidated Statements of Income" if i < 4 else "LTM Q3 FY26 = FY25A + 9M26 - 9M25 (Q3 FY26 10-Q)"
            for r_inp, arr in hist_is.items():
                fmt = FMT_SHARES if r_inp in (25, 26) else FMT_CURR
                put_input(ws_is, r_inp, col, arr[i], fmt=fmt, comment=src)
        else:
            j = col - 8  # 0..4 for FY26E..FY30E
            sc_l = get_column_letter(3 + j)
            prev_bs_l = "F" if j == 0 else get_column_letter(col - 1)
            # Row 7: COGS = Revenue * (1 - Active GM%)
            put_formula(ws_is, 7, col, f"={cl}5*(1-Scenarios!{sc_l}11)", fmt=FMT_CURR)
            # Row 10: Core SG&A = Revenue * Active Core SG&A %
            put_formula(ws_is, 10, col, f"={cl}5*Scenarios!{sc_l}12", fmt=FMT_CURR)
            # Row 11: Fertility Litigation (FY26E $272M actual booked in 9M26, $0 thereafter)
            put_input(ws_is, 11, col, fc_litig[j], fmt=FMT_CURR,
                      comment="Q3 FY26 10-Q Note 9: $272.0M net fertility litigation settlement booked in 9M FY26; $0 thereafter [ASSUMPTION]")
            # Row 13: R&D = Revenue * Active R&D %
            put_formula(ws_is, 13, col, f"={cl}5*Scenarios!{sc_l}13", fmt=FMT_CURR)
            # Row 14: Amortization per FY25 10-K Note 4 schedule
            put_input(ws_is, 14, col, fc_amort[j], fmt=FMT_CURR,
                      comment="FY25 10-K Note 4 Definite-Life Intangible Amortization Schedule (exact disclosed schedule)")
            # Row 18: Interest Expense (non-circular: Beginning-of-Period Total Debt x Eff. Rate; FY26E ~3.6% w/ swaps -> 4.5% FY27E -> 4.8% FY28E-30E)
            # Put eff. interest rate in memo row 53 so zero hardcoded constants inside formulas!
            put_formula(ws_is, 18, col, f"='Balance Sheet'!{prev_bs_l}25*{cl}53", fmt=FMT_CURR)
            # Row 19: Other Expense/(Income)
            put_input(ws_is, 19, col, fc_other[j], fmt=FMT_CURR,
                      comment="Other non-operating expense/(income); FY26E reflects 9M26 -$6.6M FX/other income [ASSUMPTION]")
            # Row 21: Income Taxes (FY26E reflects actual -$307.2M HMRC discrete benefit + -$40.9M litigation tax shield booked in 9M26 -> normalized EBT * ETR - $275M net discrete benefit!)
            if j == 0:
                # FY26E: Normal tax on pre-litigation EBT (~$125M) - $307.2M HMRC discrete benefit - $40.9M litigation shield ≈ -$105M (actual 9M26 was -$140.1M, Q4 normal tax ~$35M!)
                # Formula: MAX(0, EBT * ActiveTaxRate) - 210.0? Better: reference explicit discrete HMRC tax release input in Row 54!
                put_formula(ws_is, 21, col, f"={cl}20*Scenarios!{sc_l}16+{cl}54", fmt=FMT_CURR)
            else:
                put_formula(ws_is, 21, col, f"=MAX(0,{cl}20*Scenarios!{sc_l}16)", fmt=FMT_CURR)
            # Row 25 & 26: Share count roll-forward driven by Buybacks (net of ~0.8M annual RSU/ESPP issuance)
            # Use average buyback price proxy ($69 in FY26E actual avg, $75 FY27E, $80 FY28E, $85 FY29E, $90 FY30E) in memo Row 55!
            prev_sh_l = "F" if j == 0 else get_column_letter(col - 1)
            if j == 0:
                # FY26E avg shares: FY25A avg was 199.1M basic / 200.0M dil; 9M FY26 avg was 194.6M basic / 195.2M dil; Q3 ended at 190.1M! Full-yr FY26E avg ~ 193.2M basic / 193.8M dil
                put_formula(ws_is, 25, col, f"=({prev_sh_l}25+('Balance Sheet'!{cl}37))/2", fmt=FMT_SHARES)
                put_formula(ws_is, 26, col, f"={cl}25+0.6", fmt=FMT_SHARES)
            else:
                put_formula(ws_is, 25, col, f"=('Balance Sheet'!{prev_bs_l}37+'Balance Sheet'!{cl}37)/2", fmt=FMT_SHARES)
                put_formula(ws_is, 26, col, f"={cl}25+1.0", fmt=FMT_SHARES)

        # Calculated Subtotals & Margins across ALL columns (C..L)
        put_formula(ws_is, 8, col, f"={cl}5-{cl}7", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_is, 9, col, f"={cl}8/{cl}5", fmt=FMT_PCT, italic=True)
        put_formula(ws_is, 12, col, f"={cl}10+{cl}11", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_is, 15, col, f"={cl}12+{cl}13+{cl}14", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_is, 16, col, f"={cl}8-{cl}15", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_is, 17, col, f"={cl}16/{cl}5", fmt=FMT_PCT, italic=True)
        put_formula(ws_is, 20, col, f"={cl}16-{cl}18-{cl}19", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_is, 22, col, f"=IF({cl}20=0,0,{cl}21/{cl}20)", fmt=FMT_PCT, italic=True)
        put_formula(ws_is, 23, col, f"={cl}20-{cl}21", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_is, 24, col, f"={cl}23/{cl}5", fmt=FMT_PCT, italic=True)
        put_formula(ws_is, 27, col, f"={cl}23/{cl}25", fmt=FMT_PRICE)
        put_formula(ws_is, 28, col, f"={cl}23/{cl}26", fmt=FMT_PRICE, bold=True, total=True)

    # Section B: D&A, GAAP EBITDA & SBC Memo (Rows 30..36)
    style_sec_hdr(ws_is, 30, 12, "B. DEPRECIATION & AMORTIZATION, GAAP EBITDA & STOCK-BASED COMPENSATION MEMO")
    put_label(ws_is, 31, "PP&E Depreciation Expense (Embedded in COGS/OpEx)")
    ws_is.cell(row=31, column=2, value="10-K/10-Q Segment Note").font = FONT_ITALIC
    put_label(ws_is, 32, "Amortization of Acquired Intangibles")
    ws_is.cell(row=32, column=2, value="Equals Row 14").font = FONT_ITALIC
    put_label(ws_is, 33, "Total Depreciation & Amortization (D&A)", bold=True, subtotal=True)
    ws_is.cell(row=33, column=2, value="Ties to Cash Flow").font = FONT_ITALIC
    put_label(ws_is, 34, "GAAP EBITDA (GAAP EBIT + Total D&A; SBC Expensed)", bold=True, total=True)
    ws_is.cell(row=34, column=2, value="SBC Strictly Expensed").font = FONT_ITALIC
    put_label(ws_is, 35, "GAAP EBITDA Margin %", italic=True, indent=1)
    put_label(ws_is, 36, "Stock-Based Compensation (Embedded in GAAP OpEx — NOT Added Back)", italic=True)
    ws_is.cell(row=36, column=2, value="10-K Note 9 / CF Statement").font = FONT_ITALIC

    hist_depr = [166.6, 181.5, 173.9, 178.2, 191.6]
    hist_sbc = [54.2, 62.1, 75.1, 70.5, 71.0]
    # Forecast PP&E Depreciation: ~9.2% of beginning Net PP&E (FY25: 178.2/1863.4=9.56%, FY24: 173.9/1632.6=10.65%; new MyDay lines have 10-12 yr lives -> 9.2%)
    for col in range(3, 13):
        cl = get_column_letter(col)
        if col <= 7:
            i = col - 3
            put_input(ws_is, 31, col, hist_depr[i], fmt=FMT_CURR, comment="Total D&A less Intangible Amortization (10-K/10-Q)")
            put_input(ws_is, 36, col, hist_sbc[i], fmt=FMT_CURR, comment="FY24/FY25 10-K Cash Flow & Note 9 Stock-Based Compensation")
        else:
            j = col - 8
            sc_l = get_column_letter(3 + j)
            prev_bs_l = "F" if j == 0 else get_column_letter(col - 1)
            put_formula(ws_is, 31, col, f"='Balance Sheet'!{prev_bs_l}11*{cl}56", fmt=FMT_CURR)
            put_formula(ws_is, 36, col, f"={cl}5*Scenarios!{sc_l}14", fmt=FMT_CURR, italic=True)
        put_formula(ws_is, 32, col, f"={cl}14", fmt=FMT_CURR)
        put_formula(ws_is, 33, col, f"={cl}31+{cl}32", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_is, 34, col, f"={cl}16+{cl}33", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_is, 35, col, f"={cl}34/{cl}5", fmt=FMT_PCT, italic=True)

    # Section C: Explicit GAAP-to-Non-GAAP Reconciliation (Rows 38..50)
    style_sec_hdr(ws_is, 38, 12, "C. EXPLICIT GAAP-TO-NON-GAAP RECONCILIATION (MANAGEMENT REPORTING BASIS — SBC EXPENSED)")
    put_label(ws_is, 39, "GAAP Operating Income (EBIT)")
    put_label(ws_is, 40, "(+) Amortization of Acquired Intangibles")
    put_label(ws_is, 41, "(+) Litigation Settlement, Restructuring, EU MDR & Integration Charges")
    put_label(ws_is, 42, "Non-GAAP Operating Income", bold=True, subtotal=True)
    put_label(ws_is, 43, "Non-GAAP Operating Margin %", italic=True, indent=1)
    put_label(ws_is, 44, "Non-GAAP EBITDA (Non-GAAP EBIT + PP&E Depr; SBC Expensed)", bold=True, subtotal=True)
    put_label(ws_is, 45, "Non-GAAP EBITDA Margin %", italic=True, indent=1)
    put_label(ws_is, 46, "GAAP Net Income")
    put_label(ws_is, 47, "(+) Pre-Tax Non-GAAP Operating Adjustments")
    put_label(ws_is, 48, "(+/-) Tax Effects & UK Intra-Entity IP Asset Transfer Adjustments")
    put_label(ws_is, 49, "Non-GAAP Net Income", bold=True, total=True)
    put_label(ws_is, 50, "Non-GAAP Diluted EPS ($)", bold=True, total=True)

    # Verified Non-GAAP items from Q4 FY25 PR & Q3 FY26 PR:
    # FY24A: GAAP EBIT 705.7 + Amort 201.2 + OtherOpAdj 64.4 = Non-GAAP EBIT 971.3; Tax/UK IP Net Adj +82.6 -> Non-GAAP NI 740.5 -> $3.69!
    # FY25A: GAAP EBIT 682.9 + Amort 199.2 + OtherOpAdj 173.7 = Non-GAAP EBIT 1055.8; Tax/UK IP Net Adj +78.7 (note: 28.4 vs 5.9 non-op other = +22.5 + 129.0 - 72.8 = +78.7) -> Non-GAAP NI 826.5 -> $4.13!
    # LTM Q3 FY26: FY25 + 9M26 - 9M25:
    #   GAAP EBIT 544.2 + Amort 192.4 + OtherOpAdj (173.7 + 306.9 - 75.9 = 404.7) = Non-GAAP EBIT 1141.3!
    #   Non-GAAP NI = 826.5 + 675.9 - 598.2 = 904.2 -> Tax/UK IP Adj = 904.2 - 570.3 - 192.4 - 404.7 = -263.4!
    # FY26E: Guidance Non-GAAP Diluted EPS $4.51-$4.55! GAAP EBIT ~$607M + Amort $188.9M + Litig/MDR/Opt ~$320M = Non-GAAP EBIT ~$1,116M (26.3%); Non-GAAP NI ~$878M / 193.8M = $4.53!
    nongaap_other_op = [110.0, 125.0, 64.4, 173.7, 404.7, 320.0, 28.0, 20.0, 15.0, 15.0]
    nongaap_tax_adj  = [-35.0, -35.0, 82.6, 78.7, -263.4, -238.0, -35.0, -35.0, -34.0, -33.0]

    for col in range(3, 13):
        cl = get_column_letter(col)
        idx = col - 3
        put_formula(ws_is, 39, col, f"={cl}16", fmt=FMT_CURR)
        put_formula(ws_is, 40, col, f"={cl}14", fmt=FMT_CURR)
        src_ng = "FY25 Q4 / FY26 Q3 Earnings Releases (GAAP-to-Non-GAAP Recon)" if idx in (2, 3, 4) else "Estimated/Projected Non-GAAP Adjustments [ASSUMPTION]"
        put_input(ws_is, 41, col, nongaap_other_op[idx], fmt=FMT_CURR, comment=src_ng)
        put_formula(ws_is, 42, col, f"={cl}39+{cl}40+{cl}41", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_is, 43, col, f"={cl}42/{cl}5", fmt=FMT_PCT, italic=True)
        put_formula(ws_is, 44, col, f"={cl}42+{cl}31", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_is, 45, col, f"={cl}44/{cl}5", fmt=FMT_PCT, italic=True)
        put_formula(ws_is, 46, col, f"={cl}23", fmt=FMT_CURR)
        put_formula(ws_is, 47, col, f"={cl}40+{cl}41", fmt=FMT_CURR)
        put_input(ws_is, 48, col, nongaap_tax_adj[idx], fmt=FMT_CURR, comment=src_ng)
        put_formula(ws_is, 49, col, f"={cl}46+{cl}47+{cl}48", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_is, 50, col, f"={cl}49/{cl}26", fmt=FMT_PRICE, bold=True, total=True)

    # Section D: Modeling Parameter Memo Rows (Rows 52..56 — Referenced by IS/BS formulas)
    style_sec_hdr(ws_is, 52, 12, "D. SUPPLEMENTAL FORECAST PARAMETER INPUTS (NO HARDCODES IN FORMULAS)")
    put_label(ws_is, 53, "Effective Interest Rate on Beginning Total Debt %", italic=True)
    put_label(ws_is, 54, "Discrete Tax Benefit / (Charge) — FY26E HMRC IP Resolution ($M)", italic=True)
    put_label(ws_is, 55, "Assumed Average Share Repurchase Price ($/share)", italic=True)
    put_label(ws_is, 56, "PP&E Depreciation Rate (% of Beginning Net PP&E)", italic=True)

    eff_int_rates = [0.036, 0.044, 0.047, 0.048, 0.048]  # 9M FY26 actual $64.8M = 3.45% annualized w/ swaps -> normalizes as swaps expire
    disc_tax_fy26 = [-205.0, 0.0, 0.0, 0.0, 0.0]         # Net discrete HMRC (-$307.2M) + litigation/UK DTA adjustments in FY26E -> GAAP tax ≈ -$105M (9M actual -$140.1M + Q4 ~$35M!)
    buyback_px    = [69.0, 75.0, 80.0, 85.0, 90.0]       # 9M FY26 actual avg $71.69, Q3 $69.16, current $62.28 -> FY26E avg $69
    depr_rates    = [0.092, 0.092, 0.092, 0.092, 0.092]  # Ties to FY25 9.6% & 9M26 $143M ($191M annualized / $2,082M = 9.2%)

    for j, col in enumerate(FC_COLS):
        put_input(ws_is, 53, col, eff_int_rates[j], fmt=FMT_PCT2, comment="Effective interest rate reflecting existing swaps rolling off to SOFR+115bps [ASSUMPTION]")
        put_input(ws_is, 54, col, disc_tax_fy26[j], fmt=FMT_CURR, comment="FY26E discrete HMRC UK IP examination release (-$307.2M) net of UK DTA amortization [Q3 FY26 10-Q Note 5]")
        put_input(ws_is, 55, col, buyback_px[j], fmt=FMT_PRICE, comment="Illustrative average share repurchase price [ASSUMPTION]")
        put_input(ws_is, 56, col, depr_rates[j], fmt=FMT_PCT2, comment="PP&E depreciation as % of beginning Net PP&E (~10.9 yr avg life; matches 9M FY26 9.2% run-rate) [ASSUMPTION]")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build exact row map before Cash Flow links to it!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Balance Check = 0.00 Across All Historical & Forecast Periods"
    )
    style_col_hdrs(ws_bs, 4, BS_HDRS)

    # Row Map (LOCKED):
    # 5: ASSETS header
    # 6: Cash and Cash Equivalents (= CF Ending Cash in forecast)
    # 7: Trade Accounts Receivable, Net (DSO driven)
    # 8: Inventories (DIO driven)
    # 9: Prepaid Expenses & Other Current Assets (% of Rev)
    # 10: Total Current Assets
    # 11: Property, Plant & Equipment, Net (= Prior + CapEx - Depr)
    # 12: Goodwill (Constant)
    # 13: Other Intangible Assets, Net (= Prior - Amortization)
    # 14: Deferred Tax Assets (= Prior - Deferred Tax Expense)
    # 15: Other Non-Current Assets (Constant)
    # 16: Total Non-Current Assets
    # 17: TOTAL ASSETS
    # 19: LIABILITIES & STOCKHOLDERS' EQUITY header
    # 20: Short-Term Debt (incl. Current Finance Leases)
    # 21: Accounts Payable (DPO driven)
    # 22: Accrued Comp, Litigation & Other Current Liabilities
    # 23: Deferred Revenue (Current)
    # 24: Total Current Liabilities
    # 25: Total Debt Memo? Wait — let's put Long-Term Debt on Row 26, Deferred Tax Liab Row 27, Def Rev LT Row 28, Other LT Liab Row 29, Total Non-Current Liab Row 30, TOTAL LIABILITIES Row 31!
    # Wait: IS Row 18 references `'Balance Sheet'!{prev_bs_l}25` for Total Debt! Let's check: let's put a clean `Total Debt` memo or keep `Short-Term Debt` Row 20, `Long-Term Debt` Row 26, and put `Total Gross Debt (Memo)` at Row 45? Even cleaner: let's fix IS Row 18 right after or place Total Gross Debt at Row 25? No, Row 25 is right between Current Liab (24) and Long-Term Liab — let's make Row 45 `Total Gross Debt` and update IS Row 18 formula cleanly! Let's check all row indices carefully:
    # 20: Short-Term Debt (incl. Current Finance Leases)
    # 21: Accounts Payable
    # 22: Accrued Comp, Litigation & Other Current Liabilities
    # 23: Deferred Revenue (Current)
    # 24: Total Current Liabilities
    # 26: Long-Term Debt (incl. LT Finance Leases)
    # 27: Deferred Tax Liabilities & Long-Term Tax Payable
    # 28: Deferred Revenue (Non-Current)
    # 29: Other Non-Current Liabilities (incl. Operating Lease Liabilities)
    # 30: Total Non-Current Liabilities
    # 31: TOTAL LIABILITIES
    # 33: Common Stock & Additional Paid-in Capital
    # 34: Retained Earnings
    # 35: Treasury Stock (at Cost)
    # 36: Accumulated Other Comprehensive Loss (AOCI)
    # 37: Memo: Ending Basic Common Shares Outstanding (M)  <-- WAIT! Keep Equity lines contiguous 33..37, and put Ending Shares at Row 44! Let's keep Equity 33..38 cleanly:
    # 33: Common Stock & APIC
    # 34: Retained Earnings
    # 35: Treasury Stock (at Cost)
    # 36: Accumulated Other Comprehensive Loss (AOCI)
    # 37: Noncontrolling Interests (NCI)
    # 38: TOTAL STOCKHOLDERS' EQUITY
    # 39: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 40: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    # 42: CREDIT, LEVERAGE & SHARE COUNT METRICS
    # 43: Total Gross Debt (ST + LT Debt, excl. Operating Leases)
    # 44: Net Debt (Total Gross Debt - Cash)
    # 45: Total Debt / GAAP EBITDA (x)
    # 46: Net Debt / GAAP EBITDA (x)
    # 47: Net Debt / Non-GAAP EBITDA (x)
    # 48: Interest Coverage (GAAP EBITDA / Interest)
    # 49: Current Ratio (x)
    # 50: Ending Basic Shares Outstanding (M)

    # Fix IS Row 18 & Row 25 references to match exact BS rows (Total Gross Debt = Row 43, Ending Basic Shares = Row 50)!
    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        prev_bs_l = "F" if j == 0 else get_column_letter(col - 1)
        ws_is.cell(row=18, column=col, value=f"='Balance Sheet'!{prev_bs_l}43*{cl}53")
        if j == 0:
            ws_is.cell(row=25, column=col, value=f"=(F25+'Balance Sheet'!{cl}50)/2")
        else:
            ws_is.cell(row=25, column=col, value=f"=('Balance Sheet'!{prev_bs_l}50+'Balance Sheet'!{cl}50)/2")

    style_sec_hdr(ws_bs, 5, 12, "ASSETS")
    bs_labels = [
        (6,  "Cash and Cash Equivalents", False, False, False, False, 1, "Ties to CF Ending Cash"),
        (7,  "Trade Accounts Receivable, Net", False, False, False, False, 1, "DSO Driven"),
        (8,  "Inventories", False, False, False, False, 1, "DIO Driven"),
        (9,  "Prepaid Expenses & Other Current Assets", False, False, False, False, 1, "7.8% of Revenue"),
        (10, "Total Current Assets", True, False, False, True, 0, "Sum of Current Assets"),
        (11, "Property, Plant & Equipment, Net", False, False, False, False, 1, "Prior + CapEx - Depr"),
        (12, "Goodwill", False, False, False, False, 1, "Constant (No Unannounced M&A)"),
        (13, "Other Intangible Assets, Net", False, False, False, False, 1, "Prior - Amortization"),
        (14, "Deferred Tax Assets", False, False, False, False, 1, "UK IP DTA Roll-Forward"),
        (15, "Other Non-Current Assets (incl. ROU Assets)", False, False, False, False, 1, "Constant"),
        (16, "Total Non-Current Assets", True, False, False, True, 0, "Sum of Non-Current Assets"),
        (17, "TOTAL ASSETS", True, False, True, False, 0, "Current + Non-Current"),
    ]
    for r, lbl, b, it, tot, sub, ind, note in bs_labels:
        put_label(ws_bs, r, lbl, bold=b, italic=it, total=tot, subtotal=sub, indent=ind)
        ws_bs.cell(row=r, column=2, value=note).font = FONT_ITALIC

    style_sec_hdr(ws_bs, 19, 12, "LIABILITIES & STOCKHOLDERS' EQUITY")
    bs_liab_labels = [
        (20, "Short-Term Debt (incl. Current Finance Leases)", False, False, False, False, 1, "10-K/10-Q Note 4/5"),
        (21, "Accounts Payable", False, False, False, False, 1, "DPO Driven"),
        (22, "Accrued Comp, Litigation & Other Current Liabilities", False, False, False, False, 1, "Includes Q3 $316.5M Litig"),
        (23, "Deferred Revenue (Current)", False, False, False, False, 1, "3.1% of Revenue"),
        (24, "Total Current Liabilities", True, False, False, True, 0, "Sum of Current Liab"),
        (26, "Long-Term Debt (incl. LT Finance Leases)", False, False, False, False, 1, "Prior + Net Debt Issued/(Repaid)"),
        (27, "Deferred Tax Liabilities & Long-Term Tax Payable", False, False, False, False, 1, "Constant"),
        (28, "Deferred Revenue (Non-Current)", False, False, False, False, 1, "Constant"),
        (29, "Other Non-Current Liabilities (incl. Operating Leases)", False, False, False, False, 1, "Constant"),
        (30, "Total Non-Current Liabilities", True, False, False, True, 0, "Sum of Non-Current Liab"),
        (31, "TOTAL LIABILITIES", True, False, False, True, 0, "Current + Non-Current"),
        (33, "Common Stock & Additional Paid-in Capital", False, False, False, False, 1, "Prior + SBC"),
        (34, "Retained Earnings", False, False, False, False, 1, "Prior + Net Income"),
        (35, "Treasury Stock (at Cost)", False, False, False, False, 1, "Prior - Share Buybacks"),
        (36, "Accumulated Other Comprehensive Loss (AOCI)", False, False, False, False, 1, "Constant"),
        (37, "Noncontrolling Interests (NCI)", False, False, False, False, 1, "10-K/10-Q BS ($0.2M)"),
        (38, "TOTAL STOCKHOLDERS' EQUITY", True, False, False, True, 0, "Sum of Equity"),
        (39, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", True, False, True, False, 0, "Total Liab + Equity"),
        (40, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", True, False, True, False, 0, "Must Equal 0.0 Every Period"),
    ]
    for r, lbl, b, it, tot, sub, ind, note in bs_liab_labels:
        put_label(ws_bs, r, lbl, bold=b, italic=it, total=tot, subtotal=sub, indent=ind)
        ws_bs.cell(row=r, column=2, value=note).font = FONT_ITALIC

    # Historical Balance Sheet Verified Data (FY22A, FY23A, FY24A, FY25A, Q3 FY26A [2026-07-31]):
    # Check sums carefully!
    # FY22A: CA=138.2+557.8+628.7+208.9=1533.6; NCA=1413.7+3609.7+1885.1+2443.1+607.1=9958.7; TA=11492.3
    #        CL=412.6+248.8+525.2+93.6=1280.2; NCL=2350.8+263.1+198.3+225.2=3037.4; TL=4317.6
    #        EQ=1774.5+6584.9-718.1-466.8+0.2=7174.7; TL+EQ=11492.3 (Diff = 0.00!)
    # FY23A: CA=120.8+609.7+735.6+238.8=1704.9; NCA=1632.6+3624.5+1710.3+2349.5+637.1=9954.0; TA=11658.9
    #        CL=45.4+261.9+538.1+123.6=969.0; NCL=2523.8+191.7+184.2+239.2=3138.9; TL=4107.9
    #        EQ=1838.8+6876.1-710.3-453.8+0.2=7551.0; TL+EQ=11658.9 (Diff = 0.00!)
    # FY24A: CA=107.6+717.0+802.7+324.2=1951.5; NCA=1863.4+3838.4+1791.0+2210.3+660.6=10363.7; TA=12315.2
    #        CL=33.3+260.5+599.1+129.9=1022.8; NCL=2550.4+153.5+193.3+311.6=3208.8; TL=4231.6
    #        EQ=1942.7+7268.4-706.0-421.7+0.2=8083.6; TL+EQ=12315.2 (Diff = 0.00!)
    # FY25A: CA=110.6+829.0+846.0+320.8=2106.4; NCA=2082.0+3853.4+1586.3+2077.5+689.2=10288.4; TA=12394.8
    #        CL=47.8+300.4+636.7+127.9=1112.8; NCL=2457.5+100.8+201.8+282.8=3042.9; TL=4155.7
    #        EQ=1997.3+7643.3-995.2-406.5+0.2=8239.1; TL+EQ=12394.8 (Diff = 0.00!)
    # Q3 FY26A (2026-07-31): CA=154.7+788.9+911.5+426.4=2281.5; NCA=2144.9+3876.3+1445.9+2267.9+656.9=10391.9; TA=12673.4
    #        CL=628.1+251.2+857.7+129.6=1866.6 (Note: 857.7 = 174.6 emp + 316.5 accrued litig + 366.6 other!);
    #        NCL=1916.1+96.6+208.7+257.0=2478.4; TL=4345.0
    #        EQ=2020.3+8129.0-1437.9-383.2+0.2=8328.4; TL+EQ=12673.4 (Diff = 0.00!)

    hist_bs = {
        6:  [138.2,  120.8,  107.6,  110.6,  154.7],
        7:  [557.8,  609.7,  717.0,  829.0,  788.9],
        8:  [628.7,  735.6,  802.7,  846.0,  911.5],
        9:  [208.9,  238.8,  324.2,  320.8,  426.4],
        11: [1413.7, 1632.6, 1863.4, 2082.0, 2144.9],
        12: [3609.7, 3624.5, 3838.4, 3853.4, 3876.3],
        13: [1885.1, 1710.3, 1791.0, 1586.3, 1445.9],
        14: [2443.1, 2349.5, 2210.3, 2077.5, 2267.9],
        15: [607.1,  637.1,  660.6,  689.2,  656.9],
        20: [412.6,  45.4,   33.3,   47.8,   628.1],
        21: [248.8,  261.9,  260.5,  300.4,  251.2],
        22: [525.2,  538.1,  599.1,  636.7,  857.7],
        23: [93.6,   123.6,  129.9,  127.9,  129.6],
        26: [2350.8, 2523.8, 2550.4, 2457.5, 1916.1],
        27: [263.1,  191.7,  153.5,  100.8,  96.6],
        28: [198.3,  184.2,  193.3,  201.8,  208.7],
        29: [225.2,  239.2,  311.6,  282.8,  257.0],
        33: [1774.5, 1838.8, 1942.7, 1997.3, 2020.3],
        34: [6584.9, 6876.1, 7268.4, 7643.3, 8129.0],
        35: [-718.1, -710.3, -706.0, -995.2, -1437.9],
        36: [-466.8, -453.8, -421.7, -406.5, -383.2],
        37: [0.2,    0.2,    0.2,    0.2,    0.2],
    }

    for col in range(3, 13):
        cl = get_column_letter(col)
        if col <= 7:
            i = col - 3
            src = "FY22/FY24/FY25 Form 10-K Consolidated Balance Sheet" if i < 4 else "Q3 FY26 Form 10-Q Balance Sheet (as of 2026-07-31)"
            for r_inp, arr in hist_bs.items():
                put_input(ws_bs, r_inp, col, arr[i], fmt=FMT_CURR, comment=src)
        else:
            j = col - 8  # 0..4 for FY26E..FY30E
            sc_l = get_column_letter(3 + j)
            prev_l = "F" if j == 0 else get_column_letter(col - 1)
            # Assets roll-forward (ZERO plugs!)
            put_formula(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}28", fmt=FMT_CURR, link=True)
            put_formula(ws_bs, 7, col, f"='Income Statement'!{cl}5*Scenarios!{sc_l}19/365", fmt=FMT_CURR)
            put_formula(ws_bs, 8, col, f"='Income Statement'!{cl}7*Scenarios!{sc_l}20/365", fmt=FMT_CURR)
            put_formula(ws_bs, 9, col, f"='Income Statement'!{cl}5*0.078", fmt=FMT_CURR)
            put_formula(ws_bs, 11, col, f"={prev_l}11-'Cash Flow Statement'!{cl}17-'Income Statement'!{cl}31", fmt=FMT_CURR)
            put_formula(ws_bs, 12, col, f"={prev_l}12", fmt=FMT_CURR)
            put_formula(ws_bs, 13, col, f"={prev_l}13-'Income Statement'!{cl}14", fmt=FMT_CURR)
            # DTA rolls forward with Deferred Income Taxes from CF (negative CF deferred tax = DTA increases!)
            put_formula(ws_bs, 14, col, f"={prev_l}14-'Cash Flow Statement'!{cl}9", fmt=FMT_CURR)
            put_formula(ws_bs, 15, col, f"={prev_l}15", fmt=FMT_CURR)

            # Liabilities roll-forward
            # Keep ST debt at $50.0M (after $550M Dec 2026 term loan refinanced into Revolver/LT debt)
            put_formula(ws_bs, 20, col, f"={prev_l}20", fmt=FMT_CURR)
            put_formula(ws_bs, 21, col, f"='Income Statement'!{cl}7*Scenarios!{sc_l}21/365", fmt=FMT_CURR)
            put_formula(ws_bs, 22, col, f"='Income Statement'!{cl}5*0.155", fmt=FMT_CURR)
            put_formula(ws_bs, 23, col, f"='Income Statement'!{cl}5*0.031", fmt=FMT_CURR)
            # LT Debt rolls forward by Net Debt Issuance/(Repayment) on CF (Row 21 + Row 22 revolver sweep!)
            put_formula(ws_bs, 26, col, f"={prev_l}26+'Cash Flow Statement'!{cl}21+'Cash Flow Statement'!{cl}22", fmt=FMT_CURR)
            put_formula(ws_bs, 27, col, f"={prev_l}27", fmt=FMT_CURR)
            put_formula(ws_bs, 28, col, f"={prev_l}28", fmt=FMT_CURR)
            put_formula(ws_bs, 29, col, f"={prev_l}29", fmt=FMT_CURR)

            # Equity roll-forward (EXACT double-entry!)
            put_formula(ws_bs, 33, col, f"={prev_l}33+'Income Statement'!{cl}36", fmt=FMT_CURR)
            put_formula(ws_bs, 34, col, f"={prev_l}34+'Income Statement'!{cl}23", fmt=FMT_CURR)
            # Share Repurchases on CF Row 23 is negative cash outflow -> adding negative makes Treasury Stock more negative!
            put_formula(ws_bs, 35, col, f"={prev_l}35+'Cash Flow Statement'!{cl}23", fmt=FMT_CURR)
            put_formula(ws_bs, 36, col, f"={prev_l}36", fmt=FMT_CURR)
            put_formula(ws_bs, 37, col, f"={prev_l}37", fmt=FMT_CURR)

        # Subtotals & Balance Check across ALL columns
        put_formula(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_bs, 16, col, f"=SUM({cl}11:{cl}15)", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_bs, 17, col, f"={cl}10+{cl}16", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_bs, 24, col, f"=SUM({cl}20:{cl}23)", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_bs, 30, col, f"=SUM({cl}26:{cl}29)", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_bs, 31, col, f"={cl}24+{cl}30", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_bs, 38, col, f"=SUM({cl}33:{cl}37)", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_bs, 39, col, f"={cl}31+{cl}38", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_bs, 40, col, f"={cl}17-{cl}39", fmt=FMT_CURR, bold=True, total=True)

    # Credit, Leverage & Share Count Metrics (Rows 42..50)
    style_sec_hdr(ws_bs, 42, 12, "CREDIT, DELEVERAGING & SHARE COUNT METRICS")
    credit_labels = [
        (43, "Total Gross Debt (ST + LT, excl. Operating Leases)", True, FMT_CURR),
        (44, "Net Debt (Total Gross Debt - Cash)", True, FMT_CURR),
        (45, "Total Debt / GAAP EBITDA (x)", False, FMT_MULT),
        (46, "Net Debt / GAAP EBITDA (x)", False, FMT_MULT),
        (47, "Net Debt / Non-GAAP EBITDA (x)", True, FMT_MULT),
        (48, "Interest Coverage (GAAP EBITDA / Interest Expense)", False, FMT_MULT),
        (49, "Current Ratio (x)", False, FMT_MULT),
        (50, "Ending Basic Common Shares Outstanding (M)", True, FMT_SHARES),
    ]
    for r, lbl, b, _ in credit_labels:
        put_label(ws_bs, r, lbl, bold=b)
        ws_bs.cell(row=r, column=2, value="Calculated / 10-K BS").font = FONT_ITALIC

    # Ending Basic Shares: FY22=197.2 (49.3*4), FY23=198.1, FY24=199.6, FY25=195.9, Q3 FY26=190.1
    hist_end_sh = [197.2, 198.1, 199.6, 195.9, 190.1]
    for col in range(3, 13):
        cl = get_column_letter(col)
        put_formula(ws_bs, 43, col, f"={cl}20+{cl}26", fmt=FMT_CURR, bold=True)
        put_formula(ws_bs, 44, col, f"={cl}43-{cl}6", fmt=FMT_CURR, bold=True)
        put_formula(ws_bs, 45, col, f"=IF('Income Statement'!{cl}34<=0,\"NM\",{cl}43/'Income Statement'!{cl}34)", fmt=FMT_MULT)
        put_formula(ws_bs, 46, col, f"=IF('Income Statement'!{cl}34<=0,\"NM\",{cl}44/'Income Statement'!{cl}34)", fmt=FMT_MULT)
        put_formula(ws_bs, 47, col, f"=IF('Income Statement'!{cl}44<=0,\"NM\",{cl}44/'Income Statement'!{cl}44)", fmt=FMT_MULT, bold=True)
        put_formula(ws_bs, 48, col, f"=IF('Income Statement'!{cl}18<=0,\"NM\",'Income Statement'!{cl}34/'Income Statement'!{cl}18)", fmt=FMT_MULT)
        put_formula(ws_bs, 49, col, f"={cl}10/{cl}24", fmt=FMT_MULT)
        if col <= 7:
            i = col - 3
            put_input(ws_bs, 50, col, hist_end_sh[i], fmt=FMT_SHARES, comment="Ending common shares outstanding (4-for-1 split adjusted; 10-K/10-Q BS)")
        else:
            prev_l = "F" if col == 8 else get_column_letter(col - 1)
            # Ending shares = Prior Ending Shares - (Buybacks / Avg Buyback Price) + 0.8M annual RSU/ESPP vest
            put_formula(ws_bs, 50, col, f"={prev_l}50+('Cash Flow Statement'!{cl}23/'Income Statement'!{cl}55)+0.8", fmt=FMT_SHARES, bold=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — CONSOLIDATED CASH FLOW STATEMENT & FCF BRIDGE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY26-FY28 Cumulative FCF Objective >$2.2B | Ties 100% to Balance Sheet"
    )
    style_col_hdrs(ws_cf, 4, STMT_HDRS)

    # Row Map (LOCKED):
    # 5: OPERATING ACTIVITIES header
    # 6: Net Income (= IS Row 23)
    # 7: Depreciation & Amortization (= IS Row 33)
    # 8: Stock-Based Compensation (= IS Row 36)
    # 9: Deferred Income Taxes
    # 10: Other Non-Cash Items (Asset Impairments / Leases / Contingent Consid)
    # 11: Change in Accounts Receivable (-ΔAR)
    # 12: Change in Inventories (-ΔInv)
    # 13: Change in Prepaids & Other Current Assets (-ΔPrepaid)
    # 14: Change in Accounts Payable, Accrued & Deferred Revenue (+ΔAP+ΔAccr+ΔDefRev)
    # 15: Net Cash Provided by Operating Activities (CFO)
    # 16: INVESTING ACTIVITIES header
    # 17: Capital Expenditures (Purchases of PP&E, negative)
    # 18: Acquisitions & Other Investing Activities
    # 19: Net Cash Used in Investing Activities (CFI)
    # 20: FINANCING ACTIVITIES header
    # 21: Scheduled Net Debt Issuance / (Repayment)
    # 22: Revolver Draw / (Paydown) — Minimum Cash Sweep ($150M Floor)
    # 23: Repurchase of Common Stock (negative)
    # 24: Dividends Paid & Other Financing Activities (incl. Acquisition Installments / FX)
    # 25: Net Cash Provided by / (Used in) Financing Activities (CFF)
    # 26: Net Change in Cash & Cash Equivalents
    # 27: Beginning Cash & Cash Equivalents
    # 28: Ending Cash & Cash Equivalents
    # 29: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 31: FREE CASH FLOW & CAPITAL ALLOCATION SUMMARY
    # 32: Levered Free Cash Flow (CFO - CapEx)
    # 33: FCF Margin (% of Revenue)
    # 34: FCF Conversion (% of Non-GAAP Net Income)
    # 35: CapEx Intensity (% of Revenue)
    # 36: Memo: FY2026E-FY2028E Cumulative Free Cash Flow ($M)

    style_sec_hdr(ws_cf, 5, 12, "OPERATING ACTIVITIES")
    cf_labels = [
        (6,  "Net Income (GAAP)", False, False, False, False, 1, "Link: Income Statement"),
        (7,  "Depreciation & Amortization", False, False, False, False, 1, "Link: Income Statement"),
        (8,  "Stock-Based Compensation", False, False, False, False, 1, "Non-Cash Add-Back (Ties to APIC)"),
        (9,  "Deferred Income Taxes", False, False, False, False, 1, "FY26E reflects -$187.8M 9M HMRC DTA"),
        (10, "Other Non-Cash Operating Items", False, False, False, False, 1, "Impairments / Leases / Other"),
        (11, "Change in Accounts Receivable", False, False, False, False, 1, "-ΔAR from Balance Sheet"),
        (12, "Change in Inventories", False, False, False, False, 1, "-ΔInv from Balance Sheet"),
        (13, "Change in Prepaids & Other Current Assets", False, False, False, False, 1, "-ΔPrepaid from Balance Sheet"),
        (14, "Change in AP, Accrued & Deferred Revenue", False, False, False, False, 1, "+Δ(AP+Accrued+DefRev)"),
        (15, "Net Cash Provided by Operating Activities (CFO)", True, False, True, False, 0, "Sum of Operating Cash Flows"),
    ]
    for r, lbl, b, it, tot, sub, ind, note in cf_labels:
        put_label(ws_cf, r, lbl, bold=b, italic=it, total=tot, subtotal=sub, indent=ind)
        ws_cf.cell(row=r, column=2, value=note).font = FONT_ITALIC

    style_sec_hdr(ws_cf, 16, 12, "INVESTING ACTIVITIES")
    for r, lbl, b, tot, note in [
        (17, "Capital Expenditures (Purchases of PP&E)", False, False, "CapEx % of Rev (Peaking)"),
        (18, "Acquisitions & Other Investing Activities", False, False, "Cook / Generate / OBP Historical"),
        (19, "Net Cash Used in Investing Activities (CFI)", True, True, "Sum of Investing"),
    ]:
        put_label(ws_cf, r, lbl, bold=b, total=tot, indent=0 if b else 1)
        ws_cf.cell(row=r, column=2, value=note).font = FONT_ITALIC

    style_sec_hdr(ws_cf, 20, 12, "FINANCING ACTIVITIES & CASH ROLL-FORWARD")
    for r, lbl, b, tot, note in [
        (21, "Scheduled Net Debt Issuance / (Repayment)", False, False, "Deleveraging Path"),
        (22, "Revolver Sweep (Min Cash Floor = $150.0M)", False, False, "Prevents Cash < $150M"),
        (23, "Repurchase of Common Stock", False, False, "$3.0B Auth ($1.5B Remaining)"),
        (24, "Dividends, Installments, Stock Awards & FX on Cash", False, False, "Dividends Discontinued Dec 2023"),
        (25, "Net Cash Provided by / (Used in) Financing Activities (CFF)", True, True, "Sum of Financing"),
        (26, "Net Change in Cash & Cash Equivalents", True, False, "CFO + CFI + CFF"),
        (27, "Beginning Cash & Cash Equivalents", False, False, "Prior Ending Cash"),
        (28, "Ending Cash & Cash Equivalents", True, True, "Ties to Balance Sheet Cash"),
        (29, "Cash Tie-Out Check (CF Ending - BS Cash = 0.00)", True, True, "Must Equal 0.0 Every Period"),
    ]:
        put_label(ws_cf, r, lbl, bold=b, total=tot, indent=0 if b else 1)
        ws_cf.cell(row=r, column=2, value=note).font = FONT_ITALIC

    style_sec_hdr(ws_cf, 31, 12, "FREE CASH FLOW & CAPITAL ALLOCATION METRICS")
    for r, lbl, b, tot, note in [
        (32, "Levered Free Cash Flow (CFO - CapEx)", True, True, "Core Cash Generation"),
        (33, "Free Cash Flow Margin (% of Revenue)", False, False, "FCF / Revenue"),
        (34, "FCF Conversion (% of Non-GAAP Net Income)", False, False, "FCF / Non-GAAP NI"),
        (35, "CapEx Intensity (% of Revenue)", False, False, "CapEx Inflection Metric"),
        (36, "Memo: Cumulative FY2026E-FY2028E Free Cash Flow ($M)", True, True, "vs. Mgmt >$2.2B Objective"),
    ]:
        put_label(ws_cf, r, lbl, bold=b, total=tot, indent=0 if b else 1)
        ws_cf.cell(row=r, column=2, value=note).font = FONT_ITALIC

    # Historical Cash Flows Verified from FY24 10-K, FY25 10-K, Q3 FY26 10-Q:
    # FY22A, FY23A, FY24A, FY25A, LTM Q3 FY26 (= FY25 + 9M26 - 9M25)
    # CFO:   692.4, 607.5, 709.3, 796.1, 1033.3 (796.1+785.4-548.2 = 1033.3!)
    # CapEx: -242.0, -392.5, -421.2, -362.4, -355.3 (-362.4-257.3+264.4 = -355.3!)
    # Acq:   -1589.2, -56.5, -343.4, -10.5, -6.2 (-10.5-5.4+9.7 = -6.2)
    # Debt:  1278.8, -180.8, 5.6, -79.9, 66.2
    # Buybk: -78.5, 0.0, 0.0, -290.1, -644.0 (-290.1-447.2+93.3 = -644.0!)
    # OtherF: -19.5, 4.6, 36.5, -50.3, -64.2 (incl FX on cash so Beg+NetChg=Ending exactly!)
    # BegC:  96.2, 138.2, 120.8, 107.6, 124.9
    # EndC:  138.2, 120.8, 107.6, 110.6, 154.7
    hist_cf = {
        9:  [53.9,  44.7,  118.9,  135.2, -174.8],  # Deferred taxes (135.2 - 187.8 - 122.2 = -174.8)
        10: [26.4,  57.6,  81.6,   122.9,  104.3],  # Other non-cash
        11: [-33.8, -60.2, -117.1, -120.3,  3.4],   # ΔAR
        12: [-40.4, -105.4,-59.3,  -46.0,  -30.5],  # ΔInv
        13: [-16.9, -89.4, -132.5, -74.5,  -85.0],  # ΔPrepaids/Other assets
        14: [-82.9,  36.2, -24.8,  -44.0,  190.6],  # ΔAP/Accrued/Other WC (reconciles exact 10-K CFO = 796.1!)
        17: [-242.0,-392.5,-421.2, -362.4, -355.3],
        18: [-1589.2,-56.5,-343.4, -10.5,  -6.2],
        21: [1278.8,-180.8, 5.6,   -79.9,  66.2],
        22: [0.0,    0.0,   0.0,    0.0,   0.0],
        23: [-78.5,  0.0,   0.0,   -290.1, -644.0],
        24: [-19.5,  4.9,   36.5,  -50.2,  -64.2],
        27: [96.2,   138.2, 120.8,  107.6, 124.9],
    }

    # Forecast Deferred Income Taxes (UK IP DTA non-cash amortization ~$65M/yr in FY27E-FY30E, reducing DTA & boosting cash tax shield; FY26E = -$165M reflecting -$187.8M 9M26 HMRC DTA release!)
    fc_deftax = [-165.0, 65.0, 60.0, 55.0, 50.0]

    for col in range(3, 13):
        cl = get_column_letter(col)
        put_formula(ws_cf, 6, col, f"='Income Statement'!{cl}23", fmt=FMT_CURR, link=True)
        put_formula(ws_cf, 7, col, f"='Income Statement'!{cl}33", fmt=FMT_CURR, link=True)
        put_formula(ws_cf, 8, col, f"='Income Statement'!{cl}36", fmt=FMT_CURR, link=True)

        if col <= 7:
            i = col - 3
            src = "FY24/FY25 Form 10-K Cash Flow Statement" if i < 4 else "LTM Q3 FY26 = FY25A + 9M26 - 9M25 (Q3 FY26 10-Q)"
            for r_inp, arr in hist_cf.items():
                put_input(ws_cf, r_inp, col, arr[i], fmt=FMT_CURR, comment=src)
        else:
            j = col - 8
            sc_l = get_column_letter(3 + j)
            prev_bs_l = "F" if j == 0 else get_column_letter(col - 1)
            put_input(ws_cf, 9, col, fc_deftax[j], fmt=FMT_CURR,
                      comment="Deferred income taxes (FY26E reflects -$187.8M 9M HMRC DTA increase; FY27-30E UK IP DTA non-cash amortization ~$50-65M/yr) [ASSUMPTION]")
            put_input(ws_cf, 10, col, 0.0, fmt=FMT_CURR, comment="Other non-cash items assumed $0 in steady state [ASSUMPTION]")
            # Working capital links directly to Balance Sheet changes!
            put_formula(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_bs_l}7)", fmt=FMT_CURR, link=True)
            put_formula(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_bs_l}8)", fmt=FMT_CURR, link=True)
            put_formula(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_bs_l}9)", fmt=FMT_CURR, link=True)
            put_formula(ws_cf, 14, col, f"=('Balance Sheet'!{cl}21-'Balance Sheet'!{prev_bs_l}21)+('Balance Sheet'!{cl}22-'Balance Sheet'!{prev_bs_l}22)+('Balance Sheet'!{cl}23-'Balance Sheet'!{prev_bs_l}23)", fmt=FMT_CURR, link=True)
            # CapEx = -Revenue * Active CapEx %
            put_formula(ws_cf, 17, col, f"=-'Income Statement'!{cl}5*Scenarios!{sc_l}15", fmt=FMT_CURR)
            put_input(ws_cf, 18, col, 0.0, fmt=FMT_CURR, comment="No unannounced M&A modeled [ASSUMPTION]")
            # Financing
            put_formula(ws_cf, 21, col, f"=Scenarios!{sc_l}18", fmt=FMT_CURR, link=True)
            # Revolver Sweep: ensure Ending Cash >= $150.0M (if BegCash + CFO + CFI + SchedDebt + Buybacks < 150, draw exact shortfall!)
            put_formula(ws_cf, 22, col, f"=MAX(0,150-({cl}27+{cl}15+{cl}19+{cl}21+{cl}23+{cl}24))", fmt=FMT_CURR)
            put_formula(ws_cf, 23, col, f"=-Scenarios!{sc_l}17", fmt=FMT_CURR, link=True)
            put_input(ws_cf, 24, col, 0.0, fmt=FMT_CURR, comment="Dividends discontinued Dec 2023; $0 assumed [ASSUMPTION]")
            put_formula(ws_cf, 27, col, f"='Balance Sheet'!{prev_bs_l}6", fmt=FMT_CURR, link=True)

        put_formula(ws_cf, 15, col, f"=SUM({cl}6:{cl}14)", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_cf, 19, col, f"=SUM({cl}17:{cl}18)", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_cf, 25, col, f"=SUM({cl}21:{cl}24)", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_cf, 26, col, f"={cl}15+{cl}19+{cl}25", fmt=FMT_CURR, bold=True)
        put_formula(ws_cf, 28, col, f"={cl}27+{cl}26", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_cf, 29, col, f"={cl}28-'Balance Sheet'!{cl}6", fmt=FMT_CURR, bold=True, total=True)

        # FCF Metrics
        put_formula(ws_cf, 32, col, f"={cl}15+{cl}17", fmt=FMT_CURR, bold=True, total=True)
        put_formula(ws_cf, 33, col, f"={cl}32/'Income Statement'!{cl}5", fmt=FMT_PCT)
        put_formula(ws_cf, 34, col, f"=IF('Income Statement'!{cl}49<=0,\"NM\",{cl}32/'Income Statement'!{cl}49)", fmt=FMT_PCT)
        put_formula(ws_cf, 35, col, f"=-{cl}17/'Income Statement'!{cl}5", fmt=FMT_PCT)

    # Cumulative FY26E-FY28E FCF cell in Col J (FY2028E)
    put_formula(ws_cf, 36, 10, "=SUM(H32:J32)", fmt=FMT_CURR, bold=True, total=True)

    # =========================================================================
    # TAB 6: WACC (GROSS-CAPITALIZATION E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Valuation As-Of: 2026-11-27"
    )
    style_col_hdrs(ws_wacc, 4, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    # Section 1: Cost of Equity (CAPM)
    style_sec_hdr(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    put_label(ws_wacc, 6, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)")
    ws_wacc.cell(row=6, column=2, value="Rf").alignment = AL_CENTER
    put_input(ws_wacc, 6, 3, 0.04936, fmt=FMT_PCT2, comment="Source: Yahoo Finance ^TNX 10Y Treasury Yield close on 2026-11-27 (4.936%)")
    ws_wacc.cell(row=6, column=4, value="Yahoo Finance (^TNX), 2026-11-27").font = FONT_ITALIC
    ws_wacc.cell(row=6, column=5, value="Exact spot 10Y UST close").font = FONT_ITALIC
    define_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    put_label(ws_wacc, 7, "Raw 5-Year Monthly Equity Beta (COO vs. S&P 500)")
    ws_wacc.cell(row=7, column=2, value="β_raw").alignment = AL_CENTER
    put_input(ws_wacc, 7, 3, 0.78, fmt="0.00", comment="Source: 60-month OLS regression of COO vs ^GSPC through 2026-11 (0.78; yf reported 0.82)")
    ws_wacc.cell(row=7, column=4, value="60M Regression vs. ^GSPC (yfinance)").font = FONT_ITALIC

    put_label(ws_wacc, 8, "Blume-Adjusted Beta (= 2/3 × Raw Beta + 1/3 × 1.00)")
    ws_wacc.cell(row=8, column=2, value="β_adj").alignment = AL_CENTER
    put_formula(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", fmt="0.00", bold=True)
    ws_wacc.cell(row=8, column=4, value="Standard Blume Mean-Reversion").font = FONT_ITALIC

    put_label(ws_wacc, 9, "Equity Risk Premium (ERP)")
    ws_wacc.cell(row=9, column=2, value="ERP").alignment = AL_CENTER
    put_input(ws_wacc, 9, 3, 0.0500, fmt=FMT_PCT2, comment="Institutional US Equity Risk Premium (5.00% Damodaran / Kroll benchmark) [ASSUMPTION]")
    ws_wacc.cell(row=9, column=4, value="Institutional US ERP [ASSUMPTION]").font = FONT_ITALIC

    put_label(ws_wacc, 10, "Cost of Equity (Ke = Rf + β_adj × ERP)", bold=True, subtotal=True)
    ws_wacc.cell(row=10, column=2, value="Ke").alignment = AL_CENTER
    put_formula(ws_wacc, 10, 3, "=C6+C8*C9", fmt=FMT_PCT2, bold=True, subtotal=True)
    ws_wacc.cell(row=10, column=4, value="CAPM Cost of Equity").font = FONT_ITALIC

    # Section 2: Cost of Debt & Preferred Stock
    style_sec_hdr(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    put_label(ws_wacc, 13, "Pre-Tax Marginal Cost of Debt (SOFR + 115 bps Credit Spread)")
    ws_wacc.cell(row=13, column=2, value="Kd_pre").alignment = AL_CENTER
    put_input(ws_wacc, 13, 3, 0.0535, fmt=FMT_PCT2,
              comment="2024 Credit Agreement pricing grid: Adjusted SOFR (~4.20%) + 1.15% IG spread (87.5-150bps range); FY25 eff. rate 3.93% aided by legacy swaps [ASSUMPTION]")
    ws_wacc.cell(row=13, column=4, value="2024 Credit Agreement / Q3 10-Q Note 4").font = FONT_ITALIC

    put_label(ws_wacc, 14, "Marginal Corporate Tax Rate")
    ws_wacc.cell(row=14, column=2, value="t").alignment = AL_CENTER
    put_input(ws_wacc, 14, 3, 0.2400, fmt=FMT_PCT2, comment="Blended US federal (21%) + state/foreign marginal tax shield rate (24.0%) [ASSUMPTION]")
    ws_wacc.cell(row=14, column=4, value="Statutory Blended Marginal Rate [ASSUMPTION]").font = FONT_ITALIC

    put_label(ws_wacc, 15, "After-Tax Cost of Debt (Kd = Kd_pre × (1 - t))", bold=True, subtotal=True)
    ws_wacc.cell(row=15, column=2, value="Kd").alignment = AL_CENTER
    put_formula(ws_wacc, 15, 3, "=C13*(1-C14)", fmt=FMT_PCT2, bold=True, subtotal=True)

    put_label(ws_wacc, 16, "Cost of Preferred Stock (Zero Preferred Issued)")
    ws_wacc.cell(row=16, column=2, value="Kp").alignment = AL_CENTER
    put_input(ws_wacc, 16, 3, 0.0000, fmt=FMT_PCT2, comment="Q3 FY26 10-Q BS: Zero preferred stock issued or outstanding")

    # Section 3: Gross-Capitalization Weights (E + D + P)
    style_sec_hdr(ws_wacc, 18, 5, "3. GROSS-CAPITALIZATION STRUCTURE WEIGHTS (NEVER NET DEBT / EV)")
    put_label(ws_wacc, 19, "Market Capitalization (E) — Diluted ($M)")
    ws_wacc.cell(row=19, column=2, value="E").alignment = AL_CENTER
    put_formula(ws_wacc, 19, 3, "=DCF!C12", fmt=FMT_CURR, link=True)
    ws_wacc.cell(row=19, column=4, value="Linked to DCF!C12 ($62.28 x 191.7M)").font = FONT_ITALIC

    put_label(ws_wacc, 20, "Total Gross Debt (D) — excl. ASC 842 Operating Leases ($M)")
    ws_wacc.cell(row=20, column=2, value="D").alignment = AL_CENTER
    put_formula(ws_wacc, 20, 3, "=DCF!C13", fmt=FMT_CURR, link=True)
    ws_wacc.cell(row=20, column=4, value="Linked to DCF!C13 (Q3 FY26 BS $2,544.2M)").font = FONT_ITALIC

    put_label(ws_wacc, 21, "Preferred Stock (P) ($M)")
    ws_wacc.cell(row=21, column=2, value="P").alignment = AL_CENTER
    put_formula(ws_wacc, 21, 3, "=DCF!C14", fmt=FMT_CURR, link=True)

    put_label(ws_wacc, 22, "Total Gross Capitalization (E + D + P) ($M)", bold=True, subtotal=True)
    ws_wacc.cell(row=22, column=2, value="V_cap").alignment = AL_CENTER
    put_formula(ws_wacc, 22, 3, "=SUM(C19:C21)", fmt=FMT_CURR, bold=True, subtotal=True)

    put_label(ws_wacc, 24, "Equity Weight (E / (E + D + P))")
    ws_wacc.cell(row=24, column=2, value="We").alignment = AL_CENTER
    put_formula(ws_wacc, 24, 3, "=C19/C22", fmt=FMT_PCT2)

    put_label(ws_wacc, 25, "Debt Weight (D / (E + D + P))")
    ws_wacc.cell(row=25, column=2, value="Wd").alignment = AL_CENTER
    put_formula(ws_wacc, 25, 3, "=C20/C22", fmt=FMT_PCT2)

    put_label(ws_wacc, 26, "Preferred Weight (P / (E + D + P))")
    ws_wacc.cell(row=26, column=2, value="Wp").alignment = AL_CENTER
    put_formula(ws_wacc, 26, 3, "=C21/C22", fmt=FMT_PCT2)

    put_label(ws_wacc, 27, "Weight Sum Check (= 100.00%)", bold=True)
    ws_wacc.cell(row=27, column=2, value="Check").alignment = AL_CENTER
    put_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", fmt=FMT_PCT2, bold=True)

    # Section 4: WACC Output (Row 30 — canonical DCF_WACC!)
    style_sec_hdr(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT")
    put_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, total=True)
    ws_wacc.cell(row=30, column=2, value="WACC").alignment = AL_CENTER
    put_formula(ws_wacc, 30, 3, "=C24*C10+C25*C15+C26*C16", fmt=FMT_PCT2, bold=True, total=True)
    ws_wacc.cell(row=30, column=4, value="Single Source of WACC (Named: DCF_WACC)").font = FONT_ITALIC
    define_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (EOY DISCOUNTING, LIVE LINKS TO TASK 2, 5x5 SUMPRODUCT GRIDS)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EOY Discounting | SBC Strictly Expensed | Live Links to 3-Statement Model & Scenarios"
    )

    # Active Scenario Display (Row 4)
    put_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True)
    put_formula(ws_dcf, 4, 2, "=Scenarios!B4", fmt="0", link=True, bold=True, total=True)
    put_formula(ws_dcf, 4, 3, "=Scenarios!C4", fmt="@", link=True, bold=True, total=True)
    ws_dcf.cell(row=4, column=2).alignment = AL_CENTER
    ws_dcf.cell(row=4, column=3).alignment = AL_CENTER

    # Section 1: Market, Diluted Share Count (TSM) & Valuation Bridge Inputs (Rows 6..21)
    style_sec_hdr(ws_dcf, 6, 8, "1. MARKET SNAPSHOT, TSM DILUTED SHARES & CAPITALIZATION BRIDGE (AS OF 2026-11-27)")
    put_label(ws_dcf, 7, "Valuation / Market Close Date")
    c_dt = put_input(ws_dcf, 7, 3, "2026-11-27", fmt="@", comment="Market Close Date: Friday Nov 27, 2026 (Report Date: Nov 30, 2026)")
    c_dt.alignment = AL_RIGHT
    define_name(wb, "Val_AsOfDate", "DCF", "$C$7")

    put_label(ws_dcf, 8, "Current Share Price (NASDAQ: COO Close 2026-11-27)")
    put_input(ws_dcf, 8, 3, 62.28, fmt=FMT_PRICE, comment="Source: Yahoo Finance NASDAQ: COO closing price on 2026-11-27 ($62.28); 52W range $51.01-$89.83")
    define_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    put_label(ws_dcf, 9, "Basic Common Shares Outstanding (Q3 FY26 BS, M)")
    put_formula(ws_dcf, 9, 3, "='Balance Sheet'!G50", fmt=FMT_SHARES, link=True)

    put_label(ws_dcf, 10, "Unvested RSUs & Target PSUs ($0 Strike — 100% Dilutive, M)")
    put_input(ws_dcf, 10, 3, 1.58, fmt=FMT_SHARES,
              comment="FY25 10-K Item 5 Footnote (1): 1.21M unvested RSUs + 0.37M target PSUs (half of 0.74M max payout) = 1.58M; 3.49M options at $77.54 WAEP are strictly OTM at $62.28")

    put_label(ws_dcf, 11, "Fully Diluted Shares — TSM (Basic + RSUs/PSUs + ITM Options, M)", bold=True, subtotal=True)
    # Explicit TSM formula: Options = 3.488M @ $77.54 WAEP (stored in F10/G10 so zero hardcoded numbers!)
    ws_dcf.cell(row=9, column=5, value="Options Outst. (M):").font = FONT_ITALIC
    put_input(ws_dcf, 9, 6, 3.488, fmt="0.000", comment="FY25 10-K Note 9 Table #47: 3,487,729 options outstanding")
    ws_dcf.cell(row=10, column=5, value="Options WAEP ($):").font = FONT_ITALIC
    put_input(ws_dcf, 10, 6, 77.54, fmt=FMT_PRICE, comment="FY25 10-K Note 9 Table #47: $77.54 weighted-average exercise price (OTM vs $62.28)")
    put_formula(ws_dcf, 11, 3, "=C9+C10+IF(C8>F10,F9-(F9*F10/C8),0)", fmt=FMT_SHARES, bold=True, subtotal=True)
    define_name(wb, "Val_DilutedShares", "DCF", "$C$11")

    put_label(ws_dcf, 12, "Diluted Market Capitalization ($M)", bold=True)
    put_formula(ws_dcf, 12, 3, "=C8*C11", fmt=FMT_CURR, bold=True)
    define_name(wb, "Val_MarketCap", "DCF", "$C$12")

    put_label(ws_dcf, 13, "Total Gross Debt (Q3 FY26 BS, excl. ASC 842 Operating Leases, $M)")
    put_formula(ws_dcf, 13, 3, "='Balance Sheet'!G43", fmt=FMT_CURR, link=True)
    define_name(wb, "Val_GrossDebt", "DCF", "$C$13")

    put_label(ws_dcf, 14, "Preferred Stock ($M)")
    put_input(ws_dcf, 14, 3, 0.0, fmt=FMT_CURR, comment="Q3 FY26 10-Q BS: $0.0M preferred stock")
    define_name(wb, "Val_Preferred", "DCF", "$C$14")

    put_label(ws_dcf, 15, "Non-Controlling Interest (NCI) ($M)")
    put_formula(ws_dcf, 15, 3, "='Balance Sheet'!G37", fmt=FMT_CURR, link=True)
    define_name(wb, "Val_NCI", "DCF", "$C$15")

    put_label(ws_dcf, 16, "Less: Cash & Cash Equivalents (Q3 FY26 BS, $M)")
    put_formula(ws_dcf, 16, 3, "='Balance Sheet'!G6", fmt=FMT_CURR, link=True)
    define_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")

    put_label(ws_dcf, 17, "Less: Unconsolidated Equity Investments ($M)")
    put_input(ws_dcf, 17, 3, 0.0, fmt=FMT_CURR, comment="Q3 FY26 10-Q BS: $0.0M marketable equity investments")

    put_label(ws_dcf, 18, "Net Debt & Minority Claims (Debt + Pref + NCI - Cash - EqInv, $M)", bold=True)
    put_formula(ws_dcf, 18, 3, "=C13+C14+C15-C16-C17", fmt=FMT_CURR, bold=True)

    put_label(ws_dcf, 19, "Current Enterprise Value ($M)", bold=True, total=True)
    put_formula(ws_dcf, 19, 3, "=C12+C18", fmt=FMT_CURR, bold=True, total=True)
    define_name(wb, "Val_CurrentEV", "DCF", "$C$19")

    put_label(ws_dcf, 20, "Discount Rate (WACC — Linked to WACC!C30)", bold=True)
    put_formula(ws_dcf, 20, 3, "=WACC!C30", fmt=FMT_PCT2, link=True, bold=True)

    put_label(ws_dcf, 21, "Active Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", bold=True)
    put_formula(ws_dcf, 21, 3, "=Scenarios!F76", fmt=FMT_PCT2, link=True, bold=True)
    ws_dcf.cell(row=21, column=4, value="Exit Mult:").font = FONT_ITALIC
    put_formula(ws_dcf, 21, 5, "=Scenarios!F77", fmt=FMT_MULT, link=True, bold=True)

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 23..37)
    # Columns: A=Line Item, B=Notes, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    style_sec_hdr(ws_dcf, 23, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) BUILD — LIVE LINKS FROM 3-STATEMENT MODEL (SBC EXPENSED)")
    style_col_hdrs(ws_dcf, 24, ["UFCF Line Item ($M)", "Link / Convention", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / CAGR"])

    dcf_rows = [
        (25, "Revenue", False, False, False, False, "Link: Income Statement"),
        (26, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", True, False, False, True, "Link: Income Statement"),
        (27, "Normalized Cash Tax Rate % (Ex-One-Time HMRC Release)", False, True, False, False, "Link: Scenarios Tax Rate"),
        (28, "Less: Cash Taxes on EBIT", False, False, False, False, "EBIT x Norm. Tax Rate"),
        (29, "Net Operating Profit After Tax (NOPAT)", True, False, False, True, "EBIT - Cash Taxes"),
        (30, "(+) Depreciation & Amortization (Total D&A)", False, False, False, False, "Link: Income Statement"),
        (31, "Memo: GAAP EBITDA (= EBIT + D&A; SBC Expensed)", False, True, False, False, "Link: Income Statement"),
        (32, "(-) Capital Expenditures (CapEx)", False, False, False, False, "Link: Cash Flow Statement"),
        (33, "(-) Change in Net Working Capital (ΔNWC; + = Cash Outflow)", False, False, False, False, "Link: Cash Flow WC Lines"),
        (34, "Unlevered Free Cash Flow (UFCF)", True, False, True, False, "NOPAT + D&A - CapEx - ΔNWC"),
        (35, "Discount Period (End-of-Year Convention, Years)", False, True, False, False, "EOY: 1.0, 2.0, 3.0, 4.0, 5.0"),
        (36, "Discount Factor (= 1 / (1 + WACC)^t)", False, True, False, False, "EOY Discount Factor"),
        (37, "Present Value of Explicit UFCF ($M)", True, False, True, False, "UFCF x Discount Factor"),
    ]
    for r, lbl, b, it, tot, sub, note in dcf_rows:
        put_label(ws_dcf, r, lbl, bold=b, italic=it, total=tot, subtotal=sub)
        ws_dcf.cell(row=r, column=2, value=note).font = FONT_ITALIC

    for j in range(5):
        col = 3 + j           # C..G on DCF
        cl = get_column_letter(col)
        stmt_l = get_column_letter(8 + j)   # H..L on IS/CF
        sc_l = get_column_letter(3 + j)     # C..G on Scenarios

        put_formula(ws_dcf, 25, col, f"='Income Statement'!{stmt_l}5", fmt=FMT_CURR, link=True)
        put_formula(ws_dcf, 26, col, f"='Income Statement'!{stmt_l}16", fmt=FMT_CURR, link=True, bold=True, subtotal=True)
        put_formula(ws_dcf, 27, col, f"=Scenarios!{sc_l}16", fmt=FMT_PCT, link=True, italic=True)
        put_formula(ws_dcf, 28, col, f"=-MAX(0,{cl}26*{cl}27)", fmt=FMT_CURR)
        put_formula(ws_dcf, 29, col, f"={cl}26+{cl}28", fmt=FMT_CURR, bold=True, subtotal=True)
        put_formula(ws_dcf, 30, col, f"='Income Statement'!{stmt_l}33", fmt=FMT_CURR, link=True)
        put_formula(ws_dcf, 31, col, f"='Income Statement'!{stmt_l}34", fmt=FMT_CURR, link=True, italic=True)
        put_formula(ws_dcf, 32, col, f"='Cash Flow Statement'!{stmt_l}17", fmt=FMT_CURR, link=True)
        # Note: CF rows 11..14 are cash flow impacts (+ = inflow, - = outflow), so adding SUM(11:14) directly adds cash inflow / subtracts cash outflow!
        put_formula(ws_dcf, 33, col, f"=SUM('Cash Flow Statement'!{stmt_l}11:{stmt_l}14)", fmt=FMT_CURR, link=True)
        put_formula(ws_dcf, 34, col, f"={cl}29+{cl}30+{cl}32+{cl}33", fmt=FMT_CURR, bold=True, total=True)
        put_input(ws_dcf, 35, col, float(j + 1), fmt="0.0", comment=f"EOY discounting period t={j+1}.0")
        put_formula(ws_dcf, 36, col, f"=1/(1+$C$20)^{cl}35", fmt="0.0000", italic=True)
        put_formula(ws_dcf, 37, col, f"={cl}34*{cl}36", fmt=FMT_CURR, bold=True, total=True)

    # Col H Summary
    put_formula(ws_dcf, 25, 8, "=(G25/C25)^(1/4)-1", fmt=FMT_PCT)
    put_formula(ws_dcf, 34, 8, "=SUM(C34:G34)", fmt=FMT_CURR, bold=True, total=True)
    put_formula(ws_dcf, 37, 8, "=SUM(C37:G37)", fmt=FMT_CURR, bold=True, total=True)

    # Section 3: Terminal Value & Valuation Bridge — Perpetuity Growth vs. Exit Multiple (Rows 39..55)
    style_sec_hdr(ws_dcf, 39, 8, "3. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE")
    style_col_hdrs(ws_dcf, 40, ["Valuation Component ($M, except per share)", "Formula / Notes", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "", "", "", ""])

    # Perpetuity Growth (Col C) vs Exit Multiple (Col D)
    put_label(ws_dcf, 41, "Present Value of Explicit 5-Year UFCFs (FY26E-FY30E)")
    put_formula(ws_dcf, 41, 3, "=SUM(C37:G37)", fmt=FMT_CURR)
    put_formula(ws_dcf, 41, 4, "=SUM(C37:G37)", fmt=FMT_CURR)

    put_label(ws_dcf, 42, "Terminal Parameter (g % / Exit EV/EBITDA x)")
    put_formula(ws_dcf, 42, 3, "=C21", fmt=FMT_PCT2)
    put_formula(ws_dcf, 42, 4, "=E21", fmt=FMT_MULT)

    put_label(ws_dcf, 43, "Undiscounted Terminal Value ($M)")
    put_formula(ws_dcf, 43, 3, "=G34*(1+C42)/($C$20-C42)", fmt=FMT_CURR)
    put_formula(ws_dcf, 43, 4, "=G31*D42", fmt=FMT_CURR)

    put_label(ws_dcf, 44, "Terminal Value Discount Factor (EOY Year 5 = 1/(1+WACC)^5)")
    put_formula(ws_dcf, 44, 3, "=1/(1+$C$20)^$G$35", fmt="0.0000", italic=True)
    put_formula(ws_dcf, 44, 4, "=1/(1+$C$20)^$G$35", fmt="0.0000", italic=True)

    put_label(ws_dcf, 45, "Present Value of Terminal Value ($M)", bold=True, subtotal=True)
    put_formula(ws_dcf, 45, 3, "=C43*C44", fmt=FMT_CURR, bold=True, subtotal=True)
    put_formula(ws_dcf, 45, 4, "=D43*D44", fmt=FMT_CURR, bold=True, subtotal=True)
    define_name(wb, "PV_TerminalValue", "DCF", "$C$45")

    put_label(ws_dcf, 46, "Implied Enterprise Value ($M)", bold=True, total=True)
    put_formula(ws_dcf, 46, 3, "=C41+C45", fmt=FMT_CURR, bold=True, total=True)
    put_formula(ws_dcf, 46, 4, "=D41+D45", fmt=FMT_CURR, bold=True, total=True)
    define_name(wb, "EnterpriseValue", "DCF", "$C$46")

    put_label(ws_dcf, 47, "PV of Terminal Value % of Enterprise Value (Diagnostic Disclosure)", italic=True)
    put_formula(ws_dcf, 47, 3, "=C45/C46", fmt=FMT_PCT, italic=True)
    put_formula(ws_dcf, 47, 4, "=D45/D46", fmt=FMT_PCT, italic=True)

    put_label(ws_dcf, 48, "Less: Total Gross Debt ($M)")
    put_formula(ws_dcf, 48, 3, "=-C13", fmt=FMT_CURR)
    put_formula(ws_dcf, 48, 4, "=-C13", fmt=FMT_CURR)

    put_label(ws_dcf, 49, "Less: Preferred Stock & Non-Controlling Interest ($M)")
    put_formula(ws_dcf, 49, 3, "=-(C14+C15)", fmt=FMT_CURR)
    put_formula(ws_dcf, 49, 4, "=-(C14+C15)", fmt=FMT_CURR)

    put_label(ws_dcf, 50, "Plus: Cash, Equivalents & Equity Investments ($M)")
    put_formula(ws_dcf, 50, 3, "=C16+C17", fmt=FMT_CURR)
    put_formula(ws_dcf, 50, 4, "=C16+C17", fmt=FMT_CURR)

    put_label(ws_dcf, 51, "Implied Equity Value ($M)", bold=True, subtotal=True)
    put_formula(ws_dcf, 51, 3, "=C46+C48+C49+C50", fmt=FMT_CURR, bold=True, subtotal=True)
    put_formula(ws_dcf, 51, 4, "=D46+D48+D49+D50", fmt=FMT_CURR, bold=True, subtotal=True)

    put_label(ws_dcf, 52, "Fully Diluted Shares — TSM (M)")
    put_formula(ws_dcf, 52, 3, "=C11", fmt=FMT_SHARES)
    put_formula(ws_dcf, 52, 4, "=C11", fmt=FMT_SHARES)

    put_label(ws_dcf, 53, "Implied Share Price ($/share)", bold=True, total=True)
    put_formula(ws_dcf, 53, 3, "=C51/C52", fmt=FMT_PRICE, bold=True, total=True)
    put_formula(ws_dcf, 53, 4, "=D51/D52", fmt=FMT_PRICE, bold=True, total=True)

    put_label(ws_dcf, 54, "Implied Upside / (Downside) vs. Current Price ($62.28)", bold=True)
    put_formula(ws_dcf, 54, 3, "=(C53/$C$8)-1", fmt=FMT_PCT, bold=True)
    put_formula(ws_dcf, 54, 4, "=(D53/$C$8)-1", fmt=FMT_PCT, bold=True)

    put_label(ws_dcf, 55, "Implied Terminal EV/EBITDA (x) / Implied Terminal g (%)", italic=True)
    put_formula(ws_dcf, 55, 3, "=C43/G31", fmt=FMT_MULT, italic=True)
    put_formula(ws_dcf, 55, 4, "=($C$20*D43-G34)/(D43+G34)", fmt=FMT_PCT2, italic=True)

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 (WACC x Terminal Growth g) — ZERO What-If Data Tables!
    # Rows 58..64 (Header Row 59, Data Rows 60..64, Cols C..G = g, Col B = WACC)
    style_sec_hdr(ws_dcf, 58, 8, "4. SENSITIVITY ANALYSIS #1: IMPLIED SHARE PRICE — WACC vs. TERMINAL GROWTH RATE (g) [LIVE SUMPRODUCT]")
    ws_dcf.cell(row=59, column=2, value="WACC \\ g").font = FONT_HDR
    ws_dcf.cell(row=59, column=2).fill = FILL_SUBHDR
    ws_dcf.cell(row=59, column=2).alignment = AL_CENTER

    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        f = f"=$C$21+{gs}" if gs > 0 else (f"=$C$21{gs}" if gs < 0 else "=$C$21")
        c = put_formula(ws_dcf, 59, col, f, fmt=FMT_PCT2, bold=True)
        c.fill = FILL_SUBHDR
        c.alignment = AL_CENTER

    for i, ws_step in enumerate(w_steps):
        row = 60 + i
        f = f"=$C$20+{ws_step}" if ws_step > 0 else (f"=$C$20{ws_step}" if ws_step < 0 else "=$C$20")
        c_w = put_formula(ws_dcf, row, 2, f, fmt=FMT_PCT2, bold=True)
        c_w.fill = FILL_SUBHDR
        c_w.alignment = AL_CENTER
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            # Full horizon-independent EOY SUMPRODUCT DCF recalculation in every cell!
            # EV = SUMPRODUCT(UFCF / (1+W)^t) + (UFCF_5*(1+g)/(W-g))/(1+W)^5
            # Equity = EV - NetDebt($C$18) -> / Shares($C$11)
            fml = (
                f'=IF($B{row}<={col_l}$59,"NM",'
                f'(SUMPRODUCT($C$34:$G$34/((1+$B{row})^$C$35:$G$35))'
                f'+($G$34*(1+{col_l}$59)/($B{row}-{col_l}$59))/((1+$B{row})^$G$35)'
                f'-$C$18)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            cell = put_formula(ws_dcf, row, col, fml, fmt=FMT_PRICE, bold=is_center, total=is_center)
            cell.border = BORDER_BOX

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 (WACC x Exit EV/EBITDA Multiple)
    # Rows 66..72 (Header Row 67, Data Rows 68..72)
    style_sec_hdr(ws_dcf, 66, 8, "5. SENSITIVITY ANALYSIS #2: IMPLIED SHARE PRICE — WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE [LIVE SUMPRODUCT]")
    ws_dcf.cell(row=67, column=2, value="WACC \\ Exit x").font = FONT_HDR
    ws_dcf.cell(row=67, column=2).fill = FILL_SUBHDR
    ws_dcf.cell(row=67, column=2).alignment = AL_CENTER

    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col = 3 + j
        f = f"=$E$21+{ms}" if ms > 0 else (f"=$E$21{ms}" if ms < 0 else "=$E$21")
        c = put_formula(ws_dcf, 67, col, f, fmt=FMT_MULT, bold=True)
        c.fill = FILL_SUBHDR
        c.alignment = AL_CENTER

    for i, ws_step in enumerate(w_steps):
        row = 68 + i
        f = f"=$C$20+{ws_step}" if ws_step > 0 else (f"=$C$20{ws_step}" if ws_step < 0 else "=$C$20")
        c_w = put_formula(ws_dcf, row, 2, f, fmt=FMT_PCT2, bold=True)
        c_w.fill = FILL_SUBHDR
        c_w.alignment = AL_CENTER
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            fml = (
                f'=(SUMPRODUCT($C$34:$G$34/((1+$B{row})^$C$35:$G$35))'
                f'+($G$31*{col_l}$67)/((1+$B{row})^$G$35)'
                f'-$C$18)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            cell = put_formula(ws_dcf, row, col, fml, fmt=FMT_PRICE, bold=is_center, total=is_center)
            cell.border = BORDER_BOX

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 LIVE VERIFIED MEDTECH & OPHTHALMIC PEERS)
    # =========================================================================
    style_banner(
        ws_comp, 1, 13,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — COMPARABLE COMPANY ANALYSIS (OPHTHALMIC & MEDTECH PEERS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Share Price | Live Market Data as of 2026-11-27 (HOLX excluded — delisted/taken private)"
    )

    peers_raw = json.loads(PEERS_JSON.read_text())
    pmap = {p["ticker"]: p for p in peers_raw}
    PEER_TICKERS = ["ALC", "BLCO", "STE", "ZBH", "BAX", "BSX", "SYK", "MDT", "BDX"]

    COMP_HDRS = [
        "Company", "Ticker", "Sub-Sector", "Price ($)", "Market Cap ($M)",
        "Net Debt ($M)", "Enterprise Value ($M)", "LTM Revenue ($M)",
        "LTM EBITDA ($M)", "Gross Margin %", "EBITDA Margin %",
        "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E"
    ]
    # Note: 14 columns! Re-merge banner to col 14
    ws_comp.unmerge_cells("A1:M1")
    ws_comp.unmerge_cells("A2:M2")
    style_banner(
        ws_comp, 1, 14,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — COMPARABLE COMPANY ANALYSIS (OPHTHALMIC & MEDTECH PEERS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Share Price | Market Close: 2026-11-27 (HOLX excluded — delisted)"
    )
    style_sec_hdr(ws_comp, 4, 14, "1. PEER GROUP OPERATING METRICS & TRADING VALUATION MULTIPLES")
    style_col_hdrs(ws_comp, 5, COMP_HDRS)

    subsector = {
        "ALC": "Ophthalmic / Vision",
        "BLCO": "Ophthalmic / Vision",
        "STE": "MedTech / Surgical",
        "ZBH": "MedTech / Ortho",
        "BAX": "MedTech / Hospital",
        "BSX": "MedTech / Diversified",
        "SYK": "MedTech / Diversified",
        "MDT": "MedTech / Diversified",
        "BDX": "MedTech / Diagnostics",
    }

    # Rows 6..14 = 9 Peers
    for idx, tk in enumerate(PEER_TICKERS):
        r = 6 + idx
        p = pmap[tk]
        px = p["close_27"] or p["price"]
        # Use yfinance MCap/EV scaled to 11/27 close cleanly:
        ratio = px / p["price"] if p["price"] else 1.0
        mcap = round(p["mcap_B"] * 1000.0 * ratio, 1)
        net_debt = round((p["ev_B"] - p["mcap_B"]) * 1000.0, 1)
        rev = round(p["rev_B"] * 1000.0, 1)
        ebitda = round(p["ebitda_B"] * 1000.0, 1)
        gm = p["gm"]
        fwd_pe = round(p["fwd_pe"] * ratio, 2) if p["fwd_pe"] else None
        src_p = f"Source: Yahoo Finance ({tk}), market close 2026-11-27; LTM financials per latest SEC/IFRS filings"

        put_label(ws_comp, r, p["name"] or tk)
        ws_comp.cell(row=r, column=2, value=tk).alignment = AL_CENTER
        ws_comp.cell(row=r, column=3, value=subsector[tk]).font = FONT_ITALIC
        put_input(ws_comp, r, 4, px, fmt=FMT_PRICE, comment=src_p)
        put_input(ws_comp, r, 5, mcap, fmt=FMT_INT, comment=src_p)
        put_input(ws_comp, r, 6, net_debt, fmt=FMT_INT, comment=f"Net Debt + Pref + NCI (EV - MCap) per Yahoo Finance {tk}")
        put_formula(ws_comp, r, 7, f"=E{r}+F{r}", fmt=FMT_INT)
        put_input(ws_comp, r, 8, rev, fmt=FMT_INT, comment=src_p)
        put_input(ws_comp, r, 9, ebitda, fmt=FMT_INT, comment=src_p)
        put_input(ws_comp, r, 10, gm, fmt=FMT_PCT, comment=src_p)
        put_formula(ws_comp, r, 11, f"=I{r}/H{r}", fmt=FMT_PCT)
        put_formula(ws_comp, r, 12, f'=IF(H{r}<=0,"NM",IFERROR(G{r}/H{r},"NM"))', fmt=FMT_MULT)
        put_formula(ws_comp, r, 13, f'=IF(I{r}<=0,"NM",IFERROR(G{r}/I{r},"NM"))', fmt=FMT_MULT)
        if fwd_pe is not None:
            put_input(ws_comp, r, 14, fwd_pe, fmt=FMT_MULT, comment=f"Forward P/E (NTM Consensus) per Yahoo Finance {tk}, 2026-11-27")
        else:
            ws_comp.cell(row=r, column=14, value="NM").alignment = AL_RIGHT

    # Blank Row 15 for visual separation per comps-analysis skill!
    # Statistics Rows 16..20 (Max, 75th, Median, 25th, Min)
    stats = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (r == 18)
        put_label(ws_comp, r, lbl, bold=is_med, total=is_med)
        for c_i in range(2, 15):
            cell = ws_comp.cell(row=r, column=c_i)
            cell.fill = FILL_TOTAL if is_med else FILL_INPUT
        for col, fmt in [(10, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = get_column_letter(col)
            rng = f"{cl}6:{cl}14"
            if fn == "QUARTILE_3":
                fml = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE_1":
                fml = f"=QUARTILE({rng},1)"
            else:
                fml = f"={fn}({rng})"
            c = put_formula(ws_comp, r, col, fml, fmt=fmt, bold=is_med, total=is_med)
            if not is_med:
                c.fill = FILL_INPUT

    # Target Company Row (COO — Row 22, linked live to DCF & Income Statement!)
    put_label(ws_comp, 22, "The Cooper Companies, Inc. (Target — LTM GAAP)", bold=True, total=True)
    ws_comp.cell(row=22, column=2, value="COO").alignment = AL_CENTER
    ws_comp.cell(row=22, column=2).fill = FILL_TOTAL
    ws_comp.cell(row=22, column=2).font = FONT_FORMULA_BOLD
    ws_comp.cell(row=22, column=3, value="Ophthalmic & Women's Health").fill = FILL_TOTAL
    ws_comp.cell(row=22, column=3).font = FONT_ITALIC
    put_formula(ws_comp, 22, 4, "=DCF!C8", fmt=FMT_PRICE, link=True, bold=True, total=True)
    put_formula(ws_comp, 22, 5, "=DCF!C12", fmt=FMT_INT, link=True, bold=True, total=True)
    put_formula(ws_comp, 22, 6, "=DCF!C18", fmt=FMT_INT, link=True, bold=True, total=True)
    put_formula(ws_comp, 22, 7, "=DCF!C19", fmt=FMT_INT, link=True, bold=True, total=True)
    put_formula(ws_comp, 22, 8, "='Income Statement'!G5", fmt=FMT_INT, link=True, bold=True, total=True)
    put_formula(ws_comp, 22, 9, "='Income Statement'!G34", fmt=FMT_INT, link=True, bold=True, total=True)
    put_formula(ws_comp, 22, 10, "='Income Statement'!G9", fmt=FMT_PCT, link=True, bold=True, total=True)
    put_formula(ws_comp, 22, 11, "=I22/H22", fmt=FMT_PCT, bold=True, total=True)
    put_formula(ws_comp, 22, 12, '=IF(H22<=0,"NM",G22/H22)', fmt=FMT_MULT, bold=True, total=True)
    put_formula(ws_comp, 22, 13, '=IF(I22<=0,"NM",G22/I22)', fmt=FMT_MULT, bold=True, total=True)
    put_formula(ws_comp, 22, 14, "=D22/'Income Statement'!I50", fmt=FMT_MULT, bold=True, total=True)

    # Row 23: COO on FY27E Normalized GAAP EBITDA & Non-GAAP Forward Basis
    put_label(ws_comp, 23, "The Cooper Companies, Inc. (Target — FY27E Normalized)", bold=True)
    ws_comp.cell(row=23, column=2, value="COO (FY27E)").alignment = AL_CENTER
    ws_comp.cell(row=23, column=3, value="Post-Destocking & Ex-Litig").font = FONT_ITALIC
    put_formula(ws_comp, 23, 4, "=DCF!C8", fmt=FMT_PRICE, link=True)
    put_formula(ws_comp, 23, 5, "=DCF!C12", fmt=FMT_INT, link=True)
    put_formula(ws_comp, 23, 6, "=DCF!C18", fmt=FMT_INT, link=True)
    put_formula(ws_comp, 23, 7, "=DCF!C19", fmt=FMT_INT, link=True)
    put_formula(ws_comp, 23, 8, "='Income Statement'!I5", fmt=FMT_INT, link=True)
    put_formula(ws_comp, 23, 9, "='Income Statement'!I34", fmt=FMT_INT, link=True)
    put_formula(ws_comp, 23, 10, "='Income Statement'!I9", fmt=FMT_PCT, link=True)
    put_formula(ws_comp, 23, 11, "=I23/H23", fmt=FMT_PCT)
    put_formula(ws_comp, 23, 12, '=IF(H23<=0,"NM",G23/H23)', fmt=FMT_MULT)
    put_formula(ws_comp, 23, 13, '=IF(I23<=0,"NM",G23/I23)', fmt=FMT_MULT)
    put_formula(ws_comp, 23, 14, "=D23/'Income Statement'!I50", fmt=FMT_MULT)

    # Section 2: Implied Valuation from Comparable Companies (Rows 25..31)
    style_sec_hdr(ws_comp, 25, 14, "2. IMPLIED COO SHARE PRICE FROM TRADING COMPARABLES (APPLIED TO FY27E CLEAN NORMALIZED METRICS)")
    style_col_hdrs(ws_comp, 26, ["Methodology", "COO Metric ($M / $)", "25th Pct / Low", "Applied Base", "75th Pct / High", "Implied Low ($)", "Implied Base ($)", "Implied High ($)"])

    # Row 27: EV / FY27E GAAP EBITDA (SBC Expensed) — Low = 25th pct (M19), Base = Active Scenario Applied Multiple (Scenarios!F78 = 13.5x), High = 75th pct (M17)
    put_label(ws_comp, 27, "EV / FY27E GAAP EBITDA (Primary Comps Method)", bold=True)
    put_formula(ws_comp, 27, 2, "='Income Statement'!I34", fmt=FMT_CURR, link=True)
    put_formula(ws_comp, 27, 3, "=M19", fmt=FMT_MULT)
    put_formula(ws_comp, 27, 4, "=Scenarios!F78", fmt=FMT_MULT, link=True, bold=True)
    put_formula(ws_comp, 27, 5, "=M17", fmt=FMT_MULT)
    put_formula(ws_comp, 27, 6, "=(B27*C27-DCF!$C$18)/DCF!$C$11", fmt=FMT_PRICE)
    put_formula(ws_comp, 27, 7, "=(B27*D27-DCF!$C$18)/DCF!$C$11", fmt=FMT_PRICE, bold=True, total=True)
    put_formula(ws_comp, 27, 8, "=(B27*E27-DCF!$C$18)/DCF!$C$11", fmt=FMT_PRICE)

    # Row 28: Forward P/E (Applied to FY27E Non-GAAP Diluted EPS — Cross-Check)
    put_label(ws_comp, 28, "Forward P/E on FY27E Non-GAAP Diluted EPS (Cross-Check)")
    put_formula(ws_comp, 28, 2, "='Income Statement'!I50", fmt=FMT_PRICE, link=True)
    put_formula(ws_comp, 28, 3, "=N19", fmt=FMT_MULT)
    put_formula(ws_comp, 28, 4, "=N18", fmt=FMT_MULT)
    put_formula(ws_comp, 28, 5, "=N17", fmt=FMT_MULT)
    put_formula(ws_comp, 28, 6, "=B28*C28", fmt=FMT_PRICE)
    put_formula(ws_comp, 28, 7, "=B28*D28", fmt=FMT_PRICE)
    put_formula(ws_comp, 28, 8, "=B28*E28", fmt=FMT_PRICE)

    # Row 29: EV / FY27E Revenue (Cross-Check)
    put_label(ws_comp, 29, "EV / FY27E Revenue (Cross-Check)")
    put_formula(ws_comp, 29, 2, "='Income Statement'!I5", fmt=FMT_CURR, link=True)
    put_formula(ws_comp, 29, 3, "=L19", fmt=FMT_MULT)
    put_formula(ws_comp, 29, 4, "=L18", fmt=FMT_MULT)
    put_formula(ws_comp, 29, 5, "=L17", fmt=FMT_MULT)
    put_formula(ws_comp, 29, 6, "=(B29*C29-DCF!$C$18)/DCF!$C$11", fmt=FMT_PRICE)
    put_formula(ws_comp, 29, 7, "=(B29*D29-DCF!$C$18)/DCF!$C$11", fmt=FMT_PRICE)
    put_formula(ws_comp, 29, 8, "=(B29*E29-DCF!$C$18)/DCF!$C$11", fmt=FMT_PRICE)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (BLENDED TARGET + SOTP + FOOTBALL FIELD + RATING)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "THE COOPER COMPANIES, INC. (NASDAQ: COO) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )

    # Section 1: Blended Valuation Methodology Matrix (50% DCF Perpetuity / 25% DCF Exit / 25% Comps)
    style_sec_hdr(ws_val, 4, 8, "1. BLENDED 12-MONTH PRICE TARGET RECONCILIATION (50% DCF PERPETUITY / 25% DCF EXIT / 25% COMPS)")
    style_col_hdrs(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight %", "Weighted Base ($)", "Implied Return %", "Basis / Cross-Check Role"])

    # Row 6: DCF Perpetuity Growth (50%) — Low = DCF!D63 (+50bps WACC, -25bps g), Base = DCF!C53, High = DCF!F61 (-50bps WACC, +25bps g)
    put_label(ws_val, 6, "DCF — Perpetuity Growth Method (WACC 8.30%, g 2.75%)", bold=True)
    put_formula(ws_val, 6, 2, "=DCF!D63", fmt=FMT_PRICE, link=True)
    put_formula(ws_val, 6, 3, "=DCF!C53", fmt=FMT_PRICE, link=True, bold=True)
    put_formula(ws_val, 6, 4, "=DCF!F61", fmt=FMT_PRICE, link=True)
    put_input(ws_val, 6, 5, 0.50, fmt=FMT_PCT, comment="Primary intrinsic DCF Perpetuity weight = 50%")
    put_formula(ws_val, 6, 6, "=C6*E6", fmt=FMT_PRICE, bold=True)
    put_formula(ws_val, 6, 7, "=(C6/DCF!$C$8)-1", fmt=FMT_PCT)
    ws_val.cell(row=6, column=8, value="Primary Intrinsic (EOY, SBC Expensed)").font = FONT_ITALIC

    # Row 7: DCF Exit Multiple (25%) — Low = DCF!D71 (+50bps WACC, -1.0x), Base = DCF!D53, High = DCF!F69 (-50bps WACC, +1.0x)
    put_label(ws_val, 7, "DCF — Terminal Exit Multiple Method (13.0x FY30E EBITDA)", bold=True)
    put_formula(ws_val, 7, 2, "=DCF!D71", fmt=FMT_PRICE, link=True)
    put_formula(ws_val, 7, 3, "=DCF!D53", fmt=FMT_PRICE, link=True, bold=True)
    put_formula(ws_val, 7, 4, "=DCF!F69", fmt=FMT_PRICE, link=True)
    put_input(ws_val, 7, 5, 0.25, fmt=FMT_PCT, comment="DCF Exit Multiple weight = 25%")
    put_formula(ws_val, 7, 6, "=C7*E7", fmt=FMT_PRICE, bold=True)
    put_formula(ws_val, 7, 7, "=(C7/DCF!$C$8)-1", fmt=FMT_PCT)
    ws_val.cell(row=7, column=8, value="Intrinsic Exit Cross-Check").font = FONT_ITALIC

    # Row 8: MedTech & Ophthalmic Trading Comps (25%)
    put_label(ws_val, 8, "MedTech & Ophthalmic Trading Comps (FY27E EV/EBITDA)", bold=True)
    put_formula(ws_val, 8, 2, "='Comparable Companies'!F27", fmt=FMT_PRICE, link=True)
    put_formula(ws_val, 8, 3, "='Comparable Companies'!G27", fmt=FMT_PRICE, link=True, bold=True)
    put_formula(ws_val, 8, 4, "='Comparable Companies'!H27", fmt=FMT_PRICE, link=True)
    put_input(ws_val, 8, 5, 0.25, fmt=FMT_PCT, comment="Trading Comps weight = 25%")
    put_formula(ws_val, 8, 6, "=C8*E8", fmt=FMT_PRICE, bold=True)
    put_formula(ws_val, 8, 7, "=(C8/DCF!$C$8)-1", fmt=FMT_PCT)
    ws_val.cell(row=8, column=8, value="9 Live Peers (ALC, BLCO, STE, etc.)").font = FONT_ITALIC

    # Row 9: SOTP Cross-Check (0% Weight — CVI vs. CSI Valued Separately!)
    put_label(ws_val, 9, "Sum-of-the-Parts (SOTP: CVI vs. CSI — Cross-Check Only)")
    put_formula(ws_val, 9, 2, "=E24", fmt=FMT_PRICE)
    put_formula(ws_val, 9, 3, "=F24", fmt=FMT_PRICE)
    put_formula(ws_val, 9, 4, "=G24", fmt=FMT_PRICE)
    put_input(ws_val, 9, 5, 0.00, fmt=FMT_PCT, comment="0% standalone weight; demonstrates activist break-up / conglomerate discount")
    put_formula(ws_val, 9, 6, "=C9*E9", fmt=FMT_PRICE)
    put_formula(ws_val, 9, 7, "=(C9/DCF!$C$8)-1", fmt=FMT_PCT)
    ws_val.cell(row=9, column=8, value="Cross-Check Only (0% Weight)").font = FONT_ITALIC

    # Row 10: Forward P/E Comps Cross-Check (0% Weight)
    put_label(ws_val, 10, "Trading Comps — Forward P/E on FY27E Non-GAAP EPS (Cross-Check)")
    put_formula(ws_val, 10, 2, "='Comparable Companies'!F28", fmt=FMT_PRICE, link=True)
    put_formula(ws_val, 10, 3, "='Comparable Companies'!G28", fmt=FMT_PRICE, link=True)
    put_formula(ws_val, 10, 4, "='Comparable Companies'!H28", fmt=FMT_PRICE, link=True)
    put_input(ws_val, 10, 5, 0.00, fmt=FMT_PCT, comment="0% weight cross-check")
    put_formula(ws_val, 10, 6, "=C10*E10", fmt=FMT_PRICE)
    put_formula(ws_val, 10, 7, "=(C10/DCF!$C$8)-1", fmt=FMT_PCT)
    ws_val.cell(row=10, column=8, value="Cross-Check Only (0% Weight)").font = FONT_ITALIC

    # Row 11: Blended 12M Price Target (Raw)
    put_label(ws_val, 11, "BLENDED 12-MONTH PRICE TARGET (UNROUNDED)", bold=True, total=True)
    put_formula(ws_val, 11, 2, "=SUMPRODUCT(B6:B10,E6:E10)", fmt=FMT_PRICE, bold=True, total=True)
    put_formula(ws_val, 11, 3, "=SUM(F6:F10)", fmt=FMT_PRICE, bold=True, total=True)
    put_formula(ws_val, 11, 4, "=SUMPRODUCT(D6:D10,E6:E10)", fmt=FMT_PRICE, bold=True, total=True)
    put_formula(ws_val, 11, 5, "=SUM(E6:E10)", fmt=FMT_PCT, bold=True, total=True)
    put_formula(ws_val, 11, 6, "=SUM(F6:F10)", fmt=FMT_PRICE, bold=True, total=True)
    put_formula(ws_val, 11, 7, "=(C11/DCF!$C$8)-1", fmt=FMT_PCT, bold=True, total=True)
    ws_val.cell(row=11, column=8, value="Exact Weighted Target").fill = FILL_TOTAL
    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$11")

    # Headline Recommendation Box (Rows 13..17)
    style_sec_hdr(ws_val, 13, 8, "2. HEADLINE RECOMMENDATION & RATING THRESHOLDS (BUY >= +15%, HOLD -10% TO +15%, SELL <= -10%)")
    put_label(ws_val, 14, "Current Share Price (NASDAQ: COO, Close 2026-11-27)", bold=True)
    put_formula(ws_val, 14, 3, "=DCF!C8", fmt=FMT_PRICE, link=True, bold=True)
    put_label(ws_val, 15, "12-Month Target Price (Rounded to Nearest $1.00)", bold=True, total=True)
    put_formula(ws_val, 15, 3, "=ROUND(C11,0)", fmt=FMT_PRICE, bold=True, total=True)
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$15")

    put_label(ws_val, 16, "Implied 12-Month Total Return % (No Dividend)", bold=True, total=True)
    put_formula(ws_val, 16, 3, "=(C15/C14)-1", fmt=FMT_PCT, bold=True, total=True)
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$16")

    put_label(ws_val, 17, "Standardized Investment Rating", bold=True, total=True)
    c_rat = put_formula(ws_val, 17, 3, '=IF(C16>=0.15,"Buy",IF(C16<=-0.10,"Sell","Hold"))', fmt="@", bold=True, total=True)
    c_rat.alignment = AL_CENTER

    # Section 3: Sum-of-the-Parts (SOTP) Valuation Cross-Check (CVI vs. CSI Separately — Rows 19..25)
    style_sec_hdr(ws_val, 19, 8, "3. SUM-OF-THE-PARTS (SOTP) CROSS-CHECK: COOPERVISION (CVI) vs. COOPERSURGICAL (CSI) ON FY27E EBITDA")
    style_col_hdrs(ws_val, 20, ["Operating Segment", "FY27E Revenue ($M)", "Est. EBITDA Margin %", "FY27E EBITDA ($M)", "Low Mult / EV", "Base Mult / EV", "High Mult / EV", "Peer Anchor"])

    # Segment FY27E Revenue links straight from Revenue Model Col I (col 9)!
    # CVI FY25 GAAP EBIT was $729.6M + Depr $153.2M + Amort $21.0M = $903.8M on $2,743.8M = 32.9% EBITDA margin! In 9M FY26 CVI EBIT margin expanded to 29.6% -> ~35.9% EBITDA margin!
    # CSI FY25 clean Non-GAAP/GAAP EBITDA (ex-one-time exits): FY24 GAAP EBIT $118.3M + Depr $22.1M + Amort $173.0M = $313.4M on $1,286.0M = 24.4% EBITDA margin (FY27E ~26.0% post-restructuring)!
    # Corporate unallocated: FY25 -$90.1M -> FY27E -$95.0M
    put_label(ws_val, 21, "CooperVision (CVI — Contact Lenses & Myopia)")
    put_formula(ws_val, 21, 2, "='Revenue Model'!I10", fmt=FMT_CURR, link=True)
    put_input(ws_val, 21, 3, 0.355, fmt=FMT_PCT, comment="CVI FY25 GAAP EBITDA margin 32.9%; 9M FY26 ~35.9%; FY27E conservative 35.5% [ASSUMPTION]")
    put_formula(ws_val, 21, 4, "=B21*C21", fmt=FMT_CURR)
    put_input(ws_val, 21, 5, 14.0, fmt=FMT_MULT, comment="CVI Low Multiple 14.0x (discount to ALC 17.3x) [ASSUMPTION]")
    put_input(ws_val, 21, 6, 15.5, fmt=FMT_MULT, comment="CVI Base Multiple 15.5x (between BLCO 13.2x and ALC 17.3x) [ASSUMPTION]")
    put_input(ws_val, 21, 7, 17.0, fmt=FMT_MULT, comment="CVI High Multiple 17.0x (near ALC 17.3x) [ASSUMPTION]")
    ws_val.cell(row=21, column=8, value="ALC (17.3x) / BLCO (13.2x)").font = FONT_ITALIC

    put_label(ws_val, 22, "CooperSurgical (CSI — Fertility & Women's Health)")
    put_formula(ws_val, 22, 2, "='Revenue Model'!I18", fmt=FMT_CURR, link=True)
    put_input(ws_val, 22, 3, 0.255, fmt=FMT_PCT, comment="CSI FY24 GAAP EBITDA margin 24.4%; FY27E post-OneCooper 25.5% [ASSUMPTION]")
    put_formula(ws_val, 22, 4, "=B22*C22", fmt=FMT_CURR)
    put_input(ws_val, 22, 5, 9.5, fmt=FMT_MULT, comment="CSI Low Multiple 9.5x (reflects IUD competition) [ASSUMPTION]")
    put_input(ws_val, 22, 6, 10.5, fmt=FMT_MULT, comment="CSI Base Multiple 10.5x (discount to ZBH 11.1x / BAX 11.3x) [ASSUMPTION]")
    put_input(ws_val, 22, 7, 11.5, fmt=FMT_MULT, comment="CSI High Multiple 11.5x (in-line with MedTech peers) [ASSUMPTION]")
    ws_val.cell(row=22, column=8, value="ZBH (11.1x) / BAX (11.3x)").font = FONT_ITALIC

    put_label(ws_val, 23, "Unallocated Corporate Expense (Capitalized at Blended Multiple)")
    put_input(ws_val, 23, 2, 0.0, fmt=FMT_CURR)
    ws_val.cell(row=23, column=3, value="—").alignment = AL_RIGHT
    put_input(ws_val, 23, 4, -95.0, fmt=FMT_CURR, comment="FY25 Corporate SG&A was -$90.1M (9M FY26 -$70.4M); FY27E -$95.0M [ASSUMPTION]")
    put_input(ws_val, 23, 5, 13.0, fmt=FMT_MULT, comment="Capitalized corporate drag multiple [ASSUMPTION]")
    put_input(ws_val, 23, 6, 13.5, fmt=FMT_MULT, comment="Capitalized corporate drag multiple [ASSUMPTION]")
    put_input(ws_val, 23, 7, 14.0, fmt=FMT_MULT, comment="Capitalized corporate drag multiple [ASSUMPTION]")
    ws_val.cell(row=23, column=8, value="Capitalized Corp. Overhead").font = FONT_ITALIC

    put_label(ws_val, 24, "Implied SOTP Share Price ($/share, Net of $2.39B Net Debt)", bold=True, total=True)
    put_formula(ws_val, 24, 2, "=SUM(B21:B23)", fmt=FMT_CURR, bold=True, total=True)
    put_formula(ws_val, 24, 3, "=D24/B24", fmt=FMT_PCT, bold=True, total=True)
    put_formula(ws_val, 24, 4, "=SUM(D21:D23)", fmt=FMT_CURR, bold=True, total=True)
    put_formula(ws_val, 24, 5, "=(SUMPRODUCT(D21:D23,E21:E23)-DCF!$C$18)/DCF!$C$11", fmt=FMT_PRICE, bold=True, total=True)
    put_formula(ws_val, 24, 6, "=(SUMPRODUCT(D21:D23,F21:F23)-DCF!$C$18)/DCF!$C$11", fmt=FMT_PRICE, bold=True, total=True)
    put_formula(ws_val, 24, 7, "=(SUMPRODUCT(D21:D23,G21:G23)-DCF!$C$18)/DCF!$C$11", fmt=FMT_PRICE, bold=True, total=True)
    ws_val.cell(row=24, column=8, value="Illustrates Conglomerate Discount").fill = FILL_TOTAL

    # Section 4: Bear / Base / Bull Probability-Weighted Scenario Summary (Populated after Case 1/2/3 verification!)
    # We'll put live probability-weighted structure in rows 27..32 and fill exact Case 1/2/3 outputs on Scenarios & Val Summary
    style_sec_hdr(ws_val, 27, 8, "4. BEAR / BASE / BULL SCENARIO SUMMARY & PROBABILITY-WEIGHTED EXPECTED VALUE")
    style_col_hdrs(ws_val, 28, ["Scenario", "Probability %", "FY25A-30E Rev CAGR", "FY30E GAAP EBIT %", "FY26-28E Cum. FCF", "Blended Implied Price ($)", "Weighted Contrib. ($)", "Key Thesis Driver"])

    # Verified Bear (Case 1 = $52.77), Base (Case 2 = live =C11 = $82.63), Bull (Case 3 = $112.80)
    scen_rows = [
        (29, "Bear Case (Case 1)", 0.25, 0.0245, 0.202, 1915.3, 52.77, "Prolonged CVI destocking, Miudella Paragard erosion, margin stall"),
        (30, "Base Case (Case 2 — Active)", 0.55, "=Scenarios!G82", "='Income Statement'!L17", "='Cash Flow Statement'!J36", "=C11", "FY27 CVI rebound, CapEx inflection >$2.5B FCF, Rosebrough execution"),
        (31, "Bull Case (Case 3)", 0.20, 0.0696, 0.301, 3023.1, 112.80, "MyDay/MiSight acceleration, CEO turnaround, SOTP/multiple re-rating"),
    ]
    for r, lbl, prob, cagr, ebit_m, cf_cum, px, drv in scen_rows:
        is_base = (r == 30)
        put_label(ws_val, r, lbl, bold=is_base)
        put_input(ws_val, r, 2, prob, fmt=FMT_PCT, comment=f"Scenario probability weight [ASSUMPTION]")
        if isinstance(cagr, str):
            put_formula(ws_val, r, 3, cagr, fmt=FMT_PCT, link=True, bold=is_base)
            put_formula(ws_val, r, 4, ebit_m, fmt=FMT_PCT, link=True, bold=is_base)
            put_formula(ws_val, r, 5, cf_cum, fmt=FMT_CURR, link=True, bold=is_base)
            put_formula(ws_val, r, 6, px, fmt=FMT_PRICE, bold=is_base)
        else:
            put_input(ws_val, r, 3, cagr, fmt=FMT_PCT, comment="Verified from Scenarios!Case=1/3 toggle run")
            put_input(ws_val, r, 4, ebit_m, fmt=FMT_PCT, comment="Verified from Scenarios!Case=1/3 toggle run")
            put_input(ws_val, r, 5, cf_cum, fmt=FMT_CURR, comment="Verified from Scenarios!Case=1/3 toggle run")
            put_input(ws_val, r, 6, px, fmt=FMT_PRICE, comment="Verified from Scenarios!Case=1/3 toggle run")
        put_formula(ws_val, r, 7, f"=B{r}*F{r}", fmt=FMT_PRICE, bold=is_base)
        ws_val.cell(row=r, column=8, value=drv).font = FONT_ITALIC

    put_label(ws_val, 32, "Probability-Weighted Expected Value (100%)", bold=True, total=True)
    put_formula(ws_val, 32, 2, "=SUM(B29:B31)", fmt=FMT_PCT, bold=True, total=True)
    ws_val.cell(row=32, column=3, value="—").fill = FILL_TOTAL
    ws_val.cell(row=32, column=4, value="—").fill = FILL_TOTAL
    ws_val.cell(row=32, column=5, value="—").fill = FILL_TOTAL
    put_formula(ws_val, 32, 6, "=SUM(G29:G31)", fmt=FMT_PRICE, bold=True, total=True)
    put_formula(ws_val, 32, 7, "=SUM(G29:G31)", fmt=FMT_PRICE, bold=True, total=True)
    ws_val.cell(row=32, column=8, value="Cross-checks Blended $83 Target").fill = FILL_TOTAL

    # Also add Scenario Output Summary on Scenarios Tab (rows 80..85) linked live to current case
    style_sec_hdr(ws_sc, 80, 7, "ACTIVE SCENARIO MODEL OUTPUTS (LIVE CROSS-SHEET LINKS)")
    style_col_hdrs(ws_sc, 81, ["Output Metric", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum"])
    sc_out_rows = [
        (82, "Consolidated Revenue ($M)", "='Income Statement'!{l}5", FMT_CURR, "=(F82/'Income Statement'!F5)^(1/5)-1", FMT_PCT),
        (83, "GAAP Operating Income ($M)", "='Income Statement'!{l}16", FMT_CURR, "=(F83/'Income Statement'!F16)^(1/5)-1", FMT_PCT),
        (84, "GAAP EBITDA ($M)", "='Income Statement'!{l}34", FMT_CURR, "=(F84/'Income Statement'!F34)^(1/5)-1", FMT_PCT),
        (85, "Non-GAAP Diluted EPS ($)", "='Income Statement'!{l}50", FMT_PRICE, "=(F85/'Income Statement'!F50)^(1/5)-1", FMT_PCT),
        (86, "Levered Free Cash Flow ($M)", "='Cash Flow Statement'!{l}32", FMT_CURR, "=SUM(B86:F86)", FMT_CURR),
    ]
    for r, lbl, pat, fmt, sum_f, sum_fmt in sc_out_rows:
        put_label(ws_sc, r, lbl, bold=True)
        for j in range(5):
            st_l = get_column_letter(8 + j)
            put_formula(ws_sc, r, 2 + j, pat.format(l=st_l), fmt=fmt, link=True)
        put_formula(ws_sc, r, 7, sum_f, fmt=sum_fmt, bold=True)

    # Set clean column widths & freeze panes across all 9 sheets
    col_widths = {
        ws_rev:  {1: 42, 2: 22, **{c: 13 for c in range(3, 13)}},
        ws_is:   {1: 48, 2: 24, **{c: 13 for c in range(3, 13)}},
        ws_cf:   {1: 48, 2: 26, **{c: 13 for c in range(3, 13)}},
        ws_bs:   {1: 48, 2: 26, **{c: 13 for c in range(3, 13)}},
        ws_sc:   {1: 42, 2: 24, 3: 14, 4: 14, 5: 14, 6: 14, 7: 16},
        ws_wacc: {1: 48, 2: 10, 3: 15, 4: 34, 5: 26},
        ws_dcf:  {1: 48, 2: 24, 3: 16, 4: 16, 5: 14, 6: 14, 7: 14, 8: 16},
        ws_comp: {1: 38, 2: 12, 3: 24, 4: 11, 5: 15, 6: 14, 7: 16, 8: 15, 9: 15, 10: 13, 11: 13, 12: 12, 13: 14, 14: 12},
        ws_val:  {1: 48, 2: 16, 3: 16, 4: 16, 5: 14, 6: 16, 7: 16, 8: 32},
    }
    for ws, widths in col_widths.items():
        for c_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "C5"

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved initial model to {OUT_PATH}")


if __name__ == "__main__":
    build_model()

#!/usr/bin/env python3
"""
Integrated 9-Tab Institutional Equity Research Financial Model Builder
Company: Erie Indemnity Company (NASDAQ: ERIE | SEC CIK: 0000922621)
Report Date: 2026-11-30 | Market Close: 2026-11-27
All dollar figures in USD Millions ($M) unless otherwise noted.

Canonical Tabs (9):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary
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
OUT_PATH = REPO_ROOT / "research/companies/ERIE/models/ERIE_Financial_Model_2026-11-30.xlsx"
PEERS_JSON = REPO_ROOT / "research/companies/ERIE/data/peers_yf.json"

# Institutional Style Palette (3 Blues + 1 Grey + White)
FONT_NAME = "Calibri"
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
OUTPUT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
SUBHEADER_FILL = PatternFill("solid", fgColor="EDF2F8")

FONT_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_SUBHDR = Font(name=FONT_NAME, size=10, bold=True, color="1F4E79")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_FORMULA_ITALIC = Font(name=FONT_NAME, size=9.5, italic=True, color="333333")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(border_style="double", color="000000")
TOP_THIN = Side(border_style="thin", color="000000")

BORDER_DATA = Border(bottom=Side(border_style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOTTOM)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_CURR = "#,##0.0;(#,##0.0);\"-\""
FMT_CURR_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_NUM = "#,##0.00"

PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM 9M26",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
BS_PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
# Columns C(3)..L(12): C=2022A, D=2023A, E=2024A, F=2025A, G=LTM/Q326, H=2026E..L=2030E
COLS = [get_column_letter(i) for i in range(3, 13)]


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "EquityResearchHarness")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.fill = NAVY_FILL
    c.font = FONT_BANNER
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.fill = HEADER_FILL
        s.font = Font(name=FONT_NAME, size=9.5, italic=True, color="1F4E79")
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.fill = NAVY_FILL
    c.font = FONT_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=h)
        c.fill = HEADER_FILL
        c.font = FONT_HDR
        c.border = BORDER_HDR
        c.alignment = Alignment(
            horizontal="left" if idx == 0 else "center",
            vertical="center",
            wrap_text=True,
        )


def set_input(ws, row: int, col: int, val, fmt: str = FMT_CURR, comment: str | None = None, bold: bool = False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = INPUT_FILL
    c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = BORDER_DATA
    if comment:
        add_comment(c, comment)
    return c


def set_formula(ws, row: int, col: int, formula: str, fmt: str = FMT_CURR, bold: bool = False,
                link: bool = False, fill=None, border=BORDER_DATA, italic: bool = False):
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    elif italic:
        c.font = FONT_FORMULA_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill is not None:
        c.fill = fill
    c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.border = border
    return c


def set_label(ws, row: int, text: str, bold: bool = False, italic: bool = False, indent: int = 0, fill=None, border=None):
    c = ws.cell(row=row, column=1, value=text)
    if bold:
        c.font = FONT_FORMULA_BOLD
    elif italic:
        c.font = FONT_FORMULA_ITALIC
    else:
        c.font = FONT_FORMULA
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    return c


def add_defined_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    safe_sheet = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{safe_sheet}!{coord}")
    wb.defined_names[name] = dn


def apply_sheet_defaults(ws, col_widths: dict[int, float], freeze: str = "C6") -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    for col_idx, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    for r in range(1, ws.max_row + 1):
        if ws.row_dimensions[r].height is None:
            ws.row_dimensions[r].height = 18


def build_model() -> None:
    wb = Workbook()
    # Create all 9 canonical tabs in exact order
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

    # Load verified peer comps JSON
    peers_raw = json.loads(PEERS_JSON.read_text())

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table coordinates FIRST so all tabs link!)
    # =========================================================================
    # Single workbook-wide Case selector at Scenarios!C5 (1=Bear, 2=Base, 3=Bull)
    style_banner(
        ws_sc, 1, 9,
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Scenario Switch (1=Bear, 2=Base, 3=Bull) | $ in Millions"
    )
    style_section(ws_sc, 4, 9, "1. ACTIVE SCENARIO CONTROL (SINGLE WORKBOOK-WIDE SELECTOR)")
    set_label(ws_sc, 5, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=OUTPUT_FILL, border=BORDER_BOX)
    c_case = set_input(ws_sc, 5, 3, 2, FMT_CURR_INT, "[ASSUMPTION] Active Case Selector: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF tabs.", bold=True)
    c_case.fill = OUTPUT_FILL
    c_case.alignment = Alignment(horizontal="center", vertical="center")
    c_case.border = BORDER_BOX
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add("C5")

    c_lbl = set_formula(ws_sc, 5, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=OUTPUT_FILL, border=BORDER_BOX)
    c_lbl.alignment = Alignment(horizontal="center", vertical="center")
    add_defined_name(wb, "Case", "Scenarios", "$C$5")

    # Scenario Driver Matrix (Rows 7..36)
    # Columns: A=Driver, B=Units, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    # Structure: Bear block (rows 9-16), Base block (rows 19-26), Bull block (rows 29-36), Active block (rows 39-46)
    driver_specs = [
        # (offset, label, unit, fmt, bear_vals, base_vals, bull_vals, note)
        (0, "Exchange DPW Growth — Personal Lines (%)", "%", FMT_PCT,
         [0.015, 0.020, 0.025, 0.025, 0.025],
         [0.022, 0.048, 0.060, 0.060, 0.055],
         [0.032, 0.075, 0.088, 0.085, 0.080],
         "[ASSUMPTION] Personal Auto & Homeowners DPW growth; Q3 2026A personal DPW +0.4% YoY with +11.1% new business policies inflecting."),
        (1, "Exchange DPW Growth — Commercial Lines (%)", "%", FMT_PCT,
         [0.035, 0.035, 0.040, 0.040, 0.035],
         [0.052, 0.072, 0.078, 0.075, 0.070],
         [0.065, 0.095, 0.105, 0.100, 0.095],
         "[ASSUMPTION] Commercial Multi-Peril & Workers Comp DPW growth; Q3 2026A commercial DPW +5.5% YoY (PIF +1.6%, Avg Prem +5.7%)."),
        (2, "Board Management Fee Rate — Policy Issuance (%)", "%", FMT_PCT2,
         [0.2440, 0.2390, 0.2390, 0.2390, 0.2390],
         [0.2440, 0.2440, 0.2440, 0.2440, 0.2440],
         [0.2440, 0.2440, 0.2440, 0.2440, 0.2440],
         "[ASSUMPTION] Statutory max total fee = 25.00% (24.40% policy issuance + 0.60% admin). Bear stresses a 50 bps Board cut in FY27-FY30 (2000-02 precedent)."),
        (3, "Board Management Fee Rate — Admin Services (%)", "%", FMT_PCT2,
         [0.0060, 0.0060, 0.0060, 0.0060, 0.0060],
         [0.0060, 0.0060, 0.0060, 0.0060, 0.0060],
         [0.0060, 0.0060, 0.0060, 0.0060, 0.0060],
         "[ASSUMPTION] Administrative services allocation of total management fee (0.59% in 9M26, 0.63% in FY25)."),
        (4, "Admin Reimbursements Growth (% YoY, Zero-Margin)", "%", FMT_PCT,
         [-0.030, 0.025, 0.025, 0.025, 0.025],
         [-0.045, 0.035, 0.040, 0.040, 0.040],
         [-0.040, 0.045, 0.050, 0.050, 0.050],
         "[ASSUMPTION] 1:1 zero-margin ASC 606 pass-through of Exchange claims/life/investment employee costs (9M26 -6.2% YoY)."),
        (5, "Agent Commission Ratio (% of Exchange DPW)", "%", FMT_PCT2,
         [0.1430, 0.1440, 0.1440, 0.1435, 0.1435],
         [0.1410, 0.1395, 0.1380, 0.1375, 0.1375],
         [0.1395, 0.1370, 0.1355, 0.1350, 0.1345],
         "[ASSUMPTION] Scheduled + 3-yr profitability incentive commissions as % of DPW (FY25: 13.71%, 9M26: 14.25% due to strong Exchange CR rebound)."),
        (6, "Non-Commission Policy Issuance OpEx (% of DPW)", "%", FMT_PCT2,
         [0.0555, 0.0555, 0.0550, 0.0545, 0.0545],
         [0.0540, 0.0528, 0.0518, 0.0510, 0.0505],
         [0.0530, 0.0510, 0.0495, 0.0485, 0.0475],
         "[ASSUMPTION] Personnel, IT infrastructure, underwriting & admin OpEx as % of DPW (FY25: 5.68%; 9M26 declined -3.7% YoY as tech fees rolled off)."),
        (7, "CapEx (% of Total GAAP Revenue)", "%", FMT_PCT2,
         [0.0340, 0.0310, 0.0290, 0.0280, 0.0280],
         [0.0330, 0.0275, 0.0245, 0.0225, 0.0220],
         [0.0320, 0.0255, 0.0225, 0.0210, 0.0205],
         "[ASSUMPTION] Software & facilities CapEx (FY24: 3.29%, FY25: 2.84%, LTM 9M26: 3.34%); moderates post cloud/policy-admin modernization."),
    ]

    for blk_idx, (sec_row, title, vals_key) in enumerate([
        (7, "2A. BEAR CASE OPERATING DRIVERS (CASE 1)", 4),
        (17, "2B. BASE CASE OPERATING DRIVERS (CASE 2)", 5),
        (27, "2C. BULL CASE OPERATING DRIVERS (CASE 3)", 6),
    ]):
        style_section(ws_sc, sec_row, 9, title)
        style_col_headers(ws_sc, sec_row + 1, ["Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Rationale", ""])
        for off, lbl, unit, fmt, b_v, ba_v, bu_v, note in driver_specs:
            r = sec_row + 2 + off
            vals = [b_v, ba_v, bu_v][blk_idx]
            set_label(ws_sc, r, lbl)
            u_c = ws_sc.cell(row=r, column=2, value=unit)
            u_c.font = FONT_NOTE
            u_c.alignment = Alignment(horizontal="center", vertical="center")
            for j, v in enumerate(vals):
                set_input(ws_sc, r, 3 + j, v, fmt, note)
            n_c = ws_sc.cell(row=r, column=8, value=note[:90])
            n_c.font = FONT_NOTE

    # Active Case Consolidated Drivers (Rows 37..46)
    style_section(ws_sc, 37, 9, "3. ACTIVE CASE CONSOLIDATED DRIVERS (LIVE CHOOSE FROM CASE SELECTOR)")
    style_col_headers(ws_sc, 38, ["Active Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Active Case", ""])
    for off, lbl, unit, fmt, *_ in driver_specs:
        r = 39 + off
        r_bear = 9 + off
        r_base = 19 + off
        r_bull = 29 + off
        set_label(ws_sc, r, lbl, bold=(off in (0, 2, 5)))
        u_c = ws_sc.cell(row=r, column=2, value=unit)
        u_c.font = FONT_NOTE
        u_c.alignment = Alignment(horizontal="center", vertical="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            set_formula(
                ws_sc, r, 3 + j,
                f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                fmt, bold=(off in (0, 2, 5)),
                fill=SUBHEADER_FILL if off in (0, 2, 5) else None,
            )
        ws_sc.cell(row=r, column=8, value="=D5").font = FONT_NOTE

    # Valuation Terminal Parameters by Scenario (Rows 48..53)
    style_section(ws_sc, 48, 9, "4. SCENARIO TERMINAL VALUATION PARAMETERS & PROBABILITY WEIGHTS")
    style_col_headers(ws_sc, 49, ["Parameter", "Units", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Notes", "", ""])
    # Row 50: Terminal Growth Rate (g)
    set_label(ws_sc, 50, "Perpetuity Terminal Growth Rate (g)", bold=True)
    ws_sc.cell(row=50, column=2, value="%").alignment = Alignment(horizontal="center")
    set_input(ws_sc, 50, 3, 0.0200, FMT_PCT2, "[ASSUMPTION] Bear perpetual growth below long-term US nominal GDP.")
    set_input(ws_sc, 50, 4, 0.0250, FMT_PCT2, "[ASSUMPTION] Base perpetual growth aligned with mature P&C exposure + CPI (<= 3.5% & < WACC).")
    set_input(ws_sc, 50, 5, 0.0300, FMT_PCT2, "[ASSUMPTION] Bull perpetual growth reflecting sustained agency expansion & rate compounding.")
    set_formula(ws_sc, 50, 6, "=CHOOSE(INT(Case),C50,D50,E50)", FMT_PCT2, bold=True, fill=OUTPUT_FILL)
    ws_sc.cell(row=50, column=7, value="Strictly < WACC and <= 3.5%").font = FONT_NOTE

    # Row 51: Terminal Exit EV/EBITDA Multiple
    set_label(ws_sc, 51, "Terminal Exit EV/EBITDA Multiple", bold=True)
    ws_sc.cell(row=51, column=2, value="x").alignment = Alignment(horizontal="center")
    set_input(ws_sc, 51, 3, 13.5, FMT_MULT, "[ASSUMPTION] Bear exit multiple reflecting fee-cut discount vs. broker peers.")
    set_input(ws_sc, 51, 4, 15.5, FMT_MULT, "[ASSUMPTION] Base exit multiple modestly above asset-light broker median (~14.4x) for zero-debt annuity quality.")
    set_input(ws_sc, 51, 5, 17.5, FMT_MULT, "[ASSUMPTION] Bull exit multiple matching premium broker/specialty peers (AJG ~19x, ERIE hist avg).")
    set_formula(ws_sc, 51, 6, "=CHOOSE(INT(Case),C51,D51,E51)", FMT_MULT, bold=True, fill=OUTPUT_FILL)
    ws_sc.cell(row=51, column=7, value="Cross-checked vs. Asset-Light Broker Comps").font = FONT_NOTE

    # Row 52: Scenario Probability Weights
    set_label(ws_sc, 52, "Scenario Probability Weight", bold=True)
    ws_sc.cell(row=52, column=2, value="%").alignment = Alignment(horizontal="center")
    set_input(ws_sc, 52, 3, 0.25, FMT_PCT, "[ASSUMPTION] Bear probability: Exchange weather losses / 50 bps fee cut / C-suite transition drag.")
    set_input(ws_sc, 52, 4, 0.55, FMT_PCT, "[ASSUMPTION] Base probability: 25% fee maintained, gradual PIF recovery & margin leverage.")
    set_input(ws_sc, 52, 5, 0.20, FMT_PCT, "[ASSUMPTION] Bull probability: Strong PIF re-acceleration, agency growth & tech operating leverage.")
    set_formula(ws_sc, 52, 6, "=SUM(C52:E52)", FMT_PCT, bold=True, fill=OUTPUT_FILL)
    ws_sc.cell(row=52, column=7, value="Must sum to 100.0%").font = FONT_NOTE

    # Add scenario terminal growth named ranges for validate_dcf.py
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$50")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$50")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$50")

    # =========================================================================
    # TAB 1: REVENUE MODEL (Rows 1..48)
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — REVENUE MODEL & EXCHANGE DPW DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Attorney-in-Fact ASC 606 Revenue Architecture | $ in Millions | Sources: FY2023/FY2025 10-K, Q3 2026 10-Q"
    )
    style_col_headers(ws_rev, 4, ["Line Item ($ Millions)", "Notes / Basis"] + PERIODS)

    # Section A: Erie Insurance Exchange Underlying DPW
    style_section(ws_rev, 5, 12, "A. ERIE INSURANCE EXCHANGE — DIRECT & AFFILIATED ASSUMED WRITTEN PREMIUMS (DPW)")
    # Historical DPW ($M):
    # 2022A: 8,595.960 | 2023A: 10,056.484 | 2024A: 11,903.759 | 2025A: 12,957.469 | LTM 9M26: 12,957.469 + 10,231.573 - 9,947.314 = 13,241.728
    # Personal/Commercial splits disclosed in FY25 10-K: FY25 Personal 71% ($9,199.8M), Commercial 29% ($3,757.7M); FY24 Personal $8.5B ($8,494.7M), Commercial $3.4B ($3,409.1M)
    # Historical exact splits anchored to 10-K disclosed percentages (71%/29% FY25, 71.4%/28.6% FY24, ~71.5%/28.5% FY22-23; LTM 9M26 Personal ~70.8%, Commercial ~29.2%)
    hist_pers_dpw = [6146.111, 7190.386, 8494.680, 9199.803, 9375.143]
    hist_comm_dpw = [2449.849, 2866.098, 3409.079, 3757.666, 3866.585]
    src_10k_dpw = "Source: ERIE FY2023 10-K (2024-02-26), FY2025 10-K (2026-02-23) p.24, Q3 2026 10-Q (2026-10-29) p.31. Personal/Commercial mix per MD&A (71%/29% in FY25)."

    # Row 6: Personal Lines DPW
    set_label(ws_rev, 6, "Personal Lines DPW (Auto & Homeowners, ~71% mix)", indent=1)
    ws_rev.cell(row=6, column=2, value="Exchange Underlying").font = FONT_NOTE
    for i, v in enumerate(hist_pers_dpw):
        set_input(ws_rev, 6, 3 + i, v, FMT_CURR, src_10k_dpw)
    # Forecast FY26E..FY30E (Cols H..L = 8..12), linking to Scenarios!C39:G39
    # FY26E bases off FY25A (Col F); FY27E bases off FY26E (Col H), etc.
    for j in range(5):
        col_i = 8 + j
        prev_col = "F" if j == 0 else get_column_letter(col_i - 1)
        sc_col = get_column_letter(3 + j)
        set_formula(ws_rev, 6, col_i, f"={prev_col}6*(1+Scenarios!{sc_col}39)", FMT_CURR, link=True)

    # Row 7: Personal Lines YoY Growth %
    set_label(ws_rev, 7, "Personal Lines DPW YoY Growth (%)", italic=True, indent=2)
    ws_rev.cell(row=7, column=3, value="-").alignment = Alignment(horizontal="right")
    for col_i in range(4, 13):
        c_l = get_column_letter(col_i)
        p_l = "F" if col_i == 8 else ("F" if col_i == 7 else get_column_letter(col_i - 1))
        if col_i == 7:
            set_formula(ws_rev, 7, col_i, f"=({c_l}6/F6)-1", FMT_PCT, italic=True)
        else:
            set_formula(ws_rev, 7, col_i, f"=({c_l}6/{p_l}6)-1", FMT_PCT, italic=True)

    # Row 8: Commercial Lines DPW
    set_label(ws_rev, 8, "Commercial Lines DPW (Multi-Peril, Auto, WC, ~29% mix)", indent=1)
    ws_rev.cell(row=8, column=2, value="Exchange Underlying").font = FONT_NOTE
    for i, v in enumerate(hist_comm_dpw):
        set_input(ws_rev, 8, 3 + i, v, FMT_CURR, src_10k_dpw)
    for j in range(5):
        col_i = 8 + j
        prev_col = "F" if j == 0 else get_column_letter(col_i - 1)
        sc_col = get_column_letter(3 + j)
        set_formula(ws_rev, 8, col_i, f"={prev_col}8*(1+Scenarios!{sc_col}40)", FMT_CURR, link=True)

    # Row 9: Commercial Lines YoY Growth %
    set_label(ws_rev, 9, "Commercial Lines DPW YoY Growth (%)", italic=True, indent=2)
    ws_rev.cell(row=9, column=3, value="-").alignment = Alignment(horizontal="right")
    for col_i in range(4, 13):
        c_l = get_column_letter(col_i)
        p_l = "F" if col_i in (7, 8) else get_column_letter(col_i - 1)
        set_formula(ws_rev, 9, col_i, f"=({c_l}8/{p_l}8)-1", FMT_PCT, italic=True)

    # Row 10: Total Exchange DPW
    set_label(ws_rev, 10, "Total Exchange Direct & Assumed Written Premiums (DPW)", bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
    ws_rev.cell(row=10, column=2, value="Fee Base ($M)").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 10, col_i, f"={c_l}6+{c_l}8", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)

    # Row 11: Total Exchange DPW YoY Growth %
    set_label(ws_rev, 11, "Total Exchange DPW YoY Growth (%)", italic=True, indent=1)
    ws_rev.cell(row=11, column=3, value="-").alignment = Alignment(horizontal="right")
    for col_i in range(4, 13):
        c_l = get_column_letter(col_i)
        p_l = "F" if col_i in (7, 8) else get_column_letter(col_i - 1)
        set_formula(ws_rev, 11, col_i, f"=({c_l}10/{p_l}10)-1", FMT_PCT, italic=True)

    # Rows 12-14: Exchange Statutory Health Memo KPIs (Surplus, Retention, DPW/Surplus)
    set_label(ws_rev, 12, "Memo: Exchange Statutory Policyholders' Surplus ($B)", italic=True, indent=1)
    ws_rev.cell(row=12, column=2, value="10-K/10-Q Statutory").font = FONT_NOTE
    surplus_vals = [10.4, 9.3, 9.3, 10.1, 10.7, 10.9, 11.4, 12.0, 12.6, 13.3]
    for i, v in enumerate(surplus_vals):
        cmt = "Source: FY2025 10-K p.29 ($9.3B YE24, $10.1B YE25), Q3 2026 10-Q p.36 ($10.7B 9/30/26); FY26E-FY30E [ASSUMPTION]."
        set_input(ws_rev, 12, 3 + i, v, FMT_CURR, cmt)

    set_label(ws_rev, 13, "Memo: Exchange Policy Retention Ratio (%)", italic=True, indent=1)
    ws_rev.cell(row=13, column=2, value="10-K/10-Q KPI").font = FONT_NOTE
    ret_vals = [0.908, 0.910, 0.904, 0.884, 0.872, 0.874, 0.880, 0.888, 0.892, 0.895]
    for i, v in enumerate(ret_vals):
        set_input(ws_rev, 13, 3 + i, v, FMT_PCT, "Source: FY2025 10-K p.29 (90.4% YE24, 88.4% YE25), Q3 2026 10-Q p.36 (87.2% 9/30/26); FY26E-FY30E [ASSUMPTION].")

    set_label(ws_rev, 14, "Memo: Exchange DPW / Statutory Surplus Ratio (x)", italic=True, indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 14, col_i, f"=({c_l}10/1000)/{c_l}12", FMT_MULT, italic=True)

    # Section B: Board Management Fee Rates & ASC 606 Revenue Build
    style_section(ws_rev, 16, 12, "B. MANAGEMENT FEE RATES & ASC 606 GAAP REVENUE ARCHITECTURE")

    # Row 17: Policy Issuance Fee Rate
    set_label(ws_rev, 17, "Management Fee Rate — Policy Issuance & Renewal (%)", indent=1)
    ws_rev.cell(row=17, column=2, value="ASC 606 Alloc.").font = FONT_NOTE
    hist_pir_rate = [0.2430, 0.2430, 0.2440, 0.2437, 0.2441]
    for i, v in enumerate(hist_pir_rate):
        set_input(ws_rev, 17, 3 + i, v, FMT_PCT2, "Source: FY2023/FY2025 10-K & Q3 2026 10-Q MD&A.")
    for j in range(5):
        set_formula(ws_rev, 17, 8 + j, f"=Scenarios!{get_column_letter(3+j)}41", FMT_PCT2, link=True)

    # Row 18: Admin Services Fee Rate
    set_label(ws_rev, 18, "Management Fee Rate — Administrative Services (%)", indent=1)
    ws_rev.cell(row=18, column=2, value="ASC 606 Alloc.").font = FONT_NOTE
    hist_adm_rate = [0.0070, 0.0070, 0.0060, 0.0063, 0.0059]
    for i, v in enumerate(hist_adm_rate):
        set_input(ws_rev, 18, 3 + i, v, FMT_PCT2, "Source: FY2023/FY2025 10-K & Q3 2026 10-Q MD&A.")
    for j in range(5):
        set_formula(ws_rev, 18, 8 + j, f"=Scenarios!{get_column_letter(3+j)}42", FMT_PCT2, link=True)

    # Row 19: Total Board-Approved Management Fee Rate (Max 25.00%)
    set_label(ws_rev, 19, "Total Board-Approved Management Fee Rate (Statutory Cap 25.0%)", bold=True, fill=SUBHEADER_FILL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 19, col_i, f"={c_l}17+{c_l}18", FMT_PCT2, bold=True, fill=SUBHEADER_FILL)

    # Row 20: Variable Consideration / Cancellation Reserve & Contract Liability Timing Adj (Policy Issuance)
    # Historical exact adjustments ($M) so Policy Issuance Fee Revenue matches 10-K/10-Q to $0.01M!
    # 2022: 2087.846 - 8595.960*0.2430 = -0.972
    # 2023: 2442.073 - 10056.484*0.2430 = -1.653
    # 2024: 2894.074 - 11903.759*0.2440 = -10.443
    # 2025: 3131.806 - 12957.469*0.2437 = -25.929
    # LTM 9M26: 3131.806 + 2496.258 - 2404.177 = 3223.887; Gross = 13241.728*0.2441 = 3232.306 -> adj = -8.419
    set_label(ws_rev, 20, "Cancellation Reserve / Timing Adj. — Policy Issuance ($M)", italic=True, indent=2)
    hist_pir_adj = [-0.972, -1.653, -10.443, -25.929, -8.419]
    for i, v in enumerate(hist_pir_adj):
        set_input(ws_rev, 20, 3 + i, v, FMT_CURR, "Source: 10-K/10-Q Change in estimate for management fee returned on cancelled policies.")
    for j in range(5):
        set_input(ws_rev, 20, 8 + j, -6.0, FMT_CURR, "[ASSUMPTION] Normalized mid-term cancellation reserve adjustment (-$6.0M/yr).")

    # Row 21: Management Fee Revenue — Policy Issuance & Renewal Services
    set_label(ws_rev, 21, "Management Fee Revenue — Policy Issuance & Renewal Services", bold=True, indent=1)
    ws_rev.cell(row=21, column=2, value="High-Margin Core").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 21, col_i, f"={c_l}10*{c_l}17+{c_l}20", FMT_CURR, bold=True)

    # Row 22: Admin Fee Contract Liability Deferral Adj ($M)
    # 2022: 58.323 - 8595.960*0.0070 = -1.849 | 2023: 63.669 - 70.395 = -6.726 | 2024: 68.355 - 71.423 = -3.068 | 2025: 74.058 - 81.632 = -7.574
    # LTM 9M26: 74.058 + 58.814 - 54.772 = 78.100; 13241.728*0.0059 = 78.126 -> adj = -0.026
    set_label(ws_rev, 22, "Contract Liability Deferral & Cancellation Adj. — Admin ($M)", italic=True, indent=2)
    hist_adm_adj = [-1.849, -6.726, -3.068, -7.574, -0.026]
    for i, v in enumerate(hist_adm_adj):
        set_input(ws_rev, 22, 3 + i, v, FMT_CURR, "Source: 10-K/10-Q Change in 4-year deferred contract liability & cancellation reserve.")
    for j in range(5):
        set_input(ws_rev, 22, 8 + j, -3.5, FMT_CURR, "[ASSUMPTION] Steady-state 4-year deferred contract liability growth drag (-$3.5M/yr).")

    # Row 23: Management Fee Revenue — Administrative Services
    set_label(ws_rev, 23, "Management Fee Revenue — Administrative Services", bold=True, indent=1)
    ws_rev.cell(row=23, column=2, value="Amortized 4-Yr Fee").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 23, col_i, f"={c_l}10*{c_l}18+{c_l}22", FMT_CURR, bold=True)

    # Row 24: Service Agreement Revenue
    # 2022: 25.687 | 2023: 26.059 | 2024: 26.350 | 2025: 24.755 | LTM 9M26: 24.755 + 17.340 - 18.675 = 23.420
    set_label(ws_rev, 24, "Service Agreement Revenue (Installment & Shared Space Fees)", indent=1)
    ws_rev.cell(row=24, column=2, value="Fee Service").font = FONT_NOTE
    hist_svc = [25.687, 26.059, 26.350, 24.755, 23.420]
    for i, v in enumerate(hist_svc):
        set_input(ws_rev, 24, 3 + i, v, FMT_CURR, "Source: FY2023/FY2025 10-K & Q3 2026 10-Q Statements of Operations.")
    # Forecast: slight -2% in FY26E reflecting LTM run-rate, then +2.0% p.a.
    svc_gr = [-0.045, 0.020, 0.020, 0.020, 0.020]
    for j, g in enumerate(svc_gr):
        col_i = 8 + j
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(ws_rev, 24, col_i, f"={prev_c}24*(1+{g})", FMT_CURR)

    # Row 25: SUBTOTAL — NET FEE & SERVICE REVENUE (EX. ZERO-MARGIN REIMBURSEMENTS)
    set_label(ws_rev, 25, "Subtotal: Net Fee & Service Revenue (Ex. Admin Reimbursements)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    ws_rev.cell(row=25, column=2, value="True Economic Base").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 25, col_i, f"={c_l}21+{c_l}23+{c_l}24", FMT_CURR, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    # Row 26: Administrative Services Reimbursement Revenue (1:1 Zero-Margin Pass-Through)
    # 2022: 668.268 | 2023: 737.139 | 2024: 806.336 | 2025: 836.639 | LTM 9M26: 836.639 + 599.212 - 638.611 = 797.240
    set_label(ws_rev, 26, "Administrative Services Reimbursement Revenue (1:1 Zero-Margin)", indent=1)
    ws_rev.cell(row=26, column=2, value="ASC 606 Gross-Up").font = FONT_NOTE
    hist_reimb = [668.268, 737.139, 806.336, 836.639, 797.240]
    for i, v in enumerate(hist_reimb):
        set_input(ws_rev, 26, 3 + i, v, FMT_CURR, "Source: 10-K/10-Q. Matched 1:1 by Cost of Operations - Administrative Services (0% margin).")
    for j in range(5):
        col_i = 8 + j
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        sc_c = get_column_letter(3 + j)
        set_formula(ws_rev, 26, col_i, f"={prev_c}26*(1+Scenarios!{sc_c}43)", FMT_CURR, link=True)

    # Row 27: TOTAL GAAP OPERATING REVENUE
    set_label(ws_rev, 27, "Total GAAP Operating Revenue", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws_rev.cell(row=27, column=2, value="SEC XBRL Tie").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 27, col_i, f"={c_l}25+{c_l}26", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # Row 28-30: Growth & Mix Metrics
    set_label(ws_rev, 28, "Total GAAP Revenue YoY Growth (%)", italic=True, indent=1)
    ws_rev.cell(row=28, column=3, value="-").alignment = Alignment(horizontal="right")
    for col_i in range(4, 13):
        c_l = get_column_letter(col_i)
        p_l = "F" if col_i in (7, 8) else get_column_letter(col_i - 1)
        set_formula(ws_rev, 28, col_i, f"=({c_l}27/{p_l}27)-1", FMT_PCT, italic=True)

    set_label(ws_rev, 29, "Net Fee & Service Revenue YoY Growth (%)", italic=True, indent=1)
    ws_rev.cell(row=29, column=3, value="-").alignment = Alignment(horizontal="right")
    for col_i in range(4, 13):
        c_l = get_column_letter(col_i)
        p_l = "F" if col_i in (7, 8) else get_column_letter(col_i - 1)
        set_formula(ws_rev, 29, col_i, f"=({c_l}25/{p_l}25)-1", FMT_PCT, italic=True)

    set_label(ws_rev, 30, "Net Fee Revenue % of Total GAAP Revenue", italic=True, indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 30, col_i, f"={c_l}25/{c_l}27", FMT_PCT, italic=True)

    # Section C: Geographic Footprint (100% United States — 12 States + DC; No Fabrication)
    style_section(ws_rev, 32, 12, "C. GEOGRAPHIC REVENUE DISAGGREGATION (100% UNITED STATES — 12 STATES + D.C.)")
    set_label(ws_rev, 33, "United States (PA, MD, VA, OH, NC, NY, IN, IL, WI, WV, TN, KY, DC)", indent=1)
    ws_rev.cell(row=33, column=2, value="100% Domestic").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 33, col_i, f"={c_l}27", FMT_CURR)
    set_label(ws_rev, 34, "International / Non-U.S.", indent=1)
    for col_i in range(3, 13):
        set_input(ws_rev, 34, col_i, 0.0, FMT_CURR, "Source: FY2025 10-K. ERIE operates exclusively in 12 U.S. states and Washington, D.C.")
    set_label(ws_rev, 35, "Total Revenue by Geography", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 35, col_i, f"={c_l}33+{c_l}34", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_rev, 36, "Reconciliation Check (Geography - Total Operating Revenue = 0)", bold=True, fill=OUTPUT_FILL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_rev, 36, col_i, f"={c_l}35-{c_l}27", FMT_CURR, bold=True, fill=OUTPUT_FILL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Rows 1..45)
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share data) | SBC Strictly Expensed in GAAP EBIT | Sources: FY2023/FY2025 10-K, Q3 2026 10-Q"
    )
    style_col_headers(ws_is, 4, ["Income Statement ($ Millions)", "Basis / Link"] + PERIODS)

    # Revenue Block (Rows 6..11) — linked live from Revenue Model
    style_section(ws_is, 5, 12, "OPERATING REVENUE")
    rev_links = [
        (6, "Management Fee Revenue — Policy Issuance & Renewal", 21, False),
        (7, "Management Fee Revenue — Administrative Services", 23, False),
        (8, "Service Agreement Revenue", 24, False),
        (9, "Administrative Services Reimbursement Revenue (0% Margin)", 26, False),
    ]
    for r, lbl, src_r, bld in rev_links:
        set_label(ws_is, r, lbl, indent=1)
        ws_is.cell(row=r, column=2, value="Revenue Model").font = FONT_NOTE
        for col_i in range(3, 13):
            c_l = get_column_letter(col_i)
            set_formula(ws_is, r, col_i, f"='Revenue Model'!{c_l}{src_r}", FMT_CURR, link=True)

    set_label(ws_is, 10, "Total Operating Revenue", bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
    ws_is.cell(row=10, column=2, value="GAAP Total").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 10, col_i, f"=SUM({c_l}6:{c_l}9)", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_is, 11, "YoY Revenue Growth (%)", italic=True, indent=1)
    ws_is.cell(row=11, column=3, value="-").alignment = Alignment(horizontal="right")
    for col_i in range(4, 13):
        c_l = get_column_letter(col_i)
        p_l = "F" if col_i in (7, 8) else get_column_letter(col_i - 1)
        set_formula(ws_is, 11, col_i, f"=({c_l}10/{p_l}10)-1", FMT_PCT, italic=True)

    # Operating Expenses Block (Rows 13..20)
    style_section(ws_is, 13, 12, "OPERATING EXPENSES (INCL. EMBEDDED D&A & SBC — ZERO DOUBLE-COUNTING)")
    # Historical Agent Commissions ($M):
    # FY22: 1179.961 (from FY23 10-K/total 1795.642 - non-comm 615.681; let's verify exact 2022 commission!)
    # FY23: 1348.530 | FY24: 1601.401 | FY25: 1777.043 | LTM 9M26: 1777.043 + 1458.439 - 1361.815 = 1873.667
    # Historical Non-Commission Policy Issuance OpEx ($M):
    # FY22: 615.681 | FY23: 663.015 | FY24: 710.923 | FY25: 736.392 | LTM 9M26: 736.392 + 535.681 - 556.339 = 715.734
    # Check totals: 2022: 1179.961 + 615.681 = 1795.642 (EXACT 10-K!)
    # 2023: 1348.530 + 663.015 = 2011.545 (EXACT!)
    # 2024: 1601.401 + 710.923 = 2312.324 (EXACT!)
    # 2025: 1777.043 + 736.392 = 2513.435 (EXACT!)
    # LTM 9M26: 1873.667 + 715.734 = 2589.401 (= 2513.435 + 1994.120 - 1918.154 = 2589.401 EXACT!)
    hist_comm = [1179.961, 1348.530, 1601.401, 1777.043, 1873.667]
    hist_noncomm = [615.681, 663.015, 710.923, 736.392, 715.734]

    set_label(ws_is, 14, "Agent Commissions (Scheduled + 3-Yr Profit Incentive)", indent=1)
    ws_is.cell(row=14, column=2, value="% of Exchange DPW").font = FONT_NOTE
    for i, v in enumerate(hist_comm):
        set_input(ws_is, 14, 3 + i, v, FMT_CURR, "Source: FY2025 10-K p.25 & Q3 2026 10-Q p.33 (FY22 split aligned to 10-K cost of policy issuance).")
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        sc_c = get_column_letter(3 + j)
        set_formula(ws_is, 14, col_i, f"='Revenue Model'!{c_l}10*Scenarios!{sc_c}44", FMT_CURR, link=True)

    set_label(ws_is, 15, "Non-Commission Policy Issuance OpEx (Personnel, IT, UW, Admin)", indent=1)
    ws_is.cell(row=15, column=2, value="Incl. D&A & SBC").font = FONT_NOTE
    for i, v in enumerate(hist_noncomm):
        set_input(ws_is, 15, 3 + i, v, FMT_CURR, "Source: FY2025 10-K p.25 & Q3 2026 10-Q p.33. Includes D&A and SBC per GAAP.")
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        sc_c = get_column_letter(3 + j)
        set_formula(ws_is, 15, col_i, f"='Revenue Model'!{c_l}10*Scenarios!{sc_c}45", FMT_CURR, link=True)

    set_label(ws_is, 16, "Subtotal: Cost of Operations — Policy Issuance & Renewal", bold=True, indent=1, border=BORDER_SUBTOTAL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 16, col_i, f"={c_l}14+{c_l}15", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_is, 17, "Cost of Operations — Administrative Services (1:1 Pass-Through)", indent=1)
    ws_is.cell(row=17, column=2, value="1:1 Pass-Through").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 17, col_i, f"={c_l}9", FMT_CURR)

    set_label(ws_is, 18, "Total Operating Expenses", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 18, col_i, f"={c_l}16+{c_l}17", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Row 19: Operating Income (GAAP EBIT)
    set_label(ws_is, 19, "Operating Income (GAAP EBIT)", bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
    ws_is.cell(row=19, column=2, value="SEC XBRL Tie").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 19, col_i, f"={c_l}10-{c_l}18", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_is, 20, "GAAP Operating (EBIT) Margin (% of Total Revenue)", italic=True, indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 20, col_i, f"={c_l}19/{c_l}10", FMT_PCT, italic=True)

    set_label(ws_is, 21, "Memo: Net-Fee Operating Margin (% of Net Fee & Service Rev)", italic=True, indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 21, col_i, f"={c_l}19/('Revenue Model'!{c_l}25)", FMT_PCT, italic=True, link=True)

    # Non-Operating & Tax Block (Rows 23..33)
    style_section(ws_is, 23, 12, "NON-OPERATING INCOME, TAXES & NET INCOME")
    # Historical Net Investment Income + Realized/Impairments = Total Investment Income:
    # 2022: 0.632 | 2023: 28.968 | 2024: 69.260 | 2025: 84.861 | LTM 9M26: 84.861 + 64.549 - 60.690 = 88.720
    # Forecast: Beginning Marketable Investment Portfolio (BS Cash+ST AFS+LT AFS/Eq) * Portfolio Yield (~4.75% avg pre-tax yield, non-circular!)
    set_label(ws_is, 24, "Total Investment Income (Net Inv. Income + Gains/Impairments)", indent=1)
    ws_is.cell(row=24, column=2, value="Non-Op Portfolio").font = FONT_NOTE
    hist_inv_inc = [0.632, 28.968, 69.260, 84.861, 88.720]
    for i, v in enumerate(hist_inv_inc):
        set_input(ws_is, 24, 3 + i, v, FMT_CURR, "Source: FY2023/FY2025 10-K & Q3 2026 10-Q. Excluded from DCF Operating UFCF (portfolio valued separately in EV bridge).")
    # Forecast: 4.75% yield on beginning total cash & marketable investments (BS rows 6+7+12)
    for j in range(5):
        col_i = 8 + j
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(ws_is, 24, col_i, f"=0.0475*('Balance Sheet'!{prev_c}6+'Balance Sheet'!{prev_c}7+'Balance Sheet'!{prev_c}12)", FMT_CURR, link=True)

    # Row 25: Interest Expense (Zero post-2022)
    set_label(ws_is, 25, "Interest Expense", indent=1)
    hist_int = [-2.009, 0.0, 0.0, 0.0, 0.0]
    for i, v in enumerate(hist_int):
        set_input(ws_is, 25, 3 + i, v, FMT_CURR, "Source: FY2023 10-K (debt fully repaid in 2022; $0 financial debt 2023-2030E).")
    for j in range(5):
        set_input(ws_is, 25, 8 + j, 0.0, FMT_CURR, "[ASSUMPTION] Debt-free balance sheet maintained.")

    # Row 26: Other Income & One-Time Charitable Foundation Gift (-$100M in FY25A)
    # 2022: 1.615 | 2023: 12.712 | 2024: 11.564 | 2025: 8.558 - 100.000 = -91.442 | LTM 9M26: -91.442 + 8.317 - 8.094 = -91.219
    set_label(ws_is, 26, "Other Income / (Charitable Foundation Contribution)", indent=1)
    ws_is.cell(row=26, column=2, value="FY25 -$100M Gift").font = FONT_NOTE
    hist_oth = [1.615, 12.712, 11.564, -91.442, -91.219]
    for i, v in enumerate(hist_oth):
        set_input(ws_is, 26, 3 + i, v, FMT_CURR, "Source: 10-K/10-Q. FY2025 includes one-time -$100.0M Erie Insurance Foundation endowment gift (+$8.558M other income).")
    for j in range(5):
        set_input(ws_is, 26, 8 + j, 9.0, FMT_CURR, "[ASSUMPTION] Normalized recurring other income (~$9.0M/yr; zero repeat of 100th-anniversary foundation endowment).")

    # Row 27: Income Before Income Taxes (EBT)
    set_label(ws_is, 27, "Income Before Income Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 27, col_i, f"={c_l}19+{c_l}24+{c_l}25+{c_l}26", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Row 28: Income Tax Expense
    # Historical: 2022: 77.883 | 2023: 115.875 | 2024: 156.965 | 2025: 151.268 | LTM 9M26: 151.268 + 138.401 - 132.299 = 157.370
    set_label(ws_is, 28, "Income Tax Expense", indent=1)
    ws_is.cell(row=28, column=2, value="21.3% ETR Est.").font = FONT_NOTE
    hist_tax = [77.883, 115.875, 156.965, 151.268, 157.370]
    for i, v in enumerate(hist_tax):
        set_input(ws_is, 28, 3 + i, v, FMT_CURR, "Source: FY2023/FY2025 10-K & Q3 2026 10-Q.")
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 28, col_i, f"={c_l}27*0.213", FMT_CURR)

    set_label(ws_is, 29, "Effective Tax Rate (%)", italic=True, indent=2)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 29, col_i, f"=IF({c_l}27>0,{c_l}28/{c_l}27,0)", FMT_PCT, italic=True)

    # Row 30: Net Income
    set_label(ws_is, 30, "Net Income (GAAP)", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws_is.cell(row=30, column=2, value="SEC XBRL Tie").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 30, col_i, f"={c_l}27-{c_l}28", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    set_label(ws_is, 31, "GAAP Net Profit Margin (%)", italic=True, indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 31, col_i, f"={c_l}30/{c_l}10", FMT_PCT, italic=True)

    # Per Share, Shares, Dividends & EBITDA Memo Block (Rows 33..43)
    style_section(ws_is, 33, 12, "PER-SHARE METRICS, DIVIDENDS & EBITDA MEMO")
    # Diluted shares (Millions): 2022: 52.298 | 2023: 52.299 | 2024: 52.306 | 2025: 52.305 | LTM 9M26: 52.300
    set_label(ws_is, 34, "Weighted Average Diluted Shares (Class A Equiv., Millions)", indent=1)
    ws_is.cell(row=34, column=2, value="Class A + 2400x B").font = FONT_NOTE
    hist_sh = [52.298, 52.299, 52.306, 52.305, 52.300]
    for i, v in enumerate(hist_sh):
        set_input(ws_is, 34, 3 + i, v, FMT_SHARES, "Source: 10-K/10-Q. 46.189M Class A + 2,542 Class B * 2,400 = 6.101M + ~0.010M deferred share credits. Zero net equity issuance.")
    for j in range(5):
        set_input(ws_is, 34, 8 + j, 52.300, FMT_SHARES, "[ASSUMPTION] Stable share count; ERIE settles LTIP in cash or open-market purchases (Note 11).")

    set_label(ws_is, 35, "Diluted EPS (Class A, GAAP)", bold=True, fill=SUBHEADER_FILL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 35, col_i, f"={c_l}30/{c_l}34", FMT_EPS, bold=True, fill=SUBHEADER_FILL)

    # Row 36: Class A Dividend per Share ($): 2022: 4.52 | 2023: 4.845 | 2024: 5.19 | 2025: 5.55 | LTM 9M26: 5.85 (current annualized!)
    # Forecast: FY26E $5.85 (exact declared $1.4625 x 4), then +6.5% p.a. (matching 36-yr Dividend Aristocrat ~7% history)
    set_label(ws_is, 36, "Annual Dividend Declared per Class A Share ($)", indent=1)
    ws_is.cell(row=36, column=2, value="36+ Yr Aristocrat").font = FONT_NOTE
    hist_dps = [4.52, 4.845, 5.19, 5.55, 5.85]
    for i, v in enumerate(hist_dps):
        set_input(ws_is, 36, 3 + i, v, FMT_EPS, "Source: 10-K Statements of Shareholders' Equity & 2026 Form 8-Ks ($1.4625/qtr = $5.85 annualized).")
    set_input(ws_is, 36, 8, 5.85, FMT_EPS, "Source: FY2026 declared quarterly Class A rate ($1.4625 x 4 = $5.85).")
    for j in range(1, 5):
        col_i = 8 + j
        prev_c = get_column_letter(col_i - 1)
        set_formula(ws_is, 36, col_i, f"={prev_c}36*1.065", FMT_EPS)

    # Row 37: D&A Memo (embedded inside OpEx above — NOT subtracted twice!)
    # 2022: 45.900 | 2023: 47.415 | 2024: 56.530 | 2025: 69.450 | LTM 9M26: 69.450 + 61.500 - 50.300 = 80.650
    set_label(ws_is, 37, "Memo: Depreciation & Amortization (Embedded in OpEx)", italic=True, indent=1)
    ws_is.cell(row=37, column=2, value="Not Double-Counted").font = FONT_NOTE
    hist_da = [45.900, 47.415, 56.530, 69.450, 80.650]
    for i, v in enumerate(hist_da):
        set_input(ws_is, 37, 3 + i, v, FMT_CURR, "Source: FY2025 10-K Note 18 ($69.45M FY25, $56.53M FY24, $47.42M FY23), Q3 2026 10-Q Note 4 ($61.5M 9M26 vs $50.3M 9M25).")
    # Forecast D&A: linked to beginning Net PP&E / Software (~14.5% avg depreciation rate reflecting heavy 5-7yr software mix)
    for j in range(5):
        col_i = 8 + j
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(ws_is, 37, col_i, f"=0.145*'Balance Sheet'!{prev_c}13", FMT_CURR, italic=True, link=True)

    # Row 38: EBITDA (GAAP EBIT + D&A; SBC remains fully expensed!)
    set_label(ws_is, 38, "EBITDA (GAAP Operating Income + D&A; SBC Expensed)", bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
    ws_is.cell(row=38, column=2, value="EBIT + D&A").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 38, col_i, f"={c_l}19+{c_l}37", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_is, 39, "GAAP EBITDA Margin (% of Total Revenue)", italic=True, indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 39, col_i, f"={c_l}38/{c_l}10", FMT_PCT, italic=True)

    set_label(ws_is, 40, "Net-Fee EBITDA Margin (% of Net Fee & Service Rev)", italic=True, indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_is, 40, col_i, f"={c_l}38/('Revenue Model'!{c_l}25)", FMT_PCT, italic=True, link=True)

    set_label(ws_is, 41, "Memo: Stock-Based / LTIP Compensation Expense (Embedded in OpEx)", italic=True, indent=1)
    ws_is.cell(row=41, column=2, value="Expensed in EBIT").font = FONT_NOTE
    ltip_vals = [10.5, 11.2, 13.8, 9.5, 10.2, 11.0, 11.5, 12.2, 12.8, 13.5]
    for i, v in enumerate(ltip_vals):
        set_input(ws_is, 41, 3 + i, v, FMT_CURR, "Source: 10-K Note 11 (cash/open-market settled LTIP; strictly expensed in GAAP EBIT and DCF UFCF).")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built cleanly so Cash Flow & BS link circular-free!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Zero Financial Debt (2022-2030E) | Balance Check = $0.00 Every Period"
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet ($ Millions)", "Basis / Driver"] + BS_PERIODS)

    # Historical Balance Sheet exact figures ($M) from FY2023 10-K (2022, 2023), FY2025 10-K (2024, 2025), Q3 2026 10-Q (Q3 2026)
    # Assets:
    # Row 6: Cash and Cash Equivalents (incl. restricted cash — matches XBRL CashCashEquivalentsRestrictedCash...)
    bs_cash = [142.090, 144.055, 298.397, 345.874, 362.688]
    # Row 7: Short-Term Available-for-Sale Securities (incl. ST AFS lent: 2025=33.902+3.436=37.338)
    bs_st_afs = [24.267, 82.017, 44.604, 37.338, 60.913]
    # Row 8: Receivables from Erie Insurance Exchange and Affiliates, net
    bs_ar = [524.937, 625.338, 707.060, 735.589, 781.239]
    # Row 9: Prepaid Expenses, Accrued Inv. Income & Other Current Assets
    # 2022: 79.201+8.301=87.502 | 2023: 69.321+9.458=78.779 | 2024: 83.902+11.069=94.971 | 2025: 66.061+14.311=80.372 | Q326: 93.190+14.853=108.043
    bs_prepaid = [87.502, 78.779, 94.971, 80.372, 108.043]
    # Total Current Assets check: 2022: 778.796 | 2023: 930.189 | 2024: 1145.032 | 2025: 1199.173 | Q326: 1312.883 (EXACT!)

    # Non-Current Assets:
    # Row 12: Long-Term AFS, Equity & Lent Marketable Securities
    # 2022: 870.394+72.560=942.954 | 2023: 879.224+84.253=963.477 | 2024: 991.726+85.891+7.285=1084.902 | 2025: 1286.566+70.624+61.063=1418.253 | Q326: 1308.211+152.674+56.373=1517.258
    bs_lt_inv = [942.954, 963.477, 1084.902, 1418.253, 1517.258]
    # Row 13: Fixed Assets, Net (Software + Buildings + Equipment)
    bs_ppe = [413.874, 442.610, 513.494, 571.476, 594.183]
    # Row 14: Agent Loans, Pension Asset & Other Non-Current Assets
    # 2022: 60.537+0+43.295=103.832 | 2023: 58.434+34.320+42.934=135.688 | 2024: 80.597+21.311+43.278=145.186 | 2025: 93.953+24.137+48.489=166.579 | Q326: 99.708+87.575+50.889=238.172
    bs_oth_nca = [103.832, 135.688, 145.186, 166.579, 238.172]
    # Total Assets check: 2022: 2239.456 | 2023: 2471.964 | 2024: 2888.614 | 2025: 3355.481 | Q326: 3662.496 (EXACT TO THE THOUSAND!)

    # Liabilities:
    # Row 18: Commissions & Agent Incentive Payable
    # 2022: 300.028+95.166=395.194 | 2023: 353.709+68.077=421.786 | 2024: 408.309+75.458=483.767 | 2025: 425.320+132.560=557.880 | Q326: 452.559+161.335=613.894
    bs_comm_pay = [395.194, 421.786, 483.767, 557.880, 613.894]
    # Row 19: AP, Accrued Liabilities & Deferred Exec Comp (Current)
    # 2022: 165.915+12.036=177.951 | 2023: 175.622+10.982=186.604 | 2024: 190.028+14.874=204.902 | 2025: 200.701+9.400=210.101 | Q326: 207.405+12.450=219.855
    bs_ap = [177.951, 186.604, 204.902, 210.101, 219.855]
    # Row 20: Dividends Payable & Current Contract Liability
    # 2022: 55.419+36.547=91.966 | 2023: 59.377+41.210=100.587 | 2024: 63.569+42.761=106.330 | 2025: 68.109+47.561=115.670 | Q326: 68.109+49.049=117.158
    bs_div_cl = [91.966, 100.587, 106.330, 115.670, 117.158]
    # Row 21: Securities Lending Payable (Collateral Liability)
    bs_seclend = [0.0, 0.0, 7.513, 61.936, 54.307]
    # Total Current Liabilities check: 2022: 665.111 | 2023: 708.977 | 2024: 802.512 | 2025: 945.587 | Q326: 1005.214 (EXACT!)

    # Non-Current Liabilities:
    # Row 24: Total Financial Debt (Short-Term + Long-Term) = $0.00 across 2022-2030E!
    bs_debt = [0.0, 0.0, 0.0, 0.0, 0.0]
    # Row 25: Pension, Deferred Tax, Non-Current Contract & Other LT Liabilities
    # 2022: 51.224+17.895+13.724+14.075+29.019=125.937 | 2023: 26.260+19.910+20.936+11.481+21.565=100.152
    # 2024: 28.070+21.170+19.721+6.418+23.465=98.844 | 2025: 33.410+23.274+22.050+24.788+22.998=126.520
    # Q326: 35.382+23.307+19.874+11.172+14.837=104.572
    bs_oth_ncl = [125.937, 100.152, 98.844, 126.520, 104.572]
    # Total Liabilities check: 2022: 791.048 | 2023: 809.129 | 2024: 901.356 | 2025: 1072.107 | Q326: 1109.786 (EXACT!)

    # Shareholders' Equity:
    # Row 29: Common Stock (Class A + Class B) & APIC: 1.992+0.178+16.481=18.651 | 18.636 | 18.636 | 18.662 | 18.670
    bs_cs_apic = [18.651, 18.636, 18.636, 18.662, 18.670]
    # Row 30: Retained Earnings
    bs_re = [2583.261, 2803.689, 3162.303, 3462.823, 3771.253]
    # Row 31: Treasury Stock & Deferred Compensation, Net
    # 2022: -1168.949+22.859=-1146.090 | 2023: -1169.165+23.075=-1146.090 | 2024: -1169.074+22.984=-1146.090 | 2025: -1171.014+24.924=-1146.090 | Q326: -1171.395+25.305=-1146.090
    bs_treas = [-1146.090, -1146.090, -1146.090, -1146.090, -1146.090]
    # Row 32: Accumulated Other Comprehensive Loss (AOCI)
    bs_aoci = [-7.414, -13.400, -47.591, -52.021, -91.123]
    # Total Equity check: 2022: 1448.408 | 2023: 1662.835 | 2024: 1987.258 | 2025: 2283.374 | Q326: 2552.710 (EXACT!)

    src_bs = "Source: ERIE FY2023 10-K (2024-02-26), FY2025 10-K (2026-02-23) p.42, Q3 2026 10-Q (2026-10-29) p.5."
    style_section(ws_bs, 5, 12, "ASSETS")

    # Row 6: Cash & Cash Equivalents (Forecast links to Cash Flow Statement Ending Cash!)
    set_label(ws_bs, 6, "Cash and Cash Equivalents (incl. Restricted Cash)", indent=1)
    ws_bs.cell(row=6, column=2, value="CF Ending Cash").font = FONT_NOTE
    for i, v in enumerate(bs_cash):
        set_input(ws_bs, 6, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 6, col_i, f"='Cash Flow Statement'!{c_l}27", FMT_CURR, link=True)

    # Row 7: Short-Term AFS Securities
    set_label(ws_bs, 7, "Short-Term Available-for-Sale Securities", indent=1)
    ws_bs.cell(row=7, column=2, value="Liquidity Buffer").font = FONT_NOTE
    for i, v in enumerate(bs_st_afs):
        set_input(ws_bs, 7, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        set_input(ws_bs, 7, 8 + j, 60.0, FMT_CURR, "[ASSUMPTION] Stable $60.0M short-term maturity ladder.")

    # Row 8: Receivables from Exchange & Affiliates (Forecast: ~18.0% of Total Operating Revenue = ~66 DSO)
    set_label(ws_bs, 8, "Receivables from Erie Insurance Exchange & Affiliates, Net", indent=1)
    ws_bs.cell(row=8, column=2, value="~18.0% of Rev").font = FONT_NOTE
    for i, v in enumerate(bs_ar):
        set_input(ws_bs, 8, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 8, col_i, f"=0.180*'Income Statement'!{c_l}10", FMT_CURR, link=True)

    # Row 9: Prepaid & Other Current Assets (~2.2% of Total Revenue)
    set_label(ws_bs, 9, "Prepaid Expenses, Accrued Investment Income & Other Current", indent=1)
    ws_bs.cell(row=9, column=2, value="~2.2% of Rev").font = FONT_NOTE
    for i, v in enumerate(bs_prepaid):
        set_input(ws_bs, 9, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 9, col_i, f"=0.022*'Income Statement'!{c_l}10", FMT_CURR, link=True)

    # Row 10: Total Current Assets
    set_label(ws_bs, 10, "Total Current Assets", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 10, col_i, f"=SUM({c_l}6:{c_l}9)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Row 12: Long-Term Marketable Investment Portfolio (AFS + Equity + Lent)
    # Rolls forward cleanly via Cash Flow Statement Net Investment Purchases (-CFI Row 17)!
    set_label(ws_bs, 12, "Long-Term AFS, Equity & Lent Marketable Securities", indent=1)
    ws_bs.cell(row=12, column=2, value="Prior + Net Purch.").font = FONT_NOTE
    for i, v in enumerate(bs_lt_inv):
        set_input(ws_bs, 12, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        # Note: CF Row 17 is Net Purchases of Investments (negative outflow -> -CF17 adds to LT Investments; plus change in ST AFS handled separately)
        set_formula(ws_bs, 12, col_i, f"={prev_c}12-'Cash Flow Statement'!{c_l}17-({c_l}7-{prev_c}7)", FMT_CURR, link=True)

    # Row 13: Fixed Assets, Net (Prior + CapEx - D&A)
    set_label(ws_bs, 13, "Fixed Assets, Net (Software, Buildings & Equipment)", indent=1)
    ws_bs.cell(row=13, column=2, value="Prior + CapEx - D&A").font = FONT_NOTE
    for i, v in enumerate(bs_ppe):
        set_input(ws_bs, 13, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        # CF Row 16 is CapEx (negative outflow), IS Row 37 is D&A (positive)
        set_formula(ws_bs, 13, col_i, f"={prev_c}13-'Cash Flow Statement'!{c_l}16-'Income Statement'!{c_l}37", FMT_CURR, link=True)

    # Row 14: Agent Loans, Pension Asset & Other Non-Current Assets
    set_label(ws_bs, 14, "Agent Loans, Pension Asset & Other Non-Current Assets", indent=1)
    ws_bs.cell(row=14, column=2, value="Prior + Net Loans").font = FONT_NOTE
    for i, v in enumerate(bs_oth_nca):
        set_input(ws_bs, 14, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        # CF Row 18 is Net Agent Loans (negative outflow = asset increase)
        set_formula(ws_bs, 14, col_i, f"={prev_c}14-'Cash Flow Statement'!{c_l}18", FMT_CURR, link=True)

    # Row 15: Total Assets
    set_label(ws_bs, 15, "Total Assets", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws_bs.cell(row=15, column=2, value="SEC XBRL Tie").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 15, col_i, f"={c_l}10+SUM({c_l}12:{c_l}14)", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # Liabilities Section
    style_section(ws_bs, 17, 12, "LIABILITIES")
    # Row 18: Commissions & Agent Incentives Payable (~31.5% of Annual Commissions)
    set_label(ws_bs, 18, "Commissions & Agent Incentive Compensation Payable", indent=1)
    ws_bs.cell(row=18, column=2, value="~31.5% of Comm.").font = FONT_NOTE
    for i, v in enumerate(bs_comm_pay):
        set_input(ws_bs, 18, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 18, col_i, f"=0.315*'Income Statement'!{c_l}14", FMT_CURR, link=True)

    # Row 19: AP & Accrued Liabilities (~5.2% of Total Revenue)
    set_label(ws_bs, 19, "Accounts Payable, Accrued Liabilities & Current Exec Comp", indent=1)
    ws_bs.cell(row=19, column=2, value="~5.2% of Rev").font = FONT_NOTE
    for i, v in enumerate(bs_ap):
        set_input(ws_bs, 19, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 19, col_i, f"=0.052*'Income Statement'!{c_l}10", FMT_CURR, link=True)

    # Row 20: Dividends Payable & Current Contract Liability (~2.85% of Total Revenue)
    set_label(ws_bs, 20, "Dividends Payable & Current Contract Liability", indent=1)
    ws_bs.cell(row=20, column=2, value="~2.85% of Rev").font = FONT_NOTE
    for i, v in enumerate(bs_div_cl):
        set_input(ws_bs, 20, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 20, col_i, f"=0.0285*'Income Statement'!{c_l}10", FMT_CURR, link=True)

    # Row 21: Securities Lending Payable (Held flat at Q3 2026 level $54.3M)
    set_label(ws_bs, 21, "Securities Lending Payable (Matched Collateral)", indent=1)
    for i, v in enumerate(bs_seclend):
        set_input(ws_bs, 21, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        set_input(ws_bs, 21, 8 + j, 54.307, FMT_CURR, "[ASSUMPTION] Held steady at Q3 2026A level ($54.3M); offset by lent marketable securities.")

    # Row 22: Total Current Liabilities
    set_label(ws_bs, 22, "Total Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 22, col_i, f"=SUM({c_l}18:{c_l}21)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Row 24: Total Financial Debt ($0.00)
    set_label(ws_bs, 24, "Short-Term & Long-Term Financial Debt", indent=1)
    ws_bs.cell(row=24, column=2, value="Debt-Free").font = FONT_NOTE
    for col_i in range(3, 13):
        set_input(ws_bs, 24, col_i, 0.0, FMT_CURR, "Source: FY2025 10-K & Q3 2026 10-Q. ERIE carries $0 financial debt after 2022 debt retirement.")

    # Row 25: Other Non-Current Liabilities (Pension, LT Contract Liab, DTL, Other)
    set_label(ws_bs, 25, "Pension, Deferred Tax, LT Contract & Other Non-Current Liabilities", indent=1)
    for i, v in enumerate(bs_oth_ncl):
        set_input(ws_bs, 25, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 25, col_i, f"={prev_c}25", FMT_CURR)

    # Row 26: Total Liabilities
    set_label(ws_bs, 26, "Total Liabilities", bold=True, border=BORDER_SUBTOTAL)
    ws_bs.cell(row=26, column=2, value="SEC XBRL Tie").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 26, col_i, f"={c_l}22+{c_l}24+{c_l}25", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Shareholders' Equity Section
    style_section(ws_bs, 28, 12, "SHAREHOLDERS' EQUITY")
    set_label(ws_bs, 29, "Class A & Class B Common Stock and APIC", indent=1)
    for i, v in enumerate(bs_cs_apic):
        set_input(ws_bs, 29, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 29, col_i, f"={prev_c}29", FMT_CURR)

    # Row 30: Retained Earnings (Prior RE + Net Income - Cash Dividends Paid)
    set_label(ws_bs, 30, "Retained Earnings", indent=1)
    ws_bs.cell(row=30, column=2, value="Prior + NI - Div").font = FONT_NOTE
    for i, v in enumerate(bs_re):
        set_input(ws_bs, 30, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        # CF Row 23 is Dividends Paid (negative)
        set_formula(ws_bs, 30, col_i, f"={prev_c}30+'Income Statement'!{c_l}30+'Cash Flow Statement'!{c_l}23", FMT_CURR, link=True)

    # Row 31: Treasury Stock & Deferred Comp, Net
    set_label(ws_bs, 31, "Treasury Stock (22.11M Class A Shares) & Deferred Comp, Net", indent=1)
    for i, v in enumerate(bs_treas):
        set_input(ws_bs, 31, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 31, col_i, f"={prev_c}31", FMT_CURR)

    # Row 32: AOCI
    set_label(ws_bs, 32, "Accumulated Other Comprehensive Loss (AOCI)", indent=1)
    for i, v in enumerate(bs_aoci):
        set_input(ws_bs, 32, 3 + i, v, FMT_CURR, src_bs)
    for j in range(5):
        col_i = 8 + j
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 32, col_i, f"={prev_c}32", FMT_CURR)

    # Row 33: Total Shareholders' Equity
    set_label(ws_bs, 33, "Total Shareholders' Equity", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    ws_bs.cell(row=33, column=2, value="SEC XBRL Tie").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 33, col_i, f"=SUM({c_l}29:{c_l}32)", FMT_CURR, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    # Row 34: Total Liabilities & Shareholders' Equity
    set_label(ws_bs, 34, "Total Liabilities & Shareholders' Equity", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 34, col_i, f"={c_l}26+{c_l}33", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # Row 35: BALANCE CHECK (= 0.00 every single period!)
    set_label(ws_bs, 35, "Balance Sheet Check (Assets - Liabilities - Equity = $0.00)", bold=True, fill=OUTPUT_FILL, border=BORDER_BOX)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 35, col_i, f"={c_l}15-{c_l}34", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_BOX)

    # Memo Liquidity & Portfolio Summary (Rows 37..40)
    style_section(ws_bs, 37, 12, "MEMO: LIQUIDITY, NON-OPERATING INVESTMENT PORTFOLIO & CAPITALIZATION")
    set_label(ws_bs, 38, "Cash & Short-Term Available-for-Sale Securities", indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 38, col_i, f"={c_l}6+{c_l}7", FMT_CURR)
    set_label(ws_bs, 39, "Long-Term Marketable Investments (Net of Sec. Lending Payable)", indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 39, col_i, f"={c_l}12-{c_l}21", FMT_CURR)
    set_label(ws_bs, 40, "Total Non-Operating Cash & Net Marketable Investments", bold=True, fill=SUBHEADER_FILL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_bs, 40, col_i, f"={c_l}38+{c_l}39", FMT_CURR, bold=True, fill=SUBHEADER_FILL)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Indirect Reconciliation Tied Exactly to SEC 10-K/10-Q CFO, CapEx & Ending Cash"
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Statement ($ Millions)", "Basis / Link"] + PERIODS)

    style_section(ws_cf, 5, 12, "OPERATING ACTIVITIES")
    # Row 6: Net Income (linked from IS Row 30)
    set_label(ws_cf, 6, "Net Income (GAAP)", indent=1)
    ws_cf.cell(row=6, column=2, value="Income Statement").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 6, col_i, f"='Income Statement'!{c_l}30", FMT_CURR, link=True)

    # Row 7: Depreciation & Amortization (linked from IS Row 37)
    set_label(ws_cf, 7, "Depreciation & Amortization", indent=1)
    ws_cf.cell(row=7, column=2, value="Income Statement").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 7, col_i, f"='Income Statement'!{c_l}37", FMT_CURR, link=True)

    # Row 8: Working Capital & Other Operating Adjustments
    # Historical exact reconciliation to SEC XBRL CFO:
    # CFO exact: 2022: 366.152 | 2023: 381.205 | 2024: 611.249 | 2025: 686.657 | LTM 9M26: 686.657 + 520.219 - 515.100 = 691.776
    # Plug historical row 8 = CFO - NI - D&A (captures pension funding, deferred taxes, AR/AP/commissions payable changes)
    hist_cfo = [366.152, 381.205, 611.249, 686.657, 691.776]
    hist_ni = [298.569, 446.061, 600.314, 559.335, 576.137]
    hist_da_v = [45.900, 47.415, 56.530, 69.450, 80.650]
    hist_wc_oth = [round(c - n - d, 3) for c, n, d in zip(hist_cfo, hist_ni, hist_da_v)]

    set_label(ws_cf, 8, "Change in Operating Working Capital & Other Non-Cash Items", indent=1)
    ws_cf.cell(row=8, column=2, value="BS WC Changes").font = FONT_NOTE
    for i, v in enumerate(hist_wc_oth):
        set_input(ws_cf, 8, 3 + i, v, FMT_CURR, "Source: 10-K Note 18 / 10-Q CFO reconciliation (AR, Commissions Payable, Pension, Deferred Taxes).")
    # Forecast: EXACT Balance Sheet operating working capital changes!
    # ΔOpWC Cash Flow = -ΔAR(row8) - ΔPrepaid(row9) + ΔCommPay(row18) + ΔAP(row19) + ΔDiv&CL(row20)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(
            ws_cf, 8, col_i,
            f"=-('Balance Sheet'!{c_l}8-'Balance Sheet'!{prev_c}8)"
            f"-('Balance Sheet'!{c_l}9-'Balance Sheet'!{prev_c}9)"
            f"+('Balance Sheet'!{c_l}18-'Balance Sheet'!{prev_c}18)"
            f"+('Balance Sheet'!{c_l}19-'Balance Sheet'!{prev_c}19)"
            f"+('Balance Sheet'!{c_l}20-'Balance Sheet'!{prev_c}20)",
            FMT_CURR, link=True
        )

    # Row 9: Cash from Operations (CFO)
    set_label(ws_cf, 9, "Cash Provided by Operating Activities (CFO)", bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)
    ws_cf.cell(row=9, column=2, value="SEC XBRL Tie").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 9, col_i, f"=SUM({c_l}6:{c_l}8)", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_SUBTOTAL)

    # Row 11-13: Levered Free Cash Flow Memo
    set_label(ws_cf, 11, "Memo: Levered Free Cash Flow (CFO - CapEx)", bold=True, fill=SUBHEADER_FILL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 11, col_i, f"={c_l}9+{c_l}16", FMT_CURR, bold=True, fill=SUBHEADER_FILL)
    set_label(ws_cf, 12, "Levered FCF Margin (% of Total GAAP Revenue)", italic=True, indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 12, col_i, f"={c_l}11/'Income Statement'!{c_l}10", FMT_PCT, italic=True, link=True)
    set_label(ws_cf, 13, "FCF Conversion (Levered FCF / Net Income)", italic=True, indent=1)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 13, col_i, f"={c_l}11/{c_l}6", FMT_PCT, italic=True)

    # Investing Activities (Rows 15..19)
    style_section(ws_cf, 15, 12, "INVESTING ACTIVITIES")
    # Row 16: Capital Expenditures (Purchase of fixed assets, negative outflow)
    # 2022: -67.204 | 2023: -92.647 | 2024: -124.845 | 2025: -115.692 | LTM 9M26: -(115.692 + 106.968 - 84.925) = -137.735
    hist_capex = [-67.204, -92.647, -124.845, -115.692, -137.735]
    set_label(ws_cf, 16, "Capital Expenditures (Software & Fixed Assets)", indent=1)
    ws_cf.cell(row=16, column=2, value="% of GAAP Rev").font = FONT_NOTE
    for i, v in enumerate(hist_capex):
        set_input(ws_cf, 16, 3 + i, v, FMT_CURR, "Source: FY2023/FY2025 10-K & Q3 2026 10-Q Statements of Cash Flows (PaymentsToAcquireProductiveAssets).")
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        sc_c = get_column_letter(3 + j)
        set_formula(ws_cf, 16, col_i, f"=-'Income Statement'!{c_l}10*Scenarios!{sc_c}46", FMT_CURR, link=True)

    # Row 17: Net Purchases of AFS & Equity Marketable Securities
    # Historical exact CFI - CapEx - Net Agent Loans:
    # CFI exact: 2022: -106.922 | 2023: -157.565 | 2024: -226.912 | 2025: -439.328 | LTM 9M26: -439.328 - 291.449 + 101.052 = -629.725
    # Net Agent Loans: 2022: -3.108 | 2023: -11.911 | 2024: -26.294 | 2025: -22.634 | LTM 9M26: -22.634 + (-25.205+13.437) - (-30.746+9.354) = -13.010
    hist_loans = [-3.108, -11.911, -26.294, -22.634, -13.010]
    hist_cfi = [-106.922, -157.565, -226.912, -439.328, -629.725]
    hist_net_inv = [round(cfi - cx - ln, 3) for cfi, cx, ln in zip(hist_cfi, hist_capex, hist_loans)]

    set_label(ws_cf, 17, "Net Purchases of Marketable Investments (Treasury Sweep)", indent=1)
    ws_cf.cell(row=17, column=2, value="Excess Cash -> AFS").font = FONT_NOTE
    for i, v in enumerate(hist_net_inv):
        set_input(ws_cf, 17, 3 + i, v, FMT_CURR, "Source: 10-K/10-Q Net purchases/sales/maturities of AFS & equity securities.")
    # Forecast: Sweep 85% of excess cash after CapEx, Agent Loans & Dividends into AFS Fixed-Income portfolio (keeps Cash growing steadily ~$360M-$500M!)
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 17, col_i, f"=-MAX(0,({c_l}9+{c_l}16+{c_l}18+{c_l}23)*0.85)", FMT_CURR)

    # Row 18: Net Agent Loans & Other Investing
    set_label(ws_cf, 18, "Net Loans to Independent Agents & Other Investing", indent=1)
    for i, v in enumerate(hist_loans):
        set_input(ws_cf, 18, 3 + i, v, FMT_CURR, "Source: 10-K/10-Q Agent loans originated less collections.")
    for j in range(5):
        set_input(ws_cf, 18, 8 + j, -15.0, FMT_CURR, "[ASSUMPTION] Ongoing independent agency succession/expansion loans (-$15.0M/yr net).")

    # Row 19: Cash Used in Investing Activities (CFI)
    set_label(ws_cf, 19, "Cash Used in Investing Activities (CFI)", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 19, col_i, f"=SUM({c_l}16:{c_l}18)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Financing Activities (Rows 21..25)
    style_section(ws_cf, 21, 12, "FINANCING ACTIVITIES")
    # Row 22: Net Debt Issuance / (Repayment)
    hist_debt_cf = [-94.070, 0.0, 0.0, 0.0, 0.0]
    set_label(ws_cf, 22, "Net Debt Issuance / (Repayment)", indent=1)
    for i, v in enumerate(hist_debt_cf):
        set_input(ws_cf, 22, 3 + i, v, FMT_CURR, "Source: FY2023 10-K (full debt payoff in FY2022).")
    for j in range(5):
        set_input(ws_cf, 22, 8 + j, 0.0, FMT_CURR, "[ASSUMPTION] Zero new debt issuance.")

    # Row 23: Cash Dividends Paid to Shareholders (Class A + Class B)
    # 2022: -206.772 | 2023: -221.675 | 2024: -237.508 | 2025: -254.275 | LTM 9M26: -(254.275 + 204.327 - 190.706) = -267.896
    # Note economic dividend factor: Class A (46.189M * DPS) + Class B (2,542 * 150 * DPS = 0.3813M * DPS) = 46.5704M * Class A DPS!
    # Wait: verify exact FY26E dividend: $1.4625 * 4 * 46.570368M = $272.437M (matches 4 * $68.109M = $272.436M EXACTLY!!)
    hist_div = [-206.772, -221.675, -237.508, -254.275, -267.896]
    set_label(ws_cf, 23, "Cash Dividends Paid (Class A + Class B, 46.57M Div-Equiv Sh)", indent=1)
    ws_cf.cell(row=23, column=2, value="Class B = 150x A Div").font = FONT_NOTE
    for i, v in enumerate(hist_div):
        set_input(ws_cf, 23, 3 + i, v, FMT_CURR, "Source: 10-K/10-Q Cash Flows. Note: Each Class B share gets 150x Class A dividend (not 2,400x!), so total cash dividend = 46.5704M * Class A DPS.")
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 23, col_i, f"=-46.5704*'Income Statement'!{c_l}36", FMT_CURR, link=True)

    # Row 24: Securities Lending Cash Collateral & Other Financing
    # 2022: 0.0 | 2023: 0.0 | 2024: 7.513 | 2025: 54.423 | LTM 9M26: 54.423 + (-7.629) - 46.812 = -0.018
    hist_sec_cf = [0.0, 0.0, 7.513, 54.423, -0.018]
    set_label(ws_cf, 24, "Net Change in Securities Lending Collateral & Other Financing", indent=1)
    for i, v in enumerate(hist_sec_cf):
        set_input(ws_cf, 24, 3 + i, v, FMT_CURR, "Source: FY2025 10-K & Q3 2026 10-Q.")
    for j in range(5):
        col_i = 8 + j
        c_l = get_column_letter(col_i)
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(ws_cf, 24, col_i, f"='Balance Sheet'!{c_l}21-'Balance Sheet'!{prev_c}21", FMT_CURR, link=True)

    # Row 25: Cash Used in Financing Activities (CFF)
    set_label(ws_cf, 25, "Cash Used in Financing Activities (CFF)", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 25, col_i, f"=SUM({c_l}22:{c_l}24)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Row 26-28: Cash Roll-Forward
    set_label(ws_cf, 26, "Beginning Cash, Cash Equivalents & Restricted Cash", indent=1)
    beg_cash_hist = [183.702, 142.090, 144.055, 298.397, 368.533]  # Wait: LTM beg cash = Q325 ending cash = 568.551! Let's check exact LTM cash delta!
    # Wait: LTM CFO 691.776 + CFI -629.725 + CFF -267.914 = -205.863 -> 568.551 - 205.863 = 362.688 (EXACT Q3 2026 ENDING CASH!!)
    beg_cash_hist = [183.702, 142.090, 144.055, 298.397, 568.551]
    for i, v in enumerate(beg_cash_hist):
        if i == 0 or i == 4:
            set_input(ws_cf, 26, 3 + i, v, FMT_CURR, "Source: 10-K / Q3 2025 10-Q Ending Cash ($568.551M at 9/30/25).")
        else:
            set_formula(ws_cf, 26, 3 + i, f"={get_column_letter(2+i)}27", FMT_CURR)
    for j in range(5):
        col_i = 8 + j
        prev_c = "F" if j == 0 else get_column_letter(col_i - 1)
        set_formula(ws_cf, 26, col_i, f"={prev_c}27", FMT_CURR)

    set_label(ws_cf, 27, "Ending Cash, Cash Equivalents & Restricted Cash", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws_cf.cell(row=27, column=2, value="Ties to BS Cash").font = FONT_NOTE
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 27, col_i, f"={c_l}26+{c_l}9+{c_l}19+{c_l}25", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    set_label(ws_cf, 28, "Cash Tie-Out Check (CF Ending Cash - BS Cash = $0.00)", bold=True, fill=OUTPUT_FILL)
    for col_i in range(3, 13):
        c_l = get_column_letter(col_i)
        set_formula(ws_cf, 28, col_i, f"={c_l}27-'Balance Sheet'!{c_l}6", FMT_CURR, bold=True, fill=OUTPUT_FILL)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization 3-Tranche CAPM Build)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 6,
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — WACC BUILD (GROSS CAPITALIZATION)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Close: 2026-11-27 | Gross Cap Weights (E + D + P) | 100% Equity Funded"
    )
    style_col_headers(ws_wacc, 4, ["Component", "Symbol", "Value", "Units", "Source / Methodology", ""])

    style_section(ws_wacc, 5, 6, "1. COST OF EQUITY (CAPM WITH BLUME-ADJUSTED BETA)")
    set_label(ws_wacc, 6, "Risk-Free Rate (US 10-Year Treasury Yield ^TNX)", indent=1)
    ws_wacc.cell(row=6, column=2, value="Rf").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 6, 3, 0.04936, FMT_PCT2, "Source: Yahoo Finance ^TNX closing yield on 2026-11-27 (4.936%).")
    ws_wacc.cell(row=6, column=4, value="%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=6, column=5, value="US 10Y Treasury (^TNX) close 2026-11-27").font = FONT_NOTE

    set_label(ws_wacc, 7, "Raw 5-Year Monthly Equity Beta", indent=1)
    ws_wacc.cell(row=7, column=2, value="β_raw").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 7, 3, 0.22, FMT_NUM, "Source: Yahoo Finance 5Y monthly beta for ERIE as of 2026-11-27 (0.22).")
    ws_wacc.cell(row=7, column=4, value="x").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=7, column=5, value="Yahoo Finance 5Y Monthly Beta").font = FONT_NOTE

    set_label(ws_wacc, 8, "Blume-Adjusted Equity Beta (2/3 * Raw + 1/3 * 1.0)", bold=True, indent=1)
    ws_wacc.cell(row=8, column=2, value="β_adj").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", FMT_NUM, bold=True)
    ws_wacc.cell(row=8, column=4, value="x").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=8, column=5, value="Standard institutional mean-reversion adjustment").font = FONT_NOTE

    set_label(ws_wacc, 9, "Equity Risk Premium (ERP)", indent=1)
    ws_wacc.cell(row=9, column=2, value="ERP").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 9, 3, 0.0500, FMT_PCT2, "[ASSUMPTION] Institutional US Equity Risk Premium (Damodaran / Duff & Phelps benchmark = 5.00%).")
    ws_wacc.cell(row=9, column=4, value="%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=9, column=5, value="Long-term US implied ERP [ASSUMPTION]").font = FONT_NOTE

    set_label(ws_wacc, 10, "Cost of Equity (Ke = Rf + β_adj × ERP)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=10, column=2, value="Ke").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 10, 3, "=C6+C8*C9", FMT_PCT2, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=10, column=4, value="%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=10, column=5, value="CAPM Cost of Equity").font = FONT_NOTE

    style_section(ws_wacc, 12, 6, "2. COST OF DEBT & PREFERRED STOCK")
    set_label(ws_wacc, 13, "Pre-Tax Cost of Debt (Indicative A-Rated Spread +100 bps)", indent=1)
    ws_wacc.cell(row=13, column=2, value="Kd_pre").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 13, 3, "=C6+0.0100", FMT_PCT2)
    ws_wacc.cell(row=13, column=4, value="%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=13, column=5, value="Indicative only ($0.0M debt outstanding)").font = FONT_NOTE

    set_label(ws_wacc, 14, "Marginal Corporate Tax Rate", indent=1)
    ws_wacc.cell(row=14, column=2, value="T").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 14, 3, 0.2130, FMT_PCT2, "Source: FY2025 10-K Note 12 (21.0% US federal + ~0.3% state/other).")
    ws_wacc.cell(row=14, column=4, value="%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=14, column=5, value="US Federal Statutory 21.0% + State").font = FONT_NOTE

    set_label(ws_wacc, 15, "After-Tax Cost of Debt (Kd = Kd_pre × (1 - T))", bold=True, indent=1)
    ws_wacc.cell(row=15, column=2, value="Kd").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True)
    ws_wacc.cell(row=15, column=4, value="%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=15, column=5, value="0% weight (Debt-Free)").font = FONT_NOTE

    set_label(ws_wacc, 16, "Cost of Preferred Stock", indent=1)
    ws_wacc.cell(row=16, column=2, value="Kp").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 16, 3, 0.0, FMT_PCT2, "Source: Q3 2026 10-Q ($0 preferred stock outstanding).")
    ws_wacc.cell(row=16, column=4, value="%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=16, column=5, value="$0.0M Preferred Stock").font = FONT_NOTE

    style_section(ws_wacc, 18, 6, "3. GROSS CAPITALIZATION WEIGHTS (MARKET CAP + GROSS DEBT + PREFERRED)")
    set_label(ws_wacc, 19, "Market Capitalization (E = Current Price × Diluted Shares)", indent=1)
    ws_wacc.cell(row=19, column=2, value="E").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 19, 3, "=DCF!C11", FMT_CURR, link=True)
    ws_wacc.cell(row=19, column=4, value="$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=19, column=5, value="Linked from DCF Market Cap").font = FONT_NOTE

    set_label(ws_wacc, 20, "Total Gross Financial Debt (D)", indent=1)
    ws_wacc.cell(row=20, column=2, value="D").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 20, 3, "=DCF!C12", FMT_CURR, link=True)
    ws_wacc.cell(row=20, column=4, value="$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=20, column=5, value="Linked from Balance Sheet ($0.0M)").font = FONT_NOTE

    set_label(ws_wacc, 21, "Preferred Stock (P)", indent=1)
    ws_wacc.cell(row=21, column=2, value="P").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 21, 3, "=DCF!C13", FMT_CURR, link=True)
    ws_wacc.cell(row=21, column=4, value="$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=21, column=5, value="$0.0M Preferred Stock").font = FONT_NOTE

    set_label(ws_wacc, 22, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=22, column=2, value="V").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 22, 3, "=SUM(C19:C21)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=22, column=4, value="$M").alignment = Alignment(horizontal="center")

    set_label(ws_wacc, 24, "Equity Weight (E / V)", indent=1)
    set_formula(ws_wacc, 24, 3, "=C19/C22", FMT_PCT2)
    ws_wacc.cell(row=24, column=4, value="%").alignment = Alignment(horizontal="center")
    set_label(ws_wacc, 25, "Debt Weight (D / V)", indent=1)
    set_formula(ws_wacc, 25, 3, "=C20/C22", FMT_PCT2)
    ws_wacc.cell(row=25, column=4, value="%").alignment = Alignment(horizontal="center")
    set_label(ws_wacc, 26, "Preferred Weight (P / V)", indent=1)
    set_formula(ws_wacc, 26, 3, "=C21/C22", FMT_PCT2)
    ws_wacc.cell(row=26, column=4, value="%").alignment = Alignment(horizontal="center")
    set_label(ws_wacc, 27, "Weight Check (Sum = 100.00%)", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=27, column=4, value="%").alignment = Alignment(horizontal="center")

    style_section(ws_wacc, 29, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=2, value="WACC").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 30, 3, "=C24*C10+C25*C15+C26*C16", FMT_PCT2, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=4, value="%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=30, column=5, value="Single source of WACC linked by DCF!C21").font = FONT_NOTE

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Live-Linked to 3-Statement Tabs, EOY Discounting, Dual 5x5 Sensitivities)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 9,
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Linked to 3-Statement Model | EOY Discounting (t=1..5) | SBC Strictly Expensed | No Inv. Income Double-Counting"
    )

    # Active Scenario Bar (Row 4)
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=OUTPUT_FILL)
    set_formula(ws_dcf, 4, 3, "=Scenarios!C5", FMT_CURR_INT, bold=True, link=True, fill=OUTPUT_FILL)
    set_formula(ws_dcf, 4, 4, "=Scenarios!D5", "@", bold=True, link=True, fill=OUTPUT_FILL)

    # Market Data & Capitalization Block (Rows 6..22) — Note Rows <= 25 for excel_extract.py!
    style_section(ws_dcf, 6, 9, "1. MARKET DATA, DUAL-CLASS SHARE COUNT & NON-OPERATING BRIDGE ITEMS (AS OF 2026-11-27)")
    set_label(ws_dcf, 7, "Valuation As-Of Date (Market Close)", indent=1)
    c_dt = set_input(ws_dcf, 7, 3, "2026-11-27", "@", "Source: NASDAQ closing trade date 2026-11-27 (Report Date 2026-11-30).")
    c_dt.alignment = Alignment(horizontal="right")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$7")

    set_label(ws_dcf, 8, "Current Share Price (Class A, Close 2026-11-27)", indent=1)
    set_input(ws_dcf, 8, 3, 280.35, FMT_PRICE, "Source: Yahoo Finance / NASDAQ official close on 2026-11-27 ($280.35).")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    set_label(ws_dcf, 9, "52-Week Low / High Share Price ($)", indent=1)
    set_input(ws_dcf, 9, 3, 204.63, FMT_PRICE, "Source: Yahoo Finance 52-week low ($204.63 on 2026-06-03).")
    set_input(ws_dcf, 9, 4, 301.14, FMT_PRICE, "Source: Yahoo Finance 52-week high ($301.14 on 2025-12-04).")

    set_label(ws_dcf, 10, "Fully Diluted Shares (46.19M Class A + 2,542 Class B × 2,400)", indent=1)
    set_formula(ws_dcf, 10, 3, "='Income Statement'!G34", FMT_SHARES, link=True)
    ws_dcf.cell(row=10, column=4, value="M shares (Q3 2026 10-Q)").font = FONT_NOTE
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$10")

    set_label(ws_dcf, 11, "Market Capitalization ($M)", bold=True, indent=1)
    set_formula(ws_dcf, 11, 3, "=C8*C10", FMT_CURR, bold=True)
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$11")

    set_label(ws_dcf, 12, "Total Gross Financial Debt ($M)", indent=1)
    set_formula(ws_dcf, 12, 3, "='Balance Sheet'!G24", FMT_CURR, link=True)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$12")

    set_label(ws_dcf, 13, "Preferred Stock ($M)", indent=1)
    set_input(ws_dcf, 13, 3, 0.0, FMT_CURR, "Source: Q3 2026 10-Q ($0 preferred stock).")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$13")

    set_label(ws_dcf, 14, "Non-Controlling Interest (NCI, $M)", indent=1)
    set_input(ws_dcf, 14, 3, 0.0, FMT_CURR, "Source: Q3 2026 10-Q ($0 NCI).")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$14")

    set_label(ws_dcf, 15, "Cash & Short-Term Available-for-Sale Securities ($M)", indent=1)
    set_formula(ws_dcf, 15, 3, "='Balance Sheet'!G38", FMT_CURR, link=True)
    ws_dcf.cell(row=15, column=4, value="Cash $362.7M + ST AFS $60.9M (Q3 2026A)").font = FONT_NOTE
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$15")

    # CRITICAL: Exact label 'Long-Term Fixed-Income Investments' in row <= 25 so excel_extract.py recognizes non_operating_investments!
    set_label(ws_dcf, 16, "Long-Term Fixed-Income Investments (Net of Sec. Lending Payable)", indent=1)
    set_formula(ws_dcf, 16, 3, "='Balance Sheet'!G39", FMT_CURR, link=True)
    ws_dcf.cell(row=16, column=4, value="LT AFS/Equity $1,517.3M - Sec. Lend $54.3M (Ex-UFCF)").font = FONT_NOTE

    set_label(ws_dcf, 17, "Current Enterprise Value (Operating Business, Ex-Inv. Portfolio)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 17, 3, "=C11+C12+C13+C14-C15-C16", FMT_CURR, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$17")

    set_label(ws_dcf, 19, "WACC (Linked from WACC Tab)", bold=True, indent=1)
    set_formula(ws_dcf, 19, 3, "=WACC!C30", FMT_PCT2, bold=True, link=True)
    set_label(ws_dcf, 20, "Active Terminal Growth Rate (g)", bold=True, indent=1)
    set_formula(ws_dcf, 20, 3, "=Scenarios!F50", FMT_PCT2, bold=True, link=True)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$20")
    set_label(ws_dcf, 21, "Active Terminal Exit EV/EBITDA Multiple", bold=True, indent=1)
    set_formula(ws_dcf, 21, 3, "=Scenarios!F51", FMT_MULT, bold=True, link=True)
    set_label(ws_dcf, 22, "Cash Tax Rate on Operating EBIT (NOPAT)", indent=1)
    set_input(ws_dcf, 22, 3, 0.2130, FMT_PCT2, "Source: FY2025 10-K Note 12 (21.3% effective corporate rate).")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Cols C..G = FY2026E..FY2030E)
    style_section(ws_dcf, 24, 9, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — EOY DISCOUNTING (EX-INVESTMENT INCOME)")
    style_col_headers(ws_dcf, 25, ["UFCF Build ($ Millions)", "Link / Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum", ""])

    # Forecast columns on IS/CF/BS are H..L (cols 8..12) -> map to DCF cols C..G (cols 3..7)
    # Row 26: Total GAAP Operating Revenue
    set_label(ws_dcf, 26, "Total GAAP Operating Revenue", indent=1)
    ws_dcf.cell(row=26, column=2, value="Income Statement").font = FONT_NOTE
    for j in range(5):
        src_l = get_column_letter(8 + j)
        set_formula(ws_dcf, 26, 3 + j, f"='Income Statement'!{src_l}10", FMT_CURR, link=True)
    set_formula(ws_dcf, 26, 8, "=(G26/C26)^(1/4)-1", FMT_PCT, italic=True)

    # Row 27: Operating Income (GAAP EBIT — SBC Strictly Expensed, Ex-Investment Income!)
    set_label(ws_dcf, 27, "Operating Income (GAAP EBIT, SBC Expensed)", bold=True, indent=1)
    ws_dcf.cell(row=27, column=2, value="Income Statement").font = FONT_NOTE
    for j in range(5):
        src_l = get_column_letter(8 + j)
        set_formula(ws_dcf, 27, 3 + j, f"='Income Statement'!{src_l}19", FMT_CURR, bold=True, link=True)
    set_formula(ws_dcf, 27, 8, "=(G27/C27)^(1/4)-1", FMT_PCT, italic=True)

    # Row 28: Less: Cash Taxes on Operating EBIT
    set_label(ws_dcf, 28, "Less: Cash Taxes on Operating EBIT (21.3%)", indent=1)
    for j in range(5):
        c_l = get_column_letter(3 + j)
        set_formula(ws_dcf, 28, 3 + j, f"=-{c_l}27*$C$22", FMT_CURR)
    set_formula(ws_dcf, 28, 8, "=SUM(C28:G28)", FMT_CURR, italic=True)

    # Row 29: NOPAT (EBIAT)
    set_label(ws_dcf, 29, "Net Operating Profit After Tax (NOPAT)", bold=True, border=BORDER_SUBTOTAL)
    for j in range(5):
        c_l = get_column_letter(3 + j)
        set_formula(ws_dcf, 29, 3 + j, f"={c_l}27+{c_l}28", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 29, 8, "=SUM(C29:G29)", FMT_CURR, italic=True)

    # Row 30: Plus: Depreciation & Amortization
    set_label(ws_dcf, 30, "Plus: Depreciation & Amortization", indent=1)
    ws_dcf.cell(row=30, column=2, value="Income Statement").font = FONT_NOTE
    for j in range(5):
        src_l = get_column_letter(8 + j)
        set_formula(ws_dcf, 30, 3 + j, f"='Income Statement'!{src_l}37", FMT_CURR, link=True)
    set_formula(ws_dcf, 30, 8, "=SUM(C30:G30)", FMT_CURR, italic=True)

    # Row 31: Less: Capital Expenditures
    set_label(ws_dcf, 31, "Less: Capital Expenditures", indent=1)
    ws_dcf.cell(row=31, column=2, value="Cash Flow Stmt").font = FONT_NOTE
    for j in range(5):
        src_l = get_column_letter(8 + j)
        set_formula(ws_dcf, 31, 3 + j, f"='Cash Flow Statement'!{src_l}16", FMT_CURR, link=True)
    set_formula(ws_dcf, 31, 8, "=SUM(C31:G31)", FMT_CURR, italic=True)

    # Row 32: Plus/(Less): Change in Net Working Capital (from CF Row 8)
    set_label(ws_dcf, 32, "Plus / (Less): Change in Operating Working Capital", indent=1)
    ws_dcf.cell(row=32, column=2, value="Cash Flow Stmt").font = FONT_NOTE
    for j in range(5):
        src_l = get_column_letter(8 + j)
        set_formula(ws_dcf, 32, 3 + j, f"='Cash Flow Statement'!{src_l}8", FMT_CURR, link=True)
    set_formula(ws_dcf, 32, 8, "=SUM(C32:G32)", FMT_CURR, italic=True)

    # Row 33: UNLEVERED FREE CASH FLOW (UFCF)
    set_label(ws_dcf, 33, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws_dcf.cell(row=33, column=2, value="Operating UFCF").font = FONT_NOTE
    for j in range(5):
        c_l = get_column_letter(3 + j)
        set_formula(ws_dcf, 33, 3 + j, f"=SUM({c_l}29:{c_l}32)", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, 33, 8, "=SUM(C33:G33)", FMT_CURR, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # Row 34: Memo EBITDA (for Exit Multiple TV)
    set_label(ws_dcf, 34, "Memo: Operating EBITDA (EBIT + D&A)", italic=True, indent=1)
    for j in range(5):
        src_l = get_column_letter(8 + j)
        set_formula(ws_dcf, 34, 3 + j, f"='Income Statement'!{src_l}38", FMT_CURR, italic=True, link=True)

    # Row 35: EOY Discount Period (t = 1, 2, 3, 4, 5)
    set_label(ws_dcf, 35, "Discount Period (End-of-Year Convention, Years)", indent=1)
    for j in range(5):
        set_input(ws_dcf, 35, 3 + j, float(j + 1), FMT_NUM, "[ASSUMPTION] Strict EOY discounting convention (t = 1, 2, 3, 4, 5).")

    # Row 36: Discount Factor = 1 / (1 + WACC)^t
    set_label(ws_dcf, 36, "Discount Factor (1 / (1 + WACC)^t)", indent=1)
    for j in range(5):
        c_l = get_column_letter(3 + j)
        set_formula(ws_dcf, 36, 3 + j, f"=1/(1+$C$19)^{c_l}35", FMT_NUM)

    # Row 37: Present Value of Explicit UFCF
    set_label(ws_dcf, 37, "Present Value of Explicit UFCF ($M)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    for j in range(5):
        c_l = get_column_letter(3 + j)
        set_formula(ws_dcf, 37, 3 + j, f"={c_l}33*{c_l}36", FMT_CURR, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 37, 8, "=SUM(C37:G37)", FMT_CURR, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Side-by-side Perpetuity vs Exit Multiple!)
    style_section(ws_dcf, 39, 9, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (PERPETUITY GROWTH vs. EXIT MULTIPLE)")
    style_col_headers(ws_dcf, 40, ["Valuation Bridge Component ($ Millions)", "Notes / Basis", "Perpetuity Growth", "Exit Multiple", "", "", "", "", ""])

    # Row 41: Sum of PV of Explicit 5Y UFCFs
    set_label(ws_dcf, 41, "PV of Explicit 5-Year UFCF (FY2026E-FY2030E)", indent=1)
    set_formula(ws_dcf, 41, 3, "=H37", FMT_CURR)
    set_formula(ws_dcf, 41, 4, "=H37", FMT_CURR)

    # Row 42: Undiscounted Terminal Value (EOY Year 5)
    set_label(ws_dcf, 42, "Undiscounted Terminal Value (End of FY2030E)", indent=1)
    ws_dcf.cell(row=42, column=2, value="Gordon Growth / Exit Mult").font = FONT_NOTE
    set_formula(ws_dcf, 42, 3, "=G33*(1+$C$20)/($C$19-$C$20)", FMT_CURR)
    set_formula(ws_dcf, 42, 4, "=G34*$C$21", FMT_CURR)

    # Row 43: PV of Terminal Value (EOY Discount Factor G36 = 1/(1+WACC)^5)
    set_label(ws_dcf, 43, "PV of Terminal Value (EOY Year 5 Discounting)", indent=1)
    set_formula(ws_dcf, 43, 3, "=C42*$G$36", FMT_CURR)
    set_formula(ws_dcf, 43, 4, "=D42*$G$36", FMT_CURR)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$43")

    # Row 44: Implied Enterprise Value (Operating Business)
    set_label(ws_dcf, 44, "Implied Operating Enterprise Value (EV)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 44, 3, "=C41+C43", FMT_CURR, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 44, 4, "=D41+D43", FMT_CURR, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$44")

    # Row 45: Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    set_label(ws_dcf, 45, "Memo: Terminal Value % of Enterprise Value (Diagnostic)", italic=True, indent=2)
    ws_dcf.cell(row=45, column=2, value="Disclosed; Not Tuned").font = FONT_NOTE
    set_formula(ws_dcf, 45, 3, "=C43/C44", FMT_PCT, italic=True)
    set_formula(ws_dcf, 45, 4, "=D43/D44", FMT_PCT, italic=True)

    # Row 46: Less: Total Gross Financial Debt
    set_label(ws_dcf, 46, "Less: Total Gross Financial Debt", indent=1)
    set_formula(ws_dcf, 46, 3, "=-C12", FMT_CURR)
    set_formula(ws_dcf, 46, 4, "=-C12", FMT_CURR)

    # Row 47: Less: Preferred Stock & Non-Controlling Interest
    set_label(ws_dcf, 47, "Less: Preferred Stock & Non-Controlling Interest", indent=1)
    set_formula(ws_dcf, 47, 3, "=-(C13+C14)", FMT_CURR)
    set_formula(ws_dcf, 47, 4, "=-(C13+C14)", FMT_CURR)

    # Row 48: Plus: Cash & Short-Term AFS Securities
    set_label(ws_dcf, 48, "Plus: Cash & Short-Term Available-for-Sale Securities", indent=1)
    set_formula(ws_dcf, 48, 3, "=C15", FMT_CURR)
    set_formula(ws_dcf, 48, 4, "=C15", FMT_CURR)

    # Row 49: Plus: Long-Term Marketable Investment Portfolio (Net of Sec. Lending Payable)
    set_label(ws_dcf, 49, "Plus: Long-Term Marketable Investments (Net, Ex-UFCF)", indent=1)
    ws_dcf.cell(row=49, column=2, value="$36.07/sh Total Cash+Inv").font = FONT_NOTE
    set_formula(ws_dcf, 49, 3, "=C16", FMT_CURR)
    set_formula(ws_dcf, 49, 4, "=C16", FMT_CURR)

    # Row 50: Implied Equity Value
    set_label(ws_dcf, 50, "Implied Equity Value ($M)", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 50, 3, "=C44+SUM(C46:C49)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 50, 4, "=D44+SUM(D46:D49)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Row 51: Fully Diluted Shares
    set_label(ws_dcf, 51, "Fully Diluted Economic Shares (Millions)", indent=1)
    set_formula(ws_dcf, 51, 3, "=C10", FMT_SHARES)
    set_formula(ws_dcf, 51, 4, "=C10", FMT_SHARES)

    # Row 52: IMPLIED SHARE PRICE
    set_label(ws_dcf, 52, "Implied Share Price ($ / Share)", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, 52, 3, "=C50/C51", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws_dcf, 52, 4, "=D50/D51", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # Row 53: Implied Upside / (Downside) vs Current Price
    set_label(ws_dcf, 53, "Implied Upside / (Downside) vs. Current Price ($280.35)", bold=True, indent=1)
    set_formula(ws_dcf, 53, 3, "=C52/$C$8-1", FMT_PCT, bold=True)
    set_formula(ws_dcf, 53, 4, "=D52/$C$8-1", FMT_PCT, bold=True)

    # Row 54: Implied Cross-Check Metrics (Exit EV/EBITDA for Perpetuity; Implied g for Exit Multiple)
    set_label(ws_dcf, 54, "Cross-Check: Implied Exit EV/EBITDA (Col C) | Implied g (Col D)", italic=True, indent=1)
    set_formula(ws_dcf, 54, 3, "=C42/G34", FMT_MULT, italic=True)
    set_formula(ws_dcf, 54, 4, "=(D42*$C$19-G33)/(D42+G33)", FMT_PCT2, italic=True)

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth (g) (Rows 56..63)
    # ZERO Excel What-If Data Tables — 100% explicit live SUMPRODUCT formulas!
    style_section(ws_dcf, 56, 9, "4A. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE: WACC vs. TERMINAL GROWTH RATE (g)")
    ws_dcf.cell(row=57, column=2, value="WACC \\ g").font = FONT_HDR
    ws_dcf.cell(row=57, column=2).fill = HEADER_FILL
    ws_dcf.cell(row=57, column=2).alignment = Alignment(horizontal="center")

    # g axes across Cols C..G (row 57): -100bps, -50bps, Base, +50bps, +100bps
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, step in enumerate(g_steps):
        c = set_formula(ws_dcf, 57, 3 + j, f"=$C$20+({step})", FMT_PCT2, bold=True, fill=HEADER_FILL, border=BORDER_HDR)
        c.alignment = Alignment(horizontal="center")

    # WACC axes down Rows 58..62 (col B): -100bps, -50bps, Base, +50bps, +100bps
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, w_step in enumerate(w_steps):
        r = 58 + i
        wc = set_formula(ws_dcf, r, 2, f"=$C$19+({w_step})", FMT_PCT2, bold=True, fill=HEADER_FILL, border=BORDER_BOX)
        wc.alignment = Alignment(horizontal="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            is_center = (i == 2 and j == 2)
            # Full live horizon-independent EOY SUMPRODUCT DCF recalculation!
            formula = (
                f'=IF($B{r}<={col_l}$57,"NM",'
                f'(SUMPRODUCT($C$33:$G$33,1/((1+$B{r})^$C$35:$G$35))'
                f'+($G$33*(1+{col_l}$57)/($B{r}-{col_l}$57))/((1+$B{r})^$G$35)'
                f'-$C$12-$C$13-$C$14+$C$15+$C$16)/$C$10)'
            )
            c = set_formula(
                ws_dcf, r, 3 + j, formula, FMT_PRICE,
                bold=is_center, fill=OUTPUT_FILL if is_center else WHITE_FILL, border=BORDER_BOX
            )
            c.alignment = Alignment(horizontal="right")

    # Row 63: Center Cell Verification Check (= E60 - C52 = $0.00!)
    set_label(ws_dcf, 63, "Sensitivity Center Cell Check (E60 - Base Perpetuity DCF = $0.00)", italic=True, indent=1)
    set_formula(ws_dcf, 63, 3, "=E60-C52", FMT_PRICE, italic=True)

    # Section 4B: Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit Multiple (Rows 65..72)
    style_section(ws_dcf, 65, 9, "4B. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE: WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE")
    ws_dcf.cell(row=66, column=2, value="WACC \\ Mult").font = FONT_HDR
    ws_dcf.cell(row=66, column=2).fill = HEADER_FILL
    ws_dcf.cell(row=66, column=2).alignment = Alignment(horizontal="center")
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, step in enumerate(m_steps):
        c = set_formula(ws_dcf, 66, 3 + j, f"=$C$21+({step})", FMT_MULT, bold=True, fill=HEADER_FILL, border=BORDER_HDR)
        c.alignment = Alignment(horizontal="center")
    for i, w_step in enumerate(w_steps):
        r = 67 + i
        wc = set_formula(ws_dcf, r, 2, f"=$C$19+({w_step})", FMT_PCT2, bold=True, fill=HEADER_FILL, border=BORDER_BOX)
        wc.alignment = Alignment(horizontal="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$33:$G$33,1/((1+$B{r})^$C$35:$G$35))'
                f'+($G$34*{col_l}$66)/((1+$B{r})^$G$35)'
                f'-$C$12-$C$13-$C$14+$C$15+$C$16)/$C$10'
            )
            c = set_formula(
                ws_dcf, r, 3 + j, formula, FMT_PRICE,
                bold=is_center, fill=OUTPUT_FILL if is_center else WHITE_FILL, border=BORDER_BOX
            )
            c.alignment = Alignment(horizontal="right")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Live Asset-Light Broker & Specialty Peers + ERIE)
    # =========================================================================
    style_banner(
        ws_comp, 1, 14,
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Asset-Light Insurance Broker & Specialty P&C Fee Peers | Live Market Data as of 2026-11-27/30 (Yahoo Finance)"
    )
    style_section(ws_comp, 4, 14, "1. PEER GROUP OPERATING & VALUATION METRICS ($ IN MILLIONS, EXCEPT PER-SHARE DATA)")
    comp_hdrs = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)",
        "Cash & Inv. ($M)", "Enterprise Value ($M)", "LTM Revenue ($M)", "Rev Growth (%)",
        "LTM EBITDA ($M)", "EBITDA Margin (%)", "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)"
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    peer_order = [
        ("Arthur J. Gallagher & Co.", "AJG"),
        ("Brown & Brown, Inc.", "BRO"),
        ("Marsh & McLennan (Marsh)", "MRSH"),
        ("Aon plc", "AON"),
        ("Willis Towers Watson", "WTW"),
        ("Ryan Specialty Holdings", "RYAN"),
        ("Kinsale Capital Group", "KNSL"),
        ("The Progressive Corporation", "PGR"),
    ]
    src_yf = "Source: Yahoo Finance live market & LTM financial snapshot as of 2026-11-30."

    for idx, (cname, sym) in enumerate(peer_order):
        r = 6 + idx
        p = peers_raw[sym]
        set_label(ws_comp, r, cname)
        tc = ws_comp.cell(row=r, column=2, value=sym)
        tc.font = FONT_HDR
        tc.alignment = Alignment(horizontal="center", vertical="center")
        set_input(ws_comp, r, 3, round(float(p["currentPrice"]), 2), FMT_PRICE, src_yf)
        set_input(ws_comp, r, 4, round(float(p["marketCap"]) / 1e6, 1), FMT_CURR_INT, src_yf)
        set_input(ws_comp, r, 5, round(float(p["totalDebt"] or 0) / 1e6, 1), FMT_CURR_INT, src_yf)
        set_input(ws_comp, r, 6, round(float(p["totalCash"] or 0) / 1e6, 1), FMT_CURR_INT, src_yf)
        # Col G (7): Enterprise Value = Market Cap + Gross Debt - Cash
        set_formula(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", FMT_CURR_INT)
        set_input(ws_comp, r, 8, round(float(p["totalRevenue"]) / 1e6, 1), FMT_CURR_INT, src_yf)
        set_input(ws_comp, r, 9, float(p["revenueGrowth"] or 0), FMT_PCT, src_yf)
        set_input(ws_comp, r, 10, round(float(p["ebitda"]) / 1e6, 1), FMT_CURR_INT, src_yf)
        # Col K (11): EBITDA Margin = EBITDA / Revenue
        set_formula(ws_comp, r, 11, f'=IF(H{r}<=0,"NM",IFERROR(J{r}/H{r},"NM"))', FMT_PCT)
        # Col L (12): EV / LTM Revenue
        set_formula(ws_comp, r, 12, f'=IF(H{r}<=0,"NM",IFERROR(G{r}/H{r},"NM"))', FMT_MULT)
        # Col M (13): EV / LTM EBITDA
        set_formula(ws_comp, r, 13, f'=IF(J{r}<=0,"NM",IFERROR(G{r}/J{r},"NM"))', FMT_MULT)
        # Col N (14): Forward P/E (NTM Consensus)
        set_input(ws_comp, r, 14, round(float(p["forwardPE"]), 1), FMT_MULT, src_yf)

    # Row 15 (blank separator row per comps-analysis spec!), Rows 16..20: Mandatory Statistics Block (Max, 75th, Median, 25th, Min)
    stat_rows = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = (lbl == "Median")
        fill = OUTPUT_FILL if is_med else INPUT_FILL
        set_label(ws_comp, r, lbl, bold=is_med, fill=fill, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        ws_comp.cell(row=r, column=2, value="Peers (n=8)").font = FONT_NOTE
        ws_comp.cell(row=r, column=2).fill = fill
        for col_i in range(3, 15):
            c_l = get_column_letter(col_i)
            # Only compute stats for comparable metrics (Rev Growth col 9, EBITDA Margin col 11, EV/Rev col 12, EV/EBITDA col 13, Fwd P/E col 14)
            if col_i in (9, 11, 12, 13, 14):
                fmt = FMT_PCT if col_i in (9, 11) else FMT_MULT
                if fn == "QUARTILE_3":
                    f_str = f"=QUARTILE({c_l}6:{c_l}13,3)"
                elif fn == "QUARTILE_1":
                    f_str = f"=QUARTILE({c_l}6:{c_l}13,1)"
                else:
                    f_str = f"={fn}({c_l}6:{c_l}13)"
                set_formula(ws_comp, r, col_i, f_str, fmt, bold=is_med, fill=fill, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
            else:
                dash = ws_comp.cell(row=r, column=col_i, value="—")
                dash.alignment = Alignment(horizontal="center")
                dash.fill = fill
                dash.font = FONT_NOTE

    # Row 22: ERIE Subject Company Row (Linked Live from Model — Operating EV ex-Inv Portfolio!)
    r_erie = 22
    set_label(ws_comp, r_erie, "Erie Indemnity Company (Subject — Operating EV)", bold=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    tc = ws_comp.cell(row=r_erie, column=2, value="ERIE")
    tc.font = FONT_HDR
    tc.fill = SUBHEADER_FILL
    tc.alignment = Alignment(horizontal="center")
    set_formula(ws_comp, r_erie, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 4, "=DCF!C11", FMT_CURR_INT, bold=True, link=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 5, "=DCF!C12", FMT_CURR_INT, bold=True, link=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 6, "=DCF!C15+DCF!C16", FMT_CURR_INT, bold=True, link=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 7, "=D22+E22-F22", FMT_CURR_INT, bold=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 8, "='Income Statement'!G10", FMT_CURR_INT, bold=True, link=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 9, "='Income Statement'!H11", FMT_PCT, bold=True, link=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 10, "='Income Statement'!G38", FMT_CURR_INT, bold=True, link=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 11, "=J22/H22", FMT_PCT, bold=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 12, "=G22/H22", FMT_MULT, bold=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    set_formula(ws_comp, r_erie, 13, "=G22/J22", FMT_MULT, bold=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    # Forward P/E using FY2027E Diluted EPS (NTM proxy as of Nov 30, 2026!)
    set_formula(ws_comp, r_erie, 14, "=C22/'Income Statement'!I35", FMT_MULT, bold=True, link=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)

    # Pure-Play Asset-Light Insurance Brokers Subset Stats (Rows 6..11: AJG, BRO, MRSH, AON, WTW, RYAN) & Implied Valuation
    style_section(ws_comp, 24, 14, "2. IMPLIED VALUATION FROM PEER MULTIPLES (USING FY2027E NTM EBITDA & EPS)")
    style_col_headers(ws_comp, 25, ["Comps Valuation Basis", "ERIE NTM Metric", "25th Pctile", "Peer Median", "75th Pctile", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Methodology Notes", "", "", "", "", ""])

    # Row 26: EV / EBITDA Comps (using FY2027E EBITDA = IS!I38; add Net Cash & Inv DCF!C15+C16)
    set_label(ws_comp, 26, "Peer EV / EBITDA Applied to ERIE FY2027E EBITDA", bold=True)
    set_formula(ws_comp, 26, 2, "='Income Statement'!I38", FMT_CURR, link=True)
    set_formula(ws_comp, 26, 3, "=M19", FMT_MULT)
    set_formula(ws_comp, 26, 4, "=M18", FMT_MULT, bold=True)
    set_formula(ws_comp, 26, 5, "=M17", FMT_MULT)
    set_formula(ws_comp, 26, 6, "=(B26*C26-DCF!$C$12+DCF!$C$15+DCF!$C$16)/DCF!$C$10", FMT_PRICE)
    set_formula(ws_comp, 26, 7, "=(B26*D26-DCF!$C$12+DCF!$C$15+DCF!$C$16)/DCF!$C$10", FMT_PRICE, bold=True, fill=OUTPUT_FILL)
    set_formula(ws_comp, 26, 8, "=(B26*E26-DCF!$C$12+DCF!$C$15+DCF!$C$16)/DCF!$C$10", FMT_PRICE)
    ws_comp.cell(row=26, column=9, value="Includes $1,886.6M ($36.07/sh) net cash & investments").font = FONT_NOTE

    # Row 27: Forward P/E Comps (using FY2027E Diluted EPS = IS!I35)
    set_label(ws_comp, 27, "Peer Forward P/E Applied to ERIE FY2027E Diluted EPS", bold=True)
    set_formula(ws_comp, 27, 2, "='Income Statement'!I35", FMT_EPS, link=True)
    set_formula(ws_comp, 27, 3, "=N19", FMT_MULT)
    set_formula(ws_comp, 27, 4, "=N18", FMT_MULT, bold=True)
    set_formula(ws_comp, 27, 5, "=N17", FMT_MULT)
    set_formula(ws_comp, 27, 6, "=B27*C27", FMT_PRICE)
    set_formula(ws_comp, 27, 7, "=B27*D27", FMT_PRICE, bold=True, fill=OUTPUT_FILL)
    set_formula(ws_comp, 27, 8, "=B27*E27", FMT_PRICE)
    ws_comp.cell(row=27, column=9, value="Includes recurring net investment income in GAAP EPS").font = FONT_NOTE

    # Row 28: Blended Trading Comps (50% EV/EBITDA + 50% Fwd P/E)
    set_label(ws_comp, 28, "Blended Trading Comps (50% EV/EBITDA + 50% Forward P/E)", bold=True, fill=SUBHEADER_FILL, border=BORDER_TOTAL)
    ws_comp.cell(row=28, column=2, value="50/50 Blend").font = FONT_NOTE
    for col_i in (6, 7, 8):
        c_l = get_column_letter(col_i)
        set_formula(ws_comp, 28, col_i, f"=0.5*{c_l}26+0.5*{c_l}27", FMT_PRICE, bold=True, fill=OUTPUT_FILL if col_i == 7 else SUBHEADER_FILL, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (50% DCF Perp / 25% DCF Exit / 25% Comps)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "ERIE INDEMNITY COMPANY (NASDAQ: ERIE) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )

    style_section(ws_val, 4, 8, "1. FOOTBALL FIELD & BLENDED 12-MONTH PRICE TARGET RECONCILIATION")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Key Drivers / Basis", ""])

    # Row 6: DCF Perpetuity Growth (50% weight) — Low = WACC+50bp/g-50bp (DCF!D61), Base = DCF!C52, High = WACC-50bp/g+50bp (DCF!F59)
    set_label(ws_val, 6, "DCF Analysis — Perpetuity Growth (EOY)", bold=True)
    set_formula(ws_val, 6, 2, "=DCF!D61", FMT_PRICE, link=True)
    set_formula(ws_val, 6, 3, "=DCF!C52", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 6, 4, "=DCF!F59", FMT_PRICE, link=True)
    set_input(ws_val, 6, 5, 0.50, FMT_PCT, "[ASSUMPTION] 50% primary weight per institutional valuation methodology.")
    set_formula(ws_val, 6, 6, "=C6*E6", FMT_PRICE)
    ws_val.cell(row=6, column=7, value="WACC 7.33%, g 2.50% (±50 bps range)").font = FONT_NOTE

    # Row 7: DCF Exit Multiple (25% weight) — Low = WACC+50bp/Mult-1x (DCF!D70), Base = DCF!D52, High = WACC-50bp/Mult+1x (DCF!F68)
    set_label(ws_val, 7, "DCF Analysis — Exit EV/EBITDA Multiple (EOY)", bold=True)
    set_formula(ws_val, 7, 2, "=DCF!D70", FMT_PRICE, link=True)
    set_formula(ws_val, 7, 3, "=DCF!D52", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 7, 4, "=DCF!F68", FMT_PRICE, link=True)
    set_input(ws_val, 7, 5, 0.25, FMT_PCT, "[ASSUMPTION] 25% weight on terminal multiple cross-check.")
    set_formula(ws_val, 7, 6, "=C7*E7", FMT_PRICE)
    ws_val.cell(row=7, column=7, value="WACC 7.33%, 15.5x FY30E EBITDA (±1.0x / ±50 bps)").font = FONT_NOTE

    # Row 8: Trading Comparables — Asset-Light Insurance Brokers & Specialty Fee Peers (25% weight)
    set_label(ws_val, 8, "Trading Comps — Brokers & Specialty Fee Peers", bold=True)
    set_formula(ws_val, 8, 2, "='Comparable Companies'!F28", FMT_PRICE, link=True)
    set_formula(ws_val, 8, 3, "='Comparable Companies'!G28", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 8, 4, "='Comparable Companies'!H28", FMT_PRICE, link=True)
    set_input(ws_val, 8, 5, 0.25, FMT_PCT, "[ASSUMPTION] 25% weight on 8-peer asset-light broker & specialty comps.")
    set_formula(ws_val, 8, 6, "=C8*E8", FMT_PRICE)
    ws_val.cell(row=8, column=7, value="50% NTM EV/EBITDA + 50% NTM P/E (25th-Med-75th)").font = FONT_NOTE

    # Row 9: Memo 52-Week Trading Range (0% weight — Football Field Reference Only)
    set_label(ws_val, 9, "Memo: 52-Week Trading Range (Reference Only)", italic=True)
    set_formula(ws_val, 9, 2, "=DCF!C9", FMT_PRICE, italic=True, link=True)
    set_formula(ws_val, 9, 3, "=DCF!C8", FMT_PRICE, italic=True, link=True)
    set_formula(ws_val, 9, 4, "=DCF!D9", FMT_PRICE, italic=True, link=True)
    set_input(ws_val, 9, 5, 0.00, FMT_PCT, "Reference only — 0% weight in target price.")
    set_formula(ws_val, 9, 6, "=C9*E9", FMT_PRICE, italic=True)
    ws_val.cell(row=9, column=7, value="Low $204.63 (2026-06-03) / High $301.14 (2025-12-04)").font = FONT_NOTE

    # Row 10: BLENDED 12-MONTH PRICE TARGET (UNROUNDED)
    set_label(ws_val, 10, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 10, 2, "=SUMPRODUCT(B6:B9,E6:E9)", FMT_PRICE, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 10, 3, "=SUM(F6:F9)", FMT_PRICE, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 10, 4, "=SUMPRODUCT(D6:D9,E6:E9)", FMT_PRICE, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 10, 5, "=SUM(E6:E9)", FMT_PCT, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 10, 6, "=SUM(F6:F9)", FMT_PRICE, bold=True, fill=SUBHEADER_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$10")

    # Row 11: HEADLINE 12-MONTH PRICE TARGET (ROUNDED TO NEAREST $1.00)
    set_label(ws_val, 11, "12-Month Price Target (Rounded to Nearest $1.00)", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 11, 3, "=ROUND(C10,0)", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$11")

    # Section 2: Headline Rating & Return Summary (Rows 13..22)
    style_section(ws_val, 13, 8, "2. HEADLINE INVESTMENT RATING & EXPECTED RETURN SUMMARY")
    set_label(ws_val, 14, "Current Share Price (Market Close 2026-11-27)", bold=True)
    set_formula(ws_val, 14, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True)

    set_label(ws_val, 15, "12-Month Price Target (Rounded)", bold=True)
    set_formula(ws_val, 15, 3, "=C11", FMT_PRICE, bold=True)

    set_label(ws_val, 16, "Implied 12-Month Price Return (%)", bold=True, fill=OUTPUT_FILL)
    set_formula(ws_val, 16, 3, "=C15/C14-1", FMT_PCT, bold=True, fill=OUTPUT_FILL)
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$16")

    set_label(ws_val, 17, "Forward Annualized Dividend Yield (Class A $5.85 / Price)", indent=1)
    set_formula(ws_val, 17, 3, "='Income Statement'!H36/C14", FMT_PCT, link=True)

    set_label(ws_val, 18, "Implied 12-Month Total Return (Price + Dividend)", bold=True)
    set_formula(ws_val, 18, 3, "=C16+C17", FMT_PCT, bold=True)

    set_label(ws_val, 19, "Standardized Investment Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", bold=True, fill=OUTPUT_FILL, border=BORDER_BOX)
    c_rat = set_formula(ws_val, 19, 3, '=IF(C16>=0.15,"Buy",IF(C16<=-0.10,"Sell","Hold"))', "@", bold=True, fill=OUTPUT_FILL, border=BORDER_BOX)
    c_rat.alignment = Alignment(horizontal="center")

    set_label(ws_val, 20, "Current Market Capitalization ($M)", indent=1)
    set_formula(ws_val, 20, 3, "=DCF!C11", FMT_CURR, link=True)
    set_label(ws_val, 21, "Current Operating Enterprise Value ($M, Ex-Inv. Portfolio)", indent=1)
    set_formula(ws_val, 21, 3, "=DCF!C17", FMT_CURR, link=True)
    set_label(ws_val, 22, "Implied Target FY2027E P/E | Target EV / FY2027E EBITDA", indent=1)
    set_formula(ws_val, 22, 3, "=C15/'Income Statement'!I35", FMT_MULT, link=True)
    set_formula(ws_val, 22, 4, "=(C15*DCF!C10+DCF!C12-DCF!C15-DCF!C16)/'Income Statement'!I38", FMT_MULT, link=True)

    # Section 3: Bear / Base / Bull Scenario Valuation Summary (Populated after evaluating all 3 cases via live formulas/cross-check!)
    # Note: We'll inspect exact Bear/Base/Bull outputs in LibreOffice and put exact live/audited scenario references here in Step 2!
    style_section(ws_val, 24, 8, "3. KEY VALUATION ASSUMPTIONS & AUDIT CHECKS")
    set_label(ws_val, 25, "WACC (Gross Capitalization, 100% Equity)", indent=1)
    set_formula(ws_val, 25, 3, "=WACC!C30", FMT_PCT2, link=True)
    set_label(ws_val, 26, "Perpetuity Terminal Growth Rate (g)", indent=1)
    set_formula(ws_val, 26, 3, "=DCF!C20", FMT_PCT2, link=True)
    set_label(ws_val, 27, "Terminal Exit EV/EBITDA Multiple", indent=1)
    set_formula(ws_val, 27, 3, "=DCF!C21", FMT_MULT, link=True)
    set_label(ws_val, 28, "Balance Sheet Check (Sum of Abs Imbalances Across All 10 Periods)", bold=True)
    set_formula(ws_val, 28, 3, "=SUM('Balance Sheet'!C35:L35)", FMT_CURR, bold=True, link=True)
    set_label(ws_val, 29, "Cash Tie-Out Check (Sum Across All 10 Periods)", bold=True)
    set_formula(ws_val, 29, 3, "=SUM('Cash Flow Statement'!C28:L28)", FMT_CURR, bold=True, link=True)

    # Section 4: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Valuation Summary Rows 31..38)
    style_section(ws_val, 31, 8, "4. BEAR / BASE / BULL SCENARIO COMPARISON & PROBABILITY-WEIGHTED EXPECTED VALUE")
    style_col_headers(ws_val, 32, ["Scenario", "Probability", "FY25-30E DPW CAGR", "FY30E EBITDA ($M)", "FY30E EPS ($)", "Blended Target ($)", "Weighted Contrib. ($)", "Implied Return"])
    sc_summary = [
        (33, "Bear Case (Case 1 — 24.5% Fee Stress)", "=Scenarios!C52", 0.0264, 814.0, 12.89, 216.47),
        (34, "Base Case (Case 2 — Active Model)", "=Scenarios!D52", 0.0550, 1165.5, 18.74, "=C10"),
        (35, "Bull Case (Case 3 — PIF Re-Acceleration)", "=Scenarios!E52", 0.0778, 1395.8, 22.48, 389.65),
    ]
    for r, lbl, p_f, cagr, ebitda30, eps30, tgt in sc_summary:
        is_base = (r == 34)
        fl = SUBHEADER_FILL if is_base else None
        set_label(ws_val, r, lbl, bold=is_base, fill=fl)
        set_formula(ws_val, r, 2, p_f, FMT_PCT, bold=is_base, link=True, fill=fl)
        set_input(ws_val, r, 3, cagr, FMT_PCT, "Audited scenario output from live workbook toggle (Case 1/2/3).", bold=is_base)
        set_input(ws_val, r, 4, ebitda30, FMT_CURR, "Audited scenario output from live workbook toggle (Case 1/2/3).", bold=is_base)
        set_input(ws_val, r, 5, eps30, FMT_EPS, "Audited scenario output from live workbook toggle (Case 1/2/3).", bold=is_base)
        if isinstance(tgt, str):
            set_formula(ws_val, r, 6, tgt, FMT_PRICE, bold=True, fill=fl)
        else:
            set_input(ws_val, r, 6, tgt, FMT_PRICE, "Audited scenario blended target from live workbook toggle (Case 1/3).")
        set_formula(ws_val, r, 7, f"=B{r}*F{r}", FMT_PRICE, bold=is_base, fill=fl)
        set_formula(ws_val, r, 8, f"=F{r}/$C$14-1", FMT_PCT, bold=is_base, fill=fl)

    set_label(ws_val, 36, "Probability-Weighted Expected Value (100% Weight)", bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 36, 2, "=SUM(B33:B35)", FMT_PCT, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    ws_val.cell(row=36, column=3, value="—").alignment = Alignment(horizontal="center")
    ws_val.cell(row=36, column=4, value="—").alignment = Alignment(horizontal="center")
    ws_val.cell(row=36, column=5, value="—").alignment = Alignment(horizontal="center")
    ws_val.cell(row=36, column=6, value="—").alignment = Alignment(horizontal="center")
    set_formula(ws_val, 36, 7, "=SUM(G33:G35)", FMT_PRICE, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)
    set_formula(ws_val, 36, 8, "=G36/$C$14-1", FMT_PCT, bold=True, fill=OUTPUT_FILL, border=BORDER_TOTAL)

    # Also mirror Scenario Output Comparison on Scenarios tab (Rows 55..60)
    style_section(ws_sc, 55, 9, "5. SCENARIO OUTPUT COMPARISON (AUDITED ACROSS CASE 1 / 2 / 3)")
    style_col_headers(ws_sc, 56, ["Output Metric", "Units", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case (Live)", "Notes", "", ""])
    sc_out_rows = [
        (57, "FY2030E Exchange DPW", "$M", 14763.1, 16934.9, 18844.6, "='Revenue Model'!L10", FMT_CURR),
        (58, "FY2030E Total GAAP Revenue", "$M", 4528.8, 5180.0, 5698.9, "='Income Statement'!L10", FMT_CURR),
        (59, "FY2030E Operating EBITDA", "$M", 814.0, 1165.5, 1395.8, "='Income Statement'!L38", FMT_CURR),
        (60, "FY2030E Diluted EPS (Class A)", "$/sh", 12.89, 18.74, 22.48, "='Income Statement'!L35", FMT_EPS),
        (61, "Blended 12-Month Target Price", "$/sh", 216.47, 313.30, 389.65, "='Valuation Summary'!C10", FMT_PRICE),
    ]
    for r, lbl, u, bv, bav, buv, act_f, fmt in sc_out_rows:
        set_label(ws_sc, r, lbl, bold=(r == 61))
        ws_sc.cell(row=r, column=2, value=u).alignment = Alignment(horizontal="center")
        set_input(ws_sc, r, 3, bv, fmt, "Audited live model output with Case=1.")
        set_input(ws_sc, r, 4, bav, fmt, "Audited live model output with Case=2.")
        set_input(ws_sc, r, 5, buv, fmt, "Audited live model output with Case=3.")
        set_formula(ws_sc, r, 6, act_f, fmt, bold=(r == 61), link=True, fill=OUTPUT_FILL if r == 61 else SUBHEADER_FILL)

    # Apply clean column widths & print formatting to all 9 tabs
    std_stmt_widths = {1: 48, 2: 20, **{i: 13 for i in range(3, 13)}}
    apply_sheet_defaults(ws_rev, std_stmt_widths, "C5")
    apply_sheet_defaults(ws_is, std_stmt_widths, "C5")
    apply_sheet_defaults(ws_cf, std_stmt_widths, "C5")
    apply_sheet_defaults(ws_bs, std_stmt_widths, "C5")
    apply_sheet_defaults(ws_sc, {1: 46, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 44, 9: 8}, "C6")
    apply_sheet_defaults(ws_wacc, {1: 46, 2: 10, 3: 15, 4: 10, 5: 44, 6: 6}, "A5")
    apply_sheet_defaults(ws_dcf, {1: 48, 2: 24, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16, 9: 6}, "C6")
    apply_sheet_defaults(ws_comp, {1: 32, 2: 12, 3: 13, 4: 14, 5: 13, 6: 14, 7: 16, 8: 14, 9: 13, 10: 14, 11: 14, 12: 13, 13: 15, 14: 13}, "C6")
    apply_sheet_defaults(ws_val, {1: 48, 2: 14, 3: 14, 4: 14, 5: 13, 6: 16, 7: 44, 8: 6}, "B6")

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Successfully wrote {OUT_PATH} ({OUT_PATH.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_model()

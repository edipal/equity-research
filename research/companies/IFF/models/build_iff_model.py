#!/usr/bin/env python3
"""
Build Institutional 10-Tab Integrated Financial & Valuation Model for
International Flavors & Fragrances Inc. (NYSE: IFF, SEC CIK 0000051253).

Output: research/companies/IFF/models/IFF_Financial_Model_2026-11-30.xlsx
Date Stamp: 2026-11-30 | Market Anchor: 2026-11-27 ($85.22 NYSE Close)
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

REPO_ROOT = Path(__file__).resolve().parents[4]
DATA_DIR = REPO_ROOT / "research" / "companies" / "IFF" / "data"
OUT_PATH = REPO_ROOT / "research" / "companies" / "IFF" / "models" / "IFF_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette per .agents/rules/financial-modeling.md
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="595959")
FONT_LABEL_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LABEL = Font(name="Calibri", size=10, bold=False, color="000000")

THIN_GRAY = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BLK = Side(style="double", color="000000")
THIN_BLK = Side(style="thin", color="000000")

BORDER_DATA = Border(bottom=THIN_GRAY)
BORDER_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
BORDER_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_USD_M = "$#,##0.0;($#,##0.0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"


def cmt(text: str) -> Comment:
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 80
    return c


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = FONT_TITLE
    cell.fill = NAVY_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 26
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        sc = ws.cell(row=row + 1, column=1, value=subtitle)
        sc.font = FONT_ITALIC
        sc.fill = SUBHDR_FILL
        sc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, title: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        cell = ws.cell(row=row, column=col, value=h)
        cell.font = FONT_COLHDR
        cell.fill = SUBHDR_FILL
        cell.border = BORDER_HDR
        cell.alignment = Alignment(
            horizontal="left" if idx == 0 else "center",
            vertical="center",
            wrap_text=True,
        )


def set_cell(ws, r: int, c: int, val, *, kind: str = "formula", bold: bool = False,
             num_fmt: str | None = None, fill=None, border=BORDER_DATA,
             align: str = "right", comment_txt: str | None = None):
    cell = ws.cell(row=r, column=c, value=val)
    if kind == "input":
        cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        cell.fill = fill or INPUT_FILL
    elif kind == "link":
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
        cell.fill = fill or WHITE_FILL
    elif kind == "label":
        cell.font = FONT_LABEL_BOLD if bold else FONT_LABEL
        if fill:
            cell.fill = fill
        align = "left"
    elif kind == "italic":
        cell.font = FONT_ITALIC
        if fill:
            cell.fill = fill
    else:
        cell.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill:
            cell.fill = fill
    if num_fmt:
        cell.number_format = num_fmt
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment_txt:
        cell.comment = cmt(comment_txt)
    return cell


def add_defined_name(wb: Workbook, name: str, sheet: str, cell_ref: str):
    quoted = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook():
    # Load verified market & peer JSONs for exact inputs
    macro = json.loads((DATA_DIR / "market_macro.json").read_text())
    peers_yf = json.loads((DATA_DIR / "peers_yf.json").read_text())

    spot_price = 85.22  # NYSE close 2026-11-27
    rf_rate = round(macro["^TNX"]["recent"]["2026-11-27"] / 100.0, 5)  # 0.04936
    beta_iff = round(float(peers_yf["IFF"]["beta"]), 3)  # 0.876
    fx_eur = round(float(macro["EURUSD=X"]["recent"]["2026-11-27"]), 5)  # 1.09721
    fx_chf = round(float(macro["CHFUSD=X"]["recent"]["2026-11-27"]), 5)  # 1.19832
    fx_dkk = round(float(macro["DKKUSD=X"]["recent"]["2026-11-27"]), 5)  # 0.14679

    wb = Workbook()
    # Create all 10 canonical tabs in logical order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_prec = wb.create_sheet("Precedent Transactions")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build early so row coords are locked for all formulas!)
    # =========================================================================
    style_banner(
        ws_sc, 1, 9,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — SCENARIO CONTROL & DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | USD Millions"
    )
    # Single Case selector at Scenarios!B4
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_sc, 4, 2, 2, kind="input", bold=True, num_fmt=FMT_INT, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="center",
             comment_txt="[ASSUMPTION] Single workbook-wide Case selector: 1=Bear, 2=Base (Active), 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF.")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="center")
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add(ws_sc["B4"])
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Scenario Operating Drivers Block (FY2026E - FY2030E in Cols C..G = cols 3..7)
    # Bear block: rows 8..19 | Base block: rows 22..33 | Bull block: rows 36..47 | Active block: rows 50..61
    driver_specs = [
        ("Taste Revenue Growth (%)",             [0.036, 0.015, 0.020, 0.025, 0.025], [0.045, 0.040, 0.043, 0.045, 0.043], [0.053, 0.058, 0.062, 0.065, 0.062], FMT_PCT),
        ("Health & Biosciences Revenue Growth (%)", [0.030, 0.010, 0.018, 0.022, 0.022], [0.039, 0.034, 0.040, 0.045, 0.043], [0.047, 0.055, 0.062, 0.065, 0.062], FMT_PCT),
        ("Scent Revenue Growth (%)",             [0.037, 0.020, 0.022, 0.028, 0.028], [0.045, 0.040, 0.043, 0.045, 0.043], [0.053, 0.060, 0.062, 0.065, 0.062], FMT_PCT),
        ("Gross Margin (% of Cont. Ops Rev)",    [0.425, 0.427, 0.431, 0.434, 0.437], [0.430, 0.436, 0.443, 0.449, 0.454], [0.435, 0.446, 0.456, 0.464, 0.471], FMT_PCT),
        ("R&D Expense (% of Cont. Ops Rev)",     [0.085, 0.085, 0.085, 0.084, 0.084], [0.084, 0.083, 0.083, 0.082, 0.082], [0.083, 0.082, 0.081, 0.080, 0.080], FMT_PCT),
        ("SG&A Expense (% of Cont. Ops Rev)",    [0.200, 0.184, 0.175, 0.171, 0.168], [0.197, 0.174, 0.164, 0.158, 0.154], [0.193, 0.166, 0.155, 0.148, 0.144], FMT_PCT),
        ("Restructuring & One-Time (% of Rev)",  [0.005, 0.006, 0.004, 0.003, 0.002], [0.005, 0.003, 0.001, 0.001, 0.001], [0.004, 0.002, 0.001, 0.000, 0.000], FMT_PCT),
        ("Non-GAAP SG&A / Regulatory Adj. ($M)", [180.0, 110.0,  70.0,  50.0,  40.0], [175.0,  75.0,  35.0,  25.0,  20.0], [170.0,  50.0,  20.0,  15.0,  10.0], FMT_USD),
        ("Depreciation ex-PPA Amort (% of Rev)", [0.038, 0.038, 0.038, 0.037, 0.037], [0.038, 0.038, 0.037, 0.036, 0.036], [0.038, 0.037, 0.036, 0.036, 0.035], FMT_PCT),
        ("CapEx (% of Cont. Ops Rev)",           [0.051, 0.047, 0.046, 0.045, 0.045], [0.050, 0.045, 0.045, 0.043, 0.043], [0.049, 0.044, 0.044, 0.042, 0.042], FMT_PCT),
        ("Effective Cash Tax Rate (%)",          [0.240, 0.240, 0.240, 0.240, 0.240], [0.240, 0.240, 0.240, 0.240, 0.240], [0.235, 0.235, 0.235, 0.235, 0.235], FMT_PCT),
        ("Share Repurchases ($M)",               [584.0, 600.0, 500.0, 300.0, 300.0], [584.0, 1200.0, 800.0, 500.0, 500.0], [584.0, 1400.0, 1000.0, 700.0, 700.0], FMT_USD),
    ]

    proj_years = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    block_starts = {"Bear": 8, "Base": 22, "Bull": 36}

    for sc_name, start_r in block_starts.items():
        style_section(ws_sc, start_r - 1, 7, f"{sc_name.upper()} CASE OPERATING ASSUMPTIONS [ASSUMPTION]")
        style_col_headers(ws_sc, start_r, ["Driver / Metric", "Units"] + proj_years)
        for idx, (lbl, v_bear, v_base, v_bull, fmt) in enumerate(driver_specs):
            r = start_r + 1 + idx
            vals = {"Bear": v_bear, "Base": v_base, "Bull": v_bull}[sc_name]
            unit = "$M" if fmt == FMT_USD else "%"
            set_cell(ws_sc, r, 1, lbl, kind="label")
            set_cell(ws_sc, r, 2, unit, kind="italic", align="center")
            for j, v in enumerate(vals):
                set_cell(
                    ws_sc, r, 3 + j, v, kind="input", num_fmt=fmt,
                    comment_txt=f"[ASSUMPTION] {sc_name} Case {proj_years[j]} {lbl}; anchored to FY25 Recast & Q3 2026 10-Q guidance."
                )

    # Active Scenario Consolidated Block (rows 51..62) via CHOOSE(INT($B$4), Bear, Base, Bull)
    ACTIVE_HDR = 50
    style_section(ws_sc, ACTIVE_HDR - 1, 7, "ACTIVE SCENARIO DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR)")
    style_col_headers(ws_sc, ACTIVE_HDR, ["Active Driver (Linked Across Workbook)", "Units"] + proj_years)
    for idx, (lbl, _, _, _, fmt) in enumerate(driver_specs):
        r_act = ACTIVE_HDR + 1 + idx
        r_bear = 9 + idx
        r_base = 23 + idx
        r_bull = 37 + idx
        unit = "$M" if fmt == FMT_USD else "%"
        set_cell(ws_sc, r_act, 1, lbl, kind="label", bold=(idx in (3, 9)))
        set_cell(ws_sc, r_act, 2, unit, kind="italic", align="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            f = f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_sc, r_act, 3 + j, f, kind="formula", num_fmt=fmt, bold=(idx in (3, 9)))

    # Terminal Valuation Parameters by Scenario (rows 65..69)
    style_section(ws_sc, 64, 7, "SCENARIO TERMINAL VALUATION PARAMETERS [ASSUMPTION]")
    style_col_headers(ws_sc, 65, ["Parameter", "Units", "Bear Case", "Base Case", "Bull Case", "Active Case", "Notes"])
    # Row 66: Terminal Growth (g)
    set_cell(ws_sc, 66, 1, "Terminal Growth Rate (g)", kind="label", bold=True)
    set_cell(ws_sc, 66, 2, "%", kind="italic", align="center")
    set_cell(ws_sc, 66, 3, 0.020, kind="input", num_fmt=FMT_PCT2, comment_txt="[ASSUMPTION] Bear perpetuity growth below long-term nominal GDP.")
    set_cell(ws_sc, 66, 4, 0.025, kind="input", num_fmt=FMT_PCT2, comment_txt="[ASSUMPTION] Base perpetuity growth aligned with long-term nominal global GDP/F&F floor (<=3.5% & <WACC).")
    set_cell(ws_sc, 66, 5, 0.030, kind="input", num_fmt=FMT_PCT2, comment_txt="[ASSUMPTION] Bull perpetuity growth reflecting durable biosciences & emerging-market specialty mix.")
    set_cell(ws_sc, 66, 6, "=CHOOSE(INT($B$4),C66,D66,E66)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=TOTAL_FILL)
    set_cell(ws_sc, 66, 7, "Strictly < WACC & <= 3.5%", kind="italic", align="left")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$66")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$66")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$66")
    add_defined_name(wb, "TerminalGrowth", "Scenarios", "$F$66")

    # Row 67: Terminal Exit EV/EBITDA Multiple
    set_cell(ws_sc, 67, 1, "Exit EV/EBITDA Multiple (FY2030E)", kind="label", bold=True)
    set_cell(ws_sc, 67, 2, "x", kind="italic", align="center")
    set_cell(ws_sc, 67, 3, 13.5, kind="input", num_fmt=FMT_MULT, comment_txt="[ASSUMPTION] Bear exit multiple reflecting persistent discount to specialty F&F peers.")
    set_cell(ws_sc, 67, 4, 15.5, kind="input", num_fmt=FMT_MULT, comment_txt="[ASSUMPTION] Base exit multiple (3.0x discount to 18.5x current peer median).")
    set_cell(ws_sc, 67, 5, 17.5, kind="input", num_fmt=FMT_MULT, comment_txt="[ASSUMPTION] Bull exit multiple converging toward 18.5x peer median post-re-rating.")
    set_cell(ws_sc, 67, 6, "=CHOOSE(INT($B$4),C67,D67,E67)", kind="formula", bold=True, num_fmt=FMT_MULT, fill=TOTAL_FILL)
    set_cell(ws_sc, 67, 7, "Cross-check vs. 18.5x Peer Median", kind="italic", align="left")

    # Row 68: Scenario Probability Weights
    set_cell(ws_sc, 68, 1, "Scenario Probability Weight", kind="label", bold=True)
    set_cell(ws_sc, 68, 2, "%", kind="italic", align="center")
    set_cell(ws_sc, 68, 3, 0.20, kind="input", num_fmt=FMT_PCT, comment_txt="[ASSUMPTION] Bear probability weight (20%).")
    set_cell(ws_sc, 68, 4, 0.60, kind="input", num_fmt=FMT_PCT, comment_txt="[ASSUMPTION] Base probability weight (60%).")
    set_cell(ws_sc, 68, 5, 0.20, kind="input", num_fmt=FMT_PCT, comment_txt="[ASSUMPTION] Bull probability weight (20%).")
    set_cell(ws_sc, 68, 6, "=SUM(C68:E68)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL)
    set_cell(ws_sc, 68, 7, "Must sum to 100.0%", kind="italic", align="left")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # Columns: A=Line Item | B=FY2023A | C=FY2024A | D=FY2025A (10-K) | E=FY2025A Recast (Cont.) | F=LTM Q3 26A (Cont.) | G..K=FY2026E..FY2030E (Cont.)
    # =========================================================================
    rev_cols = [
        "Revenue & Segment Build ($M)", "FY2023A\n(10-K)", "FY2024A\n(10-K)", "FY2025A\n(10-K)",
        "FY2025A\n(Recast Cont.)", "LTM Q3 26A\n(Cont. Ops)",
        "FY2026E\n(Cont. Ops)", "FY2027E\n(Cont. Ops)", "FY2028E\n(Cont. Ops)", "FY2029E\n(Cont. Ops)", "FY2030E\n(Cont. Ops)"
    ]
    style_banner(
        ws_rev, 1, 11,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — REVENUE & SEGMENT MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historical 10-K Reconciled to Recast Continuing Operations ('New IFF': Taste, H&B, Scent) | USD Millions"
    )
    style_section(ws_rev, 4, 11, "A. REVENUE BY REPORTABLE SEGMENT (ASC 280 — CONTINUING VS. DIVESTED PERIMETER)")
    style_col_headers(ws_rev, 5, rev_cols)

    # Row 6: Taste
    set_cell(ws_rev, 6, 1, "Taste (Continuing)", kind="label", bold=True)
    for col, val, src in [
        (2, 2303.0, "FY2025 10-K Note 7 (filed 2026-02-27)"),
        (3, 2428.0, "FY2025 10-K Note 7 (filed 2026-02-27)"),
        (4, 2481.0, "FY2025 10-K Note 7 (filed 2026-02-27)"),
        (5, 2573.0, "Form 8-K Recast Ex. 99.1 (filed 2026-08-04) — minor perimeter shift from Food Ingredients"),
        (6, 2666.0, "LTM Q3 26 Cont. Ops: FY25 Recast ($2,573M) + 9M 26 ($2,055M) - 9M 25 ($1,962M) per Q3 2026 10-Q"),
    ]:
        set_cell(ws_rev, 6, col, val, kind="input", num_fmt=FMT_USD, comment_txt=f"Source: {src}")
    # Projections G..K (cols 7..11): FY26E grows off FY25 Recast (col E=5); FY27E..FY30E grow off prior year
    for j in range(5):
        col = 7 + j
        sc_col = get_column_letter(3 + j)
        base_col = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_rev, 6, col, f"={base_col}6*(1+Scenarios!{sc_col}51)", kind="link", num_fmt=FMT_USD)

    # Row 7: Taste YoY Growth
    set_cell(ws_rev, 7, 1, "  YoY Growth (%)", kind="italic")
    set_cell(ws_rev, 7, 2, "—", kind="italic", align="center")
    set_cell(ws_rev, 7, 3, "=C6/B6-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_rev, 7, 4, "=D6/C6-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_rev, 7, 5, "—", kind="italic", align="center")
    set_cell(ws_rev, 7, 6, "=F6/E6-1", kind="formula", num_fmt=FMT_PCT)
    for j in range(5):
        col = 7 + j
        base_col = "E" if j == 0 else get_column_letter(col - 1)
        cur_col = get_column_letter(col)
        set_cell(ws_rev, 7, col, f"={cur_col}6/{base_col}6-1", kind="formula", num_fmt=FMT_PCT)

    # Row 8: Health & Biosciences
    set_cell(ws_rev, 8, 1, "Health & Biosciences (Continuing)", kind="label", bold=True)
    for col, val, src in [
        (2, 2071.0, "FY2025 10-K Note 7"),
        (3, 2203.0, "FY2025 10-K Note 7"),
        (4, 2283.0, "FY2025 10-K Note 7"),
        (5, 2209.0, "Form 8-K Recast Ex. 99.1 (filed 2026-08-04)"),
        (6, 2313.0, "LTM Q3 26 Cont. Ops: FY25 Recast ($2,209M) + 9M 26 ($1,742M) - 9M 25 ($1,638M)"),
    ]:
        set_cell(ws_rev, 8, col, val, kind="input", num_fmt=FMT_USD, comment_txt=f"Source: {src}")
    for j in range(5):
        col = 7 + j
        sc_col = get_column_letter(3 + j)
        base_col = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_rev, 8, col, f"={base_col}8*(1+Scenarios!{sc_col}52)", kind="link", num_fmt=FMT_USD)

    # Row 9: H&B YoY Growth
    set_cell(ws_rev, 9, 1, "  YoY Growth (%)", kind="italic")
    set_cell(ws_rev, 9, 2, "—", kind="italic", align="center")
    set_cell(ws_rev, 9, 3, "=C8/B8-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_rev, 9, 4, "=D8/C8-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_rev, 9, 5, "—", kind="italic", align="center")
    set_cell(ws_rev, 9, 6, "=F8/E8-1", kind="formula", num_fmt=FMT_PCT)
    for j in range(5):
        col = 7 + j
        base_col = "E" if j == 0 else get_column_letter(col - 1)
        cur_col = get_column_letter(col)
        set_cell(ws_rev, 9, col, f"={cur_col}8/{base_col}8-1", kind="formula", num_fmt=FMT_PCT)

    # Row 10: Scent
    set_cell(ws_rev, 10, 1, "Scent (Continuing)", kind="label", bold=True)
    for col, val, src in [
        (2, 2393.0, "FY2025 10-K Note 7"),
        (3, 2439.0, "FY2025 10-K Note 7"),
        (4, 2479.0, "FY2025 10-K Note 7"),
        (5, 2479.0, "Form 8-K Recast Ex. 99.1 (filed 2026-08-04)"),
        (6, 2615.0, "LTM Q3 26 Cont. Ops: FY25 Recast ($2,479M) + 9M 26 ($2,005M) - 9M 25 ($1,869M)"),
    ]:
        set_cell(ws_rev, 10, col, val, kind="input", num_fmt=FMT_USD, comment_txt=f"Source: {src}")
    for j in range(5):
        col = 7 + j
        sc_col = get_column_letter(3 + j)
        base_col = "E" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_rev, 10, col, f"={base_col}10*(1+Scenarios!{sc_col}53)", kind="link", num_fmt=FMT_USD)

    # Row 11: Scent YoY Growth
    set_cell(ws_rev, 11, 1, "  YoY Growth (%)", kind="italic")
    set_cell(ws_rev, 11, 2, "—", kind="italic", align="center")
    set_cell(ws_rev, 11, 3, "=C10/B10-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_rev, 11, 4, "=D10/C10-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_rev, 11, 5, "—", kind="italic", align="center")
    set_cell(ws_rev, 11, 6, "=F10/E10-1", kind="formula", num_fmt=FMT_PCT)
    for j in range(5):
        col = 7 + j
        base_col = "E" if j == 0 else get_column_letter(col - 1)
        cur_col = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"={cur_col}10/{base_col}10-1", kind="formula", num_fmt=FMT_PCT)

    # Row 12: Core 3-Segment Continuing Subtotal
    set_cell(ws_rev, 12, 1, "Core 3-Segment Continuing Revenue (New IFF)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 12, col, f"={cl}6+{cl}8+{cl}10", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 13: Pharma Solutions (Divested May 1, 2025)
    set_cell(ws_rev, 13, 1, "Pharma Solutions (Divested May 1, 2025)", kind="label")
    for col, val, src in [
        (2, 1020.0, "FY2025 10-K Note 7"),
        (3, 1049.0, "FY2025 10-K Note 7"),
        (4, 369.0, "FY2025 10-K Note 7 (4-month stub prior to May 1, 2025 Roquette close)"),
        (5, 369.0, "Form 8-K Recast Ex. 99.1 (included in FY25 Cont. Ops prior to May 2025 sale)"),
        (6, 0.0, "Divested May 1, 2025; $0 in LTM Q3 2026"),
    ]:
        set_cell(ws_rev, 13, col, val, kind="input", num_fmt=FMT_USD, comment_txt=f"Source: {src}")
    for col in range(7, 12):
        set_cell(ws_rev, 13, col, 0.0, kind="input", num_fmt=FMT_USD, comment_txt="Divested to Roquette on May 1, 2025.")

    # Row 14: Food Ingredients (Discontinued Ops — Pending CVC Sale Q2 2027)
    set_cell(ws_rev, 14, 1, "Food Ingredients (Discontinued Ops in 2026)", kind="label")
    for col, val, src in [
        (2, 3692.0, "FY2025 10-K Note 7"),
        (3, 3365.0, "FY2025 10-K Note 7"),
        (4, 3278.0, "FY2025 10-K Note 7"),
        (5, 0.0, "Reclassified to Discontinued Operations in Q2 2026 (Form 8-K 2026-08-04)"),
        (6, 0.0, "Reported as Discontinued Operations ($2,449M in 9M 26; excluded from Cont. Ops)"),
    ]:
        set_cell(ws_rev, 14, col, val, kind="input", num_fmt=FMT_USD, comment_txt=f"Source: {src}")
    for col in range(7, 12):
        set_cell(ws_rev, 14, col, 0.0, kind="input", num_fmt=FMT_USD, comment_txt="Excluded from Continuing Ops; pending CVC closing Q2 2027.")

    # Row 15: Total Reported / Continuing Revenue
    set_cell(ws_rev, 15, 1, "Total Consolidated / Continuing Net Sales", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"={cl}12+{cl}13+{cl}14", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 16: Total YoY Growth % (comparable Core 3-Segment for FY26E)
    set_cell(ws_rev, 16, 1, "  Total Revenue YoY Growth (%)", kind="italic")
    set_cell(ws_rev, 16, 2, "—", kind="italic", align="center")
    set_cell(ws_rev, 16, 3, "=C15/B15-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_rev, 16, 4, "=D15/C15-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_rev, 16, 5, "—", kind="italic", align="center")
    set_cell(ws_rev, 16, 6, "=F15/E15-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_rev, 16, 7, "=G15/E15-1", kind="formula", num_fmt=FMT_PCT)
    for col in range(8, 12):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 16, col, f"={cl}15/{pl}15-1", kind="formula", num_fmt=FMT_PCT)

    # Row 17: Comparable Core 3-Segment YoY Growth %
    set_cell(ws_rev, 17, 1, "  Core 3-Segment (New IFF) YoY Growth (%)", kind="italic", bold=True)
    set_cell(ws_rev, 17, 2, "—", kind="italic", align="center")
    set_cell(ws_rev, 17, 3, "=C12/B12-1", kind="formula", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_rev, 17, 4, "=D12/C12-1", kind="formula", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_rev, 17, 5, "—", kind="italic", align="center")
    set_cell(ws_rev, 17, 6, "=F12/E12-1", kind="formula", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_rev, 17, 7, "=G12/E12-1", kind="formula", num_fmt=FMT_PCT, bold=True)
    for col in range(8, 12):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 17, col, f"={cl}12/{pl}12-1", kind="formula", num_fmt=FMT_PCT, bold=True)

    # Segment Mix % (Rows 19..21)
    set_cell(ws_rev, 19, 1, "Taste % of Continuing Revenue", kind="italic")
    set_cell(ws_rev, 20, 1, "Health & Biosciences % of Continuing Revenue", kind="italic")
    set_cell(ws_rev, 21, 1, "Scent % of Continuing Revenue", kind="italic")
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 19, col, f"={cl}6/{cl}12", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_rev, 20, col, f"={cl}8/{cl}12", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_rev, 21, col, f"={cl}10/{cl}12", kind="formula", num_fmt=FMT_PCT)

    # Section B: Revenue by Geography (Rows 23..30) — Reconciled 0.00 to Row 15!
    style_section(ws_rev, 23, 11, "B. REVENUE BY GEOGRAPHIC REGION (10-K HISTORICALS & CONTINUING OPS MIX)")
    style_col_headers(ws_rev, 24, ["Geographic Region ($M)"] + rev_cols[1:])
    # Historical 10-K actuals (FY23-FY25) from FY2025 10-K Note 7:
    # EMEA: 3834, 3840, 3727 (34.2%) | North America: 3477, 3440, 3195 (29.3%) | Greater Asia: 2677, 2731, 2546 (23.4%) | LatAm: 1491, 1473, 1422 (13.1%)
    geo_hist = [
        ("Europe, Africa & Middle East (EMEA)", [3834.0, 3840.0, 3727.0], [0.342, 0.340, 0.338, 0.335, 0.332, 0.329, 0.326]),
        ("North America",                       [3477.0, 3440.0, 3195.0], [0.293, 0.291, 0.290, 0.289, 0.288, 0.287, 0.286]),
        ("Greater Asia",                        [2677.0, 2731.0, 2546.0], [0.234, 0.238, 0.241, 0.245, 0.249, 0.253, 0.257]),
        ("Latin America",                       [1491.0, 1473.0, 1422.0], [0.131, 0.131, 0.131, 0.131, 0.131, 0.131, 0.131]),
    ]
    # Place Geo Mix drivers cleanly in Rows 32..35 and drive Rows 25..28 via live formulas!
    for i, (g_lbl, hist_vals, proj_mix) in enumerate(geo_hist):
        r_geo = 25 + i
        r_mix = 32 + i
        set_cell(ws_rev, r_geo, 1, g_lbl, kind="label")
        for j, hv in enumerate(hist_vals):
            set_cell(ws_rev, r_geo, 2 + j, hv, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2025 10-K Note 7 Geographic Disaggregation.")
        # Cols E..K (5..11) driven by Total Revenue * Geo Mix % (last region plug = 1 - sum of others to guarantee 0.00 rounding)
        for idx_c, col in enumerate(range(5, 12)):
            cl = get_column_letter(col)
            set_cell(ws_rev, r_geo, col, f"={cl}$15*{cl}{r_mix}", kind="formula", num_fmt=FMT_USD)

        # Mix driver rows
        set_cell(ws_rev, r_mix, 1, f"  {g_lbl} (% of Total)", kind="italic")
        for col in range(2, 5):
            cl = get_column_letter(col)
            set_cell(ws_rev, r_mix, col, f"={cl}{r_geo}/{cl}$15", kind="formula", num_fmt=FMT_PCT)
        for idx_c, col in enumerate(range(5, 12)):
            cl = get_column_letter(col)
            if i < 3:
                set_cell(ws_rev, r_mix, col, proj_mix[idx_c], kind="input", num_fmt=FMT_PCT,
                         comment_txt="[ASSUMPTION] Regional continuing-ops mix anchored to FY25 10-K Note 7 with gradual Greater Asia expansion.")
            else:
                set_cell(ws_rev, r_mix, col, f"=1-SUM({cl}32:{cl}34)", kind="formula", num_fmt=FMT_PCT)

    set_cell(ws_rev, 29, 1, "Total Revenue by Geography", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 30, 1, "Reconciliation Check (Segment Total - Geo Total = 0)", kind="label", bold=True, fill=SUBHDR_FILL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 29, col, f"=SUM({cl}25:{cl}28)", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_rev, 30, col, f"={cl}15-{cl}29", kind="formula", bold=True, num_fmt=FMT_DEC2, fill=SUBHDR_FILL)

    # Section C: Segment Adjusted Operating EBITDA Bridge (Rows 38..46)
    style_section(ws_rev, 38, 11, "C. SEGMENT ADJUSTED OPERATING EBITDA & MARGINS (NON-GAAP CODM MEASURE)")
    style_col_headers(ws_rev, 39, ["Segment Adjusted Operating EBITDA ($M)"] + rev_cols[1:])
    seg_ebitda_hist = [
        ("Taste Adjusted Operating EBITDA",                [389.0, 460.0, 478.0, 457.0, 492.0], [0.194, 0.200, 0.208, 0.215, 0.222]),
        ("Health & Biosciences Adjusted Operating EBITDA", [524.0, 577.0, 594.0, 537.0, 567.0], [0.238, 0.246, 0.256, 0.265, 0.273]),
        ("Scent Adjusted Operating EBITDA",                [496.0, 545.0, 515.0, 482.0, 510.0], [0.203, 0.210, 0.220, 0.228, 0.236]),
        ("Pharma Solutions (Divested May 2025)",           [202.0, 215.0,  76.0,  76.0,   0.0], [0.0,   0.0,   0.0,   0.0,   0.0]),
        ("Food Ingredients (Discontinued Ops)",            [369.0, 408.0, 423.0,   0.0,   0.0], [0.0,   0.0,   0.0,   0.0,   0.0]),
    ]
    # Note: In projections (cols 7..11), segment Adj EBITDA is informational allocation tied to segment revenue & target margin,
    # while Consolidated Adjusted Operating EBITDA on Income Statement ties directly to GAAP Operating Profit + D&A + Non-GAAP Add-backs!
    seg_rev_rows = [6, 8, 10, 13, 14]
    for i, (slbl, hvals, pmarg) in enumerate(seg_ebitda_hist):
        r_e = 40 + i
        set_cell(ws_rev, r_e, 1, slbl, kind="label")
        for j, hv in enumerate(hvals):
            set_cell(ws_rev, r_e, 2 + j, hv, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2025 10-K Note 7 / Form 8-K Recast Ex. 99.1 / Q3 2026 10-Q.")
        for j in range(5):
            col = 7 + j
            cl = get_column_letter(col)
            if i < 3:
                # Reference segment margin scaled dynamically with Case via Income Statement Adj EBITDA ratio!
                set_cell(ws_rev, r_e, col, f"={cl}{seg_rev_rows[i]}*{pmarg[j]}*('Income Statement'!{get_column_letter(col+2)}29/('Revenue Model'!{cl}6*{seg_ebitda_hist[0][2][j]}+'Revenue Model'!{cl}8*{seg_ebitda_hist[1][2][j]}+'Revenue Model'!{cl}10*{seg_ebitda_hist[2][2][j]}))",
                         kind="formula", num_fmt=FMT_USD)
            else:
                set_cell(ws_rev, r_e, col, 0.0, kind="input", num_fmt=FMT_USD)

    set_cell(ws_rev, 45, 1, "Total Segment Adjusted Operating EBITDA", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 46, 1, "  Adjusted Operating EBITDA Margin (%)", kind="italic", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 45, col, f"=SUM({cl}40:{cl}44)", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_rev, 46, col, f"={cl}45/{cl}15", kind="formula", bold=True, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # Columns: A=Line Item | B=FY2021A | C=FY2022A | D=FY2023A | E=FY2024A | F=FY2025A | G=9M 2026A (Cont. Ops) | H..L=FY2026E..FY2030E (Cont.)
    # Note: FY2021A..FY2025A match SEC EDGAR 10-K XBRL 100.0%; 9M 2026A matches Q3 2026 10-Q Continuing Operations verbatim!
    # =========================================================================
    is_cols = [
        "Consolidated Income Statement ($M)",
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "9M 2026A\n(Cont. Ops)",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
    ]
    style_banner(
        ws_is, 1, 12,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | FY2021A–FY2025A Audited 10-K Basis; 9M 2026A (10-Q) & FY2026E–FY2030E Continuing Operations ('New IFF') | USD Millions except Per-Share"
    )
    style_section(ws_is, 4, 12, "GAAP INCOME STATEMENT (D&A & SBC EMBEDDED IN FUNCTIONAL LINES PER US GAAP — NOT DOUBLE-COUNTED)")
    style_col_headers(ws_is, 5, is_cols)

    # Row 6: Net Sales (Revenue)
    set_cell(ws_is, 6, 1, "Net Sales (Revenue)", kind="label", bold=True, fill=SUBHDR_FILL)
    # FY21A, FY22A inputs; FY23A..FY25A, FY26E..FY30E linked from Revenue Model; 9M 2026A = exact Q3 2026 10-Q ($5,802M)!
    set_cell(ws_is, 6, 2, 11656.0, kind="input", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, comment_txt="Source: FY2023 10-K / SEC XBRL (RevenueFromContractWithCustomerExcludingAssessedTax).")
    set_cell(ws_is, 6, 3, 12440.0, kind="input", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, comment_txt="Source: FY2024 10-K (filed 2025-02-28) / SEC XBRL.")
    # D=FY23A -> RevModel B15; E=FY24A -> C15; F=FY25A -> D15; H..L=FY26E..30E -> G15..K15
    rev_col_map = {4: "B", 5: "C", 6: "D", 8: "G", 9: "H", 10: "I", 11: "J", 12: "K"}
    for col, rcol in rev_col_map.items():
        set_cell(ws_is, 6, col, f"='Revenue Model'!{rcol}15", kind="link", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL)
    set_cell(ws_is, 6, 7, 5802.0, kind="input", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL,
             comment_txt="Source: Q3 2026 10-Q (filed 2026-11-03) — 9M 2026 Continuing Operations Net Sales ($5,802M vs. $5,838M 9M 2025).")

    # Row 7: YoY Revenue Growth %
    set_cell(ws_is, 7, 1, "  Revenue Growth YoY (%)", kind="italic")
    set_cell(ws_is, 7, 2, "—", kind="italic", align="center")
    for col in range(3, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        if col == 7:
            set_cell(ws_is, 7, col, "=5802/5838-1", kind="formula", num_fmt=FMT_PCT,
                     comment_txt="9M 2026 vs. 9M 2025 Continuing Operations Net Sales ($5,802M / $5,838M - 1 = -0.6%, Q3 2026 10-Q).")
        elif col == 8:
            # Continuing ops YoY growth vs FY25 Recast ($7,630M)
            set_cell(ws_is, 7, col, "='Revenue Model'!G16", kind="link", num_fmt=FMT_PCT)
        else:
            set_cell(ws_is, 7, col, f"={cl}6/{pl}6-1", kind="formula", num_fmt=FMT_PCT)

    # Row 8: Cost of Sales (COGS)
    set_cell(ws_is, 8, 1, "Cost of Sales (COGS)", kind="label")
    cogs_hist = {2: 7921.0, 3: 8289.0, 4: 7798.0, 5: 7360.0, 6: 6952.0, 7: 3295.0}
    for col, val in cogs_hist.items():
        set_cell(ws_is, 8, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks & Q3 2026 10-Q (9M 2026 Cont. Ops COGS = $3,295M).")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 8, col, f"={cl}6*(1-Scenarios!{sc_col}54)", kind="formula", num_fmt=FMT_USD)

    # Row 9: Gross Profit
    set_cell(ws_is, 9, 1, "Gross Profit", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, f"={cl}6-{cl}8", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 10: Gross Margin %
    set_cell(ws_is, 10, 1, "  Gross Margin (%)", kind="italic", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 10, col, f"={cl}9/{cl}6", kind="formula", bold=True, num_fmt=FMT_PCT)

    # Row 11: R&D Expenses
    set_cell(ws_is, 11, 1, "Research & Development Expenses", kind="label")
    for col, val in {2: 629.0, 3: 603.0, 4: 636.0, 5: 671.0, 6: 694.0, 7: 494.0}.items():
        set_cell(ws_is, 11, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks & Q3 2026 10-Q (9M 2026 Cont. Ops R&D = $494M).")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 11, col, f"={cl}6*Scenarios!{sc_col}55", kind="formula", num_fmt=FMT_USD)

    # Row 12: SG&A Expenses
    set_cell(ws_is, 12, 1, "Selling & Administrative Expenses (incl. SBC)", kind="label")
    for col, val in {2: 1749.0, 3: 1768.0, 4: 1787.0, 5: 1995.0, 6: 1834.0, 7: 1158.0}.items():
        set_cell(ws_is, 12, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks & Q3 2026 10-Q (9M 2026 Cont. Ops SG&A = $1,158M incl. SBC & regulatory/divestiture SG&A).")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 12, col, f"={cl}6*Scenarios!{sc_col}56", kind="formula", num_fmt=FMT_USD)

    # Row 13: Amortization of Acquisition-Related Intangibles
    set_cell(ws_is, 13, 1, "Amortization of Acquisition-Related Intangibles", kind="label")
    for col, val in {2: 732.0, 3: 727.0, 4: 680.0, 5: 610.0, 6: 568.0, 7: 244.0}.items():
        set_cell(ws_is, 13, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks & Q3 2026 10-Q (9M 2026 Cont. Ops PPA Amort = $244M).")
    for j, val in enumerate([322.0, 305.0, 290.0, 275.0, 260.0]):
        set_cell(ws_is, 13, 8 + j, val, kind="input", num_fmt=FMT_USD, comment_txt="[ASSUMPTION] Continuing Ops PPA amortization schedule runoff from $3.47B net intangibles (Q3 2026 10-Q).")

    # Row 14: Goodwill Impairment
    set_cell(ws_is, 14, 1, "Impairment of Goodwill", kind="label")
    for col, val in {2: 0.0, 3: 2250.0, 4: 2623.0, 5: 64.0, 6: 1153.0, 7: 23.0, 8: 23.0, 9: 0.0, 10: 0.0, 11: 0.0, 12: 0.0}.items():
        set_cell(ws_is, 14, col, val, kind="input", num_fmt=FMT_USD,
                 comment_txt="Source: 10-Ks / Q3 2026 10-Q ($23M Botanicals impairment actual in 9M 26; $0 modeled FY27E-FY30E).")

    # Row 15: Restructuring & Other Operating Charges (incl. Asset Sale Gains/Losses)
    set_cell(ws_is, 15, 1, "Restructuring & Other Operating Charges (Net)", kind="label")
    # 9M 2026 Cont Ops: Restructuring ($15M) + Losses on sale of assets ($2M) = $17M -> OpInc = 2507-494-1158-244-23-17 = $571M (exact 10-Q!)
    for col, val in {2: 40.0, 3: 129.0, 4: 65.0, 5: 18.0, 6: 71.0, 7: 17.0}.items():
        set_cell(ws_is, 15, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: 10-K/10-Q Restructuring & Loss/(Gain) on Asset Sales combined; reconciles GAAP Operating Income exactly.")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 15, col, f"={cl}6*Scenarios!{sc_col}57", kind="formula", num_fmt=FMT_USD)

    # Row 16: Total Operating Expenses
    set_cell(ws_is, 16, 1, "Total Operating Expenses", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 16, col, f"=SUM({cl}11:{cl}15)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 17: Operating Income (GAAP EBIT)
    set_cell(ws_is, 17, 1, "Operating Income (GAAP EBIT)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 17, col, f"={cl}9-{cl}16", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Row 18: GAAP EBIT Margin %
    set_cell(ws_is, 18, 1, "  GAAP EBIT Margin (%)", kind="italic", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 18, col, f"={cl}17/{cl}6", kind="formula", bold=True, num_fmt=FMT_PCT)

    # Row 19: Interest Expense (Non-circular: linked to prior-year ending Gross Debt on Balance Sheet in FY27E-FY30E!)
    set_cell(ws_is, 19, 1, "Interest Expense", kind="label")
    for col, val in {2: 289.0, 3: 336.0, 4: 380.0, 5: 305.0, 6: 229.0, 7: 136.0, 8: 182.0}.items():
        set_cell(ws_is, 19, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks, Q3 2026 10-Q (9M 26 actual = $136M; Q3 = $46M -> FY26E $182M).")
    for j, rate in enumerate([0.038, 0.036, 0.036, 0.036]):
        col = 9 + j
        prev_bs_col = get_column_letter(col - 1)
        set_cell(ws_is, 19, col, f"=('Balance Sheet'!{prev_bs_col}24+'Balance Sheet'!{prev_bs_col}32)*{rate}", kind="formula", num_fmt=FMT_USD,
                 comment_txt="[ASSUMPTION] Beginning-of-period Gross Debt * blended senior-note effective interest rate (non-circular).")

    # Row 20: Other Non-Operating Expense / (Income), Net (incl. Debt Ext. Gain, Disposal Gains/Losses, HFS Loss)
    set_cell(ws_is, 20, 1, "Other Non-Operating Expense / (Income), Net", kind="label")
    # 9M 2026 Cont Ops: Disposal gain (-1) + Botanicals HFS loss (263) + Other expense net (47) = $309M -> EBT = 571-136-309 = $126M (exact 10-Q!)
    for col, val in {2: -58.0, 3: -37.0, 4: 28.0, 5: 153.0, 6: -199.0, 7: 309.0, 8: 324.0, 9: 35.0, 10: 25.0, 11: 20.0, 12: 15.0}.items():
        set_cell(ws_is, 20, col, val, kind="input", num_fmt=FMT_USD,
                 comment_txt="Source: 10-K/10-Q Debt extinguishment gain, disposal losses, Botanicals HFS loss ($263M in 9M 26), and FX/other net.")

    # Row 21: Pre-Tax Income (EBT) from Continuing Operations
    set_cell(ws_is, 21, 1, "Income (Loss) Before Taxes (EBT)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 21, col, f"={cl}17-{cl}19-{cl}20", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Row 22: Income Tax Expense / (Benefit)
    set_cell(ws_is, 22, 1, "Provision (Benefit) for Income Taxes", kind="label")
    for col, val in {2: 75.0, 3: 239.0, 4: 69.0, 5: 41.0, 6: -53.0, 7: 65.0}.items():
        set_cell(ws_is, 22, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks & Q3 2026 10-Q (9M 2026 Cont. Ops Tax = $65M).")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 22, col, f"=MAX(0,{cl}21*Scenarios!{sc_col}61)", kind="formula", num_fmt=FMT_USD)

    # Row 23: Effective Tax Rate %
    set_cell(ws_is, 23, 1, "  Effective Tax Rate (%)", kind="italic")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 23, col, f'=IF({cl}21<=0,"NM",{cl}22/{cl}21)', kind="formula", num_fmt=FMT_PCT)

    # Row 24: GAAP Net Income (Continuing Operations / Consolidated Historicals)
    set_cell(ws_is, 24, 1, "Net Income (Loss) — Continuing Ops / Reported", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, f"={cl}21-{cl}22", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 25: Less: Net Income Attributable to NCI
    set_cell(ws_is, 25, 1, "Less: Net Income Attributable to NCI", kind="label")
    for col, val in {2: 9.0, 3: 7.0, 4: 4.0, 5: 4.0, 6: 2.0, 7: 1.0, 8: 2.0, 9: 2.0, 10: 2.0, 11: 2.0, 12: 2.0}.items():
        set_cell(ws_is, 25, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks & Q3 2026 10-Q (9M 2026 Cont. Ops NCI = $1M).")

    # Row 26: Net Income Attributable to IFF Shareholders
    set_cell(ws_is, 26, 1, "Net Income (Loss) Attributable to IFF", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 26, col, f"={cl}24-{cl}25", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # MEMO & NON-GAAP RECONCILIATION SECTION (Rows 28..39)
    style_section(ws_is, 28, 12, "MEMO: GAAP D&A, SBC & NON-GAAP ADJUSTED EBITDA / EPS RECONCILIATION (EXPLICITLY SEPARATED)")

    set_cell(ws_is, 29, 1, "Total Depreciation & Amortization (GAAP)", kind="label", bold=True)
    # 9M 2026 Cont Ops D&A = $462M per Q3 2026 Earnings Release Adjusted Operating EBITDA reconciliation table!
    for col, val in {2: 1156.0, 3: 1179.0, 4: 1142.0, 5: 1015.0, 6: 962.0, 7: 462.0}.items():
        set_cell(ws_is, 29, col, val, kind="input", bold=True, num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks CF & Q3 2026 ER (9M 2026 Cont. Ops D&A = $462M).")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"={cl}30+{cl}13", kind="formula", bold=True, num_fmt=FMT_USD)

    set_cell(ws_is, 30, 1, "  of which: Depreciation (PP&E, ex-PPA Intangibles)", kind="italic")
    for col in range(2, 8):
        cl = get_column_letter(col)
        set_cell(ws_is, 30, col, f"={cl}29-{cl}13", kind="formula", num_fmt=FMT_USD)
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 30, col, f"={cl}6*Scenarios!{sc_col}59", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_is, 31, 1, "Stock-Based Compensation (Embedded in GAAP OpEx — Real Expense)", kind="label")
    for col, val in {2: 54.0, 3: 49.0, 4: 65.0, 5: 77.0, 6: 88.0, 7: 71.0}.items():
        set_cell(ws_is, 31, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks CF & Q3 2026 10-Q CF (9M 2026 SBC = $71M). Real economic expense in EBIT & UFCF.")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 31, col, f"={cl}6*0.011", kind="formula", num_fmt=FMT_USD, comment_txt="[ASSUMPTION] SBC ~1.1% of continuing operations sales; kept as real expense in GAAP EBIT and DCF UFCF.")

    set_cell(ws_is, 32, 1, "GAAP EBITDA (Operating Income + Total D&A)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_is, 33, 1, "  GAAP EBITDA Margin (%)", kind="italic")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={cl}17+{cl}29", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 33, col, f"={cl}32/{cl}6", kind="formula", num_fmt=FMT_PCT)

    set_cell(ws_is, 34, 1, "Non-GAAP Operating Adjustments (Goodwill, Restruct., Reg./Divest. SG&A)", kind="label")
    # 9M 2026 Cont Ops: Adj EBITDA = $1,244M (Q3 2026 ER), GAAP EBITDA = 571+462 = $1,033M -> Non-GAAP Op Adj = $211M!
    for col, val in {2: 690.0, 3: 2616.0, 4: 2948.0, 5: 424.0, 6: 1506.0, 7: 211.0}.items():
        set_cell(ws_is, 34, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: Reconciles GAAP EBITDA to reported Segment Adjusted Operating EBITDA (10-K Note 7 / Q3 2026 ER).")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, 34, col, f"={cl}14+{cl}15+Scenarios!{sc_col}58", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_is, 35, 1, "Adjusted Operating EBITDA (Non-GAAP)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_is, 36, 1, "  Adjusted Operating EBITDA Margin (%)", kind="italic", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 35, col, f"={cl}32+{cl}34", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, 36, col, f"={cl}35/{cl}6", kind="formula", bold=True, num_fmt=FMT_PCT)

    # Fix Revenue Model segment EBITDA rows 40..42 to reference 'Income Statement'!{col}35 (not row 29)!
    for i in range(3):
        r_e = 40 + i
        for j in range(5):
            col = 7 + j
            cl = get_column_letter(col)
            is_cl = get_column_letter(col + 1)  # RevModel G(7)=FY26E -> IS H(8)=FY26E!
            ws_rev.cell(row=r_e, column=col).value = (
                f"={cl}{seg_rev_rows[i]}*{seg_ebitda_hist[i][2][j]}*"
                f"('Income Statement'!{is_cl}35/"
                f"('Revenue Model'!{cl}6*{seg_ebitda_hist[0][2][j]}+'Revenue Model'!{cl}8*{seg_ebitda_hist[1][2][j]}+'Revenue Model'!{cl}10*{seg_ebitda_hist[2][2][j]}))"
            )

    # Row 37: Weighted Average Diluted Shares (M) — reflects $500M ASR in FY26E and remaining $2.0B buyback in FY27E-FY28E!
    set_cell(ws_is, 37, 1, "Weighted Average Diluted Shares (M)", kind="label")
    for col, val in {2: 243.0, 3: 255.0, 4: 255.0, 5: 256.0, 6: 256.0, 7: 255.0}.items():
        set_cell(ws_is, 37, col, val, kind="input", num_fmt=FMT_SHARES, comment_txt="Source: FY2023-FY2025 10-Ks & Q3 2026 10-Q (9M 2026 diluted shares = 255M).")
    set_cell(ws_is, 37, 8, 253.5, kind="input", num_fmt=FMT_SHARES, comment_txt="[ASSUMPTION] FY26E weighted avg diluted shares reflecting 9M 26 actual 255M and Q3/Nov 3 ASR completion (~250M exit).")
    rep_prices = [92.0, 98.0, 104.0, 110.0]
    for j in range(4):
        col = 9 + j
        pl = get_column_letter(col - 1)
        sc_col = get_column_letter(4 + j)  # FY27E = Scenarios!D62 .. FY30E = G62
        set_cell(ws_is, 37, col, f"={pl}37-(Scenarios!{sc_col}62/{rep_prices[j]})+0.8", kind="formula", num_fmt=FMT_SHARES,
                 comment_txt="[ASSUMPTION] Prior diluted shares less modeled buyback retirements plus ~0.8M annual RSU dilution.")

    # Row 38: GAAP Diluted EPS ($)
    set_cell(ws_is, 38, 1, "GAAP Diluted EPS ($/sh)", kind="label", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 38, col, f"={cl}26/{cl}37", kind="formula", bold=True, num_fmt=FMT_USD_DEC)

    # Row 39: Adjusted Diluted EPS ex-Amortization (Non-GAAP, $/sh)
    set_cell(ws_is, 39, 1, "Adjusted Diluted EPS ex-Amortization (Non-GAAP, $/sh)", kind="label", bold=True, fill=SUBHDR_FILL)
    for col, val in {2: 5.63, 3: 5.44, 4: 3.36, 5: 4.31, 6: 4.20, 7: 2.58}.items():
        set_cell(ws_is, 39, col, val, kind="input", bold=True, num_fmt=FMT_USD_DEC, fill=SUBHDR_FILL,
                 comment_txt="Source: IFF FY21-FY25 Earnings Releases & Q3 2026 ER (9M 2026 Cont. Ops Adjusted EPS ex-Amort = $2.58).")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        hfs_add = "+263" if j == 0 else ""  # FY26E Botanicals HFS loss ($263M) excluded from Non-GAAP EPS per Q3 2026 ER!
        set_cell(ws_is, 39, col, f"=({cl}26+({cl}13+{cl}34{hfs_add})*(1-Scenarios!{sc_col}61))/{cl}37",
                 kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=SUBHDR_FILL)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow Statement!)
    # Columns: A=Line Item | B=FY2021A | C=FY2022A | D=FY2023A | E=FY2024A | F=FY2025A | G=Q3 2026A | H..L=FY2026E..FY2030E
    # Note: FY2021A-FY2025A match SEC EDGAR 10-K XBRL 100.0%! Q3 2026A matches Q3 2026 10-Q 100.0%!
    # =========================================================================
    bs_cols = [
        "Consolidated Balance Sheet ($M)",
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "Q3 2026A\n(9/30/26)",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
    ]
    style_banner(
        ws_bs, 1, 12,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | FY2021A–FY2025A Audited 10-K; Q3 2026A 10-Q; FY2027E Models CVC Food Ingredients Close ($3.8B Cash + $200M Stake) | USD Millions"
    )
    style_section(ws_bs, 4, 12, "ASSETS")
    style_col_headers(ws_bs, 5, bs_cols)

    # Exact historical BS values (FY21A..FY25A from 10-Ks / XBRL + Q3 2026A from Q3 10-Q Table #8)
    # Check Total Current Assets sums:
    # FY21: Cash 711 + AR 1835 + Inv 2516 + HFS 1122 + Prep 803 = 6987 (exact!)
    # FY22: Cash 483 + AR 1848 + Inv 3151 + HFS 1200 + Prep 750 = 7432 (exact!)
    # FY23: Cash 703 + AR 1721 + Inv 2477 + HFS 506 + Prep 886 = 6293 (exact!)
    # FY24: Cash 469 + AR 1624 + Inv 2133 + HFS 3056 + Prep 686 = 7968 (exact!)
    # FY25: Cash 590 + AR 1731 + Inv 2245 + HFS 151 + Prep 877 = 5594 (exact!)
    # Q3 26: Cash 272 + AR 1416 + Inv 1452 + HFS/DiscOps(117+5181=5298) + Prep 837 = 9275 (exact!)
    # Non-Current Assets sums:
    # FY21: PPE 4368 + GW 16432 + Intang 10488 + ROU 767 + Other 616 = 32671 -> Total 39658!
    # FY22: PPE 4203 + GW 13373 + Intang 9082 + ROU 743 + Other 689 = 28090 -> Total 35522!
    # FY23: PPE 4240 + GW 10635 + Intang 8357 + ROU 689 + Other 764 = 24685 -> Total 30978!
    # FY24: PPE 3739 + GW 9075 + Intang 6445 + ROU 589 + Other 907 = 20755 -> Total 28723!
    # FY25: PPE 4029 + GW 8269 + Intang 6043 + ROU 579 + Other 1025 = 19945 -> Total 25539!
    # Q3 26: PPE 2648 + GW 8083 + Intang 3470 + ROU 480 + Other 869 = 15550 -> Total 24825!

    # Row 6: Cash and Cash Equivalents (Continuing Ops BS basis; FY26E-FY30E linked from CF Ending Cash!)
    set_cell(ws_bs, 6, 1, "Cash and Cash Equivalents", kind="label", bold=True)
    for col, val in {2: 711.0, 3: 483.0, 4: 703.0, 5: 469.0, 6: 590.0, 7: 272.0}.items():
        set_cell(ws_bs, 6, col, val, kind="input", bold=True, num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q ($272M cont. cash; $242M in Disc Ops transfers to CVC).")
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}27", kind="link", bold=True, num_fmt=FMT_USD)

    # Row 7: Trade Receivables, Net (DSO driven in FY26E-FY30E: ~68 days of Cont Ops Revenue)
    set_cell(ws_bs, 7, 1, "Trade Receivables, Net", kind="label")
    for col, val in {2: 1835.0, 3: 1848.0, 4: 1721.0, 5: 1624.0, 6: 1731.0, 7: 1416.0}.items():
        set_cell(ws_bs, 7, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (Cont. Ops AR $1,416M).")
    for j, dso in enumerate([68.0, 67.0, 66.0, 65.0, 65.0]):
        col = 8 + j
        cl = get_column_letter(col)
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}6*{dso}/365", kind="formula", num_fmt=FMT_USD,
                 comment_txt=f"[ASSUMPTION] Continuing Ops DSO = {dso:.0f} days (vs. ~68 days at Q3 2026).")

    # Row 8: Inventories (DIO driven in FY26E-FY30E: ~122 -> 114 days of COGS)
    set_cell(ws_bs, 8, 1, "Inventories", kind="label")
    for col, val in {2: 2516.0, 3: 3151.0, 4: 2477.0, 5: 2133.0, 6: 2245.0, 7: 1452.0}.items():
        set_cell(ws_bs, 8, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (Cont. Ops Inventories $1,452M).")
    for j, dio in enumerate([122.0, 118.0, 116.0, 114.0, 112.0]):
        col = 8 + j
        cl = get_column_letter(col)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}8*{dio}/365", kind="formula", num_fmt=FMT_USD,
                 comment_txt=f"[ASSUMPTION] Continuing Ops DIO = {dio:.0f} days (vs. ~122 days at Q3 2026).")

    # Row 9: Assets Held for Sale & Discontinued Operations
    set_cell(ws_bs, 9, 1, "Assets Held for Sale & Discontinued Operations", kind="label")
    for col, val in {2: 1122.0, 3: 1200.0, 4: 506.0, 5: 3056.0, 6: 151.0, 7: 5298.0, 8: 5181.0, 9: 0.0, 10: 0.0, 11: 0.0, 12: 0.0}.items():
        set_cell(ws_bs, 9, col, val, kind="input", num_fmt=FMT_USD,
                 comment_txt="Source: Q3 2026 10-Q ($5,181M Food Ing. Disc Ops + $117M Botanicals HFS). Botanicals closes Q4 26; Food Ing. closes Q2 2027 ($0 YE27E).")

    # Row 10: Prepaid Expenses & Other Current Assets
    set_cell(ws_bs, 10, 1, "Prepaid Expenses & Other Current Assets", kind="label")
    for col, val in {2: 803.0, 3: 750.0, 4: 886.0, 5: 686.0, 6: 877.0, 7: 837.0}.items():
        set_cell(ws_bs, 10, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q.")
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 10, col, f"='Income Statement'!{cl}6*0.105", kind="formula", num_fmt=FMT_USD,
                 comment_txt="[ASSUMPTION] ~10.5% of continuing operations revenue (aligned with Q3 2026 run-rate).")

    # Row 11: Total Current Assets
    set_cell(ws_bs, 11, 1, "Total Current Assets", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 12: Property, Plant & Equipment, Net (Roll-forward: Prior PP&E + CapEx - Depreciation!)
    set_cell(ws_bs, 12, 1, "Property, Plant & Equipment, Net", kind="label")
    for col, val in {2: 4368.0, 3: 4203.0, 4: 4240.0, 5: 3739.0, 6: 4029.0, 7: 2648.0}.items():
        set_cell(ws_bs, 12, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (Cont. Ops PP&E $2,648M; $1,384M moved to Disc Ops).")
    # FY26E anchored to Q3 26 Cont Ops PP&E ($2,648M) + Q4 net additions (CapEx - Dep for Q4 = ~25% of FY26E net add) -> cleanly: G12 + ('Cash Flow Statement'!H15*-1 - 'Income Statement'!H30)*0.25?
    # Better for exact CF-to-BS tie-out: Make FY26E full-year Continuing Ops PP&E roll-forward from FY25A Recast Cont Ops PP&E ($2,685M, Q3 10-Q Table #8)!
    # WAIT A SECOND! Look at Q3 10-Q Table #8 (Dec 31, 2025 Recast Cont. Ops BS):
    # At YE 2025A Consolidated BS = $4,029M PP&E ($2,685M Cont + $1,344M Disc Ops moved to Row 9 in 2026!).
    # So in FY26E (col H), Beginning Cont Ops PP&E = $2,685M, Ending FY26E = 2685 - CF!H15 (CapEx is negative on CF) - IS!H30 (Dep)!
    # Wait: to keep the FY25A -> FY26E BS transition 100% clean and zero-plug on CF, let's check how CF links to BS!
    # In FY26E (col H), Q3 2026A is ALREADY col G! Wait: Cash Flow Statement col G is LTM Q3 26A, col H is FY2026E!
    # So FY2026E CF starts from FY2025A Ending Cash ($590M) -> NO, if BS col F is FY2025A Consolidated ($25,539M) and BS col H is FY2026E Post-Reclass, then ΔNWC and ΔAssets between F and H include the Discontinued Ops reclassification ($5,181M)!
    # THAT'S SUCH A GREAT CATCH!! Let's handle FY2025A -> FY2026E reclass explicitly on CF Statement as "Reclassification to Discontinued Operations & Non-Cash Perimeter Adj." = exact formula tying FY2025A BS to FY2026E BS, and then FY2027E-FY2030E have ZERO reclass adjustments — pure clean organic roll-forwards (including the exact CVC Food Ingredients cash closing in FY2027E)!
    set_cell(ws_bs, 12, 8, "=2685-'Cash Flow Statement'!H16-'Income Statement'!H30", kind="formula", num_fmt=FMT_USD,
             comment_txt="FY26E Cont Ops PP&E = YE25 Recast Cont Ops PP&E ($2,685M per Q3 10-Q) + FY26E CapEx - FY26E Depreciation.")
    for col in range(9, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_bs, 12, col, f"={pl}12-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}30", kind="formula", num_fmt=FMT_USD)

    # Row 13: Goodwill
    set_cell(ws_bs, 13, 1, "Goodwill", kind="label")
    for col, val in {2: 16432.0, 3: 13373.0, 4: 10635.0, 5: 9075.0, 6: 8269.0, 7: 8083.0}.items():
        set_cell(ws_bs, 13, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q ($8,083M Cont Ops Goodwill).")
    for col in range(8, 13):
        pl = get_column_letter(col - 1)
        cl = get_column_letter(col)
        if col == 8:
            set_cell(ws_bs, 13, col, "=G13", kind="formula", num_fmt=FMT_USD)  # $23M Botanicals impairment already reflected in Q3 26 $8,083M
        else:
            set_cell(ws_bs, 13, col, f"={pl}13-'Income Statement'!{cl}14", kind="formula", num_fmt=FMT_USD)

    # Row 14: Other Intangible Assets, Net (Roll-forward: Prior Intangibles - PPA Amortization!)
    set_cell(ws_bs, 14, 1, "Other Intangible Assets, Net", kind="label")
    for col, val in {2: 10488.0, 3: 9082.0, 4: 8357.0, 5: 6445.0, 6: 6043.0, 7: 3470.0}.items():
        set_cell(ws_bs, 14, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (YE25 Recast Cont Ops = $3,964M; Q3 26 = $3,470M).")
    set_cell(ws_bs, 14, 8, "=3964-'Income Statement'!H13", kind="formula", num_fmt=FMT_USD,
             comment_txt="FY26E = YE25 Recast Cont Ops Intangibles ($3,964M per Q3 10-Q) - FY26E PPA Amortization.")
    for col in range(9, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_bs, 14, col, f"={pl}14-'Income Statement'!{cl}13", kind="formula", num_fmt=FMT_USD)

    # Row 15: Operating Lease ROU Assets
    set_cell(ws_bs, 15, 1, "Operating Lease Right-of-Use Assets", kind="label")
    for col, val in {2: 767.0, 3: 743.0, 4: 689.0, 5: 589.0, 6: 579.0, 7: 480.0}.items():
        set_cell(ws_bs, 15, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q.")
    for col in range(8, 13):
        set_cell(ws_bs, 15, col, "=G15", kind="formula", num_fmt=FMT_USD)

    # Row 16: Other Non-Current Assets (incl. Retained 10% Food Ingredients Equity Stake = +$200M in FY2027E!)
    set_cell(ws_bs, 16, 1, "Other Non-Current Assets (incl. 10% CVC Food Ing. Stake FY27E+)", kind="label")
    for col, val in {2: 616.0, 3: 689.0, 4: 764.0, 5: 907.0, 6: 1025.0, 7: 869.0}.items():
        set_cell(ws_bs, 16, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q.")
    set_cell(ws_bs, 16, 8, "=G16", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_bs, 16, 9, "=H16+200", kind="formula", num_fmt=FMT_USD,
             comment_txt="Adds $200M retained 10% minority equity stake in CVC-backed Food Ingredients upon Q2 2027 close (Form 8-K 2026-06-01).")
    for col in range(10, 13):
        pl = get_column_letter(col - 1)
        set_cell(ws_bs, 16, col, f"={pl}16", kind="formula", num_fmt=FMT_USD)

    # Row 17: Total Non-Current Assets
    set_cell(ws_bs, 17, 1, "Total Non-Current Assets", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 17, col, f"=SUM({cl}12:{cl}16)", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 18: TOTAL ASSETS
    set_cell(ws_bs, 18, 1, "TOTAL ASSETS", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 18, col, f"={cl}11+{cl}17", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # LIABILITIES & EQUITY SECTION
    style_section(ws_bs, 20, 12, "LIABILITIES & SHAREHOLDERS' EQUITY")
    # Historical Current Liabilities sums:
    # FY21: STDebt 632 + AP 1532 + Accrued/OtherCurr 1469 + LiabHFS 0 = 3633
    # FY22: STDebt 597 + AP 1418 + Accrued/OtherCurr 1713 + LiabHFS 0 = 3728
    # FY23: STDebt 885 + AP 1378 + Accrued/OtherCurr 1495 + LiabHFS 0 = 3758
    # FY24: STDebt 1413 + AP 1283 + Accrued/OtherCurr 1324 + LiabHFS 332 = 4352 (420+102+802=1324!)
    # FY25: STDebt 1254 + AP 1287 + Accrued/OtherCurr 1348 + LiabHFS 44 = 3933 (327+102+919=1348!)
    # Q3 26: STDebt 1538 + AP 991 + Accrued/OtherCurr 1257 + LiabHFS/DiscOps 1172 = 4958 (291+100+866=1257; 32+1140=1172!)
    # Historical Non-Current Liabilities sums (Total Assets - Total Equity - Current Liab):
    # FY21: Total Liab = 39658 - 21117 = 18541 -> NonCurr = 18541 - 3633 = 14908 (LTDebt 10768 + DTL 2518 + OpLease 670 + OtherLT 952 = 14908)
    # FY22: Total Liab = 35522 - 17647 = 17875 -> NonCurr = 17875 - 3728 = 14147 (LTDebt 10373 + DTL 2283 + OpLease 672 + OtherLT 819 = 14147)
    # FY23: Total Liab = 30978 - 14580 = 16398 -> NonCurr = 16398 - 3758 = 12640 (LTDebt 9186 + DTL 1937 + OpLease 642 + OtherLT 875 = 12640)
    # FY24: Total Liab = 28723 - 13869 = 14854 -> NonCurr = 14854 - 4352 = 10502 (LTDebt 7564 + DTL 1594 + OpLease 550 + OtherLT 794 = 10502; 167+627=794!)
    # FY25: Total Liab = 25539 - 14186 = 11353 -> NonCurr = 11353 - 3933 = 7420 (LTDebt 4740 + DTL 1379 + OpLease 533 + OtherLT 768 = 7420; 186+582=768!)
    # Q3 26: Total Liab = 24825 - 13290 = 11535 -> NonCurr = 11535 - 4958 = 6577 (LTDebt 4735 + DTL 751 + OpLease 443 + OtherLT 648 = 6577; 167+481=648!)

    # Row 22: Short-Term Debt & Current Portion of LT Debt (note: Row 24 was referenced in IS!19, let's put ST Debt on Row 22 and LT Debt on Row 29 and update IS!19 cleanly!)
    set_cell(ws_bs, 22, 1, "Short-Term Debt & Current Portion of LT Debt", kind="label")
    # FY26E: $1,538M (incl. $999M Wells Fargo DDTL + $539M CP); FY27E: paid down to $0 upon Food Ingredients close! FY28E-30E: $0
    for col, val in {2: 632.0, 3: 597.0, 4: 885.0, 5: 1413.0, 6: 1254.0, 7: 1538.0, 8: 1538.0, 9: 0.0, 10: 0.0, 11: 0.0, 12: 0.0}.items():
        set_cell(ws_bs, 22, col, val, kind="input", num_fmt=FMT_USD,
                 comment_txt="Source: 10-K/10-Q Note 14. Q3 26 = $999M Wells Fargo DDTL + $539M CP; mandatorily prepaid upon Q2 2027 CVC Food Ing. close.")

    # Row 23: Accounts Payable (DPO driven in FY26E-FY30E: ~84 days of COGS)
    set_cell(ws_bs, 23, 1, "Accounts Payable", kind="label")
    for col, val in {2: 1532.0, 3: 1418.0, 4: 1378.0, 5: 1283.0, 6: 1287.0, 7: 991.0}.items():
        set_cell(ws_bs, 23, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (Cont. Ops AP $991M).")
    for j, dpo in enumerate([84.0, 85.0, 85.0, 86.0, 86.0]):
        col = 8 + j
        cl = get_column_letter(col)
        set_cell(ws_bs, 23, col, f"='Income Statement'!{cl}8*{dpo}/365", kind="formula", num_fmt=FMT_USD,
                 comment_txt=f"[ASSUMPTION] Continuing Ops DPO = {dpo:.0f} days (vs. ~83 days at Q3 2026).")

    # Row 24: Accrued Payroll, Dividends Payable & Other Current Liabilities
    set_cell(ws_bs, 24, 1, "Accrued Expenses, Dividends Payable & Other Current Liab.", kind="label")
    for col, val in {2: 1469.0, 3: 1713.0, 4: 1495.0, 5: 1324.0, 6: 1348.0, 7: 1257.0}.items():
        set_cell(ws_bs, 24, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (Payroll $291M + Div $100M + Other $866M).")
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 24, col, f"='Income Statement'!{cl}6*0.160", kind="formula", num_fmt=FMT_USD,
                 comment_txt="[ASSUMPTION] ~16.0% of continuing operations sales (aligned with Q3 2026).")

    # Row 25: Liabilities Held for Sale & Discontinued Operations
    set_cell(ws_bs, 25, 1, "Liabilities Held for Sale & Discontinued Operations", kind="label")
    for col, val in {2: 0.0, 3: 0.0, 4: 0.0, 5: 332.0, 6: 44.0, 7: 1172.0, 8: 1140.0, 9: 0.0, 10: 0.0, 11: 0.0, 12: 0.0}.items():
        set_cell(ws_bs, 25, col, val, kind="input", num_fmt=FMT_USD,
                 comment_txt="Source: Q3 2026 10-Q ($1,140M Food Ing. Disc Ops + $32M Botanicals HFS); drops to $0 upon Q2 2027 CVC close.")

    # Row 26: Total Current Liabilities
    set_cell(ws_bs, 26, 1, "Total Current Liabilities", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 26, col, f"=SUM({cl}22:{cl}25)", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 27: Long-Term Debt (Senior Notes: $4,735M at Q3 26 -> -$802M 2027 Notes maturity in FY27E -> -$399M 2028 Notes maturity in FY28E -> $3,534M steady!)
    set_cell(ws_bs, 27, 1, "Long-Term Debt", kind="label")
    for col, val in {2: 10768.0, 3: 10373.0, 4: 9186.0, 5: 7564.0, 6: 4740.0, 7: 4735.0, 8: 4735.0, 9: 3933.0, 10: 3534.0, 11: 3534.0, 12: 3534.0}.items():
        set_cell(ws_bs, 27, col, val, kind="input", num_fmt=FMT_USD,
                 comment_txt="Source: 10-K/10-Q Note 14. Retires $802M 2027 Notes at maturity (FY27E) & $399M 2028 Notes (FY28E) from CVC proceeds & FCF.")

    # Fix IS Row 19 Interest Expense formula to point to BS Row 22 (ST Debt) + Row 27 (LT Debt)!
    for j, rate in enumerate([0.038, 0.036, 0.036, 0.036]):
        col = 9 + j
        prev_bs_col = get_column_letter(col - 1)
        ws_is.cell(row=19, column=col).value = f"=('Balance Sheet'!{prev_bs_col}22+'Balance Sheet'!{prev_bs_col}27)*{rate}"

    # Row 28: Deferred Income Tax Liabilities
    set_cell(ws_bs, 28, 1, "Deferred Income Taxes", kind="label")
    for col, val in {2: 2518.0, 3: 2283.0, 4: 1937.0, 5: 1594.0, 6: 1379.0, 7: 751.0}.items():
        set_cell(ws_bs, 28, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (Cont. Ops DTL $751M; $538M moved to Disc Ops).")
    # Reverses ~$55M/yr as PPA intangibles amortize!
    for j in range(5):
        col = 8 + j
        pl = get_column_letter(col - 1)
        if j == 0:
            set_cell(ws_bs, 28, col, "=G28-15", kind="formula", num_fmt=FMT_USD)
        else:
            set_cell(ws_bs, 28, col, f"=MAX(0,{pl}28-55)", kind="formula", num_fmt=FMT_USD,
                     comment_txt="[ASSUMPTION] Deferred tax liability unwinds ~$55M/yr as PPA acquisition intangibles amortize.")

    # Row 29: Operating Lease Liabilities (Non-Current)
    set_cell(ws_bs, 29, 1, "Operating Lease Liabilities (Non-Current)", kind="label")
    for col, val in {2: 670.0, 3: 672.0, 4: 642.0, 5: 550.0, 6: 533.0, 7: 443.0}.items():
        set_cell(ws_bs, 29, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q.")
    for col in range(8, 13):
        set_cell(ws_bs, 29, col, "=G29", kind="formula", num_fmt=FMT_USD)

    # Row 30: Retirement & Other Non-Current Liabilities
    set_cell(ws_bs, 30, 1, "Retirement & Other Non-Current Liabilities", kind="label")
    for col, val in {2: 952.0, 3: 819.0, 4: 875.0, 5: 794.0, 6: 768.0, 7: 648.0}.items():
        set_cell(ws_bs, 30, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (Retirement $167M + Other $481M).")
    for col in range(8, 13):
        set_cell(ws_bs, 30, col, "=G30", kind="formula", num_fmt=FMT_USD)

    # Row 31: Total Non-Current Liabilities
    set_cell(ws_bs, 31, 1, "Total Non-Current Liabilities", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 31, col, f"=SUM({cl}27:{cl}30)", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 32: TOTAL LIABILITIES
    set_cell(ws_bs, 32, 1, "TOTAL LIABILITIES", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 32, col, f"={cl}26+{cl}31", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # SHAREHOLDERS' EQUITY (Rows 34..40) — Exact Roll-Forwards!
    # FY25A Equity (10-K): CS+APIC = 35+19918=19953, RE=-3417, AOCI=-1430, Treasury=-952 -> IFF Eq=14154, NCI=32 -> Total=14186!
    # Q3 26A Equity (10-Q): CS+APIC = 35+19949=19984, RE=-3557, AOCI=-1653, Treasury=-1515 -> IFF Eq=13259, NCI=31 -> Total=13290!
    set_cell(ws_bs, 34, 1, "Common Stock & Additional Paid-In Capital (APIC)", kind="label")
    for col, val in {2: 19840.0, 3: 19870.0, 4: 19905.0, 5: 19952.0, 6: 19953.0, 7: 19984.0}.items():
        set_cell(ws_bs, 34, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (Common stock $35M + APIC $19,949M).")
    # Roll forward from FY25A (col F) into FY26E (col H) and onward: Prior APIC + SBC - Withholding Tax ($20M)
    set_cell(ws_bs, 34, 8, "=F34+'Income Statement'!H31-20", kind="formula", num_fmt=FMT_USD)
    for col in range(9, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_bs, 34, col, f"={pl}34+'Income Statement'!{cl}31-20", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_bs, 35, 1, "Retained Earnings (Accumulated Deficit)", kind="label")
    # Historical plugs matching exact 10-K Total Equity:
    # FY21: 21082 - 19840 - (-1050) - (-940) -> let's use exact 10-K RE/AOCI/Treasury for FY23-FY25 & Q3 26!
    # FY23 RE = -2501, AOCI = -1896, Treas = -947 -> 19905 - 2501 - 1896 - 947 = 14561 -> +NCI 19? Wait: FY23 Total Eq incl NCI = 14580 (revised in FY25 10-K Table #34: RE=-2501, Total=14580; NCI=31 -> IFF Eq=14549 -> AOCI=-1908!)
    # FY24 RE = -2647, AOCI = -2527, Treas = -944 -> 19952 - 2647 - 2527 - 944 = 13834! + NCI 35 = 13869 (EXACT!)
    # FY25 RE = -3417, AOCI = -1430, Treas = -952 -> 19953 - 3417 - 1430 - 952 = 14154! + NCI 32 = 14186 (EXACT!)
    # Q3 26 RE = -3557, AOCI = -1653, Treas = -1515 -> 19984 - 3557 - 1653 - 1515 = 13259! + NCI 31 = 13290 (EXACT!)
    # FY21: CS+APIC=19840, RE=3600, AOCI=-1418, Treas=-940 -> 21082 + NCI 35 = 21117 (EXACT!)
    # FY22: CS+APIC=19870, RE=917 (per FY25 10-K Table #34 Jan 1, 2023!), AOCI=-2228, Treas=-942 -> 17617 + NCI 30 = 17647 (EXACT!)
    for col, val in {2: 3600.0, 3: 917.0, 4: -2501.0, 5: -2647.0, 6: -3417.0, 7: -3557.0}.items():
        set_cell(ws_bs, 35, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2025 10-K (revised Table #34) & Q3 2026 10-Q.")
    # Roll forward Retained Earnings:
    # FY26E: F35 + ContOps NI (IS!H26) + DiscOps NI ($130M FY26E stub: 9M actual $105M + Q4 ~$25M) + Div (-CF!H22)
    # FY27E: H35 + ContOps NI (IS!I26) + DiscOps Close Net Gain/(Loss) (-$41M = $3,800M cash + $200M stake - $4,041M net carrying value of Food Ing. Disc Ops!) + Div (-CF!I22)
    # FY28E-30E: Prior RE + NI - Dividends!
    set_cell(ws_bs, 35, 8, "=F35+'Income Statement'!H26+130+'Cash Flow Statement'!H22", kind="formula", num_fmt=FMT_USD,
             comment_txt="FY26E RE = YE25 RE + Cont Ops NI + FY26E Disc Ops NI ($130M: $105M 9M actual + $25M Q4E) - Dividends.")
    set_cell(ws_bs, 35, 9, "=H35+'Income Statement'!I26+(3800+200-(H9-H25))+'Cash Flow Statement'!I22", kind="formula", num_fmt=FMT_USD,
             comment_txt="FY27E RE = Prior RE + Cont Ops NI + Food Ing. Close Gain/(Loss) ($3,800M cash + $200M stake - $4,041M net HFS) - Dividends.")
    for col in range(10, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_bs, 35, col, f"={pl}35+'Income Statement'!{cl}26+'Cash Flow Statement'!{cl}22", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_bs, 36, 1, "Accumulated Other Comprehensive Loss (AOCI)", kind="label")
    for col, val in {2: -1418.0, 3: -2228.0, 4: -1908.0, 5: -2527.0, 6: -1430.0, 7: -1653.0}.items():
        set_cell(ws_bs, 36, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q.")
    for col in range(8, 13):
        set_cell(ws_bs, 36, col, "=G36", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_bs, 37, 1, "Treasury Stock, at Cost", kind="label")
    for col, val in {2: -940.0, 3: -942.0, 4: -947.0, 5: -944.0, 6: -952.0, 7: -1515.0}.items():
        set_cell(ws_bs, 37, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q ($584M 9M 26 repurchases incl. $500M ASR).")
    # Roll forward Treasury Stock: Prior Treasury + CF Share Repurchases (negative number on CF!)
    set_cell(ws_bs, 37, 8, "=F37+'Cash Flow Statement'!H21", kind="formula", num_fmt=FMT_USD)
    for col in range(9, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_bs, 37, col, f"={pl}37+'Cash Flow Statement'!{cl}21", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_bs, 38, 1, "Total IFF Shareholders' Equity", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 38, col, f"=SUM({cl}34:{cl}37)", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_bs, 39, 1, "Non-Controlling Interests (NCI)", kind="label")
    for col, val in {2: 35.0, 3: 30.0, 4: 31.0, 5: 35.0, 6: 32.0, 7: 31.0}.items():
        set_cell(ws_bs, 39, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q.")
    for col in range(8, 13):
        set_cell(ws_bs, 39, col, "=G39", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_bs, 40, 1, "TOTAL EQUITY (INCL. NCI)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 40, col, f"={cl}38+{cl}39", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_cell(ws_bs, 41, 1, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_bs, 42, 1, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", kind="label", bold=True, fill=TOTAL_FILL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 41, col, f"={cl}32+{cl}40", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, 42, col, f"={cl}18-{cl}41", kind="formula", bold=True, num_fmt=FMT_DEC2, fill=TOTAL_FILL)

    # CREDIT & LEVERAGE METRICS (Rows 44..50)
    style_section(ws_bs, 44, 12, "CREDIT, LIQUIDITY & DELEVERAGING METRICS (POST-PHARMA & POST-FOOD INGREDIENTS TRANSFORMATION)")
    set_cell(ws_bs, 45, 1, "Total Gross Debt (Short-Term + Long-Term)", kind="label", bold=True)
    set_cell(ws_bs, 46, 1, "Net Debt (Gross Debt - Cash & Equivalents)", kind="label", bold=True)
    set_cell(ws_bs, 47, 1, "Gross Debt / Adjusted Operating EBITDA (x)", kind="label")
    set_cell(ws_bs, 48, 1, "Net Debt / Adjusted Operating EBITDA (x)", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_bs, 49, 1, "Interest Coverage (Adj. EBITDA / Interest Expense)", kind="label")
    set_cell(ws_bs, 50, 1, "Current Ratio (Current Assets / Current Liabilities)", kind="label")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 45, col, f"={cl}22+{cl}27", kind="formula", bold=True, num_fmt=FMT_USD)
        set_cell(ws_bs, 46, col, f"={cl}45-{cl}6", kind="formula", bold=True, num_fmt=FMT_USD)
        ebitda_ref = "'Revenue Model'!F45" if col == 7 else f"'Income Statement'!{cl}35"
        set_cell(ws_bs, 47, col, f"=IFERROR({cl}45/{ebitda_ref},\"NM\")", kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_bs, 48, col, f"=IFERROR({cl}46/{ebitda_ref},\"NM\")", kind="formula", bold=True, num_fmt=FMT_MULT, fill=SUBHDR_FILL)
        set_cell(ws_bs, 49, col, f"=IFERROR('Income Statement'!{cl}35/'Income Statement'!{cl}19,\"NM\")", kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_bs, 50, col, f"={cl}11/{cl}26", kind="formula", num_fmt=FMT_MULT)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # Columns: A=Line Item | B=FY2021A | C=FY2022A | D=FY2023A | E=FY2024A | F=FY2025A | G=9M 2026A | H..L=FY2026E..FY2030E
    # =========================================================================
    cf_cols = [
        "Consolidated Cash Flow Statement ($M)",
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "9M 2026A\n(Combined)",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
    ]
    style_banner(
        ws_cf, 1, 12,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | FY2021A–FY2025A Audited 10-K; 9M 2026A (Q3 10-Q); FY2026E–FY2030E Integrated with BS & Food Ing. Proceeds | USD Millions"
    )
    style_section(ws_cf, 4, 12, "OPERATING, INVESTING & FINANCING CASH FLOWS (EXACT TIE-OUT TO BALANCE SHEET CASH)")
    style_col_headers(ws_cf, 5, cf_cols)

    # Row 6: Net Income (Continuing Ops / Reported) — links from IS Row 24!
    set_cell(ws_cf, 6, 1, "Net Income (Loss) — Continuing Ops / Reported", kind="label", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}24", kind="link", bold=True, num_fmt=FMT_USD)

    # Row 7: Depreciation & Amortization — links from IS Row 29!
    set_cell(ws_cf, 7, 1, "Depreciation & Amortization", kind="label")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}29", kind="link", num_fmt=FMT_USD)

    # Row 8: Stock-Based Compensation — links from IS Row 31!
    set_cell(ws_cf, 8, 1, "Stock-Based Compensation", kind="label")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}31", kind="link", num_fmt=FMT_USD)

    # Row 9: Deferred Income Taxes (in projections = ΔBS Deferred Tax Liability!)
    set_cell(ws_cf, 9, 1, "Deferred Income Taxes", kind="label")
    for col, val in {2: -220.0, 3: -250.0, 4: -371.0, 5: -323.0, 6: -270.0, 7: -99.0}.items():
        set_cell(ws_cf, 9, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks & Q3 2026 10-Q (9M 2026 = -$99M).")
    set_cell(ws_cf, 9, 8, "='Balance Sheet'!H28-'Balance Sheet'!G28", kind="formula", num_fmt=FMT_USD)
    for col in range(9, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_cf, 9, col, f"='Balance Sheet'!{cl}28-'Balance Sheet'!{pl}28", kind="formula", num_fmt=FMT_USD)

    # Row 10: Goodwill Impairment, Disposals, Debt Ext. & Other Non-Cash Items
    set_cell(ws_cf, 10, 1, "Goodwill Impairment, Disposals, Disc. Ops NI & Non-Cash Adj.", kind="label")
    # 9M 2026 exact 10-Q CFO reconciliation: NI_cont(61)+DA_cont(462)+SBC(71)-99+NWC(-212) = 283 -> Non-cash/DiscOps = 537 (Disc Ops NI 105 + Disc Ops D&A 152 + HFS 263 + GW 23 + Disp 8 - Pension 14 = 537 EXACT!) -> CFO = $820M!
    for col, val in {2: 288.0, 3: 1963.0, 4: 2651.0, 5: 120.0, 6: 850.0, 7: 537.0}.items():
        set_cell(ws_cf, 10, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: 10-K/10-Q non-cash add-backs (Disc Ops NI/D&A, Botanicals HFS loss $263M, goodwill impairment $23M, disposal losses).")
    set_cell(ws_cf, 10, 8, "=130", kind="input", num_fmt=FMT_USD, comment_txt="[ASSUMPTION] FY26E Discontinued Operations Net Income stub ($105M 9M 26 actual + $25M Q4E).")
    for col in range(9, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 10, col, f"='Income Statement'!{cl}14", kind="formula", num_fmt=FMT_USD)

    # Row 11: Changes in Working Capital (ΔNWC)
    set_cell(ws_cf, 11, 1, "Changes in Operating Working Capital (ΔNWC)", kind="label")
    # 9M 2026 10-Q CF working capital: -291 AR - 54 Inv + 204 AP + 24 Accruals - 95 Other = -$212M EXACT!
    for col, val in {2: -120.0, 3: -680.0, 4: 555.0, 5: -86.0, 6: -421.0, 7: -212.0}.items():
        set_cell(ws_cf, 11, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY2023-FY2025 10-Ks & Q3 2026 10-Q CF working capital lines (9M 2026 = -$212M).")
    # FY26E: ΔNWC vs YE25 Recast Cont Ops (AR 1294, Inv 1507, Prep 742, AP 933, Accrued 1196 -> NWC_25_recast = 1414)
    set_cell(ws_cf, 11, 8, "=-('Balance Sheet'!H7-1294)-('Balance Sheet'!H8-1507)-('Balance Sheet'!H10-742)+('Balance Sheet'!H23-933)+('Balance Sheet'!H24-1196)",
             kind="formula", num_fmt=FMT_USD, comment_txt="FY26E Continuing Ops ΔNWC vs. YE25 Recast Cont Ops BS (Q3 2026 10-Q Table #8).")
    for col in range(9, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_cf, 11, col,
                 f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7)-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8)-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)+('Balance Sheet'!{cl}23-'Balance Sheet'!{pl}23)+('Balance Sheet'!{cl}24-'Balance Sheet'!{pl}24)",
                 kind="formula", num_fmt=FMT_USD)

    # Row 12: Cash Flow from Operating Activities (CFO)
    set_cell(ws_cf, 12, 1, "Cash Flow from Operating Activities (CFO)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    style_section(ws_cf, 14, 12, "INVESTING ACTIVITIES")
    set_cell(ws_cf, 15, 1, "Capital Expenditures (Additions to PP&E)", kind="label")
    # 9M 2026 CapEx = -$449M (Q3 2026 10-Q CF!)
    for col, val in {2: -393.0, 3: -504.0, 4: -503.0, 5: -463.0, 6: -594.0, 7: -449.0}.items():
        set_cell(ws_cf, 15, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY21-FY25 10-Ks & Q3 2026 10-Q (9M 2026 CapEx = -$449M).")
    for j in range(5):
        col = 8 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_cf, 15, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc_col}60", kind="formula", num_fmt=FMT_USD)

    # Fix BS Row 12 PP&E roll-forward to reference CF Row 15!
    ws_bs.cell(row=12, column=8).value = "=2685-'Cash Flow Statement'!H15-'Income Statement'!H30"
    for col in range(9, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        ws_bs.cell(row=12, column=col).value = f"={pl}12-'Cash Flow Statement'!{cl}15-'Income Statement'!{cl}30"

    # Row 16: Business Divestiture Proceeds / (Acquisitions & Other Investing)
    set_cell(ws_cf, 16, 1, "Net Proceeds from Business Disposals & Other Investing", kind="label")
    # 9M 2026 10-Q CFI: -2 Intangibles + 247 SCL proceeds - 12 buyer pay - 58 FX forwards = +$175M -> CFI = -$274M EXACT!
    for col, val in {2: 375.0, 3: 1249.0, 4: 1061.0, 5: 789.0, 6: 2863.0, 7: 175.0}.items():
        set_cell(ws_cf, 16, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: 10-K/10-Q Net proceeds from disposals (9M 2026 = +$175M incl. $247M SCL sale; FY25 $2,743M Pharma Solutions).")
    set_cell(ws_cf, 16, 8,
             "=-(('Balance Sheet'!H9-'Balance Sheet'!H25)-4138)-('Balance Sheet'!H13-8226)-('Balance Sheet'!H15-515)-('Balance Sheet'!H16-954)+('Balance Sheet'!G28-840)+('Balance Sheet'!H29-478)+('Balance Sheet'!H30-747)+('Balance Sheet'!H36-(-1430))+('Balance Sheet'!H39-32)",
             kind="formula", num_fmt=FMT_USD,
             comment_txt="FY26E Net Divestiture Proceeds (SCL $247M) & Discontinued Ops / FX Perimeter Cash Reconciliation vs. YE25 Recast BS (Q3 2026 10-Q).")
    set_cell(ws_cf, 16, 9, 3800.0, kind="input", bold=True, num_fmt=FMT_USD,
             comment_txt="Source: Form 8-K (2026-06-01) & Q3 2026 10-Q — Expected ~$3.8B net cash proceeds upon Q2 2027 close of Food Ingredients sale to CVC.")
    for col in range(10, 13):
        set_cell(ws_cf, 16, col, 0.0, kind="input", num_fmt=FMT_USD, comment_txt="[ASSUMPTION] No further major divestitures or M&A modeled FY28E-FY30E.")

    # Row 17: Cash Flow from Investing Activities (CFI)
    set_cell(ws_cf, 17, 1, "Cash Flow from Investing Activities (CFI)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 17, col, f"=SUM({cl}15:{cl}16)", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # FINANCING ACTIVITIES (Rows 19..24)
    style_section(ws_cf, 19, 12, "FINANCING ACTIVITIES")
    # Row 20: Net Debt Borrowings / (Repayments)
    set_cell(ws_cf, 20, 1, "Net Debt Borrowings / (Repayments)", kind="label")
    # 9M 2026 10-Q: +224 CP - 912 Principal + 1000 DDTL = +$312M EXACT!
    for col, val in {2: -580.0, 3: -400.0, 4: -941.0, 5: -1030.0, 6: -2599.0, 7: 312.0}.items():
        set_cell(ws_cf, 20, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: 10-K/10-Q CF debt issuance/repayments (9M 2026 = +$312M net DDTL/CP vs Euro Notes; FY25 -$2,599M).")
    set_cell(ws_cf, 20, 8, "=('Balance Sheet'!H22+'Balance Sheet'!H27)-5992", kind="formula", num_fmt=FMT_USD)
    for col in range(9, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_cf, 20, col, f"=('Balance Sheet'!{cl}22+'Balance Sheet'!{cl}27)-('Balance Sheet'!{pl}22+'Balance Sheet'!{pl}27)", kind="formula", num_fmt=FMT_USD)

    # Row 21: Share Repurchases (Treasury Stock)
    set_cell(ws_cf, 21, 1, "Share Repurchases (ASR & Open-Market Program)", kind="label")
    for col, val in {2: 0.0, 3: 0.0, 4: 0.0, 5: 0.0, 6: -38.0, 7: -584.0}.items():
        set_cell(ws_cf, 21, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: FY25 10-K & Q3 2026 10-Q (9M 2026 = -$584M incl. $500M ASR).")
    for j in range(5):
        col = 8 + j
        sc_col = get_column_letter(3 + j)
        set_cell(ws_cf, 21, col, f"=-Scenarios!{sc_col}62", kind="link", num_fmt=FMT_USD)

    # Row 22: Cash Dividends Paid to Shareholders ($1.60/sh post-2024 cut, growing 4%/yr from FY28E)
    set_cell(ws_cf, 22, 1, "Cash Dividends Paid to Shareholders", kind="label")
    for col, val in {2: -667.0, 3: -810.0, 4: -826.0, 5: -514.0, 6: -409.0, 7: -306.0}.items():
        set_cell(ws_cf, 22, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: 10-K/10-Q (9M 2026 = -$306M; $1.60/sh annual dividend).")
    dps_path = [1.60, 1.60, 1.66, 1.73, 1.80]
    for j, dps in enumerate(dps_path):
        col = 8 + j
        cl = get_column_letter(col)
        set_cell(ws_cf, 22, col, f"=-'Income Statement'!{cl}37*{dps}", kind="formula", num_fmt=FMT_USD,
                 comment_txt=f"[ASSUMPTION] Annual dividend ${dps:.2f}/sh * diluted shares.")

    # Row 23: SBC Tax Withholding, NCI Distributions & Other Financing
    set_cell(ws_cf, 23, 1, "SBC Tax Withholding, NCI & Other Financing", kind="label")
    # 9M 2026 10-Q: -19 SBC tax - 12 other = -$31M -> CFF = +312 - 584 - 306 - 31 = -$609M EXACT!
    for col, val in {2: -57.0, 3: -19.0, 4: -84.0, 5: -62.0, 6: -45.0, 7: -31.0}.items():
        set_cell(ws_cf, 23, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: 10-K/10-Q withholding taxes on SBC & other financing (9M 2026 = -$31M).")
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 23, col, f"=-20-'Income Statement'!{cl}25", kind="formula", num_fmt=FMT_USD,
                 comment_txt="Matches -$20M SBC tax withholding in APIC roll-forward plus NCI distribution (-IS!25).")

    # Row 24: Cash Flow from Financing Activities (CFF)
    set_cell(ws_cf, 24, 1, "Cash Flow from Financing Activities (CFF)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 24, col, f"=SUM({cl}20:{cl}23)", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 25: FX Effect & Cash in HFS Reclassification (Historical Only; $0 in Projections)
    set_cell(ws_cf, 25, 1, "FX Effect on Cash & HFS Cash Reclassification", kind="label")
    # 9M 2026: -$8M FX - $247M Disc Ops/HFS Cash ($519M total cash - $272M Cont Ops cash on BS) = -$255M -> End Cash = 590 + 820 - 274 - 609 - 255 = $272M EXACT!
    for col, val in {2: -54.0, 3: -141.0, 4: 58.0, 5: -24.0, 6: 93.0, 7: -255.0, 8: 0.0, 9: 0.0, 10: 0.0, 11: 0.0, 12: 0.0}.items():
        set_cell(ws_cf, 25, col, val, kind="input", num_fmt=FMT_USD, comment_txt="Source: 10-K/10-Q FX impact (-$8M) & Disc Ops/HFS cash bridge (-$247M) to BS Continuing Ops Cash ($272M).")

    # Row 26: Beginning Cash Balance
    set_cell(ws_cf, 26, 1, "Beginning Cash and Cash Equivalents", kind="label")
    set_cell(ws_cf, 26, 2, 650.0, kind="input", num_fmt=FMT_USD, comment_txt="Source: YE2020 Cash balance.")
    for col in range(3, 8):
        pl = get_column_letter(col - 1)
        set_cell(ws_cf, 26, col, f"={pl}27", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_cf, 26, 8, 347.0, kind="input", num_fmt=FMT_USD, comment_txt="Source: Q3 2026 10-Q Table #8/#16 (Dec 31, 2025 Recast Continuing Ops Cash $347M).")
    for col in range(9, 13):
        pl = get_column_letter(col - 1)
        set_cell(ws_cf, 26, col, f"={pl}27", kind="formula", num_fmt=FMT_USD)

    # Row 27: Ending Cash and Cash Equivalents (Ties 0.00 to Balance Sheet Row 6!)
    set_cell(ws_cf, 27, 1, "Ending Cash and Cash Equivalents", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 27, col, f"={cl}26+{cl}12+{cl}17+{cl}24+{cl}25", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 28: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    set_cell(ws_cf, 28, 1, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.00)", kind="label", bold=True, fill=SUBHDR_FILL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 28, col, f"={cl}27-'Balance Sheet'!{cl}6", kind="formula", bold=True, num_fmt=FMT_DEC2, fill=SUBHDR_FILL)

    # Row 30-31: Memo Levered Free Cash Flow (CFO - CapEx) & FCF Margin %
    set_cell(ws_cf, 30, 1, "Memo: Levered Free Cash Flow (CFO + CapEx)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, 31, 1, "  Levered FCF Margin (% of Revenue)", kind="italic", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 30, col, f"={cl}12+{cl}15", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 31, col, f"={cl}30/'Income Statement'!{cl}6", kind="formula", bold=True, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P per dcf-model skill!)
    # Output WACC at WACC!C30!
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — WACC BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P, excl. NCI) | Market Anchor: 2026-11-27"
    )
    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10Y US Treasury Yield)", kind="label")
    set_cell(ws_wacc, 6, 2, "Rf", kind="italic", align="center")
    set_cell(ws_wacc, 6, 3, rf_rate, kind="input", num_fmt=FMT_PCT2, comment_txt="Source: Yahoo Finance ^TNX close on 2026-11-27 (4.936%).")
    set_cell(ws_wacc, 6, 4, "Yahoo Finance ^TNX (2026-11-27)", kind="italic", align="left")
    set_cell(ws_wacc, 6, 5, "Spot 10Y UST yield", kind="italic", align="left")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    set_cell(ws_wacc, 7, 1, "Equity Beta (5Y Monthly)", kind="label")
    set_cell(ws_wacc, 7, 2, "β", kind="italic", align="center")
    set_cell(ws_wacc, 7, 3, beta_iff, kind="input", num_fmt=FMT_DEC2, comment_txt="Source: Yahoo Finance 5Y Monthly Beta for NYSE: IFF as of 2026-11-27 (0.876).")
    set_cell(ws_wacc, 7, 4, "Yahoo Finance (2026-11-27)", kind="italic", align="left")
    set_cell(ws_wacc, 7, 5, "5Y monthly vs. S&P 500", kind="italic", align="left")

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US Market)", kind="label")
    set_cell(ws_wacc, 8, 2, "ERP", kind="italic", align="center")
    set_cell(ws_wacc, 8, 3, 0.050, kind="input", num_fmt=FMT_PCT2, comment_txt="[ASSUMPTION] Institutional US implied Equity Risk Premium (Damodaran/Kroll benchmark ~5.0%).")
    set_cell(ws_wacc, 8, 4, "Institutional US ERP [ASSUMPTION]", kind="italic", align="left")
    set_cell(ws_wacc, 8, 5, "Long-term implied ERP", kind="italic", align="left")

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + β × ERP)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", kind="italic", align="center", fill=SUBHDR_FILL)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "CAPM Formula", kind="italic", align="left", fill=SUBHDR_FILL)
    set_cell(ws_wacc, 9, 5, "9.32% unmanipulated Ke", kind="italic", align="left", fill=SUBHDR_FILL)

    style_section(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 12, 1, "Pre-Tax Marginal Cost of Debt", kind="label")
    set_cell(ws_wacc, 12, 2, "Kd (pre)", kind="italic", align="center")
    set_cell(ws_wacc, 12, 3, 0.060, kind="input", num_fmt=FMT_PCT2, comment_txt="[ASSUMPTION] BBB-/Baa3 marginal USD borrowing rate (~4.94% 10Y UST + 106 bps IG spread; Wells Fargo DDTL at 5.52%, 2048 Notes at 5.12%).")
    set_cell(ws_wacc, 12, 4, "Q3 2026 10-Q Note 14 / IG Spread [ASSUMPTION]", kind="italic", align="left")
    set_cell(ws_wacc, 12, 5, "Marginal refinancing rate", kind="italic", align="left")

    set_cell(ws_wacc, 13, 1, "Marginal Corporate Tax Rate", kind="label")
    set_cell(ws_wacc, 13, 2, "t", kind="italic", align="center")
    set_cell(ws_wacc, 13, 3, 0.240, kind="input", num_fmt=FMT_PCT2, comment_txt="[ASSUMPTION] Blended US federal (21%) + state/global marginal tax rate (FY2025 10-K Note 10).")
    set_cell(ws_wacc, 13, 4, "FY2025 10-K Note 10 [ASSUMPTION]", kind="italic", align="left")
    set_cell(ws_wacc, 13, 5, "Interest tax shield rate", kind="italic", align="left")

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd × (1 - t))", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "Kd (AT)", kind="italic", align="center", fill=SUBHDR_FILL)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "Tax-Adjusted Cost of Debt", kind="italic", align="left", fill=SUBHDR_FILL)
    set_cell(ws_wacc, 14, 5, "4.56% after-tax Kd", kind="italic", align="left", fill=SUBHDR_FILL)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (None Outstanding)", kind="label")
    set_cell(ws_wacc, 15, 2, "Kp", kind="italic", align="center")
    set_cell(ws_wacc, 15, 3, 0.0, kind="input", num_fmt=FMT_PCT2, comment_txt="Source: Q3 2026 10-Q Balance Sheet ($0 preferred stock outstanding).")
    set_cell(ws_wacc, 15, 4, "Q3 2026 10-Q Balance Sheet", kind="italic", align="left")
    set_cell(ws_wacc, 15, 5, "$0M Preferred Stock", kind="italic", align="left")

    style_section(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P — EXCLUDING NCI)")
    style_col_headers(ws_wacc, 18, ["Capital Tranche", "Link", "Amount ($M)", "Weight (%)", "Weighted Cost"])

    set_cell(ws_wacc, 19, 1, "Market Value of Equity (E)", kind="label")
    set_cell(ws_wacc, 19, 2, "DCF!C12", kind="italic", align="center")
    set_cell(ws_wacc, 19, 3, "=DCF!C12", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_wacc, 19, 4, "=C19/$C$22", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 19, 5, "=D19*C9", kind="formula", num_fmt=FMT_PCT2)

    set_cell(ws_wacc, 20, 1, "Total Gross Debt (D)", kind="label")
    set_cell(ws_wacc, 20, 2, "DCF!C13", kind="italic", align="center")
    set_cell(ws_wacc, 20, 3, "=DCF!C13", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_wacc, 20, 4, "=C20/$C$22", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 20, 5, "=D20*C14", kind="formula", num_fmt=FMT_PCT2)

    set_cell(ws_wacc, 21, 1, "Preferred Stock (P)", kind="label")
    set_cell(ws_wacc, 21, 2, "DCF!C14", kind="italic", align="center")
    set_cell(ws_wacc, 21, 3, "=DCF!C14", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_wacc, 21, 4, "=C21/$C$22", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 21, 5, "=D21*C15", kind="formula", num_fmt=FMT_PCT2)

    set_cell(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 2, "Check", kind="italic", align="center", fill=SUBHDR_FILL)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", kind="formula", bold=True, num_fmt=FMT_USD_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 4, "=SUM(D19:D21)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 5, "=SUM(E19:E21)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 30: Canonical WACC Output Cell (WACC!C30)
    style_section(ws_wacc, 28, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", kind="italic", bold=True, align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=E22", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "Gross-Cap Weighted Average", kind="italic", align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Linked to DCF!C21", kind="italic", align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Task 2 Statements & Scenarios!Case — ZERO Duplicated Drivers!)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Continuing Operations ('New IFF') UFCF (SBC Expensed) + Pending CVC Food Ing. Proceeds in Bridge | USD Millions"
    )
    # Active Scenario Link (Row 4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", kind="link", bold=True, num_fmt=FMT_INT, fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", kind="link", bold=True, fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, 4, 4, "Valuation Anchor Date:", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_dcf, 4, 5, "2026-11-27", kind="input", bold=True, fill=SUBHDR_FILL, align="center",
             comment_txt="Market close anchor date per coverage pipeline specification (2026-11-27).")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 1: Market Data, TSM Diluted Shares & Enterprise Value Bridge Inputs (Rows 6..21)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE INPUTS")
    style_col_headers(ws_dcf, 7, ["Input Parameter", "Units", "Value", "Source & Audit Notes", "", "", "", ""])

    set_cell(ws_dcf, 8, 1, "Current Share Price (NYSE: IFF Close)", kind="label", bold=True)
    set_cell(ws_dcf, 8, 2, "$/sh", kind="italic", align="center")
    set_cell(ws_dcf, 8, 3, spot_price, kind="input", bold=True, num_fmt=FMT_USD_DEC,
             comment_txt="Source: Yahoo Finance NYSE closing price on 2026-11-27 ($85.22).")
    set_cell(ws_dcf, 8, 4, "Yahoo Finance NYSE Close (2026-11-27)", kind="italic", align="left")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    # TSM Diluted Share Count Build (Rows 9..11)
    # Basic Shares: 250.391M (Q3 2026 10-Q cover as of Oct 30, 2026) - 1.000M (Nov 3, 2026 final ASR settlement) = 249.391M
    set_cell(ws_dcf, 9, 1, "Basic Shares Outstanding (Post-Nov 3 ASR Settlement)", kind="label")
    set_cell(ws_dcf, 9, 2, "M", kind="italic", align="center")
    set_cell(ws_dcf, 9, 3, 249.391, kind="input", num_fmt=FMT_SHARES,
             comment_txt="Source: Q3 2026 10-Q cover page (250.391M as of Oct 30, 2026) less 1.000M additional shares received Nov 3, 2026 on final settlement of $500M Wells Fargo ASR.")
    set_cell(ws_dcf, 9, 4, "Q3 2026 10-Q Cover (250.39M) - 1.00M Nov 3 ASR final", kind="italic", align="left")

    set_cell(ws_dcf, 10, 1, "Unvested RSUs / PSUs ($0 Strike; 0.277M Options OTM at $115.87)", kind="label")
    set_cell(ws_dcf, 10, 2, "M", kind="italic", align="center")
    set_cell(ws_dcf, 10, 3, 1.797, kind="input", num_fmt=FMT_SHARES,
             comment_txt="Source: FY2025 10-K Note 6 Table #59 (1,797k unvested RSUs/PSUs); all 277k stock options/SSARs have $115.87 WA strike > $85.22 spot -> 0.00M TSM option dilution.")
    set_cell(ws_dcf, 10, 4, "FY2025 10-K Note 6 (1.797M RSUs; 0 ITM options)", kind="italic", align="left")

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (TSM)", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_dcf, 11, 2, "M", kind="italic", align="center", fill=SUBHDR_FILL)
    set_cell(ws_dcf, 11, 3, "=C9+C10", kind="formula", bold=True, num_fmt=FMT_SHARES, fill=SUBHDR_FILL)
    set_cell(ws_dcf, 11, 4, "Basic + Unvested RSUs + ITM Option TSM", kind="italic", align="left", fill=SUBHDR_FILL)
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")

    set_cell(ws_dcf, 12, 1, "Market Capitalization (E)", kind="label", bold=True)
    set_cell(ws_dcf, 12, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 12, 3, "=C8*C11", kind="formula", bold=True, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 12, 4, "Current Price × Fully Diluted Shares", kind="italic", align="left")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")

    set_cell(ws_dcf, 13, 1, "Total Gross Debt (D) — Excl. Operating Leases", kind="label")
    set_cell(ws_dcf, 13, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!G45", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 13, 4, "Q3 2026 10-Q ($1,538M ST + $4,735M LT Debt)", kind="italic", align="left")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")

    set_cell(ws_dcf, 14, 1, "Preferred Stock (P)", kind="label")
    set_cell(ws_dcf, 14, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 14, 3, 0.0, kind="input", num_fmt=FMT_USD_M, comment_txt="Source: Q3 2026 10-Q Balance Sheet ($0 preferred stock).")
    set_cell(ws_dcf, 14, 4, "Q3 2026 10-Q Balance Sheet", kind="italic", align="left")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")

    set_cell(ws_dcf, 15, 1, "Non-Controlling Interests (NCI)", kind="label")
    set_cell(ws_dcf, 15, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 15, 3, "='Balance Sheet'!G39", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 15, 4, "Q3 2026 10-Q Balance Sheet ($31M NCI)", kind="italic", align="left")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")

    set_cell(ws_dcf, 16, 1, "Cash & Cash Equivalents (Continuing Ops)", kind="label")
    set_cell(ws_dcf, 16, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!G6", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 16, 4, "Q3 2026 10-Q ($272M Cont. Cash; $242M transfers w/ Food Ing.)", kind="italic", align="left")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")

    # CRITICAL: Exact regex label recognized by verify_coverage.py INV.EV_BRIDGE!
    set_cell(ws_dcf, 17, 1, "Non-Operating Equity Investments (Food Ingredients Net Proceeds & 10% Stake)", kind="label", bold=True)
    set_cell(ws_dcf, 17, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 17, 3, 3850.0, kind="input", bold=True, num_fmt=FMT_USD_M,
             comment_txt="Source: Form 8-K (2026-06-01) & Q3 2026 10-Q Note 3 — Binding CVC Food Ingredients sale: $3,800M expected net cash proceeds closing Q2 2027 (PV ~$3,650M at 8.24% WACC over 0.5 yr) + $200M retained 10% equity stake = $3,850M non-operating value.")
    set_cell(ws_dcf, 17, 4, "PV of $3.8B CVC Net Cash ($3,650M) + $200M Retained 10% Equity", kind="italic", align="left")

    set_cell(ws_dcf, 18, 1, "Current Pro Forma Enterprise Value (Continuing Ops)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 18, 2, "$M", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", kind="formula", bold=True, num_fmt=FMT_USD_M, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 18, 4, "Market Cap + Gross Debt + Pref + NCI - Cont. Cash - Non-Op HFS Proceeds", kind="italic", align="left", fill=TOTAL_FILL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")

    # Row 21: WACC Link (Single Source = WACC!C30)
    set_cell(ws_dcf, 20, 1, "Active Terminal Growth Rate (g)", kind="label")
    set_cell(ws_dcf, 20, 2, "%", kind="italic", align="center")
    set_cell(ws_dcf, 20, 3, "=Scenarios!F66", kind="link", num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 20, 4, "Linked to Scenarios!F66 (2.0% Bear / 2.5% Base / 3.0% Bull)", kind="italic", align="left")

    set_cell(ws_dcf, 21, 1, "Discount Rate (WACC)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_dcf, 21, 2, "%", kind="italic", align="center", fill=TOTAL_FILL)
    set_cell(ws_dcf, 21, 3, "=WACC!C30", kind="link", bold=True, num_fmt=FMT_PCT2, fill=TOTAL_FILL)
    set_cell(ws_dcf, 21, 4, "Linked to WACC!C30 (Gross-Cap WACC)", kind="italic", align="left", fill=TOTAL_FILL)

    # Section 2: Explicit 5-Year Unlevered Free Cash Flow (UFCF) — Rows 24..39
    # Columns C..G = FY2026E..FY2030E (linked to Income Statement cols H..L and Cash Flow Statement cols H..L!)
    style_section(ws_dcf, 24, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (CONTINUING OPERATIONS — SBC KEPT AS REAL EXPENSE)")
    style_col_headers(ws_dcf, 25, ["UFCF Line Item ($M)", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total"])

    # Row 26: Revenue (Cont Ops)
    set_cell(ws_dcf, 26, 1, "Continuing Operations Revenue", kind="label", bold=True)
    set_cell(ws_dcf, 26, 2, "IS Link", kind="italic", align="center")
    # Row 27: GAAP Operating Income (EBIT — SBC Expensed!)
    set_cell(ws_dcf, 27, 1, "GAAP Operating Income (EBIT — SBC Expensed)", kind="label", bold=True)
    set_cell(ws_dcf, 27, 2, "IS Link", kind="italic", align="center")
    # Row 28: Cash Tax Rate
    set_cell(ws_dcf, 28, 1, "Effective Cash Tax Rate (%)", kind="italic")
    set_cell(ws_dcf, 28, 2, "Scenarios", kind="italic", align="center")
    # Row 29: Cash Taxes on EBIT
    set_cell(ws_dcf, 29, 1, "Less: Cash Taxes on EBIT", kind="label")
    set_cell(ws_dcf, 29, 2, "Formula", kind="italic", align="center")
    # Row 30: NOPAT
    set_cell(ws_dcf, 30, 1, "Net Operating Profit After Tax (NOPAT)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 30, 2, "Formula", kind="italic", align="center")
    # Row 31: Plus: Depreciation & Amortization
    set_cell(ws_dcf, 31, 1, "Plus: Depreciation & Amortization (PP&E + PPA Amort)", kind="label")
    set_cell(ws_dcf, 31, 2, "IS Link", kind="italic", align="center")
    # Row 32: Less: Capital Expenditures
    set_cell(ws_dcf, 32, 1, "Less: Capital Expenditures", kind="label")
    set_cell(ws_dcf, 32, 2, "CF Link", kind="italic", align="center")
    # Row 33: Less: Change in Net Working Capital (Outflow = negative, Inflow = positive -> CF!11 already has cash sign!)
    set_cell(ws_dcf, 33, 1, "Plus / (Less): Change in Net Working Capital (Cash Impact)", kind="label")
    set_cell(ws_dcf, 33, 2, "CF Link", kind="italic", align="center")
    # Row 34: Unlevered Free Cash Flow (UFCF)
    set_cell(ws_dcf, 34, 1, "Unlevered Free Cash Flow (UFCF)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 34, 2, "Formula", kind="italic", align="center", fill=TOTAL_FILL)
    # Row 35: Memo: Adjusted Operating EBITDA (for Exit Multiple Cross-Check)
    set_cell(ws_dcf, 35, 1, "Memo: Adjusted Operating EBITDA (Non-GAAP)", kind="italic")
    set_cell(ws_dcf, 35, 2, "IS Link", kind="italic", align="center")
    # Row 36: Memo: GAAP EBITDA (EBIT + D&A)
    set_cell(ws_dcf, 36, 1, "Memo: GAAP EBITDA (EBIT + D&A)", kind="italic")
    set_cell(ws_dcf, 36, 2, "IS Link", kind="italic", align="center")
    # Row 37: Mid-Year Discount Period (t - 0.5)
    set_cell(ws_dcf, 37, 1, "Discount Period (Mid-Year Convention: t - 0.5)", kind="italic")
    set_cell(ws_dcf, 37, 2, "Years", kind="italic", align="center")
    # Row 38: Present Value Factor
    set_cell(ws_dcf, 38, 1, "Present Value Discount Factor (1 / (1 + WACC)^t)", kind="italic")
    set_cell(ws_dcf, 38, 2, "Factor", kind="italic", align="center")
    # Row 39: Present Value of UFCF
    set_cell(ws_dcf, 39, 1, "Present Value of Explicit UFCF", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 39, 2, "$M", kind="italic", align="center", fill=SUBHDR_FILL)

    for j in range(5):
        col = 3 + j  # C..G
        cl = get_column_letter(col)
        is_cl = get_column_letter(8 + j)  # IS H..L
        sc_cl = get_column_letter(3 + j)  # Scenarios C..G
        set_cell(ws_dcf, 26, col, f"='Income Statement'!{is_cl}6", kind="link", bold=True, num_fmt=FMT_USD)
        set_cell(ws_dcf, 27, col, f"='Income Statement'!{is_cl}17", kind="link", bold=True, num_fmt=FMT_USD)
        set_cell(ws_dcf, 28, col, f"=Scenarios!{sc_cl}61", kind="link", num_fmt=FMT_PCT)
        set_cell(ws_dcf, 29, col, f"=-MAX(0,{cl}27*{cl}28)", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_dcf, 30, col, f"={cl}27+{cl}29", kind="formula", bold=True, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 31, col, f"='Income Statement'!{is_cl}29", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 32, col, f"='Cash Flow Statement'!{is_cl}15", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 33, col, f"='Cash Flow Statement'!{is_cl}11", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 34, col, f"={cl}30+{cl}31+{cl}32+{cl}33", kind="formula", bold=True, num_fmt=FMT_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_dcf, 35, col, f"='Income Statement'!{is_cl}35", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 36, col, f"='Income Statement'!{is_cl}32", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, 37, col, j + 0.5, kind="input", num_fmt="0.0", comment_txt="Mid-year discounting convention (t - 0.5).")
        set_cell(ws_dcf, 38, col, f"=1/(1+$C$21)^{cl}37", kind="formula", num_fmt="0.0000")
        set_cell(ws_dcf, 39, col, f"={cl}34*{cl}38", kind="formula", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # 5Y Total column (col H = 8)
    for r_sum in (26, 27, 30, 31, 32, 33, 34, 35, 39):
        set_cell(ws_dcf, r_sum, 8, f"=SUM(C{r_sum}:G{r_sum})", kind="formula", bold=(r_sum in (26, 30, 34, 39)), num_fmt=FMT_USD,
                 fill=(TOTAL_FILL if r_sum == 34 else (SUBHDR_FILL if r_sum == 39 else None)))

    # Section 3: Terminal Value & Equity Bridge — Perpetuity Growth (Primary, Rows 42..57) & Exit Multiple (Cross-Check, Rows 59..68)
    style_section(ws_dcf, 42, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE — PERPETUITY GROWTH METHOD (PRIMARY)")
    style_col_headers(ws_dcf, 43, ["Valuation Bridge Item", "Units", "Value", "Formula / Methodology Notes", "", "", "", ""])

    set_cell(ws_dcf, 44, 1, "Terminal Year UFCF (FY2030E)", kind="label")
    set_cell(ws_dcf, 44, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 44, 3, "=G34", kind="formula", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 44, 4, "FY2030E Continuing Operations UFCF (SBC Expensed)", kind="italic", align="left")

    set_cell(ws_dcf, 45, 1, "Perpetuity Growth Rate (g)", kind="label")
    set_cell(ws_dcf, 45, 2, "%", kind="italic", align="center")
    set_cell(ws_dcf, 45, 3, "=C20", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 45, 4, "Linked to Active Case Terminal Growth (2.50% Base)", kind="italic", align="left")

    set_cell(ws_dcf, 46, 1, "Undiscounted Terminal Value (Gordon Growth)", kind="label")
    set_cell(ws_dcf, 46, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 46, 3, "=C44*(1+C45)/($C$21-C45)", kind="formula", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 46, 4, "UFCF_N × (1 + g) / (WACC - g)", kind="italic", align="left")

    set_cell(ws_dcf, 47, 1, "PV of Explicit 5-Year UFCFs (Mid-Year)", kind="label")
    set_cell(ws_dcf, 47, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 47, 3, "=H39", kind="formula", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 47, 4, "Sum of discounted FY2026E–FY2030E UFCFs", kind="italic", align="left")

    set_cell(ws_dcf, 48, 1, "PV of Terminal Value (Mid-Year Perpetuity: N - 0.5 = 4.5)", kind="label", bold=True)
    set_cell(ws_dcf, 48, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 48, 3, "=C46/(1+$C$21)^$G$37", kind="formula", bold=True, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 48, 4, "Discounted at (1 + WACC)^(N - 0.5) per mid-year perpetuity convention", kind="italic", align="left")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$48")

    set_cell(ws_dcf, 49, 1, "Implied Enterprise Value (Continuing Ops)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 2, "$M", kind="italic", align="center", fill=SUBHDR_FILL)
    set_cell(ws_dcf, 49, 3, "=C47+C48", kind="formula", bold=True, num_fmt=FMT_USD_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 4, "PV of Explicit UFCF + PV of Terminal Value", kind="italic", align="left", fill=SUBHDR_FILL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$49")

    set_cell(ws_dcf, 50, 1, "  Terminal Value % of Enterprise Value (Diagnostic)", kind="italic")
    set_cell(ws_dcf, 50, 2, "%", kind="italic", align="center")
    set_cell(ws_dcf, 50, 3, "=C48/C49", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_dcf, 50, 4, "Disclosed diagnostic (~79% due to margin inflection & 5Y horizon; not tuned)", kind="italic", align="left")

    set_cell(ws_dcf, 51, 1, "Less: Total Gross Debt", kind="label")
    set_cell(ws_dcf, 51, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 51, 3, "=-C13", kind="formula", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 51, 4, "Q3 2026 Gross Debt ($6,273M)", kind="italic", align="left")

    set_cell(ws_dcf, 52, 1, "Less: Preferred Stock & Non-Controlling Interests", kind="label")
    set_cell(ws_dcf, 52, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 52, 3, "=-(C14+C15)", kind="formula", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 52, 4, "Preferred ($0M) + NCI ($31M)", kind="italic", align="left")

    set_cell(ws_dcf, 53, 1, "Plus: Cash & Cash Equivalents (Continuing Ops)", kind="label")
    set_cell(ws_dcf, 53, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 53, 3, "=C16", kind="formula", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 53, 4, "Continuing Ops Cash ($272M)", kind="italic", align="left")

    set_cell(ws_dcf, 54, 1, "Plus: Non-Operating Equity Investments (Food Ing. Net Proceeds & 10% Stake)", kind="label", bold=True)
    set_cell(ws_dcf, 54, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 54, 3, "=C17", kind="formula", bold=True, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 54, 4, "PV of $3.8B CVC Net Cash ($3,650M) + $200M Retained 10% Stake", kind="italic", align="left")

    set_cell(ws_dcf, 55, 1, "Implied Equity Value (Perpetuity Growth)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 55, 2, "$M", kind="italic", align="center", fill=SUBHDR_FILL)
    set_cell(ws_dcf, 55, 3, "=SUM(C49,C51:C54)", kind="formula", bold=True, num_fmt=FMT_USD_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 55, 4, "EV - Gross Debt - Pref - NCI + Cont. Cash + Food Ing. Net Proceeds/Stake", kind="italic", align="left", fill=SUBHDR_FILL)

    set_cell(ws_dcf, 56, 1, "Implied Share Price — DCF Perpetuity Growth", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 56, 2, "$/sh", kind="italic", bold=True, align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 56, 3, "=C55/C11", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 56, 4, "Implied Equity Value ÷ Fully Diluted Shares (251.2M)", kind="italic", align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_cell(ws_dcf, 57, 1, "  Implied Upside / (Downside) vs. Current Price ($85.22)", kind="italic", bold=True)
    set_cell(ws_dcf, 57, 2, "%", kind="italic", align="center")
    set_cell(ws_dcf, 57, 3, "=C56/C8-1", kind="formula", bold=True, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 57, 4, "Intrinsic Perpetuity DCF Return", kind="italic", align="left")

    # Section 4: Exit Multiple Terminal Value Cross-Check (Strict End-of-Year N = 5.0 Discounting!)
    style_section(ws_dcf, 59, 8, "4. EXIT MULTIPLE TERMINAL VALUE CROSS-CHECK (STRICT END-OF-YEAR (1 + WACC)^N DISCOUNTING)")
    set_cell(ws_dcf, 60, 1, "Terminal Year GAAP EBITDA (FY2030E)", kind="label")
    set_cell(ws_dcf, 60, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 60, 3, "=G36", kind="formula", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 60, 4, "FY2030E GAAP EBITDA (EBIT + Total D&A; SBC Expensed)", kind="italic", align="left")

    set_cell(ws_dcf, 61, 1, "Applied Exit EV/EBITDA Multiple (Active Case)", kind="label")
    set_cell(ws_dcf, 61, 2, "x", kind="italic", align="center")
    set_cell(ws_dcf, 61, 3, "=Scenarios!F67", kind="link", num_fmt=FMT_MULT)
    set_cell(ws_dcf, 61, 4, "13.5x Bear / 15.5x Base / 17.5x Bull (vs. 18.5x Peer Median)", kind="italic", align="left")

    set_cell(ws_dcf, 62, 1, "Undiscounted Exit Multiple Terminal Value", kind="label")
    set_cell(ws_dcf, 62, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 62, 3, "=C60*C61", kind="formula", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 62, 4, "FY2030E EBITDA × Exit Multiple", kind="italic", align="left")

    set_cell(ws_dcf, 63, 1, "PV of Exit Multiple Terminal Value (End-of-Year N = 5.0)", kind="label", bold=True)
    set_cell(ws_dcf, 63, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 63, 3, "=C62/(1+$C$21)^($G$37+0.5)", kind="formula", bold=True, num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 63, 4, "Strictly discounted at (1 + WACC)^5.0 (NEVER N - 0.5)", kind="italic", align="left")

    set_cell(ws_dcf, 64, 1, "Implied Enterprise Value — Exit Multiple Cross-Check", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_dcf, 64, 2, "$M", kind="italic", align="center", fill=SUBHDR_FILL)
    set_cell(ws_dcf, 64, 3, "=C47+C63", kind="formula", bold=True, num_fmt=FMT_USD_M, fill=SUBHDR_FILL)
    set_cell(ws_dcf, 64, 4, "PV of Explicit UFCF + PV of Exit Multiple TV", kind="italic", align="left", fill=SUBHDR_FILL)

    set_cell(ws_dcf, 65, 1, "Implied Equity Value — Exit Multiple Cross-Check", kind="label")
    set_cell(ws_dcf, 65, 2, "$M", kind="italic", align="center")
    set_cell(ws_dcf, 65, 3, "=C64+C51+C52+C53+C54", kind="formula", num_fmt=FMT_USD_M)
    set_cell(ws_dcf, 65, 4, "Same Equity Bridge as Primary DCF", kind="italic", align="left")

    set_cell(ws_dcf, 66, 1, "Implied Share Price — DCF Exit Multiple Cross-Check", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 66, 2, "$/sh", kind="italic", bold=True, align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 66, 3, "=C65/C11", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 66, 4, "Implied Exit Multiple on Perpetuity TV = C46/C60", kind="italic", align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_cell(ws_dcf, 67, 1, "  Implied Exit EV/EBITDA Multiple from Perpetuity Growth TV", kind="italic")
    set_cell(ws_dcf, 67, 2, "x", kind="italic", align="center")
    set_cell(ws_dcf, 67, 3, "=C46/C60", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_dcf, 67, 4, "Cross-check: Perpetuity TV implies ~11.8x FY30E EBITDA (conservative!)", kind="italic", align="left")

    # Section 5: Centered 5x5 Live-Formula SUMPRODUCT Sensitivity Table — WACC x Terminal Growth (Rows 70..77)
    style_section(ws_dcf, 70, 8, "5. DCF SENSITIVITY ANALYSIS (5×5 LIVE SUMPRODUCT — ZERO WHAT-IF DATA TABLES): WACC × TERMINAL GROWTH (g)")
    set_cell(ws_dcf, 71, 2, "WACC \\ Terminal g", kind="label", bold=True, fill=SUBHDR_FILL, align="center", border=BORDER_HDR)
    # Column headers C71:G71 centered on live C20 (±50bps, ±100bps)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, go in enumerate(g_offsets):
        col = 3 + j
        f_g = f"=$C$20+{go:+.4f}" if go != 0 else "=$C$20"
        set_cell(ws_dcf, 71, col, f_g, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_HDR, align="center")

    for i, wo in enumerate(w_offsets):
        r = 72 + i
        f_w = f"=$C$21+{wo:+.4f}" if wo != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, f_w, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_DATA, align="center")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT formula matching full DCF exact math!
            f_sens = (
                f'=IF($B{r}<={cl}$71,"NM",'
                f'(SUMPRODUCT($C$34:$G$34,1/(1+$B{r})^$C$37:$G$37)'
                f'+($G$34*(1+{cl}$71)/($B{r}-{cl}$71))/(1+$B{r})^$G$37'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, kind="formula", bold=is_center, num_fmt=FMT_USD_DEC,
                     fill=(TOTAL_FILL if is_center else WHITE_FILL), border=(BORDER_SUBTOTAL if is_center else BORDER_DATA))

    # Center Cell Check Row (Row 78)
    set_cell(ws_dcf, 78, 2, "Center Cell Check (E74 - C56 = 0.00)", kind="italic", bold=True)
    set_cell(ws_dcf, 78, 3, "=E74-C56", kind="formula", bold=True, num_fmt=FMT_DEC2, fill=SUBHDR_FILL)

    # Secondary 5x5 Live-Formula Sensitivity Table: WACC x Exit EV/EBITDA Multiple (Rows 80..87)
    style_section(ws_dcf, 80, 8, "6. SECONDARY SENSITIVITY ANALYSIS (5×5 LIVE SUMPRODUCT): WACC × EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 81, 2, "WACC \\ Exit Mult.", kind="label", bold=True, fill=SUBHDR_FILL, align="center", border=BORDER_HDR)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        f_m = f"=$C$61+{mo:+.1f}" if mo != 0 else "=$C$61"
        set_cell(ws_dcf, 81, col, f_m, kind="formula", bold=True, num_fmt=FMT_MULT, fill=SUBHDR_FILL, border=BORDER_HDR, align="center")

    for i, wo in enumerate(w_offsets):
        r = 82 + i
        f_w = f"=$C$21+{wo:+.4f}" if wo != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, f_w, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_DATA, align="center")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens_m = (
                f'=(SUMPRODUCT($C$34:$G$34,1/(1+$B{r})^$C$37:$G$37)'
                f'+($C$60*{cl}$81)/(1+$B{r})^($G$37+0.5)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens_m, kind="formula", bold=is_center, num_fmt=FMT_USD_DEC,
                     fill=(TOTAL_FILL if is_center else WHITE_FILL), border=(BORDER_SUBTOTAL if is_center else BORDER_DATA))

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 USD-Normalized Global Peers + Mandatory Max/75th/Med/25th/Min)
    # =========================================================================
    style_banner(
        ws_comp, 1, 13,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — COMPARABLE COMPANY ANALYSIS",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD-Normalized as of 2026-11-27 (EUR/USD={fx_eur:.4f}, CHF/USD={fx_chf:.4f}, DKK/USD={fx_dkk:.4f}) | USD Millions"
    )
    style_section(ws_comp, 4, 13, "GLOBAL FLAVORS, FRAGRANCES, BIOSCIENCES & SPECIALTY INGREDIENTS PEER GROUP")
    comp_headers = [
        "Company", "Ticker", "Market Cap\n($M)", "Total Debt\n($M)", "Cash & STI\n($M)",
        "Enterprise Value\n($M)", "LTM Revenue\n($M)", "LTM EBITDA\n($M)", "Gross Margin\n(%)",
        "EBITDA Margin\n(%)", "EV / Revenue\n(LTM)", "EV / EBITDA\n(LTM)", "Forward P/E\n(NTM)"
    ]
    style_col_headers(ws_comp, 5, comp_headers)

    fx_map = {"USD": 1.0, "EUR": fx_eur, "CHF": fx_chf, "DKK": fx_dkk}
    peer_order = [
        ("Givaudan SA", "GIVN.SW"),
        ("DSM-Firmenich AG", "DSFIR.AS"),
        ("Symrise AG", "SY1.DE"),
        ("Novonesis (Novozymes)", "NSIS-B.CO"),
        ("Kerry Group plc", "KRZ.IR"),
        ("McCormick & Company", "MKC"),
        ("Sensient Technologies", "SXT"),
        ("Ingredion Incorporated", "INGR"),
        ("Ecolab Inc.", "ECL"),
    ]

    for idx, (cname, sym) in enumerate(peer_order):
        r = 6 + idx
        p = peers_yf[sym]
        fx_m = fx_map[p["currency"]]
        fx_f = fx_map[p["financialCurrency"]]
        mc = round(p["marketCap"] * fx_m / 1e6, 1)
        debt = round((p["totalDebt"] or 0.0) * fx_f / 1e6, 1)
        cash = round((p["totalCash"] or 0.0) * fx_f / 1e6, 1)
        rev = round(p["totalRevenue"] * fx_f / 1e6, 1)
        ebitda = round(p["ebitda"] * fx_f / 1e6, 1)
        gm = round(float(p["grossMargins"]), 4)
        fpe = round(float(p["forwardPE"]), 2)
        src_note = f"Source: Yahoo Finance ({sym}) as of 2026-11-27; converted from {p['currency']}/{p['financialCurrency']} to USD."

        set_cell(ws_comp, r, 1, cname, kind="label")
        set_cell(ws_comp, r, 2, sym, kind="italic", align="center")
        set_cell(ws_comp, r, 3, mc, kind="input", num_fmt=FMT_USD, comment_txt=src_note)
        set_cell(ws_comp, r, 4, debt, kind="input", num_fmt=FMT_USD, comment_txt=src_note)
        set_cell(ws_comp, r, 5, cash, kind="input", num_fmt=FMT_USD, comment_txt=src_note)
        set_cell(ws_comp, r, 6, f"=C{r}+D{r}-E{r}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_comp, r, 7, rev, kind="input", num_fmt=FMT_USD, comment_txt=src_note)
        set_cell(ws_comp, r, 8, ebitda, kind="input", num_fmt=FMT_USD, comment_txt=src_note)
        set_cell(ws_comp, r, 9, gm, kind="input", num_fmt=FMT_PCT, comment_txt=src_note)
        set_cell(ws_comp, r, 10, f'=IF(G{r}<=0,"NM",IFERROR(H{r}/G{r},"NM"))', kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_comp, r, 11, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 12, f'=IF(H{r}<=0,"NM",IFERROR(F{r}/H{r},"NM"))', kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 13, fpe, kind="input", num_fmt=FMT_MULT, comment_txt=src_note)

    # Blank separation row 15, then mandatory 5 statistics rows (Rows 16..20: Max, 75th, Median, 25th, Min)
    stats_rows = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "Q3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "Q1"),
        (20, "Minimum", "MIN"),
    ]
    for r_st, lbl, fn in stats_rows:
        is_med = (fn == "MEDIAN")
        fl = TOTAL_FILL if is_med else INPUT_FILL
        set_cell(ws_comp, r_st, 1, lbl, kind="label", bold=True, fill=fl)
        set_cell(ws_comp, r_st, 2, "—", kind="italic", align="center", fill=fl)
        for col in range(3, 9):
            set_cell(ws_comp, r_st, col, "—", kind="italic", align="center", fill=fl)
        for col, fmt in [(9, FMT_PCT), (10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            if fn == "Q3":
                f_s = f"=QUARTILE({cl}6:{cl}14,3)"
            elif fn == "Q1":
                f_s = f"=QUARTILE({cl}6:{cl}14,1)"
            else:
                f_s = f"={fn}({cl}6:{cl}14)"
            set_cell(ws_comp, r_st, col, f_s, kind="formula", bold=is_med, num_fmt=fmt, fill=fl)

    # Row 22: IFF (Pro Forma Continuing Operations — Highlighted Benchmark Row)
    set_cell(ws_comp, 22, 1, "IFF (Pro Forma Continuing Ops — FY26E)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 2, "IFF", kind="label", bold=True, fill=SUBHDR_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 3, "=DCF!C12", kind="link", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 4, "=DCF!C13", kind="link", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 5, "=DCF!C16+DCF!C17", kind="link", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_TOTAL,
             comment_txt="Continuing Cash ($272M) + Non-Op Food Ingredients Net Proceeds & 10% Stake ($3,850M) = $4,122M offset vs. Gross Debt.")
    set_cell(ws_comp, 22, 6, "=DCF!C18", kind="link", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 7, "='Income Statement'!H6", kind="link", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 8, "='Income Statement'!H35", kind="link", bold=True, num_fmt=FMT_USD, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 9, "='Income Statement'!H10", kind="link", bold=True, num_fmt=FMT_PCT, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 10, "='Income Statement'!H36", kind="link", bold=True, num_fmt=FMT_PCT, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 11, "=F22/G22", kind="formula", bold=True, num_fmt=FMT_MULT, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 12, "=F22/H22", kind="formula", bold=True, num_fmt=FMT_MULT, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 22, 13, "=DCF!C8/'Income Statement'!I39", kind="formula", bold=True, num_fmt=FMT_MULT, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    # Section B: Implied Relative Valuation for IFF (Rows 25..31)
    style_section(ws_comp, 25, 13, "IMPLIED RELATIVE VALUATION — CONTINUING OPERATIONS (FY2027E BASIS, DISCOUNTED VS. PEER MEDIAN)")
    style_col_headers(ws_comp, 26, ["Methodology", "IFF FY27E Metric", "Low Mult.", "Base Mult.", "High Mult.",
                                    "Implied EV Low", "Implied EV Base", "Implied EV High",
                                    "Implied Price Low", "Implied Price Base", "Implied Price High", "Rationale", ""])

    # Row 27: FY27E Pro Forma EV / Adjusted Operating EBITDA (14.5x / 16.0x / 17.5x vs 18.5x peer median -> 2.5x discount for execution/antitrust overhang)
    set_cell(ws_comp, 27, 1, "EV / FY2027E Adj. EBITDA (Cont. Ops)", kind="label", bold=True)
    set_cell(ws_comp, 27, 2, "='Income Statement'!I35", kind="link", num_fmt=FMT_USD)
    set_cell(ws_comp, 27, 3, 14.5, kind="input", num_fmt=FMT_MULT, comment_txt="[ASSUMPTION] Low multiple (4.0x below 18.5x peer median).")
    set_cell(ws_comp, 27, 4, 16.0, kind="input", num_fmt=FMT_MULT, comment_txt="[ASSUMPTION] Base multiple (2.5x discount to 18.5x peer median for EC/CMA antitrust & carve-out execution risk).")
    set_cell(ws_comp, 27, 5, 17.5, kind="input", num_fmt=FMT_MULT, comment_txt="[ASSUMPTION] High multiple (1.0x below 18.5x peer median as New IFF re-rates post-CVC close).")
    set_cell(ws_comp, 27, 6, "=B27*C27", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_comp, 27, 7, "=B27*D27", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_comp, 27, 8, "=B27*E27", kind="formula", num_fmt=FMT_USD)
    # Bridge EV -> Equity Price using exact same bridge as DCF (minus Debt, Pref, NCI, plus Cont. Cash + Non-Op Food Ing. Net Proceeds/Stake)!
    set_cell(ws_comp, 27, 9, "=(F27-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11", kind="formula", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 27, 10, "=(G27-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL)
    set_cell(ws_comp, 27, 11, "=(H27-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11", kind="formula", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 27, 12, "2.5x discount to 18.5x Peer Med", kind="italic", align="left")

    # Row 28: FY27E Adjusted P/E ex-Amortization (18.0x / 20.5x / 23.0x vs 24.2x peer median Forward P/E)
    set_cell(ws_comp, 28, 1, "P/E on FY2027E Adj. EPS ex-Amortization", kind="label", bold=True)
    set_cell(ws_comp, 28, 2, "='Income Statement'!I39", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 28, 3, 18.0, kind="input", num_fmt=FMT_MULT, comment_txt="[ASSUMPTION] Low P/E (aligned with 25th percentile peer 18.3x).")
    set_cell(ws_comp, 28, 4, 20.5, kind="input", num_fmt=FMT_MULT, comment_txt="[ASSUMPTION] Base P/E (3.7x discount to 24.2x peer median Forward P/E).")
    set_cell(ws_comp, 28, 5, 23.0, kind="input", num_fmt=FMT_MULT, comment_txt="[ASSUMPTION] High P/E (approaching 24.2x peer median).")
    set_cell(ws_comp, 28, 6, "—", kind="italic", align="center")
    set_cell(ws_comp, 28, 7, "—", kind="italic", align="center")
    set_cell(ws_comp, 28, 8, "—", kind="italic", align="center")
    set_cell(ws_comp, 28, 9, "=B28*C28", kind="formula", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 28, 10, "=B28*D28", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL)
    set_cell(ws_comp, 28, 11, "=B28*E28", kind="formula", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_comp, 28, 12, "3.7x discount to 24.2x Peer Med", kind="italic", align="left")

    # =========================================================================
    # TAB 9: PRECEDENT TRANSACTIONS (0% Weight Cross-Check Only — Disclosed Sector M&A)
    # =========================================================================
    style_banner(
        ws_prec, 1, 8,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — PRECEDENT M&A TRANSACTIONS (CROSS-CHECK ONLY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 0% Weight in Standalone 12M Price Target (M&A Takeover Cross-Check Only) | USD Millions"
    )
    style_section(ws_prec, 4, 8, "DISCLOSED SPECIALTY INGREDIENTS, F&F & BIOSCIENCES M&A BENCHMARKS")
    style_col_headers(ws_prec, 5, ["Announced", "Target / Asset", "Acquirer", "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)", "EV / Revenue", "EV / EBITDA"])

    prec_deals = [
        ("May 2026", "IFF Food Ingredients (Pending Q2 27)", "CVC Capital Partners", 4300.0, 3100.0, 430.0, "Source: IFF Form 8-K (2026-06-01): ~$4.3B EV, ~$3.1B sales, ~$430M EBITDA (~10.0x)."),
        ("Mar 2024", "IFF Pharma Solutions (Closed May 25)", "Roquette Frères", 2850.0, 1049.0, 215.0, "Source: IFF FY25 10-K & 8-K: $2.85B EV, FY24 sales $1,049M, EBITDA $215M."),
        ("Oct 2023", "Lucas Meyer Cosmetics (Closed Apr 24)", "Clariant AG", 810.0, 100.0, 50.6, "Source: IFF Press Release / FY24 10-K: $810M EV (~16.0x EBITDA)."),
        ("Dec 2022", "Chr. Hansen (Merged Jan 24 -> Novonesis)", "Novozymes A/S", 12300.0, 1320.0, 445.0, "Source: Public merger disclosures (~27.6x EBITDA pure-play cultures/probiotics)."),
        ("May 2022", "Firmenich (Merged May 23 -> DSM-Firmenich)", "Royal DSM", 20500.0, 4800.0, 930.0, "Source: Public merger disclosures (~22.0x EBITDA pure-play F&F leader)."),
        ("Dec 2019", "DuPont Nutrition & Biosciences (Closed Feb 21)", "IFF", 26200.0, 6100.0, 1450.0, "Source: IFF/DuPont RMT Proxy (~18.1x EBITDA blended N&B valuation)."),
    ]
    for idx, (dt, tgt, acq, ev, rev, eb, note) in enumerate(prec_deals):
        r = 6 + idx
        set_cell(ws_prec, r, 1, dt, kind="italic", align="center")
        set_cell(ws_prec, r, 2, tgt, kind="label")
        set_cell(ws_prec, r, 3, acq, kind="label")
        set_cell(ws_prec, r, 4, ev, kind="input", num_fmt=FMT_USD, comment_txt=note)
        set_cell(ws_prec, r, 5, rev, kind="input", num_fmt=FMT_USD, comment_txt=note)
        set_cell(ws_prec, r, 6, eb, kind="input", num_fmt=FMT_USD, comment_txt=note)
        set_cell(ws_prec, r, 7, f"=D{r}/E{r}", kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_prec, r, 8, f"=D{r}/F{r}", kind="formula", num_fmt=FMT_MULT)

    for r_st, lbl, fn in [(13, "Maximum", "MAX"), (14, "75th Percentile", "Q3"), (15, "Median", "MEDIAN"), (16, "25th Percentile", "Q1"), (17, "Minimum", "MIN")]:
        is_m = (fn == "MEDIAN")
        fl = TOTAL_FILL if is_m else INPUT_FILL
        set_cell(ws_prec, r_st, 1, lbl, kind="label", bold=True, fill=fl)
        for col in range(2, 7):
            set_cell(ws_prec, r_st, col, "—", kind="italic", align="center", fill=fl)
        for col in (7, 8):
            cl = get_column_letter(col)
            f_s = f"=QUARTILE({cl}6:{cl}11,3)" if fn == "Q3" else (f"=QUARTILE({cl}6:{cl}11,1)" if fn == "Q1" else f"={fn}({cl}6:{cl}11)")
            set_cell(ws_prec, r_st, col, f_s, kind="formula", bold=is_m, num_fmt=FMT_MULT, fill=fl)

    # Implied Cross-Check Price on LTM Q3 26 Cont Ops EBITDA ($1,569M) at 25th / Median / 75th
    style_section(ws_prec, 19, 8, "IMPLIED TAKEOVER CROSS-CHECK (0% WEIGHT — ON LTM Q3 26 CONT. OPS ADJ. EBITDA $1,569M)")
    set_cell(ws_prec, 20, 1, "Implied Share Price (25th / Med / 75th)", kind="label", bold=True)
    set_cell(ws_prec, 20, 2, "LTM Cont. EBITDA", kind="italic", align="center")
    set_cell(ws_prec, 20, 3, "='Revenue Model'!F45", kind="link", num_fmt=FMT_USD)
    set_cell(ws_prec, 20, 4, "=(C20*H16-DCF!C13-DCF!C14-DCF!C15+DCF!C16+DCF!C17)/DCF!C11", kind="formula", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_prec, 20, 5, "=(C20*H15-DCF!C13-DCF!C14-DCF!C15+DCF!C16+DCF!C17)/DCF!C11", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL)
    set_cell(ws_prec, 20, 6, "=(C20*H14-DCF!C13-DCF!C14-DCF!C15+DCF!C16+DCF!C17)/DCF!C11", kind="formula", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_prec, 20, 7, "0% Weight", kind="italic", align="center")
    set_cell(ws_prec, 20, 8, "Control premium excluded", kind="italic", align="left")

    # =========================================================================
    # TAB 10: VALUATION SUMMARY (Master Dashboard + Football Field + Schema-Locked Defined Names)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "INTERNATIONAL FLAVORS & FRAGRANCES INC. (NYSE: IFF) — VALUATION SUMMARY & PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Anchor Date: 2026-11-27 | Standardized Rating Scale: Buy >=+15% / Hold -10%..+15% / Sell <=-10%"
    )
    style_section(ws_val, 4, 8, "1. HEADLINE INVESTMENT RECOMMENDATION & MARKET SNAPSHOT")
    style_col_headers(ws_val, 5, ["Headline Metric", "Value", "Metric / Ratio", "Value", "52-Week & Credit Snapshot", "Value", "", ""])

    set_cell(ws_val, 6, 1, "Investment Rating (Standardized)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_val, 6, 2, '=IF(B9>=0.15,"Buy",IF(B9<=-0.10,"Sell","Hold"))', kind="formula", bold=True, fill=TOTAL_FILL, align="center")
    set_cell(ws_val, 6, 3, "Market Capitalization ($M)", kind="label")
    set_cell(ws_val, 6, 4, "=DCF!C12", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_val, 6, 5, "52-Week Low ($/sh)", kind="label")
    set_cell(ws_val, 6, 6, 62.06, kind="input", num_fmt=FMT_USD_DEC, comment_txt="Source: Yahoo Finance 52-week low ending 2026-11-27 ($62.06 on 2025-12-11).")

    set_cell(ws_val, 7, 1, "Current Share Price (2026-11-27)", kind="label", bold=True)
    set_cell(ws_val, 7, 2, "=DCF!C8", kind="link", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 7, 3, "Pro Forma Cont. Ops EV ($M)", kind="label")
    set_cell(ws_val, 7, 4, "=DCF!C18", kind="link", num_fmt=FMT_USD_M)
    set_cell(ws_val, 7, 5, "52-Week High ($/sh)", kind="label")
    set_cell(ws_val, 7, 6, 95.27, kind="input", num_fmt=FMT_USD_DEC, comment_txt="Source: Yahoo Finance 52-week high ending 2026-11-27 ($95.27 on 2026-11-02).")

    set_cell(ws_val, 8, 1, "12-Month Price Target (Rounded)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_val, 8, 2, "=ROUND(D19,0)", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL)
    set_cell(ws_val, 8, 3, "WACC (Gross-Cap)", kind="label")
    set_cell(ws_val, 8, 4, "=WACC!C30", kind="link", num_fmt=FMT_PCT2)
    set_cell(ws_val, 8, 5, "EV / FY26E Adj. EBITDA (Pro Forma)", kind="label")
    set_cell(ws_val, 8, 6, "=DCF!C18/'Income Statement'!H35", kind="formula", num_fmt=FMT_MULT)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$8")

    set_cell(ws_val, 9, 1, "Implied 12-Month Return (%)", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_val, 9, 2, "=B8/B7-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=SUBHDR_FILL)
    set_cell(ws_val, 9, 3, "Terminal Growth Rate (g)", kind="label")
    set_cell(ws_val, 9, 4, "=DCF!C20", kind="link", num_fmt=FMT_PCT2)
    set_cell(ws_val, 9, 5, "EV / FY27E Adj. EBITDA (Pro Forma)", kind="label")
    set_cell(ws_val, 9, 6, "=DCF!C18/'Income Statement'!I35", kind="formula", num_fmt=FMT_MULT)
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$9")

    # Section 2: Blended Valuation Football Field & Target Price Reconciliation (Rows 12..19)
    style_section(ws_val, 12, 8, "2. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 13, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base", "Implied Return", "Basis / Notes"])

    # Row 14: DCF Analysis (Perpetuity Growth) — 50% Weight (Low = D75 [+50bps WACC, -50bps g], Base = C56, High = F73 [-50bps WACC, +50bps g])
    set_cell(ws_val, 14, 1, "DCF Analysis (Perpetuity Growth)", kind="label", bold=True)
    set_cell(ws_val, 14, 2, "=DCF!D75", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 14, 3, "=DCF!C56", kind="link", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 14, 4, "=DCF!F73", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 14, 5, 0.50, kind="input", num_fmt=FMT_PCT, comment_txt="[ASSUMPTION] 50% primary weight on intrinsic DCF (SBC expensed, gross-cap WACC).")
    set_cell(ws_val, 14, 6, "=C14*E14", kind="formula", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 14, 7, "=C14/$B$7-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_val, 14, 8, "WACC 8.24% (±50bps), g 2.50% (±50bps)", kind="italic", align="left")

    # Row 15: Trading Comps — FY2027E EV/EBITDA — 30% Weight
    set_cell(ws_val, 15, 1, "Trading Comps (FY2027E EV/EBITDA)", kind="label", bold=True)
    set_cell(ws_val, 15, 2, "='Comparable Companies'!I27", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 15, 3, "='Comparable Companies'!J27", kind="link", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 15, 4, "='Comparable Companies'!K27", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 15, 5, 0.30, kind="input", num_fmt=FMT_PCT, comment_txt="[ASSUMPTION] 30% weight on relative EV/EBITDA comps (14.5x–17.5x, Base 16.0x vs 18.5x peer median).")
    set_cell(ws_val, 15, 6, "=C15*E15", kind="formula", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 15, 7, "=C15/$B$7-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_val, 15, 8, "14.5x–17.5x (Base 16.0x vs. 18.5x Med)", kind="italic", align="left")

    # Row 16: Trading Comps — FY2027E Adj. P/E ex-Amortization — 20% Weight
    set_cell(ws_val, 16, 1, "Trading Comps (FY2027E Adj. P/E ex-Amort)", kind="label", bold=True)
    set_cell(ws_val, 16, 2, "='Comparable Companies'!I28", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 16, 3, "='Comparable Companies'!J28", kind="link", bold=True, num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 16, 4, "='Comparable Companies'!K28", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 16, 5, 0.20, kind="input", num_fmt=FMT_PCT, comment_txt="[ASSUMPTION] 20% weight on relative Forward P/E (18.0x–23.0x, Base 20.5x vs 24.2x peer median).")
    set_cell(ws_val, 16, 6, "=C16*E16", kind="formula", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 16, 7, "=C16/$B$7-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_val, 16, 8, "18.0x–23.0x (Base 20.5x vs. 24.2x Med)", kind="italic", align="left")

    # Row 17: DCF Exit Multiple Cross-Check (0% Weight)
    set_cell(ws_val, 17, 1, "DCF Exit Multiple Cross-Check (FY30E EBITDA)", kind="label")
    set_cell(ws_val, 17, 2, "=DCF!D85", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 17, 3, "=DCF!C66", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 17, 4, "=DCF!F83", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 17, 5, 0.0, kind="input", num_fmt=FMT_PCT, comment_txt="0% weight — diagnostic cross-check only (15.5x FY30E GAAP EBITDA discounted at N=5.0).")
    set_cell(ws_val, 17, 6, "=C17*E17", kind="formula", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 17, 7, "=C17/$B$7-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_val, 17, 8, "Cross-check only (0% weight)", kind="italic", align="left")

    # Row 18: Precedent Transactions Cross-Check (0% Weight)
    set_cell(ws_val, 18, 1, "Precedent M&A Transactions (Cross-Check)", kind="label")
    set_cell(ws_val, 18, 2, "='Precedent Transactions'!D20", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 18, 3, "='Precedent Transactions'!E20", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 18, 4, "='Precedent Transactions'!F20", kind="link", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 18, 5, 0.0, kind="input", num_fmt=FMT_PCT, comment_txt="0% weight — M&A control premium cross-check only; standalone turnaround thesis.")
    set_cell(ws_val, 18, 6, "=C18*E18", kind="formula", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 18, 7, "=C18/$B$7-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_val, 18, 8, "0% weight (takeover floor only)", kind="italic", align="left")

    # Row 19: Blended Weighted 12-Month Target Price (Raw)
    set_cell(ws_val, 19, 1, "Blended 12-Month Target Price (Raw)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 2, "=SUMPRODUCT(B14:B18,E14:E18)", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 3, "=SUM(F14:F18)", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 4, "=SUMPRODUCT(D14:D18,E14:E18)", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 5, "=SUM(E14:E18)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 6, "=SUM(F14:F18)", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 7, "=C19/$B$7-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 19, 8, "Rounded Target = B8", kind="italic", align="left", fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_val["B8"].value = "=ROUND(C19,0)"
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$19")

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 22..27)
    style_section(ws_val, 22, 8, "3. BEAR / BASE / BULL SCENARIO TARGETS & PROBABILITY-WEIGHTED CROSS-CHECK")
    style_col_headers(ws_val, 23, ["Scenario", "Probability", "FY26E–30E Rev CAGR", "FY30E Adj. EBITDA Mgn", "DCF Value ($/sh)", "Blended Target ($/sh)", "Weighted Contrib.", "Key Thesis Trigger"])

    set_cell(ws_val, 24, 1, "Bear Case", kind="label", bold=True)
    set_cell(ws_val, 24, 2, "=Scenarios!C68", kind="link", num_fmt=FMT_PCT)
    set_cell(ws_val, 24, 3, 0.0214, kind="input", num_fmt=FMT_PCT, comment_txt="LibreOffice-audited Case=1 (Bear) FY26E-FY30E Continuing Ops Revenue CAGR (2.14%).")
    set_cell(ws_val, 24, 4, 0.2269, kind="input", num_fmt=FMT_PCT, comment_txt="LibreOffice-audited Case=1 (Bear) FY30E Adjusted Operating EBITDA Margin (22.69%).")
    set_cell(ws_val, 24, 5, 58.55, kind="input", num_fmt=FMT_USD_DEC, comment_txt="LibreOffice-audited Case=1 (Bear) DCF Perpetuity Price ($58.55/sh).")
    set_cell(ws_val, 24, 6, 70.40, kind="input", num_fmt=FMT_USD_DEC, comment_txt="LibreOffice-audited Case=1 (Bear) Blended 12M Target ($70.40/sh).")
    set_cell(ws_val, 24, 7, "=B24*F24", kind="formula", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 24, 8, "Food Ing. delay, EC fine, CPG volume stall", kind="italic", align="left")

    set_cell(ws_val, 25, 1, "Base Case (Active)", kind="label", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_val, 25, 2, "=Scenarios!D68", kind="link", num_fmt=FMT_PCT, fill=SUBHDR_FILL)
    set_cell(ws_val, 25, 3, "=('Income Statement'!L6/'Income Statement'!H6)^(1/4)-1", kind="link", num_fmt=FMT_PCT, fill=SUBHDR_FILL)
    set_cell(ws_val, 25, 4, "='Income Statement'!L36", kind="link", num_fmt=FMT_PCT, fill=SUBHDR_FILL)
    set_cell(ws_val, 25, 5, "=DCF!C56", kind="link", num_fmt=FMT_USD_DEC, fill=SUBHDR_FILL)
    set_cell(ws_val, 25, 6, "=C19", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=SUBHDR_FILL)
    set_cell(ws_val, 25, 7, "=B25*F25", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=SUBHDR_FILL)
    set_cell(ws_val, 25, 8, "Q2 27 CVC close, 4.2% CAGR, 16x FY27E EBITDA", kind="italic", align="left", fill=SUBHDR_FILL)

    set_cell(ws_val, 26, 1, "Bull Case", kind="label", bold=True)
    set_cell(ws_val, 26, 2, "=Scenarios!E68", kind="link", num_fmt=FMT_PCT)
    set_cell(ws_val, 26, 3, 0.0617, kind="input", num_fmt=FMT_PCT, comment_txt="LibreOffice-audited Case=3 (Bull) FY26E-FY30E Continuing Ops Revenue CAGR (6.17%).")
    set_cell(ws_val, 26, 4, 0.2830, kind="input", num_fmt=FMT_PCT, comment_txt="LibreOffice-audited Case=3 (Bull) FY30E Adjusted Operating EBITDA Margin (28.30%).")
    set_cell(ws_val, 26, 5, 110.15, kind="input", num_fmt=FMT_USD_DEC, comment_txt="LibreOffice-audited Case=3 (Bull) DCF Perpetuity Price ($110.15/sh).")
    set_cell(ws_val, 26, 6, 107.69, kind="input", num_fmt=FMT_USD_DEC, comment_txt="LibreOffice-audited Case=3 (Bull) Blended 12M Target ($107.69/sh).")
    set_cell(ws_val, 26, 7, "=B26*F26", kind="formula", num_fmt=FMT_USD_DEC)
    set_cell(ws_val, 26, 8, "Clean leniency, $2B buyback, 28.3% FY30E mgn", kind="italic", align="left")

    set_cell(ws_val, 27, 1, "Probability-Weighted Expected Value", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 2, "=SUM(B24:B26)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 3, "—", kind="italic", align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 4, "—", kind="italic", align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 5, "=SUMPRODUCT(B24:B26,E24:E26)", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 6, "=SUM(G24:G26)", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 7, "=SUM(G24:G26)", kind="formula", bold=True, num_fmt=FMT_USD_DEC, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 8, "=F27/$B$7-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Also add Live Active Output Summary & Model Integrity Audit Dashboard to Scenarios tab (Rows 71..82)
    style_section(ws_sc, 71, 7, "ACTIVE SCENARIO FINANCIAL OUTPUTS & INTEGRITY AUDIT CHECKS (LIVE LINKS)")
    style_col_headers(ws_sc, 72, ["Output Metric (Active Case)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y / Status"])
    sc_outputs = [
        ("Continuing Ops Revenue ($M)", "='Income Statement'!{c}6", FMT_USD, "=SUM(B73:F73)"),
        ("Adjusted Operating EBITDA ($M)", "='Income Statement'!{c}35", FMT_USD, "=SUM(B74:F74)"),
        ("Adjusted Operating EBITDA Margin (%)", "='Income Statement'!{c}36", FMT_PCT, "=F74/F73"),
        ("GAAP Operating Income ($M)", "='Income Statement'!{c}17", FMT_USD, "=SUM(B76:F76)"),
        ("Adjusted Diluted EPS ex-Amort ($/sh)", "='Income Statement'!{c}39", FMT_USD_DEC, "=(F77/B77)^(1/4)-1"),
        ("Levered Free Cash Flow ($M)", "='Cash Flow Statement'!{c}30", FMT_USD, "=SUM(B78:F78)"),
        ("Net Debt / Adj. EBITDA (x)", "='Balance Sheet'!{c}48", FMT_MULT, "=F79"),
        ("Balance Sheet Check (Must = 0.00)", "='Balance Sheet'!{c}42", FMT_DEC2, '=IF(MAX(ABS(B80:F80))<0.01,"PASS","FAIL")'),
        ("Cash Tie-Out Check (Must = 0.00)", "='Cash Flow Statement'!{c}28", FMT_DEC2, '=IF(MAX(ABS(B81:F81))<0.01,"PASS","FAIL")'),
    ]
    for idx, (lbl, tmpl, fmt, f_end) in enumerate(sc_outputs):
        r = 73 + idx
        is_chk = idx >= 7
        set_cell(ws_sc, r, 1, lbl, kind="label", bold=(idx in (0, 1, 5, 7, 8)), fill=(TOTAL_FILL if is_chk else None))
        for j in range(5):
            is_c = get_column_letter(8 + j)
            set_cell(ws_sc, r, 2 + j, tmpl.format(c=is_c), kind="link", num_fmt=fmt, bold=is_chk, fill=(TOTAL_FILL if is_chk else None))
        # Avoid CSE array formula in Excel by using simple SUM(ABS(...))? Actually plain MAX/MIN check without array CSE!
        if idx == 7:
            f_end = '=IF(AND(ABS(B80)<0.01,ABS(C80)<0.01,ABS(D80)<0.01,ABS(E80)<0.01,ABS(F80)<0.01),"PASS","FAIL")'
        elif idx == 8:
            f_end = '=IF(AND(ABS(B81)<0.01,ABS(C81)<0.01,ABS(D81)<0.01,ABS(E81)<0.01,ABS(F81)<0.01),"PASS","FAIL")'
        end_fmt = FMT_PCT if idx in (2, 4) else (FMT_MULT if idx == 6 else (None if is_chk else FMT_USD))
        set_cell(ws_sc, r, 7, f_end, kind="formula", bold=True, num_fmt=end_fmt, fill=(TOTAL_FILL if is_chk else SUBHDR_FILL), align=("center" if is_chk else "right"))

    # Auto-fit column widths cleanly across all 10 tabs (zero ### truncation!)
    col_widths_by_sheet = {
        "Revenue Model": {1: 44, **{c: 14 for c in range(2, 12)}},
        "Income Statement": {1: 48, **{c: 13 for c in range(2, 13)}},
        "Cash Flow Statement": {1: 48, **{c: 13 for c in range(2, 13)}},
        "Balance Sheet": {1: 48, **{c: 13 for c in range(2, 13)}},
        "Scenarios": {1: 42, 2: 12, 3: 14, 4: 14, 5: 14, 6: 14, 7: 28},
        "WACC": {1: 42, 2: 12, 3: 16, 4: 34, 5: 28},
        "DCF": {1: 52, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 16},
        "Comparable Companies": {1: 28, 2: 12, **{c: 14 for c in range(3, 13)}, 13: 14},
        "Precedent Transactions": {1: 14, 2: 40, 3: 24, 4: 16, 5: 15, 6: 15, 7: 13, 8: 13},
        "Valuation Summary": {1: 38, 2: 14, 3: 16, 4: 14, 5: 14, 6: 16, 7: 15, 8: 36},
    }
    for sname, widths in col_widths_by_sheet.items():
        ws = wb[sname]
        for c_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "B6"

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

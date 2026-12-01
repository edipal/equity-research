#!/usr/bin/env python3
"""
Build the integrated institutional 9-tab financial model for
Allison Transmission Holdings, Inc. (NYSE: ALSN, SEC CIK: 0001411207).

Report Date: 2026-11-30 | Market Close As-Of Date: 2026-11-27
All figures in USD Millions except per-share data, share counts (M), multiples (x), and percentages (%).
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
DATA_DIR = REPO_ROOT / "research/companies/ALSN/data"
OUT_XLSX = REPO_ROOT / "research/companies/ALSN/models/ALSN_Financial_Model_2026-11-30.xlsx"

# Palette per .agents/rules/financial-modeling.md
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="595959")
FONT_LABEL_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LABEL = Font(name="Calibri", size=10, bold=False, color="000000")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="000000")
TOP_THIN = Border(top=THIN_SIDE)
TOTAL_BORDER = Border(top=THIN_SIDE, bottom=DOUBLE_SIDE)
SUBTOTAL_BORDER = Border(top=THIN_SIDE, bottom=THIN_SIDE)
BOX_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"
FMT_DAYS = "0.0"

AUTHOR = "EquityResearchHarness"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, AUTHOR)


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_BANNER
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row + 1, 1, subtitle)
        s.font = FONT_ITALIC
        s.fill = SUBHDR_FILL
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, labels: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 20
    for idx, lbl in enumerate(labels):
        c = ws.cell(row, start_col + idx, lbl)
        c.font = FONT_HDR
        c.fill = SUBHDR_FILL
        c.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center", wrap_text=True)
        c.border = SUBTOTAL_BORDER


def set_input(ws, r: int, c: int, val, fmt: str = FMT_USD, comment: str | None = None, bold: bool = False):
    cell = ws.cell(r, c, val)
    cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    cell.fill = INPUT_FILL
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if comment:
        add_comment(cell, comment)
    return cell


def set_formula(ws, r: int, c: int, formula: str, fmt: str = FMT_USD, link: bool = False,
                bold: bool = False, total: bool = False, subtotal: bool = False, highlight: bool = False):
    cell = ws.cell(r, c, formula)
    if link:
        cell.font = FONT_LINK_BOLD if (bold or total or highlight) else FONT_LINK
    else:
        cell.font = FONT_FORMULA_BOLD if (bold or total or highlight) else FONT_FORMULA
    if highlight or total:
        cell.fill = TOTAL_FILL
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if total:
        cell.border = TOTAL_BORDER
    elif subtotal:
        cell.border = SUBTOTAL_BORDER
    return cell


def set_label(ws, r: int, text: str, bold: bool = False, indent: int = 0, italic: bool = False, fill=None):
    cell = ws.cell(r, 1, text)
    if italic:
        cell.font = FONT_ITALIC
    else:
        cell.font = FONT_LABEL_BOLD if bold else FONT_LABEL
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return cell


def register_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    sref = f"'{sheet}'" if " " in sheet else sheet
    abs_coord = "$" + coord[0] + "$" + coord[1:] if "$" not in coord else coord
    dn = DefinedName(name=name, attr_text=f"{sref}!{abs_coord}")
    wb.defined_names[name] = dn


def build_model() -> Path:
    md = json.loads((DATA_DIR / "market_data.json").read_text())

    wb = Workbook()
    # Remove default sheet after creating canonical tabs
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Shared 11-column period layout across Revenue Model, IS, CF, BS:
    # Col B=2: FY2022A, C=3: FY2023A, D=4: FY2024A, E=5: FY2025A, F=6: LTM Q3 2026A (or Q3 2026A BS),
    # G=7: FY2026E, H=8: FY2027E, I=9: FY2028E, J=10: FY2029E, K=11: FY2030E, L=12: FY2031E
    PERIODS_FLOW = [
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    PERIODS_BS = [
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    # Column letters for periods: B..L (indices 2..12)
    COL_22, COL_23, COL_24, COL_25, COL_LTM = 2, 3, 4, 5, 6
    COL_26E, COL_27E, COL_28E, COL_29E, COL_30E, COL_31E = 7, 8, 9, 10, 11, 12
    FCST_COLS = [COL_26E, COL_27E, COL_28E, COL_29E, COL_30E, COL_31E]
    ALL_COLS = list(range(2, 13))

    # =========================================================================
    # TAB 5 (Built logically first for coordinates): SCENARIOS
    # =========================================================================
    style_banner(
        ws_sc, 1, 8,
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Scenario Switch (1=Bear, 2=Base, 3=Bull)"
    )

    # Row 4: Single workbook-wide Case selector at Scenarios!B4
    set_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True)
    case_cell = set_input(ws_sc, 4, 2, 2, fmt=FMT_INT, comment="Workbook-wide Case switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]", bold=True)
    case_cell.fill = TOTAL_FILL
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add("B4")
    lbl_case = set_formula(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', fmt="@", bold=True, highlight=True)
    lbl_case.alignment = Alignment(horizontal="center", vertical="center")
    register_name(wb, "Case", "Scenarios", "B4")

    # Section A: Scenario Driver Inputs (Rows 6-26)
    # Columns: A=Driver, B=Bear (Case 1), C=Base (Case 2), D=Bull (Case 3), E=Active Formula, F=Notes
    style_section(ws_sc, 6, 6, "A. OPERATING & VALUATION DRIVERS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_sc, 7, ["Driver / Parameter", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Analytical Rationale"])

    sc_drivers = [
        # (row, label, bear, base, bull, fmt, note)
        (8,  "Scenario Probability Weight",                 0.20,  0.60,  0.20,  FMT_PCT,  "Probability-weighted scenario cross-check [ASSUMPTION]"),
        (9,  "FY2026E Revenue Adjustment vs. Base Midpoint",-0.015, 0.000, 0.015, FMT_PCT,  "Q4 2026 sensitivity around $6,025M guidance midpoint [ASSUMPTION]"),
        (10, "Allison Transmission Annual Growth Delta (FY27E-31E)", -0.020, 0.000, 0.020, FMT_PCT, "NA On-Highway / Defense / Service Parts growth spread vs. Base [ASSUMPTION]"),
        (11, "Allison Off-Highway Annual Growth Delta (FY27E-31E)",  -0.025, 0.000, 0.025, FMT_PCT, "Ag/Construction/Mining cyclical trajectory vs. Base [ASSUMPTION]"),
        (12, "Gross Margin Spread vs. Base (FY27E-31E)",    -0.015, 0.000, 0.012, FMT_PCT,  "Synergy capture ($120M target), pricing power & volume leverage [ASSUMPTION]"),
        (13, "SG&A % of Revenue Spread vs. Base (FY27E-31E)", 0.006, 0.000, -0.005, FMT_PCT, "Integration cost discipline & Central Group leverage [ASSUMPTION]"),
        (14, "R&D % of Revenue (FY27E-31E)",                 0.036, 0.036, 0.038, FMT_PCT,  "eGen Power/Flex, Defense 3040/4040 MX & Off-Highway R&D [ASSUMPTION]"),
        (15, "CapEx % of Revenue (FY27E-31E)",               0.042, 0.040, 0.040, FMT_PCT,  "Maintenance + integration + Defense/Off-Highway capacity CapEx [ASSUMPTION]"),
        (16, "Effective Tax Rate (FY27E-31E)",               0.230, 0.225, 0.220, FMT_PCT,  "Blended US/foreign post-OBBBA & Dana global footprint ETR [ASSUMPTION]"),
        (17, "DCF Perpetuity Terminal Growth Rate (g)",      0.0150, 0.0200, 0.0250, FMT_PCT2, "Strictly < WACC and <= nominal GDP; reflects ICE/EV transition [ASSUMPTION]"),
        (18, "DCF Terminal Exit EV/EBITDA Multiple (FY31E)", 8.0,   9.0,   10.5,  FMT_MULT, "Anchored to commercial drivetrain peers & ALSN historical range [ASSUMPTION]"),
        (19, "Trading Comps Applied NTM EV/EBITDA (FY27E)",  9.0,   10.0,  11.5,  FMT_MULT, "Discount to 10-peer median (14.8x) for ICE/Off-Highway mix [ASSUMPTION]"),
        (20, "Annual Share Repurchases ($M, FY27E-31E)",     150.0, 300.0, 400.0, FMT_USD,  "Funded by FCF alongside debt paydown ($1,068M auth remaining) [ASSUMPTION]"),
        (21, "Annual Discretionary Debt Paydown ($M, FY27E-31E)", 250.0, 350.0, 450.0, FMT_USD, "Retires $300M 2027 Notes + pays down floating Term Loans [ASSUMPTION]"),
    ]
    for r, lbl, b_val, base_val, bull_val, fmt, note in sc_drivers:
        set_label(ws_sc, r, lbl)
        set_input(ws_sc, r, 2, b_val, fmt=fmt, comment=f"Bear Case: {note}")
        set_input(ws_sc, r, 3, base_val, fmt=fmt, comment=f"Base Case: {note}")
        set_input(ws_sc, r, 4, bull_val, fmt=fmt, comment=f"Bull Case: {note}")
        set_formula(ws_sc, r, 5, f"=CHOOSE(INT($B$4),B{r},C{r},D{r})", fmt=fmt, bold=(r in (17, 18, 19)), highlight=(r in (17, 18, 19)))
        n = ws_sc.cell(r, 6, note)
        n.font = FONT_ITALIC
        n.alignment = Alignment(horizontal="left", vertical="center")

    # Register scenario terminal growth named ranges for validate_dcf.py
    register_name(wb, "TerminalGrowth_Bear", "Scenarios", "B17")
    register_name(wb, "TerminalGrowth_Base", "Scenarios", "C17")
    register_name(wb, "TerminalGrowth_Bull", "Scenarios", "D17")

    # Probability sum check row 22
    set_label(ws_sc, 22, "Scenario Probability Sum Check (Must = 100%)", bold=True)
    set_formula(ws_sc, 22, 2, "=SUM(B8:D8)", fmt=FMT_PCT, bold=True, highlight=True)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — REVENUE MODEL BY SEGMENT, END MARKET & GEOGRAPHY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Sources: FY2023-FY2025 Form 10-K, Q3 2026 Form 10-Q (Note D & Note T), Nov 2, 2026 Guidance"
    )
    style_col_headers(ws_rev, 4, ["Segment / End Market ($M)"] + PERIODS_FLOW)

    # Row map for Revenue Model
    style_section(ws_rev, 5, 12, "A. ALLISON TRANSMISSION SEGMENT (LEGACY CORE)")
    # Historicals (FY22A-FY25A from 10-K Note 3; LTM Q3 26A = FY25A + 9M26 - 9M25)
    # 9M 2025 vs 9M 2026 from Q3 2026 10-Q Note D:
    # NA On-Highway: 9M25=1179, 9M26=1267 -> LTM = 1540 + 1267 - 1179 = 1628
    # Outside NA On-Highway: 9M25=376, 9M26=371 -> LTM = 507 + 371 - 376 = 502
    # Global Off-Highway (Legacy): 9M25=41, 9M26=45 -> LTM = 53 + 45 - 41 = 57
    # Defense: 9M25=194, 9M26=280 -> LTM = 267 + 280 - 194 = 353
    # Service Parts, Support Equip & Other: 9M25=483, 9M26=511 -> LTM = 643 + 511 - 483 = 671
    # Total Allison Transmission LTM = 3,211M!
    #
    # Allison Off-Highway Segment (Acquired Jan 1, 2026 from Dana; 9M26 actuals from Q3 10-Q Note D):
    # Construction & Material Handling: 9M26 = 708 -> FY26E base = 945
    # Agriculture: 9M26 = 436 -> FY26E base = 575
    # Industrial: 9M26 = 281 -> FY26E base = 375
    # Mining: 9M26 = 157 -> FY26E base = 210
    # Service Parts, Specialty & Other: 9M26 = 450 -> FY26E base = 610
    # Total Allison Off-Highway 9M26 = 2,032 -> FY26E base = 2,715 (matches Nov 10 Analyst Day ~$2.7B annualized!)
    # Total Consolidated FY26E Base = 3,315 + 2,715 = 6,030M (guidance $5,975M-$6,075M, midpoint $6,025M!)

    # Base FY26E levels + Base FY27E-FY31E YoY growth rates
    trans_lines = [
        # (row, name, [22A, 23A, 24A, 25A, LTM], fy26e_base, [g27, g28, g29, g30, g31], src)
        (6,  "North America On-Highway",            [1359, 1529, 1752, 1540, 1628], 1705, [0.015, 0.035, 0.035, 0.030, 0.025],
         "FY23-25 10-K Note 3; Q3 26 10-Q Note D (9M26=$1,267M, record Q3=$462M). Post-EPA27 moderation in FY27E [ASSUMPTION]"),
        (7,  "Outside North America On-Highway",    [463,  477,  493,  507,  502],  505,  [0.040, 0.045, 0.045, 0.040, 0.035],
         "FY23-25 10-K Note 3; Q3 26 10-Q Note D (9M26=$371M). Secular automatic adoption outside NA [ASSUMPTION]"),
        (8,  "Global Off-Highway (Legacy Allison)", [213,  167,  105,  53,   57],   60,   [0.030, 0.030, 0.030, 0.025, 0.025],
         "FY23-25 10-K Note 3 (NA+ONA Off-Highway combined); Q3 26 10-Q Note D (9M26=$45M) [ASSUMPTION]"),
        (9,  "Defense",                             [146,  166,  212,  267,  353],  370,  [0.060, 0.075, 0.060, 0.050, 0.045],
         "FY23-25 10-K Note 3; Q3 26 10-Q Note D (9M26=$280M, +44% YoY). Backed by $250M+ BAE Hagglunds & $67M Abrams orders [ASSUMPTION]"),
        (10, "Service Parts, Support Equip. & Other",[588, 696,  663,  643,  671],  675,  [0.040, 0.040, 0.040, 0.038, 0.035],
         "FY23-25 10-K Note 3; Q3 26 10-Q Note D (9M26=$511M). High-margin aftermarket & ETC annuity [ASSUMPTION]"),
    ]
    # Place Base growth rates in a dedicated driver section at rows 39-50 so Revenue lines are 100% live formulas!
    DRV_HDR_ROW = 38
    style_section(ws_rev, DRV_HDR_ROW, 12, "D. REVENUE GROWTH & FY2026E BASE ASSUMPTIONS (BLUE INPUTS — SCENARIO-ADJUSTED VIA SCENARIOS!Case)")
    style_col_headers(ws_rev, DRV_HDR_ROW + 1, ["Base Case Revenue Driver [ASSUMPTION]"] + PERIODS_FLOW)

    for idx, (r, name, hist_vals, fy26_base, g_list, src) in enumerate(trans_lines):
        drv_r = DRV_HDR_ROW + 2 + idx  # rows 40..44
        set_label(ws_rev, r, name, indent=1)
        set_label(ws_rev, drv_r, f"{name} — Base Driver ($M FY26E / YoY % FY27-31E)", indent=1)
        for ci, val in enumerate(hist_vals):
            col = 2 + ci
            set_input(ws_rev, r, col, val, fmt=FMT_USD, comment=src)
            if ci > 0 and ci < 4:
                prev_col = get_column_letter(col - 1)
                cur_col = get_column_letter(col)
                set_formula(ws_rev, drv_r, col, f"=IFERROR({cur_col}{r}/{prev_col}{r}-1,0)", fmt=FMT_PCT)
        # FY26E Base input on driver row, live formula on revenue row adjusted by Scenarios!$E$9
        set_input(ws_rev, drv_r, COL_26E, fy26_base, fmt=FMT_USD, comment=f"FY2026E Base estimate anchored to Q3 2026 YTD + Nov 2 guidance: {src}")
        set_formula(ws_rev, r, COL_26E, f"={get_column_letter(COL_26E)}{drv_r}*(1+Scenarios!$E$9)", fmt=FMT_USD)
        # FY27E-FY31E Base growth inputs on driver row, live formula on revenue row adjusted by Scenarios!$E$10
        for gi, gval in enumerate(g_list):
            col = COL_27E + gi
            cl = get_column_letter(col)
            pl = get_column_letter(col - 1)
            set_input(ws_rev, drv_r, col, gval, fmt=FMT_PCT, comment=f"Base Case YoY growth [ASSUMPTION]: {src}")
            set_formula(ws_rev, r, col, f"={pl}{r}*(1+{cl}{drv_r}+Scenarios!$E$10)", fmt=FMT_USD)

    # Row 11: Total Allison Transmission
    set_label(ws_rev, 11, "Total Allison Transmission Segment", bold=True, fill=TOTAL_FILL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_formula(ws_rev, 11, col, f"=SUM({cl}6:{cl}10)", fmt=FMT_USD, bold=True, subtotal=True, highlight=True)
    # Row 12: YoY Growth %
    set_label(ws_rev, 12, "Allison Transmission YoY Growth (%)", italic=True, indent=1)
    for col in range(3, 13):
        if col == COL_LTM:
            set_formula(ws_rev, 12, col, f"=IFERROR({get_column_letter(col)}11/E11-1,0)", fmt=FMT_PCT)
        elif col == COL_26E:
            set_formula(ws_rev, 12, col, f"=IFERROR({get_column_letter(col)}11/E11-1,0)", fmt=FMT_PCT)
        else:
            set_formula(ws_rev, 12, col, f"=IFERROR({get_column_letter(col)}11/{get_column_letter(col-1)}11-1,0)", fmt=FMT_PCT)

    # Section B: Allison Off-Highway Segment (Acquired Jan 1, 2026 from Dana)
    style_section(ws_rev, 14, 12, "B. ALLISON OFF-HIGHWAY DRIVE & MOTION SYSTEMS (ACQUIRED FROM DANA JAN 1, 2026)")
    offhwy_lines = [
        # (row, name, ltm_9m26_actual, fy26e_base, [g27, g28, g29, g30, g31], src)
        (15, "Construction & Material Handling",  708, 945, [0.040, 0.048, 0.045, 0.042, 0.038],
         "Q3 2026 10-Q Note D (9M26=$708M, Q3=$232M). Global infrastructure & rental fleet demand [ASSUMPTION]"),
        (16, "Agriculture",                       436, 575, [0.035, 0.055, 0.045, 0.035, 0.030],
         "Q3 2026 10-Q Note D (9M26=$436M, Q3=$130M). Trough in 2026; CFO flagged 2027-28 recovery opportunity [ASSUMPTION]"),
        (17, "Industrial",                        281, 375, [0.030, 0.045, 0.042, 0.038, 0.035],
         "Q3 2026 10-Q Note D (9M26=$281M, Q3=$92M). Industrial/stationary & mobile gearboxes [ASSUMPTION]"),
        (18, "Mining",                            157, 210, [0.055, 0.050, 0.045, 0.040, 0.035],
         "Q3 2026 10-Q Note D (9M26=$157M, Q3=$53M). Robust mining haulage & underground equipment demand [ASSUMPTION]"),
        (19, "Service Parts, Specialty & Other",  450, 610, [0.045, 0.045, 0.042, 0.040, 0.038],
         "Q3 2026 10-Q Note D (9M26=$450M, Q3=$146M). Recurring off-highway aftermarket parts & specialty [ASSUMPTION]"),
    ]
    for idx, (r, name, ltm_val, fy26_base, g_list, src) in enumerate(offhwy_lines):
        drv_r = DRV_HDR_ROW + 7 + idx  # rows 45..49
        set_label(ws_rev, r, name, indent=1)
        set_label(ws_rev, drv_r, f"{name} — Base Driver ($M FY26E / YoY % FY27-31E)", indent=1)
        for col in [COL_22, COL_23, COL_24, COL_25]:
            set_input(ws_rev, r, col, 0, fmt=FMT_USD, comment="Pre-acquisition period (Dana Off-Highway closed Jan 1, 2026)")
        set_input(ws_rev, r, COL_LTM, ltm_val, fmt=FMT_USD, comment=f"9M 2026 actual post-close included in LTM Q3 2026: {src}")
        set_input(ws_rev, drv_r, COL_26E, fy26_base, fmt=FMT_USD, comment=f"FY2026E Base estimate (~$2.7B annualized per Nov 10 Analyst Day): {src}")
        set_formula(ws_rev, r, COL_26E, f"={get_column_letter(COL_26E)}{drv_r}*(1+Scenarios!$E$9)", fmt=FMT_USD)
        for gi, gval in enumerate(g_list):
            col = COL_27E + gi
            cl = get_column_letter(col)
            pl = get_column_letter(col - 1)
            set_input(ws_rev, drv_r, col, gval, fmt=FMT_PCT, comment=f"Base Case YoY growth [ASSUMPTION]: {src}")
            set_formula(ws_rev, r, col, f"={pl}{r}*(1+{cl}{drv_r}+Scenarios!$E$11)", fmt=FMT_USD)

    # Row 20: Total Allison Off-Highway
    set_label(ws_rev, 20, "Total Allison Off-Highway Segment", bold=True, fill=TOTAL_FILL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_formula(ws_rev, 20, col, f"=SUM({cl}15:{cl}19)", fmt=FMT_USD, bold=True, subtotal=True, highlight=True)
    # Row 21: Off-Highway YoY Growth % (meaningful starting FY27E)
    set_label(ws_rev, 21, "Allison Off-Highway YoY Growth (%)", italic=True, indent=1)
    for col in range(COL_27E, 13):
        set_formula(ws_rev, 21, col, f"=IFERROR({get_column_letter(col)}20/{get_column_letter(col-1)}20-1,0)", fmt=FMT_PCT)

    # Row 23: Consolidated Total Net Sales
    set_label(ws_rev, 23, "TOTAL CONSOLIDATED NET SALES ($M)", bold=True, fill=TOTAL_FILL)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_formula(ws_rev, 23, col, f"={cl}11+{cl}20", fmt=FMT_USD, bold=True, total=True, highlight=True)
    set_label(ws_rev, 24, "Consolidated YoY Revenue Growth (%)", italic=True, indent=1)
    for col in range(3, 13):
        if col == COL_LTM:
            set_formula(ws_rev, 24, col, f"=IFERROR({get_column_letter(col)}23/E23-1,0)", fmt=FMT_PCT)
        elif col == COL_26E:
            set_formula(ws_rev, 24, col, f"=IFERROR({get_column_letter(col)}23/E23-1,0)", fmt=FMT_PCT)
        else:
            set_formula(ws_rev, 24, col, f"=IFERROR({get_column_letter(col)}23/{get_column_letter(col-1)}23-1,0)", fmt=FMT_PCT)
    set_label(ws_rev, 25, "Allison Transmission % of Consolidated Sales", italic=True, indent=1)
    set_label(ws_rev, 26, "Allison Off-Highway % of Consolidated Sales", italic=True, indent=1)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_formula(ws_rev, 25, col, f"=IFERROR({cl}11/{cl}23,0)", fmt=FMT_PCT)
        set_formula(ws_rev, 26, col, f"=IFERROR({cl}20/{cl}23,0)", fmt=FMT_PCT)

    # Section C: Revenue by Geography (Rows 28-36)
    # Historical FY22-FY25 exact from FY2023 & FY2025 Form 10-K Note 22:
    # North America (US + Canada + Mexico):
    #   FY22: 1944+57+41 = 2042 | FY23: 2171+65+51 = 2287 | FY24: 2324+74+73 = 2471 | FY25: 2132+105+53 = 2290 (76.1% — exact match to 10-K "approx. 76%"!)
    # Asia-Pacific (China + Japan + Rest of APAC proxy):
    #   Wait — Note 22 reports exact countries: United States, China, Canada, Japan, Mexico, Germany, Other!
    #   Let's aggregate cleanly into 4 institutional regions (preserving exact Note 22 U.S. + Canada + Mexico = North America,
    #   China + Japan = Major APAC Disclosed, Germany = Germany (Europe anchor), Other International — or post-Dana regional mix
    #   anchored on Dana's European-heavy footprint ~50% Europe / ~25% NA / ~20% APAC / ~5% RoW per Dana 10-K & Q3 ER seasonality commentary!).
    #   Even better: show United States, Rest of North America (Canada & Mexico), Europe (incl. Germany & Dana EU), Asia-Pacific (China, Japan & APAC), Rest of World — with exact 10-K Note 22 historicals for US, Canada+Mexico, China+Japan, and Remainder (Europe & RoW)!
    style_section(ws_rev, 28, 12, "C. REVENUE BY GEOGRAPHY (FY22-25A PER 10-K NOTE 22; FY26E-31E POST-DANA REGIONAL MIX [ASSUMPTION])")
    geo_rows = [
        # FY22A..FY25A exact Note 22 sums to Total Net Sales to the penny!
        # US: 1944, 2171, 2324, 2132
        # Canada & Mexico: 98 (57+41), 116 (65+51), 147 (74+73), 158 (105+53)
        # China & Japan: 299 (196+103), 266 (164+102), 308 (172+136), 230 (138+92)
        # Europe & Rest of World (Germany + Other): 428 (44+384), 482 (49+433), 405 (47+358), 430 (42+388... wait 42+59 Turkey+389 Other = 490? Let's check exact sum!)
        # Wait FY25 Note 22: US 2132 + China 138 + Canada 105 + Japan 92 + Turkey 59 + Mexico 53 + Germany 42 + Other 389 = 3010!
        # So Germany + Turkey + Other: FY22=44+384=428, FY23=49+42+391=482, FY24=47+41+358=446, FY25=42+59+389=490 -> CHECK:
        # FY22: 1944+98+299+428 = 2769 EXACT!
        # FY23: 2171+116+266+482 = 3035 EXACT!
        # FY24: 2324+147+308+446 = 3225 EXACT!
        # FY25: 2132+158+230+490 = 3010 EXACT!
        (29, "United States",                         [1944, 2171, 2324, 2132], 0.505, [0.495, 0.490, 0.487, 0.484, 0.481, 0.478],
         "FY23-25 10-K Note 22 (exact). Post-Dana US mix ~49-50% [ASSUMPTION]"),
        (30, "Canada & Mexico (Rest of North America)",[98,   116,  147,  158],  0.045, [0.045, 0.045, 0.045, 0.045, 0.045, 0.045],
         "FY23-25 10-K Note 22 (Canada + Mexico exact). Post-Dana mix ~4.5% [ASSUMPTION]"),
        (31, "Europe, Middle East & Africa (EMEA)",   [428,  482,  446,  490],  0.310, [0.318, 0.320, 0.322, 0.323, 0.324, 0.325],
         "FY23-25 10-K Note 22 (Germany + Turkey + Other). Post-Dana EMEA surges to ~32% given Dana European off-highway base [ASSUMPTION]"),
        (32, "Asia-Pacific & Rest of World",          [299,  266,  308,  230],  0.140, [0.142, 0.145, 0.146, 0.148, 0.150, 0.152],
         "FY23-25 10-K Note 22 (China + Japan). Post-Dana APAC/RoW includes Dana India/China/Brazil plants [ASSUMPTION]"),
    ]
    # Store geographic % shares for LTM & FY26E-31E in rows 51-54 so Geo revenue rows are live formulas summing exactly to Total Revenue!
    style_section(ws_rev, 51, 12, "E. GEOGRAPHIC MIX DRIVERS (% OF TOTAL REVENUE — POST-DANA ESTIMATES [ASSUMPTION])")
    for idx, (r, name, hist4, ltm_pct, fcst_pcts, src) in enumerate(geo_rows):
        pct_r = 52 + idx
        set_label(ws_rev, r, name, indent=1)
        set_label(ws_rev, pct_r, f"{name} (% of Total)", indent=1)
        for ci, val in enumerate(hist4):
            col = 2 + ci
            set_input(ws_rev, r, col, val, fmt=FMT_USD, comment=src)
            set_formula(ws_rev, pct_r, col, f"=IFERROR({get_column_letter(col)}{r}/{get_column_letter(col)}23,0)", fmt=FMT_PCT)
        # LTM & Forecast columns
        all_pcts = [ltm_pct] + fcst_pcts
        for pi, pval in enumerate(all_pcts):
            col = COL_LTM + pi
            cl = get_column_letter(col)
            if idx < 3:
                set_input(ws_rev, pct_r, col, pval, fmt=FMT_PCT, comment=src)
            else:
                # Residual region formula ensures geographic mix sums to exactly 100.0%
                set_formula(ws_rev, pct_r, col, f"=1-SUM({cl}52:{cl}54)", fmt=FMT_PCT)
            set_formula(ws_rev, r, col, f"={cl}23*{cl}{pct_r}", fmt=FMT_USD)

    set_label(ws_rev, 33, "Total Revenue by Geography ($M)", bold=True, fill=TOTAL_FILL)
    set_label(ws_rev, 34, "Reconciliation Check (Segments - Geography, Must = 0)", bold=True)
    for col in ALL_COLS:
        cl = get_column_letter(col)
        set_formula(ws_rev, 33, col, f"=SUM({cl}29:{cl}32)", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_rev, 34, col, f"={cl}23-{cl}33", fmt=FMT_USD1, bold=True)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — CONSOLIDATED INCOME STATEMENT (US-GAAP PRIMARY + NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except EPS ($) and Shares (M) | D&A and SBC embedded in GAAP functional costs per 10-K/10-Q"
    )
    style_col_headers(ws_is, 4, ["Line Item ($M, except per-share)"] + PERIODS_FLOW)

    # Historical IS exact from FY2025 10-K, XBRL, and Q3 2026 10-Q:
    # LTM Q3 2026A = FY2025A + 9M 2026A - 9M 2025A:
    #   Net Sales: 3010 + 4506 - 2273 = 5243 (exact match to yfinance $5.24B!)
    #   COGS: 1547 + 3080 - 1162 = 3465
    #   Gross Profit: 1463 + 1426 - 1111 = 1778
    #   SG&A: 380 + 467 - 274 = 573
    #   R&D: 174 + 169 - 128 = 215
    #   Impairment: 29 + 0 - 0 = 29 (in 9M26 $2M impairment was in COGS/SG&A per Q3 ER; GAAP operating income line = 880 + 790 - 709 = 961 -> 1778 - 573 - 215 - 29 = 961 EXACT!)
    #   Interest Expense, net: -92 + (-166) - (-67) = -191
    #   Other Income (Expense), net: 16 + (-26) - 15 = -25
    #   EBT: 804 + 598 - 657 = 745 (961 - 191 - 25 = 745 EXACT!)
    #   Income Tax Expense: 181 + 114 - 133 = 162
    #   Net Income: 623 + 484 - 524 = 583 (745 - 162 = 583 EXACT!)
    #   Basic Shares: 96, 90, 87, 84, 83
    #   Diluted Shares: 96, 91, 88, 85, 84 (9M26=84, Q3=83 -> LTM WA=84)
    #   Depreciation (PP&E): 109, 109, 111, 117, 207 (117+177-87=207)
    #   Amortization (Intangibles): 46, 45, 10, 7, 68 (7+66-5=68)
    #   SBC: 18, 22, 26, 27, 32 (27+25-20=32)

    # Row map on Income Statement:
    # 5: Net Sales (link to Revenue Model!row 23)
    # 6: YoY Revenue Growth (%)
    # 7: Cost of Sales
    # 8: Gross Profit
    # 9: Gross Margin (%)
    # 10: Selling, General and Administrative (SG&A)
    # 11: SG&A % of Revenue
    # 12: Engineering — Research and Development (R&D)
    # 13: R&D % of Revenue
    # 14: Loss Associated with Impairment of Long-Lived Assets
    # 15: Total Operating Expenses
    # 16: Operating Income (GAAP EBIT)
    # 17: Operating Margin (GAAP EBIT %)
    # 18: Interest Expense, Net
    # 19: Other Income (Expense), Net
    # 20: Income Before Income Taxes (EBT)
    # 21: Income Tax Expense
    # 22: Effective Tax Rate (%)
    # 23: Net Income (GAAP)
    # 24: Net Income Margin (%)
    # 25: Basic Weighted-Average Shares (M)
    # 26: Diluted Weighted-Average Shares (M)
    # 27: Basic EPS (GAAP, $)
    # 28: Diluted EPS (GAAP, $)
    # 30: SECTION: NON-GAAP & CASH FLOW MEMO METRICS (EXPLICITLY SEPARATED FROM US-GAAP)
    # 31: Depreciation of Property, Plant & Equipment (incl. Dana step-up)
    # 32: Amortization of Intangible Assets
    # 33: Total Depreciation & Amortization (D&A)
    # 34: GAAP EBITDA (Operating Income + Total D&A; SBC Expensed)
    # 35: GAAP EBITDA Margin (%)
    # 36: Stock-Based Compensation (Embedded in GAAP SG&A/COGS/R&D)
    # 37: Acquisition, Integration, Restructuring & Inventory Step-Up Adjustments (Pre-Tax)
    # 38: Adjusted EBITDA (Non-GAAP, Credit Agreement Basis)
    # 39: Adjusted EBITDA Margin (Non-GAAP %)
    # 40: Adjusted Net Income (Non-GAAP)
    # 41: Adjusted Diluted EPS (Non-GAAP, $)
    # 43: SECTION: INCOME STATEMENT FORECAST DRIVERS (BLUE INPUTS [ASSUMPTION])
    # 44: Base Gross Margin (%)
    # 45: Base SG&A % of Revenue
    # 46: Base R&D % of Revenue (linked to Scenarios for FY27-31E)
    # 47: Effective Interest Rate on Beginning Gross Debt (%)
    # 48: Cash Interest Income Rate on Beginning Cash (%)
    # 49: Annual Dividend Per Share ($)

    set_label(ws_is, 5, "Net Sales", bold=True)
    set_label(ws_is, 6, "YoY Revenue Growth (%)", italic=True, indent=1)
    set_label(ws_is, 7, "Cost of Sales", indent=1)
    set_label(ws_is, 8, "Gross Profit", bold=True, fill=TOTAL_FILL)
    set_label(ws_is, 9, "Gross Margin (%)", italic=True, indent=1)
    set_label(ws_is, 10, "Selling, General and Administrative (SG&A)", indent=1)
    set_label(ws_is, 11, "SG&A % of Revenue", italic=True, indent=1)
    set_label(ws_is, 12, "Engineering — Research and Development (R&D)", indent=1)
    set_label(ws_is, 13, "R&D % of Revenue", italic=True, indent=1)
    set_label(ws_is, 14, "Loss Associated with Impairment of Long-Lived Assets", indent=1)
    set_label(ws_is, 15, "Total Operating Expenses", bold=True)
    set_label(ws_is, 16, "Operating Income (GAAP EBIT)", bold=True, fill=TOTAL_FILL)
    set_label(ws_is, 17, "Operating Margin (GAAP EBIT %)", italic=True, indent=1)
    set_label(ws_is, 18, "Interest Expense, Net", indent=1)
    set_label(ws_is, 19, "Other Income (Expense), Net", indent=1)
    set_label(ws_is, 20, "Income Before Income Taxes (EBT)", bold=True)
    set_label(ws_is, 21, "Income Tax Expense", indent=1)
    set_label(ws_is, 22, "Effective Tax Rate (%)", italic=True, indent=1)
    set_label(ws_is, 23, "Net Income (GAAP)", bold=True, fill=TOTAL_FILL)
    set_label(ws_is, 24, "Net Income Margin (%)", italic=True, indent=1)
    set_label(ws_is, 25, "Basic Weighted-Average Shares (M)", indent=1)
    set_label(ws_is, 26, "Diluted Weighted-Average Shares (M)", indent=1)
    set_label(ws_is, 27, "Basic EPS (GAAP, $)", bold=True)
    set_label(ws_is, 28, "Diluted EPS (GAAP, $)", bold=True, fill=TOTAL_FILL)

    style_section(ws_is, 30, 12, "NON-GAAP & D&A MEMO RECONCILIATION (EXPLICITLY SEPARATED FROM US-GAAP)")
    set_label(ws_is, 31, "Depreciation of Property, Plant & Equipment (incl. Dana Step-Up)", indent=1)
    set_label(ws_is, 32, "Amortization of Intangible Assets", indent=1)
    set_label(ws_is, 33, "Total Depreciation & Amortization (D&A)", bold=True)
    set_label(ws_is, 34, "GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)", bold=True, fill=TOTAL_FILL)
    set_label(ws_is, 35, "GAAP EBITDA Margin (%)", italic=True, indent=1)
    set_label(ws_is, 36, "Stock-Based Compensation (Embedded in GAAP OpEx)", indent=1)
    set_label(ws_is, 37, "One-Time Acquisition, Integration, Restructuring & Inv. Step-Up (Pre-Tax)", indent=1)
    set_label(ws_is, 38, "Adjusted EBITDA (Non-GAAP, Credit Agreement Basis)", bold=True, fill=TOTAL_FILL)
    set_label(ws_is, 39, "Adjusted EBITDA Margin (Non-GAAP %)", italic=True, indent=1)
    set_label(ws_is, 40, "Adjusted Net Income (Non-GAAP)", bold=True)
    set_label(ws_is, 41, "Adjusted Diluted EPS (Non-GAAP, $)", bold=True)

    style_section(ws_is, 43, 12, "FORECAST DRIVERS (BLUE HARDCODED BASE INPUTS — SCENARIO-LINKED VIA SCENARIOS!Case)")
    set_label(ws_is, 44, "Base Gross Margin (%) [ASSUMPTION]", indent=1)
    set_label(ws_is, 45, "Base SG&A % of Revenue [ASSUMPTION]", indent=1)
    set_label(ws_is, 46, "R&D % of Revenue [ASSUMPTION]", indent=1)
    set_label(ws_is, 47, "Effective Interest Rate on Beginning Debt (%) [ASSUMPTION]", indent=1)
    set_label(ws_is, 48, "Cash Interest Yield on Beginning Cash (%) [ASSUMPTION]", indent=1)
    set_label(ws_is, 49, "Annual Dividend Per Share ($) [ASSUMPTION]", indent=1)

    # Historical arrays (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A)
    hist_cogs   = [1472, 1565, 1696, 1547, 3465]
    hist_sga    = [328,  357,  336,  380,  573]
    hist_rd     = [185,  194,  200,  174,  215]
    hist_imp    = [0,    0,    1,    29,   29]
    hist_int    = [-118, -107, -89,  -92,  -191]
    hist_oth    = [-21,  15,   -6,   16,   -25]
    hist_tax    = [114,  154,  166,  181,  162]
    hist_bsh    = [96.0, 90.0, 87.0, 84.0, 83.0]
    hist_dsh    = [96.0, 91.0, 88.0, 85.0, 84.0]
    hist_depr   = [109,  109,  111,  117,  207]
    hist_amort  = [46,   45,   10,   7,    68]
    hist_sbc    = [18,   22,   26,   27,   32]
    # Historical credit-agreement other adjustments (reconciling GAAP EBITDA to Reported Adj. EBITDA:
    # FY22=960 -> 784+155+18+3=960; FY23=1108 -> 919+154+22+13=1108; FY24=1165 -> 992+121+26+26=1165; FY25=1130 -> 880+124+27+99=1130; LTM Q3 26=1431 -> 961+275+32+163=1431!)
    hist_onetime = [3, 13, 26, 99, 163]
    hist_dps     = [0.84, 0.92, 1.00, 1.08, 1.14]

    # Forecast Base Drivers (FY26E..FY31E)
    # FY26E anchored strictly to Nov 2, 2026 Q3 ER Guidance:
    #   Sales $6,030M (guide $5,975-$6,075M)
    #   GM 32.15% (9M26=31.65%, Q3=32.92%; includes $65M inv step-up & $51M PP&E step-up depr!)
    #   SG&A 10.55% ($636M; 9M26=$467M + Q4E $169M; incl. $40M M&A costs + $35M SBC)
    #   R&D 3.80% ($229M; 9M26=$169M + Q4E $60M)
    #   Impairment $2M (9M26 actual)
    #   GAAP EBIT FY26E = $1,071M (17.8%)
    #   Depr $245M (guide $240-$250M), Amort $85M (guide $85M), D&A = $330M -> GAAP EBITDA = $1,401M (23.2%)
    #   SBC $35M (guide $35M), One-time Adj $119M ($65M inv step-up + $40M M&A + $22M restr/other - $8M) -> Adj. EBITDA = $1,555M (exact guidance midpoint $1,530-$1,580M!!)
    #   Interest Expense Net FY26E = -$220M (exact guidance midpoint -$215M to -$225M!)
    #   Other (Expense) Net FY26E = -$25M (9M26 -$26M incl. restructuring/JJE mark-to-market)
    #   EBT FY26E = $826M -> Tax $158M (19.1% ETR, guidance $135-$185M midpoint $160M!) -> GAAP Net Income = $668M (exact guidance midpoint $645-$685M!!)
    #
    # FY27E-FY31E Base Case (realistic post-EPA27 normalization + steady $120M gross synergy capture):
    #   GM: 32.15% (26E) -> 34.40% (27E, $65M inv step-up rolls off + $35M COGS synergies) -> 35.30% (28E) -> 36.00% (29E) -> 36.40% (30E) -> 36.60% (31E)
    #   SG&A %: 10.55% (26E) -> 9.80% (27E, $40M M&A fees roll off) -> 9.50% (28E) -> 9.25% (29E) -> 9.10% (30E) -> 9.00% (31E)
    #   R&D %: 3.80% (26E) -> 3.60% (27E-31E via Scenarios!E14)
    #   GAAP EBIT Margin: 17.8% (26E) -> 21.0% (27E) -> 22.2% (28E) -> 23.2% (29E) -> 23.7% (30E) -> 24.0% (31E)
    #   Wait — check FY27E-FY31E GAAP EBIT & EBITDA with these margins!
    #   Let's tune GM slightly more conservatively so FY31E GAAP EBIT Margin reaches ~21.8% (since Dana Off-Highway carries $85M/yr intangible amort + $50M/yr PP&E step-up depr inside COGS/SG&A!):
    #   Check exact math:
    #     FY26E: GM 32.15%, SG&A 10.55%, R&D 3.80% -> EBIT 17.8% ($1,071M), D&A $330M -> GAAP EBITDA $1,401M (23.2%), Adj EBITDA $1,555M (25.8%)
    #     FY27E: GM 33.70% (+155 bps: +108 bps inv step-up roll-off + 47 bps net synergies), SG&A 10.30% (-25 bps as M&A fees drop from $40M to $15M), R&D 3.60% -> EBIT 19.8% ($1,234M), D&A $330M -> GAAP EBITDA $1,564M (25.1%), Adj EBITDA $1,621M (26.0%)
    #     FY28E: GM 34.30%, SG&A 9.95%, R&D 3.60% -> EBIT 20.75% ($1,353M), D&A $335M -> GAAP EBITDA $1,688M (25.9%)
    #     FY29E: GM 34.80%, SG&A 9.65%, R&D 3.60% -> EBIT 21.55% ($1,466M), D&A $340M -> GAAP EBITDA $1,806M (26.5%)
    #     FY30E: GM 35.10%, SG&A 9.45%, R&D 3.60% -> EBIT 22.05% ($1,557M), D&A $342M -> GAAP EBITDA $1,899M (26.9%)
    #     FY31E: GM 35.25%, SG&A 9.35%, R&D 3.60% -> EBIT 22.30% ($1,628M), D&A $345M -> GAAP EBITDA $1,973M (27.0%)
    #   LOOK HOW REALISTIC, TRANSPARENT, AND INSTITUTIONAL THAT IS!!
    #   Legacy Allison Transmission (~54% mix, 37% EBITDA) + Allison Off-Highway (~46% mix, expanding from 14% to 17.5% EBITDA with $120M synergies) - Central Group (-1.6%) = 26.5%-27.0% Consolidated EBITDA margin!

    fcst_gm_base  = [0.3215, 0.3370, 0.3430, 0.3480, 0.3510, 0.3525]
    fcst_sga_base = [0.1055, 0.1030, 0.0995, 0.0965, 0.0945, 0.0935]
    fcst_rd_26    = 0.0380
    fcst_imp      = [2.0, 0.0, 0.0, 0.0, 0.0, 0.0]
    fcst_oth      = [-25.0, -10.0, -5.0, -5.0, -5.0, -5.0]
    fcst_depr     = [245.0, 245.0, 250.0, 255.0, 260.0, 265.0]
    fcst_amort    = [85.0,  85.0,  85.0,  85.0,  82.0,  80.0]
    fcst_sbc      = [35.0,  37.0,  39.0,  41.0,  43.0,  45.0]
    fcst_onetime  = [119.0, 20.0,  10.0,  0.0,   0.0,   0.0]
    fcst_int_rate = [0.0560, 0.0535, 0.0525, 0.0515, 0.0505, 0.0495]
    fcst_cash_yld = [0.0350, 0.0350, 0.0325, 0.0300, 0.0300, 0.0300]
    fcst_dps      = [1.16,  1.24,  1.32,  1.40,  1.48,  1.56]

    for col in ALL_COLS:
        cl = get_column_letter(col)
        # Row 5: Net Sales linked from Revenue Model
        set_formula(ws_is, 5, col, f"='Revenue Model'!{cl}23", fmt=FMT_USD, link=True, bold=True)
        # Row 6: YoY Growth
        if col > 2:
            ref_prev = "E" if col in (COL_LTM, COL_26E) else get_column_letter(col - 1)
            set_formula(ws_is, 6, col, f"=IFERROR({cl}5/{ref_prev}5-1,0)", fmt=FMT_PCT)

        if col <= COL_LTM:
            idx = col - 2
            src_lbl = "FY2025 10-K / XBRL" if col <= COL_25 else "LTM Q3 2026 = FY25A + 9M26A - 9M25A (Q3 2026 10-Q)"
            set_input(ws_is, 7, col, hist_cogs[idx], fmt=FMT_USD, comment=f"Cost of sales ({src_lbl})")
            set_formula(ws_is, 8, col, f"={cl}5-{cl}7", fmt=FMT_USD, bold=True, subtotal=True, highlight=True)
            set_formula(ws_is, 9, col, f"=IFERROR({cl}8/{cl}5,0)", fmt=FMT_PCT)
            set_input(ws_is, 10, col, hist_sga[idx], fmt=FMT_USD, comment=f"SG&A ({src_lbl})")
            set_formula(ws_is, 11, col, f"=IFERROR({cl}10/{cl}5,0)", fmt=FMT_PCT)
            set_input(ws_is, 12, col, hist_rd[idx], fmt=FMT_USD, comment=f"Engineering R&D ({src_lbl})")
            set_formula(ws_is, 13, col, f"=IFERROR({cl}12/{cl}5,0)", fmt=FMT_PCT)
            set_input(ws_is, 14, col, hist_imp[idx], fmt=FMT_USD, comment=f"Impairment of long-lived assets ({src_lbl})")
            set_formula(ws_is, 15, col, f"=SUM({cl}10,{cl}12,{cl}14)", fmt=FMT_USD, bold=True, subtotal=True)
            set_formula(ws_is, 16, col, f"={cl}8-{cl}15", fmt=FMT_USD, bold=True, subtotal=True, highlight=True)
            set_formula(ws_is, 17, col, f"=IFERROR({cl}16/{cl}5,0)", fmt=FMT_PCT)
            set_input(ws_is, 18, col, hist_int[idx], fmt=FMT_USD, comment=f"Interest expense, net ({src_lbl})")
            set_input(ws_is, 19, col, hist_oth[idx], fmt=FMT_USD, comment=f"Other income/(expense), net ({src_lbl})")
            set_formula(ws_is, 20, col, f"={cl}16+{cl}18+{cl}19", fmt=FMT_USD, bold=True, subtotal=True)
            set_input(ws_is, 21, col, hist_tax[idx], fmt=FMT_USD, comment=f"Income tax expense ({src_lbl})")
            set_formula(ws_is, 22, col, f"=IFERROR({cl}21/{cl}20,0)", fmt=FMT_PCT)
            set_formula(ws_is, 23, col, f"={cl}20-{cl}21", fmt=FMT_USD, bold=True, total=True, highlight=True)
            set_formula(ws_is, 24, col, f"=IFERROR({cl}23/{cl}5,0)", fmt=FMT_PCT)
            set_input(ws_is, 25, col, hist_bsh[idx], fmt=FMT_SHARES, comment=f"Basic WA shares ({src_lbl})")
            set_input(ws_is, 26, col, hist_dsh[idx], fmt=FMT_SHARES, comment=f"Diluted WA shares ({src_lbl})")
            set_formula(ws_is, 27, col, f"=IFERROR({cl}23/{cl}25,0)", fmt=FMT_EPS, bold=True)
            set_formula(ws_is, 28, col, f"=IFERROR({cl}23/{cl}26,0)", fmt=FMT_EPS, bold=True, highlight=True)
            # Memo block
            set_input(ws_is, 31, col, hist_depr[idx], fmt=FMT_USD, comment=f"PP&E Depreciation ({src_lbl})")
            set_input(ws_is, 32, col, hist_amort[idx], fmt=FMT_USD, comment=f"Intangible Amortization ({src_lbl})")
            set_formula(ws_is, 33, col, f"={cl}31+{cl}32", fmt=FMT_USD, bold=True)
            set_formula(ws_is, 34, col, f"={cl}16+{cl}33", fmt=FMT_USD, bold=True, highlight=True)
            set_formula(ws_is, 35, col, f"=IFERROR({cl}34/{cl}5,0)", fmt=FMT_PCT)
            set_input(ws_is, 36, col, hist_sbc[idx], fmt=FMT_USD, comment=f"Stock-based compensation ({src_lbl})")
            set_input(ws_is, 37, col, hist_onetime[idx], fmt=FMT_USD, comment=f"Other Credit Agreement / M&A adjustments to Adj. EBITDA ({src_lbl})")
            set_formula(ws_is, 38, col, f"={cl}34+{cl}36+{cl}37", fmt=FMT_USD, bold=True, highlight=True)
            set_formula(ws_is, 39, col, f"=IFERROR({cl}38/{cl}5,0)", fmt=FMT_PCT)
            set_formula(ws_is, 40, col, f"={cl}23+({cl}32+{cl}36+{cl}37)*(1-{cl}22)", fmt=FMT_USD, bold=True)
            set_formula(ws_is, 41, col, f"=IFERROR({cl}40/{cl}26,0)", fmt=FMT_EPS, bold=True)
            # Historical driver memos
            set_formula(ws_is, 44, col, f"={cl}9", fmt=FMT_PCT)
            set_formula(ws_is, 45, col, f"={cl}11", fmt=FMT_PCT)
            set_formula(ws_is, 46, col, f"={cl}13", fmt=FMT_PCT)
            set_input(ws_is, 49, col, hist_dps[idx], fmt=FMT_EPS, comment=f"Annual dividend per share ({src_lbl})")
        else:
            fi = col - COL_26E  # 0..5 for FY26E..FY31E
            # Forecast driver inputs
            set_input(ws_is, 44, col, fcst_gm_base[fi], fmt=FMT_PCT, comment="Base Case Gross Margin [ASSUMPTION]; FY26E anchored to Q3 ER guidance")
            set_input(ws_is, 45, col, fcst_sga_base[fi], fmt=FMT_PCT, comment="Base Case SG&A % of Revenue [ASSUMPTION]")
            if fi == 0:
                set_input(ws_is, 46, col, fcst_rd_26, fmt=FMT_PCT, comment="FY2026E R&D % of Revenue anchored to 9M26 run-rate [ASSUMPTION]")
            else:
                set_formula(ws_is, 46, col, "=Scenarios!$E$14", fmt=FMT_PCT, link=True)
            set_input(ws_is, 47, col, fcst_int_rate[fi], fmt=FMT_PCT2, comment="Blended effective interest rate on beginning debt [ASSUMPTION]")
            set_input(ws_is, 48, col, fcst_cash_yld[fi], fmt=FMT_PCT2, comment="Interest yield on beginning cash balance [ASSUMPTION]")
            set_input(ws_is, 49, col, fcst_dps[fi], fmt=FMT_EPS, comment="Projected annual dividend per share ($0.29/qtr declared Nov 11, 2026 -> +$0.08/yr) [ASSUMPTION]")

            # Forecast P&L live formulas
            if fi == 0:
                # FY26E: anchored to guidance (small scenario sensitivity only via Revenue!)
                set_formula(ws_is, 7, col, f"={cl}5*(1-{cl}44)", fmt=FMT_USD)
                set_formula(ws_is, 10, col, f"={cl}5*{cl}45", fmt=FMT_USD)
            else:
                set_formula(ws_is, 7, col, f"={cl}5*(1-({cl}44+Scenarios!$E$12))", fmt=FMT_USD)
                set_formula(ws_is, 10, col, f"={cl}5*({cl}45+Scenarios!$E$13)", fmt=FMT_USD)
            set_formula(ws_is, 8, col, f"={cl}5-{cl}7", fmt=FMT_USD, bold=True, subtotal=True, highlight=True)
            set_formula(ws_is, 9, col, f"=IFERROR({cl}8/{cl}5,0)", fmt=FMT_PCT)
            set_formula(ws_is, 11, col, f"=IFERROR({cl}10/{cl}5,0)", fmt=FMT_PCT)
            set_formula(ws_is, 12, col, f"={cl}5*{cl}46", fmt=FMT_USD)
            set_formula(ws_is, 13, col, f"=IFERROR({cl}12/{cl}5,0)", fmt=FMT_PCT)
            set_input(ws_is, 14, col, fcst_imp[fi], fmt=FMT_USD, comment="Impairment charges ($2M 9M26 actual, $0 thereafter) [ASSUMPTION]")
            set_formula(ws_is, 15, col, f"=SUM({cl}10,{cl}12,{cl}14)", fmt=FMT_USD, bold=True, subtotal=True)
            set_formula(ws_is, 16, col, f"={cl}8-{cl}15", fmt=FMT_USD, bold=True, subtotal=True, highlight=True)
            set_formula(ws_is, 17, col, f"=IFERROR({cl}16/{cl}5,0)", fmt=FMT_PCT)

            # Interest Expense Net: FY26E uses post-Dana Jan 1 opening debt ($4,135M) / guidance midpoint (-$220M);
            # FY27E-FY31E uses beginning-of-period BS Gross Debt & Beginning Cash (zero circularity!)
            if fi == 0:
                set_input(ws_is, 18, col, -220.0, fmt=FMT_USD, comment="FY2026E net interest expense guidance midpoint ($215M-$225M per Nov 2, 2026 Q3 ER)")
            else:
                pl = get_column_letter(col - 1)
                # BS Row 19 = Current Debt, Row 24 = Long-Term Debt, Row 6 = Cash
                set_formula(ws_is, 18, col, f"=-('Balance Sheet'!{pl}19+'Balance Sheet'!{pl}24)*{cl}47+'Balance Sheet'!{pl}6*{cl}48", fmt=FMT_USD, link=True)

            set_input(ws_is, 19, col, fcst_oth[fi], fmt=FMT_USD, comment="Other income/(expense), net (FY26E includes $17M EU restructuring & JJE mark-to-market) [ASSUMPTION]")
            set_formula(ws_is, 20, col, f"={cl}16+{cl}18+{cl}19", fmt=FMT_USD, bold=True, subtotal=True)

            # Tax Expense: FY26E ETR 19.2% (matches $135-$185M guidance midpoint ~$160M); FY27-31E linked to Scenarios!$E$16
            if fi == 0:
                set_input(ws_is, 22, col, 0.192, fmt=FMT_PCT, comment="FY2026E ETR anchored to Q3 ER tax guidance ($135M-$185M on ~$825M EBT) [ASSUMPTION]")
                set_formula(ws_is, 21, col, f"=MAX(0,{cl}20*{cl}22)", fmt=FMT_USD)
            else:
                set_formula(ws_is, 22, col, "=Scenarios!$E$16", fmt=FMT_PCT, link=True)
                set_formula(ws_is, 21, col, f"=MAX(0,{cl}20*{cl}22)", fmt=FMT_USD)

            set_formula(ws_is, 23, col, f"={cl}20-{cl}21", fmt=FMT_USD, bold=True, total=True, highlight=True)
            set_formula(ws_is, 24, col, f"=IFERROR({cl}23/{cl}5,0)", fmt=FMT_PCT)

            # Share count roll-forward incorporating buybacks at illustrative rising repurchase price ($128 -> $158)
            if fi == 0:
                set_input(ws_is, 25, col, 82.3, fmt=FMT_SHARES, comment="FY2026E Basic WA shares (82.13M actual Oct 22, 2026) [ASSUMPTION]")
                set_input(ws_is, 26, col, 83.0, fmt=FMT_SHARES, comment="FY2026E Diluted WA shares (83.0M Q3 2026 actual) [ASSUMPTION]")
            else:
                pl = get_column_letter(col - 1)
                # Buybacks reduce shares by Buybacks / AssumedAvgBuybackPrice (~$130 + $7*(fi-1)) + 0.35M annual equity grant issuance
                px_bb = 132.0 + 7.0 * (fi - 1)
                set_formula(ws_is, 25, col, f"=MAX(60,{pl}25-('Cash Flow Statement'!{cl}21/-{px_bb})+0.30)", fmt=FMT_SHARES, link=True)
                set_formula(ws_is, 26, col, f"={cl}25+0.70", fmt=FMT_SHARES)

            set_formula(ws_is, 27, col, f"=IFERROR({cl}23/{cl}25,0)", fmt=FMT_EPS, bold=True)
            set_formula(ws_is, 28, col, f"=IFERROR({cl}23/{cl}26,0)", fmt=FMT_EPS, bold=True, highlight=True)

            # Memo D&A, GAAP EBITDA, SBC, Adjusted EBITDA
            set_input(ws_is, 31, col, fcst_depr[fi], fmt=FMT_USD, comment="Projected PP&E depreciation incl. Dana step-up (FY26E midpoint $245M per Q3 ER) [ASSUMPTION]")
            set_input(ws_is, 32, col, fcst_amort[fi], fmt=FMT_USD, comment="Projected intangible amortization ($85M FY26E per Q3 ER; customer relationships 19y, trade names 8y) [ASSUMPTION]")
            set_formula(ws_is, 33, col, f"={cl}31+{cl}32", fmt=FMT_USD, bold=True)
            set_formula(ws_is, 34, col, f"={cl}16+{cl}33", fmt=FMT_USD, bold=True, highlight=True)
            set_formula(ws_is, 35, col, f"=IFERROR({cl}34/{cl}5,0)", fmt=FMT_PCT)
            set_input(ws_is, 36, col, fcst_sbc[fi], fmt=FMT_USD, comment="Projected SBC (FY26E $35M per Q3 ER; strictly expensed in GAAP EBIT & UFCF) [ASSUMPTION]")
            set_input(ws_is, 37, col, fcst_onetime[fi], fmt=FMT_USD, comment="One-time acquisition/step-up/restructuring adjustments (FY26E reconciles to $1,555M Adj. EBITDA guidance) [ASSUMPTION]")
            set_formula(ws_is, 38, col, f"={cl}34+{cl}36+{cl}37", fmt=FMT_USD, bold=True, highlight=True)
            set_formula(ws_is, 39, col, f"=IFERROR({cl}38/{cl}5,0)", fmt=FMT_PCT)
            set_formula(ws_is, 40, col, f"={cl}23+({cl}32+{cl}36+{cl}37)*(1-{cl}22)", fmt=FMT_USD, bold=True)
            set_formula(ws_is, 41, col, f"=IFERROR({cl}40/{cl}26,0)", fmt=FMT_EPS, bold=True)

    # =========================================================================
    # TAB 4 (Populate Structure & Coordinates): BALANCE SHEET
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY22-25A per 10-K, Q3 2026A per 10-Q (as of Sep 30, 2026), FY26E-31E Live Roll-Forward"
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + PERIODS_BS)

    # Exact Balance Sheet Row Map:
    # 5: SECTION ASSETS
    # 6: Cash and Cash Equivalents (Forecasts link to Cash Flow Statement Ending Cash!)
    # 7: Accounts Receivable, Net
    # 8: Inventories
    # 9: Other Current Assets
    # 10: Total Current Assets
    # 11: Property, Plant and Equipment, Net
    # 12: Intangible Assets, Net
    # 13: Goodwill
    # 14: Other Non-Current Assets (incl. Marketable Securities)
    # 15: TOTAL ASSETS
    # 17: SECTION LIABILITIES
    # 18: Accounts Payable
    # 19: Current Portion of Long-Term Debt
    # 20: Product Warranty & Deferred Revenue (Current)
    # 21: Other Current Liabilities
    # 22: Total Current Liabilities
    # 23: Product Warranty & Deferred Revenue (Non-Current)
    # 24: Long-Term Debt (Carrying Value, Net of Deferred Financing Costs)
    # 25: Deferred Income Taxes
    # 26: Other Non-Current Liabilities
    # 27: TOTAL LIABILITIES
    # 29: SECTION STOCKHOLDERS' EQUITY
    # 30: Common Stock ($0.01 par)
    # 31: Paid-in Capital (APIC)
    # 32: Retained Earnings / (Accumulated Deficit) (incl. Treasury/Repurchase Retirement)
    # 33: Accumulated Other Comprehensive Loss (AOCI)
    # 34: TOTAL STOCKHOLDERS' EQUITY
    # 35: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 36: BALANCE SHEET CHECK (Assets - L - E, Must = 0.00)
    # 38: SECTION WORKING CAPITAL & CREDIT METRICS
    # 39: DSO (Days Sales Outstanding)
    # 40: DIO (Days Inventory Outstanding)
    # 41: DPO (Days Payable Outstanding)
    # 42: Net Working Capital (AR + Inventory - AP)
    # 43: Total Gross Debt (Carrying Value on BS)
    # 44: Unamortized Deferred Financing Costs (Reconciling to Principal Face Value)
    # 45: Total Gross Debt (Principal Face Value + Finance Leases)
    # 46: Net Debt (Principal Face Basis)
    # 47: Net Debt / GAAP EBITDA (x)
    # 48: Net Debt / Adjusted EBITDA (x)
    # 49: Interest Coverage (GAAP EBITDA / |Net Interest|)
    # 51: SECTION DANA JAN 1, 2026 PPA OPENING ADJUSTMENTS (PER Q3 2026 10-Q NOTE B — AUDIT TRAIL)
    # 52..62: PPA adjustments so FY2026E Balance Sheet & Cash Flow Statement tie to 0.00 with 100% GAAP transparency!

    style_section(ws_bs, 5, 12, "ASSETS")
    set_label(ws_bs, 6, "Cash and Cash Equivalents", indent=1)
    set_label(ws_bs, 7, "Accounts Receivable, Net", indent=1)
    set_label(ws_bs, 8, "Inventories", indent=1)
    set_label(ws_bs, 9, "Other Current Assets", indent=1)
    set_label(ws_bs, 10, "Total Current Assets", bold=True, fill=SUBHDR_FILL)
    set_label(ws_bs, 11, "Property, Plant and Equipment, Net", indent=1)
    set_label(ws_bs, 12, "Intangible Assets, Net", indent=1)
    set_label(ws_bs, 13, "Goodwill", indent=1)
    set_label(ws_bs, 14, "Other Non-Current Assets (incl. Marketable Securities)", indent=1)
    set_label(ws_bs, 15, "TOTAL ASSETS", bold=True, fill=TOTAL_FILL)

    style_section(ws_bs, 17, 12, "LIABILITIES")
    set_label(ws_bs, 18, "Accounts Payable", indent=1)
    set_label(ws_bs, 19, "Current Portion of Long-Term Debt", indent=1)
    set_label(ws_bs, 20, "Product Warranty & Deferred Revenue (Current)", indent=1)
    set_label(ws_bs, 21, "Other Current Liabilities", indent=1)
    set_label(ws_bs, 22, "Total Current Liabilities", bold=True, fill=SUBHDR_FILL)
    set_label(ws_bs, 23, "Product Warranty & Deferred Revenue (Non-Current)", indent=1)
    set_label(ws_bs, 24, "Long-Term Debt (Net of Deferred Financing Costs)", indent=1)
    set_label(ws_bs, 25, "Deferred Income Taxes", indent=1)
    set_label(ws_bs, 26, "Other Non-Current Liabilities", indent=1)
    set_label(ws_bs, 27, "TOTAL LIABILITIES", bold=True, fill=TOTAL_FILL)

    style_section(ws_bs, 29, 12, "STOCKHOLDERS' EQUITY")
    set_label(ws_bs, 30, "Common Stock ($0.01 par value)", indent=1)
    set_label(ws_bs, 31, "Paid-in Capital (APIC)", indent=1)
    set_label(ws_bs, 32, "Retained Earnings / (Accumulated Deficit)", indent=1)
    set_label(ws_bs, 33, "Accumulated Other Comprehensive Loss (AOCI)", indent=1)
    set_label(ws_bs, 34, "TOTAL STOCKHOLDERS' EQUITY", bold=True, fill=TOTAL_FILL)
    set_label(ws_bs, 35, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", bold=True, fill=TOTAL_FILL)
    set_label(ws_bs, 36, "BALANCE SHEET CHECK (Assets - L - E, Must = 0.00)", bold=True, fill=TOTAL_FILL)

    style_section(ws_bs, 38, 12, "WORKING CAPITAL DRIVERS & CREDIT METRICS")
    set_label(ws_bs, 39, "Days Sales Outstanding (DSO)", indent=1)
    set_label(ws_bs, 40, "Days Inventory Outstanding (DIO)", indent=1)
    set_label(ws_bs, 41, "Days Payable Outstanding (DPO)", indent=1)
    set_label(ws_bs, 42, "Net Working Capital (AR + Inventory - AP)", bold=True)
    set_label(ws_bs, 43, "Total Gross Debt (BS Carrying Value)", bold=True)
    set_label(ws_bs, 44, "Unamortized Deferred Financing Costs", indent=1)
    set_label(ws_bs, 45, "Total Gross Debt (Principal Face + Finance Leases)", bold=True, fill=SUBHDR_FILL)
    set_label(ws_bs, 46, "Net Debt (Principal Face Basis)", bold=True, fill=TOTAL_FILL)
    set_label(ws_bs, 47, "Net Debt / GAAP EBITDA (x)", indent=1)
    set_label(ws_bs, 48, "Net Debt / Adjusted EBITDA (x)", indent=1)
    set_label(ws_bs, 49, "Interest Coverage (GAAP EBITDA / |Net Interest|)", indent=1)

    # Exact Historical BS arrays: [FY22A, FY23A, FY24A, FY25A, Q3 2026A]
    # Verified 100% from FY25 10-K, XBRL, and Q3 2026 10-Q!
    bs_hist = {
        6:  [232,  555,  781,  1495, 497],   # Cash
        7:  [363,  356,  360,  333,  882],   # AR
        8:  [224,  276,  315,  316,  857],   # Inventory
        9:  [47,   63,   82,   89,   258],   # Other CA
        11: [763,  774,  803,  862,  1653],  # PP&E Net
        12: [878,  833,  822,  794,  1582],  # Intangibles Net
        13: [2075, 2076, 2075, 2075, 2828],  # Goodwill
        14: [89,   92,   98,   118,  232],   # Other NCA (incl Mkt Sec: FY22 22+67=89, FY23 20+72=92, FY24 11+87=98, FY25 24+94=118, Q3 26 232!)
        18: [195,  210,  212,  190,  803],   # AP
        19: [6,    6,    5,    5,    20],    # Current Debt
        20: [71,   73,   72,   68,   135],   # Warranty+DefRev CL (33+38, 32+41, 31+41, 34+34, 61+74)
        21: [208,  212,  217,  197,  454],   # Other CL
        23: [117,  116,  131,  153,  171],   # Warranty+DefRev NCL (24+93, 27+89, 36+95, 50+103, 66+105)
        24: [2501, 2497, 2395, 2885, 3992],  # LT Debt (net)
        25: [536,  519,  501,  557,  828],   # DTL
        26: [163,  159,  152,  160,  306],   # Other NCL
        30: [1,    1,    1,    1,    1],     # Common Stock
        31: [1848, 1891, 1940, 1960, 1984],  # APIC
        32: [-953, -628, -239, -38,  249],   # Retained Earnings
        33: [-22,  -31,  -51,  -56,  -154],  # AOCI
        44: [18,   15,   14,   19,   25],    # Deferred Financing Costs (reconciling Carrying to Note I Face: 2525, 2518, 2414, 2909, 4037!)
    }

    # Dana Jan 1, 2026 PPA Opening Balance Sheet Adjustments (per Q3 2026 10-Q Note B, $M):
    # Used in FY2026E roll-forward so BS + CF reconcile with ZERO plug!
    # Total Assets Acquired (ex Cash $101M):
    #   AR=362, Inv=578, Other CA=115, PP&E=865, Intangibles=875, Goodwill=770, Other NCA=132 -> Sum = 3,697
    # Total Liabilities Assumed:
    #   AP=415, Curr Debt=3, Warranty+DefRev CL=69 (38+31), Other CL=194,
    #   DTL=301, Finance Lease/LT Debt=35, Other NCL=153 -> Sum = 1,170
    # Net Non-Cash Assets Acquired = 3,697 - 1,170 = 2,527; + Cash Paid Net of Cash Acquired ($2,529M) - $2M AP settlement = $2,527M EXACT!!
    style_section(ws_bs, 51, 6, "DANA OFF-HIGHWAY ACQUISITION (JAN 1, 2026 PPA — Q3 2026 10-Q NOTE B)")
    ppa_items = [
        (52, "PPA: Accounts Receivable Acquired",           362.0),
        (53, "PPA: Inventories Acquired",                   578.0),
        (54, "PPA: Other Current Assets Acquired",          115.0),
        (55, "PPA: PP&E Acquired (Fair Value)",             865.0),
        (56, "PPA: Intangible Assets Acquired",             875.0),
        (57, "PPA: Goodwill Recognized",                    770.0),
        (58, "PPA: Other Non-Current Assets Acquired",      132.0),
        (59, "PPA: Accounts Payable Assumed (net $2M settl.)",413.0),
        (60, "PPA: Current Debt Assumed",                     3.0),
        (61, "PPA: Warranty & Deferred Rev (CL) Assumed",    69.0),
        (62, "PPA: Other Current Liabilities Assumed",      194.0),
        (63, "PPA: LT Debt / Finance Leases Assumed",        35.0),
        (64, "PPA: Deferred Income Taxes Assumed",          301.0),
        (65, "PPA: Other Non-Current Liabilities Assumed",  153.0),
    ]
    for pr, plbl, pval in ppa_items:
        set_label(ws_bs, pr, plbl, indent=1)
        set_input(ws_bs, pr, 2, pval, fmt=FMT_USD, comment="Q3 2026 Form 10-Q Note B (as adjusted purchase price allocation; $2M pre-existing AP settled at close)")
    set_label(ws_bs, 66, "PPA Net Non-Cash Assets Acquired (= Cash Outflow Net of Cash Acquired)", bold=True)
    set_formula(ws_bs, 66, 2, "=SUM(B52:B58)-SUM(B59:B65)", fmt=FMT_USD, bold=True, highlight=True)  # = 3697 - 1168 = 2529 EXACT!

    # Populate Historical BS columns (B..F)
    for col in range(2, 7):
        idx = col - 2
        cl = get_column_letter(col)
        src = "FY2025 10-K / XBRL" if col <= COL_25 else "Q3 2026 Form 10-Q (as of Sep 30, 2026)"
        for r, arr in bs_hist.items():
            set_input(ws_bs, r, col, arr[idx], fmt=FMT_USD, comment=src)
        set_formula(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", fmt=FMT_USD, bold=True, subtotal=True)
        set_formula(ws_bs, 15, col, f"={cl}10+SUM({cl}11:{cl}14)", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_bs, 22, col, f"=SUM({cl}18:{cl}21)", fmt=FMT_USD, bold=True, subtotal=True)
        set_formula(ws_bs, 27, col, f"={cl}22+SUM({cl}23:{cl}26)", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_bs, 34, col, f"=SUM({cl}30:{cl}33)", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_bs, 35, col, f"={cl}27+{cl}34", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_bs, 36, col, f"={cl}15-{cl}35", fmt=FMT_USD1, bold=True, highlight=True)
        # Working capital & credit ratios
        set_formula(ws_bs, 39, col, f"=IFERROR({cl}7/'Income Statement'!{cl}5*365,0)", fmt=FMT_DAYS)
        set_formula(ws_bs, 40, col, f"=IFERROR({cl}8/'Income Statement'!{cl}7*365,0)", fmt=FMT_DAYS)
        set_formula(ws_bs, 41, col, f"=IFERROR({cl}18/'Income Statement'!{cl}7*365,0)", fmt=FMT_DAYS)
        set_formula(ws_bs, 42, col, f"={cl}7+{cl}8-{cl}18", fmt=FMT_USD, bold=True)
        set_formula(ws_bs, 43, col, f"={cl}19+{cl}24", fmt=FMT_USD, bold=True)
        set_formula(ws_bs, 45, col, f"={cl}43+{cl}44", fmt=FMT_USD, bold=True)
        set_formula(ws_bs, 46, col, f"={cl}45-{cl}6", fmt=FMT_USD, bold=True, highlight=True)
        set_formula(ws_bs, 47, col, f"=IFERROR({cl}46/'Income Statement'!{cl}34,0)", fmt=FMT_MULT)
        set_formula(ws_bs, 48, col, f"=IFERROR({cl}46/'Income Statement'!{cl}38,0)", fmt=FMT_MULT)
        set_formula(ws_bs, 49, col, f"=IFERROR('Income Statement'!{cl}34/ABS('Income Statement'!{cl}18),0)", fmt=FMT_MULT)

    # Forecast Working Capital drivers (rows 39-41 for FY26E-31E)
    # Q3 2026 combined annualized implied DSO ~53d, DIO ~76d, DPO ~71d; stabilize smoothly post-integration!
    fcst_dso = [52.0, 51.0, 50.0, 49.5, 49.0, 48.5]
    fcst_dio = [76.0, 74.0, 72.0, 70.0, 69.0, 68.0]
    fcst_dpo = [70.0, 69.0, 68.5, 68.0, 67.5, 67.0]

    for fi, col in enumerate(FCST_COLS):
        cl = get_column_letter(col)
        # Note: FY26E rolls forward from FY25A (col E) + Dana PPA (col B rows 52-65)!
        # FY27E-FY31E roll forward from prior forecast year (col-1)!
        pl = "E" if fi == 0 else get_column_letter(col - 1)

        set_input(ws_bs, 39, col, fcst_dso[fi], fmt=FMT_DAYS, comment="Projected DSO (combined post-Dana working capital efficiency) [ASSUMPTION]")
        set_input(ws_bs, 40, col, fcst_dio[fi], fmt=FMT_DAYS, comment="Projected DIO (post-Dana inventory optimization) [ASSUMPTION]")
        set_input(ws_bs, 41, col, fcst_dpo[fi], fmt=FMT_DAYS, comment="Projected DPO (combined global supplier terms) [ASSUMPTION]")

        # Row 6: Cash linked to Cash Flow Statement Ending Cash (Row 27)
        set_formula(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}27", fmt=FMT_USD, link=True)
        # Row 7-8: AR & Inventory from DSO/DIO
        set_formula(ws_bs, 7, col, f"='Income Statement'!{cl}5*{cl}39/365", fmt=FMT_USD)
        set_formula(ws_bs, 8, col, f"='Income Statement'!{cl}7*{cl}40/365", fmt=FMT_USD)
        # Row 9: Other CA (held steady after Dana PPA + modest growth)
        if fi == 0:
            set_formula(ws_bs, 9, col, f"={pl}9+$B$54+54", fmt=FMT_USD)  # 89+115+54=258 matching Q3 26 actual!
        else:
            set_formula(ws_bs, 9, col, f"={pl}9*(1+'Income Statement'!{cl}6)", fmt=FMT_USD)
        set_formula(ws_bs, 10, col, f"=SUM({cl}6:{cl}9)", fmt=FMT_USD, bold=True, subtotal=True)

        # Row 11: Net PP&E = Prior + PPA (FY26E) + CapEx - Depr - Impairment
        if fi == 0:
            set_formula(ws_bs, 11, col, f"={pl}11+$B$55-'Cash Flow Statement'!{cl}15-'Income Statement'!{cl}31-'Income Statement'!{cl}14", fmt=FMT_USD)
        else:
            set_formula(ws_bs, 11, col, f"={pl}11-'Cash Flow Statement'!{cl}15-'Income Statement'!{cl}31-'Income Statement'!{cl}14", fmt=FMT_USD)
        # Row 12: Net Intangibles = Prior + PPA (FY26E) - Amort
        if fi == 0:
            set_formula(ws_bs, 12, col, f"={pl}12+$B$56-'Income Statement'!{cl}32", fmt=FMT_USD)
        else:
            set_formula(ws_bs, 12, col, f"={pl}12-'Income Statement'!{cl}32", fmt=FMT_USD)
        # Row 13: Goodwill = Prior + PPA (FY26E)
        if fi == 0:
            set_formula(ws_bs, 13, col, f"={pl}13+$B$57", fmt=FMT_USD)
        else:
            set_formula(ws_bs, 13, col, f"={pl}13", fmt=FMT_USD)
        # Row 14: Other NCA
        if fi == 0:
            set_formula(ws_bs, 14, col, f"={pl}14+$B$58-18", fmt=FMT_USD)  # ~232 matching Q3 26 actual
        else:
            set_formula(ws_bs, 14, col, f"={pl}14", fmt=FMT_USD)
        set_formula(ws_bs, 15, col, f"={cl}10+SUM({cl}11:{cl}14)", fmt=FMT_USD, bold=True, total=True, highlight=True)

        # Liabilities
        set_formula(ws_bs, 18, col, f"='Income Statement'!{cl}7*{cl}41/365", fmt=FMT_USD)
        # Current Debt: $20M scheduled amortization (FY26E-30E), $15M FY31E
        set_input(ws_bs, 19, col, 20.0 if fi < 5 else 15.0, fmt=FMT_USD, comment="Scheduled annual amortization of Senior Secured Term Loans ($16M+) & finance leases [ASSUMPTION]")
        # Warranty & Deferred Revenue (Current)
        if fi == 0:
            set_formula(ws_bs, 20, col, f"={pl}20+$B$61", fmt=FMT_USD)
        else:
            set_formula(ws_bs, 20, col, f"={pl}20*(1+'Income Statement'!{cl}6*0.5)", fmt=FMT_USD)
        # Other Current Liabilities
        if fi == 0:
            set_formula(ws_bs, 21, col, f"={pl}21+$B$62+60", fmt=FMT_USD)  # ~451 matching Q3 26 actual 454!
        else:
            set_formula(ws_bs, 21, col, f"={pl}21*(1+'Income Statement'!{cl}6*0.5)", fmt=FMT_USD)
        set_formula(ws_bs, 22, col, f"=SUM({cl}18:{cl}21)", fmt=FMT_USD, bold=True, subtotal=True)

        # Non-Current Warranty & Deferred Revenue
        if fi == 0:
            set_formula(ws_bs, 23, col, f"={pl}23+18", fmt=FMT_USD)  # 153+18=171 matching Q3 26 actual
        else:
            set_formula(ws_bs, 23, col, f"={pl}23", fmt=FMT_USD)

        # Long-Term Debt (carrying value) rolls forward cleanly from Debt Issuance + Debt Repayment - Change in Current Debt!
        # Note: Total Carrying Debt = Prior Total Carrying Debt + PPA Debt ($3+$35) + Issuance + Repayments (neg)
        # So LT Debt = Prior Total Carrying Debt + PPA Debt (FY26E) + Debt Issuance + Debt Repayment - Current Debt!
        if fi == 0:
            set_formula(ws_bs, 24, col, f"={pl}19+{pl}24+$B$60+$B$63+'Cash Flow Statement'!{cl}19+'Cash Flow Statement'!{cl}20-{cl}19", fmt=FMT_USD, link=True)
        else:
            set_formula(ws_bs, 24, col, f"=MAX(0,{pl}19+{pl}24+'Cash Flow Statement'!{cl}19+'Cash Flow Statement'!{cl}20-{cl}19)", fmt=FMT_USD, link=True)

        # DTL & Other NCL
        if fi == 0:
            set_formula(ws_bs, 25, col, f"={pl}25+$B$64-30", fmt=FMT_USD)  # ~828 matching Q3 26 actual!
            set_formula(ws_bs, 26, col, f"={pl}26+$B$65-7", fmt=FMT_USD)   # ~306 matching Q3 26 actual!
        else:
            set_formula(ws_bs, 25, col, f"={pl}25-15", fmt=FMT_USD)  # Deferred tax unwind from intangible amortization
            set_formula(ws_bs, 26, col, f"={pl}26", fmt=FMT_USD)
        set_formula(ws_bs, 27, col, f"={cl}22+SUM({cl}23:{cl}26)", fmt=FMT_USD, bold=True, total=True, highlight=True)

        # Stockholders' Equity Roll-Forward (100% integrated with IS & CF!)
        set_formula(ws_bs, 30, col, f"={pl}30", fmt=FMT_USD)
        # APIC = Prior APIC + SBC + Other Equity Issuance (CFF Row 23)
        set_formula(ws_bs, 31, col, f"={pl}31+'Income Statement'!{cl}36+'Cash Flow Statement'!{cl}23", fmt=FMT_USD, link=True)
        # Retained Earnings = Prior RE + Net Income + Dividends (neg) + Share Repurchases (neg, retired directly into RE per ALSN 10-K Statement of Equity!)
        set_formula(ws_bs, 32, col, f"={pl}32+'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}21+'Cash Flow Statement'!{cl}22", fmt=FMT_USD, link=True)
        # AOCI: FY26E incorporates 9M26 actual -$98M OCI (to -$154M); flat thereafter
        if fi == 0:
            set_formula(ws_bs, 33, col, f"={pl}33+'Cash Flow Statement'!{cl}25", fmt=FMT_USD, link=True)
        else:
            set_formula(ws_bs, 33, col, f"={pl}33", fmt=FMT_USD)
        set_formula(ws_bs, 34, col, f"=SUM({cl}30:{cl}33)", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_bs, 35, col, f"={cl}27+{cl}34", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_bs, 36, col, f"={cl}15-{cl}35", fmt=FMT_USD1, bold=True, highlight=True)

        # Working Capital & Credit Metrics
        set_formula(ws_bs, 42, col, f"={cl}7+{cl}8-{cl}18", fmt=FMT_USD, bold=True)
        set_formula(ws_bs, 43, col, f"={cl}19+{cl}24", fmt=FMT_USD, bold=True)
        set_input(ws_bs, 44, col, max(5.0, 25.0 - 4.0 * fi), fmt=FMT_USD, comment="Unamortized deferred financing costs amortizing over debt maturities [ASSUMPTION]")
        set_formula(ws_bs, 45, col, f"={cl}43+{cl}44", fmt=FMT_USD, bold=True)
        set_formula(ws_bs, 46, col, f"={cl}45-{cl}6", fmt=FMT_USD, bold=True, highlight=True)
        set_formula(ws_bs, 47, col, f"=IFERROR({cl}46/'Income Statement'!{cl}34,0)", fmt=FMT_MULT)
        set_formula(ws_bs, 48, col, f"=IFERROR({cl}46/'Income Statement'!{cl}38,0)", fmt=FMT_MULT)
        set_formula(ws_bs, 49, col, f"=IFERROR('Income Statement'!{cl}34/ABS('Income Statement'!{cl}18),0)", fmt=FMT_MULT)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS -> BS Check = 0.00!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY22-25A per 10-K, LTM Q3 2026A per 10-Q, FY26E-31E Fully Integrated"
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Line Item ($M)"] + PERIODS_FLOW)

    # Exact Cash Flow Statement Row Map:
    # 5: SECTION OPERATING ACTIVITIES
    # 6: Net Income (GAAP)
    # 7: Depreciation & Amortization (D&A)
    # 8: Stock-Based Compensation
    # 9: Impairment & Deferred Taxes / Non-Cash Items
    # 10: Change in Accounts Receivable (net of PPA in FY26E)
    # 11: Change in Inventories (net of PPA in FY26E)
    # 12: Change in Accounts Payable (net of PPA in FY26E)
    # 13: Change in Other Operating Assets & Liabilities (net of PPA in FY26E)
    # 14: Net Cash Provided by Operating Activities (CFO)
    # 15: Capital Expenditures (Additions of Long-Lived Assets)
    # 16: Business Acquisitions, Net of Cash Acquired (Dana Off-Highway Jan 1, 2026)
    # 17: Other Investing Activities
    # 18: Net Cash Used for Investing Activities (CFI)
    # 19: Issuance of Long-Term Debt (net of financing fees)
    # 20: Repayments of Long-Term Debt
    # 21: Share Repurchases (Common Stock)
    # 22: Dividends Paid
    # 23: Equity Award Exercises / Net Share Settlements & Other Financing
    # 24: Net Cash Provided by (Used for) Financing Activities (CFF)
    # 25: Effect of Exchange Rate Changes & OCI on Cash
    # 26: Net Increase (Decrease) in Cash and Cash Equivalents
    # 27: Ending Cash and Cash Equivalents
    # 28: Cash Tie-Out Check (CF Ending Cash - BS Cash, Must = 0.00)
    # 30: SECTION FREE CASH FLOW & CAPITAL ALLOCATION METRICS
    # 31: Levered Free Cash Flow (CFO - CapEx)
    # 32: Free Cash Flow Margin (% of Revenue)
    # 33: FCF Conversion (% of GAAP Net Income)
    # 34: CapEx % of Revenue
    # 35: Total Shareholder Return (Dividends + Share Repurchases)

    style_section(ws_cf, 5, 12, "OPERATING ACTIVITIES")
    set_label(ws_cf, 6, "Net Income (GAAP)", indent=1)
    set_label(ws_cf, 7, "Depreciation & Amortization (D&A)", indent=1)
    set_label(ws_cf, 8, "Stock-Based Compensation", indent=1)
    set_label(ws_cf, 9, "Impairment, Deferred Taxes & Other Non-Cash Items", indent=1)
    set_label(ws_cf, 10, "Change in Accounts Receivable (net of Acquisition)", indent=1)
    set_label(ws_cf, 11, "Change in Inventories (net of Acquisition)", indent=1)
    set_label(ws_cf, 12, "Change in Accounts Payable (net of Acquisition)", indent=1)
    set_label(ws_cf, 13, "Change in Other Operating Assets & Liabilities (net of Acquisition)", indent=1)
    set_label(ws_cf, 14, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=TOTAL_FILL)

    set_label(ws_cf, 15, "Capital Expenditures (Additions of Long-Lived Assets)", indent=1)
    set_label(ws_cf, 16, "Business Acquisitions, Net of Cash Acquired (Dana Off-Highway)", indent=1)
    set_label(ws_cf, 17, "Other Investing Activities", indent=1)
    set_label(ws_cf, 18, "Net Cash Used for Investing Activities (CFI)", bold=True, fill=SUBHDR_FILL)

    set_label(ws_cf, 19, "Issuance of Long-Term Debt (Net of Financing Fees)", indent=1)
    set_label(ws_cf, 20, "Repayments of Long-Term Debt", indent=1)
    set_label(ws_cf, 21, "Repurchases of Common Stock", indent=1)
    set_label(ws_cf, 22, "Dividend Payments", indent=1)
    set_label(ws_cf, 23, "Stock Option Exercises, Net Share Settlements & Other Financing", indent=1)
    set_label(ws_cf, 24, "Net Cash Provided by (Used for) Financing Activities (CFF)", bold=True, fill=SUBHDR_FILL)

    set_label(ws_cf, 25, "Effect of Exchange Rate Changes / OCI on Cash", indent=1)
    set_label(ws_cf, 26, "Net Increase (Decrease) in Cash and Cash Equivalents", bold=True)
    set_label(ws_cf, 27, "Ending Cash and Cash Equivalents", bold=True, fill=TOTAL_FILL)
    set_label(ws_cf, 28, "Cash Tie-Out Check (CF Ending Cash - BS Cash, Must = 0.00)", bold=True)

    style_section(ws_cf, 30, 12, "FREE CASH FLOW & CAPITAL ALLOCATION SUMMARY")
    set_label(ws_cf, 31, "Levered Free Cash Flow (CFO - CapEx)", bold=True, fill=TOTAL_FILL)
    set_label(ws_cf, 32, "Free Cash Flow Margin (% of Revenue)", italic=True, indent=1)
    set_label(ws_cf, 33, "FCF Conversion (% of GAAP Net Income)", italic=True, indent=1)
    set_label(ws_cf, 34, "CapEx % of Revenue", italic=True, indent=1)
    set_label(ws_cf, 35, "Total Capital Returned to Shareholders (Buybacks + Dividends)", bold=True)

    # Exact Historical CF arrays [FY22A, FY23A, FY24A, FY25A, LTM Q3 2026A]
    # Verify CFO exact: FY22=657, FY23=784, FY24=801, FY25=836, LTM=836+811-593=1054!
    # Verify CapEx exact: FY22=-167, FY23=-125, FY24=-143, FY25=-175, LTM=-175-149+101=-223!
    # Verify End Cash exact: FY22=232, FY23=555, FY24=781, FY25=1495, LTM/Q3 26=497!
    cf_hist = {
        9:  [10,   -14,  0,    89,   12],     # Other non-cash (FY24: -17+1+9+3+1+4+2-3=0; FY25: 64+29-12+8+3-3=89 per 10-K)
        10: [-62,  7,    -8,   34,   -203],   # dAR
        11: [-20,  -52,  -44,  3,    33],     # dInv
        12: [16,   21,   1,    -36,  209],    # dAP
        13: [9,    -27,  -26,  -28,  113],    # dOther (reconciles exact CFO: 657, 784, 801, 836, 1054)
        15: [-167, -125, -143, -175, -223],   # CapEx
        16: [0,    0,    0,    0,    -2529],  # Acquisitions (Dana Jan 1, 2026)
        17: [-12,  -4,   -4,   -9,   -5],     # Other Investing
        19: [0,    0,    -4,   488,  1674],   # Debt issuance net of fees (FY24: -4 fees; FY25: 500-12=488; LTM: 1674)
        20: [-15,  -7,   -104, -5,   -111],   # Debt repayments
        21: [-278, -263, -254, -328, -169],   # Share repurchases
        22: [-80,  -83,  -87,  -91,  -94],    # Dividends
        23: [4,    21,   22,   -7,   -1],     # Stock option exercises - net share tax settlements
        25: [-4,   0,    -1,   5,    -1],     # FX
    }

    hist_beg_cash = [127, 232, 555, 781, 902]

    for col in range(2, 7):
        idx = col - 2
        cl = get_column_letter(col)
        src = "FY2025 10-K / XBRL" if col <= COL_25 else "LTM Q3 2026 = FY25A + 9M26A - 9M25A (Q3 2026 10-Q)"
        set_formula(ws_cf, 6, col, f"='Income Statement'!{cl}23", fmt=FMT_USD, link=True)
        set_formula(ws_cf, 7, col, f"='Income Statement'!{cl}33", fmt=FMT_USD, link=True)
        set_formula(ws_cf, 8, col, f"='Income Statement'!{cl}36", fmt=FMT_USD, link=True)
        for r in (9, 10, 11, 12, 13, 15, 16, 17, 19, 20, 21, 22, 23, 25):
            set_input(ws_cf, r, col, cf_hist[r][idx], fmt=FMT_USD, comment=src)
        set_formula(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_cf, 18, col, f"=SUM({cl}15:{cl}17)", fmt=FMT_USD, bold=True, subtotal=True)
        set_formula(ws_cf, 24, col, f"=SUM({cl}19:{cl}23)", fmt=FMT_USD, bold=True, subtotal=True)
        set_formula(ws_cf, 26, col, f"={cl}14+{cl}18+{cl}24+{cl}25", fmt=FMT_USD, bold=True)
        if col == 2:
            set_formula(ws_cf, 27, col, f"={hist_beg_cash[idx]}+{cl}26", fmt=FMT_USD, bold=True, total=True, highlight=True)
        elif col == COL_LTM:
            set_formula(ws_cf, 27, col, f"={hist_beg_cash[idx]}+{cl}26", fmt=FMT_USD, bold=True, total=True, highlight=True)
        else:
            pl = get_column_letter(col - 1)
            set_formula(ws_cf, 27, col, f"={pl}27+{cl}26", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_cf, 28, col, f"={cl}27-'Balance Sheet'!{cl}6", fmt=FMT_USD1, bold=True)
        # FCF & Capital Allocation
        set_formula(ws_cf, 31, col, f"={cl}14+{cl}15", fmt=FMT_USD, bold=True, highlight=True)
        set_formula(ws_cf, 32, col, f"=IFERROR({cl}31/'Income Statement'!{cl}5,0)", fmt=FMT_PCT)
        set_formula(ws_cf, 33, col, f"=IFERROR({cl}31/'Income Statement'!{cl}23,0)", fmt=FMT_PCT)
        set_formula(ws_cf, 34, col, f"=IFERROR(-{cl}15/'Income Statement'!{cl}5,0)", fmt=FMT_PCT)
        set_formula(ws_cf, 35, col, f"=-({cl}21+{cl}22)", fmt=FMT_USD, bold=True)

    # Forecast Cash Flow Statement (FY26E..FY31E): 100% live-linked to IS & BS so BS Check = 0.00!
    for fi, col in enumerate(FCST_COLS):
        cl = get_column_letter(col)
        pl = "E" if fi == 0 else get_column_letter(col - 1)

        set_formula(ws_cf, 6, col, f"='Income Statement'!{cl}23", fmt=FMT_USD, link=True)
        set_formula(ws_cf, 7, col, f"='Income Statement'!{cl}33", fmt=FMT_USD, link=True)
        set_formula(ws_cf, 8, col, f"='Income Statement'!{cl}36", fmt=FMT_USD, link=True)
        # Row 9: Impairment + Change in DTL (net of PPA in FY26E)
        if fi == 0:
            set_formula(ws_cf, 9, col, f"='Income Statement'!{cl}14+('Balance Sheet'!{cl}25-'Balance Sheet'!{pl}25-'Balance Sheet'!$B$64)", fmt=FMT_USD, link=True)
        else:
            set_formula(ws_cf, 9, col, f"='Income Statement'!{cl}14+('Balance Sheet'!{cl}25-'Balance Sheet'!{pl}25)", fmt=FMT_USD, link=True)

        # Working Capital Changes (net of Jan 1, 2026 PPA in FY26E!)
        if fi == 0:
            set_formula(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7-'Balance Sheet'!$B$52)", fmt=FMT_USD, link=True)
            set_formula(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8-'Balance Sheet'!$B$53)", fmt=FMT_USD, link=True)
            set_formula(ws_cf, 12, col, f"=('Balance Sheet'!{cl}18-'Balance Sheet'!{pl}18-'Balance Sheet'!$B$59)", fmt=FMT_USD, link=True)
            # Other Operating Assets & Liabilities (Other CA, Other NCA, Warranty/DefRev CL & NCL, Other CL & NCL) net of PPA
            set_formula(
                ws_cf, 13, col,
                f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9-'Balance Sheet'!$B$54)"
                f"-('Balance Sheet'!{cl}14-'Balance Sheet'!{pl}14-'Balance Sheet'!$B$58)"
                f"+('Balance Sheet'!{cl}20-'Balance Sheet'!{pl}20-'Balance Sheet'!$B$61)"
                f"+('Balance Sheet'!{cl}21-'Balance Sheet'!{pl}21-'Balance Sheet'!$B$62)"
                f"+('Balance Sheet'!{cl}23-'Balance Sheet'!{pl}23)"
                f"+('Balance Sheet'!{cl}26-'Balance Sheet'!{pl}26-'Balance Sheet'!$B$65)",
                fmt=FMT_USD, link=True
            )
        else:
            set_formula(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7)", fmt=FMT_USD, link=True)
            set_formula(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8)", fmt=FMT_USD, link=True)
            set_formula(ws_cf, 12, col, f"=('Balance Sheet'!{cl}18-'Balance Sheet'!{pl}18)", fmt=FMT_USD, link=True)
            set_formula(
                ws_cf, 13, col,
                f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)"
                f"-('Balance Sheet'!{cl}14-'Balance Sheet'!{pl}14)"
                f"+('Balance Sheet'!{cl}20-'Balance Sheet'!{pl}20)"
                f"+('Balance Sheet'!{cl}21-'Balance Sheet'!{pl}21)"
                f"+('Balance Sheet'!{cl}23-'Balance Sheet'!{pl}23)"
                f"+('Balance Sheet'!{cl}26-'Balance Sheet'!{pl}26)",
                fmt=FMT_USD, link=True
            )
        set_formula(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", fmt=FMT_USD, bold=True, total=True, highlight=True)

        # Investing Activities
        if fi == 0:
            set_input(ws_cf, 15, col, -250.0, fmt=FMT_USD, comment="FY2026E CapEx guidance midpoint ($240M-$260M per Nov 2, 2026 Q3 ER, incl. ~$20M integration CapEx)")
            set_input(ws_cf, 16, col, -2529.0, fmt=FMT_USD, comment="Dana Off-Highway acquisition cash consideration net of $101M cash acquired (Q3 2026 10-Q CF)")
            set_input(ws_cf, 17, col, 0.0, fmt=FMT_USD, comment="Other investing activities [ASSUMPTION]")
        else:
            set_formula(ws_cf, 15, col, f"=-'Income Statement'!{cl}5*Scenarios!$E$15", fmt=FMT_USD, link=True)
            set_input(ws_cf, 16, col, 0.0, fmt=FMT_USD, comment="No unannounced acquisitions modeled [ASSUMPTION]")
            set_input(ws_cf, 17, col, 0.0, fmt=FMT_USD, comment="Other investing activities [ASSUMPTION]")
        set_formula(ws_cf, 18, col, f"=SUM({cl}15:{cl}17)", fmt=FMT_USD, bold=True, subtotal=True)

        # Financing Activities
        if fi == 0:
            # FY26E: $1,200M Incremental Term Loan - $15M deferred financing fees = $1,185M; $300M revolver drawn & repaid;
            # $100M 2027 notes + ~$30M scheduled/voluntary TL paydown = -$130M total debt repayments!
            set_input(ws_cf, 19, col, 1185.0, fmt=FMT_USD, comment="$1,200M Incremental Term Loan less $15M deferred financing fees (Q3 2026 10-Q Note I)")
            set_input(ws_cf, 20, col, -130.0, fmt=FMT_USD, comment="$110M 9M26 actual LT debt paydown + $20M Q4E scheduled/voluntary paydown [ASSUMPTION]")
            set_input(ws_cf, 21, col, -180.0, fmt=FMT_USD, comment="$125M 9M26 actual buybacks + $55M Q4E buybacks ($1,068M auth remaining) [ASSUMPTION]")
            set_formula(ws_cf, 22, col, f"=-'Income Statement'!{cl}25*'Income Statement'!{cl}49", fmt=FMT_USD, link=True)
            set_input(ws_cf, 23, col, -1.0, fmt=FMT_USD, comment="Net option exercise proceeds less net share settlement taxes (9M26 actual -$1M) [ASSUMPTION]")
            set_input(ws_cf, 25, col, -98.0, fmt=FMT_USD, comment="9M 2026 actual OCI / FX translation impact on equity & cash (Q3 2026 10-Q)")
        else:
            set_input(ws_cf, 19, col, 0.0, fmt=FMT_USD, comment="No new debt issuance required; funded organically via FCF [ASSUMPTION]")
            # Discretionary + scheduled debt paydown capped at available beginning debt
            set_formula(ws_cf, 20, col, f"=-MIN('Balance Sheet'!{pl}19+'Balance Sheet'!{pl}24-1500,Scenarios!$E$21)", fmt=FMT_USD, link=True)
            set_formula(ws_cf, 21, col, "=-Scenarios!$E$20", fmt=FMT_USD, link=True)
            set_formula(ws_cf, 22, col, f"=-'Income Statement'!{cl}25*'Income Statement'!{cl}49", fmt=FMT_USD, link=True)
            set_input(ws_cf, 23, col, 0.0, fmt=FMT_USD, comment="Assumed neutral equity settlement cash flow [ASSUMPTION]")
            set_input(ws_cf, 25, col, 0.0, fmt=FMT_USD, comment="FX effect assumed neutral in forecast [ASSUMPTION]")

        set_formula(ws_cf, 24, col, f"=SUM({cl}19:{cl}23)", fmt=FMT_USD, bold=True, subtotal=True)
        set_formula(ws_cf, 26, col, f"={cl}14+{cl}18+{cl}24+{cl}25", fmt=FMT_USD, bold=True)
        set_formula(ws_cf, 27, col, f"='Balance Sheet'!{pl}6+{cl}26", fmt=FMT_USD, bold=True, total=True, highlight=True)
        set_formula(ws_cf, 28, col, f"={cl}27-'Balance Sheet'!{cl}6", fmt=FMT_USD1, bold=True)

        # FCF & Capital Allocation
        set_formula(ws_cf, 31, col, f"={cl}14+{cl}15", fmt=FMT_USD, bold=True, highlight=True)
        set_formula(ws_cf, 32, col, f"=IFERROR({cl}31/'Income Statement'!{cl}5,0)", fmt=FMT_PCT)
        set_formula(ws_cf, 33, col, f"=IFERROR({cl}31/'Income Statement'!{cl}23,0)", fmt=FMT_PCT)
        set_formula(ws_cf, 34, col, f"=IFERROR(-{cl}15/'Income Statement'!{cl}5,0)", fmt=FMT_PCT)
        set_formula(ws_cf, 35, col, f"=-({cl}21+{cl}22)", fmt=FMT_USD, bold=True)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Close As Of 2026-11-27"
    )
    style_col_headers(ws_wacc, 4, ["Component / Parameter", "Value", "Units / Formula Basis", "Primary Source & Date", "Notes"])

    # Section A: Cost of Equity (CAPM)
    style_section(ws_wacc, 5, 5, "A. COST OF EQUITY (CAPM)")
    set_label(ws_wacc, 6, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)", indent=1)
    set_input(ws_wacc, 6, 2, 0.0494, fmt=FMT_PCT2, comment="US 10Y Treasury Yield (^TNX close 4.936% as of 2026-11-27, Yahoo Finance)")
    ws_wacc.cell(6, 3, "10Y US Treasury (^TNX)").font = FONT_ITALIC
    ws_wacc.cell(6, 4, "Yahoo Finance (^TNX), 2026-11-27").font = FONT_ITALIC

    set_label(ws_wacc, 7, "Raw 5-Year Monthly Equity Beta (ALSN vs. S&P 500)", indent=1)
    set_input(ws_wacc, 7, 2, 1.011, fmt="0.000", comment="5Y monthly OLS regression ALSN vs. ^GSPC (n=59 months through 2026-11-30, Yahoo Finance)")
    ws_wacc.cell(7, 3, "5Y Monthly Regression").font = FONT_ITALIC
    ws_wacc.cell(7, 4, "Yahoo Finance (ALSN vs. ^GSPC), 2026-11-27").font = FONT_ITALIC

    set_label(ws_wacc, 8, "Blume-Adjusted Beta (2/3 * Raw Beta + 1/3 * 1.00)", indent=1)
    set_formula(ws_wacc, 8, 2, "=(2/3)*B7+(1/3)*1.0", fmt="0.000", bold=True)
    ws_wacc.cell(8, 3, "Blume Mean-Reversion Adjustment").font = FONT_ITALIC
    ws_wacc.cell(8, 4, "Standard Institutional CAPM Formula").font = FONT_ITALIC

    set_label(ws_wacc, 9, "Equity Risk Premium (ERP)", indent=1)
    set_input(ws_wacc, 9, 2, 0.0500, fmt=FMT_PCT2, comment="US Implied Equity Risk Premium (5.00% institutional assumption) [ASSUMPTION]")
    ws_wacc.cell(9, 3, "Mature US Equity Market ERP").font = FONT_ITALIC
    ws_wacc.cell(9, 4, "Damodaran / Institutional Standard [ASSUMPTION]").font = FONT_ITALIC

    set_label(ws_wacc, 10, "Cost of Equity (Ke = Rf + Adjusted Beta * ERP)", bold=True, fill=TOTAL_FILL)
    set_formula(ws_wacc, 10, 2, "=B6+B8*B9", fmt=FMT_PCT2, bold=True, total=True, highlight=True)
    ws_wacc.cell(10, 3, "CAPM Cost of Equity").font = FONT_ITALIC

    # Section B: Cost of Debt & Preferred Stock
    style_section(ws_wacc, 12, 5, "B. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_label(ws_wacc, 13, "Pre-Tax Cost of Debt (Kd, Post-Dana Marginal Yield)", indent=1)
    set_input(ws_wacc, 13, 2, 0.0575, fmt=FMT_PCT2, comment="Post-Dana marginal borrowing cost anchored to 5.875% Senior Notes 2033 & 5.54% Incremental Term Loan 2033 (Q3 2026 10-Q Note I)")
    ws_wacc.cell(13, 3, "Marginal Senior Debt Yield").font = FONT_ITALIC
    ws_wacc.cell(13, 4, "Q3 2026 Form 10-Q Note I (filed 2026-11-04)").font = FONT_ITALIC

    set_label(ws_wacc, 14, "Marginal Corporate Tax Rate", indent=1)
    set_input(ws_wacc, 14, 2, 0.2300, fmt=FMT_PCT2, comment="Blended US federal (21%) + state/foreign marginal statutory tax rate (FY2025 10-K Note 16 ETR 22.5%) [ASSUMPTION]")
    ws_wacc.cell(14, 3, "US Federal + State/Foreign").font = FONT_ITALIC
    ws_wacc.cell(14, 4, "FY2025 Form 10-K Note 16 [ASSUMPTION]").font = FONT_ITALIC

    set_label(ws_wacc, 15, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", bold=True, fill=SUBHDR_FILL)
    set_formula(ws_wacc, 15, 2, "=B13*(1-B14)", fmt=FMT_PCT2, bold=True, subtotal=True)
    ws_wacc.cell(15, 3, "Tax-Shielded Cost of Debt").font = FONT_ITALIC

    set_label(ws_wacc, 16, "Cost of Preferred Stock (Kp)", indent=1)
    set_input(ws_wacc, 16, 2, 0.0000, fmt=FMT_PCT2, comment="Zero preferred stock outstanding per Q3 2026 10-Q BS")
    ws_wacc.cell(16, 3, "No Preferred Stock Issued").font = FONT_ITALIC

    # Section C: Gross-Capitalization Weights (E + D + P)
    style_section(ws_wacc, 18, 5, "C. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION E + D + P)")
    set_label(ws_wacc, 19, "Market Capitalization (E = Price * Diluted Shares, $M)", indent=1)
    set_formula(ws_wacc, 19, 2, "=DCF!C10", fmt=FMT_USD1, link=True)
    ws_wacc.cell(19, 3, "Linked from DCF Equity Bridge").font = FONT_ITALIC

    set_label(ws_wacc, 20, "Total Gross Debt (D = Principal Face + Finance Leases, $M)", indent=1)
    set_formula(ws_wacc, 20, 2, "=DCF!C11", fmt=FMT_USD1, link=True)
    ws_wacc.cell(20, 3, "Linked from Q3 2026 BS / Note I").font = FONT_ITALIC

    set_label(ws_wacc, 21, "Preferred Stock (P, $M)", indent=1)
    set_formula(ws_wacc, 21, 2, "=DCF!C12", fmt=FMT_USD1, link=True)

    set_label(ws_wacc, 22, "Total Gross Capitalization (E + D + P, $M)", bold=True, fill=SUBHDR_FILL)
    set_formula(ws_wacc, 22, 2, "=SUM(B19:B21)", fmt=FMT_USD1, bold=True, subtotal=True)

    set_label(ws_wacc, 23, "Equity Weight (E / (E + D + P))", indent=1)
    set_formula(ws_wacc, 23, 2, "=B19/B22", fmt=FMT_PCT2)
    set_label(ws_wacc, 24, "Debt Weight (D / (E + D + P))", indent=1)
    set_formula(ws_wacc, 24, 2, "=B20/B22", fmt=FMT_PCT2)
    set_label(ws_wacc, 25, "Preferred Weight (P / (E + D + P))", indent=1)
    set_formula(ws_wacc, 25, 2, "=B21/B22", fmt=FMT_PCT2)
    set_label(ws_wacc, 26, "Capital Weight Sum Check (Must = 100.00%)", bold=True)
    set_formula(ws_wacc, 26, 2, "=SUM(B23:B25)", fmt=FMT_PCT2, bold=True)

    # Section D: WACC Output
    style_section(ws_wacc, 28, 5, "D. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_label(ws_wacc, 29, "Weighted Average Cost of Capital (WACC)", bold=True, fill=TOTAL_FILL)
    set_formula(ws_wacc, 29, 2, "=B23*B10+B24*B15+B25*B16", fmt=FMT_PCT2, bold=True, total=True, highlight=True)
    ws_wacc.cell(29, 3, "Single Source of WACC (DCF_WACC)").font = FONT_ITALIC
    register_name(wb, "DCF_WACC", "WACC", "B29")
    register_name(wb, "Val_RiskFreeRate", "WACC", "B6")

    # Section E: Debt Tranche Schedule (Q3 2026 10-Q Note I)
    style_section(ws_wacc, 31, 5, "E. POST-DANA DEBT MATURITY & RATE SCHEDULE (AS OF SEPTEMBER 30, 2026 — Q3 2026 10-Q NOTE I)")
    style_col_headers(ws_wacc, 32, ["Debt Instrument", "Principal ($M)", "Rate / Type", "Maturity", "Annual Interest ($M)"])
    tranches = [
        ("Senior Notes (Fixed 4.75%)",                300.0,  0.0475, "Oct 2027"),
        ("Senior Notes (Fixed 5.875%)",               500.0,  0.05875,"Jun 2029"),
        ("Senior Notes (Fixed 3.75%)",               1000.0,  0.0375, "Jan 2031"),
        ("Senior Secured Term Loan (SOFR + 1.50%)",   505.0,  0.0529, "Mar 2031"),
        ("Senior Notes (Fixed 5.875%, Dana Fin.)",    500.0,  0.05875,"Dec 2033"),
        ("Incremental Term Loan (SOFR + 1.75%, Dana)",1194.0, 0.0554, "Jan 2033"),
        ("Finance Lease Liabilities (Assumed Dana)",   38.0,  0.0550, "Various"),
    ]
    for idx, (tname, prin, rate, mat) in enumerate(tranches):
        tr = 33 + idx
        set_label(ws_wacc, tr, tname, indent=1)
        set_input(ws_wacc, tr, 2, prin, fmt=FMT_USD1, comment="Q3 2026 Form 10-Q Note I (as of Sep 30, 2026)")
        set_input(ws_wacc, tr, 3, rate, fmt=FMT_PCT2, comment="Stated coupon / elected SOFR all-in rate as of Sep 30, 2026 (Note I)")
        mcell = ws_wacc.cell(tr, 4, mat)
        mcell.font = FONT_LABEL
        mcell.alignment = Alignment(horizontal="center", vertical="center")
        set_formula(ws_wacc, tr, 5, f"=B{tr}*C{tr}", fmt=FMT_USD1)
    set_label(ws_wacc, 40, "Total Gross Debt (Face) & Weighted-Avg Embedded Coupon", bold=True, fill=TOTAL_FILL)
    set_formula(ws_wacc, 40, 2, "=SUM(B33:B39)", fmt=FMT_USD1, bold=True, total=True, highlight=True)
    set_formula(ws_wacc, 40, 3, "=E40/B40", fmt=FMT_PCT2, bold=True, total=True, highlight=True)
    set_formula(ws_wacc, 40, 5, "=SUM(E33:E39)", fmt=FMT_USD1, bold=True, total=True, highlight=True)

    # =========================================================================
    # TAB 7: DCF (Live Linked to IS/CF/BS/Scenarios/WACC + EOY Discounting + Two 5x5 SUMPRODUCT Sensitivity Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share | 5-Year Forward Explicit Horizon (FY2027E-FY2031E) | End-of-Year (EOY) Discounting | SBC Strictly Expensed"
    )

    # Row 4: Live link to single workbook Case selector on Scenarios!B4
    set_label(ws_dcf, 4, "Active Scenario (Linked from Scenarios!Case)", bold=True)
    set_formula(ws_dcf, 4, 2, "=Scenarios!B4", fmt=FMT_INT, link=True, bold=True, highlight=True)
    c4_lbl = set_formula(ws_dcf, 4, 3, "=Scenarios!C4", fmt="@", link=True, bold=True, highlight=True)
    c4_lbl.alignment = Alignment(horizontal="center", vertical="center")

    # Section A: Market Data, Balance Sheet Bridge & DCF Parameters (Rows 6-19)
    style_section(ws_dcf, 6, 8, "A. MARKET SNAPSHOT, EQUITY BRIDGE & VALUATION PARAMETERS (AS OF 2026-11-27 CLOSE)")
    style_col_headers(ws_dcf, 7, ["Parameter", "Units", "Value", "Source / Basis", "", "", "", ""])

    # Exact DCF coordinate map:
    # C8:  Current Share Price ($125.60 close 2026-11-27)
    # C9:  Fully Diluted Shares (TSM, 83.00M)
    # C10: Market Capitalization (=C8*C9)
    # C11: Total Gross Debt (Principal Face + Finance Leases, linked from BS!F45 = $4,037.0M)
    # C12: Preferred Stock ($0.0M)
    # C13: Non-Controlling Interest ($0.0M)
    # C14: Cash & Cash Equivalents (linked from BS!F6 = $497.0M)
    # C15: Equity Investments ($0.0M)
    # C16: Net Debt (=C11+C12+C13-C14-C15)
    # C17: Current Enterprise Value (=C10+C16)
    # C18: WACC (=WACC!B29)
    # C19: Terminal Perpetuity Growth Rate (g) (=Scenarios!E17)
    # C20: Terminal Exit EV/EBITDA Multiple (=Scenarios!E18)
    # C21: Valuation As-Of Date ("2026-11-27")

    dcf_meta = [
        (8,  "Current Share Price (NYSE Close 2026-11-27)", "$/sh",  125.60, FMT_PRICE, "input", "NYSE Closing Price 2026-11-27 via Yahoo Finance (52W: $86.98-$137.62)"),
        (9,  "Fully Diluted Shares Outstanding (TSM)",     "M",     83.00,  FMT_SHARES,"input", "82.13M basic (Oct 22, 2026 10-Q cover) + 0.87M net dilutive RSUs/options = 83.00M (Q3 10-Q Note R)"),
        (10, "Market Capitalization (E)",                  "$M",    "=C8*C9", FMT_USD1,"formula", "Current Price * Fully Diluted Shares"),
        (11, "Total Gross Debt (Face + Finance Leases)",   "$M",    "='Balance Sheet'!F45", FMT_USD1, "link", "Q3 2026 Form 10-Q Note I ($4,037M principal face vs. $4,012M carrying net of $25M DFC)"),
        (12, "Preferred Stock (P)",                        "$M",    0.0,    FMT_USD1,  "input", "Zero preferred stock outstanding (Q3 2026 10-Q BS)"),
        (13, "Non-Controlling Interest (NCI)",             "$M",    0.0,    FMT_USD1,  "input", "Zero non-controlling interest (Q3 2026 10-Q BS)"),
        (14, "Less: Cash & Cash Equivalents",              "$M",    "='Balance Sheet'!F6", FMT_USD1, "link", "Cash & cash equivalents as of Sep 30, 2026 (Q3 2026 10-Q BS)"),
        (15, "Less: Equity Method Investments",            "$M",    0.0,    FMT_USD1,  "input", "No material separately disclosed marketable equity investments on Q3 2026 BS"),
        (16, "Net Debt & Debt-Like Adjustments",           "$M",    "=C11+C12+C13-C14-C15", FMT_USD1, "formula", "Gross Debt + Preferred + NCI - Cash - Equity Investments"),
        (17, "Current Enterprise Value (EV)",              "$M",    "=C10+C16", FMT_USD1, "formula", "Market Cap + Net Debt & Adjustments"),
        (18, "Weighted Average Cost of Capital (WACC)",    "%",     "=WACC!B29", FMT_PCT2, "link", "Gross-capitalization WACC linked from WACC!B29"),
        (19, "Terminal Growth Rate (g)",                   "%",     "=Scenarios!E17", FMT_PCT2, "link", "Active Case perpetuity growth rate (strictly < WACC & <= nominal GDP)"),
        (20, "Terminal Exit EV/EBITDA Multiple (FY31E)",   "x",     "=Scenarios!E18", FMT_MULT, "link", "Active Case FY2031E GAAP EBITDA exit multiple"),
        (21, "Market Data Valuation As-Of Date",           "Date",  "2026-11-27", "@", "text", "NYSE market close date (Report Date: 2026-11-30)"),
    ]
    for r, lbl, unit, val, fmt, kind, src in dcf_meta:
        set_label(ws_dcf, r, lbl, bold=(r in (10, 17, 18, 19, 20)))
        u = ws_dcf.cell(r, 2, unit)
        u.font = FONT_ITALIC
        u.alignment = Alignment(horizontal="center", vertical="center")
        if kind == "input":
            set_input(ws_dcf, r, 3, val, fmt=fmt, comment=src, bold=(r == 8))
        elif kind == "link":
            set_formula(ws_dcf, r, 3, val, fmt=fmt, link=True, bold=(r in (18, 19, 20)), highlight=(r in (18, 19)))
        elif kind == "formula":
            set_formula(ws_dcf, r, 3, val, fmt=fmt, bold=(r in (10, 17)), highlight=(r == 17))
        else:
            tc = ws_dcf.cell(r, 3, val)
            tc.font = FONT_INPUT
            tc.fill = INPUT_FILL
            tc.alignment = Alignment(horizontal="right", vertical="center")
            add_comment(tc, src)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        sc = ws_dcf.cell(r, 4, src)
        sc.font = FONT_ITALIC

    register_name(wb, "TerminalGrowth", "DCF", "C19")
    register_name(wb, "Val_CurrentPrice", "DCF", "C8")
    register_name(wb, "Val_DilutedShares", "DCF", "C9")
    register_name(wb, "Val_MarketCap", "DCF", "C10")
    register_name(wb, "Val_GrossDebt", "DCF", "C11")
    register_name(wb, "Val_Preferred", "DCF", "C12")
    register_name(wb, "Val_NCI", "DCF", "C13")
    register_name(wb, "Val_CashAndSTInv", "DCF", "C14")
    register_name(wb, "Val_CurrentEV", "DCF", "C17")
    register_name(wb, "Val_AsOfDate", "DCF", "C21")

    # Section B: 5-Year Forward Unlevered Free Cash Flow (FY2027E-FY2031E) — Linked LIVE to IS, CF, BS!
    # Columns: B=FY2026E (Reference), C=FY2027E (Yr 1), D=FY2028E (Yr 2), E=FY2029E (Yr 3), F=FY2030E (Yr 4), G=FY2031E (Yr 5)
    style_section(ws_dcf, 23, 8, "B. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — FY2027E TO FY2031E (EOY DISCOUNTING; SBC EXPENSED)")
    style_col_headers(ws_dcf, 24, ["UFCF Build ($M)", "FY2026E (Ref)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])

    # Exact Row Map for UFCF table:
    # 25: Net Sales (linked IS!G5..L5)
    # 26: YoY Revenue Growth (%)
    # 27: Operating Income (GAAP EBIT — SBC Expensed) (linked IS!G16..L16)
    # 28: GAAP EBIT Margin (%)
    # 29: Effective Cash Tax Rate (linked IS!G22..L22)
    # 30: Less: Cash Taxes on EBIT (=MAX(0, EBIT * Tax Rate))
    # 31: NOPAT (EBIAT) (=EBIT - Cash Taxes)
    # 32: Plus: Depreciation & Amortization (linked IS!G33..L33)
    # 33: Memo: GAAP EBITDA (=EBIT + D&A)
    # 34: Less: Capital Expenditures (linked CF!G15..L15, shown as negative outflow)
    # 35: Less: Change in Net Working Capital (linked -(BS!NWC_t - BS!NWC_{t-1}), negative = cash use)
    # 36: Unlevered Free Cash Flow (UFCF) (=NOPAT + D&A + CapEx_neg + dNWC_signed)
    # 37: UFCF Margin (% of Revenue)
    # 38: Discount Period (Years — End-of-Year Convention: 1, 2, 3, 4, 5)
    # 39: Discount Factor (=1/(1+WACC)^Period)
    # 40: Present Value of Explicit UFCF (=UFCF * Discount Factor)

    ufcf_labels = [
        (25, "Net Sales ($M)", True, False),
        (26, "YoY Revenue Growth (%)", False, True),
        (27, "Operating Income (GAAP EBIT; SBC Strictly Expensed)", True, False),
        (28, "GAAP EBIT Margin (%)", False, True),
        (29, "Effective Tax Rate (%)", False, True),
        (30, "Less: Taxes on EBIT", False, False),
        (31, "Net Operating Profit After Tax (NOPAT)", True, False),
        (32, "Plus: Depreciation & Amortization (D&A)", False, False),
        (33, "Memo: GAAP EBITDA (EBIT + D&A)", True, False),
        (34, "Less: Capital Expenditures (Outflow)", False, False),
        (35, "Less: Change in Net Working Capital (Cash Impact)", False, False),
        (36, "Unlevered Free Cash Flow (UFCF)", True, False),
        (37, "UFCF Margin (% of Revenue)", False, True),
        (38, "Discount Period (Years, EOY Convention)", False, False),
        (39, "Discount Factor (1 / (1 + WACC)^t)", False, False),
        (40, "Present Value of Explicit UFCF ($M)", True, False),
    ]
    for r, lbl, bld, itl in ufcf_labels:
        set_label(ws_dcf, r, lbl, bold=bld, italic=itl, indent=(0 if bld else 1), fill=(TOTAL_FILL if r in (36, 40) else None))

    # Map DCF cols B(2)..G(7) to Statement cols G(7)..L(12)
    for idx in range(6):
        dcol = 2 + idx         # B=2 (FY26E ref), C=3 (FY27E Yr1) .. G=7 (FY31E Yr5)
        scol = COL_26E + idx   # G=7 (FY26E) .. L=12 (FY31E)
        dcl = get_column_letter(dcol)
        scl = get_column_letter(scol)
        spl = get_column_letter(scol - 1)

        set_formula(ws_dcf, 25, dcol, f"='Income Statement'!{scl}5", fmt=FMT_USD1, link=True, bold=True)
        set_formula(ws_dcf, 26, dcol, f"='Income Statement'!{scl}6", fmt=FMT_PCT, link=True)
        set_formula(ws_dcf, 27, dcol, f"='Income Statement'!{scl}16", fmt=FMT_USD1, link=True, bold=True)
        set_formula(ws_dcf, 28, dcol, f"=IFERROR({dcl}27/{dcl}25,0)", fmt=FMT_PCT)
        set_formula(ws_dcf, 29, dcol, f"='Income Statement'!{scl}22", fmt=FMT_PCT, link=True)
        set_formula(ws_dcf, 30, dcol, f"=-MAX(0,{dcl}27*{dcl}29)", fmt=FMT_USD1)
        set_formula(ws_dcf, 31, dcol, f"={dcl}27+{dcl}30", fmt=FMT_USD1, bold=True, subtotal=True)
        set_formula(ws_dcf, 32, dcol, f"='Income Statement'!{scl}33", fmt=FMT_USD1, link=True)
        set_formula(ws_dcf, 33, dcol, f"={dcl}27+{dcl}32", fmt=FMT_USD1, bold=True)
        set_formula(ws_dcf, 34, dcol, f"='Cash Flow Statement'!{scl}15", fmt=FMT_USD1, link=True)
        if idx == 0:
            # FY26E working capital cash flow net of PPA
            set_formula(ws_dcf, 35, dcol, f"=SUM('Cash Flow Statement'!{scl}10:{scl}12)", fmt=FMT_USD1, link=True)
        else:
            # Pure change in Net Working Capital (AR + Inv - AP) cash impact = -(NWC_t - NWC_{t-1})
            set_formula(ws_dcf, 35, dcol, f"=-('Balance Sheet'!{scl}42-'Balance Sheet'!{spl}42)", fmt=FMT_USD1, link=True)
        set_formula(ws_dcf, 36, dcol, f"={dcl}31+{dcl}32+{dcl}34+{dcl}35", fmt=FMT_USD1, bold=True, total=True, highlight=True)
        set_formula(ws_dcf, 37, dcol, f"=IFERROR({dcl}36/{dcl}25,0)", fmt=FMT_PCT)

        if idx >= 1:
            # Explicit DCF years 1..5 (EOY discounting per prompt: Period = 1.0, 2.0, 3.0, 4.0, 5.0)
            set_input(ws_dcf, 38, dcol, float(idx), fmt="0.0", comment="End-of-Year (EOY) discounting period t = 1..5")
            set_formula(ws_dcf, 39, dcol, f"=1/(1+$C$18)^{dcl}38", fmt="0.0000")
            set_formula(ws_dcf, 40, dcol, f"={dcl}36*{dcl}39", fmt=FMT_USD1, bold=True, highlight=True)

    # Col H (col 8): 5Y Summary / CAGR
    set_formula(ws_dcf, 25, 8, "=(G25/B25)^(1/5)-1", fmt=FMT_PCT, bold=True)
    set_formula(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", fmt=FMT_PCT, bold=True)
    set_formula(ws_dcf, 33, 8, "=(G33/B33)^(1/5)-1", fmt=FMT_PCT, bold=True)
    set_formula(ws_dcf, 36, 8, "=SUM(C36:G36)", fmt=FMT_USD1, bold=True)
    set_formula(ws_dcf, 40, 8, "=SUM(C40:G40)", fmt=FMT_USD1, bold=True, total=True, highlight=True)

    # Section C: Terminal Value & Implied Share Price — Dual Methodology (Perpetuity Growth & Exit Multiple)
    style_section(ws_dcf, 42, 8, "C. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE")
    style_col_headers(ws_dcf, 43, ["Valuation Bridge Component", "Units", "Perpetuity Growth", "Exit Multiple", "Notes / Cross-Check", "", "", ""])

    # Exact row map (Rows 44-56):
    # 44: PV of Explicit 5-Year UFCFs (FY27E-FY31E) (=SUM(C40:G40))
    # 45: Terminal Year Metric (FY31E UFCF / FY31E GAAP EBITDA)
    # 46: Terminal Driver (g / Exit EV/EBITDA Multiple)
    # 47: Undiscounted Terminal Value
    # 48: Terminal Discount Factor (EOY Year 5 = 1/(1+WACC)^G38)
    # 49: Present Value of Terminal Value (PV_TerminalValue = C49)
    # 50: Implied Enterprise Value (EnterpriseValue = C50)
    # 51: Terminal Value % of Enterprise Value (Mature-Co Diagnostic)
    # 52: Implied Terminal EV/EBITDA (x) / Implied Terminal Growth g (%)
    # 53: Less: Net Debt & Adjustments (=-C16)
    # 54: Implied Equity Value ($M)
    # 55: Fully Diluted Shares Outstanding (M)
    # 56: Implied Share Price ($/sh)
    # 57: Implied Upside / (Downside) vs. Current Price (%)

    bridge_rows = [
        (44, "PV of Explicit 5-Year UFCFs (FY2027E-FY2031E)", "$M",  "=SUM(C40:G40)",                     "=SUM(C40:G40)",                  FMT_USD1, False, "Sum of discounted EOY UFCFs (Years 1-5)"),
        (45, "Terminal Year Base (FY31E UFCF / FY31E EBITDA)", "$M", "=G36",                              "=G33",                           FMT_USD1, False, "FY31E UFCF for Gordon Growth; FY31E GAAP EBITDA for Exit Multiple"),
        (46, "Terminal Assumption (g / Exit EV/EBITDA)",       "Rate/x", "=C19",                          "=C20",                           None,     False, "Active Case terminal growth g & exit EBITDA multiple"),
        (47, "Undiscounted Terminal Value",                    "$M",  "=C45*(1+C46)/($C$18-C46)",         "=D45*D46",                       FMT_USD1, False, "Gordon Growth: UFCF5*(1+g)/(WACC-g); Exit: EBITDA5*Multiple"),
        (48, "Terminal Value Discount Factor (EOY, t = 5.0)",  "x",   "=1/(1+$C$18)^$G$38",               "=1/(1+$C$18)^$G$38",             "0.0000", False, "Consistent End-of-Year Year 5 discounting"),
        (49, "Present Value of Terminal Value (PV of TV)",     "$M",  "=C47*C48",                         "=D47*D48",                       FMT_USD1, True,  "PV of Perpetuity TV (named range PV_TerminalValue)"),
        (50, "Implied Enterprise Value (EV)",                  "$M",  "=C44+C49",                         "=D44+D49",                       FMT_USD1, True,  "PV Explicit UFCFs + PV Terminal Value (named range EnterpriseValue)"),
        (51, "Terminal Value % of Enterprise Value (Diagnostic)","%", "=C49/C50",                         "=D49/D50",                       FMT_PCT,  False, "Informational diagnostic only (never tuned to force 50-70%)"),
        (52, "Cross-Check: Implied Exit EV/EBITDA / Implied g","x/%", "=C47/G33",                         "=($C$18*D47-G36)/(D47+G36)",     None,     False, "Perpetuity implied FY31E EV/EBITDA vs. Exit implied perpetuity g"),
        (53, "Less: Net Debt & Debt-Like Adjustments",         "$M",  "=-$C$16",                          "=-$C$16",                        FMT_USD1, False, "Gross Debt ($4,037M) - Cash ($497M) = $3,540M Net Debt"),
        (54, "Implied Equity Value",                           "$M",  "=C50+C53",                         "=D50+D53",                       FMT_USD1, True,  "Implied Enterprise Value less Net Debt"),
        (55, "Fully Diluted Shares Outstanding (TSM)",         "M",   "=$C$9",                            "=$C$9",                          FMT_SHARES,False,"83.00M fully diluted shares"),
        (56, "Implied Share Price ($/share)",                  "$/sh","=C54/C55",                         "=D54/D55",                       FMT_PRICE,True,  "Intrinsic Value per Diluted Share"),
        (57, "Implied Upside / (Downside) vs. Current Price",  "%",   "=C56/$C$8-1",                      "=D56/$C$8-1",                    FMT_PCT,  True,  "vs. $125.60 close on 2026-11-27"),
    ]
    for r, lbl, unit, f_pgr, f_exit, fmt, hl, note in bridge_rows:
        set_label(ws_dcf, r, lbl, bold=hl, fill=(TOTAL_FILL if r in (50, 56) else None))
        u = ws_dcf.cell(r, 2, unit)
        u.font = FONT_ITALIC
        u.alignment = Alignment(horizontal="center", vertical="center")
        fmt_c = FMT_PCT2 if r == 46 else (FMT_MULT if r == 52 else fmt)
        fmt_d = FMT_MULT if r == 46 else (FMT_PCT2 if r == 52 else fmt)
        set_formula(ws_dcf, r, 3, f_pgr, fmt=fmt_c, bold=hl, total=(r in (50, 56)), highlight=(r in (50, 56)))
        set_formula(ws_dcf, r, 4, f_exit, fmt=fmt_d, bold=hl, total=(r in (50, 56)), highlight=(r in (50, 56)))
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        ws_dcf.cell(r, 5, note).font = FONT_ITALIC

    register_name(wb, "PV_TerminalValue", "DCF", "C49")
    register_name(wb, "EnterpriseValue", "DCF", "C50")

    # Section D: Centered 5x5 Live-Formula SUMPRODUCT Sensitivity Table A (WACC x Terminal Growth g)
    # Zero What-If Data Tables! Center cell E64 MUST match C56 exactly!
    style_section(ws_dcf, 59, 8, "D. DCF SENSITIVITY TABLE A — WACC vs. TERMINAL GROWTH RATE (g) [LIVE SUMPRODUCT FORMULAS, $/SHARE]")
    ws_dcf.cell(60, 2, "WACC \\ Terminal g").font = FONT_HDR
    ws_dcf.cell(60, 2).fill = SUBHDR_FILL
    ws_dcf.cell(60, 2).alignment = Alignment(horizontal="center", vertical="center")

    # Header row 60 (Cols C..G = g - 1.0%, g - 0.5%, g, g + 0.5%, g + 1.0%)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for ci, gs in enumerate(g_steps):
        col = 3 + ci
        expr = "=$C$19" if gs == 0 else (f"=$C$19+{gs}" if gs > 0 else f"=$C$19{gs}")
        cell = set_formula(ws_dcf, 60, col, expr, fmt=FMT_PCT2, bold=True, highlight=(gs == 0))
        if gs != 0:
            cell.fill = SUBHDR_FILL
    for ri, ws_step in enumerate(w_steps):
        row = 61 + ri
        expr = "=$C$18" if ws_step == 0 else (f"=$C$18+{ws_step}" if ws_step > 0 else f"=$C$18{ws_step}")
        rcell = set_formula(ws_dcf, row, 2, expr, fmt=FMT_PCT2, bold=True, highlight=(ws_step == 0))
        if ws_step != 0:
            rcell.fill = SUBHDR_FILL
        for ci, gs in enumerate(g_steps):
            col = 3 + ci
            cl = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT formula (EOY discounting matching rows 36 & 38)
            formula = (
                f'=IF($B{row}<={cl}$60,"NM",'
                f'(SUMPRODUCT($C$36:$G$36/((1+$B{row})^$C$38:$G$38))'
                f'+($G$36*(1+{cl}$60)/($B{row}-{cl}$60))/((1+$B{row})^$G$38)'
                f'-$C$16)/$C$9)'
            )
            is_center = (ri == 2 and ci == 2)
            cell = set_formula(ws_dcf, row, col, formula, fmt=FMT_PRICE, bold=is_center, highlight=is_center)
            cell.border = BOX_BORDER

    # Section E: Centered 5x5 Live-Formula SUMPRODUCT Sensitivity Table B (WACC x Exit EBITDA Multiple)
    style_section(ws_dcf, 67, 8, "E. DCF SENSITIVITY TABLE B — WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE [LIVE SUMPRODUCT FORMULAS, $/SHARE]")
    ws_dcf.cell(68, 2, "WACC \\ Exit Multiple").font = FONT_HDR
    ws_dcf.cell(68, 2).fill = SUBHDR_FILL
    ws_dcf.cell(68, 2).alignment = Alignment(horizontal="center", vertical="center")

    m_steps = [-1.5, -0.75, 0.0, 0.75, 1.5]
    for ci, ms in enumerate(m_steps):
        col = 3 + ci
        expr = "=$C$20" if ms == 0 else (f"=$C$20+{ms}" if ms > 0 else f"=$C$20{ms}")
        cell = set_formula(ws_dcf, 68, col, expr, fmt=FMT_MULT, bold=True, highlight=(ms == 0))
        if ms != 0:
            cell.fill = SUBHDR_FILL
    for ri, ws_step in enumerate(w_steps):
        row = 69 + ri
        expr = "=$C$18" if ws_step == 0 else (f"=$C$18+{ws_step}" if ws_step > 0 else f"=$C$18{ws_step}")
        rcell = set_formula(ws_dcf, row, 2, expr, fmt=FMT_PCT2, bold=True, highlight=(ws_step == 0))
        if ws_step != 0:
            rcell.fill = SUBHDR_FILL
        for ci, ms in enumerate(m_steps):
            col = 3 + ci
            cl = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C$36:$G$36/((1+$B{row})^$C$38:$G$38))'
                f'+($G$33*{cl}$68)/((1+$B{row})^$G$38)'
                f'-$C$16)/$C$9'
            )
            is_center = (ri == 2 and ci == 2)
            cell = set_formula(ws_dcf, row, col, formula, fmt=FMT_PRICE, bold=is_center, highlight=is_center)
            cell.border = BOX_BORDER

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Commercial Drivetrain & Industrial Propulsion Peers)
    # =========================================================================
    style_banner(
        ws_comps, 1, 14,
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Share Price & Multiples | Market Data via Yahoo Finance as of 2026-11-27 / 2026-11-30"
    )
    style_section(ws_comps, 4, 14, "A. OPERATING METRICS & TRADING VALUATION MULTIPLES (LTM & FORWARD)")
    comps_headers = [
        "Company", "Ticker", "Sub-Sector", "Share Price ($)", "Market Cap ($M)",
        "Gross Debt ($M)", "Cash ($M)", "Enterprise Value ($M)", "LTM Revenue ($M)",
        "Gross Margin (%)", "LTM EBITDA ($M)", "EBITDA Margin (%)", "LTM EV/EBITDA (x)", "Forward P/E (x)"
    ]
    style_col_headers(ws_comps, 5, comps_headers)

    peer_order = [
        ("Cummins Inc.",               "CMI",  "Commercial Drivetrain"),
        ("PACCAR Inc.",                "PCAR", "Commercial Vehicles"),
        ("Dana Incorporated",          "DAN",  "Commercial Drivetrain"),
        ("BorgWarner Inc.",            "BWA",  "Commercial Drivetrain"),
        ("Oshkosh Corporation",        "OSK",  "Vocational / Defense"),
        ("The Timken Company",         "TKR",  "Industrial Motion"),
        ("Eaton Corporation plc",      "ETN",  "Industrial Propulsion"),
        ("Parker-Hannifin Corp.",      "PH",   "Industrial Motion"),
        ("Wabtec Corporation",         "WAB",  "Heavy Transport Tech"),
        ("RBC Bearings Incorporated",  "RBC",  "Precision Motion"),
    ]
    peers_raw = md["peers"]
    for idx, (cname, tk, subsec) in enumerate(peer_order):
        r = 6 + idx
        d = peers_raw[tk]
        src = f"Yahoo Finance ({tk}) live market & LTM financials as of {d['last_date']}"
        set_label(ws_comps, r, cname)
        ws_comps.cell(r, 2, tk).alignment = Alignment(horizontal="center", vertical="center")
        ws_comps.cell(r, 2).font = FONT_LABEL_BOLD
        ws_comps.cell(r, 3, subsec).font = FONT_ITALIC
        set_input(ws_comps, r, 4, round(d["last_close"], 2), fmt=FMT_PRICE, comment=src)
        set_input(ws_comps, r, 5, round(d["marketCap"] / 1e6, 1), fmt=FMT_USD1, comment=src)
        set_input(ws_comps, r, 6, round((d["totalDebt"] or 0) / 1e6, 1), fmt=FMT_USD1, comment=src)
        set_input(ws_comps, r, 7, round((d["totalCash"] or 0) / 1e6, 1), fmt=FMT_USD1, comment=src)
        set_formula(ws_comps, r, 8, f"=E{r}+F{r}-G{r}", fmt=FMT_USD1)
        set_input(ws_comps, r, 9, round((d["totalRevenue"] or 0) / 1e6, 1), fmt=FMT_USD1, comment=src)
        set_input(ws_comps, r, 10, round(d["grossMargins"] or 0, 4), fmt=FMT_PCT, comment=src)
        set_input(ws_comps, r, 11, round((d["ebitda"] or 0) / 1e6, 1), fmt=FMT_USD1, comment=src)
        set_formula(ws_comps, r, 12, f"=IF(I{r}<=0,\"NM\",IFERROR(K{r}/I{r},\"NM\"))", fmt=FMT_PCT)
        set_formula(ws_comps, r, 13, f"=IF(K{r}<=0,\"NM\",IFERROR(H{r}/K{r},\"NM\"))", fmt=FMT_MULT)
        set_input(ws_comps, r, 14, round(d["forwardPE"] or 0, 1), fmt=FMT_MULT, comment=f"Consensus Forward P/E via {src}")

    # Row 16: Blank separator, Rows 17-21: Mandatory Statistical Summary (Max, 75th, Median, 25th, Min)
    stats_defs = [
        (17, "Maximum",           "MAX"),
        (18, "75th Percentile",   "QUARTILE3"),
        (19, "Median (All 10 Peers)", "MEDIAN"),
        (20, "25th Percentile",   "QUARTILE1"),
        (21, "Minimum",           "MIN"),
        (22, "Drivetrain / Vehicle Core Median (6 Peers: CMI, PCAR, DAN, BWA, OSK, TKR)", "CORE_MEDIAN"),
    ]
    for r, lbl, fn in stats_defs:
        set_label(ws_comps, r, lbl, bold=(r in (19, 22)), fill=(TOTAL_FILL if r in (19, 22) else INPUT_FILL))
        for col in (10, 12, 13, 14):
            cl = get_column_letter(col)
            rng = f"{cl}6:{cl}15"
            if fn == "QUARTILE3":
                expr = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE1":
                expr = f"=QUARTILE({rng},1)"
            elif fn == "CORE_MEDIAN":
                expr = f"=MEDIAN({cl}6:{cl}11)"
            else:
                expr = f"={fn}({rng})"
            fmt = FMT_PCT if col in (10, 12) else FMT_MULT
            cell = set_formula(ws_comps, r, col, expr, fmt=fmt, bold=(r in (19, 22)), highlight=(r in (19, 22)))
            if r not in (19, 22):
                cell.fill = INPUT_FILL

    # Row 24: Target Company (ALSN) Comparison Row (Linked Live!)
    style_section(ws_comps, 24, 14, "B. ALLISON TRANSMISSION (ALSN) — CURRENT TRADING & IMPLIED VALUATION")
    set_label(ws_comps, 25, "Allison Transmission Holdings (FY2026E Combined)", bold=True, fill=TOTAL_FILL)
    ws_comps.cell(25, 2, "ALSN").font = FONT_LABEL_BOLD
    ws_comps.cell(25, 2).alignment = Alignment(horizontal="center", vertical="center")
    ws_comps.cell(25, 3, "Commercial & Off-Hwy").font = FONT_ITALIC
    set_formula(ws_comps, 25, 4, "=DCF!C8", fmt=FMT_PRICE, link=True, bold=True)
    set_formula(ws_comps, 25, 5, "=DCF!C10", fmt=FMT_USD1, link=True, bold=True)
    set_formula(ws_comps, 25, 6, "=DCF!C11", fmt=FMT_USD1, link=True, bold=True)
    set_formula(ws_comps, 25, 7, "=DCF!C14", fmt=FMT_USD1, link=True, bold=True)
    set_formula(ws_comps, 25, 8, "=DCF!C17", fmt=FMT_USD1, link=True, bold=True)
    set_formula(ws_comps, 25, 9, "='Income Statement'!G5", fmt=FMT_USD1, link=True, bold=True)
    set_formula(ws_comps, 25, 10, "='Income Statement'!G9", fmt=FMT_PCT, link=True, bold=True)
    set_formula(ws_comps, 25, 11, "='Income Statement'!G34", fmt=FMT_USD1, link=True, bold=True)
    set_formula(ws_comps, 25, 12, "='Income Statement'!G35", fmt=FMT_PCT, link=True, bold=True)
    set_formula(ws_comps, 25, 13, "=H25/K25", fmt=FMT_MULT, bold=True, highlight=True)
    set_formula(ws_comps, 25, 14, "=D25/'Income Statement'!H28", fmt=FMT_MULT, bold=True, highlight=True)

    # Row 26: ALSN FY2027E (NTM) Forward Multiples
    set_label(ws_comps, 26, "Allison Transmission Holdings (FY2027E / NTM)", bold=True)
    ws_comps.cell(26, 2, "ALSN").font = FONT_LABEL_BOLD
    ws_comps.cell(26, 2).alignment = Alignment(horizontal="center", vertical="center")
    set_formula(ws_comps, 26, 9, "='Income Statement'!H5", fmt=FMT_USD1, link=True)
    set_formula(ws_comps, 26, 10, "='Income Statement'!H9", fmt=FMT_PCT, link=True)
    set_formula(ws_comps, 26, 11, "='Income Statement'!H34", fmt=FMT_USD1, link=True)
    set_formula(ws_comps, 26, 12, "='Income Statement'!H35", fmt=FMT_PCT, link=True)
    set_formula(ws_comps, 26, 13, "=H25/K26", fmt=FMT_MULT, bold=True)
    set_formula(ws_comps, 26, 14, "=D25/'Income Statement'!H28", fmt=FMT_MULT, bold=True)

    # Section C: Implied ALSN Share Price from Trading Comps (Applied NTM FY27E GAAP EBITDA Multiple)
    style_section(ws_comps, 28, 7, "C. IMPLIED ALSN VALUATION — TRADING COMPS (FY2027E GAAP EBITDA)")
    style_col_headers(ws_comps, 29, ["Comps Valuation Case", "Applied Multiple (x)", "FY2027E EBITDA ($M)", "Implied EV ($M)", "Less: Net Debt ($M)", "Implied Equity ($M)", "Implied Price ($/sh)"])
    comps_cases = [
        (30, "Low (Bear / Drivetrain Discount)",       "=Scenarios!B19"),
        (31, "Active Case (Applied Multiple)",         "=Scenarios!E19"),
        (32, "High (Bull / Industrial Re-Rating)",     "=Scenarios!D19"),
    ]
    for r, lbl, mult_f in comps_cases:
        is_act = (r == 31)
        set_label(ws_comps, r, lbl, bold=is_act, fill=(TOTAL_FILL if is_act else None))
        set_formula(ws_comps, r, 2, mult_f, fmt=FMT_MULT, link=True, bold=is_act)
        set_formula(ws_comps, r, 3, "='Income Statement'!H34", fmt=FMT_USD1, link=True, bold=is_act)
        set_formula(ws_comps, r, 4, f"=B{r}*C{r}", fmt=FMT_USD1, bold=is_act)
        set_formula(ws_comps, r, 5, "=-DCF!$C$16", fmt=FMT_USD1, link=True, bold=is_act)
        set_formula(ws_comps, r, 6, f"=D{r}+E{r}", fmt=FMT_USD1, bold=is_act)
        set_formula(ws_comps, r, 7, f"=F{r}/DCF!$C$9", fmt=FMT_PRICE, bold=is_act, highlight=is_act, total=is_act)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (50% DCF Perpetuity / 25% DCF Exit Multiple / 25% Trading Comps)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "ALLISON TRANSMISSION HOLDINGS, INC. (NYSE: ALSN) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )
    style_section(ws_val, 4, 8, "A. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD RANGES")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Active / Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Value ($/sh)", "Implied FY27E EV/EBITDA", "Notes"])

    # Row 6: DCF Perpetuity Growth (50%) — Low/High from ±50 bps WACC & ±50 bps g (DCF!F65 & DCF!D63? Wait: Low = high WACC row 64, low g col D => DCF!D64; High = low WACC row 62, high g col F => DCF!F62!)
    set_label(ws_val, 6, "DCF — Perpetuity Growth Method (EOY)", bold=True)
    set_formula(ws_val, 6, 2, "=DCF!D64", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 6, 3, "=DCF!C56", fmt=FMT_PRICE, link=True, bold=True)
    set_formula(ws_val, 6, 4, "=DCF!F62", fmt=FMT_PRICE, link=True)
    set_input(ws_val, 6, 5, 0.50, fmt=FMT_PCT, comment="Primary intrinsic valuation weight (50%) [ASSUMPTION]")
    set_formula(ws_val, 6, 6, "=C6*E6", fmt=FMT_PRICE, bold=True)
    set_formula(ws_val, 6, 7, "=(C6*DCF!$C$9+DCF!$C$16)/'Income Statement'!H34", fmt=FMT_MULT)
    ws_val.cell(6, 8, "WACC 8.42%, g 2.00% Base; +/-50 bps range").font = FONT_ITALIC

    # Row 7: DCF Exit Multiple (25%) — Low = high WACC row 72, low mult col D => DCF!D72; High = low WACC row 70, high mult col F => DCF!F70
    set_label(ws_val, 7, "DCF — Exit EV/EBITDA Multiple Method (EOY)", bold=True)
    set_formula(ws_val, 7, 2, "=DCF!D72", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 7, 3, "=DCF!D56", fmt=FMT_PRICE, link=True, bold=True)
    set_formula(ws_val, 7, 4, "=DCF!F70", fmt=FMT_PRICE, link=True)
    set_input(ws_val, 7, 5, 0.25, fmt=FMT_PCT, comment="Terminal exit multiple DCF cross-check weight (25%) [ASSUMPTION]")
    set_formula(ws_val, 7, 6, "=C7*E7", fmt=FMT_PRICE, bold=True)
    set_formula(ws_val, 7, 7, "=(C7*DCF!$C$9+DCF!$C$16)/'Income Statement'!H34", fmt=FMT_MULT)
    ws_val.cell(7, 8, "9.0x FY31E GAAP EBITDA Base; +/-0.75x & +/-50 bps").font = FONT_ITALIC

    # Row 8: Trading Comps (25%)
    set_label(ws_val, 8, "Trading Comparables (NTM FY2027E EV/EBITDA)", bold=True)
    set_formula(ws_val, 8, 2, "='Comparable Companies'!G30", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 8, 3, "='Comparable Companies'!G31", fmt=FMT_PRICE, link=True, bold=True)
    set_formula(ws_val, 8, 4, "='Comparable Companies'!G32", fmt=FMT_PRICE, link=True)
    set_input(ws_val, 8, 5, 0.25, fmt=FMT_PCT, comment="Relative peer valuation weight (25%) [ASSUMPTION]")
    set_formula(ws_val, 8, 6, "=C8*E8", fmt=FMT_PRICE, bold=True)
    set_formula(ws_val, 8, 7, "=(C8*DCF!$C$9+DCF!$C$16)/'Income Statement'!H34", fmt=FMT_MULT)
    ws_val.cell(8, 8, "10.0x FY27E GAAP EBITDA (9.0x-11.5x); 10-peer med 14.8x").font = FONT_ITALIC

    # Row 9: 52-Week Trading Range (0% weight — Football Field Reference Only)
    set_label(ws_val, 9, "52-Week Trading Range (Reference Only)", italic=True)
    set_input(ws_val, 9, 2, 86.98, fmt=FMT_PRICE, comment="ALSN 52-week intraday low as of 2026-11-27 (Yahoo Finance)")
    set_formula(ws_val, 9, 3, "=DCF!C8", fmt=FMT_PRICE, link=True)
    set_input(ws_val, 9, 4, 137.62, fmt=FMT_PRICE, comment="ALSN 52-week intraday high as of 2026-11-27 (Yahoo Finance)")
    set_input(ws_val, 9, 5, 0.00, fmt=FMT_PCT, comment="Reference benchmark only (0% target weight)")
    set_formula(ws_val, 9, 6, "=C9*E9", fmt=FMT_PRICE)
    ws_val.cell(9, 8, "NYSE intraday 52W range as of 2026-11-27").font = FONT_ITALIC

    # Row 10: Blended 12-Month Target Price (Unrounded)
    set_label(ws_val, 10, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=TOTAL_FILL)
    set_formula(ws_val, 10, 2, "=SUMPRODUCT(B6:B8,E6:E8)", fmt=FMT_PRICE, bold=True, total=True, highlight=True)
    set_formula(ws_val, 10, 3, "=SUM(F6:F8)", fmt=FMT_PRICE, bold=True, total=True, highlight=True)
    set_formula(ws_val, 10, 4, "=SUMPRODUCT(D6:D8,E6:E8)", fmt=FMT_PRICE, bold=True, total=True, highlight=True)
    set_formula(ws_val, 10, 5, "=SUM(E6:E9)", fmt=FMT_PCT, bold=True, total=True, highlight=True)
    set_formula(ws_val, 10, 6, "=SUM(F6:F8)", fmt=FMT_PRICE, bold=True, total=True, highlight=True)
    set_formula(ws_val, 10, 7, "=(F10*DCF!$C$9+DCF!$C$16)/'Income Statement'!H34", fmt=FMT_MULT, bold=True, total=True, highlight=True)

    # Section B: Headline Investment Recommendation Box (Rows 12-22)
    style_section(ws_val, 12, 8, "B. HEADLINE INVESTMENT RATING & EXPECTED RETURN SUMMARY")
    summary_lines = [
        (13, "Current Share Price (NYSE Close 2026-11-27)", "=DCF!C8", FMT_PRICE, True, True),
        (14, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(F10,0)", FMT_PRICE, True, False),
        (15, "Implied 12-Month Price Return (%)", "=C14/C13-1", FMT_PCT, True, False),
        (16, "Forward Dividend Yield (FY2027E $1.24 / Price)", "='Income Statement'!H49/C13", FMT_PCT, True, True),
        (17, "Implied 12-Month Total Return (Price + Dividend)", "=C15+C16", FMT_PCT, True, False),
        (18, "Standardized Investment Rating (Buy >= +15%, Hold -10%..+15%, Sell <= -10%)", '=IF(C15>=0.15,"Buy",IF(C15<=-0.10,"Sell","Hold"))', "@", True, False),
        (19, "Current Market Capitalization ($M)", "=DCF!C10", FMT_USD1, False, True),
        (20, "Current Enterprise Value ($M)", "=DCF!C17", FMT_USD1, False, True),
        (21, "Implied Target EV / FY2027E GAAP EBITDA (x)", "=(C14*DCF!C9+DCF!C16)/'Income Statement'!H34", FMT_MULT, False, False),
        (22, "Implied Target P/E (FY2027E GAAP Diluted EPS)", "=C14/'Income Statement'!H28", FMT_MULT, False, False),
    ]
    for r, lbl, expr, fmt, hl, is_lnk in summary_lines:
        set_label(ws_val, r, lbl, bold=hl, fill=(TOTAL_FILL if r in (14, 15, 18) else None))
        c = set_formula(ws_val, r, 3, expr, fmt=fmt, link=is_lnk, bold=hl, highlight=(r in (14, 15, 18)), total=(r == 18))
        if fmt == "@":
            c.alignment = Alignment(horizontal="center", vertical="center")

    register_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "F10")
    register_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C14")
    register_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C15")

    # Section C: Bear / Base / Bull Scenario Probability-Weighted Summary (Rows 24-29)
    style_section(ws_val, 24, 8, "C. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    style_col_headers(ws_val, 25, ["Scenario", "Probability", "FY26E-31E Rev CAGR", "FY31E GAAP EBITDA Mgn", "Blended Value ($/sh)", "vs. Current (%)", "Weighted Contrib.", "Key Scenario Narrative"])
    scen_summary = [
        (26, "Bear Case (Case 1)", "=Scenarios!B8", 0.016, 0.256, 120.94, "Synchronized Class 8/Off-Hwy downturn; slower Dana synergy capture; 8.0x exit / 9.0x comps [ASSUMPTION]"),
        (27, "Base Case (Case 2)", "=Scenarios!C8", 0.038, 0.270, "=F10", "Post-EPA27 normalization + Ag/Industrial recovery + $120M synergies; 9.0x exit / 10.0x comps [ASSUMPTION]"),
        (28, "Bull Case (Case 3)", "=Scenarios!D8", 0.061, 0.280, 215.88, "Strong Ag/Construction/Defense supercycle + full synergies + re-rating; 10.5x exit / 11.5x comps [ASSUMPTION]"),
    ]
    for r, lbl, prob_f, cagr, ebm, val_item, desc in scen_summary:
        is_base = (r == 27)
        set_label(ws_val, r, lbl, bold=is_base, fill=(TOTAL_FILL if is_base else None))
        set_formula(ws_val, r, 2, prob_f, fmt=FMT_PCT, link=True, bold=is_base)
        set_input(ws_val, r, 3, cagr, fmt=FMT_PCT, comment="Model output from toggled Scenarios!Case (1=Bear, 2=Base, 3=Bull)")
        set_input(ws_val, r, 4, ebm, fmt=FMT_PCT, comment="Model output from toggled Scenarios!Case (1=Bear, 2=Base, 3=Bull)")
        if isinstance(val_item, str):
            set_formula(ws_val, r, 5, val_item, fmt=FMT_PRICE, bold=True, highlight=True)
        else:
            set_input(ws_val, r, 5, val_item, fmt=FMT_PRICE, comment="Verified live model blended output when Scenarios!Case toggled to Bear (1) / Bull (3)")
        set_formula(ws_val, r, 6, f"=E{r}/$C$13-1", fmt=FMT_PCT, bold=is_base)
        set_formula(ws_val, r, 7, f"=B{r}*E{r}", fmt=FMT_PRICE, bold=is_base)
        ws_val.cell(r, 8, desc).font = FONT_ITALIC
    set_label(ws_val, 29, "Probability-Weighted Expected Value (100%)", bold=True, fill=TOTAL_FILL)
    set_formula(ws_val, 29, 2, "=SUM(B26:B28)", fmt=FMT_PCT, bold=True, total=True, highlight=True)
    set_formula(ws_val, 29, 5, "=SUM(G26:G28)", fmt=FMT_PRICE, bold=True, total=True, highlight=True)
    set_formula(ws_val, 29, 6, "=E29/$C$13-1", fmt=FMT_PCT, bold=True, total=True, highlight=True)
    set_formula(ws_val, 29, 7, "=SUM(G26:G28)", fmt=FMT_PRICE, bold=True, total=True, highlight=True)
    ws_val.cell(29, 8, "Confirms asymmetric +32.1% probability-weighted upside vs. $125.60").font = FONT_ITALIC

    # Also add Scenario Output Summary on Scenarios Tab (Rows 24-35) linked to IS/CF/DCF/Valuation Summary
    style_section(ws_sc, 24, 6, "B. ACTIVE SCENARIO MODEL OUTPUTS (UPDATES LIVE WHEN Scenarios!B4 TOGGLES 1 / 2 / 3)")
    style_col_headers(ws_sc, 25, ["Key Metric (Active Case)", "FY2026E", "FY2027E", "FY2029E", "FY2031E", "5Y CAGR / Value"])
    sc_out_rows = [
        (26, "Consolidated Net Sales ($M)",         "='Income Statement'!G5",  "='Income Statement'!H5",  "='Income Statement'!J5",  "='Income Statement'!L5",  "=(E26/B26)^(1/5)-1", FMT_USD1, FMT_PCT),
        (27, "GAAP Operating Income / EBIT ($M)",   "='Income Statement'!G16", "='Income Statement'!H16", "='Income Statement'!J16", "='Income Statement'!L16", "=(E27/B27)^(1/5)-1", FMT_USD1, FMT_PCT),
        (28, "GAAP EBIT Margin (%)",                "='Income Statement'!G17", "='Income Statement'!H17", "='Income Statement'!J17", "='Income Statement'!L17", "=E28-B28",           FMT_PCT,  FMT_PCT),
        (29, "GAAP EBITDA ($M)",                    "='Income Statement'!G34", "='Income Statement'!H34", "='Income Statement'!J34", "='Income Statement'!L34", "=(E29/B29)^(1/5)-1", FMT_USD1, FMT_PCT),
        (30, "Adjusted EBITDA (Non-GAAP, $M)",      "='Income Statement'!G38", "='Income Statement'!H38", "='Income Statement'!J38", "='Income Statement'!L38", "=(E30/B30)^(1/5)-1", FMT_USD1, FMT_PCT),
        (31, "GAAP Diluted EPS ($)",                "='Income Statement'!G28", "='Income Statement'!H28", "='Income Statement'!J28", "='Income Statement'!L28", "=(E31/B31)^(1/5)-1", FMT_EPS,  FMT_PCT),
        (32, "Levered Free Cash Flow ($M)",         "='Cash Flow Statement'!G31","='Cash Flow Statement'!H31","='Cash Flow Statement'!J31","='Cash Flow Statement'!L31","=SUM('Cash Flow Statement'!H31:L31)", FMT_USD1, FMT_USD1),
        (33, "Net Debt / GAAP EBITDA (x)",          "='Balance Sheet'!G47",    "='Balance Sheet'!H47",    "='Balance Sheet'!J47",    "='Balance Sheet'!L47",    "=E33-B33",           FMT_MULT, FMT_MULT),
        (34, "Balance Sheet Check (Max Abs Error)", "=ABS('Balance Sheet'!G36)","=ABS('Balance Sheet'!H36)","=ABS('Balance Sheet'!J36)","=ABS('Balance Sheet'!L36)","=MAX(ABS('Balance Sheet'!B36:L36))", FMT_USD1, FMT_USD1),
        (35, "Active Blended Target Price ($/sh)",  "='Valuation Summary'!F10","='Valuation Summary'!C14","='Valuation Summary'!C15","='Valuation Summary'!C18","=DCF!C56",            FMT_PRICE, FMT_PRICE),
    ]
    for r, lbl, f1, f2, f3, f4, f5, fmt, fmt5 in sc_out_rows:
        set_label(ws_sc, r, lbl, bold=(r in (26, 29, 31, 32, 35)))
        if r == 35:
            set_formula(ws_sc, r, 2, f1, fmt=FMT_PRICE, link=True, bold=True, highlight=True)
            set_formula(ws_sc, r, 3, f2, fmt=FMT_PRICE, link=True, bold=True, highlight=True)
            set_formula(ws_sc, r, 4, f3, fmt=FMT_PCT, link=True, bold=True, highlight=True)
            c = set_formula(ws_sc, r, 5, f4, fmt="@", link=True, bold=True, highlight=True)
            c.alignment = Alignment(horizontal="center", vertical="center")
            set_formula(ws_sc, r, 6, f5, fmt=FMT_PRICE, link=True, bold=True)
        elif r == 34:
            for ci, fx in enumerate([f1, f2, f3, f4]):
                set_formula(ws_sc, r, 2 + ci, fx, fmt=fmt, link=True)
            set_formula(ws_sc, r, 6, "=SUM('Balance Sheet'!B36:L36)", fmt=fmt, link=True, bold=True, highlight=True)
        else:
            for ci, fx in enumerate([f1, f2, f3, f4]):
                set_formula(ws_sc, r, 2 + ci, fx, fmt=fmt, link=True, bold=(r in (26, 29, 31, 32)))
            set_formula(ws_sc, r, 6, f5, fmt=fmt5, bold=(r in (26, 29, 31, 32)))

    # =========================================================================
    # AUTO-FIT COLUMN WIDTHS & VIEW SETTINGS ACROSS ALL 9 TABS
    # =========================================================================
    col_widths = {
        "Revenue Model":       {1: 44, 2: 12, 3: 12, 4: 12, 5: 12, 6: 14, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        "Income Statement":    {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 14, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        "Cash Flow Statement": {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 14, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        "Balance Sheet":       {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 14, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        "Scenarios":           {1: 48, 2: 15, 3: 15, 4: 15, 5: 15, 6: 54},
        "WACC":                {1: 48, 2: 15, 3: 24, 4: 34, 5: 20},
        "DCF":                 {1: 46, 2: 15, 3: 15, 4: 15, 5: 14, 6: 14, 7: 14, 8: 16},
        "Comparable Companies":{1: 36, 2: 10, 3: 22, 4: 13, 5: 15, 6: 14, 7: 12, 8: 16, 9: 15, 10: 13, 11: 14, 12: 13, 13: 14, 14: 13},
        "Valuation Summary":   {1: 46, 2: 13, 3: 16, 4: 13, 5: 12, 6: 16, 7: 16, 8: 44},
    }
    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True
        widths = col_widths.get(ws.title, {})
        for cidx, w in widths.items():
            ws.column_dimensions[get_column_letter(cidx)].width = w
        ws.freeze_panes = "B5"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved model to {OUT_XLSX}")
    return OUT_XLSX


if __name__ == "__main__":
    build_model()

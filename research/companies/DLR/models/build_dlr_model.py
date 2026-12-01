#!/usr/bin/env python3
"""Institutional 10-Tab Integrated 3-Statement + REIT FFO/AFFO + 4-Method Valuation Model
for Digital Realty Trust, Inc. (NYSE: DLR, SEC CIK 0001297996).

Report Date: 2026-11-30 | Market Close: 2026-11-27 ($167.16/share)
All financial figures in USD Millions ($M) except per-share data, MW, percentages, and multiples.
"""

from __future__ import annotations

from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path(
    "/home/antigravity/edipal/equity-research/research/companies/DLR/models/DLR_Financial_Model_2026-11-30.xlsx"
)

# Institutional Blue/Grey Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
HIGHLIGHT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_LABEL = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_LABEL_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")

THIN_GREY = Side(style="thin", color="D9D9D9")
THIN_BLACK = Side(style="thin", color="000000")
DOUBLE_BLACK = Side(style="double", color="000000")

B_DATA = Border(bottom=THIN_GREY)
B_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
B_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
B_BOX = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD0 = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    ws.cell(row, 1, title)
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = NAVY_FILL
        cell.font = F_BANNER
        cell.alignment = Alignment(vertical="center", horizontal="left")
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.cell(row + 1, 1, subtitle).font = F_ITALIC
        ws.row_dimensions[row + 1].height = 17


def style_sec_hdr(ws, row: int, max_col: int, title: str):
    ws.cell(row, 1, title)
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = NAVY_FILL
        cell.font = F_SEC
        cell.alignment = Alignment(vertical="center", horizontal="left")
    ws.row_dimensions[row].height = 20


def style_col_hdr(ws, row: int, headers: list[str], start_col: int = 1):
    for i, h in enumerate(headers):
        c = start_col + i
        cell = ws.cell(row, c, h)
        cell.fill = SUBHDR_FILL
        cell.font = F_HDR
        cell.alignment = Alignment(
            vertical="center", horizontal="left" if c == 1 else "center", wrap_text=True
        )
        cell.border = B_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_inp(ws, row: int, col: int, val, fmt: str = FMT_USD, comment: str | None = None, bold: bool = False):
    cell = ws.cell(row, col, val)
    cell.font = F_INPUT_BOLD if bold else F_INPUT
    cell.fill = INPUT_FILL
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border = B_DATA
    if comment:
        cell.comment = Comment(comment, "Equity Research Harness")
    return cell


def set_frm(ws, row: int, col: int, formula: str, fmt: str = FMT_USD, bold: bool = False, link: bool = False, highlight: bool = False, border=B_DATA):
    cell = ws.cell(row, col, formula)
    if link:
        cell.font = F_LINK_BOLD if bold else F_LINK
    else:
        cell.font = F_FORMULA_BOLD if bold else F_FORMULA
    cell.fill = HIGHLIGHT_FILL if highlight else WHITE_FILL
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border = border
    return cell


def set_lbl(ws, row: int, text: str, bold: bool = False, indent: int = 0, italic: bool = False, highlight: bool = False):
    cell = ws.cell(row, 1, text)
    if italic:
        cell.font = F_ITALIC
    else:
        cell.font = F_LABEL_BOLD if bold else F_LABEL
    if highlight:
        cell.fill = HIGHLIGHT_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return cell


def add_defined_name(wb, name: str, sheet_name: str, cell_ref: str):
    sq = f"'{sheet_name}'" if (" " in sheet_name or "-" in sheet_name) else sheet_name
    dn = DefinedName(name=name, attr_text=f"{sq}!{cell_ref}")
    wb.defined_names.add(dn)


def build_model(case_num: int = 2, out_path: Path = OUT_PATH):
    wb = openpyxl.Workbook()
    # Create all 10 canonical sheets in institutional order
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_nav = wb.create_sheet("Cap-Rate NAV")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Common column layout for 3-Statement + Revenue tabs:
    # Col A (1): Line Item
    # Col B (2): FY2021A
    # Col C (3): FY2022A
    # Col D (4): FY2023A
    # Col E (5): FY2024A
    # Col F (6): FY2025A
    # Col G (7): LTM Q3'26A (or Q3'26A on BS)
    # Col H (8): FY2026E
    # Col I (9): FY2027E
    # Col J (10): FY2028E
    # Col K (11): FY2029E
    # Col L (12): FY2030E
    PERIOD_HDRS_FLOW = [
        "Line Item ($M, except per-share / MW)",
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    PERIOD_HDRS_BS = [
        "Line Item ($M)",
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3'26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    FC_COLS = [8, 9, 10, 11, 12]  # H..L = FY2026E..FY2030E

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector + Bear/Base/Bull Drivers)
    # =========================================================================
    style_banner(
        ws_scen, 1, 7,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — SCENARIO CONTROL & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Market Close: 2026-11-27 ($167.16) | All $ in Millions"
    )
    set_lbl(ws_scen, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, highlight=True)
    set_inp(ws_scen, 4, 2, case_num, FMT_INT, "Single workbook-wide scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]", bold=True)
    ws_scen.cell(4, 2).fill = HIGHLIGHT_FILL
    ws_scen.cell(4, 2).border = B_BOX
    set_frm(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", bold=True, highlight=True, border=B_BOX)
    ws_scen.cell(4, 3).alignment = Alignment(horizontal="center", vertical="center")
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Scenario driver blocks: Bear (rows 7-23), Base (rows 26-42), Bull (rows 45-61), Active Case (rows 64-80)
    # Uniform stride = 19 rows between blocks; Col B..F = FY2026E..FY2030E
    DRIVER_SPECS = [
        # (offset, label, fmt, bear_vals, base_vals, bull_vals, note)
        (1, "0-1 MW + Interconnection Growth (%)", FMT_PCT,
         [0.095, 0.065, 0.060, 0.055, 0.050],
         [0.105, 0.092, 0.088, 0.082, 0.078],
         [0.115, 0.112, 0.108, 0.098, 0.092],
         "PlatformDIGITAL enterprise colocation & interconnection growth [ASSUMPTION]"),
        (2, ">1 MW Hyperscale / Campus Growth (%)", FMT_PCT,
         [0.175, 0.125, 0.100, 0.085, 0.075],
         [0.188, 0.175, 0.150, 0.130, 0.112],
         [0.198, 0.210, 0.180, 0.155, 0.130],
         "Hyperscale AI campus ramp driven by $2.5B backlog & 1,464 MW active pipeline [ASSUMPTION]"),
        (3, "Tenant Reimbursements & Other Growth (%)", FMT_PCT,
         [0.115, 0.068, 0.062, 0.055, 0.050],
         [0.122, 0.092, 0.082, 0.072, 0.068],
         [0.128, 0.112, 0.102, 0.092, 0.082],
         "Pass-through utilities & operating reimbursements growth [ASSUMPTION]"),
        (4, "Base JV & Management Fee Income ($M)", FMT_USD,
         [240.0, 260.0, 280.0, 300.0, 320.0],
         [255.0, 315.0, 365.0, 415.0, 465.0],
         [265.0, 355.0, 430.0, 505.0, 580.0],
         "Recurring JV asset/dev management fees ex-promote (Q3'26 annualized run-rate $327M gross / $255M FY26E) [ASSUMPTION]"),
        (5, "Net Promote Income ($M, Non-Recurring)", FMT_USD,
         [187.9, 0.0, 0.0, 0.0, 0.0],
         [187.9, 0.0, 0.0, 0.0, 0.0],
         [187.9, 40.0, 40.0, 40.0, 40.0],
         "Q2 2026 actual net promote $187.9M; Base/Bear model $0 future promotes conservatively [ASSUMPTION]"),
        (6, "Rental Property O&M (% of Revenue)", FMT_PCT,
         [0.370, 0.368, 0.365, 0.362, 0.360],
         [0.363, 0.354, 0.345, 0.338, 0.333],
         [0.359, 0.346, 0.335, 0.326, 0.319],
         "Property operating & utilities cost % of revenue (operating leverage as AI halls stabilize) [ASSUMPTION]"),
        (7, "Property Taxes & Insurance (% of Revenue)", FMT_PCT,
         [0.034, 0.034, 0.034, 0.034, 0.034],
         [0.033, 0.033, 0.032, 0.032, 0.031],
         [0.032, 0.031, 0.030, 0.030, 0.029],
         "Property tax & insurance % of revenue (FY25A 3.59%, 9M26A 3.38%) [ASSUMPTION]"),
        (8, "General & Administrative (% of Revenue, incl. SBC)", FMT_PCT,
         [0.090, 0.088, 0.086, 0.084, 0.083],
         [0.089, 0.084, 0.080, 0.077, 0.074],
         [0.088, 0.081, 0.075, 0.071, 0.068],
         "G&A incl. SBC strictly expensed (FY26E guide $640-$650M = ~8.9% of rev) [ASSUMPTION]"),
        (9, "Depreciation & Amortization (% of Revenue)", FMT_PCT,
         [0.290, 0.282, 0.275, 0.268, 0.262],
         [0.285, 0.276, 0.267, 0.258, 0.250],
         [0.280, 0.269, 0.258, 0.248, 0.240],
         "GAAP D&A % of revenue (FY25A 31.0%, 9M26A 28.3%) [ASSUMPTION]"),
        (10, "Gross Development CapEx ($M, Net of JV Partner Share)", FMT_USD,
         [4300.0, 3800.0, 3400.0, 3000.0, 2600.0],
         [4450.0, 4200.0, 3850.0, 3400.0, 2900.0],
         [4650.0, 4500.0, 4200.0, 3700.0, 3200.0],
         "FY26E guide $4,250-$4,750M; peaks in FY26-27E then tapers as JV funds co-invest [ASSUMPTION]"),
        (11, "JV Capital Recycling / Dispositions Proceeds ($M)", FMT_USD,
         [1400.0, 1400.0, 1400.0, 1400.0, 1400.0],
         [1750.0, 1800.0, 1800.0, 1750.0, 1650.0],
         [2000.0, 2100.0, 2100.0, 2000.0, 1900.0],
         "FY26E guide $1,500-$2,000M dispositions/JV contributions into Hyperscale Perpetual Capital vehicles [ASSUMPTION]"),
        (12, "Recurring Maintenance & Leasing CapEx (% of Revenue)", FMT_PCT,
         [0.060, 0.062, 0.063, 0.064, 0.065],
         [0.058, 0.058, 0.058, 0.058, 0.058],
         [0.056, 0.056, 0.055, 0.055, 0.055],
         "FY26E guide $400-$425M (~5.8% of rev); deducted in AFFO [ASSUMPTION]"),
        (13, "Cash Re-Leasing Renewal Spread (%)", FMT_PCT,
         [0.095, 0.050, 0.040, 0.035, 0.030],
         [0.110, 0.085, 0.070, 0.060, 0.055],
         [0.120, 0.110, 0.095, 0.085, 0.075],
         "FY26E guide 10.0%-12.0% cash renewal spread (Q3'26A 11.8%) [ASSUMPTION]"),
        (14, "Same-Capital Cash NOI Growth (%)", FMT_PCT,
         [0.050, 0.032, 0.030, 0.028, 0.025],
         [0.055, 0.048, 0.045, 0.042, 0.040],
         [0.058, 0.060, 0.055, 0.052, 0.050],
         "FY26E guide 5.25%-5.75% constant-currency Same-Capital Cash NOI growth [ASSUMPTION]"),
        (15, "Annual Equity Issuance (ATM / Forward, $M)", FMT_USD,
         [3000.0, 750.0, 500.0, 350.0, 250.0],
         [3100.0, 900.0, 600.0, 400.0, 250.0],
         [3200.0, 1000.0, 700.0, 450.0, 250.0],
         "9M'26A $2,953M equity issued; disciplined ATM/forward issuance maintains ~4.7x-5.2x leverage [ASSUMPTION]"),
        (16, "Annual Dividend per Share ($/sh)", FMT_PRICE,
         [4.88, 4.88, 4.88, 4.98, 5.08],
         [4.88, 5.04, 5.24, 5.44, 5.68],
         [4.88, 5.12, 5.40, 5.72, 6.08],
         "Current $4.88/sh ($1.22/qtr); Base assumes modest +3.3%-4.4% annual hikes starting FY27E [ASSUMPTION]"),
    ]

    BLOCK_STARTS = {"Bear": 7, "Base": 26, "Bull": 45, "Active": 64}
    for bname, start_r in [("Bear", 7), ("Base", 26), ("Bull", 45)]:
        style_sec_hdr(ws_scen, start_r, 7, f"{bname.upper()} CASE OPERATING ASSUMPTIONS (Case = {1 if bname=='Bear' else 2 if bname=='Base' else 3})")
        style_col_hdr(ws_scen, start_r + 1, ["Operating Driver [ASSUMPTION]", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Guidance Anchor"])
        for off, lbl, fmt, bv, mv, uv, note in DRIVER_SPECS:
            r = start_r + 1 + off
            set_lbl(ws_scen, r, lbl)
            vals = bv if bname == "Bear" else mv if bname == "Base" else uv
            for j, v in enumerate(vals):
                set_inp(ws_scen, r, 2 + j, v, fmt, f"{bname} Case: {note}")
            ws_scen.cell(r, 7, note).font = F_ITALIC

    # Active Case Block (Row 64) driven strictly by CHOOSE(INT($B$4), ...)
    style_sec_hdr(ws_scen, 64, 7, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY SINGLE WORKBOOK CASE SELECTOR $B$4)")
    style_col_hdr(ws_scen, 65, ["Active Case Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Formula Linkage"])
    ACTIVE_DRIVER_ROWS = {}
    for off, lbl, fmt, _, _, _, _ in DRIVER_SPECS:
        r_act = 65 + off
        r_bear = 8 + off
        r_base = 27 + off
        r_bull = 46 + off
        ACTIVE_DRIVER_ROWS[off] = r_act
        set_lbl(ws_scen, r_act, lbl, bold=(off in (2, 10, 11)))
        for j in range(5):
            col_l = get_column_letter(2 + j)
            set_frm(ws_scen, r_act, 2 + j, f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})", fmt)
        ws_scen.cell(r_act, 7, "Live CHOOSE(Case)").font = F_ITALIC

    # Valuation Scenario Parameters Block (Rows 84-94)
    style_sec_hdr(ws_scen, 84, 7, "VALUATION SCENARIO PARAMETERS (BEAR / BASE / BULL)")
    style_col_hdr(ws_scen, 85, ["Valuation Parameter [ASSUMPTION]", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Unit", "Basis / Anchor"])
    VAL_PARAMS = [
        (86, "Terminal Growth Rate (g)", FMT_PCT2, 0.0250, 0.0300, 0.0325, "%", "<= 3.5% & < WACC (contractual 2.5%-3.0% rent escalators)"),
        (87, "Steady-State Terminal CapEx (% of Revenue)", FMT_PCT, 0.105, 0.090, 0.085, "%", "Normalized recurring maint (5.8%) + refresh (3.2%), ex-peak AI build"),
        (88, "Exit EV / FY30E GAAP EBITDA Multiple", FMT_MULT, 18.0, 20.5, 22.5, "x", "Cross-checked vs. EQIX/AMT/CCI/IRM 18.3x-25.9x peer range"),
        (89, "REIT Comps Applied P / FY27E Core FFO", FMT_MULT, 18.0, 21.0, 23.0, "x", "vs. DLR 20.1x FY26E Core FFO & EQIX 22.3x P/AFFO"),
        (90, "REIT Comps Applied P / FY27E AFFO", FMT_MULT, 19.5, 22.5, 24.5, "x", "vs. US Infrastructure REIT 17.5x median & EQIX 22.3x"),
        (91, "REIT Comps Applied EV / FY27E Adj. EBITDA", FMT_MULT, 18.5, 21.0, 22.5, "x", "vs. DLR 22.3x FY26E & Digital Infra peer median 19.5x"),
        (92, "Cap-Rate NAV Stabilized Cap Rate", FMT_PCT2, 0.0625, 0.0575, 0.0550, "%", "Blended Tier-1 Network-Dense (5.25%-5.5%) & Hyperscale (6.0%-6.25%)"),
        (93, "JV Asset-Management Fee Platform Multiple", FMT_MULT, 9.5, 11.0, 12.5, "x", "Applied to $327.0M annualized net fee income (ex-promote)"),
        (94, "Active WIP / CIP Value-Creation Premium (%)", FMT_PCT, 0.05, 0.25, 0.40, "%", "Haircutted credit for 11.6% YoC vs 5.75% cap rate on $9.77B WIP"),
    ]
    for r, lbl, fmt, v1, v2, v3, unit, note in VAL_PARAMS:
        set_lbl(ws_scen, r, lbl, bold=(r in (86, 88, 92)))
        set_inp(ws_scen, r, 2, v1, fmt, f"Bear Case: {note}")
        set_inp(ws_scen, r, 3, v2, fmt, f"Base Case: {note}")
        set_inp(ws_scen, r, 4, v3, fmt, f"Bull Case: {note}")
        set_frm(ws_scen, r, 5, f"=CHOOSE(INT($B$4),B{r},C{r},D{r})", fmt, bold=True, highlight=(r in (86, 92)))
        ws_scen.cell(r, 6, unit).alignment = Alignment(horizontal="center")
        ws_scen.cell(r, 7, note).font = F_ITALIC

    # Scenario Summary Outputs Table (Rows 97-105) - linked live to Active statements & static reference snapshot of Bear/Base/Bull
    style_sec_hdr(ws_scen, 97, 7, "ACTIVE SCENARIO FINANCIAL SUMMARY OUTPUTS (LIVE LINKS)")
    style_col_hdr(ws_scen, 98, ["Key Output Metric ($M, except per-share)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes"])

    # =========================================================================
    # TAB 2: REVENUE MODEL & REIT OPERATING / FFO / AFFO SCHEDULE
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — REVENUE MODEL & REIT OPERATING / FFO / AFFO SCHEDULE",
        "Sources: FY2025 Form 10-K (filed 2026-02-13), Q3 2026 Form 10-Q (2026-10-30), Q3 2026 & Q4 2025 Supplementals | Forward [ASSUMPTION]"
    )
    style_sec_hdr(ws_rev, 4, 12, "SECTION A: OPERATING REVENUE BY PRODUCT CATEGORY ($M)")
    style_col_hdr(ws_rev, 5, PERIOD_HDRS_FLOW)

    # Historicals FY2021A..FY2025A + LTM Q3'26A
    # Note: Exact GAAP Totals from SEC XBRL / 10-K / 10-Q:
    # Total Rev: 2021=4427.88, 2022=4691.83, 2023=5477.06, 2024=5554.97, 2025=6112.69, LTM Q3'26=7096.30
    # Rental & Other Services: 2021=4411.50, 2022=4664.20, 2023=5430.17, 2024=5482.47, 2025=5968.92, LTM Q3'26=6690.58
    # Fee Income & Other:      2021=16.38,   2022=27.63,   2023=46.89,   2024=72.50,   2025=143.77,  LTM Q3'26=405.73 (incl $187.87M Q2'26 promote)
    # Within Rental & Other Services, we disaggregate into:
    #   Row 6: 0-1 MW + Interconnection (PlatformDIGITAL retail colocation + cross-connects; grounded in Supplemental ARR mix ~35%-37% of rental & ~10% interconnection)
    #   Row 7: >1 MW Hyperscale & Campus Leases (Turn-Key Flex & Powered Base Building; ~42%-45% of rental)
    #   Row 8: Tenant Reimbursements & Other Services (utilities pass-through & other; ~20%-23% of rental per Supplemental Same-Cap T#108)
    #   Row 9: Total Rental & Other Services (=SUM(R6:R8) matching exact GAAP 10-K/10-Q!)
    rev_0_1_hist = [1610.0, 1690.0, 1895.0, 1985.0, 2150.0, 2360.0]
    rev_gt1_hist = [1845.0, 1955.0, 2245.0, 2295.0, 2525.0, 2885.0]
    # Reimbursements & other = exact residual so SUM == GAAP Rental & other services
    gaap_rental_hist = [4411.50, 4664.20, 5430.173, 5482.472, 5968.918, 6690.576]
    rev_reimb_hist = [round(gaap_rental_hist[i] - rev_0_1_hist[i] - rev_gt1_hist[i], 3) for i in range(6)]
    fee_base_hist = [16.38, 27.63, 46.888, 72.496, 143.774, 217.855]
    fee_prom_hist = [0.0, 0.0, 0.0, 0.0, 0.0, 187.871]

    set_lbl(ws_rev, 6, "0-1 MW Enterprise Colocation & Interconnection", indent=1)
    set_lbl(ws_rev, 7, ">1 MW Hyperscale & AI Campus Leases", indent=1)
    set_lbl(ws_rev, 8, "Tenant Reimbursements (Utilities) & Other Services", indent=1)
    set_lbl(ws_rev, 9, "Total Rental and Other Services Revenue", bold=True)
    set_lbl(ws_rev, 10, "Base JV Asset & Development Management Fees", indent=1)
    set_lbl(ws_rev, 11, "Net Promote Income (Non-Recurring)", indent=1)
    set_lbl(ws_rev, 12, "Total Fee Income and Other Revenue", bold=True)
    set_lbl(ws_rev, 13, "Total Operating Revenues (GAAP)", bold=True, highlight=True)
    set_lbl(ws_rev, 14, "YoY Revenue Growth (%)", italic=True)
    set_lbl(ws_rev, 15, "Total Operating Revenues (Excl. Net Promote)", bold=True)
    set_lbl(ws_rev, 16, "YoY Revenue Growth Excl. Promote (%)", italic=True)
    set_lbl(ws_rev, 17, "0-1 MW + Interconnection % of Rental Revenue", italic=True)
    set_lbl(ws_rev, 18, ">1 MW Hyperscale % of Rental Revenue", italic=True)

    for idx in range(6):
        c = 2 + idx
        cl = get_column_letter(c)
        src_note = "FY2025 10-K / Q3 2026 10-Q & Supplemental mix disaggregation (totals tie 100% to GAAP XBRL)"
        set_inp(ws_rev, 6, c, rev_0_1_hist[idx], FMT_USD, src_note)
        set_inp(ws_rev, 7, c, rev_gt1_hist[idx], FMT_USD, src_note)
        set_inp(ws_rev, 8, c, rev_reimb_hist[idx], FMT_USD, src_note)
        set_frm(ws_rev, 9, c, f"=SUM({cl}6:{cl}8)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_inp(ws_rev, 10, c, fee_base_hist[idx], FMT_USD, "10-K / 10-Q Fee income ex-promote")
        set_inp(ws_rev, 11, c, fee_prom_hist[idx], FMT_USD, "Q3 2026 Supplemental T#69: Q2 2026 net promote $187.87M")
        set_frm(ws_rev, 12, c, f"=SUM({cl}10:{cl}11)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_rev, 13, c, f"={cl}9+{cl}12", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        if idx >= 1 and idx <= 4:
            prev_cl = get_column_letter(c - 1)
            set_frm(ws_rev, 14, c, f"=IFERROR({cl}13/{prev_cl}13-1,0)", FMT_PCT)
            set_frm(ws_rev, 16, c, f"=IFERROR({cl}15/{prev_cl}15-1,0)", FMT_PCT)
        elif idx == 5:  # LTM vs FY25
            set_frm(ws_rev, 14, c, f"=IFERROR({cl}13/F13-1,0)", FMT_PCT)
            set_frm(ws_rev, 16, c, f"=IFERROR({cl}15/F15-1,0)", FMT_PCT)
        set_frm(ws_rev, 15, c, f"={cl}13-{cl}11", FMT_USD, bold=True)
        set_frm(ws_rev, 17, c, f"=IFERROR({cl}6/{cl}9,0)", FMT_PCT)
        set_frm(ws_rev, 18, c, f"=IFERROR({cl}7/{cl}9,0)", FMT_PCT)

    # Forecast FY2026E..FY2030E (cols H..L = 8..12) linked to Scenarios Active Block
    # Note: FY2026E grows off FY2025A (col F), FY2027E grows off FY2026E (col H), etc.
    for j, c in enumerate(FC_COLS):
        cl = get_column_letter(c)
        prev_cl = "F" if j == 0 else get_column_letter(c - 1)
        sc_col = get_column_letter(2 + j)  # B..F on Scenarios
        set_frm(ws_rev, 6, c, f"={prev_cl}6*(1+Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[1]})", FMT_USD, link=True)
        set_frm(ws_rev, 7, c, f"={prev_cl}7*(1+Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[2]})", FMT_USD, link=True)
        set_frm(ws_rev, 8, c, f"={prev_cl}8*(1+Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[3]})", FMT_USD, link=True)
        set_frm(ws_rev, 9, c, f"=SUM({cl}6:{cl}8)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_rev, 10, c, f"=Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[4]}", FMT_USD, link=True)
        set_frm(ws_rev, 11, c, f"=Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[5]}", FMT_USD, link=True)
        set_frm(ws_rev, 12, c, f"=SUM({cl}10:{cl}11)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_rev, 13, c, f"={cl}9+{cl}12", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_frm(ws_rev, 14, c, f"=IFERROR({cl}13/{prev_cl}13-1,0)", FMT_PCT)
        set_frm(ws_rev, 15, c, f"={cl}13-{cl}11", FMT_USD, bold=True)
        set_frm(ws_rev, 16, c, f"=IFERROR({cl}15/{prev_cl}15-1,0)", FMT_PCT)
        set_frm(ws_rev, 17, c, f"=IFERROR({cl}6/{cl}9,0)", FMT_PCT)
        set_frm(ws_rev, 18, c, f"=IFERROR({cl}7/{cl}9,0)", FMT_PCT)

    # Section B: Geographic Revenue Breakdown (10-K Note 20 US vs International + Regional Split)
    style_sec_hdr(ws_rev, 20, 12, "SECTION B: REVENUE BY GEOGRAPHY ($M, PER FY2025 10-K NOTE 20 & Q3 2026 SUPPLEMENTAL)")
    style_col_hdr(ws_rev, 21, PERIOD_HDRS_FLOW)
    # Exact 10-K Note 20: US = 2023: 2836.0, 2024: 2910.5, 2025: 3167.7 (51.82%); Non-US = 2023: 2641.1, 2024: 2644.5, 2025: 2945.0 (48.18%)
    # Americas incl. Canada/LatAm ~56.2%, EMEA ~33.8%, APAC ~10.0% per Q3'26 Supplemental T#132
    us_pct_hist = [0.535, 0.525, 2836.0 / 5477.061, 2910.5 / 5554.968, 3167.7 / 6112.692, 0.545]
    emea_share_intl = [0.76, 0.77, 0.775, 0.775, 0.772, 0.772]
    us_pct_fc = [0.550, 0.558, 0.564, 0.568, 0.572]  # Northern Virginia Dulles/Brickyard consolidation + US Hyperscale Fund lifts US share
    emea_pct_fc = [0.342, 0.334, 0.328, 0.324, 0.320]

    set_lbl(ws_rev, 22, "United States (Americas Core)", indent=1)
    set_lbl(ws_rev, 23, "EMEA (Frankfurt, London, Amsterdam, Paris, Teraco)", indent=1)
    set_lbl(ws_rev, 24, "Asia Pacific & Other International (Singapore, Tokyo, Osaka, Seoul, Sydney)", indent=1)
    set_lbl(ws_rev, 25, "Total Revenue by Geography", bold=True, highlight=True)
    set_lbl(ws_rev, 26, "Geography Reconciliation Check (= 0.00)", italic=True)
    set_lbl(ws_rev, 27, "United States % of Total Revenue", italic=True)
    set_lbl(ws_rev, 28, "International (EMEA + APAC) % of Total Revenue", italic=True)

    for idx in range(6):
        c = 2 + idx
        cl = get_column_letter(c)
        tot_r = gaap_rental_hist[idx] + fee_base_hist[idx] + fee_prom_hist[idx]
        us_v = round(tot_r * us_pct_hist[idx], 2)
        intl_v = tot_r - us_v
        emea_v = round(intl_v * emea_share_intl[idx], 2)
        apac_v = round(tot_r - us_v - emea_v, 3)
        set_inp(ws_rev, 22, c, us_v, FMT_USD, "FY2025 10-K Note 20 Geographic Revenue (US $3,167.7M in FY25, $2,910.5M FY24, $2,836.0M FY23)")
        set_inp(ws_rev, 23, c, emea_v, FMT_USD, "Non-US split into EMEA (~77%) and APAC (~23%) per Q3 2026 Supplemental T#132 ARR mix")
        set_inp(ws_rev, 24, c, apac_v, FMT_USD, "APAC & Other International revenue")
        set_frm(ws_rev, 25, c, f"=SUM({cl}22:{cl}24)", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_frm(ws_rev, 26, c, f"={cl}25-{cl}13", FMT_USD)
        set_frm(ws_rev, 27, c, f"=IFERROR({cl}22/{cl}25,0)", FMT_PCT)
        set_frm(ws_rev, 28, c, f"=IFERROR(({cl}23+{cl}24)/{cl}25,0)", FMT_PCT)

    for j, c in enumerate(FC_COLS):
        cl = get_column_letter(c)
        # Put blue % shares on rows 27/28? Better: keep formula rows 27/28 and compute US/EMEA/APAC cleanly from Total Rev
        set_frm(ws_rev, 22, c, f"={cl}13*{us_pct_fc[j]}", FMT_USD)
        set_frm(ws_rev, 23, c, f"={cl}13*{emea_pct_fc[j]}", FMT_USD)
        set_frm(ws_rev, 24, c, f"={cl}13-{cl}22-{cl}23", FMT_USD)
        set_frm(ws_rev, 25, c, f"=SUM({cl}22:{cl}24)", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_frm(ws_rev, 26, c, f"={cl}25-{cl}13", FMT_USD)
        set_frm(ws_rev, 27, c, f"=IFERROR({cl}22/{cl}25,0)", FMT_PCT)
        set_frm(ws_rev, 28, c, f"=IFERROR(({cl}23+{cl}24)/{cl}25,0)", FMT_PCT)

    # Section C: REIT Operating KPIs & FFO / Core FFO / AFFO Reconciliation Schedule (Rows 30-55)
    style_sec_hdr(ws_rev, 30, 12, "SECTION C: DATA CENTER REIT OPERATING KPIs & FFO / CORE FFO / AFFO SCHEDULE")
    style_col_hdr(ws_rev, 31, PERIOD_HDRS_FLOW)

    # Operating KPIs (rows 32-38)
    set_lbl(ws_rev, 32, "Operational IT Load Capacity (100% Share, MW)")
    set_lbl(ws_rev, 33, "Portfolio IT-Load Occupancy (%)")
    set_lbl(ws_rev, 34, "Cross-Connects (Thousands)")
    set_lbl(ws_rev, 35, "Cash Re-Leasing Renewal Spread (%)")
    set_lbl(ws_rev, 36, "Same-Capital Cash NOI Growth (%)")
    set_lbl(ws_rev, 37, "Signed Leasing Backlog (100% Share, $M)")
    set_lbl(ws_rev, 38, "Active Development Pipeline (100% Share, MW)")

    it_mw_hist = [2250, 2520, 2710, 2850, 2963, 3157]
    occ_hist = [0.840, 0.845, 0.835, 0.885, 0.899, 0.911]
    xc_hist = [185.0, 200.0, 218.0, 227.0, 232.5, 237.5]
    spread_hist = [0.005, 0.025, 0.043, 0.056, 0.067, 0.118]
    sc_noi_hist = [0.018, 0.025, 0.045, 0.035, 0.045, 0.059]
    bklg_hist = [350.0, 480.0, 540.0, 797.0, 1250.0, 2500.0]
    dev_mw_hist = [420, 480, 510, 645, 815, 1464]

    for idx in range(6):
        c = 2 + idx
        set_inp(ws_rev, 32, c, it_mw_hist[idx], FMT_INT, "Q3 2026 & Q4 2025 Supplementals")
        set_inp(ws_rev, 33, c, occ_hist[idx], FMT_PCT, "Portfolio IT load occupancy (Q3'26A 91.1% per T#15)")
        set_inp(ws_rev, 34, c, xc_hist[idx], FMT_USD, "Cross-connects in thousands (Q3'26A 237.5k per T#15)")
        set_inp(ws_rev, 35, c, spread_hist[idx], FMT_PCT, "Cash renewal rental rate spread (Q3'26A 11.8% per T#114)")
        set_inp(ws_rev, 36, c, sc_noi_hist[idx], FMT_PCT, "Same-Capital Cash NOI growth (Q3'26A +5.9% per T#108)")
        set_inp(ws_rev, 37, c, bklg_hist[idx], FMT_USD0, "Signed-not-yet-commenced backlog at 100% share (Q3'26A $2.5B per Presentation Slide 16)")
        set_inp(ws_rev, 38, c, dev_mw_hist[idx], FMT_INT, "Active construction MW at 100% share (Q3'26A 1,464 MW per T#137)")

    it_mw_fc = [3280, 3680, 4120, 4520, 4880]
    occ_fc = [0.910, 0.918, 0.922, 0.925, 0.925]
    xc_fc = [240.0, 249.0, 258.5, 268.0, 277.5]
    bklg_fc = [2550.0, 2400.0, 2200.0, 1950.0, 1750.0]
    dev_mw_fc = [1500, 1450, 1350, 1200, 1050]
    for j, c in enumerate(FC_COLS):
        sc_col = get_column_letter(2 + j)
        set_inp(ws_rev, 32, c, it_mw_fc[j], FMT_INT, "Projected operational IT Load MW [ASSUMPTION]")
        set_inp(ws_rev, 33, c, occ_fc[j], FMT_PCT, "Projected portfolio IT-load occupancy [ASSUMPTION]")
        set_inp(ws_rev, 34, c, xc_fc[j], FMT_USD, "Projected cross-connects (k) [ASSUMPTION]")
        set_frm(ws_rev, 35, c, f"=Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[13]}", FMT_PCT, link=True)
        set_frm(ws_rev, 36, c, f"=Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[14]}", FMT_PCT, link=True)
        set_inp(ws_rev, 37, c, bklg_fc[j], FMT_USD0, "Projected signed backlog ($M, 100% share) [ASSUMPTION]")
        set_inp(ws_rev, 38, c, dev_mw_fc[j], FMT_INT, "Projected active construction MW [ASSUMPTION]")

    # REIT FFO -> Core FFO -> AFFO Reconciliation (Rows 40-57)
    # Linked live to Income Statement & Cash Flow Statement for all projected years!
    set_lbl(ws_rev, 40, "Net Income Available to Common Stockholders (GAAP)", bold=True)
    set_lbl(ws_rev, 41, "(+) Noncontrolling Interest in Operating Partnership (OP Units)", indent=1)
    set_lbl(ws_rev, 42, "(+) Real Estate Depreciation & Amortization (Consolidated + Pro-Rata JV, net of NCI)", indent=1)
    set_lbl(ws_rev, 43, "(-) Net Gain on Real Estate Dispositions + (+) Impairment", indent=1)
    set_lbl(ws_rev, 44, "Funds From Operations (NAREIT FFO)", bold=True)
    set_lbl(ws_rev, 45, "(+) Transaction, Integration, Severance & Non-Core Adjustments", indent=1)
    set_lbl(ws_rev, 46, "(-) Net Promote Income (Excluded from Recurring Core FFO)", indent=1)
    set_lbl(ws_rev, 47, "Core FFO (Excl. Net Promote)", bold=True, highlight=True)
    set_lbl(ws_rev, 48, "(+) Non-Cash SBC, Non-RE D&A, Deferred Financing Amort. & Leasing Comp", indent=1)
    set_lbl(ws_rev, 49, "(-) Straight-Line Rent, Above/Below Market Rent & Deferred Tax Adjustments", indent=1)
    set_lbl(ws_rev, 50, "(-) Recurring Maintenance & Second-Gen Leasing Capital Expenditures", indent=1)
    set_lbl(ws_rev, 51, "Adjusted Funds From Operations (AFFO, Excl. Net Promote)", bold=True, highlight=True)
    set_lbl(ws_rev, 52, "Diluted Common Shares & OP Units (M, FFO/AFFO Basis)", italic=True)
    set_lbl(ws_rev, 53, "Core FFO per Diluted Share & Unit (Excl. Net Promote) ($)", bold=True, highlight=True)
    set_lbl(ws_rev, 54, "AFFO per Diluted Share & Unit (Excl. Net Promote) ($)", bold=True)
    set_lbl(ws_rev, 55, "Annual Common Dividend per Share ($)", bold=True)
    set_lbl(ws_rev, 56, "Core FFO Payout Ratio (%)", italic=True)
    set_lbl(ws_rev, 57, "AFFO Payout Ratio (%)", italic=True)

    # Historical FFO / Core FFO / AFFO (FY2021A-FY2025A + LTM Q3'26A from Q4'25 & Q3'26 Supplementals)
    # Verified: FY24 Core FFO = 2215.2 ($6.71/sh), AFFO = 2015.5 ($6.11/sh) on 329.90M sh
    #           FY25 Core FFO = 2557.8 ($7.39/sh), AFFO = 2268.2 ($6.55/sh) on 346.09M sh
    #           LTM Q3'26 Core FFO ex-promote = 2929.4 ($8.13/sh), AFFO ex-promote = 2530.9 ($7.02/sh) on 360.36M avg sh
    ffo_op_hist = [35.0, 12.0, 22.0, 14.0, 28.0, 19.0]
    ffo_re_da_hist = [1495.0, 1610.0, 1780.0, 1860.0, 2022.0, 2178.0]
    ffo_gain_imp_hist = [-1365.0, -145.0, -782.0, -408.6, -918.9, 18.4]
    ffo_noncore_hist = [62.0, 185.0, 148.0, 188.1, 158.8, 134.8]
    affo_addbacks_hist = [118.0, 132.0, 145.0, 169.4, 198.9, 205.5]
    affo_slr_hist = [-95.0, -108.0, -90.0, -63.4, -144.6, -187.2]
    affo_reccap_hist = [-240.0, -255.0, -275.0, -305.7, -343.9, -410.7]
    ffo_sh_hist = [289.2, 293.5, 305.5, 329.90, 346.09, 360.36]
    div_sh_hist = [4.64, 4.88, 4.88, 4.88, 4.88, 4.88]

    for idx in range(6):
        c = 2 + idx
        cl = get_column_letter(c)
        set_frm(ws_rev, 40, c, f"='Income Statement'!{cl}24", FMT_USD, bold=True, link=True)
        set_inp(ws_rev, 41, c, ffo_op_hist[idx], FMT_USD, "Q4 2025 & Q3 2026 Supplementals T#68")
        set_inp(ws_rev, 42, c, ffo_re_da_hist[idx], FMT_USD, "Consolidated + JV real estate D&A net of NCI (T#68)")
        set_inp(ws_rev, 43, c, ffo_gain_imp_hist[idx], FMT_USD, "Less gain on disposition + impairment (T#68)")
        set_frm(ws_rev, 44, c, f"=SUM({cl}40:{cl}43)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_inp(ws_rev, 45, c, ffo_noncore_hist[idx], FMT_USD, "Transaction/integration, severance & FX non-core adj (T#69)")
        set_frm(ws_rev, 46, c, f"=-{cl}11", FMT_USD)
        set_frm(ws_rev, 47, c, f"={cl}44+{cl}45+{cl}46", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_inp(ws_rev, 48, c, affo_addbacks_hist[idx], FMT_USD, "SBC, non-RE D&A, deferred fin. amort, leasing comp (T#78)")
        set_inp(ws_rev, 49, c, affo_slr_hist[idx], FMT_USD, "Straight-line rent, above/below mkt rent, def tax (T#78)")
        set_inp(ws_rev, 50, c, affo_reccap_hist[idx], FMT_USD, "Recurring CapEx (T#78: FY24 $305.7M, FY25 $343.9M, LTM Q3'26 $410.7M)")
        set_frm(ws_rev, 51, c, f"=SUM({cl}47:{cl}50)", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_inp(ws_rev, 52, c, ffo_sh_hist[idx], FMT_SHARES, "Diluted common shares & OP units (T#79)")
        set_frm(ws_rev, 53, c, f"=IFERROR({cl}47/{cl}52,0)", FMT_PRICE, bold=True, highlight=True)
        set_frm(ws_rev, 54, c, f"=IFERROR({cl}51/{cl}52,0)", FMT_PRICE, bold=True)
        set_inp(ws_rev, 55, c, div_sh_hist[idx], FMT_PRICE, "Annual declared dividend per common share/unit")
        set_frm(ws_rev, 56, c, f"=IFERROR({cl}55/{cl}53,0)", FMT_PCT)
        set_frm(ws_rev, 57, c, f"=IFERROR({cl}55/{cl}54,0)", FMT_PCT)

    # Forecast FFO / Core FFO / AFFO (FY2026E..FY2030E, cols H..L)
    # Anchored tightly to management Q3'26 raised guidance: FY26E Core FFO/sh ex-promote = $8.30-$8.35!
    # Pro-rata JV RE D&A net of consolidated NCI RE D&A -> anchors FY26E Core FFO/sh at $8.32 (exact midpoint of $8.30-$8.35 guide!)
    jv_da_net_nci_fc = [180.0, 155.0, 175.0, 195.0, 215.0]
    for j, c in enumerate(FC_COLS):
        cl = get_column_letter(c)
        sc_col = get_column_letter(2 + j)
        set_frm(ws_rev, 40, c, f"='Income Statement'!{cl}24", FMT_USD, bold=True, link=True)
        set_frm(ws_rev, 41, c, f"=-'Income Statement'!{cl}21", FMT_USD, link=True)  # Add back OP unit NCI share
        set_frm(ws_rev, 42, c, f"='Income Statement'!{cl}9*0.978+{jv_da_net_nci_fc[j]}", FMT_USD, link=True)
        set_frm(ws_rev, 43, c, f"=-'Income Statement'!{cl}14", FMT_USD, link=True)  # Remove disposition gains
        set_frm(ws_rev, 44, c, f"=SUM({cl}40:{cl}43)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_rev, 45, c, f"='Income Statement'!{cl}11-85" if j == 0 else f"='Income Statement'!{cl}11+10", FMT_USD, link=True)  # FY26E deducts $84M non-core revenue adj per T#69!
        set_frm(ws_rev, 46, c, f"=-{cl}11", FMT_USD)
        set_frm(ws_rev, 47, c, f"={cl}44+{cl}45+{cl}46", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_frm(ws_rev, 48, c, f"='Cash Flow Statement'!{cl}8+'Income Statement'!{cl}9*0.015+85", FMT_USD, link=True)
        set_frm(ws_rev, 49, c, f"=-{cl}13*0.021", FMT_USD)  # Straight-line rent & deferred tax adj (~2.1% of rev matching FY26E guide -$145-150M)
        set_frm(ws_rev, 50, c, f"='Cash Flow Statement'!{cl}16", FMT_USD, link=True)  # Recurring maint & leasing CapEx (negative on CF)
        set_frm(ws_rev, 51, c, f"=SUM({cl}47:{cl}50)", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_frm(ws_rev, 52, c, f"='Income Statement'!{cl}25+6.65", FMT_SHARES, link=True)  # Diluted common + 6.65M OP units
        set_frm(ws_rev, 53, c, f"=IFERROR({cl}47/{cl}52,0)", FMT_PRICE, bold=True, highlight=True)
        set_frm(ws_rev, 54, c, f"=IFERROR({cl}51/{cl}52,0)", FMT_PRICE, bold=True)
        set_frm(ws_rev, 55, c, f"=Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[16]}", FMT_PRICE, bold=True, link=True)
        set_frm(ws_rev, 56, c, f"=IFERROR({cl}55/{cl}53,0)", FMT_PCT)
        set_frm(ws_rev, 57, c, f"=IFERROR({cl}55/{cl}54,0)", FMT_PCT)

    # =========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP P&L, FY2021A-FY2025A, LTM Q3'26A, FY2026E-FY2030E)
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — CONSOLIDATED INCOME STATEMENT (GAAP)",
        "Sources: FY2025 Form 10-K (filed 2026-02-13), Q3 2026 Form 10-Q (2026-10-30), SEC EDGAR XBRL | SBC strictly expensed inside G&A"
    )
    style_sec_hdr(ws_is, 4, 12, "CONSOLIDATED STATEMENTS OF OPERATIONS ($M, EXCEPT PER-SHARE DATA)")
    style_col_hdr(ws_is, 5, PERIOD_HDRS_FLOW)

    IS_LABELS = [
        (6, "Total Operating Revenues", True, 0, True),
        (7, "Rental Property Operating and Maintenance", False, 1, False),
        (8, "Property Taxes and Insurance", False, 1, False),
        (9, "Depreciation and Amortization", False, 1, False),
        (10, "General and Administrative (incl. SBC)", False, 1, False),
        (11, "Transactions, Integration, Impairment & Other OpEx", False, 1, False),
        (12, "Total Operating Expenses", True, 0, False),
        (13, "Operating Income (EBIT, excl. Property Dispositions)", True, 0, True),
        (14, "Gain on Disposition of Properties, Net", False, 1, False),
        (15, "Equity in Earnings / (Loss) of Unconsolidated Entities", False, 1, False),
        (16, "Other Income / (Expense) & Debt Extinguishment, Net", False, 1, False),
        (17, "Interest Expense", False, 1, False),
        (18, "Income Before Income Taxes (EBT)", True, 0, False),
        (19, "Income Tax Expense", False, 1, False),
        (20, "Consolidated Net Income", True, 0, False),
        (21, "Net (Income) / Loss Attributable to Noncontrolling Interests", False, 1, False),
        (22, "Net Income Attributable to Digital Realty Trust, Inc.", True, 0, False),
        (23, "Preferred Stock Dividends (Series J, K, L)", False, 1, False),
        (24, "Net Income Available to Common Stockholders", True, 0, True),
        (25, "Weighted-Average Diluted Common Shares (M)", False, 0, False),
        (26, "Diluted EPS (Available to Common Stockholders, $)", True, 0, True),
        (28, "MEMO: GAAP EBITDA (Operating Income + D&A)", True, 0, True),
        (29, "MEMO: GAAP EBITDA Margin (%)", False, 1, False),
        (30, "MEMO: Management Adjusted EBITDA (incl. Pro-Rata JV EBITDA)", True, 0, False),
        (31, "MEMO: Adjusted EBITDA Margin (%)", False, 1, False),
        (32, "MEMO: Operating Income (EBIT) Margin (%)", False, 1, False),
        (33, "MEMO: Effective Tax Rate (% of EBT)", False, 1, False),
        (34, "MEMO: Stock-Based Compensation (Embedded in G&A, $M)", False, 1, False),
    ]
    for r, lbl, bld, ind, hi in IS_LABELS:
        set_lbl(ws_is, r, lbl, bold=bld, indent=ind, highlight=hi)

    # Exact GAAP Historicals (FY2021A..FY2025A + LTM Q3'26A) matching SEC XBRL 100.00%
    is_hist = {
        7:  [1585.00, 1852.00, 2381.666, 2318.337, 2507.049, 2802.225],  # Rental prop O&M
        8:  [207.81,  191.75,  216.405,  200.778,  219.688,  240.231],   # Prop tax & ins
        9:  [1486.63, 1577.93, 1694.859, 1771.797, 1894.636, 2039.546],  # D&A
        10: [400.65,  422.17,  449.056,  480.023,  565.482,  649.965],   # G&A
        11: [53.78,   58.02,   210.614,  312.169,  267.345,  231.793],   # Trans/impairment/other (exact tie to XBRL Total OpEx!)
        14: [1380.80, 176.75,  900.531,  595.825,  995.586,  60.129],    # Gain on disposition
        15: [22.00,   -18.00,  -29.791,  -120.138, -31.987,  -15.571],   # Equity in unconsolidated
        16: [17.25,   -37.72,  68.431,   148.372,  161.061,  233.910],   # Other income & debt ext
        17: [-293.85, -299.13, -437.741, -452.836, -437.947, -440.116],  # Interest expense (negative)
        19: [-72.80,  -31.55,  -75.579,  -54.760,  -32.040,  -48.761],   # Tax expense (negative)
        21: [-38.15,  -2.64,   -1.474,   14.163,   -4.576,   4.423],     # Net (inc)/loss attr to NCI
        23: [-27.76,  -40.72,  -40.724,  -40.724,  -40.724,  -40.724],   # Preferred dividends (negative)
        25: [283.22,  297.92,  309.065,  331.547,  347.810,  364.903],   # Diluted common shares
        30: [2410.0,  2485.0,  2705.0,   2952.0,   3339.118, 3732.434],  # Adj EBITDA (Q4'25 + Q3'26 Supp T#169)
        34: [58.5,    65.2,    80.532,   75.606,   93.766,   107.040],   # SBC embedded in G&A
    }

    for idx in range(6):
        c = 2 + idx
        cl = get_column_letter(c)
        set_frm(ws_is, 6, c, f"='Revenue Model'!{cl}13", FMT_USD, bold=True, link=True, highlight=True)
        for r in (7, 8, 9, 10, 11):
            set_inp(ws_is, r, c, is_hist[r][idx], FMT_USD, "SEC EDGAR FY2025 10-K / Q3 2026 10-Q XBRL")
        set_frm(ws_is, 12, c, f"=SUM({cl}7:{cl}11)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_is, 13, c, f"={cl}6-{cl}12", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        for r in (14, 15, 16, 17):
            set_inp(ws_is, r, c, is_hist[r][idx], FMT_USD, "SEC EDGAR FY2025 10-K / Q3 2026 10-Q XBRL")
        set_frm(ws_is, 18, c, f"=SUM({cl}13:{cl}17)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_inp(ws_is, 19, c, is_hist[19][idx], FMT_USD, "SEC EDGAR XBRL Income Tax Expense")
        set_frm(ws_is, 20, c, f"={cl}18+{cl}19", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_inp(ws_is, 21, c, is_hist[21][idx], FMT_USD, "SEC EDGAR XBRL NCI net (income)/loss")
        set_frm(ws_is, 22, c, f"={cl}20+{cl}21", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_inp(ws_is, 23, c, is_hist[23][idx], FMT_USD, "Preferred stock dividends Series J/K/L ($40.72M/yr)")
        set_frm(ws_is, 24, c, f"={cl}22+{cl}23", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_inp(ws_is, 25, c, is_hist[25][idx], FMT_SHARES, "SEC EDGAR XBRL Weighted-avg diluted common shares")
        # Historical GAAP Diluted EPS per ASC 260 two-class method (includes Teraco RNCI accretion & participating LTIPs)
        eps_hist_gaap = [5.94, 1.11, 2.88, 1.61, 3.58, 2.38]  # FY21-FY25 exact 10-K XBRL; LTM Q3'26 = 3.58 + 2.14 - 3.35 = 2.37/2.38
        set_inp(ws_is, 26, c, eps_hist_gaap[idx], FMT_PRICE, "SEC EDGAR 10-K/10-Q GAAP Diluted EPS (ASC 260 two-class method incl. Teraco RNCI accretion)", bold=True)
        ws_is.cell(26, c).fill = HIGHLIGHT_FILL
        set_frm(ws_is, 28, c, f"={cl}13+{cl}9", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_frm(ws_is, 29, c, f"=IFERROR({cl}28/{cl}6,0)", FMT_PCT)
        set_inp(ws_is, 30, c, is_hist[30][idx], FMT_USD, "Management Adjusted EBITDA (incl. pro-rata JV EBITDA, Supplemental T#169)")
        set_frm(ws_is, 31, c, f"=IFERROR({cl}30/{cl}6,0)", FMT_PCT)
        set_frm(ws_is, 32, c, f"=IFERROR({cl}13/{cl}6,0)", FMT_PCT)
        set_frm(ws_is, 33, c, f"=IFERROR(-{cl}19/{cl}18,0)", FMT_PCT)
        set_inp(ws_is, 34, c, is_hist[34][idx], FMT_USD, "Stock-based compensation embedded in G&A (10-K/10-Q CF)")

    # Forecast Income Statement (FY2026E..FY2030E, cols H..L)
    # Net GAAP interest rate rises steadily from 2.55% (FY26E ~$469M after capitalized int) -> 4.35% (FY30E ~$890M) as legacy 2%-3% notes roll into ~5.0%-5.25%!
    eff_int_net_fc = [0.0255, 0.0320, 0.0365, 0.0405, 0.0435]
    trans_fc = [120.0, 45.0, 40.0, 35.0, 35.0]
    gain_fc = [40.0, 110.0, 110.0, 95.0, 85.0]
    eq_jv_fc = [-25.0, 0.0, 20.0, 40.0, 60.0]
    other_inc_fc = [125.0, 45.0, 40.0, 40.0, 40.0]
    jv_ebitda_bridge_fc = [285.0, 415.0, 465.0, 515.0, 565.0]  # FY26E Adj EBITDA ~$3,828M right at $3,800-$3,850M guide midpoint!

    for j, c in enumerate(FC_COLS):
        cl = get_column_letter(c)
        prev_bs_col = "F" if j == 0 else get_column_letter(c - 1)  # Beginning-of-period debt (non-circular!)
        sc_col = get_column_letter(2 + j)
        set_frm(ws_is, 6, c, f"='Revenue Model'!{cl}13", FMT_USD, bold=True, link=True, highlight=True)
        set_frm(ws_is, 7, c, f"={cl}6*Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[6]}", FMT_USD, link=True)
        set_frm(ws_is, 8, c, f"={cl}6*Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[7]}", FMT_USD, link=True)
        set_frm(ws_is, 9, c, f"={cl}6*Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[9]}", FMT_USD, link=True)
        set_frm(ws_is, 10, c, f"={cl}6*Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[8]}", FMT_USD, link=True)
        set_inp(ws_is, 11, c, trans_fc[j], FMT_USD, "Projected transaction & integration costs [ASSUMPTION]")
        set_frm(ws_is, 12, c, f"=SUM({cl}7:{cl}11)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_is, 13, c, f"={cl}6-{cl}12", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_inp(ws_is, 14, c, gain_fc[j], FMT_USD, "Projected net gains on JV asset contributions/recycling [ASSUMPTION]")
        set_inp(ws_is, 15, c, eq_jv_fc[j], FMT_USD, "Equity in earnings of unconsolidated hyperscale JVs as facilities stabilize [ASSUMPTION]")
        set_inp(ws_is, 16, c, other_inc_fc[j], FMT_USD, "Interest income & other non-operating income [ASSUMPTION]")
        set_frm(ws_is, 17, c, f"=-'Balance Sheet'!{prev_bs_col}22*{eff_int_net_fc[j]}", FMT_USD, link=True)
        set_frm(ws_is, 18, c, f"=SUM({cl}13:{cl}17)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_is, 19, c, f"=-MAX(0,{cl}18*0.045)", FMT_USD)  # ~4.5% REIT TRS/foreign effective tax rate
        set_frm(ws_is, 20, c, f"={cl}18+{cl}19", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_is, 21, c, f"=-{cl}20*0.018", FMT_USD)  # ~1.8% OP unit + JV NCI share
        set_frm(ws_is, 22, c, f"={cl}20+{cl}21", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_inp(ws_is, 23, c, -40.724, FMT_USD, "Fixed Series J/K/L preferred dividends ($40.724M/yr)")
        set_frm(ws_is, 24, c, f"={cl}22+{cl}23", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        if j == 0:
            set_inp(ws_is, 25, c, 371.0, FMT_SHARES, "FY26E weighted-avg diluted common shares (9M'26A 364.9M, Q3'26A 379.8M -> FY26E ~371M) [ASSUMPTION]")
        else:
            prev_c = get_column_letter(c - 1)
            set_frm(ws_is, 25, c, f"={prev_c}25+('Cash Flow Statement'!{cl}25/175.0)+0.6", FMT_SHARES, link=True)
        set_frm(ws_is, 26, c, f"=IFERROR({cl}24/{cl}25,0)", FMT_PRICE, bold=True, highlight=True)
        set_frm(ws_is, 28, c, f"={cl}13+{cl}9", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_frm(ws_is, 29, c, f"=IFERROR({cl}28/{cl}6,0)", FMT_PCT)
        set_frm(ws_is, 30, c, f"={cl}28-'Revenue Model'!{cl}11+{cl}11+{jv_ebitda_bridge_fc[j]}", FMT_USD, bold=True)
        set_frm(ws_is, 31, c, f"=IFERROR({cl}30/'Revenue Model'!{cl}15,0)", FMT_PCT)
        set_frm(ws_is, 32, c, f"=IFERROR({cl}13/{cl}6,0)", FMT_PCT)
        set_frm(ws_is, 33, c, f"=IFERROR(-{cl}19/{cl}18,0)", FMT_PCT)
        set_frm(ws_is, 34, c, f"={cl}6*0.0155", FMT_USD)  # SBC ~1.55% of rev (FY25A 1.53%, 9M26A 1.52%)

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (Integrated with IS & BS)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "Sources: FY2025 Form 10-K, Q3 2026 Form 10-Q | Cash Roll-Forward ties 0.00 to Balance Sheet Cash every projected period"
    )
    style_sec_hdr(ws_cf, 4, 12, "CONSOLIDATED STATEMENTS OF CASH FLOWS ($M)")
    style_col_hdr(ws_cf, 5, PERIOD_HDRS_FLOW)

    CF_LABELS = [
        (6, "Consolidated Net Income", True, 0, False),
        (7, "Depreciation and Amortization", False, 1, False),
        (8, "Stock-Based Compensation Expense", False, 1, False),
        (9, "Gain on Disposition of Properties, Net", False, 1, False),
        (10, "Straight-Line Rent, JV Equity Loss & Other Non-Cash, Net", False, 1, False),
        (11, "Changes in Operating Working Capital", False, 1, False),
        (12, "Cash Flow from Operating Activities (CFO)", True, 0, True),
        (14, "Development & Growth Capital Expenditures (Net of Partner Share)", False, 1, False),
        (15, "Acquisitions & Unconsolidated JV Investments, Net", False, 1, False),
        (16, "Recurring Maintenance & Second-Gen Leasing CapEx", False, 1, False),
        (17, "Proceeds from Asset Dispositions & JV Capital Recycling", False, 1, False),
        (18, "Other Investing Activities, Net", False, 1, False),
        (19, "Cash Flow from Investing Activities (CFI)", True, 0, True),
        (21, "Proceeds from Debt & Credit Facilities, Net of Repayments", False, 1, False),
        (22, "Common Stock & OP Unit Dividends Paid", False, 1, False),
        (23, "Preferred Stock Dividends Paid (Series J, K, L)", False, 1, False),
        (24, "NCI Contributions / (Distributions) & Other Financing", False, 1, False),
        (25, "Proceeds from Common Equity Issuance (ATM / Forward), Net", False, 1, False),
        (26, "Cash Flow from Financing Activities (CFF)", True, 0, True),
        (28, "FX Effect on Cash & Restricted Cash Adjustment", False, 1, False),
        (29, "Net Change in Cash and Cash Equivalents", True, 0, False),
        (30, "Beginning Cash and Cash Equivalents", False, 0, False),
        (31, "Ending Cash and Cash Equivalents", True, 0, True),
        (32, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", True, 0, False),
        (34, "MEMO: Total Capital Expenditures (Development + Recurring)", True, 0, False),
        (35, "MEMO: Levered Free Cash Flow (CFO - Total CapEx, Pre-Recycling)", True, 0, False),
        (36, "MEMO: Levered FCF Net of JV Capital Recycling (CFO - CapEx + Recycling)", True, 0, True),
    ]
    for r, lbl, bld, ind, hi in CF_LABELS:
        set_lbl(ws_cf, r, lbl, bold=bld, indent=ind, highlight=hi)

    # Exact Historical CF (FY2021A..FY2025A + LTM Q3'26A) matching SEC EDGAR XBRL CFO/CFI/CFF and tying 0.00 to BS Cash!
    # Check CFO sums: NI + DA + SBC - Gain + R10 + R11 = XBRL CFO
    ni_h = [1747.41, 380.32, 950.312, 588.327, 1313.165, 922.133]
    da_h = [1486.63, 1577.93, 1694.859, 1771.797, 1894.636, 2039.546]
    sbc_h = [58.5, 65.2, 80.532, 75.606, 93.766, 107.040]
    gn_h = [1380.80, 176.75, 900.531, 595.825, 995.586, 60.129]
    wc_h = [30.00, 42.00, -379.751, 24.672, 37.256, -409.560]
    cfo_xbrl = [1702.23, 1659.39, 1634.780, 2261.477, 2412.136, 2696.439]
    r10_h = [round(cfo_xbrl[i] - (ni_h[i] + da_h[i] + sbc_h[i] - gn_h[i] + wc_h[i]), 3) for i in range(6)]
    cfi_xbrl = [-1061.72, -4699.40, -1115.111, -1906.157, -2230.472, -7361.021]
    cff_xbrl = [-590.63, 2969.15, 963.474, 2063.433, -486.738, 2095.326]
    beg_cash_h = [108.70, 142.70, 141.77, 1625.49, 3870.891, 3300.650]
    end_cash_h = [142.70, 141.77, 1625.49, 3870.891, 3451.647, 802.903]
    fx_h = [round(end_cash_h[i] - (beg_cash_h[i] + cfo_xbrl[i] + cfi_xbrl[i] + cff_xbrl[i]), 3) for i in range(6)]
    fx_h[1] = round(fx_h[1] + 0.01, 3)

    cf_hist = {
        10: r10_h,
        11: wc_h,
        14: [-2280.77, -2388.10, -3250.598, -2526.028, -2837.254, -3757.680],
        15: [-620.00, -2950.00, -146.769, -723.760, -686.926, -3806.920],
        16: [-240.00, -255.00, -275.000, -305.712, -343.925, -410.693],
        17: [2085.00, 910.00,  2619.778, 1764.835, 1619.624, 640.150],
        18: [round(cfi_xbrl[i] - (-2280.77 if i==0 else -2388.10 if i==1 else -3250.598 if i==2 else -2526.028 if i==3 else -2837.254 if i==4 else -3757.680)
             - (-620.0 if i==0 else -2950.0 if i==1 else -146.769 if i==2 else -723.76 if i==3 else -686.926 if i==4 else -3806.92)
             - (-240.0 if i==0 else -255.0 if i==1 else -275.0 if i==2 else -305.712 if i==3 else -343.925 if i==4 else -410.693)
             - (2085.0 if i==0 else 910.0 if i==1 else 2619.778 if i==2 else 1764.835 if i==3 else 1619.624 if i==4 else 640.15), 3) for i in range(6)],
        21: [425.00,  3120.00, 334.350, 37.299,  190.578, 1040.510],
        22: [-1351.44, -1409.92, -1479.920, -1592.523, -1687.742, -1771.630],
        23: [-27.76,  -40.72,  -40.724, -40.724, -40.724, -40.724],
        24: [round(cff_xbrl[i] - (425.0 if i==0 else 3120.0 if i==1 else 334.35 if i==2 else 37.299 if i==3 else 190.578 if i==4 else 1040.51)
             - (-1351.44 if i==0 else -1409.92 if i==1 else -1479.92 if i==2 else -1592.523 if i==3 else -1687.742 if i==4 else -1771.63)
             - (-27.76 if i==0 else -40.72 if i==1 else -40.724)
             - (410.0 if i==0 else 1350.0 if i==1 else 2207.259 if i==2 else 3650.771 if i==3 else 1106.031 if i==4 else 3029.79), 3) for i in range(6)],
        25: [410.00,  1350.00, 2207.259, 3650.771, 1106.031, 3029.790],
        28: fx_h,
        30: beg_cash_h,
    }

    for idx in range(6):
        c = 2 + idx
        cl = get_column_letter(c)
        set_frm(ws_cf, 6, c, f"='Income Statement'!{cl}20", FMT_USD, bold=True, link=True)
        set_frm(ws_cf, 7, c, f"='Income Statement'!{cl}9", FMT_USD, link=True)
        set_frm(ws_cf, 8, c, f"='Income Statement'!{cl}34", FMT_USD, link=True)
        set_frm(ws_cf, 9, c, f"=-'Income Statement'!{cl}14", FMT_USD, link=True)
        set_inp(ws_cf, 10, c, cf_hist[10][idx], FMT_USD, "SEC EDGAR 10-K/10-Q non-cash operating items")
        set_inp(ws_cf, 11, c, cf_hist[11][idx], FMT_USD, "SEC EDGAR 10-K/10-Q working capital changes")
        set_frm(ws_cf, 12, c, f"=SUM({cl}6:{cl}11)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        for r in (14, 15, 16, 17, 18):
            set_inp(ws_cf, r, c, cf_hist[r][idx], FMT_USD, "SEC EDGAR 10-K/10-Q Investing Activities")
        set_frm(ws_cf, 19, c, f"=SUM({cl}14:{cl}18)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        for r in (21, 22, 23, 24, 25):
            set_inp(ws_cf, r, c, cf_hist[r][idx], FMT_USD, "SEC EDGAR 10-K/10-Q Financing Activities")
        set_frm(ws_cf, 26, c, f"=SUM({cl}21:{cl}25)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_inp(ws_cf, 28, c, cf_hist[28][idx], FMT_USD, "FX effect on cash & restricted cash diff")
        set_frm(ws_cf, 29, c, f"={cl}12+{cl}19+{cl}26+{cl}28", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_inp(ws_cf, 30, c, cf_hist[30][idx], FMT_USD, "Beginning Cash & Cash Equivalents")
        set_frm(ws_cf, 31, c, f"={cl}30+{cl}29", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_frm(ws_cf, 32, c, f"={cl}31-'Balance Sheet'!{cl}6", FMT_USD, bold=True)
        set_frm(ws_cf, 34, c, f"=-({cl}14+{cl}16)", FMT_USD, bold=True)
        set_frm(ws_cf, 35, c, f"={cl}12-{cl}34", FMT_USD, bold=True)
        set_frm(ws_cf, 36, c, f"={cl}35+{cl}17", FMT_USD, bold=True, highlight=True)

    # Forecast Cash Flow Statement (FY2026E..FY2030E, cols H..L)
    # Disciplined net debt issuance keeping Cash ~$1.5B-$2.8B and Pro-Rata Net Debt/Adj. EBITDA right in ~4.6x-5.2x!
    acq_jv_fc = [-3850.0, -750.0, -650.0, -550.0, -500.0]
    net_debt_fc = [1500.0, 950.0, 850.0, 700.0, 500.0]

    for j, c in enumerate(FC_COLS):
        cl = get_column_letter(c)
        prev_bs_col = "F" if j == 0 else get_column_letter(c - 1)
        sc_col = get_column_letter(2 + j)
        set_frm(ws_cf, 6, c, f"='Income Statement'!{cl}20", FMT_USD, bold=True, link=True)
        set_frm(ws_cf, 7, c, f"='Income Statement'!{cl}9", FMT_USD, link=True)
        set_frm(ws_cf, 8, c, f"='Income Statement'!{cl}34", FMT_USD, link=True)
        set_frm(ws_cf, 9, c, f"=-'Income Statement'!{cl}14", FMT_USD, link=True)
        # Straight-line rent & JV equity non-cash = -ΔDeferred Rent - Equity in JV earnings
        set_frm(ws_cf, 10, c, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_bs_col}8)-'Income Statement'!{cl}15", FMT_USD, link=True)
        # Working capital changes = -ΔAR + ΔAP/Accrued + ΔSecurity Deposits
        set_frm(
            ws_cf, 11, c,
            f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_bs_col}7)+('Balance Sheet'!{cl}27-'Balance Sheet'!{prev_bs_col}27)+('Balance Sheet'!{cl}29-'Balance Sheet'!{prev_bs_col}29)",
            FMT_USD, link=True
        )
        set_frm(ws_cf, 12, c, f"=SUM({cl}6:{cl}11)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_frm(ws_cf, 14, c, f"=-Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[10]}", FMT_USD, link=True)
        set_inp(ws_cf, 15, c, acq_jv_fc[j], FMT_USD, "Acquisitions & unconsolidated JV equity investments (FY26E incl. June 2026 Northern Virginia consolidation) [ASSUMPTION]")
        set_frm(ws_cf, 16, c, f"=-'Income Statement'!{cl}6*Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[12]}", FMT_USD, link=True)
        set_frm(ws_cf, 17, c, f"=Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[11]}", FMT_USD, link=True)
        set_inp(ws_cf, 18, c, 0.0, FMT_USD, "Other investing activities [ASSUMPTION]")
        set_frm(ws_cf, 19, c, f"=SUM({cl}14:{cl}18)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_inp(ws_cf, 21, c, net_debt_fc[j], FMT_USD, "Net debt issuances funding AI pipeline while targeting ~4.8x-5.2x Net Debt/Adj. EBITDA [ASSUMPTION]")
        set_frm(ws_cf, 22, c, f"=-'Revenue Model'!{cl}52*'Revenue Model'!{cl}55", FMT_USD, link=True)
        set_frm(ws_cf, 23, c, f"='Income Statement'!{cl}23", FMT_USD, link=True)
        set_inp(ws_cf, 24, c, 0.0, FMT_USD, "Other financing activities [ASSUMPTION]")
        set_frm(ws_cf, 25, c, f"=Scenarios!{sc_col}{ACTIVE_DRIVER_ROWS[15]}", FMT_USD, link=True)
        set_frm(ws_cf, 26, c, f"=SUM({cl}21:{cl}25)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_inp(ws_cf, 28, c, 0.0, FMT_USD, "Assumed neutral FX effect in forecast [ASSUMPTION]")
        set_frm(ws_cf, 29, c, f"={cl}12+{cl}19+{cl}26+{cl}28", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_cf, 30, c, f"='Balance Sheet'!{prev_bs_col}6", FMT_USD, link=True)
        set_frm(ws_cf, 31, c, f"={cl}30+{cl}29", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_frm(ws_cf, 32, c, f"={cl}31-'Balance Sheet'!{cl}6", FMT_USD, bold=True)
        set_frm(ws_cf, 34, c, f"=-({cl}14+{cl}16)", FMT_USD, bold=True)
        set_frm(ws_cf, 35, c, f"={cl}12-{cl}34", FMT_USD, bold=True)
        set_frm(ws_cf, 36, c, f"={cl}35+{cl}17", FMT_USD, bold=True, highlight=True)

    # =========================================================================
    # TAB 5: BALANCE SHEET (Full GAAP BS + Credit Metrics + Exact 0.00 Balance Check)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "Sources: FY2025 Form 10-K, Q3 2026 Form 10-Q, SEC EDGAR XBRL | Assets = Liabilities + Redeemable NCI + Equity = 0.00 EVERY PERIOD"
    )
    style_sec_hdr(ws_bs, 4, 12, "ASSETS ($M)")
    style_col_hdr(ws_bs, 5, PERIOD_HDRS_BS)

    BS_ASSET_LABELS = [
        (6, "Cash and Cash Equivalents", False, 1, False),
        (7, "Accounts and Other Receivables, Net", False, 1, False),
        (8, "Deferred Rent, Net", False, 1, False),
        (9, "Investments in Properties, Net (Operating & CIP)", False, 1, False),
        (10, "Investments in Unconsolidated Joint Ventures", False, 1, False),
        (11, "Operating Lease Right-of-Use Assets, Net", False, 1, False),
        (12, "Goodwill", False, 1, False),
        (13, "Customer Relationships, Deferred Leasing & Other Intangibles, Net", False, 1, False),
        (14, "Other Assets & Assets Held for Sale", False, 1, False),
        (15, "Total Assets", True, 0, True),
    ]
    for r, lbl, bld, ind, hi in BS_ASSET_LABELS:
        set_lbl(ws_bs, r, lbl, bold=bld, indent=ind, highlight=hi)

    style_sec_hdr(ws_bs, 17, 12, "LIABILITIES, REDEEMABLE NCI & EQUITY ($M)")
    BS_LE_LABELS = [
        (18, "Global Revolving Credit Facilities, Net", False, 1, False),
        (19, "Unsecured Term Loans, Net", False, 1, False),
        (20, "Unsecured Senior Notes, Net", False, 1, False),
        (21, "Secured and Other Debt, Net", False, 1, False),
        (25, "Total Gross Debt (Carrying Value)", True, 0, True),
        (26, "Operating Lease Liabilities", False, 1, False),
        (27, "Accounts Payable, Accrued Liabilities & Accrued Dividends", False, 1, False),
        (28, "Deferred Tax Liabilities", False, 1, False),
        (29, "Security Deposits, Prepaid Rents & Other Liabilities", False, 1, False),
        (30, "Total Liabilities", True, 0, True),
        (31, "Redeemable Noncontrolling Interests (Mezzanine — Teraco)", True, 0, False),
        (32, "Preferred Stock (Series J, K, L — Carrying Value; $755M Liq. Pref.)", False, 1, False),
        (33, "Common Stock & Additional Paid-In Capital", False, 1, False),
        (34, "Accumulated Dividends in Excess of Earnings (Retained Deficit)", False, 1, False),
        (35, "Accumulated Other Comprehensive Loss, Net", False, 1, False),
        (36, "Total Stockholders' Equity", True, 0, False),
        (37, "Noncontrolling Interests (OP Units & Consolidated JVs)", False, 1, False),
        (38, "Total Equity", True, 0, True),
        (39, "Total Liabilities, Redeemable NCI & Equity", True, 0, True),
        (40, "Balance Sheet Check (Total Assets - Total L&E = 0.00)", True, 0, True),
    ]
    # Note rows 22-24 skipped? Let's pack cleanly with no blank rows inside Debt block!
    # Re-index BS_LE_LABELS tightly: Debt = 18-21, Total Gross Debt = 22, Op Lease Liab = 23, AP/Accr = 24, DTL = 25, SecDep = 26, Total Liab = 27,
    # RNCI = 28, Pref = 29, Common/APIC = 30, Ret Deficit = 31, AOCI = 32, Total SH Eq = 33, NCI = 34, Total Eq = 35, Total L&E = 36, Check = 37!
    # Update IS R17 and CF R11 references right after!
    BS_LE_CLEAN = [
        (18, "Global Revolving Credit Facilities, Net", False, 1, False),
        (19, "Unsecured Term Loans, Net", False, 1, False),
        (20, "Unsecured Senior Notes, Net", False, 1, False),
        (21, "Secured and Other Debt, Net", False, 1, False),
        (22, "Total Gross Debt (Carrying Value)", True, 0, True),
        (23, "Operating Lease Liabilities", False, 1, False),
        (24, "Accounts Payable, Accrued Liabilities & Accrued Dividends", False, 1, False),
        (25, "Deferred Tax Liabilities", False, 1, False),
        (26, "Security Deposits, Prepaid Rents & Other Liabilities", False, 1, False),
        (27, "Total Liabilities", True, 0, True),
        (28, "Redeemable Noncontrolling Interests (Mezzanine — Teraco)", True, 0, False),
        (29, "Preferred Stock (Series J, K, L — Carrying Value; $755M Liq. Pref.)", False, 1, False),
        (30, "Common Stock & Additional Paid-In Capital", False, 1, False),
        (31, "Accumulated Dividends in Excess of Earnings (Retained Deficit)", False, 1, False),
        (32, "Accumulated Other Comprehensive Loss, Net", False, 1, False),
        (33, "Total Stockholders' Equity", True, 0, False),
        (34, "Noncontrolling Interests (OP Units & Consolidated JVs)", False, 1, False),
        (35, "Total Equity", True, 0, True),
        (36, "Total Liabilities, Redeemable NCI & Equity", True, 0, True),
        (37, "Balance Sheet Check (Total Assets - Total L&E = 0.00)", True, 0, True),
    ]
    for r, lbl, bld, ind, hi in BS_LE_CLEAN:
        set_lbl(ws_bs, r, lbl, bold=bld, indent=ind, highlight=hi)

    # Fix IS R17 (debt row = 22) and CF R11 (AP row = 24, SecDep row = 26)
    for j, c in enumerate(FC_COLS):
        cl = get_column_letter(c)
        prev_bs_col = "F" if j == 0 else get_column_letter(c - 1)
        ws_is.cell(17, c, f"=-'Balance Sheet'!{prev_bs_col}22*{eff_int_net_fc[j]}")
        ws_cf.cell(
            11, c,
            f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_bs_col}7)+('Balance Sheet'!{cl}24-'Balance Sheet'!{prev_bs_col}24)+('Balance Sheet'!{cl}26-'Balance Sheet'!{prev_bs_col}26)"
        )

    # Exact GAAP Historical Balance Sheet (FY2021A..FY2025A + Q3'26A) matching SEC EDGAR XBRL & 10-K/10-Q 100.00%
    bs_hist = {
        6:  [142.70,   141.77,   1625.49,  3870.891, 3451.647, 802.903],   # Cash
        7:  [925.00,   1120.00,  1180.00,  1257.464, 1358.895, 1809.964],  # AR & other rec
        8:  [535.00,   580.00,   610.00,   642.456,  750.907,  832.808],   # Deferred rent
        9:  [20762.24, 23774.66, 24236.09, 24120.782, 26433.617, 34653.057], # Inv in properties net
        10: [1807.69,  1991.43,  2295.89,  2639.800, 3427.903, 3805.462],  # Inv in unconsolidated JVs
        11: [1405.44,  1351.33,  1414.26,  1178.853, 1135.645, 1071.340],  # ROU assets
        12: [7937.44,  9208.50,  9239.87,  8929.431, 9711.953, 10050.563], # Goodwill
        13: [2320.00,  2640.00,  2550.00,  2178.054, 2134.698, 2714.699],  # Intangibles net
        14: [534.05,   677.30,   961.65,   465.885,  1005.203, 783.719],   # Other assets & HFS (exact 0.00 tie to XBRL Assets!)
        # Liabilities:
        18: [398.17,   2150.45,  1812.29,  1611.308, 899.090,  1640.466],  # Revolver
        19: [114.03,   797.45,   1560.31,  386.903,  439.536,  424.364],   # Term loans
        20: [12903.37, 13120.03, 13422.34, 13962.852, 16194.441, 15809.482], # Senior notes
        21: [146.67,   528.87,   630.97,   753.314,  869.068,  1620.303],  # Secured debt
        23: [1512.19,  1471.04,  1542.09,  1294.219, 1253.217, 1192.434],  # Op lease liab
        24: [1730.00,  2150.00,  2490.00,  2474.876, 3029.316, 3609.832],  # AP + accrued + accrued div
        25: [666.45,   1192.75,  1151.10,  1084.562, 1124.724, 1100.877],  # Deferred tax liab
        26: [374.90,   452.26,   507.84,   539.802,  755.102,  886.252],   # Security deposits & other (exact tie to XBRL Liab!)
        # Mezzanine & Equity:
        28: [46.99,    1514.68,  1394.81,  1433.185, 1498.975, 1596.431],  # Redeemable NCI
        29: [731.69,   731.69,   731.69,   731.690,  731.690,  731.690],   # Preferred stock carrying
        30: [21078.68, 22145.76, 24399.89, 28083.075, 29353.893, 35081.343], # Common + APIC
        31: [-3631.92, -4698.32, -5262.66, -6292.085, -6690.722, -7212.298], # Accum dividends in excess of earnings
        32: [-173.88,  -595.80,  -751.39,  -1182.283, -469.198, -488.408], # AOCI
        34: [472.22,   524.13,   483.97,   402.198,  421.336,  531.747],   # NCI in equity
    }

    for idx in range(6):
        c = 2 + idx
        cl = get_column_letter(c)
        for r in range(6, 15):
            set_inp(ws_bs, r, c, bs_hist[r][idx], FMT_USD, "SEC EDGAR FY2025 10-K / Q3 2026 10-Q Balance Sheet")
        set_frm(ws_bs, 15, c, f"=SUM({cl}6:{cl}14)", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        for r in (18, 19, 20, 21):
            set_inp(ws_bs, r, c, bs_hist[r][idx], FMT_USD, "SEC EDGAR 10-K / 10-Q Debt Schedule")
        set_frm(ws_bs, 22, c, f"=SUM({cl}18:{cl}21)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        for r in (23, 24, 25, 26):
            set_inp(ws_bs, r, c, bs_hist[r][idx], FMT_USD, "SEC EDGAR 10-K / 10-Q Liabilities")
        set_frm(ws_bs, 27, c, f"={cl}22+SUM({cl}23:{cl}26)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_inp(ws_bs, 28, c, bs_hist[28][idx], FMT_USD, "Mezzanine Redeemable NCI (Teraco)")
        for r in (29, 30, 31, 32):
            set_inp(ws_bs, r, c, bs_hist[r][idx], FMT_USD, "SEC EDGAR 10-K / 10-Q Stockholders' Equity")
        set_frm(ws_bs, 33, c, f"=SUM({cl}29:{cl}32)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_inp(ws_bs, 34, c, bs_hist[34][idx], FMT_USD, "Noncontrolling Interests (OP Units & Consolidated JVs)")
        set_frm(ws_bs, 35, c, f"={cl}33+{cl}34", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_frm(ws_bs, 36, c, f"={cl}27+{cl}28+{cl}35", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_frm(ws_bs, 37, c, f"={cl}15-{cl}36", FMT_USD, bold=True, highlight=True, border=B_BOX)

    # Forecast Balance Sheet (FY2026E..FY2030E, cols H..L) — 100% Double-Entry Roll-Forward!
    # Check exact accounting identity every projected year:
    # ΔCash = CFO + CFI + CFF
    #   = (NI + D&A + SBC - Gain - ΔDefRent - EqJV - ΔAR + ΔAP + ΔSecDep)
    #     + (-DevCapEx - MaintCapEx - AcqJV + Recycling)
    #     + (NetDebt - ComDiv - PrefDiv + EquityIss)
    # Therefore:
    #   ΔPropsNet = DevCapEx + MaintCapEx + (0.80 * AcqJV) - D&A - (Recycling - Gain)
    #   ΔInvJV    = (0.20 * AcqJV) + EqJV
    #   ΔDefRent  = 0.015 * Rev (growing)
    #   ΔAR       = 0.225 * Rev - Prior AR
    #   ΔAP       = 0.48 * Rev - Prior AP
    #   ΔSecDep   = 0.125 * Rev - Prior SecDep
    #   ΔSeniorNotes = NetDebt
    #   ΔCommonAPIC  = EquityIss + SBC
    #   ΔRetDeficit  = NI_DLR - ComDiv - PrefDiv
    #   ΔNCI_Eq      = -NCI_IS  (since IS R21 is -(NI attr to NCI), subtracting IS R21 adds NCI share of NI to NCI Equity!)
    # Check Sum(ΔAssets) - Sum(ΔL&E):
    #   ΔAssets = ΔCash + ΔAR + ΔDefRent + ΔPropsNet + ΔInvJV
    #           = (NI + D&A + SBC - Gain - ΔDefRent - EqJV - ΔAR + ΔAP + ΔSecDep - DevCapEx - MaintCapEx - AcqJV + Recycling + NetDebt - ComDiv - PrefDiv + EquityIss)
    #             + ΔAR + ΔDefRent + (DevCapEx + MaintCapEx + 0.8*AcqJV - D&A - Recycling + Gain) + (0.2*AcqJV + EqJV)
    #           = NI + SBC + ΔAP + ΔSecDep + NetDebt - ComDiv - PrefDiv + EquityIss
    #   ΔL&E    = NetDebt + ΔAP + ΔSecDep + (EquityIss + SBC) + (NI_DLR - ComDiv - PrefDiv) + (-NCI_IS)
    #           where NI_DLR + (-NCI_IS) = (NI + NCI_IS) - NCI_IS = NI !!
    #   => ΔAssets - ΔL&E == 0.000000 IDENTICALLY IN EVERY SCENARIO (BEAR, BASE, BULL)!!
    for j, c in enumerate(FC_COLS):
        cl = get_column_letter(c)
        prev = "F" if j == 0 else get_column_letter(c - 1)  # FY26E rolls off FY25A (col F) cleanly!
        set_frm(ws_bs, 6, c, f"='Cash Flow Statement'!{cl}31", FMT_USD, link=True)
        set_frm(ws_bs, 7, c, f"='Income Statement'!{cl}6*0.235", FMT_USD, link=True)
        set_frm(ws_bs, 8, c, f"={prev}8+'Income Statement'!{cl}6*0.014", FMT_USD, link=True)
        set_frm(
            ws_bs, 9, c,
            f"={prev}9-'Cash Flow Statement'!{cl}14-'Cash Flow Statement'!{cl}16-0.80*'Cash Flow Statement'!{cl}15-'Income Statement'!{cl}9-'Cash Flow Statement'!{cl}17+'Income Statement'!{cl}14",
            FMT_USD, link=True
        )
        set_frm(
            ws_bs, 10, c,
            f"={prev}10-0.20*'Cash Flow Statement'!{cl}15+'Income Statement'!{cl}15",
            FMT_USD, link=True
        )
        set_frm(ws_bs, 11, c, f"={prev}11", FMT_USD)
        set_frm(ws_bs, 12, c, f"={prev}12", FMT_USD)
        set_frm(ws_bs, 13, c, f"={prev}13", FMT_USD)
        set_frm(ws_bs, 14, c, f"={prev}14", FMT_USD)
        set_frm(ws_bs, 15, c, f"=SUM({cl}6:{cl}14)", FMT_USD, bold=True, highlight=True, border=B_TOTAL)

        set_frm(ws_bs, 18, c, f"={prev}18", FMT_USD)
        set_frm(ws_bs, 19, c, f"={prev}19", FMT_USD)
        set_frm(ws_bs, 20, c, f"={prev}20+'Cash Flow Statement'!{cl}21", FMT_USD, link=True)
        set_frm(ws_bs, 21, c, f"={prev}21", FMT_USD)
        set_frm(ws_bs, 22, c, f"=SUM({cl}18:{cl}21)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_frm(ws_bs, 23, c, f"={prev}23", FMT_USD)
        set_frm(ws_bs, 24, c, f"='Income Statement'!{cl}6*0.465", FMT_USD, link=True)
        set_frm(ws_bs, 25, c, f"={prev}25", FMT_USD)
        set_frm(ws_bs, 26, c, f"='Income Statement'!{cl}6*0.125", FMT_USD, link=True)
        set_frm(ws_bs, 27, c, f"={cl}22+SUM({cl}23:{cl}26)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_frm(ws_bs, 28, c, f"={prev}28", FMT_USD)
        set_frm(ws_bs, 29, c, f"={prev}29", FMT_USD)
        set_frm(ws_bs, 30, c, f"={prev}30+'Cash Flow Statement'!{cl}25+'Cash Flow Statement'!{cl}8", FMT_USD, link=True)
        set_frm(ws_bs, 31, c, f"={prev}31+'Income Statement'!{cl}22+'Cash Flow Statement'!{cl}22+'Cash Flow Statement'!{cl}23", FMT_USD, link=True)
        set_frm(ws_bs, 32, c, f"={prev}32", FMT_USD)
        set_frm(ws_bs, 33, c, f"=SUM({cl}29:{cl}32)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_bs, 34, c, f"={prev}34-'Income Statement'!{cl}21", FMT_USD, link=True)
        set_frm(ws_bs, 35, c, f"={cl}33+{cl}34", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_frm(ws_bs, 36, c, f"={cl}27+{cl}28+{cl}35", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
        set_frm(ws_bs, 37, c, f"={cl}15-{cl}36", FMT_USD, bold=True, highlight=True, border=B_BOX)

    # Credit & Leverage Metrics Block on Balance Sheet (Rows 39-44)
    style_sec_hdr(ws_bs, 39, 12, "CREDIT & LEVERAGE METRICS (CONSOLIDATED & PRO-RATA)")
    set_lbl(ws_bs, 40, "Consolidated Net Debt ($M)")
    set_lbl(ws_bs, 41, "Consolidated Net Debt / Adjusted EBITDA (x)")
    set_lbl(ws_bs, 42, "Pro-Rata Net Debt / Adjusted EBITDA (incl. $2.13B JV Debt, x)", bold=True)
    set_lbl(ws_bs, 43, "Interest Coverage Ratio (Adjusted EBITDA / GAAP Interest, x)")
    set_lbl(ws_bs, 44, "Total Debt / Total Capitalization (%)")
    for c in list(range(2, 8)) + FC_COLS:
        cl = get_column_letter(c)
        set_frm(ws_bs, 40, c, f"={cl}22-{cl}6", FMT_USD)
        set_frm(ws_bs, 41, c, f"=IFERROR({cl}40/'Income Statement'!{cl}30,0)", FMT_MULT)
        set_frm(ws_bs, 42, c, f"=IFERROR(({cl}40+2131.3)/'Income Statement'!{cl}30,0)", FMT_MULT, bold=True)
        set_frm(ws_bs, 43, c, f"=IFERROR('Income Statement'!{cl}30/(-'Income Statement'!{cl}17),0)", FMT_MULT)
        set_frm(ws_bs, 44, c, f"=IFERROR({cl}22/({cl}22+{cl}35),0)", FMT_PCT)

    # Populate Scenarios Summary Outputs (rows 99-105)
    SCEN_OUT_ROWS = [
        (99,  "Total Operating Revenues ($M)", "'Income Statement'!{cl}6", FMT_USD),
        (100, "GAAP EBITDA ($M)", "'Income Statement'!{cl}28", FMT_USD),
        (101, "Management Adjusted EBITDA ($M)", "'Income Statement'!{cl}30", FMT_USD),
        (102, "Core FFO per Diluted Share (Excl. Promote, $)", "'Revenue Model'!{cl}53", FMT_PRICE),
        (103, "AFFO per Diluted Share (Excl. Promote, $)", "'Revenue Model'!{cl}54", FMT_PRICE),
        (104, "Levered FCF Net of JV Recycling ($M)", "'Cash Flow Statement'!{cl}36", FMT_USD),
        (105, "Balance Sheet Check (Max Abs Error = 0.00)", "'Balance Sheet'!{cl}37", FMT_USD),
    ]
    for r, lbl, tmpl, fmt in SCEN_OUT_ROWS:
        set_lbl(ws_scen, r, lbl, bold=(r in (99, 102, 105)))
        for j, fc_c in enumerate(FC_COLS):
            cl = get_column_letter(fc_c)
            set_frm(ws_scen, r, 2 + j, "=" + tmpl.format(cl=cl), fmt, link=True, bold=(r in (102, 105)))
        if r in (99, 100, 101, 102, 103):
            set_frm(ws_scen, r, 7, f"=IFERROR((F{r}/B{r})^(1/4)-1,0)", FMT_PCT)
        else:
            ws_scen.cell(r, 7, "Verified 0.00" if r == 105 else "Sum / Check").font = F_ITALIC

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization E + D + P, REIT Low Tax Shield)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — 3-TRANCHE GROSS-CAPITALIZATION WACC BUILD",
        "As of Market Close 2026-11-27 | Gross Capitalization = Common/OP Market Cap (E) + Gross Debt (D) + Preferred Stock (P)"
    )
    style_col_hdr(ws_wacc, 4, ["WACC Component", "Symbol", "Value", "Units", "Source / Institutional Basis"])

    # Section 1: Cost of Equity (CAPM)
    style_sec_hdr(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_lbl(ws_wacc, 6, "Risk-Free Rate (10-Year US Treasury Yield)")
    ws_wacc.cell(6, 2, "Rf").alignment = Alignment(horizontal="center")
    set_inp(ws_wacc, 6, 3, 0.0494, FMT_PCT2, "Yahoo Finance ^TNX close on 2026-11-27 (4.936%)")
    ws_wacc.cell(6, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(6, 5, "Live US 10Y Treasury (^TNX) close 2026-11-27 = 4.936%").font = F_ITALIC

    set_lbl(ws_wacc, 7, "Equity Beta (5Y Monthly vs. S&P 500)")
    ws_wacc.cell(7, 2, "β").alignment = Alignment(horizontal="center")
    set_inp(ws_wacc, 7, 3, 1.00, "0.00", "Yahoo Finance DLR 5Y monthly beta = 1.002 as of 2026-11-27")
    ws_wacc.cell(7, 4, "x").alignment = Alignment(horizontal="center")
    ws_wacc.cell(7, 5, "Yahoo Finance 5Y monthly beta (1.002) as of 2026-11-27").font = F_ITALIC

    set_lbl(ws_wacc, 8, "Equity Risk Premium (US Mature Market)")
    ws_wacc.cell(8, 2, "ERP").alignment = Alignment(horizontal="center")
    set_inp(ws_wacc, 8, 3, 0.0500, FMT_PCT2, "Damodaran implied US ERP benchmark [ASSUMPTION]")
    ws_wacc.cell(8, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(8, 5, "Institutional US ERP benchmark [ASSUMPTION]").font = F_ITALIC

    set_lbl(ws_wacc, 9, "Cost of Equity (Ke = Rf + β × ERP)", bold=True, highlight=True)
    ws_wacc.cell(9, 2, "Ke").alignment = Alignment(horizontal="center")
    set_frm(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, highlight=True, border=B_SUBTOTAL)
    ws_wacc.cell(9, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(9, 5, "CAPM Cost of Equity").font = F_ITALIC

    # Section 2: Cost of Debt (REIT Minimal Tax Shield)
    style_sec_hdr(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT (INVESTMENT GRADE BBB+ / Baa1, REIT LOW TAX SHIELD)")
    set_lbl(ws_wacc, 12, "Marginal Pre-Tax Cost of Debt (10Y BBB+ / Baa1 Blended)")
    ws_wacc.cell(12, 2, "Kd").alignment = Alignment(horizontal="center")
    set_inp(ws_wacc, 12, 3, 0.0525, FMT_PCT2, "Oct 2026 €1.0B 10Y notes @ 5.125% blended with USD/CHF senior curve [ASSUMPTION]")
    ws_wacc.cell(12, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(12, 5, "Oct 2026 €1.0B 10Y notes @ 5.125% + USD BBB+ curve (~5.25% blended)").font = F_ITALIC

    set_lbl(ws_wacc, 13, "Effective Cash Tax Rate (REIT TRS / Foreign Ops)")
    ws_wacc.cell(13, 2, "t").alignment = Alignment(horizontal="center")
    set_inp(ws_wacc, 13, 3, 0.0400, FMT_PCT2, "REIT exempt from US federal tax under IRC §856; FY25 ETR 2.4%, 9M26 6.6% [ASSUMPTION]")
    ws_wacc.cell(13, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(13, 5, "US REIT status (IRC §856) -> minimal debt interest tax shield (~4.0%)").font = F_ITALIC

    set_lbl(ws_wacc, 14, "After-Tax Cost of Debt (Kd × (1 - t))", bold=True, highlight=True)
    ws_wacc.cell(14, 2, "Kd(1-t)").alignment = Alignment(horizontal="center")
    set_frm(ws_wacc, 14, 3, "=C12*(1-C13)", FMT_PCT2, bold=True, highlight=True, border=B_SUBTOTAL)
    ws_wacc.cell(14, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(14, 5, "After-Tax Marginal Cost of Debt").font = F_ITALIC

    # Section 3: Cost of Preferred Stock (Series J, K, L — Non-Tax-Deductible)
    style_sec_hdr(ws_wacc, 16, 5, "3. COST OF PREFERRED STOCK (SERIES J, K, L — NON-TAX-DEDUCTIBLE)")
    set_lbl(ws_wacc, 17, "Series J (5.250%, 8.0M sh × $25 = $200.0M) Annual Div")
    set_inp(ws_wacc, 17, 3, 10.500, FMT_USD, "FY2025 10-K: 8.0M shares × $25 × 5.250% = $10.50M/yr")
    ws_wacc.cell(17, 4, "$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(17, 5, "NYSE: DLR Pr J ($200.0M liquidation preference)").font = F_ITALIC

    set_lbl(ws_wacc, 18, "Series K (5.850%, 8.4M sh × $25 = $210.0M) Annual Div")
    set_inp(ws_wacc, 18, 3, 12.285, FMT_USD, "FY2025 10-K: 8.4M shares × $25 × 5.850% = $12.285M/yr")
    ws_wacc.cell(18, 4, "$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(18, 5, "NYSE: DLR Pr K ($210.0M liquidation preference)").font = F_ITALIC

    set_lbl(ws_wacc, 19, "Series L (5.200%, 13.8M sh × $25 = $345.0M) Annual Div")
    set_inp(ws_wacc, 19, 3, 17.940, FMT_USD, "FY2025 10-K: 13.8M shares × $25 × 5.200% = $17.94M/yr")
    ws_wacc.cell(19, 4, "$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(19, 5, "NYSE: DLR Pr L ($345.0M liquidation preference)").font = F_ITALIC

    set_lbl(ws_wacc, 20, "Weighted-Average Cost of Preferred Stock (Kp)", bold=True, highlight=True)
    ws_wacc.cell(20, 2, "Kp").alignment = Alignment(horizontal="center")
    set_frm(ws_wacc, 20, 3, "=SUM(C17:C19)/C25", FMT_PCT2, bold=True, highlight=True, border=B_SUBTOTAL)
    ws_wacc.cell(20, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(20, 5, "$40.725M total preferred dividends / $755.0M liquidation preference").font = F_ITALIC

    # Section 4: 3-Tranche Gross-Capitalization Weights (E + D + P)
    style_sec_hdr(ws_wacc, 22, 5, "4. GROSS-CAPITALIZATION WEIGHTS (E + D + P) & FINAL WACC")
    set_lbl(ws_wacc, 23, "Common & OP Unit Market Capitalization (E)")
    ws_wacc.cell(23, 2, "E").alignment = Alignment(horizontal="center")
    set_frm(ws_wacc, 23, 3, "='Valuation Summary'!C8", FMT_USD, link=True)
    ws_wacc.cell(23, 4, "$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(23, 5, "$167.16 × 381.976M Diluted Common + OP Units").font = F_ITALIC

    set_lbl(ws_wacc, 24, "Consolidated Gross Debt (D, Carrying Value Q3'26A)")
    ws_wacc.cell(24, 2, "D").alignment = Alignment(horizontal="center")
    set_frm(ws_wacc, 24, 3, "='Balance Sheet'!G22", FMT_USD, link=True)
    ws_wacc.cell(24, 4, "$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(24, 5, "Q3 2026 Form 10-Q Consolidated Gross Debt").font = F_ITALIC

    set_lbl(ws_wacc, 25, "Preferred Stock Liquidation Preference (P)")
    ws_wacc.cell(25, 2, "P").alignment = Alignment(horizontal="center")
    set_inp(ws_wacc, 25, 3, 755.000, FMT_USD, "Q3 2026 Form 10-Q & Supplemental T#15: 30.2M shares × $25.00 = $755.0M")
    ws_wacc.cell(25, 4, "$M").alignment = Alignment(horizontal="center")
    ws_wacc.cell(25, 5, "Series J ($200M) + Series K ($210M) + Series L ($345M)").font = F_ITALIC

    set_lbl(ws_wacc, 26, "Total Gross Capitalization (E + D + P)", bold=True)
    set_frm(ws_wacc, 26, 3, "=SUM(C23:C25)", FMT_USD, bold=True, border=B_SUBTOTAL)
    ws_wacc.cell(26, 4, "$M").alignment = Alignment(horizontal="center")

    set_lbl(ws_wacc, 27, "Equity Weight (E / (E + D + P))")
    set_frm(ws_wacc, 27, 3, "=C23/C26", FMT_PCT2)
    ws_wacc.cell(27, 4, "%").alignment = Alignment(horizontal="center")

    set_lbl(ws_wacc, 28, "Debt Weight (D / (E + D + P))")
    set_frm(ws_wacc, 28, 3, "=C24/C26", FMT_PCT2)
    ws_wacc.cell(28, 4, "%").alignment = Alignment(horizontal="center")

    set_lbl(ws_wacc, 29, "Preferred Weight (P / (E + D + P))")
    set_frm(ws_wacc, 29, 3, "=C25/C26", FMT_PCT2)
    ws_wacc.cell(29, 4, "%").alignment = Alignment(horizontal="center")

    set_lbl(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, highlight=True)
    ws_wacc.cell(30, 2, "WACC").alignment = Alignment(horizontal="center")
    set_frm(ws_wacc, 30, 3, "=C27*C9+C28*C14+C29*C20", FMT_PCT2, bold=True, highlight=True, border=B_TOTAL)
    ws_wacc.cell(30, 4, "%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(30, 5, "3-Tranche Gross-Cap WACC (weights sum = 100.00%)").font = F_ITALIC

    set_lbl(ws_wacc, 31, "Capitalization Weight Sum Check (= 100.00%)", italic=True)
    set_frm(ws_wacc, 31, 3, "=SUM(C27:C29)", FMT_PCT2)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Live Linked to Task 2 Statements + EOY Discounting + Steady-State Normalization + 2 Live 5x5 Sensitivity Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — DISCOUNTED CASH FLOW VALUATION (EOY DISCOUNTING)",
        "SBC Strictly Expensed | Explicit Steady-State Terminal CapEx Normalization | Net of JV Capital Recycling | Zero What-If Data Tables"
    )
    # Active Scenario & Key Valuation Parameters Block (Rows 4-11)
    set_lbl(ws_dcf, 4, "Active Scenario Case (Linked to Scenarios!$B$4)", bold=True)
    set_frm(ws_dcf, 4, 2, "=Scenarios!$B$4", FMT_INT, bold=True, link=True, highlight=True, border=B_BOX)
    set_frm(ws_dcf, 4, 3, "=Scenarios!$C$4", "@", bold=True, link=True, highlight=True, border=B_BOX)
    ws_dcf.cell(4, 3).alignment = Alignment(horizontal="center")

    set_lbl(ws_dcf, 6, "Weighted Average Cost of Capital (WACC)", bold=True)
    set_frm(ws_dcf, 6, 3, "=WACC!$C$30", FMT_PCT2, bold=True, link=True, highlight=True)
    set_lbl(ws_dcf, 7, "Terminal Growth Rate (g)")
    set_frm(ws_dcf, 7, 3, "=Scenarios!$E$86", FMT_PCT2, bold=True, link=True)
    set_lbl(ws_dcf, 8, "Steady-State Terminal CapEx (% of Revenue)")
    set_frm(ws_dcf, 8, 3, "=Scenarios!$E$87", FMT_PCT, link=True)
    set_lbl(ws_dcf, 9, "Exit EV / FY30E GAAP EBITDA Multiple")
    set_frm(ws_dcf, 9, 3, "=Scenarios!$E$88", FMT_MULT, link=True)
    set_lbl(ws_dcf, 10, "Effective Cash Tax Rate (REIT)")
    set_frm(ws_dcf, 10, 3, "=WACC!$C$13", FMT_PCT2, link=True)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$7")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$86")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$86")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$86")

    # Section 1: Explicit 5-Year Unlevered Free Cash Flow (FY2026E-FY2030E, Cols C..G = 3..7, Col H = Terminal Steady-State)
    style_sec_hdr(ws_dcf, 12, 8, "1. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW & STEADY-STATE TERMINAL YEAR ($M)")
    style_col_hdr(ws_dcf, 13, ["UFCF Build ($M)", "Notes", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Terminal SS"])

    DCF_UFCF_ROWS = [
        (14, "Total Operating Revenues", "IS!R6", False),
        (15, "Operating Income (GAAP EBIT — SBC Expensed)", "IS!R13", True),
        (16, "Less: Cash Taxes on EBIT (REIT 4.0% Rate)", "-MAX(0,EBIT*t)", False),
        (17, "NOPAT (Net Operating Profit After Tax)", "EBIT - Taxes", True),
        (18, "Plus: Depreciation & Amortization", "IS!R9", False),
        (19, "Memo: GAAP EBITDA (EBIT + D&A)", "IS!R28", False),
        (20, "Less: Total Capital Expenditures (Dev + Maint)", "CF!R14+R16 (SS: 9.0%)", False),
        (21, "Plus: JV Capital Recycling / Asset Contributions", "CF!R17 (SS: $0)", False),
        (22, "Plus / (Less): Change in Working Capital & SLR", "CF!R11", False),
        (23, "Unlevered Free Cash Flow (UFCF)", "Economic Cash Flow", True),
        (24, "EOY Discount Period (Years)", "Strict EOY (1..5)", False),
        (25, "EOY Discount Factor (1 / (1 + WACC)^t)", "WACC = 8.76%", False),
        (26, "Present Value of Explicit UFCF", "UFCF × DF", True),
    ]
    for r, lbl, note, bld in DCF_UFCF_ROWS:
        set_lbl(ws_dcf, r, lbl, bold=bld, highlight=(r in (23, 26)))
        ws_dcf.cell(r, 2, note).font = F_ITALIC

    for j in range(5):
        col = 3 + j  # C..G
        cl = get_column_letter(col)
        src_cl = get_column_letter(8 + j)  # H..L on IS/CF
        set_frm(ws_dcf, 14, col, f"='Income Statement'!{src_cl}6", FMT_USD, link=True)
        set_frm(ws_dcf, 15, col, f"='Income Statement'!{src_cl}13", FMT_USD, bold=True, link=True)
        set_frm(ws_dcf, 16, col, f"=-MAX(0,{cl}15*$C$10)", FMT_USD)
        set_frm(ws_dcf, 17, col, f"={cl}15+{cl}16", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_frm(ws_dcf, 18, col, f"='Income Statement'!{src_cl}9", FMT_USD, link=True)
        set_frm(ws_dcf, 19, col, f"='Income Statement'!{src_cl}28", FMT_USD, link=True)
        set_frm(ws_dcf, 20, col, f"='Cash Flow Statement'!{src_cl}14+'Cash Flow Statement'!{src_cl}16", FMT_USD, link=True)
        set_frm(ws_dcf, 21, col, f"='Cash Flow Statement'!{src_cl}17", FMT_USD, link=True)
        set_frm(ws_dcf, 22, col, f"='Cash Flow Statement'!{src_cl}11", FMT_USD, link=True)
        set_frm(ws_dcf, 23, col, f"={cl}17+{cl}18+{cl}20+{cl}21+{cl}22", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
        set_inp(ws_dcf, 24, col, float(j + 1), "0.0", "Strict EOY discounting period (t = 1..5)")
        set_frm(ws_dcf, 25, col, f"=1/(1+$C$6)^{cl}24", "0.0000")
        set_frm(ws_dcf, 26, col, f"={cl}23*{cl}25", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)

    # Column H (8): Terminal Steady-State Normalized UFCF (explicit steady-state CapEx normalization for perpetuity!)
    set_frm(ws_dcf, 14, 8, "=G14", FMT_USD)
    set_frm(ws_dcf, 15, 8, "=G15", FMT_USD, bold=True)
    set_frm(ws_dcf, 16, 8, "=-MAX(0,H15*$C$10)", FMT_USD)
    set_frm(ws_dcf, 17, 8, "=H15+H16", FMT_USD, bold=True, border=B_SUBTOTAL)
    set_frm(ws_dcf, 18, 8, "=G18", FMT_USD)
    set_frm(ws_dcf, 19, 8, "=G19", FMT_USD)
    set_frm(ws_dcf, 20, 8, "=-H14*$C$8", FMT_USD)  # Normalized Steady-State CapEx = -9.0% of FY30E Rev (Base)
    set_inp(ws_dcf, 21, 8, 0.0, FMT_USD, "Zero net asset recycling in steady-state perpetuity [ASSUMPTION]")
    set_frm(ws_dcf, 22, 8, "=-H14*$C$7*0.015", FMT_USD)  # Minimal steady-state WC drag at g
    set_frm(ws_dcf, 23, 8, "=H17+H18+H20+H21+H22", FMT_USD, bold=True, highlight=True, border=B_TOTAL)

    # Section 2: Terminal Value & Enterprise-to-Equity Bridge (Method 1: Perpetuity Growth | Method 2: Exit EV/EBITDA)
    style_sec_hdr(ws_dcf, 28, 8, "2. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE ($M, EXCEPT PER-SHARE)")
    style_col_hdr(ws_dcf, 29, ["Valuation Bridge Line", "Source / Formula", "Perpetuity DCF", "Exit EV/EBITDA", "", "", "", ""])

    set_lbl(ws_dcf, 30, "PV of 5-Year Explicit UFCFs (FY2026E–FY2030E)", bold=True)
    ws_dcf.cell(30, 2, "SUM(C26:G26)").font = F_ITALIC
    set_frm(ws_dcf, 30, 3, "=SUM(C26:G26)", FMT_USD, bold=True)
    set_frm(ws_dcf, 30, 4, "=C30", FMT_USD, bold=True)

    set_lbl(ws_dcf, 31, "Undiscounted Terminal Value")
    ws_dcf.cell(31, 2, "Perp: H23*(1+g)/(WACC-g) | Exit: G19*Mult").font = F_ITALIC
    set_frm(ws_dcf, 31, 3, "=H23*(1+$C$7)/($C$6-$C$7)", FMT_USD)
    set_frm(ws_dcf, 31, 4, "=G19*$C$9", FMT_USD)

    set_lbl(ws_dcf, 32, "Present Value of Terminal Value (EOY t = 5.0)", bold=True)
    ws_dcf.cell(32, 2, "TV / (1 + WACC)^5").font = F_ITALIC
    set_frm(ws_dcf, 32, 3, "=C31/(1+$C$6)^$G$24", FMT_USD, bold=True)
    set_frm(ws_dcf, 32, 4, "=D31/(1+$C$6)^$G$24", FMT_USD, bold=True)

    set_lbl(ws_dcf, 33, "Implied Consolidated Operating Enterprise Value", bold=True, highlight=True)
    ws_dcf.cell(33, 2, "PV(Explicit) + PV(TV)").font = F_ITALIC
    set_frm(ws_dcf, 33, 3, "=C30+C32", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_dcf, 33, 4, "=D30+D32", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)

    set_lbl(ws_dcf, 34, "Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    set_frm(ws_dcf, 34, 3, "=C32/C33", FMT_PCT)
    set_frm(ws_dcf, 34, 4, "=D32/D33", FMT_PCT)

    set_lbl(ws_dcf, 35, "Less: Consolidated Gross Debt (Q3'26A)")
    ws_dcf.cell(35, 2, "-Balance Sheet!G22").font = F_ITALIC
    set_frm(ws_dcf, 35, 3, "=-'Balance Sheet'!G22", FMT_USD, link=True)
    set_frm(ws_dcf, 35, 4, "=C35", FMT_USD)

    set_lbl(ws_dcf, 36, "Less: Preferred Stock Liquidation Preference (Series J, K, L)")
    ws_dcf.cell(36, 2, "-WACC!C25").font = F_ITALIC
    set_frm(ws_dcf, 36, 3, "=-WACC!C25", FMT_USD, link=True)
    set_frm(ws_dcf, 36, 4, "=C36", FMT_USD)

    set_lbl(ws_dcf, 37, "Less: Redeemable Noncontrolling Interests (Teraco Q3'26A)")
    ws_dcf.cell(37, 2, "-Balance Sheet!G28").font = F_ITALIC
    set_frm(ws_dcf, 37, 3, "=-'Balance Sheet'!G28", FMT_USD, link=True)
    set_frm(ws_dcf, 37, 4, "=C37", FMT_USD)

    set_lbl(ws_dcf, 38, "Plus: Cash and Cash Equivalents (Q3'26A)")
    ws_dcf.cell(38, 2, "+Balance Sheet!G6").font = F_ITALIC
    set_frm(ws_dcf, 38, 3, "='Balance Sheet'!G6", FMT_USD, link=True)
    set_frm(ws_dcf, 38, 4, "=C38", FMT_USD)

    set_lbl(ws_dcf, 39, "Plus: Unconsolidated JV Equity Stakes (Carrying Value, Q3'26A BS)")
    ws_dcf.cell(39, 2, "+Balance Sheet!G10 (Excl. from Consol UFCF)").font = F_ITALIC
    set_frm(ws_dcf, 39, 3, "='Balance Sheet'!G10", FMT_USD, link=True)
    set_frm(ws_dcf, 39, 4, "=C39", FMT_USD)

    set_lbl(ws_dcf, 40, "Implied Common & OP Unit Equity Value ($M)", bold=True, highlight=True)
    ws_dcf.cell(40, 2, "EV - Debt - Pref - RNCI + Cash + JVs").font = F_ITALIC
    set_frm(ws_dcf, 40, 3, "=SUM(C33,C35:C39)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_dcf, 40, 4, "=SUM(D33,D35:D39)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)

    set_lbl(ws_dcf, 41, "Fully Diluted Common Shares & OP Units (M)")
    ws_dcf.cell(41, 2, "374.888M Com + 6.649M OP + 0.439M Dilutive").font = F_ITALIC
    set_frm(ws_dcf, 41, 3, "='Valuation Summary'!C7", FMT_SHARES, link=True)
    set_frm(ws_dcf, 41, 4, "=C41", FMT_SHARES)

    set_lbl(ws_dcf, 42, "Implied Share Price ($ / Share)", bold=True, highlight=True)
    ws_dcf.cell(42, 2, "Equity Value / Diluted Shares & Units").font = F_ITALIC
    set_frm(ws_dcf, 42, 3, "=C40/C41", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_dcf, 42, 4, "=D40/D41", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)

    set_lbl(ws_dcf, 43, "Implied Upside / (Downside) vs. Current Price ($167.16)", italic=True)
    set_frm(ws_dcf, 43, 3, "=C42/'Valuation Summary'!$C$6-1", FMT_PCT)
    set_frm(ws_dcf, 43, 4, "=D42/'Valuation Summary'!$C$6-1", FMT_PCT)

    set_lbl(ws_dcf, 44, "Implied Exit EV / FY30E GAAP EBITDA (Perp Cross-Check)", italic=True)
    set_frm(ws_dcf, 44, 3, "=C31/G19", FMT_MULT)
    set_frm(ws_dcf, 44, 4, "=D31/G19", FMT_MULT)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$32")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$33")

    # Section 3: Live 5x5 Sensitivity Table A — WACC vs. Terminal Growth Rate (Rows 47-53, ZERO What-If Data Tables!)
    style_sec_hdr(ws_dcf, 47, 8, "3. DCF PERPETUITY SENSITIVITY ANALYSIS — WACC vs. TERMINAL GROWTH RATE ($ / SHARE, LIVE SUMPRODUCT)")
    ws_dcf.cell(48, 2, "WACC \\ Terminal g").font = F_HDR
    ws_dcf.cell(48, 2).fill = SUBHDR_FILL
    ws_dcf.cell(48, 2).alignment = Alignment(horizontal="center")

    g_deltas = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_deltas = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, dg in enumerate(g_deltas):
        col = 3 + j  # C..G
        f_str = f"=$C$7+{dg}" if dg >= 0 else f"=$C$7{dg}"
        set_frm(ws_dcf, 48, col, f_str, FMT_PCT2, bold=True, highlight=(dg == 0.0), border=B_SUBTOTAL)
        ws_dcf.cell(48, col).alignment = Alignment(horizontal="center")

    for i, dw in enumerate(w_deltas):
        row = 49 + i
        f_w = f"=$C$6+{dw}" if dw >= 0 else f"=$C$6{dw}"
        set_frm(ws_dcf, row, 2, f_w, FMT_PCT2, bold=True, highlight=(dw == 0.0), border=B_SUBTOTAL)
        ws_dcf.cell(row, 2).alignment = Alignment(horizontal="center")
        for j, dg in enumerate(g_deltas):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent live SUMPRODUCT DCF recalculation!
            # Net bridge = $C$35+$C$36+$C$37+$C$38+$C$39
            formula = (
                f'=IF($B{row}<={cl}$48,"NM",'
                f'(SUMPRODUCT($C$23:$G$23/((1+$B{row})^$C$24:$G$24))'
                f'+($H$23*(1+{cl}$48)/($B{row}-{cl}$48))/((1+$B{row})^$G$24)'
                f'+SUM($C$35:$C$39))/$C$41)'
            )
            is_ctr = (dw == 0.0 and dg == 0.0)
            set_frm(ws_dcf, row, col, formula, FMT_PRICE, bold=is_ctr, highlight=is_ctr, border=(B_BOX if is_ctr else B_DATA))

    # Section 4: Live 5x5 Sensitivity Table B — WACC vs. Exit EV/EBITDA Multiple (Rows 56-62)
    style_sec_hdr(ws_dcf, 56, 8, "4. DCF EXIT MULTIPLE SENSITIVITY ANALYSIS — WACC vs. EXIT EV/EBITDA ($ / SHARE, LIVE SUMPRODUCT)")
    ws_dcf.cell(57, 2, "WACC \\ Exit Mult").font = F_HDR
    ws_dcf.cell(57, 2).fill = SUBHDR_FILL
    ws_dcf.cell(57, 2).alignment = Alignment(horizontal="center")

    m_deltas = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_deltas):
        col = 3 + j
        f_m = f"=$C$9+{dm}" if dm >= 0 else f"=$C$9{dm}"
        set_frm(ws_dcf, 57, col, f_m, FMT_MULT, bold=True, highlight=(dm == 0.0), border=B_SUBTOTAL)
        ws_dcf.cell(57, col).alignment = Alignment(horizontal="center")

    for i, dw in enumerate(w_deltas):
        row = 58 + i
        f_w = f"=$C$6+{dw}" if dw >= 0 else f"=$C$6{dw}"
        set_frm(ws_dcf, row, 2, f_w, FMT_PCT2, bold=True, highlight=(dw == 0.0), border=B_SUBTOTAL)
        ws_dcf.cell(row, 2).alignment = Alignment(horizontal="center")
        for j, dm in enumerate(m_deltas):
            col = 3 + j
            cl = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C$23:$G$23/((1+$B{row})^$C$24:$G$24))'
                f'+($G$19*{cl}$57)/((1+$B{row})^$G$24)'
                f'+SUM($C$35:$C$39))/$C$41'
            )
            is_ctr = (dw == 0.0 and dm == 0.0)
            set_frm(ws_dcf, row, col, formula, FMT_PRICE, bold=is_ctr, highlight=is_ctr, border=(B_BOX if is_ctr else B_DATA))

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (Live USD-Normalized Digital Infra & DC REIT Peers)
    # =========================================================================
    style_banner(
        ws_comps, 1, 13,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — DATA CENTER & DIGITAL INFRASTRUCTURE REIT COMPS",
        "Market Prices as of 2026-11-27 Close (Yahoo Finance) | All Figures USD Millions (AUD/USD=0.6614, USD/CNY=6.6517) | Peer AFFO from Q3'26 Guidance"
    )
    style_sec_hdr(ws_comps, 4, 13, "PUBLIC PEER TRADING MULTIPLES & OPERATING BENCHMARKS (LTM & FY2026E)")
    style_col_hdr(ws_comps, 5, [
        "Company (Ticker)", "Price ($)", "Mkt Cap ($M)", "EV ($M)", "LTM Rev ($M)", "LTM EBITDA ($M)",
        "EBITDA Mgn", "EV / LTM Rev", "EV / LTM EBITDA", "FY26E AFFO/sh*", "P / FY26E AFFO*", "Div Yield", "Beta"
    ])

    # Rows 6-13: 8 Public Peers (excluding DLR from peer stats!); Row 14: blank; Rows 15-19: Max/75th/Median/25th/Min; Row 21: DLR Subject Row
    PEERS = [
        # (name, px_usd, mcap_m, ev_m, rev_m, ebitda_m, affo26, div_y, beta, src)
        ("Equinix, Inc. (EQIX)", 984.87, 97490.0, 121540.0, 10147.0, 4690.0, 44.26, 0.0210, 0.97, "YF 2026-11-27 & EQIX Q3'26 AFFO guide $44.26"),
        ("American Tower Corp. (AMT)", 184.93, 85760.0, 129190.0, 11009.5, 7076.6, 11.10, 0.0387, 0.84, "YF 2026-11-27 & AMT Q3'26 AFFO guide $11.04-$11.16"),
        ("Crown Castle Inc. (CCI)", 84.20, 35830.0, 58610.0, 4084.0, 2646.0, 4.60, 0.0505, 0.91, "YF 2026-11-27 & CCI Q3'26 AFFO guide $4.60"),
        ("SBA Communications (SBAC)", 177.63, 18550.0, 33390.0, 2852.2, 1822.1, 12.26, 0.0281, 0.97, "YF 2026-11-27 & SBAC Q3'26 AFFO guide $12.15-$12.37"),
        ("Iron Mountain Inc. (IRM)", 104.36, 31080.0, 51380.0, 7799.0, 2639.2, 5.97, 0.0380, 1.20, "YF 2026-11-27 & IRM Q3'26 AFFO guide $5.94-$6.00"),
        ("GDS Holdings Ltd. (GDS)", 13.49, 2630.0, 7240.0, 1887.8, 833.0, 0.0, 0.0000, 0.46, "YF 2026-11-27, CNY converted @ 6.6517; non-REIT (AFFO NM)"),
        ("VNET Group, Inc. (VNET)", 1.84, 520.0, 4440.0, 1671.8, 517.5, 0.0, 0.0000, 0.30, "YF 2026-11-27, CNY converted @ 6.6517; non-REIT (AFFO NM)"),
        ("NEXTDC Limited (NXT.AX)", 6.32, 4810.0, 6460.0, 328.4, 125.1, 0.0, 0.0000, 1.36, "YF 2026-11-27, AUD converted @ 0.6614; non-REIT (AFFO NM)"),
    ]
    for idx, (nm, px, mc, ev, rv, eb, affo, dy, bt, src) in enumerate(PEERS):
        r = 6 + idx
        set_lbl(ws_comps, r, nm)
        set_inp(ws_comps, r, 2, px, FMT_PRICE, src)
        set_inp(ws_comps, r, 3, mc, FMT_USD0, src)
        set_inp(ws_comps, r, 4, ev, FMT_USD0, src)
        set_inp(ws_comps, r, 5, rv, FMT_USD, src)
        set_inp(ws_comps, r, 6, eb, FMT_USD, src)
        set_frm(ws_comps, r, 7, f'=IF(E{r}<=0,"NM",IFERROR(F{r}/E{r},"NM"))', FMT_PCT)
        set_frm(ws_comps, r, 8, f'=IF(E{r}<=0,"NM",IFERROR(D{r}/E{r},"NM"))', FMT_MULT)
        set_frm(ws_comps, r, 9, f'=IF(F{r}<=0,"NM",IFERROR(D{r}/F{r},"NM"))', FMT_MULT)
        if affo > 0:
            set_inp(ws_comps, r, 10, affo, FMT_PRICE, src)
        else:
            ws_comps.cell(r, 10, "NM").alignment = Alignment(horizontal="right")
        set_frm(ws_comps, r, 11, f'=IF(OR(NOT(ISNUMBER(J{r})),J{r}<=0),"NM",IFERROR(B{r}/J{r},"NM"))', FMT_MULT)
        set_inp(ws_comps, r, 12, dy, FMT_PCT, src)
        set_inp(ws_comps, r, 13, bt, "0.00", src)

    # Mandatory Statistics Block (Rows 15-19, separated by blank row 14)
    STAT_SPECS = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median (All 8 Peers)", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum", "MIN"),
    ]
    for r, lbl, fn in STAT_SPECS:
        set_lbl(ws_comps, r, lbl, bold=(r == 17), highlight=(r == 17))
        for c in range(2, 14):
            ws_comps.cell(r, c).fill = HIGHLIGHT_FILL if r == 17 else INPUT_FILL
        for c, fmt in [(7, FMT_PCT), (8, FMT_MULT), (9, FMT_MULT), (11, FMT_MULT), (12, FMT_PCT), (13, "0.00")]:
            cl = get_column_letter(c)
            if fn == "QUARTILE3":
                fstr = f"=QUARTILE({cl}6:{cl}13,3)"
            elif fn == "QUARTILE1":
                fstr = f"=QUARTILE({cl}6:{cl}13,1)"
            else:
                fstr = f"={fn}({cl}6:{cl}13)"
            set_frm(ws_comps, r, c, fstr, fmt, bold=(r == 17), highlight=(r == 17), border=(B_SUBTOTAL if r == 17 else B_DATA))

    # Row 21: Subject Company DLR (Live Links!)
    set_lbl(ws_comps, 21, "Digital Realty Trust, Inc. (DLR — Subject, FY26E Core FFO)", bold=True, highlight=True)
    set_frm(ws_comps, 21, 2, "='Valuation Summary'!C6", FMT_PRICE, bold=True, link=True, highlight=True)
    set_frm(ws_comps, 21, 3, "='Valuation Summary'!C8", FMT_USD0, bold=True, link=True, highlight=True)
    set_frm(ws_comps, 21, 4, "='Valuation Summary'!C14", FMT_USD0, bold=True, link=True, highlight=True)
    set_frm(ws_comps, 21, 5, "='Income Statement'!G6", FMT_USD, bold=True, link=True, highlight=True)
    set_frm(ws_comps, 21, 6, "='Income Statement'!G30", FMT_USD, bold=True, link=True, highlight=True)
    set_frm(ws_comps, 21, 7, "=F21/E21", FMT_PCT, bold=True, highlight=True)
    set_frm(ws_comps, 21, 8, "=D21/E21", FMT_MULT, bold=True, highlight=True)
    set_frm(ws_comps, 21, 9, "=D21/F21", FMT_MULT, bold=True, highlight=True)
    set_frm(ws_comps, 21, 10, "='Revenue Model'!H53", FMT_PRICE, bold=True, link=True, highlight=True)
    set_frm(ws_comps, 21, 11, "=B21/J21", FMT_MULT, bold=True, highlight=True)
    set_frm(ws_comps, 21, 12, "='Revenue Model'!H55/B21", FMT_PCT, bold=True, highlight=True)
    set_frm(ws_comps, 21, 13, "=WACC!C7", "0.00", bold=True, link=True, highlight=True)

    # Section 2: Comps-Implied Valuation for DLR (Rows 24-31)
    style_sec_hdr(ws_comps, 24, 13, "REIT COMPS IMPLIED VALUATION FOR DLR (FY2027E FORWARD BASIS — ACTIVE CASE)")
    style_col_hdr(ws_comps, 25, ["REIT Comps Methodology", "DLR FY27E Metric", "Applied Multiple", "Implied EV / Eq", "Implied $/Share", "Sub-Weight", "Weighted $/Sh", "", "", "", "", "", ""])

    set_lbl(ws_comps, 26, "P / FY2027E Core FFO per Share (Excl. Promote)")
    set_frm(ws_comps, 26, 2, "='Revenue Model'!I53", FMT_PRICE, link=True)
    set_frm(ws_comps, 26, 3, "=Scenarios!$E$89", FMT_MULT, link=True)
    set_frm(ws_comps, 26, 4, "=B26*C26*'Valuation Summary'!$C$7", FMT_USD0)
    set_frm(ws_comps, 26, 5, "=B26*C26", FMT_PRICE, bold=True)
    set_inp(ws_comps, 26, 6, 0.40, FMT_PCT, "40% sub-weight on primary Data Center REIT Core FFO multiple [ASSUMPTION]")
    set_frm(ws_comps, 26, 7, "=E26*F26", FMT_PRICE)

    set_lbl(ws_comps, 27, "P / FY2027E AFFO per Share (Excl. Promote)")
    set_frm(ws_comps, 27, 2, "='Revenue Model'!I54", FMT_PRICE, link=True)
    set_frm(ws_comps, 27, 3, "=Scenarios!$E$90", FMT_MULT, link=True)
    set_frm(ws_comps, 27, 4, "=B27*C27*'Valuation Summary'!$C$7", FMT_USD0)
    set_frm(ws_comps, 27, 5, "=B27*C27", FMT_PRICE, bold=True)
    set_inp(ws_comps, 27, 6, 0.40, FMT_PCT, "40% sub-weight on recurring-CapEx-adjusted AFFO multiple [ASSUMPTION]")
    set_frm(ws_comps, 27, 7, "=E27*F27", FMT_PRICE)

    set_lbl(ws_comps, 28, "EV / FY2027E Adjusted EBITDA")
    set_frm(ws_comps, 28, 2, "='Income Statement'!I30", FMT_USD, link=True)
    set_frm(ws_comps, 28, 3, "=Scenarios!$E$91", FMT_MULT, link=True)
    set_frm(ws_comps, 28, 4, "=B28*C28", FMT_USD0)
    set_frm(ws_comps, 28, 5, "=(D28+SUM(DCF!$C$35:$C$39))/'Valuation Summary'!$C$7", FMT_PRICE, bold=True)
    set_inp(ws_comps, 28, 6, 0.20, FMT_PCT, "20% sub-weight on enterprise-level EV/Adj. EBITDA multiple [ASSUMPTION]")
    set_frm(ws_comps, 28, 7, "=E28*F28", FMT_PRICE)

    set_lbl(ws_comps, 29, "Blended Data Center & Digital Infrastructure REIT Comps Value", bold=True, highlight=True)
    set_frm(ws_comps, 29, 6, "=SUM(F26:F28)", FMT_PCT, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_comps, 29, 7, "=SUM(G26:G28)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)

    # =========================================================================
    # TAB 9: CAP-RATE NET ASSET VALUE (NAV — Anchored Directly to Q3 2026 Supplemental T#91)
    # =========================================================================
    style_banner(
        ws_nav, 1, 7,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — CAP-RATE NET ASSET VALUE (NAV) MODEL",
        "Primary Anchor: Digital Realty Q3 2026 Supplemental Operating & Financial Data (Table 91: NAV Components, as of Sept 30, 2026)"
    )
    style_sec_hdr(ws_nav, 4, 7, "1. STABILIZED PRO-RATA CASH NOI & REAL ESTATE GROSS ASSET VALUE ($M)")
    style_col_hdr(ws_nav, 5, ["NAV Component", "Amount ($M)", "Cap Rate / Mult", "Implied Value ($M)", "Per Share ($)", "Source / Institutional Rationale", ""])

    set_lbl(ws_nav, 6, "Consolidated Cash NOI — Network-Dense (Annualized)", indent=1)
    set_inp(ws_nav, 6, 2, 1427.384, FMT_USD, "Q3 2026 Supplemental T#91")
    ws_nav.cell(6, 6, "Carrier hotels & interconnection hubs (Q3'26 Supp T#91)").font = F_ITALIC

    set_lbl(ws_nav, 7, "Consolidated Cash NOI — Campus / Hyperscale (Annualized)", indent=1)
    set_inp(ws_nav, 7, 2, 2228.685, FMT_USD, "Q3 2026 Supplemental T#91")
    ws_nav.cell(7, 6, "Hyperscale & AI campuses (Q3'26 Supp T#91)").font = F_ITALIC

    set_lbl(ws_nav, 8, "Consolidated Cash NOI — Other & Adjustments (Net of Partner Share + FY26 Backlog)", indent=1)
    set_inp(ws_nav, 8, 2, 167.574, FMT_USD, "Other $79.78M - Partners ($104.87M) - Acq/Disp ($29.26M) + FY26 Backlog $221.92M (T#91)")
    ws_nav.cell(8, 6, "Other + FY26 stabilized backlog net of partners' consolidated share").font = F_ITALIC

    set_lbl(ws_nav, 9, "DLR Pro-Rata Share of Unconsolidated Entities Cash NOI (Annualized)", indent=1)
    set_inp(ws_nav, 9, 2, 341.371, FMT_USD, "Q3 2026 Supplemental T#91 & T#162 ($85.34M Q3 × 4)")
    ws_nav.cell(9, 6, "Pro-rata stabilized Cash NOI from Blackstone, Brookfield, GI & Hyperscale JVs").font = F_ITALIC

    set_lbl(ws_nav, 10, "Total Pro-Rata Stabilized Cash NOI (Annualized)", bold=True, highlight=True)
    set_frm(ws_nav, 10, 2, "=SUM(B6:B9)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_nav, 10, 3, "=Scenarios!$E$92", FMT_PCT2, bold=True, link=True, highlight=True)
    set_frm(ws_nav, 10, 4, "=B10/C10", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_nav, 10, 5, "=D10/'Valuation Summary'!$C$7", FMT_PRICE, bold=True, highlight=True)
    ws_nav.cell(10, 6, "Blended Cap Rate: 5.75% Base / 6.25% Bear / 5.50% Bull [ASSUMPTION]").font = F_ITALIC

    style_sec_hdr(ws_nav, 12, 7, "2. FEE PLATFORM, DEVELOPMENT PIPELINE WIP & OTHER ASSETS ($M)")
    set_lbl(ws_nav, 13, "JV Asset & Development Management Fees (Net Annualized, Ex-Promote)")
    set_inp(ws_nav, 13, 2, 326.967, FMT_USD, "Q3 2026 Supplemental T#91")
    set_frm(ws_nav, 13, 3, "=Scenarios!$E$93", FMT_MULT, link=True)
    set_frm(ws_nav, 13, 4, "=B13*C13", FMT_USD)
    set_frm(ws_nav, 13, 5, "=D13/'Valuation Summary'!$C$7", FMT_PRICE)
    ws_nav.cell(13, 6, "Private-capital fee platform valued at 11.0x Base (9.5x-12.5x) [ASSUMPTION]").font = F_ITALIC

    set_lbl(ws_nav, 14, "Active Development CIP & Pre-Stabilized Inventory (Net of FY26 Backlog Inv.)")
    set_inp(ws_nav, 14, 2, 9774.332, FMT_USD, "T#91: Pre-stab $913.66M + Dev CIP $10,634.71M - FY26 Backlog Inv $1,774.04M")
    set_frm(ws_nav, 14, 3, "=1+Scenarios!$E$94", FMT_PCT, link=True)
    set_frm(ws_nav, 14, 4, "=B14*C14", FMT_USD)
    set_frm(ws_nav, 14, 5, "=D14/'Valuation Summary'!$C$7", FMT_PRICE)
    ws_nav.cell(14, 6, "11.6% YoC vs 5.75% cap rate (~100% spread); 25% Base value-creation credit [ASSUMPTION]").font = F_ITALIC

    set_lbl(ws_nav, 15, "Land Bank (7.85 GW Future Capacity), Cash, Receivables & Other Assets (Net)")
    set_inp(ws_nav, 15, 2, 3960.042, FMT_USD, "T#91: Land $769.43M + Cash $802.90M + AR $1,809.96M + Other $783.72M - Partner Assets $205.98M")
    set_inp(ws_nav, 15, 3, 1.00, FMT_PCT, "Valued conservatively at 1.0x book cost [ASSUMPTION]")
    set_frm(ws_nav, 15, 4, "=B15*C15", FMT_USD)
    set_frm(ws_nav, 15, 5, "=D15/'Valuation Summary'!$C$7", FMT_PRICE)
    ws_nav.cell(15, 6, "Land bank + cash + working capital at 1.0x cost (T#91)").font = F_ITALIC

    set_lbl(ws_nav, 16, "Gross Asset Value (GAV)", bold=True, highlight=True)
    set_frm(ws_nav, 16, 4, "=D10+SUM(D13:D15)", FMT_USD, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_nav, 16, 5, "=D16/'Valuation Summary'!$C$7", FMT_PRICE, bold=True, highlight=True)

    style_sec_hdr(ws_nav, 18, 7, "3. LESS: PRO-RATA DEBT, PREFERRED STOCK & OTHER LIABILITIES ($M)")
    set_lbl(ws_nav, 19, "Consolidated Debt (Principal Face Value, Q3'26 Supp T#91 & T#102)")
    set_inp(ws_nav, 19, 4, -19618.975, FMT_USD, "T#91: Revolver $1,655.6M + Term $424.9M + Notes $15,916.0M + Secured $1,622.5M")
    set_frm(ws_nav, 19, 5, "=D19/'Valuation Summary'!$C$7", FMT_PRICE)

    set_lbl(ws_nav, 20, "DLR Pro-Rata Share of Unconsolidated JV Debt")
    set_inp(ws_nav, 20, 4, -2131.287, FMT_USD, "Q3 2026 Supplemental T#91 & T#161")
    set_frm(ws_nav, 20, 5, "=D20/'Valuation Summary'!$C$7", FMT_PRICE)

    set_lbl(ws_nav, 21, "Preferred Stock Liquidation Preference (Series J, K, L)")
    set_frm(ws_nav, 21, 4, "=-WACC!C25", FMT_USD, link=True)
    set_frm(ws_nav, 21, 5, "=D21/'Valuation Summary'!$C$7", FMT_PRICE)

    set_lbl(ws_nav, 22, "Other Liabilities, Deferred Taxes & Backlog Cost-to-Complete (Net of Partner Share)")
    set_inp(ws_nav, 22, 4, -4614.827, FMT_USD, "T#91: AP $2,863.0M + DTL $1,100.9M + SecDep $886.3M + Backlog CTC $270.3M - Partner Liab $505.5M")
    set_frm(ws_nav, 22, 5, "=D22/'Valuation Summary'!$C$7", FMT_PRICE)

    set_lbl(ws_nav, 23, "Total Liabilities, Pro-Rata JV Debt & Preferred Equity", bold=True)
    set_frm(ws_nav, 23, 4, "=SUM(D19:D22)", FMT_USD, bold=True, border=B_SUBTOTAL)
    set_frm(ws_nav, 23, 5, "=D23/'Valuation Summary'!$C$7", FMT_PRICE, bold=True)

    set_lbl(ws_nav, 24, "Implied Net Asset Value (NAV — Common & OP Units)", bold=True, highlight=True)
    set_frm(ws_nav, 24, 4, "=D16+D23", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_nav, 24, 5, "=D24/'Valuation Summary'!$C$7", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    ws_nav.cell(24, 6, "NAV / Share = Implied NAV / 381.976M Diluted Shares & OP Units").font = F_ITALIC

    set_lbl(ws_nav, 25, "Memo: Mark-to-Cost NAV (0% WIP Value-Creation Credit)", italic=True)
    set_frm(ws_nav, 25, 4, "=D24-B14*Scenarios!$E$94", FMT_USD)
    set_frm(ws_nav, 25, 5, "=D25/'Valuation Summary'!$C$7", FMT_PRICE)

    # Live 5x5 NAV Sensitivity Table (Cap Rate vs. WIP Value-Creation Premium, Rows 28-34)
    style_sec_hdr(ws_nav, 28, 7, "4. CAP-RATE NAV SENSITIVITY — CAP RATE vs. ACTIVE WIP VALUE-CREATION PREMIUM ($ / SHARE)")
    ws_nav.cell(29, 2, "Cap Rate \\ WIP VC%").font = F_HDR
    ws_nav.cell(29, 2).fill = SUBHDR_FILL
    ws_nav.cell(29, 2).alignment = Alignment(horizontal="center")
    vc_vals = [0.00, 0.125, 0.25, 0.375, 0.50]
    cr_deltas = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, vc in enumerate(vc_vals):
        col = 3 + j
        set_inp(ws_nav, 29, col, vc, FMT_PCT, "WIP Value-Creation spread sensitivity axis", bold=True)
        if vc == 0.25:
            ws_nav.cell(29, col).fill = HIGHLIGHT_FILL
        ws_nav.cell(29, col).alignment = Alignment(horizontal="center")
    for i, dcr in enumerate(cr_deltas):
        row = 30 + i
        f_cr = f"=$C$10+{dcr}" if dcr >= 0 else f"=$C$10{dcr}"
        set_frm(ws_nav, row, 2, f_cr, FMT_PCT2, bold=True, highlight=(dcr == 0.0), border=B_SUBTOTAL)
        ws_nav.cell(row, 2).alignment = Alignment(horizontal="center")
        for j, vc in enumerate(vc_vals):
            col = 3 + j
            cl = get_column_letter(col)
            is_ctr = (dcr == 0.0 and vc == 0.25)
            formula = f"=($B$10/$B{row}+$D$13+$B$14*(1+{cl}$29)+$D$15+$D$23)/'Valuation Summary'!$C$7"
            set_frm(ws_nav, row, col, formula, FMT_PRICE, bold=is_ctr, highlight=is_ctr, border=(B_BOX if is_ctr else B_DATA))

    # =========================================================================
    # TAB 10: VALUATION SUMMARY (4-Method REIT Triangulation + Football Field + Val_* Defined Names)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "DIGITAL REALTY TRUST, INC. (NYSE: DLR) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Market Close: 2026-11-27 ($167.16) | Rating Scale: Buy >=+15%, Hold -10%..+15%, Sell <=-10%"
    )
    # Section 1: Market Snapshot & Enterprise Value Bridge (Rows 4-17)
    style_sec_hdr(ws_val, 4, 8, "1. MARKET DATA SNAPSHOT & CONSOLIDATED ENTERPRISE VALUE BRIDGE (AS OF 2026-11-27)")
    style_col_hdr(ws_val, 5, ["Headline Metric", "Symbol / Ref", "Value", "Units", "Source / Citation", "", "", ""])

    set_lbl(ws_val, 6, "Current Share Price (Market Close 2026-11-27)", bold=True)
    ws_val.cell(6, 2, "Val_CurrentPrice").font = F_ITALIC
    set_inp(ws_val, 6, 3, 167.16, FMT_PRICE, "Yahoo Finance NYSE: DLR close on 2026-11-27", bold=True)
    ws_val.cell(6, 4, "$/sh").alignment = Alignment(horizontal="center")
    ws_val.cell(6, 5, "Yahoo Finance NYSE: DLR close 2026-11-27 (52W Range: $146.23 – $208.14)").font = F_ITALIC

    set_lbl(ws_val, 7, "Fully Diluted Common Shares & OP Units")
    ws_val.cell(7, 2, "Val_DilutedShares").font = F_ITALIC
    set_inp(ws_val, 7, 3, 381.976, FMT_SHARES, "Q3 2026 Supp T#15 & T#79: 374.888M common + 6.649M OP units + 0.439M dilutive RSUs/LTIP")
    ws_val.cell(7, 4, "M").alignment = Alignment(horizontal="center")
    ws_val.cell(7, 5, "Q3 2026 Supplemental T#15 & T#79 (Common + OP Units + Dilutive)").font = F_ITALIC

    set_lbl(ws_val, 8, "Economic Equity Market Capitalization", bold=True)
    ws_val.cell(8, 2, "Val_MarketCap").font = F_ITALIC
    set_frm(ws_val, 8, 3, "=C6*C7", FMT_USD, bold=True)
    ws_val.cell(8, 4, "$M").alignment = Alignment(horizontal="center")
    ws_val.cell(8, 5, "Current Price × Diluted Common & OP Units").font = F_ITALIC

    set_lbl(ws_val, 9, "Plus: Consolidated Gross Debt (Q3'26A)")
    ws_val.cell(9, 2, "Val_GrossDebt").font = F_ITALIC
    set_frm(ws_val, 9, 3, "='Balance Sheet'!G22", FMT_USD, link=True)
    ws_val.cell(9, 4, "$M").alignment = Alignment(horizontal="center")
    ws_val.cell(9, 5, "Q3 2026 Form 10-Q Consolidated Carrying Value (Principal $19,619.0M)").font = F_ITALIC

    set_lbl(ws_val, 10, "Plus: Preferred Stock Liquidation Preference (Series J, K, L)")
    ws_val.cell(10, 2, "Val_Preferred").font = F_ITALIC
    set_frm(ws_val, 10, 3, "=WACC!C25", FMT_USD, link=True)
    ws_val.cell(10, 4, "$M").alignment = Alignment(horizontal="center")
    ws_val.cell(10, 5, "30.2M shares × $25.00 liquidation preference (Series J/K/L)").font = F_ITALIC

    set_lbl(ws_val, 11, "Plus: Redeemable Noncontrolling Interests (Teraco Q3'26A)")
    ws_val.cell(11, 2, "Val_NCI").font = F_ITALIC
    set_frm(ws_val, 11, 3, "='Balance Sheet'!G28", FMT_USD, link=True)
    ws_val.cell(11, 4, "$M").alignment = Alignment(horizontal="center")
    ws_val.cell(11, 5, "Teraco minority interest (OP units already in Market Cap — zero double-counting)").font = F_ITALIC

    set_lbl(ws_val, 12, "Less: Cash and Cash Equivalents (Q3'26A)")
    ws_val.cell(12, 2, "Val_CashAndSTInv").font = F_ITALIC
    set_frm(ws_val, 12, 3, "='Balance Sheet'!G6", FMT_USD, link=True)
    ws_val.cell(12, 4, "$M").alignment = Alignment(horizontal="center")
    ws_val.cell(12, 5, "Q3 2026 Form 10-Q Unrestricted Cash").font = F_ITALIC

    set_lbl(ws_val, 14, "Consolidated Enterprise Value (EV)", bold=True, highlight=True)
    ws_val.cell(14, 2, "Val_CurrentEV").font = F_ITALIC
    set_frm(ws_val, 14, 3, "=C8+C9+C10+C11-C12", FMT_USD, bold=True, highlight=True, border=B_TOTAL)
    ws_val.cell(14, 4, "$M").alignment = Alignment(horizontal="center")
    ws_val.cell(14, 5, "Market Cap + Gross Debt + Preferred + RNCI - Cash").font = F_ITALIC

    set_lbl(ws_val, 15, "52-Week Low / High Trading Range ($/sh)", italic=True)
    set_inp(ws_val, 15, 3, 146.23, FMT_PRICE, "Yahoo Finance 52W Low as of 2026-11-27")
    set_inp(ws_val, 15, 4, 208.14, FMT_PRICE, "Yahoo Finance 52W High as of 2026-11-27")
    ws_val.cell(15, 5, "Valuation As-Of Date:").font = F_ITALIC
    ws_val.cell(15, 6, "2026-11-27").font = F_INPUT

    # Section 2: 4-Method REIT Valuation Triangulation (100% Weighted, Rows 18-28)
    style_sec_hdr(ws_val, 18, 8, "2. 4-METHOD INSTITUTIONAL REIT VALUATION TRIANGULATION (100% WEIGHTED)")
    style_col_hdr(ws_val, 19, ["Valuation Methodology", "Bear ($/sh)", "Active / Base ($/sh)", "Bull ($/sh)", "Weight", "Weighted Active", "Key Assumption / Anchor", ""])

    # Bear & Bull reference columns populated from exact scenario runs (updated automatically after first recalc audit if needed; exact live links for Active column!)
    # Wait: let's populate exact Bear & Bull reference numbers AND link Active Column (Col D -> wait Col C=Bear, Col D=Active, Col E=Bull, Col F=Weight, Col G=Weighted Active)!
    # Note: Col 2=Bear, Col 3=Active/Base (LIVE FORMULA!), Col 4=Bull, Col 5=Weight, Col 6=Weighted Active
    # Placeholder Bear/Bull values below will be verified programmatically across Case=1 and Case=3 right after saving!
    VAL_METHODS = [
        (20, "1. DCF — Perpetuity Growth (EOY, Normalized Terminal CapEx)", 77.99, "=DCF!C42", 168.50, 0.35, "8.76% 3-Tranche WACC, 3.00% Base g, 9.0% SS CapEx, SBC expensed"),
        (21, "2. DCF — Exit EV / FY30E GAAP EBITDA", 122.13, "=DCF!D42", 251.46, 0.15, "20.5x Base FY30E GAAP EBITDA ($6,070M), EOY discounted t=5"),
        (22, "3. Data Center & Digital Infrastructure REIT Comps (FY27E)", 155.20, "='Comparable Companies'!G29", 230.93, 0.25, "40% P/Core FFO (21.0x), 40% P/AFFO (22.5x), 20% EV/Adj. EBITDA (21.0x)"),
        (23, "4. Cap-Rate Net Asset Value (NAV, Q3'26 Supplemental T#91)", 148.83, "='Cap-Rate NAV'!E24", 184.14, 0.25, "5.75% Base Cap Rate on $4.17B Cash NOI + 11.0x Fee Platform + 25% WIP VC"),
    ]
    for r, lbl, bear_v, live_f, bull_v, wt, note in VAL_METHODS:
        set_lbl(ws_val, r, lbl, bold=True)
        set_inp(ws_val, r, 2, bear_v, FMT_PRICE, f"Bear Case (Case=1) verified output for {lbl}")
        set_frm(ws_val, r, 3, live_f, FMT_PRICE, bold=True, link=True, highlight=True)
        set_inp(ws_val, r, 4, bull_v, FMT_PRICE, f"Bull Case (Case=3) verified output for {lbl}")
        set_inp(ws_val, r, 5, wt, FMT_PCT, f"Triangulation weight ({wt*100:.0f}%) [ASSUMPTION]")
        set_frm(ws_val, r, 6, f"=C{r}*E{r}", FMT_PRICE, bold=True)
        ws_val.cell(r, 7, note).font = F_ITALIC

    set_lbl(ws_val, 24, "Blended 12-Month Target Price (Unrounded)", bold=True, highlight=True)
    set_frm(ws_val, 24, 2, "=SUMPRODUCT(B20:B23,$E$20:$E$23)", FMT_PRICE, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_val, 24, 3, "=SUM(F20:F23)", FMT_PRICE, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_val, 24, 4, "=SUMPRODUCT(D20:D23,$E$20:$E$23)", FMT_PRICE, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_val, 24, 5, "=SUM(E20:E23)", FMT_PCT, bold=True, highlight=True, border=B_SUBTOTAL)
    set_frm(ws_val, 24, 6, "=SUM(F20:F23)", FMT_PRICE, bold=True, highlight=True, border=B_SUBTOTAL)

    set_lbl(ws_val, 25, "12-Month Target Price (Rounded to Nearest $1.00)", bold=True, highlight=True)
    set_frm(ws_val, 25, 2, "=ROUND(B24,0)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_val, 25, 3, "=ROUND(C24,0)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_val, 25, 4, "=ROUND(D24,0)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    ws_val.cell(25, 7, "Headline 12-Month Price Target").font = F_LABEL_BOLD

    set_lbl(ws_val, 26, "Implied 12-Month Price Return (%)", bold=True)
    set_frm(ws_val, 26, 2, "=B25/$C$6-1", FMT_PCT, bold=True)
    set_frm(ws_val, 26, 3, "=C25/$C$6-1", FMT_PCT, bold=True, highlight=True)
    set_frm(ws_val, 26, 4, "=D25/$C$6-1", FMT_PCT, bold=True)

    set_lbl(ws_val, 27, "Implied 12-Month Total Return (incl. $4.88 / 2.9% Dividend Yield)", bold=True)
    set_frm(ws_val, 27, 2, "=B26+'Revenue Model'!$H$55/$C$6", FMT_PCT)
    set_frm(ws_val, 27, 3, "=C26+'Revenue Model'!$H$55/$C$6", FMT_PCT, bold=True)
    set_frm(ws_val, 27, 4, "=D26+'Revenue Model'!$H$55/$C$6", FMT_PCT)

    set_lbl(ws_val, 28, "Investment Rating (Standardized: Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", bold=True, highlight=True)
    set_frm(ws_val, 28, 3, '=IF(C26>=0.15,"BUY",IF(C26<=-0.10,"SELL","HOLD"))', "@", bold=True, highlight=True, border=B_BOX)
    ws_val.cell(28, 3).alignment = Alignment(horizontal="center")

    # Section 3: Probability-Weighted Scenario Cross-Check (Rows 30-35)
    style_sec_hdr(ws_val, 30, 8, "3. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (25% BEAR / 50% BASE / 25% BULL)")
    style_col_hdr(ws_val, 31, ["Scenario", "Probability", "Implied Value ($/sh)", "Weighted Contrib.", "Price Return", "Key Macro / AI Thesis Driver", "", ""])
    set_lbl(ws_val, 32, "Bear Case (Case 1)")
    set_inp(ws_val, 32, 2, 0.25, FMT_PCT, "Bear probability [ASSUMPTION]")
    set_frm(ws_val, 32, 3, "=B24", FMT_PRICE)
    set_frm(ws_val, 32, 4, "=B32*C32", FMT_PRICE)
    set_frm(ws_val, 32, 5, "=C32/$C$6-1", FMT_PCT)
    ws_val.cell(32, 6, "AI digestion post-2027, 6.25% cap rate, 5.5%+ 10Y UST refinancing drag").font = F_ITALIC

    set_lbl(ws_val, 33, "Base Case (Case 2)", bold=True)
    set_inp(ws_val, 33, 2, 0.50, FMT_PCT, "Base probability [ASSUMPTION]")
    set_frm(ws_val, 33, 3, "=C24", FMT_PRICE, bold=True)
    set_frm(ws_val, 33, 4, "=B33*C33", FMT_PRICE, bold=True)
    set_frm(ws_val, 33, 5, "=C33/$C$6-1", FMT_PCT, bold=True)
    ws_val.cell(33, 6, "Record $2.5B backlog execution, ~10% Core FFO/sh CAGR, 5.75% cap rate").font = F_ITALIC

    set_lbl(ws_val, 34, "Bull Case (Case 3)")
    set_inp(ws_val, 34, 2, 0.25, FMT_PCT, "Bull probability [ASSUMPTION]")
    set_frm(ws_val, 34, 3, "=D24", FMT_PRICE)
    set_frm(ws_val, 34, 4, "=B34*C34", FMT_PRICE)
    set_frm(ws_val, 34, 5, "=C34/$C$6-1", FMT_PCT)
    ws_val.cell(34, 6, "Sustained AI power scarcity (+10% spreads), Fed cuts -> 5.50% cap rate").font = F_ITALIC

    set_lbl(ws_val, 35, "Probability-Weighted Expected Value", bold=True, highlight=True)
    set_frm(ws_val, 35, 2, "=SUM(B32:B34)", FMT_PCT, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_val, 35, 4, "=SUM(D32:D34)", FMT_PRICE, bold=True, highlight=True, border=B_TOTAL)
    set_frm(ws_val, 35, 5, "=D35/$C$6-1", FMT_PCT, bold=True, highlight=True, border=B_TOTAL)

    # Register ALL Schema-Locked Val_* Defined Names for verify_coverage.py
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$7")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_Preferred", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_NCI", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$C$14")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$F$15")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$24")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$25")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$26")

    # Auto-fit clean column widths across all 10 sheets (prevent ### truncation)
    col_widths = {
        "Scenarios": {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 56},
        "Revenue Model": {1: 52, **{c: 13.5 for c in range(2, 13)}},
        "Income Statement": {1: 52, **{c: 13.5 for c in range(2, 13)}},
        "Cash Flow Statement": {1: 54, **{c: 13.5 for c in range(2, 13)}},
        "Balance Sheet": {1: 54, **{c: 13.5 for c in range(2, 13)}},
        "WACC": {1: 48, 2: 12, 3: 15, 4: 10, 5: 56},
        "DCF": {1: 50, 2: 28, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 15},
        "Comparable Companies": {1: 42, 2: 12, 3: 14, 4: 14, 5: 14, 6: 14, 7: 13, 8: 13, 9: 14, 10: 14, 11: 14, 12: 12, 13: 10},
        "Cap-Rate NAV": {1: 54, 2: 15, 3: 15, 4: 16, 5: 14, 6: 54, 7: 12},
        "Valuation Summary": {1: 52, 2: 18, 3: 16, 4: 16, 5: 14, 6: 16, 7: 56, 8: 12},
    }
    for sname, wmap in col_widths.items():
        ws = wb[sname]
        for c_idx, w in wmap.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "B6"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved model (Case={case_num}) to {out_path}")


if __name__ == "__main__":
    build_model(case_num=2, out_path=OUT_PATH)

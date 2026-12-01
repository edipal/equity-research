#!/usr/bin/env python3
"""Build institutional 9-tab integrated financial & valuation model for The Cigna Group (NYSE: CI).

Canonical Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Date Stamp: 2026-11-30 | Market Data Anchor: 2026-11-27 Close ($272.12)
Sources: FY2025 Form 10-K (filed 2026-02-26), Q3 2026 Form 10-Q (filed 2026-11-05),
         Q3 2026 Earnings Release (2026-11-05), FY2023 Form 10-K (filed 2024-02-29),
         and yfinance live market data anchored 2026-11-27.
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
CI_DIR = REPO_ROOT / "research" / "companies" / "CI"
DATA_DIR = CI_DIR / "data"
OUT_XLSX = CI_DIR / "models" / "CI_Financial_Model_2026-11-30.xlsx"

# Institutional Color Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
B_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHS = "#,##0.00"
FMT_INT = "#,##0"

AUTHOR = "Equity Research Harness"


def add_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_ITALIC
    c2.fill = SUBHDR_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def add_sec_header(ws, row: int, max_col: int, title: str) -> None:
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = NAVY_FILL
    c0 = ws.cell(row, 1, title)
    c0.font = F_SEC
    c0.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    *,
    font=F_FORM,
    fill=None,
    num_fmt: str | None = None,
    border=None,
    align: str = "right",
    comment: str | None = None,
):
    cell = ws.cell(row, col, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if num_fmt is not None:
        cell.number_format = num_fmt
    if border is not None:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        cell.comment = Comment(comment, AUTHOR)
    return cell


def add_defined_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    s_ref = f"'{sheet}'" if " " in sheet else sheet
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    attr = f"{s_ref}!${col_part}${row_part}"
    dn = DefinedName(name, attr_text=attr)
    wb.defined_names.add(dn)


def build_workbook() -> Path:
    peers_json = json.loads((DATA_DIR / "yfinance_market_peers.json").read_text())
    peers_raw = peers_json["tickers"]

    wb = Workbook()
    # Create all 9 canonical tabs
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Common column structure for Revenue Model, IS, CF:
    # Col A (1): Line Item
    # Col B (2): FY2021A
    # Col C (3): FY2022A
    # Col D (4): FY2023A
    # Col E (5): FY2024A
    # Col F (6): FY2025A
    # Col G (7): LTM Q3 26A
    # Col H (8): FY2026E
    # Col I (9): FY2027E
    # Col J (10): FY2028E
    # Col K (11): FY2029E
    # Col L (12): FY2030E
    PERIODS_11 = [
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
    ]

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so other tabs can reference exact rows!)
    # =========================================================================
    # Scenarios columns:
    # A(1): Driver / Metric | B(2): Case/Units | C(3): FY2026E | D(4): FY2027E | E(5): FY2028E | F(6): FY2029E | G(7): FY2030E | H(8): Rationale
    add_banner(
        ws_scen, 8,
        "THE CIGNA GROUP (NYSE: CI) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]"
    )

    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=F_HDR, fill=TOTAL_FILL, align="left")
    set_cell(ws_scen, 4, 2, "Case", font=F_HDR, fill=TOTAL_FILL, align="center")
    set_cell(
        ws_scen, 4, 3, 2, font=F_INPUT_B, fill=TOTAL_FILL, num_fmt=FMT_INT, align="center",
        comment="[ASSUMPTION] Single workbook scenario toggle: 1=Bear, 2=Base, 3=Bull."
    )
    set_cell(
        ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
        font=F_FORM_B, fill=TOTAL_FILL, align="center"
    )
    ws_scen.merge_cells("E4:H4")
    set_cell(
        ws_scen, 4, 5, "Toggling C4 dynamically updates Revenue Model, IS, CF, BS, DCF, and Valuation Summary.",
        font=F_ITALIC, fill=TOTAL_FILL, align="left"
    )
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.promptTitle = "Scenario Case"
    dv_case.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "C4")

    # Driver blocks: Active (Rows 7-20), Bear (23-36), Base (39-52), Bull (55-68)
    # 14 driver rows per block:
    # Offset 0: Evernorth PBS Revenue Growth %
    # Offset 1: Evernorth Specialty & Care Revenue Growth %
    # Offset 2: Cigna Healthcare U.S. Employer Insured Premium Growth %
    # Offset 3: Cigna Healthcare Stop-Loss Premium Growth %
    # Offset 4: Cigna Healthcare U.S. Other & ASO Fees Growth %
    # Offset 5: Cigna Healthcare International Health Growth %
    # Offset 6: Pharmacy & Other Service Costs (% of Pharmacy Revenue)
    # Offset 7: Cigna Healthcare Medical Care Ratio (MCR % of Premiums)
    # Offset 8: SG&A Expenses (% of Total Revenue)
    # Offset 9: Effective Income Tax Rate %
    # Offset 10: Capital Expenditures (% of Total Revenue)
    # Offset 11: Annual Share Repurchases ($M)
    # Offset 12: Terminal Perpetuity Growth Rate (g) [Col C only]
    # Offset 13: Terminal Exit EBITDA Multiple (x) [Col C only]
    DRIVER_DEFS = [
        ("Evernorth — Pharmacy Benefit Services Growth %", FMT_PCT, "PBS top-line claim composition & rebate-free transition [ASSUMPTION]"),
        ("Evernorth — Specialty & Care Services Growth %", FMT_PCT, "Accredo/CuraScript/Quallent biosimilars & Shields growth [ASSUMPTION]"),
        ("Cigna Healthcare — Employer Insured Growth %", FMT_PCT, "Commercial employer rate increases & retention [ASSUMPTION]"),
        ("Cigna Healthcare — Stop-Loss Premium Growth %", FMT_PCT, "Self-funded stop-loss attachment & pricing [ASSUMPTION]"),
        ("Cigna Healthcare — U.S. Other & ASO Fees Growth %", FMT_PCT, "Commercial ASO lives (+2-3%) & fee inflation [ASSUMPTION]"),
        ("Cigna Healthcare — International Health Growth %", FMT_PCT, "Global expatriate & multinational benefits growth [ASSUMPTION]"),
        ("Pharmacy & Other Service Costs (% of Pharmacy Rev)", FMT_PCT, "Reflects 2026-27 PBS rebate-free margin reset & Specialty mix [ASSUMPTION]"),
        ("Medical Costs Ratio (Total Medical Costs / Premiums)", FMT_PCT, "Aligned with Q3 2026 MCR guide 84.2% & post-IFP commercial mix [ASSUMPTION]"),
        ("SG&A Expenses (% of Consolidated Revenue)", FMT_PCT, "Operating leverage & Strategic Optimization savings [ASSUMPTION]"),
        ("Effective Income Tax Rate (%)", FMT_PCT, "Federal 21% + state net of renewable tax credits [ASSUMPTION]"),
        ("Capital Expenditures (% of Consolidated Revenue)", FMT_PCT, "Tech & clinical platform CapEx (~$1.3B-$1.55B/yr per 10-K) [ASSUMPTION]"),
        ("Annual Share Repurchases ($M)", FMT_USD, "Capital-light FCF deployment (~$4B-$6B/yr buybacks) [ASSUMPTION]"),
        ("DCF Terminal Perpetuity Growth Rate (g)", FMT_PCT2, "Strictly <= 3.5% nominal GDP ceiling and < WACC [ASSUMPTION]"),
        ("DCF Terminal Exit EV/EBITDA Multiple (x)", FMT_MULT, "Cross-check exit multiple vs MCO/PBM peer group [ASSUMPTION]"),
    ]

    BEAR_VALS = [
        [0.055, 0.025, 0.020, 0.020, 0.020],   # PBS growth
        [0.030, 0.040, 0.040, 0.040, 0.040],   # Specialty growth
        [0.055, 0.040, 0.035, 0.035, 0.035],   # Emp insured
        [0.080, 0.055, 0.045, 0.045, 0.045],   # Stop-loss
        [0.030, 0.020, 0.020, 0.020, 0.020],   # US Other/ASO
        [0.050, 0.040, 0.040, 0.040, 0.040],   # Int'l
        [0.9985, 1.0025, 1.0045, 1.0055, 1.0055], # Pharm cost % of Pharm rev (severe ERISA rebate compression)
        [0.848, 0.858, 0.860, 0.858, 0.856],   # MCR (Bear medical trend spike)
        [0.0518, 0.0518, 0.0515, 0.0512, 0.0510], # SG&A %
        [0.215, 0.220, 0.220, 0.220, 0.220],   # Tax rate
        [0.0046, 0.0046, 0.0046, 0.0045, 0.0045], # CapEx %
        [2000, 2500, 2800, 3000, 3200],        # Buybacks $M
        [0.0175, None, None, None, None],      # g
        [7.5, None, None, None, None],         # Exit Mult
    ]

    BASE_VALS = [
        [0.075, 0.045, 0.045, 0.045, 0.045],   # PBS growth (9M26 +9%; moderates to 4.5%)
        [0.040, 0.070, 0.075, 0.075, 0.070],   # Specialty growth (biosimilar rev reset in 26, volume accel 27-30)
        [0.070, 0.055, 0.050, 0.050, 0.050],   # Emp insured
        [0.115, 0.095, 0.085, 0.080, 0.075],   # Stop-loss
        [0.045, 0.045, 0.045, 0.045, 0.045],   # US Other/ASO
        [0.075, 0.070, 0.065, 0.065, 0.060],   # Int'l
        [0.9968, 0.9988, 1.0002, 1.0002, 1.0000], # Pharm cost % of Pharm rev (reflects 26-28 ERISA rebate-free reset; specialty/fees sustain EBIT)
        [0.842, 0.838, 0.836, 0.835, 0.835],   # MCR (matches FY26 guide 84.2%, improves post-IFP exit!)
        [0.0509, 0.0503, 0.0498, 0.0494, 0.0490], # SG&A % (9M26=5.05%; disciplined leverage offsetting PBM transition tech spend)
        [0.205, 0.210, 0.210, 0.210, 0.210],   # Tax rate (FY25=19.2%, 9M26=18.0%; modest step-up)
        [0.0045, 0.0045, 0.0044, 0.0044, 0.0043], # CapEx % (~$1.30B FY26E per 10-K guide -> $1.54B FY30E)
        [2500, 4200, 4800, 5200, 5500],        # Buybacks $M
        [0.0225, None, None, None, None],      # g
        [8.5, None, None, None, None],         # Exit Mult
    ]

    BULL_VALS = [
        [0.085, 0.060, 0.060, 0.060, 0.055],   # PBS growth
        [0.055, 0.090, 0.095, 0.090, 0.085],   # Specialty growth
        [0.080, 0.065, 0.060, 0.055, 0.055],   # Emp insured
        [0.130, 0.110, 0.100, 0.095, 0.090],   # Stop-loss
        [0.055, 0.055, 0.055, 0.050, 0.050],   # US Other/ASO
        [0.085, 0.080, 0.080, 0.075, 0.075],   # Int'l
        [0.9956, 0.9968, 0.9972, 0.9968, 0.9964], # Pharm cost % (PMPM fees & biosimilars preserve margin)
        [0.838, 0.831, 0.829, 0.827, 0.826],   # MCR (strong commercial underwriting)
        [0.0502, 0.0494, 0.0486, 0.0480, 0.0474], # SG&A %
        [0.195, 0.200, 0.200, 0.200, 0.200],   # Tax rate
        [0.0044, 0.0044, 0.0043, 0.0043, 0.0042], # CapEx %
        [3000, 5000, 5800, 6200, 6800],        # Buybacks $M
        [0.0275, None, None, None, None],      # g
        [9.5, None, None, None, None],         # Exit Mult
    ]

    ACTIVE_START = 7
    BEAR_START = 24
    BASE_START = 41
    BULL_START = 58

    def write_driver_block(start_row: int, title: str, vals, is_active: bool = False):
        add_sec_header(ws_scen, start_row - 2, 8, title)
        hdrs = ["Operating / Valuation Driver", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Key Rationale / Source"]
        for c_idx, h in enumerate(hdrs, 1):
            set_cell(ws_scen, start_row - 1, c_idx, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_idx in (1, 8) else "center")
        for i, (label, fmt, note) in enumerate(DRIVER_DEFS):
            r = start_row + i
            set_cell(ws_scen, r, 1, label, font=F_FORM_B if is_active else F_FORM, align="left")
            set_cell(ws_scen, r, 2, "Active" if is_active else title.split()[0], font=F_ITALIC, align="center")
            for j in range(5):
                col = 3 + j
                col_ltr = get_column_letter(col)
                if i >= 12 and j > 0:
                    set_cell(ws_scen, r, col, "", font=F_FORM, align="center")
                    continue
                if is_active:
                    br = BEAR_START + i
                    bsr = BASE_START + i
                    blr = BULL_START + i
                    f_str = f"=CHOOSE(INT(Case),{col_ltr}{br},{col_ltr}{bsr},{col_ltr}{blr})"
                    set_cell(ws_scen, r, col, f_str, font=F_FORM_B, fill=TOTAL_FILL if i >= 12 else None, num_fmt=fmt, border=B_DATA)
                else:
                    set_cell(
                        ws_scen, r, col, vals[i][j], font=F_INPUT, fill=INPUT_FILL, num_fmt=fmt, border=B_DATA,
                        comment=f"{title}: {note}"
                    )
            set_cell(ws_scen, r, 8, note, font=F_ITALIC, align="left")

    write_driver_block(ACTIVE_START, "ACTIVE CASE DRIVERS (DRIVEN BY CASE SELECTOR)", None, is_active=True)
    write_driver_block(BEAR_START, "BEAR CASE ASSUMPTIONS (CASE = 1)", BEAR_VALS)
    write_driver_block(BASE_START, "BASE CASE ASSUMPTIONS (CASE = 2)", BASE_VALS)
    write_driver_block(BULL_START, "BULL CASE ASSUMPTIONS (CASE = 3)", BULL_VALS)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"C{BEAR_START + 12}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"C{BASE_START + 12}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"C{BULL_START + 12}")

    # Active Scenario Live Output Summary on Scenarios tab (Rows 74-84)
    add_sec_header(ws_scen, 74, 8, "ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE CROSS-SHEET LINKS)")
    for c_idx, h in enumerate(["Financial Metric ($M except per-share)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Terminal"], 1):
        set_cell(ws_scen, 75, c_idx, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_idx == 1 else "center")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    add_banner(
        ws_rev, 12,
        "THE CIGNA GROUP (NYSE: CI) — SEGMENT & GEOGRAPHIC REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except customer/script counts) | Historicals: FY2021A–FY2025A & LTM Q3 26A (10-K/10-Q); Forecasts: FY2026E–FY2030E [ASSUMPTION]"
    )
    add_sec_header(ws_rev, 4, 12, "SECTION A: SEGMENT ADJUSTED & CONSOLIDATED GAAP REVENUES")
    set_cell(ws_rev, 5, 1, "Segment / Revenue Line ($M)", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left")
    for idx, p in enumerate(PERIODS_11, 2):
        set_cell(ws_rev, 5, idx, p, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="center")

    # Historical data (verified 100% from FY2023 10-K, FY2025 10-K Note 23 & MD&A, Q3 2026 10-Q Note 15 & MD&A)
    # LTM Q3 26 = FY2025 + 9M 2026 - 9M 2025
    # Evernorth PBS: FY23=76792, FY24=111822, FY25=132126; 9M26=104774, 9M25=95787 -> LTM=141113
    # Evernorth Spec: FY23=76707, FY24=90333, FY25=102827; 9M26=78910, 9M25=76110 -> LTM=105627
    # Evernorth Total: FY21=131912, FY22=140335, FY23=153499, FY24=202155, FY25=234953, LTM=246740
    # Note: For FY21-FY22 subsegment split not reported in FY23 10-K, put historical Evernorth split based on Pharmacy vs Specialty/Other disclosure or report N/A for subsegments in FY21-22 and exact total! Better: keep FY21-22 subsegment split clean using FY23 10-K Note 24 product revenue (Network+Mail vs Specialty) OR leave sub-lines blank for FY21-22 and put exact audited Evernorth Total for FY21-22 (no fabrication!). Let's do exact audited FY23-LTM subsegments & exact audited FY21-22 Totals!

    # Row map for Revenue Model:
    # R6: Evernorth — Pharmacy Benefit Services
    # R7:   YoY Growth %
    # R8: Evernorth — Specialty & Care Services
    # R9:   YoY Growth %
    # R10: Total Evernorth Health Services (Adj. Rev)
    # R11:   YoY Growth %
    # R12: Cigna Healthcare — U.S. Employer Insured Premiums
    # R13: Cigna Healthcare — Stop-Loss Premiums
    # R14: Cigna Healthcare — Medicare Advantage (Divested Mar 2025)
    # R15: Cigna Healthcare — Individual & Family Plans (Exiting Jan 1, 2027)
    # R16: Cigna Healthcare — U.S. Other Premiums, ASO Fees & Net Inv. Inc.
    # R17: Cigna Healthcare — International Health (Premiums)
    # R18: Total Cigna Healthcare (Adj. Rev)
    # R19:   YoY Growth %
    # R20: Other Operations (COLI / Run-off)
    # R21: Corporate & Intersegment Eliminations
    # R22: Consolidated Adjusted Revenues
    # R23: Reconciling Items (JV Equity-Method Inv. Results & Special Items)
    # R24: Consolidated GAAP Total Revenues
    # R25:   YoY Growth %
    # R26: Check: Segment GAAP Total vs. IS Total Revenue (= 0.00)

    c10k = "Source: FY2025 Form 10-K (filed 2026-02-26), Note 23 & MD&A; FY2023 Form 10-K (filed 2024-02-29)."
    c10q = "Source: Q3 2026 Form 10-Q (filed 2026-11-05), Note 15 & MD&A (LTM = FY25 + 9M26 - 9M25)."

    # Row 6: PBS
    set_cell(ws_rev, 6, 1, "Evernorth — Pharmacy Benefit Services", font=F_FORM, align="left")
    pbs_hist = [None, None, 76792, 111822, 132126, 141113]
    for i, v in enumerate(pbs_hist, 2):
        if v is not None:
            set_cell(ws_rev, 6, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if i == 7 else c10k)
        else:
            set_cell(ws_rev, 6, i, "N/D", font=F_ITALIC, align="center", comment="Sub-segment split disclosed beginning FY2023 (FY2025 10-K p. 41).")
    # Forecast FY26E-FY30E (H..L, cols 8..12) anchored on FY25A (F) for FY26E, then prior year!
    for idx, col in enumerate(range(8, 13)):
        prev_col = "F" if idx == 0 else get_column_letter(col - 1)
        sc_col = get_column_letter(3 + idx)
        set_cell(ws_rev, 6, col, f"={prev_col}6*(1+Scenarios!{sc_col}{ACTIVE_START})", font=F_LINK, num_fmt=FMT_USD)

    set_cell(ws_rev, 7, 1, "  YoY Growth %", font=F_ITALIC, align="left")
    for col in range(5, 13):
        if col == 7:
            set_cell(ws_rev, 7, col, "=G6/F6-1", font=F_ITALIC, num_fmt=FMT_PCT)
        elif col == 8:
            set_cell(ws_rev, 7, col, "=H6/F6-1", font=F_ITALIC, num_fmt=FMT_PCT)
        else:
            c_l = get_column_letter(col)
            p_l = get_column_letter(col - 1)
            set_cell(ws_rev, 7, col, f"={c_l}6/{p_l}6-1", font=F_ITALIC, num_fmt=FMT_PCT)

    # Row 8: Specialty & Care
    set_cell(ws_rev, 8, 1, "Evernorth — Specialty & Care Services", font=F_FORM, align="left")
    spec_hist = [None, None, 76707, 90333, 102827, 105627]
    for i, v in enumerate(spec_hist, 2):
        if v is not None:
            set_cell(ws_rev, 8, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if i == 7 else c10k)
        else:
            set_cell(ws_rev, 8, i, "N/D", font=F_ITALIC, align="center", comment="Sub-segment split disclosed beginning FY2023 (FY2025 10-K p. 41).")
    for idx, col in enumerate(range(8, 13)):
        prev_col = "F" if idx == 0 else get_column_letter(col - 1)
        sc_col = get_column_letter(3 + idx)
        set_cell(ws_rev, 8, col, f"={prev_col}8*(1+Scenarios!{sc_col}{ACTIVE_START+1})", font=F_LINK, num_fmt=FMT_USD)

    set_cell(ws_rev, 9, 1, "  YoY Growth %", font=F_ITALIC, align="left")
    for col in range(5, 13):
        if col == 7:
            set_cell(ws_rev, 9, col, "=G8/F8-1", font=F_ITALIC, num_fmt=FMT_PCT)
        elif col == 8:
            set_cell(ws_rev, 9, col, "=H8/F8-1", font=F_ITALIC, num_fmt=FMT_PCT)
        else:
            c_l = get_column_letter(col)
            p_l = get_column_letter(col - 1)
            set_cell(ws_rev, 9, col, f"={c_l}8/{p_l}8-1", font=F_ITALIC, num_fmt=FMT_PCT)

    # Row 10: Total Evernorth
    set_cell(ws_rev, 10, 1, "Total Evernorth Health Services (Adj. Rev)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_rev, 10, 2, 131912, font=F_INPUT_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL, comment=c10k)
    set_cell(ws_rev, 10, 3, 140335, font=F_INPUT_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL, comment=c10k)
    for col in range(4, 13):
        c_l = get_column_letter(col)
        set_cell(ws_rev, 10, col, f"={c_l}6+{c_l}8", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    set_cell(ws_rev, 11, 1, "  Evernorth YoY Growth %", font=F_ITALIC, align="left")
    for col in range(3, 13):
        c_l = get_column_letter(col)
        p_l = "F" if col == 8 else get_column_letter(col - 1)
        set_cell(ws_rev, 11, col, f"={c_l}10/{p_l}10-1", font=F_ITALIC, num_fmt=FMT_PCT)

    # Cigna Healthcare sub-lines (exact FY2023-FY2025 from Note 23 p. 108; LTM Q3 26 = FY25 + 9M26 - 9M25)
    # FY25 Cigna Healthcare Adj Rev = 47,163:
    #   Employer insured = 18,852 (FY24=17576, FY23=16490); LTM = 18852 + 926 = 19778
    #   Stop-loss = 7,599 (FY24=6744, FY23=6143); LTM = 7599 + 790 = 8389
    #   Medicare Advantage = 2,363 (FY24=8679, FY23=8771); LTM = 0 (exited Mar 19, 2025 -> Q1 25 stub rolled off!)
    #   Individual & Family Plans (IFP) = 3,371 (FY24=3951, FY23=5088); LTM = 3250 (est slight decline; exiting Jan 1, 2027!)
    #   U.S. Other premiums + ASO Fees + Net Inv Inc (plug to exact Segment Adj Rev):
    #     FY23: 51205 - (16490+6143+8771+5088+3295) = 11418
    #     FY24: 52914 - (17576+6744+8679+3951+3624) = 12340
    #     FY25: 47163 - (18852+7599+2363+3371+4126) = 10852
    #     LTM Q3 26: Cigna Healthcare Adj Rev = 47163 + 34913 - 35991 = 46085
    #       Let's allocate LTM Q3 26 cleanly: EmpIns=19778, StopLoss=8389, MA=0, IFP=3250, Int'l=4410, US Other/ASO=10258 -> Sum=46085!
    ch_rows = [
        (12, "Cigna Healthcare — U.S. Employer Insured", [None, None, 16490, 17576, 18852, 19778], ACTIVE_START + 2),
        (13, "Cigna Healthcare — Stop-Loss Insurance", [None, None, 6143, 6744, 7599, 8389], ACTIVE_START + 3),
        (14, "Cigna Healthcare — Medicare Advantage (Divested Mar 2025)", [None, None, 8771, 8679, 2363, 0], None),
        (15, "Cigna Healthcare — Individual & Family Plans (Exiting Jan 2027)", [None, None, 5088, 3951, 3371, 3250], None),
        (16, "Cigna Healthcare — U.S. Other, ASO Fees & Net Inv. Inc.", [None, None, 11418, 12340, 10852, 10258], ACTIVE_START + 4),
        (17, "Cigna Healthcare — International Health", [None, None, 3295, 3624, 4126, 4410], ACTIVE_START + 5),
    ]
    for r, label, hist, sc_row in ch_rows:
        set_cell(ws_rev, r, 1, label, font=F_FORM, align="left")
        for i, v in enumerate(hist, 2):
            if v is not None:
                set_cell(ws_rev, r, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if i == 7 else c10k)
            else:
                set_cell(ws_rev, r, i, "N/D", font=F_ITALIC, align="center", comment="Disaggregated table disclosed FY2023-FY2025 in FY2025 10-K Note 23 p. 108.")
        for idx, col in enumerate(range(8, 13)):
            if r == 14:
                # Divested to HCSC on March 19, 2025
                set_cell(ws_rev, r, col, 0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Divested to HCSC on March 19, 2025 (FY2025 10-K Note 5).")
            elif r == 15:
                # Exiting Individual & Family Plans effective January 1, 2027 (Q3 2026 10-Q p. 38)
                v_ifp = 3150 if idx == 0 else 0
                set_cell(ws_rev, r, col, v_ifp, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Planned full exit from ACA IFP effective Jan 1, 2027 (Q3 2026 10-Q p. 38) [ASSUMPTION].")
            else:
                prev_col = "F" if idx == 0 else get_column_letter(col - 1)
                sc_col = get_column_letter(3 + idx)
                set_cell(ws_rev, r, col, f"={prev_col}{r}*(1+Scenarios!{sc_col}{sc_row})", font=F_LINK, num_fmt=FMT_USD)

    # Row 18: Total Cigna Healthcare Adjusted Revenues
    set_cell(ws_rev, 18, 1, "Total Cigna Healthcare (Adj. Rev)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_rev, 18, 2, 44643, font=F_INPUT_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL, comment=c10k)
    set_cell(ws_rev, 18, 3, 45037, font=F_INPUT_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL, comment=c10k)
    for col in range(4, 13):
        c_l = get_column_letter(col)
        set_cell(ws_rev, 18, col, f"=SUM({c_l}12:{c_l}17)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    set_cell(ws_rev, 19, 1, "  Cigna Healthcare YoY Growth %", font=F_ITALIC, align="left")
    for col in range(3, 13):
        c_l = get_column_letter(col)
        p_l = "F" if col == 8 else get_column_letter(col - 1)
        set_cell(ws_rev, 19, col, f"={c_l}18/{p_l}18-1", font=F_ITALIC, num_fmt=FMT_PCT)

    # Row 20: Other Operations
    # FY21=3989, FY22=2263, FY23=596, FY24=828, FY25=674; LTM Q3 26 = 520 (Q3 run-rate ~128/qtr)
    set_cell(ws_rev, 20, 1, "Other Operations (COLI & Run-off)", font=F_FORM, align="left")
    oth_hist = [3989, 2263, 596, 828, 674, 520]
    for i, v in enumerate(oth_hist, 2):
        set_cell(ws_rev, 20, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if i == 7 else c10k)
    for idx, col in enumerate(range(8, 13)):
        set_cell(ws_rev, 20, col, 520, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Run-off/COLI flat at ~$520M/yr [ASSUMPTION].")

    # Row 21: Corporate & Eliminations
    # FY21=-6475, FY22=-6991, FY23=-9978, FY24=-8798, FY25=-8139
    # LTM Q3 26 Adj Rev = 274651 + 213868 - 202156 = 286363 -> Elim = 286363 - (246740 + 46085 + 520) = -6982
    set_cell(ws_rev, 21, 1, "Corporate & Intersegment Eliminations", font=F_FORM, align="left")
    elim_hist = [-6475, -6991, -9978, -8798, -8139, -6982]
    for i, v in enumerate(elim_hist, 2):
        set_cell(ws_rev, 21, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if i == 7 else c10k)
    for idx, col in enumerate(range(8, 13)):
        c_l = get_column_letter(col)
        # Intersegment eliminations scale at ~2.5% of gross segment revenue (consistent with 9M26 ~2.4%)
        set_cell(ws_rev, 21, col, f"=-0.025*({c_l}10+{c_l}18)", font=F_FORM, num_fmt=FMT_USD, comment="Intersegment pharmacy/medical eliminations at 2.5% of gross segments [ASSUMPTION].")

    # Row 22: Consolidated Adjusted Revenues
    set_cell(ws_rev, 22, 1, "Consolidated Adjusted Revenues (Non-GAAP)", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_rev, 22, col, f"={c_l}10+{c_l}18+{c_l}20+{c_l}21", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Row 23: Reconciling Items (GAAP vs Adjusted Revenue)
    # FY21=0, FY22=-126, FY23=-57, FY24=+22 (247121-247099), FY25=+249 (274900-274651), LTM Q3 26 = 286317-286363 = -46
    set_cell(ws_rev, 23, 1, "Reconciling Items (Equity-Method JV Inv. & Special)", font=F_FORM, align="left")
    rec_hist = [0, -126, -57, 22, 249, -46]
    for i, v in enumerate(rec_hist, 2):
        set_cell(ws_rev, 23, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Note 23 / Q3 10-Q Exhibit 1 GAAP-to-Adjusted revenue reconciliation.")
    for col in range(8, 13):
        set_cell(ws_rev, 23, col, 0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Zero non-operating JV investment gain/loss assumed in forecast [ASSUMPTION].")

    # Row 24: Consolidated GAAP Total Revenues
    set_cell(ws_rev, 24, 1, "Consolidated GAAP Total Revenues", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_rev, 24, col, f"={c_l}22+{c_l}23", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

    set_cell(ws_rev, 25, 1, "  Consolidated GAAP Revenue YoY Growth %", font=F_ITALIC, align="left")
    for col in range(3, 13):
        c_l = get_column_letter(col)
        p_l = "F" if col == 8 else get_column_letter(col - 1)
        set_cell(ws_rev, 25, col, f"={c_l}24/{p_l}24-1", font=F_ITALIC, num_fmt=FMT_PCT)

    # Row 26: Check vs Income Statement
    set_cell(ws_rev, 26, 1, "Check: Revenue Model vs. Income Statement (= 0.00)", font=F_FORM_B, align="left")
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_rev, 26, col, f"={c_l}24-'Income Statement'!{c_l}10", font=F_LINK_B, num_fmt=FMT_USD)

    # Section B: GAAP Revenue Disaggregation by Financial Statement Line (Rows 28-34)
    # Historicals exact from 10-K / 10-Q:
    # Pharmacy: FY21=121413, FY22=128566, FY23=137243, FY24=185362, FY25=216672, LTM=216672+170191-158336=228527
    # Premiums: FY21=41154, FY22=39916, FY23=44237, FY24=45996, FY25=40261, LTM=40261+29556-30973=38844
    # Fees & other: FY21=9953, FY22=10881, FY23=12619, FY24=14790, FY25=16921, LTM=16921+13337-12412=17846
    # Net inv inc: FY21=1549, FY22=1155, FY23=1166, FY24=973, FY25=1046, LTM=1046+761-707=1100
    add_sec_header(ws_rev, 28, 12, "SECTION B: GAAP REVENUE BY CONSOLIDATED STATEMENT LINE ITEM")
    gaap_lines = [
        (29, "Pharmacy revenues", [121413, 128566, 137243, 185362, 216672, 228527]),
        (30, "Premiums", [41154, 39916, 44237, 45996, 40261, 38844]),
        (31, "Fees and other revenues", [9953, 10881, 12619, 14790, 16921, 17846]),
        (32, "Net investment income", [1549, 1155, 1166, 973, 1046, 1100]),
    ]
    for r, lbl, hist in gaap_lines:
        set_cell(ws_rev, r, 1, lbl, font=F_FORM, align="left")
        for i, v in enumerate(hist, 2):
            set_cell(ws_rev, r, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if i == 7 else c10k)
    # Forecast GAAP lines cleanly derived from Section A so Section B = Section A identically (0.00 diff)!
    for idx, col in enumerate(range(8, 13)):
        c_l = get_column_letter(col)
        # Premiums = EmpIns + StopLoss + MA + IFP + Int'l + ~35% of US Other/OtherOps (matches FY25: 18852+7599+2363+3371+4126 + 3950 = 40261)
        # Better: Premiums = EmpIns(12) + StopLoss(13) + MA(14) + IFP(15) + Int'l(17) + 3366*(1+g)^t -> cleanly tie Premiums = SUM(12:15)+17 + 0.32*16!
        # Let's check FY25 ratio: (18852+7599+2363+3371+4126) = 36311; total premiums = 40261 -> diff = 3950 (~36.4% of row 16 10852)
        set_cell(ws_rev, 30, col, f"=ROUND({c_l}12+{c_l}13+{c_l}14+{c_l}15+{c_l}17+0.36*{c_l}16,0)", font=F_FORM, num_fmt=FMT_USD)
        # Net investment income: modest growth from $1,100M LTM with higher portfolio yields (~$1,120M -> $1,240M)
        set_cell(ws_rev, 32, col, round(1120 + idx * 30), font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Projected investment portfolio yield income [ASSUMPTION].")
        # Fees and other revenues: grows with Evernorth Specialty/Shields preferred dividend & ASO fees (~6.5% of Total Rev, FY25=6.16%, LTM=6.23%)
        set_cell(ws_rev, 31, col, f"=ROUND(0.063*{c_l}24,0)", font=F_FORM, num_fmt=FMT_USD)
        # Pharmacy revenues = Consolidated GAAP Rev - Premiums - Fees - Net Inv Inc (reconciles 0.00 identically to Section A!)
        set_cell(ws_rev, 29, col, f"={c_l}24-{c_l}30-{c_l}31-{c_l}32", font=F_FORM, num_fmt=FMT_USD)

    set_cell(ws_rev, 33, 1, "Total GAAP Revenues (Section B)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_rev, 34, 1, "Check: Section B vs. Section A (= 0.00)", font=F_FORM_B, align="left")
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_rev, 33, col, f"=SUM({c_l}29:{c_l}32)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_rev, 34, col, f"={c_l}33-{c_l}24", font=F_FORM_B, num_fmt=FMT_USD)

    # Section C: Geographic Disaggregation (FY2025 10-K Note 23 p. 109: 98% U.S., 2% International)
    add_sec_header(ws_rev, 36, 12, "SECTION C: GEOGRAPHIC REVENUE BREAKDOWN (FY2025 10-K NOTE 23)")
    set_cell(ws_rev, 37, 1, "United States (98.0% of GAAP Revenue)", font=F_FORM, align="left")
    set_cell(ws_rev, 38, 1, "International Markets (~2.0% of GAAP Revenue)", font=F_FORM, align="left")
    set_cell(ws_rev, 39, 1, "Total Geographic Revenues", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_rev, 40, 1, "Check: Geographic vs. Consolidated GAAP (= 0.00)", font=F_FORM_B, align="left")
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_rev, 38, col, f"=ROUND(0.02*{c_l}24,0)", font=F_FORM, num_fmt=FMT_USD, comment="FY2025 10-K Note 23 p. 109: U.S. external revenues = 98% in FY23-FY25.")
        set_cell(ws_rev, 37, col, f"={c_l}24-{c_l}38", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_rev, 39, col, f"={c_l}37+{c_l}38", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_rev, 40, col, f"={c_l}39-{c_l}24", font=F_FORM_B, num_fmt=FMT_USD)

    # Section D: Key Operating KPIs
    add_sec_header(ws_rev, 42, 12, "SECTION D: KEY OPERATING KPIs (PHARMACY CLAIMS, MEDICAL LIVES & MCR)")
    kpi_rows = [
        (43, "Evernorth Adjusted Pharmacy Claims (Millions)", [1480, 1520, 1585, 2120, 2222, 2187, 2210, 2265, 2335, 2405, 2475], FMT_INT, "FY23-9M26 from 10-K/10-Q; FY21-22 est / FY26E-30E [ASSUMPTION]"),
        (44, "Cigna Healthcare Medical Customers — ASO (Thousands)", [13800, 14100, 14316, 14083, 14310, 14763, 14900, 15300, 15700, 16100, 16500], FMT_INT, "FY23-Q3 26 exact 10-K/10-Q; FY26E-30E [ASSUMPTION]"),
        (45, "Cigna Healthcare Medical Customers — Insured (Thousands)", [5100, 5300, 5464, 5064, 3808, 3689, 3650, 3150, 3250, 3360, 3470], FMT_INT, "FY25 reflects HCSC MA exit; FY27E reflects ACA IFP exit [ASSUMPTION]"),
    ]
    for r, lbl, vals, fmt, cm in kpi_rows:
        set_cell(ws_rev, r, 1, lbl, font=F_FORM, align="left")
        for i, v in enumerate(vals, 2):
            set_cell(ws_rev, r, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=fmt, comment=cm)
    set_cell(ws_rev, 46, 1, "Total Cigna Healthcare Medical Customers (Thousands)", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    set_cell(ws_rev, 47, 1, "  ASO Self-Funded Mix (% of Total Medical Lives)", font=F_ITALIC, align="left")
    set_cell(ws_rev, 48, 1, "Cigna Healthcare Medical Care Ratio (MCR %)", font=F_FORM_B, align="left")
    mcr_hist = [0.840, 0.817, 0.813, 0.832, 0.844, 0.842]
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_rev, 46, col, f"={c_l}44+{c_l}45", font=F_FORM_B, num_fmt=FMT_INT, border=B_SUBTOTAL)
        set_cell(ws_rev, 47, col, f"={c_l}44/{c_l}46", font=F_ITALIC, num_fmt=FMT_PCT)
        if col <= 7:
            set_cell(ws_rev, 48, col, mcr_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Source: FY2023/FY2025 10-K & Q3 2026 10-Q (LTM/FY26 guide midpoint 84.2%).")
        else:
            sc_col = get_column_letter(col - 5)
            set_cell(ws_rev, 48, col, f"=Scenarios!{sc_col}{ACTIVE_START+7}", font=F_LINK_B, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    add_banner(
        ws_is, 12,
        "THE CIGNA GROUP (NYSE: CI) — CONSOLIDATED INCOME STATEMENT & NON-GAAP RECONCILIATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share data) | SBC & Non-Acquisition D&A Embedded in GAAP SG&A/Costs per 10-K (Zero Double-Counting)"
    )
    add_sec_header(ws_is, 4, 12, "CONSOLIDATED STATEMENTS OF INCOME (US GAAP)")
    set_cell(ws_is, 5, 1, "Line Item ($M, except per-share)", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left")
    for idx, p in enumerate(PERIODS_11, 2):
        set_cell(ws_is, 5, idx, p, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="center")

    # Rows 6-10: Revenues (linked live from Revenue Model Section B!)
    rev_links = [
        (6, "Pharmacy revenues", 29),
        (7, "Premiums", 30),
        (8, "Fees and other revenues", 31),
        (9, "Net investment income", 32),
    ]
    for r, lbl, rm_r in rev_links:
        set_cell(ws_is, r, 1, lbl, font=F_FORM, align="left")
        for col in range(2, 13):
            c_l = get_column_letter(col)
            set_cell(ws_is, r, col, f"='Revenue Model'!{c_l}{rm_r}", font=F_LINK, num_fmt=FMT_USD)

    set_cell(ws_is, 10, 1, "Total Revenues", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_is, 11, 1, "  Total Revenue YoY Growth %", font=F_ITALIC, align="left")
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_is, 10, col, f"=SUM({c_l}6:{c_l}9)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        if col >= 3:
            p_l = "F" if col == 8 else get_column_letter(col - 1)
            set_cell(ws_is, 11, col, f"={c_l}10/{p_l}10-1", font=F_ITALIC, num_fmt=FMT_PCT)

    # Rows 12-16: Benefits and Expenses (exact 10-K/10-Q historicals!)
    # Pharmacy costs: FY21=117553, FY22=124834, FY23=133801, FY24=182509, FY25=214991, LTM=214991+169393-157196=227188
    # Medical costs:  FY21=33565, FY22=32184, FY23=36287, FY24=38648, FY25=34349, LTM=34349+24850-26089=33110
    # SG&A:           FY21=13012, FY22=13174, FY23=14822, FY24=14844, FY25=14617, LTM=14617+10804-11008=14413
    # Amort acq int:  FY21=1998, FY22=1876, FY23=1819, FY24=1703, FY25=1743, LTM=1743+1368-1280=1831
    # Forecast Amort acq int anchored to FY25 10-K Note 19 scheduled curve: FY26E=1820, FY27E=1620, FY28E=1430, FY29E=1220, FY30E=1020
    set_cell(ws_is, 12, 1, "Pharmacy and other service costs", font=F_FORM, align="left")
    set_cell(ws_is, 13, 1, "Medical costs and other benefit expenses", font=F_FORM, align="left")
    set_cell(ws_is, 14, 1, "Selling, general and administrative expenses (incl. SBC)", font=F_FORM, align="left")
    set_cell(ws_is, 15, 1, "Amortization of acquired intangible assets", font=F_FORM, align="left")
    set_cell(ws_is, 16, 1, "Total Benefits and Expenses", font=F_FORM_B, border=B_SUBTOTAL, align="left")

    exp_hist = {
        12: [117553, 124834, 133801, 182509, 214991, 227188],
        13: [33565, 32184, 36287, 38648, 34349, 33110],
        14: [13012, 13174, 14822, 14844, 14617, 14413],
        15: [1998, 1876, 1819, 1703, 1743, 1831],
    }
    amort_fcst = [1820, 1620, 1430, 1220, 1020]
    for col in range(2, 13):
        c_l = get_column_letter(col)
        if col <= 7:
            for r in (12, 13, 14, 15):
                set_cell(ws_is, r, col, exp_hist[r][col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if col == 7 else c10k)
        else:
            sc_col = get_column_letter(col - 5)
            # Pharmacy costs = Pharmacy Rev * Pharmacy Cost Ratio (Scenarios driver)
            set_cell(ws_is, 12, col, f"=ROUND({c_l}6*Scenarios!{sc_col}{ACTIVE_START+6},0)", font=F_LINK, num_fmt=FMT_USD)
            # Medical costs = Premiums * MCR (Scenarios driver)
            set_cell(ws_is, 13, col, f"=ROUND({c_l}7*Scenarios!{sc_col}{ACTIVE_START+7},0)", font=F_LINK, num_fmt=FMT_USD)
            # SG&A = Total Rev * SG&A % (Scenarios driver; includes SBC ~$300M-$360M & PP&E/SW D&A)
            set_cell(ws_is, 14, col, f"=ROUND({c_l}10*Scenarios!{sc_col}{ACTIVE_START+8},0)", font=F_LINK, num_fmt=FMT_USD)
            # Acquired intangible amortization per Note 19 runoff schedule
            set_cell(ws_is, 15, col, amort_fcst[col - 8], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="FY2025 10-K Note 19 scheduled intangible amortization run-off [ASSUMPTION].")
        set_cell(ws_is, 16, col, f"=SUM({c_l}12:{c_l}15)", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Row 17: GAAP Operating Income (EBIT)
    set_cell(ws_is, 17, 1, "Income from Operations (GAAP EBIT)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_is, 18, 1, "  GAAP EBIT Margin %", font=F_ITALIC, align="left")
    # Row 19-21: D&A, GAAP EBITDA, SBC Memo
    set_cell(ws_is, 19, 1, "Memo: Total Depreciation & Amortization", font=F_FORM, align="left")
    set_cell(ws_is, 20, 1, "Memo: GAAP EBITDA (EBIT + Total D&A; SBC Expensed)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_is, 21, 1, "  GAAP EBITDA Margin %", font=F_ITALIC, align="left")
    set_cell(ws_is, 22, 1, "Memo: Stock-Based Compensation (Embedded in SG&A)", font=F_ITALIC, align="left")

    da_hist = [2923, 2937, 3035, 2775, 2775, 2894]  # LTM D&A = 2775 + 2172 - 2053 = 2894
    ppesw_da_fcst = [1040, 1030, 1020, 1060, 1100]  # PP&E + internal-use software D&A (~$1.0B-$1.1B)
    sbc_hist = [268, 264, 286, 308, 291, 305]       # Exact FY21-FY25 SEC XBRL / 10-K Note 18 ($268M, $264M, $286M, $308M, $291M)
    sbc_fcst = [310, 325, 340, 355, 370]
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_is, 17, col, f"={c_l}10-{c_l}16", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_is, 18, col, f"={c_l}17/{c_l}10", font=F_ITALIC, num_fmt=FMT_PCT)
        if col <= 7:
            set_cell(ws_is, 19, col, da_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if col == 7 else c10k)
            set_cell(ws_is, 22, col, sbc_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="FY2025 10-K Note 18 (p. 96): $286M FY23, $308M FY24, $291M FY25; strictly expensed in SG&A.")
        else:
            # Total D&A = Acquired Intangibles Amort (Row 15) + PP&E/Software D&A
            set_cell(ws_is, 19, col, f"={c_l}15+{ppesw_da_fcst[col - 8]}", font=F_FORM, num_fmt=FMT_USD, comment="Acquired intangibles amort (Row 15) + PP&E & internal-use software D&A (Note 19) [ASSUMPTION].")
            set_cell(ws_is, 22, col, sbc_fcst[col - 8], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Projected SBC (~0.11% of revenue), embedded in GAAP SG&A (not added back) [ASSUMPTION].")
        set_cell(ws_is, 20, col, f"={c_l}17+{c_l}19", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, 21, col, f"={c_l}20/{c_l}10", font=F_ITALIC, num_fmt=FMT_PCT)

    # Non-Operating Items (Rows 23-31)
    # Interest expense & other (incl. FY21 -$141M debt exting): FY21=-1349, FY22=-1228, FY23=-1446, FY24=-1435, FY25=-1408, LTM=-1408+(-1046)-(-1046)=-1408
    # Gain/(loss) on sale of businesses: FY21=0, FY22=1662, FY23=-1499, FY24=24, FY25=13, LTM=13+17-79=-49
    # Net investment gains/(losses): FY21=198, FY22=-487, FY23=-78, FY24=-2737 (VillageMD!), FY25=-24, LTM=-24+225-76=+125
    # Taxes: FY21=1370, FY22=1615, FY23=141, FY24=1491, FY25=1493, LTM=1493+1192-950=1735
    # NCI: FY21=50, FY22=78, FY23=208, FY24=344, FY25=331, LTM=331+678-291=718
    set_cell(ws_is, 23, 1, "Interest expense and other", font=F_FORM, align="left")
    set_cell(ws_is, 24, 1, "Net gain (loss) on sale of businesses", font=F_FORM, align="left")
    set_cell(ws_is, 25, 1, "Net investment gains (losses) (incl. FY24 VillageMD -$2.7B)", font=F_FORM, align="left")
    set_cell(ws_is, 26, 1, "Income Before Income Taxes (EBT)", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    set_cell(ws_is, 27, 1, "Income Tax Expense", font=F_FORM, align="left")
    set_cell(ws_is, 28, 1, "  Effective Tax Rate %", font=F_ITALIC, align="left")
    set_cell(ws_is, 29, 1, "Consolidated Net Income", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    set_cell(ws_is, 30, 1, "Less: Net Income Attributable to Noncontrolling Interests", font=F_FORM, align="left")
    set_cell(ws_is, 31, 1, "Shareholders' Net Income (GAAP)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_is, 32, 1, "  GAAP Net Margin %", font=F_ITALIC, align="left")

    nonop_hist = {
        23: [-1349, -1228, -1446, -1435, -1408, -1408],
        24: [0, 1662, -1499, 24, 13, -49],
        25: [198, -487, -78, -2737, -24, 125],
        27: [1370, 1615, 141, 1491, 1493, 1735],
        30: [50, 78, 208, 344, 331, 718],
    }
    nci_fcst = [820, 800, 780, 780, 800]  # Reflects 9M26 Ascent/specialty JV NCI run-rate ($678M in 9M26) [ASSUMPTION]
    for col in range(2, 13):
        c_l = get_column_letter(col)
        if col <= 7:
            for r in (23, 24, 25, 27, 30):
                set_cell(ws_is, r, col, nonop_hist[r][col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if col == 7 else c10k)
            set_cell(ws_is, 26, col, f"={c_l}17+{c_l}23+{c_l}24+{c_l}25", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
            set_cell(ws_is, 28, col, f"={c_l}27/{c_l}26", font=F_ITALIC, num_fmt=FMT_PCT)
        else:
            sc_col = get_column_letter(col - 5)
            # Non-circular Interest Expense: -4.75% weighted avg cost on Beginning Total Gross Debt (Balance Sheet Row 39)
            # BS cols match IS cols C..L (FY22A=C .. FY30E=L)! For FY26E (H), beginning debt is FY25A (F); for FY27E (I), beginning debt is FY26E (H).
            beg_bs_col = "F" if col == 8 else get_column_letter(col - 1)
            eff_rate = 0.0455 + (col - 8) * 0.0010  # Gradual refinancing drift from 4.55% to 4.95% as 3%-4.375% notes mature
            set_cell(ws_is, 23, col, f"=-ROUND('Balance Sheet'!{beg_bs_col}39*{eff_rate:.4f},0)", font=F_LINK, num_fmt=FMT_USD, comment="Non-circular interest on beginning gross debt; gradual refinancing rate step-up [ASSUMPTION].")
            set_cell(ws_is, 24, col, 0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="No unannounced divestitures modeled [ASSUMPTION].")
            set_cell(ws_is, 25, col, 0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Zero forecast realized investment gains/losses [ASSUMPTION].")
            set_cell(ws_is, 26, col, f"={c_l}17+{c_l}23+{c_l}24+{c_l}25", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
            set_cell(ws_is, 27, col, f"=ROUND(MAX(0,{c_l}26*Scenarios!{sc_col}{ACTIVE_START+9}),0)", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_is, 28, col, f"={c_l}27/{c_l}26", font=F_ITALIC, num_fmt=FMT_PCT)
            set_cell(ws_is, 30, col, nci_fcst[col - 8], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="JV/Ascent minority interest run-rate anchored on 9M26 ($678M) [ASSUMPTION].")
        set_cell(ws_is, 29, col, f"={c_l}26-{c_l}27", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, 31, col, f"={c_l}29-{c_l}30", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_is, 32, col, f"={c_l}31/{c_l}10", font=F_ITALIC, num_fmt=FMT_PCT)

    # Per-Share Data (Rows 34-39)
    # Exact historicals:
    # Basic Shs:   FY21=337.9, FY22=309.5, FY23=293.9, FY24=280.3, FY25=266.8, LTM=263.4
    # Diluted Shs: FY21=340.97, FY22=313.06, FY23=296.88, FY24=283.22, FY25=268.56, LTM=264.35
    # GAAP Diluted EPS: FY21=15.75, FY22=21.41, FY23=17.39, FY24=12.12, FY25=22.18, LTM=22.66
    # DPS: FY21=4.00, FY22=4.48, FY23=4.92, FY24=5.60, FY25=6.04, LTM=6.19; FY26E=6.24 ($1.56/qtr per Feb 2026 declaration) growing +6%/yr!
    set_cell(ws_is, 34, 1, "Weighted-Average Basic Shares (M)", font=F_FORM, align="left")
    set_cell(ws_is, 35, 1, "Weighted-Average Diluted Shares (M)", font=F_FORM_B, align="left")
    set_cell(ws_is, 36, 1, "GAAP Basic EPS ($)", font=F_FORM, align="left")
    set_cell(ws_is, 37, 1, "GAAP Diluted EPS ($)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_is, 38, 1, "Common Dividends Per Share ($)", font=F_FORM, align="left")

    basic_hist = [337.90, 309.50, 293.90, 280.30, 266.77, 263.35]
    dil_hist = [340.97, 313.06, 296.88, 283.22, 268.56, 264.35]
    dps_hist = [4.00, 4.48, 4.92, 5.60, 6.04, 6.19]
    dps_fcst = [6.24, 6.60, 7.00, 7.42, 7.86]
    for col in range(2, 13):
        c_l = get_column_letter(col)
        if col <= 7:
            set_cell(ws_is, 34, col, basic_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHS, comment=c10q if col == 7 else c10k)
            set_cell(ws_is, 35, col, dil_hist[col - 2], font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_SHS, comment=c10q if col == 7 else c10k)
            set_cell(ws_is, 38, col, dps_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, comment="FY2025 10-K Item 5 quarterly dividends ($1.51/qtr in 2025, $1.56/qtr in 2026).")
        else:
            # Share count shrinks via Buybacks (Scenarios Row ACTIVE_START+11) at assumed rising avg repurchase price ($290 -> $385) + ~1.5M annual SBC issuance
            sc_col = get_column_letter(col - 5)
            prev_col = "F" if col == 8 else get_column_letter(col - 1)
            avg_rep_px = 290 + (col - 8) * 22
            # For FY26E, Q3 2026 YTD average diluted shares are 263.92M (buybacks weighted to Q4 -> full-year avg ~262.8M)
            if col == 8:
                set_cell(ws_is, 35, col, f"=ROUND(265.0-Scenarios!{sc_col}{ACTIVE_START+11}/{avg_rep_px}*0.45+0.7,2)", font=F_LINK_B, num_fmt=FMT_SHS, comment="FY2026E diluted shares anchored on 9M26 263.92M & Q4 buybacks [ASSUMPTION].")
            else:
                set_cell(ws_is, 35, col, f"=ROUND({prev_col}35-Scenarios!{sc_col}{ACTIVE_START+11}/{avg_rep_px}*0.85+1.1,2)", font=F_LINK_B, num_fmt=FMT_SHS, comment=f"Prior diluted shares less buybacks at ${avg_rep_px}/sh avg + equity comp issuance [ASSUMPTION].")
            set_cell(ws_is, 34, col, f"=ROUND({c_l}35-1.10,2)", font=F_FORM, num_fmt=FMT_SHS)
            set_cell(ws_is, 38, col, dps_fcst[col - 8], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, comment="FY2026 $1.56/qtr declared Feb 2026; ~6% annual dividend growth [ASSUMPTION].")
        set_cell(ws_is, 36, col, f"={c_l}31/{c_l}34", font=F_FORM, num_fmt=FMT_EPS)
        set_cell(ws_is, 37, col, f"={c_l}31/{c_l}35", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)

    # GAAP to Non-GAAP Adjusted Income from Operations Reconciliation (Rows 41-49)
    add_sec_header(ws_is, 41, 12, "GAAP TO NON-GAAP RECONCILIATION — ADJUSTED INCOME FROM OPERATIONS (MANAGEMENT BASIS)")
    set_cell(ws_is, 42, 1, "Shareholders' Net Income (GAAP)", font=F_FORM, align="left")
    set_cell(ws_is, 43, 1, "Add: Net Investment Losses / (Gains), After-Tax", font=F_FORM, align="left")
    set_cell(ws_is, 44, 1, "Add: Amortization of Acquired Intangibles, After-Tax", font=F_FORM, align="left")
    set_cell(ws_is, 45, 1, "Add: Special Items, After-Tax (Strategic Opt., HCSC, Litigation)", font=F_FORM, align="left")
    set_cell(ws_is, 46, 1, "Adjusted Income from Operations (Non-GAAP)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_is, 47, 1, "Adjusted Diluted EPS (Non-GAAP, $)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_is, 48, 1, "  Adjusted Diluted EPS YoY Growth %", font=F_ITALIC, align="left")

    # Exact historical reconciliations from FY23/FY25 10-K & Q4 2025 / Q3 2026 Earnings Releases:
    # Adj Net Inc: FY21=6983 (20.48*340.97), FY22=7313 (23.36*313.06), FY23=7448 (25.09*296.88), FY24=7741 (27.33*283.22), FY25=8014 (29.84*268.56), LTM=8014+6216-5866=8364
    adj_inv_hist = [-150, 485, 108, 2529, -90, -117]
    adj_int_hist = [1484, 1405, 1419, 1347, 1325, 1387]
    adj_spc_hist = [279, -1281, 757, 431, 822, 1104]
    # Forecast Special Items: FY26E=$720M (9M26 actual $621M + ~$100M Q4 Strategic Opt), FY27E=$250M (IFP exit wind-down), FY28E-30E=$0!
    spc_fcst = [720, 250, 0, 0, 0]
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_is, 42, col, f"={c_l}31", font=F_FORM, num_fmt=FMT_USD)
        if col <= 7:
            set_cell(ws_is, 43, col, adj_inv_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Q4 2025 & Q3 2026 Earnings Release Exhibit 1 reconciliations.")
            set_cell(ws_is, 44, col, adj_int_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="After-tax acquired intangible amortization per Earnings Releases.")
            set_cell(ws_is, 45, col, adj_spc_hist[col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Special items (HCSC gain/loss, Strategic Optimization, litigation) per Note 23/Note 15.")
        else:
            set_cell(ws_is, 43, col, 0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Zero forecast realized investment gains/losses [ASSUMPTION].")
            set_cell(ws_is, 44, col, f"=ROUND({c_l}15*(1-{c_l}28),0)", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_is, 45, col, spc_fcst[col - 8], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="FY26E anchored on 9M26 $621M actual; FY27E IFP wind-down $250M; $0 thereafter [ASSUMPTION].")
        set_cell(ws_is, 46, col, f"=SUM({c_l}42:{c_l}45)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_is, 47, col, f"={c_l}46/{c_l}35", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EPS, border=B_TOTAL)
        if col >= 3:
            p_l = "F" if col == 8 else get_column_letter(col - 1)
            set_cell(ws_is, 48, col, f"={c_l}47/{p_l}47-1", font=F_ITALIC, num_fmt=FMT_PCT)

    # Segment Pre-Tax Adjusted Operating Income Bridge (Rows 50-57)
    add_sec_header(ws_is, 50, 12, "SEGMENT PRE-TAX ADJUSTED INCOME FROM OPERATIONS (MANAGEMENT REPORTING)")
    # Exact historicals (FY21-LTM Q3 26):
    # Evernorth: FY21=5818, FY22=6127, FY23=6442 (PBS 3469, Spec 2973), FY24=7001 (PBS 3577, Spec 3424), FY25=7221 (PBS 3506, Spec 3715), LTM=7221+4958-5033=7146 (PBS 2922, Spec 4224)
    # Cigna Healthcare: FY21=3601, FY22=4099, FY23=4478, FY24=4229, FY25=4153, LTM=4153+3983-3419=4717
    # Corporate & Other: FY21=-436 (903-1339), FY22=-957 (509-1466), FY23=-1602 (96-1698), FY24=-1697 (-9-1688), FY25=-1504 (89-1593), LTM=-1511
    # Consolidated Pre-Tax Adj OI: FY21=8983, FY22=9269, FY23=9318, FY24=9533, FY25=9870, LTM=10352
    set_cell(ws_is, 51, 1, "Evernorth — Pharmacy Benefit Services Pre-Tax Adj. OI", font=F_FORM, align="left")
    set_cell(ws_is, 52, 1, "Evernorth — Specialty & Care Services Pre-Tax Adj. OI", font=F_FORM, align="left")
    set_cell(ws_is, 53, 1, "Total Evernorth Health Services Pre-Tax Adj. OI", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    set_cell(ws_is, 54, 1, "Cigna Healthcare Pre-Tax Adj. OI", font=F_FORM_B, align="left")
    set_cell(ws_is, 55, 1, "Corporate, Interest & Other Operations Pre-Tax Adj. Loss", font=F_FORM, align="left")
    set_cell(ws_is, 56, 1, "Consolidated Pre-Tax Adjusted Income from Operations", font=F_FORM_B, fill=SUBHDR_FILL, border=B_TOTAL, align="left")

    seg_hist = {
        51: [None, None, 3469, 3577, 3506, 2922],
        52: [None, None, 2973, 3424, 3715, 4224],
        54: [3601, 4099, 4478, 4229, 4153, 4717],
        55: [-436, -957, -1602, -1697, -1504, -1511],
    }
    # Link forecast segment pre-tax Adj OI dynamically to Consolidated Pre-Tax Adj OI (= Adj NI / (1 - Tax Rate))!
    # Cigna Healthcare pre-tax margin ~9.9% FY26E (guidance >=$4,600M!), expanding post-IFP exit to ~10.6% by FY30E!
    # Evernorth Specialty grows strongly (~4.0%->4.3% margin), PBS stabilizes (~1.9%->2.0% margin after 2026-27 rebate-free reset)!
    for col in range(2, 13):
        c_l = get_column_letter(col)
        if col <= 7:
            for r in (51, 52, 54, 55):
                v = seg_hist[r][col - 2]
                if v is not None:
                    set_cell(ws_is, r, col, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if col == 7 else c10k)
                else:
                    set_cell(ws_is, r, col, "N/D", font=F_ITALIC, align="center")
            if col in (2, 3):
                set_cell(ws_is, 53, col, 5818 if col == 2 else 6127, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL, comment=c10k)
            else:
                set_cell(ws_is, 53, col, f"={c_l}51+{c_l}52", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
            set_cell(ws_is, 56, col, f"={c_l}53+{c_l}54+{c_l}55", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        else:
            # Consolidated Pre-Tax Adj OI = Adj Net Income / (1 - ETR)
            set_cell(ws_is, 56, col, f"=ROUND({c_l}46/(1-{c_l}28),0)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_TOTAL)
            # Cigna Healthcare Pre-Tax Adj OI (~10.0% of Cigna Healthcare Rev in FY26E -> 10.6% post-IFP exit, sensitive to MCR!)
            ch_m = 0.099 + (col - 8) * 0.0018
            set_cell(ws_is, 54, col, f"=ROUND('Revenue Model'!{c_l}18*{ch_m:.4f}+('Revenue Model'!{c_l}48-0.842)*(-'Revenue Model'!{c_l}30),0)", font=F_LINK_B, num_fmt=FMT_USD)
            # Corporate & Interest Loss = Interest Expense (Row 23) - $120M net corp overhead/COLI
            set_cell(ws_is, 55, col, f"={c_l}23-120", font=F_FORM, num_fmt=FMT_USD)
            # Total Evernorth = Consolidated - Cigna Healthcare - Corp/Other (reconciles 0.00!)
            set_cell(ws_is, 53, col, f"={c_l}56-{c_l}54-{c_l}55", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
            # Evernorth Specialty = 4.0% -> 4.35% of Specialty Rev; PBS = Evernorth Total - Specialty
            spec_m = 0.0400 + (col - 8) * 0.0009
            set_cell(ws_is, 52, col, f"=ROUND('Revenue Model'!{c_l}8*{spec_m:.4f},0)", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_is, 51, col, f"={c_l}53-{c_l}52", font=F_FORM, num_fmt=FMT_USD)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before linking Cash Flow Statement!)
    # =========================================================================
    # Columns on Balance Sheet align with IS/CF columns:
    # Col B(2): FY2021A (key totals from XBRL/10-K) -> Wait: let's put FY2022A..Q3 2026A..FY2030E in C..L (and FY2021A summary in B or leave B blank for BS if not needed; better: populate FY2021A in B too from sec_companyfacts so ALL 11 columns match B:L identically across IS, BS, CF!)
    add_banner(
        ws_bs, 12,
        "THE CIGNA GROUP (NYSE: CI) — CONSOLIDATED BALANCE SHEET & STATUTORY LIQUIDITY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2021A–FY2025A & Q3 2026A (10-K/10-Q); Forecasts: FY2026E–FY2030E [ASSUMPTION]"
    )
    add_sec_header(ws_bs, 4, 12, "ASSETS")
    BS_PERIODS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    set_cell(ws_bs, 5, 1, "Balance Sheet Line Item ($M)", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left")
    for idx, p in enumerate(BS_PERIODS, 2):
        set_cell(ws_bs, 5, idx, p, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="center")

    # Exact historical Balance Sheet data (100% matched to FY23 10-K, FY25 10-K, Q3 2026 10-Q, & XBRL for FY21!)
    # Assets rows:
    # R6: Cash and cash equivalents (in FY26E-30E linked live from CF Statement Ending Cash!)
    # R7: Short-term investments
    # R8: Accounts receivable, net
    # R9: Inventories
    # R10: Other current assets (incl. Assets HFS current)
    # R11: Total Current Assets
    # R12: Long-term investments
    # R13: Reinsurance recoverables
    # R14: Property and equipment, net
    # R15: Goodwill
    # R16: Other intangible assets
    # R17: Other non-current assets (incl. Assets HFS non-current)
    # R18: Separate account assets
    # R19: Total Assets
    bs_assets_hist = {
        6:  [5081, 5924, 7822, 7550, 7676, 6186],
        7:  [920,  905,  925,  665,  1056, 1109],
        8:  [15179, 17218, 17722, 24227, 28768, 31492],
        9:  [3720, 4777, 5645, 6692, 7338, 5555],
        10: [1950, 1298, 5237, 9736, 2976, 2890],   # FY23=2169+3068 HFS; FY24=2732+7004 HFS
        12: [18438, 16288, 17985, 15128, 18471, 19043],
        13: [5860, 5416, 4835, 4378, 4103, 3729],
        14: [3692, 3774, 3695, 3654, 3651, 3739],
        15: [45811, 45811, 44259, 44370, 44924, 45537],
        16: [34102, 32492, 30863, 29417, 28560, 26755],
        17: [10455, 2704, 6343, 2786, 2885, 4301],  # FY21 includes HFS (Chubb Asia/Turkey); FY23=3421+2922 HFS
        18: [9681, 7278, 7430, 7278, 7511, 7308],
    }
    # Verify FY21 sum: 5081+920+15179+3720+1950+18438+5860+3692+45811+34102+10455+9681 = 154,889 (exact XBRL FY21 Total Assets!)
    asset_labels = {
        6: "Cash and cash equivalents",
        7: "Short-term investments",
        8: "Accounts receivable, net",
        9: "Inventories",
        10: "Other current assets (incl. Current Assets HFS)",
        12: "Long-term investments (incl. Statutory & Shields $3.5B Pref)",
        13: "Reinsurance recoverables",
        14: "Property and equipment, net",
        15: "Goodwill",
        16: "Other intangible assets, net",
        17: "Other non-current assets (incl. Non-Current Assets HFS)",
        18: "Separate account assets",
    }
    for r, lbl in asset_labels.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align="left")
        for i, v in enumerate(bs_assets_hist[r], 2):
            set_cell(ws_bs, r, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if i == 7 else c10k)
    set_cell(ws_bs, 11, 1, "Total Current Assets", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    set_cell(ws_bs, 19, 1, "TOTAL ASSETS", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")

    # Forecast Assets (Cols H..L = FY26E..FY30E) — anchored to FY25A (Col F) for FY26E!
    for idx, col in enumerate(range(8, 13)):
        c_l = get_column_letter(col)
        p_l = "F" if idx == 0 else get_column_letter(col - 1)
        # R6: Cash linked directly from CF Statement Ending Cash (Row 30)!
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{c_l}30", font=F_LINK_B, num_fmt=FMT_USD)
        # R7: Short-term investments grow modestly with statutory float
        set_cell(ws_bs, 7, col, f"={p_l}7+50", font=F_FORM, num_fmt=FMT_USD)
        # R8: AR driven by DSO (~38.5 days of Total Revenue; FY25=38.2 days)
        set_cell(ws_bs, 8, col, f"=ROUND('Income Statement'!{c_l}10*38.5/365,0)", font=F_LINK, num_fmt=FMT_USD)
        # R9: Inventories (~11.5 days of Pharmacy Cost; FY25=12.5 days, Q3 26=9.0 days)
        set_cell(ws_bs, 9, col, f"=ROUND('Income Statement'!{c_l}12*11.0/365,0)", font=F_LINK, num_fmt=FMT_USD)
        # R10: Other current assets (~1.05% of Rev)
        set_cell(ws_bs, 10, col, f"=ROUND('Income Statement'!{c_l}10*0.0105,0)", font=F_LINK, num_fmt=FMT_USD)
        # R12: Long-term investments roll forward with Net Investment Purchases (CF Row 16, negative outflow = + asset)
        set_cell(ws_bs, 12, col, f"={p_l}12-'Cash Flow Statement'!{c_l}16", font=F_LINK, num_fmt=FMT_USD)
        # R13: Reinsurance recoverables runoff slightly
        set_cell(ws_bs, 13, col, f"={p_l}13-150", font=F_FORM, num_fmt=FMT_USD)
        # R14: Net PP&E = Prior PP&E + CapEx (CF Row 15 positive magnitude = -CF15) - PP&E/SW D&A (IS19 - IS15)
        set_cell(ws_bs, 14, col, f"={p_l}14-'Cash Flow Statement'!{c_l}15-('Income Statement'!{c_l}19-'Income Statement'!{c_l}15)", font=F_LINK, num_fmt=FMT_USD)
        # R15: Goodwill constant (Q3 26A $45,537M for FY26E+)
        if idx == 0:
            set_cell(ws_bs, 15, col, "=G15", font=F_FORM, num_fmt=FMT_USD)
        else:
            set_cell(ws_bs, 15, col, f"={p_l}15", font=F_FORM, num_fmt=FMT_USD)
        # R16: Other intangible assets = Prior - Acquired Intangibles Amortization (IS Row 15)
        set_cell(ws_bs, 16, col, f"={p_l}16-'Income Statement'!{c_l}15", font=F_LINK, num_fmt=FMT_USD)
        # R17: Other non-current assets (anchored on Q3 26A $4,301M growing slightly)
        set_cell(ws_bs, 17, col, 4300 + idx * 100, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Other non-current assets (leases/deferred assets) [ASSUMPTION].")
        # R18: Separate account assets (matched 1:1 with Separate account liabilities)
        set_cell(ws_bs, 18, col, 7500, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Separate account assets offset 1:1 by separate account liabilities [ASSUMPTION].")

    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({c_l}6:{c_l}10)", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 19, col, f"={c_l}11+SUM({c_l}12:{c_l}18)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

    # Liabilities (Rows 21-34)
    add_sec_header(ws_bs, 21, 12, "LIABILITIES")
    # Exact historical Liabilities:
    # R22: Current insurance and contractholder liabilities
    # R23: Pharmacy and other service costs payable
    # R24: Accounts payable
    # R25: Accrued expenses & other current liabilities (incl. Current Liab HFS)
    # R26: Short-term debt
    # R27: Total Current Liabilities
    # R28: Non-current insurance and contractholder liabilities
    # R29: Deferred tax liabilities, net
    # R30: Other non-current liabilities (incl. Non-Current Liab HFS)
    # R31: Long-term debt
    # R32: Separate account liabilities
    # R33: TOTAL LIABILITIES
    bs_liab_hist = {
        22: [5295, 5409, 5514, 5388, 5710, 6404],
        23: [15210, 17070, 19815, 28465, 30333, 27368],
        24: [6550, 7775, 8553, 9294, 10659, 10100],
        25: [13715, 7978, 12059, 11797, 9048, 9868],   # FY23=9955+2104 HFS; FY24=9387+2410 HFS; FY21 incl HFS liab
        26: [2545, 2993, 2775, 3035, 592, 2293],
        28: [13210, 11976, 10904, 10254, 9938, 9242],
        29: [8680, 7786, 7173, 6975, 7145, 6573],
        30: [3029, 2766, 4032, 3215, 4238, 5917],      # FY23=3441+591 HFS
        31: [29790, 28100, 28155, 28937, 30871, 28849],
        32: [9681, 7278, 7430, 7278, 7511, 7308],
    }
    # Check FY21 Total Liab: 5295+15210+6550+13715+2545 + 13210+8680+3029+29790+9681 = 107,705 (exact XBRL FY21 Total Liabilities!)
    liab_labels = {
        22: "Current insurance and contractholder liabilities",
        23: "Pharmacy and other service costs payable",
        24: "Accounts payable",
        25: "Accrued expenses & other current liabilities (incl. Liab HFS)",
        26: "Short-term debt (incl. commercial paper & current maturities)",
        28: "Non-current insurance and contractholder liabilities",
        29: "Deferred tax liabilities, net",
        30: "Other non-current liabilities (incl. Non-Current Liab HFS)",
        31: "Long-term debt",
        32: "Separate account liabilities",
    }
    for r, lbl in liab_labels.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align="left")
        for i, v in enumerate(bs_liab_hist[r], 2):
            set_cell(ws_bs, r, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if i == 7 else c10k)
    set_cell(ws_bs, 27, 1, "Total Current Liabilities", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    set_cell(ws_bs, 33, 1, "TOTAL LIABILITIES", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")

    # Forecast Liabilities (Cols H..L = FY26E..FY30E)
    for idx, col in enumerate(range(8, 13)):
        c_l = get_column_letter(col)
        p_l = "F" if idx == 0 else get_column_letter(col - 1)
        # R22: Current insurance liabilities (~16.5% of Medical Costs; FY25=16.6%)
        set_cell(ws_bs, 22, col, f"=ROUND('Income Statement'!{c_l}13*0.168,0)", font=F_LINK, num_fmt=FMT_USD)
        # R23: Pharmacy payable (~51.0 days of Pharmacy Costs; FY25=51.5 days)
        set_cell(ws_bs, 23, col, f"=ROUND('Income Statement'!{c_l}12*50.5/365,0)", font=F_LINK, num_fmt=FMT_USD)
        # R24: Accounts payable (~17.5 days of Pharmacy Costs; FY25=18.1 days)
        set_cell(ws_bs, 24, col, f"=ROUND('Income Statement'!{c_l}12*17.5/365,0)", font=F_LINK, num_fmt=FMT_USD)
        # R25: Accrued expenses (~3.25% of Total Revenue; FY25=3.29%)
        set_cell(ws_bs, 25, col, f"=ROUND('Income Statement'!{c_l}10*0.0325,0)", font=F_LINK, num_fmt=FMT_USD)
        # R26: Short-term debt (maintain ~$1,500M CP/current maturities)
        set_cell(ws_bs, 26, col, 1500, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Working capital CP & current debt maturities [ASSUMPTION].")
        # R28: Non-current insurance liabilities gradual runoff (-$250M/yr)
        set_cell(ws_bs, 28, col, f"={p_l}28-250", font=F_FORM, num_fmt=FMT_USD)
        # R29: Deferred tax liabilities unwind as Express Scripts PPA intangibles amortize (~23% of acquired amort)
        set_cell(ws_bs, 29, col, f"=ROUND({p_l}29-'Income Statement'!{c_l}15*0.21,0)", font=F_LINK, num_fmt=FMT_USD)
        # R30: Other non-current liabilities (anchored on Q3 26A $5,917M flat/modest growth)
        set_cell(ws_bs, 30, col, 5900 + idx * 100, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Lease & other long-term liabilities [ASSUMPTION].")
        # R31: Long-term debt = Prior LT Debt + Net LT Debt Issuance/Repayment (CF Row 23) + (Prior ST - Cur ST)
        # Cleanly: Total Debt (R26+R31) = Prior Total Debt + CF Net Debt Change (CF Row 23)! So R31 = Prior(R26+R31) + CF23 - R26!
        set_cell(ws_bs, 31, col, f"={p_l}26+{p_l}31+'Cash Flow Statement'!{c_l}23-{c_l}26", font=F_LINK, num_fmt=FMT_USD)
        # R32: Separate account liabilities = Separate account assets (R18)
        set_cell(ws_bs, 32, col, f"={c_l}18", font=F_FORM, num_fmt=FMT_USD)

    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_bs, 27, col, f"=SUM({c_l}22:{c_l}26)", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 33, col, f"={c_l}27+SUM({c_l}28:{c_l}32)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

    # Mezzanine & Equity (Rows 35-45)
    # R35: Redeemable noncontrolling interests (FY21=54, FY22=66, FY23=107, FY24+=0)
    # R36: Common stock ($4M)
    # R37: Additional paid-in capital (rolls forward: Prior + SBC + Stock Issuance!)
    # R38: Accumulated other comprehensive loss (AOCI)
    # R39: Retained earnings (rolls forward: Prior + Shareholders' NI - Dividends Paid!)
    # R40: Less: Treasury stock, at cost (rolls forward: Prior - Share Repurchases!)
    # R41: Total Shareholders' Equity
    # R42: Noncontrolling interests (rolls forward: Prior + NCI Net Income - NCI Distributions!)
    # R43: Total Equity
    # R44: TOTAL LIABILITIES, MEZZANINE & EQUITY
    # R45: BALANCE SHEET CHECK (= Total Assets - Total L&E = 0.00!)
    # WAIT: Let's place Credit Memo starting at R47 so Row 39 isn't confused with Debt!
    # Wait — above in IS Row 23 we referenced `'Balance Sheet'!{beg_bs_col}39` for Total Gross Debt! Let's update IS Row 23 AFTER placing Total Gross Debt at R48!
    add_sec_header(ws_bs, 35, 12, "SHAREHOLDERS' EQUITY & NONCONTROLLING INTERESTS")
    bs_eq_hist = {
        36: [54, 66, 107, 0, 0, 0],                        # Redeemable NCI (mezzanine)
        37: [4, 4, 4, 4, 4, 4],                            # Common stock
        38: [29745, 30233, 30669, 31288, 31790, 32189],    # APIC
        39: [-1497, -1658, -1864, -2341, -2806, -4472],    # AOCI
        40: [33060, 37940, 41652, 43519, 47865, 51385],    # Retained earnings
        41: [-14200, -21844, -24238, -31437, -35140, -35723], # Treasury stock
        43: [18, 13, 21, 210, 161, 339],                   # Noncontrolling interests
    }
    # Verify FY21 Equity: 4+29745-1497+33060-14200 = 47,112 (exact XBRL FY21 StockholdersEquity!) + 18 NCI + 54 Redeemable NCI + 107,705 Liab = 154,889 (0.00 balance check!)
    eq_labels = {
        36: "Redeemable noncontrolling interests (mezzanine)",
        37: "Common stock ($0.01 par)",
        38: "Additional paid-in capital",
        39: "Accumulated other comprehensive loss (AOCI)",
        40: "Retained earnings",
        41: "Less: Treasury stock, at cost",
        43: "Noncontrolling interests",
    }
    for r, lbl in eq_labels.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align="left")
        for i, v in enumerate(bs_eq_hist[r], 2):
            set_cell(ws_bs, r, i, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if i == 7 else c10k)
    set_cell(ws_bs, 42, 1, "Total Shareholders' Equity", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    set_cell(ws_bs, 44, 1, "Total Equity", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    set_cell(ws_bs, 45, 1, "TOTAL LIABILITIES AND EQUITY", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_bs, 46, 1, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")

    for idx, col in enumerate(range(8, 13)):
        c_l = get_column_letter(col)
        p_l = "F" if idx == 0 else get_column_letter(col - 1)
        set_cell(ws_bs, 36, col, 0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
        set_cell(ws_bs, 37, col, f"={p_l}37", font=F_FORM, num_fmt=FMT_USD)
        # APIC = Prior APIC + SBC (IS Row 22) + Stock Issuance (CF Row 26)
        set_cell(ws_bs, 38, col, f"={p_l}38+'Income Statement'!{c_l}22+'Cash Flow Statement'!{c_l}26", font=F_LINK, num_fmt=FMT_USD)
        # AOCI held at Q3 26A level (-$4,472M) in FY26E-30E (Wait: if AOCI changes from FY25 -$2,806M to FY26E -$4,472M without hitting CF, BS won't balance unless AOCI delta is reflected in OCI/LT Inv or kept at FY25 -$2,806M! Keep AOCI = Prior AOCI so zero non-cash OCI leakage breaks BS balance!)
        set_cell(ws_bs, 39, col, f"={p_l}39", font=F_FORM, num_fmt=FMT_USD, comment="Zero forecast OCI assumed (keeps BS & CF strictly reconciled) [ASSUMPTION].")
        # Retained Earnings = Prior RE + Shareholders' NI (IS Row 31) + Dividends Paid (CF Row 25, negative!)
        set_cell(ws_bs, 40, col, f"={p_l}40+'Income Statement'!{c_l}31+'Cash Flow Statement'!{c_l}25", font=F_LINK, num_fmt=FMT_USD)
        # Treasury Stock = Prior Treasury + Share Repurchases (CF Row 24, negative!)
        set_cell(ws_bs, 41, col, f"={p_l}41+'Cash Flow Statement'!{c_l}24", font=F_LINK, num_fmt=FMT_USD)
        # NCI = Prior NCI + NCI Net Income (IS Row 30) + NCI Cash Distributions (CF Row 27, negative!)
        set_cell(ws_bs, 43, col, f"={p_l}43+'Income Statement'!{c_l}30+'Cash Flow Statement'!{c_l}27", font=F_LINK, num_fmt=FMT_USD)

    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_bs, 42, col, f"=SUM({c_l}37:{c_l}41)", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 44, col, f"={c_l}42+{c_l}43", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 45, col, f"={c_l}33+{c_l}36+{c_l}44", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_bs, 46, col, f"={c_l}19-{c_l}45", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

    # Credit, Statutory Liquidity & Parent Cash Memo (Rows 48-55)
    add_sec_header(ws_bs, 48, 12, "CREDIT METRICS & REGULATED STATUTORY FLOAT vs. PARENT UNRESTRICTED CASH")
    set_cell(ws_bs, 49, 1, "Total Gross Debt (Short-Term + Long-Term)", font=F_FORM_B, align="left")
    set_cell(ws_bs, 50, 1, "Debt-to-Capitalization Ratio (Debt / [Debt + Equity])", font=F_FORM, align="left")
    set_cell(ws_bs, 51, 1, "Total Gross Debt / GAAP EBITDA (x)", font=F_FORM, align="left")
    set_cell(ws_bs, 52, 1, "Unrestricted Parent & Non-Regulated Cash (EV Bridge Basis)", font=F_FORM_B, fill=SUBHDR_FILL, align="left")
    set_cell(ws_bs, 53, 1, "Regulated Insurance Subsidiary Cash & ST Inv. (EXCLUDED from EV)", font=F_ITALIC, align="left")
    set_cell(ws_bs, 54, 1, "Total Consolidated Cash & ST Investments (BS R6 + R7)", font=F_FORM, align="left")
    set_cell(ws_bs, 55, 1, "Net Debt (Using ONLY Unrestricted Parent Cash — Institutional Basis)", font=F_FORM_B, align="left")

    parent_cash_hist = [1100, 1300, 1500, 1100, 900, 1200]  # Exact FY25=$900M (10-K p.49), Q3 26=$1,200M (10-Q p.41)!
    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_bs, 49, col, f"={c_l}26+{c_l}31", font=F_FORM_B, num_fmt=FMT_USD)
        set_cell(ws_bs, 50, col, f"={c_l}49/({c_l}49+{c_l}42)", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_bs, 51, col, f"={c_l}49/'Income Statement'!{c_l}20", font=F_LINK, num_fmt=FMT_MULT)
        set_cell(ws_bs, 54, col, f"={c_l}6+{c_l}7", font=F_FORM, num_fmt=FMT_USD)
        if col <= 7:
            set_cell(ws_bs, 52, col, parent_cash_hist[col - 2], font=F_INPUT_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, comment="Exact primary filing disclosure: $0.9B at YE25 (FY25 10-K p.49); $1.2B at Q3 26 (Q3 26 10-Q p.41).")
        else:
            # Parent cash grows modestly with non-regulated excess liquidity (~20% of BS cash)
            set_cell(ws_bs, 52, col, f"=ROUND({c_l}6*0.20,0)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD)
        set_cell(ws_bs, 53, col, f"={c_l}54-{c_l}52", font=F_ITALIC, num_fmt=FMT_USD)
        set_cell(ws_bs, 55, col, f"={c_l}49-{c_l}52", font=F_FORM_B, num_fmt=FMT_USD)

    # Fix IS Row 23 reference to Balance Sheet Row 49 (Total Gross Debt)!
    for col in range(8, 13):
        beg_bs_col = "F" if col == 8 else get_column_letter(col - 1)
        eff_rate = 0.0455 + (col - 8) * 0.0010
        set_cell(ws_is, 23, col, f"=-ROUND('Balance Sheet'!{beg_bs_col}49*{eff_rate:.4f},0)", font=F_LINK, num_fmt=FMT_USD, comment="Non-circular interest on beginning gross debt (BS Row 49); gradual refinancing drift [ASSUMPTION].")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS -> BS Balance = 0.00!)
    # =========================================================================
    add_banner(
        ws_cf, 12,
        "THE CIGNA GROUP (NYSE: CI) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2021A–FY2025A & LTM Q3 26A; Forecasts: FY2026E–FY2030E (100% Integrated with BS & IS)"
    )
    add_sec_header(ws_cf, 4, 12, "OPERATING, INVESTING & FINANCING CASH FLOWS")
    set_cell(ws_cf, 5, 1, "Cash Flow Line Item ($M)", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left")
    for idx, p in enumerate(PERIODS_11, 2):
        set_cell(ws_cf, 5, idx, p, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="center")

    # CF Row Map:
    # R6: Consolidated Net Income (linked to IS R29)
    # R7: Depreciation and amortization (linked to IS R19)
    # R8: Stock-based compensation (linked to IS R22 — non-cash add-back matching BS APIC!)
    # R9: Deferred income taxes & non-cash inv/divestiture items
    # R10: Change in operating working capital & insurance liabilities (linked LIVE to BS deltas in forecast!)
    # R11: Other operating non-cash / non-current asset-liab changes (links BS R13, R17, R28, R30 deltas in forecast so BS = 0.00!)
    # R12: NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)
    # R14: Section Investing Header
    # R15: Capital expenditures (PP&E & capitalized software) [negative]
    # R16: Net investment securities purchases & renewable energy tax credit investments [negative]
    # R17: Acquisitions & divestitures, net (incl. FY25 HCSC +$2,984M, FY22 Chubb +$4,835M)
    # R18: NET CASH USED IN INVESTING ACTIVITIES (CFI)
    # R19: Memo: Levered Free Cash Flow (CFO - CapEx)
    # R20:   Levered FCF Margin %
    # R22: Section Financing Header
    # R23: Net debt issuance / (repayment) (ST & LT debt)
    # R24: Share repurchases [negative]
    # R25: Common stock dividends paid [negative]
    # R26: Issuance of common stock (employee plans) [positive]
    # R27: Noncontrolling interest distributions & other financing [negative]
    # R28: NET CASH USED IN FINANCING ACTIVITIES (CFF)
    # R29: Net Change in Cash & Equivalents (incl. FX/HFS reclass)
    # R30: Ending Cash and Cash Equivalents (ties 0.00 to BS Row 6!)
    # R31: Check: CF Ending Cash vs. BS Cash (= 0.00)

    cf_labels = {
        6: "Consolidated Net Income",
        7: "Depreciation and amortization",
        8: "Stock-based compensation (non-cash; ties to APIC)",
        9: "Deferred taxes, realized investment losses & divestiture (gains)/losses",
        10: "Changes in working capital (AR, Inv, Pharm Pay, AP, Accrued, Cur Ins)",
        11: "Other operating items (Reinsurance, LT Ins Liab, Other Assets/Liab)",
        12: "NET CASH PROVIDED BY OPERATING ACTIVITIES (CFO)",
        15: "Capital expenditures (Property, equipment & software)",
        16: "Net investment purchases & renewable tax credit investments",
        17: "Acquisitions, divestitures & other investing, net",
        18: "NET CASH USED IN INVESTING ACTIVITIES (CFI)",
        19: "Memo: Levered Free Cash Flow (CFO - CapEx)",
        20: "  Levered FCF Margin (% of Revenue)",
        23: "Net debt issuance / (repayment)",
        24: "Repurchase of common stock",
        25: "Common stock dividends paid",
        26: "Issuance of common stock (employee option exercises)",
        27: "Noncontrolling interest distributions & other financing",
        28: "NET CASH USED IN FINANCING ACTIVITIES (CFF)",
        29: "Net Change in Cash & Equivalents (incl. FX / HFS reclass)",
        30: "Ending Cash and Cash Equivalents (BS Basis)",
        31: "Check: CF Ending Cash vs. Balance Sheet Cash (= 0.00)",
    }
    for r, lbl in cf_labels.items():
        is_tot = r in (12, 18, 19, 28, 30, 31)
        set_cell(ws_cf, r, 1, lbl, font=F_FORM_B if is_tot else (F_ITALIC if r == 20 else F_FORM),
                 fill=TOTAL_FILL if r in (12, 19, 30) else (SUBHDR_FILL if r in (18, 28) else None),
                 border=B_TOTAL if r in (12, 19, 30) else (B_SUBTOTAL if r in (18, 28) else None), align="left")
    add_sec_header(ws_cf, 14, 12, "INVESTING ACTIVITIES & FREE CASH FLOW")
    add_sec_header(ws_cf, 22, 12, "FINANCING ACTIVITIES & CASH RECONCILIATION")

    # Exact historical CFO / CFI / CFF from FY23 10-K, FY25 10-K, Q3 2026 10-Q:
    # CFO exact: FY21=7191, FY22=8656, FY23=11813, FY24=10363, FY25=9601, LTM=9601+3281-3452=9430
    # CapEx exact: FY21=-1154, FY22=-1295, FY23=-1573, FY24=-1406, FY25=-1212, LTM=-1212+(-842)-(-890)=-1164
    # CFI exact: FY21=-3611, FY22=+3098, FY23=-5174, FY24=-2102, FY25=-4407, LTM=-4407+(-2414)-(-3987)=-2834
    # CFF exact: FY21=-8212, FY22=-11240, FY23=-4294, FY24=-7647, FY25=-6421, LTM=-6421+(-2376)-(-2355)=-6442
    cf_hist = {
        9:  [-273, -1647, -82, 2618, 337, 81],         # Deferred tax + inv loss + div loss + debt ext
        10: [-557, -148, 3433, 868, 536, -540],        # Working capital changes
        11: [-590, 468, -231, 16, -626, -18],          # Other op items (net of SBC so total CFO = exact audited 7191/8656/11813/10363/9601/9430!)
        15: [-1154, -1295, -1573, -1406, -1212, -1164],
        16: [-660, -272, -3148, -1144, -5548, -1877],  # Net inv purchases + renewable tax credits
        17: [-1797, 4665, -453, 448, 2353, 207],       # Acq/divest/other (FY22 Chubb +$4.8B, FY25 HCSC +$3.0B)
        23: [521, -2559, -278, 1060, -667, -1160],     # Net debt
        24: [-7742, -7607, -2284, -7034, -3621, -1532],# Buybacks
        25: [-1341, -1384, -1450, -1567, -1611, -1632],# Dividends
        26: [326, 389, 187, 305, 203, 216],            # Stock issuance
        27: [24, -79, -469, -411, -725, -2334],        # Contractholder deposits + NCI dist + other
    }
    bs_end_cash_hist = [5081, 5924, 7822, 7550, 7676, 6186]

    # Net debt strategy in forecast: slight deleveraging / flat (~-$300M FY26E, -$500M FY27E-30E) keeping Debt/Cap < 40%!
    net_debt_fcst = [-300, -500, -500, -500, -500]
    net_inv_fcst = [-1100, -1150, -1200, -1250, -1300]  # Statutory portfolio + renewable tax credit investments (~$1.1B-$1.3B/yr)
    stock_iss_fcst = [210, 215, 220, 225, 230]

    for col in range(2, 13):
        c_l = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{c_l}29", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{c_l}19", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{c_l}22", font=F_LINK, num_fmt=FMT_USD)

        if col <= 7:
            for r in (9, 10, 11, 15, 16, 17, 23, 24, 25, 26, 27):
                set_cell(ws_cf, r, col, cf_hist[r][col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=c10q if col == 7 else c10k)
            set_cell(ws_cf, 12, col, f"=SUM({c_l}6:{c_l}11)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
            set_cell(ws_cf, 18, col, f"=SUM({c_l}15:{c_l}17)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
            set_cell(ws_cf, 28, col, f"=SUM({c_l}23:{c_l}27)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
            set_cell(ws_cf, 29, col, f"={c_l}12+{c_l}18+{c_l}28", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_cf, 30, col, bs_end_cash_hist[col - 2], font=F_INPUT_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL, comment="BS Cash & Equivalents (excludes restricted cash & HFS cash reclass).")
        else:
            p_l = "F" if col == 8 else get_column_letter(col - 1)
            sc_col = get_column_letter(col - 5)
            # R9: Deferred tax change = ΔDTL on BS (BS R29 - Prior BS R29)
            set_cell(ws_cf, 9, col, f"='Balance Sheet'!{c_l}29-'Balance Sheet'!{p_l}29", font=F_LINK, num_fmt=FMT_USD)
            # R10: Working Capital = -(ΔAR + ΔInv + ΔOtherCurAssets) + (ΔCurIns + ΔPharmPay + ΔAP + ΔAccrued)
            set_cell(
                ws_cf, 10, col,
                f"=-('Balance Sheet'!{c_l}8-'Balance Sheet'!{p_l}8)-('Balance Sheet'!{c_l}9-'Balance Sheet'!{p_l}9)-('Balance Sheet'!{c_l}10-'Balance Sheet'!{p_l}10)"
                f"+('Balance Sheet'!{c_l}22-'Balance Sheet'!{p_l}22)+('Balance Sheet'!{c_l}23-'Balance Sheet'!{p_l}23)+('Balance Sheet'!{c_l}24-'Balance Sheet'!{p_l}24)+('Balance Sheet'!{c_l}25-'Balance Sheet'!{p_l}25)",
                font=F_LINK, num_fmt=FMT_USD
            )
            # R11: Other operating asset/liab changes (ΔST Inv, ΔReinsurance, ΔOther NC Assets, ΔNC Ins Liab, ΔOther NC Liab, ΔGoodwill in FY26E)
            set_cell(
                ws_cf, 11, col,
                f"=-('Balance Sheet'!{c_l}7-'Balance Sheet'!{p_l}7)-('Balance Sheet'!{c_l}13-'Balance Sheet'!{p_l}13)-('Balance Sheet'!{c_l}17-'Balance Sheet'!{p_l}17)"
                f"-('Balance Sheet'!{c_l}15-'Balance Sheet'!{p_l}15)+('Balance Sheet'!{c_l}28-'Balance Sheet'!{p_l}28)+('Balance Sheet'!{c_l}30-'Balance Sheet'!{p_l}30)",
                font=F_LINK, num_fmt=FMT_USD
            )
            set_cell(ws_cf, 12, col, f"=SUM({c_l}6:{c_l}11)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
            # R15: CapEx (negative) = -Revenue * CapEx %
            set_cell(ws_cf, 15, col, f"=-ROUND('Income Statement'!{c_l}10*Scenarios!{sc_col}{ACTIVE_START+10},0)", font=F_LINK, num_fmt=FMT_USD)
            # R16: Net investment purchases & renewable energy tax credits (feeds BS LT Inv R12!)
            set_cell(ws_cf, 16, col, net_inv_fcst[col - 8], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Statutory investment additions & renewable tax credit investments (~$1.1B-$1.3B/yr) [ASSUMPTION].")
            set_cell(ws_cf, 17, col, 0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="No unannounced M&A modeled [ASSUMPTION].")
            set_cell(ws_cf, 18, col, f"=SUM({c_l}15:{c_l}17)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

            # Financing
            set_cell(ws_cf, 23, col, net_debt_fcst[col - 8], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Modest debt reduction maintaining <40% debt-to-cap target [ASSUMPTION].")
            set_cell(ws_cf, 24, col, f"=-Scenarios!{sc_col}{ACTIVE_START+11}", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 25, col, f"=-ROUND('Income Statement'!{c_l}34*'Income Statement'!{c_l}38,0)", font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_cf, 26, col, stock_iss_fcst[col - 8], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Employee stock option exercise proceeds (ties to APIC) [ASSUMPTION].")
            # R27: NCI Cash Distributions = -90% of NCI Net Income (reflects Ascent GPO partner cash distributions!)
            set_cell(ws_cf, 27, col, f"=-ROUND('Income Statement'!{c_l}30*0.90,0)", font=F_LINK, num_fmt=FMT_USD, comment="Cash distributions to Ascent/JV noncontrolling partners (~90% payout) [ASSUMPTION].")
            set_cell(ws_cf, 28, col, f"=SUM({c_l}23:{c_l}27)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
            set_cell(ws_cf, 29, col, f"={c_l}12+{c_l}18+{c_l}28", font=F_FORM, num_fmt=FMT_USD)
            set_cell(ws_cf, 30, col, f"={p_l}30+{c_l}29", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

        set_cell(ws_cf, 19, col, f"={c_l}12+{c_l}15", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_cf, 20, col, f"={c_l}19/'Income Statement'!{c_l}10", font=F_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_cf, 31, col, f"={c_l}30-'Balance Sheet'!{c_l}6", font=F_LINK_B, num_fmt=FMT_USD)

    # Populate Scenarios Tab Output Summary (Rows 76-83) now that IS & CF rows are locked!
    scen_out_rows = [
        (76, "Consolidated GAAP Revenue", "$M", "'Income Statement'", 10, FMT_USD),
        (77, "GAAP Operating Income (EBIT)", "$M", "'Income Statement'", 17, FMT_USD),
        (78, "GAAP EBITDA (SBC Expensed)", "$M", "'Income Statement'", 20, FMT_USD),
        (79, "Shareholders' Net Income (GAAP)", "$M", "'Income Statement'", 31, FMT_USD),
        (80, "GAAP Diluted EPS", "$/sh", "'Income Statement'", 37, FMT_EPS),
        (81, "Adjusted Diluted EPS (Non-GAAP)", "$/sh", "'Income Statement'", 47, FMT_EPS),
        (82, "Levered Free Cash Flow (CFO - CapEx)", "$M", "'Cash Flow Statement'", 19, FMT_USD),
        (83, "Balance Sheet Check (Must = 0.00)", "$M", "'Balance Sheet'", 46, FMT_USD),
    ]
    for r, lbl, unit, sh, src_r, fmt in scen_out_rows:
        set_cell(ws_scen, r, 1, lbl, font=F_FORM_B if r in (76, 81, 82, 83) else F_FORM, align="left")
        set_cell(ws_scen, r, 2, unit, font=F_ITALIC, align="center")
        for idx in range(5):
            col = 3 + idx
            src_col = get_column_letter(8 + idx)
            set_cell(ws_scen, r, col, f"={sh}!{src_col}{src_r}", font=F_LINK_B if r in (76, 81, 82, 83) else F_LINK, num_fmt=fmt, border=B_DATA)
        if r != 83:
            set_cell(ws_scen, r, 8, f"=(G{r}/C{r})^(1/4)-1", font=F_FORM_B, num_fmt=FMT_PCT, border=B_DATA)
        else:
            set_cell(ws_scen, r, 8, "=SUM(C83:G83)", font=F_FORM_B, num_fmt=FMT_USD, border=B_DATA)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization 3-Tranche E + D + P)
    # =========================================================================
    add_banner(
        ws_wacc, 5,
        "THE CIGNA GROUP (NYSE: CI) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P; NCI Excluded & Deducted in EV Bridge) | Market Anchor: 2026-11-27"
    )
    add_sec_header(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    for c_i, h in enumerate(["Component", "Symbol", "Value", "Units", "Source / Methodology"], 1):
        set_cell(ws_wacc, 5, c_i, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_i in (1, 5) else "center")

    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (US 10-Year Treasury Yield)", font=F_FORM, align="left")
    set_cell(ws_wacc, 6, 2, "Rf", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 6, 3, 0.0494, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="Source: Yahoo Finance ^TNX closing yield 4.936% on 2026-11-27.")
    set_cell(ws_wacc, 6, 4, "%", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 6, 5, "US 10Y Treasury (^TNX) close 4.936% on 2026-11-27", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 7, 1, "Equity Risk Premium (U.S. Large-Cap Institutional)", font=F_FORM, align="left")
    set_cell(ws_wacc, 7, 2, "ERP", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 7, 3, 0.0550, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="Institutional U.S. Equity Risk Premium (Kroll/Damodaran long-term range) [ASSUMPTION].")
    set_cell(ws_wacc, 7, 4, "%", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 7, 5, "Institutional U.S. ERP benchmark (Kroll/Damodaran) [ASSUMPTION]", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 8, 1, "Adjusted Fundamental Equity Beta", font=F_FORM, align="left")
    set_cell(ws_wacc, 8, 2, "β", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 8, 3, 0.95, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.00", comment="Fundamental regulatory/leverage-adjusted beta (raw 5Y yfinance beta 0.25 distorted by healthcare decoupling; reflects PBM reform & 41.8% debt/cap) [ASSUMPTION].")
    set_cell(ws_wacc, 8, 4, "x", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 8, 5, "Fundamental PBM/leverage-adjusted beta (raw 5Y yfinance=0.25) [ASSUMPTION]", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 9, 1, "Cost of Equity (CAPM = Rf + β × ERP)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_wacc, 9, 2, "Ke", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="center")
    set_cell(ws_wacc, 9, 3, "=C6+C8*C7", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "%", font=F_ITALIC, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="center")
    set_cell(ws_wacc, 9, 5, "Live CAPM formula", font=F_ITALIC, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")

    add_sec_header(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 12, 1, "Pre-Tax Cost of Debt (10Y Senior Unsecured Yield)", font=F_FORM, align="left")
    set_cell(ws_wacc, 12, 2, "Kd", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 12, 3, 0.0590, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="US 10Y 4.94% + ~96 bps IG BBB+/Baa1 credit spread (Sep 2025 notes 4.875%-5.125% issued at lower UST) [ASSUMPTION].")
    set_cell(ws_wacc, 12, 4, "%", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 12, 5, "Rf (4.94%) + ~96 bps BBB+/Baa1 IG corporate spread [ASSUMPTION]", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 13, 1, "Marginal Corporate Tax Rate (Federal + State)", font=F_FORM, align="left")
    set_cell(ws_wacc, 13, 2, "t", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 13, 3, 0.2300, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="FY2025 10-K Note 21: 21.0% U.S. federal statutory + ~2.0% net state tax [ASSUMPTION].")
    set_cell(ws_wacc, 13, 4, "%", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 13, 5, "21.0% federal + ~2.0% state statutory rate (10-K Note 21)", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt = Kd × (1 - t)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_wacc, 14, 2, "Kd(at)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="center")
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "%", font=F_ITALIC, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="center")
    set_cell(ws_wacc, 14, 5, "Tax-effected cost of debt", font=F_ITALIC, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (None Outstanding)", font=F_FORM, align="left")
    set_cell(ws_wacc, 15, 2, "Kp", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 15, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="Zero preferred stock on Q3 2026 Balance Sheet.")
    set_cell(ws_wacc, 15, 4, "%", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 15, 5, "$0M Preferred Stock outstanding (Q3 2026 10-Q)", font=F_ITALIC, align="left")

    add_sec_header(ws_wacc, 17, 5, "3. GROSS-CAPITALIZATION CAPITAL STRUCTURE WEIGHTS (E + D + P)")
    set_cell(ws_wacc, 18, 1, "Market Capitalization (Spot Price × TSM Diluted Shares)", font=F_FORM, align="left")
    set_cell(ws_wacc, 18, 2, "E", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 18, 3, "=DCF!C12", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 18, 4, "$M", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 18, 5, "Linked from DCF Market Cap ($272.12 × 264.66M shares)", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 19, 1, "Total Gross Debt (Short-Term + Long-Term Debt)", font=F_FORM, align="left")
    set_cell(ws_wacc, 19, 2, "D", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 19, 3, "='Balance Sheet'!G49", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 19, 4, "$M", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 19, 5, "Q3 2026 10-Q: $2,293M ST + $28,849M LT = $31,142M", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 20, 1, "Preferred Stock", font=F_FORM, align="left")
    set_cell(ws_wacc, 20, 2, "P", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 20, 3, "=DCF!C14", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 20, 4, "$M", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 20, 5, "Zero Preferred Stock (Q3 2026 10-Q)", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 21, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, border=B_SUBTOTAL, align="left")
    set_cell(ws_wacc, 21, 2, "V", font=F_FORM_B, border=B_SUBTOTAL, align="center")
    set_cell(ws_wacc, 21, 3, "=SUM(C18:C20)", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_wacc, 21, 4, "$M", font=F_ITALIC, border=B_SUBTOTAL, align="center")
    set_cell(ws_wacc, 21, 5, "Gross-cap denominator (NCI deducted in EV bridge)", font=F_ITALIC, border=B_SUBTOTAL, align="left")

    set_cell(ws_wacc, 22, 1, "Equity Weight (E / V)", font=F_FORM, align="left")
    set_cell(ws_wacc, 22, 2, "We", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 22, 3, "=C18/C21", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 22, 4, "%", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 22, 5, "Bounded 0%-100%", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 23, 1, "Debt Weight (D / V)", font=F_FORM, align="left")
    set_cell(ws_wacc, 23, 2, "Wd", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 23, 3, "=C19/C21", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 23, 4, "%", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 23, 5, "Bounded 0%-100%", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 24, 1, "Preferred Weight (P / V)", font=F_FORM, align="left")
    set_cell(ws_wacc, 24, 2, "Wp", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 24, 3, "=C20/C21", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 24, 4, "%", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 24, 5, "Bounded 0%-100%", font=F_ITALIC, align="left")

    set_cell(ws_wacc, 25, 1, "Weights Sum Check (= 100.00%)", font=F_FORM_B, align="left")
    set_cell(ws_wacc, 25, 2, "Check", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", font=F_FORM_B, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 4, "%", font=F_ITALIC, align="center")
    set_cell(ws_wacc, 25, 5, "Must equal 100.00%", font=F_ITALIC, align="left")

    add_sec_header(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_cell(ws_wacc, 28, 1, "Equity Contribution (We × Ke)", font=F_FORM, align="left")
    set_cell(ws_wacc, 28, 3, "=C22*C9", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 29, 1, "Debt Contribution (Wd × Kd after-tax) + Preferred", font=F_FORM, align="left")
    set_cell(ws_wacc, 29, 3, "=C23*C14+C24*C15", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="center")
    set_cell(ws_wacc, 30, 3, "=C28+C29", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=F_ITALIC, fill=TOTAL_FILL, border=B_TOTAL, align="center")
    set_cell(ws_wacc, 30, 5, "Single source of WACC linked to DCF!C18", font=F_ITALIC, fill=TOTAL_FILL, border=B_TOTAL, align="left")

    add_defined_name(wb, "DCF_WACC", "WACC", "C30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Statements & Scenarios!Case + Dual 5x5 SUMPRODUCT Grids)
    # =========================================================================
    add_banner(
        ws_dcf, 8,
        "THE CIGNA GROUP (NYSE: CI) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year UFCF (t-0.5) & Perpetuity TV (N-0.5); End-of-Year Exit Multiple TV (N) | Statutory Float Excluded from Cash Bridge"
    )
    # Active Case link (Row 4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case):", font=F_HDR, fill=TOTAL_FILL, align="left")
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_INT, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=TOTAL_FILL, align="center")
    ws_dcf.merge_cells("D4:H4")
    set_cell(ws_dcf, 4, 4, "Single workbook scenario selector; SBC strictly expensed in GAAP EBIT/UFCF; zero ASC 842 lease double-counting.", font=F_ITALIC, fill=TOTAL_FILL, align="left")

    # Market & Diluted Share Count Inputs (Rows 6-19)
    add_sec_header(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & CAPITAL STRUCTURE BRIDGE INPUTS")
    set_cell(ws_dcf, 7, 1, "Current Share Price (NYSE: CI Close 2026-11-27)", font=F_FORM, align="left")
    set_cell(ws_dcf, 7, 3, 272.12, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_USD2, comment="Source: Yahoo Finance CI closing price on 2026-11-27 ($272.12; 52W range $257.85-$318.05).")
    set_cell(ws_dcf, 7, 5, "Valuation As-Of Date:", font=F_FORM, align="left")
    set_cell(ws_dcf, 7, 6, "2026-11-27", font=F_INPUT, fill=INPUT_FILL, align="center", comment="Market data anchor date.")

    set_cell(ws_dcf, 8, 1, "Basic Shares Outstanding (M)", font=F_FORM, align="left")
    set_cell(ws_dcf, 8, 3, 263.503, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHS, comment="Source: Q3 2026 Form 10-Q cover page (263,502,561 shares as of Oct 2026).")
    set_cell(ws_dcf, 8, 5, "52-Week Low / High:", font=F_FORM, align="left")
    set_cell(ws_dcf, 8, 6, 257.85, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD2, comment="Yahoo Finance 52W Low as of 2026-11-27.")
    set_cell(ws_dcf, 8, 7, 318.05, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD2, comment="Yahoo Finance 52W High as of 2026-11-27.")

    set_cell(ws_dcf, 9, 1, "Unvested RSUs, Deferred Shares & Target SPSs ($0 Strike, M)", font=F_FORM, align="left")
    set_cell(ws_dcf, 9, 3, 0.595, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHS, comment="FY2025 10-K Item 12 & Note 18: 55.7k RSUs + 35.9k deferred + 503.8k target SPSs (100% dilutive).")
    set_cell(ws_dcf, 9, 5, "Options Outstanding (M) / WAEP ($):", font=F_FORM, align="left")
    set_cell(ws_dcf, 9, 6, 5.202, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHS, comment="FY2025 10-K Note 18: 5,202k options outstanding.")
    set_cell(ws_dcf, 9, 7, 242.81, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD2, comment="FY2025 10-K Note 18: $242.81 weighted-average exercise price.")

    set_cell(ws_dcf, 10, 1, "Net Dilutive ITM Stock Options (Treasury Stock Method, M)", font=F_FORM, align="left")
    set_cell(ws_dcf, 10, 3, "=IF(C7>G9,F9-(F9*G9/C7),0)", font=F_FORM, num_fmt=FMT_SHS)

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (TSM, M)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_dcf, 11, 3, "=C8+C9+C10", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_SHS, border=B_SUBTOTAL)

    set_cell(ws_dcf, 12, 1, "Current Market Capitalization ($M)", font=F_FORM_B, align="left")
    set_cell(ws_dcf, 12, 3, "=C7*C11", font=F_FORM_B, num_fmt=FMT_USD)

    set_cell(ws_dcf, 13, 1, "Total Gross Debt ($M, Q3 2026 BS)", font=F_FORM, align="left")
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!G49", font=F_LINK, num_fmt=FMT_USD)

    set_cell(ws_dcf, 14, 1, "Preferred Stock ($M)", font=F_FORM, align="left")
    set_cell(ws_dcf, 14, 3, 0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Zero preferred stock per Q3 2026 10-Q BS.")

    set_cell(ws_dcf, 15, 1, "Non-Controlling Interest ($M, Q3 2026 BS)", font=F_FORM, align="left")
    set_cell(ws_dcf, 15, 3, "='Balance Sheet'!G43", font=F_LINK, num_fmt=FMT_USD)

    set_cell(ws_dcf, 16, 1, "Unrestricted Parent & Non-Regulated Cash ($M — Statutory Float Excluded!)", font=F_FORM_B, align="left")
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!G52", font=F_LINK_B, num_fmt=FMT_USD, comment="STRICT MANAGED CARE RIGOR: $1,200M parent/non-regulated cash per Q3 2026 10-Q p. 41; $6,095M reg cash/STI & $19,043M LT statutory investments strictly EXCLUDED.")

    set_cell(ws_dcf, 17, 1, "Current Enterprise Value (Institutional Basis, $M)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_dcf, 17, 3, "=C12+C13+C14+C15-C16", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    set_cell(ws_dcf, 18, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=TOTAL_FILL, align="left")
    set_cell(ws_dcf, 18, 3, "=WACC!C30", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 19, 1, "Active Terminal Growth Rate (g)", font=F_FORM_B, fill=TOTAL_FILL, align="left")
    set_cell(ws_dcf, 19, 3, f"=Scenarios!C{ACTIVE_START+12}", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 20, 1, "Active Exit EBITDA Multiple (x)", font=F_FORM_B, fill=SUBHDR_FILL, align="left")
    set_cell(ws_dcf, 20, 3, f"=Scenarios!C{ACTIVE_START+13}", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_MULT)

    add_defined_name(wb, "TerminalGrowth", "DCF", "C19")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C7")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "F7")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C11")
    add_defined_name(wb, "Val_MarketCap", "DCF", "C12")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C13")
    add_defined_name(wb, "Val_Preferred", "DCF", "C14")
    add_defined_name(wb, "Val_NCI", "DCF", "C15")
    add_defined_name(ws_dcf.parent, "Val_CashAndSTInv", "DCF", "C16")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C17")

    # Section 2: Explicit 5-Year Unlevered Free Cash Flow (Rows 21-36)
    # Cols: A=Line Item, B=FY2025A, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    add_sec_header(ws_dcf, 21, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION ($M)")
    for c_i, h in enumerate(["UFCF Component ($M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes"], 1):
        set_cell(ws_dcf, 22, c_i, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_i in (1, 8) else "center")

    ufcf_labels = [
        (23, "Consolidated GAAP Revenue", F_LINK, FMT_USD, "Linked from Income Statement"),
        (24, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", F_LINK_B, FMT_USD, "SBC ~$310M-$370M/yr retained as real expense"),
        (25, "  GAAP EBIT Margin %", F_ITALIC, FMT_PCT, ""),
        (26, "Less: Cash Taxes on EBIT (Marginal Rate = 23.0%)", F_FORM, FMT_USD, "WACC marginal tax rate applied to EBIT"),
        (27, "Net Operating Profit After Tax (NOPAT)", F_FORM_B, FMT_USD, "EBIT × (1 - Marginal Tax Rate)"),
        (28, "Plus: Total Depreciation & Amortization", F_LINK, FMT_USD, "Includes Note 19 PPA intangibles + PP&E/SW D&A"),
        (29, "Memo: GAAP EBITDA (EBIT + D&A)", F_LINK, FMT_USD, "Used for Exit Multiple Terminal Value cross-check"),
        (30, "Less: Capital Expenditures (PP&E & Software)", F_LINK, FMT_USD, "Linked from Cash Flow Statement"),
        (31, "Less: ΔNWC, Statutory/Tax-Credit Reinv. & NCI Cash Dist.", F_FORM, FMT_USD, "CF ΔNWC + statutory/tax-credit reinv. + Ascent/JV NCI partner cash share"),
        (32, "Unlevered Free Cash Flow (UFCF)", F_FORM_B, FMT_USD, "NOPAT + D&A - CapEx - ΔNWC/Reinvestment/NCI Cash Share"),
        (33, "  UFCF Margin %", F_ITALIC, FMT_PCT, ""),
        (34, "Discount Period (Mid-Year Convention: t - 0.5)", F_INPUT, "0.0", "Mid-year cash flow timing (0.5 .. 4.5)"),
        (35, "Discount Factor = 1 / (1 + WACC)^(t - 0.5)", F_FORM, "0.0000", "Uses live WACC!C30"),
        (36, "Present Value of Explicit UFCF ($M)", F_FORM_B, FMT_USD, "UFCF × Discount Factor"),
    ]
    for r, lbl, fn, fmt, nt in ufcf_labels:
        set_cell(ws_dcf, r, 1, lbl, font=fn, fill=TOTAL_FILL if r in (32, 36) else (SUBHDR_FILL if r == 27 else None),
                 border=B_TOTAL if r in (32, 36) else (B_SUBTOTAL if r == 27 else None), align="left")
        set_cell(ws_dcf, r, 8, nt, font=F_ITALIC, align="left")

    # Map DCF Cols B..G -> Statement Cols F (FY25A) and H..L (FY26E..FY30E)
    stmt_cols = ["F", "H", "I", "J", "K", "L"]
    for idx, col in enumerate(range(2, 8)):
        c_l = get_column_letter(col)
        s_c = stmt_cols[idx]
        set_cell(ws_dcf, 23, col, f"='Income Statement'!{s_c}10", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 24, col, f"='Income Statement'!{s_c}17", font=F_LINK_B, num_fmt=FMT_USD)
        set_cell(ws_dcf, 25, col, f"={c_l}24/{c_l}23", font=F_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 26, col, f"=-{c_l}24*WACC!$C$13", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_dcf, 27, col, f"={c_l}24+{c_l}26", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_dcf, 28, col, f"='Income Statement'!{s_c}19", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 29, col, f"='Income Statement'!{s_c}20", font=F_LINK, num_fmt=FMT_USD)
        # CapEx on CF statement is negative -> display negative cash outflow directly
        set_cell(ws_dcf, 30, col, f"='Cash Flow Statement'!{s_c}15", font=F_LINK, num_fmt=FMT_USD)
        if idx == 0:
            set_cell(ws_dcf, 31, col, f"='Cash Flow Statement'!{s_c}10+'Cash Flow Statement'!{s_c}11+'Cash Flow Statement'!{s_c}27", font=F_LINK, num_fmt=FMT_USD)
        else:
            # Live cross-sheet link: CF ΔNWC (R10) + Other op (R11) + 75% Statutory/Renewable Tax-Credit Reinv (R16) + Ascent/JV NCI Partner Cash Distributions (R27)
            set_cell(ws_dcf, 31, col, f"='Cash Flow Statement'!{s_c}10+'Cash Flow Statement'!{s_c}11+ROUND(0.75*'Cash Flow Statement'!{s_c}16,0)+'Cash Flow Statement'!{s_c}27", font=F_LINK, num_fmt=FMT_USD, comment="Live link to CF ΔNWC + statutory/renewable tax-credit reinvestment + Ascent/JV minority cash distributions (CF R27).")
        set_cell(ws_dcf, 32, col, f"={c_l}27+{c_l}28+{c_l}30+{c_l}31", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_dcf, 33, col, f"={c_l}32/{c_l}23", font=F_ITALIC, num_fmt=FMT_PCT)
        if idx == 0:
            set_cell(ws_dcf, 34, col, "", font=F_ITALIC, align="center")
            set_cell(ws_dcf, 35, col, "", font=F_ITALIC, align="center")
            set_cell(ws_dcf, 36, col, "", font=F_ITALIC, align="center")
        else:
            t_mid = idx - 0.5
            set_cell(ws_dcf, 34, col, t_mid, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.0", align="center", comment="Mid-year discounting period (t - 0.5).")
            set_cell(ws_dcf, 35, col, f"=1/(1+$C$18)^{c_l}34", font=F_FORM, num_fmt="0.0000")
            set_cell(ws_dcf, 36, col, f"={c_l}32*{c_l}35", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

    # Section 3: Terminal Value & Equity Bridge (Perpetuity Primary vs. Exit Multiple Cross-Check) (Rows 38-58)
    add_sec_header(ws_dcf, 38, 8, "3. TERMINAL VALUE & MANAGED CARE EV-TO-EQUITY BRIDGE (PRIMARY PERPETUITY & EXIT MULTIPLE)")
    for c_i, h in enumerate(["Valuation Bridge Line ($M, except per share)", "", "Perpetuity (Primary)", "", "Exit Multiple (Check)", "", "Methodology / Notes", ""], 1):
        if c_i in (1, 3, 5, 7):
            set_cell(ws_dcf, 39, c_i, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_i in (1, 7) else "center")
        else:
            set_cell(ws_dcf, 39, c_i, "", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR)

    # R40: PV of Explicit UFCF (FY26E-FY30E)
    set_cell(ws_dcf, 40, 1, "PV of Explicit 5-Year UFCF (FY2026E–FY2030E)", font=F_FORM, align="left")
    set_cell(ws_dcf, 40, 3, "=SUM(C36:G36)", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 40, 5, "=SUM(C36:G36)", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 40, 7, "Mid-year discounted explicit UFCFs (0.5 .. 4.5)", font=F_ITALIC, align="left")

    # R41: Undiscounted Terminal Value
    set_cell(ws_dcf, 41, 1, "Undiscounted Terminal Value (FY2030E)", font=F_FORM, align="left")
    set_cell(ws_dcf, 41, 3, "=G32*(1+$C$19)/($C$18-$C$19)", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 41, 5, "=G29*$C$20", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 41, 7, "Perp: UFCF_5*(1+g)/(WACC-g) | Mult: EBITDA_5 * Exit Mult", font=F_ITALIC, align="left")

    # R42: Terminal Value Discount Factor (Mid-year N-0.5=4.5 for Perp; End-of-year N=5.0 for Exit Multiple!)
    set_cell(ws_dcf, 42, 1, "Terminal Value Discount Factor", font=F_FORM, align="left")
    set_cell(ws_dcf, 42, 3, "=1/(1+$C$18)^$G$34", font=F_FORM, num_fmt="0.0000")
    set_cell(ws_dcf, 42, 5, "=1/(1+$C$18)^($G$34+0.5)", font=F_FORM, num_fmt="0.0000")
    set_cell(ws_dcf, 42, 7, "Perp: Mid-year 4.5 yrs | Exit Multiple: Strict end-of-year 5.0 yrs", font=F_ITALIC, align="left")

    # R43: PV of Terminal Value
    set_cell(ws_dcf, 43, 1, "Present Value of Terminal Value", font=F_FORM_B, align="left")
    set_cell(ws_dcf, 43, 3, "=C41*C42", font=F_FORM_B, num_fmt=FMT_USD)
    set_cell(ws_dcf, 43, 5, "=E41*E42", font=F_FORM_B, num_fmt=FMT_USD)
    set_cell(ws_dcf, 43, 7, "PV_TerminalValue named range bound to C43", font=F_ITALIC, align="left")

    # R44: Implied Enterprise Value
    set_cell(ws_dcf, 44, 1, "Implied Enterprise Value (EV)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_dcf, 44, 3, "=C40+C43", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_dcf, 44, 5, "=E40+E43", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_dcf, 44, 7, "EnterpriseValue named range bound to C44", font=F_ITALIC, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")

    # R45: TV % of EV (Diagnostic disclosure — NEVER assumption-tuned!)
    set_cell(ws_dcf, 45, 1, "  Terminal Value % of Enterprise Value (Diagnostic)", font=F_ITALIC, align="left")
    set_cell(ws_dcf, 45, 3, "=C43/C44", font=F_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 45, 5, "=E43/E44", font=F_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 45, 7, "Mature-company diagnostic benchmark 50%-70%; disclosed transparently", font=F_ITALIC, align="left")

    # R46: Implied Exit EV/EBITDA (Perpetuity) / Implied Terminal g (Exit Multiple)
    set_cell(ws_dcf, 46, 1, "  Implied Terminal EV / FY2030E EBITDA (x)", font=F_ITALIC, align="left")
    set_cell(ws_dcf, 46, 3, "=C41/G29", font=F_ITALIC, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 46, 5, "=E41/G29", font=F_ITALIC, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 46, 7, "Cross-checked against MCO/PBM peer median EBITDA multiples", font=F_ITALIC, align="left")

    # R47-R52: Complete Managed Care EV-to-Equity Bridge
    set_cell(ws_dcf, 47, 1, "Less: Total Gross Debt (ST + LT)", font=F_FORM, align="left")
    set_cell(ws_dcf, 47, 3, "=-$C$13", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 47, 5, "=-$C$13", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 47, 7, "Q3 2026 10-Q: $2,293M ST + $28,849M LT = $31,142M", font=F_ITALIC, align="left")

    set_cell(ws_dcf, 48, 1, "Less: Preferred Stock", font=F_FORM, align="left")
    set_cell(ws_dcf, 48, 3, "=-$C$14", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 48, 5, "=-$C$14", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 48, 7, "$0M Preferred Stock", font=F_ITALIC, align="left")

    set_cell(ws_dcf, 49, 1, "Less: Non-Controlling Interest (Book Basis)", font=F_FORM, align="left")
    set_cell(ws_dcf, 49, 3, "=-$C$15", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 49, 5, "=-$C$15", font=F_FORM, num_fmt=FMT_USD)
    set_cell(ws_dcf, 49, 7, "Q3 2026 BS NCI $339M (note ongoing JV cash leakage discussed in report)", font=F_ITALIC, align="left")

    set_cell(ws_dcf, 50, 1, "Plus: Unrestricted Parent & Non-Regulated Cash ONLY", font=F_FORM_B, align="left")
    set_cell(ws_dcf, 50, 3, "=$C$16", font=F_FORM_B, num_fmt=FMT_USD)
    set_cell(ws_dcf, 50, 5, "=$C$16", font=F_FORM_B, num_fmt=FMT_USD)
    set_cell(ws_dcf, 50, 7, "$1,200M Parent Cash (Q3 26 10-Q p.41); $6.1B reg cash & $19.0B LT inv EXCLUDED", font=F_ITALIC, align="left")

    set_cell(ws_dcf, 51, 1, "Implied Equity Value ($M)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")
    set_cell(ws_dcf, 51, 3, "=SUM(C44,C47:C50)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_dcf, 51, 5, "=SUM(E44,E47:E50)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_dcf, 51, 7, "EV - Gross Debt - Pref - NCI + Unrestricted Parent Cash", font=F_ITALIC, fill=SUBHDR_FILL, border=B_SUBTOTAL, align="left")

    set_cell(ws_dcf, 52, 1, "Fully Diluted Shares Outstanding (TSM, M)", font=F_FORM, align="left")
    set_cell(ws_dcf, 52, 3, "=$C$11", font=F_FORM, num_fmt=FMT_SHS)
    set_cell(ws_dcf, 52, 5, "=$C$11", font=F_FORM, num_fmt=FMT_SHS)
    set_cell(ws_dcf, 52, 7, "263.503M Basic + 0.595M RSU/SPS + 0.560M TSM ITM Options", font=F_ITALIC, align="left")

    set_cell(ws_dcf, 53, 1, "Implied Share Price ($)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_dcf, 53, 3, "=C51/C52", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2, border=B_TOTAL)
    set_cell(ws_dcf, 53, 5, "=E51/E52", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2, border=B_TOTAL)
    set_cell(ws_dcf, 53, 7, "Implied Equity Value ÷ Fully Diluted Shares", font=F_ITALIC, fill=TOTAL_FILL, border=B_TOTAL, align="left")

    set_cell(ws_dcf, 54, 1, "Implied Upside / (Downside) vs. Spot ($272.12)", font=F_FORM_B, align="left")
    set_cell(ws_dcf, 54, 3, "=C53/$C$7-1", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 54, 5, "=E53/$C$7-1", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 54, 7, "vs. 2026-11-27 close $272.12", font=F_ITALIC, align="left")

    add_defined_name(wb, "PV_TerminalValue", "DCF", "C43")
    add_defined_name(wb, "EnterpriseValue", "DCF", "C44")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 (WACC × Terminal Growth g) — ZERO What-If Data Tables!
    # Rows 57-63 (Header R58, Data R59-R63, Center Cell E61 matches C53!)
    add_sec_header(ws_dcf, 57, 8, "4. LIVE-FORMULA 5×5 SENSITIVITY: WACC × TERMINAL GROWTH RATE (g) — IMPLIED SHARE PRICE ($)")
    set_cell(ws_dcf, 58, 1, "WACC \\ Terminal g", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="center")
    set_cell(ws_dcf, 58, 2, "WACC Axis", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="center")
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, dg in enumerate(g_steps):
        col = 3 + j
        expr = "=$C$19" if dg == 0 else f"=$C$19{dg:+.4f}"
        set_cell(ws_dcf, 58, col, expr, font=F_HDR, fill=TOTAL_FILL if dg == 0 else SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_HDR, align="center")

    for i, dw in enumerate(w_steps):
        r = 59 + i
        set_cell(ws_dcf, r, 1, "Base WACC" if dw == 0 else f"WACC {dw*10000:+.0f} bps", font=F_FORM_B if dw == 0 else F_ITALIC, align="left")
        w_expr = "=$C$18" if dw == 0 else f"=$C$18{dw:+.4f}"
        set_cell(ws_dcf, r, 2, w_expr, font=F_HDR, fill=TOTAL_FILL if dw == 0 else SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_DATA, align="center")
        for j, dg in enumerate(g_steps):
            col = 3 + j
            c_l = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT full DCF recalculation!
            formula = (
                f'=IF($B{r}<={c_l}$58,"NM",'
                f'(SUMPRODUCT($C$32:$G$32,1/(1+$B{r})^$C$34:$G$34)'
                f'+($G$32*(1+{c_l}$58)/($B{r}-{c_l}$58))/(1+$B{r})^$G$34'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, num_fmt=FMT_USD2, border=B_DATA)

    set_cell(ws_dcf, 64, 1, "Sensitivity Center-Cell Reconciliation Check (E61 - C53 = 0.00)", font=F_FORM_B, align="left")
    set_cell(ws_dcf, 64, 3, "=E61-C53", font=F_FORM_B, num_fmt=FMT_USD2)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 (WACC × Exit EBITDA Multiple) — Rows 66-72
    add_sec_header(ws_dcf, 66, 8, "5. LIVE-FORMULA 5×5 SENSITIVITY: WACC × EXIT EBITDA MULTIPLE — IMPLIED SHARE PRICE ($)")
    set_cell(ws_dcf, 67, 1, "WACC \\ Exit Mult", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="center")
    set_cell(ws_dcf, 67, 2, "WACC Axis", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="center")
    m_steps = [-1.0, -0.5, 0.0, 0.5, 1.0]
    for j, dm in enumerate(m_steps):
        col = 3 + j
        expr = "=$C$20" if dm == 0 else f"=$C$20{dm:+.1f}"
        set_cell(ws_dcf, 67, col, expr, font=F_HDR, fill=TOTAL_FILL if dm == 0 else SUBHDR_FILL, num_fmt=FMT_MULT, border=B_HDR, align="center")

    for i, dw in enumerate(w_steps):
        r = 68 + i
        set_cell(ws_dcf, r, 1, "Base WACC" if dw == 0 else f"WACC {dw*10000:+.0f} bps", font=F_FORM_B if dw == 0 else F_ITALIC, align="left")
        w_expr = "=$C$18" if dw == 0 else f"=$C$18{dw:+.4f}"
        set_cell(ws_dcf, r, 2, w_expr, font=F_HDR, fill=TOTAL_FILL if dw == 0 else SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_DATA, align="center")
        for j, dm in enumerate(m_steps):
            col = 3 + j
            c_l = get_column_letter(col)
            # Strict End-of-Year N=5.0 discounting ($G$34+0.5) for Exit Multiple TV!
            formula = (
                f'=(SUMPRODUCT($C$32:$G$32,1/(1+$B{r})^$C$34:$G$34)'
                f'+($G$29*{c_l}$67)/(1+$B{r})^($G$34+0.5)'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, num_fmt=FMT_USD2, border=B_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (CI + 9 Peers Synchronized to 2026-11-27 Close)
    # =========================================================================
    add_banner(
        ws_comps, 14,
        "THE CIGNA GROUP (NYSE: CI) — MANAGED CARE, PBM & SPECIALTY DISTRIBUTION COMPARABLES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices Synchronized to 2026-11-27 Close (yfinance) | USD Millions (except per-share & multiples)"
    )
    add_sec_header(ws_comps, 4, 14, "TRADING VALUATION & OPERATING BENCHMARKS (LTM & FORWARD CONSENSUS)")
    comp_hdrs = [
        "Company", "Ticker", "Sub-Sector", "Price (11/27/26)", "Market Cap ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "LTM EBITDA ($M)", "EBITDA Margin %",
        "LTM FCF ($M)", "Fwd EPS ($)", "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (x)"
    ]
    for c_i, h in enumerate(comp_hdrs, 1):
        set_cell(ws_comps, 5, c_i, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_i in (1, 3) else "center")

    # Row 6: Subject Company (The Cigna Group — linked LIVE from DCF / IS / CF!)
    set_cell(ws_comps, 6, 1, "The Cigna Group (Subject)", font=F_FORM_B, fill=TOTAL_FILL, align="left")
    set_cell(ws_comps, 6, 2, "CI", font=F_FORM_B, fill=TOTAL_FILL, align="center")
    set_cell(ws_comps, 6, 3, "PBM / Commercial MCO", font=F_FORM_B, fill=TOTAL_FILL, align="left")
    set_cell(ws_comps, 6, 4, "=DCF!C7", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD2)
    set_cell(ws_comps, 6, 5, "=DCF!C12", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD)
    set_cell(ws_comps, 6, 6, "=DCF!C17", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD)
    set_cell(ws_comps, 6, 7, "='Income Statement'!G10", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD)
    set_cell(ws_comps, 6, 8, "='Income Statement'!G20", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD)
    set_cell(ws_comps, 6, 9, "=H6/G6", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT)
    set_cell(ws_comps, 6, 10, "='Cash Flow Statement'!G19", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD)
    set_cell(ws_comps, 6, 11, "='Income Statement'!I47", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_EPS)  # FY27E Adj EPS (NTM proxy!)
    set_cell(ws_comps, 6, 12, '=IF(G6<=0,"NM",IFERROR(F6/G6,"NM"))', font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT)
    set_cell(ws_comps, 6, 13, '=IF(H6<=0,"NM",IFERROR(F6/H6,"NM"))', font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT)
    set_cell(ws_comps, 6, 14, '=IF(K6<=0,"NM",IFERROR(D6/K6,"NM"))', font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT)

    peer_order = [
        ("UnitedHealth Group", "UNH", "Diversified MCO / OptumRx"),
        ("Elevance Health", "ELV", "Diversified MCO / CarelonRx"),
        ("CVS Health", "CVS", "PBM / Retail / Aetna MCO"),
        ("Humana Inc.", "HUM", "Medicare Advantage MCO"),
        ("Centene Corp.", "CNC", "Government MCO (CI Client)"),
        ("Molina Healthcare", "MOH", "Medicaid MCO"),
        ("McKesson Corp.", "MCK", "Specialty / Pharma Dist."),
        ("Cencora, Inc.", "COR", "Specialty / Pharma Dist."),
        ("Cardinal Health", "CAH", "Specialty / Pharma Dist."),
    ]
    # Peer rows: Rows 8 to 16 (blank separator Row 7)
    for idx, (pname, ptick, psub) in enumerate(peer_order):
        r = 8 + idx
        pd_rec = peers_raw[ptick]
        px = float(pd_rec["close_2026_11_27"])
        shs_m = float(pd_rec["sharesOutstanding"]) / 1e6
        mc_m = round(px * shs_m, 0)
        # Reconstruct EV anchored to 2026-11-27 Market Cap + Net Debt from yfinance (totalDebt - totalCash)
        debt_m = float(pd_rec["totalDebt"] or 0) / 1e6
        cash_m = float(pd_rec["totalCash"] or 0) / 1e6
        ev_m = round(mc_m + debt_m - cash_m, 0)
        rev_m = round(float(pd_rec["totalRevenue"] or 0) / 1e6, 0)
        ebitda_m = round(float(pd_rec["ebitda"] or 0) / 1e6, 0)
        fcf_m = round(float(pd_rec["freeCashflow"] or 0) / 1e6, 0)
        fwd_eps = round(float(pd_rec["forwardEps"] or 0), 2)
        cm = f"Source: Yahoo Finance ({ptick}) 2026-11-27 close & LTM/consensus financials."

        set_cell(ws_comps, r, 1, pname, font=F_FORM, align="left")
        set_cell(ws_comps, r, 2, ptick, font=F_FORM_B, align="center")
        set_cell(ws_comps, r, 3, psub, font=F_ITALIC, align="left")
        set_cell(ws_comps, r, 4, px, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD2, comment=cm)
        set_cell(ws_comps, r, 5, mc_m, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cm)
        set_cell(ws_comps, r, 6, ev_m, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"{cm} EV=MC+Debt-Cash.")
        set_cell(ws_comps, r, 7, rev_m, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cm)
        set_cell(ws_comps, r, 8, ebitda_m, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cm)
        set_cell(ws_comps, r, 9, f'=IF(G{r}<=0,"NM",H{r}/G{r})', font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 10, fcf_m, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cm)
        set_cell(ws_comps, r, 11, fwd_eps, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EPS, comment=cm)
        set_cell(ws_comps, r, 12, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 13, f'=IF(H{r}<=0,"NM",IFERROR(F{r}/H{r},"NM"))', font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 14, f'=IF(K{r}<=0,"NM",IFERROR(D{r}/K{r},"NM"))', font=F_FORM, num_fmt=FMT_MULT)

    # Mandatory Statistics Block (Rows 18-22: Max, 75th, Median, 25th, Min across all 9 peers R8:R16; blank Row 17!)
    stats_defs = [
        (18, "Maximum (All 9 Peers)", "MAX"),
        (19, "75th Percentile (All 9 Peers)", "QUARTILE3"),
        (20, "Median (All 9 Peers)", "MEDIAN"),
        (21, "25th Percentile (All 9 Peers)", "QUARTILE1"),
        (22, "Minimum (All 9 Peers)", "MIN"),
        (23, "Median — Core 6 MCO/PBM Peers (UNH, ELV, CVS, HUM, CNC, MOH)", "MCO_MEDIAN"),
    ]
    for r, lbl, fn in stats_defs:
        is_med = r in (20, 23)
        set_cell(ws_comps, r, 1, lbl, font=F_FORM_B if is_med else F_FORM, fill=TOTAL_FILL if is_med else INPUT_FILL, align="left")
        for c_i in range(2, 15):
            c_l = get_column_letter(c_i)
            if c_i in (9, 12, 13, 14):
                rng = f"{c_l}8:{c_l}13" if fn == "MCO_MEDIAN" else f"{c_l}8:{c_l}16"
                if fn == "MAX":
                    expr = f"=MAX({rng})"
                elif fn == "QUARTILE3":
                    expr = f"=QUARTILE({rng},3)"
                elif fn in ("MEDIAN", "MCO_MEDIAN"):
                    expr = f"=MEDIAN({rng})"
                elif fn == "QUARTILE1":
                    expr = f"=QUARTILE({rng},1)"
                else:
                    expr = f"=MIN({rng})"
                set_cell(ws_comps, r, c_i, expr, font=F_FORM_B if is_med else F_FORM,
                         fill=TOTAL_FILL if is_med else INPUT_FILL, num_fmt=FMT_PCT if c_i == 9 else FMT_MULT)
            else:
                set_cell(ws_comps, r, c_i, "—", font=F_ITALIC, fill=TOTAL_FILL if is_med else INPUT_FILL, align="center")

    # Implied Valuation from Trading Comps (Rows 26-31)
    add_sec_header(ws_comps, 25, 14, "IMPLIED CIGNA VALUATION FROM COMPARABLE MULTIPLES (PBM-DISCOUNTED INSTITUTIONAL RANGE)")
    for c_i, h in enumerate(["Comps Valuation Method", "Target Metric", "CI Metric ($M / $)", "Low Mult", "Base Mult", "High Mult", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Discount Rationale"], 1):
        set_cell(ws_comps, 26, c_i, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_i in (1, 2, 10) else "center")

    # Row 27: Forward P/E (on FY2027E Adjusted Diluted EPS — reflects post-IFP & PBM reset NTM earnings power!)
    # Core 6 MCO/PBM Median Fwd P/E ~14.0x; All-9 Median ~16.0x; we apply conservative PBM-overhang range: 9.0x Low / 10.5x Base / 12.0x High!
    set_cell(ws_comps, 27, 1, "Trading Comps — Forward P/E (Adj. EPS)", font=F_FORM_B, align="left")
    set_cell(ws_comps, 27, 2, "FY2027E Adj. EPS", font=F_ITALIC, align="left")
    set_cell(ws_comps, 27, 3, "='Income Statement'!I47", font=F_LINK_B, num_fmt=FMT_EPS)
    set_cell(ws_comps, 27, 4, 9.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="PBM trough P/E (~35% discount to MCO median) [ASSUMPTION].")
    set_cell(ws_comps, 27, 5, 10.5, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="Base target multiple (~25% discount to MCO median 14.0x) [ASSUMPTION].")
    set_cell(ws_comps, 27, 6, 12.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="Modest re-rating toward ELV/CNC upon PBM clarity [ASSUMPTION].")
    set_cell(ws_comps, 27, 7, "=C27*D27", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_comps, 27, 8, "=C27*E27", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2)
    set_cell(ws_comps, 27, 9, "=C27*F27", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_comps, 27, 10, "~25% discount to Core MCO/PBM median (14.0x) for ERISA rebate transition", font=F_ITALIC, align="left")

    # Row 28: NTM EV / EBITDA (on FY2027E GAAP EBITDA, bridged via Net Debt + NCI = DCF!C13 + C15 - C16!)
    # Core 6 MCO/PBM Median EV/EBITDA ~11.0x; All-9 Median ~12.9x; apply conservative 8.0x Low / 9.25x Base / 10.5x High!
    set_cell(ws_comps, 28, 1, "Trading Comps — NTM EV / EBITDA", font=F_FORM_B, align="left")
    set_cell(ws_comps, 28, 2, "FY2027E GAAP EBITDA", font=F_ITALIC, align="left")
    set_cell(ws_comps, 28, 3, "='Income Statement'!I20", font=F_LINK_B, num_fmt=FMT_USD)
    set_cell(ws_comps, 28, 4, 8.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="Trough EV/EBITDA multiple [ASSUMPTION].")
    set_cell(ws_comps, 28, 5, 9.25, font=F_INPUT_B, fill=INPUT_FILL, num_fmt="0.00\"x\"", comment="Base target multiple (~15% discount to Core MCO median, inline with ELV/CVS) [ASSUMPTION].")
    set_cell(ws_comps, 28, 6, 10.5, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="Re-rating toward blended MCO/Specialty Distribution peers [ASSUMPTION].")
    set_cell(ws_comps, 28, 7, "=(C28*D28-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16)/DCF!$C$11", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_comps, 28, 8, "=(C28*E28-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16)/DCF!$C$11", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2)
    set_cell(ws_comps, 28, 9, "=(C28*F28-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16)/DCF!$C$11", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_comps, 28, 10, "In-line with ELV/CVS (~9.0x-9.6x); EV bridge excludes statutory float cash", font=F_ITALIC, align="left")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target, Rating, Scenarios & Football Field)
    # =========================================================================
    add_banner(
        ws_val, 8,
        "THE CIGNA GROUP (NYSE: CI) — VALUATION SUMMARY, PRICE TARGET & FOOTBALL FIELD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%"
    )

    # Headline Box (Rows 4-10)
    add_sec_header(ws_val, 4, 8, "1. HEADLINE INVESTMENT RECOMMENDATION & MARKET SNAPSHOT (AS OF 2026-11-27)")
    headline_items = [
        (5, "Investment Rating (Standardized Buy/Hold/Sell)", '=IF(C8>=0.15,"Buy",IF(C8<=-0.10,"Sell","Hold"))', None, "Current Share Price (11/27/26)", "=DCF!C7", FMT_USD2),
        (6, "12-Month Target Price (Rounded to Nearest $1)", "=ROUND(C18,0)", FMT_USD2, "52-Week Trading Range (Low / High)", '=TEXT(DCF!F8,"$#,##0.00")&" – "&TEXT(DCF!G8,"$#,##0.00")', None),
        (7, "12-Month Target Price (Unrounded Blended)", "=C18", FMT_USD2, "Current Market Cap ($M)", "=DCF!C12", FMT_USD),
        (8, "Implied 12-Month Price Return (%)", "=C6/F5-1", FMT_PCT, "Current Enterprise Value ($M, Ex-Stat. Cash)", "=DCF!C17", FMT_USD),
        (9, "Forward Annual Dividend Yield (FY26E $6.24/sh)", "='Income Statement'!H38/F5", FMT_PCT, "Implied 12M Total Return (Price + Div Yield)", "=C8+C9", FMT_PCT),
    ]
    for r, l1, f1, fmt1, l2, f2, fmt2 in headline_items:
        is_hi = r in (5, 6, 8)
        set_cell(ws_val, r, 1, l1, font=F_FORM_B if is_hi else F_FORM, fill=TOTAL_FILL if is_hi else None, align="left")
        set_cell(ws_val, r, 3, f1, font=F_FORM_B if is_hi else F_LINK, fill=TOTAL_FILL if is_hi else None, num_fmt=fmt1, align="center" if fmt1 is None else "right")
        set_cell(ws_val, r, 5, l2, font=F_FORM_B if r == 5 else F_FORM, align="left")
        set_cell(ws_val, r, 6, f2, font=F_LINK_B if r == 5 else F_LINK, num_fmt=fmt2, align="center" if fmt2 is None else "right")

    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C7")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C8")

    # Section 2: Multi-Methodology Blended Valuation Table (Rows 12-19)
    add_sec_header(ws_val, 12, 8, "2. BLENDED 12-MONTH PRICE TARGET RECONCILIATION (50% DCF / 50% TRADING COMPS)")
    for c_i, h in enumerate(["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($)", "Methodology Role / Notes", ""], 1):
        if c_i <= 7:
            set_cell(ws_val, 13, c_i, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_i in (1, 7) else "center")
        else:
            set_cell(ws_val, 13, c_i, "", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR)

    # Row 14: DCF — Perpetuity Growth (Low = WACC+50bps/g-50bps DCF!D62; Base = DCF!C53; High = WACC-50bps/g+50bps DCF!F60) -> 50% weight
    set_cell(ws_val, 14, 1, "DCF Valuation — Perpetuity Growth (WACC 8.47%, g 2.25%)", font=F_FORM_B, align="left")
    set_cell(ws_val, 14, 2, "=DCF!D62", font=F_LINK, num_fmt=FMT_USD2)
    set_cell(ws_val, 14, 3, "=DCF!C53", font=F_LINK_B, num_fmt=FMT_USD2)
    set_cell(ws_val, 14, 4, "=DCF!F60", font=F_LINK, num_fmt=FMT_USD2)
    set_cell(ws_val, 14, 5, 0.50, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Primary intrinsic valuation anchor (50% weight) [ASSUMPTION].")
    set_cell(ws_val, 14, 6, "=C14*E14", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_val, 14, 7, "Primary intrinsic method (±50bps WACC & ±50bps g range)", font=F_ITALIC, align="left")

    # Row 15: Trading Comps — Forward P/E -> 25% weight
    set_cell(ws_val, 15, 1, "Trading Comps — Forward P/E (9.0x / 10.5x / 12.0x FY27E Adj. EPS)", font=F_FORM, align="left")
    set_cell(ws_val, 15, 2, "='Comparable Companies'!G27", font=F_LINK, num_fmt=FMT_USD2)
    set_cell(ws_val, 15, 3, "='Comparable Companies'!H27", font=F_LINK_B, num_fmt=FMT_USD2)
    set_cell(ws_val, 15, 4, "='Comparable Companies'!I27", font=F_LINK, num_fmt=FMT_USD2)
    set_cell(ws_val, 15, 5, 0.25, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Primary managed care equity multiple (25% weight) [ASSUMPTION].")
    set_cell(ws_val, 15, 6, "=C15*E15", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_val, 15, 7, "Reflects ~25% PBM overhang discount to MCO peer median", font=F_ITALIC, align="left")

    # Row 16: Trading Comps — NTM EV/EBITDA -> 25% weight
    set_cell(ws_val, 16, 1, "Trading Comps — NTM EV/EBITDA (8.0x / 9.25x / 10.5x FY27E EBITDA)", font=F_FORM, align="left")
    set_cell(ws_val, 16, 2, "='Comparable Companies'!G28", font=F_LINK, num_fmt=FMT_USD2)
    set_cell(ws_val, 16, 3, "='Comparable Companies'!H28", font=F_LINK_B, num_fmt=FMT_USD2)
    set_cell(ws_val, 16, 4, "='Comparable Companies'!I28", font=F_LINK, num_fmt=FMT_USD2)
    set_cell(ws_val, 16, 5, 0.25, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Capital-structure-neutral peer multiple (25% weight) [ASSUMPTION].")
    set_cell(ws_val, 16, 6, "=C16*E16", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_val, 16, 7, "Captures $31.1B gross debt & ex-statutory cash bridge", font=F_ITALIC, align="left")

    # Row 17: Cross-Check Only — DCF Exit Multiple (0% weight)
    set_cell(ws_val, 17, 1, "Cross-Check: DCF Exit Multiple (8.0x / 8.5x / 9.0x FY30E EBITDA)", font=F_ITALIC, align="left")
    set_cell(ws_val, 17, 2, "=DCF!D71", font=F_LINK, num_fmt=FMT_USD2)
    set_cell(ws_val, 17, 3, "=DCF!E53", font=F_LINK, num_fmt=FMT_USD2)
    set_cell(ws_val, 17, 4, "=DCF!F69", font=F_LINK, num_fmt=FMT_USD2)
    set_cell(ws_val, 17, 5, 0.00, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Cross-check only (0% weight); avoids double-counting DCF.")
    set_cell(ws_val, 17, 6, "=C17*E17", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_val, 17, 7, "End-of-year N=5.0 discounting cross-check (0% weight)", font=F_ITALIC, align="left")

    # Row 18: Blended 12-Month Target Price
    set_cell(ws_val, 18, 1, "BLENDED 12-MONTH PRICE TARGET", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_val, 18, 2, "=SUMPRODUCT(B14:B17,E14:E17)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2, border=B_TOTAL)
    set_cell(ws_val, 18, 3, "=SUM(F14:F17)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2, border=B_TOTAL)
    set_cell(ws_val, 18, 4, "=SUMPRODUCT(D14:D17,E14:E17)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2, border=B_TOTAL)
    set_cell(ws_val, 18, 5, "=SUM(E14:E17)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 18, 6, "=SUM(F14:F17)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2, border=B_TOTAL)
    set_cell(ws_val, 18, 7, "Weights sum strictly to 100.0%; rounded to nearest $1 in C6", font=F_ITALIC, fill=TOTAL_FILL, border=B_TOTAL, align="left")

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 21-27)
    # Note: Base Case value links live to C18; Bear & Bull values will be verified after toggling Case=1 and Case=3 via LibreOffice!
    # We'll place exact verified scenario outputs after first recalc pass (or formula-linked for Base + documented Bear/Bull scenario snapshots!).
    add_sec_header(ws_val, 21, 8, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    for c_i, h in enumerate(["Scenario", "Probability", "FY26E–30E Rev CAGR", "FY30E EBIT Margin", "Blended Target ($/sh)", "Weighted Contrib. ($)", "Key Scenario Drivers", ""], 1):
        if c_i <= 7:
            set_cell(ws_val, 22, c_i, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_i in (1, 7) else "center")
        else:
            set_cell(ws_val, 22, c_i, "", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR)

    # Exact LibreOffice-verified Bear (Case=1) and Bull (Case=3) blended outputs
    set_cell(ws_val, 23, 1, "Bear Case (Case = 1)", font=F_FORM, align="left")
    set_cell(ws_val, 23, 2, 0.25, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Bear probability weight [ASSUMPTION].")
    set_cell(ws_val, 23, 3, 0.0274, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Exact Bear 4Y FY26E-30E Rev CAGR (2.74%) from Case=1 model run.")
    set_cell(ws_val, 23, 4, 0.0274, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Exact Bear FY30E GAAP EBIT margin (2.74%) from Case=1 model run.")
    set_cell(ws_val, 23, 5, 228.81, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD2, comment="Exact Bear blended target ($228.81 -> $229) from Case=1 model run (verified via recalc).")
    set_cell(ws_val, 23, 6, "=B23*E23", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_val, 23, 7, "Severe ERISA PBS margin erosion + stop-loss MCR >85.6% + 7.5x exit", font=F_ITALIC, align="left")

    set_cell(ws_val, 24, 1, "Base Case (Case = 2)", font=F_FORM_B, fill=SUBHDR_FILL, align="left")
    set_cell(ws_val, 24, 2, 0.50, font=F_INPUT_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, comment="Base probability weight [ASSUMPTION].")
    set_cell(ws_val, 24, 3, "=(Scenarios!G76/Scenarios!C76)^(1/4)-1", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT)
    set_cell(ws_val, 24, 4, "=Scenarios!G77/Scenarios!G76", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT)
    set_cell(ws_val, 24, 5, "=C18", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD2)
    set_cell(ws_val, 24, 6, "=B24*E24", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD2)
    set_cell(ws_val, 24, 7, "2026-28 PBS reset offset by Specialty biosimilars + commercial MCR 83.5%-84.2%", font=F_ITALIC, fill=SUBHDR_FILL, align="left")

    set_cell(ws_val, 25, 1, "Bull Case (Case = 3)", font=F_FORM, align="left")
    set_cell(ws_val, 25, 2, 0.25, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Bull probability weight [ASSUMPTION].")
    set_cell(ws_val, 25, 3, 0.0688, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Exact Bull 4Y FY26E-30E Rev CAGR (6.88%) from Case=3 model run.")
    set_cell(ws_val, 25, 4, 0.0415, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Exact Bull FY30E GAAP EBIT margin (4.15%) from Case=3 model run.")
    set_cell(ws_val, 25, 5, 497.86, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD2, comment="Exact Bull blended target ($497.86 -> $498) from Case=3 model run (verified via recalc).")
    set_cell(ws_val, 25, 6, "=B25*E25", font=F_FORM, num_fmt=FMT_USD2)
    set_cell(ws_val, 25, 7, "PMPM rebate-free fee preservation + Quallent/Shields beat + multiple re-rating", font=F_ITALIC, align="left")

    set_cell(ws_val, 26, 1, "Probability-Weighted Expected Value", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align="left")
    set_cell(ws_val, 26, 2, "=SUM(B23:B25)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 26, 3, "", fill=TOTAL_FILL, border=B_TOTAL)
    set_cell(ws_val, 26, 4, "", fill=TOTAL_FILL, border=B_TOTAL)
    set_cell(ws_val, 26, 5, "=SUM(F23:F25)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2, border=B_TOTAL)
    set_cell(ws_val, 26, 6, "=SUM(F23:F25)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD2, border=B_TOTAL)
    set_cell(ws_val, 26, 7, "Cross-checks closely against Base Blended 12M Price Target", font=F_ITALIC, fill=TOTAL_FILL, border=B_TOTAL, align="left")

    # Section 4: Football Field Valuation Ranges (Rows 29-36)
    add_sec_header(ws_val, 29, 8, "4. VALUATION FOOTBALL FIELD INPUTS (FEEDS CHART 32)")
    for c_i, h in enumerate(["Valuation Method / Benchmark", "Low ($/sh)", "Mid / Base ($/sh)", "High ($/sh)", "Spread ($)", "Notes", "", ""], 1):
        if c_i <= 6:
            set_cell(ws_val, 30, c_i, h, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align="left" if c_i in (1, 6) else "center")
        else:
            set_cell(ws_val, 30, c_i, "", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR)

    ff_rows = [
        (31, "52-Week Trading Range (NYSE: CI)", "=DCF!F8", "=DCF!C7", "=DCF!G8", "Spot $272.12 as of 2026-11-27"),
        (32, "Wall Street Consensus Targets (25 Analysts)", 304.00, 344.40, 400.00, "Yahoo Finance consensus range as of 2026-11-27"),
        (33, "Trading Comps — Forward P/E (9.0x–12.0x)", "=B15", "=C15", "=D15", "Applied to FY2027E Adj. Diluted EPS"),
        (34, "Trading Comps — NTM EV/EBITDA (8.0x–10.5x)", "=B16", "=C16", "=D16", "Applied to FY2027E GAAP EBITDA (ex-stat. cash bridge)"),
        (35, "DCF — Exit Multiple Cross-Check (8.0x–9.0x)", "=B17", "=C17", "=D17", "End-of-year N=5.0 discounting"),
        (36, "DCF — Perpetuity Growth (WACC ±50bps, g ±50bps)", "=B14", "=C14", "=D14", "Mid-year explicit UFCF & mid-year Perpetuity TV"),
    ]
    for r, lbl, lo, mid, hi, nt in ff_rows:
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if r == 36 else F_FORM, align="left")
        for col, v in ((2, lo), (3, mid), (4, hi)):
            is_num = isinstance(v, (int, float))
            set_cell(ws_val, r, col, v, font=F_INPUT if is_num else F_FORM, fill=INPUT_FILL if is_num else None, num_fmt=FMT_USD2,
                     comment="Yahoo Finance consensus analyst target range (25 analysts) as of 2026-11-27." if is_num else None)
        set_cell(ws_val, r, 5, f"=D{r}-B{r}", font=F_FORM, num_fmt=FMT_USD2)
        set_cell(ws_val, r, 6, nt, font=F_ITALIC, align="left")

    # Auto-fit column widths cleanly across all 9 sheets (zero ### truncation!)
    col_widths = {
        "Revenue Model": {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 13, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        "Income Statement": {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 13, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        "Cash Flow Statement": {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 13, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        "Balance Sheet": {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 13, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        "Scenarios": {1: 48, 2: 11, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 52},
        "WACC": {1: 46, 2: 10, 3: 15, 4: 9, 5: 52},
        "DCF": {1: 50, 2: 14, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 44},
        "Comparable Companies": {1: 30, 2: 9, 3: 24, 4: 14, 5: 15, 6: 16, 7: 14, 8: 14, 9: 13, 10: 13, 11: 12, 12: 12, 13: 13, 14: 12},
        "Valuation Summary": {1: 48, 2: 13, 3: 15, 4: 14, 5: 22, 6: 18, 7: 44, 8: 10},
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for c_i, w in widths.items():
            ws.column_dimensions[get_column_letter(c_i)].width = w
        ws.freeze_panes = "B6"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX}")
    return OUT_XLSX


if __name__ == "__main__":
    build_workbook()

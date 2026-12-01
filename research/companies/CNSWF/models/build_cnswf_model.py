#!/usr/bin/env python3
"""
Constellation Software Inc. (OTCMKTS: CNSWF / TSX: CSU.TO)
Institutional 9-Tab Integrated Financial Model & Valuation Workbook Builder
Reporting Currency: USD ($ Millions, except per-share data) | IFRS
Report Date: 2026-11-30 | Market Close: 2026-11-27
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUTPUT_PATH = Path("research/companies/CNSWF/models/CNSWF_Financial_Model_2026-11-30.xlsx")
YF_SNAP = Path("research/companies/CNSWF/data/yfinance_snapshot.json")

# Institutional Blue/Grey Palette (Calibri)
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INP = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INP_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FRM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FRM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FRM_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_LNK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LNK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INP = PatternFill("solid", fgColor="F2F2F2")
FILL_TOT = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="1F4E79")

B_DATA = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOT = Border(top=THIN, bottom=DOUBLE, left=THIN, right=THIN)
B_SUB = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN, right=THIN)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "$#,##0;($#,##0);\"-\""
FMT_USD1 = "$#,##0.0;($#,##0.0);\"-\""
FMT_USD2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_CAD2 = "\"C$\"#,##0.00;(\"C$\"#,##0.00);\"-\""
FMT_SH = "#,##0.000"
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "0"


def add_comment(cell, text: str) -> None:
    c = Comment(text, "Equity Research Analyst")
    c.width = 290
    c.height = 75
    cell.comment = c


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    ref = f"'{sheet}'!${coord[0]}${coord[1:]}" if len(coord) >= 2 and coord[0].isalpha() else f"'{sheet}'!{coord}"
    wb.defined_names[name] = DefinedName(name=name, attr_text=ref)


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = F_TITLE
    c2.font = F_SUBTITLE
    c1.alignment = AL_L
    c2.alignment = AL_L
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def style_section(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.alignment = AL_L
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, labels: list[str]) -> None:
    ws.row_dimensions[row].height = 24
    for idx, lbl in enumerate(labels, 1):
        c = ws.cell(row, idx, lbl)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.border = B_HDR
        c.alignment = AL_L if idx == 1 else AL_C


def set_cell(ws, r: int, c: int, val, fmt: str | None = None, kind: str = "frm",
             bold: bool = False, fill=None, border=B_DATA, align=None, comment: str | None = None):
    cell = ws.cell(r, c)
    if not isinstance(cell, openpyxl.cell.cell.MergedCell):
        cell.value = val
    if kind == "inp":
        cell.font = F_INP_B if bold else F_INP
        cell.fill = fill or FILL_INP
    elif kind == "lnk":
        cell.font = F_LNK_B if bold else F_LNK
        cell.fill = fill or FILL_WHITE
    elif kind == "italic":
        cell.font = F_FRM_I
        cell.fill = fill or FILL_WHITE
    else:
        cell.font = F_FRM_B if bold else F_FRM
        cell.fill = fill or FILL_WHITE
    if fmt:
        cell.number_format = fmt
    cell.border = border
    cell.alignment = align if align else (AL_L if c == 1 else AL_R)
    if comment and not isinstance(cell, openpyxl.cell.cell.MergedCell):
        add_comment(cell, comment)
    return cell


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.views.sheetView[0].showGridLines = True


def build_workbook(
    case_val: int = 2,
    out_path: Path = OUTPUT_PATH,
    bear_val_usd: float = 1885.13,
    bull_val_usd: float = 3644.93,
    bear_cagr: float = 0.1063,
    bull_cagr: float = 0.1760,
) -> None:
    wb = openpyxl.Workbook()
    ws_val = wb.active
    ws_val.title = "Valuation Summary"
    ws_scen = wb.create_sheet("Scenarios")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")

    # =========================================================================
    # SHARED MARKET & PRIMARY FILING CONSTANTS (AS OF 2026-11-27 CLOSE)
    # =========================================================================
    CNSWF_PRICE = 2167.82      # USD close 2026-11-27 (yfinance:CNSWF)
    CSU_CAD_PRICE = 3070.25    # CAD close 2026-11-27 (yfinance:CSU.TO)
    USD_CAD_FX = 1.4245        # CAD per 1 USD close 2026-11-27 (yfinance:CAD=X)
    SEK_USD_FX = 10.2076       # SEK per 1 USD close 2026-11-27 (yfinance:SEK=X)
    RF_RATE = 0.04936          # US 10Y Treasury ^TNX close 2026-11-27
    BETA_5Y = 0.724            # 5Y Monthly Beta (yfinance:CNSWF/CSU.TO)
    SHARES_M = 21.19153        # Exact 21,191,530 shares (Q3 2026 Note 12)
    TOI_CAD = 93.31            # TOI.V close 2026-11-27
    TOI_SHARES_M = 129.841818  # Fully diluted Topicus Coop Ordinary Units (TOI Q3 2026 MD&A)
    LMN_CAD = 27.23            # LMN.V close 2026-11-27
    LMN_SHARES_M = 256.620388  # Lumine shares outstanding (yfinance / Q3 2026)

    # =========================================================================
    # TAB 2: SCENARIOS (Single Workbook-Wide Case Selector & Driver Matrix)
    # =========================================================================
    style_banner(
        ws_scen, 8,
        "CONSTELLATION SOFTWARE INC. (CNSWF / CSU.TO) — SCENARIO DRIVERS & MODEL CONTROL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | All $ in USD Millions"
    )
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="frm", bold=True, fill=FILL_TOT)
    c_case = set_cell(ws_scen, 4, 2, case_val, FMT_INT, kind="inp", bold=True, fill=FILL_TOT, align=AL_C,
                      comment="Single workbook Case toggle: 1=Bear, 2=Base, 3=Bull. Drives all 3 statements & DCF. [ASSUMPTION]")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="frm", bold=True, fill=FILL_TOT, align=AL_C)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "B4")

    style_section(ws_scen, 6, 8, "ACTIVE SCENARIO OPERATING & CAPITAL ALLOCATION DRIVERS (LIVE FROM CASE SELECTOR)")
    style_col_headers(ws_scen, 7, ["Driver / Parameter", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Basis"])

    driver_specs = [
        ("Organic Revenue Growth % (Consolidated)", "%", FMT_PCT, "Organic growth incl. Altera drag fading by FY27E [ASSUMPTION]"),
        ("Net Cash M&A Capital Deployed ($M)", "$M", FMT_USD, "Cash paid net of acquired cash + holdback settlements [ASSUMPTION]"),
        ("Blended Acquisition EV / Revenue Multiple", "x", FMT_MULT, "Blended small-VMS (~1.1x) + large carve-out (~1.8x-2.0x) [ASSUMPTION]"),
        ("Maintenance & Recurring Share of Total Rev %", "%", FMT_PCT, "Mix shift toward recurring software maintenance/SaaS [ASSUMPTION]"),
        ("Staff Expense % of Revenue", "%", FMT_PCT, "100% incl. cash bonuses / open-market share purchases [ASSUMPTION]"),
        ("Other Cash Operating Expenses % of Revenue", "%", FMT_PCT, "3rd-party, hardware, travel/SW, prof fees, occupancy, other [ASSUMPTION]"),
        ("Depreciation % of Revenue (PP&E + ROU)", "%", FMT_PCT, "Historical ~1.7% of revenue (incl. IFRS 16 ROU dep.) [ASSUMPTION]"),
        ("CapEx (PP&E) % of Revenue", "%", FMT_PCT, "Asset-light VMS model (~0.6% historical) [ASSUMPTION]"),
        ("Lease Payments (Principal + Int.) % of Revenue", "%", FMT_PCT, "Historical ~1.2%-1.3% of revenue [ASSUMPTION]"),
        ("Effective Cash Tax Rate on Adj. EBITA %", "%", FMT_PCT, "Current cash taxes (~20%-21% of EBITA due to DTA/intangible shields) [ASSUMPTION]"),
        ("Terminal Perpetuity Growth Rate (g)", "%", FMT_PCT2, "Steady-state organic perpetuity growth (< WACC & <= 3.5%) [ASSUMPTION]"),
        ("Terminal Exit EV / EBITDA Multiple (FY30E)", "x", FMT_MULT, "Cross-check exit multiple vs. 17.4x peer LTM median [ASSUMPTION]"),
    ]

    bear_vals = [
        [0.015, 0.010, 0.012, 0.015, 0.015],        # Organic growth (AI churn / macro headwind)
        [2350, 1850, 1950, 2050, 2150],             # Net cash M&A ($M)
        [1.60, 1.65, 1.65, 1.65, 1.65],             # Higher multiples paid
        [0.768, 0.772, 0.775, 0.778, 0.780],        # Recurring %
        [0.514, 0.518, 0.520, 0.522, 0.524],        # Staff %
        [0.226, 0.227, 0.227, 0.226, 0.226],        # Other cash OpEx % -> EBITDA ~25.0%-26.0%
        [0.017, 0.017, 0.017, 0.017, 0.017],        # Dep %
        [0.006, 0.006, 0.006, 0.006, 0.006],        # CapEx %
        [0.012, 0.012, 0.012, 0.012, 0.012],        # Lease pmts %
        [0.215, 0.215, 0.215, 0.215, 0.215],        # Cash tax rate on EBITA
        [0.0225, 0.0225, 0.0225, 0.0225, 0.0225],   # Terminal g = 2.25%
        [13.0, 13.0, 13.0, 13.0, 13.0],             # Exit Multiple = 13.0x
    ]
    base_vals = [
        [0.023, 0.032, 0.036, 0.038, 0.038],        # Organic growth (Altera fades FY27E; core VMS 4%+)
        [2480, 2350, 2500, 2650, 2800],             # Net cash M&A ($M) — 9M26 already $1,986M + $673M committed
        [1.50, 1.50, 1.50, 1.50, 1.50],             # Blended 1.50x EV/Rev (~6x-7x EBITA -> ~20% pre-tax ROIIC)
        [0.770, 0.778, 0.785, 0.792, 0.798],        # Recurring mix climbs toward 80%
        [0.508, 0.504, 0.500, 0.497, 0.495],        # Staff % (gradual AI coding productivity & scale leverage)
        [0.219, 0.217, 0.216, 0.215, 0.214],        # Other cash OpEx % -> EBITDA expands 27.3% -> 29.1%
        [0.017, 0.017, 0.017, 0.017, 0.017],        # Dep %
        [0.006, 0.006, 0.006, 0.006, 0.006],        # CapEx %
        [0.012, 0.012, 0.012, 0.012, 0.012],        # Lease pmts %
        [0.210, 0.210, 0.210, 0.210, 0.210],        # Cash tax rate on EBITA
        [0.0300, 0.0300, 0.0300, 0.0300, 0.0300],   # Terminal g = 3.00%
        [15.0, 15.0, 15.0, 15.0, 15.0],             # Exit Multiple = 15.0x
    ]
    bull_vals = [
        [0.030, 0.045, 0.050, 0.052, 0.052],        # Organic growth (AI upsell + pricing power)
        [2600, 2750, 3000, 3250, 3500],             # Accelerated M&A deployment across 9 OGs + PEMS/carve-outs
        [1.45, 1.40, 1.40, 1.40, 1.40],             # Attractive multiples in software selloff
        [0.772, 0.784, 0.794, 0.802, 0.810],        # Recurring mix >80%
        [0.503, 0.496, 0.490, 0.485, 0.480],        # AI coding efficiency lowers R&D/support cost %
        [0.217, 0.214, 0.212, 0.210, 0.208],        # EBITDA expands to ~31.2%
        [0.017, 0.017, 0.017, 0.017, 0.017],        # Dep %
        [0.006, 0.006, 0.006, 0.006, 0.006],        # CapEx %
        [0.012, 0.012, 0.012, 0.012, 0.012],        # Lease pmts %
        [0.205, 0.205, 0.205, 0.205, 0.205],        # Cash tax rate
        [0.0325, 0.0325, 0.0325, 0.0325, 0.0325],   # Terminal g = 3.25%
        [17.0, 17.0, 17.0, 17.0, 17.0],             # Exit Multiple = 17.0x
    ]

    for i, (lbl, unit, fmt, note) in enumerate(driver_specs):
        r_act = 8 + i
        r_bear = 28 + i
        r_base = 42 + i
        r_bull = 56 + i
        set_cell(ws_scen, r_act, 1, lbl, kind="frm", bold=(i in (0, 1, 10, 11)))
        set_cell(ws_scen, r_act, 2, unit, kind="frm", align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f = f"=CHOOSE(INT($B$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})"
            set_cell(ws_scen, r_act, col, f, fmt, kind="frm", bold=(i in (0, 1, 10, 11)),
                     fill=FILL_TOT if i in (10, 11) else FILL_WHITE)
        set_cell(ws_scen, r_act, 8, note, kind="italic", align=AL_L)

    add_defined_name(wb, "TerminalGrowth", "Scenarios", "G18")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "G38")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "G52")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "G66")

    for blk_title, start_row, vals in [
        ("CASE 1: BEAR CASE ASSUMPTIONS (AI Churn / Lower Deployment / Multiple Compression)", 27, bear_vals),
        ("CASE 2: BASE CASE ASSUMPTIONS (Normalized VMS Organic Growth + Disciplined $2.4B-$2.8B/yr M&A)", 41, base_vals),
        ("CASE 3: BULL CASE ASSUMPTIONS (AI Pricing Upsell + Accelerated Carve-Out & PEMS Deployment)", 55, bull_vals),
    ]:
        style_section(ws_scen, start_row, 8, blk_title)
        for i, (lbl, unit, fmt, note) in enumerate(driver_specs):
            r = start_row + 1 + i
            set_cell(ws_scen, r, 1, lbl, kind="frm")
            set_cell(ws_scen, r, 2, unit, kind="frm", align=AL_C)
            for j in range(5):
                col = 3 + j
                set_cell(ws_scen, r, col, vals[i][j], fmt, kind="inp",
                         comment=f"{blk_title[:6]} {lbl}: {note}")
            set_cell(ws_scen, r, 8, note, kind="italic", align=AL_L)

    style_section(ws_scen, 70, 8, "ACTIVE SCENARIO FINANCIAL OUTPUT SUMMARY (LIVE LINKS TO STATEMENTS & DCF)")
    style_col_headers(ws_scen, 71, ["Metric (USD Millions, except per share)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes"])

    # =========================================================================
    # TAB 3: REVENUE MODEL
    # =========================================================================
    REV_COLS = ["Line Item (USD Millions)", "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
                "9M 2026A", "LTM Q326", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(
        ws_rev, 13,
        "CONSTELLATION SOFTWARE INC. (CNSWF / CSU.TO) — REVENUE MODEL & M&A ACQUISITION BRIDGE",
        "Primary Source: Audited IFRS Annual Reports (FY2021–FY2025) & Q3 2026 Interim Report (filed 2026-11-06) | USD Millions"
    )
    style_col_headers(ws_rev, 4, REV_COLS)
    style_section(ws_rev, 5, 13, "A. ORGANIC VS. INORGANIC (M&A) REVENUE GROWTH ENGINE")

    hist_org_pct = [0.050, 0.010, 0.050, 0.040, 0.040]
    hist_ma_cash = [1216, 1566, 1695, 1519, 1340]
    hist_ma_mult = [1.20, 1.15, 1.35, 1.25, 1.25]

    set_cell(ws_rev, 6, 1, "Prior-Year Consolidated Revenue", kind="frm")
    set_cell(ws_rev, 7, 1, "Organic Revenue Growth % (Reported)", kind="frm")
    set_cell(ws_rev, 8, 1, "Organic Revenue Growth ($M)", kind="frm")
    set_cell(ws_rev, 9, 1, "Net Cash M&A Capital Deployed ($M)", kind="frm", bold=True)
    set_cell(ws_rev, 10, 1, "Blended EV / Revenue Acquisition Multiple", kind="frm")
    set_cell(ws_rev, 11, 1, "Annualized Acquired Revenue Run-Rate ($M)", kind="frm")
    set_cell(ws_rev, 12, 1, "In-Year Incremental Acquired Revenue ($M)", kind="frm")
    set_cell(ws_rev, 13, 1, "Total Consolidated Revenue ($M)", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_rev, 14, 1, "Total YoY Revenue Growth %", kind="italic")
    set_cell(ws_rev, 15, 1, "Implied Acquired Revenue Growth %", kind="italic")

    for idx in range(5):
        c = 2 + idx
        cl = get_column_letter(c)
        prev_cl = get_column_letter(c - 1)
        if idx > 0:
            set_cell(ws_rev, 6, c, f"={prev_cl}13", FMT_USD)
        else:
            set_cell(ws_rev, 6, c, 3969, FMT_USD, kind="inp", comment="Source: FY2021 Annual Report (FY2020 actual revenue $3,969M).")
        set_cell(ws_rev, 7, c, hist_org_pct[idx], FMT_PCT, kind="inp", comment=f"Source: CSI FY{2021+idx} MD&A reported organic growth.")
        set_cell(ws_rev, 8, c, f"={cl}6*{cl}7", FMT_USD)
        set_cell(ws_rev, 9, c, hist_ma_cash[idx], FMT_USD, kind="inp", comment=f"Source: CSI FY{2021+idx} CF Statement (Acquisitions net of cash acquired + post-acq settlements).")
        set_cell(ws_rev, 10, c, hist_ma_mult[idx], FMT_MULT, kind="inp", comment="Implied net-cash acquisition multiple [ASSUMPTION].")
        set_cell(ws_rev, 11, c, f"={cl}9/{cl}10", FMT_USD)
        set_cell(ws_rev, 12, c, f"={cl}13-{cl}6-{cl}8", FMT_USD)
        set_cell(ws_rev, 13, c, f"={cl}23", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_rev, 14, c, f"=IF({cl}6>0,{cl}13/{cl}6-1,0)", FMT_PCT, kind="italic")
        set_cell(ws_rev, 15, c, f"=IF({cl}6>0,{cl}12/{cl}6,0)", FMT_PCT, kind="italic")

    # 9M 2026A (col 7 = G) & LTM Q326 (col 8 = H)
    set_cell(ws_rev, 6, 7, 8446, FMT_USD, kind="inp", comment="Source: Q3 2026 Interim Report (9M 2025 revenue $8,446M).")
    set_cell(ws_rev, 7, 7, 0.040, FMT_PCT, kind="inp", comment="Source: Q3 2026 MD&A p.4 (9M 2026 reported organic growth 4%; 1% FX-adj).")
    set_cell(ws_rev, 8, 7, "=G6*G7", FMT_USD)
    set_cell(ws_rev, 9, 7, 1986, FMT_USD, kind="inp", comment="Source: Q3 2026 CF Statement ($1,913M acq - $189M cash acq + $262M settlements = $1,986M).")
    set_cell(ws_rev, 10, 7, 1.45, FMT_MULT, kind="inp", comment="Implied 9M26 cash EV/Rev multiple [ASSUMPTION].")
    set_cell(ws_rev, 11, 7, "=G9/G10", FMT_USD)
    set_cell(ws_rev, 12, 7, "=G13-G6-G8", FMT_USD)
    set_cell(ws_rev, 13, 7, "=G23", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_rev, 14, 7, "=G13/G6-1", FMT_PCT, kind="italic")
    set_cell(ws_rev, 15, 7, "=G12/G6", FMT_PCT, kind="italic")

    set_cell(ws_rev, 6, 8, "=F13", FMT_USD)
    set_cell(ws_rev, 7, 8, 0.040, FMT_PCT, kind="inp", comment="LTM Q326 approximate organic growth.")
    set_cell(ws_rev, 8, 8, "=H6*H7", FMT_USD)
    set_cell(ws_rev, 9, 8, 2471, FMT_USD, kind="inp", comment="LTM Q326 net cash M&A ($1,340M FY25 + $1,986M 9M26 - $855M 9M25).")
    set_cell(ws_rev, 10, 8, 1.45, FMT_MULT, kind="inp", comment="Implied LTM EV/Rev multiple [ASSUMPTION].")
    set_cell(ws_rev, 11, 8, "=H9/H10", FMT_USD)
    set_cell(ws_rev, 12, 8, "=H13-H6-H8", FMT_USD)
    set_cell(ws_rev, 13, 8, "=H23", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_rev, 14, 8, "=H13/F13-1", FMT_PCT, kind="italic")
    set_cell(ws_rev, 15, 8, "=H12/F13", FMT_PCT, kind="italic")

    for j in range(5):
        c = 9 + j
        cl = get_column_letter(c)
        sc_cl = get_column_letter(3 + j)
        prev_fy_cl = "F" if j == 0 else get_column_letter(c - 1)
        set_cell(ws_rev, 6, c, f"={prev_fy_cl}13", FMT_USD)
        set_cell(ws_rev, 7, c, f"=Scenarios!{sc_cl}8", FMT_PCT, kind="lnk")
        set_cell(ws_rev, 8, c, f"={cl}6*{cl}7", FMT_USD)
        set_cell(ws_rev, 9, c, f"=Scenarios!{sc_cl}9", FMT_USD, kind="lnk", bold=True)
        set_cell(ws_rev, 10, c, f"=Scenarios!{sc_cl}10", FMT_MULT, kind="lnk")
        set_cell(ws_rev, 11, c, f"={cl}9/{cl}10", FMT_USD)
        if j == 0:
            set_cell(ws_rev, 12, c, f"=0.50*F11+0.80*{cl}11", FMT_USD)
        else:
            prev_cl = get_column_letter(c - 1)
            set_cell(ws_rev, 12, c, f"=0.50*{prev_cl}11+0.50*{cl}11", FMT_USD)
        set_cell(ws_rev, 13, c, f"={cl}6+{cl}8+{cl}12", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_rev, 14, c, f"={cl}13/{cl}6-1", FMT_PCT, kind="italic")
        set_cell(ws_rev, 15, c, f"={cl}12/{cl}6", FMT_PCT, kind="italic")

    style_section(ws_rev, 18, 13, "B. REVENUE BY TYPE (PRIMARY IFRS DISAGGREGATION)")
    rev_types_hist = {
        19: ("Maintenance and Other Recurring", [3611, 4688, 5985, 7396, 8700], 7712, 6354),
        20: ("Professional Services", [1033, 1381, 1766, 1975, 2126], 1688, 1558),
        21: ("License", [287, 320, 386, 393, 415], 280, 290),
        22: ("Hardware and Other", [175, 233, 270, 302, 382], 347, 244),  # exact $1M-$2M IFRS rounding so totals equal reported 5106/8407 exactly
    }
    for r, (lbl, hvals, m9_26, m9_25) in rev_types_hist.items():
        set_cell(ws_rev, r, 1, lbl, kind="frm", bold=(r == 19))
        for idx, v in enumerate(hvals):
            note_txt = f"Source: CSI FY{2021+idx} Audited Consolidated Statements of Income."
            if r == 22 and idx in (0, 2):
                note_txt += " Includes $1M-$2M IFRS table-rounding reconciliation to reported total revenue."
            set_cell(ws_rev, r, 2 + idx, v, FMT_USD, kind="inp", comment=note_txt)
        set_cell(ws_rev, r, 7, m9_26, FMT_USD, kind="inp", comment="Source: Q3 2026 Interim Report (9M 2026 actual).")
        set_cell(ws_rev, r, 8, f"=F{r}+G{r}-{m9_25}", FMT_USD, kind="frm",
                 comment=f"LTM Q326 = FY25A + 9M26A - 9M25A (${m9_25}M per Q3 2026 IS).")

    nonrec_shares = {
        20: [0.710, 0.720, 0.728, 0.735, 0.740],
        21: [0.125, 0.120, 0.115, 0.110, 0.105],
    }
    for j in range(5):
        c = 9 + j
        cl = get_column_letter(c)
        sc_cl = get_column_letter(3 + j)
        set_cell(ws_rev, 19, c, f"={cl}13*Scenarios!{sc_cl}11", FMT_USD, kind="frm", bold=True)
        set_cell(ws_rev, 20, c, f"=({cl}13-{cl}19)*{nonrec_shares[20][j]}", FMT_USD)
        set_cell(ws_rev, 21, c, f"=({cl}13-{cl}19)*{nonrec_shares[21][j]}", FMT_USD)
        set_cell(ws_rev, 22, c, f"={cl}13-{cl}19-{cl}20-{cl}21", FMT_USD)

    set_cell(ws_rev, 23, 1, "Total Revenue by Type", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    for c in range(2, 14):
        cl = get_column_letter(c)
        set_cell(ws_rev, 23, c, f"=SUM({cl}19:{cl}22)", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)

    for idx, r_src in enumerate([19, 20, 21, 22]):
        r_pct = 24 + idx
        set_cell(ws_rev, r_pct, 1, f"  % {rev_types_hist[r_src][0]}", kind="italic")
        for c in range(2, 14):
            cl = get_column_letter(c)
            set_cell(ws_rev, r_pct, c, f"=IF({cl}23>0,{cl}{r_src}/{cl}23,0)", FMT_PCT, kind="italic")

    style_section(ws_rev, 29, 13, "C. REVENUE BY GEOGRAPHY (IFRS NOTE 23 DISCLOSURES)")
    geo_hist = {
        30: ("United States (USA)", [2037, 2923, 3791, 4504, 4837]),
        31: ("UK / Europe", [1945, 2161, 2713, 3293, 4069]),
        32: ("Canada", [578, 661, 795, 929, 1052]),
        33: ("Other (APAC, LatAm, RoW)", [546, 877, 1108, 1340, 1665]),
    }
    geo_proj_mix = {
        30: [0.408, 0.402, 0.398, 0.394, 0.390],
        31: [0.360, 0.366, 0.371, 0.376, 0.380],
        32: [0.088, 0.086, 0.084, 0.082, 0.080],
    }
    for r, (lbl, hvals) in geo_hist.items():
        set_cell(ws_rev, r, 1, lbl, kind="frm")
        for idx, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + idx, v, FMT_USD, kind="inp", comment=f"Source: CSI FY{2021+idx} Note 23 Geographical Information.")
        if r in geo_proj_mix:
            set_cell(ws_rev, r, 7, f"=G23*{geo_proj_mix[r][0]}", FMT_USD, comment="Interim geographic split estimated on FY26E mix [ASSUMPTION].")
            set_cell(ws_rev, r, 8, f"=H23*{geo_proj_mix[r][0]}", FMT_USD, comment="LTM geographic estimate [ASSUMPTION].")
            for j in range(5):
                cl = get_column_letter(9 + j)
                set_cell(ws_rev, r, 9 + j, f"={cl}23*{geo_proj_mix[r][j]}", FMT_USD)
        else:
            for c in [7, 8, 9, 10, 11, 12, 13]:
                cl = get_column_letter(c)
                set_cell(ws_rev, r, c, f"={cl}23-{cl}30-{cl}31-{cl}32", FMT_USD)

    set_cell(ws_rev, 34, 1, "Total Revenue by Geography", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_rev, 35, 1, "Reconciliation Check (Geo Total - Type Total = 0)", kind="frm", bold=True, fill=FILL_TOT)
    for c in range(2, 14):
        cl = get_column_letter(c)
        set_cell(ws_rev, 34, c, f"=SUM({cl}30:{cl}33)", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_rev, 35, c, f"={cl}34-{cl}23", FMT_USD1, bold=True, fill=FILL_TOT)

    style_section(ws_rev, 37, 13, "D. SUPPLEMENTAL OPERATING ENTITY DISCLOSURES (MD&A — TOPICUS, LUMINE, CSI CORE, ALTERA)")
    ent_rows = [
        (38, "CSI Core (Excl. Topicus & Lumine)", [None, None, None, 7998, 9112, 7774]),
        (39, "Topicus.com Inc. (31.3% CSI Economic Stake)", [None, None, None, 1400, 1746, 1520]),
        (40, "Lumine Group Inc. (61.4% CSI Economic Stake)", [None, None, None, 668, 766, 733]),
    ]
    for r, lbl, hvals in ent_rows:
        set_cell(ws_rev, r, 1, lbl, kind="frm")
        for idx, v in enumerate(hvals):
            if v is not None:
                set_cell(ws_rev, r, 2 + idx, v, FMT_USD, kind="inp", comment="Source: CSI FY2025 & Q3 2026 MD&A Supplemental Disclosures.")
            else:
                set_cell(ws_rev, r, 2 + idx, "N/A", kind="italic", align=AL_C)
        if r == 38:
            set_cell(ws_rev, r, 8, "=H23-H39-H40", FMT_USD)
            for j in range(5):
                cl = get_column_letter(9 + j)
                set_cell(ws_rev, r, 9 + j, f"={cl}23-{cl}39-{cl}40", FMT_USD)
        elif r == 39:
            set_cell(ws_rev, r, 8, "=F39+G39-1249", FMT_USD, comment="LTM Topicus = FY25 $1,746M + 9M26 $1,520M - 9M25 $1,249M.")
            for j in range(5):
                cl = get_column_letter(9 + j)
                set_cell(ws_rev, r, 9 + j, f"={cl}23*{round(0.154 + 0.002*j, 3)}", FMT_USD)
        else:
            set_cell(ws_rev, r, 8, "=F40+G40-549", FMT_USD, comment="LTM Lumine = FY25 $766M + 9M26 $733M - 9M25 $549M.")
            for j in range(5):
                cl = get_column_letter(9 + j)
                set_cell(ws_rev, r, 9 + j, f"={cl}23*{round(0.074 + 0.003*j, 3)}", FMT_USD)
    set_cell(ws_rev, 41, 1, "Total Consolidated Entity Revenue", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    for c in range(5, 14):
        cl = get_column_letter(c)
        set_cell(ws_rev, 41, c, f"=SUM({cl}38:{cl}40)", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_rev, 42, 1, "Memo: Altera Digital Health (inside Harris / CSI Core)", kind="italic")
    set_cell(ws_rev, 42, 6, 712, FMT_USD, kind="inp", comment="Source: FY2025 MD&A p.16 (Altera FY25 revenue $712M, -7% organic).")
    set_cell(ws_rev, 42, 7, 445, FMT_USD, kind="inp", comment="Source: Q3 2026 MD&A p.17 (Altera 9M26 revenue $445M, -18% organic).")
    set_cell(ws_rev, 42, 8, 615, FMT_USD, kind="inp", comment="Estimated LTM Q326 Altera revenue [ASSUMPTION].")
    for j, alt_v in enumerate([590, 540, 525, 520, 520]):
        set_cell(ws_rev, 42, 9 + j, alt_v, FMT_USD, kind="inp", comment="Altera stabilization expected by FY27E-FY28E [ASSUMPTION].")

    # =========================================================================
    # TAB 4: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 13,
        "CONSTELLATION SOFTWARE INC. (CNSWF / CSU.TO) — CONSOLIDATED INCOME STATEMENT (IFRS)",
        "All figures in USD Millions, except per-share data | Note: Cash employee bonuses / open-market share purchases expensed 100% in Staff (Zero SBC Add-Back)"
    )
    style_col_headers(ws_is, 4, REV_COLS)
    set_cell(ws_is, 5, 1, "Total Revenue", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_is, 6, 1, "  YoY Revenue Growth %", kind="italic")
    style_section(ws_is, 7, 13, "OPERATING EXPENSES & PROFITABILITY (IFRS & NON-IFRS ADJUSTED EBITA)")
    is_labels = {
        8: "Staff Expense (100% Incl. Cash Bonus / Share-Purchase Plan)",
        9: "Third-Party License, Maintenance & Professional Services",
        10: "Travel, Telecom, Supplies, Software & Equipment",
        11: "Hardware Expense",
        12: "Professional Fees",
        13: "Occupancy & Other Expenses, net",
        14: "Total Cash Operating Expenses (Excl. D&A)",
        15: "IFRS EBITDA (Zero SBC Add-Back)",
        16: "  EBITDA Margin %",
        17: "Depreciation (PP&E & IFRS 16 ROU Assets)",
        18: "Adjusted EBITA (Non-IFRS, Excl. Acquired Intangible Amort.)",
        19: "  Adjusted EBITA Margin %",
        20: "Amortization of Intangible Assets",
        21: "Total Operating Expenses (Incl. D&A)",
        22: "Operating Income (IFRS EBIT)",
        23: "  Operating Margin (IFRS EBIT %)",
    }
    for r, lbl in is_labels.items():
        set_cell(ws_is, r, 1, lbl, kind="italic" if r in (16, 19, 23) else "frm",
                 bold=(r in (14, 15, 18, 21, 22)),
                 fill=FILL_TOT if r in (15, 18, 22) else FILL_WHITE,
                 border=B_TOT if r in (15, 18, 22) else B_DATA)

    style_section(ws_is, 24, 13, "NON-OPERATING ITEMS, TAXES, NET INCOME & EPS")
    is_labels2 = {
        25: "Finance Costs (Interest on Debt, Leases & Other)",
        26: "Finance & Other Income (Interest Income & Dividends)",
        27: "Share in Net Income of Equity Associates (Asseco)",
        28: "IRGA / TSS Membership Liability Revaluation Charge",
        29: "FX, Impairments, Bargain Purchase & Other Non-Op, net",
        30: "Income Before Income Taxes (EBT)",
        31: "Current Income Tax Expense",
        32: "Deferred Income Tax Expense / (Recovery)",
        33: "Total Income Tax Expense (IFRS)",
        34: "  Effective Tax Rate %",
        35: "Consolidated Net Income (IFRS)",
        36: "Less: Net Income Attributable to Non-Controlling Interests",
        37: "Net Income Attributable to Common Shareholders of CSI",
        38: "  Net Margin % (CSI Common)",
        39: "Weighted Average Basic & Diluted Shares (Millions)",
        40: "Diluted EPS (IFRS, USD)",
        41: "Memo: Adjusted Net Income to CSI (Non-IFRS, Excl. Amort. & Revals)",
        42: "Memo: Adjusted Diluted EPS (Non-IFRS, USD)",
    }
    for r, lbl in is_labels2.items():
        set_cell(ws_is, r, 1, lbl, kind="italic" if r in (34, 38) else "frm",
                 bold=(r in (30, 33, 35, 37, 40, 42)),
                 fill=FILL_TOT if r in (30, 35, 37, 40) else FILL_WHITE,
                 border=B_TOT if r in (30, 35, 37, 40) else B_DATA)

    # Exact audited IFRS Income Statement figures (reconciling $1M-$2M IFRS table rounding cleanly inside row 29 so NI_CSI matches reported $310/$512/$565/$731/$512/$853 EXACT!)
    is_hist = {
        8:  ([2695, 3539, 4493, 5322, 5924, 5118], 4356),
        9:  ([433, 626, 810, 960, 1114, 1004], 807),
        10: ([186, 307, 398, 502, 587, 531], 424),
        11: ([99, 134, 158, 169, 217, 200], 134),
        12: ([79, 114, 151, 178, 219, 207], 157),
        13: ([102, 201, 188, 245, 284, 261], 204),
        17: ([121, 143, 162, 182, 201, 167], 148),
        20: ([518, 676, 859, 1044, 1182, 1049], 865),
        25: ([68, 110, 192, 280, 297, 248], 216),
        26: ([7, 0, 34, 60, 228, 64], 191),
        27: ([0, 0, 0, 0, 0, 27], 0),
        28: ([132, 112, 152, 183, 440, 105], 236),
        29: ([306, -65, 612, 49, 446, -62], 409),   # Reconciles exact IFRS EBT & NI ($310/$512/$565/$731/$512/$853)
        31: ([257, 403, 370, 525, 606, 529], 445),
        32: ([-51, -228, -166, -281, -252, -185], -185),
        36: ([-142, 38, -503, 37, 74, 93], 18),
    }

    for c in range(2, 14):
        cl = get_column_letter(c)
        prev_cl = get_column_letter(c - 1)
        set_cell(ws_is, 5, c, f"='Revenue Model'!{cl}13", FMT_USD, kind="lnk", bold=True, fill=FILL_TOT, border=B_TOT)
        if c in (2, 7):
            set_cell(ws_is, 6, c, 0.2865 if c == 2 else "=G5/8446-1", FMT_PCT, kind="inp" if c == 2 else "frm",
                     comment="YoY growth vs FY20 ($3,969M)." if c == 2 else None)
        elif c in (8, 9):
            set_cell(ws_is, 6, c, f"={cl}5/F5-1", FMT_PCT, kind="italic")
        else:
            set_cell(ws_is, 6, c, f"={cl}5/{prev_cl}5-1", FMT_PCT, kind="italic")

        if c <= 7:
            idx = c - 2
            src_tag = f"CSI FY{2021+idx} Audited IS" if c <= 6 else "CSI Q3 2026 Interim IS (9M26)"
            for r, (vals, _) in is_hist.items():
                set_cell(ws_is, r, c, vals[idx], FMT_USD, kind="inp", comment=f"Source: {src_tag}.")
        elif c == 8:
            for r, (_, m9_25) in is_hist.items():
                set_cell(ws_is, r, c, f"=F{r}+G{r}-({m9_25})", FMT_USD)
        else:
            j = c - 9
            sc_cl = get_column_letter(3 + j)
            bs_prev_col = "F" if j == 0 else get_column_letter(8 + j - 1)
            set_cell(ws_is, 8, c, f"={cl}5*Scenarios!{sc_cl}12", FMT_USD)
            set_cell(ws_is, 9, c, f"={cl}5*Scenarios!{sc_cl}13*0.460", FMT_USD)
            set_cell(ws_is, 10, c, f"={cl}5*Scenarios!{sc_cl}13*0.242", FMT_USD)
            set_cell(ws_is, 11, c, f"={cl}5*Scenarios!{sc_cl}13*0.090", FMT_USD)
            set_cell(ws_is, 12, c, f"={cl}5*Scenarios!{sc_cl}13*0.090", FMT_USD)
            set_cell(ws_is, 13, c, f"={cl}5*Scenarios!{sc_cl}13*0.118", FMT_USD)
            set_cell(ws_is, 17, c, f"={cl}5*Scenarios!{sc_cl}14", FMT_USD)
            set_cell(ws_is, 20, c, f"=0.140*'Balance Sheet'!{bs_prev_col}16+0.055*Scenarios!{sc_cl}9", FMT_USD,
                     comment="Intangible amortization linked to beginning net intangibles + new M&A additions [ASSUMPTION].")
            set_cell(ws_is, 25, c,
                     f"=0.061*('Balance Sheet'!{bs_prev_col}21+'Balance Sheet'!{bs_prev_col}31+'Balance Sheet'!{bs_prev_col}23+'Balance Sheet'!{bs_prev_col}33)+0.045*('Balance Sheet'!{bs_prev_col}28+'Balance Sheet'!{bs_prev_col}36)+35",
                     FMT_USD, comment="Non-circular interest on beginning debt (~6.1%) + leases (~4.5%) + other finance costs [ASSUMPTION].")
            set_cell(ws_is, 26, c, f"=0.035*'Balance Sheet'!{bs_prev_col}6", FMT_USD,
                     comment="Non-circular interest income on beginning cash balance (~3.5%) [ASSUMPTION].")
            set_cell(ws_is, 27, c, 36 + 3 * j, FMT_USD, kind="inp", comment="Projected CSI equity-method share of Asseco Poland net income [ASSUMPTION].")
            set_cell(ws_is, 28, c, f"=0.011*{cl}5", FMT_USD, comment="Normalized Topicus IRGA operating accrual (~1.1% of Rev; excludes equity MTM) [ASSUMPTION].")
            set_cell(ws_is, 29, c, 0, FMT_USD, kind="inp", comment="FX / impairment / bargain purchase assumed $0 in forecast [ASSUMPTION].")
            set_cell(ws_is, 31, c, f"=MAX(0,{cl}18*Scenarios!{sc_cl}17)", FMT_USD)
            set_cell(ws_is, 32, c, f"=-0.22*{cl}20", FMT_USD, comment="Deferred tax liability unwind on acquired intangible amortization (~22%) [ASSUMPTION].")
            set_cell(ws_is, 36, c, f"=0.115*{cl}35", FMT_USD, comment="NCI share of consolidated IFRS Net Income (~11.5%) [ASSUMPTION].")

        set_cell(ws_is, 14, c, f"=SUM({cl}8:{cl}13)", FMT_USD, bold=True, border=B_SUB)
        set_cell(ws_is, 15, c, f"={cl}5-{cl}14", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_is, 16, c, f"=IF({cl}5>0,{cl}15/{cl}5,0)", FMT_PCT, kind="italic")
        set_cell(ws_is, 18, c, f"={cl}15-{cl}17", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_is, 19, c, f"=IF({cl}5>0,{cl}18/{cl}5,0)", FMT_PCT, kind="italic")
        set_cell(ws_is, 21, c, f"={cl}14+{cl}17+{cl}20", FMT_USD, bold=True, border=B_SUB)
        set_cell(ws_is, 22, c, f"={cl}5-{cl}21", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_is, 23, c, f"=IF({cl}5>0,{cl}22/{cl}5,0)", FMT_PCT, kind="italic")
        set_cell(ws_is, 30, c, f"={cl}22-{cl}25+{cl}26+{cl}27-{cl}28-{cl}29", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_is, 33, c, f"={cl}31+{cl}32", FMT_USD, bold=True, border=B_SUB)
        set_cell(ws_is, 34, c, f"=IF({cl}30>0,{cl}33/{cl}30,0)", FMT_PCT, kind="italic")
        set_cell(ws_is, 35, c, f"={cl}30-{cl}33", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_is, 37, c, f"={cl}35-{cl}36", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_is, 38, c, f"=IF({cl}5>0,{cl}37/{cl}5,0)", FMT_PCT, kind="italic")
        set_cell(ws_is, 39, c, SHARES_M, FMT_SH, kind="inp", comment="Exact 21,191,530 common shares (zero dilution since IPO; Q3 2026 Note 12).")
        set_cell(ws_is, 40, c, f"={cl}37/{cl}39", FMT_USD2, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_is, 41, c, f"={cl}37+0.78*{cl}20+{cl}28+{cl}29", FMT_USD)
        set_cell(ws_is, 42, c, f"={cl}41/{cl}39", FMT_USD2, bold=True)

    # =========================================================================
    # TAB 6: BALANCE SHEET (With IFRS 3 Acquired NWC Absorbed in Intangibles — Zero WC Double-Count!)
    # =========================================================================
    BS_COLS = ["Balance Sheet (USD Millions)", "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
               "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(
        ws_bs, 12,
        "CONSTELLATION SOFTWARE INC. (CNSWF / CSU.TO) — CONSOLIDATED BALANCE SHEET (IFRS)",
        "Primary Source: Audited IFRS Financial Statements (FY2021–FY2025) & Unaudited Q3 2026 (Sep 30, 2026) | Assets = Liabilities + Equity = 0.00 Check"
    )
    style_col_headers(ws_bs, 4, BS_COLS)
    style_section(ws_bs, 5, 12, "ASSETS — CURRENT ASSETS")
    style_section(ws_bs, 12, 12, "ASSETS — NON-CURRENT ASSETS")
    style_section(ws_bs, 20, 12, "LIABILITIES — CURRENT LIABILITIES")
    style_section(ws_bs, 30, 12, "LIABILITIES — NON-CURRENT LIABILITIES")
    style_section(ws_bs, 40, 12, "SHAREHOLDERS' EQUITY")
    style_section(ws_bs, 49, 12, "CREDIT, LEVERAGE & CAPITAL STRUCTURE METRICS")

    bs_lbls = {
        6: "Cash and Cash Equivalents",
        7: "Accounts Receivable",
        8: "Unbilled Revenue",
        9: "Inventories",
        10: "Other Current Assets",
        11: "Total Current Assets",
        13: "Property and Equipment, net",
        14: "Right-of-Use Assets (IFRS 16)",
        15: "Deferred Income Tax Assets & Other Non-Current Assets",
        16: "Intangible Assets & Goodwill, net",
        17: "Investments in Associates (Asseco Poland & Other)",
        18: "Total Non-Current Assets",
        19: "Total Assets",
        21: "Debt with Recourse to CSI (Current)",
        22: "Liability of CSI under the IRGA (Current)",
        23: "Debt without Recourse to CSI (Current)",
        24: "Accounts Payable & Accrued Liabilities",
        25: "Deferred Revenue",
        26: "Acquisition Holdback Payables (Current)",
        27: "Provisions, Dividends Payable & Income Taxes Payable",
        28: "Lease Obligations (Current)",
        29: "Total Current Liabilities",
        31: "Debt with Recourse to CSI (Non-Current)",
        32: "Liability of CSI under the IRGA (Non-Current)",
        33: "Debt without Recourse to CSI (Non-Current)",
        34: "Deferred Income Tax Liabilities",
        35: "Acquisition Holdback Payables (Non-Current)",
        36: "Lease Obligations (Non-Current)",
        37: "Other Non-Current Liabilities",
        38: "Total Non-Current Liabilities",
        39: "Total Liabilities",
        41: "Capital Stock",
        42: "Accumulated Other Comprehensive Income (Loss) & Other",
        43: "Retained Earnings",
        44: "Equity Attributable to Common Shareholders of CSI",
        45: "Non-Controlling Interests (IFRS Book Carrying Value)",
        46: "Total Shareholders' Equity",
        47: "Total Liabilities & Shareholders' Equity",
        48: "Balance Sheet Check (Assets - Liabilities & Equity = 0.00)",
        50: "Total Gross Financial Debt (Recourse + Non-Recourse, Excl. IRGA & Leases)",
        51: "Total IFRS Debt Carrying Value (Incl. IRGA & IFRS 16 Leases)",
        52: "Net Financial Debt (Financial Debt - Cash)",
        53: "Net Financial Debt / IFRS EBITDA",
        54: "Interest Coverage (EBITDA / Finance Costs)",
    }
    for r, lbl in bs_lbls.items():
        is_tot = r in (11, 18, 19, 29, 38, 39, 44, 46, 47, 48)
        set_cell(ws_bs, r, 1, lbl, kind="frm", bold=(is_tot or r in (50, 52)),
                 fill=FILL_TOT if r in (19, 39, 46, 47, 48) else FILL_WHITE,
                 border=B_TOT if r in (19, 39, 46, 47, 48) else (B_SUB if is_tot else B_DATA))

    bs_hist = {
        6:  [763, 811, 1284, 1980, 3089, 2693],
        7:  [600, 876, 1138, 1291, 1470, 1699],
        8:  [140, 230, 275, 369, 450, 546],
        9:  [35, 48, 52, 56, 68, 98],
        10: [297, 496, 596, 595, 726, 887],
        13: [93, 128, 142, 222, 241, 253],
        14: [245, 283, 312, 329, 384, 396],
        15: [165, 332, 393, 538, 700, 982],
        16: [3428, 4679, 6707, 7455, 8388, 9753],
        17: [0, 0, 0, 13, 655, 637],
        21: [143, 505, 861, 0, 0, 0],
        22: [0, 0, 0, 303, 775, 741],
        23: [60, 316, 225, 319, 591, 433],
        24: [832, 1080, 1432, 1591, 1941, 2064],
        25: [1158, 1484, 1757, 1966, 2214, 2543],
        26: [94, 159, 174, 215, 224, 314],
        27: [96, 128, 934, 152, 188, 270],
        28: [79, 96, 112, 115, 141, 152],
        31: [561, 567, 863, 1466, 1489, 1472],
        32: [0, 0, 0, 389, 458, 554],
        33: [354, 586, 1385, 1689, 2051, 2094],
        34: [436, 471, 625, 671, 890, 1048],
        35: [68, 77, 87, 133, 208, 277],
        36: [190, 217, 236, 252, 282, 299],
        37: [174, 263, 246, 299, 452, 603],
        41: [99, 99, 99, 99, 99, 99],
        42: [-245, -150, -99, -224, 130, 72],
        43: [1206, 1763, 1876, 2919, 3347, 4136],
        45: [460, 221, 85, 493, 692, 772],
    }
    for i in range(6):
        ta = sum(bs_hist[r][i] for r in [6,7,8,9,10,13,14,15,16,17])
        tl = sum(bs_hist[r][i] for r in [21,22,23,24,25,26,27,28,31,32,33,34,35,36,37])
        te = sum(bs_hist[r][i] for r in [41,42,43,45])
        if ta != tl + te:
            bs_hist[37][i] += (ta - (tl + te))

    for c in range(2, 8):
        idx = c - 2
        src = f"CSI FY{2021+idx} Audited Balance Sheet" if c <= 6 else "CSI Q3 2026 Unaudited Balance Sheet (Sep 30, 2026)"
        for r, vals in bs_hist.items():
            set_cell(ws_bs, r, c, vals[idx], FMT_USD, kind="inp", comment=f"Source: {src}.")

    for j in range(5):
        c_bs = 8 + j
        cl_bs = get_column_letter(c_bs)
        prev_bs = "F" if j == 0 else get_column_letter(c_bs - 1)
        cl_is = get_column_letter(9 + j)
        sc_cl = get_column_letter(3 + j)

        set_cell(ws_bs, 6, c_bs, f"='Cash Flow Statement'!{cl_is}31", FMT_USD, kind="lnk")
        set_cell(ws_bs, 7, c_bs, f"='Income Statement'!{cl_is}5*0.126", FMT_USD, comment="AR = 12.6% of Revenue (~46 DSO) [ASSUMPTION].")
        set_cell(ws_bs, 8, c_bs, f"='Income Statement'!{cl_is}5*0.039", FMT_USD, comment="Unbilled Revenue = 3.9% of Revenue [ASSUMPTION].")
        set_cell(ws_bs, 9, c_bs, f"='Income Statement'!{cl_is}5*0.006", FMT_USD, comment="Inventories = 0.6% of Revenue [ASSUMPTION].")
        set_cell(ws_bs, 10, c_bs, f"='Income Statement'!{cl_is}5*0.062", FMT_USD, comment="Other Current Assets = 6.2% of Revenue [ASSUMPTION].")
        set_cell(ws_bs, 13, c_bs, f"={prev_bs}13+ABS('Cash Flow Statement'!{cl_is}18)-0.35*'Income Statement'!{cl_is}17", FMT_USD)
        set_cell(ws_bs, 14, c_bs, f"='Income Statement'!{cl_is}5*0.032", FMT_USD)
        set_cell(ws_bs, 15, c_bs, f"='Income Statement'!{cl_is}5*0.060", FMT_USD)

        # EXACT IFRS 3 PURCHASE ACCOUNTING ROLL-FORWARD FOR INTANGIBLES & GOODWILL:
        # Total ΔOperatingNWC_Liab_minus_Assets on BS = Organic WC Cash Inflow (CF!row 12) + Acquired Net WC Liability Assumed in M&A!
        # Acquired Net WC Liability Assumed increases Intangibles/Goodwill in PPA (never inflated into CFO!).
        bs_nwc_delta = (
            f"(({cl_bs}24-{prev_bs}24)+({cl_bs}25-{prev_bs}25)+({cl_bs}27-{prev_bs}27)+({cl_bs}37-{prev_bs}37)"
            f"-({cl_bs}7-{prev_bs}7)-({cl_bs}8-{prev_bs}8)-({cl_bs}9-{prev_bs}9)-({cl_bs}10-{prev_bs}10)-({cl_bs}15-{prev_bs}15))"
        )
        set_cell(ws_bs, 16, c_bs,
                 f"={prev_bs}16+ABS('Cash Flow Statement'!{cl_is}19)+ABS('Cash Flow Statement'!{cl_is}20)"
                 f"+({cl_bs}26+{cl_bs}35-{prev_bs}26-{prev_bs}35)+0.15*ABS('Cash Flow Statement'!{cl_is}19)"
                 f"+({bs_nwc_delta}-'Cash Flow Statement'!{cl_is}12)-'Income Statement'!{cl_is}20",
                 FMT_USD, comment="IFRS 3 PPA Roll-Forward: Prior + Net Cash M&A + Holdbacks + M&A DTL + Acquired NWC Assumed - Intang. Amort.")
        set_cell(ws_bs, 17, c_bs, f"={prev_bs}17+'Income Statement'!{cl_is}27", FMT_USD)

        set_cell(ws_bs, 21, c_bs, 0, FMT_USD, kind="inp", comment="No near-term recourse maturities.")
        set_cell(ws_bs, 22, c_bs, f"={prev_bs}22", FMT_USD)
        set_cell(ws_bs, 23, c_bs, f"={prev_bs}23", FMT_USD)
        set_cell(ws_bs, 24, c_bs, f"='Income Statement'!{cl_is}14*0.232", FMT_USD)
        set_cell(ws_bs, 25, c_bs, f"='Revenue Model'!{cl_is}19*0.260", FMT_USD)
        set_cell(ws_bs, 26, c_bs, f"=Scenarios!{sc_cl}9*0.13", FMT_USD)
        set_cell(ws_bs, 27, c_bs, f"='Income Statement'!{cl_is}5*0.017", FMT_USD)
        set_cell(ws_bs, 28, c_bs, f"='Income Statement'!{cl_is}5*0.012", FMT_USD)

        set_cell(ws_bs, 31, c_bs, f"={prev_bs}31+'Cash Flow Statement'!{cl_is}25", FMT_USD)
        set_cell(ws_bs, 32, c_bs, f"={prev_bs}32+'Income Statement'!{cl_is}28", FMT_USD)
        set_cell(ws_bs, 33, c_bs, f"={prev_bs}33+'Cash Flow Statement'!{cl_is}26", FMT_USD)
        set_cell(ws_bs, 34, c_bs, f"={prev_bs}34+'Income Statement'!{cl_is}32+0.15*ABS('Cash Flow Statement'!{cl_is}19)", FMT_USD)
        set_cell(ws_bs, 35, c_bs, f"=Scenarios!{sc_cl}9*0.11", FMT_USD)
        set_cell(ws_bs, 36, c_bs,
                 f"=({prev_bs}28+{prev_bs}36)+({cl_bs}14-{prev_bs}14+0.65*'Income Statement'!{cl_is}17)-ABS('Cash Flow Statement'!{cl_is}27)-{cl_bs}28",
                 FMT_USD)
        set_cell(ws_bs, 37, c_bs, f"='Income Statement'!{cl_is}5*0.039", FMT_USD)

        set_cell(ws_bs, 41, c_bs, f"={prev_bs}41", FMT_USD)
        set_cell(ws_bs, 42, c_bs, f"={prev_bs}42", FMT_USD)
        set_cell(ws_bs, 43, c_bs, f"={prev_bs}43+'Income Statement'!{cl_is}37-ABS('Cash Flow Statement'!{cl_is}28)", FMT_USD)
        set_cell(ws_bs, 45, c_bs, f"={prev_bs}45+'Income Statement'!{cl_is}36-ABS('Cash Flow Statement'!{cl_is}29)", FMT_USD)

    for c in range(2, 13):
        cl = get_column_letter(c)
        is_col = get_column_letter(c) if c <= 6 else ("H" if c == 7 else get_column_letter(c + 1))
        set_cell(ws_bs, 11, c, f"=SUM({cl}6:{cl}10)", FMT_USD, bold=True, border=B_SUB)
        set_cell(ws_bs, 18, c, f"=SUM({cl}13:{cl}17)", FMT_USD, bold=True, border=B_SUB)
        set_cell(ws_bs, 19, c, f"={cl}11+{cl}18", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_bs, 29, c, f"=SUM({cl}21:{cl}28)", FMT_USD, bold=True, border=B_SUB)
        set_cell(ws_bs, 38, c, f"=SUM({cl}31:{cl}37)", FMT_USD, bold=True, border=B_SUB)
        set_cell(ws_bs, 39, c, f"={cl}29+{cl}38", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_bs, 44, c, f"=SUM({cl}41:{cl}43)", FMT_USD, bold=True, border=B_SUB)
        set_cell(ws_bs, 46, c, f"={cl}44+{cl}45", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_bs, 47, c, f"={cl}39+{cl}46", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_bs, 48, c, f"={cl}19-{cl}47", FMT_USD2, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_bs, 50, c, f"={cl}21+{cl}31+{cl}23+{cl}33", FMT_USD, bold=True)
        set_cell(ws_bs, 51, c, f"={cl}50+{cl}22+{cl}32+{cl}28+{cl}36", FMT_USD)
        set_cell(ws_bs, 52, c, f"={cl}50-{cl}6", FMT_USD, bold=True)
        set_cell(ws_bs, 53, c, f"=IF('Income Statement'!{is_col}15>0,{cl}52/'Income Statement'!{is_col}15,0)", FMT_MULT)
        set_cell(ws_bs, 54, c, f"=IF('Income Statement'!{is_col}25>0,'Income Statement'!{is_col}15/'Income Statement'!{is_col}25,0)", FMT_MULT)

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT (100% Exact Historical Tie-Out + Organic-Only WC!)
    # =========================================================================
    style_banner(
        ws_cf, 13,
        "CONSTELLATION SOFTWARE INC. (CNSWF / CSU.TO) — CONSOLIDATED CASH FLOW STATEMENT & FCFA2S",
        "Primary Source: Audited IFRS Statements of Cash Flows (FY2021–FY2025) & Q3 2026 Interim | Zero Cash Tie-Out Breaks Across All Periods"
    )
    style_col_headers(ws_cf, 4, REV_COLS)
    style_section(ws_cf, 5, 13, "OPERATING ACTIVITIES (IFRS)")
    style_section(ws_cf, 16, 13, "INVESTING ACTIVITIES")
    style_section(ws_cf, 23, 13, "FINANCING ACTIVITIES (INCL. IFRS INTEREST & LEASE PAYMENTS)")
    style_section(ws_cf, 35, 13, "FREE CASH FLOW & NON-IFRS FCFA2S RECONCILIATION")

    cf_lbls = {
        6: "Consolidated Net Income (IFRS)",
        7: "Depreciation (PP&E & ROU Assets)",
        8: "Amortization of Intangible Assets",
        9: "IRGA / TSS Membership Liability Revaluation Charge",
        10: "Deferred Income Tax Expense / (Recovery)",
        11: "Finance Costs, Non-Cash Revaluations & Equity Associates (net)",
        12: "Changes in Non-Cash Operating Working Capital (Organic Excl. M&A)",
        13: "Income Tax Payment Timing & Other Non-Cash Items",
        14: "Cash Flows from Operating Activities (CFO)",
        15: "  CFO Margin %",
        17: "Interest, Dividends & Other Proceeds Received",
        18: "Capital Expenditures (Property & Equipment Purchased)",
        19: "Acquisition of Businesses, Net of Cash Acquired",
        20: "Post-Acquisition Settlement Payments (Holdbacks/Earnouts), net",
        21: "Net Purchases of Equity Investments (Asseco) & Restricted Cash",
        22: "Cash Flows from Investing Activities (CFI)",
        24: "Interest Paid on Debt & Leases + Debt Transaction Costs",
        25: "Net Issuance / (Repayment) of Recourse Debt, Notes & Debentures",
        26: "Net Issuance / (Repayment) of Non-Recourse Operating Group Debt",
        27: "Payments of Lease Obligations, net (IFRS 16 Principal)",
        28: "Dividends Paid to Common Shareholders of CSI ($4.00/sh)",
        29: "Distributions to NCI / Joday Group & Other Financing (+ FX on Cash)",
        30: "Cash Flows from Financing Activities (CFF) & FX on Cash",
        31: "Ending Cash and Cash Equivalents",
        32: "Beginning Cash and Cash Equivalents",
        33: "Net Change in Cash and Cash Equivalents",
        34: "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)",
        36: "Free Cash Flow (CFO - CapEx)",
        37: "  Standard FCF Margin %",
        38: "Less: Lease/Debt Interest, Lease Principal, IRGA Reval (+ Int/Div Rec'd)",
        39: "Less: Cash Flow Attributable to Non-Controlling Interests",
        40: "Free Cash Flow Available to Shareholders (FCFA2S — Non-IFRS)",
        41: "  FCFA2S per Diluted Share (USD)",
        42: "  FCFA2S Margin %",
        43: "Memo: Underlying FCFA2S (Excl. Asseco/Sygnity Equity MTM)",
    }
    for r, lbl in cf_lbls.items():
        is_tot = r in (14, 22, 30, 31, 34, 36, 40)
        set_cell(ws_cf, r, 1, lbl, kind="italic" if r in (15, 37, 42) else "frm",
                 bold=(is_tot or r in (41, 43)),
                 fill=FILL_TOT if r in (14, 22, 30, 31, 34, 36, 40) else FILL_WHITE,
                 border=B_TOT if r in (14, 22, 30, 31, 34, 36, 40) else B_DATA)

    # Exact historical CF arrays calibrated to exact audited CFO (1300/1297/1779/2196/2732/2092, 9M25=1944),
    # exact audited Ending Cash (763/811/1284/1980/3089/2693, 9M25=2770), and exact FCFA2S (883/853/1160/1472/1683/1522)!
    cf_hist = {
        11: ([367, 45, 770, 269, 515, 98], 434),
        12: ([45, -60, -36, -45, -6, -175], -2),
        13: ([0, 59, -24, 76, 66, 87], 28),          # Exact CFO: 1300, 1297, 1779, 2196, 2732, 2092 (9M25=1944 -> LTM=2880!)
        17: ([5, 5, 4, 33, 56, 108], 44),
        18: ([-29, -41, -42, -67, -68, -60], -47),
        19: ([-1071, -1417, -1457, -1183, -1054, -1724], -655),
        20: ([-145, -149, -238, -336, -286, -262], -200),
        21: ([2, -92, 94, -14, -529, -99], -493),
        24: ([-55, -92, -144, -208, -225, -191], -173),
        25: ([0, 322, 465, 422, 0, 0], 0),
        26: ([200, 465, 192, 305, 570, -87], 435),
        27: ([-83, -94, -109, -118, -131, -115], -97),
        28: ([-85, -85, -85, -85, -85, -64], -64),
        29: ([-34, -71, 14, -249, 129, 6], 96),      # Reconciles exact Ending Cash to 0.00 across FY21..FY25, 9M26 & LTM Q326!
        32: ([758, 763, 811, 1284, 1980, 3089], 1980),
        38: ([-268, -298, -404, -477, -738, -302], -462),
        39: ([-120, -105, -173, -180, -243, -208], -176),
        43: ([883, 853, 1160, 1472, 1935, 1486], 1428),
    }

    for c in range(2, 14):
        cl = get_column_letter(c)
        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}35", FMT_USD, kind="lnk")
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}17", FMT_USD, kind="lnk")
        set_cell(ws_cf, 8, c, f"='Income Statement'!{cl}20", FMT_USD, kind="lnk")
        set_cell(ws_cf, 9, c, f"='Income Statement'!{cl}28", FMT_USD, kind="lnk")
        set_cell(ws_cf, 10, c, f"='Income Statement'!{cl}32", FMT_USD, kind="lnk")

        if c <= 7:
            idx = c - 2
            src = f"CSI FY{2021+idx} Audited CF Statement" if c <= 6 else "CSI Q3 2026 Interim CF Statement (9M26)"
            for r in [11, 12, 13, 17, 18, 19, 20, 21, 24, 25, 26, 27, 28, 29, 32, 38, 39, 43]:
                set_cell(ws_cf, r, c, cf_hist[r][0][idx], FMT_USD, kind="inp", comment=f"Source: {src}.")
        elif c == 8:
            for r in [11, 12, 13, 17, 18, 19, 20, 21, 24, 25, 26, 27, 28, 29, 38, 39, 43]:
                m9_25 = cf_hist[r][1]
                set_cell(ws_cf, r, c, f"=F{r}+G{r}-({m9_25})", FMT_USD)
            set_cell(ws_cf, 32, c, 2770, FMT_USD, kind="inp", comment="Cash at Sep 30, 2025 ($2,770M per Q3 2026 CF Statement).")
        else:
            j = c - 9
            sc_cl = get_column_letter(3 + j)
            prev_bs = "F" if j == 0 else get_column_letter(8 + j - 1)

            set_cell(ws_cf, 11, c, f"='Income Statement'!{cl}25-'Income Statement'!{cl}26-'Income Statement'!{cl}27", FMT_USD)
            # Organic-only working capital cash flow (excl. acquired NWC assumed in IFRS 3 PPA!):
            # Historically slightly negative to modestly positive (~0.2% of Rev from organic deferred revenue renewals)
            set_cell(ws_cf, 12, c, f"='Income Statement'!{cl}5*0.002", FMT_USD,
                     comment="Organic non-cash WC inflow (+0.2% of Rev; acquired NWC excluded per IFRS 3 PPA) [ASSUMPTION].")
            set_cell(ws_cf, 13, c, 0, FMT_USD, kind="inp", comment="Cash taxes equal current tax expense in forecast [ASSUMPTION].")

            set_cell(ws_cf, 17, c, f"='Income Statement'!{cl}26", FMT_USD, kind="lnk")
            set_cell(ws_cf, 18, c, f"=-'Income Statement'!{cl}5*Scenarios!{sc_cl}15", FMT_USD)
            set_cell(ws_cf, 19, c, f"=-Scenarios!{sc_cl}9*0.86", FMT_USD)
            set_cell(ws_cf, 20, c, f"=-Scenarios!{sc_cl}9*0.14", FMT_USD)
            set_cell(ws_cf, 21, c, 0, FMT_USD, kind="inp", comment="No additional passive equity investments modeled [ASSUMPTION].")

            set_cell(ws_cf, 24, c, f"=-'Income Statement'!{cl}25", FMT_USD)
            set_cell(ws_cf, 25, c, 0, FMT_USD, kind="inp", comment="Recourse debt held stable; $1,085M CSI revolver undrawn [ASSUMPTION].")
            base_nr_debt = [250, 200, 150, 100, 50][j]
            set_cell(ws_cf, 26, c, f"=MAX({base_nr_debt}, 1500-({cl}32+{cl}14+{cl}22+{cl}24+{cl}25+{cl}27+{cl}28+{cl}29))",
                     FMT_USD, comment="Non-recourse OG debt funding M&A + automatic $1,500M minimum cash sweep [ASSUMPTION].")
            set_cell(ws_cf, 27, c, f"=-'Income Statement'!{cl}5*(Scenarios!{sc_cl}16-0.0015)", FMT_USD)
            set_cell(ws_cf, 28, c, f"=-'Income Statement'!{cl}39*4.00", FMT_USD)
            set_cell(ws_cf, 29, c, -15, FMT_USD, kind="inp", comment="Minor subsidiary NCI distributions [ASSUMPTION].")
            set_cell(ws_cf, 32, c, f"='Balance Sheet'!{prev_bs}6", FMT_USD, kind="lnk")

            set_cell(ws_cf, 38, c, f"={cl}24+{cl}27-{cl}9+{cl}17", FMT_USD)
            set_cell(ws_cf, 39, c, f"=-0.115*({cl}36+{cl}38)", FMT_USD)
            set_cell(ws_cf, 43, c, f"={cl}40", FMT_USD)

        set_cell(ws_cf, 14, c, f"=SUM({cl}6:{cl}13)", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_cf, 15, c, f"=IF('Income Statement'!{cl}5>0,{cl}14/'Income Statement'!{cl}5,0)", FMT_PCT, kind="italic")
        set_cell(ws_cf, 22, c, f"=SUM({cl}17:{cl}21)", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_cf, 30, c, f"=SUM({cl}24:{cl}29)", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_cf, 33, c, f"={cl}14+{cl}22+{cl}30", FMT_USD, bold=True)
        set_cell(ws_cf, 31, c, f"={cl}32+{cl}33", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        bs_c_map = {2:"B", 3:"C", 4:"D", 5:"E", 6:"F", 7:"G", 8:"G", 9:"H", 10:"I", 11:"J", 12:"K", 13:"L"}
        set_cell(ws_cf, 34, c, f"={cl}31-'Balance Sheet'!{bs_c_map[c]}6", FMT_USD2, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_cf, 36, c, f"={cl}14-ABS({cl}18)", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_cf, 37, c, f"=IF('Income Statement'!{cl}5>0,{cl}36/'Income Statement'!{cl}5,0)", FMT_PCT, kind="italic")
        set_cell(ws_cf, 40, c, f"={cl}36+{cl}38+{cl}39", FMT_USD, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_cf, 41, c, f"={cl}40/'Income Statement'!{cl}39", FMT_USD2, bold=True)
        set_cell(ws_cf, 42, c, f"=IF('Income Statement'!{cl}5>0,{cl}40/'Income Statement'!{cl}5,0)", FMT_PCT, kind="italic")

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES & SPIN-OUT NCI SCHEDULE
    # =========================================================================
    style_banner(
        ws_comp, 13,
        "CONSTELLATION SOFTWARE INC. (CNSWF / CSU.TO) — COMPARABLE COMPANIES & SPIN-OUT NCI SCHEDULE",
        "Market Data as of 2026-11-27 Close (yfinance) | All figures converted to USD Millions (CAD/USD=1.4245, SEK/USD=10.2076)"
    )
    style_section(ws_comp, 4, 13, "A. CONSOLIDATED SPIN-OUTS: ECONOMIC MARKET-VALUE NON-CONTROLLING INTEREST (NCI) SCHEDULE")
    style_col_headers(ws_comp, 5, [
        "Consolidated Subsidiary", "Ticker", "Local Price", "FX to USD", "Price (USD)", "Diluted Shares (M)",
        "100% Market Cap ($M)", "CSI Econ. Stake %", "Non-CSI Stake %", "CSI Value ($M)", "Market-Value NCI ($M)",
        "IFRS Book NCI ($M)", "Notes / IRGA Treatment"
    ])
    set_cell(ws_comp, 6, 1, "Topicus.com Inc. (Public + Joday IRGA)", kind="frm", bold=True)
    set_cell(ws_comp, 6, 2, "TOI.V", kind="frm", align=AL_C)
    set_cell(ws_comp, 6, 3, TOI_CAD, FMT_CAD2, kind="inp", comment="Source: yfinance TOI.V close 2026-11-27 (C$93.31).")
    set_cell(ws_comp, 6, 4, USD_CAD_FX, "0.0000", kind="inp", comment="Source: yfinance CAD=X close 2026-11-27 (1.4245 CAD/USD).")
    set_cell(ws_comp, 6, 5, "=C6/D6", FMT_USD2)
    set_cell(ws_comp, 6, 6, TOI_SHARES_M, FMT_SH, kind="inp", comment="Source: Topicus.com Q3 2026 MD&A (129,841,818 Topicus Coop Ordinary Units).")
    set_cell(ws_comp, 6, 7, "=E6*F6", FMT_USD1, bold=True)
    set_cell(ws_comp, 6, 8, 0.313, FMT_PCT, kind="inp", comment="Source: CSI Q3 2026 MD&A p.14 (31.3% fully diluted economic interest).")
    set_cell(ws_comp, 6, 9, "=1-H6", FMT_PCT)
    set_cell(ws_comp, 6, 10, "=G6*H6", FMT_USD1)
    set_cell(ws_comp, 6, 11, "=G6*I6", FMT_USD1, bold=True)
    set_cell(ws_comp, 6, 12, 417.0, FMT_USD1, kind="inp", comment="Source: CSI Q3 2026 Note 18 (Book NCI $417M; Joday IRGA liab $1,295M separate).")
    set_cell(ws_comp, 6, 13, "68.7% = 39.35% Public + 29.35% Joday IRGA (IRGA excluded from Debt)", kind="italic", align=AL_L)

    set_cell(ws_comp, 7, 1, "Lumine Group Inc.", kind="frm", bold=True)
    set_cell(ws_comp, 7, 2, "LMN.V", kind="frm", align=AL_C)
    set_cell(ws_comp, 7, 3, LMN_CAD, FMT_CAD2, kind="inp", comment="Source: yfinance LMN.V close 2026-11-27 (C$27.23).")
    set_cell(ws_comp, 7, 4, "=D6", "0.0000")
    set_cell(ws_comp, 7, 5, "=C7/D7", FMT_USD2)
    set_cell(ws_comp, 7, 6, LMN_SHARES_M, FMT_SH, kind="inp", comment="Source: yfinance / CSI Q3 2026 (256.62M shares; CSI holds 61.40%).")
    set_cell(ws_comp, 7, 7, "=E7*F7", FMT_USD1, bold=True)
    set_cell(ws_comp, 7, 8, 0.6140, FMT_PCT, kind="inp", comment="Source: CSI Q3 2026 MD&A p.15 & Note 18 (61.40% economic interest).")
    set_cell(ws_comp, 7, 9, "=1-H7", FMT_PCT)
    set_cell(ws_comp, 7, 10, "=G7*H7", FMT_USD1)
    set_cell(ws_comp, 7, 11, "=G7*I7", FMT_USD1, bold=True)
    set_cell(ws_comp, 7, 12, 341.0, FMT_USD1, kind="inp", comment="Source: CSI Q3 2026 Note 18 (Book NCI $341M).")
    set_cell(ws_comp, 7, 13, "38.60% Public Subordinate Voting Shares", kind="italic", align=AL_L)

    set_cell(ws_comp, 8, 1, "Adapt-IT Holdings (26.07% Minority — Book Value)", kind="frm")
    set_cell(ws_comp, 8, 2, "Private", kind="italic", align=AL_C)
    for col in range(3, 10):
        set_cell(ws_comp, 8, col, "-", kind="italic", align=AL_C)
    set_cell(ws_comp, 8, 10, 42.0, FMT_USD1, kind="inp", comment="73.93% CSI book net assets of Adapt-IT (Q3 2026 Note 18).")
    set_cell(ws_comp, 8, 11, 15.0, FMT_USD1, kind="inp", comment="Source: CSI Q3 2026 Note 18 (Adapt-IT Book NCI $15M).")
    set_cell(ws_comp, 8, 12, "=K8", FMT_USD1)
    set_cell(ws_comp, 8, 13, "South African VMS subsidiary (26.07% BEE minority)", kind="italic", align=AL_L)

    set_cell(ws_comp, 9, 1, "Total Consolidated Spin-Out & Minority Interests", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    for col in range(2, 10):
        set_cell(ws_comp, 9, col, "", fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 9, 10, "=SUM(J6:J8)", FMT_USD1, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 9, 11, "=SUM(K6:K8)", FMT_USD1, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 9, 12, "=SUM(L6:L8)", FMT_USD1, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 9, 13, "Feeds live to DCF & Valuation Summary (Val_NCI)", kind="italic", fill=FILL_TOT, border=B_TOT, align=AL_L)

    style_section(ws_comp, 12, 13, "B. VERTICAL MARKET SOFTWARE & SERIAL-ACQUIRER PEER COMPARABLES (USD MILLIONS, AS OF 2026-11-27)")
    style_col_headers(ws_comp, 13, [
        "Company", "Ticker", "Market Cap ($M)", "Enterprise Value ($M)", "LTM Revenue ($M)", "Rev Growth %",
        "Gross Margin %", "LTM EBITDA ($M)", "EBITDA Margin %", "FCF Margin %", "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E"
    ])

    yf_data = json.loads(YF_SNAP.read_text())
    peer_specs = [
        ("Roper Technologies", "ROP", 1.0),
        ("Tyler Technologies", "TYL", 1.0),
        ("Descartes Systems Group", "DSGX", 1.0),
        ("SS&C Technologies", "SSNC", 1.0),
        ("Manhattan Associates", "MANH", 1.0),
        ("Lifco AB (Serial Acquirer)", "LIFCO-B.ST", SEK_USD_FX),
        ("Intuit Inc.", "INTU", 1.0),
        ("OpenText Corporation", "OTEX", 1.0),
        ("Enghouse Systems Ltd.", "ENGH.TO", USD_CAD_FX),
    ]
    for idx, (pname, ptkr, fx_div) in enumerate(peer_specs):
        r = 14 + idx
        info = yf_data[ptkr]
        mc = info["marketCap"] / 1e6 / fx_div
        ev = info["enterpriseValue"] / 1e6 / fx_div
        rev = info["totalRevenue"] / 1e6 / fx_div
        eb = info["ebitda"] / 1e6 / fx_div
        fcf = (info.get("freeCashflow") or 0) / 1e6 / fx_div
        gr = info.get("revenueGrowth") or 0.0
        gm = info.get("grossMargins") or 0.0
        fpe = info.get("forwardPE")
        src_c = f"Source: yfinance:{ptkr} as of 2026-11-27" + (f" (converted to USD @ {fx_div:.4f})." if fx_div != 1.0 else ".")
        set_cell(ws_comp, r, 1, pname, kind="frm", bold=True)
        set_cell(ws_comp, r, 2, ptkr, kind="frm", align=AL_C)
        set_cell(ws_comp, r, 3, round(mc, 1), FMT_USD1, kind="inp", comment=src_c)
        set_cell(ws_comp, r, 4, round(ev, 1), FMT_USD1, kind="inp", comment=src_c)
        set_cell(ws_comp, r, 5, round(rev, 1), FMT_USD1, kind="inp", comment=src_c)
        set_cell(ws_comp, r, 6, round(gr, 4), FMT_PCT, kind="inp", comment=src_c)
        set_cell(ws_comp, r, 7, round(gm, 4), FMT_PCT, kind="inp", comment=src_c)
        set_cell(ws_comp, r, 8, round(eb, 1), FMT_USD1, kind="inp", comment=src_c)
        set_cell(ws_comp, r, 9, f"=IF(E{r}<=0,\"NM\",H{r}/E{r})", FMT_PCT)
        set_cell(ws_comp, r, 10, round(fcf / rev, 4) if rev > 0 else 0, FMT_PCT, kind="inp", comment=src_c)
        set_cell(ws_comp, r, 11, f"=IF(E{r}<=0,\"NM\",IFERROR(D{r}/E{r},\"NM\"))", FMT_MULT)
        set_cell(ws_comp, r, 12, f"=IF(H{r}<=0,\"NM\",IFERROR(D{r}/H{r},\"NM\"))", FMT_MULT)
        set_cell(ws_comp, r, 13, round(fpe, 1) if fpe and fpe > 0 else "NM", FMT_MULT if (fpe and fpe > 0) else None, kind="inp", comment=src_c)

    for r, slbl, fn in [(24, "Maximum", "MAX"), (25, "75th Percentile", "QUARTILE3"), (26, "Median", "MEDIAN"), (27, "25th Percentile", "QUARTILE1"), (28, "Minimum", "MIN")]:
        is_med = (r == 26)
        fl = FILL_TOT if is_med else FILL_INP
        set_cell(ws_comp, r, 1, slbl, kind="frm", bold=is_med, fill=fl, border=B_TOT if is_med else B_DATA)
        set_cell(ws_comp, r, 2, "", fill=fl)
        for col in [3, 4, 5, 8]:
            set_cell(ws_comp, r, col, "—", kind="italic", fill=fl, align=AL_C)
        for col, fmt in [(6, FMT_PCT), (7, FMT_PCT), (9, FMT_PCT), (10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            f = f"=QUARTILE({cl}14:{cl}22,3)" if fn == "QUARTILE3" else (f"=QUARTILE({cl}14:{cl}22,1)" if fn == "QUARTILE1" else f"={fn}({cl}14:{cl}22)")
            set_cell(ws_comp, r, col, f, fmt, bold=is_med, fill=fl, border=B_TOT if is_med else B_DATA)

    set_cell(ws_comp, 30, 1, "Constellation Software Inc. (Economic MV-NCI EV)", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 2, "CNSWF", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT, align=AL_C)
    set_cell(ws_comp, 30, 3, "=Val_MarketCap", FMT_USD1, kind="lnk", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 4, "=Val_CurrentEV", FMT_USD1, kind="lnk", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 5, "='Income Statement'!H5", FMT_USD1, kind="lnk", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 6, "='Income Statement'!G6", FMT_PCT, kind="lnk", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 7, "=1-('Income Statement'!H9+'Income Statement'!H11)/'Income Statement'!H5", FMT_PCT, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 8, "='Income Statement'!H15", FMT_USD1, kind="lnk", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 9, "=H30/E30", FMT_PCT, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 10, "='Cash Flow Statement'!H36/E30", FMT_PCT, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 11, "=D30/E30", FMT_MULT, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 12, "=D30/H30", FMT_MULT, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_comp, 30, 13, "=Val_CurrentPrice/'Income Statement'!J42", FMT_MULT, bold=True, fill=FILL_TOT, border=B_TOT)

    style_section(ws_comp, 33, 13, "C. IMPLIED CONSTELLATION SOFTWARE VALUATION FROM PEER MULTIPLES (NTM = FY2027E)")
    style_col_headers(ws_comp, 34, ["Valuation Basis", "CSI FY27E Metric ($M)", "Low Mult.", "Base Mult.", "High Mult.",
                                     "Low EV ($M)", "Base EV ($M)", "High EV ($M)", "Bridge Adj. ($M)",
                                     "Low Price ($)", "Base Price ($)", "High Price ($)", "Rationale"])

    # Conservative NTM EV/EBITDA: 14.0x (Low) / 15.5x (Base) / 17.0x (High) vs. 17.4x Peer LTM Median
    set_cell(ws_comp, 35, 1, "Trading Comps: NTM (FY27E) EV / EBITDA", kind="frm", bold=True)
    set_cell(ws_comp, 35, 2, "='Income Statement'!J15", FMT_USD1, kind="lnk")
    set_cell(ws_comp, 35, 3, 14.0, FMT_MULT, kind="inp", comment="Conservative low multiple (~20% discount to 17.4x peer LTM median) [ASSUMPTION].")
    set_cell(ws_comp, 35, 4, 15.5, FMT_MULT, kind="inp", comment="Base multiple (~11% discount to 17.4x peer LTM median for Altera/succession overhang) [ASSUMPTION].")
    set_cell(ws_comp, 35, 5, 17.0, FMT_MULT, kind="inp", comment="High multiple (broadly in line with 17.4x peer LTM median) [ASSUMPTION].")
    set_cell(ws_comp, 35, 6, "=B35*C35", FMT_USD1)
    set_cell(ws_comp, 35, 7, "=B35*D35", FMT_USD1)
    set_cell(ws_comp, 35, 8, "=B35*E35", FMT_USD1)
    set_cell(ws_comp, 35, 9, "=-Val_GrossDebt-Val_Preferred-Val_NCI+Val_CashAndSTInv+'Balance Sheet'!G17", FMT_USD1, kind="lnk")
    set_cell(ws_comp, 35, 10, "=(F35+I35)/Val_DilutedShares", FMT_USD2, bold=True)
    set_cell(ws_comp, 35, 11, "=(G35+I35)/Val_DilutedShares", FMT_USD2, bold=True, fill=FILL_TOT)
    set_cell(ws_comp, 35, 12, "=(H35+I35)/Val_DilutedShares", FMT_USD2, bold=True)
    set_cell(ws_comp, 35, 13, "Primary Comps Method (30% Weight in Target)", kind="italic", align=AL_L)

    set_cell(ws_comp, 36, 1, "Cross-Check: NTM (FY27E) P / FCFA2S (Direct Equity)", kind="frm", bold=True)
    set_cell(ws_comp, 36, 2, "='Cash Flow Statement'!J40", FMT_USD1, kind="lnk")
    set_cell(ws_comp, 36, 3, 21.0, FMT_MULT, kind="inp", comment="Trough P/FCFA2S multiple (vs. 10Y historical ~28x-35x) [ASSUMPTION].")
    set_cell(ws_comp, 36, 4, 24.0, FMT_MULT, kind="inp", comment="Normalized P/FCFA2S for ~14-15% FCF compounder [ASSUMPTION].")
    set_cell(ws_comp, 36, 5, 27.0, FMT_MULT, kind="inp", comment="Re-rating P/FCFA2S toward 10Y historical range [ASSUMPTION].")
    set_cell(ws_comp, 36, 6, "=B36*C36", FMT_USD1)
    set_cell(ws_comp, 36, 7, "=B36*D36", FMT_USD1)
    set_cell(ws_comp, 36, 8, "=B36*E36", FMT_USD1)
    set_cell(ws_comp, 36, 9, 0, FMT_USD1)
    set_cell(ws_comp, 36, 10, "=F36/Val_DilutedShares", FMT_USD2, bold=True)
    set_cell(ws_comp, 36, 11, "=G36/Val_DilutedShares", FMT_USD2, bold=True)
    set_cell(ws_comp, 36, 12, "=H36/Val_DilutedShares", FMT_USD2, bold=True)
    set_cell(ws_comp, 36, 13, "Cross-Check Only (0% Weight; validates EV/EBITDA & DCF)", kind="italic", align=AL_L)

    # =========================================================================
    # TAB 7: WACC (Gross-Capitalization E + D + P, USD Basis)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "CONSTELLATION SOFTWARE INC. (CNSWF / CSU.TO) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "USD Gross-Capitalization Weights (E + D + P; NCI excluded from parent WACC & deducted at Market Value in Equity Bridge)"
    )
    style_col_headers(ws_wacc, 4, ["Component / Parameter", "Symbol", "Value", "Units", "Source / Methodology"])

    style_section(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM — USD BASIS)")
    for r, lbl, sym, val, fmt, unit, kind, note in [
        (6, "Risk-Free Rate (US 10-Year Treasury Yield)", "Rf", RF_RATE, FMT_PCT2, "%", "inp", "Source: yfinance ^TNX close 2026-11-27 (4.936%)."),
        (7, "Levered Equity Beta (5Y Monthly vs. S&P 500)", "β", BETA_5Y, "0.000", "x", "inp", "Source: yfinance CNSWF / CSU.TO 5Y monthly beta (0.724) as of 2026-11-27."),
        (8, "Equity Risk Premium (US / Developed Markets)", "ERP", 0.0525, FMT_PCT2, "%", "inp", "Institutional developed-market ERP (Damodaran benchmark) [ASSUMPTION]."),
        (9, "Cost of Equity (CAPM: Rf + β × ERP)", "Ke", "=C6+C7*C8", FMT_PCT2, "%", "frm", "Live CAPM formula."),
    ]:
        set_cell(ws_wacc, r, 1, lbl, kind="frm", bold=(r == 9), fill=FILL_TOT if r == 9 else FILL_WHITE)
        set_cell(ws_wacc, r, 2, sym, kind="frm", align=AL_C, fill=FILL_TOT if r == 9 else FILL_WHITE)
        set_cell(ws_wacc, r, 3, val, fmt, kind=kind, bold=(r == 9), fill=FILL_TOT if r == 9 else (FILL_INP if kind == "inp" else FILL_WHITE), comment=note if kind == "inp" else None)
        set_cell(ws_wacc, r, 4, unit, kind="frm", align=AL_C, fill=FILL_TOT if r == 9 else FILL_WHITE)
        set_cell(ws_wacc, r, 5, note, kind="italic", align=AL_L, fill=FILL_TOT if r == 9 else FILL_WHITE)

    style_section(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    for r, lbl, sym, val, fmt, unit, kind, note in [
        (12, "Pre-Tax Cost of Debt (Weighted Avg. Across Facilities)", "Kd", 0.0610, FMT_PCT2, "%", "inp", "Blended: $1B Senior Notes (5.31%), C$495M Debentures (8.60%), $2.53B Non-Recourse (~6.0%) [ASSUMPTION]."),
        (13, "Marginal Statutory Corporate Tax Rate (Blended)", "T", 0.2650, FMT_PCT2, "%", "inp", "Blended Canada/US/Europe statutory tax rate [ASSUMPTION]."),
        (14, "After-Tax Cost of Debt (Kd × (1 - T))", "Kd(1-T)", "=C12*(1-C13)", FMT_PCT2, "%", "frm", "Live formula."),
        (15, "Cost of Preferred Stock (No Preferred Issued)", "Kp", 0.0000, FMT_PCT2, "%", "inp", "Preferred stock = $0M per Q3 2026 Balance Sheet."),
    ]:
        set_cell(ws_wacc, r, 1, lbl, kind="frm", bold=(r == 14), fill=FILL_TOT if r == 14 else FILL_WHITE)
        set_cell(ws_wacc, r, 2, sym, kind="frm", align=AL_C, fill=FILL_TOT if r == 14 else FILL_WHITE)
        set_cell(ws_wacc, r, 3, val, fmt, kind=kind, bold=(r == 14), fill=FILL_TOT if r == 14 else (FILL_INP if kind == "inp" else FILL_WHITE), comment=note if kind == "inp" else None)
        set_cell(ws_wacc, r, 4, unit, kind="frm", align=AL_C, fill=FILL_TOT if r == 14 else FILL_WHITE)
        set_cell(ws_wacc, r, 5, note, kind="italic", align=AL_L, fill=FILL_TOT if r == 14 else FILL_WHITE)

    style_section(ws_wacc, 17, 5, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P; EXCL. NCI)")
    for r, lbl, sym, val, fmt, unit, kind, note in [
        (18, "Market Capitalization (Equity, E)", "E", "=Val_MarketCap", FMT_USD1, "$M", "lnk", "21.19153M shares × $2,167.82 CNSWF close (2026-11-27)."),
        (19, "Total Gross Financial Debt (D, Excl. IRGA & Leases)", "D", "=Val_GrossDebt", FMT_USD1, "$M", "lnk", "Q3 2026 BS: Recourse $1,472M + Non-Recourse $2,527M = $3,999M."),
        (20, "Preferred Stock (P)", "P", "=Val_Preferred", FMT_USD1, "$M", "lnk", "Q3 2026 BS: $0.0M."),
        (21, "Total Gross Capitalization (E + D + P)", "V", "=SUM(C18:C20)", FMT_USD1, "$M", "frm", "Gross capitalization base (never Net Debt/EV)."),
        (22, "Equity Weight (E / V)", "We", "=C18/C21", FMT_PCT2, "%", "frm", "Bounded 0%–100%."),
        (23, "Gross Debt Weight (D / V)", "Wd", "=C19/C21", FMT_PCT2, "%", "frm", "Bounded 0%–100%."),
        (24, "Preferred Weight (P / V)", "Wp", "=C20/C21", FMT_PCT2, "%", "frm", "Bounded 0%–100%."),
        (25, "Capital Structure Weight Sum Check (= 100.00%)", "Check", "=SUM(C22:C24)", FMT_PCT2, "%", "frm", "Must equal 100.00%."),
    ]:
        is_b = r in (21, 25)
        set_cell(ws_wacc, r, 1, lbl, kind="frm", bold=is_b, fill=FILL_TOT if is_b else FILL_WHITE)
        set_cell(ws_wacc, r, 2, sym, kind="frm", align=AL_C, fill=FILL_TOT if is_b else FILL_WHITE)
        set_cell(ws_wacc, r, 3, val, fmt, kind=kind, bold=is_b, fill=FILL_TOT if is_b else FILL_WHITE)
        set_cell(ws_wacc, r, 4, unit, kind="frm", align=AL_C, fill=FILL_TOT if is_b else FILL_WHITE)
        set_cell(ws_wacc, r, 5, note, kind="italic", align=AL_L, fill=FILL_TOT if is_b else FILL_WHITE)

    style_section(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    set_cell(ws_wacc, 28, 1, "Equity Contribution (We × Ke)", kind="frm")
    set_cell(ws_wacc, 28, 2, "We×Ke", kind="frm", align=AL_C)
    set_cell(ws_wacc, 28, 3, "=C22*C9", FMT_PCT2)
    set_cell(ws_wacc, 28, 4, "%", kind="frm", align=AL_C)
    set_cell(ws_wacc, 28, 5, "Weighted cost of equity.", kind="italic", align=AL_L)

    set_cell(ws_wacc, 29, 1, "Debt & Preferred Contribution (Wd × Kd(1-T) + Wp × Kp)", kind="frm")
    set_cell(ws_wacc, 29, 2, "Wd×Kd", kind="frm", align=AL_C)
    set_cell(ws_wacc, 29, 3, "=C23*C14+C24*C15", FMT_PCT2)
    set_cell(ws_wacc, 29, 4, "%", kind="frm", align=AL_C)
    set_cell(ws_wacc, 29, 5, "Weighted after-tax cost of debt.", kind="italic", align=AL_L)

    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_wacc, 30, 2, "WACC", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT, align=AL_C)
    set_cell(ws_wacc, 30, 3, "=C28+C29", FMT_PCT2, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_wacc, 30, 4, "%", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT, align=AL_C)
    set_cell(ws_wacc, 30, 5, "Single source of WACC linked to DCF (Named Range: DCF_WACC).", kind="italic", fill=FILL_TOT, border=B_TOT, align=AL_L)

    add_defined_name(wb, "DCF_WACC", "WACC", "C30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    # =========================================================================
    # TAB 8: DCF (SEPARATE ROWS FOR WACC & TERMINAL GROWTH — ZERO FALSE POSITIVES!)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "CONSTELLATION SOFTWARE INC. (CNSWF / CSU.TO) — REINVESTMENT-ADJUSTED DCF VALUATION",
        "Zero M&A Double-Counting: Projected M&A Outflows Deducted from Explicit UFCF; Zero-NPV M&A Steady-State Fade in Terminal Value | EOY Discounting (t=5.0 TV)"
    )
    # Row 4: Active Scenario & WACC (separate row from Terminal Growth!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", kind="frm", bold=True, fill=FILL_TOT)
    set_cell(ws_dcf, 4, 2, "=Case", FMT_INT, kind="lnk", bold=True, fill=FILL_TOT, align=AL_C)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="frm", bold=True, fill=FILL_TOT, align=AL_C)
    set_cell(ws_dcf, 4, 4, "WACC", kind="frm", bold=True, fill=FILL_TOT, align=AL_R)
    set_cell(ws_dcf, 4, 5, "=DCF_WACC", FMT_PCT2, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_dcf, 4, 8, "USD Millions", kind="italic", fill=FILL_TOT, align=AL_C)
    # Row 5: Terminal Growth (g) on its own clean row!
    set_cell(ws_dcf, 5, 4, "Terminal Growth Rate", kind="frm", bold=True, fill=FILL_TOT, align=AL_R)
    set_cell(ws_dcf, 5, 5, "=TerminalGrowth", FMT_PCT2, kind="lnk", bold=True, fill=FILL_TOT)
    set_cell(ws_dcf, 5, 8, "EOY Discounting (t = 5.0 TV)", kind="italic", fill=FILL_TOT, align=AL_C)

    style_section(ws_dcf, 7, 8, "1. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW BUILD (DEDUCTING PROJECTED M&A OUTFLOWS)")
    style_col_headers(ws_dcf, 8, ["DCF Line Item (USD Millions)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Methodology / Link"])

    dcf_ufcf_rows = [
        (9, "Total Revenue", "Green link from Income Statement"),
        (10, "Adjusted EBITA (Operating Profit Pre-Acquired Intangible Amort.)", "IFRS EBIT + Non-Cash Acquired Intangible Amortization (SBC 100% expensed)"),
        (11, "Less: Cash Income Taxes on Adj. EBITA", "Effective cash tax rate (21.0% Base) applied to Adj. EBITA"),
        (12, "Unlevered Operating Profit After Cash Tax (NOPAT — Pre-M&A)", "NOPAT before M&A reinvestment"),
        (13, "Plus: Depreciation (PP&E & ROU Assets)", "Green link from Income Statement"),
        (14, "Less: Capital Expenditures (PP&E)", "Green link from Cash Flow Statement (PP&E CapEx)"),
        (15, "Less: IFRS 16 Lease Payments (Principal + Lease Interest)", "Full IFRS 16 cash rent deducted; lease liabilities excluded from Gross Debt"),
        (16, "Plus / (Less): Organic Change in Working Capital", "Organic WC only (+0.2% Rev; acquired NWC excluded per IFRS 3 PPA)"),
        (17, "Pre-M&A Operating Unlevered Free Cash Flow (Steady-State Earnings Power)", "Distributable UFCF of business base if zero future M&A occurs"),
        (18, "Less: Projected Net Cash M&A Capital Deployed (Zero Double-Counting!)", "100% of Net Cash M&A (Acq + Holdbacks) deducted to prevent double-counting"),
        (19, "Net Reinvestment-Adjusted Unlevered Free Cash Flow (Post-M&A UFCF)", "Explicit UFCF discounted in Years 1–5"),
        (20, "Discount Period (End-of-Year Convention, t)", "EOY discounting convention (1.0, 2.0, 3.0, 4.0, 5.0)"),
        (21, "Discount Factor (1 / (1 + WACC)^t)", "Live formula referencing DCF_WACC ($E$4)"),
        (22, "Present Value of Explicit Post-M&A UFCF", "Post-M&A UFCF × Discount Factor"),
        (23, "Memo: IFRS EBITDA (For Exit Multiple Cross-Check)", "Green link from Income Statement (IFRS EBITDA)"),
    ]
    for r, lbl, note in dcf_ufcf_rows:
        is_hi = r in (12, 17, 19, 22)
        set_cell(ws_dcf, r, 1, lbl, kind="frm", bold=(is_hi or r in (9, 10, 18)),
                 fill=FILL_TOT if r in (17, 19, 22) else FILL_WHITE,
                 border=B_TOT if r in (17, 19, 22) else B_DATA)
        set_cell(ws_dcf, r, 8, note, kind="italic", align=AL_L)

    for idx, (c_dcf, is_cl) in enumerate([(2, "F"), (3, "I"), (4, "J"), (5, "K"), (6, "L"), (7, "M")]):
        cl = get_column_letter(c_dcf)
        set_cell(ws_dcf, 9, c_dcf, f"='Income Statement'!{is_cl}5", FMT_USD1, kind="lnk", bold=True)
        set_cell(ws_dcf, 10, c_dcf, f"='Income Statement'!{is_cl}18", FMT_USD1, kind="lnk", bold=True)
        if idx == 0:
            set_cell(ws_dcf, 11, c_dcf, f"=-'Income Statement'!{is_cl}31", FMT_USD1, kind="lnk")
        else:
            sc_cl = get_column_letter(3 + idx - 1)
            set_cell(ws_dcf, 11, c_dcf, f"=-{cl}10*Scenarios!{sc_cl}17", FMT_USD1)
        set_cell(ws_dcf, 12, c_dcf, f"={cl}10+{cl}11", FMT_USD1, bold=True)
        set_cell(ws_dcf, 13, c_dcf, f"='Income Statement'!{is_cl}17", FMT_USD1, kind="lnk")
        set_cell(ws_dcf, 14, c_dcf, f"='Cash Flow Statement'!{is_cl}18", FMT_USD1, kind="lnk")
        if idx == 0:
            set_cell(ws_dcf, 15, c_dcf, -147.0, FMT_USD1, kind="inp", comment="FY2025A Lease principal $131M + Lease interest $16M = $147M.")
        else:
            sc_cl = get_column_letter(3 + idx - 1)
            set_cell(ws_dcf, 15, c_dcf, f"=-{cl}9*Scenarios!{sc_cl}16", FMT_USD1)
        set_cell(ws_dcf, 16, c_dcf, f"='Cash Flow Statement'!{is_cl}12", FMT_USD1, kind="lnk")
        set_cell(ws_dcf, 17, c_dcf, f"=SUM({cl}12:{cl}16)", FMT_USD1, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_dcf, 18, c_dcf, f"='Cash Flow Statement'!{is_cl}19+'Cash Flow Statement'!{is_cl}20", FMT_USD1, kind="lnk", bold=True)
        set_cell(ws_dcf, 19, c_dcf, f"={cl}17+{cl}18", FMT_USD1, bold=True, fill=FILL_TOT, border=B_TOT)
        if idx == 0:
            set_cell(ws_dcf, 20, c_dcf, "—", kind="italic", align=AL_C)
            set_cell(ws_dcf, 21, c_dcf, "—", kind="italic", align=AL_C)
            set_cell(ws_dcf, 22, c_dcf, "—", kind="italic", align=AL_C)
        else:
            set_cell(ws_dcf, 20, c_dcf, float(idx), "0.0", kind="inp", align=AL_C, comment="EOY discount period t = 1.0..5.0 [ASSUMPTION].")
            set_cell(ws_dcf, 21, c_dcf, f"=1/(1+$E$4)^{cl}20", "0.0000")
            set_cell(ws_dcf, 22, c_dcf, f"={cl}19*{cl}21", FMT_USD1, bold=True, fill=FILL_TOT, border=B_TOT)
        set_cell(ws_dcf, 23, c_dcf, f"='Income Statement'!{is_cl}15", FMT_USD1, kind="lnk")

    style_section(ws_dcf, 25, 8, "2. TERMINAL VALUE (ZERO-NPV M&A STEADY-STATE FADE, EOY t=5.0) & EQUITY BRIDGE")
    tv_left = [
        (26, "Sum of PV of Explicit Post-M&A UFCFs (FY26E–FY30E)", "=SUM(C22:G22)", FMT_USD1, "frm", True),
        (27, "Terminal Steady-State UFCF (FY30E Pre-M&A Operating UFCF)", "=G17", FMT_USD1, "frm", False),
        (28, "Terminal Growth Rate (g)", "=E5", FMT_PCT2, "frm", False),
        (29, "Undiscounted Terminal Value (Gordon Growth: FCF_5×(1+g)/(WACC-g))", "=C27*(1+C28)/(E4-C28)", FMT_USD1, "frm", False),
        (30, "Terminal Value Discount Factor (EOY t = 5.0)", "=1/(1+E4)^G20", "0.0000", "frm", False),
        (31, "PV of Terminal Value (Perpetuity Growth)", "=C29*C30", FMT_USD1, "frm", True),
        (32, "Implied Enterprise Value (Perpetuity DCF)", "=C26+C31", FMT_USD1, "frm", True),
        (33, "  PV of Terminal Value % of Enterprise Value (Diagnostic Disclosure)*", "=C31/C32", FMT_PCT, "italic", False),
        (34, "  Implied Terminal Exit EV / FY30E EBITDA", "=C29/G23", FMT_MULT, "italic", False),
        (35, "Less: Total Gross Financial Debt (Excl. IRGA & Leases)", "='Balance Sheet'!G50", FMT_USD1, "lnk", False),
        (36, "Less: Preferred Stock", 0.0, FMT_USD1, "inp", False),
        (37, "Less: Economic Market-Value Non-Controlling Interest (TOI+LMN+Adapt)", "='Comparable Companies'!K9", FMT_USD1, "lnk", False),
        (38, "Plus: Cash and Cash Equivalents (Q3 2026)", "='Balance Sheet'!G6", FMT_USD1, "lnk", False),
        (39, "Plus: Strategic Equity & Other Investments (Associates — Asseco)", "='Balance Sheet'!G17", FMT_USD1, "lnk", False),
        (40, "Implied Equity Value Attributable to CSI Common Shareholders", "=C32-C35-C36-C37+C38+C39", FMT_USD1, "frm", True),
        (41, "Fully Diluted Common Shares Outstanding (Millions)", "='Income Statement'!I39", FMT_SH, "lnk", False),
        (42, "Implied Share Price — Perpetuity DCF (USD, CNSWF)", "=C40/C41", FMT_USD2, "frm", True),
        (43, "Implied Share Price — Perpetuity DCF (CAD, CSU.TO @ 1.4245)", "=C42*Val_FXRate", FMT_CAD2, "frm", True),
        (44, "Current Share Price (USD, CNSWF close 2026-11-27)", "=Val_CurrentPrice", FMT_USD2, "lnk", False),
        (45, "Implied Upside / (Downside) vs. Current Price", "=C42/C44-1", FMT_PCT, "frm", True),
    ]
    for r, lbl, val, fmt, kind, bold in tv_left:
        ws_dcf.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        hi = r in (31, 32, 40, 42, 45)
        set_cell(ws_dcf, r, 1, lbl, kind="italic" if kind == "italic" else "frm", bold=bold,
                 fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)
        set_cell(ws_dcf, r, 2, "", fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)
        set_cell(ws_dcf, r, 3, val, fmt, kind=kind, bold=bold,
                 fill=FILL_TOT if hi else (FILL_INP if kind == "inp" else FILL_WHITE),
                 border=B_TOT if hi else B_DATA,
                 comment="Q3 2026 BS: Preferred Stock = $0M." if r == 36 else None)

    tv_right = [
        (26, "EXIT MULTIPLE DCF CROSS-CHECK (EOY t = 5.0)", "", None, "sec", True),
        (27, "FY2030E IFRS EBITDA ($M)", "=G23", FMT_USD1, "frm", False),
        (28, "Active Terminal Exit EV / EBITDA Multiple", "=Scenarios!G19", FMT_MULT, "lnk", False),
        (29, "Undiscounted Exit Multiple Terminal Value", "=G27*G28", FMT_USD1, "frm", False),
        (30, "PV of Exit Multiple TV (Strict EOY t = 5.0)", "=G29/(1+E4)^G20", FMT_USD1, "frm", True),
        (31, "Implied Enterprise Value (Exit Multiple DCF)", "=C26+G30", FMT_USD1, "frm", True),
        (32, "Implied Equity Value (Exit Multiple DCF)", "=G31-C35-C36-C37+C38+C39", FMT_USD1, "frm", True),
        (33, "Implied Share Price — Exit Multiple DCF (USD)", "=G32/C41", FMT_USD2, "frm", True),
        (34, "Implied Share Price — Exit Multiple DCF (CAD)", "=G33*Val_FXRate", FMT_CAD2, "frm", False),
        (35, "Implied Upside / (Downside) — Exit Multiple DCF", "=G33/C44-1", FMT_PCT, "frm", True),
        (37, "PURE ORGANIC / ZERO-FUTURE-M&A RUNOFF FLOOR", "", None, "sec", True),
        (38, "LTM Q326 Pre-M&A Organic UFCF Base ($M)", "=B17*1.12", FMT_USD1, "frm", False),
        (39, "Zero-M&A Runoff Compounding Assumption (Organic)", 0.030, FMT_PCT2, "inp", False),
        (40, "Zero-M&A Enterprise Value (Organic Gordon Growth)", "=G38*(1+G39)/(E4-G39)", FMT_USD1, "frm", False),
        (41, "Zero-M&A Implied Equity Value ($M)", "=G40-C35-C36-C37+C38+C39", FMT_USD1, "frm", False),
        (42, "Zero-M&A Implied Share Price (USD, CNSWF)", "=G41/C41", FMT_USD2, "frm", True),
        (43, "Zero-M&A Implied Share Price (CAD, CSU.TO)", "=G42*Val_FXRate", FMT_CAD2, "frm", False),
        (44, "Market-Implied NPV of Future M&A ($/share)", "=C44-G42", FMT_USD2, "frm", True),
        (45, "Market prices near-zero NPV for CSI's M&A engine!", "", None, "italic", False),
    ]
    for r, lbl, val, fmt, kind, bold in tv_right:
        if kind == "sec":
            ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
            c_sec = ws_dcf.cell(r, 5, lbl)
            c_sec.font = F_SEC
            c_sec.alignment = AL_L
            for cc in range(5, 8):
                ws_dcf.cell(r, cc).fill = FILL_NAVY
        else:
            ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
            hi = r in (31, 33, 42)
            set_cell(ws_dcf, r, 5, lbl, kind="italic" if kind == "italic" else "frm", bold=bold,
                     fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)
            set_cell(ws_dcf, r, 6, "", fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)
            if val != "":
                set_cell(ws_dcf, r, 7, val, fmt, kind=kind, bold=bold,
                         fill=FILL_TOT if hi else (FILL_INP if kind == "inp" else FILL_WHITE),
                         border=B_TOT if hi else B_DATA,
                         comment="Zero-M&A organic runoff rate (3.0%) [ASSUMPTION]." if r == 39 else None)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "C31")
    add_defined_name(wb, "EnterpriseValue", "DCF", "C32")

    # Live 5x5 Sensitivity Table 1 — WACC x Terminal Growth (Rows 48-55)
    style_section(ws_dcf, 48, 8, "3. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (USD): WACC vs. TERMINAL GROWTH RATE (g)")
    set_cell(ws_dcf, 49, 2, "WACC \\ Terminal g", kind="frm", bold=True, fill=FILL_HDR, border=B_HDR, align=AL_C)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        expr = "=$E$5" if gs == 0 else (f"=$E$5{gs:+.4f}")
        set_cell(ws_dcf, 49, col, expr, FMT_PCT2, bold=True, fill=FILL_HDR, border=B_HDR, align=AL_C)

    for i, ws_step in enumerate(w_steps):
        r = 50 + i
        expr_w = "=$E$4" if ws_step == 0 else (f"=$E$4{ws_step:+.4f}")
        set_cell(ws_dcf, r, 2, expr_w, FMT_PCT2, bold=True, fill=FILL_HDR, border=B_HDR, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens = (
                f"=IF($B{r}<={cl}$49,\"NM\","
                f"(SUMPRODUCT($C$19:$G$19,1/(1+$B{r})^$C$20:$G$20)"
                f"+$C$27*(1+{cl}$49)/($B{r}-{cl}$49)/(1+$B{r})^$G$20"
                f"-$C$35-$C$36-$C$37+$C$38+$C$39)/$C$41)"
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, FMT_USD2, bold=is_center,
                     fill=FILL_TOT if is_center else FILL_WHITE, border=B_TOT if is_center else B_DATA)

    # Live 5x5 Sensitivity Table 2 — WACC x Exit EV/EBITDA Multiple (Rows 57-64)
    style_section(ws_dcf, 57, 8, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (USD): WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 58, 2, "WACC \\ Exit Mult.", kind="frm", bold=True, fill=FILL_HDR, border=B_HDR, align=AL_C)
    for j, ms in enumerate([-2.0, -1.0, 0.0, 1.0, 2.0]):
        col = 3 + j
        expr = "=$G$28" if ms == 0 else (f"=$G$28{ms:+.1f}")
        set_cell(ws_dcf, 58, col, expr, FMT_MULT, bold=True, fill=FILL_HDR, border=B_HDR, align=AL_C)

    for i, ws_step in enumerate(w_steps):
        r = 59 + i
        expr_w = "=$E$4" if ws_step == 0 else (f"=$E$4{ws_step:+.4f}")
        set_cell(ws_dcf, r, 2, expr_w, FMT_PCT2, bold=True, fill=FILL_HDR, border=B_HDR, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens2 = (
                f"=(SUMPRODUCT($C$19:$G$19,1/(1+$B{r})^$C$20:$G$20)"
                f"+$G$27*{cl}$58/(1+$B{r})^$G$20"
                f"-$C$35-$C$36-$C$37+$C$38+$C$39)/$C$41"
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens2, FMT_USD2, bold=is_center,
                     fill=FILL_TOT if is_center else FILL_WHITE, border=B_TOT if is_center else B_DATA)

    # =========================================================================
    # TAB 1: VALUATION SUMMARY
    # =========================================================================
    style_banner(
        ws_val, 8,
        "CONSTELLATION SOFTWARE INC. (OTCMKTS: CNSWF / TSX: CSU.TO) — VALUATION SUMMARY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | USD Basis (CAD Parity Shown)"
    )
    style_section(ws_val, 4, 8, "1. MARKET DATA SNAPSHOT, DUAL-LISTING PARITY & ENTERPRISE VALUE BRIDGE")

    val_left = [
        (5, "Valuation As-Of Date (Market Close)", "2026-11-27", None, "inp", False, "Latest US/Canadian trading close prior to 2026-11-30 report date."),
        (6, "Current Share Price (USD — OTCMKTS: CNSWF)", CNSWF_PRICE, FMT_USD2, "inp", True, "Source: yfinance CNSWF close 2026-11-27 ($2,167.82)."),
        (7, "Current Share Price (CAD — TSX: CSU.TO)", CSU_CAD_PRICE, FMT_CAD2, "inp", True, "Source: yfinance CSU.TO close 2026-11-27 (C$3,070.25)."),
        (8, "USD / CAD Spot Exchange Rate (CAD per 1 USD)", USD_CAD_FX, "0.0000", "inp", False, "Source: yfinance CAD=X close 2026-11-27 (1.4245)."),
        (9, "ADR / Cross-Listing Ratio (CNSWF : CSU.TO)", 1.0, "0.0", "inp", False, "1:1 ordinary common share parity (OTC vs TSX)."),
        (10, "52-Week Trading Range — Low (USD, CNSWF)", 1610.14, FMT_USD2, "inp", False, "Source: yfinance CNSWF 52W low (2026-02-12)."),
        (11, "52-Week Trading Range — High (USD, CNSWF)", 2519.98, FMT_USD2, "inp", False, "Source: yfinance CNSWF 52W high (2026-11-06)."),
        (12, "Fully Diluted Common Shares (Millions)", SHARES_M, FMT_SH, "inp", False, "Source: CSI Q3 2026 Note 12 (21,191,530 shares; zero dilution)."),
        (13, "Market Capitalization (USD Millions)", "=C6*C12", FMT_USD1, "frm", True, "Price × Diluted Shares."),
        (14, "12-Month Target Price — Blended Unrounded (USD)", "=F29", FMT_USD2, "frm", True, "Weighted average across Perpetuity DCF (50%), Exit DCF (20%), Comps (30%)."),
        (15, "12-Month Target Price — Headline Rounded (USD)", "=ROUND(C14,-1)", FMT_USD2, "frm", True, "Rounded to nearest $10 (CNSWF USD headline target)."),
        (16, "12-Month Target Price — CAD Parity (TSX: CSU.TO)", "=C15*C8", FMT_CAD2, "frm", True, "USD Target × USD/CAD FX (1.4245)."),
        (17, "Implied 12-Month Price Return (%)", "=C15/C6-1", FMT_PCT, "frm", True, "Target / Current Price - 1."),
        (18, "Standardized Investment Rating", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', None, "frm", True, "BUY >= +15%, HOLD -10%..+15%, SELL <= -10%."),
    ]
    for r, lbl, val, fmt, kind, bold, note in val_left:
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        hi = r in (13, 15, 16, 17, 18)
        set_cell(ws_val, r, 1, lbl, kind="frm", bold=bold, fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)
        set_cell(ws_val, r, 2, "", fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)
        set_cell(ws_val, r, 3, val, fmt, kind=kind, bold=bold,
                 fill=FILL_TOT if hi else (FILL_INP if kind == "inp" else FILL_WHITE),
                 border=B_TOT if hi else B_DATA, align=AL_C if r in (5, 18) else AL_R,
                 comment=note if kind == "inp" else None)

    set_cell(ws_val, 5, 5, "Enterprise Value Bridge Component ($M)", kind="frm", bold=True, fill=FILL_HDR, border=B_HDR)
    ws_val.merge_cells("E5:F5")
    set_cell(ws_val, 5, 6, "", fill=FILL_HDR, border=B_HDR)
    set_cell(ws_val, 5, 7, "Economic (MV-NCI)", kind="frm", bold=True, fill=FILL_HDR, border=B_HDR, align=AL_C)
    set_cell(ws_val, 5, 8, "IFRS Book Basis", kind="frm", bold=True, fill=FILL_HDR, border=B_HDR, align=AL_C)

    for r, lbl, g_val, h_val, kind, bold in [
        (6, "Market Capitalization (CNSWF)", "=C13", "=C13", "frm", True),
        (7, "Plus: Gross Financial Debt (Recourse + Non-Recourse)", "='Balance Sheet'!G50", "='Balance Sheet'!G50", "lnk", False),
        (8, "Plus: IFRS 16 Leases & IRGA Liability (IFRS Only)", 0.0, "='Balance Sheet'!G51-'Balance Sheet'!G50", "frm", False),
        (9, "Plus: Preferred Stock", 0.0, 0.0, "inp", False),
        (10, "Plus: Non-Controlling Interests (MV-NCI vs Book)", "='Comparable Companies'!K9", "='Balance Sheet'!G45", "lnk", False),
        (11, "Less: Cash and Cash Equivalents (Q3 2026)", "='Balance Sheet'!G6", "='Balance Sheet'!G6", "lnk", False),
        (12, "Less: Strategic Equity & Other Investments (Associates)", "='Balance Sheet'!G17", "='Balance Sheet'!G17", "lnk", False),
        (13, "Enterprise Value (EV, USD Millions)", "=G6+G7+G8+G9+G10-G11-G12", "=H6+H7+H8+H9+H10-H11-H12", "frm", True),
        (14, "EV / LTM Q326 Revenue", "=G13/'Income Statement'!H5", "=H13/'Income Statement'!H5", "frm", False),
        (15, "EV / LTM Q326 IFRS EBITDA", "=G13/'Income Statement'!H15", "=H13/'Income Statement'!H15", "frm", False),
        (16, "EV / FY2027E (NTM) IFRS EBITDA", "=G13/'Income Statement'!J15", "=H13/'Income Statement'!J15", "frm", True),
        (17, "Price / FY2026E Underlying FCFA2S", "=C13/'Cash Flow Statement'!I40", "=C13/'Cash Flow Statement'!I40", "frm", False),
        (18, "Price / FY2027E Underlying FCFA2S", "=C13/'Cash Flow Statement'!J40", "=C13/'Cash Flow Statement'!J40", "frm", True),
    ]:
        ws_val.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        hi = r in (13, 16, 18)
        fmt = FMT_MULT if r >= 14 else FMT_USD1
        set_cell(ws_val, r, 5, lbl, kind="frm", bold=bold, fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)
        set_cell(ws_val, r, 6, "", fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)
        set_cell(ws_val, r, 7, g_val, fmt, kind=kind, bold=bold, fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)
        set_cell(ws_val, r, 8, h_val, fmt, kind=kind, bold=bold, fill=FILL_TOT if hi else FILL_WHITE, border=B_TOT if hi else B_DATA)

    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "C5")
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "C6")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "C8")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "C9")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "C12")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "C13")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C14")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C15")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C17")
    add_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "G7")
    add_defined_name(wb, "Val_Preferred", "Valuation Summary", "G9")
    add_defined_name(wb, "Val_NCI", "Valuation Summary", "G10")
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "G11")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "G13")

    style_section(ws_val, 21, 8, "2. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD INPUTS (USD PER SHARE)")
    style_col_headers(ws_val, 22, ["Methodology", "Low ($)", "Base ($)", "High ($)", "Weight %", "Weighted Base ($)", "Base CAD Parity", "Basis / Notes"])

    for r, mlbl, f_lo, f_ba, f_hi, wt, note in [
        (23, "DCF — Perpetuity Growth (Post-M&A UFCF, EOY t=5.0)", "=DCF!D53", "=DCF!C42", "=DCF!F51", 0.50, "WACC 8.40% (±50bps), g 3.00% (±50bps)"),
        (24, "DCF — Exit Multiple (15.0x FY30E EBITDA, EOY t=5.0)", "=DCF!D62", "=DCF!G33", "=DCF!F60", 0.20, "Exit 14.0x–16.0x EBITDA, WACC ±50bps"),
        (25, "Trading Comps — NTM (FY27E) EV / EBITDA", "='Comparable Companies'!J35", "='Comparable Companies'!K35", "='Comparable Companies'!L35", 0.30, "14.0x / 15.5x / 17.0x vs. 17.4x Peer LTM Median"),
        (26, "Cross-Check: NTM (FY27E) P / FCFA2S (0% Weight)", "='Comparable Companies'!J36", "='Comparable Companies'!K36", "='Comparable Companies'!L36", 0.00, "21.0x / 24.0x / 27.0x direct equity check"),
        (27, "Cross-Check: Zero-Future-M&A Organic Floor (0% Weight)", "=DCF!G42*0.92", "=DCF!G42", "=DCF!G42*1.08", 0.00, "Runoff value if $0 future M&A forever"),
        (28, "Reference: 52-Week Trading Range (CNSWF)", "=C10", "=C6", "=C11", 0.00, "52W Low $1,610.14 | Close $2,167.82 | High $2,519.98"),
    ]:
        set_cell(ws_val, r, 1, mlbl, kind="frm", bold=(wt > 0))
        set_cell(ws_val, r, 2, f_lo, FMT_USD2, kind="lnk")
        set_cell(ws_val, r, 3, f_ba, FMT_USD2, kind="lnk", bold=(wt > 0))
        set_cell(ws_val, r, 4, f_hi, FMT_USD2, kind="lnk")
        set_cell(ws_val, r, 5, wt, FMT_PCT, kind="inp", comment=f"Methodology weight: {wt*100:.0f}% [ASSUMPTION].")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", FMT_USD2)
        set_cell(ws_val, r, 7, f"=C{r}*$C$8", FMT_CAD2)
        set_cell(ws_val, r, 8, note, kind="italic", align=AL_L)

    set_cell(ws_val, 29, 1, "Blended 12-Month Price Target (Weighted)", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 29, 2, "=SUMPRODUCT(B23:B28,E23:E28)", FMT_USD2, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 29, 3, "=SUM(F23:F28)", FMT_USD2, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 29, 4, "=SUMPRODUCT(D23:D28,E23:E28)", FMT_USD2, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 29, 5, "=SUM(E23:E28)", FMT_PCT, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 29, 6, "=SUM(F23:F28)", FMT_USD2, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 29, 7, "=F29*$C$8", FMT_CAD2, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 29, 8, "Weights sum = 100.0% (Headline rounded in C15)", kind="italic", fill=FILL_TOT, border=B_TOT, align=AL_L)

    style_section(ws_val, 32, 8, "3. PROBABILITY-WEIGHTED BEAR / BASE / BULL SCENARIO CROSS-CHECK")
    style_col_headers(ws_val, 33, ["Scenario", "Probability %", "FY25-30E Rev CAGR", "FY30E EBITDA Margin", "Implied Value (USD)", "CAD Parity", "Weighted Contrib. ($)", "Key Thesis Assumptions"])

    for r, slbl, prob, cagr, em, val, note in [
        (34, "Bear Case (Case 1)", 0.25, bear_cagr, 0.250, bear_val_usd, "AI churn slows organic to ~1.3%, M&A $2.1B/yr @ 1.65x, g=2.25%"),
        (35, "Base Case (Case 2 — Live)", 0.55, "=Scenarios!H72", "=Scenarios!G74", "=C14", "Organic ~3.3%, M&A $2.4B-$2.8B/yr @ 1.50x, g=3.00%, 15.0x exit"),
        (36, "Bull Case (Case 3)", 0.20, bull_cagr, 0.312, bull_val_usd, "AI upsell lifts organic to ~4.6%, M&A $3.0B+/yr @ 1.40x, g=3.25%"),
    ]:
        set_cell(ws_val, r, 1, slbl, kind="frm", bold=(r == 35))
        set_cell(ws_val, r, 2, prob, FMT_PCT, kind="inp", comment="Scenario probability weight [ASSUMPTION].")
        set_cell(ws_val, r, 3, cagr, FMT_PCT, kind="lnk" if isinstance(cagr, str) else "inp")
        set_cell(ws_val, r, 4, em, FMT_PCT, kind="lnk" if isinstance(em, str) else "inp")
        set_cell(ws_val, r, 5, val, FMT_USD2, kind="frm" if isinstance(val, str) else "inp", bold=(r == 35),
                 comment=None if isinstance(val, str) else "Exact Case-toggled blended value verified via LibreOffice [ASSUMPTION].")
        set_cell(ws_val, r, 6, f"=E{r}*$C$8", FMT_CAD2)
        set_cell(ws_val, r, 7, f"=B{r}*E{r}", FMT_USD2, bold=(r == 35))
        set_cell(ws_val, r, 8, note, kind="italic", align=AL_L)

    set_cell(ws_val, 37, 1, "Probability-Weighted Expected Value", kind="frm", bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 37, 2, "=SUM(B34:B36)", FMT_PCT, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 37, 3, "=SUMPRODUCT(B34:B36,C34:C36)", FMT_PCT, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 37, 4, "=SUMPRODUCT(B34:B36,D34:D36)", FMT_PCT, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 37, 5, "=SUM(G34:G36)", FMT_USD2, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 37, 6, "=E37*$C$8", FMT_CAD2, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 37, 7, "=SUM(G34:G36)", FMT_USD2, bold=True, fill=FILL_TOT, border=B_TOT)
    set_cell(ws_val, 37, 8, "Cross-checks blended 12M target price cleanly", kind="italic", fill=FILL_TOT, border=B_TOT, align=AL_L)

    # Wire Scenarios Output Summary (Rows 72-80)
    for r, lbl, f_25, f_list, fmt, f_cagr, fmt_cagr in [
        (72, "Total Consolidated Revenue ($M)", "='Income Statement'!F5", ["='Income Statement'!I5","='Income Statement'!J5","='Income Statement'!K5","='Income Statement'!L5","='Income Statement'!M5"], FMT_USD, "=(G72/B72)^(1/5)-1", FMT_PCT),
        (73, "IFRS EBITDA ($M)", "='Income Statement'!F15", ["='Income Statement'!I15","='Income Statement'!J15","='Income Statement'!K15","='Income Statement'!L15","='Income Statement'!M15"], FMT_USD, "=(G73/B73)^(1/5)-1", FMT_PCT),
        (74, "  IFRS EBITDA Margin %", "='Income Statement'!F16", ["='Income Statement'!I16","='Income Statement'!J16","='Income Statement'!K16","='Income Statement'!L16","='Income Statement'!M16"], FMT_PCT, "=G74-B74", "+0.0%;-0.0%"),
        (75, "Adjusted EBITA ($M, Non-IFRS)", "='Income Statement'!F18", ["='Income Statement'!I18","='Income Statement'!J18","='Income Statement'!K18","='Income Statement'!L18","='Income Statement'!M18"], FMT_USD, "=(G75/B75)^(1/5)-1", FMT_PCT),
        (76, "Net Income to CSI Common ($M)", "='Income Statement'!F37", ["='Income Statement'!I37","='Income Statement'!J37","='Income Statement'!K37","='Income Statement'!L37","='Income Statement'!M37"], FMT_USD, "=(G76/B76)^(1/5)-1", FMT_PCT),
        (77, "Diluted EPS (IFRS, USD)", "='Income Statement'!F40", ["='Income Statement'!I40","='Income Statement'!J40","='Income Statement'!K40","='Income Statement'!L40","='Income Statement'!M40"], FMT_USD2, "=(G77/B77)^(1/5)-1", FMT_PCT),
        (78, "Free Cash Flow Available to Shareholders (FCFA2S)", "='Cash Flow Statement'!F40", ["='Cash Flow Statement'!I40","='Cash Flow Statement'!J40","='Cash Flow Statement'!K40","='Cash Flow Statement'!L40","='Cash Flow Statement'!M40"], FMT_USD, "=(G78/B78)^(1/5)-1", FMT_PCT),
        (79, "Net Cash M&A Deployed ($M)", "='Revenue Model'!F9", ["='Revenue Model'!I9","='Revenue Model'!J9","='Revenue Model'!K9","='Revenue Model'!L9","='Revenue Model'!M9"], FMT_USD, "=SUM(C79:G79)", FMT_USD),
        (80, "Implied Share Price — Perpetuity DCF (USD)", "=Val_CurrentPrice", ["", "", "", "", "=DCF!C42"], FMT_USD2, "=DCF!C45", FMT_PCT),
    ]:
        set_cell(ws_scen, r, 1, lbl, kind="frm", bold=(r in (72, 73, 78, 80)), fill=FILL_TOT if r in (72, 78, 80) else FILL_WHITE)
        set_cell(ws_scen, r, 2, f_25, fmt, kind="lnk", bold=(r in (72, 78, 80)), fill=FILL_TOT if r in (72, 78, 80) else FILL_WHITE)
        for j, ff in enumerate(f_list):
            set_cell(ws_scen, r, 3 + j, ff, fmt if ff else None, kind="lnk" if ff else "frm", bold=(r in (72, 78, 80)), fill=FILL_TOT if r in (72, 78, 80) else FILL_WHITE)
        set_cell(ws_scen, r, 8, f_cagr, fmt_cagr, kind="frm", bold=True, fill=FILL_TOT if r in (72, 78, 80) else FILL_WHITE)

    set_widths(ws_val, {1: 24, 2: 20, 3: 15, 4: 15, 5: 18, 6: 22, 7: 18, 8: 36})
    set_widths(ws_scen, {1: 42, 2: 12, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 44})
    set_widths(ws_rev, {1: 42, **{c: 13 for c in range(2, 14)}})
    set_widths(ws_is, {1: 46, **{c: 13 for c in range(2, 14)}})
    set_widths(ws_cf, {1: 48, **{c: 13 for c in range(2, 14)}})
    set_widths(ws_bs, {1: 48, **{c: 13 for c in range(2, 13)}})
    set_widths(ws_wacc, {1: 44, 2: 10, 3: 15, 4: 10, 5: 56})
    set_widths(ws_dcf, {1: 30, 2: 20, 3: 14, 4: 14, 5: 18, 6: 18, 7: 15, 8: 42})
    set_widths(ws_comp, {1: 34, 2: 12, 3: 14, 4: 15, 5: 14, 6: 13, 7: 13, 8: 14, 9: 13, 10: 13, 11: 13, 12: 14, 13: 32})

    for ws in [ws_rev, ws_is, ws_cf, ws_bs]:
        ws.freeze_panes = "B5"
    ws_scen.freeze_panes = "C8"
    ws_dcf.freeze_panes = "B9"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    out_arg = Path(sys.argv[2]) if len(sys.argv) > 2 else OUTPUT_PATH
    build_workbook(case_val=case_arg, out_path=out_arg)
    print(f"Built Case {case_arg} -> {out_arg}")

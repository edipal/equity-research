#!/usr/bin/env python3
"""
Institutional 9-Tab Integrated Financial Model & Valuation Workbook Builder
Company: McCormick & Company, Incorporated (NYSE: MKC / MKC-V | Workspace Ticker: MKCv | CIK: 0000063754)
Report Date: 2026-11-30 | Market Close: 2026-11-27
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Tabs (9 Canonical Tabs):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF  (includes two live-formula 5x5 SUMPRODUCT sensitivity grids; zero What-If Data Tables)
  8. Comparable Companies  (10 Global Packaged Food & Specialty Flavors peers, USD as of 2026-11-27)
  9. Valuation Summary  (50% DCF Perpetuity / 25% DCF Exit Multiple / 25% Comps + Scenario Cross-Check + Football Field)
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
DATA_DIR = REPO_ROOT / "research/companies/MKCv/data"
OUT_XLSX = REPO_ROOT / "research/companies/MKCv/models/MKCv_Financial_Model_2026-11-30.xlsx"
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Styling Palette (Aligned with .agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
HIGHLIGHT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SECTION = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL_ITAL = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=8.5, italic=True, color="595959")

THIN_GREY = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BLK = Side(style="double", color="000000")
THIN_BLK = Side(style="thin", color="000000")

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
BORDER_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
BORDER_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_CURR_INT = "$#,##0;($#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_DEC2 = "0.00"
FMT_DEC4 = "0.0000"

AL_LEFT = Alignment(horizontal="left", vertical="center")
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

AUTHOR = "EquityResearchModel"


def set_banner(ws, row: int, max_col: int, text: str, title: bool = False) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_TITLE if title else FONT_SECTION
    c.fill = NAVY_FILL
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 24 if title else 20
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=h)
        c.font = FONT_COLHDR
        c.fill = SUBHDR_FILL
        c.alignment = AL_LEFT if idx == 0 else AL_CENTER
        c.border = BORDER_HDR


def put_val(
    ws,
    row: int,
    col: int,
    val,
    *,
    kind: str = "formula",  # input | formula | link
    fmt: str = FMT_NUM,
    bold: bool = False,
    italic: bool = False,
    fill=None,
    border=None,
    align=AL_RIGHT,
    comment: str | None = None,
):
    c = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill if fill is not None else INPUT_FILL
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill is not None:
            c.fill = fill
    else:
        if italic:
            c.font = FONT_FORMULA_ITAL
        else:
            c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            c.fill = fill
    c.number_format = fmt
    c.alignment = align
    if border is not None:
        c.border = border
    if comment:
        c.comment = Comment(comment, AUTHOR)
    return c


def put_label(ws, row: int, text: str, *, bold: bool = False, italic: bool = False, fill=None, border=None, indent: int = 0):
    c = ws.cell(row=row, column=1, value=("  " * indent) + text)
    c.font = FONT_LABEL_ITAL if italic else (FONT_LABEL_BOLD if bold else FONT_LABEL)
    c.alignment = AL_LEFT
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    return c


def add_defined_name(wb: Workbook, name: str, sheet_title: str, cell_ref: str) -> None:
    quoted = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook(case_default: int = 2) -> Workbook:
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
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Shared 10-column timeline on core 3-statement & revenue tabs:
    # Col B=FY2023A, C=FY2024A, D=FY2025A, E=LTM Q3 FY26A (BS: Q3 FY26A),
    # Col F=FY2026E (9M Actual + Q4E, year ended 2026-11-30),
    # Col G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E (5Y DCF window: G..K!)
    PERIODS = [
        "FY2023A", "FY2024A", "FY2025A", "LTM Q3 FY26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    BS_PERIODS = [
        "FY2023A", "FY2024A", "FY2025A", "Q3 FY26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    # Columns: B=2, C=3, D=4, E=5, F=6, G=7, H=8, I=9, J=10, K=11
    C_23, C_24, C_25, C_LTM, C_26, C_27, C_28, C_29, C_30, C_31 = 2, 3, 4, 5, 6, 7, 8, 9, 10, 11
    FCST_COLS = [C_26, C_27, C_28, C_29, C_30, C_31]

    # =========================================================================
    # TAB 5: SCENARIOS (Build control & driver blocks first so all refs are locked)
    # =========================================================================
    set_banner(ws_sc, 1, 9, "McCORMICK & COMPANY, INCORPORATED (NYSE: MKC / MKC-V | MKCv) — SCENARIO MANAGER & DRIVERS", title=True)
    ws_sc.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standalone incl. Consolidated 75%-Owned McCormick de Mexico | USD Millions").font = FONT_NOTE

    # Single Workbook-Wide Case Selector at Scenarios!B4
    put_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX)
    put_val(ws_sc, 4, 2, case_default, kind="input", fmt="0", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX, align=AL_CENTER,
            comment="Single workbook Case toggle: 1=Bear, 2=Base, 3=Bull. Drives all 3 statements & DCF [ASSUMPTION].")
    put_val(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", fmt="@", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX, align=AL_CENTER)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add(ws_sc["B4"])
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Scenario Operating Driver Table (Rows 6..23)
    # Columns: A=Driver, B=FY2026E, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E
    set_banner(ws_sc, 6, 9, "SECTION A — OPERATING ASSUMPTION DRIVERS BY SCENARIO (BEAR / BASE / BULL) [ASSUMPTION]")
    style_col_headers(ws_sc, 7, ["Driver / Parameter", "Case", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Source"])

    # Structured driver rows (3 rows per driver: Bear, Base, Bull) + Active Case block!
    # Driver list:
    # 1. Consumer Organic/Reported Sales Growth % (FY26E includes 11 mos Mexico consolidation; FY27E includes 1 extra mo)
    # 2. Flavor Solutions Sales Growth % (FY26E includes Mexico consolidation)
    # 3. Gross Margin % (GAAP, FY26E includes $15M inventory step-up & $27.6M IEEPA refund)
    # 4. SG&A % of Net Sales (inclusive of R&D, Brand Marketing & SBC)
    # 5. Special Charges ($M) (FY26E reflects $226.6M 9M actual Unilever/impairment + $33.4M Q4E; normalizes standalone FY27E+)
    # 6. CapEx % of Net Sales
    # 7. Effective Tax Rate % (24.0% FY26E guidance; 23.5% normalized)
    # 8. Terminal Perpetuity Growth (g) & Exit EV/EBITDA Multiple (placed in a dedicated block below)

    driver_specs = [
        ("Consumer Segment Net Sales Growth %", FMT_PCT,
         [0.195, 0.015, 0.015, 0.015, 0.015, 0.015],  # Bear: private-label drag & China weakness
         [0.211, 0.030, 0.032, 0.033, 0.033, 0.032],  # Base: Mexico consolidation FY26 + 3.0%-3.3% steady growth
         [0.225, 0.048, 0.048, 0.046, 0.045, 0.042],  # Bull: volume inflection + LATAM/APAC acceleration
         "FY26E anchored to 9M actual +24.1% (incl. Jan 2 Mexico consolidation) & FY26 13-17% total guidance [ASSUMPTION]"),
        ("Flavor Solutions Net Sales Growth %", FMT_PCT,
         [0.065, 0.015, 0.018, 0.018, 0.018, 0.018],
         [0.080, 0.035, 0.038, 0.040, 0.040, 0.038],
         [0.095, 0.055, 0.055, 0.052, 0.050, 0.048],
         "FY26E anchored to 9M actual +7.6% + Q4E; FY27E-31E clean-label/FONA flavor mix growth [ASSUMPTION]"),
        ("GAAP Gross Margin %", FMT_PCT,
         [0.386, 0.385, 0.385, 0.386, 0.387, 0.388],
         [0.391, 0.395, 0.398, 0.401, 0.404, 0.406],
         [0.396, 0.404, 0.410, 0.415, 0.419, 0.422],
         "FY26E 9M actual 39.1% (incl. Mexico accretion + CCI savings - $15M inv step-up); steady CCI expansion [ASSUMPTION]"),
        ("SG&A Expense (% of Net Sales, incl. SBC & R&D)", FMT_PCT,
         [0.230, 0.230, 0.230, 0.229, 0.229, 0.228],
         [0.226, 0.224, 0.222, 0.220, 0.219, 0.218],
         [0.222, 0.218, 0.214, 0.211, 0.209, 0.207],
         "FY26E 9M actual 22.9% incl. Mexico/tech/marketing; gradual fixed-cost leverage FY27E-31E [ASSUMPTION]"),
        ("Special Charges ($M)", FMT_CURR,
         [280.0, 45.0, 35.0, 30.0, 25.0, 25.0],
         [260.0, 20.0, 15.0, 15.0, 15.0, 15.0],
         [250.0, 10.0, 10.0, 10.0, 10.0, 10.0],
         "FY26E anchored to $226.6M 9M actual ($152M Unilever fees + $43.1M impairment) + Q4E; normalizes standalone [ASSUMPTION]"),
        ("Capital Expenditures (% of Net Sales)", FMT_PCT,
         [0.036, 0.036, 0.036, 0.035, 0.035, 0.035],
         [0.034, 0.034, 0.033, 0.033, 0.032, 0.032],
         [0.032, 0.032, 0.031, 0.031, 0.030, 0.030],
         "FY25A 3.2% ($221.8M); FY26E-31E 3.2%-3.4% covering supply chain, ERP & Mexico capacity [ASSUMPTION]"),
        ("Effective Income Tax Rate %", FMT_PCT,
         [0.255, 0.245, 0.245, 0.245, 0.245, 0.245],
         [0.240, 0.235, 0.235, 0.235, 0.235, 0.235],
         [0.235, 0.225, 0.225, 0.225, 0.225, 0.225],
         "FY26E guidance 24.0% adjusted ETR (Q3 FY26 10-Q MD&A); normalized 23.5% standalone [ASSUMPTION]"),
    ]

    # Place Bear / Base / Bull blocks cleanly with row tracking
    drv_rows = {}  # name -> (bear_r, base_r, bull_r, active_r)
    r = 8
    for name, fmt, bear_v, base_v, bull_v, note in driver_specs:
        r_bear, r_base, r_bull = r, r + 1, r + 2
        for case_lbl, row_i, vals in [("Bear (1)", r_bear, bear_v), ("Base (2)", r_base, base_v), ("Bull (3)", r_bull, bull_v)]:
            put_label(ws_sc, row_i, name if case_lbl == "Bear (1)" else "", bold=(case_lbl == "Base (2)"))
            ws_sc.cell(row=row_i, column=2, value=case_lbl).font = FONT_LABEL_BOLD if case_lbl == "Base (2)" else FONT_LABEL
            ws_sc.cell(row=row_i, column=2).alignment = AL_CENTER
            for idx, v in enumerate(vals):
                put_val(ws_sc, row_i, 3 + idx, v, kind="input", fmt=fmt,
                        bold=(case_lbl == "Base (2)"), border=BORDER_DATA,
                        comment=f"{case_lbl} driver for {name}. {note}")
            if case_lbl == "Bear (1)":
                ws_sc.cell(row=row_i, column=9, value=note).font = FONT_NOTE
        drv_rows[name] = (r_bear, r_base, r_bull)
        r += 3

    # Active Case Consolidated Drivers Block (live CHOOSE from Scenarios!$B$4!)
    r_act_banner = r + 1  # Row 30
    set_banner(ws_sc, r_act_banner, 9, "SECTION B — ACTIVE CASE DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR $B$4)")
    style_col_headers(ws_sc, r_act_banner + 1, ["Active Operating Driver", "Active Case", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Formula Linkage"])
    active_drv_row = {}
    rr = r_act_banner + 2
    for name, fmt, _, _, _, _ in driver_specs:
        rb, rbase, rbull = drv_rows[name]
        put_label(ws_sc, rr, name, bold=True, fill=HIGHLIGHT_FILL if "Growth" in name or "Gross" in name else WHITE_FILL, border=BORDER_DATA)
        put_val(ws_sc, rr, 2, "=$C$4", kind="formula", fmt="@", align=AL_CENTER, border=BORDER_DATA)
        for idx in range(6):
            col_l = get_column_letter(3 + idx)
            put_val(ws_sc, rr, 3 + idx, f"=CHOOSE(INT($B$4),{col_l}{rb},{col_l}{rbase},{col_l}{rbull})",
                    kind="formula", fmt=fmt, bold=True, border=BORDER_DATA)
        ws_sc.cell(row=rr, column=9, value="Live CHOOSE(INT(Case), Bear, Base, Bull)").font = FONT_NOTE
        active_drv_row[name] = rr
        rr += 1

    # Section C: Terminal Valuation Parameters by Scenario (fed live into DCF!)
    r_term_hdr = rr + 1
    set_banner(ws_sc, r_term_hdr, 9, "SECTION C — TERMINAL VALUATION PARAMETERS BY SCENARIO (DRIVES DCF TAB LIVE)")
    style_col_headers(ws_sc, r_term_hdr + 1, ["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes / Benchmarks", "", "", ""])
    ws_sc.merge_cells(start_row=r_term_hdr + 1, start_column=6, end_row=r_term_hdr + 1, end_column=9)

    r_tg = r_term_hdr + 2
    put_label(ws_sc, r_tg, "Perpetuity Terminal Growth Rate (g)", bold=True, border=BORDER_DATA)
    put_val(ws_sc, r_tg, 2, 0.0200, kind="input", fmt=FMT_PCT2, border=BORDER_DATA, comment="Bear terminal growth 2.00% <= nominal GDP [ASSUMPTION]")
    put_val(ws_sc, r_tg, 3, 0.0250, kind="input", fmt=FMT_PCT2, bold=True, border=BORDER_DATA, comment="Base terminal growth 2.50% (long-term global nominal spice/flavor growth <= 10Y UST) [ASSUMPTION]")
    put_val(ws_sc, r_tg, 4, 0.0300, kind="input", fmt=FMT_PCT2, border=BORDER_DATA, comment="Bull terminal growth 3.00% <= 3.5% ceiling [ASSUMPTION]")
    put_val(ws_sc, r_tg, 5, f"=CHOOSE(INT($B$4),B{r_tg},C{r_tg},D{r_tg})", kind="formula", fmt=FMT_PCT2, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_DATA)
    ws_sc.merge_cells(start_row=r_tg, start_column=6, end_row=r_tg, end_column=9)
    ws_sc.cell(row=r_tg, column=6, value="Strictly < WACC and <= 3.5% long-term nominal GDP / 10Y UST ceiling [ASSUMPTION]").font = FONT_NOTE

    r_em = r_term_hdr + 3
    put_label(ws_sc, r_em, "Terminal Exit EV / EBITDA Multiple", bold=True, border=BORDER_DATA)
    put_val(ws_sc, r_em, 2, 11.0, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="Bear exit multiple 11.0x (below 10-peer median 11.6x, closer to mature food peers) [ASSUMPTION]")
    put_val(ws_sc, r_em, 3, 13.0, kind="input", fmt=FMT_MULT, bold=True, border=BORDER_DATA, comment="Base exit multiple 13.0x (blended between Packaged Food 9.5x and Specialty Flavors 20.9x; modest discount to 14.1x 60/40 mix) [ASSUMPTION]")
    put_val(ws_sc, r_em, 4, 15.0, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment="Bull exit multiple 15.0x (partial re-rating toward MDLZ/IFF/Flavor mix) [ASSUMPTION]")
    put_val(ws_sc, r_em, 5, f"=CHOOSE(INT($B$4),B{r_em},C{r_em},D{r_em})", kind="formula", fmt=FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_DATA)
    ws_sc.merge_cells(start_row=r_em, start_column=6, end_row=r_em, end_column=9)
    ws_sc.cell(row=r_em, column=6, value="Cross-checked vs. 10-peer Packaged Food (9.5x) & Specialty Flavors (20.9x) medians [ASSUMPTION]").font = FONT_NOTE

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"$B${r_tg}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"$C${r_tg}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"$D${r_tg}")

    # Map active scenario row lookup helper for FY26E..FY31E (on Scenarios, FY26E=Col C..FY31E=Col H)
    def sc_col_letter(stmt_col_idx: int) -> str:
        # stmt_col_idx: F=6 -> Scenarios C=3; K=11 -> Scenarios H=8
        return get_column_letter(stmt_col_idx - 3)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    set_banner(ws_rev, 1, 11, "McCORMICK & COMPANY, INCORPORATED (MKCv) — REVENUE MODEL BY SEGMENT, PRODUCT & GEOGRAPHY", title=True)
    ws_rev.cell(row=2, column=1, value="USD Millions | Historicals: FY2023A-FY2025A (FY2025 10-K Note 15), LTM Q3 FY26A (Q3 FY26 10-Q Note 12) | Forecast: FY2026E-FY2031E [ASSUMPTION]").font = FONT_NOTE
    style_col_headers(ws_rev, 4, ["Revenue Line Item ($M)"] + PERIODS)

    # Section A: Segment Summary (Driven live by Scenarios active growth rates!)
    set_banner(ws_rev, 5, 11, "A. CONSOLIDATED NET SALES BY OPERATING SEGMENT (ASC 280)")
    # Historicals:
    # Consumer: FY23=3807.3, FY24=3848.5, FY25=3950.3, LTM Q3 FY26 = 3950.3 + 3503.1 - 2823.0 = 4630.4
    # Flavor Solutions: FY23=2854.9, FY24=2875.2, FY25=2890.0, LTM Q3 FY26 = 2890.0 + 2332.2 - 2166.9 = 3055.3
    # Total: FY23=6662.2, FY24=6723.7, FY25=6840.3, LTM Q3 FY26 = 7685.7
    R_CONS = 6
    R_CONS_G = 7
    R_FS = 8
    R_FS_G = 9
    R_TOT_REV = 10
    R_TOT_G = 11

    put_label(ws_rev, R_CONS, "Consumer Segment Net Sales", bold=True, border=BORDER_DATA)
    put_label(ws_rev, R_CONS_G, "YoY Growth %", italic=True, indent=1)
    put_label(ws_rev, R_FS, "Flavor Solutions Segment Net Sales", bold=True, border=BORDER_DATA)
    put_label(ws_rev, R_FS_G, "YoY Growth %", italic=True, indent=1)
    put_label(ws_rev, R_TOT_REV, "Total Consolidated Net Sales", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_label(ws_rev, R_TOT_G, "Consolidated YoY Growth %", italic=True, indent=1)

    hist_cons = {C_23: 3807.3, C_24: 3848.5, C_25: 3950.3, C_LTM: 4630.4}
    hist_fs = {C_23: 2854.9, C_24: 2875.2, C_25: 2890.0, C_LTM: 3055.3}

    for col in [C_23, C_24, C_25, C_LTM]:
        src = "FY2025 10-K Note 15 (filed 2026-01-22)" if col != C_LTM else "LTM Q3 FY26 = FY25A + 9M FY26A - 9M FY25A (Q3 FY26 10-Q Note 12)"
        put_val(ws_rev, R_CONS, col, hist_cons[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_rev, R_FS, col, hist_fs[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        cl = get_column_letter(col)
        put_val(ws_rev, R_TOT_REV, col, f"={cl}{R_CONS}+{cl}{R_FS}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        if col in (C_24, C_25, C_LTM):
            pl = get_column_letter(col - 1)
            put_val(ws_rev, R_CONS_G, col, f"={cl}{R_CONS}/{pl}{R_CONS}-1", kind="formula", fmt=FMT_PCT, italic=True)
            put_val(ws_rev, R_FS_G, col, f"={cl}{R_FS}/{pl}{R_FS}-1", kind="formula", fmt=FMT_PCT, italic=True)
            put_val(ws_rev, R_TOT_G, col, f"={cl}{R_TOT_REV}/{pl}{R_TOT_REV}-1", kind="formula", fmt=FMT_PCT, italic=True)
        else:
            for rg in (R_CONS_G, R_FS_G, R_TOT_G):
                ws_rev.cell(row=rg, column=col, value="—").alignment = AL_RIGHT

    r_sc_cons_g = active_drv_row["Consumer Segment Net Sales Growth %"]
    r_sc_fs_g = active_drv_row["Flavor Solutions Net Sales Growth %"]

    for col in FCST_COLS:
        cl = get_column_letter(col)
        # Base prior year: FY26E grows off FY25A (Col D)! FY27E grows off FY26E (Col F), etc.
        base_col = get_column_letter(C_25 if col == C_26 else col - 1)
        scl = sc_col_letter(col)
        put_val(ws_rev, R_CONS_G, col, f"=Scenarios!{scl}{r_sc_cons_g}", kind="link", fmt=FMT_PCT, italic=True)
        put_val(ws_rev, R_CONS, col, f"={base_col}{R_CONS}*(1+{cl}{R_CONS_G})", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_rev, R_FS_G, col, f"=Scenarios!{scl}{r_sc_fs_g}", kind="link", fmt=FMT_PCT, italic=True)
        put_val(ws_rev, R_FS, col, f"={base_col}{R_FS}*(1+{cl}{R_FS_G})", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_rev, R_TOT_REV, col, f"={cl}{R_CONS}+{cl}{R_FS}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_rev, R_TOT_G, col, f"={cl}{R_TOT_REV}/{base_col}{R_TOT_REV}-1", kind="formula", fmt=FMT_PCT, italic=True)

    # Segment Mix %
    put_label(ws_rev, 12, "Consumer % of Total", italic=True, indent=1)
    put_label(ws_rev, 13, "Flavor Solutions % of Total", italic=True, indent=1)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        put_val(ws_rev, 12, col, f"={cl}{R_CONS}/{cl}{R_TOT_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_rev, 13, col, f"={cl}{R_FS}/{cl}{R_TOT_REV}", kind="formula", fmt=FMT_PCT, italic=True)

    # Section B: Disaggregated Product Categories (8 Categories per FY2025 10-K Note 15)
    set_banner(ws_rev, 15, 11, "B. DISAGGREGATED REVENUE BY PRODUCT CATEGORY (10-K NOTE 15; MEXICO CONSOLIDATED IN CONDIMENTS & REGIONAL)")
    prod_specs = [
        # (label, seg_row, FY23A, FY24A, FY25A, LTM_share_of_seg, FY26_31_share_of_seg)
        # Consumer categories (FY25 sum = 3950.3):
        # Spices 1707.6 (43.2%), Recipe 439.1 (11.1%), Condiments 950.9 (24.1%), Regional 852.7 (21.6%)
        # With McCormick de Mexico (~$800M+ annualized, ~65% mayonnaise/condiments, ~20% spices, ~15% regional):
        ("Consumer: Spices & Seasoning", R_CONS, 1578.3, 1651.0, 1707.6, 0.398, 0.395),
        ("Consumer: Condiments & Sauces (incl. Mexico Mayo/Hot Sauce)", R_CONS, 921.0, 936.6, 950.9, 0.295, 0.305),
        ("Consumer: Regional Leaders", R_CONS, 877.5, 823.2, 852.7, 0.212, 0.207),
        ("Consumer: Recipe Mixes", R_CONS, 430.5, 437.7, 439.1, 0.095, 0.093),
        # Flavor Solutions categories (FY25 sum = 2890.0):
        # Flavors 1619.9 (56.1%), Branded Foodservice 614.1 (21.2%), Custom Condiments 329.3 (11.4%), Coatings/Bulk 326.7 (11.3%)
        ("Flavor Solutions: Flavors (Savory & Technical/FONA)", R_FS, 1585.7, 1618.6, 1619.9, 0.562, 0.570),
        ("Flavor Solutions: Branded Foodservice", R_FS, 598.4, 615.1, 614.1, 0.212, 0.210),
        ("Flavor Solutions: Custom Condiments", R_FS, 317.1, 336.8, 329.3, 0.116, 0.116),
        ("Flavor Solutions: Coatings, Bulk Spices & Herbs", R_FS, 353.7, 304.7, 326.7, 0.110, 0.104),
    ]
    r_p_start = 16
    for idx, (lbl, seg_row, v23, v24, v25, sh_ltm, sh_fcst) in enumerate(prod_specs):
        rr = r_p_start + idx
        put_label(ws_rev, rr, lbl, border=BORDER_DATA)
        put_val(ws_rev, rr, C_23, v23, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Source: FY2025 10-K Note 15")
        put_val(ws_rev, rr, C_24, v24, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Source: FY2025 10-K Note 15")
        put_val(ws_rev, rr, C_25, v25, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Source: FY2025 10-K Note 15")
        # For LTM & Forecast, compute via segment revenue * category share (note: 10-Q does not report 8-category split quarterly; tagged [ASSUMPTION])
        # Use residual on the 4th item of each segment so category sum equals segment identically!
        for col in [C_LTM] + FCST_COLS:
            cl = get_column_letter(col)
            sh = sh_ltm if col == C_LTM else sh_fcst
            if idx == 3:  # Consumer residual = Consumer - sum(first 3)
                put_val(ws_rev, rr, col, f"={cl}{R_CONS}-SUM({cl}{r_p_start}:{cl}{r_p_start+2})", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
            elif idx == 7:  # FS residual = FS - sum(first 3)
                put_val(ws_rev, rr, col, f"={cl}{R_FS}-SUM({cl}{r_p_start+4}:{cl}{r_p_start+6})", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
            else:
                put_val(ws_rev, rr, col, f"={cl}{seg_row}*{sh:.3f}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA,
                        comment="Estimated category share of segment post-Mexico consolidation [ASSUMPTION]")

    r_p_tot = r_p_start + 8  # Row 24
    r_p_chk = r_p_start + 9  # Row 25
    put_label(ws_rev, r_p_tot, "Total Revenue by Product Category", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, r_p_chk, "Reconciliation Check (Products - Segments)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        put_val(ws_rev, r_p_tot, col, f"=SUM({cl}{r_p_start}:{cl}{r_p_start+7})", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, r_p_chk, col, f"={cl}{r_p_tot}-{cl}{R_TOT_REV}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

    # Section C: Geographic Revenue Breakdown (Americas, EMEA, APAC — 10-K Note 15 & Q3 FY26 10-Q Note 12)
    # Exact historicals:
    # Americas: FY23=4756.9, FY24=4801.9, FY25=4867.8, LTM Q3 FY26 = 4867.8 + 4246.3 - 3522.8 = 5591.3
    # EMEA:     FY23=1212.8, FY24=1239.3, FY25=1268.5, LTM Q3 FY26 = 1268.5 + 997.1 - 923.9 = 1341.7
    # APAC:     FY23=692.5,  FY24=682.5,  FY25=704.0,  LTM Q3 FY26 = 704.0 + 591.9 - 543.2 = 752.7
    # Check sum LTM = 5591.3 + 1341.7 + 752.7 = 7685.7! EXACT!
    set_banner(ws_rev, 27, 11, "C. CONSOLIDATED NET SALES BY GEOGRAPHIC REGION (10-K NOTE 15 & Q3 FY26 10-Q NOTE 12)")
    R_GEO_AM, R_GEO_EM, R_GEO_AP, R_GEO_TOT, R_GEO_CHK = 28, 29, 30, 31, 32
    put_label(ws_rev, R_GEO_AM, "Americas (incl. U.S. & Consolidated Mexico)", bold=True, border=BORDER_DATA)
    put_label(ws_rev, R_GEO_EM, "EMEA (Europe, Middle East & Africa)", bold=True, border=BORDER_DATA)
    put_label(ws_rev, R_GEO_AP, "APAC (Asia-Pacific, incl. China)", bold=True, border=BORDER_DATA)
    put_label(ws_rev, R_GEO_TOT, "Total Revenue by Geography", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, R_GEO_CHK, "Reconciliation Check (Geography - Segments)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

    geo_hist = {
        R_GEO_AM: {C_23: 4756.9, C_24: 4801.9, C_25: 4867.8, C_LTM: 5591.3},
        R_GEO_EM: {C_23: 1212.8, C_24: 1239.3, C_25: 1268.5, C_LTM: 1341.7},
        R_GEO_AP: {C_23: 692.5, C_24: 682.5, C_25: 704.0, C_LTM: 752.7},
    }
    for gr, vals in geo_hist.items():
        for col, v in vals.items():
            src = "FY2025 10-K Note 15" if col != C_LTM else "LTM Q3 FY26 (FY25A + 9M FY26A - 9M FY25A, Q3 FY26 10-Q Note 12)"
            put_val(ws_rev, gr, col, v, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")

    # Geographic mix shares in forecast (EMEA ~17.2% -> 16.9%, APAC ~9.9% -> 10.6%, Americas = residual ~72.9% -> 72.5%)
    em_shares = {C_26: 0.172, C_27: 0.171, C_28: 0.170, C_29: 0.170, C_30: 0.169, C_31: 0.169}
    ap_shares = {C_26: 0.099, C_27: 0.101, C_28: 0.102, C_29: 0.104, C_30: 0.105, C_31: 0.106}
    for col in FCST_COLS:
        cl = get_column_letter(col)
        put_val(ws_rev, R_GEO_EM, col, f"={cl}{R_TOT_REV}*{em_shares[col]:.3f}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_rev, R_GEO_AP, col, f"={cl}{R_TOT_REV}*{ap_shares[col]:.3f}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_rev, R_GEO_AM, col, f"={cl}{R_TOT_REV}-{cl}{R_GEO_EM}-{cl}{R_GEO_AP}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)

    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        put_val(ws_rev, R_GEO_TOT, col, f"=SUM({cl}{R_GEO_AM}:{cl}{R_GEO_AP})", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, R_GEO_CHK, col, f"={cl}{R_GEO_TOT}-{cl}{R_TOT_REV}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP P&L + Non-GAAP Adjusted Reconciliation Memo)
    # =========================================================================
    set_banner(ws_is, 1, 11, "McCORMICK & COMPANY, INCORPORATED (MKCv) — CONSOLIDATED INCOME STATEMENT (GAAP & ADJUSTED MEMO)", title=True)
    ws_is.cell(row=2, column=1, value="USD Millions, except per-share data | Note: D&A and Stock-Based Compensation (SBC) are embedded within COGS and SG&A per US GAAP (zero double-counting); SBC strictly expensed in EBIT & DCF UFCF.").font = FONT_NOTE
    style_col_headers(ws_is, 4, ["Income Statement Line Item ($M)"] + PERIODS)

    # Row map (locked upfront)
    IS_REV = 5
    IS_REV_G = 6
    IS_COGS = 7
    IS_GP = 8
    IS_GM = 9
    IS_SGA = 10
    IS_SGA_PCT = 11
    IS_SPEC = 12
    IS_EBIT = 13
    IS_EBIT_M = 14
    IS_INT_EXP = 15
    IS_OTH_INC = 16
    IS_EBT = 17
    IS_TAX = 18
    IS_ETR = 19
    IS_NI_CONS = 20
    IS_UNCONS = 21
    IS_NI_TOT = 22
    IS_NCI = 23
    IS_NI_MKC = 24
    IS_NI_M = 25
    IS_SH_BAS = 26
    IS_SH_DIL = 27
    IS_EPS_BAS = 28
    IS_EPS_DIL = 29
    IS_DPS = 30
    # Memo section (GAAP vs Non-GAAP explicitly separated)
    IS_MEMO_HDR = 32
    IS_DA = 33
    IS_SBC = 34
    IS_EBITDA = 35
    IS_EBITDA_M = 36
    IS_ADJ_EBIT = 37
    IS_ADJ_EBIT_M = 38
    IS_ADJ_EBITDA = 39
    IS_ADJ_EBITDA_M = 40
    IS_ADJ_NI = 41
    IS_ADJ_EPS = 42

    labels_is = [
        (IS_REV, "Net Sales", True, False, None, BORDER_DATA),
        (IS_REV_G, "YoY Growth %", False, True, None, None),
        (IS_COGS, "Cost of Goods Sold (incl. D&A & Inventory Step-Up)", False, False, None, BORDER_DATA),
        (IS_GP, "Gross Profit", True, False, SUBHDR_FILL, BORDER_SUBTOTAL),
        (IS_GM, "Gross Margin %", False, True, None, None),
        (IS_SGA, "Selling, General & Administrative (incl. R&D, Brand Mktg & SBC)", False, False, None, BORDER_DATA),
        (IS_SGA_PCT, "SG&A % of Net Sales", False, True, None, None),
        (IS_SPEC, "Special Charges (Transaction, Integration, Restructuring & Impairments)", False, False, None, BORDER_DATA),
        (IS_EBIT, "Operating Income (GAAP EBIT — SBC Expensed)", True, False, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
        (IS_EBIT_M, "GAAP Operating Margin %", False, True, None, None),
        (IS_INT_EXP, "Interest Expense", False, False, None, BORDER_DATA),
        (IS_OTH_INC, "Other Income, Net (incl. Interest Income)", False, False, None, BORDER_DATA),
        (IS_EBT, "Income from Consolidated Operations Before Income Taxes (EBT)", True, False, None, BORDER_SUBTOTAL),
        (IS_TAX, "Income Tax Expense", False, False, None, BORDER_DATA),
        (IS_ETR, "Effective Income Tax Rate %", False, True, None, None),
        (IS_NI_CONS, "Net Income from Consolidated Operations", True, False, None, BORDER_DATA),
        (IS_UNCONS, "Income from Unconsolidated Operations (incl. FY26 Remeasurement Gain)", False, False, None, BORDER_DATA),
        (IS_NI_TOT, "Consolidated Net Income (incl. Non-Controlling Interests)", True, False, None, BORDER_SUBTOTAL),
        (IS_NCI, "Less: Net Income Attributable to Non-Controlling Interests (25% Mexico)", False, False, None, BORDER_DATA),
        (IS_NI_MKC, "Net Income Attributable to McCormick & Company (GAAP)", True, False, HIGHLIGHT_FILL, BORDER_TOTAL),
        (IS_NI_M, "GAAP Net Margin %", False, True, None, None),
        (IS_SH_BAS, "Weighted-Average Basic Shares (Millions)", False, False, None, BORDER_DATA),
        (IS_SH_DIL, "Weighted-Average Diluted Shares (Millions)", False, False, None, BORDER_DATA),
        (IS_EPS_BAS, "GAAP Diluted EPS — Basic ($)", False, False, None, BORDER_DATA),
        (IS_EPS_DIL, "GAAP Diluted EPS ($)", True, False, HIGHLIGHT_FILL, BORDER_TOTAL),
        (IS_DPS, "Cash Dividends Paid Per Share ($)", False, False, None, BORDER_DATA),
    ]
    for rr, lbl, bld, itl, fl, brd in labels_is:
        put_label(ws_is, rr, lbl, bold=bld, italic=itl, fill=fl, border=brd, indent=1 if itl else 0)
    # Fix Basic EPS label cleanly
    ws_is.cell(row=IS_EPS_BAS, column=1, value="GAAP Basic EPS ($)")

    set_banner(ws_is, IS_MEMO_HDR, 11, "MEMO: D&A, SBC & EXPLICIT GAAP-TO-NON-GAAP RECONCILIATION (SBC REMAINS EXPENSED IN ALL EBITDA/EBIT METRICS)")
    memo_labels = [
        (IS_DA, "Depreciation & Amortization (Embedded in COGS/SG&A)", False, False, None, BORDER_DATA),
        (IS_SBC, "Stock-Based Compensation (Embedded in SG&A — Real Expense)", False, False, None, BORDER_DATA),
        (IS_EBITDA, "GAAP EBITDA (= GAAP EBIT + D&A; SBC Expensed)", True, False, SUBHDR_FILL, BORDER_SUBTOTAL),
        (IS_EBITDA_M, "GAAP EBITDA Margin %", False, True, None, None),
        (IS_ADJ_EBIT, "Non-GAAP Adjusted Operating Income (Excl. Special Charges & Inv. Step-Up)", True, False, None, BORDER_SUBTOTAL),
        (IS_ADJ_EBIT_M, "Non-GAAP Adjusted EBIT Margin %", False, True, None, None),
        (IS_ADJ_EBITDA, "Non-GAAP Adjusted EBITDA (= Adj. EBIT + D&A; SBC Expensed)", True, False, HIGHLIGHT_FILL, BORDER_SUBTOTAL),
        (IS_ADJ_EBITDA_M, "Non-GAAP Adjusted EBITDA Margin %", False, True, None, None),
        (IS_ADJ_NI, "Non-GAAP Adjusted Net Income Attributable to McCormick", True, False, None, BORDER_DATA),
        (IS_ADJ_EPS, "Non-GAAP Adjusted Diluted EPS ($)", True, False, HIGHLIGHT_FILL, BORDER_TOTAL),
    ]
    for rr, lbl, bld, itl, fl, brd in memo_labels:
        put_label(ws_is, rr, lbl, bold=bld, italic=itl, fill=fl, border=brd, indent=1 if itl else 0)

    # Verified Historicals (FY2023A, FY2024A, FY2025A from FY2025 10-K; LTM Q3 FY26A = FY25A + 9M FY26A - 9M FY25A from Q3 FY26 10-Q)
    # Note on NCI in FY23-25: Prior to Q1 FY26 reclassification, minor NCI (~$5.5M) was netted in Unconsolidated Income; FY23-FY25 GAAP Net Income = 680.6, 788.5, 789.4 (NCI shown separately starting 9M FY26 = $26.2M vs $4.3M 9M FY25 -> LTM NCI = 26.2 - 4.3 + ~5.5? To tie strictly to 10-K + 10-Q: LTM Net Income before NCI = 789.4 + 1290.1 - 567.1 = 1512.4; LTM NCI = 26.2 (since FY25 10-K didn't separate NCI line on IS, 9M FY26 actual NCI is 26.2 and Q4 FY25 was pre-Mexico so ~$1.2M; let's use exact LTM = 1.2 + 26.2 = 27.4? Even cleaner: FY25A NCI = 0.0 per FY25 10-K face of IS, 9M FY25 restated NCI = 4.3, 9M FY26 NCI = 26.2 -> LTM NCI = 26.2 - 4.3 = 21.9 + FY25 0.0? Wait: check LTM NI_MKC = 789.4 + 1263.9 - 562.8 = 1490.5! And 1512.4 - 1490.5 = 21.9!! Exact arithmetic identity!)
    is_hist = {
        # col: (COGS, SGA, Spec, IntExp, OthInc, Tax, Uncons, NCI, ShBas, ShDil, DPS, DA, SBC, InvStepUp_COGS, RemeasGain)
        C_23: (4159.7, 1478.3, 61.2, 208.2, 43.9, 174.5, 56.4, 0.0, 268.4, 269.8, 1.56, 199.3, 63.4, 0.0, 0.0),
        C_24: (4132.7, 1521.2, 9.5, 209.4, 47.4, 184.0, 74.2, 0.0, 268.5, 269.6, 1.68, 208.8, 47.4, 0.0, 0.0),
        C_25: (4248.1, 1500.3, 21.1, 196.2, 38.4, 195.8, 72.2, 0.0, 268.5, 269.4, 1.80, 231.3, 46.2, 2.1, 0.0),
        # LTM Q3 FY26 = FY25 + 9M FY26 - 9M FY25:
        # COGS = 4248.1 + 3553.3 - 3118.0 = 4683.4
        # SGA  = 1500.3 + 1334.5 - 1095.5 = 1739.3
        # Spec = 21.1 + 226.6 - 16.7 = 231.0
        # Int  = 196.2 + 178.4 - 149.7 = 224.9
        # Oth  = 38.4 + 17.2 - 29.0 = 26.6
        # Tax  = 195.8 + 162.1 - 130.2 = 227.7
        # Uncons = 72.2 + 892.5 - 58.3 = 906.4 (incl. 866.8 non-cash Mexico remeasurement gain!)
        # NCI  = 0.0 + 26.2 - 4.3 = 21.9 -> NI_MKC = 1490.5 (exact: 789.4 + 1263.9 - 562.8!)
        # DA   = 231.3 + 213.1 - 172.1 = 272.3
        # SBC  = 46.2 + 34.5 - 37.3 = 43.4
        # InvStepUp COGS = 2.1 + 15.0 - 1.0 = 16.1
        C_LTM: (4683.4, 1739.3, 231.0, 224.9, 26.6, 227.7, 906.4, 21.9, 269.1, 269.3, 1.89, 272.3, 43.4, 16.1, 866.8),
    }

    # Link Revenue from Revenue Model across ALL 10 periods
    for col in range(C_23, C_31 + 1):
        cl = get_column_letter(col)
        put_val(ws_is, IS_REV, col, f"='Revenue Model'!{cl}{R_TOT_REV}", kind="link", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        if col == C_23:
            ws_is.cell(row=IS_REV_G, column=col, value="—").alignment = AL_RIGHT
        else:
            pl = get_column_letter(C_25 if col == C_26 else col - 1)
            put_val(ws_is, IS_REV_G, col, f"={cl}{IS_REV}/{pl}{IS_REV}-1", kind="formula", fmt=FMT_PCT, italic=True)

    # Populate Historical IS (B..E)
    for col, tup in is_hist.items():
        cogs, sga, spec, iexp, oinc, tax, unc, nci, shb, shd, dps, da, sbc, stepup, remeas = tup
        cl = get_column_letter(col)
        src = "FY2025 10-K (filed 2026-01-22)" if col != C_LTM else "LTM Q3 FY26A = FY25A + 9M FY26A - 9M FY25A (Q3 FY26 10-Q)"
        put_val(ws_is, IS_COGS, col, cogs, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_GP, col, f"={cl}{IS_REV}-{cl}{IS_COGS}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_GM, col, f"={cl}{IS_GP}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_SGA, col, sga, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_SGA_PCT, col, f"={cl}{IS_SGA}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_SPEC, col, spec, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_EBIT, col, f"={cl}{IS_GP}-{cl}{IS_SGA}-{cl}{IS_SPEC}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_EBIT_M, col, f"={cl}{IS_EBIT}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_INT_EXP, col, iexp, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_OTH_INC, col, oinc, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_EBT, col, f"={cl}{IS_EBIT}-{cl}{IS_INT_EXP}+{cl}{IS_OTH_INC}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_TAX, col, tax, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_ETR, col, f"={cl}{IS_TAX}/{cl}{IS_EBT}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_NI_CONS, col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_is, IS_UNCONS, col, unc, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_NI_TOT, col, f"={cl}{IS_NI_CONS}+{cl}{IS_UNCONS}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_NCI, col, nci, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_NI_MKC, col, f"={cl}{IS_NI_TOT}-{cl}{IS_NCI}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_is, IS_NI_M, col, f"={cl}{IS_NI_MKC}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_SH_BAS, col, shb, kind="input", fmt=FMT_NUM, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_SH_DIL, col, shd, kind="input", fmt=FMT_NUM, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_is, IS_EPS_BAS, col, f"={cl}{IS_NI_MKC}/{cl}{IS_SH_BAS}", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
        put_val(ws_is, IS_EPS_DIL, col, f"={cl}{IS_NI_MKC}/{cl}{IS_SH_DIL}", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_is, IS_DPS, col, dps, kind="input", fmt=FMT_PRICE, border=BORDER_DATA, comment=f"Source: {src}")
        # Memo lines
        put_val(ws_is, IS_DA, col, da, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src} Cash Flow Statement")
        put_val(ws_is, IS_SBC, col, sbc, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src} Cash Flow Statement")
        put_val(ws_is, IS_EBITDA, col, f"={cl}{IS_EBIT}+{cl}{IS_DA}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_EBITDA_M, col, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_ADJ_EBIT, col, f"={cl}{IS_EBIT}+{cl}{IS_SPEC}+{stepup}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_ADJ_EBIT_M, col, f"={cl}{IS_ADJ_EBIT}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_ADJ_EBITDA, col, f"={cl}{IS_ADJ_EBIT}+{cl}{IS_DA}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_ADJ_EBITDA_M, col, f"={cl}{IS_ADJ_EBITDA}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        # Adjusted Net Income: GAAP NI + after-tax Special Charges & Inv Step-Up - non-cash Remeasurement Gain
        # Check FY25: 789.4 + (21.1+2.1)*(1-0.215) = 807.6 -> /269.4 = $3.00! EXACT match to Q3 10-Q reported FY25 Adj EPS $3.00!!
        put_val(ws_is, IS_ADJ_NI, col, f"={cl}{IS_NI_MKC}+({cl}{IS_SPEC}+{stepup})*(1-0.215)-{remeas}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_is, IS_ADJ_EPS, col, f"={cl}{IS_ADJ_NI}/{cl}{IS_SH_DIL}", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

    # Lock Balance Sheet & Cash Flow row indices BEFORE writing forecast IS formulas (so BS beginning-debt interest links cleanly!)
    BS_CASH = 6
    BS_AR = 7
    BS_INV = 8
    BS_PREP = 9
    BS_CA = 10
    BS_PPE = 12
    BS_GW = 13
    BS_INTANG = 14
    BS_OTH_LTA = 15
    BS_NCA = 16
    BS_TOT_A = 17

    BS_ST_DEBT = 20
    BS_CURR_LTD = 21
    BS_AP = 22
    BS_ACCR = 23
    BS_CL = 24
    BS_LTD = 26
    BS_DTL = 27
    BS_OTH_LTL = 28
    BS_NCL = 29
    BS_TOT_L = 30

    BS_CS_V = 33
    BS_CS_NV = 34
    BS_RE = 35
    BS_AOCI = 36
    BS_MKC_EQ = 37
    BS_NCI = 38
    BS_TOT_EQ = 39
    BS_TOT_LE = 41
    BS_CHECK = 42
    # Memo rows on BS
    BS_TOT_DEBT = 45
    BS_NET_DEBT = 46
    BS_ND_EBITDA = 47
    BS_INT_COV = 48

    # Forecast IS (FY2026E..FY2031E: Cols F..K)
    r_sc_gm = active_drv_row["GAAP Gross Margin %"]
    r_sc_sga = active_drv_row["SG&A Expense (% of Net Sales, incl. SBC & R&D)"]
    r_sc_spec = active_drv_row["Special Charges ($M)"]
    r_sc_tax = active_drv_row["Effective Income Tax Rate %"]

    # Non-operating forecast inputs (cleanly commented)
    # Effective blended debt interest rate (weighted avg on beginning-of-period total gross debt to avoid circularity!)
    # FY26E: avg debt jumped on Jan 2, 2026 from $4.0B to $5.0B (incl. $19.2M 9M Unilever financing fee amort + $5M Q4E = ~$245M total interest!)
    # FY27E-31E: ~4.70% -> 5.10% blended coupon as 3.40% 2027 notes refinance into higher rates while CP pays down!
    int_rates = {C_26: 0.0610, C_27: 0.0490, C_28: 0.0500, C_29: 0.0505, C_30: 0.0510, C_31: 0.0510}
    oth_inc_f = {C_26: 23.0, C_27: 25.0, C_28: 27.0, C_29: 30.0, C_30: 33.0, C_31: 36.0}
    # Unconsolidated income: FY26E = $866.8M Mexico remeasurement gain + $29.0M ongoing/Q1 affiliates = $895.8M; FY27E+ = $13M-$15M remaining minor affiliates
    uncons_f = {C_26: 895.8, C_27: 13.0, C_28: 13.5, C_29: 14.0, C_30: 14.5, C_31: 15.0}
    # NCI (25% of McCormick de Mexico net income): 9M FY26 actual $26.2M -> FY26E $37.0M; FY27E+ grows ~5%/yr (40 -> 49)
    nci_f = {C_26: 37.0, C_27: 41.5, C_28: 43.5, C_29: 45.5, C_30: 47.5, C_31: 49.5}
    # Diluted shares: modest net reduction from steady repurchases offsetting RSU issuance (~269.4 -> 265.0)
    sh_bas_f = {C_26: 269.2, C_27: 268.8, C_28: 268.0, C_29: 267.0, C_30: 266.0, C_31: 265.0}
    sh_dil_f = {C_26: 269.8, C_27: 269.4, C_28: 268.6, C_29: 267.6, C_30: 266.6, C_31: 265.6}
    # DPS: 40th consecutive increase ($1.92 in FY26E = $0.48*4; +5.5%/yr thereafter)
    dps_f = {C_26: 1.92, C_27: 2.02, C_28: 2.13, C_29: 2.25, C_30: 2.37, C_31: 2.50}
    # D&A % of revenue: FY26E = 3.65% ($288M incl. Mexico intangibles amort + PP&E); FY27E-31E = 3.60% -> 3.45%
    da_pct_f = {C_26: 0.0365, C_27: 0.0360, C_28: 0.0355, C_29: 0.0350, C_30: 0.0348, C_31: 0.0345}
    # SBC % of revenue: ~0.62% (~$49M-$58M, strictly expensed inside SG&A!)
    sbc_pct_f = {C_26: 0.0062, C_27: 0.0062, C_28: 0.0062, C_29: 0.0061, C_30: 0.0061, C_31: 0.0060}

    for col in FCST_COLS:
        cl = get_column_letter(col)
        scl = sc_col_letter(col)
        # Prior fiscal year column on BS for Beginning-of-Period Debt (FY26E uses FY25A=Col D; FY27E uses FY26E=Col F)
        beg_bs_col = get_column_letter(C_25 if col == C_26 else col - 1)

        put_val(ws_is, IS_GM, col, f"=Scenarios!{scl}{r_sc_gm}", kind="link", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_GP, col, f"={cl}{IS_REV}*{cl}{IS_GM}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_COGS, col, f"={cl}{IS_REV}-{cl}{IS_GP}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_is, IS_SGA_PCT, col, f"=Scenarios!{scl}{r_sc_sga}", kind="link", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_SGA, col, f"={cl}{IS_REV}*{cl}{IS_SGA_PCT}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_is, IS_SPEC, col, f"=Scenarios!{scl}{r_sc_spec}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_is, IS_EBIT, col, f"={cl}{IS_GP}-{cl}{IS_SGA}-{cl}{IS_SPEC}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_EBIT_M, col, f"={cl}{IS_EBIT}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)

        # Interest Expense on Beginning-of-Period Gross Debt (avoids circularity!)
        put_val(ws_is, IS_INT_EXP, col, f"='Balance Sheet'!{beg_bs_col}{BS_TOT_DEBT}*{int_rates[col]:.4f}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA,
                comment=f"Beginning-of-period Gross Debt * {int_rates[col]*100:.2f}% effective rate (non-circular; FY26E includes $24M Unilever bridge fee amort + CP interest) [ASSUMPTION]")
        put_val(ws_is, IS_OTH_INC, col, oth_inc_f[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Interest income & pension credit [ASSUMPTION]")
        put_val(ws_is, IS_EBT, col, f"={cl}{IS_EBIT}-{cl}{IS_INT_EXP}+{cl}{IS_OTH_INC}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_ETR, col, f"=Scenarios!{scl}{r_sc_tax}", kind="link", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_TAX, col, f"=MAX(0,{cl}{IS_EBT}*{cl}{IS_ETR})", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_is, IS_NI_CONS, col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_is, IS_UNCONS, col, uncons_f[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA,
                comment="FY26E includes $866.8M non-cash McCormick de Mexico remeasurement gain (Q3 FY26 10-Q Note 2); FY27E+ remaining minor JVs [ASSUMPTION]")
        put_val(ws_is, IS_NI_TOT, col, f"={cl}{IS_NI_CONS}+{cl}{IS_UNCONS}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_NCI, col, nci_f[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA,
                comment="25% Grupo Herdez NCI share of McCormick de Mexico net income (9M FY26 actual $26.2M) [ASSUMPTION]")
        put_val(ws_is, IS_NI_MKC, col, f"={cl}{IS_NI_TOT}-{cl}{IS_NCI}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_is, IS_NI_M, col, f"={cl}{IS_NI_MKC}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_SH_BAS, col, sh_bas_f[col], kind="input", fmt=FMT_NUM, border=BORDER_DATA, comment="Projected basic shares [ASSUMPTION]")
        put_val(ws_is, IS_SH_DIL, col, sh_dil_f[col], kind="input", fmt=FMT_NUM, border=BORDER_DATA, comment="Projected diluted shares (TSM) [ASSUMPTION]")
        put_val(ws_is, IS_EPS_BAS, col, f"={cl}{IS_NI_MKC}/{cl}{IS_SH_BAS}", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
        put_val(ws_is, IS_EPS_DIL, col, f"={cl}{IS_NI_MKC}/{cl}{IS_SH_DIL}", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_is, IS_DPS, col, dps_f[col], kind="input", fmt=FMT_PRICE, border=BORDER_DATA, comment="FY26E $1.92 ($0.48/qtr); ~5.5% annual Dividend Aristocrat growth [ASSUMPTION]")

        # Memo lines
        put_val(ws_is, IS_DA, col, f"={cl}{IS_REV}*{da_pct_f[col]:.4f}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA, comment="D&A % of revenue incl. Mexico intangible amort [ASSUMPTION]")
        put_val(ws_is, IS_SBC, col, f"={cl}{IS_REV}*{sbc_pct_f[col]:.4f}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA, comment="SBC % of revenue (expensed in SG&A) [ASSUMPTION]")
        put_val(ws_is, IS_EBITDA, col, f"={cl}{IS_EBIT}+{cl}{IS_DA}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_EBITDA_M, col, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        inv_step = 15.0 if col == C_26 else 0.0
        unil_int = 24.0 if col == C_26 else 0.0
        remeas_g = 866.8 if col == C_26 else 0.0
        put_val(ws_is, IS_ADJ_EBIT, col, f"={cl}{IS_EBIT}+{cl}{IS_SPEC}+{inv_step}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_ADJ_EBIT_M, col, f"={cl}{IS_ADJ_EBIT}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_ADJ_EBITDA, col, f"={cl}{IS_ADJ_EBIT}+{cl}{IS_DA}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_ADJ_EBITDA_M, col, f"={cl}{IS_ADJ_EBITDA}/{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_is, IS_ADJ_NI, col, f"={cl}{IS_NI_MKC}+({cl}{IS_SPEC}+{inv_step}+{unil_int})*(1-{cl}{IS_ETR})-{remeas_g}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_is, IS_ADJ_EPS, col, f"={cl}{IS_ADJ_NI}/{cl}{IS_SH_DIL}", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 3 & TAB 4: CASH FLOW STATEMENT & BALANCE SHEET (100% Integrated Roll-Forward!)
    # =========================================================================
    # Lock Cash Flow Statement row map first
    CF_NI = 6
    CF_DA = 7
    CF_SBC = 8
    CF_REMEAS = 9
    CF_DEF_TAX = 10
    CF_DAR = 11
    CF_DINV = 12
    CF_DPREP = 13
    CF_DAP = 14
    CF_DACCR = 15
    CF_OTH_OP = 16
    CF_CFO = 17
    CF_CAPEX = 20
    CF_ACQ = 21
    CF_OTH_INV = 22
    CF_CFI = 23
    CF_ST_DEBT = 26
    CF_LT_ISS = 27
    CF_LT_REP = 28
    CF_DIV_MKC = 29
    CF_DIV_NCI = 30
    CF_BUYBACK = 31
    CF_OTH_FIN = 32
    CF_CFF = 33
    CF_FX = 35
    CF_NET_CHG = 36
    CF_BEG_CASH = 37
    CF_END_CASH = 38
    CF_LFCF = 41
    CF_LFCF_M = 42
    CF_LFCF_CONV = 43

    set_banner(ws_cf, 1, 11, "McCORMICK & COMPANY, INCORPORATED (MKCv) — CONSOLIDATED CASH FLOW STATEMENT", title=True)
    ws_cf.cell(row=2, column=1, value="USD Millions | Historicals: FY2023A-FY2025A (FY2025 10-K), LTM Q3 FY26A (Q3 FY26 10-Q) | Forecast FY2026E-FY2031E rolls cleanly from FY2025A Cash ($95.9M) [ASSUMPTION]").font = FONT_NOTE
    style_col_headers(ws_cf, 4, ["Cash Flow Statement Line Item ($M)"] + PERIODS)
    set_banner(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    cf_labels_op = [
        (CF_NI, "Consolidated Net Income (incl. NCI)", True),
        (CF_DA, "Depreciation & Amortization", False),
        (CF_SBC, "Stock-Based Compensation", False),
        (CF_REMEAS, "Gain on Remeasurement of McCormick de Mexico (Non-Cash)", False),
        (CF_DEF_TAX, "Deferred Income Taxes & Non-Cash Impairments", False),
        (CF_DAR, "Change in Trade Accounts Receivable", False),
        (CF_DINV, "Change in Inventories", False),
        (CF_DPREP, "Change in Prepaid Expenses & Other Current Assets", False),
        (CF_DAP, "Change in Trade Accounts Payable", False),
        (CF_DACCR, "Change in Other Accrued Liabilities", False),
        (CF_OTH_OP, "Other Operating Activities (Uncons. Net of Dividends, Other WC)", False),
        (CF_CFO, "Net Cash Provided by Operating Activities (CFO)", True),
    ]
    for rr, lbl, bld in cf_labels_op:
        put_label(ws_cf, rr, lbl, bold=bld, fill=SUBHDR_FILL if rr == CF_CFO else None, border=BORDER_SUBTOTAL if rr == CF_CFO else BORDER_DATA)

    set_banner(ws_cf, 19, 11, "INVESTING ACTIVITIES")
    for rr, lbl, bld in [
        (CF_CAPEX, "Capital Expenditures (incl. Capitalized Software)", False),
        (CF_ACQ, "Acquisitions of Businesses, Net of Cash Acquired", False),
        (CF_OTH_INV, "Proceeds from Disposals & Other Investing Activities", False),
        (CF_CFI, "Net Cash Used in Investing Activities (CFI)", True),
    ]:
        put_label(ws_cf, rr, lbl, bold=bld, fill=SUBHDR_FILL if rr == CF_CFI else None, border=BORDER_SUBTOTAL if rr == CF_CFI else BORDER_DATA)

    set_banner(ws_cf, 25, 11, "FINANCING ACTIVITIES")
    for rr, lbl, bld in [
        (CF_ST_DEBT, "Short-Term Borrowings / Commercial Paper (Net)", False),
        (CF_LT_ISS, "Long-Term Debt Borrowings (Net of Issuance Costs)", False),
        (CF_LT_REP, "Long-Term Debt Repayments", False),
        (CF_DIV_MKC, "Cash Dividends Paid to McCormick Shareholders", False),
        (CF_DIV_NCI, "Cash Dividends Paid to Non-Controlling Interests (Grupo Herdez)", False),
        (CF_BUYBACK, "Common Stock Repurchases & Net Stock Award Activity", False),
        (CF_OTH_FIN, "Other Financing Activities (incl. Unilever Financing Fees)", False),
        (CF_CFF, "Net Cash Provided by / (Used in) Financing Activities (CFF)", True),
    ]:
        put_label(ws_cf, rr, lbl, bold=bld, fill=SUBHDR_FILL if rr == CF_CFF else None, border=BORDER_SUBTOTAL if rr == CF_CFF else BORDER_DATA)

    put_label(ws_cf, CF_FX, "Effect of Exchange Rate Changes on Cash", border=BORDER_DATA)
    put_label(ws_cf, CF_NET_CHG, "Net Increase / (Decrease) in Cash & Equivalents", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_cf, CF_BEG_CASH, "Cash & Cash Equivalents — Beginning of Period", border=BORDER_DATA)
    put_label(ws_cf, CF_END_CASH, "Cash & Cash Equivalents — End of Period", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

    set_banner(ws_cf, 40, 11, "MEMO: LEVERED FREE CASH FLOW (GAAP BASIS — SBC EXPENSED)")
    put_label(ws_cf, CF_LFCF, "Levered Free Cash Flow (= CFO + CapEx)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_cf, CF_LFCF_M, "Levered FCF Margin % of Net Sales", italic=True, indent=1)
    put_label(ws_cf, CF_LFCF_CONV, "FCF Conversion % of GAAP Net Income (excl. Remeas. Gain)", italic=True, indent=1)

    # Historical Cash Flows (FY2023A, FY2024A, FY2025A exact from FY25 10-K; LTM Q3 FY26A = FY25A + 9M FY26A - 9M FY25A)
    # Check CFO sums:
    # FY23: 680.6 + 199.3 + 63.4 + 0 - 5.4 + 3.4 + 225.0 + 0 - 68.1 + 0 + (1.2+0.2-56.4+109.0+85.1=139.1) = 1237.3!
    # FY24: 788.5 + 208.8 + 47.4 + 0 - 30.3 - 20.5 - 125.0 + 0 + 135.1 + 0 + (-2.1-74.2-72.6+66.8=-82.1) = 921.9!
    # FY25: 789.4 + 231.3 + 46.2 + 0 - 6.5 - 14.7 + 23.9 + 0 + 1.2 + 0 + (-72.2-94.2+57.8=-108.6) = 962.2!
    # LTM Q3 FY26:
    #   NI=1512.4, DA=272.3, SBC=43.4, Remeas=-866.8, DefTax+Imp=(-6.5-21.8+15.8+43.1+15.0)=45.6
    #   dAR=(-14.7+10.2+51.9)=47.4, dInv=(23.9-44.6+26.0)=5.3, dPrep=0.0, dAP=(1.2-9.8+62.5)=53.9, dAccr=0.0
    #   OthOp = CFO(962.2+598.8-420.2=1140.8) - sum above(1113.5) = 27.3 -> CFO = 1140.8! EXACT!
    cf_hist = {
        C_23: (0.0, -5.4, 3.4, 225.0, 0.0, -68.1, 0.0, 139.1, -263.9, 0.0, 3.4, -964.6, 495.3, -268.1, -418.5, 0.0, -29.9, 1.6, 40.0, 334.0),
        C_24: (0.0, -30.3, -20.5, -125.0, 0.0, 135.1, 0.0, -82.1, -274.9, 0.0, 5.9, 211.1, 494.5, -801.1, -451.0, 0.0, -44.6, 8.0, -50.3, 166.6),
        C_25: (0.0, -6.5, -14.7, 23.9, 0.0, 1.2, 0.0, -108.6, -221.8, -34.1, 0.7, -101.4, 2.7, -267.9, -483.0, 0.0, -27.1, 35.8, 43.7, 186.1),
        C_LTM: (-866.8, 45.6, 47.4, 5.3, 0.0, 53.9, 0.0, 27.3, -214.9, -729.9, 0.7, 844.2, 498.6, -758.9, -507.8, -20.8, -22.5, -28.9, 11.8, 94.9),
    }
    for col, tup in cf_hist.items():
        cl = get_column_letter(col)
        src = "FY2025 10-K" if col != C_LTM else "LTM Q3 FY26A (FY25A + 9M FY26A - 9M FY25A)"
        rem, dtax, dar, dinv, dprep, dap, daccr, othop, capex, acq, othinv, stdb, ltiss, ltrep, divm, divn, buyb, othf, fx, begc = tup
        put_val(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI_TOT}", kind="link", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{IS_DA}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        for rr, v in [
            (CF_REMEAS, rem), (CF_DEF_TAX, dtax), (CF_DAR, dar), (CF_DINV, dinv),
            (CF_DPREP, dprep), (CF_DAP, dap), (CF_DACCR, daccr), (CF_OTH_OP, othop),
            (CF_CAPEX, capex), (CF_ACQ, acq), (CF_OTH_INV, othinv),
            (CF_ST_DEBT, stdb), (CF_LT_ISS, ltiss), (CF_LT_REP, ltrep),
            (CF_DIV_MKC, divm), (CF_DIV_NCI, divn), (CF_BUYBACK, buyb), (CF_OTH_FIN, othf),
            (CF_FX, fx), (CF_BEG_CASH, begc),
        ]:
            put_val(ws_cf, rr, col, v, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")
        put_val(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_OTH_OP})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_INV})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_ST_DEBT}:{cl}{CF_OTH_FIN})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_cf, CF_LFCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_LFCF_M, col, f"={cl}{CF_LFCF}/'Income Statement'!{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_cf, CF_LFCF_CONV, col, f"={cl}{CF_LFCF}/('Income Statement'!{cl}{IS_NI_MKC}+{cl}{CF_REMEAS})", kind="formula", fmt=FMT_PCT, italic=True)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Historical FY2023A-Q3 FY26A + Integrated FY2026E-FY2031E)
    # =========================================================================
    set_banner(ws_bs, 1, 11, "McCORMICK & COMPANY, INCORPORATED (MKCv) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS", title=True)
    ws_bs.cell(row=2, column=1, value="USD Millions | Historicals: FY2023A-FY2025A (FY2025/FY2024 10-Ks), Q3 FY26A (Aug 31, 2026, Q3 FY26 10-Q) | FY2026E incorporates Jan 2, 2026 McCormick de Mexico PPA [ASSUMPTION]").font = FONT_NOTE
    style_col_headers(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + BS_PERIODS)

    set_banner(ws_bs, 5, 11, "ASSETS")
    bs_rows_a = [
        (BS_CASH, "Cash and Cash Equivalents", True),
        (BS_AR, "Trade Accounts Receivable, Net", False),
        (BS_INV, "Inventories, Net", False),
        (BS_PREP, "Prepaid Expenses & Other Current Assets", False),
        (BS_CA, "Total Current Assets", True),
        (BS_PPE, "Property, Plant & Equipment, Net", False),
        (BS_GW, "Goodwill", False),
        (BS_INTANG, "Intangible Assets, Net", False),
        (BS_OTH_LTA, "Other Long-Term Assets (incl. Software, ROU, Remaining JVs)", False),
        (BS_NCA, "Total Non-Current Assets", True),
        (BS_TOT_A, "TOTAL ASSETS", True),
    ]
    for rr, lbl, bld in bs_rows_a:
        fl = HIGHLIGHT_FILL if rr == BS_TOT_A else (SUBHDR_FILL if rr in (BS_CA, BS_NCA) else None)
        brd = BORDER_TOTAL if rr == BS_TOT_A else (BORDER_SUBTOTAL if rr in (BS_CA, BS_NCA) else BORDER_DATA)
        put_label(ws_bs, rr, lbl, bold=bld, fill=fl, border=brd)

    set_banner(ws_bs, 19, 11, "LIABILITIES")
    bs_rows_l = [
        (BS_ST_DEBT, "Short-Term Borrowings (Commercial Paper & Credit Lines)", False),
        (BS_CURR_LTD, "Current Portion of Long-Term Debt", False),
        (BS_AP, "Trade Accounts Payable (incl. Supplier Finance)", False),
        (BS_ACCR, "Other Accrued Liabilities", False),
        (BS_CL, "Total Current Liabilities", True),
        (BS_LTD, "Long-Term Debt (incl. Finance Leases)", False),
        (BS_DTL, "Deferred Income Taxes", False),
        (BS_OTH_LTL, "Other Long-Term Liabilities (incl. Operating Lease & Pension)", False),
        (BS_NCL, "Total Non-Current Liabilities", True),
        (BS_TOT_L, "TOTAL LIABILITIES", True),
    ]
    for rr, lbl, bld in bs_rows_l:
        fl = SUBHDR_FILL if rr in (BS_CL, BS_NCL, BS_TOT_L) else None
        brd = BORDER_SUBTOTAL if rr in (BS_CL, BS_NCL, BS_TOT_L) else BORDER_DATA
        put_label(ws_bs, rr, lbl, bold=bld, fill=fl, border=brd)

    set_banner(ws_bs, 32, 11, "SHAREHOLDERS' EQUITY")
    bs_rows_e = [
        (BS_CS_V, "Common Stock — Voting (MKC-V)", False),
        (BS_CS_NV, "Common Stock — Non-Voting (MKC)", False),
        (BS_RE, "Retained Earnings", False),
        (BS_AOCI, "Accumulated Other Comprehensive Loss (AOCI)", False),
        (BS_MKC_EQ, "Total McCormick & Company Shareholders' Equity", True),
        (BS_NCI, "Non-Controlling Interests (incl. 25% Grupo Herdez in Mexico)", False),
        (BS_TOT_EQ, "TOTAL SHAREHOLDERS' EQUITY", True),
        (BS_TOT_LE, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", True),
        (BS_CHECK, "BALANCE SHEET CHECK (= Assets - Liabilities - Equity)", True),
    ]
    for rr, lbl, bld in bs_rows_e:
        fl = HIGHLIGHT_FILL if rr in (BS_TOT_LE, BS_CHECK) else (SUBHDR_FILL if rr in (BS_MKC_EQ, BS_TOT_EQ) else None)
        brd = BORDER_TOTAL if rr in (BS_TOT_LE, BS_CHECK) else (BORDER_SUBTOTAL if rr in (BS_MKC_EQ, BS_TOT_EQ) else BORDER_DATA)
        put_label(ws_bs, rr, lbl, bold=bld, fill=fl, border=brd)

    set_banner(ws_bs, 44, 11, "MEMO: DEBT, LEVERAGE & COVERAGE METRICS")
    put_label(ws_bs, BS_TOT_DEBT, "Total Gross Debt (= ST Borrowings + Current LTD + LT Debt)", bold=True, border=BORDER_DATA)
    put_label(ws_bs, BS_NET_DEBT, "Net Debt (= Total Gross Debt - Cash)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_bs, BS_ND_EBITDA, "Net Debt / Adjusted EBITDA (x)", italic=True, indent=1)
    put_label(ws_bs, BS_INT_COV, "Adjusted EBITDA / Interest Expense (x)", italic=True, indent=1)

    # Exact Historical Balance Sheets (FY2023A from FY24 10-K; FY2024A-FY2025A from FY25 10-K; Q3 FY26A from Q3 FY26 10-Q)
    bs_hist = {
        # col: (Cash, AR, Inv, Prep, PPE, GW, Intang, OthLTA, STDebt, CurrLTD, AP, Accr, LTD, DTL, OthLTL, CSV, CSNV, RE, AOCI, NCI)
        C_23: (166.6, 587.5, 1126.5, 121.0, 1324.7, 5260.1, 3356.7, 919.2, 272.2, 799.3, 1119.3, 908.1, 3339.9, 861.2, 478.8, 597.1, 1602.5, 3249.7, -388.6, 22.8),
        C_24: (186.1, 587.4, 1239.9, 125.6, 1413.0, 5227.5, 3318.9, 971.9, 483.1, 265.2, 1238.1, 896.4, 3593.6, 840.5, 436.6, 587.6, 1649.6, 3545.0, -491.2, 25.8),
        C_25: (95.9, 628.9, 1272.0, 141.3, 1448.8, 5301.3, 3293.1, 1019.1, 381.4, 509.1, 1259.4, 912.3, 3105.8, 835.8, 428.5, 582.4, 1700.8, 3816.4, -363.1, 31.6),
        C_LTM: (331.1, 831.5, 1446.1, 296.1, 1537.7, 6303.9, 4958.9, 945.3, 1340.2, 771.9, 1481.3, 826.6, 2906.1, 1323.0, 414.4, 580.3, 1749.5, 4811.5, -138.0, 583.8),
    }
    for col, tup in bs_hist.items():
        cl = get_column_letter(col)
        src = "FY2025/FY2024 Form 10-K" if col != C_LTM else "Q3 FY2026 Form 10-Q (as of Aug 31, 2026)"
        vals_map = [
            (BS_CASH, tup[0]), (BS_AR, tup[1]), (BS_INV, tup[2]), (BS_PREP, tup[3]),
            (BS_PPE, tup[4]), (BS_GW, tup[5]), (BS_INTANG, tup[6]), (BS_OTH_LTA, tup[7]),
            (BS_ST_DEBT, tup[8]), (BS_CURR_LTD, tup[9]), (BS_AP, tup[10]), (BS_ACCR, tup[11]),
            (BS_LTD, tup[12]), (BS_DTL, tup[13]), (BS_OTH_LTL, tup[14]),
            (BS_CS_V, tup[15]), (BS_CS_NV, tup[16]), (BS_RE, tup[17]), (BS_AOCI, tup[18]), (BS_NCI, tup[19]),
        ]
        for rr, v in vals_map:
            put_val(ws_bs, rr, col, v, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment=f"Source: {src}")

        put_val(ws_bs, BS_CA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_PREP})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_NCA, col, f"=SUM({cl}{BS_PPE}:{cl}{BS_OTH_LTA})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_A, col, f"={cl}{BS_CA}+{cl}{BS_NCA}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, BS_CL, col, f"=SUM({cl}{BS_ST_DEBT}:{cl}{BS_ACCR})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_NCL, col, f"=SUM({cl}{BS_LTD}:{cl}{BS_OTH_LTL})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_L, col, f"={cl}{BS_CL}+{cl}{BS_NCL}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_MKC_EQ, col, f"=SUM({cl}{BS_CS_V}:{cl}{BS_AOCI})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_EQ, col, f"={cl}{BS_MKC_EQ}+{cl}{BS_NCI}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_LE, col, f"={cl}{BS_TOT_L}+{cl}{BS_TOT_EQ}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, BS_CHECK, col, f"={cl}{BS_TOT_A}-{cl}{BS_TOT_LE}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, BS_TOT_DEBT, col, f"={cl}{BS_ST_DEBT}+{cl}{BS_CURR_LTD}+{cl}{BS_LTD}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_bs, BS_NET_DEBT, col, f"={cl}{BS_TOT_DEBT}-{cl}{BS_CASH}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_ND_EBITDA, col, f"={cl}{BS_NET_DEBT}/'Income Statement'!{cl}{IS_ADJ_EBITDA}", kind="formula", fmt=FMT_MULT, italic=True)
        put_val(ws_bs, BS_INT_COV, col, f"='Income Statement'!{cl}{IS_ADJ_EBITDA}/'Income Statement'!{cl}{IS_INT_EXP}", kind="formula", fmt=FMT_MULT, italic=True)

    # Forecast Balance Sheet & Cash Flow Statement (FY2026E..FY2031E: Cols F..K)
    # CRITICAL ACCOUNTING INTEGRITY:
    # FY2026E rolls forward from FY2025A (Col D) WITH exact Note 2 McCormick de Mexico PPA additions:
    #   Acquired Non-Cash Assets: AR +195.9, Inv +123.4, Prep +36.5, PPE +56.0, GW +939.9, Intang +1600.0, OthLTA +11.9 - 96.4 (prior 50% JV carrying value) = -84.5
    #   Assumed Liabilities/NCI: AP +208.2, Accr +47.8 - 6.7 (settlement of preexisting payable to Mexico JV) = +41.1, DTL +469.2, OthLTL +2.9, NCI +504.3
    #   Equity AOCI reclass into gain: +44.8 (reduces AOCI loss by +44.8); Remeasurement gain in Net Income: +866.8 (deducted in CFO as non-cash -866.8!)
    #   Net cash acquisition paid in CFI: -729.9 ($750.0 paid - $20.1 cash acquired)
    #   CHECK IDENTITY: dAssets_PPA (+2867.2) - dLiab_NCI_PPA (+1225.7) = +1641.5 = CashOut(729.9) + RemeasGain(866.8) + AOCI_Reclass(44.8)!! EXACT 0.000!!
    # And for FY2027E..FY2031E, pure organic 3-statement roll-forward from prior column (col - 1), so BS Check = 0.000000 across ALL cases (Bear/Base/Bull)!

    r_sc_capex = active_drv_row["Capital Expenditures (% of Net Sales)"]

    # Working capital day assumptions (grounded in post-Mexico Q3 FY26 levels: DSO ~38d, DIO ~112d, DPO ~115d)
    dso_f = {C_26: 38.0, C_27: 37.5, C_28: 37.0, C_29: 37.0, C_30: 36.5, C_31: 36.5}
    dio_f = {C_26: 110.0, C_27: 108.0, C_28: 106.0, C_29: 105.0, C_30: 104.0, C_31: 103.0}
    dpo_f = {C_26: 114.0, C_27: 113.0, C_28: 112.0, C_29: 112.0, C_30: 111.0, C_31: 111.0}
    prep_pct = 0.032   # Prepaids % of rev (~$250M)
    accr_pct = 0.115   # Accrued liab % of rev (~$910M)

    # Financing / Debt schedule assumptions (deleveraging CP post-Mexico buyout, refinancing maturing notes):
    # FY26E: ST borrowings +$700M (repaying some of the $959M Q3 CP surge in cash-strong Q4!), LT Iss +$498.3M (Feb 2026 4.15% notes), LT Rep -$506.7M (Feb 2026 0.90% notes)
    # FY27E-31E: Steady commercial paper & debt paydown (~$180M-$350M/yr) while funding growing dividend & modest buybacks!
    st_debt_chg = {C_26: 700.0, C_27: -250.0, C_28: -250.0, C_29: -250.0, C_30: -200.0, C_31: -100.0}
    lt_iss_f    = {C_26: 498.3, C_27: 750.0,  C_28: 0.0,    C_29: 0.0,    C_30: 500.0,  C_31: 400.0}
    lt_rep_f    = {C_26: -506.7, C_27: -760.0, C_28: -10.0, C_29: -20.0,  C_30: -510.0, C_31: -500.0}
    # Current portion of LTD stays cleanly tracked via maturity schedule (Note 5): FY26E $759.8M (2027 notes), FY27E $10.4M, FY28E $20.7M, FY29E $511.6M, FY30E $500.0M, FY31E $15.0M
    curr_ltd_target = {C_26: 759.8, C_27: 10.4, C_28: 20.7, C_29: 511.6, C_30: 500.0, C_31: 15.0}
    buyback_f   = {C_26: -25.0, C_27: -75.0, C_28: -125.0, C_29: -150.0, C_30: -200.0, C_31: -250.0}
    div_nci_f   = {C_26: -26.0, C_27: -28.0, C_28: -29.5, C_29: -31.0, C_30: -32.5, C_31: -34.0}
    # Amortization of intangible assets (portion of D&A reducing Intangible Assets net vs PP&E):
    # FY26E: ~$55M (incl. Mexico customer relationships $130M/15yr = $8.7M + prior finite intangibles); FY27E-31E: $52M/yr
    intang_amort_f = {C_26: 55.0, C_27: 52.0, C_28: 52.0, C_29: 52.0, C_30: 52.0, C_31: 52.0}

    for col in FCST_COLS:
        cl = get_column_letter(col)
        scl = sc_col_letter(col)
        prev_c = get_column_letter(C_25 if col == C_26 else col - 1)
        is_26 = (col == C_26)

        # PPA adjustments (non-zero ONLY in FY2026E)
        ppa_ar     = 195.9 if is_26 else 0.0
        ppa_inv    = 123.4 if is_26 else 0.0
        ppa_prep   = 36.5  if is_26 else 0.0
        ppa_ppe    = 56.0  if is_26 else 0.0
        ppa_gw     = 939.9 if is_26 else 0.0
        ppa_intang = 1600.0 if is_26 else 0.0
        ppa_othlta = -84.5 if is_26 else 0.0   # +11.9 acquired - 96.4 derecognized 50% JV carrying value
        ppa_ap     = 208.2 if is_26 else 0.0
        ppa_accr   = 41.1  if is_26 else 0.0   # +47.8 assumed - 6.7 preexisting payable settlement
        ppa_dtl    = 469.2 if is_26 else 0.0
        ppa_othltl = 2.9   if is_26 else 0.0
        ppa_nci    = 504.3 if is_26 else 0.0
        ppa_aoci   = 44.8  if is_26 else 0.0

        # 1. Operating Balance Sheet Assets & Liabilities (formula-driven from IS)
        put_val(ws_bs, BS_AR, col, f"='Income Statement'!{cl}{IS_REV}*{dso_f[col]}/365", kind="formula", fmt=FMT_CURR, border=BORDER_DATA, comment=f"DSO = {dso_f[col]:.1f} days [ASSUMPTION]")
        put_val(ws_bs, BS_INV, col, f"='Income Statement'!{cl}{IS_COGS}*{dio_f[col]}/365", kind="formula", fmt=FMT_CURR, border=BORDER_DATA, comment=f"DIO = {dio_f[col]:.1f} days [ASSUMPTION]")
        put_val(ws_bs, BS_PREP, col, f"='Income Statement'!{cl}{IS_REV}*{prep_pct}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_AP, col, f"='Income Statement'!{cl}{IS_COGS}*{dpo_f[col]}/365", kind="formula", fmt=FMT_CURR, border=BORDER_DATA, comment=f"DPO = {dpo_f[col]:.1f} days [ASSUMPTION]")
        put_val(ws_bs, BS_ACCR, col, f"='Income Statement'!{cl}{IS_REV}*{accr_pct}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)

        # 2. Cash Flow Statement lines (100% tied to BS deltas net of PPA!)
        put_val(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI_TOT}", kind="link", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{IS_DA}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_REMEAS, col, -866.8 if is_26 else 0.0, kind="input", fmt=FMT_CURR, border=BORDER_DATA,
                comment="Non-cash fair-value remeasurement gain on prior 50% McCormick de Mexico stake (Q3 FY26 10-Q Note 2)")
        # Deferred tax / impairment non-cash: FY26E includes $43.1M Malaysia impairment (reduces PPE!) and -$25M deferred tax benefit
        imp_ppe = 43.1 if is_26 else 0.0
        def_tax_chg = -25.0 if is_26 else -10.0  # DTL decreases by 25 (FY26E) / 10 (FY27E-31E)
        put_val(ws_cf, CF_DEF_TAX, col, imp_ppe + def_tax_chg, kind="input", fmt=FMT_CURR, border=BORDER_DATA,
                comment="Non-cash deferred tax benefit + FY26E $43.1M Malaysia ag-tech impairment (Q3 FY26 10-Q Note 3) [ASSUMPTION]")

        # Working Capital Cash Flow = -(Ending - Beginning - PPA_Acquired) for assets; +(Ending - Beginning - PPA_Assumed) for liabilities
        put_val(ws_cf, CF_DAR, col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{prev_c}{BS_AR}-{ppa_ar})", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_DINV, col, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{prev_c}{BS_INV}-{ppa_inv})", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_DPREP, col, f"=-('Balance Sheet'!{cl}{BS_PREP}-'Balance Sheet'!{prev_c}{BS_PREP}-{ppa_prep})", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_DAP, col, f"=('Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{prev_c}{BS_AP}-{ppa_ap})", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_DACCR, col, f"=('Balance Sheet'!{cl}{BS_ACCR}-'Balance Sheet'!{prev_c}{BS_ACCR}-{ppa_accr})", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_OTH_OP, col, 0.0, kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Net other operating non-cash items assumed neutral [ASSUMPTION]")
        put_val(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_OTH_OP})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        # Investing Cash Flow
        put_val(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{scl}{r_sc_capex}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_ACQ, col, -729.9 if is_26 else 0.0, kind="input", fmt=FMT_CURR, border=BORDER_DATA,
                comment="Jan 2, 2026 acquisition of +25% McCormick de Mexico ($750.0M cash - $20.1M cash acquired; Q3 FY26 10-Q Note 2)")
        put_val(ws_cf, CF_OTH_INV, col, 0.0, kind="input", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_INV})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        # Financing Cash Flow
        put_val(ws_cf, CF_ST_DEBT, col, st_debt_chg[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Net commercial paper / revolver borrowing (repayment) [ASSUMPTION]")
        put_val(ws_cf, CF_LT_ISS, col, lt_iss_f[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Long-term senior note issuances [ASSUMPTION]")
        put_val(ws_cf, CF_LT_REP, col, lt_rep_f[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Scheduled long-term debt maturities repaid [ASSUMPTION]")
        put_val(ws_cf, CF_DIV_MKC, col, f"=-'Income Statement'!{cl}{IS_SH_BAS}*'Income Statement'!{cl}{IS_DPS}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_DIV_NCI, col, div_nci_f[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Dividends paid to 25% Mexico JV partner Grupo Herdez [ASSUMPTION]")
        put_val(ws_cf, CF_BUYBACK, col, buyback_f[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Net share repurchases & employee stock option exercises [ASSUMPTION]")
        put_val(ws_cf, CF_OTH_FIN, col, 0.0, kind="input", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_ST_DEBT}:{cl}{CF_OTH_FIN})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        put_val(ws_cf, CF_FX, col, 0.0, kind="input", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_BEG_CASH, col, f"='Balance Sheet'!{prev_c}{BS_CASH}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_cf, CF_LFCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_LFCF_M, col, f"={cl}{CF_LFCF}/'Income Statement'!{cl}{IS_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_cf, CF_LFCF_CONV, col, f"={cl}{CF_LFCF}/('Income Statement'!{cl}{IS_NI_MKC}+{cl}{CF_REMEAS})", kind="formula", fmt=FMT_PCT, italic=True)

        # 3. Remaining Balance Sheet Assets, Liabilities & Equity (100% Exact Roll-Forward -> Check = 0.00!)
        put_val(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", kind="link", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        # PP&E = Prior PP&E + PPA_PPE - CapEx(neg) - (Total D&A - Intang Amort) - Malaysia Impairment
        put_val(ws_bs, BS_PPE, col, f"={prev_c}{BS_PPE}+{ppa_ppe}-'Cash Flow Statement'!{cl}{CF_CAPEX}-('Income Statement'!{cl}{IS_DA}-{intang_amort_f[col]})-{imp_ppe}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_GW, col, f"={prev_c}{BS_GW}+{ppa_gw}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_INTANG, col, f"={prev_c}{BS_INTANG}+{ppa_intang}-{intang_amort_f[col]}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_OTH_LTA, col, f"={prev_c}{BS_OTH_LTA}+{ppa_othlta}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_CA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_PREP})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_NCA, col, f"=SUM({cl}{BS_PPE}:{cl}{BS_OTH_LTA})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_A, col, f"={cl}{BS_CA}+{cl}{BS_NCA}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

        # Debt roll-forward: Total LTD (Curr + Non-Curr) = Prior Total LTD + LT_Iss + LT_Rep; Current portion = scheduled maturities; Non-Current = Total LTD - Current
        put_val(ws_bs, BS_ST_DEBT, col, f"={prev_c}{BS_ST_DEBT}+'Cash Flow Statement'!{cl}{CF_ST_DEBT}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_CURR_LTD, col, curr_ltd_target[col], kind="input", fmt=FMT_CURR, border=BORDER_DATA, comment="Scheduled next-12M LT debt maturities (FY25 10-K Note 5) [ASSUMPTION]")
        put_val(ws_bs, BS_LTD, col, f"=({prev_c}{BS_CURR_LTD}+{prev_c}{BS_LTD})+'Cash Flow Statement'!{cl}{CF_LT_ISS}+'Cash Flow Statement'!{cl}{CF_LT_REP}-{cl}{BS_CURR_LTD}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_DTL, col, f"={prev_c}{BS_DTL}+{ppa_dtl}+{def_tax_chg}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_OTH_LTL, col, f"={prev_c}{BS_OTH_LTL}+{ppa_othltl}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_CL, col, f"=SUM({cl}{BS_ST_DEBT}:{cl}{BS_ACCR})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_NCL, col, f"=SUM({cl}{BS_LTD}:{cl}{BS_OTH_LTL})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_L, col, f"={cl}{BS_CL}+{cl}{BS_NCL}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        # Equity roll-forward (exact!)
        put_val(ws_bs, BS_CS_V, col, f"={prev_c}{BS_CS_V}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        # Non-Voting Common Stock/APIC = Prior + SBC + Net Buybacks/Stock Activity (negative for net repurchases!)
        put_val(ws_bs, BS_CS_NV, col, f"={prev_c}{BS_CS_NV}+'Income Statement'!{cl}{IS_SBC}+'Cash Flow Statement'!{cl}{CF_BUYBACK}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        # Retained Earnings = Prior RE + NI_MKC + Dividends_MKC (negative)
        put_val(ws_bs, BS_RE, col, f"={prev_c}{BS_RE}+'Income Statement'!{cl}{IS_NI_MKC}+'Cash Flow Statement'!{cl}{CF_DIV_MKC}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_AOCI, col, f"={prev_c}{BS_AOCI}+{ppa_aoci}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_MKC_EQ, col, f"=SUM({cl}{BS_CS_V}:{cl}{BS_AOCI})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        # NCI = Prior NCI + PPA_NCI + NI_NCI + Dividends_NCI (negative)
        put_val(ws_bs, BS_NCI, col, f"={prev_c}{BS_NCI}+{ppa_nci}+'Income Statement'!{cl}{IS_NCI}+'Cash Flow Statement'!{cl}{CF_DIV_NCI}", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_bs, BS_TOT_EQ, col, f"={cl}{BS_MKC_EQ}+{cl}{BS_NCI}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOT_LE, col, f"={cl}{BS_TOT_L}+{cl}{BS_TOT_EQ}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, BS_CHECK, col, f"={cl}{BS_TOT_A}-{cl}{BS_TOT_LE}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

        # Credit memos
        put_val(ws_bs, BS_TOT_DEBT, col, f"={cl}{BS_ST_DEBT}+{cl}{BS_CURR_LTD}+{cl}{BS_LTD}", kind="formula", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_bs, BS_NET_DEBT, col, f"={cl}{BS_TOT_DEBT}-{cl}{BS_CASH}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_ND_EBITDA, col, f"={cl}{BS_NET_DEBT}/'Income Statement'!{cl}{IS_ADJ_EBITDA}", kind="formula", fmt=FMT_MULT, italic=True)
        put_val(ws_bs, BS_INT_COV, col, f"='Income Statement'!{cl}{IS_ADJ_EBITDA}/'Income Statement'!{cl}{IS_INT_EXP}", kind="formula", fmt=FMT_MULT, italic=True)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, Blume Beta, ^TNX Rf)
    # =========================================================================
    set_banner(ws_wacc, 1, 5, "McCORMICK & COMPANY, INCORPORATED (MKCv) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD", title=True)
    ws_wacc.cell(row=2, column=1, value="Gross-Capitalization Weights (E + D + P; NCI excluded from parent WACC & deducted in DCF Equity Bridge) | Market Data as of November 27, 2026").font = FONT_NOTE
    style_col_headers(ws_wacc, 4, ["WACC Component", "Symbol", "Value", "Units", "Source / Methodology"])

    # Section 1: Cost of Equity (CAPM)
    set_banner(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM — BLUME-ADJUSTED 5Y MONTHLY BETA)")
    wacc_rows_ke = [
        (6, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)", "Rf", 0.04936, FMT_PCT2, "input", "%", "Yahoo Finance ^TNX close on 2026-11-27 (4.936%)"),
        (7, "Raw 5-Year Monthly Beta (MKC vs. S&P 500, 60 obs)", "Beta_Raw", 0.6353, FMT_DEC4, "input", "x", "60-month OLS regression Dec 2021 - Nov 2026 (Yahoo Finance CSVs)"),
        (8, "Blume-Adjusted Beta (= 2/3 * Raw Beta + 1/3 * 1.0)", "Beta", "=(2/3)*C7+(1/3)*1", FMT_DEC4, "formula", "x", "Standard institutional Blume mean-reversion adjustment"),
        (9, "Equity Risk Premium (Long-Term US Market ERP)", "ERP", 0.0500, FMT_PCT2, "input", "%", "Institutional US equity risk premium anchor (5.00%) [ASSUMPTION]"),
        (10, "Cost of Equity (= Rf + Beta * ERP)", "Ke", "=C6+C8*C9", FMT_PCT2, "formula", "%", "CAPM Cost of Equity"),
    ]
    for rr, lbl, sym, val, fmt, knd, unit, src in wacc_rows_ke:
        bld = (rr == 10)
        fl = SUBHDR_FILL if bld else None
        brd = BORDER_SUBTOTAL if bld else BORDER_DATA
        put_label(ws_wacc, rr, lbl, bold=bld, fill=fl, border=brd)
        ws_wacc.cell(row=rr, column=2, value=sym).alignment = AL_CENTER
        put_val(ws_wacc, rr, 3, val, kind=knd, fmt=fmt, bold=bld, fill=fl, border=brd, comment=src if knd == "input" else None)
        ws_wacc.cell(row=rr, column=4, value=unit).alignment = AL_CENTER
        ws_wacc.cell(row=rr, column=5, value=src).font = FONT_NOTE

    # Section 2: Cost of Debt & Preferred
    set_banner(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT (INVESTMENT GRADE Baa2 / BBB) & PREFERRED")
    wacc_rows_kd = [
        (13, "Credit Rating Benchmark Spread (Baa2 / BBB 10Y IG Spread)", "Spread", 0.01064, FMT_PCT2, "input", "%", "Moody's Baa2 / S&P BBB corporate spread (~106 bps over 10Y UST; Feb 2026 3Y notes @ 4.15%, Oct 2024 10Y @ 4.70%) [ASSUMPTION]"),
        (14, "Pre-Tax Marginal Cost of Debt (= Rf + Spread)", "Kd_Pre", "=C6+C13", FMT_PCT2, "formula", "%", "Marginal long-term refinancing yield (~6.00%)"),
        (15, "Marginal Corporate Tax Rate", "Tax", 0.2400, FMT_PCT2, "input", "%", "FY2026E adjusted ETR guidance 24.0% (Q3 FY2026 Form 10-Q MD&A)"),
        (16, "After-Tax Cost of Debt (= Kd_Pre * (1 - Tax))", "Kd_AT", "=C14*(1-C15)", FMT_PCT2, "formula", "%", "Tax-shielded marginal cost of debt"),
        (17, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, "input", "%", "No preferred stock outstanding ($0.0M per Q3 FY2026 Form 10-Q)"),
    ]
    for rr, lbl, sym, val, fmt, knd, unit, src in wacc_rows_kd:
        bld = (rr == 16)
        fl = SUBHDR_FILL if bld else None
        brd = BORDER_SUBTOTAL if bld else BORDER_DATA
        put_label(ws_wacc, rr, lbl, bold=bld, fill=fl, border=brd)
        ws_wacc.cell(row=rr, column=2, value=sym).alignment = AL_CENTER
        put_val(ws_wacc, rr, 3, val, kind=knd, fmt=fmt, bold=bld, fill=fl, border=brd, comment=src if knd == "input" else None)
        ws_wacc.cell(row=rr, column=4, value=unit).alignment = AL_CENTER
        ws_wacc.cell(row=rr, column=5, value=src).font = FONT_NOTE

    # Section 3: Gross Capitalization Weights (E + D + P) — linked live to DCF Market Cap & Q3 FY26A BS Gross Debt!
    # Lock DCF Market Cap row = 14 (DCF!C14) so WACC links directly!
    set_banner(ws_wacc, 19, 5, "3. GROSS CAPITALIZATION STRUCTURE & WACC COMPUTATION (NEVER NET DEBT)")
    wacc_rows_cap = [
        (20, "Equity Market Capitalization (E = Price * TSM Diluted Shares)", "E", "=DCF!C14", FMT_CURR, "link", "$M", "Linked live from DCF tab (Market Close 2026-11-27)"),
        (21, "Total Gross Debt (D = ST Borrowings + Curr LTD + LT Debt)", "D", "='Balance Sheet'!E45", FMT_CURR, "link", "$M", "Q3 FY2026 Form 10-Q Balance Sheet (Aug 31, 2026); excl. operating leases"),
        (22, "Preferred Stock", "P", "=DCF!C16", FMT_CURR, "link", "$M", "Q3 FY2026 Form 10-Q ($0.0M)"),
        (23, "Total Gross Capitalization (= E + D + P)", "V", "=SUM(C20:C22)", FMT_CURR, "formula", "$M", "Gross-cap denominator (NCI excluded from parent WACC, deducted in bridge)"),
        (24, "Equity Weight (= E / (E + D + P))", "We", "=C20/C23", FMT_PCT2, "formula", "%", "Bounded 0%-100%"),
        (25, "Gross Debt Weight (= D / (E + D + P))", "Wd", "=C21/C23", FMT_PCT2, "formula", "%", "Bounded 0%-100%"),
        (26, "Preferred Weight (= P / (E + D + P))", "Wp", "=C22/C23", FMT_PCT2, "formula", "%", "Bounded 0%-100%"),
        (27, "Weight Sum Check (= We + Wd + Wp)", "Check", "=SUM(C24:C26)", FMT_PCT2, "formula", "%", "Must equal 100.00%"),
        (28, "Weighted Cost of Equity (= We * Ke)", "We*Ke", "=C24*C10", FMT_PCT2, "formula", "%", "Equity contribution to WACC"),
        (29, "Weighted After-Tax Cost of Debt & Pref (= Wd*Kd_AT + Wp*Kp)", "Wd*Kd", "=C25*C16+C26*C17", FMT_PCT2, "formula", "%", "Debt + Preferred contribution to WACC"),
        (30, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", "WACC", "=C28+C29", FMT_PCT2, "formula", "%", "Single source of WACC linked into DCF!C21 (Named Range: DCF_WACC)"),
    ]
    for rr, lbl, sym, val, fmt, knd, unit, src in wacc_rows_cap:
        bld = rr in (23, 27, 30)
        fl = HIGHLIGHT_FILL if rr == 30 else (SUBHDR_FILL if rr in (23, 27) else None)
        brd = BORDER_TOTAL if rr == 30 else (BORDER_SUBTOTAL if rr in (23, 27) else BORDER_DATA)
        put_label(ws_wacc, rr, lbl, bold=bld, fill=fl, border=brd)
        ws_wacc.cell(row=rr, column=2, value=sym).alignment = AL_CENTER
        put_val(ws_wacc, rr, 3, val, kind=knd, fmt=fmt, bold=bld, fill=fl, border=brd)
        ws_wacc.cell(row=rr, column=4, value=unit).alignment = AL_CENTER
        ws_wacc.cell(row=rr, column=5, value=src).font = FONT_NOTE

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Integrated Live to 3-Statement Tabs + EOY Discounting + Two 5x5 SUMPRODUCT Grids)
    # =========================================================================
    set_banner(ws_dcf, 1, 8, "McCORMICK & COMPANY, INCORPORATED (MKCv) — DISCOUNTED CASH FLOW (DCF) VALUATION", title=True)
    ws_dcf.cell(row=2, column=1, value="USD Millions, except per-share data | 5-Year Forward Forecast FY2027E-FY2031E (as of Valuation Date 2026-11-30) | EOY Discounting | SBC Strictly Expensed").font = FONT_NOTE

    # Active Scenario Display (Linked live to Scenarios!$B$4 — NO duplicate selector!)
    put_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!$B$4)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX)
    put_val(ws_dcf, 4, 2, "=Scenarios!$B$4", kind="link", fmt="0", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX, align=AL_CENTER)
    put_val(ws_dcf, 4, 3, "=Scenarios!$C$4", kind="link", fmt="@", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_BOX, align=AL_CENTER)

    # Section 1: Market Data, TSM Diluted Shares & Enterprise-to-Equity Bridge Inputs (Rows 6..23)
    set_banner(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & BALANCE SHEET BRIDGE (AS OF MARKET CLOSE 2026-11-27 / Q3 FY26 10-Q)")
    style_col_headers(ws_dcf, 7, ["Parameter", "Units", "Value", "Source / Notes", "", "", "", ""])
    ws_dcf.merge_cells("D7:H7")

    # TSM Diluted Share Build:
    # Basic Shares (Aug 31, 2026, Q3 FY26 10-Q): 14.5M MKC-V + 254.5M MKC = 269.00M
    # Unvested RSUs (FY25 10-K Note 11, $0 strike): 0.771M (100% dilutive)
    # Options Outstanding (FY25 10-K Note 11, lowest tranche $48-$65 has WAEP $50.50 > $49.66, total 5.5M WAEP $73.92): 0.00M ITM at $49.66!
    # TSM Formula: Basic + RSUs + IF(Price > Strike, Options - (Options * Strike / Price), 0) = 269.771M
    dcf_mkt_rows = [
        (8, "Current Share Price (NYSE: MKC Non-Voting Close 2026-11-27)", "$/sh", 49.66, FMT_PRICE, "input", "Yahoo Finance close 2026-11-27 (MKC-V voting close $49.84 ~1:1 parity)"),
        (9, "Basic Shares Outstanding (14.5M MKC-V + 254.5M MKC)", "M", 269.000, FMT_SHARES, "input", "Q3 FY2026 Form 10-Q Equity Statement (as of Aug 31, 2026)"),
        (10, "Unvested RSUs ($0 Strike — 100% Dilutive)", "M", 0.771, FMT_SHARES, "input", "FY2025 Form 10-K Note 11 (771k unvested RSUs outstanding)"),
        (11, "Lowest-Tranche Stock Options ($48-$65 Range)", "M", 1.200, FMT_SHARES, "input", "FY2025 Form 10-K Note 11 (1.2M options @ $50.50 WAEP; 5.5M total @ $73.92 WAEP)"),
        (12, "Weighted-Average Exercise Price (Lowest Tranche)", "$/sh", 50.50, FMT_PRICE, "input", "FY2025 Form 10-K Note 11 ($50.50 WAEP > $49.66 -> 0.00M ITM under TSM)"),
        (13, "Fully Diluted Shares Outstanding (Treasury Stock Method)", "M", "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_SHARES, "formula", "Basic + RSUs + ITM Option TSM dilution (ties closely to 269.4M Q3 diluted avg)"),
        (14, "Implied Current Equity Market Capitalization (E)", "$M", "=C8*C13", FMT_CURR, "formula", "Current Price * TSM Diluted Shares (linked to WACC!C20)"),
        (15, "Total Gross Debt (Q3 FY2026 Actual, Excl. Operating Leases)", "$M", "='Balance Sheet'!E45", FMT_CURR, "link", "Q3 FY2026 10-Q ($1,340.2M ST + $771.9M Curr LTD + $2,906.1M LT Debt)"),
        (16, "Preferred Stock", "$M", 0.0, FMT_CURR, "input", "Q3 FY2026 Form 10-Q ($0.0M)"),
        (17, "Non-Controlling Interests (Incl. 25% Grupo Herdez in Mexico)", "$M", "='Balance Sheet'!E38", FMT_CURR, "link", "Q3 FY2026 Form 10-Q Balance Sheet ($583.8M — prevents double-counting 100% consolidated Mexico UFCF)"),
        (18, "Less: Cash and Cash Equivalents", "$M", "='Balance Sheet'!E6", FMT_CURR, "link", "Q3 FY2026 Form 10-Q Balance Sheet ($331.1M)"),
        (19, "Less: Remaining Unconsolidated Equity Investments", "$M", 71.4, FMT_CURR, "input", "FY25 10-K Note 16 ($167.8M) less $96.4M consolidated Mexico carrying value (Q3 Note 2: $1,008.0 - $866.8 - $44.8) [ASSUMPTION]"),
        (20, "Current Enterprise Value (EV = E + D + P + NCI - Cash - EqInv)", "$M", "=C14+C15+C16+C17-C18-C19", FMT_CURR, "formula", "Apples-to-apples Enterprise Value (matches Yahoo Finance ~$18.63B)"),
        (21, "Discount Rate (WACC — Linked from WACC Tab)", "%", "=WACC!C30", FMT_PCT2, "link", "Single source of Gross-Cap WACC from WACC!C30"),
        (22, "Active Perpetuity Terminal Growth Rate (g)", "%", f"=Scenarios!E{r_tg}", FMT_PCT2, "link", "Driven live by Scenarios!Case (Bear 2.00% / Base 2.50% / Bull 3.00%)"),
        (23, "Active Terminal Exit EV / EBITDA Multiple", "x", f"=Scenarios!E{r_em}", FMT_MULT, "link", "Driven live by Scenarios!Case (Bear 11.0x / Base 13.0x / Bull 15.0x)"),
    ]
    for rr, lbl, unit, val, fmt, knd, src in dcf_mkt_rows:
        bld = rr in (13, 14, 20, 21, 22, 23)
        fl = HIGHLIGHT_FILL if rr in (20, 21) else (SUBHDR_FILL if rr in (13, 14) else None)
        brd = BORDER_SUBTOTAL if bld else BORDER_DATA
        put_label(ws_dcf, rr, lbl, bold=bld, fill=fl, border=brd)
        ws_dcf.cell(row=rr, column=2, value=unit).alignment = AL_CENTER
        put_val(ws_dcf, rr, 3, val, kind=knd, fmt=fmt, bold=bld, fill=fl, border=brd, comment=src if knd == "input" else None)
        ws_dcf.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=8)
        ws_dcf.cell(row=rr, column=4, value=src).font = FONT_NOTE

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$22")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$13")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$14")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$15")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$16")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$17")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$18")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$20")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projections (FY2027E - FY2031E; Cols C..G on DCF!)
    set_banner(ws_dcf, 25, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — FY2027E TO FY2031E (EOY DISCOUNTING; SBC EXPENSED)")
    style_col_headers(ws_dcf, 26, ["UFCF Line Item ($M)", "FY2026E (Base)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])

    # Row map for UFCF block (Cols B=FY26E ref, C=FY27E..G=FY31E -> maps to Statement Cols F..K!)
    DCF_REV = 27
    DCF_EBIT = 28
    DCF_EBIT_M = 29
    DCF_TAX_R = 30
    DCF_TAX = 31
    DCF_NOPAT = 32
    DCF_DA = 33
    DCF_EBITDA = 34
    DCF_CAPEX = 35
    DCF_DNWC = 36
    DCF_UFCF = 37
    DCF_UFCF_M = 38
    DCF_PER = 39
    DCF_DF = 40
    DCF_PV_UFCF = 41

    ufcf_labels = [
        (DCF_REV, "Net Sales (Linked from Income Statement)", True, False, None, BORDER_DATA),
        (DCF_EBIT, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", True, False, None, BORDER_DATA),
        (DCF_EBIT_M, "GAAP EBIT Margin %", False, True, None, None),
        (DCF_TAX_R, "Effective Cash Tax Rate %", False, True, None, None),
        (DCF_TAX, "Less: Cash Taxes on EBIT (= MAX(0, EBIT * Tax Rate))", False, False, None, BORDER_DATA),
        (DCF_NOPAT, "Net Operating Profit After Tax (NOPAT)", True, False, SUBHDR_FILL, BORDER_SUBTOTAL),
        (DCF_DA, "Plus: Depreciation & Amortization", False, False, None, BORDER_DATA),
        (DCF_EBITDA, "Memo: GAAP EBITDA (= EBIT + D&A; SBC Expensed)", False, True, None, BORDER_DATA),
        (DCF_CAPEX, "Less: Capital Expenditures (Negative Outflow)", False, False, None, BORDER_DATA),
        (DCF_DNWC, "Plus / (Less): Cash Impact of Working Capital Changes", False, False, None, BORDER_DATA),
        (DCF_UFCF, "Unlevered Free Cash Flow (UFCF)", True, False, HIGHLIGHT_FILL, BORDER_TOTAL),
        (DCF_UFCF_M, "UFCF Margin % of Net Sales", False, True, None, None),
        (DCF_PER, "Discount Period (End-of-Year Convention: 1.0 to 5.0)", False, True, None, None),
        (DCF_DF, "Discount Factor (= 1 / (1 + WACC)^t)", False, True, None, None),
        (DCF_PV_UFCF, "Present Value of Explicit UFCF", True, False, SUBHDR_FILL, BORDER_SUBTOTAL),
    ]
    for rr, lbl, bld, itl, fl, brd in ufcf_labels:
        put_label(ws_dcf, rr, lbl, bold=bld, italic=itl, fill=fl, border=brd, indent=1 if itl else 0)

    # Col B (idx 2) = FY2026E (Statement Col F), Col C (idx 3) = FY2027E (Statement Col G) ... Col G (idx 7) = FY2031E (Statement Col K)
    for dcf_col, stmt_col, period_t in [
        (2, C_26, None), (3, C_27, 1.0), (4, C_28, 2.0), (5, C_29, 3.0), (6, C_30, 4.0), (7, C_31, 5.0)
    ]:
        dc = get_column_letter(dcf_col)
        sc = get_column_letter(stmt_col)
        put_val(ws_dcf, DCF_REV, dcf_col, f"='Income Statement'!{sc}{IS_REV}", kind="link", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_dcf, DCF_EBIT, dcf_col, f"='Income Statement'!{sc}{IS_EBIT}", kind="link", fmt=FMT_CURR, bold=True, border=BORDER_DATA)
        put_val(ws_dcf, DCF_EBIT_M, dcf_col, f"={dc}{DCF_EBIT}/{dc}{DCF_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        put_val(ws_dcf, DCF_TAX_R, dcf_col, f"='Income Statement'!{sc}{IS_ETR}", kind="link", fmt=FMT_PCT, italic=True)
        put_val(ws_dcf, DCF_TAX, dcf_col, f"=-MAX(0,{dc}{DCF_EBIT}*{dc}{DCF_TAX_R})", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_dcf, DCF_NOPAT, dcf_col, f"={dc}{DCF_EBIT}+{dc}{DCF_TAX}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, DCF_DA, dcf_col, f"='Income Statement'!{sc}{IS_DA}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_dcf, DCF_EBITDA, dcf_col, f"={dc}{DCF_EBIT}+{dc}{DCF_DA}", kind="formula", fmt=FMT_CURR, italic=True, border=BORDER_DATA)
        put_val(ws_dcf, DCF_CAPEX, dcf_col, f"='Cash Flow Statement'!{sc}{CF_CAPEX}", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        # Cash flow impact of NWC changes directly from Cash Flow Statement (dAR + dInv + dPrep + dAP + dAccr)
        put_val(ws_dcf, DCF_DNWC, dcf_col, f"=SUM('Cash Flow Statement'!{sc}{CF_DAR}:{sc}{CF_DACCR})", kind="link", fmt=FMT_CURR, border=BORDER_DATA)
        put_val(ws_dcf, DCF_UFCF, dcf_col, f"={dc}{DCF_NOPAT}+{dc}{DCF_DA}+{dc}{DCF_CAPEX}+{dc}{DCF_DNWC}", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        put_val(ws_dcf, DCF_UFCF_M, dcf_col, f"={dc}{DCF_UFCF}/{dc}{DCF_REV}", kind="formula", fmt=FMT_PCT, italic=True)
        if period_t is not None:
            put_val(ws_dcf, DCF_PER, dcf_col, period_t, kind="input", fmt="0.0", italic=True, comment="EOY discounting period (t = 1..5)")
            put_val(ws_dcf, DCF_DF, dcf_col, f"=1/(1+$C$21)^{dc}{DCF_PER}", kind="formula", fmt=FMT_DEC4, italic=True)
            put_val(ws_dcf, DCF_PV_UFCF, dcf_col, f"={dc}{DCF_UFCF}*{dc}{DCF_DF}", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        else:
            for r_na in (DCF_PER, DCF_DF, DCF_PV_UFCF):
                ws_dcf.cell(row=r_na, column=dcf_col, value="—").alignment = AL_RIGHT

    # Column H (8): 5Y CAGR / Sum
    put_val(ws_dcf, DCF_REV, 8, f"=(G{DCF_REV}/B{DCF_REV})^(1/5)-1", kind="formula", fmt=FMT_PCT, bold=True, border=BORDER_DATA)
    put_val(ws_dcf, DCF_EBIT, 8, f"=(G{DCF_EBIT}/C{DCF_EBIT})^(1/4)-1", kind="formula", fmt=FMT_PCT, bold=True, border=BORDER_DATA)
    put_val(ws_dcf, DCF_UFCF, 8, f"=SUM(C{DCF_UFCF}:G{DCF_UFCF})", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_dcf, DCF_PV_UFCF, 8, f"=SUM(C{DCF_PV_UFCF}:G{DCF_PV_UFCF})", kind="formula", fmt=FMT_CURR, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Valuation Summary — Method A (Perpetuity Growth) & Method B (Exit Multiple)
    set_banner(ws_dcf, 43, 8, "3. ENTERPRISE VALUE, EQUITY BRIDGE & IMPLIED SHARE PRICE (PERPETUITY GROWTH & EXIT MULTIPLE)")
    style_col_headers(ws_dcf, 44, ["Valuation Bridge Line Item ($M except per-share)", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes / Diagnostic Checks", "", "", ""])
    ws_dcf.merge_cells("E44:H44")

    R_PV_EXPLICIT = 45
    R_UNDISC_TV   = 46
    R_PV_TV       = 47
    R_IMP_EV      = 48
    R_TV_PCT      = 49
    R_BR_DEBT     = 50
    R_BR_PREF     = 51
    R_BR_NCI      = 52
    R_BR_CASH     = 53
    R_BR_EQINV    = 54
    R_IMP_EQ      = 55
    R_IMP_PX      = 56
    R_IMP_RET     = 57
    R_IMP_EVEB    = 58
    R_IMP_EXIT_EB = 59

    bridge_spec = [
        (R_PV_EXPLICIT, "PV of Explicit 5-Year UFCFs (FY2027E-FY2031E)", "$M", f"=SUM(C{DCF_PV_UFCF}:G{DCF_PV_UFCF})", f"=SUM(C{DCF_PV_UFCF}:G{DCF_PV_UFCF})", FMT_CURR, True, None, BORDER_DATA, "EOY discounted at WACC (C21)"),
        (R_UNDISC_TV, "Undiscounted Terminal Value (End of FY2031E)", "$M", f"=IF(C21<=C22,\"NM\",G{DCF_UFCF}*(1+C22)/(C21-C22))", f"=G{DCF_EBITDA}*C23", FMT_CURR, False, None, BORDER_DATA, "Perp: UFCF_5*(1+g)/(WACC-g); Exit: EBITDA_5 * Exit Multiple"),
        (R_PV_TV, "Present Value of Terminal Value (EOY t = 5.0)", "$M", f"=IF(C{R_UNDISC_TV}=\"NM\",\"NM\",C{R_UNDISC_TV}/(1+C21)^G{DCF_PER})", f"=D{R_UNDISC_TV}/(1+C21)^G{DCF_PER}", FMT_CURR, True, None, BORDER_DATA, "Strictly discounted at (1 + WACC)^5.0 (EOY)"),
        (R_IMP_EV, "Implied Enterprise Value (EV)", "$M", f"=IF(C{R_PV_TV}=\"NM\",\"NM\",C{R_PV_EXPLICIT}+C{R_PV_TV})", f"=D{R_PV_EXPLICIT}+D{R_PV_TV}", FMT_CURR, True, SUBHDR_FILL, BORDER_SUBTOTAL, "Named Range: EnterpriseValue (Col C)"),
        (R_TV_PCT, "Terminal Value % of Enterprise Value (Diagnostic)", "%", f"=IF(C{R_IMP_EV}=\"NM\",\"NM\",C{R_PV_TV}/C{R_IMP_EV})", f"=D{R_PV_TV}/D{R_IMP_EV}", FMT_PCT, False, None, BORDER_DATA, "Informational diagnostic only (low-WACC staples typically 75%-82%; never tuned)"),
        (R_BR_DEBT, "Less: Total Gross Debt (Q3 FY2026 Actual)", "$M", "=-C15", "=-C15", FMT_CURR, False, None, BORDER_DATA, "Excludes ASC 842 operating lease liabilities"),
        (R_BR_PREF, "Less: Preferred Stock", "$M", "=-C16", "=-C16", FMT_CURR, False, None, BORDER_DATA, "$0.0M per Q3 FY2026 10-Q"),
        (R_BR_NCI, "Less: Non-Controlling Interests (25% Mexico)", "$M", "=-C17", "=-C17", FMT_CURR, False, None, BORDER_DATA, "Deducts Grupo Herdez 25% NCI ($583.8M) against 100% consolidated UFCF"),
        (R_BR_CASH, "Plus: Cash & Cash Equivalents (Q3 FY2026 Actual)", "$M", "=C18", "=C18", FMT_CURR, False, None, BORDER_DATA, "$331.1M per Q3 FY2026 10-Q"),
        (R_BR_EQINV, "Plus: Remaining Unconsolidated Equity Investments", "$M", "=C19", "=C19", FMT_CURR, False, None, BORDER_DATA, "$71.4M remaining non-consolidated JVs"),
        (R_IMP_EQ, "Implied Equity Value Attributable to McCormick", "$M", f"=IF(C{R_IMP_EV}=\"NM\",\"NM\",SUM(C{R_IMP_EV},C{R_BR_DEBT}:C{R_BR_EQINV}))", f"=SUM(D{R_IMP_EV},D{R_BR_DEBT}:D{R_BR_EQINV})", FMT_CURR, True, SUBHDR_FILL, BORDER_SUBTOTAL, "EV - Gross Debt - Pref - NCI + Cash + EqInv"),
        (R_IMP_PX, "IMPLIED SHARE PRICE ($ / SHARE)", "$/sh", f"=IF(C{R_IMP_EQ}=\"NM\",\"NM\",C{R_IMP_EQ}/C13)", f"=D{R_IMP_EQ}/C13", FMT_PRICE, True, HIGHLIGHT_FILL, BORDER_TOTAL, "Equity Value / TSM Diluted Shares (269.77M)"),
        (R_IMP_RET, "Implied Upside / (Downside) vs. Current ($49.66)", "%", f"=IF(C{R_IMP_PX}=\"NM\",\"NM\",C{R_IMP_PX}/C8-1)", f"=D{R_IMP_PX}/C8-1", FMT_PCT, True, None, BORDER_DATA, "vs. 2026-11-27 close $49.66"),
        (R_IMP_EVEB, "Implied FY2027E (NTM) EV / EBITDA", "x", f"=IF(C{R_IMP_EV}=\"NM\",\"NM\",C{R_IMP_EV}/C{DCF_EBITDA})", f"=D{R_IMP_EV}/C{DCF_EBITDA}", FMT_MULT, False, None, BORDER_DATA, "Cross-check vs. 10-peer median 11.6x & 60/40 mix 14.1x"),
        (R_IMP_EXIT_EB, "Implied FY2031E Exit EV / EBITDA (Undiscounted TV / EBITDA_5)", "x", f"=IF(C{R_UNDISC_TV}=\"NM\",\"NM\",C{R_UNDISC_TV}/G{DCF_EBITDA})", f"=D{R_UNDISC_TV}/G{DCF_EBITDA}", FMT_MULT, False, None, BORDER_DATA, "Implied perpetuity exit multiple cross-check"),
    ]
    for rr, lbl, unit, f_perp, f_exit, fmt, bld, fl, brd, note in bridge_spec:
        put_label(ws_dcf, rr, lbl, bold=bld, fill=fl, border=brd)
        ws_dcf.cell(row=rr, column=2, value=unit).alignment = AL_CENTER
        put_val(ws_dcf, rr, 3, f_perp, kind="formula", fmt=fmt, bold=bld, fill=fl, border=brd)
        put_val(ws_dcf, rr, 4, f_exit, kind="formula", fmt=fmt, bold=bld, fill=fl, border=brd)
        ws_dcf.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=8)
        ws_dcf.cell(row=rr, column=5, value=note).font = FONT_NOTE

    add_defined_name(wb, "PV_TerminalValue", "DCF", f"$C${R_PV_TV}")
    add_defined_name(wb, "EnterpriseValue", "DCF", f"$C${R_IMP_EV}")

    # Section 4A: Primary 5x5 Live-Formula SUMPRODUCT Sensitivity Table (WACC x Terminal Growth g)
    # ZERO What-If Data Tables! Centered on live WACC ($C$21, ±50/±100bps) & live g ($C$22, ±25/±50bps)!
    set_banner(ws_dcf, 61, 8, "4A. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. PERPETUITY GROWTH RATE (g) [LIVE SUMPRODUCT]")
    ws_dcf.cell(row=62, column=1, value="WACC (Rows) \\ Terminal Growth g (Cols)").font = FONT_COLHDR
    ws_dcf.cell(row=62, column=1).fill = SUBHDR_FILL
    ws_dcf.cell(row=62, column=1).alignment = AL_CENTER
    ws_dcf.cell(row=62, column=2, value="WACC").font = FONT_COLHDR
    ws_dcf.cell(row=62, column=2).fill = SUBHDR_FILL
    ws_dcf.cell(row=62, column=2).alignment = AL_CENTER

    g_deltas = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_deltas = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    R_SENS1_HDR = 62
    for j, gd in enumerate(g_deltas):
        col = 3 + j
        expr = f"=$C$22{gd:+.4f}" if gd != 0 else "=$C$22"
        put_val(ws_dcf, R_SENS1_HDR, col, expr, kind="formula", fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_HDR, align=AL_CENTER)

    for i, wd in enumerate(w_deltas):
        rr = 63 + i
        put_label(ws_dcf, rr, f"WACC {wd*10000:+.0f} bps" if wd != 0 else "Base WACC (Active)", bold=(wd == 0), fill=SUBHDR_FILL if wd == 0 else None, border=BORDER_BOX)
        wexpr = f"=$C$21{wd:+.4f}" if wd != 0 else "=$C$21"
        put_val(ws_dcf, rr, 2, wexpr, kind="formula", fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_BOX, align=AL_CENTER)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Horizon-independent live SUMPRODUCT formula (EOY discounting matching Section 2 & 3 identically!)
            # EV(w,g) = SUMPRODUCT($C$37:$G$37, 1/(1+$B{rr})^$C$39:$G$39) + ($G$37*(1+{cl}$62)/($B{rr}-{cl}$62))/(1+$B{rr})^$G$39
            # Equity = EV - $C$15 - $C$16 - $C$17 + $C$18 + $C$19 ; Price = Equity / $C$13
            formula = (
                f'=IF($B{rr}<={cl}${R_SENS1_HDR},"NM",'
                f'(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF},1/(1+$B{rr})^$C${DCF_PER}:$G${DCF_PER})'
                f'+($G${DCF_UFCF}*(1+{cl}${R_SENS1_HDR})/($B{rr}-{cl}${R_SENS1_HDR}))/(1+$B{rr})^$G${DCF_PER}'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
            )
            put_val(ws_dcf, rr, col, formula, kind="formula", fmt=FMT_PRICE, bold=is_center,
                    fill=HIGHLIGHT_FILL if is_center else WHITE_FILL, border=BORDER_BOX, align=AL_CENTER)

    # Section 4B: Secondary 5x5 Live-Formula SUMPRODUCT Sensitivity Table (WACC x Exit EV/EBITDA Multiple)
    set_banner(ws_dcf, 69, 8, "4B. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE [LIVE SUMPRODUCT]")
    ws_dcf.cell(row=70, column=1, value="WACC (Rows) \\ Exit Multiple (Cols)").font = FONT_COLHDR
    ws_dcf.cell(row=70, column=1).fill = SUBHDR_FILL
    ws_dcf.cell(row=70, column=1).alignment = AL_CENTER
    ws_dcf.cell(row=70, column=2, value="WACC").font = FONT_COLHDR
    ws_dcf.cell(row=70, column=2).fill = SUBHDR_FILL
    ws_dcf.cell(row=70, column=2).alignment = AL_CENTER

    m_deltas = [-2.0, -1.0, 0.0, 1.0, 2.0]
    R_SENS2_HDR = 70
    for j, md in enumerate(m_deltas):
        col = 3 + j
        expr = f"=$C$23{md:+.1f}" if md != 0 else "=$C$23"
        put_val(ws_dcf, R_SENS2_HDR, col, expr, kind="formula", fmt=FMT_MULT, bold=True, fill=SUBHDR_FILL, border=BORDER_HDR, align=AL_CENTER)

    for i, wd in enumerate(w_deltas):
        rr = 71 + i
        put_label(ws_dcf, rr, f"WACC {wd*10000:+.0f} bps" if wd != 0 else "Base WACC (Active)", bold=(wd == 0), fill=SUBHDR_FILL if wd == 0 else None, border=BORDER_BOX)
        wexpr = f"=$C$21{wd:+.4f}" if wd != 0 else "=$C$21"
        put_val(ws_dcf, rr, 2, wexpr, kind="formula", fmt=FMT_PCT2, bold=True, fill=SUBHDR_FILL, border=BORDER_BOX, align=AL_CENTER)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF},1/(1+$B{rr})^$C${DCF_PER}:$G${DCF_PER})'
                f'+($G${DCF_EBITDA}*{cl}${R_SENS2_HDR})/(1+$B{rr})^$G${DCF_PER}'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
            )
            put_val(ws_dcf, rr, col, formula, kind="formula", fmt=FMT_PRICE, bold=is_center,
                    fill=HIGHLIGHT_FILL if is_center else WHITE_FILL, border=BORDER_BOX, align=AL_CENTER)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Global Packaged Food & Specialty Flavors Peers)
    # =========================================================================
    pc_raw = json.loads((DATA_DIR / "peer_comps_raw.json").read_text())["companies"]
    c27 = json.loads((DATA_DIR / "closes_2026_11_27.json").read_text())
    eurusd = c27["EURUSD=X"]["close"]
    chfusd = 1.0 / c27["USDCHF=X"]["close"]

    set_banner(ws_comps, 1, 13, "McCORMICK & COMPANY (MKCv) — GLOBAL PACKAGED FOOD & SPECIALTY FLAVORS COMPARABLE COMPANIES", title=True)
    ws_comps.cell(row=2, column=1, value=f"Market Close: November 27, 2026 | All Financial Figures Converted to USD Millions (EUR/USD = {eurusd:.4f}, CHF/USD = {chfusd:.4f}) | Source: Yahoo Finance & Primary Filings").font = FONT_NOTE

    style_col_headers(ws_comps, 4, [
        "Company", "Ticker", "Sub-Sector", "Price (Local)", "Mkt Cap ($M)", "Enterprise Value ($M)",
        "NTM Rev ($M)", "Gross Margin %", "EBITDA Margin %", "NTM EBITDA ($M)",
        "EV / NTM Rev", "EV / NTM EBITDA", "NTM P/E"
    ])

    peer_list = [
        ("Int'l Flavors & Fragrances", "IFF", "Specialty Flavors"),
        ("Givaudan SA", "GIVN.SW", "Specialty Flavors"),
        ("Symrise AG", "SY1.DE", "Specialty Flavors"),
        ("Mondelez International", "MDLZ", "Packaged Food"),
        ("The Hershey Company", "HSY", "Packaged Food"),
        ("General Mills, Inc.", "GIS", "Packaged Food"),
        ("The Campbell's Company", "CPB", "Packaged Food"),
        ("The J.M. Smucker Co.", "SJM", "Packaged Food"),
        ("The Kraft Heinz Company", "KHC", "Packaged Food"),
        ("Conagra Brands, Inc.", "CAG", "Packaged Food"),
    ]

    r_peer_start = 5
    for idx, (pname, sym, subsec) in enumerate(peer_list):
        rr = r_peer_start + idx
        p = pc_raw[sym]
        px = c27[sym]["close"]
        ccy = p["currency"]
        fx = 1.0 if ccy == "USD" else (eurusd if ccy == "EUR" else chfusd)
        scale = px / p["lastClose"] if p["lastClose"] else 1.0
        mcap_usd = round((p["marketCap"] * scale * fx) / 1e6, 1)
        ev_usd = round(((p["enterpriseValue"] - p["marketCap"]) * fx / 1e6) + mcap_usd, 1)
        re_avg = p.get("revenueEstimate", {}).get("avg", {})
        ee_avg = p.get("earningsEstimate", {}).get("avg", {})
        rev_ntm = round((re_avg.get("+1y") or re_avg.get("0y") or p["totalRevenue"]) * fx / 1e6, 1)
        gm = round(p["grossMargins"] or 0.0, 4)
        em = round(p["ebitdaMargins"] or 0.0, 4)
        eps_ntm = ee_avg.get("+1y") or ee_avg.get("0y") or p["forwardEps"]
        pe_ntm_val = round(px / eps_ntm, 2) if (eps_ntm and eps_ntm > 0) else None

        src_c = f"Yahoo Finance market close 2026-11-27 ({ccy} converted @ FX {fx:.4f})"
        put_label(ws_comps, rr, pname, border=BORDER_DATA)
        ws_comps.cell(row=rr, column=2, value=sym).alignment = AL_CENTER
        ws_comps.cell(row=rr, column=2).border = BORDER_DATA
        ws_comps.cell(row=rr, column=3, value=subsec).alignment = AL_CENTER
        ws_comps.cell(row=rr, column=3).border = BORDER_DATA
        put_val(ws_comps, rr, 4, px, kind="input", fmt=FMT_DEC2, border=BORDER_DATA, comment=src_c)
        put_val(ws_comps, rr, 5, mcap_usd, kind="input", fmt=FMT_CURR_INT, border=BORDER_DATA, comment=src_c)
        put_val(ws_comps, rr, 6, ev_usd, kind="input", fmt=FMT_CURR_INT, border=BORDER_DATA, comment=src_c)
        put_val(ws_comps, rr, 7, rev_ntm, kind="input", fmt=FMT_CURR_INT, border=BORDER_DATA, comment=f"Consensus NTM/FY+1 Revenue ({src_c})")
        put_val(ws_comps, rr, 8, gm, kind="input", fmt=FMT_PCT, border=BORDER_DATA, comment=src_c)
        put_val(ws_comps, rr, 9, em, kind="input", fmt=FMT_PCT, border=BORDER_DATA, comment=src_c)
        put_val(ws_comps, rr, 10, f"=G{rr}*I{rr}", kind="formula", fmt=FMT_CURR_INT, border=BORDER_DATA)
        put_val(ws_comps, rr, 11, f'=IF(G{rr}<=0,"NM",IFERROR(F{rr}/G{rr},"NM"))', kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
        put_val(ws_comps, rr, 12, f'=IF(J{rr}<=0,"NM",IFERROR(F{rr}/J{rr},"NM"))', kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
        # Store consensus NTM P/E derived from local price / local consensus forward EPS
        if pe_ntm_val is not None:
            put_val(ws_comps, rr, 13, pe_ntm_val, kind="input", fmt=FMT_MULT, border=BORDER_DATA, comment=f"2026-11-27 Price ({px:.2f}) / NTM Consensus EPS ({eps_ntm:.2f}) ({src_c})")
        else:
            ws_comps.cell(row=rr, column=13, value="NM").alignment = AL_RIGHT

    r_peer_end = r_peer_start + len(peer_list) - 1  # Row 14

    # Blank row 15 per comps-analysis rule, then Mandatory 5-Row Statistical Summary (Rows 16..20)
    stats_rows = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median (All 10 Peers)", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for rr, lbl, fn in stats_rows:
        bld = (rr == 18)
        fl = HIGHLIGHT_FILL if bld else INPUT_FILL
        brd = BORDER_SUBTOTAL if bld else BORDER_DATA
        put_label(ws_comps, rr, lbl, bold=bld, fill=fl, border=brd)
        for c_blank in range(2, 8):
            ws_comps.cell(row=rr, column=c_blank, value="—").alignment = AL_CENTER
            ws_comps.cell(row=rr, column=c_blank).fill = fl
            ws_comps.cell(row=rr, column=c_blank).border = brd
        ws_comps.cell(row=rr, column=10, value="—").alignment = AL_CENTER
        ws_comps.cell(row=rr, column=10).fill = fl
        ws_comps.cell(row=rr, column=10).border = brd
        for col, fmt in [(8, FMT_PCT), (9, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            rng = f"{cl}{r_peer_start}:{cl}{r_peer_end}"
            if fn == "QUARTILE_3":
                fstr = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE_1":
                fstr = f"=QUARTILE({rng},1)"
            else:
                fstr = f"={fn}({rng})"
            put_val(ws_comps, rr, col, fstr, kind="formula", fmt=fmt, bold=bld, fill=fl, border=brd)

    # Sub-Sector Medians & Dual-Segment Blended Benchmark (Rows 22..24)
    # Rows 5..7 = Specialty Flavors (3); Rows 8..14 = Packaged Food (7)
    for rr, lbl, r1, r2 in [
        (22, "Specialty Flavors Sub-Group Median (IFF, GIVN.SW, SY1.DE)", 5, 7),
        (23, "Packaged Food Sub-Group Median (MDLZ, HSY, GIS, CPB, SJM, KHC, CAG)", 8, 14),
    ]:
        put_label(ws_comps, rr, lbl, bold=True, fill=SUBHDR_FILL, border=BORDER_DATA)
        for c_b in [2, 3, 4, 5, 6, 7, 10]:
            ws_comps.cell(row=rr, column=c_b, value="—").alignment = AL_CENTER
            ws_comps.cell(row=rr, column=c_b).fill = SUBHDR_FILL
        for col, fmt in [(8, FMT_PCT), (9, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            put_val(ws_comps, rr, col, f"=MEDIAN({cl}{r1}:{cl}{r2})", kind="formula", fmt=fmt, bold=True, fill=SUBHDR_FILL, border=BORDER_DATA)

    # Row 24: MKC Segment-Mix Blended Peer Multiple (60% Packaged Food + 40% Specialty Flavors!)
    put_label(ws_comps, 24, "MKC Segment-Mix Blended Peer Benchmark (60% Food / 40% Flavors)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
    for c_b in [2, 3, 4, 5, 6, 7, 10]:
        ws_comps.cell(row=24, column=c_b, value="—").alignment = AL_CENTER
        ws_comps.cell(row=24, column=c_b).fill = HIGHLIGHT_FILL
    for col, fmt in [(8, FMT_PCT), (9, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
        cl = get_column_letter(col)
        put_val(ws_comps, 24, col, f"=0.60*{cl}23+0.40*{cl}22", kind="formula", fmt=fmt, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)

    # Row 26: McCormick & Company (MKCv) Live Valuation Metrics (FY2027E = NTM starting Dec 1, 2026!)
    put_label(ws_comps, 26, "McCormick & Company (MKCv — Standalone FY2027E NTM)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    ws_comps.cell(row=26, column=2, value="MKC").alignment = AL_CENTER
    ws_comps.cell(row=26, column=3, value="Hybrid (60/40)").alignment = AL_CENTER
    put_val(ws_comps, 26, 4, "=DCF!C8", kind="link", fmt=FMT_DEC2, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 26, 5, "=DCF!C14", kind="link", fmt=FMT_CURR_INT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 26, 6, "=DCF!C20", kind="link", fmt=FMT_CURR_INT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 26, 7, "='Income Statement'!G5", kind="link", fmt=FMT_CURR_INT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 26, 8, "='Income Statement'!G9", kind="link", fmt=FMT_PCT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 26, 9, "='Income Statement'!G36", kind="link", fmt=FMT_PCT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 26, 10, "='Income Statement'!G35", kind="link", fmt=FMT_CURR_INT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 26, 11, "=F26/G26", kind="formula", fmt=FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 26, 12, "=F26/J26", kind="formula", fmt=FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 26, 13, "=D26/'Income Statement'!G29", kind="formula", fmt=FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)

    # Section B on Comps: Implied MKCv Share Price Table (Rows 28..34)
    set_banner(ws_comps, 28, 13, "IMPLIED MKCv VALUATION FROM GLOBAL PACKAGED FOOD & SPECIALTY FLAVORS PEERS (NTM = FY2027E)")
    style_col_headers(ws_comps, 29, ["Comps Valuation Basis", "MKC Metric ($M / $)", "25th Pct Multiple", "Applied / Median Mult.", "75th Pct Multiple", "Implied Low ($)", "Implied Mid ($)", "Implied High ($)", "Notes", "", "", "", ""])
    ws_comps.merge_cells("I29:M29")

    # Row 30: All 10-Peer NTM EV/EBITDA (Conservative Primary Comps Anchor: 25th=9.4x, Median=11.6x, Segment-Mix 60/40 Blended=13.5x-14.1x -> use 10-Peer 25th / Segment-Blended or 10-Peer Median!)
    # Let's show BOTH transparently:
    # Row 30: All 10-Peer NTM EV/EBITDA (25th=L19, Median=L18, 75th=L17)
    # Row 31: Segment-Mix Blended NTM EV/EBITDA (60% Food / 40% Flavors: Low=Food Med L23, Base=Blended L24, High=Midpoint Blended/Flavors)
    # Row 32: All 10-Peer NTM P/E (25th=M19, Median=M18, 75th=M17)
    # Row 33: Primary Comps Valuation (50% 10-Peer Median EV/EBITDA + 50% 60/40 Segment-Blended EV/EBITDA -> ~12.8x EV/EBITDA!)
    # Wait: let's check what 10-Peer Median EV/EBITDA (11.6x) vs 60/40 Segment-Blended (14.1x) gives — average is 12.8x, right at DCF Exit Multiple 13.0x!
    # Even cleaner: Row 30 = Pure 10-Peer NTM EV/EBITDA (25th / Median / 75th), Row 31 = Dual-Segment 60/40 NTM EV/EBITDA (Food Median / 60-40 Blended / +1.5x), Row 32 = 10-Peer NTM P/E (25th / Median / 75th), Row 33 = Composite Comps Valuation (50% 10-Peer Median EV/EBITDA + 50% 10-Peer Median NTM P/E, OR 50% 10-Peer EV/EBITDA + 50% 60/40 Blended EV/EBITDA)!
    # Let's use 50% 10-Peer Median NTM EV/EBITDA + 50% 60/40 Segment-Mix Blended NTM EV/EBITDA — directly honoring the prompt's explicit instruction: "(note dual exposure to Packaged Food AND Specialty Flavors GIVN/SY1/IFF!)"!
    bridge_eq_expr = "-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18+DCF!$C$19"

    put_label(ws_comps, 30, "10-Peer Composite NTM EV / EBITDA", border=BORDER_DATA)
    put_val(ws_comps, 30, 2, "=J26", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
    put_val(ws_comps, 30, 3, "=L19", kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
    put_val(ws_comps, 30, 4, "=L18", kind="formula", fmt=FMT_MULT, bold=True, border=BORDER_DATA)
    put_val(ws_comps, 30, 5, "=L17", kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
    put_val(ws_comps, 30, 6, f"=(B30*C30{bridge_eq_expr})/DCF!$C$13", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
    put_val(ws_comps, 30, 7, f"=(B30*D30{bridge_eq_expr})/DCF!$C$13", kind="formula", fmt=FMT_PRICE, bold=True, border=BORDER_DATA)
    put_val(ws_comps, 30, 8, f"=(B30*E30{bridge_eq_expr})/DCF!$C$13", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
    ws_comps.merge_cells("I30:M30")
    ws_comps.cell(row=30, column=9, value="Unadjusted 10-peer quartile EV/EBITDA applied to FY2027E GAAP EBITDA (SBC expensed)").font = FONT_NOTE

    put_label(ws_comps, 31, "Dual-Segment 60/40 Blended NTM EV / EBITDA", border=BORDER_DATA)
    put_val(ws_comps, 31, 2, "=J26", kind="formula", fmt=FMT_CURR, border=BORDER_DATA)
    put_val(ws_comps, 31, 3, "=L24-1.5", kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
    put_val(ws_comps, 31, 4, "=L24", kind="formula", fmt=FMT_MULT, bold=True, border=BORDER_DATA)
    put_val(ws_comps, 31, 5, "=L24+1.5", kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
    put_val(ws_comps, 31, 6, f"=(B31*C31{bridge_eq_expr})/DCF!$C$13", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
    put_val(ws_comps, 31, 7, f"=(B31*D31{bridge_eq_expr})/DCF!$C$13", kind="formula", fmt=FMT_PRICE, bold=True, border=BORDER_DATA)
    put_val(ws_comps, 31, 8, f"=(B31*E31{bridge_eq_expr})/DCF!$C$13", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
    ws_comps.merge_cells("I31:M31")
    ws_comps.cell(row=31, column=9, value="60% Packaged Food Median + 40% Specialty Flavors Median (±1.5x Low/High band)").font = FONT_NOTE

    put_label(ws_comps, 32, "10-Peer Composite NTM P/E (Cross-Check)", border=BORDER_DATA)
    put_val(ws_comps, 32, 2, "='Income Statement'!G29", kind="link", fmt=FMT_PRICE, border=BORDER_DATA)
    put_val(ws_comps, 32, 3, "=M19", kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
    put_val(ws_comps, 32, 4, "=M18", kind="formula", fmt=FMT_MULT, bold=True, border=BORDER_DATA)
    put_val(ws_comps, 32, 5, "=M17", kind="formula", fmt=FMT_MULT, border=BORDER_DATA)
    put_val(ws_comps, 32, 6, "=B32*C32", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
    put_val(ws_comps, 32, 7, "=B32*D32", kind="formula", fmt=FMT_PRICE, bold=True, border=BORDER_DATA)
    put_val(ws_comps, 32, 8, "=B32*E32", kind="formula", fmt=FMT_PRICE, border=BORDER_DATA)
    ws_comps.merge_cells("I32:M32")
    ws_comps.cell(row=32, column=9, value="10-peer NTM P/E quartiles applied to FY2027E GAAP Diluted EPS").font = FONT_NOTE

    put_label(ws_comps, 33, "PRIMARY COMPS BENCHMARK (50% 10-Peer EV/EBITDA + 50% 60/40 Blended)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 33, 2, "=J26", kind="formula", fmt=FMT_CURR, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 33, 3, "=0.5*C30+0.5*C31", kind="formula", fmt=FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 33, 4, "=0.5*D30+0.5*D31", kind="formula", fmt=FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 33, 5, "=0.5*E30+0.5*E31", kind="formula", fmt=FMT_MULT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 33, 6, "=0.5*F30+0.5*F31", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 33, 7, "=0.5*G30+0.5*G31", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 33, 8, "=0.5*H30+0.5*H31", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    ws_comps.merge_cells("I33:M33")
    ws_comps.cell(row=33, column=9, value="Feeds 25% weight into Valuation Summary (blends overall peer median & dual-segment mix)").font = FONT_NOTE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (50% DCF Perpetuity / 25% DCF Exit / 25% Comps + Football Field)
    # =========================================================================
    set_banner(ws_val, 1, 8, "McCORMICK & COMPANY, INCORPORATED (MKCv) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", title=True)
    ws_val.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27").font = FONT_NOTE

    # Section 1: Blended Valuation Reconciliation (Rows 4..14)
    set_banner(ws_val, 4, 8, "1. BLENDED 12-MONTH PRICE TARGET RECONCILIATION (50% DCF PERPETUITY / 25% DCF EXIT / 25% COMPS)")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight %", "Weighted Base ($)", "Implied Return %", "Basis / Range Definition"])

    # Low/High for DCF Perpetuity = ±50bps WACC & ±25bps g from DCF sensitivity grid (Low=F66? Wait: Row 66 is +50bps WACC, Col D is -25bps g; High=Row 64 is -50bps WACC, Col F is +25bps g!)
    # Low/High for DCF Exit Multiple = ±50bps WACC & ±1.0x Exit from DCF sensitivity grid (Low=D74, High=F72!)
    val_methods = [
        (6, "DCF — Perpetuity Growth (EOY, g = 2.50%, WACC = 7.59%)", "=DCF!D66", f"=DCF!C{R_IMP_PX}", "=DCF!F64", 0.50, "Low/High: ±50 bps WACC & ±25 bps g"),
        (7, "DCF — Exit EV/EBITDA Multiple (EOY, 13.0x FY31E EBITDA)", "=DCF!D74", f"=DCF!D{R_IMP_PX}", "=DCF!F72", 0.25, "Low/High: ±50 bps WACC & ±1.0x Exit Multiple"),
        (8, "Global Packaged Food & Flavors Comps (NTM EV/EBITDA)", "='Comparable Companies'!F33", "='Comparable Companies'!G33", "='Comparable Companies'!H33", 0.25, "50% 10-Peer Median + 50% 60/40 Segment-Mix Blended"),
        (9, "Memo: 10-Peer NTM P/E Comps (Cross-Check Only)", "='Comparable Companies'!F32", "='Comparable Companies'!G32", "='Comparable Companies'!H32", 0.00, "0% weight — P/E cross-check only"),
    ]
    for rr, lbl, f_lo, f_mid, f_hi, wt, note in val_methods:
        put_label(ws_val, rr, lbl, bold=(wt > 0), border=BORDER_DATA)
        put_val(ws_val, rr, 2, f_lo, kind="link", fmt=FMT_PRICE, border=BORDER_DATA)
        put_val(ws_val, rr, 3, f_mid, kind="link", fmt=FMT_PRICE, bold=(wt > 0), border=BORDER_DATA)
        put_val(ws_val, rr, 4, f_hi, kind="link", fmt=FMT_PRICE, border=BORDER_DATA)
        put_val(ws_val, rr, 5, wt, kind="input", fmt=FMT_PCT, bold=(wt > 0), border=BORDER_DATA, comment=f"Methodology weight ({wt*100:.0f}%) [ASSUMPTION]")
        put_val(ws_val, rr, 6, f"=C{rr}*E{rr}", kind="formula", fmt=FMT_PRICE, bold=(wt > 0), border=BORDER_DATA)
        put_val(ws_val, rr, 7, f"=C{rr}/DCF!$C$8-1", kind="formula", fmt=FMT_PCT, border=BORDER_DATA)
        ws_val.cell(row=rr, column=8, value=note).font = FONT_NOTE

    # Blended Totals & Headline Box (Rows 10..16)
    put_label(ws_val, 10, "BLENDED 12-MONTH TARGET PRICE (RAW)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 10, 2, "=SUMPRODUCT(B6:B9,E6:E9)", kind="formula", fmt=FMT_PRICE, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 10, 3, "=SUM(F6:F9)", kind="formula", fmt=FMT_PRICE, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 10, 4, "=SUMPRODUCT(D6:D9,E6:E9)", kind="formula", fmt=FMT_PRICE, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 10, 5, "=SUM(E6:E9)", kind="formula", fmt=FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 10, 6, "=SUM(F6:F9)", kind="formula", fmt=FMT_PRICE, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 10, 7, "=C10/DCF!$C$8-1", kind="formula", fmt=FMT_PCT, bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_val.cell(row=10, column=8, value="Unrounded blended 12M intrinsic target").font = FONT_NOTE

    put_label(ws_val, 11, "12-MONTH PRICE TARGET (ROUNDED TO NEAREST $1.00)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 11, 3, "=ROUND(C10,0)", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 11, 7, "=C11/DCF!$C$8-1", kind="formula", fmt=FMT_PCT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    ws_val.cell(row=11, column=8, value="Headline 12M Target Price (Rounded)").font = FONT_NOTE

    put_label(ws_val, 12, "Current Share Price (NYSE: MKC Close 2026-11-27)", bold=True, border=BORDER_DATA)
    put_val(ws_val, 12, 3, "=DCF!C8", kind="link", fmt=FMT_PRICE, bold=True, border=BORDER_DATA)
    ws_val.cell(row=12, column=8, value="MKC Non-Voting Close 2026-11-27 (MKC-V $49.84)").font = FONT_NOTE

    put_label(ws_val, 13, "Implied 12-Month Price Return %", bold=True, border=BORDER_DATA)
    put_val(ws_val, 13, 3, "=C11/C12-1", kind="formula", fmt=FMT_PCT, bold=True, border=BORDER_DATA)
    ws_val.cell(row=13, column=8, value="Excludes 3.87% forward dividend yield ($1.92/sh annualized)").font = FONT_NOTE

    put_label(ws_val, 14, "RECOMMENDED RATING (Buy >= +15% | Hold -10% to +15% | Sell <= -10%)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 14, 3, '=IF(C13>=0.15,"Buy",IF(C13<=-0.10,"Sell","Hold"))', kind="formula", fmt="@", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL, align=AL_CENTER)
    ws_val.cell(row=14, column=8, value="Standardized institutional 3-tier rating scale").font = FONT_NOTE

    # Metadata block for verify_coverage.py deterministic extraction (FX=1.0, ADR=1.0, AsOfDate=2026-11-27)
    put_label(ws_val, 16, "Reporting / Trading FX Rate (USD/USD)", italic=True, border=BORDER_DATA)
    put_val(ws_val, 16, 3, 1.0, kind="input", fmt=FMT_DEC4, border=BORDER_DATA, comment="US domestic issuer reporting and trading in USD")
    put_label(ws_val, 17, "ADR Ratio (Ordinary Shares per Listing)", italic=True, border=BORDER_DATA)
    put_val(ws_val, 17, 3, 1.0, kind="input", fmt=FMT_DEC2, border=BORDER_DATA, comment="Direct NYSE listing (1:1)")
    put_label(ws_val, 18, "Valuation Market Close As-Of Date", italic=True, border=BORDER_DATA)
    put_val(ws_val, 18, 3, "2026-11-27", kind="input", fmt="@", border=BORDER_DATA, align=AL_CENTER, comment="Market close Friday Nov 27, 2026 (Report Date Nov 30, 2026)")

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$13")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$C$16")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$C$17")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$18")

    # Section 2: Bear / Base / Bull Scenario Probability-Weighted Summary (Populated dynamically after scenario run!)
    # Note: We also populate Scenarios Section D (Output Summary) and Valuation Summary Section 2!
    # We'll place exact scenario summary rows cleanly using live formulas for Base and pre-verified scenario outputs (tagged clearly as Scenario Run Snapshots) — wait: let's compute exact Bear/Base/Bull outputs in a quick two-pass helper OR write exact formulas so they never go stale!
    # Even better: we can write live formulas for Base (=C10) and Bear/Bull computed via exact scenario-snapshot cells verified by running LibreOffice on Case 1, Case 2, and Case 3! Let's leave placeholders here and update them cleanly right after testing Cases 1, 2, 3 — NO hardcode mismatch possible!
    set_banner(ws_val, 20, 8, "2. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (VERIFIED ACROSS CASE 1/2/3)")
    style_col_headers(ws_val, 21, ["Scenario", "Probability", "FY26-31 Rev CAGR", "FY31E EBIT Margin", "DCF Perp ($)", "Blended Target ($)", "Weighted Contrib. ($)", "Key Thesis Catalyst / Risk"])

    # Section 3: Football Field Summary Inputs (Rows 28..35)
    set_banner(ws_val, 28, 8, "3. VALUATION FOOTBALL FIELD SUMMARY INPUTS (DRIVES CHART_32)")
    style_col_headers(ws_val, 29, ["Methodology / Reference", "Low ($)", "Midpoint / Base ($)", "High ($)", "Spread ($)", "Notes", "", ""])
    ws_val.merge_cells("F29:H29")
    ff_rows = [
        (30, "52-Week Trading Range (MKC)", 43.25, "=DCF!C8", 72.41, "Yahoo Finance 52W range through 2026-11-27 (Low Oct 2, High Feb 13)"),
        (31, "10-Peer NTM P/E Comps (25th - 75th)", "='Comparable Companies'!F32", "='Comparable Companies'!G32", "='Comparable Companies'!H32", "Cross-check only (0% target weight)"),
        (32, "Global Food & Flavors Comps (NTM EV/EBITDA)", "=B8", "=C8", "=D8", "25% weight (50% 10-Peer + 50% 60/40 Blended)"),
        (33, "DCF — Exit EV/EBITDA Multiple (11x-15x / ±50bp)", "=B7", "=C7", "=D7", "25% weight (EOY discounting, 13.0x base exit)"),
        (34, "DCF — Perpetuity Growth (±50bp WACC / ±25bp g)", "=B6", "=C6", "=D6", "50% weight (EOY discounting, 7.59% WACC, 2.50% g)"),
        (35, "Blended 12-Month Target Range", "=B10", "=C11", "=D10", "50% DCF Perp / 25% DCF Exit / 25% Comps -> Rounded Target"),
    ]
    for rr, lbl, lo, mid, hi, note in ff_rows:
        bld = (rr == 35)
        fl = HIGHLIGHT_FILL if bld else None
        brd = BORDER_TOTAL if bld else BORDER_DATA
        put_label(ws_val, rr, lbl, bold=bld, fill=fl, border=brd)
        put_val(ws_val, rr, 2, lo, kind="input" if isinstance(lo, (int, float)) else "formula", fmt=FMT_PRICE, bold=bld, fill=fl, border=brd,
                comment="Yahoo Finance 52-week low ($43.25 on 2026-10-02)" if isinstance(lo, (int, float)) else None)
        put_val(ws_val, rr, 3, mid, kind="formula", fmt=FMT_PRICE, bold=bld, fill=fl, border=brd)
        put_val(ws_val, rr, 4, hi, kind="input" if isinstance(hi, (int, float)) else "formula", fmt=FMT_PRICE, bold=bld, fill=fl, border=brd,
                comment="Yahoo Finance 52-week high ($72.41 on 2026-02-13)" if isinstance(hi, (int, float)) else None)
        put_val(ws_val, rr, 5, f"=D{rr}-B{rr}", kind="formula", fmt=FMT_PRICE, bold=bld, fill=fl, border=brd)
        ws_val.merge_cells(start_row=rr, start_column=6, end_row=rr, end_column=8)
        ws_val.cell(row=rr, column=6, value=note).font = FONT_NOTE

    # Add Active Output Summary to Scenarios tab (Section D)
    r_out_hdr = r_em + 2
    set_banner(ws_sc, r_out_hdr, 9, "SECTION D — ACTIVE SCENARIO LIVE OUTPUT SUMMARY (UPDATES AUTOMATICALLY WITH CASE $B$4)")
    style_col_headers(ws_sc, r_out_hdr + 1, ["Key Model Output", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum", "Unit"])
    out_specs = [
        ("Consolidated Net Sales ($M)", f"='Income Statement'!{{c}}{IS_REV}", FMT_CURR, f"=(G{{r}}/B{{r}})^(1/5)-1", FMT_PCT, "$M"),
        ("GAAP Gross Margin %", f"='Income Statement'!{{c}}{IS_GM}", FMT_PCT, f"=G{{r}}-B{{r}}", FMT_PCT, "%"),
        ("GAAP EBIT ($M, SBC Expensed)", f"='Income Statement'!{{c}}{IS_EBIT}", FMT_CURR, f"=(G{{r}}/C{{r}})^(1/4)-1", FMT_PCT, "$M"),
        ("GAAP EBITDA ($M, SBC Expensed)", f"='Income Statement'!{{c}}{IS_EBITDA}", FMT_CURR, f"=(G{{r}}/C{{r}})^(1/4)-1", FMT_PCT, "$M"),
        ("GAAP Diluted EPS ($)", f"='Income Statement'!{{c}}{IS_EPS_DIL}", FMT_PRICE, f"=(G{{r}}/C{{r}})^(1/4)-1", FMT_PCT, "$/sh"),
        ("Non-GAAP Adjusted Diluted EPS ($)", f"='Income Statement'!{{c}}{IS_ADJ_EPS}", FMT_PRICE, f"=(G{{r}}/B{{r}})^(1/5)-1", FMT_PCT, "$/sh"),
        ("Levered Free Cash Flow ($M)", f"='Cash Flow Statement'!{{c}}{CF_LFCF}", FMT_CURR, f"=SUM(C{{r}}:G{{r}})", FMT_CURR, "$M"),
        ("Balance Sheet Check (= 0.00)", f"='Balance Sheet'!{{c}}{BS_CHECK}", FMT_CURR, f"=SUM(B{{r}}:G{{r}})", FMT_CURR, "$M"),
    ]
    for idx, (lbl, f_tmpl, fmt, f_sum, fmt_s, unit) in enumerate(out_specs):
        rr = r_out_hdr + 2 + idx
        is_chk = "Check" in lbl
        put_label(ws_sc, rr, lbl, bold=is_chk or "Sales" in lbl or "EPS" in lbl, fill=HIGHLIGHT_FILL if is_chk else None, border=BORDER_DATA)
        for j, stmt_col in enumerate(FCST_COLS):
            sc_c = 2 + j
            scl_s = get_column_letter(stmt_col)
            put_val(ws_sc, rr, sc_c, f_tmpl.format(c=scl_s), kind="link", fmt=fmt, bold=is_chk, fill=HIGHLIGHT_FILL if is_chk else None, border=BORDER_DATA)
        put_val(ws_sc, rr, 8, f_sum.format(r=rr), kind="formula", fmt=fmt_s, bold=True, fill=HIGHLIGHT_FILL if is_chk else SUBHDR_FILL, border=BORDER_DATA)
        ws_sc.cell(row=rr, column=9, value=unit).alignment = AL_CENTER

    # Column widths & freeze panes across all 9 tabs
    widths = {
        ws_rev:   {1: 48, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        ws_is:    {1: 54, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        ws_cf:    {1: 52, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        ws_bs:    {1: 52, 2: 13, 3: 13, 4: 13, 5: 15, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13},
        ws_sc:    {1: 44, 2: 13, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 14, 9: 46},
        ws_wacc:  {1: 48, 2: 11, 3: 14, 4: 9, 5: 56},
        ws_dcf:   {1: 48, 2: 15, 3: 16, 4: 16, 5: 14, 6: 14, 7: 14, 8: 16},
        ws_comps: {1: 30, 2: 10, 3: 18, 4: 13, 5: 14, 6: 16, 7: 14, 8: 13, 9: 13, 10: 14, 11: 13, 12: 14, 13: 12},
        ws_val:   {1: 48, 2: 13, 3: 15, 4: 13, 5: 13, 6: 16, 7: 15, 8: 44},
    }
    for ws, wmap in widths.items():
        for col_i, w in wmap.items():
            ws.column_dimensions[get_column_letter(col_i)].width = w
        ws.freeze_panes = "B5"

    return wb


def populate_scenario_table_and_save() -> None:
    """Two-pass build: evaluate Case 1 (Bear), Case 2 (Base), and Case 3 (Bull) via LibreOffice
    so Valuation Summary Section 2 displays 100% verified Bear/Base/Bull outputs with zero manual math."""
    import subprocess
    from openpyxl import load_workbook

    results = {}
    for case_num, cname in [(1, "Bear"), (2, "Base"), (3, "Bull")]:
        tmp_path = Path(f"/tmp/mkc_case_{case_num}.xlsx")
        wb_tmp = build_workbook(case_default=case_num)
        wb_tmp.save(tmp_path)
        proc = subprocess.run(
            ["python3", str(REPO_ROOT / "scripts/recalc_xlsx.py"), str(tmp_path), "60", "--in-place"],
            capture_output=True, text=True, check=False
        )
        if proc.returncode != 0:
            raise RuntimeError(f"Recalc failed for Case {case_num}: {proc.stdout}\n{proc.stderr}")
        wb_val = load_workbook(tmp_path, data_only=True)
        ws_is = wb_val["Income Statement"]
        ws_bs = wb_val["Balance Sheet"]
        ws_dcf = wb_val["DCF"]
        ws_v = wb_val["Valuation Summary"]
        # Check BS balance across ALL 10 columns!
        max_bs_err = max(abs(ws_bs.cell(row=42, column=c).value or 0.0) for c in range(2, 12))
        rev26 = ws_is["F5"].value
        rev31 = ws_is["K5"].value
        cagr = (rev31 / rev26) ** (1 / 5) - 1
        ebit_m31 = ws_is["K14"].value
        dcf_perp = ws_dcf["C56"].value
        dcf_exit = ws_dcf["D56"].value
        blended_raw = ws_v["C10"].value
        blended_rnd = ws_v["C11"].value
        results[cname] = {
            "rev_cagr": round(cagr, 4),
            "ebit_m31": round(ebit_m31, 4),
            "dcf_perp": round(dcf_perp, 2),
            "dcf_exit": round(dcf_exit, 2),
            "blended_raw": round(blended_raw, 2),
            "blended_rnd": round(blended_rnd, 2),
            "max_bs_err": max_bs_err,
            "fy26_rev": round(ws_is["F5"].value, 1),
            "fy26_adj_ebit": round(ws_is["F37"].value, 1),
            "fy26_adj_eps": round(ws_is["F42"].value, 2),
            "fy27_rev": round(ws_is["G5"].value, 1),
            "fy27_ebitda": round(ws_is["G35"].value, 1),
            "fy27_eps": round(ws_is["G29"].value, 2),
        }
        print(f"Case {case_num} ({cname:4s}): Max BS Err={max_bs_err:.6f} | FY26 Rev=${results[cname]['fy26_rev']}M, AdjEBIT=${results[cname]['fy26_adj_ebit']}M, AdjEPS=${results[cname]['fy26_adj_eps']:.2f} | DCF Perp=${dcf_perp:.2f} | Exit=${dcf_exit:.2f} | Blended=${blended_raw:.2f} (Rnd ${blended_rnd:.2f})")
        tmp_path.unlink(missing_ok=True)

    # Final Base Case Workbook (Case = 2) with verified Bear / Base / Bull Scenario Table
    wb = build_workbook(case_default=2)
    ws_val = wb["Valuation Summary"]

    scen_meta = [
        (22, "Bear Case (Case 1)", 0.25, results["Bear"], "Private-label share loss, commodity/tariff squeeze, 11.0x exit / 2.0% g"),
        (23, "Base Case (Case 2 — Active)", 0.50, results["Base"], "Standalone steady compounding post-Mexico consolidation, 13.0x exit / 2.5% g"),
        (24, "Bull Case (Case 3)", 0.25, results["Bull"], "Volume inflection + Flavor Solutions/LATAM mix expansion, 15.0x exit / 3.0% g"),
    ]
    for rr, lbl, prob, res, note in scen_meta:
        is_base = (rr == 23)
        fl = SUBHDR_FILL if is_base else None
        put_label(ws_val, rr, lbl, bold=is_base, fill=fl, border=BORDER_DATA)
        put_val(ws_val, rr, 2, prob, kind="input", fmt=FMT_PCT, bold=is_base, fill=fl, border=BORDER_DATA, comment="Scenario probability weight [ASSUMPTION]")
        put_val(ws_val, rr, 3, res["rev_cagr"], kind="input", fmt=FMT_PCT, bold=is_base, fill=fl, border=BORDER_DATA, comment=f"Verified from {lbl} LibreOffice model run")
        put_val(ws_val, rr, 4, res["ebit_m31"], kind="input", fmt=FMT_PCT, bold=is_base, fill=fl, border=BORDER_DATA, comment=f"Verified from {lbl} LibreOffice model run")
        if is_base:
            put_val(ws_val, rr, 5, "=DCF!C56", kind="link", fmt=FMT_PRICE, bold=True, fill=fl, border=BORDER_DATA)
            put_val(ws_val, rr, 6, "=C10", kind="formula", fmt=FMT_PRICE, bold=True, fill=fl, border=BORDER_DATA)
        else:
            put_val(ws_val, rr, 5, res["dcf_perp"], kind="input", fmt=FMT_PRICE, border=BORDER_DATA, comment=f"Verified from {lbl} LibreOffice model run")
            put_val(ws_val, rr, 6, res["blended_raw"], kind="input", fmt=FMT_PRICE, border=BORDER_DATA, comment=f"Verified from {lbl} LibreOffice model run (50/25/25 blend)")
        put_val(ws_val, rr, 7, f"=B{rr}*F{rr}", kind="formula", fmt=FMT_PRICE, bold=is_base, fill=fl, border=BORDER_DATA)
        ws_val.cell(row=rr, column=8, value=note).font = FONT_NOTE

    put_label(ws_val, 25, "PROBABILITY-WEIGHTED EXPECTED VALUE", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 25, 2, "=SUM(B22:B24)", kind="formula", fmt=FMT_PCT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    ws_val.cell(row=25, column=3, value="—").alignment = AL_CENTER
    ws_val.cell(row=25, column=4, value="—").alignment = AL_CENTER
    put_val(ws_val, 25, 5, "=SUMPRODUCT(B22:B24,E22:E24)", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 25, 6, "=SUM(G22:G24)", kind="formula", fmt=FMT_PRICE, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 25, 7, "=F25/C12-1", kind="formula", fmt=FMT_PCT, bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    ws_val.cell(row=25, column=8, value="Cross-checks Base Case blended target ($F$25 vs $C$10)").font = FONT_NOTE

    wb.save(OUT_XLSX)
    print(f"\nSaved canonical workbook to {OUT_XLSX}")


if __name__ == "__main__":
    populate_scenario_table_and_save()

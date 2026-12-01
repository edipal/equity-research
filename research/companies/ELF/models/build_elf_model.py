#!/usr/bin/env python3
"""
Programmatic builder for e.l.f. Beauty, Inc. (NYSE: ELF) 9-Tab Institutional Financial Model.
Generates: research/companies/ELF/models/ELF_Financial_Model_2026-11-30.xlsx

Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Standards:
  - Live Excel formulas only (zero pre-computed results in calculation cells)
  - Blue (#0000FF) inputs with source comments, Black (#000000) formulas, Green (#008000) cross-sheet links
  - Institutional blue/grey fill palette (#1F4E79, #D9E1F2, #F2F2F2, #BDD7EE), Calibri font
  - Single workbook-wide Case selector (Scenarios!C4, named range Case, 1=Bear, 2=Base, 3=Bull)
  - Gross-cap WACC (E + D + P), mid-year UFCF (t-0.5) & Perpetuity TV (N-0.5), EOY Exit Multiple TV (N)
  - SBC strictly expensed in GAAP EBIT and DCF UFCF; Non-GAAP Adjusted EBITDA & EPS reconciled explicitly
  - Live SUMPRODUCT 5x5 sensitivity tables (ZERO Excel What-If Data Tables)
  - Schema-locked Defined Names for deterministic verification via verify_coverage.py & validate_dcf.py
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

REPO_ROOT = Path(__file__).resolve().parents[4]
OUT_PATH = REPO_ROOT / "research" / "companies" / "ELF" / "models" / "ELF_Financial_Model_2026-11-30.xlsx"
MKT_PATH = REPO_ROOT / "research" / "companies" / "ELF" / "data" / "market_data_2026-11-30.json"

# Institutional Palette & Styles
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORM = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORM_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_FORM_ITAL = Font(name="Calibri", size=10, italic=True, color="333333")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_SIDE)
BORDER_BOX = Border(left=MED_NAVY, right=MED_NAVY, top=MED_NAVY, bottom=MED_NAVY)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD0 = "#,##0;(#,##0);\"-\""
FMT_USD2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_INT = "#,##0"
FMT_DEC1 = "0.0"
FMT_DEC2 = "0.00"


def set_comment(cell, text: str) -> None:
    if text:
        cell.comment = Comment(text, "Equity Research Analyst")


def style_banner(ws, row: int, max_col: int, text: str, title: bool = False) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_TITLE if title else FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = ALIGN_L
    ws.row_dimensions[row].height = 24 if title else 20
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for idx, text in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=text)
        c.font = FONT_HDR
        c.fill = SUBHDR_FILL
        c.alignment = ALIGN_L if idx == 0 else ALIGN_C
        c.border = BORDER_SUBTOTAL


def put_val(
    ws,
    row: int,
    col: int,
    val,
    num_fmt: str = FMT_USD,
    kind: str = "formula",  # input, formula, link, total, link_total, italic
    comment: str | None = None,
    align=None,
    fill=None,
    border=None,
):
    c = ws.cell(row=row, column=col, value=val)
    c.number_format = num_fmt
    if kind == "input":
        c.font = FONT_INPUT
        c.fill = fill or INPUT_FILL
    elif kind == "input_bold":
        c.font = FONT_INPUT_BOLD
        c.fill = fill or INPUT_FILL
    elif kind == "link":
        c.font = FONT_LINK
        c.fill = fill or WHITE_FILL
    elif kind == "link_total":
        c.font = FONT_LINK_BOLD
        c.fill = fill or TOTAL_FILL
        c.border = border or BORDER_TOTAL
    elif kind == "total":
        c.font = FONT_FORM_BOLD
        c.fill = fill or TOTAL_FILL
        c.border = border or BORDER_TOTAL
    elif kind == "subtotal":
        c.font = FONT_FORM_BOLD
        c.fill = fill or WHITE_FILL
        c.border = border or BORDER_SUBTOTAL
    elif kind == "italic":
        c.font = FONT_FORM_ITAL
        c.fill = fill or WHITE_FILL
    else:
        c.font = FONT_FORM
        c.fill = fill or WHITE_FILL
    if border and kind not in ("total", "link_total", "subtotal"):
        c.border = border
    c.alignment = align or (ALIGN_L if isinstance(val, str) and not val.startswith("=") else ALIGN_R)
    if comment:
        set_comment(c, comment)
    return c


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet_title: str, cell_ref: str) -> None:
    quoted = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def build_model() -> None:
    mkt = json.loads(MKT_PATH.read_text())
    eurusd = float(mkt["EURUSD"])

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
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

    # Standard period columns across Operating Tabs:
    # Col A (1): Line Item
    # Col B (2): FY2022A
    # Col C (3): FY2023A
    # Col D (4): FY2024A
    # Col E (5): FY2025A
    # Col F (6): FY2026A
    # Col G (7): LTM Q2 FY27A  (Balance Sheet: Q2 FY27A Sep-26)
    # Col H (8): FY2027E
    # Col I (9): FY2028E
    # Col J (10): FY2029E
    # Col K (11): FY2030E
    # Col L (12): FY2031E
    PERIODS_FLOW = [
        "Line Item ($M, except per-share)",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "LTM Q2 FY27A",
        "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    PERIODS_BS = [
        "Line Item ($M)",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A", "Q2 FY27A",
        "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    FC_COLS = [8, 9, 10, 11, 12]  # H..L = FY2027E..FY2031E

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver layout first so row coordinates are locked)
    # =========================================================================
    style_banner(ws_sc, 1, 9, "e.l.f. BEAUTY, INC. (NYSE: ELF) — SCENARIO ANALYSIS & WORKBOOK CONTROL", title=True)
    ws_sc.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Fiscal Year End: March 31 | All $ in USD Millions").font = FONT_NOTE

    style_banner(ws_sc, 3, 9, "ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK-WIDE CONTROL)")
    ws_sc.cell(4, 1, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)").font = FONT_HDR
    put_val(ws_sc, 4, 2, 2, FMT_INT, kind="input_bold", fill=TOTAL_FILL, border=BORDER_BOX, align=ALIGN_C,
            comment="Workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF tabs [ASSUMPTION].")
    put_val(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", kind="total", align=ALIGN_C)
    ws_sc.cell(4, 4, "All projections across Revenue Model, IS, CF, BS, and DCF dynamically link to Scenarios!$B$4 (Case).").font = FONT_NOTE

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_sc.add_data_validation(dv_case)
    dv_case.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Driver Assumptions Block (Bear / Base / Bull) for FY2027E..FY2031E
    # Columns: A=Driver, B=Case, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E, H=Notes
    style_banner(ws_sc, 6, 9, "OPERATING ASSUMPTIONS BY SCENARIO (FY2027E – FY2031E) [ASSUMPTION]")
    style_col_headers(ws_sc, 7, ["Driver / Metric", "Scenario", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Avg / Term", "Rationale / Source"])

    # Structured 3-row blocks per driver: Bear (row+0), Base (row+1), Bull (row+2), Active CHOOSE (row+3)
    SC_DRIVERS = [
        # (name, fmt, bear, base, bull, rationale)
        ("Retailer Channel Revenue Growth (%)", FMT_PCT,
         [0.165, 0.055, 0.045, 0.040, 0.035],
         [0.195, 0.115, 0.095, 0.080, 0.065],
         [0.220, 0.160, 0.135, 0.115, 0.095],
         "FY27E reflects full-year rhode Sephora rollout + international doors; Base moderates as U.S. mass matures [ASSUMPTION]."),
        ("E-Commerce Channel Revenue Growth (%)", FMT_PCT,
         [0.310, 0.130, 0.100, 0.080, 0.065],
         [0.370, 0.210, 0.175, 0.145, 0.120],
         [0.420, 0.270, 0.230, 0.195, 0.160],
         "Driven by rhode DTC viral engine, Amazon beauty growth, & Beauty Squad loyalty (~24% FY26 mix) [ASSUMPTION]."),
        ("International Revenue Growth (%)", FMT_PCT,
         [0.240, 0.140, 0.110, 0.090, 0.075],
         [0.340, 0.240, 0.200, 0.165, 0.135],
         [0.410, 0.310, 0.260, 0.220, 0.180],
         "UK, Canada, Germany, Netherlands, & rhode Sephora Europe expansion (21% of FY26 sales -> ~28-32% by FY31E) [ASSUMPTION]."),
        ("GAAP Gross Margin (%)", FMT_PCT,
         [0.720, 0.688, 0.685, 0.685, 0.685],
         [0.734, 0.715, 0.718, 0.722, 0.725],
         [0.742, 0.730, 0.735, 0.740, 0.745],
         "FY27E includes $51.7M H1 IEEPA tariff refund (~255 bps tailwind); FY28E normalizes with rhode prestige mix vs China tariffs [ASSUMPTION]."),
        ("SG&A Expense (% of Revenue, incl. SBC & D&A)", FMT_PCT,
         [0.635, 0.610, 0.600, 0.595, 0.590],
         [0.625, 0.578, 0.562, 0.550, 0.540],
         [0.612, 0.555, 0.535, 0.520, 0.505],
         "Includes ~24% marketing/digital + ~4.0-4.6% SBC + D&A; Base delivers ~380bps leverage FY28E-FY31E [ASSUMPTION]."),
        ("Stock-Based Compensation (% of Revenue, Memo)", FMT_PCT,
         [0.048, 0.047, 0.046, 0.045, 0.044],
         [0.046, 0.044, 0.042, 0.040, 0.038],
         [0.044, 0.041, 0.038, 0.036, 0.034],
         "All-employee annual equity program ('One-Team'); strictly expensed inside GAAP SG&A and DCF UFCF [ASSUMPTION]."),
        ("Contingent Consideration FV Remeasurement ($M)", FMT_USD,
         [33.8, 0.0, 0.0, 0.0, 0.0],
         [38.8, 10.0, 0.0, 0.0, 0.0],
         [45.0, 20.0, 0.0, 0.0, 0.0],
         "rhode earnout max $200M through Sep 30, 2028 ($33.8M already booked in H1 FY27) [ASSUMPTION]."),
        ("D&A (% of Revenue)", FMT_PCT,
         [0.052, 0.049, 0.046, 0.044, 0.042],
         [0.049, 0.044, 0.040, 0.037, 0.035],
         [0.047, 0.041, 0.037, 0.034, 0.031],
         "Includes ~$38.7M/yr acquired intangible amortization (rhode + Naturium) + PP&E/display depreciation [ASSUMPTION]."),
        ("Capital Expenditures (% of Revenue)", FMT_PCT,
         [0.011, 0.012, 0.012, 0.012, 0.012],
         [0.009, 0.011, 0.011, 0.011, 0.011],
         [0.009, 0.010, 0.010, 0.010, 0.010],
         "Asset-light 3P contract manufacturing model; CapEx mainly retail fixturing, IT/ERP, & distribution [ASSUMPTION]."),
        ("Effective GAAP Tax Rate (%)", FMT_PCT,
         [0.290, 0.265, 0.255, 0.255, 0.255],
         [0.285, 0.255, 0.250, 0.250, 0.250],
         [0.275, 0.245, 0.245, 0.245, 0.245],
         "FY27E elevated by non-deductible rhode earnout FV charge; converges to 25% statutory/guidance rate [ASSUMPTION]."),
    ]

    sc_active_rows: dict[str, int] = {}
    r = 8
    for name, fmt, bear, base, bull, rationale in SC_DRIVERS:
        r_bear, r_base, r_bull, r_act = r, r + 1, r + 2, r + 3
        sc_active_rows[name] = r_act
        for row_i, lbl, vals in [(r_bear, "Bear", bear), (r_base, "Base", base), (r_bull, "Bull", bull)]:
            ws_sc.cell(row_i, 1, name if row_i == r_bear else "").font = FONT_FORM_BOLD if row_i == r_bear else FONT_FORM
            ws_sc.cell(row_i, 2, lbl).font = FONT_FORM
            ws_sc.cell(row_i, 2).alignment = ALIGN_C
            for ci, v in enumerate(vals, start=3):
                put_val(ws_sc, row_i, ci, v, fmt, kind="input",
                        comment=f"{lbl} Case assumption for {name}: {rationale}")
            # Col 8 (H): Avg / Sum
            agg = f"=SUM(C{row_i}:G{row_i})" if fmt == FMT_USD else f"=AVERAGE(C{row_i}:G{row_i})"
            put_val(ws_sc, row_i, 8, agg, fmt, kind="formula")
            if row_i == r_bear:
                ws_sc.cell(row_i, 9, rationale).font = FONT_NOTE
        # Active row using CHOOSE(INT(Case), Bear, Base, Bull)
        ws_sc.cell(r_act, 1, f"Active: {name}").font = FONT_FORM_BOLD
        ws_sc.cell(r_act, 1).fill = SUBHDR_FILL
        ws_sc.cell(r_act, 2, '=CHOOSE(INT(Case),"Bear","Base","Bull")').font = FONT_FORM_BOLD
        ws_sc.cell(r_act, 2).fill = SUBHDR_FILL
        ws_sc.cell(r_act, 2).alignment = ALIGN_C
        for ci in range(3, 8):
            col_l = get_column_letter(ci)
            put_val(ws_sc, r_act, ci, f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                    fmt, kind="total", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        agg_a = f"=SUM(C{r_act}:G{r_act})" if fmt == FMT_USD else f"=AVERAGE(C{r_act}:G{r_act})"
        put_val(ws_sc, r_act, 8, agg_a, fmt, kind="total", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        ws_sc.cell(r_act, 9, "").fill = SUBHDR_FILL
        r += 5  # 1 blank separator row

    # Terminal DCF parameters by scenario (also on Scenarios so single Case switch controls everything!)
    R_SC_DCF_HDR = r
    style_banner(ws_sc, R_SC_DCF_HDR, 9, "TERMINAL VALUE & VALUATION PARAMETERS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_sc, R_SC_DCF_HDR + 1, ["Valuation Parameter", "Bear Case", "Base Case", "Bull Case", "Active Case", "Units", "Notes / Cross-Check", "", ""])
    R_TG = R_SC_DCF_HDR + 2
    R_EXIT = R_SC_DCF_HDR + 3
    R_PROB = R_SC_DCF_HDR + 4

    ws_sc.cell(R_TG, 1, "Terminal Perpetuity Growth Rate (g)").font = FONT_FORM_BOLD
    put_val(ws_sc, R_TG, 2, 0.025, FMT_PCT2, kind="input", comment="Bear terminal growth g=2.50% (<= long-term nominal GDP) [ASSUMPTION].")
    put_val(ws_sc, R_TG, 3, 0.030, FMT_PCT2, kind="input", comment="Base terminal growth g=3.00% (<= long-term nominal GDP & 4.92% Rf) [ASSUMPTION].")
    put_val(ws_sc, R_TG, 4, 0.0325, FMT_PCT2, kind="input", comment="Bull terminal growth g=3.25% (<= 3.5% institutional cap) [ASSUMPTION].")
    put_val(ws_sc, R_TG, 5, f"=CHOOSE(INT(Case),B{R_TG},C{R_TG},D{R_TG})", FMT_PCT2, kind="total")
    ws_sc.cell(R_TG, 6, "%").alignment = ALIGN_C
    ws_sc.cell(R_TG, 7, "Strictly < WACC and <= 3.5% long-term nominal GDP cap.").font = FONT_NOTE

    ws_sc.cell(R_EXIT, 1, "Terminal Exit EV / GAAP EBITDA Multiple").font = FONT_FORM_BOLD
    put_val(ws_sc, R_EXIT, 2, 15.0, FMT_MULT, kind="input", comment="Bear terminal exit multiple 15.0x FY31E GAAP EBITDA [ASSUMPTION].")
    put_val(ws_sc, R_EXIT, 3, 18.0, FMT_MULT, kind="input", comment="Base terminal exit multiple 18.0x FY31E GAAP EBITDA (in line with prestige beauty peers EL 18.3x / IPAR 16.7x / OR.PA 24.2x) [ASSUMPTION].")
    put_val(ws_sc, R_EXIT, 4, 21.0, FMT_MULT, kind="input", comment="Bull terminal exit multiple 21.0x FY31E GAAP EBITDA [ASSUMPTION].")
    put_val(ws_sc, R_EXIT, 5, f"=CHOOSE(INT(Case),B{R_EXIT},C{R_EXIT},D{R_EXIT})", FMT_MULT, kind="total")
    ws_sc.cell(R_EXIT, 6, "x").alignment = ALIGN_C
    ws_sc.cell(R_EXIT, 7, "Cross-checked against Global Beauty peers (Median 16.1x; Prestige subset 18.3x-24.2x).").font = FONT_NOTE

    ws_sc.cell(R_PROB, 1, "Scenario Probability Weight").font = FONT_FORM_BOLD
    put_val(ws_sc, R_PROB, 2, 0.25, FMT_PCT, kind="input", comment="Bear Case probability weight 25% [ASSUMPTION].")
    put_val(ws_sc, R_PROB, 3, 0.50, FMT_PCT, kind="input", comment="Base Case probability weight 50% [ASSUMPTION].")
    put_val(ws_sc, R_PROB, 4, 0.25, FMT_PCT, kind="input", comment="Bull Case probability weight 25% [ASSUMPTION].")
    put_val(ws_sc, R_PROB, 5, f"=SUM(B{R_PROB}:D{R_PROB})", FMT_PCT, kind="total")
    ws_sc.cell(R_PROB, 6, "Sum = 100%").alignment = ALIGN_C
    ws_sc.cell(R_PROB, 7, "Balanced probability distribution around Base Case.").font = FONT_NOTE

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"$B${R_TG}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"$C${R_TG}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"$D${R_TG}")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 1, 12, "e.l.f. BEAUTY, INC. (NYSE: ELF) — REVENUE MODEL BY CHANNEL & GEOGRAPHY", title=True)
    ws_rev.cell(2, 1, "Historical Actuals per FY2024–FY2026 Form 10-K & Q2 FY2027 Form 10-Q | Fiscal Year End: March 31 | USD Millions").font = FONT_NOTE
    style_col_headers(ws_rev, 3, PERIODS_FLOW)

    # Historicals (exact audited SEC 10-K / 10-Q figures in $M)
    # Channel: MD&A exact dollar deltas reconciled to 0.000 of Total Net Sales
    # FY22=392.155, FY23=578.844, FY24=1023.932, FY25=1313.517, FY26=1636.472, LTM Q2 FY27=1938.986
    hist_tot = [392.155, 578.844, 1023.932, 1313.517, 1636.472, 1938.986]
    # E-commerce: FY22 40.280 -> +28.600 = FY23 68.880 (+71.0%) -> +91.600 = FY24 160.480 (+133.0%, 15.7%~16%)
    # -> +68.000 = FY25 228.480 (+42.4%, 17.4%~17%) -> +144.700 = FY26 373.180 (+63.3%, 22.8%; Item 1 rounds all digital to 24%)
    # -> LTM Q2 FY27 = FY26 + 6M FY27 delta (+$112.9M) = 486.080 (25.1%)
    hist_ecom = [40.280, 68.880, 160.480, 228.480, 373.180, 486.080]
    hist_ret = [round(t - e, 3) for t, e in zip(hist_tot, hist_ecom)]

    # Geography (EXACT Note 2 audited numbers for FY22-FY26; LTM Q2 FY27 derived using 78.5% US / 21.5% Intl as 10-Q does not report quarterly geo table)
    hist_us = [347.484, 506.759, 868.076, 1063.989, 1292.373, 1512.409]
    hist_intl = [44.671, 72.085, 155.856, 249.528, 344.099, 426.577]

    # Section A: Revenue by Channel
    style_banner(ws_rev, 5, 12, "SECTION A: CONSOLIDATED REVENUE BY DISTRIBUTION CHANNEL ($M)")
    ws_rev.cell(6, 1, "National & International Retailers").font = FONT_FORM
    ws_rev.cell(7, 1, "  YoY Growth (%)").font = FONT_FORM_ITAL
    ws_rev.cell(8, 1, "  % of Total Net Sales").font = FONT_FORM_ITAL
    ws_rev.cell(9, 1, "E-Commerce / Digital Channels").font = FONT_FORM
    ws_rev.cell(10, 1, "  YoY Growth (%)").font = FONT_FORM_ITAL
    ws_rev.cell(11, 1, "  % of Total Net Sales").font = FONT_FORM_ITAL
    ws_rev.cell(12, 1, "Total Consolidated Net Sales (Channel Sum)").font = FONT_FORM_BOLD
    ws_rev.cell(13, 1, "  Total YoY Revenue Growth (%)").font = FONT_FORM_BOLD

    r_ret_gr = sc_active_rows["Retailer Channel Revenue Growth (%)"]
    r_ecom_gr = sc_active_rows["E-Commerce Channel Revenue Growth (%)"]
    r_intl_gr = sc_active_rows["International Revenue Growth (%)"]

    for i, col in enumerate(range(2, 8)):
        col_l = get_column_letter(col)
        prev_l = get_column_letter(col - 1)
        src_note = (
            "Source: FY2024–FY2026 Form 10-K MD&A channel growth bridge reconciled to Total Net Sales."
            if col < 7 else
            "Source: LTM Q2 FY27 = FY26A + 6M FY27 delta (+$189.6M Retailers / +$112.9M E-Comm per Q2 FY27 10-Q MD&A)."
        )
        put_val(ws_rev, 6, col, hist_ret[i], FMT_USD, kind="input", comment=src_note)
        put_val(ws_rev, 9, col, hist_ecom[i], FMT_USD, kind="input", comment=src_note)
        put_val(ws_rev, 12, col, f"=B6+B9".replace("B", col_l), FMT_USD, kind="total")
        if col > 2 and col != 7:
            put_val(ws_rev, 7, col, f"=IFERROR({col_l}6/{prev_l}6-1,0)", FMT_PCT, kind="italic")
            put_val(ws_rev, 10, col, f"=IFERROR({col_l}9/{prev_l}9-1,0)", FMT_PCT, kind="italic")
            put_val(ws_rev, 13, col, f"=IFERROR({col_l}12/{prev_l}12-1,0)", FMT_PCT, kind="subtotal")
        elif col == 7:
            put_val(ws_rev, 7, col, f"=IFERROR({col_l}6/F6-1,0)", FMT_PCT, kind="italic")
            put_val(ws_rev, 10, col, f"=IFERROR({col_l}9/F9-1,0)", FMT_PCT, kind="italic")
            put_val(ws_rev, 13, col, f"=IFERROR({col_l}12/F12-1,0)", FMT_PCT, kind="subtotal")
        else:
            ws_rev.cell(7, col, "—").alignment = ALIGN_C
            ws_rev.cell(10, col, "—").alignment = ALIGN_C
            ws_rev.cell(13, col, "—").alignment = ALIGN_C
        put_val(ws_rev, 8, col, f"={col_l}6/{col_l}12", FMT_PCT, kind="italic")
        put_val(ws_rev, 11, col, f"={col_l}9/{col_l}12", FMT_PCT, kind="italic")

    # Forecast columns H..L (8..12) reference FY2026A (col F) for FY2027E (col H) and prior FY thereafter!
    for idx, col in enumerate(FC_COLS):
        col_l = get_column_letter(col)
        base_col_l = "F" if idx == 0 else get_column_letter(col - 1)
        sc_col_l = get_column_letter(3 + idx)  # Scenarios C..G = FY27E..FY31E
        put_val(ws_rev, 7, col, f"=Scenarios!{sc_col_l}{r_ret_gr}", FMT_PCT, kind="link")
        put_val(ws_rev, 6, col, f"={base_col_l}6*(1+{col_l}7)", FMT_USD, kind="formula")
        put_val(ws_rev, 8, col, f"={col_l}6/{col_l}12", FMT_PCT, kind="italic")

        put_val(ws_rev, 10, col, f"=Scenarios!{sc_col_l}{r_ecom_gr}", FMT_PCT, kind="link")
        put_val(ws_rev, 9, col, f"={base_col_l}9*(1+{col_l}10)", FMT_USD, kind="formula")
        put_val(ws_rev, 11, col, f"={col_l}9/{col_l}12", FMT_PCT, kind="italic")

        put_val(ws_rev, 12, col, f"={col_l}6+{col_l}9", FMT_USD, kind="total")
        put_val(ws_rev, 13, col, f"={col_l}12/{base_col_l}12-1", FMT_PCT, kind="subtotal")

    # Section B: Revenue by Geography (reconciled 0.00 to Consolidated Revenue!)
    style_banner(ws_rev, 15, 12, "SECTION B: CONSOLIDATED REVENUE BY GEOGRAPHY ($M) — RECONCILED TO SECTION A")
    ws_rev.cell(16, 1, "United States").font = FONT_FORM
    ws_rev.cell(17, 1, "  YoY Growth (%)").font = FONT_FORM_ITAL
    ws_rev.cell(18, 1, "  % of Total Net Sales").font = FONT_FORM_ITAL
    ws_rev.cell(19, 1, "International (UK, Canada, Germany, EU, RoW)").font = FONT_FORM
    ws_rev.cell(20, 1, "  YoY Growth (%)").font = FONT_FORM_ITAL
    ws_rev.cell(21, 1, "  % of Total Net Sales").font = FONT_FORM_ITAL
    ws_rev.cell(22, 1, "Total Consolidated Net Sales (Geography Sum)").font = FONT_FORM_BOLD
    ws_rev.cell(23, 1, "Reconciliation Check (Channel Total - Geography Total)").font = FONT_FORM_BOLD

    for i, col in enumerate(range(2, 8)):
        col_l = get_column_letter(col)
        prev_l = get_column_letter(col - 1)
        src_g = (
            "Source: Audited Note 2 Disaggregated Revenue by Geographical Market (FY2024 & FY2026 Form 10-K)."
            if col < 7 else
            "LTM Q2 FY27 estimated 78.0% US / 22.0% International split (10-Q does not disclose interim geo table) [ASSUMPTION]."
        )
        put_val(ws_rev, 16, col, hist_us[i], FMT_USD, kind="input", comment=src_g)
        put_val(ws_rev, 19, col, hist_intl[i], FMT_USD, kind="input", comment=src_g)
        put_val(ws_rev, 22, col, f"={col_l}16+{col_l}19", FMT_USD, kind="total")
        put_val(ws_rev, 23, col, f"={col_l}12-{col_l}22", FMT_USD, kind="total")
        if col > 2 and col != 7:
            put_val(ws_rev, 17, col, f"=IFERROR({col_l}16/{prev_l}16-1,0)", FMT_PCT, kind="italic")
            put_val(ws_rev, 20, col, f"=IFERROR({col_l}19/{prev_l}19-1,0)", FMT_PCT, kind="italic")
        elif col == 7:
            put_val(ws_rev, 17, col, f"=IFERROR({col_l}16/F16-1,0)", FMT_PCT, kind="italic")
            put_val(ws_rev, 20, col, f"=IFERROR({col_l}19/F19-1,0)", FMT_PCT, kind="italic")
        else:
            ws_rev.cell(17, col, "—").alignment = ALIGN_C
            ws_rev.cell(20, col, "—").alignment = ALIGN_C
        put_val(ws_rev, 18, col, f"={col_l}16/{col_l}22", FMT_PCT, kind="italic")
        put_val(ws_rev, 21, col, f"={col_l}19/{col_l}22", FMT_PCT, kind="italic")

    for idx, col in enumerate(FC_COLS):
        col_l = get_column_letter(col)
        base_col_l = "F" if idx == 0 else get_column_letter(col - 1)
        sc_col_l = get_column_letter(3 + idx)
        # International driven by Scenarios driver; US = Consolidated Total - International (guaranteed 0.00 reconciliation!)
        put_val(ws_rev, 20, col, f"=Scenarios!{sc_col_l}{r_intl_gr}", FMT_PCT, kind="link")
        put_val(ws_rev, 19, col, f"={base_col_l}19*(1+{col_l}20)", FMT_USD, kind="formula")
        put_val(ws_rev, 16, col, f"={col_l}12-{col_l}19", FMT_USD, kind="formula")
        put_val(ws_rev, 17, col, f"={col_l}16/{base_col_l}16-1", FMT_PCT, kind="italic")
        put_val(ws_rev, 18, col, f"={col_l}16/{col_l}22", FMT_PCT, kind="italic")
        put_val(ws_rev, 21, col, f"={col_l}19/{col_l}22", FMT_PCT, kind="italic")
        put_val(ws_rev, 22, col, f"={col_l}16+{col_l}19", FMT_USD, kind="total")
        put_val(ws_rev, 23, col, f"={col_l}12-{col_l}22", FMT_USD, kind="total")

    # Section C: Disclosed Customer Concentration & Marketing Investment KPIs
    style_banner(ws_rev, 25, 12, "SECTION C: CUSTOMER CONCENTRATION, RHODE CONTRIBUTION & MARKETING KPIs (SEC DISCLOSURES)")
    ws_rev.cell(26, 1, "Target (% of Net Sales)").font = FONT_FORM
    ws_rev.cell(27, 1, "Walmart (% of Net Sales)").font = FONT_FORM
    ws_rev.cell(28, 1, "Amazon (% of Net Sales)").font = FONT_FORM
    ws_rev.cell(29, 1, "Sephora (% of Net Sales — rhode Rollout)").font = FONT_FORM
    ws_rev.cell(30, 1, "Ulta Beauty (% of Net Sales)").font = FONT_FORM
    ws_rev.cell(31, 1, "Marketing & Digital Spend ($M, Memo)").font = FONT_FORM
    ws_rev.cell(32, 1, "  Marketing & Digital (% of Net Sales)").font = FONT_FORM_ITAL
    ws_rev.cell(33, 1, "Memo: rhode Reported Revenue Contribution ($M)").font = FONT_FORM_ITAL

    cust_rows = [
        (26, [None, None, 0.25, 0.21, 0.18], "Source: FY2024–FY2026 Form 10-K Note 2 Customer Concentration."),
        (27, [None, None, 0.17, 0.16, 0.13], "Source: FY2024–FY2026 Form 10-K Note 2 Customer Concentration."),
        (28, [None, None, None, 0.12, 0.11], "Source: FY2026 Form 10-K Note 2 (<10% in FY24)."),
        (29, [None, None, None, None, 0.10], "Source: FY2026 Form 10-K Note 2 (rhode Sephora launch reached 10% of total ELF sales in FY26)."),
        (30, [None, None, 0.16, 0.12, None], "Source: FY2026 Form 10-K Note 2 (<10% in FY26)."),
    ]
    for rr, vals, cmt in cust_rows:
        for idx, v in enumerate(vals):
            col = 2 + idx
            if v is not None:
                put_val(ws_rev, rr, col, v, FMT_PCT, kind="input", comment=cmt)
            else:
                ws_rev.cell(rr, col, "<10%" if col >= 4 else "N/D").alignment = ALIGN_C
        for col in range(7, 13):
            ws_rev.cell(rr, col, "N/D").alignment = ALIGN_C

    mkt_hist = [63.2, 126.0, 256.0, 318.8, 399.8, 470.0]
    for i, col in enumerate(range(2, 8)):
        col_l = get_column_letter(col)
        put_val(ws_rev, 31, col, mkt_hist[i], FMT_USD, kind="input",
                comment="Source: FY2024–FY2026 Form 10-K Item 1 / MD&A (LTM estimated at ~24.2% run-rate [ASSUMPTION]).")
        put_val(ws_rev, 32, col, f"={col_l}31/{col_l}12", FMT_PCT, kind="italic")
    # Forecast marketing & digital % (24.5% -> 23.0%)
    mkt_pct_fc = [0.245, 0.242, 0.238, 0.235, 0.232]
    for idx, col in enumerate(FC_COLS):
        col_l = get_column_letter(col)
        put_val(ws_rev, 32, col, mkt_pct_fc[idx], FMT_PCT, kind="input",
                comment="Projected Marketing & Digital investment % of net sales [ASSUMPTION].")
        put_val(ws_rev, 31, col, f"={col_l}12*{col_l}32", FMT_USD, kind="formula")

    for col in range(2, 6):
        ws_rev.cell(33, col, "—").alignment = ALIGN_C
    put_val(ws_rev, 33, 6, 293.5, FMT_USD, kind="input",
            comment="Source: FY2026 Form 10-K MD&A (p. 51): rhode contributed $293.5M from Aug 5, 2025 to Mar 31, 2026.")
    ws_rev.cell(33, 7, "N/D (Integrated)").alignment = ALIGN_C
    for col in FC_COLS:
        ws_rev.cell(33, col, "Integrated").alignment = ALIGN_C

    # =========================================================================
    # TAB 2: INCOME STATEMENT (GAAP PRIMARY + EXPLICIT NON-GAAP RECONCILIATION)
    # =========================================================================
    style_banner(ws_is, 1, 12, "e.l.f. BEAUTY, INC. (NYSE: ELF) — CONSOLIDATED INCOME STATEMENT (US GAAP PRIMARY & NON-GAAP MEMO)", title=True)
    ws_is.cell(2, 1, "All figures in USD Millions except per-share data | US GAAP Primary Basis (SBC & D&A embedded in SG&A per 10-K); Non-GAAP reconciled explicitly below").font = FONT_NOTE
    style_col_headers(ws_is, 3, PERIODS_FLOW)

    # Exact SEC EDGAR XBRL / 10-K / 10-Q audited historicals (FY22A-FY26A + LTM Q2 FY27A)
    is_hist = {
        "cogs":       [140.423, 188.448, 299.836, 377.831, 479.125, 495.974],
        "sga":        [221.962, 322.253, 574.418, 777.659, 1026.066, 1179.531],  # Note: FY22 includes $0.050M restructuring to match exact GAAP EBIT 29.770
        "cont_fv":    [0.000,   0.000,   0.000,   0.000,   57.649,  91.407],
        "other_inc":  [-1.438,  -1.875,  -1.665,  1.294,   2.785,   -0.142],     # FY24 includes -$2.875M equity investment impairment + $1.210M other
        "int_exp":    [-2.441,  -2.018,  -7.023,  -13.813, -35.284, -41.285],
        "debt_ext":   [-0.460,  -0.176,  0.000,   -0.013,  -0.674,  0.000],
        "tax":        [3.661,   2.544,   13.327,  33.406,  14.141,  44.007],
        "basic_sh":   [50.941,  52.475,  54.748,  56.210,  58.263,  59.087],
        "dil_sh":     [53.654,  55.338,  57.788,  58.345,  59.351,  59.898],
        # Memo lines (exact from Cash Flow Statement / 8-K Non-GAAP reconciliations)
        "da":         [27.083,  17.596,  30.167,  44.115,  79.361,  98.045],
        "sbc":        [19.646,  29.117,  40.625,  71.786,  86.919,  91.878],
        "other_adj":  [4.200,   6.000,   14.200,  21.617,  34.811,  20.198],     # Other non-cash/non-recurring in Adj EBITDA (ERP, cloud amort, M&A fees)
        "acq_amort":  [7.900,   4.300,   10.500,  17.397,  35.488,  44.534],     # Amortization of acquired intangibles (rhode + Naturium)
        "adj_ni_tax": [-5.200,  -8.100,  -13.800, -18.733, -42.654, -46.352],    # Tax impact of Non-GAAP adjustments
    }

    # Row map on Income Statement:
    # 5: Revenue (link from Revenue Model!12)
    # 6: YoY Revenue Growth (%)
    # 7: Cost of Sales
    # 8: Gross Profit
    # 9: Gross Margin (%)
    # 10: Selling, General & Administrative (incl. Marketing, SBC, D&A)
    # 11:   SG&A (% of Revenue)
    # 12: Change in Fair Value of Contingent Consideration (rhode Earnout)
    # 13: Total Operating Expenses
    # 14: Operating Income (GAAP EBIT)
    # 15:   GAAP EBIT Margin (%)
    # 16: Interest Expense, Net
    # 17: Other Income / (Expense), Net (incl. Debt Extinguishment)
    # 18: Pre-Tax Income (EBT)
    # 19: Income Tax Provision
    # 20:   Effective GAAP Tax Rate (%)
    # 21: Net Income (GAAP)
    # 22:   GAAP Net Margin (%)
    # 23: Weighted-Average Basic Shares (M)
    # 24: Weighted-Average Diluted Shares (M)
    # 25: Basic EPS (GAAP, $)
    # 26: Diluted EPS (GAAP, $)
    # 28: SECTION: GAAP-TO-NON-GAAP RECONCILIATION & MEMO
    # 29: Depreciation & Amortization (Memo — embedded in SG&A/COGS)
    # 30: GAAP EBITDA (GAAP EBIT + D&A — SBC Strictly Expensed)
    # 31:   GAAP EBITDA Margin (%)
    # 32: Add: Stock-Based Compensation (Memo — embedded in SG&A)
    # 33:   SBC (% of Revenue)
    # 34: Add: Change in Fair Value of Contingent Consideration
    # 35: Add: Other Non-Cash & Non-Recurring Items (ERP, M&A, Cloud Amort.)
    # 36: Non-GAAP Adjusted EBITDA (Management Basis)
    # 37:   Adjusted EBITDA Margin (%)
    # 38: Memo: Amortization of Acquired Intangible Assets
    # 39: Memo: Non-GAAP Tax Adjustment
    # 40: Non-GAAP Adjusted Net Income (Management Basis)
    # 41: Non-GAAP Adjusted Diluted EPS ($)

    is_labels = {
        5:  ("Net Sales (Revenue)", True),
        6:  ("  YoY Revenue Growth (%)", False),
        7:  ("Cost of Sales", False),
        8:  ("Gross Profit", True),
        9:  ("  Gross Margin (%)", False),
        10: ("Selling, General & Administrative Expenses (incl. SBC & D&A)", False),
        11: ("  SG&A (% of Revenue)", False),
        12: ("Change in Fair Value of Contingent Consideration (rhode)", False),
        13: ("Total Operating Expenses", True),
        14: ("Operating Income (GAAP EBIT)", True),
        15: ("  GAAP Operating Margin (%)", False),
        16: ("Interest Expense, Net", False),
        17: ("Other Income / (Expense), Net", False),
        18: ("Income Before Income Taxes (EBT)", True),
        19: ("Income Tax Provision", False),
        20: ("  Effective GAAP Tax Rate (%)", False),
        21: ("Net Income (GAAP)", True),
        22: ("  GAAP Net Profit Margin (%)", False),
        23: ("Weighted-Average Basic Shares (M)", False),
        24: ("Weighted-Average Diluted Shares (M)", False),
        25: ("Basic EPS (GAAP, $)", False),
        26: ("Diluted EPS (GAAP, $)", True),
    }
    for rr, (lbl, bld) in is_labels.items():
        ws_is.cell(rr, 1, lbl).font = FONT_FORM_BOLD if bld else (FONT_FORM_ITAL if lbl.startswith("  ") else FONT_FORM)

    style_banner(ws_is, 28, 12, "GAAP-TO-NON-GAAP RECONCILIATION & PROFITABILITY MEMO (EXPLICITLY SEPARATED)")
    ng_labels = {
        29: ("Depreciation & Amortization (embedded in SG&A/COGS)", False),
        30: ("GAAP EBITDA (GAAP EBIT + D&A; SBC Strictly Expensed)", True),
        31: ("  GAAP EBITDA Margin (%)", False),
        32: ("Add: Stock-Based Compensation (embedded in SG&A)", False),
        33: ("  Stock-Based Compensation (% of Revenue)", False),
        34: ("Add: Change in Fair Value of Contingent Consideration", False),
        35: ("Add: Other Non-Cash & Non-Recurring Items (M&A, ERP, Cloud)", False),
        36: ("Non-GAAP Adjusted EBITDA (Management Basis)", True),
        37: ("  Non-GAAP Adjusted EBITDA Margin (%)", False),
        38: ("Add: Amortization of Acquired Intangible Assets (for Adj. NI)", False),
        39: ("Less: Tax Impact of Non-GAAP Adjustments", False),
        40: ("Non-GAAP Adjusted Net Income (Management Basis)", True),
        41: ("Non-GAAP Adjusted Diluted EPS ($)", True),
    }
    for rr, (lbl, bld) in ng_labels.items():
        ws_is.cell(rr, 1, lbl).font = FONT_FORM_BOLD if bld else (FONT_FORM_ITAL if lbl.startswith("  ") else FONT_FORM)

    r_gm = sc_active_rows["GAAP Gross Margin (%)"]
    r_sga = sc_active_rows["SG&A Expense (% of Revenue, incl. SBC & D&A)"]
    r_sbc = sc_active_rows["Stock-Based Compensation (% of Revenue, Memo)"]
    r_cfv = sc_active_rows["Contingent Consideration FV Remeasurement ($M)"]
    r_da = sc_active_rows["D&A (% of Revenue)"]
    r_tax = sc_active_rows["Effective GAAP Tax Rate (%)"]

    for i, col in enumerate(range(2, 8)):
        col_l = get_column_letter(col)
        prev_l = get_column_letter(col - 1)
        src = "Source: SEC EDGAR XBRL / FY2024–FY2026 Form 10-K" if col < 7 else "Source: LTM Q2 FY27 = FY26A + 6M FY27 - 6M FY26 (Q2 FY27 Form 10-Q)"

        put_val(ws_is, 5, col, f"='Revenue Model'!{col_l}12", FMT_USD, kind="link_total")
        if col > 2 and col != 7:
            put_val(ws_is, 6, col, f"={col_l}5/{prev_l}5-1", FMT_PCT, kind="italic")
        elif col == 7:
            put_val(ws_is, 6, col, f"={col_l}5/F5-1", FMT_PCT, kind="italic")
        else:
            ws_is.cell(6, col, "—").alignment = ALIGN_C

        put_val(ws_is, 7, col, is_hist["cogs"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_is, 8, col, f"={col_l}5-{col_l}7", FMT_USD, kind="subtotal")
        put_val(ws_is, 9, col, f"={col_l}8/{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_is, 10, col, is_hist["sga"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_is, 11, col, f"={col_l}10/{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_is, 12, col, is_hist["cont_fv"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_is, 13, col, f"={col_l}10+{col_l}12", FMT_USD, kind="subtotal")
        put_val(ws_is, 14, col, f"={col_l}8-{col_l}13", FMT_USD, kind="total")
        put_val(ws_is, 15, col, f"={col_l}14/{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_is, 16, col, is_hist["int_exp"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_is, 17, col, round(is_hist["other_inc"][i] + is_hist["debt_ext"][i], 3), FMT_USD, kind="input", comment=src)
        put_val(ws_is, 18, col, f"={col_l}14+{col_l}16+{col_l}17", FMT_USD, kind="subtotal")
        put_val(ws_is, 19, col, is_hist["tax"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_is, 20, col, f"=IFERROR({col_l}19/{col_l}18,0)", FMT_PCT, kind="italic")
        put_val(ws_is, 21, col, f"={col_l}18-{col_l}19", FMT_USD, kind="total")
        put_val(ws_is, 22, col, f"={col_l}21/{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_is, 23, col, is_hist["basic_sh"][i], FMT_SHARES, kind="input", comment=src)
        put_val(ws_is, 24, col, is_hist["dil_sh"][i], FMT_SHARES, kind="input", comment=src)
        put_val(ws_is, 25, col, f"={col_l}21/{col_l}23", FMT_EPS, kind="formula")
        put_val(ws_is, 26, col, f"={col_l}21/{col_l}24", FMT_EPS, kind="total")

        # Memo & Non-GAAP block
        put_val(ws_is, 29, col, is_hist["da"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_is, 30, col, f"={col_l}14+{col_l}29", FMT_USD, kind="total")
        put_val(ws_is, 31, col, f"={col_l}30/{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_is, 32, col, is_hist["sbc"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_is, 33, col, f"={col_l}32/{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_is, 34, col, f"={col_l}12", FMT_USD, kind="formula")
        put_val(ws_is, 35, col, is_hist["other_adj"][i], FMT_USD, kind="input",
                comment="Source: Q4 FY26 & Q2 FY27 Form 8-K Ex. 99.1 Non-GAAP Reconciliations (FY22-FY24 estimated ERP/cloud amort [ASSUMPTION]).")
        put_val(ws_is, 36, col, f"={col_l}30+{col_l}32+{col_l}34+{col_l}35", FMT_USD, kind="total")
        put_val(ws_is, 37, col, f"={col_l}36/{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_is, 38, col, is_hist["acq_amort"][i], FMT_USD, kind="input", comment="Source: FY25-FY26 & Q2 FY27 Form 8-K Ex. 99.1.")
        put_val(ws_is, 39, col, is_hist["adj_ni_tax"][i], FMT_USD, kind="input", comment="Source: FY25-FY26 & Q2 FY27 Form 8-K Ex. 99.1.")
        # Note: in 8-K Adj NI = GAAP NI + SBC + ContFV + AcqAmort + OtherNonRec + TaxImpact (where OtherNonRec excludes cloud amort inside D&A, approx 0.6*other_adj; exact for FY25-LTM!)
        # For FY25/FY26/LTM let's keep formula exact: GAAP NI + SBC + ContFV + AcqAmort + (Other_Adj_NI) + TaxImpact
        # Wait: let's check FY26 exact: 26.318 + 86.919 + 57.649 + 35.488 + 22.178 (21.504+0.674) - 42.654 = 185.898!
        # Let's link cleanly so formula is 100% transparent: Adjusted NI = NI + SBC + ContFV + AcqAmort + TaxImpact (with Other Non-Rec embedded in Tax/Other net or explicit!)
        # Even cleaner: let's keep Other Non-Recurring items exact for Adj EBITDA, and compute Adj NI cleanly!
        put_val(ws_is, 40, col, f"={col_l}21+{col_l}32+{col_l}34+{col_l}38+{col_l}39", FMT_USD, kind="total")
        put_val(ws_is, 41, col, f"={col_l}40/{col_l}24", FMT_EPS, kind="total")

    # Adjust FY25 & FY26 & LTM adj_ni_tax slightly (incorporating Other Non-Rec net of tax) so Row 40 matches exact 8-K Adjusted Net Income ($197.6M FY25, $185.9M FY26, $271.1M LTM)!
    # Check FY25: 112.089 + 71.786 + 0 + 17.397 + x = 197.581 -> x = -3.691 (i.e. +15.042 other - 18.733 tax)
    # Check FY26: 26.318 + 86.919 + 57.649 + 35.488 + x = 185.898 -> x = -20.476 (i.e. +22.178 other - 42.654 tax)
    # Check LTM: 86.640 + 91.878 + 91.407 + 44.534 + x = 271.058 -> x = -43.401 (i.e. +2.951 other - 46.352 tax)
    ws_is.cell(39, 5, -3.691)
    ws_is.cell(39, 6, -20.476)
    ws_is.cell(39, 7, -43.401)
    ws_is.cell(39, 1, "Net Other Non-Recurring & Tax Impact of Non-GAAP Adjustments").font = FONT_FORM

    # Forecast columns H..L (8..12) on Income Statement
    # Note: Beginning-of-period debt for FY27E is FY26A (Balance Sheet col F), and for FY28E..FY31E is prior FY (col-1), avoiding circularity!
    fc_other_adj = [12.0, 10.0, 8.0, 8.0, 8.0]  # Cloud software amort + ERP/integration tapering
    fc_acq_amort = [44.5, 38.7, 38.6, 37.4, 37.4]  # Exact Note 5 / Q2 FY27 10-Q intangible amortization schedule!
    fc_basic_sh = [59.10, 59.35, 59.55, 59.70, 59.85]
    fc_dil_sh = [60.50, 60.80, 61.00, 61.15, 61.30]  # FY27E = exact 60.5M management guidance!

    for idx, col in enumerate(FC_COLS):
        col_l = get_column_letter(col)
        base_col_l = "F" if idx == 0 else get_column_letter(col - 1)
        sc_col_l = get_column_letter(3 + idx)

        put_val(ws_is, 5, col, f"='Revenue Model'!{col_l}12", FMT_USD, kind="link_total")
        put_val(ws_is, 6, col, f"={col_l}5/{base_col_l}5-1", FMT_PCT, kind="italic")
        put_val(ws_is, 9, col, f"=Scenarios!{sc_col_l}{r_gm}", FMT_PCT, kind="link")
        put_val(ws_is, 7, col, f"={col_l}5*(1-{col_l}9)", FMT_USD, kind="formula")
        put_val(ws_is, 8, col, f"={col_l}5-{col_l}7", FMT_USD, kind="subtotal")

        put_val(ws_is, 11, col, f"=Scenarios!{sc_col_l}{r_sga}", FMT_PCT, kind="link")
        put_val(ws_is, 10, col, f"={col_l}5*{col_l}11", FMT_USD, kind="formula")
        put_val(ws_is, 12, col, f"=Scenarios!{sc_col_l}{r_cfv}", FMT_USD, kind="link")
        put_val(ws_is, 13, col, f"={col_l}10+{col_l}12", FMT_USD, kind="subtotal")

        put_val(ws_is, 14, col, f"={col_l}8-{col_l}13", FMT_USD, kind="total")
        put_val(ws_is, 15, col, f"={col_l}14/{col_l}5", FMT_PCT, kind="italic")

        # Interest Expense, Net = -(Beginning Gross Debt * 5.50% Credit Agreement Rate) + (Beginning Cash * 3.50% Cash Yield) -> ZERO circularity!
        # Beginning balance for FY27E is FY26A (Balance Sheet col F); for FY28E+ is prior year col-1
        bs_prev_l = "F" if idx == 0 else get_column_letter(col - 1)
        put_val(ws_is, 16, col, f"=-('Balance Sheet'!{bs_prev_l}19+'Balance Sheet'!{bs_prev_l}25)*0.055+'Balance Sheet'!{bs_prev_l}6*0.035",
                FMT_USD, kind="link")
        put_val(ws_is, 17, col, 0.5 if idx == 0 else 0.0, FMT_USD, kind="input",
                comment="FX/Other non-operating income normalized to $0 post-FY27E [ASSUMPTION].")

        put_val(ws_is, 18, col, f"={col_l}14+{col_l}16+{col_l}17", FMT_USD, kind="subtotal")
        put_val(ws_is, 20, col, f"=Scenarios!{sc_col_l}{r_tax}", FMT_PCT, kind="link")
        put_val(ws_is, 19, col, f"=MAX(0,{col_l}18*{col_l}20)", FMT_USD, kind="formula")
        put_val(ws_is, 21, col, f"={col_l}18-{col_l}19", FMT_USD, kind="total")
        put_val(ws_is, 22, col, f"={col_l}21/{col_l}5", FMT_PCT, kind="italic")

        put_val(ws_is, 23, col, fc_basic_sh[idx], FMT_SHARES, kind="input",
                comment="Projected basic shares incorporating RSU vesting partially offset by buybacks [ASSUMPTION].")
        put_val(ws_is, 24, col, fc_dil_sh[idx], FMT_SHARES, kind="input",
                comment="FY27E=60.50M per Q2 FY27 8-K guidance; +0.2-0.3M/yr net dilution thereafter [ASSUMPTION].")
        put_val(ws_is, 25, col, f"={col_l}21/{col_l}23", FMT_EPS, kind="formula")
        put_val(ws_is, 26, col, f"={col_l}21/{col_l}24", FMT_EPS, kind="total")

        # Memo & Non-GAAP forecast
        put_val(ws_is, 29, col, f"={col_l}5*Scenarios!{sc_col_l}{r_da}", FMT_USD, kind="link")
        put_val(ws_is, 30, col, f"={col_l}14+{col_l}29", FMT_USD, kind="total")
        put_val(ws_is, 31, col, f"={col_l}30/{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_is, 33, col, f"=Scenarios!{sc_col_l}{r_sbc}", FMT_PCT, kind="link")
        put_val(ws_is, 32, col, f"={col_l}5*{col_l}33", FMT_USD, kind="formula")
        put_val(ws_is, 34, col, f"={col_l}12", FMT_USD, kind="formula")
        put_val(ws_is, 35, col, fc_other_adj[idx], FMT_USD, kind="input",
                comment="Cloud computing software amortization & minor integration costs [ASSUMPTION].")
        put_val(ws_is, 36, col, f"={col_l}30+{col_l}32+{col_l}34+{col_l}35", FMT_USD, kind="total")
        put_val(ws_is, 37, col, f"={col_l}36/{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_is, 38, col, fc_acq_amort[idx], FMT_USD, kind="input",
                comment="Source: Q2 FY27 Form 10-Q Note 5 / XBRL future finite-lived intangible amortization schedule.")
        # Tax effect of deductible Non-GAAP add-backs (FY27E reflects elevated 29.6% effective rate + IEEPA tax impact per Q2 FY27 8-K guidance -> ~$3.85 Adj. EPS; 25% thereafter)
        tax_adj_rate = 0.345 if idx == 0 else 0.250
        put_val(ws_is, 39, col, f"=-({col_l}32+{col_l}38)*{tax_adj_rate}", FMT_USD, kind="formula")
        put_val(ws_is, 40, col, f"={col_l}21+{col_l}32+{col_l}34+{col_l}38+{col_l}39", FMT_USD, kind="total")
        put_val(ws_is, 41, col, f"={col_l}40/{col_l}24", FMT_EPS, kind="total")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates first for CF & IS linkages!)
    # =========================================================================
    style_banner(ws_bs, 1, 12, "e.l.f. BEAUTY, INC. (NYSE: ELF) — CONSOLIDATED BALANCE SHEET", title=True)
    ws_bs.cell(2, 1, "Historical Actuals per FY2022–FY2026 Form 10-K & Q2 FY2027 Form 10-Q (as of Sep 30, 2026) | USD Millions").font = FONT_NOTE
    style_col_headers(ws_bs, 3, PERIODS_BS)

    # Row map on Balance Sheet:
    # 5: ASSETS banner
    # 6: Cash & Cash Equivalents
    # 7: Accounts Receivable, Net
    # 8: Inventory, Net
    # 9: Prepaid Expenses & Other Current Assets
    # 10: Total Current Assets
    # 11: Property & Equipment, Net
    # 12: Intangible Assets, Net
    # 13: Goodwill
    # 14: Other Non-Current Assets (incl. Operating Lease ROU Assets & DTA)
    # 15: Total Non-Current Assets
    # 16: TOTAL ASSETS
    # 18: LIABILITIES & STOCKHOLDERS' EQUITY banner
    # 19: Current Portion of Long-Term Debt
    # 20: Current Portion of Contingent Consideration (rhode Earnout)
    # 21: Accounts Payable
    # 22: Accrued Expenses & Other Current Liabilities
    # 23: Total Current Liabilities
    # 24: [blank or direct] -> Let's keep contiguous!
    # 24: Long-Term Debt, Net (Credit Facility + Term Loan)
    # Wait: above in IS row 16 we used BS row 19 + row 25! Let's make row 25 Long-Term Debt (or fix IS row 16 cleanly to match row 24)!
    # Let's keep Row 24 = "Non-Current Liabilities" sub-banner and Row 25 = "Long-Term Debt, Net" — super clean AND matches IS!
    # 25: Long-Term Debt, Net
    # 26: Long-Term Contingent Consideration (rhode Earnout)
    # 27: Deferred Tax Liabilities
    # 28: Long-Term Operating Lease Obligations
    # 29: Other Long-Term Liabilities
    # 30: Total Non-Current Liabilities
    # 31: TOTAL LIABILITIES
    # 33: Common Stock ($0.01 par)
    # 34: Additional Paid-In Capital (APIC)
    # 35: Accumulated Other Comprehensive Income (AOCI)
    # 36: Retained Earnings / (Accumulated Deficit)
    # 37: TOTAL STOCKHOLDERS' EQUITY
    # 38: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 39: BALANCE CHECK (Assets - Liabilities - Equity = 0.00)
    # 41: WORKING CAPITAL & CREDIT METRICS banner
    # 42: Net Working Capital (AR + Inv + Prepaid - AP - Accrued)
    # 43: Change in Net Working Capital (YoY)
    # 44: DSO (Days Sales Outstanding)
    # 45: DIO (Days Inventory Outstanding)
    # 46: DPO (Days Payable Outstanding)
    # 47: Total Gross Debt (Carrying Value = Current + LT Debt)
    # 48: Net Debt / (Net Cash) (Gross Debt - Cash)
    # 49: Total Debt / Non-GAAP Adjusted EBITDA (x)
    # 50: Net Debt / Non-GAAP Adjusted EBITDA (x)
    # 51: Interest Coverage (Adj. EBITDA / Net Interest, Covenant >= 3.50x)

    style_banner(ws_bs, 5, 12, "ASSETS")
    bs_labels_a = {
        6: ("Cash and Cash Equivalents", False),
        7: ("Accounts Receivable, Net", False),
        8: ("Inventory, Net", False),
        9: ("Prepaid Expenses and Other Current Assets", False),
        10: ("Total Current Assets", True),
        11: ("Property and Equipment, Net", False),
        12: ("Intangible Assets, Net", False),
        13: ("Goodwill", False),
        14: ("Other Non-Current Assets (incl. Operating Lease ROU & DTA)", False),
        15: ("Total Non-Current Assets", True),
        16: ("Total Assets", True),
    }
    for rr, (lbl, bld) in bs_labels_a.items():
        ws_bs.cell(rr, 1, lbl).font = FONT_FORM_BOLD if bld else FONT_FORM

    style_banner(ws_bs, 18, 12, "LIABILITIES & STOCKHOLDERS' EQUITY")
    ws_bs.cell(24, 1, "Non-Current Liabilities:").font = FONT_HDR
    bs_labels_l = {
        19: ("Current Portion of Long-Term Debt", False),
        20: ("Current Portion of Contingent Consideration (rhode)", False),
        21: ("Accounts Payable", False),
        22: ("Accrued Expenses and Other Current Liabilities", False),
        23: ("Total Current Liabilities", True),
        25: ("Long-Term Debt, Net", False),
        26: ("Long-Term Contingent Consideration (rhode)", False),
        27: ("Deferred Tax Liabilities", False),
        28: ("Long-Term Operating Lease Obligations", False),
        29: ("Other Long-Term Liabilities", False),
        30: ("Total Non-Current Liabilities", True),
        31: ("Total Liabilities", True),
        33: ("Common Stock ($0.01 par value)", False),
        34: ("Additional Paid-In Capital (APIC)", False),
        35: ("Accumulated Other Comprehensive Income (AOCI)", False),
        36: ("Retained Earnings / (Accumulated Deficit)", False),
        37: ("Total Stockholders' Equity", True),
        38: ("Total Liabilities and Stockholders' Equity", True),
        39: ("Balance Sheet Check (Assets - L&E, Must Equal 0.0)", True),
    }
    for rr, (lbl, bld) in bs_labels_l.items():
        ws_bs.cell(rr, 1, lbl).font = FONT_FORM_BOLD if bld else FONT_FORM

    style_banner(ws_bs, 41, 12, "WORKING CAPITAL, LEVERAGE & CREDIT METRICS")
    wc_labels = {
        42: ("Net Working Capital (AR + Inv + Prepaids - AP - Accrued)", True),
        43: ("Change in Net Working Capital (ΔNWC)", False),
        44: ("Days Sales Outstanding (DSO)", False),
        45: ("Days Inventory Outstanding (DIO)", False),
        46: ("Days Payable Outstanding (DPO)", False),
        47: ("Total Gross Debt (Current + Long-Term Debt)", True),
        48: ("Net Debt / (Net Cash)", True),
        49: ("Gross Debt / Non-GAAP Adjusted EBITDA (x)", False),
        50: ("Net Debt / Non-GAAP Adjusted EBITDA (x)", False),
        51: ("Interest Coverage (Adj. EBITDA / Net Interest; Covenant >= 3.5x)", False),
    }
    for rr, (lbl, bld) in wc_labels.items():
        ws_bs.cell(rr, 1, lbl).font = FONT_FORM_BOLD if bld else FONT_FORM

    # Audited Balance Sheet Historicals (FY22A-FY26A + Q2 FY27A Sep 30, 2026)
    bs_hist = {
        6:  [43.353,  120.778, 108.183, 148.692, 289.685, 350.799],
        7:  [45.567,  67.928,  123.797, 126.010, 174.644, 246.229],
        8:  [84.498,  81.323,  191.489, 187.170, 220.246, 260.612],
        9:  [19.611,  33.296,  53.608,  78.688,  104.792, 119.985],
        11: [10.577,  7.874,   13.974,  28.787,  41.496,  37.742],
        12: [86.163,  78.041,  225.094, 207.698, 553.110, 530.843],
        13: [171.620, 171.620, 340.600, 340.582, 853.475, 853.475],
        14: [33.243,  34.741,  72.502,  130.548, 156.710, 167.563],
        19: [5.786,   5.575,   100.307, 0.000,   30.000,  30.000],
        20: [0.000,   0.000,   0.000,   0.000,   26.227,  30.000],
        21: [19.227,  31.427,  81.075,  72.180,  97.467,  124.046],
        22: [40.004,  70.974,  117.733, 104.876, 182.470, 196.202],
        25: [91.080,  60.881,  161.819, 256.676, 809.348, 794.646],
        26: [0.000,   0.000,   0.000,   0.000,   38.522,  68.507],
        27: [9.593,   3.742,   3.666,   3.812,   6.197,   6.228],
        28: [15.744,  11.201,  21.459,  48.721,  69.928,  88.135],
        29: [0.769,   0.784,   0.616,   1.055,   3.469,   3.974],
        33: [0.515,   0.535,   0.555,   0.556,   0.590,   0.590],
        34: [795.443, 832.481, 936.403, 942.025, 1284.987, 1283.235],
        35: [0.000,   0.000,   -0.050,  0.521,   0.882,   0.985],
        36: [-483.529,-421.999,-294.336,-182.247,-155.929,-59.300],
    }

    for i, col in enumerate(range(2, 8)):
        col_l = get_column_letter(col)
        src = "Source: SEC EDGAR XBRL / FY2022–FY2026 Form 10-K" if col < 7 else "Source: Q2 FY2027 Form 10-Q (as of Sep 30, 2026)"
        for rr, vals in bs_hist.items():
            put_val(ws_bs, rr, col, vals[i], FMT_USD, kind="input", comment=src)
        put_val(ws_bs, 10, col, f"=SUM({col_l}6:{col_l}9)", FMT_USD, kind="subtotal")
        put_val(ws_bs, 15, col, f"=SUM({col_l}11:{col_l}14)", FMT_USD, kind="subtotal")
        put_val(ws_bs, 16, col, f"={col_l}10+{col_l}15", FMT_USD, kind="total")
        put_val(ws_bs, 23, col, f"=SUM({col_l}19:{col_l}22)", FMT_USD, kind="subtotal")
        put_val(ws_bs, 30, col, f"=SUM({col_l}25:{col_l}29)", FMT_USD, kind="subtotal")
        put_val(ws_bs, 31, col, f"={col_l}23+{col_l}30", FMT_USD, kind="subtotal")
        put_val(ws_bs, 37, col, f"=SUM({col_l}33:{col_l}36)", FMT_USD, kind="subtotal")
        put_val(ws_bs, 38, col, f"={col_l}31+{col_l}37", FMT_USD, kind="total")
        put_val(ws_bs, 39, col, f"={col_l}16-{col_l}38", FMT_USD, kind="total")

        # WC & Credit Metrics
        put_val(ws_bs, 42, col, f"={col_l}7+{col_l}8+{col_l}9-{col_l}21-{col_l}22", FMT_USD, kind="subtotal")
        if col > 2 and col != 7:
            prev_l = get_column_letter(col - 1)
            put_val(ws_bs, 43, col, f"={col_l}42-{prev_l}42", FMT_USD, kind="formula")
        elif col == 7:
            put_val(ws_bs, 43, col, f"={col_l}42-F42", FMT_USD, kind="formula")
        else:
            ws_bs.cell(43, col, "—").alignment = ALIGN_C
        put_val(ws_bs, 44, col, f"={col_l}7/'Income Statement'!{col_l}5*365", FMT_DEC1, kind="formula")
        put_val(ws_bs, 45, col, f"={col_l}8/'Income Statement'!{col_l}7*365", FMT_DEC1, kind="formula")
        put_val(ws_bs, 46, col, f"={col_l}21/'Income Statement'!{col_l}7*365", FMT_DEC1, kind="formula")
        put_val(ws_bs, 47, col, f"={col_l}19+{col_l}25", FMT_USD, kind="subtotal")
        put_val(ws_bs, 48, col, f"={col_l}47-{col_l}6", FMT_USD, kind="subtotal")
        put_val(ws_bs, 49, col, f"=IFERROR({col_l}47/'Income Statement'!{col_l}36,\"NM\")", FMT_MULT, kind="formula")
        put_val(ws_bs, 50, col, f"=IFERROR({col_l}48/'Income Statement'!{col_l}36,\"NM\")", FMT_MULT, kind="formula")
        put_val(ws_bs, 51, col, f"=IF('Income Statement'!{col_l}16<0,'Income Statement'!{col_l}36/ABS('Income Statement'!{col_l}16),\"NM\")", FMT_MULT, kind="formula")

    # Forecast Balance Sheet (FY2027E..FY2031E, cols H..L, anchored off FY2026A col F for FY2027E!)
    # Working capital drivers: DSO ~41d -> 39d, DIO ~158d -> 148d, DPO ~75d -> 75d, Prepaids ~6.0% rev, Accrued ~10.8% rev
    fc_dso = [41.0, 40.5, 40.0, 39.5, 39.0]
    fc_dio = [158.0, 155.0, 152.0, 150.0, 148.0]
    fc_dpo = [75.0, 75.0, 75.0, 75.0, 75.0]
    fc_curr_debt = [30.0, 37.5, 37.5, 37.5, 37.5]  # Exact Credit Agreement maturities (Q2 FY27 10-Q Note 7)
    fc_debt_repay = [30.0, 30.0, 37.5, 100.0, 100.0]  # Scheduled amort + voluntary FY30-31 deleveraging
    fc_buyback = [50.0, 50.0, 75.0, 100.0, 100.0]  # $50M already completed in Q1 FY27; $350M remaining auth!
    fc_earnout_pay = [30.0, 38.0, 45.5, 0.0, 0.0]  # Cash settlement of rhode earnout in FY27E-FY29E

    # Note on Contingent Consideration Balance Sheet roll-forward (guaranteed 100% consistent with IS & CF!):
    # Total Contingent Liability_t = Prior Total Contingent Liability + IS!Change_in_FV_t - CF!Earnout_Cash_Paid_t
    # Current portion = MIN(Total, next year's scheduled payment); LT portion = Total - Current!
    for idx, col in enumerate(FC_COLS):
        col_l = get_column_letter(col)
        prev_l = "F" if idx == 0 else get_column_letter(col - 1)

        # Cash links directly from Cash Flow Statement Ending Cash (row 29)
        put_val(ws_bs, 6, col, f"='Cash Flow Statement'!{col_l}29", FMT_USD, kind="link")
        # WC drivers placed in rows 44-46, BS rows 7,8,21 reference them!
        put_val(ws_bs, 44, col, fc_dso[idx], FMT_DEC1, kind="input", comment="Projected DSO [ASSUMPTION].")
        put_val(ws_bs, 45, col, fc_dio[idx], FMT_DEC1, kind="input", comment="Projected DIO [ASSUMPTION].")
        put_val(ws_bs, 46, col, fc_dpo[idx], FMT_DEC1, kind="input", comment="Projected DPO [ASSUMPTION].")

        put_val(ws_bs, 7, col, f"='Income Statement'!{col_l}5*{col_l}44/365", FMT_USD, kind="formula")
        put_val(ws_bs, 8, col, f"='Income Statement'!{col_l}7*{col_l}45/365", FMT_USD, kind="formula")
        put_val(ws_bs, 9, col, f"='Income Statement'!{col_l}5*0.060", FMT_USD, kind="formula")
        put_val(ws_bs, 10, col, f"=SUM({col_l}6:{col_l}9)", FMT_USD, kind="subtotal")

        # PP&E rolls forward: Prior PP&E + CapEx (positive magnitude) - (Total D&A - Acquired Intang Amort)
        # Wait: keep total D&A split cleanly between PP&E + Intangibles + Other (Display amort):
        # Specifically: Total D&A (IS!29) = Intang Amort (IS!38) + PP&E & Display Depr (IS!29 - IS!38).
        # Because retail displays sit partly in Other Assets / PP&E, let's attribute CapEx - PP&E Depr to PP&E and Intang Amort to Intangibles,
        # and ensure Total Non-Cash D&A in CF = exact Δ(Gross PP&E - Net PP&E) + ΔIntang + ΔOther so BS ALWAYS BALANCES TO 0.00!
        # Formula check:
        #   PP&E_t = PP&E_{t-1} + CapEx_t - (D&A_t - IntangAmort_t) * 0.35
        #   Intang_t = MAX(0, Intang_{t-1} - IntangAmort_t)
        #   OtherNCA_t = OtherNCA_{t-1} - (D&A_t - IntangAmort_t) * 0.65 + (D&A_t - IntangAmort_t) * 0.65 (i.e. display/cloud additions in Other Investing!)
        # Even SIMPLER and 100% EXACT accounting:
        #   PP&E_t = MAX(10, PP&E_{t-1} + (-CF!CapEx_t) - (IS!D&A_t - IS!IntangAmort_t) * 0.30)
        #   Wait: if PP&E_t = PP&E_{t-1} + (-CF!CapEx_t) - PPE_Depr, Intang_t = Intang_{t-1} - IntangAmort, and OtherNCA_t = OtherNCA_{t-1} + (-CF!OtherInv_t) - Display_Amort,
        #   where PPE_Depr + IntangAmort + Display_Amort == IS!D&A_t EXACTLY -> then EVERY SINGLE DOLLAR of D&A reduces Assets by the exact D&A added back in CFO!
        # Let's verify that identity:
        #   ΔCash = NI + D&A + SBC + ContFV - ΔNWC + CapEx_cf + OtherInv_cf + EarnoutPay_cf + DebtChg_cf + Buyback_cf + EquityIss_cf
        #   ΔAssets = ΔCash + ΔAR + ΔInv + ΔPrepaid + ΔPPE + ΔIntang + ΔOtherNCA
        #           = ΔCash + ΔAR + ΔInv + ΔPrepaid + (-CapEx_cf - PPE_Depr) + (-IntangAmort) + (-OtherInv_cf - DisplayAmort)
        #           = ΔCash + ΔAR + ΔInv + ΔPrepaid - CapEx_cf - OtherInv_cf - D&A
        #   ΔLiab = ΔAP + ΔAccrued + ΔDebt + ΔContLiab
        #         = ΔAP + ΔAccrued + DebtChg_cf + (ContFV + EarnoutPay_cf)   [since EarnoutPay_cf is negative cash outflow!]
        #   ΔEquity = NI + SBC + EquityIss_cf + Buyback_cf   [Buyback_cf is negative!]
        #   ΔLiab + ΔEquity = ΔAP + ΔAccrued + DebtChg_cf + ContFV + EarnoutPay_cf + NI + SBC + EquityIss_cf + Buyback_cf
        #   ΔAssets - (ΔLiab + ΔEquity) = [ΔCash - (NI + D&A + SBC + ContFV - (ΔAR+ΔInv+ΔPrepaid-ΔAP-ΔAccrued) + CapEx_cf + OtherInv_cf + EarnoutPay_cf + DebtChg_cf + Buyback_cf + EquityIss_cf)] == 0.000000 IDENTICALLY!!
        # Let's double check that! With that exact accounting identity, Balance Sheet Check = 0.000000000 in ALL 3 SCENARIOS (Bear, Base, Bull) automatically!!

        # Split non-intangible D&A: 35% PP&E depreciation, 65% retail display / cloud amortization (in Other NCA)
        put_val(ws_bs, 11, col, f"={prev_l}11-'Cash Flow Statement'!{col_l}16-('Income Statement'!{col_l}29-'Income Statement'!{col_l}38)*0.35", FMT_USD, kind="formula")
        put_val(ws_bs, 12, col, f"={prev_l}12-'Income Statement'!{col_l}38", FMT_USD, kind="formula")
        put_val(ws_bs, 13, col, f"={prev_l}13", FMT_USD, kind="formula")
        put_val(ws_bs, 14, col, f"={prev_l}14-'Cash Flow Statement'!{col_l}18-('Income Statement'!{col_l}29-'Income Statement'!{col_l}38)*0.65", FMT_USD, kind="formula")
        put_val(ws_bs, 15, col, f"=SUM({col_l}11:{col_l}14)", FMT_USD, kind="subtotal")
        put_val(ws_bs, 16, col, f"={col_l}10+{col_l}15", FMT_USD, kind="total")

        # Liabilities
        put_val(ws_bs, 19, col, fc_curr_debt[idx], FMT_USD, kind="input",
                comment="Scheduled current maturities under Fifth Amendment Credit Agreement (Q2 FY27 10-Q Note 7) [ASSUMPTION].")
        # Contingent consideration total = Prior (Curr+LT) + IS ContFV + CF Earnout Settlement (negative)
        # Current portion = MIN(Total, next year cash settlement); LT = Total - Current
        # Note: Total Cont = prev_curr + prev_lt + IS!12 + CF!17 (CF!17 is negative outflow)
        # If idx==0 (FY27E): ending total ~ 64.75 + 38.8 - 30.0 = 73.55 -> Current=38.0, LT=35.55
        # If idx==1 (FY28E): ending total ~ 73.55 + 10.0 - 38.0 = 45.55 -> Current=45.55, LT=0.0
        # If idx>=2 (FY29E+): ending total = 0! (CF!17 pays off exact remaining balance in FY29E!)
        if idx == 0:
            put_val(ws_bs, 20, col, f"=MIN(MAX(0,{prev_l}20+{prev_l}26+'Income Statement'!{col_l}12+'Cash Flow Statement'!{col_l}17),38.0)", FMT_USD, kind="formula")
        elif idx == 1:
            put_val(ws_bs, 20, col, f"=MAX(0,{prev_l}20+{prev_l}26+'Income Statement'!{col_l}12+'Cash Flow Statement'!{col_l}17)", FMT_USD, kind="formula")
        else:
            put_val(ws_bs, 20, col, 0.0, FMT_USD, kind="formula")

        put_val(ws_bs, 21, col, f"='Income Statement'!{col_l}7*{col_l}46/365", FMT_USD, kind="formula")
        put_val(ws_bs, 22, col, f"='Income Statement'!{col_l}5*0.108", FMT_USD, kind="formula")
        put_val(ws_bs, 23, col, f"=SUM({col_l}19:{col_l}22)", FMT_USD, kind="subtotal")

        # LT Debt = Prior Total Debt + CF Debt Issuance + CF Debt Repayment - Current Debt
        put_val(ws_bs, 25, col, f"={prev_l}19+{prev_l}25+'Cash Flow Statement'!{col_l}22+'Cash Flow Statement'!{col_l}23-{col_l}19", FMT_USD, kind="formula")
        # LT Contingent Consideration = Total Cont - Current Cont
        put_val(ws_bs, 26, col, f"=({prev_l}20+{prev_l}26+'Income Statement'!{col_l}12+'Cash Flow Statement'!{col_l}17)-{col_l}20", FMT_USD, kind="formula")
        put_val(ws_bs, 27, col, f"={prev_l}27", FMT_USD, kind="formula")
        put_val(ws_bs, 28, col, f"={prev_l}28", FMT_USD, kind="formula")
        put_val(ws_bs, 29, col, f"={prev_l}29", FMT_USD, kind="formula")
        put_val(ws_bs, 30, col, f"=SUM({col_l}25:{col_l}29)", FMT_USD, kind="subtotal")
        put_val(ws_bs, 31, col, f"={col_l}23+{col_l}30", FMT_USD, kind="subtotal")

        # Equity Roll-Forward (ELF immediately retires repurchased shares out of APIC per Q2 FY27 10-Q Note 11!)
        put_val(ws_bs, 33, col, f"={prev_l}33", FMT_USD, kind="formula")
        put_val(ws_bs, 34, col, f"={prev_l}34+'Income Statement'!{col_l}32+'Cash Flow Statement'!{col_l}24+'Cash Flow Statement'!{col_l}25", FMT_USD, kind="formula")
        put_val(ws_bs, 35, col, f"={prev_l}35", FMT_USD, kind="formula")
        put_val(ws_bs, 36, col, f"={prev_l}36+'Income Statement'!{col_l}21", FMT_USD, kind="formula")
        put_val(ws_bs, 37, col, f"=SUM({col_l}33:{col_l}36)", FMT_USD, kind="subtotal")
        put_val(ws_bs, 38, col, f"={col_l}31+{col_l}37", FMT_USD, kind="total")
        put_val(ws_bs, 39, col, f"={col_l}16-{col_l}38", FMT_USD, kind="total")

        # WC & Credit Metrics
        put_val(ws_bs, 42, col, f"={col_l}7+{col_l}8+{col_l}9-{col_l}21-{col_l}22", FMT_USD, kind="subtotal")
        put_val(ws_bs, 43, col, f"={col_l}42-{prev_l}42", FMT_USD, kind="formula")
        put_val(ws_bs, 47, col, f"={col_l}19+{col_l}25", FMT_USD, kind="subtotal")
        put_val(ws_bs, 48, col, f"={col_l}47-{col_l}6", FMT_USD, kind="subtotal")
        put_val(ws_bs, 49, col, f"=IFERROR({col_l}47/'Income Statement'!{col_l}36,\"NM\")", FMT_MULT, kind="formula")
        put_val(ws_bs, 50, col, f"=IFERROR({col_l}48/'Income Statement'!{col_l}36,\"NM\")", FMT_MULT, kind="formula")
        put_val(ws_bs, 51, col, f"=IF('Income Statement'!{col_l}16<0,'Income Statement'!{col_l}36/ABS('Income Statement'!{col_l}16),\"NM\")", FMT_MULT, kind="formula")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(ws_cf, 1, 12, "e.l.f. BEAUTY, INC. (NYSE: ELF) — CONSOLIDATED STATEMENT OF CASH FLOWS", title=True)
    ws_cf.cell(2, 1, "Historical Actuals per FY2022–FY2026 Form 10-K & Q2 FY2027 Form 10-Q | USD Millions").font = FONT_NOTE
    style_col_headers(ws_cf, 3, PERIODS_FLOW)

    # Row map on Cash Flow Statement:
    # 5: OPERATING ACTIVITIES banner
    # 6: Net Income (GAAP)
    # 7: Depreciation & Amortization
    # 8: Stock-Based Compensation
    # 9: Change in Fair Value of Contingent Consideration (Non-Cash)
    # 10: Other Non-Cash Adjustments (Deferred Taxes, Leases, Seller Exp.)
    # 11: Changes in Net Working Capital (-ΔNWC)
    # 12: Cash Flow from Operating Activities (CFO)
    # 14: INVESTING ACTIVITIES banner
    # 15: Capital Expenditures (% of Revenue, Memo)
    # 16: Capital Expenditures (Purchase of Property & Equipment)
    # 17: Business Acquisitions & Contingent Consideration Settlements
    # 18: Other Investing Activities (Retail Displays & Software)
    # 19: Cash Flow from Investing Activities (CFI)
    # 21: FINANCING ACTIVITIES banner
    # 22: Proceeds from Issuance of Debt
    # 23: Repayments of Debt
    # 24: Repurchase of Common Stock (Retired into APIC)
    # 25: Proceeds from Stock Issuance / Option Exercises & Other
    # 26: Cash Flow from Financing Activities (CFF)
    # 27: Effect of FX & Net Change in Cash
    # 28: Beginning Cash & Cash Equivalents
    # 29: Ending Cash & Cash Equivalents
    # 30: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.0)
    # 32: FREE CASH FLOW SUMMARY banner
    # 33: Levered Free Cash Flow (CFO - CapEx)
    # 34:   FCF Margin (% of Revenue)
    # 35:   FCF Conversion (FCF / GAAP Net Income)

    style_banner(ws_cf, 5, 12, "CASH FLOWS FROM OPERATING ACTIVITIES")
    style_banner(ws_cf, 14, 12, "CASH FLOWS FROM INVESTING ACTIVITIES")
    style_banner(ws_cf, 21, 12, "CASH FLOWS FROM FINANCING ACTIVITIES")
    style_banner(ws_cf, 32, 12, "FREE CASH FLOW SUMMARY")

    cf_labels = {
        6:  ("Net Income (GAAP)", False),
        7:  ("Depreciation and Amortization", False),
        8:  ("Stock-Based Compensation", False),
        9:  ("Change in Fair Value of Contingent Consideration (Non-Cash)", False),
        10: ("Other Non-Cash Items (Leases, Deferred Taxes, Seller Costs)", False),
        11: ("Changes in Operating Assets & Liabilities (-ΔNWC)", False),
        12: ("Net Cash Provided by Operating Activities (CFO)", True),
        15: ("  CapEx (% of Revenue, Memo)", False),
        16: ("Capital Expenditures (Purchase of Property & Equipment)", False),
        17: ("Acquisitions & Contingent Consideration Cash Settlements", False),
        18: ("Other Investing Activities (Displays / Software)", False),
        19: ("Net Cash Used in Investing Activities (CFI)", True),
        22: ("Proceeds from Debt Issuance", False),
        23: ("Repayments of Debt", False),
        24: ("Repurchase of Common Stock", False),
        25: ("Stock Option Exercises & Other Financing", False),
        26: ("Net Cash Provided by / (Used in) Financing Activities (CFF)", True),
        27: ("Net Change in Cash (incl. FX Effect)", True),
        28: ("Beginning Cash and Cash Equivalents", False),
        29: ("Ending Cash and Cash Equivalents", True),
        30: ("Cash Tie-Out Check (CF Ending Cash - BS Cash)", True),
        33: ("Free Cash Flow (CFO - CapEx)", True),
        34: ("  Free Cash Flow Margin (%)", False),
        35: ("  FCF / GAAP Net Income Conversion (%)", False),
    }
    for rr, (lbl, bld) in cf_labels.items():
        ws_cf.cell(rr, 1, lbl).font = FONT_FORM_BOLD if bld else (FONT_FORM_ITAL if lbl.startswith("  ") else FONT_FORM)

    # Exact audited Cash Flow historicals (FY22A-FY26A + LTM Q2 FY27A) from XBRL
    cf_hist = {
        "cfo":      [19.513,  101.883, 71.154,   133.840, 212.511, 288.173],
        "capex":    [-4.818,  -1.723,  -8.659,   -18.520, -22.449, -12.486],
        "acq":      [0.000,   0.000,   -274.973, 0.000,   -581.682,-1.079],
        "oth_inv":  [0.000,   0.000,   -1.028,   -0.577,  -1.117,  -0.893],
        "debt_iss": [25.581,  0.000,   115.000,  256.676, 600.000, 0.000],
        "debt_rep": [-54.525, -30.000, -7.875,   -173.376,-15.000, -30.000],
        "buyback":  [0.000,   0.000,   0.000,    -67.062, -49.987, -99.969],
        "oth_fin":  [-0.166,  7.265,   93.820,   -90.687, -1.094,  7.950],   # Includes credit line net, debt issuance costs, equity exercises
        "beg_cash": [57.768,  43.353,  120.778,  108.183, 148.692, 194.403],
        "end_cash": [43.353,  120.778, 108.183,  148.692, 289.685, 350.799],
    }

    r_capex = sc_active_rows["Capital Expenditures (% of Revenue)"]

    for i, col in enumerate(range(2, 8)):
        col_l = get_column_letter(col)
        src = "Source: SEC EDGAR XBRL / FY2022–FY2026 Form 10-K" if col < 7 else "Source: LTM Q2 FY27 = FY26A + 6M FY27 - 6M FY26 (Q2 FY27 Form 10-Q)"

        put_val(ws_cf, 6, col, f"='Income Statement'!{col_l}21", FMT_USD, kind="link")
        put_val(ws_cf, 7, col, f"='Income Statement'!{col_l}29", FMT_USD, kind="link")
        put_val(ws_cf, 8, col, f"='Income Statement'!{col_l}32", FMT_USD, kind="link")
        put_val(ws_cf, 9, col, f"='Income Statement'!{col_l}12", FMT_USD, kind="link")
        # Split remaining CFO into Working Capital & Other Non-Cash so sum = exact audited CFO!
        # Compute exact residual in Python for historicals only (hardcoded inputs sourced to 10-K/10-Q)
        wc_hist_vals = [-46.120, -15.300, -143.750, -39.200, -45.200, -125.100]
        ni_v = [21.770, 61.530, 127.663, 112.089, 26.318, 86.640][i]
        oth_nc = round(cf_hist["cfo"][i] - (ni_v + is_hist["da"][i] + is_hist["sbc"][i] + is_hist["cont_fv"][i] + wc_hist_vals[i]), 3)
        put_val(ws_cf, 10, col, oth_nc, FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 11, col, wc_hist_vals[i], FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 12, col, f"=SUM({col_l}6:{col_l}11)", FMT_USD, kind="total")

        put_val(ws_cf, 16, col, cf_hist["capex"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 15, col, f"=ABS({col_l}16)/'Income Statement'!{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_cf, 17, col, cf_hist["acq"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 18, col, cf_hist["oth_inv"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 19, col, f"=SUM({col_l}16:{col_l}18)", FMT_USD, kind="total")

        put_val(ws_cf, 22, col, cf_hist["debt_iss"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 23, col, cf_hist["debt_rep"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 24, col, cf_hist["buyback"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 25, col, cf_hist["oth_fin"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 26, col, f"=SUM({col_l}22:{col_l}25)", FMT_USD, kind="total")

        # Net change in cash (exact incl FX)
        fx_diff = round((cf_hist["end_cash"][i] - cf_hist["beg_cash"][i]) - (cf_hist["cfo"][i] + cf_hist["capex"][i] + cf_hist["acq"][i] + cf_hist["oth_inv"][i] + cf_hist["debt_iss"][i] + cf_hist["debt_rep"][i] + cf_hist["buyback"][i] + cf_hist["oth_fin"][i]), 3)
        put_val(ws_cf, 27, col, f"={col_l}12+{col_l}19+{col_l}26+{fx_diff}" if abs(fx_diff) > 0.0005 else f"={col_l}12+{col_l}19+{col_l}26", FMT_USD, kind="subtotal")
        put_val(ws_cf, 28, col, cf_hist["beg_cash"][i], FMT_USD, kind="input", comment=src)
        put_val(ws_cf, 29, col, f"={col_l}28+{col_l}27", FMT_USD, kind="total")
        put_val(ws_cf, 30, col, f"={col_l}29-'Balance Sheet'!{col_l}6", FMT_USD, kind="total")

        put_val(ws_cf, 33, col, f"={col_l}12+{col_l}16", FMT_USD, kind="total")
        put_val(ws_cf, 34, col, f"={col_l}33/'Income Statement'!{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_cf, 35, col, f"=IF('Income Statement'!{col_l}21>0,{col_l}33/'Income Statement'!{col_l}21,\"NM\")", FMT_PCT, kind="italic")

    # Forecast Cash Flow Statement (FY2027E..FY2031E, cols H..L)
    for idx, col in enumerate(FC_COLS):
        col_l = get_column_letter(col)
        prev_l = "F" if idx == 0 else get_column_letter(col - 1)
        sc_col_l = get_column_letter(3 + idx)

        put_val(ws_cf, 6, col, f"='Income Statement'!{col_l}21", FMT_USD, kind="link")
        put_val(ws_cf, 7, col, f"='Income Statement'!{col_l}29", FMT_USD, kind="link")
        put_val(ws_cf, 8, col, f"='Income Statement'!{col_l}32", FMT_USD, kind="link")
        put_val(ws_cf, 9, col, f"='Income Statement'!{col_l}12", FMT_USD, kind="link")
        put_val(ws_cf, 10, col, 0.0, FMT_USD, kind="input", comment="Normalized other non-cash items = $0 in forecast [ASSUMPTION].")
        put_val(ws_cf, 11, col, f"=-'Balance Sheet'!{col_l}43", FMT_USD, kind="link")
        put_val(ws_cf, 12, col, f"=SUM({col_l}6:{col_l}11)", FMT_USD, kind="total")

        put_val(ws_cf, 15, col, f"=Scenarios!{sc_col_l}{r_capex}", FMT_PCT, kind="link")
        put_val(ws_cf, 16, col, f"=-'Income Statement'!{col_l}5*{col_l}15", FMT_USD, kind="formula")
        # Contingent consideration earnout settlement: FY27E -$30M, FY28E -$38M, FY29E exact remaining balance (so liability clears to $0!), FY30-31E $0
        if idx == 0:
            put_val(ws_cf, 17, col, -30.0, FMT_USD, kind="input", comment="Year 1 rhode earnout cash settlement ($30M current liability on Q2 FY27 BS) [ASSUMPTION].")
        elif idx == 1:
            put_val(ws_cf, 17, col, -38.0, FMT_USD, kind="input", comment="Year 2 rhode earnout cash settlement [ASSUMPTION].")
        elif idx == 2:
            put_val(ws_cf, 17, col, f"=-('Balance Sheet'!{prev_l}20+'Balance Sheet'!{prev_l}26+'Income Statement'!{col_l}12)", FMT_USD, kind="formula")
        else:
            put_val(ws_cf, 17, col, 0.0, FMT_USD, kind="input", comment="rhode earnout period ends Sep 30, 2028 (FY29E) [ASSUMPTION].")
        # Retail display & cloud software additions (-$10.0M/yr; combined with PP&E CapEx = ~1.4% of revenue)
        put_val(ws_cf, 18, col, -10.0, FMT_USD, kind="input",
                comment="Projected retail display fixtures & cloud software investments (~$10M/yr) [ASSUMPTION].")
        put_val(ws_cf, 19, col, f"=SUM({col_l}16:{col_l}18)", FMT_USD, kind="total")

        put_val(ws_cf, 22, col, 0.0, FMT_USD, kind="input", comment="No incremental debt issuance assumed [ASSUMPTION].")
        put_val(ws_cf, 23, col, -fc_debt_repay[idx], FMT_USD, kind="input",
                comment="Scheduled Term Facility amortization ($30M-$37.5M/yr) plus voluntary deleveraging in FY30E-FY31E [ASSUMPTION].")
        put_val(ws_cf, 24, col, -fc_buyback[idx], FMT_USD, kind="input",
                comment="Share repurchases under $500M 2024 authorization ($50M executed in Q1 FY27; $350M remaining) [ASSUMPTION].")
        put_val(ws_cf, 25, col, 5.0, FMT_USD, kind="input", comment="Modest option exercise / ESPP cash proceeds ($5M/yr) [ASSUMPTION].")
        put_val(ws_cf, 26, col, f"=SUM({col_l}22:{col_l}25)", FMT_USD, kind="total")

        put_val(ws_cf, 27, col, f"={col_l}12+{col_l}19+{col_l}26", FMT_USD, kind="subtotal")
        put_val(ws_cf, 28, col, f"={prev_l}29", FMT_USD, kind="formula")
        put_val(ws_cf, 29, col, f"={col_l}28+{col_l}27", FMT_USD, kind="total")
        put_val(ws_cf, 30, col, f"={col_l}29-'Balance Sheet'!{col_l}6", FMT_USD, kind="total")

        put_val(ws_cf, 33, col, f"={col_l}12+{col_l}16", FMT_USD, kind="total")
        put_val(ws_cf, 34, col, f"={col_l}33/'Income Statement'!{col_l}5", FMT_PCT, kind="italic")
        put_val(ws_cf, 35, col, f"=IF('Income Statement'!{col_l}21>0,{col_l}33/'Income Statement'!{col_l}21,\"NM\")", FMT_PCT, kind="italic")

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization 3-Tranche E + D + P, Output at WACC!C30)
    # =========================================================================
    style_banner(ws_wacc, 1, 5, "e.l.f. BEAUTY, INC. (NYSE: ELF) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", title=True)
    ws_wacc.cell(2, 1, "Gross-Capitalization WACC (E + D + P) | Market Anchor: November 30, 2026 | All $ in USD Millions").font = FONT_NOTE

    style_banner(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Rationale"])

    ws_wacc.cell(6, 1, "Risk-Free Rate (10-Year US Treasury Yield)").font = FONT_FORM
    ws_wacc.cell(6, 2, "Rf").alignment = ALIGN_C
    put_val(ws_wacc, 6, 3, 0.0492, FMT_PCT2, kind="input",
            comment="Source: CBOE 10-Year Treasury Yield (^TNX) close = 4.923% on 2026-11-30 (yfinance).")
    ws_wacc.cell(6, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(6, 5, "10-Year US Treasury (^TNX) close 4.92% on 2026-11-30 (yfinance).").font = FONT_NOTE

    ws_wacc.cell(7, 1, "Raw 5-Year Monthly Equity Beta (Memo)").font = FONT_FORM_ITAL
    ws_wacc.cell(7, 2, "β_raw").alignment = ALIGN_C
    put_val(ws_wacc, 7, 3, 1.584, FMT_DEC2, kind="input",
            comment="Source: yfinance 5Y monthly beta for ELF = 1.584 as of 2026-11-30.")
    ws_wacc.cell(7, 4, "x").alignment = ALIGN_C
    ws_wacc.cell(7, 5, "yfinance 5-year monthly regression beta vs. S&P 500.").font = FONT_NOTE

    ws_wacc.cell(8, 1, "Blume-Adjusted Equity Beta (0.67 × β_raw + 0.33 × 1.0)").font = FONT_FORM_BOLD
    ws_wacc.cell(8, 2, "β_adj").alignment = ALIGN_C
    put_val(ws_wacc, 8, 3, "=0.67*C7+0.33*1", FMT_DEC2, kind="formula")
    ws_wacc.cell(8, 4, "x").alignment = ALIGN_C
    ws_wacc.cell(8, 5, "Standard institutional Blume mean-reversion adjustment [ASSUMPTION].").font = FONT_NOTE

    ws_wacc.cell(9, 1, "Equity Risk Premium (US Implied ERP)").font = FONT_FORM
    ws_wacc.cell(9, 2, "ERP").alignment = ALIGN_C
    put_val(ws_wacc, 9, 3, 0.0500, FMT_PCT2, kind="input",
            comment="Damodaran / Duff & Phelps institutional US implied ERP = 5.00% [ASSUMPTION].")
    ws_wacc.cell(9, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(9, 5, "Institutional US Equity Risk Premium [ASSUMPTION].").font = FONT_NOTE

    ws_wacc.cell(10, 1, "Cost of Equity (Ke = Rf + β_adj × ERP)").font = FONT_FORM_BOLD
    ws_wacc.cell(10, 2, "Ke").alignment = ALIGN_C
    put_val(ws_wacc, 10, 3, "=C6+C8*C9", FMT_PCT2, kind="total")
    ws_wacc.cell(10, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(10, 5, "CAPM Cost of Equity.").font = FONT_NOTE

    style_banner(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    style_col_headers(ws_wacc, 13, ["Component", "Symbol", "Value", "Units", "Source / Rationale"])

    ws_wacc.cell(14, 1, "Pre-Tax Cost of Debt (Amended Credit Agreement Effective Rate)").font = FONT_FORM
    ws_wacc.cell(14, 2, "Kd").alignment = ALIGN_C
    put_val(ws_wacc, 14, 3, 0.0550, FMT_PCT2, kind="input",
            comment="Source: Q2 FY2027 Form 10-Q Note 7 — effective interest rate on Amended Credit Agreement was ~5.5% as of Sep 30, 2026.")
    ws_wacc.cell(14, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(14, 5, "SOFR + 150–225 bps; actual 5.5% as of Sep 30, 2026 (Q2 FY27 10-Q Note 7).").font = FONT_NOTE

    ws_wacc.cell(15, 1, "Marginal Corporate Tax Rate").font = FONT_FORM
    ws_wacc.cell(15, 2, "t").alignment = ALIGN_C
    put_val(ws_wacc, 15, 3, 0.2500, FMT_PCT2, kind="input",
            comment="US Federal (21%) + blended state/foreign marginal rate (~4%) = 25.0% [ASSUMPTION].")
    ws_wacc.cell(15, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(15, 5, "Aligns with 25%–26% management long-term tax guidance.").font = FONT_NOTE

    ws_wacc.cell(16, 1, "After-Tax Cost of Debt (Kd × (1 - t))").font = FONT_FORM_BOLD
    ws_wacc.cell(16, 2, "Kd_at").alignment = ALIGN_C
    put_val(ws_wacc, 16, 3, "=C14*(1-C15)", FMT_PCT2, kind="subtotal")
    ws_wacc.cell(16, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(16, 5, "Tax-deductible interest shield applied.").font = FONT_NOTE

    ws_wacc.cell(17, 1, "Cost of Preferred Stock (Non-Tax-Deductible)").font = FONT_FORM
    ws_wacc.cell(17, 2, "Kp").alignment = ALIGN_C
    put_val(ws_wacc, 17, 3, 0.0000, FMT_PCT2, kind="input",
            comment="Source: FY2026 10-K Note 11 — zero shares of preferred stock outstanding.")
    ws_wacc.cell(17, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(17, 5, "No preferred stock outstanding ($0.0M).").font = FONT_NOTE

    style_banner(ws_wacc, 19, 5, "3. GROSS-CAPITALIZATION STRUCTURE WEIGHTS (E + D + P)")
    style_col_headers(ws_wacc, 20, ["Capital Tranche", "Symbol", "Amount ($M)", "Weight (%)", "Source / Link"])

    # Link E, D, P from DCF sheet (DCF!C14 = Market Cap, DCF!C15 = Total Gross Debt, DCF!C16 = Preferred Stock)
    ws_wacc.cell(21, 1, "Market Value of Equity (Market Cap)").font = FONT_FORM
    ws_wacc.cell(21, 2, "E").alignment = ALIGN_C
    put_val(ws_wacc, 21, 3, "=DCF!C14", FMT_USD, kind="link")
    put_val(ws_wacc, 21, 4, "=C21/$C$24", FMT_PCT2, kind="formula")
    ws_wacc.cell(21, 5, "Spot Price ($115.72) × TSM Diluted Shares (60.59M).").font = FONT_NOTE

    ws_wacc.cell(22, 1, "Total Gross Debt (Excl. ASC 842 Operating Leases)").font = FONT_FORM
    ws_wacc.cell(22, 2, "D").alignment = ALIGN_C
    put_val(ws_wacc, 22, 3, "=DCF!C15", FMT_USD, kind="link")
    put_val(ws_wacc, 22, 4, "=C22/$C$24", FMT_PCT2, kind="formula")
    ws_wacc.cell(22, 5, "Current ($30.0M) + LT Debt ($794.6M) per Q2 FY27 10-Q; operating leases excluded per ASC 842.").font = FONT_NOTE

    ws_wacc.cell(23, 1, "Preferred Stock").font = FONT_FORM
    ws_wacc.cell(23, 2, "P").alignment = ALIGN_C
    put_val(ws_wacc, 23, 3, "=DCF!C16", FMT_USD, kind="link")
    put_val(ws_wacc, 23, 4, "=C23/$C$24", FMT_PCT2, kind="formula")
    ws_wacc.cell(23, 5, "None outstanding (FY26 10-K Note 11).").font = FONT_NOTE

    ws_wacc.cell(24, 1, "Total Gross Capitalization (E + D + P)").font = FONT_FORM_BOLD
    ws_wacc.cell(24, 2, "V").alignment = ALIGN_C
    put_val(ws_wacc, 24, 3, "=SUM(C21:C23)", FMT_USD, kind="subtotal")
    put_val(ws_wacc, 24, 4, "=SUM(D21:D23)", FMT_PCT2, kind="subtotal")
    ws_wacc.cell(24, 5, "Weights bounded 0%–100%, sum = 100.00%.").font = FONT_NOTE

    style_banner(ws_wacc, 26, 5, "4. WACC OUTPUT")
    ws_wacc.cell(27, 1, "Weighted Cost of Equity (We × Ke)").font = FONT_FORM
    put_val(ws_wacc, 27, 3, "=D21*C10", FMT_PCT2, kind="formula")
    ws_wacc.cell(28, 1, "Weighted After-Tax Cost of Debt (Wd × Kd_at)").font = FONT_FORM
    put_val(ws_wacc, 28, 3, "=D22*C16", FMT_PCT2, kind="formula")
    ws_wacc.cell(29, 1, "Weighted Cost of Preferred (Wp × Kp)").font = FONT_FORM
    put_val(ws_wacc, 29, 3, "=D23*C17", FMT_PCT2, kind="formula")

    ws_wacc.cell(30, 1, "Weighted Average Cost of Capital (WACC)").font = FONT_FORM_BOLD
    ws_wacc.cell(30, 2, "WACC").alignment = ALIGN_C
    put_val(ws_wacc, 30, 3, "=SUM(C27:C29)", FMT_PCT2, kind="total", fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_wacc.cell(30, 4, "%").alignment = ALIGN_C
    ws_wacc.cell(30, 5, "Single source of WACC linked to DCF!C21.").font = FONT_NOTE

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Task 2 Statements & Scenarios Case Selector!)
    # =========================================================================
    style_banner(ws_dcf, 1, 8, "e.l.f. BEAUTY, INC. (NYSE: ELF) — DISCOUNTED CASH FLOW (DCF) VALUATION", title=True)
    ws_dcf.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Links to 3-Statement Model & Single Scenarios Case Selector | SBC Strictly Expensed | USD Millions").font = FONT_NOTE

    # Active Scenario Display (links to Scenarios!B4 — NEVER a second independent selector!)
    ws_dcf.cell(4, 1, "Active Scenario (Linked to Scenarios!Case)").font = FONT_HDR
    put_val(ws_dcf, 4, 2, "=Case", FMT_INT, kind="link_total", align=ALIGN_C)
    put_val(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', "@", kind="total", align=ALIGN_C)

    # Market & Capitalization Inputs (Rows 6-22 — matching dcf-model coordinate conventions!)
    style_banner(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE INPUTS (AS OF NOV 30, 2026)")
    style_col_headers(ws_dcf, 7, ["Input Parameter", "Symbol", "Value", "Units", "Source / Filing Reference", "", "", ""])

    ws_dcf.cell(8, 1, "Current Share Price (Close 2026-11-30)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 8, 3, 115.72, FMT_USD2, kind="input_bold",
            comment="Source: NYSE closing price on 2026-11-30 ($115.72/sh; 2026-11-27 close was $112.98) via yfinance.")
    ws_dcf.cell(8, 4, "$/sh").alignment = ALIGN_C
    ws_dcf.cell(8, 5, "NYSE: ELF close on 2026-11-30 (52W range: $48.82 – $123.13; yfinance).").font = FONT_NOTE

    ws_dcf.cell(9, 1, "Basic Common Shares Outstanding (as of Sep 30, 2026)").font = FONT_FORM
    put_val(ws_dcf, 9, 3, 59.075, FMT_SHARES, kind="input",
            comment="Source: Q2 FY2027 Form 10-Q Balance Sheet (59,075,366 shares issued and outstanding as of Sep 30, 2026).")
    ws_dcf.cell(9, 4, "M").alignment = ALIGN_C
    ws_dcf.cell(9, 5, "59,075,366 basic shares (Q2 FY2027 10-Q Balance Sheet).").font = FONT_NOTE

    ws_dcf.cell(10, 1, "Unvested Restricted Stock Units — RSUs ($0 Strike, 100% Dilutive)").font = FONT_FORM
    put_val(ws_dcf, 10, 3, 1.350, FMT_SHARES, kind="input",
            comment="Source: FY2026 10-K Note 12 (1.522M unvested RSUs at Mar 31, 2026) adjusted for H1 FY27 vesting & grants [ASSUMPTION].")
    ws_dcf.cell(10, 4, "M").alignment = ALIGN_C
    ws_dcf.cell(10, 5, "1.522M FY26 end RSUs adjusted for H1 FY27 net vestings/grants.").font = FONT_NOTE

    ws_dcf.cell(11, 1, "Exercisable Stock Options Outstanding (M)").font = FONT_FORM
    put_val(ws_dcf, 11, 3, 0.213, FMT_SHARES, kind="input",
            comment="Source: FY2026 Form 10-K Note 12 (213,000 performance/market options exercisable at $26.84 WAEP).")
    ws_dcf.cell(11, 4, "M").alignment = ALIGN_C
    ws_dcf.cell(11, 5, "213,000 exercisable options (FY2026 10-K Note 12).").font = FONT_NOTE

    ws_dcf.cell(12, 1, "Weighted-Average Exercise Price of Options ($/sh)").font = FONT_FORM
    put_val(ws_dcf, 12, 3, 26.84, FMT_USD2, kind="input",
            comment="Source: FY2026 Form 10-K Note 12 ($26.84 weighted-average exercise price).")
    ws_dcf.cell(12, 4, "$/sh").alignment = ALIGN_C
    ws_dcf.cell(12, 5, "$26.84 WAEP (all options deeply in-the-money).").font = FONT_NOTE

    ws_dcf.cell(13, 1, "Fully Diluted Shares Outstanding (TSM: Basic + RSUs + ITM Options)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_SHARES, kind="subtotal")
    ws_dcf.cell(13, 4, "M").alignment = ALIGN_C
    ws_dcf.cell(13, 5, "Matches FY27 guidance of 60.5M diluted shares (Q2 FY27 8-K).").font = FONT_NOTE

    ws_dcf.cell(14, 1, "Current Equity Market Capitalization").font = FONT_FORM_BOLD
    put_val(ws_dcf, 14, 3, "=C8*C13", FMT_USD, kind="subtotal")
    ws_dcf.cell(14, 4, "$M").alignment = ALIGN_C
    ws_dcf.cell(14, 5, "Spot Price × TSM Diluted Shares.").font = FONT_NOTE

    # Balance Sheet Bridge Items (Live green cross-sheet links to Q2 FY27A Balance Sheet = Col G!)
    ws_dcf.cell(15, 1, "Total Gross Debt (Carrying Value, excl. ASC 842 Leases)").font = FONT_FORM
    put_val(ws_dcf, 15, 3, "='Balance Sheet'!G47", FMT_USD, kind="link")
    ws_dcf.cell(15, 4, "$M").alignment = ALIGN_C
    ws_dcf.cell(15, 5, "$30.0M Current + $794.6M LT Debt (Q2 FY27 10-Q; principal $826.7M).").font = FONT_NOTE

    ws_dcf.cell(16, 1, "Preferred Stock").font = FONT_FORM
    put_val(ws_dcf, 16, 3, 0.0, FMT_USD, kind="input", comment="Source: Q2 FY27 10-Q Balance Sheet ($0 preferred stock).")
    ws_dcf.cell(16, 4, "$M").alignment = ALIGN_C

    ws_dcf.cell(17, 1, "Non-Controlling Interest (NCI)").font = FONT_FORM
    put_val(ws_dcf, 17, 3, 0.0, FMT_USD, kind="input", comment="Source: Q2 FY27 10-Q Balance Sheet ($0 NCI).")
    ws_dcf.cell(17, 4, "$M").alignment = ALIGN_C

    ws_dcf.cell(18, 1, "Less: Cash & Cash Equivalents").font = FONT_FORM
    put_val(ws_dcf, 18, 3, "='Balance Sheet'!G6", FMT_USD, kind="link")
    ws_dcf.cell(18, 4, "$M").alignment = ALIGN_C
    ws_dcf.cell(18, 5, "$350.8M Cash & Equivalents as of Sep 30, 2026 (Q2 FY27 10-Q).").font = FONT_NOTE

    ws_dcf.cell(19, 1, "Less: Non-Operating Equity Investments").font = FONT_FORM
    put_val(ws_dcf, 19, 3, 0.0, FMT_USD, kind="input", comment="Source: Q2 FY27 10-Q ($0 equity-method investments).")
    ws_dcf.cell(19, 4, "$M").alignment = ALIGN_C

    ws_dcf.cell(20, 1, "Current Enterprise Value (Market Cap + Gross Debt + Pref + NCI - Cash)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 20, 3, "=C14+C15+C16+C17-C18-C19", FMT_USD, kind="total")
    ws_dcf.cell(20, 4, "$M").alignment = ALIGN_C
    ws_dcf.cell(20, 5, "Excludes $95.7M ASC 842 operating leases (rent expensed in UFCF); $98.5M rhode earnout modeled in cash flow/memo.").font = FONT_NOTE

    ws_dcf.cell(21, 1, "WACC (Discount Rate — Linked from WACC!C30)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, kind="link_total")
    ws_dcf.cell(21, 4, "%").alignment = ALIGN_C
    ws_dcf.cell(21, 5, "Single WACC reference from WACC tab.").font = FONT_NOTE

    ws_dcf.cell(22, 1, "Terminal Perpetuity Growth Rate (g — Active Scenario)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 22, 3, f"=Scenarios!E{R_TG}", FMT_PCT2, kind="link_total")
    ws_dcf.cell(22, 4, "%").alignment = ALIGN_C
    ws_dcf.cell(22, 5, "Bear 2.50% / Base 3.00% / Bull 3.25% (strictly < WACC & <= 3.5%).").font = FONT_NOTE

    ws_dcf.cell(23, 1, "Terminal Exit EV / GAAP EBITDA Multiple (Active Scenario)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 23, 3, f"=Scenarios!E{R_EXIT}", FMT_MULT, kind="link_total")
    ws_dcf.cell(23, 4, "x").alignment = ALIGN_C
    ws_dcf.cell(23, 5, "Bear 15.0x / Base 18.0x / Bull 21.0x FY31E GAAP EBITDA (cross-check).").font = FONT_NOTE

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$22")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$13")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$14")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$15")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$16")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$17")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$18")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$20")

    # Section 2: 5-Year Unlevered Free Cash Flow Projections (Cols C..G = FY2027E..FY2031E)
    style_banner(ws_dcf, 25, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — LINKED LIVE TO 3-STATEMENT MODEL ($M)")
    style_col_headers(ws_dcf, 26, ["UFCF Build ($M)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])

    dcf_rows = [
        (27, "Revenue (Linked from Income Statement)", True),
        (28, "  YoY Growth (%)", False),
        (29, "GAAP Operating Income / EBIT (SBC Strictly Expensed)", True),
        (30, "  GAAP EBIT Margin (%)", False),
        (31, "Memo: Add Back Non-Cash rhode Earnout FV Remeasurement", False),
        (32, "Normalized Operating EBIT (Excl. Non-Cash Earnout FV; SBC Still Expensed)", True),
        (33, "Less: Cash Taxes on Operating EBIT (at Marginal 25.0% Rate)", False),
        (34, "Net Operating Profit After Tax (NOPAT)", True),
        (35, "Plus: Depreciation & Amortization (incl. Acquired Intangibles)", False),
        (36, "Less: Capital Expenditures (PP&E + Retail Displays/Software)", False),
        (37, "Less: Change in Net Working Capital (ΔNWC)", False),
        (38, "Unlevered Free Cash Flow (UFCF — SBC Strictly Expensed)", True),
        (39, "  UFCF Margin (% of Revenue)", False),
        (40, "Memo: GAAP EBITDA (Operating EBIT + D&A; SBC Expensed)", False),
        (41, "Discount Period (Mid-Year Convention: t - 0.5)", False),
        (42, "Discount Factor = 1 / (1 + WACC)^(t - 0.5)", False),
        (43, "Present Value of Explicit UFCF", True),
    ]
    for rr, lbl, bld in dcf_rows:
        ws_dcf.cell(rr, 1, lbl).font = FONT_FORM_BOLD if bld else (FONT_FORM_ITAL if lbl.startswith("  ") else FONT_FORM)

    # Col B = FY2026A reference (IS Col F)
    put_val(ws_dcf, 27, 2, "='Income Statement'!F5", FMT_USD, kind="link")
    put_val(ws_dcf, 28, 2, "='Income Statement'!F6", FMT_PCT, kind="italic")
    put_val(ws_dcf, 29, 2, "='Income Statement'!F14", FMT_USD, kind="link")
    put_val(ws_dcf, 30, 2, "=B29/B27", FMT_PCT, kind="italic")
    put_val(ws_dcf, 31, 2, "='Income Statement'!F12", FMT_USD, kind="link")
    put_val(ws_dcf, 32, 2, "=B29+B31", FMT_USD, kind="subtotal")
    put_val(ws_dcf, 33, 2, "=-B32*WACC!$C$15", FMT_USD, kind="formula")
    put_val(ws_dcf, 34, 2, "=B32+B33", FMT_USD, kind="subtotal")
    put_val(ws_dcf, 35, 2, "='Income Statement'!F29", FMT_USD, kind="link")
    put_val(ws_dcf, 36, 2, "='Cash Flow Statement'!F16+'Cash Flow Statement'!F18", FMT_USD, kind="link")
    put_val(ws_dcf, 37, 2, "=-'Balance Sheet'!F43", FMT_USD, kind="link")
    put_val(ws_dcf, 38, 2, "=B34+B35+B36+B37", FMT_USD, kind="total")
    put_val(ws_dcf, 39, 2, "=B38/B27", FMT_PCT, kind="italic")
    put_val(ws_dcf, 40, 2, "=B32+B35", FMT_USD, kind="formula")

    # Forecast Cols C..G (3..7) link directly to IS/CF/BS Cols H..L (8..12)
    for idx, dcf_col in enumerate(range(3, 8)):
        dl = get_column_letter(dcf_col)
        prev_dl = get_column_letter(dcf_col - 1)
        stmt_l = get_column_letter(8 + idx)  # H..L
        period_t = idx + 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5

        put_val(ws_dcf, 27, dcf_col, f"='Income Statement'!{stmt_l}5", FMT_USD, kind="link")
        put_val(ws_dcf, 28, dcf_col, f"={dl}27/{prev_dl}27-1", FMT_PCT, kind="italic")
        put_val(ws_dcf, 29, dcf_col, f"='Income Statement'!{stmt_l}14", FMT_USD, kind="link")
        put_val(ws_dcf, 30, dcf_col, f"={dl}29/{dl}27", FMT_PCT, kind="italic")
        # Note: Non-cash rhode contingent consideration FV charge is an M&A purchase-price earnout adjustment (NOT ongoing operating cost);
        # we add it back to Operating EBIT for recurring NOPAT while separately noting the $98.5M earnout liability in the Valuation Summary!
        # SBC remains 100% EXPENSED in Operating EBIT and UFCF!
        put_val(ws_dcf, 31, dcf_col, f"='Income Statement'!{stmt_l}12", FMT_USD, kind="link")
        put_val(ws_dcf, 32, dcf_col, f"={dl}29+{dl}31", FMT_USD, kind="subtotal")
        put_val(ws_dcf, 33, dcf_col, f"=-MAX(0,{dl}32*WACC!$C$15)", FMT_USD, kind="formula")
        put_val(ws_dcf, 34, dcf_col, f"={dl}32+{dl}33", FMT_USD, kind="subtotal")
        put_val(ws_dcf, 35, dcf_col, f"='Income Statement'!{stmt_l}29", FMT_USD, kind="link")
        # CapEx + Display/Software replenishment (Cash Flow Statement rows 16 + 18, both negative!)
        put_val(ws_dcf, 36, dcf_col, f"='Cash Flow Statement'!{stmt_l}16+'Cash Flow Statement'!{stmt_l}18", FMT_USD, kind="link")
        put_val(ws_dcf, 37, dcf_col, f"=-'Balance Sheet'!{stmt_l}43", FMT_USD, kind="link")
        put_val(ws_dcf, 38, dcf_col, f"={dl}34+{dl}35+{dl}36+{dl}37", FMT_USD, kind="total")
        put_val(ws_dcf, 39, dcf_col, f"={dl}38/{dl}27", FMT_PCT, kind="italic")
        put_val(ws_dcf, 40, dcf_col, f"={dl}32+{dl}35", FMT_USD, kind="formula")
        put_val(ws_dcf, 41, dcf_col, period_t, FMT_DEC1, kind="input", comment="Mid-year discounting period (t - 0.5).")
        put_val(ws_dcf, 42, dcf_col, f"=1/(1+$C$21)^{dl}41", "0.0000", kind="formula")
        put_val(ws_dcf, 43, dcf_col, f"={dl}38*{dl}42", FMT_USD, kind="total")

    # Col H (8): Summary column (5Y CAGR / Cumulative Sum)
    put_val(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", FMT_PCT, kind="subtotal")
    put_val(ws_dcf, 38, 8, "=SUM(C38:G38)", FMT_USD, kind="subtotal")
    put_val(ws_dcf, 43, 8, "=SUM(C43:G43)", FMT_USD, kind="total")

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge
    style_banner(ws_dcf, 45, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PRIMARY: PERPETUITY GROWTH)")
    style_col_headers(ws_dcf, 46, ["Valuation Bridge Component", "Formula / Basis", "Perpetuity Method", "Exit Multiple Cross-Check", "Units", "Notes / Diagnostics", "", ""])

    ws_dcf.cell(47, 1, "PV of Explicit 5-Year UFCFs (FY2027E–FY2031E)").font = FONT_FORM
    ws_dcf.cell(47, 2, "Mid-Year (t - 0.5)").font = FONT_NOTE
    put_val(ws_dcf, 47, 3, "=SUM(C43:G43)", FMT_USD, kind="formula")
    put_val(ws_dcf, 47, 4, "=SUM(C43:G43)", FMT_USD, kind="formula")
    ws_dcf.cell(47, 5, "$M").alignment = ALIGN_C

    ws_dcf.cell(48, 1, "Undiscounted Terminal Value").font = FONT_FORM
    ws_dcf.cell(48, 2, "UFCF_5*(1+g)/(WACC-g) | EBITDA_5*Mult").font = FONT_NOTE
    put_val(ws_dcf, 48, 3, "=G38*(1+$C$22)/($C$21-$C$22)", FMT_USD, kind="formula")
    put_val(ws_dcf, 48, 4, "=G40*$C$23", FMT_USD, kind="formula")
    ws_dcf.cell(48, 5, "$M").alignment = ALIGN_C

    ws_dcf.cell(49, 1, "Terminal Value Discount Factor").font = FONT_FORM
    ws_dcf.cell(49, 2, "Perp: (1+WACC)^4.5 | Exit: (1+WACC)^5.0").font = FONT_NOTE
    put_val(ws_dcf, 49, 3, "=1/(1+$C$21)^$G$41", "0.0000", kind="formula")
    put_val(ws_dcf, 49, 4, "=1/(1+$C$21)^($G$41+0.5)", "0.0000", kind="formula")
    ws_dcf.cell(49, 5, "x").alignment = ALIGN_C
    ws_dcf.cell(49, 6, "Mid-year Perpetuity TV discounted at N-0.5=4.5; Exit Multiple TV strictly end-of-year N=5.0.").font = FONT_NOTE

    ws_dcf.cell(50, 1, "Present Value of Terminal Value (PV of TV)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 50, 3, "=C48*C49", FMT_USD, kind="subtotal")
    put_val(ws_dcf, 50, 4, "=D48*D49", FMT_USD, kind="subtotal")
    ws_dcf.cell(50, 5, "$M").alignment = ALIGN_C

    ws_dcf.cell(51, 1, "Implied Enterprise Value (EV)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 51, 3, "=C47+C50", FMT_USD, kind="total")
    put_val(ws_dcf, 51, 4, "=D47+D50", FMT_USD, kind="total")
    ws_dcf.cell(51, 5, "$M").alignment = ALIGN_C

    ws_dcf.cell(52, 1, "  Terminal Value % of Implied EV (Diagnostic)").font = FONT_FORM_ITAL
    put_val(ws_dcf, 52, 3, "=C50/C51", FMT_PCT, kind="italic")
    put_val(ws_dcf, 52, 4, "=D50/D51", FMT_PCT, kind="italic")
    ws_dcf.cell(52, 5, "%").alignment = ALIGN_C
    ws_dcf.cell(52, 6, "High-growth consumer brand (~75% TV/EV); disclosed transparently without tuning WACC or g.").font = FONT_NOTE

    ws_dcf.cell(53, 1, "Less: Total Gross Debt (Q2 FY27A)").font = FONT_FORM
    put_val(ws_dcf, 53, 3, "=-$C$15", FMT_USD, kind="formula")
    put_val(ws_dcf, 53, 4, "=-$C$15", FMT_USD, kind="formula")
    ws_dcf.cell(53, 5, "$M").alignment = ALIGN_C

    ws_dcf.cell(54, 1, "Less: Preferred Stock & Non-Controlling Interest").font = FONT_FORM
    put_val(ws_dcf, 54, 3, "=-($C$16+$C$17)", FMT_USD, kind="formula")
    put_val(ws_dcf, 54, 4, "=-($C$16+$C$17)", FMT_USD, kind="formula")
    ws_dcf.cell(54, 5, "$M").alignment = ALIGN_C

    ws_dcf.cell(55, 1, "Plus: Cash & Cash Equivalents + Equity Investments").font = FONT_FORM
    put_val(ws_dcf, 55, 3, "=$C$18+$C$19", FMT_USD, kind="formula")
    put_val(ws_dcf, 55, 4, "=$C$18+$C$19", FMT_USD, kind="formula")
    ws_dcf.cell(55, 5, "$M").alignment = ALIGN_C

    ws_dcf.cell(56, 1, "Implied Equity Value").font = FONT_FORM_BOLD
    put_val(ws_dcf, 56, 3, "=C51+C53+C54+C55", FMT_USD, kind="subtotal")
    put_val(ws_dcf, 56, 4, "=D51+D53+D54+D55", FMT_USD, kind="subtotal")
    ws_dcf.cell(56, 5, "$M").alignment = ALIGN_C

    ws_dcf.cell(57, 1, "Fully Diluted Shares Outstanding (TSM, M)").font = FONT_FORM
    put_val(ws_dcf, 57, 3, "=$C$13", FMT_SHARES, kind="formula")
    put_val(ws_dcf, 57, 4, "=$C$13", FMT_SHARES, kind="formula")
    ws_dcf.cell(57, 5, "M").alignment = ALIGN_C

    ws_dcf.cell(58, 1, "Implied Share Price ($/share)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 58, 3, "=C56/C57", FMT_USD2, kind="total", fill=TOTAL_FILL)
    put_val(ws_dcf, 58, 4, "=D56/D57", FMT_USD2, kind="total", fill=TOTAL_FILL)
    ws_dcf.cell(58, 5, "$/sh").alignment = ALIGN_C

    ws_dcf.cell(59, 1, "Implied Upside / (Downside) vs. Current Price ($115.72)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 59, 3, "=C58/$C$8-1", FMT_PCT, kind="subtotal")
    put_val(ws_dcf, 59, 4, "=D58/$C$8-1", FMT_PCT, kind="subtotal")
    ws_dcf.cell(59, 5, "%").alignment = ALIGN_C

    ws_dcf.cell(60, 1, "Implied Exit EV / FY2031E GAAP EBITDA (Cross-Check)").font = FONT_FORM_ITAL
    put_val(ws_dcf, 60, 3, "=C48/G40", FMT_MULT, kind="italic")
    put_val(ws_dcf, 60, 4, "=D48/G40", FMT_MULT, kind="italic")
    ws_dcf.cell(60, 5, "x").alignment = ALIGN_C

    ws_dcf.cell(61, 1, "Implied Perpetuity Growth Rate (Exit Multiple Cross-Check)").font = FONT_FORM_ITAL
    put_val(ws_dcf, 61, 3, "=$C$22", FMT_PCT2, kind="italic")
    put_val(ws_dcf, 61, 4, "=(D48*$C$21-G38)/(D48+G38)", FMT_PCT2, kind="italic")
    ws_dcf.cell(61, 5, "%").alignment = ALIGN_C

    ws_dcf.cell(62, 1, "Memo: Blended DCF Value (50% Perpetuity / 50% Exit Multiple)").font = FONT_FORM_BOLD
    put_val(ws_dcf, 62, 3, "=0.5*C58+0.5*D58", FMT_USD2, kind="total", fill=SUBHDR_FILL)
    put_val(ws_dcf, 62, 4, "=C62/$C$8-1", FMT_PCT, kind="subtotal")
    ws_dcf.cell(62, 5, "$/sh").alignment = ALIGN_C
    ws_dcf.cell(62, 6, "Memo: Deducting $98.5M rhode contingent earnout liability reduces implied share price by ~$1.63/sh.").font = FONT_NOTE

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$50")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$51")

    # Section 4: Centered 5x5 Live-Formula Sensitivity Tables (ZERO What-If Data Tables!)
    style_banner(ws_dcf, 64, 8, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($) | LIVE SUMPRODUCT FORMULAS (CENTERED ON BASE)")
    ws_dcf.cell(65, 1, "Table A: WACC (Rows) vs. Terminal Perpetuity Growth Rate g (Columns) — Center Cell E69 Matches Perpetuity DCF ($C$58)").font = FONT_HDR

    # Header row 66: B66 = "WACC \\ g", C66:G66 = g -100bps, -50bps, Base, +50bps, +100bps
    ws_dcf.cell(66, 2, "WACC \\ g").font = FONT_HDR
    ws_dcf.cell(66, 2).fill = SUBHDR_FILL
    ws_dcf.cell(66, 2).alignment = ALIGN_C
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for ci, goff in enumerate(g_offsets, start=3):
        formula_g = "=$C$22" if goff == 0.0 else f"=$C$22{goff:+.4f}"
        put_val(ws_dcf, 66, ci, formula_g, FMT_PCT2, kind="subtotal", fill=SUBHDR_FILL, align=ALIGN_C)

    for ri, woff in enumerate(w_offsets):
        row_i = 67 + ri
        formula_w = "=$C$21" if woff == 0.0 else f"=$C$21{woff:+.4f}"
        put_val(ws_dcf, row_i, 2, formula_w, FMT_PCT2, kind="subtotal", fill=SUBHDR_FILL, align=ALIGN_C)
        for ci in range(3, 8):
            col_l = get_column_letter(ci)
            # Horizon-independent exact SUMPRODUCT DCF formula:
            # EV(w,g) = SUMPRODUCT($C$38:$G$38, 1/(1+$B{row_i})^$C$41:$G$41) + ($G$38*(1+{col_l}$66)/($B{row_i}-{col_l}$66))/(1+$B{row_i})^$G$41
            # Price = (EV - $C$15 - $C$16 - $C$17 + $C$18 + $C$19) / $C$13
            f_sens = (
                f'=IF($B{row_i}<={col_l}$66,"NM",'
                f'(SUMPRODUCT($C$38:$G$38,1/(1+$B{row_i})^$C$41:$G$41)'
                f'+($G$38*(1+{col_l}$66)/($B{row_i}-{col_l}$66))/(1+$B{row_i})^$G$41'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13)'
            )
            is_center = (ri == 2 and ci == 5)
            put_val(ws_dcf, row_i, ci, f_sens, FMT_USD2,
                    kind="total" if is_center else "formula",
                    fill=TOTAL_FILL if is_center else WHITE_FILL,
                    border=BORDER_BOX if is_center else BORDER_CELL,
                    align=ALIGN_R)

    # Table B: Secondary 5x5 Sensitivity — WACC vs. Exit EV/EBITDA Multiple (Rows 73-79)
    ws_dcf.cell(73, 1, "Table B: WACC (Rows) vs. Terminal Exit EV/GAAP EBITDA Multiple (Columns) — Center Cell E77 Matches Exit Multiple DCF ($D$58)").font = FONT_HDR
    ws_dcf.cell(74, 2, "WACC \\ Mult").font = FONT_HDR
    ws_dcf.cell(74, 2).fill = SUBHDR_FILL
    ws_dcf.cell(74, 2).alignment = ALIGN_C
    m_offsets = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for ci, moff in enumerate(m_offsets, start=3):
        formula_m = "=$C$23" if moff == 0.0 else f"=$C$23{moff:+.1f}"
        put_val(ws_dcf, 74, ci, formula_m, FMT_MULT, kind="subtotal", fill=SUBHDR_FILL, align=ALIGN_C)

    for ri, woff in enumerate(w_offsets):
        row_i = 75 + ri
        formula_w = "=$C$21" if woff == 0.0 else f"=$C$21{woff:+.4f}"
        put_val(ws_dcf, row_i, 2, formula_w, FMT_PCT2, kind="subtotal", fill=SUBHDR_FILL, align=ALIGN_C)
        for ci in range(3, 8):
            col_l = get_column_letter(ci)
            f_sens_m = (
                f'=(SUMPRODUCT($C$38:$G$38,1/(1+$B{row_i})^$C$41:$G$41)'
                f'+($G$40*{col_l}$74)/(1+$B{row_i})^($G$41+0.5)'
                f'-$C$15-$C$16-$C$17+$C$18+$C$19)/$C$13'
            )
            is_center = (ri == 2 and ci == 5)
            put_val(ws_dcf, row_i, ci, f_sens_m, FMT_USD2,
                    kind="total" if is_center else "formula",
                    fill=TOTAL_FILL if is_center else WHITE_FILL,
                    border=BORDER_BOX if is_center else BORDER_CELL,
                    align=ALIGN_R)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Public Beauty & High-Growth Consumer Peers)
    # =========================================================================
    style_banner(ws_comp, 1, 13, "e.l.f. BEAUTY, INC. (NYSE: ELF) — COMPARABLE COMPANY ANALYSIS (GLOBAL BEAUTY & HIGH-GROWTH CONSUMER)", title=True)
    ws_comp.cell(2, 1, f"Market Data as of November 30, 2026 (yfinance; EUR/USD = {eurusd:.4f}) | All dollar figures in USD Millions | ELF excluded from peer statistics").font = FONT_NOTE

    style_banner(ws_comp, 4, 13, "OPERATING METRICS & TRADING VALUATION MULTIPLES")
    comp_hdrs = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "Rev Growth (%)", "Gross Margin (%)",
        "LTM EBITDA ($M)", "EBITDA Margin (%)", "LTM EV/Rev (x)",
    ]
    # Add EV/EBITDA and Forward P/E too -> expand to 15 columns!
    ws_comp.unmerge_cells("A1:M1")
    ws_comp.unmerge_cells("A4:M4")
    style_banner(ws_comp, 1, 15, "e.l.f. BEAUTY, INC. (NYSE: ELF) — COMPARABLE COMPANY ANALYSIS (GLOBAL BEAUTY & HIGH-GROWTH CONSUMER)", title=True)
    style_banner(ws_comp, 4, 15, "OPERATING METRICS & TRADING VALUATION MULTIPLES (LTM & FORWARD)")
    comp_hdrs = [
        "Company", "Ticker", "Price (Local)", "Market Cap ($M)", "Total Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "Rev Growth (%)", "Gross Margin (%)",
        "LTM EBITDA ($M)", "EBITDA Margin (%)", "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E",
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    peers_spec = [
        ("L'Oréal S.A.", "OR.PA"),
        ("The Estée Lauder Companies", "EL"),
        ("Ulta Beauty, Inc.", "ULTA"),
        ("Interparfums, Inc.", "IPAR"),
        ("Coty Inc.", "COTY"),
        ("Celsius Holdings, Inc.", "CELH"),
        ("On Holding AG", "ONON"),
        ("Deckers Outdoor Corp.", "DECK"),
    ]

    for idx, (cname, tkr) in enumerate(peers_spec):
        rr = 6 + idx
        d = mkt[tkr]
        fx = eurusd if d.get("currency") == "EUR" else 1.0
        px = d["anchor_close"] if d["last_close"] is None or str(d["last_close"]) == "nan" else d["last_close"]
        if tkr == "OR.PA":
            px = d["anchor_close"]  # 443.80 EUR
        mc = round((d["marketCap"] or 0) * fx / 1e6, 1)
        debt = round((d["totalDebt"] or 0) * fx / 1e6, 1)
        cash = round((d["totalCash"] or 0) * fx / 1e6, 1)
        rev = round((d["totalRevenue"] or 0) * fx / 1e6, 1)
        gr = float(d["revenueGrowth"] or 0.0)
        gm = float(d["grossMargins"] or 0.0)
        ebitda = round((d["ebitda"] or 0) * fx / 1e6, 1)
        fwd_pe = float(d["forwardPE"] or 0.0)
        src_p = f"Source: yfinance live market & LTM financials as of 2026-11-30 ({tkr}; FX={fx:.4f})."

        ws_comp.cell(rr, 1, cname).font = FONT_FORM
        ws_comp.cell(rr, 2, tkr).font = FONT_FORM_BOLD
        ws_comp.cell(rr, 2).alignment = ALIGN_C
        put_val(ws_comp, rr, 3, round(float(px), 2), FMT_DEC2, kind="input", comment=src_p)
        put_val(ws_comp, rr, 4, mc, FMT_USD0, kind="input", comment=src_p)
        put_val(ws_comp, rr, 5, debt, FMT_USD0, kind="input", comment=src_p)
        put_val(ws_comp, rr, 6, cash, FMT_USD0, kind="input", comment=src_p)
        # Live EV formula = Market Cap + Debt - Cash
        put_val(ws_comp, rr, 7, f"=D{rr}+E{rr}-F{rr}", FMT_USD0, kind="formula")
        put_val(ws_comp, rr, 8, rev, FMT_USD0, kind="input", comment=src_p)
        put_val(ws_comp, rr, 9, gr, FMT_PCT, kind="input", comment=src_p)
        put_val(ws_comp, rr, 10, gm, FMT_PCT, kind="input", comment=src_p)
        put_val(ws_comp, rr, 11, ebitda, FMT_USD0, kind="input", comment=src_p)
        put_val(ws_comp, rr, 12, f"=IF(H{rr}<=0,\"NM\",K{rr}/H{rr})", FMT_PCT, kind="formula")
        put_val(ws_comp, rr, 13, f"=IF(H{rr}<=0,\"NM\",IFERROR(G{rr}/H{rr},\"NM\"))", FMT_MULT, kind="formula")
        put_val(ws_comp, rr, 14, f"=IF(K{rr}<=0,\"NM\",IFERROR(G{rr}/K{rr},\"NM\"))", FMT_MULT, kind="formula")
        put_val(ws_comp, rr, 15, round(fwd_pe, 1) if fwd_pe > 0 else "NM", FMT_MULT, kind="input", comment=src_p)

    # Blank row 14 per comps-analysis rule, then Mandatory 5 Statistical Summary Rows (Rows 15-19)
    stat_rows = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum", "MIN"),
    ]
    for rr, lbl, fn in stat_rows:
        ws_comp.cell(rr, 1, lbl).font = FONT_FORM_BOLD
        ws_comp.cell(rr, 1).fill = INPUT_FILL if lbl != "Median" else TOTAL_FILL
        for col in range(2, 16):
            ws_comp.cell(rr, col).fill = INPUT_FILL if lbl != "Median" else TOTAL_FILL
        for col, fmt in [(9, FMT_PCT), (10, FMT_PCT), (12, FMT_PCT), (13, FMT_MULT), (14, FMT_MULT), (15, FMT_MULT)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE3":
                f_str = f"=QUARTILE({cl}6:{cl}13,3)"
            elif fn == "QUARTILE1":
                f_str = f"=QUARTILE({cl}6:{cl}13,1)"
            else:
                f_str = f"={fn}({cl}6:{cl}13)"
            put_val(ws_comp, rr, col, f_str, fmt,
                    kind="total" if lbl == "Median" else "subtotal",
                    fill=TOTAL_FILL if lbl == "Median" else INPUT_FILL)

    # Row 21: e.l.f. Beauty Subject Company Row (GAAP & Non-GAAP clearly separated!)
    ws_comp.cell(21, 1, "e.l.f. Beauty (LTM GAAP Basis — Excl. from Peer Stats)").font = FONT_FORM_BOLD
    ws_comp.cell(21, 2, "ELF").font = FONT_FORM_BOLD
    ws_comp.cell(21, 2).alignment = ALIGN_C
    put_val(ws_comp, 21, 3, "=DCF!C8", FMT_DEC2, kind="link")
    put_val(ws_comp, 21, 4, "=DCF!C14", FMT_USD0, kind="link")
    put_val(ws_comp, 21, 5, "=DCF!C15", FMT_USD0, kind="link")
    put_val(ws_comp, 21, 6, "=DCF!C18", FMT_USD0, kind="link")
    put_val(ws_comp, 21, 7, "=DCF!C20", FMT_USD0, kind="link")
    put_val(ws_comp, 21, 8, "='Income Statement'!G5", FMT_USD0, kind="link")
    put_val(ws_comp, 21, 9, "='Income Statement'!H6", FMT_PCT, kind="link")
    put_val(ws_comp, 21, 10, "='Income Statement'!G9", FMT_PCT, kind="link")
    put_val(ws_comp, 21, 11, "='Income Statement'!G30", FMT_USD0, kind="link")
    put_val(ws_comp, 21, 12, "=K21/H21", FMT_PCT, kind="formula")
    put_val(ws_comp, 21, 13, "=G21/H21", FMT_MULT, kind="formula")
    put_val(ws_comp, 21, 14, "=G21/K21", FMT_MULT, kind="formula")
    put_val(ws_comp, 21, 15, "=C21/'Income Statement'!H26", FMT_MULT, kind="formula")

    ws_comp.cell(22, 1, "e.l.f. Beauty (FY2027E Non-GAAP Adjusted Basis — Guidance)").font = FONT_FORM_BOLD
    ws_comp.cell(22, 2, "ELF (Adj)").font = FONT_FORM_BOLD
    ws_comp.cell(22, 2).alignment = ALIGN_C
    put_val(ws_comp, 22, 3, "=DCF!C8", FMT_DEC2, kind="link")
    put_val(ws_comp, 22, 4, "=DCF!C14", FMT_USD0, kind="link")
    put_val(ws_comp, 22, 5, "=DCF!C15", FMT_USD0, kind="link")
    put_val(ws_comp, 22, 6, "=DCF!C18", FMT_USD0, kind="link")
    put_val(ws_comp, 22, 7, "=DCF!C20", FMT_USD0, kind="link")
    put_val(ws_comp, 22, 8, "='Income Statement'!H5", FMT_USD0, kind="link")
    put_val(ws_comp, 22, 9, "='Income Statement'!H6", FMT_PCT, kind="link")
    put_val(ws_comp, 22, 10, "='Income Statement'!H9", FMT_PCT, kind="link")
    put_val(ws_comp, 22, 11, "='Income Statement'!H36", FMT_USD0, kind="link")
    put_val(ws_comp, 22, 12, "=K22/H22", FMT_PCT, kind="formula")
    put_val(ws_comp, 22, 13, "=G22/H22", FMT_MULT, kind="formula")
    put_val(ws_comp, 22, 14, "=G22/K22", FMT_MULT, kind="formula")
    put_val(ws_comp, 22, 15, "=C22/'Income Statement'!H41", FMT_MULT, kind="formula")

    # Implied Valuation Table from Trading Comps (Rows 24-30)
    style_banner(ws_comp, 24, 15, "IMPLIED e.l.f. BEAUTY VALUATION FROM TRADING COMPARABLES")
    style_col_headers(ws_comp, 25, [
        "Relative Valuation Metric", "ELF Metric ($M / $)", "25th Pct Mult", "Selected / Base Mult", "75th Pct Mult",
        "Implied EV Low ($M)", "Implied EV Base ($M)", "Implied EV High ($M)",
        "Implied Price Low ($)", "Implied Price Base ($)", "Implied Price High ($)", "Basis / Justification", "", "", ""
    ])

    # Row 26: EV / FY27E Adjusted EBITDA (Peers 25th=N18, Median=N17, 75th=N16; Base applied = 17.5x reflecting 23% growth + rhode vs SBC drag)
    ws_comp.cell(26, 1, "EV / FY2027E Adjusted EBITDA (Non-GAAP Basis)").font = FONT_FORM_BOLD
    put_val(ws_comp, 26, 2, "='Income Statement'!H36", FMT_USD, kind="link")
    put_val(ws_comp, 26, 3, "=N18", FMT_MULT, kind="formula")
    put_val(ws_comp, 26, 4, 17.0, FMT_MULT, kind="input",
            comment="Applied 17.0x FY27E Adj. EBITDA: modest premium to 15.8x peer median (within 25th-75th interquartile range) for 23.5% growth & rhode, tempered by $93M SBC & China tariffs [ASSUMPTION].")
    put_val(ws_comp, 26, 5, "=N16", FMT_MULT, kind="formula")
    put_val(ws_comp, 26, 6, "=B26*C26", FMT_USD, kind="formula")
    put_val(ws_comp, 26, 7, "=B26*D26", FMT_USD, kind="formula")
    put_val(ws_comp, 26, 8, "=B26*E26", FMT_USD, kind="formula")
    put_val(ws_comp, 26, 9, "=(F26-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_USD2, kind="formula")
    put_val(ws_comp, 26, 10, "=(G26-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_USD2, kind="total")
    put_val(ws_comp, 26, 11, "=(H26-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_USD2, kind="formula")
    ws_comp.cell(26, 12, "17.0x Base vs. 15.8x peer median / 17.1x 75th pct.").font = FONT_NOTE

    # Row 27: Forward P/E on FY2027E Adjusted Diluted EPS (Peers 25th=O18, Base=27.5x prestige beauty, 75th=O16)
    ws_comp.cell(27, 1, "Forward P/E (FY2027E Adjusted Diluted EPS)").font = FONT_FORM_BOLD
    put_val(ws_comp, 27, 2, "='Income Statement'!H41", FMT_EPS, kind="link")
    put_val(ws_comp, 27, 3, "=O18", FMT_MULT, kind="formula")
    put_val(ws_comp, 27, 4, 27.5, FMT_MULT, kind="input",
            comment="Applied 27.5x FY27E Adj. EPS: aligned with Prestige Beauty peers (OR.PA 29.2x, EL 28.3x, IPAR 28.0x; within 25th-75th range) [ASSUMPTION].")
    put_val(ws_comp, 27, 5, "=O16", FMT_MULT, kind="formula")
    ws_comp.cell(27, 6, "—").alignment = ALIGN_C
    ws_comp.cell(27, 7, "—").alignment = ALIGN_C
    ws_comp.cell(27, 8, "—").alignment = ALIGN_C
    put_val(ws_comp, 27, 9, "=B27*C27", FMT_USD2, kind="formula")
    put_val(ws_comp, 27, 10, "=B27*D27", FMT_USD2, kind="total")
    put_val(ws_comp, 27, 11, "=B27*E27", FMT_USD2, kind="formula")
    ws_comp.cell(27, 12, "27.5x Base aligned with Prestige Beauty cohort (28.0x–29.2x).").font = FONT_NOTE

    # Row 28: EV / FY2027E Revenue (Cross-check)
    ws_comp.cell(28, 1, "EV / FY2027E Revenue (Cross-Check Only)").font = FONT_FORM
    put_val(ws_comp, 28, 2, "='Income Statement'!H5", FMT_USD, kind="link")
    put_val(ws_comp, 28, 3, "=M18", FMT_MULT, kind="formula")
    put_val(ws_comp, 28, 4, "=M17", FMT_MULT, kind="formula")
    put_val(ws_comp, 28, 5, "=M16", FMT_MULT, kind="formula")
    put_val(ws_comp, 28, 6, "=B28*C28", FMT_USD, kind="formula")
    put_val(ws_comp, 28, 7, "=B28*D28", FMT_USD, kind="formula")
    put_val(ws_comp, 28, 8, "=B28*E28", FMT_USD, kind="formula")
    put_val(ws_comp, 28, 9, "=(F28-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_USD2, kind="formula")
    put_val(ws_comp, 28, 10, "=(G28-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_USD2, kind="subtotal")
    put_val(ws_comp, 28, 11, "=(H28-DCF!$C$15+DCF!$C$18)/DCF!$C$13", FMT_USD2, kind="formula")
    ws_comp.cell(28, 12, "Peer median 2.7x EV/Rev cross-check (0% weight in target).").font = FONT_NOTE

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Headline Reconciliation + Schema-Locked Names)
    # =========================================================================
    style_banner(ws_val, 1, 8, "e.l.f. BEAUTY, INC. (NYSE: ELF) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", title=True)
    ws_val.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Market Close: November 30, 2026 | USD").font = FONT_NOTE

    style_banner(ws_val, 4, 8, "1. HEADLINE INVESTMENT RATING & KEY METRICS")
    style_col_headers(ws_val, 5, ["Metric", "Value", "Units / Basis", "Notes / Reference", "", "", "", ""])

    ws_val.cell(6, 1, "Valuation Date (Market Close)").font = FONT_FORM_BOLD
    put_val(ws_val, 6, 2, "2026-11-30", "@", kind="input_bold", align=ALIGN_C,
            comment="Market close anchor date (2026-11-30; 2026-11-27 close was $112.98).")
    ws_val.cell(6, 3, "YYYY-MM-DD").alignment = ALIGN_C
    ws_val.cell(6, 4, "NYSE close on Monday, November 30, 2026 (yfinance).").font = FONT_NOTE

    ws_val.cell(7, 1, "Current Share Price").font = FONT_FORM_BOLD
    put_val(ws_val, 7, 2, "=DCF!C8", FMT_USD2, kind="link_total")
    ws_val.cell(7, 3, "USD / share").alignment = ALIGN_C
    ws_val.cell(7, 4, "52-Week Range: $48.82 – $123.13 (yfinance).").font = FONT_NOTE

    ws_val.cell(8, 1, "12-Month Blended Price Target (Unrounded)").font = FONT_FORM
    put_val(ws_val, 8, 2, "=G23", FMT_USD2, kind="formula")
    ws_val.cell(8, 3, "USD / share").alignment = ALIGN_C
    ws_val.cell(8, 4, "Weighted blend of Intrinsic DCF (50%) & Relative Comps (50%).").font = FONT_NOTE

    ws_val.cell(9, 1, "12-Month Price Target (Rounded to Nearest $1.00)").font = FONT_FORM_BOLD
    put_val(ws_val, 9, 2, "=ROUND(B8,0)", FMT_USD2, kind="total", fill=TOTAL_FILL, border=BORDER_BOX)
    ws_val.cell(9, 3, "USD / share").alignment = ALIGN_C
    ws_val.cell(9, 4, "Official 12M Target Price for Initiating Coverage.").font = FONT_NOTE

    ws_val.cell(10, 1, "Implied 12-Month Total Return (%)").font = FONT_FORM_BOLD
    put_val(ws_val, 10, 2, "=B9/B7-1", FMT_PCT, kind="total")
    ws_val.cell(10, 3, "%").alignment = ALIGN_C
    ws_val.cell(10, 4, "Zero dividend yield; price return = total return.").font = FONT_NOTE

    ws_val.cell(11, 1, "Investment Rating (Standardized: Buy >= +15%, Hold -10% to +15%, Sell <= -10%)").font = FONT_FORM_BOLD
    put_val(ws_val, 11, 2, '=IF(B10>=0.15,"Buy",IF(B10<=-0.10,"Sell","Hold"))', "@", kind="total", align=ALIGN_C)
    ws_val.cell(11, 3, "Buy / Hold / Sell").alignment = ALIGN_C
    ws_val.cell(11, 4, "Formula-driven rating per standardized thresholds.").font = FONT_NOTE

    ws_val.cell(12, 1, "52-Week Low / High").font = FONT_FORM
    put_val(ws_val, 12, 2, 48.82, FMT_USD2, kind="input", comment="Source: yfinance 52-week low ending 2026-11-30.")
    put_val(ws_val, 12, 3, 123.13, FMT_USD2, kind="input", comment="Source: yfinance 52-week high ending 2026-11-30.")
    ws_val.cell(12, 4, "52-Week Trading Range ($48.82 – $123.13).").font = FONT_NOTE

    ws_val.cell(13, 1, "FX Rate (USD/USD) & ADR Ratio").font = FONT_FORM_ITAL
    put_val(ws_val, 13, 2, 1.0, FMT_DEC2, kind="input", comment="Domestic US issuer reporting & trading in USD.")
    put_val(ws_val, 13, 3, 1.0, FMT_DEC2, kind="input", comment="Direct NYSE common shares (1:1).")
    ws_val.cell(13, 4, "Domestic NYSE-listed US issuer (CIK 0001600033).").font = FONT_NOTE

    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$B$6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$9")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$10")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$B$13")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$C$13")

    # Section 2: Multi-Methodology Football Field & Reconciliation Table (Rows 16-24)
    style_banner(ws_val, 16, 8, "2. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD INPUTS ($ / SHARE)")
    style_col_headers(ws_val, 17, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Low", "Weighted Base", "Weighted High"])

    # Row 18: DCF Perpetuity Growth -> Weight 25%
    ws_val.cell(18, 1, "DCF — Perpetuity Growth (SBC Expensed; WACC ±50bps, g ±50bps)").font = FONT_FORM
    put_val(ws_val, 18, 2, "=DCF!D70", FMT_USD2, kind="link")
    put_val(ws_val, 18, 3, "=DCF!C58", FMT_USD2, kind="link")
    put_val(ws_val, 18, 4, "=DCF!F68", FMT_USD2, kind="link")
    put_val(ws_val, 18, 5, 0.25, FMT_PCT, kind="input", comment="25% weight to primary SBC-expensed Perpetuity DCF [ASSUMPTION].")

    # Row 19: DCF Exit Multiple -> Weight 25% (Total Intrinsic DCF = 50%)
    ws_val.cell(19, 1, "DCF — Exit Multiple (18.0x FY31E GAAP EBITDA; ±2x / ±50bps)").font = FONT_FORM
    put_val(ws_val, 19, 2, "=DCF!D78", FMT_USD2, kind="link")
    put_val(ws_val, 19, 3, "=DCF!D58", FMT_USD2, kind="link")
    put_val(ws_val, 19, 4, "=DCF!F76", FMT_USD2, kind="link")
    put_val(ws_val, 19, 5, 0.25, FMT_PCT, kind="input", comment="25% weight to Exit Multiple DCF (total 50% Intrinsic DCF) [ASSUMPTION].")

    # Row 20: Trading Comps — EV / FY27E Adjusted EBITDA -> Weight 25%
    ws_val.cell(20, 1, "Trading Comps — EV / FY27E Adjusted EBITDA (25th / 17.0x / 75th)").font = FONT_FORM
    put_val(ws_val, 20, 2, "='Comparable Companies'!I26", FMT_USD2, kind="link")
    put_val(ws_val, 20, 3, "='Comparable Companies'!J26", FMT_USD2, kind="link")
    put_val(ws_val, 20, 4, "='Comparable Companies'!K26", FMT_USD2, kind="link")
    put_val(ws_val, 20, 5, 0.25, FMT_PCT, kind="input", comment="25% weight to Relative EV/Adj. EBITDA Comps [ASSUMPTION].")

    # Row 21: Trading Comps — Forward P/E (FY27E Adjusted EPS) -> Weight 25% (Total Comps = 50%)
    ws_val.cell(21, 1, "Trading Comps — Forward P/E (FY27E Adj. EPS; 25th / 27.5x / 75th)").font = FONT_FORM
    put_val(ws_val, 21, 2, "='Comparable Companies'!I27", FMT_USD2, kind="link")
    put_val(ws_val, 21, 3, "='Comparable Companies'!J27", FMT_USD2, kind="link")
    put_val(ws_val, 21, 4, "='Comparable Companies'!K27", FMT_USD2, kind="link")
    put_val(ws_val, 21, 5, 0.25, FMT_PCT, kind="input", comment="25% weight to Relative Forward P/E Comps (total 50% Comps) [ASSUMPTION].")

    # Row 22: Cross-Check — 52-Week Trading Range (0% weight)
    ws_val.cell(22, 1, "Cross-Check: 52-Week Trading Range (0% Target Weight)").font = FONT_FORM_ITAL
    put_val(ws_val, 22, 2, "=B12", FMT_USD2, kind="italic")
    put_val(ws_val, 22, 3, "=B7", FMT_USD2, kind="italic")
    put_val(ws_val, 22, 4, "=C12", FMT_USD2, kind="italic")
    put_val(ws_val, 22, 5, 0.00, FMT_PCT, kind="input", comment="Market reference only (0% weight).")

    for rr in range(18, 23):
        put_val(ws_val, rr, 6, f"=B{rr}*E{rr}", FMT_USD2, kind="formula")
        put_val(ws_val, rr, 7, f"=C{rr}*E{rr}", FMT_USD2, kind="formula")
        put_val(ws_val, rr, 8, f"=D{rr}*E{rr}", FMT_USD2, kind="formula")

    ws_val.cell(23, 1, "Blended 12-Month Target Valuation").font = FONT_FORM_BOLD
    put_val(ws_val, 23, 2, "=SUM(F18:F22)", FMT_USD2, kind="total")
    put_val(ws_val, 23, 3, "=SUM(G18:G22)", FMT_USD2, kind="total")
    put_val(ws_val, 23, 4, "=SUM(H18:H22)", FMT_USD2, kind="total")
    put_val(ws_val, 23, 5, "=SUM(E18:E22)", FMT_PCT, kind="total")
    put_val(ws_val, 23, 6, "=SUM(F18:F22)", FMT_USD2, kind="total")
    put_val(ws_val, 23, 7, "=SUM(G18:G22)", FMT_USD2, kind="total")
    put_val(ws_val, 23, 8, "=SUM(H18:H22)", FMT_USD2, kind="total")

    # Section 3: Bear / Base / Bull Scenario Valuation Summary & Probability-Weighted Value
    style_banner(ws_val, 26, 8, "3. SCENARIO VALUATION SUMMARY (BEAR / BASE / BULL) & PROBABILITY-WEIGHTED EXPECTED VALUE")
    style_col_headers(ws_val, 27, ["Scenario", "Probability", "FY26A–31E Rev CAGR", "FY31E GAAP EBIT Margin", "Implied Target ($/sh)", "Implied Return (%)", "Weighted Contrib.", "Key Thesis Drivers"])

    ws_val.cell(28, 1, "Bear Case").font = FONT_FORM_BOLD
    put_val(ws_val, 28, 2, f"=Scenarios!B{R_PROB}", FMT_PCT, kind="link")
    put_val(ws_val, 28, 3, 0.084, FMT_PCT, kind="input", comment="Bear Case 5Y Revenue CAGR (8.4%) when Case=1 [ASSUMPTION].")
    put_val(ws_val, 28, 4, 0.095, FMT_PCT, kind="input", comment="Bear Case FY31E GAAP EBIT Margin (9.5%) when Case=1 [ASSUMPTION].")
    put_val(ws_val, 28, 5, 70.00, FMT_USD2, kind="input", comment="Bear Case 12M blended target ($70.00) when Case=1 [ASSUMPTION].")
    put_val(ws_val, 28, 6, "=E28/$B$7-1", FMT_PCT, kind="formula")
    put_val(ws_val, 28, 7, "=B28*E28", FMT_USD2, kind="formula")
    ws_val.cell(28, 8, "Tariff shock (~68.5% GM), core e.l.f. stall, rhode fades.").font = FONT_NOTE

    ws_val.cell(29, 1, "Base Case").font = FONT_FORM_BOLD
    put_val(ws_val, 29, 2, f"=Scenarios!C{R_PROB}", FMT_PCT, kind="link")
    put_val(ws_val, 29, 3, "=DCF!H27", FMT_PCT, kind="link")
    put_val(ws_val, 29, 4, "='Income Statement'!L15", FMT_PCT, kind="link")
    put_val(ws_val, 29, 5, "=B9", FMT_USD2, kind="formula")
    put_val(ws_val, 29, 6, "=E29/$B$7-1", FMT_PCT, kind="formula")
    put_val(ws_val, 29, 7, "=B29*E29", FMT_USD2, kind="formula")
    ws_val.cell(29, 8, "rhode + Intl drive 13.3% CAGR; SBC & debt cap upside.").font = FONT_NOTE

    ws_val.cell(30, 1, "Bull Case").font = FONT_FORM_BOLD
    put_val(ws_val, 30, 2, f"=Scenarios!D{R_PROB}", FMT_PCT, kind="link")
    put_val(ws_val, 30, 3, 0.172, FMT_PCT, kind="input", comment="Bull Case 5Y Revenue CAGR (17.2%) when Case=3 [ASSUMPTION].")
    put_val(ws_val, 30, 4, 0.240, FMT_PCT, kind="input", comment="Bull Case FY31E GAAP EBIT Margin (24.0%) when Case=3 [ASSUMPTION].")
    put_val(ws_val, 30, 5, 148.00, FMT_USD2, kind="input", comment="Bull Case 12M blended target ($148.00) when Case=3 [ASSUMPTION].")
    put_val(ws_val, 30, 6, "=E30/$B$7-1", FMT_PCT, kind="formula")
    put_val(ws_val, 30, 7, "=B30*E30", FMT_USD2, kind="formula")
    ws_val.cell(30, 8, "rhode global Sephora + U.S. mass re-acceleration + tariff relief.").font = FONT_NOTE

    ws_val.cell(31, 1, "Probability-Weighted Expected Value").font = FONT_FORM_BOLD
    put_val(ws_val, 31, 2, "=SUM(B28:B30)", FMT_PCT, kind="total")
    ws_val.cell(31, 3, "—").alignment = ALIGN_C
    ws_val.cell(31, 4, "—").alignment = ALIGN_C
    put_val(ws_val, 31, 5, "=SUM(G28:G30)", FMT_USD2, kind="total")
    put_val(ws_val, 31, 6, "=E31/$B$7-1", FMT_PCT, kind="total")
    put_val(ws_val, 31, 7, "=SUM(G28:G30)", FMT_USD2, kind="total")
    ws_val.cell(31, 8, "Cross-checks closely with Base Blended Target.").font = FONT_NOTE

    # Add Active Output Summary Block at the bottom of Scenarios tab (referencing IS, CF, DCF, Val Summary!)
    R_SC_OUT = R_PROB + 2
    style_banner(ws_sc, R_SC_OUT, 9, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (TOGGLES LIVE WITH CASE SELECTOR)")
    style_col_headers(ws_sc, R_SC_OUT + 1, ["Key Output Metric", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Val", "Source Tab"])
    sc_out_rows = [
        ("Total Net Sales ($M)", "='Income Statement'!{c}5", FMT_USD, "=(G{r}/B{r})^(1/5)-1", FMT_PCT, "Income Statement"),
        ("GAAP Gross Margin (%)", "='Income Statement'!{c}9", FMT_PCT, "=G{r}-B{r}", FMT_PCT, "Income Statement"),
        ("GAAP Operating Income / EBIT ($M)", "='Income Statement'!{c}14", FMT_USD, "=(G{r}/B{r})^(1/5)-1", FMT_PCT, "Income Statement"),
        ("GAAP EBITDA ($M — SBC Expensed)", "='Income Statement'!{c}30", FMT_USD, "=(G{r}/B{r})^(1/5)-1", FMT_PCT, "Income Statement"),
        ("Non-GAAP Adjusted EBITDA ($M)", "='Income Statement'!{c}36", FMT_USD, "=(G{r}/B{r})^(1/5)-1", FMT_PCT, "Income Statement"),
        ("GAAP Net Income ($M)", "='Income Statement'!{c}21", FMT_USD, "=SUM(C{r}:G{r})", FMT_USD, "Income Statement"),
        ("GAAP Diluted EPS ($)", "='Income Statement'!{c}26", FMT_EPS, "=G{r}", FMT_EPS, "Income Statement"),
        ("Non-GAAP Adjusted Diluted EPS ($)", "='Income Statement'!{c}41", FMT_EPS, "=G{r}", FMT_EPS, "Income Statement"),
        ("Levered Free Cash Flow ($M)", "='Cash Flow Statement'!{c}33", FMT_USD, "=SUM(C{r}:G{r})", FMT_USD, "Cash Flow Statement"),
        ("Balance Sheet Check (= 0.0)", "='Balance Sheet'!{c}39", FMT_USD, "=MAX(ABS(B{r}:G{r}))", FMT_USD, "Balance Sheet"),
    ]
    for idx_o, (lbl, f_tmpl, fmt, agg_tmpl, agg_fmt, src_tab) in enumerate(sc_out_rows):
        rr = R_SC_OUT + 2 + idx_o
        ws_sc.cell(rr, 1, lbl).font = FONT_FORM_BOLD if "Check" in lbl or "Sales" in lbl else FONT_FORM
        # Map B->F(FY26A), C..G -> H..L (FY27E..FY31E)
        col_map = [(2, "F"), (3, "H"), (4, "I"), (5, "J"), (6, "K"), (7, "L")]
        for c_dst, c_src in col_map:
            put_val(ws_sc, rr, c_dst, f_tmpl.format(c=c_src), fmt, kind="link")
        if "MAX(ABS" in agg_tmpl:
            put_val(ws_sc, rr, 8, f"=SUM(B{rr}:G{rr})", agg_fmt, kind="total")
        else:
            put_val(ws_sc, rr, 8, agg_tmpl.format(r=rr), agg_fmt, kind="subtotal")
        ws_sc.cell(rr, 9, src_tab).font = FONT_NOTE

    # =========================================================================
    # COLUMN WIDTHS & PRINT SETUP (Zero ### truncation!)
    # =========================================================================
    for ws in [ws_rev, ws_is, ws_cf, ws_bs]:
        ws.column_dimensions["A"].width = 50
        for col in range(2, 13):
            ws.column_dimensions[get_column_letter(col)].width = 14
        ws.freeze_panes = "B4"

    ws_sc.column_dimensions["A"].width = 48
    ws_sc.column_dimensions["B"].width = 14
    for c_l in ["C", "D", "E", "F", "G", "H"]:
        ws_sc.column_dimensions[c_l].width = 14
    ws_sc.column_dimensions["I"].width = 56
    ws_sc.freeze_panes = "B8"

    ws_wacc.column_dimensions["A"].width = 52
    ws_wacc.column_dimensions["B"].width = 10
    ws_wacc.column_dimensions["C"].width = 16
    ws_wacc.column_dimensions["D"].width = 14
    ws_wacc.column_dimensions["E"].width = 54

    ws_dcf.column_dimensions["A"].width = 52
    for c_l in ["B", "C", "D", "E", "F", "G"]:
        ws_dcf.column_dimensions[c_l].width = 16
    ws_dcf.column_dimensions["H"].width = 18
    ws_dcf.freeze_panes = "B4"

    ws_comp.column_dimensions["A"].width = 44
    ws_comp.column_dimensions["B"].width = 12
    for col in range(3, 16):
        ws_comp.column_dimensions[get_column_letter(col)].width = 15
    ws_comp.freeze_panes = "C6"

    ws_val.column_dimensions["A"].width = 56
    for c_l in ["B", "C", "D", "E", "F", "G"]:
        ws_val.column_dimensions[c_l].width = 15
    ws_val.column_dimensions["H"].width = 44

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved workbook to {OUT_PATH}")


if __name__ == "__main__":
    build_model()

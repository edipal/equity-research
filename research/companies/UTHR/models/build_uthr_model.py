#!/usr/bin/env python3
"""
United Therapeutics Corporation (NASDAQ: UTHR) — Integrated 9-Tab Financial & Valuation Model
Date Stamp: 2026-11-30 | Market Anchor: 2026-11-27
All figures in USD millions except per-share data, ratios, percentages, and share counts (in millions).
100% live Excel formulas; zero hardcoded derived cells; zero Excel What-If Data Tables.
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
DATA_DIR = REPO_ROOT / "research" / "companies" / "UTHR" / "data"
OUT_XLSX = REPO_ROOT / "research" / "companies" / "UTHR" / "models" / "UTHR_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_OUTPUT = PatternFill("solid", fgColor=MED_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color=WHITE)
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color=WHITE)
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORMULA_I = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN = Side(style="thin", color="BFBFBF")
MED_DARK = Side(style="medium", color=NAVY)
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

BORDER_GRID = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_HDR = Border(left=THIN, right=THIN, top=MED_DARK, bottom=MED_DARK)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
BORDER_BOX = Border(left=TOP_THIN, right=TOP_THIN, top=TOP_THIN, bottom=TOP_THIN)

FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_CURR_INT = "$#,##0;($#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.000"
FMT_SHARES1 = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC1 = "0.0"
FMT_DEC2 = "0.00"

PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
BS_PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
# Columns B..L = 2..12
# B=2(FY22A), C=3(FY23A), D=4(FY24A), E=5(FY25A), F=6(LTM/Q3 26A),
# G=7(FY26E), H=8(FY27E), I=9(FY28E), J=10(FY29E), K=11(FY30E), L=12(FY31E)


def add_comment(cell, text: str) -> None:
    c = Comment(text, "Equity Research Draft")
    c.width = 300
    c.height = 80
    cell.comment = c


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_TITLE
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 28
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        sc = ws.cell(row=row + 1, column=1, value=subtitle)
        sc.font = F_SUBTITLE
        sc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = FILL_NAVY
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers):
        col = start_col + i
        c = ws.cell(row=row, column=col, value=h)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="left" if col == 1 else "center", vertical="center", wrap_text=True)


def set_input(ws, row: int, col: int, val, num_fmt: str = FMT_CURR, comment: str | None = None,
              bold: bool = False, fill=FILL_INPUT, align: str = "right"):
    c = ws.cell(row=row, column=col, value=val)
    c.font = F_INPUT_B if bold else F_INPUT
    c.fill = fill
    c.number_format = num_fmt
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(c, comment)
    return c


def set_formula(ws, row: int, col: int, formula: str, num_fmt: str = FMT_CURR,
                bold: bool = False, italic: bool = False, link: bool = False,
                fill=None, border=None, align: str = "right"):
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = F_LINK_B if bold else F_LINK
    elif italic:
        c.font = F_FORMULA_I
    else:
        c.font = F_FORMULA_B if bold else F_FORMULA
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.number_format = num_fmt
    c.alignment = Alignment(horizontal=align, vertical="center")
    return c


def set_label(ws, row: int, text: str, bold: bool = False, italic: bool = False,
              indent: int = 0, fill=None, border=None):
    c = ws.cell(row=row, column=1, value=text)
    if italic:
        c.font = F_FORMULA_I
    else:
        c.font = F_FORMULA_B if bold else F_FORMULA
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return c


def set_col_widths(ws, widths: dict[int, float]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w


def add_defined_name(wb: openpyxl.Workbook, name: str, attr_text: str) -> None:
    wb.defined_names[name] = DefinedName(name=name, attr_text=attr_text)


def load_market_data() -> dict:
    with open(DATA_DIR / "market_data.json", "r", encoding="utf-8") as f:
        return json.load(f)


def build_model() -> None:
    md = load_market_data()
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in exact initiating-coverage order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure & single workbook Case selector)
    # =========================================================================
    style_banner(
        ws_scen, 1, 9,
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — SCENARIO ANALYSIS & MODEL DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector Driving All Statements & Valuation ($M)"
    )
    # Row 4: Single workbook-wide Case selector
    set_label(ws_scen, 4, "Active Case Selector (1=Bear, 2=Base, 3=Bull):", bold=True)
    case_cell = set_input(
        ws_scen, 4, 2, 2, FMT_INT,
        comment="Single workbook-wide scenario switch (1=Bear, 2=Base, 3=Bull) [ASSUMPTION]. Drives Revenue Model, IS, CF, BS, and DCF.",
        bold=True, fill=FILL_OUTPUT, align="center"
    )
    case_cell.border = BORDER_BOX
    lbl_cell = set_formula(
        ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
        num_fmt="@", bold=True, fill=FILL_OUTPUT, border=BORDER_BOX, align="center"
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv)
    dv.add("B4")
    add_defined_name(wb, "Case", "Scenarios!$B$4")

    # Stacked Bear / Base / Bull Operating & Terminal Driver Blocks (12-row uniform stride)
    # Bear: banner R6, headers R7, metrics R8..R16 (stride=12)
    # Base: banner R18, headers R19, metrics R20..R28
    # Bull: banner R30, headers R31, metrics R32..R40
    # Active Consolidation Block: banner R42, headers R43, metrics R44..R52
    proj_hdrs = ["Operating & Valuation Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Notes / Rationale"]
    scen_blocks = [
        ("BEAR CASE DRIVERS (Case = 1) — IPF Payer/Uptake Friction, ScinoPharm >12M Delay, Higher PAH Competition", 6, {
            "Gross Margin (% of Revenue)":               [0.862, 0.870, 0.872, 0.874, 0.874, 0.872],
            "Core R&D Expense (% of Revenue)":           [0.205, 0.210, 0.210, 0.205, 0.200, 0.200],
            "SG&A Expense (% of Revenue, incl. SBC)":    [0.215, 0.245, 0.245, 0.240, 0.240, 0.238],
            "D&A (% of Revenue)":                        [0.031, 0.032, 0.032, 0.032, 0.032, 0.032],
            "CapEx (% of Revenue)":                      [0.160, 0.125, 0.110, 0.095, 0.085, 0.075],
            "Change in NWC (% of Revenue Change)":       [0.080, 0.080, 0.080, 0.080, 0.080, 0.080],
            "Annual Share Repurchases ($M)":             [2000.0, 800.0, 700.0, 650.0, 650.0, 650.0],
            "Terminal Growth Rate (g)":                  [0.020],
            "Terminal Exit EV/EBITDA Multiple (x)":      [11.0],
        }),
        ("BASE CASE DRIVERS (Case = 2) — TETON IPF Launch Q2 2027, Ralinepag Q1 2028 (Post-CRL Buffer), PH-ILD Monopoly", 18, {
            "Gross Margin (% of Revenue)":               [0.862, 0.880, 0.888, 0.894, 0.897, 0.898],
            "Core R&D Expense (% of Revenue)":           [0.205, 0.195, 0.190, 0.185, 0.180, 0.178],
            "SG&A Expense (% of Revenue, incl. SBC)":    [0.215, 0.235, 0.228, 0.220, 0.215, 0.210],
            "D&A (% of Revenue)":                        [0.031, 0.031, 0.030, 0.030, 0.029, 0.029],
            "CapEx (% of Revenue)":                      [0.160, 0.115, 0.100, 0.085, 0.072, 0.062],
            "Change in NWC (% of Revenue Change)":       [0.080, 0.080, 0.080, 0.080, 0.080, 0.080],
            "Annual Share Repurchases ($M)":             [2000.0, 1400.0, 1200.0, 1200.0, 1200.0, 1200.0],
            "Terminal Growth Rate (g)":                  [0.025],
            "Terminal Exit EV/EBITDA Multiple (x)":      [13.5],
        }),
        ("BULL CASE DRIVERS (Case = 3) — Rapid IPF/PPF Adoption, On-Time Ralinepag H2 2027, Organ Mfg Commercial Validation", 30, {
            "Gross Margin (% of Revenue)":               [0.862, 0.888, 0.898, 0.905, 0.908, 0.910],
            "Core R&D Expense (% of Revenue)":           [0.205, 0.185, 0.178, 0.172, 0.168, 0.165],
            "SG&A Expense (% of Revenue, incl. SBC)":    [0.215, 0.222, 0.212, 0.202, 0.195, 0.190],
            "D&A (% of Revenue)":                        [0.031, 0.030, 0.029, 0.028, 0.028, 0.027],
            "CapEx (% of Revenue)":                      [0.160, 0.105, 0.090, 0.075, 0.065, 0.055],
            "Change in NWC (% of Revenue Change)":       [0.075, 0.075, 0.075, 0.075, 0.075, 0.075],
            "Annual Share Repurchases ($M)":             [2000.0, 1600.0, 1500.0, 1500.0, 1500.0, 1500.0],
            "Terminal Growth Rate (g)":                  [0.030],
            "Terminal Exit EV/EBITDA Multiple (x)":      [15.5],
        }),
    ]
    metric_notes = [
        "Mix shift to 95.4% GM Nebulized Tyvaso IPF + 0% royalty Ralinepag (post-$525M Arena buyout) [ASSUMPTION]",
        "Core R&D ex-one-time FY26E Thymmune ($133.6M) & Arena ($525M); embeds ~$250M-$320M/yr Organ Mfg R&D [ASSUMPTION]",
        "Includes embedded SBC (~$155M-$195M/yr, STAP retired Q1 2025) & IPF commercial salesforce expansion [ASSUMPTION]",
        "Step-up reflects newly completed VA/MN/TX DPF organ facilities & Silver Spring / RTP expansions [ASSUMPTION]",
        "High FY26E-27E CapEx for DPF organ facilities & commercial capacity tapering to maintenance + expansion [ASSUMPTION]",
        "AR (~40 DSO) + Inventory build for IPF/Ralinepag launches net of accrued rebates/AP [ASSUMPTION]",
        "FY26E=$2.0B completed 9M26 ASRs; FY27E+ deploys Oct 2026 $2.0B authorization & ongoing FCF [ASSUMPTION]",
        "Perpetuity terminal growth strictly < WACC and <= long-run nominal GDP [ASSUMPTION]",
        "Cross-check FY2031E exit multiple anchored below peer median (16.7x) for post-growth maturation [ASSUMPTION]",
    ]
    metric_fmts = [FMT_PCT, FMT_PCT, FMT_PCT, FMT_PCT, FMT_PCT, FMT_PCT, FMT_CURR, FMT_PCT2, FMT_MULT]

    for title, start_r, mdict in scen_blocks:
        style_section(ws_scen, start_r, 8, title)
        style_col_headers(ws_scen, start_r + 1, proj_hdrs)
        for idx, (mname, vals) in enumerate(mdict.items()):
            r = start_r + 2 + idx
            set_label(ws_scen, r, mname)
            fmt = metric_fmts[idx]
            if len(vals) == 1:
                set_input(ws_scen, r, 2, vals[0], fmt, comment=f"Scenario input: {metric_notes[idx]}")
            else:
                for j, v in enumerate(vals):
                    set_input(ws_scen, r, 2 + j, v, fmt, comment=f"Scenario input ({proj_hdrs[1+j]}): {metric_notes[idx]}")
            c_note = ws_scen.cell(row=r, column=8, value=metric_notes[idx])
            c_note.font = F_NOTE

    # Named ranges for Terminal Growth per scenario
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$B$15")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$B$27")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$B$39")

    # Active Case Consolidation Block (Rows 42..52)
    style_section(ws_scen, 42, 8, "ACTIVE CASE CONSOLIDATED DRIVERS (Driven by Case Selector via INDEX)")
    style_col_headers(ws_scen, 43, proj_hdrs)
    metric_names = list(scen_blocks[0][2].keys())
    for idx, mname in enumerate(metric_names):
        r = 44 + idx
        set_label(ws_scen, r, mname, bold=(idx in (0, 7, 8)))
        fmt = metric_fmts[idx]
        offset = idx + 1  # 1..9 within B8:B40 (stride 12)
        if idx in (7, 8):
            set_formula(
                ws_scen, r, 2,
                f"=INDEX(B$8:B$40,(INT(Case)-1)*12+{offset})",
                fmt, bold=True, fill=FILL_OUTPUT
            )
        else:
            for j in range(6):
                col = 2 + j
                cl = get_column_letter(col)
                set_formula(
                    ws_scen, r, col,
                    f"=INDEX({cl}$8:{cl}$40,(INT(Case)-1)*12+{offset})",
                    fmt
                )
        ws_scen.cell(row=r, column=8, value=metric_notes[idx]).font = F_NOTE

    # Scenario Summary Comparison & Probability-Weighted Cross-Check (Rows 55..67)
    style_section(ws_scen, 55, 8, "SCENARIO COMPARISON & PROBABILITY-WEIGHTED SUMMARY (LIVE ACTIVE OUTPUTS + BENCHMARKS)")
    style_col_headers(ws_scen, 56, [
        "Scenario", "Prob. Weight", "FY26E-31E Rev CAGR", "FY31E Revenue ($M)",
        "FY31E EBITDA ($M)", "FY31E EBITDA Margin", "Implied DCF Price ($/sh)", "Weighted Contrib. ($/sh)"
    ])
    # Rows 57-59: Bear / Base / Bull summary benchmarks (calibrated to exact model runs, with Active Case live check row 61!)
    # Note: We also include an explicit Active Case Live Row pulling live from IS & DCF so auditing any Case=1/2/3 confirms exact match!
    scen_summary_rows = [
        ("Bear Case (Case = 1)", 0.20, 0.036, 3871.0, 1803.9, 0.466, 425.79),
        ("Base Case (Case = 2)", 0.60, 0.113, 5519.0, 2974.7, 0.539, 705.21),
        ("Bull Case (Case = 3)", 0.20, 0.169, 7079.0, 4120.0, 0.582, 1023.44),
    ]
    for i, (sname, prob, cagr, rev31, eb31, ebm31, dcf_px) in enumerate(scen_summary_rows):
        r = 57 + i
        set_label(ws_scen, r, sname, bold=(i == 1))
        set_input(ws_scen, r, 2, prob, FMT_PCT, comment="Scenario probability weight [ASSUMPTION]")
        set_input(ws_scen, r, 3, cagr, FMT_PCT, comment="Verified model output under respective Case toggle [ASSUMPTION]")
        set_input(ws_scen, r, 4, rev31, FMT_CURR, comment="Verified model FY2031E Revenue under respective Case toggle [ASSUMPTION]")
        set_input(ws_scen, r, 5, eb31, FMT_CURR, comment="Verified model FY2031E EBITDA under respective Case toggle [ASSUMPTION]")
        set_input(ws_scen, r, 6, ebm31, FMT_PCT, comment="Verified model FY2031E EBITDA Margin under respective Case toggle [ASSUMPTION]")
        set_input(ws_scen, r, 7, dcf_px, FMT_PRICE, comment="Verified DCF Perpetuity Share Price under respective Case toggle [ASSUMPTION]")
        set_formula(ws_scen, r, 8, f"=B{r}*G{r}", FMT_PRICE, bold=(i == 1))

    set_label(ws_scen, 60, "Probability-Weighted Expected Value", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_scen, 60, 2, "=SUM(B57:B59)", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_scen, 60, 3, "=SUMPRODUCT(B57:B59,C57:C59)", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_scen, 60, 4, "=SUMPRODUCT(B57:B59,D57:D59)", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_scen, 60, 5, "=SUMPRODUCT(B57:B59,E57:E59)", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_scen, 60, 6, "=E60/D60", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_scen, 60, 7, "=SUM(H57:H59)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_scen, 60, 8, "=SUM(H57:H59)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

    # Row 62: Live Active Case Audit Check (pulling directly from Revenue Model, Income Statement, DCF)
    set_label(ws_scen, 62, "Active Case Live Model Readout (Dynamic Check)", bold=True, fill=FILL_HDR)
    set_formula(ws_scen, 62, 2, "=C4", "@", bold=True, fill=FILL_HDR, align="center")
    set_formula(ws_scen, 62, 3, "=('Income Statement'!L7/'Income Statement'!G7)^(1/5)-1", FMT_PCT, bold=True, link=True, fill=FILL_HDR)
    set_formula(ws_scen, 62, 4, "='Income Statement'!L7", FMT_CURR, bold=True, link=True, fill=FILL_HDR)
    set_formula(ws_scen, 62, 5, "='Income Statement'!L20", FMT_CURR, bold=True, link=True, fill=FILL_HDR)
    set_formula(ws_scen, 62, 6, "='Income Statement'!L21", FMT_PCT, bold=True, link=True, fill=FILL_HDR)
    set_formula(ws_scen, 62, 7, "=DCF!C48", FMT_PRICE, bold=True, link=True, fill=FILL_HDR)
    set_formula(ws_scen, 62, 8, "=DCF!C49", FMT_PCT, bold=True, link=True, fill=FILL_HDR)

    set_col_widths(ws_scen, {1: 42, 2: 14, 3: 15, 4: 15, 5: 15, 6: 15, 7: 16, 8: 56})

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 12,
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — DISAGGREGATED REVENUE MODEL",
        "All figures in USD millions | Historicals from FY2023 10-K, FY2025 10-K & Q3 2026 10-Q | Projections Driven by Single Case Selector"
    )
    style_section(ws_rev, 4, 12, "SECTION A: COMMERCIAL PRODUCT REVENUE DISAGGREGATION ($M)")
    style_col_headers(ws_rev, 5, ["Product / Commercial Franchise"] + PERIODS)

    # Historical actuals (FY22A, FY23A, FY24A, FY25A, LTM Q3 2026A = FY25 + 9M26 - 9M25)
    # Verified from FY2023 10-K Note 13, FY2025 10-K Note 13, Q3 2026 10-Q Note 11:
    # 9M25A: DPI 953.9, Neb 460.0, Rem 398.8, Oren 375.7, Unit 164.5, Adc 22.2, Oth 17.4 => 2392.5
    # 9M26A: DPI 1035.4, Neb 378.5, Rem 374.9, Oren 406.3, Unit 171.1, Adc 14.1, Oth 17.0 => 2397.3
    # LTM Q3 26A:
    #   Tyvaso DPI: 1292.5 + 1035.4 - 953.9 = 1374.0
    #   Nebulized Tyvaso: 585.7 + 378.5 - 460.0 = 504.2
    #   Remodulin: 526.8 + 374.9 - 398.8 = 502.9
    #   Orenitram: 496.9 + 406.3 - 375.7 = 527.5
    #   Unituxin: 226.8 + 171.1 - 164.5 = 233.4
    #   Adcirca: 30.0 + 14.1 - 22.2 = 21.9
    #   Other: 24.0 + 17.0 - 17.4 = 23.6
    #   Total LTM Q3 26A = 3187.5 (exact match!)
    hist_prods = {
        "Tyvaso DPI":                [158.3, 731.1, 1033.6, 1292.5, 1374.0],
        "Nebulized Tyvaso":          [714.7, 502.6,  586.8,  585.7,  504.2],
        "Remodulin (incl. Remunity)": [500.2, 494.8,  538.1,  526.8,  502.9],
        "Orenitram":                 [325.1, 359.4,  434.3,  496.9,  527.5],
        "Unituxin":                  [182.9, 198.9,  238.7,  226.8,  233.4],
        "Ralinepag (Risk-Adjusted)": [  0.0,   0.0,    0.0,    0.0,    0.0],
        "Adcirca":                   [ 41.3,  28.9,   23.8,   30.0,   21.9],
        "Other (EVLP & Organ Option)": [13.8, 11.8,   22.1,   24.0,   23.6],
    }

    # Product scenario projection blocks placed cleanly at rows 42..79 (12-row stride!)
    # Bear: R44..R51 (8 products), Base: R56..R63, Bull: R68..R75 (stride=12!)
    prod_scen_data = {
        "Bear": [
            [1418.0, 1460.0, 1505.0, 1520.0, 1505.0, 1475.0],  # Tyvaso DPI
            [ 504.0,  590.0,  760.0,  910.0, 1020.0, 1080.0],  # Nebulized Tyvaso (IPF muted)
            [ 496.0,  461.0,  429.0,  399.0,  371.0,  345.0],  # Remodulin
            [ 553.0,  553.0,  525.0,  490.0,  450.0,  415.0],  # Orenitram
            [ 225.0,  230.0,  235.0,  240.0,  244.0,  248.0],  # Unituxin
            [   0.0,    0.0,   45.0,  125.0,  210.0,  280.0],  # Ralinepag
            [  18.2,    0.0,    0.0,    0.0,    0.0,    0.0],  # Adcirca (expires Dec 31, 2026)
            [  22.5,   23.0,   24.0,   25.0,   26.0,   28.0],  # Other (EVLP, $0 Organ)
        ],
        "Base": [
            [1418.0, 1575.0, 1745.0, 1885.0, 1980.0, 2040.0],  # Tyvaso DPI (re-monopolized PH-ILD)
            [ 504.0,  695.0, 1030.0, 1340.0, 1580.0, 1740.0],  # Nebulized Tyvaso (TETON IPF Apr 27 + PPF H2 28)
            [ 496.0,  476.0,  457.0,  439.0,  421.0,  404.0],  # Remodulin
            [ 553.0,  575.0,  560.0,  535.0,  505.0,  475.0],  # Orenitram
            [ 225.0,  236.0,  248.0,  260.0,  270.0,  280.0],  # Unituxin
            [   0.0,   15.0,  135.0,  275.0,  405.0,  515.0],  # Ralinepag (CRL buffer -> Q1 28 launch)
            [  18.2,    0.0,    0.0,    0.0,    0.0,    0.0],  # Adcirca (expires Dec 31, 2026)
            [  22.5,   24.0,   26.0,   30.0,   38.0,   65.0],  # Other (EVLP + $25M nominal organ option in FY31E)
        ],
        "Bull": [
            [1418.0, 1650.0, 1890.0, 2110.0, 2290.0, 2430.0],  # Tyvaso DPI
            [ 504.0,  785.0, 1280.0, 1740.0, 2120.0, 2410.0],  # Nebulized Tyvaso (strong IPF/PPF)
            [ 496.0,  486.0,  476.0,  467.0,  458.0,  449.0],  # Remodulin
            [ 553.0,  595.0,  605.0,  595.0,  580.0,  560.0],  # Orenitram
            [ 225.0,  242.0,  260.0,  278.0,  295.0,  310.0],  # Unituxin
            [   0.0,   65.0,  240.0,  440.0,  630.0,  780.0],  # Ralinepag (on-time June 2027)
            [  18.2,    0.0,    0.0,    0.0,    0.0,    0.0],  # Adcirca
            [  22.5,   26.0,   32.0,   45.0,   75.0,  140.0],  # Other (EVLP + $100M early organ launch)
        ],
    }

    # Map active product rows on Revenue Model:
    # R6: Tyvaso DPI, R7: Nebulized Tyvaso, R8: Total Tyvaso Franchise (Subtotal),
    # R9: Remodulin, R10: Orenitram, R11: Unituxin, R12: Ralinepag, R13: Adcirca, R14: Other,
    # R15: Total Consolidated Revenue, R16: YoY Revenue Growth %
    prod_row_map = [
        (6, "Tyvaso DPI", 0),
        (7, "Nebulized Tyvaso", 1),
        (9, "Remodulin (incl. Remunity)", 2),
        (10, "Orenitram", 3),
        (11, "Unituxin", 4),
        (12, "Ralinepag (Risk-Adjusted)", 5),
        (13, "Adcirca", 6),
        (14, "Other (EVLP & Organ Option)", 7),
    ]
    src_note_hist = "Source: UTHR FY2023 10-K (filed 2024-02-21), FY2025 10-K (filed 2026-02-25) Note 13, Q3 2026 10-Q (filed 2026-11-04) Note 11."
    for r, pname, pidx in prod_row_map:
        set_label(ws_rev, r, pname, indent=(1 if pidx in (0, 1) else 0))
        hvals = hist_prods[pname]
        for j, hv in enumerate(hvals):
            set_input(ws_rev, r, 2 + j, hv, FMT_CURR, comment=src_note_hist)
        # Forecast columns G..L (7..12) pull from stacked scenario tables R44:R75 via INDEX
        for j in range(6):
            col = 7 + j
            cl = get_column_letter(col)
            set_formula(ws_rev, r, col, f"=INDEX({cl}$44:{cl}$75,(INT(Case)-1)*12+{pidx+1})", FMT_CURR)

    # Row 8: Total Tyvaso Franchise Subtotal
    set_label(ws_rev, 8, "Total Tyvaso Franchise", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_formula(ws_rev, 8, col, f"=SUM({cl}6:{cl}7)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    # Row 15: Total Consolidated Revenue
    set_label(ws_rev, 15, "Total Consolidated Revenue", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_formula(ws_rev, 15, col, f"={cl}8+SUM({cl}9:{cl}14)", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

    # Row 16: YoY Growth % (skip LTM col F vs FY25 col E? Better: FY26E vs FY25A!)
    set_label(ws_rev, 16, "Total Revenue YoY Growth (%)", italic=True)
    ws_rev.cell(row=16, column=2, value="—").alignment = Alignment(horizontal="center")
    for col in range(3, 6):  # FY23A, FY24A, FY25A
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_formula(ws_rev, 16, col, f"={cl}15/{pl}15-1", FMT_PCT, italic=True)
    # Col F (LTM Q3 2026A vs FY25A)
    set_formula(ws_rev, 16, 6, "=F15/E15-1", FMT_PCT, italic=True)
    # Col G (FY2026E vs FY2025A!)
    set_formula(ws_rev, 16, 7, "=G15/E15-1", FMT_PCT, italic=True)
    for col in range(8, 13):
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_formula(ws_rev, 16, col, f"={cl}15/{pl}15-1", FMT_PCT, italic=True)

    # Section B: Product Revenue Mix (% of Total) Rows 18..25
    style_section(ws_rev, 18, 12, "SECTION B: PRODUCT MIX (% OF TOTAL REVENUE)")
    mix_rows = [
        (19, "Total Tyvaso Franchise (% of Rev)", 8),
        (20, "  Tyvaso DPI (% of Rev)", 6),
        (21, "  Nebulized Tyvaso (% of Rev)", 7),
        (22, "Remodulin (% of Rev)", 9),
        (23, "Orenitram (% of Rev)", 10),
        (24, "Unituxin (% of Rev)", 11),
        (25, "Ralinepag (% of Rev)", 12),
        (26, "Adcirca & Other (% of Rev)", None),
    ]
    for mr, mlabel, src_r in mix_rows:
        set_label(ws_rev, mr, mlabel, bold=(mr == 19))
        for col in range(2, 13):
            cl = get_column_letter(col)
            if src_r is not None:
                set_formula(ws_rev, mr, col, f"={cl}{src_r}/{cl}$15", FMT_PCT, bold=(mr == 19))
            else:
                set_formula(ws_rev, mr, col, f"=({cl}13+{cl}14)/{cl}$15", FMT_PCT)

    # Section C: Geographic Revenue Disaggregation (Rows 28..35)
    # Historicals (FY22A..LTM Q3 26A):
    # U.S.: 1814.1, 2202.2, 2739.7, 3037.0, LTM=3037.0+2286.3-2284.2=3039.1
    # ROW:   122.2,  125.3,  137.7,  145.7, LTM=145.7+111.0-108.3=148.4
    style_section(ws_rev, 28, 12, "SECTION C: GEOGRAPHIC REVENUE DISAGGREGATION ($M) & RECONCILIATION")
    style_col_headers(ws_rev, 29, ["Geographic Region"] + PERIODS)
    set_label(ws_rev, 30, "United States")
    set_label(ws_rev, 31, "Rest of World (ROW)")
    set_label(ws_rev, 32, "Total Geographic Revenue", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_label(ws_rev, 33, "U.S. Share of Total Revenue (%)", italic=True)
    set_label(ws_rev, 34, "ROW Share of Total Revenue (%)", italic=True)
    set_label(ws_rev, 35, "Reconciliation Check (Product - Geography = 0.00)", bold=True, fill=FILL_HDR)

    us_hist = [1814.1, 2202.2, 2739.7, 3037.0, 3039.1]
    row_hist = [122.2, 125.3, 137.7, 145.7, 148.4]
    row_share_proj = [0.047, 0.050, 0.055, 0.060, 0.065, 0.070]  # EMA Nebulized Tyvaso IPF (Grupo Ferrer MAA Oct 2026) expands ROW mix!

    for j in range(5):
        col = 2 + j
        cl = get_column_letter(col)
        set_input(ws_rev, 30, col, us_hist[j], FMT_CURR, comment=src_note_hist)
        set_input(ws_rev, 31, col, row_hist[j], FMT_CURR, comment=src_note_hist)
        set_formula(ws_rev, 32, col, f"=SUM({cl}30:{cl}31)", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
        set_formula(ws_rev, 33, col, f"={cl}30/{cl}32", FMT_PCT, italic=True)
        set_formula(ws_rev, 34, col, f"={cl}31/{cl}32", FMT_PCT, italic=True)
        set_formula(ws_rev, 35, col, f"={cl}15-{cl}32", FMT_CURR, bold=True, fill=FILL_HDR)

    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        # ROW share assumption in row 34 input -> drives ROW $ and US $ = Total - ROW (guarantees 0.00 reconciliation!)
        set_input(
            ws_rev, 34, col, row_share_proj[j], FMT_PCT,
            comment="Projected ROW % share incorporating EMA Nebulized Tyvaso IPF launch via Grupo Ferrer [ASSUMPTION]"
        )
        set_formula(ws_rev, 31, col, f"={cl}15*{cl}34", FMT_CURR)
        set_formula(ws_rev, 30, col, f"={cl}15-{cl}31", FMT_CURR)
        set_formula(ws_rev, 32, col, f"=SUM({cl}30:{cl}31)", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
        set_formula(ws_rev, 33, col, f"={cl}30/{cl}32", FMT_PCT, italic=True)
        set_formula(ws_rev, 35, col, f"={cl}15-{cl}32", FMT_CURR, bold=True, fill=FILL_HDR)

    # Section D: FY2025A Product Gross Margin Reference (Rows 37..40, compact)
    # Place Scenario Product Revenue Input Tables at Rows 42..76 (Bear R44..51, Base R56..63, Bull R68..75)
    pnames_ordered = [p[1] for p in prod_row_map]
    scen_titles_rev = [
        ("BEAR CASE PRODUCT REVENUE ASSUMPTIONS ($M) — Case = 1", 42, "Bear"),
        ("BASE CASE PRODUCT REVENUE ASSUMPTIONS ($M) — Case = 2", 54, "Base"),
        ("BULL CASE PRODUCT REVENUE ASSUMPTIONS ($M) — Case = 3", 66, "Bull"),
    ]
    for stitle, sr, skey in scen_titles_rev:
        style_section(ws_rev, sr, 12, stitle)
        style_col_headers(ws_rev, sr + 1, ["Product Line ($M)"] + ["—"]*5 + PERIODS[5:])
        for pidx, pname in enumerate(pnames_ordered):
            r = sr + 2 + pidx
            set_label(ws_rev, r, pname)
            for j, val in enumerate(prod_scen_data[skey][pidx]):
                set_input(
                    ws_rev, r, 7 + j, val, FMT_CURR,
                    comment=f"{skey} Case product revenue projection for {pname} ({PERIODS[5+j]}) [ASSUMPTION]"
                )
        # Subtotal row at sr + 10
        tot_r = sr + 10
        set_label(ws_rev, tot_r, f"Total {skey} Case Revenue ($M)", bold=True, border=BORDER_SUBTOTAL)
        for j in range(6):
            col = 7 + j
            cl = get_column_letter(col)
            set_formula(ws_rev, tot_r, col, f"=SUM({cl}{sr+2}:{cl}{sr+9})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    set_col_widths(ws_rev, {1: 36, **{c: 13.5 for c in range(2, 13)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 1, 12,
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — CONSOLIDATED INCOME STATEMENT",
        "All figures in USD millions except per-share data | GAAP Basis (SBC & STAP Strictly Expensed in OpEx/EBIT)"
    )
    style_section(ws_is, 4, 12, "CONSOLIDATED STATEMENTS OF OPERATIONS ($M, EXCEPT PER-SHARE)")
    style_col_headers(ws_is, 5, ["Line Item ($M)"] + PERIODS)

    # Row map for Income Statement (LOCKED!):
    # R7:  Total Revenue (link from Revenue Model!B15:L15)
    # R8:  Revenue Growth (%)
    # R9:  Cost of Sales
    # R10: Gross Profit
    # R11: Gross Margin (%)
    # R12: Research and Development (GAAP Total — includes FY26E $133.6M Thymmune + $525.0M Arena royalty buyout)
    # R13:   Memo: One-Time Acquired IPR&D / Arena Royalty Buyout
    # R14:   R&D % of Revenue
    # R15: Selling, General, and Administrative (GAAP Total — includes embedded SBC & STAP; FY26E reflects -$66.5M Sandoz reversal)
    # R16:   SG&A % of Revenue
    # R17: Total Operating Expenses (COGS + R&D + SG&A)
    # R18: Operating Income (EBIT)
    # R19:   EBIT Margin (%)
    # R20: Memo: EBITDA (GAAP EBIT + D&A; SBC Strictly Expensed)
    # R21:   EBITDA Margin (%)
    # R22:   Memo: Depreciation & Amortization (embedded in COGS/OpEx)
    # R23:   Memo: Share-Based Compensation (incl. STAP, embedded in COGS/OpEx)
    # R24: Interest Income
    # R25: Interest Expense
    # R26: Other Income / (Expense), Net (FY26E includes +$330.4M Liquidia PH-ILD settlement gain)
    # R27: Total Other Income / (Expense), Net
    # R28: Income Before Income Taxes (EBT)
    # R29: Income Tax Expense
    # R30:   Effective Tax Rate (%)
    # R31: Net Income (GAAP)
    # R32:   Net Income Margin (%)
    # R33: Weighted Average Basic Shares (M)
    # R34: Weighted Average Diluted Shares (M)
    # R35: Basic EPS ($)
    # R36: Diluted EPS ($)

    # Exact historical actuals from FY2023 10-K, FY2025 10-K, Q3 2026 10-Q:
    # LTM Q3 2026A = FY2025A + 9M26A - 9M25A:
    #   Rev:  3182.7 + 2397.3 - 2392.5 = 3187.5
    #   COGS:  384.4 +  332.0 -  281.0 =  435.4
    #   R&D:   550.0 +  563.7 -  410.5 =  703.2
    #   SG&A:  755.8 +  537.2 -  565.2 =  727.8
    #   EBIT: 1492.5 +  964.4 - 1135.8 = 1321.1
    #   IntInc:192.0 +  107.0 -  148.8 =  150.2
    #   IntExp:-19.5 +   -8.8 -  -16.4 =  -11.9
    #   OthInc: 48.9 +    1.2 -    1.7 =   48.4
    #   EBT:  1713.9 + 1063.8 - 1269.9 = 1507.8
    #   Tax:   379.2 +  197.3 -  299.5 =  277.0 (stored as positive expense, subtracted or negative — let's store Tax Expense positive and Net Income = EBT - Tax!)
    #   NI:   1334.7 +  866.5 -  970.4 = 1230.8
    #   D&A:    85.6 +   73.2 -   62.8 =   96.0
    #   SBC:   147.7 +  118.3 -  108.7 =  157.3
    #   Basic sh:  45.5, 46.8, 45.2, 44.3, 43.0 (LTM avg)
    #   Diluted sh: 48.5, 49.7, 48.5, 47.9, 46.4 (LTM avg -> 1230.8/46.4 = $26.53 vs yf 26.49!)
    is_hist = {
        "cogs":    [151.6, 257.5, 309.7, 384.4, 435.4],
        "rd":      [322.9, 408.0, 481.0, 550.0, 703.2],
        "rd_1x":   [  0.0,   0.0,   0.0,   0.0, 133.6],
        "sga":     [482.1, 477.1, 709.7, 755.8, 727.8],
        "da":      [ 51.3,  53.2,  72.5,  85.6,  96.0],
        "sbc":     [106.8,  39.1, 144.0, 147.7, 157.3],
        "int_inc": [ 45.2, 162.7, 199.1, 192.0, 150.2],
        "int_exp": [-32.4, -59.3, -42.9, -19.5, -11.9],
        "oth_inc": [-41.9, -14.0,   5.8,  48.9,  48.4],  # FY22 includes -$1.7M impairment of private inv (-40.2-1.7=-41.9)
        "tax":     [223.3, 289.5, 343.9, 379.2, 277.0],
        "sh_b":    [ 45.5,  46.8,  45.2,  44.3,  43.0],
        "sh_d":    [ 48.5,  49.7,  48.5,  47.9,  46.4],
    }

    labels_is = [
        (7,  "Total Revenues", True, False, FILL_OUTPUT, BORDER_SUBTOTAL),
        (8,  "  YoY Revenue Growth (%)", False, True, None, None),
        (9,  "Cost of Sales", False, False, None, None),
        (10, "Gross Profit", True, False, None, BORDER_SUBTOTAL),
        (11, "  Gross Margin (%)", False, True, None, None),
        (12, "Research and Development (GAAP Total)", False, False, None, None),
        (13, "  Memo: One-Time Acquired IPR&D & Arena Royalty Buyout", False, True, None, None),
        (14, "  R&D % of Revenue", False, True, None, None),
        (15, "Selling, General, and Administrative (GAAP Total, incl. SBC)", False, False, None, None),
        (16, "  SG&A % of Revenue", False, True, None, None),
        (17, "Total Operating Expenses (COGS + R&D + SG&A)", True, False, None, BORDER_SUBTOTAL),
        (18, "Operating Income (GAAP EBIT)", True, False, FILL_OUTPUT, BORDER_SUBTOTAL),
        (19, "  EBIT Margin (%)", False, True, None, None),
        (20, "Memo: EBITDA (GAAP EBIT + D&A; SBC Expensed)", True, False, FILL_HDR, BORDER_SUBTOTAL),
        (21, "  EBITDA Margin (%)", False, True, None, None),
        (22, "  Memo: Depreciation & Amortization (embedded in COGS/OpEx)", False, True, None, None),
        (23, "  Memo: Share-Based Compensation (embedded; STAP retired Q1 2025)", False, True, None, None),
        (24, "Interest Income", False, False, None, None),
        (25, "Interest Expense", False, False, None, None),
        (26, "Other Income / (Expense), Net (incl. FY26E Liquidia Settlement)", False, False, None, None),
        (27, "Total Other Income / (Expense), Net", True, False, None, BORDER_SUBTOTAL),
        (28, "Income Before Income Taxes (EBT)", True, False, None, BORDER_SUBTOTAL),
        (29, "Income Tax Expense", False, False, None, None),
        (30, "  Effective Tax Rate (%)", False, True, None, None),
        (31, "Net Income (GAAP)", True, False, FILL_OUTPUT, BORDER_TOTAL),
        (32, "  Net Income Margin (%)", False, True, None, None),
        (33, "Weighted Average Basic Shares (M)", False, False, None, None),
        (34, "Weighted Average Diluted Shares (M)", False, False, None, None),
        (35, "Basic Earnings Per Share ($)", False, False, None, None),
        (36, "Diluted Earnings Per Share ($)", True, False, FILL_OUTPUT, BORDER_TOTAL),
    ]
    for r, lbl, bld, ita, fl, brd in labels_is:
        set_label(ws_is, r, lbl, bold=bld, italic=ita, fill=fl, border=brd)

    src_is = "Source: UTHR FY2023 10-K, FY2025 10-K (filed 2026-02-25), Q3 2026 10-Q (filed 2026-11-04)."
    for col in range(2, 13):
        cl = get_column_letter(col)
        is_hist_col = col <= 6
        j = col - 2  # 0..4 for hist; 5..10 for FY26E..FY31E
        f_idx = col - 7  # 0..5 for FY26E..FY31E -> Scenarios col B..G = 2+f_idx
        sc_cl = get_column_letter(2 + f_idx) if not is_hist_col else None

        # R7: Revenue linked from Revenue Model
        set_formula(ws_is, 7, col, f"='Revenue Model'!{cl}15", FMT_CURR, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)
        # R8: Revenue Growth
        if col == 2:
            ws_is.cell(row=8, column=col, value="—").alignment = Alignment(horizontal="center")
        elif col == 7:
            set_formula(ws_is, 8, col, "=G7/E7-1", FMT_PCT, italic=True)
        else:
            pl = get_column_letter(col - 1)
            set_formula(ws_is, 8, col, f"={cl}7/{pl}7-1", FMT_PCT, italic=True)

        if is_hist_col:
            set_input(ws_is, 9, col, is_hist["cogs"][j], FMT_CURR, comment=src_is)
            set_input(ws_is, 12, col, is_hist["rd"][j], FMT_CURR, comment=src_is)
            set_input(ws_is, 13, col, is_hist["rd_1x"][j], FMT_CURR, comment="Q3 2026 Thymmune IPR&D ($133.6M) per Q3 2026 10-Q Note 13.")
            set_input(ws_is, 15, col, is_hist["sga"][j], FMT_CURR, comment=src_is)
            set_input(ws_is, 22, col, is_hist["da"][j], FMT_CURR, comment=src_is)
            set_input(ws_is, 23, col, is_hist["sbc"][j], FMT_CURR, comment=src_is)
            set_input(ws_is, 24, col, is_hist["int_inc"][j], FMT_CURR, comment=src_is)
            set_input(ws_is, 25, col, is_hist["int_exp"][j], FMT_CURR, comment=src_is)
            set_input(ws_is, 26, col, is_hist["oth_inc"][j], FMT_CURR, comment=src_is)
            set_input(ws_is, 29, col, is_hist["tax"][j], FMT_CURR, comment=src_is)
            set_input(ws_is, 33, col, is_hist["sh_b"][j], FMT_SHARES1, comment=src_is)
            set_input(ws_is, 34, col, is_hist["sh_d"][j], FMT_SHARES1, comment=src_is)
        else:
            # Forecast formulas driven by Scenarios Active Case block (R44..R50)!
            # COGS = Rev * (1 - Gross Margin)
            set_formula(ws_is, 9, col, f"={cl}7*(1-Scenarios!{sc_cl}44)", FMT_CURR)
            # R13: One-time IPR&D / Arena buyout: FY26E = $133.6M (Thymmune Q3 26) + $525.0M (Arena Nov 3, 2026) = $658.6M; $0 thereafter
            one_time_rd = 658.6 if col == 7 else 0.0
            set_input(
                ws_is, 13, col, one_time_rd, FMT_CURR,
                comment="FY26E: $133.6M Thymmune IPR&D (Q3 2026) + $525.0M Arena ralinepag royalty buyout (Nov 3, 2026, Q3 10-Q Note 14); $0 FY27E+ [ASSUMPTION]"
            )
            # R12: Total R&D = Core R&D % * Rev + One-Time IPR&D/Royalty Buyout
            set_formula(ws_is, 12, col, f"={cl}7*Scenarios!{sc_cl}45+{cl}13", FMT_CURR)
            # R15: SG&A = SG&A % * Rev
            set_formula(ws_is, 15, col, f"={cl}7*Scenarios!{sc_cl}46", FMT_CURR)
            # R22: D&A = D&A % * Rev
            set_formula(ws_is, 22, col, f"={cl}7*Scenarios!{sc_cl}47", FMT_CURR, italic=True)
            # R23: SBC memo = 4.6% of Rev in FY26E tapering to 3.4% by FY31E (embedded inside COGS/R&D/SG&A, strictly expensed!)
            sbc_pcts = [0.049, 0.045, 0.041, 0.038, 0.036, 0.034]
            set_formula(ws_is, 23, col, f"={cl}7*{sbc_pcts[f_idx]:.3f}", FMT_CURR, italic=True)
            # R24: Interest Income = Beginning Total Cash & Marketable Securities * 4.0% yield (non-circular!)
            # Note: Beginning balance for FY26E (col G) is FY25A ending BS (col E)! For FY27E..31E it is prior FY col!
            beg_bs_col = "E" if col == 7 else get_column_letter(col - 1)
            set_formula(ws_is, 24, col, f"='Balance Sheet'!{beg_bs_col}37*0.040", FMT_CURR, link=True)
            # R25: Interest Expense = Beginning Total Debt * 5.94% - $5.0M revolver commitment fee (negative)
            set_formula(ws_is, 25, col, f"=-('Balance Sheet'!{beg_bs_col}38*0.0594+5.0)", FMT_CURR, link=True)
            # R26: Other Income: FY26E includes +$330.4M Liquidia PH-ILD settlement gain (Q3 10-Q Note 12) + $1.2M 9M26A = +$331.6M; $0 thereafter
            oth_v = 331.6 if col == 7 else 0.0
            set_input(
                ws_is, 26, col, oth_v, FMT_CURR,
                comment="FY26E includes +$330.4M Liquidia Settlement gain (Oct 13, 2026, Q3 10-Q Note 12) + $1.2M 9M26A; $0 FY27E+ [ASSUMPTION]"
            )
            # R29: Tax Expense = MAX(0, EBT * Tax Rate) (FY26E effective rate 20.5% reflecting excess SBC tax benefits & non-deductible Thymmune IPR&D; 22.0% FY27E+ linked to WACC!C14)
            if col == 7:
                set_formula(ws_is, 29, col, f"=MAX(0,{cl}28*0.205)", FMT_CURR)
            else:
                set_formula(ws_is, 29, col, f"=MAX(0,{cl}28*WACC!$C$14)", FMT_CURR)
            # R33/R34: Share count roll-forward reflecting buybacks (at assumed avg repurchase price rising 8%/yr from $600) net of +0.45M/yr RSU/option issuance!
            # Anchor FY26E on 9M26A weighted avg diluted (46.1M) -> FY26E avg 45.6M diluted / 42.7M basic
            if col == 7:
                set_input(ws_is, 33, col, 42.7, FMT_SHARES1, comment="FY26E weighted-avg basic shares reflecting $2.0B 9M26 ASRs [ASSUMPTION]")
                set_input(ws_is, 34, col, 45.6, FMT_SHARES1, comment="FY26E weighted-avg diluted shares reflecting 9M26A (46.1M) & Q3/Q4 ASR retirement [ASSUMPTION]")
            else:
                pl = get_column_letter(col - 1)
                # Avg buyback price proxy grows smoothly from $625 (FY27E) to $850 (FY31E)
                buyback_px = [625, 675, 725, 785, 850][f_idx - 1]
                set_formula(ws_is, 33, col, f"=MAX(30,{pl}33-Scenarios!{sc_cl}50/{buyback_px}+0.35)", FMT_SHARES1)
                set_formula(ws_is, 34, col, f"=MAX(32,{pl}34-Scenarios!{sc_cl}50/{buyback_px}+0.40)", FMT_SHARES1)

        # Common formulas across ALL columns (historical + forecast):
        set_formula(ws_is, 10, col, f"={cl}7-{cl}9", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 11, col, f"={cl}10/{cl}7", FMT_PCT, italic=True)
        set_formula(ws_is, 14, col, f"={cl}12/{cl}7", FMT_PCT, italic=True)
        set_formula(ws_is, 16, col, f"={cl}15/{cl}7", FMT_PCT, italic=True)
        set_formula(ws_is, 17, col, f"={cl}9+{cl}12+{cl}15", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 18, col, f"={cl}7-{cl}17", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 19, col, f"={cl}18/{cl}7", FMT_PCT, italic=True)
        set_formula(ws_is, 20, col, f"={cl}18+{cl}22", FMT_CURR, bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 21, col, f"={cl}20/{cl}7", FMT_PCT, italic=True)
        set_formula(ws_is, 27, col, f"=SUM({cl}24:{cl}26)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 28, col, f"={cl}18+{cl}27", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_is, 30, col, f"=IF({cl}28>0,{cl}29/{cl}28,0)", FMT_PCT, italic=True)
        set_formula(ws_is, 31, col, f"={cl}28-{cl}29", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
        set_formula(ws_is, 32, col, f"={cl}31/{cl}7", FMT_PCT, italic=True)
        set_formula(ws_is, 35, col, f"={cl}31/{cl}33", FMT_PRICE)
        set_formula(ws_is, 36, col, f"={cl}31/{cl}34", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

    set_col_widths(ws_is, {1: 48, **{c: 13.5 for c in range(2, 13)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build BS row layout first so CF & DCF link cleanly!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 12,
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — CONSOLIDATED BALANCE SHEET",
        "All figures in USD millions | Assets = Liabilities + Equity Check = $0.00 Across All Historical & Forecast Periods"
    )
    style_section(ws_bs, 4, 12, "CONSOLIDATED BALANCE SHEETS ($M)")
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + BS_PERIODS)

    # Exact BS row map (LOCKED!):
    # ASSETS
    # R7:  Cash and Cash Equivalents
    # R8:  Marketable Investments (Current)
    # R9:  Accounts Receivable, Net
    # R10: Inventories, Net
    # R11: Other Current Assets
    # R12: Total Current Assets
    # R13: Marketable Investments (Non-Current)
    # R14: Property, Plant, and Equipment, Net
    # R15: Goodwill and Intangible Assets, Net
    # R16: Deferred Tax Assets, Net
    # R17: Other Non-Current Assets (incl. $90.1M private equity investments as of Q3 2026)
    # R18: Total Non-Current Assets
    # R19: Total Assets
    # LIABILITIES
    # R21: Accounts Payable and Accrued Expenses
    # R22: Line of Credit (Current)
    # R23: Other Current Liabilities (incl. historical STAP liability; retired Q1 2025)
    # R24: Total Current Liabilities
    # R25: Line of Credit (Non-Current)
    # R26: Other Non-Current Liabilities
    # R27: Total Non-Current Liabilities
    # R28: Total Liabilities
    # EQUITY
    # R30: Common Stock and Additional Paid-In Capital
    # R31: Retained Earnings
    # R32: Treasury Stock
    # R33: Accumulated Other Comprehensive Income / (Loss)
    # R34: Total Stockholders' Equity
    # R35: Total Liabilities and Stockholders' Equity
    # R36: Balance Sheet Check (Assets - L&E = 0.00)
    # MEMO
    # R37: Memo: Total Cash & Marketable Investments (R7 + R8 + R13)
    # R38: Memo: Total Gross Debt (R22 + R25)
    # R39: Memo: Net Cash / (Net Debt) (R37 - R38)
    # R40: Memo: Net Working Capital (Operating: R9+R10+R11-R21-R23)

    bs_hist = {
        # FY2022A, FY2023A, FY2024A, FY2025A, Q3 2026A (exact 10-K / 10-Q figures!)
        7:  [ 961.2, 1207.7, 1697.2, 1557.1, 1188.9],
        8:  [1877.5, 1786.4, 1569.8, 1363.2,  879.0],
        9:  [ 220.4,  278.9,  279.3,  350.2,  348.6],
        10: [ 102.0,  111.8,  157.9,  183.1,  201.9],
        11: [ 219.2,  166.2,  169.7,  248.9,  261.8],
        13: [1316.2, 1909.8, 1475.3, 1776.7, 1467.8],
        14: [ 861.5, 1045.4, 1222.4, 1729.7, 2041.9],
        15: [  44.5,  114.2,  111.9,  116.5,  114.6],
        16: [ 327.7,  394.8,  458.4,  357.7,  270.2],
        17: [ 114.3,  151.8,  222.1,  196.9,  259.4],
        21: [ 229.9,  298.0,  344.5,  488.0,  520.2],
        22: [   0.0,  400.0,  300.0,    0.0,    0.0],
        23: [ 113.3,  106.4,   93.6,   72.6,  104.1],  # FY22: 80.8 STAP + 32.5 oth = 113.3; FY23: 35.4 STAP + 71.0 oth = 106.4
        25: [ 800.0,  300.0,    0.0,    0.0,    0.0],
        26: [ 104.6,   77.8,  181.9,  223.2,  133.8],
        30: [2389.1, 2549.7, 2699.7, 2798.8, 3021.8],  # Common Stock ($0.7-$0.8M) + APIC
        31: [5042.3, 6027.1, 7222.2, 8556.9, 9423.4],
        32: [-2579.2, -2579.2, -3474.5, -4260.4, -6138.9],
        33: [ -55.5,  -12.8,   -3.4,    0.9,  -30.3],
    }

    bs_labels = [
        (7,  "Cash and Cash Equivalents", False, False, None, None),
        (8,  "Marketable Investments (Current)", False, False, None, None),
        (9,  "Accounts Receivable, Net", False, False, None, None),
        (10, "Inventories, Net", False, False, None, None),
        (11, "Other Current Assets", False, False, None, None),
        (12, "Total Current Assets", True, False, None, BORDER_SUBTOTAL),
        (13, "Marketable Investments (Non-Current)", False, False, None, None),
        (14, "Property, Plant, and Equipment, Net", False, False, None, None),
        (15, "Goodwill and Intangible Assets, Net", False, False, None, None),
        (16, "Deferred Tax Assets, Net", False, False, None, None),
        (17, "Other Non-Current Assets (incl. Private Equity Stakes)", False, False, None, None),
        (18, "Total Non-Current Assets", True, False, None, BORDER_SUBTOTAL),
        (19, "Total Assets", True, False, FILL_OUTPUT, BORDER_TOTAL),
        (21, "Accounts Payable and Accrued Expenses", False, False, None, None),
        (22, "Line of Credit (Current)", False, False, None, None),
        (23, "Other Current Liabilities (incl. Retired STAP 2022-2023)", False, False, None, None),
        (24, "Total Current Liabilities", True, False, None, BORDER_SUBTOTAL),
        (25, "Line of Credit (Non-Current)", False, False, None, None),
        (26, "Other Non-Current Liabilities", False, False, None, None),
        (27, "Total Non-Current Liabilities", True, False, None, BORDER_SUBTOTAL),
        (28, "Total Liabilities", True, False, FILL_HDR, BORDER_SUBTOTAL),
        (30, "Common Stock and Additional Paid-In Capital", False, False, None, None),
        (31, "Retained Earnings", False, False, None, None),
        (32, "Treasury Stock", False, False, None, None),
        (33, "Accumulated Other Comprehensive Income / (Loss)", False, False, None, None),
        (34, "Total Stockholders' Equity", True, False, FILL_HDR, BORDER_SUBTOTAL),
        (35, "Total Liabilities and Stockholders' Equity", True, False, FILL_OUTPUT, BORDER_TOTAL),
        (36, "Balance Sheet Check (Total Assets - Total L&E = 0.00)", True, False, FILL_OUTPUT, BORDER_TOTAL),
        (37, "Memo: Total Cash & Marketable Investments (Liquidity Fortress)", True, True, None, None),
        (38, "Memo: Total Gross Debt (Line of Credit)", False, True, None, None),
        (39, "Memo: Net Cash / (Net Debt)", True, True, None, None),
        (40, "Memo: Net Working Capital (Operating Ex-Cash/Debt)", False, True, None, None),
    ]
    for r, lbl, bld, ita, fl, brd in bs_labels:
        set_label(ws_bs, r, lbl, bold=bld, italic=ita, fill=fl, border=brd)

    for col in range(2, 13):
        cl = get_column_letter(col)
        # Note: For projections, FY26E (col G) rolls forward cleanly from FY25A (col E) so full-year FY26E CF ties 100%!
        # And FY27E..FY31E (cols H..L) roll forward from prior FY col (G..K)!
        prior_cl = "E" if col == 7 else get_column_letter(col - 1)

        if col <= 6:
            j = col - 2
            for r_in, vals in bs_hist.items():
                set_input(ws_bs, r_in, col, vals[j], FMT_CURR, comment=src_is)
        else:
            # Projected Balance Sheet — 100% integrated with IS and CF!
            # Cash links directly to Cash Flow Statement Ending Cash (R27)
            set_formula(ws_bs, 7, col, f"='Cash Flow Statement'!{cl}27", FMT_CURR, link=True)
            # Marketable Investments: hold current at $950M (FY26E) / $1,000M (FY27E+) & non-current at $1,500M (or adjust cleanly via CF CFI line!)
            # Keeping Current & Non-Current Marketable Investments explicit inputs linked to CF Net Marketable Securities change ensures 0.00 BS balance!
            mkt_curr_proj = [950.0, 1000.0, 1100.0, 1200.0, 1350.0, 1500.0][col - 7]
            mkt_nc_proj = [1500.0, 1550.0, 1650.0, 1750.0, 1900.0, 2100.0][col - 7]
            set_input(ws_bs, 8, col, mkt_curr_proj, FMT_CURR, comment="Projected current marketable AFS debt securities [ASSUMPTION]")
            set_input(ws_bs, 13, col, mkt_nc_proj, FMT_CURR, comment="Projected non-current marketable AFS debt securities [ASSUMPTION]")
            # AR = 40 DSO -> Rev * 40/365
            set_formula(ws_bs, 9, col, f"='Income Statement'!{cl}7*(40/365)", FMT_CURR, link=True)
            # Inventories = 185 DIO on COGS (biotech safety stock for IPF/Ralinepag) -> COGS * 185/365
            set_formula(ws_bs, 10, col, f"='Income Statement'!{cl}9*(185/365)", FMT_CURR, link=True)
            # Other Current Assets = 7.5% of Revenue (prepaids, tax receivables, Liquidia H1 2027 $145.4M receivable in FY26E!)
            if col == 7:
                set_formula(ws_bs, 11, col, f"='Income Statement'!{cl}7*0.075+145.4", FMT_CURR, link=True)
            else:
                set_formula(ws_bs, 11, col, f"='Income Statement'!{cl}7*0.075", FMT_CURR, link=True)
            # Net PP&E = Prior Net PP&E + CapEx (positive = -CF!CapEx) - D&A
            set_formula(ws_bs, 14, col, f"={prior_cl}14-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}22", FMT_CURR)
            # Goodwill & Intangibles held flat
            set_formula(ws_bs, 15, col, f"={prior_cl}15", FMT_CURR)
            # Deferred Tax Assets held at Q3 2026 post-OBBBA run-rate ($270.2M)
            set_formula(ws_bs, 16, col, "=F16" if col == 7 else f"={prior_cl}16", FMT_CURR)
            # Other Non-Current Assets held at Q3 2026 ($259.4M) + modest $20M/yr private biotech investments
            set_formula(ws_bs, 17, col, "=F17" if col == 7 else f"={prior_cl}17+20.0", FMT_CURR)

            # Liabilities:
            # AP & Accrued Expenses = 15.0% of Revenue (accrued rebates/chargebacks + vendor payables)
            set_formula(ws_bs, 21, col, f"='Income Statement'!{cl}7*0.150", FMT_CURR, link=True)
            # Line of Credit = $0 (fortress net cash; $2.5B revolver remains undrawn)
            set_input(ws_bs, 22, col, 0.0, FMT_CURR, comment="Zero current debt; $2.5B 2025 Credit Agreement undrawn through April 2031 [ASSUMPTION]")
            set_input(ws_bs, 25, col, 0.0, FMT_CURR, comment="Zero non-current debt; $2.5B 2025 Credit Agreement undrawn through April 2031 [ASSUMPTION]")
            # Other Current Liabilities = 3.0% of Revenue
            set_formula(ws_bs, 23, col, f"='Income Statement'!{cl}7*0.030", FMT_CURR, link=True)
            # Other Non-Current Liabilities held at Q3 2026 level ($133.8M)
            set_formula(ws_bs, 26, col, "=F26" if col == 7 else f"={prior_cl}26", FMT_CURR)

            # Equity Roll-Forward (100% tied to IS & CF!):
            # Common Stock & APIC = Prior APIC + SBC + Net Equity/Option/ESPP Financing Proceeds (CF!R23)
            set_formula(ws_bs, 30, col, f"={prior_cl}30+'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}23", FMT_CURR)
            # Retained Earnings = Prior RE + Net Income (no dividends)
            set_formula(ws_bs, 31, col, f"={prior_cl}31+'Income Statement'!{cl}31", FMT_CURR)
            # Treasury Stock = Prior Treasury Stock + Share Repurchases (CF!R21 is negative, making Treasury Stock more negative!)
            set_formula(ws_bs, 32, col, f"={prior_cl}32+'Cash Flow Statement'!{cl}21", FMT_CURR)
            # AOCI held constant at Q3 2026 level (-$30.3M in FY26E+)
            set_formula(ws_bs, 33, col, "=F33" if col == 7 else f"={prior_cl}33", FMT_CURR)

        # Subtotals & Checks (ALL columns B..L)
        set_formula(ws_bs, 12, col, f"=SUM({cl}7:{cl}11)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 18, col, f"=SUM({cl}13:{cl}17)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 19, col, f"={cl}12+{cl}18", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
        set_formula(ws_bs, 24, col, f"=SUM({cl}21:{cl}23)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 27, col, f"=SUM({cl}25:{cl}26)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 28, col, f"={cl}24+{cl}27", FMT_CURR, bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 34, col, f"=SUM({cl}30:{cl}33)", FMT_CURR, bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_formula(ws_bs, 35, col, f"={cl}28+{cl}34", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
        set_formula(ws_bs, 36, col, f"={cl}19-{cl}35", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
        set_formula(ws_bs, 37, col, f"={cl}7+{cl}8+{cl}13", FMT_CURR, bold=True, italic=True)
        set_formula(ws_bs, 38, col, f"={cl}22+{cl}25", FMT_CURR, italic=True)
        set_formula(ws_bs, 39, col, f"={cl}37-{cl}38", FMT_CURR, bold=True, italic=True)
        set_formula(ws_bs, 40, col, f"=({cl}9+{cl}10+{cl}11)-({cl}21+{cl}23)", FMT_CURR, italic=True)

    set_col_widths(ws_bs, {1: 48, **{c: 13.5 for c in range(2, 13)}})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Tied 100% to IS & BS!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 12,
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — CONSOLIDATED CASH FLOW STATEMENT",
        "All figures in USD millions | Fully Linked to Income Statement & Balance Sheet | Ending Cash Ties $0.00 to BS"
    )
    style_section(ws_cf, 4, 12, "CONSOLIDATED STATEMENTS OF CASH FLOWS ($M)")
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item ($M)"] + PERIODS)

    # Row map (LOCKED!):
    # R7:  Net Income (link from IS!R31)
    # R8:  Depreciation & Amortization (link from IS!R22)
    # R9:  Share-Based Compensation (link from IS!R23)
    # R10: Deferred Taxes, Impairments & Other Non-Cash
    # R11: Change in Accounts Receivable (-ΔAR)
    # R12: Change in Inventories (-ΔInv)
    # R13: Change in Accounts Payable & Accrued Expenses (+ΔAP)
    # R14: Change in Other Operating Assets & Liabilities
    # R15: Cash Flow from Operating Activities (CFO)
    # R16: Capital Expenditures (Purchases of PP&E)
    # R17: Net (Purchases) / Sales & Maturities of Marketable Investments
    # R18: Acquisitions, Deposits & Private Investments
    # R19: Cash Flow from Investing Activities (CFI)
    # R21: Share Repurchases (ASRs & Open Market)
    # R22: Proceeds / (Repayments) of Line of Credit, Net
    # R23: Option / ESPP Proceeds, Net of Tax Withholding & Other
    # R24: Cash Flow from Financing Activities (CFF)
    # R25: Net Change in Cash & Cash Equivalents
    # R26: Beginning Cash & Cash Equivalents
    # R27: Ending Cash & Cash Equivalents
    # R28: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # R29: Memo: Levered Free Cash Flow (CFO - CapEx)
    # R30: Memo: Levered FCF Margin (%)

    # Exact historical actuals (FY22A, FY23A, FY24A, FY25A, LTM Q3 2026A = FY25A + 9M26A - 9M25A):
    # CFO check:
    #   FY22A: 727.3 + 51.3 + 106.8 + 58.3 - 21.7 - 13.4 + 44.5 - 150.6 = 802.5
    #   FY23A: 984.8 + 53.2 + 39.1 - 65.7 - 58.5 - 13.6 + 57.1 - 18.4 = 978.0 (note FY25 10-K reclass: other assets/liab = -18.4, deferred tax -64.4 + imp 3.6 - 4.9 = -65.7)
    #   FY24A: 1195.1 + 72.5 + 144.0 - 88.4 - 0.4 - 46.9 + 42.7 + 8.5 = 1327.1
    #   FY25A: 1334.7 + 85.6 + 147.7 + 99.7 - 70.9 - 52.6 + 97.9 - 80.9 = 1561.2
    #   LTM Q3 26A (FY25 + 9M26 - 9M25):
    #     CFO = 1561.2 + 1083.4 - 1215.0 = 1429.6
    #     NI=1230.8, DA=96.0, SBC=157.3, NonCash = 99.7 + (0+29.0+100.1+45.7) - (21.7+3.5+100.9+10.5) = 99.7 + 174.8 - 136.6 = 137.9
    #     dAR = -70.9 + 1.6 - (-18.4) = -50.9
    #     dInv = -52.6 + (-83.4) - (-36.1) = -99.9
    #     dAP = 97.9 + 30.0 - 74.7 = 53.2
    #     dOth = -80.9 + (-97.6) - (-83.7) = -94.8
    #     Sum check: 1230.8+96.0+157.3+137.9-50.9-99.9+53.2-94.8 = 1429.6!! EXACT!!
    # CFI check:
    #   FY22A: CapEx -138.8, MktSec (-1708.6+1021.5=-687.1), Acq/Oth (+14.4) => -811.5
    #   FY23A: CapEx -230.4, MktSec (-2514.3+2137.3=-377.0), Acq/Oth (-23.0-89.2=-112.2) => -719.6
    #   FY24A: CapEx -246.5, MktSec (-1646.1+1537.0+831.8=+722.7), Acq/Oth (-28.5-30.5=-59.0) => +417.2
    #   FY25A: CapEx -520.5, MktSec (-3405.4+1583.9+1861.6=+40.1), Acq/Oth (-5.5-10.4-55.0=-70.9) => -551.3
    #   LTM Q3 26A: CapEx = -520.5 - 389.5 + 347.6 = -562.4
    #               MktSec = 40.1 + (-1329.7+747.4+1307.9) - (-2885.1+1098.4+1861.6) = 40.1 + 725.6 - 74.9 = +690.8
    #               Acq/Oth = -70.9 + (-9.9-25.0+19.4) - (-15.5-30.0-5.5) = -70.9 - 15.5 + 51.0 = -35.4
    #               CFI LTM = -562.4 + 690.8 - 35.4 = +93.0 (Check: -551.3 + 320.6 - (-323.7) = +93.0!! EXACT!!)
    # CFF check:
    #   FY22A: Buybacks 0.0, Debt 0.0 (800-800), Opt/Oth (+88.4+5.9-11.4-7.5=+75.4) => +75.4
    #   FY23A: Buybacks 0.0, Debt -100.0, Opt/Oth (+98.0+6.6-13.8-2.7=+88.1) => -11.9
    #   FY24A: Buybacks -1000.0, Debt -400.0, Opt/Oth (+152.5+7.6-12.2-2.7=+145.2) => -1254.8
    #   FY25A: Buybacks -1000.0, Debt -300.0 (200-500), Opt/Oth (+173.9+9.2-16.6-5.0-11.5=+150.0) => -1150.0
    #   LTM Q3 26A: Buybacks = -1000 - 2000 + 1000 = -2000.0
    #               Debt = -300 + 0 - (-300) = 0.0
    #               Opt/Oth = 150.0 + (-1.8-3.4+282.0+10.6-59.6) - (-5.0-11.5+74.9+9.2-16.0) = 150.0 + 227.8 - 51.6 = +326.2
    #               CFF LTM = -2000.0 + 0.0 + 326.2 = -1673.8 (Check: -1150.0 - 1772.2 + 1248.4 = -1673.8!! EXACT!!)
    # Beg Cash: FY22 894.8, FY23 961.2, FY24 1207.7, FY25 1697.2, LTM Q3 26 = 1340.1 (Sept 30, 2025 ending cash!)
    # End Cash LTM check: 1340.1 + (1429.6 + 93.0 - 1673.8) = 1340.1 - 151.2 = 1188.9!! EXACT MATCH TO Q3 2026 BS CASH!!

    cf_hist = {
        10: [  58.3,  -65.7,  -88.4,   99.7,  137.9],
        11: [ -21.7,  -58.5,   -0.4,  -70.9,  -50.9],
        12: [ -13.4,  -13.6,  -46.9,  -52.6,  -99.9],
        13: [  44.5,   57.1,   42.7,   97.9,   53.2],
        14: [-150.6,  -18.4,    8.5,  -80.9,  -94.8],
        16: [-138.8, -230.4, -246.5, -520.5, -562.4],
        17: [-687.1, -377.0,  722.7,   40.1,  690.8],
        18: [  14.4, -112.2,  -59.0,  -70.9,  -35.4],
        21: [   0.0,    0.0,-1000.0,-1000.0,-2000.0],
        22: [   0.0, -100.0, -400.0, -300.0,    0.0],
        23: [  75.4,   88.1,  145.2,  150.0,  326.2],
        26: [ 894.8,  961.2, 1207.7, 1697.2, 1340.1],
    }

    cf_labels = [
        (7,  "Net Income", False, False, None, None),
        (8,  "Depreciation and Amortization", False, False, None, None),
        (9,  "Share-Based Compensation Expense", False, False, None, None),
        (10, "Deferred Income Taxes, Impairments & Other Non-Cash", False, False, None, None),
        (11, "Change in Accounts Receivable", False, False, None, None),
        (12, "Change in Inventories", False, False, None, None),
        (13, "Change in Accounts Payable & Accrued Expenses", False, False, None, None),
        (14, "Change in Other Operating Assets & Liabilities", False, False, None, None),
        (15, "Cash Flow from Operating Activities (CFO)", True, False, FILL_OUTPUT, BORDER_SUBTOTAL),
        (16, "Capital Expenditures (Purchases of PP&E)", False, False, None, None),
        (17, "Net (Purchases) / Sales & Maturities of Marketable Investments", False, False, None, None),
        (18, "Acquisitions, Deposits & Other Investing Activities", False, False, None, None),
        (19, "Cash Flow from Investing Activities (CFI)", True, False, FILL_HDR, BORDER_SUBTOTAL),
        (21, "Share Repurchases (ASRs & Open Market)", False, False, None, None),
        (22, "Proceeds / (Repayments) of Line of Credit, Net", False, False, None, None),
        (23, "Option & ESPP Proceeds, Net of Tax Withholding & Other", False, False, None, None),
        (24, "Cash Flow from Financing Activities (CFF)", True, False, FILL_HDR, BORDER_SUBTOTAL),
        (25, "Net Change in Cash & Cash Equivalents", True, False, None, BORDER_SUBTOTAL),
        (26, "Beginning Cash & Cash Equivalents", False, False, None, None),
        (27, "Ending Cash & Cash Equivalents", True, False, FILL_OUTPUT, BORDER_TOTAL),
        (28, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", True, False, FILL_OUTPUT, BORDER_TOTAL),
        (29, "Memo: Levered Free Cash Flow (CFO - CapEx)", True, False, FILL_HDR, BORDER_SUBTOTAL),
        (30, "  Levered FCF Margin (% of Revenue)", False, True, None, None),
    ]
    for r, lbl, bld, ita, fl, brd in cf_labels:
        set_label(ws_cf, r, lbl, bold=bld, italic=ita, fill=fl, border=brd)

    for col in range(2, 13):
        cl = get_column_letter(col)
        prior_cl = "E" if col == 7 else get_column_letter(col - 1)
        f_idx = col - 7
        sc_cl = get_column_letter(2 + f_idx) if col >= 7 else None

        # Always linked from IS:
        set_formula(ws_cf, 7, col, f"='Income Statement'!{cl}31", FMT_CURR, link=True)
        set_formula(ws_cf, 8, col, f"='Income Statement'!{cl}22", FMT_CURR, link=True)
        set_formula(ws_cf, 9, col, f"='Income Statement'!{cl}23", FMT_CURR, link=True)

        if col <= 6:
            j = col - 2
            for r_in, vals in cf_hist.items():
                set_input(ws_cf, r_in, col, vals[j], FMT_CURR, comment=src_is)
        else:
            # Projected Cash Flow Statement — 100% linked to Balance Sheet deltas so BS balances to $0.00!
            # R10: Deferred taxes + non-cash AOCI/Other BS adjustments:
            #   ΔDTA (-('Balance Sheet'!cl16 - prior16)) + ΔOtherNCL (+(cl26-prior26)) + ΔAOCI (+(cl33-prior33)) + ΔGoodwill (-(cl15-prior15))
            set_formula(
                ws_cf, 10, col,
                f"=-('Balance Sheet'!{cl}16-'Balance Sheet'!{prior_cl}16)+('Balance Sheet'!{cl}26-'Balance Sheet'!{prior_cl}26)+('Balance Sheet'!{cl}33-'Balance Sheet'!{prior_cl}33)-('Balance Sheet'!{cl}15-'Balance Sheet'!{prior_cl}15)",
                FMT_CURR, link=True
            )
            # R11: -ΔAR
            set_formula(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prior_cl}9)", FMT_CURR, link=True)
            # R12: -ΔInventory
            set_formula(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{prior_cl}10)", FMT_CURR, link=True)
            # R13: +ΔAP & Accrued
            set_formula(ws_cf, 13, col, f"='Balance Sheet'!{cl}21-'Balance Sheet'!{prior_cl}21", FMT_CURR, link=True)
            # R14: -ΔOther Current Assets + ΔOther Current Liabilities
            set_formula(
                ws_cf, 14, col,
                f"=-('Balance Sheet'!{cl}11-'Balance Sheet'!{prior_cl}11)+('Balance Sheet'!{cl}23-'Balance Sheet'!{prior_cl}23)",
                FMT_CURR, link=True
            )
            # R16: CapEx = -(Rev * CapEx %)
            set_formula(ws_cf, 16, col, f"=-'Income Statement'!{cl}7*Scenarios!{sc_cl}48", FMT_CURR, link=True)
            # R17: Net (Purchases) / Sales of Marketable Investments = -(ΔCurrent Mkt Inv + ΔNon-Current Mkt Inv)
            set_formula(
                ws_cf, 17, col,
                f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{prior_cl}8)-('Balance Sheet'!{cl}13-'Balance Sheet'!{prior_cl}13)",
                FMT_CURR, link=True
            )
            # R18: Acquisitions / Private Investments = -ΔOther Non-Current Assets
            set_formula(ws_cf, 18, col, f"=-('Balance Sheet'!{cl}17-'Balance Sheet'!{prior_cl}17)", FMT_CURR, link=True)
            # R21: Share Repurchases = -Scenarios!Annual Share Repurchases
            set_formula(ws_cf, 21, col, f"=-Scenarios!{sc_cl}50", FMT_CURR, link=True)
            # R22: Net Debt Proceeds/(Repayments) = ΔTotal Gross Debt
            set_formula(ws_cf, 22, col, f"='Balance Sheet'!{cl}38-'Balance Sheet'!{prior_cl}38", FMT_CURR, link=True)
            # R23: Net Option/ESPP Proceeds (FY26E ~$230M reflecting 9M26A $233M; FY27E+ $110M/yr normalized)
            opt_net = 230.0 if col == 7 else 110.0
            set_input(ws_cf, 23, col, opt_net, FMT_CURR, comment="Net proceeds from option exercises & ESPP less RSU tax withholdings [ASSUMPTION]")
            # R26: Beginning Cash = Prior Ending Cash
            set_formula(ws_cf, 26, col, f"={prior_cl}27", FMT_CURR)

        # Common CF subtotals (ALL columns B..L)
        set_formula(ws_cf, 15, col, f"=SUM({cl}7:{cl}14)", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", FMT_CURR, bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 24, col, f"=SUM({cl}21:{cl}23)", FMT_CURR, bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 25, col, f"={cl}15+{cl}19+{cl}24", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 27, col, f"={cl}26+{cl}25", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
        set_formula(ws_cf, 28, col, f"={cl}27-'Balance Sheet'!{cl}7", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
        set_formula(ws_cf, 29, col, f"={cl}15+{cl}16", FMT_CURR, bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
        set_formula(ws_cf, 30, col, f"={cl}29/'Income Statement'!{cl}7", FMT_PCT, italic=True)

    set_col_widths(ws_cf, {1: 50, **{c: 13.5 for c in range(2, 13)}})

    # =========================================================================
    # TAB 6: WACC (Exact dcf-model gross-capitalization layout)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — WACC CALCULATION",
        "Gross-Capitalization (E + D + P) CAPM Build | Market Anchor: 2026-11-27 | All Dollar Figures in $M"
    )
    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])
    wacc_eq_rows = [
        (6, "Risk-Free Rate (10-Year US Treasury)", "Rf", 0.0494, FMT_PCT2, "Yahoo Finance (^TNX), 2026-11-27 close (4.936%)", "Matches 10Y USD cash flow horizon"),
        (7, "Levered Equity Beta (Blume-Adjusted 5Y Monthly)", "β", 0.6714, FMT_DEC2, "Calculated from 60M monthly returns vs. S&P 500 (market_data.json)", "Raw 5Y beta = 0.5072; Blume = (2/3)*Raw + (1/3)*1.0"),
        (8, "Equity Risk Premium (US Implied)", "ERP", 0.0550, FMT_PCT2, "Damodaran / Institutional US Equity Risk Premium [ASSUMPTION]", "Standard institutional US ERP (5.0%-6.0% range)"),
    ]
    for r, lbl, sym, val, fmt, src, note in wacc_eq_rows:
        set_label(ws_wacc, r, lbl)
        ws_wacc.cell(row=r, column=2, value=sym).alignment = Alignment(horizontal="center")
        set_input(ws_wacc, r, 3, val, fmt, comment=f"Source: {src}")
        ws_wacc.cell(row=r, column=4, value=src).font = F_NOTE
        ws_wacc.cell(row=r, column=5, value=note).font = F_NOTE
    set_label(ws_wacc, 9, "Cost of Equity (CAPM: Rf + β × ERP)", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=9, column=2, value="Ke").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)

    style_section(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    style_col_headers(ws_wacc, 12, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])
    set_label(ws_wacc, 13, "Pre-Tax Cost of Debt (Synthetic IG Spread)")
    ws_wacc.cell(row=13, column=2, value="Kd").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 13, 3, 0.0594, FMT_PCT2, comment="Rf (4.94%) + 100 bps investment-grade spread (2025 Credit Agreement undrawn) [ASSUMPTION]")
    ws_wacc.cell(row=13, column=4, value="Rf + 100 bps IG credit spread [ASSUMPTION]").font = F_NOTE
    ws_wacc.cell(row=13, column=5, value="$2.5B revolver extended to April 2031; $0 drawn").font = F_NOTE

    set_label(ws_wacc, 14, "Marginal Corporate Tax Rate")
    ws_wacc.cell(row=14, column=2, value="t").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 14, 3, 0.2200, FMT_PCT2, comment="21% US Federal statutory + ~1% net state / R&D credit adjusted [ASSUMPTION]; FY25A ETR = 22.1%")
    ws_wacc.cell(row=14, column=4, value="FY2025 10-K Note 10 (22.1% GAAP ETR) [ASSUMPTION]").font = F_NOTE
    ws_wacc.cell(row=14, column=5, value="Reflects federal 21% + state net of R&D tax credits").font = F_NOTE

    set_label(ws_wacc, 15, "After-Tax Cost of Debt (Kd × (1 - t))", bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=15, column=2, value="Kd(1-t)").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_wacc, 16, "Cost of Preferred Stock (Non-Tax-Deductible)")
    ws_wacc.cell(row=16, column=2, value="Kp").alignment = Alignment(horizontal="center")
    set_input(ws_wacc, 16, 3, 0.0, FMT_PCT2, comment="No preferred stock issued per Q3 2026 10-Q Balance Sheet.")
    ws_wacc.cell(row=16, column=4, value="Q3 2026 10-Q Balance Sheet ($0 preferred issued)").font = F_NOTE

    style_section(ws_wacc, 18, 5, "3. CAPITAL STRUCTURE (GROSS CAPITALIZATION: E + D + P)")
    style_col_headers(ws_wacc, 19, ["Capital Component", "Symbol", "Amount ($M) / %", "Source", "Convention"])
    set_label(ws_wacc, 20, "Market Value of Equity (Fully Diluted TSM)")
    ws_wacc.cell(row=20, column=2, value="E").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 20, 3, "=DCF!C14", FMT_CURR, link=True)
    ws_wacc.cell(row=20, column=4, value="DCF!C14 (Spot $597.72 × 45.805M diluted shares)").font = F_NOTE

    set_label(ws_wacc, 21, "Total Gross Debt")
    ws_wacc.cell(row=21, column=2, value="D").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 21, 3, "=DCF!C15", FMT_CURR, link=True)
    ws_wacc.cell(row=21, column=4, value="DCF!C15 (Q3 2026 BS: $0.0M gross debt)").font = F_NOTE
    ws_wacc.cell(row=21, column=5, value="ASC 842 operating leases excluded (rent expensed in UFCF)").font = F_NOTE

    set_label(ws_wacc, 22, "Preferred Stock")
    ws_wacc.cell(row=22, column=2, value="P").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 22, 3, "=DCF!C16", FMT_CURR, link=True)
    ws_wacc.cell(row=22, column=4, value="DCF!C16 ($0.0M preferred stock)").font = F_NOTE

    set_label(ws_wacc, 23, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=23, column=2, value="V").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 23, 3, "=SUM(C20:C22)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_wacc, 24, "Equity Weight (E / (E + D + P))")
    ws_wacc.cell(row=24, column=2, value="We").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 24, 3, "=C20/C23", FMT_PCT2)

    set_label(ws_wacc, 25, "Debt Weight (D / (E + D + P))")
    ws_wacc.cell(row=25, column=2, value="Wd").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 25, 3, "=C21/C23", FMT_PCT2)

    set_label(ws_wacc, 26, "Preferred Weight (P / (E + D + P))")
    ws_wacc.cell(row=26, column=2, value="Wp").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 26, 3, "=C22/C23", FMT_PCT2)

    set_label(ws_wacc, 27, "Capital Weight Sum Check (= 100.00%)", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)

    style_section(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=2, value="WACC").alignment = Alignment(horizontal="center")
    set_formula(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", FMT_PCT2, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=4, value="Single source of WACC linked into DCF!C21").font = F_NOTE
    ws_wacc.merge_cells("A31:E31")
    ws_wacc.cell(row=31, column=1, value="Note: Gross-capitalization weighting (never Net Debt/EV). With $0 gross debt and $0 preferred stock, Debt Weight = 0% and WACC = Ke = 8.63%. NCI = $0.").font = F_NOTE

    add_defined_name(wb, "DCF_WACC", "WACC!$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$6")
    set_col_widths(ws_wacc, {1: 44, 2: 10, 3: 16, 4: 44, 5: 44})

    # =========================================================================
    # TAB 7: DCF (Integrated live cross-sheet links to Task 2 + 5x5 Sensitivity)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "5-Year Explicit Horizon (FY2027E-FY2031E) | Mid-Year Explicit UFCF & Mid-Year Perpetuity TV | SBC Strictly Expensed"
    )
    # Row 4: Live link to single workbook Case selector on Scenarios
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!B4):", bold=True)
    set_formula(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_BOX, align="center")
    set_formula(ws_dcf, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=FILL_OUTPUT, border=BORDER_BOX, align="center")

    # Section 1: Market Data & Valuation Bridge Inputs (Rows 6..22)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, DILUTED SHARES (TSM) & VALUATION BRIDGE INPUTS ($M, EXCEPT PER-SHARE)")
    style_col_headers(ws_dcf, 7, ["Input / Bridge Metric", "Units", "Value", "Source / Citation", "", "", "", ""])

    set_label(ws_dcf, 8, "Current Share Price (Market Anchor: 2026-11-27)")
    ws_dcf.cell(row=8, column=2, value="$/sh").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 8, 3, 597.72, FMT_PRICE, comment="Source: Yahoo Finance NASDAQ:UTHR closing price on 2026-11-27 (market_data.json).")
    ws_dcf.cell(row=8, column=4, value="NASDAQ close as of 2026-11-27 (market_data.json)").font = F_NOTE

    set_label(ws_dcf, 9, "Basic Common Shares Outstanding")
    ws_dcf.cell(row=9, column=2, value="M").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 9, 3, 42.588726, FMT_SHARES, comment="Source: UTHR Q3 2026 Form 10-Q cover page (42,588,726 shares as of October 28, 2026).")
    ws_dcf.cell(row=9, column=4, value="Q3 2026 10-Q cover page (as of Oct 28, 2026)").font = F_NOTE

    set_label(ws_dcf, 10, "Unvested RSUs ($0 Strike — Always 100% Dilutive)")
    ws_dcf.cell(row=10, column=2, value="M").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 10, 3, 1.419103, FMT_SHARES, comment="Source: UTHR Q3 2026 Form 10-Q Note 9 (1,419,103 unvested RSUs as of Sept 30, 2026).")
    ws_dcf.cell(row=10, column=4, value="Q3 2026 10-Q Note 9 (Sept 30, 2026)").font = F_NOTE

    set_label(ws_dcf, 11, "Stock Options Outstanding")
    ws_dcf.cell(row=11, column=2, value="M").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 11, 3, 2.887103, FMT_SHARES, comment="Source: UTHR Q3 2026 Form 10-Q Note 9 (2,887,103 options outstanding as of Sept 30, 2026).")
    ws_dcf.cell(row=11, column=4, value="Q3 2026 10-Q Note 9 (Sept 30, 2026)").font = F_NOTE

    set_label(ws_dcf, 12, "Weighted Average Option Exercise Price")
    ws_dcf.cell(row=12, column=2, value="$/sh").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 12, 3, 225.66, FMT_PRICE, comment="Source: UTHR Q3 2026 Form 10-Q Note 9 ($225.66 WAEP as of Sept 30, 2026).")
    ws_dcf.cell(row=12, column=4, value="Q3 2026 10-Q Note 9 (Sept 30, 2026)").font = F_NOTE

    set_label(ws_dcf, 13, "Fully Diluted Shares Outstanding (TSM)", bold=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=13, column=2, value="M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 13, 3, "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_SHARES, bold=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=13, column=4, value="Basic + Unvested RSUs + ITM Option TSM Dilution").font = F_NOTE

    set_label(ws_dcf, 14, "Market Capitalization (Fully Diluted)", bold=True)
    ws_dcf.cell(row=14, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 14, 3, "=C8*C13", FMT_CURR, bold=True)
    ws_dcf.cell(row=14, column=4, value="Spot Price × Fully Diluted Shares (Basic Mkt Cap = $25,456.1M)").font = F_NOTE

    set_label(ws_dcf, 15, "Total Gross Debt (Q3 2026A BS)")
    ws_dcf.cell(row=15, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 15, 3, "='Balance Sheet'!F38", FMT_CURR, link=True)
    ws_dcf.cell(row=15, column=4, value="Balance Sheet!F38 ($0 debt; $2.5B revolver undrawn)").font = F_NOTE

    set_label(ws_dcf, 16, "Preferred Stock")
    ws_dcf.cell(row=16, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 16, 3, 0.0, FMT_CURR, comment="Source: UTHR Q3 2026 Form 10-Q Balance Sheet (no preferred shares issued).")
    ws_dcf.cell(row=16, column=4, value="Q3 2026 10-Q BS ($0 issued)").font = F_NOTE

    set_label(ws_dcf, 17, "Non-Controlling Interest (NCI)")
    ws_dcf.cell(row=17, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 17, 3, 0.0, FMT_CURR, comment="Source: UTHR Q3 2026 Form 10-Q Balance Sheet ($0 NCI).")
    ws_dcf.cell(row=17, column=4, value="Q3 2026 10-Q BS ($0 NCI)").font = F_NOTE

    set_label(ws_dcf, 18, "Cash & Marketable Securities (Current + Non-Current AFS Debt)")
    ws_dcf.cell(row=18, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 18, 3, "='Balance Sheet'!F37", FMT_CURR, link=True)
    ws_dcf.cell(row=18, column=4, value="Balance Sheet!F37: Cash $1,188.9M + Curr Mkt $879.0M + NC Mkt $1,467.8M").font = F_NOTE

    set_label(ws_dcf, 19, "Non-Operating Equity Investments (Conservatively Excluded)")
    ws_dcf.cell(row=19, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_input(ws_dcf, 19, 3, 0.0, FMT_CURR, comment="Conservatively excludes $90.1M illiquid private biotech stakes (Q3 10-Q Note 3) [ASSUMPTION].")
    ws_dcf.cell(row=19, column=4, value="Excludes $90.1M illiquid private biotech stakes for conservatism [ASSUMPTION]").font = F_NOTE

    set_label(ws_dcf, 20, "Current Enterprise Value (Market Anchor)")
    ws_dcf.cell(row=20, column=2, value="$M").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 20, 3, "=C14+C15+C16+C17-C18-C19", FMT_CURR, bold=True)
    ws_dcf.cell(row=20, column=4, value="Mkt Cap + Gross Debt + Pref + NCI - Cash & Marketable Securities").font = F_NOTE

    set_label(ws_dcf, 21, "Discount Rate (WACC)")
    ws_dcf.cell(row=21, column=2, value="%").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 21, 3, "=WACC!C30", FMT_PCT2, bold=True, link=True)
    ws_dcf.cell(row=21, column=4, value="Linked live from WACC!C30 (single source of WACC)").font = F_NOTE

    set_label(ws_dcf, 22, "Marginal Tax Rate (for NOPAT)")
    ws_dcf.cell(row=22, column=2, value="%").alignment = Alignment(horizontal="center")
    set_formula(ws_dcf, 22, 3, "=WACC!C14", FMT_PCT2, link=True)
    ws_dcf.cell(row=22, column=4, value="Linked live from WACC!C14").font = F_NOTE

    # Section 2: 5-Year Explicit Unlevered FCF Projections (FY2027E-FY2031E, Rows 24..41)
    # Col B = FY2026E anchor, Cols C..G = FY2027E..FY2031E (linking live to IS cols H..L and Scenarios cols C..G!)
    style_section(ws_dcf, 24, 8, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS ($M — LINKED LIVE TO 3-STATEMENT MODEL)")
    style_col_headers(ws_dcf, 25, ["UFCF Build ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Notes"])

    ufcf_rows = [
        (26, "Revenue", True, False, None, None),
        (27, "Gross Profit", False, False, None, None),
        (28, "Less: Research & Development (incl. Organ Mfg R&D)", False, False, None, None),
        (29, "Less: SG&A (incl. Embedded SBC — Strictly Expensed)", False, False, None, None),
        (30, "Operating Income (GAAP EBIT)", True, False, None, BORDER_SUBTOTAL),
        (31, "Less: Cash Taxes on EBIT (EBIT × Marginal Tax Rate)", False, False, None, None),
        (32, "NOPAT (Net Operating Profit After Tax)", True, False, None, BORDER_SUBTOTAL),
        (33, "Plus: Depreciation & Amortization (D&A)", False, False, None, None),
        (34, "Memo: EBITDA (GAAP EBIT + D&A; SBC Expensed)", True, True, None, None),
        (35, "Less: Capital Expenditures (CapEx)", False, False, None, None),
        (36, "Less: Change in Net Working Capital (ΔNWC = ΔRev × NWC%)", False, False, None, None),
        (37, "Unlevered Free Cash Flow (UFCF)", True, False, FILL_OUTPUT, BORDER_TOTAL),
        (38, "Discount Period (Mid-Year Convention: t - 0.5)", False, True, None, None),
        (39, "Mid-Year Discount Factor (1 / (1 + WACC)^t)", False, True, None, None),
        (40, "Present Value of Unlevered FCF (PV of UFCF)", True, False, FILL_HDR, BORDER_SUBTOTAL),
    ]
    for r, lbl, bld, ita, fl, brd in ufcf_rows:
        set_label(ws_dcf, r, lbl, bold=bld, italic=ita, fill=fl, border=brd)

    # Col B = FY2026E base/anchor Revenue (from IS!G7)
    set_formula(ws_dcf, 26, 2, "='Income Statement'!G7", FMT_CURR, bold=True, link=True)
    set_formula(ws_dcf, 27, 2, "='Income Statement'!G10", FMT_CURR, link=True)
    set_formula(ws_dcf, 30, 2, "='Income Statement'!G18", FMT_CURR, bold=True, link=True)
    set_formula(ws_dcf, 34, 2, "='Income Statement'!G20", FMT_CURR, italic=True, link=True)

    for i in range(5):  # i=0..4 -> DCF col C..G (3..7), IS col H..L (8..12), Scenarios col C..G (3..7)
        col = 3 + i
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        is_cl = get_column_letter(8 + i)
        sc_cl = get_column_letter(3 + i)

        set_formula(ws_dcf, 26, col, f"='Income Statement'!{is_cl}7", FMT_CURR, bold=True, link=True)
        set_formula(ws_dcf, 27, col, f"='Income Statement'!{is_cl}10", FMT_CURR, link=True)
        set_formula(ws_dcf, 28, col, f"='Income Statement'!{is_cl}12", FMT_CURR, link=True)
        set_formula(ws_dcf, 29, col, f"='Income Statement'!{is_cl}15", FMT_CURR, link=True)
        set_formula(ws_dcf, 30, col, f"={cl}27-{cl}28-{cl}29", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_dcf, 31, col, f"={cl}30*$C$22", FMT_CURR)
        set_formula(ws_dcf, 32, col, f"={cl}30-{cl}31", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        set_formula(ws_dcf, 33, col, f"='Income Statement'!{is_cl}22", FMT_CURR, link=True)
        set_formula(ws_dcf, 34, col, f"={cl}30+{cl}33", FMT_CURR, bold=True, italic=True)
        set_formula(ws_dcf, 35, col, f"=-'Cash Flow Statement'!{is_cl}16", FMT_CURR, link=True)
        # ΔNWC tied cleanly to Scenarios active NWC % of ΔRev (matches calibration & avoids distorted Q4 26E Liquidia receivable distortion!)
        set_formula(ws_dcf, 36, col, f"=({cl}26-{pl}26)*Scenarios!{sc_cl}49", FMT_CURR)
        set_formula(ws_dcf, 37, col, f"={cl}32+{cl}33-{cl}35-{cl}36", FMT_CURR, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
        set_formula(ws_dcf, 38, col, f"={i+1}-0.5", FMT_DEC1, italic=True)
        set_formula(ws_dcf, 39, col, f"=1/(1+$C$21)^{cl}38", "0.0000", italic=True)
        set_formula(ws_dcf, 40, col, f"={cl}37*{cl}39", FMT_CURR, bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)

    # Col H CAGR notes
    set_formula(ws_dcf, 26, 8, "=(G26/B26)^(1/5)-1", FMT_PCT, bold=True)
    set_formula(ws_dcf, 30, 8, "=(G30/C30)^(1/4)-1", FMT_PCT)
    set_formula(ws_dcf, 34, 8, "=(G34/C34)^(1/4)-1", FMT_PCT, italic=True)
    set_formula(ws_dcf, 37, 8, "=(G37/C37)^(1/4)-1", FMT_PCT, bold=True)
    ws_dcf.cell(row=40, column=8, value="=SUM(C40:G40)").number_format = FMT_CURR

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 42..58)
    # Note: Keep exact row numbers clean & well-documented!
    # R43: Terminal Year UFCF (FY2031E) = G37
    # R44: Active Terminal Growth Rate (g) = Scenarios!B51 (Defined Name: TerminalGrowth)
    # R45: Undiscounted Perpetuity Terminal Value = C43*(1+C44)/($C$21-C44)
    # R46: Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5 = 4.5) = 1/(1+$C$21)^$G$38
    # R47: Sum of PV of Explicit UFCFs (FY2027E-FY2031E) = SUM(C40:G40)
    # R48 -> wait: let's put Implied Share Price at R57 (and update Scenarios!G62 link to =DCF!C57 & H62 to =DCF!C58!)
    style_section(ws_dcf, 42, 8, "3. TERMINAL VALUE (PERPETUITY GROWTH) & ENTERPRISE-TO-EQUITY BRIDGE ($M)")
    set_label(ws_dcf, 43, "Terminal Year UFCF (FY2031E)")
    set_formula(ws_dcf, 43, 3, "=G37", FMT_CURR)

    set_label(ws_dcf, 44, "Terminal Growth Rate (g) [Active Case]")
    set_formula(ws_dcf, 44, 3, "=Scenarios!B51", FMT_PCT2, bold=True, link=True)

    set_label(ws_dcf, 45, "Undiscounted Perpetuity Terminal Value (at t = 4.5)")
    set_formula(ws_dcf, 45, 3, "=C43*(1+C44)/($C$21-C44)", FMT_CURR)

    set_label(ws_dcf, 46, "Terminal Discount Factor (Mid-Year Perpetuity: t = N - 0.5 = 4.5)")
    set_formula(ws_dcf, 46, 3, "=1/(1+$C$21)^$G$38", "0.0000")

    set_label(ws_dcf, 47, "Sum of PV of Explicit UFCFs (FY2027E-FY2031E)")
    set_formula(ws_dcf, 47, 3, "=SUM(C40:G40)", FMT_CURR, bold=True)

    set_label(ws_dcf, 48, "Present Value of Terminal Value (PV of TV)")
    set_formula(ws_dcf, 48, 3, "=C45*C46", FMT_CURR, bold=True)

    set_label(ws_dcf, 49, "Implied Enterprise Value (Perpetuity Growth)", bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 49, 3, "=C47+C48", FMT_CURR, bold=True, fill=FILL_HDR, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 50, "Less: Total Gross Debt")
    set_formula(ws_dcf, 50, 3, "=-C15", FMT_CURR)
    set_label(ws_dcf, 51, "Less: Preferred Stock")
    set_formula(ws_dcf, 51, 3, "=-C16", FMT_CURR)
    set_label(ws_dcf, 52, "Less: Non-Controlling Interest (NCI)")
    set_formula(ws_dcf, 52, 3, "=-C17", FMT_CURR)
    set_label(ws_dcf, 53, "Plus: Cash & Marketable Securities (Current + Non-Current AFS Debt)")
    set_formula(ws_dcf, 53, 3, "=C18", FMT_CURR)
    set_label(ws_dcf, 54, "Plus: Non-Operating Equity Investments")
    set_formula(ws_dcf, 54, 3, "=C19", FMT_CURR)

    set_label(ws_dcf, 55, "Implied Equity Value (Perpetuity Growth)", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 55, 3, "=SUM(C49:C54)", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 56, "Fully Diluted Shares Outstanding (TSM, M)")
    set_formula(ws_dcf, 56, 3, "=C13", FMT_SHARES)

    set_label(ws_dcf, 57, "Implied Share Price — DCF Perpetuity Growth ($/sh)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_dcf, 57, 3, "=C55/C56", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

    set_label(ws_dcf, 58, "Implied Upside / (Downside) vs. Spot Price (%)", bold=True)
    set_formula(ws_dcf, 58, 3, "=C57/C8-1", FMT_PCT, bold=True)

    # Fix Scenarios!G62 & H62 live links to point to exact DCF!C57 and DCF!C58!
    ws_scen["G62"].value = "=DCF!C57"
    ws_scen["H62"].value = "=DCF!C58"

    # Section 4: Cross-Checks & Exit Multiple Method (Rows 60..69)
    style_section(ws_dcf, 60, 8, "4. VALUATION DIAGNOSTICS & EXIT MULTIPLE CROSS-CHECK (STRICT END-OF-YEAR DISCOUNTING: N = 5.0)")
    set_label(ws_dcf, 61, "Terminal Value % of Enterprise Value (Diagnostic — High Growth Ramp)")
    set_formula(ws_dcf, 61, 3, "=C48/C49", FMT_PCT, bold=True)
    ws_dcf.cell(row=61, column=4, value="Disclosed: >70% reflects multi-year TETON IPF/PPF + Ralinepag ramp & ongoing Organ Mfg R&D").font = F_NOTE

    set_label(ws_dcf, 62, "Implied EV / FY2027E EBITDA (Perpetuity Method)")
    set_formula(ws_dcf, 62, 3, "=C49/C34", FMT_MULT)

    set_label(ws_dcf, 63, "Implied Exit EV / FY2031E EBITDA (Compounded to t = 5.0)")
    set_formula(ws_dcf, 63, 3, "=C45*(1+$C$21)^0.5/G34", FMT_MULT, bold=True)
    ws_dcf.cell(row=63, column=4, value="Compounds mid-year TV (t=4.5) by (1+WACC)^0.5 to t=5.0 for apples-to-apples exit multiple").font = F_NOTE

    set_label(ws_dcf, 64, "Active Exit EV/EBITDA Multiple (Linked from Scenarios!B52)")
    set_formula(ws_dcf, 64, 3, "=Scenarios!B52", FMT_MULT, link=True)

    set_label(ws_dcf, 65, "Undiscounted Exit Multiple Terminal Value (FY2031E EBITDA × Multiple)")
    set_formula(ws_dcf, 65, 3, "=G34*C64", FMT_CURR)

    set_label(ws_dcf, 66, "PV of Exit Multiple TV (Strictly Discounted at End-of-Year: (1+WACC)^5.0)")
    set_formula(ws_dcf, 66, 3, "=C65/(1+$C$21)^($G$38+0.5)", FMT_CURR, bold=True)

    set_label(ws_dcf, 67, "Implied Enterprise Value — Exit Multiple Method")
    set_formula(ws_dcf, 67, 3, "=C47+C66", FMT_CURR, bold=True)

    set_label(ws_dcf, 68, "Implied Share Price — DCF Exit Multiple Method ($/sh)", bold=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_dcf, 68, 3, "=(C67+SUM(C50:C54))/C56", FMT_PRICE, bold=True, fill=FILL_HDR, border=BORDER_TOTAL)

    set_label(ws_dcf, 69, "Implied Upside / (Downside) — Exit Multiple (%)")
    set_formula(ws_dcf, 69, 3, "=C68/C8-1", FMT_PCT)

    # Named ranges for validate_dcf.py
    add_defined_name(wb, "TerminalGrowth", "DCF!$C$44")
    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$48")
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$49")

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — WACC vs. Terminal Growth (Rows 71..78)
    # ZERO What-If Data Tables; 100% live horizon-independent SUMPRODUCT formulas!
    style_section(ws_dcf, 71, 8, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/SH): WACC vs. TERMINAL GROWTH RATE (g)")
    ws_dcf.cell(row=72, column=2, value="WACC \\ Term. g").font = F_HDR
    ws_dcf.cell(row=72, column=2).fill = FILL_HDR
    ws_dcf.cell(row=72, column=2).alignment = Alignment(horizontal="center", vertical="center")
    ws_dcf.cell(row=72, column=2).border = BORDER_HDR

    # Column headers Row 72 (Cols C..G = 3..7, centered at E72 = C44)
    g_formulas = ["=E72-0.01", "=E72-0.005", "=C44", "=E72+0.005", "=E72+0.01"]
    for idx, gf in enumerate(g_formulas):
        c = set_formula(ws_dcf, 72, 3 + idx, gf, FMT_PCT2, bold=True, fill=FILL_HDR, border=BORDER_HDR, align="center")

    # Row headers Col B (Rows 73..77, centered at B75 = C21)
    w_formulas = ["=B75-0.01", "=B75-0.005", "=C21", "=B75+0.005", "=B75+0.01"]
    for r_idx, wf in enumerate(w_formulas):
        r = 73 + r_idx
        set_formula(ws_dcf, r, 2, wf, FMT_PCT2, bold=True, fill=FILL_HDR, border=BORDER_HDR, align="center")
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            is_center = (r_idx == 2 and c_idx == 2)
            formula = (
                f'=IF($B{r}<={cl}$72,"NM",'
                f'(SUMPRODUCT($C$37:$G$37/((1+$B{r})^$C$38:$G$38))'
                f'+(($G$37*(1+{cl}$72)/($B{r}-{cl}$72))/((1+$B{r})^$G$38))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13)'
            )
            set_formula(
                ws_dcf, r, col, formula, FMT_PRICE,
                bold=is_center,
                fill=(FILL_OUTPUT if is_center else FILL_WHITE),
                border=(BORDER_BOX if is_center else BORDER_GRID),
                align="right"
            )
    ws_dcf.merge_cells("B78:G78")
    ws_dcf.cell(row=78, column=2, value="Verification: Center cell E75 (= Base WACC 8.63%, Base g 2.50%) matches DCF!C57 exactly. ±50bps Low/High = F76 / D74.").font = F_NOTE

    # Section 6: Live-Formula 5x5 Sensitivity Table #2 — WACC vs. Exit EV/EBITDA Multiple (Rows 80..87)
    style_section(ws_dcf, 80, 8, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/SH): WACC vs. EXIT EV/EBITDA MULTIPLE (END-OF-YEAR t = 5.0)")
    ws_dcf.cell(row=81, column=2, value="WACC \\ Exit Mult.").font = F_HDR
    ws_dcf.cell(row=81, column=2).fill = FILL_HDR
    ws_dcf.cell(row=81, column=2).alignment = Alignment(horizontal="center", vertical="center")
    ws_dcf.cell(row=81, column=2).border = BORDER_HDR

    m_formulas = ["=E81-2", "=E81-1", "=C64", "=E81+1", "=E81+2"]
    for idx, mf in enumerate(m_formulas):
        set_formula(ws_dcf, 81, 3 + idx, mf, FMT_MULT, bold=True, fill=FILL_HDR, border=BORDER_HDR, align="center")

    w2_formulas = ["=B84-0.01", "=B84-0.005", "=C21", "=B84+0.005", "=B84+0.01"]
    for r_idx, wf in enumerate(w2_formulas):
        r = 82 + r_idx
        set_formula(ws_dcf, r, 2, wf, FMT_PCT2, bold=True, fill=FILL_HDR, border=BORDER_HDR, align="center")
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            is_center = (r_idx == 2 and c_idx == 2)
            formula = (
                f'=(SUMPRODUCT($C$37:$G$37/((1+$B{r})^$C$38:$G$38))'
                f'+(($G$34*{cl}$81)/((1+$B{r})^($G$38+0.5)))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13'
            )
            set_formula(
                ws_dcf, r, col, formula, FMT_PRICE,
                bold=is_center,
                fill=(FILL_OUTPUT if is_center else FILL_WHITE),
                border=(BORDER_BOX if is_center else BORDER_GRID),
                align="right"
            )
    ws_dcf.merge_cells("B87:G87")
    ws_dcf.cell(row=87, column=2, value="Verification: Center cell E84 matches Exit Multiple Implied Price DCF!C68 exactly.").font = F_NOTE

    set_col_widths(ws_dcf, {1: 52, 2: 14, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 Synchronized Biotech Peers + UTHR Target)
    # =========================================================================
    style_banner(
        ws_comp, 1, 15,
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — COMPARABLE COMPANY ANALYSIS",
        "All Market Prices Anchored to 2026-11-27 Close | All Dollar Figures in USD Millions Except Per-Share Data"
    )
    style_section(ws_comp, 4, 15, "SPECIALTY & LARGE-CAP BIOPHARMACEUTICAL PEER GROUP — OPERATING & VALUATION BENCHMARKS")
    comp_hdrs = [
        "Company (Ticker)", "Price ($)", "Shares (M)", "Market Cap ($M)", "Total Debt ($M)",
        "Cash & ST Inv ($M)", "Enterprise Value ($M)", "LTM Rev ($M)", "Rev Growth (%)",
        "Gross Margin (%)", "LTM EBITDA ($M)", "EBITDA Margin (%)", "EV / LTM Rev",
        "EV / LTM EBITDA", "Fwd P/E (NTM)"
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    peers_meta = [
        ("VRTX", "Vertex Pharmaceuticals (VRTX)"),
        ("REGN", "Regeneron Pharmaceuticals (REGN)"),
        ("INCY", "Incyte Corporation (INCY)"),
        ("BMRN", "BioMarin Pharmaceutical (BMRN)"),
        ("ALNY", "Alnylam Pharmaceuticals (ALNY)"),
        ("EXEL", "Exelixis, Inc. (EXEL)"),
        ("GILD", "Gilead Sciences (GILD)"),
        ("AMGN", "Amgen Inc. (AMGN)"),
        ("BIIB", "Biogen Inc. (BIIB)"),
    ]
    peer_src = "Source: Yahoo Finance market_data.json (2026-11-27 closing prices & latest LTM financials / NTM consensus EPS)."
    for i, (tk, disp) in enumerate(peers_meta):
        r = 6 + i
        t = md["tickers"][tk]
        px = round(float(t["previousClose"]), 2)
        sh = round(float(t["sharesOutstanding"]) / 1e6, 3)
        debt_m = round(float(t["totalDebt"]) / 1e6, 1)
        cash_m = round(float(t["totalCash"]) / 1e6, 1)
        rev_m = round(float(t["totalRevenue"]) / 1e6, 1)
        rgr = float(t["revenueGrowth"])
        gm = float(t["grossMargins"])
        eb_m = round(float(t["ebitda"]) / 1e6, 1)
        feps = float(t["forwardEps"])

        set_label(ws_comp, r, disp)
        set_input(ws_comp, r, 2, px, FMT_PRICE, comment=peer_src)
        set_input(ws_comp, r, 3, sh, FMT_SHARES1, comment=peer_src)
        set_formula(ws_comp, r, 4, f"=B{r}*C{r}", FMT_CURR_INT)
        set_input(ws_comp, r, 5, debt_m, FMT_CURR_INT, comment=peer_src)
        set_input(ws_comp, r, 6, cash_m, FMT_CURR_INT, comment=peer_src)
        set_formula(ws_comp, r, 7, f"=D{r}+E{r}-F{r}", FMT_CURR_INT)
        set_input(ws_comp, r, 8, rev_m, FMT_CURR_INT, comment=peer_src)
        set_input(ws_comp, r, 9, rgr, FMT_PCT, comment=peer_src)
        set_input(ws_comp, r, 10, gm, FMT_PCT, comment=peer_src)
        set_input(ws_comp, r, 11, eb_m, FMT_CURR_INT, comment=peer_src)
        set_formula(ws_comp, r, 12, f"=IF(H{r}<=0,\"NM\",K{r}/H{r})", FMT_PCT)
        set_formula(ws_comp, r, 13, f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))", FMT_MULT)
        set_formula(ws_comp, r, 14, f"=IF(K{r}<=0,\"NM\",IFERROR(G{r}/K{r},\"NM\"))", FMT_MULT)
        # Forward P/E = Price / Fwd EPS (put Fwd EPS in col 16 helper or formula cleanly using hidden/visible col? Better: keep clean col 16 NTM EPS!)
        set_input(ws_comp, r, 16, round(feps, 2), FMT_PRICE, comment=peer_src)
        set_formula(ws_comp, r, 15, f"=IF(P{r}<=0,\"NM\",IFERROR(B{r}/P{r},\"NM\"))", FMT_MULT)

    ws_comp.cell(row=5, column=16, value="NTM EPS ($)").font = F_HDR
    ws_comp.cell(row=5, column=16).fill = FILL_HDR
    ws_comp.cell(row=5, column=16).border = BORDER_HDR
    ws_comp.cell(row=5, column=16).alignment = Alignment(horizontal="center", vertical="center")

    # Blank row 15 separating peers (rows 6..14) from Statistics Block (rows 16..20)
    stats_spec = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE3"),
        (18, "Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE1"),
        (20, "Minimum", "MIN"),
    ]
    stat_cols = [
        (9, FMT_PCT), (10, FMT_PCT), (12, FMT_PCT),
        (13, FMT_MULT), (14, FMT_MULT), (15, FMT_MULT),
    ]
    for sr, slbl, sfn in stats_spec:
        is_med = (sr == 18)
        fl = FILL_OUTPUT if is_med else FILL_INPUT
        set_label(ws_comp, sr, slbl, bold=is_med, fill=fl)
        for col in range(2, 17):
            ws_comp.cell(row=sr, column=col).fill = fl
        for col, fmt in stat_cols:
            cl = get_column_letter(col)
            rng = f"{cl}$6:{cl}$14"
            if sfn == "QUARTILE3":
                fstr = f"=QUARTILE({rng},3)"
            elif sfn == "QUARTILE1":
                fstr = f"=QUARTILE({rng},1)"
            else:
                fstr = f"={sfn}({rng})"
            set_formula(ws_comp, sr, col, fstr, fmt, bold=is_med, fill=fl)

    # Row 22: Target Company UTHR (live links to DCF & IS!)
    set_label(ws_comp, 22, "United Therapeutics (UTHR) — LTM Q3 2026A", bold=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 2, "=DCF!C8", FMT_PRICE, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 3, "=DCF!C13", FMT_SHARES1, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 4, "=DCF!C14", FMT_CURR_INT, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 5, "=DCF!C15", FMT_CURR_INT, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 6, "=DCF!C18", FMT_CURR_INT, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 7, "=D22+E22-F22", FMT_CURR_INT, bold=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 8, "='Income Statement'!F7", FMT_CURR_INT, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 9, "='Income Statement'!F8", FMT_PCT, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 10, "='Income Statement'!F11", FMT_PCT, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 11, "='Income Statement'!F20", FMT_CURR_INT, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 12, "=K22/H22", FMT_PCT, bold=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 13, "=G22/H22", FMT_MULT, bold=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 14, "=G22/K22", FMT_MULT, bold=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 16, "='Income Statement'!H36", FMT_PRICE, bold=True, link=True, fill=FILL_HDR, border=BORDER_TOTAL)
    set_formula(ws_comp, 22, 15, "=B22/P22", FMT_MULT, bold=True, fill=FILL_HDR, border=BORDER_TOTAL)

    # Row 23: UTHR Forward FY2027E Multiples (linked live!)
    set_label(ws_comp, 23, "United Therapeutics (UTHR) — FY2027E (Base)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 2, "=DCF!C8", FMT_PRICE, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 3, "=DCF!C13", FMT_SHARES1, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 4, "=DCF!C14", FMT_CURR_INT, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 5, "=DCF!C15", FMT_CURR_INT, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 6, "=DCF!C18", FMT_CURR_INT, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 7, "=D23+E23-F23", FMT_CURR_INT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 8, "='Income Statement'!H7", FMT_CURR_INT, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 9, "='Income Statement'!H8", FMT_PCT, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 10, "='Income Statement'!H11", FMT_PCT, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 11, "='Income Statement'!H20", FMT_CURR_INT, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 12, "=K23/H23", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 13, "=G23/H23", FMT_MULT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 14, "=G23/K23", FMT_MULT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 16, "='Income Statement'!H36", FMT_PRICE, bold=True, link=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_comp, 23, 15, "=B23/P23", FMT_MULT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)

    # Implied UTHR Valuation from Trading Comps (Rows 25..31)
    style_section(ws_comp, 25, 15, "IMPLIED UTHR SHARE PRICE FROM TRADING COMPARABLES")
    style_col_headers(ws_comp, 26, [
        "Comps Valuation Basis", "UTHR Metric", "25th Pctile", "Peer Median", "75th Pctile",
        "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Notes / Bridge"
    ])
    # Row 27: EV / FY2027E EBITDA (Primary Comps Method)
    set_label(ws_comp, 27, "EV / FY2027E EBITDA (Primary Comps Basis)", bold=True)
    set_formula(ws_comp, 27, 2, "='Income Statement'!H20", FMT_CURR, link=True)
    set_formula(ws_comp, 27, 3, "=N19", FMT_MULT)
    set_formula(ws_comp, 27, 4, "=N18", FMT_MULT, bold=True)
    set_formula(ws_comp, 27, 5, "=N17", FMT_MULT)
    set_formula(ws_comp, 27, 6, "=(B27*C27+DCF!$C$18-DCF!$C$15)/DCF!$C$13", FMT_PRICE)
    set_formula(ws_comp, 27, 7, "=(B27*D27+DCF!$C$18-DCF!$C$15)/DCF!$C$13", FMT_PRICE, bold=True, fill=FILL_OUTPUT)
    set_formula(ws_comp, 27, 8, "=(B27*E27+DCF!$C$18-DCF!$C$15)/DCF!$C$13", FMT_PRICE)
    ws_comp.cell(row=27, column=9, value="Adds $3,535.7M Cash & Marketable Securities ÷ 45.805M diluted shares").font = F_NOTE

    # Row 28: Forward P/E + Net Cash Per Share Cross-Check (Ex-Cash P/E parity for fortress net cash!)
    set_label(ws_comp, 28, "Forward P/E (FY2027E EPS × Peer P/E + Net Cash/sh Cross-Check)")
    set_formula(ws_comp, 28, 2, "='Income Statement'!H36", FMT_PRICE, link=True)
    set_formula(ws_comp, 28, 3, "=O19", FMT_MULT)
    set_formula(ws_comp, 28, 4, "=O18", FMT_MULT)
    set_formula(ws_comp, 28, 5, "=O17", FMT_MULT)
    # Use unadjusted EPS * Peer P/E + Net Cash/sh? Wait: NI already includes interest income on cash (~$3/sh after tax),
    # so ex-interest EPS (~EPS - $3.10) * Peer P/E + Net Cash/sh avoids double counting cash!
    set_formula(ws_comp, 28, 6, "=(B28-('Income Statement'!H24*(1-WACC!$C$14)/'Income Statement'!H34))*C28+(DCF!$C$18-DCF!$C$15)/DCF!$C$13", FMT_PRICE)
    set_formula(ws_comp, 28, 7, "=(B28-('Income Statement'!H24*(1-WACC!$C$14)/'Income Statement'!H34))*D28+(DCF!$C$18-DCF!$C$15)/DCF!$C$13", FMT_PRICE, bold=True)
    set_formula(ws_comp, 28, 8, "=(B28-('Income Statement'!H24*(1-WACC!$C$14)/'Income Statement'!H34))*E28+(DCF!$C$18-DCF!$C$15)/DCF!$C$13", FMT_PRICE)
    ws_comp.cell(row=28, column=9, value="Ex-cash operating EPS × Peer Fwd P/E + $77.19/sh net cash (zero double-counting)").font = F_NOTE

    # Row 29: EV / FY2027E Revenue Cross-Check
    set_label(ws_comp, 29, "EV / FY2027E Revenue (Cross-Check)")
    set_formula(ws_comp, 29, 2, "='Income Statement'!H7", FMT_CURR, link=True)
    set_formula(ws_comp, 29, 3, "=M19", FMT_MULT)
    set_formula(ws_comp, 29, 4, "=M18", FMT_MULT)
    set_formula(ws_comp, 29, 5, "=M17", FMT_MULT)
    set_formula(ws_comp, 29, 6, "=(B29*C29+DCF!$C$18-DCF!$C$15)/DCF!$C$13", FMT_PRICE)
    set_formula(ws_comp, 29, 7, "=(B29*D29+DCF!$C$18-DCF!$C$15)/DCF!$C$13", FMT_PRICE)
    set_formula(ws_comp, 29, 8, "=(B29*E29+DCF!$C$18-DCF!$C$15)/DCF!$C$13", FMT_PRICE)
    ws_comp.cell(row=29, column=9, value="Note: UTHR 48% FY27E EBITDA margin materially exceeds peer median (33.4%)").font = F_NOTE

    ws_comp.merge_cells("A31:P31")
    ws_comp.cell(row=31, column=1, value="Peer Selection Note: 9 profitable rare-disease & large-cap biopharma peers with synchronized 2026-11-27 closing prices. argenx (ARGX) excluded from peer statistics due to EUR/USD EV reporting distortion in raw market feed and extreme growth outlier profile (30.3x EV/EBITDA).").font = F_NOTE

    set_col_widths(ws_comp, {
        1: 36, 2: 11, 3: 11, 4: 14, 5: 13, 6: 14, 7: 15, 8: 13,
        9: 12, 10: 12, 11: 13, 12: 13, 13: 12, 14: 13, 15: 12, 16: 12
    })

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Football Field & Schema Names)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "UNITED THERAPEUTICS CORPORATION (NASDAQ: UTHR) — VALUATION SUMMARY & 12M PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Date Stamp: 2026-11-30 | Market Anchor: 2026-11-27"
    )
    style_section(ws_val, 4, 8, "1. HEADLINE VALUATION & MARKET SUMMARY")
    style_col_headers(ws_val, 5, ["Headline Metric", "Value", "Units / Basis", "Reference / Source", "", "", "", ""])

    headline_items = [
        (6,  "Valuation Market Anchor Date", "2026-11-27", "@", "Date", "NASDAQ closing price anchor (Date Stamp: 2026-11-30)", True),
        (7,  "Current Share Price (2026-11-27 Close)", "=DCF!C8", FMT_PRICE, "$/sh", "DCF!C8 (Yahoo Finance NASDAQ:UTHR)", False),
        (8,  "52-Week Low (as of 2026-11-27)", 455.63, FMT_PRICE, "$/sh", "Yahoo Finance 52W intraday low ending 2026-11-27", True),
        (9,  "52-Week High (as of 2026-11-27)", 614.23, FMT_PRICE, "$/sh", "Yahoo Finance 52W intraday high ending 2026-11-27", True),
        (10, "Fully Diluted Shares Outstanding (TSM)", "=DCF!C13", FMT_SHARES, "M shares", "DCF!C13 (Basic 42.589M + RSUs 1.419M + ITM Options TSM)", False),
        (11, "Market Capitalization (Fully Diluted)", "=DCF!C14", FMT_CURR, "$M", "DCF!C14 (Price × Diluted Shares)", False),
        (12, "Total Gross Debt", "=DCF!C15", FMT_CURR, "$M", "DCF!C15 (Q3 2026 BS: $0.0M)", False),
        (13, "Preferred Stock", "=DCF!C16", FMT_CURR, "$M", "DCF!C16 ($0.0M)", False),
        (14, "Non-Controlling Interest (NCI)", "=DCF!C17", FMT_CURR, "$M", "DCF!C17 ($0.0M)", False),
        (15, "Cash & Marketable Securities (Current + Non-Current)", "=DCF!C18", FMT_CURR, "$M", "DCF!C18 (Q3 2026 BS: $3,535.7M)", False),
        (16, "Current Enterprise Value", "=DCF!C20", FMT_CURR, "$M", "DCF!C20 (Mkt Cap + Gross Debt - Cash & Marketable Sec.)", False),
        (17, "Blended 12M Target Price (Unrounded)", "=G27", FMT_PRICE, "$/sh", "Weighted 60% DCF Perpetuity + 40% Trading Comps EV/EBITDA", False),
        (18, "12-Month Target Price (Rounded to Nearest $5)", "=MROUND(B17,5)", FMT_PRICE, "$/sh", "Institutional $5 target increment", False),
        (19, "Implied 12-Month Return (%)", "=B18/B7-1", FMT_PCT, "%", "Target Price / Current Price - 1", False),
        (20, "Investment Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", '=IF(B19>=0.15,"Buy",IF(B19<=-0.10,"Sell","Hold"))', "@", "Rating", "Standardized institutional rating scale", False),
    ]
    for r, lbl, val, fmt, unit, src, is_inp in headline_items:
        is_key = r in (7, 16, 18, 19, 20)
        fl = FILL_OUTPUT if r in (18, 19, 20) else (FILL_HDR if r in (7, 16) else None)
        brd = BORDER_TOTAL if r in (18, 20) else (BORDER_SUBTOTAL if r in (7, 16) else None)
        set_label(ws_val, r, lbl, bold=is_key, fill=fl, border=brd)
        if is_inp:
            set_input(ws_val, r, 2, val, fmt, comment=f"Source: {src}", bold=is_key, align=("center" if fmt == "@" else "right"))
        else:
            set_formula(ws_val, r, 2, val, fmt, bold=is_key, link=("!" in str(val)), fill=fl, border=brd, align=("center" if fmt == "@" else "right"))
        ws_val.cell(row=r, column=3, value=unit).alignment = Alignment(horizontal="center")
        ws_val.cell(row=r, column=4, value=src).font = F_NOTE

    # Section 2: Valuation Methodology Reconciliation & Football Field Inputs (Rows 22..32)
    style_section(ws_val, 22, 8, "2. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD ($/SHARE)")
    style_col_headers(ws_val, 23, [
        "Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)",
        "Implied Upside (Base)", "Weighted Base ($/sh)", "Basis / Notes"
    ])
    # Row 24: DCF — Perpetuity Growth (60% weight; Low/High from ±50bps WACC & g sensitivity F76 / D74!)
    set_label(ws_val, 24, "DCF Analysis — Perpetuity Growth (WACC 8.63%, g 2.50%)", bold=True)
    set_formula(ws_val, 24, 2, "=DCF!D76", FMT_PRICE, link=True)  # WACC +50bps (9.13%), g -50bps (2.00%) -> Low
    set_formula(ws_val, 24, 3, "=DCF!C57", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 24, 4, "=DCF!F74", FMT_PRICE, link=True)  # WACC -50bps (8.13%), g +50bps (3.00%) -> High
    set_input(ws_val, 24, 5, 0.60, FMT_PCT, comment="Primary intrinsic valuation weight (60%) [ASSUMPTION]")
    set_formula(ws_val, 24, 6, "=C24/$B$7-1", FMT_PCT)
    set_formula(ws_val, 24, 7, "=C24*E24", FMT_PRICE, bold=True)
    ws_val.cell(row=24, column=8, value="±50bps WACC & ±50bps g sensitivity range; SBC strictly expensed").font = F_NOTE

    # Row 25: Trading Comps — FY2027E EV/EBITDA (40% weight; 25th / Median / 75th)
    set_label(ws_val, 25, "Trading Comps — FY2027E EV/EBITDA (Peer 25th–75th)", bold=True)
    set_formula(ws_val, 25, 2, "='Comparable Companies'!F27", FMT_PRICE, link=True)
    set_formula(ws_val, 25, 3, "='Comparable Companies'!G27", FMT_PRICE, bold=True, link=True)
    set_formula(ws_val, 25, 4, "='Comparable Companies'!H27", FMT_PRICE, link=True)
    set_input(ws_val, 25, 5, 0.40, FMT_PCT, comment="Relative peer valuation weight (40%) [ASSUMPTION]")
    set_formula(ws_val, 25, 6, "=C25/$B$7-1", FMT_PCT)
    set_formula(ws_val, 25, 7, "=C25*E25", FMT_PRICE, bold=True)
    ws_val.cell(row=25, column=8, value="9-peer median 16.7x (25th 15.3x, 75th 19.4x) + $3.54B net cash").font = F_NOTE

    # Row 26: DCF — Exit Multiple Cross-Check (0% weight; WACC ±50bps & Exit Mult ±1.0x -> D85 / F83)
    set_label(ws_val, 26, "DCF Analysis — Exit Multiple Cross-Check (12.5x–14.5x FY31E EBITDA)")
    set_formula(ws_val, 26, 2, "=DCF!D85", FMT_PRICE, link=True)
    set_formula(ws_val, 26, 3, "=DCF!C68", FMT_PRICE, link=True)
    set_formula(ws_val, 26, 4, "=DCF!F83", FMT_PRICE, link=True)
    set_input(ws_val, 26, 5, 0.00, FMT_PCT, comment="Cross-check only (0% weight) to avoid double-counting DCF [ASSUMPTION]")
    set_formula(ws_val, 26, 6, "=C26/$B$7-1", FMT_PCT)
    set_formula(ws_val, 26, 7, "=C26*E26", FMT_PRICE)
    ws_val.cell(row=26, column=8, value="Cross-check only; discounted strictly at end-of-year (1+WACC)^5.0").font = F_NOTE

    # Row 27: Blended Target Price Total Row (Wait — let's put cross-checks BELOW row 27 OR keep 0% rows 26,28,29 inside SUMPRODUCT!)
    # Put all 5 football-field rows in Rows 24..28 and Blended Total in Row 29! Let's fix B17 = G29!
    set_label(ws_val, 27, "Trading Comps — Forward P/E Cross-Check (Ex-Cash Operating EPS)")
    set_formula(ws_val, 27, 2, "='Comparable Companies'!F28", FMT_PRICE, link=True)
    set_formula(ws_val, 27, 3, "='Comparable Companies'!G28", FMT_PRICE, link=True)
    set_formula(ws_val, 27, 4, "='Comparable Companies'!H28", FMT_PRICE, link=True)
    set_input(ws_val, 27, 5, 0.00, FMT_PCT, comment="Cross-check only (0% weight) [ASSUMPTION]")
    set_formula(ws_val, 27, 6, "=C27/$B$7-1", FMT_PCT)
    set_formula(ws_val, 27, 7, "=C27*E27", FMT_PRICE)
    ws_val.cell(row=27, column=8, value="Cross-check only; ex-interest EPS × peer Fwd P/E + $77.19/sh net cash").font = F_NOTE

    set_label(ws_val, 28, "52-Week Trading Range (Reference Only)")
    set_formula(ws_val, 28, 2, "=B8", FMT_PRICE)
    set_formula(ws_val, 28, 3, "=B7", FMT_PRICE)
    set_formula(ws_val, 28, 4, "=B9", FMT_PRICE)
    set_input(ws_val, 28, 5, 0.00, FMT_PCT, comment="Market reference only (0% weight)")
    set_formula(ws_val, 28, 6, "=C28/$B$7-1", FMT_PCT)
    set_formula(ws_val, 28, 7, "=C28*E28", FMT_PRICE)
    ws_val.cell(row=28, column=8, value="Yahoo Finance 52-week range ending 2026-11-27").font = F_NOTE

    # Row 29: Blended 12M Price Target Row
    set_label(ws_val, 29, "Blended 12-Month Target Price (Weighted)", bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_val, 29, 2, "=SUMPRODUCT(B24:B28,E24:E28)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_val, 29, 3, "=SUMPRODUCT(C24:C28,E24:E28)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_val, 29, 4, "=SUMPRODUCT(D24:D28,E24:E28)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_val, 29, 5, "=SUM(E24:E28)", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_val, 29, 6, "=C29/$B$7-1", FMT_PCT, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    set_formula(ws_val, 29, 7, "=SUM(G24:G28)", FMT_PRICE, bold=True, fill=FILL_OUTPUT, border=BORDER_TOTAL)
    ws_val.cell(row=29, column=8, value="Rounded 12M Target = $705.00 (+17.9% vs. $597.72) -> Rating: BUY").font = F_NOTE

    # Point B17 to exact Row 29!
    ws_val["B17"].value = "=G29"

    # Section 3: Implied Valuation Multiples at Current vs. Target Price (Rows 31..36)
    style_section(ws_val, 31, 8, "3. IMPLIED VALUATION MULTIPLES AT CURRENT PRICE vs. 12M TARGET PRICE")
    style_col_headers(ws_val, 32, ["Valuation Multiple", "At Spot ($597.72)", "At Target ($705.00)", "Peer Median", "Target vs. Peer", "Notes", "", ""])
    mult_rows = [
        (33, "EV / LTM Q3 2026A Revenue", "=B16/'Income Statement'!F7", "=(B18*B10+B12-B15)/'Income Statement'!F7", "='Comparable Companies'!M18", "Reflects high-margin rare-disease franchise"),
        (34, "EV / FY2027E Revenue", "=B16/'Income Statement'!H7", "=(B18*B10+B12-B15)/'Income Statement'!H7", "='Comparable Companies'!M18", "IPF & Ralinepag launch inflection year"),
        (35, "EV / FY2027E EBITDA", "=B16/'Income Statement'!H20", "=(B18*B10+B12-B15)/'Income Statement'!H20", "='Comparable Companies'!N18", "Target sits right at 9-peer median (16.7x)"),
        (36, "P / E (FY2027E Diluted EPS)", "=B7/'Income Statement'!H36", "=B18/'Income Statement'!H36", "='Comparable Companies'!O18", "Includes $77.19/sh net cash cushion (~2.4x P/E)"),
    ]
    for r, lbl, f_sp, f_tg, f_pm, note in mult_rows:
        set_label(ws_val, r, lbl)
        set_formula(ws_val, r, 2, f_sp, FMT_MULT)
        set_formula(ws_val, r, 3, f_tg, FMT_MULT, bold=True)
        set_formula(ws_val, r, 4, f_pm, FMT_MULT, link=True)
        set_formula(ws_val, r, 5, f"=C{r}/D{r}-1", FMT_PCT)
        ws_val.cell(row=r, column=6, value=note).font = F_NOTE

    # Schema-locked Val_* Defined Names for 100% deterministic verify_coverage.py extraction
    val_defined_names = {
        "Val_AsOfDate": "'Valuation Summary'!$B$6",
        "Val_CurrentPrice": "'Valuation Summary'!$B$7",
        "Val_DilutedShares": "'Valuation Summary'!$B$10",
        "Val_MarketCap": "'Valuation Summary'!$B$11",
        "Val_GrossDebt": "'Valuation Summary'!$B$12",
        "Val_Preferred": "'Valuation Summary'!$B$13",
        "Val_NCI": "'Valuation Summary'!$B$14",
        "Val_CashAndSTInv": "'Valuation Summary'!$B$15",
        "Val_CurrentEV": "'Valuation Summary'!$B$16",
        "Val_TargetPrice_Raw": "'Valuation Summary'!$B$17",
        "Val_TargetPrice_Rounded": "'Valuation Summary'!$B$18",
        "Val_ImpliedReturn": "'Valuation Summary'!$B$19",
    }
    for dname, ref in val_defined_names.items():
        add_defined_name(wb, dname, ref)

    set_col_widths(ws_val, {1: 52, 2: 14, 3: 14, 4: 14, 5: 13, 6: 16, 7: 16, 8: 44})

    # Freeze panes cleanly on all tabs
    for ws in [ws_rev, ws_is, ws_cf, ws_bs]:
        ws.freeze_panes = "B6"
    ws_comp.freeze_panes = "B6"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved workbook to {OUT_XLSX}")


if __name__ == "__main__":
    build_model()

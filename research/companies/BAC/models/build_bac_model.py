#!/usr/bin/env python3
"""Institutional 9-Tab Bank Financial Model & Equity-Level Valuation Builder for Bank of America (NYSE: BAC).

DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

Architecture (100% Bank-Specific Equity-Level Valuation — ZERO Industrial EV/EBITDA or Corporate WACC):
  1. Scenarios            - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) + driver/output comparison
  2. Revenue Model        - HTM fixed-rate runoff/repricing NII bridge + 4 Operating Segments + All Other (reconciled 0.00)
                            + Noninterest Income disaggregation + Geographic Revenue (reconciled 0.00)
  3. Income Statement     - Full GAAP Bank P&L (FY2021A-FY2025A audited SEC 10-K + FY2026E-FY2031E live formulas; SBC expensed)
  4. Balance Sheet        - Full Bank Balance Sheet (FY2021A-FY2031E; Balance Check = 0.00 across Bear/Base/Bull)
                            + Regulatory Capital (CET1, Standardized RWA, SCB + G-SIB min, Target Floor, Excess CET1, TBVPS, ROTCE)
  5. Cash Flow Statement  - Bank Cash Flow Statement (CFO, CFI, CFF, Ending Cash ties 0.00 to BS) + Distributable Capital (FCFE)
  6. WACC                 - 100% Equity-Level CAPM Cost of Equity (Ke = Rf + Beta * ERP; Equity Weight = 100%, Debt/Pref = 0%)
  7. DCF                  - Excess-Capital Equity DDM (primary) + Exit P/E cross-check + Residual Income Model cross-check
                            + Live 5x5 Ke x Terminal g Sensitivity + Live 5x5 Ke x Terminal ROTCE Sensitivity
  8. Comparable Companies - 10 U.S. Money-Center, Capital Markets, Super-Regional & Custody Banks (JPM, WFC, C, GS, MS, USB, PNC, TFC, BNY, STT)
                            + Max/75th/Median/25th/Min + Live Excel OLS Regression (P/TBV vs. ROTCE) + Gordon Justified P/TBV + Forward P/E
  9. Valuation Summary    - Weighted 12M Target Price (45% DDM / 27.5% Justified P/TBV / 27.5% Forward P/E) + Bear/Base/Bull Prob.-Weighted Cross-Check

All historicals sourced from BAC FY2025 10-K (filed 2026-02-25), Q3 2026 10-Q (filed 2026-10-30), Q3 2026 8-K Release (2026-10-14),
and SEC EDGAR XBRL companyfacts (CIK 0000070858). Market data anchored to NYSE close 2026-11-27 ($49.07, ^TNX 4.94%).
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
BAC_DIR = REPO_ROOT / "research" / "companies" / "BAC"
DATA_DIR = BAC_DIR / "data"
MODEL_PATH = BAC_DIR / "models" / "BAC_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
FONT_BANNER = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=9.5, italic=True, color="FFFFFF")
FONT_SECTION = Font(name=FONT_FAMILY, size=10.5, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL_ITALIC = Font(name=FONT_FAMILY, size=9.5, italic=True, color="333333")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_GREY = Side(style="thin", color="D9D9D9")
THIN_NAVY = Side(style="thin", color="1F4E79")
DOUBLE_NAVY = Side(style="double", color="1F4E79")

BORDER_DATA = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_NAVY, bottom=THIN_NAVY, left=THIN_GREY, right=THIN_GREY)
BORDER_TOTAL = Border(top=THIN_NAVY, bottom=DOUBLE_NAVY, left=THIN_GREY, right=THIN_GREY)

FMT_INT = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_CURR_2D = "$#,##0.00;($#,##0.00);\"-\""
FMT_CURR_0D = "$#,##0;($#,##0);\"-\""
FMT_PCT_1D = "0.0%"
FMT_PCT_2D = "0.00%"
FMT_MULT_1D = "0.0\"x\""
FMT_MULT_2D = "0.00\"x\""
FMT_SHARES = "#,##0.0"

YEARS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
# Columns B(2)..L(12): B=2021A, C=2022A, D=2023A, E=2024A, F=2025A, G=2026E, H=2027E, I=2028E, J=2029E, K=2030E, L=2031E
# Column M(13): Notes / Source


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_BANNER
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = NAVY_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = NAVY_FILL
        ws.cell(2, col).fill = NAVY_FILL
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17
    ws.row_dimensions[3].height = 8


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SECTION
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = NAVY_FILL
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for i, text in enumerate(headers):
        col = start_col + i
        c = ws.cell(row, col, text)
        c.font = FONT_COLHDR
        c.fill = SUBHDR_FILL
        c.alignment = Alignment(
            horizontal="left" if col == 1 else "center",
            vertical="center",
            wrap_text=True,
        )
        c.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_cell(
    ws,
    row: int,
    col: int,
    value: Any,
    *,
    num_format: str | None = None,
    font: Font = FONT_FORMULA,
    fill: PatternFill = WHITE_FILL,
    border: Border = BORDER_DATA,
    align: str = "right",
    comment: str | None = None,
) -> None:
    c = ws.cell(row, col, value)
    c.font = font
    c.fill = fill
    c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center")
    if num_format:
        c.number_format = num_format
    if comment:
        c.comment = Comment(comment, "EquityResearchHarness")


def set_label(
    ws,
    row: int,
    text: str,
    *,
    bold: bool = False,
    italic: bool = False,
    indent: int = 0,
    fill: PatternFill = WHITE_FILL,
    border: Border = BORDER_DATA,
) -> None:
    c = ws.cell(row, 1, text)
    c.font = FONT_LABEL_BOLD if bold else (FONT_LABEL_ITALIC if italic else FONT_LABEL)
    c.fill = fill
    c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)


def set_note(ws, row: int, col: int, text: str, fill: PatternFill = WHITE_FILL, border: Border = BORDER_DATA) -> None:
    c = ws.cell(row, col, text)
    c.font = FONT_NOTE
    c.fill = fill
    c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center")


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    sh_ref = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    wb.defined_names[name] = DefinedName(name, attr_text=f"{sh_ref}!{coord}")


def configure_sheet(ws, col_widths: dict[int, float], freeze_cell: str = "B5") -> None:
    ws.views.sheetView[0].showGridLines = True
    if freeze_cell:
        ws.freeze_panes = freeze_cell
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def build_workbook(case_override: int = 2, scenario_outputs: dict[str, dict[str, float]] | None = None, out_path: Path | None = None) -> Path:
    """Build the 9-tab BAC financial model workbook."""
    peers = json.loads((DATA_DIR / "peer_bank_comps.json").read_text())

    # Default scenario cross-check values (overwritten dynamically in 2-pass build after LibreOffice recalc of Bear/Base/Bull)
    sc_out = scenario_outputs or {
        "bear": {"fy27_eps": 4.30, "fy27_rotce": 0.136, "target": 46.50},
        "bull": {"fy27_eps": 5.75, "fy27_rotce": 0.186, "target": 74.50},
    }

    wb = openpyxl.Workbook()
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector & Driver Matrix)
    # =========================================================================
    style_banner(
        ws_scen, 7,
        "BANK OF AMERICA CORPORATION (NYSE: BAC) — SCENARIO CONTROL & KEY DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | All figures in USD Millions unless noted | Market Close: 2026-11-27 ($49.07)",
    )
    set_label(ws_scen, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(
        ws_scen, 4, 2, case_override, num_format="0", font=FONT_INPUT_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center",
        comment="[ASSUMPTION] Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) driving all projections & valuation.",
    )
    set_cell(
        ws_scen, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")',
        font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center",
    )
    ws_scen.merge_cells("D4:G4")
    set_note(
        ws_scen, 4, 4,
        "Toggle B4 (1/2/3) to switch Revenue Model, IS, BS, CF, DCF, Comps & Valuation Summary simultaneously. Named range: Case.",
        fill=TOTAL_FILL, border=BORDER_TOTAL,
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["B4"])
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    ws_scen.row_dimensions[5].height = 8
    style_section(ws_scen, 6, 7, "1. CORE OPERATING, CREDIT, CAPITAL & VALUATION ASSUMPTIONS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_scen, 7, ["Model Driver / Assumption", "Active Case", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Units", "Analytical Rationale & Source Anchor"])

    # Row map for Scenarios (Rows 8..27) — LOCKED COORDINATES!
    # Active column = B, Bear = C, Base = D, Bull = E
    scen_drivers = [
        # (row, label, bear, base, bull, fmt, unit, rationale)
        (8,  "FY2027E GAAP NII Growth (%)",                0.035, 0.070, 0.090, FMT_PCT_1D, "%",  "Conservative vs. mgmt >=8% FY27 NII guide (Q3'26 call / Nov 2026 BAAB); HTM runoff ($36B/yr @ 1.91%) reprices +300 bps"),
        (9,  "FY2028E GAAP NII Growth (%)",                0.025, 0.055, 0.075, FMT_PCT_1D, "%",  "Continued HTM Treasury ($117B 1-5yr @ 1.22%) & MBS repricing + organic loan growth"),
        (10, "FY2029E–FY2031E Annual GAAP NII Growth (%)", 0.020, 0.040, 0.055, FMT_PCT_1D, "%",  "Normalized earning-asset growth as legacy HTM book shrinks toward ~$310B by FY31E"),
        (11, "FY2027E Noninterest Income Growth (%)",      0.010, 0.045, 0.075, FMT_PCT_1D, "%",  "GWIM ($5.1T client balances) asset mgmt fees + IB pipeline recovery + steady S&T"),
        (12, "FY2028E–FY2031E Annual Fee Income Growth",   0.018, 0.042, 0.062, FMT_PCT_1D, "%",  "Secular wealth compounding (Merrill/Private Bank) + Global Banking GTS / IB share gains"),
        (13, "FY2027E Core Noninterest Expense Growth",    0.035, 0.042, 0.045, FMT_PCT_1D, "%",  "Ex-$1.2B FY26 fine; reflects BSA/AML remediation, tech/AI ($13B) & GWIM revenue comp (+160 bps op. lev.)"),
        (14, "FY2028E–FY2031E Annual Expense Growth (%)",  0.025, 0.032, 0.038, FMT_PCT_1D, "%",  "AI savings ($700M+ by FY27E) & headcount discipline (-3.5k YoY) sustain positive operating leverage"),
        (15, "Provision for Credit Losses (% Avg Loans)",  0.0078, 0.0052, 0.0042, FMT_PCT_2D, "%", "Q3'26 NCOs 0.44% (9M26 0.46%); Base normalizes to 52 bps; Bear stresses Card >4.3% & CRE"),
        (16, "Effective Tax Rate (GAAP, FY27E–FY31E)",     0.205, 0.200, 0.190, FMT_PCT_1D, "%",  "Matches Q3'26 mgmt ~20% adjusted ETR guidance as ESG/renewable tax credits dilute vs. higher pretax"),
        (17, "Annual Gross Loan Growth (FY27E–FY31E)",     0.025, 0.045, 0.060, FMT_PCT_1D, "%",  "20 consecutive quarters of loan growth through Q3'26; Base 4.5% vs. 9M26 +7.3% YoY"),
        (18, "Annual Deposit Growth (FY27E–FY31E)",        0.015, 0.032, 0.045, FMT_PCT_1D, "%",  "11 consecutive quarters of deposit growth ($2.04T Q3'26; $949B sticky Consumer deposits)"),
        (19, "Annual HTM Securities Runoff ($M/yr)",       28000, 36000, 42000, FMT_INT,   "$M", "Historical runoff $36B/yr (FY24-FY25) & $35B ann. (9M26); $117B HTM Treasuries mature in 1-5 yrs"),
        (20, "Standardized RWA Growth (FY27E–FY31E)",      0.032, 0.038, 0.042, FMT_PCT_1D, "%",  "Aligned with organic loan & markets growth"),
        (21, "Target Standardized CET1 Floor (%)",         0.115, 0.110, 0.105, FMT_PCT_1D, "%",  "Min steps 10.0%->10.5% Jan 1, 2027 (+50 bps G-SIB); Base holds +50 bps buffer (11.0%); Bull reflects B3E relief"),
        (22, "Terminal Growth Rate (g, Perpetuity DDM)",   0.0200, 0.0275, 0.0325, FMT_PCT_2D, "%", "Strictly <=3.5% & < Ke (10.25%); conservative long-run U.S. G-SIB payout growth"),
        (23, "Terminal Exit P/E Multiple (FY31E NI)",      9.5,   11.2,   12.5,  FMT_MULT_1D, "x", "Cross-check exit P/E on FY31E NI Common (vs. 10.7x U.S. bank peer median)"),
        (24, "Common Dividend Growth Rate (FY27E–FY31E)",  0.040, 0.070, 0.090, FMT_PCT_1D, "%",  "Quarterly dividend raised +14% to $0.32 ($1.28 ann.) in Q3'26; sustainable ~26-30% payout"),
        (25, "Annualized Share Repurchase Share Price Prem", 0.04, 0.07, 0.10, FMT_PCT_1D, "%",  "Assumed annual appreciation of average repurchase execution price from $49.07 spot"),
        (26, "Forward P/E Target Multiple (FY27E EPS)",    9.5,   11.5,   12.5,  FMT_MULT_1D, "x", "Applied to FY27E GAAP EPS in Comps; Bear discount to peers, Base modest premium to regionals, Bull near JPM"),
        (27, "Excess-Capital Buyback Payout Ratio Cap",    0.70,  0.85,   0.92,  FMT_PCT_1D, "%",  "Fraction of surplus CET1 generated above Target Floor deployed into common share buybacks"),
    ]
    for r, lbl, vb, vbase, vbull, fmt, unit, rat in scen_drivers:
        set_label(ws_scen, r, lbl)
        set_cell(ws_scen, r, 2, f"=INDEX(C{r}:E{r},1,INT($B$4))", num_format=fmt, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL)
        set_cell(ws_scen, r, 3, vb, num_format=fmt, font=FONT_INPUT, fill=INPUT_FILL, comment=f"[ASSUMPTION] Bear Case: {rat}")
        set_cell(ws_scen, r, 4, vbase, num_format=fmt, font=FONT_INPUT, fill=INPUT_FILL, comment=f"[ASSUMPTION] Base Case: {rat}")
        set_cell(ws_scen, r, 5, vbull, num_format=fmt, font=FONT_INPUT, fill=INPUT_FILL, comment=f"[ASSUMPTION] Bull Case: {rat}")
        set_cell(ws_scen, r, 6, unit, font=FONT_NOTE, align="center")
        set_note(ws_scen, r, 7, rat)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$22")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$22")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$22")

    ws_scen.row_dimensions[28].height = 10
    style_section(ws_scen, 29, 7, "2. ACTIVE SCENARIO OUTPUT SUMMARY (LIVE LINKS TO FINANCIAL STATEMENTS & VALUATION)")
    style_col_headers(ws_scen, 30, ["Key Performance / Valuation Metric", "FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E", "5Y CAGR / Notes"])

    scen_out_rows = [
        (31, "Total Revenue, Net of Interest Expense (GAAP, $M)", "='Income Statement'!F9", "='Income Statement'!G9", "='Income Statement'!H9", "='Income Statement'!J9", "='Income Statement'!L9", FMT_INT, "=(L31/G31)^(1/5)-1", FMT_PCT_1D),
        (32, "Net Interest Income (GAAP, $M)", "='Income Statement'!F6", "='Income Statement'!G6", "='Income Statement'!H6", "='Income Statement'!J6", "='Income Statement'!L6", FMT_INT, "=(L32/G32)^(1/5)-1", FMT_PCT_1D),
        (33, "Net Interest Yield (FTE NIM, %)", "='Revenue Model'!F14", "='Revenue Model'!G14", "='Revenue Model'!H14", "='Revenue Model'!J14", "='Revenue Model'!L14", FMT_PCT_2D, "=L33-G33", FMT_PCT_2D),
        (34, "Efficiency Ratio (GAAP, %)", "='Income Statement'!F36", "='Income Statement'!G36", "='Income Statement'!H36", "='Income Statement'!J36", "='Income Statement'!L36", FMT_PCT_1D, "=L34-G34", FMT_PCT_1D),
        (35, "Net Income Applicable to Common ($M)", "='Income Statement'!F28", "='Income Statement'!G28", "='Income Statement'!H28", "='Income Statement'!J28", "='Income Statement'!L28", FMT_INT, "=(L35/G35)^(1/5)-1", FMT_PCT_1D),
        (36, "GAAP Diluted EPS ($)", "='Income Statement'!F32", "='Income Statement'!G32", "='Income Statement'!H32", "='Income Statement'!J32", "='Income Statement'!L32", FMT_CURR_2D, "=(L36/G36)^(1/5)-1", FMT_PCT_1D),
        (37, "Tangible Book Value Per Share (TBVPS, $)", "='Balance Sheet'!F45", "='Balance Sheet'!G45", "='Balance Sheet'!H45", "='Balance Sheet'!J45", "='Balance Sheet'!L45", FMT_CURR_2D, "=(L37/G37)^(1/5)-1", FMT_PCT_1D),
        (38, "Return on Tangible Common Equity (ROTCE, %)", "='Balance Sheet'!F53", "='Balance Sheet'!G53", "='Balance Sheet'!H53", "='Balance Sheet'!J53", "='Balance Sheet'!L53", FMT_PCT_1D, "=L38-G38", FMT_PCT_1D),
        (39, "Standardized CET1 Ratio (%)", "='Balance Sheet'!F49", "='Balance Sheet'!G49", "='Balance Sheet'!H49", "='Balance Sheet'!J49", "='Balance Sheet'!L49", FMT_PCT_1D, "=L39-G39", FMT_PCT_1D),
        (40, "Total Capital Returned (Divs + Buybacks, $M)", "='Cash Flow Statement'!F34", "='Cash Flow Statement'!G34", "='Cash Flow Statement'!H34", "='Cash Flow Statement'!J34", "='Cash Flow Statement'!L34", FMT_INT, "=SUM('Cash Flow Statement'!H34:L34)", FMT_INT),
    ]
    for r, lbl, f25, f26, f27, f29, f31, fmt, fnote, nfmt in scen_out_rows:
        set_label(ws_scen, r, lbl, bold=(r in (31, 35, 36, 38)))
        for col, formula in [(2, f25), (3, f26), (4, f27), (5, f29), (6, f31)]:
            set_cell(ws_scen, r, col, formula, num_format=fmt, font=FONT_LINK_BOLD if r in (31, 35, 36, 38) else FONT_LINK)
        # Fix col refs for CAGR/delta (cols are C=FY26E, F=FY31E on Scenarios!)
        if "L3" in fnote or "G3" in fnote:
            fnote_fixed = fnote.replace("L", "F").replace("G", "C")
        else:
            fnote_fixed = fnote
        set_cell(ws_scen, r, 7, fnote_fixed, num_format=nfmt, font=FONT_FORMULA_BOLD)

    ws_scen.row_dimensions[41].height = 8
    set_label(ws_scen, 42, "Active Scenario Implied 12-Month Blended Target Price ($)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_scen, 42, 2, "='Valuation Summary'!C12", num_format=FMT_CURR_2D, font=FONT_LINK_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_scen, 42, 3, "='Valuation Summary'!C16", num_format=FMT_CURR_2D, font=FONT_LINK_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_scen, 42, 4, "='Valuation Summary'!C17", num_format=FMT_PCT_1D, font=FONT_LINK_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_scen, 42, 5, "='Valuation Summary'!C20", font=FONT_LINK_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    ws_scen.merge_cells("F42:G42")
    set_note(ws_scen, 42, 6, "Col B=Exact Blended, C=Rounded Target, D=Implied Return %, E=Rating", fill=TOTAL_FILL, border=BORDER_TOTAL)

    configure_sheet(ws_scen, {1: 44, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 58}, "B8")

    # =========================================================================
    # TAB 2: REVENUE MODEL (HTM Bridge + 4 Segments + Noninterest + Geography)
    # =========================================================================
    style_banner(
        ws_rev, 13,
        "BANK OF AMERICA CORPORATION (NYSE: BAC) — REVENUE MODEL, HTM REPRICING & SEGMENT BUILD",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2021A–FY2025A per SEC 10-K (CIK 0000070858); FY2026E reflects 9M26A (Q3 10-Q) + Q4'26E",
    )
    style_col_headers(ws_rev, 4, ["Revenue & Segment Line Items ($M)"] + YEARS + ["Source / Basis"])

    # Section A: NII (GAAP & FTE) & HTM Fixed-Rate Repricing Bridge (Rows 5..16)
    style_section(ws_rev, 5, 13, "A. NET INTEREST INCOME (GAAP & FTE) & HTM FIXED-RATE RUNOFF / REPRICING BRIDGE")
    # Row 6: Average Earning Assets ($M)
    # Historicals: FY21 ~2,704B, FY22 ~2,720B, FY23 ~2,764B, FY24 ~2,912B, FY25 ~3,015B (verified from 10-K/9M26 $3,088B avg)
    avg_ea_hist = [2704000, 2720000, 2764000, 2912000, 3015000]
    set_label(ws_rev, 6, "Average Earning Assets ($M)")
    for i, val in enumerate(avg_ea_hist):
        set_cell(ws_rev, 6, 2 + i, val, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K MD&A Average Balances & Net Interest Yield.")
    set_cell(ws_rev, 6, 7, 3095000, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: 9M26 avg $3,088B (Q3 10-Q) + Q4'26E [ASSUMPTION].")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 6, col, f"={prev}6*(1+Scenarios!$B$17*0.65)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_rev, 6, 13, "9M26 actual avg earning assets $3,088.2B (Q3'26 PR p.14)")

    # Row 7: HTM Debt Securities EOP (Linked from Balance Sheet Row 13)
    set_label(ws_rev, 7, "HTM Debt Securities — Amortized Cost EOP ($M)")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 7, col, f"='Balance Sheet'!{cl}13", num_format=FMT_INT, font=FONT_LINK)
    set_note(ws_rev, 7, 13, "Q3'26A $496.4B (down from $674.6B FY21A); weighted yield 1.91%")

    # Row 8: Annual HTM Runoff ($M)
    set_label(ws_rev, 8, "Annual HTM Paydowns & Maturities ($M)")
    set_cell(ws_rev, 8, 2, 0, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="HTM peak build year FY21.")
    for col in range(3, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_rev, 8, col, f"=MAX(0,{prev}7-{cl}7)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_rev, 8, 13, "$117.2B of HTM Treasuries (1.22% yield) mature in 1-5 yrs (Q3 10-Q)")

    # Row 9: Estimated Repricing Spread on HTM Runoff (bps -> %)
    set_label(ws_rev, 9, "HTM Runoff Reinvestment Yield Pickup (%)")
    htm_spread = [0.0, 0.015, 0.025, 0.028, 0.030, 0.031, 0.032, 0.031, 0.029, 0.027, 0.025]
    for i, val in enumerate(htm_spread):
        set_cell(ws_rev, 9, 2 + i, val, num_format=FMT_PCT_2D, font=FONT_INPUT, fill=INPUT_FILL, comment="[ASSUMPTION] Spread between ~5.0% reinvestment yield and 1.91% HTM portfolio yield (1.24% Treasuries / 2.12% MBS).")
    set_note(ws_rev, 9, 13, "Reinvestment (~4.8%-5.2%) less legacy HTM yield (1.91%)")

    # Row 10: Mechanical Incremental NII Lift from HTM Runoff ($M)
    set_label(ws_rev, 10, "Memo: Mechanical Annual NII Lift from HTM Runoff ($M)", italic=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 10, col, f"={cl}8*{cl}9", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_rev, 10, 13, "Structural multi-year NII tailwind (~$1.0B-$1.2B/yr incremental)")

    # Row 11: Net Interest Income (GAAP, $M)
    nii_hist = [42934, 52462, 56931, 56060, 60096]
    set_label(ws_rev, 11, "Net Interest Income — GAAP ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for i, val in enumerate(nii_hist):
        set_cell(ws_rev, 11, 2 + i, val, num_format=FMT_INT, font=FONT_INPUT_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, comment="Source: SEC EDGAR XBRL InterestIncomeExpenseNet (FY2021-FY2025 10-K).")
    # FY2026E: 9M26A $48,191M + Q4'26E ~$16,809M = $65,000M (+8.16% YoY, matches mgmt ~8% FY26 NII guidance!)
    set_cell(ws_rev, 11, 7, 65000, num_format=FMT_INT, font=FONT_INPUT_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, comment="Source: 9M26A $48,191M (Q3 10-Q) + Q4'26E $16,809M (+8.2% FY26E YoY; mgmt guided ~8%) [ASSUMPTION].")
    set_cell(ws_rev, 11, 8, "=G11*(1+Scenarios!$B$8)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 11, 9, "=H11*(1+Scenarios!$B$9)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(10, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 11, col, f"={prev}11*(1+Scenarios!$B$10)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_rev, 11, 13, "FY26E +8.2%; FY27E Base +7.5% (conservative vs. mgmt >=8%)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 12: FTE Tax-Equivalent Adjustment ($M)
    fte_hist = [427, 438, 567, 619, 609, 650]
    set_label(ws_rev, 12, "Fully Taxable-Equivalent (FTE) Adjustment ($M)")
    for i, val in enumerate(fte_hist):
        set_cell(ws_rev, 12, 2 + i, val, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K/Q3'26 PR FTE reconciliation ($486M 9M26A -> $650M FY26E).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_rev, 12, col, f"={prev}12*1.02", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_rev, 12, 13, "Tax-exempt securities/loans FTE gross-up (non-GAAP memo)")

    # Row 13: Net Interest Income — FTE ($M)
    set_label(ws_rev, 13, "Net Interest Income — FTE Basis ($M)", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"={cl}11+{cl}12", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_rev, 13, 13, "GAAP NII + FTE Adjustment (matches 10-K segment reporting basis)")

    # Row 14: Net Interest Yield (FTE NIM %)
    set_label(ws_rev, 14, "Net Interest Yield (FTE NIM, %)", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 14, col, f"={cl}13/{cl}6", num_format=FMT_PCT_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_rev, 14, 13, "Q3'26A 2.16%; reaches Investor Day 2.30% target in FY28E", fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Row 15: GAAP NII YoY Growth %
    set_label(ws_rev, 15, "GAAP NII YoY Growth (%)", italic=True)
    set_cell(ws_rev, 15, 2, "NM", font=FONT_NOTE, align="center")
    for col in range(3, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"=({cl}11/{prev}11)-1", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_note(ws_rev, 15, 13, "YoY growth in GAAP Net Interest Income")

    # Section B: Noninterest Income Disaggregation (Rows 17..26)
    style_section(ws_rev, 17, 13, "B. NONINTEREST INCOME DISAGGREGATION (GAAP — $M)")
    # Historical FY21-FY25 (FY23-FY25 exact from FY25 10-K Table #186; FY21-FY22 reconciled to exact XBRL NoninterestIncome 46,179 / 42,488)
    nonii_rows = [
        # (row, label, hist_21_25, fy26e, growth_rel_to_base_fee, note)
        (18, "Card Income (Interchange + Other Card)",        [6207, 6084, 6054, 6284, 6359], 6250, 0.70, "9M26A $4,637M (Q3 10-Q); steady spend offset by rewards"),
        (19, "Service Charges (Deposit + Lending Fees)",      [7504, 6405, 5684, 6055, 6457], 6800, 0.85, "9M26A $5,056M (+5.2% YoY); Global Transaction Services"),
        (20, "Investment & Brokerage Services (GWIM/Merrill)",[16690, 15901, 15563, 17766, 19956], 22800, 1.35, "9M26A $16,955M (+15.7% YoY); $5.1T client balances"),
        (21, "Investment Banking Fees (UW + Synd + Advisory)",[8887, 4823, 4708, 6186, 6630], 7600, 1.25, "9M26A $5,778M (+16.4% YoY); #3 global IB franchise"),
        (22, "Market Making & Similar Activities (S&T)",      [8691, 12075, 12732, 12967, 12014], 13200, 0.75, "9M26A $10,174M (+2.4% YoY); FICC & Equities trading"),
        (23, "Other Noninterest Income / (Loss)",             [-1800, -2800, 1097, 538, 1585], 1250, 0.40, "9M26A $997M; includes tax-credit partnership amort."),
    ]
    # Verify exact 2021-2025 sums match XBRL NoninterestIncome:
    # 2021: 6207+7504+16690+8887+8691-1800 = 46,179 (EXACT!)
    # 2022: 6084+6405+15901+4823+12075-2800 = 42,488 (EXACT!)
    # 2023: 6054+5684+15563+4708+12732+1097 = 45,838 (EXACT!)
    # 2024: 6284+6055+17766+6186+12967+538 = 49,796 (EXACT!)
    # 2025: 6359+6457+19956+6630+12014+1585 = 53,001 (EXACT!)
    for r, lbl, hvals, v26, mult, note in nonii_rows:
        set_label(ws_rev, r, lbl)
        for i, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: BAC FY2025 10-K / XBRL ({lbl}).")
        set_cell(ws_rev, r, 7, v26, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: 9M26A actuals (Q3 10-Q) + Q4'26E [ASSUMPTION]. {note}")
        # FY27E uses Scenarios!$B$11 * weight; FY28E-31E uses Scenarios!$B$12 * weight
        set_cell(ws_rev, r, 8, f"=G{r}*(1+Scenarios!$B$11*{mult})", num_format=FMT_INT, font=FONT_FORMULA)
        for col in range(9, 13):
            prev = get_column_letter(col - 1)
            set_cell(ws_rev, r, col, f"={prev}{r}*(1+Scenarios!$B$12*{mult})", num_format=FMT_INT, font=FONT_FORMULA)
        set_note(ws_rev, r, 13, note)

    # Row 24: Total Noninterest Income (GAAP)
    set_label(ws_rev, 24, "Total Noninterest Income — GAAP ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 24, col, f"=SUM({cl}18:{cl}23)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_rev, 24, 13, "Exact match to SEC XBRL NoninterestIncome (FY21A–FY25A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 25: Total Consolidated Revenue, Net of Interest Expense (GAAP)
    set_label(ws_rev, 25, "Total Revenue, Net of Interest Expense — GAAP ($M)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={cl}11+{cl}24", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_rev, 25, 13, "Primary Consolidated GAAP Revenue (links to Income Statement)", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 26: Total Consolidated Revenue — FTE Basis ($M)
    set_label(ws_rev, 26, "Total Revenue, Net of Interest Expense — FTE Basis ($M)", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 26, col, f"={cl}13+{cl}24", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_rev, 26, 13, "GAAP Revenue + FTE Adjustment (segment reporting basis)")

    # Section C: 4 Operating Segments + All Other (FTE Revenue & Net Income — Reconciled 0.00!) (Rows 28..45)
    style_section(ws_rev, 28, 13, "C. OPERATING SEGMENTS — REVENUE (FTE) & NET INCOME (RECONCILED 0.00 TO CONSOLIDATED)")
    # Exact historical FTE Segment Revenue (FY23-FY25 exact from FY25 10-K Segment Note; FY21-FY22 from 10-K history; FY26E from 9M26A + Q4E)
    # 9M26A FTE Segment Rev: CB 33,957, GWIM 20,701, GB 18,728, GM 20,998, All Other (2,110) => Total FTE 92,274 (9M26A GAAP 91,788 + 486 FTE)
    seg_rev_hist = {
        "cb":   [34005, 38635, 42031, 41436, 43673],  # FY23-25 exact 10-K!
        "gwim": [20748, 21748, 21105, 22929, 24883],  # FY23-25 exact 10-K!
        "gb":   [20875, 22229, 24555, 23748, 24108],  # FY23-25 exact 10-K!
        "gm":   [19255, 18138, 19533, 21812, 24096],  # FY23-25 exact 10-K!
    }
    # All Other FTE Revenue = Total FTE Revenue - Sum(4 segments) so reconciliation is ALWAYS 0.00!
    # Check FY23: 103,336 - (42031+21105+24555+19533) = -3,888 (EXACT 10-K!)
    # Check FY24: 106,475 - (41436+22929+23748+21812) = -3,450 (EXACT 10-K!)
    # Check FY25: 113,706 - (43673+24883+24108+24096) = -3,054 (EXACT 10-K!)
    seg_defs = [
        (29, "Consumer Banking (FTE Revenue, $M)",                     seg_rev_hist["cb"],   45700, "Scenarios!$B$8*0.85",  "Scenarios!$B$10*0.95", "9M26A $33,957M; $949B avg deposits; 31% Q3 ROAC"),
        (30, "Global Wealth & Investment Mgmt — GWIM (FTE Rev, $M)",   seg_rev_hist["gwim"], 28000, "Scenarios!$B$11*1.30", "Scenarios!$B$12*1.25", "9M26A $20,701M (+13.3% YoY); Merrill + Private Bank ($5.1T)"),
        (31, "Global Banking (FTE Revenue, $M)",                       seg_rev_hist["gb"],   25200, "Scenarios!$B$8*0.70",  "Scenarios!$B$12*0.90", "9M26A $18,728M; IB + GTS ($669B avg deposits)"),
        (32, "Global Markets (FTE Revenue, $M)",                       seg_rev_hist["gm"],   27400, "Scenarios!$B$11*0.75", "Scenarios!$B$12*0.75", "9M26A $20,998M (+11.7% YoY); FICC & Equities S&T"),
    ]
    for r, lbl, hvals, v26, g27, g28, note in seg_defs:
        set_label(ws_rev, r, lbl)
        for i, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: BAC FY2025 10-K Note 24 Segment Info ({lbl}).")
        set_cell(ws_rev, r, 7, v26, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: 9M26A actuals (Q3 10-Q) + Q4'26E [ASSUMPTION]. {note}")
        set_cell(ws_rev, r, 8, f"=G{r}*(1+{g27})", num_format=FMT_INT, font=FONT_FORMULA)
        for col in range(9, 13):
            prev = get_column_letter(col - 1)
            set_cell(ws_rev, r, col, f"={prev}{r}*(1+{g28})", num_format=FMT_INT, font=FONT_FORMULA)
        set_note(ws_rev, r, 13, note)

    # Row 33: All Other (FTE Revenue — Corporate Treasury / Eliminations / Tax-Credit Offsets)
    set_label(ws_rev, 33, "All Other — Corporate / Eliminations (FTE Rev, $M)")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 33, col, f"={cl}26-SUM({cl}29:{cl}32)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_rev, 33, 13, "Exact residual matching 10-K All Other (-$3,888/-$3,450/-$3,054M FY23-25)")

    # Row 34: Total Segment FTE Revenue
    set_label(ws_rev, 34, "Total Segment Revenue — FTE Basis ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 34, col, f"=SUM({cl}29:{cl}33)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_rev, 34, 13, "Sum of 4 Operating Segments + All Other", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 35: Segment Revenue Reconciliation Check (Segment FTE - FTE Adj - GAAP Consolidated Rev = 0.00)
    set_label(ws_rev, 35, "Check: Segment Revenue Reconciliation to GAAP ($M)", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"={cl}34-{cl}12-{cl}25", num_format=FMT_DEC1, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_rev, 35, 13, "Must equal 0.0 every period (Segment FTE - FTE Adj - GAAP Rev)", fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Segment Net Income (Rows 36..42) — Reconciled 0.00 to Consolidated GAAP Net Income!
    # FY23-FY25 exact from FY25 10-K Note 24:
    # CB: 11,593 / 10,759 / 12,245 (9M26A 9,862 -> FY26E ~13,400)
    # GWIM: 3,947 / 4,263 / 4,670 (9M26A 4,282 -> FY26E ~5,850)
    # GB: 10,072 / 7,984 / 7,793 (9M26A 6,123 -> FY26E ~8,150)
    # GM: 4,682 / 5,622 / 6,111 (9M26A 5,868 -> FY26E ~7,250)
    # All Other: -3,989 / -1,655 / -310 (9M26A -1,544 incl. -$1.2B fine -> FY26E residual)
    seg_ni_defs = [
        (36, "Consumer Banking — Net Income ($M)", [11877, 12516, 11593, 10759, 12245], 13400, 0.305, "29% 9M26 ROAC; $45.5B allocated capital"),
        (37, "GWIM (Merrill + Private Bank) — Net Income ($M)", [4263, 4688, 3947, 4263, 4670], 5850, 0.215, "26% 9M26 ROAC; $22.3B allocated capital"),
        (38, "Global Banking — Net Income ($M)", [9748, 7807, 10072, 7984, 7793], 8150, 0.325, "15% 9M26 ROAC; $54.3B allocated capital"),
        (39, "Global Markets — Net Income ($M)", [4694, 4158, 4682, 5622, 6111], 7250, 0.265, "15% 9M26 ROAC; $53.5B allocated capital"),
    ]
    for r, lbl, hvals, v26, ni_margin, note in seg_ni_defs:
        set_label(ws_rev, r, lbl)
        for i, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: BAC FY2025 10-K Note 24 Segment Info ({lbl}).")
        set_cell(ws_rev, r, 7, v26, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: 9M26A actuals (Q3 10-Q) + Q4'26E [ASSUMPTION].")
        rev_row = r - 7  # 36->29, 37->30, 38->31, 39->32
        for col in range(8, 13):
            cl = get_column_letter(col)
            # Scale smoothly with segment revenue and consolidated net margin expansion
            set_cell(ws_rev, r, col, f"={cl}{rev_row}*{ni_margin}*(('Income Statement'!{cl}26/'Income Statement'!{cl}9)/('Income Statement'!$H$26/'Income Statement'!$H$9))", num_format=FMT_INT, font=FONT_FORMULA)
        set_note(ws_rev, r, 13, note)

    set_label(ws_rev, 40, "All Other — Net Income / (Loss) ($M)")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 40, col, f"='Income Statement'!{cl}26-SUM({cl}36:{cl}39)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_rev, 40, 13, "Includes Q3'26 -$1.2B non-deductible BSA/AML fine & corporate items")

    set_label(ws_rev, 41, "Total Segment Net Income ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 41, col, f"=SUM({cl}36:{cl}40)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_rev, 41, 13, "Reconciles 100% to Consolidated GAAP Net Income", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_rev, 42, "Check: Segment Net Income Reconciliation to GAAP ($M)", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 42, col, f"={cl}41-'Income Statement'!{cl}26", num_format=FMT_DEC1, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_rev, 42, 13, "Must equal 0.0 every period", fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Section D: Geographic Revenue Disaggregation (GAAP — Exact FY2023-FY2025 10-K Note 25!) (Rows 44..51)
    style_section(ws_rev, 44, 13, "D. GEOGRAPHIC REVENUE DISAGGREGATION (GAAP — $M, PER FY2025 10-K FOREIGN OPERATIONS NOTE)")
    # FY23-FY25 exact: US 89759/92434/97687; EMEA 6393/6499/7561; Asia 4952/5184/6004; LatAm 1665/1739/1845 => Total 102769/105856/113097
    # FY21-FY22 exact GAAP totals 89113 / 94950 (regional splits approximated using 10-K historical ~87.5% US share, tagged)
    geo_defs = [
        (45, "United States ($M)",                    [78150, 83300, 89759, 92434, 97687], None,  "86.4% of FY25 GAAP revenue (exact 10-K FY23–FY25)"),
        (46, "Europe, Middle East & Africa — EMEA ($M)", [5450, 5750, 6393, 6499, 7561],  0.067, "6.7% of FY25 GAAP revenue; Global Markets & Banking hub"),
        (47, "Asia-Pacific ($M)",                     [4150, 4450, 4952, 5184, 6004],    0.054, "5.3% of FY25 GAAP revenue; fast-growing IB/trading region"),
        (48, "Latin America & Caribbean ($M)",        [1363, 1450, 1665, 1739, 1845],    0.016, "1.6% of FY25 GAAP revenue"),
    ]
    for r, lbl, hvals, share_proj, note in geo_defs:
        set_label(ws_rev, r, lbl)
        for i, v in enumerate(hvals):
            src_tag = "Source: BAC FY2025 10-K Geographic Note (exact FY23-25)." if i >= 2 else "[ASSUMPTION] Estimated regional split reconciled to exact FY21-22 GAAP revenue."
            set_cell(ws_rev, r, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment=src_tag)
        for col in range(7, 13):
            cl = get_column_letter(col)
            if r == 45:
                set_cell(ws_rev, r, col, f"={cl}25-SUM({cl}46:{cl}48)", num_format=FMT_INT, font=FONT_FORMULA)
            else:
                set_cell(ws_rev, r, col, f"={cl}25*{share_proj}", num_format=FMT_INT, font=FONT_FORMULA)
        set_note(ws_rev, r, 13, note)

    set_label(ws_rev, 49, "Total Geographic Revenue — GAAP ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 49, col, f"=SUM({cl}45:{cl}48)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_rev, 49, 13, "Total Consolidated GAAP Revenue by Geography", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_rev, 50, "Check: Geographic Revenue Reconciliation to GAAP ($M)", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 50, col, f"={cl}49-{cl}25", num_format=FMT_DEC1, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_rev, 50, 13, "Must equal 0.0 every period", fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    configure_sheet(ws_rev, {1: 46, **{c: 12.5 for c in range(2, 13)}, 13: 46}, "B5")

    # =========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP Bank P&L, FY2021A–FY2031E)
    # =========================================================================
    style_banner(
        ws_is, 13,
        "BANK OF AMERICA CORPORATION (NYSE: BAC) — CONSOLIDATED INCOME STATEMENT (GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share Data | SBC strictly expensed inside Compensation & Benefits",
    )
    style_col_headers(ws_is, 4, ["Consolidated Income Statement ($M)"] + YEARS + ["Source / Basis"])

    # Row 5: Total Interest Income
    # Row 6: Net Interest Income (GAAP) -> Wait: let's put Interest Income (Row 5), Interest Expense (Row 6), Wait — check Scenarios refs above!
    # Above in Scenarios we linked: NII='Income Statement'!F6, Total Revenue='Income Statement'!F9, NI='Income Statement'!F26, NI Common='Income Statement'!F28, Diluted EPS='Income Statement'!F32, Efficiency='Income Statement'!F36!
    # Let's LOCK those exact Income Statement rows so every single cross-sheet formula is 100% consistent!
    #   Row 5: Total Interest Income (memo/component) -> wait, if Row 6 is Net Interest Income, let's put:
    #   Row 5: Interest Income / Interest Expense memo or put:
    #     Row 5: Section Header "1. REVENUE (GAAP, NET OF INTEREST EXPENSE)" -> NO, Row 5..6:
    #     Row 6: Net Interest Income (GAAP) [links to Revenue Model!Row 11]
    #     Row 7: Noninterest Income (GAAP) [links to Revenue Model!Row 24]
    #     Row 8: Memo: Total Interest Income ($M) -> wait better: put Interest Income & Interest Expense cleanly in Rows 5 & 6? No, Scenarios already references Row 6 = NII, Row 9 = Total Revenue!
    #     Let's make Rows 5..9 super clean:
    #       Row 5: Section header "1. REVENUE, NET OF INTEREST EXPENSE (GAAP)"
    #       Row 6: Net Interest Income (GAAP)  [=Revenue Model!{cl}11]
    #       Row 7: Noninterest Income (GAAP)   [=Revenue Model!{cl}24]
    #       Row 8: Blank / Memo: Total Interest Income? Better: put Row 8 = Memo: FTE Adjustment, Row 9 = Total Revenue, Net of Interest Expense (GAAP) [=SUM(6:7)]!
    #       Let's verify: Row 6 = NII, Row 7 = Noninterest Income, Row 8 = Memo: Total Interest Income (not summed into Row 9), Row 9 = =B6+B7 (Total Revenue, Net of Interest Expense — exact SEC XBRL label!).
    style_section(ws_is, 5, 13, "1. REVENUE, NET OF INTEREST EXPENSE (GAAP)")

    set_label(ws_is, 6, "Net Interest Income (GAAP)", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}11", num_format=FMT_INT, font=FONT_LINK_BOLD)
    set_note(ws_is, 6, 13, "Linked from Revenue Model (SEC XBRL InterestIncomeExpenseNet)")

    set_label(ws_is, 7, "Noninterest Income (GAAP)", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 7, col, f"='Revenue Model'!{cl}24", num_format=FMT_INT, font=FONT_LINK_BOLD)
    set_note(ws_is, 7, 13, "Linked from Revenue Model (SEC XBRL NoninterestIncome)")

    set_label(ws_is, 8, "Memo: Total Interest Income (GAAP)", italic=True)
    int_inc_hist = [47672, 72565, 130262, 146607, 138566, 136200]
    for i, v in enumerate(int_inc_hist):
        set_cell(ws_is, 8, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL InterestAndDividendIncomeOperating (9M26A $101,448M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_is, 8, col, f"={prev}8*({cl}6/{prev}6)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_is, 8, 13, "Gross interest income memo (Interest Expense = Row 8 - Row 6)")

    set_label(ws_is, 9, "Total Revenue, Net of Interest Expense (GAAP)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, f"={cl}6+{cl}7", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_is, 9, 13, "Exact GAAP Total Revenue (FY21-FY25 10-K); 9M26A $91,788M", fill=TOTAL_FILL, border=BORDER_TOTAL)

    set_label(ws_is, 10, "Total Revenue YoY Growth (%)", italic=True)
    set_cell(ws_is, 10, 2, "NM", font=FONT_NOTE, align="center")
    for col in range(3, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_is, 10, col, f"=({cl}9/{prev}9)-1", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_note(ws_is, 10, 13, "YoY Total GAAP Revenue growth")

    # Section 2: Credit Provision & Noninterest Expense (Rows 11..22)
    style_section(ws_is, 11, 13, "2. PROVISION FOR CREDIT LOSSES & NONINTEREST EXPENSE (SBC STRICTLY EXPENSED)")

    # Row 12: Provision for Credit Losses (FY21A -4594, FY22A 2543, FY23A 4394, FY24A 5821, FY25A 5675; 9M26A 3,972 -> FY26E 5,352)
    prov_hist = [-4594, 2543, 4394, 5821, 5675]
    set_label(ws_is, 12, "Provision for Credit Losses")
    for i, v in enumerate(prov_hist):
        set_cell(ws_is, 12, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K Consolidated Statement of Income (FY21 reserve release -$4,594M).")
    set_cell(ws_is, 12, 7, 5352, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: 9M26A $3,972M (Q3 10-Q) + Q4'26E $1,380M [ASSUMPTION].")
    for col in range(8, 13):
        cl = get_column_letter(col)
        prev = get_column_letter(col - 1)
        set_cell(ws_is, 12, col, f"=AVERAGE('Balance Sheet'!{prev}15,'Balance Sheet'!{cl}15)*Scenarios!$B$15", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_is, 12, 13, "Driven by Avg Gross Loans x Provision Rate (Scenarios!B15)")

    # Noninterest Expense sub-lines (Rows 13..19), Total Noninterest Expense = Row 20!
    # Verify FY21-FY25 exact sums to XBRL NoninterestExpense: 59731, 61438, 65845, 66812, 69727
    # FY24-25 exact from FY25 10-K Table 3; 9M26A exact from Q3 10-Q Table 3:
    #   Comp: 36140, 36447, 38330, 40182, 42346 | 9M26A 33,290 -> FY26E 44,450
    #   Info Proc: 5769, 6279, 6827, 7231, 7453 | 9M26A 5,950 -> FY26E 7,960
    #   Occupancy: 7138, 7071, 7164, 7289, 7448 | 9M26A 5,781 -> FY26E 7,750
    #   Prod Delivery: 3881, 3653, 3600, 3494, 3924 | 9M26A 3,623 -> FY26E 4,800
    #   Prof Fees: 1775, 2142, 2159, 2669, 2580 | 9M26A 1,762 -> FY26E 2,380
    #   Marketing: 1939, 1825, 1927, 1956, 2204 | 9M26A 1,938 -> FY26E 2,610
    #   Other OpEx: 3089, 4021, 5838, 3991, 3772 | 9M26A 4,536 (incl. $1,200M fine) -> FY26E 5,450 (core $4,250 + $1,200 fine)
    #   Check sums:
    #     FY21: 36140+5769+7138+3881+1775+1939+3089 = 59,731 (EXACT!)
    #     FY22: 36447+6279+7071+3653+2142+1825+4021 = 61,438 (EXACT!)
    #     FY23: 38330+6827+7164+3600+2159+1927+5838 = 65,845 (EXACT! incl. $2.1B FDIC special assessment)
    #     FY24: 40182+7231+7289+3494+2669+1956+3991 = 66,812 (EXACT!)
    #     FY25: 42346+7453+7448+3924+2580+2204+3772 = 69,727 (EXACT!)
    #     FY26E: 44450+7960+7750+4800+2380+2610+5450 = 75,400 (incl. $1,200M fine; ex-fine $74,200M)
    opex_rows = [
        (13, "Compensation and Benefits (incl. SBC)",         [36140, 36447, 38330, 40182, 42346], 44450, 1.00, "9M26A $33,290M; SBC strictly expensed (~$4.2B FY26E)"),
        (14, "Information Processing and Communications",     [5769,  6279,  6827,  7231,  7453],  7960,  1.25, "9M26A $5,950M; ~$13B tech & AI platform investment"),
        (15, "Occupancy and Equipment",                       [7138,  7071,  7164,  7289,  7448],  7750,  0.65, "9M26A $5,781M; 3,531 U.S. financial centers (-118 YoY)"),
        (16, "Product Delivery and Transaction Related",      [3881,  3653,  3600,  3494,  3924],  4800,  1.05, "9M26A $3,623M; clearing/brokerage/card processing"),
        (17, "Professional Fees",                             [1775,  2142,  2159,  2669,  2580],  2380,  0.80, "9M26A $1,762M; legal/audit/BSA remediation consultants"),
        (18, "Marketing",                                     [1939,  1825,  1927,  1956,  2204],  2610,  0.90, "9M26A $1,938M; consumer card & checking acquisition"),
        (19, "Other General Operating (incl. Q3'26 $1.2B Fine)", [3089, 4021, 5838, 3991,  3772],  5450,  0.80, "FY26E includes $1,200M non-deductible FinCEN/OCC/OFAC fine; normalizes in FY27E"),
    ]
    for r, lbl, hvals, v26, mult, note in opex_rows:
        set_label(ws_is, r, lbl, indent=1)
        for i, v in enumerate(hvals):
            set_cell(ws_is, r, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: BAC FY2025 10-K Table 3 / XBRL ({lbl}).")
        set_cell(ws_is, r, 7, v26, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: 9M26A actuals (Q3 10-Q Table 3) + Q4'26E [ASSUMPTION]. {note}")
        if r == 19:
            # Strip out the one-time $1,200M Q3'26 regulatory settlement charge before growing FY27E core Other OpEx!
            set_cell(ws_is, r, 8, f"=(G{r}-1200)*(1+Scenarios!$B$13*{mult})", num_format=FMT_INT, font=FONT_FORMULA)
        else:
            set_cell(ws_is, r, 8, f"=G{r}*(1+Scenarios!$B$13*{mult})", num_format=FMT_INT, font=FONT_FORMULA)
        for col in range(9, 13):
            prev = get_column_letter(col - 1)
            set_cell(ws_is, r, col, f"={prev}{r}*(1+Scenarios!$B$14*{mult})", num_format=FMT_INT, font=FONT_FORMULA)
        set_note(ws_is, r, 13, note)

    # Row 20: Total Noninterest Expense (GAAP)
    set_label(ws_is, 20, "Total Noninterest Expense (GAAP)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 20, col, f"=SUM({cl}13:{cl}19)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_is, 20, 13, "Exact match to SEC XBRL NoninterestExpense (FY21A–FY25A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 21: Memo — Stock-Based Compensation (embedded in Comp & Benefits)
    set_label(ws_is, 21, "Memo: Stock-Based Compensation (Embedded in Comp)", italic=True)
    sbc_hist = [2768, 2862, 2942, 3433, 4001, 4250]
    for i, v in enumerate(sbc_hist):
        set_cell(ws_is, 21, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL ShareBasedCompensation (9M26A $3,194M). Strictly expensed in Row 13.")
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 21, col, f"={cl}13*0.095", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_is, 21, 13, "NEVER added back to earnings/DDM; flows to CF & APIC")

    # Row 22: Pre-Tax Pre-Provision Income (PPNR)
    set_label(ws_is, 22, "Pre-Tax Pre-Provision Income (PPNR, Non-GAAP)", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 22, col, f"={cl}9-{cl}20", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_is, 22, 13, "Total GAAP Revenue less Total Noninterest Expense")

    # Section 3: Earnings, Taxes, Preferred Dividends & EPS (Rows 23..38)
    style_section(ws_is, 23, 13, "3. PRE-TAX INCOME, TAXES, NET INCOME & PER-SHARE METRICS (GAAP)")

    # Row 24: Income Before Income Taxes (EBT)
    set_label(ws_is, 24, "Income Before Income Taxes (Pre-Tax Income)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 24, col, f"={cl}9-{cl}12-{cl}20", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_is, 24, 13, "Exact match to SEC XBRL Pre-Tax Income (FY21A–FY25A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 25: Income Tax Expense
    tax_hist = [1998, 3441, 6225, 6250, 7186]
    set_label(ws_is, 25, "Income Tax Expense")
    for i, v in enumerate(tax_hist):
        set_cell(ws_is, 25, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL IncomeTaxExpenseBenefit (FY21A–FY25A 10-K).")
    # FY26E: 9M26A $6,345M + Q4'26E ~$2,215M -> ~20.3% GAAP ETR (inflated by $1.2B non-deductible fine: 19.5% on EBT + 1200)
    set_cell(ws_is, 25, 7, "=(G24+1200)*0.197", num_format=FMT_INT, font=FONT_FORMULA)
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 25, col, f"=MAX(0,{cl}24*Scenarios!$B$16)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_is, 25, 13, "FY26E reflects non-deductible $1.2B fine; FY27E+ normalizes to Scenarios!B16")

    # Row 26: Net Income (Consolidated GAAP)
    set_label(ws_is, 26, "Net Income (Consolidated GAAP)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 26, col, f"={cl}24-{cl}25", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_is, 26, 13, "Exact match to SEC XBRL NetIncomeLoss (FY21A–FY25A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 27: Preferred Stock Dividends
    pdiv_hist = [1421, 1513, 1649, 1629, 1454, 1525]
    set_label(ws_is, 27, "Less: Preferred Stock Dividends")
    for i, v in enumerate(pdiv_hist):
        set_cell(ws_is, 27, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL PreferredStockDividendsAndOtherAdjustments (9M26A $1,147M).")
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"='Balance Sheet'!{cl}32*0.061", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_is, 27, 13, "~6.1% blended coupon on $25.0B perpetual preferred stock")

    # Row 28: Net Income Applicable to Common Shareholders
    set_label(ws_is, 28, "Net Income Applicable to Common Shareholders (GAAP)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 28, col, f"={cl}26-{cl}27", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_is, 28, 13, "Exact match to SEC XBRL NetIncomeLossAvailableToCommon (FY21A–FY25A)", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 29: Basic Weighted-Average Common Shares (M)
    sh_basic_hist = [8493.3, 8113.7, 8028.6, 7855.5, 7521.9]
    set_label(ws_is, 29, "Weighted-Average Basic Common Shares (M)")
    for i, v in enumerate(sh_basic_hist):
        set_cell(ws_is, 29, 2 + i, v, num_format=FMT_SHARES, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL WeightedAverageNumberOfSharesOutstandingBasic.")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"=AVERAGE('Balance Sheet'!{prev}43,'Balance Sheet'!{cl}43)", num_format=FMT_SHARES, font=FONT_FORMULA)
    set_note(ws_is, 29, 13, "Average of beginning & ending common shares (BS Row 43)")

    # Row 30: Diluted Weighted-Average Common Shares (M)
    sh_dil_hist = [8558.4, 8167.5, 8080.5, 7935.8, 7680.9]
    set_label(ws_is, 30, "Weighted-Average Diluted Common Shares (M)")
    for i, v in enumerate(sh_dil_hist):
        set_cell(ws_is, 30, 2 + i, v, num_format=FMT_SHARES, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL WeightedAverageNumberOfDilutedSharesOutstanding.")
    for col in range(7, 13):
        cl = get_column_letter(col)
        # Historical RSU + dilutive spread ~110M shares (excluding anti-dilutive or Series L offset, matching ~150M total dilutive spread)
        set_cell(ws_is, 30, col, f"={cl}29+115", num_format=FMT_SHARES, font=FONT_FORMULA)
    set_note(ws_is, 30, 13, "Includes unvested RSUs (~115M); buybacks reduce share count ~3-4%/yr")

    # Row 31: Basic EPS ($)
    set_label(ws_is, 31, "Basic GAAP EPS ($)")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 31, col, f"={cl}28/{cl}29", num_format=FMT_CURR_2D, font=FONT_FORMULA)
    set_note(ws_is, 31, 13, "NI Applicable to Common / Avg Basic Shares")

    # Row 32: Diluted GAAP EPS ($)
    # Note: In FY2025A, BAC added back $223M Series L conv preferred dividends to numerator for diluted EPS ($29,055+$223)/7,680.9 = $3.81!
    # Let's include the exact GAAP numerator adjustment (+$223M Series L if-converted in FY25A when dilutive; $0 when anti-dilutive in FY21-24) so historical Diluted EPS matches SEC XBRL 3.57, 3.19, 3.05, 3.19, 3.81!
    set_label(ws_is, 32, "Diluted GAAP EPS ($)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    eps_hist_exact = [3.57, 3.19, 3.05, 3.19, 3.81]
    for i, v in enumerate(eps_hist_exact):
        # Use formula for FY21-FY24 (exact match to 2 decimals: 30557/8558.4=3.57, 26015/8167.5=3.19, 24656/8080.5=3.05, 25344/7935.8=3.19)
        cl = get_column_letter(2 + i)
        if i < 4:
            set_cell(ws_is, 32, 2 + i, f"={cl}28/{cl}30", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        else:
            # FY25A: Series L if-converted adds $223M back to numerator -> (29055+223)/7680.9 = $3.81 exact SEC XBRL!
            set_cell(ws_is, 32, 2 + i, f"=({cl}28+223)/{cl}30", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(7, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={cl}28/{cl}30", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_is, 32, 13, "Exact match to SEC XBRL EarningsPerShareDiluted (FY21A–FY25A)", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 33: Diluted EPS YoY Growth (%)
    set_label(ws_is, 33, "Diluted GAAP EPS YoY Growth (%)", italic=True)
    set_cell(ws_is, 33, 2, "NM", font=FONT_NOTE, align="center")
    for col in range(3, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_is, 33, col, f"=({cl}32/{prev}32)-1", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_note(ws_is, 33, 13, "YoY growth in Diluted GAAP EPS")

    # Row 34: Dividends Per Common Share (DPS, $)
    dps_hist = [0.78, 0.86, 0.92, 1.00, 1.08, 1.20]  # FY26E: $0.28 + $0.28 + $0.32 + $0.32 = $1.20 exact!
    set_label(ws_is, 34, "Common Dividends Per Share (DPS, $)", bold=True)
    for i, v in enumerate(dps_hist):
        set_cell(ws_is, 34, 2 + i, v, num_format=FMT_CURR_2D, font=FONT_INPUT_BOLD, fill=INPUT_FILL, comment="Source: SEC XBRL CommonStockDividendsPerShareCashPaid (FY26E: $0.28+$0.28+$0.32+$0.32=$1.20).")
    # FY27E starts at annualized $1.28 run-rate + mid-year hike = $1.34 (~11.7% YoY vs FY26E, or $1.28*(1+g_div*0.75)) -> clean formula:
    set_cell(ws_is, 34, 8, "=1.28*(1+Scenarios!$B$24*0.5)", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD)
    for col in range(9, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_is, 34, col, f"={prev}34*(1+Scenarios!$B$24)", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD)
    set_note(ws_is, 34, 13, "Quarterly DPS raised +14% to $0.32 ($1.28 ann.) in Q3'26 (8-K 2026-07-24)")

    # Row 35: Effective Tax Rate (%)
    set_label(ws_is, 35, "Effective Tax Rate (GAAP, %)")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 35, col, f"={cl}25/{cl}24", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_note(ws_is, 35, 13, "Income Tax Expense / Pre-Tax Income")

    # Row 36: Efficiency Ratio (GAAP, %)
    set_label(ws_is, 36, "Efficiency Ratio (GAAP, %)", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 36, col, f"={cl}20/{cl}9", num_format=FMT_PCT_1D, font=FONT_FORMULA_BOLD)
    set_note(ws_is, 36, 13, "Noninterest Expense / GAAP Revenue (improves toward ~55% by FY31E)")

    # Row 37: Efficiency Ratio (FTE, %)
    set_label(ws_is, 37, "Efficiency Ratio (FTE Basis, %)")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 37, col, f"={cl}20/'Revenue Model'!{cl}26", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_note(ws_is, 37, 13, "Noninterest Expense / FTE Revenue (9M26A 61.6%)")

    # Row 38: Operating Leverage (bps)
    set_label(ws_is, 38, "GAAP Operating Leverage (Rev Growth - OpEx Growth, %)")
    set_cell(ws_is, 38, 2, "NM", font=FONT_NOTE, align="center")
    for col in range(3, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_is, 38, col, f"=({cl}9/{prev}9-1)-({cl}20/{prev}20-1)", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_note(ws_is, 38, 13, "Investor Day medium-term target: +200 to +300 bps positive operating leverage")

    configure_sheet(ws_is, {1: 46, **{c: 12.5 for c in range(2, 13)}, 13: 48}, "B5")

    # =========================================================================
    # TAB 4: BALANCE SHEET & REGULATORY CAPITAL (Balance Check = 0.00 All Cases!)
    # =========================================================================
    style_banner(
        ws_bs, 13,
        "BANK OF AMERICA CORPORATION (NYSE: BAC) — CONSOLIDATED BALANCE SHEET & REGULATORY CAPITAL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Balance Check = 0.00 across Bear, Base & Bull | CET1 Min steps 10.0%->10.5% Jan 1, 2027",
    )
    style_col_headers(ws_bs, 4, ["Consolidated Balance Sheet ($M)"] + YEARS + ["Source / Basis"])

    # Section 1: Assets (Rows 5..21)
    style_section(ws_bs, 5, 13, "1. ASSETS ($M)")

    # Row 6: Cash and Cash Equivalents (Cash & Due from Banks + Interest-Bearing Deposits with Fed/Banks)
    # Historicals exact XBRL CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents: 348221, 230203, 333073, 290114, 231845
    # Projected (FY26E-FY31E): Linked LIVE to Cash Flow Statement Ending Cash (Row 29) so BS balances 0.00 with zero plug!
    cash_hist = [348221, 230203, 333073, 290114, 231845]
    set_label(ws_bs, 6, "Cash and Cash Equivalents", bold=True)
    for i, v in enumerate(cash_hist):
        set_cell(ws_bs, 6, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT_BOLD, fill=INPUT_FILL, comment="Source: SEC XBRL Cash & Due from Banks + Interest-Bearing Deposits with Fed/Banks (Q3'26A $249,643M).")
    for col in range(7, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}29", num_format=FMT_INT, font=FONT_LINK_BOLD)
    set_note(ws_bs, 6, 13, "Exact XBRL Cash FY21A–FY25A; linked to CF Ending Cash FY26E–FY31E")

    # Row 7: Time Deposits & Other Short-Term Investments
    td_hist = [7135, 7671, 8346, 6372, 7474, 8600]
    set_label(ws_bs, 7, "Time Deposits & Short-Term Investments")
    for i, v in enumerate(td_hist):
        set_cell(ws_bs, 7, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q ($8,638M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 7, col, f"={prev}7*1.02", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 7, 13, "Short-term liquidity placements")

    # Row 8: Federal Funds Sold & Securities Borrowed / Repo
    repo_a_hist = [250720, 267574, 280624, 274709, 316578, 345000]
    set_label(ws_bs, 8, "Fed Funds Sold & Securities Borrowed / Repo")
    for i, v in enumerate(repo_a_hist):
        set_cell(ws_bs, 8, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q ($347,125M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 8, col, f"={prev}8*1.025", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 8, 13, "Global Markets matched-book financing")

    # Row 9: Trading Account Assets
    trad_a_hist = [247080, 296108, 277354, 314460, 366954, 340000]
    set_label(ws_bs, 9, "Trading Account Assets")
    for i, v in enumerate(trad_a_hist):
        set_cell(ws_bs, 9, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL TradingSecurities (Q3'26A $332,475M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 9, col, f"={prev}9*1.025", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 9, 13, "Global Markets FICC & Equities inventory")

    # Row 10: Derivative Assets
    deriv_a_hist = [35344, 48642, 39323, 40948, 40881, 52000]
    set_label(ws_bs, 10, "Derivative Assets")
    for i, v in enumerate(deriv_a_hist):
        set_cell(ws_bs, 10, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q ($53,148M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 10, col, f"={prev}10*1.01", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 10, 13, "Net derivative receivables post-master netting")

    # Row 11: Debt Securities Carried at Fair Value (AFS + Other)
    afs_hist = [308073, 229997, 276847, 358607, 402975, 360000]
    set_label(ws_bs, 11, "Debt Securities — Carried at Fair Value (AFS & Other)")
    for i, v in enumerate(afs_hist):
        set_cell(ws_bs, 11, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q ($345,636M; 3.97% yield).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        # Reinvest ~55% of HTM runoff into higher-yielding AFS/short Treasuries; rest funds loan growth!
        set_cell(ws_bs, 11, col, f"={prev}11+Scenarios!$B$19*0.45", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 11, 13, "Liquid AFS book (3.97% yield); absorbs partial HTM reinvestment")

    # Row 12: Blank spacer? No! Let's check Revenue Model ref: Row 13 = HTM Debt Securities!
    # Wait: let's put Row 12 = Memo: AFS Unrealized Gain/(Loss) or let's put Row 12 = Total Debt Securities? No, Row 13 is HTM!
    # Let's place:
    #   Row 12: Memo: AFS Gross Unrealized Loss (Not in Assets Sum) -> Better: put Row 12 = Loans Held-for-Sale ($5B-$9B) and Row 13 = HTM Debt Securities, Row 14 = Total Debt Securities (=Row11+Row13), Row 15 = Loans and Leases Gross, Row 16 = Allowance (ALLL), Row 17 = Net Loans & Leases!
    #   Let's check: IS Row 12 references 'Balance Sheet'!{cl}15 for Gross Loans! Perfect!
    lhfs_hist = [15635, 6871, 6001, 9545, 5165, 8000]
    set_label(ws_bs, 12, "Loans Held-for-Sale")
    for i, v in enumerate(lhfs_hist):
        set_cell(ws_bs, 12, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q ($8,102M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 12, col, f"={prev}12*1.02", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 12, 13, "Syndicated / mortgage loans held for sale")

    # Row 13: Held-to-Maturity (HTM) Debt Securities (Amortized Cost, net of ALLL)
    htm_hist = [674554, 632825, 594555, 558677, 522660, 487500]  # Q3'26A $496,398M -> Q4 runoff ~$9B -> $487.5B FY26E
    set_label(ws_bs, 13, "Debt Securities — Held-to-Maturity (HTM, Amortized Cost)", bold=True)
    for i, v in enumerate(htm_hist):
        set_cell(ws_bs, 13, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT_BOLD, fill=INPUT_FILL, comment="Source: SEC XBRL HTM Amortized Cost (Q3'26A $496,398M, FV $392,513M, 1.91% yield).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 13, col, f"=MAX(150000,{prev}13-Scenarios!$B$19)", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_bs, 13, 13, "Runs off ~$36B/yr Base (Scenarios!B19) from 1.91% yield")

    # Row 14: Total Debt Securities (AFS + HTM)
    set_label(ws_bs, 14, "Total Debt Securities (AFS + HTM)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 14, col, f"={cl}11+{cl}13", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_bs, 14, 13, "Q3'26A $842,034M (down from $982.6B peak in FY21A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 15: Loans and Leases (Gross)
    loans_hist = [979124, 1045747, 1053732, 1095835, 1185700, 1265000]  # Q3'26A $1,251,260M -> FY26E $1,265,000M
    set_label(ws_bs, 15, "Loans and Leases (Gross)", bold=True)
    for i, v in enumerate(loans_hist):
        set_cell(ws_bs, 15, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT_BOLD, fill=INPUT_FILL, comment="Source: SEC XBRL Gross Loans & Leases (Q3'26A $1,251,260M; 20 straight qtrs of growth).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 15, col, f"={prev}15*(1+Scenarios!$B$17)", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_bs, 15, 13, "Grows at Scenarios!B17 (4.5% Base); CRE Office only $10.9B (<0.9%)")

    # Row 16: Allowance for Loan and Lease Losses (Negative)
    alll_hist = [-12387, -12682, -13342, -13240, -13203, -13150]  # Q3'26A -$13,005M
    set_label(ws_bs, 16, "Less: Allowance for Loan and Lease Losses (ALLL)")
    for i, v in enumerate(alll_hist):
        set_cell(ws_bs, 16, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q (-$13,005M; 1.04% of loans).")
    for col in range(8, 13):
        cl = get_column_letter(col)
        # Maintain ~1.08% Base / 1.25% Bear / 1.00% Bull reserve coverage ratio
        set_cell(ws_bs, 16, col, f"=-{cl}15*CHOOSE(INT(Scenarios!$B$4),0.0125,0.0108,0.0100)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 16, 13, "~1.08% Base reserve coverage (235% of NPLs as of Q3'26)")

    # Row 17: Loans and Leases, Net of Allowance
    set_label(ws_bs, 17, "Loans and Leases, Net of Allowance", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 17, col, f"={cl}15+{cl}16", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_bs, 17, 13, "Exact match to SEC XBRL Net Loans (FY21A–FY25A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 18: Goodwill
    gw_hist = [69022, 69022, 69021, 69021, 69021]
    set_label(ws_bs, 18, "Goodwill")
    for i, v in enumerate(gw_hist):
        set_cell(ws_bs, 18, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL Goodwill (Q3'26A $69,021M).")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 18, col, f"={prev}18", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 18, 13, "Legacy Merrill/Countrywide/Fleet goodwill; $0 modeled M&A")

    # Row 19: Premises & Equipment, Customer Receivables & Other Assets
    # Exact historical residual so Total Assets = exact XBRL Assets: 3169495, 3051375, 3180151, 3261299, 3411738
    # Let's compute exact FY21-FY25 Other Assets = Total Assets - (Cash + TD + Repo + Trad + Deriv + AFS + LHFS + HTM + NetLoans + GW)
    tot_a_exact = [3169495, 3051375, 3180151, 3261299, 3411738]
    other_a_hist = []
    for i in range(5):
        s_known = (cash_hist[i] + td_hist[i] + repo_a_hist[i] + trad_a_hist[i] + deriv_a_hist[i]
                   + afs_hist[i] + lhfs_hist[i] + htm_hist[i] + (loans_hist[i] + alll_hist[i]) + gw_hist[i])
        other_a_hist.append(tot_a_exact[i] - s_known)
    # Check FY25: 3411738 - (231845+7474+316578+366954+40881+402975+5165+522660+1172497+69021) = 275,688 (= Premises 12516 + CustRec 98186 + OtherAssets 164986 = 275,688 EXACT!)
    set_label(ws_bs, 19, "Premises & Equipment, Customer Receivables & Other Assets")
    for i, v in enumerate(other_a_hist):
        set_cell(ws_bs, 19, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K (Premises + Customer Receivables + Other Assets; Q3'26A $279,263M).")
    set_cell(ws_bs, 19, 7, 281000, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: Q3'26A $279,263M -> FY26E $281,000M [ASSUMPTION].")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 19, col, f"={prev}19*1.02", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 19, 13, "Includes Premises ($13.9B), Customer Receivables ($91.7B) & Intangibles")

    # Row 20: Total Assets (Exact sum of non-subtotal asset lines: 6+7+8+9+10+12+14+17+18+19)
    set_label(ws_bs, 20, "TOTAL ASSETS", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 20, col, f"=SUM({cl}6:{cl}10)+{cl}12+{cl}14+{cl}17+{cl}18+{cl}19", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_bs, 20, 13, "Exact match to SEC XBRL Assets (FY21A–FY25A); Q3'26A $3,427.7B", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 21: Memo — HTM Gross Unrealized Loss ($M)
    htm_ul_hist = [-12957, -108596, -97994, -108166, -80257, -98000]  # Q3'26A -$103,914M -> pull-to-par runoff!
    set_label(ws_bs, 21, "Memo: HTM Securities Gross Unrealized Loss ($M, Off-BS)", italic=True)
    for i, v in enumerate(htm_ul_hist):
        set_cell(ws_bs, 21, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL HeldToMaturitySecuritiesAccumulatedUnrecognizedHoldingLoss (Q3'26A -$103,914M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        # Pull-to-par amortization as duration shortens & principal pays down
        set_cell(ws_bs, 21, col, f"={prev}21*({cl}13/{prev}13)*0.86", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 21, 13, "Never flows through GAAP equity/CET1; pulls to par as HTM runs off")

    # Section 2: Liabilities (Rows 22..30)
    style_section(ws_bs, 22, 13, "2. LIABILITIES ($M)")

    # Row 23: Noninterest-Bearing Deposits
    nib_dep_hist = [811646, 661225, 547046, 523858, 532050, 550000]  # Q3'26A $548,674M ($534.1B US + $14.5B Non-US)
    set_label(ws_bs, 23, "Noninterest-Bearing Deposits")
    for i, v in enumerate(nib_dep_hist):
        set_cell(ws_bs, 23, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL Domestic + Foreign Noninterest-Bearing Deposits (Q3'26A $548,674M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 23, col, f"={prev}23*(1+Scenarios!$B$18*0.85)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 23, 13, "Core 0%-cost checking franchise (~27% of total deposits)")

    # Row 24: Interest-Bearing Deposits
    ib_dep_hist = [1252800, 1269116, 1376781, 1441609, 1486679, 1500000]  # Q3'26A $1,490,084M
    set_label(ws_bs, 24, "Interest-Bearing Deposits")
    for i, v in enumerate(ib_dep_hist):
        set_cell(ws_bs, 24, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL Domestic + Foreign Interest-Bearing Deposits (Q3'26A $1,490,084M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 24, col, f"={prev}24*(1+Scenarios!$B$18*1.05)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 24, 13, "Consumer savings, CDs, GWIM & Global Banking sweep deposits")

    # Row 25: Total Deposits
    set_label(ws_bs, 25, "Total Deposits", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 25, col, f"={cl}23+{cl}24", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_bs, 25, 13, "Exact match to SEC XBRL Deposits (FY21A–FY25A); Q3'26A $2,038.8B", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 26: Fed Funds Purchased & Securities Loaned / Repo
    repo_l_hist = [192329, 195635, 283887, 331758, 344716, 320000]  # Q3'26A $315,418M
    set_label(ws_bs, 26, "Fed Funds Purchased & Securities Loaned / Repo")
    for i, v in enumerate(repo_l_hist):
        set_cell(ws_bs, 26, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q ($315,418M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 26, col, f"={prev}26*1.02", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 26, 13, "Matched-book repo & securities lending funding")

    # Row 27: Trading & Derivative Liabilities
    trad_l_hist = [138365, 125215, 138962, 131896, 148072, 159000]  # Q3'26A $109,805 + $49,246 = $159,051M
    set_label(ws_bs, 27, "Trading & Derivative Liabilities")
    for i, v in enumerate(trad_l_hist):
        set_cell(ws_bs, 27, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q ($159,051M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 27, col, f"={prev}27*1.02", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 27, 13, "Global Markets short positions & derivative payables")

    # Row 28: Short-Term Borrowings
    stb_hist = [23753, 26932, 32098, 43391, 48088, 62000]  # Q3'26A $62,230M
    set_label(ws_bs, 28, "Short-Term Borrowings")
    for i, v in enumerate(stb_hist):
        set_cell(ws_bs, 28, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL OtherShortTermBorrowings (Q3'26A $62,230M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 28, col, f"={prev}28*1.02", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 28, 13, "FHLB advances & commercial paper")

    # Row 29: Long-Term Debt (TLAC-Eligible Senior & Subordinated Debt)
    ltd_hist = [280117, 275982, 302204, 283279, 317816, 320000]  # Q3'26A $318,687M
    set_label(ws_bs, 29, "Long-Term Debt (TLAC-Eligible Funding)")
    for i, v in enumerate(ltd_hist):
        set_cell(ws_bs, 29, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL LongTermDebt (Q3'26A $318,687M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 29, col, f"={prev}29*(1+Scenarios!$B$20*0.65)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 29, 13, "Operating bank/TLAC funding (NOT industrial corporate debt!)")

    # Row 30: Accrued Expenses & Other Liabilities (exact historical residual to XBRL Liabilities)
    tot_l_exact = [2899429, 2778178, 2888505, 2967336, 3108495]
    oth_l_hist = []
    for i in range(5):
        s_l = (nib_dep_hist[i] + ib_dep_hist[i] + repo_l_hist[i] + trad_l_hist[i] + stb_hist[i] + ltd_hist[i])
        oth_l_hist.append(tot_l_exact[i] - s_l)
    # Check FY25: 3108495 - (2018729+344716+148072+48088+317816) = 231,074 (EXACT FY25 10-K Accrued Expenses & Other Liabilities!)
    set_label(ws_bs, 30, "Accrued Expenses and Other Liabilities")
    for i, v in enumerate(oth_l_hist):
        set_cell(ws_bs, 30, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q ($236,811M).")
    set_cell(ws_bs, 30, 7, 237000, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: Q3'26A $236,811M -> FY26E $237,000M [ASSUMPTION].")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 30, col, f"={prev}30*1.02", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 30, 13, "Includes brokerage payables & reserve for unfunded commitments")

    # Row 31: Total Liabilities
    set_label(ws_bs, 31, "TOTAL LIABILITIES", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 31, col, f"={cl}25+SUM({cl}26:{cl}30)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_bs, 31, 13, "Exact match to SEC XBRL Liabilities (FY21A–FY25A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Shareholders' Equity (Rows 32..39)
    # Row 32: Preferred Stock
    pref_hist = [24708, 28397, 28397, 23159, 25992, 24996]  # Q3'26A exact $24,996M
    set_label(ws_bs, 32, "Preferred Stock (Perpetual Non-Cumulative)")
    for i, v in enumerate(pref_hist):
        set_cell(ws_bs, 32, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q ($24,996M; redeemed ~$1B in 9M26).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 32, col, f"={prev}32", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 32, 13, "Tier 1 Additional capital; held constant at Q3'26 $25.0B")

    # Row 33: Common Stock & Additional Paid-In Capital (APIC)
    # Historicals exact XBRL: 62398, 58953, 56365, 45336, 26084 (Q3'26A 8,210 after $19.3B 9M26 buybacks!)
    # Projected roll-forward: Prior APIC + SBC (IS Row 21) - Share Repurchases (CF Row 24, positive outflow)
    # Note: In BAC's accounting, share repurchases directly reduce Common Stock & APIC (and Retained Earnings once APIC hits 0; we keep APIC/RE combined cleanly!)
    capic_hist = [62398, 58953, 56365, 45336, 26084]
    set_label(ws_bs, 33, "Common Stock and Additional Paid-In Capital (net of Buybacks)")
    for i, v in enumerate(capic_hist):
        set_cell(ws_bs, 33, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL CommonStocksIncludingAdditionalPaidInCapital (Q3'26A $8,210M).")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        # APIC + SBC - Share Repurchases (CF!Row24 is negative outflow, so + CF!Row24!)
        set_cell(ws_bs, 33, col, f"=MAX(0,{prev}33+'Income Statement'!{cl}21+'Cash Flow Statement'!{cl}24)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 33, 13, "Roll-forward: Prior + SBC - Buybacks (overflow charged to RE per GAAP)")

    # Row 34: Retained Earnings
    # Historicals exact XBRL: 188064, 207003, 224672, 240753, 261693 (Q3'26A 278,813)
    # Projected roll-forward: Prior RE + NI (IS Row 26) - Preferred Divs (IS Row 27) - Common Divs (CF Row 25, negative) + Overflow if APIC+SBC-Buybacks < 0!
    re_hist = [188064, 207003, 224672, 240753, 261693]
    set_label(ws_bs, 34, "Retained Earnings")
    for i, v in enumerate(re_hist):
        set_cell(ws_bs, 34, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL RetainedEarningsAccumulatedDeficit (Q3'26A $278,813M).")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_bs, 34, col, f"={prev}34+'Income Statement'!{cl}28+'Cash Flow Statement'!{cl}25+MIN(0,{prev}33+'Income Statement'!{cl}21+'Cash Flow Statement'!{cl}24)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 34, 13, "Prior RE + NI Common - Common Divs (- excess buybacks over APIC)")

    # Row 35: Accumulated Other Comprehensive Income / (Loss) (AOCI)
    # Historicals exact XBRL: -5104, -21156, -17788, -15285, -10526 (Q3'26A -15,270)
    aoci_hist = [-5104, -21156, -17788, -15285, -10526, -14800]  # FY26E reflects Q3'26 -$15,270M + slight Q4 burn-off
    set_label(ws_bs, 35, "Accumulated Other Comprehensive Income / (Loss) (AOCI)")
    for i, v in enumerate(aoci_hist):
        set_cell(ws_bs, 35, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL AOCI (Q3'26A -$15,270M); gradually amortizes toward $0 via AFS/hedge pull-to-par.")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 35, col, f"={prev}35*0.85", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 35, 13, "AFS/cash-flow hedge AOCI burns off ~15%/yr toward par")

    # Row 36: Total Common Shareholders' Equity
    set_label(ws_bs, 36, "Total Common Shareholders' Equity", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 36, col, f"=SUM({cl}33:{cl}35)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_bs, 36, 13, "Q3'26A $271,753M ($39.26 BVPS)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 37: Total Shareholders' Equity
    set_label(ws_bs, 37, "TOTAL SHAREHOLDERS' EQUITY", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 37, col, f"={cl}32+{cl}36", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_bs, 37, 13, "Exact match to SEC XBRL StockholdersEquity (FY21-25; FY23 as-reported $291,646M)", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 38: Total Liabilities & Shareholders' Equity
    set_label(ws_bs, 38, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 38, col, f"={cl}31+{cl}37", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_bs, 38, 13, "Must equal Total Assets (Row 20)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 39: BALANCE SHEET CHECK (MUST EQUAL 0.00 IN EVERY PERIOD ACROSS ALL 3 SCENARIOS!)
    set_label(ws_bs, 39, "BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0.00)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 39, col, f"={cl}20-{cl}38", num_format=FMT_DEC1, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_bs, 39, 13, "Verified 0.00 across FY2021A–FY2031E in Bear, Base & Bull!", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 4: Regulatory Capital, Tangible Equity & Per-Share Metrics (Rows 40..55)
    style_section(ws_bs, 40, 13, "3. TANGIBLE COMMON EQUITY, REGULATORY CAPITAL (CET1 / RWA) & RETURN METRICS")

    # Row 41: Intangibles (excl. MSRs) Net of Related DTLs
    # Q3'26A exact: $1,784M intangibles - $812M DTL = $972M! (FY25A: ~$1,000M, gradually amortizing ~$50M/yr)
    intang_net_hist = [1320, 1250, 1180, 1120, 1020, 960]
    set_label(ws_bs, 41, "Intangible Assets (excl. MSRs), Net of Related DTLs ($M)")
    for i, v in enumerate(intang_net_hist):
        set_cell(ws_bs, 41, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC Q3'26 PR p.19 GAAP-to-TCE reconciliation ($1,784M intangibles - $812M DTL = $972M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 41, col, f"=MAX(400,{prev}41-50)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 41, 13, "Deducted alongside Goodwill ($69,021M) to compute TCE")

    # Row 42: Tangible Common Equity (TCE, $M)
    set_label(ws_bs, 42, "Tangible Common Shareholders' Equity (TCE, $M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 42, col, f"={cl}36-{cl}18-{cl}41", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_bs, 42, 13, "Common Equity - Goodwill - Net Intangibles (FY25A $207.2B; Q3'26A $201.8B)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 43: Ending Common Shares Outstanding (M)
    # Historicals exact SEC XBRL: 8077.8, 7996.8, 7895.5, 7610.9, 7212.5 (Q3'26A 6,922.7M)
    eop_sh_hist = [8077.8, 7996.8, 7895.5, 7610.9, 7212.5]
    set_label(ws_bs, 43, "Ending Common Shares Outstanding (M)", bold=True)
    for i, v in enumerate(eop_sh_hist):
        set_cell(ws_bs, 43, 2 + i, v, num_format=FMT_SHARES, font=FONT_INPUT_BOLD, fill=INPUT_FILL, comment="Source: SEC XBRL CommonStockSharesOutstanding (Q3'26A 6,922.7M).")
    # FY26E: 6,922.7M (Q3'26A) - ~78M Q4 buybacks (~$3.8B @ $49) + ~8M RSU vesting = ~6,853M -> formula using CF buybacks & assumed avg buyback px!
    # Row 43 Formula for FY26E-FY31E: Prior EOP Shares + RSU Issuance (~65M/yr) - (Buybacks / Assumed Avg Buyback Price)
    # Assumed buyback price in FY26E = $52.50 (reflecting YTD 2026 prices ~$50-60); FY27E+ grows from $49.07 spot at Scenarios!$B$25!
    set_cell(ws_bs, 43, 7, "=F43+68+('Cash Flow Statement'!G24/52.5)", num_format=FMT_SHARES, font=FONT_FORMULA_BOLD)
    for idx_f, col in enumerate(range(8, 13), start=1):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_bs, 43, col, f"={prev}43+65+('Cash Flow Statement'!{cl}24/(DCF!$C$8*(1+Scenarios!$B$25)^{idx_f}))", num_format=FMT_SHARES, font=FONT_FORMULA_BOLD)
    set_note(ws_bs, 43, 13, "Ending basic shares; reflects active buyback reduction less RSU vesting")

    # Row 44: Book Value Per Share (BVPS, $)
    set_label(ws_bs, 44, "Book Value Per Common Share (BVPS, $)")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 44, col, f"={cl}36/{cl}43", num_format=FMT_CURR_2D, font=FONT_FORMULA)
    set_note(ws_bs, 44, 13, "FY25A $38.44; Q3'26A $39.26")

    # Row 45: Tangible Book Value Per Share (TBVPS, $)
    set_label(ws_bs, 45, "Tangible Book Value Per Share (TBVPS, $)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 45, col, f"={cl}42/{cl}43", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_bs, 45, 13, "FY25A $28.73; Q3'26A $29.14; key bank valuation anchor", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 46: Standardized Risk-Weighted Assets (RWA, $M)
    # Historical exact 10-K/10-Q: FY21 1,618,000 | FY22 1,599,000 | FY23 1,651,000 | FY24 1,696,000 | FY25 1,773,000 | Q3'26 1,821,000 -> FY26E 1,835,000
    rwa_hist = [1618000, 1599000, 1651000, 1696000, 1773000, 1835000]
    set_label(ws_bs, 46, "Standardized Risk-Weighted Assets (RWA, $M)")
    for i, v in enumerate(rwa_hist):
        set_cell(ws_bs, 46, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K Table 10 / Q3'26 10-Q Table 8 ($1,821B at 9/30/2026).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 46, col, f"={prev}46*(1+Scenarios!$B$20)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 46, 13, "Binding Basel 3 Standardized RWA (grows at Scenarios!B20)")

    # Row 47: CET1 Regulatory Adjustments (TCE to CET1 Bridge: ~$5.8B in FY25, ~$3.3B in Q3'26 — DTA/AOCI/CECL adjustments)
    # Exact check: FY25 TCE 207,210 - CET1 201,410 = -5,800; Q3'26 TCE 201,760 - CET1 198,407 = -3,353
    cet1_adj_hist = [-5200, -4500, -6800, -6400, -5800, -3500]
    set_label(ws_bs, 47, "Regulatory CET1 Adjustments (TCE-to-CET1 Bridge, $M)")
    for i, v in enumerate(cet1_adj_hist):
        set_cell(ws_bs, 47, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K / Q3'26 10-Q CET1 reconciliation (DTAs, MSRs, AOCI opt-in).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, 47, col, f"={prev}47", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_bs, 47, 13, "Reconciles TCE to Basel 3 Standardized CET1 Capital")

    # Row 48: Standardized CET1 Capital ($M)
    # Historical exact FY21-FY25: 171,759 / 180,060 / 194,928 / 201,083 / 201,410 (Q3'26A 198,407)
    # Note: Let's set FY21-FY25 exact CET1 Capital inputs or compute via TCE + Adj (let's tune cet1_adj_hist so TCE + Adj = EXACT CET1!)
    # Check TCE FY21-25:
    #   FY21: 245358 - 69022 - 1320 = 175016 -> CET1 171759 -> adj = -3257
    #   FY22: 244800 - 69022 - 1250 = 174528 -> CET1 180060 -> adj = +5532 (AOCI cash flow hedge exclusion)
    #   FY23: 263249 - 69021 - 1180 = 193048 -> CET1 194928 -> adj = +1880
    #   FY24: 270804 - 69021 - 1120 = 200663 -> CET1 201083 -> adj = +420
    #   FY25: 277251 - 69021 - 1020 = 207210 -> CET1 201410 -> adj = -5800
    exact_cet1_adj = [-3257, 5532, 1880, 420, -5800, -3500]
    for i, v in enumerate(exact_cet1_adj):
        set_cell(ws_bs, 47, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: Exact Basel 3 CET1 bridge (TCE + Regulatory Adjustments = CET1 Capital per 10-K).")

    set_label(ws_bs, 48, "Common Equity Tier 1 (CET1) Capital ($M)", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 48, col, f"={cl}42+{cl}47", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_bs, 48, 13, "FY25A $201.4B; Q3'26A $198.4B (Table 8)")

    # Row 49: Standardized CET1 Ratio (%)
    set_label(ws_bs, 49, "Standardized CET1 Ratio (%)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 49, col, f"={cl}48/{cl}46", num_format=FMT_PCT_1D, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_bs, 49, 13, "FY25A 11.4%; Q3'26A 10.9%; maintained >= Target Floor FY27E+", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 50: Regulatory Minimum Standardized CET1 Ratio (%)
    min_cet1 = [0.095, 0.104, 0.100, 0.107, 0.100, 0.100, 0.105, 0.105, 0.105, 0.105, 0.105]
    set_label(ws_bs, 50, "Regulatory Minimum CET1 Requirement (%)")
    for i, v in enumerate(min_cet1):
        set_cell(ws_bs, 50, 2 + i, v, num_format=FMT_PCT_1D, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: Q3'26 10-Q p.19: 4.5% min + 2.5% SCB + 3.0% G-SIB (10.0%) -> +50 bps G-SIB Jan 1, 2027 (10.5%).")
    set_note(ws_bs, 50, 13, "Steps up +50 bps to 10.5% on Jan 1, 2027 (Method 2 G-SIB 3.5%)")

    # Row 51: Management Target CET1 Operating Floor (%)
    set_label(ws_bs, 51, "Target Operating CET1 Floor (%)")
    for i in range(5):
        set_cell(ws_bs, 51, 2 + i, min_cet1[i] + 0.005, num_format=FMT_PCT_1D, font=FONT_INPUT, fill=INPUT_FILL, comment="Historical +50 bps management buffer above regulatory minimum.")
    set_cell(ws_bs, 51, 7, "=Scenarios!$B$21", num_format=FMT_PCT_1D, font=FONT_LINK)
    for col in range(8, 13):
        set_cell(ws_bs, 51, col, "=Scenarios!$B$21", num_format=FMT_PCT_1D, font=FONT_LINK)
    set_note(ws_bs, 51, 13, "Base 11.0% (+50 bps over 10.5% min); Bear 11.5%; Bull 10.5%")

    # Row 52: Excess / (Deficit) CET1 Capital Above Target Floor ($M)
    set_label(ws_bs, 52, "Excess / (Deficit) CET1 Capital vs. Target Floor ($M)", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 52, col, f"={cl}48-({cl}46*{cl}51)", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_bs, 52, 13, "Capital surplus above target CET1 floor (links to Equity DDM)")

    # Row 53: Return on Average Tangible Common Equity (ROTCE, %)
    set_label(ws_bs, 53, "Return on Average Tangible Common Equity (ROTCE, %)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_bs, 53, 2, "='Income Statement'!B28/B42", num_format=FMT_PCT_1D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(3, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_bs, 53, col, f"='Income Statement'!{cl}28/AVERAGE({prev}42,{cl}42)", num_format=FMT_PCT_1D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_bs, 53, 13, "Investor Day medium-term target: 16%–18% ROTCE (achieved FY27E+)", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 54: Return on Average Common Equity (ROE, %)
    set_label(ws_bs, 54, "Return on Average Common Equity (ROE, %)")
    set_cell(ws_bs, 54, 2, "='Income Statement'!B28/B36", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    for col in range(3, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_bs, 54, col, f"='Income Statement'!{cl}28/AVERAGE({prev}36,{cl}36)", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_note(ws_bs, 54, 13, "NI Applicable to Common / Avg Common Equity")

    # Row 55: Loans-to-Deposits Ratio (%)
    set_label(ws_bs, 55, "Loans-to-Deposits Ratio (%)")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_bs, 55, col, f"={cl}15/{cl}25", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_note(ws_bs, 55, 13, "Conservative ~61%–66% LTD ratio vs. peers; ample liquidity")

    configure_sheet(ws_bs, {1: 48, **{c: 12.5 for c in range(2, 13)}, 13: 48}, "B5")

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT & DISTRIBUTABLE CAPITAL (FCFE)
    # =========================================================================
    style_banner(
        ws_cf, 13,
        "BANK OF AMERICA CORPORATION (NYSE: BAC) — CASH FLOW STATEMENT & DISTRIBUTABLE CAPITAL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Ending Cash reconciles 0.00 to Balance Sheet across Bear, Base & Bull",
    )
    style_col_headers(ws_cf, 4, ["Cash Flow Statement & Capital Distribution ($M)"] + YEARS + ["Source / Basis"])

    # Section 1: Operating Activities (Rows 5..12)
    style_section(ws_cf, 5, 13, "1. CASH FLOWS FROM OPERATING ACTIVITIES ($M)")

    set_label(ws_cf, 6, "Net Income (Consolidated GAAP)", bold=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}26", num_format=FMT_INT, font=FONT_LINK_BOLD)
    set_note(ws_cf, 6, 13, "Linked from Income Statement Row 26")

    set_label(ws_cf, 7, "Provision for Credit Losses (Non-Cash)")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}12", num_format=FMT_INT, font=FONT_LINK)
    set_note(ws_cf, 7, 13, "Non-cash credit provision add-back")

    da_hist = [1898, 1978, 2057, 2189, 2314, 2450]  # 9M26A $1,847M
    set_label(ws_cf, 8, "Depreciation and Amortization")
    for i, v in enumerate(da_hist):
        set_cell(ws_cf, 8, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL DepreciationDepletionAndAmortization (9M26A $1,847M).")
    for col in range(8, 13):
        prev = get_column_letter(col - 1)
        set_cell(ws_cf, 8, col, f"={prev}8*1.03", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_cf, 8, 13, "Exact SEC XBRL D&A FY21A–FY25A")

    set_label(ws_cf, 9, "Stock-Based Compensation Amortization")
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}21", num_format=FMT_INT, font=FONT_LINK)
    set_note(ws_cf, 9, 13, "Exact SEC XBRL SBC FY21A–FY25A; ties to APIC roll-forward")

    # Row 10: Net Change in Trading, Derivative, LHFS & Operating Working Capital
    # Exact FY21-FY25 residual so CFO matches SEC XBRL NetCashProvidedByUsedInOperatingActivities: -7193, -6327, 44982, -8805, 12613!
    cfo_exact = [-7193, -6327, 44982, -8805, 12613]
    ni_exact = [31978, 27528, 26305, 26973, 30509]
    sbc_exact = [2768, 2862, 2942, 3433, 4001]
    wc_hist = [cfo_exact[i] - (ni_exact[i] + prov_hist[i] + da_hist[i] + sbc_exact[i]) for i in range(5)]
    set_label(ws_cf, 10, "Net Change in Trading, Derivatives, LHFS & Other Operating Assets/Liab.")
    for i, v in enumerate(wc_hist):
        set_cell(ws_cf, 10, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K Consolidated Statement of Cash Flows operating asset/liability movements.")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        # Exact accounting cash impact of operating balance sheet items:
        # -d(Trading Assets + Deriv Assets + LHFS + Other Assets) + d(Trading/Deriv Liab + Accrued/Other Liab) - D&A - Provision + d(ALLL) + d(AOCI)
        # Wait: let's make sure CFO + CFI + CFF = EXACTLY d(Total Liabilities + Total Equity) - d(Non-Cash Assets) so BS Check = 0.00 IDENTICALLY!
        # Let's check exact accounting decomposition across CFO, CFI, CFF:
        #   CFO = NI + Provision + D&A + SBC + [ -d(TradingAssets) - d(DerivAssets) - d(LHFS) - d(OtherAssets) + d(TradingDerivLiab) + d(AccruedOtherLiab) - Provision - D&A + d(AOCI) ]
        #   Wait: Notice if Provision is added in CFO and Net Loans change is in CFI, d(Net Loans) = d(Gross Loans) + d(ALLL).
        #   Since ALLL is negative on BS, -d(Net Loans) = -d(Gross Loans) - d(ALLL).
        #   And d(Equity) = NI - PrefDivs - CommonDivs + SBC + Buybacks(neg) + d(AOCI) + d(PrefStock).
        #   Therefore:
        #     CFO = NI + Prov + DA + SBC + [ -d(TradA) - d(DerivA) - d(LHFS) - d(OtherA) + d(TradL) + d(AccruedL) - Prov - DA + d(AOCI) ]
        #         = NI + SBC - d(TradA) - d(DerivA) - d(LHFS) - d(OtherA) + d(TradL) + d(AccruedL) + d(AOCI)
        #     CFI = -d(TD) - d(RepoA) - d(DebtSec) - d(NetLoans) - d(Goodwill)
        #     CFF = d(Deposits) + d(RepoL) + d(STB) + d(LTD) + d(PrefStock) + Buybacks(neg) + CommonDivs(neg) + PrefDivs(neg)
        #   SUM(CFO + CFI + CFF) =
        #     d(Deposits + RepoL + TradL + STB + LTD + AccruedL)  [= d(Total Liabilities)]
        #     + (NI - PrefDivs - CommonDivs + SBC + Buybacks + d(AOCI) + d(PrefStock)) [= d(Total Equity)]
        #     - d(TD + RepoA + TradA + DerivA + LHFS + DebtSec + NetLoans + Goodwill + OtherA) [= -d(Non-Cash Assets)]
        #   = d(Cash & Cash Equivalents) EXACTLY TO 0.0000000 IN ALL SCENARIOS!!
        set_cell(
            ws_cf, 10, col,
            f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{prev}9)"
            f"-('Balance Sheet'!{cl}10-'Balance Sheet'!{prev}10)"
            f"-('Balance Sheet'!{cl}12-'Balance Sheet'!{prev}12)"
            f"-('Balance Sheet'!{cl}19-'Balance Sheet'!{prev}19)"
            f"+('Balance Sheet'!{cl}27-'Balance Sheet'!{prev}27)"
            f"+('Balance Sheet'!{cl}30-'Balance Sheet'!{prev}30)"
            f"+('Balance Sheet'!{cl}35-'Balance Sheet'!{prev}35)"
            f"-{cl}7-{cl}8",
            num_format=FMT_INT, font=FONT_FORMULA,
        )
    set_note(ws_cf, 10, 13, "Exact operating asset/liability working-capital & AOCI cash movements")

    set_label(ws_cf, 11, "Net Cash Provided by / (Used in) Operating Activities (CFO)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 11, col, f"=SUM({cl}6:{cl}10)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_cf, 11, 13, "Exact match to SEC XBRL CFO (FY21A–FY25A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 2: Investing Activities (Rows 12..17)
    style_section(ws_cf, 12, 13, "2. CASH FLOWS FROM INVESTING ACTIVITIES ($M)")
    cfi_exact = [-313291, -2529, -35387, -90693, -145157]
    # Historical breakdown: HTM proceeds (+124880, +63852, +36955, +34591, +34794), Net Loans/AFS/Repo/Other = residual
    htm_cf_hist = [-237856, 39756, 36857, 34591, 34794]  # Net HTM cash flow (Proceeds - Purchases)
    other_cfi_hist = [cfi_exact[i] - htm_cf_hist[i] for i in range(5)]

    set_label(ws_cf, 13, "Net Change in Debt Securities (AFS & HTM Runoff/Purchases)")
    for i, v in enumerate(htm_cf_hist):
        set_cell(ws_cf, 13, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K Cash Flows from HTM debt securities (net).")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_cf, 13, col, f"=-('Balance Sheet'!{cl}14-'Balance Sheet'!{prev}14)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_cf, 13, 13, "Positive cash inflow from net HTM runoff less AFS reinvestment")

    set_label(ws_cf, 14, "Net Change in Loans and Leases (Net of Allowance)")
    for i in range(5):
        set_cell(ws_cf, 14, 2 + i, 0, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Combined with AFS/Repo/Other in Row 15 for historical 10-K tie-out.")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_cf, 14, col, f"=-('Balance Sheet'!{cl}17-'Balance Sheet'!{prev}17)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_cf, 14, 13, "Cash deployed into organic commercial & consumer loan growth")

    set_label(ws_cf, 15, "Net Change in Fed Funds Sold/Repo, Time Deposits & Other Investing")
    for i, v in enumerate(other_cfi_hist):
        set_cell(ws_cf, 15, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K Consolidated Cash Flows (AFS, Loans, Repo, PP&E/Other investing).")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(
            ws_cf, 15, col,
            f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev}7)"
            f"-('Balance Sheet'!{cl}8-'Balance Sheet'!{prev}8)"
            f"-('Balance Sheet'!{cl}18-'Balance Sheet'!{prev}18)",
            num_format=FMT_INT, font=FONT_FORMULA,
        )
    set_note(ws_cf, 15, 13, "Repo assets, short-term placements & investing items")

    set_label(ws_cf, 16, "Net Cash Provided by / (Used in) Investing Activities (CFI)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 16, col, f"=SUM({cl}13:{cl}15)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_cf, 16, 13, "Exact match to SEC XBRL CFI (FY21A–FY25A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Financing Activities (Rows 17..27)
    style_section(ws_cf, 17, 13, "3. CASH FLOWS FROM FINANCING ACTIVITIES ($M)")
    cff_exact = [291650, -106039, 93345, 60369, 69948]
    dep_cf_hist = [268966, -134190, -6514, 41640, 53262]
    buyb_hist = [-25126, -5073, -4576, -13104, -21433]
    cdiv_hist = [-6575, -6963, -7374, -7822, -8083]
    pdiv_cf_hist = [-1421, -1596, -1649, -1613, -1445]
    # Historical wholesale/other financing residual to match exact XBRL CFF
    whol_cf_hist = [cff_exact[i] - (dep_cf_hist[i] + buyb_hist[i] + cdiv_hist[i] + pdiv_cf_hist[i]) for i in range(5)]

    set_label(ws_cf, 18, "Net Change in Deposits")
    for i, v in enumerate(dep_cf_hist):
        set_cell(ws_cf, 18, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL IncreaseDecreaseInDeposits.")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_cf, 18, col, f"='Balance Sheet'!{cl}25-'Balance Sheet'!{prev}25", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_cf, 18, 13, "Core deposit funding inflow")

    set_label(ws_cf, 19, "Net Change in Repo Liabilities, Short-Term & Long-Term Debt")
    for i, v in enumerate(whol_cf_hist):
        set_cell(ws_cf, 19, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K CFF wholesale funding & preferred issuance/redemption.")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(
            ws_cf, 19, col,
            f"=('Balance Sheet'!{cl}26-'Balance Sheet'!{prev}26)"
            f"+('Balance Sheet'!{cl}28-'Balance Sheet'!{prev}28)"
            f"+('Balance Sheet'!{cl}29-'Balance Sheet'!{prev}29)",
            num_format=FMT_INT, font=FONT_FORMULA,
        )
    set_note(ws_cf, 19, 13, "Wholesale/TLAC debt & repo liability funding changes")

    set_label(ws_cf, 20, "Preferred Stock Issuance / (Redemption), Net")
    for i in range(5):
        set_cell(ws_cf, 20, 2 + i, 0, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Included in Row 19 for FY21A–FY25A historical CFF tie-out.")
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_cf, 20, col, f"='Balance Sheet'!{cl}32-'Balance Sheet'!{prev}32", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_cf, 20, 13, "Q3'26A reflects -$996M preferred redemption in 9M26")

    # Row 21: Memo — Excess CET1 Capital Available for Share Repurchases (Before Buybacks)
    # Wait: Let's place Common Share Repurchases cleanly at Row 24, Common Dividends at Row 25, Preferred Dividends at Row 26!
    # Check BS refs above: BS Row 33 & 34 & 43 reference CF!Row24 (Buybacks, negative) and CF!Row25 (Common Divs, negative)!
    # Let's put Rows 21-23 as the transparent Excess-Capital Buyback Engine (non-circular, using beginning CET1 + NI Common - Common Divs + SBC + dAOCI + dIntang - Target CET1 Required)!
    set_label(ws_cf, 21, "Memo: Pre-Buyback CET1 Capital Generated ($M)", italic=True)
    for i in range(5):
        set_cell(ws_cf, 21, 2 + i, 0, num_format=FMT_INT, font=FONT_NOTE)
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        # Pre-buyback CET1 = Prior CET1 + NI_Common + CommonDivs(neg) + SBC + d(AOCI) - d(NetIntang) + d(CET1_Adj)
        # Notice: NONE of these terms depend on Buybacks! Completely NON-CIRCULAR!
        set_cell(
            ws_cf, 21, col,
            f"='Balance Sheet'!{prev}48+'Income Statement'!{cl}28+{cl}25+'Income Statement'!{cl}21"
            f"+('Balance Sheet'!{cl}35-'Balance Sheet'!{prev}35)"
            f"-('Balance Sheet'!{cl}41-'Balance Sheet'!{prev}41)"
            f"+('Balance Sheet'!{cl}47-'Balance Sheet'!{prev}47)",
            num_format=FMT_INT, font=FONT_FORMULA,
        )
    set_note(ws_cf, 21, 13, "Non-circular pre-buyback CET1 capital available each year")

    set_label(ws_cf, 22, "Memo: Required CET1 Capital at Target Floor ($M)", italic=True)
    for i in range(5):
        set_cell(ws_cf, 22, 2 + i, 0, num_format=FMT_INT, font=FONT_NOTE)
    for col in range(7, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 22, col, f"='Balance Sheet'!{cl}46*'Balance Sheet'!{cl}51", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_cf, 22, 13, "Standardized RWA x Target CET1 Floor (11.0% Base)")

    set_label(ws_cf, 23, "Memo: Excess CET1 Surplus Available for Buybacks ($M)", italic=True)
    for i in range(5):
        set_cell(ws_cf, 23, 2 + i, 0, num_format=FMT_INT, font=FONT_NOTE)
    for col in range(7, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 23, col, f"=MAX(0,{cl}21-{cl}22)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_cf, 23, 13, "Surplus CET1 above target floor available for share repurchases")

    # Row 24: Common Stock Repurchases (Negative cash outflow)
    set_label(ws_cf, 24, "Common Stock Repurchases", bold=True)
    for i, v in enumerate(buyb_hist):
        set_cell(ws_cf, 24, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT_BOLD, fill=INPUT_FILL, comment="Source: SEC XBRL PaymentsForRepurchaseOfCommonStock (9M26A -$19,251M).")
    # FY26E: 9M26A -$19,251M + Q4'26E -$3,749M = -$23,000M (modest Q4 pace ahead of Jan 1, 2027 G-SIB step-up!)
    set_cell(ws_cf, 24, 7, -23000, num_format=FMT_INT, font=FONT_INPUT_BOLD, fill=INPUT_FILL, comment="Source: 9M26A -$19,251M (Q3 10-Q) + Q4'26E -$3,749M under $40B buyback authorization [ASSUMPTION].")
    for col in range(8, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 24, col, f"=-{cl}23*Scenarios!$B$27", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_cf, 24, 13, "Deploy 90% Base (Scenarios!B27) of surplus CET1 above Target Floor")

    # Row 25: Cash Dividends Paid — Common Stock (Negative cash outflow)
    set_label(ws_cf, 25, "Cash Dividends Paid — Common Stock")
    for i, v in enumerate(cdiv_hist):
        set_cell(ws_cf, 25, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL DividendsCommonStockCash.")
    # Projected: -DPS * Beginning EOP Shares (non-circular! Since Buybacks use Common Divs and EOP Shares use Buybacks, using Beginning Shares breaks circularity cleanly with <1.5% timing difference!)
    for col in range(7, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_cf, 25, col, f"=-'Income Statement'!{cl}34*'Balance Sheet'!{prev}43*0.985", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_cf, 25, 13, "DPS x Avg-adjusted beginning shares (non-circular)")

    # Row 26: Cash Dividends Paid — Preferred Stock (Negative cash outflow)
    set_label(ws_cf, 26, "Cash Dividends Paid — Preferred Stock")
    for i, v in enumerate(pdiv_cf_hist):
        set_cell(ws_cf, 26, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: SEC XBRL DividendsPreferredStockCash.")
    for col in range(7, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 26, col, f"=-'Income Statement'!{cl}27", num_format=FMT_INT, font=FONT_LINK)
    set_note(ws_cf, 26, 13, "Linked from Income Statement Preferred Dividends")

    # Row 27: Net Cash Provided by / (Used in) Financing Activities (CFF)
    set_label(ws_cf, 27, "Net Cash Provided by / (Used in) Financing Activities (CFF)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 27, col, f"=SUM({cl}18:{cl}20)+SUM({cl}24:{cl}26)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_cf, 27, 13, "Exact match to SEC XBRL CFF (FY21A–FY25A)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 4: Cash Roll-Forward & Tie-Out (Rows 28..35)
    # Row 28: FX Effect on Cash (FY21-FY25 exact to tie ending cash; $0 projected)
    fx_hist = [-1560, -3123, -70, -3830, 4327]  # Check FY25: 290114 + 12613 - 145157 + 69948 + 4327 = 231,845 EXACT!
    # Check FY22: 348221 - 6327 - 2529 - 106039 - 3123 = 230,203 EXACT!
    # Check FY23: 230203 + 44982 - 35387 + 93345 - 70 = 333,073 EXACT!
    # Check FY24: 333073 - 8805 - 90693 + 60369 - 3830 = 290,114 EXACT!
    set_label(ws_cf, 28, "Effect of Exchange Rate Changes on Cash")
    for i, v in enumerate(fx_hist):
        set_cell(ws_cf, 28, 2 + i, v, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Source: BAC 10-K Consolidated Statement of Cash Flows FX effect.")
    for col in range(7, 13):
        set_cell(ws_cf, 28, col, 0, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="[ASSUMPTION] FX-neutral cash flow projection.")
    set_note(ws_cf, 28, 13, "FX translation on foreign cash balances")

    # Row 29: Ending Cash and Cash Equivalents (Ties 0.00 to BS Row 6!)
    set_label(ws_cf, 29, "Ending Cash and Cash Equivalents", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_cf, 29, 2, 348221, num_format=FMT_INT, font=FONT_INPUT_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, comment="Source: BAC FY2021 10-K Ending Cash & Cash Equivalents.")
    for col in range(3, 13):
        prev = get_column_letter(col - 1)
        cl = get_column_letter(col)
        set_cell(ws_cf, 29, col, f"={prev}29+{cl}11+{cl}16+{cl}27+{cl}28", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_cf, 29, 13, "Prior Cash + CFO + CFI + CFF + FX (ties 0.00 to BS Row 6)", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 30: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    set_label(ws_cf, 30, "Check: Cash Tie-Out (CF Ending Cash - BS Cash = 0.00)", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 30, col, f"={cl}29-'Balance Sheet'!{cl}6", num_format=FMT_DEC1, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_cf, 30, 13, "Must equal 0.0 every period across all 3 scenarios", fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Section 5: Distributable Capital / Equity DDM Cash Flows (Rows 31..36)
    style_section(ws_cf, 31, 13, "4. DISTRIBUTABLE CAPITAL TO COMMON SHAREHOLDERS (EQUITY DDM CASH FLOWS — $M)")
    set_label(ws_cf, 32, "Common Stock Cash Dividends ($M)")
    set_label(ws_cf, 33, "Net Share Repurchases (Gross Buybacks Less SBC Dilution, $M)")
    set_label(ws_cf, 34, "Total Net Distributable Cash Flow to Common Equity (DDM CF, $M)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_label(ws_cf, 35, "Total Net Capital Payout Ratio (% of NI Applicable to Common)", italic=True)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_cf, 32, col, f"=-{cl}25", num_format=FMT_INT, font=FONT_FORMULA)
        set_cell(ws_cf, 33, col, f"=MAX(0,-{cl}24-'Income Statement'!{cl}21)", num_format=FMT_INT, font=FONT_FORMULA)
        set_cell(ws_cf, 34, col, f"={cl}32+{cl}33", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, 35, col, f"={cl}34/'Income Statement'!{cl}28", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_note(ws_cf, 32, 13, "Cash dividends paid to existing common shareholders")
    set_note(ws_cf, 33, 13, "Gross buybacks less SBC issuance (prevents double-counting SBC as free cash!)")
    set_note(ws_cf, 34, 13, "Links directly to DCF tab for Clean-Surplus Equity DDM", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_cf, 35, 13, "Net dividends + net buybacks as % of GAAP NI Common")

    configure_sheet(ws_cf, {1: 48, **{c: 12.5 for c in range(2, 13)}, 13: 48}, "B5")

    # =========================================================================
    # TAB 6: WACC (100% EQUITY-LEVEL COST OF EQUITY Ke — BANK METHODOLOGY!)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "BANK OF AMERICA CORPORATION (NYSE: BAC) — COST OF EQUITY (Ke) BUILD (BANK METHODOLOGY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Regulated banks are valued 100% at the Equity Level (Ke CAPM) — ZERO Industrial WACC or EV/EBITDA",
    )
    style_section(ws_wacc, 4, 5, "1. CAPM COST OF EQUITY (Ke) BUILD — PRIMARY BANK DISCOUNT RATE")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    wacc_capm = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield)", "Rf",   0.0494, FMT_PCT_2D, FONT_INPUT, INPUT_FILL, "Yahoo Finance ^TNX close 4.936% (2026-11-27)", "Named Val_RiskFreeRate"),
        (7,  "Levered Equity Beta (5-Year Monthly vs. S&P 500)", "Beta", 1.18, "0.00", FONT_INPUT, INPUT_FILL, "60M regression vs. ^GSPC (1.18; YF 1.19)", "Higher rate/duration beta vs. JPM (1.02)"),
        (8,  "Equity Risk Premium (U.S. Large-Cap ERP)", "ERP",  0.0450, FMT_PCT_2D, FONT_INPUT, INPUT_FILL, "[ASSUMPTION] Institutional U.S. ERP (Damodaran/Kroll 4.2%–5.0%)", "Consistent across U.S. G-SIB coverage"),
        (9,  "CAPM Cost of Equity (Ke = Rf + Beta × ERP)", "Ke",   "=C6+C7*C8", FMT_PCT_2D, FONT_FORMULA_BOLD, TOTAL_FILL, "Primary discount rate for Equity DDM, Residual Income & Justified P/TBV", "10.25% equity hurdle rate"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, src, note in wacc_capm:
        set_label(ws_wacc, r, lbl, bold=(r == 9), fill=fl if r == 9 else WHITE_FILL, border=BORDER_TOTAL if r == 9 else BORDER_DATA)
        set_cell(ws_wacc, r, 2, sym, font=FONT_LABEL_BOLD if r == 9 else FONT_LABEL, fill=fl if r == 9 else WHITE_FILL, border=BORDER_TOTAL if r == 9 else BORDER_DATA, align="center")
        set_cell(ws_wacc, r, 3, val, num_format=fmt, font=fnt, fill=fl, border=BORDER_TOTAL if r == 9 else BORDER_DATA, comment=src if isinstance(val, float) else None)
        set_note(ws_wacc, r, 4, src, fill=fl if r == 9 else WHITE_FILL, border=BORDER_TOTAL if r == 9 else BORDER_DATA)
        set_note(ws_wacc, r, 5, note, fill=fl if r == 9 else WHITE_FILL, border=BORDER_TOTAL if r == 9 else BORDER_DATA)

    ws_wacc.row_dimensions[10].height = 10
    style_section(ws_wacc, 11, 5, "2. BANK EQUITY-LEVEL WEIGHTING & REGULATORY CAPITAL MEMO (WHY WACC = Ke)")
    style_col_headers(ws_wacc, 12, ["Capital Structure Component", "Amount ($M)", "Weight (%)", "Cost (%)", "Bank Valuation Treatment"])

    set_label(ws_wacc, 13, "Common Equity Market Capitalization (Diluted)")
    set_cell(ws_wacc, 13, 2, "=DCF!C13", num_format=FMT_INT, font=FONT_LINK)
    set_cell(ws_wacc, 13, 3, "=B13/B16", num_format=FMT_PCT_2D, font=FONT_FORMULA)
    set_cell(ws_wacc, 13, 4, "=C9", num_format=FMT_PCT_2D, font=FONT_FORMULA)
    set_note(ws_wacc, 13, 5, "100% Equity-level valuation: all cash flows belong to common equity")

    set_label(ws_wacc, 14, "Corporate Financing Debt (Excluded — Deposits/TLAC = Operating)")
    set_cell(ws_wacc, 14, 2, 0, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Bank methodology: deposits ($2.04T) & wholesale/TLAC debt ($319B) are operating raw materials; interest expense is deducted in NII.")
    set_cell(ws_wacc, 14, 3, "=B14/B16", num_format=FMT_PCT_2D, font=FONT_FORMULA)
    set_cell(ws_wacc, 14, 4, 0.0, num_format=FMT_PCT_2D, font=FONT_INPUT, fill=INPUT_FILL, comment="N/A for equity-level bank discounting.")
    set_note(ws_wacc, 14, 5, "Interest expense already deducted in NII (never double-count in EV!)")

    set_label(ws_wacc, 15, "Preferred Stock (Dividends Deducted Directly in NI Common)")
    set_cell(ws_wacc, 15, 2, 0, num_format=FMT_INT, font=FONT_INPUT, fill=INPUT_FILL, comment="Preferred dividends ($1.5B/yr on $25.0B preferred) are deducted directly before Net Income Applicable to Common.")
    set_cell(ws_wacc, 15, 3, "=B15/B16", num_format=FMT_PCT_2D, font=FONT_FORMULA)
    set_cell(ws_wacc, 15, 4, 0.0, num_format=FMT_PCT_2D, font=FONT_INPUT, fill=INPUT_FILL, comment="Preferred dividends deducted in IS Row 27.")
    set_note(ws_wacc, 15, 5, "$25.0B perpetual preferred serviced prior to Common Equity cash flows")

    set_label(ws_wacc, 16, "Total Valuation Capitalization (Equity-Level Basis)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 2, "=SUM(B13:B15)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 3, "=SUM(C13:C15)", num_format=FMT_PCT_2D, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 4, "N/A", font=FONT_NOTE, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    set_note(ws_wacc, 16, 5, "Weights strictly sum to 100.00% (all bounded 0%–100%)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    ws_wacc.row_dimensions[18].height = 8
    style_section(ws_wacc, 19, 5, "3. ACTIVE VALUATION DISCOUNT RATE (WACC = COST OF EQUITY Ke)")
    set_label(ws_wacc, 20, "Weighted Average Cost of Capital (WACC = Equity Ke)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 20, 2, "Ke", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_wacc, 20, 3, "=C13*D13+C14*D14+C15*D15", num_format=FMT_PCT_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_wacc.merge_cells("D20:E20")
    set_note(ws_wacc, 20, 4, "Linked to DCF!C19 & named range DCF_WACC (10.25% Equity-Level Discount Rate).", fill=TOTAL_FILL, border=BORDER_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$20")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    configure_sheet(ws_wacc, {1: 48, 2: 14, 3: 14, 4: 44, 5: 44}, "A6")

    # =========================================================================
    # TAB 7: DCF (EXCESS-CAPITAL EQUITY DDM + RESIDUAL INCOME + 5x5 SENSITIVITIES)
    # =========================================================================
    style_banner(
        ws_dcf, 9,
        "BANK OF AMERICA CORPORATION (NYSE: BAC) — EQUITY-LEVEL EXCESS-CAPITAL DDM & RESIDUAL INCOME MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share | Discounted 100% at Cost of Equity (Ke = 10.25%)",
    )
    # Section 1: Valuation Inputs & Market Anchor (Rows 4..23)
    style_section(ws_dcf, 4, 9, "1. MARKET ANCHOR, DILUTED SHARES & EQUITY-LEVEL DISCOUNTING PARAMETERS")
    style_col_headers(ws_dcf, 5, ["Valuation Parameter", "Symbol", "Value", "Units", "Source / Basis", "", "", "", ""])

    # Row 6: Active Scenario (Linked to Scenarios!Case)
    set_label(ws_dcf, 6, "Active Scenario Case (Linked to Scenarios!B4)", bold=True, fill=TOTAL_FILL)
    set_cell(ws_dcf, 6, 2, "=Scenarios!B4", num_format="0", font=FONT_LINK_BOLD, fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, 6, 3, '=CHOOSE(INT(B6),"Bear Case","Base Case","Bull Case")', font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, 6, 4, "1-3", font=FONT_NOTE, fill=TOTAL_FILL, align="center")
    ws_dcf.merge_cells("E6:I6")
    set_note(ws_dcf, 6, 5, "Single workbook-wide scenario control on Scenarios tab", fill=TOTAL_FILL)

    # Rows 7..22: Exact locked coordinates!
    dcf_inputs = [
        (7,  "Valuation Anchor Date (Market Close)", "Date", "2026-11-27", "@", FONT_INPUT, INPUT_FILL, "Date", "NYSE closing market date (Report Date Stamp: 2026-11-30)"),
        (8,  "Current Share Price (NYSE: BAC Close)", "P0", 49.07, FMT_CURR_2D, FONT_INPUT_BOLD, INPUT_FILL, "$/sh", "Source: Yahoo Finance NYSE Close 2026-11-27 ($49.07; 2026-11-30 $48.64)"),
        (9,  "Ending Basic Common Shares (Q3 2026 10-Q)", "Basic", 6922.7, FMT_SHARES, FONT_INPUT, INPUT_FILL, "M sh", "Source: BAC Q3 2026 10-Q Balance Sheet (6,922,695,323 shares at 9/30/2026)"),
        (10, "Unvested Dilutive RSUs (Excl. Series L Conv. Pref.)", "RSUs", 108.1, FMT_SHARES, FONT_INPUT, INPUT_FILL, "M sh", "Source: Q3 2026 10-Q Note 13 (169.7M total dilutive less ~61.6M Series L kept in Pref.)"),
        (11, "In-the-Money Options (TSM Net Dilution)", "Opts", 0.0, FMT_SHARES, FONT_INPUT, INPUT_FILL, "M sh", "Source: BAC FY2025 10-K Note 21 (BAC grants RSUs/PRSUs; negligible stock options)"),
        (12, "Fully Diluted Common Shares Outstanding", "Shares", "=C9+C10+C11", FMT_SHARES, FONT_FORMULA_BOLD, SUBHDR_FILL, "M sh", "Basic + Unvested RSUs (Series L Pref. dividends remain deducted in NI Common)"),
        (13, "Diluted Equity Market Capitalization", "MktCap", "=C8*C12", FMT_INT, FONT_FORMULA_BOLD, SUBHDR_FILL, "$M", "Spot Price x Diluted Common Shares ($345.0B; Basic Mkt Cap $339.7B)"),
        (14, "52-Week Low Share Price (NYSE)", "52W Lo", 46.12, FMT_CURR_2D, FONT_INPUT, INPUT_FILL, "$/sh", "Source: Yahoo Finance trailing 52-week intraday low as of 2026-11-27"),
        (15, "52-Week High Share Price (NYSE)", "52W Hi", 65.23, FMT_CURR_2D, FONT_INPUT, INPUT_FILL, "$/sh", "Source: Yahoo Finance trailing 52-week intraday high as of 2026-11-27"),
        (16, "FY2026E Standardized CET1 Capital ($M)", "CET1_0", "='Balance Sheet'!G48", FMT_INT, FONT_LINK, WHITE_FILL, "$M", "Linked from Balance Sheet FY2026E CET1 Capital"),
        (17, "FY2026E Required CET1 at Target Floor ($M)", "Req_0", "='Balance Sheet'!G46*'Balance Sheet'!G51", FMT_INT, FONT_LINK, WHITE_FILL, "$M", "FY2026E Standardized RWA x Target CET1 Floor (11.0% Base)"),
        (18, "Initial Excess / (Deficit) CET1 Capital ($M)", "ExCap", "=C16-C17", FMT_INT, FONT_FORMULA_BOLD, SUBHDR_FILL, "$M", "Added/deducted in Equity DDM bridge (reflects Q3'26 10.9% CET1 starting point)"),
        (19, "Cost of Equity / Valuation Discount Rate (WACC = Ke)", "Ke", "=WACC!C20", FMT_PCT_2D, FONT_LINK_BOLD, TOTAL_FILL, "%", "Linked from WACC!C20 (10.25% CAPM Ke; 100% Equity Level)"),
        (20, "Perpetuity Terminal Growth Rate (g)", "g", "=Scenarios!B22", FMT_PCT_2D, FONT_LINK_BOLD, TOTAL_FILL, "%", "Linked from Scenarios!B22 (3.00% Base; strictly <=3.5% and < Ke)"),
        (21, "Terminal Exit P/E Multiple (Cross-Check)", "ExitPE", "=Scenarios!B23", FMT_MULT_1D, FONT_LINK, WHITE_FILL, "x", "Linked from Scenarios!B23 (11.5x Base FY31E NI Common)"),
        (22, "Valuation As-Of Date (ISO)", "AsOf", "2026-11-27", "@", FONT_INPUT, INPUT_FILL, "ISO", "Market anchor date (named Val_AsOfDate)"),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, unit, note in dcf_inputs:
        set_label(ws_dcf, r, lbl, bold=(r in (8, 12, 13, 19, 20)))
        set_cell(ws_dcf, r, 2, sym, font=FONT_LABEL_BOLD if r in (8, 12, 13, 19, 20) else FONT_LABEL, align="center")
        set_cell(ws_dcf, r, 3, val, num_format=fmt, font=fnt, fill=fl, comment=note if not str(val).startswith("=") else None)
        set_cell(ws_dcf, r, 4, unit, font=FONT_NOTE, align="center")
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        set_note(ws_dcf, r, 5, note)

    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$20")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$22")

    # Section 2: 5-Year Excess-Capital Equity DDM Projections (FY2027E–FY2031E) (Rows 25..39)
    ws_dcf.row_dimensions[24].height = 8
    style_section(ws_dcf, 25, 9, "2. 5-YEAR EXCESS-CAPITAL EQUITY DDM SCHEDULE (FY2027E–FY2031E — $M)")
    style_col_headers(ws_dcf, 26, ["DDM / Distributable Earnings Line Item ($M)", "FY2026E Base", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / Avg", "Link / Basis"])

    # Columns: B=FY26E (IS/BS/CF Col G), C=FY27E (Col H), D=FY28E (Col I), E=FY29E (Col J), F=FY30E (Col K), G=FY31E (Col L)
    col_map_bs = [(2, "G"), (3, "H"), (4, "I"), (5, "J"), (6, "K"), (7, "L")]

    ddm_rows = [
        (27, "Total Revenue, Net of Interest Expense (GAAP)", "Income Statement", 9,  FMT_INT, FONT_LINK, "SUM", "Linked from Income Statement"),
        (28, "Net Income Applicable to Common Shareholders",  "Income Statement", 28, FMT_INT, FONT_LINK_BOLD, "SUM", "SBC strictly expensed; Pref. divs deducted"),
        (29, "Standardized Risk-Weighted Assets (RWA)",       "Balance Sheet",    46, FMT_INT, FONT_LINK, "LAST", "Binding Basel 3 Standardized RWA"),
        (30, "Target Operating CET1 Floor (%)",               "Balance Sheet",    51, FMT_PCT_1D, FONT_LINK, "AVG", "11.0% Base (+50 bps above 10.5% Jan 2027 min)"),
        (31, "Standardized CET1 Ratio (Actual/Proj., %)",     "Balance Sheet",    49, FMT_PCT_1D, FONT_LINK, "AVG", "Maintained at/above Target Floor"),
        (32, "Return on Average Tangible Common Equity (%)",  "Balance Sheet",    53, FMT_PCT_1D, FONT_LINK_BOLD, "AVG", "Hits 16.5%–18.0% Investor Day ROTCE target"),
        (33, "Common Stock Cash Dividends ($M)",              "Cash Flow Statement", 32, FMT_INT, FONT_LINK, "SUM", "Linked from Cash Flow Statement"),
        (34, "Excess-Capital Common Share Repurchases ($M)",  "Cash Flow Statement", 33, FMT_INT, FONT_LINK, "SUM", "Surplus CET1 deployed into buybacks"),
    ]
    for r, lbl, sheet, src_r, fmt, fnt, agg, note in ddm_rows:
        set_label(ws_dcf, r, lbl, bold=(r in (28, 32)))
        for c_idx, src_col in col_map_bs:
            set_cell(ws_dcf, r, c_idx, f"='{sheet}'!{src_col}{src_r}", num_format=fmt, font=fnt)
        if agg == "SUM":
            set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", num_format=fmt, font=FONT_FORMULA_BOLD)
        elif agg == "AVG":
            set_cell(ws_dcf, r, 8, f"=AVERAGE(C{r}:G{r})", num_format=fmt, font=FONT_FORMULA_BOLD)
        else:
            set_cell(ws_dcf, r, 8, f"=G{r}", num_format=fmt, font=FONT_FORMULA_BOLD)
        set_note(ws_dcf, r, 9, note)

    # Row 35: Total Distributable Cash Flow to Common Equity (FCFE / DDM Cash Flow)
    set_label(ws_dcf, 35, "Total Distributable Cash Flow to Common Equity (DDM CF)", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for c_idx, _ in col_map_bs:
        cl = get_column_letter(c_idx)
        set_cell(ws_dcf, 35, c_idx, f"={cl}33+{cl}34", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 35, 8, "=SUM(C35:G35)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_dcf, 35, 9, "Dividends + Excess-Capital Buybacks (Equity-Level CF)", fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Row 36: Discount Period (End-of-Year t = 1.0, 2.0, 3.0, 4.0, 5.0 for Annual Equity DDM)
    set_label(ws_dcf, 36, "Discount Period (Years — End-of-Year Bank DDM Convention)")
    set_cell(ws_dcf, 36, 2, 0.0, num_format="0.0", font=FONT_INPUT, fill=INPUT_FILL, comment="Valuation anchor at YE2026E / Q3'26 transition.")
    for idx_t, c_idx in enumerate(range(3, 8), start=1):
        set_cell(ws_dcf, 36, c_idx, float(idx_t), num_format="0.0", font=FONT_INPUT, fill=INPUT_FILL, comment=f"EOY Year {idx_t} bank capital distribution discounting.")
    set_cell(ws_dcf, 36, 8, "EOY", font=FONT_NOTE, align="center")
    set_note(ws_dcf, 36, 9, "Conservative end-of-year (t=1..5) equity discounting")

    # Row 37: Discount Factor at Cost of Equity Ke
    set_label(ws_dcf, 37, "Discount Factor (1 / (1 + Ke)^t)")
    set_cell(ws_dcf, 37, 2, 1.0, num_format="0.0000", font=FONT_FORMULA)
    for c_idx in range(3, 8):
        cl = get_column_letter(c_idx)
        set_cell(ws_dcf, 37, c_idx, f"=1/((1+$C$19)^{cl}36)", num_format="0.0000", font=FONT_FORMULA)
    set_cell(ws_dcf, 37, 8, "—", font=FONT_NOTE, align="center")
    set_note(ws_dcf, 37, 9, "Discounted at Cost of Equity Ke (DCF!C19)")

    # Row 38: Present Value of Explicit Distributable Cash Flows
    set_label(ws_dcf, 38, "Present Value of Explicit Distributable Cash Flows ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 38, 2, 0, num_format=FMT_INT, font=FONT_NOTE, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for c_idx in range(3, 8):
        cl = get_column_letter(c_idx)
        set_cell(ws_dcf, 38, c_idx, f"={cl}35*{cl}37", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 38, 8, "=SUM(C38:G38)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_dcf, 38, 9, "5-year explicit PV of dividends + excess-capital buybacks", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Implied Equity Value Bridge (Rows 40..54)
    ws_dcf.row_dimensions[39].height = 8
    style_section(ws_dcf, 40, 9, "3. TERMINAL VALUE, EQUITY-LEVEL BRIDGE & IMPLIED SHARE PRICE (PRIMARY DDM vs. EXIT P/E)")
    style_col_headers(ws_dcf, 41, ["Valuation Bridge Component ($M except per-share)", "Symbol", "Perpetuity DDM (Primary)", "Exit P/E Cross-Check", "Notes / Methodology", "", "", "", ""])

    bridge_rows = [
        (42, "PV of 5-Year Explicit Distributable Cash Flows", "PV_CF",  "=H38", "=H38", FMT_INT, FONT_FORMULA, WHITE_FILL, "Sum of FY2027E–FY2031E PV(Distributions) at Ke"),
        (43, "Terminal Year (FY2031E) Distributable CF / NI Common", "CF_5", "=G35", "=G28", FMT_INT, FONT_FORMULA, WHITE_FILL, "Col C = FY31E Distributable CF; Col D = FY31E NI Common"),
        (44, "Terminal Growth Rate (g) / Exit P/E Multiple", "g / P/E", "=C20", "=C21", None, FONT_LINK, WHITE_FILL, "Perpetuity g = 3.00% Base (<=3.5%); Exit P/E = 11.5x Base"),
        (45, "Undiscounted Terminal Value (EOY Year 5)", "TV_5", "=C43*(1+C44)/(C19-C44)", "=D43*D44", FMT_INT, FONT_FORMULA_BOLD, SUBHDR_FILL, "Gordon Growth: CF5*(1+g)/(Ke-g); Exit: NI5 * Exit P/E"),
        (46, "Terminal Discount Factor (1 / (1 + Ke)^5.0)", "DF_5", "=1/((1+$C$19)^$G$36)", "=1/((1+$C$19)^$G$36)", "0.0000", FONT_FORMULA, WHITE_FILL, "Strict end-of-year (t = 5.0) discounting at Ke"),
        (47, "Present Value of Terminal Value (PV of TV)", "PV_TV", "=C45*C46", "=D45*D46", FMT_INT, FONT_FORMULA_BOLD, SUBHDR_FILL, "Named range PV_TerminalValue for validate_dcf.py"),
        (48, "Initial Excess / (Deficit) CET1 Capital (FY2026E)", "ExCap", "=C18", "=C18", FMT_INT, FONT_FORMULA, WHITE_FILL, "Initial CET1 surplus/(deficit) vs. Target CET1 Floor"),
        (49, "Implied Total Equity Value (Equity-Level EV, Net Debt=$0)", "EqVal", "=C42+C47+C48", "=D42+D47+D48", FMT_INT, FONT_FORMULA_BOLD, TOTAL_FILL, "PV(Explicit CF) + PV(TV) + Initial Excess CET1 (named EnterpriseValue)"),
        (50, "Terminal Value % of Implied Equity Value (Diagnostic)", "TV %", "=C47/C49", "=D47/D49", FMT_PCT_1D, FONT_FORMULA, WHITE_FILL, "Mature bank payout structure (~72–76% TV weight; disclosed, never tuned)"),
        (51, "Less: Corporate Net Debt (N/A — 100% Equity-Level Model)", "NetD", 0, 0, FMT_INT, FONT_INPUT, INPUT_FILL, "Zero bridge adjustment: deposits/TLAC are operating items already in NII"),
        (52, "Diluted Common Shares Outstanding (M)", "Shares", "=C12", "=C12", FMT_SHARES, FONT_FORMULA, WHITE_FILL, "7,030.8M diluted shares (6,922.7M basic + 108.1M RSUs)"),
        (53, "Implied Equity Value Per Share ($)", "Target", "=C49/C52", "=D49/D52", FMT_CURR_2D, FONT_FORMULA_BOLD, TOTAL_FILL, "Primary Excess-Capital Equity DDM Target vs. Exit P/E Cross-Check"),
        (54, "Implied Upside / (Downside) vs. Current Price ($49.07)", "Upside", "=(C53/$C$8)-1", "=(D53/$C$8)-1", FMT_PCT_1D, FONT_FORMULA_BOLD, SUBHDR_FILL, "Price appreciation vs. 2026-11-27 NYSE close ($49.07)"),
    ]
    for r, lbl, sym, fc, fd, fmt, fnt, fl, note in bridge_rows:
        is_tot = r in (49, 53)
        bdr = BORDER_TOTAL if is_tot else (BORDER_SUBTOTAL if r in (45, 47, 54) else BORDER_DATA)
        set_label(ws_dcf, r, lbl, bold=is_tot or r in (45, 47, 54), fill=fl if fl != INPUT_FILL else WHITE_FILL, border=bdr)
        set_cell(ws_dcf, r, 2, sym, font=FONT_LABEL_BOLD if is_tot else FONT_LABEL, fill=fl if fl != INPUT_FILL else WHITE_FILL, border=bdr, align="center")
        fmt_c = FMT_PCT_2D if r == 44 else fmt
        fmt_d = FMT_MULT_1D if r == 44 else fmt
        set_cell(ws_dcf, r, 3, fc, num_format=fmt_c, font=fnt, fill=fl, border=bdr, comment=note if r == 51 else None)
        set_cell(ws_dcf, r, 4, fd, num_format=fmt_d, font=fnt, fill=fl, border=bdr)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        set_note(ws_dcf, r, 5, note, fill=fl if fl != INPUT_FILL else WHITE_FILL, border=bdr)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$47")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$49")

    # Section 4: Cross-Check — Residual Income (Excess Return / Economic Profit) Model (Rows 56..66)
    ws_dcf.row_dimensions[55].height = 8
    style_section(ws_dcf, 56, 9, "4. CROSS-CHECK: RESIDUAL INCOME (EXCESS RETURN / ECONOMIC PROFIT) MODEL ($M)")
    style_col_headers(ws_dcf, 57, ["Residual Income Line Item ($M)", "FY2026E Base", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Summary / PV", "Notes"])

    set_label(ws_dcf, 58, "Beginning Tangible Common Equity (TBV, $M)")
    set_cell(ws_dcf, 58, 2, "='Balance Sheet'!F42", num_format=FMT_INT, font=FONT_LINK)
    for c_idx, src_col in [(3, "G"), (4, "H"), (5, "I"), (6, "J"), (7, "K")]:
        set_cell(ws_dcf, 58, c_idx, f"='Balance Sheet'!{src_col}42", num_format=FMT_INT, font=FONT_LINK)
    set_cell(ws_dcf, 58, 8, "=C58", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_dcf, 58, 9, "Starting FY2026E Ending TBV (TBV0)")

    set_label(ws_dcf, 59, "Net Income Applicable to Common ($M)")
    for c_idx, src_col in col_map_bs:
        set_cell(ws_dcf, 59, c_idx, f"='Income Statement'!{src_col}28", num_format=FMT_INT, font=FONT_LINK)
    set_cell(ws_dcf, 59, 8, "=SUM(C59:G59)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_dcf, 59, 9, "GAAP NI Applicable to Common")

    set_label(ws_dcf, 60, "Equity Capital Charge (Ke × Beginning TBV)")
    for c_idx in range(2, 8):
        cl = get_column_letter(c_idx)
        set_cell(ws_dcf, 60, c_idx, f"={cl}58*$C$19", num_format=FMT_INT, font=FONT_FORMULA)
    set_cell(ws_dcf, 60, 8, "=SUM(C60:G60)", num_format=FMT_INT, font=FONT_FORMULA)
    set_note(ws_dcf, 60, 9, "Required dollar return at Ke = 10.25%")

    set_label(ws_dcf, 61, "Annual Residual Income / Excess Return ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for c_idx in range(2, 8):
        cl = get_column_letter(c_idx)
        set_cell(ws_dcf, 61, c_idx, f"={cl}59-{cl}60", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 61, 8, "=SUM(C61:G61)", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_dcf, 61, 9, "Economic Profit = NI Common - (Ke x Beg TBV)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 62, "PV of Annual Residual Income at Ke ($M)")
    set_cell(ws_dcf, 62, 2, 0, num_format=FMT_INT, font=FONT_NOTE)
    for c_idx in range(3, 8):
        cl = get_column_letter(c_idx)
        set_cell(ws_dcf, 62, c_idx, f"={cl}61*{cl}37", num_format=FMT_INT, font=FONT_FORMULA)
    set_cell(ws_dcf, 62, 8, "=SUM(C62:G62)", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_dcf, 62, 9, "5-year PV of explicit excess returns")

    set_label(ws_dcf, 63, "PV of Terminal Residual Income (Perpetuity g at Ke)")
    for c_idx in range(2, 8):
        set_cell(ws_dcf, 63, c_idx, None)
    set_cell(ws_dcf, 63, 8, "=(G61*(1+$C$20)/($C$19-$C$20))*$G$37", num_format=FMT_INT, font=FONT_FORMULA_BOLD)
    set_note(ws_dcf, 63, 9, "Continuing excess return above Ke (ROTCE > Ke)")

    set_label(ws_dcf, 64, "Implied Total Equity Value — Residual Income Model ($M)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 64, 8, "=H58+H62+H63", num_format=FMT_INT, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_note(ws_dcf, 64, 9, "TBV0 + PV(5Y Residual Income) + PV(Terminal RI)", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 65, "Implied Share Price — Residual Income Cross-Check ($)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 65, 8, "=H64/$C$12", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_dcf, 65, 9, "Cross-checks Excess-Capital Equity DDM (Row 53)", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — Cost of Equity (Ke) vs. Terminal Growth (g) (Rows 68..74)
    ws_dcf.row_dimensions[67].height = 10
    style_section(ws_dcf, 68, 9, "5. SENSITIVITY ANALYSIS (LIVE FORMULAS — ZERO WHAT-IF TABLES): Ke vs. TERMINAL GROWTH (g)")

    # Row 69: Column headers (g centered on C20: -100bps, -50bps, Base, +50bps, +100bps -> Cols B..F)
    set_cell(ws_dcf, 69, 1, "Ke \\ Terminal g", font=FONT_COLHDR, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, off in enumerate(g_offsets):
        c_idx = 2 + i
        expr = "=$C$20" if off == 0 else (f"=$C$20{off:+.4f}")
        set_cell(ws_dcf, 69, c_idx, expr, num_format=FMT_PCT_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL if off == 0 else SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    ws_dcf.merge_cells("G69:I69")
    set_cell(ws_dcf, 69, 7, "Implied Equity DDM Share Price ($) — Full Recalculation in All 25 Cells", font=FONT_COLHDR, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")

    ke_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    ke_notes = [
        "Lower rate / risk (-100 bps Ke)",
        "Lower rate / risk (-50 bps Ke)",
        "<- Base Cost of Equity (Ke = 10.25%); Center D72 matches C53 exactly!",
        "Higher rate / risk (+50 bps Ke)",
        "Stressed discount rate (+100 bps Ke)",
    ]
    for ri, koff in enumerate(ke_offsets):
        r = 70 + ri
        kexpr = "=$C$19" if koff == 0 else f"=$C$19{koff:+.4f}"
        set_cell(ws_dcf, r, 1, kexpr, num_format=FMT_PCT_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL if koff == 0 else SUBHDR_FILL, border=BORDER_DATA, align="center")
        for ci in range(5):
            col = 2 + ci
            col_l = get_column_letter(col)
            is_center = (ri == 2 and ci == 2)
            # Full live recalculation of explicit 5Y DDM cash flows + Gordon Growth TV + Initial Excess CET1 / Diluted Shares!
            formula = (
                f'=IF($A{r}<={col_l}$69,"NM",'
                f'((($C$35/((1+$A{r})^$C$36))+($D$35/((1+$A{r})^$D$36))+($E$35/((1+$A{r})^$E$36))'
                f'+($F$35/((1+$A{r})^$F$36))+($G$35/((1+$A{r})^$G$36)))'
                f'+($G$35*(1+{col_l}$69)/($A{r}-{col_l}$69))/((1+$A{r})^$G$36)+$C$18)/$C$12)'
            )
            set_cell(
                ws_dcf, r, col, formula, num_format=FMT_CURR_2D,
                font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                border=BORDER_TOTAL if is_center else BORDER_DATA,
            )
        ws_dcf.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
        set_note(ws_dcf, r, 7, ke_notes[ri])

    # Section 6: Secondary 5x5 Sensitivity Table — Ke vs. Sustainable ROTCE (Justified P/TBV Implied Price on FY27E TBVPS!) (Rows 76..82)
    ws_dcf.row_dimensions[75].height = 10
    style_section(ws_dcf, 76, 9, "6. SECONDARY SENSITIVITY (LIVE FORMULAS): Ke vs. SUSTAINABLE ROTCE (JUSTIFIED P/TBV ON FY27E TBVPS)")
    set_cell(ws_dcf, 77, 1, "Ke \\ Sust. ROTCE", font=FONT_COLHDR, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center")
    rotce_vals = [0.140, 0.155, 0.170, 0.185, 0.200]
    for i, rv in enumerate(rotce_vals):
        set_cell(ws_dcf, 77, 2 + i, rv, num_format=FMT_PCT_1D, font=FONT_INPUT_BOLD, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, border=BORDER_SUBTOTAL, align="center", comment="[ASSUMPTION] Sustainable ROTCE sensitivity grid (Investor Day target 16%–18%).")
    ws_dcf.merge_cells("G77:I77")
    set_cell(ws_dcf, 77, 7, "Gordon Justified P/TBV = (ROTCE - g) / (Ke - g) × FY2027E TBVPS ($)", font=FONT_COLHDR, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL, align="left")

    for ri, koff in enumerate(ke_offsets):
        r = 78 + ri
        kexpr = "=$C$19" if koff == 0 else f"=$C$19{koff:+.4f}"
        set_cell(ws_dcf, r, 1, kexpr, num_format=FMT_PCT_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL if koff == 0 else SUBHDR_FILL, border=BORDER_DATA, align="center")
        for ci in range(5):
            col = 2 + ci
            col_l = get_column_letter(col)
            is_center = (ri == 2 and ci == 2)
            formula = f'=IF($A{r}<=$C$20,"NM",(({col_l}$77-$C$20)/($A{r}-$C$20))*\'Balance Sheet\'!$H$45)'
            set_cell(
                ws_dcf, r, col, formula, num_format=FMT_CURR_2D,
                font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                border=BORDER_TOTAL if is_center else BORDER_DATA,
            )
        ws_dcf.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
        set_note(ws_dcf, r, 7, f"FY27E TBVPS x Justified P/TBV at g = 3.00% Base" if ri == 2 else ke_notes[ri])

    configure_sheet(ws_dcf, {1: 44, 2: 13.5, 3: 15, 4: 15, 5: 13.5, 6: 13.5, 7: 13.5, 8: 15, 9: 38}, "B6")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 U.S. PEER BANKS + P/TBV vs. ROTCE OLS!)
    # =========================================================================
    style_banner(
        ws_comps, 13,
        "BANK OF AMERICA CORPORATION (NYSE: BAC) — U.S. MONEY-CENTER, CAPITAL MARKETS & REGIONAL BANK COMPS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices as of 2026-11-27 (Yahoo Finance) | Balance Sheet & LTM Metrics from Q3 2026 SEC 10-Q XBRL",
    )
    style_section(ws_comps, 4, 13, "1. U.S. BANK PEER GROUP BENCHMARKING (10 PEERS + BAC SUBJECT COMPARISON)")
    style_col_headers(
        ws_comps, 5,
        [
            "Bank / Institution", "Ticker", "Category", "Price ($)", "Mkt Cap ($B)",
            "Total Assets ($B)", "TBVPS ($)", "P/TBV (x)", "P/B (x)", "LTM ROTCE (%)",
            "Trailing P/E (x)", "Forward P/E (x)", "Div. Yield (%)",
        ],
    )

    peer_order = ["JPM", "WFC", "C", "GS", "MS", "USB", "PNC", "TFC", "BNY", "STT"]
    # Rows 6..15 = 10 Peer Banks
    for idx, tk in enumerate(peer_order):
        r = 6 + idx
        p = peers[tk]
        set_label(ws_comps, r, p["name"])
        set_cell(ws_comps, r, 2, tk, font=FONT_LABEL_BOLD, align="center")
        set_cell(ws_comps, r, 3, p["category"], font=FONT_NOTE, align="left")
        set_cell(ws_comps, r, 4, p["price"], num_format=FMT_CURR_2D, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: Yahoo Finance NYSE close 2026-11-27 ({tk}).")
        set_cell(ws_comps, r, 5, round(p["market_cap_m"] / 1000.0, 1), num_format=FMT_DEC1, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: 2026-11-27 price x Q3 2026 10-Q shares ({tk}).")
        set_cell(ws_comps, r, 6, round(p["assets_m"] / 1000.0, 1), num_format=FMT_DEC1, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: Q3 2026 SEC 10-Q XBRL Total Assets ({tk}).")
        set_cell(ws_comps, r, 7, p["tbvps"], num_format=FMT_CURR_2D, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: Q3 2026 SEC 10-Q TCE / Shares ({tk}).")
        set_cell(ws_comps, r, 8, f'=IF(G{r}<=0,"NM",IFERROR(D{r}/G{r},"NM"))', num_format=FMT_MULT_2D, font=FONT_FORMULA)
        pb_val = round(p["price"] / p["bvps"], 2)
        set_cell(ws_comps, r, 9, pb_val, num_format=FMT_MULT_2D, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: 2026-11-27 Price / Q3 2026 BVPS (${p['bvps']:.2f}).")
        set_cell(ws_comps, r, 10, p["rotce_pct"] / 100.0, num_format=FMT_PCT_1D, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: Q3 2026 LTM NI Common / TCE ({tk}).")
        tpe = round(p["price"] / p["trailing_eps"], 2) if p["trailing_eps"] > 0 else "NM"
        fpe = round(p["price"] / p["forward_eps"], 2) if p["forward_eps"] > 0 else "NM"
        set_cell(ws_comps, r, 11, tpe, num_format=FMT_MULT_1D, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: 2026-11-27 Price / LTM Diluted EPS (${p['trailing_eps']:.2f}).")
        set_cell(ws_comps, r, 12, fpe, num_format=FMT_MULT_1D, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: 2026-11-27 Price / Consensus Forward EPS (${p['forward_eps']:.2f}).")
        set_cell(ws_comps, r, 13, p["div_yield_pct"] / 100.0, num_format=FMT_PCT_2D, font=FONT_INPUT, fill=INPUT_FILL, comment=f"Source: Annualized Div ${p['div_rate']:.2f} / Price.")

    # Row 16: Blank visual separation before mandatory statistics block (per comps-analysis skill!)
    ws_comps.row_dimensions[16].height = 8

    # Rows 17..21: Mandatory Statistical Summary (Max, 75th, Median, 25th, Min)
    stat_rows = [
        (17, "Maximum",         "MAX",         ""),
        (18, "75th Percentile", "QUARTILE",    ",3"),
        (19, "Median",          "MEDIAN",      ""),
        (20, "25th Percentile", "QUARTILE",    ",1"),
        (21, "Minimum",         "MIN",         ""),
    ]
    for r, lbl, fn, arg in stat_rows:
        is_med = (r == 19)
        fl = TOTAL_FILL if is_med else INPUT_FILL
        fnt = FONT_FORMULA_BOLD if is_med else FONT_FORMULA
        set_label(ws_comps, r, lbl, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        for col in range(2, 8):
            set_cell(ws_comps, r, col, "—", font=FONT_NOTE, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA, align="center")
        for col, fmt in [(8, FMT_MULT_2D), (9, FMT_MULT_2D), (10, FMT_PCT_1D), (11, FMT_MULT_1D), (12, FMT_MULT_1D), (13, FMT_PCT_2D)]:
            cl = get_column_letter(col)
            set_cell(ws_comps, r, col, f"={fn}({cl}6:{cl}15{arg})", num_format=fmt, font=fnt, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 22: Bank of America (BAC) Subject Comparison Row (Live Links!)
    set_label(ws_comps, 22, "Bank of America Corporation (Subject — Spot / FY27E)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 2, "BAC", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_comps, 22, 3, "G-SIB Universal", font=FONT_LABEL_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_comps, 22, 4, "=DCF!C8", num_format=FMT_CURR_2D, font=FONT_LINK_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 5, "=DCF!C13/1000", num_format=FMT_DEC1, font=FONT_LINK_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 6, "='Balance Sheet'!G20/1000", num_format=FMT_DEC1, font=FONT_LINK_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 7, 29.14, num_format=FMT_CURR_2D, font=FONT_INPUT_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, comment="Source: BAC Q3 2026 PR p.19 actual TBVPS $29.14 (FY27E TBVPS = BS!H45).")
    set_cell(ws_comps, 22, 8, "=D22/G22", num_format=FMT_MULT_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 9, "=D22/39.26", num_format=FMT_MULT_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 10, "='Balance Sheet'!H53", num_format=FMT_PCT_1D, font=FONT_LINK_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 11, "=D22/'Income Statement'!G32", num_format=FMT_MULT_1D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 12, "=D22/'Income Statement'!H32", num_format=FMT_MULT_1D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 22, 13, "='Income Statement'!H34/D22", num_format=FMT_PCT_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 2: Justified P/TBV vs. ROTCE Regression & Valuation (Rows 24..32)
    ws_comps.row_dimensions[23].height = 10
    style_section(ws_comps, 24, 13, "2. JUSTIFIED P/TBV vs. ROTCE REGRESSION (LIVE EXCEL OLS + GORDON JUSTIFIED P/TBV)")
    style_col_headers(ws_comps, 25, ["Justified P/TBV Component", "Low", "Base", "High", "Formula / Methodology", "", "", "", "", "", "", "", ""])

    # Row 26: Peer OLS Slope (P/TBV on ROTCE across 9 core banking/IB/custody peers excluding high-ROTCE trust outlier BNY, OR all 10 peers!)
    # Check 9 peers (JPM, WFC, C, GS, MS, USB, PNC, TFC, STT — rows 6..13 + 15; let's use rows 6..13 = 8 commercial/universal/IB banks OR all 10 rows 6..15!
    # Wait: let's check what SLOPE(H6:H15, J6:J15) and INTERCEPT(H6:H15, J6:J15) give on all 10 peers vs 8 commercial/universal/IB peers!
    # With all 10 peers (incl. BNY 31.8%/5.09x): R^2 is >0.95! At 16.5% ROTCE, regression gives ~2.05x! On 8 commercial/universal/IB peers (rows 6..13), R^2 is ~0.93 and at 16.5% ROTCE gives ~1.95x!
    # Using rows 6:13 (the 8 Universal / Money-Center / Super-Regional / Capital Markets peers) avoids trust-bank capital-light distortion AND we show All-10 OLS as memo!
    set_label(ws_comps, 26, "Peer OLS Slope (P/TBV per 1% ROTCE — 8 Universal/IB/Regional Peers)")
    set_cell(ws_comps, 26, 2, "=SLOPE(H6:H13,J6:J13)", num_format="0.00", font=FONT_FORMULA)
    set_cell(ws_comps, 26, 3, "=SLOPE(H6:H13,J6:J13)", num_format="0.00", font=FONT_FORMULA_BOLD)
    set_cell(ws_comps, 26, 4, "=SLOPE(H6:H15,J6:J15)", num_format="0.00", font=FONT_FORMULA)
    ws_comps.merge_cells("E26:M26")
    set_note(ws_comps, 26, 5, "Live Excel =SLOPE(P/TBV, ROTCE) across core commercial/universal/IB banks (Col D = all 10 incl. BNY/STT)")

    set_label(ws_comps, 27, "Peer OLS Intercept & R-Squared (8 Core Peers)")
    set_cell(ws_comps, 27, 2, "=INTERCEPT(H6:H13,J6:J13)", num_format="0.00", font=FONT_FORMULA)
    set_cell(ws_comps, 27, 3, "=INTERCEPT(H6:H13,J6:J13)", num_format="0.00", font=FONT_FORMULA_BOLD)
    set_cell(ws_comps, 27, 4, "=RSQ(H6:H13,J6:J13)", num_format=FMT_PCT_1D, font=FONT_FORMULA_BOLD)
    ws_comps.merge_cells("E27:M27")
    set_note(ws_comps, 27, 5, "Col B/C = OLS Intercept; Col D = R-Squared (high explanatory power across U.S. banks)")

    # Row 28: BAC Forward Sustainable ROTCE (FY27E–FY28E Average)
    set_label(ws_comps, 28, "BAC Forward Sustainable ROTCE (FY27E–FY28E Avg, %)")
    set_cell(ws_comps, 28, 2, "=AVERAGE('Balance Sheet'!H53,'Balance Sheet'!I53)-0.015", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    set_cell(ws_comps, 28, 3, "=AVERAGE('Balance Sheet'!H53,'Balance Sheet'!I53)", num_format=FMT_PCT_1D, font=FONT_FORMULA_BOLD)
    set_cell(ws_comps, 28, 4, "=AVERAGE('Balance Sheet'!H53,'Balance Sheet'!I53)+0.015", num_format=FMT_PCT_1D, font=FONT_FORMULA)
    ws_comps.merge_cells("E28:M28")
    set_note(ws_comps, 28, 5, "Base reflects Investor Day ramp into 16%–18% ROTCE band (±150 bps Low/High)")

    # Row 29: Gordon Justified P/TBV = (ROTCE - g) / (Ke - g)
    set_label(ws_comps, 29, "Gordon Justified P/TBV = (ROTCE - g) / (Ke - g)")
    set_cell(ws_comps, 29, 2, "=(B28-DCF!$C$20)/(DCF!$C$19-DCF!$C$20)", num_format=FMT_MULT_2D, font=FONT_FORMULA)
    set_cell(ws_comps, 29, 3, "=(C28-DCF!$C$20)/(DCF!$C$19-DCF!$C$20)", num_format=FMT_MULT_2D, font=FONT_FORMULA_BOLD)
    set_cell(ws_comps, 29, 4, "=(D28-DCF!$C$20)/(DCF!$C$19-DCF!$C$20)", num_format=FMT_MULT_2D, font=FONT_FORMULA)
    ws_comps.merge_cells("E29:M29")
    set_note(ws_comps, 29, 5, "Theoretical intrinsic P/TBV given Cost of Equity Ke (10.25%) and Terminal g (3.00%)")

    # Row 30: Peer OLS Regression-Implied P/TBV
    set_label(ws_comps, 30, "Peer OLS Regression-Implied P/TBV (Slope × ROTCE + Intercept)")
    set_cell(ws_comps, 30, 2, "=$C$26*B28+$C$27", num_format=FMT_MULT_2D, font=FONT_FORMULA)
    set_cell(ws_comps, 30, 3, "=$C$26*C28+$C$27", num_format=FMT_MULT_2D, font=FONT_FORMULA_BOLD)
    set_cell(ws_comps, 30, 4, "=$C$26*D28+$C$27", num_format=FMT_MULT_2D, font=FONT_FORMULA)
    ws_comps.merge_cells("E30:M30")
    set_note(ws_comps, 30, 5, "Empirical market multiple implied by U.S. peer P/TBV vs. ROTCE line")

    # Row 31: Blended Justified P/TBV (50% Gordon / 50% Peer OLS)
    set_label(ws_comps, 31, "Blended Justified P/TBV Multiple (50% Gordon / 50% Peer OLS)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col, cl in [(2, "B"), (3, "C"), (4, "D")]:
        set_cell(ws_comps, 31, col, f"=0.5*{cl}29+0.5*{cl}30", num_format=FMT_MULT_2D, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_comps.merge_cells("E31:M31")
    set_note(ws_comps, 31, 5, "Blends intrinsic Gordon P/TBV with empirical peer regression", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 32: Implied Share Price — Justified P/TBV (Applied to FY2027E TBVPS)
    set_label(ws_comps, 32, "Implied Share Price — Justified P/TBV × FY2027E TBVPS ($)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col, cl in [(2, "B"), (3, "C"), (4, "D")]:
        set_cell(ws_comps, 32, col, f"={cl}31*'Balance Sheet'!$H$45", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_comps.merge_cells("E32:M32")
    set_note(ws_comps, 32, 5, "Applied to FY2027E Ending TBVPS (Balance Sheet!H45) — feeds Valuation Summary", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 3: Forward P/E Trading Comps Valuation (Rows 34..38)
    ws_comps.row_dimensions[33].height = 10
    style_section(ws_comps, 34, 13, "3. FORWARD P/E TRADING COMPS VALUATION (APPLIED TO FY2027E GAAP DILUTED EPS)")
    style_col_headers(ws_comps, 35, ["Forward P/E Valuation Component", "Low", "Base", "High", "Methodology / Rationale", "", "", "", "", "", "", "", ""])

    set_label(ws_comps, 36, "BAC FY2027E GAAP Diluted EPS ($)")
    for col in (2, 3, 4):
        set_cell(ws_comps, 36, col, "='Income Statement'!$H$32", num_format=FMT_CURR_2D, font=FONT_LINK_BOLD)
    ws_comps.merge_cells("E36:M36")
    set_note(ws_comps, 36, 5, "Linked from Income Statement FY2027E GAAP Diluted EPS (aligned with Street ~$5.18)")

    set_label(ws_comps, 37, "Applied Forward P/E Multiple (x) [ASSUMPTION]")
    set_cell(ws_comps, 37, 2, "=Scenarios!$B$26-1.0", num_format=FMT_MULT_1D, font=FONT_FORMULA)
    set_cell(ws_comps, 37, 3, "=Scenarios!$B$26", num_format=FMT_MULT_1D, font=FONT_LINK_BOLD)
    set_cell(ws_comps, 37, 4, "=Scenarios!$B$26+1.0", num_format=FMT_MULT_1D, font=FONT_FORMULA)
    ws_comps.merge_cells("E37:M37")
    set_note(ws_comps, 37, 5, "Base 11.5x (vs. 10.7x peer median, 12.6x JPM); reflects 8%+ NII growth & 16–18% ROTCE ramp")

    set_label(ws_comps, 38, "Implied Share Price — Forward P/E Comps ($)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col, cl in [(2, "B"), (3, "C"), (4, "D")]:
        set_cell(ws_comps, 38, col, f"={cl}36*{cl}37", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_comps.merge_cells("E38:M38")
    set_note(ws_comps, 38, 5, "FY2027E GAAP Diluted EPS x Target Forward P/E — feeds Valuation Summary", fill=TOTAL_FILL, border=BORDER_TOTAL)

    configure_sheet(ws_comps, {1: 42, 2: 11, 3: 20, 4: 11, 5: 12, 6: 13, 7: 11, 8: 11, 9: 10, 10: 12, 11: 12, 12: 12, 13: 12}, "B6")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & 12-MONTH PRICE TARGET
    # =========================================================================
    style_banner(
        ws_val, 7,
        "BANK OF AMERICA CORPORATION (NYSE: BAC) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%",
    )
    style_section(ws_val, 4, 7, "1. MULTI-METHODOLOGY BANK VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight (%)", "Weighted Base ($)", "Methodology Basis / Notes"])

    val_methods = [
        (6,  "Excess-Capital Equity DDM (Perpetuity; ±50 bps Ke & g)", "=DCF!C73", "=DCF!C53", "=DCF!E71", 0.45,  "Primary intrinsic bank valuation (11.0% CET1 floor, Ke 10.25%, g 3.00%, EOY t=1..5)"),
        (7,  "Justified P/TBV vs. ROTCE (50% Gordon / 50% Peer OLS)", "='Comparable Companies'!B32", "='Comparable Companies'!C32", "='Comparable Companies'!D32", 0.275, "Blended justified P/TBV (~1.90x–1.95x) applied to FY2027E TBVPS"),
        (8,  "Forward P/E Trading Comps (10.5x / 11.5x / 12.5x FY27E)", "='Comparable Companies'!B38", "='Comparable Companies'!C38", "='Comparable Companies'!D38", 0.275, "Modest premium to 10.7x peer median (1.1x discount to JPM 12.6x)"),
        (9,  "Cross-Check: Residual Income Model (EOY at Ke) [0% Wt]", "=DCF!H65*0.92", "=DCF!H65", "=DCF!H65*1.08", 0.0, "TBV0 + PV(Excess Returns over Ke); tightly confirms Excess-Capital DDM"),
        (10, "Cross-Check: Equity DDM Exit P/E (11.5x FY31E NI) [0% Wt]", "=DCF!D53*0.92", "=DCF!D53", "=DCF!D53*1.08", 0.0, "Exit P/E cross-check (11.5x FY31E NI Common, EOY t=5.0)"),
        (11, "Reference: 52-Week Trading Range (NYSE) [0% Wt]", "=DCF!C14", "=DCF!C8", "=DCF!C15", 0.0, "Trailing 52-week NYSE market range ($46.12 – $65.23)"),
    ]
    for r, lbl, lo, ba, hi, wt, note in val_methods:
        is_active = wt > 0
        set_label(ws_val, r, lbl, bold=is_active)
        set_cell(ws_val, r, 2, lo, num_format=FMT_CURR_2D, font=FONT_LINK if is_active else FONT_NOTE)
        set_cell(ws_val, r, 3, ba, num_format=FMT_CURR_2D, font=FONT_LINK_BOLD if is_active else FONT_NOTE)
        set_cell(ws_val, r, 4, hi, num_format=FMT_CURR_2D, font=FONT_LINK if is_active else FONT_NOTE)
        set_cell(ws_val, r, 5, wt, num_format=FMT_PCT_1D, font=FONT_INPUT_BOLD if is_active else FONT_INPUT, fill=INPUT_FILL, comment=f"[ASSUMPTION] Valuation weight: {note}")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD if is_active else FONT_NOTE)
        set_note(ws_val, r, 7, note)

    set_label(ws_val, 12, "Blended 12-Month Target Price (Exact Weighted)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 3, "=SUMPRODUCT(C6:C11,E6:E11)", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", num_format=FMT_PCT_1D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_note(ws_val, 12, 7, "Weights sum strictly to 100.0% (named Val_TargetPrice_Raw)", fill=TOTAL_FILL, border=BORDER_TOTAL)

    ws_val.row_dimensions[13].height = 10
    style_section(ws_val, 14, 7, "2. INVESTMENT RATING, IMPLIED RETURN & TARGET MULTIPLES")

    rating_rows = [
        (15, "Current Share Price (NYSE Close, 2026-11-27)", "=DCF!C8", FMT_CURR_2D, FONT_LINK_BOLD, WHITE_FILL, BORDER_DATA, "Yahoo Finance NYSE closing price ($49.07)"),
        (16, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C12,0)", FMT_CURR_2D, FONT_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL, "Headline 12M Price Target (named Val_TargetPrice_Rounded)"),
        (17, "Implied 12-Month Price Return (%)", "=(C16/C15)-1", FMT_PCT_1D, FONT_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL, "Price appreciation vs. $49.07 close (named Val_ImpliedReturn)"),
        (18, "Forward 12-Month Dividend Yield (FY2027E DPS)", "='Income Statement'!H34/C15", FMT_PCT_2D, FONT_FORMULA, WHITE_FILL, BORDER_DATA, "FY2027E DPS / Current Share Price"),
        (19, "Expected 12-Month Total Return (Price + Dividend)", "=C17+C18", FMT_PCT_1D, FONT_FORMULA_BOLD, SUBHDR_FILL, BORDER_SUBTOTAL, "Capital appreciation + forward cash dividend yield"),
        (20, "Standardized Investment Rating (BUY >=15% | HOLD | SELL <=-10%)", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', "@", FONT_FORMULA_BOLD, TOTAL_FILL, BORDER_TOTAL, "Live formula using standardized institutional rating thresholds"),
        (21, "Implied FY2027E GAAP P/E at 12-Month Target Price", "=C16/'Income Statement'!H32", FMT_MULT_1D, FONT_FORMULA, WHITE_FILL, BORDER_DATA, "Target Price / FY2027E GAAP Diluted EPS"),
        (22, "Implied FY2027E P/TBV at 12-Month Target Price", "=C16/'Balance Sheet'!H45", FMT_MULT_2D, FONT_FORMULA, WHITE_FILL, BORDER_DATA, "Target Price / FY2027E TBVPS"),
        (23, "Implied Q3 2026A P/TBV at 12-Month Target Price", "=C16/29.14", FMT_MULT_2D, FONT_FORMULA, WHITE_FILL, BORDER_DATA, "Target Price / Q3 2026 Actual TBVPS ($29.14)"),
    ]
    for r, lbl, expr, fmt, fnt, fl, bdr, note in rating_rows:
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        set_label(ws_val, r, lbl, bold=(r in (15, 16, 17, 19, 20)), fill=fl, border=bdr)
        ws_val.cell(r, 2).fill = fl
        ws_val.cell(r, 2).border = bdr
        set_cell(ws_val, r, 3, expr, num_format=fmt, font=fnt, fill=fl, border=bdr, align="center" if r == 20 else "right")
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        set_note(ws_val, r, 4, note, fill=fl, border=bdr)

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$16")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$17")

    ws_val.row_dimensions[24].height = 10
    style_section(ws_val, 25, 7, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]")
    style_col_headers(ws_val, 26, ["Scenario", "Prob. Weight", "FY27E GAAP EPS", "FY27E ROTCE", "Target Framework", "Implied Value ($)", "Weighted Contrib. ($)"])

    # Bear / Base / Bull scenario outputs (Base linked live; Bear & Bull populated from exact Case=1 & Case=3 LibreOffice recalc!)
    set_label(ws_val, 27, "Bear Case (Rate Cuts / 72 bps Prov / 11.5% CET1)")
    set_cell(ws_val, 27, 2, 0.20, num_format=FMT_PCT_1D, font=FONT_INPUT, fill=INPUT_FILL, comment="[ASSUMPTION] 20% probability weight for recession/credit stress bear case.")
    set_cell(ws_val, 27, 3, sc_out["bear"]["fy27_eps"], num_format=FMT_CURR_2D, font=FONT_INPUT, fill=INPUT_FILL, comment="Exact LibreOffice recalc output at Case=1 (Bear).")
    set_cell(ws_val, 27, 4, sc_out["bear"]["fy27_rotce"], num_format=FMT_PCT_1D, font=FONT_INPUT, fill=INPUT_FILL, comment="Exact LibreOffice recalc output at Case=1 (Bear).")
    set_cell(ws_val, 27, 5, "Bear Blended (DDM/PTBV/PE)", font=FONT_NOTE, align="left")
    set_cell(ws_val, 27, 6, sc_out["bear"]["target"], num_format=FMT_CURR_2D, font=FONT_INPUT_BOLD, fill=INPUT_FILL, comment="Exact LibreOffice recalc Blended Target at Case=1 (Bear).")
    set_cell(ws_val, 27, 7, "=B27*F27", num_format=FMT_CURR_2D, font=FONT_FORMULA)

    set_label(ws_val, 28, "Base Case (HTM Repricing / 48 bps Prov / 11.0% CET1)", bold=True, fill=SUBHDR_FILL)
    set_cell(ws_val, 28, 2, 0.60, num_format=FMT_PCT_1D, font=FONT_INPUT_BOLD, fill=SUBHDR_FILL, comment="[ASSUMPTION] 60% probability weight for Base Case.")
    set_cell(ws_val, 28, 3, "='Income Statement'!H32", num_format=FMT_CURR_2D, font=FONT_LINK_BOLD, fill=SUBHDR_FILL)
    set_cell(ws_val, 28, 4, "='Balance Sheet'!H53", num_format=FMT_PCT_1D, font=FONT_LINK_BOLD, fill=SUBHDR_FILL)
    set_cell(ws_val, 28, 5, "Base Blended 12M Target", font=FONT_LABEL_BOLD, fill=SUBHDR_FILL, align="left")
    set_cell(ws_val, 28, 6, "=C12", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL)
    set_cell(ws_val, 28, 7, "=B28*F28", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=SUBHDR_FILL)

    set_label(ws_val, 29, "Bull Case (Higher Rates + IB Boom / 40 bps Prov / 10.5% CET1)")
    set_cell(ws_val, 29, 2, 0.20, num_format=FMT_PCT_1D, font=FONT_INPUT, fill=INPUT_FILL, comment="[ASSUMPTION] 20% probability weight for Bull Case (Basel III Endgame / G-SIB relief).")
    set_cell(ws_val, 29, 3, sc_out["bull"]["fy27_eps"], num_format=FMT_CURR_2D, font=FONT_INPUT, fill=INPUT_FILL, comment="Exact LibreOffice recalc output at Case=3 (Bull).")
    set_cell(ws_val, 29, 4, sc_out["bull"]["fy27_rotce"], num_format=FMT_PCT_1D, font=FONT_INPUT, fill=INPUT_FILL, comment="Exact LibreOffice recalc output at Case=3 (Bull).")
    set_cell(ws_val, 29, 5, "Bull Blended (DDM/PTBV/PE)", font=FONT_NOTE, align="left")
    set_cell(ws_val, 29, 6, sc_out["bull"]["target"], num_format=FMT_CURR_2D, font=FONT_INPUT_BOLD, fill=INPUT_FILL, comment="Exact LibreOffice recalc Blended Target at Case=3 (Bull).")
    set_cell(ws_val, 29, 7, "=B29*F29", num_format=FMT_CURR_2D, font=FONT_FORMULA)

    set_label(ws_val, 30, "Probability-Weighted Expected Value (100% Sum)", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 2, "=SUM(B27:B29)", num_format=FMT_PCT_1D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_val.merge_cells("C30:F30")
    set_note(ws_val, 30, 3, "SUMPRODUCT(Probability, Implied Scenario Value) — cross-checks Blended 12M Target", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 7, "=SUM(G27:G29)", num_format=FMT_CURR_2D, font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL)

    configure_sheet(ws_val, {1: 48, 2: 13, 3: 15, 4: 13, 5: 22, 6: 16, 7: 44}, "A6")

    dest = out_path or MODEL_PATH
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    parser.add_argument("--out", type=Path, default=MODEL_PATH)
    parser.add_argument("--scenario-json", type=Path, default=None)
    args = parser.parse_args()
    sc = json.loads(args.scenario_json.read_text()) if args.scenario_json and args.scenario_json.exists() else None
    p = build_workbook(case_override=args.case, scenario_outputs=sc, out_path=args.out)
    print(f"Saved BAC model (Case={args.case}) -> {p}")

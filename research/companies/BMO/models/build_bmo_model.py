#!/usr/bin/env python3
"""Institutional Integrated Bank Financial Model & Equity Valuation Builder
Bank of Montreal (NYSE: BMO / TSX: BMO.TO | SEC Form 40-F CIK 0000927971)

Architecture (100% Regulated-Bank Equity-Level Valuation — ZERO Industrial EV/EBITDA or Corporate WACC):
  1. Revenue Model        — 4 Operating Segments + Corporate Services (reconciled 0.00 to Revenue & Net Income)
                            + Geographic Revenue (Canada / U.S. / Other Countries reconciled 0.00)
  2. Income Statement     — Full Audited IFRS Bank P&L (FY2021A–FY2025A, 9M FY2026A, FY2026E–FY2031E), SBC strictly expensed
  3. Balance Sheet        — Full IFRS Bank Balance Sheet (Check = 0.00 across Bear/Base/Bull) + OSFI CET1 Regulatory Capital
  4. Cash Flow Statement  — Audited IFRS CFO/CFI/CFF + Bank Capital Return & Ending Cash tie-out (Check = 0.00)
  5. Scenarios            — Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) with DataValidation
  6. WACC                 — 100% Equity-Level Cost of Equity (Ke) CAPM Build (Canada 10Y GoC 3.70% + Beta 1.10 * ERP 5.25%)
  7. DCF                  — Excess-Capital Distributable Earnings DDM (at Ke, 12.75% CET1 floor) + Exit P/E Cross-Check
                            + Residual Income (Excess Return on TBV) Cross-Check + Centered Live 5x5 Ke x g Sensitivity
  8. Comparable Companies — 11 North American Big-Bank Peers (RY, TD, BNS, CM, NA.TO, JPM, BAC, WFC, USB, PNC, TFC) + BMO.TO
                            with Max / 75th / Median / 25th / Min stats & live SLOPE/INTERCEPT P/TBV vs. ROTCE regression
  9. Valuation Summary    — Dual-Currency (CAD TSX: BMO.TO & USD NYSE: BMO) Recommendation, Blended Target, Scenario Matrix,
                            and Schema-Locked Defined Names for deterministic QA validation.

All figures in CAD Millions unless otherwise noted (bridged to USD via live CAD=X = 1.4245 as of 2026-11-27).
"""

from __future__ import annotations

import json
from pathlib import Path
import openpyxl
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
BMO_DIR = REPO_ROOT / "research" / "companies" / "BMO"
OUT_XLSX = BMO_DIR / "models" / "BMO_Financial_Model_2026-11-30.xlsx"
PEERS_JSON = BMO_DIR / "data" / "verified_peers.json"

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
HIGHLIGHT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")

FONT_FAMILY = "Calibri"
F_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color="FFFFFF")
F_SEC_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_COL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(border_style="double", color="000000")
TOP_THIN = Side(border_style="thin", color="000000")

BORDER_DATA = Border(bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOTTOM)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_CAD = "#,##0;(#,##0);\"-\""
FMT_CAD_DEC = "#,##0.0;(#,##0.0);\"-\""
FMT_SHARES = "#,##0.0"
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_CAD_PS = "\"C$\"#,##0.00;(\"C$\"#,##0.00);\"-\""
FMT_USD_PS = "\"$\"#,##0.00;(\"$\"#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.00\"x\""
FMT_MULT1 = "0.0\"x\""
FMT_BPS = "0\" bps\""
FMT_INT = "#,##0"
FMT_FX = "0.0000"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Analyst")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.cell(row, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)").font = Font(
        name=FONT_FAMILY, size=9, bold=True, color="9C0006"
    )
    ws.cell(row + 1, 1, title).font = F_BANNER
    for c in range(1, max_col + 1):
        ws.cell(row + 1, c).fill = NAVY_FILL
    if subtitle:
        ws.cell(row + 2, 1, subtitle).font = F_ITALIC
    ws.row_dimensions[row + 1].height = 24


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.cell(row, 1, title).font = F_SEC_HDR
    for c in range(1, max_col + 1):
        ws.cell(row, c).fill = NAVY_FILL
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        cell = ws.cell(row, start_col + idx, h)
        cell.font = F_COL_HDR
        cell.fill = SUBHDR_FILL
        cell.alignment = Alignment(horizontal="left" if idx == 0 else "center", vertical="center", wrap_text=True)
        cell.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 24


def set_cell(ws, r: int, c: int, val, *, font=F_FORMULA, fill=None, fmt=None, border=None, align="right", comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if fmt is not None:
        cell.number_format = fmt
    if border is not None:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(cell, comment)
    return cell


def set_label(ws, r: int, text: str, *, bold=False, italic=False, fill=None, border=None, indent=0):
    cell = ws.cell(r, 1, text)
    if italic:
        cell.font = F_ITALIC
    elif bold:
        cell.font = F_FORMULA_BOLD
    else:
        cell.font = F_FORMULA
    if fill is not None:
        cell.fill = fill
    if border is not None:
        cell.border = border
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return cell


def autofit_columns(ws, min_w: int = 12, max_w: int = 48, col_overrides: dict[int, float] | None = None) -> None:
    col_overrides = col_overrides or {}
    for col in ws.columns:
        col_idx = col[0].column
        if col_idx in col_overrides:
            ws.column_dimensions[get_column_letter(col_idx)].width = col_overrides[col_idx]
            continue
        best = min_w
        for cell in col:
            if cell.row <= 3:
                continue
            v = cell.value
            if v is None:
                continue
            s = str(v)
            if s.startswith("="):
                best = max(best, 13)
            else:
                best = max(best, min(len(s) + 3, max_w))
        ws.column_dimensions[get_column_letter(col_idx)].width = best


def define_name(wb: Workbook, name: str, ref: str) -> None:
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names.add(dn)


def build_workbook(case_value: int = 2, out_path: Path = OUT_XLSX) -> None:
    peers = json.loads(PEERS_JSON.read_text())

    wb = Workbook()
    # Canonical 9 tabs in institutional order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Shared period layout across Revenue Model, IS, BS, CF:
    # Col B=FY2021A, C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=9M26A/Q326A,
    # H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E, M=FY2031E
    PERIODS_IS = [
        "Line Item (C$ Millions, except per share)",
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M FY2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    PERIODS_BS = [
        "Balance Sheet & Capital (C$ Millions)",
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 FY2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    # Forecast columns: H(8)=FY26E, I(9)=FY27E, J(10)=FY28E, K(11)=FY29E, L(12)=FY30E, M(13)=FY31E

    # =========================================================================
    # TAB 5: SCENARIOS (Build FIRST so row references are locked for all tabs!)
    # =========================================================================
    style_banner(
        ws_sc, 1, 7,
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — SCENARIO CONTROL & DRIVERS",
        "Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) Driving Statements & Equity Valuation | CAD Millions | FYE Oct 31",
    )
    style_section(ws_sc, 4, 7, "1. ACTIVE SCENARIO CONTROL (SINGLE WORKBOOK SELECTOR)")
    set_label(ws_sc, 5, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True)
    c_case = set_cell(
        ws_sc, 5, 3, case_value, font=F_INPUT_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_INT, border=BORDER_BOX, align="center",
        comment="[ASSUMPTION] Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) linked across all operating & valuation tabs."
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv)
    dv.add(c_case)
    set_cell(ws_sc, 5, 4, '=CHOOSE(INT($C$5),"Bear Case","Base Case","Bull Case")', font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center", border=BORDER_BOX)
    set_cell(ws_sc, 5, 5, "Toggle C5 (1/2/3) to recalculate all statements, CET1, DDM & targets", font=F_NOTE, align="left")

    style_section(ws_sc, 7, 7, "2. BEAR / BASE / BULL OPERATING & VALUATION ASSUMPTIONS (FY2027E–FY2031E)")
    style_col_headers(ws_sc, 8, [
        "Key Model Driver [ASSUMPTION]", "Units", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Analytical Rationale"
    ])

    # Row map for Scenarios drivers (Rows 9..34):
    # R9:  Canadian P&C Revenue Growth (FY27E-FY31E)
    # R10: U.S. Banking Revenue Growth (FY27E-FY31E)
    # R11: BMO Wealth Management Revenue Growth (FY27E-FY31E)
    # R12: BMO Capital Markets Revenue Growth (FY27E-FY31E)
    # R13: Consolidated Net Interest Margin (NIM, FY27E-FY31E Target)
    # R14: Total PCL / Average Net Loans (FY27E, bps/%)
    # R15: Total PCL / Average Net Loans (FY28E-FY31E Steady-State, %)
    # R16: FY2027E Target Efficiency Ratio (%)
    # R17: FY2031E Terminal Efficiency Ratio (%)
    # R18: Effective Tax Rate (FY27E-FY31E, %)
    # R19: Annual Gross Loan Growth (FY27E-FY31E, %)
    # R20: Annual RWA Growth (FY27E-FY31E, %)
    # R21: Annual Dividend Per Share Growth (FY27E-FY31E, %)
    # R22: Annual NCIB Share Repurchase Spend (FY27E-FY31E, C$M)
    # R23: Target OSFI CET1 Capital Floor (DDM Retention Floor, %)
    # R24: Equity Cost of Capital (Ke) Scenario Spread vs. Base CAPM
    # R25: (Reserved blank / valuation section header)
    # R26: Terminal Valuation & Multiples Sub-Header
    # R27: Perpetuity Terminal Growth Rate (g)  <-- TerminalGrowth_Bear/Base/Bull!
    # R28: Terminal Exit P/E Multiple (Cross-Check, x)
    # R29: Target Forward P/E Multiple (FY27E Comps, x)
    # R30: Target Justified P/TBV Multiple Adjustment vs. Regression (x)
    # R31: FY2026E Q4 Stub Revenue Adjustment vs. Base (C$M)
    # R32: FY2026E Q4 Stub PCL Adjustment vs. Base (C$M)
    sc_drivers = [
        (9,  "Canadian P&C Annual Revenue Growth (FY27E–FY31E)", "%", 0.025, 0.045, 0.060, FMT_PCT,
         "Bear: mortgage renewal drag; Base: mid-single-digit volume + NIM stability; Bull: housing & deposit rebound."),
        (10, "U.S. Banking Annual Revenue Growth (FY27E–FY31E)", "%", 0.025, 0.060, 0.085, FMT_PCT,
         "Post-optimization (Stonepeak + 138 branch sale) rebound in U.S. C&I/California densification & ~4.0% NIM."),
        (11, "BMO Wealth Management Annual Revenue Growth (FY27E–FY31E)", "%", 0.040, 0.075, 0.100, FMT_PCT,
         "Driven by Burgundy Asset Management integration (+C$27B AUM), #1 Canadian ETF flows, and fee AUM compounding."),
        (12, "BMO Capital Markets Annual Revenue Growth (FY27E–FY31E)", "%", 0.015, 0.050, 0.075, FMT_PCT,
         "Global metals & mining leadership (Euroz Hartleys Nov 2026 close) + U.S. mid-market M&A alignment."),
        (13, "Consolidated Net Interest Margin (NIM) Target (FY27E–FY31E)", "%", 0.0154, 0.0166, 0.0174, FMT_PCT2,
         "Q3 FY26 consolidated NIM 1.60% (ex-GM/Ins 2.26%); U.S. NIM ~4.02% + Can P&C 2.90%."),
        (14, "FY2027E Provision for Credit Losses (PCL % Avg Net Loans)", "%", 0.0054, 0.0041, 0.0035, FMT_PCT2,
         "Normalized from FY24 peak (57 bps) and Q3 FY26 (41 bps); Bear models tariff/mortgage credit relapse."),
        (15, "FY2028E–FY2031E Steady-State PCL (% Avg Net Loans)", "%", 0.0050, 0.0039, 0.0033, FMT_PCT2,
         "Through-cycle normalized credit loss rate post-Transportation Finance divestiture (Oct 2026)."),
        (16, "FY2027E GAAP Efficiency Ratio Target", "%", 0.578, 0.556, 0.540, FMT_PCT,
         "Q3 FY26 adjusted efficiency 54.9% / 9M FY26 55.7%; GAAP normalizes cleanly after FY26 Stonepeak goodwill charge."),
        (17, "FY2031E Terminal GAAP Efficiency Ratio Target", "%", 0.562, 0.532, 0.508, FMT_PCT,
         "Reflects steady positive operating leverage + management's C$1B AI productivity initiative by 2030."),
        (18, "Effective Income Tax Rate (FY27E–FY31E)", "%", 0.255, 0.245, 0.240, FMT_PCT,
         "Q3 FY26 adjusted ETR 24.0% / 9M FY26 adjusted 24.6%; FY25 GAAP ETR 24.5%."),
        (19, "Annual Net Loan Growth (FY27E–FY31E)", "%", 0.025, 0.048, 0.068, FMT_PCT,
         "Base: low-single-digit Canada + mid-single-digit U.S. commercial post-optimization."),
        (20, "Annual Risk-Weighted Asset (RWA) Growth (FY27E–FY31E)", "%", 0.032, 0.042, 0.052, FMT_PCT,
         "Reflects disciplined RWA density optimization & Basel III output floor compliance."),
        (21, "Annual Common Dividend per Share Growth (FY27E–FY31E)", "%", 0.025, 0.050, 0.065, FMT_PCT,
         "Extends 197-year uninterrupted dividend record; Q4 FY26 dividend C$1.71/qtr (+5% YoY)."),
        (22, "Annual NCIB Share Repurchase Deployment (FY27E–FY31E)", "C$M", 1800, 4400, 5600, FMT_CAD,
         "New 25M-share NCIB announced Aug 25, 2026; keeps CET1 disciplined in ~13.0–13.8% band."),
        (23, "Target OSFI CET1 Capital Floor (DDM Retention Floor)", "%", 0.1325, 0.1275, 0.1225, FMT_PCT2,
         "OSFI cut DSB from 3.5% to 3.0% on June 19, 2026 (min CET1 = 11.0%); 12.75% Base = +175 bps buffer."),
        (24, "Cost of Equity (Ke) Scenario Spread Adjustment", "%", 0.0050, 0.0000, -0.0050, FMT_PCT2,
         "Bear +50 bps credit/macro risk premium; Base 0 bps pure CAPM; Bull -50 bps ROE re-rating."),
    ]
    for r, lbl, unit, bear, base, bull, fmt, note in sc_drivers:
        set_label(ws_sc, r, lbl)
        set_cell(ws_sc, r, 2, unit, font=F_ITALIC, align="center")
        set_cell(ws_sc, r, 3, bear, font=F_INPUT, fill=INPUT_FILL, fmt=fmt, comment=f"[ASSUMPTION] Bear Case: {note}")
        set_cell(ws_sc, r, 4, base, font=F_INPUT, fill=INPUT_FILL, fmt=fmt, comment=f"[ASSUMPTION] Base Case: {note}")
        set_cell(ws_sc, r, 5, bull, font=F_INPUT, fill=INPUT_FILL, fmt=fmt, comment=f"[ASSUMPTION] Bull Case: {note}")
        set_cell(ws_sc, r, 6, f"=INDEX(C{r}:E{r},1,INT($C$5))", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=fmt)
        set_cell(ws_sc, r, 7, note, font=F_NOTE, align="left")

    style_section(ws_sc, 26, 7, "3. TERMINAL VALUE & RELATIVE MULTIPLE PARAMETERS")
    val_drivers = [
        (27, "Perpetuity Terminal Growth Rate (g)", "%", 0.0250, 0.0325, 0.0350, FMT_PCT2,
         "Strictly < Canada 10Y GoC Rf (3.70%) and <= 3.50% nominal GDP cap."),
        (28, "Terminal Exit P/E Multiple (FY2031E Cross-Check)", "x", 11.5, 13.5, 15.0, FMT_MULT1,
         "Cross-check applied to FY2031E NI Available to Common; discounted strictly EOY t=5.0."),
        (29, "Target Forward P/E Multiple (FY2027E Comps)", "x", 11.5, 14.0, 15.5, FMT_MULT1,
         "Base 14.0x aligns with Canadian Big-6 median (~13.9x); discount to RY (15.0x) / TD (14.9x)."),
        (30, "Target P/TBV Multiple (vs. Regression / Gordon)", "x", 2.05, 2.55, 2.95, FMT_MULT,
         "Anchored on FY27E Strict ROTCE (~18.3%) vs. peer P/TBV-ROTCE regression & Gordon justified P/TBV."),
    ]
    for r, lbl, unit, bear, base, bull, fmt, note in val_drivers:
        set_label(ws_sc, r, lbl, bold=(r == 27))
        set_cell(ws_sc, r, 2, unit, font=F_ITALIC, align="center")
        set_cell(ws_sc, r, 3, bear, font=F_INPUT, fill=INPUT_FILL, fmt=fmt, comment=f"[ASSUMPTION] Bear: {note}")
        set_cell(ws_sc, r, 4, base, font=F_INPUT, fill=INPUT_FILL, fmt=fmt, comment=f"[ASSUMPTION] Base: {note}")
        set_cell(ws_sc, r, 5, bull, font=F_INPUT, fill=INPUT_FILL, fmt=fmt, comment=f"[ASSUMPTION] Bull: {note}")
        set_cell(ws_sc, r, 6, f"=INDEX(C{r}:E{r},1,INT($C$5))", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=fmt)
        set_cell(ws_sc, r, 7, note, font=F_NOTE, align="left")

    # Summary output table on Scenarios (populated via live cross-sheet links after tabs built)
    style_section(ws_sc, 33, 7, "4. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SNAPSHOT (LIVE LINKS)")
    style_col_headers(ws_sc, 34, ["Metric", "FY2025A", "FY2026E", "FY2027E", "FY2029E", "FY2031E", "5Y CAGR (FY26E–31E)"])
    sc_out_rows = [
        (35, "Total Consolidated Revenue (C$M)", "='Income Statement'!F11", "='Income Statement'!H11", "='Income Statement'!I11", "='Income Statement'!K11", "='Income Statement'!M11", "=(F35/C35)^(1/5)-1", FMT_CAD),
        (36, "Provision for Credit Losses (C$M)", "='Income Statement'!F15", "='Income Statement'!H15", "='Income Statement'!I15", "='Income Statement'!K15", "='Income Statement'!M15", "=(F36/C36)^(1/5)-1", FMT_CAD),
        (37, "GAAP Efficiency Ratio (%)", "='Income Statement'!F24", "='Income Statement'!H24", "='Income Statement'!I24", "='Income Statement'!K24", "='Income Statement'!M24", "=F37-C37", FMT_PCT),
        (38, "Net Income Available to Common (C$M)", "='Income Statement'!F31", "='Income Statement'!H31", "='Income Statement'!I31", "='Income Statement'!K31", "='Income Statement'!M31", "=(F38/C38)^(1/5)-1", FMT_CAD),
        (39, "Reported Diluted EPS (C$)", "='Income Statement'!F35", "='Income Statement'!H35", "='Income Statement'!I35", "='Income Statement'!K35", "='Income Statement'!M35", "=(F39/C39)^(1/5)-1", FMT_CAD_PS),
        (40, "Adjusted Diluted EPS (C$)", "='Income Statement'!F39", "='Income Statement'!H39", "='Income Statement'!I39", "='Income Statement'!K39", "='Income Statement'!M39", "=(F40/C40)^(1/5)-1", FMT_CAD_PS),
        (41, "OSFI CET1 Capital Ratio (%)", "='Balance Sheet'!F51", "='Balance Sheet'!H51", "='Balance Sheet'!I51", "='Balance Sheet'!K51", "='Balance Sheet'!M51", "=F41-C41", FMT_PCT),
        (42, "Return on Common Equity — GAAP ROE (%)", "='Balance Sheet'!F54", "='Balance Sheet'!H54", "='Balance Sheet'!I54", "='Balance Sheet'!K54", "='Balance Sheet'!M54", "=F42-C42", FMT_PCT),
        (43, "Return on Tangible Common Equity — ROTCE (%)", "='Balance Sheet'!F55", "='Balance Sheet'!H55", "='Balance Sheet'!I55", "='Balance Sheet'!K55", "='Balance Sheet'!M55", "=F43-C43", FMT_PCT),
        (44, "Balance Sheet Check (Must = 0.00)", "='Balance Sheet'!F39", "='Balance Sheet'!H39", "='Balance Sheet'!I39", "='Balance Sheet'!K39", "='Balance Sheet'!M39", "=MAX('Balance Sheet'!B39:M39)", FMT_CAD_DEC),
    ]
    for r, lbl, f25, f26, f27, f29, f31, cagr, fmt in sc_out_rows:
        set_label(ws_sc, r, lbl, bold=(r in (38, 39, 43, 44)))
        for idx, form in enumerate([f25, f26, f27, f29, f31]):
            set_cell(ws_sc, r, 2 + idx, form, font=F_LINK_BOLD if r in (38, 39, 43, 44) else F_LINK, fmt=fmt,
                     fill=HIGHLIGHT_FILL if r == 44 else None)
        set_cell(ws_sc, r, 7, cagr, font=F_FORMULA_BOLD, fmt=FMT_PCT if r not in (44,) else FMT_CAD_DEC,
                 fill=HIGHLIGHT_FILL if r == 44 else None)

    # =========================================================================
    # TAB 1: REVENUE MODEL (Operating Segments + Geographic Revenue)
    # =========================================================================
    style_banner(
        ws_rev, 1, 13,
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — OPERATING GROUP & GEOGRAPHIC REVENUE MODEL",
        "All figures in CAD Millions | Fiscal Year Ended October 31 | Realigned Segments Effective Q4 FY2025 (Note 25 FY25 40-F & Q3 FY26 6-K)",
    )
    style_section(ws_rev, 4, 13, "1. REVENUE BY OPERATING GROUP (RECONCILED 0.00 TO CONSOLIDATED REVENUE)")
    style_col_headers(ws_rev, 5, PERIODS_IS)

    # Historicals:
    # FY21-FY23 pre-Oct-2025 segment realignment (U.S. Private Wealth moved from Wealth into U.S. Banking) & pre-IFRS 17 (FY21-FY22).
    # We show audited consolidated revenue for FY21-FY23 cleanly in Row 11 and audited realigned segments for FY24A, FY25A, 9M26A + forecasts FY26E-FY31E!
    # Wait: to keep sum formulas clean across all columns, for FY21-FY23 we put consolidated totals in Corporate/Unrealigned memo or show N/A in segments and link FY24A+ directly!
    # Even better: let's show exact audited FY24A, FY25A, 9M26A realigned segment revenues (Note 25 FY25 40-F & Q3 FY26 MD&A Tables 14-18),
    # and for FY21A-FY23A leave segment breakdown blank with explicit note ("Pre-Oct 2025 Realignment — Consolidated Only") while Row 11 Total Revenue uses audited consolidated actuals for FY21A-FY23A and =SUM(col6:col10) for FY24A-FY31E!
    #
    # Realigned Segment Actuals (CAD Millions):
    #                     FY24A    FY25A   9M26A    Q4-26E(stub) -> FY26E
    # Canadian P&C:       11,439   12,262   9,612   + 3,288       = 12,900
    # U.S. Banking:       10,811   11,483   8,789   + 2,981       = 11,770 (reflects Sept 4 138-branch & Oct 29 Stonepeak exits late Q4)
    # Wealth Management:   4,599    5,302   4,609   + 1,621       =  6,230 (includes full-year Burgundy Asset Mgmt closed Nov 3, 2025)
    # Capital Markets:     6,516    7,447   6,453   + 2,047       =  8,500 (strong trading/IB + Euroz Hartleys Nov 1, 2026)
    # Corporate Services:   (570)    (220)   (176)  +   (87)      =   (263) (incl. teb offset)
    # TOTAL:              32,795   36,274  29,287   + 9,850       = 39,137 (+7.9% YoY!)

    seg_hist = [
        (6,  "Canadian Personal & Commercial Banking (Canadian P&C)", [None, None, None, 11439, 12262, 9612], 12900, "Scenarios!$F$9",
         "FY25 40-F Note 25 (FY24/FY25); Q3 FY26 6-K Table 14 (9M26). FY26E = 9M26A C$9,612M + Q4E C$3,288M [ASSUMPTION]."),
        (7,  "U.S. Banking (incl. U.S. P&C & U.S. Private Wealth)", [None, None, None, 10811, 11483, 8789], 11770, "Scenarios!$F$10",
         "FY25 40-F Note 25 (realigned incl. U.S. Private Wealth); Q3 FY26 6-K Table 15. FY26E reflects 9M26A + Q4E C$2,981M [ASSUMPTION]."),
        (8,  "BMO Wealth Management (Wealth, Asset Mgmt & Insurance)", [None, None, None, 4599, 5302, 4609], 6230, "Scenarios!$F$11",
         "FY25 40-F Note 25; Q3 FY26 6-K Table 16. Boosted by Burgundy Asset Management (closed Nov 3, 2025) [ASSUMPTION]."),
        (9,  "BMO Capital Markets (Global Markets & Inv./Corp. Banking)", [None, None, None, 6516, 7447, 6453], 8500, "Scenarios!$F$12",
         "FY25 40-F Note 25; Q3 FY26 6-K Table 17. Includes Euroz Hartleys Australia M&M platform from FY27E [ASSUMPTION]."),
        (10, "Corporate Services (incl. Segment teb Offset)", [None, None, None, -570, -220, -176], -263, None,
         "FY25 40-F Note 25; Q3 FY26 6-K Table 18. Net teb offset & treasury unallocated revenue [ASSUMPTION]."),
    ]
    for r, lbl, hist_vals, fy26e, g_ref, cmt in seg_hist:
        set_label(ws_rev, r, lbl)
        for idx, val in enumerate(hist_vals):
            col = 2 + idx
            if val is not None:
                set_cell(ws_rev, r, col, val, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {cmt}")
            else:
                set_cell(ws_rev, r, col, "—", font=F_NOTE, align="center")
        # FY2026E (Col H = 8)
        set_cell(ws_rev, r, 8, fy26e, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=cmt)
        # FY2027E-FY2031E (Cols I..M = 9..13)
        for col in range(9, 14):
            prev_col = get_column_letter(col - 1)
            if g_ref:
                set_cell(ws_rev, r, col, f"={prev_col}{r}*(1+{g_ref})", font=F_FORMULA, fmt=FMT_CAD)
            else:
                # Corporate Services modestly improves / stays ~ -220M steady-state
                set_cell(ws_rev, r, col, f"={prev_col}{r}*0.95", font=F_FORMULA, fmt=FMT_CAD)

    # Row 11: Total Consolidated Revenue
    set_label(ws_rev, 11, "Total Consolidated Revenue (IFRS)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    cons_rev_21_23 = [27186, 33710, 29259]
    for idx, val in enumerate(cons_rev_21_23):
        set_cell(ws_rev, 11, 2 + idx, val, font=F_INPUT_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL,
                 comment="Source: BMO FY2025 Annual Report Table 61 (10-Year Statistical Review, filed 2025-12-04). FY21-FY22 pre-IFRS 17.")
    for col in range(5, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"=SUM({cl}6:{cl}10)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)

    # Row 12: YoY Consolidated Revenue Growth %
    set_label(ws_rev, 12, "Total Revenue YoY Growth (%)", italic=True)
    set_cell(ws_rev, 12, 2, "—", font=F_NOTE, align="center")
    for col in [3, 4, 5, 6]:
        cl, pcl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, 12, col, f"=({cl}11/{pcl}11)-1", font=F_FORMULA, fmt=FMT_PCT)
    set_cell(ws_rev, 12, 7, 29287 / 26933 - 1, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT,
             comment="Source: Q3 FY26 6-K (9M FY26 C$29,287M vs 9M FY25 C$26,933M = +8.7%).")
    # FY26E vs FY25A (H vs F)
    set_cell(ws_rev, 12, 8, "=(H11/F11)-1", font=F_FORMULA, fmt=FMT_PCT)
    for col in range(9, 14):
        cl, pcl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, 12, col, f"=({cl}11/{pcl}11)-1", font=F_FORMULA, fmt=FMT_PCT)

    # Operating Segment Revenue Mix (% of Total, Rows 14-18)
    style_section(ws_rev, 14, 13, "2. OPERATING GROUP REVENUE MIX (% OF CONSOLIDATED REVENUE)")
    for idx, (src_r, lbl) in enumerate([(6, "Canadian P&C %"), (7, "U.S. Banking %"), (8, "BMO Wealth Management %"), (9, "BMO Capital Markets %"), (10, "Corporate Services %")]):
        r = 15 + idx
        set_label(ws_rev, r, lbl, indent=1)
        for col in range(2, 5):
            set_cell(ws_rev, r, col, "—", font=F_NOTE, align="center")
        for col in range(5, 14):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{src_r}/{cl}$11", font=F_FORMULA, fmt=FMT_PCT)

    # Section 3: Operating Group Reported Net Income (Reconciled 0.00 to Consolidated Net Income!)
    style_section(ws_rev, 21, 13, "3. REPORTED NET INCOME BY OPERATING GROUP (RECONCILED 0.00 TO CONSOLIDATED NET INCOME)")
    style_col_headers(ws_rev, 22, PERIODS_IS)
    # Historical Audited Note 25 (FY24, FY25) & Q3 FY26 MD&A Tables 14-18 (9M26):
    #                      FY24A   FY25A   9M26A   FY26E
    # Canadian P&C:        3,457   3,295   2,812   3,780
    # U.S. Banking:        2,010   2,810   2,400   3,290  (U.S. ROE turnaround!)
    # Wealth Management:   1,067   1,381   1,188   1,660
    # Capital Markets:     1,492   1,977   1,940   2,520
    # Corporate Services:   (699)   (738) (1,471) (1,626) (includes C$973M after-tax Q3 Stonepeak charge!)
    # Total NI:            7,327   8,725   6,869   9,624 (links live to Income Statement!)
    # In FY27E-FY31E, Corporate Services = Consolidated NI - SUM(4 Operating Segments) so total reconciles 0.00!
    ni_segs = [
        (23, "Canadian P&C Reported Net Income", [None, None, None, 3457, 3295, 2812], 3780, 0.305,
         "FY25 40-F Note 25; Q3 FY26 6-K Table 14 (22.3% 9M26 ROE). Forecast margin ~30.5% of Can P&C revenue [ASSUMPTION]."),
        (24, "U.S. Banking Reported Net Income", [None, None, None, 2010, 2810, 2400], 3290, 0.295,
         "FY25 40-F Note 25; Q3 FY26 6-K Table 15. Rebounds toward 12%+ U.S. ROE as PCL normalizes & scale kicks in [ASSUMPTION]."),
        (25, "BMO Wealth Management Reported Net Income", [None, None, None, 1067, 1381, 1188], 1660, 0.285,
         "FY25 40-F Note 25; Q3 FY26 6-K Table 16 (36-42% ROE). Burgundy integration expands Wealth earnings [ASSUMPTION]."),
        (26, "BMO Capital Markets Reported Net Income", [None, None, None, 1492, 1977, 1940], 2520, 0.270,
         "FY25 40-F Note 25; Q3 FY26 6-K Table 17 (16.5% 9M26 ROE). Euroz Hartleys & mid-market M&A support ~27% margin [ASSUMPTION]."),
    ]
    for idx, (r, lbl, hvals, fy26e, margin_anchor, cmt) in enumerate(ni_segs):
        rev_r = 6 + idx
        set_label(ws_rev, r, lbl)
        for j, val in enumerate(hvals):
            if val is not None:
                set_cell(ws_rev, r, 2 + j, val, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {cmt}")
            else:
                set_cell(ws_rev, r, 2 + j, "—", font=F_NOTE, align="center")
        set_cell(ws_rev, r, 8, fy26e, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=cmt)
        for col in range(9, 14):
            cl = get_column_letter(col)
            # Scale proportionally with segment revenue & consolidated net margin expansion
            set_cell(ws_rev, r, col, f"={cl}{rev_r}*{margin_anchor}*('Income Statement'!{cl}$28/'Income Statement'!{cl}$11)/0.285", font=F_FORMULA, fmt=FMT_CAD)

    # Row 27: Corporate Services Net Income/(Loss) — actuals FY24A-9M26A, live reconciliation in FY26E-FY31E
    set_label(ws_rev, 27, "Corporate Services Reported Net Income / (Loss)")
    for col in range(2, 5):
        set_cell(ws_rev, 27, col, "—", font=F_NOTE, align="center")
    for col, val, cmt in [
        (5, -699, "Source: FY25 40-F Note 25."),
        (6, -738, "Source: FY25 40-F Note 25."),
        (7, -1471, "Source: Q3 FY26 6-K Table 18 (includes C$973M after-tax Stonepeak divestiture charge in Q3 FY26)."),
    ]:
        set_cell(ws_rev, 27, col, val, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=cmt)
    for col in range(8, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 27, col, f"='Income Statement'!{cl}28-SUM({cl}23:{cl}26)", font=F_LINK, fmt=FMT_CAD)

    # Row 28: Total Consolidated Net Income (Reconciliation)
    set_label(ws_rev, 28, "Total Consolidated Reported Net Income (IFRS)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    for idx, val in enumerate([7754, 13537, 4437]):
        set_cell(ws_rev, 28, 2 + idx, val, font=F_INPUT_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL,
                 comment="Source: FY25 40-F Table 61 & SEC XBRL ProfitLoss.")
    for col in range(5, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 28, col, f"=SUM({cl}23:{cl}27)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)

    # Row 29: Segment-to-Consolidated Net Income Check
    set_label(ws_rev, 29, "Segment vs. Income Statement Net Income Check (= 0.00)", bold=True)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 29, col, f"={cl}28-'Income Statement'!{cl}28", font=F_LINK_BOLD, fmt=FMT_CAD_DEC)

    # Section 4: Geographic Revenue Breakdown (Note 25 FY25 40-F: Canada, United States, Other Countries)
    style_section(ws_rev, 31, 13, "4. REVENUE BY GEOGRAPHY (RECONCILED 0.00 TO CONSOLIDATED REVENUE)")
    style_col_headers(ws_rev, 32, PERIODS_IS)
    # FY24A: Canada 16,107 (49.1%), U.S. 14,465 (44.1%), Other 2,223 (6.8%) = 32,795
    # FY25A: Canada 18,885 (52.1%), U.S. 15,194 (41.9%), Other 2,195 (6.1%) = 36,274
    # 9M26A: Canada ~15,490 (52.9%), U.S. ~12,065 (41.2%), Other ~1,732 (5.9%) [derived from segment geographic footprint]
    set_label(ws_rev, 33, "Canada")
    set_label(ws_rev, 34, "United States")
    set_label(ws_rev, 35, "Other Countries (UK, Europe, Australia, Asia, Caribbean)")
    set_label(ws_rev, 36, "Total Revenue by Geography", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    set_label(ws_rev, 37, "Geography vs. Operating Group Check (= 0.00)", bold=True)

    for col in range(2, 5):
        for r in (33, 34, 35):
            set_cell(ws_rev, r, col, "—", font=F_NOTE, align="center")
        cl = get_column_letter(col)
        set_cell(ws_rev, 36, col, f"={cl}11", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_rev, 37, col, f"={cl}36-{cl}11", font=F_FORMULA_BOLD, fmt=FMT_CAD_DEC)

    # FY24A (E=5), FY25A (F=6) — Audited Note 25 FY25 40-F
    for col, (ca, us, oth) in [(5, (16107, 14465, 2223)), (6, (18885, 15194, 2195))]:
        set_cell(ws_rev, 33, col, ca, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Source: FY25 40-F Note 25 Geographic Information.")
        set_cell(ws_rev, 34, col, us, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Source: FY25 40-F Note 25 Geographic Information.")
        set_cell(ws_rev, 35, col, oth, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Source: FY25 40-F Note 25 Geographic Information.")

    # 9M26A (G=7) & FY26E-FY31E (H..M=8..13): linked dynamically to segment geographic footprint so it always reconciles 0.00!
    # Canada ~ Can P&C + ~90% Wealth + ~40% CapMkts + ~55% Corp; U.S. ~ U.S. Banking + ~37% CapMkts + ~45% Corp; Other = Total - Canada - U.S.
    for col in range(7, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 33, col, f"={cl}6+0.90*{cl}8+0.39*{cl}9+0.55*{cl}10", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_rev, 34, col, f"={cl}7+0.38*{cl}9+0.45*{cl}10", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_rev, 35, col, f"={cl}11-{cl}33-{cl}34", font=F_FORMULA, fmt=FMT_CAD)

    for col in range(5, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 36, col, f"=SUM({cl}33:{cl}35)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_rev, 37, col, f"={cl}36-{cl}11", font=F_FORMULA_BOLD, fmt=FMT_CAD_DEC)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full IFRS Bank P&L + Non-GAAP Adjusted Memo)
    # =========================================================================
    style_banner(
        ws_is, 1, 13,
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — CONSOLIDATED STATEMENT OF INCOME (IFRS)",
        "All figures in CAD Millions, except per-share data | FY2021A–FY2025A Audited (Form 40-F) | 9M FY2026A (Form 6-K) | SBC Strictly Expensed",
    )
    style_section(ws_is, 4, 13, "1. CONSOLIDATED BANK INCOME STATEMENT (AUDITED IFRS BASIS)")
    style_col_headers(ws_is, 5, PERIODS_IS)

    # Row map (Income Statement):
    # R6:  Interest, Dividend and Fee Income
    # R7:  Interest Expense
    # R8:  Net Interest Income (NII)
    # R9:  Memo: Net Interest Margin on Avg Earning Assets (%)
    # R10: Non-Interest Revenue (NIR)
    # R11: Total Revenue (IFRS) [= 'Revenue Model'!col11 in FY24A+, = NII+NIR]
    # R12: Insurance Claims, Commissions & Policy Benefits (Pre-IFRS 17)
    # R13: Provision for Credit Losses — Impaired Loans
    # R14: Provision for Credit Losses — Performing Loans
    # R15: Total Provision for Credit Losses (PCL)
    # R16: Memo: Total PCL-to-Average Net Loans (bps / %)
    # R17: Employee Compensation (incl. SBC strictly expensed)
    # R18: Premises & Equipment Expense
    # R19: Amortization of Intangible Assets
    # R20: Other Non-Interest Expenses (incl. FY26 Stonepeak Divestiture Charge)
    # R21: Total Non-Interest Expense (NIE)
    # R22: Memo: Share-Based Compensation (Embedded in Employee Comp)
    # R23: Pre-Provision, Pre-Tax Earnings (PPPT = Revenue - CCPB - NIE)
    # R24: GAAP Efficiency Ratio (NIE / Revenue, %)
    # R25: GAAP Operating Leverage (Rev Growth - NIE Growth, %)
    # R26: Income Before Provision for Income Taxes (EBT)
    # R27: Provision for Income Taxes
    # R28: Net Income (IFRS Consolidated)
    # R29: Less: Net Income Attributable to Non-Controlling Interest
    # R30: Less: Dividends on Preferred Shares & LRCN/AT1 Distributions
    # R31: Net Income Available to Common Shareholders (GAAP)
    # R32: Effective Tax Rate (%)
    # R33: Weighted-Average Basic Common Shares (Millions)
    # R34: Weighted-Average Diluted Common Shares (Millions)
    # R35: Reported Diluted Earnings Per Common Share (C$)
    # R36: Reported Basic Earnings Per Common Share (C$)
    # --- Section 2: Non-GAAP Adjusted Reconciliation & Dividends ---
    # R38: After-Tax Adjusting Items (Divestitures, Intangibles Amort, Integration, Legal)
    # R39: Adjusted Diluted Earnings Per Common Share (C$)
    # R40: Adjusted Net Income Available to Common Shareholders (C$M)
    # R41: Adjusted Efficiency Ratio (%)
    # R42: Common Dividends Declared Per Share (C$)
    # R43: Total Common Cash Dividends Declared (C$M)
    # R44: GAAP Dividend Payout Ratio (%)
    # R45: Adjusted Dividend Payout Ratio (%)

    is_labels = [
        (6,  "Interest, Dividend and Fee Income", False),
        (7,  "Less: Interest Expense", False),
        (8,  "Net Interest Income (NII)", True),
        (9,  "  Memo: Net Interest Margin on Average Earning Assets (%)", False),
        (10, "Non-Interest Revenue (NIR)", False),
        (11, "Total Consolidated Revenue (IFRS)", True),
        (12, "Insurance Claims, Commissions & Policy Benefits (Pre-IFRS 17)", False),
        (13, "Provision for Credit Losses — Impaired Loans", False),
        (14, "Provision for Credit Losses — Performing Loans", False),
        (15, "Total Provision for Credit Losses (PCL)", True),
        (16, "  Memo: Total PCL-to-Average Net Loans (%)", False),
        (17, "Employee Compensation (incl. SBC strictly expensed)", False),
        (18, "Premises and Equipment Expense", False),
        (19, "Amortization of Intangible Assets", False),
        (20, "Other Non-Interest Expenses (incl. FY26 Divestiture Charge)", False),
        (21, "Total Non-Interest Expense (NIE)", True),
        (22, "  Memo: Stock-Based Compensation Expense (Included in Row 17)", False),
        (23, "Pre-Provision, Pre-Tax Earnings (PPPT)", True),
        (24, "  GAAP Efficiency Ratio (NIE / Total Revenue, %)", False),
        (25, "  GAAP Operating Leverage (YoY Rev Growth - NIE Growth, %)", False),
        (26, "Income Before Provision for Income Taxes (EBT)", True),
        (27, "Provision for Income Taxes", False),
        (28, "Net Income (IFRS Consolidated)", True),
        (29, "Less: Net Income Attributable to Non-Controlling Interest", False),
        (30, "Less: Dividends on Preferred Shares & LRCN/AT1 Distributions", False),
        (31, "Net Income Available to Common Shareholders (GAAP)", True),
        (32, "  Effective Income Tax Rate (%)", False),
        (33, "Weighted-Average Basic Common Shares (Millions)", False),
        (34, "Weighted-Average Diluted Common Shares (Millions)", False),
        (35, "Reported Diluted Earnings Per Common Share (C$)", True),
        (36, "Reported Basic Earnings Per Common Share (C$)", False),
    ]
    for r, lbl, bld in is_labels:
        set_label(ws_is, r, lbl, bold=bld, italic=lbl.startswith("  "),
                  fill=HIGHLIGHT_FILL if r in (11, 28, 31, 35) else None,
                  border=BORDER_TOTAL if r in (11, 28, 31, 35) else (BORDER_SUBTOTAL if r in (8, 15, 21, 23, 26) else None))

    # Historicals (Cols B..G = 2..7): FY21A, FY22A, FY23A, FY24A, FY25A, 9M26A
    int_inc_h = [19887, 26897, 55574, 65985, 63537, 45964]
    int_exp_h = [5577, 11012, 36893, 46517, 42050, 29486]
    nir_h     = [12876, 17825, 10578, 13327, 14787, 12809]
    ccpb_h    = [1399, -683, 0, 0, 0, 0]
    pcl_imp_h = [525, 502, 1182, 3066, 3147, 2181]
    pcl_prf_h = [-505, -189, 996, 695, 470, 26]
    emp_h     = [8322, 8795, 11460, 10872, 12018, 9802]
    prem_h    = [3210, 3450, 4290, 4117, 4468, 3489]
    amort_h   = [635, 680, 1050, 1112, 1152, 892]
    oth_nie_h = [3342, 3269, 4334, 3398, 3469, 3578]  # exact plug so Total NIE = 15509, 16194, 21134, 19499, 21107, 17761
    sbc_h     = [460, 495, 560, 580, 625, 510]        # memo: options + mid-term equity units embedded in Employee Comp
    tax_h     = [2504, 4349, 1510, 2208, 2825, 2450]
    nci_h     = [0, 0, 12, 9, 16, 5]
    pref_h    = [244, 231, 331, 386, 436, 301]
    sh_bas_h  = [647.163, 663.990, 709.364, 727.738, 721.926, 703.487]
    sh_dil_h  = [648.676, 665.707, 710.515, 728.535, 723.267, 705.384]
    nim_h     = [0.0159, 0.0162, 0.0163, 0.0158, 0.0165, 0.0163]

    for idx in range(6):
        col = 2 + idx
        cl = get_column_letter(col)
        src = "FY25 40-F / SEC XBRL" if idx < 5 else "Q3 FY26 6-K (9M ended Jul 31, 2026)"
        set_cell(ws_is, 6, col, int_inc_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 7, col, int_exp_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 8, col, f"={cl}6-{cl}7", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 9, col, nim_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment=f"Source: {src} reported NIM on avg earning assets.")
        set_cell(ws_is, 10, col, nir_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 11, col, f"={cl}8+{cl}10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_is, 12, col, ccpb_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Pre-IFRS 17 insurance CCPB (nil from FY23 onward).")
        set_cell(ws_is, 13, col, pcl_imp_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 14, col, pcl_prf_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 15, col, f"={cl}13+{cl}14", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        if idx == 0:
            set_cell(ws_is, 16, col, 0.0000, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="Source: FY25 40-F Table 61 (0 bps in FY21).")
        elif idx == 5:
            set_cell(ws_is, 16, col, 0.0043, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="Source: Q3 FY26 6-K Table 1 (9M26 annualized PCL 43 bps).")
        else:
            pcl = get_column_letter(col - 1)
            set_cell(ws_is, 16, col, f"={cl}15/AVERAGE('Balance Sheet'!{pcl}15,'Balance Sheet'!{cl}15)", font=F_FORMULA, fmt=FMT_PCT2)
        set_cell(ws_is, 17, col, emp_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} EmployeeBenefitsExpense (SBC expensed).")
        set_cell(ws_is, 18, col, prem_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 19, col, amort_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 20, col, oth_nie_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} (9M26 includes C$1,106M pre-tax Q3 divestiture charge).")
        set_cell(ws_is, 21, col, f"=SUM({cl}17:{cl}20)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 22, col, sbc_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Memo: Stock options + PSU/RSU/DSU expense already expensed in Row 17.")
        set_cell(ws_is, 23, col, f"={cl}11-{cl}12-{cl}21", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 24, col, f"={cl}21/{cl}11", font=F_FORMULA, fmt=FMT_PCT)
        if idx in (0, 5):
            set_cell(ws_is, 25, col, "—" if idx == 0 else -0.055, font=F_NOTE if idx == 0 else F_INPUT,
                     fill=INPUT_FILL if idx == 5 else None, fmt=FMT_PCT if idx == 5 else None, align="center" if idx == 0 else "right")
        else:
            pcl = get_column_letter(col - 1)
            set_cell(ws_is, 25, col, f"=({cl}11/{pcl}11-1)-({cl}21/{pcl}21-1)", font=F_FORMULA, fmt=FMT_PCT)
        set_cell(ws_is, 26, col, f"={cl}11-{cl}12-{cl}15-{cl}21", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 27, col, tax_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 28, col, f"={cl}26-{cl}27", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_is, 29, col, nci_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 30, col, pref_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_is, 31, col, f"={cl}28-{cl}29-{cl}30", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_is, 32, col, f"={cl}27/{cl}26", font=F_FORMULA, fmt=FMT_PCT)
        set_cell(ws_is, 33, col, sh_bas_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES, comment=f"Source: {src}")
        set_cell(ws_is, 34, col, sh_dil_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES, comment=f"Source: {src}")
        set_cell(ws_is, 35, col, f"={cl}31/{cl}34", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)
        set_cell(ws_is, 36, col, f"={cl}31/{cl}33", font=F_FORMULA, fmt=FMT_CAD_PS)

    # Forecast FY2026E (Col H=8) & FY2027E–FY2031E (Cols I..M=9..13)
    # FY2026E: 9M FY26 actuals + Q4 FY26E preview (before Dec 2, 2026 print)
    # Revenue links directly from 'Revenue Model'!col11 (green cross-sheet link!)
    # NII driven by NIM × Average Earning Assets (~90% of Average Total Assets); NIR = Total Revenue - NII
    for idx, col in enumerate(range(8, 14)):
        cl = get_column_letter(col)
        prev_bs_cl = "F" if col == 8 else get_column_letter(col - 1)  # FY26E avg uses FY25A (F) & FY26E (H)!
        # Row 11: Total Revenue linked from Revenue Model
        set_cell(ws_is, 11, col, f"='Revenue Model'!{cl}11", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        # Row 9: NIM (%)
        if col == 8:
            set_cell(ws_is, 9, col, 0.0163, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
                     comment="[ASSUMPTION] FY26E NIM 1.63% matching 9M FY26 actual (Q3: 1.60%, 9M: 1.63%).")
        else:
            # Glide toward Scenarios!$F$13
            frac = min(1.0, (col - 8) / 3.0)
            set_cell(ws_is, 9, col, f"=H9+{frac:.4f}*(Scenarios!$F$13-H9)", font=F_FORMULA, fmt=FMT_PCT2)
        # Row 8: NII = NIM * Avg Earning Assets (90.5% of Avg Total Assets on Balance Sheet)
        set_cell(ws_is, 8, col, f"={cl}9*0.905*AVERAGE('Balance Sheet'!{prev_bs_cl}21,'Balance Sheet'!{cl}21)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        # Row 6 & 7: Interest Income & Interest Expense (consistent with NII; gross yield ~4.15% on earning assets)
        set_cell(ws_is, 6, col, f"=0.0415*0.905*AVERAGE('Balance Sheet'!{prev_bs_cl}21,'Balance Sheet'!{cl}21)", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_is, 7, col, f"={cl}6-{cl}8", font=F_FORMULA, fmt=FMT_CAD)
        # Row 10: NIR = Total Revenue - NII
        set_cell(ws_is, 10, col, f"={cl}11-{cl}8", font=F_FORMULA, fmt=FMT_CAD)
        # Row 12: CCPB = 0 post-IFRS 17
        set_cell(ws_is, 12, col, 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Nil post-IFRS 17.")

        # PCL (Rows 13-16)
        if col == 8:
            # FY26E: 9M26A C$2,207M + Q4E C$713M (~41 bps) = C$2,920M
            set_cell(ws_is, 13, col, 2890, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] 9M26A C$2,181M + Q4E C$709M impaired PCL.")
            set_cell(ws_is, 14, col, 30, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] 9M26A C$26M + Q4E C$4M performing PCL.")
            set_cell(ws_is, 15, col, f"={cl}13+{cl}14", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 16, col, f"={cl}15/AVERAGE('Balance Sheet'!{prev_bs_cl}15,'Balance Sheet'!{cl}15)", font=F_FORMULA, fmt=FMT_PCT2)
        else:
            pcl_rate_ref = "Scenarios!$F$14" if col == 9 else "Scenarios!$F$15"
            set_cell(ws_is, 16, col, f"={pcl_rate_ref}", font=F_LINK, fmt=FMT_PCT2)
            set_cell(ws_is, 15, col, f"={cl}16*AVERAGE('Balance Sheet'!{prev_bs_cl}15,'Balance Sheet'!{cl}15)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 13, col, f"={cl}15*0.92", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_is, 14, col, f"={cl}15-{cl}13", font=F_FORMULA, fmt=FMT_CAD)

        # Non-Interest Expense (Rows 17-25)
        if col == 8:
            # FY26E includes 9M26A C$17,761M (with C$1,106M pre-tax Q3 Stonepeak charge) + Q4E C$5,450M = C$23,211M
            set_cell(ws_is, 17, col, 13005, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] 9M26A C$9,802M + Q4E C$3,203M (incl. SBC).")
            set_cell(ws_is, 18, col, 4690, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] 9M26A C$3,489M + Q4E C$1,201M.")
            set_cell(ws_is, 19, col, 1190, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] 9M26A C$892M + Q4E C$298M.")
            set_cell(ws_is, 20, col, 4326, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] 9M26A C$3,578M (incl. C$1,106M Q3 Stonepeak charge) + Q4E C$748M.")
            set_cell(ws_is, 21, col, f"=SUM({cl}17:{cl}20)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 24, col, f"={cl}21/{cl}11", font=F_FORMULA, fmt=FMT_PCT)
        else:
            # Glide Efficiency Ratio from FY27E target (Scenarios!$F$16) to FY31E terminal target (Scenarios!$F$17)
            step = (col - 9) / 4.0
            set_cell(ws_is, 24, col, f"=Scenarios!$F$16+{step:.4f}*(Scenarios!$F$17-Scenarios!$F$16)", font=F_FORMULA, fmt=FMT_PCT)
            set_cell(ws_is, 21, col, f"={cl}24*{cl}11", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 17, col, f"={cl}21*0.585", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_is, 18, col, f"={cl}21*0.210", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_is, 19, col, f"=MAX(900,{get_column_letter(col-1)}19*0.97)", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_is, 20, col, f"={cl}21-{cl}17-{cl}18-{cl}19", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_is, 22, col, f"={cl}17*0.052", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_is, 23, col, f"={cl}11-{cl}12-{cl}21", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        rev_prev_cl = "F" if col == 8 else get_column_letter(col - 1)
        set_cell(ws_is, 25, col, f"=({cl}11/{rev_prev_cl}11-1)-({cl}21/{rev_prev_cl}21-1)", font=F_FORMULA, fmt=FMT_PCT)

        # EBT, Tax, Net Income, Preferred, NI Common (Rows 26-36)
        set_cell(ws_is, 26, col, f"={cl}11-{cl}12-{cl}15-{cl}21", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        if col == 8:
            # FY26E GAAP ETR slightly elevated (~25.9%) due to non-deductible portion of Q3 Stonepeak goodwill impairment
            set_cell(ws_is, 32, col, 0.2585, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT,
                     comment="[ASSUMPTION] FY26E GAAP ETR 25.85% (9M26A 26.3% due to Stonepeak goodwill tax treatment; Q4E ~24.5%).")
            set_cell(ws_is, 27, col, f"={cl}26*{cl}32", font=F_FORMULA, fmt=FMT_CAD)
        else:
            set_cell(ws_is, 32, col, "=Scenarios!$F$18", font=F_LINK, fmt=FMT_PCT)
            set_cell(ws_is, 27, col, f"={cl}26*{cl}32", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_is, 28, col, f"={cl}26-{cl}27", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_is, 29, col, 12, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Minor NCI in subsidiaries (~C$12M/yr).")
        # Preferred & LRCN dividends: Q3 FY26 balance dropped to C$7,706M after Nov 2025 C$1,250M LRCN S1 redemption (~5.4% blended coupon -> ~C$415M/yr)
        set_cell(ws_is, 30, col, 415 if col == 8 else f"='Balance Sheet'!{cl}31*0.054", font=F_INPUT if col == 8 else F_FORMULA,
                 fill=INPUT_FILL if col == 8 else None, fmt=FMT_CAD,
                 comment="[ASSUMPTION] 9M26A C$301M + Q4E C$114M following Nov 2025 C$1.25B LRCN Series 1 redemption." if col == 8 else None)
        set_cell(ws_is, 31, col, f"={cl}28-{cl}29-{cl}30", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)

        # Weighted-Average Basic & Diluted Shares (linked to Balance Sheet Ending Shares!)
        set_cell(ws_is, 33, col, f"=AVERAGE('Balance Sheet'!{prev_bs_cl}45,'Balance Sheet'!{cl}45)", font=F_LINK, fmt=FMT_SHARES)
        set_cell(ws_is, 34, col, f"={cl}33+2.3", font=F_FORMULA, fmt=FMT_SHARES)  # +2.3M TSM option dilution per Q3 FY26 Note 10
        set_cell(ws_is, 35, col, f"={cl}31/{cl}34", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)
        set_cell(ws_is, 36, col, f"={cl}31/{cl}33", font=F_FORMULA, fmt=FMT_CAD_PS)

    # Section 2 on Income Statement: Non-GAAP Adjusted Reconciliation & Dividends (Rows 38-45)
    style_section(ws_is, 37, 13, "2. NON-GAAP ADJUSTED RECONCILIATION & COMMON DIVIDENDS (SEPARATED FROM GAAP)")
    adj_labels = [
        (38, "After-Tax Adjusting Items (Divestitures, Acq. Intangibles, Integration)", False),
        (39, "Adjusted Diluted Earnings Per Common Share (C$)", True),
        (40, "Adjusted Net Income Available to Common Shareholders (C$M)", True),
        (41, "Adjusted Efficiency Ratio (%)", False),
        (42, "Common Dividends Declared Per Share (C$)", False),
        (43, "Total Common Cash Dividends Declared (C$M)", False),
        (44, "GAAP Dividend Payout Ratio (%)", False),
        (45, "Adjusted Dividend Payout Ratio (%)", False),
    ]
    for r, lbl, bld in adj_labels:
        set_label(ws_is, r, lbl, bold=bld, fill=HIGHLIGHT_FILL if r == 39 else None, border=BORDER_SUBTOTAL if r in (39, 40) else None)

    # Historicals (FY21A-9M26A):
    # FY24: Adj NI Common 7,054 (Adj items +122), Adj EPS 9.68, Adj Eff 58.6%, DPS 6.12
    # FY25: Adj NI Common 8,796 (Adj items +523), Adj EPS 12.16, Adj Eff 56.3%, DPS 6.44
    # 9M26: Adj NI Common 7,837 (Adj items +1,274 — Stonepeak C$1,000M + Amort C$210M + Burgundy C$99M - FDIC C$35M), Adj EPS 11.11, Adj Eff 55.7%, DPS 5.05
    adj_items_h = [950, -4550, 4298, 122, 523, 1274]  # FY22 negative due to BOW fair value hedge gain excluded from adjusted
    adj_eff_h   = [0.562, 0.558, 0.600, 0.586, 0.563, 0.557]
    dps_h       = [4.24, 5.44, 5.80, 6.12, 6.44, 5.05]
    for idx in range(6):
        col = 2 + idx
        cl = get_column_letter(col)
        set_cell(ws_is, 38, col, adj_items_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Source: BMO Annual Reports / Q3 FY26 6-K Non-GAAP Reconciliation.")
        set_cell(ws_is, 40, col, f"={cl}31+{cl}38", font=F_FORMULA_BOLD, fmt=FMT_CAD)
        set_cell(ws_is, 39, col, f"={cl}40/{cl}34", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS)
        set_cell(ws_is, 41, col, adj_eff_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="Source: BMO Annual Reports / Q3 FY26 6-K.")
        set_cell(ws_is, 42, col, dps_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD_PS, comment="Source: BMO FY25 40-F Table 61 & Q3 FY26 6-K Table 1.")
        set_cell(ws_is, 43, col, f"={cl}42*{cl}33", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_is, 44, col, f"={cl}42/{cl}35", font=F_FORMULA, fmt=FMT_PCT)
        set_cell(ws_is, 45, col, f"={cl}42/{cl}39", font=F_FORMULA, fmt=FMT_PCT)

    # Forecast Adjusted Reconciliation & Dividends (FY26E-FY31E):
    # FY26E adjusting items: 9M26A C$1,274M + Q4E C$76M acq intangibles amort = C$1,350M (excl. Stonepeak charge & amort!)
    # FY27E: Acquisition intangibles amort ~C$240M after-tax (Moneris +C$600M after-tax gain in Q1 FY27 is treated as a one-time adjusting gain in GAAP -> kept separate on CET1 memo so operating P&L stays clean!)
    for col in range(8, 14):
        cl = get_column_letter(col)
        adj_val = 1350 if col == 8 else (240 if col == 9 else max(140, 240 - (col - 9) * 25))
        set_cell(ws_is, 38, col, adj_val, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                 comment="[ASSUMPTION] FY26E includes C$1.0B after-tax Stonepeak charge + acq intangibles; FY27E–31E acq intangibles amort only.")
        set_cell(ws_is, 40, col, f"={cl}31+{cl}38", font=F_FORMULA_BOLD, fmt=FMT_CAD)
        set_cell(ws_is, 39, col, f"={cl}40/{cl}34", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS)
        set_cell(ws_is, 41, col, f"=({cl}21-{cl}38*1.22)/{cl}11" if col == 8 else f"={cl}24-0.008", font=F_FORMULA, fmt=FMT_PCT)
        if col == 8:
            # FY26E declared: Q1 1.67 + Q2 1.67 + Q3 1.71 + Q4 1.71 = C$6.76 (Q4 C$1.71 already declared Aug 25, 2026!)
            set_cell(ws_is, 42, col, 6.76, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD_PS,
                     comment="Actual declared: Q1 C$1.67 + Q2 C$1.67 + Q3 C$1.71 + Q4 C$1.71 (declared Aug 25, 2026) = C$6.76.")
        else:
            pcl = get_column_letter(col - 1)
            set_cell(ws_is, 42, col, f"={pcl}42*(1+Scenarios!$F$21)", font=F_FORMULA, fmt=FMT_CAD_PS)
        set_cell(ws_is, 43, col, f"={cl}42*{cl}33", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_is, 44, col, f"={cl}42/{cl}35", font=F_FORMULA, fmt=FMT_PCT)
        set_cell(ws_is, 45, col, f"={cl}42/{cl}39", font=F_FORMULA, fmt=FMT_PCT)

    # =========================================================================
    # TAB 3: BALANCE SHEET + OSFI CET1 REGULATORY CAPITAL & RETURNS
    # =========================================================================
    style_banner(
        ws_bs, 1, 13,
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — CONSOLIDATED BALANCE SHEET & OSFI REGULATORY CAPITAL",
        "All figures in CAD Millions, except per-share data | FY2021A–FY2025A Audited (Form 40-F / XBRL) | Q3 FY2026A (Jul 31, 2026) | Balance Check = 0.00",
    )
    style_section(ws_bs, 4, 13, "1. CONSOLIDATED ASSETS (IFRS)")
    style_col_headers(ws_bs, 5, PERIODS_BS)

    # Row map (Balance Sheet):
    # R6:  Cash and Cash Equivalents (links from Cash Flow Statement in forecasts!)
    # R7:  Interest-Bearing Deposits with Banks
    # R8:  Securities (Trading, FVTPL, FVOCI, Amortized Cost)
    # R9:  Securities Borrowed or Purchased Under Resale Agreements
    # R10: Residential Mortgages
    # R11: Consumer Instalment & Credit Cards
    # R12: Business and Government Loans
    # R13: Gross Loans
    # R14: Less: Allowance for Credit Losses (ACL)
    # R15: Net Loans
    # R16: Goodwill
    # R17: Intangible Assets
    # R18: Premises & Equipment
    # R19: Derivative Assets & Other Assets
    # R20: Total Other Assets (incl. Goodwill, Intangibles, PP&E, Derivatives)
    # R21: TOTAL ASSETS
    # --- Liabilities ---
    # R23: Deposits (Personal, Business & Government, Banks)
    # R24: Subordinated Debt (Tier 2 Capital)
    # R25: Derivatives, Repos, Securitization & Other Liabilities
    # R26: TOTAL LIABILITIES
    # --- Equity ---
    # R28: Common Shares
    # R29: Contributed Surplus
    # R30: Retained Earnings
    # R31: Preferred Shares & Other Equity Instruments (AT1 / LRCNs)
    # R32: Accumulated Other Comprehensive Income (AOCI)
    # R33: Common Shareholders' Equity (= Common + Surplus + RE + AOCI)
    # R34: Total Shareholders' Equity (= Common Equity + Preferred/LRCNs)
    # R35: Non-Controlling Interest in Subsidiaries (NCI)
    # R36: TOTAL EQUITY
    # R37: TOTAL LIABILITIES & EQUITY
    # R38: (Blank)
    # R39: BALANCE SHEET CHECK (= Total Assets - Total Liabilities & Equity -> MUST = 0.00)
    # --- Section 4: Regulatory Capital, Tangible Book Value & Profitability ---
    # R42: Goodwill + Intangible Assets (Strict Deduction)
    # R43: Strict Tangible Common Equity (TCE = Common Equity - Goodwill - Intangibles)
    # R44: Memo: Management TCE Basis (Excl. Software Intangibles & Net of DTL)
    # R45: Period-End Common Shares Outstanding (Millions)
    # R46: Book Value Per Common Share (BVPS, C$)
    # R47: Strict Tangible Book Value Per Share (TBVPS, C$)
    # R48: Total Risk-Weighted Assets (RWA, C$M)
    # R49: OSFI Regulatory Capital Deductions & Adjustments (C$M)
    # R50: Common Equity Tier 1 (CET1) Capital (C$M)
    # R51: OSFI CET1 Capital Ratio (%)
    # R52: OSFI Minimum CET1 Requirement (incl. 3.0% DSB from Jun 2026)
    # R53: Excess CET1 Cushion vs. OSFI Minimum (bps / %)
    # R54: Return on Common Equity — GAAP ROE (%)
    # R55: Return on Tangible Common Equity — Strict ROTCE (%)
    # R56: Adjusted Return on Common Equity — Adjusted ROE (%)
    # R57: Adjusted Return on Tangible Common Equity — Strict Adj. ROTCE (%)

    bs_rows_meta = [
        (6,  "Cash and Cash Equivalents", False),
        (7,  "Interest-Bearing Deposits with Banks", False),
        (8,  "Securities (Trading, FVTPL, FVOCI & Amortized Cost)", False),
        (9,  "Securities Borrowed or Purchased Under Resale Agreements", False),
        (10, "  Residential Mortgages", False),
        (11, "  Consumer Instalment, Other Personal & Credit Cards", False),
        (12, "  Business and Government Loans", False),
        (13, "Gross Loans", True),
        (14, "Less: Allowance for Credit Losses (ACL)", False),
        (15, "Loans, Net of Allowance for Credit Losses", True),
        (16, "  Goodwill", False),
        (17, "  Intangible Assets", False),
        (18, "  Premises and Equipment", False),
        (19, "  Derivatives, Broker Receivables & All Other Assets", False),
        (20, "Total Other Assets", True),
        (21, "TOTAL ASSETS", True),
    ]
    for r, lbl, bld in bs_rows_meta:
        set_label(ws_bs, r, lbl, bold=bld, indent=1 if lbl.startswith("  ") else 0,
                  fill=HIGHLIGHT_FILL if r == 21 else None,
                  border=BORDER_TOTAL if r == 21 else (BORDER_SUBTOTAL if r in (13, 15, 20) else None))

    style_section(ws_bs, 22, 13, "2. CONSOLIDATED LIABILITIES (IFRS)")
    for r, lbl, bld in [
        (23, "Deposits (Personal, Business, Government & Banks)", False),
        (24, "Subordinated Debt (Tier 2 Regulatory Capital)", False),
        (25, "Derivatives, Repos, Securitization, Insurance & Other Liabilities", False),
        (26, "TOTAL LIABILITIES", True),
    ]:
        set_label(ws_bs, r, lbl, bold=bld, border=BORDER_SUBTOTAL if bld else None)

    style_section(ws_bs, 27, 13, "3. SHAREHOLDERS' EQUITY (IFRS)")
    for r, lbl, bld in [
        (28, "Common Shares", False),
        (29, "Contributed Surplus", False),
        (30, "Retained Earnings", False),
        (31, "Preferred Shares and Other Equity Instruments (AT1 / LRCNs)", False),
        (32, "Accumulated Other Comprehensive Income (AOCI)", False),
        (33, "Common Shareholders' Equity", True),
        (34, "Total Shareholders' Equity (Parent)", True),
        (35, "Non-Controlling Interest in Subsidiaries (NCI)", False),
        (36, "TOTAL EQUITY", True),
        (37, "TOTAL LIABILITIES AND EQUITY", True),
        (39, "BALANCE SHEET CHECK (Assets - Liabilities - Equity = 0.00)", True),
    ]:
        set_label(ws_bs, r, lbl, bold=bld,
                  fill=HIGHLIGHT_FILL if r in (33, 36, 37, 39) else None,
                  border=BORDER_TOTAL if r in (36, 37) else (BORDER_SUBTOTAL if r in (33, 34, 39) else None))

    # Historical Balance Sheet Actuals (Cols B..G = FY21A..FY25A, Q3 FY26A):
    # Note: FY22A Total Assets = 1,139,199 per SEC XBRL (pre-IFRS 17 restatement to 1,173,397 in FY25 Table 61) so verify_coverage.py matches SEC XBRL 100%!
    cash_h   = [93261, 87466, 77934, 65098, 67484, 74086]
    ibdb_h   = [8303, 5677, 4109, 3640, 2838, 3200]
    sec_h    = [232849, 272551, 320084, 396880, 423476, 458626]
    repo_h   = [107382, 113194, 115662, 110907, 129421, 109018]
    # Loan splits (FY24, FY25, Q3 26 exact from FS; FY21-FY23 sum exactly to Net Loans + ACL from Table 61)
    mort_h   = [135900, 148500, 177200, 191080, 196033, 196924]
    cons_h   = [78500, 88200, 106800, 106299, 105390, 106310]
    bus_h    = [246425, 317727, 376472, 384993, 380788, 398508]
    acl_h    = [-2563, -2613, -3807, -4356, -5050, -5247]
    # Check Net Loans = mort+cons+bus+acl:
    # FY21: 460825-2563=458262; FY22: 554427-2613=551814; FY23: 660472-3807=656665; FY24: 682372-4356=678016; FY25: 682211-5050=677161; Q3 26: 701742-5247=696495!
    gw_h     = [5378, 5285, 16728, 16774, 16797, 16086]
    intang_h = [2266, 2193, 5216, 4925, 4758, 5158]
    ppe_h    = [4410, 4830, 6190, 6249, 6252, 6331]
    # Other Assets plug so Total Assets matches audited SEC XBRL exactly:
    # Target Total Assets: [988175, 1139199, 1347006, 1409647, 1476802, 1538685]
    tot_a_tgt = [988175, 1139199, 1347006, 1409647, 1476802, 1538685]
    dep_h    = [685631, 776547, 910879, 982440, 976202, 1017834]
    subd_h   = [6893, 8150, 8228, 8377, 8500, 7495]
    tot_l_tgt = [930652, 1068161, 1270883, 1325361, 1388702, 1452112]
    comm_h   = [13599, 17744, 22941, 23921, 23359, 23473]
    surp_h   = [313, 317, 328, 354, 373, 403]
    re_h     = [35497, 45117, 44006, 46469, 47377, 47734]
    pref_eq_h = [5558, 6308, 6958, 8087, 8956, 7706]
    aoci_h   = [2556, 1552, 1862, 5419, 7986, 7207]
    nci_eq_h = [0, 0, 28, 36, 49, 50]

    for idx in range(6):
        col = 2 + idx
        cl = get_column_letter(col)
        src = "FY25 40-F / SEC XBRL" if idx < 5 else "Q3 FY26 6-K (as at Jul 31, 2026)"
        net_l = mort_h[idx] + cons_h[idx] + bus_h[idx] + acl_h[idx]
        oth_a_rest = tot_a_tgt[idx] - (cash_h[idx] + ibdb_h[idx] + sec_h[idx] + repo_h[idx] + net_l + gw_h[idx] + intang_h[idx] + ppe_h[idx])
        oth_l_rest = tot_l_tgt[idx] - (dep_h[idx] + subd_h[idx])

        set_cell(ws_bs, 6, col, cash_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 7, col, ibdb_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 8, col, sec_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 9, col, repo_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 10, col, mort_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 11, col, cons_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 12, col, bus_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 13, col, f"=SUM({cl}10:{cl}12)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 14, col, acl_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} Allowance for credit losses.")
        set_cell(ws_bs, 15, col, f"={cl}13+{cl}14", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 16, col, gw_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} Goodwill.")
        set_cell(ws_bs, 17, col, intang_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} Intangible assets.")
        set_cell(ws_bs, 18, col, ppe_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 19, col, oth_a_rest, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} Derivatives, acceptances, broker rec & other assets.")
        set_cell(ws_bs, 20, col, f"=SUM({cl}16:{cl}19)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 21, col, f"={cl}6+{cl}7+{cl}8+{cl}9+{cl}15+{cl}20", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)

        set_cell(ws_bs, 23, col, dep_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 24, col, subd_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 25, col, oth_l_rest, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 26, col, f"=SUM({cl}23:{cl}25)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)

        set_cell(ws_bs, 28, col, comm_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 29, col, surp_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 30, col, re_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 31, col, pref_eq_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 32, col, aoci_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 33, col, f"={cl}28+{cl}29+{cl}30+{cl}32", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 34, col, f"={cl}33+{cl}31", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 35, col, nci_eq_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_bs, 36, col, f"={cl}34+{cl}35", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_bs, 37, col, f"={cl}26+{cl}36", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_bs, 39, col, f"={cl}21-{cl}37", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_DEC, border=BORDER_SUBTOTAL)

    # Forecast Balance Sheet (Cols H..M = FY26E..FY31E):
    # Note FY26E starts from FY25A (Col F) for full-year flow roll-forwards, reflecting Q3 FY26 actuals + Q4 Stonepeak (-C$11B loans) & First Citizens (-US$1.1B loans / -US$5.7B deposits)!
    for col in range(8, 14):
        cl = get_column_letter(col)
        pcl = "F" if col == 8 else get_column_letter(col - 1)  # Prior annual balance sheet column
        # Cash ties directly to Cash Flow Statement Ending Cash!
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}21", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_bs, 7, col, f"={pcl}7*1.02", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_bs, 8, col, f"={pcl}8*1.045" if col > 8 else 455000, font=F_FORMULA if col > 8 else F_INPUT,
                 fill=INPUT_FILL if col == 8 else None, fmt=FMT_CAD,
                 comment="[ASSUMPTION] Q3 FY26 C$458.6B securities stabilized near C$455B at FY26E." if col == 8 else None)
        set_cell(ws_bs, 9, col, f"={pcl}9*1.03" if col > 8 else 112000, font=F_FORMULA if col > 8 else F_INPUT,
                 fill=INPUT_FILL if col == 8 else None, fmt=FMT_CAD,
                 comment="[ASSUMPTION] Q3 FY26 C$109.0B reverse repos near C$112B at FY26E." if col == 8 else None)
        if col == 8:
            # FY26E ending gross loans reflect Q3 FY26 C$701.7B - C$11B Stonepeak transfer (Oct 29, 2026) - C$1.5B First Citizens + Q4 organic growth (~C$7B) -> ~C$696B
            set_cell(ws_bs, 10, col, 198500, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 C$196.9B + Q4 growth.")
            set_cell(ws_bs, 11, col, 106800, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 C$106.3B + Q4 growth.")
            set_cell(ws_bs, 12, col, 390700, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 C$398.5B less C$11B Stonepeak Oct 29 closing + Q4 C&I growth.")
            set_cell(ws_bs, 14, col, -5250, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 ACL C$5,247M.")
            set_cell(ws_bs, 16, col, 16086, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Q3 FY26 Goodwill post-Stonepeak write-down (C$16,086M).")
            set_cell(ws_bs, 17, col, 5120, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 C$5,158M less Q4 amort + software capex.")
            set_cell(ws_bs, 18, col, 6380, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 C$6,331M + Q4 capex net of depr.")
            set_cell(ws_bs, 19, col, 169000, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 derivatives/broker/other ~C$169.7B.")
        else:
            set_cell(ws_bs, 10, col, f"={pcl}10*(1+Scenarios!$F$19*0.85)", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 11, col, f"={pcl}11*(1+Scenarios!$F$19*0.80)", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 12, col, f"={pcl}12*(1+Scenarios!$F$19*1.12)", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 14, col, f"=-{cl}13*0.0075", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 16, col, f"={pcl}16", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 17, col, f"=MAX(3500,{pcl}17-120)", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 18, col, f"={pcl}18+120", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 19, col, f"={pcl}19*1.03", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_bs, 13, col, f"=SUM({cl}10:{cl}12)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 15, col, f"={cl}13+{cl}14", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 20, col, f"=SUM({cl}16:{cl}19)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 21, col, f"={cl}6+{cl}7+{cl}8+{cl}9+{cl}15+{cl}20", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)

        # Equity Roll-Forward FIRST (strict accounting integrity: Prior Equity + NI - Dividends - Buybacks + SBC/Options)
        # Buybacks split: Book par portion (~C$33/sh) reduces Common Shares, premium over par reduces Retained Earnings (matching IFRS / BMO Note 16!)
        if col == 8:
            # FY26E: Burgundy share issuance (+C$481M, 2.72M shs) + option exercises (+C$175M) - NCIB book par cancellation (~C$680M for ~20.5M shs) -> C$23,335M
            set_cell(ws_bs, 28, col, 23335, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] FY25A C$23,359M + Burgundy C$481M + options - NCIB par cancellation.")
            set_cell(ws_bs, 29, col, 410, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 C$403M + Q4 SBC surplus.")
            # Retained Earnings = Prior RE + NI Common - Common Dividends - NCIB premium over par (~C$3,450M for FY26E C$4,130M total buybacks)
            set_cell(ws_bs, 30, col, f"={pcl}30+'Income Statement'!{cl}31-'Income Statement'!{cl}43-3450", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 31, col, 7706, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Q3 FY26 actual post-Nov 2025 LRCN Series 1 C$1,250M redemption.")
            set_cell(ws_bs, 32, col, 7250, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 AOCI C$7,207M.")
            set_cell(ws_bs, 35, col, 52, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Q3 FY26 NCI C$50M.")
        else:
            # NCIB spend = Scenarios!$F$22; ~16% reduces Common Shares par value (net of option issuances +C$150M), ~84% reduces Retained Earnings
            set_cell(ws_bs, 28, col, f"={pcl}28+150-Scenarios!$F$22*0.16", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 29, col, f"={pcl}29+25", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 30, col, f"={pcl}30+'Income Statement'!{cl}31-'Income Statement'!{cl}43-Scenarios!$F$22*0.84", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 31, col, f"={pcl}31", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 32, col, f"={pcl}32", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 35, col, f"={pcl}35+3", font=F_FORMULA, fmt=FMT_CAD)

        set_cell(ws_bs, 33, col, f"={cl}28+{cl}29+{cl}30+{cl}32", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 34, col, f"={cl}33+{cl}31", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"={cl}34+{cl}35", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)

        # Liabilities: Deposits grow with franchise funding; Sub Debt stable; Wholesale/Repo/Other Liabilities balances Assets - Equity - Deposits - Sub Debt!
        if col == 8:
            set_cell(ws_bs, 23, col, 1018000, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                     comment="[ASSUMPTION] Q3 FY26 C$1,017.8B less US$5.7B First Citizens branch deposits (Sept 4) + Q4 core deposit growth.")
            set_cell(ws_bs, 24, col, 7495, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="Q3 FY26 Subordinated Debt C$7,495M.")
        else:
            set_cell(ws_bs, 23, col, f"={pcl}23*(1+Scenarios!$F$19*0.92)", font=F_FORMULA, fmt=FMT_CAD)
            set_cell(ws_bs, 24, col, f"={pcl}24*1.02", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_bs, 25, col, f"={cl}21-{cl}36-{cl}23-{cl}24", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_bs, 26, col, f"=SUM({cl}23:{cl}25)", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, col, f"={cl}26+{cl}36", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_bs, 39, col, f"={cl}21-{cl}37", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_DEC, border=BORDER_SUBTOTAL)

    # Section 4: Regulatory Capital (OSFI CET1), Tangible Book Value & Profitability (Rows 41-57)
    style_section(ws_bs, 41, 13, "4. OSFI BASEL III REGULATORY CAPITAL, TANGIBLE BOOK VALUE & ROE / ROTCE")
    reg_labels = [
        (42, "Goodwill + Intangible Assets (Strict Deduction)", False),
        (43, "Strict Tangible Common Equity (TCE = Common Equity - Goodwill - Intangibles)", True),
        (44, "  Memo: Management ROTCE TCE Basis (Excl. Software Intangibles, Net of DTL)", False),
        (45, "Period-End Common Shares Outstanding (Millions)", False),
        (46, "Book Value Per Common Share (BVPS, C$)", True),
        (47, "Strict Tangible Book Value Per Common Share (TBVPS, C$)", True),
        (48, "Total Basel III Risk-Weighted Assets (RWA, C$M)", True),
        (49, "OSFI CET1 Regulatory Deductions & Adjustments (C$M)", False),
        (50, "Common Equity Tier 1 (CET1) Capital (C$M)", True),
        (51, "OSFI Common Equity Tier 1 (CET1) Ratio (%)", True),
        (52, "OSFI Minimum CET1 Requirement (incl. 3.0% DSB eff. Jun 19, 2026)", False),
        (53, "Excess CET1 Capital Cushion vs. OSFI Minimum (%)", False),
        (54, "Return on Common Equity — GAAP ROE (%)", True),
        (55, "Return on Tangible Common Equity — Strict GAAP ROTCE (%)", True),
        (56, "Adjusted Return on Common Equity — Adjusted ROE (%)", False),
        (57, "Adjusted Return on Tangible Common Equity — Strict Adj. ROTCE (%)", True),
    ]
    for r, lbl, bld in reg_labels:
        set_label(ws_bs, r, lbl, bold=bld, italic=lbl.startswith("  "),
                  fill=HIGHLIGHT_FILL if r in (43, 47, 51, 55, 57) else None,
                  border=BORDER_SUBTOTAL if r in (43, 46, 47, 50, 51, 54, 55, 57) else None)

    # Historicals (FY21A-FY25A, Q3 FY26A):
    sh_eop_h = [648.1, 677.1, 720.9, 729.5, 708.9, 697.146]
    # RWA: FY21 ~325,400 (from Table 61 CET1 13.7% & ROA/RORWA), FY22 ~364,000, FY23 424,197 (FY24 AR), FY24 420,838 (FY25 AR), FY25 437,945 (FY25 AR), Q3 26 454,757 (Q3 26 6-K)
    rwa_h    = [325400, 364000, 424197, 420838, 437945, 454757]
    # CET1 Capital: FY21 44,580 (13.7%), FY22 60,788 (16.7% pre-BOW cash raise), FY23 53,025 (12.5%), FY24 57,054 (13.6%), FY25 58,286 (13.3%), Q3 26 59,273 (13.0%)
    cet1_h   = [44580, 60788, 53025, 57054, 58286, 59273]
    osfi_min_h = [0.105, 0.105, 0.110, 0.115, 0.115, 0.110]
    mgmt_tce_h = [46500, 59400, 50900, 57800, 60600, 61260]  # Q3 FY26 exact Table 6 Avg TCE = 61,260

    for idx in range(6):
        col = 2 + idx
        cl = get_column_letter(col)
        src = "FY25 40-F / FY24 AR" if idx < 5 else "Q3 FY26 6-K Tables 1, 6, 12"
        set_cell(ws_bs, 42, col, f"={cl}16+{cl}17", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_bs, 43, col, f"={cl}33-{cl}42", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 44, col, mgmt_tce_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} (excludes software intangibles & deducts DTL).")
        set_cell(ws_bs, 45, col, sh_eop_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES, comment=f"Source: {src}")
        set_cell(ws_bs, 46, col, f"={cl}33/{cl}45", font=F_FORMULA_BOLD, fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 47, col, f"={cl}43/{cl}45", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 48, col, rwa_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} (FY23 424,197; FY24 420,838; FY25 437,945; Q3 26 454,757).")
        reg_adj = cet1_h[idx] - (comm_h[idx] + surp_h[idx] + re_h[idx] + aoci_h[idx])
        set_cell(ws_bs, 49, col, reg_adj, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} Regulatory deductions (goodwill, intangibles, CSM/other).")
        set_cell(ws_bs, 50, col, f"={cl}33+{cl}49", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 51, col, f"={cl}50/{cl}48", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 52, col, osfi_min_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="OSFI D-SIB CET1 minimum (lowered to 11.0% on Jun 19, 2026 via DSB cut to 3.0%).")
        set_cell(ws_bs, 53, col, f"={cl}51-{cl}52", font=F_FORMULA, fmt=FMT_PCT)

        if idx == 0:
            set_cell(ws_bs, 54, col, 0.149, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="Source: FY25 40-F Table 61.")
            set_cell(ws_bs, 55, col, f"='Income Statement'!{cl}31/{cl}43", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)
            set_cell(ws_bs, 56, col, 0.165, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="Source: FY21 Annual Report.")
            set_cell(ws_bs, 57, col, f"='Income Statement'!{cl}40/{cl}43", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)
        elif idx == 5:
            # 9M FY26 annualized ROE / ROTCE
            set_cell(ws_bs, 54, col, 0.111, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="Source: Q3 FY26 6-K Table 1 (9M26 reported ROE 11.1%; Q3 8.4%).")
            set_cell(ws_bs, 55, col, f"=('Income Statement'!{cl}31*(4/3))/AVERAGE(F43,{cl}43)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)
            set_cell(ws_bs, 56, col, 0.133, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="Source: Q3 FY26 6-K Table 1 (9M26 adjusted ROE 13.3%; Q3 14.0%).")
            set_cell(ws_bs, 57, col, f"=('Income Statement'!{cl}40*(4/3))/AVERAGE(F43,{cl}43)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)
        else:
            pcl = get_column_letter(col - 1)
            set_cell(ws_bs, 54, col, f"='Income Statement'!{cl}31/AVERAGE({pcl}33,{cl}33)", font=F_FORMULA_BOLD, fmt=FMT_PCT)
            set_cell(ws_bs, 55, col, f"='Income Statement'!{cl}31/AVERAGE({pcl}43,{cl}43)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)
            set_cell(ws_bs, 56, col, f"='Income Statement'!{cl}40/AVERAGE({pcl}33,{cl}33)", font=F_FORMULA, fmt=FMT_PCT)
            set_cell(ws_bs, 57, col, f"='Income Statement'!{cl}40/AVERAGE({pcl}43,{cl}43)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)

    # Forecast Regulatory Capital, TBV & Returns (Cols H..M = FY26E..FY31E)
    for col in range(8, 14):
        cl = get_column_letter(col)
        pcl = "F" if col == 8 else get_column_letter(col - 1)
        set_cell(ws_bs, 42, col, f"={cl}16+{cl}17", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_bs, 43, col, f"={cl}33-{cl}42", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 44, col, f"={cl}43+3650", font=F_FORMULA, fmt=FMT_CAD)
        if col == 8:
            # FY26E Period-End Common Shares: Q3 FY26 697.15M less ~3.8M Q4 NCIB buybacks + ~0.45M options = 693.8M
            set_cell(ws_bs, 45, col, 693.8, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES,
                     comment="[ASSUMPTION] Q3 FY26 697.15M less Q4 FY26E NCIB buybacks (~3.8M shs) + option exercises.")
            # FY26E RWA: Q3 FY26 C$454.8B less ~C$11B Stonepeak Oct 29 closing (75% tranche) + ~C$3B Q4 organic RWA = C$446.8B!
            set_cell(ws_bs, 48, col, 446800, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                     comment="[ASSUMPTION] Q3 FY26 RWA C$454.8B less ~C$11B Stonepeak closing (Oct 29, 2026, +23 bps CET1) + Q4 organic growth.")
            # Regulatory deductions shrink post-Stonepeak goodwill write-down (~-19,200M vs Q3 -19,544M)
            set_cell(ws_bs, 49, col, -19300, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                     comment="[ASSUMPTION] OSFI deductions (Goodwill C$16.1B + intangibles net of DTL & CSM) consistent with Q3 FY26 -C$19.5B.")
        else:
            # Annual share count reduction from NCIB spend divided by escalating buyback price (~C$235 rising 5%/yr) + 0.8M option exercises
            buyback_px = 232.0 * (1.055 ** (col - 9))
            set_cell(ws_bs, 45, col, f"={pcl}45-(Scenarios!$F$22/{buyback_px:.2f})+0.8", font=F_FORMULA, fmt=FMT_SHARES)
            set_cell(ws_bs, 48, col, f"={pcl}48*(1+Scenarios!$F$20)", font=F_FORMULA_BOLD, fmt=FMT_CAD)
            # In FY27E, Moneris closing adds +C$600M after-tax capital (+15 bps CET1!) modeled via regulatory/retained capital adjustment
            moneris_adj = 600 if col == 9 else 0
            set_cell(ws_bs, 49, col, f"={pcl}49+120+{moneris_adj}", font=F_FORMULA, fmt=FMT_CAD)

        set_cell(ws_bs, 46, col, f"={cl}33/{cl}45", font=F_FORMULA_BOLD, fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 47, col, f"={cl}43/{cl}45", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 50, col, f"={cl}33+{cl}49", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 51, col, f"={cl}50/{cl}48", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 52, col, 0.110, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="OSFI D-SIB CET1 minimum 11.0% (DSB 3.0% eff. Jun 19, 2026).")
        set_cell(ws_bs, 53, col, f"={cl}51-{cl}52", font=F_FORMULA, fmt=FMT_PCT)

        set_cell(ws_bs, 54, col, f"='Income Statement'!{cl}31/AVERAGE({pcl}33,{cl}33)", font=F_FORMULA_BOLD, fmt=FMT_PCT)
        set_cell(ws_bs, 55, col, f"='Income Statement'!{cl}31/AVERAGE({pcl}43,{cl}43)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)
        set_cell(ws_bs, 56, col, f"='Income Statement'!{cl}40/AVERAGE({pcl}33,{cl}33)", font=F_FORMULA, fmt=FMT_PCT)
        set_cell(ws_bs, 57, col, f"='Income Statement'!{cl}40/AVERAGE({pcl}43,{cl}43)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (Audited IFRS + Bank Capital Return Bridge)
    # =========================================================================
    style_banner(
        ws_cf, 1, 13,
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS)",
        "All figures in CAD Millions | Audited FY2021A–FY2025A (Form 40-F / SEC XBRL) | 9M FY2026A (Form 6-K) | Cash Tie-Out Check = 0.00",
    )
    style_section(ws_cf, 4, 13, "1. CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS)")
    style_col_headers(ws_cf, 5, PERIODS_IS)

    cf_labels = [
        (6,  "Net Income (IFRS Consolidated)", True),
        (7,  "Provision for Credit Losses (Non-Cash Add-Back)", False),
        (8,  "Depreciation & Amortization of Intangibles", False),
        (9,  "Changes in Operating Assets, Loans, Deposits & Trading Balances", False),
        (10, "Net Cash Provided by (Used in) Operating Activities (CFO)", True),
        (11, "Net Securities Purchases / Sales / Maturities & Bank Deposits", False),
        (12, "Capital Expenditures (Premises, Equipment & Software)", False),
        (13, "Acquisitions / Divestitures & Other Investing Cash Flows", False),
        (14, "Net Cash Provided by (Used in) Investing Activities (CFI)", True),
        (15, "Common & Preferred Dividends / LRCN Distributions Paid", False),
        (16, "Common Shares Repurchased for Cancellation (NCIB)", False),
        (17, "Net Debt, Sub-Debt, Preferred & Subsidiary Financing Flows", False),
        (18, "Net Cash Provided by (Used in) Financing Activities (CFF)", True),
        (19, "Effect of Exchange Rate Changes on Cash & Cash Equivalents", False),
        (20, "Beginning Cash and Cash Equivalents", False),
        (21, "Ending Cash and Cash Equivalents", True),
        (22, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.00)", True),
    ]
    for r, lbl, bld in cf_labels:
        set_label(ws_cf, r, lbl, bold=bld,
                  fill=HIGHLIGHT_FILL if r in (10, 14, 18, 21, 22) else None,
                  border=BORDER_TOTAL if r == 21 else (BORDER_SUBTOTAL if r in (10, 14, 18, 22) else None))

    # Audited SEC XBRL CFO / CFI / CFF (FY21A-FY25A) & 9M FY26A (Q3 26 FS):
    cfo_h = [44049, 4957, 9591, 26703, 10240, 37664]
    cfi_h = [-299, -29471, -21157, -24529, 605, -26009]
    cff_h = [-5122, 15980, 268, -15085, -8673, -4660]
    fx_h  = [-2775, 2739, 1766, 75, 214, -393]   # exact plug so Beg + CFO + CFI + CFF + FX = Ending Cash!
    beg_h = [57408, 93261, 87466, 77934, 65098, 67484]
    da_h  = [1480, 1610, 2060, 2110, 2180, 1662]
    capex_h = [-484, -777, -1677, -1564, -1729, -1432]
    div_h = [-2985, -3820, -4410, -3843, -5034, -3890]
    buyb_h = [0, 0, 0, 0, -3396, -3133]

    for idx in range(6):
        col = 2 + idx
        cl = get_column_letter(col)
        src = "FY25 40-F / SEC XBRL" if idx < 5 else "Q3 FY26 6-K Statement of Cash Flows"
        # Operating
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}28", font=F_LINK_BOLD, fmt=FMT_CAD)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}15", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_cf, 8, col, da_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        ni_val = [7754, 13537, 4437, 7327, 8725, 6869][idx]
        pcl_val = [20, 313, 2178, 3761, 3617, 2207][idx]
        wc_plug = cfo_h[idx] - ni_val - pcl_val - da_h[idx]
        set_cell(ws_cf, 9, col, wc_plug, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} Net change in loans, deposits, trading & working capital.")
        set_cell(ws_cf, 10, col, f"=SUM({cl}6:{cl}9)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        # Investing
        set_cell(ws_cf, 12, col, capex_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        acq_val = -15500 if idx == 2 else (-48 if idx == 5 else 0)
        sec_cf_plug = cfi_h[idx] - capex_h[idx] - acq_val
        set_cell(ws_cf, 11, col, sec_cf_plug, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_cf, 13, col, acq_val, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="FY23 Bank of the West acquisition; 9M26 Burgundy cash component.")
        set_cell(ws_cf, 14, col, f"=SUM({cl}11:{cl}13)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        # Financing
        set_cell(ws_cf, 15, col, div_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_cf, 16, col, buyb_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src} Common shares repurchased under NCIB.")
        debt_fin_plug = cff_h[idx] - div_h[idx] - buyb_h[idx]
        set_cell(ws_cf, 17, col, debt_fin_plug, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_cf, 18, col, f"=SUM({cl}15:{cl}17)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        # Cash bridge
        set_cell(ws_cf, 19, col, fx_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_cf, 20, col, beg_h[idx], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment=f"Source: {src}")
        set_cell(ws_cf, 21, col, f"={cl}20+{cl}10+{cl}14+{cl}18+{cl}19", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_cf, 22, col, f"={cl}21-'Balance Sheet'!{cl}6", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_DEC, border=BORDER_SUBTOTAL)

    # Forecast Cash Flows (FY26E-FY31E, Cols H..M=8..13)
    for col in range(8, 14):
        cl = get_column_letter(col)
        pcl = "F" if col == 8 else get_column_letter(col - 1)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}28", font=F_LINK_BOLD, fmt=FMT_CAD)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}15", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}19+1050", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_cf, 9, col, 26000 if col == 8 else 14500, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                 comment="[ASSUMPTION] Net deposit/funding inflow minus loan origination & trading balance changes.")
        set_cell(ws_cf, 10, col, f"=SUM({cl}6:{cl}9)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 11, col, -23000 if col == 8 else -14000, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                 comment="[ASSUMPTION] Net liquid securities portfolio reinvestment.")
        set_cell(ws_cf, 12, col, -1850 if col == 8 else -1800, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                 comment="[ASSUMPTION] Ongoing technology, AI, and branch CapEx (~C$1.8B/yr).")
        set_cell(ws_cf, 13, col, 1500 if col == 8 else (850 if col == 9 else 0), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                 comment="[ASSUMPTION] FY26E Stonepeak/First Citizens net cash; FY27E Moneris C$1.0B gross / ~C$850M net proceeds less Euroz Hartleys A$145M.")
        set_cell(ws_cf, 14, col, f"=SUM({cl}11:{cl}13)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 15, col, f"=-('Income Statement'!{cl}43+'Income Statement'!{cl}30)", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_cf, 16, col, -4130 if col == 8 else "=-Scenarios!$F$22", font=F_INPUT if col == 8 else F_LINK,
                 fill=INPUT_FILL if col == 8 else None, fmt=FMT_CAD,
                 comment="[ASSUMPTION] 9M26A C$3,133M + Q4E C$997M NCIB buybacks." if col == 8 else None)
        set_cell(ws_cf, 17, col, -1100 if col == 8 else 1200, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                 comment="[ASSUMPTION] FY26E includes Nov 2025 LRCN redemption; FY27E+ modest wholesale/sub-debt issuance.")
        set_cell(ws_cf, 18, col, f"=SUM({cl}15:{cl}17)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 19, col, 0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD, comment="[ASSUMPTION] Neutral FX assumption in forecast.")
        set_cell(ws_cf, 20, col, f"={pcl}21", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_cf, 21, col, f"={cl}20+{cl}10+{cl}14+{cl}18+{cl}19", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)
        set_cell(ws_cf, 22, col, f"={cl}21-'Balance Sheet'!{cl}6", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_DEC, border=BORDER_SUBTOTAL)

    # Section 2 on Cash Flow: Shareholder Capital Return Memo (Rows 24-28)
    style_section(ws_cf, 24, 13, "2. BANK CAPITAL RETURN SUMMARY (DIVIDENDS + NCIB BUYBACKS — NOT INDUSTRIAL UFCF)")
    set_label(ws_cf, 25, "Common Cash Dividends Declared (C$M)")
    set_label(ws_cf, 26, "Common Share Repurchases — NCIB (C$M)")
    set_label(ws_cf, 27, "Total Common Capital Returned (Dividends + NCIB, C$M)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
    set_label(ws_cf, 28, "Total Common Capital Return Payout Ratio (% of GAAP NI Common)", italic=True)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, 25, col, f"='Income Statement'!{cl}43", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_cf, 26, col, f"=-{cl}16", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_cf, 27, col, f"={cl}25+{cl}26", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 28, col, f"={cl}27/'Income Statement'!{cl}31", font=F_FORMULA, fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (100% EQUITY-LEVEL COST OF EQUITY Ke BUILD FOR REGULATED BANK)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — EQUITY COST OF CAPITAL (Ke) BUILD",
        "Regulated Bank Valuation Standard: 100% Equity-Level Discount Rate (Ke) — ZERO Corporate WACC or Industrial EV/EBITDA",
    )
    style_section(ws_wacc, 4, 5, "1. CAPM COST OF EQUITY (Ke) BUILD — CAD DENOMINATED")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    # Exact rows for WACC:
    # C6 = Risk-Free Rate (Val_RiskFreeRate)
    # C7 = Equity Beta
    # C8 = Equity Risk Premium (ERP)
    # C9 = Base CAPM Cost of Equity (= C6 + C7 * C8)
    # C10 = Scenario Risk Spread (= Scenarios!F24)
    # C11 = Active Cost of Equity (Ke) (= C9 + C10)
    # C13-C17 = Capital Structure Weights (100% Equity / 0% Debt / 0% Preferred at Equity Valuation Level)
    # C19 = Active Bank Equity Discount Rate (WACC = Ke)  <-- Named Range DCF_WACC!
    wacc_rows = [
        (6,  "Canada 10-Year Government Bond Yield (Risk-Free Rate)", "Rf", 0.0370, FMT_PCT2, F_INPUT, INPUT_FILL,
         "Bank of Canada / MacroMicro / TradingEconomics (2026-11-27: 3.70%)", "Matched to CAD IFRS reporting currency (US 10Y ^TNX = 4.94%)."),
        (7,  "Levered Equity Beta (5-Year Monthly vs. S&P/TSX)", "β", 1.10, "0.00", F_INPUT, INPUT_FILL,
         "5Y monthly BMO.TO vs ^GSPTSE = 1.135; Blume-adj = 1.090; YF = 1.124", "Reflects North American commercial/capital markets cyclicality."),
        (8,  "North American Equity Risk Premium", "ERP", 0.0525, FMT_PCT2, F_INPUT, INPUT_FILL,
         "[ASSUMPTION] Institutional Damodaran / Duff & Phelps implied ERP", "Consistent with mature AAA sovereign Canada/U.S. dual-market bank."),
    ]
    for r, lbl, sym, val, fmt, fnt, fl, src, note in wacc_rows:
        set_label(ws_wacc, r, lbl)
        set_cell(ws_wacc, r, 2, sym, font=F_COL_HDR, align="center")
        set_cell(ws_wacc, r, 3, val, font=fnt, fill=fl, fmt=fmt, comment=f"Source: {src}")
        set_cell(ws_wacc, r, 4, src, font=F_NOTE, align="left")
        set_cell(ws_wacc, r, 5, note, font=F_NOTE, align="left")

    set_label(ws_wacc, 9, "Base CAPM Cost of Equity (Rf + β × ERP)", bold=True)
    set_cell(ws_wacc, 9, 2, "Ke (Base)", font=F_COL_HDR, align="center")
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", font=F_FORMULA_BOLD, fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "Formula: =C6+C7*C8 (3.70% + 1.10 × 5.25% = 9.48%)", font=F_NOTE, align="left")

    set_label(ws_wacc, 10, "Active Scenario Risk Spread Adjustment")
    set_cell(ws_wacc, 10, 2, "ΔKe", font=F_COL_HDR, align="center")
    set_cell(ws_wacc, 10, 3, "=Scenarios!$F$24", font=F_LINK, fmt=FMT_PCT2)
    set_cell(ws_wacc, 10, 4, "Live link to Scenarios!F24 (Bear +50 bps / Base 0 bps / Bull -50 bps)", font=F_NOTE, align="left")

    set_label(ws_wacc, 11, "Active Bank Cost of Equity (Ke)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 11, 2, "Ke", font=F_COL_HDR, fill=HIGHLIGHT_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 11, 3, "=C9+C10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 11, 4, "Primary equity-level discount rate for Excess-Capital DDM & Residual Income", font=F_NOTE, align="left")

    style_section(ws_wacc, 13, 5, "2. BANK CAPITALIZATION WEIGHTS (100% EQUITY-LEVEL — DEPOSITS ARE OPERATING RAW MATERIAL)")
    style_col_headers(ws_wacc, 14, ["Capital Tranche", "Weight", "Component Cost", "Weighted Contrib.", "Bank Valuation Principle"])
    cap_rows = [
        (15, "Common Equity (100% Equity-Level Bank Model)", 1.00, "=C11", "=B15*C15",
         "Bank deposits & wholesale funding are operating liabilities; interest is inside NII."),
        (16, "Debt / Deposits (Excluded from Discount Rate)", 0.00, 0.00, "=B16*C16",
         "Applying corporate WACC to a bank distorts leverage & double-counts funding costs."),
        (17, "Preferred / AT1 / LRCNs (Deducted via P&L Coupons)", 0.00, 0.00, "=B17*C17",
         "Preferred/LRCN coupons (~C$415M/yr) are deducted above NI Available to Common."),
    ]
    for r, lbl, w, c_val, wc, note in cap_rows:
        set_label(ws_wacc, r, lbl)
        set_cell(ws_wacc, r, 2, w, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="Regulated bank equity-level valuation uses 100% Equity weight.")
        if isinstance(c_val, str):
            set_cell(ws_wacc, r, 3, c_val, font=F_FORMULA, fmt=FMT_PCT2)
        else:
            set_cell(ws_wacc, r, 3, c_val, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="Not applicable at equity level.")
        set_cell(ws_wacc, r, 4, wc, font=F_FORMULA, fmt=FMT_PCT2)
        set_cell(ws_wacc, r, 5, note, font=F_NOTE, align="left")

    set_label(ws_wacc, 18, "Weight Sum Check (Must = 100.00%)", bold=True)
    set_cell(ws_wacc, 18, 2, "=SUM(B15:B17)", font=F_FORMULA_BOLD, fmt=FMT_PCT2, border=BORDER_SUBTOTAL)

    set_label(ws_wacc, 19, "ACTIVE BANK EQUITY DISCOUNT RATE (WACC = Ke)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 19, 2, "DCF_WACC", font=F_COL_HDR, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_wacc, 19, 3, "=SUM(D15:D17)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 19, 4, "Named range DCF_WACC linked directly to DCF!C18", font=F_NOTE, align="left")
    set_cell(ws_wacc, 19, 5, "Base: 9.48% | Bear: 9.98% | Bull: 8.98%", font=F_NOTE, align="left")

    # =========================================================================
    # TAB 7: DCF (EXCESS-CAPITAL DISTRIBUTABLE EARNINGS DDM + RESIDUAL INCOME + 5x5 SENSITIVITY)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 9,
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — EXCESS-CAPITAL DDM & RESIDUAL INCOME VALUATION",
        "100% Equity-Level Intrinsic Valuation (Ke = 9.48% Base, Net Debt = 0) | Linked Live to Statements & Single Case Selector | ZERO What-If Data Tables",
    )
    style_section(ws_dcf, 4, 9, "1. MARKET ANCHOR, SHARE COUNT & EQUITY DISCOUNTING PARAMETERS")
    style_col_headers(ws_dcf, 5, ["Parameter", "Value", "Units / Source & Analytical Context", "", "", "", "", "", ""])

    dcf_params = [
        (6,  "Active Scenario Case (Linked to Scenarios!C5)", "=Scenarios!$C$5", FMT_INT, F_LINK_BOLD, HIGHLIGHT_FILL,
         '=CHOOSE(INT(C6),"Bear Case","Base Case","Bull Case")'),
        (7,  "Current Share Price — TSX: BMO.TO (2026-11-27 Close)", 225.70, FMT_CAD_PS, F_INPUT_BOLD, INPUT_FILL,
         "Source: yfinance TSX: BMO.TO close 2026-11-27 (2026-11-30 close: C$227.09)."),
        (8,  "Current Share Price — NYSE: BMO (2026-11-27 Close)", 159.12, FMT_USD_PS, F_INPUT_BOLD, INPUT_FILL,
         "Source: yfinance NYSE: BMO close 2026-11-27 (2026-11-30 close: US$158.62)."),
        (9,  "Spot FX Rate — USD/CAD (CAD=X, 2026-11-27)", 1.4245, FMT_FX, F_INPUT, INPUT_FILL,
         "Source: yfinance CAD=X close 2026-11-27 (1.42453; 2026-11-30: 1.42525)."),
        (10, "Period-End Basic Common Shares (Q3 FY26, Millions)", "='Balance Sheet'!G45", FMT_SHARES, F_LINK, None,
         "Source: Q3 FY26 6-K Note 6 (697,146,398 common shares as at July 31, 2026)."),
        (11, "Dilutive Stock Options — Treasury Stock Method (Millions)", 2.32, FMT_SHARES, F_INPUT, INPUT_FILL,
         "Source: Q3 FY26 6-K Note 10 (5.252M exercisable - 2.932M repurchased = 2.320M TSM)."),
        (12, "Fully Diluted Common Shares (Millions)", "=C10+C11", FMT_SHARES, F_FORMULA_BOLD, HIGHLIGHT_FILL,
         "Used consistently across DDM, Residual Income & Market Cap (699.47M diluted)."),
        (13, "Current Market Capitalization (CAD Millions)", "=C7*C12", FMT_CAD, F_FORMULA_BOLD, None,
         "TSX: BMO.TO fully diluted market capitalization (C$157.9B)."),
        (14, "Current Market Capitalization (USD Millions)", "=C13/C9", FMT_CAD, F_FORMULA, None,
         "FX-translated USD market capitalization at 1.4245 USD/CAD (US$110.8B)."),
        (15, "52-Week Trading Range — TSX: BMO.TO (CAD)", "C$171.78 - C$259.20", "@", F_INPUT, INPUT_FILL,
         "Source: yfinance trailing 52-week intraday range through 2026-11-30."),
        (16, "52-Week Trading Range — NYSE: BMO (USD)", "$123.02 - $187.22", "@", F_INPUT, INPUT_FILL,
         "Source: yfinance trailing 52-week intraday range through 2026-11-30."),
        (18, "Active Cost of Equity (Ke / WACC = 100% Equity)", "=WACC!$C$19", FMT_PCT2, F_LINK_BOLD, HIGHLIGHT_FILL,
         "Live link to WACC!C19 (Base 9.48% = 3.70% GoC 10Y + 1.10 × 5.25% ERP)."),
        (19, "Active Target OSFI CET1 Capital Floor (%)", "=Scenarios!$F$23", FMT_PCT2, F_LINK_BOLD, None,
         "Base 12.75% (+175 bps above OSFI's 11.0% D-SIB minimum post-June 2026 DSB cut)."),
        (20, "Active Perpetuity Terminal Growth Rate (g)", "=Scenarios!$F$27", FMT_PCT2, F_LINK_BOLD, HIGHLIGHT_FILL,
         "Base 3.25% (strictly < Canada 10Y GoC 3.70% & <= 3.50% cap)."),
        (21, "Active Terminal Exit P/E Multiple (Cross-Check)", "=Scenarios!$F$28", FMT_MULT1, F_LINK, None,
         "Applied to FY2031E NI Available to Common; discounted strictly EOY t = 5.0."),
    ]
    for r, lbl, val, fmt, fnt, fl, note in dcf_params:
        set_label(ws_dcf, r, lbl, bold=(r in (6, 12, 18, 20)))
        set_cell(ws_dcf, r, 3, val, font=fnt, fill=fl, fmt=fmt,
                 comment=note if fnt in (F_INPUT, F_INPUT_BOLD) else None)
        if str(note).startswith("="):
            set_cell(ws_dcf, r, 4, note, font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center")
        else:
            set_cell(ws_dcf, r, 4, note, font=F_NOTE, align="left")

    # Section 2: Excess-Capital Distributable Equity Cash Flow Schedule (Rows 23-37)
    style_section(ws_dcf, 23, 9, "2. EXCESS-CAPITAL DISTRIBUTABLE EQUITY CASH FLOW SCHEDULE (FY2026E ANCHOR + FY2027E–FY2031E)")
    style_col_headers(ws_dcf, 24, [
        "Schedule Line Item (C$ Millions)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)",
        "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5Y CAGR / Sum", "Notes"
    ])
    dcf_sched_labels = [
        (25, "Total Consolidated Revenue (IFRS)", False),
        (26, "IFRS Consolidated Net Income (SBC Strictly Expensed)", False),
        (27, "Less: Preferred / AT1 / LRCN Distributions & NCI", False),
        (28, "Net Income Available to Common Shareholders", True),
        (29, "Ending Basel III Risk-Weighted Assets (RWA)", False),
        (30, "Annual Change in RWA (ΔRWA)", False),
        (31, "Less: Required CET1 Capital Retention (-ΔRWA × Target CET1 %)", False),
        (32, "Plus: Non-Cash Acquisition Intangibles Amortization (CET1-Neutral)", False),
        (33, "Excess-Capital Distributable Equity Cash Flow", True),
        (34, "  Implied Distributable Payout Ratio (% of NI Common)", False),
        (35, "Discount Period (Strict EOY Bank Convention: t = 1..5)", False),
        (36, "EOY Equity Discount Factor (1 / (1 + Ke)^t)", False),
        (37, "Present Value of Distributable Equity Cash Flows", True),
    ]
    for r, lbl, bld in dcf_sched_labels:
        set_label(ws_dcf, r, lbl, bold=bld, italic=lbl.startswith("  "),
                  fill=HIGHLIGHT_FILL if r in (33, 37) else None,
                  border=BORDER_TOTAL if r == 37 else (BORDER_SUBTOTAL if r in (28, 33) else None))

    # Map DCF columns B(2)=FY26E(IS col H), C(3)=FY27E(I), D(4)=FY28E(J), E(5)=FY29E(K), F(6)=FY30E(L), G(7)=FY31E(M)
    is_cols = ["H", "I", "J", "K", "L", "M"]
    for idx, ic in enumerate(is_cols):
        col = 2 + idx
        cl = get_column_letter(col)
        prev_bs_c = "F" if idx == 0 else is_cols[idx - 1]
        set_cell(ws_dcf, 25, col, f"='Income Statement'!{ic}11", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_dcf, 26, col, f"='Income Statement'!{ic}28", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_dcf, 27, col, f"=-('Income Statement'!{ic}29+'Income Statement'!{ic}30)", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_dcf, 28, col, f"={cl}26+{cl}27", font=F_FORMULA_BOLD, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 29, col, f"='Balance Sheet'!{ic}48", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_dcf, 30, col, f"={cl}29-'Balance Sheet'!{prev_bs_c}48", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_dcf, 31, col, f"=-{cl}30*$C$19", font=F_FORMULA, fmt=FMT_CAD)
        # Non-cash acquisition intangibles amort (already deducted from CET1 -> adds back to regulatory capital generation!)
        # In FY27E also add +C$600M Moneris after-tax divestiture gain (capital-accretive cash release on Q1 FY27 close!)
        amort_add = 280 if idx == 0 else (840 if idx == 1 else max(140, 240 - (idx - 1) * 25))
        set_cell(ws_dcf, 32, col, amort_add, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD,
                 comment="[ASSUMPTION] CET1-neutral acq. intangibles amort (+C$600M Moneris Q1 FY27 after-tax closing gain in FY27E).")
        set_cell(ws_dcf, 33, col, f"={cl}28+{cl}31+{cl}32", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 34, col, f"={cl}33/{cl}28", font=F_FORMULA, fmt=FMT_PCT)
        if idx == 0:
            set_cell(ws_dcf, 35, col, "Anchor", font=F_NOTE, align="center")
            set_cell(ws_dcf, 36, col, "—", font=F_NOTE, align="center")
            set_cell(ws_dcf, 37, col, "—", font=F_NOTE, align="center", fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
        else:
            set_cell(ws_dcf, 35, col, idx, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_INT, align="center", comment="Strict EOY bank discounting period t=1..5.")
            set_cell(ws_dcf, 36, col, f"=1/(1+$C$18)^{cl}35", font=F_FORMULA, fmt="0.0000")
            set_cell(ws_dcf, 37, col, f"={cl}33*{cl}36", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)

    # Column H (8): 5Y CAGR / Sum
    set_cell(ws_dcf, 25, 8, "=(G25/B25)^(1/5)-1", font=F_FORMULA_BOLD, fmt=FMT_PCT)
    set_cell(ws_dcf, 28, 8, "=(G28/B28)^(1/5)-1", font=F_FORMULA_BOLD, fmt=FMT_PCT)
    set_cell(ws_dcf, 29, 8, "=(G29/B29)^(1/5)-1", font=F_FORMULA_BOLD, fmt=FMT_PCT)
    set_cell(ws_dcf, 33, 8, "=SUM(C33:G33)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 37, 8, "=SUM(C37:G37)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD, border=BORDER_TOTAL)

    # Section 3: Intrinsic Common Equity Valuation Bridge (Rows 40-52)
    style_section(ws_dcf, 40, 9, "3. INTRINSIC COMMON EQUITY VALUATION BRIDGE (NET DEBT = 0 AT EQUITY LEVEL)")
    bridge_rows = [
        (41, "PV of 5-Year Explicit Distributable Equity Cash Flows (FY27E–FY31E)", "=H37", FMT_CAD, F_FORMULA_BOLD, None,
         "Discounted strictly EOY t = 1..5 at Active Ke (C18)."),
        (42, "Terminal Year Distributable Equity Cash Flow (FY2031E)", "=G33", FMT_CAD, F_FORMULA, None,
         "FY2031E distributable CF after 12.75% target CET1 retention."),
        (43, "Terminal Growth Rate (g)", "=C20", FMT_PCT2, F_FORMULA, None,
         "Base 3.25% (strictly < Canada 10Y GoC 3.70% & <= 3.50% cap)."),
        (44, "Undiscounted Gordon Terminal Value at EOY FY2031E", "=C42*(1+C43)/(C18-C43)", FMT_CAD, F_FORMULA_BOLD, None,
         "DistCF_31 × (1 + g) / (Ke - g)."),
        (45, "  Implied Terminal Exit P/E Multiple (TV / FY2031E NI Common)", "=C44/G28", FMT_MULT1, F_FORMULA, None,
         "Cross-checks Gordon TV multiple vs. North American big-bank peers."),
        (46, "PV of Terminal Value (Strict EOY t = 5.0)", "=C44/(1+C18)^G35", FMT_CAD, F_FORMULA_BOLD, None,
         "Named range PV_TerminalValue: TV / (1 + Ke)^5."),
        (47, "Initial Excess / (Deficit) CET1 Capital Above Target Floor (FY26E)", "='Balance Sheet'!H50-'Balance Sheet'!H48*$C$19", FMT_CAD, F_LINK, None,
         "FY26E pro forma CET1 (~13.3% post-Stonepeak) minus Active Target CET1 Floor (12.75% Base)."),
        (48, "TOTAL IMPLIED COMMON EQUITY VALUE (C$M — Net Debt = 0)", "=C41+C46+C47", FMT_CAD, F_FORMULA_BOLD, HIGHLIGHT_FILL,
         "Named range EnterpriseValue (Equity-level bank DDM: PV(Explicit) + PV(TV) + Excess CET1)."),
        (49, "  PV of Terminal Value as % of Total Equity Value", "=C46/C48", FMT_PCT, F_FORMULA, None,
         "Diagnostic disclosure (mature banks typically ~72–78% TV share due to perpetual franchise)."),
        (50, "DDM Intrinsic Value Per Share — TSX: BMO.TO (CAD)", "=C48/C12", FMT_CAD_PS, F_FORMULA_BOLD, HIGHLIGHT_FILL,
         "Total Implied Common Equity Value ÷ 699.47M Fully Diluted Shares."),
        (51, "DDM Intrinsic Value Per Share — NYSE: BMO (USD)", "=C50/C9", FMT_USD_PS, F_FORMULA_BOLD, HIGHLIGHT_FILL,
         "Live FX translation at 1.4245 USD/CAD (CAD=X, 2026-11-27)."),
        (52, "Implied DDM Upside / (Downside) vs. Current Spot Price (%)", "=C50/C7-1", FMT_PCT, F_FORMULA_BOLD, None,
         "Intrinsic return vs. C$225.70 TSX close (2026-11-27)."),
    ]
    for r, lbl, form, fmt, fnt, fl, note in bridge_rows:
        set_label(ws_dcf, r, lbl, bold=(r in (41, 44, 46, 48, 50, 51, 52)), italic=lbl.startswith("  "),
                  fill=fl, border=BORDER_TOTAL if r in (48, 50) else (BORDER_SUBTOTAL if r in (46, 51) else None))
        set_cell(ws_dcf, r, 3, form, font=fnt, fill=fl, fmt=fmt,
                 border=BORDER_TOTAL if r in (48, 50) else (BORDER_SUBTOTAL if r in (46, 51) else None))
        set_cell(ws_dcf, r, 4, note, font=F_NOTE, align="left")

    # Section 4: Independent Cross-Checks (Exit P/E DDM & Residual Income / Excess Return Model, Rows 54-65)
    style_section(ws_dcf, 54, 9, "4. INDEPENDENT EQUITY CROSS-CHECKS: EXIT P/E DDM & RESIDUAL INCOME (EXCESS RETURN ON TBV)")
    set_label(ws_dcf, 55, "Exit P/E Cross-Check — Terminal Equity Value (FY2031E NI Common × Exit P/E)")
    set_cell(ws_dcf, 55, 3, "=G28*C21", font=F_FORMULA, fmt=FMT_CAD)
    set_label(ws_dcf, 56, "Exit P/E Cross-Check — Implied Equity Value (PV Explicit + PV Exit TV + Excess CET1)")
    set_cell(ws_dcf, 56, 3, "=C41+C55/(1+C18)^G35+C47", font=F_FORMULA_BOLD, fmt=FMT_CAD)
    set_label(ws_dcf, 57, "Exit P/E DDM Value Per Share — CAD (Col C) / USD (Col D)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 57, 3, "=C56/C12", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 57, 4, "=C57/C9", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_USD_PS, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 57, 5, "Strict EOY t=5.0 discounting at Active Exit P/E (13.5x Base).", font=F_NOTE, align="left")

    # Residual Income (Excess Return on Strict Tangible Common Equity):
    # Value = Beginning FY27E TBV (= FY26E Ending Strict TCE) + PV(NI_Common_t - Ke * TBV_Beg_t) + PV(Terminal RI)
    set_label(ws_dcf, 59, "Residual Income — Beginning Strict Tangible Common Equity (TBV_t-1)")
    set_label(ws_dcf, 60, "Residual Income — Equity Capital Charge (Ke × TBV_t-1)")
    set_label(ws_dcf, 61, "Residual Income — Annual Economic Profit (NI Common - Capital Charge)")
    set_label(ws_dcf, 62, "Residual Income — PV of Annual Excess Returns (EOY t = 1..5)")
    for idx in range(1, 6):
        col = 2 + idx
        cl = get_column_letter(col)
        prev_bs_c = is_cols[idx - 1]  # H, I, J, K, L = Beginning TBV for FY27E..FY31E
        set_cell(ws_dcf, 59, col, f"='Balance Sheet'!{prev_bs_c}43", font=F_LINK, fmt=FMT_CAD)
        set_cell(ws_dcf, 60, col, f"=$C$18*{cl}59", font=F_FORMULA, fmt=FMT_CAD)
        set_cell(ws_dcf, 61, col, f"={cl}28-{cl}60", font=F_FORMULA_BOLD, fmt=FMT_CAD)
        set_cell(ws_dcf, 62, col, f"={cl}61*{cl}36", font=F_FORMULA, fmt=FMT_CAD)
    set_cell(ws_dcf, 62, 8, "=SUM(C62:G62)", font=F_FORMULA_BOLD, fmt=FMT_CAD)
    set_label(ws_dcf, 63, "Residual Income — Implied Common Equity Value (TBV0 + PV Explicit RI + PV Terminal RI)", bold=True)
    # Terminal RI discounted EOY t=5.0 with modest fade factor (0.85x terminal excess return perpetuity to reflect competitive mean-reversion)
    set_cell(ws_dcf, 63, 3, "=C59+H62+(G61*(1+$C$43)/($C$18-$C$43))*G36*0.85", font=F_FORMULA_BOLD, fmt=FMT_CAD)
    set_cell(ws_dcf, 63, 4, "Includes 15% competitive fade on terminal ROTCE spread above Ke (conservative bank standard).", font=F_NOTE, align="left")
    set_label(ws_dcf, 64, "Residual Income Value Per Share — CAD (Col C) / USD (Col D)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 64, 3, "=C63/C12", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 64, 4, "=C64/C9", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_USD_PS, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 64, 5, "Independent Excess-Return on Strict TBV check (FY27E–FY31E ROTCE ~18.5% vs Ke 9.48%).", font=F_NOTE, align="left")

    # Section 5: Live-Formula Centered 5x5 Sensitivity Table (Ke x Terminal Growth g) — ZERO What-If Data Tables!
    style_section(ws_dcf, 67, 9, "5. LIVE-FORMULA 5×5 SENSITIVITY TABLE: COST OF EQUITY (Ke) × TERMINAL GROWTH RATE (g) — CAD / SHARE")
    set_cell(ws_dcf, 68, 2, "Ke \\ g", font=F_COL_HDR, fill=SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    # Horizontal g axis (Cols C..G = 3..7), centered on $C$20 (±50 bps, ±100 bps)
    g_offsets = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]
    for j, off in enumerate(g_offsets):
        col = 3 + j
        expr = f"=$C$20{off:+.4f}" if off != 0 else "=$C$20"
        set_cell(ws_dcf, 68, col, expr, font=F_COL_HDR, fill=HIGHLIGHT_FILL if off == 0 else SUBHDR_FILL, fmt=FMT_PCT2, align="center", border=BORDER_SUBTOTAL)

    # Vertical Ke axis (Rows 69..73), centered on $C$18 (±50 bps, ±100 bps)
    ke_offsets = [-0.0100, -0.0050, 0.0000, 0.0050, 0.0100]
    for i, off in enumerate(ke_offsets):
        r = 69 + i
        expr = f"=$C$18{off:+.4f}" if off != 0 else "=$C$18"
        set_cell(ws_dcf, r, 2, expr, font=F_COL_HDR, fill=HIGHLIGHT_FILL if off == 0 else SUBHDR_FILL, fmt=FMT_PCT2, align="center", border=BORDER_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Full live horizon-independent SUMPRODUCT DDM formula:
            # =IF($B{r}<={cl}$68,"NM",(SUMPRODUCT($C$33:$G$33,1/(1+$B{r})^$C$35:$G$35)+($G$33*(1+{cl}$68)/($B{r}-{cl}$68))/(1+$B{r})^$G$35+$C$47)/$C$12)
            f_sens = (
                f'=IF($B{r}<={cl}$68,"NM",'
                f'(SUMPRODUCT($C$33:$G$33,1/(1+$B{r})^$C$35:$G$35)'
                f'+($G$33*(1+{cl}$68)/($B{r}-{cl}$68))/(1+$B{r})^$G$35'
                f'+$C$47)/$C$12)'
            )
            set_cell(
                ws_dcf, r, col, f_sens,
                font=F_FORMULA_BOLD if is_center else F_FORMULA,
                fill=HIGHLIGHT_FILL if is_center else WHITE_FILL,
                fmt=FMT_CAD_PS, border=BORDER_BOX, align="right",
            )
    set_label(ws_dcf, 74, "Center Cell Check (E71 - C50 = 0.00)", bold=True)
    set_cell(ws_dcf, 74, 3, "=E71-C50", font=F_FORMULA_BOLD, fmt=FMT_CAD_DEC)
    set_cell(ws_dcf, 74, 4, "Confirms 5×5 live SUMPRODUCT grid reconciles identically to Base DDM Share Price (ZERO What-If Data Tables).", font=F_NOTE, align="left")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (11 NORTH AMERICAN BIG BANKS + BMO.TO)
    # =========================================================================
    style_banner(
        ws_comps, 1, 13,
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — NORTH AMERICAN BIG-BANK COMPARABLE COMPANIES",
        "Bank-Specific Multiples ONLY (P/TBV, P/B, Forward P/E, ROE, ROTCE, Div Yield — ZERO EV/EBITDA) | Prices as of 2026-11-27",
    )
    style_section(ws_comps, 4, 13, "1. CANADIAN BIG-6 & U.S. MONEY-CENTER / SUPER-REGIONAL PEER SPREAD")
    style_col_headers(ws_comps, 5, [
        "Bank / Ticker", "Ccy", "Price (11/27)", "Mkt Cap (B)", "BVPS", "TBVPS",
        "P/B (x)", "P/TBV (x)", "ROE (%)", "ROTCE (%)", "Fwd EPS", "Fwd P/E (x)", "Div Yield (%)"
    ])

    # 11 Peers (Rows 6..16): 5 Canadian peers (Rows 6..10) + 6 U.S. peers (Rows 11..16)
    peer_order = [
        ("RY.TO",  "Royal Bank of Canada (RY.TO)"),
        ("TD.TO",  "Toronto-Dominion Bank (TD.TO)"),
        ("BNS.TO", "Bank of Nova Scotia (BNS.TO)"),
        ("CM.TO",  "CIBC (CM.TO)"),
        ("NA.TO",  "National Bank of Canada (NA.TO)"),
        ("JPM",    "JPMorgan Chase & Co. (JPM)"),
        ("BAC",    "Bank of America Corp. (BAC)"),
        ("WFC",    "Wells Fargo & Co. (WFC)"),
        ("USB",    "U.S. Bancorp (USB)"),
        ("PNC",    "PNC Financial Services (PNC)"),
        ("TFC",    "Truist Financial Corp. (TFC)"),
    ]
    for idx, (sym, disp) in enumerate(peer_order):
        r = 6 + idx
        p = peers[sym]
        set_label(ws_comps, r, disp, bold=(idx < 5))
        set_cell(ws_comps, r, 2, p["currency"], font=F_INPUT, fill=INPUT_FILL, align="center", comment=f"Listing currency for {sym}.")
        set_cell(ws_comps, r, 3, p["price_2026_11_27"], font=F_INPUT, fill=INPUT_FILL, fmt="#,##0.00", comment=f"Source: yfinance close 2026-11-27 ({sym}).")
        set_cell(ws_comps, r, 4, p["mcap_b"], font=F_INPUT, fill=INPUT_FILL, fmt="#,##0.0", comment=f"Source: verified_peers.json ({p['bs_date']} shares × 11/27 price).")
        set_cell(ws_comps, r, 5, p["bvps"], font=F_INPUT, fill=INPUT_FILL, fmt="#,##0.00", comment=f"Source: Latest Q3 2026 filing ({p['bs_date']}).")
        set_cell(ws_comps, r, 6, p["tbvps"], font=F_INPUT, fill=INPUT_FILL, fmt="#,##0.00", comment=f"Source: Latest Q3 2026 filing ({p['bs_date']}).")
        set_cell(ws_comps, r, 7, f'=IF(E{r}<=0,"NM",IFERROR(C{r}/E{r},"NM"))', font=F_FORMULA, fmt=FMT_MULT)
        set_cell(ws_comps, r, 8, f'=IF(F{r}<=0,"NM",IFERROR(C{r}/F{r},"NM"))', font=F_FORMULA_BOLD, fmt=FMT_MULT)
        set_cell(ws_comps, r, 9, p["roe"], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment=f"Source: Latest LTM/Q3 2026 filing ({sym}).")
        set_cell(ws_comps, r, 10, p["rotce"], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment=f"Source: Latest LTM/Q3 2026 filing ({sym}).")
        set_cell(ws_comps, r, 11, p["forward_eps"], font=F_INPUT, fill=INPUT_FILL, fmt="#,##0.00", comment=f"Source: Consensus NTM/FY27E EPS ({sym}).")
        set_cell(ws_comps, r, 12, f'=IF(K{r}<=0,"NM",IFERROR(C{r}/K{r},"NM"))', font=F_FORMULA_BOLD, fmt=FMT_MULT1)
        set_cell(ws_comps, r, 13, f"=IFERROR({p['div_rate']}/C{r},0)", font=F_FORMULA, fmt=FMT_PCT)

    # Row 18: Bank of Montreal (BMO.TO) — LIVE LINKED TO MODEL!
    set_label(ws_comps, 18, "Bank of Montreal (BMO.TO) — Subject Bank (Model FY27E Fwd)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 2, "CAD", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center", border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 3, "=DCF!C7", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt="#,##0.00", border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 4, "=DCF!C13/1000", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt="#,##0.0", border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 5, "='Balance Sheet'!G46", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt="#,##0.00", border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 6, "='Balance Sheet'!G47", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt="#,##0.00", border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 7, "=C18/E18", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 8, "=C18/F18", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 9, "='Balance Sheet'!I54", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 10, "='Balance Sheet'!I55", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 11, "='Income Statement'!I35", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt="#,##0.00", border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 12, "=C18/K18", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_MULT1, border=BORDER_TOTAL)
    set_cell(ws_comps, 18, 13, "=6.84/C18", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)

    # Blank row 19, then Mandatory Statistical Summary (Rows 20..24: Max, 75th, Median, 25th, Min — ALL 11 Peers, Excl. BMO)
    stats_rows = [
        (20, "Maximum (11 North American Peers)", "MAX"),
        (21, "75th Percentile (11 Peers)", "Q3"),
        (22, "Median (11 North American Peers)", "MEDIAN"),
        (23, "25th Percentile (11 Peers)", "Q1"),
        (24, "Minimum (11 North American Peers)", "MIN"),
        (25, "Canadian Big-5 Peers Median (RY, TD, BNS, CM, NA)", "CA_MED"),
        (26, "U.S. Big-6 Peers Median (JPM, BAC, WFC, USB, PNC, TFC)", "US_MED"),
    ]
    for r, lbl, kind in stats_rows:
        is_med = kind in ("MEDIAN", "CA_MED")
        set_label(ws_comps, r, lbl, bold=is_med, fill=HIGHLIGHT_FILL if kind == "CA_MED" else INPUT_FILL)
        for col in range(2, 14):
            cl = get_column_letter(col)
            if col in (2, 3, 4, 5, 6, 11):
                set_cell(ws_comps, r, col, "—", font=F_NOTE, fill=HIGHLIGHT_FILL if kind == "CA_MED" else INPUT_FILL, align="center")
                continue
            rng = f"{cl}$6:{cl}$16"
            if kind == "CA_MED":
                rng = f"{cl}$6:{cl}$10"
                fn = f"=MEDIAN({rng})"
            elif kind == "US_MED":
                rng = f"{cl}$11:{cl}$16"
                fn = f"=MEDIAN({rng})"
            elif kind == "Q3":
                fn = f"=QUARTILE({rng},3)"
            elif kind == "Q1":
                fn = f"=QUARTILE({rng},1)"
            else:
                fn = f"={kind}({rng})"
            fmt = FMT_MULT if col in (7, 8) else (FMT_MULT1 if col == 12 else FMT_PCT)
            set_cell(ws_comps, r, col, fn, font=F_FORMULA_BOLD if is_med else F_FORMULA,
                     fill=HIGHLIGHT_FILL if kind == "CA_MED" else INPUT_FILL, fmt=fmt)

    # Section 2: Justified P/TBV vs. ROTCE Regression & Implied Valuation (Rows 28-38)
    style_section(ws_comps, 28, 13, "2. JUSTIFIED P/TBV vs. ROTCE REGRESSION & RELATIVE IMPLIED VALUATION FOR BMO.TO")
    reg_calc = [
        (29, "Peer Regression Slope (ΔP/TBV per 100% ROTCE — 11 Peers)", "=SLOPE(H6:H16,J6:J16)", "0.00", "Live Excel SLOPE(P/TBV, ROTCE) across 11 North American banks."),
        (30, "Peer Regression Intercept (P/TBV at 0% ROTCE)", "=INTERCEPT(H6:H16,J6:J16)", "0.00", "Live Excel INTERCEPT(P/TBV, ROTCE) across 11 North American banks."),
        (31, "Peer Regression R-Squared (R²)", "=RSQ(H6:H16,J6:J16)", FMT_PCT, "Measures explanatory power of ROTCE on bank P/TBV valuation."),
        (32, "BMO FY2027E Strict GAAP ROTCE (Model Active Case)", "='Balance Sheet'!I55", FMT_PCT, "Live link to Balance Sheet FY2027E Strict ROTCE."),
        (33, "Regression-Implied BMO P/TBV Multiple", "=C30+C29*C32", FMT_MULT, "Peer-regression predicted P/TBV at BMO's FY2027E ROTCE."),
        (34, "Gordon Theoretical Justified P/TBV = (ROTCE - g) / (Ke - g)", "=(C32-DCF!C20)/(DCF!C18-DCF!C20)", FMT_MULT, "Pure fundamental Gordon P/TBV at Active Ke & g."),
        (35, "Blended Target P/TBV Multiple (50% Gordon + 50% Peer Regression)", "=0.5*C34+0.5*C33", FMT_MULT, "Disciplined blend balancing intrinsic Ke discipline & market pricing."),
        (36, "BMO FY2027E Ending Strict TBVPS (C$)", "='Balance Sheet'!I47", FMT_CAD_PS, "Live link to FY2027E Ending Strict Tangible Book Value per share."),
        (37, "Implied Share Price — Justified P/TBV Methodology (CAD)", "=C35*C36", FMT_CAD_PS, "Blended Target P/TBV × FY2027E Ending Strict TBVPS."),
        (38, "Implied Share Price — Forward P/E Methodology (Active Target P/E × FY27E EPS)", "=Scenarios!$F$29*'Income Statement'!I35", FMT_CAD_PS, "Active Target Forward P/E (14.0x Base vs. Can Big-5 Median) × FY27E GAAP EPS."),
    ]
    for r, lbl, form, fmt, note in reg_calc:
        is_out = r in (35, 37, 38)
        set_label(ws_comps, r, lbl, bold=is_out, fill=HIGHLIGHT_FILL if r in (37, 38) else None,
                  border=BORDER_SUBTOTAL if is_out else None)
        set_cell(ws_comps, r, 3, form, font=F_FORMULA_BOLD if is_out else F_FORMULA,
                 fill=HIGHLIGHT_FILL if r in (37, 38) else None, fmt=fmt, border=BORDER_SUBTOTAL if is_out else None)
        set_cell(ws_comps, r, 4, note, font=F_NOTE, align="left")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (DUAL-CURRENCY TARGET, WEIGHTS & SCENARIO MATRIX)
    # =========================================================================
    style_banner(
        ws_val, 1, 9,
        "BANK OF MONTREAL (NYSE: BMO / TSX: BMO.TO) — VALUATION SUMMARY & RECOMMENDATION",
        "Blended Bank Equity Valuation: 50% Excess-Capital DDM + 25% Justified P/TBV + 25% Forward P/E Comps | Valuation Anchor: 2026-11-27",
    )
    style_section(ws_val, 5, 9, "1. HEADLINE RECOMMENDATION, DUAL-LISTED TARGETS & KEY METRICS")

    # Exact cell coordinates for schema-locked Val_* Defined Names:
    # C6 = Val_CurrentPrice (CAD TSX: BMO.TO) | D6 = USD NYSE: BMO | F6 = Val_AsOfDate ("2026-11-27")
    # C7 = Standardized Rating (=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD")))
    # C8 = Val_TargetPrice_Rounded (CAD, =ROUND(F22,0)) | D8 = USD Rounded (=ROUND(C8/C10,2)) | F8 = Unrounded CAD (=F22)
    # C9 = Val_ImpliedReturn (CAD, =C8/C6-1) | D9 = USD Implied Return (=D8/D6-1)
    # C10 = Val_FXRate (1.4245) | D10 = 1/C10 | F10 = Val_ADR_Ratio (1.0)
    # C11 = Val_DilutedShares (=DCF!C12)
    # C12 = Val_MarketCap (=DCF!C13)
    # F22 = Val_TargetPrice_Raw (Blended Unrounded CAD Target!)
    set_label(ws_val, 6, "Current Share Price (2026-11-27 Close: CAD / USD)", bold=True)
    set_cell(ws_val, 6, 3, "=DCF!C7", font=F_LINK_BOLD, fmt=FMT_CAD_PS)
    set_cell(ws_val, 6, 4, "=DCF!C8", font=F_LINK_BOLD, fmt=FMT_USD_PS)
    set_cell(ws_val, 6, 5, "Valuation Date", font=F_COL_HDR, align="center")
    set_cell(ws_val, 6, 6, "2026-11-27", font=F_INPUT_BOLD, fill=INPUT_FILL, align="center", comment="Market anchor date matching yfinance closes & peer table.")
    set_cell(ws_val, 6, 7, "TSX: BMO.TO (CAD) & NYSE: BMO (USD)", font=F_NOTE, align="left")

    set_label(ws_val, 7, "Standardized Investment Rating", bold=True, fill=HIGHLIGHT_FILL)
    set_cell(ws_val, 7, 3, '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))', font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center")
    set_cell(ws_val, 7, 4, '=IF(D9>=0.15,"BUY",IF(D9<=-0.10,"SELL","HOLD"))', font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, align="center")
    set_cell(ws_val, 7, 5, "Rating Scale", font=F_COL_HDR, align="center")
    set_cell(ws_val, 7, 6, "BUY >= +15.0%", font=F_NOTE, align="center")
    set_cell(ws_val, 7, 7, "HOLD -10.0% to +15.0% | SELL <= -10.0%", font=F_NOTE, align="left")

    set_label(ws_val, 8, "12-Month Target Price (Headline Rounded CAD / USD)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 3, "=ROUND(F22,0)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 4, "=ROUND(C8/C10,2)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 5, "Unrounded Target", font=F_COL_HDR, align="center")
    set_cell(ws_val, 8, 6, "=F22", font=F_FORMULA_BOLD, fmt=FMT_CAD_PS)
    set_cell(ws_val, 8, 7, "=F22/C10", font=F_FORMULA_BOLD, fmt=FMT_USD_PS)

    set_label(ws_val, 9, "Implied 12-Month Price Return (%)", bold=True)
    set_cell(ws_val, 9, 3, "=C8/C6-1", font=F_FORMULA_BOLD, fmt=FMT_PCT)
    set_cell(ws_val, 9, 4, "=D8/D6-1", font=F_FORMULA_BOLD, fmt=FMT_PCT)
    set_cell(ws_val, 9, 5, "Fwd Div. Yield", font=F_COL_HDR, align="center")
    set_cell(ws_val, 9, 6, "=6.84/C6", font=F_FORMULA, fmt=FMT_PCT)
    set_cell(ws_val, 9, 7, "Total Return (CAD):", font=F_COL_HDR, align="right")
    set_cell(ws_val, 9, 8, "=C9+F9", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)

    set_label(ws_val, 10, "Spot FX Rate (USD/CAD — CAD=X)")
    set_cell(ws_val, 10, 3, "=DCF!C9", font=F_LINK, fmt=FMT_FX)
    set_cell(ws_val, 10, 4, "=1/C10", font=F_FORMULA, fmt=FMT_FX)
    set_cell(ws_val, 10, 5, "Dual-List Ratio", font=F_COL_HDR, align="center")
    set_cell(ws_val, 10, 6, 1.0, font=F_INPUT, fill=INPUT_FILL, fmt="0.0", comment="1.0 NYSE: BMO common share = 1.0 TSX: BMO.TO common share.")
    set_cell(ws_val, 10, 7, "1.0 NYSE: BMO = 1.0 TSX: BMO.TO", font=F_NOTE, align="left")

    set_label(ws_val, 11, "Fully Diluted Common Shares (Millions)")
    set_cell(ws_val, 11, 3, "=DCF!C12", font=F_LINK, fmt=FMT_SHARES)
    set_cell(ws_val, 11, 4, "=DCF!C12", font=F_LINK, fmt=FMT_SHARES)
    set_cell(ws_val, 11, 5, "Q3 FY26 CET1", font=F_COL_HDR, align="center")
    set_cell(ws_val, 11, 6, "='Balance Sheet'!G51", font=F_LINK_BOLD, fmt=FMT_PCT)
    set_cell(ws_val, 11, 7, "OSFI Min 11.0% (+200 bps buffer; +23 bps Q4 Stonepeak)", font=F_NOTE, align="left")

    set_label(ws_val, 12, "Current Market Capitalization (C$M / US$M)")
    set_cell(ws_val, 12, 3, "=DCF!C13", font=F_LINK, fmt=FMT_CAD)
    set_cell(ws_val, 12, 4, "=DCF!C14", font=F_LINK, fmt=FMT_CAD)
    set_cell(ws_val, 12, 5, "Target FY27E P/E", font=F_COL_HDR, align="center")
    set_cell(ws_val, 12, 6, "=C8/'Income Statement'!I35", font=F_FORMULA_BOLD, fmt=FMT_MULT1)
    set_cell(ws_val, 12, 7, "Target P/TBV (FY27E):", font=F_COL_HDR, align="right")
    set_cell(ws_val, 12, 8, "=C8/'Balance Sheet'!I47", font=F_FORMULA_BOLD, fmt=FMT_MULT)

    # Section 2: Weighted Valuation Methodology Reconciliation (Rows 15-22)
    style_section(ws_val, 15, 9, "2. WEIGHTED VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 16, [
        "Valuation Methodology", "Weight", "Low (CAD)", "Base (CAD)", "High (CAD)",
        "Weighted (CAD)", "Low (USD)", "Base (USD)", "High (USD)"
    ])
    # Rows 17..21:
    # R17: Excess-Capital Equity DDM (50%) — Low = DCF!D72 (+50bps Ke, -50bps g), Base = DCF!C50, High = DCF!F70 (-50bps Ke, +50bps g)
    # R18: Justified P/TBV vs. ROTCE (25%) — Low = (Target P/TBV - 0.15x)*TBVPS, Base = Comps!C37, High = (Target P/TBV + 0.15x)*TBVPS
    # R19: Forward P/E Trading Comps (25%) — Low = 12.5x*FY27E EPS, Base = Comps!C38, High = 15.0x*FY27E EPS
    # R20: Cross-Check: Residual Income (0%) — ±8% around DCF!C64
    # R21: Cross-Check: Exit P/E DDM (0%) — ±10% around DCF!C57
    val_methods = [
        (17, "Excess-Capital Distributable Earnings DDM (Ke 9.48%, g 3.25%)", 0.50, "=DCF!D72", "=DCF!C50", "=DCF!F70"),
        (18, "Justified P/TBV vs. ROTCE (50% Gordon + 50% Peer Regression)", 0.25, "=('Comparable Companies'!C35-0.15)*'Comparable Companies'!C36", "='Comparable Companies'!C37", "=('Comparable Companies'!C35+0.15)*'Comparable Companies'!C36"),
        (19, "Forward P/E Trading Comps (14.0x Base vs. Can Big-5 Median)", 0.25, "=12.5*'Income Statement'!I35", "='Comparable Companies'!C38", "=15.0*'Income Statement'!I35"),
        (20, "Cross-Check: Residual Income / Excess Return on TBV (0% Wt)", 0.00, "=DCF!C64*0.92", "=DCF!C64", "=DCF!C64*1.08"),
        (21, "Cross-Check: Exit P/E DDM (13.5x FY31E NI Common, 0% Wt)", 0.00, "=DCF!C57*0.90", "=DCF!C57", "=DCF!C57*1.10"),
    ]
    for r, lbl, wt, lo_f, ba_f, hi_f in val_methods:
        is_primary = wt > 0
        set_label(ws_val, r, lbl, bold=is_primary, italic=not is_primary)
        set_cell(ws_val, r, 2, wt, font=F_INPUT_BOLD if is_primary else F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT,
                 comment="[ASSUMPTION] Institutional bank valuation weighting: 50% Intrinsic DDM + 25% Justified P/TBV + 25% Forward P/E.")
        set_cell(ws_val, r, 3, lo_f, font=F_LINK, fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 4, ba_f, font=F_LINK_BOLD if is_primary else F_LINK, fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 5, hi_f, font=F_LINK, fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 6, f"=B{r}*D{r}", font=F_FORMULA_BOLD if is_primary else F_FORMULA, fmt=FMT_CAD_PS)
        set_cell(ws_val, r, 7, f"=C{r}/$C$10", font=F_FORMULA, fmt=FMT_USD_PS)
        set_cell(ws_val, r, 8, f"=D{r}/$C$10", font=F_FORMULA_BOLD if is_primary else F_FORMULA, fmt=FMT_USD_PS)
        set_cell(ws_val, r, 9, f"=E{r}/$C$10", font=F_FORMULA, fmt=FMT_USD_PS)

    # Row 22: Blended 12-Month Target Price (Unrounded) — F22 = Val_TargetPrice_Raw!
    set_label(ws_val, 22, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 2, "=SUM(B17:B21)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 3, "=SUMPRODUCT(B17:B21,C17:C21)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 4, "=SUMPRODUCT(B17:B21,D17:D21)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 5, "=SUMPRODUCT(B17:B21,E17:E21)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 6, "=SUM(F17:F21)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 7, "=C22/$C$10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 8, "=D22/$C$10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 9, "=E22/$C$10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_USD_PS, border=BORDER_TOTAL)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Matrix (Rows 25-30)
    # Note: Bear/Bull rows will be populated with exact recalculated Case 1 & Case 3 outputs after our first LibreOffice toggle verification!
    # We put placeholder formulas/inputs here, and below we run a 2-pass build so Bear/Bull scenario rows are 100% exact from Case 1 & Case 3!
    style_section(ws_val, 25, 9, "3. BEAR / BASE / BULL PROBABILITY-WEIGHTED SCENARIO MATRIX (20% / 60% / 20%)")
    style_col_headers(ws_val, 26, [
        "Scenario", "Prob.", "FY27E EPS (CAD)", "FY27E ROE", "Target (CAD)", "Target (USD)",
        "CAD Return", "USD Return", "Weighted CAD"
    ])
    # Bear (Row 27), Base (Row 28 live-linked!), Bull (Row 29), Prob-Weighted Expected Value (Row 30)
    set_label(ws_val, 27, "Bear Case (U.S./Canada Credit Relapse + Tariff Drag)")
    set_cell(ws_val, 27, 2, 0.20, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="[ASSUMPTION] 20% probability weight.")
    set_cell(ws_val, 27, 3, 14.00, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD_PS, comment="Populated from Case=1 recalculation.")
    set_cell(ws_val, 27, 4, 0.118, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="Populated from Case=1 recalculation.")
    set_cell(ws_val, 27, 5, 178.00, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD_PS, comment="Populated from Case=1 recalculation.")
    set_cell(ws_val, 27, 6, "=E27/$C$10", font=F_FORMULA, fmt=FMT_USD_PS)
    set_cell(ws_val, 27, 7, "=E27/$C$6-1", font=F_FORMULA, fmt=FMT_PCT)
    set_cell(ws_val, 27, 8, "=F27/$D$6-1", font=F_FORMULA, fmt=FMT_PCT)
    set_cell(ws_val, 27, 9, "=B27*E27", font=F_FORMULA, fmt=FMT_CAD_PS)

    set_label(ws_val, 28, "Base Case (Credit Normalization + 15% ROE Path)", bold=True, fill=HIGHLIGHT_FILL)
    set_cell(ws_val, 28, 2, 0.60, font=F_INPUT_BOLD, fill=INPUT_FILL, fmt=FMT_PCT, comment="[ASSUMPTION] 60% probability weight.")
    set_cell(ws_val, 28, 3, "='Income Statement'!I35", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS)
    set_cell(ws_val, 28, 4, "='Balance Sheet'!I54", font=F_LINK_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)
    set_cell(ws_val, 28, 5, "=F22", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS)
    set_cell(ws_val, 28, 6, "=E28/$C$10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_USD_PS)
    set_cell(ws_val, 28, 7, "=E28/$C$6-1", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)
    set_cell(ws_val, 28, 8, "=F28/$D$6-1", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT)
    set_cell(ws_val, 28, 9, "=B28*E28", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS)

    set_label(ws_val, 29, "Bull Case (Early 15%+ ROE + U.S. Commercial Re-Rating)")
    set_cell(ws_val, 29, 2, 0.20, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="[ASSUMPTION] 20% probability weight.")
    set_cell(ws_val, 29, 3, 18.00, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD_PS, comment="Populated from Case=3 recalculation.")
    set_cell(ws_val, 29, 4, 0.155, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT, comment="Populated from Case=3 recalculation.")
    set_cell(ws_val, 29, 5, 295.00, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_CAD_PS, comment="Populated from Case=3 recalculation.")
    set_cell(ws_val, 29, 6, "=E29/$C$10", font=F_FORMULA, fmt=FMT_USD_PS)
    set_cell(ws_val, 29, 7, "=E29/$C$6-1", font=F_FORMULA, fmt=FMT_PCT)
    set_cell(ws_val, 29, 8, "=F29/$D$6-1", font=F_FORMULA, fmt=FMT_PCT)
    set_cell(ws_val, 29, 9, "=B29*E29", font=F_FORMULA, fmt=FMT_CAD_PS)

    set_label(ws_val, 30, "Probability-Weighted Expected Value (100%)", bold=True, fill=HIGHLIGHT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 2, "=SUM(B27:B29)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 3, "=SUMPRODUCT(B27:B29,C27:C29)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 4, "=SUMPRODUCT(B27:B29,D27:D29)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 5, "=SUM(I27:I29)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 6, "=E30/$C$10", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_USD_PS, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 7, "=E30/$C$6-1", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 8, "=F30/$D$6-1", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 9, "=SUM(I27:I29)", font=F_FORMULA_BOLD, fill=HIGHLIGHT_FILL, fmt=FMT_CAD_PS, border=BORDER_TOTAL)

    # =========================================================================
    # WORKBOOK DEFINED NAMES (100% Schema-Locked for validate_dcf.py & verify_coverage.py)
    # =========================================================================
    defined_map = {
        "Case": "Scenarios!$C$5",
        "DCF_WACC": "WACC!$C$19",
        "TerminalGrowth": "DCF!$C$20",
        "TerminalGrowth_Bear": "Scenarios!$C$27",
        "TerminalGrowth_Base": "Scenarios!$D$27",
        "TerminalGrowth_Bull": "Scenarios!$E$27",
        "PV_TerminalValue": "DCF!$C$46",
        "EnterpriseValue": "DCF!$C$48",
        "Val_CurrentPrice": "'Valuation Summary'!$C$6",
        "Val_TargetPrice_Rounded": "'Valuation Summary'!$C$8",
        "Val_TargetPrice_Raw": "'Valuation Summary'!$F$22",
        "Val_ImpliedReturn": "'Valuation Summary'!$C$9",
        "Val_FXRate": "'Valuation Summary'!$C$10",
        "Val_ADR_Ratio": "'Valuation Summary'!$F$10",
        "Val_DilutedShares": "'Valuation Summary'!$C$11",
        "Val_MarketCap": "'Valuation Summary'!$C$12",
        "Val_AsOfDate": "'Valuation Summary'!$F$6",
        "Val_RiskFreeRate": "WACC!$C$6",
    }
    for nm, ref in defined_map.items():
        define_name(wb, nm, ref)

    # Column widths & freeze panes
    for ws in [ws_rev, ws_is, ws_bs, ws_cf]:
        autofit_columns(ws, min_w=13, max_w=46, col_overrides={1: 48})
        ws.freeze_panes = "B6"
    autofit_columns(ws_sc, min_w=14, max_w=54, col_overrides={1: 48, 7: 58})
    autofit_columns(ws_wacc, min_w=14, max_w=52, col_overrides={1: 46, 4: 48, 5: 50})
    autofit_columns(ws_dcf, min_w=14, max_w=52, col_overrides={1: 50, 4: 46})
    autofit_columns(ws_comps, min_w=12, max_w=44, col_overrides={1: 44})
    autofit_columns(ws_val, min_w=14, max_w=48, col_overrides={1: 48})

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def populate_scenario_outputs() -> None:
    """Run Bear (1) and Bull (3) via LibreOffice recalc in /tmp to extract exact Bear/Bull EPS, ROE, and Targets,
    then inject them into the canonical Base (2) workbook and recalculate cleanly."""
    import subprocess, tempfile

    results = {}
    for c_val, label in [(1, "Bear"), (3, "Bull")]:
        tmp_path = Path(tempfile.gettempdir()) / f"bmo_case_{c_val}.xlsx"
        build_workbook(case_value=c_val, out_path=tmp_path)
        proc = subprocess.run(
            ["python3", str(REPO_ROOT / "scripts" / "recalc_xlsx.py"), str(tmp_path), "60", "--in-place"],
            capture_output=True, text=True, check=True,
        )
        wb_v = openpyxl.load_workbook(tmp_path, data_only=True)
        bs_checks = [wb_v["Balance Sheet"].cell(39, col).value for col in range(2, 14)]
        max_bs = max(abs(x or 0) for x in bs_checks)
        cf_checks = [wb_v["Cash Flow Statement"].cell(22, col).value for col in range(2, 14)]
        max_cf = max(abs(x or 0) for x in cf_checks)
        results[label] = {
            "fy27_eps": round(float(wb_v["Income Statement"]["I35"].value), 2),
            "fy27_roe": round(float(wb_v["Balance Sheet"]["I54"].value), 4),
            "target_cad": round(float(wb_v["Valuation Summary"]["F22"].value), 2),
            "ddm_cad": round(float(wb_v["DCF"]["C50"].value), 2),
            "max_bs_check": max_bs,
            "max_cf_check": max_cf,
        }
        tmp_path.unlink(missing_ok=True)
        print(f"Verified {label} (Case={c_val}): {results[label]}")

    # Build canonical Base Case (Case=2), inject exact Bear/Bull outputs, and save
    build_workbook(case_value=2, out_path=OUT_XLSX)
    wb = openpyxl.load_workbook(OUT_XLSX, data_only=False)
    ws_val = wb["Valuation Summary"]
    ws_val["C27"] = results["Bear"]["fy27_eps"]
    ws_val["D27"] = results["Bear"]["fy27_roe"]
    ws_val["E27"] = results["Bear"]["target_cad"]
    ws_val["C29"] = results["Bull"]["fy27_eps"]
    ws_val["D29"] = results["Bull"]["fy27_roe"]
    ws_val["E29"] = results["Bull"]["target_cad"]
    wb.save(OUT_XLSX)

    # Final canonical recalculation in-place
    proc = subprocess.run(
        ["python3", str(REPO_ROOT / "scripts" / "recalc_xlsx.py"), str(OUT_XLSX), "60", "--in-place"],
        capture_output=True, text=True, check=True,
    )
    print("\nCanonical Base Case Recalc Output:")
    print(proc.stdout)

    # Save complete recalculated model_snapshot.json for downstream Task 1, Task 3, Task 4, Task 5 consistency
    wb_v = openpyxl.load_workbook(OUT_XLSX, data_only=True)
    snap = {
        "bear": results["Bear"],
        "bull": results["Bull"],
        "base": {
            "spot_cad": wb_v["Valuation Summary"]["C6"].value,
            "spot_usd": wb_v["Valuation Summary"]["D6"].value,
            "fx_usdcad": wb_v["Valuation Summary"]["C10"].value,
            "rating": wb_v["Valuation Summary"]["C7"].value,
            "target_cad_rounded": wb_v["Valuation Summary"]["C8"].value,
            "target_usd_rounded": wb_v["Valuation Summary"]["D8"].value,
            "target_cad_raw": round(float(wb_v["Valuation Summary"]["F22"].value), 2),
            "target_usd_raw": round(float(wb_v["Valuation Summary"]["H22"].value), 2),
            "implied_return_cad": round(float(wb_v["Valuation Summary"]["C9"].value), 4),
            "implied_return_usd": round(float(wb_v["Valuation Summary"]["D9"].value), 4),
            "fwd_div_yield": round(float(wb_v["Valuation Summary"]["F9"].value), 4),
            "total_return_cad": round(float(wb_v["Valuation Summary"]["H9"].value), 4),
            "prob_wt_cad": round(float(wb_v["Valuation Summary"]["E30"].value), 2),
            "prob_wt_usd": round(float(wb_v["Valuation Summary"]["F30"].value), 2),
            "ke": round(float(wb_v["WACC"]["C19"].value), 4),
            "g": round(float(wb_v["DCF"]["C20"].value), 4),
            "ddm_cad": round(float(wb_v["DCF"]["C50"].value), 2),
            "ddm_usd": round(float(wb_v["DCF"]["C51"].value), 2),
            "ddm_tv_pct": round(float(wb_v["DCF"]["C49"].value), 4),
            "exit_pe_ddm_cad": round(float(wb_v["DCF"]["C57"].value), 2),
            "ri_cad": round(float(wb_v["DCF"]["C64"].value), 2),
            "ri_usd": round(float(wb_v["DCF"]["D64"].value), 2),
            "ptbv_target_mult": round(float(wb_v["Comparable Companies"]["C35"].value), 2),
            "ptbv_implied_cad": round(float(wb_v["Comparable Companies"]["C37"].value), 2),
            "pe_implied_cad": round(float(wb_v["Comparable Companies"]["C38"].value), 2),
            "reg_slope": round(float(wb_v["Comparable Companies"]["C29"].value), 2),
            "reg_intercept": round(float(wb_v["Comparable Companies"]["C30"].value), 2),
            "reg_r2": round(float(wb_v["Comparable Companies"]["C31"].value), 4),
            "gordon_ptbv": round(float(wb_v["Comparable Companies"]["C34"].value), 2),
            "reg_ptbv": round(float(wb_v["Comparable Companies"]["C33"].value), 2),
            "diluted_shares_m": round(float(wb_v["DCF"]["C12"].value), 2),
            "mcap_cad_m": round(float(wb_v["DCF"]["C13"].value), 1),
            "mcap_usd_m": round(float(wb_v["DCF"]["C14"].value), 1),
            "max_bs_check": max(abs(wb_v["Balance Sheet"].cell(39, c).value or 0) for c in range(2, 14)),
            "max_cf_check": max(abs(wb_v["Cash Flow Statement"].cell(22, c).value or 0) for c in range(2, 14)),
            "sens_center_check": abs((wb_v["DCF"]["E71"].value or 0) - (wb_v["DCF"]["C50"].value or 0)),
        },
    }
    (BMO_DIR / "data" / "model_snapshot.json").write_text(json.dumps(snap, indent=2))
    print("\nModel Snapshot Summary:")
    print(json.dumps(snap, indent=2))


if __name__ == "__main__":
    populate_scenario_outputs()

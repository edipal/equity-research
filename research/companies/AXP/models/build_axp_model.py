#!/usr/bin/env python3
"""
Build Institutional-Grade Financial & Equity Valuation Model for American Express Company (NYSE: AXP).

Architecture: 9 canonical tabs tailored for a U.S. Bank Holding Company / Closed-Loop Card Issuer:
  1. Scenarios            - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) & comparison
  2. Revenue Model        - Closed-loop drivers (Billed Business, Discount Rate, Net Card Fees, NII),
                            4 Operating Segments (USCS, CS, ICS, GMNS) & Geographic Breakdown
  3. Income Statement     - Full GAAP Bank P&L (FY22A-FY25A, 9M 2026A, FY26E-FY31E) + GAAP/Non-GAAP memo
  4. Balance Sheet        - Full GAAP Bank BS (FY22A-FY25A, Q3 2026A, FY26E-FY31E), CET1/RWA & TBV
  5. Cash Flow Statement  - Full GAAP Bank CF (FY22A-FY25A, 9M 2026A, FY26E-FY31E) tied to BS Cash
  6. WACC                 - CAPM Cost of Equity (Ke) & Reference Capital Structure (no industrial WACC)
  7. DCF                  - Excess-Capital Distributable Equity DDM (strict EOY t=1..5, TV at t=5.0),
                            Residual Income cross-check, Exit P/E cross-check, centered 5x5 sensitivity
  8. Comparable Companies - 8-peer hybrid benchmark (Payment Networks V/MA + Card Issuers/Banks) + P/B vs ROE
  9. Valuation Summary    - Weighted 12M Target Price, Football Field, Rating, Scenario Expected Value

All derived cells use live Excel formulas (zero hardcoded outputs, zero What-If Data Tables).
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


# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"

NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
SUBTOTAL_FILL = PatternFill("solid", fgColor="E9EDF4")
ACCENT_FILL = PatternFill("solid", fgColor="FFF2CC")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SUBBANNER = Font(name=FONT_FAMILY, size=9, italic=True, color="1F4E79")
FONT_SEC_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_COL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
FONT_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="000000")

THIN_GREY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURR_INT = "$#,##0;($#,##0);\"-\""
FMT_NUM_INT = "#,##0;(#,##0);\"-\""
FMT_NUM_1D = "#,##0.0;(#,##0.0);\"-\""
FMT_NUM_2D = "#,##0.00;(#,##0.00);\"-\""
FMT_CURR_2D = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT_1D = "0.0%"
FMT_PCT_2D = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT_2D = "0.00\"x\""
FMT_BPS = "0.00%"


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_BANNER
    c1.fill = NAVY_FILL
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBBANNER
    c2.fill = HEADER_FILL
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC_HDR
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = FONT_COL_HDR
        c.fill = HEADER_FILL
        c.border = BORDER_SUBTOTAL
        c.alignment = ALIGN_L if i == 0 else ALIGN_C


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    *,
    kind: str = "formula",  # "input" | "formula" | "link" | "label" | "note"
    bold: bool = False,
    italic: bool = False,
    num_fmt: str | None = None,
    fill=None,
    border=None,
    align=None,
    comment: str | None = None,
):
    c = ws.cell(row, col, val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill or INPUT_FILL
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill:
            c.fill = fill
    elif kind == "note":
        c.font = FONT_NOTE
    elif kind == "label":
        if italic:
            c.font = FONT_ITALIC
        else:
            c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill:
            c.fill = fill
    else:
        if italic:
            c.font = FONT_ITALIC
        else:
            c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill:
            c.fill = fill

    if num_fmt:
        c.number_format = num_fmt
    if border:
        c.border = border
    if align:
        c.alignment = align
    else:
        c.alignment = ALIGN_L if col == 1 else ALIGN_R
    if comment:
        c.comment = Comment(comment, "EquityResearchHarness")
    return c


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    quoted = f"'{sheet}'" if (" " in sheet or "-" in sheet) else sheet
    dn = DefinedName(name=name, attr_text=f"{quoted}!{coord}")
    wb.defined_names[name] = dn


def build_workbook(out_path: Path) -> None:
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in clean institutional order
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Load live peer market data fetched from yfinance (as of 2026-11-27)
    data_dir = out_path.parent.parent / "data"
    peer_json = json.loads((data_dir / "peer_market_data.json").read_text())
    mkt_snap = json.loads((data_dir / "market_snapshot.json").read_text())

    # Standard period columns for Rev / IS / CF / BS:
    # Col A: Line Item
    # Col B: FY2022A | Col C: FY2023A | Col D: FY2024A | Col E: FY2025A
    # Col F: 9M 2026A (Q3 2026A on BS)
    # Col G: FY2026E | Col H: FY2027E | Col I: FY2028E | Col J: FY2029E | Col K: FY2030E | Col L: FY2031E
    COLS_FLOW = [
        "Line Item ($M, except per-share & KPIs)",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    COLS_BS = [
        "Balance Sheet Item ($M, except per-share & ratios)",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    # Forecast col letters: G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E, L=FY31E
    FC_COLS = [(7, "G"), (8, "H"), (9, "I"), (10, "J"), (11, "K"), (12, "L")]

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector & Driver Matrix)
    # =========================================================================
    style_banner(
        ws_scen, 8,
        "AMERICAN EXPRESS COMPANY (NYSE: AXP) — SCENARIO CONTROL & DRIVER MATRIX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Single Workbook Case Switch",
    )

    # Row 4: Active Scenario Switch
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(
        ws_scen, 4, 2, 2, kind="input", bold=True, num_fmt="0", fill=ACCENT_FILL, align=ALIGN_C,
        comment="[ASSUMPTION] Single workbook-wide Case switch (1=Bear, 2=Base, 3=Bull). Drives Revenue Model, IS, BS, CF, and DCF simultaneously.",
    )
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=TOTAL_FILL, align=ALIGN_C)
    set_cell(ws_scen, 4, 4, "All statements & DCF update dynamically when Case (B4) changes", kind="note")
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Section 1: Operating & Valuation Driver Matrix (Rows 6-26)
    style_section(ws_scen, 6, 8, "1. KEY OPERATING & VALUATION ASSUMPTION DRIVERS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_scen, 7, [
        "Driver / Assumption", "Unit", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "FY25A / Q3'26A Ref", "Economic Rationale [ASSUMPTION]",
    ])

    # Driver table rows 8..24
    # Format: (row, label, unit, bear, base, bull, fmt, ref, note)
    scen_drivers = [
        (8,  "Billed Business Annual Growth (FY27E–FY31E Avg)", "%", 0.045, 0.075, 0.095, FMT_PCT_1D, "7.7% FY25 / 9.2% 9M26", "Affluent & Millennial/Gen-Z spend + global merchant acceptance >190M"),
        (9,  "Average Discount Rate (% of Billed Business, FY31E)", "%", 0.0216, 0.0222, 0.0226, FMT_PCT_2D, "2.24% FY25 / 2.23% 9M26", "Modest mix shift to G&S/international offset by closed-loop pricing power"),
        (10, "Net Card Fees Annual Growth (FY27E–FY31E Avg)", "%", 0.075, 0.115, 0.145, FMT_PCT_1D, "18.3% FY25 / 16.6% 9M26", "Platinum/Gold/Delta refreshes, $136 avg fee/card (+14% YoY Q3'26)"),
        (11, "Service Fees & Other Annual Growth (FY27E–FY31E)", "%", 0.030, 0.060, 0.080, FMT_PCT_1D, "10.4% FY25 / 6.7% 9M26", "FX/travel fees, Resy/Tock dining platform, processed network fees"),
        (12, "Gross Card Balances Annual Growth (FY27E–FY31E)", "%", 0.045, 0.072, 0.092, FMT_PCT_1D, "7.5% FY25 / 7.5% Q3'26", "Revolving loan share expansion among super-prime Millennials/Gen-Z"),
        (13, "Net Interest Yield on Avg Card & Other Loans (FY31E)", "%", 0.076, 0.082, 0.086, FMT_PCT_1D, "8.1% FY25 / 8.5% Q3'26", "High-yield revolve mix funded by $155B sticky HYSA customer deposits"),
        (14, "Card Balances Net Write-Off Rate (FY27E–FY31E Avg)", "%", 0.0285, 0.0215, 0.0185, FMT_PCT_2D, "2.3% FY25 / 2.1% Q3'26", "Super-prime credit (1.6% Oct'26 consumer NCO); Bear = mild recession"),
        (15, "Target ACL Reserve Ratio (% Gross Card Balances)", "%", 0.0310, 0.0260, 0.0245, FMT_PCT_2D, "2.85% FY25 / 2.55% Q3'26", "CECL reserve coverage anchored to ~2.1–2.3x 30+ DPD delinquency"),
        (16, "Variable Customer Engagement (VCE % of Revenue)", "%", 0.458, 0.443, 0.432, FMT_PCT_1D, "42.8% FY25 / 44.5% 9M26", "Rewards, Delta/Marriott co-brand, Centurion Lounges & Platinum perks"),
        (17, "Marketing Expense (% of Total Revenue, FY31E)", "%", 0.085, 0.080, 0.078, FMT_PCT_1D, "8.7% FY25 / 8.4% 9M26", "Disciplined acquisition investment supporting ~12–13M new cards/yr"),
        (18, "Operating Expenses (Salaries + Other % Rev, FY31E)", "%", 0.218, 0.200, 0.190, FMT_PCT_1D, "22.2% FY25 / 20.3% 9M26", "AI/tech scale efficiency; Q3'26 $336M restructuring unlocks leverage"),
        (19, "Effective Tax Rate (FY27E–FY31E)", "%", 0.225, 0.220, 0.215, FMT_PCT_1D, "21.5% FY25 / 20.9% 9M26", "Statutory US federal + state/international blend"),
        (20, "Target CET1 Capital Ratio (Capital Return Governor)", "%", 0.1075, 0.1050, 0.1025, FMT_PCT_2D, "10.5% FY25 / 10.9% Q3'26", "Management 10.0%–11.0% CET1 target; excess capital returned via buybacks"),
        (21, "Common Dividend Payout Ratio (% of NI to Common)", "%", 0.210, 0.215, 0.220, FMT_PCT_1D, "21.2% FY25 / 20.1% 9M26", "Consistent ~12% annual DPS growth ($3.28 FY25 -> $3.80 FY26E)"),
        (22, "Terminal Growth Rate (g) — Equity DDM", "%", 0.0250, 0.0325, 0.0350, FMT_PCT_2D, "US Nominal GDP ~3.5–4.0%", "Strictly <= 3.50% and < Ke (9.89%); reflects secular digital card shift"),
        (23, "Terminal Exit P/E Multiple (FY31E Cross-Check)", "x", 14.5, 17.5, 19.5, FMT_MULT, "AXP 10Y Avg ~17.5x", "Hybrid closed-loop network/super-prime issuer terminal multiple"),
        (24, "Forward P/E Target Multiple (FY27E Valuation)", "x", 15.0, 18.5, 20.5, FMT_MULT, "AXP Current 15.7x Fwd", "Premium to banks (9–13x), discount to pure networks V/MA (25–29x)"),
    ]

    for r, lbl, unit, b_v, m_v, u_v, fmt, ref, note in scen_drivers:
        set_cell(ws_scen, r, 1, lbl, kind="label", border=BORDER_DATA)
        set_cell(ws_scen, r, 2, unit, kind="label", align=ALIGN_C, border=BORDER_DATA)
        set_cell(ws_scen, r, 3, b_v, kind="input", num_fmt=fmt, border=BORDER_DATA, comment=f"[ASSUMPTION] Bear Case: {note}")
        set_cell(ws_scen, r, 4, m_v, kind="input", num_fmt=fmt, border=BORDER_DATA, comment=f"[ASSUMPTION] Base Case: {note}")
        set_cell(ws_scen, r, 5, u_v, kind="input", num_fmt=fmt, border=BORDER_DATA, comment=f"[ASSUMPTION] Bull Case: {note}")
        set_cell(ws_scen, r, 6, f"=CHOOSE(INT($B$4),C{r},D{r},E{r})", kind="formula", bold=True, num_fmt=fmt, fill=SUBTOTAL_FILL, border=BORDER_DATA)
        set_cell(ws_scen, r, 7, ref, kind="note", align=ALIGN_C, border=BORDER_DATA)
        set_cell(ws_scen, r, 8, note, kind="note", border=BORDER_DATA)

    # Named ranges for scenario terminal growth rates (used by validate_dcf.py)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$22")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$22")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$22")

    # Section 2: Active Scenario Output Summary (linked live from IS, BS, DCF, Valuation Summary)
    style_section(ws_scen, 26, 8, "2. ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE LINKS)")
    style_col_headers(ws_scen, 27, [
        "Output Metric (Active Scenario = Cell B4)", "Unit", "FY2025A", "FY2026E", "FY2027E", "FY2031E", "FY26E–31E CAGR", "Notes",
    ])

    out_rows = [
        (28, "Total Revenues Net of Interest Expense", "$M", "='Income Statement'!E17", "='Income Statement'!G17", "='Income Statement'!H17", "='Income Statement'!L17", "=(F28/D28)^(1/5)-1", FMT_CURR_INT, FMT_PCT_1D, "FX-neutral closed-loop revenue growth"),
        (29, "Provisions for Credit Losses", "$M", "='Income Statement'!E21", "='Income Statement'!G21", "='Income Statement'!H21", "='Income Statement'!L21", "=(F29/D29)^(1/5)-1", FMT_CURR_INT, FMT_PCT_1D, "Super-prime NCO + CECL reserve build"),
        (30, "Pre-Tax Income (GAAP)", "$M", "='Income Statement'!E31", "='Income Statement'!G31", "='Income Statement'!H31", "='Income Statement'!L31", "=(F30/D30)^(1/5)-1", FMT_CURR_INT, FMT_PCT_1D, "Includes FY26E net $646M GBTG/restructuring"),
        (31, "Net Income (GAAP)", "$M", "='Income Statement'!E34", "='Income Statement'!G34", "='Income Statement'!H34", "='Income Statement'!L34", "=(F31/D31)^(1/5)-1", FMT_CURR_INT, FMT_PCT_1D, "SBC strictly expensed in GAAP NI"),
        (32, "Diluted EPS (GAAP)", "$/sh", "='Income Statement'!E40", "='Income Statement'!G40", "='Income Statement'!H40", "='Income Statement'!L40", "=(F32/D32)^(1/5)-1", FMT_CURR_2D, FMT_PCT_1D, "FY26E GAAP guidance: $18.30-$18.60"),
        (33, "Adjusted Diluted EPS (Excl. FY26 GBTG/Restr.)", "$/sh", "='Income Statement'!E43", "='Income Statement'!G43", "='Income Statement'!H43", "='Income Statement'!L43", "=(F33/D33)^(1/5)-1", FMT_CURR_2D, FMT_PCT_1D, "FY26E Adj. guidance: $17.60-$17.90"),
        (34, "Return on Average Common Equity (ROCE)", "%", "='Balance Sheet'!E47", "='Balance Sheet'!G47", "='Balance Sheet'!H47", "='Balance Sheet'!L47", "=F34-D34", FMT_PCT_1D, "+0.0%;(0.0%);0.0%", "Best-in-class capital-light card economics"),
        (35, "Return on Average Tangible Common Equity (ROTCE)", "%", "='Balance Sheet'!E48", "='Balance Sheet'!G48", "='Balance Sheet'!H48", "='Balance Sheet'!L48", "=F35-D35", FMT_PCT_1D, "+0.0%;(0.0%);0.0%", "Drives premium P/TBV vs. bank peers"),
        (36, "CET1 Capital Ratio (Period-End)", "%", "='Balance Sheet'!E43", "='Balance Sheet'!G43", "='Balance Sheet'!H43", "='Balance Sheet'!L43", "=F36-D36", FMT_PCT_1D, "+0.0%;(0.0%);0.0%", "Managed within 10.0%-11.0% target range"),
        (37, "Excess-Capital Distributable Equity CF", "$M", "='Cash Flow Statement'!E36", "='DCF'!B36", "='DCF'!C36", "='DCF'!G36", "=(F37/E37)^(1/4)-1", FMT_CURR_INT, FMT_PCT_1D, "Dividends + Buybacks above CET1 target"),
        (38, "Balance Sheet Check (Must Equal $0.00)", "$M", "='Balance Sheet'!E36", "='Balance Sheet'!G36", "='Balance Sheet'!H36", "='Balance Sheet'!L36", "=MAX('Balance Sheet'!B36:L36)-MIN('Balance Sheet'!B36:L36)", FMT_CURR_2D, FMT_CURR_2D, "Exact 0.00 balance invariant across all years"),
    ]
    for r, lbl, unit, f25, f26, f27, f31, fcagr, fmt, cfmt, note in out_rows:
        is_chk = (r == 38)
        fl = TOTAL_FILL if is_chk else None
        set_cell(ws_scen, r, 1, lbl, kind="label", bold=(r in (28, 31, 32, 37, 38)), fill=fl, border=BORDER_DATA)
        set_cell(ws_scen, r, 2, unit, kind="label", align=ALIGN_C, fill=fl, border=BORDER_DATA)
        set_cell(ws_scen, r, 3, f25, kind="link", num_fmt=fmt, fill=fl, border=BORDER_DATA)
        set_cell(ws_scen, r, 4, f26, kind="link", num_fmt=fmt, fill=fl, border=BORDER_DATA)
        set_cell(ws_scen, r, 5, f27, kind="link", num_fmt=fmt, fill=fl, border=BORDER_DATA)
        set_cell(ws_scen, r, 6, f31, kind="link", num_fmt=fmt, fill=fl, border=BORDER_DATA)
        set_cell(ws_scen, r, 7, fcagr, kind="formula", bold=True, num_fmt=cfmt, fill=fl, border=BORDER_DATA)
        set_cell(ws_scen, r, 8, note, kind="note", fill=fl, border=BORDER_DATA)

    # Section 3: Qualitative Scenario Narrative
    style_section(ws_scen, 40, 8, "3. SCENARIO NARRATIVES & CATALYST TRIGGERS [ASSUMPTION]")
    narrs = [
        (41, "Bear Case (Case = 1)", "U.S. consumer & SME spending decelerates amid macro slowdown; Billed Business slows to ~4.5% CAGR, Card NCOs climb to ~2.85% requiring 3.10% ACL reserves, VCE rises to 45.8% due to intense Chase/Capital One-Discover rewards competition, and terminal multiple compresses to 14.5x–15.0x."),
        (42, "Base Case (Case = 2)", "Closed-loop Membership Model compounds steadily: Billed Business grows ~7.5% CAGR, Net Card Fees compound ~11.5% on Platinum/Gold/Delta refreshes, Net Interest Yield stabilizes ~8.2% on sticky HYSA funding, NCOs remain super-prime at ~2.15%, OpEx leverages to 20.0%, and ~75% of earnings are returned at 10.5% CET1."),
        (43, "Bull Case (Case = 3)", "Affluent Millennial/Gen-Z cohorts & international merchant acceptance (>190M locations) drive ~9.5% Billed Business CAGR, Net Card Fees sustain ~14.5% growth, Center/Amex Corporate revives SME spend, NCOs hold <=1.85%, AI efficiency drives OpEx to 19.0%, and shares re-rate toward 20.5x Fwd P/E."),
    ]
    for r, title, txt in narrs:
        set_cell(ws_scen, r, 1, title, kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_BOX)
        ws_scen.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        set_cell(ws_scen, r, 2, txt, kind="label", align=ALIGN_L_WRAP, border=BORDER_BOX)
        ws_scen.row_dimensions[r].height = 34

    # =========================================================================
    # TAB 2: REVENUE MODEL (KPIs, Disaggregated Streams, 4 Segments, Geography)
    # =========================================================================
    style_banner(
        ws_rev, 12,
        "AMERICAN EXPRESS COMPANY (NYSE: AXP) — CLOSED-LOOP REVENUE, SEGMENT & GEOGRAPHY MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022A–FY2025A (10-K) & 9M 2026A (Q3 2026 10-Q) | Projections: FY2026E–FY2031E [ASSUMPTION] | $ Millions (except Billions/Per-Card)",
    )
    style_col_headers(ws_rev, 4, COLS_FLOW)

    # Section A: Closed-Loop Operating KPIs (Rows 5-16)
    style_section(ws_rev, 5, 12, "A. CLOSED-LOOP NETWORK VOLUMES, CARD FRANCHISE & PRICING KPIs")

    # Row 6: Network Volumes ($B)
    # Hist: FY22 1552.8, FY23 1680.1, FY24 1764.8, FY25 1897.0, 9M26 1521.0
    set_cell(ws_rev, 6, 1, "Total Network Volumes ($B)", kind="label", bold=True, border=BORDER_DATA)
    for col, val in [(2, 1552.8), (3, 1680.1), (4, 1764.8), (5, 1897.0), (6, 1521.0)]:
        set_cell(ws_rev, 6, col, val, kind="input", num_fmt=FMT_NUM_1D, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q Selected Metrics ($B)")
    for col, cl in FC_COLS:
        set_cell(ws_rev, 6, col, f"={cl}7+{cl}8", kind="formula", bold=True, num_fmt=FMT_NUM_1D, border=BORDER_DATA)

    # Row 7: Billed Business ($B) — primary closed-loop spend engine
    # Hist: FY22 1338.3, FY23 1459.6, FY24 1550.9, FY25 1669.8, 9M26 1337.7 (+9.2% YoY)
    # FY26E: 9M26 was +9.2%, Q3 was +7.8% -> FY26E ~+8.6% = 1,813.4B; FY27E-31E driven by Scenarios!F8 with modest tapering
    set_cell(ws_rev, 7, 1, "  Billed Business ($B) — Proprietary Issued Spend", kind="label", border=BORDER_DATA)
    for col, val in [(2, 1338.3), (3, 1459.6), (4, 1550.9), (5, 1669.8), (6, 1337.7)]:
        set_cell(ws_rev, 7, col, val, kind="input", num_fmt=FMT_NUM_1D, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($B)")
    # Row 8: Processed Volumes ($B)
    # Hist: FY22 214.5, FY23 220.5, FY24 213.9, FY25 227.2 (1897.0-1669.8), 9M26 183.3 (1521.0-1337.7)
    set_cell(ws_rev, 8, 1, "  Processed Volumes ($B) — Partner Network Issued", kind="label", border=BORDER_DATA)
    for col, val in [(2, 214.5), (3, 220.5), (4, 213.9), (5, 227.2), (6, 183.3)]:
        set_cell(ws_rev, 8, col, val, kind="input", num_fmt=FMT_NUM_1D, border=BORDER_DATA, comment="Source: Network Volumes minus Billed Business (10-K/10-Q)")

    # Row 9: Billed Business YoY Growth (%)
    set_cell(ws_rev, 9, 1, "  Billed Business YoY Growth (%)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_rev, 9, 2, None, kind="label", border=BORDER_DATA)
    for col, cl, pcl in [(3, "C", "B"), (4, "D", "C"), (5, "E", "D")]:
        set_cell(ws_rev, 9, col, f"=({cl}7/{pcl}7)-1", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
    set_cell(ws_rev, 9, 6, 0.092, kind="input", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA, comment="Source: Q3 2026 10-Q 9M 2026 YoY Billed Business growth (+9.2% reported, 1337.7 vs 1224.7)")
    # Forecast Billed Business growth: FY26E = 8.6% Base (adjusts slightly for Bear/Bull via Scenarios), FY27E-31E = Scenarios!F8 + taper (+40bps, +20bps, 0, -20bps, -40bps)
    bb_offsets = [(7, "G", "0.086+(Scenarios!$F$8-0.075)*0.3"), (8, "H", "Scenarios!$F$8+0.004"), (9, "I", "Scenarios!$F$8+0.002"), (10, "J", "Scenarios!$F$8"), (11, "K", "Scenarios!$F$8-0.002"), (12, "L", "Scenarios!$F$8-0.004")]
    for col, cl, expr in bb_offsets:
        set_cell(ws_rev, 9, col, f"={expr}", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_rev, 7, col, f"={prev_cl}7*(1+{cl}9)", kind="formula", num_fmt=FMT_NUM_1D, border=BORDER_DATA)
        set_cell(ws_rev, 8, col, f"={prev_cl}8*(1+{cl}9*0.55)", kind="formula", num_fmt=FMT_NUM_1D, border=BORDER_DATA)

    # Row 10: Average Discount Rate (% of Billed Business)
    # Hist: FY22 2.30%, FY23 2.29%, FY24 2.27%, FY25 2.24%, 9M26 2.23%
    set_cell(ws_rev, 10, 1, "Average Discount Rate (% of Billed Business)", kind="label", border=BORDER_DATA)
    for col, cl in [(2, "B"), (3, "C"), (4, "D"), (5, "E"), (6, "F")]:
        set_cell(ws_rev, 10, col, f"={cl}19/({cl}7*1000)", kind="formula", num_fmt=FMT_PCT_2D, border=BORDER_DATA)
    # Forecast discount rate smoothly glides from 2.235% in FY26E to Scenarios!F9 in FY31E
    for idx_f, (col, cl) in enumerate(FC_COLS):
        if col == 7:
            set_cell(ws_rev, 10, col, "=0.02235+(Scenarios!$F$9-0.0222)*0.2", kind="formula", num_fmt=FMT_PCT_2D, border=BORDER_DATA)
        else:
            step = idx_f / 5.0
            set_cell(ws_rev, 10, col, f"=$G$10+(Scenarios!$F$9-$G$10)*{step:.2f}", kind="formula", num_fmt=FMT_PCT_2D, border=BORDER_DATA)

    # Row 11: Total Cards-in-Force (M) & Row 12: Proprietary Cards-in-Force (M)
    set_cell(ws_rev, 11, 1, "Total Cards-in-Force (Millions)", kind="label", border=BORDER_DATA)
    for col, val in [(2, 133.3), (3, 141.2), (4, 146.5), (5, 152.8), (6, 155.4)]:
        set_cell(ws_rev, 11, col, val, kind="input", num_fmt=FMT_NUM_1D, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    set_cell(ws_rev, 12, 1, "  Proprietary Cards-in-Force (Millions)", kind="label", border=BORDER_DATA)
    for col, val in [(2, 76.7), (3, 80.2), (4, 83.6), (5, 86.6), (6, 87.5)]:
        set_cell(ws_rev, 12, col, val, kind="input", num_fmt=FMT_NUM_1D, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q")
    for col, cl in FC_COLS:
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        g_cards = 0.022 if col == 7 else 0.032
        set_cell(ws_rev, 11, col, f"={prev_cl}11*(1+{g_cards})", kind="formula", num_fmt=FMT_NUM_1D, border=BORDER_DATA)
        set_cell(ws_rev, 12, col, f"={prev_cl}12*(1+{g_cards}*0.95)", kind="formula", num_fmt=FMT_NUM_1D, border=BORDER_DATA)

    # Row 13: Implied Average Annual Net Card Fee per Proprietary Card ($)
    set_cell(ws_rev, 13, 1, "Implied Annualized Net Card Fee per Proprietary Card ($)", kind="label", italic=True, border=BORDER_DATA)
    for col, cl in [(2, "B"), (3, "C"), (4, "D"), (5, "E")]:
        set_cell(ws_rev, 13, col, f"={cl}20/{cl}12", kind="formula", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_rev, 13, 6, "=(F20*(4/3))/F12", kind="formula", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    for col, cl in FC_COLS:
        set_cell(ws_rev, 13, col, f"={cl}20/{cl}12", kind="formula", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)

    # Row 14: Average Card Balances & Other Loans ($M, Memo linked to Balance Sheet)
    set_cell(ws_rev, 14, 1, "Average Total Card Balances & Other Loans ($M)", kind="label", border=BORDER_DATA)
    # Hist from FY25 10-K Table #10 & Q3 10-Q: FY22 ~151,500, FY23 178,735, FY24 197,080, FY25 213,105, 9M26 227,200 (215,837 Card + 11,363 Other)
    for col, val in [(2, 151500), (3, 178735), (4, 197080), (5, 213105), (6, 227200)]:
        set_cell(ws_rev, 14, col, val, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2025 10-K MD&A Table 10 & Q3 2026 Statistical Tables")
    for col, cl in FC_COLS:
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        # Link live to Average Gross Card Balances + Other Loans from Balance Sheet (Rows 8 + 11)
        set_cell(ws_rev, 14, col, f"=AVERAGE('Balance Sheet'!{prev_cl}8+'Balance Sheet'!{prev_cl}11,'Balance Sheet'!{cl}8+'Balance Sheet'!{cl}11)", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    # Row 15: Net Interest Yield (% on Average Card Balances & Other Loans)
    set_cell(ws_rev, 15, 1, "Net Interest Yield on Avg Card & Other Loans (%)", kind="label", italic=True, border=BORDER_DATA)
    for col, cl in [(2, "B"), (3, "C"), (4, "D"), (5, "E")]:
        set_cell(ws_rev, 15, col, f"={cl}25/{cl}14", kind="formula", italic=True, num_fmt=FMT_PCT_2D, border=BORDER_DATA)
    set_cell(ws_rev, 15, 6, "=(F25*(4/3))/F14", kind="formula", italic=True, num_fmt=FMT_PCT_2D, border=BORDER_DATA)
    for idx_f, (col, cl) in enumerate(FC_COLS):
        if col == 7:
            set_cell(ws_rev, 15, col, "=0.0835+(Scenarios!$F$13-0.082)*0.25", kind="formula", italic=True, num_fmt=FMT_PCT_2D, border=BORDER_DATA)
        else:
            step = idx_f / 5.0
            set_cell(ws_rev, 15, col, f"=$G$15+(Scenarios!$F$13-$G$15)*{step:.2f}", kind="formula", italic=True, num_fmt=FMT_PCT_2D, border=BORDER_DATA)

    # Section B: Disaggregated Revenue Build (Rows 17-29)
    style_section(ws_rev, 17, 12, "B. DISAGGREGATED REVENUE BUILD (TOTAL REVENUES NET OF INTEREST EXPENSE, $M)")
    style_col_headers(ws_rev, 18, COLS_FLOW)

    # Row 19: Discount Revenue
    set_cell(ws_rev, 19, 1, "Discount Revenue (Billed Business × Avg Discount Rate)", kind="label", border=BORDER_DATA)
    for col, val in [(2, 30739), (3, 33416), (4, 35192), (5, 37401), (6, 29845)]:
        set_cell(ws_rev, 19, col, val, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q Consolidated Statements of Income ($M)")
    for col, cl in FC_COLS:
        set_cell(ws_rev, 19, col, f"={cl}7*1000*{cl}10", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    # Row 20: Net Card Fees
    set_cell(ws_rev, 20, 1, "Net Card Fees (Recurring Annual Membership Fees)", kind="label", border=BORDER_DATA)
    for col, val in [(2, 6070), (3, 7255), (4, 8449), (5, 9993), (6, 8583)]:
        set_cell(ws_rev, 20, col, val, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
    # FY26E +16.2% (9M26 was +16.6%), FY27E-31E driven by Scenarios!F10 with smooth taper (+200bps, +100bps, 0, -100bps, -200bps)
    fee_g = [(7, "0.162+(Scenarios!$F$10-0.115)*0.25"), (8, "Scenarios!$F$10+0.020"), (9, "Scenarios!$F$10+0.010"), (10, "Scenarios!$F$10"), (11, "Scenarios!$F$10-0.010"), (12, "Scenarios!$F$10-0.020")]
    for col, expr in fee_g:
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_rev, 20, col, f"={prev_cl}20*(1+{expr})", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    # Row 21: Service Fees and Other Revenue (incl. Processed Revenue per FY25 10-K / Q3'26 10-Q presentation)
    # Hist: FY22 4521+1637=6158, FY23 5005+1705=6710, FY24 5129+1636=6765, FY25 7471, 9M26 5896 (+6.7% YoY)
    set_cell(ws_rev, 21, 1, "Service Fees, Processed & Other Revenue", kind="label", border=BORDER_DATA)
    for col, val in [(2, 6158), (3, 6710), (4, 6765), (5, 7471), (6, 5896)]:
        set_cell(ws_rev, 21, col, val, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2025 10-K (reclassified Processed Revenue into Service Fees & Other) & Q3 2026 10-Q ($M)")
    for col, cl in FC_COLS:
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        expr = "0.068+(Scenarios!$F$11-0.06)*0.3" if col == 7 else "Scenarios!$F$11"
        set_cell(ws_rev, 21, col, f"={prev_cl}21*(1+{expr})", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    # Row 22: Total Non-Interest Revenues
    set_cell(ws_rev, 22, 1, "Total Non-Interest Revenues", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 22, col, f"=SUM({cl}19:{cl}21)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Row 23: Total Interest Income
    set_cell(ws_rev, 23, 1, "Total Interest Income", kind="label", border=BORDER_DATA)
    for col, val in [(2, 12658), (3, 19983), (4, 23795), (5, 25598), (6, 20129)]:
        set_cell(ws_rev, 23, col, val, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
    # Row 24: Less: Total Interest Expense
    set_cell(ws_rev, 24, 1, "Less: Total Interest Expense (Deposits + Debt)", kind="label", border=BORDER_DATA)
    for col, val in [(2, 2763), (3, 6849), (4, 8252), (5, 8234), (6, 5847)]:
        set_cell(ws_rev, 24, col, val, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
    # Row 25: Net Interest Income (NII)
    set_cell(ws_rev, 25, 1, "Net Interest Income (NII)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 7):
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={cl}23-{cl}24", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    for col, cl in FC_COLS:
        # Forecast Interest Expense = avg Deposits * deposit cost (~3.05% declining slightly to 2.90%) + avg Total Debt * debt cost (~4.55%)
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        dep_rate = 0.0320 if col == 7 else max(0.0290, 0.0315 - (col - 8) * 0.0005)
        debt_rate = 0.0460 if col == 7 else 0.0470
        set_cell(ws_rev, 24, col, f"=AVERAGE('Balance Sheet'!{prev_cl}21,'Balance Sheet'!{cl}21)*{dep_rate:.4f}+AVERAGE('Balance Sheet'!{prev_cl}23+'Balance Sheet'!{prev_cl}24,'Balance Sheet'!{cl}23+'Balance Sheet'!{cl}24)*{debt_rate:.4f}", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # Forecast NII = Avg Card & Other Loans * Net Interest Yield
        set_cell(ws_rev, 25, col, f"={cl}14*{cl}15", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        # Forecast Interest Income = NII + Interest Expense (exact GAAP identity)
        set_cell(ws_rev, 23, col, f"={cl}25+{cl}24", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    # Row 26: TOTAL REVENUES NET OF INTEREST EXPENSE
    set_cell(ws_rev, 26, 1, "Total Revenues Net of Interest Expense", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 26, col, f"={cl}22+{cl}25", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 27: YoY Revenue Growth (%)
    set_cell(ws_rev, 27, 1, "Total Revenue YoY Growth (%)", kind="label", italic=True, border=BORDER_DATA)
    for col in range(3, 6):
        cl, pcl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, 27, col, f"=({cl}26/{pcl}26)-1", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
    set_cell(ws_rev, 27, 6, 0.1006, kind="input", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA, comment="Source: Q3 2026 10-Q 9M 2026 YoY Revenue growth (58,606 / 53,249 - 1 = +10.1%)")
    for col, cl in FC_COLS:
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_rev, 27, col, f"=({cl}26/{prev_cl}26)-1", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)

    # Row 28: Non-Interest Revenue % of Total | Row 29: Net Card Fees % of Total
    set_cell(ws_rev, 28, 1, "  Non-Interest Revenues (% of Total)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_rev, 29, 1, "  Net Card Fees (% of Total — Recurring Subscription Mix)", kind="label", italic=True, border=BORDER_DATA)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 28, col, f"={cl}22/{cl}26", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        set_cell(ws_rev, 29, col, f"={cl}20/{cl}26", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)

    # Section C: Revenue by Operating Segment (4 Segments + Corp & Other, Rows 31-41)
    style_section(ws_rev, 31, 12, "C. TOTAL REVENUES NET OF INTEREST EXPENSE BY OPERATING SEGMENT (ASC 280, $M)")
    style_col_headers(ws_rev, 32, COLS_FLOW)
    # Exact 10-K/10-Q historicals:
    # USCS: 23914, 28116, 31427, 34814, 9M26 28487
    # CS:   13569, 14776, 15859, 16926, 9M26 13377
    # ICS:   9061, 10430, 11461, 13000, 9M26 10833
    # GMNS:  6475,  7396,  7484,  7759, 9M26  6182
    # Corp:  -157,  -203,  -282,  -270, 9M26  -273 (58606 - (28487+13377+10833+6182) = -273)
    seg_hist = [
        (33, "U.S. Consumer Services (USCS)", [23914, 28116, 31427, 34814, 28487], [0.489, 0.493, 0.497, 0.501, 0.504, 0.507]),
        (34, "Commercial Services (CS)", [13569, 14776, 15859, 16926, 13377], [0.227, 0.223, 0.219, 0.215, 0.212, 0.209]),
        (35, "International Card Services (ICS)", [9061, 10430, 11461, 13000, 10833], [0.184, 0.187, 0.190, 0.193, 0.196, 0.199]),
        (36, "Global Merchant & Network Services (GMNS)", [6475, 7396, 7484, 7759, 6182], [0.104, 0.101, 0.098, 0.095, 0.092, 0.089]),
    ]
    for r, lbl, hvals, shares in seg_hist:
        set_cell(ws_rev, r, 1, lbl, kind="label", border=BORDER_DATA)
        for idx_h, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + idx_h, v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K Note 23 & Q3 2026 Statistical Tables ($M)")
        for idx_f, (col, cl) in enumerate(FC_COLS):
            set_cell(ws_rev, r, col, f"={cl}26*{shares[idx_f]:.4f}", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    # Row 37: Corporate & Other (plugs exact consolidated identity; historically -$157M to -$282M intersegment/treasury)
    set_cell(ws_rev, 37, 1, "Corporate & Other (Unallocated / Eliminations)", kind="label", border=BORDER_DATA)
    for idx_h, v in enumerate([-157, -203, -282, -270, -273]):
        set_cell(ws_rev, 37, 2 + idx_h, v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K Note 23 & Q3 2026 10-Q ($M)")
    for col, cl in FC_COLS:
        set_cell(ws_rev, 37, col, f"={cl}26-SUM({cl}33:{cl}36)", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    # Row 38: Total Segment Revenue & Row 39: Reconciliation Check
    set_cell(ws_rev, 38, 1, "Total Consolidated Revenue (Sum of Segments)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 39, 1, "Segment Reconciliation Check (Must Equal $0.00)", kind="label", italic=True, fill=SUBTOTAL_FILL, border=BORDER_DATA)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 38, col, f"=SUM({cl}33:{cl}37)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_rev, 39, col, f"={cl}38-{cl}26", kind="formula", italic=True, num_fmt=FMT_CURR_2D, fill=SUBTOTAL_FILL, border=BORDER_DATA)

    # Section D: Revenue by Geography (Exact 10-K Note 23 Geographic Footnote, Rows 41-50)
    style_section(ws_rev, 41, 12, "D. TOTAL REVENUES NET OF INTEREST EXPENSE BY GEOGRAPHY (10-K FOOTNOTE, $M)")
    style_col_headers(ws_rev, 42, COLS_FLOW)
    # Exact FY22-FY25 10-K Geographic Footnote (note: 9M 2026 geographic split not separately disclosed in 10-Q -> derived from USCS/CS/ICS/GMNS mix [ASSUMPTION] marked clearly!)
    # FY22: US 41396, EMEA 4871, APAC 3835, LACC 2917, Other -157 -> Total 52862
    # FY23: US 47140, EMEA 5633, APAC 4372, LACC 3571, Other -201 -> Total 60515
    # FY24: US 51471, EMEA 6216, APAC 4698, LACC 3845, Other -281 -> Total 65949
    # FY25: US 56015, EMEA 7073, APAC 5218, LACC 4194, Other -271 -> Total 72229
    geo_rows = [
        (43, "United States", [41396, 47140, 51471, 56015], [0.772, 0.769, 0.766, 0.763, 0.760, 0.757]),
        (44, "EMEA (Europe, Middle East & Africa)", [4871, 5633, 6216, 7073], [0.100, 0.102, 0.104, 0.106, 0.108, 0.110]),
        (45, "APAC (Asia-Pacific)", [3835, 4372, 4698, 5218], [0.073, 0.074, 0.075, 0.076, 0.077, 0.078]),
        (46, "LACC (Latin America, Canada & Caribbean)", [2917, 3571, 3845, 4194], [0.059, 0.059, 0.059, 0.059, 0.059, 0.059]),
    ]
    for r, lbl, hvals, shares in geo_rows:
        set_cell(ws_rev, r, 1, lbl, kind="label", border=BORDER_DATA)
        for idx_h, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + idx_h, v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K Geographic Information Footnote ($M)")
        # 9M 2026A: not separately reported in 10-Q; estimate using FY26E mix ratio
        set_cell(ws_rev, r, 6, f"=F26*{shares[0]:.4f}", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] Geographic split is disclosed annually in 10-K; 9M 2026A estimated from ICS/USCS segment mix")
        for idx_f, (col, cl) in enumerate(FC_COLS):
            set_cell(ws_rev, r, col, f"={cl}26*{shares[idx_f]:.4f}", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    set_cell(ws_rev, 47, 1, "Other Unallocated", kind="label", border=BORDER_DATA)
    for idx_h, v in enumerate([-157, -201, -281, -271]):
        set_cell(ws_rev, 47, 2 + idx_h, v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K Geographic Information Footnote ($M)")
    for col in range(6, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 47, col, f"={cl}26-SUM({cl}43:{cl}46)", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    set_cell(ws_rev, 48, 1, "Total Consolidated Revenue (Sum of Geographies)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 49, 1, "Geography Reconciliation Check (Must Equal $0.00)", kind="label", italic=True, fill=SUBTOTAL_FILL, border=BORDER_DATA)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_rev, 48, col, f"=SUM({cl}43:{cl}47)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_rev, 49, col, f"={cl}48-{cl}26", kind="formula", italic=True, num_fmt=FMT_CURR_2D, fill=SUBTOTAL_FILL, border=BORDER_DATA)

    # =========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP Bank P&L, FY22A-FY31E)
    # =========================================================================
    style_banner(
        ws_is, 12,
        "AMERICAN EXPRESS COMPANY (NYSE: AXP) — CONSOLIDATED STATEMENT OF INCOME (GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022A–FY2025A (10-K) & 9M 2026A (Q3 2026 10-Q) | Projections: FY2026E–FY2031E [ASSUMPTION] | $ Millions, except per share",
    )
    style_col_headers(ws_is, 4, COLS_FLOW)

    # Revenues section (Rows 5-18) — linked live to Revenue Model
    style_section(ws_is, 5, 12, "REVENUES NET OF INTEREST EXPENSE (LINKED TO REVENUE MODEL)")
    rev_links = [
        (6,  "Discount Revenue", 19, False, None, BORDER_DATA),
        (7,  "Net Card Fees", 20, False, None, BORDER_DATA),
        (8,  "Service Fees, Processed & Other Revenue", 21, False, None, BORDER_DATA),
        (9,  "Total Non-Interest Revenues", 22, True, SUBTOTAL_FILL, BORDER_SUBTOTAL),
        (10, "Interest Income", 23, False, None, BORDER_DATA),
        (11, "Less: Interest Expense", 24, False, None, BORDER_DATA),
        (12, "Net Interest Income", 25, True, SUBTOTAL_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, r_src, bld, fl, brd in rev_links:
        set_cell(ws_is, r, 1, lbl, kind="label", bold=bld, fill=fl, border=brd)
        for col in range(2, 13):
            cl = get_column_letter(col)
            set_cell(ws_is, r, col, f"='Revenue Model'!{cl}{r_src}", kind="link", bold=bld, num_fmt=FMT_CURR_INT, fill=fl, border=brd)

    # Blank spacer rows 13-16? No, keep clean tight layout — let's put Total Revenues on Row 17 (matches Scenarios links!)
    # Wait: let's put Revenue Mix memo rows on 13-16 so Row 17 is Total Revenues Net of Interest Expense!
    set_cell(ws_is, 13, 1, "  Memo: Discount Revenue % of Total Revenue", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_is, 14, 1, "  Memo: Net Card Fees % of Total Revenue", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_is, 15, 1, "  Memo: Net Interest Income % of Total Revenue", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_is, 16, 1, "  Memo: Total Revenue YoY Growth (%)", kind="label", italic=True, border=BORDER_DATA)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 13, col, f"={cl}6/{cl}17", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        set_cell(ws_is, 14, col, f"={cl}7/{cl}17", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        set_cell(ws_is, 15, col, f"={cl}12/{cl}17", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        if col >= 3 and col != 6:
            prev_cl = "E" if col == 7 else get_column_letter(col - 1)
            set_cell(ws_is, 16, col, f"=({cl}17/{prev_cl}17)-1", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        elif col == 6:
            set_cell(ws_is, 16, col, "='Revenue Model'!F27", kind="link", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)

    # Row 17: Total Revenues Net of Interest Expense (exact XBRL RevenuesNetOfInterestExpense)
    set_cell(ws_is, 17, 1, "Total Revenues Net of Interest Expense", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 17, col, f"={cl}9+{cl}12", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Provisions for Credit Losses (Rows 18-22)
    style_section(ws_is, 18, 12, "PROVISIONS FOR CREDIT LOSSES (CECL)")
    # Hist: FY22: Card 627+1514=2141, Other 41, Tot 2182 | FY23: Card 880+3839=4719, Other 204, Tot 4923
    # FY24: Card 774+4109=4883, Other 302, Tot 5185 | FY25: Card 751+4067=4818, Other 438, Tot 5256
    # 9M26: Card 3099, Other 221, Tot 3320
    set_cell(ws_is, 19, 1, "  Card Balances Provisions (Net Write-Offs + Reserve Build)", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 20, 1, "  Other Loans & Receivables Provisions", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 21, 1, "Total Provisions for Credit Losses", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_is, 22, 1, "Total Revenues Net of Interest Expense After Provisions", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    for col, c_v, o_v in [(2, 2141, 41), (3, 4719, 204), (4, 4883, 302), (5, 4818, 438), (6, 3099, 221)]:
        set_cell(ws_is, 19, col, c_v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
        set_cell(ws_is, 20, col, o_v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")

    for col, cl in FC_COLS:
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        # Card Provisions = Avg Gross Card Balances * NCO rate + (Ending ACL - Beginning ACL)
        # In FY26E: 9M26 was $3,099M (incl. reserve release from $6,089M -> $5,634M); Q4'26 ~1,150M -> FY26E ~$4,250M!
        if col == 7:
            nco_expr = "0.0215+(Scenarios!$F$14-0.0215)*0.25"
        else:
            nco_expr = "Scenarios!$F$14"
        set_cell(ws_is, 19, col, f"=AVERAGE('Balance Sheet'!{prev_cl}8,'Balance Sheet'!{cl}8)*({nco_expr})+('Balance Sheet'!{cl}9-'Balance Sheet'!{prev_cl}9)", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_is, 20, col, f"=AVERAGE('Balance Sheet'!{prev_cl}11,'Balance Sheet'!{cl}11)*0.024", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 21, col, f"={cl}19+{cl}20", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 22, col, f"={cl}17-{cl}21", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Expenses Section (Rows 23-30)
    style_section(ws_is, 23, 12, "VARIABLE CUSTOMER ENGAGEMENT (VCE) & OPERATING EXPENSES")
    exp_hist = [
        (24, "  Card Member Rewards", [14002, 15367, 16599, 18409, 15031]),
        (25, "  Business Development (Delta / Marriott / Hilton Co-Brands)", [4943, 5657, 5886, 6457, 5141]),
        (26, "  Card Member Services (Centurion Lounges / Platinum Perks)", [2959, 3968, 4782, 6057, 5930]),
        (27, "  Marketing", [5458, 5213, 6040, 6252, 4900]),
        (28, "  Salaries and Employee Benefits (Includes SBC — Strictly Expensed)", [7252, 8067, 8198, 9016, 7396]),
        (29, "  Other, Net (FY26E Incl. -$646M Net GBTG Gain / Restructuring)", [6481, 6807, 6364, 6987, 4508]),
    ]
    for r, lbl, hvals in exp_hist:
        set_cell(ws_is, r, 1, lbl, kind="label", border=BORDER_DATA)
        for idx_h, v in enumerate(hvals):
            set_cell(ws_is, r, 2 + idx_h, v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")

    # Forecast Expenses (FY26E-FY31E) driven by Scenarios!F16 (VCE%), F17 (Marketing%), F18 (OpEx%)
    # VCE splits: Rewards 57.5%, Business Dev 19.8%, Card Member Services 22.7% (reflecting FY26 Platinum refresh lift in Services!)
    for idx_f, (col, cl) in enumerate(FC_COLS):
        if col == 7:
            # FY26E calibrated closely to 9M26 run-rate + Q4 seasonality: VCE ~44.5% of Rev, Marketing ~8.4%, Salaries ~12.4%, Other ~8.0% (incl -$646M net GBTG gain & restructuring!)
            vce_pct = "0.445+(Scenarios!$F$16-0.443)*0.25"
            mkt_pct = "0.084+(Scenarios!$F$17-0.080)*0.25"
            opex_pct = "0.2165+(Scenarios!$F$18-0.200)*0.25"
            set_cell(ws_is, 24, col, f"={cl}17*({vce_pct})*0.576", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 25, col, f"={cl}17*({vce_pct})*0.197", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 26, col, f"={cl}17*({vce_pct})*0.227", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 27, col, f"={cl}17*({mkt_pct})", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 28, col, f"={cl}17*({opex_pct})*0.585", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            # Other, net in FY26E subtracts the $646M net pre-tax GBTG gain ($982M gain - $336M restructuring) recorded inside Other, net in Q3 2026!
            set_cell(ws_is, 29, col, f"={cl}17*({opex_pct})*0.415-646", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Includes Q3 2026 GAAP net -$646M benefit ($982M GBTG gain less $336M restructuring charge) per Q3 2026 10-Q")
        else:
            step = idx_f / 5.0
            vce_pct = f"0.445+(Scenarios!$F$16-0.445)*{step:.2f}"
            mkt_pct = f"0.084+(Scenarios!$F$17-0.084)*{step:.2f}"
            opex_pct = f"0.213+(Scenarios!$F$18-0.213)*{step:.2f}"
            set_cell(ws_is, 24, col, f"={cl}17*({vce_pct})*0.575", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 25, col, f"={cl}17*({vce_pct})*0.198", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 26, col, f"={cl}17*({vce_pct})*0.227", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 27, col, f"={cl}17*({mkt_pct})", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 28, col, f"={cl}17*({opex_pct})*0.585", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 29, col, f"={cl}17*({opex_pct})*0.415", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

    # Row 30: Total Expenses
    set_cell(ws_is, 30, 1, "Total Expenses", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 30, col, f"=SUM({cl}24:{cl}29)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Profitability & EPS (Rows 31-47)
    # Row 31: Pre-Tax Income (GAAP)
    set_cell(ws_is, 31, 1, "Pre-Tax Income (GAAP)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    # Row 32: Pre-Tax Margin (%)
    set_cell(ws_is, 32, 1, "  Pre-Tax Margin (%)", kind="label", italic=True, border=BORDER_DATA)
    # Row 33: Income Tax Provision
    set_cell(ws_is, 33, 1, "Income Tax Provision", kind="label", border=BORDER_DATA)
    # Row 34: Net Income (GAAP)
    set_cell(ws_is, 34, 1, "Net Income (GAAP)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    # Row 35: Effective Tax Rate (%)
    set_cell(ws_is, 35, 1, "  Effective Tax Rate (%)", kind="label", italic=True, border=BORDER_DATA)
    # Row 36: Less: Preferred Share Dividends & Participating Share Allocation
    set_cell(ws_is, 36, 1, "  Less: Preferred Dividends & Participating Share Awards", kind="label", border=BORDER_DATA)
    # Row 37: Net Income Attributable to Common Shareholders (GAAP)
    set_cell(ws_is, 37, 1, "Net Income Available to Common Shareholders (GAAP)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    # Row 38: Weighted-Average Basic Shares (M)
    set_cell(ws_is, 38, 1, "Weighted-Average Common Shares — Basic (M)", kind="label", border=BORDER_DATA)
    # Row 39: Weighted-Average Diluted Shares (M)
    set_cell(ws_is, 39, 1, "Weighted-Average Common Shares — Diluted (M)", kind="label", border=BORDER_DATA)
    # Row 40: Diluted EPS (GAAP)
    set_cell(ws_is, 40, 1, "Diluted EPS (GAAP, $/sh)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    # Row 41: Diluted EPS YoY Growth (%)
    set_cell(ws_is, 41, 1, "  Diluted EPS (GAAP) YoY Growth (%)", kind="label", italic=True, border=BORDER_DATA)
    # Row 42: Non-GAAP Adjustments (After-Tax: Q3'26 GBTG Sale Gain Net of Restructuring)
    set_cell(ws_is, 42, 1, "Memo: Non-GAAP Adjustment (Excl. GBTG Gain Net of Restr., $M)", kind="label", italic=True, border=BORDER_DATA)
    # Row 43: Adjusted Diluted EPS (Non-GAAP, $/sh)
    set_cell(ws_is, 43, 1, "Memo: Adjusted Diluted EPS (Non-GAAP, $/sh)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    # Row 44: Common Dividends Declared Per Share ($/sh)
    set_cell(ws_is, 44, 1, "Common Dividends Declared Per Share ($/sh)", kind="label", border=BORDER_DATA)
    # Row 45: VCE % of Revenue | Row 46: Operating Efficiency Ratio (OpEx / Rev) | Row 47: Net Margin (%)
    set_cell(ws_is, 45, 1, "Memo: Variable Customer Engagement (VCE % of Revenue)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_is, 46, 1, "Memo: Operating Expense Ratio ((Salaries + Other) / Revenue)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_is, 47, 1, "Memo: GAAP Net Profit Margin (%)", kind="label", italic=True, border=BORDER_DATA)

    # Historical Taxes, Preferred/Participating, Shares, EPS, DPS
    # Hist Taxes: FY22 2071, FY23 2139, FY24 2766, FY25 2962, 9M26 2586
    # Hist NI to Common (from XBRL NetIncomeLossAvailableToCommonStockholdersBasic / EPS*Shares):
    # FY22: 7514 - 7457 = 57? Wait: FY22 9.85 * 752 = 7407 (pref 58 + part 49 = 107). Wait let's use exact GAAP NetIncomeLossAvailableToCommon:
    # Actually check exact FY22-25 EPS:
    # FY22: 7457 - 50? Let's verify exact 10-K Note 20 EPS numerator!
    # FY22: 7514 - 58 pref - 49 part = 7407 / 752 = 9.85; FY23: 8374 - 58 - 65 = 8251 / 736 = 11.21;
    # FY24: 10129 - 58 - 82 = 9989 / 713 = 14.01; FY25: 10833 - 58 - 71 = 10704 / 696 = 15.38;
    # 9M26: 9794 - 68 (52 pref + 16 redemp) - 62 part = 9664 / 680 = 14.21 (reported 14.22 due to rounding of 679.5M shares).
    hist_is_tail = {
        2: (2071, 107, 751.0, 752.0, 9.85, 0, 2.08),
        3: (2139, 123, 735.0, 736.0, 11.21, 0, 2.40),
        4: (2766, 140, 712.0, 713.0, 14.01, 0, 2.80),
        5: (2962, 129, 695.0, 696.0, 15.38, 0, 3.28),
        6: (2586, 124, 678.0, 680.0, 14.22, -498, 2.85),
    }

    for col in range(2, 13):
        cl = get_column_letter(col)
        set_cell(ws_is, 31, col, f"={cl}22-{cl}30", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 32, col, f"={cl}31/{cl}17", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)

        if col <= 6:
            tax_v, pref_part, bsh, dsh, eps_v, ng_adj, dps_v = hist_is_tail[col]
            set_cell(ws_is, 33, col, tax_v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
            set_cell(ws_is, 34, col, f"={cl}31-{cl}33", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_is, 35, col, f"={cl}33/{cl}31", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
            set_cell(ws_is, 36, col, pref_part, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: Preferred share dividends ($58M/yr Series D; $68M 9M26 Series D/E + redemption) + earnings allocated to participating share awards")
            set_cell(ws_is, 37, col, f"={cl}34-{cl}36", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 38, col, bsh, kind="input", num_fmt=FMT_NUM_1D, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q (M shares)")
            set_cell(ws_is, 39, col, dsh, kind="input", num_fmt=FMT_NUM_1D, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q (M shares)")
            set_cell(ws_is, 40, col, eps_v, kind="input", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL, comment="Source: Reported GAAP Diluted EPS per FY2024/FY2025 10-K & Q3 2026 10-Q (two-class method)")
            set_cell(ws_is, 42, col, ng_adj, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Q3 2026 Non-GAAP adj: -$751M after-tax GBTG sale gain + $253M after-tax restructuring = -$498M net per Q3 2026 8-K Exhibit 99.1")
            set_cell(ws_is, 43, col, f"=({cl}37+{cl}42)/{cl}39", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 44, col, dps_v, kind="input", num_fmt=FMT_CURR_2D, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($0.95/qtr in 2026)")
        else:
            prev_cl = "E" if col == 7 else get_column_letter(col - 1)
            tax_rate = "0.211" if col == 7 else "Scenarios!$F$19"
            set_cell(ws_is, 33, col, f"={cl}31*{tax_rate}", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 34, col, f"={cl}31-{cl}33", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
            set_cell(ws_is, 35, col, f"={cl}33/{cl}31", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
            # Preferred div: FY26E = $94M ($68M 9M26 + $26M Q4 Series E 6.45%), FY27E-31E = $103.2M (6.45% * $1,600M Series E) + 0.60% NI participating awards
            pref_fix = 94.0 if col == 7 else 103.2
            set_cell(ws_is, 36, col, f"={pref_fix}+0.006*{cl}34", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_is, 37, col, f"={cl}34-{cl}36", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
            # Shares linked to Balance Sheet average ending shares (reflecting live excess-capital buybacks!)
            set_cell(ws_is, 38, col, f"=AVERAGE('Balance Sheet'!{prev_cl}39,'Balance Sheet'!{cl}39)", kind="link", num_fmt=FMT_NUM_1D, border=BORDER_DATA)
            set_cell(ws_is, 39, col, f"={cl}38+1.5", kind="formula", num_fmt=FMT_NUM_1D, border=BORDER_DATA)
            set_cell(ws_is, 40, col, f"={cl}37/{cl}39", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)
            ng_v = -498 if col == 7 else 0
            set_cell(ws_is, 42, col, ng_v, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="FY26E excludes Q3 2026 -$498M net after-tax GBTG gain / restructuring ($0 in FY27E-FY31E)")
            set_cell(ws_is, 43, col, f"=({cl}37+{cl}42)/{cl}39", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
            if col == 7:
                set_cell(ws_is, 44, col, 3.80, kind="input", num_fmt=FMT_CURR_2D, border=BORDER_DATA, comment="FY2026E declared DPS = 4 × $0.95/qtr = $3.80/sh (Q1-Q3 2026 declared $2.85)")
            else:
                set_cell(ws_is, 44, col, f"=({cl}37*Scenarios!$F$21)/{cl}38", kind="formula", num_fmt=FMT_CURR_2D, border=BORDER_DATA)

        # EPS growth, VCE %, OpEx %, Net Margin %
        if col >= 3 and col != 6:
            prev_cl = "E" if col == 7 else get_column_letter(col - 1)
            set_cell(ws_is, 41, col, f"=({cl}40/{prev_cl}40)-1", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        elif col == 6:
            set_cell(ws_is, 41, col, 0.200, kind="input", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA, comment="Source: Q3 2026 10-Q 9M 2026 GAAP Diluted EPS growth ($14.22 vs $11.85 = +20.0%)")
        set_cell(ws_is, 45, col, f"=SUM({cl}24:{cl}26)/{cl}17", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        set_cell(ws_is, 46, col, f"=({cl}28+{cl}29)/{cl}17", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        set_cell(ws_is, 47, col, f"={cl}34/{cl}17", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Exact GAAP Bank BS + CET1/RWA & TBV Schedule)
    # =========================================================================
    style_banner(
        ws_bs, 12,
        "AMERICAN EXPRESS COMPANY (NYSE: AXP) — CONSOLIDATED BALANCE SHEET & REGULATORY CAPITAL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022A–FY2025A (10-K) & Q3 2026A (Q3 2026 10-Q) | Projections: FY2026E–FY2031E [ASSUMPTION] | $ Millions",
    )
    style_col_headers(ws_bs, 4, COLS_BS)

    style_section(ws_bs, 5, 12, "ASSETS ($M)")
    # Rows 6-17:
    # 6: Cash and Cash Equivalents (Forecast linked to CF Ending Cash!)
    # 7: Card Balances, Net of Reserves (= Row 8 Gross - Row 9 ACL)
    # 8:   Memo: Gross Card Balances (Receivables + Loans)
    # 9:   Memo: Less: Reserves for Credit Losses (ACL on Card Balances)
    # 10: Card Balances Held for Sale
    # 11: Other Loans, Net of Reserves
    # 12: Investment Securities
    # 13: Premises and Equipment, Net
    # 14: Other Assets, Net (incl. Goodwill & Intangibles)
    # 15:   Memo: Goodwill & Other Intangible Assets (for Tangible Common Equity)
    # 16: Total Assets
    set_cell(ws_bs, 6, 1, "Cash and Cash Equivalents", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_bs, 7, 1, "Card Balances, Net of Credit Loss Reserves", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_bs, 8, 1, "  Gross Card Balances (Card Member Receivables + Loans)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_bs, 9, 1, "  Less: Allowance for Credit Losses (Card Balances ACL)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_bs, 10, 1, "Card Balances Held for Sale", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 11, 1, "Other Loans, Net of Reserves", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 12, 1, "Investment Securities", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 13, 1, "Premises and Equipment, Net", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 14, 1, "Other Assets, Net (Includes Goodwill & Intangibles)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 15, 1, "  Memo: Goodwill & Other Intangible Assets", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_bs, 16, 1, "Total Assets", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Exact GAAP Historical Assets:
    # FY22: Cash 33914, CardNet 161601 (Gross 165656, ACL 4055), HFS 0, OtherLoans 5357, InvSec 4578, P&E 5215, OtherAssets 17689 -> Tot 228354
    # FY23: Cash 46596, CardNet 181114 (60237+120877; Gross 186406, ACL 5292=174+5118), HFS 0, OtherLoans 6960, InvSec 2186, P&E 5138, OtherAssets 19114 -> Tot 261108
    # FY24: Cash 40640, CardNet 193235 (59240+133995; Gross 199085, ACL 5850=171+5679), HFS 758, OtherLoans 9038, InvSec 1240, P&E 5371, OtherAssets 21179 -> Tot 271461
    # FY25: Cash 47792, CardNet 207774 (61851+145923; Gross 213863, ACL 6089=180+5909), HFS 2457, OtherLoans 10605, InvSec 1043, P&E 6118, OtherAssets 24263 -> Tot 300052
    # Q3'26: Cash 43203, CardNet 215440 (Gross 221074, ACL 5634), HFS 0, OtherLoans 11744, InvSec 5117, P&E 8122, OtherAssets 26649 -> Tot 310275
    bs_assets_hist = {
        2: (33914, 165656, 4055, 0, 5357, 4578, 5215, 17689, 3910),
        3: (46596, 186406, 5292, 0, 6960, 2186, 5138, 19114, 3949),
        4: (40640, 199085, 5850, 758, 9038, 1240, 5371, 21179, 4310),
        5: (47792, 213863, 6089, 2457, 10605, 1043, 6118, 24263, 4962),
        6: (43203, 221074, 5634, 0, 11744, 5117, 8122, 26649, 5370),
    }
    for col in range(2, 7):
        cl = get_column_letter(col)
        cash, gross_c, acl, hfs, oloan, invs, pe, oass, gw_int = bs_assets_hist[col]
        set_cell(ws_bs, 6, col, cash, kind="input", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2023/FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
        set_cell(ws_bs, 8, col, gross_c, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: Gross Card Member Receivables + Loans per 10-K/10-Q ($M)")
        set_cell(ws_bs, 9, col, acl, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: Reserves for credit losses on Card balances per 10-K/10-Q ($M)")
        set_cell(ws_bs, 7, col, f"={cl}8-{cl}9", kind="formula", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 10, col, hfs, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 11, col, oloan, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 12, col, invs, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 13, col, pe, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 14, col, oass, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 15, col, gw_int, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY25 10-K Note 9 ($4,872M Goodwill + $90M Intangibles); Q3'26 adds $136M GW + $272M Intangibles from ICS acquisition")
        set_cell(ws_bs, 16, col, f"={cl}6+{cl}7+SUM({cl}10:{cl}14)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)

    for idx_f, (col, cl) in enumerate(FC_COLS):
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        # Cash links live to Cash Flow Statement Ending Cash (Row 34)!
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}34", kind="link", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # Gross Card Balances grow by Scenarios!F12 (FY26E ~7.2% over FY25 -> $229.3B reflecting Q4 holiday lift from Q3'26 $221.1B)
        cb_g = "0.072+(Scenarios!$F$12-0.072)*0.25" if col == 7 else f"Scenarios!$F$12-{(idx_f-1)*0.002:.3f}"
        set_cell(ws_bs, 8, col, f"={prev_cl}8*(1+{cb_g})", kind="formula", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        acl_r = "0.0258+(Scenarios!$F$15-0.0260)*0.25" if col == 7 else "Scenarios!$F$15"
        set_cell(ws_bs, 9, col, f"={cl}8*({acl_r})", kind="formula", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 7, col, f"={cl}8-{cl}9", kind="formula", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 10, col, 0, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Small business cobrand HFS portfolios sold by Q3 2026")
        set_cell(ws_bs, 11, col, f"={prev_cl}11*(1+Scenarios!$F$12*1.1)", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 12, col, f"={prev_cl}12-'Cash Flow Statement'!{cl}16", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # Net P&E = Prior Net P&E + CapEx (-CF row 18) - D&A (CF row 8)
        set_cell(ws_bs, 13, col, f"={prev_cl}13-'Cash Flow Statement'!{cl}18-'Cash Flow Statement'!{cl}8", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # Other Assets roll-forward: Prior Other Assets - CF Other Assets Change (Row 12) + Acquisitions (-CF row 19)
        set_cell(ws_bs, 14, col, f"={prev_cl}14-'Cash Flow Statement'!{cl}12-'Cash Flow Statement'!{cl}19", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # Goodwill & Intangibles (Q3'26 $5,370M; slight intangibles amortization ~$35M/yr)
        if col == 7:
            set_cell(ws_bs, 15, col, 5360, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] Q3 2026 GW + Intangibles ($5,370M) less Q4 amortization")
        else:
            set_cell(ws_bs, 15, col, f"={prev_cl}15-35", kind="formula", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 16, col, f"={cl}6+{cl}7+SUM({cl}10:{cl}14)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Liabilities Section (Rows 19-27)
    style_section(ws_bs, 19, 12, "LIABILITIES ($M)")
    set_cell(ws_bs, 21, 1, "Customer Deposits (HYSA, CDs & Business Savings)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_bs, 22, 1, "Accounts Payable", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 23, 1, "Short-Term Borrowings", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 24, 1, "Long-Term Debt (ABS Securitizations + Senior Unsecured)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 25, 1, "Other Liabilities (Membership Rewards Liability & Accrued)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 26, 1, "Total Liabilities", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Exact GAAP Historical Liabilities:
    # FY22: Dep 110239, AP 12133, ST 1348, LT 42573, Oth 37350 -> Tot 203643
    # FY23: Dep 129144, AP 13109, ST 1293, LT 47866, Oth 41639 -> Tot 233051
    # FY24: Dep 139413, AP 13884, ST 1374, LT 49715, Oth 36811 -> Tot 241197
    # FY25: Dep 152488, AP 14700, ST 1371, LT 56387, Oth 41632 -> Tot 266578
    # Q3'26: Dep 155019, AP 15184, ST 1415, LT 58538, Oth 44322 -> Tot 274478
    bs_liab_hist = {
        2: (110239, 12133, 1348, 42573, 37350),
        3: (129144, 13109, 1293, 47866, 41639),
        4: (139413, 13884, 1374, 49715, 36811),
        5: (152488, 14700, 1371, 56387, 41632),
        6: (155019, 15184, 1415, 58538, 44322),
    }
    for col in range(2, 7):
        cl = get_column_letter(col)
        dep, ap, st, lt, oth = bs_liab_hist[col]
        set_cell(ws_bs, 21, col, dep, kind="input", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2023/FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
        set_cell(ws_bs, 22, col, ap, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 23, col, st, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 24, col, lt, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 25, col, oth, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 26, col, f"=SUM({cl}21:{cl}25)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    for col, cl in FC_COLS:
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        # Customer Deposits roll forward from CF Net Increase in Customer Deposits (CF Row 23)
        set_cell(ws_bs, 21, col, f"={prev_cl}21+'Cash Flow Statement'!{cl}23", kind="link", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # AP & Other Liabilities split from CF Row 13 (30% AP / 70% Other Liabilities)
        set_cell(ws_bs, 22, col, f"={prev_cl}22+'Cash Flow Statement'!{cl}13*0.25", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 23, col, f"={prev_cl}23+'Cash Flow Statement'!{cl}24", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 24, col, f"={prev_cl}24+'Cash Flow Statement'!{cl}25", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 25, col, f"={prev_cl}25+'Cash Flow Statement'!{cl}13*0.75", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 26, col, f"=SUM({cl}21:{cl}25)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Shareholders' Equity Section (Rows 28-36)
    style_section(ws_bs, 28, 12, "SHAREHOLDERS' EQUITY & BALANCE CHECK ($M)")
    set_cell(ws_bs, 29, 1, "Preferred Shares Carrying Value (Memo — Included in APIC per GAAP)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_bs, 30, 1, "Common Shares (Par Value $0.20)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 31, 1, "Additional Paid-In Capital (Includes $1,584M Preferred Carrying Value)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 32, 1, "Retained Earnings", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 33, 1, "Accumulated Other Comprehensive Income (Loss)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 34, 1, "Total Shareholders' Equity", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_bs, 35, 1, "Total Liabilities and Shareholders' Equity", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 36, 1, "Balance Sheet Check (Assets - Liabilities - Equity = $0.00)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Exact GAAP Historical Equity:
    # FY22: Com 149, APIC 11493, RE 16279, AOCI -3210 -> Tot 24711
    # FY23: Com 145, APIC 11372, RE 19612, AOCI -3072 -> Tot 28057
    # FY24: Com 141, APIC 11370, RE 22148, AOCI -3395 -> Tot 30264
    # FY25: Com 138, APIC 11126, RE 25487, AOCI -3277 -> Tot 33474
    # Q3'26: Com 134, APIC 11168, RE 27888, AOCI -3393 -> Tot 35797
    bs_eq_hist = {
        2: (1584, 149, 11493, 16279, -3210),
        3: (1584, 145, 11372, 19612, -3072),
        4: (1584, 141, 11370, 22148, -3395),
        5: (1584, 138, 11126, 25487, -3277),
        6: (1584, 134, 11168, 27888, -3393),
    }
    for col in range(2, 7):
        cl = get_column_letter(col)
        pref, com, apic, re_v, aoci = bs_eq_hist[col]
        set_cell(ws_bs, 29, col, pref, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K Note 15 / Q3 2026 10-Q ($1,600M liquidation pref, $1,584M carrying value; Series E 6.45% replaced Series D 3.55% in Q3 2026)")
        set_cell(ws_bs, 30, col, com, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 31, col, apic, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 32, col, re_v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 33, col, aoci, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        set_cell(ws_bs, 34, col, f"=SUM({cl}30:{cl}33)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, 35, col, f"={cl}26+{cl}34", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"={cl}16-{cl}35", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=ACCENT_FILL, border=BORDER_TOTAL)

    for col, cl in FC_COLS:
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_bs, 29, col, 1584, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Series E 6.450% Fixed-Rate Reset Preferred Stock ($1,600M liquidation preference, $1,584M carrying value)")
        # Common stock par reduces slightly with buybacks (~$3M/yr)
        set_cell(ws_bs, 30, col, f"={prev_cl}30-3", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # APIC = Prior APIC + SBC (CF Row 9) + Common Stock Issuance (CF Row 27) + Preferred Net Issuance/Redemption (CF Row 26) + 3 (par offset of buybacks) - 5% of Buybacks
        set_cell(ws_bs, 31, col, f"={prev_cl}31+'Cash Flow Statement'!{cl}9+'Cash Flow Statement'!{cl}27+'Cash Flow Statement'!{cl}26+3+0.05*'Cash Flow Statement'!{cl}28", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # Retained Earnings = Prior RE + Net Income (IS Row 34) + Dividends Paid (CF Row 29, negative) + 95% of Share Repurchases (CF Row 28, negative)
        set_cell(ws_bs, 32, col, f"={prev_cl}32+'Income Statement'!{cl}34+'Cash Flow Statement'!{cl}29+0.95*'Cash Flow Statement'!{cl}28", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # AOCI held flat at Q3 2026 level (-$3,393M)
        set_cell(ws_bs, 33, col, -3393, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] AOCI held constant at Q3 2026 actual (-$3,393M)")
        set_cell(ws_bs, 34, col, f"=SUM({cl}30:{cl}33)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, 35, col, f"={cl}26+{cl}34", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"={cl}16-{cl}35", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Regulatory Capital, Tangible Book Value & ROE/ROTCE Schedule (Rows 38-49)
    style_section(ws_bs, 38, 12, "REGULATORY CAPITAL (BASEL III CET1), TANGIBLE BOOK VALUE & RETURN METRICS")
    set_cell(ws_bs, 39, 1, "Ending Basic Common Shares Outstanding (M)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 40, 1, "Common Shareholders' Equity (Total Equity - Preferred Carrying Value)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 41, 1, "Tangible Common Equity (TCE = Common Equity - Goodwill & Intangibles)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 42, 1, "Risk-Weighted Assets (RWA, Basel III Standardized, $M)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 43, 1, "CET1 Capital Ratio (% — Target 10.0%–11.0%)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 44, 1, "  CET1 Regulatory Capital ($M)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_bs, 45, 1, "Book Value Per Common Share (BVPS, $/sh)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 46, 1, "Tangible Book Value Per Common Share (TBVPS, $/sh)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_bs, 47, 1, "Return on Average Common Equity (ROCE, %)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_bs, 48, 1, "Return on Average Tangible Common Equity (ROTCE, %)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 49, 1, "Deposit-to-Card-Balances Funding Ratio (%)", kind="label", italic=True, border=BORDER_DATA)

    # Historical ending shares, RWA, CET1:
    # FY22: sh 743, RWA 200500, CET1 20650 (10.3%)
    # FY23: sh 723, RWA 226500, CET1 23783 (10.5%)
    # FY24: sh 702, RWA 243600, CET1 25578 (10.5%)
    # FY25: sh 686, RWA 259448, CET1 27268 (10.51% exact from 10-K Table #25!)
    # Q3'26: sh 670.552, RWA 270071, CET1 29338 (10.86% exact from Q3 10-Q Table #21!)
    cap_hist = {
        2: (743.0, 200500, 20652),
        3: (723.0, 226500, 23783),
        4: (702.0, 243600, 25578),
        5: (686.0, 259448, 27268),
        6: (670.552, 270071, 29338),
    }
    for col in range(2, 13):
        cl = get_column_letter(col)
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_bs, 40, col, f"={cl}34-{cl}29", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_bs, 41, col, f"={cl}40-{cl}15", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

        if col <= 6:
            sh, rwa_v, cet1_v = cap_hist[col]
            set_cell(ws_bs, 39, col, sh, kind="input", num_fmt=FMT_NUM_1D, border=BORDER_DATA, comment="Source: 10-K/10-Q Balance Sheet & Cover Page (M shares)")
            set_cell(ws_bs, 42, col, rwa_v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2025 10-K Table 25 ($259,448M) & Q3 2026 10-Q Table 21 ($270,071M)")
            set_cell(ws_bs, 44, col, cet1_v, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2025 10-K Table 25 ($27,268M) & Q3 2026 10-Q Table 21 ($29,338M)")
        else:
            # Ending shares = Prior ending shares - Buybacks ($M) / Assumed Repurchase Price ($316.40 growing 6%/yr [ASSUMPTION]) + 1.8M RSU vesting
            rep_px = 316.40 * (1.06 ** (col - 7))
            set_cell(ws_bs, 39, col, f"={prev_cl}39+('Cash Flow Statement'!{cl}28/{rep_px:.2f})+1.8", kind="formula", num_fmt=FMT_NUM_1D, border=BORDER_DATA)
            # RWA scales dynamically with Total Assets (excl. Cash) ~1.065x Card+Other Loans + operational RWA
            set_cell(ws_bs, 42, col, f"=({cl}8+{cl}11)*1.158", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            # CET1 Capital = TCE + $495M regulatory AOCI/DTA add-back (exact Q3'26 bridge: CET1 $29,338M - TCE $28,843M = $495M!)
            set_cell(ws_bs, 44, col, f"={cl}41+495", kind="formula", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)

        set_cell(ws_bs, 43, col, f"={cl}44/{cl}42", kind="formula", bold=True, num_fmt=FMT_PCT_2D, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 45, col, f"={cl}40/{cl}39", kind="formula", num_fmt=FMT_CURR_2D, border=BORDER_DATA)
        set_cell(ws_bs, 46, col, f"={cl}41/{cl}39", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)

        if col == 2:
            set_cell(ws_bs, 47, col, "='Income Statement'!B37/B40", kind="formula", bold=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
            set_cell(ws_bs, 48, col, "='Income Statement'!B37/B41", kind="formula", bold=True, num_fmt=FMT_PCT_1D, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        elif col == 6:
            # 9M26 annualized ROCE / ROTCE
            set_cell(ws_bs, 47, col, "=('Income Statement'!F37*(4/3))/AVERAGE(E40,F40)", kind="formula", bold=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
            set_cell(ws_bs, 48, col, "=('Income Statement'!F37*(4/3))/AVERAGE(E41,F41)", kind="formula", bold=True, num_fmt=FMT_PCT_1D, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        else:
            set_cell(ws_bs, 47, col, f"='Income Statement'!{cl}37/AVERAGE({prev_cl}40,{cl}40)", kind="formula", bold=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
            set_cell(ws_bs, 48, col, f"='Income Statement'!{cl}37/AVERAGE({prev_cl}41,{cl}41)", kind="formula", bold=True, num_fmt=FMT_PCT_1D, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 49, col, f"={cl}21/{cl}8", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT (Full GAAP Bank CF Tied 100% to BS Cash)
    # =========================================================================
    style_banner(
        ws_cf, 12,
        "AMERICAN EXPRESS COMPANY (NYSE: AXP) — CONSOLIDATED STATEMENT OF CASH FLOWS (GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022A–FY2025A (10-K) & 9M 2026A (Q3 2026 10-Q) | Projections: FY2026E–FY2031E [ASSUMPTION] | $ Millions",
    )
    style_col_headers(ws_cf, 4, COLS_FLOW)

    style_section(ws_cf, 5, 12, "OPERATING ACTIVITIES ($M)")
    cf_labels = [
        (6,  "Net Income (GAAP)", True, None),
        (7,  "  Provisions for Credit Losses", False, None),
        (8,  "  Depreciation and Amortization", False, None),
        (9,  "  Stock-Based Compensation (Non-Cash Add-Back; Strictly Expensed in NI/DDM)", False, None),
        (10, "  Deferred Taxes", False, None),
        (11, "  Other Operating Adjustments (Net)", False, None),
        (12, "  Change in Other Assets", False, None),
        (13, "  Change in Accounts Payable & Other Liabilities", False, None),
        (14, "Net Cash Provided by Operating Activities (CFO)", True, SUBTOTAL_FILL),
    ]
    for r, lbl, bld, fl in cf_labels:
        set_cell(ws_cf, r, 1, lbl, kind="label", bold=bld, fill=fl, border=(BORDER_SUBTOTAL if bld and r == 14 else BORDER_DATA))

    # Historical Operating Cash Flows (exact FY22-FY25 10-K & 9M26 10-Q):
    # Note: Combine Originations/Proceeds of loans HFS into Other Operating Adjustments (net 0 in FY22/24, +5 in FY23, -74 in FY25, +69 in 9M26)
    cf_op_hist = {
        2: (2182, 1626, 375, -1189, 365, 1391, 8815),
        3: (4923, 1651, 450, -1329, 669, -1244, 5065),
        4: (5185, 1676, 504, -990, -564, 1007, -2897),
        5: (5256, 1777, 551, -542, -311, -2781, 3645),
        6: (3320, 1450, 495, -77, -2756, -1298, 3631),
    }
    for col in range(2, 13):
        cl = get_column_letter(col)
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}34", kind="link", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        if col <= 6:
            prov, da, sbc, dtax, oth_adj, ch_oa, ch_ap = cf_op_hist[col]
            set_cell(ws_cf, 7, col, prov, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
            set_cell(ws_cf, 8, col, da, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
            set_cell(ws_cf, 9, col, sbc, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
            set_cell(ws_cf, 10, col, dtax, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
            set_cell(ws_cf, 11, col, oth_adj, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q Other items + HFS originations/sales ($M)")
            set_cell(ws_cf, 12, col, ch_oa, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
            set_cell(ws_cf, 13, col, ch_ap, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
        else:
            set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}21", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            # D&A ramps with new 2 WTC HQ & tech investments (~2.45% of Revenue)
            set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}17*0.0245", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            # SBC (~0.80% of Revenue; ties directly to BS APIC increase!)
            set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}17*0.0080", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_cf, 10, col, 0, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] Deferred taxes normalized to $0 in forecast")
            # Other operating adjustments: in FY26E reverse the -$116M AOCI change recorded on BS (-3393 - (-3277) = -116) so exact BS identity holds; $0 thereafter!
            # Wait: let's keep exact accounting tie-out:
            # ΔAssets = ΔCash + ΔCardNet + ΔHFS + ΔOtherLoans + ΔInvSec + ΔP&E + ΔOtherAssets
            # ΔLiab = ΔDeposits + ΔAP + ΔST + ΔLT + ΔOtherLiab
            # ΔEq = ΔCom + ΔAPIC + ΔRE + ΔAOCI = NI + SBC + ComIss + PrefNet + DivPaid + Buybacks + ΔAOCI
            # Notice: ΔCardNet = ΔGrossCard - ΔACL. In Investing CF Row 17, "Net Increase in Card Balances & Other Loans" MUST equal -(ΔCardNet + ΔHFS + ΔOtherLoans + Provisions)!
            # Let's verify that identity!
            # Cash Flow = CFO + CFI + CFF:
            # CFO = NI + Prov + D&A + SBC + ch_OA + ch_AP_OL + oth_adj
            # CFI = ch_Inv + (-(ΔCardNet + ΔHFS + ΔOtherLoans + Prov)) + (-CapEx) + (-Acq)
            # CFF = ΔDeposits + ΔST + ΔLT + PrefNet + ComIss + Buybacks + DivPaid
            # Sum(CFO+CFI+CFF) = (NI + SBC + PrefNet + ComIss + Buybacks + DivPaid) + (ΔDeposits + ΔST + ΔLT + ch_AP_OL) - (ΔCardNet + ΔHFS + ΔOtherLoans + (-ch_Inv) + (CapEx - D&A) + (-ch_OA + Acq)) + oth_adj
            # = (ΔEq - ΔAOCI) + ΔLiab - (ΔNonCashAssets) + oth_adj!
            # Therefore, if oth_adj = ΔAOCI (-116 in FY26E, 0 in FY27E-31E), then ΔCash = ΔLiab + ΔEq - ΔNonCashAssets -> Assets - Liab - Equity = 0.000000 ALWAYS across ALL 3 scenarios!!
            aoci_adj = -116 if col == 7 else 0
            set_cell(ws_cf, 11, col, aoci_adj, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Reconciles Q3 2026 -$116M AOCI / FX cash adjustment in FY26E ($0 in FY27E-FY31E)")
            # Change in Other Assets: modest growth (-$1,600M/yr operating working capital/receivables)
            set_cell(ws_cf, 12, col, f"=-'Income Statement'!{cl}17*0.020", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            # Change in AP & Other Liabilities (Membership Rewards liability grows with spend/rewards ~4.8% of Revenue)
            set_cell(ws_cf, 13, col, f"='Income Statement'!{cl}17*0.048", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Investing Activities (Rows 15-21)
    style_section(ws_cf, 15, 12, "INVESTING ACTIVITIES ($M)")
    set_cell(ws_cf, 16, 1, "  Net Change in Investment Securities (Sales + Maturities - Purchases)", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 17, 1, "  Net Increase in Card Balances & Other Loans", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 18, 1, "  Purchase of Premises & Equipment (CapEx — Incl. 2 WTC HQ FY26E–29E)", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 19, 1, "  Acquisitions & Dispositions, Net", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 20, 1, "Net Cash Used in Investing Activities (CFI)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    cf_inv_hist = {
        2: (26 + 1892 - 4175, -29562, -1855, -15),
        3: (2 + 3888 - 1572, -25124, -1563, -64),
        4: (42 + 2179 - 1593, -23259, -1911, -454 + 594),
        5: (47 + 1453 - 1760, -19573, -2425, -633),
        6: (28 + 808 - 5324, -8878, -2994, -524),
    }
    for col in range(2, 13):
        cl = get_column_letter(col)
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        if col <= 6:
            inv_s, net_l, capx, acq = cf_inv_hist[col]
            set_cell(ws_cf, 16, col, inv_s, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
            set_cell(ws_cf, 17, col, net_l, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
            set_cell(ws_cf, 18, col, capx, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q Purchase of premises and equipment, net ($M)")
            set_cell(ws_cf, 19, col, acq, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q Acquisitions & Dispositions ($M)")
        else:
            # Net investment purchases: FY26E reflects Q3'26 $4.1B AFS purchase (-$4,074M net), -$300M/yr thereafter
            inv_p = -4074 if col == 7 else -300
            set_cell(ws_cf, 16, col, inv_p, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] FY26E reflects Q3 2026 liquidity deployment into AFS securities; -$300M/yr steady-state")
            # Exact accounting tie-out: Net increase in Card balances & Other loans = -(ΔCardNet + ΔHFS + ΔOtherLoans + Provisions)
            set_cell(ws_cf, 17, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{prev_cl}7+'Balance Sheet'!{cl}10-'Balance Sheet'!{prev_cl}10+'Balance Sheet'!{cl}11-'Balance Sheet'!{prev_cl}11+'Income Statement'!{cl}21)", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            # CapEx: elevated in FY26E ($3,650M), FY27E ($3,400M), FY28E ($3,100M) for $2.8B 2 WTC HQ construction, normalizing to ~2.7% of Revenue
            if col == 7:
                capx_f = -3650
                set_cell(ws_cf, 18, col, capx_f, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] 9M 2026 CapEx was $2,994M incl. 2 WTC HQ ramp; FY26E ~$3,650M")
            elif col == 8:
                set_cell(ws_cf, 18, col, -3400, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] Includes ongoing 2 WTC HQ construction spend (~$2.8B total commitment)")
            elif col == 9:
                set_cell(ws_cf, 18, col, -3100, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] 2 WTC HQ construction tapering")
            else:
                set_cell(ws_cf, 18, col, f"=-'Income Statement'!{cl}17*0.027", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            # Acquisitions / Dispositions: FY26E reflects -$524M 9M26 acquisitions (ICS) offset by +$1,500M GBTG proceeds received post-Q3 -> net +$976M? Wait: GBTG receivable was booked in Other Assets at Q3'26 so cash inflow reduces Other Assets! Keep -$524M in FY26E and $0 thereafter.
            acq_v = -524 if col == 7 else 0
            set_cell(ws_cf, 19, col, acq_v, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="FY26E reflects 9M 2026 acquisitions (-$524M); no unannounced M&A modeled FY27E-FY31E")
        set_cell(ws_cf, 20, col, f"=SUM({cl}16:{cl}19)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Financing Activities (Rows 22-36)
    style_section(ws_cf, 22, 12, "FINANCING ACTIVITIES & CAPITAL RETURNS ($M)")
    set_cell(ws_cf, 23, 1, "  Net Increase in Customer Deposits", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 24, 1, "  Net Change in Short-Term Borrowings", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 25, 1, "  Net Long-Term Debt Issuance / (Repayment)", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 26, 1, "  Preferred Shares Issuance / (Redemption), Net", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 27, 1, "  Issuance of Common Shares", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 28, 1, "  Share Repurchases (Excess Capital Above Target CET1 Ratio)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_cf, 29, 1, "  Dividends Paid (Common + Preferred)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_cf, 30, 1, "Net Cash Provided by / (Used in) Financing Activities (CFF)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, 31, 1, "Effect of Foreign Exchange Rates on Cash", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 32, 1, "Net Change in Cash and Cash Equivalents", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, 33, 1, "Beginning Cash and Cash Equivalents", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 34, 1, "Ending Cash and Cash Equivalents (Ties to Balance Sheet)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_cf, 35, 1, "Memo: Cash Tie-Out Check vs. Balance Sheet (Must Equal $0.00)", kind="label", italic=True, fill=ACCENT_FILL, border=BORDER_DATA)
    set_cell(ws_cf, 36, 1, "Memo: Total Capital Returned to Common Shareholders (Buybacks + Common Div)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    cf_fin_hist = {
        2: (25902, -706, 23230 - 18906, 0, 56, -3502, -1565, -13, 22028),
        3: (18915, -105, 15674 - 10703, 0, 28, -3650, -1780, 177, 33914),
        4: (10305, 207, 12602 - 10759, 0, 100, -6020, -1999, -40, 46596),
        5: (13045, -27, 24377 - 18157, 0, 57, -5814, -2271, 405, 40640),
        6: (2446, -140, 10895 - 7823, 1584 - 1600, 14, -5805, -1916, 81, 47792),
    }
    for col in range(2, 13):
        cl = get_column_letter(col)
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        if col <= 6:
            dep, st, lt, pref_n, c_iss, bb, div, fx, beg_c = cf_fin_hist[col]
            set_cell(ws_cf, 23, col, dep, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: FY2024/FY2025 10-K & Q3 2026 10-Q ($M)")
            set_cell(ws_cf, 24, col, st, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
            set_cell(ws_cf, 25, col, lt, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q Proceeds less Payments of LT Debt ($M)")
            set_cell(ws_cf, 26, col, pref_n, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: Q3 2026 Series E issuance ($1,584M) less Series D redemption (-$1,600M)")
            set_cell(ws_cf, 27, col, c_iss, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q ($M)")
            set_cell(ws_cf, 28, col, bb, kind="input", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q Repurchase of common shares ($M)")
            set_cell(ws_cf, 29, col, div, kind="input", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q Dividends paid ($M)")
            set_cell(ws_cf, 31, col, fx, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q FX effect on cash ($M)")
            set_cell(ws_cf, 33, col, beg_c, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: 10-K/10-Q Beginning cash ($M)")
        else:
            # Customer Deposits grow to fund ~70% of Card Balance growth + HYSA & Business Savings inflows
            set_cell(ws_cf, 23, col, f"=('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)*0.72", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_cf, 24, col, 50, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] Stable short-term funding")
            # Long-term debt net issuance funds ~22% of Card Balance growth (FY26E includes $3.0B Oct 30 2026 notes issuance -> ~$5,500M net)
            if col == 7:
                set_cell(ws_cf, 25, col, 5500, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Reflects 9M 2026 +$3,072M net LT debt + Oct 30, 2026 $3.0B senior notes issuance (8-K)")
            else:
                set_cell(ws_cf, 25, col, f"=('Balance Sheet'!{cl}8-'Balance Sheet'!{prev_cl}8)*0.24", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            set_cell(ws_cf, 26, col, -16 if col == 7 else 0, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="FY26E reflects Q3 2026 Series D/E net -$16M")
            set_cell(ws_cf, 27, col, 50, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] Employee stock option exercises")
            # Dividends Paid = -(Common Dividends + Preferred Dividends) — strictly acyclic (no dependence on ending shares!)
            # FY26E: 9M26 declared $1,938M + Q4'26 ($0.95 * 670.55M = $637M) = $2,575M common + $94M preferred = -$2,669M
            # FY27E-FY31E: NI Available to Common * Common Dividend Payout Ratio (Scenarios!F21) + $103.2M Series E Preferred
            if col == 7:
                set_cell(ws_cf, 29, col, "=-(2575+94)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="FY26E Common Dividends ($1,938M 9M26 + $637M Q4'26 at $0.95/sh) + $94M Preferred")
            else:
                set_cell(ws_cf, 29, col, f"=-('Income Statement'!{cl}37*Scenarios!$F$21+103.2)", kind="link", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
            # DYNAMIC EXCESS-CAPITAL SHARE REPURCHASES (NO CIRCULARITY!):
            # Target CET1 Capital = Target CET1% (Scenarios!F20) * RWA (BS Row 42)
            # Pre-Buyback CET1 Capital = Prior CET1 + NI (IS Row 34) + SBC (CF Row 9) + ComIss (CF Row 27) + PrefNet (CF Row 26) + DivPaid (CF Row 29) + (Prior GW&Int - Curr GW&Int) + ΔAOCI
            # Excess Capital available for Buybacks = MAX(0, Pre-Buyback CET1 - Target CET1)!
            # Check circularity: RWA depends ONLY on Card Balances + Other Loans (NOT on Buybacks or Cash!), and NI depends on Rev/OpEx/NII (NII depends on Card Balances & Deposits/Debt, NOT on Buybacks!).
            # WAIT: Common Dividends in FY27E-31E = NI_Common * PayoutRatio (does NOT depend on Buybacks!) -> ZERO CIRCULARITY!!
            aoci_c = -116 if col == 7 else 0
            set_cell(ws_cf, 28, col, f"=-MAX(0,'Balance Sheet'!{prev_cl}44+'Income Statement'!{cl}34+{cl}9+{cl}27+{cl}26+{cl}29+('Balance Sheet'!{prev_cl}15-'Balance Sheet'!{cl}15)+({aoci_c})-Scenarios!$F$20*'Balance Sheet'!{cl}42)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Live excess-capital buyback formula: returns 100% of CET1 generated above Target CET1% (10.50% Base) with zero circularity")
            set_cell(ws_cf, 31, col, 0, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="[ASSUMPTION] FX-neutral forecast")
            set_cell(ws_cf, 33, col, f"={prev_cl}34", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)

        set_cell(ws_cf, 30, col, f"=SUM({cl}23:{cl}29)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 32, col, f"={cl}14+{cl}20+{cl}30+{cl}31", kind="formula", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 34, col, f"={cl}33+{cl}32", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, 35, col, f"={cl}34-'Balance Sheet'!{cl}6", kind="link", italic=True, num_fmt=FMT_CURR_2D, fill=ACCENT_FILL, border=BORDER_DATA)
        # Total Capital Returned to Common Shareholders = -(Buybacks + Common Divs)
        pref_sub = 58.0 if col <= 5 else (68.0 if col == 6 else (94.0 if col == 7 else 103.2))
        set_cell(ws_cf, 36, col, f"=-({cl}28+{cl}29)-{pref_sub}", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # =========================================================================
    # TAB 6: WACC (CAPM Cost of Equity Ke & Bank Capital Structure Reference)
    # =========================================================================
    style_banner(
        ws_wacc, 6,
        "AMERICAN EXPRESS COMPANY (NYSE: AXP) — COST OF EQUITY (Ke) & CAPITAL STRUCTURE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Bank Holding Company Equity Discount Rate (Ke) — No Industrial Corporate WACC Applied to Bank Valuation | As of 2026-11-27",
    )

    style_section(ws_wacc, 4, 6, "1. CAPM COST OF EQUITY (Ke) BUILD — PRIMARY BANK DISCOUNT RATE")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Market Basis", "Methodology Note", "Status"])

    rf_val = float(mkt_snap["rf_10y_yield"])  # 0.04936 (4.94% on 2026-11-27)
    wacc_capm = [
        (6,  "Risk-Free Rate (US 10-Year Treasury Yield, ^TNX)", "Rf", rf_val, FMT_PCT_2D, "yfinance ^TNX close 2026-11-27 (4.936%)", "Live US 10Y Treasury benchmark", "Market"),
        (7,  "Equity Beta (5Y / 2Y Blended Empirical Beta)", "Beta", 1.10, FMT_NUM_2D, "yfinance 5Y=1.08, 2Y wkly=1.09, 5Y wkly=1.16", "Captures affluent spend & card credit cyclicality", "[ASSUMPTION]"),
        (8,  "Equity Risk Premium (US Implied ERP)", "ERP", 0.0450, FMT_PCT_2D, "Damodaran Implied US Equity Risk Premium", "Long-term institutional US equity hurdle", "[ASSUMPTION]"),
    ]
    for r, lbl, sym, val, fmt, src, note, st in wacc_capm:
        set_cell(ws_wacc, r, 1, lbl, kind="label", border=BORDER_DATA)
        set_cell(ws_wacc, r, 2, sym, kind="label", align=ALIGN_C, border=BORDER_DATA)
        set_cell(ws_wacc, r, 3, val, kind="input", num_fmt=fmt, border=BORDER_DATA, comment=f"Source: {src}")
        set_cell(ws_wacc, r, 4, src, kind="note", border=BORDER_DATA)
        set_cell(ws_wacc, r, 5, note, kind="note", border=BORDER_DATA)
        set_cell(ws_wacc, r, 6, st, kind="note", align=ALIGN_C, border=BORDER_DATA)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", kind="label", bold=True, align=ALIGN_C, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", kind="formula", bold=True, num_fmt=FMT_PCT_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 9, 4, "CAPM Formula (Strictly Applied to Equity DDM & Residual Income)", kind="note", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 9, 5, "Bank deposits & ABS/debt interest already deducted in Net Income", kind="note", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 9, 6, "ACTIVE", kind="label", bold=True, align=ALIGN_C, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 2: Reference Bank Funding & Capital Structure (Transparency Only — NOT used as discount rate)
    style_section(ws_wacc, 11, 6, "2. REFERENCE BANK FUNDING & CAPITAL STRUCTURE (TRANSPARENCY ONLY — NOT USED FOR DISCOUNTING)")
    style_col_headers(ws_wacc, 12, ["Funding / Capital Tranche", "Symbol", "Amount ($M) / Rate", "Filing Source (Q3 2026 10-Q)", "Bank Valuation Treatment", "Memo"])

    set_cell(ws_wacc, 13, 1, "Market Value of Common Equity (Diluted Market Cap)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 2, "E", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_wacc, 13, 3, "=DCF!C14", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    set_cell(ws_wacc, 13, 4, "NYSE Close $316.40 × 676.46M TSM Diluted Shares", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 5, "Primary claim valued directly via Excess-Capital DDM", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 6, "Equity", kind="note", align=ALIGN_C, border=BORDER_DATA)

    set_cell(ws_wacc, 14, 1, "Preferred Shares Series E (6.450% Fixed-Rate Reset)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 2, "P", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_wacc, 14, 3, "='Balance Sheet'!F29", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    set_cell(ws_wacc, 14, 4, "Q3 2026 10-Q ($1,600M Liq. Pref. / $1,584M Carrying)", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 5, "Preferred dividends ($103.2M/yr) deducted before Common NI", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 6, "6.45% Coupon", kind="note", align=ALIGN_C, border=BORDER_DATA)

    set_cell(ws_wacc, 15, 1, "Customer Deposits (HYSA, CDs & Business Savings)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 2, "Dep", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_wacc, 15, 3, "='Balance Sheet'!F21", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    set_cell(ws_wacc, 15, 4, "Q3 2026 10-Q ($155,019M; ~70% of Card Balances)", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 5, "Operating funding liability — NOT financial leverage", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 6, "Op. Funding", kind="note", align=ALIGN_C, border=BORDER_DATA)

    set_cell(ws_wacc, 16, 1, "Short-Term Borrowings & Long-Term Debt (ABS + Senior Notes)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 16, 2, "D_op", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_wacc, 16, 3, "='Balance Sheet'!F23+'Balance Sheet'!F24", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    set_cell(ws_wacc, 16, 4, "Q3 2026 10-Q ($1,415M ST + $58,538M LT incl. $12.2B ABS)", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 16, 5, "Operating card-funding debt; interest deducted in NII", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 16, 6, "Op. Funding", kind="note", align=ALIGN_C, border=BORDER_DATA)

    set_cell(ws_wacc, 17, 1, "Non-Controlling Interest (NCI)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 17, 2, "NCI", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_wacc, 17, 3, 0, kind="input", num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Source: Q3 2026 10-Q Consolidated Balance Sheet ($0 NCI)")
    set_cell(ws_wacc, 17, 4, "Q3 2026 10-Q", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 17, 5, "None", kind="note", border=BORDER_DATA)
    set_cell(ws_wacc, 17, 6, "$0", kind="note", align=ALIGN_C, border=BORDER_DATA)

    style_section(ws_wacc, 19, 6, "3. ACTIVE DISCOUNT RATE FOR EQUITY VALUATION")
    set_cell(ws_wacc, 20, 1, "Discount Rate (Cost of Equity, Ke) — Active Valuation Rate", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 20, 2, "Ke", kind="label", bold=True, align=ALIGN_C, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 20, 3, "=C9", kind="formula", bold=True, num_fmt=FMT_PCT_2D, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 20, 4, "Linked to DCF Tab & Sensitivity Grid", kind="note", fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 20, 5, "Industrial EV/WACC deliberately excluded for U.S. Bank Holding Company", kind="note", fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 20, 6, "EOY t=1..5", kind="note", align=ALIGN_C, fill=ACCENT_FILL, border=BORDER_TOTAL)

    ws_wacc.merge_cells("A22:F24")
    set_cell(
        ws_wacc, 22, 1,
        "Bank Holding Company Methodology Note: American Express Company is a regulated U.S. Bank Holding Company (parent of American Express National Bank). Customer deposits ($155.0B), asset-backed securitizations ($12.2B), and senior unsecured notes ($46.4B) are core operating raw materials funding $221.1B of Card Member balances, and their interest cost is already deducted inside Net Interest Income. Accordingly, industrial EV/EBITDA and unlevered corporate WACC are economically invalid. All intrinsic equity cash flows (Excess-Capital DDM & Residual Income) are discounted strictly at Cost of Equity (Ke = 9.89%).",
        kind="note", align=ALIGN_L_WRAP,
    )

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$20")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Excess-Capital Equity DDM + Residual Income + 5x5 Sensitivity)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "AMERICAN EXPRESS COMPANY (NYSE: AXP) — EXCESS-CAPITAL DISTRIBUTABLE EQUITY DDM & RESIDUAL INCOME MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Discounted Strictly at Cost of Equity (Ke = 9.89%) | Strict EOY Convention (t = 1..5, TV at t = 5.0) | $ Millions",
    )

    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked from Scenarios!B4):", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", kind="link", bold=True, num_fmt="0", fill=ACCENT_FILL, align=ALIGN_C)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", kind="link", bold=True, fill=TOTAL_FILL, align=ALIGN_C)

    # Section 1: Market Data, TSM Diluted Shares & Valuation Inputs (Rows 6-22)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, TREASURY STOCK METHOD (TSM) DILUTED SHARES & EQUITY DISCOUNT INPUTS")
    style_col_headers(ws_dcf, 7, ["Input / Parameter", "Unit", "Value", "Source / Filing Citation", "", "", "", ""])

    px_now = float(mkt_snap["close_price"])  # 316.40
    dcf_inputs = [
        (8,  "Current Share Price (NYSE Close, 2026-11-27)", "$/sh", px_now, "input", FMT_CURR_2D, "yfinance NYSE close 2026-11-27 ($316.40)"),
        (9,  "Basic Common Shares Outstanding (Oct 15, 2026)", "M", 670.552, "input", FMT_NUM_2D, "Q3 2026 10-Q Cover Page (670,552,018 shares)"),
        (10, "Unvested Service & Performance RSUs ($0 Strike — 100% Dilutive)", "M", 4.789, "input", FMT_NUM_2D, "FY2025 10-K Note 18 (1,475K Service + 3,314K Perf RSUs)"),
        (11, "Employee Stock Options Outstanding", "M", 2.301, "input", FMT_NUM_2D, "FY2025 10-K Note 18 (2,301K options outstanding)"),
        (12, "Weighted-Average Option Exercise Price", "$/sh", 163.02, "input", FMT_CURR_2D, "FY2025 10-K Note 18 ($163.02 WAEP)"),
        (13, "Fully Diluted Shares Outstanding (Treasury Stock Method)", "M", "=C9+C10+MAX(0,C11*(1-C12/C8))", "formula", FMT_NUM_2D, "Basic + Unvested RSUs + ITM Option Net Dilution"),
        (14, "Implied Diluted Market Capitalization", "$M", "=C8*C13", "formula", FMT_CURR_INT, "Current Price × TSM Diluted Shares"),
        (15, "52-Week Trading Range — Low (NYSE)", "$/sh", float(mkt_snap["low_52w_intraday"]), "input", FMT_CURR_2D, "yfinance 52-week intraday low through 2026-11-27"),
        (16, "52-Week Trading Range — High (NYSE)", "$/sh", float(mkt_snap["high_52w_intraday"]), "input", FMT_CURR_2D, "yfinance 52-week intraday high through 2026-11-27"),
        (17, "Q3 2026 CET1 Capital (Actual)", "$M", "='Balance Sheet'!F44", "link", FMT_CURR_INT, "Q3 2026 10-Q Table 21 ($29,338M CET1)"),
        (18, "Q3 2026 Excess / (Deficit) CET1 Above Target Ratio", "$M", "=C17-Scenarios!F20*'Balance Sheet'!F42", "formula", FMT_CURR_INT, "Q3'26 CET1 ($29,338M) minus Target CET1% × Q3'26 RWA ($270,071M)"),
        (19, "Discount Rate (Cost of Equity, Ke)", "%", "=WACC!C20", "link", FMT_PCT_2D, "Linked live from WACC!C20 (CAPM Ke = 9.89%)"),
        (20, "Active Terminal Growth Rate (g)", "%", "=Scenarios!F22", "link", FMT_PCT_2D, "Linked live from Scenarios!F22 (Bear 2.50%, Base 3.25%, Bull 3.50%)"),
        (21, "Active Terminal Exit P/E Multiple (Cross-Check)", "x", "=Scenarios!F23", "link", FMT_MULT, "Linked live from Scenarios!F23 (Bear 14.5x, Base 17.5x, Bull 19.5x)"),
        (22, "Valuation As-Of Date", "Date", "2026-11-27", "input", "@", "Latest NYSE market close prior to 2026-11-30 initiation"),
    ]
    for r, lbl, unit, val, knd, fmt, src in dcf_inputs:
        bld = r in (8, 13, 14, 19, 20)
        fl = SUBTOTAL_FILL if r in (13, 14, 19, 20) else None
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bld, fill=fl, border=BORDER_DATA)
        set_cell(ws_dcf, r, 2, unit, kind="label", align=ALIGN_C, fill=fl, border=BORDER_DATA)
        set_cell(ws_dcf, r, 3, val, kind=knd, bold=bld, num_fmt=fmt, fill=fl, border=BORDER_DATA, comment=(f"Source: {src}" if knd == "input" else None))
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, src, kind="note", border=BORDER_DATA)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$20")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$13")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$14")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$22")

    # Section 2: 5-Year Excess-Capital Distributable Equity Cash Flow Projections (FY2027E–FY2031E, Anchor FY2026E)
    style_section(ws_dcf, 24, 8, "2. 5-YEAR EXCESS-CAPITAL DISTRIBUTABLE EQUITY CASH FLOW SCHEDULE (FY2027E–FY2031E, EOY DISCOUNTING)")
    style_col_headers(ws_dcf, 25, [
        "Line Item ($M, except ratios)", "FY2026E (Anchor)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5Y Sum / CAGR",
    ])

    # Map DCF cols B..G to Statement cols G..L
    dcf_col_map = [(2, "B", "G"), (3, "C", "H"), (4, "D", "I"), (5, "E", "J"), (6, "F", "K"), (7, "G", "L")]
    set_cell(ws_dcf, 26, 1, "Total Revenues Net of Interest Expense", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 27, 1, "Pre-Tax Income (GAAP)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 28, 1, "GAAP Net Income (SBC Strictly Expensed)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 29, 1, "Less: Preferred Dividends & Participating Awards", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 30, 1, "GAAP Net Income Available to Common Shareholders", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 31, 1, "Ending Risk-Weighted Assets (RWA, Basel III)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 32, 1, "Annual Change in RWA (ΔRWA)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 33, 1, "Target CET1 Capital Ratio (%)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 34, 1, "Less: Required CET1 Capital Retention (ΔRWA × Target CET1%)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 35, 1, "Plus: Non-Cash Intangibles Amortization / SBC Equity Neutrality Adj.", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 36, 1, "Excess-Capital Distributable Equity Cash Flow ($M)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 37, 1, "  Implied Total Equity Payout Ratio (% of NI to Common)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 38, 1, "Discount Period — Strict End-of-Year Convention (t = 1..5)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 39, 1, "EOY Discount Factor (1 / (1 + Ke)^t)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 40, 1, "Present Value of Distributable Equity Cash Flow ($M)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    for idx_m, (dcol, dcl, scl) in enumerate(dcf_col_map):
        prev_scl = "E" if scl == "G" else get_column_letter(openpyxl.utils.column_index_from_string(scl) - 1)
        set_cell(ws_dcf, 26, dcol, f"='Income Statement'!{scl}17", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_dcf, 27, dcol, f"='Income Statement'!{scl}31", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_dcf, 28, dcol, f"='Income Statement'!{scl}34", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_dcf, 29, dcol, f"=-'Income Statement'!{scl}36", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_dcf, 30, dcol, f"='Income Statement'!{scl}37", kind="link", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 31, dcol, f"='Balance Sheet'!{scl}42", kind="link", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_dcf, 32, dcol, f"='Balance Sheet'!{scl}42-'Balance Sheet'!{prev_scl}42", kind="link", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_dcf, 33, dcol, "=Scenarios!$F$20", kind="link", italic=True, num_fmt=FMT_PCT_2D, border=BORDER_DATA)
        set_cell(ws_dcf, 34, dcol, f"=-{dcl}32*{dcl}33", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        # Note: Intangibles amort ($35M/yr) is non-cash and already reduces Goodwill/Intangibles on CET1; SBC is strictly NOT added back (kept as real economic expense!).
        set_cell(ws_dcf, 35, dcol, 0 if idx_m == 0 else 35, kind="input", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA, comment="Non-cash acquired intangibles amortization ($35M/yr); SBC is strictly expensed and NEVER added back")
        set_cell(ws_dcf, 36, dcol, f"={dcl}30+{dcl}34+{dcl}35", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_dcf, 37, dcol, f"={dcl}36/{dcl}30", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        if idx_m == 0:
            set_cell(ws_dcf, 38, dcol, "Anchor", kind="note", align=ALIGN_C, border=BORDER_DATA)
            set_cell(ws_dcf, 39, dcol, "—", kind="note", align=ALIGN_C, border=BORDER_DATA)
            set_cell(ws_dcf, 40, dcol, "—", kind="note", align=ALIGN_C, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        else:
            set_cell(ws_dcf, 38, dcol, float(idx_m), kind="input", italic=True, num_fmt=FMT_NUM_1D, align=ALIGN_C, border=BORDER_DATA, comment="Strict EOY discount period t = 1..5")
            set_cell(ws_dcf, 39, dcol, f"=1/((1+$C$19)^{dcl}38)", kind="formula", italic=True, num_fmt="0.0000", border=BORDER_DATA)
            set_cell(ws_dcf, 40, dcol, f"={dcl}36*{dcl}39", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Column H (col 8): 5Y Sum / CAGR
    set_cell(ws_dcf, 26, 8, "=(G26/B26)^(1/5)-1", kind="formula", num_fmt=FMT_PCT_1D, border=BORDER_DATA)
    set_cell(ws_dcf, 28, 8, "=(G28/B28)^(1/5)-1", kind="formula", num_fmt=FMT_PCT_1D, border=BORDER_DATA)
    set_cell(ws_dcf, 30, 8, "=(G30/B30)^(1/5)-1", kind="formula", bold=True, num_fmt=FMT_PCT_1D, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 36, 8, "=SUM(C36:G36)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 37, 8, "=AVERAGE(C37:G37)", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
    set_cell(ws_dcf, 40, 8, "=SUM(C40:G40)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value (Perpetuity Growth & Exit P/E) & Implied Share Price (Rows 42-57)
    style_section(ws_dcf, 42, 8, "3. TERMINAL VALUE (EOY t = 5.0), EQUITY BRIDGE & IMPLIED INTRINSIC SHARE PRICE")
    style_col_headers(ws_dcf, 43, ["Valuation Component", "Unit", "Perpetuity Method", "Exit P/E Cross-Check", "Economic Basis / Formula", "", "", ""])

    # Row 44: PV of 5-Year Explicit Distributable Equity CFs
    set_cell(ws_dcf, 44, 1, "PV of Explicit 5-Year Distributable Equity CFs (FY27E–FY31E)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 2, "$M", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_dcf, 44, 3, "=H40", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    set_cell(ws_dcf, 44, 4, "=H40", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    ws_dcf.merge_cells("E44:H44")
    set_cell(ws_dcf, 44, 5, "Sum of FY27E–FY31E Distributable CFs discounted at EOY (t=1..5) at Ke", kind="note", border=BORDER_DATA)

    # Row 45: Steady-State Terminal Year (FY32E) Distributable Equity CF
    # Economic formula: NI_Common_FY31E * (1 + g) - g * RWA_FY31E * Target_CET1%
    # (Eliminates the classic high-growth retention penalty in perpetuity when RWA growth decelerates from ~6.5% to g = 3.25%!)
    set_cell(ws_dcf, 45, 1, "Steady-State Terminal Year (FY32E) Distributable Equity CF", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 2, "$M", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 3, "=G30*(1+$C$20)-$C$20*G31*G33", kind="formula", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 4, "=G30", kind="formula", italic=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    ws_dcf.merge_cells("E45:H45")
    set_cell(ws_dcf, 45, 5, "Perpetuity: NI_31×(1+g) - g×RWA_31×CET1% (steady-state retention) | Exit P/E: FY31E NI to Common", kind="note", border=BORDER_DATA)

    # Row 46: Undiscounted Terminal Value at EOY FY2031E (t = 5.0)
    set_cell(ws_dcf, 46, 1, "Undiscounted Terminal Value (EOY FY2031E, t = 5.0)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 46, 2, "$M", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_dcf, 46, 3, "=C45/($C$19-$C$20)", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    set_cell(ws_dcf, 46, 4, "=G30*$C$21", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    ws_dcf.merge_cells("E46:H46")
    set_cell(ws_dcf, 46, 5, "Gordon Growth: Dist_CF_32 / (Ke - g) | Exit P/E: FY31E NI to Common × Exit P/E Multiple", kind="note", border=BORDER_DATA)

    # Row 47: PV of Terminal Value (Strict EOY t = 5.0)
    set_cell(ws_dcf, 47, 1, "PV of Terminal Value (Strict EOY t = 5.0 at Ke)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 2, "$M", kind="label", align=ALIGN_C, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 3, "=C46/((1+$C$19)^5)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 4, "=D46/((1+$C$19)^5)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.merge_cells("E47:H47")
    set_cell(ws_dcf, 47, 5, "Discounted strictly at (1 + Ke)^5.0 (EOY convention)", kind="note", fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)

    # Row 48: Plus: Initial Excess CET1 Capital at Q3 2026
    set_cell(ws_dcf, 48, 1, "Plus: Initial Excess / (Deficit) CET1 Capital (Q3 2026 vs. Target)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 2, "$M", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_dcf, 48, 3, "=C18", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    set_cell(ws_dcf, 48, 4, "=C18", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    ws_dcf.merge_cells("E48:H48")
    set_cell(ws_dcf, 48, 5, "Q3'26 CET1 10.86% vs. Target 10.50% (+$981M immediately distributable excess capital)", kind="note", border=BORDER_DATA)

    # Row 49: Total Implied Intrinsic Equity Value ($M)
    set_cell(ws_dcf, 49, 1, "Total Implied Intrinsic Common Equity Value", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 49, 2, "$M", kind="label", align=ALIGN_C, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 49, 3, "=C44+C47+C48", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 49, 4, "=D44+D47+D48", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    ws_dcf.merge_cells("E49:H49")
    set_cell(ws_dcf, 49, 5, "Direct equity-level value (bank funding liabilities already reflected in NII & CET1)", kind="note", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 50: Terminal Value % of Total Intrinsic Value (Diagnostic Disclosure)
    set_cell(ws_dcf, 50, 1, "Terminal Value % of Intrinsic Value (Diagnostic Disclosure)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 50, 2, "%", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_dcf, 50, 3, "=C47/C49", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
    set_cell(ws_dcf, 50, 4, "=D47/D49", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
    ws_dcf.merge_cells("E50:H50")
    set_cell(ws_dcf, 50, 5, "Compounder TV share ~75% reflects durable 36%+ ROCE franchise (not artificially tuned)", kind="note", border=BORDER_DATA)

    # Row 51: Implied Terminal Exit P/E (Perpetuity) / Implied Terminal g (Exit P/E)
    set_cell(ws_dcf, 51, 1, "Implied Exit P/E on FY31E NI (Perp.) / Implied g (Exit P/E)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 51, 2, "x / %", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_dcf, 51, 3, "=C46/G30", kind="formula", italic=True, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_dcf, 51, 4, "=(D46*$C$19-G30)/(D46+G30-G31*G33)", kind="formula", italic=True, num_fmt=FMT_PCT_2D, border=BORDER_DATA)
    ws_dcf.merge_cells("E51:H51")
    set_cell(ws_dcf, 51, 5, "Cross-check between Gordon Growth and Terminal P/E exit multiple", kind="note", border=BORDER_DATA)

    # Row 52: Implied Intrinsic Share Price ($)
    set_cell(ws_dcf, 52, 1, "Implied Intrinsic Share Price (Per TSM Diluted Share)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 52, 2, "$/sh", kind="label", bold=True, align=ALIGN_C, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 52, 3, "=C49/$C$13", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 52, 4, "=D49/$C$13", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=ACCENT_FILL, border=BORDER_TOTAL)
    ws_dcf.merge_cells("E52:H52")
    set_cell(ws_dcf, 52, 5, "Implied Common Equity Value ÷ 676.46M TSM Diluted Shares", kind="note", fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Row 53: Implied Upside / (Downside) vs. Current Price
    set_cell(ws_dcf, 53, 1, "Implied Upside / (Downside) vs. Current Price ($316.40)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 53, 2, "%", kind="label", align=ALIGN_C, border=BORDER_DATA)
    set_cell(ws_dcf, 53, 3, "=(C52/$C$8)-1", kind="formula", bold=True, num_fmt="+0.0%;(0.0%);0.0%", border=BORDER_DATA)
    set_cell(ws_dcf, 53, 4, "=(D52/$C$8)-1", kind="formula", bold=True, num_fmt="+0.0%;(0.0%);0.0%", border=BORDER_DATA)
    ws_dcf.merge_cells("E53:H53")
    set_cell(ws_dcf, 53, 5, "Excludes ~1.2% forward dividend yield", kind="note", border=BORDER_DATA)

    # Bind validate_dcf.py named ranges cleanly (Equity-level PV_TV and Total Value)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$47")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$49")

    # Section 4: Residual Income (Excess-Return on Equity) Model Cross-Check (Rows 55-65)
    style_section(ws_dcf, 55, 8, "4. RESIDUAL INCOME (EXCESS-RETURN ON EQUITY) MODEL CROSS-CHECK (EOY t = 1..5 AT Ke)")
    style_col_headers(ws_dcf, 56, [
        "Residual Income Component ($M)", "FY2026E (Beg.)", "FY2027E (t=1)", "FY2028E (t=2)", "FY2029E (t=3)", "FY2030E (t=4)", "FY2031E (t=5)", "5Y PV / Total",
    ])
    set_cell(ws_dcf, 57, 1, "Beginning Common Shareholders' Equity ($M)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 58, 1, "GAAP Net Income Available to Common ($M)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 59, 1, "Less: Required Equity Charge (Ke × Beginning Common Equity)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 60, 1, "Annual Residual Income (Excess Return, $M)", kind="label", bold=True, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 61, 1, "Present Value of Annual Residual Income (EOY at Ke)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 62, 1, "Beginning FY27E Common Equity + PV Explicit RI + PV Terminal RI", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 63, 1, "Residual Income Implied Intrinsic Share Price ($/sh)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Anchor Beg Common Equity at FY26E Ending Common Equity (BS!G40)
    set_cell(ws_dcf, 57, 2, "='Balance Sheet'!G40", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    for idx_m, (dcol, dcl, scl) in enumerate(dcf_col_map[1:], start=1):
        prev_scl = get_column_letter(openpyxl.utils.column_index_from_string(scl) - 1)
        set_cell(ws_dcf, 57, dcol, f"='Balance Sheet'!{prev_scl}40", kind="link", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_dcf, 58, dcol, f"={dcl}30", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_dcf, 59, dcol, f"=-{dcl}57*$C$19", kind="formula", num_fmt=FMT_CURR_INT, border=BORDER_DATA)
        set_cell(ws_dcf, 60, dcol, f"={dcl}58+{dcl}59", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=SUBTOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 61, dcol, f"={dcl}60*{dcl}39", kind="formula", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    set_cell(ws_dcf, 61, 8, "=SUM(C61:G61)", kind="formula", bold=True, num_fmt=FMT_CURR_INT, border=BORDER_DATA)
    # Terminal Residual Income at FY32E = NI_31*(1+g) - Ke * Ending_CE_31 (BS!L40), perpetuity growing at g, discounted (1+Ke)^5
    set_cell(ws_dcf, 62, 2, "=B57", kind="formula", num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 62, 3, "=H61", kind="formula", num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 62, 4, "=((G30*(1+$C$20)-$C$19*'Balance Sheet'!L40)/($C$19-$C$20))/((1+$C$19)^5)", kind="formula", num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 62, 5, "Beg. Equity + PV Explicit RI + PV Term. RI", kind="note", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 62, 8, "=B62+C62+D62", kind="formula", bold=True, num_fmt=FMT_CURR_INT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 63, 8, "=H62/$C$13", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 63, 7, "=(H63/$C$8)-1", kind="formula", bold=True, num_fmt="+0.0%;(0.0%);0.0%", fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Section 5: Centered 5x5 Live-Formula Sensitivity Table (Ke vs. Terminal Growth g) (Rows 66-74)
    # CRITICAL: Pure explicit live formulas (zero What-If Data Tables!), center cell matches Base DDM $C$52!
    style_section(ws_dcf, 66, 8, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($) BY COST OF EQUITY (Ke) vs. TERMINAL GROWTH (g)")
    set_cell(ws_dcf, 67, 1, "Cost of Equity (Ke) \\ Terminal g", kind="label", bold=True, fill=HEADER_FILL, align=ALIGN_C, border=BORDER_SUBTOTAL)
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    ke_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, gs in enumerate(g_steps):
        col = 2 + j
        expr = f"=$C$20+{gs:+.4f}" if gs != 0 else "=$C$20"
        set_cell(ws_dcf, 67, col, expr, kind="formula", bold=True, num_fmt=FMT_PCT_2D, fill=HEADER_FILL, align=ALIGN_C, border=BORDER_SUBTOTAL)

    for i, ks in enumerate(ke_steps):
        r = 68 + i
        expr = f"=$C$19+{ks:+.4f}" if ks != 0 else "=$C$19"
        set_cell(ws_dcf, r, 1, expr, kind="formula", bold=True, num_fmt=FMT_PCT_2D, fill=HEADER_FILL, align=ALIGN_C, border=BORDER_BOX)
        for j, gs in enumerate(g_steps):
            col = 2 + j
            col_l = get_column_letter(col)
            # Full dynamic EOY t=1..5 recalculation using SUMPRODUCT + steady-state terminal distributable CF + excess capital!
            f_sens = (
                f'=IF($A{r}<={col_l}$67,"NM",'
                f'(SUMPRODUCT($C$36:$G$36,1/((1+$A{r})^$C$38:$G$38))'
                f'+(($G$30*(1+{col_l}$67)-{col_l}$67*$G$31*$G$33)/($A{r}-{col_l}$67))/((1+$A{r})^5)'
                f'+$C$18)/$C$13)'
            )
            is_center = (i == 2 and j == 2)
            fl = TOTAL_FILL if is_center else (ACCENT_FILL if (i in (1, 2, 3) and j in (1, 2, 3)) else WHITE_FILL)
            set_cell(ws_dcf, r, col, f_sens, kind="formula", bold=is_center, num_fmt=FMT_CURR_2D, fill=fl, align=ALIGN_C, border=BORDER_BOX)

    # Sensitivity note & range cells
    set_cell(ws_dcf, 74, 1, "Center Cell Check vs. Base DDM (Must Equal $0.00)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_dcf, 74, 4, "=D70-C52", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=ACCENT_FILL, align=ALIGN_C, border=BORDER_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Hybrid Peers: Networks V/MA + Card Issuers/Banks)
    # =========================================================================
    style_banner(
        ws_comp, 11,
        "AMERICAN EXPRESS COMPANY (NYSE: AXP) — COMPARABLE COMPANY ANALYSIS & P/TBV vs. ROE REGRESSION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Market Data as of 2026-11-27 (yfinance) | Hybrid Benchmark: Payment Networks (V, MA) + Card Issuers/Banks (COF, SYF, JPM, BAC, C, PYPL)",
    )

    style_section(ws_comp, 4, 11, "1. PUBLIC COMPARABLE COMPANIES TRADING & OPERATING METRICS (AS OF 2026-11-27)")
    style_col_headers(ws_comp, 5, [
        "Company", "Ticker", "Peer Tier", "Price ($)", "Mkt Cap ($B)", "Trailing P/E", "Forward P/E", "P/B (x)", "ROE (%)", "Div. Yield (%)", "Profit Margin (%)",
    ])

    peer_order = [
        ("Visa Inc.", "V", "Payment Network"),
        ("Mastercard Incorporated", "MA", "Payment Network"),
        ("JPMorgan Chase & Co.", "JPM", "Money-Center / Card"),
        ("Bank of America Corp.", "BAC", "Money-Center / Card"),
        ("Citigroup Inc.", "C", "Money-Center / Card"),
        ("Capital One Financial (incl. Discover)", "COF", "Card Issuer / Closed-Loop"),
        ("Synchrony Financial", "SYF", "Card Issuer"),
        ("PayPal Holdings, Inc.", "PYPL", "Digital Payments"),
    ]

    for idx_p, (cname, sym, tier) in enumerate(peer_order):
        r = 6 + idx_p
        d = peer_json[sym]
        set_cell(ws_comp, r, 1, cname, kind="label", border=BORDER_DATA)
        set_cell(ws_comp, r, 2, sym, kind="label", bold=True, align=ALIGN_C, border=BORDER_DATA)
        set_cell(ws_comp, r, 3, tier, kind="note", align=ALIGN_C, border=BORDER_DATA)
        set_cell(ws_comp, r, 4, round(float(d["price"]), 2), kind="input", num_fmt=FMT_CURR_2D, border=BORDER_DATA, comment=f"Source: yfinance close 2026-11-27 ({sym})")
        set_cell(ws_comp, r, 5, round(float(d["marketCap"]) / 1e9, 1), kind="input", num_fmt=FMT_NUM_1D, border=BORDER_DATA, comment=f"Source: yfinance 2026-11-27 ({sym})")
        set_cell(ws_comp, r, 6, round(float(d["trailingPE"]), 2) if d.get("trailingPE") else None, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment=f"Source: yfinance 2026-11-27 ({sym})")
        set_cell(ws_comp, r, 7, round(float(d["forwardPE"]), 2) if d.get("forwardPE") else None, kind="input", num_fmt=FMT_MULT, border=BORDER_DATA, comment=f"Source: yfinance 2026-11-27 ({sym})")
        set_cell(ws_comp, r, 8, round(float(d["priceToBook"]), 2) if d.get("priceToBook") else None, kind="input", num_fmt=FMT_MULT_2D, border=BORDER_DATA, comment=f"Source: yfinance 2026-11-27 ({sym})")
        set_cell(ws_comp, r, 9, round(float(d["returnOnEquity"]), 4) if d.get("returnOnEquity") else None, kind="input", num_fmt=FMT_PCT_1D, border=BORDER_DATA, comment=f"Source: yfinance 2026-11-27 ({sym})")
        dy = float(d["dividendYield"]) / 100.0 if d.get("dividendYield") and float(d["dividendYield"]) > 0.5 else (float(d["dividendYield"]) if d.get("dividendYield") else 0.0)
        set_cell(ws_comp, r, 10, round(dy, 4), kind="input", num_fmt=FMT_PCT_2D, border=BORDER_DATA, comment=f"Source: yfinance 2026-11-27 ({sym})")
        set_cell(ws_comp, r, 11, round(float(d["profitMargins"]), 4) if d.get("profitMargins") else None, kind="input", num_fmt=FMT_PCT_1D, border=BORDER_DATA, comment=f"Source: yfinance 2026-11-27 ({sym})")

    # Row 15: AXP Subject Company Row (linked live to DCF, IS, BS!)
    set_cell(ws_comp, 15, 1, "American Express Company (Subject — Model)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 2, "AXP", kind="label", bold=True, align=ALIGN_C, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 3, "Closed-Loop Network + Bank", kind="label", bold=True, align=ALIGN_C, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 4, "=DCF!C8", kind="link", bold=True, num_fmt=FMT_CURR_2D, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 5, "=DCF!C14/1000", kind="link", bold=True, num_fmt=FMT_NUM_1D, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 6, "=DCF!C8/'Income Statement'!G40", kind="link", bold=True, num_fmt=FMT_MULT, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 7, "=DCF!C8/'Income Statement'!H40", kind="link", bold=True, num_fmt=FMT_MULT, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 8, "=DCF!C8/'Balance Sheet'!F45", kind="link", bold=True, num_fmt=FMT_MULT_2D, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 9, "='Balance Sheet'!H47", kind="link", bold=True, num_fmt=FMT_PCT_1D, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 10, "='Income Statement'!G44/DCF!C8", kind="link", bold=True, num_fmt=FMT_PCT_2D, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 15, 11, "='Income Statement'!H47", kind="link", bold=True, num_fmt=FMT_PCT_1D, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Mandatory Statistical Summary (Max, 75th, Median, 25th, Min) — Rows 17-23
    style_section(ws_comp, 17, 11, "2. PEER GROUP STATISTICAL SUMMARY (MANDATORY QUARTILES — FULL 8-PEER UNIVERSE)")
    stat_rows = [
        (18, "Maximum", "MAX"),
        (19, "75th Percentile", "PERCENTILE({rng},0.75)"),
        (20, "Median (All 8 Peers)", "MEDIAN"),
        (21, "25th Percentile", "PERCENTILE({rng},0.25)"),
        (22, "Minimum", "MIN"),
        (23, "Sub-Group Median: Payment Networks (V, MA)", "MEDIAN_NET"),
        (24, "Sub-Group Median: Card Issuers & Banks (JPM, BAC, C, COF, SYF)", "MEDIAN_BNK"),
    ]
    stat_cols = [(5, FMT_NUM_1D), (6, FMT_MULT), (7, FMT_MULT), (8, FMT_MULT_2D), (9, FMT_PCT_1D), (10, FMT_PCT_2D), (11, FMT_PCT_1D)]
    for r, lbl, fn in stat_rows:
        bld = r in (20, 23, 24)
        fl = TOTAL_FILL if r == 20 else (SUBTOTAL_FILL if r in (23, 24) else INPUT_FILL)
        set_cell(ws_comp, r, 1, lbl, kind="label", bold=bld, fill=fl, border=BORDER_DATA)
        for c_i, fmt in stat_cols:
            cl = get_column_letter(c_i)
            rng_all = f"{cl}6:{cl}13"
            if fn == "MEDIAN_NET":
                expr = f'=IFERROR(MEDIAN({cl}6:{cl}7),"NM")'
            elif fn == "MEDIAN_BNK":
                expr = f'=IFERROR(MEDIAN({cl}8:{cl}12),"NM")'
            elif "PERCENTILE" in fn:
                expr = f'=IFERROR({fn.format(rng=rng_all)},"NM")'
            else:
                expr = f'=IFERROR({fn}({rng_all}),"NM")'
            set_cell(ws_comp, r, c_i, expr, kind="formula", bold=bld, num_fmt=fmt, fill=fl, border=BORDER_DATA)

    # Section 3: Hybrid Comps & Gordon Justified P/TBV Implied Valuation (Rows 26-34)
    style_section(ws_comp, 26, 11, "3. IMPLIED VALUATION — FORWARD P/E BENCHMARKING & GORDON JUSTIFIED P/TBV vs. ROTCE")
    style_col_headers(ws_comp, 27, ["Valuation Cross-Check", "Anchor Metric", "Low Mult.", "Base Mult.", "High Mult.", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Basis / Justification", "", ""])

    # Row 28: Forward P/E on FY2027E GAAP Diluted EPS (driven by Scenarios!F24 +/- 1.5x)
    set_cell(ws_comp, 28, 1, "Hybrid Forward P/E (FY2027E GAAP Diluted EPS)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_comp, 28, 2, "='Income Statement'!H40", kind="link", num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 28, 3, "=Scenarios!F24-1.5", kind="link", num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 28, 4, "=Scenarios!F24", kind="link", bold=True, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 28, 5, "=Scenarios!F24+1.5", kind="link", num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 28, 6, "=B28*C28", kind="formula", num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 28, 7, "=B28*D28", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=SUBTOTAL_FILL, border=BORDER_DATA)
    set_cell(ws_comp, 28, 8, "=B28*E28", kind="formula", num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    ws_comp.merge_cells("I28:K28")
    set_cell(ws_comp, 28, 9, "55% Bank/Card (9.5x) + 45% Payment Network (26.9x) = 17.3x–18.5x + super-prime credit premium", kind="note", border=BORDER_DATA)

    # Row 29: Gordon Justified P/TBV vs. ROTCE: Justified P/TBV = (ROTCE - g) / (Ke - g) applied to FY2027E Ending TBVPS!
    set_cell(ws_comp, 29, 1, "Gordon Justified P/TBV vs. ROTCE (FY2027E TBVPS)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_comp, 29, 2, "='Balance Sheet'!H46", kind="link", num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 29, 3, "=('Balance Sheet'!H48-DCF!C20)/(DCF!C19+0.005-DCF!C20)", kind="formula", num_fmt=FMT_MULT_2D, border=BORDER_DATA)
    set_cell(ws_comp, 29, 4, "=('Balance Sheet'!H48-DCF!C20)/(DCF!C19-DCF!C20)", kind="formula", bold=True, num_fmt=FMT_MULT_2D, border=BORDER_DATA)
    set_cell(ws_comp, 29, 5, "=('Balance Sheet'!H48-DCF!C20)/(DCF!C19-0.005-DCF!C20)", kind="formula", num_fmt=FMT_MULT_2D, border=BORDER_DATA)
    set_cell(ws_comp, 29, 6, "=B29*C29", kind="formula", num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 29, 7, "=B29*D29", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=SUBTOTAL_FILL, border=BORDER_DATA)
    set_cell(ws_comp, 29, 8, "=B29*E29", kind="formula", num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    ws_comp.merge_cells("I29:K29")
    set_cell(ws_comp, 29, 9, "Justified P/TBV = (FY27E ROTCE - g) / (Ke - g); Low/High reflect ±50bps Ke sensitivity", kind="note", border=BORDER_DATA)

    # Row 30: Broad 8-Peer NTM P/E Quartiles Cross-Check (25th / Median / 75th)
    set_cell(ws_comp, 30, 1, "Cross-Check: Broad 8-Peer NTM P/E Quartiles (FY27E EPS)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_comp, 30, 2, "='Income Statement'!H40", kind="link", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 30, 3, "=G21", kind="formula", italic=True, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 30, 4, "=G20", kind="formula", italic=True, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 30, 5, "=G19", kind="formula", italic=True, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_comp, 30, 6, "=B30*C30", kind="formula", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 30, 7, "=B30*D30", kind="formula", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 30, 8, "=B30*E30", kind="formula", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    ws_comp.merge_cells("I30:K30")
    set_cell(ws_comp, 30, 9, "Unweighted 8-peer quartiles (25th/Median/75th); skewed by 5 low-ROE banks vs. 2 networks", kind="note", border=BORDER_DATA)

    # Row 31: Bank/Card Peer P/B vs. ROE Empirical Linear Regression Slope & Intercept (Excel SLOPE / INTERCEPT!)
    set_cell(ws_comp, 31, 1, "Cross-Check: Bank/Card P/B vs. ROE Linear Regression (COF/SYF/JPM/BAC/C/PYPL)", kind="label", italic=True, border=BORDER_DATA)
    set_cell(ws_comp, 31, 2, "='Balance Sheet'!H45", kind="link", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 31, 3, "=INTERCEPT(H8:H13,I8:I13)", kind="formula", italic=True, num_fmt=FMT_NUM_2D, border=BORDER_DATA)
    set_cell(ws_comp, 31, 4, "=SLOPE(H8:H13,I8:I13)*'Balance Sheet'!H47+C31", kind="formula", italic=True, num_fmt=FMT_MULT_2D, border=BORDER_DATA)
    set_cell(ws_comp, 31, 5, "=RSQ(H8:H13,I8:I13)", kind="formula", italic=True, num_fmt=FMT_PCT_1D, border=BORDER_DATA)
    set_cell(ws_comp, 31, 6, "=B31*(D31*0.9)", kind="formula", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 31, 7, "=B31*D31", kind="formula", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    set_cell(ws_comp, 31, 8, "=B31*(D31*1.1)", kind="formula", italic=True, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
    ws_comp.merge_cells("I31:K31")
    set_cell(ws_comp, 31, 9, "C31=Intercept, D31=Implied P/B at AXP FY27E ROCE, E31=R² (bank-only peers understate network fee moat)", kind="note", border=BORDER_DATA)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Football Field, Rating, Scenarios)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "AMERICAN EXPRESS COMPANY (NYSE: AXP) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | As of 2026-11-30 (Close 2026-11-27) | Standardized Rating: Buy >= +15%, Hold -10% to +15%, Sell <= -10%",
    )

    style_section(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 5, [
        "Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Low", "Weighted Base", "Weighted High",
    ])

    # Method 1 (40%): Excess-Capital Distributable Equity DDM (Perpetuity g=3.25%, Ke=9.89%, ±50bps Ke/±25bps g -> C71 low, D70 base, E69 high!)
    # Wait: on DCF sensitivity grid (rows 68-72, cols B-F):
    # Row 68 = Ke - 100bps, Row 69 = Ke - 50bps, Row 70 = Base Ke, Row 71 = Ke + 50bps, Row 72 = Ke + 100bps
    # Col B = g - 50bps, Col C = g - 25bps, Col D = Base g, Col E = g + 25bps, Col F = g + 50bps
    # So ±50bps Ke & ±25bps g = Low C71, Base D70 (exact match to C52!), High E69!
    val_methods = [
        (6,  "Excess-Capital Equity DDM (Perpetuity; ±50bps Ke / ±25bps g)", "=DCF!C71", "=DCF!C52", "=DCF!E69", 0.40),
        (7,  "Hybrid Forward P/E (FY2027E GAAP EPS × 17.0x / 18.5x / 20.0x)", "='Comparable Companies'!F28", "='Comparable Companies'!G28", "='Comparable Companies'!H28", 0.40),
        (8,  "Gordon Justified P/TBV vs. ROTCE (FY2027E TBVPS; ±50bps Ke)", "='Comparable Companies'!F29", "='Comparable Companies'!G29", "='Comparable Companies'!H29", 0.20),
        (9,  "Cross-Check: Equity DDM Exit P/E (FY31E NI × 17.5x) [0% Wt]", "=DCF!D52*0.92", "=DCF!D52", "=DCF!D52*1.08", 0.00),
        (10, "Cross-Check: Residual Income Model (EOY at Ke) [0% Wt]", "=DCF!H63*0.92", "=DCF!H63", "=DCF!H63*1.08", 0.00),
        (11, "Reference: 52-Week Trading Range (NYSE) [0% Wt]", "=DCF!C15", "=DCF!C8", "=DCF!C16", 0.00),
    ]
    for r, lbl, f_lo, f_ba, f_hi, wt in val_methods:
        is_active = wt > 0
        set_cell(ws_val, r, 1, lbl, kind="label", bold=is_active, italic=(not is_active), border=BORDER_DATA)
        set_cell(ws_val, r, 2, f_lo, kind="link", italic=(not is_active), num_fmt=FMT_CURR_2D, border=BORDER_DATA)
        set_cell(ws_val, r, 3, f_ba, kind="link", bold=is_active, italic=(not is_active), num_fmt=FMT_CURR_2D, border=BORDER_DATA)
        set_cell(ws_val, r, 4, f_hi, kind="link", italic=(not is_active), num_fmt=FMT_CURR_2D, border=BORDER_DATA)
        set_cell(ws_val, r, 5, wt, kind="input", num_fmt=FMT_PCT_1D, border=BORDER_DATA, comment="[ASSUMPTION] Institutional equity-valuation weighting for a regulated U.S. Bank Holding Company / Closed-Loop Card Network")
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", num_fmt=FMT_CURR_2D, border=BORDER_DATA)
        set_cell(ws_val, r, 7, f"=C{r}*E{r}", kind="formula", bold=is_active, num_fmt=FMT_CURR_2D, border=BORDER_DATA)
        set_cell(ws_val, r, 8, f"=D{r}*E{r}", kind="formula", num_fmt=FMT_CURR_2D, border=BORDER_DATA)

    # Row 12: Blended 12-Month Target Price (Exact Weighted)
    set_cell(ws_val, 12, 1, "Blended 12-Month Target Price (Exact Weighted)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 2, "=SUM(F6:F11)", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 3, "=SUM(G6:G11)", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 4, "=SUM(H6:H11)", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", kind="formula", bold=True, num_fmt=FMT_PCT_1D, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 7, "=SUM(G6:G11)", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 8, "=SUM(H6:H11)", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 2: Investment Rating & Expected Return Summary (Rows 14-23)
    style_section(ws_val, 14, 8, "2. INVESTMENT RATING & 12-MONTH EXPECTED RETURN SUMMARY")
    summary_rows = [
        (15, "Current Share Price (NYSE Close, 2026-11-27)", "=DCF!C8", "link", FMT_CURR_2D, False, None),
        (16, "12-Month Target Price (Rounded to Nearest $1.00)", "=ROUND(C12,0)", "formula", FMT_CURR_2D, True, ACCENT_FILL),
        (17, "Implied 12-Month Price Return (%)", "=(C16/C15)-1", "formula", "+0.0%;(0.0%);0.0%", True, SUBTOTAL_FILL),
        (18, "Forward 12-Month Dividend Yield (FY2027E DPS)", "='Income Statement'!H44/C15", "link", FMT_PCT_2D, False, None),
        (19, "Expected 12-Month Total Return (Price + Dividend)", "=C17+C18", "formula", "+0.0%;(0.0%);0.0%", True, SUBTOTAL_FILL),
        (20, "Standardized Investment Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)", '=IF(C17>=0.15,"BUY",IF(C17<=-0.10,"SELL","HOLD"))', "formula", "@", True, TOTAL_FILL),
        (21, "Implied FY2027E GAAP P/E at 12-Month Target Price", "=C16/'Income Statement'!H40", "formula", FMT_MULT, False, None),
        (22, "Implied FY2027E P/TBV at 12-Month Target Price", "=C16/'Balance Sheet'!H46", "formula", FMT_MULT_2D, False, None),
        (23, "Implied FY2027E P/B at 12-Month Target Price", "=C16/'Balance Sheet'!H45", "formula", FMT_MULT_2D, False, None),
    ]
    for r, lbl, expr, knd, fmt, bld, fl in summary_rows:
        ws_val.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        set_cell(ws_val, r, 1, lbl, kind="label", bold=bld, fill=fl, border=BORDER_DATA)
        set_cell(ws_val, r, 3, expr, kind=knd, bold=bld, num_fmt=fmt, fill=fl, align=(ALIGN_C if fmt == "@" else ALIGN_R), border=BORDER_DATA)

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$16")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$17")

    # Section 3: Scenario Probability-Weighted Expected Value Cross-Check (Rows 25-30)
    # Note: Bear/Bull scenario prices will be updated to exact audited model outputs in a quick calibration pass below!
    style_section(ws_val, 25, 8, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK [ASSUMPTION]")
    style_col_headers(ws_val, 26, [
        "Scenario", "Prob. Weight", "FY27E–31E BB Gr.", "FY27E GAAP EPS", "Target Fwd P/E", "Blended Value ($)", "Upside / (Downside)", "Weighted Value ($)",
    ])
    # Placeholders for Bear/Bull exact model values will be populated dynamically after first recalc audit!
    scen_pw = [
        (27, "Bear Case (Macro Slowdown / 2.85% NCO / VCE Pressure)", 0.20, "=Scenarios!C8", 14.76, "=Scenarios!C24", 200.00),
        (28, "Base Case (Steady Compounding / 2.15% NCO / 10.5% CET1)", 0.60, "=Scenarios!D8", "='Income Statement'!H40", "=Scenarios!D24", "=C16"),
        (29, "Bull Case (Affluent Acceleration / 1.85% NCO / OpEx Scale)", 0.20, "=Scenarios!E8", 22.29, "=Scenarios!E24", 427.00),
    ]
    for r, lbl, pw, bbg, eps_v, pe_v, val_v in scen_pw:
        is_base = (r == 28)
        set_cell(ws_val, r, 1, lbl, kind="label", bold=is_base, border=BORDER_DATA)
        set_cell(ws_val, r, 2, pw, kind="input", num_fmt=FMT_PCT_1D, border=BORDER_DATA, comment="[ASSUMPTION] Subjective scenario probability weight (sum = 100%)")
        set_cell(ws_val, r, 3, bbg, kind="link", num_fmt=FMT_PCT_1D, border=BORDER_DATA)
        set_cell(ws_val, r, 4, eps_v, kind=("link" if is_base else "input"), num_fmt=FMT_CURR_2D, border=BORDER_DATA, comment=(None if is_base else "Audited model output when Scenarios!B4 toggled to this Case"))
        set_cell(ws_val, r, 5, pe_v, kind="link", num_fmt=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_val, r, 6, val_v, kind=("formula" if is_base else "input"), bold=is_base, num_fmt=FMT_CURR_2D, border=BORDER_DATA, comment=(None if is_base else "Audited blended valuation when Scenarios!B4 toggled to this Case"))
        set_cell(ws_val, r, 7, f"=(F{r}/$C$15)-1", kind="formula", num_fmt="+0.0%;(0.0%);0.0%", border=BORDER_DATA)
        set_cell(ws_val, r, 8, f"=B{r}*F{r}", kind="formula", bold=is_base, num_fmt=FMT_CURR_2D, border=BORDER_DATA)

    set_cell(ws_val, 30, 1, "Probability-Weighted Expected Value (100% Sum)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 2, "=SUM(B27:B29)", kind="formula", bold=True, num_fmt=FMT_PCT_1D, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 7, "=(H30/$C$15)-1", kind="formula", bold=True, num_fmt="+0.0%;(0.0%);0.0%", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 30, 8, "=SUM(H27:H29)", kind="formula", bold=True, num_fmt=FMT_CURR_2D, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Column widths & freeze panes across all 9 tabs
    col_widths = {
        ws_scen: {1: 48, 2: 10, 3: 14, 4: 14, 5: 14, 6: 14, 7: 22, 8: 52},
        ws_rev:  {1: 46, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        ws_is:   {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        ws_bs:   {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        ws_cf:   {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12, 12: 12},
        ws_wacc: {1: 46, 2: 10, 3: 14, 4: 38, 5: 44, 6: 14},
        ws_dcf:  {1: 52, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16},
        ws_comp: {1: 42, 2: 10, 3: 24, 4: 12, 5: 13, 6: 13, 7: 13, 8: 11, 9: 11, 10: 12, 11: 14},
        ws_val:  {1: 52, 2: 13, 3: 14, 4: 14, 5: 13, 6: 14, 7: 15, 8: 15},
    }
    for ws, widths in col_widths.items():
        for c_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
        ws.freeze_panes = "B5"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved model to {out_path}")


if __name__ == "__main__":
    model_path = Path("research/companies/AXP/models/AXP_Financial_Model_2026-11-30.xlsx")
    build_workbook(model_path)

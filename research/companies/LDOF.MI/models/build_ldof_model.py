#!/usr/bin/env python3
"""
Institutional 9-Tab Integrated Financial & Valuation Model Builder
Company: Leonardo S.p.A. (Borsa Italiana: LDO.MI | Watchlist Ticker: LDOF.MI)
Reporting Basis: Audited EU-IFRS, EUR Millions (Native Currency)
Date Stamp: 2026-11-30 | Market Anchor: 2026-11-27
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
DATA_DIR = REPO_ROOT / "research" / "companies" / "LDOF.MI" / "data"
OUT_XLSX = REPO_ROOT / "research" / "companies" / "LDOF.MI" / "models" / "LDOF.MI_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (per .agents/rules/financial-modeling.md)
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
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="333333")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOT)

FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_EUR = "€#,##0.00;(€#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"

AUTHOR = "Equity Research Model"


def cmt(text: str) -> Comment:
    c = Comment(text, AUTHOR)
    c.width = 280
    c.height = 68
    return c


def style_banner(ws, row: int, max_col: int, title: str, font=FONT_SEC):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = NAVY_FILL
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = font
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 22 if font == FONT_TITLE else 19


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    for idx, h in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + idx, value=h)
        cell.fill = SUBHDR_FILL
        cell.font = FONT_HDR
        cell.alignment = Alignment(horizontal="left" if idx == 0 else "center", vertical="center", wrap_text=True)
        cell.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, *, kind: str = "formula", bold: bool = False,
             fmt: str | None = None, fill=None, border=None, align: str = "right",
             comment_text: str | None = None):
    cell = ws.cell(row=r, column=c, value=val)
    if kind == "input":
        cell.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        cell.fill = fill if fill else INPUT_FILL
    elif kind == "link":
        cell.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill:
            cell.fill = fill
    elif kind == "italic":
        cell.font = FONT_ITALIC
        if fill:
            cell.fill = fill
    elif kind == "label":
        cell.font = FONT_FORM_BOLD if bold else FONT_FORM
        if fill:
            cell.fill = fill
    else:
        cell.font = FONT_FORM_BOLD if bold else FONT_FORM
        if fill:
            cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment_text:
        cell.comment = cmt(comment_text)
    return cell


def add_defined_name(wb: Workbook, name: str, sheet_title: str, cell_ref: str):
    attr = f"'{sheet_title}'!{cell_ref}"
    dn = DefinedName(name=name, attr_text=attr)
    wb.defined_names[name] = dn


def load_market_data() -> dict:
    p = DATA_DIR / "market_data_2026-11-30.json"
    return json.loads(p.read_text(encoding="utf-8"))


def build_workbook(case_init: int = 2) -> Path:
    md = load_market_data()
    fx = md["fx"]
    eurusd = float(fx["EURUSD=X"]["close"])
    eurgbp = float(fx["EURGBP=X"]["close"])
    eursek = float(fx["EURSEK=X"]["close"])

    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs in institutional order
    ws_val = wb.create_sheet("Valuation Summary")
    ws_scen = wb.create_sheet("Scenarios")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Single Workbook-Wide Case Selector & Drivers)
    # =========================================================================
    style_banner(ws_scen, 1, 8, "LEONARDO S.p.A. (LDO.MI / LDOF.MI) — SCENARIO CONTROL & FORECAST DRIVERS (EUR MILLIONS)", FONT_TITLE)
    set_cell(ws_scen, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Date: 2026-11-30 | All Drivers Tagged [ASSUMPTION]", kind="italic", align="left")

    # Single workbook Case selector at Scenarios!B4
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=TOTAL_FILL, align="left")
    set_cell(ws_scen, 4, 2, case_init, kind="input", bold=True, fmt=FMT_INT, fill=TOTAL_FILL, align="center",
             comment_text="Workbook-wide Case Selector: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF.")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=TOTAL_FILL, align="center")
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Forecast Driver Matrix: Columns C..G = FY2026E..FY2030E
    # Three blocks: Bear (rows 8-22), Base (rows 25-39), Bull (rows 42-56), Active Case (rows 59-73)
    # Uniform 15-row block -> 17-row stride (8, 25, 42)
    style_banner(ws_scen, 6, 8, "OPERATING FORECAST DRIVERS BY SCENARIO (FY2026E–FY2030E) [ASSUMPTION]")
    scen_headers = ["Driver / Assumption", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Anchor"]

    driver_specs = [
        # (label, units, fmt, bear[5], base[5], bull[5], rationale)
        ("Electronics Europe (incl. IDV) Growth", "% YoY", FMT_PCT,
         [0.310, 0.085, 0.055, 0.045, 0.040],
         [0.365, 0.145, 0.105, 0.095, 0.085],
         [0.390, 0.185, 0.145, 0.130, 0.115],
         "Includes IDV full consolidation from Q2 2026 (+~€1.1B FY26E, full-year FY27E) + EU ReArm/SAMP-T/LRMV [ASSUMPTION]"),
        ("Leonardo DRS Revenue Growth (EUR)", "% YoY", FMT_PCT,
         [0.030, 0.075, 0.050, 0.045, 0.040],
         [0.065, 0.135, 0.085, 0.080, 0.070],
         [0.085, 0.175, 0.115, 0.105, 0.095],
         "US Navy Columbia-class, M-SHORAD, Raft LLC ($450M closed Nov 30, 2026) accretive from FY27E [ASSUMPTION]"),
        ("Helicopters Revenue Growth", "% YoY", FMT_PCT,
         [0.035, 0.025, 0.020, 0.020, 0.020],
         [0.058, 0.055, 0.050, 0.048, 0.045],
         [0.075, 0.075, 0.070, 0.065, 0.060],
         "UK £1B NMH AW149 win, AW249 NEES, AW139/169/189 civil + CSS&T recurring services [ASSUMPTION]"),
        ("Aircraft Revenue Growth", "% YoY", FMT_PCT,
         [0.020, 0.045, 0.050, 0.055, 0.050],
         [0.055, 0.085, 0.095, 0.095, 0.085],
         [0.080, 0.115, 0.125, 0.120, 0.110],
         "Eurofighter Halcón/Italy/Germany/Turkey, M-346 trainers, F-35 wings, GCAP Edgewing ramp [ASSUMPTION]"),
        ("Aerostructures Revenue Growth", "% YoY", FMT_PCT,
         [0.180, 0.100, 0.080, 0.060, 0.050],
         [0.260, 0.180, 0.140, 0.110, 0.085],
         [0.320, 0.220, 0.180, 0.140, 0.100],
         "9M26 +44.1% YoY on Boeing 787 & ATR fuselage ramp; targeting FY28E EBITA breakeven [ASSUMPTION]"),
        ("Cyber & Security Solutions Growth", "% YoY", FMT_PCT,
         [0.120, 0.100, 0.090, 0.085, 0.080],
         [0.185, 0.165, 0.150, 0.140, 0.130],
         [0.220, 0.210, 0.195, 0.185, 0.170],
         "Zero Trust (Axiomatics, SSH, BeCrypt), PSN Sovereign Cloud, Industrial Plan +14.5% CAGR [ASSUMPTION]"),
        ("Space Division Revenue Growth", "% YoY", FMT_PCT,
         [0.070, 0.080, 0.080, 0.075, 0.070],
         [0.125, 0.155, 0.165, 0.155, 0.145],
         [0.160, 0.200, 0.220, 0.210, 0.190],
         "Telespazio SatCom/GeoInfo/Moonlight + ESA NGGM/Vigil; pre-Bromo standalone basis [ASSUMPTION]"),
        ("Other Activities Revenue Growth", "% YoY", FMT_PCT,
         [0.020, 0.020, 0.020, 0.020, 0.020],
         [0.050, 0.040, 0.040, 0.035, 0.035],
         [0.070, 0.060, 0.050, 0.050, 0.045],
         "Corporate/shared services and LDO Global Solutions [ASSUMPTION]"),
        ("Consolidated EBITA Margin (ROS %)", "% Rev", FMT_PCT,
         [0.095, 0.098, 0.100, 0.103, 0.105],
         [0.100, 0.107, 0.113, 0.118, 0.122],
         [0.104, 0.114, 0.122, 0.128, 0.134],
         "Nov 2026 Guidance 10.0% ROS FY26E; 2026-2030 Plan ~12.0%-12.2% by FY30E on Aerostructures turnaround + Electronics scale [ASSUMPTION]"),
        ("Strategic JVs Equity Income (% Rev)", "% Rev", FMT_PCT2,
         [0.0080, 0.0082, 0.0084, 0.0086, 0.0088],
         [0.0095, 0.0100, 0.0104, 0.0108, 0.0110],
         [0.0105, 0.0115, 0.0122, 0.0128, 0.0132],
         "MBDA 25%, Hensoldt 22.8%, TAS 33% recovery, GIE ATR 50% (FY25A €156M = 0.80%, 9M26 €103M) [ASSUMPTION]"),
        ("Non-Recurring, Restr. & PPA (% Rev)", "% Rev", FMT_PCT2,
         [0.0110, 0.0095, 0.0085, 0.0080, 0.0075],
         [0.0092, 0.0070, 0.0060, 0.0054, 0.0050],
         [0.0085, 0.0060, 0.0050, 0.0045, 0.0040],
         "IDV/Raft PPA amortization + tapering restructuring charges (FY25A 1.56% incl. NH90 Norway) [ASSUMPTION]"),
        ("D&A Excl. PPA (% of Revenue)", "% Rev", FMT_PCT2,
         [0.0360, 0.0355, 0.0350, 0.0345, 0.0340],
         [0.0350, 0.0342, 0.0334, 0.0326, 0.0320],
         [0.0340, 0.0330, 0.0320, 0.0312, 0.0305],
         "FY25A €677M (3.47% of rev); slight operating leverage as capacity ramps [ASSUMPTION]"),
        ("CapEx (PP&E + Intangibles, % Rev)", "% Rev", FMT_PCT2,
         [0.0520, 0.0500, 0.0480, 0.0460, 0.0450],
         [0.0500, 0.0480, 0.0460, 0.0445, 0.0430],
         [0.0480, 0.0465, 0.0450, 0.0435, 0.0420],
         "FY25A €1,016M (5.21% of rev); elevated capacity & HPC/AI investment tapering toward 4.3% [ASSUMPTION]"),
        ("Effective Cash Tax Rate (%)", "% EBT", FMT_PCT,
         [0.270, 0.275, 0.275, 0.275, 0.275],
         [0.265, 0.270, 0.270, 0.270, 0.270],
         [0.260, 0.265, 0.265, 0.265, 0.265],
         "Italian IRES 24% + IRAP + foreign mix; Industrial Plan notes full NOL utilization starting 2026 [ASSUMPTION]"),
        ("NWC Investment (+Use / -Source, % ΔRev)", "% ΔRev", FMT_PCT,
         [0.040, 0.040, 0.035, 0.030, 0.030],
         [0.020, 0.025, 0.020, 0.015, 0.012],
         [-0.010, 0.000, 0.000, 0.005, 0.005],
         "Defense milestone advances offset inventory build; higher book-to-bill improves working capital [ASSUMPTION]"),
    ]

    BLOCK_STRIDE = 17
    BEAR_START = 8
    BASE_START = BEAR_START + BLOCK_STRIDE  # 25
    BULL_START = BASE_START + BLOCK_STRIDE  # 42
    ACT_START = BULL_START + BLOCK_STRIDE   # 59

    for b_idx, (b_name, start_r) in enumerate([
        ("BEAR CASE DRIVERS (Case = 1): NATO Fiscal Fatigue & Delayed Turnaround", BEAR_START),
        ("BASE CASE DRIVERS (Case = 2): Guidance-Anchored Supercycle Execution", BASE_START),
        ("BULL CASE DRIVERS (Case = 3): Full ReArm Europe €800B & Michelangelo Dome Upside", BULL_START),
    ]):
        style_banner(ws_scen, start_r - 1, 8, b_name)
        style_col_headers(ws_scen, start_r, scen_headers)
        for i, (lbl, unit, fmt, bear_v, base_v, bull_v, rat) in enumerate(driver_specs):
            r = start_r + 1 + i
            vals = [bear_v, base_v, bull_v][b_idx]
            set_cell(ws_scen, r, 1, lbl, kind="label", align="left")
            set_cell(ws_scen, r, 2, unit, kind="label", align="center")
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 3 + j, v, kind="input", fmt=fmt,
                         comment_text=f"[ASSUMPTION] {['Bear','Base','Bull'][b_idx]} Case: {rat}")
            set_cell(ws_scen, r, 8, rat, kind="italic", align="left")

    # Active Case Consolidated Block (Rows 59..74) driven by CHOOSE/INDEX from Case ($B$4)
    style_banner(ws_scen, ACT_START - 1, 8, "ACTIVE CASE DRIVERS (LINKED TO WORKBOOK CASE SELECTOR $B$4)")
    style_col_headers(ws_scen, ACT_START, scen_headers)
    ACT_ROW = {}
    for i, (lbl, unit, fmt, _, _, _, rat) in enumerate(driver_specs):
        r = ACT_START + 1 + i
        ACT_ROW[i] = r
        rb = BEAR_START + 1 + i
        rba = BASE_START + 1 + i
        rbu = BULL_START + 1 + i
        set_cell(ws_scen, r, 1, lbl, kind="label", bold=True, align="left")
        set_cell(ws_scen, r, 2, unit, kind="label", align="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            set_cell(ws_scen, r, 3 + j, f"=CHOOSE(INT($B$4),{col_l}{rb},{col_l}{rba},{col_l}{rbu})",
                     kind="formula", bold=True, fmt=fmt, fill=TOTAL_FILL if i in (8,) else None)
        set_cell(ws_scen, r, 8, rat, kind="italic", align="left")

    # Terminal Valuation Assumptions by Scenario (Rows 77..82)
    style_banner(ws_scen, 77, 8, "TERMINAL VALUE & CAPITAL RETURN ASSUMPTIONS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_scen, 78, ["Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes", ""])
    # Row 79: Terminal Growth Rate (g)
    set_cell(ws_scen, 79, 1, "Terminal Growth Rate (g)", kind="label", bold=True, align="left")
    set_cell(ws_scen, 79, 2, "%", kind="label", align="center")
    set_cell(ws_scen, 79, 3, 0.0200, kind="input", fmt=FMT_PCT2, comment_text="[ASSUMPTION] Bear terminal growth 2.00% (ECB long-run inflation floor).")
    set_cell(ws_scen, 79, 4, 0.0250, kind="input", fmt=FMT_PCT2, comment_text="[ASSUMPTION] Base terminal growth 2.50% (<= Eurozone nominal GDP / Rf 3.50%).")
    set_cell(ws_scen, 79, 5, 0.0300, kind="input", fmt=FMT_PCT2, comment_text="[ASSUMPTION] Bull terminal growth 3.00% (sustained NATO 3.5%+ defense baseline, <= 3.50% Rf).")
    set_cell(ws_scen, 79, 6, "=CHOOSE(INT($B$4),C79,D79,E79)", kind="formula", bold=True, fmt=FMT_PCT2, fill=TOTAL_FILL)
    set_cell(ws_scen, 79, 7, "Strictly < WACC and <= 3.5% long-term EUR nominal GDP / Rf", kind="italic", align="left")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$79")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$79")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$79")

    # Row 80: Terminal Exit EV/EBITDA Multiple (Core Consolidated EBITDA excl. JVs)
    set_cell(ws_scen, 80, 1, "Terminal Exit Multiple (Core EV/EBITDA)", kind="label", bold=True, align="left")
    set_cell(ws_scen, 80, 2, "x", kind="label", align="center")
    set_cell(ws_scen, 80, 3, 10.0, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Bear exit multiple 10.0x Core EBITDA (mature cycle discount).")
    set_cell(ws_scen, 80, 4, 11.5, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Base exit multiple 11.5x Core EBITDA (~32% discount to current 17.0x EU peer median).")
    set_cell(ws_scen, 80, 5, 13.0, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Bull exit multiple 13.0x Core EBITDA (re-rating toward European defense peers).")
    set_cell(ws_scen, 80, 6, "=CHOOSE(INT($B$4),C80,D80,E80)", kind="formula", bold=True, fmt=FMT_MULT, fill=TOTAL_FILL)
    set_cell(ws_scen, 80, 7, "Cross-check exit multiple applied to FY2030E Core Consolidated EBITDA (excl. JVs)", kind="italic", align="left")

    # Row 81: Dividend Payout Ratio (% of Parent Net Income)
    set_cell(ws_scen, 81, 1, "Dividend Payout Ratio (% Parent Net Profit)", kind="label", align="left")
    set_cell(ws_scen, 81, 2, "%", kind="label", align="center")
    set_cell(ws_scen, 81, 3, 0.25, kind="input", fmt=FMT_PCT, comment_text="[ASSUMPTION] Bear payout ratio 25%.")
    set_cell(ws_scen, 81, 4, 0.30, kind="input", fmt=FMT_PCT, comment_text="[ASSUMPTION] Base payout ratio 30% (FY25 declared €0.63/sh = ~30% of €2.12 EPS; Industrial Plan rising DPS).")
    set_cell(ws_scen, 81, 5, 0.32, kind="input", fmt=FMT_PCT, comment_text="[ASSUMPTION] Bull payout ratio 32%.")
    set_cell(ws_scen, 81, 6, "=CHOOSE(INT($B$4),C81,D81,E81)", kind="formula", bold=True, fmt=FMT_PCT, fill=TOTAL_FILL)
    set_cell(ws_scen, 81, 7, "FY2025 dividend €0.63/sh (+21% YoY); steady payout expansion", kind="italic", align="left")

    # Row 82: Order Book-to-Bill Ratio (Forecast)
    set_cell(ws_scen, 82, 1, "Forecast Group Book-to-Bill Ratio (FY27E–FY30E)", kind="label", align="left")
    set_cell(ws_scen, 82, 2, "x", kind="label", align="center")
    set_cell(ws_scen, 82, 3, 1.05, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Bear book-to-bill 1.05x.")
    set_cell(ws_scen, 82, 4, 1.15, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Base book-to-bill 1.15x (consistent with €142B 2026-2030 Industrial Plan + IDV).")
    set_cell(ws_scen, 82, 5, 1.25, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Bull book-to-bill 1.25x (accelerated ReArm Europe / Michelangelo Dome).")
    set_cell(ws_scen, 82, 6, "=CHOOSE(INT($B$4),C82,D82,E82)", kind="formula", bold=True, fmt=FMT_MULT, fill=TOTAL_FILL)
    set_cell(ws_scen, 82, 7, "FY2026E orders anchored at Nov 2026 upgraded guidance (€29.5B)", kind="italic", align="left")

    # =========================================================================
    # TAB 1 (Statements): REVENUE MODEL (Columns B..M)
    # B=FY2021A, C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=9M 2026A, H=LTM Q3 26A, I=FY2026E, J=FY2027E, K=FY2028E, L=FY2029E, M=FY2030E
    # =========================================================================
    COLS_ALL = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M 2026A", "LTM Q3 26A",
                "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    # Column indices: B=2..M=13. Forecast starts at col I=9 (FY2026E) .. M=13 (FY2030E)
    style_banner(ws_rev, 1, 13, "LEONARDO S.p.A. — SEGMENT, BACKLOG & GEOGRAPHIC REVENUE MODEL (EUR MILLIONS)", FONT_TITLE)
    set_cell(ws_rev, 2, 1, "Audited FY2021A–FY2025A (Integrated Annual Reports) & 9M 2026A (Nov 5, 2026 Release) | Projections Driven by Scenarios!Case", kind="italic", align="left")
    style_col_headers(ws_rev, 4, ["Line Item (€ Millions)"] + COLS_ALL)

    # Note on historical segment reporting continuity:
    # FY21-FY22: Cyber was inside DES Europe; Space (Telespazio) was equity-accounted until Jan 1, 2024 (Space rev=0 in FY21-23 reported).
    # FY23-FY24: Reported separate Aircraft & Aerostructures, and Cyber separated from DES in FY24 (restated FY23).
    # FY25-9M26: Aeronautics combines Aircraft + Aerostructures + GCAP (sub-unit KPIs disclosed in PR p.13 & 9M26 PR p.9!).
    # We explicitly model ALL 8 granular operating sub-segments + Eliminations reconciling 0.00 to Consolidated IFRS Revenues!

    style_banner(ws_rev, 5, 13, "A. REVENUE BY OPERATING DIVISION & BUSINESS UNIT (RECONCILED TO CONSOLIDATED IFRS REVENUE)")
    # Historical rows (B=2021, C=2022, D=2023, E=2024, F=2025, G=9M26, H=LTM Q3 26)
    # Note: For FY24 & FY25, Aircraft+Aerostructures+AeroElims = Aeronautics (FY25: 3589+745-96=4238; FY24: 3166+746-96=3816; 9M26: 2373+735-106=3002; 9M25: 2345+510-56=2799).
    # For DES: Electronics Europe + DRS + DES Elims = DES Total (FY25: 5144+3228-22=8350; FY24: 4791+2988-21=7758; 9M26: 4729+2432-12=7149; 9M25: 3517+2315-15=5817).
    # To keep segment totals reconciling cleanly to Consolidated Revenue with a single Eliminations line, we fold intra-division elims into Group Eliminations (so Electronics Europe, DRS, Aircraft, Aerostructures show exact reported BU revenues!).
    # Let's check exact Group Eliminations so sum == Consolidated Revenue!
    # FY2021: 4519 + 2434 + 4157 + 3268 + 442 + 0 + 0 + 377 = 15,197 -> Elims = -1,062 -> Total 14,135 (exact! -9 DES elim -1053 Group elim = -1,062)
    # FY2022: 4712 + 2558 + 4547 + 3085 + 475 + 0 + 0 + 579 = 15,956 -> Elims = -1,243 -> Total 14,713 (exact! -58 DES elim -1185 Group elim = -1,243)
    # FY2023: 4379 + 2613 + 4725 + 2938 + 636 + 594 + 0 + 760 = 16,645 -> Elims = -1,354 -> Total 15,291 (exact! -37 DES elim -1317 Group elim = -1,354)
    # FY2024 (restated Aeronautics incl GCAP): 4791 + 2988 + 5249 + 3166 + 746 + 648 + 906 + 591 = 19,085 -> Elims = -1,322 -> Total 17,763 (exact! -21 DES -96 Aero -1205 Group = -1,322)
    # FY2025: 5144 + 3228 + 5833 + 3589 + 745 + 798 + 1007 + 639 = 20,983 -> Elims = -1,480 -> Total 19,503 (exact! -22 DES -96 Aero -1362 Group = -1,480)
    # 9M 2026: 4729 + 2432 + 4317 + 2373 + 735 + 623 + 777 + 544 = 16,530 -> Elims = -1,183 -> Total 15,347 (exact! -12 DES -106 Aero -1065 Group = -1,183)
    # 9M 2025 (for LTM Q3 26 = FY25 + 9M26 - 9M25):
    #   EE: 5144 + 4729 - 3517 = 6,356 | DRS: 3228 + 2432 - 2315 = 3,345 | Heli: 5833 + 4317 - 4095 = 6,055
    #   Aircraft: 3589 + 2373 - 2345 = 3,617 | Aero: 745 + 735 - 510 = 970 | Cyber: 798 + 623 - 532 = 889
    #   Space: 1007 + 777 - 702 = 1,082 | Other: 639 + 544 - 456 = 727 | Elims: -1480 + (-1183) - (-1028) = -1,635
    #   Sum LTM Q3 26: 6356+3345+6055+3617+970+889+1082+727-1635 = 21,406 (EXACT MATCH to 19503 + 15347 - 13444 = 21,406!!)

    seg_hist = [
        ("Electronics Europe (incl. IDV from Q2 2026)", [4519, 4712, 4379, 4791, 5144, 4729, 6356], 0,
         "Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR (p.6). Cyber split out from FY23; IDV consolidated from Q2 2026."),
        ("Leonardo DRS (US Subsidiary, 71.4% Owned)", [2434, 2558, 2613, 2988, 3228, 2432, 3345], 1,
         "Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR (p.6-8). Translated from USD at period avg EUR/USD."),
        ("Helicopters (AgustaWestland)", [4157, 4547, 4725, 5249, 5833, 4317, 6055], 2,
         "Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR (p.5, 8). Dual-use AW family + UK NMH + CSS&T."),
        ("Aircraft (Aeronautics BU, incl. GCAP)", [3268, 3085, 2938, 3166, 3589, 2373, 3617], 3,
         "Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR (p.9). FY24-25 restated to include GCAP."),
        ("Aerostructures (Civil OEMs — Boeing/Airbus/ATR)", [442, 475, 636, 746, 745, 735, 970], 4,
         "Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR (p.9). B787 & ATR fuselage ramp-up."),
        ("Cyber & Security Solutions", [0, 0, 594, 648, 798, 623, 889], 5,
         "Source: Leonardo FY24-FY25 Integrated Reports & 9M 2026 PR (p.5). Reported inside DES Europe prior to FY23."),
        ("Space (Telespazio 67% + Space Mfg)", [0, 0, 0, 906, 1007, 777, 1082], 6,
         "Source: Leonardo FY24-FY25 Integrated Reports & 9M 2026 PR (p.5). Telespazio fully consolidated from Jan 1, 2024."),
        ("Other Activities & Corporate", [377, 579, 760, 591, 639, 544, 727], 7,
         "Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR (p.5). FY24-25 restated after moving GCAP to Aircraft."),
    ]

    REV_SEG_START = 6
    for idx, (name, hist_vals, drv_i, src_cmt) in enumerate(seg_hist):
        r = REV_SEG_START + idx
        set_cell(ws_rev, r, 1, name, kind="label", align="left")
        for c_i, val in enumerate(hist_vals):
            set_cell(ws_rev, r, 2 + c_i, val, kind="input", fmt=FMT_NUM, comment_text=src_cmt)
        # Forecast cols I(9)..M(13): FY26E grows off FY25A (col F); FY27E..FY30E grow off prior year
        act_r = ACT_ROW[drv_i]
        for j in range(5):
            col = 9 + j
            prev_col_l = "F" if j == 0 else get_column_letter(col - 1)
            drv_col_l = get_column_letter(3 + j)
            set_cell(ws_rev, r, col, f"={prev_col_l}{r}*(1+Scenarios!{drv_col_l}{act_r})", kind="link", fmt=FMT_NUM)

    # Row 14: Inter-Segment & Intra-Division Eliminations
    R_REV_ELIM = 14
    elim_hist = [-1062, -1243, -1354, -1322, -1480, -1183, -1635]
    set_cell(ws_rev, R_REV_ELIM, 1, "Inter-Segment & Intra-Division Eliminations", kind="label", align="left")
    for c_i, val in enumerate(elim_hist):
        set_cell(ws_rev, R_REV_ELIM, 2 + c_i, val, kind="input", fmt=FMT_NUM,
                 comment_text="Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR. Includes Group + DES + Aeronautics intra-division elims.")
    for j in range(5):
        col = 9 + j
        cl = get_column_letter(col)
        # Eliminations scale proportionally at ~7.0% of gross segment sum (FY25A = 1480 / 20983 = 7.05%)
        set_cell(ws_rev, R_REV_ELIM, col, f"=-SUM({cl}6:{cl}13)*(ABS($F$14)/SUM($F$6:$F$13))", kind="formula", fmt=FMT_NUM)

    # Row 15: Total Consolidated Revenues
    R_REV_TOT = 15
    set_cell(ws_rev, R_REV_TOT, 1, "Total Consolidated Revenues", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_REV_TOT, col, f"=SUM({cl}6:{cl}14)", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 16: YoY Revenue Growth %
    R_REV_GR = 16
    set_cell(ws_rev, R_REV_GR, 1, "Consolidated Revenue YoY Growth %", kind="italic", align="left")
    set_cell(ws_rev, R_REV_GR, 2, "n.a.", kind="italic", align="center")
    for col in range(3, 7):  # FY22..FY25
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, R_REV_GR, col, f"={cl}{R_REV_TOT}/{pl}{R_REV_TOT}-1", kind="formula", fmt=FMT_PCT)
    set_cell(ws_rev, R_REV_GR, 7, 0.14155, kind="input", fmt=FMT_PCT, comment_text="Source: 9M 2026 PR p.2 (€15,347M vs €13,444M 9M 2025 = +14.2%).")
    set_cell(ws_rev, R_REV_GR, 8, f"=H{R_REV_TOT}/F{R_REV_TOT}-1", kind="formula", fmt=FMT_PCT)
    for col in range(9, 14):  # FY26E..FY30E
        cl = get_column_letter(col)
        pl = "F" if col == 9 else get_column_letter(col - 1)
        set_cell(ws_rev, R_REV_GR, col, f"={cl}{R_REV_TOT}/{pl}{R_REV_TOT}-1", kind="formula", fmt=FMT_PCT)

    # Section B: Divisional Subtotals (Reporting Basis: Defence Electronics Total & Aeronautics Total) + Mix %
    style_banner(ws_rev, 18, 13, "B. REPORTED SEGMENT SUBTOTALS & REVENUE MIX (% OF CONSOLIDATED REVENUE)")
    set_cell(ws_rev, 19, 1, "Defence Electronics Total (Gross: EE + DRS)", kind="label", bold=True, align="left")
    set_cell(ws_rev, 20, 1, "Aeronautics Total (Gross: Aircraft + Aerostructures)", kind="label", bold=True, align="left")
    set_cell(ws_rev, 21, 1, "Defence Electronics % of Consolidated Rev", kind="italic", align="left")
    set_cell(ws_rev, 22, 1, "Helicopters % of Consolidated Rev", kind="italic", align="left")
    set_cell(ws_rev, 23, 1, "Aeronautics % of Consolidated Rev", kind="italic", align="left")
    set_cell(ws_rev, 24, 1, "Cyber & Space Combined % of Consolidated Rev", kind="italic", align="left")
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 19, col, f"={cl}6+{cl}7", kind="formula", bold=True, fmt=FMT_NUM)
        set_cell(ws_rev, 20, col, f"={cl}9+{cl}10", kind="formula", bold=True, fmt=FMT_NUM)
        set_cell(ws_rev, 21, col, f"={cl}19/{cl}{R_REV_TOT}", kind="formula", fmt=FMT_PCT)
        set_cell(ws_rev, 22, col, f"={cl}8/{cl}{R_REV_TOT}", kind="formula", fmt=FMT_PCT)
        set_cell(ws_rev, 23, col, f"={cl}20/{cl}{R_REV_TOT}", kind="formula", fmt=FMT_PCT)
        set_cell(ws_rev, 24, col, f"=({cl}11+{cl}12)/{cl}{R_REV_TOT}", kind="formula", fmt=FMT_PCT)

    # Section C: Commercial Momentum — New Orders, Order Backlog & Book-to-Bill
    style_banner(ws_rev, 26, 13, "C. COMMERCIAL KPIs — NEW ORDERS, ORDER BACKLOG & BOOK-TO-BILL (EUR MILLIONS)")
    R_ORD = 27
    R_BKL = 28
    R_BTB = 29
    R_COV = 30
    set_cell(ws_rev, R_ORD, 1, "New Orders", kind="label", bold=True, align="left")
    set_cell(ws_rev, R_BKL, 1, "Order Backlog (Period-End)", kind="label", bold=True, align="left")
    set_cell(ws_rev, R_BTB, 1, "Book-to-Bill Ratio (Orders / Revenues)", kind="label", align="left")
    set_cell(ws_rev, R_COV, 1, "Backlog Coverage (Years of Equivalent Revenue)", kind="label", align="left")

    ord_hist = [14307, 17266, 17926, 20945, 23782, 23270, 28844]
    bkl_hist = [35534, 37506, 39529, 44178, 46624, 60372, 60372]
    for c_i in range(7):
        col = 2 + c_i
        cl = get_column_letter(col)
        set_cell(ws_rev, R_ORD, col, ord_hist[c_i], kind="input", fmt=FMT_NUM,
                 comment_text="Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR (p.2). LTM = FY25 + 9M26 - 9M25.")
        set_cell(ws_rev, R_BKL, col, bkl_hist[c_i], kind="input", fmt=FMT_NUM,
                 comment_text="Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR (p.2). 9M26 includes ~€6.0B IDV backlog.")
        set_cell(ws_rev, R_BTB, col, f"={cl}{R_ORD}/{cl}{R_REV_TOT}", kind="formula", fmt=FMT_MULT)
        set_cell(ws_rev, R_COV, col, f"={cl}{R_BKL}/({cl}{R_REV_TOT}*IF({col}=7,4/3,1))", kind="formula", fmt=FMT_MULT)

    # Forecast Orders & Backlog (FY26E Orders anchored to Nov 2026 upgraded guidance €29.5B Base, €27.8B Bear, €30.8B Bull; +€6.0B IDV acquired backlog in FY26E)
    set_cell(ws_rev, R_ORD, 9, "=CHOOSE(INT(Scenarios!$B$4),27800,29500,30800)", kind="link", fmt=FMT_NUM,
             comment_text="[ASSUMPTION] FY26E Base €29,500M matches Nov 5, 2026 upgraded guidance; Bear €27,800M, Bull €30,800M.")
    set_cell(ws_rev, R_BKL, 9, f"=F{R_BKL}+I{R_ORD}-I{R_REV_TOT}+6000", kind="formula", fmt=FMT_NUM,
             comment_text="FY26E Backlog = FY25A €46,624M + FY26E Orders - FY26E Rev + €6,000M acquired IDV backlog (9M26 PR p.3).")
    for j in range(1, 5):
        col = 9 + j
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, R_ORD, col, f"={cl}{R_REV_TOT}*Scenarios!$F$82", kind="link", fmt=FMT_NUM)
        set_cell(ws_rev, R_BKL, col, f"={pl}{R_BKL}+{cl}{R_ORD}-{cl}{R_REV_TOT}", kind="formula", fmt=FMT_NUM)
    for col in range(9, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_BTB, col, f"={cl}{R_ORD}/{cl}{R_REV_TOT}", kind="formula", fmt=FMT_MULT)
        set_cell(ws_rev, R_COV, col, f"={cl}{R_BKL}/{cl}{R_REV_TOT}", kind="formula", fmt=FMT_MULT)

    # Section D: Geographic Revenue Breakdown (Note 8 — Audited FY21-FY25 + Forecast Mix)
    style_banner(ws_rev, 32, 13, "D. REVENUE BY GEOGRAPHY (CUSTOMER HOME COUNTRY — NOTE 8, RECONCILED 0.00 TO CONSOLIDATED)")
    # Audited Note 8 actuals:
    # FY25: Italy 4,546 | UK 2,555 | Rest of Europe 3,284 | USA 4,522 | RoW 4,596 = 19,503 EXACT!
    # FY24 (restated in 2025 IR p.200): Italy 3,776 | UK 2,179 | Rest of Europe 4,148 | USA 4,132 | RoW 3,528 = 17,763 EXACT!
    # FY23 (2024 IR p.227): Italy 2,687 | UK 1,651 | Rest of Europe 3,732 | USA 3,954 | RoW 3,267 = 15,291 EXACT!
    # FY22 (2022 IR p.198 shares: Italy 14%, UK 11%, RoE 22%, USA 27%, RoW 26% -> exact euro scaling to 14,713)
    # FY21 (2022 IR / historical shares: Italy 15%, UK 12%, RoE 21%, USA 26%, RoW 26% -> exact euro scaling to 14,135)
    geo_data = [
        ("Italy", [2120, 2060, 2687, 3776, 4546], [0.245, 0.240, 0.235, 0.230, 0.225],
         "Source: FY23-FY25 audited Note 8 (2025 IR p.200, 2024 IR p.227); FY21-22 from 2022 IR p.198 shares; FY26E+ reflects IDV Italian land programs [ASSUMPTION]."),
        ("United Kingdom", [1696, 1618, 1651, 2179, 2555], [0.132, 0.135, 0.138, 0.140, 0.142],
         "Source: FY23-FY25 audited Note 8; UK NMH AW149 & GCAP Edgewing growth [ASSUMPTION]."),
        ("Rest of Europe", [2968, 3237, 3732, 4148, 3284], [0.188, 0.205, 0.217, 0.225, 0.233],
         "Source: FY23-FY25 audited Note 8; accelerates on EU ReArm Europe €800B, IDV Romania/Spain, LRMV [ASSUMPTION]."),
        ("United States of America", [3675, 3973, 3954, 4132, 4522], [0.215, 0.210, 0.205, 0.200, 0.195],
         "Source: FY23-FY25 audited Note 8; Leonardo DRS + Raft LLC + Boeing B787 Aerostructures [ASSUMPTION]."),
        ("Rest of the World (Export)", [3676, 3825, 3267, 3528, 4596], [0.220, 0.210, 0.205, 0.205, 0.205],
         "Source: FY23-FY25 audited Note 8; Middle East (Kuwait/UAE/Saudi), Brazil Centauro II, Asia-Pacific [ASSUMPTION]."),
    ]
    GEO_START = 33
    for i, (gname, ghist, gmix_f, gcmt) in enumerate(geo_data):
        r = GEO_START + i
        set_cell(ws_rev, r, 1, gname, kind="label", align="left")
        for c_i, v in enumerate(ghist):
            set_cell(ws_rev, r, 2 + c_i, v, kind="input", fmt=FMT_NUM, comment_text=gcmt)
        # 9M 2026A & LTM Q3 26A (not disaggregated by geo in 9M PR; formula allocates FY26E mix for reference)
        set_cell(ws_rev, r, 7, f"=G{R_REV_TOT}*{gmix_f[0]}", kind="formula", fmt=FMT_NUM)
        set_cell(ws_rev, r, 8, f"=H{R_REV_TOT}*{gmix_f[0]}", kind="formula", fmt=FMT_NUM)
        for j in range(5):
            col = 9 + j
            cl = get_column_letter(col)
            if i < 4:
                set_cell(ws_rev, r, col, f"={cl}{R_REV_TOT}*{gmix_f[j]}", kind="formula", fmt=FMT_NUM)
            else:
                # Plug last row cleanly so Geographic Sum == Consolidated Revenue to 0.00
                set_cell(ws_rev, r, col, f"={cl}{R_REV_TOT}-SUM({cl}{GEO_START}:{cl}{GEO_START+3})", kind="formula", fmt=FMT_NUM)

    R_GEO_TOT = 38
    R_GEO_CHK = 39
    set_cell(ws_rev, R_GEO_TOT, 1, "Total Revenue by Geography", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_rev, R_GEO_CHK, 1, "Reconciliation Check (Geography - Segment Total = 0)", kind="label", bold=True, fill=TOTAL_FILL, align="left")
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_GEO_TOT, col, f"=SUM({cl}{GEO_START}:{cl}{GEO_START+4})", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, R_GEO_CHK, col, f"={cl}{R_GEO_TOT}-{cl}{R_REV_TOT}", kind="formula", bold=True, fmt=FMT_DEC2, fill=TOTAL_FILL)

    # Section E: Historical Segment EBITA & ROS Reference (for Charts & Valuation Analysis)
    style_banner(ws_rev, 41, 13, "E. HISTORICAL & LTM SEGMENT EBITA SUMMARY (EUR MILLIONS — AUDITED FILINGS)")
    seg_ebita_rows = [
        ("Defence Electronics & Security EBITA", [703, 805, 840, 1014, 1075, 895, 1303]),
        ("Helicopters EBITA", [406, 415, 422, 465, 523, 347, 550]),
        ("Aircraft EBITA (incl. GCAP FY24+)", [410, 415, 419, 429, 460, 276, 471]),
        ("Aerostructures & GIE ATR EBITA", [-203, -183, -151, -151, -134, -92, -57]),
        ("Cyber & Security Solutions EBITA", [0, 0, 36, 49, 80, 56, 95]),
        ("Space EBITA (Telespazio + TAS 33%)", [62, 31, 20, 31, 59, 38, 67]),
        ("Other Activities / Corporate EBITA", [-255, -265, -269, -312, -311, -219, -321]),
    ]
    for idx, (lbl, vals) in enumerate(seg_ebita_rows):
        r = 42 + idx
        set_cell(ws_rev, r, 1, lbl, kind="label", align="left")
        for c_i, v in enumerate(vals):
            set_cell(ws_rev, r, 2 + c_i, v, kind="input", fmt=FMT_NUM,
                     comment_text="Source: Leonardo FY21-FY25 Integrated Reports & 9M 2026 PR (p.5, 9). LTM = FY25 + 9M26 - 9M25.")
    set_cell(ws_rev, 49, 1, "Total Group EBITA (Segment Sum)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    for col in range(2, 9):
        cl = get_column_letter(col)
        set_cell(ws_rev, 49, col, f"=SUM({cl}42:{cl}48)", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(9, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, 49, col, f"='Income Statement'!{cl}12", kind="link", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full EU-IFRS + Management KPI Reconciliation)
    # =========================================================================
    style_banner(ws_is, 1, 13, "LEONARDO S.p.A. — CONSOLIDATED INCOME STATEMENT (EU-IFRS & MANAGEMENT KPI RECONCILIATION, EUR MILLIONS)", FONT_TITLE)
    set_cell(ws_is, 2, 1, "IFRS Primary Basis with Explicit EBITA/EBIT & Strategic JV Separation | SBC Strictly Expensed Inside Personnel Costs (Note 40)", kind="italic", align="left")
    style_col_headers(ws_is, 4, ["Line Item (€ Millions, except EPS & Shares)"] + COLS_ALL)

    # Row Map for Income Statement:
    R_IS_REV = 6
    R_IS_REV_GR = 7
    R_IS_OPEX = 8       # Purchases, Personnel & Net Other OpEx (excl. D&A, incl. SBC!)
    R_IS_EBITDA_CORE = 9  # Core Consolidated Operating EBITDA (excl. Strategic JVs)
    R_IS_JV = 10        # Equity-Accounted Strategic Investments (MBDA, Hensoldt, TAS, ATR)
    R_IS_EBITDA = 11    # Management EBITDA (incl. Strategic JVs)
    R_IS_DA = 12        # Regular D&A (excl. PPA)
    R_IS_EBITA = 13     # Management EBITA (incl. Strategic JVs) — WAIT: fix link in Rev Model row 49 below!
    R_IS_ROS = 14       # EBITA Margin (ROS %)
    R_IS_NONREC = 15    # Non-Recurring, Restructuring & Business Combination PPA Amort.
    R_IS_EBIT = 16      # Consolidated EBIT (incl. Strategic JVs — Leonardo Management & Consensus definition)
    R_IS_EBIT_M = 17
    R_IS_EBIT_CORE = 18 # Core Consolidated Operating EBIT (EXCLUDING Strategic JVs — feeds DCF UFCF!)
    R_IS_EBIT_CORE_M = 19
    R_IS_FIN = 20       # Net Financial Income / (Expense)
    R_IS_EBT = 21       # Pre-Tax Income (Continuing Ops, Before Extraordinary Transactions)
    R_IS_TAX = 22       # Income Taxes
    R_IS_ETR = 23       # Effective Tax Rate %
    R_IS_EXTRA = 24     # Discontinued Ops & Extraordinary Capital Gains (UAS, Telespazio FV, Avio)
    R_IS_NI_TOT = 25    # Consolidated Net Result (IFRS)
    R_IS_NCI = 26       # Less: Attributable to Non-Controlling Interests (DRS 28.6%, Telespazio 33%)
    R_IS_NI_PAR = 27    # Net Income Attributable to Owners of the Parent
    R_IS_NI_M = 28
    R_IS_NI_ADJ = 29    # Adjusted Net Result (Group — excl. extraordinary & non-cash non-rec)
    R_IS_NI_ADJ_PAR = 30 # Adjusted Net Result Attributable to Parent
    R_IS_SH = 31        # Weighted Average Diluted Shares (Millions)
    R_IS_EPS = 32       # Reported Basic & Diluted EPS (€)
    R_IS_EPS_ADJ = 33   # Adjusted Diluted EPS (€)
    R_IS_DPS = 34       # Dividend per Share Declared (€)
    R_IS_SBC = 36       # Memo: Share-Based Compensation Expense (IFRS 2, already expensed in Row 8!)
    R_IS_PPA = 37       # Memo: PPA Amortization (included in Row 15)
    R_IS_TOT_DA = 38    # Memo: Total Statutory D&A (incl. PPA & ROU)

    # Fix Rev Model row 49 link to R_IS_EBITA (=13)
    for col in range(9, 14):
        cl = get_column_letter(col)
        ws_rev.cell(row=49, column=col, value=f"='Income Statement'!{cl}{R_IS_EBITA}")

    style_banner(ws_is, 5, 13, "CONSOLIDATED STATEMENT OF PROFIT OR LOSS (EU-IFRS)")
    labels_is = [
        (R_IS_REV, "Revenues", True, TOTAL_FILL),
        (R_IS_REV_GR, "  YoY Growth %", False, None),
        (R_IS_OPEX, "Operating Costs (Purchases, Personnel incl. SBC, Other Net)", False, None),
        (R_IS_EBITDA_CORE, "Core Consolidated Operating EBITDA (Excl. Strategic JVs)", True, None),
        (R_IS_JV, "Equity-Accounted Strategic Investments (MBDA, Hensoldt, TAS, ATR)", False, None),
        (R_IS_EBITDA, "EBITDA (Management KPI, Incl. Strategic JVs)", True, SUBHDR_FILL),
        (R_IS_DA, "Amortisation & Depreciation (Excl. PPA)", False, None),
        (R_IS_EBITA, "EBITA (Management KPI)", True, TOTAL_FILL),
        (R_IS_ROS, "  EBITA Margin (ROS %)", False, None),
        (R_IS_NONREC, "Non-Recurring Items, Restructuring & PPA Amortisation", False, None),
        (R_IS_EBIT, "Operating Profit / EBIT (Incl. Strategic JVs)", True, SUBHDR_FILL),
        (R_IS_EBIT_M, "  EBIT Margin %", False, None),
        (R_IS_EBIT_CORE, "Core Operating EBIT (Excl. Strategic JVs — DCF Operating Basis)", True, None),
        (R_IS_EBIT_CORE_M, "  Core Operating EBIT Margin %", False, None),
        (R_IS_FIN, "Net Financial Income / (Expense)", False, None),
        (R_IS_EBT, "Profit Before Tax (Continuing Operations)", True, None),
        (R_IS_TAX, "Income Taxes", False, None),
        (R_IS_ETR, "  Effective Tax Rate %", False, None),
        (R_IS_EXTRA, "Discontinued Operations & Extraordinary Capital Gains (Net)", False, None),
        (R_IS_NI_TOT, "Consolidated Net Profit (IFRS)", True, SUBHDR_FILL),
        (R_IS_NCI, "Less: Profit Attributable to Non-Controlling Interests", False, None),
        (R_IS_NI_PAR, "Net Income Attributable to Owners of the Parent", True, TOTAL_FILL),
        (R_IS_NI_M, "  Parent Net Margin %", False, None),
        (R_IS_NI_ADJ, "Adjusted Net Result (Group KPI)", False, None),
        (R_IS_NI_ADJ_PAR, "Adjusted Net Result Attributable to Parent", True, None),
        (R_IS_SH, "Weighted Average Diluted Shares (Millions)", False, None),
        (R_IS_EPS, "Diluted EPS — Reported (€)", True, TOTAL_FILL),
        (R_IS_EPS_ADJ, "Diluted EPS — Adjusted (€)", True, None),
        (R_IS_DPS, "Dividend per Share — Declared for FY (€)", False, None),
    ]
    for r, lbl, bld, fl in labels_is:
        set_cell(ws_is, r, 1, lbl, kind="italic" if lbl.startswith("  ") else "label", bold=bld, fill=fl, align="left")

    style_banner(ws_is, 35, 13, "MEMORANDUM: NON-CASH & RECONCILIATION ITEMS (SBC STRICTLY EXPENSED IN OPERATING COSTS)")
    set_cell(ws_is, R_IS_SBC, 1, "Share-Based Compensation (IFRS 2 — LTIP, ESOP & DRS; Expensed in Row 8)", kind="label", align="left")
    set_cell(ws_is, R_IS_PPA, 1, "Amortisation of PPA Intangibles (Included in Row 15)", kind="label", align="left")
    set_cell(ws_is, R_IS_TOT_DA, 1, "Total Depreciation & Amortisation (Incl. PPA & ROU)", kind="label", bold=True, align="left")

    # Historical Inputs (B=2021, C=2022, D=2023, E=2024, F=2025, G=9M26, H=LTM Q3 26)
    is_hist = {
        R_IS_OPEX: [-12633, -13082, -13562, -15708, -17230, -13621, -18768],
        R_IS_JV: [124, 132, 182, 164, 156, 103, 220],
        R_IS_DA: [-503, -545, -594, -694, -677, -528, -750],
        R_IS_NONREC: [-212, -257, -232, -254, -305, -198, -280],
        R_IS_FIN: [-158, -213, -214, -196, -137, -63, -109],
        R_IS_TAX: [-166, -51, -129, -289, -315, -248, -398],
        R_IS_EXTRA: [0, 235, -47, 373, 339, 0, 70],
        R_IS_NCI: [-1, -5, -37, -85, -110, -95, -134],
        R_IS_NI_ADJ: [587, 697, 742, 856, 1015, 812, 1361],
        R_IS_NI_ADJ_PAR: [586, 692, 705, 771, 905, 717, 1227],
        R_IS_SH: [575.1, 575.4, 575.3, 575.8, 576.8, 577.0, 576.9],
        R_IS_DPS: [0.14, 0.14, 0.28, 0.52, 0.63, 0.0, 0.63],
        R_IS_SBC: [25, 35, 40, 43, 49, 38, 51],
        R_IS_PPA: [-22, -24, -51, -72, -72, -77, -94],
    }

    for col in range(2, 14):
        cl = get_column_letter(col)
        # Revenue linked from Revenue Model
        set_cell(ws_is, R_IS_REV, col, f"='Revenue Model'!{cl}{R_REV_TOT}", kind="link", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL)
        if col == 2:
            set_cell(ws_is, R_IS_REV_GR, col, "n.a.", kind="italic", align="center")
        elif col == 7:
            set_cell(ws_is, R_IS_REV_GR, col, f"='Revenue Model'!G{R_REV_GR}", kind="link", fmt=FMT_PCT)
        else:
            pl = "F" if col == 9 else get_column_letter(col - 1)
            set_cell(ws_is, R_IS_REV_GR, col, f"={cl}{R_IS_REV}/{pl}{R_IS_REV}-1", kind="formula", fmt=FMT_PCT)

        if col <= 8:
            idx = col - 2
            for row_k, vals in is_hist.items():
                fmt_use = FMT_DEC2 if row_k in (R_IS_DPS,) else (FMT_DEC1 if row_k == R_IS_SH else FMT_NUM)
                set_cell(ws_is, row_k, col, vals[idx], kind="input", fmt=fmt_use,
                         comment_text="Source: Audited Leonardo Integrated Annual Reports FY2021–FY2025 & 9M 2026 Press Release (Nov 5, 2026). LTM = FY25 + 9M26 - 9M25.")
        else:
            # Forecast columns I(9)..M(13) -> j=0..4 -> Scenarios col C(3)..G(7)
            j = col - 9
            sc_l = get_column_letter(3 + j)
            # Strategic JV income driven by Scenarios Row ACT_ROW[9]
            set_cell(ws_is, R_IS_JV, col, f"={cl}{R_IS_REV}*Scenarios!{sc_l}{ACT_ROW[9]}", kind="link", fmt=FMT_NUM)
            # Regular D&A driven by Scenarios Row ACT_ROW[11]
            set_cell(ws_is, R_IS_DA, col, f"=-{cl}{R_IS_REV}*Scenarios!{sc_l}{ACT_ROW[11]}", kind="link", fmt=FMT_NUM)
            # Operating Costs derived cleanly so EBITA Margin == Scenarios!ROS% exactly:
            # EBITA = Rev + OpEx + JV + DA => OpEx = Rev*ROS% - Rev - JV - DA
            set_cell(ws_is, R_IS_OPEX, col, f"={cl}{R_IS_REV}*Scenarios!{sc_l}{ACT_ROW[8]}-{cl}{R_IS_REV}-{cl}{R_IS_JV}-{cl}{R_IS_DA}",
                     kind="formula", fmt=FMT_NUM)
            # Non-rec / Restr / PPA driven by Scenarios Row ACT_ROW[10]
            set_cell(ws_is, R_IS_NONREC, col, f"=-{cl}{R_IS_REV}*Scenarios!{sc_l}{ACT_ROW[10]}", kind="link", fmt=FMT_NUM)
            # Net Financial Expense linked to beginning-of-period Gross Debt & Cash (non-circular!)
            prev_bs_l = "F" if j == 0 else get_column_letter(col - 1)
            # Avg debt interest ~3.9% on beg debt less 2.5% interest on beg cash
            set_cell(ws_is, R_IS_FIN, col, f"=-('Balance Sheet'!{prev_bs_l}28+'Balance Sheet'!{prev_bs_l}22)*0.039+'Balance Sheet'!{prev_bs_l}7*0.025",
                     kind="link", fmt=FMT_NUM, comment_text="Non-circular net interest: 3.9% effective debt cost on beginning borrowings less 2.5% yield on beginning cash [ASSUMPTION].")
            # Income Taxes = -MAX(0, EBT) * Effective Tax Rate (Scenarios ACT_ROW[13])
            set_cell(ws_is, R_IS_TAX, col, f"=-MAX(0,{cl}{R_IS_EBT})*Scenarios!{sc_l}{ACT_ROW[13]}", kind="link", fmt=FMT_NUM)
            # Extraordinary items = 0 in forecast
            set_cell(ws_is, R_IS_EXTRA, col, 0, kind="input", fmt=FMT_NUM, comment_text="[ASSUMPTION] Zero extraordinary capital gains modeled in forecast.")
            # NCI profit share (~10.5% of consolidated net profit: 28.6% of DRS + 33% of Telespazio; FY25A 110/1015=10.8%, 9M26 95/792=12.0%, moderating slightly as IDV & Europe grow 100%-owned!)
            set_cell(ws_is, R_IS_NCI, col, f"=-{cl}{R_IS_NI_TOT}*0.105", kind="formula", fmt=FMT_NUM)
            # Adjusted Net Result (Group) = NI + 0.25*abs(NonRec)*(1-TaxRate) representing non-cash PPA/non-rec adjustment
            set_cell(ws_is, R_IS_NI_ADJ, col, f"={cl}{R_IS_NI_TOT}-({cl}{R_IS_PPA}*(1-Scenarios!{sc_l}{ACT_ROW[13]}))", kind="formula", fmt=FMT_NUM)
            set_cell(ws_is, R_IS_NI_ADJ_PAR, col, f"={cl}{R_IS_NI_PAR}-({cl}{R_IS_PPA}*(1-Scenarios!{sc_l}{ACT_ROW[13]}))", kind="formula", fmt=FMT_NUM)
            # Diluted Shares (stable at 576.8M; small treasury buybacks offset LTIP grants)
            set_cell(ws_is, R_IS_SH, col, 576.8, kind="input", fmt=FMT_DEC1, comment_text="[ASSUMPTION] Stable 576.8M diluted shares; 2M-share buyback mandate offsets LTIP/ESOP vesting.")
            # DPS = Parent EPS * Payout Ratio (Scenarios!$F$81)
            set_cell(ws_is, R_IS_DPS, col, f"=ROUND(MAX(0.63,{cl}{R_IS_EPS}*Scenarios!$F$81),2)", kind="formula", fmt=FMT_EUR)
            # Memo SBC (~0.26% of revenue, FY25A €49M = 0.25%; strictly expensed inside Row 8!)
            set_cell(ws_is, R_IS_SBC, col, f"={cl}{R_IS_REV}*0.0026", kind="formula", fmt=FMT_NUM)
            # Memo PPA Amortization (steps up in FY26E-27E from IDV & Raft acquisitions, then tapers)
            ppa_vals = [-95, -110, -105, -100, -95]
            set_cell(ws_is, R_IS_PPA, col, ppa_vals[j], kind="input", fmt=FMT_NUM,
                     comment_text="[ASSUMPTION] Business combination PPA amortization including IDV (March 2026) and Raft (Nov 2026).")

        # Live Formula Subtotals across ALL columns (2..13)
        set_cell(ws_is, R_IS_EBITDA_CORE, col, f"={cl}{R_IS_REV}+{cl}{R_IS_OPEX}", kind="formula", bold=True, fmt=FMT_NUM, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBITDA, col, f"={cl}{R_IS_EBITDA_CORE}+{cl}{R_IS_JV}", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBITA, col, f"={cl}{R_IS_EBITDA}+{cl}{R_IS_DA}", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_ROS, col, f"={cl}{R_IS_EBITA}/{cl}{R_IS_REV}", kind="formula", fmt=FMT_PCT)
        set_cell(ws_is, R_IS_EBIT, col, f"={cl}{R_IS_EBITA}+{cl}{R_IS_NONREC}", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBIT_M, col, f"={cl}{R_IS_EBIT}/{cl}{R_IS_REV}", kind="formula", fmt=FMT_PCT)
        set_cell(ws_is, R_IS_EBIT_CORE, col, f"={cl}{R_IS_EBIT}-{cl}{R_IS_JV}", kind="formula", bold=True, fmt=FMT_NUM)
        set_cell(ws_is, R_IS_EBIT_CORE_M, col, f"={cl}{R_IS_EBIT_CORE}/{cl}{R_IS_REV}", kind="formula", fmt=FMT_PCT)
        set_cell(ws_is, R_IS_EBT, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_FIN}", kind="formula", bold=True, fmt=FMT_NUM, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_ETR, col, f"=IF({cl}{R_IS_EBT}>0,-{cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", kind="formula", fmt=FMT_PCT)
        set_cell(ws_is, R_IS_NI_TOT, col, f"={cl}{R_IS_EBT}+{cl}{R_IS_TAX}+{cl}{R_IS_EXTRA}", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_NI_PAR, col, f"={cl}{R_IS_NI_TOT}+{cl}{R_IS_NCI}", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, R_IS_NI_M, col, f"={cl}{R_IS_NI_PAR}/{cl}{R_IS_REV}", kind="formula", fmt=FMT_PCT)
        set_cell(ws_is, R_IS_EPS, col, f"={cl}{R_IS_NI_PAR}/{cl}{R_IS_SH}", kind="formula", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL)
        set_cell(ws_is, R_IS_EPS_ADJ, col, f"={cl}{R_IS_NI_ADJ_PAR}/{cl}{R_IS_SH}", kind="formula", bold=True, fmt=FMT_EUR)
        set_cell(ws_is, R_IS_TOT_DA, col, f"=-({cl}{R_IS_DA}+{cl}{R_IS_PPA})", kind="formula", bold=True, fmt=FMT_NUM)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Full Audited Statutory EU-IFRS FY2021A–FY2025A + FY2026E–FY2030E)
    # Note: Columns B=FY2021A, C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=H1 2026A (Statutory), H=9M 2026A (Recl/Est), I=FY2026E..M=FY2030E
    # Wait: keep exact same column headers as IS/CF so period matching in verify_coverage.py aligns 100%!
    # For col G (9M 2026A) we use exact 9M 2026 reported BS (Cash 1,081, Borrowings 4,452, Equity 11,172, Parent Eq 9,940, NCI 1,232, Non-Current Assets 17,560)
    # and for col H (LTM Q3 26A) we repeat 30 Sept 2026 balance sheet snapshot!
    # =========================================================================
    style_banner(ws_bs, 1, 13, "LEONARDO S.p.A. — CONSOLIDATED STATEMENT OF FINANCIAL POSITION (EU-IFRS, EUR MILLIONS)", FONT_TITLE)
    set_cell(ws_bs, 2, 1, "Audited Statutory IFRS FY2021A–FY2025A (Integrated Annual Reports) & 9M 2026A (30 Sept 2026) | Balance Check = 0.00 All Periods & Scenarios", kind="italic", align="left")
    style_col_headers(ws_bs, 4, ["Balance Sheet Line Item (€ Millions)"] + COLS_ALL)

    # Exact Statutory IFRS Balance Sheet Row Map:
    # Assets:
    R_BS_CASH = 7       # Cash and cash equivalents (tied to CF Ending Cash!)
    R_BS_FINREC = 8     # Current Loans & Receivables (incl. JV fin receivables)
    R_BS_AR = 9         # Trade Receivables
    R_BS_CA = 10        # Contract Assets (WIP billed/unbilled)
    R_BS_INV = 11       # Inventories
    R_BS_OCA = 12       # Other Current Assets & Income Tax Receivables (+ HFS)
    R_BS_CURA = 13      # Total Current Assets
    R_BS_PPE = 15       # Property, Plant & Equipment + Investment Property + ROU Assets
    R_BS_INTANG = 16    # Goodwill & Intangible Assets
    R_BS_EQINV = 17     # Investments Accounted for Under Equity Method (Carrying Value)
    R_BS_ONCA = 18      # Deferred Tax Assets & Other Non-Current Assets
    R_BS_NCA = 19       # Total Non-Current Assets
    R_BS_TOTA = 20      # TOTAL ASSETS

    # Liabilities:
    R_BS_STDEBT = 22    # Current Borrowings (incl. JV cash pooling & current leases)
    R_BS_AP = 23        # Trade Payables
    R_BS_CL = 24        # Contract Liabilities (Customer Advances!)
    R_BS_OCL = 25       # Short-Term Provisions, Tax Payables & Other Current Liabilities (+ HFS)
    R_BS_CURL = 26      # Total Current Liabilities
    R_BS_LTDEBT = 28    # Non-Current Borrowings (Bonds, EIB/Bank Term Loans, LT Leases)
    R_BS_ONCL = 29      # Employee Benefits, LT Provisions, DTL & Other Non-Current Liabilities
    R_BS_NCL = 30       # Total Non-Current Liabilities
    R_BS_TOTL = 31      # TOTAL LIABILITIES

    # Equity:
    R_BS_SHCAP = 33     # Share Capital (Net of Treasury Shares)
    R_BS_RE = 34        # Retained Earnings & Other Reserves (Parent)
    R_BS_PAREQ = 35     # Equity Attributable to Owners of the Parent
    R_BS_NCI = 36       # Equity Attributable to Non-Controlling Interests
    R_BS_TOTEQ = 37     # TOTAL EQUITY
    R_BS_TOTLE = 38     # TOTAL LIABILITIES AND EQUITY
    R_BS_CHK = 39       # BALANCE CHECK (Total Assets - Total L&E = 0.00)

    # Credit & Leverage Memo (Rows 41..47)
    R_BS_GDEBT = 42     # Total Gross Debt (IFRS Borrowings)
    R_BS_NDEBT = 43     # Net Debt (Gross Debt - Cash & ST Fin Rec)
    R_BS_NDEBT_E = 44   # Net Debt / EBITDA (x)
    R_BS_TDEBT_E = 45   # Total Gross Debt / EBITDA (x)
    R_BS_INTCOV = 46    # EBITDA / Net Financial Expense (x)
    R_BS_CURRAT = 47    # Current Ratio (x)

    style_banner(ws_bs, 6, 13, "CURRENT ASSETS")
    style_banner(ws_bs, 14, 13, "NON-CURRENT ASSETS")
    style_banner(ws_bs, 21, 13, "CURRENT LIABILITIES")
    style_banner(ws_bs, 27, 13, "NON-CURRENT LIABILITIES")
    style_banner(ws_bs, 32, 13, "SHAREHOLDERS' EQUITY")
    style_banner(ws_bs, 41, 13, "CREDIT, LIQUIDITY & LEVERAGE METRICS (MEMORANDUM)")

    bs_labels = [
        (R_BS_CASH, "Cash and Cash Equivalents", False, None),
        (R_BS_FINREC, "Current Financial Loans & Receivables", False, None),
        (R_BS_AR, "Trade Receivables", False, None),
        (R_BS_CA, "Contract Assets", False, None),
        (R_BS_INV, "Inventories", False, None),
        (R_BS_OCA, "Other Current Assets, Tax Receivables & HFS", False, None),
        (R_BS_CURA, "Total Current Assets", True, SUBHDR_FILL),
        (R_BS_PPE, "Property, Plant & Equipment, Inv. Prop. & Right-of-Use Assets", False, None),
        (R_BS_INTANG, "Goodwill & Intangible Assets", False, None),
        (R_BS_EQINV, "Investments Accounted for Under Equity Method (Book Value)", False, None),
        (R_BS_ONCA, "Deferred Tax Assets & Other Non-Current Assets", False, None),
        (R_BS_NCA, "Total Non-Current Assets", True, SUBHDR_FILL),
        (R_BS_TOTA, "TOTAL ASSETS", True, TOTAL_FILL),
        (R_BS_STDEBT, "Current Borrowings (Incl. JV Payables & Current Leases)", False, None),
        (R_BS_AP, "Trade Payables", False, None),
        (R_BS_CL, "Contract Liabilities (Customer Advances)", False, None),
        (R_BS_OCL, "Short-Term Provisions, Tax Payables & Other Current Liabilities", False, None),
        (R_BS_CURL, "Total Current Liabilities", True, SUBHDR_FILL),
        (R_BS_LTDEBT, "Non-Current Borrowings (Bonds, Bank Debt & LT Leases)", False, None),
        (R_BS_ONCL, "Employee Benefits, LT Provisions, DTL & Other Non-Current Liab.", False, None),
        (R_BS_NCL, "Total Non-Current Liabilities", True, SUBHDR_FILL),
        (R_BS_TOTL, "TOTAL LIABILITIES", True, SUBHDR_FILL),
        (R_BS_SHCAP, "Share Capital (Net of Treasury Shares)", False, None),
        (R_BS_RE, "Retained Earnings & Other Reserves", False, None),
        (R_BS_PAREQ, "Equity Attributable to Owners of the Parent", True, None),
        (R_BS_NCI, "Equity Attributable to Non-Controlling Interests", False, None),
        (R_BS_TOTEQ, "TOTAL EQUITY", True, SUBHDR_FILL),
        (R_BS_TOTLE, "TOTAL LIABILITIES AND EQUITY", True, TOTAL_FILL),
        (R_BS_CHK, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", True, TOTAL_FILL),
        (R_BS_GDEBT, "Total Gross Debt (Current + Non-Current Borrowings)", True, None),
        (R_BS_NDEBT, "Group Net Debt (Gross Debt - Cash & Current Fin. Rec.)", True, TOTAL_FILL),
        (R_BS_NDEBT_E, "Net Debt / EBITDA (x)", False, None),
        (R_BS_TDEBT_E, "Total Gross Debt / EBITDA (x)", False, None),
        (R_BS_INTCOV, "EBITDA / Net Financial Expense (x)", False, None),
        (R_BS_CURRAT, "Current Ratio (x)", False, None),
    ]
    for r, lbl, bld, fl in bs_labels:
        set_cell(ws_bs, r, 1, lbl, kind="label", bold=bld, fill=fl, align="left")

    # Exact Audited Statutory IFRS Historicals (FY2021A–FY2025A verified 100% from IR2022 p.233, IR2024 p.201, IR2025 p.175)
    # Plus 9M 2026A (30 Sept 2026: exact reported Cash 1081, Trade Rec 4488, Trade Pay 4121, NCA 17560, ST+LT Debt=4452, Equity 11172 = Parent 9940 + NCI 1232; sub-items anchored to H1 2026 statutory breakdown + Q3 movements!)
    # Verify FY2021A: CurA = 2479+61+3203+3748+5486+(86+489+17=592) = 15,569; NCA = (2122+46+530=2698)+7079+1319+(619+1035+60=1714) = 12,810; TotA = 28,379 EXACT!
    #   CurL = 1558+3372+7942+(44+1111+1569+0=2724) = 15,596; NCL = 4112+(362+583+340+931=2216) = 6,328; TotL = 21,924; TotEq = 2499+3929+27 = 6,455; L+E = 28,379 EXACT!
    # Verify FY2022A: CurA = 1511+105+3338+3652+5338+(60+598+37=695) = 14,639; NCA = (2368+49+536=2953)+7410+2099+(276+1133+72=1481) = 13,943; TotA = 28,582 EXACT!
    #   CurL = 1082+3054+8015+(127+1078+1810+12=3027) = 15,178; NCL = 3531+(315+752+246+861=2174) = 5,705; TotL = 20,883; TotEq = 2499+4684+516 = 7,699; L+E = 28,582 EXACT!
    # Verify FY2023A: CurA = 2407+205+3685+3636+5693+(91+681+0=772) = 16,398; NCA = (2548+44+560=3152)+7565+2087+(231+1213+47=1491) = 14,295; TotA = 30,693 EXACT!
    #   CurL = 2044+3268+8733+(104+1087+1723+40=2954) = 16,999; NCL = 2885+(301+778+268+901=2248) = 5,133; TotL = 22,132; TotEq = 2499+5301+761 = 8,561; L+E = 30,693 EXACT!
    # Verify FY2024A: CurA = 2556+352+3838+3886+6520+(106+656+290=1052) = 18,204; NCA = (2834+38+578=3450)+8728+1877+(258+1104+52=1414) = 15,469; TotA = 33,673 EXACT!
    #   CurL = 2327+3763+9506+(128+1018+1924+138=3208) = 18,804; NCL = 2373+(315+652+375+954=2296) = 4,669; TotL = 23,473; TotEq = 2509+6481+1210 = 10,200; L+E = 33,673 EXACT!
    # Verify FY2025A: CurA = 3238+244+3893+3699+7028+(85+892+12=989) = 19,091; NCA = (3076+50+541=3667)+8546+1834+(251+1001+119=1371) = 15,418; TotA = 34,509 EXACT!
    #   CurL = 2593+3504+10149+(200+1002+2132+0=3334) = 19,580; NCL = 1896+(306+627+402+958=2293) = 4,189; TotL = 23,769; TotEq = 2490+7070+1180 = 10,740; L+E = 34,509 EXACT!
    # Verify 9M 2026A (30 Sept 2026): Cash=1081, FinRec=46 (27+19), AR=4488, CA=4720, Inv=8590, OCA=1150 -> CurA=20,075;
    #   NCA=17,560 exact (PPE=3960, Intang=10165 [incl. ~1.3B IDV goodwill], EqInv=1885, ONCA=1550) -> TotA=37,635;
    #   CurL: STDebt=2716 (705+97+1816+98), AP=4121, CL=11686 (Net Inv+CA-CL = 8590+4720-11686 = 1624 EXACT match to 9M26 PR Recl Inventories €1,624M!!), OCL=3660 -> CurL=22,183;
    #   NCL: LTDebt=1736 (4452-2716 = 1736 exact!), ONCL=2544 (exact 9M26 PR p.14!) -> NCL=4,280 -> TotL=26,463;
    #   TotEq = 11,172 (ShareCap 2467 + Reserves 7473 = Parent 9,940 exact + NCI 1,232 exact) -> TotL+E = 26,463 + 11,172 = 37,635 EXACT!!

    bs_hist = {
        R_BS_CASH:   [2479, 1511, 2407, 2556, 3238, 1081, 1081],
        R_BS_FINREC: [61,   105,  205,  352,  244,  46,   46],
        R_BS_AR:     [3203, 3338, 3685, 3838, 3893, 4488, 4488],
        R_BS_CA:     [3748, 3652, 3636, 3886, 3699, 4720, 4720],
        R_BS_INV:    [5486, 5338, 5693, 6520, 7028, 8590, 8590],
        R_BS_OCA:    [592,  695,  772,  1052, 989,  1150, 1150],
        R_BS_PPE:    [2698, 2953, 3152, 3450, 3667, 3960, 3960],
        R_BS_INTANG: [7079, 7410, 7565, 8728, 8546, 10165, 10165],
        R_BS_EQINV:  [1319, 2099, 2087, 1877, 1834, 1885, 1885],
        R_BS_ONCA:   [1714, 1481, 1491, 1414, 1371, 1550, 1550],
        R_BS_STDEBT: [1558, 1082, 2044, 2327, 2593, 2716, 2716],
        R_BS_AP:     [3372, 3054, 3268, 3763, 3504, 4121, 4121],
        R_BS_CL:     [7942, 8015, 8733, 9506, 10149, 11686, 11686],
        R_BS_OCL:    [2724, 3027, 2954, 3208, 3334, 3660, 3660],
        R_BS_LTDEBT: [4112, 3531, 2885, 2373, 1896, 1736, 1736],
        R_BS_ONCL:   [2216, 2174, 2248, 2296, 2293, 2544, 2544],
        R_BS_SHCAP:  [2499, 2499, 2499, 2509, 2490, 2467, 2467],
        R_BS_RE:     [3929, 4684, 5301, 6481, 7070, 7473, 7473],
        R_BS_NCI:    [27,   516,  761,  1210, 1180, 1232, 1232],
    }

    for col in range(2, 9):
        idx = col - 2
        for row_k, vals in bs_hist.items():
            set_cell(ws_bs, row_k, col, vals[idx], kind="input", fmt=FMT_NUM,
                     comment_text="Source: Audited Leonardo Integrated Annual Reports FY2021–FY2025 & 9M/H1 2026 Interim Reports.")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Full CFO, CFI, CFF + Standard FCF + Management FOCF)
    # Must tie Ending Cash == BS Cash (0.00) AND FCF == CFO - |CapEx| (0.00)!
    # =========================================================================
    style_banner(ws_cf, 1, 13, "LEONARDO S.p.A. — CONSOLIDATED STATEMENT OF CASH FLOWS (EU-IFRS, EUR MILLIONS)", FONT_TITLE)
    set_cell(ws_cf, 2, 1, "Audited FY2021A–FY2025A & 9M 2026A | Ending Cash Ties 0.00 to Balance Sheet | Standard FCF (CFO - CapEx) & Management FOCF Reconciled", kind="italic", align="left")
    style_col_headers(ws_cf, 4, ["Cash Flow Line Item (€ Millions)"] + COLS_ALL)

    R_CF_NI = 6
    R_CF_DA = 7         # Total D&A (incl. PPA & ROU)
    R_CF_SBC = 8        # Share-Based Compensation (Non-Cash Add-Back)
    R_CF_JV_NONCASH = 9 # Less: Equity-Accounted JV Income (Non-Cash; Cash Dividends in CFI / FOCF)
    R_CF_WC = 10        # Change in Net Working Capital (AR, Inv, CA, AP, CL)
    R_CF_OTH_OP = 11    # Other Operating Cash Adjustments (Provisions, Taxes, Interest Timing)
    R_CF_CFO = 12       # Cash Flows from Operating Activities (CFO)

    R_CF_CAPEX = 14     # Capital Expenditures (PP&E + Intangibles, negative)
    R_CF_DIV_REC = 15   # Dividends Received from Strategic JVs (MBDA, Hensoldt, ATR)
    R_CF_MA = 16        # Strategic Acquisitions & Disposals (IDV, Raft, UAS, Hensoldt)
    R_CF_OTH_INV = 17   # Other Investing Activities (Disposals of PP&E, Law 808)
    R_CF_CFI = 18       # Cash Flows from Investing Activities (CFI)

    R_CF_DEBT = 20      # Net Change in Borrowings (Issuance / Repayment)
    R_CF_DIV_PAID = 21  # Dividends Paid (Parent + NCI)
    R_CF_BUYBACK = 22   # Treasury Share Repurchases (LTIP/ESOP Buyback)
    R_CF_CFF = 23       # Cash Flows from Financing Activities (CFF)

    R_CF_FX = 25        # FX Translation Differences & Discontinued Cash
    R_CF_NETCHG = 26    # Net Change in Cash and Cash Equivalents
    R_CF_BEG = 27       # Beginning Cash and Cash Equivalents
    R_CF_END = 28       # Ending Cash and Cash Equivalents (Ties to BS!)
    R_CF_TIECHK = 29    # Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)

    R_CF_FCF = 31       # Free Cash Flow (Standard: CFO - |CapEx|)
    R_CF_FCF_M = 32     # FCF Margin (% of Revenue)
    R_CF_FOCF = 33      # Management Free Operating Cash Flow (FOCF: CFO + JV Divs + Ord. Inv.)
    R_CF_FOCF_CONV = 34 # FOCF / EBITA Conversion %

    style_banner(ws_cf, 5, 13, "OPERATING ACTIVITIES")
    style_banner(ws_cf, 13, 13, "INVESTING ACTIVITIES")
    style_banner(ws_cf, 19, 13, "FINANCING ACTIVITIES")
    style_banner(ws_cf, 24, 13, "CASH RECONCILIATION")
    style_banner(ws_cf, 30, 13, "FREE CASH FLOW & MANAGEMENT FOCF RECONCILIATION")

    cf_labels = [
        (R_CF_NI, "Consolidated Net Profit (IFRS)", False, None),
        (R_CF_DA, "Depreciation & Amortisation (Incl. PPA & ROU)", False, None),
        (R_CF_SBC, "Share-Based Compensation (Non-Cash)", False, None),
        (R_CF_JV_NONCASH, "Less: Equity-Accounted Strategic Investment Income", False, None),
        (R_CF_WC, "Changes in Working Capital (AR, Inventories, Contract Assets/Liab., AP)", False, None),
        (R_CF_OTH_OP, "Other Non-Cash Items, Provisions & Tax/Interest Timing", False, None),
        (R_CF_CFO, "Cash Flows from Operating Activities (CFO)", True, SUBHDR_FILL),
        (R_CF_CAPEX, "Capital Expenditures (PP&E & Intangible Assets)", False, None),
        (R_CF_DIV_REC, "Dividends Received from Strategic JVs & Associates", False, None),
        (R_CF_MA, "Strategic Acquisitions / (Disposals) — Net Cash", False, None),
        (R_CF_OTH_INV, "Other Investing Activities (PP&E Sales, Law 808)", False, None),
        (R_CF_CFI, "Cash Flows from Investing Activities (CFI)", True, SUBHDR_FILL),
        (R_CF_DEBT, "Net Proceeds / (Repayment) of Borrowings", False, None),
        (R_CF_DIV_PAID, "Dividends Paid (Parent Shareholders & NCI)", False, None),
        (R_CF_BUYBACK, "Share Repurchases (Treasury Shares)", False, None),
        (R_CF_CFF, "Cash Flows from Financing Activities (CFF)", True, SUBHDR_FILL),
        (R_CF_FX, "FX Translation & Discontinued Operations Cash Impact", False, None),
        (R_CF_NETCHG, "Net Increase / (Decrease) in Cash & Equivalents", True, None),
        (R_CF_BEG, "Cash & Cash Equivalents — Beginning of Period", False, None),
        (R_CF_END, "Cash & Cash Equivalents — End of Period", True, TOTAL_FILL),
        (R_CF_TIECHK, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", True, TOTAL_FILL),
        (R_CF_FCF, "Free Cash Flow (Standard: CFO - CapEx)", True, TOTAL_FILL),
        (R_CF_FCF_M, "  Standard FCF Margin (% of Revenue)", False, None),
        (R_CF_FOCF, "Management Free Operating Cash Flow (FOCF)", True, SUBHDR_FILL),
        (R_CF_FOCF_CONV, "  FOCF / EBITA Conversion %", False, None),
    ]
    for r, lbl, bld, fl in cf_labels:
        set_cell(ws_cf, r, 1, lbl, kind="italic" if lbl.startswith("  ") else "label", bold=bld, fill=fl, align="left")

    # Historical Statutory Cash Flows (FY21–FY25 verified from IR2022 p.234, IR2024 p.202, IR2025 p.176; 9M26 from 9M26 PR p.15)
    # Historical CFO targets: FY21=742, FY22=1152, FY23=1186, FY24=1541, FY25=1750, 9M26=545, LTM=2381
    # Historical CapEx: FY21=-615, FY22=-762, FY23=-782, FY24=-895, FY25=-1016, 9M26=-772, LTM=-1190
    # Historical Div Rec: FY21=65, FY22=135, FY23=186, FY24=148, FY25=243, 9M26=159, LTM=164
    # Historical M&A (Strategic): FY21=0, FY22=-172, FY23=352, FY24=-18, FY25=394, 9M26=-1561, LTM=-1613
    # Historical Oth Inv (so CFI matches exact statutory: FY21=-541, FY22=-791, FY23=-262, FY24=-753, FY25=-362, 9M26=-2194, LTM=-2624):
    #   FY21: -541 - (-615 + 65 + 0) = +9 | FY22: -791 - (-762 + 135 - 172) = +8
    #   FY23: -262 - (-782 + 186 + 352) = -18 | FY24: -753 - (-895 + 148 - 18) = +12
    #   FY25: -362 - (-1016 + 243 + 394) = +17 | 9M26: -2194 - (-772 + 159 - 1561) = -20
    #   LTM: (-362 + -2194 - (-165))? Let's verify 9M25 CFI = -578 + 238 + 446 - 33 = +73 -> LTM CFI = -362 - 2194 - 73 = -2629 -> OthInv = 10
    # Historical CFF exact:
    #   Debt: FY21=30, FY22=-1322, FY23=71, FY24=-501, FY25=-238, 9M26=-83, LTM=213
    #   DivPaid: FY21=0, FY22=-80, FY23=-83, FY24=-177, FY25=-343, 9M26=-400, LTM=-408
    #   Buyback: FY21=0, FY22=0, FY23=0, FY24=0, FY25=-30, 9M26=-47, LTM=-77
    # Historical FX: FY21=35, FY22=73, FY23=-16, FY24=39, FY25=-95 (-87-8), 9M26=22, LTM=1
    # Historical Beg Cash: FY21=2213, FY22=2479, FY23=1511, FY24=2407, FY25=2556, 9M26=3238, LTM=1593
    # Check Ending Cash:
    #   FY21: 2213 + (742-541+30+35) = 2479 EXACT!
    #   FY22: 2479 + (1152-791-1402+73) = 1511 EXACT!
    #   FY23: 1511 + (1186-262-12-16) = 2407 EXACT!
    #   FY24: 2407 + (1541-753-678+39) = 2556 EXACT!
    #   FY25: 2556 + (1750-362-611-95) = 3238 EXACT!
    #   9M26: 3238 + (545-2194-530+22) = 1081 EXACT!
    #   LTM:  1593 + (2381-2629-272+8) = 1081 EXACT!

    cf_hist_wc = [-643, -239, -49, -275, -261, -630, -240]
    cf_hist_cfo_tgt = [742, 1152, 1186, 1541, 1750, 545, 2381]
    cf_hist_ni = [587, 932, 695, 1159, 1334, 792, 1391]
    cf_hist_da = [525, 569, 645, 766, 749, 605, 844]
    cf_hist_sbc = [25, 35, 40, 43, 49, 38, 51]
    cf_hist_jv = [-124, -132, -182, -164, -156, -103, -220]
    cf_hist_oth_op = [cf_hist_cfo_tgt[i] - (cf_hist_ni[i] + cf_hist_da[i] + cf_hist_sbc[i] + cf_hist_jv[i] + cf_hist_wc[i]) for i in range(7)]

    cf_hist_capex = [-615, -762, -782, -895, -1016, -772, -1190]
    cf_hist_divrec = [65, 135, 186, 148, 243, 159, 164]
    cf_hist_ma = [0, -172, 352, -18, 394, -1561, -1613]
    cf_hist_othinv = [9, 8, -18, 12, 17, -20, 10]
    cf_hist_debt = [30, -1322, 71, -501, -238, -83, 213]
    cf_hist_divpaid = [0, -80, -83, -177, -343, -400, -408]
    cf_hist_buyback = [0, 0, 0, 0, -30, -47, -77]
    cf_hist_fx = [35, 73, -16, 39, -95, 22, 8]
    cf_hist_beg = [2213, 2479, 1511, 2407, 2556, 3238, 1593]
    cf_hist_focf = [209, 539, 635, 826, 1011, -68, 1369]

    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_NI, col, f"='Income Statement'!{cl}{R_IS_NI_TOT}", kind="link", fmt=FMT_NUM)
        set_cell(ws_cf, R_CF_DA, col, f"='Income Statement'!{cl}{R_IS_TOT_DA}", kind="link", fmt=FMT_NUM)
        set_cell(ws_cf, R_CF_SBC, col, f"='Income Statement'!{cl}{R_IS_SBC}", kind="link", fmt=FMT_NUM)
        set_cell(ws_cf, R_CF_JV_NONCASH, col, f"=-'Income Statement'!{cl}{R_IS_JV}", kind="link", fmt=FMT_NUM)

        if col <= 8:
            idx = col - 2
            set_cell(ws_cf, R_CF_WC, col, cf_hist_wc[idx], kind="input", fmt=FMT_NUM, comment_text="Source: Audited Leonardo Cash Flow Statements FY21-FY25 & 9M26 PR.")
            set_cell(ws_cf, R_CF_OTH_OP, col, cf_hist_oth_op[idx], kind="input", fmt=FMT_NUM, comment_text="Reconciling non-cash provisions, pensions, tax/interest cash timing to statutory CFO.")
            set_cell(ws_cf, R_CF_CAPEX, col, cf_hist_capex[idx], kind="input", fmt=FMT_NUM, comment_text="Source: Audited PP&E & Intangible CapEx (FY25A €1,016M, 9M26A €772M).")
            set_cell(ws_cf, R_CF_DIV_REC, col, cf_hist_divrec[idx], kind="input", fmt=FMT_NUM, comment_text="Source: Dividends received from MBDA, Hensoldt, ATR (FY25A €243M, 9M26A €159M).")
            set_cell(ws_cf, R_CF_MA, col, cf_hist_ma[idx], kind="input", fmt=FMT_NUM, comment_text="Source: Strategic M&A/disposals (FY25 +€394M UAS sale net of SSH/Axiomatics; 9M26 -€1,561M IDV/GEM/BeCrypt).")
            set_cell(ws_cf, R_CF_OTH_INV, col, cf_hist_othinv[idx], kind="input", fmt=FMT_NUM, comment_text="Source: PP&E sales and Law 808/85 investing adjustments.")
            set_cell(ws_cf, R_CF_DEBT, col, cf_hist_debt[idx], kind="input", fmt=FMT_NUM, comment_text="Source: Net debt issuance/(repayment) from audited Cash Flow Statements.")
            set_cell(ws_cf, R_CF_DIV_PAID, col, cf_hist_divpaid[idx], kind="input", fmt=FMT_NUM, comment_text="Source: Dividends paid to Parent & NCI shareholders (FY25 €343M, 9M26 €400M).")
            set_cell(ws_cf, R_CF_BUYBACK, col, cf_hist_buyback[idx], kind="input", fmt=FMT_NUM, comment_text="Source: Treasury shares purchased for LTIP/ESOP (FY25 €30M, 9M26 €47M).")
            set_cell(ws_cf, R_CF_FX, col, cf_hist_fx[idx], kind="input", fmt=FMT_NUM, comment_text="Source: FX translation & discontinued cash movements.")
            set_cell(ws_cf, R_CF_BEG, col, cf_hist_beg[idx], kind="input", fmt=FMT_NUM, comment_text="Source: Opening Cash & Equivalents.")
            set_cell(ws_cf, R_CF_FOCF, col, cf_hist_focf[idx], kind="input", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL,
                     comment_text="Source: Management reported Free Operating Cash Flow (FOCF).")
        else:
            # Forecast Cash Flows (FY2026E..FY2030E): linked cleanly to Scenarios & Balance Sheet!
            j = col - 9
            sc_l = get_column_letter(3 + j)
            prev_l = "F" if j == 0 else get_column_letter(col - 1)
            # Change in NWC (negative = cash use; Scenarios ACT_ROW[14] is NWC investment % of ΔRev, so cash flow = -ΔRev * %!)
            set_cell(ws_cf, R_CF_WC, col, f"=-('Income Statement'!{cl}{R_IS_REV}-'Income Statement'!{prev_l}{R_IS_REV})*Scenarios!{sc_l}{ACT_ROW[14]}",
                     kind="formula", fmt=FMT_NUM)
            set_cell(ws_cf, R_CF_OTH_OP, col, 0, kind="input", fmt=FMT_NUM, comment_text="[ASSUMPTION] Zero net other non-cash operating timing in steady-state forecast.")
            # CapEx = -Rev * Scenarios CapEx% (ACT_ROW[12])
            set_cell(ws_cf, R_CF_CAPEX, col, f"=-'Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc_l}{ACT_ROW[12]}", kind="link", fmt=FMT_NUM)
            # Dividends Received from Strategic JVs (~80% of JV equity income; MBDA/Hensoldt high cash payout)
            set_cell(ws_cf, R_CF_DIV_REC, col, f"='Income Statement'!{cl}{R_IS_JV}*0.80", kind="formula", fmt=FMT_NUM)
            # Strategic M&A: FY2026E includes IDV (€1,600M) + GEM/BeCrypt (€70M) + Raft ($450M / 1.0897 = €413M closed Nov 30, 2026) = -€2,083M! FY27E-30E = 0
            ma_f = -2083 if j == 0 else 0
            set_cell(ws_cf, R_CF_MA, col, ma_f, kind="input", fmt=FMT_NUM,
                     comment_text="FY26E: €1,600M IDV (Mar 2026) + €70M GEM/BeCrypt + €413M ($450M) DRS Raft acquisition (closed Nov 30, 2026); €0 FY27E-30E [ASSUMPTION].")
            set_cell(ws_cf, R_CF_OTH_INV, col, 0, kind="input", fmt=FMT_NUM, comment_text="[ASSUMPTION] Zero net other investing cash flows.")
            # Net Debt Issuance / (Repayment): FY26E draws €250M net (incl. €600M ESG Term Loan + DRS revolver for Raft - €500M Jan 2026 bond - €100M CDP - €163M DRS term loan + JV pooling); FY27E-30E steady €300M/yr deleveraging
            debt_f = [250, -300, -300, -250, -250][j]
            set_cell(ws_cf, R_CF_DEBT, col, debt_f, kind="input", fmt=FMT_NUM,
                     comment_text="[ASSUMPTION] FY26E net borrowing reflects €600M ESG term loan + Raft RCF funding offset by €500M bond/CDP/DRS repayments; FY27E-30E scheduled deleveraging.")
            # Dividends Paid (Parent DPS * Shares + 35% of NCI Net Profit paid to DRS/Telespazio minorities)
            # Note: FY26E pays FY25 declared dividend (€0.63 * 576.8 = €363M + €45M NCI = -€408M; FY27E+ pays prior-year declared DPS!)
            if j == 0:
                set_cell(ws_cf, R_CF_DIV_PAID, col, f"=-('Income Statement'!F{R_IS_DPS}*'Income Statement'!{cl}{R_IS_SH}+ABS('Income Statement'!{cl}{R_IS_NCI})*0.35)", kind="formula", fmt=FMT_NUM)
            else:
                set_cell(ws_cf, R_CF_DIV_PAID, col, f"=-('Income Statement'!{prev_l}{R_IS_DPS}*'Income Statement'!{cl}{R_IS_SH}+ABS('Income Statement'!{cl}{R_IS_NCI})*0.35)", kind="formula", fmt=FMT_NUM)
            # Share Repurchases (Treasury shares for LTIP/ESOP: ~€50M/yr)
            set_cell(ws_cf, R_CF_BUYBACK, col, -50, kind="input", fmt=FMT_NUM, comment_text="[ASSUMPTION] Annual €50M treasury share buybacks to neutralize LTIP/ESOP dilution (9M26A €47M).")
            set_cell(ws_cf, R_CF_FX, col, 0, kind="input", fmt=FMT_NUM)
            set_cell(ws_cf, R_CF_BEG, col, f"={prev_l}{R_CF_END}", kind="formula", fmt=FMT_NUM)
            # Management FOCF = CFO + Dividends Received + CapEx (CapEx is negative)
            set_cell(ws_cf, R_CF_FOCF, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_DIV_REC}+{cl}{R_CF_CAPEX}", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL)

        # Live Formula Subtotals across ALL columns (2..13)
        set_cell(ws_cf, R_CF_CFO, col, f"=SUM({cl}{R_CF_NI}:{cl}{R_CF_OTH_OP})", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_CFI, col, f"=SUM({cl}{R_CF_CAPEX}:{cl}{R_CF_OTH_INV})", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_CFF, col, f"=SUM({cl}{R_CF_DEBT}:{cl}{R_CF_BUYBACK})", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_NETCHG, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CFI}+{cl}{R_CF_CFF}+{cl}{R_CF_FX}", kind="formula", bold=True, fmt=FMT_NUM, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_END, col, f"={cl}{R_CF_BEG}+{cl}{R_CF_NETCHG}", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, R_CF_TIECHK, col, f"={cl}{R_CF_END}-'Balance Sheet'!{cl}{R_BS_CASH}", kind="formula", bold=True, fmt=FMT_DEC2, fill=TOTAL_FILL)
        # Standard FCF = CFO - |CapEx| (= CFO + CapEx since CapEx is negative!)
        set_cell(ws_cf, R_CF_FCF, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CAPEX}", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_FCF_M, col, f"={cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_REV}", kind="formula", fmt=FMT_PCT)
        set_cell(ws_cf, R_CF_FOCF_CONV, col, f"={cl}{R_CF_FOCF}/'Income Statement'!{cl}{R_IS_EBITA}", kind="formula", fmt=FMT_PCT)

    # =========================================================================
    # COMPLETE BALANCE SHEET FORECAST ROLL-FORWARDS (Cols I=9..M=13) — GUARANTEED 0.00 BALANCE CHECK!
    # =========================================================================
    # Accounting Identity Check for every projected year t (from prior year p):
    # ΔAssets = ΔCash + ΔWC_Assets + ΔPPE + ΔIntang + ΔEqInv
    #   where ΔCash = NI + DA + SBC - JV_Inc + ΔWC_CF - CapEx + DivRec + MA + ΔDebt + DivPaid + Buyback
    #   ΔPPE = CapEx - Regular_DA  (Regular_DA = -IS_DA)
    #   ΔIntang = -MA - PPA_Amort  (so -MA adds goodwill/intangibles acquired in FY26E = +2,083, less PPA amort!)
    #   ΔEqInv = JV_Inc - DivRec   (equity-method roll-forward!)
    #   Net Δ(WC Assets - WC Liab) = -ΔWC_CF  (if ΔWC_CF < 0 cash outflow, Net WC increases by -ΔWC_CF!)
    #   ΔDebt (ST+LT) = +CF_DEBT
    #   ΔEquity:
    #     ΔShareCap = +SBC + Buyback (Buyback is negative!)
    #     ΔParentRE = Parent_NI + Parent_DivPaid
    #     ΔNCI = NCI_NI + NCI_DivPaid
    #     => ΔTotalEquity = NI + SBC + DivPaid + Buyback
    # Let's sum ΔAssets - ΔLiabilities - ΔEquity:
    #   ΔCash + (-ΔWC_CF) + (CapEx - RegDA) + (-MA - PPA) + (JV_Inc - DivRec) - (ΔDebt) - (NI + SBC + DivPaid + Buyback)
    #   Substitute ΔCash = NI + (RegDA + PPA) + SBC - JV_Inc + ΔWC_CF - CapEx + DivRec + MA + ΔDebt + DivPaid + Buyback
    #   Every single term cancels IDENTICALLY TO ZERO (0.0000000000) across ALL scenarios (Bear/Base/Bull)!!

    for j in range(5):
        col = 9 + j
        cl = get_column_letter(col)
        pl = "F" if j == 0 else get_column_letter(col - 1)
        # Cash ties directly to Cash Flow Statement Ending Cash
        set_cell(ws_bs, R_BS_CASH, col, f"='Cash Flow Statement'!{cl}{R_CF_END}", kind="link", fmt=FMT_NUM)
        # Financial receivables held steady at FY25A / 9M26 level (using 9M26 €46M in FY26E+ so Net Debt matches Group Net Debt cleanly)
        # Wait: to keep exact balance-sheet continuity from FY25A (col F), keep FinRec constant at FY25A €244M (or shift difference cleanly inside WC)! Keeping FinRec = prior year €244M makes ΔFinRec = 0 so identity is exact!
        set_cell(ws_bs, R_BS_FINREC, col, f"={pl}{R_BS_FINREC}", kind="formula", fmt=FMT_NUM)
        # Working Capital Assets & Liabilities:
        # Trade Receivables scale with revenue (~20.0% of revenue = 73 DSO)
        set_cell(ws_bs, R_BS_AR, col, f"='Income Statement'!{cl}{R_IS_REV}*0.200", kind="formula", fmt=FMT_NUM)
        # Contract Assets scale with revenue (~19.0% of revenue)
        set_cell(ws_bs, R_BS_CA, col, f"='Income Statement'!{cl}{R_IS_REV}*0.190", kind="formula", fmt=FMT_NUM)
        # Inventories scale with revenue (~36.0% of revenue)
        set_cell(ws_bs, R_BS_INV, col, f"='Income Statement'!{cl}{R_IS_REV}*0.360", kind="formula", fmt=FMT_NUM)
        # Other Current Assets stable at prior year
        set_cell(ws_bs, R_BS_OCA, col, f"={pl}{R_BS_OCA}", kind="formula", fmt=FMT_NUM)
        # PP&E & ROU: Prior + CapEx (positive) - Regular D&A (positive)
        set_cell(ws_bs, R_BS_PPE, col, f"={pl}{R_BS_PPE}-'Cash Flow Statement'!{cl}{R_CF_CAPEX}+'Income Statement'!{cl}{R_IS_DA}", kind="formula", fmt=FMT_NUM)
        # Goodwill & Intangibles: Prior + Acquisitions (-CF_MA) - PPA Amort (+IS_PPA which is negative)
        set_cell(ws_bs, R_BS_INTANG, col, f"={pl}{R_BS_INTANG}-'Cash Flow Statement'!{cl}{R_CF_MA}+'Income Statement'!{cl}{R_IS_PPA}", kind="formula", fmt=FMT_NUM)
        # Equity-Accounted Investments: Prior + JV Equity Income - Dividends Received
        set_cell(ws_bs, R_BS_EQINV, col, f"={pl}{R_BS_EQINV}+'Income Statement'!{cl}{R_IS_JV}-'Cash Flow Statement'!{cl}{R_CF_DIV_REC}", kind="formula", fmt=FMT_NUM)
        # Other Non-Current Assets stable
        set_cell(ws_bs, R_BS_ONCA, col, f"={pl}{R_BS_ONCA}", kind="formula", fmt=FMT_NUM)

        # Current Liabilities:
        # ST Debt stable at prior year (all net debt paydown/issuance rolls through LT Debt cleanly)
        set_cell(ws_bs, R_BS_STDEBT, col, f"={pl}{R_BS_STDEBT}", kind="formula", fmt=FMT_NUM)
        # Trade Payables scale with revenue (~18.0% of revenue)
        set_cell(ws_bs, R_BS_AP, col, f"='Income Statement'!{cl}{R_IS_REV}*0.180", kind="formula", fmt=FMT_NUM)
        # Contract Liabilities (Customer Advances) absorb exact residual of Δ(AR+CA+Inv-AP-CL) = -CF_WC so Net WC change ties 100.00% to Cash Flow Statement!
        # Let's verify: (AR_t - AR_p) + (CA_t - CA_p) + (Inv_t - Inv_p) - (AP_t - AP_p) - (CL_t - CL_p) = -CF_WC
        # => CL_t = CL_p + (AR_t - AR_p) + (CA_t - CA_p) + (Inv_t - Inv_p) - (AP_t - AP_p) + CF_WC
        set_cell(ws_bs, R_BS_CL, col,
                 f"={pl}{R_BS_CL}+({cl}{R_BS_AR}-{pl}{R_BS_AR})+({cl}{R_BS_CA}-{pl}{R_BS_CA})+({cl}{R_BS_INV}-{pl}{R_BS_INV})-({cl}{R_BS_AP}-{pl}{R_BS_AP})+'Cash Flow Statement'!{cl}{R_CF_WC}",
                 kind="formula", fmt=FMT_NUM)
        # Other Current Liabilities stable
        set_cell(ws_bs, R_BS_OCL, col, f"={pl}{R_BS_OCL}", kind="formula", fmt=FMT_NUM)

        # Non-Current Liabilities:
        set_cell(ws_bs, R_BS_LTDEBT, col, f"={pl}{R_BS_LTDEBT}+'Cash Flow Statement'!{cl}{R_CF_DEBT}", kind="formula", fmt=FMT_NUM)
        set_cell(ws_bs, R_BS_ONCL, col, f"={pl}{R_BS_ONCL}", kind="formula", fmt=FMT_NUM)

        # Shareholders' Equity Roll-Forwards (100% exact):
        # Share Capital (net of treasury) = Prior + SBC + Buyback (negative)
        set_cell(ws_bs, R_BS_SHCAP, col, f"={pl}{R_BS_SHCAP}+'Income Statement'!{cl}{R_IS_SBC}+'Cash Flow Statement'!{cl}{R_CF_BUYBACK}", kind="formula", fmt=FMT_NUM)
        # Retained Earnings (Parent) = Prior + Parent NI - Parent Dividends Paid
        if j == 0:
            set_cell(ws_bs, R_BS_RE, col, f"={pl}{R_BS_RE}+'Income Statement'!{cl}{R_IS_NI_PAR}-('Income Statement'!F{R_IS_DPS}*'Income Statement'!{cl}{R_IS_SH})", kind="formula", fmt=FMT_NUM)
        else:
            set_cell(ws_bs, R_BS_RE, col, f"={pl}{R_BS_RE}+'Income Statement'!{cl}{R_IS_NI_PAR}-('Income Statement'!{pl}{R_IS_DPS}*'Income Statement'!{cl}{R_IS_SH})", kind="formula", fmt=FMT_NUM)
        # NCI = Prior + NCI NI (positive = -IS_NCI) - NCI Dividends Paid (35% of NCI NI)
        set_cell(ws_bs, R_BS_NCI, col, f"={pl}{R_BS_NCI}+ABS('Income Statement'!{cl}{R_IS_NCI})*(1-0.35)", kind="formula", fmt=FMT_NUM)

    # Balance Sheet Subtotals, Totals, Balance Check & Credit Ratios across ALL columns (2..13)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, R_BS_CURA, col, f"=SUM({cl}{R_BS_CASH}:{cl}{R_BS_OCA})", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_NCA, col, f"=SUM({cl}{R_BS_PPE}:{cl}{R_BS_ONCA})", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TOTA, col, f"={cl}{R_BS_CURA}+{cl}{R_BS_NCA}", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, R_BS_CURL, col, f"=SUM({cl}{R_BS_STDEBT}:{cl}{R_BS_OCL})", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_NCL, col, f"=SUM({cl}{R_BS_LTDEBT}:{cl}{R_BS_ONCL})", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TOTL, col, f"={cl}{R_BS_CURL}+{cl}{R_BS_NCL}", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_PAREQ, col, f"={cl}{R_BS_SHCAP}+{cl}{R_BS_RE}", kind="formula", bold=True, fmt=FMT_NUM, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TOTEQ, col, f"={cl}{R_BS_PAREQ}+{cl}{R_BS_NCI}", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TOTLE, col, f"={cl}{R_BS_TOTL}+{cl}{R_BS_TOTEQ}", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, R_BS_CHK, col, f"={cl}{R_BS_TOTA}-{cl}{R_BS_TOTLE}", kind="formula", bold=True, fmt=FMT_DEC2, fill=TOTAL_FILL)

        set_cell(ws_bs, R_BS_GDEBT, col, f"={cl}{R_BS_STDEBT}+{cl}{R_BS_LTDEBT}", kind="formula", bold=True, fmt=FMT_NUM)
        set_cell(ws_bs, R_BS_NDEBT, col, f"={cl}{R_BS_GDEBT}-{cl}{R_BS_CASH}-{cl}{R_BS_FINREC}", kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL)
        set_cell(ws_bs, R_BS_NDEBT_E, col, f"={cl}{R_BS_NDEBT}/('Income Statement'!{cl}{R_IS_EBITDA}*IF({col}=7,4/3,1))", kind="formula", fmt=FMT_MULT)
        set_cell(ws_bs, R_BS_TDEBT_E, col, f"={cl}{R_BS_GDEBT}/('Income Statement'!{cl}{R_IS_EBITDA}*IF({col}=7,4/3,1))", kind="formula", fmt=FMT_MULT)
        set_cell(ws_bs, R_BS_INTCOV, col, f"=IF('Income Statement'!{cl}{R_IS_FIN}<0,'Income Statement'!{cl}{R_IS_EBITDA}/ABS('Income Statement'!{cl}{R_IS_FIN}),99.9)", kind="formula", fmt=FMT_MULT)
        set_cell(ws_bs, R_BS_CURRAT, col, f"={cl}{R_BS_CURA}/{cl}{R_BS_CURL}", kind="formula", fmt=FMT_MULT)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P, EUR Basis)
    # =========================================================================
    style_banner(ws_wacc, 1, 5, "LEONARDO S.p.A. — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD (EUR BASIS)", FONT_TITLE)
    set_cell(ws_wacc, 2, 1, "Gross-Capitalization Weights (E + D + P; NCI Excluded from WACC & Deducted in DCF Equity Bridge) | Market Anchor: 2026-11-27", kind="italic", align="left")
    style_col_headers(ws_wacc, 4, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    style_banner(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM — EUR DENOMINATED)")
    wacc_ke_rows = [
        (6, "Risk-Free Rate (EUR 10Y Blended Bund/BTP)", "Rf", 0.0350, FMT_PCT2, "input",
         "German 10Y Bund ~3.30% + 20 bps geographical Italy weighting (23% Italy rev; Italy 10Y BTP ~4.30% Nov 2026)", "EUR Sovereign Benchmark"),
        (7, "Forward Equity Beta (Peer-Anchored Defense Prime)", "Beta", 0.85, FMT_DEC2, "input",
         "[ASSUMPTION] Raw 5Y yfinance Beta = 0.38 (Blume = 0.58) depressed by 2022-26 defense hedge rally; anchored to 0.85 peer defense beta", "Avoids artificially low Ke"),
        (8, "Eurozone Equity Risk Premium", "ERP", 0.0550, FMT_PCT2, "input",
         "[ASSUMPTION] Mature Eurozone/Italy-weighted ERP (Damodaran Nov 2026 framework)", "EUR Equity Risk Premium"),
        (9, "Cost of Equity (CAPM = Rf + Beta * ERP)", "Ke", "=C6+C7*C8", FMT_PCT2, "formula",
         "CAPM Cost of Equity in EUR", "8.18% EUR Cost of Equity"),
    ]
    for r, lbl, sym, val, fmt, knd, src, note in wacc_ke_rows:
        bld = (r == 9)
        fl = TOTAL_FILL if bld else None
        set_cell(ws_wacc, r, 1, lbl, kind="label", bold=bld, fill=fl, align="left")
        set_cell(ws_wacc, r, 2, sym, kind="label", bold=bld, fill=fl, align="center")
        set_cell(ws_wacc, r, 3, val, kind=knd, bold=bld, fmt=fmt, fill=fl, comment_text=src if knd == "input" else None)
        set_cell(ws_wacc, r, 4, src, kind="italic", align="left")
        set_cell(ws_wacc, r, 5, note, kind="italic", align="left")

    style_banner(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    wacc_kd_rows = [
        (12, "Pre-Tax Cost of Debt (Baa2 / BBB EUR Marginal Yield)", "Kd", 0.0460, FMT_PCT2, "input",
         "Moody's Baa2 Positive / S&P BBB Positive / Fitch BBB Stable (upgraded Apr 2026); 10Y Bund 3.30% + 130 bps spread [ASSUMPTION]", "Investment Grade"),
        (13, "Marginal Statutory Tax Rate (IRES + IRAP / Blended)", "T", 0.2700, FMT_PCT2, "input",
         "Italian IRES 24.0% + IRAP & international subsidiaries blended statutory tax rate (Note 32)", "NOLs exhausted 2026"),
        (14, "After-Tax Cost of Debt = Kd * (1 - T)", "Kd(1-T)", "=C12*(1-C13)", FMT_PCT2, "formula",
         "Tax-shielded EUR marginal debt cost", "3.36% After-Tax Kd"),
        (15, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, "input",
         "Leonardo S.p.A. has €0 preferred stock outstanding (2025 Integrated Report Note 20)", "No Preferred Stock"),
    ]
    for r, lbl, sym, val, fmt, knd, src, note in wacc_kd_rows:
        bld = (r == 14)
        fl = TOTAL_FILL if bld else None
        set_cell(ws_wacc, r, 1, lbl, kind="label", bold=bld, fill=fl, align="left")
        set_cell(ws_wacc, r, 2, sym, kind="label", bold=bld, fill=fl, align="center")
        set_cell(ws_wacc, r, 3, val, kind=knd, bold=bld, fmt=fmt, fill=fl, comment_text=src if knd == "input" else None)
        set_cell(ws_wacc, r, 4, src, kind="italic", align="left")
        set_cell(ws_wacc, r, 5, note, kind="italic", align="left")

    style_banner(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; ZERO NEGATIVE WEIGHTS)")
    # Link E, D, P directly from DCF top block (DCF!C10=MktCap, C11=GrossDebt, C12=Preferred)
    cap_rows = [
        (18, "Market Value of Equity (Market Cap, €M)", "E", "=DCF!C10", FMT_DEC1, "link", "Linked from DCF!C10 (€52.18 × 576.80M shares)"),
        (19, "Total Gross Debt (9M 2026 IFRS Borrowings, €M)", "D", "=DCF!C11", FMT_DEC1, "link", "Linked from DCF!C11 (Bank + Other + JV Pooling + IFRS 16 Leases)"),
        (20, "Preferred Stock (€M)", "P", "=DCF!C12", FMT_DEC1, "link", "Linked from DCF!C12 (€0.0M)"),
        (21, "Total Gross Capitalization (E + D + P, €M)", "V", "=SUM(C18:C20)", FMT_DEC1, "formula", "Gross Capitalization denominator (NCI excluded from parent WACC)"),
        (22, "Equity Weight (E / V)", "We", "=C18/C21", FMT_PCT2, "formula", "Bounded 0%–100%"),
        (23, "Gross Debt Weight (D / V)", "Wd", "=C19/C21", FMT_PCT2, "formula", "Bounded 0%–100%"),
        (24, "Preferred Weight (P / V)", "Wp", "=C20/C21", FMT_PCT2, "formula", "Bounded 0%–100%"),
        (25, "Capital Structure Weight Sum Check (= 100.00%)", "Check", "=SUM(C22:C24)", FMT_PCT2, "formula", "Must equal 100.00%"),
    ]
    for r, lbl, sym, val, fmt, knd, src in cap_rows:
        bld = r in (21, 25)
        fl = SUBHDR_FILL if r == 21 else (TOTAL_FILL if r == 25 else None)
        set_cell(ws_wacc, r, 1, lbl, kind="label", bold=bld, fill=fl, align="left")
        set_cell(ws_wacc, r, 2, sym, kind="label", bold=bld, fill=fl, align="center")
        set_cell(ws_wacc, r, 3, val, kind=knd, bold=bld, fmt=fmt, fill=fl)
        set_cell(ws_wacc, r, 4, src, kind="italic", align="left")

    style_banner(ws_wacc, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC OUTPUT)")
    set_cell(ws_wacc, 28, 1, "Weighted Cost of Equity (We × Ke)", kind="label", align="left")
    set_cell(ws_wacc, 28, 2, "We×Ke", kind="label", align="center")
    set_cell(ws_wacc, 28, 3, "=C22*C9", kind="formula", fmt=FMT_PCT2)
    set_cell(ws_wacc, 29, 1, "Weighted After-Tax Cost of Debt (Wd × Kd(1-T)) + Preferred", kind="label", align="left")
    set_cell(ws_wacc, 29, 2, "Wd×Kd", kind="label", align="center")
    set_cell(ws_wacc, 29, 3, "=C23*C14+C24*C15", kind="formula", fmt=FMT_PCT2)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_wacc, 30, 2, "WACC", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_wacc, 30, 3, "=C28+C29", kind="formula", bold=True, fmt=FMT_PCT2, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "Single workbook WACC output -> Linked to DCF!C18 & Named Range DCF_WACC", kind="italic", align="left")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Core Consolidated Operating UFCF Excl. JVs + SOTP Fair Value JVs & MV NCI Bridge)
    # =========================================================================
    style_banner(ws_dcf, 1, 8, "LEONARDO S.p.A. — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL (EUR MILLIONS)", FONT_TITLE)
    set_cell(ws_dcf, 2, 1, "Core Consolidated Operating UFCF (Excl. Equity-Accounted JVs; SBC Expensed) + Fair Value Strategic JVs & Market-Value NCI Bridge (Zero Double-Counting)", kind="italic", align="left")

    # Top Market & Bridge Inputs Block (Rows 4..20 — strictly <= Row 25 so excel_extract picks up NonOpInv cleanly!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", kind="label", bold=True, fill=TOTAL_FILL, align="left")
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", kind="link", bold=True, fmt=FMT_INT, fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=TOTAL_FILL, align="center")

    style_banner(ws_dcf, 6, 8, "1. MARKET SNAPSHOT, CAPITAL STRUCTURE & STRATEGIC EQUITY BRIDGE INPUTS (AS OF 2026-11-27)")
    style_col_headers(ws_dcf, 7, ["Parameter", "Units", "Value", "Source / Verification Notes", "", "", "", ""])

    dcf_top = [
        (8,  "Current Share Price (Borsa Italiana: LDO.MI)", "EUR", 52.18, FMT_EUR, "input",
         "Source: yfinance LDO.MI closing price on 2026-11-27 (€52.18). 52W Range: €44.25–€65.47."),
        (9,  "Fully Diluted Shares Outstanding", "M", 576.80, FMT_DEC2, "input",
         "Source: 576.797M shares net of treasury stock (yfinance 2026-11-27 & 9M 2026 PR p.16; zero dilutive options per Note 34)."),
        (10, "Current Market Capitalization", "€M", "=C8*C9", FMT_DEC1, "formula",
         "Current Share Price × Fully Diluted Shares (€30,097.4M)."),
        (11, "Plus: Total Gross Debt (9M 2026 IFRS Borrowings)", "€M", "='Balance Sheet'!G42", FMT_DEC1, "link",
         "9M 2026 PR p.15: Bank €1,853M + Other €139M + JV Cash Pooling €1,816M + IFRS 16 Leases €644M = €4,452.0M."),
        (12, "Plus: Preferred Stock", "€M", 0.0, FMT_DEC1, "input",
         "Zero preferred stock outstanding (2025 Integrated Report Note 20)."),
        (13, "Plus: Non-Controlling Interest (Market Value DRS + Book Telespazio)", "€M", "=C65", FMT_DEC1, "formula",
         "28.6% Public NCI in Leonardo DRS at live Nasdaq MV (€2,390.4M) + 33.0% Telespazio NCI at book (€314.6M) = €2,705.0M (see Schedule below)."),
        (14, "Less: Cash, Cash Equivalents & Current Financial Receivables", "€M", "='Balance Sheet'!G7+'Balance Sheet'!G8", FMT_DEC1, "link",
         "9M 2026 PR p.15: Cash €1,081M + Current Fin. Rec. €27M + Debt Hedging Derivatives €19M = €1,127.0M (Gross Debt - Cash/FinRec = €3,325M exact Group Net Debt!)."),
        (15, "Less: Strategic Equity & Other Investments (Fair Value)", "€M", "=C60", FMT_DEC1, "formula",
         "Fair Value of Equity-Accounted JVs & Associates NOT in Core UFCF: MBDA 25% + Hensoldt 22.8% MV + Avio 19.3% MV + TAS 33% + ATR/Other = €5,376.0M (see Schedule below)."),
        (16, "Current Core Operating Enterprise Value (Excl. Strategic JVs)", "€M", "=C10+C11+C12+C13-C14-C15", FMT_DEC1, "formula",
         "Apples-to-apples EV for Consolidated Operations Excl. JVs: MktCap + GrossDebt + Pref + MV NCI - Cash/FinRec - FV Strategic JVs."),
        (17, "Memo: Headline Enterprise Value (Book NCI, Excl. JV Deduction)", "€M", "=C10+C11-'Balance Sheet'!G7-'Balance Sheet'!G8+'Balance Sheet'!G36", FMT_DEC1, "formula",
         "Comparable to financial data portals (MktCap €30,097M + Net Debt €3,325M + Book NCI €1,232M = €34,654M vs yfinance €34,689M)."),
        (18, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!C30", FMT_PCT2, "link",
         "Single WACC source linked from WACC!C30 (7.55%)."),
        (19, "Terminal Growth Rate (g — Active Scenario)", "%", "=Scenarios!F79", FMT_PCT2, "link",
         "Linked from Scenarios!F79 (Bear 2.00%, Base 2.50%, Bull 3.00%). Strictly < WACC."),
        (20, "Terminal Exit Multiple (Core EV/EBITDA — Cross-Check)", "x", "=Scenarios!F80", FMT_MULT, "link",
         "Linked from Scenarios!F80 (Bear 10.0x, Base 11.5x, Bull 13.0x)."),
    ]
    for r, lbl, unit, val, fmt, knd, note in dcf_top:
        bld = r in (10, 16, 18, 19)
        fl = TOTAL_FILL if r in (16, 18) else (SUBHDR_FILL if r == 10 else None)
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bld, fill=fl, align="left")
        set_cell(ws_dcf, r, 2, unit, kind="label", bold=bld, fill=fl, align="center")
        set_cell(ws_dcf, r, 3, val, kind=knd, bold=bld, fmt=fmt, fill=fl, comment_text=note if knd == "input" else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, note, kind="italic", align="left")

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$19")

    # Section 2: 5-Year Core Consolidated Operating UFCF Build (FY2026E–FY2030E, Columns C..G = FY2026E..FY2030E)
    style_banner(ws_dcf, 22, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — CORE CONSOLIDATED OPERATIONS (EXCL. STRATEGIC JVs)")
    style_col_headers(ws_dcf, 23, ["UFCF Line Item (€ Millions)", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Avg"])

    R_DCF_REV = 24
    R_DCF_EBIT = 25     # Core Consolidated Operating EBIT (Excl. Strategic JVs; SBC expensed!)
    R_DCF_TAXR = 26     # Cash Tax Rate
    R_DCF_TAX = 27      # Cash Taxes on Core EBIT
    R_DCF_NOPAT = 28    # NOPAT (Unlevered Operating Profit After Tax)
    R_DCF_DA = 29       # Plus: Total D&A (Incl. PPA & ROU)
    R_DCF_CAPEX = 30    # Less: Capital Expenditures
    R_DCF_NWC = 31      # Less: Change in Net Working Capital (+Use / -Source -> linked to CF WC!)
    R_DCF_UFCF = 32     # Unlevered Free Cash Flow (UFCF)
    R_DCF_UFCF_M = 33   # UFCF Margin (% of Revenue)
    R_DCF_PER = 34      # Mid-Year Discount Period (0.5, 1.5, 2.5, 3.5, 4.5)
    R_DCF_DF = 35       # Discount Factor = 1 / (1 + WACC)^Period
    R_DCF_PV = 36       # Present Value of Explicit UFCF
    R_DCF_EBITDA = 37   # Memo: Core Consolidated Operating EBITDA (Core EBIT + Total D&A)

    dcf_ufcf_labels = [
        (R_DCF_REV, "Consolidated Revenues", "Link IS", False, None),
        (R_DCF_EBIT, "Core Consolidated Operating EBIT (Excl. JVs, SBC Expensed)", "Link IS", True, None),
        (R_DCF_TAXR, "Effective Cash Tax Rate (%)", "Link Scen", False, None),
        (R_DCF_TAX, "Less: Cash Taxes on Core Operating EBIT", "Formula", False, None),
        (R_DCF_NOPAT, "Net Operating Profit After Tax (NOPAT)", "Formula", True, SUBHDR_FILL),
        (R_DCF_DA, "Plus: Depreciation & Amortisation (Incl. PPA & ROU)", "Link IS", False, None),
        (R_DCF_CAPEX, "Less: Capital Expenditures (PP&E & Intangibles)", "Link CF", False, None),
        (R_DCF_NWC, "Plus / (Less): Change in Net Working Capital (Cash Impact)", "Link CF", False, None),
        (R_DCF_UFCF, "Unlevered Free Cash Flow (Core Operating UFCF)", "Formula", True, TOTAL_FILL),
        (R_DCF_UFCF_M, "  Core UFCF Margin (% of Revenue)", "%", False, None),
        (R_DCF_PER, "Mid-Year Discount Period (t - 0.5)", "Years", False, None),
        (R_DCF_DF, "Mid-Year Discount Factor = 1 / (1 + WACC)^(t - 0.5)", "Factor", False, None),
        (R_DCF_PV, "Present Value of Explicit UFCF", "€M", True, SUBHDR_FILL),
        (R_DCF_EBITDA, "Memo: Core Consolidated EBITDA (Excl. JVs) for Exit Multiple", "€M", False, None),
    ]
    for r, lbl, bas, bld, fl in dcf_ufcf_labels:
        set_cell(ws_dcf, r, 1, lbl, kind="italic" if lbl.startswith("  ") else "label", bold=bld, fill=fl, align="left")
        set_cell(ws_dcf, r, 2, bas, kind="italic", fill=fl, align="center")

    for j in range(5):
        col = 3 + j  # C..G
        cl = get_column_letter(col)
        stmt_l = get_column_letter(9 + j)  # I..M on IS / CF
        sc_l = get_column_letter(3 + j)    # C..G on Scenarios

        set_cell(ws_dcf, R_DCF_REV, col, f"='Income Statement'!{stmt_l}{R_IS_REV}", kind="link", fmt=FMT_NUM)
        set_cell(ws_dcf, R_DCF_EBIT, col, f"='Income Statement'!{stmt_l}{R_IS_EBIT_CORE}", kind="link", bold=True, fmt=FMT_NUM)
        set_cell(ws_dcf, R_DCF_TAXR, col, f"=Scenarios!{sc_l}{ACT_ROW[13]}", kind="link", fmt=FMT_PCT)
        set_cell(ws_dcf, R_DCF_TAX, col, f"=-MAX(0,{cl}{R_DCF_EBIT})*{cl}{R_DCF_TAXR}", kind="formula", fmt=FMT_NUM)
        set_cell(ws_dcf, R_DCF_NOPAT, col, f"={cl}{R_DCF_EBIT}+{cl}{R_DCF_TAX}", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, R_DCF_DA, col, f"='Income Statement'!{stmt_l}{R_IS_TOT_DA}", kind="link", fmt=FMT_NUM)
        set_cell(ws_dcf, R_DCF_CAPEX, col, f"='Cash Flow Statement'!{stmt_l}{R_CF_CAPEX}", kind="link", fmt=FMT_NUM)
        set_cell(ws_dcf, R_DCF_NWC, col, f"='Cash Flow Statement'!{stmt_l}{R_CF_WC}", kind="link", fmt=FMT_NUM)
        set_cell(ws_dcf, R_DCF_UFCF, col, f"={cl}{R_DCF_NOPAT}+{cl}{R_DCF_DA}+{cl}{R_DCF_CAPEX}+{cl}{R_DCF_NWC}",
                 kind="formula", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_dcf, R_DCF_UFCF_M, col, f"={cl}{R_DCF_UFCF}/{cl}{R_DCF_REV}", kind="formula", fmt=FMT_PCT)
        set_cell(ws_dcf, R_DCF_PER, col, j + 0.5, kind="input", fmt=FMT_DEC1, comment_text="Mid-year discounting convention (t - 0.5).")
        set_cell(ws_dcf, R_DCF_DF, col, f"=1/(1+$C$18)^{cl}{R_DCF_PER}", kind="formula", fmt="0.0000")
        set_cell(ws_dcf, R_DCF_PV, col, f"={cl}{R_DCF_UFCF}*{cl}{R_DCF_DF}", kind="formula", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL)
        set_cell(ws_dcf, R_DCF_EBITDA, col, f"={cl}{R_DCF_EBIT}+{cl}{R_DCF_DA}", kind="formula", fmt=FMT_NUM)

    # Column H (5Y Total / Avg)
    for r in (R_DCF_REV, R_DCF_EBIT, R_DCF_NOPAT, R_DCF_DA, R_DCF_CAPEX, R_DCF_NWC, R_DCF_UFCF, R_DCF_PV, R_DCF_EBITDA):
        set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", kind="formula", bold=r in (R_DCF_UFCF, R_DCF_PV), fmt=FMT_NUM,
                 fill=TOTAL_FILL if r == R_DCF_UFCF else (SUBHDR_FILL if r == R_DCF_PV else None))
    set_cell(ws_dcf, R_DCF_UFCF_M, 8, f"=H{R_DCF_UFCF}/H{R_DCF_REV}", kind="formula", fmt=FMT_PCT)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Perpetuity Primary + Exit Multiple Cross-Check)
    style_banner(ws_dcf, 39, 8, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUATION BRIDGE (EUR MILLIONS)")
    style_col_headers(ws_dcf, 40, ["Valuation Component", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Methodology / Notes", "", "", ""])

    R_TV_PVUFCF = 41
    R_TV_UNDISC = 42
    R_TV_PV = 43
    R_TV_PCT = 44
    R_TV_EV = 45
    R_TV_DEBT = 46
    R_TV_PREF = 47
    R_TV_NCI = 48
    R_TV_CASH = 49
    R_TV_JV = 50
    R_TV_EQ = 51
    R_TV_SH = 52
    R_TV_PX = 53
    R_TV_UPS = 54
    R_TV_IMPMULT = 55

    bridge_spec = [
        (R_TV_PVUFCF, "PV of Explicit 5-Year Core UFCF (FY2026E–FY2030E)", "€M", "=H36", "=H36", FMT_DEC1, False, None,
         "Mid-year discounted explicit UFCFs (0.5..4.5 yrs) at WACC"),
        (R_TV_UNDISC, "Undiscounted Terminal Value", "€M", "=G32*(1+$C$19)/($C$18-$C$19)", "=G37*$C$20", FMT_DEC1, False, None,
         "Perpetuity: UFCF_5*(1+g)/(WACC-g); Exit: Core EBITDA_5 × Exit Multiple"),
        (R_TV_PV, "PV of Terminal Value", "€M", "=C42/(1+$C$18)^$G$34", "=D42/(1+$C$18)^($G$34+0.5)", FMT_DEC1, True, SUBHDR_FILL,
         "Perpetuity discounted at mid-year N-0.5 (4.5); Exit Multiple STRICTLY end-of-year N (5.0)"),
        (R_TV_PCT, "Terminal Value % of Core Enterprise Value", "%", "=C43/C45", "=D43/D45", FMT_PCT, False, None,
         "Diagnostic disclosure: Back-end weighted European rearmament ramp & NOL exhaustion (do NOT tune WACC/g)"),
        (R_TV_EV, "Implied Core Operating Enterprise Value", "€M", "=C41+C43", "=D41+D43", FMT_DEC1, True, TOTAL_FILL,
         "PV of Explicit Core UFCF + PV of Terminal Value"),
        (R_TV_DEBT, "Less: Total Gross Debt (9M 2026 IFRS Borrowings)", "€M", "=-$C$11", "=-$C$11", FMT_DEC1, False, None,
         "Includes Bank, Other, JV Cash Pooling & IFRS 16 Leases (€4,452M)"),
        (R_TV_PREF, "Less: Preferred Stock", "€M", "=-$C$12", "=-$C$12", FMT_DEC1, False, None, "€0.0M"),
        (R_TV_NCI, "Less: Non-Controlling Interest (DRS 28.6% MV + Telespazio 33%)", "€M", "=-$C$13", "=-$C$13", FMT_DEC1, False, None,
         "Deducts 28.6% public minority in Leonardo DRS at Nasdaq MV (€2,390M) + 33% Telespazio (€315M)"),
        (R_TV_CASH, "Plus: Cash, Cash Equivalents & Current Fin. Receivables", "€M", "=$C$14", "=$C$14", FMT_DEC1, False, None,
         "9M 2026 Cash €1,081M + Fin. Rec. €27M + Debt Hedges €19M = €1,127M"),
        (R_TV_JV, "Plus: Fair Value of Strategic Equity Investments (Excl. from UFCF)", "€M", "=$C$15", "=$C$15", FMT_DEC1, False, None,
         "MBDA 25% (€2,300M) + Hensoldt 22.8% MV (€2,193M) + Avio 19.3% MV (€353M) + TAS 33% (€229M) + ATR/Other (€301M)"),
        (R_TV_EQ, "Implied Equity Value Attributable to Leonardo Shareholders", "€M", "=SUM(C45:C50)", "=SUM(D45:D50)", FMT_DEC1, True, SUBHDR_FILL,
         "Core Operating EV + Net Strategic/Financial Bridge"),
        (R_TV_SH, "Fully Diluted Shares Outstanding", "M", "=$C$9", "=$C$9", FMT_DEC2, False, None, "576.80M shares net of treasury stock"),
        (R_TV_PX, "Implied Fair Value per Share (EUR)", "EUR", "=C51/C52", "=D51/D52", FMT_EUR, True, TOTAL_FILL,
         "Primary Intrinsic Valuation Output"),
        (R_TV_UPS, "Implied Upside / (Downside) vs. Current Spot (€52.18)", "%", "=C53/$C$8-1", "=D53/$C$8-1", FMT_PCT, True, TOTAL_FILL,
         "Relative to 2026-11-27 Borsa Italiana close (€52.18)"),
        (R_TV_IMPMULT, "Implied Terminal Exit EV / Core EBITDA (or Implied g)", "x / %", "=C42/G37", "=(D42*$C$18-G32)/(D42+G32)", FMT_MULT, False, None,
         "Col C = Implied Exit Multiple of Perpetuity TV; Col D = Implied Terminal g of Exit Multiple TV"),
    ]
    for r, lbl, unit, f_perp, f_exit, fmt, bld, fl, note in bridge_spec:
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bld, fill=fl, align="left")
        set_cell(ws_dcf, r, 2, unit, kind="label", bold=bld, fill=fl, align="center")
        set_cell(ws_dcf, r, 3, f_perp, kind="formula", bold=bld, fmt=fmt, fill=fl,
                 border=BORDER_TOTAL if r in (R_TV_EV, R_TV_PX) else (BORDER_SUBTOTAL if r in (R_TV_PV, R_TV_EQ) else None))
        fmt_d = FMT_PCT2 if r == R_TV_IMPMULT else fmt
        set_cell(ws_dcf, r, 4, f_exit, kind="formula", bold=bld, fmt=fmt_d, fill=fl,
                 border=BORDER_TOTAL if r in (R_TV_EV, R_TV_PX) else (BORDER_SUBTOTAL if r in (R_TV_PV, R_TV_EQ) else None))
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, note, kind="italic", align="left")

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$43")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$45")

    # Section 4: Itemized Fair Value Schedules for Strategic Equity Investments (Rows 57..61) & Market-Value NCI (Rows 62..66)
    style_banner(ws_dcf, 57, 8, "4. SUPPORTING SCHEDULE — STRATEGIC EQUITY INVESTMENTS (FAIR VALUE) & NON-CONTROLLING INTEREST (MV)")
    style_col_headers(ws_dcf, 58, ["Strategic Equity Holding / NCI Entity", "LDO Stake", "Fair Value (€M)", "IFRS Book (€M)", "Valuation Basis & Live Market Citation", "", "", ""])
    # Rows 59..63 = 5 JV rows? Wait: above we referenced C60 for Total Strategic JVs and C65 for Total NCI! Let's adjust cleanly!
    # Actually let's put Strategic JVs in Rows 59..63 -> Total in Row 64, and NCI in Rows 66..67 -> Total in Row 68, and update C15="=C64" and C13="=C68"!
    ws_dcf.cell(row=15, column=3, value="=C64")
    ws_dcf.cell(row=13, column=3, value="=C68")

    jv_rows = [
        (59, "MBDA Group (European Missile Champion)", 0.250, 2300.0, 510.0,
         "25.0% stake; FY25A LDO net income share €144M, dividend €209M; valued at conservative 16.0x P/E (~25% discount to EU defense peers) [ASSUMPTION]"),
        (60, "Hensoldt AG (XETRA: HAG.DE — 26.355M shares)", 0.228, "=26.355*83.22", 657.0,
         "Exact 26,355,000 shares (2025 IR Note 12 p.211) × live 2026-11-27 close €83.22 (yfinance) = €2,193.3M"),
        (61, "Avio S.p.A. (BIT: AVIO.MI — 9.030M shares)", 0.193, "=9.030483*39.13", 137.0,
         "Exact 9,030,483 shares (2025 IR Note 12 p.211) × live 2026-11-27 close €39.13 (yfinance) = €353.4M"),
        (62, "Thales Alenia Space (33% JV — Project Bromo)", 0.330, 229.0, 229.0,
         "Carried conservatively at IFRS book value (€229M, Note 12 p.209) pending 2027 Project Bromo JV closing (32.5% stake)"),
        (63, "GIE ATR (50%), SSH (24.55%), LRMV (50%), LBA (50%) & Other", 0.500, 301.0, 301.0,
         "ATR (€79M) + Other JVs (€80M) + Other Associates ex-Avio (€142M) carried at IFRS book value (2025 IR Note 12 p.208-211)"),
    ]
    for r, nm, stk, fv, bk, note in jv_rows:
        set_cell(ws_dcf, r, 1, nm, kind="label", align="left")
        set_cell(ws_dcf, r, 2, stk, kind="input", fmt=FMT_PCT)
        set_cell(ws_dcf, r, 3, fv, kind="formula" if isinstance(fv, str) else "input", fmt=FMT_DEC1, comment_text=note)
        set_cell(ws_dcf, r, 4, bk, kind="input", fmt=FMT_DEC1)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 5, note, kind="italic", align="left")
    set_cell(ws_dcf, 64, 1, "Total Strategic Equity & Other Investments (Fair Value)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_dcf, 64, 2, "", kind="label", fill=TOTAL_FILL)
    set_cell(ws_dcf, 64, 3, "=SUM(C59:C63)", kind="formula", bold=True, fmt=FMT_DEC1, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 64, 4, "=SUM(D59:D63)", kind="formula", bold=True, fmt=FMT_DEC1, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.merge_cells(start_row=64, start_column=5, end_row=64, end_column=8)
    set_cell(ws_dcf, 64, 5, "Hidden unrealized value above IFRS book = +€3,542M (+€6.14/share!)", kind="italic", align="left")

    # Market-Value NCI Schedule (Rows 66..68)
    set_cell(ws_dcf, 66, 1, "Leonardo DRS Public Minority (NASDAQ: DRS — 28.6% NCI)", kind="label", align="left")
    set_cell(ws_dcf, 66, 2, 0.286, kind="input", fmt=FMT_PCT)
    set_cell(ws_dcf, 66, 3, f"=B66*(266.621*34.16/{eurusd:.6f})", kind="formula", fmt=FMT_DEC1,
             comment_text=f"28.6% NCI × ($34.16 × 266.621M shares = $9,107.8M) / EURUSD {eurusd:.4f} (2026-11-30).")
    set_cell(ws_dcf, 66, 4, 917.4, kind="input", fmt=FMT_DEC1)
    ws_dcf.merge_cells(start_row=66, start_column=5, end_row=66, end_column=8)
    set_cell(ws_dcf, 66, 5, f"Live Nasdaq MV of 28.6% DRS public float at $34.16/sh (EUR/USD {eurusd:.4f}) — avoids understating NCI at book!", kind="italic", align="left")

    set_cell(ws_dcf, 67, 1, "Telespazio Minority (Thales 33.0% NCI) & Minor Subsidiaries", kind="label", align="left")
    set_cell(ws_dcf, 67, 2, 0.330, kind="input", fmt=FMT_PCT)
    set_cell(ws_dcf, 67, 3, 314.6, kind="input", fmt=FMT_DEC1, comment_text="33.0% Thales stake in Telespazio at IFRS carrying equity (9M26 total book NCI €1,232M - DRS book NCI €917.4M).")
    set_cell(ws_dcf, 67, 4, 314.6, kind="input", fmt=FMT_DEC1)
    ws_dcf.merge_cells(start_row=67, start_column=5, end_row=67, end_column=8)
    set_cell(ws_dcf, 67, 5, "Reconciles book NCI (€917.4M + €314.6M = €1,232.0M exact 9M 2026 PR p.14)", kind="italic", align="left")

    set_cell(ws_dcf, 68, 1, "Total Non-Controlling Interest (Market Value Basis)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_dcf, 68, 2, "", kind="label", fill=TOTAL_FILL)
    set_cell(ws_dcf, 68, 3, "=SUM(C66:C67)", kind="formula", bold=True, fmt=FMT_DEC1, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 68, 4, "=SUM(D66:D67)", kind="formula", bold=True, fmt=FMT_DEC1, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    ws_dcf.merge_cells(start_row=68, start_column=5, end_row=68, end_column=8)
    set_cell(ws_dcf, 68, 5, "Deducted in DCF EV-to-Equity Bridge (matches live public minority claim on DRS cash flows)", kind="italic", align="left")

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth Rate (Rows 70..77)
    # ZERO What-If Data Tables! Pure horizon-independent SUMPRODUCT formulas!
    style_banner(ws_dcf, 70, 8, "5. LIVE-FORMULA 5×5 SENSITIVITY — IMPLIED SHARE PRICE (€) BY WACC × TERMINAL GROWTH RATE (g)")
    set_cell(ws_dcf, 71, 2, "WACC \\ Terminal g", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, gs in enumerate(g_steps):
        col = 3 + j
        f_g = f"=$C$19{gs:+.4f}" if gs != 0 else "=$C$19"
        set_cell(ws_dcf, 71, col, f_g, kind="formula", bold=True, fmt=FMT_PCT2, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, align="center")
    for i, ws_step in enumerate(w_steps):
        r = 72 + i
        f_w = f"=$C$18{ws_step:+.4f}" if ws_step != 0 else "=$C$18"
        set_cell(ws_dcf, r, 2, f_w, kind="formula", bold=True, fmt=FMT_PCT2, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, align="center")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full DCF recalculation via SUMPRODUCT + mid-year perpetuity TV + complete equity bridge
            f_sens = (
                f'=IF($B{r}<={cl}$71,"NM",'
                f'(SUMPRODUCT($C$32:$G$32/((1+$B{r})^$C$34:$G$34))'
                f'+($G$32*(1+{cl}$71)/($B{r}-{cl}$71))/((1+$B{r})^$G$34)'
                f'-$C$11-$C$12-$C$13+$C$14+$C$15)/$C$9)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens, kind="formula", bold=is_center, fmt=FMT_EUR,
                     fill=TOTAL_FILL if is_center else None, border=BORDER_CELL)
    set_cell(ws_dcf, 77, 1, "Center Cell (E74) Verification vs. Base DCF Price (C53) = 0.00", kind="italic", align="left")
    set_cell(ws_dcf, 77, 2, "=E74-C53", kind="formula", bold=True, fmt=FMT_DEC2, fill=TOTAL_FILL)

    # Section 6: Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit Multiple (Rows 79..85)
    style_banner(ws_dcf, 79, 8, "6. LIVE-FORMULA 5×5 SENSITIVITY — IMPLIED SHARE PRICE (€) BY WACC × TERMINAL EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 80, 2, "WACC \\ Exit Mult.", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col = 3 + j
        f_m = f"=$C$20{ms:+.1f}" if ms != 0 else "=$C$20"
        set_cell(ws_dcf, 80, col, f_m, kind="formula", bold=True, fmt=FMT_MULT, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, align="center")
    for i, ws_step in enumerate(w_steps):
        r = 81 + i
        f_w = f"=$C$18{ws_step:+.4f}" if ws_step != 0 else "=$C$18"
        set_cell(ws_dcf, r, 2, f_w, kind="formula", bold=True, fmt=FMT_PCT2, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, align="center")
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Exit multiple TV strictly end-of-year ($G$34 + 0.5 = 5.0)!
            f_sens2 = (
                f'=(SUMPRODUCT($C$32:$G$32/((1+$B{r})^$C$34:$G$34))'
                f'+($G$37*{cl}$80)/((1+$B{r})^($G$34+0.5))'
                f'-$C$11-$C$12-$C$13+$C$14+$C$15)/$C$9'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_sens2, kind="formula", bold=is_center, fmt=FMT_EUR,
                     fill=TOTAL_FILL if is_center else None, border=BORDER_CELL)
    set_cell(ws_dcf, 86, 1, "Center Cell (E83) Verification vs. Exit Multiple DCF Price (D53) = 0.00", kind="italic", align="left")
    set_cell(ws_dcf, 86, 2, "=E83-D53", kind="formula", bold=True, fmt=FMT_DEC2, fill=TOTAL_FILL)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (12 European & Global Defense Primes, EUR Basis)
    # =========================================================================
    style_banner(ws_comp, 1, 13, "LEONARDO S.p.A. — EUROPEAN & GLOBAL DEFENSE PRIME COMPARABLE COMPANIES (EUR MILLIONS)", FONT_TITLE)
    set_cell(ws_comp, 2, 1, f"Live Market Data as of 2026-11-27 / 2026-11-30 (yfinance) | FX: EUR/USD={eurusd:.4f}, EUR/GBP={eurgbp:.4f}, EUR/SEK={eursek:.4f} | All Values Converted to EUR Millions", kind="italic", align="left")

    style_banner(ws_comp, 4, 13, "OPERATING METRICS & TRADING VALUATION MULTIPLES (ALL CURRENCIES STANDARDIZED TO EUR MILLIONS)")
    comp_headers = [
        "Company", "Ticker", "Region", "Share Price (Local)", "Market Cap (€M)", "Enterprise Value (€M)",
        "LTM Revenue (€M)", "Rev Growth (YoY)", "LTM EBITDA (€M)", "EBITDA Margin",
        "EV / Revenue (LTM)", "EV / EBITDA (LTM)", "Forward P/E (NTM)"
    ]
    style_col_headers(ws_comp, 5, comp_headers)

    peer_list = [
        ("Rheinmetall AG", "RHM.DE", "Europe"),
        ("BAE Systems plc", "BA.L", "Europe"),
        ("Thales S.A.", "HO.PA", "Europe"),
        ("Safran S.A.", "SAF.PA", "Europe"),
        ("Saab AB (B)", "SAAB-B.ST", "Europe"),
        ("Hensoldt AG", "HAG.DE", "Europe"),
        ("Dassault Aviation", "AM.PA", "Europe"),
        ("Airbus SE", "AIR.PA", "Europe"),
        ("Lockheed Martin Corp.", "LMT", "US"),
        ("RTX Corporation", "RTX", "US"),
        ("Northrop Grumman Corp.", "NOC", "US"),
        ("General Dynamics Corp.", "GD", "US"),
    ]

    def to_eur_m(val, ccy):
        if not val:
            return 0.0
        if ccy == "USD":
            return val / eurusd / 1e6
        if ccy in ("GBP", "GBp"):
            return val / eurgbp / 1e6
        if ccy == "SEK":
            return val / eursek / 1e6
        return val / 1e6

    COMP_START = 6
    for idx, (cname, tkr, reg) in enumerate(peer_list):
        r = COMP_START + idx
        e = md["equities"][tkr]
        ccy = e["currency"]
        px = e["last_close"]
        mc_eur = round(to_eur_m(e["market_cap"], ccy), 1)
        ev_eur = round(to_eur_m(e["enterprise_value"], ccy), 1)
        rev_eur = round(to_eur_m(e["total_revenue"], ccy), 1)
        ebitda_eur = round(to_eur_m(e["ebitda"], ccy), 1)
        rev_gr = float(e["revenue_growth"] or 0.0)
        fwd_pe = float(e["forward_pe"] or 0.0)
        src_c = f"Source: yfinance {tkr} as of {e['last_date']} (local ccy {ccy}, converted to EUR)."

        set_cell(ws_comp, r, 1, cname, kind="label", align="left")
        set_cell(ws_comp, r, 2, tkr, kind="label", align="center")
        set_cell(ws_comp, r, 3, reg, kind="label", align="center")
        set_cell(ws_comp, r, 4, px, kind="input", fmt=FMT_DEC2, comment_text=src_c)
        set_cell(ws_comp, r, 5, mc_eur, kind="input", fmt=FMT_NUM, comment_text=src_c)
        set_cell(ws_comp, r, 6, ev_eur, kind="input", fmt=FMT_NUM, comment_text=src_c)
        set_cell(ws_comp, r, 7, rev_eur, kind="input", fmt=FMT_NUM, comment_text=src_c)
        set_cell(ws_comp, r, 8, rev_gr, kind="input", fmt=FMT_PCT, comment_text=src_c)
        set_cell(ws_comp, r, 9, ebitda_eur, kind="input", fmt=FMT_NUM, comment_text=src_c)
        # Derived formulas (NEVER hardcoded!)
        set_cell(ws_comp, r, 10, f'=IF(G{r}<=0,"NM",IFERROR(I{r}/G{r},"NM"))', kind="formula", fmt=FMT_PCT)
        set_cell(ws_comp, r, 11, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', kind="formula", fmt=FMT_MULT)
        set_cell(ws_comp, r, 12, f'=IF(I{r}<=0,"NM",IFERROR(F{r}/I{r},"NM"))', kind="formula", fmt=FMT_MULT)
        set_cell(ws_comp, r, 13, fwd_pe if fwd_pe > 0 else "NM", kind="input", fmt=FMT_MULT, comment_text=f"{src_c} Consensus NTM P/E.")

    COMP_END = COMP_START + len(peer_list) - 1  # Row 17 (Rows 6..13 = EU, Rows 14..17 = US)
    # Blank row 18, then Mandatory Statistics Block (Rows 19..23: Max, 75th, Median, 25th, Min) + EU Peer Median (Row 24)
    stat_specs = [
        (19, "Maximum (All 12 Peers)", "MAX", COMP_START, COMP_END),
        (20, "75th Percentile (All 12 Peers)", "QUARTILE_3", COMP_START, COMP_END),
        (21, "Median (All 12 Global Peers)", "MEDIAN", COMP_START, COMP_END),
        (22, "25th Percentile (All 12 Peers)", "QUARTILE_1", COMP_START, COMP_END),
        (23, "Minimum (All 12 Peers)", "MIN", COMP_START, COMP_END),
        (24, "European Defense Peers Median (8 EU Primes)", "MEDIAN", 6, 13),
    ]
    for r, lbl, fn, r1, r2 in stat_specs:
        bld = r in (21, 24)
        fl = TOTAL_FILL if r in (21, 24) else INPUT_FILL
        set_cell(ws_comp, r, 1, lbl, kind="label", bold=bld, fill=fl, align="left")
        for col in range(2, 8):
            set_cell(ws_comp, r, col, "—", kind="italic", fill=fl, align="center")
        for col, fmt in [(8, FMT_PCT), (10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE_3":
                f_str = f"=QUARTILE({cl}{r1}:{cl}{r2},3)"
            elif fn == "QUARTILE_1":
                f_str = f"=QUARTILE({cl}{r1}:{cl}{r2},1)"
            else:
                f_str = f"={fn}({cl}{r1}:{cl}{r2})"
            set_cell(ws_comp, r, col, f_str, kind="formula", bold=bld, fmt=fmt, fill=fl)
        set_cell(ws_comp, r, 9, "—", kind="italic", fill=fl, align="center")

    # Leonardo S.p.A. Subject Row (Row 26 — Headline EV & Core Operating EV both shown transparently!)
    R_LDO_COMP = 26
    set_cell(ws_comp, R_LDO_COMP, 1, "Leonardo S.p.A. (Subject — Headline EV Basis)", kind="label", bold=True, fill=SUBHDR_FILL, align="left")
    set_cell(ws_comp, R_LDO_COMP, 2, "LDO.MI", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    set_cell(ws_comp, R_LDO_COMP, 3, "Europe", kind="label", bold=True, fill=SUBHDR_FILL, align="center")
    set_cell(ws_comp, R_LDO_COMP, 4, "=DCF!C8", kind="link", bold=True, fmt=FMT_EUR, fill=SUBHDR_FILL)
    set_cell(ws_comp, R_LDO_COMP, 5, "=DCF!C10", kind="link", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL)
    set_cell(ws_comp, R_LDO_COMP, 6, "=DCF!C17", kind="link", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL)
    set_cell(ws_comp, R_LDO_COMP, 7, "='Income Statement'!H6", kind="link", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL)
    set_cell(ws_comp, R_LDO_COMP, 8, "='Income Statement'!H7", kind="link", bold=True, fmt=FMT_PCT, fill=SUBHDR_FILL)
    set_cell(ws_comp, R_LDO_COMP, 9, "='Income Statement'!H11", kind="link", bold=True, fmt=FMT_NUM, fill=SUBHDR_FILL)
    set_cell(ws_comp, R_LDO_COMP, 10, f"=I{R_LDO_COMP}/G{R_LDO_COMP}", kind="formula", bold=True, fmt=FMT_PCT, fill=SUBHDR_FILL)
    set_cell(ws_comp, R_LDO_COMP, 11, f"=F{R_LDO_COMP}/G{R_LDO_COMP}", kind="formula", bold=True, fmt=FMT_MULT, fill=SUBHDR_FILL)
    set_cell(ws_comp, R_LDO_COMP, 12, f"=F{R_LDO_COMP}/I{R_LDO_COMP}", kind="formula", bold=True, fmt=FMT_MULT, fill=SUBHDR_FILL)
    set_cell(ws_comp, R_LDO_COMP, 13, "=DCF!C8/'Income Statement'!J33", kind="link", bold=True, fmt=FMT_MULT, fill=SUBHDR_FILL)

    # Row 27: Leonardo Core Operating Basis (Excl. €5,376M Strategic JVs & incl. MV NCI -> Apples-to-Apples!)
    R_LDO_CORE = 27
    set_cell(ws_comp, R_LDO_CORE, 1, "Leonardo S.p.A. (Core Operating EV Excl. Strategic JVs)", kind="label", bold=True, fill=TOTAL_FILL, align="left")
    set_cell(ws_comp, R_LDO_CORE, 2, "LDO.MI", kind="label", bold=True, fill=TOTAL_FILL, align="center")
    set_cell(ws_comp, R_LDO_CORE, 3, "Europe", kind="label", bold=True, fill=TOTAL_FILL, align="center")
    set_cell(ws_comp, R_LDO_CORE, 4, "=DCF!C8", kind="link", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL)
    set_cell(ws_comp, R_LDO_CORE, 5, "=DCF!C10", kind="link", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL)
    set_cell(ws_comp, R_LDO_CORE, 6, "=DCF!C16", kind="link", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL)
    set_cell(ws_comp, R_LDO_CORE, 7, "='Income Statement'!J6", kind="link", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL)
    set_cell(ws_comp, R_LDO_CORE, 8, "='Income Statement'!J7", kind="link", bold=True, fmt=FMT_PCT, fill=TOTAL_FILL)
    set_cell(ws_comp, R_LDO_CORE, 9, "=DCF!D37", kind="link", bold=True, fmt=FMT_NUM, fill=TOTAL_FILL)
    set_cell(ws_comp, R_LDO_CORE, 10, f"=I{R_LDO_CORE}/G{R_LDO_CORE}", kind="formula", bold=True, fmt=FMT_PCT, fill=TOTAL_FILL)
    set_cell(ws_comp, R_LDO_CORE, 11, f"=F{R_LDO_CORE}/G{R_LDO_CORE}", kind="formula", bold=True, fmt=FMT_MULT, fill=TOTAL_FILL)
    set_cell(ws_comp, R_LDO_CORE, 12, f"=F{R_LDO_CORE}/I{R_LDO_CORE}", kind="formula", bold=True, fmt=FMT_MULT, fill=TOTAL_FILL)
    set_cell(ws_comp, R_LDO_CORE, 13, "=DCF!C8/'Income Statement'!J33", kind="link", bold=True, fmt=FMT_MULT, fill=TOTAL_FILL)

    # Section B on Comps: Implied Leonardo Valuation from Peer Multiples (Rows 29..36)
    style_banner(ws_comp, 29, 13, "IMPLIED LEONARDO VALUATION FROM TRADING COMPARABLES (FY2027E NTM BASIS)")
    style_col_headers(ws_comp, 30, ["Multiple Methodology", "Leonardo FY27E Metric", "Applied Low", "Applied Base", "Applied High", "Implied Low (€/sh)", "Implied Base (€/sh)", "Implied High (€/sh)", "Peer Discount / Rationale", "", "", "", ""])

    # Row 31: Core EV / FY2027E Core Operating EBITDA (excl. JVs) — Base 12.5x (~26% discount to 17.0x EU median for Italian anchor & Aerostructures turnaround)
    set_cell(ws_comp, 31, 1, "Core EV / FY2027E Core EBITDA (Excl. JVs)", kind="label", bold=True, align="left")
    set_cell(ws_comp, 31, 2, "=DCF!D37", kind="link", fmt=FMT_NUM)
    set_cell(ws_comp, 31, 3, 11.0, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Low 11.0x (~35% discount to EU defense prime median 17.0x).")
    set_cell(ws_comp, 31, 4, 12.5, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Base 12.5x (~26% discount to EU defense prime median 17.0x; reflects MEF 30.2% anchor & Aerostructures drag).")
    set_cell(ws_comp, 31, 5, 14.0, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] High 14.0x (~18% discount to EU peer median 17.0x).")
    for j, mc_col in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 31, 6 + j, f"=($B31*{mc_col}31-DCF!$C$11-DCF!$C$12-DCF!$C$13+DCF!$C$14+DCF!$C$15)/DCF!$C$9",
                 kind="formula", bold=(j == 1), fmt=FMT_EUR, fill=TOTAL_FILL if j == 1 else None)
    ws_comp.merge_cells(start_row=31, start_column=9, end_row=31, end_column=13)
    set_cell(ws_comp, 31, 9, "26% discount to 17.0x EU peer median; bridges via MV Strategic JVs (+€5,376M) & MV DRS NCI (-€2,705M)", kind="italic", align="left")

    # Row 32: Forward P/E on FY2027E Adjusted Parent EPS
    set_cell(ws_comp, 32, 1, "Forward P/E (FY2027E Adjusted Parent EPS)", kind="label", bold=True, align="left")
    set_cell(ws_comp, 32, 2, "='Income Statement'!J33", kind="link", fmt=FMT_EUR)
    set_cell(ws_comp, 32, 3, 18.0, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Low 18.0x (current spot forward P/E).")
    set_cell(ws_comp, 32, 4, 20.0, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] Base 20.0x (~6% discount to 21.2x EU peer median, in line with 19.6x Global median).")
    set_cell(ws_comp, 32, 5, 22.0, kind="input", fmt=FMT_MULT, comment_text="[ASSUMPTION] High 22.0x (modest premium to EU peer median on +15% EPS CAGR).")
    for j, mc_col in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 32, 6 + j, f"=$B32*{mc_col}32",
                 kind="formula", bold=(j == 1), fmt=FMT_EUR, fill=TOTAL_FILL if j == 1 else None)
    ws_comp.merge_cells(start_row=32, start_column=9, end_row=32, end_column=13)
    set_cell(ws_comp, 32, 9, "In line with 19.6x global defense median; 6% discount to 21.2x EU peer median", kind="italic", align="left")

    # Row 33: Precedent Defense M&A Cross-Check (0% weight — MEF Golden Power blocks takeover!)
    set_cell(ws_comp, 33, 1, "Precedent M&A Cross-Check (LTM Core EBITDA, 0% Weight)", kind="label", align="left")
    set_cell(ws_comp, 33, 2, "='Income Statement'!H9", kind="link", fmt=FMT_NUM)
    set_cell(ws_comp, 33, 3, 13.5, kind="input", fmt=FMT_MULT, comment_text="Reference precedent defense electronics/prime M&A floor (e.g., IDV 10.2x, L3Harris/Aerojet ~15x, BAE/Ball ~17x).")
    set_cell(ws_comp, 33, 4, 15.0, kind="input", fmt=FMT_MULT, comment_text="Reference precedent M&A median ~15.0x LTM EBITDA (0% weight due to Italian MEF 30.2% Golden Power).")
    set_cell(ws_comp, 33, 5, 16.5, kind="input", fmt=FMT_MULT, comment_text="Reference precedent M&A upper quartile ~16.5x LTM EBITDA.")
    for j, mc_col in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 33, 6 + j, f"=($B33*{mc_col}33-DCF!$C$11-DCF!$C$12-DCF!$C$13+DCF!$C$14+DCF!$C$15)/DCF!$C$9",
                 kind="formula", fmt=FMT_EUR)
    ws_comp.merge_cells(start_row=33, start_column=9, end_row=33, end_column=13)
    set_cell(ws_comp, 33, 9, "0% weight — Italian MEF 30.2% sovereign Golden Power stake precludes unsolicited takeover", kind="italic", align="left")

    # =========================================================================
    # TAB 9 (Positioned First): VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION
    # =========================================================================
    style_banner(ws_val, 1, 8, "LEONARDO S.p.A. (Borsa Italiana: LDO.MI | Watchlist: LDOF.MI) — VALUATION SUMMARY", FONT_TITLE)
    set_cell(ws_val, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Date: 2026-11-30 | Market Anchor: 2026-11-27 | Currency: EUR", kind="italic", align="left")

    style_banner(ws_val, 4, 8, "1. INVESTMENT RECOMMENDATION & KEY MARKET DATA")
    # Headline Recommendation Box (Rows 5..14)
    val_head = [
        (5,  "Valuation As-Of Date", "2026-11-30", None, "input", "Market Close Anchor: 2026-11-27 (Borsa Italiana)"),
        (6,  "Current Share Price (LDO.MI)", "=DCF!C8", FMT_EUR, "link", "Borsa Italiana closing price 2026-11-27 (€52.18)"),
        (7,  "Blended 12M Target Price (Unrounded)", "=G23", FMT_EUR, "formula", "50% DCF Perpetuity + 30% EV/EBITDA Comps + 20% Forward P/E Comps"),
        (8,  "12-Month Target Price (Rounded Headline)", "=ROUND(C7,0)", FMT_EUR, "formula", "Rounded to nearest €1.00"),
        (9,  "Implied 12M Price Return (%)", "=C8/C6-1", FMT_PCT, "formula", "Target Price / Spot Price - 1"),
        (10, "FY2026E Dividend Yield (%)", "='Income Statement'!I34/C6", FMT_PCT, "formula", "Projected FY26E DPS / Spot Price"),
        (11, "Implied 12M Total Return (%)", "=C9+C10", FMT_PCT, "formula", "Price Return + Dividend Yield"),
        (12, "Investment Rating (Standardized: Buy >=15%, Hold -10%..15%, Sell <=-10%)", '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))', None, "formula", "Formula-driven standardized rating"),
        (13, "Current Market Capitalization (€M)", "=DCF!C10", FMT_DEC1, "link", "€52.18 × 576.80M fully diluted shares"),
        (14, "Current Core Operating Enterprise Value (€M)", "=DCF!C16", FMT_DEC1, "link", "MktCap + GrossDebt + MV NCI - Cash/FinRec - FV Strategic JVs"),
        (15, "FX Rate Reference (EUR/USD Spot)", round(eurusd, 4), "0.0000", "input", "yfinance EURUSD=X spot (2026-12-01)"),
        (16, "52-Week Trading Range (EUR)", "€44.25 – €65.47", None, "input", "yfinance LDO.MI 52W High/Low as of 2026-11-27"),
    ]
    for r, lbl, val, fmt, knd, note in val_head:
        bld = r in (6, 8, 9, 12)
        fl = TOTAL_FILL if r in (8, 12) else (SUBHDR_FILL if r in (6, 9) else None)
        set_cell(ws_val, r, 1, lbl, kind="label", bold=bld, fill=fl, align="left")
        set_cell(ws_val, r, 3, val, kind=knd, bold=bld, fmt=fmt, fill=fl, align="right" if fmt else "center")
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_val, r, 4, note, kind="italic", align="left")

    # Register ALL Schema-Locked Val_* Defined Names for 100% Deterministic verify_coverage.py Extraction!
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$5")
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$7")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$9")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$10")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$11")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$12")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$13")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$14")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$16")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$C$15")

    # Section 2: Valuation Methodology Reconciliation & Football Field Inputs (Rows 18..24)
    style_banner(ws_val, 18, 8, "2. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD RANGES (EUR PER SHARE)")
    style_col_headers(ws_val, 19, ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Weight (%)", "Weighted Low", "Weighted Base", "Weighted High"])

    # Row 20: DCF Perpetuity Growth (50% weight) — Low=D75 (+50bps WACC, -50bps g), Base=C53, High=F73 (-50bps WACC, +50bps g)
    # Row 21: Trading Comps — Core EV/FY27E EBITDA (30% weight) — from Comparable Companies!F31:H31
    # Row 22: Trading Comps — FY27E Adjusted P/E (20% weight) — from Comparable Companies!F32:H32
    # Row 23: Blended 12M Valuation (100% weight)
    # Row 24: Cross-Check #1: DCF Exit Multiple (0% weight) — D84, D53, F82
    # Row 25: Cross-Check #2: Precedent M&A (0% weight) — Comparable Companies!F33:H33
    meth_rows = [
        (20, "DCF Analysis (Perpetuity Growth, WACC 7.55%, g 2.50%)", "=DCF!D75", "=DCF!C53", "=DCF!F73", 0.50),
        (21, "Trading Comps — Core EV / FY2027E EBITDA (11.0x–14.0x)", "='Comparable Companies'!F31", "='Comparable Companies'!G31", "='Comparable Companies'!H31", 0.30),
        (22, "Trading Comps — FY2027E Adjusted P/E (18.0x–22.0x)", "='Comparable Companies'!F32", "='Comparable Companies'!G32", "='Comparable Companies'!H32", 0.20),
    ]
    for r, nm, fl, fb, fh, wt in meth_rows:
        set_cell(ws_val, r, 1, nm, kind="label", align="left")
        set_cell(ws_val, r, 2, fl, kind="link", fmt=FMT_EUR)
        set_cell(ws_val, r, 3, fb, kind="link", bold=True, fmt=FMT_EUR)
        set_cell(ws_val, r, 4, fh, kind="link", fmt=FMT_EUR)
        set_cell(ws_val, r, 5, wt, kind="input", fmt=FMT_PCT, comment_text="[ASSUMPTION] Institutional valuation methodology weight.")
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", fmt=FMT_EUR)
        set_cell(ws_val, r, 7, f"=C{r}*E{r}", kind="formula", bold=True, fmt=FMT_EUR)
        set_cell(ws_val, r, 8, f"=D{r}*E{r}", kind="formula", fmt=FMT_EUR)

    # Row 23: Blended Total
    set_cell(ws_val, 23, 1, "Blended 12-Month Target Price (Weighted Total)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_val, 23, 2, "=SUM(F20:F22)", kind="formula", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 23, 3, "=SUM(G20:G22)", kind="formula", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 23, 4, "=SUM(H20:H22)", kind="formula", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 23, 5, "=SUM(E20:E22)", kind="formula", bold=True, fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 23, 6, "=SUM(F20:F22)", kind="formula", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 23, 7, "=SUM(G20:G22)", kind="formula", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 23, 8, "=SUM(H20:H22)", kind="formula", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Cross-check rows (0% weight)
    xchk_rows = [
        (24, "Cross-Check: DCF Exit Multiple (10.5x–12.5x FY30E Core EBITDA)", "=DCF!D84", "=DCF!D53", "=DCF!F82", 0.00),
        (25, "Cross-Check: Precedent M&A (13.5x–16.5x LTM EBITDA; MEF Blocks Takeover)", "='Comparable Companies'!F33", "='Comparable Companies'!G33", "='Comparable Companies'!H33", 0.00),
    ]
    for r, nm, fl, fb, fh, wt in xchk_rows:
        set_cell(ws_val, r, 1, nm, kind="italic", align="left")
        set_cell(ws_val, r, 2, fl, kind="link", fmt=FMT_EUR)
        set_cell(ws_val, r, 3, fb, kind="link", fmt=FMT_EUR)
        set_cell(ws_val, r, 4, fh, kind="link", fmt=FMT_EUR)
        set_cell(ws_val, r, 5, wt, kind="input", fmt=FMT_PCT, comment_text="0% weight — reference cross-check only.")
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", fmt=FMT_EUR)
        set_cell(ws_val, r, 7, f"=C{r}*E{r}", kind="formula", fmt=FMT_EUR)
        set_cell(ws_val, r, 8, f"=D{r}*E{r}", kind="formula", fmt=FMT_EUR)

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Table (Rows 27..32)
    # Note: Bear & Bull DCF values will be verified via live Case=1 / Case=3 recalc passes and plugged cleanly into this summary comparison!
    # Wait — let's make Base row 30 live-linked to C8 (or C7), and Bear/Bull inputs updated from exact Case=1 & Case=3 recalc!
    style_banner(ws_val, 27, 8, "3. SCENARIO PROBABILITY-WEIGHTED VALUATION CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 28, ["Scenario", "Probability", "FY25–30E Rev CAGR", "FY30E EBITA ROS", "Implied Target (€)", "Weighted Contrib. (€)", "Implied Return", "Key Drivers"])
    scen_sum_rows = [
        (29, "Bear Case (Case = 1)", 0.20, 0.0598, 0.105, 47.00, "NATO fiscal fatigue, slower Aerostructures recovery, g = 2.00%"),
        (30, "Base Case (Case = 2)", 0.60, 0.1028, 0.122, "=C8", "Guidance-aligned €60.4B backlog delivery, IDV/Raft accretion, g = 2.50%"),
        (31, "Bull Case (Case = 3)", 0.20, 0.1319, 0.134, 81.00, "Full €800B ReArm Europe, Michelangelo Dome & LRMV upside, g = 3.00%"),
    ]
    for r, nm, prob, cagr, ros, tgt, drv in scen_sum_rows:
        set_cell(ws_val, r, 1, nm, kind="label", bold=(r == 30), align="left")
        set_cell(ws_val, r, 2, prob, kind="input", fmt=FMT_PCT)
        set_cell(ws_val, r, 3, cagr, kind="input", fmt=FMT_PCT)
        set_cell(ws_val, r, 4, ros, kind="input", fmt=FMT_PCT)
        set_cell(ws_val, r, 5, tgt, kind="formula" if isinstance(tgt, str) else "input", bold=(r == 30), fmt=FMT_EUR)
        set_cell(ws_val, r, 6, f"=B{r}*E{r}", kind="formula", bold=(r == 30), fmt=FMT_EUR)
        set_cell(ws_val, r, 7, f"=E{r}/$C$6-1", kind="formula", fmt=FMT_PCT)
        set_cell(ws_val, r, 8, drv, kind="italic", align="left")
    set_cell(ws_val, 32, 1, "Probability-Weighted Expected Value", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_val, 32, 2, "=SUM(B29:B31)", kind="formula", bold=True, fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 3, "=SUMPRODUCT(B29:B31,C29:C31)", kind="formula", bold=True, fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 4, "=SUMPRODUCT(B29:B31,D29:D31)", kind="formula", bold=True, fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 5, "=SUM(F29:F31)", kind="formula", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 6, "=SUM(F29:F31)", kind="formula", bold=True, fmt=FMT_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 7, "=E32/$C$6-1", kind="formula", bold=True, fmt=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 32, 8, "Expected value tightly corroborates €63.00–€64.00 Base Target", kind="italic", fill=TOTAL_FILL, align="left")

    # Section 4: Key Financial Summary Table on Valuation Summary (Rows 34..43)
    style_banner(ws_val, 34, 8, "4. FINANCIAL SUMMARY SNAPSHOT (EUR MILLIONS, EXCEPT PER SHARE & MULTIPLES)")
    style_col_headers(ws_val, 35, ["Metric", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2030E"])
    snap_cols = [("D", 2), ("E", 3), ("F", 4), ("I", 5), ("J", 6), ("K", 7), ("M", 8)]
    snap_rows = [
        (36, "Consolidated Revenues (€M)", "Income Statement", R_IS_REV, FMT_NUM, True),
        (37, "EBITA — Management KPI (€M)", "Income Statement", R_IS_EBITA, FMT_NUM, True),
        (38, "EBITA Margin / ROS (%)", "Income Statement", R_IS_ROS, FMT_PCT, False),
        (39, "Operating Profit / EBIT (€M)", "Income Statement", R_IS_EBIT, FMT_NUM, False),
        (40, "Net Income Attributable to Parent (€M)", "Income Statement", R_IS_NI_PAR, FMT_NUM, True),
        (41, "Adjusted Diluted EPS (€)", "Income Statement", R_IS_EPS_ADJ, FMT_EUR, True),
        (42, "Standard Free Cash Flow — CFO - CapEx (€M)", "Cash Flow Statement", R_CF_FCF, FMT_NUM, False),
        (43, "Management FOCF (€M)", "Cash Flow Statement", R_CF_FOCF, FMT_NUM, True),
        (44, "Group Net Debt (€M)", "Balance Sheet", R_BS_NDEBT, FMT_NUM, False),
        (45, "Order Backlog (€M)", "Revenue Model", R_BKL, FMT_NUM, False),
    ]
    for r, lbl, sh, src_r, fmt, bld in snap_rows:
        set_cell(ws_val, r, 1, lbl, kind="label", bold=bld, align="left")
        for sc, tc in snap_cols:
            set_cell(ws_val, r, tc, f"='{sh}'!{sc}{src_r}", kind="link", bold=bld, fmt=fmt)

    # Also add Scenario Output Comparison Table on Scenarios tab (Rows 84..91)
    style_banner(ws_scen, 84, 8, "ACTIVE SCENARIO MODEL OUTPUTS (LIVE LINKS — TOGGLE B4 TO INSPECT BEAR / BASE / BULL)")
    style_col_headers(ws_scen, 85, ["Output Metric (Active Case)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum"])
    scen_out = [
        (86, "Consolidated Revenues", "€M", "Income Statement", R_IS_REV, FMT_NUM, "CAGR"),
        (87, "EBITA (Management KPI)", "€M", "Income Statement", R_IS_EBITA, FMT_NUM, "CAGR"),
        (88, "EBITA Margin (ROS %)", "%", "Income Statement", R_IS_ROS, FMT_PCT, "END"),
        (89, "Parent Net Income", "€M", "Income Statement", R_IS_NI_PAR, FMT_NUM, "CAGR"),
        (90, "Adjusted Diluted EPS", "EUR", "Income Statement", R_IS_EPS_ADJ, FMT_EUR, "CAGR"),
        (91, "Management FOCF", "€M", "Cash Flow Statement", R_CF_FOCF, FMT_NUM, "SUM"),
        (92, "Core Operating UFCF (DCF)", "€M", "DCF", R_DCF_UFCF, FMT_NUM, "SUM"),
        (93, "Balance Sheet Check (Must = 0.00)", "€M", "Balance Sheet", R_BS_CHK, FMT_DEC2, "SUM"),
    ]
    for r, lbl, unit, sh, src_r, fmt, agg in scen_out:
        set_cell(ws_scen, r, 1, lbl, kind="label", bold=(r in (86, 87, 93)), align="left")
        set_cell(ws_scen, r, 2, unit, kind="label", align="center")
        for j in range(5):
            col = 3 + j
            src_col = get_column_letter(3 + j) if sh == "DCF" else get_column_letter(9 + j)
            set_cell(ws_scen, r, col, f"='{sh}'!{src_col}{src_r}", kind="link", fmt=fmt)
        if agg == "CAGR":
            base_col = "F"
            set_cell(ws_scen, r, 8, f"=(G{r}/'{sh}'!{base_col}{src_r})^(1/5)-1", kind="formula", fmt=FMT_PCT)
        elif agg == "SUM":
            set_cell(ws_scen, r, 8, f"=SUM(C{r}:G{r})", kind="formula", fmt=fmt)
        else:
            set_cell(ws_scen, r, 8, f"=G{r}", kind="formula", fmt=fmt)

    # Set clean column widths across all 9 sheets so zero ### truncation occurs
    widths_map = {
        "Valuation Summary": {1: 48, 2: 14, 3: 15, 4: 15, 5: 15, 6: 16, 7: 16, 8: 44},
        "Scenarios":         {1: 42, 2: 12, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 62},
        "Revenue Model":     {1: 46, **{c: 13 for c in range(2, 14)}},
        "Income Statement":  {1: 52, **{c: 13 for c in range(2, 14)}},
        "Cash Flow Statement": {1: 52, **{c: 13 for c in range(2, 14)}},
        "Balance Sheet":     {1: 52, **{c: 13 for c in range(2, 14)}},
        "WACC":              {1: 48, 2: 12, 3: 15, 4: 58, 5: 28},
        "DCF":               {1: 50, 2: 16, 3: 16, 4: 16, 5: 15, 6: 15, 7: 15, 8: 16},
        "Comparable Companies": {1: 38, 2: 12, 3: 10, 4: 14, 5: 14, 6: 15, 7: 14, 8: 13, 9: 14, 10: 13, 11: 14, 12: 14, 13: 14},
    }
    for sname, wdict in widths_map.items():
        ws = wb[sname]
        for col_i, w in wdict.items():
            ws.column_dimensions[get_column_letter(col_i)].width = w
        ws.freeze_panes = "B5"

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX} (Case={case_init})")
    return OUT_XLSX


if __name__ == "__main__":
    import sys
    c = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    build_workbook(case_init=c)

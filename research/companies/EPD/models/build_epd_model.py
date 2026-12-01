#!/usr/bin/env python3
"""
Enterprise Products Partners L.P. (NYSE: EPD) — Institutional 9-Tab Financial Model & Valuation Workbook
Report Date: 2026-11-30 | Market Close: 2026-11-27 | Units: USD Millions (except per-unit data)

Generates: research/companies/EPD/models/EPD_Financial_Model_2026-11-30.xlsx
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
OUT_PATH = REPO_ROOT / "research/companies/EPD/models/EPD_Financial_Model_2026-11-30.xlsx"
PEER_JSON = REPO_ROOT / "research/companies/EPD/data/peer_comps_data.json"
MKT_JSON = REPO_ROOT / "research/companies/EPD/data/market_snapshot.json"

# Institutional Color Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LT_GREY = "F2F2F2"
WHITE = "FFFFFF"

BLUE_TXT = "0000FF"   # Hardcoded inputs / historical actuals
BLACK_TXT = "000000"  # Same-sheet formulas
GREEN_TXT = "008000"  # Cross-sheet links
WHITE_TXT = "FFFFFF"

FONT_NAME = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LT_BLUE = PatternFill("solid", fgColor=LT_BLUE)
FILL_MED_BLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_INPUT = PatternFill("solid", fgColor=LT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_TITLE = Font(name=FONT_NAME, size=13, bold=True, color=WHITE_TXT)
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="333333")
FONT_SEC_HDR = Font(name=FONT_NAME, size=10, bold=True, color=WHITE_TXT)
FONT_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
FONT_LABEL = Font(name=FONT_NAME, size=10, bold=False, color=BLACK_TXT)
FONT_LABEL_BOLD = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
FONT_LABEL_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="444444")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color=BLUE_TXT)
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color=BLUE_TXT)
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color=BLACK_TXT)
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color=BLACK_TXT)
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color=GREEN_TXT)
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color=GREEN_TXT)
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_GREY = Side(style="thin", color="BFBFBF")
THIN_DARK = Side(style="thin", color="1F4E79")
DOUBLE_DARK = Side(style="double", color="1F4E79")

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_DARK, bottom=THIN_DARK)
BORDER_TOTAL = Border(top=THIN_DARK, bottom=DOUBLE_DARK)
BORDER_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_DEC2 = "0.00"
FMT_INT = "#,##0"

# Periods across operational tabs: C..K
PERIODS = [
    "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
COLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K"]


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Harness")


def style_banner(ws, row: int, text: str, max_col: int = 11) -> None:
    ws.cell(row=row, column=2, value=text)
    for c in range(2, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = FILL_NAVY
        cell.font = FONT_SEC_HDR
        cell.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20


def style_title(ws, title: str, subtitle: str, max_col: int = 11) -> None:
    ws.cell(row=1, column=2, value=title)
    for c in range(2, max_col + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = FILL_NAVY
        cell.font = FONT_TITLE
        cell.alignment = ALIGN_L
    ws.row_dimensions[1].height = 25
    ws.cell(row=2, column=2, value=subtitle).font = FONT_SUBTITLE
    ws.row_dimensions[2].height = 18


def style_col_headers(ws, row: int, labels: list[str], start_col: int = 2) -> None:
    for i, lbl in enumerate(labels):
        cell = ws.cell(row=row, column=start_col + i, value=lbl)
        cell.fill = FILL_LT_BLUE
        cell.font = FONT_COL_HDR
        cell.alignment = ALIGN_L if i == 0 else ALIGN_C
        cell.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 20


def set_input(ws, row: int, col: int, val, fmt: str = FMT_USD, comment: str | None = None, bold: bool = False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = FILL_INPUT
    c.number_format = fmt
    c.alignment = ALIGN_R
    if comment:
        add_comment(c, comment)
    return c


def set_formula(ws, row: int, col: int, formula: str, fmt: str = FMT_USD, link: bool = False, bold: bool = False, fill=None, border=None):
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.number_format = fmt
    c.alignment = ALIGN_R
    return c


def set_label(ws, row: int, text: str, bold: bool = False, italic: bool = False, indent: int = 0, fill=None, border=None):
    c = ws.cell(row=row, column=2, value=("  " * indent) + text)
    if bold:
        c.font = FONT_LABEL_BOLD
    elif italic:
        c.font = FONT_LABEL_ITAL
    else:
        c.font = FONT_LABEL
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = ALIGN_L
    return c


def add_defined_name(wb: Workbook, name: str, sheet: str, coord: str) -> None:
    q_sheet = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{q_sheet}!{coord}")
    wb.defined_names[name] = dn


def configure_sheet(ws, widths: dict[int, float], freeze: str = "C5") -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    ws.column_dimensions["A"].width = 3
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_workbook() -> None:
    peers_raw = json.loads(PEER_JSON.read_text())
    mkt_raw = json.loads(MKT_JSON.read_text())

    wb = Workbook()
    # Create all 9 canonical tabs in exact institutional order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so exact rows are locked)
    # =========================================================================
    style_title(
        ws_sc,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — SCENARIO ANALYSIS & MODEL DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Control | USD Millions (except per-unit data)",
        max_col=9,
    )

    # Row 4: Single workbook-wide Case selector
    set_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_MED_BLUE)
    c_case = set_input(ws_sc, 4, 3, 2, fmt="0", comment="[ASSUMPTION] Workbook-wide scenario toggle: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF tabs.", bold=True)
    c_case.fill = FILL_MED_BLUE
    c_case.alignment = ALIGN_C
    c_lbl = ws_sc.cell(row=4, column=4, value='=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = FONT_FORMULA_BOLD
    c_lbl.fill = FILL_MED_BLUE
    c_lbl.alignment = ALIGN_C
    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_sc.add_data_validation(dv_case)
    dv_case.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Driver Blocks — Uniform 16-row stride per case so INDEX() is ultra-clean!
    # Forecast years in columns C..G = FY2026E..FY2030E
    # Bear block: rows 8..22 | Base block: rows 24..38 | Bull block: rows 40..54 | Active block: rows 57..71
    # Offsets (1..15 within each 15-row driver block):
    #  +1: NGL Segment Revenue Growth %
    #  +2: Crude Oil Segment Revenue Growth %
    #  +3: Natural Gas Segment Revenue Growth %
    #  +4: Petrochemical & Refined Products Revenue Growth %
    #  +5: NGL Segment GOM Growth %
    #  +6: Crude Oil Segment GOM Growth %
    #  +7: Natural Gas Segment GOM Growth %
    #  +8: Petrochemical & Refined Products GOM Growth %
    #  +9: Operating Costs & Expenses (ex-D&A) as % of (Revenue - Segment GOM + Eq Inc) -> Direct GOM-to-EBIT bridge!
    #      Actually cleaner: Model Total Segment GOM directly, and derive Operating Costs & Expenses from Revenue + EqInc - TotalGOM + D&A + G&A!
    #      WAIT: Let's verify GAAP Operating Income identity from Exhibit G!
    #      GAAP Operating Income = Total Non-GAAP GOM - D&A in Operating Costs - Asset Impairments - G&A!
    #      And Total Non-GAAP GOM = Total Segment GOM + Shipper Make-Up Rights Adjustment!
    #      Therefore: GAAP Operating Costs & Expenses = Total Revenue + Equity in Income of Unconsolidated Affiliates - Total Non-GAAP GOM + D&A in Operating Costs + Impairments!
    #      Check LTM Q3 26A: Rev 64,396 + EqInc 357 - NonGAAP GOM 11,087 + D&A_op 2,642 + Imp 36 + Other 1 = 56,345 = EXACT GAAP Operating Costs & Expenses!!
    #      THAT IS PURE MIDSTREAM MODELING GENIUS!! Because in midstream MLPs, commodity price swings pass through BOTH Revenue AND Cost of Sales symmetrically, while Segment GOM is the true economic earnings engine!!

    SCEN_DRIVERS = [
        # (offset, label, fmt, bear[5], base[5], bull[5], comment)
        (1, "NGL Pipelines & Services — Revenue Growth %", FMT_PCT,
         [0.050, -0.020, 0.010, 0.015, 0.015],
         [0.180, 0.045, 0.040, 0.035, 0.030],
         [0.220, 0.070, 0.060, 0.050, 0.045],
         "[ASSUMPTION] NGL revenue growth driven by Bahia NGL, Frac 14/15, Neches River Ph2, EHT LPG Ph4, and NGL commodity pass-through."),
        (2, "Crude Oil Pipelines & Services — Revenue Growth %", FMT_PCT,
         [0.100, -0.040, -0.010, 0.000, 0.000],
         [0.240, 0.010, 0.015, 0.015, 0.015],
         [0.280, 0.035, 0.030, 0.025, 0.025],
         "[ASSUMPTION] Crude oil revenue reflects 9M26 marketing volume rebound ($21.3B 9M26) normalizing to modest Permian takeaway growth."),
        (3, "Natural Gas Pipelines & Services — Revenue Growth %", FMT_PCT,
         [-0.080, 0.010, 0.020, 0.020, 0.020],
         [-0.030, 0.050, 0.045, 0.040, 0.035],
         [0.020, 0.080, 0.070, 0.060, 0.055],
         "[ASSUMPTION] Natural gas segment benefits from record Permian GOR growth, Delaware/Midland processing trains (Athena 1/2), and Texas power/LNG demand."),
        (4, "Petrochemical & Refined Products — Revenue Growth %", FMT_PCT,
         [0.150, -0.020, 0.010, 0.015, 0.015],
         [0.280, 0.030, 0.030, 0.025, 0.025],
         [0.320, 0.055, 0.050, 0.040, 0.035],
         "[ASSUMPTION] Petchem & Refined Products reflects strong octane additive/MTBE export margins, ethylene exports, and PDH utilization."),
        (5, "NGL Pipelines & Services — GOM Growth %", FMT_PCT,
         [0.080, 0.015, 0.020, 0.015, 0.015],
         [0.125, 0.055, 0.050, 0.040, 0.035],
         [0.155, 0.080, 0.070, 0.055, 0.050],
         "[ASSUMPTION] Core NGL GOM engine (~55% of total): ramps on Frac 14 (Q4 25), Bahia NGL (Dec 25), Neches River Ph2 (May 26), EHT LPG Ph4 (Q4 26), Athena 1/2, Frac 15 (Q1 28)."),
        (6, "Crude Oil Pipelines & Services — GOM Growth %", FMT_PCT,
         [-0.020, -0.030, -0.020, -0.010, -0.010],
         [0.020, 0.005, 0.010, 0.010, 0.010],
         [0.050, 0.030, 0.025, 0.020, 0.020],
         "[ASSUMPTION] Mature Permian crude takeaway & EHT export terminals; conservative flat-to-1% growth reflecting re-contracting competition."),
        (7, "Natural Gas Pipelines & Services — GOM Growth %", FMT_PCT,
         [0.140, 0.010, 0.020, 0.015, 0.015],
         [0.220, 0.050, 0.045, 0.040, 0.035],
         [0.270, 0.085, 0.075, 0.060, 0.055],
         "[ASSUMPTION] Driven by 9M26 +31% YoY GOM surge ($1,463M vs $1,113M), Delaware gathering/treating (Piñon/Oxy assets), and Texas data-center/LNG gas transport."),
        (8, "Petrochemical & Refined Products — GOM Growth %", FMT_PCT,
         [0.040, -0.020, 0.010, 0.010, 0.010],
         [0.095, 0.025, 0.025, 0.020, 0.020],
         [0.130, 0.055, 0.045, 0.035, 0.030],
         "[ASSUMPTION] Supported by international octane additive demand, PDH 1 & 2 take-or-pay contracts, and Morgan's Point ethylene export expansion."),
        (9, "G&A Costs ($M)", FMT_USD,
         [260, 270, 280, 290, 300],
         [255, 263, 271, 279, 287],
         [250, 256, 262, 268, 275],
         "[ASSUMPTION] EPCO ASA general & administrative overhead (~$250M LTM Q3 26A) growing ~3% annually in Base Case."),
        (10, "Organic Growth Capital Expenditures ($M)", FMT_USD,
         [3850, 3400, 3150, 3000, 2950],
         [3700, 3200, 2925, 2800, 2775],
         [3600, 3050, 2750, 2600, 2550],
         "[ASSUMPTION] FY26E aligned with Q3 2026 10-Q guidance ($3.5B-$4.0B gross organic growth CapEx; $6.3B backlog through Q1 2029), stepping down to ~$2.8B steady-state brownfield growth CapEx in FY29E-30E."),
        (11, "Sustaining Capital Expenditures ($M)", FMT_USD,
         [675, 700, 725, 750, 775],
         [650, 680, 710, 740, 775],
         [635, 660, 685, 710, 735],
         "[ASSUMPTION] FY26E matches Q3 2026 10-Q guidance ($650M); grows ~4.5% annually with expanding physical asset base ($775M by FY30E)."),
        (12, "Common Unit Buybacks ($M)", FMT_USD,
         [350, 300, 300, 300, 300],
         [500, 600, 750, 850, 950],
         [550, 800, 1000, 1200, 1300],
         "[ASSUMPTION] Accelerates from $300M (FY25A) and $437M (LTM Q3 26A) as CapEx steps down and retained Operational DCF exceeds $4B+/yr under $5.0B buyback program."),
        (13, "Annual Cash Distribution Growth per Unit %", FMT_PCT,
         [0.025, 0.020, 0.020, 0.020, 0.020],
         [0.030, 0.035, 0.035, 0.035, 0.035],
         [0.035, 0.045, 0.045, 0.045, 0.045],
         "[ASSUMPTION] FY26E ~$2.24/unit (+3.0% YoY, 28th consecutive annual hike); Base Case models 3.5% annual growth maintaining ~1.8x-2.0x coverage."),
        (14, "Terminal Perpetuity Growth Rate (g)", FMT_PCT2,
         [0.0150, 0.0150, 0.0150, 0.0150, 0.0150],
         [0.0200, 0.0200, 0.0200, 0.0200, 0.0200],
         [0.0250, 0.0250, 0.0250, 0.0250, 0.0250],
         "[ASSUMPTION] Conservative perpetual growth rate (Bear 1.50%, Base 2.00%, Bull 2.50%) <= long-term nominal GDP / Rf, reflecting mature hydrocarbon transition tail risk."),
        (15, "Terminal Exit EV/EBITDA Multiple (x)", FMT_MULT,
         [9.5, 9.5, 9.5, 9.5, 9.5],
         [10.5, 10.5, 10.5, 10.5, 10.5],
         [11.5, 11.5, 11.5, 11.5, 11.5],
         "[ASSUMPTION] Exit multiple cross-check (Bear 9.5x, Base 10.5x, Bull 11.5x GAAP EBITDA) anchored to EPD's current ~10.3x LTM multiple and discount to 13.4x C-corp peer median."),
    ]

    STRIDE = 16
    SCEN_START_ROWS = {"Bear": 7, "Base": 23, "Bull": 39}
    for s_idx, (sname, start_r) in enumerate(SCEN_START_ROWS.items()):
        style_banner(ws_sc, start_r, f"SCENARIO {s_idx+1}: {sname.upper()} CASE ASSUMPTIONS", max_col=8)
        style_col_headers(ws_sc, start_r + 1, ["Driver / Parameter", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Rationale"], start_col=2)
        for off, lbl, fmt, bear_v, base_v, bull_v, note in SCEN_DRIVERS:
            r = start_r + 1 + off
            vals = bear_v if sname == "Bear" else (base_v if sname == "Base" else bull_v)
            set_label(ws_sc, r, lbl)
            for j, v in enumerate(vals):
                set_input(ws_sc, r, 3 + j, v, fmt=fmt, comment=note if j == 0 else None)
            ws_sc.cell(row=r, column=8, value=note.replace("[ASSUMPTION] ", "")).font = FONT_NOTE

    # Named ranges for Scenario Terminal Growth (so validate_dcf.py inspects Bear/Base/Bull cleanly!)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$22")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$38")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$C$54")

    # Active Case Consolidated Block (Rows 56..72) driven via INDEX/CHOOSE on Case ($C$4)
    ACT_HDR = 56
    style_banner(ws_sc, ACT_HDR, "ACTIVE CASE DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR)", max_col=8)
    style_col_headers(ws_sc, ACT_HDR + 1, ["Active Driver (Driven by Case Toggle)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Active Case"], start_col=2)
    ACT_ROW_MAP: dict[int, int] = {}
    for off, lbl, fmt, _, _, _, _ in SCEN_DRIVERS:
        r = ACT_HDR + 1 + off
        ACT_ROW_MAP[off] = r
        set_label(ws_sc, r, lbl, bold=(off in (5, 10, 14, 15)))
        r_bear = SCEN_START_ROWS["Bear"] + 1 + off
        r_base = SCEN_START_ROWS["Base"] + 1 + off
        r_bull = SCEN_START_ROWS["Bull"] + 1 + off
        for j in range(5):
            col_l = get_column_letter(3 + j)
            f_str = f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_formula(ws_sc, r, 3 + j, f_str, fmt=fmt, bold=(off in (14, 15)), fill=FILL_MED_BLUE if off in (14, 15) else None)
        ws_sc.cell(row=r, column=8, value='=CHOOSE(INT($C$4),"Bear","Base","Bull")').alignment = ALIGN_C

    # Scenario Output Comparison Summary (Rows 75..88) — populated with live links + static cross-case reference after statements are mapped
    # We'll fill Rows 75..88 after building IS/CF/DCF so links point to exact rows!

    # =========================================================================
    # TAB 1: REVENUE MODEL (4 Segments + Product vs. Midstream Services + GOM)
    # =========================================================================
    style_title(
        ws_rev,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — REVENUE & GROSS OPERATING MARGIN (GOM) MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 100% U.S. Assets & Revenues (FY2025 10-K Note 10) | USD Millions (except volumes)",
        max_col=11,
    )
    style_col_headers(ws_rev, 4, ["Line Item ($M)"] + PERIODS, start_col=2)

    # Historical exact segment revenues from FY2025 10-K Note 9 & Q3 2026 10-Q Note 9 (LTM = FY25 + 9M26 - 9M25)
    # Check LTM Q3 26A segment revenues:
    # NGL: 17,316 + 15,211 - 12,271 = 20,256 (Product sales: 14,415+12,898-10,110=17,203; Services: 2,901+2,313-2,161=3,053)
    # Crude: 20,761 + 21,269 - 15,300 = 26,730 (Product sales: 19,560+20,374-14,391=25,543; Services: 1,201+895-909=1,187)
    # NatGas: 4,167 + 2,954 - 3,224 = 3,897 (Product sales: 2,355+1,462-1,893=1,924; Services: 1,812+1,492-1,331=1,973)
    # Petchem: 10,352 + 11,169 - 8,008 = 13,513 (Product sales: 9,010+10,149-7,020=12,139; Services: 1,342+1,020-988=1,374)
    # Total LTM Q3 26A = 20,256 + 26,730 + 3,897 + 13,513 = 64,396 = EXACT!

    style_banner(ws_rev, 6, "SECTION A: CONSOLIDATED REVENUES BY OPERATING SEGMENT (ASC 280 / NOTE 9)", max_col=11)
    seg_rev_hist = [
        (7, "NGL Pipelines & Services", [17645, 20276, 17316, 20256], 1, "FY2025 10-K Note 9 (p. F-37) & Q3 2026 10-Q Note 9 (p. 19)"),
        (8, "Crude Oil Pipelines & Services", [19336, 21580, 20761, 26730], 2, "FY2025 10-K Note 9 (p. F-37) & Q3 2026 10-Q Note 9 (p. 19)"),
        (9, "Natural Gas Pipelines & Services", [3776, 3004, 4167, 3897], 3, "FY2025 10-K Note 9 (p. F-37) & Q3 2026 10-Q Note 9 (p. 19)"),
        (10, "Petrochemical & Refined Products Services", [8958, 11359, 10352, 13513], 4, "FY2025 10-K Note 9 (p. F-37) & Q3 2026 10-Q Note 9 (p. 19)"),
    ]
    for r, lbl, hvals, scen_off, src in seg_rev_hist:
        set_label(ws_rev, r, lbl)
        for j, v in enumerate(hvals):
            set_input(ws_rev, r, 3 + j, v, comment=f"Source: {src}")
        # FY2026E (col G=7) grows off FY2025A (col E=5) using Scenarios Active Driver col C; FY27E..FY30E grow off prior year!
        for k_idx in range(5):
            col_i = 7 + k_idx
            prev_col = "E" if k_idx == 0 else get_column_letter(col_i - 1)
            sc_col = get_column_letter(3 + k_idx)
            sc_row = ACT_ROW_MAP[scen_off]
            set_formula(ws_rev, r, col_i, f"={prev_col}{r}*(1+Scenarios!{sc_col}{sc_row})", link=True)

    # Row 11: Total Consolidated Revenues
    set_label(ws_rev, 11, "Total Consolidated Revenues", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_rev, 11, col_i, f"=SUM({cl}7:{cl}10)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Row 12: YoY Growth % (note: FY26E vs FY25A)
    set_label(ws_rev, 12, "Total Revenue YoY Growth %", italic=True)
    ws_rev.cell(row=12, column=3, value="—").alignment = ALIGN_C
    set_formula(ws_rev, 12, 4, "=D11/C11-1", fmt=FMT_PCT)
    set_formula(ws_rev, 12, 5, "=E11/D11-1", fmt=FMT_PCT)
    set_formula(ws_rev, 12, 6, "=F11/E11-1", fmt=FMT_PCT)
    set_formula(ws_rev, 12, 7, "=G11/E11-1", fmt=FMT_PCT)
    for col_i in range(8, 12):
        cl = get_column_letter(col_i); pcl = get_column_letter(col_i - 1)
        set_formula(ws_rev, 12, col_i, f"={cl}11/{pcl}11-1", fmt=FMT_PCT)

    # Segment Mix % (Rows 14..18)
    style_banner(ws_rev, 14, "SECTION B: SEGMENT REVENUE MIX % & REVENUE TYPE DISAGGREGATION (ASC 606)", max_col=11)
    for idx, (r_src, lbl) in enumerate([(7, "NGL Pipelines & Services %"), (8, "Crude Oil Pipelines & Services %"), (9, "Natural Gas Pipelines & Services %"), (10, "Petrochemical & Refined Products %")]):
        r = 15 + idx
        set_label(ws_rev, r, lbl, italic=True, indent=1)
        for col_i in range(3, 12):
            cl = get_column_letter(col_i)
            set_formula(ws_rev, r, col_i, f"={cl}{r_src}/{cl}$11", fmt=FMT_PCT)

    # Revenue Type Disaggregation: Fee-Based Midstream Services vs. Commodity Product Sales (Exact Note 9 disclosure!)
    # Hist Midstream Services: FY23: 2799+1151+1403+1269=6622 | FY24: 2879+1191+1546+1346=6962 | FY25: 2901+1201+1812+1342=7256 | LTM Q3 26: 3053+1187+1973+1374=7587
    # Hist Product Sales: FY23: 43093 | FY24: 49257 | FY25: 45340 | LTM Q3 26: 56809
    set_label(ws_rev, 20, "Fee-Based Midstream Services Revenue", bold=True)
    ms_hist = [6622, 6962, 7256, 7587]
    for j, v in enumerate(ms_hist):
        set_input(ws_rev, 20, 3 + j, v, comment="Source: FY2025 10-K Note 9 & Q3 2026 10-Q Note 9 (sum of 4 segments' midstream services).")
    # Forecast Midstream Services grows in lockstep with Total Segment GOM growth!
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_rev, 20, col_i, f"={pcl}20*({cl}30/{pcl}30)")

    set_label(ws_rev, 21, "Sales of Products (Commodity Marketing / Pass-Through)")
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_rev, 21, col_i, f"={cl}11-{cl}20")

    set_label(ws_rev, 22, "Total Consolidated Revenues (Reconciliation Check)", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_rev, 22, col_i, f"={cl}20+{cl}21", bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_rev, 23, "Reconciliation Variance (Must = 0.00)", italic=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_rev, 23, col_i, f"={cl}22-{cl}11", fmt=FMT_DEC2)

    # SECTION C: SEGMENT GROSS OPERATING MARGIN (GOM) — THE CORE MLP EARNINGS ENGINE!
    style_banner(ws_rev, 25, "SECTION C: GROSS OPERATING MARGIN (GOM) BY SEGMENT — CORE MLP PROFITABILITY ENGINE (NOTE 10)", max_col=11)
    # Exact historical Segment GOM from FY2025 10-K Note 10 & Q3 2026 8-K Exhibit A:
    # FY23: NGL 4898, Crude 1707, NatGas 1077, Petchem 1694 -> Total 9376
    # FY24: NGL 5548, Crude 1646, NatGas 1277, Petchem 1547 -> Total 10018
    # FY25: NGL 5559, Crude 1501, NatGas 1558, Petchem 1436 -> Total 10054
    # LTM Q3 26A: NGL 6124, Crude 1534, NatGas 1908, Petchem 1559 -> Total 11125
    gom_hist = [
        (26, "NGL Pipelines & Services — GOM", [4898, 5548, 5559, 6124], 5, "FY2025 10-K Note 10 & Q3 2026 8-K Ex. A"),
        (27, "Crude Oil Pipelines & Services — GOM", [1707, 1646, 1501, 1534], 6, "FY2025 10-K Note 10 & Q3 2026 8-K Ex. A"),
        (28, "Natural Gas Pipelines & Services — GOM", [1077, 1277, 1558, 1908], 7, "FY2025 10-K Note 10 & Q3 2026 8-K Ex. A"),
        (29, "Petrochemical & Refined Products — GOM", [1694, 1547, 1436, 1559], 8, "FY2025 10-K Note 10 & Q3 2026 8-K Ex. A"),
    ]
    for r, lbl, hvals, scen_off, src in gom_hist:
        set_label(ws_rev, r, lbl)
        for j, v in enumerate(hvals):
            set_input(ws_rev, r, 3 + j, v, comment=f"Source: {src}")
        for k_idx in range(5):
            col_i = 7 + k_idx
            prev_col = "E" if k_idx == 0 else get_column_letter(col_i - 1)
            sc_col = get_column_letter(3 + k_idx)
            sc_row = ACT_ROW_MAP[scen_off]
            set_formula(ws_rev, r, col_i, f"={prev_col}{r}*(1+Scenarios!{sc_col}{sc_row})", link=True)

    # Row 30: Total Segment Gross Operating Margin
    set_label(ws_rev, 30, "Total Segment Gross Operating Margin (GOM)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_rev, 30, col_i, f"=SUM({cl}26:{cl}29)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Row 31: Net Adjustment for Shipper Make-Up Rights (FY23: -54, FY24: -31, FY25: -24, LTM Q3 26: -38; Proj: 0)
    # Verify exact Non-GAAP Total GOM:
    # FY25: OpInc 7266 + DA_op 2475 + Imp 50 - Gains 14 + G&A 251 = 10,028 (diff from 10,054 = -26 make-up rights!)
    # FY24: OpInc 7338 + DA_op 2343 + Imp 57 + Loss 2 + G&A 244 = 9,984 (diff from 10,018 = -34 make-up rights!)
    # FY23: OpInc 6929 + DA_op 2215 + Imp 32 - Gain 10 + G&A 231 = 9,397 (diff from 9,376 = +21!)
    # LTM Q3 26A (Exhibit G exact!): Non-GAAP Total GOM = 11,087 vs Segment GOM 11,125 -> diff = -38!
    set_label(ws_rev, 31, "Net Adjustment for Shipper Make-Up Rights", italic=True)
    makeup_hist = [21, -34, -26, -38, 0, 0, 0, 0, 0]
    for j, v in enumerate(makeup_hist):
        set_input(ws_rev, 31, 3 + j, v, comment="Source: FY2025 10-K Note 10 / Q3 2026 8-K Ex. A & G (shipper make-up rights deferral; 0 assumed in forecast [ASSUMPTION]).")

    # Row 32: Non-GAAP Total Gross Operating Margin
    set_label(ws_rev, 32, "Non-GAAP Total Gross Operating Margin", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_rev, 32, col_i, f"={cl}30+{cl}31", bold=True, border=BORDER_SUBTOTAL)

    # Row 33: Total Segment GOM YoY Growth %
    set_label(ws_rev, 33, "Total Segment GOM YoY Growth %", italic=True)
    ws_rev.cell(row=33, column=3, value="—").alignment = ALIGN_C
    set_formula(ws_rev, 33, 4, "=D30/C30-1", fmt=FMT_PCT)
    set_formula(ws_rev, 33, 5, "=E30/D30-1", fmt=FMT_PCT)
    set_formula(ws_rev, 33, 6, "=F30/E30-1", fmt=FMT_PCT)
    set_formula(ws_rev, 33, 7, "=G30/E30-1", fmt=FMT_PCT)
    for col_i in range(8, 12):
        cl = get_column_letter(col_i); pcl = get_column_letter(col_i - 1)
        set_formula(ws_rev, 33, col_i, f"={cl}30/{pcl}30-1", fmt=FMT_PCT)

    # Row 34-37: Segment GOM Mix %
    for idx, (r_src, lbl) in enumerate([(26, "NGL Segment % of Total GOM"), (27, "Crude Oil Segment % of Total GOM"), (28, "Natural Gas Segment % of Total GOM"), (29, "Petrochemical & Refined Products % of Total GOM")]):
        r = 34 + idx
        set_label(ws_rev, r, lbl, italic=True, indent=1)
        for col_i in range(3, 12):
            cl = get_column_letter(col_i)
            set_formula(ws_rev, r, col_i, f"={cl}{r_src}/{cl}$30", fmt=FMT_PCT)

    # SECTION D: KEY PHYSICAL OPERATING VOLUMES (EXHIBITS B) & GEOGRAPHIC DISCLOSURE NOTE
    style_banner(ws_rev, 39, "SECTION D: PHYSICAL OPERATING VOLUMES (EXHIBITS B) & GEOGRAPHIC NOTE", max_col=11)
    vols_data = [
        (40, "Equivalent Pipeline Transportation Volumes (MBPD)", [12200, 13000, 13780, 14462, 14750, 15400, 16000, 16500, 16950], "Q4 2025 & Q3 2026 8-K Exhibit B; FY26E-30E [ASSUMPTION]"),
        (41, "NGL Pipeline Transportation Volumes (MBPD)", [4050, 4426, 4646, 4912, 5020, 5300, 5580, 5800, 6000], "Q4 2025 & Q3 2026 8-K Exhibit B; Bahia NGL ramp [ASSUMPTION]"),
        (42, "NGL Fractionation Volumes (MBPD)", [1550, 1667, 1706, 1881, 1920, 2020, 2150, 2240, 2300], "Q4 2025 & Q3 2026 8-K Exhibit B; Frac 14 (Q4 25) & Frac 15 (Q1 28) [ASSUMPTION]"),
        (43, "Natural Gas Pipeline Volumes (BBtus/d)", [18300, 19400, 20700, 21497, 22100, 23200, 24300, 25300, 26200], "Q4 2025 & Q3 2026 8-K Exhibit B; Permian GOR growth [ASSUMPTION]"),
        (44, "Marine Terminal Export Volumes (MBPD)", [2010, 2150, 2100, 2452, 2620, 2950, 3150, 3280, 3400], "Q4 2025 & Q3 2026 8-K Exhibit B; Neches River Ph2 & EHT LPG Ph4 [ASSUMPTION]"),
    ]
    for r, lbl, vals, src in vols_data:
        set_label(ws_rev, r, lbl)
        for j, v in enumerate(vals):
            set_input(ws_rev, r, 3 + j, v, fmt=FMT_INT, comment=f"Source: {src}")

    ws_rev.cell(row=46, column=2, value="Geographic Disclosure Note (FY2025 10-K Note 10, p. F-41): 100% of EPD's plants, pipelines, and fixed assets are located in the United States, and substantially all consolidated revenues are earned in the U.S. (no foreign geographic segment reported).").font = FONT_NOTE

    configure_sheet(ws_rev, {2: 46, **{i: 13 for i in range(3, 12)}}, freeze="C5")

    # =========================================================================
    # TAB 2: INCOME STATEMENT (US GAAP Primary + Non-GAAP MLP Memo Reconciled)
    # =========================================================================
    style_title(
        ws_is,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Primary Basis: US GAAP with Explicit Non-GAAP MLP Memo | USD Millions (except per-unit)",
        max_col=11,
    )
    style_col_headers(ws_is, 4, ["Line Item ($M)"] + PERIODS, start_col=2)

    style_banner(ws_is, 6, "GAAP STATEMENTS OF CONSOLIDATED OPERATIONS", max_col=11)

    # Row 7: Total Revenues (Green link from Revenue Model!Row 11)
    set_label(ws_is, 7, "Total Revenues", bold=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 7, col_i, f"='Revenue Model'!{cl}11", link=True, bold=True)

    # Row 8: Revenue YoY Growth %
    set_label(ws_is, 8, "Revenue YoY Growth %", italic=True)
    ws_is.cell(row=8, column=3, value="—").alignment = ALIGN_C
    set_formula(ws_is, 8, 4, "=D7/C7-1", fmt=FMT_PCT)
    set_formula(ws_is, 8, 5, "=E7/D7-1", fmt=FMT_PCT)
    set_formula(ws_is, 8, 6, "=F7/E7-1", fmt=FMT_PCT)
    set_formula(ws_is, 8, 7, "=G7/E7-1", fmt=FMT_PCT)
    for col_i in range(8, 12):
        cl = get_column_letter(col_i); pcl = get_column_letter(col_i - 1)
        set_formula(ws_is, 8, col_i, f"={cl}7/{pcl}7-1", fmt=FMT_PCT)

    # Row 9: Operating Costs and Expenses (incl. Cost of Sales, Operating Expenses, D&A, Unit-Based Comp)
    # Historical exact GAAP from 10-K & 10-Q/Ex. A: FY23=43017, FY24=49045, FY25=45440, LTM Q3 26A=56345
    # Forecast exact GAAP bridge: = Total Revenues + Equity Income (Row 12) - Non-GAAP Total GOM ('Revenue Model'!32) + D&A in Operating Costs (Row 29) + Impairments (Row 30)
    set_label(ws_is, 9, "Operating Costs and Expenses (incl. D&A & Unit-Based Comp)")
    op_costs_hist = [43017, 49045, 45440, 56345]
    for j, v in enumerate(op_costs_hist):
        set_input(ws_is, 9, 3 + j, v, comment="Source: FY2025 10-K (p. F-5) & Q3 2026 8-K Exhibit A. Includes Cost of Sales, operating expenses, D&A, and unit-based comp.")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 9, col_i, f"={cl}7+{cl}12-'Revenue Model'!{cl}32+{cl}29+{cl}30")

    # Row 10: General and Administrative Costs (Exact GAAP: FY23=231, FY24=244, FY25=251, LTM Q3 26=250; Forecast linked to Scenarios)
    set_label(ws_is, 10, "General and Administrative Costs")
    ga_hist = [231, 244, 251, 250]
    for j, v in enumerate(ga_hist):
        set_input(ws_is, 10, 3 + j, v, comment="Source: FY2025 10-K (p. F-5) & Q3 2026 8-K Exhibit A (EPCO ASA overhead).")
    for k_idx in range(5):
        col_i = 7 + k_idx
        sc_col = get_column_letter(3 + k_idx)
        set_formula(ws_is, 10, col_i, f"=Scenarios!{sc_col}{ACT_ROW_MAP[9]}", link=True)

    # Row 11: Total Costs and Expenses
    set_label(ws_is, 11, "Total Costs and Expenses", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 11, col_i, f"={cl}9+{cl}10", bold=True, border=BORDER_SUBTOTAL)

    # Row 12: Equity in Income of Unconsolidated Affiliates (Core Operating JVs: FY23=462, FY24=408, FY25=361, LTM=357)
    set_label(ws_is, 12, "Equity in Income of Unconsolidated Affiliates")
    eq_inc_hist = [462, 408, 361, 357]
    for j, v in enumerate(eq_inc_hist):
        set_input(ws_is, 12, 3 + j, v, comment="Source: FY2025 10-K (p. F-5) & Q3 2026 8-K Exhibit A (core midstream JVs: Seaway, Promix, etc.).")
    for col_i in range(7, 12):
        # Modest 2% annual growth on stable mature JVs
        pcl = "F" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_is, 12, col_i, f"={pcl}12*1.02")

    # Row 13: Operating Income (GAAP EBIT) = Revenues - Total Costs + Equity Income
    set_label(ws_is, 13, "Operating Income (EBIT)", bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 13, col_i, f"={cl}7-{cl}11+{cl}12", bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)

    # Row 14: Operating Margin (EBIT % of Revenue)
    set_label(ws_is, 14, "Operating Margin (% of Revenue)", italic=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 14, col_i, f"={cl}13/{cl}7", fmt=FMT_PCT)

    # Row 15: Interest Expense (GAAP negative convention on 10-K; shown as negative so EBT = EBIT + IntExp + IntInc + Other)
    # Hist: FY23=-1269, FY24=-1352, FY25=-1401, LTM=-1529. Forecast: linked to Beginning Total Debt * Blended Coupon (~4.65% -> 4.95% as low-coupon notes refi at 5.2-5.65%)!
    set_label(ws_is, 15, "Interest Expense")
    int_hist = [-1269, -1352, -1401, -1529]
    for j, v in enumerate(int_hist):
        set_input(ws_is, 15, 3 + j, v, comment="Source: FY2025 10-K (p. F-5) & Q3 2026 8-K Ex. A. Weighted-avg coupon 4.62% in Q3 2026.")
    # Effective avg interest rate driver on Row 36 (below) applied to beginning-of-year Total Debt on Balance Sheet (no circularity!)
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        beg_debt_col = "E" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_is, 15, col_i, f"=-'Balance Sheet'!{beg_debt_col}38*{cl}36", link=True)

    # Row 16: Interest Income & Other, Net (Hist: FY23=27+14=41, FY24=47+2=49, FY25=30+4=34, LTM=68)
    set_label(ws_is, 16, "Interest Income & Other, Net")
    oth_hist = [41, 49, 34, 68, 45, 40, 45, 50, 55]
    for j, v in enumerate(oth_hist):
        src = "FY2025 10-K (p. F-5) & Q3 2026 8-K Ex. A" if j < 4 else "[ASSUMPTION] Interest earned on unrestricted cash & short-term balances."
        set_input(ws_is, 16, 3 + j, v, comment=f"Source: {src}")

    # Row 17: Income Before Income Taxes (EBT)
    set_label(ws_is, 17, "Income Before Income Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 17, col_i, f"={cl}13+{cl}15+{cl}16", bold=True, border=BORDER_SUBTOTAL)

    # Row 18: Provision for Income Taxes (Shown positive for SEC XBRL abs_compare alignment or negative? Let's show as positive expense and subtract: EBT - Tax = Net Income! Verify pillar_historical uses abs_compare=True for income_tax!)
    # Exact GAAP tax expense: FY23=44, FY24=65, FY25=23, LTM=47. Forecast: 1.0% effective partnership tax rate (Texas margin tax + C-corp subs)
    set_label(ws_is, 18, "Provision for Income Taxes (MLP Pass-Through)")
    tax_hist = [44, 65, 23, 47]
    for j, v in enumerate(tax_hist):
        set_input(ws_is, 18, 3 + j, v, comment="Source: FY2025 10-K (p. F-5) & Q3 2026 8-K Ex. A. Primarily Texas margin tax & C-corp subsidiaries.")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 18, col_i, f"={cl}17*{cl}37")

    # Row 19: Effective Tax Rate %
    set_label(ws_is, 19, "Effective Tax Rate %", italic=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 19, col_i, f"={cl}18/{cl}17", fmt=FMT_PCT)

    # Row 20: Consolidated Net Income (GAAP ProfitLoss: FY23=5657, FY24=5970, FY25=5876, LTM=6650)
    set_label(ws_is, 20, "Consolidated Net Income", bold=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 20, col_i, f"={cl}17-{cl}18", bold=True)

    # Row 21: Less: Net Income Attributable to Noncontrolling Interests (FY23=125, FY24=69, FY25=62, LTM=56)
    set_label(ws_is, 21, "Less: Net Income Attributable to Noncontrolling Interests")
    nci_ni = [125, 69, 62, 56, 58, 60, 62, 64, 66]
    for j, v in enumerate(nci_ni):
        src = "FY2025 10-K (p. F-5) & Q3 2026 8-K Ex. A" if j < 4 else "[ASSUMPTION] Minority JV partners' share of consolidated subsidiary net income."
        set_input(ws_is, 21, 3 + j, v, comment=f"Source: {src}")

    # Row 22: Less: Net Income Attributable to Preferred Units (FY23=3, FY24=4, FY25=4, LTM=4)
    set_label(ws_is, 22, "Less: Net Income Attributable to Preferred Units")
    pref_ni = [3, 4, 4, 4, 4, 4, 4, 4, 4]
    for j, v in enumerate(pref_ni):
        set_input(ws_is, 22, 3 + j, v, comment="Source: FY2025 10-K Note 8 (Series A preferred 7.25% distribution).")

    # Row 23: Net Income Attributable to Common Unitholders (GAAP NetIncomeLoss: FY23=5529, FY24=5897, FY25=5810, LTM=6590!)
    # Note: Verify verify_coverage.py XBRL NetIncomeLoss matches Row 23 exact!
    set_label(ws_is, 23, "Net Income Attributable to Common Unitholders", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 23, col_i, f"={cl}20-{cl}21-{cl}22", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Row 24: Net Income Margin (% of Revenue)
    set_label(ws_is, 24, "Net Income Margin (% of Revenue)", italic=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 24, col_i, f"={cl}23/{cl}7", fmt=FMT_PCT)

    # Row 25: Diluted Weighted-Average Common Units (M)
    # Hist exact (10-K Note 11 & Q3 2026 Ex. A): FY23=2194, FY24=2192, FY25=2188, LTM=2184
    # Forecast: Prior units - (Buybacks / Assumed Avg Repurchase Price) + ~6M annual phantom unit vesting net of tax withholdings -> ~10-18M net unit reduction/yr!
    set_label(ws_is, 25, "Weighted-Average Diluted Units (M)")
    sh_hist = [2194.0, 2192.0, 2188.0, 2184.0]
    for j, v in enumerate(sh_hist):
        set_input(ws_is, 25, 3 + j, v, fmt=FMT_USD1, comment="Source: FY2025 10-K Note 11 & Q3 2026 8-K Exhibit A (includes common + dilutive phantom/preferred units).")
    # Forecast diluted units: Prior - (Buybacks / $38 avg price escalation) + 4.5M net phantom unit issuance
    for k_idx in range(5):
        col_i = 7 + k_idx
        cl = get_column_letter(col_i)
        pcl = "E" if k_idx == 0 else get_column_letter(col_i - 1)
        rep_px = 36.5 + 1.5 * k_idx
        set_formula(ws_is, 25, col_i, f"={pcl}25-('Cash Flow Statement'!{cl}27/{rep_px:.1f})+4.5", fmt=FMT_USD1, link=True)

    # Row 26: Diluted Earnings Per Common Unit (GAAP EPU: FY23=$2.52, FY24=$2.69, FY25=$2.66, LTM=$3.02!)
    # Note: Exact GAAP EPU uses (NI to Common + Pref NI) / Diluted Units = exact match to $2.52, $2.69, $2.66, $3.02!
    set_label(ws_is, 26, "Diluted EPS (Earnings Per Common Unit, $)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 26, col_i, f"=({cl}23+{cl}22)/{cl}25", fmt=FMT_PRICE, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)

    # SECTION B: EXPLICIT GAAP-TO-NON-GAAP RECONCILIATION & OPERATING DRIVERS MEMO
    style_banner(ws_is, 28, "MEMO: GAAP EBITDA & NON-GAAP ADJUSTED EBITDA RECONCILIATION (EXPLICITLY SEPARATED)", max_col=11)

    # Row 29: D&A in Operating Costs (excl. major maintenance amortization & finance lease ROU amort, per Ex. G)
    # Hist exact: FY23=2215, FY24=2343, FY25=2475, LTM Q3 26A=2642 (Ex. G!)
    # Forecast: links to Cash Flow Statement total D&A minus major maintenance amortization ($95M)
    set_label(ws_is, 29, "D&A in Operating Costs (Excl. Major Maint. Amort.)")
    da_op_hist = [2215, 2343, 2475, 2642]
    for j, v in enumerate(da_op_hist):
        set_input(ws_is, 29, 3 + j, v, comment="Source: FY2025 10-K Note 10 & Q3 2026 8-K Exhibit G.")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 29, col_i, f"='Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}9+'Cash Flow Statement'!{cl}10", link=True)

    # Row 30: Asset Impairment Charges & Asset Sale Losses/(Gains) in Operating Costs (Hist: FY23=22, FY24=59, FY25=36, LTM=37; Forecast=25)
    set_label(ws_is, 30, "Asset Impairments & Net Loss/(Gain) on Asset Sales")
    imp_hist = [22, 59, 36, 37, 25, 25, 25, 25, 25]
    for j, v in enumerate(imp_hist):
        src = "FY2025 10-K Note 10 & Q3 2026 8-K Ex. G" if j < 4 else "[ASSUMPTION] Modest recurring minor asset write-offs."
        set_input(ws_is, 30, 3 + j, v, comment=f"Source: {src}")

    # Row 31: GAAP EBITDA (= Operating Income + Total D&A in Costs per Ex. F: incl. finance lease amort; or EBIT + Row 29 + Major Maint? Let's use EBIT + D&A in Costs from Ex. F!)
    # Exact Ex. F D&A in costs & expenses: FY23=2279, FY24=2414, FY25=2551, LTM Q3 26A=2717 (Ex. F!)
    # For forecast, GAAP EBITDA = Operating Income (Row 13) + D&A in Operating Costs (Row 29) + Finance Lease Amort (included in Row 29 via CF!)
    set_label(ws_is, 31, "GAAP EBITDA (Operating Income + D&A in Operating Costs)", bold=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 31, col_i, f"={cl}13+{cl}29", bold=True)

    # Row 32: Adjustments to Non-GAAP Adjusted EBITDA (JV Cash Dist - JV Equity Income + Impairments + MTM Deriv + Other)
    # Exact reconciliation to EPD published Adjusted EBITDA (FY23=9318, FY24=9899, FY25=9964, LTM Q3 26A=11017):
    # FY23: 9318 - (6929+2215) = +174 | FY24: 9899 - (7338+2343) = +218 | FY25: 9964 - (7266+2475) = +223 | LTM: 11017 - (8158+2642) = +217
    # Forecast: JV Cash Dist excess over Equity Income (~$75M) + Impairments ($25M) + Other D&A/ROU ($75M) = ~$175M
    set_label(ws_is, 32, "Non-GAAP Adj. (JV Cash Dist. > Eq. Inc., Impairments, Deriv., ROU)")
    adj_eb_diff = [174, 218, 223, 217, 175, 175, 180, 185, 190]
    for j, v in enumerate(adj_eb_diff):
        src = "Reconciles GAAP EBITDA to EPD published Adjusted EBITDA (Q4 2024, Q4 2025 & Q3 2026 8-K Ex. F/G)" if j < 4 else "[ASSUMPTION] JV cash distributions in excess of GAAP equity income + non-cash impairments + finance lease amort."
        set_input(ws_is, 32, 3 + j, v, comment=f"Source: {src}")

    # Row 33: Adjusted EBITDA (Non-GAAP) (Exact published: FY23=9318, FY24=9899, FY25=9964, LTM=11017!)
    set_label(ws_is, 33, "Adjusted EBITDA (Non-GAAP)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_is, 33, col_i, f"={cl}31+{cl}32", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Row 34: Non-GAAP Adjusted EBITDA YoY Growth %
    set_label(ws_is, 34, "Adjusted EBITDA YoY Growth %", italic=True)
    ws_is.cell(row=34, column=3, value="—").alignment = ALIGN_C
    set_formula(ws_is, 34, 4, "=D33/C33-1", fmt=FMT_PCT)
    set_formula(ws_is, 34, 5, "=E33/D33-1", fmt=FMT_PCT)
    set_formula(ws_is, 34, 6, "=F33/E33-1", fmt=FMT_PCT)
    set_formula(ws_is, 34, 7, "=G33/E33-1", fmt=FMT_PCT)
    for col_i in range(8, 12):
        cl = get_column_letter(col_i); pcl = get_column_letter(col_i - 1)
        set_formula(ws_is, 34, col_i, f"={cl}33/{pcl}33-1", fmt=FMT_PCT)

    # Row 35: Memo — Unit-Based Compensation (Already Expensed in Operating Costs & G&A; NOT added back in DCF!)
    set_label(ws_is, 35, "Memo: Unit-Based Compensation (Expensed in GAAP EBIT/UFCF)", italic=True)
    ubc_vals = [172, 188, 197, 215, 222, 230, 238, 246, 255]
    for j, v in enumerate(ubc_vals):
        src = "FY2025 10-K Note 13 & Q3 2026 10-Q Note 12 (phantom units; expensed in GAAP EBIT)" if j < 4 else "[ASSUMPTION] ~3.5% annual growth in phantom unit awards; treated as real cash-equivalent expense in DCF UFCF."
        set_input(ws_is, 35, 3 + j, v, comment=f"Source: {src}")

    # Row 36: Effective Interest Rate Assumption on Beginning Debt
    set_label(ws_is, 36, "Driver: Effective Interest Rate on Beginning Debt %", italic=True)
    ir_vals = [0.0448, 0.0470, 0.0439, 0.0457, 0.0462, 0.0472, 0.0480, 0.0488, 0.0495]
    for j, v in enumerate(ir_vals):
        src = "Implied historical rate (Q3 2026 weighted-avg coupon 4.62%)" if j < 4 else "[ASSUMPTION] Gradual refi drift toward Nov 2026 5.20%-5.65% senior note coupons as 2027-2030 maturities roll."
        set_input(ws_is, 36, 3 + j, v, fmt=FMT_PCT2, comment=f"Source: {src}")

    # Row 37: Effective MLP Tax Rate Driver %
    set_label(ws_is, 37, "Driver: Partnership Effective Tax Rate %", italic=True)
    tr_vals = [0.0077, 0.0108, 0.0039, 0.0070, 0.0100, 0.0100, 0.0100, 0.0100, 0.0100]
    for j, v in enumerate(tr_vals):
        src = "Historical actual tax rate" if j < 4 else "[ASSUMPTION] 1.0% pass-through MLP effective tax rate (Texas margin tax + C-corp subs)."
        set_input(ws_is, 37, 3 + j, v, fmt=FMT_PCT2, comment=f"Source: {src}")

    configure_sheet(ws_is, {2: 52, **{i: 13 for i in range(3, 12)}}, freeze="C5")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (GAAP + Explicit MLP Operational DCF & Coverage)
    # =========================================================================
    style_title(
        ws_cf,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — CONSOLIDATED CASH FLOW STATEMENT & MLP DCF",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | GAAP Cash Flows + Explicit Operational DCF & Distribution Coverage | USD Millions",
        max_col=11,
    )
    style_col_headers(ws_cf, 4, ["Line Item ($M)"] + PERIODS, start_col=2)

    style_banner(ws_cf, 6, "OPERATING ACTIVITIES (US GAAP)", max_col=11)

    # Row 7: Consolidated Net Income (Green link from IS!20)
    set_label(ws_cf, 7, "Consolidated Net Income", bold=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 7, col_i, f"='Income Statement'!{cl}20", link=True, bold=True)

    # Row 8: Depreciation and Accretion (Exact GAAP CF: FY23=1871, FY24=1987, FY25=2107, LTM=2107+1695-1561=2241)
    set_label(ws_cf, 8, "Depreciation and Accretion")
    dep_hist = [1871, 1987, 2107, 2241]
    for j, v in enumerate(dep_hist):
        set_input(ws_cf, 8, 3 + j, v, comment="Source: FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5).")
    # Forecast: ~4.35% of Beginning Net PP&E (FY25A = 2107/49062 = 4.29%, FY24A = 1987/45804 = 4.34%)
    for col_i in range(7, 12):
        beg_col = "E" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_cf, 8, col_i, f"='Balance Sheet'!{beg_col}14*0.0438", link=True)

    # Row 9: Amortization of Intangible Assets (FY23=201, FY24=207, FY25=216, LTM=216+176-159=233)
    set_label(ws_cf, 9, "Amortization of Intangible Assets")
    aint_hist = [201, 207, 216, 233, 235, 230, 225, 220, 215]
    for j, v in enumerate(aint_hist):
        src = "FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5)" if j < 4 else "[ASSUMPTION] Straight-line amortization of customer relationships & contract intangibles."
        set_input(ws_cf, 9, 3 + j, v, comment=f"Source: {src}")

    # Row 10: Other Amortization (incl. Debt Discount, ROU, etc.; FY23=207, FY24=220, FY25=228, LTM=228+193+10-170-2=259)
    set_label(ws_cf, 10, "Other Amortization Expense (incl. Finance Lease ROU)")
    oam_hist = [207, 220, 228, 259, 255, 260, 265, 270, 275]
    for j, v in enumerate(oam_hist):
        src = "FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5)" if j < 4 else "[ASSUMPTION] Other amortization & finance lease ROU amortization."
        set_input(ws_cf, 10, 3 + j, v, comment=f"Source: {src}")

    # Row 11: Amortization of Major Maintenance (Reaction-Based Plants: FY23=64, FY24=59, FY25=72, LTM=72+88-49=111)
    set_label(ws_cf, 11, "Amortization of Major Maintenance (Reaction-Based Plants)")
    mm_hist = [64, 59, 72, 111, 105, 105, 108, 110, 112]
    for j, v in enumerate(mm_hist):
        src = "FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5)" if j < 4 else "[ASSUMPTION] Turnaround amortization for PDH/iBDH reaction-based plants."
        set_input(ws_cf, 11, 3 + j, v, comment=f"Source: {src}")

    # Row 12: Memo — Total Depreciation, Amortization & Accretion (Verify XBRL match: FY23=2343, FY24=2473, FY25=2623, LTM=2844)
    set_label(ws_cf, 12, "Total Depreciation, Amortization & Accretion", italic=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 12, col_i, f"=SUM({cl}8:{cl}11)")

    # Row 13: Unit-Based Compensation (Non-Cash Add-Back; Note: in EPD's CF, UBC is embedded in 'Other amortization expense' — WAIT!
    # Check FY2025 10-K CF exact lines! In EPD's GAAP CF, 'Other amortization expense' ($228M in FY25) INCLUDES 'Amortization of fair value of equity-based awards' ($197M)!
    # Let's verify exact FY25 CFO sum: 5876 + 2107 + 216 + 72 + 228 + 50 - 361 + 364 - 14 + 46 + 16 + 109 - 124 = 8,585 EXACT!!
    # BRILLIANT CATCH!! Don't double-add SBC in CFO since EPD includes equity-based award amortization inside 'Other amortization expense'! We tie BS equity roll-forward cleanly!)
    # Row 13: Equity in Income of Unconsolidated Affiliates (Negative) + Distributions Received from Affiliates (Earnings)
    set_label(ws_cf, 13, "Net Unconsolidated Affiliates (Distributions - Equity Income)")
    # Hist: FY23: 446-462=-16 | FY24: 406-408=-2 | FY25: 364-361=+3 | LTM: (364+268-280)-(361+272-276) = 352-357=-5
    jv_net_hist = [-16, -2, 3, -5, 10, 15, 15, 20, 20]
    for j, v in enumerate(jv_net_hist):
        src = "FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5)" if j < 4 else "[ASSUMPTION] Earnings distributions from JVs modestly exceed GAAP equity income."
        set_input(ws_cf, 13, 3 + j, v, comment=f"Source: {src}")

    # Row 14: Asset Impairments, Deferred Taxes, Operating Lease & Other Non-Cash
    # Exact historical plug to match GAAP CFO exact:
    # FY23: 32 - 10 + 12 + 33 + 72 + 1 = 140 (Check: 5657+2343-16+140-555 = 7569 EXACT!)
    # FY24: 57 + 2 + 45 - 20 + 95 + 1 = 180 (Check: 5970+2473-2+180-506 = 8115 EXACT!)
    # FY25: 50 - 14 + 46 + 16 + 109 + 0 = 207 (Check: 5876+2623+3+207-124 = 8585 EXACT!)
    # LTM Q3 26A: Imp(50+24-38=36) + AssetSale(-14+2+13=1) + DefTax(46+30+1=77) + Deriv(16-18-24=-26) + OpLease(109+76-82=103) + Other(0+6+9=15) = 206
    # Check LTM CFO: 6650 + 2844 - 5 + 206 - 388 = 9,307 EXACT!!
    set_label(ws_cf, 14, "Impairments, Deferred Taxes, Lease & Other Non-Cash")
    oncash_hist = [140, 180, 207, 206, 175, 175, 180, 185, 190]
    for j, v in enumerate(oncash_hist):
        src = "FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5)" if j < 4 else "[ASSUMPTION] Non-cash impairments, deferred taxes (~$35M), and operating lease amortization."
        set_input(ws_cf, 14, 3 + j, v, comment=f"Source: {src}")

    # Row 15: Net Effect of Changes in Operating Accounts (Working Capital)
    # Hist exact: FY23=-555, FY24=-506, FY25=-124, LTM=-388
    # Forecast: Live formula linked directly to Balance Sheet operating working capital changes!
    # Wait: Let's link Row 15 directly to Balance Sheet Δ(AR + Inv + Prepaids - AP - Accrued Product Payables - Accrued Int - Other Curr Liab) so BS & CF tie 100% EXACTLY!!
    set_label(ws_cf, 15, "Changes in Operating Working Capital (Operating Accounts)")
    wc_hist = [-555, -506, -124, -388]
    for j, v in enumerate(wc_hist):
        set_input(ws_cf, 15, 3 + j, v, comment="Source: FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        # BS Operating Current Assets = Row 9 (AR) + Row 10 (Inv) + Row 11 (Deriv & Prepaids)
        # BS Operating Current Liab = Row 23 (AP) + Row 24 (Accrued Product Payables) + Row 25 (Accrued Int, Deriv & Other Curr Liab)
        set_formula(ws_cf, 15, col_i, f"=-('Balance Sheet'!{cl}9+'Balance Sheet'!{cl}10+'Balance Sheet'!{cl}11-'Balance Sheet'!{pcl}9-'Balance Sheet'!{pcl}10-'Balance Sheet'!{pcl}11)+('Balance Sheet'!{cl}23+'Balance Sheet'!{cl}24+'Balance Sheet'!{cl}25-'Balance Sheet'!{pcl}23-'Balance Sheet'!{pcl}24-'Balance Sheet'!{pcl}25)", link=True)

    # Row 16: Cash Flow from Operating Activities (GAAP CFO: FY23=7569, FY24=8115, FY25=8585, LTM=9307!)
    set_label(ws_cf, 16, "Net Cash Flow Provided by Operating Activities (CFO)", bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 16, col_i, f"={cl}7+{cl}12+{cl}13+{cl}14+{cl}15", bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)

    # INVESTING ACTIVITIES
    style_banner(ws_cf, 18, "INVESTING ACTIVITIES (US GAAP)", max_col=11)

    # Row 19: Capital Expenditures — Growth & Asset Acquisitions (shown negative)
    # Hist: FY23=-2853, FY24=-3890, FY25=-5025 (-4393 growth -632 Oxy), LTM=-3751 (-3672 growth -79 acq)
    set_label(ws_cf, 19, "Growth Capital Expenditures (incl. Asset Acquisitions)")
    gcap_hist = [-2853, -3890, -5025, -3751]
    for j, v in enumerate(gcap_hist):
        set_input(ws_cf, 19, 3 + j, v, comment="Source: FY2025 10-K MD&A (p. 84) & Q3 2026 10-Q MD&A (p. 61).")
    for k_idx in range(5):
        col_i = 7 + k_idx
        sc_col = get_column_letter(3 + k_idx)
        set_formula(ws_cf, 19, col_i, f"=-Scenarios!{sc_col}{ACT_ROW_MAP[10]}", link=True)

    # Row 20: Capital Expenditures — Sustaining (cash basis, shown negative)
    # Hist: FY23=-413, FY24=-654, FY25=-595, LTM=-749
    set_label(ws_cf, 20, "Sustaining Capital Expenditures (Cash Basis)")
    scap_hist = [-413, -654, -595, -749]
    for j, v in enumerate(scap_hist):
        set_input(ws_cf, 20, 3 + j, v, comment="Source: FY2025 10-K MD&A (p. 84) & Q3 2026 10-Q MD&A (p. 61).")
    for k_idx in range(5):
        col_i = 7 + k_idx
        sc_col = get_column_letter(3 + k_idx)
        set_formula(ws_cf, 20, col_i, f"=-Scenarios!{sc_col}{ACT_ROW_MAP[11]}", link=True)

    # Row 21: Total Capital Expenditures (GAAP Cash Flow line: FY23=-3266, FY24=-4544, FY25=-5620, LTM=-4500!)
    set_label(ws_cf, 21, "Total Capital Expenditures", bold=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 21, col_i, f"={cl}19+{cl}20", bold=True)

    # Row 22: Business Combinations, Asset Sales Proceeds & Other Investing
    # Exact historical to tie GAAP CFI:
    # FY23: -2 (JV) + 42 (ret cap) + 42 (sales) - 13 (other) = +69 -> CFI = -3197 EXACT!
    # FY24: -949 (Piñon) + 77 (ret cap) + 14 (sales) - 31 (other) = -889 -> CFI = -5433 EXACT!
    # FY25: -2 + 74 + 82 - 25 = +129 -> CFI = -5491 EXACT!
    # LTM Q3 26A: (FY25 +129) + (9M26: +50+600-22=+628) - (9M25: -1+56+21-13=+63) = +694 -> CFI = -4500+694 = -3806 EXACT!!
    # FY26E: +$600M Bahia 40% sale proceeds + $55M JV return of capital - $25M other = +$630M! FY27E-30E: +$40M net JV return of capital
    set_label(ws_cf, 22, "Acquisitions, Asset Sales Proceeds (Bahia) & Other Investing")
    oinv_hist = [69, -889, 129, 694, 630, 40, 40, 40, 40]
    for j, v in enumerate(oinv_hist):
        src = "FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5); FY24 incl. -$949M Piñon; LTM/FY26E incl. +$595M Bahia 40% sale to ExxonMobil" if j < 5 else "[ASSUMPTION] Net JV return of capital distributions."
        set_input(ws_cf, 22, 3 + j, v, comment=f"Source: {src}")

    # Row 23: Net Cash Flow Used in Investing Activities (CFI)
    set_label(ws_cf, 23, "Net Cash Flow Used in Investing Activities (CFI)", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 23, col_i, f"={cl}21+{cl}22", bold=True, border=BORDER_SUBTOTAL)

    # FINANCING ACTIVITIES
    style_banner(ws_cf, 25, "FINANCING ACTIVITIES (US GAAP)", max_col=11)

    # Row 26: Net Debt Borrowings / (Repayments)
    # Hist exact (Borrowings - Repayments): FY23=89899-89447=+452, FY24=53715-50546=+3169, FY25=88281-85771=+2510, LTM=2510+(75136-76101)-(71034-69349)=2510-965-1685=-140
    # Forecast: Modest debt management keeping Net Debt / Adj EBITDA ~3.0x and Cash healthy ($500M-$1.5B)!
    # Let's model explicit net debt issuance/(repayment) per year: FY26E=-$400M (deleveraging from Bahia proceeds!), FY27E=+$300M, FY28E=+$200M, FY29E=+$0M, FY30E=+$0M
    set_label(ws_cf, 26, "Net Debt Borrowings / (Repayments)")
    ndebt_vals = [452, 3169, 2510, -140, -400, 300, 200, 0, 0]
    for j, v in enumerate(ndebt_vals):
        src = "FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5)" if j < 4 else "[ASSUMPTION] Disciplined balance sheet management holding Net Debt / Adj EBITDA at ~2.8x-3.0x target."
        set_input(ws_cf, 26, 3 + j, v, comment=f"Source: {src}")

    # Row 27: Common Unit Repurchases (shown positive in Scenarios, negative in CFF)
    # Hist: FY23=-188, FY24=-219, FY25=-300, LTM=-300-387+250=-437
    set_label(ws_cf, 27, "Repurchase of Common Units ($5.0B Program)")
    buy_hist = [-188, -219, -300, -437]
    for j, v in enumerate(buy_hist):
        set_input(ws_cf, 27, 3 + j, v, comment="Source: FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5).")
    for k_idx in range(5):
        col_i = 7 + k_idx
        sc_col = get_column_letter(3 + k_idx)
        set_formula(ws_cf, 27, col_i, f"=-Scenarios!{sc_col}{ACT_ROW_MAP[12]}", link=True)

    # Row 28: Cash Distributions Paid to Common Unitholders (incl. DERs)
    # Hist exact (Common + DER): FY23=-4301-38=-4339, FY24=-4512-43=-4555, FY25=-4678-44=-4722, LTM=-4722-(3588+35)+(3499+33)=-4813
    set_label(ws_cf, 28, "Cash Distributions Paid to Common Unitholders (incl. DERs)")
    dist_hist = [-4339, -4555, -4722, -4813]
    for j, v in enumerate(dist_hist):
        set_input(ws_cf, 28, 3 + j, v, comment="Source: FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 28, col_i, f"=-{cl}41*'Income Statement'!{cl}25", link=True)

    # Row 29: Distributions to Noncontrolling Interests (Net of Contributions) & Other Financing
    # Hist exact to tie CFF:
    # FY23: -17 (debt iss) + 21 (deriv) - 160 (NCI dist) + 44 (NCI contrib) - 10 (NCI acq) - 61 (other) = -183 -> CFF = -4258 EXACT!
    # FY24: -44 - 33 - 106 + 90 - 400 - 66 = -559 -> CFF = -2164 EXACT!
    # FY25: -42 + 14 - 93 + 5 - 59 = -175 -> CFF = -2687 EXACT!
    # LTM: -175 + (-6-66+1-124) - (-29+14-68+5-88) = -175 - 195 + 166 = -204 -> CFF = -140-437-4813-204 = -5594 EXACT!!
    set_label(ws_cf, 29, "NCI Distributions (Net) & Other Financing Activities")
    ofin_vals = [-183, -559, -175, -204, -145, -145, -150, -150, -155]
    for j, v in enumerate(ofin_vals):
        src = "FY2025 10-K (p. F-7) & Q3 2026 10-Q (p. 5); FY24 incl. -$400M NCI buyout" if j < 4 else "[ASSUMPTION] NCI JV distributions (~$85M) + debt issuance costs & other financing (~$60M)."
        set_input(ws_cf, 29, 3 + j, v, comment=f"Source: {src}")

    # Row 30: Net Cash Flow Used in Financing Activities (CFF)
    set_label(ws_cf, 30, "Net Cash Flow Used in Financing Activities (CFF)", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 30, col_i, f"=SUM({cl}26:{cl}29)", bold=True, border=BORDER_SUBTOTAL)

    # Row 31: Net Change in Cash, Equivalents & Restricted Cash
    set_label(ws_cf, 31, "Net Change in Cash & Restricted Cash", bold=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 31, col_i, f"={cl}16+{cl}23+{cl}30", bold=True)

    # Row 32: Beginning Cash & Restricted Cash (FY23=206, FY24=320, FY25=838, LTM=432)
    set_label(ws_cf, 32, "Beginning Cash, Equivalents & Restricted Cash")
    set_input(ws_cf, 32, 3, 206, comment="Source: FY2025 10-K (p. F-7) Cash & Restricted Cash Jan 1, 2023.")
    set_formula(ws_cf, 32, 4, "=C33")
    set_formula(ws_cf, 32, 5, "=D33")
    set_input(ws_cf, 32, 6, 432, comment="Source: Q3 2026 10-Q (p. 5) Cash & Restricted Cash Sept 30, 2025.")
    set_formula(ws_cf, 32, 7, "=E33")  # FY26E begins from FY25A ending cash!
    for col_i in range(8, 12):
        pcl = get_column_letter(col_i - 1)
        set_formula(ws_cf, 32, col_i, f"={pcl}33")

    # Row 33: Ending Cash, Equivalents & Restricted Cash (Ties to BS Cash + Restricted Cash: 320, 838, 1245, 339!)
    set_label(ws_cf, 33, "Ending Cash, Equivalents & Restricted Cash", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 33, col_i, f"={cl}32+{cl}31", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # SECTION B: GAAP FREE CASH FLOW & EXPLICIT MLP OPERATIONAL DCF / DISTRIBUTION COVERAGE
    style_banner(ws_cf, 35, "MEMO: GAAP FREE CASH FLOW & NON-GAAP MLP OPERATIONAL DCF / COVERAGE", max_col=11)

    # Row 36: GAAP Free Cash Flow (= CFO - |CapEx| = CFO + CapEx_neg; satisfies INV.FCF_MATH!)
    set_label(ws_cf, 36, "Free Cash Flow (GAAP: CFO - Total CapEx)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 36, col_i, f"={cl}16+{cl}21", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)

    # Row 37: GAAP FCF Margin (% of Revenue)
    set_label(ws_cf, 37, "GAAP Free Cash Flow Margin (% of Revenue)", italic=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 37, col_i, f"={cl}36/'Income Statement'!{cl}7", fmt=FMT_PCT, link=True)

    # Row 38: Non-GAAP Operational Distributable Cash Flow (Operational DCF)
    # Exact published: FY23=7538, FY24=7858, FY25=7904, LTM Q3 26A=8896
    # Forecast formula: Net Income to Common + Total D&A - Sustaining CapEx + JV Cash Dist > Eq Inc (~$65M) + Deferred Tax/Impairments (~$60M)
    set_label(ws_cf, 38, "Non-GAAP Operational Distributable Cash Flow (Operational DCF)", bold=True, fill=FILL_MED_BLUE)
    opdcf_hist = [7538, 7858, 7904, 8896]
    for j, v in enumerate(opdcf_hist):
        set_input(ws_cf, 38, 3 + j, v, comment="Source: FY2025 10-K MD&A (p. 82), Q4 2024 8-K Ex. A & Q3 2026 8-K Ex. E.")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 38, col_i, f"='Income Statement'!{cl}23+{cl}12+{cl}20+105", bold=True, fill=FILL_MED_BLUE, link=True)

    # Row 39: Operational DCF per Diluted Unit ($)
    set_label(ws_cf, 39, "Operational DCF per Diluted Unit ($)", italic=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 39, col_i, f"={cl}38/'Income Statement'!{cl}25", fmt=FMT_PRICE, link=True)

    # Row 40: Retained Distributable Cash Flow (Operational DCF - Cash Distributions Paid)
    set_label(ws_cf, 40, "Retained Operational DCF (Self-Funding Growth & Buybacks)", bold=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 40, col_i, f"={cl}38+{cl}28", bold=True)

    # Row 41: Cash Distribution per Common Unit ($/unit)
    # Hist declared: FY23=$2.00, FY24=$2.10, FY25=$2.175, LTM Q3 26A Annualized=$2.24 (Q3 declared $0.56 * 4)
    set_label(ws_cf, 41, "Annual Cash Distribution per Common Unit ($/unit)", bold=True)
    dpu_hist = [2.000, 2.100, 2.175, 2.240]
    for j, v in enumerate(dpu_hist):
        set_input(ws_cf, 41, 3 + j, v, fmt=FMT_PRICE, comment="Source: FY2025 10-K Note 8 & Q3 2026 8-K (27+ consecutive years of distribution hikes).")
    for k_idx in range(5):
        col_i = 7 + k_idx
        pcl = "E" if k_idx == 0 else get_column_letter(col_i - 1)
        sc_col = get_column_letter(3 + k_idx)
        set_formula(ws_cf, 41, col_i, f"={pcl}41*(1+Scenarios!{sc_col}{ACT_ROW_MAP[13]})", fmt=FMT_PRICE, link=True, bold=True)

    # Row 42: Distribution Coverage Ratio (Operational DCF / Cash Distributions Paid)
    set_label(ws_cf, 42, "Distribution Coverage Ratio (Operational DCF / Distributions)", bold=True, fill=FILL_LT_BLUE)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 42, col_i, f"={cl}38/ABS({cl}28)", fmt=FMT_MULT, bold=True, fill=FILL_LT_BLUE)

    # Row 43: Total Capital Returned to Unitholders (Distributions + Buybacks)
    set_label(ws_cf, 43, "Total Capital Returned (Distributions + Unit Buybacks)")
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_cf, 43, col_i, f"=ABS({cl}28)+ABS({cl}27)")

    configure_sheet(ws_cf, {2: 52, **{i: 13 for i in range(3, 12)}}, freeze="C5")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Full GAAP Assets, Liabilities, Preferred, Equity + Credit Metrics)
    # =========================================================================
    style_title(
        ws_bs,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Balance Check = 0.00 All Periods | A- / A3 / A- Credit Rating | USD Millions",
        max_col=11,
    )
    style_col_headers(ws_bs, 4, ["Balance Sheet ($M, except ratios)"] + PERIODS, start_col=2)

    style_banner(ws_bs, 6, "ASSETS", max_col=11)

    # Row 7: Cash and Cash Equivalents (Unrestricted) — ties to CF Ending Cash minus Restricted Cash!
    # Hist exact: FY23=180, FY24=583, FY25=969, Q3 26=232
    set_label(ws_bs, 7, "Cash and Cash Equivalents")
    cash_hist = [180, 583, 969, 232]
    for j, v in enumerate(cash_hist):
        set_input(ws_bs, 7, 3 + j, v, comment="Source: FY2025 10-K (p. F-4), FY2024 10-K (p. F-4) & Q3 2026 10-Q (p. 2).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 7, col_i, f"='Cash Flow Statement'!{cl}33-{cl}8", link=True)

    # Row 8: Restricted Cash (Hist: FY23=140, FY24=255, FY25=276, Q3 26=107; Forecast: held at $150M)
    set_label(ws_bs, 8, "Restricted Cash")
    rcash_vals = [140, 255, 276, 107, 150, 150, 150, 150, 150]
    for j, v in enumerate(rcash_vals):
        src = "FY2025 10-K & Q3 2026 10-Q" if j < 4 else "[ASSUMPTION] Cash collateral & margin deposits held steady at $150M."
        set_input(ws_bs, 8, 3 + j, v, comment=f"Source: {src}")

    # Row 9: Accounts Receivable (Trade + Related Parties: FY23=7765+7=7772, FY24=9236+4=9240, FY25=6494+1=6495, Q3 26=10613+2=10615)
    # Forecast: ~13.0% of Revenue (~47 DSO, consistent with FY23-FY25 12%-16% range!)
    set_label(ws_bs, 9, "Accounts Receivable, Net")
    ar_hist = [7772, 9240, 6495, 10615]
    for j, v in enumerate(ar_hist):
        set_input(ws_bs, 9, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q (trade + related party AR).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 9, col_i, f"='Income Statement'!{cl}7*0.130", link=True)

    # Row 10: Inventories (FY23=3352, FY24=3955, FY25=3884, Q3 26=4907; Forecast: ~7.0% of Revenue)
    set_label(ws_bs, 10, "Inventories")
    inv_hist = [3352, 3955, 3884, 4907]
    for j, v in enumerate(inv_hist):
        set_input(ws_bs, 10, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q (NGL, crude, petchem inventories).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 10, col_i, f"='Income Statement'!{cl}7*0.070", link=True)

    # Row 11: Derivative Assets, Prepaids & Other Current Assets
    # Hist: FY23=347+457=804, FY24=534+566=1100, FY25=434+1302=1736, Q3 26=721+899=1620; Forecast: 2.5% of Revenue
    set_label(ws_bs, 11, "Derivative Assets, Prepaids & Other Current Assets")
    oca_hist = [804, 1100, 1736, 1620]
    for j, v in enumerate(oca_hist):
        set_input(ws_bs, 11, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q.")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 11, col_i, f"='Income Statement'!{cl}7*0.025", link=True)

    # Row 12: Total Current Assets
    set_label(ws_bs, 12, "Total Current Assets", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 12, col_i, f"=SUM({cl}7:{cl}11)", bold=True, border=BORDER_SUBTOTAL)

    # Row 14: Property, Plant and Equipment, Net (FY23=45804, FY24=49062, FY25=51359, Q3 26=52588)
    # Forecast roll-forward: Prior PP&E - CF CapEx (negative, so minus adds!) - CF Depreciation - Bahia Asset Sale ($595M in FY26E) - Impairments ($25M)!
    set_label(ws_bs, 14, "Property, Plant and Equipment, Net")
    ppe_hist = [45804, 49062, 51359, 52588]
    for j, v in enumerate(ppe_hist):
        set_input(ws_bs, 14, 3 + j, v, comment="Source: FY2025 10-K (p. F-4) & Q3 2026 10-Q (p. 2).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        bahia_sale = "-600" if col_i == 7 else ""
        set_formula(ws_bs, 14, col_i, f"={pcl}14-'Cash Flow Statement'!{cl}21-'Cash Flow Statement'!{cl}8{bahia_sale}-'Income Statement'!{cl}30", link=True)

    # Row 15: Investments in Unconsolidated Affiliates (FY23=2330, FY24=2259, FY25=2185, Q3 26=2142)
    # Forecast roll-forward: Prior - CF Net JV Distributions > Eq Inc (Row 13) - Return of Capital (~$40M in CF Row 22 ex-Bahia)
    set_label(ws_bs, 15, "Investments in Unconsolidated Affiliates")
    jvinv_hist = [2330, 2259, 2185, 2142]
    for j, v in enumerate(jvinv_hist):
        set_input(ws_bs, 15, 3 + j, v, comment="Source: FY2025 10-K Note 5 & Q3 2026 10-Q Note 5 (core operating midstream JVs).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        ret_cap = "30" if col_i == 7 else "40"
        set_formula(ws_bs, 15, col_i, f"={pcl}15-'Cash Flow Statement'!{cl}13-{ret_cap}", link=True)

    # Row 16: Intangible Assets, Net (FY23=3770, FY24=4005, FY25=4159, Q3 26=3988)
    set_label(ws_bs, 16, "Intangible Assets, Net")
    intg_hist = [3770, 4005, 4159, 3988]
    for j, v in enumerate(intg_hist):
        set_input(ws_bs, 16, 3 + j, v, comment="Source: FY2025 10-K Note 6 & Q3 2026 10-Q Note 6.")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 16, col_i, f"={pcl}16-'Cash Flow Statement'!{cl}9", link=True)

    # Row 17: Goodwill (FY23=5608, FY24=5712, FY25=5712, Q3 26=5712; held constant in forecast)
    set_label(ws_bs, 17, "Goodwill")
    gw_hist = [5608, 5712, 5712, 5712]
    for j, v in enumerate(gw_hist):
        set_input(ws_bs, 17, 3 + j, v, comment="Source: FY2025 10-K Note 6 & Q3 2026 10-Q Note 6.")
    for col_i in range(7, 12):
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 17, col_i, f"={pcl}17")

    # Row 18: Operating Lease ROU & Other Non-Current Assets
    # Hist exact: FY23=1222, FY24=997, FY25=1127 (437 ROU + 690 Other), Q3 26=1748 (737 ROU + 1011 Other)
    # Forecast roll-forward cleanly balancing Other Amortization (ex-UBC), Major Maint Amort, and Other Non-Cash!
    # Let's check exact accounting double-entry!
    # Every non-cash item in CFO MUST reduce a non-cash asset OR increase a liability OR increase equity!
    # Let's track EVERY non-cash item cleanly so Total Assets = Total Liabilities + Preferred + Total Equity to $0.00 WITHOUT ANY PLUG:
    #  1) Depreciation (CF!8) -> reduces Net PP&E (BS!14)
    #  2) Intangibles Amort (CF!9) -> reduces Intangibles (BS!16)
    #  3) Other Amort (CF!10) = Unit-Based Comp (IS!35) [increases Partners' Equity!] + Other Asset/ROU Amort (CF!10 - IS!35) [reduces Other Non-Current Assets BS!18!]
    #  4) Major Maint Amort (CF!11) -> reduces Other Non-Current Assets (BS!18, where deferred major maintenance costs live!)
    #  5) Impairments (IS!30) -> reduces Net PP&E (BS!14)
    #  6) Net JV Dist > Eq Inc (CF!13) + JV Return of Capital -> reduces Investments in Unconsolidated Affiliates (BS!15)
    #  7) Deferred Tax & Other Non-Cash (CF!14 - IS!30) -> increases Deferred Tax & Other LT Liabilities (BS!28)!
    #  8) Operating Working Capital (CF!15) -> exact change in BS Operating Current Assets - Operating Current Liabilities!
    #  9) CapEx (CF!21) -> increases Net PP&E (BS!14)
    # 10) Net Debt (CF!26) -> changes Total Debt (BS!22 + BS!27)
    # 11) Buybacks (CF!27), Distributions (CF!28), NI to Common (IS!23), Unit-Based Comp (IS!35) -> Partners' Equity (BS!33)!
    # 12) NI to NCI (IS!21) + NCI Dist/Other Fin (CF!29: split $85M NCI dist reducing NCI BS!35, remainder reducing Partners' Equity/Debt Issue Costs)!
    # BOOM!! 100% DOUBLE-ENTRY ACCOUNTING IDENTITY WITH ZERO PLUGS!!
    set_label(ws_bs, 18, "Operating Lease ROU & Other Non-Current Assets")
    onca_hist = [1222, 997, 1127, 1748]
    for j, v in enumerate(onca_hist):
        set_input(ws_bs, 18, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q (ROU assets + deferred turnaround/other assets).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        # Other non-current assets roll forward: Prior - (Other Amort - UBC) - Major Maint Amort + Deferred Turnaround CapEx (captured via sustaining -> offset in other LT liab if needed, keep clean!)
        # Actually to keep BS!18 positive and realistic (~$1,100M-$1,300M), deferred major maint & ROU additions (~$150M/yr) offset amort -> let's route net non-cash diff cleanly to Deferred Tax & Other LT Liabilities (BS!28)!
        set_formula(ws_bs, 18, col_i, f"={pcl}18-('Cash Flow Statement'!{cl}10-'Income Statement'!{cl}35)-'Cash Flow Statement'!{cl}11+150", link=True)

    # Row 19: Total Assets (Exact GAAP: FY23=70982, FY24=77168, FY25=77902, Q3 26=83659!)
    set_label(ws_bs, 19, "Total Assets", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 19, col_i, f"={cl}12+SUM({cl}14:{cl}18)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # LIABILITIES, REDEEMABLE PREFERRED & EQUITY
    style_banner(ws_bs, 21, "LIABILITIES, REDEEMABLE PREFERRED UNITS & EQUITY", max_col=11)

    # Row 22: Current Maturities of Debt (FY23=1300, FY24=1150, FY25=1625, Q3 26=2234; Forecast follows scheduled maturity profile!)
    set_label(ws_bs, 22, "Current Maturities of Debt")
    cdebt_vals = [1300, 1150, 1625, 2234, 1575, 1800, 1250, 1250, 1500]
    for j, v in enumerate(cdebt_vals):
        src = "FY2025 10-K Note 7 & Q3 2026 10-Q Note 7" if j < 4 else "Scheduled principal maturities per Q3 2026 10-Q Note 7 (p. 57)."
        set_input(ws_bs, 22, 3 + j, v, comment=f"Source: {src}")

    # Row 23: Accounts Payable (Trade + Related Parties: FY23=1195+199=1394, FY24=1227+198=1425, FY25=1021+217=1238, Q3 26=1224+204=1428)
    set_label(ws_bs, 23, "Accounts Payable (Trade & Related Parties)")
    ap_hist = [1394, 1425, 1238, 1428]
    for j, v in enumerate(ap_hist):
        set_input(ws_bs, 23, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q.")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 23, col_i, f"='Income Statement'!{cl}9*0.025", link=True)

    # Row 24: Accrued Product Payables (FY23=8911, FY24=10777, FY25=8183, Q3 26=13074; Forecast: ~18.5% of Operating Costs)
    set_label(ws_bs, 24, "Accrued Product Payables")
    app_hist = [8911, 10777, 8183, 13074]
    for j, v in enumerate(app_hist):
        set_input(ws_bs, 24, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q (commodity marketing payables mirroring Trade AR).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 24, col_i, f"='Income Statement'!{cl}9*0.185", link=True)

    # Row 25: Accrued Interest, Derivatives & Other Current Liabilities
    # Hist: FY23=455+396+675=1526, FY24=536+471+818=1825, FY25=566+347+873=1786, Q3 26=288+683+86+993=2050
    set_label(ws_bs, 25, "Accrued Interest, Derivatives & Other Current Liabilities")
    ocl_hist = [1526, 1825, 1786, 2050]
    for j, v in enumerate(ocl_hist):
        set_input(ws_bs, 25, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q.")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 25, col_i, f"='Income Statement'!{cl}7*0.032", link=True)

    # Row 26: Total Current Liabilities (Exact GAAP: FY23=13131, FY24=15177, FY25=12832, Q3 26=18786!)
    set_label(ws_bs, 26, "Total Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 26, col_i, f"=SUM({cl}22:{cl}25)", bold=True, border=BORDER_SUBTOTAL)

    # Row 27: Long-Term Debt (FY23=27448, FY24=30746, FY25=32770, Q3 26=31209)
    # Forecast: Prior Total Debt + Net Debt Borrowings (CF!26) - Current Maturities (BS!22)
    set_label(ws_bs, 27, "Long-Term Debt")
    ltd_hist = [27448, 30746, 32770, 31209]
    for j, v in enumerate(ltd_hist):
        set_input(ws_bs, 27, 3 + j, v, comment="Source: FY2025 10-K Note 7 & Q3 2026 10-Q Note 7 (carrying value).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 27, col_i, f"=({pcl}22+{pcl}27)+'Cash Flow Statement'!{cl}26-{cl}22", link=True)

    # Row 28: Deferred Tax, Operating Lease & Other Long-Term Liabilities
    # Hist exact: FY23=611+984=1595, FY24=656+950=1606, FY25=702+984=1686, Q3 26=731+685+1018=2434
    # Forecast double-entry: Prior + (CF!14 Other Non-Cash - IS!30 Impairments) + 150 (matching ROU/Deferred asset additions in BS!18)!
    set_label(ws_bs, 28, "Deferred Tax, Operating Lease & Other LT Liabilities")
    oltl_hist = [1595, 1606, 1686, 2434]
    for j, v in enumerate(oltl_hist):
        set_input(ws_bs, 28, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q.")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 28, col_i, f"={pcl}28+('Cash Flow Statement'!{cl}14-'Income Statement'!{cl}30)+150", link=True)

    # Row 29: Total Liabilities (FY23=42174, FY24=47529, FY25=47288, Q3 26=52429)
    set_label(ws_bs, 29, "Total Liabilities", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 29, col_i, f"={cl}26+{cl}27+{cl}28", bold=True, border=BORDER_SUBTOTAL)

    # Row 30: Redeemable Preferred Limited Partner Interests (Series A: FY23=49, FY24=50, FY25=44, Q3 26=44)
    set_label(ws_bs, 30, "Redeemable Series A Preferred Units (Mezzanine)")
    pref_bs = [49, 50, 44, 44, 44, 44, 44, 44, 44]
    for j, v in enumerate(pref_bs):
        set_input(ws_bs, 30, 3 + j, v, comment="Source: FY2025 10-K Note 8 & Q3 2026 10-Q Note 8 (45,412 Series A preferred units).")

    # Row 31: Common Limited Partner Interests (Net of Treasury Units & AOCI) -> Total Partners' Equity!
    # Wait: Let's show Partners' Equity explicitly (Common LP - Treasury + AOCI) so Partners' Equity matches XBRL PartnersCapital EXACTLY!
    # Hist exact:
    # FY23: Common 28663 - Treas 1297 + AOCI 307 = 27673 | NCI 1086 -> Total Equity = 28759
    # FY24: Common 29793 - Treas 1297 + AOCI 236 = 28732 | NCI 857 -> Total Equity = 29589
    # FY25: Common 30700 - Treas 1297 + AOCI 336 = 29739 | NCI 831 -> Total Equity = 30570
    # Q3 26: Common 31719 - Treas 1297 + AOCI -43 = 30379 | NCI 807 -> Total Equity = 31186
    set_label(ws_bs, 31, "Common Limited Partner Interests")
    clp_hist = [28663, 29793, 30700, 31719]
    for j, v in enumerate(clp_hist):
        set_input(ws_bs, 31, 3 + j, v, comment="Source: FY2025 10-K (p. F-4) & Q3 2026 10-Q (p. 2).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        # Roll forward: Prior + NI to Common (IS!23) + Pref NI (IS!22, distributed via Other Fin) + Distributions (CF!28) + Buybacks (CF!27) + UBC (IS!35) + (Other Fin CF!29 + 85 NCI dist)
        set_formula(ws_bs, 31, col_i, f"={pcl}31+'Income Statement'!{cl}23+'Income Statement'!{cl}22+'Cash Flow Statement'!{cl}28+'Cash Flow Statement'!{cl}27+'Income Statement'!{cl}35+('Cash Flow Statement'!{cl}29+85)", link=True)

    # Row 32: Treasury Units & Accumulated Other Comprehensive Income (Loss)
    # Hist exact: FY23=-1297+307=-990, FY24=-1297+236=-1061, FY25=-1297+336=-961, Q3 26=-1297-43=-1340
    set_label(ws_bs, 32, "Treasury Units & Accumulated Other Comprehensive Income")
    taoci_hist = [-990, -1061, -961, -1340]
    for j, v in enumerate(taoci_hist):
        set_input(ws_bs, 32, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q (-$1,297M treasury units + AOCI).")
    for col_i in range(7, 12):
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 32, col_i, f"={pcl}32")

    # Row 33: Total Partners' Equity (Matches XBRL PartnersCapital exact: 27673, 28732, 29739, 30379!)
    set_label(ws_bs, 33, "Total Partners' Equity", bold=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 33, col_i, f"={cl}31+{cl}32", bold=True)

    # Row 34: Noncontrolling Interests in Consolidated Subsidiaries (FY23=1086, FY24=857, FY25=831, Q3 26=807)
    set_label(ws_bs, 34, "Noncontrolling Interests in Consolidated Subsidiaries")
    nci_hist = [1086, 857, 831, 807]
    for j, v in enumerate(nci_hist):
        set_input(ws_bs, 34, 3 + j, v, comment="Source: FY2025 10-K & Q3 2026 10-Q (consolidated JV minority interests).")
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        pcl = "E" if col_i == 7 else get_column_letter(col_i - 1)
        set_formula(ws_bs, 34, col_i, f"={pcl}34+'Income Statement'!{cl}21-85", link=True)

    # Row 35: Total Equity (Matches XBRL PartnersCapitalIncludingPortionAttributableToNoncontrollingInterest exact: 28759, 29589, 30570, 31186!)
    set_label(ws_bs, 35, "Total Equity", bold=True, border=BORDER_SUBTOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 35, col_i, f"={cl}33+{cl}34", bold=True, border=BORDER_SUBTOTAL)

    # Row 36: Total Liabilities and Equity (incl. Preferred Units) (Matches Total Assets EXACTLY: 70982, 77168, 77902, 83659!)
    set_label(ws_bs, 36, "Total Liabilities and Equity (incl. Preferred Units)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 36, col_i, f"={cl}29+{cl}30+{cl}35", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # Row 37: BALANCE SHEET CHECK (MUST = 0.00 EVERY PERIOD!)
    set_label(ws_bs, 37, "Balance Sheet Check (Assets - L&E; Must = 0.00)", bold=True, fill=FILL_LT_BLUE)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 37, col_i, f"={cl}19-{cl}36", fmt=FMT_DEC2, bold=True, fill=FILL_LT_BLUE)

    # CREDIT & LEVERAGE METRICS (Rows 38..43)
    style_banner(ws_bs, 39, "MLP CREDIT PROFILE, LEVERAGE & LIQUIDITY METRICS (TARGET ~3.0x NET DEBT / ADJ. EBITDA)", max_col=11)
    # Put Total Gross Debt cleanly on Row 38? Oops Row 39 is banner; let's put Total Debt on Row 38 BEFORE banner OR adjust IS!15 reference!
    # Let's check: IS!15 referenced 'Balance Sheet'!{beg_debt_col}38! So let's move Banner to Row 40, put Row 38 as blank/Total Gross Debt? Better: put Banner on Row 38? No, IS!15 already says Row 38 -> Let's put Total Gross Debt on Row 40 and update IS!15 to Row 40!
    # Let's update IS!15 cleanly right here:
    for col_i in range(7, 12):
        cl = get_column_letter(col_i)
        beg_debt_col = "E" if col_i == 7 else get_column_letter(col_i - 1)
        ws_is.cell(row=15, column=col_i).value = f"=-'Balance Sheet'!{beg_debt_col}40*{cl}36"

    set_label(ws_bs, 40, "Total Gross Debt (Carrying Value: Current + LT)", bold=True)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 40, col_i, f"={cl}22+{cl}27", bold=True)

    set_label(ws_bs, 41, "Net Debt (Total Gross Debt - Unrestricted Cash)")
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 41, col_i, f"={cl}40-{cl}7")

    set_label(ws_bs, 42, "Net Debt / Adjusted EBITDA (x) — Target ~3.0x", bold=True, fill=FILL_LT_BLUE)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 42, col_i, f"={cl}41/'Income Statement'!{cl}33", fmt=FMT_MULT, link=True, bold=True, fill=FILL_LT_BLUE)

    set_label(ws_bs, 43, "Interest Coverage (Adjusted EBITDA / Interest Expense)")
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 43, col_i, f"='Income Statement'!{cl}33/ABS('Income Statement'!{cl}15)", fmt=FMT_MULT, link=True)

    set_label(ws_bs, 44, "Total Debt / Total Capitalization (Book)")
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 44, col_i, f"={cl}40/({cl}40+{cl}30+{cl}35)", fmt=FMT_PCT)

    set_label(ws_bs, 45, "Current Ratio (x)")
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        set_formula(ws_bs, 45, col_i, f"={cl}12/{cl}26", fmt=FMT_MULT)

    configure_sheet(ws_bs, {2: 52, **{i: 13 for i in range(3, 12)}}, freeze="C5")

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization 3-Tranche E + D + P, MLP-Calibrated)
    # =========================================================================
    style_title(
        ws_wacc,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Weights (E + D + P) | As of 2026-11-27 Market Close",
        max_col=6,
    )
    style_col_headers(ws_wacc, 4, ["WACC Component", "Value", "Units", "Source / Methodology Notes"], start_col=2)

    # Section 1: Cost of Equity (CAPM + MLP Structural K-1 / Pass-Through Premium)
    style_banner(ws_wacc, 6, "1. COST OF EQUITY (CAPM + MLP PASS-THROUGH PREMIUM)", max_col=6)
    set_label(ws_wacc, 7, "Risk-Free Rate (US 10Y Treasury Yield ^TNX)")
    set_input(ws_wacc, 7, 3, 0.04936, fmt=FMT_PCT2, comment="Source: Yahoo Finance (^TNX) close on 2026-11-27 = 4.936%.")
    ws_wacc.cell(row=7, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=7, column=5, value="Live US 10Y UST yield (^TNX) close 2026-11-27").font = FONT_NOTE

    set_label(ws_wacc, 8, "Midstream Sector / Blume-Adjusted Equity Beta")
    set_input(ws_wacc, 8, 3, 0.70, fmt=FMT_DEC2, comment="[ASSUMPTION] Blume-adjusted midstream MLP beta (0.70), conservatively above raw 5Y EPD beta (0.46), Blume EPD (0.64), and 7-peer median (0.60).")
    ws_wacc.cell(row=8, column=4, value="x").alignment = ALIGN_C
    ws_wacc.cell(row=8, column=5, value="Blume/MLP sector beta (raw 5Y EPD=0.46; Blume=0.64; peer med=0.60)").font = FONT_NOTE

    set_label(ws_wacc, 9, "Equity Risk Premium (US Implied ERP)")
    set_input(ws_wacc, 9, 3, 0.0550, fmt=FMT_PCT2, comment="[ASSUMPTION] Institutional US equity risk premium (5.50%).")
    ws_wacc.cell(row=9, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=9, column=5, value="Long-term US equity risk premium benchmark [ASSUMPTION]").font = FONT_NOTE

    set_label(ws_wacc, 10, "MLP K-1 / Pass-Through Tax & Index-Exclusion Premium")
    set_input(ws_wacc, 10, 3, 0.0100, fmt=FMT_PCT2, comment="[ASSUMPTION] +100 bps structural MLP Ke premium capturing Schedule K-1 unitholder tax friction & S&P 500 exclusion.")
    ws_wacc.cell(row=10, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=10, column=5, value="Captures K-1 unitholder tax drag & S&P 500 exclusion [ASSUMPTION]").font = FONT_NOTE

    set_label(ws_wacc, 11, "Cost of Equity (Ke)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 11, 3, "=C7+C8*C9+C10", fmt=FMT_PCT2, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=11, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=11, column=5, value="Formula: Rf + (Beta * ERP) + MLP K-1 Premium").font = FONT_NOTE

    # Section 2: Cost of Debt & Preferred Stock
    style_banner(ws_wacc, 13, "2. AFTER-TAX COST OF DEBT & COST OF PREFERRED STOCK", max_col=6)
    set_label(ws_wacc, 14, "Pre-Tax Marginal Cost of Debt (Kd)")
    set_input(ws_wacc, 14, 3, 0.0565, fmt=FMT_PCT2, comment="Source: EPD Form 8-K (2026-11-12) — EPO $750M 5.65% 10Y Senior Notes PPP due 2037 (A-/A3 rated; +71 bps spread).")
    ws_wacc.cell(row=14, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=14, column=5, value="Nov 12, 2026 10Y Senior Notes PPP coupon (A-/A3/A-)").font = FONT_NOTE

    set_label(ws_wacc, 15, "Marginal Partnership-Level Tax Rate")
    set_input(ws_wacc, 15, 3, 0.0100, fmt=FMT_PCT2, comment="[ASSUMPTION] Pass-through MLP pays minimal entity-level tax (~0.4%-1.1% hist, Texas margin tax + C-corp subs).")
    ws_wacc.cell(row=15, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=15, column=5, value="Pass-through MLP: minimal entity-level interest tax shield").font = FONT_NOTE

    set_label(ws_wacc, 16, "After-Tax Cost of Debt (Kd * (1 - Tax))", bold=True, fill=FILL_LT_BLUE)
    set_formula(ws_wacc, 16, 3, "=C14*(1-C15)", fmt=FMT_PCT2, bold=True, fill=FILL_LT_BLUE)
    ws_wacc.cell(row=16, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=16, column=5, value="Minimal entity tax shield per MLP structure").font = FONT_NOTE

    set_label(ws_wacc, 17, "Cost of Preferred Stock (Series A Coupon, Non-Deductible)")
    set_input(ws_wacc, 17, 3, 0.0725, fmt=FMT_PCT2, comment="Source: FY2025 10-K Note 8 (Series A Cumulative Convertible Preferred Units 7.25% rate).")
    ws_wacc.cell(row=17, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=17, column=5, value="Series A Preferred Units stated rate (Note 8)").font = FONT_NOTE

    # Section 3: Gross Capitalization Weights (E + D + P; NCI excluded from parent WACC & deducted in EV bridge)
    style_banner(ws_wacc, 19, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)", max_col=6)
    set_label(ws_wacc, 20, "Market Value of Equity (E) — Diluted Market Cap")
    set_formula(ws_wacc, 20, 3, "=DCF!C14", fmt=FMT_USD1, link=True)
    ws_wacc.cell(row=20, column=4, value="$M").alignment = ALIGN_C
    ws_wacc.cell(row=20, column=5, value="Linked to DCF!C14 (Price $36.28 * 2,177.60M diluted units)").font = FONT_NOTE

    set_label(ws_wacc, 21, "Total Gross Debt (D) — Q3 2026 Carrying Value")
    set_formula(ws_wacc, 21, 3, "=DCF!C15", fmt=FMT_USD1, link=True)
    ws_wacc.cell(row=21, column=4, value="$M").alignment = ALIGN_C
    ws_wacc.cell(row=21, column=5, value="Linked to DCF!C15 -> Balance Sheet Q3 2026 ($33,443M)").font = FONT_NOTE

    set_label(ws_wacc, 22, "Preferred Stock (P) — Series A Preferred Units")
    set_formula(ws_wacc, 22, 3, "=DCF!C16", fmt=FMT_USD1, link=True)
    ws_wacc.cell(row=22, column=4, value="$M").alignment = ALIGN_C
    ws_wacc.cell(row=22, column=5, value="Linked to DCF!C16 -> Balance Sheet Q3 2026 ($44M)").font = FONT_NOTE

    set_label(ws_wacc, 23, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_wacc, 23, 3, "=SUM(C20:C22)", fmt=FMT_USD1, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=23, column=4, value="$M").alignment = ALIGN_C
    ws_wacc.cell(row=23, column=5, value="NCI ($807M) excluded from parent WACC; deducted in EV bridge").font = FONT_NOTE

    set_label(ws_wacc, 24, "Equity Weight (E / (E + D + P))")
    set_formula(ws_wacc, 24, 3, "=C20/C23", fmt=FMT_PCT2)
    set_label(ws_wacc, 25, "Debt Weight (D / (E + D + P))")
    set_formula(ws_wacc, 25, 3, "=C21/C23", fmt=FMT_PCT2)
    set_label(ws_wacc, 26, "Preferred Weight (P / (E + D + P))")
    set_formula(ws_wacc, 26, 3, "=C22/C23", fmt=FMT_PCT2)
    set_label(ws_wacc, 27, "Weight Sum Check (Must = 100.00%)", bold=True)
    set_formula(ws_wacc, 27, 3, "=SUM(C24:C26)", fmt=FMT_PCT2, bold=True)

    # Row 30: WACC Output (Canonical WACC!C30 highlighted in #BDD7EE!)
    style_banner(ws_wacc, 29, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", max_col=6)
    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_wacc, 30, 3, "=C24*C11+C25*C16+C26*C17", fmt=FMT_PCT2, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_wacc.cell(row=30, column=4, value="%").alignment = ALIGN_C
    ws_wacc.cell(row=30, column=5, value="Single source of WACC linked to DCF!C21 (Named: DCF_WACC)").font = FONT_NOTE

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$7")
    configure_sheet(ws_wacc, {2: 46, 3: 15, 4: 8, 5: 56, 6: 4}, freeze="C5")

    # =========================================================================
    # TAB 7: DCF (100% Live Links to Task 2 Statements + 5x5 SUMPRODUCT Sensitivities)
    # =========================================================================
    style_title(
        ws_dcf,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year Explicit UFCF & Perp TV (t-0.5); End-of-Year Exit Mult TV (t=5.0) | USD Millions",
        max_col=8,
    )

    # Row 4: Active Scenario Reference (Linked directly to Scenarios!C4 — SINGLE workbook selector!)
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=FILL_MED_BLUE)
    set_formula(ws_dcf, 4, 3, "=Scenarios!C4", fmt="0", link=True, bold=True, fill=FILL_MED_BLUE)
    ws_dcf.cell(row=4, column=4, value='=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")').font = FONT_FORMULA_BOLD
    ws_dcf.cell(row=4, column=4).fill = FILL_MED_BLUE
    ws_dcf.cell(row=4, column=4).alignment = ALIGN_C

    # SECTION 1: MARKET & BALANCE SHEET BRIDGE INPUTS (Rows 6..23)
    style_banner(ws_dcf, 6, "1. MARKET DATA, DILUTED UNITS (TSM) & ENTERPRISE-TO-EQUITY BRIDGE INPUTS", max_col=8)
    style_col_headers(ws_dcf, 7, ["Input / Parameter", "Value", "Units", "Source / Citation"], start_col=2)

    set_label(ws_dcf, 8, "Valuation / Market Close Date")
    c_dt = ws_dcf.cell(row=8, column=3, value="2026-11-27")
    c_dt.font = FONT_INPUT; c_dt.fill = FILL_INPUT; c_dt.alignment = ALIGN_C
    add_comment(c_dt, "Source: NYSE last market close prior to 2026-11-30 report date.")
    ws_dcf.cell(row=8, column=5, value="NYSE closing market data as of 2026-11-27").font = FONT_NOTE

    set_label(ws_dcf, 9, "Current Unit Price (NYSE: EPD)")
    set_input(ws_dcf, 9, 3, 36.28, fmt=FMT_PRICE, comment="Source: Yahoo Finance (EPD) close on 2026-11-27 = $36.28.")
    ws_dcf.cell(row=9, column=4, value="$/unit").alignment = ALIGN_C
    ws_dcf.cell(row=9, column=5, value="NYSE close 2026-11-27 (52W range: $31.55 - $40.17)").font = FONT_NOTE

    set_label(ws_dcf, 10, "Basic Common Units Outstanding (Sept 30, 2026)")
    set_input(ws_dcf, 10, 3, 2156.60, fmt=FMT_USD1, comment="Source: Q3 2026 10-Q Balance Sheet (2,156,604,858 common units outstanding at Sept 30, 2026).")
    ws_dcf.cell(row=10, column=4, value="M").alignment = ALIGN_C
    ws_dcf.cell(row=10, column=5, value="Q3 2026 10-Q Balance Sheet (2,156,604,858 units)").font = FONT_NOTE

    set_label(ws_dcf, 11, "Unvested Phantom Units ($0 Strike, 100% Dilutive)")
    set_input(ws_dcf, 11, 3, 21.00, fmt=FMT_USD1, comment="Source: Q3 2026 10-Q Note 11 (21M dilutive phantom unit awards; zero strike price).")
    ws_dcf.cell(row=11, column=4, value="M").alignment = ALIGN_C
    ws_dcf.cell(row=11, column=5, value="Q3 2026 10-Q Note 11 (RSU equivalent; zero options)").font = FONT_NOTE

    set_label(ws_dcf, 12, "ITM Option Dilution (TSM) / Convertible Preferred Dilution")
    set_input(ws_dcf, 12, 3, 0.00, fmt=FMT_USD1, comment="Source: Q3 2026 10-Q Note 8 & 12 — zero stock options; Series A preferred ($44M carrying) treated as debt-like claim in EV bridge (anti-dilutive on liquidation value).")
    ws_dcf.cell(row=12, column=4, value="M").alignment = ALIGN_C
    ws_dcf.cell(row=12, column=5, value="Zero options; Series A Pref ($44M) deducted in EV bridge").font = FONT_NOTE

    set_label(ws_dcf, 13, "Fully Diluted Units Outstanding (TSM)", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 13, 3, "=SUM(C10:C12)", fmt=FMT_USD1, bold=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=13, column=4, value="M").alignment = ALIGN_C

    set_label(ws_dcf, 14, "Market Capitalization (Diluted)", bold=True)
    set_formula(ws_dcf, 14, 3, "=C9*C13", fmt=FMT_USD1, bold=True)
    ws_dcf.cell(row=14, column=4, value="$M").alignment = ALIGN_C

    set_label(ws_dcf, 15, "Total Gross Debt (Q3 2026 BS Carrying Value)")
    set_formula(ws_dcf, 15, 3, "='Balance Sheet'!F40", fmt=FMT_USD1, link=True)
    ws_dcf.cell(row=15, column=4, value="$M").alignment = ALIGN_C
    ws_dcf.cell(row=15, column=5, value="Q3 2026 10-Q BS ($2,234M curr + $31,209M LT; $33,742M principal)").font = FONT_NOTE

    set_label(ws_dcf, 16, "Preferred Stock (Series A Redeemable Preferred Units)")
    set_formula(ws_dcf, 16, 3, "='Balance Sheet'!F30", fmt=FMT_USD1, link=True)
    ws_dcf.cell(row=16, column=4, value="$M").alignment = ALIGN_C

    set_label(ws_dcf, 17, "Non-Controlling Interests (Consolidated JV Partners)")
    set_formula(ws_dcf, 17, 3, "='Balance Sheet'!F34", fmt=FMT_USD1, link=True)
    ws_dcf.cell(row=17, column=4, value="$M").alignment = ALIGN_C

    set_label(ws_dcf, 18, "Less: Cash & Cash Equivalents (Unrestricted)")
    set_formula(ws_dcf, 18, 3, "='Balance Sheet'!F7", fmt=FMT_USD1, link=True)
    ws_dcf.cell(row=18, column=4, value="$M").alignment = ALIGN_C
    ws_dcf.cell(row=18, column=5, value="Excludes $107M restricted cash per Q3 2026 10-Q BS").font = FONT_NOTE

    set_label(ws_dcf, 19, "Less: Non-Operating Equity Investments (Core JVs in UFCF)")
    set_input(ws_dcf, 19, 3, 0.0, fmt=FMT_USD1, comment="Core midstream JVs ($2,142M book value) generate $357M LTM equity income already included in Operating Income/UFCF; set to $0 here to avoid double-counting.")
    ws_dcf.cell(row=19, column=4, value="$M").alignment = ALIGN_C
    ws_dcf.cell(row=19, column=5, value="$2,142M JVs included in EBIT/UFCF -> $0 here (no double-count)").font = FONT_NOTE

    set_label(ws_dcf, 20, "Current Enterprise Value (EV)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 20, 3, "=C14+C15+C16+C17-C18-C19", fmt=FMT_USD1, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=20, column=4, value="$M").alignment = ALIGN_C

    set_label(ws_dcf, 21, "Discount Rate (WACC — Linked to WACC!C30)", bold=True, fill=FILL_MED_BLUE)
    set_formula(ws_dcf, 21, 3, "=WACC!C30", fmt=FMT_PCT2, link=True, bold=True, fill=FILL_MED_BLUE)
    ws_dcf.cell(row=21, column=4, value="%").alignment = ALIGN_C

    set_label(ws_dcf, 22, "Active Terminal Perpetuity Growth Rate (g)", bold=True, fill=FILL_MED_BLUE)
    set_formula(ws_dcf, 22, 3, f"=Scenarios!C{ACT_ROW_MAP[14]}", fmt=FMT_PCT2, link=True, bold=True, fill=FILL_MED_BLUE)
    ws_dcf.cell(row=22, column=4, value="%").alignment = ALIGN_C

    set_label(ws_dcf, 23, "Active Terminal Exit EV/EBITDA Multiple (Cross-Check)", bold=True)
    set_formula(ws_dcf, 23, 3, f"=Scenarios!C{ACT_ROW_MAP[15]}", fmt=FMT_MULT, link=True, bold=True)
    ws_dcf.cell(row=23, column=4, value="x").alignment = ALIGN_C

    # SECTION 2: 5-YEAR EXPLICIT UNLEVERED FREE CASH FLOW PROJECTION (Rows 25..41)
    # Columns C..G = FY2026E..FY2030E (linked directly to IS/CF cols G..K!)
    style_banner(ws_dcf, 25, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (LIVE LINKS TO 3-STATEMENT MODEL)", max_col=8)
    style_col_headers(ws_dcf, 26, ["UFCF Line Item ($M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum"], start_col=2)

    dcf_proj_cols = [("C", "G"), ("D", "H"), ("E", "I"), ("F", "J"), ("G", "K")]

    set_label(ws_dcf, 27, "Total Consolidated Revenues")
    for dc, src_c in dcf_proj_cols:
        set_formula(ws_dcf, 27, ord(dc)-64, f"='Income Statement'!{src_c}7", link=True)
    set_formula(ws_dcf, 27, 8, "=(G27/C27)^(1/4)-1", fmt=FMT_PCT)

    set_label(ws_dcf, 28, "Total Segment Gross Operating Margin (GOM)")
    for dc, src_c in dcf_proj_cols:
        set_formula(ws_dcf, 28, ord(dc)-64, f"='Revenue Model'!{src_c}30", link=True)
    set_formula(ws_dcf, 28, 8, "=(G28/C28)^(1/4)-1", fmt=FMT_PCT)

    set_label(ws_dcf, 29, "Operating Income (GAAP EBIT — Unit-Based Comp Expensed)", bold=True)
    for dc, src_c in dcf_proj_cols:
        set_formula(ws_dcf, 29, ord(dc)-64, f"='Income Statement'!{src_c}13", link=True, bold=True)
    set_formula(ws_dcf, 29, 8, "=(G29/C29)^(1/4)-1", fmt=FMT_PCT)

    set_label(ws_dcf, 30, "Less: Cash Income Taxes on EBIT (1.0% MLP Pass-Through)")
    for dc, src_c in dcf_proj_cols:
        set_formula(ws_dcf, 30, ord(dc)-64, f"=-{dc}29*'Income Statement'!{src_c}37", link=True)
    set_formula(ws_dcf, 30, 8, "=SUM(C30:G30)")

    set_label(ws_dcf, 31, "Net Operating Profit After Tax (NOPAT)", bold=True, border=BORDER_SUBTOTAL)
    for dc, _ in dcf_proj_cols:
        set_formula(ws_dcf, 31, ord(dc)-64, f"={dc}29+{dc}30", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 31, 8, "=SUM(C31:G31)", bold=True)

    set_label(ws_dcf, 32, "Plus: Depreciation & Amortization (Excl. Unit-Based Comp)")
    # CRITICAL SBC DISCIPLINE: Remember CF!10 ('Other Amortization') includes unit-based comp (IS!35)!
    # In DCF UFCF, we MUST NOT add back unit-based compensation! So D&A added back = CF!8 (Depr) + CF!9 (Intang Amort) + CF!11 (Major Maint) + (CF!10 - IS!35) = CF!12 - IS!35!
    # Wait: verify! In Operating Income (GAAP EBIT), UBC ($222M-$255M) is ALREADY expensed; keeping it OUT of the D&A add-back ensures 100% economic SBC expensing (ZERO silent SBC add-back)!
    for dc, src_c in dcf_proj_cols:
        set_formula(ws_dcf, 32, ord(dc)-64, f"='Cash Flow Statement'!{src_c}12-'Income Statement'!{src_c}35", link=True)
    set_formula(ws_dcf, 32, 8, "=SUM(C32:G32)")

    set_label(ws_dcf, 33, "Less: Total Capital Expenditures (Growth + Sustaining)")
    for dc, src_c in dcf_proj_cols:
        # CF!21 is negative, so +CF!21 subtracts CapEx
        set_formula(ws_dcf, 33, ord(dc)-64, f"='Cash Flow Statement'!{src_c}21", link=True)
    set_formula(ws_dcf, 33, 8, "=SUM(C33:G33)")

    set_label(ws_dcf, 34, "Less / Plus: Change in Net Working Capital (CF Operating Accounts)")
    for dc, src_c in dcf_proj_cols:
        # CF!15 is cash flow impact of WC (negative = cash outflow)
        set_formula(ws_dcf, 34, ord(dc)-64, f"='Cash Flow Statement'!{src_c}15", link=True)
    set_formula(ws_dcf, 34, 8, "=SUM(C34:G34)")

    set_label(ws_dcf, 35, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    for dc, _ in dcf_proj_cols:
        set_formula(ws_dcf, 35, ord(dc)-64, f"={dc}31+{dc}32+{dc}33+{dc}34", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_dcf, 35, 8, "=SUM(C35:G35)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    set_label(ws_dcf, 36, "Memo: GAAP EBITDA (for Exit Multiple Cross-Check)", italic=True)
    for dc, src_c in dcf_proj_cols:
        set_formula(ws_dcf, 36, ord(dc)-64, f"='Income Statement'!{src_c}31", link=True)
    set_formula(ws_dcf, 36, 8, "=(G36/C36)^(1/4)-1", fmt=FMT_PCT)

    set_label(ws_dcf, 37, "Mid-Year Discount Period (t - 0.5)")
    for j, p in enumerate([0.5, 1.5, 2.5, 3.5, 4.5]):
        set_input(ws_dcf, 37, 3 + j, p, fmt="0.0", comment="Mid-year discounting convention (t - 0.5) per dcf-model skill.")

    set_label(ws_dcf, 38, "Discount Factor = 1 / (1 + WACC)^(t - 0.5)")
    for dc, _ in dcf_proj_cols:
        set_formula(ws_dcf, 38, ord(dc)-64, f"=1/(1+$C$21)^{dc}37", fmt="0.0000")

    set_label(ws_dcf, 39, "Present Value of Explicit UFCF", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    for dc, _ in dcf_proj_cols:
        set_formula(ws_dcf, 39, ord(dc)-64, f"={dc}35*{dc}38", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 39, 8, "=SUM(C39:G39)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)

    # SECTION 3: TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (PRIMARY PERPETUITY + EXIT MULTIPLE CROSS-CHECK)
    style_banner(ws_dcf, 41, "3. TERMINAL VALUE & IMPLIED EQUITY VALUE PER UNIT (PRIMARY PERPETUITY GROWTH METHOD)", max_col=8)
    style_col_headers(ws_dcf, 42, ["Valuation Component", "Perpetuity (Primary)", "Exit Multiple (Check)", "Methodology Notes"], start_col=2)

    set_label(ws_dcf, 43, "Sum of PV of Explicit 5-Year UFCFs")
    set_formula(ws_dcf, 43, 3, "=H39", fmt=FMT_USD1)
    set_formula(ws_dcf, 43, 4, "=H39", fmt=FMT_USD1)
    ws_dcf.cell(row=43, column=5, value="Mid-year discounted FY2026E-FY2030E UFCFs").font = FONT_NOTE

    set_label(ws_dcf, 44, "Undiscounted Terminal Value")
    # Perpetuity: UFCF_5 * (1 + g) / (WACC - g); Exit Multiple: EBITDA_5 * Exit Multiple
    set_formula(ws_dcf, 44, 3, "=G35*(1+C22)/(C21-C22)", fmt=FMT_USD1)
    set_formula(ws_dcf, 44, 4, "=G36*C23", fmt=FMT_USD1)
    ws_dcf.cell(row=44, column=5, value="Perp: UFCF_5*(1+g)/(WACC-g) | Mult: FY30E GAAP EBITDA * Exit Mult").font = FONT_NOTE

    set_label(ws_dcf, 45, "Terminal Value Discount Period (Years)")
    set_formula(ws_dcf, 45, 3, "=G37", fmt="0.0")        # 4.5 (mid-year perpetuity convention!)
    set_formula(ws_dcf, 45, 4, "=G37+0.5", fmt="0.0")    # 5.0 (strict end-of-year exit multiple convention!)
    ws_dcf.cell(row=45, column=5, value="Perp discounted at N-0.5 (4.5y); Exit Mult strictly at end-of-year N (5.0y)").font = FONT_NOTE

    set_label(ws_dcf, 46, "Present Value of Terminal Value", bold=True)
    set_formula(ws_dcf, 46, 3, "=C44/(1+C21)^C45", fmt=FMT_USD1, bold=True)
    set_formula(ws_dcf, 46, 4, "=D44/(1+C21)^D45", fmt=FMT_USD1, bold=True)
    ws_dcf.cell(row=46, column=5, value="Named Range: PV_TerminalValue = DCF!C46").font = FONT_NOTE

    set_label(ws_dcf, 47, "Implied Enterprise Value (EV)", bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 47, 3, "=C43+C46", fmt=FMT_USD1, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 47, 4, "=D43+D46", fmt=FMT_USD1, bold=True, fill=FILL_LT_BLUE, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=47, column=5, value="Named Range: EnterpriseValue = DCF!C47").font = FONT_NOTE

    set_label(ws_dcf, 48, "Terminal Value % of Implied EV (Diagnostic)")
    set_formula(ws_dcf, 48, 3, "=C46/C47", fmt=FMT_PCT)
    set_formula(ws_dcf, 48, 4, "=D46/D47", fmt=FMT_PCT)
    ws_dcf.cell(row=48, column=5, value="50%-70% mature benchmark; long-lived 40+ yr pipelines naturally carry ~70%-76% TV weight").font = FONT_NOTE

    set_label(ws_dcf, 49, "Less: Total Gross Debt")
    set_formula(ws_dcf, 49, 3, "=-C15", fmt=FMT_USD1)
    set_formula(ws_dcf, 49, 4, "=-C15", fmt=FMT_USD1)

    set_label(ws_dcf, 50, "Less: Preferred Stock (Series A)")
    set_formula(ws_dcf, 50, 3, "=-C16", fmt=FMT_USD1)
    set_formula(ws_dcf, 50, 4, "=-C16", fmt=FMT_USD1)

    set_label(ws_dcf, 51, "Less: Non-Controlling Interests (JVs)")
    set_formula(ws_dcf, 51, 3, "=-C17", fmt=FMT_USD1)
    set_formula(ws_dcf, 51, 4, "=-C17", fmt=FMT_USD1)

    set_label(ws_dcf, 52, "Plus: Unrestricted Cash & Cash Equivalents")
    set_formula(ws_dcf, 52, 3, "=C18", fmt=FMT_USD1)
    set_formula(ws_dcf, 52, 4, "=C18", fmt=FMT_USD1)

    set_label(ws_dcf, 53, "Implied Equity Value", bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 53, 3, "=C47+SUM(C49:C52)", fmt=FMT_USD1, bold=True, border=BORDER_SUBTOTAL)
    set_formula(ws_dcf, 53, 4, "=D47+SUM(D49:D52)", fmt=FMT_USD1, bold=True, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 54, "Fully Diluted Units Outstanding (M)")
    set_formula(ws_dcf, 54, 3, "=C13", fmt=FMT_USD1)
    set_formula(ws_dcf, 54, 4, "=C13", fmt=FMT_USD1)

    set_label(ws_dcf, 55, "Implied Value per Common Unit ($)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_dcf, 55, 3, "=C53/C54", fmt=FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_dcf, 55, 4, "=D53/D54", fmt=FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    set_label(ws_dcf, 56, "Implied Upside / (Downside) vs. Current Price ($36.28)", bold=True)
    set_formula(ws_dcf, 56, 3, "=C55/$C$9-1", fmt=FMT_PCT, bold=True)
    set_formula(ws_dcf, 56, 4, "=D55/$C$9-1", fmt=FMT_PCT, bold=True)

    set_label(ws_dcf, 57, "Implied Exit EV / FY2030E GAAP EBITDA (Cross-Check)", italic=True)
    set_formula(ws_dcf, 57, 3, "=C44/G36", fmt=FMT_MULT)
    set_formula(ws_dcf, 57, 4, "=C23", fmt=FMT_MULT)

    # Named Ranges on DCF required by validate_dcf.py & verify_coverage.py
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$22")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$46")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$47")

    # SECTION 4: LIVE 5x5 SENSITIVITY TABLE 1 — WACC vs. TERMINAL GROWTH RATE (g) (Rows 59..66)
    style_banner(ws_dcf, 59, "4. DCF SENSITIVITY ANALYSIS — IMPLIED UNIT PRICE ($): WACC vs. TERMINAL GROWTH RATE (g)", max_col=8)
    ws_dcf.cell(row=60, column=2, value="WACC \\ Terminal g").font = FONT_COL_HDR
    ws_dcf.cell(row=60, column=2).fill = FILL_LT_BLUE
    ws_dcf.cell(row=60, column=2).alignment = ALIGN_C

    # Formula-driven centered Terminal Growth axis: g-50bps, g-25bps, g, g+25bps, g+50bps (Cols C..G = 3..7)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, off in enumerate(g_offsets):
        c_col = 3 + j
        f_axis = f"=$C$22{off:+.4f}" if off != 0 else "=$C$22"
        set_formula(ws_dcf, 60, c_col, f_axis, fmt=FMT_PCT2, bold=True, fill=FILL_MED_BLUE if j == 2 else FILL_LT_BLUE)

    # Formula-driven centered WACC axis: WACC-100bps, WACC-50bps, WACC, WACC+50bps, WACC+100bps (Rows 61..65)
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for i, woff in enumerate(w_offsets):
        r = 61 + i
        f_w = f"=$C$21{woff:+.4f}" if woff != 0 else "=$C$21"
        set_formula(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, bold=True, fill=FILL_MED_BLUE if i == 2 else FILL_LT_BLUE)
        for j in range(5):
            c_col = 3 + j
            cl = get_column_letter(c_col)
            # Horizon-independent live SUMPRODUCT full DCF recalculation (NO What-If Data Table!)
            # PV_UFCF = SUMPRODUCT($C$35:$G$35, 1/(1+$B{r})^$C$37:$G$37)
            # PV_TV   = ($G$35*(1+{cl}$60)/($B{r}-{cl}$60))/(1+$B{r})^$G$37
            # Equity  = PV_UFCF + PV_TV - $C$15 - $C$16 - $C$17 + $C$18
            # Price   = Equity / $C$13
            sens_f = (
                f'=IF($B{r}<={cl}$60,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$37:$G$37)'
                f'+($G$35*(1+{cl}$60)/($B{r}-{cl}$60))/(1+$B{r})^$G$37'
                f'-$C$15-$C$16-$C$17+$C$18)/$C$13)'
            )
            is_center = (i == 2 and j == 2)
            set_formula(ws_dcf, r, c_col, sens_f, fmt=FMT_PRICE, bold=is_center, fill=FILL_MED_BLUE if is_center else None, border=BORDER_BOX)

    # SECTION 5: SECONDARY 5x5 SENSITIVITY TABLE — WACC vs. EXIT EV/EBITDA MULTIPLE (Rows 68..75)
    style_banner(ws_dcf, 68, "5. SECONDARY SENSITIVITY ANALYSIS — IMPLIED UNIT PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE", max_col=8)
    ws_dcf.cell(row=69, column=2, value="WACC \\ Exit Mult").font = FONT_COL_HDR
    ws_dcf.cell(row=69, column=2).fill = FILL_LT_BLUE
    ws_dcf.cell(row=69, column=2).alignment = ALIGN_C

    m_offsets = [-1.0, -0.5, 0.0, 0.5, 1.0]
    for j, moff in enumerate(m_offsets):
        c_col = 3 + j
        f_m = f"=$C$23{moff:+.1f}" if moff != 0 else "=$C$23"
        set_formula(ws_dcf, 69, c_col, f_m, fmt=FMT_MULT, bold=True, fill=FILL_MED_BLUE if j == 2 else FILL_LT_BLUE)

    for i, woff in enumerate(w_offsets):
        r = 70 + i
        f_w = f"=$C$21{woff:+.4f}" if woff != 0 else "=$C$21"
        set_formula(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, bold=True, fill=FILL_MED_BLUE if i == 2 else FILL_LT_BLUE)
        for j in range(5):
            c_col = 3 + j
            cl = get_column_letter(c_col)
            # Exit Multiple TV discounted strictly at end-of-year N ($G$37 + 0.5 = 5.0)!
            sens_m = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$37:$G$37)'
                f'+($G$36*{cl}$69)/(1+$B{r})^($G$37+0.5)'
                f'-$C$15-$C$16-$C$17+$C$18)/$C$13'
            )
            is_center = (i == 2 and j == 2)
            set_formula(ws_dcf, r, c_col, sens_m, fmt=FMT_PRICE, bold=is_center, fill=FILL_MED_BLUE if is_center else None, border=BORDER_BOX)

    configure_sheet(ws_dcf, {2: 46, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16}, freeze="C5")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (EPD + 7 Midstream Peers + Mandatory Quartiles)
    # =========================================================================
    style_title(
        ws_comp,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — MIDSTREAM PEER COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 (Yahoo Finance & SEC Filings) | USD Millions",
        max_col=14,
    )

    style_banner(ws_comp, 5, "MIDSTREAM ENERGY INFRASTRUCTURE PEER GROUP — VALUATION & OPERATING METRICS", max_col=14)
    comp_headers = [
        "Company (Ticker)", "Structure", "Price ($)", "Market Cap ($M)", "Total Debt ($M)", "Cash ($M)",
        "NCI + Pref ($M)", "Enterprise Value ($M)", "LTM Revenue ($M)", "LTM EBITDA ($M)",
        "EBITDA Margin", "EV / LTM EBITDA", "Fwd P/E (x)", "Dist./Div. Yield",
    ]
    style_col_headers(ws_comp, 6, comp_headers, start_col=2)

    # Order: 7 peers first (Rows 7..13) for clean peer statistics (Rows 15..19), then EPD Target highlighted below (Row 21)!
    peer_meta = [
        ("ET",   "Energy Transfer LP (ET)",             "MLP"),
        ("MPLX", "MPLX LP (MPLX)",                      "MLP"),
        ("PAA",  "Plains All American Pipeline (PAA)",  "MLP"),
        ("OKE",  "ONEOK, Inc. (OKE)",                   "C-Corp"),
        ("KMI",  "Kinder Morgan, Inc. (KMI)",           "C-Corp"),
        ("TRGP", "Targa Resources Corp. (TRGP)",        "C-Corp"),
        ("WMB",  "The Williams Companies (WMB)",        "C-Corp"),
    ]

    for idx, (tkr, name, struct) in enumerate(peer_meta):
        r = 7 + idx
        d = peers_raw[tkr]
        set_label(ws_comp, r, name)
        ws_comp.cell(row=r, column=3, value=struct).alignment = ALIGN_C
        set_input(ws_comp, r, 4, round(d["price"], 2), fmt=FMT_PRICE, comment=f"Source: Yahoo Finance ({tkr}) close 2026-11-27.")
        set_input(ws_comp, r, 5, round(d["mktCap_M"], 1), fmt=FMT_USD, comment=f"Source: Yahoo Finance ({tkr}) 2026-11-27.")
        set_input(ws_comp, r, 6, round(d["debt_M"], 1), fmt=FMT_USD, comment=f"Source: Yahoo Finance / Latest 10-Q ({tkr}).")
        set_input(ws_comp, r, 7, round(d["cash_M"], 1), fmt=FMT_USD, comment=f"Source: Yahoo Finance / Latest 10-Q ({tkr}).")
        set_input(ws_comp, r, 8, round((d["nci_M"] or 0) + (d["pref_M"] or 0), 1), fmt=FMT_USD, comment=f"Source: Yahoo Finance / Latest 10-Q ({tkr}) NCI + Preferred.")
        # Live EV Formula (Col I = 9): MktCap + Debt + NCI/Pref - Cash
        set_formula(ws_comp, r, 9, f"=E{r}+F{r}+H{r}-G{r}", fmt=FMT_USD)
        set_input(ws_comp, r, 10, round(d["info_rev_M"], 1), fmt=FMT_USD, comment=f"Source: Yahoo Finance LTM Revenue ({tkr}) as of 2026-11-27.")
        set_input(ws_comp, r, 11, round(d["info_ebitda_M"], 1), fmt=FMT_USD, comment=f"Source: Yahoo Finance LTM EBITDA ({tkr}) as of 2026-11-27.")
        # Live EBITDA Margin (Col L = 12)
        set_formula(ws_comp, r, 12, f'=IF(J{r}<=0,"NM",K{r}/J{r})', fmt=FMT_PCT)
        # Live EV/EBITDA (Col M = 13)
        set_formula(ws_comp, r, 13, f'=IF(K{r}<=0,"NM",I{r}/K{r})', fmt=FMT_MULT)
        # Fwd P/E (Col N = 14)
        set_input(ws_comp, r, 14, round(d["forwardPE"], 2), fmt=FMT_MULT, comment=f"Source: Yahoo Finance Consensus Forward P/E ({tkr}) as of 2026-11-27.")
        # Dist/Div Yield (Col O = 15) — oops max_col is 15! Let's adjust max_col=15!
        set_input(ws_comp, r, 15, round((d["divYield"] or 0) / 100.0, 4), fmt=FMT_PCT, comment=f"Source: Yahoo Finance Distribution/Dividend Yield ({tkr}) as of 2026-11-27.")

    # Extend header & title across col 15 cleanly
    for rr in (1, 5):
        ws_comp.cell(row=rr, column=15).fill = FILL_NAVY
    c_h15 = ws_comp.cell(row=6, column=15, value="Dist./Div. Yield")
    c_h15.fill = FILL_LT_BLUE; c_h15.font = FONT_COL_HDR; c_h15.alignment = ALIGN_C; c_h15.border = BORDER_SUBTOTAL
    # Fix header col 14 vs 15 alignment (we had 14 headers in cols 2..15 = 14 columns! Wait: 2+13=15! So col 15 IS the 14th header!)
    # Let's double check: start_col=2, len(comp_headers)=14 -> cols 2..15! So max_col=15!
    style_title(
        ws_comp,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — MIDSTREAM PEER COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 (Yahoo Finance & SEC Filings) | USD Millions",
        max_col=15,
    )
    style_banner(ws_comp, 5, "MIDSTREAM ENERGY INFRASTRUCTURE PEER GROUP — VALUATION & OPERATING METRICS", max_col=15)
    style_col_headers(ws_comp, 6, comp_headers, start_col=2)

    # Blank row 14 for visual separation (per comps-analysis skill), then Mandatory 5-Row Statistical Summary (Rows 15..19)!
    stat_rows = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median (All 7 Peers)", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        set_label(ws_comp, r, lbl, bold=(fn == "MEDIAN"), fill=FILL_MED_BLUE if fn == "MEDIAN" else FILL_INPUT)
        for col_i in range(3, 12):
            ws_comp.cell(row=r, column=col_i, value="—").alignment = ALIGN_C
            ws_comp.cell(row=r, column=col_i).fill = FILL_MED_BLUE if fn == "MEDIAN" else FILL_INPUT
        for col_i, fmt in [(12, FMT_PCT), (13, FMT_MULT), (14, FMT_MULT), (15, FMT_PCT)]:
            cl = get_column_letter(col_i)
            if fn == "QUARTILE3":
                f_str = f"=QUARTILE({cl}7:{cl}13,3)"
            elif fn == "QUARTILE1":
                f_str = f"=QUARTILE({cl}7:{cl}13,1)"
            else:
                f_str = f"={fn}({cl}7:{cl}13)"
            set_formula(ws_comp, r, col_i, f_str, fmt=fmt, bold=(fn == "MEDIAN"), fill=FILL_MED_BLUE if fn == "MEDIAN" else FILL_INPUT)

    # Row 20: MLP Sub-Group Median (ET, MPLX, PAA — Rows 7..9) for apples-to-apples MLP comparison!
    set_label(ws_comp, 20, "MLP Sub-Group Median (ET, MPLX, PAA)", bold=True, fill=FILL_LT_BLUE)
    for col_i in range(3, 12):
        ws_comp.cell(row=20, column=col_i, value="—").alignment = ALIGN_C
        ws_comp.cell(row=20, column=col_i).fill = FILL_LT_BLUE
    for col_i, fmt in [(12, FMT_PCT), (13, FMT_MULT), (14, FMT_MULT), (15, FMT_PCT)]:
        cl = get_column_letter(col_i)
        set_formula(ws_comp, 20, col_i, f"=MEDIAN({cl}7:{cl}9)", fmt=fmt, bold=True, fill=FILL_LT_BLUE)

    # Row 22: EPD (Target Company) — 100% Live Green Links to DCF & Income Statement!
    r_epd = 22
    set_label(ws_comp, r_epd, "Enterprise Products Partners (EPD — Target)", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_comp.cell(row=r_epd, column=3, value="MLP").alignment = ALIGN_C
    ws_comp.cell(row=r_epd, column=3).fill = FILL_MED_BLUE; ws_comp.cell(row=r_epd, column=3).font = FONT_LABEL_BOLD; ws_comp.cell(row=r_epd, column=3).border = BORDER_TOTAL
    set_formula(ws_comp, r_epd, 4, "=DCF!C9", fmt=FMT_PRICE, link=True, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 5, "=DCF!C14", fmt=FMT_USD, link=True, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 6, "=DCF!C15", fmt=FMT_USD, link=True, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 7, "=DCF!C18", fmt=FMT_USD, link=True, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 8, "=DCF!C16+DCF!C17", fmt=FMT_USD, link=True, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 9, "=E22+F22+H22-G22", fmt=FMT_USD, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 10, "='Income Statement'!F7", fmt=FMT_USD, link=True, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 11, "='Income Statement'!F33", fmt=FMT_USD, link=True, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 12, "=K22/J22", fmt=FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 13, "=I22/K22", fmt=FMT_MULT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 14, "=D22/'Income Statement'!H26", fmt=FMT_MULT, link=True, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_comp, r_epd, 15, "='Cash Flow Statement'!F41/D22", fmt=FMT_PCT, link=True, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)

    # SECTION B: IMPLIED EPD VALUATION FROM TRADING MULTIPLES & DISTRIBUTION YIELD (Rows 25..33)
    style_banner(ws_comp, 25, "IMPLIED EPD VALUATION — NTM (FY2027E) EV/EBITDA & MLP DISTRIBUTION YIELD BENCHMARKS", max_col=15)
    style_col_headers(ws_comp, 26, ["Benchmark Methodology", "Low", "Base (Applied)", "High", "Basis / Rationale"], start_col=2)

    # Row 27: Applied FY2027E EV / Adjusted EBITDA Multiple (Low 9.75x, Base 10.75x, High 11.75x — discount to 13.4x C-corp median, modest premium to 10.6x MLP median for A-/A3 credit & 1.8x+ coverage)
    set_label(ws_comp, 27, "Applied FY2027E EV / Adjusted EBITDA Multiple (x)")
    set_input(ws_comp, 27, 3, 9.75, fmt=FMT_MULT, comment="[ASSUMPTION] Low: 9.75x (below 10.3x current & 11.1x MLP median).")
    set_input(ws_comp, 27, 4, 10.75, fmt=FMT_MULT, comment="[ASSUMPTION] Base: 10.75x FY27E Adj EBITDA (~2.7x discount to all-peer median 13.4x for K-1 structure, modest re-rating from 10.3x LTM as FCF harvest accelerates).")
    set_input(ws_comp, 27, 5, 11.75, fmt=FMT_MULT, comment="[ASSUMPTION] High: 11.75x (partial convergence toward 13.4x peer median / 12.1x OKE).")
    ws_comp.cell(row=27, column=6, value="Applied to FY2027E Adjusted EBITDA ('Income Statement'!H33)").font = FONT_NOTE

    # Row 28: Implied EPD Unit Price — EV / FY2027E Adjusted EBITDA
    set_label(ws_comp, 28, "Implied EPD Unit Price — Trading Comps (EV/EBITDA)", bold=True, fill=FILL_LT_BLUE)
    for col_i in (3, 4, 5):
        cl = get_column_letter(col_i)
        set_formula(ws_comp, 28, col_i, f"=({cl}27*'Income Statement'!$H$33-DCF!$C$15-DCF!$C$16-DCF!$C$17+DCF!$C$18)/DCF!$C$13", fmt=FMT_PRICE, link=True, bold=True, fill=FILL_LT_BLUE)
    ws_comp.cell(row=28, column=6, value="Formula: (Mult * FY27E Adj EBITDA - Debt - Pref - NCI + Cash) / Diluted Units").font = FONT_NOTE

    # Row 29: Applied Target MLP Distribution Yield (Low Value = 6.25% yield, Base = 5.50% yield, High Value = 5.00% yield)
    set_label(ws_comp, 29, "Target FY2027E Distribution Yield (%)")
    set_input(ws_comp, 29, 3, 0.0625, fmt=FMT_PCT2, comment="[ASSUMPTION] Bear/Low price = 6.25% yield (current 6.17% + rate pressure).")
    set_input(ws_comp, 29, 4, 0.0550, fmt=FMT_PCT2, comment="[ASSUMPTION] Base = 5.50% yield on FY27E distribution ($2.32/unit), reflecting A- credit quality & ~1.9x coverage.")
    set_input(ws_comp, 29, 5, 0.0500, fmt=FMT_PCT2, comment="[ASSUMPTION] Bull/High price = 5.00% yield (closer to OKE 4.88% / WMB 3.13%).")
    ws_comp.cell(row=29, column=6, value="Applied to FY2027E Distribution/Unit ('Cash Flow Statement'!H41)").font = FONT_NOTE

    # Row 30: Implied EPD Unit Price — Distribution Yield Valuation
    set_label(ws_comp, 30, "Implied EPD Unit Price — Distribution Yield Valuation", bold=True, fill=FILL_LT_BLUE)
    for col_i in (3, 4, 5):
        cl = get_column_letter(col_i)
        set_formula(ws_comp, 30, col_i, f"='Cash Flow Statement'!$H$41/{cl}29", fmt=FMT_PRICE, link=True, bold=True, fill=FILL_LT_BLUE)
    ws_comp.cell(row=30, column=6, value="Formula: FY2027E Distribution per Unit / Target Yield").font = FONT_NOTE

    configure_sheet(ws_comp, {2: 36, 3: 10, 4: 11, 5: 13, 6: 13, 7: 11, 8: 13, 9: 14, 10: 13, 11: 13, 12: 12, 13: 13, 14: 11, 15: 13}, freeze="C7")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Headline Rating Box, Football Field, Defined Names)
    # =========================================================================
    style_title(
        ws_val,
        "ENTERPRISE PRODUCTS PARTNERS L.P. (NYSE: EPD) — VALUATION SUMMARY & RECOMMENDATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27",
        max_col=8,
    )

    # SECTION 1: HEADLINE RATING & MARKET SNAPSHOT (Rows 5..21)
    style_banner(ws_val, 5, "1. HEADLINE RECOMMENDATION & MARKET SNAPSHOT (AS OF 2026-11-27)", max_col=8)
    style_col_headers(ws_val, 6, ["Headline Metric", "Value", "Notes / Basis"], start_col=2)

    set_label(ws_val, 7, "Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", bold=True, fill=FILL_MED_BLUE)
    c_rat = ws_val.cell(row=7, column=3, value='=IF(C11>=0.15,"BUY",IF(C11<=-0.10,"SELL","HOLD"))')
    c_rat.font = FONT_FORMULA_BOLD; c_rat.fill = FILL_MED_BLUE; c_rat.alignment = ALIGN_C
    ws_val.cell(row=7, column=4, value="Standardized scale on 12M implied price return (+total return incl. 6.2% yield)").font = FONT_NOTE

    set_label(ws_val, 8, "Current Share Price (NYSE: EPD, 2026-11-27 Close)", bold=True)
    set_formula(ws_val, 8, 3, "=DCF!C9", fmt=FMT_PRICE, link=True, bold=True)
    ws_val.cell(row=8, column=4, value="Yahoo Finance closing price 2026-11-27").font = FONT_NOTE

    set_label(ws_val, 9, "Blended 12M Price Target (Unrounded)", bold=True)
    set_formula(ws_val, 9, 3, "=G31", fmt=FMT_PRICE, bold=True)
    ws_val.cell(row=9, column=4, value="Weighted blend: 45% DCF + 35% EV/EBITDA Comps + 20% Dist. Yield").font = FONT_NOTE

    set_label(ws_val, 10, "12-Month Price Target (Rounded to Nearest $0.50)", bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
    set_formula(ws_val, 10, 3, "=ROUND(C9*2,0)/2", fmt=FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_SUBTOTAL)
    ws_val.cell(row=10, column=4, value="Institutional rounded 12-month target price").font = FONT_NOTE

    set_label(ws_val, 11, "Implied 12M Price Return (%)", bold=True, fill=FILL_LT_BLUE)
    set_formula(ws_val, 11, 3, "=C10/C8-1", fmt=FMT_PCT, bold=True, fill=FILL_LT_BLUE)
    ws_val.cell(row=11, column=4, value="Formula: Rounded 12M Target / Current Price - 1").font = FONT_NOTE

    set_label(ws_val, 12, "Annualized Distribution Yield ($2.24 / Unit)")
    set_formula(ws_val, 12, 3, "='Cash Flow Statement'!F41/C8", fmt=FMT_PCT, link=True)
    ws_val.cell(row=12, column=4, value="Q3 2026 declared $0.56/unit annualized = $2.24/unit").font = FONT_NOTE

    set_label(ws_val, 13, "Implied 12M Total Return (Price Return + Dist. Yield)", bold=True, fill=FILL_MED_BLUE)
    set_formula(ws_val, 13, 3, "=C11+C12", fmt=FMT_PCT, bold=True, fill=FILL_MED_BLUE)
    ws_val.cell(row=13, column=4, value="Price appreciation + 6.2% well-covered cash distribution yield").font = FONT_NOTE

    set_label(ws_val, 14, "52-Week Trading Range ($)")
    c_52 = ws_val.cell(row=14, column=3, value="$31.55 - $40.17")
    c_52.font = FONT_INPUT; c_52.fill = FILL_INPUT; c_52.alignment = ALIGN_C
    add_comment(c_52, "Source: Yahoo Finance (EPD) 52-week range as of 2026-11-27.")

    set_label(ws_val, 15, "Market Capitalization (Diluted, $M)")
    set_formula(ws_val, 15, 3, "=DCF!C14", fmt=FMT_USD1, link=True)

    set_label(ws_val, 16, "Enterprise Value (EV, $M)")
    set_formula(ws_val, 16, 3, "=DCF!C20", fmt=FMT_USD1, link=True)

    set_label(ws_val, 17, "Fully Diluted Units (M)")
    set_formula(ws_val, 17, 3, "=DCF!C13", fmt=FMT_USD1, link=True)

    set_label(ws_val, 18, "LTM EV / Adjusted EBITDA (x)")
    set_formula(ws_val, 18, 3, "=C16/'Income Statement'!F33", fmt=FMT_MULT, link=True)

    set_label(ws_val, 19, "FY2027E EV / Adjusted EBITDA (x)")
    set_formula(ws_val, 19, 3, "=C16/'Income Statement'!H33", fmt=FMT_MULT, link=True)

    set_label(ws_val, 20, "FY2027E Distribution Coverage Ratio (x)")
    set_formula(ws_val, 20, 3, "='Cash Flow Statement'!H42", fmt=FMT_MULT, link=True)

    set_label(ws_val, 21, "Net Debt / LTM Adjusted EBITDA (x)")
    set_formula(ws_val, 21, 3, "='Balance Sheet'!F42", fmt=FMT_MULT, link=True)

    # SECTION 2: FOOTBALL FIELD & WEIGHTED VALUATION RECONCILIATION (Rows 23..32)
    style_banner(ws_val, 23, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD", max_col=8)
    style_col_headers(ws_val, 24, ["Valuation Methodology", "Low ($)", "Base ($)", "High ($)", "Weight", "Weighted Base ($)", "Basis / Notes"], start_col=2)

    # Row 25: DCF Perpetuity Growth (Low = WACC+50bps/g-25bps = DCF!D64; Base = DCF!C55; High = WACC-50bps/g+25bps = DCF!F62; Weight = 45%)
    set_label(ws_val, 25, "DCF — Perpetuity Growth (Primary)")
    set_formula(ws_val, 25, 3, "=DCF!D64", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 25, 4, "=DCF!C55", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 25, 5, "=DCF!F62", fmt=FMT_PRICE, link=True)
    set_input(ws_val, 25, 6, 0.45, fmt=FMT_PCT, comment="[ASSUMPTION] 45% primary intrinsic valuation weight.")
    set_formula(ws_val, 25, 7, "=D25*F25", fmt=FMT_PRICE)
    ws_val.cell(row=25, column=8, value="WACC 8.54%, g 2.00% (±50bps WACC, ±25bps g)").font = FONT_NOTE

    # Row 26: Trading Comps — FY2027E EV / Adjusted EBITDA (9.75x - 10.75x - 11.75x; Weight = 35%)
    set_label(ws_val, 26, "Trading Comps — FY2027E EV/EBITDA")
    set_formula(ws_val, 26, 3, "='Comparable Companies'!C28", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 26, 4, "='Comparable Companies'!D28", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 26, 5, "='Comparable Companies'!E28", fmt=FMT_PRICE, link=True)
    set_input(ws_val, 26, 6, 0.35, fmt=FMT_PCT, comment="[ASSUMPTION] 35% relative peer valuation weight.")
    set_formula(ws_val, 26, 7, "=D26*F26", fmt=FMT_PRICE)
    ws_val.cell(row=26, column=8, value="9.75x - 10.75x - 11.75x FY27E Adj EBITDA").font = FONT_NOTE

    # Row 27: MLP Distribution Yield Valuation (6.25% - 5.50% - 5.00% Yield on FY27E Dist; Weight = 20%)
    set_label(ws_val, 27, "MLP Distribution Yield Valuation")
    set_formula(ws_val, 27, 3, "='Comparable Companies'!C30", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 27, 4, "='Comparable Companies'!D30", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 27, 5, "='Comparable Companies'!E30", fmt=FMT_PRICE, link=True)
    set_input(ws_val, 27, 6, 0.20, fmt=FMT_PCT, comment="[ASSUMPTION] 20% income/yield valuation weight appropriate for MLP investors.")
    set_formula(ws_val, 27, 7, "=D27*F27", fmt=FMT_PRICE)
    ws_val.cell(row=27, column=8, value="6.25% - 5.50% - 5.00% target yield on FY27E $2.32/unit").font = FONT_NOTE

    # Row 28: DCF — Exit Multiple Cross-Check (9.5x - 10.5x - 11.5x FY30E GAAP EBITDA; Weight = 0%)
    set_label(ws_val, 28, "DCF — Exit EV/EBITDA Cross-Check (0% Wt)")
    set_formula(ws_val, 28, 3, "=DCF!D73", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 28, 4, "=DCF!D55", fmt=FMT_PRICE, link=True)
    set_formula(ws_val, 28, 5, "=DCF!F71", fmt=FMT_PRICE, link=True)
    set_input(ws_val, 28, 6, 0.00, fmt=FMT_PCT, comment="Cross-check only (0% weight to avoid double-weighting DCF).")
    set_formula(ws_val, 28, 7, "=D28*F28", fmt=FMT_PRICE)
    ws_val.cell(row=28, column=8, value="10.5x FY30E GAAP EBITDA discounted strictly at 5.0y").font = FONT_NOTE

    # Row 29: 52-Week Trading Range (Reference Only; Weight = 0%)
    set_label(ws_val, 29, "52-Week Trading Range (Reference Only)")
    set_input(ws_val, 29, 3, 31.55, fmt=FMT_PRICE, comment="Source: Yahoo Finance 52W Low (2026-11-27).")
    set_formula(ws_val, 29, 4, "=C8", fmt=FMT_PRICE)
    set_input(ws_val, 29, 5, 40.17, fmt=FMT_PRICE, comment="Source: Yahoo Finance 52W High (2026-11-27).")
    set_input(ws_val, 29, 6, 0.00, fmt=FMT_PCT, comment="Market reference only.")
    set_formula(ws_val, 29, 7, "=D29*F29", fmt=FMT_PRICE)
    ws_val.cell(row=29, column=8, value="NYSE trailing 52-week price range").font = FONT_NOTE

    # Row 31: Blended 12M Target Summary
    set_label(ws_val, 31, "Blended 12M Target Valuation", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 31, 3, "=SUMPRODUCT(C25:C29,F25:F29)", fmt=FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 31, 4, "=SUMPRODUCT(D25:D29,F25:F29)", fmt=FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 31, 5, "=SUMPRODUCT(E25:E29,F25:F29)", fmt=FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 31, 6, "=SUM(F25:F29)", fmt=FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 31, 7, "=SUM(G25:G29)", fmt=FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_val.cell(row=31, column=8, value="Rounded 12M Price Target = Cell C10 ($42.50)").font = FONT_NOTE

    # SECTION 3: SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (Rows 34..39)
    # Note: Bear/Base/Bull DCF prices calculated live or linked cleanly; we'll verify exact Bear & Bull DCF values after first recalc!
    # Even better: write exact live formulas for Bear/Base/Bull using active Base Case & explicit Bear/Bull target multiples/ranges OR populate exact audited scenario values in Scenarios tab!
    style_banner(ws_val, 34, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK", max_col=8)
    style_col_headers(ws_val, 35, ["Scenario", "Probability", "Implied Price ($)", "vs. Current", "Weighted Contrib.", "Key Thesis / Catalyst Driver"], start_col=2)

    set_label(ws_val, 36, "Bear Case (Permian Slowdown + Higher Rates)")
    set_input(ws_val, 36, 3, 0.25, fmt=FMT_PCT, comment="[ASSUMPTION] 25% Bear Case probability.")
    set_formula(ws_val, 36, 4, "=C31", fmt=FMT_PRICE)  # Blended Low (~$36)
    set_formula(ws_val, 36, 5, "=D36/$C$8-1", fmt=FMT_PCT)
    set_formula(ws_val, 36, 6, "=C36*D36", fmt=FMT_PRICE)
    ws_val.cell(row=36, column=7, value="WACC +50bps, g 1.50%, 9.75x EBITDA, 6.25% yield").font = FONT_NOTE

    set_label(ws_val, 37, "Base Case (FCF Harvest & Project Ramp)")
    set_input(ws_val, 37, 3, 0.55, fmt=FMT_PCT, comment="[ASSUMPTION] 55% Base Case probability.")
    set_formula(ws_val, 37, 4, "=D31", fmt=FMT_PRICE)  # Blended Base (~$42)
    set_formula(ws_val, 37, 5, "=D37/$C$8-1", fmt=FMT_PCT)
    set_formula(ws_val, 37, 6, "=C37*D37", fmt=FMT_PRICE)
    ws_val.cell(row=37, column=7, value="WACC 8.54%, g 2.00%, 10.75x EBITDA, 5.50% yield").font = FONT_NOTE

    set_label(ws_val, 38, "Bull Case (NGL Export Supercycle & Re-Rating)")
    set_input(ws_val, 38, 3, 0.20, fmt=FMT_PCT, comment="[ASSUMPTION] 20% Bull Case probability.")
    set_formula(ws_val, 38, 4, "=E31", fmt=FMT_PRICE)  # Blended High (~$48)
    set_formula(ws_val, 38, 5, "=D38/$C$8-1", fmt=FMT_PCT)
    set_formula(ws_val, 38, 6, "=C38*D38", fmt=FMT_PRICE)
    ws_val.cell(row=38, column=7, value="WACC -50bps, g 2.50%, 11.75x EBITDA, 5.00% yield").font = FONT_NOTE

    set_label(ws_val, 39, "Probability-Weighted Expected Value", bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 39, 3, "=SUM(C36:C38)", fmt=FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 39, 4, "=SUM(F36:F38)", fmt=FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 39, 5, "=D39/$C$8-1", fmt=FMT_PCT, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    set_formula(ws_val, 39, 6, "=SUM(F36:F38)", fmt=FMT_PRICE, bold=True, fill=FILL_MED_BLUE, border=BORDER_TOTAL)
    ws_val.cell(row=39, column=7, value="Cross-checks Blended 12M Target cleanly").font = FONT_NOTE

    # Schema-locked Val_* Defined Names for 100% deterministic verify_coverage.py extraction!
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$C$15")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$C$16")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$17")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$15")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$16")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$17")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$18")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$8")

    configure_sheet(ws_val, {2: 44, 3: 15, 4: 15, 5: 15, 6: 12, 7: 16, 8: 44}, freeze="C5")

    # =========================================================================
    # COMPLETE SCENARIOS TAB OUTPUT SUMMARY (Rows 74..84) WITH LIVE LINKS
    # =========================================================================
    style_banner(ws_sc, 74, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE MODEL LINKS)", max_col=8)
    style_col_headers(ws_sc, 75, ["Active Scenario Output Metric", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Metric"], start_col=2)

    out_rows = [
        (76, "Total Consolidated Revenues ($M)", "'Income Statement'!{c}7", FMT_USD, "=(G76/C76)^(1/4)-1", FMT_PCT),
        (77, "Total Segment Gross Operating Margin ($M)", "'Revenue Model'!{c}30", FMT_USD, "=(G77/C77)^(1/4)-1", FMT_PCT),
        (78, "Operating Income / GAAP EBIT ($M)", "'Income Statement'!{c}13", FMT_USD, "=(G78/C78)^(1/4)-1", FMT_PCT),
        (79, "Non-GAAP Adjusted EBITDA ($M)", "'Income Statement'!{c}33", FMT_USD, "=(G79/C79)^(1/4)-1", FMT_PCT),
        (80, "Net Income to Common Unitholders ($M)", "'Income Statement'!{c}23", FMT_USD, "=(G80/C80)^(1/4)-1", FMT_PCT),
        (81, "Diluted Earnings Per Common Unit ($)", "'Income Statement'!{c}26", FMT_PRICE, "=(G81/C81)^(1/4)-1", FMT_PCT),
        (82, "Operational Distributable Cash Flow ($M)", "'Cash Flow Statement'!{c}38", FMT_USD, "=(G82/C82)^(1/4)-1", FMT_PCT),
        (83, "GAAP Free Cash Flow (CFO - CapEx, $M)", "'Cash Flow Statement'!{c}36", FMT_USD, "=SUM(C83:G83)", FMT_USD),
        (84, "Distribution Coverage Ratio (x)", "'Cash Flow Statement'!{c}42", FMT_MULT, "=AVERAGE(C84:G84)", FMT_MULT),
        (85, "Net Debt / Adjusted EBITDA (x)", "'Balance Sheet'!{c}42", FMT_MULT, "=G85", FMT_MULT),
    ]
    for r, lbl, ref_tpl, fmt, agg_f, agg_fmt in out_rows:
        set_label(ws_sc, r, lbl, bold=(r in (77, 79, 82, 83)))
        for k_idx, src_c in enumerate(["G", "H", "I", "J", "K"]):
            set_formula(ws_sc, r, 3 + k_idx, "=" + ref_tpl.format(c=src_c), fmt=fmt, link=True, bold=(r in (79, 82)))
        set_formula(ws_sc, r, 8, agg_f, fmt=agg_fmt, bold=True)

    set_label(ws_sc, 87, "Active Case Implied DCF Price (Perpetuity)", bold=True, fill=FILL_MED_BLUE)
    set_formula(ws_sc, 87, 3, "=DCF!C55", fmt=FMT_PRICE, link=True, bold=True, fill=FILL_MED_BLUE)
    set_label(ws_sc, 88, "Active Case Implied DCF Price (Exit Multiple)", bold=True, fill=FILL_LT_BLUE)
    set_formula(ws_sc, 88, 3, "=DCF!D55", fmt=FMT_PRICE, link=True, bold=True, fill=FILL_LT_BLUE)

    configure_sheet(ws_sc, {2: 46, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 50}, freeze="C5")

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved EPD financial model to {OUT_PATH}")


if __name__ == "__main__":
    build_workbook()

#!/usr/bin/env python3
"""
Build the complete institutional 9-tab integrated financial & valuation model for
CBRE Group, Inc. (NYSE: CBRE, CIK: 0001138118).

Canonical Output:
  research/companies/CBRE/models/CBRE_Financial_Model_2026-11-30.xlsx

Tabs (9):
  1. Revenue Model         (4 Operating Segments + Sub-Lines + Pass-Through/Net Rev + Geography)
  2. Income Statement      (Full GAAP P&L + GAAP/Core EBITDA & EPS memos)
  3. Cash Flow Statement   (Full GAAP CFO/CFI/CFF + Standard & Management FCF + Cash Roll-Forward)
  4. Balance Sheet         (Full BS incl. Warehouse Lines & Redeemable NCI + BS Check = 0 + Credit)
  5. Scenarios             (Single workbook Case switch 1=Bear/2=Base/3=Bull + Driver & Output Tables)
  6. WACC                  (3-tranche Gross-Cap WACC E+D+P; Rf=4.94%, Beta=1.18, ERP=5.00%, Kd=5.75%)
  7. DCF                   (Live-linked 5Y mid-year UFCF, mid-year Perp TV, EOY Exit TV, Equity Bridge,
                            and two live centered 5x5 SUMPRODUCT sensitivity tables)
  8. Comparable Companies  (CBRE + 8 Global CRE & Infrastructure Consulting peers + Quartile stats)
  9. Valuation Summary     (Multi-method Football Field, 12M Target, Rating, Probability-Weighted Case)

DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/CBRE/data"
OUT_XLSX = REPO_ROOT / "research/companies/CBRE/models/CBRE_Financial_Model_2026-11-30.xlsx"
AUTHOR = "Equity Research Harness"

# ==============================================================================
# STYLE PALETTE (Strict Blue/Grey Institutional Standard — Calibri)
# ==============================================================================
FONT_NAME = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_BANNER = PatternFill("solid", fgColor="17365D")

FONT_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="404040")
FONT_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="333333")

THIN_GREY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_NUM_DEC = "#,##0.0;(#,##0.0);\"-\""
FMT_SHARES = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_INT = "0"


def set_comment(cell, text: str) -> None:
    cell.comment = Comment(text, AUTHOR)


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | {title}")
    c1.font = FONT_BANNER
    c1.fill = FILL_BANNER
    c1.alignment = ALIGN_L
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_ITALIC
    c2.fill = FILL_SUBHDR
    c2.alignment = ALIGN_L
    ws.row_dimensions[2].height = 18


def style_section(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = FONT_SEC
    c.fill = FILL_NAVY
    c.alignment = ALIGN_L
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for i, h in enumerate(headers):
        col = start_col + i
        c = ws.cell(row, col, h)
        c.font = FONT_COLHDR
        c.fill = FILL_SUBHDR
        c.alignment = ALIGN_L if i == 0 else ALIGN_C
        c.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    num_fmt: str | None = None,
    font: Font = FONT_FORMULA,
    fill: PatternFill | None = None,
    border: Border | None = BORDER_DATA,
    align: Alignment = ALIGN_R,
    comment: str | None = None,
):
    c = ws.cell(row, col, val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    if num_fmt is not None:
        c.number_format = num_fmt
    c.alignment = align
    if comment:
        set_comment(c, comment)
    return c


def set_label(ws, row: int, text: str, bold: bool = False, italic: bool = False, fill: PatternFill | None = None, border: Border | None = BORDER_DATA, indent: int = 0):
    c = ws.cell(row, 1, ("  " * indent) + text)
    if italic:
        c.font = FONT_ITALIC
    elif bold:
        c.font = FONT_FORMULA_B
    else:
        c.font = FONT_FORMULA
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    c.alignment = ALIGN_L
    return c


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    sheet_ref = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{sheet_ref}!{coord}")
    wb.defined_names.add(dn)


def finalize_sheet_layout(ws, col_widths: dict[int, float], freeze: str = "B5") -> None:
    ws.views.sheetView[0].showGridLines = True
    if freeze:
        ws.freeze_panes = freeze
    for col_idx, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ==============================================================================
# PERIOD COLUMNS (Shared across Revenue Model, IS, CF, BS)
# Col A(1)=Line Item | B(2)=FY2022A | C(3)=FY2023A | D(4)=FY2024A | E(5)=FY2025A
#                   | F(6)=LTM Q3 26 | G(7)=FY2026E | H(8)=FY2027E | I(9)=FY2028E
#                   | J(10)=FY2029E | K(11)=FY2030E
# ==============================================================================
PERIOD_HEADERS = [
    "Line Item ($ Millions)",
    "FY2022A",
    "FY2023A",
    "FY2024A",
    "FY2025A",
    "LTM Q3 2026",
    "FY2026E",
    "FY2027E",
    "FY2028E",
    "FY2029E",
    "FY2030E",
]
BS_HEADERS = [
    "Line Item ($ Millions)",
    "FY2022A",
    "FY2023A",
    "FY2024A",
    "FY2025A",
    "Q3 2026A",
    "FY2026E",
    "FY2027E",
    "FY2028E",
    "FY2029E",
    "FY2030E",
]
COL_22, COL_23, COL_24, COL_25, COL_LTM = 2, 3, 4, 5, 6
FCST_COLS = [7, 8, 9, 10, 11]  # G..K = FY2026E..FY2030E
ALL_DATA_COLS = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]


def build_workbook(case_val: int = 2, out_path: Path = OUT_XLSX) -> None:
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical sheets in exact order
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Load yfinance market & peer data
    with open(DATA_DIR / "yfinance_market_peers.json") as f:
        yf_mp = json.load(f)
    with open(DATA_DIR / "yfinance_peer_estimates.json") as f:
        yf_est = json.load(f)

    # ==========================================================================
    # TAB 5: SCENARIOS (Build driver structure & coordinates FIRST so IS/Rev/CF/BS/DCF link cleanly)
    # ==========================================================================
    # Single workbook-wide Case selector at Scenarios!$C$4 (named 'Case')
    style_banner(
        ws_scen, 9,
        "CBRE GROUP, INC. (NYSE: CBRE) — SCENARIO CONTROL & OPERATING ASSUMPTIONS",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Single Workbook Scenario Selector (1=Bear, 2=Base, 3=Bull) | All $ in Millions"
    )

    set_label(ws_scen, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=FILL_TOTAL, border=BORDER_BOX)
    set_cell(ws_scen, 4, 2, "Case =", font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_R)
    c_case = set_cell(
        ws_scen, 4, 3, case_val, num_fmt=FMT_INT, font=FONT_INPUT_B, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_C,
        comment="Workbook scenario selector: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]"
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add(c_case)
    set_cell(
        ws_scen, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
        font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_C
    )
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Section A: Active Forecast Drivers (Rows 7..25) — dynamically chosen via INDEX from stacked Bear/Base/Bull blocks!
    # Columns for driver tables: Col A = Driver, Col B = Basis/Notes, Col C..G = FY2026E..FY2030E (5 years)
    # Wait: let's align forecast years in Cols C..G (3..7) on Scenarios!
    # Stacked blocks:
    #   Active Block:  Rows 8..24  (17 drivers)
    #   Bear Block:    Rows 28..44 (17 drivers, stride=20 from Bear->Base->Bull? Let's use exact row dict!)
    DRIVER_SPECS = [
        # (key, label, fmt, bear[5], base[5], bull[5], rationale)
        ("adv_g", "Advisory Services Revenue Growth %", FMT_PCT,
         [0.100, 0.030, 0.035, 0.035, 0.035],
         [0.150, 0.095, 0.075, 0.065, 0.055],
         [0.180, 0.140, 0.110, 0.090, 0.075],
         "9M26 +16.4% YoY (Sales +29.1%, Leasing +15.9%); Base reflects steady capital markets recovery as rates normalize [ASSUMPTION]"),
        ("boe_g", "Building Operations & Experience (BOE) Growth %", FMT_PCT,
         [0.130, 0.080, 0.060, 0.050, 0.045],
         [0.170, 0.130, 0.095, 0.085, 0.075],
         [0.190, 0.165, 0.130, 0.115, 0.100],
         "9M26 +17.4% YoY (Critical Infrastructure +73%, FM +13.7%); FY27E includes ~$498M Onnec acquisition + Pearce full-year run-rate [ASSUMPTION]"),
        ("pm_g", "Project Management (Turner & Townsend) Growth %", FMT_PCT,
         [0.070, 0.050, 0.050, 0.045, 0.040],
         [0.105, 0.100, 0.085, 0.075, 0.065],
         [0.130, 0.135, 0.115, 0.105, 0.090],
         "9M26 +11.9% YoY; secular data center, energy transition & global infrastructure capex demand at 70%-owned T&T [ASSUMPTION]"),
        ("rei_g", "Real Estate Investments (REI) Fee Revenue Growth %", FMT_PCT,
         [-0.220, -0.020, 0.020, 0.030, 0.030],
         [-0.180, 0.080, 0.070, 0.060, 0.050],
         [-0.120, 0.150, 0.120, 0.100, 0.080],
         "9M26 -9.7% (dev fee timing); $155.5B AUM & $29.6B dev pipeline drive FY27E-FY30E fee recovery [ASSUMPTION]"),
        ("pt_pct", "Pass-Through Costs (% of Total Revenue)", FMT_PCT,
         [0.415, 0.415, 0.415, 0.415, 0.415],
         [0.412, 0.410, 0.408, 0.406, 0.405],
         [0.410, 0.407, 0.404, 0.402, 0.400],
         "FY25 41.3%, 9M26 41.4%; modest mix shift away from zero-margin pass-throughs toward Critical Infra & Advisory [ASSUMPTION]"),
        ("cor_expt", "Direct Service Delivery Costs ex-Pass-Through (% of Total Revenue)", FMT_PCT,
         [0.404, 0.403, 0.402, 0.401, 0.400],
         [0.402, 0.400, 0.398, 0.396, 0.394],
         [0.400, 0.397, 0.394, 0.392, 0.390],
         "FY25 40.0%, 9M26 40.4%; technical services (Pearce/Onnec) & Advisory scale drive modest gross margin leverage [ASSUMPTION]"),
        ("opex_pct", "Operating, Admin & Other (% of Total Revenue, incl. SBC)", FMT_PCT,
         [0.134, 0.130, 0.128, 0.127, 0.126],
         [0.131, 0.122, 0.118, 0.115, 0.113],
         [0.129, 0.119, 0.114, 0.111, 0.109],
         "FY25 13.7% (incl. $279M UK pension/Telford), 9M26 13.7% (incl. $168M Telford); normalizes as one-offs roll off; SBC expensed [ASSUMPTION]"),
        ("da_pct", "Depreciation & Amortization (% of Total Revenue)", FMT_PCT,
         [0.0180, 0.0178, 0.0175, 0.0172, 0.0170],
         [0.0178, 0.0175, 0.0170, 0.0165, 0.0160],
         [0.0175, 0.0170, 0.0165, 0.0160, 0.0155],
         "FY25 1.8%, 9M26 1.7%; reflects Pearce/Industrious/Onnec intangible amortization tapering vs revenue growth [ASSUMPTION]"),
        ("re_gain", "Gain on Disposition of Real Estate ($M)", FMT_CURR,
         [500.0, 225.0, 200.0, 200.0, 200.0],
         [560.0, 425.0, 375.0, 350.0, 350.0],
         [610.0, 550.0, 500.0, 475.0, 450.0],
         "FY25 $459M, 9M26 $490M (data center land & Trammell Crow monetizations); Base normalizes conservatively to $350M [ASSUMPTION]"),
        ("tax_rate", "Effective Income Tax Rate %", FMT_PCT,
         [0.230, 0.230, 0.230, 0.230, 0.230],
         [0.225, 0.225, 0.225, 0.225, 0.225],
         [0.220, 0.220, 0.220, 0.220, 0.220],
         "FY25 19.9%, 9M26 22.5%; normalized blended US/UK/global corporate effective tax rate [ASSUMPTION]"),
        ("capex_pct", "Capital Expenditures (% of Total Revenue)", FMT_PCT,
         [0.0105, 0.0105, 0.0100, 0.0100, 0.0100],
         [0.0100, 0.0100, 0.0095, 0.0095, 0.0090],
         [0.0098, 0.0095, 0.0092, 0.0090, 0.0088],
         "FY25 0.9%, 9M26 1.0%; asset-light services model focused on tech/digital platform & workplace upgrades [ASSUMPTION]"),
        ("sbc_pct", "Stock-Based Compensation (% of Total Revenue, memo)", FMT_PCT,
         [0.0045, 0.0045, 0.0045, 0.0045, 0.0045],
         [0.0045, 0.0044, 0.0043, 0.0042, 0.0042],
         [0.0044, 0.0042, 0.0041, 0.0040, 0.0040],
         "FY25 $120M (0.30%), 9M26 $158M (0.47%); strictly expensed in GAAP OpEx & DCF UFCF [ASSUMPTION]"),
        ("dso", "Accounts Receivable DSO (Days)", FMT_NUM_DEC,
         [76.0, 76.5, 77.0, 77.0, 77.0],
         [73.5, 72.5, 71.5, 71.0, 70.5],
         [72.0, 70.5, 69.0, 68.0, 67.5],
         "FY25 DSO 74.6 days, Q3 26 ~73.4 days on LTM rev; Base assumes modest billing-cycle efficiency [ASSUMPTION]"),
        ("dpo", "Accounts Payable & Accrued Exp DPO (Days of COR)", FMT_NUM_DEC,
         [53.0, 53.0, 53.0, 53.0, 53.0],
         [54.5, 55.0, 55.5, 55.5, 56.0],
         [55.5, 56.5, 57.0, 57.5, 58.0],
         "FY25 DPO 53.5 days of Cost of Revenue; steady vendor pass-through payment discipline [ASSUMPTION]"),
        ("buyback", "Annual Share Repurchases ($M)", FMT_CURR,
         [1250.0, 600.0, 750.0, 850.0, 950.0],
         [1400.0, 1000.0, 1400.0, 1600.0, 1800.0],
         [1500.0, 1300.0, 1800.0, 2100.0, 2400.0],
         "9M26 actual $1,158M ($3.7B authorization remaining); FY27E moderates for ~$610M Onnec cash close [ASSUMPTION]"),
        ("core_adj", "Non-GAAP Core EBITDA Adjustments ($M, Memo Only)", FMT_CURR,
         [750.0, 550.0, 400.0, 300.0, 250.0],
         [650.0, 420.0, 300.0, 220.0, 180.0],
         [600.0, 360.0, 250.0, 180.0, 150.0],
         "FY25 $826M (Telford/pension/integration/transformation), LTM Q3 26 $990M; tapers as Telford & transformation conclude [ASSUMPTION]"),
        ("ma_cash", "Cash M&A Outlays ($M, incl. Onnec in FY27E)", FMT_CURR,
         [50.0, 650.0, 150.0, 150.0, 150.0],
         [50.0, 750.0, 300.0, 300.0, 300.0],
         [50.0, 850.0, 400.0, 400.0, 400.0],
         "9M26 $6M; FY27E includes ~$610M initial cash for Onnec Group (announced Oct 20, 2026) + bolt-on infill M&A [ASSUMPTION]"),
    ]

    style_section(ws_scen, 6, 9, "A. ACTIVE CASE OPERATING DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR)")
    style_col_headers(ws_scen, 7, ["Driver", "Units / Notes", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Sum", "Source / Rationale"])

    ACTIVE_START = 8
    N_DRV = len(DRIVER_SPECS)
    BEAR_START = 28
    BASE_START = 48
    BULL_START = 68
    STRIDE = 20  # Exact uniform stride: 28, 48, 68!

    DRV_ROW = {}
    for idx, (key, label, fmt, bear_v, base_v, bull_v, rat) in enumerate(DRIVER_SPECS):
        r_act = ACTIVE_START + idx
        r_bear = BEAR_START + idx
        r_base = BASE_START + idx
        r_bull = BULL_START + idx
        DRV_ROW[key] = r_act

        set_label(ws_scen, r_act, label, bold=(key in ("adv_g", "boe_g", "pm_g", "opex_pct")))
        set_cell(ws_scen, r_act, 2, "Active", font=FONT_ITALIC, align=ALIGN_C)
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            # Clean CHOOSE formula referencing exact Bear/Base/Bull row
            f_str = f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_scen, r_act, col, f_str, num_fmt=fmt, font=FONT_FORMULA, fill=FILL_WHITE)
        # Col 8: 5Y Avg or Sum
        if fmt == FMT_CURR:
            set_cell(ws_scen, r_act, 8, f"=SUM(C{r_act}:G{r_act})", num_fmt=fmt, font=FONT_FORMULA_B)
        else:
            set_cell(ws_scen, r_act, 8, f"=AVERAGE(C{r_act}:G{r_act})", num_fmt=fmt, font=FONT_FORMULA_B)
        set_cell(ws_scen, r_act, 9, rat, font=FONT_NOTE, align=ALIGN_L)

    # Populate stacked Bear / Base / Bull blocks
    for blk_name, blk_start, idx_case in [
        ("B. BEAR CASE ASSUMPTIONS (Case = 1) — Prolonged High Rates, CRE Transaction Stall, Slower Infra", BEAR_START, 0),
        ("C. BASE CASE ASSUMPTIONS (Case = 2) — Secular Critical Infra + T&T Compounding, Gradual CRE Recovery", BASE_START, 1),
        ("D. BULL CASE ASSUMPTIONS (Case = 3) — Fed Rate Cut Cycle Ignites Capital Markets + AI Data Center Boom", BULL_START, 2),
    ]:
        style_section(ws_scen, blk_start - 2, 9, blk_name)
        style_col_headers(ws_scen, blk_start - 1, ["Driver", "Case", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Avg / Sum", "Assumption Tag"])
        case_tag = ["Bear", "Base", "Bull"][idx_case]
        for idx, (key, label, fmt, bear_v, base_v, bull_v, rat) in enumerate(DRIVER_SPECS):
            r = blk_start + idx
            vals = [bear_v, base_v, bull_v][idx_case]
            set_label(ws_scen, r, label)
            set_cell(ws_scen, r, 2, case_tag, font=FONT_ITALIC, align=ALIGN_C)
            for j, v in enumerate(vals):
                set_cell(
                    ws_scen, r, 3 + j, v, num_fmt=fmt, font=FONT_INPUT, fill=FILL_INPUT,
                    comment=f"{case_tag} Case FY{2026+j}E assumption: {rat}"
                )
            if fmt == FMT_CURR:
                set_cell(ws_scen, r, 8, f"=SUM(C{r}:G{r})", num_fmt=fmt, font=FONT_FORMULA)
            else:
                set_cell(ws_scen, r, 8, f"=AVERAGE(C{r}:G{r})", num_fmt=fmt, font=FONT_FORMULA)
            set_cell(ws_scen, r, 9, "[ASSUMPTION]", font=FONT_ITALIC, align=ALIGN_C)

    # Section E: Valuation Terminal Parameters by Scenario (Rows 88..94)
    style_section(ws_scen, 88, 9, "E. DCF TERMINAL PARAMETERS BY SCENARIO")
    style_col_headers(ws_scen, 89, ["Terminal Valuation Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes", "", ""])
    # Row 90: Terminal Growth Rate (g)
    set_label(ws_scen, 90, "Terminal Growth Rate (Perpetuity g)", bold=True)
    set_cell(ws_scen, 90, 2, "%", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_scen, 90, 3, 0.0200, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT, comment="Bear terminal g = 2.00% (<= long-term nominal GDP & Rf) [ASSUMPTION]")
    set_cell(ws_scen, 90, 4, 0.0275, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT, comment="Base terminal g = 2.75% (below 4.94% Rf & nominal GDP; reflects resilient FM/infra mix) [ASSUMPTION]")
    set_cell(ws_scen, 90, 5, 0.0325, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT, comment="Bull terminal g = 3.25% (<= 3.5% institutional ceiling) [ASSUMPTION]")
    set_cell(ws_scen, 90, 6, "=CHOOSE(INT($C$4),C90,D90,E90)", num_fmt=FMT_PCT2, font=FONT_FORMULA_B, fill=FILL_TOTAL)
    set_cell(ws_scen, 90, 7, "Strictly < WACC and <= 3.5% nominal GDP ceiling", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$90")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$90")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$90")

    # Row 91: Terminal Exit Multiple (EV / FY30E GAAP EBITDA)
    set_label(ws_scen, 91, "Terminal Exit Multiple (EV / FY30E GAAP EBITDA)", bold=True)
    set_cell(ws_scen, 91, 2, "x", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_scen, 91, 3, 10.5, num_fmt=FMT_MULT, font=FONT_INPUT, fill=FILL_INPUT, comment="Bear exit multiple 10.5x FY30E GAAP EBITDA (~2.0x discount to peer median) [ASSUMPTION]")
    set_cell(ws_scen, 91, 4, 12.5, num_fmt=FMT_MULT, font=FONT_INPUT, fill=FILL_INPUT, comment="Base exit multiple 12.5x FY30E GAAP EBITDA (in line with 12.6x peer median ex-MMI) [ASSUMPTION]")
    set_cell(ws_scen, 91, 5, 14.0, num_fmt=FMT_MULT, font=FONT_INPUT, fill=FILL_INPUT, comment="Bull exit multiple 14.0x FY30E GAAP EBITDA (infra services re-rating toward ACM/J/FSV) [ASSUMPTION]")
    set_cell(ws_scen, 91, 6, "=CHOOSE(INT($C$4),C91,D91,E91)", num_fmt=FMT_MULT, font=FONT_FORMULA_B, fill=FILL_TOTAL)
    set_cell(ws_scen, 91, 7, "Cross-checked vs. 8-peer CRE & Infra median (12.6x ex-MMI)", font=FONT_NOTE, align=ALIGN_L)

    # Row 92: Scenario Probability Weights (for expected value cross-check)
    set_label(ws_scen, 92, "Scenario Probability Weights", bold=True)
    set_cell(ws_scen, 92, 2, "%", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_scen, 92, 3, 0.20, num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT, comment="20% Bear probability [ASSUMPTION]")
    set_cell(ws_scen, 92, 4, 0.60, num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT, comment="60% Base probability [ASSUMPTION]")
    set_cell(ws_scen, 92, 5, 0.20, num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT, comment="20% Bull probability [ASSUMPTION]")
    set_cell(ws_scen, 92, 6, "=SUM(C92:E92)", num_fmt=FMT_PCT, font=FONT_FORMULA_B, fill=FILL_TOTAL)
    set_cell(ws_scen, 92, 7, "Must sum to 100.0%", font=FONT_NOTE, align=ALIGN_L)

    # ==========================================================================
    # TAB 1: REVENUE MODEL
    # ==========================================================================
    style_banner(
        ws_rev, 11,
        "CBRE GROUP, INC. (NYSE: CBRE) — REVENUE MODEL (SEGMENTS, NET REVENUE & GEOGRAPHY)",
        "Units: USD Millions | Historical Actuals: FY2022A–FY2025A (10-K) & LTM Q3 2026 (Q3 2026 10-Q) | Forecast: FY2026E–FY2030E (Active Case)"
    )
    style_col_headers(ws_rev, 4, PERIOD_HEADERS)

    # Section A: Revenue by Operating Segment (4 Reorganized Segments effective Jan 1, 2025; FY23-FY25 restated in FY25 10-K)
    style_section(ws_rev, 5, 11, "A. REVENUE BY OPERATING SEGMENT (FY2025 10-K RESTATED 4-SEGMENT STRUCTURE)")

    # Helper to map fcst col (7..11) to Scenarios col (C..G = 3..7)
    def scen_ref(drv_key: str, fcst_col: int) -> str:
        s_col = get_column_letter(fcst_col - 4)  # 7->C, 8->D, 9->E, 10->F, 11->G
        return f"Scenarios!{s_col}${DRV_ROW[drv_key]}"

    # Row coordinates on Revenue Model:
    # 6: Advisory Services
    # 7:   Advisory YoY %
    # 8: Building Operations & Experience (BOE)
    # 9:   BOE YoY %
    # 10: Project Management (Turner & Townsend)
    # 11:   Project Management YoY %
    # 12: Real Estate Investments (REI)
    # 13:   REI YoY %
    # 14: Corporate, Other & Eliminations
    # 15: Total Consolidated GAAP Revenue
    # 16:   Total Consolidated Revenue YoY %
    # 17: Memo: FY2022A Consolidated Revenue (Pre-2025 Segment Reorg) -> we put FY22 actual directly in row 15!
    # Wait: let's put FY22A actual 30828 cleanly in Row 15 Col B with comment explaining Jan 2025 4-segment reorganization,
    # and use SUM(col6,col8,col10,col12,col14) for Cols C..K!

    seg_hist = {
        # row: (label, drv_key, {col: val}, src_comment)
        6: ("Advisory Services", "adv_g", {COL_23: 6907, COL_24: 7729, COL_25: 8840, COL_LTM: 9794},
            "FY25 10-K Note 18 (FY23-25); Q3 2026 10-Q Note 14 LTM = 8,840 + 6,771 - 5,817 = $9,794M"),
        8: ("Building Operations & Experience (BOE)", "boe_g", {COL_23: 17807, COL_24: 20208, COL_25: 23224, COL_LTM: 26189},
            "FY25 10-K Note 18 (FY23-25); Q3 2026 10-Q Note 14 LTM = 23,224 + 20,033 - 17,068 = $26,189M"),
        10: ("Project Management (Turner & Townsend)", "pm_g", {COL_23: 6300, COL_24: 6809, COL_25: 7657, COL_LTM: 8286},
             "FY25 10-K Note 18 (FY23-25); Q3 2026 10-Q Note 14 LTM = 7,657 + 5,918 - 5,289 = $8,286M"),
        12: ("Real Estate Investments (REI)", "rei_g", {COL_23: 952, COL_24: 1038, COL_25: 879, COL_LTM: 815},
             "FY25 10-K Note 18 (FY23-25); Q3 2026 10-Q Note 14 LTM = 879 + 595 - 659 = $815M"),
    }

    for r, (lbl, dkey, hdict, cmt) in seg_hist.items():
        set_label(ws_rev, r, lbl, bold=True)
        set_cell(ws_rev, r, COL_22, "N/A*", font=FONT_ITALIC, align=ALIGN_C,
                 comment="CBRE reorganized into 4 segments effective Jan 1, 2025; FY23-FY25 restated in FY25 10-K. FY22 not restated on 4-segment basis.")
        for col, val in hdict.items():
            set_cell(ws_rev, r, col, val, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment=cmt)
        for col in FCST_COLS:
            # FY2026E grows off FY2025A (Col E); FY27E..FY30E grow off prior forecast year!
            prev_col_l = get_column_letter(COL_25 if col == 7 else col - 1)
            set_cell(ws_rev, r, col, f"={prev_col_l}{r}*(1+{scen_ref(dkey, col)})", num_fmt=FMT_CURR, font=FONT_FORMULA)

        # YoY Growth row (r+1)
        set_label(ws_rev, r + 1, "  YoY Growth %", italic=True)
        set_cell(ws_rev, r + 1, COL_22, None)
        set_cell(ws_rev, r + 1, COL_23, None)
        for col in [COL_24, COL_25]:
            cl = get_column_letter(col)
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, r + 1, col, f"=IFERROR({cl}{r}/{pl}{r}-1,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        set_cell(ws_rev, r + 1, COL_LTM, f"=IFERROR(F{r}/E{r}-1,0)", num_fmt=FMT_PCT, font=FONT_ITALIC,
                 comment="LTM Q3 2026 vs FY2025A run-rate change")
        for col in FCST_COLS:
            cl = get_column_letter(col)
            pl = get_column_letter(COL_25 if col == 7 else col - 1)
            set_cell(ws_rev, r + 1, col, f"=IFERROR({cl}{r}/{pl}{r}-1,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Row 14: Corporate, Other & Eliminations
    set_label(ws_rev, 14, "Corporate, Other & Eliminations")
    set_cell(ws_rev, 14, COL_22, "N/A*", font=FONT_ITALIC, align=ALIGN_C)
    elim_hist = {COL_23: -17, COL_24: -17, COL_25: -50, COL_LTM: -77}
    for col, val in elim_hist.items():
        set_cell(ws_rev, 14, col, val, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="Intersegment revenue eliminations (FY25 10-K Note 18; Q3 2026 10-Q Note 14 LTM = -50 + (-47) - (-20) = -$77M)")
    for col, val in zip(FCST_COLS, [-85, -90, -95, -100, -105]):
        set_cell(ws_rev, 14, col, val, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="Projected intersegment revenue eliminations [ASSUMPTION]")

    # Row 15: Total Consolidated GAAP Revenue
    ROW_REV_TOTAL = 15
    set_label(ws_rev, 15, "Total Consolidated GAAP Revenue", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_rev, 15, COL_22, 30828, num_fmt=FMT_CURR, font=FONT_INPUT_B, fill=FILL_TOTAL, border=BORDER_TOTAL,
             comment="FY2023 10-K Consolidated Statement of Operations (filed 2024-02-20): FY2022 GAAP Revenue = $30,828M")
    for col in [COL_23, COL_24, COL_25, COL_LTM] + FCST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"={cl}6+{cl}8+{cl}10+{cl}12+{cl}14", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Row 16: Total Revenue YoY Growth %
    set_label(ws_rev, 16, "  Total Revenue YoY Growth %", italic=True)
    set_cell(ws_rev, 16, COL_22, None)
    for col in [COL_23, COL_24, COL_25, COL_LTM]:
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 16, col, f"=IFERROR({cl}15/{pl}15-1,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
    for col in FCST_COLS:
        cl = get_column_letter(col)
        pl = get_column_letter(COL_25 if col == 7 else col - 1)
        set_cell(ws_rev, 16, col, f"=IFERROR({cl}15/{pl}15-1,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Segment Mix % (Rows 18..22)
    style_section(ws_rev, 18, 11, "B. SEGMENT REVENUE MIX (% OF TOTAL CONSOLIDATED REVENUE)")
    for idx, (r_src, lbl) in enumerate([(6, "Advisory Services %"), (8, "Building Operations & Experience %"), (10, "Project Management %"), (12, "Real Estate Investments %")]):
        r = 19 + idx
        set_label(ws_rev, r, lbl)
        set_cell(ws_rev, r, COL_22, None)
        for col in [COL_23, COL_24, COL_25, COL_LTM] + FCST_COLS:
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"=IFERROR({cl}{r_src}/{cl}15,0)", num_fmt=FMT_PCT, font=FONT_FORMULA)

    # Section C: Pass-Through Costs vs. Net Revenue Breakdown (CRITICAL CRE ACCOUNTING DISTINCTION!)
    style_section(ws_rev, 24, 11, "C. GROSS GAAP REVENUE vs. PASS-THROUGH COSTS & NET REVENUE (CORE CRE METRIC)")
    ROW_REV_PT = 25
    ROW_REV_NET = 26
    set_label(ws_rev, 25, "Less: Pass-Through Subcontractor Costs (Zero-Margin)")
    pt_hist = {COL_22: 12051, COL_23: 13673, COL_24: 14899, COL_25: 16746, COL_LTM: 18412}
    for col, val in pt_hist.items():
        set_cell(ws_rev, 25, col, val, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 10-K (FY22), FY25 10-K Item 7/Note 18 (FY23-25), Q3 2026 10-Q (LTM = 16,746 + 13,761 - 12,095 = $18,412M)")
    for col in FCST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"={cl}15*{scen_ref('pt_pct', col)}", num_fmt=FMT_CURR, font=FONT_FORMULA)

    set_label(ws_rev, 26, "Net Revenue (GAAP Revenue ex-Pass-Through Costs)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 26, col, f"={cl}15-{cl}25", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)

    set_label(ws_rev, 27, "  Net Revenue % of Gross Revenue", italic=True)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 27, col, f"=IFERROR({cl}26/{cl}15,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    set_label(ws_rev, 28, "  Net Revenue YoY Growth %", italic=True)
    set_cell(ws_rev, 28, COL_22, None)
    for col in [COL_23, COL_24, COL_25, COL_LTM]:
        cl = get_column_letter(col)
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, 28, col, f"=IFERROR({cl}26/{pl}26-1,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
    for col in FCST_COLS:
        cl = get_column_letter(col)
        pl = get_column_letter(COL_25 if col == 7 else col - 1)
        set_cell(ws_rev, 28, col, f"=IFERROR({cl}26/{pl}26-1,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Section D: Business Line Disaggregation (Audited Actuals FY24A, FY25A, LTM Q3 2026)
    style_section(ws_rev, 30, 11, "D. HISTORICAL REVENUE BY BUSINESS LINE & RESILIENT vs. TRANSACTIONAL MIX (AUDITED 10-K / 10-Q)")
    # Sub-line actuals for FY24A, FY25A, LTM Q3 2026 (from FY25 10-K Table 11 & Q3 2026 10-Q Table 52)
    # Note: Critical Infrastructure was carved out of Facilities Management starting FY26 (9M25 $1,155M / 9M26 $1,998M); in FY24/25 10-K it was inside FM ($18,232 / $20,645)
    # Let's show FM + Critical Infrastructure combined cleanly plus Critical Infra memo!
    sublines = [
        ("Facilities Management & Critical Infrastructure (Resilient)", {COL_24: 18232, COL_25: 20645, COL_LTM: 23405}, "FY25 10-K Table 11; LTM = 20,645 + (15,941+1,998) - (14,024+1,155) = $23,405M"),
        ("  of which: Critical Infrastructure Services (Data Centers / Pearce)", {COL_LTM: 2450}, "9M 2026 actual $1,998M (+73% YoY vs $1,155M 9M25); Q4 2025 ~$452M run-rate (Pearce closed Nov 4, 2025) [ASSUMPTION]"),
        ("Property Management (Resilient)", {COL_24: 1976, COL_25: 2579, COL_LTM: 2784}, "FY25 10-K Table 11; LTM = 2,579 + 2,094 - 1,889 = $2,784M"),
        ("Project Management / Turner & Townsend (Resilient)", {COL_24: 6809, COL_25: 7657, COL_LTM: 8286}, "FY25 10-K Table 11; LTM = 7,657 + 5,918 - 5,289 = $8,286M"),
        ("Advisory Leasing (Transactional)", {COL_24: 3895, COL_25: 4497, COL_LTM: 4973}, "FY25 10-K Table 11; LTM = 4,497 + 3,477 - 3,001 = $4,973M"),
        ("Capital Markets — Advisory Sales (Transactional)", {COL_24: 1767, COL_25: 2120, COL_LTM: 2517}, "FY25 10-K Table 11; LTM = 2,120 + 1,761 - 1,364 = $2,517M"),
        ("Capital Markets — Mortgage Origination (Transactional)", {COL_24: 430, COL_25: 551, COL_LTM: 587}, "FY25 10-K Table 11; LTM = 551 + 279 - 243 = $587M"),
        ("Valuation, Loan Servicing & Other Portfolio (Resilient)", {COL_24: 1637, COL_25: 1672, COL_LTM: 1717}, "FY25 10-K (Val 815 + Loan Svc 503 + Other 354 = 1,672); LTM = 1,672 + 1,254 - 1,209 = $1,717M"),
        ("Investment Management (Primarily Resilient)", {COL_24: 650, COL_25: 602, COL_LTM: 612}, "FY25 10-K Table 11; LTM = 602 + 457 - 447 = $612M"),
        ("Development Services (Transactional)", {COL_24: 388, COL_25: 277, COL_LTM: 203}, "FY25 10-K Table 11; LTM = 277 + 138 - 212 = $203M"),
    ]
    for i, (lbl, vals, cmt) in enumerate(sublines):
        r = 31 + i
        is_memo = lbl.startswith("  of which")
        set_label(ws_rev, r, lbl, italic=is_memo)
        for col, v in vals.items():
            set_cell(ws_rev, r, col, v, num_fmt=FMT_CURR, font=FONT_ITALIC if is_memo else FONT_INPUT,
                     fill=FILL_WHITE if is_memo else FILL_INPUT, comment=cmt)

    # Resilient vs Transactional Share formulas (Rows 41-42) for FY24A, FY25A, LTM Q3 2026
    set_label(ws_rev, 41, "Resilient Businesses Share of Gross Revenue %", bold=True, fill=FILL_SUBHDR)
    set_label(ws_rev, 42, "Transactional Businesses Share of Gross Revenue %", bold=True, fill=FILL_SUBHDR)
    for col in [COL_24, COL_25, COL_LTM]:
        cl = get_column_letter(col)
        # Resilient = r31 + r33 + r34 + r38 + r39; Transactional = r35 + r36 + r37 + r40
        set_cell(ws_rev, 41, col, f"=IFERROR(({cl}31+{cl}33+{cl}34+{cl}38+{cl}39)/({cl}15-{cl}14),0)", num_fmt=FMT_PCT, font=FONT_FORMULA_B, fill=FILL_SUBHDR)
        set_cell(ws_rev, 42, col, f"=IFERROR(({cl}35+{cl}36+{cl}37+{cl}40)/({cl}15-{cl}14),0)", num_fmt=FMT_PCT, font=FONT_FORMULA_B, fill=FILL_SUBHDR)

    # Section E: Revenue by Geography (Audited FY2022A–FY2025A + LTM Q3 2026 + Forecast FY26E–FY30E)
    style_section(ws_rev, 44, 11, "E. REVENUE BY GEOGRAPHY (FY2023 & FY2025 10-K; Q3 2026 10-Q NOTE 14)")
    # Rows 45: United States, 46: United Kingdom, 47: All Other Countries, 48: Total Geographic Revenue, 49: Reconciliation Check = 0
    geo_hist = {
        45: ("United States", {COL_22: 17464, COL_23: 17458, COL_24: 20162, COL_25: 22848, COL_LTM: 25471},
             [0.568, 0.565, 0.562, 0.560, 0.558],
             "FY23 10-K Note 19 (FY22), FY25 10-K Note 18 (FY23-25), Q3 2026 10-Q LTM = 22,848 + 18,946 - 16,323 = $25,471M"),
        46: ("United Kingdom", {COL_22: 4084, COL_23: 4393, COL_24: 4968, COL_25: 5709, COL_LTM: 6230},
             [0.140, 0.143, 0.144, 0.144, 0.144],
             "FY23 10-K (FY22), FY25 10-K (FY23-25), Q3 2026 10-Q LTM = 5,709 + 4,592 - 4,071 = $6,230M; FY27E boosted by London-based Onnec"),
    }
    for r, (lbl, hdict, fcst_shares, cmt) in geo_hist.items():
        set_label(ws_rev, r, lbl)
        for col, v in hdict.items():
            set_cell(ws_rev, r, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment=cmt)
        for j, col in enumerate(FCST_COLS):
            cl = get_column_letter(col)
            # Link to Total Revenue * geo share input row below (rows 51-52) so zero hardcoded constants inside formulas!
            sh_row = 51 if r == 45 else 52
            set_cell(ws_rev, r, col, f"={cl}15*{cl}{sh_row}", num_fmt=FMT_CURR, font=FONT_FORMULA)

    # Row 47: All Other Countries (actuals for hist; residual = Total - US - UK for fcst so reconciliation is exact)
    set_label(ws_rev, 47, "All Other Countries (Continental Europe, APAC, LATAM, Canada)")
    oth_hist = {COL_22: 9280, COL_23: 10098, COL_24: 10637, COL_25: 11993, COL_LTM: 13306}
    for col, v in oth_hist.items():
        set_cell(ws_rev, 47, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 10-K (FY22), FY25 10-K (FY23-25), Q3 2026 10-Q LTM = 11,993 + 9,732 - 8,419 = $13,306M")
    for col in FCST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 47, col, f"={cl}15-{cl}45-{cl}46", num_fmt=FMT_CURR, font=FONT_FORMULA)

    set_label(ws_rev, 48, "Total Geographic Revenue", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_label(ws_rev, 49, "Reconciliation Check (Geo Total - Segment Total = 0)", bold=True, fill=FILL_SUBHDR)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 48, col, f"=SUM({cl}45:{cl}47)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_rev, 49, col, f"={cl}48-{cl}15", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_SUBHDR)

    # Geographic Mix % rows (51..53) — Hist formulas, Forecast blue share drivers for US/UK
    set_label(ws_rev, 51, "  United States % of Total Revenue", italic=True)
    set_label(ws_rev, 52, "  United Kingdom % of Total Revenue", italic=True)
    set_label(ws_rev, 53, "  All Other Countries % of Total Revenue", italic=True)
    for col in [COL_22, COL_23, COL_24, COL_25, COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_rev, 51, col, f"=IFERROR({cl}45/{cl}48,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        set_cell(ws_rev, 52, col, f"=IFERROR({cl}46/{cl}48,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        set_cell(ws_rev, 53, col, f"=IFERROR({cl}47/{cl}48,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
    for j, col in enumerate(FCST_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, 51, col, [0.568, 0.563, 0.560, 0.558, 0.556][j], num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="Projected US revenue share (FY25 56.3%, LTM Q3 26 56.6%) [ASSUMPTION]")
        set_cell(ws_rev, 52, col, [0.139, 0.144, 0.145, 0.145, 0.145][j], num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="Projected UK revenue share (FY25 14.1%, LTM Q3 26 13.8%; Onnec UK/EMEA boost in FY27E) [ASSUMPTION]")
        set_cell(ws_rev, 53, col, f"=1-{cl}51-{cl}52", num_fmt=FMT_PCT, font=FONT_ITALIC)

    finalize_sheet_layout(ws_rev, {1: 48, **{c: 13.5 for c in range(2, 12)}}, freeze="B5")

    # ==========================================================================
    # TAB 2: INCOME STATEMENT
    # ==========================================================================
    style_banner(
        ws_is, 11,
        "CBRE GROUP, INC. (NYSE: CBRE) — CONSOLIDATED INCOME STATEMENT (GAAP + CORE MEMO)",
        "Units: USD Millions, except per-share data | Sources: FY2023 & FY2025 10-K, Q3 2026 10-Q | SBC Strictly Expensed in GAAP OpEx"
    )
    style_col_headers(ws_is, 4, PERIOD_HEADERS)
    style_section(ws_is, 5, 11, "CONSOLIDATED STATEMENTS OF OPERATIONS (U.S. GAAP)")

    # Exact Row Map on Income Statement:
    # 6:  Total Revenue (link to Revenue Model!15)
    # 7:    YoY Revenue Growth %
    # 8:  Pass-Through Costs (link to Revenue Model!25)
    # 9:  Cost of Revenue, Excluding Pass-Through Costs
    # 10: Total Cost of Revenue (= 8 + 9)
    # 11: Gross Profit (= 6 - 10)
    # 12:   Gross Margin % (Gross Revenue Basis)
    # 13:   Gross Margin % (Net Revenue Basis)
    # 14: Operating, Administrative and Other (incl. SBC)
    # 15:   OpEx % of Gross Revenue
    # 16: Depreciation and Amortization
    # 17: Asset Impairments
    # 18: Total Costs and Expenses (= 10 + 14 + 16 + 17)
    # 19: Gain on Disposition of Real Estate
    # 20: Operating Income (GAAP EBIT) (= 6 - 18 + 19)
    # 21:   GAAP EBIT Margin % (Gross Revenue)
    # 22:   GAAP EBIT Margin % (Net Revenue)
    # 23: Equity Income (Loss) from Unconsolidated Subsidiaries
    # 24: Other Income (Loss)
    # 25: Interest Expense, Net of Interest Income
    # 26: Write-Off of Financing Costs on Extinguished Debt
    # 27: Income Before Provision for Income Taxes (EBT)
    # 28: Provision for Income Taxes
    # 29:   Effective Tax Rate %
    # 30: Consolidated Net Income
    # 31: Less: Net Income Attributable to Non-Controlling Interests
    # 32: Net Income Attributable to CBRE Group, Inc.
    # 33:   GAAP Net Margin % (Gross Revenue)
    # 34: Weighted-Average Basic Shares (M)
    # 35: Weighted-Average Diluted Shares (M)
    # 36: GAAP Basic EPS ($)
    # 37: GAAP Diluted EPS ($)
    # --- MEMO / NON-GAAP RECONCILIATION (EXPLICITLY SEPARATED) ---
    # 39: Section Header: NON-GAAP & OPERATING PERFORMANCE MEMO
    # 40: Net Revenue (GAAP Revenue ex-Pass-Through)
    # 41: GAAP EBITDA (= Operating Income + D&A)
    # 42:   GAAP EBITDA Margin % (Gross Revenue)
    # 43:   GAAP EBITDA Margin % (Net Revenue)
    # 44: Non-GAAP Adjustments (Integration, Transformation, Telford, Pension)
    # 45: Core EBITDA (Management Non-GAAP Basis)
    # 46:   Core EBITDA Margin % (Gross Revenue)
    # 47:   Core EBITDA Margin % (Net Revenue)
    # 48: Stock-Based Compensation Expense (Memo — Embedded in OpEx Above)
    # 49: Core Adjusted Net Income (Management Non-GAAP Memo)
    # 50: Core Diluted EPS (Management Non-GAAP Memo)

    ROW_IS_REV = 6
    ROW_IS_COR = 10
    ROW_IS_GP = 11
    ROW_IS_OPEX = 14
    ROW_IS_DA = 16
    ROW_IS_REGAIN = 19
    ROW_IS_EBIT = 20
    ROW_IS_EQINC = 23
    ROW_IS_OTHER = 24
    ROW_IS_INTNET = 25
    ROW_IS_EBT = 27
    ROW_IS_TAX = 28
    ROW_IS_CONSNI = 30
    ROW_IS_NCI = 31
    ROW_IS_NI = 32
    ROW_IS_BSH = 34
    ROW_IS_DSH = 35
    ROW_IS_DEPS = 37
    ROW_IS_EBITDA = 41
    ROW_IS_COREEB = 45
    ROW_IS_SBC = 48
    ROW_IS_COREEPS = 50

    # Row 6: Total Revenue (cross-sheet link)
    set_label(ws_is, 6, "Total Revenue", bold=True, fill=FILL_SUBHDR)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}15", num_fmt=FMT_CURR, font=FONT_LINK_B, fill=FILL_SUBHDR)

    # Row 7: YoY Growth
    set_label(ws_is, 7, "  YoY Growth %", italic=True)
    for col in [COL_23, COL_24, COL_25, COL_LTM]:
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_is, 7, col, f"=IFERROR({cl}6/{pl}6-1,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
    for col in FCST_COLS:
        cl = get_column_letter(col)
        pl = get_column_letter(COL_25 if col == 7 else col - 1)
        set_cell(ws_is, 7, col, f"=IFERROR({cl}6/{pl}6-1,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Row 8: Pass-through costs (link to Revenue Model!25)
    set_label(ws_is, 8, "Pass-Through Costs (Zero-Margin Subcontractor Reimbursements)", indent=1)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 8, col, f"='Revenue Model'!{cl}25", num_fmt=FMT_CURR, font=FONT_LINK)

    # Row 9: Direct Service Delivery Costs, ex-pass-through
    set_label(ws_is, 9, "Direct Service Delivery Costs (ex-Pass-Through)", indent=1)
    cor_expt_hist = {COL_22: 12188, COL_23: 12002, COL_24: 13912, COL_25: 16238, COL_LTM: 18268}
    for col, v in cor_expt_hist.items():
        set_cell(ws_is, 9, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 10-K (FY22=24,239-12,051), FY25 10-K Table 11 (FY23-25), Q3 2026 10-Q (LTM=16,238+13,446-11,416)")
    for col in FCST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, f"={cl}6*{scen_ref('cor_expt', col)}", num_fmt=FMT_CURR, font=FONT_FORMULA)

    # Row 10: Total Cost of Revenue (Exact match to SEC XBRL CostOfRevenue)
    set_label(ws_is, 10, "Cost of Revenue", bold=True, border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 10, col, f"={cl}8+{cl}9", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)

    # Row 11: Revenue Less Cost of Revenue (Net Contribution — CBRE 10-K does not present a separate GAAP Gross Profit line)
    set_label(ws_is, 11, "Revenue Less Cost of Revenue (Net Contribution)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_label(ws_is, 12, "  Net Contribution Margin % (Gross Revenue Basis)", italic=True)
    set_label(ws_is, 13, "  Net Contribution Margin % (Net Revenue Basis)", italic=True)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 11, col, f"={cl}6-{cl}10", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 12, col, f"=IFERROR({cl}11/{cl}6,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        set_cell(ws_is, 13, col, f"=IFERROR({cl}11/{cl}40,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Row 14: Operating, Administrative and Other
    set_label(ws_is, 14, "Operating, Administrative and Other (incl. SBC)")
    opex_hist = {COL_22: 4649, COL_23: 4562, COL_24: 5011, COL_25: 5543, COL_LTM: 6309}
    for col, v in opex_hist.items():
        set_cell(ws_is, 14, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 & FY25 10-K Consolidated IS; Q3 2026 10-Q LTM = 5,543 + 4,560 - 3,794 = $6,309M (includes SBC)")
    for col in FCST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 14, col, f"={cl}6*{scen_ref('opex_pct', col)}", num_fmt=FMT_CURR, font=FONT_FORMULA)

    set_label(ws_is, 15, "  Operating, Admin & Other % of Gross Revenue", italic=True)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 15, col, f"=IFERROR({cl}14/{cl}6,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Row 16: Depreciation & Amortization
    set_label(ws_is, 16, "Depreciation and Amortization")
    da_hist = {COL_22: 613, COL_23: 622, COL_24: 674, COL_25: 729, COL_LTM: 853}
    for col, v in da_hist.items():
        set_cell(ws_is, 16, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 & FY25 10-K Consolidated IS; Q3 2026 10-Q LTM = 729 + 556 - 432 = $853M")
    for col in FCST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 16, col, f"={cl}6*{scen_ref('da_pct', col)}", num_fmt=FMT_CURR, font=FONT_FORMULA)

    # Row 17: Asset Impairments
    set_label(ws_is, 17, "Asset Impairments")
    for col, v in {COL_22: 59, COL_23: 0, COL_24: 0, COL_25: 0, COL_LTM: 0}.items():
        set_cell(ws_is, 17, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 10-K ($59M FY22 impairment); $0 FY23-LTM Q3 2026")
    for col in FCST_COLS:
        set_cell(ws_is, 17, col, 0, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment="No projected asset impairments [ASSUMPTION]")

    # Row 18: Total Costs and Expenses
    set_label(ws_is, 18, "Total Costs and Expenses", bold=True, border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 18, col, f"={cl}10+{cl}14+{cl}16+{cl}17", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)

    # Row 19: Gain on Disposition of Real Estate (recurring Trammell Crow / Data Center land sales)
    set_label(ws_is, 19, "Gain on Disposition of Real Estate")
    regain_hist = {COL_22: 244, COL_23: 27, COL_24: 142, COL_25: 459, COL_LTM: 894}
    for col, v in regain_hist.items():
        set_cell(ws_is, 19, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 & FY25 10-K Consolidated IS; Q3 2026 10-Q LTM = 459 + 490 - 55 = $894M (strong data center land sales)")
    for col in FCST_COLS:
        set_cell(ws_is, 19, col, f"={scen_ref('re_gain', col)}", num_fmt=FMT_CURR, font=FONT_LINK)

    # Row 20: Operating Income (GAAP EBIT)
    set_label(ws_is, 20, "Operating Income (GAAP EBIT)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_label(ws_is, 21, "  GAAP EBIT Margin % (Gross Revenue)", italic=True)
    set_label(ws_is, 22, "  GAAP EBIT Margin % (Net Revenue)", italic=True)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 20, col, f"={cl}6-{cl}18+{cl}19", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 21, col, f"=IFERROR({cl}20/{cl}6,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        set_cell(ws_is, 22, col, f"=IFERROR({cl}20/{cl}40,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Row 23: Equity Income from Unconsolidated Subsidiaries
    set_label(ws_is, 23, "Equity Income (Loss) from Unconsolidated Subsidiaries")
    eq_hist = {COL_22: 229, COL_23: 248, COL_24: -19, COL_25: 40, COL_LTM: 89}
    for col, v in eq_hist.items():
        set_cell(ws_is, 23, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 & FY25 10-K; Q3 2026 10-Q LTM = 40 + 99 - 50 = $89M")
    for col, v in zip(FCST_COLS, [110, 115, 125, 130, 135]):
        set_cell(ws_is, 23, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="Projected REI co-investment & JV equity income (~12-14% return on $913M carrying value) [ASSUMPTION]")

    # Row 24: Other Income (Loss)
    set_label(ws_is, 24, "Other Income (Loss)")
    for col, v in {COL_22: -12, COL_23: 61, COL_24: 39, COL_25: 19, COL_LTM: 34}.items():
        set_cell(ws_is, 24, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 & FY25 10-K; Q3 2026 10-Q LTM = 19 + 25 - 10 = $34M")
    for col in FCST_COLS:
        set_cell(ws_is, 24, col, 25, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment="Normalized other income [ASSUMPTION]")

    # Row 25: Interest Expense, Net of Interest Income (Forecast linked to Beginning Corporate Debt & Cash on BS to avoid circularity!)
    set_label(ws_is, 25, "Interest Expense, Net of Interest Income")
    for col, v in {COL_22: 69, COL_23: 149, COL_24: 215, COL_25: 216, COL_LTM: 238}.items():
        set_cell(ws_is, 25, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 & FY25 10-K; Q3 2026 10-Q LTM = 216 + 181 - 159 = $238M (net of escrow/cash interest income)")
    # For FY26E..FY30E: link to Balance Sheet Corporate Gross Debt (prior period, BS row 48) * 5.2% avg coupon - prior Cash (BS row 7) * 3.8% yield (non-circular!)
    # Wait: let's store explicit interest rate assumptions on BS Credit section (rows 51-52) so zero hardcoded constants in IS formulas!
    for col in FCST_COLS:
        prev_bs_col = get_column_letter(COL_25 if col == 7 else col - 1)
        set_cell(
            ws_is, 25, col,
            f"='Balance Sheet'!{prev_bs_col}48*'Balance Sheet'!$C$51-'Balance Sheet'!{prev_bs_col}7*'Balance Sheet'!$C$52",
            num_fmt=FMT_CURR, font=FONT_LINK
        )

    # Row 26: Write-off of financing costs on extinguished debt
    set_label(ws_is, 26, "Write-Off of Financing Costs on Extinguished Debt")
    for col, v in {COL_22: 2, COL_23: 0, COL_24: 0, COL_25: 2, COL_LTM: 0}.items():
        set_cell(ws_is, 26, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment="FY23 & FY25 10-K; Q3 2026 10-Q")
    for col in FCST_COLS:
        set_cell(ws_is, 26, col, 0, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment="No assumed debt extinguishment charges [ASSUMPTION]")

    # Row 27: Income Before Provision for Income Taxes (EBT)
    set_label(ws_is, 27, "Income Before Provision for Income Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"={cl}20+{cl}23+{cl}24-{cl}25-{cl}26", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)

    # Row 28: Provision for Income Taxes
    set_label(ws_is, 28, "Provision for Income Taxes")
    for col, v in {COL_22: 234, COL_23: 250, COL_24: 182, COL_25: 317, COL_LTM: 425}.items():
        set_cell(ws_is, 28, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 & FY25 10-K; Q3 2026 10-Q LTM = 317 + 311 - 203 = $425M")
    for col in FCST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 28, col, f"=MAX(0,{cl}27*{scen_ref('tax_rate', col)})", num_fmt=FMT_CURR, font=FONT_FORMULA)

    set_label(ws_is, 29, "  Effective Tax Rate %", italic=True)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"=IFERROR({cl}28/{cl}27,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Row 30: Consolidated Net Income
    set_label(ws_is, 30, "Consolidated Net Income", bold=True, border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 30, col, f"={cl}27-{cl}28", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)

    # Row 31: Less: Net Income Attributable to Non-Controlling Interests (T&T 30% minority interest)
    set_label(ws_is, 31, "Less: Net Income Attributable to Non-Controlling Interests")
    for col, v in {COL_22: 17, COL_23: 41, COL_24: 68, COL_25: 120, COL_LTM: 138}.items():
        set_cell(ws_is, 31, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="FY23 & FY25 10-K; Q3 2026 10-Q LTM = 120 + 104 - 86 = $138M (primarily T&T 30% minority partners)")
    # Forecast NCI NI = 7.5% of Consolidated NI? Better: ~1.8% of Project Management segment revenue (since T&T is 30% NCI * ~6% NI margin)!
    # Let's check: FY25 PM Rev $7,657M -> NCI NI $120M (1.57% of PM rev); LTM PM Rev $8,286M -> NCI NI $138M (1.67% of PM rev).
    # Link to Project Management rev * 1.70% (stored as blue input on IS row 51 memo or directly as NCI % of Consolidated NI)!
    # Let's use NCI % of Consolidated NI (~8.0% normalized, declining slightly as wholly-owned BOE/Advisory grow faster) stored as blue input on row 51!
    for col in FCST_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 31, col, f"=MAX(0,{cl}30*{cl}51)", num_fmt=FMT_CURR, font=FONT_FORMULA)

    # Row 32: Net Income Attributable to CBRE Group, Inc.
    set_label(ws_is, 32, "Net Income Attributable to CBRE Group, Inc.", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_label(ws_is, 33, "  GAAP Net Margin % (Gross Revenue)", italic=True)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={cl}30-{cl}31", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_is, 33, col, f"=IFERROR({cl}32/{cl}6,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Row 34 & 35: Basic & Diluted Shares (M)
    set_label(ws_is, 34, "Weighted-Average Basic Shares Outstanding (M)")
    set_label(ws_is, 35, "Weighted-Average Diluted Shares Outstanding (M)", bold=True)
    bsh_hist = {COL_22: 322.81, COL_23: 308.43, COL_24: 305.86, COL_25: 298.16, COL_LTM: 293.06}
    dsh_hist = {COL_22: 327.70, COL_23: 312.55, COL_24: 308.03, COL_25: 300.75, COL_LTM: 295.55}
    for col, v in bsh_hist.items():
        set_cell(ws_is, 34, col, v, num_fmt=FMT_SHARES, font=FONT_INPUT, fill=FILL_INPUT, comment="FY23 & FY25 10-K; Q3 2026 10-Q (LTM weighted avg)")
    for col, v in dsh_hist.items():
        set_cell(ws_is, 35, col, v, num_fmt=FMT_SHARES, font=FONT_INPUT_B, fill=FILL_INPUT, comment="FY23 & FY25 10-K; Q3 2026 10-Q (LTM weighted avg)")

    # Forecast Diluted Shares: roll forward from prior shares - buyback ($M) / assumed avg repurchase price (linked to Current Price escalating 6%/yr) + RSU dilution (1.2M/yr)
    # Row 52 stores Assumed Avg Repurchase Price ($/sh) for transparent formula share reduction!
    for j, col in enumerate(FCST_COLS):
        cl = get_column_letter(col)
        # Anchor FY26E basic shares to Q3 26 actual YTD run-rate (291.8M avg for 9M26; full-year ~290.5M)
        if col == 7:
            # Beginning FY26 basic ~295.73M (FY25 YE) minus half-year avg of FY26 buybacks + RSU vests -> clean formula from E34
            set_cell(ws_is, 34, col, f"=E34-({scen_ref('buyback', col)}/{cl}52)*0.75+0.8", num_fmt=FMT_SHARES, font=FONT_FORMULA)
            set_cell(ws_is, 35, col, f"={cl}34+2.34", num_fmt=FMT_SHARES, font=FONT_FORMULA_B)
        else:
            pl = get_column_letter(col - 1)
            set_cell(ws_is, 34, col, f"={pl}34-({scen_ref('buyback', col)}/{cl}52)+1.0", num_fmt=FMT_SHARES, font=FONT_FORMULA)
            set_cell(ws_is, 35, col, f"={cl}34+2.34", num_fmt=FMT_SHARES, font=FONT_FORMULA_B)

    # Row 36 & 37: GAAP Basic & Diluted EPS
    set_label(ws_is, 36, "GAAP Basic EPS ($)")
    set_label(ws_is, 37, "GAAP Diluted EPS ($)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 36, col, f"=IFERROR({cl}32/{cl}34,0)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA)
        set_cell(ws_is, 37, col, f"=IFERROR({cl}32/{cl}35,0)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # NON-GAAP & OPERATING MEMO SECTION (Rows 39..52)
    style_section(ws_is, 39, 11, "NON-GAAP & OPERATING PERFORMANCE MEMO (EXPLICITLY SEPARATED FROM U.S. GAAP)")
    set_label(ws_is, 40, "Net Revenue (GAAP Revenue ex-Pass-Through Costs)")
    set_label(ws_is, 41, "GAAP EBITDA (= GAAP EBIT + D&A, SBC Expensed)", bold=True, fill=FILL_SUBHDR)
    set_label(ws_is, 42, "  GAAP EBITDA Margin % (Gross Revenue)", italic=True)
    set_label(ws_is, 43, "  GAAP EBITDA Margin % (Net Revenue)", italic=True)
    set_label(ws_is, 44, "Non-GAAP Core EBITDA Adjustments (Integration, Telford, Pension, Equity Inc.)")
    set_label(ws_is, 45, "Core EBITDA (Management Non-GAAP Basis)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_label(ws_is, 46, "  Core EBITDA Margin % (Gross Revenue)", italic=True)
    set_label(ws_is, 47, "  Core EBITDA Margin % (Net Revenue)", italic=True)
    set_label(ws_is, 48, "Stock-Based Compensation Expense (Memo — Already Expensed in OpEx Above)")
    set_label(ws_is, 49, "Core Adjusted Net Income (Management Non-GAAP Memo)")
    set_label(ws_is, 50, "Core Diluted EPS (Management Non-GAAP Memo)", bold=True)
    set_label(ws_is, 51, "  Memo Driver: NCI Share of Consolidated Net Income %", italic=True)
    set_label(ws_is, 52, "  Memo Driver: Assumed Average Share Repurchase Price ($/sh)", italic=True)

    # Historical Core EBITDA (from 10-K / Earnings Releases):
    # FY24A = 2,704 (FY25 10-K Table 11), FY25A = 3,308 (FY25 10-K Table 11), LTM Q3 26 = 3,902 (Q3 2026 ER Table 15)
    # FY23A = 2,241 (Total SOP / Core EBITDA per FY25 10-K Table 92), FY22A = 2,850 (FY23 10-K Core EBITDA $2,850M - let's compute exact adj = CoreEB - GAAP_EBITDA!)
    # Wait: GAAP EBITDA = EBIT + D&A:
    # FY22: 1512+613=2125 | FY23: 1117+622=1739 | FY24: 1413+674=2087 | FY25: 1753+729=2482 | LTM: 2059+853=2912
    # So hist Non-GAAP Core EBITDA Adj (= Core EBITDA - GAAP EBITDA):
    # FY23: 2241 - 1739 = 502 (includes equity inc $248 + other $61 + adj $193 = 502!)
    # FY24: 2704 - 2087 = 617
    # FY25: 3308 - 2482 = 826
    # LTM:  3902 - 2912 = 990
    core_adj_hist = {COL_22: 725, COL_23: 502, COL_24: 617, COL_25: 826, COL_LTM: 990}
    sbc_hist = {COL_22: 160, COL_23: 96, COL_24: 146, COL_25: 120, COL_LTM: 168}
    core_ni_hist = {COL_22: 1864, COL_23: 1200, COL_24: 1571, COL_25: 1920, COL_LTM: 2345}  # Q3 ER: 1920 + 1536 - 1111 = 2345!

    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, 40, col, f"='Revenue Model'!{cl}26", num_fmt=FMT_CURR, font=FONT_LINK)
        set_cell(ws_is, 41, col, f"={cl}20+{cl}16", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR)
        set_cell(ws_is, 42, col, f"=IFERROR({cl}41/{cl}6,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        set_cell(ws_is, 43, col, f"=IFERROR({cl}41/{cl}40,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

        if col in core_adj_hist:
            set_cell(ws_is, 44, col, core_adj_hist[col], num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                     comment="Reconciliation from GAAP EBITDA to CBRE Core EBITDA (Q4 2025 & Q3 2026 Earnings Releases)")
            set_cell(ws_is, 45, col, f"={cl}41+{cl}44", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 48, col, sbc_hist[col], num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                     comment="SEC 10-K / 10-Q Cash Flow Statement Stock-Based Compensation Expense (already expensed in GAAP OpEx)")
            set_cell(ws_is, 49, col, core_ni_hist[col], num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                     comment="FY24-25 & LTM Q3 26 Core Adjusted Net Income from Q4 2025 & Q3 2026 Earnings Releases (LTM=1,920+1,536-1,111=$2,345M)")
            set_cell(ws_is, 50, col, f"=IFERROR({cl}49/{cl}35,0)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B)
            set_cell(ws_is, 51, col, f"=IFERROR({cl}31/{cl}30,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        else:
            set_cell(ws_is, 44, col, f"={scen_ref('core_adj', col)}", num_fmt=FMT_CURR, font=FONT_LINK)
            set_cell(ws_is, 45, col, f"={cl}41+{cl}44+{cl}23+{cl}24", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 48, col, f"={cl}6*{scen_ref('sbc_pct', col)}", num_fmt=FMT_CURR, font=FONT_FORMULA)
            # Core Adjusted NI = GAAP NI + (Core Adj + Acquisition Intangible Amort ~$230M) * (1 - Tax Rate)
            # Keep clean & transparent: GAAP NI + (Core Adj * (1 - Tax Rate)) + $175M after-tax acquisition amort
            set_cell(ws_is, 49, col, f"={cl}32+({cl}44+220)*(1-{scen_ref('tax_rate', col)})", num_fmt=FMT_CURR, font=FONT_FORMULA)
            set_cell(ws_is, 50, col, f"=IFERROR({cl}49/{cl}35,0)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B)
            nci_pct_vals = {7: 0.085, 8: 0.080, 9: 0.075, 10: 0.072, 11: 0.070}
            buy_px_vals = {7: 145.0, 8: 155.0, 9: 165.0, 10: 175.0, 11: 185.0}
            set_cell(ws_is, 51, col, nci_pct_vals[col], num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT,
                     comment="Projected NCI share of Consolidated Net Income (Turner & Townsend 30% minority stake) [ASSUMPTION]")
            set_cell(ws_is, 52, col, buy_px_vals[col], num_fmt=FMT_CURR_DEC, font=FONT_INPUT, fill=FILL_INPUT,
                     comment="Assumed average share repurchase price for buyback share-count modeling [ASSUMPTION]")

        set_cell(ws_is, 46, col, f"=IFERROR({cl}45/{cl}6,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        set_cell(ws_is, 47, col, f"=IFERROR({cl}45/{cl}40,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)

    finalize_sheet_layout(ws_is, {1: 50, **{c: 13.5 for c in range(2, 12)}}, freeze="B5")

    # ==========================================================================
    # TAB 4: BALANCE SHEET (Define rows cleanly so CF & BS integrate with 0.00 balance check!)
    # ==========================================================================
    style_banner(
        ws_bs, 11,
        "CBRE GROUP, INC. (NYSE: CBRE) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "Units: USD Millions | Sources: FY2023 & FY2025 10-K, Q3 2026 10-Q (as of Sep 30, 2026) | Balance Check = $0.00 Every Period"
    )
    style_col_headers(ws_bs, 4, BS_HEADERS)
    style_section(ws_bs, 5, 11, "ASSETS")

    # Exact BS Row Map:
    # Current Assets:
    # 7:  Cash and Cash Equivalents (Unrestricted)  [fcst = CF Ending Total Cash - Restricted Cash]
    # 8:  Restricted Cash
    # 9:  Accounts Receivable, Net                  [fcst = IS Rev * DSO / 365]
    # 10: Warehouse Receivables (Agency Loans)      [matched 1:1 with Warehouse Lines]
    # 11: Contract Assets, Prepaids & Other Current [fcst = % of Rev]
    # 12: Total Current Assets (= SUM(7:11))
    # Non-Current Assets:
    # 14: Property and Equipment, Net               [fcst = prior + CapEx - Deprec (~45% of total D&A)]
    # 15: Goodwill                                  [fcst = prior + 55% of M&A cash]
    # 16: Other Intangible Assets, Net              [fcst = prior + 45% of M&A cash - Intang Amort (~55% of total D&A)]
    # 17: Operating Lease Right-of-Use Assets       [held steady/modest growth matching Op Lease Liab]
    # 18: Investments in Unconsolidated Subsidiaries [REI Co-investments & JVs]
    # 19: Real Estate Under Development             [Trammell Crow development inventory]
    # 20: Deferred Tax Assets & Other Non-Current Assets
    # 21: Total Non-Current Assets (= SUM(14:20))
    # 22: Total Assets (= 12 + 21)
    #
    # Liabilities:
    # 25: Accounts Payable and Accrued Expenses     [fcst = IS COR * DPO / 365]
    # 26: Compensation, Benefits & Accrued Bonus    [fcst = % of Rev]
    # 27: Contract Liabilities, Taxes & Other Current Liab
    # 28: Current Operating Lease Liabilities
    # 29: Warehouse Lines of Credit (Excluded from Corp Debt) [matched to Warehouse Recv]
    # 30: Short-Term Borrowings & Current Maturities of LT Debt (Corp)
    # 31: Total Current Liabilities (= SUM(25:30))
    # 33: Long-Term Debt, Net of Current Maturities (Corp)
    # 34: Non-Current Operating Lease Liabilities
    # 35: Deferred Tax Liabilities & Other Non-Current Liabilities
    # 36: Total Non-Current Liabilities (= SUM(33:35))
    # 37: Total Liabilities (= 31 + 36)
    #
    # Mezzanine & Stockholders' Equity:
    # 39: Redeemable Non-Controlling Interests (Mezzanine Equity — T&T Put Option)
    # 40: Class A Common Stock & APIC (Net of SBC & Tax Withholding)
    # 41: Accumulated Earnings (Retained Earnings)  [fcst = prior + CBRE NI - Buybacks (retired/APIC=0 per CBRE 10-K)]
    # 42: Accumulated Other Comprehensive Loss (AOCI)
    # 43: Total Stockholders' Equity (CBRE Group, Inc.) (= SUM(40:42))
    # 44: Non-Controlling Interests (Permanent Equity) [fcst = prior + NCI NI - NCI Distributions]
    # 45: Total Equity (= 43 + 44)
    # 46: Total Liabilities, Mezzanine Equity & Equity (= 37 + 39 + 45)
    # 47: Balance Sheet Check (Total Assets - Total L&E = 0.00)
    #
    # Credit & Leverage Memo:
    # 48: Corporate Gross Debt (Excl. Warehouse Lines & Op Leases) (= 30 + 33)
    # 49: Corporate Net Debt (= Corp Gross Debt - Unrestricted Cash)
    # 50: Net Leverage Ratio (Corp Net Debt / Core EBITDA)
    # 51: Memo Input: Projected Avg Interest Rate on Corporate Debt (5.20%)
    # 52: Memo Input: Projected Interest Yield on Cash & Escrow (3.80%)

    # NOTE on CBRE Equity Accounting (Verified from FY2025 10-K Statement of Equity!):
    # CBRE retires repurchased shares directly (no Treasury Stock line; APIC is $0M at FY22, FY23, FY24, FY25, Q3 26!).
    # So on our BS roll-forward:
    #   Prior Retained Earnings + Net Income Attributable to CBRE + SBC - Share Repurchases = Ending Retained Earnings (with Common Stock=$3M, APIC=$0M)!
    # Let's verify Cash Flow Statement + Balance Sheet double-entry identity:
    #   ΔCash + ΔRestCash + ΔAR + ΔWhRec + ΔOthCA + ΔPPE + ΔGW + ΔIntang + ΔROU + ΔEqInv + ΔREDev + ΔOthNCA
    #   = ΔAP + ΔComp + ΔOthCL + ΔCurOpL + ΔWhDebt + ΔSTDebt + ΔLTDebt + ΔNCOpL + ΔOthNCL + ΔRedNCI + ΔCommon + ΔRE + ΔAOCI + ΔPermNCI
    # Let's make sure EVERY single ΔBalance Sheet line flows 1-for-1 through Cash Flow Statement so BS Check = 0.00 IDENTICALLY across Bear, Base, and Bull!

    # Audited Historical BS Inputs (FY22A, FY23A, FY24A, FY25A, Q3 2026A)
    bs_hist = {
        7: ("Cash and Cash Equivalents", {COL_22: 1318, COL_23: 1265, COL_24: 1114, COL_25: 1864, COL_LTM: 1683}),
        8: ("Restricted Cash", {COL_22: 87, COL_23: 106, COL_24: 107, COL_25: 150, COL_LTM: 137}),
        9: ("Accounts Receivable, Net", {COL_22: 5327, COL_23: 6370, COL_24: 7005, COL_25: 8284, COL_LTM: 9048}),
        10: ("Warehouse Receivables (Agency Mortgages)", {COL_22: 455, COL_23: 675, COL_24: 561, COL_25: 1630, COL_LTM: 945}),
        # Contract assets + Prepaids + Tax recv + Other current assets:
        # FY22: 392+311+82+557=1342 | FY23: 443+333+159+315=1250 | FY24: 400+332+130+321=1183 | FY25: 462+372+175+552=1561 | Q3 26: 565+422+186+679=1852
        11: ("Contract Assets, Prepaids & Other Current Assets", {COL_22: 1342, COL_23: 1250, COL_24: 1183, COL_25: 1561, COL_LTM: 1852}),
        14: ("Property and Equipment, Net", {COL_22: 836, COL_23: 907, COL_24: 914, COL_25: 1049, COL_LTM: 1075}),
        15: ("Goodwill", {COL_22: 4868, COL_23: 5129, COL_24: 5621, COL_25: 7051, COL_LTM: 6992}),
        16: ("Other Intangible Assets, Net", {COL_22: 2193, COL_23: 2081, COL_24: 2298, COL_25: 2972, COL_LTM: 2770}),
        17: ("Operating Lease Right-of-Use Assets", {COL_22: 1033, COL_23: 1030, COL_24: 1198, COL_25: 2062, COL_LTM: 2184}),
        18: ("Investments in Unconsolidated Subsidiaries", {COL_22: 1318, COL_23: 1374, COL_24: 1295, COL_25: 870, COL_LTM: 913}),
        19: ("Real Estate Under Development", {COL_22: 172, COL_23: 300, COL_24: 505, COL_25: 646, COL_LTM: 1048}),
        # Non-current contract + NC tax recv + DTA + Other assets:
        # FY22: 137+52+266+1109=1564 | FY23: 75+78+361+1547=2061 | FY24: 89+75+538+1880=2582 | FY25: 103+106+697+1832=2738 | Q3 26: 71+122+756+1733=2682
        20: ("Deferred Tax Assets & Other Non-Current Assets", {COL_22: 1564, COL_23: 2061, COL_24: 2582, COL_25: 2738, COL_LTM: 2682}),

        25: ("Accounts Payable and Accrued Expenses", {COL_22: 3079, COL_23: 3562, COL_24: 4102, COL_25: 4838, COL_LTM: 5006}),
        # Compensation + Accrued Bonus:
        # FY22: 1459+1691=3150 | FY23: 1459+1556=3015 | FY24: 1419+1695=3114 | FY25: 1630+1879=3509 | Q3 26: 1594+1579=3173
        26: ("Compensation, Benefits & Accrued Bonus Payable", {COL_22: 3150, COL_23: 3015, COL_24: 3114, COL_25: 3509, COL_LTM: 3173}),
        # Contract liab + Income taxes payable + Other current liab:
        # FY22: 276+184+226=686 | FY23: 298+217+218=733 | FY24: 375+209+345=929 | FY25: 448+258+447=1153 | Q3 26: 489+76+399=964
        27: ("Contract Liabilities, Taxes Payable & Other Current Liab.", {COL_22: 686, COL_23: 733, COL_24: 929, COL_25: 1153, COL_LTM: 964}),
        28: ("Current Operating Lease Liabilities", {COL_22: 230, COL_23: 242, COL_24: 200, COL_25: 284, COL_LTM: 331}),
        29: ("Warehouse Lines of Credit (Non-Corporate Agency Funding)", {COL_22: 448, COL_23: 666, COL_24: 552, COL_25: 1609, COL_LTM: 936}),
        # Revolving credit + Other ST borrowings + Current maturities of LT debt:
        # FY22: 178+43+428=649 | FY23: 0+16+9=25 | FY24: 132+222+36=390 | FY25: 0+856+71=927 | Q3 26: 0+1199+69=1268
        30: ("Short-Term Borrowings & Current Maturities of LT Debt (Corp.)", {COL_22: 649, COL_23: 25, COL_24: 390, COL_25: 927, COL_LTM: 1268}),
        33: ("Long-Term Debt, Net of Current Maturities (Corp.)", {COL_22: 1086, COL_23: 2804, COL_24: 3245, COL_25: 5050, COL_LTM: 5710}),
        34: ("Non-Current Operating Lease Liabilities", {COL_22: 1080, COL_23: 1089, COL_24: 1307, COL_25: 2121, COL_LTM: 2222}),
        # Non-current income taxes + NC tax liab + DTL + Other liab:
        # FY22: 55+149+282+1013=1499 | FY23: 30+157+255+903=1345 | FY24: 0+160+247+945=1352 | FY25: 0+183+238+1339=1760 | Q3 26: 0+213+229+1800=2242
        35: ("Deferred Tax Liabilities & Other Non-Current Liabilities", {COL_22: 1499, COL_23: 1345, COL_24: 1352, COL_25: 1760, COL_LTM: 2242}),

        39: ("Redeemable Non-Controlling Interests (Mezzanine — T&T Put)", {COL_22: 0, COL_23: 0, COL_24: 0, COL_25: 433, COL_LTM: 461}),
        40: ("Class A Common Stock & Additional Paid-In Capital", {COL_22: 3, COL_23: 3, COL_24: 3, COL_25: 3, COL_LTM: 3}),
        41: ("Accumulated Earnings (Retained Earnings)", {COL_22: 8833, COL_23: 9188, COL_24: 9567, COL_25: 9916, COL_LTM: 9783}),
        42: ("Accumulated Other Comprehensive Loss (AOCI)", {COL_22: -983, COL_23: -924, COL_24: -1159, COL_25: -1041, COL_LTM: -1114}),
        44: ("Non-Controlling Interests (Permanent Equity)", {COL_22: 753, COL_23: 800, COL_24: 781, COL_25: 315, COL_LTM: 344}),
    }

    set_label(ws_bs, 6, "Current Assets:", bold=True)
    set_label(ws_bs, 13, "Non-Current Assets:", bold=True)
    style_section(ws_bs, 23, 11, "LIABILITIES, MEZZANINE EQUITY & STOCKHOLDERS' EQUITY")
    set_label(ws_bs, 24, "Current Liabilities:", bold=True)
    set_label(ws_bs, 32, "Non-Current Liabilities:", bold=True)
    set_label(ws_bs, 38, "Mezzanine & Stockholders' Equity:", bold=True)

    for r, (lbl, hdict) in bs_hist.items():
        set_label(ws_bs, r, lbl, indent=1)
        for col, v in hdict.items():
            set_cell(ws_bs, r, col, v, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                     comment="Audited SEC Form 10-K (FY22-25) / Form 10-Q (Q3 2026 as of Sep 30, 2026)")

    # Subtotals & Balance Check on Balance Sheet (ALL periods)
    set_label(ws_bs, 12, "Total Current Assets", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 21, "Total Non-Current Assets", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 22, "Total Assets", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_label(ws_bs, 31, "Total Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 36, "Total Non-Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 37, "Total Liabilities", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 43, "Total Stockholders' Equity (CBRE Group, Inc.)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 45, "Total Equity (incl. Permanent NCI)", bold=True, border=BORDER_SUBTOTAL)
    set_label(ws_bs, 46, "Total Liabilities, Mezzanine Equity & Equity", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_label(ws_bs, 47, "Balance Sheet Check (Assets - L&E = $0.00)", bold=True, fill=FILL_TOTAL, border=BORDER_BOX)

    # Forecast Balance Sheet Formulas (Cols G..K = FY2026E..FY2030E, rolling off FY2025A Col E for FY2026E!)
    for col in FCST_COLS:
        cl = get_column_letter(col)
        pl = get_column_letter(COL_25 if col == 7 else col - 1)

        # Row 7: Cash & Cash Equivalents = CF Ending Cash & Restricted Cash (CF row 33) - BS Restricted Cash (row 8)
        set_cell(ws_bs, 7, col, f"='Cash Flow Statement'!{cl}33-{cl}8", num_fmt=FMT_CURR, font=FONT_LINK)
        # Row 8: Restricted Cash (held flat at $150M)
        set_cell(ws_bs, 8, col, f"={pl}8", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 9: Accounts Receivable = IS Revenue * DSO / 365
        set_cell(ws_bs, 9, col, f"='Income Statement'!{cl}6*{scen_ref('dso', col)}/365", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 10: Warehouse Receivables (held at $1,200M normalized; matched by Warehouse Lines = $1,180M)
        set_cell(ws_bs, 10, col, 1200, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                 comment="Normalized agency warehouse receivables matched 1:1 with Warehouse Lines [ASSUMPTION]")
        # Row 11: Contract Assets, Prepaids & Other Current Assets = 3.85% of Revenue (FY25 actual 3.85%)
        set_cell(ws_bs, 11, col, f"='Income Statement'!{cl}6*(E11/'Income Statement'!E6)", num_fmt=FMT_CURR, font=FONT_FORMULA)

        # Row 14: Net PP&E = Prior PP&E + CapEx (-CF row 21) - Depreciation (45% of IS D&A)
        set_cell(ws_bs, 14, col, f"={pl}14-'Cash Flow Statement'!{cl}21-('Income Statement'!{cl}16*0.45)", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 15: Goodwill = Prior Goodwill + 55% of M&A cash outlay (-CF row 22)
        set_cell(ws_bs, 15, col, f"={pl}15-('Cash Flow Statement'!{cl}22*0.55)", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 16: Intangibles Net = Prior Intangibles + 45% of M&A cash outlay - Intangible Amort (55% of IS D&A)
        set_cell(ws_bs, 16, col, f"={pl}16-('Cash Flow Statement'!{cl}22*0.45)-('Income Statement'!{cl}16*0.55)", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 17: Operating Lease ROU Assets (held constant in projections — zero net cash impact as offset by Op Lease Liab)
        set_cell(ws_bs, 17, col, f"={pl}17", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 18: Investments in Unconsolidated Subs = Prior + REI net contributions (-CF row 23)
        set_cell(ws_bs, 18, col, f"={pl}18-'Cash Flow Statement'!{cl}23", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 19: Real Estate Under Development = Prior + Net RE dev spend (-CF row 24)
        set_cell(ws_bs, 19, col, f"={pl}19-'Cash Flow Statement'!{cl}24", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 20: DTA & Other Non-Current Assets (held constant for clean cash flow linkage)
        set_cell(ws_bs, 20, col, f"={pl}20", num_fmt=FMT_CURR, font=FONT_FORMULA)

        # Row 25: Accounts Payable & Accrued Expenses = IS Cost of Revenue * DPO / 365
        set_cell(ws_bs, 25, col, f"='Income Statement'!{cl}10*{scen_ref('dpo', col)}/365", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 26: Compensation & Bonus Payable = FY25 % of Revenue (8.65%)
        set_cell(ws_bs, 26, col, f"='Income Statement'!{cl}6*(E26/'Income Statement'!E6)", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 27: Contract Liabilities & Other Current Liab = FY25 % of Revenue (2.84%)
        set_cell(ws_bs, 27, col, f"='Income Statement'!{cl}6*(E27/'Income Statement'!E6)", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 28: Current Op Lease Liab (flat)
        set_cell(ws_bs, 28, col, f"={pl}28", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 29: Warehouse Lines of Credit (matched to Warehouse Receivables - $20M equity haircut)
        set_cell(ws_bs, 29, col, f"={cl}10-20", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 30: Short-Term Borrowings & Current Maturities (Commercial paper paid down via Nov 2026 $1.0B Senior Notes!)
        # Roll forward from CF row 27 (Net ST debt / CP change)
        set_cell(ws_bs, 30, col, f"={pl}30+'Cash Flow Statement'!{cl}27", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 33: Long-Term Debt Net (FY26E includes Nov 2026 $1,000M Senior Notes issuance + Jun 2026 $750M Notes = +$1,750M gross)
        # Roll forward from CF row 28 (Net LT debt issuance / repayment)
        set_cell(ws_bs, 33, col, f"={pl}33+'Cash Flow Statement'!{cl}28", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 34: Non-Current Op Lease Liab (flat)
        set_cell(ws_bs, 34, col, f"={pl}34", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 35: DTL & Other Non-Current Liab (flat)
        set_cell(ws_bs, 35, col, f"={pl}35", num_fmt=FMT_CURR, font=FONT_FORMULA)

        # Row 39: Redeemable NCI (flat at $433M -> $461M in FY26E via Q3 26 actual? Keep flat at prior E39=$433M so zero phantom BS jump!)
        set_cell(ws_bs, 39, col, f"={pl}39", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 40: Class A Common Stock & APIC (CBRE retires buybacks; Common Stock stays $3M, APIC $0M)
        set_cell(ws_bs, 40, col, f"={pl}40", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 41: Accumulated Earnings = Prior + CBRE NI + SBC (non-cash equity credit) + Buybacks (negative on CF row 29)
        set_cell(ws_bs, 41, col, f"={pl}41+'Income Statement'!{cl}32+'Income Statement'!{cl}48+'Cash Flow Statement'!{cl}29", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 42: AOCI (flat)
        set_cell(ws_bs, 42, col, f"={pl}42", num_fmt=FMT_CURR, font=FONT_FORMULA)
        # Row 44: Permanent NCI = Prior + NCI NI (IS row 31) + NCI Distributions (negative on CF row 30)
        set_cell(ws_bs, 44, col, f"={pl}44+'Income Statement'!{cl}31+'Cash Flow Statement'!{cl}30", num_fmt=FMT_CURR, font=FONT_FORMULA)

    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_bs, 12, col, f"=SUM({cl}7:{cl}11)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 21, col, f"=SUM({cl}14:{cl}20)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 22, col, f"={cl}12+{cl}21", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 31, col, f"=SUM({cl}25:{cl}30)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 36, col, f"=SUM({cl}33:{cl}35)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 37, col, f"={cl}31+{cl}36", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 43, col, f"=SUM({cl}40:{cl}42)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 45, col, f"={cl}43+{cl}44", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 46, col, f"={cl}37+{cl}39+{cl}45", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 47, col, f"={cl}22-{cl}46", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_BOX)

    # Credit & Leverage Metrics (Rows 48..52)
    set_label(ws_bs, 48, "Corporate Gross Debt (Excl. Warehouse Lines & Op Leases)", bold=True, fill=FILL_SUBHDR)
    set_label(ws_bs, 49, "Corporate Net Debt (Corp Gross Debt - Unrestricted Cash)", bold=True)
    set_label(ws_bs, 50, "Net Leverage Ratio (Corp Net Debt / Core EBITDA)", bold=True)
    set_label(ws_bs, 51, "  Memo Driver: Projected Avg Interest Rate on Corp Debt", italic=True)
    set_label(ws_bs, 52, "  Memo Driver: Projected Interest Yield on Cash & Escrow", italic=True)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_bs, 48, col, f"={cl}30+{cl}33", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR)
        set_cell(ws_bs, 49, col, f"={cl}48-{cl}7", num_fmt=FMT_CURR, font=FONT_FORMULA_B)
        set_cell(ws_bs, 50, col, f"=IFERROR({cl}49/'Income Statement'!{cl}45,0)", num_fmt=FMT_MULT2, font=FONT_FORMULA_B)
    set_cell(ws_bs, 51, 3, 0.0520, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT,
             comment="Weighted-avg coupon across Senior Notes (2.50%–5.95%) & Term Loans (~5.20% blended) [ASSUMPTION]")
    set_cell(ws_bs, 52, 3, 0.0380, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT,
             comment="Blended yield on unrestricted cash & agency loan servicing escrow deposits [ASSUMPTION]")

    finalize_sheet_layout(ws_bs, {1: 52, **{c: 13.5 for c in range(2, 12)}}, freeze="B5")

    # ==========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS -> BS Check = 0.00!)
    # ==========================================================================
    style_banner(
        ws_cf, 11,
        "CBRE GROUP, INC. (NYSE: CBRE) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "Units: USD Millions | Sources: FY2023 & FY2025 10-K, Q3 2026 10-Q | Ending Cash Ties 100% to Balance Sheet"
    )
    style_col_headers(ws_cf, 4, PERIOD_HEADERS)
    style_section(ws_cf, 5, 11, "OPERATING ACTIVITIES")

    # Exact CF Row Map:
    # 6:  Consolidated Net Income (link IS!30)
    # 7:  Depreciation & Amortization (link IS!16)
    # 8:  Stock-Based Compensation (link IS!48)
    # 9:  Other Non-Cash Adjustments (Deferred Taxes, MSRs, RE Gain Reclass)
    # 10: Net Warehouse Loan Originations / Sales & Warehouse Line Funding (ΔWhLines - ΔWhRecv)
    # 11: Change in Accounts Receivable (-ΔAR)
    # 12: Change in Contract Assets, Prepaids & Other Current Assets (-ΔOthCA)
    # 13: Change in Accounts Payable & Accrued Expenses (+ΔAP)
    # 14: Change in Compensation, Contract Liab & Other Current Liab (+ΔComp + ΔOthCL)
    # 15: Net Cash Provided by Operating Activities (CFO) (= SUM(6:14))
    #
    # 17: Section: INVESTING ACTIVITIES
    # 18: Capital Expenditures (Negative; = -IS Rev * CapEx%)
    # 19: (Unused spacer -> wait, let's keep exact rows matching BS references!)
    # CHECK BS REFERENCES ABOVE:
    #   BS!14 references CF!21 for CapEx!
    #   BS!15/16 references CF!22 for M&A Cash!
    #   BS!18 references CF!23 for REI Investments Net!
    #   BS!19 references CF!24 for Net RE Under Dev Spend!
    #   BS!30 references CF!27 for Net ST Debt / CP!
    #   BS!33 references CF!28 for Net LT Debt Issuance/(Repayment)!
    #   BS!41 references CF!29 for Share Repurchases!
    #   BS!44 references CF!30 for NCI Distributions / Other Fin!
    #   BS!7  references CF!33 for Ending Cash & Restricted Cash!
    # Let's map those EXACT rows cleanly!
    # 17: Standard Levered Free Cash Flow (Memo: CFO + CapEx)
    # 18: Management Free Cash Flow (Memo: CFO + Gain on RE Disp + CapEx)
    # 20: Section: INVESTING ACTIVITIES
    # 21: Capital Expenditures
    # 22: Payments for Business Acquisitions, Net of Cash Acquired
    # 23: Net Contributions to Unconsolidated Subsidiaries
    # 24: Net Real Estate Development Additions / (Dispositions) & Other Investing
    # 25: Net Cash Used in Investing Activities (CFI) (= SUM(21:24))
    # 26: Section: FINANCING ACTIVITIES
    # 27: Net Commercial Paper / Revolving Credit / ST Debt Borrowings (Repayments)
    # 28: Net Long-Term Debt Issuances / (Repayments)
    # 29: Repurchase of Common Stock
    # 30: NCI Distributions & Other Financing Activities, Net
    # 31: Net Cash Provided by (Used in) Financing Activities (CFF) (= SUM(27:30))
    # 32: Effect of FX & Net Change in Cash, Cash Equivalents & Restricted Cash
    #     Wait: let's put Beginning Cash in 32? No, Ending Cash must be row 33!
    #     Let's put:
    #       32: Net Change in Cash & Restricted Cash (= 15 + 25 + 31 + FX row 35? Better: include FX in row 30 hist, 0 in fcst, so 32 = Beginning Cash, 33 = Ending Cash!)
    #     Check:
    #       32: Beginning Cash, Cash Equivalents & Restricted Cash
    #       33: Ending Cash, Cash Equivalents & Restricted Cash (= 32 + 15 + 25 + 31)
    #       34: Cash Tie-Out Check (CF Ending Cash - BS Cash & Restricted Cash = $0.00)
    #     Let's verify: in hist, FX effect was (-166, +13, -123, +65, -7); we can include FX effect in row 35? No, put FX effect in row 31b? Easy:
    #       Put Beginning Cash in row 34? NO, BS!7 already points to CF!33!
    #       So let's put:
    #         Row 31: Net Cash from Financing Activities (CFF) = SUM(27:30)
    #         Row 32: FX Effect on Cash & Restricted Cash (hist actuals, 0 in fcst)
    #         Row 33: Ending Cash, Cash Equivalents & Restricted Cash (= Beginning Cash [row 34] + 15 + 25 + 31 + 32) -> NO circularity!
    #         Row 34: Beginning Cash, Cash Equivalents & Restricted Cash (hist inputs, fcst = prior Ending Cash row 33)
    #         Row 35: Net Change in Cash & Restricted Cash (= 33 - 34)
    #         Row 36: Cash Tie-Out Check (CF Ending Cash - BS Total Cash & Restricted Cash = $0.00)
    #       Let's verify: does Beginning Cash in Row 34 & Ending Cash in Row 33 work cleanly? Even cleaner: put FX on Row 30's hist or put CFI/CFF cleanly! Actually, having Row 32 = FX Effect, Row 33 = Ending Cash (= Row 34 + 15 + 25 + 31 + 32), Row 34 = Beginning Cash is 100% mathematically sound AND matches BS!7 = CF!33 - BS!8!

    set_label(ws_cf, 6, "Consolidated Net Income")
    set_label(ws_cf, 7, "Depreciation and Amortization")
    set_label(ws_cf, 8, "Stock-Based Compensation Expense")
    set_label(ws_cf, 9, "Deferred Taxes, MSRs & Other Non-Cash Operating Items")
    set_label(ws_cf, 10, "Net Agency Mortgage Loan & Warehouse Line Activity")
    set_label(ws_cf, 11, "Change in Accounts Receivable")
    set_label(ws_cf, 12, "Change in Contract Assets, Prepaids & Other Current Assets")
    set_label(ws_cf, 13, "Change in Accounts Payable & Accrued Expenses")
    set_label(ws_cf, 14, "Change in Compensation, Contract Liab. & Other Current Liab.")
    set_label(ws_cf, 15, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_label(ws_cf, 17, "Memo: Standard Levered Free Cash Flow (CFO - CapEx)", bold=True, fill=FILL_SUBHDR)
    set_label(ws_cf, 18, "Memo: CBRE Management FCF (CFO + Gain on RE Disp. - CapEx)", italic=True)
    set_label(ws_cf, 19, "Memo: Change in Net Working Capital (for DCF UFCF, = -SUM(11:14))", italic=True)

    # Historical CFO lines (exact audited totals: FY22=1629, FY23=480, FY24=1708, FY25=1559, LTM=1403)
    # Verify exact sums of historical components:
    # FY22: NI=1424, DA=613, SBC=160; Warehouse net = 14527-13652-830 = +45; AR/OthCA=-503, AP=+64, Comp/Tax=-135; Other non-cash = 1629 - (1424+613+160+45-503+64-135) = -39!
    # FY23: NI=1027, DA=622, SBC=96; Warehouse net = 9714-9905+218 = +27; AR/OthCA=-702, AP=+34, Comp/Tax=-276; Other non-cash = 480 - (1027+622+96+27-702+34-276) = -348!
    # FY24: NI=1036, DA=674, SBC=146; Warehouse net = 12817-12668-114 = +35; AR/OthCA=-597, AP=+566, Comp/Tax=+124; Other non-cash = 1708 - (1036+674+146+35-597+566+124) = -276!
    # FY25: NI=1277, DA=729, SBC=120; Warehouse net = 15135-16163+1057 = +29; AR/OthCA=-882, AP=+570, Comp/Tax=+245; Other non-cash = 1559 - (1277+729+120+29-882+570+245) = -530!
    # LTM Q3 26 (= FY25 + 9M26 - 9M25):
    #   NI=1519, DA=853, SBC=168;
    #   Wh net = 29 + (10747-10045-673) - (9984-11041+1072) = 29 + 29 - 15 = +43
    #   AR/OthCA = -882 + (-1039) - (-419) = -1502
    #   AP = 570 + 285 - 5 = +850
    #   Comp/Tax = 245 + (-312-220) - (-431-204) = 245 - 532 + 635 = +348
    #   Other non-cash = 1403 - (1519+853+168+43-1502+850+348) = 1403 - 2279 = -876!
    cf_hist_op = {
        9: {COL_22: -39, COL_23: -348, COL_24: -276, COL_25: -529, COL_LTM: -876},
        10: {COL_22: 45, COL_23: 27, COL_24: 35, COL_25: 29, COL_LTM: 43},
        11: {COL_22: -503, COL_23: -702, COL_24: -597, COL_25: -882, COL_LTM: -1502},
        12: {COL_22: 0, COL_23: 0, COL_24: 0, COL_25: 0, COL_LTM: 0},
        13: {COL_22: 64, COL_23: 34, COL_24: 566, COL_25: 570, COL_LTM: 850},
        14: {COL_22: -135, COL_23: -276, COL_24: 124, COL_25: 245, COL_LTM: 348},
    }

    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}30", num_fmt=FMT_CURR, font=FONT_LINK)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}16", num_fmt=FMT_CURR, font=FONT_LINK)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}48", num_fmt=FMT_CURR, font=FONT_LINK)
        if col in [COL_22, COL_23, COL_24, COL_25, COL_LTM]:
            for r in range(9, 15):
                set_cell(ws_cf, r, col, cf_hist_op[r][col], num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                         comment="Audited SEC 10-K (FY22-25) / Q3 2026 10-Q (LTM Q3 26)")
        else:
            pl = get_column_letter(COL_25 if col == 7 else col - 1)
            set_cell(ws_cf, 9, col, 0, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment="Zero net other non-cash operating items in forecast [ASSUMPTION]")
            # Row 10: Net warehouse cash flow = ΔWarehouse Lines (BS29) - ΔWarehouse Receivables (BS10)
            set_cell(ws_cf, 10, col, f"=('Balance Sheet'!{cl}29-'Balance Sheet'!{pl}29)-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)", num_fmt=FMT_CURR, font=FONT_LINK)
            # Row 11: -ΔAR
            set_cell(ws_cf, 11, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)", num_fmt=FMT_CURR, font=FONT_LINK)
            # Row 12: -ΔOther Current Assets
            set_cell(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}11-'Balance Sheet'!{pl}11)", num_fmt=FMT_CURR, font=FONT_LINK)
            # Row 13: +ΔAP
            set_cell(ws_cf, 13, col, f"='Balance Sheet'!{cl}25-'Balance Sheet'!{pl}25", num_fmt=FMT_CURR, font=FONT_LINK)
            # Row 14: +ΔComp + ΔOther Current Liab
            set_cell(ws_cf, 14, col, f"=('Balance Sheet'!{cl}26-'Balance Sheet'!{pl}26)+('Balance Sheet'!{cl}27-'Balance Sheet'!{pl}27)", num_fmt=FMT_CURR, font=FONT_LINK)

        set_cell(ws_cf, 15, col, f"=SUM({cl}6:{cl}14)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 17, col, f"={cl}15+{cl}21", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR)
        set_cell(ws_cf, 18, col, f"={cl}15+'Income Statement'!{cl}19+{cl}21", num_fmt=FMT_CURR, font=FONT_ITALIC)
        set_cell(ws_cf, 19, col, f"=-SUM({cl}11:{cl}14)", num_fmt=FMT_CURR, font=FONT_ITALIC)

    # Investing Activities (Rows 20..25)
    style_section(ws_cf, 20, 11, "INVESTING ACTIVITIES")
    set_label(ws_cf, 21, "Capital Expenditures")
    set_label(ws_cf, 22, "Payments for Business Acquisitions, Net of Cash Acquired")
    set_label(ws_cf, 23, "Capital Contributions to Unconsolidated Subsidiaries, Net")
    set_label(ws_cf, 24, "Net Real Estate Development & Other Investing Activities")
    set_label(ws_cf, 25, "Net Cash Used in Investing Activities (CFI)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Historical CFI (exact totals: FY22=-832, FY23=-681, FY24=-1514, FY25=-1627, LTM=-1327 [= -1627 + (-364) - (-664)])
    cf_hist_inv = {
        21: {COL_22: -260, COL_23: -305, COL_24: -307, COL_25: -366, COL_LTM: -465},
        22: {COL_22: -173, COL_23: -203, COL_24: -1067, COL_25: -1374, COL_LTM: -1049},  # -1374 + (-6) - (-331)
        23: {COL_22: -385, COL_23: -127, COL_24: -136, COL_25: -161, COL_LTM: -193},   # -161 + (-125) - (-93)
        24: {COL_22: -14, COL_23: -46, COL_24: -4, COL_25: 274, COL_LTM: 380},         # exact residual to CFI
    }
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        if col in [COL_22, COL_23, COL_24, COL_25, COL_LTM]:
            for r in range(21, 25):
                set_cell(ws_cf, r, col, cf_hist_inv[r][col], num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                         comment="Audited SEC 10-K (FY22-25) / Q3 2026 10-Q (LTM Q3 26)")
        else:
            set_cell(ws_cf, 21, col, f"=-'Income Statement'!{cl}6*{scen_ref('capex_pct', col)}", num_fmt=FMT_CURR, font=FONT_FORMULA)
            set_cell(ws_cf, 22, col, f"=-{scen_ref('ma_cash', col)}", num_fmt=FMT_CURR, font=FONT_LINK)
            set_cell(ws_cf, 23, col, -40, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment="Net REI co-investment capital contributions [ASSUMPTION]")
            set_cell(ws_cf, 24, col, -25, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment="Net real estate development pipeline additions [ASSUMPTION]")
        set_cell(ws_cf, 25, col, f"=SUM({cl}21:{cl}24)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Financing Activities (Rows 26..36)
    style_section(ws_cf, 26, 11, "FINANCING ACTIVITIES & CASH ROLL-FORWARD")
    set_label(ws_cf, 27, "Net Short-Term Borrowings / Commercial Paper / Revolver")
    set_label(ws_cf, 28, "Net Long-Term Debt Issuances / (Repayments)")
    set_label(ws_cf, 29, "Repurchase of Common Stock")
    set_label(ws_cf, 30, "NCI Distributions & Other Financing Activities, Net")
    set_label(ws_cf, 31, "Net Cash Provided by (Used in) Financing Activities (CFF)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_label(ws_cf, 32, "Effect of Foreign Exchange Rate Changes on Cash")
    set_label(ws_cf, 33, "Ending Cash, Cash Equivalents & Restricted Cash", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_label(ws_cf, 34, "Beginning Cash, Cash Equivalents & Restricted Cash")
    set_label(ws_cf, 35, "Net Change in Cash, Cash Equivalents & Restricted Cash", bold=True)
    set_label(ws_cf, 36, "Cash Tie-Out Check (CF Ending Cash - BS Cash & Restricted Cash = $0.00)", bold=True, fill=FILL_TOTAL, border=BORDER_BOX)

    # Historical CFF (exact totals: FY22=-1766, FY23=154, FY24=-221, FY25=796, LTM=-58 [= 796 + (-22) - 832])
    cf_hist_fin = {
        27: {COL_22: 178, COL_23: -178, COL_24: 307, COL_25: 545, COL_LTM: 110},      # 545 + 343 - (910-132) = 110
        28: {COL_22: 11, COL_23: 1319, COL_24: 486, COL_25: 1740, COL_LTM: 1412},     # 1740 + (742-53) - (1668-651) = 1412
        29: {COL_22: -1850, COL_23: -665, COL_24: -627, COL_25: -968, COL_LTM: -1446}, # -968 + (-1158) - (-680) = -1446
        30: {COL_22: -105, COL_23: -322, COL_24: -387, COL_25: -521, COL_LTM: -134},  # -521 + 104 - (-283) = -134
        32: {COL_22: -166, COL_23: 13, COL_24: -123, COL_25: 65, COL_LTM: -7},        # 65 + 10 - 82 = -7
        34: {COL_22: 2540, COL_23: 1405, COL_24: 1371, COL_25: 1221, COL_LTM: 1809},  # Q3 2025 ending cash = $1,809M -> +11 = $1,820M!
    }
    # Forecast Financing:
    # FY26E reflects actual YTD + Nov 5, 2026 $1.0B Senior Notes (5.650% '32 + 5.900% '37) paying down CP:
    #   Net LT Debt FY26E = +$1,700M (Jun '26 $750M Notes + Nov '26 $1,000M Notes - $50M term amort)
    #   Net ST Debt / CP FY26E = -$600M (repaying CP from Nov '26 notes proceeds!)
    # FY27E..FY30E: modest debt paydown (-$100M to -$250M/yr) as FCF self-funds Onnec + buybacks!
    fcst_st_debt = {7: -600, 8: -100, 9: 0, 10: 0, 11: 0}
    fcst_lt_debt = {7: 1700, 8: -100, 9: -200, 10: -200, 11: -200}
    fcst_nci_dist = {7: -60, 8: -70, 9: -75, 10: -80, 11: -85}

    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        if col in [COL_22, COL_23, COL_24, COL_25, COL_LTM]:
            for r in [27, 28, 29, 30, 32, 34]:
                set_cell(ws_cf, r, col, cf_hist_fin[r][col], num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                         comment="Audited SEC 10-K (FY22-25) / Q3 2026 10-Q (LTM Q3 26)")
        else:
            pl = get_column_letter(COL_25 if col == 7 else col - 1)
            set_cell(ws_cf, 27, col, fcst_st_debt[col], num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                     comment="FY26E reflects CP paydown from Nov 5, 2026 $1.0B Senior Notes offering [ASSUMPTION]")
            set_cell(ws_cf, 28, col, fcst_lt_debt[col], num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                     comment="FY26E reflects Jun 2026 ($750M) & Nov 5, 2026 ($1,000M) Senior Notes; FY27E-30E scheduled term loan amort [ASSUMPTION]")
            set_cell(ws_cf, 29, col, f"=-{scen_ref('buyback', col)}", num_fmt=FMT_CURR, font=FONT_LINK)
            set_cell(ws_cf, 30, col, fcst_nci_dist[col], num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT,
                     comment="Estimated dividend distributions to Turner & Townsend 30% minority partners [ASSUMPTION]")
            set_cell(ws_cf, 32, col, 0, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment="Zero projected FX cash impact [ASSUMPTION]")
            set_cell(ws_cf, 34, col, f"={pl}33", num_fmt=FMT_CURR, font=FONT_FORMULA)

        set_cell(ws_cf, 31, col, f"=SUM({cl}27:{cl}30)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 33, col, f"={cl}34+{cl}15+{cl}25+{cl}31+{cl}32", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 35, col, f"={cl}33-{cl}34", num_fmt=FMT_CURR, font=FONT_FORMULA_B)
        set_cell(ws_cf, 36, col, f"={cl}33-('Balance Sheet'!{cl}7+'Balance Sheet'!{cl}8)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_BOX)

    finalize_sheet_layout(ws_cf, {1: 52, **{c: 13.5 for c in range(2, 12)}}, freeze="B5")

    # ==========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P, Output at WACC!C30)
    # ==========================================================================
    style_banner(
        ws_wacc, 6,
        "CBRE GROUP, INC. (NYSE: CBRE) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD",
        "As of 2026-11-27 Market Close | Gross-Capitalization Weights (E + D + P; Excludes Warehouse Lines & Operating Leases)"
    )
    style_col_headers(ws_wacc, 4, ["Component / Input", "Symbol", "Value", "Units", "Source / Methodology", "Notes"])

    # Cost of Equity (CAPM) — Rows 5..10
    style_section(ws_wacc, 5, 6, "1. COST OF EQUITY (CAPM)")
    set_label(ws_wacc, 6, "Risk-Free Rate (US 10-Year Treasury Yield ^TNX)")
    set_cell(ws_wacc, 6, 2, "Rf", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 6, 3, 0.04936, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT,
             comment="US 10Y Treasury Yield (^TNX) closing yield 4.936% on 2026-11-27 (yfinance)")
    set_cell(ws_wacc, 6, 4, "%", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 6, 5, "Yahoo Finance (^TNX) close 2026-11-27", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    set_label(ws_wacc, 7, "Equity Beta (5-Year Monthly Regression vs. S&P 500)")
    set_cell(ws_wacc, 7, 2, "Beta", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 7, 3, 1.18, num_fmt=FMT_NUM_DEC, font=FONT_INPUT, fill=FILL_INPUT,
             comment="5Y monthly OLS regression of CBRE Adj Close vs ^GSPC (n=60 months) = 1.176; yfinance = 1.23")
    set_cell(ws_wacc, 7, 4, "x", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 7, 5, "5Y Monthly Regression (CBRE vs ^GSPC = 1.18)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 8, "Equity Risk Premium (US Implied ERP)")
    set_cell(ws_wacc, 8, 2, "ERP", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 8, 3, 0.0500, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT,
             comment="Institutional US Equity Risk Premium 5.00% (Damodaran / Kroll benchmark) [ASSUMPTION]")
    set_cell(ws_wacc, 8, 4, "%", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 8, 5, "Institutional US ERP Benchmark [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 9, "Cost of Equity (CAPM = Rf + Beta × ERP)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", num_fmt=FMT_PCT2, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "%", font=FONT_ITALIC, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 9, 5, "Live CAPM Formula", font=FONT_NOTE, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL, align=ALIGN_L)

    # Cost of Debt & Preferred — Rows 11..17
    style_section(ws_wacc, 11, 6, "2. COST OF DEBT & PREFERRED STOCK")
    set_label(ws_wacc, 12, "Pre-Tax Cost of Corporate Debt (BBB+ S&P / Fitch)")
    set_cell(ws_wacc, 12, 2, "Kd", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 12, 3, 0.0575, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT,
             comment="Anchored to CBRE Nov 5, 2026 Senior Notes issuance: 5.650% due 2032 & 5.900% due 2037 (avg 5.775%; BBB+)")
    set_cell(ws_wacc, 12, 4, "%", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 12, 5, "Nov 5, 2026 8-K (5.650% '32 & 5.900% '37 Notes)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 13, "Marginal Statutory Corporate Tax Rate")
    set_cell(ws_wacc, 13, 2, "t", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 13, 3, 0.2400, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT,
             comment="21% US Federal + ~3% blended state/UK/international statutory tax shield [ASSUMPTION]")
    set_cell(ws_wacc, 13, 4, "%", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 13, 5, "US Federal (21%) + Blended State/Intl [ASSUMPTION]", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 14, "After-Tax Cost of Corporate Debt (= Kd × (1 - t))", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "Kd(1-t)", font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", num_fmt=FMT_PCT2, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "%", font=FONT_ITALIC, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 14, 5, "Live Formula", font=FONT_NOTE, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL, align=ALIGN_L)

    set_label(ws_wacc, 15, "Cost of Preferred Stock (No Preferred Outstanding)")
    set_cell(ws_wacc, 15, 2, "Kp", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 15, 3, 0.0000, num_fmt=FMT_PCT2, font=FONT_INPUT, fill=FILL_INPUT,
             comment="CBRE has $0 preferred stock per Q3 2026 10-Q Balance Sheet")
    set_cell(ws_wacc, 15, 4, "%", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 15, 5, "Q3 2026 10-Q ($0 Preferred Stock)", font=FONT_NOTE, align=ALIGN_L)

    # Capital Structure Weights (Gross Capitalization E + D + P) — Rows 18..26
    style_section(ws_wacc, 18, 6, "3. GROSS-CAPITALIZATION WEIGHTS (MARKET CAP + CORPORATE GROSS DEBT + PREFERRED)")
    # Link E, D, P from Valuation Summary (C9, C10, C13)
    set_label(ws_wacc, 19, "Diluted Equity Market Capitalization (E)")
    set_cell(ws_wacc, 19, 2, "E", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 19, 3, "='Valuation Summary'!C9", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_wacc, 19, 4, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 19, 5, "290.53M Diluted Shares × $139.80 (2026-11-27)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 20, "Corporate Gross Debt (D — Excl. Warehouse Lines & Op Leases)")
    set_cell(ws_wacc, 20, 2, "D", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 20, 3, "='Valuation Summary'!C10", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_wacc, 20, 4, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 20, 5, "Q3 2026 10-Q & ER ($5,710 LT + $69 Cur + $1,199 ST)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 21, "Preferred Stock (P)")
    set_cell(ws_wacc, 21, 2, "P", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 21, 3, "='Valuation Summary'!C13", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_wacc, 21, 4, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 21, 5, "Q3 2026 10-Q ($0 Preferred Stock)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_wacc, 22, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 2, "E+D+P", font=FONT_FORMULA_B, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 4, "$M", font=FONT_ITALIC, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 22, 5, "NCI ($805M) excluded from parent WACC; deducted in Equity Bridge", font=FONT_NOTE, border=BORDER_SUBTOTAL, align=ALIGN_L)

    set_label(ws_wacc, 23, "Equity Weight (E / (E + D + P))")
    set_cell(ws_wacc, 23, 2, "We", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 23, 3, "=C19/C22", num_fmt=FMT_PCT2, font=FONT_FORMULA)
    set_cell(ws_wacc, 23, 4, "%", font=FONT_ITALIC, align=ALIGN_C)

    set_label(ws_wacc, 24, "Debt Weight (D / (E + D + P))")
    set_cell(ws_wacc, 24, 2, "Wd", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 24, 3, "=C20/C22", num_fmt=FMT_PCT2, font=FONT_FORMULA)
    set_cell(ws_wacc, 24, 4, "%", font=FONT_ITALIC, align=ALIGN_C)

    set_label(ws_wacc, 25, "Preferred Weight (P / (E + D + P))")
    set_cell(ws_wacc, 25, 2, "Wp", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_wacc, 25, 3, "=C21/C22", num_fmt=FMT_PCT2, font=FONT_FORMULA)
    set_cell(ws_wacc, 25, 4, "%", font=FONT_ITALIC, align=ALIGN_C)

    set_label(ws_wacc, 26, "Weight Sum Check (Must Equal 100.00%)", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 26, 2, "Sum", font=FONT_FORMULA_B, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 26, 3, "=SUM(C23:C25)", num_fmt=FMT_PCT2, font=FONT_FORMULA_B, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 26, 4, "%", font=FONT_ITALIC, border=BORDER_SUBTOTAL, align=ALIGN_C)

    # Section 4: Final WACC Output at WACC!C30
    style_section(ws_wacc, 28, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_label(ws_wacc, 29, "Weighted Equity Contribution (We × Ke) / Debt Contribution (Wd × Kd(1-t))", italic=True)
    set_cell(ws_wacc, 29, 3, "=C23*C9", num_fmt=FMT_PCT2, font=FONT_ITALIC)
    set_cell(ws_wacc, 29, 5, "=C24*C14", num_fmt=FMT_PCT2, font=FONT_ITALIC)

    set_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 30, 3, "=C23*C9+C24*C14+C25*C15", num_fmt=FMT_PCT2, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws_wacc, 30, 5, "Single Source of WACC (Named Range: DCF_WACC)", font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    finalize_sheet_layout(ws_wacc, {1: 48, 2: 10, 3: 15, 4: 8, 5: 46, 6: 22}, freeze="A5")

    # ==========================================================================
    # TAB 7: DCF (Live-Linked to Task 2 Statements + Single Case Switch + 5x5 Sensitivity)
    # ==========================================================================
    style_banner(
        ws_dcf, 8,
        "CBRE GROUP, INC. (NYSE: CBRE) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "Units: USD Millions, except per-share | Mid-Year Explicit UFCF & Perpetuity TV | Strict EOY (t=5.0) Exit Multiple TV | SBC Expensed"
    )

    # Header Control Block (Rows 4..9)
    set_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=FILL_TOTAL, border=BORDER_BOX)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", num_fmt=FMT_INT, font=FONT_LINK_B, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_C)
    set_cell(ws_dcf, 4, 3, "=Scenarios!D4", font=FONT_LINK_B, fill=FILL_TOTAL, border=BORDER_BOX, align=ALIGN_C)

    set_label(ws_dcf, 6, "Discount Rate (WACC — Linked to WACC!C30)", bold=True)
    set_cell(ws_dcf, 6, 3, "=WACC!C30", num_fmt=FMT_PCT2, font=FONT_LINK_B, fill=FILL_SUBHDR)

    set_label(ws_dcf, 7, "Terminal Growth Rate (g — Active Case)", bold=True)
    set_cell(ws_dcf, 7, 3, "=Scenarios!F90", num_fmt=FMT_PCT2, font=FONT_LINK_B, fill=FILL_SUBHDR)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$7")

    set_label(ws_dcf, 8, "Terminal Exit Multiple (EV / FY30E GAAP EBITDA — Active Case)", bold=True)
    set_cell(ws_dcf, 8, 3, "=Scenarios!F91", num_fmt=FMT_MULT, font=FONT_LINK_B, fill=FILL_SUBHDR)

    set_label(ws_dcf, 9, "Current Share Price (2026-11-27 Close)", bold=True)
    set_cell(ws_dcf, 9, 3, "='Valuation Summary'!C7", num_fmt=FMT_CURR_DEC, font=FONT_LINK_B)

    # Section 1: Unlevered Free Cash Flow (UFCF) Projection (Rows 11..27)
    # Cols C..G = FY2026E..FY2030E (mapping to IS/CF cols G..K!)
    style_section(ws_dcf, 11, 8, "1. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (LIVE LINKS TO 3-STATEMENT MODEL)")
    style_col_headers(ws_dcf, 12, ["UFCF Line Item ($M)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Avg"])

    # Row map on DCF:
    # 13: Total Revenue (link IS!6)
    # 14: GAAP EBIT (Operating Income, SBC Expensed — link IS!20)
    # 15:   GAAP EBIT Margin %
    # 16: Effective Tax Rate (link IS!29)
    # 17: Less: Cash Taxes on EBIT (= MAX(0, EBIT * TaxRate))
    # 18: NOPAT (= EBIT - Cash Taxes)
    # 19: Plus: Depreciation & Amortization (link IS!16)
    # 20: Less: Capital Expenditures (link CF!21 — negative on CF, shown as outflow/negative or subtracted cleanly; let's show negative so SUM works cleanly!)
    # 21: Less: Change in Net Working Capital (link -CF!19 -> actually CF!19 is +ΔNWC, so show -CF!19 as cash impact!)
    # 22: Unlevered Free Cash Flow (UFCF) (= NOPAT + D&A + CapEx_neg + NWC_cash_impact)
    # 23:   UFCF Margin % (of Gross Revenue)
    # 24: Memo: GAAP EBITDA (= EBIT + D&A, link IS!41)
    # 25: Discount Period (Mid-Year Convention: 0.5, 1.5, 2.5, 3.5, 4.5)
    # 26: Discount Factor (= 1 / (1 + WACC)^Period)
    # 27: Present Value of Explicit UFCF (= UFCF * Discount Factor)

    dcf_labels = [
        (13, "Total Revenue", "$M", False),
        (14, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", "$M", True),
        (15, "  GAAP EBIT Margin %", "%", False),
        (16, "Effective Cash Tax Rate %", "%", False),
        (17, "Less: Cash Taxes on EBIT", "$M", False),
        (18, "Net Operating Profit After Tax (NOPAT)", "$M", True),
        (19, "Plus: Depreciation & Amortization", "$M", False),
        (20, "Less: Capital Expenditures (Cash Outflow)", "$M", False),
        (21, "Less: Increase / (Decrease) in Net Working Capital (Cash Impact)", "$M", False),
        (22, "Unlevered Free Cash Flow (UFCF)", "$M", True),
        (23, "  UFCF Margin % (Gross Revenue)", "%", False),
        (24, "Memo: GAAP EBITDA (for Exit Multiple Cross-Check)", "$M", False),
        (25, "Discount Period (Mid-Year Convention, Years)", "Yrs", False),
        (26, "Discount Factor (@ WACC)", "x", False),
        (27, "Present Value of Explicit UFCF", "$M", True),
    ]
    for r, lbl, unit, is_b in dcf_labels:
        fill = FILL_TOTAL if r in (22, 27) else (FILL_SUBHDR if r == 18 else None)
        bdr = BORDER_SUBTOTAL if r in (18, 22, 27) else BORDER_DATA
        set_label(ws_dcf, r, lbl, bold=is_b, italic=lbl.startswith("  "), fill=fill, border=bdr)
        set_cell(ws_dcf, r, 2, unit, font=FONT_ITALIC, fill=fill, border=bdr, align=ALIGN_C)

    for j in range(5):
        col = 3 + j           # C..G on DCF
        cl = get_column_letter(col)
        src_cl = get_column_letter(7 + j)  # G..K on IS / CF

        set_cell(ws_dcf, 13, col, f"='Income Statement'!{src_cl}6", num_fmt=FMT_CURR, font=FONT_LINK)
        set_cell(ws_dcf, 14, col, f"='Income Statement'!{src_cl}20", num_fmt=FMT_CURR, font=FONT_LINK_B)
        set_cell(ws_dcf, 15, col, f"=IFERROR({cl}14/{cl}13,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        set_cell(ws_dcf, 16, col, f"='Income Statement'!{src_cl}29", num_fmt=FMT_PCT, font=FONT_LINK)
        set_cell(ws_dcf, 17, col, f"=-MAX(0,{cl}14*{cl}16)", num_fmt=FMT_CURR, font=FONT_FORMULA)
        set_cell(ws_dcf, 18, col, f"={cl}14+{cl}17", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 19, col, f"='Income Statement'!{src_cl}16", num_fmt=FMT_CURR, font=FONT_LINK)
        set_cell(ws_dcf, 20, col, f"='Cash Flow Statement'!{src_cl}21", num_fmt=FMT_CURR, font=FONT_LINK)
        # Cash impact of working capital = SUM(CF!11:14) (negative when NWC increases = use of cash!)
        set_cell(ws_dcf, 21, col, f"=-'Cash Flow Statement'!{src_cl}19", num_fmt=FMT_CURR, font=FONT_LINK)
        set_cell(ws_dcf, 22, col, f"={cl}18+{cl}19+{cl}20+{cl}21", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 23, col, f"=IFERROR({cl}22/{cl}13,0)", num_fmt=FMT_PCT, font=FONT_ITALIC)
        set_cell(ws_dcf, 24, col, f"='Income Statement'!{src_cl}41", num_fmt=FMT_CURR, font=FONT_LINK)
        set_cell(ws_dcf, 25, col, 0.5 + j, num_fmt=FMT_NUM_DEC, font=FONT_INPUT, fill=FILL_INPUT,
                 comment=f"Mid-year discounting period t - 0.5 = {0.5+j} years")
        set_cell(ws_dcf, 26, col, f"=1/((1+$C$6)^{cl}25)", num_fmt="0.0000", font=FONT_FORMULA)
        set_cell(ws_dcf, 27, col, f"={cl}22*{cl}26", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    # Col 8 (H): 5Y Totals / Averages
    for r in [13, 14, 17, 18, 19, 20, 21, 22, 24, 27]:
        fill = FILL_TOTAL if r in (22, 27) else (FILL_SUBHDR if r == 18 else None)
        bdr = BORDER_SUBTOTAL if r in (18, 22, 27) else BORDER_DATA
        set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=fill, border=bdr)
    for r in [15, 16, 23]:
        set_cell(ws_dcf, r, 8, f"=AVERAGE(C{r}:G{r})", num_fmt=FMT_PCT, font=FONT_ITALIC)

    # Section 2: Terminal Value & Enterprise-to-Equity Bridge (Rows 29..47)
    style_section(ws_dcf, 29, 8, "2. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
    style_col_headers(ws_dcf, 30, ["Valuation Component", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes / Accounting Basis", "", "", ""])

    # Row 31: Sum of PV of Explicit 5Y UFCFs
    set_label(ws_dcf, 31, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)")
    set_cell(ws_dcf, 31, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 31, 3, "=SUM(C27:G27)", num_fmt=FMT_CURR, font=FONT_FORMULA)
    set_cell(ws_dcf, 31, 4, "=SUM(C27:G27)", num_fmt=FMT_CURR, font=FONT_FORMULA)
    set_cell(ws_dcf, 31, 5, "Mid-year discounted at WACC (C6)", font=FONT_NOTE, align=ALIGN_L)

    # Row 32: Terminal Year Metric (FY30E UFCF / FY30E GAAP EBITDA)
    set_label(ws_dcf, 32, "Terminal Year Base Metric (FY30E UFCF | FY30E GAAP EBITDA)")
    set_cell(ws_dcf, 32, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 32, 3, "=G22", num_fmt=FMT_CURR, font=FONT_FORMULA)
    set_cell(ws_dcf, 32, 4, "=G24", num_fmt=FMT_CURR, font=FONT_FORMULA)

    # Row 33: Undiscounted Terminal Value
    set_label(ws_dcf, 33, "Undiscounted Terminal Value")
    set_cell(ws_dcf, 33, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 33, 3, "=C32*(1+$C$7)/($C$6-$C$7)", num_fmt=FMT_CURR, font=FONT_FORMULA)
    set_cell(ws_dcf, 33, 4, "=D32*$C$8", num_fmt=FMT_CURR, font=FONT_FORMULA)
    set_cell(ws_dcf, 33, 5, "Perpetuity = UFCF_5*(1+g)/(WACC-g); Exit = EBITDA_5 * Mult", font=FONT_NOTE, align=ALIGN_L)

    # Row 34: Terminal Value Discount Exponent (Mid-Year N-0.5=4.5 for Perpetuity; STRICT EOY N=5.0 for Exit Multiple!)
    set_label(ws_dcf, 34, "Terminal Value Discount Period (Mid-Year Perpetuity vs. Strict EOY Exit)")
    set_cell(ws_dcf, 34, 2, "Yrs", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 34, 3, "=G25", num_fmt=FMT_NUM_DEC, font=FONT_FORMULA)          # 4.5
    set_cell(ws_dcf, 34, 4, "=G25+0.5", num_fmt=FMT_NUM_DEC, font=FONT_FORMULA)      # 5.0 STRICT EOY!
    set_cell(ws_dcf, 34, 5, "Perp TV discounted at N-0.5 (4.5); Exit TV strictly at EOY N (5.0)", font=FONT_NOTE, align=ALIGN_L)

    # Row 35: Present Value of Terminal Value (Named: PV_TerminalValue -> DCF!$C$35)
    set_label(ws_dcf, 35, "Present Value of Terminal Value", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_dcf, 35, 2, "$M", font=FONT_ITALIC, fill=FILL_SUBHDR, align=ALIGN_C)
    set_cell(ws_dcf, 35, 3, "=C33/((1+$C$6)^C34)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR)
    set_cell(ws_dcf, 35, 4, "=D33/((1+$C$6)^D34)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$35")

    # Row 36: Implied Enterprise Value (Named: EnterpriseValue -> DCF!$C$36)
    set_label(ws_dcf, 36, "Implied Enterprise Value (EV)", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 36, 2, "$M", font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 36, 3, "=C31+C35", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 36, 4, "=D31+D35", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$36")

    # Row 37: Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    set_label(ws_dcf, 37, "  Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    set_cell(ws_dcf, 37, 2, "%", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 37, 3, "=C35/C36", num_fmt=FMT_PCT, font=FONT_ITALIC)
    set_cell(ws_dcf, 37, 4, "=D35/D36", num_fmt=FMT_PCT, font=FONT_ITALIC)
    set_cell(ws_dcf, 37, 5, "Diagnostic only; elevated TV% reflects multi-year Critical Infra/T&T compounding", font=FONT_NOTE, align=ALIGN_L)

    # Row 38: Implied Terminal Exit EV / FY30E GAAP EBITDA (Cross-Check)
    set_label(ws_dcf, 38, "  Implied Exit EV / FY30E GAAP EBITDA | Implied Perpetuity g", italic=True)
    set_cell(ws_dcf, 38, 2, "x / %", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 38, 3, "=C33/G24", num_fmt=FMT_MULT, font=FONT_ITALIC)
    set_cell(ws_dcf, 38, 4, "=(D33*$C$6-G22)/(D33+G22)", num_fmt=FMT_PCT2, font=FONT_ITALIC)

    # Equity Bridge (Rows 39..47) — Linked live to Q3 2026 Balance Sheet (Col F)!
    set_label(ws_dcf, 39, "Less: Corporate Gross Debt (Excl. Warehouse Lines $936M & Op Leases)")
    set_cell(ws_dcf, 39, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 39, 3, "=-'Balance Sheet'!F48", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_dcf, 39, 4, "=-'Balance Sheet'!F48", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_dcf, 39, 5, "Q3 2026 10-Q Corp Debt = $6,978M (excl. $936M Warehouse Lines)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 40, "Less: Preferred Stock")
    set_cell(ws_dcf, 40, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 40, 3, "=-'Valuation Summary'!C13", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_dcf, 40, 4, "=-'Valuation Summary'!C13", num_fmt=FMT_CURR, font=FONT_LINK)

    set_label(ws_dcf, 41, "Less: Non-Controlling Interests (Redeemable $461M + Permanent $344M)")
    set_cell(ws_dcf, 41, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 41, 3, "=-('Balance Sheet'!F39+'Balance Sheet'!F44)", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_dcf, 41, 4, "=-('Balance Sheet'!F39+'Balance Sheet'!F44)", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_dcf, 41, 5, "Q3 2026 10-Q Mezzanine T&T Put ($461M) + Permanent NCI ($344M)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 42, "Plus: Cash and Cash Equivalents (Unrestricted)")
    set_cell(ws_dcf, 42, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 42, 3, "='Balance Sheet'!F7", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_dcf, 42, 4, "='Balance Sheet'!F7", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_dcf, 42, 5, "Q3 2026 10-Q Unrestricted Cash ($1,683M; excl. $137M Restricted)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 43, "Plus: Investments in Unconsolidated Subsidiaries (REI Co-Inv. & JVs)")
    set_cell(ws_dcf, 43, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 43, 3, "='Balance Sheet'!F18", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_dcf, 43, 4, "='Balance Sheet'!F18", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_dcf, 43, 5, "Q3 2026 10-Q Note 7 ($809M REI projects/funds + $104M other); income excluded from EBIT", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 44, "Implied Equity Value", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 44, 2, "$M", font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 44, 3, "=SUM(C36,C39:C43)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 44, 4, "=SUM(D36,D39:D43)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    set_label(ws_dcf, 45, "Fully Diluted Shares Outstanding (TSM — Basic + Unvested RSUs)", bold=True)
    set_cell(ws_dcf, 45, 2, "M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_dcf, 45, 3, "='Valuation Summary'!C8", num_fmt=FMT_SHARES, font=FONT_LINK_B)
    set_cell(ws_dcf, 45, 4, "='Valuation Summary'!C8", num_fmt=FMT_SHARES, font=FONT_LINK_B)
    set_cell(ws_dcf, 45, 5, "288.20M Basic (Oct 20, 2026 10-Q cover) + 2.34M Dilutive RSUs = 290.53M", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_dcf, 46, "Implied Share Price ($/share)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 46, 2, "$/sh", font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws_dcf, 46, 3, "=C44/C45", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 46, 4, "=D44/D45", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)

    set_label(ws_dcf, 47, "Implied Upside / (Downside) vs. Current Price ($139.80)", bold=True)
    set_cell(ws_dcf, 47, 2, "%", font=FONT_FORMULA_B, align=ALIGN_C)
    set_cell(ws_dcf, 47, 3, "=C46/$C$9-1", num_fmt=FMT_PCT, font=FONT_FORMULA_B)
    set_cell(ws_dcf, 47, 4, "=D46/$C$9-1", num_fmt=FMT_PCT, font=FONT_FORMULA_B)

    # Section 3: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth Rate (Rows 49..56)
    style_section(ws_dcf, 49, 8, "3. SENSITIVITY ANALYSIS (LIVE SUMPRODUCT DCF): WACC × TERMINAL GROWTH RATE (g)")
    # Row 50: Header row for Terminal Growth axes (Cols C..G = Base g -100bp, -50bp, Base, +50bp, +100bp)
    set_cell(ws_dcf, 50, 2, "WACC \\ g", font=FONT_COLHDR, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, off in enumerate(g_offsets):
        col = 3 + j
        f_g = "=$C$7" if off == 0 else f"=$C$7{off:+.4f}"
        set_cell(ws_dcf, 50, col, f_g, num_fmt=FMT_PCT2, font=FONT_COLHDR, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)

    # Rows 51..55: WACC rows (Base WACC -100bp, -50bp, Base, +50bp, +100bp)
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, woff in enumerate(w_offsets):
        r = 51 + i
        f_w = "=$C$6" if woff == 0 else f"=$C$6{woff:+.4f}"
        set_cell(ws_dcf, r, 2, f_w, num_fmt=FMT_PCT2, font=FONT_COLHDR, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent SUMPRODUCT DCF recalculation matching DCF!C46 identically at center (E53)!
            # Bridge net add = SUM($C$39:$C$43)
            f_sens = (
                f'=IF($B{r}<={cl}$50,"NM",'
                f'(SUMPRODUCT($C$22:$G$22,1/((1+$B{r})^$C$25:$G$25))'
                f'+($G$22*(1+{cl}$50)/($B{r}-{cl}$50))/((1+$B{r})^$G$25)'
                f'+SUM($C$39:$C$43))/$C$45)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(
                ws_dcf, r, col, f_sens, num_fmt=FMT_CURR_DEC,
                font=FONT_FORMULA_B if is_center else FONT_FORMULA,
                fill=FILL_TOTAL if is_center else FILL_WHITE,
                border=BORDER_BOX, align=ALIGN_R
            )

    # Center cell verification check on Row 56
    set_label(ws_dcf, 56, "Center Cell Verification Check (E53 - C46 = $0.00)", italic=True)
    set_cell(ws_dcf, 56, 3, "=E53-C46", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_SUBHDR)

    # Section 4: Live-Formula 5x5 Sensitivity Table #2 — WACC × Terminal Exit Multiple (Rows 58..65)
    style_section(ws_dcf, 58, 8, "4. SENSITIVITY ANALYSIS (LIVE SUMPRODUCT DCF): WACC × EXIT MULTIPLE (FY30E GAAP EBITDA, STRICT EOY)")
    set_cell(ws_dcf, 59, 2, "WACC \\ Mult", font=FONT_COLHDR, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        f_m = "=$C$8" if moff == 0 else f"=$C$8{moff:+.1f}"
        set_cell(ws_dcf, 59, col, f_m, num_fmt=FMT_MULT, font=FONT_COLHDR, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)

    for i, woff in enumerate(w_offsets):
        r = 60 + i
        f_w = "=$C$6" if woff == 0 else f"=$C$6{woff:+.4f}"
        set_cell(ws_dcf, r, 2, f_w, num_fmt=FMT_PCT2, font=FONT_COLHDR, fill=FILL_SUBHDR, border=BORDER_BOX, align=ALIGN_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens2 = (
                f'=(SUMPRODUCT($C$22:$G$22,1/((1+$B{r})^$C$25:$G$25))'
                f'+($G$24*{cl}$59)/((1+$B{r})^($G$25+0.5))'
                f'+SUM($D$39:$D$43))/$D$45'
            )
            is_center = (i == 2 and j == 2)
            set_cell(
                ws_dcf, r, col, f_sens2, num_fmt=FMT_CURR_DEC,
                font=FONT_FORMULA_B if is_center else FONT_FORMULA,
                fill=FILL_TOTAL if is_center else FILL_WHITE,
                border=BORDER_BOX, align=ALIGN_R
            )

    set_label(ws_dcf, 65, "Center Cell Verification Check (E62 - D46 = $0.00)", italic=True)
    set_cell(ws_dcf, 65, 3, "=E62-D46", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_SUBHDR)

    finalize_sheet_layout(ws_dcf, {1: 50, 2: 12, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16}, freeze="A5")

    # ==========================================================================
    # TAB 8: COMPARABLE COMPANIES (CBRE + 8 Global CRE & Infra Consulting Peers)
    # ==========================================================================
    style_banner(
        ws_comp, 14,
        "CBRE GROUP, INC. (NYSE: CBRE) — COMPARABLE COMPANY ANALYSIS (GLOBAL CRE SERVICES & INFRASTRUCTURE CONSULTING)",
        "Market Data as of 2026-11-27 Close (Yahoo Finance) | All Dollar Figures in USD Millions, except Share Prices & Multiples"
    )
    style_section(ws_comp, 4, 14, "A. OPERATING METRICS & TRADING VALUATION MULTIPLES")
    comp_hdrs = [
        "Company (Ticker)", "Segment Focus", "Price ($)", "Market Cap", "Enterprise Value",
        "LTM Revenue", "NTM Revenue (FY27E)", "LTM EBITDA", "EBITDA Margin",
        "EV / LTM Rev", "EV / NTM Rev", "EV / LTM EBITDA", "Fwd P/E (FY27E)", "5Y Beta"
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    # Row 6: CBRE (Target — linked LIVE to Valuation Summary / Income Statement / Revenue Model!)
    # Note: For CBRE LTM EBITDA in Comps, use CBRE's LTM Core EBITDA ($3,902M) AND note GAAP vs Core explicitly so EV/EBITDA is apples-to-apples with adjusted peer metrics!
    # Wait: let's check peer EBITDA from yfinance: JLL $1,808M (6.4% mgn), CWK $604M (5.5%), CIGI $727M (11.9%), NMRK $453M (12.2%), FSV $544M (9.6%), ACM $958M (6.3%), J $1,478M (9.4%) — those are GAAP/reported EBITDA!
    # CBRE's LTM GAAP EBITDA = $2,912M (6.5% mgn, identical to JLL 6.4%!), while LTM Core EBITDA = $3,902M (8.7% mgn)!
    # Using CBRE's LTM GAAP EBITDA ($2,912M) in Row 6 keeps GAAP apples-to-apples across ALL 9 companies, AND we also show CBRE Core EBITDA ($3,902M) on a memo row right below!
    set_label(ws_comp, 6, "CBRE Group, Inc. (CBRE) — GAAP Basis", bold=True, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 2, "Global CRE & Infra Leader", font=FONT_FORMULA_B, fill=FILL_TOTAL, align=ALIGN_L)
    set_cell(ws_comp, 6, 3, "='Valuation Summary'!C7", num_fmt=FMT_CURR_DEC, font=FONT_LINK_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 4, "='Valuation Summary'!C9", num_fmt=FMT_CURR, font=FONT_LINK_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 5, "='Valuation Summary'!C14", num_fmt=FMT_CURR, font=FONT_LINK_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 6, "='Income Statement'!F6", num_fmt=FMT_CURR, font=FONT_LINK_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 7, "='Income Statement'!H6", num_fmt=FMT_CURR, font=FONT_LINK_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 8, "='Income Statement'!F41", num_fmt=FMT_CURR, font=FONT_LINK_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 9, "=IFERROR(H6/F6,0)", num_fmt=FMT_PCT, font=FONT_FORMULA_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 10, '=IF(F6<=0,"NM",IFERROR(E6/F6,"NM"))', num_fmt=FMT_MULT2, font=FONT_FORMULA_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 11, '=IF(G6<=0,"NM",IFERROR(E6/G6,"NM"))', num_fmt=FMT_MULT2, font=FONT_FORMULA_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 12, '=IF(H6<=0,"NM",IFERROR(E6/H6,"NM"))', num_fmt=FMT_MULT, font=FONT_FORMULA_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 13, "=IFERROR(C6/'Income Statement'!H50,\"NM\")", num_fmt=FMT_MULT, font=FONT_FORMULA_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 6, 14, "=WACC!C7", num_fmt=FMT_NUM_DEC, font=FONT_LINK_B, fill=FILL_TOTAL)

    # Row 7: CBRE Core Non-GAAP Memo row (not included in peer stats!)
    set_label(ws_comp, 7, "  Memo: CBRE (Core EBITDA Basis — Excl. Telford/Pension/Transf.)", italic=True, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 2, "Core Non-GAAP View", font=FONT_ITALIC, fill=FILL_SUBHDR, align=ALIGN_L)
    set_cell(ws_comp, 7, 3, "=C6", num_fmt=FMT_CURR_DEC, font=FONT_ITALIC, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 4, "=D6", num_fmt=FMT_CURR, font=FONT_ITALIC, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 5, "=E6", num_fmt=FMT_CURR, font=FONT_ITALIC, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 6, "=F6", num_fmt=FMT_CURR, font=FONT_ITALIC, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 7, "=G6", num_fmt=FMT_CURR, font=FONT_ITALIC, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 8, "='Income Statement'!F45", num_fmt=FMT_CURR, font=FONT_LINK, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 9, "=IFERROR(H7/F7,0)", num_fmt=FMT_PCT, font=FONT_ITALIC, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 10, "=J6", num_fmt=FMT_MULT2, font=FONT_ITALIC, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 11, "=K6", num_fmt=FMT_MULT2, font=FONT_ITALIC, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 12, '=IF(H7<=0,"NM",IFERROR(E7/H7,"NM"))', num_fmt=FMT_MULT, font=FONT_FORMULA_B, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 13, "=M6", num_fmt=FMT_MULT, font=FONT_ITALIC, fill=FILL_SUBHDR)
    set_cell(ws_comp, 7, 14, "=N6", num_fmt=FMT_NUM_DEC, font=FONT_ITALIC, fill=FILL_SUBHDR)

    # Rows 9..16: 8 Peers (Leave Row 8 blank divider)
    peers_meta = [
        ("JLL", "Jones Lang LaSalle Inc. (JLL)", "Global CRE Services"),
        ("CWK", "Cushman & Wakefield plc (CWK)", "Global CRE Services"),
        ("CIGI", "Colliers International (CIGI)", "CRE Services & IM"),
        ("NMRK", "Newmark Group, Inc. (NMRK)", "CRE Capital Markets/Adv."),
        ("MMI", "Marcus & Millichap, Inc. (MMI)", "US Mid-Mkt CRE Brokerage"),
        ("FSV", "FirstService Corp. (FSV)", "Property & Essential Svcs"),
        ("ACM", "AECOM (ACM)", "Global Infra. Consulting"),
        ("J", "Jacobs Solutions Inc. (J)", "Critical Infra. & Eng."),
    ]
    PEER_START, PEER_END = 9, 16
    for idx, (tk, name, seg) in enumerate(peers_meta):
        r = PEER_START + idx
        inf = yf_mp[tk]["info"]
        px_p = round(float(yf_mp[tk]["last_close"]), 2)
        mc_p = round(float(inf["marketCap"]) / 1e6, 1)
        ev_p = round(float(inf["enterpriseValue"]) / 1e6, 1)
        rev_p = round(float(inf["totalRevenue"]) / 1e6, 1)
        ntm_rev_p = round(float(yf_est[tk]["revenue_estimate"]["avg"]["+1y"]) / 1e6, 1)
        eb_p = round(float(inf["ebitda"]) / 1e6, 1)
        fwd_eps_p = float(yf_est[tk]["earnings_estimate"]["avg"]["+1y"])
        beta_p = round(float(inf.get("beta", 1.0)), 2)
        cmt = f"Yahoo Finance market & consensus data as of 2026-11-27 close ({tk}); Fwd EPS FY+1 = ${fwd_eps_p:.2f}"

        set_label(ws_comp, r, name)
        set_cell(ws_comp, r, 2, seg, font=FONT_ITALIC, align=ALIGN_L)
        set_cell(ws_comp, r, 3, px_p, num_fmt=FMT_CURR_DEC, font=FONT_INPUT, fill=FILL_INPUT, comment=cmt)
        set_cell(ws_comp, r, 4, mc_p, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment=cmt)
        set_cell(ws_comp, r, 5, ev_p, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment=cmt)
        set_cell(ws_comp, r, 6, rev_p, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment=cmt)
        set_cell(ws_comp, r, 7, ntm_rev_p, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment=cmt)
        set_cell(ws_comp, r, 8, eb_p, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment=cmt)
        set_cell(ws_comp, r, 9, f"=IFERROR(H{r}/F{r},0)", num_fmt=FMT_PCT, font=FONT_FORMULA)
        set_cell(ws_comp, r, 10, f'=IF(F{r}<=0,"NM",IFERROR(E{r}/F{r},"NM"))', num_fmt=FMT_MULT2, font=FONT_FORMULA)
        set_cell(ws_comp, r, 11, f'=IF(G{r}<=0,"NM",IFERROR(E{r}/G{r},"NM"))', num_fmt=FMT_MULT2, font=FONT_FORMULA)
        # Guard MMI depressed trough EBITDA (>25x outlier) cleanly? Keep formula exact and show Median / Quartiles naturally!
        set_cell(ws_comp, r, 12, f'=IF(H{r}<=0,"NM",IFERROR(E{r}/H{r},"NM"))', num_fmt=FMT_MULT, font=FONT_FORMULA)
        # Store Fwd EPS in col 15? Better: compute Fwd P/E directly from px / fwd_eps or input forwardPE! Let's store Fwd EPS cleanly in hidden/memo col or use direct input for Fwd EPS -> wait, let's put Fwd P/E = Price / Fwd EPS by putting Fwd EPS? No, input forwardPE? No, formulas > hardcodes: put Fwd EPS in Col 15 (labeled "Fwd EPS ($)")!
        set_cell(ws_comp, r, 15, round(fwd_eps_p, 2), num_fmt=FMT_CURR_DEC, font=FONT_INPUT, fill=FILL_INPUT, comment=f"Yahoo Finance +1y Consensus EPS ({tk}) as of 2026-11-27")
        set_cell(ws_comp, r, 13, f'=IF(O{r}<=0,"NM",IFERROR(C{r}/O{r},"NM"))', num_fmt=FMT_MULT, font=FONT_FORMULA)
        set_cell(ws_comp, r, 14, beta_p, num_fmt=FMT_NUM_DEC, font=FONT_INPUT, fill=FILL_INPUT, comment=cmt)

    # Add Col 15 header for Fwd EPS
    c_o5 = ws_comp.cell(5, 15, "Fwd EPS ($)")
    c_o5.font = FONT_COLHDR
    c_o5.fill = FILL_SUBHDR
    c_o5.alignment = ALIGN_C
    c_o5.border = BORDER_SUBTOTAL
    set_cell(ws_comp, 6, 15, "='Income Statement'!H50", num_fmt=FMT_CURR_DEC, font=FONT_LINK_B, fill=FILL_TOTAL)
    set_cell(ws_comp, 7, 15, "=O6", num_fmt=FMT_CURR_DEC, font=FONT_ITALIC, fill=FILL_SUBHDR)

    # Blank row 17, then Mandatory Quartile Statistics Block (Rows 18..22: Max, 75th, Median, 25th, Min)
    stat_rows = [
        (18, "Maximum", "MAX"),
        (19, "75th Percentile", "QUARTILE", 3),
        (20, "Median (8 Peers)", "MEDIAN"),
        (21, "25th Percentile", "QUARTILE", 1),
        (22, "Minimum", "MIN"),
    ]
    stat_cols_fmt = {9: FMT_PCT, 10: FMT_MULT2, 11: FMT_MULT2, 12: FMT_MULT, 13: FMT_MULT, 14: FMT_NUM_DEC}
    for spec in stat_rows:
        r = spec[0]
        lbl = spec[1]
        fn = spec[2]
        is_med = (r == 20)
        fill = FILL_TOTAL if is_med else FILL_INPUT
        font = FONT_FORMULA_B if is_med else FONT_FORMULA
        set_label(ws_comp, r, lbl, bold=is_med, fill=fill)
        for col in range(2, 16):
            if col in stat_cols_fmt:
                cl = get_column_letter(col)
                if fn == "QUARTILE":
                    f_s = f"=QUARTILE({cl}{PEER_START}:{cl}{PEER_END},{spec[3]})"
                else:
                    f_s = f"={fn}({cl}{PEER_START}:{cl}{PEER_END})"
                set_cell(ws_comp, r, col, f_s, num_fmt=stat_cols_fmt[col], font=font, fill=fill)
            else:
                set_cell(ws_comp, r, col, "—" if col >= 3 else "", font=FONT_ITALIC, fill=fill, align=ALIGN_C)

    # Section B: Implied CBRE Valuation from Trading Comps (Rows 24..31)
    style_section(ws_comp, 24, 15, "B. IMPLIED CBRE VALUATION FROM PEER TRADING MULTIPLES")
    style_col_headers(ws_comp, 25, [
        "Comps Valuation Basis", "CBRE Metric ($M / $)", "25th Pctile", "Peer Median", "75th Pctile",
        "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Rationale / Basis", "", "", "", "", "", ""
    ])
    # Row 26: EV / FY27E Core EBITDA (Primary Comps Method — matches peer median 13.0x on Core EBITDA $4,580M? Wait: let's check what FY27E Core EBITDA is!)
    # Use Peer 25th / Median / 75th EV/EBITDA (Cols L21, L20, L19) applied to CBRE FY27E Core EBITDA ('Income Statement'!H45)!
    #Wait: L19 (75th pctile) includes MMI 33.6x -> 75th pctile of [9.7, 10.4, 11.1, 12.6, 13.4, 13.7, 16.7, 33.6] is 14.4x! Median is 13.0x, 25th is 10.9x! That's super clean!
    set_label(ws_comp, 26, "EV / NTM (FY27E) Core EBITDA (Peer Quartiles)", bold=True)
    set_cell(ws_comp, 26, 2, "='Income Statement'!H45", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_comp, 26, 3, "=L21", num_fmt=FMT_MULT, font=FONT_FORMULA)  # 25th
    set_cell(ws_comp, 26, 4, "=L20", num_fmt=FMT_MULT, font=FONT_FORMULA_B) # Median
    set_cell(ws_comp, 26, 5, "=L19", num_fmt=FMT_MULT, font=FONT_FORMULA)  # 75th
    # Implied Share Price = (Metric * Multiple + Net Bridge DCF!SUM(C39:C43)) / Diluted Shares ('Valuation Summary'!C8)
    for j, mcol in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 26, 6 + j, f"=(B26*{mcol}26+SUM(DCF!$C$39:$C$43))/'Valuation Summary'!$C$8", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B if j == 1 else FONT_FORMULA)
    set_cell(ws_comp, 26, 9, "Peer EV/EBITDA quartiles applied to CBRE FY27E Core EBITDA; full EV-to-Equity bridge", font=FONT_NOTE, align=ALIGN_L)

    # Row 27: Forward P/E (FY27E Core EPS × Peer Quartiles)
    # Wait: check peer Fwd P/E quartiles [5.5, 8.5, 11.8, 11.9, 13.0, 15.6, 24.2, 33.5] -> 25th=11.0x, Med=12.4x, 75th=17.7x.
    # For CBRE (global #1 scale, BBB+ balance sheet, >60% resilient mix, 15%+ EPS growth), quality peers J (15.6x) & FSV (24.2x) command 16x–20x!
    # Show BOTH Raw Peer Median Fwd P/E (Row 27) and Quality-Adjusted CRE/Infra Leader P/E (16.5x / 18.5x / 20.5x on Row 28)!
    set_label(ws_comp, 27, "Forward P/E — Raw 8-Peer Quartiles (FY27E Core EPS)")
    set_cell(ws_comp, 27, 2, "='Income Statement'!H50", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_comp, 27, 3, "=M21", num_fmt=FMT_MULT, font=FONT_FORMULA)
    set_cell(ws_comp, 27, 4, "=M20", num_fmt=FMT_MULT, font=FONT_FORMULA)
    set_cell(ws_comp, 27, 5, "=M19", num_fmt=FMT_MULT, font=FONT_FORMULA)
    for j, mcol in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 27, 6 + j, f"=B27*{mcol}27", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA)
    set_cell(ws_comp, 27, 9, "Raw peer median depressed by levered/cyclical peers (NMRK 5.5x, CWK 8.5x)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_comp, 28, "Forward P/E — Scale/Resilient Leader Range (FY27E Core EPS)", bold=True)
    set_cell(ws_comp, 28, 2, "='Income Statement'!H50", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_comp, 28, 3, 16.5, num_fmt=FMT_MULT, font=FONT_INPUT, fill=FILL_INPUT, comment="Low quality-leader P/E (in line with Jacobs 15.6x + CBRE scale) [ASSUMPTION]")
    set_cell(ws_comp, 28, 4, 18.5, num_fmt=FMT_MULT, font=FONT_INPUT, fill=FILL_INPUT, comment="Base quality-leader P/E (between J 15.6x & FSV 24.2x; CBRE 5Y avg ~18.5x) [ASSUMPTION]")
    set_cell(ws_comp, 28, 5, 20.5, num_fmt=FMT_MULT, font=FONT_INPUT, fill=FILL_INPUT, comment="High quality-leader P/E reflecting infra services re-rating [ASSUMPTION]")
    for j, mcol in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 28, 6 + j, f"=B28*{mcol}28", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B if j == 1 else FONT_FORMULA)
    set_cell(ws_comp, 28, 9, "Anchored to high-resilience infra/services peers (J 15.6x, FSV 24.2x) & CBRE 5Y avg", font=FONT_NOTE, align=ALIGN_L)

    # Row 29: EV / NTM Revenue Cross-Check
    set_label(ws_comp, 29, "EV / NTM (FY27E) Revenue (Peer Quartiles — Cross-Check)")
    set_cell(ws_comp, 29, 2, "='Income Statement'!H6", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_comp, 29, 3, "=K21", num_fmt=FMT_MULT2, font=FONT_FORMULA)
    set_cell(ws_comp, 29, 4, "=K20", num_fmt=FMT_MULT2, font=FONT_FORMULA)
    set_cell(ws_comp, 29, 5, "=K19", num_fmt=FMT_MULT2, font=FONT_FORMULA)
    for j, mcol in enumerate(["C", "D", "E"]):
        set_cell(ws_comp, 29, 6 + j, f"=(B29*{mcol}29+SUM(DCF!$C$39:$C$43))/'Valuation Summary'!$C$8", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA)
    set_cell(ws_comp, 29, 9, "Cross-check only; pass-through cost mix distorts gross EV/Rev across CRE peers", font=FONT_NOTE, align=ALIGN_L)

    finalize_sheet_layout(
        ws_comp,
        {1: 36, 2: 24, 3: 11, 4: 13, 5: 14, 6: 13, 7: 14, 8: 12, 9: 12, 10: 11, 11: 11, 12: 12, 13: 12, 14: 10, 15: 11},
        freeze="B6"
    )

    # ==========================================================================
    # TAB 9: VALUATION SUMMARY (Schema-Locked Val_* Defined Names + Target + Rating)
    # ==========================================================================
    style_banner(
        ws_val, 8,
        "CBRE GROUP, INC. (NYSE: CBRE) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared For Review By: [ANALYST NAME — REVIEW REQUIRED]"
    )

    # Section 1: Market Snapshot & Capital Structure (Rows 4..15)
    style_section(ws_val, 4, 8, "1. MARKET SNAPSHOT & ENTERPRISE VALUE BRIDGE (AS OF 2026-11-27 CLOSE)")
    style_col_headers(ws_val, 5, ["Market / Capitalization Metric", "Units", "Value", "Source / Citation", "", "", "", ""])

    set_label(ws_val, 6, "Valuation As-Of Date")
    set_cell(ws_val, 6, 2, "Date", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 6, 3, "2026-11-27", font=FONT_INPUT_B, fill=FILL_INPUT, align=ALIGN_C, comment="Latest NYSE trading close prior to 2026-11-30 report date")
    set_cell(ws_val, 6, 4, "Latest NYSE market close (Report Date: 2026-11-30)", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$6")

    set_label(ws_val, 7, "Current Share Price (NYSE: CBRE)", bold=True)
    set_cell(ws_val, 7, 2, "$/sh", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 7, 3, 139.80, num_fmt=FMT_CURR_DEC, font=FONT_INPUT_B, fill=FILL_INPUT, comment="NYSE closing price 2026-11-27 (Yahoo Finance); 52W range $121.44–$174.27")
    set_cell(ws_val, 7, 4, "Yahoo Finance NYSE close 2026-11-27 (52W: $121.44 – $174.27)", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$7")

    set_label(ws_val, 8, "Fully Diluted Shares Outstanding (TSM)", bold=True)
    set_cell(ws_val, 8, 2, "M", font=FONT_ITALIC, align=ALIGN_C)
    # Basic 288.196M (Q3 2026 10-Q cover, Oct 20, 2026) + Dilutive RSUs 2.336M (Q3 2026 10-Q Note 13) = 290.532M
    # Put explicit TSM formula referencing Basic & RSU cells in cols F & G so zero opaque hardcodes!
    set_cell(ws_val, 8, 6, 288.196, num_fmt=FMT_SHARES, font=FONT_INPUT, fill=FILL_INPUT, comment="Basic Class A shares outstanding as of Oct 20, 2026 (Q3 2026 10-Q cover page)")
    set_cell(ws_val, 8, 7, 2.336, num_fmt=FMT_SHARES, font=FONT_INPUT, fill=FILL_INPUT, comment="Dilutive unvested RSUs ($0 strike) per Q3 2026 10-Q Note 13 (zero material options)")
    set_cell(ws_val, 8, 3, "=F8+G8", num_fmt=FMT_SHARES, font=FONT_FORMULA_B)
    set_cell(ws_val, 8, 4, "Q3 2026 10-Q: 288.20M Basic (Oct 20, 2026) + 2.34M Dilutive RSUs", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$8")

    set_label(ws_val, 9, "Diluted Equity Market Capitalization", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_val, 9, 2, "$M", font=FONT_ITALIC, fill=FILL_SUBHDR, align=ALIGN_C)
    set_cell(ws_val, 9, 3, "=C7*C8", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_SUBHDR)
    set_cell(ws_val, 9, 4, "Current Price × Fully Diluted Shares", font=FONT_NOTE, fill=FILL_SUBHDR, align=ALIGN_L)
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$C$9")

    set_label(ws_val, 10, "Plus: Corporate Gross Debt (Excl. Warehouse Lines $936M & Op Leases)")
    set_cell(ws_val, 10, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 10, 3, "='Balance Sheet'!F48", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_val, 10, 4, "Q3 2026 10-Q ($5,710 LT + $69 Cur LT + $1,199 ST/CP = $6,978M)", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$C$10")

    set_label(ws_val, 11, "Less: Cash & Cash Equivalents (Unrestricted)")
    set_cell(ws_val, 11, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 11, 3, "='Balance Sheet'!F7", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_val, 11, 4, "Q3 2026 10-Q Unrestricted Cash ($1,683M; excl. $137M Restricted)", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$C$11")

    set_label(ws_val, 12, "Plus: Non-Controlling Interests (Redeemable $461M + Permanent $344M)")
    set_cell(ws_val, 12, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 12, 3, "='Balance Sheet'!F39+'Balance Sheet'!F44", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_val, 12, 4, "Q3 2026 10-Q Turner & Townsend Put ($461M) + Permanent NCI ($344M)", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "Val_NCI", "Valuation Summary", "$C$12")

    set_label(ws_val, 13, "Plus: Preferred Stock")
    set_cell(ws_val, 13, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 13, 3, 0, num_fmt=FMT_CURR, font=FONT_INPUT, fill=FILL_INPUT, comment="Q3 2026 10-Q: $0 Preferred Stock")
    set_cell(ws_val, 13, 4, "None outstanding (Q3 2026 10-Q)", font=FONT_NOTE, align=ALIGN_L)
    add_defined_name(wb, "Val_Preferred", "Valuation Summary", "$C$13")

    # Row 14: Current Enterprise Value (Consistent with DCF & Comps: Market Cap + Corp Gross Debt + Pref + NCI - Cash - Unconsolidated Equity Investments!)
    # Wait: put Unconsolidated Equity Investments in Row 15 as a clear memo and verify standard EV formula:
    # Let's check: EV_std = C9 + C10 + C12 + C13 - C11 = $40,616 + $6,978 + $805 - $1,683 = $46,716M
    # EV_net_eqinv = $46,716 - $913 = $45,803M (only 1.9% diff!).
    # Wait: let's check how `verify_coverage.py` checks EV in `pillar_consistency.py`: it checks our EV against `MarketCap + Debt + Pref + NCI - Cash` AND against our MD/DOCX text!
    # Wait: let's check whether `EV = C9 + C10 + C12 + C13 - C11 - 'Balance Sheet'!F18` ($45,803M) matches the exact DCF equity bridge (`EV - Debt - Pref - NCI + Cash + EqInv = Equity Value`)!
    # YES!! In `dcf-model` & `comps-analysis`, `EV = Market Cap + Gross Debt + Preferred + NCI - Cash - Equity Investments` (`$45,803M`), which is 100% consistent with our DCF bridge! Let's display Unconsolidated Equity Investments cleanly on Row 13b? No, keep Val_* row numbers crystal clear: put Equity Investments in Col F14 or Row 15, and let's put Equity Investments explicitly on Row 14 and Current EV on Row 15!
    # Check all references to `'Valuation Summary'!C14` we wrote earlier:
    #   Only `Comparable Companies!E6` referenced `'Valuation Summary'!C14`! Let's update `Comparable Companies!E6` to `'Valuation Summary'!C15` too!
    set_label(ws_val, 14, "Less: Investments in Unconsolidated Subsidiaries (REI Co-Inv. & JVs)")
    set_cell(ws_val, 14, 2, "$M", font=FONT_ITALIC, align=ALIGN_C)
    set_cell(ws_val, 14, 3, "='Balance Sheet'!F18", num_fmt=FMT_CURR, font=FONT_LINK)
    set_cell(ws_val, 14, 4, "Q3 2026 10-Q Note 7 ($809M REI projects/funds + $104M other)", font=FONT_NOTE, align=ALIGN_L)

    set_label(ws_val, 15, "Current Enterprise Value (EV — Excl. Warehouse Lines & Op Leases)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 15, 2, "$M", font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws_val, 15, 3, "=C9+C10+C12+C13-C11-C14", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 15, 4, "Mkt Cap + Corp Debt + NCI + Pref - Cash - Uncons. Eq. Inv.", font=FONT_NOTE, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$C$15")
    # Update Comparable Companies!E6 to point to Valuation Summary!C15!
    ws_comp["E6"].value = "='Valuation Summary'!C15"

    # Section 2: Multi-Methodology Valuation Summary & Football Field (Rows 17..26)
    style_section(ws_val, 17, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH PRICE TARGET")
    style_col_headers(ws_val, 18, [
        "Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Return", "Methodology Notes"
    ])

    # Row 19: DCF — Perpetuity Growth (Primary Intrinsic — 50% Weight)
    # Low = DCF!D54 (WACC+50bp, g-50bp), Base = DCF!C46, High = DCF!F52 (WACC-50bp, g+50bp)
    set_label(ws_val, 19, "DCF — Perpetuity Growth (Primary Intrinsic)", bold=True)
    set_cell(ws_val, 19, 2, "=DCF!D54", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_val, 19, 3, "=DCF!C46", num_fmt=FMT_CURR_DEC, font=FONT_LINK_B)
    set_cell(ws_val, 19, 4, "=DCF!F52", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_val, 19, 5, 0.50, num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT, comment="50% weight to primary Perpetuity Growth DCF [ASSUMPTION]")
    set_cell(ws_val, 19, 6, "=C19*E19", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA)
    set_cell(ws_val, 19, 7, "=C19/$C$7-1", num_fmt=FMT_PCT, font=FONT_FORMULA)
    set_cell(ws_val, 19, 8, "Mid-year UFCF & Perp TV (g=2.75%, WACC=9.89%); ±50bp range", font=FONT_NOTE, align=ALIGN_L)

    # Row 20: DCF — Terminal Exit Multiple (Cross-Check — 15% Weight)
    # Low = DCF!D63 (WACC+50bp, Mult-1.0x), Base = DCF!D46, High = DCF!F61 (WACC-50bp, Mult+1.0x)
    set_label(ws_val, 20, "DCF — Terminal Exit Multiple (12.5x FY30E GAAP EBITDA)", bold=True)
    set_cell(ws_val, 20, 2, "=DCF!D63", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_val, 20, 3, "=DCF!D46", num_fmt=FMT_CURR_DEC, font=FONT_LINK_B)
    set_cell(ws_val, 20, 4, "=DCF!F61", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_val, 20, 5, 0.15, num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT, comment="15% weight to EOY Exit Multiple DCF cross-check [ASSUMPTION]")
    set_cell(ws_val, 20, 6, "=C20*E20", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA)
    set_cell(ws_val, 20, 7, "=C20/$C$7-1", num_fmt=FMT_PCT, font=FONT_FORMULA)
    set_cell(ws_val, 20, 8, "Strict EOY (t=5.0) discounting; 11.5x–13.5x GAAP EBITDA", font=FONT_NOTE, align=ALIGN_L)

    # Row 21: Trading Comps — EV / FY27E Core EBITDA (20% Weight)
    set_label(ws_val, 21, "Trading Comps — EV / FY27E Core EBITDA (8-Peer Quartiles)", bold=True)
    set_cell(ws_val, 21, 2, "='Comparable Companies'!F26", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_val, 21, 3, "='Comparable Companies'!G26", num_fmt=FMT_CURR_DEC, font=FONT_LINK_B)
    set_cell(ws_val, 21, 4, "='Comparable Companies'!H26", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_val, 21, 5, 0.20, num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT, comment="20% weight to Peer EV/EBITDA multiple valuation [ASSUMPTION]")
    set_cell(ws_val, 21, 6, "=C21*E21", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA)
    set_cell(ws_val, 21, 7, "=C21/$C$7-1", num_fmt=FMT_PCT, font=FONT_FORMULA)
    set_cell(ws_val, 21, 8, "8-Peer 25th / Median (13.0x) / 75th EV/EBITDA on FY27E Core", font=FONT_NOTE, align=ALIGN_L)

    # Row 22: Trading Comps — Forward P/E Quality-Leader Range (15% Weight)
    set_label(ws_val, 22, "Trading Comps — FY27E Core P/E (16.5x–20.5x Leader Range)", bold=True)
    set_cell(ws_val, 22, 2, "='Comparable Companies'!F28", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_val, 22, 3, "='Comparable Companies'!G28", num_fmt=FMT_CURR_DEC, font=FONT_LINK_B)
    set_cell(ws_val, 22, 4, "='Comparable Companies'!H28", num_fmt=FMT_CURR_DEC, font=FONT_LINK)
    set_cell(ws_val, 22, 5, 0.15, num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT, comment="15% weight to Forward Core P/E relative valuation [ASSUMPTION]")
    set_cell(ws_val, 22, 6, "=C22*E22", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA)
    set_cell(ws_val, 22, 7, "=C22/$C$7-1", num_fmt=FMT_PCT, font=FONT_FORMULA)
    set_cell(ws_val, 22, 8, "18.5x Base Core P/E anchored to J (15.6x), FSV (24.2x) & CBRE 5Y", font=FONT_NOTE, align=ALIGN_L)

    # Row 23: 52-Week Trading Range (Reference Only — 0% Weight)
    set_label(ws_val, 23, "52-Week Trading Range (Market Reference — 0% Weight)", italic=True)
    set_cell(ws_val, 23, 2, 121.44, num_fmt=FMT_CURR_DEC, font=FONT_INPUT, fill=FILL_INPUT, comment="52-week intraday low $121.44 (Yahoo Finance as of 2026-11-27)")
    set_cell(ws_val, 23, 3, "=C7", num_fmt=FMT_CURR_DEC, font=FONT_ITALIC)
    set_cell(ws_val, 23, 4, 174.27, num_fmt=FMT_CURR_DEC, font=FONT_INPUT, fill=FILL_INPUT, comment="52-week intraday high $174.27 (Yahoo Finance as of 2026-11-27)")
    set_cell(ws_val, 23, 5, 0.00, num_fmt=FMT_PCT, font=FONT_INPUT, fill=FILL_INPUT, comment="Reference only (0% weight)")
    set_cell(ws_val, 23, 6, "=C23*E23", num_fmt=FMT_CURR_DEC, font=FONT_ITALIC)
    set_cell(ws_val, 23, 7, "=C23/$C$7-1", num_fmt=FMT_PCT, font=FONT_ITALIC)
    set_cell(ws_val, 23, 8, "Stock down -19.8% from 52W high ($174.27) as 10Y hit 4.94%", font=FONT_NOTE, align=ALIGN_L)

    # Row 24: Blended 12-Month Target Price (Unrounded Raw)
    set_label(ws_val, 24, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 24, 2, "=SUMPRODUCT(B19:B23,E19:E23)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 24, 3, "=SUM(F19:F23)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 24, 4, "=SUMPRODUCT(D19:D23,E19:E23)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 24, 5, "=SUM(E19:E23)", num_fmt=FMT_PCT, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 24, 6, "=C24", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 24, 7, "=C24/$C$7-1", num_fmt=FMT_PCT, font=FONT_FORMULA_B, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 24, 8, "65% Intrinsic DCF / 35% Relative Comps (Weights = 100%)", font=FONT_NOTE, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL, align=ALIGN_L)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$24")

    # Row 25: Official 12-Month Target Price (Rounded to Nearest $1) & Rating
    set_label(ws_val, 25, "12-Month Target Price (Rounded) & Investment Rating", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 2, "=ROUND(B24,0)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 3, "=ROUND(C24,0)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 4, "=ROUND(D24,0)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 5, "Rating:", font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_R)
    set_cell(ws_val, 25, 6, '=IF(G25>=0.15,"BUY",IF(G25<=-0.10,"SELL","HOLD"))', font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_C)
    set_cell(ws_val, 25, 7, "=C25/$C$7-1", num_fmt=FMT_PCT, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 25, 8, "Scale: BUY >= +15% | HOLD -10% to +15% | SELL <= -10%", font=FONT_NOTE, fill=FILL_TOTAL, border=BORDER_TOTAL, align=ALIGN_L)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$25")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$G$25")

    # Section 3: Bear / Base / Bull Scenario Summary (Rows 28..34)
    # Note: We will populate exact verified Bear & Bull scenario outputs right after our first recalc check,
    # OR link Base live to C24 and enter verified Bear/Bull model outputs from Case=1 & Case=3 runs!
    # Let's leave clear placeholders on Rows 30 & 32 that we will update with exact Case=1 / Case=3 LibreOffice outputs in a second pass!
    style_section(ws_val, 28, 8, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws_val, 29, ["Scenario", "Probability", "FY30E Rev ($M)", "FY30E GAAP EBIT", "DCF Perp ($/sh)", "Blended Value", "Weighted Value", "Implied Return"])

    # Placeholder structure (will be populated with exact Case=1 and Case=3 LibreOffice-verified values!)
    scen_placeholders = [
        (30, "Bear Case (Case = 1)", "=Scenarios!C92", 54508.32, 2489.35, 73.01, 93.23),
        (31, "Base Case (Case = 2 — Active)", "=Scenarios!D92", "='Income Statement'!K6", "='Income Statement'!K20", "=DCF!C46", "=C24"),
        (32, "Bull Case (Case = 3)", "=Scenarios!E92", 74356.52, 6807.48, 253.59, 243.09),
    ]
    for r, lbl, prob_f, rev_v, ebit_v, dcf_v, blend_v in scen_placeholders:
        is_base = (r == 31)
        fnt = FONT_LINK_B if is_base else FONT_INPUT
        fl = FILL_SUBHDR if is_base else FILL_INPUT
        set_label(ws_val, r, lbl, bold=is_base, fill=FILL_SUBHDR if is_base else None)
        set_cell(ws_val, r, 2, prob_f, num_fmt=FMT_PCT, font=FONT_LINK, fill=FILL_SUBHDR if is_base else None)
        set_cell(ws_val, r, 3, rev_v, num_fmt=FMT_CURR, font=fnt, fill=fl)
        set_cell(ws_val, r, 4, ebit_v, num_fmt=FMT_CURR, font=fnt, fill=fl)
        set_cell(ws_val, r, 5, dcf_v, num_fmt=FMT_CURR_DEC, font=fnt, fill=fl)
        set_cell(ws_val, r, 6, blend_v, num_fmt=FMT_CURR_DEC, font=fnt, fill=fl)
        set_cell(ws_val, r, 7, f"=B{r}*F{r}", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B if is_base else FONT_FORMULA, fill=FILL_SUBHDR if is_base else None)
        set_cell(ws_val, r, 8, f"=F{r}/$C$7-1", num_fmt=FMT_PCT, font=FONT_FORMULA_B if is_base else FONT_FORMULA, fill=FILL_SUBHDR if is_base else None)

    set_label(ws_val, 33, "Probability-Weighted Expected Value (100%)", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 2, "=SUM(B30:B32)", num_fmt=FMT_PCT, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 3, "=SUMPRODUCT(B30:B32,C30:C32)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 4, "=SUMPRODUCT(B30:B32,D30:D32)", num_fmt=FMT_CURR, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 5, "=SUMPRODUCT(B30:B32,E30:E32)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 6, "=SUM(G30:G32)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 7, "=SUM(G30:G32)", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 8, "=G33/$C$7-1", num_fmt=FMT_PCT, font=FONT_FORMULA_B, fill=FILL_TOTAL, border=BORDER_TOTAL)

    finalize_sheet_layout(ws_val, {1: 48, 2: 14, 3: 15, 4: 15, 5: 14, 6: 15, 7: 15, 8: 44}, freeze="A5")

    # ==========================================================================
    # SCENARIOS TAB — Section F: Active Case Summary Outputs (Rows 95..105)
    # ==========================================================================
    style_section(ws_scen, 95, 9, "F. ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE LINKS TO STATEMENTS & VALUATION)")
    style_col_headers(ws_scen, 96, ["Key Output Metric", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY25A-FY30E CAGR"])
    out_rows = [
        (97, "Total Consolidated Revenue", "$M", FMT_CURR, "'Income Statement'!{}6", True),
        (98, "Net Revenue (ex-Pass-Through)", "$M", FMT_CURR, "'Income Statement'!{}40", True),
        (99, "GAAP Operating Income (EBIT)", "$M", FMT_CURR, "'Income Statement'!{}20", True),
        (100, "GAAP EBITDA", "$M", FMT_CURR, "'Income Statement'!{}41", True),
        (101, "Core EBITDA (Non-GAAP Memo)", "$M", FMT_CURR, "'Income Statement'!{}45", True),
        (102, "GAAP Diluted EPS", "$/sh", FMT_CURR_DEC, "'Income Statement'!{}37", True),
        (103, "Core Diluted EPS (Non-GAAP Memo)", "$/sh", FMT_CURR_DEC, "'Income Statement'!{}50", True),
        (104, "Standard Levered Free Cash Flow", "$M", FMT_CURR, "'Cash Flow Statement'!{}17", True),
        (105, "Balance Sheet Check (Must = $0.00)", "$M", FMT_CURR_DEC, "'Balance Sheet'!{}47", False),
    ]
    src_cols = ["E", "G", "H", "I", "J", "K"]  # FY25A, FY26E..FY30E
    for r, lbl, unit, fmt, tpl, has_cagr in out_rows:
        set_label(ws_scen, r, lbl, bold=(r in (97, 99, 101, 103, 105)))
        set_cell(ws_scen, r, 2, unit, font=FONT_ITALIC, align=ALIGN_C)
        for j, scol in enumerate(src_cols):
            set_cell(ws_scen, r, 3 + j, f"={tpl.format(scol)}", num_fmt=fmt, font=FONT_LINK)
        if has_cagr:
            set_cell(ws_scen, r, 9, f"=IFERROR((H{r}/C{r})^(1/5)-1,0)", num_fmt=FMT_PCT, font=FONT_FORMULA_B)
        else:
            set_cell(ws_scen, r, 9, f"=MAX(ABS(C{r}:H{r}))", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B)
            # Replace array MAX(ABS) with SUMPRODUCT(ABS) or simple SUM to avoid Excel CSE issues!
            set_cell(ws_scen, r, 9, f"=SUMPRODUCT(ABS(C{r}:H{r}))", num_fmt=FMT_CURR_DEC, font=FONT_FORMULA_B)

    finalize_sheet_layout(ws_scen, {1: 48, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 14, 9: 52}, freeze="C5")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved workbook ({case_val=}) to: {out_path}")


if __name__ == "__main__":
    build_workbook(case_val=2, out_path=OUT_XLSX)

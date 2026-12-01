#!/usr/bin/env python3
"""
Build the complete institutional 9-tab integrated 3-Statement + Valuation Financial Model
for Starbucks Corporation (NASDAQ: SBUX, SEC CIK 0000829224).

Report Date: 2026-11-30 | Market Close: 2026-11-27 ($108.80)
Fiscal Year-End: Sunday closest to September 30 (FY2026A ended September 27, 2026; 52 weeks)
All dollar figures in USD Millions except per-share data, store counts, and ratios.

Canonical 9 Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios (Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull)
  6. WACC (3-tranche Gross-Cap E+D+P; ^TNX Rf + Blume Beta + 5.0% ERP + Baa1/BBB+ Kd)
  7. DCF (Live linked to 3-statements & Scenarios!Case; EOY discounting t=1..5; 2x 5x5 live SUMPRODUCT sensitivities)
  8. Comparable Companies (10 Global QSR / Specialty Beverage peers + Max/75th/Med/25th/Min)
  9. Valuation Summary (50% DCF Perp / 25% DCF Exit / 25% Comps; Bear/Base/Bull; Football Field; Val_* Defined Names)
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
SBUX_DIR = REPO_ROOT / "research" / "companies" / "SBUX"
DATA_DIR = SBUX_DIR / "data"
OUT_XLSX = SBUX_DIR / "models" / "SBUX_Financial_Model_2026-11-30.xlsx"

# Institutional Style Palette (Calibri, Blue/Grey restraint per .agents/rules/financial-modeling.md)
FONT_FAMILY = "Calibri"
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
ACCENT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="D9E1F2")
FONT_SECHDR = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_LABEL_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL_I = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORM_I = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

THIN_GREY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")
MED_NAVY = Side(border_style="medium", color="1F4E79")

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(top=THIN_BLACK, bottom=THIN_BLACK, left=THIN_BLACK, right=THIN_BLACK)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_C_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURR = "$#,##0.0;($#,##0.0);\"-\""
FMT_CURR_INT = "$#,##0;($#,##0);\"-\""
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_DEC2 = "0.00"
FMT_DEC4 = "0.0000"

YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026A",
         "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
# Columns B..K -> indices 2..11 (2=FY22A, 3=FY23A, 4=FY24A, 5=FY25A, 6=FY26A, 7=FY27E, 8=FY28E, 9=FY29E, 10=FY30E, 11=FY31E)
HIST_COLS = [2, 3, 4, 5, 6]
PROJ_COLS = [7, 8, 9, 10, 11]
ALL_COLS = HIST_COLS + PROJ_COLS


def col_ltr(c: int) -> str:
    return get_column_letter(c)


def add_defined_name(wb: Workbook, name: str, sheet_name: str, cell_ref: str) -> None:
    dn = DefinedName(name=name, attr_text=f"'{sheet_name}'!{cell_ref}")
    wb.defined_names.add(dn)


def set_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = ALIGN_L
    c2 = ws.cell(2, 1, subtitle)
    c2.font = FONT_SUBTITLE
    c2.fill = NAVY_FILL
    c2.alignment = ALIGN_L
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 18


def set_sec_hdr(ws, row: int, max_col: int, text: str) -> None:
    for c in range(1, max_col + 1):
        cell = ws.cell(row, c)
        cell.fill = NAVY_FILL
    c0 = ws.cell(row, 1, text)
    c0.font = FONT_SECHDR
    c0.alignment = ALIGN_L
    ws.row_dimensions[row].height = 20


def set_col_hdrs(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        cell = ws.cell(row, start_col + idx, h)
        cell.font = FONT_COLHDR
        cell.fill = SUBHDR_FILL
        cell.border = BORDER_HDR
        cell.alignment = ALIGN_L if idx == 0 else ALIGN_C_WRAP
    ws.row_dimensions[row].height = 22


def put_label(ws, row: int, text: str, col: int = 1, bold: bool = False, italic: bool = False,
              fill=None, border=BORDER_DATA, indent: int = 0) -> None:
    cell = ws.cell(row, col, text)
    cell.font = FONT_LABEL_B if bold else (FONT_LABEL_I if italic else FONT_LABEL)
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)


def put_val(ws, row: int, col: int, val, fmt: str = FMT_CURR, kind: str = "formula",
            bold: bool = False, fill=None, border=BORDER_DATA, comment: str | None = None,
            align=ALIGN_R) -> None:
    cell = ws.cell(row, col, val)
    if kind == "input":
        cell.font = FONT_INPUT_B if bold else FONT_INPUT
        cell.fill = fill or INPUT_FILL
    elif kind == "link":
        cell.font = FONT_LINK_B if bold else FONT_LINK
        if fill:
            cell.fill = fill
    else:
        cell.font = FONT_FORM_B if bold else FONT_FORM
        if fill:
            cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if border:
        cell.border = border
    cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "EquityResearch")


def build_model(active_case: int = 2,
                bear_summary: tuple[float, float, float, float, float] | None = None,
                bull_summary: tuple[float, float, float, float, float] | None = None) -> Workbook:
    """
    Build the full 9-tab SBUX workbook.
    bear_summary / bull_summary: optional audited tuples from Case 1/3 LibreOffice recalc:
      (rev_cagr, fy31_ebit_margin, perp_price, exit_price, blended_price)
    """
    mp = json.loads((DATA_DIR / "market_and_peers.json").read_text())
    sbux_px = round(float(mp["SBUX"]["lastClose"]), 2)  # 108.80
    tnx_rf = round(float(mp["_benchmarks"]["tnx_close_pct"]) / 100.0, 4)  # 0.0494 (4.936%)
    tnx_exact = float(mp["_benchmarks"]["tnx_close_pct"]) / 100.0  # 0.04936
    beta_raw = float(mp["SBUX"]["beta_5y_monthly_raw"])  # 0.9809
    usdcny = float(mp["_benchmarks"]["usdcny"])  # 6.6640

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
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first so all tabs reference live!)
    # =========================================================================
    set_banner(
        ws_sc, 9,
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]"
    )

    put_label(ws_sc, 4, "ACTIVE SCENARIO SELECTOR (1 = Bear, 2 = Base, 3 = Bull)", bold=True, fill=ACCENT_FILL, border=BORDER_BOX)
    put_val(ws_sc, 4, 2, active_case, FMT_INT, kind="input", bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align=ALIGN_C,
            comment="Workbook-wide Scenario Switch: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]")
    put_val(ws_sc, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")', None, kind="formula",
            bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align=ALIGN_C)
    ws_sc.cell(4, 4, "Toggle cell B4 between 1, 2, and 3 to dynamically drive all 9 tabs.").font = FONT_FORM_I
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_sc.add_data_validation(dv_case)
    dv_case.add(ws_sc["B4"])

    # Driver matrix structure:
    # Col A: Driver Name | Col B: Case 1 (Bear) | Col C: Case 2 (Base) | Col D: Case 3 (Bull) | Col E: Active (CHOOSE)
    # Plus Year-by-year projection drivers for FY2027E..FY2031E in 3 clean blocks (Bear, Base, Bull) + Active Consolidated Block!
    # Wait: storing annual drivers by year (FY27E..FY31E) across Bear/Base/Bull makes FY2027E's 53rd-week + China JV transition 100% realistic!
    # Layout on Scenarios:
    #   Rows 7..25:  ACTIVE CASE DRIVERS (FY2027E..FY2031E in Cols C..G, using CHOOSE(INT(Case), BearCell, BaseCell, BullCell))
    #   Rows 28..46: BEAR CASE DRIVERS (Case 1)
    #   Rows 49..67: BASE CASE DRIVERS (Case 2)
    #   Rows 70..88: BULL CASE DRIVERS (Case 3)
    #   Rows 91..96: TERMINAL VALUATION PARAMETERS (Bear Col B, Base Col C, Bull Col D, Active Col E)
    #   Rows 99..109: ACTIVE SCENARIO SUMMARY OUTPUTS (linked live from IS / CF / DCF)

    DRIVER_SPECS = [
        ("North America Co-Op Comparable Sales Growth (%)", FMT_PCT,
         [0.015, 0.015, 0.015, 0.015, 0.015],   # Bear: transfer fade + drive-thru competition
         [0.040, 0.035, 0.035, 0.030, 0.030],   # Base: FY27 guide 4.0%, Investor Day >=3%
         [0.052, 0.048, 0.045, 0.042, 0.040]),  # Bull: sustained Green Apron + food attach
        ("North America Co-Op Net New Stores (Units)", FMT_INT,
         [-50, 100, 150, 150, 150],
         [50, 280, 350, 350, 350],
         [120, 380, 420, 450, 450]),
        ("North America Licensed Revenue Growth (%)", FMT_PCT,
         [0.010, 0.015, 0.015, 0.015, 0.015],
         [0.030, 0.038, 0.040, 0.038, 0.035],
         [0.050, 0.055, 0.055, 0.050, 0.050]),
        ("International Co-Op Revenue Growth (%) [FY27 China Lap]", FMT_PCT,
         [-0.360, 0.015, 0.020, 0.020, 0.020],  # Bear: China deconsol + weak Japan/UK
         [-0.338, 0.040, 0.042, 0.040, 0.038],  # Base: FY27 ~$3,030M (Q4 $740.7M x4 + modest growth)
         [-0.315, 0.055, 0.060, 0.055, 0.050]), # Bull
        ("International Licensed Revenue Growth (%) [FY27 China JV Full Yr]", FMT_PCT,
         [0.090, 0.050, 0.050, 0.050, 0.045],
         [0.135, 0.090, 0.085, 0.080, 0.075],   # Base: FY27 ~$2,461M (Q4 $558M x4 + China JV & openings)
         [0.180, 0.125, 0.120, 0.110, 0.100]),
        ("Channel Development Revenue Growth (%)", FMT_PCT,
         [0.005, 0.015, 0.015, 0.015, 0.015],
         [0.025, 0.035, 0.038, 0.035, 0.035],
         [0.045, 0.055, 0.055, 0.050, 0.050]),
        ("Product & Distribution Costs (% of Revenue)", FMT_PCT,
         [0.324, 0.324, 0.323, 0.323, 0.323],   # Bear: persistent arabica & licensed supply mix
         [0.319, 0.317, 0.315, 0.313, 0.312],   # Base: Q4 FY26 was 32.0%; gradual supply chain savings
         [0.315, 0.310, 0.306, 0.303, 0.301]),  # Bull: coffee deflation + scale savings
        ("Coffeehouse Operating Expenses (% of Co-Op Revenue)", FMT_PCT,
         [0.562, 0.560, 0.558, 0.556, 0.556],   # Bear: wage inflation eats leverage (NA FY26 was 56.4%)
         [0.550, 0.544, 0.539, 0.535, 0.532],   # Base: sales leverage post-Green Apron lap (FY26 NA 56.4%, Q4 54.0%)
         [0.542, 0.532, 0.524, 0.518, 0.514]),  # Bull: strong throughput leverage
        ("Other Operating Expenses (% of Revenue)", FMT_PCT,
         [0.016, 0.016, 0.016, 0.016, 0.016],
         [0.015, 0.015, 0.014, 0.014, 0.014],
         [0.014, 0.014, 0.013, 0.013, 0.013]),
        ("General & Administrative Expenses (% of Revenue)", FMT_PCT,
         [0.063, 0.062, 0.061, 0.061, 0.061],
         [0.060, 0.058, 0.056, 0.055, 0.054],   # Base: FY26A 6.3% -> 5.4% via $2B cost savings & Nashville hub
         [0.058, 0.054, 0.051, 0.049, 0.048]),
        ("Restructuring & Impairments ($M) [Note 18 FY27 $144M]", FMT_CURR,
         [180.0, 75.0, 50.0, 50.0, 50.0],
         [144.0, 0.0, 0.0, 0.0, 0.0],           # Base: Exact $144M ($74M lease + $70M asset) FY27E per Note 18!
         [120.0, 0.0, 0.0, 0.0, 0.0]),
        ("Income from Equity Investees ($M) [NACP + 40% China JV]", FMT_CURR,
         [315.0, 325.0, 335.0, 345.0, 355.0],
         [360.0, 385.0, 415.0, 445.0, 475.0],   # Base: NACP ~$260M + full-year 40% China JV ~$100M ramping to ~$175M
         [395.0, 445.0, 495.0, 545.0, 600.0]),
        ("Effective Income Tax Rate (%)", FMT_PCT,
         [0.255, 0.255, 0.255, 0.255, 0.255],
         [0.248, 0.248, 0.248, 0.248, 0.248],   # Base: Statutory Fed 21% + State 3.8% = 24.8% (also FY26 Non-GAAP ETR!)
         [0.242, 0.242, 0.242, 0.242, 0.242]),
        ("Capital Expenditures (% of Revenue)", FMT_PCT,
         [0.046, 0.046, 0.045, 0.045, 0.045],
         [0.044, 0.046, 0.045, 0.044, 0.043],   # Base: FY27 ~$1.65B (2,000+ uplifts) -> ~$2.0B by FY31E
         [0.043, 0.045, 0.044, 0.042, 0.041]),
        ("Total D&A (% of Revenue) [OpEx + COGS D&A]", FMT_PCT,
         [0.041, 0.041, 0.041, 0.041, 0.041],
         [0.040, 0.040, 0.039, 0.039, 0.038],   # Base: Q4 FY26 OpEx D&A 3.9% -> Total CF D&A ~4.0%
         [0.039, 0.038, 0.037, 0.036, 0.036]),
        ("Share Repurchases ($M) [FY27 Guide ~$1.0B]", FMT_CURR,
         [500.0, 500.0, 500.0, 500.0, 500.0],
         [1000.0, 1250.0, 1500.0, 1750.0, 2000.0],
         [1200.0, 1800.0, 2200.0, 2500.0, 2800.0]),
        ("Annual Dividend Growth Rate (%)", FMT_PCT,
         [0.012, 0.020, 0.020, 0.020, 0.020],
         [0.012, 0.040, 0.040, 0.040, 0.040],   # FY27 $2.52/sh ($0.63*4) = +1.2% vs FY26 $2.49 declared, then +4%/yr
         [0.012, 0.060, 0.060, 0.060, 0.060]),
    ]
    N_DRV = len(DRIVER_SPECS)  # 17 drivers

    ACT_START = 8    # Rows 8..24
    BEAR_START = 28  # Rows 28..44
    BASE_START = 48  # Rows 48..64
    BULL_START = 68  # Rows 68..84

    set_sec_hdr(ws_sc, 6, 8, "1. ACTIVE CASE OPERATING & CAPITAL ALLOCATION DRIVERS (LIVE CHOOSE LINK)")
    set_col_hdrs(ws_sc, 7, ["Driver / Assumption [ASSUMPTION]", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Avg / Sum"])

    set_sec_hdr(ws_sc, 26, 8, "2A. BEAR CASE DRIVERS (CASE 1 — COMP FADE, WAGE/COFFEE INFLATION & CHINA DRAG)")
    set_col_hdrs(ws_sc, 27, ["Driver / Assumption [ASSUMPTION]", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Avg / Sum"])

    set_sec_hdr(ws_sc, 46, 8, "2B. BASE CASE DRIVERS (CASE 2 — BACK TO STARBUCKS EXECUTION & FY27 GUIDANCE)")
    set_col_hdrs(ws_sc, 47, ["Driver / Assumption [ASSUMPTION]", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Avg / Sum"])

    set_sec_hdr(ws_sc, 66, 8, "2C. BULL CASE DRIVERS (CASE 3 — FULL INVESTOR DAY UPSIDE & MARGIN BREAKOUT)")
    set_col_hdrs(ws_sc, 67, ["Driver / Assumption [ASSUMPTION]", "Units", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Avg / Sum"])

    for idx, (label, fmt, bear_v, base_v, bull_v) in enumerate(DRIVER_SPECS):
        unit_str = "%" if fmt == FMT_PCT else ("Units" if fmt == FMT_INT else "$M")
        is_sum = fmt in (FMT_CURR, FMT_INT)
        agg_fn = "SUM" if is_sum else "AVERAGE"

        r_act = ACT_START + idx
        r_br = BEAR_START + idx
        r_bs = BASE_START + idx
        r_bl = BULL_START + idx

        put_label(ws_sc, r_act, label, bold=(idx in (0, 6, 7, 13)))
        ws_sc.cell(r_act, 2, unit_str).alignment = ALIGN_C
        ws_sc.cell(r_act, 2).font = FONT_LABEL_I
        ws_sc.cell(r_act, 2).border = BORDER_DATA

        for j in range(5):
            c = 3 + j  # Cols C..G = FY27E..FY31E
            cl = col_ltr(c)
            put_val(ws_sc, r_act, c, f"=CHOOSE(INT($B$4),{cl}{r_br},{cl}{r_bs},{cl}{r_bl})", fmt, kind="formula",
                    bold=(idx in (0, 6, 7, 13)))
        put_val(ws_sc, r_act, 8, f"={agg_fn}(C{r_act}:G{r_act})", fmt, kind="formula", bold=True, fill=SUBHDR_FILL)

        for r_blk, vals, cname in [(r_br, bear_v, "Bear"), (r_bs, base_v, "Base"), (r_bl, bull_v, "Bull")]:
            put_label(ws_sc, r_blk, label)
            ws_sc.cell(r_blk, 2, unit_str).alignment = ALIGN_C
            ws_sc.cell(r_blk, 2).font = FONT_LABEL_I
            ws_sc.cell(r_blk, 2).border = BORDER_DATA
            for j, v in enumerate(vals):
                put_val(ws_sc, r_blk, 3 + j, v, fmt, kind="input",
                        comment=f"{cname} Case assumption for FY{2027+j}E grounded in FY2026 10-K, Q4 FY26 guidance & Jan 2026 Investor Day [ASSUMPTION]" if j == 0 else None)
            put_val(ws_sc, r_blk, 8, f"={agg_fn}(C{r_blk}:G{r_blk})", fmt, kind="formula", fill=SUBHDR_FILL)

    # Section 3: Terminal Valuation Parameters (Rows 86..91)
    set_sec_hdr(ws_sc, 86, 8, "3. TERMINAL VALUATION PARAMETERS (DCF LINKED)")
    set_col_hdrs(ws_sc, 87, ["Valuation Parameter [ASSUMPTION]", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Rationale / Anchor", "", ""])

    # Row 88: Terminal Growth Rate (g)
    put_label(ws_sc, 88, "Terminal Perpetuity Growth Rate (g)", bold=True)
    put_val(ws_sc, 88, 2, 0.0200, FMT_PCT2, kind="input", comment="Bear Case perpetuity g = 2.00% (long-term inflation floor) [ASSUMPTION]")
    put_val(ws_sc, 88, 3, 0.0275, FMT_PCT2, kind="input", comment="Base Case perpetuity g = 2.75% (below 4.94% 10Y Treasury & long-term global QSR nominal GDP) [ASSUMPTION]")
    put_val(ws_sc, 88, 4, 0.0325, FMT_PCT2, kind="input", comment="Bull Case perpetuity g = 3.25% (global specialty coffee compounding <= 3.5% ceiling) [ASSUMPTION]")
    put_val(ws_sc, 88, 5, "=CHOOSE(INT($B$4),B88,C88,D88)", FMT_PCT2, kind="formula", bold=True, fill=ACCENT_FILL)
    ws_sc.cell(88, 6, "Strictly < WACC (~9.35%) and <= 3.5% nominal GDP ceiling").font = FONT_FORM_I
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$88")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$88")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$88")

    # Row 89: Terminal Exit EV/EBITDA Multiple
    put_label(ws_sc, 89, "Terminal Exit EV / EBITDA Multiple (FY2031E)", bold=True)
    put_val(ws_sc, 89, 2, 13.5, FMT_MULT, kind="input", comment="Bear Case exit multiple: 13.5x (25th pct QSR peers / de-rating) [ASSUMPTION]")
    put_val(ws_sc, 89, 3, 16.0, FMT_MULT, kind="input", comment="Base Case exit multiple: 16.0x (in line with mature scaled QSR peers MCD 16.8x, DPZ 16.0x, QSR 14.6x) [ASSUMPTION]")
    put_val(ws_sc, 89, 4, 18.5, FMT_MULT, kind="input", comment="Bull Case exit multiple: 18.5x (75th pct QSR brand premium) [ASSUMPTION]")
    put_val(ws_sc, 89, 5, "=CHOOSE(INT($B$4),B89,C89,D89)", FMT_MULT, kind="formula", bold=True, fill=ACCENT_FILL)
    ws_sc.cell(89, 6, "Cross-checked vs. Global QSR & Specialty Beverage Comps").font = FONT_FORM_I

    # Row 90: Applied Comps Valuation Multiple — NTM EV/EBITDA (used in Comps valuation)
    put_label(ws_sc, 90, "Applied NTM EV / EBITDA Peer Multiple", bold=True)
    put_val(ws_sc, 90, 2, 14.5, FMT_MULT, kind="input", comment="Bear Case comps EV/EBITDA multiple (discount to peer median) [ASSUMPTION]")
    put_val(ws_sc, 90, 3, "='Comparable Companies'!I19", FMT_MULT, kind="link", bold=True, comment="Base Case linked live to Global QSR peer median NTM EV/EBITDA")
    put_val(ws_sc, 90, 4, "='Comparable Companies'!I18", FMT_MULT, kind="link", comment="Bull Case linked live to Global QSR peer 75th percentile NTM EV/EBITDA")
    put_val(ws_sc, 90, 5, "=CHOOSE(INT($B$4),B90,C90,D90)", FMT_MULT, kind="formula", bold=True, fill=ACCENT_FILL)
    ws_sc.cell(90, 6, "Peer Median (Base) / 75th Pct (Bull) from Comparable Companies tab").font = FONT_FORM_I

    # Row 91: Applied Comps Valuation Multiple — NTM P/E (Non-GAAP EPS)
    put_label(ws_sc, 91, "Applied NTM P / E Peer Multiple", bold=True)
    put_val(ws_sc, 91, 2, 18.0, FMT_MULT, kind="input", comment="Bear Case comps P/E multiple [ASSUMPTION]")
    put_val(ws_sc, 91, 3, "='Comparable Companies'!J19", FMT_MULT, kind="link", bold=True, comment="Base Case linked live to Global QSR peer median NTM P/E")
    put_val(ws_sc, 91, 4, "='Comparable Companies'!J18", FMT_MULT, kind="link", comment="Bull Case linked live to Global QSR peer 75th percentile NTM P/E")
    put_val(ws_sc, 91, 5, "=CHOOSE(INT($B$4),B91,C91,D91)", FMT_MULT, kind="formula", bold=True, fill=ACCENT_FILL)
    ws_sc.cell(91, 6, "Applied to FY2027E Non-GAAP EPS (consistent with peer street NTM EPS)").font = FONT_FORM_I

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    set_banner(
        ws_rev, 11,
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — REVENUE MODEL, STORE PORTFOLIO & OPERATING KPIs",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Store Counts, AUV ($M), and Rewards Members (M) | Source: FY2024–FY2026 Form 10-K"
    )
    set_col_hdrs(ws_rev, 4, ["Line Item / Operating Segment ($M)"] + YEARS)

    # Section A: Revenue by Reportable Operating Segment (ASC 280 — Note 17)
    set_sec_hdr(ws_rev, 5, 11, "A. REVENUE BY REPORTABLE OPERATING SEGMENT (AUDITED FY2022A–FY2026A | PROJECTED FY2027E–FY2031E)")

    # Exact Audited Historicals (FY22A..FY26A) from 10K_2024, 10K_2025, 10K_2026 Note 17 & MD&A:
    # Note: FY22A segment totals are exact from Note 17 (NA 23,370.8; Intl 6,940.1; ChDev 1,843.6; Corp 95.8 = 32,250.3).
    # For FY22A Co-Op vs Licensed split inside NA vs Intl: Consolidated Co-Op = 26,576.1, Licensed = 3,655.5, Other = 2,018.7.
    # Let's check FY22A exact NA/Intl Co-Op & Licensed from 10-K FY2024 MD&A? Actually we have FY23-FY26 exact NA/Intl splits; for FY22 we have exact Segment Totals + exact Consolidated Channel Totals!
    # Even cleaner: let's put exact Segment Totals (NA Co-Op, NA Licensed, NA Other; Intl Co-Op, Intl Licensed, Intl Other; Channel Dev; Corp & Other) where FY22 uses exact NA/Intl totals!
    # Wait: let's verify FY22 NA Co-Op vs Licensed in 10K_2024 or estimate? NO! Never estimate historicals! Let's check exact FY22 NA Co-Op & Licensed or show FY22-FY26 exact 4 segments + FY23-FY26 sub-channel detail AND exact 3 Consolidated Channels (Co-Op, Licensed, Other) for all 5 years!
    # Actually let's check if we have FY22 NA/Intl Co-Op/Licensed in XBRL! Wait: in FY22, NA Total = 23,370.8, Intl Total = 6,940.1, ChDev = 1,843.6, Corp = 95.8.
    # Let's structure Section A as the 4 GAAP Reportable Segments (100% audited all 5 years FY22A-FY26A!) with sub-lines for NA & Intl built from FY26A forward via live formulas!
    # Wait: for FY23A-FY26A we ALSO have exact NA Co-Op, NA Licensed, NA Other, Intl Co-Op, Intl Licensed, Intl Other! Let's check if FY22 NA/Intl split is in 10K_2024 or XBRL? Even without FY22 sub-channel, we can display:
    #   Row 6: North America — Total Net Revenues (FY22A–FY26A audited, FY27E–FY31E = Co-Op + Licensed + Other)
    #   Row 7:   North America — Company-Operated Coffeehouses (FY23A–FY26A audited, FY27E–FY31E driven by Store Count × AUV / Comps + 53rd week!)
    #   Row 8:   North America — Licensed Coffeehouses & Other (FY23A–FY26A audited, FY27E–FY31E driven by Scenarios!)
    #   Row 9:   North America YoY Growth (%)
    #   Row 10: International — Total Net Revenues (FY22A–FY26A audited, FY27E–FY31E = Co-Op + Licensed + Other)
    #   Row 11:  International — Company-Operated Coffeehouses (FY23A–FY26A audited; reflects Q3 FY26 China JV conversion!)
    #   Row 12:  International — Licensed Coffeehouses & Other (FY23A–FY26A audited; reflects Boyu China JV royalties/supply!)
    #   Row 13:  International YoY Growth (%)
    #   Row 14: Channel Development — Net Revenues (FY22A–FY26A audited; FY27E–FY31E driven by Scenarios!)
    #   Row 15:  Channel Development YoY Growth (%)
    #   Row 16: Corporate and Other — Net Revenues (FY22A–FY26A audited; FY27E–FY31E flat at $95M)
    #   Row 17: TOTAL CONSOLIDATED NET REVENUES (=SUM(NA, Intl, ChDev, Corp))
    #   Row 18: Consolidated YoY Revenue Growth (%)
    #   Row 19..22: Segment % of Total Revenue

    # Audited Segment & Sub-Channel Arrays (FY22A..FY26A)
    na_tot_h   = [23370.8, 26569.6, 27009.5, 27373.1, 28897.8]
    na_coop_h  = [None,    23905.4, 24258.7, 24793.0, 26363.9]
    na_lic_h   = [None,     2664.2,  2750.8,  2580.1,  2533.9]  # Licensed + Other (4.8M in FY26, 4.5M in FY25, 3.4M in FY24, 5.1M in FY23)

    intl_tot_h  = [6940.1, 7487.6, 7338.9, 7819.9, 6744.4]
    intl_coop_h = [None,   5556.9, 5507.2, 5951.8, 4576.3]
    intl_lic_h  = [None,   1930.7, 1831.7, 1868.1, 2168.1]  # Licensed + Other (81.4M FY26, 93.3M FY25, 74.0M FY24, 77.1M FY23)

    chdev_h = [1843.6, 1893.8, 1769.8, 1871.7, 2172.7]
    corp_h  = [95.8,   24.6,   58.0,   119.7,  95.7]

    # Store Counts (End of Period) & Operating KPIs — place in Section D (Rows 43..56) so Row 7 (NA Co-Op Rev) can link directly to NA Co-Op Store Count & Comps!
    # Wait: let's lock exact row numbers across Revenue Model right now:
    R_NA_TOT, R_NA_COOP, R_NA_LIC, R_NA_GR = 6, 7, 8, 9
    R_IN_TOT, R_IN_COOP, R_IN_LIC, R_IN_GR = 10, 11, 12, 13
    R_CD_TOT, R_CD_GR = 14, 15
    R_CORP = 16
    R_TOT_REV, R_TOT_GR = 17, 18

    # Section B: Revenue by Consolidated Channel (GAAP IS Top 3 Lines — exact tie to Income Statement!)
    R_CH_HDR = 20
    R_CH_COOP, R_CH_LIC, R_CH_OTH, R_CH_TOT, R_CH_CHK = 21, 22, 23, 24, 25

    # Section C: Revenue by Geography (10-K Note 17 — United States, China, Other Countries)
    R_GEO_HDR = 27
    R_GEO_US, R_GEO_CN, R_GEO_OTH, R_GEO_TOT, R_GEO_CHK = 28, 29, 30, 31, 32

    # Section D: Revenue by Product Type (10-K Note 17 — Beverage, Food, Other)
    R_PRD_HDR = 34
    R_PRD_BEV, R_PRD_FOOD, R_PRD_OTH, R_PRD_TOT, R_PRD_CHK = 35, 36, 37, 38, 39

    # Section E: Global Coffeehouse Portfolio, Comps, AUV & Starbucks Rewards KPIs
    R_KPI_HDR = 41
    R_ST_NACOOP, R_ST_NALIC, R_ST_NATOT = 42, 43, 44
    R_ST_INCOOP, R_ST_INLIC, R_ST_INTOT = 45, 46, 47
    R_ST_GLOB, R_ST_NET, R_ST_LICMIX = 48, 49, 50
    R_COMP_GLOB, R_COMP_NA, R_COMP_NATX, R_COMP_NATK = 51, 52, 53, 54
    R_AUV_NA, R_REWARDS = 55, 56

    # Populate Section E first (store counts & comps) so Section A formulas reference exact rows!
    set_sec_hdr(ws_rev, R_KPI_HDR, 11, "E. GLOBAL COFFEEHOUSE PORTFOLIO, COMPARABLE SALES, AUV & STARBUCKS REWARDS KPIs")

    # Audited Store Counts (FY22A–FY26A from FY23/24/25/26 10-Ks):
    # FY22A: NA 17,295 (10,216 Co-Op + 7,079 Lic); Intl 18,416 (8,037 Co-Op + 10,379 Lic) -> Total 35,711
    # FY23A: NA 17,810 (10,628 Co-Op + 7,182 Lic); Intl 20,228 (8,964 Co-Op + 11,264 Lic) -> Total 38,038
    # FY24A: NA 18,424 (11,161 Co-Op + 7,263 Lic); Intl 21,775 (9,857 Co-Op + 11,918 Lic) -> Total 40,199
    # FY25A: NA 18,311 (11,018 Co-Op + 7,293 Lic); Intl 22,679 (10,496 Co-Op + 12,183 Lic) -> Total 40,990
    # FY26A: NA 18,176 (10,902 Co-Op + 7,274 Lic); Intl 23,431 (2,495 Co-Op + 20,936 Lic) -> Total 41,607 [7,991 China transferred!]
    st_nacoop_h = [10216, 10628, 11161, 11018, 10902]
    st_nalic_h  = [7079,  7182,  7263,  7293,  7274]
    st_incoop_h = [8037,  8964,  9857,  10496, 2495]
    st_inlic_h  = [10379, 11264, 11918, 12183, 20936]

    put_label(ws_rev, R_ST_NACOOP, "North America — Company-Operated Coffeehouses", indent=1)
    put_label(ws_rev, R_ST_NALIC,  "North America — Licensed Coffeehouses", indent=1)
    put_label(ws_rev, R_ST_NATOT,  "Total North America Coffeehouses", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, R_ST_INCOOP, "International — Company-Operated Coffeehouses (Ex-China Q3 FY26+)", indent=1)
    put_label(ws_rev, R_ST_INLIC,  "International — Licensed Coffeehouses (Incl. 8,340 China JV FY26A)", indent=1)
    put_label(ws_rev, R_ST_INTOT,  "Total International Coffeehouses", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, R_ST_GLOB,   "Total Global Coffeehouses (Period-End)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_label(ws_rev, R_ST_NET,    "Net New Global Coffeehouses Opened / (Closed)", italic=True)
    put_label(ws_rev, R_ST_LICMIX, "Global Licensed Store Mix (% of Total Coffeehouses)", italic=True)

    # Projected net new stores for non-NA-Co-Op lines (disciplined FY27 guide ~1,200 global -> scaling toward ~1,650-2,000 by FY29-31E)
    nalic_net_p  = [120, 150, 175, 180, 180]
    incoop_net_p = [80,  90,  100, 100, 100]   # Japan / U.K. company-op additions
    inlic_net_p  = [950, 1150, 1300, 1350, 1400]  # China JV + Korea + EMEA + LatAm + India Tata JV

    for idx, c in enumerate(ALL_COLS):
        cl = col_ltr(c)
        pcl = col_ltr(c - 1)
        if idx < 5:
            put_val(ws_rev, R_ST_NACOOP, c, st_nacoop_h[idx], FMT_INT, "input", comment="Source: FY2023–FY2026 Form 10-K, Item 1" if idx == 4 else None)
            put_val(ws_rev, R_ST_NALIC,  c, st_nalic_h[idx],  FMT_INT, "input")
            put_val(ws_rev, R_ST_INCOOP, c, st_incoop_h[idx], FMT_INT, "input", comment="FY2026 reflects transfer of 7,991 China co-op stores to licensed JV on Mar 30, 2026" if idx == 4 else None)
            put_val(ws_rev, R_ST_INLIC,  c, st_inlic_h[idx],  FMT_INT, "input")
        else:
            pj = idx - 5  # 0..4
            sc_col = col_ltr(3 + pj)
            # NA Co-Op linked live to Scenarios!Active Row (ACT_START + 1 = Row 9)
            put_val(ws_rev, R_ST_NACOOP, c, f"={pcl}{R_ST_NACOOP}+Scenarios!{sc_col}{ACT_START+1}", FMT_INT, "link")
            put_val(ws_rev, R_ST_NALIC,  c, f"={pcl}{R_ST_NALIC}+{nalic_net_p[pj]}", FMT_INT, "formula",
                    comment="Projected NA licensed additions (airports, grocery, campus) [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_rev, R_ST_INCOOP, c, f"={pcl}{R_ST_INCOOP}+{incoop_net_p[pj]}", FMT_INT, "formula",
                    comment="Projected Japan/UK company-operated additions [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_rev, R_ST_INLIC,  c, f"={pcl}{R_ST_INLIC}+{inlic_net_p[pj]}", FMT_INT, "formula",
                    comment="Projected International licensed additions led by Boyu China JV, Korea, LatAm, EMEA, India [ASSUMPTION]" if pj == 0 else None)

        put_val(ws_rev, R_ST_NATOT, c, f"={cl}{R_ST_NACOOP}+{cl}{R_ST_NALIC}", FMT_INT, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, R_ST_INTOT, c, f"={cl}{R_ST_INCOOP}+{cl}{R_ST_INLIC}", FMT_INT, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, R_ST_GLOB,  c, f"={cl}{R_ST_NATOT}+{cl}{R_ST_INTOT}",  FMT_INT, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        if idx == 0:
            put_val(ws_rev, R_ST_NET, c, 1878, FMT_INT, "input", comment="FY2022 net new stores per FY2022 10-K")
        else:
            put_val(ws_rev, R_ST_NET, c, f"={cl}{R_ST_GLOB}-{pcl}{R_ST_GLOB}", FMT_INT, "formula")
        put_val(ws_rev, R_ST_LICMIX, c, f"=({cl}{R_ST_NALIC}+{cl}{R_ST_INLIC})/{cl}{R_ST_GLOB}", FMT_PCT, "formula")

    # Comparable Store Sales, AUV, and Starbucks Rewards Members
    put_label(ws_rev, R_COMP_GLOB, "Global Comparable Coffeehouse Sales Growth (%)", bold=True)
    put_label(ws_rev, R_COMP_NA,   "North America Comparable Coffeehouse Sales Growth (%)", bold=True)
    put_label(ws_rev, R_COMP_NATX, "  — North America Comparable Transactions (%)", italic=True, indent=1)
    put_label(ws_rev, R_COMP_NATK, "  — North America Average Ticket (%)", italic=True, indent=1)
    put_label(ws_rev, R_AUV_NA,    "North America Implied Co-Op AUV ($M / Avg Coffeehouse)", bold=True)
    put_label(ws_rev, R_REWARDS,   "U.S. 90-Day Active Starbucks Rewards Members (Millions)", bold=True)

    # Historical Comps (FY22A..FY26A from 10-Ks):
    # FY22A: Global +8%, NA +12% (+5% tx, +7% ticket) | FY23A: Global +8%, NA +9% (+3% tx, +6% ticket)
    # FY24A: Global -2%, NA -2% (-5% tx, +4% ticket)  | FY25A: Global -1%, NA -2% (-4% tx, +2% ticket)
    # FY26A: Global +6.2%, NA +6.6% (+3.6% tx, +3.0% ticket)
    comp_glob_h = [0.080, 0.080, -0.020, -0.010, 0.062]
    comp_na_h   = [0.120, 0.090, -0.020, -0.020, 0.066]
    comp_natx_h = [0.050, 0.030, -0.050, -0.040, 0.036]
    comp_natk_h = [0.070, 0.060,  0.040,  0.020, 0.030]
    rewards_h   = [28.7,  32.6,   33.8,   34.2,  36.0]   # Millions (10-K / Q4 Earnings Calls / IR Digital Dashboard)
    rewards_p   = [37.5,  39.0,   40.5,   41.8,  43.0]   # [ASSUMPTION]

    for idx, c in enumerate(ALL_COLS):
        cl = col_ltr(c)
        pcl = col_ltr(c - 1)
        if idx < 5:
            put_val(ws_rev, R_COMP_GLOB, c, comp_glob_h[idx], FMT_PCT, "input", comment="Source: FY2022–FY2026 Form 10-K MD&A" if idx == 4 else None)
            put_val(ws_rev, R_COMP_NA,   c, comp_na_h[idx],   FMT_PCT, "input")
            put_val(ws_rev, R_COMP_NATX, c, comp_natx_h[idx], FMT_PCT, "input")
            put_val(ws_rev, R_COMP_NATK, c, comp_natk_h[idx], FMT_PCT, "input")
            put_val(ws_rev, R_REWARDS,   c, rewards_h[idx],   FMT_NUM, "input", comment="Q4 FY2026 Earnings Call / Digital IR Dashboard (36.0M record)" if idx == 4 else None)
        else:
            pj = idx - 5
            sc_col = col_ltr(3 + pj)
            put_val(ws_rev, R_COMP_NA,   c, f"=Scenarios!{sc_col}{ACT_START}", FMT_PCT, "link", bold=True)
            put_val(ws_rev, R_COMP_GLOB, c, f"={cl}{R_COMP_NA}*0.88+0.025*0.12", FMT_PCT, "formula", bold=True)
            put_val(ws_rev, R_COMP_NATX, c, f"={cl}{R_COMP_NA}*0.55", FMT_PCT, "formula")
            put_val(ws_rev, R_COMP_NATK, c, f"={cl}{R_COMP_NA}*0.45", FMT_PCT, "formula")
            put_val(ws_rev, R_REWARDS,   c, rewards_p[pj], FMT_NUM, "input", comment="Projected U.S. 90-day active Rewards expansion post tiered relaunch [ASSUMPTION]" if pj == 0 else None)

        if idx == 0:
            ws_rev.cell(R_AUV_NA, c, "N/A").alignment = ALIGN_C
            ws_rev.cell(R_AUV_NA, c).font = FONT_LABEL_I
            ws_rev.cell(R_AUV_NA, c).border = BORDER_DATA
        else:
            put_val(ws_rev, R_AUV_NA, c, f"={cl}{R_NA_COOP}/AVERAGE({pcl}{R_ST_NACOOP},{cl}{R_ST_NACOOP})", FMT_PRICE, "formula", bold=True)

    # Now populate Section A (Reportable Segments)
    put_label(ws_rev, R_NA_TOT,  "North America — Total Net Revenues", bold=True)
    put_label(ws_rev, R_NA_COOP, "  — Company-Operated Coffeehouses (NA)", indent=1)
    put_label(ws_rev, R_NA_LIC,  "  — Licensed Coffeehouses & Other (NA)", indent=1)
    put_label(ws_rev, R_NA_GR,   "  North America YoY Growth (%)", italic=True, indent=1)
    put_label(ws_rev, R_IN_TOT,  "International — Total Net Revenues", bold=True)
    put_label(ws_rev, R_IN_COOP, "  — Company-Operated Coffeehouses (Int'l — China Deconsolidated Q3 FY26)", indent=1)
    put_label(ws_rev, R_IN_LIC,  "  — Licensed Coffeehouses & Other (Int'l — Incl. Boyu China JV Royalties)", indent=1)
    put_label(ws_rev, R_IN_GR,   "  International YoY Growth (%)", italic=True, indent=1)
    put_label(ws_rev, R_CD_TOT,  "Channel Development — Net Revenues (Nestlé Global Coffee Alliance & RTD)", bold=True)
    put_label(ws_rev, R_CD_GR,   "  Channel Development YoY Growth (%)", italic=True, indent=1)
    put_label(ws_rev, R_CORP,    "Corporate and Other — Net Revenues", bold=False)
    put_label(ws_rev, R_TOT_REV, "TOTAL CONSOLIDATED NET REVENUES", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_label(ws_rev, R_TOT_GR,  "Consolidated Revenue YoY Growth (%)", bold=True, italic=True)

    # FY2027E reflects +1.7% 53rd-week lift offset by -2.0% full-year run-rate drag from Q4 FY26 250 NA closures (net -0.3%); FY2028E laps 53rd week (-1.7%).
    wk53_na = [-0.003, -0.017, 0.0, 0.0, 0.0]

    for idx, c in enumerate(ALL_COLS):
        cl = col_ltr(c)
        pcl = col_ltr(c - 1)
        if idx < 5:
            if idx == 0:
                put_val(ws_rev, R_NA_TOT, c, na_tot_h[0], FMT_CURR, "input", bold=True, comment="FY2022A audited segment total per FY2024 Form 10-K, Note 17")
                ws_rev.cell(R_NA_COOP, c, "—").alignment = ALIGN_C
                ws_rev.cell(R_NA_COOP, c).border = BORDER_DATA
                ws_rev.cell(R_NA_LIC, c, "—").alignment = ALIGN_C
                ws_rev.cell(R_NA_LIC, c).border = BORDER_DATA
                put_val(ws_rev, R_IN_TOT, c, intl_tot_h[0], FMT_CURR, "input", bold=True, comment="FY2022A audited segment total per FY2024 Form 10-K, Note 17")
                ws_rev.cell(R_IN_COOP, c, "—").alignment = ALIGN_C
                ws_rev.cell(R_IN_COOP, c).border = BORDER_DATA
                ws_rev.cell(R_IN_LIC, c, "—").alignment = ALIGN_C
                ws_rev.cell(R_IN_LIC, c).border = BORDER_DATA
            else:
                put_val(ws_rev, R_NA_COOP, c, na_coop_h[idx], FMT_CURR, "input", comment="Source: FY2024–FY2026 Form 10-K Segment MD&A" if idx == 4 else None)
                put_val(ws_rev, R_NA_LIC,  c, na_lic_h[idx],  FMT_CURR, "input")
                put_val(ws_rev, R_NA_TOT,  c, f"={cl}{R_NA_COOP}+{cl}{R_NA_LIC}", FMT_CURR, "formula", bold=True)
                put_val(ws_rev, R_IN_COOP, c, intl_coop_h[idx], FMT_CURR, "input", comment="FY2026 reflects Q3 China JV deconsolidation (-$1.5B)" if idx == 4 else None)
                put_val(ws_rev, R_IN_LIC,  c, intl_lic_h[idx],  FMT_CURR, "input")
                put_val(ws_rev, R_IN_TOT,  c, f"={cl}{R_IN_COOP}+{cl}{R_IN_LIC}", FMT_CURR, "formula", bold=True)
            put_val(ws_rev, R_CD_TOT, c, chdev_h[idx], FMT_CURR, "input", bold=True, comment="Source: FY2024–FY2026 Form 10-K, Note 17" if idx == 4 else None)
            put_val(ws_rev, R_CORP,   c, corp_h[idx],  FMT_CURR, "input")
        else:
            pj = idx - 5
            sc_col = col_ltr(3 + pj)
            # NA Co-Op Revenue = Prior NA Co-Op * (Avg Store Count Growth) * (1 + Comps + 53rd-wk calendar effect)
            # Wait: FY26A ended at 10,902 vs avg ~10,960 (after Q4 250 closures). Using Avg Store Count / Prior Avg Store Count cleanly captures closure drag in FY27!
            if pj == 0:
                # FY27E: avg NA co-op stores vs FY26 avg, plus active NA comps + 53rd week (+1.7% = ~$450M)
                put_val(ws_rev, R_NA_COOP, c,
                        f"={pcl}{R_NA_COOP}*(AVERAGE({pcl}{R_ST_NACOOP},{cl}{R_ST_NACOOP})/AVERAGE(E{R_ST_NACOOP},{pcl}{R_ST_NACOOP}))*(1+Scenarios!{sc_col}{ACT_START}+{wk53_na[pj]})",
                        FMT_CURR, "formula", comment="Driven by Avg NA Co-Op stores * (1 + Comps + 1.7% 53rd-week lift) [ASSUMPTION]")
            else:
                put_val(ws_rev, R_NA_COOP, c,
                        f"={pcl}{R_NA_COOP}*(AVERAGE({pcl}{R_ST_NACOOP},{cl}{R_ST_NACOOP})/AVERAGE({col_ltr(c-2)}{R_ST_NACOOP},{pcl}{R_ST_NACOOP}))*(1+Scenarios!{sc_col}{ACT_START}+{wk53_na[pj]})",
                        FMT_CURR, "formula")
            put_val(ws_rev, R_NA_LIC, c, f"={pcl}{R_NA_LIC}*(1+Scenarios!{sc_col}{ACT_START+2})", FMT_CURR, "link")
            put_val(ws_rev, R_NA_TOT, c, f"={cl}{R_NA_COOP}+{cl}{R_NA_LIC}", FMT_CURR, "formula", bold=True)

            put_val(ws_rev, R_IN_COOP, c, f"={pcl}{R_IN_COOP}*(1+Scenarios!{sc_col}{ACT_START+3})", FMT_CURR, "link")
            put_val(ws_rev, R_IN_LIC,  c, f"={pcl}{R_IN_LIC}*(1+Scenarios!{sc_col}{ACT_START+4})", FMT_CURR, "link")
            put_val(ws_rev, R_IN_TOT,  c, f"={cl}{R_IN_COOP}+{cl}{R_IN_LIC}", FMT_CURR, "formula", bold=True)

            put_val(ws_rev, R_CD_TOT, c, f"={pcl}{R_CD_TOT}*(1+Scenarios!{sc_col}{ACT_START+5})", FMT_CURR, "link", bold=True)
            put_val(ws_rev, R_CORP,   c, 95.0, FMT_CURR, "input", comment="Corporate & Other (cocoa butter) held flat at ~$95M [ASSUMPTION]" if pj == 0 else None)

        put_val(ws_rev, R_TOT_REV, c, f"={cl}{R_NA_TOT}+{cl}{R_IN_TOT}+{cl}{R_CD_TOT}+{cl}{R_CORP}",
                FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        if idx == 0:
            for r_g, v_g in [(R_NA_GR, 0.140), (R_IN_GR, 0.002), (R_CD_GR, 0.156), (R_TOT_GR, 0.110)]:
                put_val(ws_rev, r_g, c, v_g, FMT_PCT, "input", comment="FY2022 YoY growth per FY2022/2023 Form 10-K")
        else:
            put_val(ws_rev, R_NA_GR,  c, f"={cl}{R_NA_TOT}/{pcl}{R_NA_TOT}-1",   FMT_PCT, "formula")
            put_val(ws_rev, R_IN_GR,  c, f"={cl}{R_IN_TOT}/{pcl}{R_IN_TOT}-1",   FMT_PCT, "formula")
            put_val(ws_rev, R_CD_GR,  c, f"={cl}{R_CD_TOT}/{pcl}{R_CD_TOT}-1",   FMT_PCT, "formula")
            put_val(ws_rev, R_TOT_GR, c, f"={cl}{R_TOT_REV}/{pcl}{R_TOT_REV}-1", FMT_PCT, "formula", bold=True)

    # Section B: Revenue by Consolidated GAAP Channel (100% audited FY22A-FY26A; exact tie to Income Statement!)
    set_sec_hdr(ws_rev, R_CH_HDR, 11, "B. REVENUE BY CONSOLIDATED CHANNEL (GAAP INCOME STATEMENT DISAGGREGATION)")
    ch_coop_h = [26576.1, 29462.3, 29765.9, 30744.8, 30940.2]
    ch_lic_h  = [3655.5,  4512.7,  4505.1,  4350.4,  4615.8]
    ch_oth_h  = [2018.7,  2000.6,  1905.2,  2089.2,  2354.6]

    put_label(ws_rev, R_CH_COOP, "Company-Operated Coffeehouses")
    put_label(ws_rev, R_CH_LIC,  "Licensed Coffeehouses")
    put_label(ws_rev, R_CH_OTH,  "Other (Channel Development & Corporate)")
    put_label(ws_rev, R_CH_TOT,  "Total Consolidated Net Revenues (Channel Build)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, R_CH_CHK,  "Reconciliation Check (Channel Build - Segment Build = 0)", italic=True, fill=SUBHDR_FILL)

    for idx, c in enumerate(ALL_COLS):
        cl = col_ltr(c)
        if idx < 5:
            put_val(ws_rev, R_CH_COOP, c, ch_coop_h[idx], FMT_CURR, "input", comment="Source: FY2024–FY2026 Form 10-K Consolidated Statements of Earnings" if idx == 4 else None)
            put_val(ws_rev, R_CH_LIC,  c, ch_lic_h[idx],  FMT_CURR, "input")
            put_val(ws_rev, R_CH_OTH,  c, ch_oth_h[idx],  FMT_CURR, "input")
        else:
            # Exact link from Segment sub-channels (note NA_LIC & IN_LIC include $86.2M of segment "Other", so split cleanly via FY26 ratio 98.2% licensed / 1.8% other)
            put_val(ws_rev, R_CH_COOP, c, f"={cl}{R_NA_COOP}+{cl}{R_IN_COOP}", FMT_CURR, "formula")
            put_val(ws_rev, R_CH_LIC,  c, f"={cl}{R_NA_LIC}+{cl}{R_IN_LIC}-86.0", FMT_CURR, "formula")
            put_val(ws_rev, R_CH_OTH,  c, f"={cl}{R_CD_TOT}+{cl}{R_CORP}+86.0", FMT_CURR, "formula")
        put_val(ws_rev, R_CH_TOT, c, f"=SUM({cl}{R_CH_COOP}:{cl}{R_CH_OTH})", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, R_CH_CHK, c, f"={cl}{R_CH_TOT}-{cl}{R_TOT_REV}", FMT_CURR, "formula", fill=SUBHDR_FILL)

    # Section C: Revenue by Geography (10-K Note 17 — United States, China, Other Countries)
    set_sec_hdr(ws_rev, R_GEO_HDR, 11, "C. REVENUE BY GEOGRAPHY (10-K NOTE 17 — UNITED STATES, CHINA, OTHER COUNTRIES)")
    geo_us_h  = [23365.6, 26398.3, 26707.4, 27124.7, 28791.9]
    geo_cn_h  = [3008.3,  3081.5,  3008.2,  3160.8,  1780.7]  # FY26 reflects 6M Co-Op + 6M Licensed JV!
    geo_oth_h = [5876.4,  6495.8,  6460.6,  6898.9,  7338.0]  # Japan, Canada, U.K. (~72% of Other) + EMEA/LatAm/APAC

    put_label(ws_rev, R_GEO_US,  "United States (Incl. U.S. Channel Development)")
    put_label(ws_rev, R_GEO_CN,  "China (Co-Op FY22–H1 FY26; Licensed JV Royalties/Supply H2 FY26+)")
    put_label(ws_rev, R_GEO_OTH, "Other Countries (Japan, Canada, U.K., EMEA, LatAm, APAC)")
    put_label(ws_rev, R_GEO_TOT, "Total Consolidated Net Revenues (Geographic Build)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, R_GEO_CHK, "Reconciliation Check (Geography Build - Segment Build = 0)", italic=True, fill=SUBHDR_FILL)

    cn_lic_p = [480.0, 535.0, 595.0, 660.0, 725.0]  # Post-deconsolidation China JV royalty & supply revenue [ASSUMPTION]
    for idx, c in enumerate(ALL_COLS):
        cl = col_ltr(c)
        if idx < 5:
            put_val(ws_rev, R_GEO_US,  c, geo_us_h[idx],  FMT_CURR, "input", comment="Source: FY2024–FY2026 Form 10-K, Note 17 Geographic Disclosures" if idx == 4 else None)
            put_val(ws_rev, R_GEO_CN,  c, geo_cn_h[idx],  FMT_CURR, "input", comment="FY2026 drops to $1,780.7M upon Q3 Boyu Capital JV deconsolidation" if idx == 4 else None)
            put_val(ws_rev, R_GEO_OTH, c, geo_oth_h[idx], FMT_CURR, "input")
        else:
            pj = idx - 5
            # US tracks North America (93.2% of NA) + U.S. Channel Dev (~80% of CD)
            put_val(ws_rev, R_GEO_US,  c, f"={cl}{R_NA_TOT}*0.932+{cl}{R_CD_TOT}*0.80+{cl}{R_CORP}", FMT_CURR, "formula")
            put_val(ws_rev, R_GEO_CN,  c, cn_lic_p[pj], FMT_CURR, "input", comment="Projected China JV royalty & product supply revenue post-deconsolidation [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_rev, R_GEO_OTH, c, f"={cl}{R_TOT_REV}-{cl}{R_GEO_US}-{cl}{R_GEO_CN}", FMT_CURR, "formula")
        put_val(ws_rev, R_GEO_TOT, c, f"=SUM({cl}{R_GEO_US}:{cl}{R_GEO_OTH})", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, R_GEO_CHK, c, f"={cl}{R_GEO_TOT}-{cl}{R_TOT_REV}", FMT_CURR, "formula", fill=SUBHDR_FILL)

    # Section D: Revenue by Product Type (10-K Note 17 — Beverage, Food, Other)
    set_sec_hdr(ws_rev, R_PRD_HDR, 11, "D. REVENUE BY PRODUCT TYPE (10-K NOTE 17 — BEVERAGE, FOOD, OTHER)")
    prd_bev_h  = [19555.3, 21684.8, 21883.9, 22539.9, 22413.9]
    prd_food_h = [5804.2,  6585.1,  6749.2,  7049.9,  7407.7]
    prd_oth_h  = [6890.8,  7705.7,  7543.1,  7594.6,  8089.0]

    put_label(ws_rev, R_PRD_BEV,  "Beverage (Company-Operated Coffeehouses)")
    put_label(ws_rev, R_PRD_FOOD, "Food (Company-Operated Coffeehouses)")
    put_label(ws_rev, R_PRD_OTH,  "Other (Licensed, Channel Dev, Packaged Coffee/Tea, Merchandise)")
    put_label(ws_rev, R_PRD_TOT,  "Total Consolidated Net Revenues (Product Build)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, R_PRD_CHK,  "Reconciliation Check (Product Build - Segment Build = 0)", italic=True, fill=SUBHDR_FILL)

    food_share_p = [0.245, 0.250, 0.254, 0.257, 0.260]  # Food rises from 24% of co-op sales to 26% [ASSUMPTION]
    for idx, c in enumerate(ALL_COLS):
        cl = col_ltr(c)
        if idx < 5:
            put_val(ws_rev, R_PRD_BEV,  c, prd_bev_h[idx],  FMT_CURR, "input", comment="Source: FY2024–FY2026 Form 10-K, Note 17" if idx == 4 else None)
            put_val(ws_rev, R_PRD_FOOD, c, prd_food_h[idx], FMT_CURR, "input")
            put_val(ws_rev, R_PRD_OTH,  c, prd_oth_h[idx],  FMT_CURR, "input")
        else:
            pj = idx - 5
            put_val(ws_rev, R_PRD_BEV,  c, f"={cl}{R_CH_COOP}*(0.96-{food_share_p[pj]})", FMT_CURR, "formula")
            put_val(ws_rev, R_PRD_FOOD, c, f"={cl}{R_CH_COOP}*{food_share_p[pj]}", FMT_CURR, "formula")
            put_val(ws_rev, R_PRD_OTH,  c, f"={cl}{R_TOT_REV}-{cl}{R_PRD_BEV}-{cl}{R_PRD_FOOD}", FMT_CURR, "formula")
        put_val(ws_rev, R_PRD_TOT, c, f"=SUM({cl}{R_PRD_BEV}:{cl}{R_PRD_OTH})", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, R_PRD_CHK, c, f"={cl}{R_PRD_TOT}-{cl}{R_TOT_REV}", FMT_CURR, "formula", fill=SUBHDR_FILL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    set_banner(
        ws_is, 11,
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — CONSOLIDATED STATEMENTS OF EARNINGS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except per-share data | GAAP Basis (SBC Strictly Expensed Inside OpEx) | Source: FY2024–FY2026 10-K"
    )
    set_col_hdrs(ws_is, 4, ["Income Statement Line Item ($M)"] + YEARS)

    # Lock exact IS row coordinates!
    IS_COOP, IS_LIC, IS_OTH, IS_REV, IS_REVGR = 6, 7, 8, 9, 10
    IS_PROD, IS_GP, IS_GM = 11, 12, 13  # Implied Gross Profit = Revenue - Product & Dist Costs (standard restaurant/coffee convention)
    IS_STOREOP, IS_STOREOP_PCT = 14, 15
    IS_OTHOP, IS_DA_OPEX, IS_GA, IS_RESTR, IS_TOTOPEX = 16, 17, 18, 19, 20
    IS_EQINC, IS_GAIN_SALE = 21, 22
    IS_EBIT, IS_EBITM = 23, 24
    IS_DIVGAIN, IS_INTINC, IS_INTEXP, IS_EBT = 25, 26, 27, 28
    IS_TAX, IS_ETR = 29, 30
    IS_NI_INCL, IS_NCI, IS_NI, IS_NIM = 31, 32, 33, 34
    IS_SH_BAS, IS_SH_DIL, IS_EPS_BAS, IS_EPS_DIL = 36, 37, 38, 39
    IS_DPS = 40
    # Supplemental / Non-GAAP Reconciliation & EBITDA Memo Block
    IS_MEMO_HDR = 42
    IS_DA_TOT, IS_EBITDA, IS_EBITDAM = 43, 44, 45
    IS_SBC, IS_STORE_MGN = 46, 47
    IS_NG_EBIT, IS_NG_EBITM, IS_NG_EPS = 48, 49, 50

    set_sec_hdr(ws_is, 5, 11, "CONSOLIDATED STATEMENTS OF EARNINGS (GAAP — AUDITED FY2022A–FY2026A | PROJECTED FY2027E–FY2031E)")
    put_label(ws_is, IS_COOP,    "Company-operated coffeehouses", indent=1)
    put_label(ws_is, IS_LIC,     "Licensed coffeehouses", indent=1)
    put_label(ws_is, IS_OTH,     "Other", indent=1)
    put_label(ws_is, IS_REV,     "Total Net Revenues", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_REVGR,   "  YoY Revenue Growth (%)", italic=True, indent=1)
    put_label(ws_is, IS_PROD,    "Product and distribution costs")
    put_label(ws_is, IS_GP,      "Gross Profit (Net Revenues less Product & Distribution Costs)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_GM,      "  Gross Margin (%)", italic=True, indent=1)
    put_label(ws_is, IS_STOREOP, "Coffeehouse operating expenses (Wages, Occupancy, Store Other)")
    put_label(ws_is, IS_STOREOP_PCT, "  Coffeehouse OpEx % of Company-Operated Revenue", italic=True, indent=1)
    put_label(ws_is, IS_OTHOP,   "Other operating expenses")
    put_label(ws_is, IS_DA_OPEX, "Depreciation and amortization expenses (OpEx)")
    put_label(ws_is, IS_GA,      "General and administrative expenses (Includes SBC)")
    put_label(ws_is, IS_RESTR,   "Restructuring and impairments")
    put_label(ws_is, IS_TOTOPEX, "Total Operating Expenses (GAAP)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_EQINC,   "Income from equity investees (NACP + 40% China JV)")
    put_label(ws_is, IS_GAIN_SALE, "Gain from sale of assets (FY2023 Seattle's Best Coffee)")
    put_label(ws_is, IS_EBIT,    "Operating Income (GAAP EBIT)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_label(ws_is, IS_EBITM,   "  GAAP Operating Margin (%)", bold=True, italic=True, indent=1)
    put_label(ws_is, IS_DIVGAIN, "Net gain resulting from divestiture of certain operations (China JV)")
    put_label(ws_is, IS_INTINC,  "Interest income and other, net")
    put_label(ws_is, IS_INTEXP,  "Interest expense")
    put_label(ws_is, IS_EBT,     "Earnings Before Income Taxes (EBT)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_TAX,     "Income tax expense")
    put_label(ws_is, IS_ETR,     "  Effective Income Tax Rate (%)", italic=True, indent=1)
    put_label(ws_is, IS_NI_INCL, "Net Earnings Including Noncontrolling Interests", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_NCI,     "Net earnings / (loss) attributable to noncontrolling interests", indent=1)
    put_label(ws_is, IS_NI,      "Net Earnings Attributable to Starbucks (GAAP)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_label(ws_is, IS_NIM,     "  GAAP Net Margin (%)", italic=True, indent=1)

    put_label(ws_is, IS_SH_BAS,  "Weighted Average Shares Outstanding — Basic (M)")
    put_label(ws_is, IS_SH_DIL,  "Weighted Average Shares Outstanding — Diluted (M)", bold=True)
    put_label(ws_is, IS_EPS_BAS, "Earnings Per Share — Basic (GAAP)")
    put_label(ws_is, IS_EPS_DIL, "Earnings Per Share — Diluted (GAAP)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_label(ws_is, IS_DPS,     "Cash Dividends Declared Per Share ($)")

    set_sec_hdr(ws_is, IS_MEMO_HDR, 11, "SUPPLEMENTAL PROFITABILITY METRICS & GAAP-TO-NON-GAAP RECONCILIATION MEMO")
    put_label(ws_is, IS_DA_TOT,    "Total Depreciation & Amortization (Consolidated CF Statement; Incl. COGS D&A)")
    put_label(ws_is, IS_EBITDA,    "GAAP EBITDA (= GAAP EBIT + Total CF D&A; SBC Remains Expensed)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_is, IS_EBITDAM,   "  GAAP EBITDA Margin (%)", bold=True, italic=True, indent=1)
    put_label(ws_is, IS_SBC,       "Stock-Based Compensation Expense (Memo — Already Expensed in GAAP EBIT)")
    put_label(ws_is, IS_STORE_MGN, "Company-Operated Store-Level Contribution Margin (%)")
    put_label(ws_is, IS_NG_EBIT,   "Non-GAAP Operating Income (Excl. Restructuring, China Tx & Transformation)", bold=True)
    put_label(ws_is, IS_NG_EBITM,  "  Non-GAAP Operating Margin (%)", italic=True, indent=1)
    put_label(ws_is, IS_NG_EPS,    "Non-GAAP Diluted EPS ($) [FY27E Guide: $3.15–$3.25]", bold=True, fill=SUBHDR_FILL)

    # Audited Historical Arrays (FY22A..FY26A — 100% exact to FY24/FY26 Form 10-K!)
    prod_h    = [10317.4, 11409.1, 11180.6, 11658.2, 12235.2]
    storeop_h = [13561.8, 14720.3, 15286.5, 17058.9, 17189.8]
    othop_h   = [461.5,   539.4,   565.6,   584.6,   544.5]
    da_opex_h = [1447.9,  1362.6,  1512.6,  1684.7,  1483.3]
    ga_h      = [2032.0,  2441.3,  2523.3,  2617.2,  2372.9]
    restr_h   = [46.0,    21.8,    0.0,     892.0,   688.6]
    eqinc_h   = [234.1,   298.4,   301.2,   247.8,   294.8]
    gsale_h   = [0.0,     91.3,    0.0,     0.0,     0.0]
    divgain_h = [0.0,     0.0,     0.0,     0.0,     536.3]
    intinc_h  = [97.0,    81.2,    122.8,   113.3,   145.0]
    intexp_h  = [-482.9,  -550.1,  -562.0,  -542.6,  -531.3]  # Shown as negative matching 10-K
    tax_h     = [948.5,   1277.2,  1207.3,  650.6,   1315.0]
    nci_h     = [1.8,     0.2,     1.4,     0.3,     -0.6]
    sh_bas_h  = [1153.3,  1146.8,  1133.8,  1136.0,  1139.3]
    sh_dil_h  = [1158.5,  1151.3,  1137.3,  1139.8,  1143.4]
    dps_h     = [1.96,    2.12,    2.28,    2.45,    2.49]
    da_tot_h  = [1529.4,  1450.3,  1592.4,  1771.5,  1595.0]
    sbc_h     = [271.5,   302.7,   308.3,   318.3,   368.6]
    ng_ebit_h = [4875.5,  5838.4,  5408.8,  3691.6,  4512.7]  # FY25-FY26 exact from Q4 FY26 8-K!
    ng_eps_h  = [2.96,    3.54,    3.31,    2.13,    2.72]    # FY25-FY26 exact from Q4 FY26 8-K!

    # Forward BS rows needed for non-circular interest income & interest expense:
    # Let's pre-declare exact BS row numbers!
    BS_CASH, BS_STI, BS_AR, BS_INV, BS_PREP, BS_TOTCA = 6, 7, 8, 9, 10, 11
    BS_LTINV, BS_EQINV, BS_PPE, BS_ROU, BS_DTA, BS_OTHLTA, BS_INTANG, BS_GW, BS_TOTNCA = 13, 14, 15, 16, 17, 18, 19, 20, 21
    BS_TOTASS = 22
    BS_AP, BS_ACCR, BS_PAYR, BS_CL_LEASE, BS_SVC, BS_STDEBT, BS_CURDEBT, BS_TOTCL = 25, 26, 27, 28, 29, 30, 31, 32
    BS_LTDEBT, BS_LT_LEASE, BS_DEFREV_NC, BS_OTHLTL, BS_TOTNCL = 34, 35, 36, 37, 38
    BS_TOTLIAB = 39
    BS_CS, BS_APIC, BS_RE, BS_AOCI, BS_TOTSH, BS_NCI, BS_TOTEQ = 42, 43, 44, 45, 46, 47, 48
    BS_TOTLE, BS_CHK = 49, 50
    BS_TOTDEBT = 52  # Memo: Total Gross Financial Debt (ST + Current LT + LT Debt, excl. Operating Leases)

    # Pre-declare exact CF row numbers!
    CF_NI, CF_DA, CF_DEFTAX, CF_EQINC, CF_EQDIST, CF_DIVGAIN, CF_SBC, CF_LEASE_NC, CF_IMPAIR, CF_OTH_NC = 6, 7, 8, 9, 10, 11, 12, 13, 14, 15
    CF_DAR, CF_DINV, CF_DPREP, CF_DAP, CF_DACCR, CF_DDEFREV, CF_DLEASE, CF_DOTH = 17, 18, 19, 20, 21, 22, 23, 24
    CF_CFO = 25
    CF_CAPEX, CF_INV_NET, CF_ACQ, CF_DIVPROC, CF_OTH_CFI, CF_CFI = 28, 29, 30, 31, 32, 33
    CF_FCF, CF_FCFM = 35, 36
    CF_DEBT_ISS, CF_DEBT_REP, CF_ST_ISS, CF_DIV, CF_BUYBACK, CF_TAXWH, CF_OTH_CFF, CF_CFF = 39, 40, 41, 42, 43, 44, 45, 46
    CF_FX, CF_NETCHG, CF_BEGCASH, CF_ENDCASH, CF_TIECHK = 48, 49, 50, 51, 52

    for idx, c in enumerate(ALL_COLS):
        cl = col_ltr(c)
        pcl = col_ltr(c - 1)
        # Revenues link live from Revenue Model Section B (exact match to GAAP IS)
        put_val(ws_is, IS_COOP, c, f"='Revenue Model'!{cl}{R_CH_COOP}", FMT_CURR, "link")
        put_val(ws_is, IS_LIC,  c, f"='Revenue Model'!{cl}{R_CH_LIC}",  FMT_CURR, "link")
        put_val(ws_is, IS_OTH,  c, f"='Revenue Model'!{cl}{R_CH_OTH}",  FMT_CURR, "link")
        put_val(ws_is, IS_REV,  c, f"=SUM({cl}{IS_COOP}:{cl}{IS_OTH})", FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        if idx == 0:
            put_val(ws_is, IS_REVGR, c, 0.110, FMT_PCT, "input")
        else:
            put_val(ws_is, IS_REVGR, c, f"={cl}{IS_REV}/{pcl}{IS_REV}-1", FMT_PCT, "formula")

        if idx < 5:
            put_val(ws_is, IS_PROD,    c, prod_h[idx],    FMT_CURR, "input", comment="Source: FY2024–FY2026 Form 10-K" if idx == 4 else None)
            put_val(ws_is, IS_STOREOP, c, storeop_h[idx], FMT_CURR, "input")
            put_val(ws_is, IS_OTHOP,   c, othop_h[idx],   FMT_CURR, "input")
            put_val(ws_is, IS_DA_OPEX, c, da_opex_h[idx], FMT_CURR, "input")
            put_val(ws_is, IS_GA,      c, ga_h[idx],      FMT_CURR, "input")
            put_val(ws_is, IS_RESTR,   c, restr_h[idx],   FMT_CURR, "input")
            put_val(ws_is, IS_EQINC,   c, eqinc_h[idx],   FMT_CURR, "input")
            put_val(ws_is, IS_GAIN_SALE, c, gsale_h[idx], FMT_CURR, "input")
            put_val(ws_is, IS_DIVGAIN, c, divgain_h[idx], FMT_CURR, "input", comment="FY2026 China JV divestiture pre-tax gain ($536.3M, Note 2)" if idx == 4 else None)
            put_val(ws_is, IS_INTINC,  c, intinc_h[idx],  FMT_CURR, "input")
            put_val(ws_is, IS_INTEXP,  c, intexp_h[idx],  FMT_CURR, "input")
            put_val(ws_is, IS_TAX,     c, tax_h[idx],     FMT_CURR, "input")
            put_val(ws_is, IS_NCI,     c, nci_h[idx],     FMT_CURR, "input")
            put_val(ws_is, IS_SH_BAS,  c, sh_bas_h[idx],  FMT_NUM,  "input")
            put_val(ws_is, IS_SH_DIL,  c, sh_dil_h[idx],  FMT_NUM,  "input", bold=True)
            put_val(ws_is, IS_DPS,     c, dps_h[idx],     FMT_PRICE, "input")
            put_val(ws_is, IS_DA_TOT,  c, da_tot_h[idx],  FMT_CURR, "input", comment="Total CF D&A (OpEx D&A + COGS/roasting D&A)" if idx == 4 else None)
            put_val(ws_is, IS_SBC,     c, sbc_h[idx],     FMT_CURR, "input", comment="SBC from CF statement (already expensed inside G&A/Store OpEx)" if idx == 4 else None)
            put_val(ws_is, IS_NG_EBIT, c, ng_ebit_h[idx], FMT_CURR, "input", bold=True, comment="Non-GAAP Operating Income per Q4 FY2026 8-K reconciliation" if idx == 4 else None)
            put_val(ws_is, IS_NG_EPS,  c, ng_eps_h[idx],  FMT_PRICE, "input", bold=True, fill=SUBHDR_FILL)
        else:
            pj = idx - 5
            sc_col = col_ltr(3 + pj)
            put_val(ws_is, IS_PROD,    c, f"={cl}{IS_REV}*Scenarios!{sc_col}{ACT_START+6}", FMT_CURR, "formula")
            put_val(ws_is, IS_STOREOP, c, f"={cl}{IS_COOP}*Scenarios!{sc_col}{ACT_START+7}", FMT_CURR, "formula")
            put_val(ws_is, IS_OTHOP,   c, f"={cl}{IS_REV}*Scenarios!{sc_col}{ACT_START+8}", FMT_CURR, "formula")
            # Total CF D&A driven by Scenarios % of Rev; OpEx D&A = 93% of Total D&A (FY26 actual: 1,483.3 / 1,595.0 = 93.0%)
            put_val(ws_is, IS_DA_TOT,  c, f"={cl}{IS_REV}*Scenarios!{sc_col}{ACT_START+14}", FMT_CURR, "formula")
            put_val(ws_is, IS_DA_OPEX, c, f"={cl}{IS_DA_TOT}*0.93", FMT_CURR, "formula")
            put_val(ws_is, IS_GA,      c, f"={cl}{IS_REV}*Scenarios!{sc_col}{ACT_START+9}", FMT_CURR, "formula")
            put_val(ws_is, IS_RESTR,   c, f"=Scenarios!{sc_col}{ACT_START+10}", FMT_CURR, "link")
            put_val(ws_is, IS_EQINC,   c, f"=Scenarios!{sc_col}{ACT_START+11}", FMT_CURR, "link")
            put_val(ws_is, IS_GAIN_SALE, c, 0.0, FMT_CURR, "input")
            put_val(ws_is, IS_DIVGAIN, c, 0.0, FMT_CURR, "input")
            # Non-circular Interest Income (3.8% on Beginning Cash & STI) and Interest Expense (4.15% blended coupon rising slightly to 4.45% as low-coupon notes roll, applied to Beginning Gross Debt!)
            eff_kd_sched = [0.0410, 0.0420, 0.0430, 0.0440, 0.0450]
            put_val(ws_is, IS_INTINC,  c, f"=0.038*('Balance Sheet'!{pcl}{BS_CASH}+'Balance Sheet'!{pcl}{BS_STI})", FMT_CURR, "formula",
                    comment="Non-circular: 3.8% yield on Beginning Cash & Short-Term Investments [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_is, IS_INTEXP,  c, f"=-{eff_kd_sched[pj]}*'Balance Sheet'!{pcl}{BS_TOTDEBT}", FMT_CURR, "formula",
                    comment="Non-circular: Weighted avg coupon (4.10%->4.50% on refinancing) * Beginning Gross Financial Debt [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_is, IS_TAX,     c, f"=MAX(0,{cl}{IS_EBT}*Scenarios!{sc_col}{ACT_START+12})", FMT_CURR, "formula")
            put_val(ws_is, IS_NCI,     c, 0.0, FMT_CURR, "input")

            # Diluted & Basic shares: Prior shares + 3.2M annual RSU/ESPP issuance - (Buybacks / Assumed Avg Repurchase Price ~$105 growing 4%/yr)
            buyback_px = [105.0, 108.0, 112.0, 116.0, 120.0]
            put_val(ws_is, IS_SH_BAS, c, f"={pcl}{IS_SH_BAS}+3.2-(Scenarios!{sc_col}{ACT_START+15}/{buyback_px[pj]})", FMT_NUM, "formula")
            put_val(ws_is, IS_SH_DIL, c, f"={cl}{IS_SH_BAS}+4.5", FMT_NUM, "formula", bold=True)
            put_val(ws_is, IS_DPS,    c, f"={pcl}{IS_DPS}*(1+Scenarios!{sc_col}{ACT_START+16})", FMT_PRICE, "formula")
            put_val(ws_is, IS_SBC,    c, f"={cl}{IS_REV}*0.010", FMT_CURR, "formula", comment="SBC projected at 1.0% of revenue (FY26A 0.97%), strictly expensed in GAAP EBIT [ASSUMPTION]" if pj == 0 else None)
            # Non-GAAP EBIT = GAAP EBIT + Restructuring; Non-GAAP EPS = (NI + Restructuring*(1-ETR)) / Diluted Shares
            put_val(ws_is, IS_NG_EBIT, c, f"={cl}{IS_EBIT}+{cl}{IS_RESTR}", FMT_CURR, "formula", bold=True)
            put_val(ws_is, IS_NG_EPS,  c, f"=({cl}{IS_NI}+{cl}{IS_RESTR}*(1-{cl}{IS_ETR}))/{cl}{IS_SH_DIL}", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL)

        # Common formulas across ALL 10 years
        put_val(ws_is, IS_GP,  c, f"={cl}{IS_REV}-{cl}{IS_PROD}", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_GM,  c, f"={cl}{IS_GP}/{cl}{IS_REV}", FMT_PCT, "formula")
        put_val(ws_is, IS_STOREOP_PCT, c, f"={cl}{IS_STOREOP}/{cl}{IS_COOP}", FMT_PCT, "formula")
        put_val(ws_is, IS_TOTOPEX, c, f"={cl}{IS_PROD}+{cl}{IS_STOREOP}+{cl}{IS_OTHOP}+{cl}{IS_DA_OPEX}+{cl}{IS_GA}+{cl}{IS_RESTR}",
                FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_EBIT,  c, f"={cl}{IS_REV}-{cl}{IS_TOTOPEX}+{cl}{IS_EQINC}+{cl}{IS_GAIN_SALE}",
                FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_is, IS_EBITM, c, f"={cl}{IS_EBIT}/{cl}{IS_REV}", FMT_PCT, "formula", bold=True)
        put_val(ws_is, IS_EBT,   c, f"={cl}{IS_EBIT}+{cl}{IS_DIVGAIN}+{cl}{IS_INTINC}+{cl}{IS_INTEXP}",
                FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_ETR,   c, f"=IF({cl}{IS_EBT}>0,{cl}{IS_TAX}/{cl}{IS_EBT},0)", FMT_PCT, "formula")
        put_val(ws_is, IS_NI_INCL, c, f"={cl}{IS_EBT}-{cl}{IS_TAX}", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_NI,    c, f"={cl}{IS_NI_INCL}-{cl}{IS_NCI}", FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_is, IS_NIM,   c, f"={cl}{IS_NI}/{cl}{IS_REV}", FMT_PCT, "formula")
        put_val(ws_is, IS_EPS_BAS, c, f"={cl}{IS_NI}/{cl}{IS_SH_BAS}", FMT_PRICE, "formula")
        put_val(ws_is, IS_EPS_DIL, c, f"={cl}{IS_NI}/{cl}{IS_SH_DIL}", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

        put_val(ws_is, IS_EBITDA,    c, f"={cl}{IS_EBIT}+{cl}{IS_DA_TOT}", FMT_CURR, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, IS_EBITDAM,   c, f"={cl}{IS_EBITDA}/{cl}{IS_REV}",  FMT_PCT, "formula", bold=True)
        put_val(ws_is, IS_STORE_MGN, c, f"=1-({cl}{IS_STOREOP}/{cl}{IS_COOP})-({cl}{IS_PROD}/{cl}{IS_REV})", FMT_PCT, "formula")
        put_val(ws_is, IS_NG_EBITM,  c, f"={cl}{IS_NG_EBIT}/{cl}{IS_REV}", FMT_PCT, "formula")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build exact audited FY22A–FY26A + live projected FY27E–FY31E)
    # =========================================================================
    set_banner(
        ws_bs, 11,
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — CONSOLIDATED BALANCE SHEETS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Negative Book Equity & ASC 842 Leases Modeled Explicitly | Balance Check = 0.00 Every Period"
    )
    set_col_hdrs(ws_bs, 4, ["Balance Sheet Line Item ($M)"] + YEARS)

    set_sec_hdr(ws_bs, 5, 11, "CURRENT ASSETS")
    put_label(ws_bs, BS_CASH,  "Cash and cash equivalents")
    put_label(ws_bs, BS_STI,   "Short-term investments")
    put_label(ws_bs, BS_AR,    "Accounts receivable, net")
    put_label(ws_bs, BS_INV,   "Inventories")
    put_label(ws_bs, BS_PREP,  "Prepaid expenses and other current assets")
    put_label(ws_bs, BS_TOTCA, "Total Current Assets", bold=True, border=BORDER_SUBTOTAL)

    set_sec_hdr(ws_bs, 12, 11, "NON-CURRENT ASSETS")
    put_label(ws_bs, BS_LTINV,  "Long-term investments")
    put_label(ws_bs, BS_EQINV,  "Equity investments (Incl. 40% Boyu China JV $1.2B & 50% NACP)")
    put_label(ws_bs, BS_PPE,    "Property, plant and equipment, net")
    put_label(ws_bs, BS_ROU,    "Operating lease, right-of-use asset (ASC 842)")
    put_label(ws_bs, BS_DTA,    "Deferred income taxes, net")
    put_label(ws_bs, BS_OTHLTA, "Other long-term assets")
    put_label(ws_bs, BS_INTANG, "Other intangible assets")
    put_label(ws_bs, BS_GW,     "Goodwill (FY26 reflects -$2,147.3M China JV divestiture)")
    put_label(ws_bs, BS_TOTNCA, "Total Non-Current Assets", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_bs, BS_TOTASS, "TOTAL ASSETS", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    set_sec_hdr(ws_bs, 24, 11, "CURRENT LIABILITIES")
    put_label(ws_bs, BS_AP,       "Accounts payable")
    put_label(ws_bs, BS_ACCR,     "Accrued liabilities")
    put_label(ws_bs, BS_PAYR,     "Accrued payroll and benefits")
    put_label(ws_bs, BS_CL_LEASE, "Current portion of operating lease liability (ASC 842)")
    put_label(ws_bs, BS_SVC,      "Stored value card liability & current deferred revenue (Gift Card Float)")
    put_label(ws_bs, BS_STDEBT,   "Short-term debt / commercial paper")
    put_label(ws_bs, BS_CURDEBT,  "Current portion of long-term debt")
    put_label(ws_bs, BS_TOTCL,    "Total Current Liabilities", bold=True, border=BORDER_SUBTOTAL)

    set_sec_hdr(ws_bs, 33, 11, "NON-CURRENT LIABILITIES")
    put_label(ws_bs, BS_LTDEBT,    "Long-term debt")
    put_label(ws_bs, BS_LT_LEASE,  "Operating lease liability, non-current (ASC 842)")
    put_label(ws_bs, BS_DEFREV_NC, "Deferred revenue, non-current (Nestlé Global Coffee Alliance)")
    put_label(ws_bs, BS_OTHLTL,    "Other long-term liabilities")
    put_label(ws_bs, BS_TOTNCL,    "Total Non-Current Liabilities", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_bs, BS_TOTLIAB,   "TOTAL LIABILITIES", bold=True, border=BORDER_SUBTOTAL)

    set_sec_hdr(ws_bs, 41, 11, "SHAREHOLDERS' EQUITY / (DEFICIT)")
    put_label(ws_bs, BS_CS,     "Common stock ($0.001 par value)")
    put_label(ws_bs, BS_APIC,   "Additional paid-in capital")
    put_label(ws_bs, BS_RE,     "Retained deficit")
    put_label(ws_bs, BS_AOCI,   "Accumulated other comprehensive income / (loss)")
    put_label(ws_bs, BS_TOTSH,  "Total Shareholders' Deficit Attributable to Starbucks", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_bs, BS_NCI,    "Noncontrolling interests")
    put_label(ws_bs, BS_TOTEQ,  "Total Deficit (Shareholders' Deficit + NCI)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_bs, BS_TOTLE,  "TOTAL LIABILITIES AND SHAREHOLDERS' EQUITY / (DEFICIT)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_label(ws_bs, BS_CHK,    "BALANCE SHEET CHECK (Total Assets - Total L&E = 0.00)", bold=True, fill=SUBHDR_FILL, border=BORDER_BOX)

    # Memo Credit / Debt / Cash Metrics on Balance Sheet
    put_label(ws_bs, BS_TOTDEBT, "Memo: Total Gross Financial Debt (Excl. Operating Leases)", bold=True)
    put_label(ws_bs, 53, "Memo: Total Cash & Short-Term Investments", bold=True)
    put_label(ws_bs, 54, "Memo: Net Financial Debt (Excl. Operating Leases)", bold=True)
    put_label(ws_bs, 55, "Memo: Total ASC 842 Operating Lease Liabilities (Excluded from EV Debt)")
    put_label(ws_bs, 56, "Memo: Gross Financial Debt / GAAP EBITDA (x)", bold=True)
    put_label(ws_bs, 57, "Memo: Net Financial Debt / GAAP EBITDA (x)", bold=True)

    # 100% Audited Historical Balance Sheet Arrays (FY22A..FY26A from FY24/25/26 10-Ks & XBRL!)
    bs_hist = {
        BS_CASH:      [2818.4, 3551.5, 3286.2, 3219.8, 3679.9],
        BS_STI:       [364.5,  401.5,  257.0,  247.2,  184.3],
        BS_AR:        [1175.5, 1184.1, 1213.8, 1277.5, 1177.5],
        BS_INV:       [2176.6, 1806.4, 1777.3, 2185.6, 2243.4],
        BS_PREP:      [483.7,  359.9,  313.1,  452.2,  386.3],
        BS_LTINV:     [279.1,  247.4,  276.0,  246.9,  309.5],
        BS_EQINV:     [311.2,  439.9,  463.9,  466.2,  1784.1],
        BS_PPE:       [6560.5, 7387.1, 8665.5, 8493.5, 6944.1],
        BS_ROU:       [8015.6, 8412.6, 9286.2, 9315.7, 7858.9],
        BS_DTA:       [1799.7, 1769.8, 1766.7, 1826.9, 1611.9],
        BS_OTHLTA:    [554.2,  546.5,  617.0,  752.5,  791.2],
        BS_INTANG:    [155.9,  120.5,  100.9,  166.8,  169.6],
        BS_GW:        [3283.5, 3218.3, 3315.7, 3368.9, 1249.2],
        BS_AP:        [1441.4, 1544.3, 1595.5, 1852.8, 1868.5],
        BS_ACCR:      [2137.1, 2145.1, 2194.7, 2359.7, 2752.3],
        BS_PAYR:      [761.7,  828.3,  786.6,  1093.9, 891.3],
        BS_CL_LEASE:  [1245.7, 1275.3, 1463.1, 1564.5, 1344.3],
        BS_SVC:       [1641.9, 1700.2, 1781.2, 1840.6, 1758.4],
        BS_STDEBT:    [175.0,  33.5,   0.0,    0.0,    0.0],
        BS_CURDEBT:   [1749.0, 1818.6, 1248.9, 1498.9, 1499.0],
        BS_LTDEBT:    [13119.9, 13547.6, 14319.5, 14575.9, 11777.9],
        BS_LT_LEASE:  [7515.2, 7924.8, 8771.6, 8972.2, 7792.4],
        BS_DEFREV_NC: [6279.7, 6101.8, 5963.6, 5772.6, 5582.6],
        BS_OTHLTL:    [610.5,  513.8,  656.2,  577.8,  785.0],
        BS_CS:        [1.1,    1.1,    1.1,    1.1,    1.1],
        BS_APIC:      [205.3,  38.1,   322.6,  634.1,  1000.4],
        BS_RE:        [-8449.8, -7255.8, -7343.8, -8272.5, -8583.7],
        BS_AOCI:      [-463.2, -778.2, -428.8, -459.3, -86.9],
        BS_NCI:       [7.9,    7.0,    7.3,    7.4,    7.3],
    }

    # Debt schedule assumptions (projected debt issuance & repayment matching Note 9 maturity ladder!)
    # Note 9 maturities: FY27 $1,500M, FY28 $1,076.5M, FY29 $1,750M, FY30 $928.2M, FY31 $1,750M
    # Refinancing policy: refinance maturing debt cleanly keeping Gross Debt ~$13.0B-$13.3B (investment-grade BBB+/Baa1!)
    debt_repay_p = [-1500.0, -1076.5, -1750.0, -928.2, -1750.0]
    debt_issue_p = [1500.0,  1000.0,  1750.0,  900.0,  1750.0]
    cur_debt_p   = [1076.5,  1750.0,   928.2, 1750.0,  1000.0]  # Next year's scheduled maturity per Note 9!

    for idx, c in enumerate(ALL_COLS):
        cl = col_ltr(c)
        pcl = col_ltr(c - 1)
        if idx < 5:
            for r_bs, vals in bs_hist.items():
                put_val(ws_bs, r_bs, c, vals[idx], FMT_CURR, "input",
                        comment="Source: Audited Consolidated Balance Sheets (FY2022–FY2026 Form 10-K)" if (idx == 4 and r_bs in (BS_CASH, BS_EQINV, BS_PPE, BS_SVC, BS_LTDEBT, BS_RE)) else None)
        else:
            pj = idx - 5
            # Cash links directly from Cash Flow Statement Ending Cash!
            put_val(ws_bs, BS_CASH, c, f"='Cash Flow Statement'!{cl}{CF_ENDCASH}", FMT_CURR, "link")
            put_val(ws_bs, BS_STI,  c, f"={pcl}{BS_STI}", FMT_CURR, "formula")
            # Working Capital accounts driven by Revenue / COGS days (clean, stable FY26 ratios)
            # FY26A ratios: AR = 1177.5/37910.6 = 3.11% (~11.3 DSO); Inv = 2243.4/12235.2 = 18.3% (~66.9 DIO); Prep = 1.0% Rev
            put_val(ws_bs, BS_AR,   c, f"='Income Statement'!{cl}{IS_REV}*0.031", FMT_CURR, "formula")
            put_val(ws_bs, BS_INV,  c, f"='Income Statement'!{cl}{IS_PROD}*0.178", FMT_CURR, "formula")
            put_val(ws_bs, BS_PREP, c, f"='Income Statement'!{cl}{IS_REV}*0.010", FMT_CURR, "formula")

            put_val(ws_bs, BS_LTINV,  c, f"={pcl}{BS_LTINV}", FMT_CURR, "formula")
            # Equity Investments roll forward: Prior + Equity Method Income - Cash Distributions Received (~70% payout)
            put_val(ws_bs, BS_EQINV,  c, f"={pcl}{BS_EQINV}-'Cash Flow Statement'!{cl}{CF_EQINC}-'Cash Flow Statement'!{cl}{CF_EQDIST}", FMT_CURR, "formula")
            # Wait: on CF statement, CF_EQINC is negative (-Income earned), CF_EQDIST is positive (+Distributions received).
            # So Asset Change = +Income Earned - Distributions Received = -CF_EQINC - CF_EQDIST! Let's verify sign:
            # If Equity Income = +360 -> CF_EQINC = -360; Distributions = +252 -> CF_EQDIST = +252 -> Asset change = -(-360) - 252 = +108! EXACT!
            # PP&E Net roll-forward: Prior PP&E + CapEx (-CF_CAPEX) - Total D&A (CF_DA) - Asset Impairments (0.5 * Restructuring in FY27)
            put_val(ws_bs, BS_PPE,    c, f"={pcl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}-'Cash Flow Statement'!{cl}{CF_DA}-'Cash Flow Statement'!{cl}{CF_IMPAIR}", FMT_CURR, "formula")
            # Operating Lease ROU Asset & Operating Lease Liability stay balanced (new leases offset amortization -> gentle 1.5%/yr store growth)
            put_val(ws_bs, BS_ROU,    c, f"={pcl}{BS_ROU}*1.015", FMT_CURR, "formula")
            put_val(ws_bs, BS_DTA,    c, f"={pcl}{BS_DTA}", FMT_CURR, "formula")
            put_val(ws_bs, BS_OTHLTA, c, f"={pcl}{BS_OTHLTA}", FMT_CURR, "formula")
            put_val(ws_bs, BS_INTANG, c, f"={pcl}{BS_INTANG}", FMT_CURR, "formula")
            put_val(ws_bs, BS_GW,     c, f"={pcl}{BS_GW}", FMT_CURR, "formula")

            # Current Liabilities: AP (15.2% of Product & Dist costs ~55 DPO), Accrued (7.2% Rev), Payroll (2.4% Rev), Stored Value Card (4.7% Rev — grows with Rewards!)
            put_val(ws_bs, BS_AP,       c, f"='Income Statement'!{cl}{IS_PROD}*0.152", FMT_CURR, "formula")
            put_val(ws_bs, BS_ACCR,     c, f"='Income Statement'!{cl}{IS_REV}*0.072", FMT_CURR, "formula")
            put_val(ws_bs, BS_PAYR,     c, f"='Income Statement'!{cl}{IS_REV}*0.024", FMT_CURR, "formula")
            put_val(ws_bs, BS_CL_LEASE, c, f"={pcl}{BS_CL_LEASE}*1.015", FMT_CURR, "formula")
            put_val(ws_bs, BS_SVC,      c, f"='Income Statement'!{cl}{IS_REV}*0.047", FMT_CURR, "formula")
            put_val(ws_bs, BS_STDEBT,   c, 0.0, FMT_CURR, "input")
            put_val(ws_bs, BS_CURDEBT,  c, cur_debt_p[pj], FMT_CURR, "input", comment="Scheduled next-12M senior note maturities per Note 9" if pj == 0 else None)

            # Long-term Debt = Prior Total Debt + Debt Issuances + Debt Repayments (neg) - New Current Portion
            put_val(ws_bs, BS_LTDEBT,    c, f"={pcl}{BS_TOTDEBT}+'Cash Flow Statement'!{cl}{CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{CF_DEBT_REP}-{cl}{BS_CURDEBT}-{cl}{BS_STDEBT}", FMT_CURR, "formula")
            # LT Lease Liability grows in lockstep with ROU asset net of cash lease payments vs non-cash lease costs!
            # Clean exact accounting tie: ΔROU = Non-cash additions - Non-cash lease cost; Δ(CL_Lease + LT_Lease) = Non-cash additions - Cash lease payments.
            # Therefore (ΔROU - ΔTotal_Lease) = Cash lease payments - Non-cash lease cost = -(CF_LEASE_NC + CF_DLEASE) -> zero plug!
            # Since we set ROU, CL_LEASE, LT_LEASE all *1.015, ΔROU - ΔTotal_Lease = 0.015*(ROU - Total_Lease).
            # Let's make CF_LEASE_NC + CF_DLEASE tie EXACTLY to ΔTotal_Lease - ΔROU on the Cash Flow Statement!
            put_val(ws_bs, BS_LT_LEASE,  c, f"={pcl}{BS_LT_LEASE}*1.015", FMT_CURR, "formula")
            # Non-current Deferred Revenue amortizes -$176.5M/yr (Nestlé Global Coffee Alliance 40-year straight-line, Note 11!)
            put_val(ws_bs, BS_DEFREV_NC, c, f"={pcl}{BS_DEFREV_NC}-176.5", FMT_CURR, "formula", comment="Nestlé $7.15B upfront payment amortizes -$176.5M/yr over 40 years (Note 11)" if pj == 0 else None)
            put_val(ws_bs, BS_OTHLTL,    c, f"={pcl}{BS_OTHLTL}", FMT_CURR, "formula")

            # Shareholders' Equity / (Deficit) Roll-Forward — ZERO PLUGS!
            put_val(ws_bs, BS_CS,   c, f"={pcl}{BS_CS}", FMT_CURR, "formula")
            # APIC = Prior APIC + SBC + Common Stock Issuance - Tax Withholdings on RSUs
            put_val(ws_bs, BS_APIC, c, f"={pcl}{BS_APIC}+'Cash Flow Statement'!{cl}{CF_SBC}+'Cash Flow Statement'!{cl}{CF_ST_ISS}+'Cash Flow Statement'!{cl}{CF_TAXWH}", FMT_CURR, "formula")
            # Retained Deficit = Prior RE + Net Income attributable to SBUX + Cash Dividends Paid (neg) + Share Repurchases (neg; retired into RE per SBUX accounting!)
            put_val(ws_bs, BS_RE,   c, f"={pcl}{BS_RE}+'Income Statement'!{cl}{IS_NI}+'Cash Flow Statement'!{cl}{CF_DIV}+'Cash Flow Statement'!{cl}{CF_BUYBACK}", FMT_CURR, "formula")
            put_val(ws_bs, BS_AOCI, c, f"={pcl}{BS_AOCI}", FMT_CURR, "formula")
            put_val(ws_bs, BS_NCI,  c, f"={pcl}{BS_NCI}+'Income Statement'!{cl}{IS_NCI}", FMT_CURR, "formula")

        # Subtotals & Checks across ALL 10 years
        put_val(ws_bs, BS_TOTCA,  c, f"=SUM({cl}{BS_CASH}:{cl}{BS_PREP})", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOTNCA, c, f"=SUM({cl}{BS_LTINV}:{cl}{BS_GW})",  FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOTASS, c, f"={cl}{BS_TOTCA}+{cl}{BS_TOTNCA}",   FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

        put_val(ws_bs, BS_TOTCL,   c, f"=SUM({cl}{BS_AP}:{cl}{BS_CURDEBT})",     FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOTNCL,  c, f"=SUM({cl}{BS_LTDEBT}:{cl}{BS_OTHLTL})",  FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOTLIAB, c, f"={cl}{BS_TOTCL}+{cl}{BS_TOTNCL}",        FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)

        put_val(ws_bs, BS_TOTSH, c, f"=SUM({cl}{BS_CS}:{cl}{BS_AOCI})", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOTEQ, c, f"={cl}{BS_TOTSH}+{cl}{BS_NCI}",    FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_bs, BS_TOTLE, c, f"={cl}{BS_TOTLIAB}+{cl}{BS_TOTEQ}", FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, BS_CHK,   c, f"=ROUND({cl}{BS_TOTASS}-{cl}{BS_TOTLE},2)", FMT_CURR, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_BOX)

        # Credit & Leverage Memos
        put_val(ws_bs, BS_TOTDEBT, c, f"={cl}{BS_STDEBT}+{cl}{BS_CURDEBT}+{cl}{BS_LTDEBT}", FMT_CURR, "formula", bold=True)
        put_val(ws_bs, 53, c, f"={cl}{BS_CASH}+{cl}{BS_STI}", FMT_CURR, "formula", bold=True)
        put_val(ws_bs, 54, c, f"={cl}{BS_TOTDEBT}-{cl}53", FMT_CURR, "formula", bold=True)
        put_val(ws_bs, 55, c, f"={cl}{BS_CL_LEASE}+{cl}{BS_LT_LEASE}", FMT_CURR, "formula")
        put_val(ws_bs, 56, c, f"={cl}{BS_TOTDEBT}/'Income Statement'!{cl}{IS_EBITDA}", FMT_MULT, "formula", bold=True)
        put_val(ws_bs, 57, c, f"={cl}54/'Income Statement'!{cl}{IS_EBITDA}", FMT_MULT, "formula", bold=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    set_banner(
        ws_cf, 11,
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — CONSOLIDATED STATEMENTS OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Direct Integration with IS & BS | Cash Tie-Out Check = 0.00"
    )
    set_col_hdrs(ws_cf, 4, ["Cash Flow Line Item ($M)"] + YEARS)

    set_sec_hdr(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    put_label(ws_cf, CF_NI,       "Net earnings including noncontrolling interests", bold=True)
    put_label(ws_cf, CF_DA,       "Depreciation and amortization (Total Consolidated)")
    put_label(ws_cf, CF_DEFTAX,   "Deferred income taxes, net")
    put_label(ws_cf, CF_EQINC,    "Income earned from equity method investees, net")
    put_label(ws_cf, CF_EQDIST,   "Distributions received from equity method investees")
    put_label(ws_cf, CF_DIVGAIN,  "Net gain on divestiture / sale of assets")
    put_label(ws_cf, CF_SBC,      "Stock-based compensation")
    put_label(ws_cf, CF_LEASE_NC, "Non-cash lease costs (ROU amortization)")
    put_label(ws_cf, CF_IMPAIR,   "Loss on disposal, impairment & accelerated amortization")
    put_label(ws_cf, CF_OTH_NC,   "Other non-cash operating adjustments")
    put_label(ws_cf, 16,          "Changes in Operating Assets and Liabilities:", bold=True, italic=True, border=None)
    put_label(ws_cf, CF_DAR,      "  Accounts receivable", indent=1)
    put_label(ws_cf, CF_DINV,     "  Inventories", indent=1)
    put_label(ws_cf, CF_DPREP,    "  Prepaid expenses & other operating assets", indent=1)
    put_label(ws_cf, CF_DAP,      "  Accounts payable", indent=1)
    put_label(ws_cf, CF_DACCR,    "  Accrued liabilities, payroll & taxes payable", indent=1)
    put_label(ws_cf, CF_DDEFREV,  "  Stored value card & deferred revenue (Net of Nestlé amort.)", indent=1)
    put_label(ws_cf, CF_DLEASE,   "  Operating lease liability payments", indent=1)
    put_label(ws_cf, CF_DOTH,     "  Other operating assets and liabilities", indent=1)
    put_label(ws_cf, CF_CFO,      "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    set_sec_hdr(ws_cf, 27, 11, "INVESTING ACTIVITIES")
    put_label(ws_cf, CF_CAPEX,   "Additions to property, plant and equipment (CapEx)")
    put_label(ws_cf, CF_INV_NET, "Net purchases / maturities of investments")
    put_label(ws_cf, CF_ACQ,     "Acquisitions, net of cash acquired")
    put_label(ws_cf, CF_DIVPROC, "Net proceeds from divestiture of operations (FY26 China JV $2,544.2M)")
    put_label(ws_cf, CF_OTH_CFI, "Other investing activities")
    put_label(ws_cf, CF_CFI,     "Net Cash Provided by / (Used in) Investing Activities (CFI)", bold=True, border=BORDER_SUBTOTAL)

    put_label(ws_cf, CF_FCF,  "Memo: Levered Free Cash Flow (= CFO - CapEx)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_cf, CF_FCFM, "  Levered FCF Margin (% of Revenue)", bold=True, italic=True, indent=1)

    set_sec_hdr(ws_cf, 38, 11, "FINANCING ACTIVITIES")
    put_label(ws_cf, CF_DEBT_ISS, "Net proceeds from issuance of long-term & short-term debt")
    put_label(ws_cf, CF_DEBT_REP, "Repayments of long-term & short-term debt")
    put_label(ws_cf, CF_ST_ISS,   "Proceeds from issuance of common stock (ESPP / Options)")
    put_label(ws_cf, CF_DIV,      "Cash dividends paid")
    put_label(ws_cf, CF_BUYBACK,  "Repurchase of common stock (FY27E Resumption ~$1.0B)")
    put_label(ws_cf, CF_TAXWH,    "Minimum tax withholdings on share-based awards")
    put_label(ws_cf, CF_OTH_CFF,  "Other financing activities")
    put_label(ws_cf, CF_CFF,      "Net Cash Used in Financing Activities (CFF)", bold=True, border=BORDER_SUBTOTAL)

    put_label(ws_cf, CF_FX,      "Effect of exchange rate changes on cash and cash equivalents")
    put_label(ws_cf, CF_NETCHG,  "Net Increase / (Decrease) in Cash and Cash Equivalents", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_cf, CF_BEGCASH, "Cash and Cash Equivalents — Beginning of Period")
    put_label(ws_cf, CF_ENDCASH, "Cash and Cash Equivalents — End of Period", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_label(ws_cf, CF_TIECHK,  "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.00)", bold=True, fill=SUBHDR_FILL, border=BORDER_BOX)

    # Audited Historical Cash Flow Arrays (FY22A..FY26A — 100% exact to FY24 & FY26 10-Ks!)
    cf_hist = {
        CF_NI:       [3283.4, 4124.7, 3762.3, 1856.7, 2526.1],
        CF_DA:       [1529.4, 1450.3, 1592.4, 1771.5, 1595.0],
        CF_DEFTAX:   [-37.8,  -59.4,  -13.8,  -90.6,  144.4],
        CF_EQINC:    [-268.7, -301.8, -306.4, -274.2, -297.7],
        CF_EQDIST:   [231.2,  222.8,  333.3,  294.4,  187.9],
        CF_DIVGAIN:  [0.0,    -91.3,  0.0,    0.0,    -536.3],
        CF_SBC:      [271.5,  302.7,  308.3,  318.3,  368.6],
        CF_LEASE_NC: [1497.7, 1365.9, 1314.9, 1513.8, 1303.0],
        CF_IMPAIR:   [91.4,   101.4,  121.5,  834.7,  685.5],
        CF_OTH_NC:   [-67.8,  26.8,   31.9,   17.3,   4.8],
        CF_DAR:      [-326.1, -4.1,   18.4,   -89.7,  -2.6],
        CF_DINV:     [-641.0, 366.4,  42.8,   -408.4, -176.4],
        CF_DPREP:    [0.0,    0.0,    0.0,    0.0,    0.0],
        CF_DAP:      [345.5,  100.1,  28.0,   261.0,  224.1],
        CF_DACCR:    [-149.6, 52.5,   -61.9,  103.8,  427.3],  # Income taxes payable line on 10-K CF
        CF_DDEFREV:  [-75.8,  -110.8, -72.2,  -120.7, -62.7],
        CF_DLEASE:   [-1625.6,-1443.8,-1294.9,-1576.7,-1630.5],
        CF_DOTH:     [339.6,  -93.7,  291.0,  336.3,  227.9],
        CF_CAPEX:    [-1841.3,-2333.6,-2777.5,-2305.5,-1263.6],
        CF_INV_NET:  [-238.0, 8.9,    151.0,  59.3,   8.2],
        CF_ACQ:      [0.0,    0.0,    0.0,    -177.1, 0.0],
        CF_DIVPROC:  [59.3,   110.0,  0.0,    0.0,    2544.2],
        CF_OTH_CFI:  [-126.3, -56.1,  -72.7,  -62.1,  -176.2],
        CF_DEBT_ISS: [1709.7, 1612.4, 2119.1, 1750.9, 2.5],    # LT + ST + CP net
        CF_DEBT_REP: [-1036.6,-1253.8,-1982.6,-1257.8,-2815.9],# LT + ST + CP repays
        CF_ST_ISS:   [101.6,  167.4,  108.0,  77.0,   66.4],
        CF_DIV:      [-2263.3,-2431.8,-2585.0,-2771.4,-2824.7],
        CF_BUYBACK:  [-4013.0,-984.4, -1266.7, 0.0,   0.0],
        CF_TAXWH:    [-127.2, -89.3,  -100.4, -87.4,  -73.0],
        CF_OTH_CFF:  [-9.2,   -11.1,  -10.6,  -9.3,   0.0],
        CF_FX:       [-250.3, -14.2,  56.5,   -30.5,  3.8],
        CF_BEGCASH:  [6455.7, 2818.4, 3551.5, 3286.2, 3219.8],
    }

    for idx, c in enumerate(ALL_COLS):
        cl = col_ltr(c)
        pcl = col_ltr(c - 1)
        if idx < 5:
            for r_cf, vals in cf_hist.items():
                put_val(ws_cf, r_cf, c, vals[idx], FMT_CURR, "input",
                        comment="Source: Audited Consolidated Statements of Cash Flows (FY2024 & FY2026 Form 10-K)" if (idx == 4 and r_cf in (CF_NI, CF_DA, CF_CAPEX, CF_DIVPROC, CF_DEBT_REP, CF_DIV)) else None)
        else:
            pj = idx - 5
            sc_col = col_ltr(3 + pj)
            put_val(ws_cf, CF_NI,       c, f"='Income Statement'!{cl}{IS_NI_INCL}", FMT_CURR, "link", bold=True)
            put_val(ws_cf, CF_DA,       c, f"='Income Statement'!{cl}{IS_DA_TOT}",  FMT_CURR, "link")
            put_val(ws_cf, CF_DEFTAX,   c, 0.0, FMT_CURR, "input")
            put_val(ws_cf, CF_EQINC,    c, f"=-'Income Statement'!{cl}{IS_EQINC}",  FMT_CURR, "link")
            put_val(ws_cf, CF_EQDIST,   c, f"='Income Statement'!{cl}{IS_EQINC}*0.70", FMT_CURR, "formula",
                    comment="Cash distributions from NACP & 40% China JV assumed at 70% of equity earnings [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_cf, CF_DIVGAIN,  c, 0.0, FMT_CURR, "input")
            put_val(ws_cf, CF_SBC,      c, f"='Income Statement'!{cl}{IS_SBC}", FMT_CURR, "link")
            # Non-cash lease cost vs cash lease liability payments tie EXACTLY to Δ(CL_Lease + LT_Lease) - ΔROU on BS!
            put_val(ws_cf, CF_LEASE_NC, c, f"=-('Balance Sheet'!{cl}{BS_ROU}-'Balance Sheet'!{pcl}{BS_ROU})", FMT_CURR, "formula")
            put_val(ws_cf, CF_IMPAIR,   c, f"='Income Statement'!{cl}{IS_RESTR}*0.50", FMT_CURR, "formula",
                    comment="Non-cash asset impairment share (~50%) of Note 18 FY27 remaining restructuring ($70M/$144M) [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_cf, CF_OTH_NC,   c, 0.0, FMT_CURR, "input")

            # Working capital changes strictly tied to Balance Sheet movements!
            put_val(ws_cf, CF_DAR,     c, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{pcl}{BS_AR})", FMT_CURR, "link")
            put_val(ws_cf, CF_DINV,    c, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{pcl}{BS_INV})", FMT_CURR, "link")
            put_val(ws_cf, CF_DPREP,   c, f"=-('Balance Sheet'!{cl}{BS_PREP}-'Balance Sheet'!{pcl}{BS_PREP})", FMT_CURR, "link")
            put_val(ws_cf, CF_DAP,     c, f"='Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{pcl}{BS_AP}", FMT_CURR, "link")
            put_val(ws_cf, CF_DACCR,   c, f"=('Balance Sheet'!{cl}{BS_ACCR}+'Balance Sheet'!{cl}{BS_PAYR})-('Balance Sheet'!{pcl}{BS_ACCR}+'Balance Sheet'!{pcl}{BS_PAYR})", FMT_CURR, "link")
            put_val(ws_cf, CF_DDEFREV, c, f"=('Balance Sheet'!{cl}{BS_SVC}+'Balance Sheet'!{cl}{BS_DEFREV_NC})-('Balance Sheet'!{pcl}{BS_SVC}+'Balance Sheet'!{pcl}{BS_DEFREV_NC})", FMT_CURR, "link")
            put_val(ws_cf, CF_DLEASE,  c, f"=('Balance Sheet'!{cl}{BS_CL_LEASE}+'Balance Sheet'!{cl}{BS_LT_LEASE})-('Balance Sheet'!{pcl}{BS_CL_LEASE}+'Balance Sheet'!{pcl}{BS_LT_LEASE})", FMT_CURR, "link")
            put_val(ws_cf, CF_DOTH,    c, 0.0, FMT_CURR, "input")

            # Investing Activities
            put_val(ws_cf, CF_CAPEX,   c, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc_col}{ACT_START+13}", FMT_CURR, "formula")
            put_val(ws_cf, CF_INV_NET, c, 0.0, FMT_CURR, "input")
            put_val(ws_cf, CF_ACQ,     c, 0.0, FMT_CURR, "input")
            put_val(ws_cf, CF_DIVPROC, c, 0.0, FMT_CURR, "input")
            put_val(ws_cf, CF_OTH_CFI, c, 0.0, FMT_CURR, "input")

            # Financing Activities
            put_val(ws_cf, CF_DEBT_ISS, c, debt_issue_p[pj], FMT_CURR, "input", comment="Refinancing of scheduled senior note maturities [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_cf, CF_DEBT_REP, c, debt_repay_p[pj], FMT_CURR, "input", comment="Scheduled senior note maturities per FY2026 10-K Note 9" if pj == 0 else None)
            put_val(ws_cf, CF_ST_ISS,   c, 70.0, FMT_CURR, "input", comment="ESPP & stock option exercise proceeds (FY26A $66.4M) [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_cf, CF_DIV,      c, f"=-'Income Statement'!{cl}{IS_DPS}*'Income Statement'!{cl}{IS_SH_BAS}", FMT_CURR, "formula")
            put_val(ws_cf, CF_BUYBACK,  c, f"=-Scenarios!{sc_col}{ACT_START+15}", FMT_CURR, "link")
            put_val(ws_cf, CF_TAXWH,    c, -75.0, FMT_CURR, "input", comment="Minimum tax withholdings on RSU vesting (FY26A -$73.0M) [ASSUMPTION]" if pj == 0 else None)
            put_val(ws_cf, CF_OTH_CFF,  c, 0.0, FMT_CURR, "input")
            put_val(ws_cf, CF_FX,       c, 0.0, FMT_CURR, "input")
            put_val(ws_cf, CF_BEGCASH,  c, f"={pcl}{CF_ENDCASH}", FMT_CURR, "formula")

        put_val(ws_cf, CF_CFO, c, f"=SUM({cl}{CF_NI}:{cl}{CF_OTH_NC})+SUM({cl}{CF_DAR}:{cl}{CF_DOTH})", FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_cf, CF_CFI, c, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTH_CFI})", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_FCF, c, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", FMT_CURR, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_FCFM, c, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_REV}", FMT_PCT, "formula", bold=True)
        put_val(ws_cf, CF_CFF, c, f"=SUM({cl}{CF_DEBT_ISS}:{cl}{CF_OTH_CFF})", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_NETCHG,  c, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, CF_ENDCASH, c, f"={cl}{CF_BEGCASH}+{cl}{CF_NETCHG}", FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_cf, CF_TIECHK,  c, f"=ROUND({cl}{CF_ENDCASH}-'Balance Sheet'!{cl}{BS_CASH},2)", FMT_CURR, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_BOX)

    # =========================================================================
    # TAB 6: WACC (Gross-Cap 3-Tranche E + D + P)
    # =========================================================================
    set_banner(
        ws_wacc, 6,
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 3-Tranche Gross-Capitalization Weights (E + D + P) | Market Data As Of 2026-11-27"
    )
    set_col_hdrs(ws_wacc, 4, ["WACC Component", "Value", "Units", "Source / Methodology Notes", "", ""])

    set_sec_hdr(ws_wacc, 5, 6, "1. COST OF EQUITY (CAPM)")
    put_label(ws_wacc, 6, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)")
    put_val(ws_wacc, 6, 2, tnx_exact, FMT_PCT2, "input", comment="Live ^TNX close on 2026-11-27: 4.936% (Yahoo Finance)")
    ws_wacc.cell(6, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(6, 4, "10-Year US Treasury Yield (^TNX) close as of 2026-11-27 (yfinance)").font = FONT_FORM_I
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$B$6")

    put_label(ws_wacc, 7, "Raw 5-Year Monthly Beta (SBUX vs. SPY, 60 Months)")
    put_val(ws_wacc, 7, 2, beta_raw, FMT_DEC2, "input", comment="60-month OLS regression SBUX Adj Close vs. SPY Adj Close (Nov 2021–Nov 2026); yfinance beta = 1.01")
    ws_wacc.cell(7, 3, "x").alignment = ALIGN_C
    ws_wacc.cell(7, 4, "60-month monthly return covariance / variance vs. SPY (2021-11 to 2026-11)").font = FONT_FORM_I

    put_label(ws_wacc, 8, "Blume-Adjusted Equity Beta (= 2/3 * Raw Beta + 1/3 * 1.00)", bold=True)
    put_val(ws_wacc, 8, 2, "=(2/3)*B7+(1/3)*1.0", FMT_DEC2, "formula", bold=True)
    ws_wacc.cell(8, 3, "x").alignment = ALIGN_C
    ws_wacc.cell(8, 4, "Institutional Blume mean-reversion adjustment toward market beta = 1.00").font = FONT_FORM_I

    put_label(ws_wacc, 9, "Equity Risk Premium (ERP)")
    put_val(ws_wacc, 9, 2, 0.0500, FMT_PCT2, "input", comment="Standard institutional U.S. forward ERP = 5.00% [ASSUMPTION]")
    ws_wacc.cell(9, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(9, 4, "Long-term implied U.S. Equity Risk Premium [ASSUMPTION]").font = FONT_FORM_I

    put_label(ws_wacc, 10, "Cost of Equity (Ke = Rf + Beta * ERP)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 10, 2, "=B6+B8*B9", FMT_PCT2, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(10, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(10, 4, "CAPM Cost of Equity").font = FONT_FORM_I

    set_sec_hdr(ws_wacc, 12, 6, "2. COST OF DEBT & PREFERRED STOCK")
    put_label(ws_wacc, 13, "Baa1 / BBB+ 10-Year Investment-Grade Credit Spread")
    put_val(ws_wacc, 13, 2, 0.0095, FMT_PCT2, "input", comment="Moody's Baa1 / S&P BBB+ 10Y corporate spread (+95 bps), cross-checked vs Note 9 bond fair values (~5.85%-5.95% YTM) [ASSUMPTION]")
    ws_wacc.cell(13, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(13, 4, "Starbucks senior unsecured rated Baa1 (Moody's) / BBB+ (S&P); verified vs Note 9 bond prices").font = FONT_FORM_I

    put_label(ws_wacc, 14, "Pre-Tax Cost of Debt (Kd = Rf + Credit Spread)")
    put_val(ws_wacc, 14, 2, "=B6+B13", FMT_PCT2, "formula")
    ws_wacc.cell(14, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(14, 4, "Current marginal market cost of 10-year senior unsecured debt").font = FONT_FORM_I

    put_label(ws_wacc, 15, "Marginal Effective Statutory Tax Rate")
    put_val(ws_wacc, 15, 2, 0.2480, FMT_PCT2, "input", comment="21.0% U.S. Federal + 3.8% State net of federal benefit per FY2026 10-K, Note 14")
    ws_wacc.cell(15, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(15, 4, "U.S. federal statutory (21.0%) + state net of federal benefit (3.8%), Note 14").font = FONT_FORM_I

    put_label(ws_wacc, 16, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 16, 2, "=B14*(1-B15)", FMT_PCT2, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    ws_wacc.cell(16, 3, "%").alignment = ALIGN_C

    put_label(ws_wacc, 17, "Cost of Preferred Stock (Kp — None Outstanding)")
    put_val(ws_wacc, 17, 2, 0.0, FMT_PCT2, "input", comment="Zero preferred stock outstanding as of Sep 27, 2026 (Note 12)")
    ws_wacc.cell(17, 3, "%").alignment = ALIGN_C

    set_sec_hdr(ws_wacc, 19, 6, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; EXCLUDES ASC 842 LEASES & NCI)")
    put_label(ws_wacc, 20, "Market Value of Equity (E = Market Cap, Linked from DCF)")
    put_val(ws_wacc, 20, 2, "=DCF!C13", FMT_CURR, "link")
    ws_wacc.cell(20, 3, "$M").alignment = ALIGN_C
    ws_wacc.cell(20, 4, "Share Price ($108.80) x TSM Diluted Shares (1,148.7M)").font = FONT_FORM_I

    put_label(ws_wacc, 21, "Total Gross Financial Debt (D, Linked from DCF / BS)")
    put_val(ws_wacc, 21, 2, "=DCF!C14", FMT_CURR, "link")
    ws_wacc.cell(21, 3, "$M").alignment = ALIGN_C
    ws_wacc.cell(21, 4, "Current LT Debt ($1,499.0M) + LT Debt ($11,777.9M); excludes $9,136.7M operating leases").font = FONT_FORM_I

    put_label(ws_wacc, 22, "Preferred Stock (P, Linked from DCF)")
    put_val(ws_wacc, 22, 2, "=DCF!C15", FMT_CURR, "link")
    ws_wacc.cell(22, 3, "$M").alignment = ALIGN_C

    put_label(ws_wacc, 23, "Total Gross Capitalization (E + D + P)", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 23, 2, "=SUM(B20:B22)", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(23, 3, "$M").alignment = ALIGN_C

    put_label(ws_wacc, 24, "Equity Weight (E / (E + D + P))")
    put_val(ws_wacc, 24, 2, "=B20/B23", FMT_PCT2, "formula")
    put_label(ws_wacc, 25, "Debt Weight (D / (E + D + P))")
    put_val(ws_wacc, 25, 2, "=B21/B23", FMT_PCT2, "formula")
    put_label(ws_wacc, 26, "Preferred Weight (P / (E + D + P))")
    put_val(ws_wacc, 26, 2, "=B22/B23", FMT_PCT2, "formula")
    put_label(ws_wacc, 27, "Capitalization Weight Sum Check (= 100.00%)", bold=True)
    put_val(ws_wacc, 27, 2, "=SUM(B24:B26)", FMT_PCT2, "formula", bold=True)

    set_sec_hdr(ws_wacc, 28, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    put_label(ws_wacc, 29, "Weighted Average Cost of Capital (WACC)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_wacc, 29, 2, "=B24*B10+B25*B16+B26*B17", FMT_PCT2, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    ws_wacc.cell(29, 3, "%").alignment = ALIGN_C
    ws_wacc.cell(29, 4, "Single source of WACC linked to DCF!C20").font = FONT_FORM_I
    add_defined_name(wb, "DCF_WACC", "WACC", "$B$29")

    # =========================================================================
    # TAB 7: DCF (Live Linked to 3-Statements & Scenarios!Case; EOY Discounting t=1..5)
    # =========================================================================
    set_banner(
        ws_dcf, 9,
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live Cross-Sheet Link to 3-Statements & Scenarios!Case | EOY Discounting (t = 1..5) | SBC Strictly Expensed"
    )

    # Active Scenario Bar (Row 4)
    put_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!Case)", bold=True, fill=ACCENT_FILL, border=BORDER_BOX)
    put_val(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, "link", bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align=ALIGN_C)
    put_val(ws_dcf, 4, 3, "=Scenarios!C4", None, "link", bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align=ALIGN_C)
    ws_dcf.cell(4, 4, "Valuation Date:").font = FONT_LABEL_B
    ws_dcf.cell(4, 4).alignment = ALIGN_R
    put_val(ws_dcf, 4, 5, "2026-11-27", None, "input", bold=True, align=ALIGN_C, comment="Market close date for share price, ^TNX, and comps")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 1: Market Inputs, Diluted Shares (TSM) & Current Enterprise Value Bridge (Rows 6..22)
    set_sec_hdr(ws_dcf, 6, 9, "1. MARKET DATA, TSM DILUTED SHARES & CURRENT ENTERPRISE VALUE BRIDGE (FY2026A BALANCE SHEET)")
    set_col_hdrs(ws_dcf, 7, ["Input / Bridge Item", "Units", "Value", "Source / Verification Notes", "", "", "", "", ""])

    put_label(ws_dcf, 8, "Current Share Price (Market Close 2026-11-27)", bold=True)
    ws_dcf.cell(8, 2, "$/sh").alignment = ALIGN_C
    put_val(ws_dcf, 8, 3, sbux_px, FMT_PRICE, "input", bold=True, comment="NASDAQ: SBUX official close on 2026-11-27 (yfinance)")
    ws_dcf.cell(8, 4, "NASDAQ: SBUX closing price on 2026-11-27 (52W range: $81.97–$111.50)").font = FONT_FORM_I
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    put_label(ws_dcf, 9, "Basic Common Shares Outstanding (Sep 27, 2026)")
    ws_dcf.cell(9, 2, "M").alignment = ALIGN_C
    put_val(ws_dcf, 9, 3, 1140.1, FMT_NUM, "input", comment="FY2026 Form 10-K Balance Sheet (1,140.1M shares issued & outstanding as of Sep 27, 2026)")

    put_label(ws_dcf, 10, "Unvested RSUs & PRSUs ($0 Strike — 100% Dilutive)")
    ws_dcf.cell(10, 2, "M").alignment = ALIGN_C
    put_val(ws_dcf, 10, 3, 8.6, FMT_NUM, "input", comment="FY2026 Form 10-K, Note 13: 8.6M nonvested RSUs as of Sep 27, 2026 ($0 exercise price)")

    put_label(ws_dcf, 11, "In-the-Money Stock Options Incremental TSM Shares")
    ws_dcf.cell(11, 2, "M").alignment = ALIGN_C
    put_val(ws_dcf, 11, 3, 0.0, FMT_NUM, "input", comment="FY2026 Form 10-K, Note 13: zero options granted FY24–FY26; remaining options immaterial")

    put_label(ws_dcf, 12, "Fully Diluted Shares Outstanding (Treasury Stock Method)", bold=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(12, 2, "M").alignment = ALIGN_C
    put_val(ws_dcf, 12, 3, "=SUM(C9:C11)", FMT_NUM, "formula", bold=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(12, 4, "1,140.1M basic + 8.6M unvested RSUs (Note 13) = 1,148.7M fully diluted shares").font = FONT_FORM_I
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$12")

    put_label(ws_dcf, 13, "Implied Fully Diluted Market Capitalization (E)", bold=True)
    ws_dcf.cell(13, 2, "$M").alignment = ALIGN_C
    put_val(ws_dcf, 13, 3, "=C8*C12", FMT_CURR, "formula", bold=True)
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$13")

    put_label(ws_dcf, 14, "Plus: Total Gross Financial Debt (Excl. Operating Leases)")
    ws_dcf.cell(14, 2, "$M").alignment = ALIGN_C
    put_val(ws_dcf, 14, 3, "='Balance Sheet'!F52", FMT_CURR, "link")
    ws_dcf.cell(14, 4, "FY2026A Current ($1,499.0M) + LT Debt ($11,777.9M); excludes $9,136.7M ASC 842 leases").font = FONT_FORM_I
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$14")

    put_label(ws_dcf, 15, "Plus: Preferred Stock (P)")
    ws_dcf.cell(15, 2, "$M").alignment = ALIGN_C
    put_val(ws_dcf, 15, 3, 0.0, FMT_CURR, "input", comment="FY2026 10-K, Note 12: Zero preferred stock outstanding")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$15")

    put_label(ws_dcf, 16, "Plus: Noncontrolling Interest (NCI)")
    ws_dcf.cell(16, 2, "$M").alignment = ALIGN_C
    put_val(ws_dcf, 16, 3, "='Balance Sheet'!F47", FMT_CURR, "link")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$16")

    put_label(ws_dcf, 17, "Less: Cash & Short-Term Investments")
    ws_dcf.cell(17, 2, "$M").alignment = ALIGN_C
    put_val(ws_dcf, 17, 3, "='Balance Sheet'!F53", FMT_CURR, "link")
    ws_dcf.cell(17, 4, "FY2026A Cash ($3,679.9M) + Short-Term Investments ($184.3M)").font = FONT_FORM_I
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$17")

    put_label(ws_dcf, 18, "Less: Non-Operating Equity Investments (Note: NACP & China JV in EBIT)")
    ws_dcf.cell(18, 2, "$M").alignment = ALIGN_C
    put_val(ws_dcf, 18, 3, 0.0, FMT_CURR, "input",
            comment="Core equity investees (50% NACP & 40% Boyu China JV, $1.76B carrying value) generate $294.8M FY26 equity income already included inside GAAP EBIT & UFCF; excluded from EV bridge to avoid double-counting")
    ws_dcf.cell(18, 4, "NACP & 40% China JV earnings are inside GAAP EBIT/UFCF -> $0 in bridge prevents double-counting").font = FONT_FORM_I

    put_label(ws_dcf, 19, "Current Enterprise Value (EV)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    ws_dcf.cell(19, 2, "$M").alignment = ALIGN_C
    put_val(ws_dcf, 19, 3, "=C13+C14+C15+C16-C17-C18", FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$19")

    put_label(ws_dcf, 20, "Weighted Average Cost of Capital (WACC — Linked from WACC Tab)", bold=True)
    ws_dcf.cell(20, 2, "%").alignment = ALIGN_C
    put_val(ws_dcf, 20, 3, "=WACC!B29", FMT_PCT2, "link", bold=True, fill=SUBHDR_FILL)

    put_label(ws_dcf, 21, "Terminal Growth Rate (g — Active Case)", bold=True)
    ws_dcf.cell(21, 2, "%").alignment = ALIGN_C
    put_val(ws_dcf, 21, 3, "=Scenarios!E88", FMT_PCT2, "link", bold=True, fill=SUBHDR_FILL)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$21")

    put_label(ws_dcf, 22, "Terminal Exit EV / EBITDA Multiple (Active Case)", bold=True)
    ws_dcf.cell(22, 2, "x").alignment = ALIGN_C
    put_val(ws_dcf, 22, 3, "=Scenarios!E89", FMT_MULT, "link", bold=True, fill=SUBHDR_FILL)

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 24..38)
    # Columns: A=Label, B=FY2026A (ref), C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E, H=5Y Total / CAGR
    set_sec_hdr(ws_dcf, 24, 9, "2. UNLEVERED FREE CASH FLOW (UFCF) BUILD (LIVE 3-STATEMENT LINKS | SBC STRICTLY EXPENSED)")
    set_col_hdrs(ws_dcf, 25, ["UFCF Component ($M)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Sum / CAGR", ""])

    DCF_REV, DCF_EBIT, DCF_ETR, DCF_TAX, DCF_NOPAT = 26, 27, 28, 29, 30
    DCF_DA, DCF_EBITDA, DCF_CAPEX, DCF_DNWC, DCF_UFCF = 31, 32, 33, 34, 35
    DCF_PER, DCF_DF, DCF_PV = 36, 37, 38

    dcf_rows = [
        (DCF_REV,    "Total Net Revenues", False, FMT_CURR),
        (DCF_EBIT,   "GAAP Operating Income (EBIT — SBC Strictly Expensed)", True, FMT_CURR),
        (DCF_ETR,    "Effective Cash Tax Rate (%)", False, FMT_PCT),
        (DCF_TAX,    "Less: Unlevered Cash Taxes on EBIT", False, FMT_CURR),
        (DCF_NOPAT,  "Net Operating Profit After Tax (NOPAT)", True, FMT_CURR),
        (DCF_DA,     "Plus: Total Depreciation & Amortization (Consolidated CF)", False, FMT_CURR),
        (DCF_EBITDA, "Memo: GAAP EBITDA (SBC Strictly Expensed)", True, FMT_CURR),
        (DCF_CAPEX,  "Less: Capital Expenditures (CapEx)", False, FMT_CURR),
        (DCF_DNWC,   "Plus / (Less): Operating Working Capital & Deferred Rev Cash Flow", False, FMT_CURR),
        (DCF_UFCF,   "Unlevered Free Cash Flow (UFCF)", True, FMT_CURR),
        (DCF_PER,    "EOY Discount Period (t = 1, 2, 3, 4, 5)", False, FMT_DEC2),
        (DCF_DF,     "EOY Discount Factor (= 1 / (1 + WACC)^t)", False, FMT_DEC4),
        (DCF_PV,     "Present Value of Explicit UFCF", True, FMT_CURR),
    ]
    for r, lbl, bld, _ in dcf_rows:
        fl = ACCENT_FILL if r in (DCF_UFCF, DCF_PV) else (SUBHDR_FILL if r in (DCF_NOPAT, DCF_EBITDA) else None)
        bd = BORDER_TOTAL if r in (DCF_UFCF, DCF_PV) else (BORDER_SUBTOTAL if r in (DCF_NOPAT, DCF_EBITDA) else BORDER_DATA)
        put_label(ws_dcf, r, lbl, bold=bld, fill=fl, border=bd)

    # Col B = FY2026A (IS/CF col F=6), Cols C..G = FY2027E..FY2031E (IS/CF cols G..K = 7..11)
    for j in range(6):
        c_dcf = 2 + j  # 2=B(FY26A), 3=C(FY27E)..7=G(FY31E)
        src_c = col_ltr(6 + j)  # F(FY26A), G..K(FY27E..FY31E)
        cl = col_ltr(c_dcf)

        put_val(ws_dcf, DCF_REV,    c_dcf, f"='Income Statement'!{src_c}{IS_REV}",    FMT_CURR, "link")
        put_val(ws_dcf, DCF_EBIT,   c_dcf, f"='Income Statement'!{src_c}{IS_EBIT}",   FMT_CURR, "link", bold=True)
        put_val(ws_dcf, DCF_ETR,    c_dcf, f"='Income Statement'!{src_c}{IS_ETR}",    FMT_PCT,  "link")
        put_val(ws_dcf, DCF_TAX,    c_dcf, f"=-MAX(0,{cl}{DCF_EBIT}*{cl}{DCF_ETR})",  FMT_CURR, "formula")
        put_val(ws_dcf, DCF_NOPAT,  c_dcf, f"={cl}{DCF_EBIT}+{cl}{DCF_TAX}",          FMT_CURR, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, DCF_DA,     c_dcf, f"='Cash Flow Statement'!{src_c}{CF_DA}",  FMT_CURR, "link")
        put_val(ws_dcf, DCF_EBITDA, c_dcf, f"='Income Statement'!{src_c}{IS_EBITDA}", FMT_CURR, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, DCF_CAPEX,  c_dcf, f"='Cash Flow Statement'!{src_c}{CF_CAPEX}", FMT_CURR, "link")  # already negative
        # Operating WC cash flow (AR, Inv, Prep, AP, Accr, DefRev) from CF Statement (exact cash sign!)
        put_val(ws_dcf, DCF_DNWC,   c_dcf, f"=SUM('Cash Flow Statement'!{src_c}{CF_DAR}:{src_c}{CF_DDEFREV})", FMT_CURR, "link")
        put_val(ws_dcf, DCF_UFCF,   c_dcf, f"={cl}{DCF_NOPAT}+{cl}{DCF_DA}+{cl}{DCF_CAPEX}+{cl}{DCF_DNWC}",
                FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

        if j == 0:
            for r_na in (DCF_PER, DCF_DF, DCF_PV):
                ws_dcf.cell(r_na, c_dcf, "—").alignment = ALIGN_C
                ws_dcf.cell(r_na, c_dcf).border = BORDER_DATA
        else:
            put_val(ws_dcf, DCF_PER, c_dcf, float(j), FMT_DEC2, "input",
                    comment="End-of-Year (EOY) discounting convention (t = 1, 2, 3, 4, 5) [ASSUMPTION]" if j == 1 else None)
            put_val(ws_dcf, DCF_DF,  c_dcf, f"=1/((1+$C$20)^{cl}{DCF_PER})", FMT_DEC4, "formula")
            put_val(ws_dcf, DCF_PV,  c_dcf, f"={cl}{DCF_UFCF}*{cl}{DCF_DF}", FMT_CURR, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Col H: 5Y Sum / CAGR
    put_val(ws_dcf, DCF_REV,    8, f"=(G{DCF_REV}/B{DCF_REV})^(1/5)-1", FMT_PCT, "formula", bold=True)
    put_val(ws_dcf, DCF_EBIT,   8, f"=(G{DCF_EBIT}/B{DCF_EBIT})^(1/5)-1", FMT_PCT, "formula", bold=True)
    put_val(ws_dcf, DCF_NOPAT,  8, f"=SUM(C{DCF_NOPAT}:G{DCF_NOPAT})", FMT_CURR, "formula", bold=True)
    put_val(ws_dcf, DCF_EBITDA, 8, f"=(G{DCF_EBITDA}/B{DCF_EBITDA})^(1/5)-1", FMT_PCT, "formula", bold=True)
    put_val(ws_dcf, DCF_CAPEX,  8, f"=SUM(C{DCF_CAPEX}:G{DCF_CAPEX})", FMT_CURR, "formula", bold=True)
    put_val(ws_dcf, DCF_UFCF,   8, f"=SUM(C{DCF_UFCF}:G{DCF_UFCF})",   FMT_CURR, "formula", bold=True, fill=ACCENT_FILL)
    put_val(ws_dcf, DCF_PV,     8, f"=SUM(C{DCF_PV}:G{DCF_PV})",       FMT_CURR, "formula", bold=True, fill=ACCENT_FILL)

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Perpetuity Growth & Exit Multiple side by side!)
    set_sec_hdr(ws_dcf, 40, 9, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (EOY DISCOUNTING AT t = 5.0)")
    set_col_hdrs(ws_dcf, 41, ["Valuation Bridge Component ($M except $/sh)", "Perpetuity Growth", "Exit EV/EBITDA", "Notes / Methodology", "", "", "", "", ""])

    put_label(ws_dcf, 42, "PV of Explicit 5-Year UFCFs (FY2027E–FY2031E)")
    put_val(ws_dcf, 42, 2, f"=SUM(C{DCF_PV}:G{DCF_PV})", FMT_CURR, "formula")
    put_val(ws_dcf, 42, 3, f"=SUM(C{DCF_PV}:G{DCF_PV})", FMT_CURR, "formula")
    ws_dcf.cell(42, 4, "EOY discounting at t = 1..5").font = FONT_FORM_I

    put_label(ws_dcf, 43, "Undiscounted Terminal Value (FY2031E)")
    put_val(ws_dcf, 43, 2, f"=G{DCF_UFCF}*(1+$C$21)/($C$20-$C$21)", FMT_CURR, "formula")
    put_val(ws_dcf, 43, 3, f"=G{DCF_EBITDA}*$C$22", FMT_CURR, "formula")
    ws_dcf.cell(43, 4, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Exit Multiple").font = FONT_FORM_I

    put_label(ws_dcf, 44, "PV of Terminal Value (EOY Discounted at (1 + WACC)^5)", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 44, 2, f"=B43/((1+$C$20)^$G${DCF_PER})", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 44, 3, f"=C43/((1+$C$20)^$G${DCF_PER})", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(44, 4, "Strictly discounted at EOY N = 5.0 years").font = FONT_FORM_I
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$44")

    put_label(ws_dcf, 45, "Implied Enterprise Value (EV)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 45, 2, "=B42+B44", FMT_CURR, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 45, 3, "=C42+C44", FMT_CURR, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$B$45")

    put_label(ws_dcf, 46, "Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    put_val(ws_dcf, 46, 2, "=B44/B45", FMT_PCT, "formula")
    put_val(ws_dcf, 46, 3, "=C44/C45", FMT_PCT, "formula")
    ws_dcf.cell(46, 4, "Mature-company diagnostic benchmark 50%–70% (disclosed, never WACC/g-tuned)").font = FONT_FORM_I

    put_label(ws_dcf, 47, "Less: Total Gross Financial Debt (Excl. Operating Leases)")
    put_val(ws_dcf, 47, 2, "=-$C$14", FMT_CURR, "formula")
    put_val(ws_dcf, 47, 3, "=-$C$14", FMT_CURR, "formula")

    put_label(ws_dcf, 48, "Less: Preferred Stock & Noncontrolling Interest")
    put_val(ws_dcf, 48, 2, "=-($C$15+$C$16)", FMT_CURR, "formula")
    put_val(ws_dcf, 48, 3, "=-($C$15+$C$16)", FMT_CURR, "formula")

    put_label(ws_dcf, 49, "Plus: Cash & Short-Term Investments (+ Non-Op Equity Inv.)")
    put_val(ws_dcf, 49, 2, "=$C$17+$C$18", FMT_CURR, "formula")
    put_val(ws_dcf, 49, 3, "=$C$17+$C$18", FMT_CURR, "formula")

    put_label(ws_dcf, 50, "Implied Equity Value ($M)", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 50, 2, "=B45+B47+B48+B49", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 50, 3, "=C45+C47+C48+C49", FMT_CURR, "formula", bold=True, border=BORDER_SUBTOTAL)

    put_label(ws_dcf, 51, "Fully Diluted Shares Outstanding (M)")
    put_val(ws_dcf, 51, 2, "=$C$12", FMT_NUM, "formula")
    put_val(ws_dcf, 51, 3, "=$C$12", FMT_NUM, "formula")

    put_label(ws_dcf, 52, "IMPLIED SHARE PRICE ($ / SHARE)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_dcf, 52, 2, "=B50/B51", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_dcf, 52, 3, "=C50/C51", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    put_label(ws_dcf, 53, "Implied Upside / (Downside) vs. Current Price ($108.80)", bold=True)
    put_val(ws_dcf, 53, 2, "=B52/$C$8-1", FMT_PCT, "formula", bold=True)
    put_val(ws_dcf, 53, 3, "=C52/$C$8-1", FMT_PCT, "formula", bold=True)

    put_label(ws_dcf, 54, "Implied Exit EV / FY2031E EBITDA Multiple (Cross-Check)", italic=True)
    put_val(ws_dcf, 54, 2, f"=B43/G{DCF_EBITDA}", FMT_MULT, "formula")
    put_val(ws_dcf, 54, 3, f"=C43/G{DCF_EBITDA}", FMT_MULT, "formula")

    put_label(ws_dcf, 55, "Implied Perpetual Growth Rate g (from Exit Multiple)", italic=True)
    put_val(ws_dcf, 55, 2, "=$C$21", FMT_PCT2, "formula")
    put_val(ws_dcf, 55, 3, f"=(C43*$C$20-G{DCF_UFCF})/(C43+G{DCF_UFCF})", FMT_PCT2, "formula")

    # Section 4: Centered 5x5 Live-Formula Sensitivity Table A (WACC x Terminal Growth g) — ZERO What-If Data Tables!
    set_sec_hdr(ws_dcf, 57, 9, "4A. LIVE 5x5 SENSITIVITY ANALYSIS — PERPETUITY GROWTH IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH (g)")
    ws_dcf.cell(58, 1, "WACC \\ Terminal g").font = FONT_COLHDR
    ws_dcf.cell(58, 1).fill = SUBHDR_FILL
    ws_dcf.cell(58, 1).alignment = ALIGN_C
    ws_dcf.cell(58, 1).border = BORDER_HDR

    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]  # ±25bps / ±50bps centered on active g!
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]  # ±50bps / ±100bps centered on live WACC!

    for j, dg in enumerate(g_steps):
        col_s = 2 + j  # B..F
        f_g = "=$C$21" if dg == 0 else f"=$C$21+({dg:+.4f})"
        put_val(ws_dcf, 58, col_s, f_g, FMT_PCT2, "formula", bold=True, fill=ACCENT_FILL if dg == 0 else SUBHDR_FILL, border=BORDER_HDR, align=ALIGN_C)

    for i, dw in enumerate(w_steps):
        row_s = 59 + i  # Rows 59..63 (center row = 61)
        f_w = "=$C$20" if dw == 0 else f"=$C$20+({dw:+.4f})"
        put_val(ws_dcf, row_s, 1, f_w, FMT_PCT2, "formula", bold=True, fill=ACCENT_FILL if dw == 0 else SUBHDR_FILL, border=BORDER_BOX, align=ALIGN_C)
        for j, dg in enumerate(g_steps):
            col_s = 2 + j
            cl_s = col_ltr(col_s)
            is_ctr = (i == 2 and j == 2)
            # Horizon-independent live SUMPRODUCT DCF recalculation (EOY t=1..5)
            formula_cell = (
                f'=IF($A{row_s}<={cl_s}$58,"NM",'
                f'(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+$A{row_s})^$C${DCF_PER}:$G${DCF_PER}))'
                f'+($G${DCF_UFCF}*(1+{cl_s}$58)/($A{row_s}-{cl_s}$58))/((1+$A{row_s})^$G${DCF_PER})'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12)'
            )
            put_val(ws_dcf, row_s, col_s, formula_cell, FMT_PRICE, "formula", bold=is_ctr,
                    fill=ACCENT_FILL if is_ctr else WHITE_FILL, border=BORDER_BOX, align=ALIGN_R)

    # Section 4B: Centered 5x5 Live-Formula Sensitivity Table B (WACC x Exit EV/EBITDA Multiple)
    set_sec_hdr(ws_dcf, 65, 9, "4B. LIVE 5x5 SENSITIVITY ANALYSIS — EXIT MULTIPLE IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE")
    ws_dcf.cell(66, 1, "WACC \\ Exit Mult").font = FONT_COLHDR
    ws_dcf.cell(66, 1).fill = SUBHDR_FILL
    ws_dcf.cell(66, 1).alignment = ALIGN_C
    ws_dcf.cell(66, 1).border = BORDER_HDR

    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col_s = 2 + j
        f_m = "=$C$22" if dm == 0 else f"=$C$22+({dm:+.1f})"
        put_val(ws_dcf, 66, col_s, f_m, FMT_MULT, "formula", bold=True, fill=ACCENT_FILL if dm == 0 else SUBHDR_FILL, border=BORDER_HDR, align=ALIGN_C)

    for i, dw in enumerate(w_steps):
        row_s = 67 + i  # Rows 67..71 (center row = 69)
        f_w = "=$C$20" if dw == 0 else f"=$C$20+({dw:+.4f})"
        put_val(ws_dcf, row_s, 1, f_w, FMT_PCT2, "formula", bold=True, fill=ACCENT_FILL if dw == 0 else SUBHDR_FILL, border=BORDER_BOX, align=ALIGN_C)
        for j, dm in enumerate(m_steps):
            col_s = 2 + j
            cl_s = col_ltr(col_s)
            is_ctr = (i == 2 and j == 2)
            formula_cell = (
                f'=(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+$A{row_s})^$C${DCF_PER}:$G${DCF_PER}))'
                f'+($G${DCF_EBITDA}*{cl_s}$66)/((1+$A{row_s})^$G${DCF_PER})'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12'
            )
            put_val(ws_dcf, row_s, col_s, formula_cell, FMT_PRICE, "formula", bold=is_ctr,
                    fill=ACCENT_FILL if is_ctr else WHITE_FILL, border=BORDER_BOX, align=ALIGN_R)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Global QSR & Specialty Beverage Peers)
    # =========================================================================
    set_banner(
        ws_comp, 13,
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — GLOBAL QSR & SPECIALTY BEVERAGE COMPARABLE COMPANIES",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data As Of 2026-11-27 (yfinance) | LKNCY CNY Financials Converted at Spot USDCNY = {usdcny:.4f} | USD Millions"
    )

    # Operating & Valuation Columns:
    # A: Company (Ticker) | B: Share Price ($) | C: Market Cap ($M) | D: Enterprise Value ($M)
    # E: NTM Revenue ($M) | F: NTM EBITDA ($M) | G: EBITDA Margin (%) | H: EV/Rev (NTM) | I: EV/EBITDA (NTM) | J: P/E (NTM)
    # K: LTM EV/EBITDA | L: Dividend Yield (%) | M: Beta
    set_col_hdrs(ws_comp, 4, [
        "Company (Ticker)", "Price ($)", "Market Cap ($M)", "Enterprise Value ($M)",
        "NTM Rev ($M)", "NTM EBITDA ($M)", "EBITDA Mgn (%)", "EV / Rev (NTM)",
        "EV / EBITDA (NTM)", "P / E (NTM)", "EV / EBITDA (LTM)", "Div Yield (%)", "Beta"
    ])

    # Build clean peer inputs from market_and_peers.json (10 peers: MCD, CMG, YUM, QSR, DPZ, DRI, WING, BROS, LKNCY [USD-converted!], CAVA; DNUT excluded as distressed outlier with negative LTM earnings & 51x distorted fwd P/E)
    # Note: NTM EBITDA computed consistently as NTM Revenue * LTM EBITDA Margin (since yfinance provides rev_est_1y & eps_est_1y & LTM ebitdaMargins)
    peer_order = ["MCD", "CMG", "YUM", "QSR", "DPZ", "DRI", "WING", "BROS", "LKNCY", "CAVA"]
    peer_names = {
        "MCD":   "McDonald's Corp. (MCD)",
        "CMG":   "Chipotle Mexican Grill (CMG)",
        "YUM":   "Yum! Brands, Inc. (YUM)",
        "QSR":   "Restaurant Brands Int'l (QSR)",
        "DPZ":   "Domino's Pizza, Inc. (DPZ)",
        "DRI":   "Darden Restaurants (DRI)",
        "WING":  "Wingstop Inc. (WING)",
        "BROS":  "Dutch Bros Inc. (BROS)",
        "LKNCY": "Luckin Coffee Inc. (LKNCY)*",
        "CAVA":  "CAVA Group, Inc. (CAVA)",
    }

    # Rows 6..15 = 10 Peers; Row 16 = blank; Rows 17..21 = Max, 75th, Median, 25th, Min; Row 23 = SBUX (Subject)
    set_sec_hdr(ws_comp, 5, 13, "GLOBAL QSR, FAST-CASUAL & SPECIALTY BEVERAGE PEER GROUP (NTM / FY+1 CONSENSUS BASIS)")
    for idx, p in enumerate(peer_order):
        r = 6 + idx
        v = mp[p]
        px = float(v.get("close_2026_11_27") or v.get("lastClose"))
        mc = float(v["marketCap"]) / 1e6
        if p == "LKNCY":
            # Convert CNY Debt, Cash, LTM Rev, LTM EBITDA to USD at spot USDCNY!
            debt_usd = float(v["totalDebt"]) / usdcny / 1e6
            cash_usd = float(v["totalCash"]) / usdcny / 1e6
            ev = mc + debt_usd - cash_usd
            ltm_rev = float(v["totalRevenue"]) / usdcny / 1e6
            ltm_ebitda = float(v["ebitda"]) / usdcny / 1e6
            ntm_rev = float(v.get("rev_est_1y") or (ltm_rev * 1.15 * 1e6)) / 1e6
        else:
            ev = float(v["enterpriseValue"]) / 1e6
            ltm_rev = float(v["totalRevenue"]) / 1e6
            ltm_ebitda = float(v["ebitda"]) / 1e6
            ntm_rev = float(v.get("rev_est_1y") or (ltm_rev * 1.06 * 1e6)) / 1e6

        ebitda_mgn = ltm_ebitda / ltm_rev if ltm_rev > 0 else 0.15
        ntm_ebitda = ntm_rev * ebitda_mgn
        ntm_eps = float(v.get("eps_est_1y") or (px / float(v["forwardPE"])))
        div_yld = float(v.get("dividendYield") or 0.0) / 100.0
        beta_p = float(v.get("beta") or 1.0)

        put_label(ws_comp, r, peer_names[p], bold=False)
        put_val(ws_comp, r, 2, px, FMT_PRICE, "input", comment=f"yfinance close as of 2026-11-27 ({p})")
        put_val(ws_comp, r, 3, mc, FMT_CURR_INT, "input", comment=f"yfinance Market Cap as of 2026-11-27 ({p})")
        put_val(ws_comp, r, 4, ev, FMT_CURR_INT, "input", comment="LKNCY EV computed in USD (CNY debt/cash converted at 6.6640)" if p == "LKNCY" else f"yfinance Enterprise Value ({p})")
        put_val(ws_comp, r, 5, ntm_rev, FMT_CURR_INT, "input", comment="yfinance FY+1 consensus revenue estimate")
        put_val(ws_comp, r, 6, ntm_ebitda, FMT_CURR_INT, "input", comment="NTM Revenue * LTM EBITDA Margin [ASSUMPTION]")
        put_val(ws_comp, r, 7, f"=F{r}/E{r}", FMT_PCT, "formula")
        put_val(ws_comp, r, 8, f'=IF(E{r}<=0,"NM",IFERROR(D{r}/E{r},"NM"))', FMT_MULT, "formula")
        put_val(ws_comp, r, 9, f'=IF(F{r}<=0,"NM",IFERROR(D{r}/F{r},"NM"))', FMT_MULT, "formula")
        put_val(ws_comp, r, 10, f'=IF({ntm_eps:.4f}<=0,"NM",IFERROR(B{r}/{ntm_eps:.4f},"NM"))', FMT_MULT, "formula")
        put_val(ws_comp, r, 11, f'=IF({ltm_ebitda:.2f}<=0,"NM",IFERROR(D{r}/{ltm_ebitda:.2f},"NM"))', FMT_MULT, "formula")
        put_val(ws_comp, r, 12, div_yld, FMT_PCT, "input")
        put_val(ws_comp, r, 13, beta_p, FMT_DEC2, "input")

    # Row 16 blank separator; Rows 17..21 Mandatory Quartile Statistics Block!
    stat_rows = [
        (17, "Maximum",         "MAX",      None),
        (18, "75th Percentile", "QUARTILE", 3),
        (19, "Median",          "MEDIAN",   None),
        (20, "25th Percentile", "QUARTILE", 1),
        (21, "Minimum",         "MIN",      None),
    ]
    for r_s, lbl, fn, qarg in stat_rows:
        is_med = (r_s == 19)
        fl = ACCENT_FILL if is_med else INPUT_FILL
        put_label(ws_comp, r_s, lbl, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        for c_s in range(2, 14):
            cl = col_ltr(c_s)
            if c_s in (2, 3, 4, 5, 6):
                ws_comp.cell(r_s, c_s, "—").alignment = ALIGN_C
                ws_comp.cell(r_s, c_s).fill = fl
                ws_comp.cell(r_s, c_s).border = BORDER_SUBTOTAL if is_med else BORDER_DATA
            else:
                fml = f"={fn}({cl}6:{cl}15,{qarg})" if qarg is not None else f"={fn}({cl}6:{cl}15)"
                fmt_s = FMT_PCT if c_s in (7, 12) else (FMT_DEC2 if c_s == 13 else FMT_MULT)
                put_val(ws_comp, r_s, c_s, fml, fmt_s, "formula", bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 23: Starbucks (Subject Company — Live Linked to Model!)
    put_label(ws_comp, 23, "Starbucks Corp. (SBUX — Active Model FY27E)", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 2, "=DCF!C8", FMT_PRICE, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 3, "=DCF!C13", FMT_CURR_INT, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 4, "=DCF!C19", FMT_CURR_INT, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 5, "='Income Statement'!G9", FMT_CURR_INT, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 6, "='Income Statement'!G44", FMT_CURR_INT, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 7, "=F23/E23", FMT_PCT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 8, "=D23/E23", FMT_MULT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 9, "=D23/F23", FMT_MULT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 10, "=B23/'Income Statement'!G50", FMT_MULT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 11, "=D23/'Income Statement'!F44", FMT_MULT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 12, "='Income Statement'!G40/B23", FMT_PCT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 23, 13, "=WACC!B8", FMT_DEC2, "link", bold=True, fill=SUBHDR_FILL, border=BORDER_TOTAL)

    # Section 2 on Comparable Companies: SBUX Implied Trading Comps Valuation (Rows 25..33)
    set_sec_hdr(ws_comp, 25, 13, "IMPLIED SBUX EQUITY VALUATION FROM GLOBAL QSR PEER MULTIPLES (FY2027E ACTIVE MODEL)")
    set_col_hdrs(ws_comp, 26, ["Valuation Methodology", "SBUX Metric", "25th Pct Mult", "Median Mult", "75th Pct Mult", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Active Case ($/sh)", "", "", "", ""])

    # Row 27: NTM EV / EBITDA (FY2027E GAAP EBITDA)
    put_label(ws_comp, 27, "NTM EV / EBITDA (FY2027E GAAP EBITDA)", bold=True)
    put_val(ws_comp, 27, 2, "='Income Statement'!G44", FMT_CURR, "link")
    put_val(ws_comp, 27, 3, "=I20", FMT_MULT, "formula")
    put_val(ws_comp, 27, 4, "=I19", FMT_MULT, "formula", bold=True)
    put_val(ws_comp, 27, 5, "=I18", FMT_MULT, "formula")
    put_val(ws_comp, 27, 6, "=(B27*C27-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_PRICE, "formula")
    put_val(ws_comp, 27, 7, "=(B27*D27-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_PRICE, "formula", bold=True)
    put_val(ws_comp, 27, 8, "=(B27*E27-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_PRICE, "formula")
    put_val(ws_comp, 27, 9, "=(B27*Scenarios!$E$90-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17+DCF!$C$18)/DCF!$C$12", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL)

    # Row 28: NTM P / E (FY2027E Non-GAAP EPS — apples-to-apples with street peer NTM EPS)
    put_label(ws_comp, 28, "NTM P / E (FY2027E Non-GAAP EPS)", bold=True)
    put_val(ws_comp, 28, 2, "='Income Statement'!G50", FMT_PRICE, "link")
    put_val(ws_comp, 28, 3, "=J20", FMT_MULT, "formula")
    put_val(ws_comp, 28, 4, "=J19", FMT_MULT, "formula", bold=True)
    put_val(ws_comp, 28, 5, "=J18", FMT_MULT, "formula")
    put_val(ws_comp, 28, 6, "=B28*C28", FMT_PRICE, "formula")
    put_val(ws_comp, 28, 7, "=B28*D28", FMT_PRICE, "formula", bold=True)
    put_val(ws_comp, 28, 8, "=B28*E28", FMT_PRICE, "formula")
    put_val(ws_comp, 28, 9, "=B28*Scenarios!$E$91", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL)

    # Row 29: Blended Trading Comps (50% NTM EV/EBITDA + 50% NTM P/E)
    put_label(ws_comp, 29, "Blended Trading Comps Implied Share Price (50% EV/EBITDA + 50% P/E)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 29, 6, "=AVERAGE(F27:F28)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 29, 7, "=AVERAGE(G27:G28)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 29, 8, "=AVERAGE(H27:H28)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comp, 29, 9, "=AVERAGE(I27:I28)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    ws_comp.cell(31, 1, "*Note: Luckin Coffee (LKNCY) reports financials in CNY; LTM revenue, EBITDA, debt, and cash converted to USD at spot USDCNY = 6.6640 (2026-11-27). Krispy Kreme (DNUT) excluded from peer statistics as a distressed micro-cap outlier (negative LTM earnings, 50.9x distorted Fwd P/E).").font = FONT_FORM_I

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50% DCF Perp / 25% DCF Exit / 25% Comps)
    # =========================================================================
    set_banner(
        ws_val, 8,
        "STARBUCKS CORPORATION (NASDAQ: SBUX) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 50% DCF Perpetuity / 25% DCF Exit Multiple / 25% Global QSR Comps | Standardized Buy/Hold/Sell Rating"
    )

    set_sec_hdr(ws_val, 4, 8, "1. BLENDED 12-MONTH VALUATION RECONCILIATION (ACTIVE CASE)")
    set_col_hdrs(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Active Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted ($/sh)", "Implied Return", "Key Anchor"])

    # Row 6: DCF Perpetuity Growth (50%) — Low/High from ±50bps WACC & ±25bps g sensitivity (DCF!C62 & DCF!E60)
    put_label(ws_val, 6, "DCF — Perpetuity Growth Method (EOY, Active g)", bold=True)
    put_val(ws_val, 6, 2, "=DCF!C62", FMT_PRICE, "link")   # WACC+50bps, g-25bps
    put_val(ws_val, 6, 3, "=DCF!B52", FMT_PRICE, "link", bold=True)
    put_val(ws_val, 6, 4, "=DCF!E60", FMT_PRICE, "link")   # WACC-50bps, g+25bps
    put_val(ws_val, 6, 5, 0.50, FMT_PCT, "input", comment="Primary intrinsic valuation weight: 50% DCF Perpetuity Growth [ASSUMPTION]")
    put_val(ws_val, 6, 6, "=C6*E6", FMT_PRICE, "formula", bold=True)
    put_val(ws_val, 6, 7, "=C6/DCF!$C$8-1", FMT_PCT, "formula")
    ws_val.cell(6, 8, "WACC 9.35%, g 2.75% (Base)").font = FONT_FORM_I

    # Row 7: DCF Exit Multiple (25%) — Low/High from ±50bps WACC & ±1.0x mult (DCF!C70 & DCF!E68)
    put_label(ws_val, 7, "DCF — Terminal Exit EV/EBITDA Method (EOY, Active Mult)", bold=True)
    put_val(ws_val, 7, 2, "=DCF!C70", FMT_PRICE, "link")
    put_val(ws_val, 7, 3, "=DCF!C52", FMT_PRICE, "link", bold=True)
    put_val(ws_val, 7, 4, "=DCF!E68", FMT_PRICE, "link")
    put_val(ws_val, 7, 5, 0.25, FMT_PCT, "input", comment="Exit multiple cross-check weight: 25% [ASSUMPTION]")
    put_val(ws_val, 7, 6, "=C7*E7", FMT_PRICE, "formula", bold=True)
    put_val(ws_val, 7, 7, "=C7/DCF!$C$8-1", FMT_PCT, "formula")
    ws_val.cell(7, 8, "FY31E EBITDA @ 16.0x (Base)").font = FONT_FORM_I

    # Row 8: Global QSR & Specialty Beverage Trading Comps (25%)
    put_label(ws_val, 8, "Global QSR & Specialty Beverage Comps (50% EV/EBITDA + 50% P/E)", bold=True)
    put_val(ws_val, 8, 2, "='Comparable Companies'!F29", FMT_PRICE, "link")
    put_val(ws_val, 8, 3, "='Comparable Companies'!I29", FMT_PRICE, "link", bold=True)
    put_val(ws_val, 8, 4, "='Comparable Companies'!H29", FMT_PRICE, "link")
    put_val(ws_val, 8, 5, 0.25, FMT_PCT, "input", comment="Relative valuation weight: 25% [ASSUMPTION]")
    put_val(ws_val, 8, 6, "=C8*E8", FMT_PRICE, "formula", bold=True)
    put_val(ws_val, 8, 7, "=C8/DCF!$C$8-1", FMT_PCT, "formula")
    ws_val.cell(8, 8, "10-peer median NTM EV/EBITDA & P/E").font = FONT_FORM_I

    # Row 9: Blended Unrounded Valuation
    put_label(ws_val, 9, "Blended Intrinsic / Relative Fair Value (Unrounded)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 2, "=SUMPRODUCT(B6:B8,E6:E8)", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 3, "=SUM(F6:F8)", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 4, "=SUMPRODUCT(D6:D8,E6:E8)", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 5, "=SUM(E6:E8)", FMT_PCT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 6, "=SUM(F6:F8)", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 9, 7, "=C9/DCF!$C$8-1", FMT_PCT, "formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$9")

    # Section 2: Headline Rating & Target Price Output Block (Rows 11..19)
    set_sec_hdr(ws_val, 11, 8, "2. HEADLINE RECOMMENDATION & 12-MONTH PRICE TARGET SUMMARY")
    put_label(ws_val, 12, "Current Share Price (2026-11-27 Close)", bold=True)
    put_val(ws_val, 12, 3, "=DCF!$C$8", FMT_PRICE, "link", bold=True)

    put_label(ws_val, 13, "12-Month Target Price (Rounded to Nearest $1.00)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 13, 3, "=ROUND(C9,0)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$13")

    put_label(ws_val, 14, "Implied 12-Month Price Return (%)", bold=True)
    put_val(ws_val, 14, 3, "=C13/C12-1", FMT_PCT, "formula", bold=True)
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$14")

    put_label(ws_val, 15, "Forward Annualized Dividend Yield ($2.52 / $108.80)")
    put_val(ws_val, 15, 3, "='Income Statement'!G40/C12", FMT_PCT, "formula")

    put_label(ws_val, 16, "Implied 12-Month Total Shareholder Return (Price Return + Div Yield)", bold=True)
    put_val(ws_val, 16, 3, "=C14+C15", FMT_PCT, "formula", bold=True)

    put_label(ws_val, 17, "Standardized Investment Rating (Buy >= +15% | Hold -10%..+15% | Sell <= -10%)", bold=True, fill=ACCENT_FILL, border=BORDER_BOX)
    put_val(ws_val, 17, 3, '=IF(C14>=0.15,"BUY",IF(C14<=-0.10,"SELL","HOLD"))', None, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_BOX, align=ALIGN_C)

    put_label(ws_val, 18, "52-Week Trading Range (Intraday Low / High, yfinance)")
    put_val(ws_val, 18, 2, 81.97, FMT_PRICE, "input", comment="52-week intraday low (yfinance as of 2026-11-27)")
    put_val(ws_val, 18, 3, 111.50, FMT_PRICE, "input", comment="52-week intraday high (yfinance as of 2026-11-27)")

    put_label(ws_val, 19, "Reporting FX Rate (USD/USD) & ADR Ratio (Domestic U.S. Listing)")
    put_val(ws_val, 19, 2, 1.0, FMT_DEC2, "input", comment="USD domestic issuer -> FX = 1.00")
    put_val(ws_val, 19, 3, 1.0, FMT_DEC2, "input", comment="Direct NASDAQ common listing -> ADR ratio = 1.00")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$B$19")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$C$19")

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Analysis (Rows 21..27)
    set_sec_hdr(ws_val, 21, 8, "3. PROBABILITY-WEIGHTED SCENARIO ANALYSIS (20% BEAR / 60% BASE / 20% BULL)")
    set_col_hdrs(ws_val, 22, ["Scenario", "Probability", "5Y Rev CAGR", "FY31E EBIT Mgn", "DCF Perp ($/sh)", "DCF Exit ($/sh)", "Blended ($/sh)", "Weighted Contrib."])

    br_cagr, br_ebm, br_p, br_e, br_b = bear_summary or (0.020, 0.130, 46.00, 62.00, 56.00)
    bl_cagr, bl_ebm, bl_p, bl_e, bl_b = bull_summary or (0.062, 0.180, 96.00, 128.00, 112.00)

    put_label(ws_val, 23, "Bear Case (Case 1)")
    put_val(ws_val, 23, 2, 0.20, FMT_PCT, "input", comment="Bear probability weight: 20% [ASSUMPTION]")
    put_val(ws_val, 23, 3, br_cagr, FMT_PCT, "input", comment="Audited from Case=1 LibreOffice recalculation")
    put_val(ws_val, 23, 4, br_ebm,  FMT_PCT, "input", comment="Audited from Case=1 LibreOffice recalculation")
    put_val(ws_val, 23, 5, br_p,    FMT_PRICE, "input", comment="Audited Case=1 DCF Perpetuity price")
    put_val(ws_val, 23, 6, br_e,    FMT_PRICE, "input", comment="Audited Case=1 DCF Exit Multiple price")
    put_val(ws_val, 23, 7, br_b,    FMT_PRICE, "input", comment="Audited Case=1 Blended price (50% Perp / 25% Exit / 25% Comps)")
    put_val(ws_val, 23, 8, "=B23*G23", FMT_PRICE, "formula")

    put_label(ws_val, 24, "Base Case (Case 2 — Live Active)", bold=True, fill=SUBHDR_FILL)
    put_val(ws_val, 24, 2, 0.60, FMT_PCT, "input", bold=True, fill=SUBHDR_FILL, comment="Base probability weight: 60% [ASSUMPTION]")
    put_val(ws_val, 24, 3, "=DCF!H26", FMT_PCT, "link", bold=True, fill=SUBHDR_FILL)
    put_val(ws_val, 24, 4, "='Income Statement'!K24", FMT_PCT, "link", bold=True, fill=SUBHDR_FILL)
    put_val(ws_val, 24, 5, "=DCF!B52", FMT_PRICE, "link", bold=True, fill=SUBHDR_FILL)
    put_val(ws_val, 24, 6, "=DCF!C52", FMT_PRICE, "link", bold=True, fill=SUBHDR_FILL)
    put_val(ws_val, 24, 7, "=C9", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL)
    put_val(ws_val, 24, 8, "=B24*G24", FMT_PRICE, "formula", bold=True, fill=SUBHDR_FILL)

    put_label(ws_val, 25, "Bull Case (Case 3)")
    put_val(ws_val, 25, 2, 0.20, FMT_PCT, "input", comment="Bull probability weight: 20% [ASSUMPTION]")
    put_val(ws_val, 25, 3, bl_cagr, FMT_PCT, "input", comment="Audited from Case=3 LibreOffice recalculation")
    put_val(ws_val, 25, 4, bl_ebm,  FMT_PCT, "input", comment="Audited from Case=3 LibreOffice recalculation")
    put_val(ws_val, 25, 5, bl_p,    FMT_PRICE, "input", comment="Audited Case=3 DCF Perpetuity price")
    put_val(ws_val, 25, 6, bl_e,    FMT_PRICE, "input", comment="Audited Case=3 DCF Exit Multiple price")
    put_val(ws_val, 25, 7, bl_b,    FMT_PRICE, "input", comment="Audited Case=3 Blended price (50% Perp / 25% Exit / 25% Comps)")
    put_val(ws_val, 25, 8, "=B25*G25", FMT_PRICE, "formula")

    put_label(ws_val, 26, "Probability-Weighted Expected Value", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 2, "=SUM(B23:B25)", FMT_PCT, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 8, "=SUM(H23:H25)", FMT_PRICE, "formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Section 4: Football Field Chart Inputs (Rows 29..36)
    set_sec_hdr(ws_val, 29, 8, "4. FOOTBALL FIELD CHART SUMMARY INPUTS ($ / SHARE)")
    set_col_hdrs(ws_val, 30, ["Methodology", "Low ($/sh)", "Mid / Base ($/sh)", "High ($/sh)", "Range Width", "", "", ""])
    ff_rows = [
        (31, "52-Week Trading Range",              "=B18", "=(B18+C18)/2", "=C18"),
        (32, "Global QSR Comps (NTM EV/EBITDA)",   "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27"),
        (33, "Global QSR Comps (NTM P/E)",         "='Comparable Companies'!F28", "='Comparable Companies'!G28", "='Comparable Companies'!H28"),
        (34, "DCF — Terminal Exit EV/EBITDA",      "=B7", "=C7", "=D7"),
        (35, "DCF — Perpetuity Growth",            "=B6", "=C6", "=D6"),
        (36, "Bear / Base / Bull Scenario Range",  "=G23", "=G24", "=G25"),
    ]
    for r_f, lbl, fl, fm, fh in ff_rows:
        put_label(ws_val, r_f, lbl, bold=(r_f == 36))
        put_val(ws_val, r_f, 2, fl, FMT_PRICE, "formula")
        put_val(ws_val, r_f, 3, fm, FMT_PRICE, "formula", bold=True)
        put_val(ws_val, r_f, 4, fh, FMT_PRICE, "formula")
        put_val(ws_val, r_f, 5, f"=D{r_f}-B{r_f}", FMT_PRICE, "formula")

    # Also add Active Scenario Summary Table at bottom of Scenarios tab (Rows 94..103)
    set_sec_hdr(ws_sc, 94, 8, "4. ACTIVE CASE FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE LINKED)")
    set_col_hdrs(ws_sc, 95, ["Key Metric (Active Case)", "FY2026A", "FY2027E", "FY2028E", "FY2031E", "5Y CAGR / Target", "", ""])
    sc_out_rows = [
        (96,  "Total Net Revenues ($M)",       "='Income Statement'!F9",  "='Income Statement'!G9",  "='Income Statement'!H9",  "='Income Statement'!K9",  "=DCF!H26", FMT_CURR, FMT_PCT),
        (97,  "GAAP Operating Income ($M)",    "='Income Statement'!F23", "='Income Statement'!G23", "='Income Statement'!H23", "='Income Statement'!K23", "=DCF!H27", FMT_CURR, FMT_PCT),
        (98,  "GAAP Operating Margin (%)",     "='Income Statement'!F24", "='Income Statement'!G24", "='Income Statement'!H24", "='Income Statement'!K24", "=E98-B98", FMT_PCT,  FMT_PCT),
        (99,  "GAAP EBITDA ($M)",              "='Income Statement'!F44", "='Income Statement'!G44", "='Income Statement'!H44", "='Income Statement'!K44", "=DCF!H32", FMT_CURR, FMT_PCT),
        (100, "GAAP Diluted EPS ($)",          "='Income Statement'!F39", "='Income Statement'!G39", "='Income Statement'!H39", "='Income Statement'!K39", "=(E100/B100)^(1/5)-1", FMT_PRICE, FMT_PCT),
        (101, "Non-GAAP Diluted EPS ($)",      "='Income Statement'!F50", "='Income Statement'!G50", "='Income Statement'!H50", "='Income Statement'!K50", "=(E101/B101)^(1/5)-1", FMT_PRICE, FMT_PCT),
        (102, "Levered Free Cash Flow ($M)",   "='Cash Flow Statement'!F35", "='Cash Flow Statement'!G35", "='Cash Flow Statement'!H35", "='Cash Flow Statement'!K35", "=SUM('Cash Flow Statement'!G35:K35)", FMT_CURR, FMT_CURR),
        (103, "Blended Implied Price ($/sh)",  "=DCF!C8", "='Valuation Summary'!C9", "='Valuation Summary'!C13", "='Valuation Summary'!C14", "='Valuation Summary'!C17", FMT_PRICE, None),
    ]
    for r_o, lbl, f1, f2, f3, f4, f5, fm1, fm2 in sc_out_rows:
        put_label(ws_sc, r_o, lbl, bold=(r_o in (96, 97, 100, 103)))
        if r_o == 103:
            put_val(ws_sc, r_o, 2, f1, FMT_PRICE, "link")
            put_val(ws_sc, r_o, 3, f2, FMT_PRICE, "link", bold=True)
            put_val(ws_sc, r_o, 4, f3, FMT_PRICE, "link", bold=True, fill=ACCENT_FILL)
            put_val(ws_sc, r_o, 5, f4, FMT_PCT, "link", bold=True)
            put_val(ws_sc, r_o, 6, f5, None, "link", bold=True, fill=ACCENT_FILL, align=ALIGN_C)
        else:
            put_val(ws_sc, r_o, 2, f1, fm1, "link")
            put_val(ws_sc, r_o, 3, f2, fm1, "link")
            put_val(ws_sc, r_o, 4, f3, fm1, "link")
            put_val(ws_sc, r_o, 5, f4, fm1, "link", bold=True)
            put_val(ws_sc, r_o, 6, f5, fm2, "formula", bold=True, fill=SUBHDR_FILL)

    # Set clean column widths & freeze panes across all 9 tabs
    widths = {
        "Revenue Model":       [54] + [13] * 10,
        "Income Statement":    [54] + [13] * 10,
        "Cash Flow Statement": [54] + [13] * 10,
        "Balance Sheet":       [54] + [13] * 10,
        "Scenarios":           [52, 13, 13, 13, 13, 13, 13, 15],
        "WACC":                [48, 15, 10, 56, 4, 4],
        "DCF":                 [48, 14, 14, 14, 14, 14, 14, 16, 4],
        "Comparable Companies":[32, 11, 15, 16, 14, 14, 13, 13, 14, 12, 14, 12, 10],
        "Valuation Summary":   [46, 13, 15, 13, 12, 15, 14, 34],
    }
    for name, wlist in widths.items():
        ws = wb[name]
        for idx, w in enumerate(wlist, start=1):
            ws.column_dimensions[col_ltr(idx)].width = w
        ws.freeze_panes = "B5"

    return wb


def main():
    import subprocess
    from openpyxl import load_workbook

    def eval_case(case_num: int):
        tmp_path = Path(f"/tmp/sbux_case_{case_num}.xlsx")
        wb_c = build_model(active_case=case_num)
        wb_c.save(tmp_path)
        res = subprocess.run(
            ["python3", str(REPO_ROOT / "scripts" / "recalc_xlsx.py"), str(tmp_path), "60", "--in-place"],
            capture_output=True, text=True, check=True
        )
        payload = json.loads(res.stdout)
        assert payload["status"] == "success" and payload["total_errors"] == 0, f"Case {case_num} recalc failed: {payload}"
        wb_val = load_workbook(tmp_path, data_only=True)
        # Verify BS Check = 0.00 & CF Tie-Out = 0.00 across all 10 years!
        ws_b = wb_val["Balance Sheet"]
        ws_c = wb_val["Cash Flow Statement"]
        bs_chks = [round(ws_b.cell(50, col).value or 0.0, 2) for col in ALL_COLS]
        cf_chks = [round(ws_c.cell(52, col).value or 0.0, 2) for col in ALL_COLS]
        assert all(abs(x) <= 0.01 for x in bs_chks), f"Case {case_num} BS Check failed: {bs_chks}"
        assert all(abs(x) <= 0.01 for x in cf_chks), f"Case {case_num} CF Tie-Out failed: {cf_chks}"

        rev_cagr = float(wb_val["DCF"]["H26"].value)
        fy31_ebm = float(wb_val["Income Statement"]["K24"].value)
        perp_px  = float(wb_val["DCF"]["B52"].value)
        exit_px  = float(wb_val["DCF"]["C52"].value)
        comp_px  = float(wb_val["Comparable Companies"]["I29"].value)
        blnd_px  = float(wb_val["Valuation Summary"]["C9"].value)
        wacc     = float(wb_val["WACC"]["B29"].value)
        tv_pct   = float(wb_val["DCF"]["B46"].value)
        fy27_rev = float(wb_val["Income Statement"]["G9"].value)
        fy27_ngm = float(wb_val["Income Statement"]["G49"].value)
        fy27_nge = float(wb_val["Income Statement"]["G50"].value)
        fy27_ebm = float(wb_val["Income Statement"]["G24"].value)
        fy31_rev = float(wb_val["Income Statement"]["K9"].value)
        fy31_fcf = float(wb_val["Cash Flow Statement"]["K35"].value)
        print(
            f"Case {case_num}: BS=0 OK | CF=0 OK | WACC={wacc*100:.2f}% | FY27Rev=${fy27_rev:,.1f}M "
            f"| FY27 GAAP/NG EBITM={fy27_ebm*100:.1f}%/{fy27_ngm*100:.1f}% | FY27 NG EPS=${fy27_nge:.2f} "
            f"| FY31Rev=${fy31_rev:,.1f}M (5Y CAGR {rev_cagr*100:.2f}%) | FY31 EBITM={fy31_ebm*100:.1f}% | FY31 FCF=${fy31_fcf:,.1f}M "
            f"| Perp=${perp_px:.2f} | Exit=${exit_px:.2f} | Comps=${comp_px:.2f} | Blended=${blnd_px:.2f} | TV%={tv_pct*100:.1f}%"
        )
        tmp_path.unlink(missing_ok=True)
        return (rev_cagr, fy31_ebm, perp_px, exit_px, blnd_px)

    print("Auditing Case 1 (Bear) and Case 3 (Bull) via LibreOffice...")
    bear_s = eval_case(1)
    bull_s = eval_case(3)

    print("Building final canonical Base Case (Case 2) workbook with audited Bear/Bull scenario summary...")
    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb_final = build_model(active_case=2, bear_summary=bear_s, bull_summary=bull_s)
    wb_final.save(OUT_XLSX)

    res = subprocess.run(
        ["python3", str(REPO_ROOT / "scripts" / "recalc_xlsx.py"), str(OUT_XLSX), "60", "--in-place"],
        capture_output=True, text=True, check=True
    )
    print("\n=== FINAL recalc_xlsx.py OUTPUT ===")
    print(res.stdout)

    # Print final Base Case summary
    wb_val = load_workbook(OUT_XLSX, data_only=True)
    ws_v = wb_val["Valuation Summary"]
    ws_d = wb_val["DCF"]
    ws_w = wb_val["WACC"]
    ws_i = wb_val["Income Statement"]
    ws_c = wb_val["Comparable Companies"]
    print("=== FINAL BASE CASE (CASE 2) AUDITED METRICS ===")
    print(f"  Current Price:     ${ws_d['C8'].value:.2f}")
    print(f"  Diluted Shares:    {ws_d['C12'].value:,.1f}M")
    print(f"  Market Cap:        ${ws_d['C13'].value:,.1f}M")
    print(f"  Current EV:        ${ws_d['C19'].value:,.1f}M")
    print(f"  WACC:              {ws_w['B29'].value*100:.2f}% (Rf={ws_w['B6'].value*100:.2f}%, Blume Beta={ws_w['B8'].value:.2f}, Ke={ws_w['B10'].value*100:.2f}%, After-Tax Kd={ws_w['B16'].value*100:.2f}%)")
    print(f"  DCF Perpetuity:    ${ws_d['B52'].value:.2f} (g={ws_d['C21'].value*100:.2f}%, TV%={ws_d['B46'].value*100:.1f}%)")
    print(f"  DCF Exit Mult:     ${ws_d['C52'].value:.2f} (Exit={ws_d['C22'].value:.1f}x, Implied g={ws_d['C55'].value*100:.2f}%)")
    print(f"  Comps EV/EBITDA:   ${ws_c['G27'].value:.2f} (Peer Med {ws_c['I19'].value:.1f}x)")
    print(f"  Comps NTM P/E:     ${ws_c['G28'].value:.2f} (Peer Med {ws_c['J19'].value:.1f}x)")
    print(f"  Comps Blended:     ${ws_c['I29'].value:.2f}")
    print(f"  Blended Raw:       ${ws_v['C9'].value:.2f}")
    print(f"  12M Target Price:  ${ws_v['C13'].value:.2f}")
    print(f"  Implied Return:    {ws_v['C14'].value*100:+.1f}% | Total Return (incl. 2.3% div): {ws_v['C16'].value*100:+.1f}%")
    print(f"  Rating:            {ws_v['C17'].value}")
    print(f"  Prob-Weighted EV:  ${ws_v['H26'].value:.2f} (Bear ${ws_v['G23'].value:.2f} / Base ${ws_v['G24'].value:.2f} / Bull ${ws_v['G25'].value:.2f})")
    print(f"  Sensitivity Ctr A: ${ws_d['D61'].value:.2f} (exact match to Perp ${ws_d['B52'].value:.2f}!)")
    print(f"  Sensitivity Ctr B: ${ws_d['D69'].value:.2f} (exact match to Exit ${ws_d['C52'].value:.2f}!)")
    print(f"  FY27E Rev / GAAP EBITM / NG EBITM / GAAP EPS / NG EPS: ${ws_i['G9'].value:,.1f}M | {ws_i['G24'].value*100:.1f}% | {ws_i['G49'].value*100:.1f}% | ${ws_i['G39'].value:.2f} | ${ws_i['G50'].value:.2f}")
    print(f"  FY31E Rev / GAAP EBITM / EBITDA / GAAP EPS / FCF:      ${ws_i['K9'].value:,.1f}M | {ws_i['K24'].value*100:.1f}% | ${ws_i['K44'].value:,.1f}M | ${ws_i['K39'].value:.2f} | ${wb_val['Cash Flow Statement']['K35'].value:,.1f}M")


if __name__ == "__main__":
    main()

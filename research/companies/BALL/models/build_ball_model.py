#!/usr/bin/env python3
"""Build the complete 9-tab integrated financial & valuation model for Ball Corporation (NYSE: BALL).

Tabs (canonical initiating-coverage architecture):
  1. Revenue Model        (Pure-Play Continuing Ops FY2024A–FY2030E + LTM Q3 2026A; Q1 2026 segment recast)
  2. Income Statement     (Full GAAP Continuing Ops matching FY25 10-K face; Gross Profit excl. D&A; SBC expensed)
  3. Cash Flow Statement  (Full GAAP CF; Continuing Ops D&A linked to IS; Revolver Min-Cash Sweep)
  4. Balance Sheet        (Exact FY24A/FY25A/Q3 26A SEC BS + Live Roll-Forward FY26E–FY30E; Check = $0.00)
  5. Scenarios            (Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull)
  6. WACC                 (Gross-capitalization E+D+P, Blume Beta, ^TNX Rf, Ba1/BB+ Kd)
  7. DCF                  (Live-linked to 3-statements, strict EOY discounting, dual TV, dual 5x5 SUMPRODUCT grids)
  8. Comparable Companies (10 live global rigid packaging & container peers + quartile statistics)
  9. Valuation Summary    (50% DCF Perpetuity / 25% DCF Exit Multiple / 25% Trading Comps + Football Field)

Report Date: 2026-11-30 | Market Close: 2026-11-27
All figures in USD Millions except per-share data, share counts (millions), multiples, and percentages.
"""

from __future__ import annotations

import json
import subprocess
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
BALL_DIR = REPO_ROOT / "research" / "companies" / "BALL"
DATA_DIR = BALL_DIR / "data"
OUT_XLSX = BALL_DIR / "models" / "BALL_Financial_Model_2026-11-30.xlsx"

# Institutional color palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
STAT_FILL = PatternFill("solid", fgColor="F2F2F2")

F_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="1F4E79")
F_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
F_COL = Font(name="Calibri", size=10, bold=True, color="000000")
F_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
F_FORM = Font(name="Calibri", size=10, bold=False, color="000000")
F_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
F_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
F_LINK_B = Font(name="Calibri", size=10, bold=True, color="008000")
F_ITAL = Font(name="Calibri", size=9, italic=True, color="595959")
F_NOTE = Font(name="Calibri", size=9, italic=True, color="404040")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
B_SUB = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOT)
B_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_SHARES = "#,##0.00"
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_DAYS = "0.0"


def sc(ws, r, c, val=None, *, fmt=None, font=None, fill=None, align=None, border=None, comment=None):
    cell = ws.cell(row=r, column=c)
    if val is not None:
        cell.value = val
    if fmt:
        cell.number_format = fmt
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if align:
        cell.alignment = align
    elif isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("=")):
        cell.alignment = AL_RIGHT
    else:
        cell.alignment = AL_LEFT
    if border:
        cell.border = border
    if comment:
        cell.comment = Comment(comment, "Equity Research")
        cell.comment.width = 300
        cell.comment.height = 75
    return cell


def style_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    sc(ws, 1, 1, title, font=F_TITLE, fill=NAVY_FILL, align=AL_LEFT)
    ws.row_dimensions[1].height = 26
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    sc(ws, 2, 1, subtitle, font=F_SUBTITLE, fill=WHITE_FILL, align=AL_LEFT)
    ws.row_dimensions[2].height = 18
    ws.views.sheetView[0].showGridLines = True


def style_section(ws, row, max_col, label):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    for col in range(1, max_col + 1):
        sc(ws, row, col, label if col == 1 else None, font=F_SEC, fill=NAVY_FILL, align=AL_LEFT)
    ws.row_dimensions[row].height = 20


def set_defined_name(wb, name: str, attr_text: str):
    if name in wb.defined_names:
        del wb.defined_names[name]
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


def build_model(
    bear_summary=(0.0315, 0.1460, 44.32),
    bull_summary=(0.0752, 0.1770, 96.65),
    out_path: Path = OUT_XLSX,
    active_case: int = 2,
) -> None:
    mp = json.loads((DATA_DIR / "market_peers_raw.json").read_text())
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Pure-Play Post-Aerospace 8-Column Timeline (Cols C..J):
    # Col C (3): FY2024A | Col D (4): FY2025A | Col E (5): LTM Q3 26A (or Q3 2026A on BS)
    # Col F (6): FY2026E | Col G (7): FY2027E | Col H (8): FY2028E | Col I (9): FY2029E | Col J (10): FY2030E | Col K (11): Notes
    PERIODS_FLOW = ["FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    PERIODS_BS = ["FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    fcst_yrs = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    # =========================================================================
    # TAB 5: SCENARIOS (Single Workbook-Wide Case Selector + Bear/Base/Bull Drivers)
    # =========================================================================
    style_banner(
        ws_sc, 10,
        "BALL CORPORATION (NYSE: BALL) — SCENARIO CONTROL & OPERATING ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers [ASSUMPTION]"
    )
    sc(ws_sc, 4, 1, "Active Scenario Selector (Case)", font=F_BOLD, fill=TOTAL_FILL, border=B_BOX)
    sc(ws_sc, 4, 2, "1=Bear, 2=Base, 3=Bull", font=F_ITAL, fill=TOTAL_FILL, border=B_BOX, align=AL_CENTER)
    sc(ws_sc, 4, 3, active_case, fmt="0", font=F_INPUT_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX,
       comment="Single workbook-wide scenario switch (1=Bear, 2=Base, 3=Bull). Drives Revenue Model, IS, CF, BS, and DCF.")
    sc(ws_sc, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add("C4")
    set_defined_name(wb, "Case", "Scenarios!$C$4")

    driver_specs = [
        (0, "BPNCA Net Sales Growth % (Vol + Aluminum Pass-Through)", FMT_PCT,
         [0.180, -0.045, 0.012, 0.015, 0.015],
         [0.215, -0.005, 0.028, 0.028, 0.028],
         [0.235, 0.020, 0.042, 0.040, 0.038],
         "[ASSUMPTION] FY26E reflects 9M26 +23.9% actuals (higher LME/MWP aluminum pass-through + Millersburg ramp); FY27E aluminum normalization; FY28-30E 1.5-4% vol/mix."),
        (1, "BPEMEA Net Sales Growth % (Recast incl. Benepack, India, Baruth)", FMT_PCT,
         [0.145, -0.015, 0.025, 0.025, 0.025],
         [0.185, 0.028, 0.048, 0.048, 0.046],
         [0.205, 0.055, 0.068, 0.065, 0.060],
         "[ASSUMPTION] Reflects Jan 2026 Benepack Europe acquisition (80%), Q1 2026 segment recast, and Baruth, Germany + Uttar Pradesh, India greenfield ramps."),
        (2, "BPSA Net Sales Growth % (Brazil, Argentina, Paraguay, Chile)", FMT_PCT,
         [0.140, -0.025, 0.018, 0.020, 0.020],
         [0.180, 0.015, 0.040, 0.040, 0.038],
         [0.200, 0.040, 0.055, 0.055, 0.050],
         "[ASSUMPTION] Reflects 9M26 +19.6% actuals (aluminum pass-through + Brazil/Argentina recovery), normalizing to 3.8-4.0% secular can penetration in Base."),
        (3, "Other / PHC (Extruded Aerosol, Bottles & Slugs) Growth %", FMT_PCT,
         [-0.220, 0.005, 0.015, 0.015, 0.015],
         [-0.195, 0.035, 0.040, 0.040, 0.040],
         [-0.175, 0.055, 0.060, 0.055, 0.055],
         "[ASSUMPTION] FY26E step-down reflects Q1 2026 recast moving India/Saudi/Myanmar to BPEMEA + March 2025 Cups deconsolidation; ongoing PHC grows 3.5-4.0% Base."),
        (4, "Cost of Sales (excl. D&A) % of Net Sales", FMT_PCT,
         [0.826, 0.820, 0.816, 0.814, 0.812],
         [0.821, 0.811, 0.806, 0.802, 0.798],
         [0.817, 0.805, 0.798, 0.794, 0.790],
         "[ASSUMPTION] FY26E elevated (82.1% vs 80.4% FY25) purely due to higher pass-through aluminum diluting margin %; FY27-30E expands on BBS operational lean + aluminum normalization."),
        (5, "SG&A Expense % of Net Sales (incl. SBC & Factoring Cost)", FMT_PCT,
         [0.041, 0.042, 0.042, 0.042, 0.042],
         [0.039, 0.038, 0.037, 0.037, 0.036],
         [0.038, 0.036, 0.035, 0.034, 0.033],
         "[ASSUMPTION] Includes Stock-Based Compensation (strictly expensed) and AR factoring expense (~$45M/yr); modest scale leverage in Base/Bull."),
        (6, "D&A % of Net Sales", FMT_PCT,
         [0.0425, 0.0445, 0.0445, 0.0445, 0.0445],
         [0.0417, 0.0430, 0.0428, 0.0425, 0.0422],
         [0.0410, 0.0418, 0.0412, 0.0408, 0.0405],
         "[ASSUMPTION] Tracks ~$650M-$740M/yr depreciation on $6.8B PP&E base + Millersburg/Baruth/India additions + declining intangibles amortization."),
        (7, "Business Consolidation & Other Activities ($M, Expense = Positive)", FMT_CURR,
         [540.0, 55.0, 45.0, 40.0, 40.0],
         [530.0, 25.0, 20.0, 20.0, 20.0],
         [520.0, 10.0, 10.0, 10.0, 10.0],
         "[ASSUMPTION] FY26E anchored on 9M26 actual $515M (incl. $475M non-cash UK pension buyout in Q3 2026); normalizes to routine footprint optimization FY27-30E."),
        (8, "Effective Income Tax Rate %", FMT_PCT,
         [0.220, 0.235, 0.235, 0.235, 0.235],
         [0.215, 0.220, 0.220, 0.220, 0.220],
         [0.210, 0.210, 0.210, 0.210, 0.210],
         "[ASSUMPTION] Anchored to FY25 actual 21.3% and 9M26 actual 21.5% ETR across US/EMEA/South America mix."),
        (9, "Capital Expenditures % of Net Sales", FMT_PCT,
         [0.042, 0.043, 0.041, 0.040, 0.039],
         [0.040, 0.041, 0.039, 0.037, 0.035],
         [0.039, 0.040, 0.038, 0.036, 0.034],
         "[ASSUMPTION] ~$620M-$650M/yr FY26-27E for Millersburg, OR, Baruth, Germany & Uttar Pradesh, India growth lines, normalizing toward maintenance (~3.5% of sales, ~0.85x D&A)."),
        (10, "Receivables Days (DSO, Net of True-Sale Factoring)", FMT_DAYS,
         [68.0, 68.0, 68.0, 68.0, 68.0],
         [64.0, 63.0, 62.0, 62.0, 62.0],
         [62.0, 60.0, 59.0, 58.0, 58.0],
         "[ASSUMPTION] Reflects YE seasonal unwind vs Q3 peak ($3,509M) and continued ~$1.7B true-sale AR factoring utilization (FY25 YE DSO was 72.3d; improved cash conversion)."),
        (11, "Inventory Days (DIO on COGS excl. D&A)", FMT_DAYS,
         [64.0, 63.0, 62.0, 62.0, 62.0],
         [60.0, 58.0, 57.0, 56.0, 56.0],
         [58.0, 55.0, 54.0, 53.0, 53.0],
         "[ASSUMPTION] FY25 YE DIO was 69.4d (aluminum inflation); Q4 seasonal drawdown + BBS lean inventory management trims DIO toward 56d."),
        (12, "Accounts Payable Days (DPO on COGS excl. D&A)", FMT_DAYS,
         [128.0, 126.0, 125.0, 125.0, 125.0],
         [133.0, 132.0, 132.0, 132.0, 132.0],
         [136.0, 135.0, 135.0, 135.0, 135.0],
         "[ASSUMPTION] FY25 YE DPO was 153.5d (incl. $424M supplier finance); moderated conservatively to 132-133d as supplier finance trimmed to $253M in Q3 26."),
        (13, "Annual Share Repurchases ($M)", FMT_CURR,
         [450.0, 400.0, 450.0, 500.0, 550.0],
         [600.0, 800.0, 850.0, 950.0, 1050.0],
         [700.0, 1000.0, 1100.0, 1200.0, 1300.0],
         "[ASSUMPTION] FY26E ~$600M buybacks + ~$212M dividends = ~$812M total return (matching mgmt '>=$800M' Q3 26 guidance); ramps to $800M-$1,050M/yr on FCF growth."),
        (14, "Dividends Per Share ($/sh)", FMT_DEC2,
         [0.80, 0.80, 0.82, 0.84, 0.86],
         [0.80, 0.84, 0.88, 0.92, 0.96],
         [0.80, 0.86, 0.92, 0.98, 1.04],
         "[ASSUMPTION] $0.80/sh current annual run-rate ($0.20/qtr); 5% annual dividend growth in Base Case."),
        (15, "Stock-Based Compensation ($M, Strictly Expensed in SG&A)", FMT_CURR,
         [32.0, 32.0, 33.0, 34.0, 35.0],
         [32.0, 34.0, 36.0, 38.0, 40.0],
         [34.0, 36.0, 38.0, 40.0, 42.0],
         "[ASSUMPTION] FY25 actual $28M continuing ops SBC; projected at ~0.2% of revenue, strictly expensed in GAAP EBIT and DCF UFCF."),
    ]

    style_section(ws_sc, 6, 10, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR — LIVE CHOOSE FORMULAS)")
    sc(ws_sc, 7, 1, "Driver / Assumption", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_sc, 7, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    for idx, yr in enumerate(fcst_yrs):
        sc(ws_sc, 7, 3 + idx, yr, font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_sc, 7, 8, "Rationale / Source [ASSUMPTION]", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    ws_sc.merge_cells("H7:J7")

    ACTIVE_START = 8
    BEAR_START = 27
    BASE_START = 46
    BULL_START = 65

    for off, lbl, fmt, bear_v, base_v, bull_v, rat in driver_specs:
        r_act = ACTIVE_START + off
        r_bear = BEAR_START + off
        r_base = BASE_START + off
        r_bull = BULL_START + off
        unit = "%" if fmt == FMT_PCT else ("$M" if fmt == FMT_CURR else ("$/sh" if fmt == FMT_DEC2 else "Days"))
        sc(ws_sc, r_act, 1, lbl, font=F_BOLD if off in (0, 4, 9, 13) else F_FORM, border=B_DATA)
        sc(ws_sc, r_act, 2, unit, font=F_ITAL, align=AL_CENTER, border=B_DATA)
        for ci in range(5):
            cl = get_column_letter(3 + ci)
            sc(ws_sc, r_act, 3 + ci, f"=CHOOSE(INT($C$4),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})",
               fmt=fmt, font=F_FORM, border=B_DATA)
        ws_sc.merge_cells(start_row=r_act, start_column=8, end_row=r_act, end_column=10)
        sc(ws_sc, r_act, 8, rat, font=F_NOTE, align=AL_LEFT, border=B_DATA)

    for sec_title, start_row, case_idx in [
        ("CASE 1: BEAR CASE DRIVERS (Aluminum Tariff Drag / Volume Stagnation / Margin Pressure)", BEAR_START, 0),
        ("CASE 2: BASE CASE DRIVERS (Normalized Aluminum Pass-Through / +3-4% Vol / BBS Lean Margins)", BASE_START, 1),
        ("CASE 3: BULL CASE DRIVERS (Accelerated Substrate Shift / Strong EMEA & India Ramp / Margin Upside)", BULL_START, 2),
    ]:
        style_section(ws_sc, start_row - 2, 10, sec_title)
        sc(ws_sc, start_row - 1, 1, "Driver / Assumption", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
        sc(ws_sc, start_row - 1, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
        for idx, yr in enumerate(fcst_yrs):
            sc(ws_sc, start_row - 1, 3 + idx, yr, font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
        ws_sc.merge_cells(start_row=start_row - 1, start_column=8, end_row=start_row - 1, end_column=10)
        sc(ws_sc, start_row - 1, 8, "Scenario Note", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
        for off, lbl, fmt, bear_v, base_v, bull_v, rat in driver_specs:
            vals = [bear_v, base_v, bull_v][case_idx]
            r = start_row + off
            unit = "%" if fmt == FMT_PCT else ("$M" if fmt == FMT_CURR else ("$/sh" if fmt == FMT_DEC2 else "Days"))
            sc(ws_sc, r, 1, lbl, font=F_FORM, border=B_DATA)
            sc(ws_sc, r, 2, unit, font=F_ITAL, align=AL_CENTER, border=B_DATA)
            for ci, v in enumerate(vals):
                sc(ws_sc, r, 3 + ci, v, fmt=fmt, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=rat)

    style_section(ws_sc, 83, 10, "TERMINAL VALUATION PARAMETERS BY SCENARIO (LINKED TO DCF TAB)")
    sc(ws_sc, 84, 1, "Terminal Parameter", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_sc, 84, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_sc, 84, 3, "Bear (Case 1)", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_sc, 84, 4, "Base (Case 2)", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_sc, 84, 5, "Bull (Case 3)", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_sc, 84, 6, "Active Case", font=F_COL, fill=TOTAL_FILL, border=B_HDR, align=AL_CENTER)
    ws_sc.merge_cells("G84:J84")
    sc(ws_sc, 84, 7, "Methodology & Guardrail", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    sc(ws_sc, 85, 1, "Terminal Growth Rate (g)", font=F_BOLD, border=B_DATA)
    sc(ws_sc, 85, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_sc, 85, 3, 0.0200, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Bear Case terminal g = 2.00%.")
    sc(ws_sc, 85, 4, 0.0250, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Base Case terminal g = 2.50% (<= long-term nominal GDP / Rf 4.94%).")
    sc(ws_sc, 85, 5, 0.0300, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Bull Case terminal g = 3.00% (strictly <= 3.5%).")
    sc(ws_sc, 85, 6, "=CHOOSE(INT($C$4),C85,D85,E85)", fmt=FMT_PCT2, font=F_BOLD, fill=TOTAL_FILL, border=B_DATA)
    ws_sc.merge_cells("G85:J85")
    sc(ws_sc, 85, 7, "Strictly < WACC and <= 3.5% nominal GDP ceiling", font=F_NOTE, border=B_DATA)

    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$C$85")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$D$85")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$E$85")

    sc(ws_sc, 86, 1, "Terminal Exit EV / EBITDA Multiple", font=F_BOLD, border=B_DATA)
    sc(ws_sc, 86, 2, "x", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_sc, 86, 3, 9.0, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Bear exit multiple 9.0x (CCK 9.2x / rigid packaging peer median 8.6x).")
    sc(ws_sc, 86, 4, 10.0, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Base exit multiple 10.0x (premium to peer median for #1 aluminum can scale; well below BALL's current 11.6x).")
    sc(ws_sc, 86, 5, 11.0, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Bull exit multiple 11.0x (sustained 4%+ volume & ROIC expansion).")
    sc(ws_sc, 86, 6, "=CHOOSE(INT($C$4),C86,D86,E86)", fmt=FMT_MULT, font=F_BOLD, fill=TOTAL_FILL, border=B_DATA)
    ws_sc.merge_cells("G86:J86")
    sc(ws_sc, 86, 7, "Anchored to Global Rigid Packaging Comps (Median 8.6x; CCK 9.2x; AMCR 10.4x; PKG 12.5x)", font=F_NOTE, border=B_DATA)

    style_section(ws_sc, 89, 10, "ACTIVE CASE LIVE OUTPUT SNAPSHOT (UPDATES AUTOMATICALLY WITH CASE SELECTOR)")
    sc(ws_sc, 90, 1, "Metric (Active Case)", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_sc, 90, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    for idx, yr in enumerate(fcst_yrs):
        sc(ws_sc, 90, 3 + idx, yr, font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_sc, 90, 8, "FY25A-30E CAGR / Avg", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    ws_sc.merge_cells("I90:J90")
    sc(ws_sc, 90, 9, "Source Tab", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    # =========================================================================
    # TAB 1: REVENUE MODEL (Pure-Play Continuing Ops FY2024A–FY2030E + LTM Q3 2026A)
    # =========================================================================
    style_banner(
        ws_rev, 11,
        "BALL CORPORATION (NYSE: BALL) — REVENUE MODEL (PURE-PLAY CONTINUING OPERATIONS)",
        "USD Millions | Post-Feb 2024 Aerospace Sale Pure-Play Packaging (Note: FY2023A Continuing Sales were $12,062M per FY25 10-K) | Q1 2026 Segment Recast"
    )
    sc(ws_rev, 4, 1, "Line Item", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_rev, 4, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    for idx, p in enumerate(PERIODS_FLOW):
        sc(ws_rev, 4, 3 + idx, p, font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_rev, 4, 11, "Source / Filing Citation", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    style_section(ws_rev, 5, 11, "A. NET SALES BY REPORTABLE SEGMENT (ASC 280 — CONTINUING OPERATIONS)")
    # Cols C=3 (FY24A), D=4 (FY25A), E=5 (LTM Q3 26A), F..J=6..10 (FY26E..FY30E)
    seg_hist = [
        (6, "Beverage Packaging, North & Central America (BPNCA)", [5619, 6286, 7414], 8,
         "FY25 10-K Note 3; Q3 26 10-Q Note 3 (LTM = FY25 + 9M26 - 9M25); Florida Can (Feb 25) & Millersburg, OR (Q3 26)"),
        (7, "Beverage Packaging, EMEA (BPEMEA — Recast Q1 2026)", [3466, 3983, 4691], 9,
         "FY25 10-K Note 3 (FY24-25); Q1 26 recast adds India/Myanmar & Benepack (80%, Jan 26) to BPEMEA"),
        (8, "Beverage Packaging, South America (BPSA)", [1951, 2162, 2462], 10,
         "FY25 10-K Note 3; Q3 26 10-Q Note 3 (Brazil, Argentina, Paraguay, Chile)"),
        (9, "Other (Personal & Home Care Aerosol/Bottles/Slugs & Legacy)", [759, 730, 568], 11,
         "FY25 10-K Note 3; Q1 26 recast moved Bev Other to BPEMEA; Cups deconsolidated Mar 2025; Alucan added 2024"),
    ]
    for r, name, hvals, sc_row, cite in seg_hist:
        sc(ws_rev, r, 1, name, font=F_FORM, border=B_DATA)
        sc(ws_rev, r, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
        for idx, v in enumerate(hvals):
            sc(ws_rev, r, 3 + idx, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=f"Source: {cite}")
        for fi in range(5):
            col = 6 + fi
            prev_cl = "D" if fi == 0 else get_column_letter(col - 1)
            sc_cl = get_column_letter(3 + fi)
            sc(ws_rev, r, col, f"={prev_cl}{r}*(1+Scenarios!{sc_cl}{sc_row})", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        sc(ws_rev, r, 11, cite, font=F_NOTE, border=B_DATA)

    sc(ws_rev, 10, 1, "Total Consolidated Net Sales (Continuing Operations)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_rev, 10, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_rev, 10, col, f"=SUM({cl}6:{cl}9)", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_rev, 10, 11, "Reconciles 100% to FY25 10-K ($11,795M / $13,161M) & Q3 26 LTM ($15,135M)", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL)

    sc(ws_rev, 11, 1, "Consolidated Net Sales YoY Growth %", font=F_ITAL, border=B_DATA)
    sc(ws_rev, 11, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_rev, 11, 3, -0.0221, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K ($11,795M FY24 vs $12,062M FY23 = -2.2%).")
    sc(ws_rev, 11, 4, "=(D10-C10)/C10", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
    sc(ws_rev, 11, 5, "=(E10-D10)/D10", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
    sc(ws_rev, 11, 6, "=(F10-D10)/D10", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
    for col in range(7, 11):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        sc(ws_rev, 11, col, f"=({cl}10-{pcl}10)/{pcl}10", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
    sc(ws_rev, 11, 11, "FY26E +17.7% reflects ~+13.5% aluminum pass-through + ~4.2% volume/M&A", font=F_NOTE, border=B_DATA)

    style_section(ws_rev, 13, 11, "B. SEGMENT REVENUE MIX (% OF CONSOLIDATED NET SALES)")
    for idx, (r_src, lbl) in enumerate([(6, "BPNCA % of Total"), (7, "BPEMEA % of Total"), (8, "BPSA % of Total"), (9, "Other / PHC % of Total")]):
        r = 14 + idx
        sc(ws_rev, r, 1, lbl, font=F_FORM, border=B_DATA)
        sc(ws_rev, r, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
        for col in range(3, 11):
            cl = get_column_letter(col)
            sc(ws_rev, r, col, f"={cl}{r_src}/{cl}$10", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
    sc(ws_rev, 18, 1, "Total Segment Mix Check", font=F_BOLD, border=B_SUB)
    sc(ws_rev, 18, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_rev, 18, col, f"=SUM({cl}14:{cl}17)", fmt=FMT_PCT, font=F_BOLD, border=B_SUB)

    style_section(ws_rev, 20, 11, "C. NET SALES BY GEOGRAPHIC AREA (FY2025 10-K NOTE 3)")
    sc(ws_rev, 21, 1, "United States", font=F_FORM, border=B_DATA)
    sc(ws_rev, 21, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for idx, v in enumerate([5478, 6163]):
        sc(ws_rev, 21, 3 + idx, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY2025 Form 10-K Note 3, filed 2026-02-19")
    for col in range(5, 11):
        cl = get_column_letter(col)
        sc(ws_rev, 21, col, f"=ROUND({cl}6*($D$21/$D$6),0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_rev, 21, 11, "FY24-25 exact per FY25 10-K Note 3 (FY23 was $5,872M); tracks BPNCA [ASSUMPTION]", font=F_NOTE, border=B_DATA)

    sc(ws_rev, 22, 1, "Brazil", font=F_FORM, border=B_DATA)
    sc(ws_rev, 22, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for idx, v in enumerate([1418, 1494]):
        sc(ws_rev, 22, 3 + idx, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY2025 Form 10-K Note 3, filed 2026-02-19")
    for col in range(5, 11):
        cl = get_column_letter(col)
        sc(ws_rev, 22, col, f"=ROUND({cl}8*($D$22/$D$8),0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_rev, 22, 11, "FY24-25 exact per FY25 10-K Note 3 (FY23 was $1,408M); tracks BPSA (~69.1%) [ASSUMPTION]", font=F_NOTE, border=B_DATA)

    sc(ws_rev, 23, 1, "Other International (Europe, Canada, Mexico, EMEA, Rest of SA)", font=F_FORM, border=B_DATA)
    sc(ws_rev, 23, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for idx, v in enumerate([4899, 5504]):
        sc(ws_rev, 23, 3 + idx, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY2025 Form 10-K Note 3, filed 2026-02-19")
    for col in range(5, 11):
        cl = get_column_letter(col)
        sc(ws_rev, 23, col, f"={cl}10-{cl}21-{cl}22", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_rev, 23, 11, "FY24-25 exact per FY25 10-K Note 3 (FY23 was $4,782M); incl. Benepack & Baruth/India", font=F_NOTE, border=B_DATA)

    sc(ws_rev, 24, 1, "Total Geographic Net Sales", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_rev, 24, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_rev, 24, col, f"=SUM({cl}21:{cl}23)", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)

    sc(ws_rev, 25, 1, "Reconciliation Check (Segment Total - Geographic Total)", font=F_BOLD, border=B_SUB)
    sc(ws_rev, 25, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_rev, 25, col, f"={cl}10-{cl}24", fmt=FMT_DEC2, font=F_BOLD, border=B_SUB)
    sc(ws_rev, 25, 11, "MUST equal $0.00 across every historical and forecast period", font=F_NOTE, border=B_SUB)

    style_section(ws_rev, 27, 11, "D. COMPARABLE SEGMENT OPERATING EARNINGS MEMO (CODM NON-GAAP PROFITABILITY)")
    comp_seg = [
        (28, "BPNCA Comparable Operating Earnings", [747, 772, 767], [0.106, 0.114, 0.118, 0.121, 0.123]),
        (29, "BPEMEA Comparable Operating Earnings", [416, 495, 534], [0.125, 0.129, 0.132, 0.135, 0.137]),
        (30, "BPSA Comparable Operating Earnings", [296, 327, 374], [0.134, 0.140, 0.144, 0.147, 0.150]),
        (31, "Other / Undistributed Corporate (Net)", [-69, -39, -43], None),
    ]
    for idx, (r, lbl, hvals, mgns) in enumerate(comp_seg):
        sc(ws_rev, r, 1, lbl, font=F_FORM, border=B_DATA)
        sc(ws_rev, r, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
        for ci, v in enumerate(hvals):
            sc(ws_rev, r, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
               comment="Source: FY25 10-K Note 3 & Q3 26 10-Q Note 3 (Non-GAAP CODM Comparable Operating Earnings)")
        if mgns is not None:
            seg_r = 6 + idx
            for fi, mgn in enumerate(mgns):
                col = 6 + fi
                cl = get_column_letter(col)
                sc(ws_rev, r, col, f"=ROUND({cl}{seg_r}*({mgn}+CHOOSE(INT(Case),-0.006,0,0.006)),0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        else:
            for fi, v in enumerate([-68, -62, -60, -58, -56]):
                sc(ws_rev, r, 6 + fi, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Net PHC earnings less undistributed corporate overhead.")

    sc(ws_rev, 32, 1, "Total Comparable Operating Earnings (Non-GAAP)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_rev, 32, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_rev, 32, col, f"=SUM({cl}28:{cl}31)", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_rev, 32, 11, "Non-GAAP CODM measure (excl. intangible amort. & BCA); separated from GAAP EBIT", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL)

    sc(ws_rev, 33, 1, "Comparable Operating Margin %", font=F_ITAL, border=B_DATA)
    sc(ws_rev, 33, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_rev, 33, col, f"={cl}32/{cl}10", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Exact FY25 10-K Face: Gross Profit Excl. D&A -> D&A -> SG&A -> BCA -> EBIT)
    # =========================================================================
    style_banner(
        ws_is, 11,
        "BALL CORPORATION (NYSE: BALL) — CONSOLIDATED INCOME STATEMENT",
        "USD Millions, except per-share data | Pure-Play Continuing Operations FY2024A–FY2030E | Gross Profit Excl. D&A per 10-K | SBC Expensed"
    )
    sc(ws_is, 4, 1, "Line Item", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_is, 4, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    for idx, p in enumerate(PERIODS_FLOW):
        sc(ws_is, 4, 3 + idx, p, font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_is, 4, 11, "Source / Formula Notes", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    # Row 5: Net Sales (Green link from Revenue Model!Row 10)
    sc(ws_is, 5, 1, "Net Sales (Continuing Operations)", font=F_BOLD, border=B_SUB)
    sc(ws_is, 5, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 5, col, f"='Revenue Model'!{cl}10", fmt=FMT_CURR, font=F_LINK_B, border=B_SUB)
    sc(ws_is, 5, 11, "Linked to Revenue Model; matches FY25 10-K ($11,795M / $13,161M) & LTM ($15,135M)", font=F_NOTE, border=B_SUB)

    # Row 6: YoY Growth %
    sc(ws_is, 6, 1, "Net Sales YoY Growth %", font=F_ITAL, border=B_DATA)
    sc(ws_is, 6, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_is, 6, 3, "='Revenue Model'!C11", fmt=FMT_PCT, font=F_LINK, border=B_DATA)
    for col in range(4, 11):
        cl = get_column_letter(col)
        pcl = "D" if col == 6 else get_column_letter(col - 1)
        sc(ws_is, 6, col, f"=({cl}5-{pcl}5)/{pcl}5", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    # Row 7: Cost of Sales (excluding D&A)
    sc(ws_is, 7, 1, "Cost of Sales (excluding D&A)", font=F_FORM, border=B_DATA)
    sc(ws_is, 7, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([9354, 10583, 12435]):
        sc(ws_is, 7, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (LTM = 10583 + 9736 - 7884 = 12435)")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + fi)
        sc(ws_is, 7, col, f"=ROUND({cl}5*Scenarios!{sc_cl}12,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_is, 7, 11, "Includes aluminum metal pass-through (~60-65% of COGS); driven by Scenarios!Row 12", font=F_NOTE, border=B_DATA)

    # Row 8: Gross Profit (excl. D&A — Exact 10-K / XBRL Basis: Net Sales - Cost of Sales excl. D&A!)
    sc(ws_is, 8, 1, "Gross Profit (excluding D&A)", font=F_BOLD, border=B_SUB)
    sc(ws_is, 8, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 8, col, f"={cl}5-{cl}7", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)
    sc(ws_is, 8, 11, "Exact 10-K / SEC XBRL Gross Profit ($2,441M FY24 / $2,578M FY25 / $2,700M LTM)", font=F_NOTE, border=B_SUB)

    # Row 9: Gross Margin % (excl. D&A — Conversion Margin Proxy)
    sc(ws_is, 9, 1, "Gross Margin % (excl. D&A)", font=F_ITAL, border=B_DATA)
    sc(ws_is, 9, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 9, col, f"={cl}8/{cl}5", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    # Row 10: Depreciation & Amortization
    sc(ws_is, 10, 1, "Depreciation and Amortization", font=F_FORM, border=B_DATA)
    sc(ws_is, 10, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([611, 622, 646]):
        sc(ws_is, 10, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (Continuing Ops D&A: $611M FY24, $622M FY25, $646M LTM)")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + fi)
        sc(ws_is, 10, col, f"=ROUND({cl}5*Scenarios!{sc_cl}14,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_is, 10, 11, "Continuing ops D&A (PP&E depr. + acquired intangibles amort.); driven by Scenarios!Row 14", font=F_NOTE, border=B_DATA)

    # Row 11: Memo Gross Margin % (incl. D&A)
    sc(ws_is, 11, 1, "Memo: Gross Margin % (inclusive of D&A)", font=F_ITAL, border=B_DATA)
    sc(ws_is, 11, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 11, col, f"=({cl}8-{cl}10)/{cl}5", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    # Row 12: SG&A (incl. SBC & AR Factoring Expense)
    sc(ws_is, 12, 1, "Selling, General and Administrative (incl. SBC & Factoring)", font=F_FORM, border=B_DATA)
    sc(ws_is, 12, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([647, 566, 604]):
        sc(ws_is, 12, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (LTM = 566 + 454 - 416 = 604). SBC strictly expensed inside SG&A.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + fi)
        sc(ws_is, 12, col, f"=ROUND({cl}5*Scenarios!{sc_cl}13,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_is, 12, 11, "SBC strictly expensed (zero add-back); includes ~$45M/yr AR factoring fees (Note 8)", font=F_NOTE, border=B_DATA)

    # Row 13: Business Consolidation & Other Activities (Expense = positive, Income = negative)
    sc(ws_is, 13, 1, "Business Consolidation & Other Activities (Exp. / (Inc.))", font=F_FORM, border=B_DATA)
    sc(ws_is, 13, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([420, -41, 527]):
        sc(ws_is, 13, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K Note 6 & Q3 26 10-Q Note 6. FY25 -$41M gain (Saudi sale); LTM $527M incl. $475M Q3 26 non-cash UK pension buyout.")
    for fi in range(5):
        sc_cl = get_column_letter(3 + fi)
        sc(ws_is, 13, 6 + fi, f"=Scenarios!{sc_cl}15", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
    sc(ws_is, 13, 11, "FY26E $530M includes $475M non-cash Q3 26 UK pension buyout; normalizes to $20-25M/yr", font=F_NOTE, border=B_DATA)

    # Row 14: Operating Income (GAAP EBIT)
    sc(ws_is, 14, 1, "Operating Income (GAAP EBIT)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_is, 14, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 14, col, f"={cl}8-{cl}10-{cl}12-{cl}13", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_is, 14, 11, "GAAP Operating Income = Gross Profit (ex D&A) - D&A - SG&A - BCA (SBC expensed)", font=F_NOTE, fill=TOTAL_FILL, border=B_SUB)

    # Row 15: GAAP EBIT Margin %
    sc(ws_is, 15, 1, "GAAP Operating Margin (EBIT %)", font=F_ITAL, border=B_DATA)
    sc(ws_is, 15, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 15, col, f"={cl}14/{cl}5", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    # Row 16: Interest Income
    sc(ws_is, 16, 1, "Interest Income", font=F_FORM, border=B_DATA)
    sc(ws_is, 16, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([68, 30, 37]):
        sc(ws_is, 16, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (LTM = 30 + 27 - 20 = 37)")
    for fi in range(5):
        col = 6 + fi
        prev_bs_cl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_is, 16, col, f"=ROUND('Balance Sheet'!{prev_bs_cl}6*0.030,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_is, 16, 11, "3.0% yield on beginning-of-period Cash balance (non-circular) [ASSUMPTION]", font=F_NOTE, border=B_DATA)

    # Row 17: Interest Expense
    sc(ws_is, 17, 1, "Interest Expense", font=F_FORM, border=B_DATA)
    sc(ws_is, 17, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([293, 314, 310]):
        sc(ws_is, 17, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (LTM = 314 + 232 - 236 = 310). Avg rate ~4.1-4.3%.")
    eff_kd_path = [0.0435, 0.0455, 0.0470, 0.0480, 0.0490]
    for fi, rate in enumerate(eff_kd_path):
        col = 6 + fi
        prev_bs_cl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_is, 17, col, f"=ROUND(('Balance Sheet'!{prev_bs_cl}19+'Balance Sheet'!{prev_bs_cl}25)*{rate},0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_is, 17, 11, "4.35%-4.90% effective rate on beginning Gross Debt (reflects Mar 2027 1.5% EUR refi) [ASSUMPTION]", font=F_NOTE, border=B_DATA)

    # Row 18: Debt Refinancing & Other Costs
    sc(ws_is, 18, 1, "Debt Refinancing and Other Costs", font=F_FORM, border=B_DATA)
    sc(ws_is, 18, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([3, 19, 19]):
        sc(ws_is, 18, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K ($19M in FY25 from Nov 2025 credit facility refi) & Q3 26 10-Q ($0 in 9M26)")
    for fi in range(5):
        sc(ws_is, 18, 6 + fi, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] $0 non-recurring debt extinguishment costs projected.")

    # Row 19: Earnings Before Taxes (EBT)
    sc(ws_is, 19, 1, "Earnings Before Taxes (EBT)", font=F_BOLD, border=B_SUB)
    sc(ws_is, 19, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 19, col, f"={cl}14+{cl}16-{cl}17-{cl}18", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)
    sc(ws_is, 19, 11, "Matches FY25 10-K EBT exactly ($535M / $1,128M) & LTM ($631M)", font=F_NOTE, border=B_SUB)

    # Row 20: Income Tax Provision / (Benefit)
    sc(ws_is, 20, 1, "Income Tax Provision / (Benefit)", font=F_FORM, border=B_DATA)
    sc(ws_is, 20, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([133, 240, 134]):
        sc(ws_is, 20, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (LTM = 240 + 84 - 190 = 134)")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + fi)
        sc(ws_is, 20, col, f"=ROUND(MAX(0,{cl}19)*Scenarios!{sc_cl}16,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_is, 20, 11, "Driven by Scenarios!Row 16 ETR (21.5%-22.0% Base vs 21.3% FY25 actual)", font=F_NOTE, border=B_DATA)

    # Row 21: Effective Tax Rate %
    sc(ws_is, 21, 1, "Effective Tax Rate %", font=F_ITAL, border=B_DATA)
    sc(ws_is, 21, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 21, col, f"=IF({cl}19<=0,0,{cl}20/{cl}19)", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    # Row 22: Equity in Results of Affiliates, Net of Tax
    sc(ws_is, 22, 1, "Equity in Results of Affiliates, Net of Tax", font=F_FORM, border=B_DATA)
    sc(ws_is, 22, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([28, 27, 34]):
        sc(ws_is, 22, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (Guatemala, Panama, Vietnam, Oasis Cups JV, Saudi 10%)")
    for fi, v in enumerate([35, 36, 38, 40, 42]):
        sc(ws_is, 22, 6 + fi, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Steady JV affiliate earnings.")

    # Row 23: Earnings from Continuing Operations
    sc(ws_is, 23, 1, "Earnings from Continuing Operations", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_is, 23, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 23, col, f"={cl}19-{cl}20+{cl}22", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_is, 23, 11, "Matches FY25 10-K exactly ($430M / $915M) & LTM ($531M)", font=F_NOTE, fill=TOTAL_FILL, border=B_SUB)

    # Row 24: Discontinued Operations, Net of Tax (Ball Aerospace)
    sc(ws_is, 24, 1, "Discontinued Operations, Net of Tax (Ball Aerospace)", font=F_FORM, border=B_DATA)
    sc(ws_is, 24, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([3584, 0, 0]):
        sc(ws_is, 24, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K. FY24 includes $3,584M after-tax gain on $5.6B sale of Ball Aerospace to BAE Systems (Feb 16, 2024).")
    for fi in range(5):
        sc(ws_is, 24, 6 + fi, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    # Row 25: Net Earnings (Total GAAP)
    sc(ws_is, 25, 1, "Net Earnings (Total GAAP)", font=F_BOLD, border=B_SUB)
    sc(ws_is, 25, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 25, col, f"={cl}23+{cl}24", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)
    sc(ws_is, 25, 11, "Matches XBRL ProfitLoss exactly ($4,014M FY24 / $915M FY25)", font=F_NOTE, border=B_SUB)

    # Row 26: Less: Noncontrolling Interests
    sc(ws_is, 26, 1, "Less: Net Earnings Attributable to Noncontrolling Interests", font=F_FORM, border=B_DATA)
    sc(ws_is, 26, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([6, 3, 2]):
        sc(ws_is, 26, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (ORG 20% NCI in Benepack Europe from Jan 2026).")
    for fi, v in enumerate([4, 6, 7, 8, 9]):
        sc(ws_is, 26, 6 + fi, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] ORG 20% NCI share.")

    # Row 27: Net Earnings Attributable to Ball Corporation
    sc(ws_is, 27, 1, "Net Earnings Attributable to Ball Corporation", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_is, 27, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 27, col, f"={cl}25-{cl}26", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_is, 27, 11, "Matches FY25 10-K ($4,008M / $912M) & LTM ($529M)", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL)

    # Row 28: Net Margin % (Continuing Operations)
    sc(ws_is, 28, 1, "Net Margin % (Continuing Operations)", font=F_ITAL, border=B_DATA)
    sc(ws_is, 28, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 28, col, f"=({cl}23-{cl}26)/{cl}5", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    style_section(ws_is, 30, 11, "PER-SHARE DATA & DILUTED SHARE COUNT (BUYBACK FLYWHEEL)")
    # Row 31: Weighted-Average Basic Shares
    sc(ws_is, 31, 1, "Weighted-Average Basic Shares Outstanding", font=F_FORM, border=B_DATA)
    sc(ws_is, 31, 2, "M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([305.46, 274.26, 265.12]):
        sc(ws_is, 31, 3 + ci, v, fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (9M26 avg 265.12M; Oct 30, 2026 spot basic = 260.29M).")
    sc(ws_is, 31, 6, "=ROUND(265.12-(Scenarios!C21-272)/(67.05*2),2)", fmt=FMT_SHARES, font=F_FORM, border=B_DATA)
    buyback_px_assump = [67.05, 70.00, 74.00, 78.00, 82.00]
    for fi in range(1, 5):
        col = 6 + fi
        pcl = get_column_letter(col - 1)
        sc_cl = get_column_letter(3 + fi)
        sc(ws_is, 31, col, f"=ROUND({pcl}31-(Scenarios!{sc_cl}21/{buyback_px_assump[fi]})+0.8,2)", fmt=FMT_SHARES, font=F_FORM, border=B_DATA)
    sc(ws_is, 31, 11, "Net of share repurchases (Scenarios!Row 21) + ~0.8M/yr RSU/option issuance [ASSUMPTION]", font=F_NOTE, border=B_DATA)

    # Row 32: Weighted-Average Diluted Shares
    sc(ws_is, 32, 1, "Weighted-Average Diluted Shares Outstanding", font=F_BOLD, border=B_DATA)
    sc(ws_is, 32, 2, "M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([308.21, 275.97, 266.60]):
        sc(ws_is, 32, 3 + ci, v, fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (9M26 diluted avg 266.60M).")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc(ws_is, 32, col, f"={cl}31+2.04", fmt=FMT_SHARES, font=F_FORM, border=B_DATA)
    sc(ws_is, 32, 11, "Basic + 2.04M TSM dilution (1.11M RSUs + 0.93M ITM options per FY25 10-K Note 19)", font=F_NOTE, border=B_DATA)

    # Row 33: Diluted EPS — Continuing Operations
    sc(ws_is, 33, 1, "Diluted EPS — Continuing Operations (GAAP)", font=F_BOLD, border=B_SUB)
    sc(ws_is, 33, 2, "$/sh", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 33, col, f"=({cl}23-{cl}26)/{cl}32", fmt=FMT_DEC2, font=F_BOLD, border=B_SUB)
    sc(ws_is, 33, 11, "Matches 10-K ($1.37 FY24 / $3.30 FY25); FY26E reflects -$1.41/sh non-cash UK pension buyout", font=F_NOTE, border=B_SUB)

    # Row 34: Diluted EPS — Total GAAP
    sc(ws_is, 34, 1, "Diluted EPS — Total GAAP (incl. Discontinued Ops)", font=F_FORM, border=B_DATA)
    sc(ws_is, 34, 2, "$/sh", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 34, col, f"={cl}27/{cl}32", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    sc(ws_is, 34, 11, "Matches XBRL EarningsPerShareDiluted ($13.00 FY24 / $3.30 FY25)", font=F_NOTE, border=B_DATA)

    # Row 35: Comparable Diluted EPS (Non-GAAP Memo)
    sc(ws_is, 35, 1, "Comparable Diluted EPS (Non-GAAP Memo — Excl. BCA & Acq. Intang. Amort.)", font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_is, 35, 2, "$/sh", font=F_ITAL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUB)
    for ci, v in enumerate([3.17, 3.57, 3.81]):
        sc(ws_is, 35, 3 + ci, v, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, border=B_SUB,
           comment="Source: Ball FY25 & Q3 26 Form 8-K Earnings Releases (Non-GAAP Comparable Diluted EPS). Separated from GAAP.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc(ws_is, 35, col, f"=({cl}23-{cl}26+({cl}13+85)*(1-{cl}21))/{cl}32", fmt=FMT_DEC2, font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_is, 35, 11, "FY26E ~$4.09 (+14.5% vs $3.57 FY25 — aligns with mgmt '10-plus %' guidance) [ASSUMPTION]", font=F_NOTE, fill=SUBHDR_FILL, border=B_SUB)

    # Row 36: Common Dividends Per Share
    sc(ws_is, 36, 1, "Common Dividends Per Share", font=F_FORM, border=B_DATA)
    sc(ws_is, 36, 2, "$/sh", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([0.80, 0.80, 0.80]):
        sc(ws_is, 36, 3 + ci, v, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q ($0.20/qtr = $0.80/yr).")
    for fi in range(5):
        sc_cl = get_column_letter(3 + fi)
        sc(ws_is, 36, 6 + fi, f"=Scenarios!{sc_cl}22", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)

    # Memo Profitability Section (Rows 38-44)
    style_section(ws_is, 38, 11, "EBITDA & NON-GAAP RECONCILIATION MEMO (GAAP VS. EX-BCA — SBC STRICTLY EXPENSED)")
    sc(ws_is, 39, 1, "GAAP EBITDA (GAAP Operating Income + D&A)", font=F_BOLD, border=B_DATA)
    sc(ws_is, 39, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 39, col, f"={cl}14+{cl}10", fmt=FMT_CURR, font=F_BOLD, border=B_DATA)
    sc(ws_is, 39, 11, "Strictly includes BCA charges and SBC expense (zero add-backs)", font=F_NOTE, border=B_DATA)

    sc(ws_is, 40, 1, "GAAP EBITDA Margin %", font=F_ITAL, border=B_DATA)
    sc(ws_is, 40, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 40, col, f"={cl}39/{cl}5", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    sc(ws_is, 41, 1, "Adjusted Operating Income (Ex-Business Consolidation, SBC Expensed)", font=F_FORM, border=B_DATA)
    sc(ws_is, 41, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 41, col, f"={cl}14+{cl}13", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_is, 41, 11, "Matches yfinance LTM Operating Income ($1,450M, 9.58% margin) exactly", font=F_NOTE, border=B_DATA)

    sc(ws_is, 42, 1, "Adjusted EBITDA (Ex-Business Consolidation, SBC Expensed)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_is, 42, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 42, col, f"={cl}41+{cl}10", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_is, 42, 11, "Matches yfinance LTM EBITDA ($2,096M, 13.85%) exactly; SBC NOT added back", font=F_NOTE, fill=TOTAL_FILL, border=B_SUB)

    sc(ws_is, 43, 1, "Adjusted EBITDA Margin % (Ex-BCA)", font=F_ITAL, border=B_DATA)
    sc(ws_is, 43, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_is, 43, col, f"={cl}42/{cl}5", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    sc(ws_is, 44, 1, "Memo: Stock-Based Compensation (Expensed in SG&A, Not Added Back)", font=F_ITAL, border=B_DATA)
    sc(ws_is, 44, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([56, 28, 30]):
        sc(ws_is, 44, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K Note 19 continuing ops SBC ($56M FY24 / $28M FY25).")
    for fi in range(5):
        sc_cl = get_column_letter(3 + fi)
        sc(ws_is, 44, 6 + fi, f"=Scenarios!{sc_cl}23", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Exact FY24A/FY25A/Q3 26A SEC BS + Live Roll-Forward FY26E–FY30E)
    # =========================================================================
    style_banner(
        ws_bs, 11,
        "BALL CORPORATION (NYSE: BALL) — CONSOLIDATED BALANCE SHEET",
        "USD Millions | Exact FY2024A–Q3 2026A SEC Filings (Post-Aerospace Pure-Play) + Integrated Live Roll-Forward (Balance Check = $0.00)"
    )
    sc(ws_bs, 4, 1, "Line Item", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_bs, 4, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    for idx, p in enumerate(PERIODS_BS):
        sc(ws_bs, 4, 3 + idx, p, font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_bs, 4, 11, "Source / Roll-Forward Logic", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    style_section(ws_bs, 5, 11, "ASSETS")
    sc(ws_bs, 6, 1, "Cash and Cash Equivalents", font=F_BOLD, border=B_DATA)
    sc(ws_bs, 6, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([885, 1212, 410]):
        sc(ws_bs, 6, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q Balance Sheets (excl. $11M restricted cash in Other Assets).")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}27", fmt=FMT_CURR, font=F_LINK_B, border=B_DATA)
    sc(ws_bs, 6, 11, "Links live to CF Ending Cash; Revolver sweep keeps Cash in $550M-$950M band", font=F_NOTE, border=B_DATA)

    sc(ws_bs, 7, 1, "Receivables, Net (Net of ~$1.27B Off-B/S Factored AR)", font=F_FORM, border=B_DATA)
    sc(ws_bs, 7, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([2166, 2606, 3509]):
        sc(ws_bs, 7, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q Note 8 ($2,990M trade + $519M other). Q3 peak seasonal + aluminum inflation; unwinds in Q4.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + fi)
        sc(ws_bs, 7, col, f"=ROUND('Income Statement'!{cl}5*Scenarios!{sc_cl}18/365,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_bs, 7, 11, "Driven by Scenarios DSO (64d -> 62d YE); $1.71B true-sale AR factoring facility (Note 8)", font=F_NOTE, border=B_DATA)

    sc(ws_bs, 8, 1, "Inventories, Net", font=F_FORM, border=B_DATA)
    sc(ws_bs, 8, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([1477, 2013, 2645]):
        sc(ws_bs, 8, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q Note 9. Q3 26 elevated by higher aluminum sheet cost.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + fi)
        sc(ws_bs, 8, col, f"=ROUND('Income Statement'!{cl}7*Scenarios!{sc_cl}19/365,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_bs, 8, 11, "Driven by Scenarios DIO on COGS excl. D&A (60d -> 56d YE)", font=F_NOTE, border=B_DATA)

    sc(ws_bs, 9, 1, "Other Current Assets", font=F_FORM, border=B_DATA)
    sc(ws_bs, 9, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([169, 265, 290]):
        sc(ws_bs, 9, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc(ws_bs, 9, col, f"=ROUND('Income Statement'!{cl}5*0.019,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 10, 1, "Current Assets Held for Sale", font=F_FORM, border=B_DATA)
    sc(ws_bs, 10, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([144, 17, 16]):
        sc(ws_bs, 10, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (FY24 Aluminum Cups HFS; FY25/Q3 26 minor idle assets).")
    for fi in range(5):
        sc(ws_bs, 10, 6 + fi, 16, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    sc(ws_bs, 11, 1, "Total Current Assets", font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_bs, 11, 2, "$M", font=F_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", fmt=FMT_CURR, font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)

    sc(ws_bs, 12, 1, "Property, Plant and Equipment, Net", font=F_FORM, border=B_DATA)
    sc(ws_bs, 12, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([6173, 6656, 6786]):
        sc(ws_bs, 12, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    intang_amort = [130, 115, 105, 95, 85]
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        acq_add = "+'Cash Flow Statement'!F17*-1" if fi == 0 else ""
        sc(ws_bs, 12, col, f"={pcl}12-'Cash Flow Statement'!{cl}16-('Income Statement'!{cl}10-{intang_amort[fi]}){acq_add}", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_bs, 12, 11, "Prior PP&E + CapEx - PP&E Depr. (Total D&A less Intang. Amort.) + FY26E Benepack M&A", font=F_NOTE, border=B_DATA)

    sc(ws_bs, 13, 1, "Goodwill", font=F_FORM, border=B_DATA)
    sc(ws_bs, 13, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([4172, 4379, 4380]):
        sc(ws_bs, 13, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 13, col, f"={pcl}13", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 14, 1, "Intangible Assets, Net", font=F_FORM, border=B_DATA)
    sc(ws_bs, 14, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([1080, 982, 869]):
        sc(ws_bs, 14, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K Note 12 & Q3 26 10-Q Note 12.")
    for fi in range(5):
        col = 6 + fi
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 14, col, f"=MAX(0,{pcl}14-{intang_amort[fi]})", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 15, 1, "Other Noncurrent Assets (incl. $262M Equity Affiliates & ROU)", font=F_FORM, border=B_DATA)
    sc(ws_bs, 15, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([1362, 1394, 1348]):
        sc(ws_bs, 15, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K Note 13 & Q3 26 10-Q Note 13 ($262M equity method affiliates, $343M ROU leases).")
    for fi in range(5):
        col = 6 + fi
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 15, col, f"={pcl}15", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_bs, 15, 11, "Includes $262M Investments in Affiliates (Q3 26 Note 13, credited in DCF Equity Bridge)", font=F_NOTE, border=B_DATA)

    # Row 16 blank separator for symmetry -> Total Assets Row 17
    sc(ws_bs, 16, 1, "Total Noncurrent Assets", font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_bs, 16, 2, "$M", font=F_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 16, col, f"=SUM({cl}12:{cl}15)", fmt=FMT_CURR, font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)

    sc(ws_bs, 17, 1, "TOTAL ASSETS", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_bs, 17, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 17, col, f"={cl}11+{cl}16", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_bs, 17, 11, "Exact SEC match: $17,628M (FY24), $19,524M (FY25), $20,253M (Q3 26)", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL)

    style_section(ws_bs, 18, 11, "LIABILITIES & SHAREHOLDERS' EQUITY")
    sc(ws_bs, 19, 1, "Short-Term Debt and Current Portion of Long-Term Debt", font=F_FORM, border=B_DATA)
    sc(ws_bs, 19, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([361, 21, 895]):
        sc(ws_bs, 19, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q Note 15 ($653M current LT debt incl. Mar 2027 1.5% EUR notes + $242M ST uncommitted).")
    for fi, v in enumerate([650, 150, 1000, 500, 500]):
        sc(ws_bs, 19, 6 + fi, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Upcoming 12M maturities.")

    sc(ws_bs, 20, 1, "Accounts Payable (incl. $253M Supplier Finance Program)", font=F_FORM, border=B_DATA)
    sc(ws_bs, 20, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([3418, 4452, 4686]):
        sc(ws_bs, 20, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q Note 7 ($253M supplier finance confirmed at Q3 26 vs $424M at YE 25).")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + fi)
        sc(ws_bs, 20, col, f"=ROUND('Income Statement'!{cl}7*Scenarios!{sc_cl}20/365,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_bs, 20, 11, "Driven by Scenarios DPO (133d -> 132d Base); moderated from 153.5d FY25 YE", font=F_NOTE, border=B_DATA)

    sc(ws_bs, 21, 1, "Accrued Employee Costs", font=F_FORM, border=B_DATA)
    sc(ws_bs, 21, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([303, 303, 254]):
        sc(ws_bs, 21, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc(ws_bs, 21, col, f"=ROUND('Income Statement'!{cl}5*0.020,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 22, 1, "Other Current Liabilities", font=F_FORM, border=B_DATA)
    sc(ws_bs, 22, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([725, 711, 748]):
        sc(ws_bs, 22, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc(ws_bs, 22, col, f"=ROUND('Income Statement'!{cl}5*0.048,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 23, 1, "Current Liabilities Held for Sale", font=F_FORM, border=B_DATA)
    sc(ws_bs, 23, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([40, 0, 0]):
        sc(ws_bs, 23, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K (Aluminum Cups HFS FY24; $0 FY25+).")
    for fi in range(5):
        sc(ws_bs, 23, 6 + fi, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    sc(ws_bs, 24, 1, "Total Current Liabilities", font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_bs, 24, 2, "$M", font=F_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 24, col, f"=SUM({cl}19:{cl}23)", fmt=FMT_CURR, font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)

    sc(ws_bs, 25, 1, "Long-Term Debt (incl. Revolver & Term Loan A)", font=F_FORM, border=B_DATA)
    sc(ws_bs, 25, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([5312, 6991, 6389]):
        sc(ws_bs, 25, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q Note 15. Excludes operating lease liabilities (ASC 842).")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 25, col, f"=({pcl}19+{pcl}25)+'Cash Flow Statement'!{cl}21-{cl}19", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_bs, 25, 11, "Total Debt rolls cleanly with CF Net Debt Issuance / Revolver Min-Cash Sweep", font=F_NOTE, border=B_DATA)

    sc(ws_bs, 26, 1, "Employee Benefit Obligations", font=F_FORM, border=B_DATA)
    sc(ws_bs, 26, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([577, 499, 448]):
        sc(ws_bs, 26, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q. Lowered in 2026 following UK defined benefit pension buyout.")
    for fi, v in enumerate([448, 435, 422, 410, 400]):
        sc(ws_bs, 26, 6 + fi, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Ongoing pension funding.")

    sc(ws_bs, 27, 1, "Deferred Taxes", font=F_FORM, border=B_DATA)
    sc(ws_bs, 27, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([594, 655, 678]):
        sc(ws_bs, 27, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 27, col, f"={pcl}27+'Cash Flow Statement'!{cl}9", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 28, 1, "Other Noncurrent Liabilities (incl. Operating Lease Liab.)", font=F_FORM, border=B_DATA)
    sc(ws_bs, 28, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([368, 471, 415]):
        sc(ws_bs, 28, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 28, col, f"={pcl}28", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 29, 1, "Total Noncurrent Liabilities", font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_bs, 29, 2, "$M", font=F_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 29, col, f"=SUM({cl}25:{cl}28)", fmt=FMT_CURR, font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)

    sc(ws_bs, 30, 1, "TOTAL LIABILITIES", font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_bs, 30, 2, "$M", font=F_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 30, col, f"={cl}24+{cl}29", fmt=FMT_CURR, font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)

    sc(ws_bs, 31, 1, "Common Stock & Additional Paid-In Capital", font=F_FORM, border=B_DATA)
    sc(ws_bs, 31, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([1395, 1422, 1459]):
        sc(ws_bs, 31, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 31, col, f"={pcl}31+'Income Statement'!{cl}44", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 32, 1, "Retained Earnings", font=F_FORM, border=B_DATA)
    sc(ws_bs, 32, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([11527, 12219, 12392]):
        sc(ws_bs, 32, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 32, col, f"={pcl}32+'Income Statement'!{cl}27+'Cash Flow Statement'!{cl}23", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 33, 1, "Accumulated Other Comprehensive Earnings (Loss)", font=F_FORM, border=B_DATA)
    sc(ws_bs, 33, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-1003, -869, -536]):
        sc(ws_bs, 33, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q. Q3 26 reflects +$475M UK pension AOCI reclassification.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 33, col, f"={pcl}33+'Cash Flow Statement'!{cl}8", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 34, 1, "Treasury Stock, at Cost", font=F_FORM, border=B_DATA)
    sc(ws_bs, 34, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-6057, -7351, -7595]):
        sc(ws_bs, 34, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_bs, 34, col, f"={pcl}34+'Cash Flow Statement'!{cl}22", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 35, 1, "Total Ball Corporation Shareholders' Equity", font=F_BOLD, border=B_SUB)
    sc(ws_bs, 35, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 35, col, f"=SUM({cl}31:{cl}34)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    sc(ws_bs, 36, 1, "Noncontrolling Interests (ORG 20% Stake in Benepack)", font=F_FORM, border=B_DATA)
    sc(ws_bs, 36, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([68, 0, 20]):
        sc(ws_bs, 36, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (Saudi NCI exited Aug 25; ORG 20% Benepack NCI added Jan 26).")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        nci_init = "+'Cash Flow Statement'!F24" if fi == 0 else ""
        sc(ws_bs, 36, col, f"={pcl}36+'Income Statement'!{cl}26{nci_init}", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 37, 1, "TOTAL EQUITY", font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_bs, 37, 2, "$M", font=F_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 37, col, f"={cl}35+{cl}36", fmt=FMT_CURR, font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)

    sc(ws_bs, 38, 1, "TOTAL LIABILITIES & EQUITY", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_bs, 38, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 38, col, f"={cl}30+{cl}37", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)

    sc(ws_bs, 39, 1, "BALANCE SHEET CHECK (Assets - Liabilities - Equity)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_bs, 39, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 39, col, f"={cl}17-{cl}38", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_bs, 39, 11, "MUST equal $0.00 across every period in Bear, Base, and Bull", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL)

    style_section(ws_bs, 41, 11, "CREDIT, LEVERAGE & WORKING CAPITAL METRICS (EXCL. ASC 842 OPERATING LEASES)")
    sc(ws_bs, 42, 1, "Total Gross Debt (Carrying Value)", font=F_BOLD, border=B_DATA)
    sc(ws_bs, 42, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 42, col, f"={cl}19+{cl}25", fmt=FMT_CURR, font=F_BOLD, border=B_DATA)
    sc(ws_bs, 42, 11, "Q3 26 = $7,284M ($895M ST/Curr + $6,389M LT); excludes operating leases", font=F_NOTE, border=B_DATA)

    sc(ws_bs, 43, 1, "Net Debt (Gross Debt - Cash & Equivalents)", font=F_BOLD, border=B_DATA)
    sc(ws_bs, 43, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 43, col, f"={cl}42-{cl}6", fmt=FMT_CURR, font=F_BOLD, border=B_DATA)

    sc(ws_bs, 44, 1, "Net Debt / Adjusted EBITDA", font=F_BOLD, fill=SUBHDR_FILL, border=B_DATA)
    sc(ws_bs, 44, 2, "x", font=F_ITAL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 44, col, f"=IFERROR({cl}43/'Income Statement'!{cl}42,0)", fmt=FMT_MULT, font=F_BOLD, fill=SUBHDR_FILL, border=B_DATA)

    sc(ws_bs, 45, 1, "Total Debt / Adjusted EBITDA", font=F_FORM, border=B_DATA)
    sc(ws_bs, 45, 2, "x", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 45, col, f"=IFERROR({cl}42/'Income Statement'!{cl}42,0)", fmt=FMT_MULT, font=F_FORM, border=B_DATA)

    sc(ws_bs, 46, 1, "Adjusted EBITDA / Interest Expense", font=F_FORM, border=B_DATA)
    sc(ws_bs, 46, 2, "x", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 46, col, f"=IFERROR('Income Statement'!{cl}42/'Income Statement'!{cl}17,0)", fmt=FMT_MULT, font=F_FORM, border=B_DATA)

    sc(ws_bs, 47, 1, "Net Working Capital (AR + Inv + OCA - AP - Accrued - OCL)", font=F_FORM, border=B_DATA)
    sc(ws_bs, 47, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 47, col, f"=({cl}7+{cl}8+{cl}9)-({cl}20+{cl}21+{cl}22)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_bs, 48, 1, "Current Ratio (Current Assets / Current Liabilities)", font=F_FORM, border=B_DATA)
    sc(ws_bs, 48, 2, "x", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_bs, 48, col, f"=IFERROR({cl}11/{cl}24,0)", fmt=FMT_MULT2, font=F_FORM, border=B_DATA)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Continuing Ops D&A Linked to IS; Cash Tie-Out = $0.00)
    # =========================================================================
    style_banner(
        ws_cf, 11,
        "BALL CORPORATION (NYSE: BALL) — CONSOLIDATED CASH FLOW STATEMENT",
        "USD Millions | Exact FY2024A–LTM Q3 2026A SEC Filings + Fully Integrated FY2026E–FY2030E (Cash Tie-Out = $0.00)"
    )
    sc(ws_cf, 4, 1, "Line Item", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_cf, 4, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    for idx, p in enumerate(PERIODS_FLOW):
        sc(ws_cf, 4, 3 + idx, p, font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_cf, 4, 11, "Source / Tie-Out Notes", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    style_section(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    sc(ws_cf, 6, 1, "Net Earnings (Total GAAP)", font=F_BOLD, border=B_DATA)
    sc(ws_cf, 6, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 6, col, f"='Income Statement'!{cl}25", fmt=FMT_CURR, font=F_LINK_B, border=B_DATA)

    # Row 7: Continuing Operations D&A (Live green link to IS!Row 10 across ALL periods -> 0.00% delta vs XBRL!)
    sc(ws_cf, 7, 1, "Depreciation and Amortization (Continuing Operations)", font=F_FORM, border=B_DATA)
    sc(ws_cf, 7, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 7, col, f"='Income Statement'!{cl}10", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
    sc(ws_cf, 7, 11, "Continuing Ops D&A linked to IS ($611M FY24 / $622M FY25 / $646M LTM); FY24 $9M disc-ops D&A in Row 11", font=F_NOTE, border=B_DATA)

    sc(ws_cf, 8, 1, "Non-Cash Business Consolidation / UK Pension Buy-Out", font=F_FORM, border=B_DATA)
    sc(ws_cf, 8, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([420, -41, 527]):
        sc(ws_cf, 8, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K CF & Q3 26 10-Q CF ($475M non-cash UK pension buyout in Q3 2026).")
    for fi, v in enumerate([475, 0, 0, 0, 0]):
        sc(ws_cf, 8, 6 + fi, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="FY26E $475M non-cash UK pension settlement (ties to BS AOCI Row 33); $0 FY27-30E.")

    sc(ws_cf, 9, 1, "Deferred Tax Provision / (Benefit)", font=F_FORM, border=B_DATA)
    sc(ws_cf, 9, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([143, 60, -57]):
        sc(ws_cf, 9, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi, v in enumerate([-65, 15, 15, 15, 15]):
        sc(ws_cf, 9, 6 + fi, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Ties to BS Deferred Taxes Row 27.")

    sc(ws_cf, 10, 1, "Stock-Based Compensation (Ties to BS APIC; Expensed in DCF UFCF)", font=F_FORM, border=B_DATA)
    sc(ws_cf, 10, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([63, 28, 30]):
        sc(ws_cf, 10, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K Note 19 total SBC.")
    for col in range(6, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 10, col, f"='Income Statement'!{cl}44", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    # Row 11: Aerospace Disposal Gain, Disc-Ops D&A ($9M FY24), Pension Contrib. & Other Operating
    # FY24: -4594 + 9 (disc-ops D&A) = -4585 -> 4014 + 611 + 420 + 143 + 63 - 4585 - 551 = 115 EXACT!
    # FY25: -191 -> 915 + 622 - 41 + 60 + 28 - 191 - 131 = 1,262 EXACT!
    # LTM Q3 26: +4 -> 531 + 646 + 527 - 57 + 30 + 4 - 450 = 1,231 EXACT!
    sc(ws_cf, 11, 1, "Aerospace Disposal Gain, Disc-Ops D&A, Pension & Other Operating", font=F_FORM, border=B_DATA)
    sc(ws_cf, 11, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-4585, -191, 4]):
        sc(ws_cf, 11, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (FY24 includes -$4,634M Aerospace gain + $9M disc-ops D&A - $32M pension + $72M other).")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_cf, 11, col, f"='Balance Sheet'!{cl}26-'Balance Sheet'!{pcl}26", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_cf, 12, 1, "Changes in Working Capital (Net of Acquisitions/Dispositions)", font=F_FORM, border=B_DATA)
    sc(ws_cf, 12, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-551, -131, -450]):
        sc(ws_cf, 12, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K CF & Q3 26 10-Q CF (LTM reflects -$1,228M 9M26 seasonal + aluminum WC build).")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        pcl = "D" if fi == 0 else get_column_letter(col - 1)
        sc(ws_cf, 12, col, f"=-('Balance Sheet'!{cl}47-'Balance Sheet'!{pcl}47)-('Balance Sheet'!{cl}10-'Balance Sheet'!{pcl}10)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_cf, 13, 1, "Cash Provided by Operating Activities (CFO)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_cf, 13, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 13, col, f"=SUM({cl}6:{cl}12)", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_cf, 13, 11, "Exact SEC match: $115M (FY24 after Aero taxes), $1,262M (FY25), $1,231M (LTM)", font=F_NOTE, fill=TOTAL_FILL, border=B_SUB)

    style_section(ws_cf, 15, 11, "INVESTING ACTIVITIES")
    sc(ws_cf, 16, 1, "Capital Expenditures", font=F_FORM, border=B_DATA)
    sc(ws_cf, 16, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-484, -474, -629]):
        sc(ws_cf, 16, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K CF & Q3 26 10-Q CF (LTM = 474 + 459 - 304 = 629).")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc_cl = get_column_letter(3 + fi)
        sc(ws_cf, 16, col, f"=-ROUND('Income Statement'!{cl}5*Scenarios!{sc_cl}17,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_cf, 17, 1, "Business Acquisitions, Net of Cash Acquired", font=F_FORM, border=B_DATA)
    sc(ws_cf, 17, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-74, -159, -76]):
        sc(ws_cf, 17, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (FY24 Alucan $74M, FY25 Florida Can $159M, 9M26 Benepack $76M).")
    for fi, v in enumerate([-76, 0, 0, 0, 0]):
        sc(ws_cf, 17, 6 + fi, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    sc(ws_cf, 18, 1, "Business Dispositions & Other Investing Activities", font=F_FORM, border=B_DATA)
    sc(ws_cf, 18, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([5561, -23, 49]):
        sc(ws_cf, 18, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (FY24 includes $5,422M Aerospace sale proceeds).")
    for fi in range(5):
        sc(ws_cf, 18, 6 + fi, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    sc(ws_cf, 19, 1, "Cash Provided by (Used in) Investing Activities (CFI)", font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_cf, 19, 2, "$M", font=F_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 19, col, f"=SUM({cl}16:{cl}18)", fmt=FMT_CURR, font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)

    style_section(ws_cf, 20, 11, "FINANCING ACTIVITIES (REVOLVER SWEEP + BUYBACKS + DIVIDENDS)")
    sc(ws_cf, 21, 1, "Net Debt Issuance / (Repayment) & Revolver Sweep", font=F_FORM, border=B_DATA)
    sc(ws_cf, 21, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-2859, 1228, -46]):
        sc(ws_cf, 21, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q (FY24 -$2.86B post-Aerospace debt paydown).")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc(ws_cf, 21, col,
           f"=IF({cl}26+{cl}13+{cl}19+{cl}22+{cl}23+{cl}24<550,550-({cl}26+{cl}13+{cl}19+{cl}22+{cl}23+{cl}24),IF({cl}26+{cl}13+{cl}19+{cl}22+{cl}23+{cl}24>950,950-({cl}26+{cl}13+{cl}19+{cl}22+{cl}23+{cl}24),0))",
           fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_cf, 22, 1, "Share Repurchases (Treasury Stock)", font=F_FORM, border=B_DATA)
    sc(ws_cf, 22, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-1712, -1321, -487]):
        sc(ws_cf, 22, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Source: FY25 10-K & Q3 26 10-Q ($3.03B repurchased FY24-FY25 post-Aerospace).")
    for fi in range(5):
        sc_cl = get_column_letter(3 + fi)
        sc(ws_cf, 22, 6 + fi, f"=-Scenarios!{sc_cl}21", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    sc(ws_cf, 23, 1, "Common Stock Dividends Paid", font=F_FORM, border=B_DATA)
    sc(ws_cf, 23, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-244, -220, -213]):
        sc(ws_cf, 23, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi in range(5):
        col = 6 + fi
        cl = get_column_letter(col)
        sc(ws_cf, 23, col, f"=-ROUND('Income Statement'!{cl}31*'Income Statement'!{cl}36,0)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_cf, 24, 1, "Other Financing & FX Effect on Cash (FY26E incl. Benepack NCI)", font=F_FORM, border=B_DATA)
    sc(ws_cf, 24, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([-113, 34, 13]):
        sc(ws_cf, 24, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    for fi, v in enumerate([18, 0, 0, 0, 0]):
        sc(ws_cf, 24, 6 + fi, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    sc(ws_cf, 25, 1, "Cash Provided by (Used in) Financing Activities (CFF)", font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)
    sc(ws_cf, 25, 2, "$M", font=F_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 25, col, f"=SUM({cl}21:{cl}24)", fmt=FMT_CURR, font=F_BOLD, fill=SUBHDR_FILL, border=B_SUB)

    sc(ws_cf, 26, 1, "Beginning Cash and Cash Equivalents", font=F_FORM, border=B_DATA)
    sc(ws_cf, 26, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for ci, v in enumerate([695, 885, 568]):
        sc(ws_cf, 26, 3 + ci, v, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: FY25 10-K & Q3 26 10-Q.")
    sc(ws_cf, 26, 6, "=D27", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    for col in range(7, 11):
        pcl = get_column_letter(col - 1)
        sc(ws_cf, 26, col, f"={pcl}27", fmt=FMT_CURR, font=F_FORM, border=B_DATA)

    sc(ws_cf, 27, 1, "Ending Cash and Cash Equivalents", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_cf, 27, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 27, col, f"={cl}26+{cl}13+{cl}19+{cl}25", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)

    sc(ws_cf, 28, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash)", font=F_BOLD, border=B_SUB)
    sc(ws_cf, 28, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 28, col, f"={cl}27-'Balance Sheet'!{cl}6", fmt=FMT_DEC2, font=F_BOLD, border=B_SUB)

    style_section(ws_cf, 30, 11, "FREE CASH FLOW & CAPITAL RETURN METRICS (GAAP BASIS — SBC NOT ADDED BACK)")
    sc(ws_cf, 31, 1, "Levered Free Cash Flow (CFO - CapEx)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_cf, 31, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUB)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 31, col, f"={cl}13+{cl}16", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_cf, 31, 11, "GAAP FCF (FY25 $788M GAAP vs $956M mgmt Adj. FCF ex-Aerospace taxes)", font=F_NOTE, fill=TOTAL_FILL, border=B_SUB)

    sc(ws_cf, 32, 1, "Levered FCF Margin %", font=F_ITAL, border=B_DATA)
    sc(ws_cf, 32, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 32, col, f"={cl}31/'Income Statement'!{cl}5", fmt=FMT_PCT, font=F_FORM, border=B_DATA)

    sc(ws_cf, 33, 1, "Total Capital Returned to Shareholders (Buybacks + Dividends)", font=F_BOLD, border=B_DATA)
    sc(ws_cf, 33, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 33, col, f"=-({cl}22+{cl}23)", fmt=FMT_CURR, font=F_BOLD, border=B_DATA)

    sc(ws_cf, 34, 1, "CapEx / D&A Ratio", font=F_FORM, border=B_DATA)
    sc(ws_cf, 34, 2, "x", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for col in range(3, 11):
        cl = get_column_letter(col)
        sc(ws_cf, 34, col, f"=-{cl}16/{cl}7", fmt=FMT_MULT2, font=F_FORM, border=B_DATA)

    # Link Scenarios Active Case Live Output Snapshot (Rows 91-96) — Fcst cols on IS/CF are F..J (6..10); FY25A is Col D!
    sc_out_rows = [
        (91, "Consolidated Net Sales", "$M", FMT_CURR, "'Income Statement'!{cl}5", "Income Statement"),
        (92, "Adjusted EBITDA (Ex-BCA, SBC Expensed)", "$M", FMT_CURR, "'Income Statement'!{cl}42", "Income Statement"),
        (93, "Adjusted EBITDA Margin %", "%", FMT_PCT, "'Income Statement'!{cl}43", "Income Statement"),
        (94, "GAAP Operating Income (EBIT)", "$M", FMT_CURR, "'Income Statement'!{cl}14", "Income Statement"),
        (95, "Comparable Diluted EPS (Non-GAAP)", "$/sh", FMT_DEC2, "'Income Statement'!{cl}35", "Income Statement"),
        (96, "Levered Free Cash Flow (CFO - CapEx)", "$M", FMT_CURR, "'Cash Flow Statement'!{cl}31", "Cash Flow Statement"),
    ]
    for r, lbl, unit, fmt, f_tmpl, src_tab in sc_out_rows:
        sc(ws_sc, r, 1, lbl, font=F_BOLD if r in (91, 92, 96) else F_FORM, border=B_DATA)
        sc(ws_sc, r, 2, unit, font=F_ITAL, align=AL_CENTER, border=B_DATA)
        for fi in range(5):
            cl = get_column_letter(6 + fi)
            sc(ws_sc, r, 3 + fi, "=" + f_tmpl.format(cl=cl), fmt=fmt, font=F_LINK, border=B_DATA)
        if unit in ("$M", "$/sh") and r != 96:
            src_25 = f_tmpl.format(cl="D")
            sc(ws_sc, r, 8, f"=IFERROR((G{r}/{src_25})^(1/5)-1,0)", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
        else:
            sc(ws_sc, r, 8, f"=AVERAGE(C{r}:G{r})", fmt=fmt, font=F_FORM, border=B_DATA)
        ws_sc.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        sc(ws_sc, r, 9, src_tab, font=F_NOTE, border=B_DATA)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization E + D + P) — Q3 2026A is Col E on BS!
    # =========================================================================
    style_banner(
        ws_wacc, 6,
        "BALL CORPORATION (NYSE: BALL) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27 | ^TNX Rf + Blume Beta + 5.0% ERP + Ba1/BB+ Kd"
    )
    sc(ws_wacc, 4, 1, "Component", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_wacc, 4, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_wacc, 4, 3, "Value", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    ws_wacc.merge_cells("D4:F4")
    sc(ws_wacc, 4, 4, "Source & Methodology", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    style_section(ws_wacc, 5, 6, "1. MARKET DATA & TSM DILUTED SHARE COUNT (AS OF 2026-11-27 CLOSE)")
    wacc_mkt = [
        (6, "Current Share Price (NYSE: BALL)", "$/sh", 67.05, FMT_DEC2, F_INPUT, INPUT_FILL,
         "Source: yfinance NYSE closing price on 2026-11-27 ($67.05); 52W range $46.65-$69.58."),
        (7, "Basic Shares Outstanding (Q3 2026 10-Q Cover)", "M", 260.291542, FMT_SHARES, F_INPUT, INPUT_FILL,
         "Source: Q3 2026 Form 10-Q cover page (260,291,542 shares as of Oct 30, 2026, filed Nov 3, 2026)."),
        (8, "Unvested Restricted Stock Units ($0 Strike — 100% Dilutive)", "M", 1.109929, FMT_SHARES, F_INPUT, INPUT_FILL,
         "Source: FY2025 Form 10-K Note 19 (1,109,929 unvested RSUs at $0 exercise price)."),
        (9, "Stock Options & SSARs Outstanding", "M", 7.172198, FMT_SHARES, F_INPUT, INPUT_FILL,
         "Source: FY2025 Form 10-K Note 19 (7,172,198 options/SSARs outstanding)."),
        (10, "Weighted-Average Exercise Price (Options/SSARs)", "$/sh", 58.37, FMT_DEC2, F_INPUT, INPUT_FILL,
         "Source: FY2025 Form 10-K Note 19 ($58.37 WAEP — in-the-money at $67.05)."),
        (11, "Net Option Dilution (Treasury Stock Method)", "M", "=IF(C6>C10,C9-(C9*C10/C6),0)", FMT_SHARES, F_FORM, WHITE_FILL,
         "TSM formula: Options - (Options * Strike / Price) = 0.93M net dilutive shares."),
        (12, "Fully Diluted Shares Outstanding (TSM)", "M", "=C7+C8+C11", FMT_SHARES, F_BOLD, TOTAL_FILL,
         "Basic + Unvested RSUs + ITM Option TSM dilution = 262.33M diluted shares (Defined Name: Val_DilutedShares)."),
        (13, "Diluted Equity Market Capitalization (E)", "$M", "=C6*C12", FMT_CURR, F_BOLD, TOTAL_FILL,
         "Current Price * TSM Diluted Shares = $17,589.2M (Defined Name: Val_MarketCap)."),
    ]
    for r, lbl, u, val, fmt, fnt, fl, note in wacc_mkt:
        sc(ws_wacc, r, 1, lbl, font=F_BOLD if fl == TOTAL_FILL else F_FORM, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_DATA)
        sc(ws_wacc, r, 2, u, font=F_ITAL, align=AL_CENTER, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_DATA)
        sc(ws_wacc, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=B_DATA, comment=note if fnt == F_INPUT else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        sc(ws_wacc, r, 4, note, font=F_NOTE, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_DATA)

    style_section(ws_wacc, 14, 6, "2. COST OF EQUITY (CAPM — BLUME-ADJUSTED 5Y MONTHLY BETA)")
    wacc_ke = [
        (15, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)", "%", 0.04936, FMT_PCT2, F_INPUT, INPUT_FILL,
         "Source: yfinance ^TNX close on 2026-11-27 (4.936%). Defined Name: Val_RiskFreeRate."),
        (16, "Raw 5-Year Monthly Beta (BALL vs. S&P 500)", "x", 0.9294, FMT_MULT2, F_INPUT, INPUT_FILL,
         "Source: 60-month OLS regression of BALL vs. ^GSPC monthly returns ending Nov 2026."),
        (17, "Blume-Adjusted Beta ((2/3)*Raw + (1/3)*1.0)", "x", "=(2/3)*C16+(1/3)*1", FMT_MULT2, F_FORM, WHITE_FILL,
         "Blume mean-reversion adjustment = 0.953x (matches yfinance reported Beta 0.95x)."),
        (18, "Equity Risk Premium (ERP)", "%", 0.0500, FMT_PCT2, F_INPUT, INPUT_FILL,
         "Source: Institutional long-term U.S. Equity Risk Premium (5.00% per methodology). [ASSUMPTION]"),
        (19, "Cost of Equity (Ke = Rf + Beta * ERP)", "%", "=C15+C17*C18", FMT_PCT2, F_BOLD, TOTAL_FILL,
         "CAPM Cost of Equity = 4.94% + 0.953 * 5.00% = 9.70%."),
    ]
    for r, lbl, u, val, fmt, fnt, fl, note in wacc_ke:
        sc(ws_wacc, r, 1, lbl, font=F_BOLD if fl == TOTAL_FILL else F_FORM, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_DATA)
        sc(ws_wacc, r, 2, u, font=F_ITAL, align=AL_CENTER, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_DATA)
        sc(ws_wacc, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=B_DATA, comment=note if fnt == F_INPUT else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        sc(ws_wacc, r, 4, note, font=F_NOTE, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_DATA)

    style_section(ws_wacc, 20, 6, "3. COST OF DEBT & GROSS-CAPITALIZATION WEIGHTS (E + D + P)")
    wacc_kd = [
        (21, "Pre-Tax Marginal Cost of Debt (Ba1 / BB+ Yield)", "%", 0.0620, FMT_PCT2, F_INPUT, INPUT_FILL,
         "Source: Ball Ba1/BB+ marginal 10Y USD yield (~126 bps spread over 4.94% 10Y UST; aligns with 5.50%-6.00% 2029/2033 notes). [ASSUMPTION]"),
        (22, "Marginal Corporate Tax Rate (Federal + State/Blended)", "%", 0.2400, FMT_PCT2, F_INPUT, INPUT_FILL,
         "Source: 21% U.S. Federal statutory + ~3% state/non-U.S. marginal tax shield. [ASSUMPTION]"),
        (23, "After-Tax Cost of Debt (Kd * (1 - t))", "%", "=C21*(1-C22)", FMT_PCT2, F_BOLD, WHITE_FILL,
         "After-tax Cost of Debt = 6.20% * (1 - 24.0%) = 4.71%."),
        (24, "Total Gross Debt (D — Q3 2026 BS Carrying Value)", "$M", "='Balance Sheet'!E42", FMT_CURR, F_LINK, WHITE_FILL,
         "Linked to Q3 2026 BS ($895M ST/Curr + $6,389M LT = $7,284M; excl. ASC 842 operating leases)."),
        (25, "Preferred Stock (P)", "$M", 0.0, FMT_CURR, F_INPUT, INPUT_FILL,
         "Source: Q3 2026 Form 10-Q Balance Sheet ($0 preferred stock outstanding)."),
        (26, "Total Gross Capitalization (E + D + P)", "$M", "=C13+C24+C25", FMT_CURR, F_BOLD, WHITE_FILL,
         "Gross Cap = $17,589.2M E + $7,284.0M D + $0.0M P = $24,873.2M (NCI excluded from WACC; deducted in EV bridge)."),
        (27, "Equity Weight (E / (E + D + P))", "%", "=C13/C26", FMT_PCT2, F_FORM, WHITE_FILL, "70.72% gross equity weight (strictly 0%-100%)."),
        (28, "Debt Weight (D / (E + D + P))", "%", "=C24/C26", FMT_PCT2, F_FORM, WHITE_FILL, "29.28% gross debt weight (strictly 0%-100%)."),
        (29, "Weight Sum Check (E% + D% + P%)", "%", "=C27+C28+(C25/C26)", FMT_PCT2, F_BOLD, WHITE_FILL, "MUST equal 100.00%."),
        (30, "Weighted Average Cost of Capital (WACC)", "%", "=C27*C19+C28*C23", FMT_PCT2, F_BOLD, TOTAL_FILL,
         "Primary discount rate linked live to DCF tab (Defined Name: DCF_WACC) = 8.24%."),
    ]
    for r, lbl, u, val, fmt, fnt, fl, note in wacc_kd:
        sc(ws_wacc, r, 1, lbl, font=F_BOLD if fl == TOTAL_FILL or r in (23, 26, 29) else F_FORM, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_TOTAL if r == 30 else B_DATA)
        sc(ws_wacc, r, 2, u, font=F_ITAL, align=AL_CENTER, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_TOTAL if r == 30 else B_DATA)
        sc(ws_wacc, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=B_TOTAL if r == 30 else B_DATA, comment=note if fnt == F_INPUT else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        sc(ws_wacc, r, 4, note, font=F_NOTE, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_TOTAL if r == 30 else B_DATA)

    style_section(ws_wacc, 32, 6, "4. CURRENT ENTERPRISE VALUE BRIDGE (Q3 2026 BALANCE SHEET)")
    ev_rows = [
        (33, "Diluted Market Capitalization", "$M", "=C13", FMT_CURR, F_FORM, WHITE_FILL, "Current Share Price ($67.05) * 262.33M TSM Diluted Shares."),
        (34, "Plus: Total Gross Debt (Carrying Value)", "$M", "=C24", FMT_CURR, F_FORM, WHITE_FILL, "Q3 2026 BS ($895M ST + $6,389M LT = $7,284M; excl. operating leases)."),
        (35, "Plus: Preferred Stock", "$M", "=C25", FMT_CURR, F_FORM, WHITE_FILL, "$0 preferred stock."),
        (36, "Plus: Noncontrolling Interests (NCI)", "$M", "='Balance Sheet'!E36", FMT_CURR, F_LINK, WHITE_FILL, "ORG Technology 20% NCI in Benepack Europe ($20M at Q3 2026)."),
        (37, "Less: Cash and Cash Equivalents", "$M", "='Balance Sheet'!E6", FMT_CURR, F_LINK, WHITE_FILL, "Q3 2026 unrestricted cash & cash equivalents ($410M)."),
        (38, "Less: Equity Method Investments (Affiliates)", "$M", 262.0, FMT_CURR, F_INPUT, INPUT_FILL,
         "Source: Q3 2026 Form 10-Q Note 13 ($262M carrying value of unconsolidated JVs: Guatemala, Panama, Vietnam, Oasis Cups, Saudi 10%)."),
        (39, "Current Enterprise Value (EV)", "$M", "=C33+C34+C35+C36-C37-C38", FMT_CURR, F_BOLD, TOTAL_FILL,
         "EV = Market Cap + Gross Debt + Pref + NCI - Cash - Equity Affiliates = $24,221.2M (Defined Name: Val_CurrentEV)."),
    ]
    for r, lbl, u, val, fmt, fnt, fl, note in ev_rows:
        sc(ws_wacc, r, 1, lbl, font=F_BOLD if fl == TOTAL_FILL else F_FORM, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_TOTAL if r == 39 else B_DATA)
        sc(ws_wacc, r, 2, u, font=F_ITAL, align=AL_CENTER, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_TOTAL if r == 39 else B_DATA)
        sc(ws_wacc, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=B_TOTAL if r == 39 else B_DATA, comment=note if fnt == F_INPUT else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        sc(ws_wacc, r, 4, note, font=F_NOTE, fill=fl if fl == TOTAL_FILL else WHITE_FILL, border=B_TOTAL if r == 39 else B_DATA)

    set_defined_name(wb, "DCF_WACC", "WACC!$C$30")
    set_defined_name(wb, "Val_CurrentPrice", "WACC!$C$6")
    set_defined_name(wb, "Val_DilutedShares", "WACC!$C$12")
    set_defined_name(wb, "Val_MarketCap", "WACC!$C$13")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC!$C$15")
    set_defined_name(wb, "Val_GrossDebt", "WACC!$C$24")
    set_defined_name(wb, "Val_Preferred", "WACC!$C$25")
    set_defined_name(wb, "Val_NCI", "WACC!$C$36")
    set_defined_name(wb, "Val_CashAndSTInv", "WACC!$C$37")
    set_defined_name(wb, "Val_CurrentEV", "WACC!$C$39")

    # =========================================================================
    # TAB 7: DCF (Live-Linked to 3-Statements Cols F..J, Strict EOY, Dual TV, Dual 5x5 Grids)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "BALL CORPORATION (NYSE: BALL) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "Live-Linked to Integrated 3-Statement Model & Single Scenarios!Case Selector | Strict EOY Discounting (t=1..5) | SBC Strictly Expensed"
    )
    sc(ws_dcf, 4, 1, "Active Scenario:", font=F_BOLD, fill=TOTAL_FILL, border=B_BOX)
    sc(ws_dcf, 4, 2, "=Scenarios!$C$4", fmt="0", font=F_LINK_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)
    sc(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)
    sc(ws_dcf, 4, 4, "WACC:", font=F_BOLD, fill=TOTAL_FILL, align=AL_RIGHT, border=B_BOX)
    sc(ws_dcf, 4, 5, "=WACC!$C$30", fmt=FMT_PCT2, font=F_LINK_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)
    ws_dcf.merge_cells("F4:H4")
    sc(ws_dcf, 4, 6, "Strict EOY Discounting (t=1..5; TV @ t=5.0) | SBC Expensed", font=F_ITAL, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)

    style_section(ws_dcf, 6, 8, "1. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2026E–FY2030E)")
    sc(ws_dcf, 7, 1, "UFCF Build Line Item", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_dcf, 7, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    for fi, yr in enumerate(fcst_yrs):
        sc(ws_dcf, 7, 3 + fi, yr, font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_dcf, 7, 8, "Link / Source Notes", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    # DCF Cols C..G (3..7) map to IS/CF/BS forecast Cols F..J (6..10)!
    dcf_ufcf_rows = [
        (8, "Consolidated Net Sales", "$M", FMT_CURR, "='Income Statement'!{s}5", F_LINK, "Linked to Income Statement"),
        (9, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", "$M", FMT_CURR, "='Income Statement'!{s}14", F_LINK, "Includes FY26E -$475M non-cash UK pension buyout"),
        (10, "Plus: Non-Cash UK Pension Buy-Out Settlement", "$M", FMT_CURR, "='Cash Flow Statement'!{s}8", F_LINK, "Q3 26 non-cash AOCI reclassification ($475M FY26E; $0 FY27-30E)"),
        (11, "Cash Operating EBIT (Ex-Non-Cash Pension Settlement)", "$M", FMT_CURR, "={c}9+{c}10", F_BOLD, "Operating cash earnings before tax (SBC strictly expensed)"),
        (12, "Effective Cash Tax Rate", "%", FMT_PCT, "='Income Statement'!{s}21", F_LINK, "Linked to Income Statement ETR"),
        (13, "Less: Cash Taxes on Operating EBIT", "$M", FMT_CURR, "=-{c}11*{c}12", F_FORM, "Unlevered cash tax provision"),
        (14, "Net Operating Profit After Tax (NOPAT)", "$M", FMT_CURR, "={c}11+{c}13", F_BOLD, "Cash EBIT * (1 - ETR); zero SBC add-back"),
        (15, "Plus: Depreciation & Amortization", "$M", FMT_CURR, "='Income Statement'!{s}10", F_LINK, "Linked to Income Statement D&A (Row 10)"),
        (16, "Less: Capital Expenditures", "$M", FMT_CURR, "='Cash Flow Statement'!{s}16", F_LINK, "Linked to CF Statement CapEx (negative)"),
        (17, "Less: Change in Net Working Capital (+ = Source, - = Use)", "$M", FMT_CURR, "='Cash Flow Statement'!{s}12", F_LINK, "Linked to CF Statement Working Capital"),
        (18, "Unlevered Free Cash Flow (UFCF)", "$M", FMT_CURR, "={c}14+{c}15+{c}16+{c}17", F_BOLD, "NOPAT + D&A - CapEx - dNWC (SBC expensed)"),
    ]
    for r, lbl, u, fmt, f_tmpl, fnt, note in dcf_ufcf_rows:
        fl = TOTAL_FILL if r == 18 else WHITE_FILL
        bdr = B_TOTAL if r == 18 else (B_SUB if r in (11, 14) else B_DATA)
        sc(ws_dcf, r, 1, lbl, font=F_BOLD if r in (11, 14, 18) else F_FORM, fill=fl, border=bdr)
        sc(ws_dcf, r, 2, u, font=F_ITAL, fill=fl, align=AL_CENTER, border=bdr)
        for fi in range(5):
            c_cl = get_column_letter(3 + fi)
            s_cl = get_column_letter(6 + fi)
            sc(ws_dcf, r, 3 + fi, f_tmpl.format(c=c_cl, s=s_cl), fmt=fmt, font=fnt, fill=fl, border=bdr)
        sc(ws_dcf, r, 8, note, font=F_NOTE, fill=fl, border=bdr)

    sc(ws_dcf, 19, 1, "Discount Period (Strict EOY Convention: t = 1..5)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 19, 2, "Yrs", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for fi in range(5):
        sc(ws_dcf, 19, 3 + fi, float(fi + 1), fmt=FMT_DEC1, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
           comment="Strict End-of-Year (EOY) discounting t = 1.0..5.0 (per methodology).")
    sc(ws_dcf, 19, 8, "Strict EOY discounting (t = 1.0 to 5.0)", font=F_NOTE, border=B_DATA)

    sc(ws_dcf, 20, 1, "Discount Factor (1 / (1 + WACC)^t)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 20, 2, "x", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for fi in range(5):
        c_cl = get_column_letter(3 + fi)
        sc(ws_dcf, 20, 3 + fi, f"=1/(1+$E$4)^{c_cl}19", fmt="0.0000", font=F_FORM, border=B_DATA)

    sc(ws_dcf, 21, 1, "Present Value of Explicit UFCF", font=F_BOLD, border=B_SUB)
    sc(ws_dcf, 21, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    for fi in range(5):
        c_cl = get_column_letter(3 + fi)
        sc(ws_dcf, 21, 3 + fi, f"={c_cl}18*{c_cl}20", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    sc(ws_dcf, 22, 1, "Memo: GAAP EBITDA (IS Row 39 — Exit Multiple Anchor)", font=F_ITAL, border=B_DATA)
    sc(ws_dcf, 22, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    for fi in range(5):
        s_cl = get_column_letter(6 + fi)
        sc(ws_dcf, 22, 3 + fi, f"='Income Statement'!{s_cl}39", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    style_section(ws_dcf, 24, 8, "2. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUE BRIDGE (DUAL METHODOLOGY)")
    sc(ws_dcf, 25, 1, "Valuation Bridge Component", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_dcf, 25, 2, "Units", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_dcf, 25, 3, "Perpetuity Growth", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_dcf, 25, 4, "Notes (Perp.)", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_dcf, 25, 5, "Exit Multiple", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    sc(ws_dcf, 25, 6, "Notes (Exit)", font=F_COL, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    ws_dcf.merge_cells("G25:H25")
    sc(ws_dcf, 25, 7, "Cross-Check / Guardrail", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    sc(ws_dcf, 26, 1, "PV of Explicit 5-Year UFCF (FY2026E–FY2030E)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 26, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 26, 3, "=SUM(C21:G21)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_dcf, 26, 4, "5Y EOY PV", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 26, 5, "=SUM(C21:G21)", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_dcf, 26, 6, "5Y EOY PV", font=F_NOTE, align=AL_CENTER, border=B_DATA)

    sc(ws_dcf, 27, 1, "Terminal Parameter (g / Exit EV/EBITDA Multiple)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 27, 2, "% / x", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 27, 3, "=Scenarios!$F$85", fmt=FMT_PCT2, font=F_LINK, border=B_DATA)
    sc(ws_dcf, 27, 4, "Active g", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 27, 5, "=Scenarios!$F$86", fmt=FMT_MULT, font=F_LINK, border=B_DATA)
    sc(ws_dcf, 27, 6, "Active Exit x", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    set_defined_name(wb, "TerminalGrowth", "DCF!$C$27")

    sc(ws_dcf, 28, 1, "Undiscounted Terminal Value (FY2030E)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 28, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 28, 3, "=IF($E$4<=C27,\"NM\",G18*(1+C27)/($E$4-C27))", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_dcf, 28, 4, "UFCF5*(1+g)/(WACC-g)", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 28, 5, "=G22*E27", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
    sc(ws_dcf, 28, 6, "EBITDA5 * Exit x", font=F_NOTE, align=AL_CENTER, border=B_DATA)

    sc(ws_dcf, 29, 1, "PV of Terminal Value (Discounted EOY t = 5.0)", font=F_BOLD, border=B_DATA)
    sc(ws_dcf, 29, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 29, 3, "=C28/(1+$E$4)^$G$19", fmt=FMT_CURR, font=F_BOLD, border=B_DATA)
    sc(ws_dcf, 29, 4, "EOY t=5.0", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 29, 5, "=E28/(1+$E$4)^$G$19", fmt=FMT_CURR, font=F_BOLD, border=B_DATA)
    sc(ws_dcf, 29, 6, "EOY t=5.0", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    set_defined_name(wb, "PV_TerminalValue", "DCF!$C$29")

    sc(ws_dcf, 30, 1, "Implied Enterprise Value (EV)", font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_dcf, 30, 2, "$M", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUB)
    sc(ws_dcf, 30, 3, "=C26+C29", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_dcf, 30, 4, "PV UFCF + PV TV", font=F_NOTE, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUB)
    sc(ws_dcf, 30, 5, "=E26+E29", fmt=FMT_CURR, font=F_BOLD, fill=TOTAL_FILL, border=B_SUB)
    sc(ws_dcf, 30, 6, "PV UFCF + PV TV", font=F_NOTE, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUB)
    set_defined_name(wb, "EnterpriseValue", "DCF!$C$30")

    sc(ws_dcf, 31, 1, "Terminal Value % of Enterprise Value (Diagnostic)", font=F_ITAL, border=B_DATA)
    sc(ws_dcf, 31, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 31, 3, "=C29/C30", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
    sc(ws_dcf, 31, 4, "Disclosed, not tuned", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 31, 5, "=E29/E30", fmt=FMT_PCT, font=F_FORM, border=B_DATA)
    sc(ws_dcf, 31, 6, "Disclosed, not tuned", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    ws_dcf.merge_cells("G31:H31")
    sc(ws_dcf, 31, 7, "TV% >70% reflects long-lived industrial asset durability & FY26-27 growth CapEx; never tuned.", font=F_NOTE, border=B_DATA)

    sc(ws_dcf, 32, 1, "Less: Total Gross Debt (Q3 2026 BS Carrying)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 32, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 32, 3, "=-WACC!$C$24", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
    sc(ws_dcf, 32, 5, "=-WACC!$C$24", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    sc(ws_dcf, 33, 1, "Less: Preferred Stock ($0) & Noncontrolling Interests ($20M)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 33, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 33, 3, "=-(WACC!$C$25+WACC!$C$36)", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
    sc(ws_dcf, 33, 5, "=-(WACC!$C$25+WACC!$C$36)", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    sc(ws_dcf, 34, 1, "Plus: Cash & Cash Equivalents (Q3 2026 BS)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 34, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 34, 3, "=WACC!$C$37", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
    sc(ws_dcf, 34, 5, "=WACC!$C$37", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    sc(ws_dcf, 35, 1, "Plus: Equity Method Investments (Q3 2026 Note 13)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 35, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 35, 3, "=WACC!$C$38", fmt=FMT_CURR, font=F_LINK, border=B_DATA)
    sc(ws_dcf, 35, 5, "=WACC!$C$38", fmt=FMT_CURR, font=F_LINK, border=B_DATA)

    sc(ws_dcf, 36, 1, "Implied Equity Value", font=F_BOLD, border=B_SUB)
    sc(ws_dcf, 36, 2, "$M", font=F_ITAL, align=AL_CENTER, border=B_SUB)
    sc(ws_dcf, 36, 3, "=SUM(C30,C32:C35)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)
    sc(ws_dcf, 36, 5, "=SUM(E30,E32:E35)", fmt=FMT_CURR, font=F_BOLD, border=B_SUB)

    sc(ws_dcf, 37, 1, "Fully Diluted Shares Outstanding (TSM)", font=F_FORM, border=B_DATA)
    sc(ws_dcf, 37, 2, "M", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 37, 3, "=WACC!$C$12", fmt=FMT_SHARES, font=F_LINK, border=B_DATA)
    sc(ws_dcf, 37, 5, "=WACC!$C$12", fmt=FMT_SHARES, font=F_LINK, border=B_DATA)

    sc(ws_dcf, 38, 1, "Implied Intrinsic Share Price", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_dcf, 38, 2, "$/sh", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    sc(ws_dcf, 38, 3, "=C36/C37", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_dcf, 38, 4, "Perpetuity DCF", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    sc(ws_dcf, 38, 5, "=E36/E37", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_dcf, 38, 6, "Exit Mult. DCF", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)

    sc(ws_dcf, 39, 1, "Implied Upside / (Downside) vs. Current Price", font=F_BOLD, border=B_DATA)
    sc(ws_dcf, 39, 2, "%", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 39, 3, "=C38/WACC!$C$6-1", fmt=FMT_PCT, font=F_BOLD, border=B_DATA)
    sc(ws_dcf, 39, 5, "=E38/WACC!$C$6-1", fmt=FMT_PCT, font=F_BOLD, border=B_DATA)

    sc(ws_dcf, 40, 1, "Cross-Check: Implied Exit EV/EBITDA / Implied Perpetual g", font=F_ITAL, border=B_DATA)
    sc(ws_dcf, 40, 2, "x / %", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 40, 3, "=C28/G22", fmt=FMT_MULT, font=F_FORM, border=B_DATA)
    sc(ws_dcf, 40, 4, "Implied Exit x", font=F_NOTE, align=AL_CENTER, border=B_DATA)
    sc(ws_dcf, 40, 5, "=(E28*$E$4-G18)/(E28+G18)", fmt=FMT_PCT2, font=F_FORM, border=B_DATA)
    sc(ws_dcf, 40, 6, "Implied g", font=F_NOTE, align=AL_CENTER, border=B_DATA)

    style_section(ws_dcf, 42, 8, "3. SENSITIVITY ANALYSIS — WACC vs. TERMINAL GROWTH RATE (g) (IMPLIED SHARE PRICE, $)")
    sc(ws_dcf, 43, 2, "WACC \\ Terminal g", font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    g_offs = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offs = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, go in enumerate(g_offs):
        expr = "=$C$27" if go == 0 else f"=$C$27+({go:+.4f})"
        sc(ws_dcf, 43, 3 + j, expr, fmt=FMT_PCT2, font=F_COL, fill=TOTAL_FILL if go == 0 else SUBHDR_FILL, align=AL_CENTER, border=B_HDR)

    net_bridge_expr = "($C$32+$C$33+$C$34+$C$35)"
    for i, wo in enumerate(w_offs):
        r = 44 + i
        w_expr = "=$E$4" if wo == 0 else f"=$E$4+({wo:+.4f})"
        sc(ws_dcf, r, 2, w_expr, fmt=FMT_PCT2, font=F_COL, fill=TOTAL_FILL if wo == 0 else SUBHDR_FILL, align=AL_CENTER, border=B_BOX)
        for j, go in enumerate(g_offs):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=IF($B{r}<={cl}$43,"NM",'
                f'(SUMPRODUCT($C$18:$G$18,1/(1+$B{r})^$C$19:$G$19)'
                f'+($G$18*(1+{cl}$43)/($B{r}-{cl}$43))/(1+$B{r})^$G$19'
                f'+{net_bridge_expr})/$C$37)'
            )
            sc(ws_dcf, r, col, formula, fmt=FMT_DEC2,
               font=F_BOLD if is_center else F_FORM,
               fill=TOTAL_FILL if is_center else WHITE_FILL,
               align=AL_RIGHT, border=B_BOX)

    style_section(ws_dcf, 51, 8, "4. SENSITIVITY ANALYSIS — WACC vs. EXIT EV/EBITDA MULTIPLE (IMPLIED SHARE PRICE, $)")
    sc(ws_dcf, 52, 2, "WACC \\ Exit Mult.", font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    m_offs = [-1.0, -0.5, 0.0, 0.5, 1.0]
    for j, mo in enumerate(m_offs):
        expr = "=$E$27" if mo == 0 else f"=$E$27+({mo:+.1f})"
        sc(ws_dcf, 52, 3 + j, expr, fmt=FMT_MULT, font=F_COL, fill=TOTAL_FILL if mo == 0 else SUBHDR_FILL, align=AL_CENTER, border=B_HDR)

    for i, wo in enumerate(w_offs):
        r = 53 + i
        w_expr = "=$E$4" if wo == 0 else f"=$E$4+({wo:+.4f})"
        sc(ws_dcf, r, 2, w_expr, fmt=FMT_PCT2, font=F_COL, fill=TOTAL_FILL if wo == 0 else SUBHDR_FILL, align=AL_CENTER, border=B_BOX)
        for j, mo in enumerate(m_offs):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$18:$G$18,1/(1+$B{r})^$C$19:$G$19)'
                f'+($G$22*{cl}$52)/(1+$B{r})^$G$19'
                f'+{net_bridge_expr})/$C$37'
            )
            sc(ws_dcf, r, col, formula, fmt=FMT_DEC2,
               font=F_BOLD if is_center else F_FORM,
               fill=TOTAL_FILL if is_center else WHITE_FILL,
               align=AL_RIGHT, border=B_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Live Global Rigid Packaging Peers)
    # =========================================================================
    style_banner(
        ws_comps, 14,
        "BALL CORPORATION (NYSE: BALL) — GLOBAL RIGID PACKAGING COMPARABLE COMPANIES",
        "USD Millions, except per-share data & multiples | Live yfinance Market Data as of 2026-11-27 | Note: Sealed Air (SEE) excluded (delisted/acquired)"
    )
    comp_headers = [
        "Company", "Ticker", "Share Price", "Market Cap", "Total Debt", "Cash & STI", "Enterprise Value",
        "LTM Revenue", "LTM EBITDA", "Gross Margin", "EBITDA Margin", "EV / Rev (LTM)", "EV / EBITDA (LTM)", "Fwd P/E (NTM)"
    ]
    for ci, h in enumerate(comp_headers, 1):
        sc(ws_comps, 4, ci, h, font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)

    peer_order = ["CCK", "AMBP", "AMCR", "SLGN", "GPK", "SON", "OI", "PKG", "IP", "SW"]
    for idx, tkr in enumerate(peer_order):
        r = 5 + idx
        x = mp[tkr]
        px = round(float(x.get("previousClose") or x.get("lastClose")), 2)
        mcap = round((x.get("marketCap") or 0) / 1e6, 0)
        debt = round((x.get("totalDebt") or 0) / 1e6, 0)
        cash = round((x.get("totalCash") or 0) / 1e6, 0)
        rev = round((x.get("totalRevenue") or 0) / 1e6, 0)
        eb = round((x.get("ebitda") or 0) / 1e6, 0)
        gm = float(x.get("grossMargins") or 0)
        fpe = round(float(x.get("forwardPE") or 0), 2) if x.get("forwardPE") else None
        nm = x.get("shortName") or tkr
        src_c = f"Source: yfinance live feed as of 2026-11-27 close ({tkr})."

        sc(ws_comps, r, 1, nm, font=F_FORM, border=B_DATA)
        sc(ws_comps, r, 2, tkr, font=F_BOLD, align=AL_CENTER, border=B_DATA)
        sc(ws_comps, r, 3, px, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        sc(ws_comps, r, 4, mcap, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        sc(ws_comps, r, 5, debt, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        sc(ws_comps, r, 6, cash, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        sc(ws_comps, r, 7, f"=D{r}+E{r}-F{r}", fmt=FMT_CURR, font=F_FORM, border=B_DATA)
        sc(ws_comps, r, 8, rev, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        sc(ws_comps, r, 9, eb, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        sc(ws_comps, r, 10, gm, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        sc(ws_comps, r, 11, f'=IF(H{r}<=0,"NM",IFERROR(I{r}/H{r},"NM"))', fmt=FMT_PCT, font=F_FORM, border=B_DATA)
        sc(ws_comps, r, 12, f'=IF(H{r}<=0,"NM",IFERROR(G{r}/H{r},"NM"))', fmt=FMT_MULT2, font=F_FORM, border=B_DATA)
        sc(ws_comps, r, 13, f'=IF(I{r}<=0,"NM",IFERROR(G{r}/I{r},"NM"))', fmt=FMT_MULT2, font=F_FORM, border=B_DATA)
        sc(ws_comps, r, 14, fpe if fpe else "NM", fmt=FMT_MULT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)

    stat_rows = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE_3"),
        (18, "Median (Peer Benchmark)", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE_1"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        fl = TOTAL_FILL if r == 18 else STAT_FILL
        fnt = F_BOLD if r == 18 else F_FORM
        sc(ws_comps, r, 1, lbl, font=fnt, fill=fl, border=B_SUB if r == 18 else B_DATA)
        for col in range(2, 10):
            sc(ws_comps, r, col, "—", font=F_ITAL, fill=fl, align=AL_CENTER, border=B_SUB if r == 18 else B_DATA)
        for col, fmt in [(10, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT2), (13, FMT_MULT2), (14, FMT_MULT2)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE_3":
                f = f"=QUARTILE({cl}5:{cl}14,3)"
            elif fn == "QUARTILE_1":
                f = f"=QUARTILE({cl}5:{cl}14,1)"
            else:
                f = f"={fn}({cl}5:{cl}14)"
            sc(ws_comps, r, col, f, fmt=fmt, font=fnt, fill=fl, border=B_SUB if r == 18 else B_DATA)

    # Row 22: Ball Corporation Live Comparison Row (LTM Q3 26A is Col E on IS; FY27E is Col G on IS!)
    sc(ws_comps, 22, 1, "Ball Corporation (Subject — Live Model)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 2, "BALL", font=F_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    sc(ws_comps, 22, 3, "=WACC!$C$6", fmt=FMT_DEC2, font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 4, "=WACC!$C$13", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 5, "=WACC!$C$24", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 6, "=WACC!$C$37", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 7, "=WACC!$C$39", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 8, "='Income Statement'!E5", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 9, "='Income Statement'!E42", fmt=FMT_CURR, font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 10, "='Income Statement'!E9", fmt=FMT_PCT, font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 11, "=I22/H22", fmt=FMT_PCT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 12, "=G22/H22", fmt=FMT_MULT2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 13, "=G22/I22", fmt=FMT_MULT2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_comps, 22, 14, "=C22/'Income Statement'!G35", fmt=FMT_MULT2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)

    style_section(ws_comps, 24, 14, "PEER-IMPLIED VALUATION FOR BALL CORPORATION (APPLIED TO FY2027E ADJUSTED EBITDA)")
    sc(ws_comps, 25, 1, "Valuation Metric", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)
    sc(ws_comps, 25, 2, "BALL FY27E Metric", font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    sc(ws_comps, 25, 3, "Bear Mult.", font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    sc(ws_comps, 25, 4, "Base Mult.", font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    sc(ws_comps, 25, 5, "Bull Mult.", font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    sc(ws_comps, 25, 6, "Bear Implied Px", font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    sc(ws_comps, 25, 7, "Base Implied Px", font=F_COL, fill=TOTAL_FILL, align=AL_CENTER, border=B_HDR)
    sc(ws_comps, 25, 8, "Bull Implied Px", font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    ws_comps.merge_cells("I25:N25")
    sc(ws_comps, 25, 9, "Rationale for Applied Multiple vs. Global Rigid Packaging Peer Median (8.57x)", font=F_COL, fill=SUBHDR_FILL, border=B_HDR)

    bridge_wacc = "(-WACC!$C$24-WACC!$C$25-WACC!$C$36+WACC!$C$37+WACC!$C$38)"
    sc(ws_comps, 26, 1, "EV / FY2027E Adjusted EBITDA (Primary)", font=F_BOLD, border=B_DATA)
    sc(ws_comps, 26, 2, "='Income Statement'!G42", fmt=FMT_CURR, font=F_LINK_B, border=B_DATA)
    sc(ws_comps, 26, 3, 9.0, fmt=FMT_MULT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Bear 9.0x (~CCK/metal can peer average).")
    sc(ws_comps, 26, 4, 9.75, fmt=FMT_MULT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Base 9.75x (~1.2x premium to 10-peer median 8.57x & +0.6x over CCK 9.16x for #1 global aluminum can scale).")
    sc(ws_comps, 26, 5, 10.5, fmt=FMT_MULT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Bull 10.5x (consistent with AMCR 10.35x / premium rigid packaging compounder).")
    sc(ws_comps, 26, 6, f"=($B26*C26+{bridge_wacc})/WACC!$C$12", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    sc(ws_comps, 26, 7, f"=($B26*D26+{bridge_wacc})/WACC!$C$12", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_DATA)
    sc(ws_comps, 26, 8, f"=($B26*E26+{bridge_wacc})/WACC!$C$12", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    ws_comps.merge_cells("I26:N26")
    sc(ws_comps, 26, 9, "9.75x Base (+1.2x vs 10-peer median, +0.6x vs CCK) reflects #1 scale, pure-play aluminum ESG moat & buyback flywheel", font=F_NOTE, border=B_DATA)

    sc(ws_comps, 27, 1, "P / FY2027E Comparable Diluted EPS (Cross-Check)", font=F_FORM, border=B_DATA)
    sc(ws_comps, 27, 2, "='Income Statement'!G35", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_comps, 27, 3, 13.5, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Bear 13.5x (~CCK 13.6x / SW 13.5x).")
    sc(ws_comps, 27, 4, 15.0, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Base 15.0x (in line with BALL current 14.8x fwd P/E and AMBP 15.6x).")
    sc(ws_comps, 27, 5, 16.5, fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Bull 16.5x (approaching PKG 17.6x).")
    sc(ws_comps, 27, 6, "=$B27*C27", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    sc(ws_comps, 27, 7, "=$B27*D27", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    sc(ws_comps, 27, 8, "=$B27*E27", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    ws_comps.merge_cells("I27:N27")
    sc(ws_comps, 27, 9, "Cross-check only (0% direct weight; primary comps anchor is capital-structure-neutral EV/EBITDA)", font=F_NOTE, border=B_DATA)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50/25/25 Target Price, Football Field & Val_* Names)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "BALL CORPORATION (NYSE: BALL) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )
    style_section(ws_val, 4, 8, "1. HEADLINE RECOMMENDATION & MARKET SNAPSHOT")
    headline_items = [
        (5, "Company / Ticker", "Ball Corporation (NYSE: BALL)", None, F_BOLD, WHITE_FILL, "Report Date", "2026-11-30", None, F_INPUT),
        (6, "Valuation As-Of Date (Market Close)", "2026-11-27", None, F_INPUT, INPUT_FILL, "52-Week Price Range", "$46.65 - $69.58", None, F_INPUT),
        (7, "Current Share Price", "=WACC!$C$6", FMT_DEC2, F_LINK_B, WHITE_FILL, "Diluted Market Cap ($M)", "=WACC!$C$13", FMT_CURR, F_LINK_B),
        (8, "12-Month Price Target (Blended Raw)", "=F18", FMT_DEC2, F_BOLD, WHITE_FILL, "Current Enterprise Value ($M)", "=WACC!$C$39", FMT_CURR, F_LINK_B),
        (9, "12-Month Price Target (Rounded)", "=ROUND(C8*2,0)/2", FMT_DEC2, F_BOLD, TOTAL_FILL, "Dividend Yield (Annual $0.80)", "=0.80/C7", FMT_PCT, F_FORM),
        (10, "Implied 12-Month Price Return %", "=C9/C7-1", FMT_PCT, F_BOLD, TOTAL_FILL, "Implied Total Return (incl. Div.)", "=C10+G9", FMT_PCT, F_BOLD),
        (11, "Standardized Investment Rating", '=IF(C10>=0.15,"Buy",IF(C10<=-0.10,"Sell","Hold"))', None, F_BOLD, TOTAL_FILL, "Rating Thresholds", "Buy >= +15% | Hold -10% to +15% | Sell <= -10%", None, F_ITAL),
    ]
    for r, l1, v1, fmt1, fn1, fl1, l2, v2, fmt2, fn2 in headline_items:
        sc(ws_val, r, 1, l1, font=F_BOLD if fl1 == TOTAL_FILL else F_FORM, fill=fl1, border=B_DATA)
        sc(ws_val, r, 2, "$/sh" if fmt1 == FMT_DEC2 else ("%" if fmt1 == FMT_PCT else ""), font=F_ITAL, fill=fl1, align=AL_CENTER, border=B_DATA)
        sc(ws_val, r, 3, v1, fmt=fmt1, font=fn1, fill=fl1, align=AL_RIGHT if fmt1 else AL_CENTER, border=B_DATA)
        sc(ws_val, r, 4, "", fill=fl1, border=B_DATA)
        sc(ws_val, r, 5, l2, font=F_FORM, fill=WHITE_FILL, border=B_DATA)
        ws_val.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        sc(ws_val, r, 6, "", fill=WHITE_FILL, border=B_DATA)
        sc(ws_val, r, 7, v2, fmt=fmt2, font=fn2, fill=WHITE_FILL, align=AL_RIGHT if fmt2 else AL_CENTER, border=B_DATA)

    set_defined_name(wb, "Val_AsOfDate", "'Valuation Summary'!$C$6")
    set_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$C$8")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$C$9")
    set_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$C$10")

    style_section(ws_val, 13, 8, "2. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS (50% / 25% / 25%)")
    for ci, h in enumerate(["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied EV/FY27E EBITDA", "Notes"], 1):
        sc(ws_val, 14, ci, h, font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)

    sc(ws_val, 15, 1, "DCF — Perpetuity Growth (WACC 8.24%, g 2.50%, EOY)", font=F_BOLD, border=B_DATA)
    sc(ws_val, 15, 2, "=DCF!D47", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 15, 3, "=DCF!C38", fmt=FMT_DEC2, font=F_LINK_B, border=B_DATA)
    sc(ws_val, 15, 4, "=DCF!F45", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 15, 5, 0.50, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Primary intrinsic anchor: 50% weight.")
    sc(ws_val, 15, 6, "=C15*E15", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    sc(ws_val, 15, 7, "=(C15*WACC!$C$12+WACC!$C$24+WACC!$C$36-WACC!$C$37-WACC!$C$38)/'Income Statement'!G42", fmt=FMT_MULT, font=F_FORM, border=B_DATA)
    sc(ws_val, 15, 8, "Range: +/-50bps WACC & +/-50bps g", font=F_NOTE, border=B_DATA)

    sc(ws_val, 16, 1, "DCF — Exit Multiple (10.0x FY30E EBITDA, EOY)", font=F_BOLD, border=B_DATA)
    sc(ws_val, 16, 2, "=DCF!D56", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 16, 3, "=DCF!E38", fmt=FMT_DEC2, font=F_LINK_B, border=B_DATA)
    sc(ws_val, 16, 4, "=DCF!F54", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 16, 5, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Terminal exit-multiple anchor: 25% weight.")
    sc(ws_val, 16, 6, "=C16*E16", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    sc(ws_val, 16, 7, "=(C16*WACC!$C$12+WACC!$C$24+WACC!$C$36-WACC!$C$37-WACC!$C$38)/'Income Statement'!G42", fmt=FMT_MULT, font=F_FORM, border=B_DATA)
    sc(ws_val, 16, 8, "Range: +/-50bps WACC & +/-0.5x Exit", font=F_NOTE, border=B_DATA)

    sc(ws_val, 17, 1, "Global Rigid Packaging Comps (9.0x–10.5x FY27E EBITDA)", font=F_BOLD, border=B_DATA)
    sc(ws_val, 17, 2, "='Comparable Companies'!F26", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 17, 3, "='Comparable Companies'!G26", fmt=FMT_DEC2, font=F_LINK_B, border=B_DATA)
    sc(ws_val, 17, 4, "='Comparable Companies'!H26", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 17, 5, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Relative market anchor: 25% weight.")
    sc(ws_val, 17, 6, "=C17*E17", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    sc(ws_val, 17, 7, "='Comparable Companies'!D26", fmt=FMT_MULT, font=F_LINK, border=B_DATA)
    sc(ws_val, 17, 8, "10-peer median 8.57x; CCK 9.16x; AMCR 10.35x", font=F_NOTE, border=B_DATA)

    sc(ws_val, 18, 1, "Blended 12-Month Valuation (Weighted Average)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 18, 2, "=SUMPRODUCT(B15:B17,E15:E17)", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 18, 3, "=SUM(F15:F17)", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 18, 4, "=SUMPRODUCT(D15:D17,E15:E17)", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 18, 5, "=SUM(E15:E17)", fmt=FMT_PCT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 18, 6, "=SUM(F15:F17)", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 18, 7, "=(C18*WACC!$C$12+WACC!$C$24+WACC!$C$36-WACC!$C$37-WACC!$C$38)/'Income Statement'!G42", fmt=FMT_MULT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 18, 8, "Rounded Target = $C$9", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)

    sc(ws_val, 19, 1, "Memo Cross-Check: Forward P/E (13.5x–16.5x FY27E Comp EPS)", font=F_ITAL, border=B_DATA)
    sc(ws_val, 19, 2, "='Comparable Companies'!F27", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 19, 3, "='Comparable Companies'!G27", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 19, 4, "='Comparable Companies'!H27", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 19, 5, 0.00, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    sc(ws_val, 19, 6, "=C19*E19", fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    sc(ws_val, 19, 7, "N/A", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_val, 19, 8, "Cross-check only; aligns closely with blended target", font=F_NOTE, border=B_DATA)

    sc(ws_val, 20, 1, "Memo Cross-Check: 52-Week Trading Range (NYSE: BALL)", font=F_ITAL, border=B_DATA)
    sc(ws_val, 20, 2, 46.65, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: yfinance 52-week low as of 2026-11-27.")
    sc(ws_val, 20, 3, "=WACC!$C$6", fmt=FMT_DEC2, font=F_LINK, border=B_DATA)
    sc(ws_val, 20, 4, 69.58, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Source: yfinance 52-week high as of 2026-11-27.")
    sc(ws_val, 20, 5, 0.00, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    sc(ws_val, 20, 6, 0.0, fmt=FMT_DEC2, font=F_FORM, border=B_DATA)
    sc(ws_val, 20, 7, "N/A", font=F_ITAL, align=AL_CENTER, border=B_DATA)
    sc(ws_val, 20, 8, "Stock trades near top of 52W range (+43.7% off low)", font=F_NOTE, border=B_DATA)

    style_section(ws_val, 22, 8, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    for ci, h in enumerate(["Scenario", "Probability", "FY25A-30E Rev CAGR", "FY30E Adj. EBITDA Mgn", "Blended Target ($/sh)", "Implied Return %", "Weighted Contrib.", "Core Scenario Driver"], 1):
        sc(ws_val, 23, ci, h, font=F_COL, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)

    sc_summary = [
        (24, "Bear Case (Case = 1): Aluminum Tariff Drag & Multiple Compression", 0.25, bear_summary[0], bear_summary[1], bear_summary[2], "Stalled NA vols, margin squeeze, 9.0x exit"),
        (25, "Base Case (Case = 2): Pure-Play Compounding & Capital Return", 0.55, "=Scenarios!H91", "='Income Statement'!J43", "=C18", "3-4% vol growth, BBS lean, 10.0x exit / 9.75x comps"),
        (26, "Bull Case (Case = 3): Accelerated Substrate Shift & EM Ramp", 0.20, bull_summary[0], bull_summary[1], bull_summary[2], "4-6% vols, Baruth/India outperformance, 11.0x exit"),
    ]
    for r, lbl, prob, cagr, mgn, val_px, drv in sc_summary:
        is_base = (r == 25)
        fl = TOTAL_FILL if is_base else WHITE_FILL
        sc(ws_val, r, 1, lbl, font=F_BOLD if is_base else F_FORM, fill=fl, border=B_DATA)
        sc(ws_val, r, 2, prob, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="[ASSUMPTION] Scenario probability weight.")
        sc(ws_val, r, 3, cagr, fmt=FMT_PCT, font=F_LINK if is_base else F_INPUT, fill=fl if is_base else INPUT_FILL, border=B_DATA)
        sc(ws_val, r, 4, mgn, fmt=FMT_PCT, font=F_LINK if is_base else F_INPUT, fill=fl if is_base else INPUT_FILL, border=B_DATA)
        sc(ws_val, r, 5, val_px, fmt=FMT_DEC2, font=F_BOLD if is_base else F_INPUT, fill=fl if is_base else INPUT_FILL, border=B_DATA)
        sc(ws_val, r, 6, f"=E{r}/WACC!$C$6-1", fmt=FMT_PCT, font=F_BOLD if is_base else F_FORM, fill=fl, border=B_DATA)
        sc(ws_val, r, 7, f"=B{r}*E{r}", fmt=FMT_DEC2, font=F_BOLD if is_base else F_FORM, fill=fl, border=B_DATA)
        sc(ws_val, r, 8, drv, font=F_NOTE, fill=fl, border=B_DATA)

    sc(ws_val, 27, 1, "Probability-Weighted Expected Value (100%)", font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 27, 2, "=SUM(B24:B26)", fmt=FMT_PCT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 27, 3, "=SUMPRODUCT(B24:B26,C24:C26)", fmt=FMT_PCT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 27, 4, "=SUMPRODUCT(B24:B26,D24:D26)", fmt=FMT_PCT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 27, 5, "=SUM(G24:G26)", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 27, 6, "=E27/WACC!$C$6-1", fmt=FMT_PCT, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 27, 7, "=SUM(G24:G26)", fmt=FMT_DEC2, font=F_BOLD, fill=TOTAL_FILL, border=B_TOTAL)
    sc(ws_val, 27, 8, "Cross-checks cleanly against 50/25/25 Blended Target", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL)

    col_widths = {
        ws_rev: {1: 48, 2: 8, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 52},
        ws_is: {1: 50, 2: 8, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 52},
        ws_cf: {1: 50, 2: 8, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 52},
        ws_bs: {1: 48, 2: 8, 3: 12, 4: 12, 5: 13, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 52},
        ws_sc: {1: 52, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 16, 9: 20, 10: 20},
        ws_wacc: {1: 48, 2: 8, 3: 15, 4: 26, 5: 22, 6: 22},
        ws_dcf: {1: 48, 2: 16, 3: 14, 4: 16, 5: 14, 6: 16, 7: 14, 8: 38},
        ws_comps: {1: 30, 2: 9, 3: 11, 4: 12, 5: 11, 6: 11, 7: 13, 8: 12, 9: 12, 10: 11, 11: 12, 12: 12, 13: 13, 14: 12},
        ws_val: {1: 48, 2: 13, 3: 14, 4: 14, 5: 22, 6: 14, 7: 16, 8: 36},
    }
    for ws, cw in col_widths.items():
        for col_idx, width in cw.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = "C5"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def solve_and_build() -> None:
    """Two-pass exact scenario calibration: run Case 1 & Case 3 through LibreOffice, then embed exact numbers in Base Case Valuation Summary."""
    results = {}
    for c_num in (1, 3):
        tmp = Path(f"/tmp/ball_solve_case_{c_num}.xlsx")
        build_model(out_path=tmp, active_case=c_num)
        subprocess.run(
            ["python3", str(REPO_ROOT / "scripts" / "recalc_xlsx.py"), str(tmp), "45", "--in-place"],
            check=True, stdout=subprocess.DEVNULL,
        )
        wb = openpyxl.load_workbook(tmp, data_only=True)
        ws_is = wb["Income Statement"]
        ws_bs = wb["Balance Sheet"]
        ws_dcf = wb["DCF"]
        ws_comp = wb["Comparable Companies"]
        bs_chk = [round(ws_bs.cell(39, c).value or 0, 4) for c in range(3, 11)]
        assert all(abs(x) < 1e-3 for x in bs_chk), f"Case {c_num} BS check failed: {bs_chk}"
        rev_cagr = (ws_is["J5"].value / ws_is["D5"].value) ** (1 / 5) - 1
        ebm_30 = ws_is["J43"].value
        # Scenario-consistent blended 50/25/25 using Bear/Bull comps multiple (F26 for Bear, H26 for Bull)
        perp_px = ws_dcf["C38"].value
        exit_px = ws_dcf["E38"].value
        comp_px = ws_comp["F26"].value if c_num == 1 else ws_comp["H26"].value
        blended = 0.50 * perp_px + 0.25 * exit_px + 0.25 * comp_px
        results[c_num] = (round(rev_cagr, 4), round(ebm_30, 4), round(blended, 2))
        print(f"Verified Case {c_num}: BS=0.00 | Rev CAGR={rev_cagr*100:.2f}% | FY30E EBM={ebm_30*100:.2f}% | Perp=${perp_px:.2f} | Exit=${exit_px:.2f} | Comps=${comp_px:.2f} | Blended=${blended:.2f}")
        tmp.unlink(missing_ok=True)

    build_model(bear_summary=results[1], bull_summary=results[3], out_path=OUT_XLSX, active_case=2)
    print(f"Saved calibrated Base Case model to {OUT_XLSX}")


if __name__ == "__main__":
    solve_and_build()

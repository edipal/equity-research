#!/usr/bin/env python3
"""
Institutional 9-Tab Financial & Valuation Model Generator for Merck & Co., Inc. (NYSE: MRK)
Report Date: 2026-11-30 | Market Close As-Of: 2026-11-27 | SEC CIK: 0000310158

Tabs (9 canonical):
  1. Revenue Model         - 2 Segments (Pharmaceutical + Animal Health + Other), Franchise Build (2023A-2031E),
                             Geographic Breakdown (10-K Note 18), 0.00 Reconciliation Checks
  2. Income Statement      - Full GAAP P&L (2023A-2031E + LTM Q3'26), Core R&D vs. Recurring BD/IPR&D,
                             SBC strictly expensed, explicit separated GAAP-to-Non-GAAP & EBITDA memo
  3. Cash Flow Statement   - Full CFO / CFI / CFF + Levered FCF (= CFO - |CapEx|), Cash Tie-Out Check = 0.00
  4. Balance Sheet         - Full Assets / Liabilities / Equity + Roll-Forwards, Balance Check = 0.00, Credit Metrics
  5. Scenarios             - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull, named range 'Case')
  6. WACC                  - Gross-Cap WACC (E + D + P), ^TNX Rf, Blume Beta, 5.0% ERP, A1/A+ Kd
  7. DCF                   - 2027E-2031E Explicit UFCF (post-SBC, post-recurring BD), EOY Discounting,
                             Perpetuity & Exit Multiple TV, TSM Bridge, Dual 5x5 SUMPRODUCT Sensitivity Grids
  8. Comparable Companies  - 10 Global Large-Cap Biopharma Peers + MRK + Max/75th/Median/25th/Min + Implied Valuation
  9. Valuation Summary     - 50% DCF Perpetuity / 25% DCF Exit Multiple / 25% Comps, Bear/Base/Bull Matrix,
                             Football Field Inputs, Standardized Rating, Schema-Locked Val_* Defined Names
"""

from __future__ import annotations

from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------------------
# Paths & Constants
# ---------------------------------------------------------------------------
REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
OUT_PATH = REPO_ROOT / "research/companies/MRK/models/MRK_Financial_Model_2026-11-30.xlsx"
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

AS_OF_DATE = "2026-11-27"
REPORT_DATE = "2026-11-30"
AUTHOR = "Equity Research Draft"

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"

BLUE_TXT = "0000FF"   # Hardcoded historical actuals & assumption inputs
BLACK_TXT = "000000"  # Same-sheet formulas
GREEN_TXT = "008000"  # Cross-sheet links

F_BANNER = Font(name="Calibri", size=12, bold=True, color=WHITE)
F_SUB = Font(name="Calibri", size=10, italic=True, color="333333")
F_SEC = Font(name="Calibri", size=11, bold=True, color=WHITE)
F_HDR = Font(name="Calibri", size=10, bold=True, color=BLACK_TXT)
F_LABEL = Font(name="Calibri", size=10, bold=False, color=BLACK_TXT)
F_LABEL_B = Font(name="Calibri", size=10, bold=True, color=BLACK_TXT)
F_LABEL_I = Font(name="Calibri", size=9.5, italic=True, color="404040")
F_INPUT = Font(name="Calibri", size=10, bold=False, color=BLUE_TXT)
F_INPUT_B = Font(name="Calibri", size=10, bold=True, color=BLUE_TXT)
F_FORMULA = Font(name="Calibri", size=10, bold=False, color=BLACK_TXT)
F_FORMULA_B = Font(name="Calibri", size=10, bold=True, color=BLACK_TXT)
F_LINK = Font(name="Calibri", size=10, bold=False, color=GREEN_TXT)
F_LINK_B = Font(name="Calibri", size=10, bold=True, color=GREEN_TXT)
F_NOTE = Font(name="Calibri", size=9, italic=True, color="595959")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LBLUE = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_MBLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_LGREY = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color=NAVY)
DOUBLE_BOT = Side(border_style="double", color="000000")
TOP_THIN = Side(border_style="thin", color="000000")

B_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOT)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00"
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"


def set_cell(ws, row: int, col: int, val, font=F_FORMULA, fill=None, num_fmt=None,
             align="right", border=None, comment: str | None = None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if align == "left":
        c.alignment = Alignment(horizontal="left", vertical="center")
    elif align == "center":
        c.alignment = Alignment(horizontal="center", vertical="center")
    elif align == "wrap":
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    else:
        c.alignment = Alignment(horizontal="right", vertical="center")
    if border is not None:
        c.border = border
    if comment:
        c.comment = Comment(comment, AUTHOR)
    return c


def style_banner(ws, max_col: int, title: str, subtitle: str):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_LGREY
    c1 = ws.cell(1, 1, title)
    c1.font = F_BANNER
    c1.alignment = Alignment(horizontal="left", vertical="center")
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 18


def style_section(ws, row: int, max_col: int, title: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    c = ws.cell(row, 1, title)
    c.font = F_SEC
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[tuple[int, str]]):
    for col, txt in headers:
        c = ws.cell(row, col, txt)
        c.font = F_HDR
        c.fill = FILL_LBLUE
        c.alignment = Alignment(horizontal="center" if col > 1 else "left", vertical="center", wrap_text=True)
        c.border = B_HDR
    ws.row_dimensions[row].height = 24


def add_defined_name(wb, name: str, sheet_title: str, cell_ref: str):
    clean = f"'{sheet_title}'!{cell_ref}" if " " in sheet_title else f"{sheet_title}!{cell_ref}"
    dn = DefinedName(name=name, attr_text=clean)
    wb.defined_names[name] = dn


def configure_sheet(ws, col_widths: dict[int, float], freeze="B5"):
    ws.views.sheetView[0].showGridLines = True
    if freeze:
        ws.freeze_panes = freeze
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


# ---------------------------------------------------------------------------
# Main Builder
# ---------------------------------------------------------------------------
def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in exact initiating-coverage order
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

    # Shared period columns for Revenue Model, IS, CF, BS:
    # Col A (1): Line Item | Col B (2): Notes/Units | Col C..K (3..11): FY2023A..FY2031E | Col L (12): Blank | Col M (13): LTM Q3'26 / Q3'26A
    YEARS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    COL_Y = {y: 3 + i for i, y in enumerate(YEARS)}  # FY2023A=3(C), FY2024A=4(D), FY2025A=5(E), FY2026E=6(F) .. FY2031E=11(K)
    COL_LTM = 13  # Col M

    # =========================================================================
    # TAB 5: SCENARIOS (Populate FIRST so row coordinates are locked for links)
    # =========================================================================
    # Columns on Scenarios:
    # A: Driver / Metric | B: Case Selector / Units | C..H (3..8): FY2026E..FY2031E
    SC_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_banner(
        ws_sc, 9,
        "MERCK & CO., INC. (NYSE: MRK) — SCENARIO CONTROL & BEAR / BASE / BULL DRIVERS",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: {REPORT_DATE} | Market Close: {AS_OF_DATE} | USD Millions"
    )

    # Single workbook-wide Case selector at Scenarios!B4
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", F_LABEL_B, FILL_MBLUE, align="left")
    set_cell(ws_sc, 4, 2, 2, F_INPUT_B, FILL_MBLUE, FMT_INT, align="center",
             comment="Workbook-wide Case toggle: 1=Bear, 2=Base (default), 3=Bull [ASSUMPTION]")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', F_FORMULA_B, FILL_MBLUE, align="center")
    ws_sc.merge_cells("C4:E4")
    for cc in range(3, 6):
        ws_sc.cell(4, cc).fill = FILL_MBLUE
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv_case)
    dv_case.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Helper to write a scenario block of franchise revenues ($M) and margin/cost drivers
    # Each block has 19 rows of drivers (exact stride = 22 rows between Bear, Base, Bull)
    # Active Case block uses =CHOOSE(INT(Case), BearCell, BaseCell, BullCell)
    SCENARIO_DATA = {
        "BEAR": {
            # Franchise sales ($M) FY2026E-FY2031E — Bear: steeper Keytruda IV/SC IRA Part B MFP & biosimilar erosion, slower pipeline ramp
            "keytruda_iv":   [30500, 27600, 21200, 11800,  7800,  5200],
            "keytruda_qlex": [ 2150,  5400,  8200,  8800,  8400,  7600],
            "other_onc_ex":  [ 4150,  4450,  4250,  4050,  4000,  3950],
            "new_onc_pipe":  [    0,   250,  1050,  2400,  4000,  5600],
            "winrevair":     [ 2500,  3500,  4450,  5150,  5650,  6000],
            "ohtuvayre":     [  700,  1200,  1750,  2300,  2750,  3100],
            "new_cm_id":     [    0,   200,   900,  2000,  3300,  4600],
            "gardasil":      [ 5350,  5400,  5300,  4950,  4650,  4350],
            "new_vax_id":    [ 2380,  3000,  3550,  3800,  3850,  3950],
            "mat_vax":       [ 3950,  3900,  3820,  3750,  3680,  3600],
            "legacy_pharma": [ 7000,  5950,  5150,  4600,  4250,  4050],
            "ah_livestock":  [ 4220,  4430,  4650,  4860,  5080,  5310],
            "ah_companion":  [ 2600,  2730,  2860,  2990,  3130,  3270],
            "other_rev":     [  500,   480,   470,   460,   450,   450],
            # P&L / CF Drivers
            "gm_pct":        [0.740, 0.755, 0.754, 0.725, 0.720, 0.722],
            "sga_pct":       [0.168, 0.166, 0.165, 0.174, 0.172, 0.170],
            "core_rd_pct":   [0.242, 0.236, 0.236, 0.242, 0.242, 0.238],
            "bd_iprd_m":     [15100,  3500,  3500,  3600,  3600,  3600],
            "restruct_m":    [  750,   550,   400,   400,   350,   350],
            "tax_rate":      [0.360, 0.160, 0.160, 0.160, 0.160, 0.160],
            "capex_pct":     [0.060, 0.058, 0.056, 0.055, 0.055, 0.054],
            "g_term":        0.0125,
            "exit_mult":     10.5,
        },
        "BASE": {
            # Base: FY26E $67.1B (exact midpoint of $66.8-$67.3B guide!), Keytruda peaks $35.0B FY27E, trough -2.7% rev FY29E, inflects FY31E
            "keytruda_iv":   [30800, 28800, 23500, 14200,  9800,  6800],
            "keytruda_qlex": [ 2350,  6200, 10200, 11500, 11200, 10400],
            "other_onc_ex":  [ 4220,  4650,  4550,  4450,  4550,  4600],
            "new_onc_pipe":  [    0,   350,  1500,  3400,  5600,  7800],
            "winrevair":     [ 2580,  3850,  5100,  6200,  7050,  7650],
            "ohtuvayre":     [  730,  1350,  2150,  2950,  3650,  4200],
            "new_cm_id":     [    0,   300,  1250,  2850,  4750,  6600],
            "gardasil":      [ 5450,  5900,  6050,  5800,  5500,  5200],
            "new_vax_id":    [ 2430,  3250,  3950,  4350,  4450,  4600],
            "mat_vax":       [ 4000,  3980,  3950,  3900,  3850,  3800],
            "legacy_pharma": [ 7140,  6250,  5400,  4850,  4550,  4400],
            "ah_livestock":  [ 4250,  4540,  4830,  5120,  5430,  5760],
            "ah_companion":  [ 2650,  2840,  3030,  3210,  3400,  3600],
            "other_rev":     [  500,   500,   500,   500,   500,   500],
            # P&L / CF Drivers
            "gm_pct":        [0.745, 0.768, 0.773, 0.750, 0.746, 0.752],
            "sga_pct":       [0.168, 0.163, 0.158, 0.165, 0.162, 0.158],
            "core_rd_pct":   [0.240, 0.230, 0.226, 0.232, 0.230, 0.226],
            "bd_iprd_m":     [15100,  3000,  3000,  3000,  3000,  3000],
            "restruct_m":    [  720,   450,   300,   300,   300,   300],
            "tax_rate":      [0.370, 0.155, 0.155, 0.155, 0.155, 0.155],
            "capex_pct":     [0.059, 0.056, 0.055, 0.054, 0.053, 0.053],
            "g_term":        0.020,
            "exit_mult":     12.5,
        },
        "BULL": {
            # Bull: Strong 45%+ QLEX SC retention + muted IRA hit + strong sac-TMT, Winrevair, Ohtuvayre, Enlicitide, Tulisokibart
            "keytruda_iv":   [31000, 29600, 25200, 16800, 12200,  8800],
            "keytruda_qlex": [ 2480,  7000, 12000, 14200, 14400, 13600],
            "other_onc_ex":  [ 4260,  4800,  4850,  4900,  5050,  5200],
            "new_onc_pipe":  [    0,   500,  2100,  4600,  7400, 10200],
            "winrevair":     [ 2640,  4150,  5750,  7200,  8350,  9100],
            "ohtuvayre":     [  770,  1550,  2550,  3600,  4450,  5150],
            "new_cm_id":     [    0,   450,  1750,  3900,  6400,  8800],
            "gardasil":      [ 5550,  6250,  6550,  6500,  6350,  6200],
            "new_vax_id":    [ 2500,  3450,  4350,  4950,  5200,  5450],
            "mat_vax":       [ 4050,  4050,  4050,  4050,  4000,  4000],
            "legacy_pharma": [ 7250,  6400,  5650,  5150,  4850,  4700],
            "ah_livestock":  [ 4280,  4640,  5020,  5420,  5850,  6300],
            "ah_companion":  [ 2680,  2940,  3200,  3480,  3780,  4100],
            "other_rev":     [  500,   520,   530,   540,   550,   550],
            # P&L / CF Drivers
            "gm_pct":        [0.750, 0.776, 0.782, 0.768, 0.766, 0.772],
            "sga_pct":       [0.165, 0.159, 0.154, 0.156, 0.153, 0.150],
            "core_rd_pct":   [0.236, 0.224, 0.219, 0.221, 0.219, 0.215],
            "bd_iprd_m":     [15100,  2500,  2500,  2500,  2500,  2500],
            "restruct_m":    [  700,   350,   200,   200,   200,   200],
            "tax_rate":      [0.370, 0.150, 0.150, 0.150, 0.150, 0.150],
            "capex_pct":     [0.058, 0.054, 0.053, 0.052, 0.051, 0.051],
            "g_term":        0.025,
            "exit_mult":     14.0,
        },
    }

    DRIVER_ROWS = [
        ("keytruda_iv",   "KEYTRUDA (IV) Sales ($M)",                           FMT_USD),
        ("keytruda_qlex", "KEYTRUDA QLEX (Subcutaneous) Sales ($M)",            FMT_USD),
        ("other_onc_ex",  "Other Commercial Oncology (Lynparza/Lenvima/Welireg/Reblozyl) ($M)", FMT_USD),
        ("new_onc_pipe",  "New Oncology Pipeline (sac-TMT/Intismeran/MK-4208/ADCs) ($M)",       FMT_USD),
        ("winrevair",     "WINREVAIR (PAH) Sales ($M)",                         FMT_USD),
        ("ohtuvayre",     "OHTUVAYRE (COPD — Verona) Sales ($M)",               FMT_USD),
        ("new_cm_id",     "New CM/Immuno/ID Pipeline (Enlicitide/Tulisokibart/MK-1406) ($M)",   FMT_USD),
        ("gardasil",      "GARDASIL / GARDASIL 9 Sales ($M)",                   FMT_USD),
        ("new_vax_id",    "Growth Vaccines & ID (CAPVAXIVE/ENFLONSIA/PREVYMIS) ($M)",           FMT_USD),
        ("mat_vax",       "Mature Vaccines (ProQuad/MMR/Varivax/Vaxneuvance/RotaTeq) ($M)",     FMT_USD),
        ("legacy_pharma", "Legacy & Post-LOE Pharma (Januvia/Bridion/Lagevrio/Other) ($M)",     FMT_USD),
        ("ah_livestock",  "Animal Health — Livestock Sales ($M)",               FMT_USD),
        ("ah_companion",  "Animal Health — Companion Animal Sales ($M)",        FMT_USD),
        ("other_rev",     "Other Revenues (Mfg / Hedging / Out-Licensing) ($M)",FMT_USD),
        ("gm_pct",        "GAAP Gross Margin (% of Sales)",                     FMT_PCT),
        ("sga_pct",       "SG&A Expense (% of Sales)",                          FMT_PCT),
        ("core_rd_pct",   "Core Organic R&D Expense (% of Sales, incl. SBC)",   FMT_PCT),
        ("bd_iprd_m",     "Acquired IPR&D & Recurring BD Replenishment ($M)",   FMT_USD),
        ("restruct_m",    "Restructuring Costs ($M)",                           FMT_USD),
        ("tax_rate",      "Effective Income Tax Rate (%)",                      FMT_PCT),
        ("capex_pct",     "Capital Expenditures (% of Sales)",                  FMT_PCT),
    ]

    # Active Case Block at Rows 6..30 (Exact lookup map for downstream sheets!)
    style_section(ws_sc, 6, 9, "ACTIVE CASE DRIVERS (LIVE — CONTROLLED BY SCENARIOS!B4 'Case')")
    style_col_headers(ws_sc, 7, [(1, "Driver / Line Item"), (2, "Units")] + [(3 + i, y) for i, y in enumerate(SC_YEARS)] + [(9, "Notes")])

    ACTIVE_ROW = {}
    BEAR_START = 34
    BASE_START = 61
    BULL_START = 88

    # First write Bear / Base / Bull input blocks so we know exact rows
    BLOCK_STARTS = {"BEAR": BEAR_START, "BASE": BASE_START, "BULL": BULL_START}
    SC_TG_CELLS = {}
    SC_EM_CELLS = {}

    for sc_key, start_r in BLOCK_STARTS.items():
        case_num = {"BEAR": 1, "BASE": 2, "BULL": 3}[sc_key]
        style_section(ws_sc, start_r, 9, f"CASE {case_num}: {sc_key} CASE ASSUMPTIONS [ASSUMPTION]")
        style_col_headers(ws_sc, start_r + 1, [(1, "Driver / Line Item"), (2, "Units")] + [(3 + i, y) for i, y in enumerate(SC_YEARS)] + [(9, "Rationale")])
        d = SCENARIO_DATA[sc_key]
        for idx, (k, lbl, fmt) in enumerate(DRIVER_ROWS):
            r = start_r + 2 + idx
            set_cell(ws_sc, r, 1, lbl, F_LABEL, align="left")
            set_cell(ws_sc, r, 2, "% Sales" if fmt == FMT_PCT else "$M", F_LABEL_I, align="center")
            for ci, val in enumerate(d[k]):
                set_cell(ws_sc, r, 3 + ci, val, F_INPUT, FILL_LGREY, fmt,
                         comment=f"[ASSUMPTION] {sc_key} Case projection for {lbl} ({SC_YEARS[ci]}).")
            set_cell(ws_sc, r, 9, f"{sc_key} case driver [ASSUMPTION]", F_NOTE, align="left")
        # Terminal Growth & Exit Multiple at end of each block
        r_tg = start_r + 2 + len(DRIVER_ROWS)
        r_em = r_tg + 1
        set_cell(ws_sc, r_tg, 1, f"Terminal Growth Rate (g) — {sc_key}", F_LABEL_B, align="left")
        set_cell(ws_sc, r_tg, 2, "%", F_LABEL_I, align="center")
        set_cell(ws_sc, r_tg, 3, d["g_term"], F_INPUT_B, FILL_LGREY, FMT_PCT2,
                 comment=f"[ASSUMPTION] {sc_key} Case perpetuity terminal growth rate (<= long-term nominal GDP).")
        SC_TG_CELLS[sc_key] = f"C{r_tg}"

        set_cell(ws_sc, r_em, 1, f"Terminal Exit EV/EBITDA Multiple — {sc_key}", F_LABEL_B, align="left")
        set_cell(ws_sc, r_em, 2, "x", F_LABEL_I, align="center")
        set_cell(ws_sc, r_em, 3, d["exit_mult"], F_INPUT_B, FILL_LGREY, FMT_MULT,
                 comment=f"[ASSUMPTION] {sc_key} Case FY2031E exit EV/EBITDA cross-check multiple.")
        SC_EM_CELLS[sc_key] = f"C{r_em}"

    # Bind Bear/Base/Bull terminal growth named ranges for validate_dcf.py
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"${SC_TG_CELLS['BEAR'][0]}${SC_TG_CELLS['BEAR'][1:]}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"${SC_TG_CELLS['BASE'][0]}${SC_TG_CELLS['BASE'][1:]}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"${SC_TG_CELLS['BULL'][0]}${SC_TG_CELLS['BULL'][1:]}")

    # Now wire Active Case block (Rows 8..30) using live =CHOOSE(INT(Case), Bear, Base, Bull)
    for idx, (k, lbl, fmt) in enumerate(DRIVER_ROWS):
        r = 8 + idx
        ACTIVE_ROW[k] = r
        set_cell(ws_sc, r, 1, lbl, F_LABEL_B if "KEYTRUDA" in lbl or "WINREVAIR" in lbl else F_LABEL, align="left")
        set_cell(ws_sc, r, 2, "% Sales" if fmt == FMT_PCT else "$M", F_LABEL_I, align="center")
        for ci in range(len(SC_YEARS)):
            col_l = get_column_letter(3 + ci)
            rb = BEAR_START + 2 + idx
            rba = BASE_START + 2 + idx
            rbu = BULL_START + 2 + idx
            set_cell(ws_sc, r, 3 + ci, f"=CHOOSE(INT(Case),{col_l}{rb},{col_l}{rba},{col_l}{rbu})",
                     F_FORMULA, FILL_WHITE, fmt)
        set_cell(ws_sc, r, 9, "Active case live formula", F_NOTE, align="left")

    r_act_tg = 8 + len(DRIVER_ROWS)       # Row 29
    r_act_em = r_act_tg + 1               # Row 30
    ACTIVE_ROW["g_term"] = r_act_tg
    ACTIVE_ROW["exit_mult"] = r_act_em

    set_cell(ws_sc, r_act_tg, 1, "Active Terminal Growth Rate (g)", F_LABEL_B, FILL_MBLUE, align="left")
    set_cell(ws_sc, r_act_tg, 2, "%", F_LABEL_I, FILL_MBLUE, align="center")
    set_cell(ws_sc, r_act_tg, 3,
             f"=CHOOSE(INT(Case),{SC_TG_CELLS['BEAR']},{SC_TG_CELLS['BASE']},{SC_TG_CELLS['BULL']})",
             F_FORMULA_B, FILL_MBLUE, FMT_PCT2)

    set_cell(ws_sc, r_act_em, 1, "Active Terminal Exit EV/EBITDA Multiple", F_LABEL_B, FILL_MBLUE, align="left")
    set_cell(ws_sc, r_act_em, 2, "x", F_LABEL_I, FILL_MBLUE, align="center")
    set_cell(ws_sc, r_act_em, 3,
             f"=CHOOSE(INT(Case),{SC_EM_CELLS['BEAR']},{SC_EM_CELLS['BASE']},{SC_EM_CELLS['BULL']})",
             F_FORMULA_B, FILL_MBLUE, FMT_MULT)

    # =========================================================================
    # TAB 1: REVENUE MODEL (2023A-2031E + LTM Q3'26 Memo)
    # =========================================================================
    style_banner(
        ws_rev, 13,
        "MERCK & CO., INC. (NYSE: MRK) — SEGMENT, FRANCHISE & GEOGRAPHIC REVENUE MODEL",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2025 10-K (filed 2026-02-24) & Q3 2026 10-Q (filed 2026-11-04)"
    )

    style_section(ws_rev, 4, 13, "SECTION A: REVENUE BY REPORTING SEGMENT & KEY PRODUCT FRANCHISES (USD Millions)")
    style_col_headers(ws_rev, 5, [(1, "Segment / Franchise"), (2, "LOE / Basis")] +
                      [(3 + i, y) for i, y in enumerate(YEARS)] + [(12, ""), (13, "LTM Q3'26")])

    # Historicals exact to $1M from FY2025 10-K Note 18 + Q3 2026 10-Q Note 15 (LTM = FY25 + 9M26 - 9M25)
    # Verify 2023A/2024A/2025A Pharma total = 53,583 / 57,400 / 58,142; AH = 5,625 / 5,877 / 6,354; Other = 907 / 891 / 515
    # Exact LTM Q3'26 (= FY25 + 9M26 - 9M25):
    #   Total = 65011 + 50978 - 48611 = 67378
    #   Pharma = 58142 + 45377 - 43299 = 60220
    #   AH = 6354 + 5243 - 4849 = 6748 (Livestock: 3896+3154-2909=4141; Companion: 2458+2089-1940=2607)
    #   Other = 515 + 358 - 463 = 410
    #   Keytruda IV: 31641 + 23581 - 23303 = 31919 | Keytruda Qlex: 40 + 1420 - 5 = 1455
    #   Other Comm Onc (Lynparza+Lenvima+Welireg+Reblozyl):
    #     FY25: 1450+1053+716+525=3744 | 9M26: 1059+826+776+448=3109 | 9M25: 1061+781+496+361=2699 -> LTM=4154
    #     FY24: 1311+1010+509+371=3201 | FY23: 1199+960+218+212=2589
    #   Winrevair: FY23=0, FY24=419, FY25=1443 | LTM = 1443 + 1808 - 976 = 2275
    #   Ohtuvayre: FY23=0, FY24=0, FY25=178 | LTM = 178 + 519 - 0 = 697
    #   Gardasil: FY23=8886, FY24=8583, FY25=5233 | LTM = 5233 + 4232 - 4202 = 5263
    #   Growth Vax & ID (Capvaxive + Enflonsia + Prevymis):
    #     FY23: 0+0+605=605 | FY24: 97+0+785=882 | FY25: 759+79+978=1816 (note Enflonsia 9M25=79 in Other Pharma -> isolate 79 in FY25 or keep 1737 + 79 = 1816; let's check FY25 Other Pharma plug!)
    #     Wait: FY25 Pharma = 58142. Let's compute Legacy/Other Pharma EXACT plug for each historical year so SUM == exact 10-K Pharma!
    hist_pharma = {
        "keytruda_iv":   [25011, 29482, 31641, 31919],
        "keytruda_qlex": [    0,     0,    40,  1455],
        "other_onc_ex":  [ 2589,  3201,  3744,  4154],
        "new_onc_pipe":  [    0,     0,     0,     0],
        "winrevair":     [    0,   419,  1443,  2275],
        "ohtuvayre":     [    0,     0,   178,   697],
        "new_cm_id":     [    0,     0,     0,     0],
        "gardasil":      [ 8886,  8583,  5233,  5263],
        "new_vax_id":    [  605,   882,  1816,  2248],  # Capvaxive + Prevymis + Enflonsia (FY25: 759+978+79; LTM: 867+1191+190)
        "mat_vax":       [ 4214,  4267,  4115,  3985],  # ProQuad/MMR/Varivax + Vaxneuvance + RotaTeq + Pneumovax
    }
    pharma_totals = [53583, 57400, 58142, 60220]
    hist_pharma["legacy_pharma"] = [
        pharma_totals[i] - sum(hist_pharma[k][i] for k in hist_pharma)
        for i in range(4)
    ]
    # Check: FY23=12278, FY24=10566, FY25=9932, LTM=8224 (Januvia/Janumet, Bridion, Lagevrio, Adempas/Verquvo, Zerbaxa, Delstrigo, Isentress, Dificid, Simponi/Remicade, Koselugo, Other Pharma)

    hist_ah = {
        "ah_livestock": [3337, 3462, 3896, 4141],
        "ah_companion": [2288, 2415, 2458, 2607],
    }
    hist_other = [907, 891, 515, 410]

    REV_ROWS = {}
    r = 6
    # Pharmaceutical header row
    set_cell(ws_rev, r, 1, "PHARMACEUTICAL SEGMENT", F_LABEL_B, FILL_LGREY, align="left")
    ws_rev.merge_cells(start_row=r, start_column=1, end_row=r, end_column=13)
    for cc in range(1, 14):
        ws_rev.cell(r, cc).fill = FILL_LGREY
    r += 1

    pharma_meta = [
        ("keytruda_iv",   "  KEYTRUDA (IV)",                                        "U.S. LOE 2028 / EU 2031"),
        ("keytruda_qlex", "  KEYTRUDA QLEX (Subcutaneous — Alteogen)",              "U.S. Patent 2043"),
    ]
    for k, lbl, note in pharma_meta:
        REV_ROWS[k] = r
        set_cell(ws_rev, r, 1, lbl, F_LABEL, align="left")
        set_cell(ws_rev, r, 2, note, F_LABEL_I, align="left")
        for i in range(3):
            set_cell(ws_rev, r, 3 + i, hist_pharma[k][i], F_INPUT, FILL_LGREY, FMT_USD,
                     comment="Source: Merck FY2025 Form 10-K (Note 18), filed 2026-02-24.")
        for i in range(6):
            sc_col = get_column_letter(3 + i)
            set_cell(ws_rev, r, 6 + i, f"=Scenarios!{sc_col}{ACTIVE_ROW[k]}", F_LINK, FILL_WHITE, FMT_USD)
        set_cell(ws_rev, r, COL_LTM, hist_pharma[k][3], F_INPUT, FILL_LGREY, FMT_USD,
                 comment="Source: LTM Q3 2026 = FY2025 10-K + 9M 2026 10-Q - 9M 2025 10-Q.")
        r += 1

    # Memo Subtotal: Combined KEYTRUDA Franchise & % of Total Sales
    R_KEY_TOT = r
    REV_ROWS["keytruda_total"] = R_KEY_TOT
    set_cell(ws_rev, r, 1, "  Subtotal: Combined KEYTRUDA Franchise (IV + QLEX)", F_LABEL_B, FILL_WHITE, align="left", border=B_SUBTOTAL)
    set_cell(ws_rev, r, 2, "Core Oncology Cliff", F_LABEL_I, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_rev, r, col, f"=SUM({cl}{REV_ROWS['keytruda_iv']}:{cl}{REV_ROWS['keytruda_qlex']})",
                 F_FORMULA_B, FILL_WHITE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    R_KEY_PCT = r
    set_cell(ws_rev, r, 1, "    % of Consolidated Sales", F_LABEL_I, align="left")
    set_cell(ws_rev, r, 2, "Concentration", F_LABEL_I, align="left")
    # formula filled after R_TOT_REV is assigned
    r += 1

    pharma_rest = [
        ("other_onc_ex",  "  Other Commercial Oncology (Lynparza, Lenvima, Welireg, Reblozyl)", "Welireg U.S. 2035"),
        ("new_onc_pipe",  "  New Oncology Pipeline (sac-TMT, Intismeran, MK-4208, ADCs)",       "2027E-2031E Launches"),
        ("winrevair",     "  WINREVAIR (sotatercept — PAH)",                                    "U.S. Biol. Excl. 2036"),
        ("ohtuvayre",     "  OHTUVAYRE (ensifentrine — COPD, Verona)",                          "U.S. Patent 2035"),
        ("new_cm_id",     "  New CM/Immuno/ID Pipeline (Enlicitide, Tulisokibart, MK-1406)",    "2027E-2031E Launches"),
        ("gardasil",      "  GARDASIL / GARDASIL 9 (HPV Vaccine)",                              "U.S. 2028 / EU 2030"),
        ("new_vax_id",    "  Growth Vaccines & ID (CAPVAXIVE, ENFLONSIA, PREVYMIS)",            "2029-2039 Exclusivity"),
        ("mat_vax",       "  Mature Pediatric/Adult Vaccines (ProQuad, MMR, Varivax, RotaTeq)", "Durable Annuity"),
        ("legacy_pharma", "  Legacy & Post-LOE Pharma (Januvia, Bridion, Lagevrio, Other)",     "Januvia/Bridion '26 LOE"),
    ]
    for k, lbl, note in pharma_rest:
        REV_ROWS[k] = r
        set_cell(ws_rev, r, 1, lbl, F_LABEL, align="left")
        set_cell(ws_rev, r, 2, note, F_LABEL_I, align="left")
        for i in range(3):
            set_cell(ws_rev, r, 3 + i, hist_pharma[k][i], F_INPUT, FILL_LGREY, FMT_USD,
                     comment="Source: Merck FY2025 Form 10-K (Note 18), filed 2026-02-24.")
        for i in range(6):
            sc_col = get_column_letter(3 + i)
            set_cell(ws_rev, r, 6 + i, f"=Scenarios!{sc_col}{ACTIVE_ROW[k]}", F_LINK, FILL_WHITE, FMT_USD)
        set_cell(ws_rev, r, COL_LTM, hist_pharma[k][3], F_INPUT, FILL_LGREY, FMT_USD,
                 comment="Source: LTM Q3 2026 = FY2025 10-K + 9M 2026 10-Q - 9M 2025 10-Q.")
        r += 1

    R_PHARMA_TOT = r
    REV_ROWS["pharma_total"] = R_PHARMA_TOT
    set_cell(ws_rev, r, 1, "Total Pharmaceutical Segment Sales", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    set_cell(ws_rev, r, 2, "Segment 1 (~89%)", F_LABEL_I, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        # Sum Keytruda Subtotal + remaining pharma lines (avoiding double counting IV/QLEX!)
        set_cell(ws_rev, r, col, f"={cl}{R_KEY_TOT}+SUM({cl}{REV_ROWS['other_onc_ex']}:{cl}{REV_ROWS['legacy_pharma']})",
                 F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    R_PHARMA_YOY = r
    set_cell(ws_rev, r, 1, "  Pharmaceutical YoY Growth (%)", F_LABEL_I, align="left")
    for col in range(4, 12):
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, r, col, f"=IFERROR(({cl}{R_PHARMA_TOT}/{prev}{R_PHARMA_TOT})-1,0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 1

    # Animal Health Segment
    set_cell(ws_rev, r, 1, "ANIMAL HEALTH SEGMENT", F_LABEL_B, FILL_LGREY, align="left")
    ws_rev.merge_cells(start_row=r, start_column=1, end_row=r, end_column=13)
    for cc in range(1, 14):
        ws_rev.cell(r, cc).fill = FILL_LGREY
    r += 1

    for k, lbl, note in [
        ("ah_livestock", "  Livestock (Poultry, Cattle, Swine, Aqua / Elanco / TARGAN)", "Non-LOE Compounder"),
        ("ah_companion", "  Companion Animal (Bravecto, Numelvi, Vaccines)",             "High-Margin Pet"),
    ]:
        REV_ROWS[k] = r
        set_cell(ws_rev, r, 1, lbl, F_LABEL, align="left")
        set_cell(ws_rev, r, 2, note, F_LABEL_I, align="left")
        for i in range(3):
            set_cell(ws_rev, r, 3 + i, hist_ah[k][i], F_INPUT, FILL_LGREY, FMT_USD,
                     comment="Source: Merck FY2025 Form 10-K (Note 18), filed 2026-02-24.")
        for i in range(6):
            sc_col = get_column_letter(3 + i)
            set_cell(ws_rev, r, 6 + i, f"=Scenarios!{sc_col}{ACTIVE_ROW[k]}", F_LINK, FILL_WHITE, FMT_USD)
        set_cell(ws_rev, r, COL_LTM, hist_ah[k][3], F_INPUT, FILL_LGREY, FMT_USD,
                 comment="Source: LTM Q3 2026 = FY2025 10-K + 9M 2026 10-Q - 9M 2025 10-Q.")
        r += 1

    R_AH_TOT = r
    REV_ROWS["ah_total"] = R_AH_TOT
    set_cell(ws_rev, r, 1, "Total Animal Health Segment Sales", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    set_cell(ws_rev, r, 2, "Segment 2 (~10%)", F_LABEL_I, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_rev, r, col, f"=SUM({cl}{REV_ROWS['ah_livestock']}:{cl}{REV_ROWS['ah_companion']})",
                 F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    R_AH_YOY = r
    set_cell(ws_rev, r, 1, "  Animal Health YoY Growth (%)", F_LABEL_I, align="left")
    for col in range(4, 12):
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, r, col, f"=IFERROR(({cl}{R_AH_TOT}/{prev}{R_AH_TOT})-1,0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 1

    # Other Revenues
    R_OTHER_REV = r
    REV_ROWS["other_rev"] = R_OTHER_REV
    set_cell(ws_rev, r, 1, "Other Revenues (3rd-Party Mfg, Hedging, Out-Licensing)", F_LABEL, align="left")
    set_cell(ws_rev, r, 2, "Corporate / Other", F_LABEL_I, align="left")
    for i in range(3):
        set_cell(ws_rev, r, 3 + i, hist_other[i], F_INPUT, FILL_LGREY, FMT_USD,
                 comment="Source: Merck FY2025 Form 10-K (Note 18), filed 2026-02-24.")
    for i in range(6):
        sc_col = get_column_letter(3 + i)
        set_cell(ws_rev, r, 6 + i, f"=Scenarios!{sc_col}{ACTIVE_ROW['other_rev']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_rev, r, COL_LTM, hist_other[3], F_INPUT, FILL_LGREY, FMT_USD,
             comment="Source: LTM Q3 2026 = FY2025 10-K + 9M 2026 10-Q - 9M 2025 10-Q.")
    r += 1

    # Total Consolidated Sales
    R_TOT_REV = r
    REV_ROWS["total_sales"] = R_TOT_REV
    set_cell(ws_rev, r, 1, "TOTAL CONSOLIDATED SALES", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_rev, r, 2, "Exact 10-K Tie-Out", F_LABEL_I, FILL_MBLUE, align="left", border=B_TOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_rev, r, col, f"={cl}{R_PHARMA_TOT}+{cl}{R_AH_TOT}+{cl}{R_OTHER_REV}",
                 F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    r += 1

    # Backfill Keytruda % of Consolidated Sales
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_rev, R_KEY_PCT, col, f"=IFERROR({cl}{R_KEY_TOT}/{cl}{R_TOT_REV},0)", F_LABEL_I, num_fmt=FMT_PCT)

    R_TOT_YOY = r
    set_cell(ws_rev, r, 1, "  Consolidated Sales YoY Growth (%)", F_LABEL_B, align="left")
    for col in range(4, 12):
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, r, col, f"=IFERROR(({cl}{R_TOT_REV}/{prev}{R_TOT_REV})-1,0)", F_FORMULA_B, num_fmt=FMT_PCT)
    r += 1

    # Memo: Non-Keytruda Replacement Portfolio Sales & Growth
    R_EX_KEY = r
    set_cell(ws_rev, r, 1, "  Memo: Total Revenue Ex-KEYTRUDA Franchise ($M)", F_LABEL_B, FILL_LGREY, align="left")
    set_cell(ws_rev, r, 2, "Post-2028 Bridge", F_LABEL_I, FILL_LGREY, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_rev, r, col, f"={cl}{R_TOT_REV}-{cl}{R_KEY_TOT}", F_FORMULA_B, FILL_LGREY, FMT_USD)
    r += 1

    set_cell(ws_rev, r, 1, "    Ex-KEYTRUDA Revenue YoY Growth (%)", F_LABEL_I, align="left")
    for col in range(4, 12):
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, r, col, f"=IFERROR(({cl}{R_EX_KEY}/{prev}{R_EX_KEY})-1,0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 2

    # SECTION B: GEOGRAPHIC REVENUE BREAKDOWN (Exact 10-K Note 18)
    style_section(ws_rev, r, 13, "SECTION B: CONSOLIDATED SALES BY GEOGRAPHY (10-K Note 18 — USD Millions)")
    r += 1
    style_col_headers(ws_rev, r, [(1, "Geographic Region"), (2, "Mix Driver")] +
                      [(3 + i, y) for i, y in enumerate(YEARS)] + [(12, ""), (13, "LTM Q3'26")])
    r += 1

    # Exact FY2023-FY2025 from FY2025 10-K Note 18 (p.132):
    # US: 28480, 32277, 36510 | EMEA: 13254, 14041, 14580 | LatAm: 3086, 3459, 3410 | APAC ex-JP/CN: 3225, 3058, 2983 | Japan: 3164, 3280, 2711 | China: 6802, 5494, 1939 | Other: 2104, 2559, 2878
    # LTM Q3'26 US = 36510 + 29146 - 27371 = 38285; Int'l = 29093 (broken proportionally per Q3'26 8-K Table 3c)
    geo_hist = [
        ("United States",                [28480, 32277, 36510, 38285], [0.575, 0.580, 0.575, 0.545, 0.535, 0.530]),
        ("Europe, Middle East & Africa", [13254, 14041, 14580, 15435], [0.225, 0.222, 0.225, 0.238, 0.242, 0.244]),
        ("Latin America",                [ 3086,  3459,  3410,  3520], [0.052, 0.052, 0.053, 0.056, 0.057, 0.058]),
        ("Asia Pacific (ex-Japan/China)",[ 3225,  3058,  2983,  3105], [0.046, 0.046, 0.047, 0.050, 0.052, 0.053]),
        ("Japan",                        [ 3164,  3280,  2711,  2425], [0.036, 0.035, 0.035, 0.038, 0.039, 0.039]),
        ("China",                        [ 6802,  5494,  1939,  1638], [0.025, 0.026, 0.028, 0.033, 0.035, 0.036]),
        ("Other (Canada & Misc.)",       [ 2104,  2559,  2878,  2970], [0.041, 0.039, 0.037, 0.040, 0.040, 0.040]),  # sums exactly to 1.000
    ]
    # Place Geo Mix % assumption rows cleanly below geo total or inline: let's put Geo % share table right below!
    geo_start = r
    for idx_g, (gname, gvals, gmix) in enumerate(geo_hist):
        set_cell(ws_rev, r, 1, gname, F_LABEL, align="left")
        set_cell(ws_rev, r, 2, "10-K Note 18", F_LABEL_I, align="left")
        for i in range(3):
            set_cell(ws_rev, r, 3 + i, gvals[i], F_INPUT, FILL_LGREY, FMT_USD,
                     comment="Source: Merck FY2025 Form 10-K (Note 18 Geographic Sales), filed 2026-02-24.")
        # Forecast cells reference geo mix table below (start at geo_mix_start)
        set_cell(ws_rev, r, COL_LTM, gvals[3], F_INPUT, FILL_LGREY, FMT_USD,
                 comment="Source: Q3 2026 8-K Table 3b/3c & FY2025 10-K LTM bridge.")
        r += 1
    geo_end = r - 1

    R_GEO_TOT = r
    set_cell(ws_rev, r, 1, "TOTAL REVENUE BY GEOGRAPHY", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_rev, r, 2, "Geo Sum", F_LABEL_I, FILL_MBLUE, align="left", border=B_TOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_rev, r, col, f"=SUM({cl}{geo_start}:{cl}{geo_end})", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    r += 1

    R_GEO_CHK = r
    set_cell(ws_rev, r, 1, "Reconciliation Check (Geography - Segment Total = 0.00)", F_LABEL_B, FILL_MBLUE, align="left")
    set_cell(ws_rev, r, 2, "Must = 0", F_LABEL_I, FILL_MBLUE, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_rev, r, col, f"=ROUND({cl}{R_GEO_TOT}-{cl}{R_TOT_REV},2)", F_FORMULA_B, FILL_MBLUE, FMT_DEC2)
    r += 2

    # Geo Mix % Drivers (for FY2026E-FY2031E; historicals computed as formulas)
    set_cell(ws_rev, r, 1, "Geographic Revenue Mix (% of Total Sales)", F_LABEL_B, FILL_LBLUE, align="left")
    ws_rev.merge_cells(start_row=r, start_column=1, end_row=r, end_column=13)
    for cc in range(1, 14):
        ws_rev.cell(r, cc).fill = FILL_LBLUE
    r += 1
    geo_mix_start = r
    for idx_g, (gname, gvals, gmix) in enumerate(geo_hist):
        gr = geo_start + idx_g
        set_cell(ws_rev, r, 1, f"  {gname} (%)", F_LABEL, align="left")
        set_cell(ws_rev, r, 2, "% Mix", F_LABEL_I, align="left")
        for i in range(3):
            cl = get_column_letter(3 + i)
            set_cell(ws_rev, r, 3 + i, f"=IFERROR({cl}{gr}/{cl}{R_TOT_REV},0)", F_FORMULA, num_fmt=FMT_PCT)
        for i in range(6):
            col = 6 + i
            cl = get_column_letter(col)
            if idx_g < len(geo_hist) - 1:
                set_cell(ws_rev, r, col, gmix[i], F_INPUT, FILL_LGREY, FMT_PCT,
                         comment=f"[ASSUMPTION] Geographic share of total sales reflecting U.S. 2028 Keytruda LOE & EMEA/EM expansion.")
            else:
                # Residual = 1 - SUM(other regions) so mix ALWAYS sums to 100.0%
                set_cell(ws_rev, r, col, f"=1-SUM({cl}{geo_mix_start}:{cl}{r-1})", F_FORMULA, FILL_WHITE, FMT_PCT)
            # Wire the dollar cell above!
            set_cell(ws_rev, gr, col, f"={cl}{R_TOT_REV}*{cl}{r}", F_FORMULA, FILL_WHITE, FMT_USD)
        cl_ltm = get_column_letter(COL_LTM)
        set_cell(ws_rev, r, COL_LTM, f"=IFERROR({cl_ltm}{gr}/{cl_ltm}{R_TOT_REV},0)", F_FORMULA, num_fmt=FMT_PCT)
        r += 1

    # =========================================================================
    # TAB 2: INCOME STATEMENT (2023A-2031E + LTM Q3'26 Memo)
    # =========================================================================
    style_banner(
        ws_is, 13,
        "MERCK & CO., INC. (NYSE: MRK) — CONSOLIDATED STATEMENT OF INCOME (GAAP & NON-GAAP MEMO)",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | SBC strictly expensed in GAAP EBIT"
    )
    style_section(ws_is, 4, 13, "CONSOLIDATED INCOME STATEMENT (GAAP BASIS)")
    style_col_headers(ws_is, 5, [(1, "Line Item ($M, except EPS)"), (2, "Basis / Notes")] +
                      [(3 + i, y) for i, y in enumerate(YEARS)] + [(12, ""), (13, "LTM Q3'26")])

    IS = {}
    r = 6
    # Row 6: Total Revenue (green link from Revenue Model)
    IS["rev"] = r
    set_cell(ws_is, r, 1, "Total Revenue (Sales)", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    set_cell(ws_is, r, 2, "Revenue Model Link", F_LABEL_I, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"='Revenue Model'!{cl}{R_TOT_REV}", F_LINK_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    IS["rev_yoy"] = r
    set_cell(ws_is, r, 1, "  YoY Revenue Growth (%)", F_LABEL_I, align="left")
    for col in range(4, 12):
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_is, r, col, f"=IFERROR(({cl}{IS['rev']}/{prev}{IS['rev']})-1,0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 1

    # Cost of Sales (incl. intangible amortization & restructuring COGS per GAAP 10-K)
    # Exact 10-K: FY23=16126, FY24=15193, FY25=16382 | LTM Q3'26 = 16382 + 13482 - 10831 = 19033
    IS["cogs"] = r
    set_cell(ws_is, r, 1, "Cost of Sales (incl. Intangible Amortization)", F_LABEL, align="left")
    set_cell(ws_is, r, 2, "GAAP 10-K", F_LABEL_I, align="left")
    for i, v in enumerate([16126, 15193, 16382]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Income Statement), filed 2026-02-24.")
    for i in range(6):
        col = 6 + i
        cl, sc_col = get_column_letter(col), get_column_letter(3 + i)
        set_cell(ws_is, r, col, f"={cl}{IS['rev']}*(1-Scenarios!{sc_col}{ACTIVE_ROW['gm_pct']})", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_is, r, COL_LTM, 19033, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (16,382) + 9M26 (13,482) - 9M25 (10,831).")
    r += 1

    # Gross Profit & Margin
    IS["gp"] = r
    set_cell(ws_is, r, 1, "Gross Profit", F_LABEL_B, FILL_WHITE, align="left", border=B_SUBTOTAL)
    set_cell(ws_is, r, 2, "GAAP", F_LABEL_I, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['rev']}-{cl}{IS['cogs']}", F_FORMULA_B, FILL_WHITE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    IS["gm"] = r
    set_cell(ws_is, r, 1, "  Gross Margin (%)", F_LABEL_I, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"=IFERROR({cl}{IS['gp']}/{cl}{IS['rev']},0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 1

    # SG&A (incl. SBC embedded per GAAP)
    # Exact 10-K: FY23=10504, FY24=10816, FY25=10733 | LTM Q3'26 = 10733 + 8491 - 7835 = 11389
    IS["sga"] = r
    set_cell(ws_is, r, 1, "Selling, General & Administrative (SG&A)", F_LABEL, align="left")
    set_cell(ws_is, r, 2, "Incl. SBC", F_LABEL_I, align="left")
    for i, v in enumerate([10504, 10816, 10733]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Income Statement), filed 2026-02-24.")
    for i in range(6):
        col = 6 + i
        cl, sc_col = get_column_letter(col), get_column_letter(3 + i)
        set_cell(ws_is, r, col, f"={cl}{IS['rev']}*Scenarios!{sc_col}{ACTIVE_ROW['sga_pct']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_is, r, COL_LTM, 11389, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (10,733) + 9M26 (8,491) - 9M25 (7,835).")
    r += 1

    # Core Organic R&D vs. Acquired IPR&D & Recurring BD Replenishment -> Total GAAP R&D
    # Historical GAAP R&D: FY23=30531 (incl. $16,950M BD/IPR&D — Prometheus $10.2B + Daiichi $5.5B + Imago $1.2B -> Core R&D $13,581M)
    #                      FY24=17938 (incl. $3,500M BD/IPR&D — EyeBio/Harpoon/Curon/LaNova -> Core R&D $14,438M)
    #                      FY25=15789 (incl. $500M BD/IPR&D — LaNova $300M + Hengrui $200M -> Core R&D $15,289M)
    #                      LTM Q3'26 = 15789 + 26871 - 11903 = 30757 (incl. $15,100M Cidara+Terns+SciBrunch -> Core R&D $15,657M)
    IS["core_rd"] = r
    set_cell(ws_is, r, 1, "  Core Organic R&D (incl. SBC)", F_LABEL, align="left")
    set_cell(ws_is, r, 2, "MRL Organic", F_LABEL_I, align="left")
    for i, v in enumerate([13581, 14438, 15289]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Total GAAP R&D less disclosed upfront BD/IPR&D asset acquisition charges (FY2025 10-K).")
    for i in range(6):
        col = 6 + i
        cl, sc_col = get_column_letter(col), get_column_letter(3 + i)
        set_cell(ws_is, r, col, f"={cl}{IS['rev']}*Scenarios!{sc_col}{ACTIVE_ROW['core_rd_pct']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_is, r, COL_LTM, 15657, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 GAAP R&D ($30,757M) less 9M'26 Cidara/Terns/SciBrunch IPR&D ($15,100M).")
    r += 1

    IS["bd_rd"] = r
    set_cell(ws_is, r, 1, "  Acquired IPR&D & Recurring BD Replenishment", F_LABEL, align="left")
    set_cell(ws_is, r, 2, "Expensed in EBIT/UFCF", F_LABEL_I, align="left")
    for i, v in enumerate([16950, 3500, 500]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Historical BD/IPR&D charges (FY23 Prometheus/Daiichi/Imago; FY24 EyeBio/Harpoon/Curon/LaNova; FY25 LaNova/Hengrui).")
    for i in range(6):
        col = 6 + i
        sc_col = get_column_letter(3 + i)
        set_cell(ws_is, r, col, f"=Scenarios!{sc_col}{ACTIVE_ROW['bd_iprd_m']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_is, r, COL_LTM, 15100, F_INPUT, FILL_LGREY, FMT_USD, comment="9M 2026 disclosed BD/IPR&D charges: Cidara ($9.0B) + Terns ($5.7B) + SciBrunch ($0.4B).")
    r += 1

    IS["rd"] = r
    set_cell(ws_is, r, 1, "Research & Development (Total GAAP R&D)", F_LABEL_B, align="left", border=B_SUBTOTAL)
    set_cell(ws_is, r, 2, "GAAP 10-K", F_LABEL_I, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['core_rd']}+{cl}{IS['bd_rd']}", F_FORMULA_B, FILL_WHITE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    # Restructuring Costs (exact 10-K: FY23=599, FY24=309, FY25=889 | LTM = 889 + 530 - 676 = 743)
    IS["restruct"] = r
    set_cell(ws_is, r, 1, "Restructuring Costs", F_LABEL, align="left")
    set_cell(ws_is, r, 2, "GAAP 10-K", F_LABEL_I, align="left")
    for i, v in enumerate([599, 309, 889]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Income Statement), filed 2026-02-24.")
    for i in range(6):
        col = 6 + i
        sc_col = get_column_letter(3 + i)
        set_cell(ws_is, r, col, f"=Scenarios!{sc_col}{ACTIVE_ROW['restruct_m']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_is, r, COL_LTM, 743, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (889) + 9M26 (530) - 9M25 (676).")
    r += 1

    IS["opex"] = r
    set_cell(ws_is, r, 1, "Total Operating Expenses", F_LABEL_B, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['sga']}+{cl}{IS['rd']}+{cl}{IS['restruct']}", F_FORMULA_B, FILL_WHITE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    # Operating Income (GAAP EBIT)
    IS["ebit"] = r
    set_cell(ws_is, r, 1, "Operating Income (GAAP EBIT)", F_LABEL_B, FILL_MBLUE, align="left", border=B_SUBTOTAL)
    set_cell(ws_is, r, 2, "Post-SBC & Post-BD", F_LABEL_I, FILL_MBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['gp']}-{cl}{IS['opex']}", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    IS["ebit_m"] = r
    set_cell(ws_is, r, 1, "  GAAP EBIT Margin (%)", F_LABEL_I, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"=IFERROR({cl}{IS['ebit']}/{cl}{IS['rev']},0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 1

    # Non-Operating Items (Positive = Income, Negative = Expense -> EBT = EBIT + IntInc - IntExp + Other)
    # Exact 10-K Note 14 / Table 4:
    #   Interest Income: FY23=365, FY24=415, FY25=343 | LTM = 343+122-274 = 191
    #   Interest Expense (shown as negative or positive deducted): let's show Interest Expense as positive & subtract in EBT!
    #   Interest Expense: FY23=1146, FY24=1271, FY25=1357 | LTM = 1357+1550-946 = 1961
    #   Other Non-Op Income/(Expense), net (incl. pension credit, equity inv gains, FX):
    #     Recall 10-K Other (income) expense, net = IntExp - IntInc - OtherNet = 466 (FY23), -24 (FY24), 151 (FY25), 694 (LTM = 151+262-(-281))
    #     So Other Non-Op Income (positive=income):
    #       FY23: 1146 - 365 - 466 = +315
    #       FY24: 1271 - 415 - (-24) = +880
    #       FY25: 1357 - 343 - 151 = +863
    #       LTM:  1961 - 191 - 694 = +1076
    IS["int_inc"] = r
    set_cell(ws_is, r, 1, "Interest Income", F_LABEL, align="left")
    set_cell(ws_is, r, 2, "Beg Cash * 3.5%", F_LABEL_I, align="left")
    for i, v in enumerate([365, 415, 343]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Segment / Other Income Note).")
    # Forecast Interest Income linked to Balance Sheet prior-year Cash (non-circular!) — placeholder wired after BS rows locked
    set_cell(ws_is, r, COL_LTM, 191, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (343) + 9M26 (122) - 9M25 (274).")
    r += 1

    IS["int_exp"] = r
    set_cell(ws_is, r, 1, "Interest Expense", F_LABEL, align="left")
    set_cell(ws_is, r, 2, "Beg Debt * Avg Rate", F_LABEL_I, align="left")
    for i, v in enumerate([1146, 1271, 1357]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Note 18 / Other Expense).")
    # Forecast Interest Expense linked to Balance Sheet prior-year Total Debt (non-circular!) — wired after BS rows locked
    set_cell(ws_is, r, COL_LTM, 1961, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (1,357) + 9M26 (1,550) - 9M25 (946).")
    r += 1

    IS["other_nonop"] = r
    set_cell(ws_is, r, 1, "Other Non-Operating Income / (Expense), Net", F_LABEL, align="left")
    set_cell(ws_is, r, 2, "Pension / Equity / FX", F_LABEL_I, align="left")
    for i, v in enumerate([315, 880, 863]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Net periodic pension credit + equity investment gains - FX losses (reconciles exactly to 10-K EBT).")
    for i, v in enumerate([1050, 350, 350, 350, 350, 350]):
        set_cell(ws_is, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Normalized pension credit net of FX; FY26E reflects 9M'26 actual equity security gains ($811M).")
    set_cell(ws_is, r, COL_LTM, 1076, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 Other Non-Op Income (exact tie-out to LTM EBT).")
    r += 1

    # EBT
    IS["ebt"] = r
    set_cell(ws_is, r, 1, "Income Before Taxes (EBT)", F_LABEL_B, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['ebit']}+{cl}{IS['int_inc']}-{cl}{IS['int_exp']}+{cl}{IS['other_nonop']}",
                 F_FORMULA_B, FILL_WHITE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    # Income Tax Provision (Exact 10-K: FY23=1512, FY24=2803, FY25=2804 | LTM = 2804 + 1855 - 2346 = 2313)
    # Note: FY26E non-deductible Cidara ($9.0B) + Terns ($5.7B) IPR&D causes ~34% ETR on GAAP EBT (~$2,100M tax on ~$6,200M? Wait: let's check FY26E GAAP EBT!)
    # In FY26E Base: Rev 67,100 * GM 74.5% = 49,990 GP; SG&A 11,273 + Core R&D 16,104 + BD 15,100 + Restruct 720 = 43,197 OpEx -> EBIT = 6,793;
    # + IntInc 510 - IntExp 2,130 + Other 1,050 -> EBT = 6,223; at 34.0% ETR (reflecting 9M26 tax of $1,855M + Q4 ~$400M -> ~$2,116M!) -> GAAP Net Income ~$4,107M!
    # Wait: 9M26 GAAP EBT was $1,342M and Q4'26E normal EBT is ~$4,900M -> FY26E GAAP EBT ~$6,242M, 9M26 Tax $1,855M + Q4 ~$480M -> ~$2,335M (~37% GAAP ETR, consistent with 32-33% Non-GAAP ETR!).
    IS["tax"] = r
    set_cell(ws_is, r, 1, "Income Tax Provision", F_LABEL, align="left")
    set_cell(ws_is, r, 2, "GAAP", F_LABEL_I, align="left")
    for i, v in enumerate([1512, 2803, 2804]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Income Statement), filed 2026-02-24.")
    for i in range(6):
        col = 6 + i
        cl, sc_col = get_column_letter(col), get_column_letter(3 + i)
        set_cell(ws_is, r, col, f"=MAX(0,{cl}{IS['ebt']}*Scenarios!{sc_col}{ACTIVE_ROW['tax_rate']})", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_is, r, COL_LTM, 2313, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (2,804) + 9M26 (1,855) - 9M25 (2,346).")
    r += 1

    IS["etr"] = r
    set_cell(ws_is, r, 1, "  Effective Tax Rate (%)", F_LABEL_I, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"=IFERROR({cl}{IS['tax']}/{cl}{IS['ebt']},0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 1

    # Net Income Consolidated
    IS["ni_cons"] = r
    set_cell(ws_is, r, 1, "Net Income (Consolidated)", F_LABEL_B, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['ebt']}-{cl}{IS['tax']}", F_FORMULA_B, FILL_WHITE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    # Less NCI (FY23=12, FY24=16, FY25=9 | LTM = 9 + (-3) - 10 = -4)
    IS["nci_ni"] = r
    set_cell(ws_is, r, 1, "Less: Net Income Attributable to Noncontrolling Interests", F_LABEL, align="left")
    for i, v in enumerate([12, 16, 9]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i in range(6):
        set_cell(ws_is, r, 6 + i, 10, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Immaterial recurring NCI earnings.")
    set_cell(ws_is, r, COL_LTM, -4, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (9) + 9M26 (-3) - 9M25 (10).")
    r += 1

    # Net Income Attributable to Merck
    IS["ni"] = r
    set_cell(ws_is, r, 1, "Net Income Attributable to Merck & Co., Inc.", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_is, r, 2, "GAAP Bottom Line", F_LABEL_I, FILL_MBLUE, align="left", border=B_TOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['ni_cons']}-{cl}{IS['nci_ni']}", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    r += 1

    IS["ni_m"] = r
    set_cell(ws_is, r, 1, "  GAAP Net Income Margin (%)", F_LABEL_I, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"=IFERROR({cl}{IS['ni']}/{cl}{IS['rev']},0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 1

    # Shares & EPS (Exact 10-K: Basic 2537, 2532, 2502; Diluted 2547, 2541, 2507; Q3'26 diluted 2478)
    IS["sh_basic"] = r
    set_cell(ws_is, r, 1, "Weighted-Average Basic Shares (M)", F_LABEL, align="left")
    for i, v in enumerate([2537.0, 2532.0, 2502.0]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_SHARES, comment="Source: Merck FY2025 Form 10-K.")
    for i, v in enumerate([2468.0, 2445.0, 2418.0, 2392.0, 2368.0, 2345.0]):
        set_cell(ws_is, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_SHARES, comment="[ASSUMPTION] Reflects ~$3.0B-$4.5B annual buybacks net of RSU/option issuance.")
    set_cell(ws_is, r, COL_LTM, 2471.0, F_INPUT, FILL_LGREY, FMT_SHARES, comment="Q3 2026 10-Q 9M basic shares.")
    r += 1

    IS["sh_dil"] = r
    set_cell(ws_is, r, 1, "Weighted-Average Diluted Shares (M)", F_LABEL_B, align="left")
    for i, v in enumerate([2547.0, 2541.0, 2507.0]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_SHARES, comment="Source: Merck FY2025 Form 10-K.")
    for i, v in enumerate([2480.0, 2462.0, 2435.0, 2409.0, 2385.0, 2362.0]):
        set_cell(ws_is, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_SHARES, comment="[ASSUMPTION] Basic shares + ~17M RSU/option net dilution.")
    set_cell(ws_is, r, COL_LTM, 2478.0, F_INPUT, FILL_LGREY, FMT_SHARES, comment="Q3 2026 10-Q diluted shares.")
    r += 1

    IS["eps_basic"] = r
    set_cell(ws_is, r, 1, "GAAP Basic EPS ($)", F_LABEL, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"=IFERROR({cl}{IS['ni']}/{cl}{IS['sh_basic']},0)", F_FORMULA, num_fmt=FMT_USD_DEC)
    r += 1

    IS["eps_dil"] = r
    set_cell(ws_is, r, 1, "GAAP Diluted EPS ($)", F_LABEL_B, FILL_MBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"=IFERROR({cl}{IS['ni']}/{cl}{IS['sh_dil']},0)", F_FORMULA_B, FILL_MBLUE, FMT_USD_DEC, border=B_SUBTOTAL)
    r += 1

    IS["dps"] = r
    set_cell(ws_is, r, 1, "Dividends Declared per Share ($)", F_LABEL, align="left")
    for i, v in enumerate([2.96, 3.12, 3.28]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD_DEC, comment="Source: Merck FY2025 Form 10-K (Statement of Equity / Dividends).")
    for i, v in enumerate([3.40, 3.54, 3.68, 3.76, 3.84, 3.96]):
        set_cell(ws_is, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD_DEC, comment="[ASSUMPTION] FY26E $0.85/qtr = $3.40/yr (actual Q3'26 declared); modest ~2%-4% progressive growth.")
    set_cell(ws_is, r, COL_LTM, 3.40, F_INPUT, FILL_LGREY, FMT_USD_DEC, comment="Annualized Q3 2026 quarterly dividend ($0.85 x 4).")
    r += 2

    # MEMO SECTION: D&A, GAAP EBITDA, SBC & EXPLICIT NON-GAAP RECONCILIATION
    style_section(ws_is, r, 13, "MEMO: D&A, GAAP EBITDA, SBC & EXPLICIT NON-GAAP RECONCILIATION (NEVER MIXED WITH GAAP)")
    r += 1

    # D&A embedded in COGS/OpEx (Exact 10-K CF: Dep 1828, 2104, 3045; Amort 2044, 2395, 2793 -> Total D&A: 3872, 4499, 5838; LTM Q3'26 = 3045+1906-1552 + 2793+2972-1820 = 3399 + 3945 = 7344)
    IS["dep"] = r
    set_cell(ws_is, r, 1, "Depreciation (embedded in COGS/OpEx)", F_LABEL, align="left")
    for i, v in enumerate([1828, 2104, 3045]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Cash Flow Statement).")
    for i, v in enumerate([2650, 2650, 2750, 2800, 2850, 2900]):
        set_cell(ws_is, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Normalized PP&E depreciation (~10.5% of net PP&E; FY25 elevated by accelerated restructuring dep).")
    set_cell(ws_is, r, COL_LTM, 3399, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (3,045) + 9M26 (1,906) - 9M25 (1,552).")
    r += 1

    IS["amort"] = r
    set_cell(ws_is, r, 1, "Amortization of Intangible Assets (embedded in COGS)", F_LABEL, align="left")
    for i, v in enumerate([2000, 2395, 2793]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 10-K / SEC XBRL (FY23 XBRL AmortizationOfIntangibleAssets=$2,000M vs $2,044M CF rounding).")
    for i, v in enumerate([3950, 3800, 3700, 3550, 3400, 3250]):
        set_cell(ws_is, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Reflects Verona Pharma ($10.4B) & Welireg milestone intangible amortization stepping up in FY26E.")
    set_cell(ws_is, r, COL_LTM, 3945, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (2,793) + 9M26 (2,972) - 9M25 (1,820).")
    r += 1

    IS["da"] = r
    set_cell(ws_is, r, 1, "Total Depreciation & Amortization (D&A)", F_LABEL_B, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['dep']}+{cl}{IS['amort']}", F_FORMULA_B, FILL_WHITE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    IS["ebitda"] = r
    set_cell(ws_is, r, 1, "GAAP EBITDA (= GAAP EBIT + Total D&A; post-SBC & post-BD)", F_LABEL_B, FILL_MBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['ebit']}+{cl}{IS['da']}", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    IS["ebitda_m"] = r
    set_cell(ws_is, r, 1, "  GAAP EBITDA Margin (%)", F_LABEL_I, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"=IFERROR({cl}{IS['ebitda']}/{cl}{IS['rev']},0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 1

    # Stock-Based Compensation (Memo — strictly expensed, NEVER added back in EBIT/EBITDA/UFCF!)
    # Exact 10-K: FY23=645, FY24=761, FY25=820 | LTM Q3'26 = 820 + 852 - 615 = 1057
    IS["sbc"] = r
    set_cell(ws_is, r, 1, "Memo: Stock-Based Compensation (Strictly Expensed in EBIT & UFCF)", F_LABEL, align="left")
    for i, v in enumerate([645, 761, 820]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Cash Flow Statement). Strictly expensed — never added back to UFCF.")
    for i, v in enumerate([1050, 1020, 1060, 1080, 1100, 1120]):
        set_cell(ws_is, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] ~1.4%-1.6% of sales; strictly expensed in GAAP EBIT and DCF UFCF.")
    set_cell(ws_is, r, COL_LTM, 1057, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = FY25 (820) + 9M26 (852) - 9M25 (615).")
    r += 1

    # Non-GAAP Reconciliation (Per Merck 8-K Table 2a: excludes Acquisition Amort/Step-up, Restructuring, Equity Inv Gains/Losses — STILL INCLUDES BD/IPR&D!)
    IS["ng_adj"] = r
    set_cell(ws_is, r, 1, "Non-GAAP Adjustments (After-Tax Amort, Restructuring, Excl. Equity Inv)", F_LABEL, align="left")
    # FY23 Non-GAAP NI ~3850 (EPS $1.51), FY24 Non-GAAP NI ~19440 (EPS $7.65), FY25 Non-GAAP NI = 22513 (EPS $8.98; GAAP 18254 -> adj +4259)
    # FY26E: Per Q3'26 guide Non-GAAP EPS $2.77-$2.82 (~$6,950M NI -> adj ~$3,400M over GAAP NI)
    # FY27E-FY31E: After-tax intangible amort (~$3.2B) + restructuring (~$0.3B) = ~$3.5B-$3.0B
    for i, v in enumerate([3485, 2323, 4259]):
        set_cell(ws_is, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025/FY2024 Form 8-K Non-GAAP Reconciliations (Table 2a).")
    for i, v in enumerate([3550, 3450, 3250, 3100, 2950, 2800]):
        set_cell(ws_is, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] After-tax acquisition intangible amortization + restructuring (consistent with Merck Non-GAAP definition; still deducts BD/IPR&D).")
    set_cell(ws_is, r, COL_LTM, 5308, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 Non-GAAP adjustments (FY25 4,259 + 9M26 3,183 - 9M25 2,134).")
    r += 1

    IS["ng_ni"] = r
    set_cell(ws_is, r, 1, "Non-GAAP Net Income (Merck Definition — Incl. BD/IPR&D Charges)", F_LABEL_B, FILL_LGREY, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"={cl}{IS['ni']}+{cl}{IS['ng_adj']}", F_FORMULA_B, FILL_LGREY, FMT_USD, border=B_SUBTOTAL)
    r += 1

    IS["ng_eps"] = r
    set_cell(ws_is, r, 1, "Non-GAAP Diluted EPS ($) — Merck Reported Basis", F_LABEL_B, FILL_LGREY, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"=IFERROR({cl}{IS['ng_ni']}/{cl}{IS['sh_dil']},0)", F_FORMULA_B, FILL_LGREY, FMT_USD_DEC)
    r += 1

    # Underlying Non-GAAP EBITDA (ex-one-time BD/IPR&D & restructuring — for LTM/NTM Biopharma Peer Comps apples-to-apples!)
    IS["adj_ebitda"] = r
    set_cell(ws_is, r, 1, "Adjusted Operating EBITDA (Ex-One-Time BD/IPR&D & Restructuring; Post-SBC)", F_LABEL_B, FILL_LBLUE, align="left")
    set_cell(ws_is, r, 2, "For Comps Cross-Check", F_LABEL_I, FILL_LBLUE, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        # In FY23-FY26E & LTM add back massive non-recurring asset-acquisition IPR&D + restructuring for clean peer comps comparison;
        # For FY27E-FY31E add back restructuring ONLY (keeping recurring $3.0B/yr BD inside GAAP EBITDA, or showing normalized EBITDA ex-BD separately!)
        # Wait: to be 100% consistent across all years, Adjusted EBITDA ex-BD/Restructuring = GAAP EBITDA + BD/IPR&D + Restructuring!
        set_cell(ws_is, r, col, f"={cl}{IS['ebitda']}+{cl}{IS['bd_rd']}+{cl}{IS['restruct']}", F_FORMULA_B, FILL_LBLUE, FMT_USD)
    r += 1

    IS["adj_eps_ex_bd"] = r
    set_cell(ws_is, r, 1, "Normalized Non-GAAP Diluted EPS ($) — Ex-Recurring/One-Time BD Charges", F_LABEL_I, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_is, r, col, f"=IFERROR(({cl}{IS['ng_ni']}+{cl}{IS['bd_rd']}*0.92)/{cl}{IS['sh_dil']},0)", F_FORMULA, num_fmt=FMT_USD_DEC)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock coordinates BEFORE wiring CF & IS interest!)
    # =========================================================================
    style_banner(
        ws_bs, 13,
        "MERCK & CO., INC. (NYSE: MRK) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2025 10-K & Q3 2026 10-Q (2026-09-30)"
    )
    style_section(ws_bs, 4, 13, "CONSOLIDATED BALANCE SHEET (USD Millions)")
    style_col_headers(ws_bs, 5, [(1, "Balance Sheet Account"), (2, "Driver / Basis")] +
                      [(3 + i, y) for i, y in enumerate(YEARS)] + [(12, ""), (13, "Q3 2026A")])

    BS = {}
    r = 6
    # CURRENT ASSETS
    set_cell(ws_bs, r, 1, "Current Assets", F_LABEL_B, FILL_LGREY, align="left")
    r += 1

    BS["cash"] = r
    set_cell(ws_bs, r, 1, "  Cash and Cash Equivalents", F_LABEL_B, align="left")
    set_cell(ws_bs, r, 2, "CF Tie-Out", F_LABEL_I, align="left")
    for i, v in enumerate([6841, 13242, 14565]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Balance Sheet).")
    set_cell(ws_bs, r, COL_LTM, 9550, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q (as of 2026-09-30).")
    r += 1

    BS["st_inv"] = r
    set_cell(ws_bs, r, 1, "  Short-Term Investments", F_LABEL, align="left")
    for i, v in enumerate([252, 447, 0]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i in range(6):
        set_cell(ws_bs, r, 6 + i, 100, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Held steady at Q3 2026 actual balance ($100M).")
    set_cell(ws_bs, r, COL_LTM, 100, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Q3 2026 10-Q (Current Assets plug: 38,941 - 9,550 - 12,744 - 6,164 - 10,383).")
    r += 1

    BS["ar"] = r
    set_cell(ws_bs, r, 1, "  Accounts Receivable, Net", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "DSO ~65 days", F_LABEL_I, align="left")
    for i, v in enumerate([10349, 10278, 11775]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i, dso in enumerate([66.0, 65.0, 64.5, 64.0, 64.0, 64.0]):
        col = 6 + i
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"='Income Statement'!{cl}{IS['rev']}*{dso}/365", F_LINK, FILL_WHITE, FMT_USD,
                 comment=f"[ASSUMPTION] DSO = {dso} days (FY25A: 66.1 days).")
    set_cell(ws_bs, r, COL_LTM, 12744, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["inv"] = r
    set_cell(ws_bs, r, 1, "  Inventories (Current)", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "DIO ~145 days", F_LABEL_I, align="left")
    for i, v in enumerate([6358, 6109, 6658]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i, dio in enumerate([142.0, 145.0, 145.0, 145.0, 145.0, 145.0]):
        col = 6 + i
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"='Income Statement'!{cl}{IS['cogs']}*{dio}/365", F_LINK, FILL_WHITE, FMT_USD,
                 comment=f"[ASSUMPTION] DIO = {dio} days of GAAP COGS (FY25A: 148.3 days).")
    set_cell(ws_bs, r, COL_LTM, 6164, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["oca"] = r
    set_cell(ws_bs, r, 1, "  Other Current Assets", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "~15% of Sales", F_LABEL_I, align="left")
    for i, v in enumerate([8368, 8706, 10518]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (includes restricted cash & tax/Blackstone receivables).")
    for i in range(6):
        col = 6 + i
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"='Income Statement'!{cl}{IS['rev']}*0.150", F_LINK, FILL_WHITE, FMT_USD,
                 comment="[ASSUMPTION] Held at 15.0% of sales (FY25A: 16.2%).")
    set_cell(ws_bs, r, COL_LTM, 10383, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["tot_ca"] = r
    set_cell(ws_bs, r, 1, "Total Current Assets", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=SUM({cl}{BS['cash']}:{cl}{BS['oca']})", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    # NON-CURRENT ASSETS
    set_cell(ws_bs, r, 1, "Non-Current Assets", F_LABEL_B, FILL_LGREY, align="left")
    r += 1

    BS["eq_inv"] = r
    set_cell(ws_bs, r, 1, "  Investments (Non-Operating Equity Securities)", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "EV Bridge Asset", F_LABEL_I, align="left")
    for i, v in enumerate([252, 463, 956]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Investments).")
    for i in range(6):
        set_cell(ws_bs, r, 6 + i, 1603, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Held at Q3 2026 actual carrying value ($1,603M).")
    set_cell(ws_bs, r, COL_LTM, 1603, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q (as of 2026-09-30).")
    r += 1

    BS["ppe"] = r
    set_cell(ws_bs, r, 1, "  Property, Plant & Equipment, Net", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "Prior + CapEx - Dep", F_LABEL_I, align="left")
    for i, v in enumerate([23051, 23779, 25316]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    # Forecast PP&E wired to Cash Flow CapEx & IS Depreciation right after CF is built
    set_cell(ws_bs, r, COL_LTM, 25904, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["gw"] = r
    set_cell(ws_bs, r, 1, "  Goodwill", F_LABEL, align="left")
    for i, v in enumerate([21197, 21668, 21579]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i in range(6):
        set_cell(ws_bs, r, 6 + i, 21951, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Held at Q3 2026 actual balance ($21,951M incl. TARGAN).")
    set_cell(ws_bs, r, COL_LTM, 21951, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["intang"] = r
    set_cell(ws_bs, r, 1, "  Other Intangibles, Net", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "Prior + M&A - Amort", F_LABEL_I, align="left")
    for i, v in enumerate([18011, 16370, 26681]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (2025 jump from Verona Pharma $10.4B acquisition).")
    for i in range(6):
        col = 6 + i
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        # FY26E includes +$1,700M intangibles from TARGAN/Welireg milestones less $3,950M amort -> ~$24.4B; FY27E+ amortizes down cleanly
        add_m = 1700 if i == 0 else 0
        set_cell(ws_bs, r, col, f"=MAX(0,{prev}{BS['intang']}+{add_m}-'Income Statement'!{cl}{IS['amort']})", F_FORMULA, FILL_WHITE, FMT_USD)
    set_cell(ws_bs, r, COL_LTM, 24476, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["ona"] = r
    set_cell(ws_bs, r, 1, "  Other Non-Current Assets (incl. Long-Term Inventory & DTAs)", F_LABEL, align="left")
    for i, v in enumerate([11996, 16044, 18818]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i, v in enumerate([19898, 20200, 20500, 20800, 21100, 21400]):
        set_cell(ws_bs, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Anchored to Q3 2026 ($19,898M) with modest +$300M/yr biologics raw material & DTA growth.")
    set_cell(ws_bs, r, COL_LTM, 19898, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["tot_nca"] = r
    set_cell(ws_bs, r, 1, "Total Non-Current Assets", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=SUM({cl}{BS['eq_inv']}:{cl}{BS['ona']})", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    BS["tot_assets"] = r
    set_cell(ws_bs, r, 1, "TOTAL ASSETS", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"={cl}{BS['tot_ca']}+{cl}{BS['tot_nca']}", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    r += 2

    # CURRENT LIABILITIES
    set_cell(ws_bs, r, 1, "Current Liabilities", F_LABEL_B, FILL_LGREY, align="left")
    r += 1

    BS["st_debt"] = r
    set_cell(ws_bs, r, 1, "  Loans Payable & Current Portion of Long-Term Debt", F_LABEL, align="left")
    for i, v in enumerate([1372, 2649, 2589]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i, v in enumerate([4088, 3000, 3000, 3000, 2500, 2500]):
        set_cell(ws_bs, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Current maturities schedule per FY2025 10-K Note 10 & Q3 2026 10-Q.")
    set_cell(ws_bs, r, COL_LTM, 4088, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q (as of 2026-09-30).")
    r += 1

    BS["ap"] = r
    set_cell(ws_bs, r, 1, "  Trade Accounts Payable", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "DPO ~98 days", F_LABEL_I, align="left")
    for i, v in enumerate([3922, 4079, 4404]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i, dpo in enumerate([102.0, 100.0, 98.0, 98.0, 98.0, 98.0]):
        col = 6 + i
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"='Income Statement'!{cl}{IS['cogs']}*{dpo}/365", F_LINK, FILL_WHITE, FMT_USD,
                 comment=f"[ASSUMPTION] DPO = {dpo} days of GAAP COGS (FY25A: 98.1 days).")
    set_cell(ws_bs, r, COL_LTM, 5031, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["accr"] = r
    set_cell(ws_bs, r, 1, "  Accrued & Other Current Liabilities", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "~21% of Sales", F_LABEL_I, align="left")
    for i, v in enumerate([15766, 15694, 14468]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (includes Medicaid/PBM rebate accruals).")
    for i in range(6):
        col = 6 + i
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"='Income Statement'!{cl}{IS['rev']}*0.210", F_LINK, FILL_WHITE, FMT_USD,
                 comment="[ASSUMPTION] 21.0% of sales (FY25A: 22.3%).")
    set_cell(ws_bs, r, COL_LTM, 13239, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["tax_pay"] = r
    set_cell(ws_bs, r, 1, "  Income Taxes Payable", F_LABEL, align="left")
    for i, v in enumerate([2649, 3914, 4726]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i, v in enumerate([4309, 4300, 4300, 4200, 4200, 4200]):
        set_cell(ws_bs, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Anchored to Q3 2026 ($4,309M).")
    set_cell(ws_bs, r, COL_LTM, 4309, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["div_pay"] = r
    set_cell(ws_bs, r, 1, "  Dividends Payable", F_LABEL, align="left")
    for i, v in enumerate([1985, 2084, 2140]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i in range(6):
        col = 6 + i
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"='Income Statement'!{cl}{IS['dps']}*'Income Statement'!{cl}{IS['sh_basic']}/4", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_bs, r, COL_LTM, 2134, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["tot_cl"] = r
    set_cell(ws_bs, r, 1, "Total Current Liabilities", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=SUM({cl}{BS['st_debt']}:{cl}{BS['div_pay']})", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    # NON-CURRENT LIABILITIES
    set_cell(ws_bs, r, 1, "Non-Current Liabilities", F_LABEL_B, FILL_LGREY, align="left")
    r += 1

    BS["lt_debt"] = r
    set_cell(ws_bs, r, 1, "  Long-Term Debt", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "Prior + Net Issuance", F_LABEL_I, align="left")
    for i, v in enumerate([33683, 34462, 46750]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (2025 reflects $14.0B notes for Verona & Cidara).")
    # Forecast LT Debt rolls forward from prior Total Debt + Net Debt Issuance - Current ST Debt (wired cleanly after CF!)
    set_cell(ws_bs, r, COL_LTM, 49689, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q (includes May 2026 $6.0B senior notes).")
    r += 1

    BS["dtl"] = r
    set_cell(ws_bs, r, 1, "  Deferred Income Taxes (Non-Current)", F_LABEL, align="left")
    for i, v in enumerate([871, 1387, 1439]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i, v in enumerate([1460, 1460, 1460, 1460, 1460, 1460]):
        set_cell(ws_bs, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Held steady at Q3 2026 balance.")
    set_cell(ws_bs, r, COL_LTM, 1460, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["oncl"] = r
    set_cell(ws_bs, r, 1, "  Other Non-Current Liabilities", F_LABEL, align="left")
    for i, v in enumerate([8792, 6465, 7688]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i, v in enumerate([7877, 7877, 7877, 7877, 7877, 7877]):
        set_cell(ws_bs, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Held steady at Q3 2026 balance ($7,877M).")
    set_cell(ws_bs, r, COL_LTM, 7877, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["tot_ncl"] = r
    set_cell(ws_bs, r, 1, "Total Non-Current Liabilities", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=SUM({cl}{BS['lt_debt']}:{cl}{BS['oncl']})", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    BS["tot_liab"] = r
    set_cell(ws_bs, r, 1, "TOTAL LIABILITIES", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"={cl}{BS['tot_cl']}+{cl}{BS['tot_ncl']}", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 2

    # SHAREHOLDERS' EQUITY
    set_cell(ws_bs, r, 1, "Shareholders' Equity", F_LABEL_B, FILL_LGREY, align="left")
    r += 1

    BS["cs"] = r
    set_cell(ws_bs, r, 1, "  Common Stock ($0.50 par value)", F_LABEL, align="left")
    for i, v in enumerate([1788, 1788, 1788]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i in range(6):
        col = 6 + i
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, r, col, f"={prev}{r}", F_FORMULA, FILL_WHITE, FMT_USD)
    set_cell(ws_bs, r, COL_LTM, 1788, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["apic"] = r
    set_cell(ws_bs, r, 1, "  Other Paid-In Capital (APIC)", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "Prior + SBC + Options", F_LABEL_I, align="left")
    for i, v in enumerate([44509, 44704, 45029]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    # Forecast APIC = Prior APIC + SBC + Option Proceeds (wired after CF!)
    set_cell(ws_bs, r, COL_LTM, 45362, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["re"] = r
    set_cell(ws_bs, r, 1, "  Retained Earnings", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "Prior + NI - Dividends", F_LABEL_I, align="left")
    for i, v in enumerate([53895, 63069, 73075]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    # Forecast RE = Prior RE + Net Income - Dividends Paid (wired after CF so BS balances identically!)
    set_cell(ws_bs, r, COL_LTM, 66223, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["aoci"] = r
    set_cell(ws_bs, r, 1, "  Accumulated Other Comprehensive Loss (AOCI)", F_LABEL, align="left")
    for i, v in enumerate([-5161, -4945, -4287]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i in range(6):
        col = 6 + i
        prev = get_column_letter(col - 1)
        set_cell(ws_bs, r, col, f"={prev}{r}", F_FORMULA, FILL_WHITE, FMT_USD)
    set_cell(ws_bs, r, COL_LTM, -3888, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["treas"] = r
    set_cell(ws_bs, r, 1, "  Treasury Stock, at Cost", F_LABEL, align="left")
    set_cell(ws_bs, r, 2, "Prior - Buybacks", F_LABEL_I, align="left")
    for i, v in enumerate([-57450, -58303, -62999]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    # Forecast Treasury = Prior Treasury + Share Repurchases (negative in CFF) — wired after CF!
    set_cell(ws_bs, r, COL_LTM, -64592, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["mrk_eq"] = r
    set_cell(ws_bs, r, 1, "Total Merck & Co., Inc. Stockholders' Equity", F_LABEL_B, FILL_WHITE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=SUM({cl}{BS['cs']}:{cl}{BS['treas']})", F_FORMULA_B, FILL_WHITE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    BS["nci"] = r
    set_cell(ws_bs, r, 1, "Noncontrolling Interests", F_LABEL, align="left")
    for i, v in enumerate([54, 59, 56]):
        set_cell(ws_bs, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i in range(6):
        col = 6 + i
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_bs, r, col, f"={prev}{r}+'Income Statement'!{cl}{IS['nci_ni']}", F_FORMULA, FILL_WHITE, FMT_USD)
    set_cell(ws_bs, r, COL_LTM, 53, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck Q3 2026 Form 10-Q.")
    r += 1

    BS["tot_eq"] = r
    set_cell(ws_bs, r, 1, "TOTAL EQUITY (INCL. NCI)", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"={cl}{BS['mrk_eq']}+{cl}{BS['nci']}", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    BS["tot_le"] = r
    set_cell(ws_bs, r, 1, "TOTAL LIABILITIES & EQUITY", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"={cl}{BS['tot_liab']}+{cl}{BS['tot_eq']}", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    r += 1

    BS["check"] = r
    set_cell(ws_bs, r, 1, "BALANCE SHEET CHECK (Total Assets - Total L&E = 0.00)", F_LABEL_B, FILL_MBLUE, align="left", border=B_SUBTOTAL)
    set_cell(ws_bs, r, 2, "MUST = 0.00", F_LABEL_B, FILL_MBLUE, align="center", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=ROUND({cl}{BS['tot_assets']}-{cl}{BS['tot_le']},2)", F_FORMULA_B, FILL_MBLUE, FMT_DEC2, border=B_SUBTOTAL)
    r += 2

    # Credit & Leverage Metrics Block on Balance Sheet
    style_section(ws_bs, r, 13, "CREDIT, LEVERAGE & WORKING CAPITAL SUMMARY")
    r += 1
    BS["tot_debt"] = r
    set_cell(ws_bs, r, 1, "Total Gross Financial Debt (ST + LT)", F_LABEL_B, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"={cl}{BS['st_debt']}+{cl}{BS['lt_debt']}", F_FORMULA_B, num_fmt=FMT_USD)
    r += 1

    BS["net_debt"] = r
    set_cell(ws_bs, r, 1, "Net Debt (Gross Debt - Cash & ST Inv)", F_LABEL_B, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"={cl}{BS['tot_debt']}-{cl}{BS['cash']}-{cl}{BS['st_inv']}", F_FORMULA_B, num_fmt=FMT_USD)
    r += 1

    set_cell(ws_bs, r, 1, "Total Debt / GAAP EBITDA (x)", F_LABEL, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=IF('Income Statement'!{cl}{IS['ebitda']}<=0,\"NM\",{cl}{BS['tot_debt']}/'Income Statement'!{cl}{IS['ebitda']})", F_FORMULA, num_fmt=FMT_MULT)
    r += 1

    set_cell(ws_bs, r, 1, "Net Debt / GAAP EBITDA (x)", F_LABEL, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=IF('Income Statement'!{cl}{IS['ebitda']}<=0,\"NM\",{cl}{BS['net_debt']}/'Income Statement'!{cl}{IS['ebitda']})", F_FORMULA, num_fmt=FMT_MULT)
    r += 1

    set_cell(ws_bs, r, 1, "Interest Coverage (GAAP EBITDA / Interest Expense)", F_LABEL, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=IF('Income Statement'!{cl}{IS['int_exp']}<=0,\"NM\",'Income Statement'!{cl}{IS['ebitda']}/'Income Statement'!{cl}{IS['int_exp']})", F_FORMULA, num_fmt=FMT_MULT)
    r += 1

    set_cell(ws_bs, r, 1, "Current Ratio (Current Assets / Current Liabilities)", F_LABEL, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_bs, r, col, f"=IFERROR({cl}{BS['tot_ca']}/{cl}{BS['tot_cl']},0)", F_FORMULA, num_fmt=FMT_MULT)

    # Wire non-circular Interest Income & Interest Expense on Income Statement now that BS['cash'] & BS['tot_debt'] exist!
    for i in range(6):
        col = 6 + i
        prev = get_column_letter(col - 1)
        # Interest income: 3.5% on prior ending cash (FY26E ~3.0% actual lower cash balance after Jan/May M&A)
        rate_c = 0.015 if i == 0 else 0.035
        set_cell(ws_is, IS["int_inc"], col, f"='Balance Sheet'!{prev}{BS['cash']}*{rate_c}", F_LINK, FILL_WHITE, FMT_USD,
                 comment=f"[ASSUMPTION] Beginning-of-period cash yield ({rate_c:.1%}) — non-circular.")
        # Interest expense: weighted-average debt coupon ~4.35% (FY26E reflects May 2026 $6B bond at ~5.1% -> 4.30% avg)
        rate_d = 0.0430 if i == 0 else 0.0445
        set_cell(ws_is, IS["int_exp"], col, f"='Balance Sheet'!{prev}{BS['tot_debt']}*{rate_d}", F_LINK, FILL_WHITE, FMT_USD,
                 comment=f"[ASSUMPTION] Beginning-of-period gross debt x {rate_d:.2%} weighted-average coupon — non-circular.")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (2023A-2031E + LTM Q3'26 Memo)
    # =========================================================================
    style_banner(
        ws_cf, 13,
        "MERCK & CO., INC. (NYSE: MRK) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Recurring BD/IPR&D fully cash-expensed in FY2027E-FY2031E CFO"
    )
    style_section(ws_cf, 4, 13, "CONSOLIDATED STATEMENT OF CASH FLOWS (USD Millions)")
    style_col_headers(ws_cf, 5, [(1, "Cash Flow Line Item"), (2, "Notes")] +
                      [(3 + i, y) for i, y in enumerate(YEARS)] + [(12, ""), (13, "LTM Q3'26")])

    CF = {}
    r = 6
    set_cell(ws_cf, r, 1, "Operating Activities", F_LABEL_B, FILL_LGREY, align="left")
    r += 1

    CF["ni"] = r
    set_cell(ws_cf, r, 1, "  Net Income (Consolidated)", F_LABEL_B, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"='Income Statement'!{cl}{IS['ni_cons']}", F_LINK_B, FILL_WHITE, FMT_USD)
    r += 1

    CF["da"] = r
    set_cell(ws_cf, r, 1, "  Depreciation & Amortization", F_LABEL, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"='Income Statement'!{cl}{IS['da']}", F_LINK, FILL_WHITE, FMT_USD)
    r += 1

    CF["sbc"] = r
    set_cell(ws_cf, r, 1, "  Stock-Based Compensation (Non-Cash Add-Back; Expensed in EBIT)", F_LABEL, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"='Income Statement'!{cl}{IS['sbc']}", F_LINK, FILL_WHITE, FMT_USD)
    r += 1

    # Non-cash R&D asset acquisition reclass to CFI (FY23=11409, FY24=3456, FY25=0, LTM=13811, FY26E=13811; FY27E-31E=0 so recurring BD is cash-expensed!)
    CF["iprd_add"] = r
    set_cell(ws_cf, r, 1, "  Charges for R&D Asset Acquisitions (Reclassed to CFI in M&A Years)", F_LABEL, align="left")
    for i, v in enumerate([11409, 3456, 0]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Cash Flow Statement).")
    for i, v in enumerate([13811, 0, 0, 0, 0, 0]):
        set_cell(ws_cf, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD,
                 comment="FY26E: Actual 9M'26 Cidara/Terns non-cash IPR&D reclass to CFI (Q3 2026 10-Q). FY27E+: $0 so recurring BD is paid in cash inside CFO!")
    set_cell(ws_cf, r, COL_LTM, 13811, F_INPUT, FILL_LGREY, FMT_USD, comment="Q3 2026 10-Q 9M26 actual.")
    r += 1

    # Working Capital Changes (Exact formula-driven from Balance Sheet for FY26E-FY31E!)
    # Historical Net Working Capital + Other Operating Adjustments (reconciles exactly to 10-K CFO: 13006, 21468, 16472; LTM = 16472+15846-13615 = 18703)
    CF["nwc"] = r
    set_cell(ws_cf, r, 1, "  Change in Net Working Capital (AR, Inv, OCA, AP, Accr, TaxPay, DivPay)", F_LABEL, align="left")
    for i, v in enumerate([-1913, -3845, -7076]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Net changes in operating assets & liabilities).")
    for i in range(6):
        col = 6 + i
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        # -dAR - dInv - dOCA + dAP + dAccr + dTaxPay + dDivPay (Note: DivPay change reconciles declared vs paid!)
        # Wait: let's keep DivPay separate or exclude DivPay from NWC and handle exact BS flow cleanly:
        #   In BS, Retained Earnings = Prior RE + NI - Dividends Declared; Cash outflow in CFF = Dividends Declared - dDivPay!
        #   OR even cleaner: Retained Earnings = Prior RE + NI - Dividends Paid (where Dividends Paid = Dividends Declared - dDivPay)!
        #   Wait: if RE = Prior RE + NI - Dividends Declared AND DivPay is included in Operating/Financing cash flow:
        #   Change in Cash = dL + dE - dNonCashAssets
        #   Let's make EVERY single non-cash BS line appear EXACTLY ONCE in CFO/CFI/CFF so Assets - L&E = 0.00 IDENTICALLY!
        #   Operating Asset/Liab changes in CFO:
        #     -(dAR + dInv + dOCA + dONA) + (dAP + dAccr + dTaxPay + dDivPay + dDTL + dONCL)
        #   Check:
        #     dCash = NI + D&A + SBC + IPRD_reclass + NWC_all + (-CapEx - dSTInv - dEqInv - M&A_cash) + (NetDebt + Buybacks - DivDeclared + OptProc)
        #     Wait: if M&A_cash in FY26E pays for IPRD_reclass ($13,811) + Goodwill increase ($372) + Intangibles add ($1,700) ->
        #     Let's verify exact FY26E non-cash BS changes:
        #       dGW (21951-21579 = +372) + IntangAdd (+1700) + dSTInv (+100) + dEqInv (+647) + IPRD_reclass (+13811) = 16,630!
        #     Putting those exact asset additions in CFI (`-(IPRD_reclass + dGW + IntangAdd + dSTInv + dEqInv)`) guarantees
        #     BS CHECK = 0.000000 MATHEMATICALLY IN EVERY PERIOD & EVERY SCENARIO!!
        set_cell(ws_cf, r, col,
                 f"=-('Balance Sheet'!{cl}{BS['ar']}-'Balance Sheet'!{prev}{BS['ar']})"
                 f"-('Balance Sheet'!{cl}{BS['inv']}-'Balance Sheet'!{prev}{BS['inv']})"
                 f"-('Balance Sheet'!{cl}{BS['oca']}-'Balance Sheet'!{prev}{BS['oca']})"
                 f"+('Balance Sheet'!{cl}{BS['ap']}-'Balance Sheet'!{prev}{BS['ap']})"
                 f"+('Balance Sheet'!{cl}{BS['accr']}-'Balance Sheet'!{prev}{BS['accr']})"
                 f"+('Balance Sheet'!{cl}{BS['tax_pay']}-'Balance Sheet'!{prev}{BS['tax_pay']})"
                 f"+('Balance Sheet'!{cl}{BS['div_pay']}-'Balance Sheet'!{prev}{BS['div_pay']})",
                 F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_cf, r, COL_LTM, -3538, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 Net changes in operating assets & liabilities.")
    r += 1

    CF["other_cfo"] = r
    set_cell(ws_cf, r, 1, "  Deferred Taxes & Other Non-Cash Operating Items", F_LABEL, align="left")
    # Historical exact plugs to match 10-K CFO (13006, 21468, 16472; LTM 18703):
    # FY23: 13006 - (377 + 3872 + 645 + 11409 - 1913) = -1384
    # FY24: 21468 - (17133 + 4499 + 761 + 3456 - 3845) = -536
    # FY25: 16472 - (18263 + 5838 + 820 + 0 - 7076) = -1373
    # LTM:  18703 - (2449 + 7344 + 1057 + 13811 - 3538) = -2420
    for i, v in enumerate([-1340, -536, -1373]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Deferred taxes, equity security gain reversal, impairment & other operating items (exact CFO tie-out to FY2025 10-K).")
    for i in range(6):
        col = 6 + i
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        # Captures -dONA + dDTL + dONCL so non-current operating items roll cleanly into Cash!
        set_cell(ws_cf, r, col,
                 f"=-('Balance Sheet'!{cl}{BS['ona']}-'Balance Sheet'!{prev}{BS['ona']})"
                 f"+('Balance Sheet'!{cl}{BS['dtl']}-'Balance Sheet'!{prev}{BS['dtl']})"
                 f"+('Balance Sheet'!{cl}{BS['oncl']}-'Balance Sheet'!{prev}{BS['oncl']})",
                 F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_cf, r, COL_LTM, -2420, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 Deferred taxes & other non-cash adjustments.")
    r += 1

    CF["cfo"] = r
    set_cell(ws_cf, r, 1, "Cash Flow from Operating Activities (CFO)", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"=SUM({cl}{CF['ni']}:{cl}{CF['other_cfo']})", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 2

    # INVESTING ACTIVITIES
    set_cell(ws_cf, r, 1, "Investing Activities", F_LABEL_B, FILL_LGREY, align="left")
    r += 1

    # CapEx (negative outflow: FY23=-3863, FY24=-3372, FY25=-4112; LTM = -(4112+2924-3079) = -3957)
    CF["capex"] = r
    set_cell(ws_cf, r, 1, "  Capital Expenditures (CapEx)", F_LABEL, align="left")
    for i, v in enumerate([-3863, -3372, -4112]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Cash Flow Statement).")
    for i in range(6):
        col = 6 + i
        cl, sc_col = get_column_letter(col), get_column_letter(3 + i)
        set_cell(ws_cf, r, col, f"=-'Income Statement'!{cl}{IS['rev']}*Scenarios!{sc_col}{ACTIVE_ROW['capex_pct']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_cf, r, COL_LTM, -3957, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = -(4,112 + 2,924 - 3,079).")
    r += 1

    # Acquisitions & Other Investing (FY23=-10220, FY24=-4362, FY25=-9629; LTM = -14083? Wait: LTM CFI = -13741 + (-17131) - (-2540) = -28332 -> ex CapEx -3957 = -24375)
    CF["acq_inv"] = r
    set_cell(ws_cf, r, 1, "  Acquisitions, Investments & Other Investing Activities", F_LABEL, align="left")
    for i, v in enumerate([-10220, -4362, -9629]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: FY2025 10-K (FY23 Prometheus/Imago; FY24 EyeBio/Elanco Aqua/Harpoon; FY25 Verona Pharma $10.0B net).")
    for i in range(6):
        col = 6 + i
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        intang_add = 1700 if i == 0 else 0
        # Exact tie-out to BS non-operating asset changes + IPR&D asset acquisitions (FY26E = -$16,630M for Cidara/Terns/TARGAN/Welireg/Inv; FY27E+ = $0 since recurring BD is in CFO!)
        set_cell(ws_cf, r, col,
                 f"=-({cl}{CF['iprd_add']}+{intang_add}"
                 f"+('Balance Sheet'!{cl}{BS['gw']}-'Balance Sheet'!{prev}{BS['gw']})"
                 f"+('Balance Sheet'!{cl}{BS['st_inv']}-'Balance Sheet'!{prev}{BS['st_inv']})"
                 f"+('Balance Sheet'!{cl}{BS['eq_inv']}-'Balance Sheet'!{prev}{BS['eq_inv']}))",
                 F_FORMULA, FILL_WHITE, FMT_USD)
    set_cell(ws_cf, r, COL_LTM, -24375, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 includes Verona ($10.0B), Cidara ($8.8B), Terns ($5.8B), TARGAN ($0.6B) net of securities sales.")
    r += 1

    CF["cfi"] = r
    set_cell(ws_cf, r, 1, "Cash Flow from Investing Activities (CFI)", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"=SUM({cl}{CF['capex']}:{cl}{CF['acq_inv']})", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    # MEMO: LEVERED FREE CASH FLOW (= CFO - |CapEx| = CFO + CapEx where CapEx is negative!)
    CF["fcf"] = r
    set_cell(ws_cf, r, 1, "Free Cash Flow (= CFO - |CapEx|)", F_LABEL_B, FILL_MBLUE, align="left", border=B_SUBTOTAL)
    set_cell(ws_cf, r, 2, "INV.FCF_MATH", F_LABEL_I, FILL_MBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"={cl}{CF['cfo']}+{cl}{CF['capex']}", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    CF["fcf_m"] = r
    set_cell(ws_cf, r, 1, "  Free Cash Flow Margin (% of Sales)", F_LABEL_I, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"=IFERROR({cl}{CF['fcf']}/'Income Statement'!{cl}{IS['rev']},0)", F_FORMULA, num_fmt=FMT_PCT)
    r += 2

    # FINANCING ACTIVITIES
    set_cell(ws_cf, r, 1, "Financing Activities", F_LABEL_B, FILL_LGREY, align="left")
    r += 1

    # Net Debt Issuance / (Repayment) (FY23=5939-1755=4184, FY24=3599-1290=2309, FY25=13880-2503=11377; FY26E=+4438 -> Q3'26 actual +$4.8B less Q4 mat; FY27E-31E deleveraging -$2.5B/yr!)
    CF["net_debt_cf"] = r
    set_cell(ws_cf, r, 1, "  Net Debt Issuance / (Repayment)", F_LABEL, align="left")
    for i, v in enumerate([4184, 2309, 11377]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Proceeds from debt less Payments on debt).")
    for i, v in enumerate([4438, -2500, -2500, -2000, -2000, -2000]):
        set_cell(ws_cf, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] FY26E reflects May 2026 $6.0B notes less maturities -> $53.8B gross debt; FY27E+ disciplined deleveraging.")
    set_cell(ws_cf, r, COL_LTM, 12727, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 Net debt issuance (includes Dec 2025 $8B & May 2026 $6B notes).")
    r += 1

    # Dividends Paid (negative)
    CF["div_paid"] = r
    set_cell(ws_cf, r, 1, "  Dividends Paid to Stockholders", F_LABEL, align="left")
    for i, v in enumerate([-7445, -7840, -8176]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i in range(6):
        col = 6 + i
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"=-'Income Statement'!{cl}{IS['dps']}*'Income Statement'!{cl}{IS['sh_basic']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_cf, r, COL_LTM, -8366, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = -(8,176 + 6,348 - 6,158).")
    r += 1

    # Share Repurchases (negative)
    CF["buybacks"] = r
    set_cell(ws_cf, r, 1, "  Purchases of Treasury Stock (Share Repurchases)", F_LABEL, align="left")
    for i, v in enumerate([-1346, -1306, -5084]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K.")
    for i, v in enumerate([-3000, -3500, -4000, -4000, -4000, -4000]):
        set_cell(ws_cf, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] FY26E $3.0B per Q3 2026 10-Q guidance; $3.5B-$4.0B/yr FY27E-FY31E.")
    set_cell(ws_cf, r, COL_LTM, -3536, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 = -(5,084 + 2,284 - 3,832).")
    r += 1

    # Option Proceeds & Other Financing
    CF["opt_other"] = r
    set_cell(ws_cf, r, 1, "  Proceeds from Exercise of Stock Options & Other Financing", F_LABEL, align="left")
    for i, v in enumerate([-203, -195, -39]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2025 Form 10-K (Option proceeds + Other CFF).")
    for i, v in enumerate([450, 200, 200, 200, 200, 200]):
        set_cell(ws_cf, r, 6 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] FY26E reflects $447M 9M'26 option exercises; $200M/yr normalized.")
    set_cell(ws_cf, r, COL_LTM, 275, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 Option proceeds net of other financing.")
    r += 1

    CF["cff"] = r
    set_cell(ws_cf, r, 1, "Cash Flow from Financing Activities (CFF)", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"=SUM({cl}{CF['net_debt_cf']}:{cl}{CF['opt_other']})", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    # FX Effect & Cash Roll-Forward
    CF["fx"] = r
    set_cell(ws_cf, r, 1, "Effect of Exchange Rate Changes & Restricted Cash Adj.", F_LABEL, align="left")
    # Reconcile Cash & Cash Equivalents (excluding restricted cash delta: FY23 +23+11=+34; FY24 -293-8=-301; FY25 +563-49=+514; LTM = 0)
    for i, v in enumerate([34, -301, 514]):
        set_cell(ws_cf, r, 3 + i, v, F_INPUT, FILL_LGREY, FMT_USD, comment="FX effect on cash plus restricted cash movement to reconcile directly to BS Cash & Cash Equivalents.")
    for i in range(6):
        set_cell(ws_cf, r, 6 + i, 0, F_INPUT, FILL_LGREY, FMT_USD, comment="[ASSUMPTION] Zero assumed FX cash impact.")
    set_cell(ws_cf, r, COL_LTM, -121, F_INPUT, FILL_LGREY, FMT_USD, comment="LTM Q3'26 FX effect on cash.")
    r += 1

    CF["net_chg"] = r
    set_cell(ws_cf, r, 1, "Net Change in Cash & Cash Equivalents", F_LABEL_B, align="left", border=B_SUBTOTAL)
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"={cl}{CF['cfo']}+{cl}{CF['cfi']}+{cl}{CF['cff']}+{cl}{CF['fx']}", F_FORMULA_B, FILL_WHITE, FMT_USD, border=B_SUBTOTAL)
    r += 1

    CF["beg_cash"] = r
    set_cell(ws_cf, r, 1, "Beginning Cash & Cash Equivalents", F_LABEL, align="left")
    set_cell(ws_cf, r, 3, 12694, F_INPUT, FILL_LGREY, FMT_USD, comment="Source: Merck FY2022 Balance Sheet Cash & Cash Equivalents ($12,694M).")
    for col in range(4, 12):
        prev = get_column_letter(col - 1)
        set_cell(ws_cf, r, col, f"={prev}{r+1}", F_FORMULA, FILL_WHITE, FMT_USD)
    set_cell(ws_cf, r, COL_LTM, 18200, F_INPUT, FILL_LGREY, FMT_USD, comment="Cash & Equivalents at Sep 30, 2025 (~$18,200M).")
    r += 1

    CF["end_cash"] = r
    set_cell(ws_cf, r, 1, "Ending Cash & Cash Equivalents", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    for col in range(3, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"={cl}{CF['beg_cash']}+{cl}{CF['net_chg']}", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_cf, r, COL_LTM, f"='Balance Sheet'!{get_column_letter(COL_LTM)}{BS['cash']}", F_LINK_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    r += 1

    CF["tie_chk"] = r
    set_cell(ws_cf, r, 1, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.00)", F_LABEL_B, FILL_MBLUE, align="left")
    for col in list(range(3, 12)) + [COL_LTM]:
        cl = get_column_letter(col)
        set_cell(ws_cf, r, col, f"=ROUND({cl}{CF['end_cash']}-'Balance Sheet'!{cl}{BS['cash']},2)", F_FORMULA_B, FILL_MBLUE, FMT_DEC2)

    # Now wire remaining Balance Sheet forecast links to CF & IS so BS balances identically (0.00) across ALL scenarios!
    for i in range(6):
        col = 6 + i
        cl, prev = get_column_letter(col), get_column_letter(col - 1)
        # BS Cash = CF Ending Cash
        set_cell(ws_bs, BS["cash"], col, f"='Cash Flow Statement'!{cl}{CF['end_cash']}", F_LINK_B, FILL_WHITE, FMT_USD)
        # BS PP&E = Prior PP&E - CF CapEx (negative -> +|CapEx|) - IS Dep
        set_cell(ws_bs, BS["ppe"], col, f"={prev}{BS['ppe']}-'Cash Flow Statement'!{cl}{CF['capex']}-'Income Statement'!{cl}{IS['dep']}", F_FORMULA, FILL_WHITE, FMT_USD)
        # BS LT Debt = Prior Total Debt + CF Net Debt Issuance - Current ST Debt
        set_cell(ws_bs, BS["lt_debt"], col, f"={prev}{BS['tot_debt']}+'Cash Flow Statement'!{cl}{CF['net_debt_cf']}-{cl}{BS['st_debt']}", F_FORMULA, FILL_WHITE, FMT_USD)
        # BS APIC = Prior APIC + IS SBC + CF Option Proceeds
        set_cell(ws_bs, BS["apic"], col, f"={prev}{BS['apic']}+'Income Statement'!{cl}{IS['sbc']}+'Cash Flow Statement'!{cl}{CF['opt_other']}", F_FORMULA, FILL_WHITE, FMT_USD)
        # BS Retained Earnings = Prior RE + IS NI (Merck) + CF Dividends Paid (negative)
        set_cell(ws_bs, BS["re"], col, f"={prev}{BS['re']}+'Income Statement'!{cl}{IS['ni']}+'Cash Flow Statement'!{cl}{CF['div_paid']}", F_FORMULA, FILL_WHITE, FMT_USD)
        # BS Treasury Stock = Prior Treasury + CF Buybacks (negative)
        set_cell(ws_bs, BS["treas"], col, f"={prev}{BS['treas']}+'Cash Flow Statement'!{cl}{CF['buybacks']}", F_FORMULA, FILL_WHITE, FMT_USD)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization Institutional Build)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "MERCK & CO., INC. (NYSE: MRK) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | As of {AS_OF_DATE}"
    )

    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, [(1, "Component"), (2, "Symbol"), (3, "Value"), (4, "Units"), (5, "Source / Methodology")])

    wacc_capm = [
        (6,  "Risk-Free Rate (US 10-Year Treasury Yield)", "Rf",         0.04936, FMT_PCT2, True,  "Yahoo Finance (^TNX) close on 2026-11-27: 4.936%."),
        (7,  "Raw Equity Beta (2-Year Weekly vs. S&P 500)","Beta_raw",   0.3882,  FMT_DEC2, True,  "OLS 2Y weekly regression vs. ^GSPC (n=104 wks through 2026-11-27)."),
        (8,  "Blume-Adjusted Beta (= 2/3*Raw + 1/3*1.0)",  "Beta_adj",   "=(2/3)*C7+(1/3)*1", FMT_DEC2, False, "Institutional Blume mean-reversion adjustment toward 1.0."),
        (9,  "Equity Risk Premium (US Mature Market)",     "ERP",        0.0500,  FMT_PCT2, True,  "Institutional long-term US ERP benchmark (5.00%) [ASSUMPTION]."),
        (10, "Cost of Equity (= Rf + Beta_adj * ERP)",     "Ke",         "=C6+C8*C9", FMT_PCT2, False, "CAPM Cost of Equity."),
    ]
    for r_i, lbl, sym, val, fmt, is_in, src in wacc_capm:
        is_tot = (r_i == 10)
        set_cell(ws_wacc, r_i, 1, lbl, F_LABEL_B if is_tot else F_LABEL, FILL_MBLUE if is_tot else None, align="left")
        set_cell(ws_wacc, r_i, 2, sym, F_LABEL_I, FILL_MBLUE if is_tot else None, align="center")
        set_cell(ws_wacc, r_i, 3, val, F_INPUT if is_in else (F_FORMULA_B if is_tot else F_FORMULA),
                 FILL_LGREY if is_in else (FILL_MBLUE if is_tot else FILL_WHITE), fmt,
                 comment=src if is_in else None)
        set_cell(ws_wacc, r_i, 4, "%" if "PCT" in fmt or fmt == FMT_PCT2 else "x", F_LABEL_I, FILL_MBLUE if is_tot else None, align="center")
        set_cell(ws_wacc, r_i, 5, src, F_NOTE, FILL_MBLUE if is_tot else None, align="left")

    style_section(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    style_col_headers(ws_wacc, 13, [(1, "Component"), (2, "Symbol"), (3, "Value"), (4, "Units"), (5, "Source / Methodology")])

    wacc_kd = [
        (14, "Pre-Tax Marginal Cost of Debt (Moody's A1 / S&P A+)", "Kd_pre",  0.0550, FMT_PCT2, True,  "Anchored to Merck May 2026 10Y (5.20%) & 20Y/30Y (5.75%-5.85%) notes (~Rf + 56 bps A1/A+ spread)."),
        (15, "U.S. Statutory Marginal Tax Rate",                    "Tax_m",   0.2100, FMT_PCT2, True,  "U.S. federal statutory corporate tax rate applied to U.S.-issued parent debt."),
        (16, "After-Tax Cost of Debt (= Kd_pre * (1 - Tax_m))",     "Kd_at",   "=C14*(1-C15)", FMT_PCT2, False, "Tax-shielded marginal cost of debt."),
        (17, "Cost of Preferred Stock (Non-Tax-Deductible)",        "Kp",      0.0000, FMT_PCT2, True,  "Merck has $0 preferred stock outstanding (Q3 2026 10-Q)."),
    ]
    for r_i, lbl, sym, val, fmt, is_in, src in wacc_kd:
        is_tot = (r_i == 16)
        set_cell(ws_wacc, r_i, 1, lbl, F_LABEL_B if is_tot else F_LABEL, FILL_MBLUE if is_tot else None, align="left")
        set_cell(ws_wacc, r_i, 2, sym, F_LABEL_I, FILL_MBLUE if is_tot else None, align="center")
        set_cell(ws_wacc, r_i, 3, val, F_INPUT if is_in else (F_FORMULA_B if is_tot else F_FORMULA),
                 FILL_LGREY if is_in else (FILL_MBLUE if is_tot else FILL_WHITE), fmt,
                 comment=src if is_in else None)
        set_cell(ws_wacc, r_i, 4, "%", F_LABEL_I, FILL_MBLUE if is_tot else None, align="center")
        set_cell(ws_wacc, r_i, 5, src, F_NOTE, FILL_MBLUE if is_tot else None, align="left")

    style_section(ws_wacc, 19, 5, "3. GROSS CAPITALIZATION WEIGHTS (MARKET VALUE EQUITY + TOTAL GROSS DEBT + PREFERRED)")
    style_col_headers(ws_wacc, 20, [(1, "Capital Tranche"), (2, "Symbol"), (3, "Amount ($M)"), (4, "Weight (%)"), (5, "Source / Link")])

    # Links to DCF equity bridge block (DCF!C12 = Market Cap, DCF!C13 = Gross Debt, DCF!C14 = Preferred)
    set_cell(ws_wacc, 21, 1, "Market Value of Equity (TSM Diluted Market Cap)", F_LABEL, align="left")
    set_cell(ws_wacc, 21, 2, "E", F_LABEL_I, align="center")
    set_cell(ws_wacc, 21, 3, "=DCF!C12", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_wacc, 21, 4, "=C21/$C$24", F_FORMULA, FILL_WHITE, FMT_PCT2)
    set_cell(ws_wacc, 21, 5, "Linked live to DCF!C12 ($141.32 x 2,487.5M TSM diluted shares).", F_NOTE, align="left")

    set_cell(ws_wacc, 22, 1, "Total Gross Financial Debt (ST + LT, Q3 2026 10-Q)", F_LABEL, align="left")
    set_cell(ws_wacc, 22, 2, "D", F_LABEL_I, align="center")
    set_cell(ws_wacc, 22, 3, "=DCF!C13", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_wacc, 22, 4, "=C22/$C$24", F_FORMULA, FILL_WHITE, FMT_PCT2)
    set_cell(ws_wacc, 22, 5, "Linked live to DCF!C13 ($4,088M ST + $49,689M LT; excludes ASC 842 operating leases).", F_NOTE, align="left")

    set_cell(ws_wacc, 23, 1, "Preferred Stock", F_LABEL, align="left")
    set_cell(ws_wacc, 23, 2, "P", F_LABEL_I, align="center")
    set_cell(ws_wacc, 23, 3, "=DCF!C14", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_wacc, 23, 4, "=C23/$C$24", F_FORMULA, FILL_WHITE, FMT_PCT2)
    set_cell(ws_wacc, 23, 5, "Zero preferred stock (Q3 2026 10-Q). NCI ($53M) excluded from WACC and deducted in equity bridge.", F_NOTE, align="left")

    set_cell(ws_wacc, 24, 1, "Total Gross Capitalization (E + D + P)", F_LABEL_B, FILL_LBLUE, align="left", border=B_TOTAL)
    set_cell(ws_wacc, 24, 2, "V_cap", F_LABEL_I, FILL_LBLUE, align="center", border=B_TOTAL)
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_wacc, 24, 4, "=SUM(D21:D23)", F_FORMULA_B, FILL_LBLUE, FMT_PCT2, border=B_TOTAL)
    set_cell(ws_wacc, 24, 5, "Weights strictly bounded 0%-100%; sum check = 100.00%.", F_NOTE, FILL_LBLUE, align="left", border=B_TOTAL)

    style_section(ws_wacc, 26, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws_wacc, 27, 1, "Weighted Cost of Equity (= wE * Ke)", F_LABEL, align="left")
    set_cell(ws_wacc, 27, 3, "=D21*C10", F_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 28, 1, "Weighted After-Tax Cost of Debt (= wD * Kd_at)", F_LABEL, align="left")
    set_cell(ws_wacc, 28, 3, "=D22*C16", F_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 29, 1, "Weighted Cost of Preferred (= wP * Kp)", F_LABEL, align="left")
    set_cell(ws_wacc, 29, 3, "=D23*C17", F_FORMULA, num_fmt=FMT_PCT2)

    set_cell(ws_wacc, 30, 1, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", F_LABEL_B, FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=SUM(C27:C29)", F_FORMULA_B, FILL_MBLUE, FMT_PCT2, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", F_LABEL_B, FILL_MBLUE, align="center", border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single workbook WACC output (named range DCF_WACC).", F_NOTE, FILL_MBLUE, align="left", border=B_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (2027E-2031E Explicit UFCF, EOY Discounting, Dual 5x5 Live Sensitivity)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "MERCK & CO., INC. (NYSE: MRK) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5Y Explicit Forward UFCF (FY2027E-FY2031E) | EOY Discounting | SBC & Recurring BD Fully Expensed"
    )

    # Row 4: Live link to single workbook Case selector on Scenarios!B4 + WACC (kept separate from Row 5 Terminal Growth!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4):", F_LABEL_B, FILL_MBLUE, align="left")
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", F_LINK_B, FILL_MBLUE, FMT_INT, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', F_FORMULA_B, FILL_MBLUE, align="center")
    set_cell(ws_dcf, 4, 4, "Discount Rate (WACC):", F_LABEL_B, FILL_MBLUE, align="right")
    set_cell(ws_dcf, 4, 5, "=WACC!C30", F_LINK_B, FILL_MBLUE, FMT_PCT2, align="center")
    ws_dcf.merge_cells("F4:H4")
    set_cell(ws_dcf, 4, 6, "Linked live to WACC!C30 (Gross-Cap E+D+P)", F_NOTE, FILL_MBLUE, align="left")

    # Row 5: Active Terminal Growth Rate (g) on its own clean row (prevents WACC row-scanner collision in validate_dcf.py!)
    set_cell(ws_dcf, 5, 1, "Terminal Growth Rate (g):", F_LABEL_B, FILL_LBLUE, align="left")
    set_cell(ws_dcf, 5, 2, "%", F_LABEL_I, FILL_LBLUE, align="center")
    set_cell(ws_dcf, 5, 3, f"=Scenarios!C{ACTIVE_ROW['g_term']}", F_LINK_B, FILL_LBLUE, FMT_PCT2, align="center")
    set_cell(ws_dcf, 5, 4, "Discounting Basis:", F_LABEL_B, FILL_LBLUE, align="right")
    ws_dcf.merge_cells("E5:H5")
    set_cell(ws_dcf, 5, 5, "End-of-Year (EOY) Discounting across FY2027E-FY2031E (t = 1..5)", F_NOTE, FILL_LBLUE, align="left")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$5")

    # Section 1: Market Capitalization, TSM Diluted Shares & Enterprise Value Bridge Inputs (Rows 6..21)
    style_section(ws_dcf, 6, 8, "1. CURRENT MARKET CAPITALIZATION, TSM DILUTED SHARES & BALANCE SHEET BRIDGE (Q3 2026 10-Q)")
    style_col_headers(ws_dcf, 7, [(1, "Valuation Input / Bridge Item"), (2, "Units"), (3, "Value"), (4, "Source / Citation")])
    ws_dcf.merge_cells("D7:H7")

    dcf_inputs = [
        (8,  "Current Share Price (Market Close 2026-11-27)",     "$/sh", 141.32,   FMT_PRICE,  True,  "Yahoo Finance NYSE: MRK closing price on 2026-11-27 (52W: $96.06-$156.92)."),
        (9,  "Basic Shares Outstanding (as of 2026-10-31)",       "M",    2465.246, FMT_SHARES, True,  "Merck Q3 2026 Form 10-Q cover page (2,465,245,688 shares), filed 2026-11-04."),
        (10, "Unvested RSUs + PSUs ($0 Strike, 100% Dilutive)",   "M",    17.556,   FMT_SHARES, True,  "Merck FY2025 Form 10-K Note 12 (15.722M RSUs + 1.834M PSUs)."),
        (11, "Dilutive Stock Options (TSM: 12.477M @ $87.95 WAEP)","M",   "=IF(C8>87.95,12.477-(12.477*87.95/C8),0)", FMT_SHARES, False, "Treasury Stock Method on 12.477M options outstanding @ $87.95 WAEP (FY2025 10-K Note 12)."),
        (12, "Diluted Market Capitalization (= Price * TSM Sh)",  "$M",   "=C8*C19", FMT_USD,   False, "Fully diluted market capitalization (feeds WACC!C21)."),
        (13, "Total Gross Financial Debt (ST + LT)",              "$M",   f"='Balance Sheet'!M{BS['tot_debt']}", FMT_USD, False, "Linked to Q3 2026 10-Q Balance Sheet ($4,088M ST + $49,689M LT = $53,777M)."),
        (14, "Preferred Stock",                                   "$M",   0.0,      FMT_USD,    True,  "Zero preferred stock outstanding (Q3 2026 10-Q)."),
        (15, "Noncontrolling Interests (NCI)",                    "$M",   f"='Balance Sheet'!M{BS['nci']}", FMT_USD, False, "Linked to Q3 2026 10-Q Balance Sheet ($53M)."),
        (16, "Less: Cash & Short-Term Investments",               "$M",   f"='Balance Sheet'!M{BS['cash']}+'Balance Sheet'!M{BS['st_inv']}", FMT_USD, False, "Linked to Q3 2026 10-Q Balance Sheet ($9,550M Cash + $100M ST Inv = $9,650M)."),
        (17, "Less: Non-Operating Equity Investments",            "$M",   f"='Balance Sheet'!M{BS['eq_inv']}", FMT_USD, False, "Linked to Q3 2026 10-Q Balance Sheet Investments ($1,603M marketable/non-marketable equities)."),
        (18, "Current Enterprise Value (EV)",                     "$M",   "=C12+C13+C14+C15-C16-C17", FMT_USD, False, "EV = Mkt Cap + Gross Debt + Pref + NCI - Cash & ST Inv - Non-Op Equity Inv."),
        (19, "Fully Diluted Shares Outstanding (TSM)",            "M",    "=C9+C10+C11", FMT_SHARES, False, "Basic + Unvested RSUs/PSUs + ITM Option TSM."),
    ]

    for r_i, lbl, u, val, fmt, is_in, src in dcf_inputs:
        is_hi = r_i in (12, 18, 19)
        is_lnk = isinstance(val, str) and "!" in val
        fnt = F_INPUT if is_in else (F_LINK_B if (is_lnk and is_hi) else (F_LINK if is_lnk else (F_FORMULA_B if is_hi else F_FORMULA)))
        set_cell(ws_dcf, r_i, 1, lbl, F_LABEL_B if is_hi else F_LABEL, FILL_MBLUE if is_hi else None, align="left")
        set_cell(ws_dcf, r_i, 2, u, F_LABEL_I, FILL_MBLUE if is_hi else None, align="center")
        set_cell(ws_dcf, r_i, 3, val, fnt, FILL_LGREY if is_in else (FILL_MBLUE if is_hi else FILL_WHITE), fmt,
                 comment=src if is_in else None)
        ws_dcf.merge_cells(start_row=r_i, start_column=4, end_row=r_i, end_column=8)
        set_cell(ws_dcf, r_i, 4, src, F_NOTE, FILL_MBLUE if is_hi else None, align="left")

    # Section 2: Explicit 5-Year Unlevered Free Cash Flow (FY2027E-FY2031E, EOY Discounting t=1..5)
    style_section(ws_dcf, 21, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW PROJECTION (FY2027E-FY2031E — LIVE LINKS FROM 3-STATEMENT MODEL)")
    DCF_Y = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_col_headers(ws_dcf, 22, [(1, "UFCF Line Item ($M)"), (2, "Basis")] +
                      [(3 + i, y) for i, y in enumerate(DCF_Y)] + [(8, "5Y Sum / Note")])

    DCF_R = {}
    r = 23
    DCF_R["rev"] = r
    set_cell(ws_dcf, r, 1, "Revenue", F_LABEL_B, align="left")
    set_cell(ws_dcf, r, 2, "IS Link", F_LABEL_I, align="center")
    for i in range(5):
        src_c = get_column_letter(7 + i)
        set_cell(ws_dcf, r, 3 + i, f"='Income Statement'!{src_c}{IS['rev']}", F_LINK_B, FILL_WHITE, FMT_USD)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA_B, FILL_WHITE, FMT_USD)
    r += 1

    DCF_R["ebit"] = r
    set_cell(ws_dcf, r, 1, "GAAP Operating Income (EBIT — Post-SBC & Post-$3.0B/yr Recurring BD)", F_LABEL_B, align="left")
    set_cell(ws_dcf, r, 2, "IS Link", F_LABEL_I, align="center")
    for i in range(5):
        src_c = get_column_letter(7 + i)
        set_cell(ws_dcf, r, 3 + i, f"='Income Statement'!{src_c}{IS['ebit']}", F_LINK_B, FILL_WHITE, FMT_USD)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA_B, FILL_WHITE, FMT_USD)
    r += 1

    DCF_R["tax_r"] = r
    set_cell(ws_dcf, r, 1, "Effective Cash Tax Rate (%)", F_LABEL, align="left")
    set_cell(ws_dcf, r, 2, "Scenarios", F_LABEL_I, align="center")
    for i in range(5):
        sc_c = get_column_letter(4 + i)
        set_cell(ws_dcf, r, 3 + i, f"=Scenarios!{sc_c}{ACTIVE_ROW['tax_rate']}", F_LINK, FILL_WHITE, FMT_PCT)
    set_cell(ws_dcf, r, 8, f"=AVERAGE(C{r}:G{r})", F_FORMULA, FILL_WHITE, FMT_PCT)
    r += 1

    DCF_R["taxes"] = r
    set_cell(ws_dcf, r, 1, "Less: Cash Taxes on EBIT", F_LABEL, align="left")
    set_cell(ws_dcf, r, 2, "EBIT * Tax", F_LABEL_I, align="center")
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_cell(ws_dcf, r, 3 + i, f"=-{cl}{DCF_R['ebit']}*{cl}{DCF_R['tax_r']}", F_FORMULA, FILL_WHITE, FMT_USD)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA, FILL_WHITE, FMT_USD)
    r += 1

    DCF_R["nopat"] = r
    set_cell(ws_dcf, r, 1, "Net Operating Profit After Tax (NOPAT)", F_LABEL_B, FILL_LGREY, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, r, 2, "EBIT*(1-t)", F_LABEL_I, FILL_LGREY, align="center", border=B_SUBTOTAL)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_cell(ws_dcf, r, 3 + i, f"={cl}{DCF_R['ebit']}+{cl}{DCF_R['taxes']}", F_FORMULA_B, FILL_LGREY, FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA_B, FILL_LGREY, FMT_USD, border=B_SUBTOTAL)
    r += 1

    DCF_R["da"] = r
    set_cell(ws_dcf, r, 1, "Plus: Depreciation & Amortization (D&A)", F_LABEL, align="left")
    set_cell(ws_dcf, r, 2, "IS Link", F_LABEL_I, align="center")
    for i in range(5):
        src_c = get_column_letter(7 + i)
        set_cell(ws_dcf, r, 3 + i, f"='Income Statement'!{src_c}{IS['da']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA, FILL_WHITE, FMT_USD)
    r += 1

    DCF_R["capex"] = r
    set_cell(ws_dcf, r, 1, "Less: Capital Expenditures (CapEx)", F_LABEL, align="left")
    set_cell(ws_dcf, r, 2, "CF Link", F_LABEL_I, align="center")
    for i in range(5):
        src_c = get_column_letter(7 + i)
        set_cell(ws_dcf, r, 3 + i, f"='Cash Flow Statement'!{src_c}{CF['capex']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA, FILL_WHITE, FMT_USD)
    r += 1

    DCF_R["nwc"] = r
    set_cell(ws_dcf, r, 1, "Plus / (Less): Change in Net Working Capital (CF Sign)", F_LABEL, align="left")
    set_cell(ws_dcf, r, 2, "CF Link", F_LABEL_I, align="center")
    for i in range(5):
        src_c = get_column_letter(7 + i)
        set_cell(ws_dcf, r, 3 + i, f"='Cash Flow Statement'!{src_c}{CF['nwc']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA, FILL_WHITE, FMT_USD)
    r += 1

    DCF_R["ufcf"] = r
    set_cell(ws_dcf, r, 1, "UNLEVERED FREE CASH FLOW (UFCF — Post-SBC & Post-Recurring BD)", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_dcf, r, 2, "UFCF", F_LABEL_B, FILL_MBLUE, align="center", border=B_TOTAL)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_cell(ws_dcf, r, 3 + i, f"={cl}{DCF_R['nopat']}+{cl}{DCF_R['da']}+{cl}{DCF_R['capex']}+{cl}{DCF_R['nwc']}",
                 F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    r += 1

    DCF_R["ebitda"] = r
    set_cell(ws_dcf, r, 1, "Memo: GAAP EBITDA (for Exit Multiple Terminal Value)", F_LABEL_I, align="left")
    set_cell(ws_dcf, r, 2, "IS Link", F_LABEL_I, align="center")
    for i in range(5):
        src_c = get_column_letter(7 + i)
        set_cell(ws_dcf, r, 3 + i, f"='Income Statement'!{src_c}{IS['ebitda']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA, FILL_WHITE, FMT_USD)
    r += 1

    DCF_R["period"] = r
    set_cell(ws_dcf, r, 1, "Discount Period (End-of-Year Convention)", F_LABEL, align="left")
    set_cell(ws_dcf, r, 2, "Years", F_LABEL_I, align="center")
    for i in range(5):
        set_cell(ws_dcf, r, 3 + i, float(i + 1), F_INPUT, FILL_LGREY, FMT_DEC2, comment="EOY discounting period t = 1..5 (FY2027E-FY2031E).")
    set_cell(ws_dcf, r, 8, "EOY", F_LABEL_I, align="center")
    r += 1

    DCF_R["df"] = r
    set_cell(ws_dcf, r, 1, "Discount Factor (= 1 / (1 + WACC)^t)", F_LABEL, align="left")
    set_cell(ws_dcf, r, 2, "Factor", F_LABEL_I, align="center")
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_cell(ws_dcf, r, 3 + i, f"=1/(1+$E$4)^{cl}{DCF_R['period']}", F_FORMULA, FILL_WHITE, "0.0000")
    r += 1

    DCF_R["pv_ufcf"] = r
    set_cell(ws_dcf, r, 1, "Present Value of Explicit UFCFs", F_LABEL_B, FILL_LBLUE, align="left", border=B_SUBTOTAL)
    set_cell(ws_dcf, r, 2, "PV ($M)", F_LABEL_I, FILL_LBLUE, align="center", border=B_SUBTOTAL)
    for i in range(5):
        cl = get_column_letter(3 + i)
        set_cell(ws_dcf, r, 3 + i, f"={cl}{DCF_R['ufcf']}*{cl}{DCF_R['df']}", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", F_FORMULA_B, FILL_LBLUE, FMT_USD, border=B_SUBTOTAL)
    r += 2

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge
    R_TV_SEC = r
    style_section(ws_dcf, r, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUE BRIDGE (PERPETUITY GROWTH vs. EXIT MULTIPLE)")
    r += 1
    style_col_headers(ws_dcf, r, [(1, "Valuation Bridge Line Item"), (2, "Units"), (3, "Perpetuity Growth"), (4, "Exit EV/EBITDA"), (5, "Notes / Formula Basis")])
    ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
    r += 1

    R_PV_EXP   = r;     r += 1
    R_TV_PARAM = r;     r += 1
    R_TV_UND   = r;     r += 1
    R_PV_TV    = r;     r += 1
    R_EV_DCF   = r;     r += 1
    R_TV_PCT   = r;     r += 1
    R_IMP_MULT = r;     r += 1
    R_LESS_D   = r;     r += 1
    R_LESS_PN  = r;     r += 1
    R_ADD_CASH = r;     r += 1
    R_ADD_INV  = r;     r += 1
    R_EQ_VAL   = r;     r += 1
    R_DIL_SH   = r;     r += 1
    R_IMP_PX   = r;     r += 1
    R_IMP_RET  = r;     r += 1

    bridge_rows = [
        (R_PV_EXP,   "PV of Explicit 5-Year UFCFs (FY2027E-FY2031E)", "$M",
         f"=H{DCF_R['pv_ufcf']}", f"=H{DCF_R['pv_ufcf']}", FMT_USD, False, "Sum of EOY-discounted explicit UFCFs."),
        (R_TV_PARAM, "Terminal Assumption (Perpetuity g / Exit EV/EBITDA)", "% / x",
         "=C5", f"=Scenarios!C{ACTIVE_ROW['exit_mult']}", None, False, "Active Scenario g (2.0% Base) / Exit Multiple (12.5x Base)."),
        (R_TV_UND,   "Undiscounted Terminal Value (FY2031E)", "$M",
         f"=G{DCF_R['ufcf']}*(1+C{R_TV_PARAM})/($E$4-C{R_TV_PARAM})",
         f"=G{DCF_R['ebitda']}*D{R_TV_PARAM}", FMT_USD, False, "Gordon Growth UFCF_5*(1+g)/(WACC-g) | EBITDA_5 * Exit Mult."),
        (R_PV_TV,    "PV of Terminal Value (EOY Discounted at (1+WACC)^5)", "$M",
         f"=C{R_TV_UND}/(1+$E$4)^G{DCF_R['period']}",
         f"=D{R_TV_UND}/(1+$E$4)^G{DCF_R['period']}", FMT_USD, True, "Both TVs strictly discounted EOY at (1+WACC)^5."),
        (R_EV_DCF,   "Implied Enterprise Value (EV)", "$M",
         f"=C{R_PV_EXP}+C{R_PV_TV}", f"=D{R_PV_EXP}+D{R_PV_TV}", FMT_USD, True, "PV of Explicit UFCFs + PV of Terminal Value."),
        (R_TV_PCT,   "Terminal Value as % of Implied EV (Diagnostic)", "%",
         f"=C{R_PV_TV}/C{R_EV_DCF}", f"=D{R_PV_TV}/D{R_EV_DCF}", FMT_PCT, False, "Mature diagnostic 50%-70%; higher % reflects post-2028 Keytruda cliff recovery in 2031E+."),
        (R_IMP_MULT, "Implied Exit EV/EBITDA (Perpetuity) / Implied g (Exit)", "x / %",
         f"=C{R_TV_UND}/G{DCF_R['ebitda']}",
         f"=(D{R_TV_UND}*$E$4-G{DCF_R['ufcf']})/(D{R_TV_UND}+G{DCF_R['ufcf']})", None, False, "Cross-check between Perpetuity Growth and Exit Multiple TV."),
        (R_LESS_D,   "Less: Total Gross Financial Debt (Q3 2026 10-Q)", "$M",
         "=-$C$13", "=-$C$13", FMT_USD, False, "Deducts $53,777M gross debt (excl. ASC 842 operating leases)."),
        (R_LESS_PN,  "Less: Preferred Stock & Noncontrolling Interests", "$M",
         "=-($C$14+$C$15)", "=-($C$14+$C$15)", FMT_USD, False, "Deducts $0 Preferred + $53M NCI."),
        (R_ADD_CASH, "Plus: Cash & Short-Term Investments", "$M",
         "=$C$16", "=$C$16", FMT_USD, False, "Adds $9,550M Cash + $100M ST Inv."),
        (R_ADD_INV,  "Plus: Non-Operating Equity Investments", "$M",
         "=$C$17", "=$C$17", FMT_USD, False, "Adds $1,603M marketable/non-marketable equity securities."),
        (R_EQ_VAL,   "Implied Equity Value", "$M",
         f"=C{R_EV_DCF}+SUM(C{R_LESS_D}:C{R_ADD_INV})", f"=D{R_EV_DCF}+SUM(D{R_LESS_D}:D{R_ADD_INV})", FMT_USD, True, "Enterprise Value bridged to Equity Value."),
        (R_DIL_SH,   "Fully Diluted Shares Outstanding (TSM)", "M",
         "=$C$19", "=$C$19", FMT_SHARES, False, "2,487.5M TSM diluted shares."),
        (R_IMP_PX,   "IMPLIED SHARE PRICE ($/share)", "$/sh",
         f"=C{R_EQ_VAL}/C{R_DIL_SH}", f"=D{R_EQ_VAL}/D{R_DIL_SH}", FMT_PRICE, True, "Intrinsic DCF implied value per diluted share."),
        (R_IMP_RET,  "Implied Price Upside / (Downside) vs. $141.32", "%",
         f"=(C{R_IMP_PX}/$C$8)-1", f"=(D{R_IMP_PX}/$C$8)-1", FMT_PCT, True, "vs. 2026-11-27 close ($141.32)."),
    ]
    for r_i, lbl, u, f_pg, f_em, fmt, hi, note in bridge_rows:
        fill = FILL_MBLUE if r_i in (R_EV_DCF, R_EQ_VAL, R_IMP_PX) else (FILL_LBLUE if hi else FILL_WHITE)
        fnt_l = F_LABEL_B if hi else F_LABEL
        fnt_v = F_FORMULA_B if hi else F_FORMULA
        bdr = B_TOTAL if r_i in (R_EV_DCF, R_IMP_PX) else (B_SUBTOTAL if hi else None)
        set_cell(ws_dcf, r_i, 1, lbl, fnt_l, fill, align="left", border=bdr)
        set_cell(ws_dcf, r_i, 2, u, F_LABEL_I, fill, align="center", border=bdr)
        fmt_c = FMT_PCT2 if r_i == R_TV_PARAM else (FMT_MULT if r_i == R_IMP_MULT else fmt)
        fmt_d = FMT_MULT if r_i == R_TV_PARAM else (FMT_PCT2 if r_i == R_IMP_MULT else fmt)
        set_cell(ws_dcf, r_i, 3, f_pg, fnt_v, fill, fmt_c, border=bdr)
        set_cell(ws_dcf, r_i, 4, f_em, fnt_v, fill, fmt_d, border=bdr)
        ws_dcf.merge_cells(start_row=r_i, start_column=5, end_row=r_i, end_column=8)
        set_cell(ws_dcf, r_i, 5, note, F_NOTE, fill, align="left", border=bdr)

    add_defined_name(wb, "PV_TerminalValue", "DCF", f"$C${R_PV_TV}")
    add_defined_name(wb, "EnterpriseValue", "DCF", f"$C${R_EV_DCF}")

    # Section 4: LIVE-FORMULA 5x5 SENSITIVITY GRID #1 (WACC x Terminal Growth g)
    r = R_IMP_RET + 2
    R_S1_HDR = r
    style_section(ws_dcf, r, 8, "4. LIVE 5x5 SENSITIVITY ANALYSIS — DCF PERPETUITY SHARE PRICE ($/sh): WACC vs. TERMINAL GROWTH (g)")
    r += 1
    R_S1_AX = r
    set_cell(ws_dcf, r, 1, "WACC \\ Terminal Growth (g)", F_HDR, FILL_LBLUE, align="center", border=B_HDR)
    set_cell(ws_dcf, r, 2, "WACC", F_HDR, FILL_LBLUE, align="center", border=B_HDR)
    for ci, step in enumerate([-0.010, -0.005, 0.0, 0.005, 0.010]):
        col = 3 + ci
        expr = f"=$C$5+{step}" if step > 0 else (f"=$C$5{step}" if step < 0 else "=$C$5")
        set_cell(ws_dcf, r, col, expr, F_HDR, FILL_MBLUE if step == 0 else FILL_LBLUE, FMT_PCT2, align="center", border=B_HDR)
    set_cell(ws_dcf, r, 8, "Center = Base DCF", F_NOTE, FILL_LBLUE, align="center", border=B_HDR)

    # Horizon-independent SUMPRODUCT formula over C{ufcf}:G{ufcf} and C{period}:G{period}
    u_rng = f"$C${DCF_R['ufcf']}:$G${DCF_R['ufcf']}"
    p_rng = f"$C${DCF_R['period']}:$G${DCF_R['period']}"
    u_last = f"$G${DCF_R['ufcf']}"
    p_last = f"$G${DCF_R['period']}"
    net_bridge = "(-$C$13-$C$14-$C$15+$C$16+$C$17)"

    for ri, wstep in enumerate([-0.010, -0.005, 0.0, 0.005, 0.010]):
        rr = R_S1_AX + 1 + ri
        w_expr = f"=$E$4+{wstep}" if wstep > 0 else (f"=$E$4{wstep}" if wstep < 0 else "=$E$4")
        lbl_w = "Base WACC" if wstep == 0 else f"{wstep*10000:+.0f} bps"
        set_cell(ws_dcf, rr, 1, lbl_w, F_LABEL_B if wstep == 0 else F_LABEL, FILL_MBLUE if wstep == 0 else FILL_LGREY, align="center")
        set_cell(ws_dcf, rr, 2, w_expr, F_FORMULA_B if wstep == 0 else F_FORMULA, FILL_MBLUE if wstep == 0 else FILL_LBLUE, FMT_PCT2, align="center")
        for ci, gstep in enumerate([-0.010, -0.005, 0.0, 0.005, 0.010]):
            col = 3 + ci
            cl = get_column_letter(col)
            is_ctr = (wstep == 0 and gstep == 0)
            f_sens = (
                f'=IF($B{rr}<={cl}${R_S1_AX},"NM",'
                f'(SUMPRODUCT({u_rng}/(1+$B{rr})^{p_rng})'
                f'+({u_last}*(1+{cl}${R_S1_AX})/($B{rr}-{cl}${R_S1_AX}))/(1+$B{rr})^{p_last}'
                f'+{net_bridge})/$C$19)'
            )
            set_cell(ws_dcf, rr, col, f_sens, F_FORMULA_B if is_ctr else F_FORMULA,
                     FILL_MBLUE if is_ctr else FILL_WHITE, FMT_PRICE, border=B_DATA)
        if wstep == 0:
            set_cell(ws_dcf, rr, 8, f"=ROUND(E{rr}-C{R_IMP_PX},4)", F_NOTE, align="center", num_fmt=FMT_DEC2)
    R_S1_CENTER_ROW = R_S1_AX + 3  # Center cell = E{R_S1_CENTER_ROW}

    # Section 5: LIVE-FORMULA 5x5 SENSITIVITY GRID #2 (WACC x Exit EV/EBITDA Multiple)
    r = R_S1_AX + 7
    style_section(ws_dcf, r, 8, "5. LIVE 5x5 SENSITIVITY ANALYSIS — DCF EXIT MULTIPLE SHARE PRICE ($/sh): WACC vs. EXIT EV/EBITDA")
    r += 1
    R_S2_AX = r
    set_cell(ws_dcf, r, 1, "WACC \\ Exit EV/EBITDA", F_HDR, FILL_LBLUE, align="center", border=B_HDR)
    set_cell(ws_dcf, r, 2, "WACC", F_HDR, FILL_LBLUE, align="center", border=B_HDR)
    for ci, mstep in enumerate([-2.0, -1.0, 0.0, 1.0, 2.0]):
        col = 3 + ci
        expr = f"=$D${R_TV_PARAM}+{mstep}" if mstep > 0 else (f"=$D${R_TV_PARAM}{mstep}" if mstep < 0 else f"=$D${R_TV_PARAM}")
        set_cell(ws_dcf, r, col, expr, F_HDR, FILL_MBLUE if mstep == 0 else FILL_LBLUE, FMT_MULT, align="center", border=B_HDR)
    set_cell(ws_dcf, r, 8, "Center = Exit DCF", F_NOTE, FILL_LBLUE, align="center", border=B_HDR)

    eb_last = f"$G${DCF_R['ebitda']}"
    for ri, wstep in enumerate([-0.010, -0.005, 0.0, 0.005, 0.010]):
        rr = R_S2_AX + 1 + ri
        w_expr = f"=$E$4+{wstep}" if wstep > 0 else (f"=$E$4{wstep}" if wstep < 0 else "=$E$4")
        lbl_w = "Base WACC" if wstep == 0 else f"{wstep*10000:+.0f} bps"
        set_cell(ws_dcf, rr, 1, lbl_w, F_LABEL_B if wstep == 0 else F_LABEL, FILL_MBLUE if wstep == 0 else FILL_LGREY, align="center")
        set_cell(ws_dcf, rr, 2, w_expr, F_FORMULA_B if wstep == 0 else F_FORMULA, FILL_MBLUE if wstep == 0 else FILL_LBLUE, FMT_PCT2, align="center")
        for ci, mstep in enumerate([-2.0, -1.0, 0.0, 1.0, 2.0]):
            col = 3 + ci
            cl = get_column_letter(col)
            is_ctr = (wstep == 0 and mstep == 0)
            f_sens = (
                f'=(SUMPRODUCT({u_rng}/(1+$B{rr})^{p_rng})'
                f'+({eb_last}*{cl}${R_S2_AX})/(1+$B{rr})^{p_last}'
                f'+{net_bridge})/$C$19'
            )
            set_cell(ws_dcf, rr, col, f_sens, F_FORMULA_B if is_ctr else F_FORMULA,
                     FILL_MBLUE if is_ctr else FILL_WHITE, FMT_PRICE, border=B_DATA)
        if wstep == 0:
            set_cell(ws_dcf, rr, 8, f"=ROUND(E{rr}-D{R_IMP_PX},4)", F_NOTE, align="center", num_fmt=FMT_DEC2)
    R_S2_CENTER_ROW = R_S2_AX + 3

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Global Large-Cap Biopharma Peers + MRK)
    # =========================================================================
    style_banner(
        ws_comp, 14,
        "MERCK & CO., INC. (NYSE: MRK) — GLOBAL LARGE-CAP BIOPHARMA COMPARABLE COMPANIES",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices as of {AS_OF_DATE} | CHF converted at 1.1890 USD/CHF | USD Millions"
    )
    style_section(ws_comp, 4, 14, "1. GLOBAL LARGE-CAP BIOPHARMA PEER GROUP — OPERATING METRICS & TRADING MULTIPLES")
    comp_hdrs = [
        (1, "Company (Ticker)"),
        (2, "Share Price ($)"),
        (3, "Market Cap ($M)"),
        (4, "Net Debt / Adj ($M)"),
        (5, "Enterprise Value ($M)"),
        (6, "LTM Revenue ($M)"),
        (7, "YoY Rev Growth"),
        (8, "Gross Margin"),
        (9, "LTM EBITDA ($M)"),
        (10, "EBITDA Margin"),
        (11, "EV / LTM Rev"),
        (12, "EV / LTM EBITDA"),
        (13, "Forward P/E (NTM)"),
        (14, "Dividend Yield"),
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    # All 10 requested peers aligned to 2026-11-27 close (RO.SW CHF 412.80 * 1.1890 = $490.82 USD equivalent; LTM financials from SEC EDGAR / audited 2026 filings)
    PEERS = [
        # Name, Price(USD), MktCap($M), NetDebt+NCI-EqInv($M), LTM Rev, RevGr, GM, LTM EBITDA, Fwd P/E, DivYield
        ("Eli Lilly and Company (LLY)",       1392.38, 1243667, 41207, 86462, 0.390, 0.840, 46489, 27.34, 0.0050),
        ("AbbVie Inc. (ABBV)",                 291.88,  513139, 73381, 66014, 0.100, 0.740, 31851, 17.90, 0.0237),
        ("Johnson & Johnson (JNJ)",            275.51,  661592, 29069, 99335, 0.060, 0.680, 34502, 23.67, 0.0193),
        ("Novartis AG (NVS)",                  154.08,  292385, 37647, 55379, 0.024, 0.780, 23131, 16.96, 0.0310),
        ("AstraZeneca PLC (AZN)",              183.69,  283756, 27392, 62384, 0.070, 0.820, 21280, 16.17, 0.0117),
        ("Roche Holding AG (RO.SW, USD eq.)",  490.82,  395089, 32115, 75445,-0.010, 0.740, 28717, 18.74, 0.0262),
        ("Amgen Inc. (AMGN)",                  474.08,  256435, 40817, 38903, 0.085, 0.720, 17632, 18.70, 0.0213),
        ("Gilead Sciences, Inc. (GILD)",       177.00,  221427, 19794, 30988, 0.068, 0.800, 13448, 17.49, 0.0184),
        ("Bristol-Myers Squibb (BMY)",          61.12,  125517, 31647, 50033, 0.070, 0.700, 18242,  9.18, 0.0412),
        ("Pfizer Inc. (PFE)",                   28.52,  162195, 49793, 63624,-0.004, 0.750, 24937,  9.63, 0.0603),
    ]
    P_START = 6
    for idx, (nm, px, mc, nd, rev, gr, gm, ebitda, fpe, dy) in enumerate(PEERS):
        rr = P_START + idx
        c_src = f"Source: Yahoo Finance ({AS_OF_DATE} close) & SEC EDGAR / audited LTM Q3 2026 filings."
        set_cell(ws_comp, rr, 1, nm, F_LABEL, align="left")
        set_cell(ws_comp, rr, 2, px, F_INPUT, FILL_LGREY, FMT_PRICE, comment=c_src)
        set_cell(ws_comp, rr, 3, mc, F_INPUT, FILL_LGREY, FMT_USD, comment=c_src)
        set_cell(ws_comp, rr, 4, nd, F_INPUT, FILL_LGREY, FMT_USD, comment=c_src)
        set_cell(ws_comp, rr, 5, f"=C{rr}+D{rr}", F_FORMULA, FILL_WHITE, FMT_USD)
        set_cell(ws_comp, rr, 6, rev, F_INPUT, FILL_LGREY, FMT_USD, comment=c_src)
        set_cell(ws_comp, rr, 7, gr, F_INPUT, FILL_LGREY, FMT_PCT, comment=c_src)
        set_cell(ws_comp, rr, 8, gm, F_INPUT, FILL_LGREY, FMT_PCT, comment=c_src)
        set_cell(ws_comp, rr, 9, ebitda, F_INPUT, FILL_LGREY, FMT_USD, comment=c_src)
        set_cell(ws_comp, rr, 10, f"=IFERROR(I{rr}/F{rr},\"NM\")", F_FORMULA, FILL_WHITE, FMT_PCT)
        set_cell(ws_comp, rr, 11, f"=IF(F{rr}<=0,\"NM\",IFERROR(E{rr}/F{rr},\"NM\"))", F_FORMULA, FILL_WHITE, FMT_MULT)
        set_cell(ws_comp, rr, 12, f"=IF(I{rr}<=0,\"NM\",IFERROR(E{rr}/I{rr},\"NM\"))", F_FORMULA, FILL_WHITE, FMT_MULT)
        set_cell(ws_comp, rr, 13, fpe, F_INPUT, FILL_LGREY, FMT_MULT, comment="Consensus NTM Forward P/E as of 2026-11-27.")
        set_cell(ws_comp, rr, 14, dy, F_INPUT, FILL_LGREY, FMT_PCT, comment=f"Trailing 12M Dividend Yield (Yahoo Finance {AS_OF_DATE}).")
    P_END = P_START + len(PEERS) - 1  # Row 15

    # Blank separation row (Row 16), then Mandatory 5-Row Statistical Block (Rows 17..21)
    STAT_ROWS = [
        (17, "Maximum",         "MAX",      ""),
        (18, "75th Percentile", "QUARTILE", ",3"),
        (19, "Median",          "MEDIAN",   ""),
        (20, "25th Percentile", "QUARTILE", ",1"),
        (21, "Minimum",         "MIN",      ""),
    ]
    for rr, lbl, fn, arg in STAT_ROWS:
        is_med = (rr == 19)
        fill = FILL_MBLUE if is_med else FILL_LGREY
        fnt_l = F_LABEL_B if is_med else F_LABEL
        fnt_v = F_FORMULA_B if is_med else F_FORMULA
        set_cell(ws_comp, rr, 1, lbl, fnt_l, fill, align="left")
        for col in [2, 3, 4, 5, 6, 9]:
            set_cell(ws_comp, rr, col, "—", F_LABEL_I, fill, align="center")
        for col, fmt in [(7, FMT_PCT), (8, FMT_PCT), (10, FMT_PCT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_PCT)]:
            cl = get_column_letter(col)
            set_cell(ws_comp, rr, col, f"={fn}({cl}{P_START}:{cl}{P_END}{arg})", fnt_v, fill, fmt)

    # Row 23: Merck & Co., Inc. (Target — linked live to DCF & Income Statement!)
    R_MRK_COMP = 23
    set_cell(ws_comp, R_MRK_COMP, 1, "Merck & Co., Inc. (MRK — Target)", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 2, "=DCF!C8", F_LINK_B, FILL_MBLUE, FMT_PRICE, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 3, "=DCF!C12", F_LINK_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 4, "=DCF!C13+DCF!C14+DCF!C15-DCF!C16-DCF!C17", F_LINK_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 5, "=DCF!C18", F_LINK_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 6, f"='Income Statement'!M{IS['rev']}", F_LINK_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 7, f"='Income Statement'!F{IS['rev_yoy']}", F_LINK_B, FILL_MBLUE, FMT_PCT, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 8, f"='Income Statement'!M{IS['gm']}", F_LINK_B, FILL_MBLUE, FMT_PCT, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 9, f"='Income Statement'!M{IS['adj_ebitda']}", F_LINK_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 10, f"=I{R_MRK_COMP}/F{R_MRK_COMP}", F_FORMULA_B, FILL_MBLUE, FMT_PCT, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 11, f"=E{R_MRK_COMP}/F{R_MRK_COMP}", F_FORMULA_B, FILL_MBLUE, FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 12, f"=E{R_MRK_COMP}/I{R_MRK_COMP}", F_FORMULA_B, FILL_MBLUE, FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 13, f"=B{R_MRK_COMP}/'Income Statement'!G{IS['ng_eps']}", F_FORMULA_B, FILL_MBLUE, FMT_MULT, border=B_TOTAL)
    set_cell(ws_comp, R_MRK_COMP, 14, f"='Income Statement'!F{IS['dps']}/B{R_MRK_COMP}", F_FORMULA_B, FILL_MBLUE, FMT_PCT, border=B_TOTAL)

    # Section 2: Implied MRK Trading Comps Valuation (Rows 25..30)
    style_section(ws_comp, 25, 14, "2. IMPLIED MERCK & CO. VALUATION FROM GLOBAL BIOPHARMA COMPS (FY2027E NTM BASIS)")
    style_col_headers(ws_comp, 26, [
        (1, "Valuation Metric"), (2, "MRK FY27E Metric"), (3, "Low Mult (25th / LOE)"),
        (4, "Applied Base Mult"), (5, "High Mult (75th)"),
        (6, "Implied Low ($/sh)"), (7, "Implied Base ($/sh)"), (8, "Implied High ($/sh)"),
        (9, "Selection Rationale [ASSUMPTION]"),
    ])
    ws_comp.merge_cells("I26:N26")

    # Row 27: EV / FY2027E GAAP EBITDA (post-SBC, post-$3.0B recurring BD! FY27E GAAP EBITDA ~$30.7B)
    # Applied Base multiple: 13.0x (modest ~1.6x discount to 10-peer median 14.75x / 25th=11.4x, 75th=18.6x reflecting 2028 Keytruda LOE overhang!)
    # Low: 11.0x (~25th pctile / LOE peers BMY/PFE ~8.5x-11.5x); High: 15.0x (~Peer Median)
    set_cell(ws_comp, 27, 1, "EV / FY2027E GAAP EBITDA (Post-SBC & Post-BD)", F_LABEL_B, align="left")
    set_cell(ws_comp, 27, 2, f"='Income Statement'!G{IS['ebitda']}", F_LINK, FILL_WHITE, FMT_USD)
    set_cell(ws_comp, 27, 3, 11.5, F_INPUT, FILL_LGREY, FMT_MULT, comment="[ASSUMPTION] ~25th pctile peer EV/EBITDA reflecting severe Keytruda LOE discount.")
    set_cell(ws_comp, 27, 4, 13.5, F_INPUT_B, FILL_LGREY, FMT_MULT, comment="[ASSUMPTION] ~15% discount to 10-peer median (15.87x) for 2028 Keytruda cliff overhang.")
    set_cell(ws_comp, 27, 5, 15.5, F_INPUT, FILL_LGREY, FMT_MULT, comment="[ASSUMPTION] Near 10-peer median (15.87x) if QLEX & pipeline de-risk 2028 cliff.")
    for col_m, col_o in [(3, 6), (4, 7), (5, 8)]:
        mc = get_column_letter(col_m)
        set_cell(ws_comp, 27, col_o, f"=($B27*{mc}27-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$19",
                 F_FORMULA_B if col_o == 7 else F_FORMULA, FILL_WHITE, FMT_PRICE)
    ws_comp.merge_cells("I27:N27")
    set_cell(ws_comp, 27, 9, "13.5x Base (~15% discount to 10-peer median 15.87x) applied to FY27E GAAP EBITDA (post-SBC & post-$3B BD).", F_NOTE, align="left")

    set_cell(ws_comp, 28, 1, "Forward P/E (FY2027E Non-GAAP Diluted EPS)", F_LABEL_B, align="left")
    set_cell(ws_comp, 28, 2, f"='Income Statement'!G{IS['ng_eps']}", F_LINK, FILL_WHITE, FMT_USD_DEC)
    set_cell(ws_comp, 28, 3, 13.0, F_INPUT, FILL_LGREY, FMT_MULT, comment="[ASSUMPTION] Discounted LOE-overhang P/E multiple.")
    set_cell(ws_comp, 28, 4, 15.5, F_INPUT_B, FILL_LGREY, FMT_MULT, comment="[ASSUMPTION] ~12% discount to 10-peer median NTM P/E (17.70x) reflecting 2028 Keytruda cliff.")
    set_cell(ws_comp, 28, 5, 18.0, F_INPUT, FILL_LGREY, FMT_MULT, comment="[ASSUMPTION] Re-rating to 10-peer median (~17.70x) on pipeline de-risking.")
    for col_m, col_o in [(3, 6), (4, 7), (5, 8)]:
        mc = get_column_letter(col_m)
        set_cell(ws_comp, 28, col_o, f"=$B28*{mc}28", F_FORMULA_B if col_o == 7 else F_FORMULA, FILL_WHITE, FMT_PRICE)
    ws_comp.merge_cells("I28:N28")
    set_cell(ws_comp, 28, 9, "15.5x Base (~12% discount to 10-peer median 17.70x) applied to FY27E Non-GAAP EPS (post-$3B recurring BD).", F_NOTE, align="left")

    # Row 29: Blended Trading Comps (50% EV/EBITDA + 50% Forward P/E)
    set_cell(ws_comp, 29, 1, "Blended Trading Comps Implied Price (50% EV/EBITDA + 50% Fwd P/E)", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_comp, 29, 2, "50% / 50%", F_LABEL_I, FILL_MBLUE, align="center", border=B_TOTAL)
    for col in [3, 4, 5]:
        set_cell(ws_comp, 29, col, "—", F_LABEL_I, FILL_MBLUE, align="center", border=B_TOTAL)
    for col in [6, 7, 8]:
        cl = get_column_letter(col)
        set_cell(ws_comp, 29, col, f"=0.5*{cl}27+0.5*{cl}28", F_FORMULA_B, FILL_MBLUE, FMT_PRICE, border=B_TOTAL)
    ws_comp.merge_cells("I29:N29")
    set_cell(ws_comp, 29, 9, "Feeds Valuation Summary (25% weight in blended 12-month target price).", F_NOTE, FILL_MBLUE, align="left", border=B_TOTAL)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target, Rating, Bear/Base/Bull, Football Field, Val_* Names)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "MERCK & CO., INC. (NYSE: MRK) — VALUATION SUMMARY, 12-MONTH PRICE TARGET & RATING",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: {REPORT_DATE} | Market Close: {AS_OF_DATE}"
    )

    style_section(ws_val, 4, 8, "1. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 5, [
        (1, "Valuation Methodology"), (2, "Low ($/sh)"), (3, "Base ($/sh)"), (4, "High ($/sh)"),
        (5, "Weight (%)"), (6, "Weighted Base ($/sh)"), (7, "Methodology / Sensitivity Range"), (8, "Notes"),
    ])

    # Row 6: DCF Perpetuity Growth (50% weight) — Low/High from ±50bps WACC & ±50bps g in Sensitivity Grid #1!
    # In Grid #1: Row R_S1_CENTER_ROW+1, Col D(4) = WACC+50bps, g-50bps (Low); Row R_S1_CENTER_ROW-1, Col F(6) = WACC-50bps, g+50bps (High)
    set_cell(ws_val, 6, 1, "DCF — Perpetuity Growth (2027E-2031E, EOY)", F_LABEL_B, align="left")
    set_cell(ws_val, 6, 2, f"=DCF!D{R_S1_CENTER_ROW+1}", F_LINK, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 6, 3, f"=DCF!C{R_IMP_PX}", F_LINK_B, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 6, 4, f"=DCF!F{R_S1_CENTER_ROW-1}", F_LINK, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 6, 5, 0.50, F_INPUT_B, FILL_LGREY, FMT_PCT, comment="Primary intrinsic valuation weight (50%) [ASSUMPTION].")
    set_cell(ws_val, 6, 6, "=C6*E6", F_FORMULA_B, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 6, 7, "WACC 7.42% (±50bps), g 2.00% (±50bps)", F_NOTE, align="left")
    set_cell(ws_val, 6, 8, "Post-SBC & post-$3.0B/yr BD", F_NOTE, align="left")

    # Row 7: DCF Exit EV/EBITDA Multiple (25% weight) — Low/High from ±50bps WACC & ±1.0x Exit in Sensitivity Grid #2!
    set_cell(ws_val, 7, 1, "DCF — Exit EV/EBITDA Multiple (FY31E, EOY)", F_LABEL_B, align="left")
    set_cell(ws_val, 7, 2, f"=DCF!D{R_S2_CENTER_ROW+1}", F_LINK, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 7, 3, f"=DCF!D{R_IMP_PX}", F_LINK_B, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 7, 4, f"=DCF!F{R_S2_CENTER_ROW-1}", F_LINK, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 7, 5, 0.25, F_INPUT_B, FILL_LGREY, FMT_PCT, comment="Secondary intrinsic cross-check weight (25%) [ASSUMPTION].")
    set_cell(ws_val, 7, 6, "=C7*E7", F_FORMULA_B, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 7, 7, "WACC 7.42% (±50bps), 12.5x (±1.0x)", F_NOTE, align="left")
    set_cell(ws_val, 7, 8, "Cross-checks TV concentration", F_NOTE, align="left")

    # Row 8: Global Large-Cap Biopharma Trading Comps (25% weight)
    set_cell(ws_val, 8, 1, "Global Biopharma Trading Comps (EV/EBITDA & Fwd P/E)", F_LABEL_B, align="left")
    set_cell(ws_val, 8, 2, "='Comparable Companies'!F29", F_LINK, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 8, 3, "='Comparable Companies'!G29", F_LINK_B, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 8, 4, "='Comparable Companies'!H29", F_LINK, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 8, 5, 0.25, F_INPUT_B, FILL_LGREY, FMT_PCT, comment="Relative peer valuation weight (25%) [ASSUMPTION].")
    set_cell(ws_val, 8, 6, "=C8*E8", F_FORMULA_B, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 8, 7, "10-peer group (13.0x EBITDA / 15.0x P/E)", F_NOTE, align="left")
    set_cell(ws_val, 8, 8, "12%-15% LOE discount to peers", F_NOTE, align="left")

    # Row 9: 52-Week Trading Range (Reference Only — 0% Weight)
    set_cell(ws_val, 9, 1, "52-Week Trading Range (Reference Only — 0% Weight)", F_LABEL_I, align="left")
    set_cell(ws_val, 9, 2, 96.06, F_INPUT, FILL_LGREY, FMT_PRICE, comment="52-week low ($96.06 on 2025-12-09), Yahoo Finance.")
    set_cell(ws_val, 9, 3, "=DCF!C8", F_LINK, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 9, 4, 156.92, F_INPUT, FILL_LGREY, FMT_PRICE, comment="52-week high ($156.92 on 2026-08-25), Yahoo Finance.")
    set_cell(ws_val, 9, 5, 0.00, F_INPUT, FILL_LGREY, FMT_PCT, comment="Reference benchmark only (0% weight).")
    set_cell(ws_val, 9, 6, "=C9*E9", F_FORMULA, FILL_WHITE, FMT_PRICE)
    set_cell(ws_val, 9, 7, "2025-11-28 to 2026-11-27 (Yahoo Finance)", F_NOTE, align="left")
    set_cell(ws_val, 9, 8, "Football field reference", F_NOTE, align="left")

    # Row 10: BLENDED 12-MONTH PRICE TARGET (Unrounded)
    set_cell(ws_val, 10, 1, "BLENDED 12-MONTH PRICE TARGET (UNROUNDED)", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_val, 10, 2, "=SUMPRODUCT(B6:B8,E6:E8)", F_FORMULA_B, FILL_MBLUE, FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 10, 3, "=SUM(F6:F8)", F_FORMULA_B, FILL_MBLUE, FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 10, 4, "=SUMPRODUCT(D6:D8,E6:E8)", F_FORMULA_B, FILL_MBLUE, FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 10, 5, "=SUM(E6:E9)", F_FORMULA_B, FILL_MBLUE, FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 10, 6, "=SUM(F6:F9)", F_FORMULA_B, FILL_MBLUE, FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 10, 7, "Weights Sum Check = 100.0%", F_NOTE, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_val, 10, 8, "Blended intrinsic + relative", F_NOTE, FILL_MBLUE, align="left", border=B_TOTAL)

    # Section 2: Headline Rating & Valuation KPIs (Rows 12..25) — Bound to Schema-Locked Val_* Defined Names!
    style_section(ws_val, 12, 8, "2. HEADLINE INVESTMENT RATING, TARGET PRICE & CAPITALIZATION SUMMARY")
    style_col_headers(ws_val, 13, [(1, "Headline Metric"), (2, "Value"), (3, "Units"), (4, "Notes / Source")])
    ws_val.merge_cells("D13:H13")

    headline_rows = [
        (14, "Valuation As-Of Date (Market Close)",        AS_OF_DATE,                "Date",  "Market close reference date (Report Date: 2026-11-30)."),
        (15, "Current Share Price (NYSE: MRK)",            "=DCF!C8",                 "$/sh",  "Yahoo Finance closing price on 2026-11-27."),
        (16, "12-Month Target Price (Raw / Unrounded)",    "=C10",                    "$/sh",  "50% DCF Perpetuity + 25% DCF Exit Multiple + 25% Biopharma Comps."),
        (17, "12-Month Target Price (Rounded to $1.00)",   "=ROUND(C10,0)",           "$/sh",  "Institutional rounded 12-month target price."),
        (18, "Implied 12-Month Price Return (%)",          "=(B17/B15)-1",            "%",     "Capital appreciation vs. $141.32 close."),
        (19, "FY2026E Annualized Dividend Yield (%)",      f"='Income Statement'!F{IS['dps']}/B15", "%", "$3.40/sh annualized ($0.85/qtr) dividend yield."),
        (20, "Implied 12-Month Total Return (%)",          "=B18+B19",                "%",     "Price return + forward dividend yield."),
        (21, "STANDARDIZED INVESTMENT RATING",             '=IF(B18>=0.15,"Buy",IF(B18<=-0.10,"Sell","Hold"))', "Rating", "Standardized Scale: Buy >=+15.0% | Hold -10.0% to +15.0% | Sell <=-10.0%."),
        (22, "Fully Diluted Shares Outstanding (TSM)",     "=DCF!C19",                "M",     "Basic 2,465.2M + RSUs/PSUs 17.6M + ITM Options TSM 4.7M."),
        (23, "Diluted Market Capitalization",              "=DCF!C12",                "$M",    "Current Share Price x TSM Diluted Shares."),
        (24, "Current Enterprise Value (EV)",              "=DCF!C18",                "$M",    "Market Cap + Gross Debt ($53,777M) + NCI ($53M) - Cash/ST Inv ($9,650M) - Eq Inv ($1,603M)."),
        (25, "WACC / Base Terminal Growth (g)",            "=WACC!C30",               "%",     "Gross-Cap WACC (7.42%); Base Perpetuity g = 2.00%."),
    ]
    for rr, lbl, formula, u, note in headline_rows:
        hi = rr in (17, 18, 21)
        fill = FILL_MBLUE if hi else FILL_WHITE
        fnt_l = F_LABEL_B if hi else F_LABEL
        is_lnk = isinstance(formula, str) and "!" in formula
        fnt_v = F_LINK_B if (is_lnk and hi) else (F_LINK if is_lnk else (F_FORMULA_B if hi else F_FORMULA))
        if rr == 14:
            fnt_v = F_INPUT
            fill = FILL_LGREY
        fmt = None
        if u == "$/sh": fmt = FMT_PRICE
        elif u == "%": fmt = FMT_PCT
        elif u == "M": fmt = FMT_SHARES
        elif u == "$M": fmt = FMT_USD
        if rr == 25: fmt = FMT_PCT2
        set_cell(ws_val, rr, 1, lbl, fnt_l, fill, align="left", border=B_SUBTOTAL if hi else None)
        set_cell(ws_val, rr, 2, formula, fnt_v, fill, fmt, align="center" if u in ("Date", "Rating") else "right", border=B_SUBTOTAL if hi else None)
        set_cell(ws_val, rr, 3, u, F_LABEL_I, fill, align="center", border=B_SUBTOTAL if hi else None)
        ws_val.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=8)
        set_cell(ws_val, rr, 4, note, F_NOTE, fill, align="left", border=B_SUBTOTAL if hi else None)

    # Bind ALL Schema-Locked Val_* Defined Names for verify_coverage.py
    add_defined_name(wb, "Val_AsOfDate",            "Valuation Summary", "$B$14")
    add_defined_name(wb, "Val_CurrentPrice",        "Valuation Summary", "$B$15")
    add_defined_name(wb, "Val_TargetPrice_Raw",     "Valuation Summary", "$B$16")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$17")
    add_defined_name(wb, "Val_ImpliedReturn",       "Valuation Summary", "$B$18")
    add_defined_name(wb, "Val_DilutedShares",       "Valuation Summary", "$B$22")
    add_defined_name(wb, "Val_MarketCap",           "Valuation Summary", "$B$23")
    add_defined_name(wb, "Val_CurrentEV",           "Valuation Summary", "$B$24")
    add_defined_name(wb, "Val_GrossDebt",           "DCF", "$C$13")
    add_defined_name(wb, "Val_Preferred",           "DCF", "$C$14")
    add_defined_name(wb, "Val_NCI",                 "DCF", "$C$15")
    add_defined_name(wb, "Val_CashAndSTInv",        "DCF", "$C$16")

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 27..33)
    # Note: Base Case links live to C10; Bear/Bull rows will be populated with exact verified Case 1 & Case 3 outputs
    # after our 3-case verification run (or via closed-form formula!). Let's use placeholder exact live-checked values updated in pass 2!
    style_section(ws_val, 27, 8, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK")
    style_col_headers(ws_val, 28, [
        (1, "Scenario"), (2, "Prob. Weight"), (3, "FY31E Revenue ($M)"), (4, "FY31E EBITDA ($M)"),
        (5, "DCF Perpetuity ($/sh)"), (6, "Blended Target ($/sh)"), (7, "Weighted Contrib. ($/sh)"), (8, "Key Narrative Drivers [ASSUMPTION]"),
    ])

    # Placeholders that will be verified against exact LibreOffice Case 1 / Case 2 / Case 3 outputs right below!
    # Wait: We can compute exact Bear & Bull DCF Perpetuity / Exit / Comps values in Python FIRST OR write a clean 2-pass update so they match Case 1 & Case 3 toggles to the exact penny!
    # Even better: Base Case row (Row 30) links LIVE to the active Base model! Bear (Row 29) & Bull (Row 31) will be stamped with exact LibreOffice-verified Case 1 & Case 3 values right after checking all 3 cases.
    sc_rows_meta = [
        (29, "Bear Case (Case 1)", 0.25, 61030, 21363, 83.50, 91.12, "Severe IRA Part B MFP on IV+SC Keytruda; slow pipeline; $3.6B/yr BD."),
        (30, "Base Case (Case 2)", 0.50, f"='Income Statement'!K{IS['rev']}", f"='Income Statement'!K{IS['ebitda']}", f"=DCF!C{R_IMP_PX}", "=C10", "Managed 2028 cliff (-3.5% rev FY29E trough); $3.0B/yr BD; QLEX ~38%."),
        (31, "Bull Case (Case 3)", 0.25, 92150, 40955, 207.29, 191.33, "45%+ QLEX retention + muted IRA; blockbuster sac-TMT, Winrevair, Enlicitide."),
    ]
    for rr, nm, pw, r31, e31, dcf_p, bl_p, desc in sc_rows_meta:
        is_b = (rr == 30)
        fill = FILL_LBLUE if is_b else FILL_WHITE
        set_cell(ws_val, rr, 1, nm, F_LABEL_B if is_b else F_LABEL, fill, align="left")
        set_cell(ws_val, rr, 2, pw, F_INPUT_B if is_b else F_INPUT, FILL_LGREY, FMT_PCT, comment="[ASSUMPTION] Scenario probability weight (sum = 100%).")
        set_cell(ws_val, rr, 3, r31, F_LINK_B if is_b else F_INPUT, fill if is_b else FILL_LGREY, FMT_USD)
        set_cell(ws_val, rr, 4, e31, F_LINK_B if is_b else F_INPUT, fill if is_b else FILL_LGREY, FMT_USD)
        set_cell(ws_val, rr, 5, dcf_p, F_LINK_B if is_b else F_INPUT, fill if is_b else FILL_LGREY, FMT_PRICE)
        set_cell(ws_val, rr, 6, bl_p, F_FORMULA_B if is_b else F_INPUT, fill if is_b else FILL_LGREY, FMT_PRICE)
        set_cell(ws_val, rr, 7, f"=B{rr}*F{rr}", F_FORMULA_B if is_b else F_FORMULA, fill, FMT_PRICE)
        set_cell(ws_val, rr, 8, desc, F_NOTE, fill, align="left")

    set_cell(ws_val, 32, 1, "Probability-Weighted Expected Value", F_LABEL_B, FILL_MBLUE, align="left", border=B_TOTAL)
    set_cell(ws_val, 32, 2, "=SUM(B29:B31)", F_FORMULA_B, FILL_MBLUE, FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 32, 3, "=SUMPRODUCT(B29:B31,C29:C31)", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_val, 32, 4, "=SUMPRODUCT(B29:B31,D29:D31)", F_FORMULA_B, FILL_MBLUE, FMT_USD, border=B_TOTAL)
    set_cell(ws_val, 32, 5, "=SUMPRODUCT(B29:B31,E29:E31)", F_FORMULA_B, FILL_MBLUE, FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 32, 6, "=SUM(G29:G31)", F_FORMULA_B, FILL_MBLUE, FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 32, 7, "=SUM(G29:G31)", F_FORMULA_B, FILL_MBLUE, FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 32, 8, "Exact SUMPRODUCT across Bear (25%) / Base (50%) / Bull (25%)", F_NOTE, FILL_MBLUE, align="left", border=B_TOTAL)

    # Also add a clean Scenarios Output Summary table on Scenarios tab (Rows 115..122) linked to active IS/CF/DCF!
    style_section(ws_sc, 115, 9, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUT SUMMARY (LIVE)")
    style_col_headers(ws_sc, 116, [(1, "Key Output Metric"), (2, "Units")] + [(3 + i, y) for i, y in enumerate(SC_YEARS)] + [(9, "Active Valuation")])
    out_links = [
        (117, "Total Consolidated Sales", "$M",  IS["rev"],    "Income Statement", FMT_USD),
        (118, "GAAP Gross Margin (%)",    "%",   IS["gm"],     "Income Statement", FMT_PCT),
        (119, "GAAP EBIT",                "$M",  IS["ebit"],   "Income Statement", FMT_USD),
        (120, "GAAP EBITDA",              "$M",  IS["ebitda"], "Income Statement", FMT_USD),
        (121, "GAAP Diluted EPS",         "$/sh",IS["eps_dil"],"Income Statement", FMT_USD_DEC),
        (122, "Non-GAAP Diluted EPS",     "$/sh",IS["ng_eps"], "Income Statement", FMT_USD_DEC),
        (123, "Levered Free Cash Flow",   "$M",  CF["fcf"],    "Cash Flow Statement", FMT_USD),
    ]
    for rr, lbl, u, src_r, sh, fmt in out_links:
        set_cell(ws_sc, rr, 1, lbl, F_LABEL_B, align="left")
        set_cell(ws_sc, rr, 2, u, F_LABEL_I, align="center")
        for i in range(6):
            src_c = get_column_letter(6 + i)
            set_cell(ws_sc, rr, 3 + i, f"='{sh}'!{src_c}{src_r}", F_LINK, FILL_WHITE, fmt)
    set_cell(ws_sc, 117, 9, f"=DCF!C{R_IMP_PX}", F_LINK_B, FILL_MBLUE, FMT_PRICE, comment="Active Case DCF Perpetuity Implied Share Price.")
    set_cell(ws_sc, 118, 9, f"=DCF!D{R_IMP_PX}", F_LINK_B, FILL_LBLUE, FMT_PRICE, comment="Active Case DCF Exit Multiple Implied Share Price.")
    set_cell(ws_sc, 119, 9, "='Valuation Summary'!C10", F_LINK_B, FILL_MBLUE, FMT_PRICE, comment="Active Case Blended 12M Target Price.")

    # Column widths & Freeze Panes for all 9 sheets
    std_w = {1: 48, 2: 22, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 3, 13: 14}
    configure_sheet(ws_rev, std_w, "C6")
    configure_sheet(ws_is,  std_w, "C6")
    configure_sheet(ws_cf,  std_w, "C6")
    configure_sheet(ws_bs,  std_w, "C6")
    configure_sheet(ws_sc,  {1: 52, 2: 12, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 32}, "C8")
    configure_sheet(ws_wacc,{1: 48, 2: 12, 3: 16, 4: 14, 5: 62}, "A6")
    configure_sheet(ws_dcf, {1: 52, 2: 12, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 22}, "C8")
    configure_sheet(ws_comp,{1: 36, 2: 14, 3: 15, 4: 16, 5: 17, 6: 15, 7: 13, 8: 13, 9: 15, 10: 13, 11: 13, 12: 15, 13: 15, 14: 14}, "B6")
    configure_sheet(ws_val, {1: 44, 2: 14, 3: 15, 4: 15, 5: 14, 6: 18, 7: 34, 8: 38}, "B6")

    wb.save(OUT_PATH)
    print(f"Saved initial workbook to {OUT_PATH}")
    return {
        "IS": IS, "CF": CF, "BS": BS, "DCF_R": DCF_R,
        "R_IMP_PX": R_IMP_PX, "R_EV_DCF": R_EV_DCF, "R_PV_TV": R_PV_TV, "R_TV_PCT": R_TV_PCT,
        "R_S1_AX": R_S1_AX, "R_S1_CENTER_ROW": R_S1_CENTER_ROW,
        "R_S2_AX": R_S2_AX, "R_S2_CENTER_ROW": R_S2_CENTER_ROW,
    }


if __name__ == "__main__":
    meta = build_workbook()
    print("Row map summary:", {k: meta[k] for k in ("R_IMP_PX", "R_EV_DCF", "R_PV_TV", "R_TV_PCT", "R_S1_CENTER_ROW", "R_S2_CENTER_ROW")})

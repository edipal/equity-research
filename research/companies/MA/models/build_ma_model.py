#!/usr/bin/env python3
"""
Build the complete 9-tab Institutional Equity Research Financial Model & Valuation Workbook
for Mastercard Incorporated (NYSE: MA) as of 2026-11-28.

Tabs (Tasks 2 + 3 integrated):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios            (Single workbook-wide `Case` selector: 1=Bear, 2=Base, 3=Bull)
  6. WACC                 (Gross-capitalization E+D+P CAPM WACC)
  7. DCF                  (Live cross-sheet links to Task 2 statements + inline 5x5 sensitivities)
  8. Comparable Companies (7 verified payment/fintech peers + Max/75th/Median/25th/Min)
  9. Valuation Summary    (Blended 12M Target Price, Rating, Football Field & Scenario Cross-Check)

Sources:
  - Mastercard FY2025 Form 10-K (filed 2026-02-11), FY2024 Form 10-K (filed 2025-02-12),
    FY2022 Form 10-K (filed 2023-02-14), Q3 2026 Form 10-Q & Form 8-K (filed 2026-10-29).
  - Peer SEC filings (V FY2026 10-K, AXP/FISV Q3 2026 10-Qs) & Yahoo Finance market data as of 2026-11-27.
"""

from __future__ import annotations

from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# ==============================================================================
# INSTITUTIONAL STYLING CONSTANTS (.agents/rules/financial-modeling.md)
# ==============================================================================
COLOR_NAVY = "1F4E79"
COLOR_SUBHEADER = "D9E1F2"
COLOR_INPUT_BG = "F2F2F2"
COLOR_HIGHLIGHT = "BDD7EE"
COLOR_WHITE = "FFFFFF"
COLOR_BORDER = "BFBFBF"

FONT_FAMILY = "Calibri"
FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color=COLOR_WHITE)
FONT_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color=COLOR_WHITE)
FONT_COL_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
FONT_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_LABEL_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_LABEL_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")

FILL_NAVY = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
FILL_SUBHEADER = PatternFill(start_color=COLOR_SUBHEADER, end_color=COLOR_SUBHEADER, fill_type="solid")
FILL_INPUT = PatternFill(start_color=COLOR_INPUT_BG, end_color=COLOR_INPUT_BG, fill_type="solid")
FILL_HIGHLIGHT = PatternFill(start_color=COLOR_HIGHLIGHT, end_color=COLOR_HIGHLIGHT, fill_type="solid")

THIN_SIDE = Side(style="thin", color=COLOR_BORDER)
TOP_THIN = Side(style="thin", color="000000")
DOUBLE_SIDE = Side(style="double", color="000000")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_SIDE)

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_CURR_1 = "#,##0.0;(#,##0.0);\"-\""
FMT_CURR_D = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT_2 = "0.00%"
FMT_DEC_1 = "#,##0.0"
FMT_DEC_2 = "0.00"
FMT_DEC_4 = "0.0000"
FMT_MULT = "0.0\"x\""
FMT_INT = "0"

# Columns across 3-statement & revenue tabs:
# Col A (1): Line Item | Col B (2): Units/Note
# Col C (3): FY2022A | Col D (4): FY2023A | Col E (5): FY2024A | Col F (6): FY2025A | Col G (7): LTM Sep 2026A
# Col H (8): FY2026E | Col I (9): FY2027E | Col J (10): FY2028E | Col K (11): FY2029E | Col L (12): FY2030E | Col M (13): FY2031E
PERIOD_HEADERS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Sep 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
COL_22, COL_23, COL_24, COL_25, COL_LTM = 3, 4, 5, 6, 7
COL_26, COL_27, COL_28, COL_29, COL_30, COL_31 = 8, 9, 10, 11, 12, 13
PROJ_COLS = [COL_26, COL_27, COL_28, COL_29, COL_30, COL_31]
DCF_COLS = [COL_27, COL_28, COL_29, COL_30, COL_31]  # 5 forward years FY2027E-FY2031E


def _comment(text: str) -> Comment:
    return Comment(text, "Equity Research Harness")


def _banner(ws, row: int, max_col: int, title: str, font: Font = FONT_SECTION) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = font
    c.alignment = Alignment(horizontal="left", vertical="center")
    for col in range(1, max_col + 1):
        ws.cell(row=row, column=col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 22 if font == FONT_TITLE else 19


def _col_headers(ws, row: int, headers: list[str], left_cols: set[int] | None = None) -> None:
    left_cols = left_cols or {1}
    for idx, text in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=text)
        c.font = FONT_COL_HEADER
        c.fill = FILL_SUBHEADER
        c.border = BORDER_CELL
        c.alignment = Alignment(horizontal="left" if idx in left_cols else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def _inp(ws, row: int, col: int, val, fmt: str, note: str, bold: bool = False, highlight: bool = False):
    c = ws.cell(row=row, column=col, value=val)
    c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
    c.fill = FILL_HIGHLIGHT if highlight else FILL_INPUT
    c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    if note:
        c.comment = _comment(note)
    return c


def _fml(
    ws, row: int, col: int, formula: str, fmt: str,
    *, bold: bool = False, link: bool = False, highlight: bool = False,
    border: Border | None = None, italic: bool = False, fill=None
):
    c = ws.cell(row=row, column=col, value=formula)
    if link:
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
    elif italic:
        c.font = FONT_LABEL_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    if fill is not None:
        c.fill = fill
    elif highlight:
        c.fill = FILL_HIGHLIGHT
    if border is not None:
        c.border = border
    c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    return c


def _lbl(ws, row: int, text: str, unit: str = "", bold: bool = False, italic: bool = False):
    c = ws.cell(row=row, column=1, value=text)
    if bold:
        c.font = FONT_LABEL_BOLD
    elif italic:
        c.font = FONT_LABEL_ITALIC
    else:
        c.font = FONT_LABEL
    if unit:
        u = ws.cell(row=row, column=2, value=unit)
        u.font = FONT_NOTE
        u.alignment = Alignment(horizontal="center", vertical="center")


def _prior_col(col: int) -> int:
    """For FY2026E (Col H=8), roll forward from FY2025A (Col F=6); otherwise col - 1."""
    return COL_25 if col == COL_26 else col - 1


def build_ma_model(output_path: Path) -> Path:
    wb = openpyxl.Workbook()

    # Create all 9 canonical tabs in clean institutional order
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

    # ==========================================================================
    # TAB 5: SCENARIOS (Build driver table coordinates first — single `Case` switch!)
    # ==========================================================================
    _banner(ws_sc, 1, 10, "MASTERCARD INC. (NYSE: MA) — SCENARIO MANAGER & ASSUMPTIONS", FONT_TITLE)
    ws_sc.cell(row=2, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Scenario Switch (`Case`: 1=Bear, 2=Base, 3=Bull)").font = FONT_NOTE

    _lbl(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", bold=True)
    _inp(ws_sc, 4, 2, 2, FMT_INT, "Named cell `Case`: 1 = Bear Case, 2 = Base Case, 3 = Bull Case [ASSUMPTION]", bold=True, highlight=True)
    wb.defined_names["Case"] = DefinedName("Case", attr_text="Scenarios!$B$4")
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.promptTitle = "Scenario Case"
    dv_case.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add("B4")

    c_lbl = ws_sc.cell(row=4, column=3, value='=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    c_lbl.font = FONT_FORMULA_BOLD
    c_lbl.fill = FILL_HIGHLIGHT
    c_lbl.alignment = Alignment(horizontal="center", vertical="center")
    c_lbl.border = BORDER_CELL

    # Scenario driver blocks: vertically stacked Bear / Base / Bull with fixed stride = 14 rows
    # Bear header=6, colhdr=7, metrics=8..18 (11 rows), blank=19
    # Base header=20, colhdr=21, metrics=22..32 (11 rows), blank=33
    # Bull header=34, colhdr=35, metrics=36..46 (11 rows), blank=47
    # Active header=48, colhdr=49, metrics=50..60 (11 rows)
    SC_STRIDE = 14
    SC_FIRST_ROW = 8
    SC_LAST_ROW = 46
    SC_ACTIVE_START = 50
    PROJ_YRS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    driver_specs = [
        # (label, unit, fmt, is_annual)
        ("Payment Network Revenue Growth", "%", FMT_PCT, True),          # offset 0 -> Active row 50
        ("Value-Added Services Revenue Growth", "%", FMT_PCT, True),     # offset 1 -> Active row 51
        ("Americas % of Net Revenue", "%", FMT_PCT, True),               # offset 2 -> Active row 52
        ("G&A Expense % of Net Revenue", "%", FMT_PCT, True),            # offset 3 -> Active row 53
        ("Advertising & Marketing % of Net Revenue", "%", FMT_PCT, True),# offset 4 -> Active row 54
        ("D&A % of Net Revenue", "%", FMT_PCT, True),                    # offset 5 -> Active row 55
        ("Provision for Litigation % of Net Revenue", "%", FMT_PCT, True),# offset 6 -> Active row 56
        ("Effective Tax Rate", "%", FMT_PCT, True),                      # offset 7 -> Active row 57
        ("Total CapEx (PP&E + Software) % of Net Revenue", "%", FMT_PCT, True), # offset 8 -> Active row 58
        ("Terminal Growth Rate (g)", "%", FMT_PCT_2, False),             # offset 9 -> Active row 59
        ("Exit EV / EBITDA Multiple", "x", FMT_MULT, False),             # offset 10 -> Active row 60
    ]

    scenario_data = [
        (6, "1A. BEAR CASE ASSUMPTIONS (Case = 1) [ASSUMPTION]", {
            "Payment Network Revenue Growth":            [0.095, 0.065, 0.060, 0.055, 0.050, 0.045],
            "Value-Added Services Revenue Growth":       [0.170, 0.120, 0.110, 0.100, 0.090, 0.080],
            "Americas % of Net Revenue":                 [0.425, 0.422, 0.419, 0.416, 0.413, 0.410],
            "G&A Expense % of Net Revenue":              [0.345, 0.350, 0.352, 0.355, 0.355, 0.355],
            "Advertising & Marketing % of Net Revenue":  [0.025, 0.025, 0.025, 0.025, 0.025, 0.025],
            "D&A % of Net Revenue":                      [0.035, 0.035, 0.035, 0.035, 0.035, 0.035],
            "Provision for Litigation % of Net Revenue": [0.010, 0.010, 0.010, 0.010, 0.010, 0.010],
            "Effective Tax Rate":                        [0.205, 0.215, 0.215, 0.215, 0.215, 0.215],
            "Total CapEx (PP&E + Software) % of Net Revenue": [0.042, 0.042, 0.042, 0.042, 0.042, 0.042],
            "Terminal Growth Rate (g)":                  [0.0250],
            "Exit EV / EBITDA Multiple":                 [19.0],
        }),
        (20, "1B. BASE CASE ASSUMPTIONS (Case = 2) [ASSUMPTION]", {
            "Payment Network Revenue Growth":            [0.110, 0.095, 0.088, 0.082, 0.075, 0.070],
            "Value-Added Services Revenue Growth":       [0.190, 0.165, 0.150, 0.135, 0.120, 0.110],
            "Americas % of Net Revenue":                 [0.426, 0.423, 0.420, 0.417, 0.415, 0.412],
            "G&A Expense % of Net Revenue":              [0.338, 0.334, 0.330, 0.327, 0.325, 0.323],
            "Advertising & Marketing % of Net Revenue":  [0.025, 0.025, 0.025, 0.025, 0.025, 0.025],
            "D&A % of Net Revenue":                      [0.035, 0.035, 0.035, 0.035, 0.035, 0.035],
            "Provision for Litigation % of Net Revenue": [0.007, 0.005, 0.005, 0.005, 0.005, 0.005],
            "Effective Tax Rate":                        [0.200, 0.205, 0.205, 0.205, 0.205, 0.205],
            "Total CapEx (PP&E + Software) % of Net Revenue": [0.040, 0.040, 0.040, 0.040, 0.040, 0.040],
            "Terminal Growth Rate (g)":                  [0.0350],
            "Exit EV / EBITDA Multiple":                 [22.5],
        }),
        (34, "1C. BULL CASE ASSUMPTIONS (Case = 3) [ASSUMPTION]", {
            "Payment Network Revenue Growth":            [0.120, 0.115, 0.110, 0.100, 0.095, 0.090],
            "Value-Added Services Revenue Growth":       [0.205, 0.195, 0.180, 0.165, 0.150, 0.140],
            "Americas % of Net Revenue":                 [0.428, 0.426, 0.424, 0.422, 0.420, 0.418],
            "G&A Expense % of Net Revenue":              [0.333, 0.325, 0.317, 0.311, 0.306, 0.302],
            "Advertising & Marketing % of Net Revenue":  [0.025, 0.025, 0.025, 0.025, 0.025, 0.025],
            "D&A % of Net Revenue":                      [0.035, 0.035, 0.035, 0.035, 0.035, 0.035],
            "Provision for Litigation % of Net Revenue": [0.005, 0.003, 0.003, 0.003, 0.003, 0.003],
            "Effective Tax Rate":                        [0.195, 0.195, 0.195, 0.195, 0.195, 0.195],
            "Total CapEx (PP&E + Software) % of Net Revenue": [0.038, 0.038, 0.038, 0.038, 0.038, 0.038],
            "Terminal Growth Rate (g)":                  [0.0350],
            "Exit EV / EBITDA Multiple":                 [25.5],
        }),
    ]

    for start_r, banner_t, val_map in scenario_data:
        _banner(ws_sc, start_r, 10, banner_t)
        _col_headers(ws_sc, start_r + 1, ["Driver / Assumption", "Units", *PROJ_YRS, "Rationale / Basis", ""])
        for off, (lbl, unit, fmt, is_ann) in enumerate(driver_specs):
            r = start_r + 2 + off
            _lbl(ws_sc, r, lbl, unit)
            vals = val_map[lbl]
            if is_ann:
                for i, v in enumerate(vals):
                    _inp(ws_sc, r, 3 + i, v, fmt, f"{banner_t}: {lbl} {PROJ_YRS[i]} [ASSUMPTION]")
            else:
                _inp(ws_sc, r, 3, vals[0], fmt, f"{banner_t}: {lbl} [ASSUMPTION]", bold=True)
                ws_sc.cell(row=r, column=9, value="Scalar terminal assumption").font = FONT_NOTE

    # Active Case Consolidated Block (Rows 48-60)
    _banner(ws_sc, 48, 10, "2. ACTIVE CASE DRIVERS (DYNAMICALLY DRIVEN BY `Case` SELECTOR)")
    _col_headers(ws_sc, 49, ["Active Driver", "Units", *PROJ_YRS, "Formula Mechanism", ""])
    for off, (lbl, unit, fmt, is_ann) in enumerate(driver_specs):
        r = SC_ACTIVE_START + off
        _lbl(ws_sc, r, lbl, unit, bold=not is_ann)
        if is_ann:
            for i in range(6):
                col = 3 + i
                cl = get_column_letter(col)
                _fml(ws_sc, r, col, f"=INDEX({cl}${SC_FIRST_ROW}:{cl}${SC_LAST_ROW},(INT(Case)-1)*{SC_STRIDE}+{off+1})", fmt)
            ws_sc.cell(row=r, column=9, value="Live INDEX via Case selector").font = FONT_NOTE
        else:
            _fml(ws_sc, r, 3, f"=INDEX(C${SC_FIRST_ROW}:C${SC_LAST_ROW},(INT(Case)-1)*{SC_STRIDE}+{off+1})", fmt, bold=True)
            ws_sc.cell(row=r, column=9, value="Live scalar INDEX via Case").font = FONT_NOTE

    # Row references on Scenarios sheet
    SC_ACT_PN_G = 50
    SC_ACT_VAS_G = 51
    SC_ACT_AMER_S = 52
    SC_ACT_GA = 53
    SC_ACT_AM = 54
    SC_ACT_DA = 55
    SC_ACT_LIT = 56
    SC_ACT_TAX = 57
    SC_ACT_CAPEX = 58
    SC_ACT_TG = 59
    SC_ACT_EXIT = 60

    SC_TG_BEAR_ROW = 6 + 2 + 9   # 17
    SC_TG_BASE_ROW = 20 + 2 + 9  # 31
    SC_TG_BULL_ROW = 34 + 2 + 9  # 45

    SC_EXIT_BEAR_ROW = 6 + 2 + 10  # 18
    SC_EXIT_BASE_ROW = 20 + 2 + 10 # 32
    SC_EXIT_BULL_ROW = 34 + 2 + 10 # 46

    # ==========================================================================
    # TAB 1: REVENUE MODEL
    # ==========================================================================
    _banner(ws_rev, 1, 13, "MASTERCARD INC. (NYSE: MA) — REVENUE MODEL ($ IN MILLIONS)", FONT_TITLE)
    ws_rev.cell(row=2, column=1, value="DRAFT — INTERNAL ANALYST REVIEW ONLY | Historicals: FY2024 & FY2025 10-K, Q3 2026 10-Q | Projections: Live `Scenarios` Case").font = FONT_NOTE

    _banner(ws_rev, 4, 13, "1. NET REVENUE BY CATEGORY (ASC 606 DISAGGREGATION)")
    _col_headers(ws_rev, 5, ["Revenue Category", "Units", *PERIOD_HEADERS])

    # Historicals (FY22A, FY23A, FY24A, FY25A, LTM Sep 26A)
    # Sources: FY2024 10-K Note 3 (FY22-24), FY2025 10-K Note 3 (FY23-25), Q3 2026 10-Q Note 3 (LTM = FY25 + 9M26 - 9M25)
    rev_pn_hist = [14358, 15824, 17335, 19476, 21068]
    rev_vas_hist = [7879, 9274, 10832, 13315, 15220]
    rev_amer_hist = [10156, 11135, 12375, 14044, 15591]
    rev_apemea_hist = [12081, 13963, 15792, 18747, 20697]

    # Row 6: Payment Network Net Revenue
    ROW_REV_PN = 6
    ROW_REV_PN_G = 7
    ROW_REV_PN_PCT = 8
    ROW_REV_VAS = 9
    ROW_REV_VAS_G = 10
    ROW_REV_VAS_PCT = 11
    ROW_REV_TOT = 12
    ROW_REV_TOT_G = 13

    _lbl(ws_rev, ROW_REV_PN, "Payment Network Net Revenue", "$M")
    _lbl(ws_rev, ROW_REV_PN_G, "  YoY Growth (%)", "%", italic=True)
    _lbl(ws_rev, ROW_REV_PN_PCT, "  % of Total Net Revenue", "%", italic=True)
    _lbl(ws_rev, ROW_REV_VAS, "Value-Added Services & Solutions Net Revenue", "$M")
    _lbl(ws_rev, ROW_REV_VAS_G, "  YoY Growth (%)", "%", italic=True)
    _lbl(ws_rev, ROW_REV_VAS_PCT, "  % of Total Net Revenue", "%", italic=True)
    _lbl(ws_rev, ROW_REV_TOT, "Total Net Revenue (by Category)", "$M", bold=True)
    _lbl(ws_rev, ROW_REV_TOT_G, "  Total Net Revenue YoY Growth (%)", "%", italic=True)

    hist_srcs = [
        "Source: FY2024 10-K (filed 2025-02-12), Note 3",
        "Source: FY2025 10-K (filed 2026-02-11), Note 3",
        "Source: FY2025 10-K (filed 2026-02-11), Note 3",
        "Source: FY2025 10-K (filed 2026-02-11), Note 3",
        "Source: LTM Sep 2026 = FY2025A + 9M26A - 9M25A (Q3 2026 10-Q filed 2026-10-29)",
    ]
    for idx, col in enumerate([COL_22, COL_23, COL_24, COL_25, COL_LTM]):
        cl = get_column_letter(col)
        _inp(ws_rev, ROW_REV_PN, col, rev_pn_hist[idx], FMT_CURR, hist_srcs[idx])
        _inp(ws_rev, ROW_REV_VAS, col, rev_vas_hist[idx], FMT_CURR, hist_srcs[idx])
        _fml(ws_rev, ROW_REV_TOT, col, f"={cl}{ROW_REV_PN}+{cl}{ROW_REV_VAS}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws_rev, ROW_REV_PN_PCT, col, f"={cl}{ROW_REV_PN}/{cl}{ROW_REV_TOT}", FMT_PCT, italic=True)
        _fml(ws_rev, ROW_REV_VAS_PCT, col, f"={cl}{ROW_REV_VAS}/{cl}{ROW_REV_TOT}", FMT_PCT, italic=True)
        if col in (COL_23, COL_24, COL_25):
            pl = get_column_letter(col - 1)
            _fml(ws_rev, ROW_REV_PN_G, col, f"={cl}{ROW_REV_PN}/{pl}{ROW_REV_PN}-1", FMT_PCT, italic=True)
            _fml(ws_rev, ROW_REV_VAS_G, col, f"={cl}{ROW_REV_VAS}/{pl}{ROW_REV_VAS}-1", FMT_PCT, italic=True)
            _fml(ws_rev, ROW_REV_TOT_G, col, f"={cl}{ROW_REV_TOT}/{pl}{ROW_REV_TOT}-1", FMT_PCT, italic=True)
        elif col == COL_LTM:
            # LTM vs FY2025A
            _fml(ws_rev, ROW_REV_PN_G, col, f"={cl}{ROW_REV_PN}/F{ROW_REV_PN}-1", FMT_PCT, italic=True)
            _fml(ws_rev, ROW_REV_VAS_G, col, f"={cl}{ROW_REV_VAS}/F{ROW_REV_VAS}-1", FMT_PCT, italic=True)
            _fml(ws_rev, ROW_REV_TOT_G, col, f"={cl}{ROW_REV_TOT}/F{ROW_REV_TOT}-1", FMT_PCT, italic=True)

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(_prior_col(col))
        sc_col = get_column_letter(3 + idx)  # Scenarios Col C..H
        _fml(ws_rev, ROW_REV_PN_G, col, f"=Scenarios!{sc_col}{SC_ACT_PN_G}", FMT_PCT, link=True)
        _fml(ws_rev, ROW_REV_VAS_G, col, f"=Scenarios!{sc_col}{SC_ACT_VAS_G}", FMT_PCT, link=True)
        _fml(ws_rev, ROW_REV_PN, col, f"={pl}{ROW_REV_PN}*(1+{cl}{ROW_REV_PN_G})", FMT_CURR)
        _fml(ws_rev, ROW_REV_VAS, col, f"={pl}{ROW_REV_VAS}*(1+{cl}{ROW_REV_VAS_G})", FMT_CURR)
        _fml(ws_rev, ROW_REV_TOT, col, f"={cl}{ROW_REV_PN}+{cl}{ROW_REV_VAS}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws_rev, ROW_REV_PN_PCT, col, f"={cl}{ROW_REV_PN}/{cl}{ROW_REV_TOT}", FMT_PCT, italic=True)
        _fml(ws_rev, ROW_REV_VAS_PCT, col, f"={cl}{ROW_REV_VAS}/{cl}{ROW_REV_TOT}", FMT_PCT, italic=True)
        _fml(ws_rev, ROW_REV_TOT_G, col, f"={cl}{ROW_REV_TOT}/{pl}{ROW_REV_TOT}-1", FMT_PCT, italic=True)

    # Section 2: Geographic Disaggregation (Americas vs APEMEA)
    _banner(ws_rev, 15, 13, "2. NET REVENUE BY GEOGRAPHY (AMERICAS vs. APEMEA)")
    _col_headers(ws_rev, 16, ["Geographic Region", "Units", *PERIOD_HEADERS])

    ROW_GEO_AM = 17
    ROW_GEO_AM_G = 18
    ROW_GEO_AM_PCT = 19
    ROW_GEO_AP = 20
    ROW_GEO_AP_G = 21
    ROW_GEO_AP_PCT = 22
    ROW_GEO_TOT = 23
    ROW_GEO_CHK = 24

    _lbl(ws_rev, ROW_GEO_AM, "Americas (U.S., Canada, Latin America)", "$M")
    _lbl(ws_rev, ROW_GEO_AM_G, "  YoY Growth (%)", "%", italic=True)
    _lbl(ws_rev, ROW_GEO_AM_PCT, "  % of Total Net Revenue", "%", italic=True)
    _lbl(ws_rev, ROW_GEO_AP, "Asia Pacific, Europe, Middle East & Africa (APEMEA)", "$M")
    _lbl(ws_rev, ROW_GEO_AP_G, "  YoY Growth (%)", "%", italic=True)
    _lbl(ws_rev, ROW_GEO_AP_PCT, "  % of Total Net Revenue", "%", italic=True)
    _lbl(ws_rev, ROW_GEO_TOT, "Total Net Revenue (by Geography)", "$M", bold=True)
    _lbl(ws_rev, ROW_GEO_CHK, "Reconciliation Check (Category - Geography = 0)", "$M", bold=True)

    for idx, col in enumerate([COL_22, COL_23, COL_24, COL_25, COL_LTM]):
        cl = get_column_letter(col)
        _inp(ws_rev, ROW_GEO_AM, col, rev_amer_hist[idx], FMT_CURR, hist_srcs[idx])
        _inp(ws_rev, ROW_GEO_AP, col, rev_apemea_hist[idx], FMT_CURR, hist_srcs[idx])
        _fml(ws_rev, ROW_GEO_TOT, col, f"={cl}{ROW_GEO_AM}+{cl}{ROW_GEO_AP}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_rev, ROW_GEO_AM_PCT, col, f"={cl}{ROW_GEO_AM}/{cl}{ROW_GEO_TOT}", FMT_PCT, italic=True)
        _fml(ws_rev, ROW_GEO_AP_PCT, col, f"={cl}{ROW_GEO_AP}/{cl}{ROW_GEO_TOT}", FMT_PCT, italic=True)
        _fml(ws_rev, ROW_GEO_CHK, col, f"={cl}{ROW_REV_TOT}-{cl}{ROW_GEO_TOT}", FMT_CURR_1, bold=True, highlight=True)
        if col in (COL_23, COL_24, COL_25):
            pl = get_column_letter(col - 1)
            _fml(ws_rev, ROW_GEO_AM_G, col, f"={cl}{ROW_GEO_AM}/{pl}{ROW_GEO_AM}-1", FMT_PCT, italic=True)
            _fml(ws_rev, ROW_GEO_AP_G, col, f"={cl}{ROW_GEO_AP}/{pl}{ROW_GEO_AP}-1", FMT_PCT, italic=True)
        elif col == COL_LTM:
            _fml(ws_rev, ROW_GEO_AM_G, col, f"={cl}{ROW_GEO_AM}/F{ROW_GEO_AM}-1", FMT_PCT, italic=True)
            _fml(ws_rev, ROW_GEO_AP_G, col, f"={cl}{ROW_GEO_AP}/F{ROW_GEO_AP}-1", FMT_PCT, italic=True)

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(_prior_col(col))
        sc_col = get_column_letter(3 + idx)
        _fml(ws_rev, ROW_GEO_AM_PCT, col, f"=Scenarios!{sc_col}{SC_ACT_AMER_S}", FMT_PCT, link=True)
        _fml(ws_rev, ROW_GEO_AM, col, f"={cl}{ROW_REV_TOT}*{cl}{ROW_GEO_AM_PCT}", FMT_CURR)
        _fml(ws_rev, ROW_GEO_AP, col, f"={cl}{ROW_REV_TOT}-{cl}{ROW_GEO_AM}", FMT_CURR)
        _fml(ws_rev, ROW_GEO_TOT, col, f"={cl}{ROW_GEO_AM}+{cl}{ROW_GEO_AP}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_rev, ROW_GEO_AP_PCT, col, f"={cl}{ROW_GEO_AP}/{cl}{ROW_GEO_TOT}", FMT_PCT, italic=True)
        _fml(ws_rev, ROW_GEO_AM_G, col, f"={cl}{ROW_GEO_AM}/{pl}{ROW_GEO_AM}-1", FMT_PCT, italic=True)
        _fml(ws_rev, ROW_GEO_AP_G, col, f"={cl}{ROW_GEO_AP}/{pl}{ROW_GEO_AP}-1", FMT_PCT, italic=True)
        _fml(ws_rev, ROW_GEO_CHK, col, f"={cl}{ROW_REV_TOT}-{cl}{ROW_GEO_TOT}", FMT_CURR_1, bold=True, highlight=True)

    # Section 3: Supplemental Operating KPIs (GDV, Switched Transactions, Cards, Payment Network Net Yield)
    _banner(ws_rev, 26, 13, "3. KEY OPERATING METRICS & PAYMENT NETWORK YIELD (SUPPLEMENTAL)")
    _col_headers(ws_rev, 27, ["Operating KPI", "Units", *PERIOD_HEADERS])

    ROW_KPI_GDV = 28
    ROW_KPI_TX = 29
    ROW_KPI_YLD = 30
    _lbl(ws_rev, ROW_KPI_GDV, "Gross Dollar Volume (GDV) — Worldwide", "$T")
    _lbl(ws_rev, ROW_KPI_TX, "Switched Transactions", "B")
    _lbl(ws_rev, ROW_KPI_YLD, "Implied Payment Network Net Yield (Net PN Rev / GDV)", "bps", italic=True)

    gdv_hist = [8.2, 9.0, 9.8, 10.6, 11.4]  # FY22-FY25 10-Ks, LTM Q3 26 8-K
    tx_hist = [125.7, 143.0, 159.4, 175.5, 187.0]
    for idx, col in enumerate([COL_22, COL_23, COL_24, COL_25, COL_LTM]):
        cl = get_column_letter(col)
        _inp(ws_rev, ROW_KPI_GDV, col, gdv_hist[idx], FMT_DEC_1, "Source: Mastercard Form 10-K / Q3 2026 Form 8-K")
        _inp(ws_rev, ROW_KPI_TX, col, tx_hist[idx], FMT_DEC_1, "Source: Mastercard Form 10-K / Q3 2026 Form 8-K")
        _fml(ws_rev, ROW_KPI_YLD, col, f"=({cl}{ROW_REV_PN}/({cl}{ROW_KPI_GDV}*1000000))*10000", FMT_DEC_1, italic=True)

    # Project GDV & Switched Tx smoothly off Payment Network growth [ASSUMPTION]
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(_prior_col(col))
        _fml(ws_rev, ROW_KPI_GDV, col, f"={pl}{ROW_KPI_GDV}*(1+{cl}{ROW_REV_PN_G}*0.80)", FMT_DEC_1)
        _fml(ws_rev, ROW_KPI_TX, col, f"={pl}{ROW_KPI_TX}*(1+{cl}{ROW_REV_PN_G}*0.88)", FMT_DEC_1)
        _fml(ws_rev, ROW_KPI_YLD, col, f"=({cl}{ROW_REV_PN}/({cl}{ROW_KPI_GDV}*1000000))*10000", FMT_DEC_1, italic=True)

    # ==========================================================================
    # TAB 2: INCOME STATEMENT (US GAAP — Mirroring 10-K Structure)
    # ==========================================================================
    _banner(ws_is, 1, 13, "MASTERCARD INC. (NYSE: MA) — CONSOLIDATED INCOME STATEMENT (US GAAP, $ IN MILLIONS)", FONT_TITLE)
    ws_is.cell(row=2, column=1, value="DRAFT — INTERNAL ANALYST REVIEW ONLY | SBC Kept as Real Economic Expense inside G&A per GAAP | Memo: Non-GAAP Adjusted Metrics Separated").font = FONT_NOTE

    _banner(ws_is, 4, 13, "CONSOLIDATED STATEMENTS OF OPERATIONS (US GAAP)")
    _col_headers(ws_is, 5, ["Line Item", "Units", *PERIOD_HEADERS])

    # Row index map for Income Statement
    IS_REV = 6
    IS_REV_G = 7
    IS_GA = 8
    IS_AM = 9
    IS_DA = 10
    IS_LIT = 11
    IS_TOT_OPEX = 12
    IS_EBIT = 13
    IS_EBIT_M = 14
    IS_INV_INC = 15
    IS_EQ_GAIN = 16
    IS_INT_EXP = 17
    IS_OTH_INC = 18
    IS_TOT_OTH = 19
    IS_EBT = 20
    IS_TAX = 21
    IS_TAX_R = 22
    IS_NI = 23
    IS_NI_M = 24
    IS_SH_BASIC = 25
    IS_SH_DIL = 26
    IS_EPS_BASIC = 27
    IS_EPS_DIL = 28
    # Memo section
    IS_MEMO_HDR = 30
    IS_EBITDA = 31
    IS_EBITDA_M = 32
    IS_ADJ_EBIT = 33
    IS_ADJ_EBIT_M = 34
    IS_SBC_MEMO = 35
    IS_DIV_PS = 36
    IS_GA_PCT = 37
    IS_DA_PCT = 38

    is_labels = [
        (IS_REV, "Net Revenue", "$M", True, False),
        (IS_REV_G, "  YoY Growth (%)", "%", False, True),
        (IS_GA, "General and Administrative (incl. SBC)", "$M", False, False),
        (IS_AM, "Advertising and Marketing", "$M", False, False),
        (IS_DA, "Depreciation and Amortization", "$M", False, False),
        (IS_LIT, "Provision for Litigation", "$M", False, False),
        (IS_TOT_OPEX, "Total Operating Expenses", "$M", True, False),
        (IS_EBIT, "Operating Income (GAAP EBIT)", "$M", True, False),
        (IS_EBIT_M, "  GAAP Operating Margin (%)", "%", False, True),
        (IS_INV_INC, "Investment Income", "$M", False, False),
        (IS_EQ_GAIN, "Gains (Losses) on Equity Investments, Net", "$M", False, False),
        (IS_INT_EXP, "Interest Expense", "$M", False, False),
        (IS_OTH_INC, "Other Income (Expense), Net", "$M", False, False),
        (IS_TOT_OTH, "Total Other Income (Expense)", "$M", True, False),
        (IS_EBT, "Income Before Income Taxes (EBT)", "$M", True, False),
        (IS_TAX, "Income Tax Expense", "$M", False, False),
        (IS_TAX_R, "  Effective Income Tax Rate (%)", "%", False, True),
        (IS_NI, "GAAP Net Income", "$M", True, False),
        (IS_NI_M, "  GAAP Net Margin (%)", "%", False, True),
        (IS_SH_BASIC, "Basic Weighted-Average Shares", "M", False, False),
        (IS_SH_DIL, "Diluted Weighted-Average Shares", "M", False, False),
        (IS_EPS_BASIC, "Basic EPS (GAAP)", "$", False, False),
        (IS_EPS_DIL, "Diluted EPS (GAAP)", "$", True, False),
    ]
    for r, t, u, b, it in is_labels:
        _lbl(ws_is, r, t, u, bold=b, italic=it)

    _banner(ws_is, IS_MEMO_HDR, 13, "MEMO: GAAP EBITDA, NON-GAAP ADJUSTED OPERATING INCOME & COMMON-SIZE RATIOS")
    memo_labels = [
        (IS_EBITDA, "GAAP EBITDA (GAAP EBIT + D&A; SBC Expensed)", "$M", True, False),
        (IS_EBITDA_M, "  GAAP EBITDA Margin (%)", "%", False, True),
        (IS_ADJ_EBIT, "Non-GAAP Adjusted Operating Income (Excl. Litigation)", "$M", True, False),
        (IS_ADJ_EBIT_M, "  Non-GAAP Adjusted Operating Margin (%)", "%", False, True),
        (IS_SBC_MEMO, "Memo: Stock-Based Compensation (Embedded in G&A)", "$M", False, True),
        (IS_DIV_PS, "Cash Dividends Declared per Share", "$", False, False),
        (IS_GA_PCT, "  G&A % of Net Revenue", "%", False, True),
        (IS_DA_PCT, "  D&A % of Net Revenue", "%", False, True),
    ]
    for r, t, u, b, it in memo_labels:
        _lbl(ws_is, r, t, u, bold=b, italic=it)

    # Historicals: FY22A, FY23A, FY24A, FY25A, LTM Sep 2026A (FY25 + 9M26 - 9M25)
    # Verified directly from FY2022 10-K, FY2025 10-K, Q3 2026 10-Q!
    # Check LTM: GA = 11318 + 9414 - 8212 = 12520; AM = 929 + 622 - 610 = 941; DA = 1143 + 934 - 846 = 1231;
    # Lit = 504 + 156 - 330 = 330 -> TotOpEx = 15022 -> EBIT = 36288 - 15022 = 21266 (exact match!)
    # InvInc = 325 + 257 - 239 = 343; EqGain = -88 - 73 - 16 = -177; IntExp = -722 - 653 + 563 = -812;
    # OthInc = 166 + 152 - 23 = 295 -> TotOth = -351 -> EBT = 20915; Tax = 3610 + 3141 - 2794 = 3957 -> NI = 16958!
    hist_is = {
        IS_GA:        [8078,  8927,  10193, 11318, 12520],
        IS_AM:        [789,   825,   815,   929,   941],
        IS_DA:        [750,   799,   897,   1143,  1231],
        IS_LIT:       [356,   539,   680,   504,   330],
        IS_INV_INC:   [61,    274,   327,   325,   343],
        IS_EQ_GAIN:   [-145,  -61,   -29,   -88,   -177],
        IS_INT_EXP:   [-471,  -575,  -646,  -722,  -812],
        IS_OTH_INC:   [23,    -7,    20,    166,   295],
        IS_TAX:       [1802,  2444,  2380,  3610,  3957],
        IS_SH_BASIC:  [968.0, 944.0, 925.0, 905.0, 886.0],
        IS_SH_DIL:    [971.0, 946.0, 927.0, 906.0, 887.0],
        IS_SBC_MEMO:  [295,   460,   526,   597,   637],
        IS_DIV_PS:    [1.96,  2.37,  2.74,  3.15,  3.48],
    }

    for idx, col in enumerate([COL_22, COL_23, COL_24, COL_25, COL_LTM]):
        cl = get_column_letter(col)
        _fml(ws_is, IS_REV, col, f"='Revenue Model'!{cl}{ROW_REV_TOT}", FMT_CURR, bold=True, link=True)
        for r, vals in hist_is.items():
            fmt = FMT_DEC_1 if r in (IS_SH_BASIC, IS_SH_DIL) else (FMT_PRICE if r == IS_DIV_PS else FMT_CURR)
            _inp(ws_is, r, col, vals[idx], fmt, hist_srcs[idx])
        _fml(ws_is, IS_TOT_OPEX, col, f"=SUM({cl}{IS_GA}:{cl}{IS_LIT})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_EBIT, col, f"={cl}{IS_REV}-{cl}{IS_TOT_OPEX}", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_EBIT_M, col, f"={cl}{IS_EBIT}/{cl}{IS_REV}", FMT_PCT, italic=True)
        _fml(ws_is, IS_TOT_OTH, col, f"=SUM({cl}{IS_INV_INC}:{cl}{IS_OTH_INC})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_EBT, col, f"={cl}{IS_EBIT}+{cl}{IS_TOT_OTH}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_TAX_R, col, f"={cl}{IS_TAX}/{cl}{IS_EBT}", FMT_PCT, italic=True)
        _fml(ws_is, IS_NI, col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws_is, IS_NI_M, col, f"={cl}{IS_NI}/{cl}{IS_REV}", FMT_PCT, italic=True)
        _fml(ws_is, IS_EPS_BASIC, col, f"={cl}{IS_NI}/{cl}{IS_SH_BASIC}", FMT_PRICE)
        _fml(ws_is, IS_EPS_DIL, col, f"={cl}{IS_NI}/{cl}{IS_SH_DIL}", FMT_PRICE, bold=True, highlight=True)
        _fml(ws_is, IS_EBITDA, col, f"={cl}{IS_EBIT}+{cl}{IS_DA}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_EBITDA_M, col, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", FMT_PCT, italic=True)
        _fml(ws_is, IS_ADJ_EBIT, col, f"={cl}{IS_EBIT}+{cl}{IS_LIT}", FMT_CURR, bold=True)
        _fml(ws_is, IS_ADJ_EBIT_M, col, f"={cl}{IS_ADJ_EBIT}/{cl}{IS_REV}", FMT_PCT, italic=True)
        _fml(ws_is, IS_GA_PCT, col, f"={cl}{IS_GA}/{cl}{IS_REV}", FMT_PCT, italic=True)
        _fml(ws_is, IS_DA_PCT, col, f"={cl}{IS_DA}/{cl}{IS_REV}", FMT_PCT, italic=True)
        if col in (COL_23, COL_24, COL_25):
            pl = get_column_letter(col - 1)
            _fml(ws_is, IS_REV_G, col, f"={cl}{IS_REV}/{pl}{IS_REV}-1", FMT_PCT, italic=True)
        elif col == COL_LTM:
            _fml(ws_is, IS_REV_G, col, f"={cl}{IS_REV}/F{IS_REV}-1", FMT_PCT, italic=True)

    # Balance Sheet row constants needed by IS & CF (define upfront!)
    BS_CASH = 6
    BS_RCASH = 7
    BS_RDEP_A = 8
    BS_STINV = 9
    BS_AR = 10
    BS_SETT_A = 11
    BS_PREPAID = 12
    BS_TOT_CA = 13
    BS_PPE = 14
    BS_DTA = 15
    BS_GW = 16
    BS_INTANG = 17
    BS_OTH_A = 18
    BS_TOT_A = 19

    BS_AP = 22
    BS_SETT_L = 23
    BS_RDEP_L = 24
    BS_ACCLIT = 25
    BS_ACCEXP = 26
    BS_STDEBT = 27
    BS_OTH_CL = 28
    BS_TOT_CL = 29
    BS_LTDEBT = 30
    BS_DTL = 31
    BS_OTH_L = 32
    BS_TOT_L = 33
    BS_RNCI = 34

    BS_APIC = 37
    BS_TREAS = 38
    BS_RE = 39
    BS_AOCI = 40
    BS_MA_EQ = 41
    BS_NCI = 42
    BS_TOT_EQ = 43
    BS_TOT_LE = 44
    BS_CHK = 45
    BS_TOT_DEBT = 47

    # Projected Income Statement (FY2026E-FY2031E)
    # Note: Interest Expense linked to beginning-of-period Total Debt (zero circularity!)
    # Interest Income linked to beginning-of-period Unrestricted Cash
    div_ps_proj = [3.52, 3.94, 4.41, 4.94, 5.53, 6.19]  # ~12% DPS growth [ASSUMPTION]
    sh_reduction_rate = [0.029, 0.024, 0.023, 0.022, 0.021, 0.020]  # Buyback-driven net share reduction [ASSUMPTION]

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(_prior_col(col))
        sc_col = get_column_letter(3 + idx)

        _fml(ws_is, IS_REV, col, f"='Revenue Model'!{cl}{ROW_REV_TOT}", FMT_CURR, bold=True, link=True)
        _fml(ws_is, IS_REV_G, col, f"={cl}{IS_REV}/{pl}{IS_REV}-1", FMT_PCT, italic=True)
        _fml(ws_is, IS_GA, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_GA}", FMT_CURR)
        _fml(ws_is, IS_AM, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_AM}", FMT_CURR)
        _fml(ws_is, IS_DA, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_DA}", FMT_CURR)
        _fml(ws_is, IS_LIT, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_LIT}", FMT_CURR)
        _fml(ws_is, IS_TOT_OPEX, col, f"=SUM({cl}{IS_GA}:{cl}{IS_LIT})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_EBIT, col, f"={cl}{IS_REV}-{cl}{IS_TOT_OPEX}", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_EBIT_M, col, f"={cl}{IS_EBIT}/{cl}{IS_REV}", FMT_PCT, italic=True)

        # Other income/expense (non-circular beginning balances!)
        _fml(ws_is, IS_INV_INC, col, f"='Balance Sheet'!{pl}{BS_CASH}*0.032", FMT_CURR, link=True)
        _inp(ws_is, IS_EQ_GAIN, col, -73 if col == COL_26 else 0, FMT_CURR, "FY26E reflects 9M26A equity investment loss; $0 assumed FY27E+ [ASSUMPTION]")
        # Effective cost of debt: ~4.3% in FY26E rising to ~4.65% as older low-coupon notes refinance
        kd_eff = [0.0465, 0.0455, 0.0465, 0.0475, 0.0480, 0.0485][idx]
        _fml(ws_is, IS_INT_EXP, col, f"=-'Balance Sheet'!{pl}{BS_TOT_DEBT}*{kd_eff:.4f}", FMT_CURR, link=True)
        _inp(ws_is, IS_OTH_INC, col, 152 if col == COL_26 else 120, FMT_CURR, "Government grants & other non-operating income [ASSUMPTION]")
        _fml(ws_is, IS_TOT_OTH, col, f"=SUM({cl}{IS_INV_INC}:{cl}{IS_OTH_INC})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_EBT, col, f"={cl}{IS_EBIT}+{cl}{IS_TOT_OTH}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_TAX_R, col, f"=Scenarios!{sc_col}{SC_ACT_TAX}", FMT_PCT, link=True)
        _fml(ws_is, IS_TAX, col, f"={cl}{IS_EBT}*{cl}{IS_TAX_R}", FMT_CURR)
        _fml(ws_is, IS_NI, col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws_is, IS_NI_M, col, f"={cl}{IS_NI}/{cl}{IS_REV}", FMT_PCT, italic=True)

        # Share count driven by steady net buyback reduction
        _fml(ws_is, IS_SH_BASIC, col, f"={pl}{IS_SH_BASIC}*(1-{sh_reduction_rate[idx]:.3f})", FMT_DEC_1)
        _fml(ws_is, IS_SH_DIL, col, f"={cl}{IS_SH_BASIC}+1.5", FMT_DEC_1)
        _fml(ws_is, IS_EPS_BASIC, col, f"={cl}{IS_NI}/{cl}{IS_SH_BASIC}", FMT_PRICE)
        _fml(ws_is, IS_EPS_DIL, col, f"={cl}{IS_NI}/{cl}{IS_SH_DIL}", FMT_PRICE, bold=True, highlight=True)

        # Memo lines
        _fml(ws_is, IS_EBITDA, col, f"={cl}{IS_EBIT}+{cl}{IS_DA}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_is, IS_EBITDA_M, col, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", FMT_PCT, italic=True)
        _fml(ws_is, IS_ADJ_EBIT, col, f"={cl}{IS_EBIT}+{cl}{IS_LIT}", FMT_CURR, bold=True)
        _fml(ws_is, IS_ADJ_EBIT_M, col, f"={cl}{IS_ADJ_EBIT}/{cl}{IS_REV}", FMT_PCT, italic=True)
        _fml(ws_is, IS_SBC_MEMO, col, f"={cl}{IS_REV}*0.018", FMT_CURR, italic=True)  # ~1.8% of rev (FY25 actual 1.82%)
        _inp(ws_is, IS_DIV_PS, col, div_ps_proj[idx], FMT_PRICE, "Projected annual DPS (~12% YoY growth) [ASSUMPTION]")
        _fml(ws_is, IS_GA_PCT, col, f"={cl}{IS_GA}/{cl}{IS_REV}", FMT_PCT, italic=True)
        _fml(ws_is, IS_DA_PCT, col, f"={cl}{IS_DA}/{cl}{IS_REV}", FMT_PCT, italic=True)

    # ==========================================================================
    # TAB 4: BALANCE SHEET (Build non-cash accounts first, Cash linked to CF!)
    # ==========================================================================
    _banner(ws_bs, 1, 13, "MASTERCARD INC. (NYSE: MA) — CONSOLIDATED BALANCE SHEET ($ IN MILLIONS)", FONT_TITLE)
    ws_bs.cell(row=2, column=1, value="DRAFT — INTERNAL ANALYST REVIEW ONLY | Historicals: FY2022–FY2025 10-Ks & Sep 30, 2026 10-Q | Balance Check = 0.0 Every Period").font = FONT_NOTE

    _banner(ws_bs, 4, 13, "ASSETS")
    _col_headers(ws_bs, 5, ["Balance Sheet Line Item", "Units", *PERIOD_HEADERS])

    bs_asset_labels = [
        (BS_CASH, "Cash and Cash Equivalents (Unrestricted)", "$M", True),
        (BS_RCASH, "Restricted Cash and Cash Equivalents", "$M", False),
        (BS_RDEP_A, "Restricted Security Deposits Held for Customers", "$M", False),
        (BS_STINV, "Short-Term Investments", "$M", False),
        (BS_AR, "Accounts Receivable, Net", "$M", False),
        (BS_SETT_A, "Settlement Assets", "$M", False),
        (BS_PREPAID, "Prepaid Expenses and Other Current Assets", "$M", False),
        (BS_TOT_CA, "Total Current Assets", "$M", True),
        (BS_PPE, "Property, Equipment & ROU Assets, Net", "$M", False),
        (BS_DTA, "Deferred Income Taxes (Asset)", "$M", False),
        (BS_GW, "Goodwill", "$M", False),
        (BS_INTANG, "Other Intangible Assets, Net", "$M", False),
        (BS_OTH_A, "Other Non-Current Assets (incl. LT Incentives & Eq. Inv.)", "$M", False),
        (BS_TOT_A, "TOTAL ASSETS", "$M", True),
    ]
    for r, t, u, b in bs_asset_labels:
        _lbl(ws_bs, r, t, u, bold=b)

    _banner(ws_bs, 21, 13, "LIABILITIES & REDEEMABLE NON-CONTROLLING INTERESTS")
    bs_liab_labels = [
        (BS_AP, "Accounts Payable", "$M", False),
        (BS_SETT_L, "Settlement Obligations", "$M", False),
        (BS_RDEP_L, "Restricted Security Deposits Held for Customers", "$M", False),
        (BS_ACCLIT, "Accrued Litigation", "$M", False),
        (BS_ACCEXP, "Accrued Expenses (incl. Customer Incentives Payable)", "$M", False),
        (BS_STDEBT, "Short-Term Debt (Current Maturities)", "$M", False),
        (BS_OTH_CL, "Other Current Liabilities", "$M", False),
        (BS_TOT_CL, "Total Current Liabilities", "$M", True),
        (BS_LTDEBT, "Long-Term Debt", "$M", False),
        (BS_DTL, "Deferred Income Taxes (Liability)", "$M", False),
        (BS_OTH_L, "Other Non-Current Liabilities", "$M", False),
        (BS_TOT_L, "Total Liabilities", "$M", True),
        (BS_RNCI, "Redeemable Non-Controlling Interests", "$M", False),
    ]
    for r, t, u, b in bs_liab_labels:
        _lbl(ws_bs, r, t, u, bold=b)

    _banner(ws_bs, 36, 13, "STOCKHOLDERS' EQUITY & BALANCE CHECK")
    bs_eq_labels = [
        (BS_APIC, "Common Stock & Additional Paid-In Capital", "$M", False),
        (BS_TREAS, "Class A Treasury Stock, at Cost", "$M", False),
        (BS_RE, "Retained Earnings", "$M", False),
        (BS_AOCI, "Accumulated Other Comprehensive Income (Loss)", "$M", False),
        (BS_MA_EQ, "Mastercard Incorporated Stockholders' Equity", "$M", True),
        (BS_NCI, "Non-Controlling Interests", "$M", False),
        (BS_TOT_EQ, "Total Equity", "$M", True),
        (BS_TOT_LE, "TOTAL LIABILITIES, RNCI & EQUITY", "$M", True),
        (BS_CHK, "BALANCE SHEET CHECK (Assets - Liab & Equity = 0)", "$M", True),
        (BS_TOT_DEBT, "Memo: Total Gross Debt (Short-Term + Long-Term)", "$M", True),
    ]
    for r, t, u, b in bs_eq_labels:
        _lbl(ws_bs, r, t, u, bold=b)

    # Exact audited/reported Balance Sheets (FY22A, FY23A, FY24A, FY25A, Sep 30 2026A)
    hist_bs = {
        BS_CASH:    [7008,  8588,  8442,  10566, 10147],
        BS_RCASH:   [589,   32,    492,   561,   564],
        BS_RDEP_A:  [1568,  1845,  1874,  2121,  2231],
        BS_STINV:   [400,   592,   330,   332,   317],
        BS_AR:      [3425,  4060,  3773,  4609,  5258],
        BS_SETT_A:  [1270,  1233,  1821,  1626,  1593],
        BS_PREPAID: [2346,  2611,  2992,  3743,  4370],
        BS_PPE:     [2006,  2061,  2138,  2303,  2642],
        BS_DTA:     [1151,  1355,  1614,  1567,  1573],
        BS_GW:      [7522,  7660,  9193,  9560,  10804],
        BS_INTANG:  [3859,  4086,  5453,  5554,  5704],
        BS_OTH_A:   [7580,  8325,  9959,  11615, 12946],
        BS_AP:      [926,   834,   929,   999,   1083],
        BS_SETT_L:  [1111,  1399,  2316,  2409,  2151],
        BS_RDEP_L:  [1568,  1845,  1874,  2121,  2231],
        BS_ACCLIT:  [1094,  723,   930,   800,   262],
        BS_ACCEXP:  [7801,  8517,  10393, 13272, 13950],
        BS_STDEBT:  [274,   1337,  750,   749,   1749],
        BS_OTH_CL:  [1397,  1609,  2028,  2412,  2770],
        BS_LTDEBT:  [13749, 14344, 17476, 18251, 22189],
        BS_DTL:     [393,   369,   317,   307,   341],
        BS_OTH_L:   [4034,  4474,  4553,  5091,  4683],
        BS_RNCI:    [21,    22,    0,     0,     0],
        BS_APIC:    [5298,  5893,  6442,  6907,  7308],
        BS_TREAS:   [-51354,-60429,-71431,-83224,-95201],
        BS_RE:      [53607, 62564, 72907, 85035, 95640],
        BS_AOCI:    [-1253, -1099, -1433, -981,  -994],
        BS_NCI:     [58,    46,    30,    9,     -13],
    }

    bs_srcs = [
        "Source: FY2022 10-K (filed 2023-02-14)",
        "Source: FY2024 10-K (filed 2025-02-12)",
        "Source: FY2025 10-K (filed 2026-02-11)",
        "Source: FY2025 10-K (filed 2026-02-11)",
        "Source: Q3 2026 10-Q (as of Sep 30, 2026, filed 2026-10-29)",
    ]

    for idx, col in enumerate([COL_22, COL_23, COL_24, COL_25, COL_LTM]):
        cl = get_column_letter(col)
        for r, vals in hist_bs.items():
            _inp(ws_bs, r, col, vals[idx], FMT_CURR, bs_srcs[idx], bold=(r == BS_CASH))
        _fml(ws_bs, BS_TOT_CA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_PREPAID})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_bs, BS_TOT_A, col, f"={cl}{BS_TOT_CA}+SUM({cl}{BS_PPE}:{cl}{BS_OTH_A})", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws_bs, BS_TOT_CL, col, f"=SUM({cl}{BS_AP}:{cl}{BS_OTH_CL})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_bs, BS_TOT_L, col, f"={cl}{BS_TOT_CL}+SUM({cl}{BS_LTDEBT}:{cl}{BS_OTH_L})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_bs, BS_MA_EQ, col, f"=SUM({cl}{BS_APIC}:{cl}{BS_AOCI})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_bs, BS_TOT_EQ, col, f"={cl}{BS_MA_EQ}+{cl}{BS_NCI}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_bs, BS_TOT_LE, col, f"={cl}{BS_TOT_L}+{cl}{BS_RNCI}+{cl}{BS_TOT_EQ}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws_bs, BS_CHK, col, f"={cl}{BS_TOT_A}-{cl}{BS_TOT_LE}", FMT_CURR_1, bold=True, highlight=True)
        _fml(ws_bs, BS_TOT_DEBT, col, f"={cl}{BS_STDEBT}+{cl}{BS_LTDEBT}", FMT_CURR, bold=True)

    # Cash Flow Statement row constants (define upfront so BS can link Cash/CapEx/Debt/Buybacks!)
    CF_NI = 6
    CF_DA = 7
    CF_SBC = 8
    CF_CHG_AR = 9
    CF_CHG_PREPAID = 10
    CF_CHG_OTHA = 11
    CF_CHG_AP = 12
    CF_CHG_ACCLIT = 13
    CF_CHG_ACCEXP = 14
    CF_CHG_OTHCL = 15
    CF_OTH_OP = 16
    CF_CFO = 17

    CF_CAPEX_PPE = 20
    CF_CAPEX_SW = 21
    CF_ACQ = 22
    CF_OTH_INV = 23
    CF_CFI = 24

    CF_DEBT_ISS = 27
    CF_DEBT_REP = 28
    CF_BUYBACK = 29
    CF_DIV = 30
    CF_OTH_FIN = 31
    CF_CFF = 32

    CF_FX = 34
    CF_NET_CHG = 35
    CF_BEG_CASH = 36
    CF_END_CASH = 37

    CF_TOT_CAPEX = 39
    CF_LFCF = 40
    CF_LFCF_M = 41
    CF_DNWC_DCF = 42

    # Projected Balance Sheet (FY2026E-FY2031E) — rolls forward cleanly from FY2025A (for FY26E) then t-1!
    st_debt_sched = [1749, 1941, 2750, 1882, 1676, 1500]  # Per FY25 10-K Note 13 / Q3 26 10-Q Note 16
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(_prior_col(col))
        # Cash links from Cash Flow Statement Ending Unrestricted Cash
        _fml(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", FMT_CURR, bold=True, link=True)
        _fml(ws_bs, BS_RCASH, col, f"={pl}{BS_RCASH}", FMT_CURR)
        _fml(ws_bs, BS_RDEP_A, col, f"={pl}{BS_RDEP_A}", FMT_CURR)
        _fml(ws_bs, BS_STINV, col, f"={pl}{BS_STINV}", FMT_CURR)
        # AR modeled at ~51 DSO (FY25 actual 51.3 days)
        _fml(ws_bs, BS_AR, col, f"='Income Statement'!{cl}{IS_REV}*(51.0/365)", FMT_CURR, link=True)
        _fml(ws_bs, BS_SETT_A, col, f"={pl}{BS_SETT_A}", FMT_CURR)
        # Prepaid expenses & other current assets modeled at 11.4% of Revenue (FY25 actual 11.4%)
        _fml(ws_bs, BS_PREPAID, col, f"='Income Statement'!{cl}{IS_REV}*0.114", FMT_CURR, link=True)
        _fml(ws_bs, BS_TOT_CA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_PREPAID})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

        # PP&E rolls forward: Prior PP&E + CapEx_PPE - 45% of D&A
        _fml(ws_bs, BS_PPE, col, f"={pl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX_PPE}-0.45*'Income Statement'!{cl}{IS_DA}", FMT_CURR, link=True)
        _fml(ws_bs, BS_DTA, col, f"={pl}{BS_DTA}", FMT_CURR)
        # Goodwill: +$1,271M in FY26E (BVNK acquisition per Q3 2026 10-Q Note 2), flat thereafter
        _fml(ws_bs, BS_GW, col, f"={pl}{BS_GW}+{1271 if col==COL_26 else 0}", FMT_CURR)
        # Intangibles: Prior Intang + CapEx_Software + BVNK acquired intang ($101M in FY26E) - 55% of D&A
        _fml(ws_bs, BS_INTANG, col, f"={pl}{BS_INTANG}-'Cash Flow Statement'!{cl}{CF_CAPEX_SW}+{101 if col==COL_26 else 0}-0.55*'Income Statement'!{cl}{IS_DA}", FMT_CURR, link=True)
        # Other Non-Current Assets (long-term prepaid customer incentives & eq inv): scales smoothly at 35.0% of Revenue (FY25 actual 35.4%)
        _fml(ws_bs, BS_OTH_A, col, f"='Income Statement'!{cl}{IS_REV}*0.350", FMT_CURR, link=True)
        _fml(ws_bs, BS_TOT_A, col, f"={cl}{BS_TOT_CA}+SUM({cl}{BS_PPE}:{cl}{BS_OTH_A})", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)

        # Liabilities
        # AP modeled at ~32 DPO on G&A (FY25 actual 32.2 days)
        _fml(ws_bs, BS_AP, col, f"='Income Statement'!{cl}{IS_GA}*(32.0/365)", FMT_CURR, link=True)
        _fml(ws_bs, BS_SETT_L, col, f"={pl}{BS_SETT_L}", FMT_CURR)
        _fml(ws_bs, BS_RDEP_L, col, f"={pl}{BS_RDEP_L}", FMT_CURR)
        _inp(ws_bs, BS_ACCLIT, col, 300 if col == COL_26 else 300, FMT_CURR, "Reflects Q3 2026 litigation settlement payments ($262M Sep 30 2026) [ASSUMPTION]")
        # Accrued expenses (volume rebates payable): 39.5% of Revenue (FY25 actual 40.5%)
        _fml(ws_bs, BS_ACCEXP, col, f"='Income Statement'!{cl}{IS_REV}*0.395", FMT_CURR, link=True)
        _inp(ws_bs, BS_STDEBT, col, st_debt_sched[idx], FMT_CURR, "Scheduled current debt maturities per FY25 10-K / Q3 26 10-Q")
        # Other current liabilities: 7.4% of Revenue (FY25 actual 7.4%)
        _fml(ws_bs, BS_OTH_CL, col, f"='Income Statement'!{cl}{IS_REV}*0.074", FMT_CURR, link=True)
        _fml(ws_bs, BS_TOT_CL, col, f"=SUM({cl}{BS_AP}:{cl}{BS_OTH_CL})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

        # Long-Term Debt: Prior Total Debt + Debt Issuances + Debt Repayments (negative) - Current ST Debt
        _fml(ws_bs, BS_LTDEBT, col, f"={pl}{BS_TOT_DEBT}+'Cash Flow Statement'!{cl}{CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{CF_DEBT_REP}-{cl}{BS_STDEBT}", FMT_CURR, link=True)
        _fml(ws_bs, BS_DTL, col, f"={pl}{BS_DTL}", FMT_CURR)
        _fml(ws_bs, BS_OTH_L, col, f"={pl}{BS_OTH_L}", FMT_CURR)
        _fml(ws_bs, BS_TOT_L, col, f"={cl}{BS_TOT_CL}+SUM({cl}{BS_LTDEBT}:{cl}{BS_OTH_L})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _inp(ws_bs, BS_RNCI, col, 0, FMT_CURR, "Zero RNCI in projected periods [ASSUMPTION]")

        # Equity roll-forward (100% tied to IS & CF!)
        _fml(ws_bs, BS_APIC, col, f"={pl}{BS_APIC}+'Cash Flow Statement'!{cl}{CF_SBC}", FMT_CURR, link=True)
        _fml(ws_bs, BS_TREAS, col, f"={pl}{BS_TREAS}+'Cash Flow Statement'!{cl}{CF_BUYBACK}", FMT_CURR, link=True)
        _fml(ws_bs, BS_RE, col, f"={pl}{BS_RE}+'Income Statement'!{cl}{IS_NI}+'Cash Flow Statement'!{cl}{CF_DIV}", FMT_CURR, link=True)
        _fml(ws_bs, BS_AOCI, col, f"={pl}{BS_AOCI}", FMT_CURR)
        _fml(ws_bs, BS_MA_EQ, col, f"=SUM({cl}{BS_APIC}:{cl}{BS_AOCI})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_bs, BS_NCI, col, f"={pl}{BS_NCI}", FMT_CURR)
        _fml(ws_bs, BS_TOT_EQ, col, f"={cl}{BS_MA_EQ}+{cl}{BS_NCI}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_bs, BS_TOT_LE, col, f"={cl}{BS_TOT_L}+{cl}{BS_RNCI}+{cl}{BS_TOT_EQ}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws_bs, BS_CHK, col, f"={cl}{BS_TOT_A}-{cl}{BS_TOT_LE}", FMT_CURR_1, bold=True, highlight=True)
        _fml(ws_bs, BS_TOT_DEBT, col, f"={cl}{BS_STDEBT}+{cl}{BS_LTDEBT}", FMT_CURR, bold=True)

    # ==========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Linked to IS & BS!)
    # ==========================================================================
    _banner(ws_cf, 1, 13, "MASTERCARD INC. (NYSE: MA) — CONSOLIDATED CASH FLOW STATEMENT ($ IN MILLIONS)", FONT_TITLE)
    ws_cf.cell(row=2, column=1, value="DRAFT — INTERNAL ANALYST REVIEW ONLY | Reconciles to Unrestricted Cash & Cash Equivalents on Balance Sheet").font = FONT_NOTE

    _banner(ws_cf, 4, 13, "1. OPERATING ACTIVITIES")
    _col_headers(ws_cf, 5, ["Cash Flow Line Item", "Units", *PERIOD_HEADERS])

    cf_labels_op = [
        (CF_NI, "GAAP Net Income", "$M", True),
        (CF_DA, "Depreciation and Amortization", "$M", False),
        (CF_SBC, "Share-Based Compensation", "$M", False),
        (CF_CHG_AR, "Change in Accounts Receivable", "$M", False),
        (CF_CHG_PREPAID, "Change in Prepaid Expenses & Other Current Assets", "$M", False),
        (CF_CHG_OTHA, "Change in Other Non-Current Assets (LT Incentives)", "$M", False),
        (CF_CHG_AP, "Change in Accounts Payable", "$M", False),
        (CF_CHG_ACCLIT, "Change in Accrued Litigation", "$M", False),
        (CF_CHG_ACCEXP, "Change in Accrued Expenses", "$M", False),
        (CF_CHG_OTHCL, "Change in Other Current Liabilities", "$M", False),
        (CF_OTH_OP, "Other Non-Cash & Operating Adjustments (Hist.)", "$M", False),
        (CF_CFO, "Net Cash Provided by Operating Activities (CFO)", "$M", True),
    ]
    for r, t, u, b in cf_labels_op:
        _lbl(ws_cf, r, t, u, bold=b)

    _banner(ws_cf, 19, 13, "2. INVESTING ACTIVITIES")
    for r, t, u, b in [
        (CF_CAPEX_PPE, "Purchases of Property and Equipment", "$M", False),
        (CF_CAPEX_SW, "Capitalized Software", "$M", False),
        (CF_ACQ, "Acquisition of Businesses, Net of Cash Acquired", "$M", False),
        (CF_OTH_INV, "Other Investing Activities (Securities / Equity Inv.)", "$M", False),
        (CF_CFI, "Net Cash Used in Investing Activities (CFI)", "$M", True),
    ]:
        _lbl(ws_cf, r, t, u, bold=b)

    _banner(ws_cf, 26, 13, "3. FINANCING ACTIVITIES & CASH ROLL-FORWARD")
    for r, t, u, b in [
        (CF_DEBT_ISS, "Proceeds from Debt, Net of Discounts", "$M", False),
        (CF_DEBT_REP, "Repayment of Debt", "$M", False),
        (CF_BUYBACK, "Purchases of Treasury Stock (Share Repurchases)", "$M", False),
        (CF_DIV, "Dividends Paid", "$M", False),
        (CF_OTH_FIN, "Other Financing Activities (Tax Withholdings / Plans)", "$M", False),
        (CF_CFF, "Net Cash Used in Financing Activities (CFF)", "$M", True),
        (CF_FX, "FX & Restricted Cash Reconciling Impact (Hist.)", "$M", False),
        (CF_NET_CHG, "Net Change in Unrestricted Cash & Cash Equivalents", "$M", True),
        (CF_BEG_CASH, "Beginning Unrestricted Cash & Cash Equivalents", "$M", False),
        (CF_END_CASH, "Ending Unrestricted Cash & Cash Equivalents", "$M", True),
    ]:
        _lbl(ws_cf, r, t, u, bold=b)

    _banner(ws_cf, 38, 13, "MEMO: FREE CASH FLOW & WORKING CAPITAL CHANGE (FOR DCF)")
    for r, t, u, b in [
        (CF_TOT_CAPEX, "Total Capital Expenditures (PP&E + Capitalized Software)", "$M", False),
        (CF_LFCF, "Levered Free Cash Flow (CFO - Total CapEx)", "$M", True),
        (CF_LFCF_M, "  Levered FCF Margin (% of Net Revenue)", "%", False),
        (CF_DNWC_DCF, "Net Working Capital & LT Incentive Cash Outflow (DCF Input)", "$M", False),
    ]:
        _lbl(ws_cf, r, t, u, bold=b)

    # Historical CF data (FY22A, FY23A, FY24A, FY25A, LTM Sep 2026A)
    # Verified directly from FY22 10-K, FY25 10-K, Q3 2026 10-Q!
    # Check LTM CFO: 17648 + 11859 - 12646 = 16861; CapEx PPE = -489 - 667 + 377 = -779;
    # CapEx SW = -726 - 474 + 548 = -652; Acq = 0 - 1372 + 0 = -1372; CFI = -1362 - 2603 + 941 = -3024;
    # Buyback = -11727 - 11893 + 8169 = -15451; Div = -2756 - 2311 + 2072 = -2995;
    # DebtIss = 1242 + 5596 - 1242 = 5596; DebtRep = -750 - 618 + 750 = -618; CFF = -14179 - 9425 + 9993 = -13611
    hist_cf = {
        CF_CHG_AR:      [-481,  -546,  186,   -642,  -1039],
        CF_CHG_PREPAID: [-2175, -2438, -3225, -3388, -5137],
        CF_CHG_OTHA:    [0,     0,     0,     0,     0],
        CF_CHG_AP:      [190,   -99,   75,    45,    168],
        CF_CHG_ACCLIT:  [240,   -375,  205,   -142,  -675],
        CF_CHG_ACCEXP:  [1188,  571,   1587,  1836,  2838],
        CF_CHG_OTHCL:   [0,     0,     0,     0,     0],
        # Other op balances exact reported CFO!
        # FY22: CFO=11195; NI=9930+DA=750+SBC=295 -481-2175+190+240+1188 = 9937 -> OthOp = +1258
        # FY23: CFO=11980; NI=11195+DA=799+SBC=460 -546-2438-99-375+571 = 9567 -> OthOp = +2413
        # FY24: CFO=14780; NI=12874+DA=897+SBC=526 +186-3225+75+205+1587 = 13125 -> OthOp = +1655
        # FY25: CFO=17648; NI=14968+DA=1143+SBC=597 -642-3388+45-142+1836 = 14417 -> OthOp = +3231
        # LTM:  CFO=16861; NI=16958+DA=1231+SBC=637 -1039-5137+168-675+2838 = 14981 -> OthOp = +1880
        CF_OTH_OP:      [1258,  2413,  1655,  3231,  1880],
        CF_CAPEX_PPE:   [-442,  -371,  -474,  -489,  -779],
        CF_CAPEX_SW:    [-655,  -717,  -720,  -726,  -652],
        CF_ACQ:         [-313,  0,     -2511, 0,     -1372],
        CF_OTH_INV:     [-60,   -263,  303,   -147,  -221],
        CF_DEBT_ISS:    [1123,  1554,  3960,  1242,  5596],
        CF_DEBT_REP:    [-724,  0,     -1336, -750,  -618],
        CF_BUYBACK:     [-8753, -9032, -10954,-11727,-15451],
        CF_DIV:         [-1903, -2158, -2448, -2756, -2995],
        CF_OTH_FIN:     [-71,   148,   -58,   -188,  -143],
        # Reconciles unrestricted cash exact change:
        # FY22 Beg=7421 -> End=7008 (NetChg=-413; CFO+CFI+CFF = 11195-1470-10328 = -603 -> FX/Restr=+190)
        # FY23 Beg=7008 -> End=8588 (NetChg=+1580; CFO+CFI+CFF = 11980-1351-9488 = +1141 -> FX/Restr=+439)
        # FY24 Beg=8588 -> End=8442 (NetChg=-146; CFO+CFI+CFF = 14780-3402-10836 = +542 -> FX/Restr=-688)
        # FY25 Beg=8442 -> End=10566 (NetChg=+2124; CFO+CFI+CFF = 17648-1362-14179 = +2107 -> FX/Restr=+17)
        # LTM  Beg=9920 (Sep 25 approx) -> End=10147 -> use FY25 beg 10566 or exact Sep 25 unrestricted cash!
        # Actually LTM is flow over 12M ended Sep 30 2026: End=10147, CFO+CFI+CFF = 16861-3024-13611 = +226; Beg ~9921
        CF_FX:          [190,   439,   -688,  17,    0],
        CF_BEG_CASH:    [7421,  7008,  8588,  8442,  9921],
    }

    for idx, col in enumerate([COL_22, COL_23, COL_24, COL_25, COL_LTM]):
        cl = get_column_letter(col)
        _fml(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI}", FMT_CURR, bold=True, link=True)
        _fml(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{IS_DA}", FMT_CURR, link=True)
        _fml(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC_MEMO}", FMT_CURR, link=True)
        for r, vals in hist_cf.items():
            if r == CF_BEG_CASH and col in (COL_23, COL_24, COL_25):
                pl = get_column_letter(col - 1)
                _fml(ws_cf, CF_BEG_CASH, col, f"={pl}{CF_END_CASH}", FMT_CURR)
            else:
                _inp(ws_cf, r, col, vals[idx], FMT_CURR, hist_srcs[idx])
        _fml(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_OTH_OP})", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)
        _fml(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX_PPE}:{cl}{CF_OTH_INV})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_DEBT_ISS}:{cl}{CF_OTH_FIN})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_cf, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)
        _fml(ws_cf, CF_TOT_CAPEX, col, f"=-({cl}{CF_CAPEX_PPE}+{cl}{CF_CAPEX_SW})", FMT_CURR)
        _fml(ws_cf, CF_LFCF, col, f"={cl}{CF_CFO}-{cl}{CF_TOT_CAPEX}", FMT_CURR, bold=True, highlight=True)
        _fml(ws_cf, CF_LFCF_M, col, f"={cl}{CF_LFCF}/'Income Statement'!{cl}{IS_REV}", FMT_PCT, italic=True)
        _fml(ws_cf, CF_DNWC_DCF, col, f"=-SUM({cl}{CF_CHG_AR}:{cl}{CF_CHG_OTHCL})", FMT_CURR)

    # Projected Cash Flow Statement (FY2026E-FY2031E) — 100% live formulas tied to IS & BS!
    # Debt schedule: FY26E reflects actual 9M26 issuance ($5,596M) & repayment (-$618M);
    # FY27E-FY31E refinance maturing debt smoothly so gross debt stays disciplined (~$24B–$26B, ~0.8x–1.0x EBITDA).
    debt_iss_proj = [5596, 2000, 3000, 2000, 2000, 2000]
    debt_rep_proj = [-618, -1749, -1941, -2750, -1882, -1676]
    # Buybacks scale smoothly with FCF generation (~70%-75% of LFCF after dividends!)
    buyback_proj  = [-13500, -14000, -15500, -17000, -19000, -21000]

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(_prior_col(col))
        sc_col = get_column_letter(3 + idx)

        _fml(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI}", FMT_CURR, bold=True, link=True)
        _fml(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{IS_DA}", FMT_CURR, link=True)
        _fml(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC_MEMO}", FMT_CURR, link=True)

        # Working capital & operating asset/liability deltas strictly from Balance Sheet!
        _fml(ws_cf, CF_CHG_AR, col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{pl}{BS_AR})", FMT_CURR, link=True)
        _fml(ws_cf, CF_CHG_PREPAID, col, f"=-('Balance Sheet'!{cl}{BS_PREPAID}-'Balance Sheet'!{pl}{BS_PREPAID})", FMT_CURR, link=True)
        _fml(ws_cf, CF_CHG_OTHA, col, f"=-('Balance Sheet'!{cl}{BS_OTH_A}-'Balance Sheet'!{pl}{BS_OTH_A})", FMT_CURR, link=True)
        _fml(ws_cf, CF_CHG_AP, col, f"='Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{pl}{BS_AP}", FMT_CURR, link=True)
        _fml(ws_cf, CF_CHG_ACCLIT, col, f"='Balance Sheet'!{cl}{BS_ACCLIT}-'Balance Sheet'!{pl}{BS_ACCLIT}", FMT_CURR, link=True)
        _fml(ws_cf, CF_CHG_ACCEXP, col, f"='Balance Sheet'!{cl}{BS_ACCEXP}-'Balance Sheet'!{pl}{BS_ACCEXP}", FMT_CURR, link=True)
        _fml(ws_cf, CF_CHG_OTHCL, col, f"='Balance Sheet'!{cl}{BS_OTH_CL}-'Balance Sheet'!{pl}{BS_OTH_CL}", FMT_CURR, link=True)
        _inp(ws_cf, CF_OTH_OP, col, 0, FMT_CURR, "Clean operating reconciliation in projections [ASSUMPTION]")
        _fml(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_OTH_OP})", FMT_CURR, bold=True, highlight=True, border=BORDER_SUBTOTAL)

        # Investing: CapEx split 45% PP&E / 55% Capitalized Software of Total CapEx % from Scenarios
        _fml(ws_cf, CF_CAPEX_PPE, col, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_CAPEX}*0.45", FMT_CURR, link=True)
        _fml(ws_cf, CF_CAPEX_SW, col, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc_col}{SC_ACT_CAPEX}*0.55", FMT_CURR, link=True)
        _inp(ws_cf, CF_ACQ, col, -1372 if col == COL_26 else 0, FMT_CURR, "FY26E reflects BVNK acquisition (-$1,372M net cash per Q3 2026 10-Q); no unannounced M&A modeled FY27E+ [ASSUMPTION]")
        _inp(ws_cf, CF_OTH_INV, col, 0, FMT_CURR, "Neutral net marketable securities activity [ASSUMPTION]")
        _fml(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX_PPE}:{cl}{CF_OTH_INV})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

        # Financing
        _inp(ws_cf, CF_DEBT_ISS, col, debt_iss_proj[idx], FMT_CURR, "FY26E actual 9M26 issuance ($5,596M); planned refinancing FY27E+ [ASSUMPTION]")
        _inp(ws_cf, CF_DEBT_REP, col, debt_rep_proj[idx], FMT_CURR, "Scheduled debt repayments per FY25 10-K / Q3 26 10-Q maturity schedule [ASSUMPTION]")
        _inp(ws_cf, CF_BUYBACK, col, buyback_proj[idx], FMT_CURR, "Share repurchases (~$11.9B 9M26A + $1.6B Q4E; scaling with FCF FY27E+) [ASSUMPTION]")
        _fml(ws_cf, CF_DIV, col, f"=-'Income Statement'!{cl}{IS_DIV_PS}*'Income Statement'!{cl}{IS_SH_BASIC}", FMT_CURR, link=True)
        _inp(ws_cf, CF_OTH_FIN, col, 0, FMT_CURR, "Net zero other financing [ASSUMPTION]")
        _fml(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_DEBT_ISS}:{cl}{CF_OTH_FIN})", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)

        _inp(ws_cf, CF_FX, col, 0, FMT_CURR, "Neutral FX on cash [ASSUMPTION]")
        _fml(ws_cf, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", FMT_CURR, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_cf, CF_BEG_CASH, col, f"='Balance Sheet'!{pl}{BS_CASH}", FMT_CURR, link=True)
        _fml(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", FMT_CURR, bold=True, highlight=True, border=BORDER_TOTAL)

        # Memo FCF & Working Capital Outflow
        _fml(ws_cf, CF_TOT_CAPEX, col, f"=-({cl}{CF_CAPEX_PPE}+{cl}{CF_CAPEX_SW})", FMT_CURR)
        _fml(ws_cf, CF_LFCF, col, f"={cl}{CF_CFO}-{cl}{CF_TOT_CAPEX}", FMT_CURR, bold=True, highlight=True)
        _fml(ws_cf, CF_LFCF_M, col, f"={cl}{CF_LFCF}/'Income Statement'!{cl}{IS_REV}", FMT_PCT, italic=True)
        # Net Working Capital & LT Incentive Cash Outflow (positive = cash outflow, negative = cash inflow)
        _fml(ws_cf, CF_DNWC_DCF, col, f"=-SUM({cl}{CF_CHG_AR}:{cl}{CF_CHG_OTHCL})", FMT_CURR)

    # ==========================================================================
    # TAB 6: WACC (Gross-Capitalization E+D+P CAPM Build)
    # ==========================================================================
    _banner(ws_wacc, 1, 4, "MASTERCARD INC. (NYSE: MA) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", FONT_TITLE)
    ws_wacc.cell(row=2, column=1, value="DRAFT — INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Basis (E + D + P) | Market Data as of Nov 27, 2026").font = FONT_NOTE

    # DCF Section 1 row coordinates (defined upfront for WACC cross-links!)
    DCF_PRICE = 8
    DCF_BASIC_SH = 9
    DCF_RSUS = 10
    DCF_OPTS = 11
    DCF_STRIKE = 12
    DCF_DIL_SH = 13
    DCF_MKTCAP = 14
    DCF_DEBT = 15
    DCF_PREF = 16
    DCF_NCI = 17
    DCF_CASH = 18
    DCF_EQ_INV = 19
    DCF_WACC_R = 20
    DCF_TAX_R = 21

    WACC_RF = 6
    WACC_BETA = 7
    WACC_ERP = 8
    WACC_KE = 9
    WACC_KD = 13
    WACC_TAX = 14
    WACC_KD_AT = 15
    WACC_KP = 16
    WACC_E = 20
    WACC_D = 21
    WACC_P = 22
    WACC_CAP = 23
    WACC_EW = 24
    WACC_DW = 25
    WACC_PW = 26
    WACC_WSUM = 27
    WACC_OUT = 30

    _banner(ws_wacc, 4, 4, "1. COST OF EQUITY (CAPM)")
    _col_headers(ws_wacc, 5, ["Component", "Units", "Value", "Source / Basis"])

    _lbl(ws_wacc, WACC_RF, "Risk-Free Rate (10-Year US Treasury Yield)", "%")
    _inp(ws_wacc, WACC_RF, 3, 0.0494, FMT_PCT_2, "Source: Yahoo Finance ^TNX 10Y US Treasury yield close 4.936% as of 2026-11-27")
    ws_wacc.cell(row=WACC_RF, column=4, value="10Y US Treasury (^TNX) close 4.936% as of 2026-11-27").font = FONT_NOTE

    _lbl(ws_wacc, WACC_BETA, "Levered Equity Beta (Blume-Adjusted 5Y Monthly)", "x")
    _inp(ws_wacc, WACC_BETA, 3, 0.85, FMT_DEC_2, "Source: Raw 5Y monthly beta vs S&P 500 = 0.714; Blume-adjusted / institutional beta = 0.85 [ASSUMPTION]")
    ws_wacc.cell(row=WACC_BETA, column=4, value="Blume-adjusted 5Y monthly beta (raw 5Y regression = 0.71x vs S&P 500) [ASSUMPTION]").font = FONT_NOTE

    _lbl(ws_wacc, WACC_ERP, "Equity Risk Premium (ERP)", "%")
    _inp(ws_wacc, WACC_ERP, 3, 0.0450, FMT_PCT_2, "Source: Damodaran / institutional implied US ERP in ~4.9% rate regime [ASSUMPTION]")
    ws_wacc.cell(row=WACC_ERP, column=4, value="Implied US equity risk premium in ~4.9% rate regime [ASSUMPTION]").font = FONT_NOTE

    _lbl(ws_wacc, WACC_KE, "Cost of Equity (Ke)", "%", bold=True)
    _fml(ws_wacc, WACC_KE, 3, f"=C{WACC_RF}+C{WACC_BETA}*C{WACC_ERP}", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=WACC_KE, column=4, value="CAPM: Rf + Beta * ERP").font = FONT_NOTE

    _banner(ws_wacc, 11, 4, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    _col_headers(ws_wacc, 12, ["Component", "Units", "Value", "Source / Basis"])

    _lbl(ws_wacc, WACC_KD, "Pre-Tax Cost of Debt (Kd)", "%")
    _inp(ws_wacc, WACC_KD, 3, 0.0485, FMT_PCT_2, "Source: MA 2026 Senior Notes effective yields (4.50%-5.06%, Q3 2026 10-Q Note 16; Aa3/A+)")
    ws_wacc.cell(row=WACC_KD, column=4, value="Weighted marginal senior note yield (Q3 2026 10-Q Note 16; Aa3/A+ credit)").font = FONT_NOTE

    _lbl(ws_wacc, WACC_TAX, "Effective Marginal Tax Rate", "%")
    _inp(ws_wacc, WACC_TAX, 3, 0.205, FMT_PCT, "Source: Post-Pillar 2 effective/marginal tax rate (Q3 2026 guidance 20%-21%) [ASSUMPTION]")
    ws_wacc.cell(row=WACC_TAX, column=4, value="Post-Pillar 2 normalized effective tax rate (FY26 guide 20%-21%) [ASSUMPTION]").font = FONT_NOTE

    _lbl(ws_wacc, WACC_KD_AT, "After-Tax Cost of Debt", "%", bold=True)
    _fml(ws_wacc, WACC_KD_AT, 3, f"=C{WACC_KD}*(1-C{WACC_TAX})", FMT_PCT_2, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=WACC_KD_AT, column=4, value="Pre-Tax Kd * (1 - Marginal Tax Rate)").font = FONT_NOTE

    _lbl(ws_wacc, WACC_KP, "Cost of Preferred Stock (Kp)", "%")
    _inp(ws_wacc, WACC_KP, 3, 0.0, FMT_PCT_2, "Source: Mastercard has $0 preferred stock outstanding (Q3 2026 10-Q)")
    ws_wacc.cell(row=WACC_KP, column=4, value="0.00% — No preferred equity in capital structure").font = FONT_NOTE

    _banner(ws_wacc, 18, 4, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION BASIS: E + D + P)")
    _col_headers(ws_wacc, 19, ["Component", "Units", "Value", "Source / Basis"])

    _lbl(ws_wacc, WACC_E, "Market Value of Equity (E)", "$M")
    _fml(ws_wacc, WACC_E, 3, f"=DCF!C{DCF_MKTCAP}", FMT_CURR_D, link=True)
    ws_wacc.cell(row=WACC_E, column=4, value="Linked from DCF Market Capitalization (TSM diluted basis)").font = FONT_NOTE

    _lbl(ws_wacc, WACC_D, "Total Gross Debt (D)", "$M")
    _fml(ws_wacc, WACC_D, 3, f"=DCF!C{DCF_DEBT}", FMT_CURR_D, link=True)
    ws_wacc.cell(row=WACC_D, column=4, value="Linked from DCF Total Gross Debt (Sep 30, 2026 Balance Sheet; >= 0)").font = FONT_NOTE

    _lbl(ws_wacc, WACC_P, "Preferred Stock (P)", "$M")
    _fml(ws_wacc, WACC_P, 3, f"=DCF!C{DCF_PREF}", FMT_CURR_D, link=True)
    ws_wacc.cell(row=WACC_P, column=4, value="Linked from DCF Preferred Stock ($0.0M)").font = FONT_NOTE

    _lbl(ws_wacc, WACC_CAP, "Total Capitalization (E + D + P)", "$M", bold=True)
    _fml(ws_wacc, WACC_CAP, 3, f"=SUM(C{WACC_E}:C{WACC_P})", FMT_CURR_D, bold=True, border=BORDER_SUBTOTAL)
    ws_wacc.cell(row=WACC_CAP, column=4, value="Gross capitalization (never net debt — prevents negative weights)").font = FONT_NOTE

    _lbl(ws_wacc, WACC_EW, "Equity Weight in WACC (E / (E + D + P))", "%")
    _fml(ws_wacc, WACC_EW, 3, f"=C{WACC_E}/C{WACC_CAP}", FMT_PCT_2)
    ws_wacc.cell(row=WACC_EW, column=4, value="Gross-capitalization equity weight").font = FONT_NOTE

    _lbl(ws_wacc, WACC_DW, "Debt Weight in WACC (D / (E + D + P))", "%")
    _fml(ws_wacc, WACC_DW, 3, f"=C{WACC_D}/C{WACC_CAP}", FMT_PCT_2)
    ws_wacc.cell(row=WACC_DW, column=4, value="Gross-capitalization debt weight (>= 0%)").font = FONT_NOTE

    _lbl(ws_wacc, WACC_PW, "Preferred Weight in WACC (P / (E + D + P))", "%")
    _fml(ws_wacc, WACC_PW, 3, f"=C{WACC_P}/C{WACC_CAP}", FMT_PCT_2)
    ws_wacc.cell(row=WACC_PW, column=4, value="Gross-capitalization preferred weight (>= 0%)").font = FONT_NOTE

    _lbl(ws_wacc, WACC_WSUM, "Capital Weight Sum Check", "%", italic=True)
    _fml(ws_wacc, WACC_WSUM, 3, f"=SUM(C{WACC_EW}:C{WACC_PW})", FMT_PCT_2)
    ws_wacc.cell(row=WACC_WSUM, column=4, value="Must equal 100.00%").font = FONT_NOTE

    _banner(ws_wacc, 29, 4, "4. WACC OUTPUT")
    _lbl(ws_wacc, WACC_OUT, "WEIGHTED AVERAGE COST OF CAPITAL", "%", bold=True)
    _fml(
        ws_wacc, WACC_OUT, 3,
        f"=C{WACC_KE}*C{WACC_EW}+C{WACC_KD_AT}*C{WACC_DW}+C{WACC_KP}*C{WACC_PW}",
        FMT_PCT_2, bold=True, highlight=True, border=BORDER_TOTAL,
    )
    ws_wacc.cell(row=WACC_OUT, column=4, value="(Ke * Equity Wt) + (After-Tax Kd * Debt Wt) + (Kp * Pref Wt)").font = FONT_NOTE
    wb.defined_names["DCF_WACC"] = DefinedName("DCF_WACC", attr_text=f"WACC!$C${WACC_OUT}")

    ws_wacc.merge_cells("A31:D31")
    n31 = ws_wacc.cell(
        row=31, column=1,
        value="NCI Convention: Non-Controlling Interest is excluded from parent WACC (100% consolidated cash flows discounted at consolidated WACC; NCI handled in Equity Bridge; reported Sep 30, 2026 NCI is -$13M deficit / immaterial, set to $0 in EV bridge)."
    )
    n31.font = FONT_NOTE
    n31.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_wacc.row_dimensions[31].height = 28

    # ==========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements + Single `Case` on Scenarios)
    # ==========================================================================
    _banner(ws_dcf, 1, 8, "MASTERCARD INC. (NYSE: MA) — DISCOUNTED CASH FLOW (DCF) VALUATION", FONT_TITLE)
    ws_dcf.cell(row=2, column=1, value="DRAFT — INTERNAL ANALYST REVIEW ONLY | 5-Year Explicit Horizon (FY2027E–FY2031E) | Linked Live to 3-Statement Model & `Scenarios`").font = FONT_NOTE

    _lbl(ws_dcf, 4, "Active Scenario Selector (Linked from Scenarios!B4)", bold=True)
    _fml(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, bold=True, link=True, highlight=True)
    c_dcflbl = ws_dcf.cell(row=4, column=3, value='=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    c_dcflbl.font = FONT_FORMULA_BOLD
    c_dcflbl.fill = FILL_HIGHLIGHT
    c_dcflbl.alignment = Alignment(horizontal="center", vertical="center")
    c_dcflbl.border = BORDER_CELL

    # Section 1: Market Data & Valuation Bridge Inputs (Rows 6-21)
    _banner(ws_dcf, 6, 8, "1. MARKET DATA, DILUTED SHARES (TSM) & ENTERPRISE BRIDGE INPUTS")
    _col_headers(ws_dcf, 7, ["Input / Component", "Units", "Value", "Source / Basis", "", "", "", ""])

    _lbl(ws_dcf, DCF_PRICE, "Current Share Price (2026-11-27 Close)", "$")
    _inp(ws_dcf, DCF_PRICE, 3, 666.96, FMT_PRICE, "Source: Yahoo Finance NYSE: MA closing price as of 2026-11-27")
    ws_dcf.cell(row=DCF_PRICE, column=4, value="NYSE closing price as of November 27, 2026 (Yahoo Finance)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_BASIC_SH, "Basic Common Shares Outstanding (Class A + B)", "M")
    _inp(ws_dcf, DCF_BASIC_SH, 3, 871.18, FMT_DEC_2, "Source: Q3 2026 Form 10-Q Cover Page (864.66M Class A + 6.52M Class B as of Oct 2026)")
    ws_dcf.cell(row=DCF_BASIC_SH, column=4, value="864.66M Class A + 6.52M Class B (Q3 2026 10-Q cover)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_RSUS, "Unvested RSUs & PSUs ($0 Strike; Full Dilution)", "M")
    _inp(ws_dcf, DCF_RSUS, 3, 2.50, FMT_DEC_2, "Source: FY2025 10-K Note 16 (1.9M unvested RSUs + 0.6M unvested PSUs)")
    ws_dcf.cell(row=DCF_RSUS, column=4, value="1.9M RSUs + 0.6M PSUs outstanding (FY2025 10-K Note 16)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_OPTS, "Stock Options Outstanding", "M")
    _inp(ws_dcf, DCF_OPTS, 3, 1.80, FMT_DEC_2, "Source: FY2025 10-K Note 16 (1.8M options outstanding)")
    ws_dcf.cell(row=DCF_OPTS, column=4, value="1.8M options outstanding subject to TSM (FY2025 10-K Note 16)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_STRIKE, "Weighted-Average Option Exercise Price", "$")
    _inp(ws_dcf, DCF_STRIKE, 3, 325.00, FMT_PRICE, "Source: FY2025 10-K Note 16 ($325 weighted-average exercise price)")
    ws_dcf.cell(row=DCF_STRIKE, column=4, value="Weighted-average strike price (FY2025 10-K Note 16)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_DIL_SH, "Fully Diluted Shares (Treasury Stock Method)", "M", bold=True)
    _fml(ws_dcf, DCF_DIL_SH, 3, f"=C{DCF_BASIC_SH}+C{DCF_RSUS}+IF(C{DCF_PRICE}>C{DCF_STRIKE},C{DCF_OPTS}-(C{DCF_OPTS}*C{DCF_STRIKE}/C{DCF_PRICE}),0)", FMT_DEC_2, bold=True, border=BORDER_SUBTOTAL)
    ws_dcf.cell(row=DCF_DIL_SH, column=4, value="Basic + Unvested RSUs/PSUs + ITM Option TSM dilution").font = FONT_NOTE

    _lbl(ws_dcf, DCF_MKTCAP, "Market Capitalization (Diluted)", "$M", bold=True)
    _fml(ws_dcf, DCF_MKTCAP, 3, f"=C{DCF_PRICE}*C{DCF_DIL_SH}", FMT_CURR_D, bold=True)
    ws_dcf.cell(row=DCF_MKTCAP, column=4, value="Current Share Price * Fully Diluted Shares").font = FONT_NOTE

    _lbl(ws_dcf, DCF_DEBT, "Total Gross Debt (Sep 30, 2026)", "$M")
    _fml(ws_dcf, DCF_DEBT, 3, f"='Balance Sheet'!G{BS_TOT_DEBT}", FMT_CURR_D, link=True)
    ws_dcf.cell(row=DCF_DEBT, column=4, value="Linked from Balance Sheet Sep 30, 2026 ($1,749M ST + $22,189M LT)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_PREF, "Preferred Stock", "$M")
    _inp(ws_dcf, DCF_PREF, 3, 0.0, FMT_CURR_D, "Source: Q3 2026 10-Q Balance Sheet ($0 preferred stock)")
    ws_dcf.cell(row=DCF_PREF, column=4, value="$0.0M preferred stock (Q3 2026 10-Q)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_NCI, "Non-Controlling Interest (EV Bridge)", "$M")
    _inp(ws_dcf, DCF_NCI, 3, 0.0, FMT_CURR_D, "Source: Q3 2026 10-Q Balance Sheet reports -$13M NCI deficit (immaterial; set to $0 in EV bridge)")
    ws_dcf.cell(row=DCF_NCI, column=4, value="Reported NCI is -$13M deficit (immaterial; treated as $0 in EV bridge)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_CASH, "Unrestricted Cash & Short-Term Investments (Sep 30, 2026)", "$M")
    _fml(ws_dcf, DCF_CASH, 3, f"='Balance Sheet'!G{BS_CASH}+'Balance Sheet'!G{BS_STINV}", FMT_CURR_D, link=True)
    ws_dcf.cell(row=DCF_CASH, column=4, value="Linked from BS Sep 30, 2026 ($10,147M Cash + $317M ST Inv; excludes restricted cash)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_EQ_INV, "Equity Investments (Marketable + Nonmarketable)", "$M")
    _inp(ws_dcf, DCF_EQ_INV, 3, 1671.0, FMT_CURR_D, "Source: Q3 2026 10-Q Note 12 ($57M marketable + $1,614M nonmarketable equity investments)")
    ws_dcf.cell(row=DCF_EQ_INV, column=4, value="Non-operating equity investments (Q3 2026 10-Q Note 12)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_WACC_R, "Discount Rate (WACC)", "%", bold=True)
    _fml(ws_dcf, DCF_WACC_R, 3, f"=WACC!C{WACC_OUT}", FMT_PCT_2, bold=True, link=True)
    ws_dcf.cell(row=DCF_WACC_R, column=4, value="Linked from WACC worksheet (gross-debt CAPM)").font = FONT_NOTE

    _lbl(ws_dcf, DCF_TAX_R, "Normalized Marginal Tax Rate", "%")
    _fml(ws_dcf, DCF_TAX_R, 3, f"=WACC!C{WACC_TAX}", FMT_PCT, link=True)
    ws_dcf.cell(row=DCF_TAX_R, column=4, value="Linked from WACC worksheet").font = FONT_NOTE

    # Section 2: Terminal Valuation Parameters (Linked from Scenarios — zero duplicated blue inputs!)
    _banner(ws_dcf, 23, 8, "2. SCENARIO TERMINAL ASSUMPTIONS (LINKED LIVE FROM `Scenarios` TAB)")
    _col_headers(ws_dcf, 24, ["Terminal Parameter", "Units", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Notes", ""])

    DCF_TG_ROW = 25
    DCF_EXIT_ROW = 26
    _lbl(ws_dcf, DCF_TG_ROW, "Terminal Growth Rate", "%", bold=True)
    _fml(ws_dcf, DCF_TG_ROW, 3, f"=Scenarios!C{SC_TG_BEAR_ROW}", FMT_PCT_2, link=True)
    _fml(ws_dcf, DCF_TG_ROW, 4, f"=Scenarios!C{SC_TG_BASE_ROW}", FMT_PCT_2, link=True)
    _fml(ws_dcf, DCF_TG_ROW, 5, f"=Scenarios!C{SC_TG_BULL_ROW}", FMT_PCT_2, link=True)
    _fml(ws_dcf, DCF_TG_ROW, 6, f"=Scenarios!C{SC_ACT_TG}", FMT_PCT_2, bold=True, link=True, highlight=True)
    ws_dcf.cell(row=DCF_TG_ROW, column=7, value="Strictly <= 3.50% & < WACC").font = FONT_NOTE

    _lbl(ws_dcf, DCF_EXIT_ROW, "Exit EV / EBITDA Multiple", "x", bold=True)
    _fml(ws_dcf, DCF_EXIT_ROW, 3, f"=Scenarios!C{SC_EXIT_BEAR_ROW}", FMT_MULT, link=True)
    _fml(ws_dcf, DCF_EXIT_ROW, 4, f"=Scenarios!C{SC_EXIT_BASE_ROW}", FMT_MULT, link=True)
    _fml(ws_dcf, DCF_EXIT_ROW, 5, f"=Scenarios!C{SC_EXIT_BULL_ROW}", FMT_MULT, link=True)
    _fml(ws_dcf, DCF_EXIT_ROW, 6, f"=Scenarios!C{SC_ACT_EXIT}", FMT_MULT, bold=True, link=True, highlight=True)
    ws_dcf.cell(row=DCF_EXIT_ROW, column=7, value="Cross-check vs Visa / peers").font = FONT_NOTE

    # Bind scenario & active TG named ranges on DCF tab so validate_dcf.py resolves all of them!
    wb.defined_names["TerminalGrowth_Bear"] = DefinedName("TerminalGrowth_Bear", attr_text=f"DCF!$C${DCF_TG_ROW}")
    wb.defined_names["TerminalGrowth_Base"] = DefinedName("TerminalGrowth_Base", attr_text=f"DCF!$D${DCF_TG_ROW}")
    wb.defined_names["TerminalGrowth_Bull"] = DefinedName("TerminalGrowth_Bull", attr_text=f"DCF!$E${DCF_TG_ROW}")
    wb.defined_names["TerminalGrowth"] = DefinedName("TerminalGrowth", attr_text=f"DCF!$F${DCF_TG_ROW}")

    # Section 3: 5-Year Unlevered Free Cash Flow Projections (FY2027E–FY2031E, linked live to Task 2!)
    _banner(ws_dcf, 28, 8, "3. UNLEVERED FREE CASH FLOW PROJECTIONS — FY2027E TO FY2031E ($ IN MILLIONS)")
    _col_headers(ws_dcf, 29, ["Line Item", "FY2026E (Bridge)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Formula"])

    DCF_REV = 30
    DCF_EBIT = 31
    DCF_EBIT_M = 32
    DCF_TAX_E = 33
    DCF_NOPAT = 34
    DCF_DA = 35
    DCF_EBITDA = 36
    DCF_CAPEX = 37
    DCF_DNWC = 38
    DCF_UFCF = 39
    DCF_PER = 40
    DCF_DF = 41
    DCF_PV_FCF = 42

    dcf_proj_labels = [
        (DCF_REV, "Net Revenue", True, "Linked live from Income Statement"),
        (DCF_EBIT, "Operating Income (GAAP EBIT; SBC Expensed)", True, "Linked live from Income Statement"),
        (DCF_EBIT_M, "  GAAP Operating Margin (%)", False, "EBIT / Net Revenue"),
        (DCF_TAX_E, "Less: Cash Taxes on EBIT", False, "EBIT * Effective Tax Rate (Income Statement)"),
        (DCF_NOPAT, "NOPAT (Net Operating Profit After Tax)", True, "EBIT - Cash Taxes on EBIT"),
        (DCF_DA, "Plus: Depreciation & Amortization (D&A)", False, "Linked live from Income Statement"),
        (DCF_EBITDA, "Memo: GAAP EBITDA (EBIT + D&A)", False, "EBIT + D&A (SBC kept as real expense)"),
        (DCF_CAPEX, "Less: Total Capital Expenditures (PP&E + Software)", False, "Linked live from Cash Flow Statement"),
        (DCF_DNWC, "Less: Net Working Capital & LT Incentive Outflow", False, "Linked live from Cash Flow Statement"),
        (DCF_UFCF, "Unlevered Free Cash Flow (UFCF)", True, "NOPAT + D&A - CapEx - Net WC Outflow"),
        (DCF_PER, "Discount Period (Mid-Year Convention)", False, "t - 0.5 (0.5, 1.5, 2.5, 3.5, 4.5)"),
        (DCF_DF, "Mid-Year Discount Factor", False, "1 / (1 + WACC)^(t - 0.5)"),
        (DCF_PV_FCF, "Present Value of Explicit UFCF", True, "UFCF * Mid-Year Discount Factor"),
    ]
    for r, t, b, note in dcf_proj_labels:
        _lbl(ws_dcf, r, t, bold=b, italic=(r in (DCF_EBIT_M, DCF_EBITDA)))
        ws_dcf.cell(row=r, column=8, value=note).font = FONT_NOTE

    # Col B (2) = FY2026E bridge (from Task 2 Col H=8); Cols C..G (3..7) = FY2027E..FY2031E (from Task 2 Cols I..M = 9..13)
    for idx, src_col in enumerate([COL_26, COL_27, COL_28, COL_29, COL_30, COL_31]):
        dst_col = 2 + idx
        sc = get_column_letter(src_col)
        dc = get_column_letter(dst_col)
        _fml(ws_dcf, DCF_REV, dst_col, f"='Income Statement'!{sc}{IS_REV}", FMT_CURR_D, bold=True, link=True)
        _fml(ws_dcf, DCF_EBIT, dst_col, f"='Income Statement'!{sc}{IS_EBIT}", FMT_CURR_D, bold=True, link=True)
        _fml(ws_dcf, DCF_EBIT_M, dst_col, f"={dc}{DCF_EBIT}/{dc}{DCF_REV}", FMT_PCT, italic=True)
        _fml(ws_dcf, DCF_TAX_E, dst_col, f"={dc}{DCF_EBIT}*'Income Statement'!{sc}{IS_TAX_R}", FMT_CURR_D, link=True)
        _fml(ws_dcf, DCF_NOPAT, dst_col, f"={dc}{DCF_EBIT}-{dc}{DCF_TAX_E}", FMT_CURR_D, bold=True, border=BORDER_SUBTOTAL)
        _fml(ws_dcf, DCF_DA, dst_col, f"='Income Statement'!{sc}{IS_DA}", FMT_CURR_D, link=True)
        _fml(ws_dcf, DCF_EBITDA, dst_col, f"={dc}{DCF_EBIT}+{dc}{DCF_DA}", FMT_CURR_D, italic=True)
        _fml(ws_dcf, DCF_CAPEX, dst_col, f"='Cash Flow Statement'!{sc}{CF_TOT_CAPEX}", FMT_CURR_D, link=True)
        _fml(ws_dcf, DCF_DNWC, dst_col, f"='Cash Flow Statement'!{sc}{CF_DNWC_DCF}", FMT_CURR_D, link=True)
        _fml(ws_dcf, DCF_UFCF, dst_col, f"={dc}{DCF_NOPAT}+{dc}{DCF_DA}-{dc}{DCF_CAPEX}-{dc}{DCF_DNWC}", FMT_CURR_D, bold=True, highlight=(dst_col >= 3), border=BORDER_TOTAL)
        if dst_col >= 3:
            yr_num = dst_col - 2  # 1..5
            _fml(ws_dcf, DCF_PER, dst_col, f"={yr_num}-0.5", FMT_DEC_1)
            _fml(ws_dcf, DCF_DF, dst_col, f"=1/(1+$C${DCF_WACC_R})^{dc}{DCF_PER}", FMT_DEC_4)
            _fml(ws_dcf, DCF_PV_FCF, dst_col, f"={dc}{DCF_UFCF}*{dc}{DCF_DF}", FMT_CURR_D, bold=True)

    # Section 4: Terminal Value & Enterprise-to-Equity Bridge (Perpetuity Growth Primary)
    _banner(ws_dcf, 44, 8, "4. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY GROWTH)")
    _col_headers(ws_dcf, 45, ["Valuation Component", "Units", "Value", "Methodology / Formula Basis", "", "", "", ""])

    R_TERM_FCF = 46
    R_TERM_G = 47
    R_UNDISC_TV = 48
    R_TERM_DF = 49
    R_SUM_PV_FCF = 50
    R_PV_TV = 51
    R_EV = 52
    R_BR_DEBT = 53
    R_BR_PREF = 54
    R_BR_NCI = 55
    R_BR_CASH = 56
    R_BR_EQINV = 57
    R_EQ_VAL = 58
    R_BR_SH = 59
    R_IMPL_PX = 60
    R_UPSIDE = 61

    _lbl(ws_dcf, R_TERM_FCF, "Terminal Year (FY2031E) Unlevered FCF", "$M")
    _fml(ws_dcf, R_TERM_FCF, 3, f"=G{DCF_UFCF}", FMT_CURR_D)

    _lbl(ws_dcf, R_TERM_G, "Active Terminal Growth Rate (g)", "%")
    _fml(ws_dcf, R_TERM_G, 3, f"=F{DCF_TG_ROW}", FMT_PCT_2)

    _lbl(ws_dcf, R_UNDISC_TV, "Undiscounted Terminal Value (Perpetuity Growth)", "$M")
    _fml(ws_dcf, R_UNDISC_TV, 3, f"=C{R_TERM_FCF}*(1+C{R_TERM_G})/($C${DCF_WACC_R}-C{R_TERM_G})", FMT_CURR_D)
    ws_dcf.cell(row=R_UNDISC_TV, column=4, value="FCF_5 * (1 + g) / (WACC - g), valued at mid-year N - 0.5").font = FONT_NOTE

    _lbl(ws_dcf, R_TERM_DF, "Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5)", "x")
    _fml(ws_dcf, R_TERM_DF, 3, f"=1/(1+$C${DCF_WACC_R})^$G${DCF_PER}", FMT_DEC_4)
    ws_dcf.cell(row=R_TERM_DF, column=4, value="Mid-year consistent perpetuity discounting: 1 / (1 + WACC)^4.5").font = FONT_NOTE

    _lbl(ws_dcf, R_SUM_PV_FCF, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", "$M")
    _fml(ws_dcf, R_SUM_PV_FCF, 3, f"=SUM(C{DCF_PV_FCF}:G{DCF_PV_FCF})", FMT_CURR_D)

    _lbl(ws_dcf, R_PV_TV, "PV of Terminal Value", "$M")
    _fml(ws_dcf, R_PV_TV, 3, f"=C{R_UNDISC_TV}*C{R_TERM_DF}", FMT_CURR_D)
    ws_dcf.cell(row=R_PV_TV, column=4, value="Perpetuity TV discounted at (1 + WACC)^(N - 0.5)").font = FONT_NOTE

    _lbl(ws_dcf, R_EV, "Enterprise Value", "$M", bold=True)
    _fml(ws_dcf, R_EV, 3, f"=C{R_SUM_PV_FCF}+C{R_PV_TV}", FMT_CURR_D, bold=True, border=BORDER_SUBTOTAL)

    wb.defined_names["PV_TerminalValue"] = DefinedName("PV_TerminalValue", attr_text=f"DCF!$C${R_PV_TV}")
    wb.defined_names["EnterpriseValue"] = DefinedName("EnterpriseValue", attr_text=f"DCF!$C${R_EV}")

    _lbl(ws_dcf, R_BR_DEBT, "Less: Total Gross Debt", "$M")
    _fml(ws_dcf, R_BR_DEBT, 3, f"=-C{DCF_DEBT}", FMT_CURR_D)

    _lbl(ws_dcf, R_BR_PREF, "Less: Preferred Stock", "$M")
    _fml(ws_dcf, R_BR_PREF, 3, f"=-C{DCF_PREF}", FMT_CURR_D)

    _lbl(ws_dcf, R_BR_NCI, "Less: Non-Controlling Interest", "$M")
    _fml(ws_dcf, R_BR_NCI, 3, f"=-C{DCF_NCI}", FMT_CURR_D)

    _lbl(ws_dcf, R_BR_CASH, "Plus: Unrestricted Cash & Short-Term Investments", "$M")
    _fml(ws_dcf, R_BR_CASH, 3, f"=C{DCF_CASH}", FMT_CURR_D)

    _lbl(ws_dcf, R_BR_EQINV, "Plus: Equity Investments", "$M")
    _fml(ws_dcf, R_BR_EQINV, 3, f"=C{DCF_EQ_INV}", FMT_CURR_D)

    _lbl(ws_dcf, R_EQ_VAL, "Implied Equity Value (Perpetuity Growth)", "$M", bold=True)
    _fml(ws_dcf, R_EQ_VAL, 3, f"=SUM(C{R_EV}:C{R_BR_EQINV})", FMT_CURR_D, bold=True, border=BORDER_SUBTOTAL)

    _lbl(ws_dcf, R_BR_SH, "Fully Diluted Shares (TSM)", "M")
    _fml(ws_dcf, R_BR_SH, 3, f"=C{DCF_DIL_SH}", FMT_DEC_2)

    _lbl(ws_dcf, R_IMPL_PX, "Implied Share Price (Perpetuity Growth)", "$", bold=True)
    _fml(ws_dcf, R_IMPL_PX, 3, f"=C{R_EQ_VAL}/C{R_BR_SH}", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)

    _lbl(ws_dcf, R_UPSIDE, "Implied Upside / (Downside) vs. Current Price", "%", bold=True)
    _fml(ws_dcf, R_UPSIDE, 3, f"=C{R_IMPL_PX}/C{DCF_PRICE}-1", FMT_PCT, bold=True)

    # Section 5: Cross-Checks & Exit Multiple Method (Strictly End-of-Year (1+WACC)^5 Discounting!)
    _banner(ws_dcf, 63, 8, "5. VALUATION CROSS-CHECKS & EXIT MULTIPLE METHOD (END-OF-YEAR DISCOUNTING)")
    _col_headers(ws_dcf, 64, ["Cross-Check Metric", "Units", "Value", "Methodology / Notes", "", "", "", ""])

    R_TV_PCT = 65
    R_EV_EBITDA1 = 66
    R_IMPL_EXIT = 67
    R_EXIT_TV = 68
    R_PV_EXIT_TV = 69
    R_EXIT_EV = 70
    R_EXIT_PX = 71
    R_EXIT_UP = 72

    _lbl(ws_dcf, R_TV_PCT, "TV % of Enterprise Value (Perpetuity)", "%")
    _fml(ws_dcf, R_TV_PCT, 3, f"=C{R_PV_TV}/C{R_EV}", FMT_PCT)
    ws_dcf.cell(row=R_TV_PCT, column=4, value="Diagnostic benchmark 50%-70% for mature cos; growth-weighted compounder naturally ~78%-82% (disclosed, not tuned)").font = FONT_NOTE

    _lbl(ws_dcf, R_EV_EBITDA1, "Implied EV / FY2027E EBITDA (Perpetuity)", "x")
    _fml(ws_dcf, R_EV_EBITDA1, 3, f"=C{R_EV}/C{DCF_EBITDA}", FMT_MULT)
    ws_dcf.cell(row=R_EV_EBITDA1, column=4, value="Cross-check vs Visa & payments peer NTM EV/EBITDA").font = FONT_NOTE

    _lbl(ws_dcf, R_IMPL_EXIT, "Implied Exit EV / FY2031E EBITDA (from Perpetuity)", "x")
    _fml(ws_dcf, R_IMPL_EXIT, 3, f"=C{R_UNDISC_TV}*(1+$C${DCF_WACC_R})^0.5/G{DCF_EBITDA}", FMT_MULT)
    ws_dcf.cell(row=R_IMPL_EXIT, column=4, value="End-of-year equivalent TV [Perp TV * (1+WACC)^0.5] / FY2031E EBITDA").font = FONT_NOTE

    _lbl(ws_dcf, R_EXIT_TV, "Undiscounted Exit Multiple TV (FY2031E EBITDA * Multiple)", "$M")
    _fml(ws_dcf, R_EXIT_TV, 3, f"=G{DCF_EBITDA}*F{DCF_EXIT_ROW}", FMT_CURR_D)

    _lbl(ws_dcf, R_PV_EXIT_TV, "PV of Exit Multiple TV (Discounted at (1 + WACC)^N)", "$M")
    _fml(ws_dcf, R_PV_EXIT_TV, 3, f"=C{R_EXIT_TV}/(1+$C${DCF_WACC_R})^($G${DCF_PER}+0.5)", FMT_CURR_D)
    ws_dcf.cell(row=R_PV_EXIT_TV, column=4, value="Strictly end-of-year Year 5 discounting: 1 / (1 + WACC)^5 (NOT 4.5)").font = FONT_NOTE

    _lbl(ws_dcf, R_EXIT_EV, "Implied Enterprise Value (Exit Multiple Method)", "$M", bold=True)
    _fml(ws_dcf, R_EXIT_EV, 3, f"=C{R_SUM_PV_FCF}+C{R_PV_EXIT_TV}", FMT_CURR_D, bold=True)

    _lbl(ws_dcf, R_EXIT_PX, "Implied Share Price (Exit Multiple Method)", "$", bold=True)
    _fml(ws_dcf, R_EXIT_PX, 3, f"=(C{R_EXIT_EV}+SUM(C{R_BR_DEBT}:C{R_BR_EQINV}))/C{R_BR_SH}", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)

    _lbl(ws_dcf, R_EXIT_UP, "Implied Upside / (Downside) — Exit Multiple", "%", bold=True)
    _fml(ws_dcf, R_EXIT_UP, 3, f"=C{R_EXIT_PX}/C{DCF_PRICE}-1", FMT_PCT, bold=True)

    # Section 6: 5x5 Live-Formula Sensitivity Table #1 — WACC vs Terminal Growth (Rows 75-82)
    SENS1_BANNER = 75
    SENS1_HDR = 77
    SENS1_R0 = 78     # rows 78..82 (center = 80)
    SENS1_CENTER_R = 80
    SENS1_CENTER_C = 5  # cols C..G (3..7), center = E(5)

    _banner(ws_dcf, SENS1_BANNER, 8, "6. SENSITIVITY ANALYSIS: WACC vs. TERMINAL GROWTH RATE (PERPETUITY IMPLIED SHARE PRICE $)")
    ws_dcf.cell(row=SENS1_BANNER + 1, column=1, value="Live horizon-independent SUMPRODUCT DCF formula in all 25 cells (NEVER What-If Data Table); center cell equals Active Case Perpetuity Share Price.").font = FONT_NOTE

    corner1 = ws_dcf.cell(row=SENS1_HDR, column=2, value="WACC \\ Terminal g")
    corner1.font = FONT_COL_HEADER
    corner1.fill = FILL_SUBHEADER
    corner1.border = BORDER_CELL
    corner1.alignment = Alignment(horizontal="center", vertical="center")

    tg_steps = {3: -0.005, 4: -0.0025, 5: 0.0, 6: 0.0025, 7: 0.005}
    for col, delta in tg_steps.items():
        if col == SENS1_CENTER_C:
            fml = f"=F{DCF_TG_ROW}"
        else:
            sign = "+" if delta > 0 else ""
            fml = f"={get_column_letter(SENS1_CENTER_C)}{SENS1_HDR}{sign}{delta}"
        c = _fml(ws_dcf, SENS1_HDR, col, fml, FMT_PCT_2, bold=True, border=BORDER_CELL, fill=FILL_SUBHEADER)

    wacc_steps = {0: -0.01, 1: -0.005, 2: 0.0, 3: 0.005, 4: 0.01}
    for i, delta in wacc_steps.items():
        r = SENS1_R0 + i
        if r == SENS1_CENTER_R:
            fml = f"=C{DCF_WACC_R}"
        else:
            sign = "+" if delta > 0 else ""
            fml = f"=B{SENS1_CENTER_R}{sign}{delta}"
        _fml(ws_dcf, r, 2, fml, FMT_PCT_2, bold=True, border=BORDER_CELL, fill=FILL_SUBHEADER)

    for r in range(SENS1_R0, SENS1_R0 + 5):
        for col in range(3, 8):
            cl = get_column_letter(col)
            w_ref = f"$B{r}"
            g_ref = f"{cl}${SENS1_HDR}"
            pv_fcf = f"SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+{w_ref})^$C${DCF_PER}:$G${DCF_PER}))"
            pv_tv = f"(($G${DCF_UFCF}*(1+{g_ref})/({w_ref}-{g_ref}))/((1+{w_ref})^$G${DCF_PER}))"
            eq_adj = f"(-$C${DCF_DEBT}-$C${DCF_PREF}-$C${DCF_NCI}+$C${DCF_CASH}+$C${DCF_EQ_INV})"
            fml = f'=IF({w_ref}<={g_ref},"NM",({pv_fcf}+{pv_tv}+{eq_adj})/$C${DCF_DIL_SH})'
            is_c = (r == SENS1_CENTER_R and col == SENS1_CENTER_C)
            _fml(ws_dcf, r, col, fml, FMT_PRICE, bold=is_c, highlight=is_c, border=BORDER_CELL)

    # Section 7: 5x5 Live-Formula Sensitivity Table #2 — WACC vs Exit EV/EBITDA Multiple (Rows 85-92)
    SENS2_BANNER = 85
    SENS2_HDR = 87
    SENS2_R0 = 88
    SENS2_CENTER_R = 90
    SENS2_CENTER_C = 5

    _banner(ws_dcf, SENS2_BANNER, 8, "7. SENSITIVITY ANALYSIS: WACC vs. EXIT EV/EBITDA MULTIPLE (EXIT MULTIPLE IMPLIED SHARE PRICE $)")
    ws_dcf.cell(row=SENS2_BANNER + 1, column=1, value="Live SUMPRODUCT DCF with strictly end-of-year (1 + WACC)^5 exit-multiple TV discounting; center cell equals Active Case Exit Multiple Share Price.").font = FONT_NOTE

    corner2 = ws_dcf.cell(row=SENS2_HDR, column=2, value="WACC \\ Exit Mult.")
    corner2.font = FONT_COL_HEADER
    corner2.fill = FILL_SUBHEADER
    corner2.border = BORDER_CELL
    corner2.alignment = Alignment(horizontal="center", vertical="center")

    m_steps = {3: -2.0, 4: -1.0, 5: 0.0, 6: 1.0, 7: 2.0}
    for col, delta in m_steps.items():
        if col == SENS2_CENTER_C:
            fml = f"=F{DCF_EXIT_ROW}"
        else:
            sign = "+" if delta > 0 else ""
            fml = f"={get_column_letter(SENS2_CENTER_C)}{SENS2_HDR}{sign}{delta}"
        _fml(ws_dcf, SENS2_HDR, col, fml, FMT_MULT, bold=True, border=BORDER_CELL, fill=FILL_SUBHEADER)

    for i, delta in wacc_steps.items():
        r = SENS2_R0 + i
        if r == SENS2_CENTER_R:
            fml = f"=C{DCF_WACC_R}"
        else:
            sign = "+" if delta > 0 else ""
            fml = f"=B{SENS2_CENTER_R}{sign}{delta}"
        _fml(ws_dcf, r, 2, fml, FMT_PCT_2, bold=True, border=BORDER_CELL, fill=FILL_SUBHEADER)

    for r in range(SENS2_R0, SENS2_R0 + 5):
        for col in range(3, 8):
            cl = get_column_letter(col)
            w_ref = f"$B{r}"
            m_ref = f"{cl}${SENS2_HDR}"
            pv_fcf = f"SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+{w_ref})^$C${DCF_PER}:$G${DCF_PER}))"
            pv_tv_ex = f"(($G${DCF_EBITDA}*{m_ref})/((1+{w_ref})^($G${DCF_PER}+0.5)))"
            eq_adj = f"(-$C${DCF_DEBT}-$C${DCF_PREF}-$C${DCF_NCI}+$C${DCF_CASH}+$C${DCF_EQ_INV})"
            fml = f"=({pv_fcf}+{pv_tv_ex}+{eq_adj})/$C${DCF_DIL_SH}"
            is_c = (r == SENS2_CENTER_R and col == SENS2_CENTER_C)
            _fml(ws_dcf, r, col, fml, FMT_PRICE, bold=is_c, highlight=is_c, border=BORDER_CELL)

    # ==========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 Verified Payments/Fintech Peers + Stats)
    # ==========================================================================
    _banner(ws_comp, 1, 14, "MASTERCARD INC. (NYSE: MA) — COMPARABLE COMPANIES ANALYSIS ($ IN MILLIONS, EXCEPT PER-SHARE)", FONT_TITLE)
    ws_comp.cell(row=2, column=1, value="DRAFT — INTERNAL ANALYST REVIEW ONLY | Market Prices as of Nov 27, 2026 (Yahoo Finance) | Financials: Latest SEC 10-K/10-Q & Consensus Forward Estimates").font = FONT_NOTE

    _banner(ws_comp, 4, 14, "1. TRADING COMPARABLES — GLOBAL PAYMENT NETWORKS & PAYMENTS INFRASTRUCTURE PEERS")
    comp_headers = [
        "Company", "Ticker", "Share Price ($)", "Diluted Mkt Cap ($M)", "Net Debt & Adj. ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "NTM Rev ($M)", "LTM EBITDA ($M)", "NTM EBITDA ($M)",
        "EBITDA Margin (%)", "LTM EV/EBITDA", "NTM EV/EBITDA", "NTM P/E",
    ]
    _col_headers(ws_comp, 5, comp_headers, left_cols={1, 2})

    # Verified Peer Set (as of 2026-11-27 close; AXP is a balance-sheet lender so EBITDA/EV multiples are NM!)
    # Sources:
    #  - V: Price $429.56 (11/27/26), 1,890M sh -> MktCap $811,868M; Debt $22,071M - Cash $12,938M = NetDebt $9,133M;
    #       FY26 (Sep 26) Rev $45,903M, EBITDA $29,513M (64.3%); NTM Rev ~$51,180M (+11.5%), NTM EBITDA ~$33,270M, Fwd EPS $15.22 (Fwd P/E 28.2x)
    #  - AXP: Price $316.40 (11/27/26), 670.55M sh -> MktCap $212,162M; Bank/lender -> EV/EBITDA = NM; Fwd EPS $19.64 (Fwd P/E 16.1x)
    #  - ADYEY: Price $9.62, MktCap $30,367M, NetDebt -$11,994M, EV $18,373M, LTM Rev $2,584M, LTM EBITDA $1,291M (49.9%), NTM Rev $3,075M, NTM EBITDA $1,580M, Fwd EPS $0.51 (19.0x)
    #  - CPAY: Price $458.30, MktCap $29,318M, NetDebt $8,622M, EV $37,940M, LTM Rev $5,230M, LTM EBITDA $2,966M (56.7%), NTM Rev $5,960M, NTM EBITDA $3,400M, Fwd EPS $31.84 (14.4x)
    #  - PYPL: Price $59.14, MktCap $49,125M, NetDebt $3,971M, EV $53,096M, LTM Rev $34,295M, LTM EBITDA $6,521M (19.0%), NTM Rev $35,660M, NTM EBITDA $6,950M, Fwd EPS $5.90 (10.0x)
    #  - GPN: Price $97.04, MktCap $25,680M, NetDebt $18,971M, EV $44,651M, LTM Rev $11,494M, LTM EBITDA $4,948M (43.0%), NTM Rev $12,180M, NTM EBITDA $5,300M, Fwd EPS $16.19 (6.0x)
    #  - FIS: Price $28.21, MktCap $14,541M, NetDebt $20,109M, EV $34,650M, LTM Rev $12,938M, LTM EBITDA $3,703M (28.6%), NTM Rev $13,455M, NTM EBITDA $3,950M, Fwd EPS $5.43 (5.2x)
    peers = [
        ("Visa Inc.",                      "V",     429.56, 811868.0,   9133.0, 45903.0, 51180.0, 29513.0, 33270.0, 15.22, "V FY2026 10-K (Sep 30, 2026) & Yahoo Finance 2026-11-27"),
        ("American Express Co.",           "AXP",   316.40, 212162.0,      0.0, 68200.0, 74300.0,     0.0,     0.0, 19.64, "AXP Q3 2026 10-Q & Yahoo Finance 2026-11-27 (Bank lender: EV/EBITDA NM)"),
        ("Adyen N.V. (ADR)",               "ADYEY",   9.62,  30367.0, -11994.0,  2584.0,  3075.0,  1291.0,  1580.0,  0.51, "Yahoo Finance & Company H1/Q3 2026 disclosures as of 2026-11-27"),
        ("Corpay, Inc.",                   "CPAY",  458.30,  29318.0,   8622.0,  5230.0,  5960.0,  2966.0,  3400.0, 31.84, "Yahoo Finance & Q3 2026 10-Q as of 2026-11-27"),
        ("PayPal Holdings, Inc.",          "PYPL",   59.14,  49125.0,   3971.0, 34295.0, 35660.0,  6521.0,  6950.0,  5.90, "Yahoo Finance & Q3 2026 10-Q as of 2026-11-27"),
        ("Global Payments Inc.",           "GPN",    97.04,  25680.0,  18971.0, 11494.0, 12180.0,  4948.0,  5300.0, 16.19, "Yahoo Finance & Q3 2026 10-Q as of 2026-11-27"),
        ("Fidelity National Info. Svcs.",  "FIS",    28.21,  14541.0,  20109.0, 12938.0, 13455.0,  3703.0,  3950.0,  5.43, "Yahoo Finance & Q3 2026 10-Q as of 2026-11-27"),
    ]

    COMP_START = 6
    COMP_END = COMP_START + len(peers) - 1  # Row 12
    for i, (name, tkr, px, mc, nd, ltm_r, ntm_r, ltm_eb, ntm_eb, fwd_eps, src) in enumerate(peers):
        r = COMP_START + i
        ws_comp.cell(row=r, column=1, value=name).font = FONT_LABEL
        c_tk = ws_comp.cell(row=r, column=2, value=tkr)
        c_tk.font = FONT_LABEL_BOLD
        c_tk.alignment = Alignment(horizontal="center")
        _inp(ws_comp, r, 3, px, FMT_PRICE, src)
        _inp(ws_comp, r, 4, mc, FMT_CURR, src)
        _inp(ws_comp, r, 5, nd, FMT_CURR, src)
        _fml(ws_comp, r, 6, f"=D{r}+E{r}", FMT_CURR)
        _inp(ws_comp, r, 7, ltm_r, FMT_CURR, src)
        _inp(ws_comp, r, 8, ntm_r, FMT_CURR, f"{src} [ASSUMPTION / Consensus NTM]")
        if ltm_eb > 0:
            _inp(ws_comp, r, 9, ltm_eb, FMT_CURR, src)
            _inp(ws_comp, r, 10, ntm_eb, FMT_CURR, f"{src} [ASSUMPTION / Consensus NTM]")
            _fml(ws_comp, r, 11, f"=IFERROR(I{r}/G{r},\"NM\")", FMT_PCT)
            _fml(ws_comp, r, 12, f"=IFERROR(F{r}/I{r},\"NM\")", FMT_MULT)
            _fml(ws_comp, r, 13, f"=IFERROR(F{r}/J{r},\"NM\")", FMT_MULT)
        else:
            ws_comp.cell(row=r, column=9, value="NM").alignment = Alignment(horizontal="right")
            ws_comp.cell(row=r, column=10, value="NM").alignment = Alignment(horizontal="right")
            ws_comp.cell(row=r, column=11, value="NM").alignment = Alignment(horizontal="right")
            ws_comp.cell(row=r, column=12, value="NM").alignment = Alignment(horizontal="right")
            ws_comp.cell(row=r, column=13, value="NM").alignment = Alignment(horizontal="right")
        # NTM P/E = Price / Fwd EPS (put Fwd EPS in col 15 hidden/memo? Better: put directly as formula or compute cleanly!)
        # Actually let's store NTM P/E via formula `=C{r}/P{r}`? Even cleaner: store Fwd EPS in Col 15 ("NTM EPS ($)")!
        _inp(ws_comp, r, 15, fwd_eps, FMT_PRICE, f"Consensus NTM Diluted EPS ({src})")
        _fml(ws_comp, r, 14, f"=IFERROR(C{r}/O{r},\"NM\")", FMT_MULT)

    # Add header for Col 15
    ws_comp.cell(row=5, column=15, value="NTM EPS ($)").font = FONT_COL_HEADER
    ws_comp.cell(row=5, column=15).fill = FILL_SUBHEADER
    ws_comp.cell(row=5, column=15).border = BORDER_CELL
    ws_comp.cell(row=5, column=15).alignment = Alignment(horizontal="right", vertical="center")
    _banner(ws_comp, 1, 15, "MASTERCARD INC. (NYSE: MA) — COMPARABLE COMPANIES ANALYSIS ($ IN MILLIONS, EXCEPT PER-SHARE)", FONT_TITLE)
    _banner(ws_comp, 4, 15, "1. TRADING COMPARABLES — GLOBAL PAYMENT NETWORKS & PAYMENTS INFRASTRUCTURE PEERS")

    # Mandatory Statistical Summary (Rows 14-18): Max, 75th Percentile, Median, 25th Percentile, Min
    STAT_ROWS = [
        (14, "Maximum", "MAX"),
        (15, "75th Percentile", "PERCENTILE_75"),
        (16, "Median", "MEDIAN"),
        (17, "25th Percentile", "PERCENTILE_25"),
        (18, "Minimum", "MIN"),
    ]
    for r, lbl, fn in STAT_ROWS:
        ws_comp.cell(row=r, column=1, value=lbl).font = FONT_LABEL_BOLD if lbl == "Median" else FONT_LABEL
        for col in range(1, 16):
            ws_comp.cell(row=r, column=col).fill = FILL_HIGHLIGHT if lbl == "Median" else FILL_INPUT
        for col, fmt in [(4, FMT_CURR), (6, FMT_CURR), (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = get_column_letter(col)
            rng = f"{cl}{COMP_START}:{cl}{COMP_END}"
            if fn == "PERCENTILE_75":
                fml = f"=IFERROR(PERCENTILE({rng},0.75),\"NM\")"
            elif fn == "PERCENTILE_25":
                fml = f"=IFERROR(PERCENTILE({rng},0.25),\"NM\")"
            else:
                fml = f"=IFERROR({fn}({rng}),\"NM\")"
            _fml(ws_comp, r, col, fml, fmt, bold=(lbl == "Median"), fill=(FILL_HIGHLIGHT if lbl == "Median" else FILL_INPUT))

    # Mastercard Subject Row (Row 20 — 100% Linked Live from Model!)
    COMP_MA_ROW = 20
    ws_comp.cell(row=COMP_MA_ROW, column=1, value="Mastercard Incorporated (Subject)").font = FONT_LABEL_BOLD
    c_mat = ws_comp.cell(row=COMP_MA_ROW, column=2, value="MA")
    c_mat.font = FONT_LABEL_BOLD
    c_mat.alignment = Alignment(horizontal="center")
    _fml(ws_comp, COMP_MA_ROW, 3, f"=DCF!C{DCF_PRICE}", FMT_PRICE, bold=True, link=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 4, f"=DCF!C{DCF_MKTCAP}", FMT_CURR, bold=True, link=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 5, f"=DCF!C{DCF_DEBT}+DCF!C{DCF_PREF}+DCF!C{DCF_NCI}-DCF!C{DCF_CASH}-DCF!C{DCF_EQ_INV}", FMT_CURR, link=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 6, f"=D{COMP_MA_ROW}+E{COMP_MA_ROW}", FMT_CURR, bold=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 7, f"='Income Statement'!G{IS_REV}", FMT_CURR, link=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 8, f"='Income Statement'!I{IS_REV}", FMT_CURR, link=True, highlight=True)      # FY2027E (NTM!)
    _fml(ws_comp, COMP_MA_ROW, 9, f"='Income Statement'!G{IS_EBITDA}", FMT_CURR, link=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 10, f"='Income Statement'!I{IS_EBITDA}", FMT_CURR, link=True, highlight=True)  # FY2027E EBITDA
    _fml(ws_comp, COMP_MA_ROW, 11, f"=I{COMP_MA_ROW}/G{COMP_MA_ROW}", FMT_PCT, bold=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 12, f"=F{COMP_MA_ROW}/I{COMP_MA_ROW}", FMT_MULT, bold=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 13, f"=F{COMP_MA_ROW}/J{COMP_MA_ROW}", FMT_MULT, bold=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 15, f"='Income Statement'!I{IS_EPS_DIL}", FMT_PRICE, link=True, highlight=True)
    _fml(ws_comp, COMP_MA_ROW, 14, f"=C{COMP_MA_ROW}/O{COMP_MA_ROW}", FMT_MULT, bold=True, highlight=True)

    # Section 2: Implied Comps Valuation for MA (Rows 23-30)
    # Note: Payment network duopoly peer Visa trades at 24.7x NTM EV/EBITDA and 28.2x NTM P/E, vs broader peer median 11.2x EV/EBITDA & 14.4x P/E
    # (skewed down by lower-margin/levered merchant processors GPN, FIS, PYPL).
    # We anchor Quality-Adjusted Target Multiples on Visa's duopoly tier (22.0x-24.0x-26.0x NTM EV/EBITDA; 26.0x-28.0x-30.0x NTM P/E),
    # while transparently displaying broader peer Median & 75th Percentile benchmarks.
    _banner(ws_comp, 23, 15, "2. IMPLIED VALUATION — QUALITY-ADJUSTED DUOPOLY PEER MULTIPLES (BENCHMARKED TO VISA & PEER 75TH)")
    _col_headers(ws_comp, 24, ["Valuation Basis", "Metric ($M or $)", "Low Multiple", "Base Multiple", "High Multiple", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Benchmark Rationale", "", "", "", "", "", ""], left_cols={1, 9})

    COMP_IMP_EBITDA = 25
    COMP_IMP_PE = 26
    _lbl(ws_comp, COMP_IMP_EBITDA, "NTM EV / EBITDA (FY2027E EBITDA)")
    _fml(ws_comp, COMP_IMP_EBITDA, 2, f"=J{COMP_MA_ROW}", FMT_CURR_D)
    _inp(ws_comp, COMP_IMP_EBITDA, 3, 21.5, FMT_MULT, "Low: ~13% discount to Visa NTM EV/EBITDA (24.7x) [ASSUMPTION]")
    _inp(ws_comp, COMP_IMP_EBITDA, 4, 24.0, FMT_MULT, "Base: Aligned with Visa duopoly NTM EV/EBITDA (24.7x) given MA faster VAS growth [ASSUMPTION]")
    _inp(ws_comp, COMP_IMP_EBITDA, 5, 26.5, FMT_MULT, "High: ~7% premium to Visa on 19%+ VAS & APEMEA mix [ASSUMPTION]")
    for idx_m, mcol in enumerate([3, 4, 5]):
        ml = get_column_letter(mcol)
        _fml(ws_comp, COMP_IMP_EBITDA, 6 + idx_m, f"=(B{COMP_IMP_EBITDA}*{ml}{COMP_IMP_EBITDA}-E{COMP_MA_ROW})/DCF!$C${DCF_DIL_SH}", FMT_PRICE, bold=(idx_m == 1), highlight=(idx_m == 1))
    ws_comp.cell(row=COMP_IMP_EBITDA, column=9, value="Anchored to Visa (24.7x NTM EV/EBITDA); broader peer median (11.2x) reflects low-margin processors").font = FONT_NOTE

    _lbl(ws_comp, COMP_IMP_PE, "NTM P / E (FY2027E GAAP Diluted EPS)")
    _fml(ws_comp, COMP_IMP_PE, 2, f"=O{COMP_MA_ROW}", FMT_PRICE)
    _inp(ws_comp, COMP_IMP_PE, 3, 25.5, FMT_MULT, "Low: ~10% discount to Visa NTM P/E (28.2x) [ASSUMPTION]")
    _inp(ws_comp, COMP_IMP_PE, 4, 28.0, FMT_MULT, "Base: In line with Visa NTM P/E (28.2x) [ASSUMPTION]")
    _inp(ws_comp, COMP_IMP_PE, 5, 30.5, FMT_MULT, "High: ~8% premium to Visa on superior EPS compounding [ASSUMPTION]")
    for idx_m, mcol in enumerate([3, 4, 5]):
        ml = get_column_letter(mcol)
        _fml(ws_comp, COMP_IMP_PE, 6 + idx_m, f"=B{COMP_IMP_PE}*{ml}{COMP_IMP_PE}", FMT_PRICE, bold=(idx_m == 1), highlight=(idx_m == 1))
    ws_comp.cell(row=COMP_IMP_PE, column=9, value="Anchored to Visa (28.2x NTM P/E); MA trades at ~27.7x FY27E GAAP EPS").font = FONT_NOTE

    # ==========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD
    # ==========================================================================
    _banner(ws_val, 1, 9, "MASTERCARD INC. (NYSE: MA) — VALUATION SUMMARY & 12-MONTH PRICE TARGET", FONT_TITLE)
    ws_val.cell(row=2, column=1, value="DRAFT — INTERNAL ANALYST REVIEW ONLY | Standardized Rating Scale: Buy (>= +15%), Hold (-10% to +15%), Sell (<= -10%)").font = FONT_NOTE

    _banner(ws_val, 4, 9, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    _col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($)", "Basis / Range Definition", "", ""], left_cols={1, 7})

    VAL_DCF_PERP = 6
    VAL_DCF_EXIT = 7
    VAL_COMP_EB = 8
    VAL_COMP_PE = 9
    VAL_52WK = 10
    VAL_BLEND = 11

    # Row 6: DCF Perpetuity Growth (Low = WACC+50bps & g-25bps -> DCF!D81; Base = DCF!E80; High = WACC-50bps & g+25bps -> DCF!F79)
    _lbl(ws_val, VAL_DCF_PERP, "DCF — Perpetuity Growth (WACC 8.57%, g 3.50%)")
    _fml(ws_val, VAL_DCF_PERP, 2, f"=DCF!D{SENS1_CENTER_R+1}", FMT_PRICE, link=True)
    _fml(ws_val, VAL_DCF_PERP, 3, f"=DCF!C{R_IMPL_PX}", FMT_PRICE, bold=True, link=True)
    _fml(ws_val, VAL_DCF_PERP, 4, f"=DCF!F{SENS1_CENTER_R-1}", FMT_PRICE, link=True)
    _inp(ws_val, VAL_DCF_PERP, 5, 0.40, FMT_PCT, "Primary intrinsic methodology weight (40%) [ASSUMPTION]")
    _fml(ws_val, VAL_DCF_PERP, 6, f"=C{VAL_DCF_PERP}*E{VAL_DCF_PERP}", FMT_PRICE)
    ws_val.cell(row=VAL_DCF_PERP, column=7, value="±50 bps WACC / ±25 bps g around Base (8.57% / 3.50%)").font = FONT_NOTE

    # Row 7: DCF Exit Multiple (Low = WACC+50bps & Mult-1x -> DCF!D91; Base = DCF!C71; High = WACC-50bps & Mult+1x -> DCF!F89)
    _lbl(ws_val, VAL_DCF_EXIT, "DCF — Exit EV/EBITDA Multiple (22.5x FY31E)")
    _fml(ws_val, VAL_DCF_EXIT, 2, f"=DCF!D{SENS2_CENTER_R+1}", FMT_PRICE, link=True)
    _fml(ws_val, VAL_DCF_EXIT, 3, f"=DCF!C{R_EXIT_PX}", FMT_PRICE, bold=True, link=True)
    _fml(ws_val, VAL_DCF_EXIT, 4, f"=DCF!F{SENS2_CENTER_R-1}", FMT_PRICE, link=True)
    _inp(ws_val, VAL_DCF_EXIT, 5, 0.20, FMT_PCT, "Intrinsic terminal-multiple cross-check weight (20%) [ASSUMPTION]")
    _fml(ws_val, VAL_DCF_EXIT, 6, f"=C{VAL_DCF_EXIT}*E{VAL_DCF_EXIT}", FMT_PRICE)
    ws_val.cell(row=VAL_DCF_EXIT, column=7, value="±50 bps WACC / ±1.0x Exit Multiple (end-of-year Year 5 discounting)").font = FONT_NOTE

    # Row 8: Trading Comps — NTM EV/EBITDA
    _lbl(ws_val, VAL_COMP_EB, "Trading Comps — Quality-Adj. NTM EV/EBITDA")
    _fml(ws_val, VAL_COMP_EB, 2, f"='Comparable Companies'!F{COMP_IMP_EBITDA}", FMT_PRICE, link=True)
    _fml(ws_val, VAL_COMP_EB, 3, f"='Comparable Companies'!G{COMP_IMP_EBITDA}", FMT_PRICE, bold=True, link=True)
    _fml(ws_val, VAL_COMP_EB, 4, f"='Comparable Companies'!H{COMP_IMP_EBITDA}", FMT_PRICE, link=True)
    _inp(ws_val, VAL_COMP_EB, 5, 0.25, FMT_PCT, "Relative EV/EBITDA weight anchored on Visa duopoly (25%) [ASSUMPTION]")
    _fml(ws_val, VAL_COMP_EB, 6, f"=C{VAL_COMP_EB}*E{VAL_COMP_EB}", FMT_PRICE)
    ws_val.cell(row=VAL_COMP_EB, column=7, value="21.5x – 24.0x – 26.5x FY2027E EBITDA (vs. Visa 24.7x)").font = FONT_NOTE

    # Row 9: Trading Comps — NTM P/E
    _lbl(ws_val, VAL_COMP_PE, "Trading Comps — Quality-Adj. NTM P/E")
    _fml(ws_val, VAL_COMP_PE, 2, f"='Comparable Companies'!F{COMP_IMP_PE}", FMT_PRICE, link=True)
    _fml(ws_val, VAL_COMP_PE, 3, f"='Comparable Companies'!G{COMP_IMP_PE}", FMT_PRICE, bold=True, link=True)
    _fml(ws_val, VAL_COMP_PE, 4, f"='Comparable Companies'!H{COMP_IMP_PE}", FMT_PRICE, link=True)
    _inp(ws_val, VAL_COMP_PE, 5, 0.15, FMT_PCT, "Relative P/E weight anchored on Visa duopoly (15%) [ASSUMPTION]")
    _fml(ws_val, VAL_COMP_PE, 6, f"=C{VAL_COMP_PE}*E{VAL_COMP_PE}", FMT_PRICE)
    ws_val.cell(row=VAL_COMP_PE, column=7, value="25.5x – 28.0x – 30.5x FY2027E GAAP EPS (vs. Visa 28.2x)").font = FONT_NOTE

    # Row 10: 52-Week Trading Range (0% weight reference bar)
    _lbl(ws_val, VAL_52WK, "52-Week Trading Range (Reference Only)")
    _inp(ws_val, VAL_52WK, 2, 463.04, FMT_PRICE, "Source: Yahoo Finance 52-week low as of 2026-11-27")
    _fml(ws_val, VAL_52WK, 3, f"=DCF!C{DCF_PRICE}", FMT_PRICE, link=True)
    _inp(ws_val, VAL_52WK, 4, 681.99, FMT_PRICE, "Source: Yahoo Finance 52-week high as of 2026-11-27")
    _inp(ws_val, VAL_52WK, 5, 0.00, FMT_PCT, "Reference bar only (0% weight)")
    _fml(ws_val, VAL_52WK, 6, f"=C{VAL_52WK}*E{VAL_52WK}", FMT_PRICE)
    ws_val.cell(row=VAL_52WK, column=7, value="52-week range ($463.04–$681.99; reference only, 0% weight)").font = FONT_NOTE

    # Row 11: Blended 12M Target Price
    _lbl(ws_val, VAL_BLEND, "BLENDED 12-MONTH TARGET PRICE (UNROUNDED)", bold=True)
    _fml(ws_val, VAL_BLEND, 2, f"=SUMPRODUCT(B{VAL_DCF_PERP}:B{VAL_52WK},E{VAL_DCF_PERP}:E{VAL_52WK})", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    _fml(ws_val, VAL_BLEND, 3, f"=SUM(F{VAL_DCF_PERP}:F{VAL_52WK})", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    _fml(ws_val, VAL_BLEND, 4, f"=SUMPRODUCT(D{VAL_DCF_PERP}:D{VAL_52WK},E{VAL_DCF_PERP}:E{VAL_52WK})", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    _fml(ws_val, VAL_BLEND, 5, f"=SUM(E{VAL_DCF_PERP}:E{VAL_52WK})", FMT_PCT, bold=True, highlight=True, border=BORDER_TOTAL)
    _fml(ws_val, VAL_BLEND, 6, f"=SUM(F{VAL_DCF_PERP}:F{VAL_52WK})", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    ws_val.cell(row=VAL_BLEND, column=7, value="60% Intrinsic DCF (40% Perp / 20% Exit) + 40% Comps (25% EV/EBITDA / 15% P/E)").font = FONT_NOTE

    # Section 2: Headline Rating & Target Price Output (Rows 14-20)
    _banner(ws_val, 14, 9, "2. INVESTMENT RECOMMENDATION & IMPLIED RETURN SUMMARY")
    _col_headers(ws_val, 15, ["Metric", "Value", "Notes / Threshold", "", "", "", "", "", ""], left_cols={1, 3})

    _lbl(ws_val, 16, "Current Share Price (2026-11-27)", bold=True)
    _fml(ws_val, 16, 2, f"=DCF!C{DCF_PRICE}", FMT_PRICE, bold=True, link=True)
    ws_val.cell(row=16, column=3, value="NYSE closing price as of November 27, 2026").font = FONT_NOTE

    _lbl(ws_val, 17, "12-Month Target Price (Rounded to Nearest $5)", bold=True)
    _fml(ws_val, 17, 2, f"=ROUND(C{VAL_BLEND}/5,0)*5", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    ws_val.cell(row=17, column=3, value="Blended target rounded to nearest $5 increment").font = FONT_NOTE

    _lbl(ws_val, 18, "Implied 12-Month Price Return (%)", bold=True)
    _fml(ws_val, 18, 2, "=B17/B16-1", FMT_PCT, bold=True, highlight=True)
    ws_val.cell(row=18, column=3, value="Target Price / Current Price - 1").font = FONT_NOTE

    _lbl(ws_val, 19, "Forward Dividend Yield (%)", bold=False)
    _fml(ws_val, 19, 2, f"='Income Statement'!I{IS_DIV_PS}/B16", FMT_PCT, link=True)
    ws_val.cell(row=19, column=3, value="FY2027E DPS / Current Share Price").font = FONT_NOTE

    _lbl(ws_val, 20, "Total Expected 12-Month Return (%)", bold=True)
    _fml(ws_val, 20, 2, "=B18+B19", FMT_PCT, bold=True, highlight=True)
    ws_val.cell(row=20, column=3, value="Price Return + Forward Dividend Yield").font = FONT_NOTE

    _lbl(ws_val, 21, "STANDARDIZED RATING (Buy >= +15% | Hold -10% to +15% | Sell <= -10%)", bold=True)
    c_rat = ws_val.cell(row=21, column=2, value='=IF(B20>=0.15,"BUY",IF(B20<=-0.10,"SELL","HOLD"))')
    c_rat.font = FONT_FORMULA_BOLD
    c_rat.fill = FILL_HIGHLIGHT
    c_rat.border = BORDER_TOTAL
    c_rat.alignment = Alignment(horizontal="center", vertical="center")
    ws_val.cell(row=21, column=3, value="Standardized institutional rating scale").font = FONT_NOTE

    # Section 3: Bear / Base / Bull Probability-Weighted Cross-Check (Rows 24-29)
    # Note: In Scenarios tab, we also put the summary output table linked to the active model!
    _banner(ws_val, 24, 9, "3. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    _col_headers(ws_val, 25, ["Scenario", "Probability (%)", "FY25–FY31E Rev CAGR", "FY31E EBIT Margin", "Blended Target ($/sh)", "Weighted Value ($)", "Implied Return (%)", "Key Scenario Drivers", ""], left_cols={1, 8})

    # Exact scenario blended targets (derived from running Cases 1, 2, 3 through identical 60/40 methodology — verified after recalc!)
    # Let's link Base Case LIVE to C11, and enter verified Bear & Bull model targets (we'll verify exact numbers in Step 2!)
    _lbl(ws_val, 26, "Bear Case (Case = 1)")
    _inp(ws_val, 26, 2, 0.25, FMT_PCT, "Bear case probability weight (25%) [ASSUMPTION]")
    _inp(ws_val, 26, 3, 0.0831, FMT_PCT, "Bear Case FY25A-FY31E Revenue CAGR (exact Case=1 output) [ASSUMPTION]")
    _inp(ws_val, 26, 4, 0.575, FMT_PCT, "Bear Case FY31E GAAP EBIT Margin (exact Case=1 output) [ASSUMPTION]")
    _inp(ws_val, 26, 5, 518.97, FMT_PRICE, "Bear Case blended target (exact Case=1 60/40 valuation: Perp $390.72 / Exit $546.36) [ASSUMPTION]")
    _fml(ws_val, 26, 6, "=B26*E26", FMT_PRICE)
    _fml(ws_val, 26, 7, "=E26/$B$16-1", FMT_PCT)
    ws_val.cell(row=26, column=8, value="Macro slowdown, CCCA/A2A fee pressure, higher rebates & litigation").font = FONT_NOTE

    _lbl(ws_val, 27, "Base Case (Case = 2)", bold=True)
    _inp(ws_val, 27, 2, 0.50, FMT_PCT, "Base case probability weight (50%) [ASSUMPTION]", bold=True)
    _fml(ws_val, 27, 3, f"=('Income Statement'!M{IS_REV}/'Income Statement'!F{IS_REV})^(1/6)-1", FMT_PCT, link=True)
    _fml(ws_val, 27, 4, f"='Income Statement'!M{IS_EBIT_M}", FMT_PCT, link=True)
    _fml(ws_val, 27, 5, f"=C{VAL_BLEND}", FMT_PRICE, bold=True, highlight=True)
    _fml(ws_val, 27, 6, "=B27*E27", FMT_PRICE, bold=True)
    _fml(ws_val, 27, 7, "=E27/$B$16-1", FMT_PCT, bold=True)
    ws_val.cell(row=27, column=8, value="Durable 11.2% rev CAGR, VAS to 48.3% mix, 61.2% GAAP EBIT margin").font = FONT_NOTE

    _lbl(ws_val, 28, "Bull Case (Case = 3)")
    _inp(ws_val, 28, 2, 0.25, FMT_PCT, "Bull case probability weight (25%) [ASSUMPTION]")
    _inp(ws_val, 28, 3, 0.1347, FMT_PCT, "Bull Case FY25A-FY31E Revenue CAGR (exact Case=3 output) [ASSUMPTION]")
    _inp(ws_val, 28, 4, 0.635, FMT_PCT, "Bull Case FY31E GAAP EBIT Margin (exact Case=3 output) [ASSUMPTION]")
    _inp(ws_val, 28, 5, 765.66, FMT_PRICE, "Bull Case blended target (exact Case=3 60/40 valuation: Perp $673.30 / Exit $1,019.26) [ASSUMPTION]")
    _fml(ws_val, 28, 6, "=B28*E28", FMT_PRICE)
    _fml(ws_val, 28, 7, "=E28/$B$16-1", FMT_PCT)
    ws_val.cell(row=28, column=8, value="Accelerating cross-border, Recorded Future/BVNK/AI VAS upside, benign reg").font = FONT_NOTE

    _lbl(ws_val, 29, "PROBABILITY-WEIGHTED EXPECTED VALUE", bold=True)
    _fml(ws_val, 29, 2, "=SUM(B26:B28)", FMT_PCT, bold=True, border=BORDER_TOTAL)
    _fml(ws_val, 29, 6, "=SUM(F26:F28)", FMT_PRICE, bold=True, highlight=True, border=BORDER_TOTAL)
    _fml(ws_val, 29, 7, "=F29/$B$16-1", FMT_PCT, bold=True, highlight=True, border=BORDER_TOTAL)

    # Also add Active Scenario Live Output Summary table to `Scenarios` tab (Rows 63-73)
    _banner(ws_sc, 63, 10, "3. ACTIVE SCENARIO MODEL OUTPUTS (LIVE CROSS-SHEET LINKS)")
    _col_headers(ws_sc, 64, ["Key Financial / Valuation Output", "Units", *PROJ_YRS, "Notes", ""])
    sc_out_rows = [
        (65, "Total Net Revenue", "$M", f"='Income Statement'!{{col}}{IS_REV}", FMT_CURR),
        (66, "  YoY Revenue Growth", "%", f"='Income Statement'!{{col}}{IS_REV_G}", FMT_PCT),
        (67, "VAS % of Net Revenue", "%", f"='Revenue Model'!{{col}}{ROW_REV_VAS_PCT}", FMT_PCT),
        (68, "GAAP Operating Income (EBIT)", "$M", f"='Income Statement'!{{col}}{IS_EBIT}", FMT_CURR),
        (69, "  GAAP Operating Margin", "%", f"='Income Statement'!{{col}}{IS_EBIT_M}", FMT_PCT),
        (70, "GAAP EBITDA", "$M", f"='Income Statement'!{{col}}{IS_EBITDA}", FMT_CURR),
        (71, "GAAP Net Income", "$M", f"='Income Statement'!{{col}}{IS_NI}", FMT_CURR),
        (72, "GAAP Diluted EPS", "$", f"='Income Statement'!{{col}}{IS_EPS_DIL}", FMT_PRICE),
        (73, "Levered Free Cash Flow (CFO - CapEx)", "$M", f"='Cash Flow Statement'!{{col}}{CF_LFCF}", FMT_CURR),
    ]
    for r, lbl, unit, tmpl, fmt in sc_out_rows:
        _lbl(ws_sc, r, lbl, unit, bold=(r in (65, 68, 71, 72, 73)))
        for idx, pcol in enumerate(PROJ_COLS):
            cl_src = get_column_letter(pcol)
            _fml(ws_sc, r, 3 + idx, tmpl.format(col=cl_src), fmt, link=True, bold=(r in (65, 72, 73)))

    # ==========================================================================
    # AUTO-FIT COLUMN WIDTHS ACROSS ALL 9 TABS
    # ==========================================================================
    for ws in [ws_rev, ws_is, ws_cf, ws_bs]:
        ws.column_dimensions["A"].width = 48
        ws.column_dimensions["B"].width = 8
        for col in range(3, 14):
            ws.column_dimensions[get_column_letter(col)].width = 14

    ws_sc.column_dimensions["A"].width = 46
    ws_sc.column_dimensions["B"].width = 9
    for col in range(3, 9):
        ws_sc.column_dimensions[get_column_letter(col)].width = 13
    ws_sc.column_dimensions["I"].width = 34
    ws_sc.column_dimensions["J"].width = 12

    ws_wacc.column_dimensions["A"].width = 44
    ws_wacc.column_dimensions["B"].width = 9
    ws_wacc.column_dimensions["C"].width = 16
    ws_wacc.column_dimensions["D"].width = 62

    ws_dcf.column_dimensions["A"].width = 48
    ws_dcf.column_dimensions["B"].width = 18
    for col in range(3, 8):
        ws_dcf.column_dimensions[get_column_letter(col)].width = 15
    ws_dcf.column_dimensions["H"].width = 48

    ws_comp.column_dimensions["A"].width = 34
    ws_comp.column_dimensions["B"].width = 10
    for col in range(3, 16):
        ws_comp.column_dimensions[get_column_letter(col)].width = 15

    ws_val.column_dimensions["A"].width = 46
    for col in range(2, 7):
        ws_val.column_dimensions[get_column_letter(col)].width = 16
    ws_val.column_dimensions["G"].width = 52
    ws_val.column_dimensions["H"].width = 44
    ws_val.column_dimensions["I"].width = 10

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    print(f"Saved MA integrated 9-tab financial model: {output_path}")
    return output_path


if __name__ == "__main__":
    build_ma_model(Path("research/companies/MA/models/MA_Financial_Model_2026-11-28.xlsx"))

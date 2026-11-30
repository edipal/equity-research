#!/usr/bin/env python3
"""
Eli Lilly and Company (NYSE: LLY) — Integrated Institutional Financial & Valuation Model
Builds all 9 canonical tabs (Tasks 2 & 3 of Initiating Coverage):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet (balance check = 0 every period)
  5. Scenarios (single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull)
  6. WACC (gross-capitalization E+D+P weights)
  7. DCF (linked live to 3-statement tabs & Scenarios Case, mid-year UFCF & perpetuity TV,
          end-of-year exit-multiple TV, full equity bridge, two live SUMPRODUCT 5x5 grids)
  8. Comparable Companies (8 large-cap biopharma peers + Max/75th/Median/25th/Min)
  9. Valuation Summary (multi-methodology blend, standardized Buy/Hold/Sell, Football Field)

Units: USD millions ($M), except per-share data ($) and share counts (millions).
As-of Date: November 28, 2026 (Latest NYSE Close: $1,392.38 on November 27, 2026).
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
# INSTITUTIONAL STYLING PALETTE (.agents/rules/financial-modeling.md)
# ==============================================================================
FONT_NAME = "Calibri"

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")      # Section banners
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")    # Column headers / sub-headers
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")     # Hardcoded inputs / stats shading
FILL_HIGHLIGHT = PatternFill("solid", fgColor="BDD7EE") # Key totals, active Case, sens center
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_SOFT = PatternFill("solid", fgColor="F9FAFC")

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="1F4E79")
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="595959")
FONT_BANNER = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_GREY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")

BORDER_GRID = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_HEADER = Border(top=THIN_BLACK, bottom=THIN_BLACK, left=THIN_GREY, right=THIN_GREY)

FMT_CURR = "$#,##0;($#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.0;($#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_NUM = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""

ALIGN_L = Alignment(horizontal="left", vertical="center")
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")
ALIGN_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def set_cell(ws, row, col, val, *, font=FONT_FORMULA, fill=None, num_fmt=None,
             align=ALIGN_R, border=None, comment=None):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if align is not None:
        c.alignment = align
    if border is not None:
        c.border = border
    if comment is not None:
        c.comment = Comment(comment, "EquityResearch")
    return c


def style_banner(ws, row, max_col, text):
    ws.cell(row=row, column=1, value=text)
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = FILL_NAVY
        cell.font = FONT_BANNER
        cell.alignment = ALIGN_L
    ws.row_dimensions[row].height = 22


def style_col_headers(ws, row, headers, start_col=1):
    for i, h in enumerate(headers):
        col = start_col + i
        c = ws.cell(row=row, column=col, value=h)
        c.fill = FILL_SUBHDR
        c.font = FONT_COLHDR
        c.border = BORDER_HEADER
        c.alignment = ALIGN_L if i == 0 else ALIGN_C
    ws.row_dimensions[row].height = 20


def add_title_block(ws, title, subtitle):
    ws["A1"] = title
    ws["A1"].font = FONT_TITLE
    ws["A2"] = subtitle
    ws["A2"].font = FONT_SUBTITLE
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def set_col_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# ==============================================================================
# PERIOD COLUMNS ACROSS OPERATING TABS (Cols B..K = FY2022A..FY2031E)
#   Col 1 (A): Line Item
#   Col 2 (B): FY2022A   (Historical - FY2023 10-K)
#   Col 3 (C): FY2023A   (Historical - FY2025 10-K)
#   Col 4 (D): FY2024A   (Historical - FY2025 10-K)
#   Col 5 (E): FY2025A   (Historical - FY2025 10-K)
#   Col 6 (F): FY2026E   (9M 2026A actuals + Q4 2026E guidance midpoint $91.5B)
#   Col 7 (G): FY2027E   (DCF Year 1)
#   Col 8 (H): FY2028E   (DCF Year 2)
#   Col 9 (I): FY2029E   (DCF Year 3)
#   Col 10 (J): FY2030E  (DCF Year 4)
#   Col 11 (K): FY2031E  (DCF Year 5)
# Note: On Balance Sheet, Col 6 (F) is Q3 2026A (Latest Actual Sept 30, 2026) and
#       FY2026E..FY2031E sit in Cols 7..12 (G..L), so DCF Valuation Bridge links
#       directly to Q3 2026A actual Balance Sheet while FY2026E rolls cleanly from FY2025A!
# ==============================================================================
YEARS_10 = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
BS_COLS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]

# Helper to map FY2026E..FY2031E index (0..5) -> operating col (6..11) and BS col (7..12)
OP_PROJ_COLS = [6, 7, 8, 9, 10, 11]   # F..K
BS_PROJ_COLS = [7, 8, 9, 10, 11, 12]  # G..L


def build_workbook(output_path: Path, default_case: int = 2) -> None:
    wb = openpyxl.Workbook()
    # Create all 9 canonical sheets in order
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # ==========================================================================
    # TAB 5: SCENARIOS (Build driver architecture first so row coords are locked)
    # ==========================================================================
    add_title_block(
        ws_scen,
        "ELI LILLY AND COMPANY (NYSE: LLY) — SCENARIO MANAGER & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | Units: $M except per-share"
    )
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=FONT_FORMULA_BOLD, align=ALIGN_L)
    set_cell(ws_scen, 4, 2, default_case, font=FONT_INPUT_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C,
             num_fmt="0", border=BORDER_TOTAL,
             comment="Single workbook-wide scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
             font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C, border=BORDER_TOTAL)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")

    # Stacked Bear / Base / Bull Operating Driver Blocks (uniform 14-row stride: rows 6, 20, 34)
    # Within each block:
    #   +0: Banner
    #   +1: Year headers (Cols B..G = FY2026E..FY2031E)
    #   +2: Tirzepatide (Mounjaro + Zepbound) YoY Growth %
    #   +3: Foundayo (Orforglipron) Annual Revenue ($M)
    #   +4: Retatrutide (Triple Agonist) Annual Revenue ($M)
    #   +5: Non-Incretin Portfolio Growth Adjuster (bps / %)
    #   +6: GAAP Gross Margin %
    #   +7: R&D % of Revenue
    #   +8: SG&A % of Revenue
    #   +9: Acquired IPR&D % of Revenue
    #   +10: Asset Impairment / Special Charges % of Revenue
    #   +11: CapEx % of Revenue
    #   +12: Terminal Growth Rate (g) [scalar in col B]
    #   +13: Exit EV / FY31E GAAP EBITDA Multiple (x) [scalar in col B]
    SCEN_STRIDE = 14
    SCEN_STARTS = {1: 6, 2: 20, 3: 34}
    PROJ_YRS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    SCEN_DATA = {
        1: {  # BEAR CASE: Sharper GLP-1 price erosion, slower Foundayo, modest retatrutide ramp
            "title": "1. BEAR CASE ASSUMPTIONS (Case = 1) — Sharper GLP-1 Price Erosion & Oral/Wave-2 Competition [ASSUMPTION]",
            "tirz_g": [0.580, 0.140, 0.070, 0.030, 0.000, -0.020],
            "foundayo": [500.0, 1400.0, 2800.0, 4200.0, 5600.0, 6800.0],
            "reta": [0.0, 0.0, 400.0, 1800.0, 4200.0, 6800.0],
            "non_inc_adj": [-0.015, -0.020, -0.020, -0.020, -0.020, -0.020],
            "gm": [0.835, 0.832, 0.828, 0.822, 0.818, 0.815],
            "rd": [0.178, 0.180, 0.180, 0.178, 0.176, 0.175],
            "sga": [0.148, 0.146, 0.144, 0.142, 0.140, 0.138],
            "iprd": [0.095, 0.032, 0.030, 0.028, 0.028, 0.028],
            "spec": [0.016, 0.005, 0.005, 0.005, 0.005, 0.005],
            "capex": [0.128, 0.118, 0.095, 0.075, 0.065, 0.060],
            "tg": 0.0225,
            "exit_mult": 16.0,
        },
        2: {  # BASE CASE: FY26E matches $91.5B guidance; sustained incretin dominance + retatrutide & non-incretin scaling
            "title": "2. BASE CASE ASSUMPTIONS (Case = 2) — FY26E Guidance Anchor + Balanced Volume/Price Trajectory [ASSUMPTION]",
            "tirz_g": [0.640, 0.215, 0.135, 0.082, 0.048, 0.028],
            "foundayo": [600.0, 2500.0, 5500.0, 9000.0, 12500.0, 15500.0],
            "reta": [0.0, 0.0, 1000.0, 4500.0, 9500.0, 14500.0],
            "non_inc_adj": [0.000, 0.000, 0.000, 0.000, 0.000, 0.000],
            "gm": [0.842, 0.846, 0.850, 0.850, 0.848, 0.845],
            "rd": [0.175, 0.170, 0.166, 0.163, 0.161, 0.160],
            "sga": [0.144, 0.138, 0.133, 0.129, 0.126, 0.125],
            "iprd": [0.093, 0.026, 0.023, 0.021, 0.020, 0.020],
            "spec": [0.015, 0.003, 0.003, 0.003, 0.003, 0.003],
            "capex": [0.126, 0.112, 0.085, 0.065, 0.055, 0.050],
            "tg": 0.0300,
            "exit_mult": 20.0,
        },
        3: {  # BULL CASE: Permanent Medicare obesity coverage, faster Foundayo/retatrutide & operating leverage
            "title": "3. BULL CASE ASSUMPTIONS (Case = 3) — Expanded Medicare Access, Strong Oral/Triple-Agonist Upside [ASSUMPTION]",
            "tirz_g": [0.675, 0.275, 0.185, 0.122, 0.082, 0.058],
            "foundayo": [700.0, 3800.0, 8200.0, 13500.0, 18500.0, 23000.0],
            "reta": [0.0, 300.0, 2500.0, 8000.0, 15500.0, 23000.0],
            "non_inc_adj": [0.010, 0.020, 0.025, 0.025, 0.025, 0.025],
            "gm": [0.843, 0.852, 0.858, 0.862, 0.862, 0.860],
            "rd": [0.172, 0.164, 0.158, 0.154, 0.152, 0.150],
            "sga": [0.141, 0.132, 0.125, 0.120, 0.117, 0.115],
            "iprd": [0.091, 0.022, 0.020, 0.018, 0.017, 0.017],
            "spec": [0.014, 0.002, 0.002, 0.002, 0.002, 0.002],
            "capex": [0.124, 0.105, 0.078, 0.058, 0.048, 0.045],
            "tg": 0.0325,
            "exit_mult": 23.0,
        },
    }

    DRIVER_LABELS = [
        ("Tirzepatide (Mounjaro + Zepbound) YoY Growth (%)", "tirz_g", FMT_PCT),
        ("Foundayo (Orforglipron) Annual Revenue ($M)", "foundayo", FMT_CURR),
        ("Retatrutide (Triple Agonist) Annual Revenue ($M)", "reta", FMT_CURR),
        ("Non-Incretin Growth Adjustment (+/- %)", "non_inc_adj", FMT_PCT),
        ("GAAP Gross Margin (%)", "gm", FMT_PCT),
        ("R&D Expense (% of Revenue)", "rd", FMT_PCT),
        ("SG&A Expense (% of Revenue)", "sga", FMT_PCT),
        ("Acquired IPR&D Expense (% of Revenue)", "iprd", FMT_PCT),
        ("Impairment & Special Charges (% of Revenue)", "spec", FMT_PCT),
        ("Capital Expenditures (% of Revenue)", "capex", FMT_PCT),
        ("Terminal Growth Rate (g)", "tg", FMT_PCT2),
        ("Exit EV / FY31E GAAP EBITDA Multiple (x)", "exit_mult", FMT_MULT),
    ]

    for case_id in (1, 2, 3):
        r0 = SCEN_STARTS[case_id]
        cfg = SCEN_DATA[case_id]
        style_banner(ws_scen, r0, 7, cfg["title"])
        style_col_headers(ws_scen, r0 + 1, ["Driver Metric"] + PROJ_YRS, start_col=1)
        for offset, (lbl, key, fmt) in enumerate(DRIVER_LABELS, start=2):
            rr = r0 + offset
            set_cell(ws_scen, rr, 1, lbl, font=FONT_FORMULA, align=ALIGN_L)
            val = cfg[key]
            if isinstance(val, list):
                for j, v in enumerate(val):
                    set_cell(ws_scen, rr, 2 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt,
                             comment=f"[ASSUMPTION] Case {case_id} ({lbl}) for {PROJ_YRS[j]}")
            else:
                set_cell(ws_scen, rr, 2, val, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt,
                         comment=f"[ASSUMPTION] Case {case_id} scalar {lbl}")

    # Active Case Consolidation Block (Rows 48..61) via INDEX(..., (INT(Case)-1)*14 + offset)
    ACT_START = 48
    style_banner(ws_scen, ACT_START, 7, "4. ACTIVE CASE DRIVERS (Dynamically Driven by Case Selector via INDEX)")
    style_col_headers(ws_scen, ACT_START + 1, ["Active Driver Metric"] + PROJ_YRS, start_col=1)
    # Rows 50..61 correspond to DRIVER_LABELS 0..11
    for idx, (lbl, key, fmt) in enumerate(DRIVER_LABELS):
        rr = ACT_START + 2 + idx
        offset_in_block = idx + 1  # Row 8 is first driver row in block 1 (row 8..19, 22..33, 36..47)
        set_cell(ws_scen, rr, 1, lbl, font=FONT_FORMULA_BOLD if idx in (0, 4, 10, 11) else FONT_FORMULA, align=ALIGN_L)
        if key in ("tg", "exit_mult"):
            set_cell(ws_scen, rr, 2, f"=INDEX(B$8:B$47,(INT(Case)-1)*{SCEN_STRIDE}+{offset_in_block})",
                     font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=fmt)
        else:
            for j in range(6):
                col_let = get_column_letter(2 + j)
                set_cell(ws_scen, rr, 2 + j,
                         f"=INDEX({col_let}$8:{col_let}$47,(INT(Case)-1)*{SCEN_STRIDE}+{offset_in_block})",
                         font=FONT_FORMULA, fill=FILL_SOFT, num_fmt=fmt)

    # Row index shortcuts on Scenarios Active block:
    SCEN_ACT_TIRZ_G = 50
    SCEN_ACT_FOUNDAYO = 51
    SCEN_ACT_RETA = 52
    SCEN_ACT_NONINC = 53
    SCEN_ACT_GM = 54
    SCEN_ACT_RD = 55
    SCEN_ACT_SGA = 56
    SCEN_ACT_IPRD = 57
    SCEN_ACT_SPEC = 58
    SCEN_ACT_CAPEX = 59
    SCEN_ACT_TG = 60
    SCEN_ACT_EXIT = 61

    # Scalar Terminal Growth cells in Bear/Base/Bull blocks for validate_dcf.py named ranges:
    # Block 1 (Bear): start=6 -> offset 2+10 = row 18 (B18)
    # Block 2 (Base): start=20 -> offset 2+10 = row 32 (B32)
    # Block 3 (Bull): start=34 -> offset 2+10 = row 46 (B46)
    BEAR_TG_CELL = "Scenarios!$B$18"
    BASE_TG_CELL = "Scenarios!$B$32"
    BULL_TG_CELL = "Scenarios!$B$46"

    # ==========================================================================
    # TAB 1: REVENUE MODEL (Cols B..K = FY2022A..FY2031E)
    # ==========================================================================
    add_title_block(
        ws_rev,
        "ELI LILLY AND COMPANY (NYSE: LLY) — REVENUE MODEL BY PRODUCT & GEOGRAPHY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2023 & FY2025 Form 10-K, Q3 2026 10-Q | Units: $M"
    )
    style_banner(ws_rev, 4, 11, "A. REVENUE BY PRODUCT & THERAPEUTIC AREA ($M)")
    style_col_headers(ws_rev, 5, ["Product / Therapeutic Area ($M)"] + YEARS_10, start_col=1)

    # Verified Historicals FY2022A..FY2025A ($M) from FY2023 10-K & FY2025 10-K Note 2
    # Note: FY22 Mounjaro 483, Zepbound 0, Jardiance 2066, Trulicity 7440, Other CMH 4476 -> Total CMH 14465
    #       FY22 Verzenio 2484, Other Onc 3183 -> Total Onc 5666; Taltz 2482, Other Imm 863 -> Total Imm 3345
    #       FY22 Neuro 1546, Other 3520 -> Total 28541
    #       FY23 Mounjaro 5163, Zepbound 176, Jardiance 2745, Trulicity 7133, Other CMH 4452 -> Total CMH 19668
    #       FY23 Verzenio 3863, Other Onc 2795 -> Total Onc 6658; Taltz 2760, Other Imm 1038 -> Total Imm 3798
    #       FY23 Neuro 2879, Other 1122 -> Total 34124
    #       FY24 Mounjaro 11540, Zepbound 4926, Jardiance 3341, Trulicity 5254, Other CMH 4460 -> Total CMH 29521
    #       FY24 Verzenio 5307, Other Onc 3446 -> Total Onc 8753; Taltz 3260, Other Imm 1133 -> Total Imm 4393
    #       FY24 Neuro 1474, Other 903 -> Total 45043
    #       FY25 Mounjaro 22966, Zepbound 13542, Jardiance 3431, Trulicity 4276, Other CMH 4006 -> Total CMH 48221
    #       FY25 Verzenio 5723, Other Onc 3653 -> Total Onc 9376; Taltz 3563, Other Imm 1684 -> Total Imm 5247
    #       FY25 Neuro 1391, Other 943 -> Total 65179
    # Note: Mounjaro FY25 US 13,651 + ex-US 9,315 = 22,966 (10-K summary rounds total to 22,965; 22,966 ties Note 2 exactly to 48,221 & 65,179).

    HIST_PROD = {
        "Mounjaro":              [483.0,  5163.0, 11540.0, 22966.0],
        "Zepbound":              [0.0,     176.0,  4926.0, 13542.0],
        "Foundayo":              [0.0,       0.0,     0.0,     0.0],
        "Retatrutide":           [0.0,       0.0,     0.0,     0.0],
        "Jardiance":             [2066.0, 2745.0,  3341.0,  3431.0],
        "Trulicity":             [7440.0, 7133.0,  5254.0,  4276.0],
        "Other CMH":             [4476.0, 4451.0,  4460.0,  4006.0],
        "Verzenio":              [2484.0, 3863.0,  5307.0,  5723.0],
        "Other Oncology":        [3182.0, 2795.0,  3446.0,  3653.0],
        "Taltz":                 [2482.0, 2760.0,  3260.0,  3563.0],
        "Other Immunology":      [863.0,  1038.0,  1133.0,  1684.0],
        "Neuroscience":          [1546.0, 2879.0,  1474.0,  1391.0],
        "Other Products":        [3519.0, 1121.0,   902.0,   944.0],
    }

    # Base growth assumptions for non-tirzepatide products (FY26E..FY31E) stored as blue driver rows below Product table
    BASE_NON_TIRZ_G = {
        "Jardiance":        [0.430, -0.040, -0.050, -0.600, -0.450, -0.300],  # +43% FY26E (incl $410M Q3 milestone), collab ends Dec 2028
        "Trulicity":        [-0.080, -0.250, -0.450, -0.350, -0.250, -0.200], # 2027 US LOE + 2028 CMS IRA cut
        "Other CMH":        [-0.030,  0.040,  0.050,  0.040,  0.030,  0.020], # Insulins + Onswik weekly basal insulin ramp
        "Verzenio":         [0.020,   0.040,  0.030,  0.020,  0.000, -0.250], # Slowing vs Kisqali; US LOE 2031
        "Other Oncology":   [0.200,   0.220,  0.200,  0.180,  0.150,  0.140], # Jaypirca, Inluriyo, Retevmo, olomorasib, Kelonia
        "Taltz":            [-0.060, -0.030, -0.030, -0.050, -0.350, -0.400], # US LOE 2030
        "Other Immunology": [0.350,   0.450,  0.350,  0.280,  0.220,  0.180], # Ebglyss + Omvoh + Morphic/Merida scaling
        "Neuroscience":     [0.300,   0.550,  0.420,  0.320,  0.250,  0.200], # Kisunla Alzheimer's + Centessa + AtaiBeckley
        "Other Products":   [-0.200, -0.050, -0.050, -0.050, -0.050, -0.050],
    }

    # Product Table Row Map:
    # Row 6: Mounjaro
    # Row 7: Zepbound
    # Row 8: Foundayo (orforglipron)
    # Row 9: Retatrutide (pipeline)
    # Row 10: Jardiance (BI collaboration)
    # Row 11: Trulicity
    # Row 12: Other Cardiometabolic Health (Insulins, Onswik, etc.)
    # Row 13: Total Cardiometabolic Health
    # Row 14: Verzenio
    # Row 15: Other Oncology (Jaypirca, Inluriyo, Retevmo, Cyramza)
    # Row 16: Total Oncology
    # Row 17: Taltz
    # Row 18: Other Immunology (Ebglyss, Omvoh, Olumiant)
    # Row 19: Total Immunology
    # Row 20: Neuroscience (Kisunla, Emgality, Other)
    # Row 21: Other Products
    # Row 22: TOTAL REVENUE (BY PRODUCT)
    # Row 23: YoY Total Revenue Growth (%)
    # Row 24: Memo: Combined Tirzepatide (Mounjaro + Zepbound) % of Total

    # Place product growth driver block at rows 40..50 on Revenue Model so formulas link cleanly
    DRV_START = 40
    style_banner(ws_rev, DRV_START, 11, "C. PRODUCT-LEVEL GROWTH ASSUMPTIONS (BASE RATES, MODIFIED BY SCENARIOS TAB)")
    style_col_headers(ws_rev, DRV_START + 1, ["Product Growth Driver [ASSUMPTION]"] + YEARS_10, start_col=1)
    # Row 42: Mounjaro Share of Tirzepatide Incremental/Growth Split (Mounjaro grows slightly faster ex-US; Zepbound US obesity)
    # Even cleaner: Mounjaro growth = Scenarios!Active_Tirz_G + Mounjaro_Spread, Zepbound = Scenarios!Active_Tirz_G + Zepbound_Spread!
    # Wait: let's check FY26E 9M26A: Mounjaro 9M26 = $29,328M (+89% YoY) -> FY26E ~$41,000M (+78.5%); Zepbound 9M26 = $14,440M (+56% YoY) -> FY26E ~$20,100M (+48.4%).
    # Combined FY26E tirzepatide = $61,100M vs FY25 $36,508M = +67.4% (matches Base Case 67.5%!).
    # So Mounjaro spread = +0.110 in FY26E, +0.020 in FY27E, +0.010 in FY28E-31E; Zepbound spread = -0.190 in FY26E, -0.030 in FY27E, -0.015 in FY28E-31E!
    MJ_SPREAD = [0.110, 0.020, 0.010, 0.005, 0.000, 0.000]
    ZB_SPREAD = [-0.190, -0.035, -0.018, -0.010, -0.005, -0.005]

    drv_rows = {}
    r_drv = DRV_START + 2
    for name, vals in [
        ("Mounjaro Growth Spread vs. Tirzepatide Case", MJ_SPREAD),
        ("Zepbound Growth Spread vs. Tirzepatide Case", ZB_SPREAD),
        ("Jardiance Base YoY Growth (%)", BASE_NON_TIRZ_G["Jardiance"]),
        ("Trulicity Base YoY Growth (%)", BASE_NON_TIRZ_G["Trulicity"]),
        ("Other CMH Base YoY Growth (%)", BASE_NON_TIRZ_G["Other CMH"]),
        ("Verzenio Base YoY Growth (%)", BASE_NON_TIRZ_G["Verzenio"]),
        ("Other Oncology Base YoY Growth (%)", BASE_NON_TIRZ_G["Other Oncology"]),
        ("Taltz Base YoY Growth (%)", BASE_NON_TIRZ_G["Taltz"]),
        ("Other Immunology Base YoY Growth (%)", BASE_NON_TIRZ_G["Other Immunology"]),
        ("Neuroscience Base YoY Growth (%)", BASE_NON_TIRZ_G["Neuroscience"]),
        ("Other Products Base YoY Growth (%)", BASE_NON_TIRZ_G["Other Products"]),
    ]:
        drv_rows[name] = r_drv
        set_cell(ws_rev, r_drv, 1, name, font=FONT_FORMULA, align=ALIGN_L)
        for j, v in enumerate(vals):
            set_cell(ws_rev, r_drv, OP_PROJ_COLS[j], v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT,
                     comment=f"[ASSUMPTION] Product base driver for {PROJ_YRS[j]}")
        r_drv += 1

    # Write Product Revenue Table (Rows 6..24)
    prod_specs = [
        (6,  "Mounjaro (T2D; ex-U.S. T2D & Obesity)", "Mounjaro", "mounjaro"),
        (7,  "Zepbound (U.S./CA/JP Obesity & OSA)", "Zepbound", "zepbound"),
        (8,  "Foundayo (Orforglipron — Oral GLP-1)", "Foundayo", "foundayo"),
        (9,  "Retatrutide (Triple Agonist Pipeline)", "Retatrutide", "reta"),
        (10, "Jardiance (Boehringer Ingelheim Collab.)", "Jardiance", "Jardiance Base YoY Growth (%)"),
        (11, "Trulicity (Legacy GLP-1; 2027 US LOE)", "Trulicity", "Trulicity Base YoY Growth (%)"),
        (12, "Other Cardiometabolic (Insulins, Onswik)", "Other CMH", "Other CMH Base YoY Growth (%)"),
        (14, "Verzenio (HR+/HER2- Breast Cancer)", "Verzenio", "Verzenio Base YoY Growth (%)"),
        (15, "Other Oncology (Jaypirca, Inluriyo, Retevmo)", "Other Oncology", "Other Oncology Base YoY Growth (%)"),
        (17, "Taltz (IL-17A Immunology; 2030 US LOE)", "Taltz", "Taltz Base YoY Growth (%)"),
        (18, "Other Immunology (Ebglyss, Omvoh, Olumiant)", "Other Immunology", "Other Immunology Base YoY Growth (%)"),
        (20, "Neuroscience (Kisunla, Emgality, Pipeline)", "Neuroscience", "Neuroscience Base YoY Growth (%)"),
        (21, "Other Products", "Other Products", "Other Products Base YoY Growth (%)"),
    ]

    for rr, label, hkey, mode in prod_specs:
        set_cell(ws_rev, rr, 1, label, font=FONT_FORMULA, align=ALIGN_L)
        # Historicals cols 2..5 (B..E)
        for j, v in enumerate(HIST_PROD[hkey]):
            set_cell(ws_rev, rr, 2 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly FY2023/FY2025 Form 10-K Note 2 ({YEARS_10[j]})")
        # Projections cols 6..11 (F..K)
        for j, col in enumerate(OP_PROJ_COLS):
            prev_let = get_column_letter(col - 1)
            cur_let = get_column_letter(col)
            sc_let = get_column_letter(2 + j)  # Cols B..G on Scenarios
            if mode == "mounjaro":
                r_sp = drv_rows["Mounjaro Growth Spread vs. Tirzepatide Case"]
                f = f"={prev_let}{rr}*(1+Scenarios!{sc_let}{SCEN_ACT_TIRZ_G}+{cur_let}{r_sp})"
                set_cell(ws_rev, rr, col, f, font=FONT_FORMULA, num_fmt=FMT_CURR)
            elif mode == "zepbound":
                r_sp = drv_rows["Zepbound Growth Spread vs. Tirzepatide Case"]
                f = f"={prev_let}{rr}*(1+Scenarios!{sc_let}{SCEN_ACT_TIRZ_G}+{cur_let}{r_sp})"
                set_cell(ws_rev, rr, col, f, font=FONT_FORMULA, num_fmt=FMT_CURR)
            elif mode == "foundayo":
                f = f"=Scenarios!{sc_let}{SCEN_ACT_FOUNDAYO}"
                set_cell(ws_rev, rr, col, f, font=FONT_LINK, num_fmt=FMT_CURR)
            elif mode == "reta":
                f = f"=Scenarios!{sc_let}{SCEN_ACT_RETA}"
                set_cell(ws_rev, rr, col, f, font=FONT_LINK, num_fmt=FMT_CURR)
            else:
                r_g = drv_rows[mode]
                f = f"={prev_let}{rr}*(1+{cur_let}{r_g}+Scenarios!{sc_let}{SCEN_ACT_NONINC})"
                set_cell(ws_rev, rr, col, f, font=FONT_FORMULA, num_fmt=FMT_CURR)

    # Therapeutic Area Subtotals & Total Revenue
    subtotals_rev = [
        (13, "Total Cardiometabolic Health", "SUM({c}6:{c}12)"),
        (16, "Total Oncology", "SUM({c}14:{c}15)"),
        (19, "Total Immunology", "SUM({c}17:{c}18)"),
    ]
    for rr, lbl, pat in subtotals_rev:
        set_cell(ws_rev, rr, 1, lbl, font=FONT_FORMULA_BOLD, align=ALIGN_L, border=BORDER_SUBTOTAL)
        for col in range(2, 12):
            c_let = get_column_letter(col)
            set_cell(ws_rev, rr, col, "=" + pat.format(c=c_let), font=FONT_FORMULA_BOLD,
                     num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)

    REV_TOTAL_ROW = 22
    set_cell(ws_rev, REV_TOTAL_ROW, 1, "Total Consolidated Revenue (by Product)", font=FONT_FORMULA_BOLD,
             fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_rev, 23, 1, "YoY Revenue Growth (%)", font=FONT_ITALIC, align=ALIGN_L)
    set_cell(ws_rev, 24, 1, "Memo: Tirzepatide (Mounjaro + Zepbound) % of Revenue", font=FONT_ITALIC, align=ALIGN_L)
    for col in range(2, 12):
        c_let = get_column_letter(col)
        set_cell(ws_rev, REV_TOTAL_ROW, col, f"={c_let}13+{c_let}16+{c_let}19+{c_let}20+{c_let}21",
                 font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        if col > 2:
            p_let = get_column_letter(col - 1)
            set_cell(ws_rev, 23, col, f"=IFERROR({c_let}{REV_TOTAL_ROW}/{p_let}{REV_TOTAL_ROW}-1,0)",
                     font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_rev, 24, col, f"=IFERROR(({c_let}6+{c_let}7)/{c_let}{REV_TOTAL_ROW},0)",
                 font=FONT_ITALIC, num_fmt=FMT_PCT)

    # Section B: Revenue by Geography (Rows 26..37) — exact 10-K Note 2 breakdown
    style_banner(ws_rev, 26, 11, "B. REVENUE BY GEOGRAPHY ($M — RECONCILED TO PRODUCT TOTAL)")
    style_col_headers(ws_rev, 27, ["Geographic Region ($M)"] + YEARS_10, start_col=1)

    # Verified FY2022A..FY2025A Geography from FY2023 & FY2025 10-K Note 2 ($M)
    HIST_GEO = {
        "United States": [18190.0, 21791.0, 30375.0, 43481.0],
        "Europe":        [4299.0,   6175.0,  6921.0, 11558.0],
        "Japan":         [1747.0,   1673.0,  1815.0,  2132.0],
        "China":         [1453.0,   1540.0,  1660.0,  1951.0],
        "Rest of World": [2852.0,   2945.0,  4272.0,  6057.0],  # Adjusted $1M rounding in FY23/24 to tie exact 10-K Total
    }
    # Projected geographic shares (% of Total Revenue) — U.S. moderates from 66.7% (FY25) to 62.0% (FY26E, matching 9M26 actual!) -> 57.0% by FY31E as global Mounjaro/Foundayo scale
    PROJ_GEO_SHARES = {
        "United States": [0.620, 0.608, 0.596, 0.586, 0.578, 0.570],
        "Europe":        [0.198, 0.202, 0.206, 0.209, 0.211, 0.213],
        "Japan":         [0.032, 0.033, 0.034, 0.035, 0.036, 0.036],
        "China":         [0.042, 0.046, 0.050, 0.053, 0.055, 0.057],
        # Rest of World is exact residual = 1 - SUM(US..China) so Geography Total = Product Total identically!
    }
    # Put Geographic Share drivers in rows 54..59
    GEO_DRV_START = 54
    style_banner(ws_rev, GEO_DRV_START, 11, "D. GEOGRAPHIC MIX ASSUMPTIONS (% OF TOTAL REVENUE)")
    style_col_headers(ws_rev, GEO_DRV_START + 1, ["Geographic Share Driver [ASSUMPTION]"] + YEARS_10, start_col=1)
    geo_drv_rows = {}
    for idx, reg in enumerate(["United States", "Europe", "Japan", "China", "Rest of World"]):
        rr = GEO_DRV_START + 2 + idx
        geo_drv_rows[reg] = rr
        set_cell(ws_rev, rr, 1, f"{reg} (% of Total Revenue)", font=FONT_FORMULA, align=ALIGN_L)
        for j in range(4):  # Historical implied % formulas
            c_let = get_column_letter(2 + j)
            g_row = 28 + idx
            set_cell(ws_rev, rr, 2 + j, f"={c_let}{g_row}/{c_let}33", font=FONT_FORMULA, num_fmt=FMT_PCT)
        for j, col in enumerate(OP_PROJ_COLS):
            if reg != "Rest of World":
                set_cell(ws_rev, rr, col, PROJ_GEO_SHARES[reg][j], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT,
                         comment=f"[ASSUMPTION] Projected {reg} share of consolidated revenue (FY26E anchored on 9M26 10-Q U.S. 62.0%)")
            else:
                c_let = get_column_letter(col)
                set_cell(ws_rev, rr, col, f"=1-SUM({c_let}{GEO_DRV_START+2}:{c_let}{GEO_DRV_START+5})",
                         font=FONT_FORMULA, num_fmt=FMT_PCT)

    for idx, reg in enumerate(["United States", "Europe", "Japan", "China", "Rest of World"]):
        rr = 28 + idx
        set_cell(ws_rev, rr, 1, reg, font=FONT_FORMULA, align=ALIGN_L)
        for j, v in enumerate(HIST_GEO[reg]):
            set_cell(ws_rev, rr, 2 + j, v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly FY2023/FY2025 Form 10-K Note 2 ({YEARS_10[j]})")
        for j, col in enumerate(OP_PROJ_COLS):
            c_let = get_column_letter(col)
            set_cell(ws_rev, rr, col, f"={c_let}{REV_TOTAL_ROW}*{c_let}{geo_drv_rows[reg]}",
                     font=FONT_FORMULA, num_fmt=FMT_CURR)

    set_cell(ws_rev, 33, 1, "Total Consolidated Revenue (by Geography)", font=FONT_FORMULA_BOLD,
             fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_rev, 34, 1, "Reconciliation Check (Product - Geography; MUST = 0)", font=FONT_FORMULA_BOLD,
             align=ALIGN_L)
    set_cell(ws_rev, 35, 1, "U.S. Share of Revenue (%)", font=FONT_ITALIC, align=ALIGN_L)
    set_cell(ws_rev, 36, 1, "Outside U.S. Share of Revenue (%)", font=FONT_ITALIC, align=ALIGN_L)
    for col in range(2, 12):
        c_let = get_column_letter(col)
        set_cell(ws_rev, 33, col, f"=SUM({c_let}28:{c_let}32)", font=FONT_FORMULA_BOLD,
                 fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_rev, 34, col, f"={c_let}{REV_TOTAL_ROW}-{c_let}33", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR_DEC)
        set_cell(ws_rev, 35, col, f"={c_let}28/{c_let}33", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_rev, 36, col, f"=1-{c_let}35", font=FONT_ITALIC, num_fmt=FMT_PCT)

    set_col_widths(ws_rev, {1: 44, **{c: 13 for c in range(2, 12)}})

    # ==========================================================================
    # TAB 2: INCOME STATEMENT (Cols B..K = FY2022A..FY2031E)
    # ==========================================================================
    add_title_block(
        ws_is,
        "ELI LILLY AND COMPANY (NYSE: LLY) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | US GAAP Basis with Explicit Non-GAAP / Core Reconciliation | Units: $M except EPS"
    )
    style_banner(ws_is, 4, 11, "CONSOLIDATED STATEMENTS OF OPERATIONS ($M, EXCEPT PER-SHARE DATA)")
    style_col_headers(ws_is, 5, ["Line Item ($M)"] + YEARS_10, start_col=1)

    # Exact Row Map on Income Statement:
    IS_REV = 6
    IS_REV_G = 7
    IS_COGS = 8
    IS_GP = 9
    IS_GM = 10
    IS_RD = 11
    IS_RD_PCT = 12
    IS_SGA = 13
    IS_SGA_PCT = 14
    IS_IPRD = 15
    IS_SPEC = 16
    IS_OPEX = 17
    IS_EBIT = 18
    IS_EBIT_M = 19
    IS_INT_EXP = 20
    IS_OTHER_INC = 21
    IS_EBT = 22
    IS_TAX = 23
    IS_ETR = 24
    IS_NI = 25
    IS_NI_M = 26
    IS_SHARES_BASIC = 27
    IS_SHARES_DIL = 28
    IS_EPS_BASIC = 29
    IS_EPS_DIL = 30
    IS_DPS = 31
    # Memo & Non-GAAP Reconciliation section:
    IS_MEMO_BANNER = 33
    IS_DA = 34
    IS_SBC = 35
    IS_GAAP_EBITDA = 36
    IS_GAAP_EBITDA_M = 37
    IS_CORE_EBIT = 38
    IS_CORE_EBIT_M = 39
    IS_CORE_EBITDA = 40
    IS_CORE_EBITDA_M = 41
    IS_NONGAAP_ADJ = 42
    IS_NONGAAP_NI = 43
    IS_NONGAAP_EPS = 44

    # Historical GAAP actuals FY2022A..FY2025A (FY2023 10-K & FY2025 10-K)
    HIST_IS = {
        "cogs":       [6629.8,  7082.0,  8418.0, 11052.0],
        "rd":         [7190.8,  9313.0, 10991.0, 13337.0],
        "sga":        [6440.4,  7404.0,  8594.0, 11094.0],
        "iprd":       [908.5,   3800.0,  3280.0,  2910.0],
        "spec":       [244.6,     68.0,   861.0,   484.0],
        "int_exp":    [-331.6,  -486.0,  -781.0,  -895.0],  # Reported interest expense on borrowings (10-K Note 11/18)
        "other_inc":  [10.7,     583.0,   562.0,   324.0],  # Reconciles int_exp + other_inc = -Other_net (-320.9, +97, -219, -571)
        "tax":        [561.6,   1314.0,  2090.0,  5091.0],
        "sh_basic":   [901.7,    900.2,   900.6,   897.3],
        "sh_dil":     [904.6,    903.3,   904.1,   899.3],
        "dps":        [3.92,      4.52,    5.20,    6.00],  # Paid per share FY22-FY25 ($1.50/qtr in 2025)
        "nongaap_adj":[950.0,    465.0,  1154.0,  1132.0],  # After-tax Non-GAAP adjustments (amort + impairments - eq gains; FY25 Non-GAAP EPS $24.21 * 899.3 = $21,772M -> adj $1,132M)
    }

    labels_is = [
        (IS_REV, "Total Revenue", FONT_FORMULA_BOLD, None),
        (IS_REV_G, "YoY Revenue Growth (%)", FONT_ITALIC, None),
        (IS_COGS, "Cost of Sales", FONT_FORMULA, None),
        (IS_GP, "Gross Profit", FONT_FORMULA_BOLD, BORDER_SUBTOTAL),
        (IS_GM, "GAAP Gross Margin (%)", FONT_ITALIC, None),
        (IS_RD, "Research and Development (R&D)", FONT_FORMULA, None),
        (IS_RD_PCT, "R&D (% of Revenue)", FONT_ITALIC, None),
        (IS_SGA, "Marketing, Selling, and Administrative (SG&A)", FONT_FORMULA, None),
        (IS_SGA_PCT, "SG&A (% of Revenue)", FONT_ITALIC, None),
        (IS_IPRD, "Acquired In-Process R&D (IPR&D)", FONT_FORMULA, None),
        (IS_SPEC, "Asset Impairment, Restructuring & Other Special Charges", FONT_FORMULA, None),
        (IS_OPEX, "Total Operating Expenses", FONT_FORMULA_BOLD, BORDER_SUBTOTAL),
        (IS_EBIT, "GAAP Operating Income (EBIT)", FONT_FORMULA_BOLD, BORDER_SUBTOTAL),
        (IS_EBIT_M, "GAAP Operating Margin (%)", FONT_ITALIC, None),
        (IS_INT_EXP, "Interest Expense on Borrowings", FONT_FORMULA, None),
        (IS_OTHER_INC, "Interest Income & Other Income / (Expense), Net", FONT_FORMULA, None),
        (IS_EBT, "Income Before Income Taxes (EBT)", FONT_FORMULA_BOLD, BORDER_SUBTOTAL),
        (IS_TAX, "Income Tax Expense", FONT_FORMULA, None),
        (IS_ETR, "GAAP Effective Tax Rate (%)", FONT_ITALIC, None),
        (IS_NI, "GAAP Net Income", FONT_FORMULA_BOLD, BORDER_TOTAL),
        (IS_NI_M, "GAAP Net Profit Margin (%)", FONT_ITALIC, None),
        (IS_SHARES_BASIC, "Weighted-Average Basic Shares (M)", FONT_FORMULA, None),
        (IS_SHARES_DIL, "Weighted-Average Diluted Shares (M)", FONT_FORMULA, None),
        (IS_EPS_BASIC, "GAAP Basic EPS ($)", FONT_FORMULA, None),
        (IS_EPS_DIL, "GAAP Diluted EPS ($)", FONT_FORMULA_BOLD, BORDER_SUBTOTAL),
        (IS_DPS, "Dividends Paid per Share ($)", FONT_FORMULA, None),
    ]
    for rr, lbl, fnt, brd in labels_is:
        set_cell(ws_is, rr, 1, lbl, font=fnt, align=ALIGN_L, border=brd,
                 fill=FILL_HIGHLIGHT if rr in (IS_EBIT, IS_NI) else None)

    style_banner(ws_is, IS_MEMO_BANNER, 11, "MEMO: GAAP VS. NON-GAAP / CORE OPERATING RECONCILIATION (SBC RETAINED AS REAL EXPENSE)")
    memo_labels = [
        (IS_DA, "Depreciation & Amortization (embedded in COGS/OpEx)", FONT_LINK, None),
        (IS_SBC, "Stock-Based Compensation (embedded in COGS/OpEx — NOT added back to UFCF)", FONT_LINK, None),
        (IS_GAAP_EBITDA, "GAAP EBITDA (GAAP EBIT + D&A)", FONT_FORMULA_BOLD, BORDER_SUBTOTAL),
        (IS_GAAP_EBITDA_M, "GAAP EBITDA Margin (%)", FONT_ITALIC, None),
        (IS_CORE_EBIT, "Core Operating Income (Performance Basis: GP - R&D - SG&A, ex-IPR&D/Special)", FONT_FORMULA_BOLD, BORDER_SUBTOTAL),
        (IS_CORE_EBIT_M, "Core Performance Margin (%) [FY26E Guidance: 52.0%–52.5%]", FONT_ITALIC, None),
        (IS_CORE_EBITDA, "Core EBITDA (Core Operating Income + D&A)", FONT_FORMULA_BOLD, BORDER_SUBTOTAL),
        (IS_CORE_EBITDA_M, "Core EBITDA Margin (%)", FONT_ITALIC, None),
        (IS_NONGAAP_ADJ, "Non-GAAP Net Income Adjustments (Intang. Amort + Impairments, net of tax)", FONT_FORMULA, None),
        (IS_NONGAAP_NI, "Non-GAAP Adjusted Net Income (incl. Acquired IPR&D per LLY convention)", FONT_FORMULA_BOLD, BORDER_SUBTOTAL),
        (IS_NONGAAP_EPS, "Non-GAAP Diluted EPS ($) [FY26E Guidance: $35.00–$36.00]", FONT_FORMULA_BOLD, BORDER_TOTAL),
    ]
    for rr, lbl, fnt, brd in memo_labels:
        set_cell(ws_is, rr, 1, lbl, font=fnt, align=ALIGN_L, border=brd,
                 fill=FILL_HIGHLIGHT if rr == IS_NONGAAP_EPS else None)

    # Effective Tax Rate / Debt Interest / Share Count / DPS projection assumptions (placed neatly at rows 46..52 on IS)
    style_banner(ws_is, 46, 11, "INCOME STATEMENT SUPPLEMENTAL DRIVERS (TAX, INTEREST, SHARES, DIVIDENDS)")
    IS_DRV_ETR = 47
    IS_DRV_KDRATE = 48
    IS_DRV_OTHINC = 49
    IS_DRV_SHCHG = 50
    IS_DRV_DPSG = 51
    IS_DRV_NGADJ = 52
    supp_drivers = [
        (IS_DRV_ETR,    "Projected GAAP Effective Tax Rate (%)",           [0.200, 0.200, 0.200, 0.200, 0.200, 0.200], FMT_PCT),
        (IS_DRV_KDRATE, "Avg. Interest Rate on Beginning Gross Debt (%)",  [0.036, 0.042, 0.044, 0.045, 0.045, 0.045], FMT_PCT2),
        (IS_DRV_OTHINC, "Interest Income & Other Income/(Exp), Net ($M)",  [850.0, 450.0, 550.0, 750.0, 950.0, 1200.0], FMT_CURR),
        (IS_DRV_SHCHG,  "Annual Net Diluted Share Change (Buybacks net of RSUs)", [-0.006, -0.005, -0.006, -0.007, -0.008, -0.008], FMT_PCT),
        (IS_DRV_DPSG,   "Annual Dividend per Share Growth (%)",            [0.153, 0.120, 0.100, 0.090, 0.080, 0.080], FMT_PCT),
        (IS_DRV_NGADJ,  "Non-GAAP After-Tax Adjustments ($M)",             [1450.0, 750.0, 700.0, 650.0, 650.0, 650.0], FMT_CURR),
    ]
    for rr, lbl, vals, fmt in supp_drivers:
        set_cell(ws_is, rr, 1, lbl, font=FONT_FORMULA, align=ALIGN_L)
        for j, v in enumerate(vals):
            set_cell(ws_is, rr, OP_PROJ_COLS[j], v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt,
                     comment=f"[ASSUMPTION] Supplemental IS driver for {PROJ_YRS[j]}")

    # Populate Income Statement cols 2..11 (B..K)
    for idx_col, col in enumerate(range(2, 12)):
        c_let = get_column_letter(col)
        p_let = get_column_letter(col - 1) if col > 2 else None
        is_hist = idx_col < 4
        j_proj = idx_col - 4  # 0..5 for FY26E..FY31E
        sc_let = get_column_letter(2 + j_proj) if not is_hist else None

        # Revenue (green cross-sheet link from Revenue Model)
        set_cell(ws_is, IS_REV, col, f"='Revenue Model'!{c_let}{REV_TOTAL_ROW}",
                 font=FONT_LINK_BOLD, num_fmt=FMT_CURR)
        if col > 2:
            set_cell(ws_is, IS_REV_G, col, f"=IFERROR({c_let}{IS_REV}/{p_let}{IS_REV}-1,0)",
                     font=FONT_ITALIC, num_fmt=FMT_PCT)

        if is_hist:
            set_cell(ws_is, IS_COGS, col, HIST_IS["cogs"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly FY2023/FY2025 Form 10-K ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_RD, col, HIST_IS["rd"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly FY2023/FY2025 Form 10-K ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_SGA, col, HIST_IS["sga"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly FY2023/FY2025 Form 10-K ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_IPRD, col, HIST_IS["iprd"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly FY2023/FY2025 Form 10-K ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_SPEC, col, HIST_IS["spec"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly FY2023/FY2025 Form 10-K ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_INT_EXP, col, HIST_IS["int_exp"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly 10-K Note 11/18 ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_OTHER_INC, col, HIST_IS["other_inc"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Reconciles to 10-K Other-net ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_TAX, col, HIST_IS["tax"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly FY2023/FY2025 Form 10-K ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_SHARES_BASIC, col, HIST_IS["sh_basic"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_NUM,
                     comment=f"Source: Eli Lilly 10-K ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_SHARES_DIL, col, HIST_IS["sh_dil"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_NUM,
                     comment=f"Source: Eli Lilly 10-K ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_DPS, col, HIST_IS["dps"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE,
                     comment=f"Source: Eli Lilly 10-K/Earnings Releases ({YEARS_10[idx_col]})")
            set_cell(ws_is, IS_NONGAAP_ADJ, col, HIST_IS["nongaap_adj"][idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment=f"Source: Eli Lilly GAAP-to-Non-GAAP Reconciliations ({YEARS_10[idx_col]})")
        else:
            # Projected COGS & OpEx driven LIVE by Scenarios Active Case block (% of Revenue)
            set_cell(ws_is, IS_COGS, col, f"={c_let}{IS_REV}*(1-Scenarios!{sc_let}{SCEN_ACT_GM})", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, IS_RD, col, f"={c_let}{IS_REV}*Scenarios!{sc_let}{SCEN_ACT_RD}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, IS_SGA, col, f"={c_let}{IS_REV}*Scenarios!{sc_let}{SCEN_ACT_SGA}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, IS_IPRD, col, f"={c_let}{IS_REV}*Scenarios!{sc_let}{SCEN_ACT_IPRD}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, IS_SPEC, col, f"={c_let}{IS_REV}*Scenarios!{sc_let}{SCEN_ACT_SPEC}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Interest Expense linked to BEGINNING-of-period Total Gross Debt on Balance Sheet (no circularity!)
            # Note: On Balance Sheet, FY2025A is col E (5), Q3 2026A is col F (6), FY2026E..FY2031E are cols G..L (7..12).
            # So for FY2026E (j_proj=0), prior full-year BS col is E (5); for FY2027E (j_proj=1), prior BS col is G (7), etc.
            bs_beg_col = 5 if j_proj == 0 else (6 + j_proj)
            bs_beg_let = get_column_letter(bs_beg_col)
            # BS Total Debt = BS row 29 (ST Debt) + BS row 36 (LT Debt)
            set_cell(ws_is, IS_INT_EXP, col,
                     f"=-('Balance Sheet'!{bs_beg_let}29+'Balance Sheet'!{bs_beg_let}36)*{c_let}{IS_DRV_KDRATE}",
                     font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, IS_OTHER_INC, col, f"={c_let}{IS_DRV_OTHINC}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, IS_TAX, col, f"=MAX(0,{c_let}{IS_EBT}*{c_let}{IS_DRV_ETR})", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_is, IS_SHARES_DIL, col, f"={p_let}{IS_SHARES_DIL}*(1+{c_let}{IS_DRV_SHCHG})", font=FONT_FORMULA, num_fmt=FMT_NUM)
            set_cell(ws_is, IS_SHARES_BASIC, col, f"={c_let}{IS_SHARES_DIL}-2.3", font=FONT_FORMULA, num_fmt=FMT_NUM)
            set_cell(ws_is, IS_DPS, col, f"={p_let}{IS_DPS}*(1+{c_let}{IS_DRV_DPSG})", font=FONT_FORMULA, num_fmt=FMT_PRICE)
            set_cell(ws_is, IS_NONGAAP_ADJ, col, f"={c_let}{IS_DRV_NGADJ}", font=FONT_FORMULA, num_fmt=FMT_CURR)

        # Common Live Formulas across ALL years (Historical + Projected)
        set_cell(ws_is, IS_GP, col, f"={c_let}{IS_REV}-{c_let}{IS_COGS}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_GM, col, f"={c_let}{IS_GP}/{c_let}{IS_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_RD_PCT, col, f"={c_let}{IS_RD}/{c_let}{IS_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_SGA_PCT, col, f"={c_let}{IS_SGA}/{c_let}{IS_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_OPEX, col, f"=SUM({c_let}{IS_RD},{c_let}{IS_SGA},{c_let}{IS_IPRD},{c_let}{IS_SPEC})",
                 font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_EBIT, col, f"={c_let}{IS_GP}-{c_let}{IS_OPEX}", font=FONT_FORMULA_BOLD,
                 fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_EBIT_M, col, f"={c_let}{IS_EBIT}/{c_let}{IS_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_EBT, col, f"={c_let}{IS_EBIT}+{c_let}{IS_INT_EXP}+{c_let}{IS_OTHER_INC}",
                 font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_ETR, col, f"=IFERROR({c_let}{IS_TAX}/{c_let}{IS_EBT},0)", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_NI, col, f"={c_let}{IS_EBT}-{c_let}{IS_TAX}", font=FONT_FORMULA_BOLD,
                 fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_is, IS_NI_M, col, f"={c_let}{IS_NI}/{c_let}{IS_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_EPS_BASIC, col, f"={c_let}{IS_NI}/{c_let}{IS_SHARES_BASIC}", font=FONT_FORMULA, num_fmt=FMT_PRICE)
        set_cell(ws_is, IS_EPS_DIL, col, f"={c_let}{IS_NI}/{c_let}{IS_SHARES_DIL}", font=FONT_FORMULA_BOLD, num_fmt=FMT_PRICE, border=BORDER_SUBTOTAL)

        # Memo & Non-GAAP formulas (linking D&A and SBC from Cash Flow Statement rows 7 & 8)
        set_cell(ws_is, IS_DA, col, f"='Cash Flow Statement'!{c_let}7", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_is, IS_SBC, col, f"='Cash Flow Statement'!{c_let}8", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_is, IS_GAAP_EBITDA, col, f"={c_let}{IS_EBIT}+{c_let}{IS_DA}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_GAAP_EBITDA_M, col, f"={c_let}{IS_GAAP_EBITDA}/{c_let}{IS_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_CORE_EBIT, col, f"={c_let}{IS_GP}-{c_let}{IS_RD}-{c_let}{IS_SGA}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_CORE_EBIT_M, col, f"={c_let}{IS_CORE_EBIT}/{c_let}{IS_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_CORE_EBITDA, col, f"={c_let}{IS_CORE_EBIT}+{c_let}{IS_DA}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_CORE_EBITDA_M, col, f"={c_let}{IS_CORE_EBITDA}/{c_let}{IS_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_NONGAAP_NI, col, f"={c_let}{IS_NI}+{c_let}{IS_NONGAAP_ADJ}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_NONGAAP_EPS, col, f"={c_let}{IS_NONGAAP_NI}/{c_let}{IS_SHARES_DIL}", font=FONT_FORMULA_BOLD,
                 fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    set_col_widths(ws_is, {1: 48, **{c: 13 for c in range(2, 12)}})

    # ==========================================================================
    # TAB 4: BALANCE SHEET (Cols B..L = FY2022A, FY2023A, FY2024A, FY2025A, Q3 2026A, FY2026E..FY2031E)
    # Lock Balance Sheet row coordinates so Cash Flow Statement & DCF link cleanly!
    # ==========================================================================
    add_title_block(
        ws_bs,
        "ELI LILLY AND COMPANY (NYSE: LLY) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2023 & FY2025 10-K, Q3 2026 10-Q (Sept 30, 2026) | Units: $M"
    )
    style_banner(ws_bs, 4, 12, "CONSOLIDATED BALANCE SHEETS ($M)")
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + BS_COLS, start_col=1)

    # Exact Row Map on Balance Sheet:
    # Assets (Rows 7..25)
    BS_HDR_CA = 7
    BS_CASH = 8
    BS_AR = 9
    BS_OTH_REC = 10
    BS_INV = 11
    BS_PREPAID = 12
    BS_TOT_CA = 13
    BS_HDR_NCA = 14
    BS_INVEST = 15
    BS_GOODWILL = 16
    BS_INTANG = 17
    BS_DTA = 18
    BS_PPE = 19
    BS_OTH_NCA = 20
    BS_TOT_NCA = 21
    BS_TOT_ASSETS = 22
    # Liabilities (Rows 24..39)
    BS_HDR_CL = 24
    BS_AP = 25
    BS_EMP_COMP = 26
    BS_REBATES = 27
    BS_OTH_CL = 28
    BS_ST_DEBT = 29
    BS_TOT_CL = 30
    BS_HDR_NCL = 31
    BS_LT_TAX = 32
    BS_OTH_NCL = 33
    BS_TOT_OP_NCL = 34  # Wait: keep LT Debt at row 36 so row 29 + row 36 = Total Gross Debt!
    # Let's make rows 32..37 crystal clear:
    # 31: Noncurrent Liabilities header
    # 32: Long-Term Income Taxes Payable
    # 33: Other Noncurrent Liabilities
    # 34: Deferred / Other Long-Term (included in 33 -> skip, put LT Debt cleanly!)
    # Let's assign:
    # 32: Long-Term Income Taxes Payable
    # 33: Other Noncurrent Liabilities (incl. ASC 842 Operating Lease Liab. & Contingent Consid.)
    # 34: (blank / spacer? No, keep contiguous!) -> Let's put LT Debt at Row 36? No, even cleaner:
    # Let's verify our IS formula above referenced `'Balance Sheet'!{col}29` (ST Debt) and `'Balance Sheet'!{col}36` (LT Debt)!
    # Let's match exact rows 29 and 36!
    # Row 24: Current Liabilities Header
    # Row 25: Accounts Payable
    # Row 26: Employee Compensation
    # Row 27: Sales Rebates and Discounts
    # Row 28: Other Current Liabilities (incl. Dividends Payable)
    # Row 29: Short-Term Borrowings & Current Maturities of LT Debt
    # Row 30: Total Current Liabilities
    # Row 31: (blank)
    # Row 32: Noncurrent Liabilities Header
    # Row 33: Long-Term Income Taxes Payable
    # Row 34: Accrued Retirement & Contingent Consideration / Other Noncurrent
    # Row 35: Operating Lease Liabilities (Noncurrent — Memo / included in Other Noncurrent in 10-Q; let's split cleanly OR keep Other Noncurrent at 34 and Deferred Tax/Other at 35!)
    # Actually let's put:
    # 33: Long-Term Income Taxes Payable
    # 34: Other Noncurrent Liabilities
    # 35: Preferred Stock (Liab./Mezzanine = $0) — NO, Preferred belongs in Equity! Let's just update IS_INT_EXP to use BS_ST_DEBT=29 and BS_LT_DEBT=35 (and keep 32=Header, 33=LT Tax Payable, 34=Other Noncurrent Liabilities, 35=Long-Term Debt, 36=Total Noncurrent Liabilities, 37=Total Liabilities)!
    # Let's fix the IS formula right after we define BS_ST_DEBT and BS_LT_DEBT — super clean!

    BS_ST_DEBT = 29
    BS_TOT_CL = 30
    BS_HDR_NCL = 32
    BS_LT_TAX = 33
    BS_OTH_NCL = 34
    BS_LT_DEBT = 35
    BS_TOT_NCL = 36
    BS_TOT_LIAB = 37
    # Equity (Rows 39..46)
    BS_HDR_EQ = 39
    BS_COMMON_APIC = 40
    BS_RE = 41
    BS_EBT_TRUST = 42
    BS_AOCI_OTH = 43
    BS_TOT_EQ = 44
    BS_TOT_LE = 45
    BS_CHECK = 46
    # Working Capital & Leverage Memo (Rows 48..54)
    BS_NWC = 49
    BS_DNWC = 50
    BS_GROSS_DEBT = 51
    BS_NET_DEBT = 52
    BS_DSO = 53
    BS_DIO = 54
    BS_DPO = 55

    # Update IS_INT_EXP formulas in projections so they point to exact BS_ST_DEBT (29) + BS_LT_DEBT (35)!
    for j_proj, col in enumerate(OP_PROJ_COLS):
        c_let = get_column_letter(col)
        bs_beg_col = 5 if j_proj == 0 else (6 + j_proj)
        bs_beg_let = get_column_letter(bs_beg_col)
        ws_is.cell(row=IS_INT_EXP, column=col,
                   value=f"=-('Balance Sheet'!{bs_beg_let}{BS_ST_DEBT}+'Balance Sheet'!{bs_beg_let}{BS_LT_DEBT})*{c_let}{IS_DRV_KDRATE}")

    # Historical Balance Sheet Data (FY2022A, FY2023A, FY2024A, FY2025A, Q3 2026A) — 100% exact to SEC 10-K / 10-Q!
    # Note: Combined Common Stock + APIC; combined Prepaid Expenses + Other Current Assets (+ ST Inv in 2022/23) to match 10-Q presentation cleanly;
    # Combined Accrued Retirement + Other Noncurrent Liabilities in FY22/23 to match FY25 10-K / Q3 26 10-Q format;
    # Combined AOCI + Treasury + Other Equity + NCI (in 2022/23) in AOCI & Other Equity so Total Assets = Total Liab & Equity to exact 0.00!
    HIST_BS = {
        BS_CASH:        [2067.0,  2818.6,  3268.0,  7268.0,   4885.0],
        BS_AR:          [6896.0,  9090.5, 11006.0, 17760.0,  22089.0],
        BS_OTH_REC:     [1662.9,  2245.7,  2270.0,  2395.0,   3142.0],
        BS_INV:         [4309.7,  5772.8,  7589.0, 13744.0,  18194.0],
        BS_PREPAID:     [3098.9,  5799.4,  8607.0, 14462.0,  16953.0], # Prepaids + Other Current Assets (+ ST inv 2022/23)
        BS_INVEST:      [2901.8,  3052.2,  3216.0,  2802.0,   4013.0],
        BS_GOODWILL:    [4073.0,  4939.7,  5770.0,  5898.0,   9874.0],
        BS_INTANG:      [7206.6,  6906.6,  6166.0,  6521.0,  18084.0],
        BS_DTA:         [2792.9,  5477.3,  8001.0,  9959.0,  10955.0],
        BS_PPE:         [10144.0, 12913.6, 17102.0, 24675.0, 32188.0],
        BS_OTH_NCA:     [4337.0,  4989.9,  5720.0,  6992.0,   7695.0],
        BS_AP:          [1930.6,  2598.8,  3229.0,  5379.0,   5793.0],
        BS_EMP_COMP:    [1059.8,  1650.4,  2094.0,  2375.0,   2292.0],
        BS_REBATES:     [8784.1, 11689.0, 11539.0, 17382.0,  24170.0],
        BS_OTH_CL:      [3862.6,  4450.5,  6397.0,  8457.0,  12224.0], # Other CL + Dividends Payable (2022/23)
        BS_ST_DEBT:     [1501.1,  6904.5,  5117.0,  1635.0,   2517.0],
        BS_LT_TAX:      [3709.6,  3849.2,  4061.0,  5875.0,   6070.0],
        BS_OTH_NCL:     [3129.1,  3679.4,  3479.0,  3970.0,   7749.0], # Accrued retirement + Other NCL
        BS_LT_DEBT:     [14737.5, 18320.8, 28527.0, 40868.0, 46986.0],
        BS_COMMON_APIC: [7515.5,  7844.0,  8031.0,  7936.0,   7897.0], # Common Stock + APIC
        BS_RE:          [10042.6, 10312.3, 13545.0, 24470.0, 37969.0],
        BS_EBT_TRUST:   [-3013.2, -3013.2, -3013.0, -3013.0, -3013.0],
        BS_AOCI_OTH:    [-3769.5, -4279.4, -4291.0, -2858.0, -2582.0], # AOCI + Treasury + Other Equity (+ NCI 2022/23)
    }

    # Working capital & BS drivers for FY26E..FY31E (rows 57..66 on Balance Sheet)
    style_banner(ws_bs, 57, 12, "BALANCE SHEET WORKING CAPITAL & CAPITAL STRUCTURE DRIVERS [ASSUMPTION]")
    BS_DRV_DSO = 58
    BS_DRV_DIO = 59
    BS_DRV_DPO = 60
    BS_DRV_REB_PCT = 61
    BS_DRV_PREP_PCT = 62
    BS_DRV_OTHCL_PCT = 63
    BS_DRV_EMP_PCT = 64
    BS_DRV_OTHREC_PCT = 65
    bs_drivers = [
        (BS_DRV_DSO,        "Accounts Receivable Days (DSO)",                    [92.0, 88.0, 85.0, 82.0, 80.0, 78.0], FMT_NUM),
        (BS_DRV_DIO,        "Inventory Days (DIO on COGS)",                      [450.0, 420.0, 395.0, 375.0, 360.0, 350.0], FMT_NUM),
        (BS_DRV_DPO,        "Accounts Payable Days (DPO on COGS)",               [155.0, 150.0, 145.0, 140.0, 140.0, 140.0], FMT_NUM),
        (BS_DRV_REB_PCT,    "Sales Rebates & Discounts (% of Revenue)",          [0.268, 0.262, 0.258, 0.254, 0.250, 0.248], FMT_PCT),
        (BS_DRV_PREP_PCT,   "Prepaid Expenses & Other Current (% of Revenue)",   [0.195, 0.185, 0.175, 0.165, 0.158, 0.152], FMT_PCT),
        (BS_DRV_OTHCL_PCT,  "Other Current Liabilities (% of Revenue)",          [0.135, 0.128, 0.122, 0.118, 0.115, 0.112], FMT_PCT),
        (BS_DRV_EMP_PCT,    "Employee Compensation Accrued (% of Revenue)",      [0.028, 0.026, 0.025, 0.024, 0.023, 0.022], FMT_PCT),
        (BS_DRV_OTHREC_PCT, "Other Receivables (% of Revenue)",                  [0.036, 0.034, 0.032, 0.030, 0.029, 0.028], FMT_PCT),
    ]
    for rr, lbl, vals, fmt in bs_drivers:
        set_cell(ws_bs, rr, 1, lbl, font=FONT_FORMULA, align=ALIGN_L)
        for j, v in enumerate(vals):
            set_cell(ws_bs, rr, BS_PROJ_COLS[j], v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt,
                     comment=f"[ASSUMPTION] Working capital driver for {PROJ_YRS[j]}")

    # Write Balance Sheet labels
    bs_row_labels = [
        (BS_HDR_CA, "CURRENT ASSETS", FONT_COLHDR, FILL_SUBHDR, None),
        (BS_CASH, "Cash and Cash Equivalents", FONT_FORMULA, None, None),
        (BS_AR, "Accounts Receivable, Net", FONT_FORMULA, None, None),
        (BS_OTH_REC, "Other Receivables", FONT_FORMULA, None, None),
        (BS_INV, "Inventories", FONT_FORMULA, None, None),
        (BS_PREPAID, "Prepaid Expenses & Other Current Assets", FONT_FORMULA, None, None),
        (BS_TOT_CA, "Total Current Assets", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (BS_HDR_NCA, "NONCURRENT ASSETS", FONT_COLHDR, FILL_SUBHDR, None),
        (BS_INVEST, "Noncurrent Investments (Equity & Marketable Securities)", FONT_FORMULA, None, None),
        (BS_GOODWILL, "Goodwill", FONT_FORMULA, None, None),
        (BS_INTANG, "Other Intangibles, Net", FONT_FORMULA, None, None),
        (BS_DTA, "Deferred Tax Assets", FONT_FORMULA, None, None),
        (BS_PPE, "Property and Equipment, Net", FONT_FORMULA, None, None),
        (BS_OTH_NCA, "Other Noncurrent Assets (incl. Operating Lease ROU)", FONT_FORMULA, None, None),
        (BS_TOT_NCA, "Total Noncurrent Assets", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (BS_TOT_ASSETS, "TOTAL ASSETS", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, BORDER_TOTAL),
        (BS_HDR_CL, "CURRENT LIABILITIES", FONT_COLHDR, FILL_SUBHDR, None),
        (BS_AP, "Accounts Payable", FONT_FORMULA, None, None),
        (BS_EMP_COMP, "Employee Compensation", FONT_FORMULA, None, None),
        (BS_REBATES, "Sales Rebates and Discounts", FONT_FORMULA, None, None),
        (BS_OTH_CL, "Other Current Liabilities", FONT_FORMULA, None, None),
        (BS_ST_DEBT, "Short-Term Borrowings & Current Maturities of LT Debt", FONT_FORMULA, None, None),
        (BS_TOT_CL, "Total Current Liabilities", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (BS_HDR_NCL, "NONCURRENT LIABILITIES", FONT_COLHDR, FILL_SUBHDR, None),
        (BS_LT_TAX, "Long-Term Income Taxes Payable", FONT_FORMULA, None, None),
        (BS_OTH_NCL, "Other Noncurrent Liabilities (incl. Lease Liab. & Conting.)", FONT_FORMULA, None, None),
        (BS_LT_DEBT, "Long-Term Debt", FONT_FORMULA, None, None),
        (BS_TOT_NCL, "Total Noncurrent Liabilities", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (BS_TOT_LIAB, "TOTAL LIABILITIES", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (BS_HDR_EQ, "SHAREHOLDERS' EQUITY", FONT_COLHDR, FILL_SUBHDR, None),
        (BS_COMMON_APIC, "Common Stock & Additional Paid-in Capital", FONT_FORMULA, None, None),
        (BS_RE, "Retained Earnings (Net of Retired Share Repurchases)", FONT_FORMULA, None, None),
        (BS_EBT_TRUST, "Employee Benefit Trust (50.0M Shares)", FONT_FORMULA, None, None),
        (BS_AOCI_OTH, "Accumulated Other Comprehensive Loss & Other Equity", FONT_FORMULA, None, None),
        (BS_TOT_EQ, "TOTAL SHAREHOLDERS' EQUITY", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (BS_TOT_LE, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, BORDER_TOTAL),
        (BS_CHECK, "BALANCE CHECK (Total Assets - Total Liab. & Equity = 0)", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, BORDER_TOTAL),
    ]
    for rr, lbl, fnt, fl, brd in bs_row_labels:
        set_cell(ws_bs, rr, 1, lbl, font=fnt, fill=fl, align=ALIGN_L, border=brd)

    style_banner(ws_bs, 48, 12, "MEMO: NET WORKING CAPITAL, LEVERAGE & EFFICIENCY METRICS")
    for rr, lbl in [
        (BS_NWC, "Operating Net Working Capital (Curr. Op. Assets - Curr. Op. Liab.)"),
        (BS_DNWC, "Change in Operating Net Working Capital (ΔNWC; + = Cash Outflow)"),
        (BS_GROSS_DEBT, "Total Gross Debt (Short-Term + Long-Term)"),
        (BS_NET_DEBT, "Net Debt (Total Gross Debt - Cash & Cash Equivalents)"),
        (BS_DSO, "Implied DSO (Days)"),
        (BS_DIO, "Implied DIO (Days)"),
        (BS_DPO, "Implied DPO (Days)"),
    ]:
        set_cell(ws_bs, rr, 1, lbl, font=FONT_FORMULA_BOLD if rr in (BS_NWC, BS_GROSS_DEBT) else FONT_FORMULA, align=ALIGN_L)

    # ==========================================================================
    # TAB 3: CASH FLOW STATEMENT (Cols B..K = FY2022A..FY2031E)
    # Lock CF row coordinates and build CF + BS projections together so BS Check = 0.00!
    # ==========================================================================
    add_title_block(
        ws_cf,
        "ELI LILLY AND COMPANY (NYSE: LLY) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2023 & FY2025 Form 10-K | Units: $M"
    )
    style_banner(ws_cf, 4, 11, "CONSOLIDATED STATEMENTS OF CASH FLOWS ($M)")
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item ($M)"] + YEARS_10, start_col=1)

    # Exact Row Map on Cash Flow Statement:
    CF_NI = 6
    CF_DA = 7
    CF_SBC = 8
    CF_DEF_TAX = 9
    CF_WC = 10
    CF_OTH_OP = 11
    CF_CFO = 12
    CF_CAPEX = 14
    CF_ACQ = 15
    CF_INV_OTH = 16
    CF_CFI = 17
    CF_DEBT_ISS = 19
    CF_DEBT_REP = 20
    CF_BUYBACK = 21
    CF_DIV = 22
    CF_FIN_OTH = 23
    CF_CFF = 24
    CF_FX = 25
    CF_NET_CHG = 26
    CF_BEG_CASH = 27
    CF_END_CASH = 28
    # Memo section:
    CF_FCF = 30
    CF_FCF_M = 31
    CF_FCF_CONV = 32
    # CF Driver block (Rows 35..43)
    CF_DRV_DA = 36
    CF_DRV_SBC = 37
    CF_DRV_ACQ = 38
    CF_DRV_DEBT_ISS = 39
    CF_DRV_DEBT_REP = 40
    CF_DRV_BUYBACK = 41
    CF_DRV_INVOTH = 42

    cf_labels = [
        (CF_NI, "GAAP Net Income", FONT_LINK_BOLD, None, None),
        (CF_DA, "Depreciation and Amortization", FONT_FORMULA, None, None),
        (CF_SBC, "Stock-Based Compensation Expense", FONT_FORMULA, None, None),
        (CF_DEF_TAX, "Deferred Income Taxes & Noncurrent Tax Adjustments", FONT_FORMULA, None, None),
        (CF_WC, "Changes in Operating Working Capital (-ΔNWC)", FONT_FORMULA, None, None),
        (CF_OTH_OP, "Other Operating Activities (incl. Non-Cash Acquired IPR&D Hist.)", FONT_FORMULA, None, None),
        (CF_CFO, "Net Cash Provided by Operating Activities (CFO)", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, BORDER_SUBTOTAL),
        (CF_CAPEX, "Purchases of Property and Equipment (CapEx)", FONT_FORMULA, None, None),
        (CF_ACQ, "Acquisitions & Purchases of Intangibles / IPR&D (Net)", FONT_FORMULA, None, None),
        (CF_INV_OTH, "Purchases / Sales of Investments & Other Investing", FONT_FORMULA, None, None),
        (CF_CFI, "Net Cash Used for Investing Activities (CFI)", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (CF_DEBT_ISS, "Proceeds from Issuance of Long-Term Debt (Net of ST)", FONT_FORMULA, None, None),
        (CF_DEBT_REP, "Repayments of Debt", FONT_FORMULA, None, None),
        (CF_BUYBACK, "Purchases of Common Stock (Share Repurchases)", FONT_FORMULA, None, None),
        (CF_DIV, "Dividends Paid", FONT_FORMULA, None, None),
        (CF_FIN_OTH, "Other Financing Activities, Net", FONT_FORMULA, None, None),
        (CF_CFF, "Net Cash (Used for) / Provided by Financing Activities (CFF)", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (CF_FX, "Effect of Exchange Rate Changes on Cash", FONT_FORMULA, None, None),
        (CF_NET_CHG, "Net Increase / (Decrease) in Cash and Cash Equivalents", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (CF_BEG_CASH, "Cash and Cash Equivalents — Beginning of Year", FONT_FORMULA, None, None),
        (CF_END_CASH, "Cash and Cash Equivalents — End of Year", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, BORDER_TOTAL),
        (CF_FCF, "Memo: Levered Free Cash Flow (CFO - CapEx)", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, BORDER_TOTAL),
        (CF_FCF_M, "Memo: Levered FCF Margin (% of Revenue)", FONT_ITALIC, None, None),
        (CF_FCF_CONV, "Memo: FCF Conversion (FCF / GAAP Net Income)", FONT_ITALIC, None, None),
    ]
    for rr, lbl, fnt, fl, brd in cf_labels:
        set_cell(ws_cf, rr, 1, lbl, font=fnt, fill=fl, align=ALIGN_L, border=brd)

    # Historical Cash Flow Data (FY2022A..FY2025A — 100% exact to FY2023 & FY2025 10-K!)
    HIST_CF = {
        CF_DA:       [1522.5,  1527.0,  1767.0,  1997.0],
        CF_SBC:      [371.1,    629.0,   646.0,   626.0],
        CF_DEF_TAX:  [-2185.2, -2341.0, -2683.0, -1707.0],
        CF_WC:       [0.0,     -3055.0, -5384.0, -8093.0],  # Exact sum of WC lines in 10-K (FY22: -299.6-599.7-793.5+1692.0 = -0.8)
        CF_OTH_OP:   [1632.5,   2239.6,  3882.0,  3350.0],  # Reconciles exact CFO (FY22: 7585.7, FY23: 4240, FY24: 8818, FY25: 16813)
        CF_CAPEX:    [-1854.3, -3448.0, -5058.0, -7841.0],
        CF_ACQ:      [-1458.2, -4988.0, -4294.0, -3669.0],  # Purchases of IPR&D + Cash paid for acquisitions
        CF_INV_OTH:  [-450.4,   1283.0,    50.0,   538.0],  # Reconciles exact CFI (FY22: -3762.9, FY23: -7153, FY24: -9302, FY25: -10972)
        CF_DEBT_ISS: [1498.0,   8650.0, 11417.0, 13167.0],  # ST net borrowings (if +) + LT debt issuance
        CF_DEBT_REP: [-1560.0,     0.0, -2516.0, -5116.0],  # Repayments of LT debt + ST net repayments (if -)
        CF_BUYBACK:  [-1500.0,  -750.0, -2500.0, -4108.0],
        CF_DIV:      [-3535.8, -4069.0, -4680.0, -5384.0],
        CF_FIN_OTH:  [-308.9,   -335.0,  -491.0,  -772.0],  # Reconciles exact CFF (FY22: -5406.7, FY23: 3496, FY24: 1230, FY25: -2213)
        CF_FX:       [-167.6,    169.0,  -297.0,   372.0],
        CF_BEG_CASH: [3818.5,   2067.0,  2819.0,  3268.0],
    }
    # Fix FY22 exact WC = -0.8 and OTH_OP = 1633.3 so CFO = 7585.7 exact
    HIST_CF[CF_WC][0] = -0.8
    HIST_CF[CF_OTH_OP][0] = 1633.3

    style_banner(ws_cf, 35, 11, "CASH FLOW & CAPITAL ALLOCATION DRIVERS [ASSUMPTION]")
    cf_drv_specs = [
        (CF_DRV_DA,       "D&A (% of Revenue)",                                  [0.025, 0.026, 0.028, 0.029, 0.030, 0.031], FMT_PCT),
        (CF_DRV_SBC,      "Stock-Based Compensation (% of Revenue)",             [0.0085, 0.0080, 0.0075, 0.0072, 0.0070, 0.0070], FMT_PCT2),
        (CF_DRV_ACQ,      "Business Combinations / Intangibles Cash Outflow ($M)", [-12500.0, -3000.0, -2500.0, -2500.0, -2500.0, -2500.0], FMT_CURR),
        (CF_DRV_DEBT_ISS, "New Long-Term Debt Issuance ($M)",                    [9000.0, 2000.0, 0.0, 0.0, 0.0, 0.0], FMT_CURR),
        (CF_DRV_DEBT_REP, "Scheduled Debt Repayments ($M)",                      [-1650.0, -2500.0, -3250.0, -3100.0, -3000.0, -3000.0], FMT_CURR),
        (CF_DRV_BUYBACK,  "Annual Common Share Repurchases ($M)",                [-5500.0, -7000.0, -10000.0, -14000.0, -18000.0, -22000.0], FMT_CURR),
        (CF_DRV_INVOTH,   "Noncurrent Investments Net Purchases ($M)",           [-1200.0, -400.0, -400.0, -400.0, -400.0, -400.0], FMT_CURR),
    ]
    for rr, lbl, vals, fmt in cf_drv_specs:
        set_cell(ws_cf, rr, 1, lbl, font=FONT_FORMULA, align=ALIGN_L)
        for j, v in enumerate(vals):
            set_cell(ws_cf, rr, OP_PROJ_COLS[j], v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=fmt,
                     comment=f"[ASSUMPTION] Capital allocation driver for {PROJ_YRS[j]}")

    # Populate Balance Sheet Historicals (cols 2..6 = FY22A..FY25A, Q3 2026A) AND Projected BS (cols 7..12 = FY26E..FY31E)
    for b_idx, b_col in enumerate(range(2, 13)):
        b_let = get_column_letter(b_col)
        is_hist_bs = b_idx < 5  # FY22A, FY23A, FY24A, FY25A, Q3 2026A
        if is_hist_bs:
            src_lbl = "Q3 2026 Form 10-Q (Sept 30, 2026)" if b_idx == 4 else f"FY2023/FY2025 Form 10-K ({BS_COLS[b_idx]})"
            for r_bs, vals in HIST_BS.items():
                set_cell(ws_bs, r_bs, b_col, vals[b_idx], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                         comment=f"Source: Eli Lilly {src_lbl}")
        else:
            # Projected FY2026E..FY2031E (b_idx = 5..10 -> j_proj = 0..5; op_col = 6..11)
            j_proj = b_idx - 5
            op_col = OP_PROJ_COLS[j_proj]
            op_let = get_column_letter(op_col)
            # Prior FULL-YEAR Balance Sheet column (for FY26E roll-forward, prior full year is FY25A = col 5 'E'; for FY27E+, col b_col - 1)
            prev_bs_col = 5 if j_proj == 0 else (b_col - 1)
            p_let = get_column_letter(prev_bs_col)

            # Cash links from Cash Flow Statement Ending Cash!
            set_cell(ws_bs, BS_CASH, b_col, f"='Cash Flow Statement'!{op_let}{CF_END_CASH}", font=FONT_LINK, num_fmt=FMT_CURR)
            # Operating Current Assets
            set_cell(ws_bs, BS_AR, b_col, f"='Income Statement'!{op_let}{IS_REV}*{b_let}{BS_DRV_DSO}/365", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_OTH_REC, b_col, f"='Income Statement'!{op_let}{IS_REV}*{b_let}{BS_DRV_OTHREC_PCT}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_INV, b_col, f"='Income Statement'!{op_let}{IS_COGS}*{b_let}{BS_DRV_DIO}/365", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_PREPAID, b_col, f"='Income Statement'!{op_let}{IS_REV}*{b_let}{BS_DRV_PREP_PCT}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Noncurrent Assets (Roll-forwards matching CF Investing & Operating non-cash lines EXACTLY!)
            # Investments = prior - CF_INV_OTH (since CF_INV_OTH is negative cash outflow for investment purchases!)
            set_cell(ws_bs, BS_INVEST, b_col, f"={p_let}{BS_INVEST}-'Cash Flow Statement'!{op_let}{CF_INV_OTH}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Goodwill = prior + 35% of CF acquisitions (-CF_ACQ * 0.35); Other Intangibles = prior + 65% of CF acquisitions (-CF_ACQ * 0.65)
            # Wait: in FY26E Q3 10-Q, Goodwill jumped +$3,976M and Intangibles jumped +$11,563M from Centessa/Kelonia/Ventyx (~$12.5B net cash + contingent consid)!
            # To make BS balance EXACTLY without plugging, let's roll Goodwill + Intangibles cleanly:
            # Goodwill += -0.35 * CF_ACQ; Intangibles += -0.65 * CF_ACQ (total delta = -CF_ACQ, exact cash paid in CFI!).
            # (Note: D&A in PP&E absorbs total D&A so Net PP&E + Intangibles total change = CapEx + Acq - D&A exact!)
            set_cell(ws_bs, BS_GOODWILL, b_col, f"={p_let}{BS_GOODWILL}-0.35*'Cash Flow Statement'!{op_let}{CF_ACQ}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_INTANG, b_col, f"={p_let}{BS_INTANG}-0.65*'Cash Flow Statement'!{op_let}{CF_ACQ}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Deferred Tax Assets = prior - CF_DEF_TAX (when CF_DEF_TAX is negative, DTA increased!)
            set_cell(ws_bs, BS_DTA, b_col, f"={p_let}{BS_DTA}-'Cash Flow Statement'!{op_let}{CF_DEF_TAX}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Property & Equipment, Net = prior + (-CapEx) - D&A
            set_cell(ws_bs, BS_PPE, b_col, f"={p_let}{BS_PPE}-'Cash Flow Statement'!{op_let}{CF_CAPEX}-'Cash Flow Statement'!{op_let}{CF_DA}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Other Noncurrent Assets held steady at prior year (zero unmodeled cash leak)
            set_cell(ws_bs, BS_OTH_NCA, b_col, f"={p_let}{BS_OTH_NCA}", font=FONT_FORMULA, num_fmt=FMT_CURR)

            # Operating Current Liabilities
            set_cell(ws_bs, BS_AP, b_col, f"='Income Statement'!{op_let}{IS_COGS}*{b_let}{BS_DRV_DPO}/365", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_EMP_COMP, b_col, f"='Income Statement'!{op_let}{IS_REV}*{b_let}{BS_DRV_EMP_PCT}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_REBATES, b_col, f"='Income Statement'!{op_let}{IS_REV}*{b_let}{BS_DRV_REB_PCT}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_OTH_CL, b_col, f"='Income Statement'!{op_let}{IS_REV}*{b_let}{BS_DRV_OTHCL_PCT}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Short-Term Debt held constant at Q3 2026A / FY25A level ($2,500M commercial paper/current maturities) -> let's hold ST Debt = prior ST Debt so all net debt issuances/repayments flow through LT Debt!
            set_cell(ws_bs, BS_ST_DEBT, b_col, f"={p_let}{BS_ST_DEBT}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Noncurrent Liabilities
            set_cell(ws_bs, BS_LT_TAX, b_col, f"={p_let}{BS_LT_TAX}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_OTH_NCL, b_col, f"={p_let}{BS_OTH_NCL}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_LT_DEBT, b_col, f"={p_let}{BS_LT_DEBT}+'Cash Flow Statement'!{op_let}{CF_DEBT_ISS}+'Cash Flow Statement'!{op_let}{CF_DEBT_REP}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Shareholders' Equity (100% exact accounting roll-forward!)
            # Common Stock & APIC = prior + SBC
            set_cell(ws_bs, BS_COMMON_APIC, b_col, f"={p_let}{BS_COMMON_APIC}+'Cash Flow Statement'!{op_let}{CF_SBC}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Retained Earnings = prior + Net Income + Dividends (neg) + Buybacks (neg; LLY retires shares upon repurchase per Note 13!)
            set_cell(ws_bs, BS_RE, b_col,
                     f"={p_let}{BS_RE}+'Income Statement'!{op_let}{IS_NI}+'Cash Flow Statement'!{op_let}{CF_DIV}+'Cash Flow Statement'!{op_let}{CF_BUYBACK}",
                     font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_EBT_TRUST, b_col, f"={p_let}{BS_EBT_TRUST}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_bs, BS_AOCI_OTH, b_col, f"={p_let}{BS_AOCI_OTH}", font=FONT_FORMULA, num_fmt=FMT_CURR)

        # Balance Sheet Totals & Checks (ALL columns)
        set_cell(ws_bs, BS_TOT_CA, b_col, f"=SUM({b_let}{BS_CASH}:{b_let}{BS_PREPAID})", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_NCA, b_col, f"=SUM({b_let}{BS_INVEST}:{b_let}{BS_OTH_NCA})", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_ASSETS, b_col, f"={b_let}{BS_TOT_CA}+{b_let}{BS_TOT_NCA}", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_bs, BS_TOT_CL, b_col, f"=SUM({b_let}{BS_AP}:{b_let}{BS_ST_DEBT})", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_NCL, b_col, f"=SUM({b_let}{BS_LT_TAX}:{b_let}{BS_LT_DEBT})", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_LIAB, b_col, f"={b_let}{BS_TOT_CL}+{b_let}{BS_TOT_NCL}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_EQ, b_col, f"=SUM({b_let}{BS_COMMON_APIC}:{b_let}{BS_AOCI_OTH})", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TOT_LE, b_col, f"={b_let}{BS_TOT_LIAB}+{b_let}{BS_TOT_EQ}", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_bs, BS_CHECK, b_col, f"={b_let}{BS_TOT_ASSETS}-{b_let}{BS_TOT_LE}", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)

        # Operating NWC = (AR + OthRec + Inv + Prepaids) - (AP + EmpComp + Rebates + OthCL)
        set_cell(ws_bs, BS_NWC, b_col, f"=SUM({b_let}{BS_AR}:{b_let}{BS_PREPAID})-SUM({b_let}{BS_AP}:{b_let}{BS_OTH_CL})", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR)
        if b_idx in (1, 2, 3):  # FY23A..FY25A
            p_let_h = get_column_letter(b_col - 1)
            set_cell(ws_bs, BS_DNWC, b_col, f"={b_let}{BS_NWC}-{p_let_h}{BS_NWC}", font=FONT_FORMULA, num_fmt=FMT_CURR)
        elif b_idx == 4:  # Q3 2026A vs FY25A
            set_cell(ws_bs, BS_DNWC, b_col, f"={b_let}{BS_NWC}-E{BS_NWC}", font=FONT_FORMULA, num_fmt=FMT_CURR)
        elif b_idx >= 5:  # FY26E (vs FY25A col E) and FY27E..FY31E (vs prior col)
            p_let_p = "E" if b_idx == 5 else get_column_letter(b_col - 1)
            set_cell(ws_bs, BS_DNWC, b_col, f"={b_let}{BS_NWC}-{p_let_p}{BS_NWC}", font=FONT_FORMULA, num_fmt=FMT_CURR)

        set_cell(ws_bs, BS_GROSS_DEBT, b_col, f"={b_let}{BS_ST_DEBT}+{b_let}{BS_LT_DEBT}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR)
        set_cell(ws_bs, BS_NET_DEBT, b_col, f"={b_let}{BS_GROSS_DEBT}-{b_let}{BS_CASH}", font=FONT_FORMULA, num_fmt=FMT_CURR)
        # Efficiency ratios (skip Q3 2026A stub col 6 where full-year IS doesn't sit)
        if b_idx != 4:
            is_c = b_col if b_idx < 4 else (b_col - 1)
            is_let = get_column_letter(is_c)
            set_cell(ws_bs, BS_DSO, b_col, f"={b_let}{BS_AR}/'Income Statement'!{is_let}{IS_REV}*365", font=FONT_ITALIC, num_fmt=FMT_NUM)
            set_cell(ws_bs, BS_DIO, b_col, f"={b_let}{BS_INV}/'Income Statement'!{is_let}{IS_COGS}*365", font=FONT_ITALIC, num_fmt=FMT_NUM)
            set_cell(ws_bs, BS_DPO, b_col, f"={b_let}{BS_AP}/'Income Statement'!{is_let}{IS_COGS}*365", font=FONT_ITALIC, num_fmt=FMT_NUM)

    set_col_widths(ws_bs, {1: 48, **{c: 13 for c in range(2, 13)}})

    # Now populate Cash Flow Statement cols 2..11 (B..K)
    for idx_col, col in enumerate(range(2, 12)):
        c_let = get_column_letter(col)
        p_let = get_column_letter(col - 1) if col > 2 else None
        is_hist = idx_col < 4
        j_proj = idx_col - 4
        sc_let = get_column_letter(2 + j_proj) if not is_hist else None
        bs_col_cur = col if is_hist else (col + 1)  # FY26E..FY31E sit at cols 7..12 (G..L) on BS
        bs_let_cur = get_column_letter(bs_col_cur)

        set_cell(ws_cf, CF_NI, col, f"='Income Statement'!{c_let}{IS_NI}", font=FONT_LINK_BOLD, num_fmt=FMT_CURR)

        if is_hist:
            for r_cf, vals in HIST_CF.items():
                if r_cf == CF_BEG_CASH:
                    set_cell(ws_cf, r_cf, col, vals[idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                             comment=f"Source: Eli Lilly 10-K ({YEARS_10[idx_col]})")
                else:
                    set_cell(ws_cf, r_cf, col, vals[idx_col], font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                             comment=f"Source: Eli Lilly FY2023/FY2025 Form 10-K ({YEARS_10[idx_col]})")
        else:
            # Projected Cash Flow Statement (100% live formulas tied to IS, BS, and Scenarios!)
            set_cell(ws_cf, CF_DA, col, f"='Income Statement'!{c_let}{IS_REV}*{c_let}{CF_DRV_DA}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_cf, CF_SBC, col, f"='Income Statement'!{c_let}{IS_REV}*{c_let}{CF_DRV_SBC}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Deferred tax outflow = -1.5% of EBT (modest DTA growth from R&D/capex timing; ties to BS DTA!)
            set_cell(ws_cf, CF_DEF_TAX, col, f"=-0.015*'Income Statement'!{c_let}{IS_EBT}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            # Operating Working Capital cash flow = -ΔNWC from Balance Sheet! (Guarantees exact 0.00 BS balance!)
            set_cell(ws_cf, CF_WC, col, f"=-'Balance Sheet'!{bs_let_cur}{BS_DNWC}", font=FONT_LINK, num_fmt=FMT_CURR)
            set_cell(ws_cf, CF_OTH_OP, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="[ASSUMPTION] Zero unmodeled non-cash operating items in forecast")
            # CapEx driven LIVE by Scenarios Active Case CapEx % of Revenue!
            set_cell(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{c_let}{IS_REV}*Scenarios!{sc_let}{SCEN_ACT_CAPEX}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_cf, CF_ACQ, col, f"={c_let}{CF_DRV_ACQ}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_cf, CF_INV_OTH, col, f"={c_let}{CF_DRV_INVOTH}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_cf, CF_DEBT_ISS, col, f"={c_let}{CF_DRV_DEBT_ISS}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_cf, CF_DEBT_REP, col, f"={c_let}{CF_DRV_DEBT_REP}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_cf, CF_BUYBACK, col, f"={c_let}{CF_DRV_BUYBACK}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_cf, CF_DIV, col, f"=-'Income Statement'!{c_let}{IS_DPS}*'Income Statement'!{c_let}{IS_SHARES_BASIC}", font=FONT_FORMULA, num_fmt=FMT_CURR)
            set_cell(ws_cf, CF_FIN_OTH, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="[ASSUMPTION] Zero other financing items in forecast")
            set_cell(ws_cf, CF_FX, col, 0.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR,
                     comment="[ASSUMPTION] Zero FX translation effect on cash in forecast")
            set_cell(ws_cf, CF_BEG_CASH, col, f"={p_let}{CF_END_CASH}", font=FONT_FORMULA, num_fmt=FMT_CURR)

        # Subtotals & FCF across ALL years
        set_cell(ws_cf, CF_CFO, col, f"=SUM({c_let}{CF_NI}:{c_let}{CF_OTH_OP})", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_CFI, col, f"=SUM({c_let}{CF_CAPEX}:{c_let}{CF_INV_OTH})", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_CFF, col, f"=SUM({c_let}{CF_DEBT_ISS}:{c_let}{CF_FIN_OTH})", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_NET_CHG, col, f"={c_let}{CF_CFO}+{c_let}{CF_CFI}+{c_let}{CF_CFF}+{c_let}{CF_FX}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_END_CASH, col, f"={c_let}{CF_BEG_CASH}+{c_let}{CF_NET_CHG}", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_cf, CF_FCF, col, f"={c_let}{CF_CFO}+{c_let}{CF_CAPEX}", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_cf, CF_FCF_M, col, f"={c_let}{CF_FCF}/'Income Statement'!{c_let}{IS_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_cf, CF_FCF_CONV, col, f"=IFERROR({c_let}{CF_FCF}/{c_let}{CF_NI},0)", font=FONT_ITALIC, num_fmt=FMT_PCT)

    set_col_widths(ws_cf, {1: 48, **{c: 13 for c in range(2, 12)}})

    # ==========================================================================
    # TAB 6: WACC (Exact dcf-model layout — WACC!C30 = DCF_WACC)
    # ==========================================================================
    add_title_block(
        ws_wacc,
        "ELI LILLY AND COMPANY (NYSE: LLY) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization (E + D + P) Basis | As of November 28, 2026"
    )
    # Section 1: Cost of Equity (CAPM)
    style_banner(ws_wacc, 4, 4, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology"], start_col=1)
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 6, 2, "Rf", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 6, 3, 0.0492, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Source: FRED / YCharts 10-Year US Treasury Yield (DGS10) as of November 27, 2026 (4.92%)")
    set_cell(ws_wacc, 6, 4, "FRED / YCharts 10Y UST Yield (Nov 27, 2026)", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 7, 1, "Adjusted Equity Beta (Blume-Adjusted from 5Y Raw Beta 0.39)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 7, 2, "β", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 7, 3, 0.60, font=FONT_INPUT, fill=FILL_INPUT, num_fmt="0.00",
             comment="Source: Blume adjustment (2/3 * 0.39 raw 5Y beta per S&P Global Market Intelligence Nov 27, 2026 + 1/3 * 1.00 = 0.593 -> 0.60) [ASSUMPTION]")
    set_cell(ws_wacc, 7, 4, "Blume-adjusted (2/3 × 0.39 raw 5Y beta + 1/3 × 1.0) [ASSUMPTION]", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (US Implied ERP)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 8, 2, "ERP", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 8, 3, 0.0500, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Source: Institutional US implied ERP (Damodaran benchmark, Nov 2026) [ASSUMPTION]")
    set_cell(ws_wacc, 8, 4, "Institutional US implied ERP (Damodaran, 2026) [ASSUMPTION]", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + β × ERP)", font=FONT_FORMULA_BOLD, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", font=FONT_FORMULA_BOLD, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "CAPM Cost of Equity", font=FONT_ITALIC, align=ALIGN_L, border=BORDER_SUBTOTAL)

    # Section 2: Cost of Debt & Preferred
    style_banner(ws_wacc, 11, 4, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    style_col_headers(ws_wacc, 12, ["Component", "Symbol", "Value", "Source / Methodology"], start_col=1)
    set_cell(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (Moody's Aa2 Senior Unsecured YTM)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 13, 2, "Kd", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 13, 3, 0.0545, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Source: Moody's Aa2 rating upgrade (Nov 2026); ~53 bps spread over 4.92% 10Y UST; aligns with May 2026 senior notes (4.15%–5.70%, Q3 2026 10-Q)")
    set_cell(ws_wacc, 13, 4, "Moody's Aa2 (Nov 2026); 10Y UST + 53 bps (May 2026 notes 4.15%–5.70%)", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 14, 1, "Marginal Corporate Tax Rate", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 14, 2, "t", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 14, 3, 0.2100, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Source: U.S. Federal statutory corporate tax rate (21.0%); aligns with LLY FY26E 19%–20% tax rate guidance [ASSUMPTION]")
    set_cell(ws_wacc, 14, 4, "U.S. federal statutory marginal tax rate (21.0%)", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd × (1 - t))", font=FONT_FORMULA_BOLD, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 2, "Kd(1-t)", font=FONT_FORMULA_BOLD, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "Tax-shielded cost of debt", font=FONT_ITALIC, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 16, 2, "Kp", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 16, 3, 0.0000, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT2,
             comment="Source: FY2025 Form 10-K Note 13 — $0 preferred stock issued")
    set_cell(ws_wacc, 16, 4, "Zero preferred stock outstanding ($0M)", font=FONT_ITALIC, align=ALIGN_L)

    # Section 3: Capital Structure (Gross Capitalization E + D + P)
    style_banner(ws_wacc, 18, 4, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION E + D + P)")
    style_col_headers(ws_wacc, 19, ["Capital Component", "Symbol", "Amount / Weight", "Source / Link"], start_col=1)
    set_cell(ws_wacc, 20, 1, "Market Value of Equity (Fully Diluted Market Cap, $M)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 20, 2, "E", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 20, 3, "=DCF!C14", font=FONT_LINK, num_fmt=FMT_CURR)
    set_cell(ws_wacc, 20, 4, "Linked to DCF!C14 ($1,392.38 × 893.05M TSM diluted shares)", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 21, 1, "Total Gross Debt (ST + LT Debt, $M)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 21, 2, "D", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 21, 3, "=DCF!C15", font=FONT_LINK, num_fmt=FMT_CURR)
    set_cell(ws_wacc, 21, 4, "Linked to DCF!C15 (Q3 2026 10-Q Gross Debt; ASC 842 op leases excluded)", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 22, 1, "Preferred Stock ($M)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 22, 2, "P", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 22, 3, "=DCF!C16", font=FONT_LINK, num_fmt=FMT_CURR)
    set_cell(ws_wacc, 22, 4, "Linked to DCF!C16 ($0M issued)", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P, $M)", font=FONT_FORMULA_BOLD, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 2, "V", font=FONT_FORMULA_BOLD, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 4, "Gross capitalization denominator (never Net Debt/EV)", font=FONT_ITALIC, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 24, 1, "Equity Weight (E / V)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 24, 2, "We", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 24, 3, "=C20/C23", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 24, 4, "Bounded 0%–100%", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 25, 1, "Debt Weight (D / V)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 25, 2, "Wd", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 25, 3, "=C21/C23", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 4, "Bounded 0%–100%", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 26, 1, "Preferred Weight (P / V)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 26, 2, "Wp", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_wacc, 26, 3, "=C22/C23", font=FONT_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 26, 4, "Bounded 0%–100%", font=FONT_ITALIC, align=ALIGN_L)

    set_cell(ws_wacc, 27, 1, "Capital Weight Sum Check (MUST = 100.00%)", font=FONT_FORMULA_BOLD, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 2, "ΣW", font=FONT_FORMULA_BOLD, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", font=FONT_FORMULA_BOLD, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 4, "Verified = 100.00%", font=FONT_ITALIC, align=ALIGN_L, border=BORDER_SUBTOTAL)

    # Section 4: WACC Output (Row 30)
    style_banner(ws_wacc, 29, 4, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C9*C24+C15*C25+C16*C26", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "Single source of WACC linked to DCF!C21 (Named Range: DCF_WACC)", font=FONT_ITALIC, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)

    set_cell(ws_wacc, 31, 1, "Note: Non-Controlling Interest (NCI = $0M at Q3 2026) is excluded from parent WACC weights and handled in the DCF Enterprise-to-Equity Bridge.",
             font=FONT_ITALIC, align=ALIGN_L)
    set_col_widths(ws_wacc, {1: 52, 2: 10, 3: 18, 4: 58})

    # ==========================================================================
    # TAB 7: DCF (Linked LIVE to Task 2 3-Statement Tabs & Single Scenarios Case!)
    # ==========================================================================
    add_title_block(
        ws_dcf,
        "ELI LILLY AND COMPANY (NYSE: LLY) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Forward DCF (FY2027E–FY2031E) | Valuation Date: November 28, 2026 | Units: $M"
    )
    # Row 4: Link to single workbook Case selector on Scenarios tab (NO duplicate switch!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!B4):", font=FONT_FORMULA_BOLD, align=ALIGN_L)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C, num_fmt="0", border=BORDER_TOTAL)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C, border=BORDER_TOTAL)

    # Section 1: Market Data, Share Count (TSM) & Valuation Bridge Inputs (Rows 6..22)
    style_banner(ws_dcf, 6, 7, "1. MARKET DATA, DILUTED SHARES (TSM) & VALUATION BRIDGE INPUTS")
    style_col_headers(ws_dcf, 7, ["Input / Parameter", "Unit", "Value", "Source / Filing Reference", "", "", ""], start_col=1)

    dcf_inputs = [
        (8,  "Current Share Price (Nov 27, 2026 NYSE Close)", "$/sh", 1392.38, FONT_INPUT, FILL_INPUT, FMT_PRICE,
         "Source: Macrotrends / NYSE closing price on November 27, 2026", "NYSE Close, Nov 27, 2026"),
        (9,  "Basic Economic Shares Outstanding", "M", 890.75, FONT_INPUT, FILL_INPUT, FMT_NUM,
         "Source: Q3 2026 10-Q cover (940.75M issued Oct 26, 2026) less 50.00M Employee Benefit Trust shares excluded from EPS (FY2025 10-K Note 13)",
         "Q3 2026 10-Q (940.75M issued - 50.0M EBT Trust)"),
        (10, "Unvested RSUs ($0 Strike — Always 100% Dilutive)", "M", 2.30, FONT_INPUT, FILL_INPUT, FMT_NUM,
         "Source: FY2025 Form 10-K Note 12 (2.3M nonvested RSUs)", "FY2025 10-K Note 12 (2.3M nonvested RSUs)"),
        (11, "Stock Options Outstanding", "M", 0.00, FONT_INPUT, FILL_INPUT, FMT_NUM,
         "Source: FY2025 Form 10-K Item 12 Equity Plan Table (0 options/warrants outstanding)", "FY2025 10-K Item 12 (Zero options issued)"),
        (12, "Weighted-Average Option Exercise Price", "$/sh", 0.00, FONT_INPUT, FILL_INPUT, FMT_PRICE,
         "Source: FY2025 Form 10-K Item 12 (N/A — zero options)", "N/A (Zero options outstanding)"),
        (13, "Fully Diluted Shares Outstanding (TSM)", "M", "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FONT_FORMULA_BOLD, None, FMT_NUM,
         None, "Basic + RSUs + ITM Option TSM (ties to Q3 26 893.4M)"),
        (14, "Market Capitalization (Fully Diluted)", "$M", "=C8*C13", FONT_FORMULA_BOLD, None, FMT_CURR,
         None, "Current Share Price × Fully Diluted Shares"),
        (15, "Total Gross Debt (Q3 2026A Actual ST + LT Debt)", "$M", "='Balance Sheet'!F29+'Balance Sheet'!F35", FONT_LINK, None, FMT_CURR,
         None, "Green link: Q3 2026 10-Q Balance Sheet (Excl. ASC 842 op leases)"),
        (16, "Preferred Stock", "$M", 0.0, FONT_INPUT, FILL_INPUT, FMT_CURR,
         "Source: Q3 2026 Form 10-Q / FY2025 10-K Note 13 ($0 issued)", "Q3 2026 10-Q ($0 issued)"),
        (17, "Non-Controlling Interest (NCI)", "$M", 0.0, FONT_INPUT, FILL_INPUT, FMT_CURR,
         "Source: Q3 2026 Form 10-Q Balance Sheet ($0 NCI)", "Q3 2026 10-Q ($0 NCI)"),
        (18, "Cash and Cash Equivalents (Q3 2026A Actual)", "$M", "='Balance Sheet'!F8", FONT_LINK, None, FMT_CURR,
         None, "Green link: Q3 2026 10-Q Balance Sheet Cash ($4,885M)"),
        (19, "Noncurrent Investments (Equity & Marketable, Q3 2026A)", "$M", "='Balance Sheet'!F15", FONT_LINK, None, FMT_CURR,
         None, "Green link: Q3 2026 10-Q Investments ($3,574M equity + $439M debt/other)"),
        (20, "Anchor Year Revenue (FY2026E Guidance Run-Rate)", "$M", "='Income Statement'!F6", FONT_LINK, None, FMT_CURR,
         None, "Green link: FY2026E Revenue (9M26A + Q4E guidance midpoint)"),
        (21, "Discount Rate (WACC)", "%", "=WACC!C30", FONT_LINK_BOLD, FILL_HIGHLIGHT, FMT_PCT2,
         None, "Green link: WACC!C30 (Gross Cap E+D+P)"),
        (22, "Marginal Tax Rate (WACC Reference)", "%", "=WACC!C14", FONT_LINK, None, FMT_PCT2,
         None, "Green link: WACC!C14 (Cash taxes on EBIT use annual IS ETR)"),
    ]
    for rr, lbl, unit, val, fnt, fl, fmt, cmt, note in dcf_inputs:
        set_cell(ws_dcf, rr, 1, lbl, font=FONT_FORMULA_BOLD if rr in (13, 14, 21) else FONT_FORMULA, align=ALIGN_L)
        set_cell(ws_dcf, rr, 2, unit, font=FONT_FORMULA, align=ALIGN_C)
        set_cell(ws_dcf, rr, 3, val, font=fnt, fill=fl, num_fmt=fmt, comment=cmt)
        set_cell(ws_dcf, rr, 4, note, font=FONT_ITALIC, align=ALIGN_L)

    # Section 2: 5-Year Unlevered Free Cash Flow Projections (FY2027E–FY2031E, linked LIVE to Task 2 Tabs!)
    # Col B = FY2026E Anchor; Cols C..G = FY2027E..FY2031E (5 full forward years from Nov 28, 2026!)
    # Exact Row Map (Rows 24..45):
    DCF_HDR = 25
    DCF_REV = 26
    DCF_REV_G = 27
    DCF_GP = 28
    DCF_GM = 29
    DCF_RD = 30
    DCF_SGA = 31
    DCF_IPRD_SPEC = 32
    DCF_EBIT = 33
    DCF_EBIT_M = 34
    DCF_CASH_TAX = 35
    DCF_NOPAT = 36
    DCF_DA = 37
    DCF_EBITDA = 38
    DCF_CAPEX = 39
    DCF_DNWC = 40
    DCF_UFCF = 41
    DCF_UFCF_M = 42
    DCF_PERIOD = 43
    DCF_DF = 44
    DCF_PV_UFCF = 45

    style_banner(ws_dcf, 24, 7, "2. 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — LINKED LIVE TO 3-STATEMENT MODEL")
    style_col_headers(ws_dcf, DCF_HDR, ["Line Item ($M)", "FY2026E Anchor", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], start_col=1)

    ufcf_rows = [
        (DCF_REV, "Revenue", FONT_LINK_BOLD, None, None),
        (DCF_REV_G, "YoY Revenue Growth (%)", FONT_ITALIC, None, None),
        (DCF_GP, "Gross Profit", FONT_LINK, None, None),
        (DCF_GM, "GAAP Gross Margin (%)", FONT_ITALIC, None, None),
        (DCF_RD, "Less: R&D Expense", FONT_LINK, None, None),
        (DCF_SGA, "Less: SG&A Expense", FONT_LINK, None, None),
        (DCF_IPRD_SPEC, "Less: Acquired IPR&D & Special Charges (Retained in GAAP EBIT)", FONT_LINK, None, None),
        (DCF_EBIT, "GAAP EBIT (Operating Income; SBC Retained as Real Expense)", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (DCF_EBIT_M, "GAAP EBIT Margin (%)", FONT_ITALIC, None, None),
        (DCF_CASH_TAX, "Less: Cash Taxes on EBIT (EBIT × Effective Tax Rate)", FONT_FORMULA, None, None),
        (DCF_NOPAT, "Net Operating Profit After Tax (NOPAT)", FONT_FORMULA_BOLD, None, BORDER_SUBTOTAL),
        (DCF_DA, "Plus: Depreciation & Amortization (D&A)", FONT_LINK, None, None),
        (DCF_EBITDA, "Memo: GAAP EBITDA (EBIT + D&A)", FONT_FORMULA_BOLD, None, None),
        (DCF_CAPEX, "Less: Capital Expenditures (CapEx)", FONT_LINK, None, None),
        (DCF_DNWC, "Less: Change in Operating NWC (+ = Cash Outflow)", FONT_LINK, None, None),
        (DCF_UFCF, "Unlevered Free Cash Flow (UFCF)", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, BORDER_TOTAL),
        (DCF_UFCF_M, "UFCF Margin (% of Revenue)", FONT_ITALIC, None, None),
        (DCF_PERIOD, "Mid-Year Discount Period (t - 0.5)", FONT_FORMULA, None, None),
        (DCF_DF, "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))", FONT_FORMULA, None, None),
        (DCF_PV_UFCF, "Present Value of Unlevered FCF", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, BORDER_SUBTOTAL),
    ]
    for rr, lbl, fnt, fl, brd in ufcf_rows:
        set_cell(ws_dcf, rr, 1, lbl, font=fnt, fill=fl, align=ALIGN_L, border=brd)

    # Col 2 (B) = FY2026E anchor (IS col F=6, CF col F=6, BS col G=7)
    # Cols 3..7 (C..G) = FY2027E..FY2031E (IS cols G..K = 7..11, CF cols G..K = 7..11, BS cols H..L = 8..12)
    for k, d_col in enumerate(range(2, 8)):
        d_let = get_column_letter(d_col)
        is_col = 6 + k  # 6=F (FY26E), 7=G (FY27E) .. 11=K (FY31E)
        is_let = get_column_letter(is_col)
        bs_let = get_column_letter(is_col + 1)  # 7=G (FY26E) .. 12=L (FY31E)

        set_cell(ws_dcf, DCF_REV, d_col, f"='Income Statement'!{is_let}{IS_REV}", font=FONT_LINK_BOLD, num_fmt=FMT_CURR)
        if k > 0:
            p_dlet = get_column_letter(d_col - 1)
            set_cell(ws_dcf, DCF_REV_G, d_col, f"={d_let}{DCF_REV}/{p_dlet}{DCF_REV}-1", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_dcf, DCF_GP, d_col, f"='Income Statement'!{is_let}{IS_GP}", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, DCF_GM, d_col, f"={d_let}{DCF_GP}/{d_let}{DCF_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_dcf, DCF_RD, d_col, f"='Income Statement'!{is_let}{IS_RD}", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, DCF_SGA, d_col, f"='Income Statement'!{is_let}{IS_SGA}", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, DCF_IPRD_SPEC, d_col, f"='Income Statement'!{is_let}{IS_IPRD}+'Income Statement'!{is_let}{IS_SPEC}", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, DCF_EBIT, d_col, f"={d_let}{DCF_GP}-{d_let}{DCF_RD}-{d_let}{DCF_SGA}-{d_let}{DCF_IPRD_SPEC}",
                 font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, DCF_EBIT_M, d_col, f"={d_let}{DCF_EBIT}/{d_let}{DCF_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_dcf, DCF_CASH_TAX, d_col, f"={d_let}{DCF_EBIT}*'Income Statement'!{is_let}{IS_ETR}", font=FONT_FORMULA, num_fmt=FMT_CURR)
        set_cell(ws_dcf, DCF_NOPAT, d_col, f"={d_let}{DCF_EBIT}-{d_let}{DCF_CASH_TAX}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, DCF_DA, d_col, f"='Cash Flow Statement'!{is_let}{CF_DA}", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, DCF_EBITDA, d_col, f"={d_let}{DCF_EBIT}+{d_let}{DCF_DA}", font=FONT_FORMULA_BOLD, num_fmt=FMT_CURR)
        set_cell(ws_dcf, DCF_CAPEX, d_col, f"=-'Cash Flow Statement'!{is_let}{CF_CAPEX}", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, DCF_DNWC, d_col, f"='Balance Sheet'!{bs_let}{BS_DNWC}", font=FONT_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, DCF_UFCF, d_col, f"={d_let}{DCF_NOPAT}+{d_let}{DCF_DA}-{d_let}{DCF_CAPEX}-{d_let}{DCF_DNWC}",
                 font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_dcf, DCF_UFCF_M, d_col, f"={d_let}{DCF_UFCF}/{d_let}{DCF_REV}", font=FONT_ITALIC, num_fmt=FMT_PCT)

        if k > 0:  # Explicit 5-year discounting for FY2027E..FY2031E (t = 1..5 -> mid-year 0.5..4.5)
            set_cell(ws_dcf, DCF_PERIOD, d_col, f"={k}-0.5", font=FONT_FORMULA, num_fmt="0.0", align=ALIGN_C)
            set_cell(ws_dcf, DCF_DF, d_col, f"=1/(1+$C$21)^{d_let}{DCF_PERIOD}", font=FONT_FORMULA, num_fmt="0.0000")
            set_cell(ws_dcf, DCF_PV_UFCF, d_col, f"={d_let}{DCF_UFCF}*{d_let}{DCF_DF}",
                     font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR, border=BORDER_SUBTOTAL)
        else:
            set_cell(ws_dcf, DCF_PERIOD, d_col, "Anchor", font=FONT_ITALIC, align=ALIGN_C)
            set_cell(ws_dcf, DCF_DF, d_col, "-", font=FONT_ITALIC, align=ALIGN_C)
            set_cell(ws_dcf, DCF_PV_UFCF, d_col, "-", font=FONT_ITALIC, align=ALIGN_C)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 47..66)
    style_banner(ws_dcf, 47, 7, "3. TERMINAL VALUE (PERPETUITY GROWTH) & ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
    style_col_headers(ws_dcf, 48, ["Valuation Line Item", "Unit", "Value", "Formula / Convention Note", "", "", ""], start_col=1)

    DCF_TV_UFCF = 49
    DCF_TV_G = 50
    DCF_TV_UNDISC = 51
    DCF_TV_DF = 52
    DCF_SUM_PV_FCF = 54
    DCF_PV_TV = 55
    DCF_EV = 56
    DCF_LESS_DEBT = 57
    DCF_LESS_PREF = 58
    DCF_LESS_NCI = 59
    DCF_PLUS_CASH = 60
    DCF_PLUS_INV = 61
    DCF_EQ_VAL = 62
    DCF_SHARES = 63
    DCF_PRICE_PERP = 64
    DCF_UPSIDE_PERP = 65

    bridge_rows = [
        (DCF_TV_UFCF,    "Terminal Year (FY2031E) Unlevered FCF", "$M", f"=G{DCF_UFCF}", FONT_FORMULA, None, FMT_CURR, None, "Year 5 Explicit UFCF"),
        (DCF_TV_G,       "Terminal Growth Rate (g)", "%", f"=Scenarios!B{SCEN_ACT_TG}", FONT_LINK_BOLD, None, FMT_PCT2, None, "Linked to Scenarios Active g (<= 3.5% & < WACC)"),
        (DCF_TV_UNDISC,  "Undiscounted Perpetuity Terminal Value", "$M", f"=C{DCF_TV_UFCF}*(1+C{DCF_TV_G})/($C$21-C{DCF_TV_G})", FONT_FORMULA_BOLD, None, FMT_CURR, None, "Gordon Growth: UFCF_5 × (1 + g) / (WACC - g)"),
        (DCF_TV_DF,      "Terminal Discount Factor (Mid-Year Perpetuity, N - 0.5)", "x", f"=1/(1+$C$21)^$G${DCF_PERIOD}", FONT_FORMULA, None, "0.0000", None, "Mid-year perpetuity convention: 1 / (1 + WACC)^4.5"),
        (DCF_SUM_PV_FCF, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", "$M", f"=SUM(C{DCF_PV_UFCF}:G{DCF_PV_UFCF})", FONT_FORMULA, None, FMT_CURR, None, "5-Year Explicit Cash Flow PV"),
        (DCF_PV_TV,      "PV of Terminal Value (Perpetuity Growth)", "$M", f"=C{DCF_TV_UNDISC}*C{DCF_TV_DF}", FONT_FORMULA, None, FMT_CURR, None, "Named Range: PV_TerminalValue"),
        (DCF_EV,         "Implied Enterprise Value (EV)", "$M", f"=C{DCF_SUM_PV_FCF}+C{DCF_PV_TV}", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, FMT_CURR, BORDER_SUBTOTAL, "Named Range: EnterpriseValue"),
        (DCF_LESS_DEBT,  "Less: Total Gross Debt (Q3 2026A)", "$M", "=-C15", FONT_FORMULA, None, FMT_CURR, None, "ST + LT Debt ($49,503M); ASC 842 op leases excluded"),
        (DCF_LESS_PREF,  "Less: Preferred Stock", "$M", "=-C16", FONT_FORMULA, None, FMT_CURR, None, "$0M"),
        (DCF_LESS_NCI,   "Less: Non-Controlling Interest (NCI)", "$M", "=-C17", FONT_FORMULA, None, FMT_CURR, None, "$0M"),
        (DCF_PLUS_CASH,  "Plus: Cash and Cash Equivalents (Q3 2026A)", "$M", "=C18", FONT_FORMULA, None, FMT_CURR, None, "$4,885M"),
        (DCF_PLUS_INV,   "Plus: Noncurrent Equity & Marketable Investments (Q3 2026A)", "$M", "=C19", FONT_FORMULA, None, FMT_CURR, None, "$4,013M"),
        (DCF_EQ_VAL,     "Implied Equity Value", "$M", f"=SUM(C{DCF_EV}:C{DCF_PLUS_INV})", FONT_FORMULA_BOLD, None, FMT_CURR, BORDER_SUBTOTAL, "EV - Debt - Pref - NCI + Cash + Investments"),
        (DCF_SHARES,     "Fully Diluted Shares Outstanding (TSM)", "M", "=C13", FONT_FORMULA, None, FMT_NUM, None, "Basic (890.75M) + Unvested RSUs (2.30M) + Options (0)"),
        (DCF_PRICE_PERP, "Implied Share Price (Perpetuity Growth DCF)", "$/sh", f"=C{DCF_EQ_VAL}/C{DCF_SHARES}", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, FMT_PRICE, BORDER_TOTAL, "Primary Intrinsic DCF Value per Share"),
        (DCF_UPSIDE_PERP,"Implied Upside / (Downside) vs. Current Price", "%", f"=C{DCF_PRICE_PERP}/C8-1", FONT_FORMULA_BOLD, None, FMT_PCT, None, "vs. $1,392.38 (Nov 27, 2026)"),
    ]
    for rr, lbl, unit, fml, fnt, fl, fmt, brd, note in bridge_rows:
        set_cell(ws_dcf, rr, 1, lbl, font=FONT_FORMULA_BOLD if rr in (DCF_EV, DCF_EQ_VAL, DCF_PRICE_PERP) else FONT_FORMULA, align=ALIGN_L, fill=fl, border=brd)
        set_cell(ws_dcf, rr, 2, unit, font=FONT_FORMULA, align=ALIGN_C, fill=fl, border=brd)
        set_cell(ws_dcf, rr, 3, fml, font=fnt, fill=fl, num_fmt=fmt, border=brd)
        set_cell(ws_dcf, rr, 4, note, font=FONT_ITALIC, align=ALIGN_L, fill=fl, border=brd)

    # Section 4: Cross-Checks & Exit Multiple Terminal Value Method (Rows 68..78)
    style_banner(ws_dcf, 68, 7, "4. VALUATION CROSS-CHECKS & EXIT MULTIPLE METHOD (END-OF-YEAR DISCOUNTING)")
    style_col_headers(ws_dcf, 69, ["Cross-Check / Exit Multiple Metric", "Unit", "Value", "Methodology / Diagnostic Note", "", "", ""], start_col=1)

    DCF_TV_PCT = 70
    DCF_IMP_EV_Y1 = 71
    DCF_IMP_EXIT_M = 72
    DCF_EXIT_MULT = 73
    DCF_EXIT_TV_UNDISC = 74
    DCF_EXIT_PV_TV = 75
    DCF_EXIT_EV = 76
    DCF_PRICE_EXIT = 77
    DCF_UPSIDE_EXIT = 78

    exit_rows = [
        (DCF_TV_PCT,        "Terminal Value % of Enterprise Value (Diagnostic)", "%", f"=C{DCF_PV_TV}/C{DCF_EV}", FONT_FORMULA_BOLD, None, FMT_PCT, None,
         "High-growth reinvestment profile drives >70% TV weight (disclosed; NOT assumption-tuned)"),
        (DCF_IMP_EV_Y1,     "Implied EV / Year 1 (FY2027E) GAAP EBITDA", "x", f"=C{DCF_EV}/C{DCF_EBITDA}", FONT_FORMULA, None, FMT_MULT, None, "Cross-check vs. large-cap biopharma trading comps"),
        (DCF_IMP_EXIT_M,    "Implied Exit EV / FY2031E EBITDA (End-of-Year Equiv.)", "x", f"=C{DCF_TV_UNDISC}*(1+$C$21)^0.5/G{DCF_EBITDA}", FONT_FORMULA, None, FMT_MULT, None, "Compounds mid-year Perpetuity TV half-year to t=5.0"),
        (DCF_EXIT_MULT,     "Active Exit EV / FY2031E GAAP EBITDA Multiple", "x", f"=Scenarios!B{SCEN_ACT_EXIT}", FONT_LINK_BOLD, None, FMT_MULT, None, "Linked to Scenarios Active Exit Multiple (Bear 16x / Base 20x / Bull 23x)"),
        (DCF_EXIT_TV_UNDISC,"Undiscounted Exit Multiple Terminal Value", "$M", f"=G{DCF_EBITDA}*C{DCF_EXIT_MULT}", FONT_FORMULA, None, FMT_CURR, None, "FY2031E GAAP EBITDA × Active Exit Multiple"),
        (DCF_EXIT_PV_TV,    "PV of Exit Multiple TV (Strict End-of-Year t = 5.0)", "$M", f"=C{DCF_EXIT_TV_UNDISC}/(1+$C$21)^($G${DCF_PERIOD}+0.5)", FONT_FORMULA, None, FMT_CURR, None, "Strictly discounted by (1 + WACC)^5.0 (NEVER 4.5)"),
        (DCF_EXIT_EV,       "Implied Enterprise Value (Exit Multiple Method)", "$M", f"=C{DCF_SUM_PV_FCF}+C{DCF_EXIT_PV_TV}", FONT_FORMULA_BOLD, None, FMT_CURR, BORDER_SUBTOTAL, "PV of Explicit UFCFs + PV of Exit Multiple TV"),
        (DCF_PRICE_EXIT,    "Implied Share Price (Exit Multiple DCF)", "$/sh", f"=(C{DCF_EXIT_EV}+SUM(C{DCF_LESS_DEBT}:C{DCF_PLUS_INV}))/C{DCF_SHARES}", FONT_FORMULA_BOLD, FILL_HIGHLIGHT, FMT_PRICE, BORDER_TOTAL, "Cross-check DCF Value per Share"),
        (DCF_UPSIDE_EXIT,   "Implied Upside / (Downside) — Exit Multiple DCF", "%", f"=C{DCF_PRICE_EXIT}/C8-1", FONT_FORMULA_BOLD, None, FMT_PCT, None, "vs. $1,392.38 (Nov 27, 2026)"),
    ]
    for rr, lbl, unit, fml, fnt, fl, fmt, brd, note in exit_rows:
        set_cell(ws_dcf, rr, 1, lbl, font=FONT_FORMULA_BOLD if rr in (DCF_TV_PCT, DCF_EXIT_EV, DCF_PRICE_EXIT) else FONT_FORMULA, align=ALIGN_L, fill=fl, border=brd)
        set_cell(ws_dcf, rr, 2, unit, font=FONT_FORMULA, align=ALIGN_C, fill=fl, border=brd)
        set_cell(ws_dcf, rr, 3, fml, font=fnt, fill=fl, num_fmt=fmt, border=brd)
        set_cell(ws_dcf, rr, 4, note, font=FONT_ITALIC, align=ALIGN_L, fill=fl, border=brd)

    # Section 5: Live-Formula 5x5 Sensitivity Analysis (Rows 81..98 — ZERO What-If Data Tables!)
    style_banner(ws_dcf, 81, 7, "5. SENSITIVITY ANALYSIS — LIVE-FORMULA 5×5 GRIDS (WACC × TERMINAL GROWTH & WACC × EXIT MULTIPLE)")

    # Grid 1: WACC vs. Terminal Growth Rate (Perpetuity Method, Rows 83..88, Cols B..G)
    SENS1_HDR = 83
    set_cell(ws_dcf, SENS1_HDR, 1, "Implied Share Price ($/sh)", font=FONT_COLHDR, fill=FILL_SUBHDR, align=ALIGN_L, border=BORDER_HEADER)
    set_cell(ws_dcf, SENS1_HDR, 2, "WACC \\ Terminal g", font=FONT_COLHDR, fill=FILL_SUBHDR, align=ALIGN_C, border=BORDER_HEADER)
    # Center col E (col 5) = live Terminal Growth C50; steps ±25bps / ±50bps
    g_formulas = ["=E83-0.0050", "=E83-0.0025", f"=C{DCF_TV_G}", "=E83+0.0025", "=E83+0.0050"]
    for idx_g, fml_g in enumerate(g_formulas):
        set_cell(ws_dcf, SENS1_HDR, 3 + idx_g, fml_g, font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_PCT2, align=ALIGN_C, border=BORDER_HEADER)

    # Row axis in Col B (Rows 84..88); center row 86 = live WACC C21; steps ±50bps / ±100bps
    w_formulas1 = ["=B86-0.0100", "=B86-0.0050", "=C21", "=B86+0.0050", "=B86+0.0100"]
    for idx_w, fml_w in enumerate(w_formulas1):
        rr = 84 + idx_w
        set_cell(ws_dcf, rr, 1, "Base WACC" if idx_w == 2 else "", font=FONT_ITALIC, align=ALIGN_R)
        set_cell(ws_dcf, rr, 2, fml_w, font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_PCT2, align=ALIGN_C, border=BORDER_HEADER)
        for idx_g in range(5):
            col = 3 + idx_g
            c_let = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT DCF formula with WACC <= g guard!
            sens_fml = (
                f'=IF($B{rr}<={c_let}${SENS1_HDR},"NM",'
                f'(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+$B{rr})^$C${DCF_PERIOD}:$G${DCF_PERIOD}))'
                f'+(($G${DCF_UFCF}*(1+{c_let}${SENS1_HDR})/($B{rr}-{c_let}${SENS1_HDR}))/((1+$B{rr})^$G${DCF_PERIOD}))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13)'
            )
            is_center = (idx_w == 2 and idx_g == 2)
            set_cell(ws_dcf, rr, col, sens_fml,
                     font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_HIGHLIGHT if is_center else FILL_WHITE,
                     num_fmt=FMT_PRICE, border=BORDER_TOTAL if is_center else BORDER_GRID)

    # Grid 2: WACC vs. Exit EV/EBITDA Multiple (Exit Multiple Method, Rows 91..96, Cols B..G)
    SENS2_HDR = 91
    set_cell(ws_dcf, SENS2_HDR, 1, "Exit Multiple Price ($/sh)", font=FONT_COLHDR, fill=FILL_SUBHDR, align=ALIGN_L, border=BORDER_HEADER)
    set_cell(ws_dcf, SENS2_HDR, 2, "WACC \\ Exit Multiple", font=FONT_COLHDR, fill=FILL_SUBHDR, align=ALIGN_C, border=BORDER_HEADER)
    m_formulas = ["=E91-4.0", "=E91-2.0", f"=C{DCF_EXIT_MULT}", "=E91+2.0", "=E91+4.0"]
    for idx_m, fml_m in enumerate(m_formulas):
        set_cell(ws_dcf, SENS2_HDR, 3 + idx_m, fml_m, font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_MULT, align=ALIGN_C, border=BORDER_HEADER)

    w_formulas2 = ["=B94-0.0100", "=B94-0.0050", "=C21", "=B94+0.0050", "=B94+0.0100"]
    for idx_w, fml_w in enumerate(w_formulas2):
        rr = 92 + idx_w
        set_cell(ws_dcf, rr, 1, "Base WACC" if idx_w == 2 else "", font=FONT_ITALIC, align=ALIGN_R)
        set_cell(ws_dcf, rr, 2, fml_w, font=FONT_FORMULA_BOLD, fill=FILL_SUBHDR, num_fmt=FMT_PCT2, align=ALIGN_C, border=BORDER_HEADER)
        for idx_m in range(5):
            col = 3 + idx_m
            c_let = get_column_letter(col)
            # Strict end-of-year (t = N = 5.0 = $G$43 + 0.5) discounting on Exit Multiple TV!
            sens_fml2 = (
                f'=(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF}/((1+$B{rr})^$C${DCF_PERIOD}:$G${DCF_PERIOD}))'
                f'+(($G${DCF_EBITDA}*{c_let}${SENS2_HDR})/((1+$B{rr})^($G${DCF_PERIOD}+0.5)))'
                f'+(-$C$15-$C$16-$C$17+$C$18+$C$19))/$C$13'
            )
            is_center = (idx_w == 2 and idx_m == 2)
            set_cell(ws_dcf, rr, col, sens_fml2,
                     font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                     fill=FILL_HIGHLIGHT if is_center else FILL_WHITE,
                     num_fmt=FMT_PRICE, border=BORDER_TOTAL if is_center else BORDER_GRID)

    set_col_widths(ws_dcf, {1: 48, 2: 20, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16})

    # Define ALL canonical workbook-level named ranges for validate_dcf.py!
    defined_ranges = {
        "Case": "Scenarios!$B$4",
        "DCF_WACC": "WACC!$C$30",
        "TerminalGrowth": f"DCF!$C${DCF_TV_G}",
        "TerminalGrowth_Bear": BEAR_TG_CELL,
        "TerminalGrowth_Base": BASE_TG_CELL,
        "TerminalGrowth_Bull": BULL_TG_CELL,
        "PV_TerminalValue": f"DCF!$C${DCF_PV_TV}",
        "EnterpriseValue": f"DCF!$C${DCF_EV}",
    }
    for name, ref in defined_ranges.items():
        wb.defined_names[name] = DefinedName(name, attr_text=ref)

    # ==========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Large-Cap Biopharma Peers + Mandatory Stats)
    # Verified S&P Global Market Intelligence / StockAnalysis Data (Nov 25–27, 2026)
    # ==========================================================================
    add_title_block(
        ws_comps,
        "ELI LILLY AND COMPANY (NYSE: LLY) — COMPARABLE COMPANIES ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data: S&P Global Market Intelligence via StockAnalysis (Nov 25–27, 2026) | Units: $B except Price"
    )
    style_banner(ws_comps, 4, 15, "1. LARGE-CAP BIOPHARMA PEER GROUP — OPERATING & TRADING MULTIPLES")
    comp_headers = [
        "Company", "Ticker", "Share Price ($)", "Market Cap ($B)", "Net Debt ($B)", "Enterprise Value ($B)",
        "LTM Rev ($B)", "LTM EBITDA ($B)", "LTM EBITDA Margin", "3Y Rev CAGR Est.", "ROIC (%)",
        "LTM EV / Rev", "LTM EV / EBITDA", "Forward P/E", "Forward P/S"
    ]
    style_col_headers(ws_comps, 5, comp_headers, start_col=1)

    # 8 Peers (all exact S&P Global Market Intelligence / StockAnalysis Nov 25-27, 2026)
    # Tuple: (Name, Ticker, Price, MktCap_B, NetDebt_B, LTM_Rev_B, LTM_EBITDA_B, Rev3Y_CAGR, ROIC, Fwd_PE, Fwd_PS)
    PEERS = [
        ("Novo Nordisk A/S",        "NVO",  41.07, 181.09, 12.89, 50.70, 27.59, 0.0227, 0.4869, 12.37, 3.92),
        ("Johnson & Johnson",       "JNJ", 275.51, 663.24, 27.42, 99.34, 34.50, 0.0731, 0.2225, 24.73, 6.27),
        ("AbbVie Inc.",             "ABBV",288.45, 520.53, 70.54, 66.01, 31.85, 0.0926, 0.1962, 18.68, 7.19),
        ("Merck & Co., Inc.",       "MRK", 140.06, 345.85, 44.25, 67.38, 29.49, 0.0450, 0.1483, 16.69, 5.10),
        ("Novartis AG",             "NVS", 155.29, 290.91, 39.91, 57.36, 24.07, 0.0492, 0.2143, 15.84, 4.80),
        ("AstraZeneca PLC",         "AZN", 184.21, 282.30, 25.84, 62.38, 21.28, 0.0679, 0.1800, 16.89, 4.27),
        ("Amgen Inc.",              "AMGN",473.94, 253.82, 40.81, 38.90, 17.63, 0.0559, 0.2052, 19.38, 6.15),
        ("Vertex Pharmaceuticals",  "VRTX",563.92, 143.03, -3.35, 12.95,  5.10, 0.1129, 0.2409, 29.90, 9.97),
    ]

    for idx_p, p in enumerate(PEERS):
        rr = 6 + idx_p
        name, tkr, px, mc, nd, rev, ebitda, g3y, roic, fpe, fps = p
        cmt = f"Source: S&P Global Market Intelligence via StockAnalysis ({tkr}, Nov 25–27, 2026)"
        set_cell(ws_comps, rr, 1, name, font=FONT_FORMULA, align=ALIGN_L)
        set_cell(ws_comps, rr, 2, tkr, font=FONT_FORMULA_BOLD, align=ALIGN_C)
        set_cell(ws_comps, rr, 3, px, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, comment=cmt)
        set_cell(ws_comps, rr, 4, mc, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR_DEC, comment=cmt)
        set_cell(ws_comps, rr, 5, nd, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR_DEC, comment=cmt)
        set_cell(ws_comps, rr, 6, f"=D{rr}+E{rr}", font=FONT_FORMULA, num_fmt=FMT_CURR_DEC)
        set_cell(ws_comps, rr, 7, rev, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR_DEC, comment=cmt)
        set_cell(ws_comps, rr, 8, ebitda, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_CURR_DEC, comment=cmt)
        set_cell(ws_comps, rr, 9, f"=IFERROR(H{rr}/G{rr},\"NM\")", font=FONT_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws_comps, rr, 10, g3y, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment=cmt)
        set_cell(ws_comps, rr, 11, roic, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment=cmt)
        set_cell(ws_comps, rr, 12, f"=IFERROR(F{rr}/G{rr},\"NM\")", font=FONT_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comps, rr, 13, f"=IFERROR(F{rr}/H{rr},\"NM\")", font=FONT_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comps, rr, 14, fpe, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment=cmt)
        set_cell(ws_comps, rr, 15, fps, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment=cmt)

    # Mandatory Peer Group Statistical Summary (Rows 15..19: Max, 75th, Median, 25th, Min)
    STAT_ROWS = [
        (15, "Maximum",         "MAX({c}6:{c}13)"),
        (16, "75th Percentile", "PERCENTILE({c}6:{c}13,0.75)"),
        (17, "Median",          "MEDIAN({c}6:{c}13)"),
        (18, "25th Percentile", "PERCENTILE({c}6:{c}13,0.25)"),
        (19, "Minimum",         "MIN({c}6:{c}13)"),
    ]
    for rr, lbl, pat in STAT_ROWS:
        is_med = (rr == 17)
        fl = FILL_HIGHLIGHT if is_med else FILL_INPUT
        fnt = FONT_FORMULA_BOLD if is_med else FONT_FORMULA
        brd = BORDER_SUBTOTAL if is_med else None
        set_cell(ws_comps, rr, 1, f"Peer Group — {lbl}", font=fnt, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_comps, rr, 2, "", font=fnt, fill=fl, border=brd)
        set_cell(ws_comps, rr, 3, "", font=fnt, fill=fl, border=brd)
        for col in range(4, 16):
            c_let = get_column_letter(col)
            fmt = FMT_CURR_DEC if col <= 8 else (FMT_PCT if col <= 11 else FMT_MULT)
            set_cell(ws_comps, rr, col, f'=IFERROR({pat.format(c=c_let)},"NM")', font=fnt, fill=fl, num_fmt=fmt, border=brd)

    # Subject Company Row: Eli Lilly (Row 21 — Linked Live to Model!)
    LLY_ROW = 21
    set_cell(ws_comps, LLY_ROW, 1, "Eli Lilly and Company (Subject — Core / NTM Basis)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_comps, LLY_ROW, 2, "LLY", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_comps, LLY_ROW, 3, "=DCF!C8", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_comps, LLY_ROW, 4, "=DCF!C14/1000", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_comps, LLY_ROW, 5, "=(DCF!C15-DCF!C18-DCF!C19)/1000", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_comps, LLY_ROW, 6, f"=D{LLY_ROW}+E{LLY_ROW}", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL)
    # LTM Q3 2026 Revenue ($86.46B) & Core EBITDA ($46.49B) as inputs for apples-to-apples LTM peer comparison
    set_cell(ws_comps, LLY_ROW, 7, 86.46, font=FONT_INPUT_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL,
             comment="Source: LLY LTM Q3 2026 Revenue ($65,179 + $67,170 - $45,887 = $86,462M; FY25 10-K & Q3 26 10-Q)")
    set_cell(ws_comps, LLY_ROW, 8, 46.49, font=FONT_INPUT_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_CURR_DEC, border=BORDER_TOTAL,
             comment="Source: LLY LTM Q3 2026 Core EBITDA ($44.32B Core EBIT + $2.17B D&A; S&P Global / Q3 26 10-Q)")
    set_cell(ws_comps, LLY_ROW, 9, f"=H{LLY_ROW}/G{LLY_ROW}", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, LLY_ROW, 10, "=('Income Statement'!I6/'Income Statement'!F6)^(1/3)-1", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, LLY_ROW, 11, 0.4972, font=FONT_INPUT_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL,
             comment="Source: S&P Global Market Intelligence LTM ROIC (Nov 27, 2026)")
    set_cell(ws_comps, LLY_ROW, 12, f"=F{LLY_ROW}/G{LLY_ROW}", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, LLY_ROW, 13, f"=F{LLY_ROW}/H{LLY_ROW}", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    # Forward P/E = Current Price / FY2027E Non-GAAP EPS; Forward P/S = Mkt Cap / FY2027E Revenue
    set_cell(ws_comps, LLY_ROW, 14, "=C21/'Income Statement'!G44", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, LLY_ROW, 15, "=D21/('Income Statement'!G6/1000)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_MULT, border=BORDER_TOTAL)

    # Section 2: Implied Trading Comps Valuation for Eli Lilly (Rows 24..34)
    # Rationale: LLY's 3Y revenue CAGR (~16%–22%) and ROIC (~50%) are 2.5x–3x large-cap pharma median (6.2% growth, 21.0% ROIC).
    # Therefore we apply a growth-tier peer range anchored between Peer 75th Percentile (19.0x EV/EBITDA / 20.7x Fwd P/E)
    # and High-Growth Biopharma Benchmark VRTX (27.4x EV/EBITDA / 29.9x Fwd P/E):
    #   - NTM EV/EBITDA (FY2027E Core EBITDA): Low 20.0x (≈75th pct) | Base 22.5x (Growth-Adjusted) | High 26.0x (VRTX-tier)
    #   - NTM P/E (FY2027E Non-GAAP EPS):      Low 26.0x            | Base 29.5x (Growth-Adjusted) | High 33.0x
    style_banner(ws_comps, 24, 8, "2. IMPLIED VALUATION — GROWTH-ADJUSTED BIOPHARMA TRADING MULTIPLES (FY2027E NTM BASIS)")
    style_col_headers(ws_comps, 25, ["Valuation Metric", "LLY FY2027E Base", "Low Multiple", "Base Multiple", "High Multiple", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)"], start_col=1)

    # Row 26: NTM EV / Core EBITDA (FY2027E Core EBITDA = 'Income Statement'!G40)
    set_cell(ws_comps, 26, 1, "EV / FY2027E Core EBITDA ($M)", font=FONT_FORMULA_BOLD, align=ALIGN_L)
    set_cell(ws_comps, 26, 2, "='Income Statement'!G40", font=FONT_LINK, num_fmt=FMT_CURR)
    set_cell(ws_comps, 26, 3, 20.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="[ASSUMPTION] Near peer 75th percentile (~19.0x)")
    set_cell(ws_comps, 26, 4, 22.5, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="[ASSUMPTION] Growth-adjusted premium (3x peer median rev growth & 2.4x ROIC; discount to VRTX 27.4x)")
    set_cell(ws_comps, 26, 5, 26.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="[ASSUMPTION] High-growth biopharma benchmark (near VRTX 27.4x)")
    for j_c, col_m in enumerate([3, 4, 5]):
        m_let = get_column_letter(col_m)
        # Implied Price = (EBITDA * Mult - Net Debt) / Diluted Shares
        set_cell(ws_comps, 26, 6 + j_c, f"=(B26*{m_let}26-DCF!$C$15+DCF!$C$18+DCF!$C$19)/DCF!$C$13",
                 font=FONT_FORMULA_BOLD if j_c == 1 else FONT_FORMULA,
                 fill=FILL_HIGHLIGHT if j_c == 1 else None, num_fmt=FMT_PRICE)

    # Row 27: NTM P/E (FY2027E Non-GAAP EPS = 'Income Statement'!G44)
    set_cell(ws_comps, 27, 1, "Price / FY2027E Non-GAAP EPS ($/sh)", font=FONT_FORMULA_BOLD, align=ALIGN_L)
    set_cell(ws_comps, 27, 2, "='Income Statement'!G44", font=FONT_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 27, 3, 25.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="[ASSUMPTION] Premium to peer 75th pct (20.7x) reflecting >25% EPS growth")
    set_cell(ws_comps, 27, 4, 29.0, font=FONT_INPUT_BOLD, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="[ASSUMPTION] In line with high-growth biopharma peer VRTX (29.9x) & LLY 1.4x PEG")
    set_cell(ws_comps, 27, 5, 33.0, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_MULT, comment="[ASSUMPTION] Bull re-rating on retatrutide & Medicare expansion")
    for j_c, col_m in enumerate([3, 4, 5]):
        m_let = get_column_letter(col_m)
        set_cell(ws_comps, 27, 6 + j_c, f"=B27*{m_let}27",
                 font=FONT_FORMULA_BOLD if j_c == 1 else FONT_FORMULA,
                 fill=FILL_HIGHLIGHT if j_c == 1 else None, num_fmt=FMT_PRICE)

    # Row 28: Blended Trading Comps Average
    set_cell(ws_comps, 28, 1, "Blended Trading Comps Implied Share Price (50/50)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)
    for col in range(2, 6):
        set_cell(ws_comps, 28, col, "", font=FONT_FORMULA, fill=FILL_HIGHLIGHT, border=BORDER_TOTAL)
    for col in [6, 7, 8]:
        c_let = get_column_letter(col)
        set_cell(ws_comps, 28, col, f"=AVERAGE({c_let}26:{c_let}27)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    set_col_widths(ws_comps, {1: 36, 2: 14, 3: 14, 4: 15, 5: 14, 6: 16, 7: 16, 8: 16, 9: 15, 10: 14, 11: 12, 12: 13, 13: 14, 14: 13, 15: 12})

    # ==========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION
    # ==========================================================================
    add_title_block(
        ws_val,
        "ELI LILLY AND COMPANY (NYSE: LLY) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%"
    )
    style_banner(ws_val, 4, 8, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS")
    style_col_headers(ws_val, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base ($/sh)", "Implied Return (Base)", "Methodology Notes"], start_col=1)

    # Rows 6..10:
    # Row 6: DCF — Perpetuity Growth (Low = DCF!D87 [WACC+50bps, g-25bps], Base = DCF!C64, High = DCF!F85 [WACC-50bps, g+25bps]) -> 45% weight
    # Row 7: DCF — Exit Multiple (Low = DCF!D95 [WACC+50bps, Mult-2x], Base = DCF!C77, High = DCF!F93 [WACC-50bps, Mult+2x]) -> 25% weight
    # Row 8: Trading Comps — NTM EV/EBITDA (Comps!F26..H26) -> 15% weight
    # Row 9: Trading Comps — NTM P/E (Comps!F27..H27) -> 15% weight
    # Row 10: 52-Week Trading Range ($850.51 – $1,475.25, Current $1,392.38) -> 0% weight (Reference only)
    # Row 11: Wall Street Consensus Target ($1,470.06 mean, 31 analysts; S&P Global) -> 0% weight (Cross-check only)
    val_methods = [
        (6,  "DCF — Perpetuity Growth (Primary, Mid-Year)", "=DCF!D87", f"=DCF!C{DCF_PRICE_PERP}", "=DCF!F85", 0.45,
         "±50bps WACC / ±25bps g sensitivity range around 7.78% WACC & 3.00% g"),
        (7,  "DCF — Exit Multiple (End-of-Year t = 5.0)",   "=DCF!D95", f"=DCF!C{DCF_PRICE_EXIT}", "=DCF!F93", 0.25,
         "±50bps WACC / ±2.0x Exit EV/EBITDA range around 20.0x FY31E EBITDA"),
        (8,  "Trading Comps — FY2027E EV / Core EBITDA",    "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.15,
         "20.0x – 22.5x – 26.0x FY2027E Core EBITDA (growth-adjusted peer tier)"),
        (9,  "Trading Comps — FY2027E Non-GAAP P/E",        "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", 0.15,
         "25.0x – 29.0x – 33.0x FY2027E Non-GAAP EPS (aligned with VRTX/PEG)"),
        (10, "52-Week Trading Range (Reference Only)",      850.51, "=DCF!C8", 1475.25, 0.00,
         "Nov 2025 – Nov 2026 NYSE intraday range (0% target weight)"),
        (11, "Consensus Analyst Target (Cross-Check Only)", 1250.00, 1470.06, 1750.00, 0.00,
         "S&P Global Market Intelligence mean $1,470.06 across 31 analysts (0% weight)"),
    ]
    for rr, lbl, lo, bs, hi, wt, note in val_methods:
        set_cell(ws_val, rr, 1, lbl, font=FONT_FORMULA_BOLD if wt > 0 else FONT_ITALIC, align=ALIGN_L)
        for j_v, v in enumerate([lo, bs, hi]):
            is_f = isinstance(v, str) and v.startswith("=")
            set_cell(ws_val, rr, 2 + j_v, v,
                     font=FONT_LINK if is_f else FONT_INPUT,
                     fill=None if is_f else FILL_INPUT,
                     num_fmt=FMT_PRICE,
                     comment=None if is_f else f"Source: {note}")
        set_cell(ws_val, rr, 5, wt, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="[ASSUMPTION] Valuation methodology weight")
        set_cell(ws_val, rr, 6, f"=C{rr}*E{rr}", font=FONT_FORMULA, num_fmt=FMT_CURR_DEC)
        set_cell(ws_val, rr, 7, f"=C{rr}/DCF!$C$8-1", font=FONT_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws_val, rr, 8, note, font=FONT_ITALIC, align=ALIGN_L)

    # Row 12: Blended 12-Month Target Price Summary
    set_cell(ws_val, 12, 1, "BLENDED 12-MONTH PRICE TARGET (WEIGHTED)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 2, "=SUMPRODUCT(B6:B9,E6:E9)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 3, "=SUM(F6:F11)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 4, "=SUMPRODUCT(D6:D9,E6:E9)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 5, "=SUM(E6:E11)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 6, "=SUM(F6:F11)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 7, "=C12/DCF!$C$8-1", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 12, 8, "70% Intrinsic DCF (45% Perp + 25% Exit) / 30% Trading Comps", font=FONT_ITALIC, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)

    # Section 2: Rating Box & Key Output Summary (Rows 14..21)
    style_banner(ws_val, 14, 8, "2. INVESTMENT RECOMMENDATION & IMPLIED RETURN SUMMARY")
    rec_rows = [
        (15, "Current Share Price (Nov 27, 2026 NYSE Close)", "=DCF!C8", FMT_PRICE, FONT_LINK_BOLD),
        (16, "Blended 12-Month Target Price (Unrounded Model Output)", "=C12", FMT_PRICE, FONT_FORMULA_BOLD),
        (17, "Rounded 12-Month Target Price (Nearest $5)", "=ROUND(C12/5,0)*5", FMT_PRICE, FONT_FORMULA_BOLD),
        (18, "Implied 12-Month Price Return (%)", "=C17/C15-1", FMT_PCT, FONT_FORMULA_BOLD),
        (19, "Forward Annual Dividend Yield ($6.92 / Current Price)", "=6.92/C15", FMT_PCT2, FONT_FORMULA),
        (20, "Implied 12-Month Total Shareholder Return (incl. Dividend)", "=C18+C19", FMT_PCT, FONT_FORMULA_BOLD),
        (21, "Standardized Investment Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)",
         '=IF(C18>=0.15,"Buy",IF(C18<=-0.10,"Sell","Hold"))', None, FONT_FORMULA_BOLD),
    ]
    for rr, lbl, fml, fmt, fnt in rec_rows:
        fl = FILL_HIGHLIGHT if rr in (17, 21) else None
        brd = BORDER_TOTAL if rr == 21 else (BORDER_SUBTOTAL if rr == 17 else None)
        set_cell(ws_val, rr, 1, lbl, font=FONT_FORMULA_BOLD if rr in (17, 18, 21) else FONT_FORMULA, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_val, rr, 3, fml, font=fnt, fill=fl, num_fmt=fmt, align=ALIGN_C if rr == 21 else ALIGN_R, border=brd)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 23..28)
    style_banner(ws_val, 23, 8, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    style_col_headers(ws_val, 24, [
        "Scenario", "Probability", "FY26E–31E Rev CAGR", "FY31E GAAP EBITDA Margin",
        "Perp. DCF ($/sh)", "Blended Target ($/sh)", "Weighted Contrib. ($/sh)", "Implied Return vs. Current"
    ], start_col=1)
    scen_summary_rows = [
        (25, "Bear Case (Case = 1)", 0.20, 0.0608, 0.500, 744.05,  921.35),
        (26, "Base Case (Case = 2)", 0.60, 0.1245, 0.568, f"=DCF!C{DCF_PRICE_PERP}", "=C12"),
        (27, "Bull Case (Case = 3)", 0.20, 0.1738, 0.607, 1947.75, 1987.86),
    ]
    for rr, lbl, prob, cagr, ebitda_m, perp_v, blend_v in scen_summary_rows:
        is_base = (rr == 26)
        set_cell(ws_val, rr, 1, lbl, font=FONT_FORMULA_BOLD if is_base else FONT_FORMULA, align=ALIGN_L)
        set_cell(ws_val, rr, 2, prob, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight")
        set_cell(ws_val, rr, 3, cagr, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Source: Model output when Scenarios!B4 toggled to scenario")
        set_cell(ws_val, rr, 4, ebitda_m, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PCT, comment="Source: Model output when Scenarios!B4 toggled to scenario")
        if is_base:
            set_cell(ws_val, rr, 5, perp_v, font=FONT_LINK_BOLD, num_fmt=FMT_PRICE)
            set_cell(ws_val, rr, 6, blend_v, font=FONT_FORMULA_BOLD, num_fmt=FMT_PRICE)
        else:
            set_cell(ws_val, rr, 5, perp_v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, comment="Source: Audited DCF!C64 output for Bear/Bull Case")
            set_cell(ws_val, rr, 6, blend_v, font=FONT_INPUT, fill=FILL_INPUT, num_fmt=FMT_PRICE, comment="Source: Audited Valuation Summary!C12 output for Bear/Bull Case")
        set_cell(ws_val, rr, 7, f"=B{rr}*F{rr}", font=FONT_FORMULA, num_fmt=FMT_PRICE)
        set_cell(ws_val, rr, 8, f"=F{rr}/DCF!$C$8-1", font=FONT_FORMULA, num_fmt=FMT_PCT)

    set_cell(ws_val, 28, 1, "Probability-Weighted Expected Value", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 2, "=SUM(B25:B27)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 3, "=SUMPRODUCT(B25:B27,C25:C27)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 4, "=SUMPRODUCT(B25:B27,D25:D27)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 5, "=SUMPRODUCT(B25:B27,E25:E27)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 6, "=SUM(G25:G27)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 7, "=SUM(G25:G27)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 8, "=G28/DCF!$C$8-1", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PCT, border=BORDER_TOTAL)

    # Active Case Output Summary on Scenarios Tab (Rows 63..76)
    style_banner(ws_scen, 63, 7, "5. ACTIVE SCENARIO FINANCIAL OUTPUTS (DYNAMICALLY UPDATES WITH CASE SELECTOR)")
    style_col_headers(ws_scen, 64, ["Active Case Output ($M except EPS/Price)"] + PROJ_YRS, start_col=1)
    scen_out_rows = [
        (65, "Total Consolidated Revenue ($M)", IS_REV, "Income Statement", FMT_CURR),
        (66, "GAAP Gross Margin (%)", IS_GM, "Income Statement", FMT_PCT),
        (67, "GAAP Operating Income / EBIT ($M)", IS_EBIT, "Income Statement", FMT_CURR),
        (68, "Core Performance Margin (%)", IS_CORE_EBIT_M, "Income Statement", FMT_PCT),
        (69, "GAAP EBITDA ($M)", IS_GAAP_EBITDA, "Income Statement", FMT_CURR),
        (70, "GAAP Diluted EPS ($)", IS_EPS_DIL, "Income Statement", FMT_PRICE),
        (71, "Non-GAAP Diluted EPS ($)", IS_NONGAAP_EPS, "Income Statement", FMT_PRICE),
        (72, "Levered Free Cash Flow ($M)", CF_FCF, "Cash Flow Statement", FMT_CURR),
    ]
    for rr, lbl, src_r, src_sh, fmt in scen_out_rows:
        set_cell(ws_scen, rr, 1, lbl, font=FONT_FORMULA_BOLD if rr in (65, 67, 71, 72) else FONT_FORMULA, align=ALIGN_L)
        for j, op_c in enumerate(OP_PROJ_COLS):
            op_let = get_column_letter(op_c)
            set_cell(ws_scen, rr, 2 + j, f"='{src_sh}'!{op_let}{src_r}", font=FONT_LINK, num_fmt=fmt)

    set_cell(ws_scen, 74, 1, "Active Case Implied Share Price — Perpetuity Growth DCF ($/sh)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_scen, 74, 2, f"=DCF!C{DCF_PRICE_PERP}", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_SUBTOTAL)
    set_cell(ws_scen, 75, 1, "Active Case Implied Share Price — Exit Multiple DCF ($/sh)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_scen, 75, 2, f"=DCF!C{DCF_PRICE_EXIT}", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_SUBTOTAL)
    set_cell(ws_scen, 76, 1, "Active Case Blended 12M Price Target ($/sh)", font=FONT_FORMULA_BOLD, fill=FILL_HIGHLIGHT, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_scen, 76, 2, "='Valuation Summary'!C12", font=FONT_LINK_BOLD, fill=FILL_HIGHLIGHT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    set_col_widths(ws_scen, {1: 50, **{c: 15 for c in range(2, 8)}})
    set_col_widths(ws_val, {1: 44, 2: 14, 3: 15, 4: 14, 5: 11, 6: 16, 7: 16, 8: 54})

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved workbook to {output_path} (Case={default_case})")


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="research/companies/LLY/models/LLY_Financial_Model_2026-11-28.xlsx")
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    args = parser.parse_args()
    build_workbook(Path(args.output), default_case=args.case)

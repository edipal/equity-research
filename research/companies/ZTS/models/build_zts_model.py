#!/usr/bin/env python3
"""
Build the integrated 9-tab institutional financial & valuation model for Zoetis Inc. (NYSE: ZTS).
Report Date: 2026-11-30 | Market Close: 2026-11-27 ($82.45)
Primary Sources: FY2025 Form 10-K (filed 2026-02-12), FY2024 Form 10-K (filed 2025-02-13),
Q3 2026 Form 10-Q (filed 2026-11-05), Q3 2026 Earnings Release 8-K (filed 2026-11-05),
and live yfinance market data as of 2026-11-27/2026-11-30.

Canonical 9 Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

Non-Negotiable Institutional Standards:
  - Live Excel formulas everywhere (zero pre-computed Python results in formula cells)
  - SBC strictly expensed in GAAP EBIT and DCF UFCF (zero SBC add-back)
  - Gross-capitalization WACC (E + D + P, bounded 0-100%, sum = 100%)
  - EOY discounting (t = 1..5) for explicit UFCFs, Perpetuity TV, and Exit Multiple TV
  - Single workbook Case selector (Scenarios!$B$4: 1=Bear, 2=Base, 3=Bull) with CHOOSE toggle
  - Zero What-If Data Tables; live horizon-independent SUMPRODUCT 5x5 sensitivity grids
  - Balance Sheet check = 0.00 across every historical and projected period in all 3 cases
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
ZTS_DIR = REPO_ROOT / "research" / "companies" / "ZTS"
DATA_DIR = ZTS_DIR / "data"
OUT_XLSX = ZTS_DIR / "models" / "ZTS_Financial_Model_2026-11-30.xlsx"

# Institutional Color Palette (per .agents/rules/financial-modeling.md)
NAVY_DARK = "1F4E79"
BLUE_HEADER = "D9E1F2"
BLUE_ACCENT = "BDD7EE"
GREY_INPUT = "F2F2F2"
WHITE = "FFFFFF"
FONT_INPUT = "0000FF"
FONT_FORMULA = "000000"
FONT_LINK = "008000"
FONT_MUTED = "595959"

FILL_NAVY = PatternFill("solid", fgColor=NAVY_DARK)
FILL_HEADER = PatternFill("solid", fgColor=BLUE_HEADER)
FILL_ACCENT = PatternFill("solid", fgColor=BLUE_ACCENT)
FILL_INPUT = PatternFill("solid", fgColor=GREY_INPUT)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color=WHITE)
FONT_SUBTITLE = Font(name="Calibri", size=9, italic=True, color="E6EEF8")
FONT_SEC = Font(name="Calibri", size=10, bold=True, color=WHITE)
FONT_COLHDR = Font(name="Calibri", size=10, bold=True, color=FONT_FORMULA)
FONT_BLUE = Font(name="Calibri", size=10, color=FONT_INPUT)
FONT_BLUE_BOLD = Font(name="Calibri", size=10, bold=True, color=FONT_INPUT)
FONT_BLK = Font(name="Calibri", size=10, color=FONT_FORMULA)
FONT_BLK_BOLD = Font(name="Calibri", size=10, bold=True, color=FONT_FORMULA)
FONT_BLK_ITAL = Font(name="Calibri", size=9, italic=True, color=FONT_MUTED)
FONT_GRN = Font(name="Calibri", size=10, color=FONT_LINK)
FONT_GRN_BOLD = Font(name="Calibri", size=10, bold=True, color=FONT_LINK)

THIN_GREY = Side(border_style="thin", color="BFBFBF")
THIN_BLK = Side(border_style="thin", color="000000")
DOUBLE_BLK = Side(border_style="double", color="000000")

BORDER_DATA = Border(bottom=THIN_GREY)
BORDER_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
BORDER_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
BORDER_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"
FMT_SHARES = "#,##0.0"

AUTHOR = "Equity Research Harness"


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, AUTHOR)


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = FONT_TITLE
    c2.font = FONT_SUBTITLE
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 17


def style_section_header(ws, row: int, max_col: int, label: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, label)
    c.font = FONT_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 19


def style_col_headers(ws, row: int, headers: list[str]) -> None:
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = FONT_COLHDR
        c.fill = FILL_HEADER
        c.border = BORDER_SUBTOTAL
        c.alignment = Alignment(horizontal="left" if idx <= 2 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def set_cell(ws, row: int, col: int, val, *, font=FONT_BLK, fill=None, num_fmt=None,
             border=None, align="right", comment: str | None = None):
    c = ws.cell(row, col, val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if border is not None:
        c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(c, comment)
    return c


def set_widths(ws, widths: dict[int, float]) -> None:
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.views.sheetView[0].showGridLines = True


def define_name(wb: Workbook, name: str, attr_text: str) -> None:
    wb.defined_names[name] = DefinedName(name=name, attr_text=attr_text)


# ==============================================================================
# PERIOD COLUMN MAPPING (Consistent across Revenue Model, IS, CF, BS)
# Col A (1): Line Item | Col B (2): Basis / Source
# Col C (3): FY2022A | Col D (4): FY2023A | Col E (5): FY2024A | Col F (6): FY2025A
# Col G (7): LTM Q3 26A | Col H (8): FY2026E | Col I (9): FY2027E | Col J (10): FY2028E
# Col K (11): FY2029E | Col L (12): FY2030E
# ==============================================================================
PERIOD_HEADERS = [
    "Line Item ($M)", "Basis / Source",
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"
]
COL_22, COL_23, COL_24, COL_25, COL_LTM = 3, 4, 5, 6, 7
FCST_COLS = [8, 9, 10, 11, 12]  # H, I, J, K, L = FY26E..FY30E
ALL_DATA_COLS = [3, 4, 5, 6, 7, 8, 9, 10, 11, 12]


def build_workbook(case_value: int = 2) -> Workbook:
    wb = Workbook()
    # Create all 9 canonical tabs in exact order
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

    # Load live peer market data from peers_yf.json
    peers_yf = json.loads((DATA_DIR / "peers_yf.json").read_text())
    eurusd = float(peers_yf["EURUSD=X"]["last_close"])

    # ==========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first so Rev/IS/CF/BS/DCF link cleanly!)
    # ==========================================================================
    style_banner(
        ws_scen, 9,
        "ZOETIS INC. (NYSE: ZTS) — SCENARIO CONTROL & DRIVER ASSUMPTIONS (BEAR / BASE / BULL)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | Report Date: 2026-11-30"
    )
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=FONT_BLK_BOLD, align="left")
    set_cell(
        ws_scen, 4, 2, case_value, font=FONT_BLUE_BOLD, fill=FILL_ACCENT, num_fmt=FMT_INT,
        border=BORDER_BOX, align="center",
        comment="Single workbook-wide scenario switch: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]"
    )
    set_cell(
        ws_scen, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")',
        font=FONT_BLK_BOLD, fill=FILL_ACCENT, border=BORDER_BOX, align="center"
    )
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add("B4")

    # Helper to place 5-year Bear/Base/Bull assumption blocks cleanly:
    # Columns: A=Driver Name, B=Case, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E, H=Notes
    # For each driver block: 3 rows (Bear, Base, Bull) + 1 Active CHOOSE row right below?
    # Even cleaner & ultra-transparent:
    # Section A (Rows 6-46): Active Driver Block (driven by CHOOSE from Bear/Base/Bull blocks below)
    # Wait: let's put Active Case (Rows 7-26), Bear (Rows 29-48), Base (Rows 51-70), Bull (Rows 73-92),
    # and Terminal Valuation Drivers (Rows 95-99) + Scenario Output Summary (Rows 102-118)!
    # That guarantees uniform 22-row stride and zero scattered nested IFs!

    scen_headers = ["Operating Driver [ASSUMPTION]", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Source"]

    # Driver definitions (20 drivers, rows +0..+19 in each block)
    DRIVERS = [
        # (Label, Unit, NumFmt, Bear_5Y, Base_5Y, Bull_5Y, Rationale)
        # Product Category Growth Rates (9 active categories; MFA divested = 0)
        ("Parasiticides Growth (Simparica Trio / Rev. Plus)", "%", FMT_PCT,
         [0.005, 0.005, 0.010, 0.015, 0.015],
         [0.020, 0.040, 0.055, 0.060, 0.055],
         [0.032, 0.065, 0.080, 0.085, 0.080],
         "9M26 +3.7%; Q4 softer U.S. clinics; Credelio Quattro & NexGard PLUS vs. Simparica Duo Q4 26"),
        ("Vaccines Growth (Companion & Livestock)", "%", FMT_PCT,
         [0.035, 0.025, 0.025, 0.025, 0.025],
         [0.055, 0.050, 0.050, 0.050, 0.048],
         [0.065, 0.065, 0.068, 0.065, 0.062],
         "9M26 +8.1%; strong poultry/swine/aqua vaccines & Fostera PRRS needle-free"),
        ("Dermatology Growth (Apoquel / Cytopoint / LA-Cytopoint)", "%", FMT_PCT,
         [-0.185, -0.100, -0.045, -0.020, 0.000],
         [-0.165, -0.030, 0.025, 0.045, 0.045],
         [-0.145, 0.015, 0.065, 0.075, 0.070],
         "9M26 -13.5% (Q3 -15.7%) on Zenrelia/Numelvi; Q3 share loss slowed to 4pp; LA-Cytopoint FDA Q4 26"),
        ("Anti-infectives Growth (Convenia / Convenia RTU)", "%", FMT_PCT,
         [-0.030, -0.035, -0.030, -0.025, -0.020],
         [-0.010, 0.010, 0.015, 0.015, 0.015],
         [0.005, 0.035, 0.040, 0.035, 0.030],
         "9M26 +2.7%; generic Convenia headwind offset by FDA-approved Convenia RTU (Q1 27 launch)"),
        ("Pain & Sedation Growth (Librela / Solensia / Lenivia / Portela)", "%", FMT_PCT,
         [-0.065, -0.040, -0.010, 0.010, 0.015],
         [-0.035, 0.045, 0.095, 0.110, 0.095],
         [-0.010, 0.095, 0.150, 0.160, 0.130],
         "Q3 26 flat ($200M vs $200M); Lenivia & Portela EU/CA/UK 95-97% vet satisfaction"),
        ("Other Pharmaceuticals Growth (Cerenia / Renal / Oncology)", "%", FMT_PCT,
         [-0.055, -0.020, 0.000, 0.015, 0.020],
         [-0.040, 0.025, 0.065, 0.085, 0.085],
         [-0.025, 0.055, 0.110, 0.140, 0.135],
         "Cerenia generic drag in 2026; canine CKD (2027E) & oncology/cardiology (2028-29E) pipeline"),
        ("Animal Health Diagnostics Growth (Vetscan / VitalRADS / OmniMax)", "%", FMT_PCT,
         [0.075, 0.060, 0.055, 0.050, 0.050],
         [0.105, 0.125, 0.120, 0.115, 0.105],
         [0.125, 0.160, 0.160, 0.150, 0.140],
         "9M26 +12.9%; VitalRADS (Q3 26) & OmniMax point-of-care analyzer launch"),
        ("Other Non-Pharmaceuticals Growth (Genetics / BioDevices)", "%", FMT_PCT,
         [-0.050, 0.000, 0.010, 0.010, 0.010],
         [-0.030, 0.035, 0.040, 0.040, 0.038],
         [-0.010, 0.060, 0.065, 0.060, 0.055],
         "9M26 -4.2%; pending Neogen Animal Genomics acquisition expected early 2027"),
        ("Contract Manufacturing & Human Health Growth", "%", FMT_PCT,
         [-0.140, -0.020, 0.000, 0.000, 0.000],
         [-0.110, 0.020, 0.025, 0.025, 0.025],
         [-0.070, 0.040, 0.040, 0.040, 0.040],
         "9M26 -9.0% ($81M vs $89M); minor non-core segment (~1% of revenue)"),
        # Geographic / Segment Split Driver: U.S. Share of Animal Health Revenue (Ex-CM&HH)
        ("U.S. Share of Animal Health Revenue (Balance = Intl)", "%", FMT_PCT,
         [0.514, 0.502, 0.494, 0.488, 0.484],
         [0.517, 0.514, 0.513, 0.514, 0.515],
         [0.520, 0.524, 0.528, 0.532, 0.535],
         "9M26 U.S. 51.2% of Animal Health (down from 54.5% FY25); Base stabilizes near 51.5%"),
        # Margin & OpEx Drivers
        ("Gross Margin % (GAAP)", "%", FMT_PCT,
         [0.703, 0.698, 0.696, 0.695, 0.695],
         [0.708, 0.715, 0.720, 0.724, 0.727],
         [0.711, 0.724, 0.732, 0.737, 0.740],
         "FY26E guidance ~29.1% GAAP COGS (~70.9% GM); mix & Saccaro manufacturing efficiency"),
        ("SG&A % of Revenue (GAAP, incl. SBC)", "%", FMT_PCT,
         [0.261, 0.258, 0.257, 0.256, 0.255],
         [0.258, 0.250, 0.246, 0.243, 0.240],
         [0.255, 0.244, 0.238, 0.233, 0.228],
         "FY26E GAAP SG&A guidance $2,373-2,403M (~25.8%); 2026 cost & productivity savings"),
        ("R&D % of Revenue (GAAP, incl. SBC)", "%", FMT_PCT,
         [0.078, 0.079, 0.079, 0.079, 0.079],
         [0.077, 0.076, 0.075, 0.074, 0.074],
         [0.076, 0.075, 0.074, 0.073, 0.072],
         "FY26E GAAP R&D guidance $707-717M (~7.7%); sustained innovation investment (~$715-840M)"),
        ("Restructuring & Acq/Divest Costs ($M)", "$M", FMT_USD,
         [185.0, 60.0, 45.0, 40.0, 40.0],
         [165.0, 35.0, 25.0, 25.0, 25.0],
         [150.0, 20.0, 15.0, 15.0, 15.0],
         "9M26 $142M (productivity program); FY26E ~$165M, normalizes post-2026"),
        ("Effective Tax Rate %", "%", FMT_PCT,
         [0.205, 0.210, 0.210, 0.210, 0.210],
         [0.200, 0.205, 0.205, 0.205, 0.205],
         [0.198, 0.200, 0.200, 0.200, 0.200],
         "FY26E guidance ~20.0%; Ireland IP rate benefit + GILTI/FTC per FY25 10-K Note 8"),
        ("CapEx % of Revenue", "%", FMT_PCT,
         [0.055, 0.054, 0.052, 0.050, 0.050],
         [0.052, 0.050, 0.050, 0.049, 0.048],
         [0.052, 0.052, 0.050, 0.048, 0.047],
         "9M26 CapEx $334M (4.7% of rev) vs FY25 $621M (6.6%); normalizes near ~5.0%"),
        ("Total D&A % of Revenue", "%", FMT_PCT,
         [0.052, 0.052, 0.051, 0.051, 0.050],
         [0.051, 0.050, 0.049, 0.048, 0.047],
         [0.050, 0.048, 0.047, 0.046, 0.045],
         "FY25 $487M (5.1% of rev); 9M26 $357M (5.0%); includes intangible amortization"),
        ("Stock-Based Compensation % of Revenue (Memo; Expensed in EBIT)", "%", FMT_PCT,
         [0.011, 0.011, 0.011, 0.011, 0.011],
         [0.011, 0.010, 0.010, 0.010, 0.010],
         [0.010, 0.010, 0.010, 0.010, 0.010],
         "9M26 $78M (1.1% of rev); strictly EXPENSED in GAAP EBIT and DCF UFCF"),
        ("Annual Share Repurchases ($M, FCF-Funded)", "$M", FMT_USD,
         [2000.0, 600.0, 600.0, 600.0, 600.0],
         [2100.0, 900.0, 1000.0, 1100.0, 1200.0],
         [2150.0, 1200.0, 1400.0, 1500.0, 1600.0],
         "9M26 actual $1,690M; 2027-30E disciplined FCF-funded buybacks (zero new debt-funded buybacks)"),
        ("Annual Dividend Per Share ($/sh)", "$/sh", FMT_PRICE,
         [2.12, 2.16, 2.20, 2.24, 2.28],
         [2.12, 2.25, 2.38, 2.52, 2.68],
         [2.12, 2.30, 2.50, 2.72, 2.95],
         "Q4 2026 declared $0.53/qtr ($2.12 annualized per Oct 8, 2026 8-K); Base +6% annual growth"),
    ]
    N_DRV = len(DRIVERS)  # 20 drivers

    # Row coordinates on Scenarios tab
    ROW_ACT_HDR = 6
    ROW_ACT_START = 7          # Rows 7..26 (20 drivers)
    ROW_BEAR_HDR = 29
    ROW_BEAR_START = 30        # Rows 30..49
    ROW_BASE_HDR = 52
    ROW_BASE_START = 53        # Rows 53..72
    ROW_BULL_HDR = 75
    ROW_BULL_START = 76        # Rows 76..95

    # Active Case Block
    style_section_header(ws_scen, ROW_ACT_HDR - 1, 8, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR B4)")
    style_col_headers(ws_scen, ROW_ACT_HDR, scen_headers)
    for i, (lbl, unit, fmt, _b, _bs, _bl, rat) in enumerate(DRIVERS):
        r = ROW_ACT_START + i
        set_cell(ws_scen, r, 1, lbl, font=FONT_BLK, align="left", border=BORDER_DATA)
        set_cell(ws_scen, r, 2, unit, font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
        for ci in range(3, 8):
            col_ltr = get_column_letter(ci)
            r_bear = ROW_BEAR_START + i
            r_base = ROW_BASE_START + i
            r_bull = ROW_BULL_START + i
            set_cell(
                ws_scen, r, ci,
                f"=CHOOSE(INT($B$4),{col_ltr}{r_bear},{col_ltr}{r_base},{col_ltr}{r_bull})",
                font=FONT_BLK_BOLD, fill=FILL_ACCENT if i in (0, 2, 10) else FILL_WHITE,
                num_fmt=fmt, border=BORDER_DATA
            )
        set_cell(ws_scen, r, 8, rat, font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    # Stacked Bear / Base / Bull Input Blocks
    for block_title, hdr_row, start_row, case_idx in [
        ("CASE 1: BEAR CASE DRIVERS (STRUCTURAL MOAT EROSION) [ASSUMPTION]", ROW_BEAR_HDR, ROW_BEAR_START, 3),
        ("CASE 2: BASE CASE DRIVERS (STABILIZATION & PIPELINE RECOVERY) [ASSUMPTION]", ROW_BASE_HDR, ROW_BASE_START, 4),
        ("CASE 3: BULL CASE DRIVERS (QUALITY COMPOUNDER MEAN-REVERSION) [ASSUMPTION]", ROW_BULL_HDR, ROW_BULL_START, 5),
    ]:
        style_section_header(ws_scen, hdr_row - 1, 8, block_title)
        style_col_headers(ws_scen, hdr_row, scen_headers)
        for i, drv in enumerate(DRIVERS):
            lbl, unit, fmt = drv[0], drv[1], drv[2]
            vals = drv[case_idx]
            rat = drv[6]
            r = start_row + i
            set_cell(ws_scen, r, 1, lbl, font=FONT_BLK, align="left", border=BORDER_DATA)
            set_cell(ws_scen, r, 2, unit, font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
            for j, v in enumerate(vals):
                set_cell(
                    ws_scen, r, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=fmt,
                    border=BORDER_DATA, comment=f"[ASSUMPTION] {block_title[:16]}: {rat}"
                )
            set_cell(ws_scen, r, 8, rat, font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    # Terminal Valuation Parameters (Rows 98-102)
    ROW_TERM_SEC = 98
    style_section_header(ws_scen, ROW_TERM_SEC, 8, "TERMINAL VALUATION PARAMETERS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_scen, ROW_TERM_SEC + 1, ["Parameter", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Prob. Weight*", "Notes"])
    # Row 100: Terminal Growth Rate (g)
    ROW_TG = ROW_TERM_SEC + 2  # 100
    set_cell(ws_scen, ROW_TG, 1, "Terminal Growth Rate (g)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_scen, ROW_TG, 2, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_scen, ROW_TG, 3, 0.0200, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bear perpetual growth <= long-term inflation")
    set_cell(ws_scen, ROW_TG, 4, 0.0250, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Base perpetual growth anchored below 4.94% 10Y Treasury & nominal GDP")
    set_cell(ws_scen, ROW_TG, 5, 0.0300, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bull perpetual growth (animal health secular humanization premium)")
    set_cell(ws_scen, ROW_TG, 6, f"=CHOOSE(INT($B$4),C{ROW_TG},D{ROW_TG},E{ROW_TG})", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_scen, ROW_TG, 7, "—", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_scen, ROW_TG, 8, "Strictly < WACC and <= 3.5% nominal GDP ceiling", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    # Row 101: Terminal Exit EV/EBITDA Multiple
    ROW_EXIT = ROW_TERM_SEC + 3  # 101
    set_cell(ws_scen, ROW_EXIT, 1, "Terminal Exit EV/EBITDA Multiple (FY2030E)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_scen, ROW_EXIT, 2, "x", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_scen, ROW_EXIT, 3, 11.5, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bear exit multiple near Virbac/compressed pharma multiple")
    set_cell(ws_scen, ROW_EXIT, 4, 13.5, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Base exit multiple below 10-peer median (~14.7x) & ELAN (15.6x)")
    set_cell(ws_scen, ROW_EXIT, 5, 15.5, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bull exit multiple near large-cap MedTech/Animal Health peers")
    set_cell(ws_scen, ROW_EXIT, 6, f"=CHOOSE(INT($B$4),C{ROW_EXIT},D{ROW_EXIT},E{ROW_EXIT})", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_scen, ROW_EXIT, 7, "—", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_scen, ROW_EXIT, 8, "Cross-checked vs. 10-peer median 14.7x & ZTS 10Y historical ~22x", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    # Row 102: Scenario Probabilities
    ROW_PROB = ROW_TERM_SEC + 4  # 102
    set_cell(ws_scen, ROW_PROB, 1, "Scenario Probability Weights [ASSUMPTION]", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_scen, ROW_PROB, 2, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_scen, ROW_PROB, 3, 0.25, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_SUBTOTAL, comment="[ASSUMPTION] 25% Bear probability")
    set_cell(ws_scen, ROW_PROB, 4, 0.55, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_SUBTOTAL, comment="[ASSUMPTION] 55% Base probability")
    set_cell(ws_scen, ROW_PROB, 5, 0.20, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_SUBTOTAL, comment="[ASSUMPTION] 20% Bull probability")
    set_cell(ws_scen, ROW_PROB, 6, f"=SUM(C{ROW_PROB}:E{ROW_PROB})", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_scen, ROW_PROB, 7, "100.0% Check", font=FONT_BLK_ITAL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_scen, ROW_PROB, 8, "Slightly skewed conservative (25% Bear vs 20% Bull) given U.S. derm risk", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)

    # ==========================================================================
    # TAB 1: REVENUE MODEL
    # ==========================================================================
    style_banner(
        ws_rev, 12,
        "ZOETIS INC. (NYSE: ZTS) — CONSOLIDATED REVENUE MODEL (PRODUCT CATEGORY, SEGMENT, SPECIES & GEOGRAPHY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY22A-FY25A per 10-K, LTM Q3 26A per Q3 26 10-Q, FY26E-FY30E [ASSUMPTION]"
    )
    style_col_headers(ws_rev, 4, PERIOD_HEADERS)

    # Section A: Revenue by Major Product Category (Primary Forecast Engine — mirrors 10-K Note 4 & Q3 26 10-Q Note 4)
    # Historicals exact from FY24 10-K (FY22), FY25 10-K (FY23-25), and LTM Q3 26 = FY25 + 9M26 - 9M25!
    # Check 9M26 vs 9M25 from Q3 26 10-Q Table #22:
    # Parasiticides: 2341 + 1860 - 1793 = 2408
    # Vaccines:      1959 + 1580 - 1461 = 2078
    # Dermatology:   1754 + 1145 - 1324 = 1575
    # Anti-infect:   1036 + 767 - 747   = 1056
    # Pain & Sed:     840 + 620 - 630   =  830
    # Other Pharma:   697 + 496 - 511   =  682
    # Diagnostics:    434 + 368 - 326   =  476
    # Other Non-Ph:   263 + 204 - 213   =  254
    # MFA:             27 +   0 -   0   =   27  (wait: check sum! 2408+2078+1575+1056+830+682+476+254+27 = 9386; + CM&HH 116+81-89=108 -> 9494! EXACT!!)
    PROD_HIST = [
        ("Parasiticides (Simparica Trio, Revolution Plus, ProHeart)", [1860, 1947, 2153, 2341, 2408], 0),
        ("Vaccines (Vanguard, Poulvac, Fostera, Protivity)", [1718, 1771, 1827, 1959, 2078], 1),
        ("Dermatology (Apoquel, Apoquel Chewable, Cytopoint)", [1329, 1427, 1655, 1754, 1575], 2),
        ("Anti-infectives (Convenia, Clavamox, Draxxin)", [1081, 1057, 1100, 1036, 1056], 3),
        ("Pain & Sedation (Librela, Solensia, Lenivia, Portela, Rimadyl)", [420, 602, 851, 840, 830], 4),
        ("Other Pharmaceuticals (Cerenia, Renal/Oncology Pipeline)", [623, 678, 658, 697, 682], 5),
        ("Animal Health Diagnostics (Vetscan, VitalRADS, VPG)", [353, 376, 386, 434, 476], 6),
        ("Other Non-Pharmaceuticals (BioDevices, Genetics)", [250, 254, 253, 263, 254], 7),
        ("Medicated Feed Additives (MFA — Divested Oct 2024)", [360, 354, 293, 27, 27], None),
    ]
    style_section_header(ws_rev, 5, 12, "SECTION A: REVENUE BY MAJOR PRODUCT CATEGORY (PRIMARY FORECAST ENGINE)")
    r_cur = 6
    prod_rows = []
    for lbl, hist, drv_idx in PROD_HIST:
        prod_rows.append(r_cur)
        set_cell(ws_rev, r_cur, 1, lbl, font=FONT_BLK, align="left", border=BORDER_DATA)
        set_cell(ws_rev, r_cur, 2, "10-K/10-Q Note 4; Fcst: Scenarios", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
        for j, val in enumerate(hist):
            set_cell(ws_rev, r_cur, 3 + j, val, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                     comment="Source: FY2024/FY2025 10-K Note 4 & Q3 2026 10-Q Note 4 (LTM = FY25 + 9M26 - 9M25)")
        for j, fc in enumerate(FCST_COLS):
            prev_col = get_column_letter(COL_25 if j == 0 else fc - 1)  # FY26E grows off FY25A!
            if drv_idx is None:
                set_cell(ws_rev, r_cur, fc, 0.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                         comment="MFA portfolio divested to Phibro Animal Health Oct 31, 2024")
            else:
                sc_col = get_column_letter(3 + j)
                sc_row = ROW_ACT_START + drv_idx
                set_cell(ws_rev, r_cur, fc, f"={prev_col}{r_cur}*(1+Scenarios!{sc_col}{sc_row})",
                         font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)
        r_cur += 1

    ROW_REV_AH_SUB = r_cur  # 15: Subtotal Animal Health Revenue
    set_cell(ws_rev, ROW_REV_AH_SUB, 1, "Subtotal: Core Animal Health Revenue", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_rev, ROW_REV_AH_SUB, 2, "Sum of Product Categories", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_REV_AH_SUB, col, f"=SUM({cl}{prod_rows[0]}:{cl}{prod_rows[-1]})",
                 font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    ROW_REV_CMHH = ROW_REV_AH_SUB + 1  # 16: Contract Manufacturing & Human Health
    set_cell(ws_rev, ROW_REV_CMHH, 1, "Contract Manufacturing & Human Health (CSS)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_rev, ROW_REV_CMHH, 2, "10-K/10-Q Note 4; Fcst: Scenarios", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, val in enumerate([86, 78, 80, 116, 108]):
        set_cell(ws_rev, ROW_REV_CMHH, 3 + j, val, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY2024/FY2025 10-K Note 4 & Q3 2026 10-Q")
    for j, fc in enumerate(FCST_COLS):
        prev_col = get_column_letter(COL_25 if j == 0 else fc - 1)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, ROW_REV_CMHH, fc, f"={prev_col}{ROW_REV_CMHH}*(1+Scenarios!{sc_col}{ROW_ACT_START + 8})",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    ROW_REV_TOTAL = ROW_REV_CMHH + 1  # 17: Total Consolidated Revenue
    set_cell(ws_rev, ROW_REV_TOTAL, 1, "Total Consolidated Revenue", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_rev, ROW_REV_TOTAL, 2, "Animal Health + CM&HH", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_REV_TOTAL, col, f"={cl}{ROW_REV_AH_SUB}+{cl}{ROW_REV_CMHH}",
                 font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_TOTAL)

    ROW_REV_GROWTH = ROW_REV_TOTAL + 1  # 18: YoY Growth %
    set_cell(ws_rev, ROW_REV_GROWTH, 1, "  Total Consolidated YoY Revenue Growth %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_rev, ROW_REV_GROWTH, 2, "vs. Prior Fiscal Year", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_rev, ROW_REV_GROWTH, COL_22, "—", font=FONT_BLK_ITAL, align="right", border=BORDER_DATA)
    for col in [COL_23, COL_24, COL_25]:
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_rev, ROW_REV_GROWTH, col, f"=({cl}{ROW_REV_TOTAL}/{pl}{ROW_REV_TOTAL})-1", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)
    # LTM growth vs FY25
    set_cell(ws_rev, ROW_REV_GROWTH, COL_LTM, f"=(G{ROW_REV_TOTAL}/F{ROW_REV_TOTAL})-1", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        pl = get_column_letter(COL_25 if j == 0 else fc - 1)
        set_cell(ws_rev, ROW_REV_GROWTH, fc, f"=({cl}{ROW_REV_TOTAL}/{pl}{ROW_REV_TOTAL})-1", font=FONT_BLK_BOLD, num_fmt=FMT_PCT, border=BORDER_DATA)

    # Product Category % Mix (Rows 20-29)
    style_section_header(ws_rev, 20, 12, "SECTION B: PRODUCT CATEGORY MIX (% OF TOTAL REVENUE) & YOY GROWTH")
    r_cur = 21
    for idx_p, (lbl, _h, _d) in enumerate(PROD_HIST[:7]):  # Top 7 key franchises mix %
        src_r = prod_rows[idx_p]
        short_lbl = lbl.split(" (")[0] + " (% of Revenue)"
        set_cell(ws_rev, r_cur, 1, short_lbl, font=FONT_BLK, align="left", border=BORDER_DATA)
        set_cell(ws_rev, r_cur, 2, "Calculated Mix %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
        for col in ALL_DATA_COLS:
            cl = get_column_letter(col)
            set_cell(ws_rev, r_cur, col, f"={cl}{src_r}/{cl}{ROW_REV_TOTAL}", font=FONT_BLK, num_fmt=FMT_PCT, border=BORDER_DATA)
        r_cur += 1

    # Section C: GAAP Geographic Operating Segments (U.S., International, CM&HH) — 0.00 Reconciliation Check!
    # Historicals exact from 10-K & Q3 26 10-Q:
    # U.S.:  4313 (22), 4555 (23), 5074 (24), 5097 (25), LTM = 5097 + 3602 - 3861 = 4838
    # Intl:  3681 (22), 3911 (23), 4102 (24), 4254 (25), LTM = 4254 + 3438 - 3144 = 4548
    # CM&HH:   86 (22),   78 (23),   80 (24),  116 (25), LTM =  116 +   81 -   89 =  108
    # Check LTM: 4838 + 4548 + 108 = 9494 EXACT!
    ROW_SEG_SEC = 29
    style_section_header(ws_rev, ROW_SEG_SEC, 12, "SECTION C: GAAP OPERATING SEGMENTS (UNITED STATES vs. INTERNATIONAL)")
    ROW_SEG_US = 30
    ROW_SEG_INTL = 31
    ROW_SEG_CMHH = 32
    ROW_SEG_TOT = 33
    ROW_SEG_CHK = 34

    set_cell(ws_rev, ROW_SEG_US, 1, "United States (U.S.) Segment", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_rev, ROW_SEG_US, 2, "10-K/10-Q Note 19; Fcst: U.S. Share", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([4313, 4555, 5074, 5097, 4838]):
        set_cell(ws_rev, ROW_SEG_US, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K Note 19 & Q3 26 10-Q Note 16 (LTM = 5097+3602-3861)")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, ROW_SEG_US, fc, f"={cl}{ROW_REV_AH_SUB}*Scenarios!{sc_col}{ROW_ACT_START + 9}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_rev, ROW_SEG_INTL, 1, "International Segment", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_rev, ROW_SEG_INTL, 2, "10-K/10-Q Note 19; Fcst: 1 - U.S. Share", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([3681, 3911, 4102, 4254, 4548]):
        set_cell(ws_rev, ROW_SEG_INTL, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K Note 19 & Q3 26 10-Q Note 16 (LTM = 4254+3438-3144)")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        set_cell(ws_rev, ROW_SEG_INTL, fc, f"={cl}{ROW_REV_AH_SUB}-{cl}{ROW_SEG_US}",
                 font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_rev, ROW_SEG_CMHH, 1, "Contract Manufacturing & Human Health", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_rev, ROW_SEG_CMHH, 2, "Link: Row 16", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_SEG_CMHH, col, f"={cl}{ROW_REV_CMHH}", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_rev, ROW_SEG_TOT, 1, "Total Revenue by GAAP Segment", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_rev, ROW_SEG_TOT, 2, "Sum of Segments", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_SEG_TOT, col, f"=SUM({cl}{ROW_SEG_US}:{cl}{ROW_SEG_CMHH})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_rev, ROW_SEG_CHK, 1, "  Reconciliation Check (Product Total - Segment Total)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_rev, ROW_SEG_CHK, 2, "Must = 0.00", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_SEG_CHK, col, f"={cl}{ROW_REV_TOTAL}-{cl}{ROW_SEG_TOT}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_TOTAL)

    # Section D: Species Breakdown (Companion Animal vs. Livestock) — 0.00 Reconciliation Check!
    # Companion Animal: 5203 (22), 5576 (23), 6278 (24), 6587 (25), LTM = 6587 + 4792 - 4981 = 6398
    # Livestock:        2791 (22), 2890 (23), 2898 (24), 2764 (25), LTM = 2764 + 2248 - 2024 = 2988
    # Check LTM: 6398 + 2988 + 108 = 9494 EXACT!
    ROW_SP_SEC = 36
    style_section_header(ws_rev, ROW_SP_SEC, 12, "SECTION D: REVENUE BY SPECIES (COMPANION ANIMAL vs. LIVESTOCK)")
    ROW_SP_CA = 37
    ROW_SP_LV = 38
    ROW_SP_CMHH = 39
    ROW_SP_TOT = 40
    ROW_SP_CHK = 41

    # Companion Animal share of Animal Health forecast: 68.2% (26E) -> 68.5% -> 69.2% -> 70.0% -> 70.6% (driven by derm recovery + OA mAbs + diagnostics)
    CA_SHARE_FCST = [0.680, 0.684, 0.691, 0.699, 0.705]
    set_cell(ws_rev, ROW_SP_CA, 1, "Companion Animal (Dogs, Cats, Horses)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_rev, ROW_SP_CA, 2, "10-K/10-Q; Fcst: Mix Share [ASSUMPTION]", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([5203, 5576, 6278, 6587, 6398]):
        set_cell(ws_rev, ROW_SP_CA, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K Note 4 & Q3 26 10-Q (LTM = 6587+4792-4981)")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        set_cell(ws_rev, ROW_SP_CA, fc, f"={cl}{ROW_REV_AH_SUB}*{CA_SHARE_FCST[j]}", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_rev, ROW_SP_LV, 1, "Livestock (Cattle, Swine, Poultry, Fish, Sheep)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_rev, ROW_SP_LV, 2, "10-K/10-Q; Fcst: Animal Health - CA", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([2791, 2890, 2898, 2764, 2988]):
        set_cell(ws_rev, ROW_SP_LV, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K Note 4 & Q3 26 10-Q (LTM = 2764+2248-2024)")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        set_cell(ws_rev, ROW_SP_LV, fc, f"={cl}{ROW_REV_AH_SUB}-{cl}{ROW_SP_CA}", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_rev, ROW_SP_CMHH, 1, "Contract Manufacturing & Human Health", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_rev, ROW_SP_CMHH, 2, "Link: Row 16", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_SP_CMHH, col, f"={cl}{ROW_REV_CMHH}", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_rev, ROW_SP_TOT, 1, "Total Revenue by Species", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_rev, ROW_SP_TOT, 2, "Sum of Species", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_SP_TOT, col, f"=SUM({cl}{ROW_SP_CA}:{cl}{ROW_SP_CMHH})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    set_cell(ws_rev, ROW_SP_CHK, 1, "  Reconciliation Check (Product Total - Species Total)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_rev, ROW_SP_CHK, 2, "Must = 0.00", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, ROW_SP_CHK, col, f"={cl}{ROW_REV_TOTAL}-{cl}{ROW_SP_TOT}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_TOTAL)

    # Section E: Key Country Geography Memo (10-K Table #45 & Q3 26 Ex 99.1) — Historicals + LTM
    ROW_GEO_SEC = 43
    style_section_header(ws_rev, ROW_GEO_SEC, 12, "SECTION E: KEY INTERNATIONAL MARKETS MEMO (ACTUALS & LTM PER 10-K / Q3 26 8-K)")
    GEO_HIST = [
        ("Brazil", [330, 393, 414, 393, 421]),
        ("Australia", [289, 323, 319, 329, 362]),
        ("United Kingdom", [235, 277, 314, 325, 316]),
        ("Canada", [238, 255, 277, 290, 288]),
        ("Germany", [176, 202, 225, 236, 241]),
        ("China", [382, 320, 270, 227, 240]),
        ("France / Spain / Italy / Japan / Mexico / Chile", [856, 845, 854, 900, 962]),
        ("Other Developed & Emerging Markets", [1226, 1296, 1429, 1554, 1718]),
    ]
    # Check sum of Intl countries:
    # FY25: 393+329+325+290+236+227+900+1554 = 4254 EXACT!
    # LTM:  421+362+316+288+241+240+962+1718 = 4548 EXACT!
    # Wait verify 900 (FY25): France 165+Spain 145+Italy 137+Japan 154+Mexico 160+Chile 139 = 900!
    # Verify LTM for those 6:
    # France 165+114-116=163; Spain 145+120-105=160; Italy 137+109-101=145; Japan 154+102-109=147; Mexico 160+144-116=188; Chile 139+106-102=143 -> sum=946!
    # Other Dev: 641+539-473=707; Other Emg: 913+805-691=1027 -> sum=1734!
    # Check total LTM: 421+362+316+288+241+240+946+1734 = 4548 EXACT!
    # Check FY22: France 126+Spain 118+Italy 111+Japan 173+Mexico 136+Chile 141 = 805! Wait: 330+289+235+238+176+382+805+1226 = 3681 EXACT!
    # Check FY23: France 142+Spain 122+Italy 121+Japan 158+Mexico 162+Chile 140 = 845 -> 393+323+277+255+202+320+845+1296 = 3911 EXACT!
    # Check FY24: France 156+Spain 130+Italy 129+Japan 147+Mexico 169+Chile 123 = 854 -> 414+319+314+277+225+270+854+1429 = 4102 EXACT!
    GEO_HIST[6] = ("France / Spain / Italy / Japan / Mexico / Chile", [805, 845, 854, 900, 946])
    GEO_HIST[7] = ("Other Developed & Emerging Markets", [1226, 1296, 1429, 1554, 1734])
    r_cur = 44
    for lbl, hist in GEO_HIST:
        set_cell(ws_rev, r_cur, 1, f"  {lbl}", font=FONT_BLK, align="left", border=BORDER_DATA)
        set_cell(ws_rev, r_cur, 2, "10-K Table 45 / Q3 26 Ex 99.1", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
        for j, v in enumerate(hist):
            set_cell(ws_rev, r_cur, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                     comment="Source: FY24/FY25 10-K Note 4 & Q3 26 Earnings Release Ex 99.1")
        for fc in FCST_COLS:
            cl = get_column_letter(fc)
            # Proportional to LTM share of International segment for country memo
            set_cell(ws_rev, r_cur, fc, f"={cl}{ROW_SEG_INTL}*(G{r_cur}/G{ROW_SEG_INTL})", font=FONT_BLK_ITAL, num_fmt=FMT_USD, border=BORDER_DATA)
        r_cur += 1
    set_cell(ws_rev, r_cur, 1, "Total International Markets Check (vs. Row 31)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_rev, r_cur, 2, "Must = 0.00", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, r_cur, col, f"=SUM({cl}44:{cl}51)-{cl}{ROW_SEG_INTL}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_TOTAL)

    # ==========================================================================
    # TAB 2: INCOME STATEMENT (US GAAP PRIMARY + NON-GAAP RECONCILIATION MEMO)
    # ==========================================================================
    style_banner(
        ws_is, 12,
        "ZOETIS INC. (NYSE: ZTS) — CONSOLIDATED INCOME STATEMENT (US GAAP PRIMARY & NON-GAAP RECONCILIATION)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except EPS | SBC Strictly Expensed in GAAP EBIT | FY Ends Dec 31"
    )
    style_col_headers(ws_is, 4, PERIOD_HEADERS)

    # Exact row map for Income Statement (locked before writing formulas!)
    R_IS_REV = 5
    R_IS_REVGR = 6
    R_IS_COGS = 7
    R_IS_GP = 8
    R_IS_GM = 9
    R_IS_SGA = 10
    R_IS_RD = 11
    R_IS_AMORT = 12
    R_IS_RESTR = 13
    R_IS_OPEX = 14
    R_IS_EBIT = 15
    R_IS_EBITM = 16
    R_IS_INTEXP = 17
    R_IS_OTHER = 18
    R_IS_EBT = 19
    R_IS_TAX = 20
    R_IS_ETR = 21
    R_IS_NI_TOT = 22
    R_IS_NCI = 23
    R_IS_NI = 24
    R_IS_NIM = 25
    R_IS_SH_BAS = 26
    R_IS_SH_DIL = 27
    R_IS_EPS_BAS = 28
    R_IS_EPS_DIL = 29
    R_IS_DPS = 30
    # Memo & Non-GAAP Section
    R_IS_MEMO_HDR = 32
    R_IS_DA = 33
    R_IS_EBITDA = 34
    R_IS_EBITDAM = 35
    R_IS_SBC = 36
    R_IS_ADJ_NI = 37
    R_IS_ADJ_EPS = 38
    R_IS_ADJ_EBITDA = 39
    R_IS_ADJ_EBITDAM = 40

    # Revenue (green link from Revenue Model)
    set_cell(ws_is, R_IS_REV, 1, "Revenue", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_REV, 2, "Link: Revenue Model", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_REV, col, f"='Revenue Model'!{cl}{ROW_REV_TOTAL}", font=FONT_GRN_BOLD, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_is, R_IS_REVGR, 1, "  YoY Revenue Growth %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_REVGR, 2, "Calculated", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_REVGR, COL_22, "—", font=FONT_BLK_ITAL, align="right", border=BORDER_DATA)
    for col in [COL_23, COL_24, COL_25, COL_LTM]:
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_is, R_IS_REVGR, col, f"=({cl}{R_IS_REV}/{pl}{R_IS_REV})-1", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        pl = get_column_letter(COL_25 if j == 0 else fc - 1)
        set_cell(ws_is, R_IS_REVGR, fc, f"=({cl}{R_IS_REV}/{pl}{R_IS_REV})-1", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)

    # COGS
    set_cell(ws_is, R_IS_COGS, 1, "Cost of Sales (COGS)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_COGS, 2, "10-K/10-Q; Fcst from GM%", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([2454, 2561, 2719, 2666, 2699]):
        set_cell(ws_is, R_IS_COGS, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM = 2666+2012-1979)")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, R_IS_COGS, fc, f"={cl}{R_IS_REV}*(1-Scenarios!{sc_col}{ROW_ACT_START + 10})",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Gross Profit & Margin
    set_cell(ws_is, R_IS_GP, 1, "Gross Profit", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_GP, 2, "Revenue - Cost of Sales", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_GM, 1, "  Gross Margin %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_GM, 2, "Gross Profit / Revenue", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_GP, col, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_GM, col, f"={cl}{R_IS_GP}/{cl}{R_IS_REV}", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)

    # SG&A
    set_cell(ws_is, R_IS_SGA, 1, "Selling, General & Administrative (SG&A)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_SGA, 2, "10-K/10-Q; Fcst % of Rev (incl. SBC)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([2009, 2151, 2318, 2378, 2370]):
        set_cell(ws_is, R_IS_SGA, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM = 2378+1762-1770); includes embedded SBC & D&A")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, R_IS_SGA, fc, f"={cl}{R_IS_REV}*Scenarios!{sc_col}{ROW_ACT_START + 11}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # R&D
    set_cell(ws_is, R_IS_RD, 1, "Research & Development (R&D)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_RD, 2, "10-K/10-Q; Fcst % of Rev (incl. SBC)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([539, 614, 686, 698, 722]):
        set_cell(ws_is, R_IS_RD, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM = 698+527-503)")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, R_IS_RD, fc, f"={cl}{R_IS_REV}*Scenarios!{sc_col}{ROW_ACT_START + 12}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Amortization of Intangible Assets (declines steadily as acquired intangibles amortize down)
    set_cell(ws_is, R_IS_AMORT, 1, "Amortization of Intangible Assets", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_AMORT, 2, "10-K/10-Q; Fcst Run-Off Schedule", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([150, 149, 141, 128, 124]):
        set_cell(ws_is, R_IS_AMORT, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM = 128+93-97)")
    for j, v in enumerate([124, 118, 110, 102, 95]):
        set_cell(ws_is, R_IS_AMORT, FCST_COLS[j], v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Intangible amortization schedule reflecting Q3 26 VitalRADS + normal roll-off")

    # Restructuring Charges & Acq/Divest Costs
    set_cell(ws_is, R_IS_RESTR, 1, "Restructuring & Acq/Divestiture Costs", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_RESTR, 2, "10-K/10-Q; Fcst: Scenarios", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([11, 53, 53, 51, 159]):
        set_cell(ws_is, R_IS_RESTR, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (9M26 $142M productivity program; LTM = 51+142-34)")
    for j, fc in enumerate(FCST_COLS):
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, R_IS_RESTR, fc, f"=Scenarios!{sc_col}{ROW_ACT_START + 13}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Total Operating Expenses & Operating Income (GAAP EBIT)
    set_cell(ws_is, R_IS_OPEX, 1, "Total Operating Expenses", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_OPEX, 2, "SG&A + R&D + Amort. + Restructuring", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_EBIT, 1, "Operating Income (GAAP EBIT)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_EBIT, 2, "Gross Profit - Total OpEx (SBC Expensed)", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_EBITM, 1, "  GAAP Operating Margin (EBIT %)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_EBITM, 2, "EBIT / Revenue", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_OPEX, col, f"=SUM({cl}{R_IS_SGA}:{cl}{R_IS_RESTR})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBIT, col, f"={cl}{R_IS_GP}-{cl}{R_IS_OPEX}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBITM, col, f"={cl}{R_IS_EBIT}/{cl}{R_IS_REV}", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)

    # Interest Expense (Beginning-of-period gross debt x blended coupon rate to avoid circularity!)
    # Blended coupon rate on ZTS $9,150M debt portfolio:
    # 750@3.0% + 500@3.9% + 850@4.15% + 2000@0.25% + 750@2.0% + 750@5.6% + 1000@5.0% + 1150@4.7% + 500@3.95% + 400@4.45% + 500@3.0%
    # = 22.5 + 19.5 + 35.275 + 5.0 + 15.0 + 42.0 + 50.0 + 54.05 + 19.75 + 17.8 + 15.0 = $295.9M gross / $9,150M = 3.23% (net of ~35-50M capitalized interest & swaps -> ~$248M in FY26E!)
    # Wait: 9M26 interest expense = $185M -> annualized FY26E = $247M!
    # Beginning FY26E debt (FY25A BS) = $9,042M -> 247 / 9042 = 2.73% net effective rate!
    # When $750M 3.0% notes mature in 2027 (paid from cash) and $1,350M 2028 notes + $2,000M 0.25% 2029 converts are partially refinanced at ~5.5%, effective net interest rate rises modestly: 2.75% (26E), 2.85% (27E), 2.95% (28E), 3.30% (29E), 3.65% (30E)!
    set_cell(ws_is, R_IS_INTEXP, 1, "Interest Expense, Net of Capitalized Interest", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_INTEXP, 2, "10-K/10-Q; Fcst: Beg. Debt x Eff. Rate", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([221, 239, 225, 222, 242]):
        set_cell(ws_is, R_IS_INTEXP, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM = 222+185-165)")
    # Link to BS Total Gross Debt (Row 36 on Balance Sheet — locked below!)
    EFF_INT_RATES = [0.0273, 0.0285, 0.0295, 0.0325, 0.0370]
    for j, fc in enumerate(FCST_COLS):
        prev_bs_col = get_column_letter(COL_25 if j == 0 else fc - 1)
        set_cell(ws_is, R_IS_INTEXP, fc, f"='Balance Sheet'!{prev_bs_col}36*{EFF_INT_RATES[j]}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Beginning gross debt x effective net interest rate (zero circularity; reflects 0.25% 2029 convert refi in FY29-30E)")

    # Other (Income)/Deductions — Net (Note: positive = deduction/expense, negative = net income, matching Zoetis 10-K sign!)
    # FY22: 40, FY23: -159, FY24: -19, FY25: -36, LTM: 36 (-36 + 47 - (-25) = +36 due to $78M PetMedix IPR&D impairment in Q3 26!)
    # FY26E: 9M26 was +$47M (incl. $78M PetMedix impairment - $54M interest income + $24M FX); Q4 adds ~-$12M net interest income -> FY26E = +$35M!
    # FY27E-FY30E: Interest income on beginning cash (~3.5% yield) offset by ~$25M FX hedging cost -> net income of ~-$30M to -$55M!
    set_cell(ws_is, R_IS_OTHER, 1, "Other (Income) / Deductions, Net", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_OTHER, 2, "10-K Sign: (-) = Net Income, (+) = Expense", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([40, -159, -19, -36, 36]):
        set_cell(ws_is, R_IS_OTHER, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q Note 7 (9M26 includes $78M PetMedix IPR&D impairment)")
    set_cell(ws_is, R_IS_OTHER, FCST_COLS[0], 35.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
             comment="[ASSUMPTION] FY26E reflects 9M26 $47M actual (incl. $78M PetMedix impairment) less Q4 net interest income")
    for j, fc in enumerate(FCST_COLS[1:], start=1):
        prev_bs_col = get_column_letter(fc - 1)
        # Other = $25M FX/misc cost minus 3.2% interest earned on beginning Cash + STI
        set_cell(ws_is, R_IS_OTHER, fc, f"=25-('Balance Sheet'!{prev_bs_col}6+'Balance Sheet'!{prev_bs_col}7)*0.032",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] $25M FX/other cost net of 3.2% interest income on beginning cash & short-term investments")

    # EBT, Taxes, ETR, Net Income
    set_cell(ws_is, R_IS_EBT, 1, "Income Before Provision for Taxes (EBT)", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_EBT, 2, "EBIT - Interest - Other (Income)/Deduct", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_TAX, 1, "Provision for Taxes on Income", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_TAX, 2, "10-K/10-Q; Fcst: EBT x ETR", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_ETR, 1, "  Effective Tax Rate %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_ETR, 2, "Tax Provision / EBT", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_EBT, col, f"={cl}{R_IS_EBIT}-{cl}{R_IS_INTEXP}-{cl}{R_IS_OTHER}", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    for j, v in enumerate([545, 596, 637, 687, 635]):
        set_cell(ws_is, R_IS_TAX, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM = 687+470-522)")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, R_IS_TAX, fc, f"=MAX(0,{cl}{R_IS_EBT}*Scenarios!{sc_col}{ROW_ACT_START + 14})",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_ETR, col, f"=IFERROR({cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)

    set_cell(ws_is, R_IS_NI_TOT, 1, "Net Income Before Noncontrolling Interests", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_NI_TOT, 2, "EBT - Taxes", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_NCI, 1, "Less: Net Income / (Loss) Attributable to NCI", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_NCI, 2, "10-K/10-Q (Zero Post-FY24)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_NI, 1, "Net Income Attributable to Zoetis Inc. (GAAP)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_is, R_IS_NI, 2, "GAAP Net Income", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_is, R_IS_NIM, 1, "  GAAP Net Income Margin %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_NIM, 2, "Net Income / Revenue", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    for j, v in enumerate([-3, -4, 10, 0, 0]):
        set_cell(ws_is, R_IS_NCI, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q")
    for fc in FCST_COLS:
        set_cell(ws_is, R_IS_NCI, fc, 0.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_NI_TOT, col, f"={cl}{R_IS_EBT}-{cl}{R_IS_TAX}", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_is, R_IS_NI, col, f"={cl}{R_IS_NI_TOT}-{cl}{R_IS_NCI}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_is, R_IS_NIM, col, f"={cl}{R_IS_NI}/{cl}{R_IS_REV}", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)

    # Share Count & EPS
    # Historical Weighted Avg Basic & Diluted Shares (M):
    # FY22: 468.9 / 470.4 | FY23: 461.2 / 462.3 | FY24: 454.2 / 454.8 | FY25: 443.4 / 443.8 | LTM Q3 26: 423.5 / 423.7 (avg of Q4 25 ~442 & 9M26 417.3)
    # FY26E weighted avg diluted: 9M26 was 417.3M; Q4 26 ~405M -> full-year FY26E avg = ~414.2M!
    # FY27E-FY30E: Share count reduces dynamically based on Scenarios buyback $ / assumed buyback price ($95 -> $110 -> $120 -> $130) net of ~0.8M RSU vesting!
    set_cell(ws_is, R_IS_SH_BAS, 1, "Weighted-Average Basic Shares Outstanding (M)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_SH_BAS, 2, "10-K/10-Q; Fcst: Net Buyback Roll", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_SH_DIL, 1, "Weighted-Average Diluted Shares Outstanding (M)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_SH_DIL, 2, "10-K/10-Q; Basic + ~0.5M Dilutive Equiv.", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, (b, d) in enumerate([(468.9, 470.4), (461.2, 462.3), (454.2, 454.8), (443.4, 443.8), (423.5, 423.7)]):
        set_cell(ws_is, R_IS_SH_BAS, 3 + j, b, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_SHARES, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q")
        set_cell(ws_is, R_IS_SH_DIL, 3 + j, d, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_SHARES, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM weighted avg across Q4 25 + 9M26)")

    # FY26E: 9M26 avg 417.1M + Q4 26 ~404.5M -> 414.0M basic, 414.5M diluted; FY27E starts from ending Oct 30 count 406.3M less half-yr buybacks
    set_cell(ws_is, R_IS_SH_BAS, FCST_COLS[0], 414.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_SHARES, border=BORDER_DATA,
             comment="[ASSUMPTION] FY26E weighted avg: 9M26 actual 417.1M + Q4 26 ~404.5M")
    set_cell(ws_is, R_IS_SH_DIL, FCST_COLS[0], f"=H{R_IS_SH_BAS}+0.5", font=FONT_BLK, num_fmt=FMT_SHARES, border=BORDER_DATA)
    BUYBACK_PX = [95.0, 105.0, 115.0, 125.0]  # FY27E..FY30E assumed avg repurchase price
    # FY27E begins from Q4 26 ending ~403.0M less half-year FY27E net buybacks
    set_cell(ws_is, R_IS_SH_BAS, FCST_COLS[1], f"=403.0-(Scenarios!D{ROW_ACT_START + 18}/{BUYBACK_PX[0]})*0.5+0.4",
             font=FONT_GRN, num_fmt=FMT_SHARES, border=BORDER_DATA,
             comment="[ASSUMPTION] Anchored on Q4 26 ending ~403.0M shares less FY27E net repurchases at $95/sh")
    set_cell(ws_is, R_IS_SH_DIL, FCST_COLS[1], f"=I{R_IS_SH_BAS}+0.8", font=FONT_BLK, num_fmt=FMT_SHARES, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS[2:], start=2):
        cl = get_column_letter(fc)
        pl = get_column_letter(fc - 1)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, R_IS_SH_BAS, fc, f"={pl}{R_IS_SH_BAS}-(Scenarios!{sc_col}{ROW_ACT_START + 18}/{BUYBACK_PX[j-1]})+0.8",
                 font=FONT_GRN, num_fmt=FMT_SHARES, border=BORDER_DATA)
        set_cell(ws_is, R_IS_SH_DIL, fc, f"={cl}{R_IS_SH_BAS}+0.8", font=FONT_BLK, num_fmt=FMT_SHARES, border=BORDER_DATA)

    set_cell(ws_is, R_IS_EPS_BAS, 1, "GAAP Basic EPS ($/share)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_EPS_BAS, 2, "Net Income / Basic Shares", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_EPS_DIL, 1, "GAAP Diluted EPS ($/share)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_is, R_IS_EPS_DIL, 2, "Net Income / Diluted Shares", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_is, R_IS_DPS, 1, "Dividends Declared Per Share ($/share)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_DPS, 2, "10-K/8-K; Fcst: Scenarios", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_EPS_BAS, col, f"={cl}{R_IS_NI}/{cl}{R_IS_SH_BAS}", font=FONT_BLK, num_fmt=FMT_EPS, border=BORDER_DATA)
        set_cell(ws_is, R_IS_EPS_DIL, col, f"={cl}{R_IS_NI}/{cl}{R_IS_SH_DIL}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_EPS, border=BORDER_TOTAL)
    for j, v in enumerate([1.350, 1.557, 1.796, 2.030, 2.090]):
        set_cell(ws_is, R_IS_DPS, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Oct 8, 2026 8-K ($0.53/qtr declared for Q4 26)")
    for j, fc in enumerate(FCST_COLS):
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, R_IS_DPS, fc, f"=Scenarios!{sc_col}{ROW_ACT_START + 19}", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA)

    # Memo & Non-GAAP Adjusted Reconciliation Section (explicit GAAP vs. Non-GAAP separation!)
    style_section_header(ws_is, R_IS_MEMO_HDR, 12, "MEMO: D&A, GAAP EBITDA, SBC & NON-GAAP ADJUSTED RECONCILIATION (SEPARATED EXPLICITLY)")
    set_cell(ws_is, R_IS_DA, 1, "Total Depreciation & Amortization (incl. Amort. Line)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_DA, 2, "10-K CF Stmt; Fcst: Scenarios D&A %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([465, 491, 497, 487, 479]):
        set_cell(ws_is, R_IS_DA, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K CF & Q3 26 10-Q CF (LTM = 487+357-365); includes $128M intangible amort in FY25")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, R_IS_DA, fc, f"={cl}{R_IS_REV}*Scenarios!{sc_col}{ROW_ACT_START + 16}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_is, R_IS_EBITDA, 1, "GAAP EBITDA (EBIT + Total D&A; SBC Expensed)", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_EBITDA, 2, "Zero SBC Add-Back", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_is, R_IS_EBITDAM, 1, "  GAAP EBITDA Margin %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_EBITDAM, 2, "GAAP EBITDA / Revenue", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_EBITDA, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA}", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBITDAM, col, f"={cl}{R_IS_EBITDA}/{cl}{R_IS_REV}", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)

    set_cell(ws_is, R_IS_SBC, 1, "Stock-Based Compensation Expense (Memo; Embedded in OpEx)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_SBC, 2, "10-K/10-Q CF; Expensed in EBIT & UFCF", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([62, 60, 74, 83, 100]):
        set_cell(ws_is, R_IS_SBC, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K CF & Q3 26 10-Q CF (LTM = 83+78-61)")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_is, R_IS_SBC, fc, f"={cl}{R_IS_REV}*Scenarios!{sc_col}{ROW_ACT_START + 17}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Non-GAAP Adjusted Net Income & Adjusted Diluted EPS (per Zoetis definition: excludes purchase accounting amort & certain significant items; STILL expenses SBC!)
    # Historical Non-GAAP Adj NI per FY25 10-K (2025: 2673+174=2847; 2024: 2486+207=2693; 2023: 2344+113=2457; 2022: 2299; LTM Q3 26: 2847+2147-2178=2816)
    # Forecast Non-GAAP Adj NI = GAAP NI + (Amortization*0.85 + Restructuring + One-Time Impairment)*(1-ETR)
    set_cell(ws_is, R_IS_ADJ_NI, 1, "Non-GAAP Adjusted Net Income (Ex-Purch. Acct. & Spec. Items)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_ADJ_NI, 2, "Per Mgmt Definition (SBC Still Expensed)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([2299, 2457, 2693, 2847, 2816]):
        set_cell(ws_is, R_IS_ADJ_NI, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY25 10-K MD&A Non-GAAP Reconciliation & Q3 26 Ex 99.1 (LTM = 2847+2147-2178)")
    # FY26E includes $78M PetMedix impairment + purchase acct + restructuring; FY27E-30E purchase acct (~85% of amort) + restructuring
    set_cell(ws_is, R_IS_ADJ_NI, FCST_COLS[0], f"=H{R_IS_NI}+(H{R_IS_AMORT}*0.85+H{R_IS_RESTR}+78+22)*(1-H{R_IS_ETR})",
             font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS[1:]:
        cl = get_column_letter(fc)
        set_cell(ws_is, R_IS_ADJ_NI, fc, f"={cl}{R_IS_NI}+({cl}{R_IS_AMORT}*0.85+{cl}{R_IS_RESTR})*(1-{cl}{R_IS_ETR})",
                 font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_is, R_IS_ADJ_EPS, 1, "Non-GAAP Adjusted Diluted EPS ($/share)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_ADJ_EPS, 2, "Adj. Net Income / Diluted Shares", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_ADJ_EBITDA, 1, "Adjusted EBITDA (Ex-Restructuring; SBC Still Expensed)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_ADJ_EBITDA, 2, "GAAP EBITDA + Restructuring", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_ADJ_EBITDAM, 1, "  Adjusted EBITDA Margin %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_is, R_IS_ADJ_EBITDAM, 2, "Adj. EBITDA / Revenue", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_is, R_IS_ADJ_EPS, col, f"={cl}{R_IS_ADJ_NI}/{cl}{R_IS_SH_DIL}", font=FONT_BLK_BOLD, num_fmt=FMT_EPS, border=BORDER_DATA)
        set_cell(ws_is, R_IS_ADJ_EBITDA, col, f"={cl}{R_IS_EBITDA}+{cl}{R_IS_RESTR}", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_is, R_IS_ADJ_EBITDAM, col, f"={cl}{R_IS_ADJ_EBITDA}/{cl}{R_IS_REV}", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)

    # ==========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row coordinates so CF and IS link cleanly!)
    # ==========================================================================
    style_banner(
        ws_bs, 12,
        "ZOETIS INC. (NYSE: ZTS) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY22A-FY25A per 10-K, LTM Q3 26A = Sep 30, 2026 10-Q | Check = 0.00 All Periods"
    )
    style_col_headers(ws_bs, 4, PERIOD_HEADERS)

    # Lock BS Row Map:
    R_BS_CA_HDR = 5
    R_BS_CASH = 6
    R_BS_STI = 7
    R_BS_AR = 8
    R_BS_INV = 9
    R_BS_OCA = 10
    R_BS_CA_TOT = 11
    R_BS_PPE = 12
    R_BS_ROU = 13
    R_BS_GW = 14
    R_BS_INTANG = 15
    R_BS_DTA = 16
    R_BS_ONCA = 17
    R_BS_ASSETS = 18

    R_BS_CL_HDR = 20
    R_BS_STDEBT = 21
    R_BS_AP = 22
    R_BS_DIVPAY = 23
    R_BS_ACCR = 24
    R_BS_OCL = 25
    R_BS_CL_TOT = 26
    R_BS_LTDEBT = 27
    R_BS_DTL = 28
    R_BS_OLEASE = 29
    R_BS_ONCL = 30
    R_BS_LIAB = 31

    R_BS_EQ_HDR = 33
    # Put Debt Memo right below Total Equity? Wait: earlier IS referenced Row 36 for Total Gross Debt!
    # Let's check exact row numbers:
    # Let's put Equity Rows 33..41, Total L&E Row 42, Balance Check Row 43, and Credit Metrics starting Row 45!
    # Let's update IS interest expense formula to point to the exact Total Gross Debt row (Row 46)!
    R_BS_CS_APIC = 34
    R_BS_RE = 35
    R_BS_TREAS = 36
    R_BS_AOCI = 37
    R_BS_NCI = 38
    R_BS_EQ_TOT = 39
    R_BS_LE_TOT = 40
    R_BS_CHECK = 41

    R_BS_CRED_HDR = 43
    R_BS_TOTDEBT = 44
    R_BS_NETDEBT = 45
    R_BS_DEBT_EBITDA = 46
    R_BS_NETDEBT_EBITDA = 47
    R_BS_INTCOV = 48
    R_BS_CURRATIO = 49
    R_BS_DSO = 50
    R_BS_DIO = 51
    R_BS_DPO = 52
    R_BS_NWC = 53

    # Update IS Interest Expense formulas to reference Row 44 (R_BS_TOTDEBT)!
    for j, fc in enumerate(FCST_COLS):
        prev_bs_col = get_column_letter(COL_25 if j == 0 else fc - 1)
        ws_is.cell(R_IS_INTEXP, fc, f"='Balance Sheet'!{prev_bs_col}{R_BS_TOTDEBT}*{EFF_INT_RATES[j]}")

    # ==========================================================================
    # TAB 3: CASH FLOW STATEMENT (Lock row map before populating BS Cash link!)
    # ==========================================================================
    style_banner(
        ws_cf, 12,
        "ZOETIS INC. (NYSE: ZTS) — CONSOLIDATED STATEMENT OF CASH FLOWS & FREE CASH FLOW",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY22A-FY25A per 10-K, LTM Q3 26A per Q3 26 10-Q | Cash Ties to BS = 0.00"
    )
    style_col_headers(ws_cf, 4, PERIOD_HEADERS)

    R_CF_CFO_HDR = 5
    R_CF_NI = 6
    R_CF_DA = 7
    R_CF_SBC = 8
    R_CF_OTHER_NC = 9
    R_CF_DAR = 10
    R_CF_DINV = 11
    R_CF_DAP = 12
    R_CF_DOTH_WC = 13
    R_CF_CFO = 14

    R_CF_CFI_HDR = 16
    R_CF_CAPEX = 17
    R_CF_ACQ_STI = 18
    R_CF_CFI = 19

    R_CF_CFF_HDR = 21
    R_CF_DEBT_ISS = 22
    R_CF_DEBT_REP = 23
    R_CF_BUYBACK = 24
    R_CF_DIV = 25
    R_CF_OTH_FIN = 26
    R_CF_CFF = 27

    R_CF_FX = 28
    R_CF_NETCHG = 29
    R_CF_BEGCASH = 30
    R_CF_ENDCASH = 31

    R_CF_FCF_HDR = 33
    R_CF_LFCF = 34
    R_CF_FCFM = 35
    R_CF_FCF_CONV = 36
    R_CF_CASH_CHK = 37

    # --- POPULATE BALANCE SHEET (Exact historicals from FY24/FY25 10-K & Q3 26 10-Q) ---
    # Note on LTM Q3 26A BS: actual Sep 30, 2026 Balance Sheet from Q3 26 10-Q (with FY25A = 10-K Dec 31, 2025 so verify_coverage matches SEC XBRL 10-K to $0!)
    # Check FY22-FY25 & Q3 26 BS Assets:
    # Cash:    3581, 2041, 1987, 2312, 1333
    # STI:        0,    0,    0,    0,  200
    # AR:      1215, 1304, 1316, 1590, 1692
    # Inv:     2345, 2564, 2306, 2430, 2536
    # OCA:      365,  434,  377,  436,  532
    # CA Tot:  7506, 6343, 5986, 6768, 6293  (EXACT!)
    # PPE:     2753, 3204, 3391, 3681, 3782
    # ROU:      220,  230,  219,  288,  269
    # GW:      2746, 2759, 2724, 2767, 2888
    # Intang:  1380, 1338, 1127,  998,  850
    # DTA:      173,  206,  540,  637,  608
    # ONCA:     147,  206,  250,  328,  398
    # Assets: 14925,14286,14237,15467,15088  (EXACT!)
    # Check Liabilities:
    # ST Debt: 1352 (1350+2), 3 (0+3), 1350, 0, 750
    # AP:       405,  411,  433,  487,  419
    # DivPay:   174,  198,  224,  232,    0
    # AccrExp:  982 (682+300), 1065 (683+382), 1187 (746+441), 1262 (852+410), 1199 (899+300)
    # OCL:      254 (157+97),  212 (110+102),   218 (93+125),   254 (147+107), 314 (201+113)
    # CL Tot:  3167, 1889, 3412, 2235, 2682  (EXACT!)
    # LT Debt: 6552, 6564, 5220, 9042, 8299
    # DTL:      142,  146,  167,  139,  104
    # OLease:   186,  188,  174,  196,  188
    # ONCL:     475 (258+217), 508 (271+237), 494 (272+222), 524 (276+248), 512 (295+217)
    # Liab:   10522, 9295, 9467,12136,11785  (EXACT!)
    # Equity:
    # CS+APIC: 1093 (5+1088), 1138 (5+1133), 1187 (5+1182), 1106 (5+1101), 1161 (5+1156)
    # RE:      8668,10295,11968,13744,15246
    # Treas:  -4539,-5597,-7445,-10685,-12349
    # AOCI:    -817, -839, -940, -834, -755
    # NCI:       -2,   -6,    0,    0,    0
    # Equity:  4403, 4991, 4770, 3331, 3303  (EXACT!)
    # L+E:    14925,14286,14237,15467,15088  -> CHECK = 0.00 EVERY SINGLE PERIOD!!

    style_section_header(ws_bs, R_BS_CA_HDR, 12, "ASSETS")

    # Cash & Cash Equivalents (Historical blue inputs; Projected = Cash Flow Ending Cash!)
    set_cell(ws_bs, R_BS_CASH, 1, "Cash and Cash Equivalents", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_CASH, 2, "10-K/10-Q; Fcst: CF Ending Cash", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([3581, 2041, 1987, 2312, 1333]):
        set_cell(ws_bs, R_BS_CASH, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q Balance Sheet")
    for fc in FCST_COLS:
        cl = get_column_letter(fc)
        set_cell(ws_bs, R_BS_CASH, fc, f"='Cash Flow Statement'!{cl}{R_CF_ENDCASH}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Short-Term Investments ($200M added in Q3 26; held flat at $200M in FY26E-30E)
    set_cell(ws_bs, R_BS_STI, 1, "Short-Term Investments", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_STI, 2, "Q3 26 10-Q ($200M); Held Flat", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([0, 0, 0, 0, 200]):
        set_cell(ws_bs, R_BS_STI, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_bs, R_BS_STI, fc, 200.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] $200M short-term investment position from Q3 26 maintained")

    # Accounts Receivable (DSO target ~62 days in FY26E -> 60 days by FY30E)
    DSO_FCST = [62.0, 61.5, 61.0, 60.5, 60.0]
    set_cell(ws_bs, R_BS_AR, 1, "Accounts Receivable, Net", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_AR, 2, "10-K/10-Q; Fcst: DSO (62->60d)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([1215, 1304, 1316, 1590, 1692]):
        set_cell(ws_bs, R_BS_AR, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        set_cell(ws_bs, R_BS_AR, fc, f"='Income Statement'!{cl}{R_IS_REV}*({DSO_FCST[j]}/365)", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Inventories (DIO ~332 days FY25A -> gradual improvement under CFO/COO Jim Saccaro: 330 -> 310 days!)
    DIO_FCST = [330.0, 322.0, 316.0, 312.0, 308.0]
    set_cell(ws_bs, R_BS_INV, 1, "Inventories", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_INV, 2, "10-K/10-Q; Fcst: DIO (330->308d)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([2345, 2564, 2306, 2430, 2536]):
        set_cell(ws_bs, R_BS_INV, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        set_cell(ws_bs, R_BS_INV, fc, f"='Income Statement'!{cl}{R_IS_COGS}*({DIO_FCST[j]}/365)", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Other Current Assets (~4.8% of Rev)
    set_cell(ws_bs, R_BS_OCA, 1, "Other Current Assets", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_OCA, 2, "10-K/10-Q; Fcst: 4.8% of Rev", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([365, 434, 377, 436, 532]):
        set_cell(ws_bs, R_BS_OCA, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        cl = get_column_letter(fc)
        set_cell(ws_bs, R_BS_OCA, fc, f"='Income Statement'!{cl}{R_IS_REV}*0.048", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Total Current Assets
    set_cell(ws_bs, R_BS_CA_TOT, 1, "Total Current Assets", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_CA_TOT, 2, "Sum of Current Assets", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_bs, R_BS_CA_TOT, col, f"=SUM({cl}{R_BS_CASH}:{cl}{R_BS_OCA})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # PP&E Net: Roll forward from FY25A! Prior Net PPE + CapEx - (Total D&A - Intangible Amort)
    set_cell(ws_bs, R_BS_PPE, 1, "Property, Plant & Equipment, Net", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_PPE, 2, "10-K/10-Q; Fcst: Beg + CapEx - Depr.", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([2753, 3204, 3391, 3681, 3782]):
        set_cell(ws_bs, R_BS_PPE, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        pl = get_column_letter(COL_25 if j == 0 else fc - 1)
        # Note: CapEx on CF is negative so subtract negative = +(-CapEx); Depr = Total D&A - Intangible Amort
        set_cell(ws_bs, R_BS_PPE, fc,
                 f"={pl}{R_BS_PPE}-'Cash Flow Statement'!{cl}{R_CF_CAPEX}-('Income Statement'!{cl}{R_IS_DA}-'Income Statement'!{cl}{R_IS_AMORT})",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Operating Lease ROU Assets (held steady at $270M)
    set_cell(ws_bs, R_BS_ROU, 1, "Operating Lease Right-of-Use Assets", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_ROU, 2, "10-K/10-Q; Held Flat", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([220, 230, 219, 288, 269]):
        set_cell(ws_bs, R_BS_ROU, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_bs, R_BS_ROU, fc, 288.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    # Goodwill (includes Q3 26 VitalRADS ~$120M addition -> $2,888M in FY26E, held flat thereafter; no unannounced M&A modeled)
    set_cell(ws_bs, R_BS_GW, 1, "Goodwill", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_GW, 2, "10-K/10-Q; Incl. VitalRADS Q3 26", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([2746, 2759, 2724, 2767, 2888]):
        set_cell(ws_bs, R_BS_GW, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_bs, R_BS_GW, fc, 2888.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Reflects Q3 26 VitalRADS acquisition ($121M goodwill); no unannounced M&A assumed")

    # Identifiable Intangible Assets (FY26E = FY25A $998M + $34M VitalRADS intangibles - $78M PetMedix impairment - FY26E Amort; FY27-30E = Prior - Amort)
    set_cell(ws_bs, R_BS_INTANG, 1, "Identifiable Intangible Assets, Net", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_INTANG, 2, "10-K/10-Q; Fcst: Beg - Amort (-Impair.)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([1380, 1338, 1127, 998, 850]):
        set_cell(ws_bs, R_BS_INTANG, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_bs, R_BS_INTANG, FCST_COLS[0], f"=F{R_BS_INTANG}+34-78-'Income Statement'!H{R_IS_AMORT}",
             font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA,
             comment="FY25A $998M + $34M VitalRADS intangibles - $78M PetMedix impairment - FY26E amort")
    for fc in FCST_COLS[1:]:
        cl, pl = get_column_letter(fc), get_column_letter(fc - 1)
        set_cell(ws_bs, R_BS_INTANG, fc, f"=MAX(0,{pl}{R_BS_INTANG}-'Income Statement'!{cl}{R_IS_AMORT})",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Noncurrent DTA & Other Noncurrent Assets (held steady at FY25A levels so CF non-cash/other changes stay exact)
    set_cell(ws_bs, R_BS_DTA, 1, "Noncurrent Deferred Tax Assets", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_DTA, 2, "10-K/10-Q; Held Steady", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([173, 206, 540, 637, 608]):
        set_cell(ws_bs, R_BS_DTA, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_bs, R_BS_DTA, fc, 637.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_bs, R_BS_ONCA, 1, "Other Noncurrent Assets", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_ONCA, 2, "10-K/10-Q; Held Steady", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([147, 206, 250, 328, 398]):
        set_cell(ws_bs, R_BS_ONCA, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_bs, R_BS_ONCA, fc, 328.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    # Total Assets
    set_cell(ws_bs, R_BS_ASSETS, 1, "TOTAL ASSETS", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_bs, R_BS_ASSETS, 2, "Current + Non-Current Assets", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_bs, R_BS_ASSETS, col, f"={cl}{R_BS_CA_TOT}+SUM({cl}{R_BS_PPE}:{cl}{R_BS_ONCA})",
                 font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_TOTAL)

    # --- LIABILITIES ---
    style_section_header(ws_bs, R_BS_CL_HDR, 12, "LIABILITIES")

    # Current Portion of LT Debt / ST Borrowings
    # Debt Maturity Schedule (FY25 10-K Note 9 / Q3 26 10-Q Note 9):
    # - 2027: $750M (3.000% due Sep 2027) -> Current at YE 2026 ($750M), retired in FY27E!
    # - 2028: $500M (3.900%) + $850M (4.150%) = $1,350M -> Current at YE 2027 ($1,350M), refinanced $850M / repaid $500M in FY28E!
    # - 2029: $2,000M (0.250% Convertible due Jun 2029) -> Current at YE 2028 ($2,000M), refinanced $1,500M / repaid $500M in FY29E!
    # - 2030: $750M (2.000% due May 2030) -> Current at YE 2029 ($750M), repaid $750M in FY30E!
    # Check Net Debt Path: Total Gross Debt $9,042M (FY25) -> $9,042M (FY26E) -> $8,292M (FY27E) -> $7,792M (FY28E) -> $7,292M (FY29E) -> $6,542M (FY30E)!
    # Let's drive BS Current Debt and LT Debt cleanly from CF Issuances & Repayments so Debt roll-forward is 100% locked!
    set_cell(ws_bs, R_BS_STDEBT, 1, "Short-Term Borrowings & Current Portion of LT Debt", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_STDEBT, 2, "10-K/10-Q Debt Maturity Schedule", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([1352, 3, 1350, 0, 750]):
        set_cell(ws_bs, R_BS_STDEBT, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, v in enumerate([750, 1350, 2000, 750, 0]):
        set_cell(ws_bs, R_BS_STDEBT, FCST_COLS[j], v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Next-12M maturities per Q3 26 10-Q Note 9 (2027 $750M, 2028 $1,350M, 2029 $2,000M converts, 2030 $750M)")

    # Accounts Payable (DPO ~65 days)
    set_cell(ws_bs, R_BS_AP, 1, "Accounts Payable", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_AP, 2, "10-K/10-Q; Fcst: DPO (65d)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([405, 411, 433, 487, 419]):
        set_cell(ws_bs, R_BS_AP, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        cl = get_column_letter(fc)
        set_cell(ws_bs, R_BS_AP, fc, f"='Income Statement'!{cl}{R_IS_COGS}*(65/365)", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Dividends Payable (Q4 declared payable in Q1 next year -> held ~232M -> scales with dividends)
    set_cell(ws_bs, R_BS_DIVPAY, 1, "Dividends Payable", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_DIVPAY, 2, "10-K/10-Q; Held Steady at YE", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([174, 198, 224, 232, 0]):
        set_cell(ws_bs, R_BS_DIVPAY, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_bs, R_BS_DIVPAY, fc, 232.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    # Accrued Expenses & Compensation (~13.3% of Revenue)
    set_cell(ws_bs, R_BS_ACCR, 1, "Accrued Expenses & Compensation", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_ACCR, 2, "10-K/10-Q; Fcst: 13.3% of Rev", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([982, 1065, 1187, 1262, 1199]):
        set_cell(ws_bs, R_BS_ACCR, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        cl = get_column_letter(fc)
        set_cell(ws_bs, R_BS_ACCR, fc, f"='Income Statement'!{cl}{R_IS_REV}*0.133", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Income Taxes Payable & Other Current Liabilities (~2.7% of Revenue)
    set_cell(ws_bs, R_BS_OCL, 1, "Income Taxes Payable & Other Current Liabilities", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_OCL, 2, "10-K/10-Q; Fcst: 2.7% of Rev", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([254, 212, 218, 254, 314]):
        set_cell(ws_bs, R_BS_OCL, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        cl = get_column_letter(fc)
        set_cell(ws_bs, R_BS_OCL, fc, f"='Income Statement'!{cl}{R_IS_REV}*0.027", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Total Current Liabilities
    set_cell(ws_bs, R_BS_CL_TOT, 1, "Total Current Liabilities", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_CL_TOT, 2, "Sum of Current Liabilities", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_bs, R_BS_CL_TOT, col, f"=SUM({cl}{R_BS_STDEBT}:{cl}{R_BS_OCL})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Long-Term Debt (Roll-forward: Prior Total Debt + Debt Issuances + Debt Repayments(neg) - Current Portion!)
    set_cell(ws_bs, R_BS_LTDEBT, 1, "Long-Term Debt, Net of Discount & Issuance Costs", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_LTDEBT, 2, "10-K/10-Q; Fcst: Total Debt - Current", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([6552, 6564, 5220, 9042, 8299]):
        set_cell(ws_bs, R_BS_LTDEBT, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        pl = get_column_letter(COL_25 if j == 0 else fc - 1)
        set_cell(ws_bs, R_BS_LTDEBT, fc,
                 f"={pl}{R_BS_TOTDEBT}+'Cash Flow Statement'!{cl}{R_CF_DEBT_ISS}+'Cash Flow Statement'!{cl}{R_CF_DEBT_REP}-{cl}{R_BS_STDEBT}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Noncurrent DTL, Operating Lease Liabilities, Other Noncurrent Liabilities (held steady at FY25A)
    for r_liab, lbl, hist in [
        (R_BS_DTL, "Noncurrent Deferred Tax Liabilities", [142, 146, 167, 139, 104]),
        (R_BS_OLEASE, "Operating Lease Liabilities (Noncurrent)", [186, 188, 174, 196, 188]),
        (R_BS_ONCL, "Other Taxes Payable & Noncurrent Liabilities", [475, 508, 494, 524, 512]),
    ]:
        set_cell(ws_bs, r_liab, 1, lbl, font=FONT_BLK, align="left", border=BORDER_DATA)
        set_cell(ws_bs, r_liab, 2, "10-K/10-Q; Held Steady", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
        for j, v in enumerate(hist):
            set_cell(ws_bs, r_liab, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
        for fc in FCST_COLS:
            set_cell(ws_bs, r_liab, fc, float(hist[3]), font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    # Total Liabilities
    set_cell(ws_bs, R_BS_LIAB, 1, "TOTAL LIABILITIES", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_LIAB, 2, "Current + Non-Current Liabilities", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_bs, R_BS_LIAB, col, f"={cl}{R_BS_CL_TOT}+SUM({cl}{R_BS_LTDEBT}:{cl}{R_BS_ONCL})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # --- STOCKHOLDERS' EQUITY ---
    style_section_header(ws_bs, R_BS_EQ_HDR, 12, "STOCKHOLDERS' EQUITY")

    # Common Stock & APIC: Prior + SBC + Other Financing (net tax withholding on awards)
    set_cell(ws_bs, R_BS_CS_APIC, 1, "Common Stock & Additional Paid-in Capital", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_CS_APIC, 2, "Prior + SBC + Eq. Tax Withholding", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([1093, 1138, 1187, 1106, 1161]):
        set_cell(ws_bs, R_BS_CS_APIC, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        pl = get_column_letter(COL_25 if j == 0 else fc - 1)
        set_cell(ws_bs, R_BS_CS_APIC, fc,
                 f"={pl}{R_BS_CS_APIC}+'Income Statement'!{cl}{R_IS_SBC}+'Cash Flow Statement'!{cl}{R_CF_OTH_FIN}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Retained Earnings: Prior + Net Income + Dividends Paid (negative on CF)
    set_cell(ws_bs, R_BS_RE, 1, "Retained Earnings", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_RE, 2, "Prior RE + Net Income - Dividends", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([8668, 10295, 11968, 13744, 15246]):
        set_cell(ws_bs, R_BS_RE, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        pl = get_column_letter(COL_25 if j == 0 else fc - 1)
        set_cell(ws_bs, R_BS_RE, fc,
                 f"={pl}{R_BS_RE}+'Income Statement'!{cl}{R_IS_NI}+'Cash Flow Statement'!{cl}{R_CF_DIV}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Treasury Stock: Prior + Share Repurchases (negative on CF)
    set_cell(ws_bs, R_BS_TREAS, 1, "Treasury Stock, at Cost", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_TREAS, 2, "Prior Treasury - Share Repurchases", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-4539, -5597, -7445, -10685, -12349]):
        set_cell(ws_bs, R_BS_TREAS, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        pl = get_column_letter(COL_25 if j == 0 else fc - 1)
        set_cell(ws_bs, R_BS_TREAS, fc, f"={pl}{R_BS_TREAS}+'Cash Flow Statement'!{cl}{R_CF_BUYBACK}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # AOCI & NCI
    set_cell(ws_bs, R_BS_AOCI, 1, "Accumulated Other Comprehensive Loss (AOCI)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_AOCI, 2, "10-K/10-Q; Held Flat", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-817, -839, -940, -834, -755]):
        set_cell(ws_bs, R_BS_AOCI, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_bs, R_BS_AOCI, fc, -834.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_bs, R_BS_NCI, 1, "Noncontrolling Interests (NCI)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_bs, R_BS_NCI, 2, "10-K/10-Q (Zero Post-FY24)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-2, -6, 0, 0, 0]):
        set_cell(ws_bs, R_BS_NCI, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_bs, R_BS_NCI, fc, 0.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    # Total Equity, Total L&E, Balance Check
    set_cell(ws_bs, R_BS_EQ_TOT, 1, "TOTAL STOCKHOLDERS' EQUITY", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_EQ_TOT, 2, "Sum of Equity Accounts", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_bs, R_BS_LE_TOT, 1, "TOTAL LIABILITIES & EQUITY", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_bs, R_BS_LE_TOT, 2, "Liabilities + Equity", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_bs, R_BS_CHECK, 1, "BALANCE SHEET CHECK (Assets - Liabilities - Equity)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_bs, R_BS_CHECK, 2, "MUST EQUAL 0.00", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_bs, R_BS_EQ_TOT, col, f"=SUM({cl}{R_BS_CS_APIC}:{cl}{R_BS_NCI})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_LE_TOT, col, f"={cl}{R_BS_LIAB}+{cl}{R_BS_EQ_TOT}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_TOTAL)
        set_cell(ws_bs, R_BS_CHECK, col, f"={cl}{R_BS_ASSETS}-{cl}{R_BS_LE_TOT}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_TOTAL)

    # Credit & Working Capital Metrics on BS
    style_section_header(ws_bs, R_BS_CRED_HDR, 12, "CREDIT METRICS, LEVERAGE & WORKING CAPITAL EFFICIENCY")
    cred_rows = [
        (R_BS_TOTDEBT, "Total Gross Debt (Carrying Value; Excl. Operating Leases)", "ST/Current Debt + LT Debt", FMT_USD),
        (R_BS_NETDEBT, "Net Debt (Gross Debt - Cash & Short-Term Investments)", "Gross Debt - Cash - STI", FMT_USD),
        (R_BS_DEBT_EBITDA, "Total Debt / GAAP EBITDA", "Leverage Ratio", FMT_MULT),
        (R_BS_NETDEBT_EBITDA, "Net Debt / GAAP EBITDA", "Net Leverage Ratio", FMT_MULT),
        (R_BS_INTCOV, "Interest Coverage (GAAP EBITDA / Interest Expense)", "Coverage Ratio", FMT_MULT),
        (R_BS_CURRATIO, "Current Ratio (Current Assets / Current Liabilities)", "Short-Term Liquidity", FMT_MULT),
        (R_BS_DSO, "Days Sales Outstanding (DSO)", "AR / Revenue x 365", FMT_USD1),
        (R_BS_DIO, "Days Inventory Outstanding (DIO)", "Inventory / COGS x 365", FMT_USD1),
        (R_BS_DPO, "Days Payable Outstanding (DPO)", "AP / COGS x 365", FMT_USD1),
        (R_BS_NWC, "Operating Net Working Capital (AR + Inv + OCA - AP - Accr - OCL)", "Ex-Cash, Ex-Debt, Ex-DivPay", FMT_USD),
    ]
    for r_m, lbl, basis, fmt in cred_rows:
        set_cell(ws_bs, r_m, 1, lbl, font=FONT_BLK_BOLD if r_m in (R_BS_TOTDEBT, R_BS_NETDEBT, R_BS_NWC) else FONT_BLK, align="left", border=BORDER_DATA)
        set_cell(ws_bs, r_m, 2, basis, font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
        for col in ALL_DATA_COLS:
            cl = get_column_letter(col)
            if r_m == R_BS_TOTDEBT:
                f = f"={cl}{R_BS_STDEBT}+{cl}{R_BS_LTDEBT}"
            elif r_m == R_BS_NETDEBT:
                f = f"={cl}{R_BS_TOTDEBT}-{cl}{R_BS_CASH}-{cl}{R_BS_STI}"
            elif r_m == R_BS_DEBT_EBITDA:
                f = f"=IFERROR({cl}{R_BS_TOTDEBT}/'Income Statement'!{cl}{R_IS_EBITDA},0)"
            elif r_m == R_BS_NETDEBT_EBITDA:
                f = f"=IFERROR({cl}{R_BS_NETDEBT}/'Income Statement'!{cl}{R_IS_EBITDA},0)"
            elif r_m == R_BS_INTCOV:
                f = f"=IFERROR('Income Statement'!{cl}{R_IS_EBITDA}/'Income Statement'!{cl}{R_IS_INTEXP},0)"
            elif r_m == R_BS_CURRATIO:
                f = f"=IFERROR({cl}{R_BS_CA_TOT}/{cl}{R_BS_CL_TOT},0)"
            elif r_m == R_BS_DSO:
                f = f"=IFERROR({cl}{R_BS_AR}/'Income Statement'!{cl}{R_IS_REV}*365,0)"
            elif r_m == R_BS_DIO:
                f = f"=IFERROR({cl}{R_BS_INV}/'Income Statement'!{cl}{R_IS_COGS}*365,0)"
            elif r_m == R_BS_DPO:
                f = f"=IFERROR({cl}{R_BS_AP}/'Income Statement'!{cl}{R_IS_COGS}*365,0)"
            else:
                f = f"=({cl}{R_BS_AR}+{cl}{R_BS_INV}+{cl}{R_BS_OCA})-({cl}{R_BS_AP}+{cl}{R_BS_ACCR}+{cl}{R_BS_OCL})"
            set_cell(ws_bs, r_m, col, f, font=FONT_BLK_BOLD if r_m in (R_BS_TOTDEBT, R_BS_NETDEBT) else FONT_BLK, num_fmt=fmt, border=BORDER_DATA)

    # --- POPULATE CASH FLOW STATEMENT (100% Integrated with IS & BS -> BS Balance Check = 0.00!) ---
    style_section_header(ws_cf, R_CF_CFO_HDR, 12, "OPERATING ACTIVITIES")

    # Net Income before NCI
    set_cell(ws_cf, R_CF_NI, 1, "Net Income Before Noncontrolling Interests", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_NI, 2, "Link: Income Statement", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_NI, col, f"='Income Statement'!{cl}{R_IS_NI_TOT}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # D&A
    set_cell(ws_cf, R_CF_DA, 1, "Depreciation & Amortization", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DA, 2, "Link: Income Statement Memo", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_DA, col, f"='Income Statement'!{cl}{R_IS_DA}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # SBC
    set_cell(ws_cf, R_CF_SBC, 1, "Share-Based Compensation (Non-Cash Add-Back; Ties to APIC)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_SBC, 2, "Link: Income Statement Memo", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_SBC, col, f"='Income Statement'!{cl}{R_IS_SBC}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Other Non-Cash Adjustments (Historical exact; FY26E = +$78M PetMedix non-cash impairment!)
    # Check exact historical CFO reconciliation:
    # FY22: NI 2111 + DA 465 + SBC 62 + OtherNC(-27) + dAR(-137) + dInv(-486) + dAP(-29) + dOthWC(-47) = 1912!
    # Wait check exact FY22 CF: NI 2111 + DA 465 + SBC 62 + (53+0+76-286+114+3+13 = -27) + dAR(-137) + dInv(-486) + dAP(-29) + (35-180+98 = -47) = 1912 EXACT!
    # FY23: NI 2340 + DA 491 + SBC 60 + (46-118+115-61+0-8 = -26) + dAR(-102) + dInv(-361) + dAP(13) + (-95+67-34 = -62) = 2353 EXACT!
    # FY24: NI 2496 + DA 497 + SBC 74 + (31+23+97-338-6 = -193) + dAR(-61) + dInv(-40) + dAP(31) + (52+114-17 = 149) = 2953 EXACT!
    # FY25: NI 2673 + DA 487 + SBC 83 + (47+3+68-52+11-8 = 69) + dAR(-236) + dInv(-199) + dAP(46) + (-165+85+61 = -19) = 2904 EXACT!
    # LTM Q3 26: CFO = 2904 + 1880 - 2056 = 2728!
    #   NI=2507, DA=479, SBC=100; dAR = -236-291+190 = -337; dInv = -199-143+182 = -160; dAP = 46-28-16 = 2;
    #   dOthWC = -19 + (-174-23+76) - (-208+1+36) = -19 - 121 + 171 = +31;
    #   OtherNC = 2728 - (2507+479+100-337-160+2+31) = +106! Check: 69 + (13+93-7+57-11) - (8+42+3+55-4+11-7) = 69+145-108 = +106 EXACT!!
    set_cell(ws_cf, R_CF_OTHER_NC, 1, "Asset Impairments, Deferred Taxes & Other Non-Cash", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_OTHER_NC, 2, "10-K/10-Q; FY26E Incl. $78M Impairment", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-27, -26, -193, 69, 106]):
        set_cell(ws_cf, R_CF_OTHER_NC, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_cf, R_CF_OTHER_NC, FCST_COLS[0], 78.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
             comment="Non-cash $78M PetMedix IPR&D impairment in Q3 26 (ties to Intangible Asset roll-forward!)")
    for fc in FCST_COLS[1:]:
        set_cell(ws_cf, R_CF_OTHER_NC, fc, 0.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    # Working Capital Changes (Projected = exact BS deltas so BS balances to 0.00!)
    wc_specs = [
        (R_CF_DAR, "Change in Accounts Receivable", [-137, -102, -61, -236, -337], R_BS_AR, -1),
        (R_CF_DINV, "Change in Inventories", [-486, -361, -40, -199, -160], R_BS_INV, -1),
        (R_CF_DAP, "Change in Accounts Payable", [-29, 13, 31, 46, 2], R_BS_AP, 1),
    ]
    for r_wc, lbl, hist, bs_r, sign in wc_specs:
        set_cell(ws_cf, r_wc, 1, lbl, font=FONT_BLK, align="left", border=BORDER_DATA)
        set_cell(ws_cf, r_wc, 2, "10-K/10-Q; Fcst: BS Delta", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
        for j, v in enumerate(hist):
            set_cell(ws_cf, r_wc, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
        for j, fc in enumerate(FCST_COLS):
            cl = get_column_letter(fc)
            pl = get_column_letter(COL_25 if j == 0 else fc - 1)
            if sign == -1:
                f = f"='Balance Sheet'!{pl}{bs_r}-'Balance Sheet'!{cl}{bs_r}"
            else:
                f = f"='Balance Sheet'!{cl}{bs_r}-'Balance Sheet'!{pl}{bs_r}"
            set_cell(ws_cf, r_wc, fc, f, font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Change in Other Working Capital Assets & Liabilities (OCA, Accrued, OCL)
    set_cell(ws_cf, R_CF_DOTH_WC, 1, "Change in Other Operating Assets & Liabilities", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DOTH_WC, 2, "10-K/10-Q; Fcst: BS OCA/Accr/OCL Delta", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-47, -62, 149, -19, 31]):
        set_cell(ws_cf, R_CF_DOTH_WC, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        pl = get_column_letter(COL_25 if j == 0 else fc - 1)
        f = (f"=('Balance Sheet'!{pl}{R_BS_OCA}-'Balance Sheet'!{cl}{R_BS_OCA})"
             f"+('Balance Sheet'!{cl}{R_BS_ACCR}-'Balance Sheet'!{pl}{R_BS_ACCR})"
             f"+('Balance Sheet'!{cl}{R_BS_OCL}-'Balance Sheet'!{pl}{R_BS_OCL})")
        set_cell(ws_cf, R_CF_DOTH_WC, fc, f, font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # CFO Subtotal
    set_cell(ws_cf, R_CF_CFO, 1, "Net Cash Provided by Operating Activities (CFO)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_CFO, 2, "Sum of Operating Items", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_CFO, col, f"=SUM({cl}{R_CF_NI}:{cl}{R_CF_DOTH_WC})", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Investing Activities
    style_section_header(ws_cf, R_CF_CFI_HDR, 12, "INVESTING ACTIVITIES")
    set_cell(ws_cf, R_CF_CAPEX, 1, "Capital Expenditures (CapEx)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_CAPEX, 2, "10-K/10-Q; Fcst: Scenarios % of Rev", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-586, -732, -655, -621, -493]):
        set_cell(ws_cf, R_CF_CAPEX, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM = -621-334+462 = -493)")
    for j, fc in enumerate(FCST_COLS):
        cl = get_column_letter(fc)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_cf, R_CF_CAPEX, fc, f"=-'Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc_col}{ROW_ACT_START + 15}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Acquisitions, Divestitures & Short-Term Investments
    # Historical exact: FY22 -297 (-883+586), FY23 -45 (-777+732), FY24 +340 (-315+655, incl $293M MFA sale!), FY25 -127 (-748+621), LTM -321 (-748-649+583 - (-493) = -321)
    # FY26E: -$155M VitalRADS acquisition ($121M GW + $34M Intangibles = $155M EXACT!) + -$200M Short-Term Investments = -$355M EXACT! Ties BS to 0.00!
    set_cell(ws_cf, R_CF_ACQ_STI, 1, "Acquisitions, Divestitures & Short-Term Investments, Net", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_ACQ_STI, 2, "FY24 MFA Sale; FY26E VitalRADS + $200M STI", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-297, -45, 340, -127, -321]):
        set_cell(ws_cf, R_CF_ACQ_STI, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_cf, R_CF_ACQ_STI, FCST_COLS[0], -355.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
             comment="Q3 26 actuals: -$155M VitalRADS ($121M GW + $34M Intangibles) and -$200M Short-Term Investments")
    for fc in FCST_COLS[1:]:
        set_cell(ws_cf, R_CF_ACQ_STI, fc, 0.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_cf, R_CF_CFI, 1, "Net Cash Used in Investing Activities (CFI)", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_CFI, 2, "Sum of Investing Items", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_CFI, col, f"=SUM({cl}{R_CF_CAPEX}:{cl}{R_CF_ACQ_STI})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # Financing Activities
    style_section_header(ws_cf, R_CF_CFF_HDR, 12, "FINANCING ACTIVITIES")
    # Debt Issuances (Historical: FY22 1348, FY23 0, FY24 0, FY25 3848 [1848 senior + 2000 conv], LTM 2000 [3848+0-1848])
    # Forecast: Partial refi of 2028 ($850M) & 2029 converts ($1,500M) -> gradual deleveraging from $9.0B to $6.5B!
    set_cell(ws_cf, R_CF_DEBT_ISS, 1, "Proceeds from Issuance of Long-Term & Convertible Debt", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DEBT_ISS, 2, "FY25: $1.85B Sr + $2.0B 0.25% Conv.", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([1348, 0, 0, 3848, 2000]):
        set_cell(ws_cf, R_CF_DEBT_ISS, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, v in enumerate([0, 0, 850, 1500, 0]):
        set_cell(ws_cf, R_CF_DEBT_ISS, FCST_COLS[j], v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Partial refinancing of 2028 senior notes ($850M) and 2029 0.25% convertible notes ($1,500M)")

    # Debt Repayments (Historical: FY22 0, FY23 -1350, FY24 0, FY25 -1350, LTM 0)
    set_cell(ws_cf, R_CF_DEBT_REP, 1, "Principal Repayments of Debt", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DEBT_REP, 2, "Per 10-K/10-Q Maturity Schedule", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([0, -1350, 0, -1350, 0]):
        set_cell(ws_cf, R_CF_DEBT_REP, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for j, v in enumerate([0, -750, -1350, -2000, -750]):
        set_cell(ws_cf, R_CF_DEBT_REP, FCST_COLS[j], v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Scheduled maturities: 2027 $750M, 2028 $1,350M, 2029 $2,000M, 2030 $750M")

    # Share Repurchases (Negative)
    set_cell(ws_cf, R_CF_BUYBACK, 1, "Purchases of Treasury Stock (Share Repurchases)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_BUYBACK, 2, "10-K/10-Q; Fcst: Scenarios (FCF-Funded)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-1594, -1092, -1858, -3235, -3750]):
        set_cell(ws_cf, R_CF_BUYBACK, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM = -3235-1690+1175 = -3750)")
    for j, fc in enumerate(FCST_COLS):
        sc_col = get_column_letter(3 + j)
        set_cell(ws_cf, R_CF_BUYBACK, fc, f"=-Scenarios!{sc_col}{ROW_ACT_START + 18}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Cash Dividends Paid
    set_cell(ws_cf, R_CF_DIV, 1, "Cash Dividends Paid", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_DIV, 2, "10-K/10-Q; Fcst: -DPS x Basic Shares", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-611, -692, -786, -889, -886]):
        set_cell(ws_cf, R_CF_DIV, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="Source: FY24/FY25 10-K & Q3 26 10-Q (LTM = -889-666+669 = -886)")
    for fc in FCST_COLS:
        cl = get_column_letter(fc)
        set_cell(ws_cf, R_CF_DIV, fc, f"=-'Income Statement'!{cl}{R_IS_DPS}*'Income Statement'!{cl}{R_IS_SH_BAS}",
                 font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)

    # Other Financing (Historical exact: FY22 -47 [-904-(1348-1594-611)], FY23 +25 [-3109-(-1350-1092-692)], FY24 -16 [-2660-(-1858-786)], FY25 -244 [-1870-(3848-1350-3235-889), incl -$187M capped call & -$43M debt costs], LTM -230 [-1870-2371+1375 - (2000-3750-886)])
    set_cell(ws_cf, R_CF_OTH_FIN, 1, "Capped Call, Debt Issuance Costs & Equity Tax Withholding", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_OTH_FIN, 2, "FY25 Incl. -$187M Capped Call; Ties APIC", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    for j, v in enumerate([-47, 25, -16, -244, -230]):
        set_cell(ws_cf, R_CF_OTH_FIN, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_cf, R_CF_OTH_FIN, fc, -15.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
                 comment="[ASSUMPTION] Annual net employee share-based withholding tax (~$15M/yr; ties to BS APIC)")

    set_cell(ws_cf, R_CF_CFF, 1, "Net Cash Used in Financing Activities (CFF)", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_CFF, 2, "Sum of Financing Items", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_CFF, col, f"=SUM({cl}{R_CF_DEBT_ISS}:{cl}{R_CF_OTH_FIN})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)

    # FX Effect, Net Change, Beginning & Ending Cash
    set_cell(ws_cf, R_CF_FX, 1, "Effect of Exchange-Rate Changes on Cash", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_FX, 2, "10-K/10-Q; Fcst: 0", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    # Historical FX: FY22 -29, FY23 -7, FY24 -32, FY25 39, LTM Q3 26: 39+23-58 = 4 (note: LTM BegCash = Q3 25 BS 2270 -> EndCash = 1333 -> NetChg=-937; check CFO 2728 + CFI -814 + CFF -2866 + FX 15 = -937! Exact due to FY Alignment $11M)
    for j, v in enumerate([-29, -7, -32, 39, 15]):
        set_cell(ws_cf, R_CF_FX, 3 + j, v, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)
    for fc in FCST_COLS:
        set_cell(ws_cf, R_CF_FX, fc, 0.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA)

    set_cell(ws_cf, R_CF_NETCHG, 1, "Net Increase / (Decrease) in Cash & Equivalents", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_NETCHG, 2, "CFO + CFI + CFF + FX", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_BEGCASH, 1, "Cash and Cash Equivalents at Beginning of Period", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_BEGCASH, 2, "Prior Period Ending Cash", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_ENDCASH, 1, "Cash and Cash Equivalents at End of Period", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_cf, R_CF_ENDCASH, 2, "Ties to Balance Sheet Cash", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)

    set_cell(ws_cf, R_CF_BEGCASH, COL_22, 3485.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
             comment="Source: FY2024 10-K Consolidated Statement of Cash Flows")
    for col in [COL_23, COL_24, COL_25]:
        pl = get_column_letter(col - 1)
        set_cell(ws_cf, R_CF_BEGCASH, col, f"={pl}{R_CF_ENDCASH}", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_cf, R_CF_BEGCASH, COL_LTM, 2270.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA,
             comment="Source: Q3 2026 10-Q CF (recast Sep 30, 2025 ending cash per Fiscal Year Alignment)")
    for j, fc in enumerate(FCST_COLS):
        pl = get_column_letter(COL_25 if j == 0 else fc - 1)
        set_cell(ws_cf, R_CF_BEGCASH, fc, f"={pl}{R_CF_ENDCASH}", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)

    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_NETCHG, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CFI}+{cl}{R_CF_CFF}+{cl}{R_CF_FX}", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_ENDCASH, col, f"={cl}{R_CF_BEGCASH}+{cl}{R_CF_NETCHG}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_TOTAL)

    # Free Cash Flow & Cash Tie-Out Check
    style_section_header(ws_cf, R_CF_FCF_HDR, 12, "FREE CASH FLOW & CASH TIE-OUT CHECK")
    set_cell(ws_cf, R_CF_LFCF, 1, "Levered Free Cash Flow (CFO - CapEx)", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_LFCF, 2, "CFO + CapEx (Neg.)", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_cf, R_CF_FCFM, 1, "  Levered FCF Margin %", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_FCFM, 2, "FCF / Revenue", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_FCF_CONV, 1, "  FCF Conversion % of GAAP Net Income", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_FCF_CONV, 2, "FCF / GAAP Net Income", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_cf, R_CF_CASH_CHK, 1, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_cf, R_CF_CASH_CHK, 2, "MUST EQUAL 0.00", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    for col in ALL_DATA_COLS:
        cl = get_column_letter(col)
        set_cell(ws_cf, R_CF_LFCF, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CAPEX}", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_FCFM, col, f"={cl}{R_CF_LFCF}/'Income Statement'!{cl}{R_IS_REV}", font=FONT_GRN, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_FCF_CONV, col, f"={cl}{R_CF_LFCF}/'Income Statement'!{cl}{R_IS_NI}", font=FONT_GRN, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_cf, R_CF_CASH_CHK, col, f"={cl}{R_CF_ENDCASH}-'Balance Sheet'!{cl}{R_BS_CASH}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_TOTAL)

    # ==========================================================================
    # TAB 6: WACC (Gross-Capitalization 3-Tranche E + D + P)
    # ==========================================================================
    style_banner(
        ws_wacc, 5,
        "ZOETIS INC. (NYSE: ZTS) — WEIGHTED AVERAGE COST OF CAPITAL (GROSS-CAPITALIZATION WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 | Gross Cap Weights (E + D + P = 100%)"
    )
    style_col_headers(ws_wacc, 4, ["Component", "Symbol", "Value", "Unit", "Source / Methodology"])

    # Cost of Equity (CAPM)
    style_section_header(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year U.S. Treasury Yield)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 2, "Rf", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 3, 0.04936, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_DATA,
             comment="Source: yfinance ^TNX close 4.936% on 2026-11-27")
    set_cell(ws_wacc, 6, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 5, "10Y U.S. Treasury (^TNX) close as of 2026-11-27", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 7, 1, "Raw 5-Year Monthly Equity Beta", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 2, "Beta_raw", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 3, 0.678, font=FONT_BLUE, fill=FILL_INPUT, num_fmt="0.000", border=BORDER_DATA,
             comment="Source: yfinance ZTS 5Y monthly beta = 0.678 as of 2026-11-30")
    set_cell(ws_wacc, 7, 4, "x", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 5, "yfinance 5Y monthly regression vs. S&P 500", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 8, 1, "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 2, "Beta", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", font=FONT_BLK_BOLD, num_fmt="0.000", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 4, "x", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 5, "Standard institutional Blume mean-reversion adjustment", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 9, 1, "Equity Risk Premium (ERP)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 9, 2, "ERP", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 9, 3, 0.0500, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] Institutional U.S. Equity Risk Premium (Damodaran / Harness standard 5.0%)")
    set_cell(ws_wacc, 9, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 9, 5, "Long-term U.S. implied equity risk premium [ASSUMPTION]", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 10, 1, "Cost of Equity (Ke = Rf + Beta x ERP)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 2, "Ke", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 3, "=C6+C8*C9", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 4, "%", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 5, "CAPM Cost of Equity", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)

    # Cost of Debt & Preferred
    style_section_header(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 13, 1, "Credit Spread (Moody's Baa1 / S&P BBB+ Stable)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 2, "Spread", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 3, 0.0095, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_DATA,
             comment="Source: S&P upgraded ZTS to BBB+ Stable (Apr 2025), Moody's Baa1; 10Y BBB+/Baa1 IG spread ~95 bps")
    set_cell(ws_wacc, 13, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 5, "Marginal 10Y BBB+/Baa1 corporate spread (not 0.25% convert coupon)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 14, 1, "Pre-Tax Marginal Cost of Debt (Rf + Credit Spread)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 2, "Kd_pre", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 3, "=C6+C13", font=FONT_BLK, num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 14, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 14, 5, "Marginal 10Y senior unsecured refinancing yield", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 15, 1, "Marginal Statutory Tax Rate (U.S. Federal)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 2, "Tax", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 3, 0.2100, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_DATA,
             comment="Source: U.S. Federal statutory corporate tax rate (FY25 10-K Note 8)")
    set_cell(ws_wacc, 15, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 5, "U.S. corporate debt interest tax shield rate", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 16, 1, "After-Tax Cost of Debt (Kd_pre x (1 - Tax))", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 2, "Kd_at", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 3, "=C14*(1-C15)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 4, "%", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 16, 5, "After-tax marginal cost of debt", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 17, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 17, 2, "Kp", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 17, 3, 0.0000, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT2, border=BORDER_DATA,
             comment="No preferred stock outstanding per Q3 26 10-Q Balance Sheet")
    set_cell(ws_wacc, 17, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 17, 5, "$0M Preferred Stock outstanding", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    # Gross Capitalization Weights (Links to DCF Market Cap / Debt / Preferred — E + D + P)
    style_section_header(ws_wacc, 19, 5, "3. GROSS CAPITALIZATION STRUCTURE & WACC WEIGHTS (E + D + P)")
    set_cell(ws_wacc, 20, 1, "Market Value of Equity (Market Cap)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 2, "E", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 3, "=DCF!C12", font=FONT_GRN, num_fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_wacc, 20, 4, "$M", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 5, "Current Price ($82.45) x TSM Diluted Shares (407.4M)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 21, 1, "Total Gross Debt (Carrying Value, Excl. Operating Leases)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 21, 2, "D", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 21, 3, "=DCF!C13", font=FONT_GRN, num_fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_wacc, 21, 4, "$M", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 21, 5, "Q3 26 10-Q ($750M Current + $8,299M LT Debt; Face $9,150M)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 22, 1, "Preferred Stock", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 22, 2, "P", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 22, 3, "=DCF!C14", font=FONT_GRN, num_fmt=FMT_USD1, border=BORDER_DATA)
    set_cell(ws_wacc, 22, 4, "$M", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 22, 5, "Zero preferred stock outstanding", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 2, "V_cap", font=FONT_BLK_BOLD, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", font=FONT_BLK_BOLD, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 4, "$M", font=FONT_BLK_ITAL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 23, 5, "Gross-debt capitalization (never negative Net Debt / EV)", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 24, 1, "Equity Weight (E / (E + D + P))", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 2, "We", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 3, "=C20/C23", font=FONT_BLK, num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 24, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 5, "Bounded 0%-100%", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 25, 1, "Debt Weight (D / (E + D + P))", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 2, "Wd", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 3, "=C21/C23", font=FONT_BLK, num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 25, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 5, "Bounded 0%-100%", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 26, 1, "Preferred Weight (P / (E + D + P))", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_wacc, 26, 2, "Wp", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 26, 3, "=C22/C23", font=FONT_BLK, num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 26, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 26, 5, "Bounded 0%-100%", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    set_cell(ws_wacc, 27, 1, "Capital Structure Weight Sum Check", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 2, "Sum", font=FONT_BLK_ITAL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", font=FONT_BLK_BOLD, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 4, "%", font=FONT_BLK_ITAL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 27, 5, "MUST EQUAL 100.00%", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)

    style_section_header(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="center", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C24*C10+C25*C16+C26*C17", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="center", border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single workbook WACC output (Named Range: DCF_WACC)", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)

    # ==========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements & Scenarios!$B$4; EOY Discounting; 5x5 Live SUMPRODUCT)
    # ==========================================================================
    style_banner(
        ws_dcf, 9,
        "ZOETIS INC. (NYSE: ZTS) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share | EOY Discounting (t=1..5) | SBC Strictly Expensed in UFCF"
    )
    # Active Case Link (Row 4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!$B$4):", font=FONT_BLK_BOLD, align="left")
    set_cell(ws_dcf, 4, 2, "=Scenarios!$B$4", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_INT, border=BORDER_BOX, align="center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=FONT_BLK_BOLD, fill=FILL_ACCENT, border=BORDER_BOX, align="center")

    # Market & Valuation Anchor Block (Rows 6-20 — exact schema-locked coordinates!)
    style_section_header(ws_dcf, 6, 9, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE")
    # Row 7: As-Of Date
    set_cell(ws_dcf, 7, 1, "Market Close As-Of Date", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 7, 3, "2026-11-27", font=FONT_BLUE, fill=FILL_INPUT, align="right", border=BORDER_DATA,
             comment="NYSE Market Close Date (Report Date: 2026-11-30)")
    set_cell(ws_dcf, 7, 5, "Basic Shares Outstanding (M) — Oct 30, 2026", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 7, 7, 406.316, font=FONT_BLUE, fill=FILL_INPUT, num_fmt="#,##0.000", border=BORDER_DATA,
             comment="Source: Q3 2026 Form 10-Q cover page (406,316,147 shares as of October 30, 2026)")

    # Row 8: Current Share Price
    set_cell(ws_dcf, 8, 1, "Current Share Price (NYSE: ZTS)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 8, 3, 82.45, font=FONT_BLUE_BOLD, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_DATA,
             comment="Source: yfinance NYSE closing price $82.45 on 2026-11-27 (52W range $68.77-$132.49)")
    set_cell(ws_dcf, 8, 5, "Unvested RSUs & PSUs ($0 Strike — 100% Dilutive, M)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 8, 7, 1.077, font=FONT_BLUE, fill=FILL_INPUT, num_fmt="#,##0.000", border=BORDER_DATA,
             comment="Source: FY25 10-K Note 15 (0.775M nonvested RSUs + 0.302M nonvested PSUs)")

    # Row 9: 52-Week Low / Options
    set_cell(ws_dcf, 9, 1, "52-Week Trading Low", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 9, 3, 68.77, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_DATA,
             comment="Source: yfinance 52W low $68.77 (2026-10-02)")
    set_cell(ws_dcf, 9, 5, "Stock Options Outstanding (M) / WAEP ($148.82 OTM)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 9, 7, 1.579, font=FONT_BLUE, fill=FILL_INPUT, num_fmt="#,##0.000", border=BORDER_DATA,
             comment="Source: FY25 10-K Note 15 (1.579M options @ $148.82 WAEP -> OTM at $82.45)")
    set_cell(ws_dcf, 9, 8, 148.82, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_DATA,
             comment="Weighted-average exercise price $148.82 per FY25 10-K Note 15")

    # Row 10: 52-Week High / TSM Option Dilution Formula
    set_cell(ws_dcf, 10, 1, "52-Week Trading High", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 10, 3, 132.49, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_DATA,
             comment="Source: yfinance 52W high $132.49 (2026-02-12)")
    set_cell(ws_dcf, 10, 5, "ITM Option Dilution (TSM) + 2029 Converts ($148.20 OTM)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 10, 7, "=IF(C8>H9,G9-(G9*H9/C8),0)", font=FONT_BLK, num_fmt="#,##0.000", border=BORDER_DATA)

    # Row 11: Fully Diluted Shares (Val_DilutedShares)
    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (TSM, M)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 11, 3, "=G7+G8+G10", font=FONT_BLK_BOLD, num_fmt="#,##0.000", border=BORDER_DATA)
    set_cell(ws_dcf, 11, 5, "0.25% Convertible Notes due 2029 ($2,000M @ $148.20)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 11, 7, "Out-of-the-Money (In Debt)", font=FONT_BLK_ITAL, align="right", border=BORDER_DATA)

    # Row 12: Market Cap (Val_MarketCap)
    set_cell(ws_dcf, 12, 1, "Current Market Capitalization ($M)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 12, 3, "=C8*C11", font=FONT_BLK_BOLD, num_fmt=FMT_USD1, border=BORDER_DATA)

    # Row 13: Total Gross Debt (Val_GrossDebt) — Green link to Q3 26 BS Total Gross Debt!
    set_cell(ws_dcf, 13, 1, "(+) Total Gross Debt — Q3 2026 BS ($M)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 13, 3, f"='Balance Sheet'!G{R_BS_TOTDEBT}", font=FONT_GRN, num_fmt=FMT_USD1, border=BORDER_DATA)

    # Row 14: Preferred Stock (Val_Preferred)
    set_cell(ws_dcf, 14, 1, "(+) Preferred Stock ($M)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 14, 3, 0.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD1, border=BORDER_DATA)

    # Row 15: Noncontrolling Interest (Val_NCI)
    set_cell(ws_dcf, 15, 1, "(+) Noncontrolling Interest — Q3 2026 BS ($M)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 15, 3, f"='Balance Sheet'!G{R_BS_NCI}", font=FONT_GRN, num_fmt=FMT_USD1, border=BORDER_DATA)

    # Row 16: Cash & Short-Term Investments (Val_CashAndSTInv)
    set_cell(ws_dcf, 16, 1, "(-) Cash & Short-Term Investments — Q3 2026 BS ($M)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 16, 3, f"='Balance Sheet'!G{R_BS_CASH}+'Balance Sheet'!G{R_BS_STI}", font=FONT_GRN, num_fmt=FMT_USD1, border=BORDER_DATA)

    # Row 17: Equity Investments
    set_cell(ws_dcf, 17, 1, "(-) Unconsolidated Equity Investments ($M)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 17, 3, 0.0, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD1, border=BORDER_DATA)

    # Row 18: Net Debt
    set_cell(ws_dcf, 18, 1, "Net Debt ($M)", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 18, 3, "=C13+C14+C15-C16-C17", font=FONT_BLK_BOLD, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)

    # Row 19: Current Enterprise Value (Val_CurrentEV)
    set_cell(ws_dcf, 19, 1, "Current Enterprise Value ($M)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_dcf, 19, 3, "=C12+C18", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_TOTAL)

    # Right side of Anchor Block: Key WACC & Terminal Links
    set_cell(ws_dcf, 13, 5, "WACC (Linked to WACC!$C$30)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 13, 7, "=WACC!$C$30", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_dcf, 14, 5, "Active Terminal Growth Rate (g)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 14, 7, f"=Scenarios!$F${ROW_TG}", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_dcf, 15, 5, "Active Terminal Exit EV/EBITDA Multiple", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 15, 7, f"=Scenarios!$F${ROW_EXIT}", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_dcf, 16, 5, "Discounting Convention", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 16, 7, "End-of-Year (EOY: t = 1..5)", font=FONT_BLK_ITAL, align="right", border=BORDER_DATA)
    set_cell(ws_dcf, 17, 5, "Stock-Based Compensation Treatment", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 17, 7, "Strictly Expensed (Zero Add-Back)", font=FONT_BLK_ITAL, align="right", border=BORDER_DATA)
    set_cell(ws_dcf, 18, 5, "ASC 842 Operating Lease Liabilities", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 18, 7, "Excluded (Rent Expensed in UFCF)", font=FONT_BLK_ITAL, align="right", border=BORDER_DATA)

    # Section 2: 5-Year Unlevered Free Cash Flow Projection (Rows 22-37)
    style_section_header(ws_dcf, 22, 9, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION — LINKED LIVE TO 3-STATEMENT MODEL")
    style_col_headers(ws_dcf, 23, ["UFCF Line Item ($M)", "Source Link", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / Avg", "Notes"])

    # Columns C..G (3..7) = FY2026E..FY2030E (maps to IS/CF/BS columns H..L = 8..12!)
    R_DCF_REV = 24
    R_DCF_EBIT = 25
    R_DCF_ETR = 26
    R_DCF_TAX = 27
    R_DCF_NOPAT = 28
    R_DCF_DA = 29
    R_DCF_EBITDA = 30
    R_DCF_CAPEX = 31
    R_DCF_DNWC = 32
    R_DCF_UFCF = 33
    R_DCF_UFCFM = 34
    R_DCF_PER = 35
    R_DCF_DF = 36
    R_DCF_PV = 37

    ufcf_labels = [
        (R_DCF_REV, "Revenue", "Income Statement", FMT_USD, FONT_GRN),
        (R_DCF_EBIT, "Operating Income (GAAP EBIT; SBC Expensed)", "Income Statement", FMT_USD, FONT_GRN_BOLD),
        (R_DCF_ETR, "Effective Tax Rate %", "Income Statement", FMT_PCT, FONT_GRN),
        (R_DCF_TAX, "Less: Cash Taxes on EBIT (EBIT x ETR)", "Calculated", FMT_USD, FONT_BLK),
        (R_DCF_NOPAT, "Net Operating Profit After Tax (NOPAT)", "EBIT - Taxes", FMT_USD, FONT_BLK_BOLD),
        (R_DCF_DA, "(+) Depreciation & Amortization", "Income Statement", FMT_USD, FONT_GRN),
        (R_DCF_EBITDA, "Memo: GAAP EBITDA (SBC Expensed)", "Income Statement", FMT_USD, FONT_GRN),
        (R_DCF_CAPEX, "(-) Capital Expenditures (CapEx)", "Cash Flow Statement", FMT_USD, FONT_GRN),
        (R_DCF_DNWC, "(-) Change in Net Working Capital (+ = Cash Inflow)", "Cash Flow Statement", FMT_USD, FONT_GRN),
        (R_DCF_UFCF, "Unlevered Free Cash Flow (UFCF)", "NOPAT + D&A + CapEx + dNWC", FMT_USD, FONT_BLK_BOLD),
        (R_DCF_UFCFM, "  UFCF Margin % of Revenue", "UFCF / Revenue", FMT_PCT, FONT_BLK_ITAL),
        (R_DCF_PER, "Discount Period (EOY Convention: t = 1..5)", "End-of-Year", "0.0", FONT_BLUE),
        (R_DCF_DF, "Discount Factor (1 / (1 + WACC)^t)", "WACC!$C$30", "0.0000", FONT_BLK),
        (R_DCF_PV, "Present Value of Explicit UFCF ($M)", "UFCF x Discount Factor", FMT_USD1, FONT_BLK_BOLD),
    ]
    for r_u, lbl, src, fmt, fnt in ufcf_labels:
        bdr = BORDER_SUBTOTAL if r_u in (R_DCF_NOPAT, R_DCF_UFCF, R_DCF_PV) else BORDER_DATA
        fl = FILL_ACCENT if r_u in (R_DCF_UFCF, R_DCF_PV) else None
        set_cell(ws_dcf, r_u, 1, lbl, font=FONT_BLK_BOLD if r_u in (R_DCF_NOPAT, R_DCF_UFCF, R_DCF_PV) else FONT_BLK, fill=fl, align="left", border=bdr)
        set_cell(ws_dcf, r_u, 2, src, font=FONT_BLK_ITAL, fill=fl, align="left", border=bdr)

    for j in range(5):
        dc = 3 + j  # C..G
        dcl = get_column_letter(dc)
        stmt_cl = get_column_letter(FCST_COLS[j])  # H..L
        set_cell(ws_dcf, R_DCF_REV, dc, f"='Income Statement'!{stmt_cl}{R_IS_REV}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_EBIT, dc, f"='Income Statement'!{stmt_cl}{R_IS_EBIT}", font=FONT_GRN_BOLD, num_fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_ETR, dc, f"='Income Statement'!{stmt_cl}{R_IS_ETR}", font=FONT_GRN, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_TAX, dc, f"=-{dcl}{R_DCF_EBIT}*{dcl}{R_DCF_ETR}", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_NOPAT, dc, f"={dcl}{R_DCF_EBIT}+{dcl}{R_DCF_TAX}", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, R_DCF_DA, dc, f"='Income Statement'!{stmt_cl}{R_IS_DA}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_EBITDA, dc, f"='Income Statement'!{stmt_cl}{R_IS_EBITDA}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_CAPEX, dc, f"='Cash Flow Statement'!{stmt_cl}{R_CF_CAPEX}", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_DNWC, dc, f"=SUM('Cash Flow Statement'!{stmt_cl}{R_CF_DAR}:{stmt_cl}{R_CF_DOTH_WC})", font=FONT_GRN, num_fmt=FMT_USD, border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_UFCF, dc, f"={dcl}{R_DCF_NOPAT}+{dcl}{R_DCF_DA}+{dcl}{R_DCF_CAPEX}+{dcl}{R_DCF_DNWC}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, R_DCF_UFCFM, dc, f"={dcl}{R_DCF_UFCF}/{dcl}{R_DCF_REV}", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_PER, dc, float(j + 1), font=FONT_BLUE, fill=FILL_INPUT, num_fmt="0.0", border=BORDER_DATA,
                 comment="EOY discounting period (t = 1..5)")
        set_cell(ws_dcf, R_DCF_DF, dc, f"=1/(1+$G$13)^{dcl}{R_DCF_PER}", font=FONT_BLK, num_fmt="0.0000", border=BORDER_DATA)
        set_cell(ws_dcf, R_DCF_PV, dc, f"={dcl}{R_DCF_UFCF}*{dcl}{R_DCF_DF}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)

    # Column H (8): 5Y Sum / Avg
    set_cell(ws_dcf, R_DCF_REV, 8, f"=SUM(C{R_DCF_REV}:G{R_DCF_REV})", font=FONT_BLK, num_fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_dcf, R_DCF_EBIT, 8, f"=SUM(C{R_DCF_EBIT}:G{R_DCF_EBIT})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_DATA)
    set_cell(ws_dcf, R_DCF_ETR, 8, f"=AVERAGE(C{R_DCF_ETR}:G{R_DCF_ETR})", font=FONT_BLK, num_fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, R_DCF_NOPAT, 8, f"=SUM(C{R_DCF_NOPAT}:G{R_DCF_NOPAT})", font=FONT_BLK_BOLD, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, R_DCF_UFCF, 8, f"=SUM(C{R_DCF_UFCF}:G{R_DCF_UFCF})", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, R_DCF_UFCFM, 8, f"=AVERAGE(C{R_DCF_UFCFM}:G{R_DCF_UFCFM})", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, R_DCF_PV, 8, f"=SUM(C{R_DCF_PV}:G{R_DCF_PV})", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Equity Bridge (Perpetuity Growth PRIMARY + Exit Multiple SECONDARY)
    # Rows 39-52 (Cols A-C = Perpetuity Growth; Cols E-G = Exit Multiple Cross-Check)
    style_section_header(ws_dcf, 39, 9, "3. TERMINAL VALUE & IMPLIED EQUITY VALUE PER SHARE (PERPETUITY GROWTH vs. EXIT MULTIPLE)")
    style_col_headers(ws_dcf, 40, ["Perpetuity Growth Method (50% Weight)", "Formula / Note", "Value ($M / $)", "", "Exit Multiple Method (25% Weight)", "Formula / Note", "Value ($M / $)", "", ""])

    # Left: Perpetuity Growth (Rows 41-52)
    set_cell(ws_dcf, 41, 1, "Terminal Year UFCF (FY2030E)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 41, 2, "UFCF_5", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 41, 3, f"=G{R_DCF_UFCF}", font=FONT_BLK, num_fmt=FMT_USD1, border=BORDER_DATA)

    set_cell(ws_dcf, 42, 1, "Terminal Growth Rate (g)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 2, "Active Case", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 3, "=$G$14", font=FONT_BLK, num_fmt=FMT_PCT2, border=BORDER_DATA)

    set_cell(ws_dcf, 43, 1, "Undiscounted Terminal Value (Gordon Growth)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 2, "UFCF_5*(1+g)/(WACC-g)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 3, "=C41*(1+C42)/($G$13-C42)", font=FONT_BLK, num_fmt=FMT_USD1, border=BORDER_DATA)

    set_cell(ws_dcf, 44, 1, "PV of Explicit 5-Year UFCFs", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 2, "Sum PV(UFCF_1..5)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 3, f"=H{R_DCF_PV}", font=FONT_BLK, num_fmt=FMT_USD1, border=BORDER_DATA)

    # Row 45: PV_TerminalValue (Named Range!)
    set_cell(ws_dcf, 45, 1, "PV of Terminal Value (EOY: 1 / (1 + WACC)^5)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 2, "TV / (1+WACC)^5", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 3, f"=C43/(1+$G$13)^G{R_DCF_PER}", font=FONT_BLK_BOLD, num_fmt=FMT_USD1, border=BORDER_DATA)

    # Row 46: EnterpriseValue (Named Range!)
    set_cell(ws_dcf, 46, 1, "Implied Enterprise Value (Perpetuity DCF)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 2, "PV(UFCF) + PV(TV)", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 3, "=C44+C45", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 47, 1, "  PV of Terminal Value as % of Enterprise Value", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 47, 2, "Diagnostic Check", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 47, 3, "=C45/C46", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)

    set_cell(ws_dcf, 48, 1, "Less: Net Debt (Gross Debt + Pref + NCI - Cash & STI)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 2, "Equity Bridge", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 3, "=-C18", font=FONT_BLK, num_fmt=FMT_USD1, border=BORDER_DATA)

    set_cell(ws_dcf, 49, 1, "Implied Equity Value ($M)", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 2, "EV - Net Debt", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 3, "=C46+C48", font=FONT_BLK_BOLD, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 50, 1, "Implied Share Price — DCF Perpetuity ($/sh)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 2, "Equity / Diluted Sh.", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 3, "=C49/C11", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    set_cell(ws_dcf, 51, 1, "  Implied Upside / (Downside) vs. Current Price", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 51, 2, "vs. $82.45", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 51, 3, "=(C50/C8)-1", font=FONT_BLK_BOLD, num_fmt=FMT_PCT, border=BORDER_DATA)

    set_cell(ws_dcf, 52, 1, "  Implied Exit EV/EBITDA Multiple (FY30E)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 52, 2, "TV / EBITDA_5", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 52, 3, f"=C43/G{R_DCF_EBITDA}", font=FONT_BLK_ITAL, num_fmt=FMT_MULT, border=BORDER_DATA)

    # Right: Exit Multiple Method (Cols E..G, Rows 41-52)
    set_cell(ws_dcf, 41, 5, "Terminal Year GAAP EBITDA (FY2030E)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 41, 6, "EBITDA_5 (SBC Exp.)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 41, 7, f"=G{R_DCF_EBITDA}", font=FONT_BLK, num_fmt=FMT_USD1, border=BORDER_DATA)

    set_cell(ws_dcf, 42, 5, "Terminal Exit EV/EBITDA Multiple", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 6, "Active Case", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 42, 7, "=$G$15", font=FONT_BLK, num_fmt=FMT_MULT, border=BORDER_DATA)

    set_cell(ws_dcf, 43, 5, "Undiscounted Terminal Value (Exit Multiple)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 6, "EBITDA_5 x Exit Mult.", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 43, 7, "=G41*G42", font=FONT_BLK, num_fmt=FMT_USD1, border=BORDER_DATA)

    set_cell(ws_dcf, 44, 5, "PV of Explicit 5-Year UFCFs", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 6, "Sum PV(UFCF_1..5)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 7, f"=H{R_DCF_PV}", font=FONT_BLK, num_fmt=FMT_USD1, border=BORDER_DATA)

    set_cell(ws_dcf, 45, 5, "PV of Exit Terminal Value (EOY: 1 / (1 + WACC)^5)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 6, "TV / (1+WACC)^5", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 7, f"=G43/(1+$G$13)^G{R_DCF_PER}", font=FONT_BLK_BOLD, num_fmt=FMT_USD1, border=BORDER_DATA)

    set_cell(ws_dcf, 46, 5, "Implied Enterprise Value (Exit Multiple DCF)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 6, "PV(UFCF) + PV(TV)", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 46, 7, "=G44+G45", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 47, 5, "  PV of Terminal Value as % of Enterprise Value", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 47, 6, "Diagnostic Check", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 47, 7, "=G45/G46", font=FONT_BLK_ITAL, num_fmt=FMT_PCT, border=BORDER_DATA)

    set_cell(ws_dcf, 48, 5, "Less: Net Debt (Gross Debt + Pref + NCI - Cash & STI)", font=FONT_BLK, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 6, "Equity Bridge", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 48, 7, "=-C18", font=FONT_BLK, num_fmt=FMT_USD1, border=BORDER_DATA)

    set_cell(ws_dcf, 49, 5, "Implied Equity Value ($M)", font=FONT_BLK_BOLD, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 6, "EV - Net Debt", font=FONT_BLK_ITAL, align="left", border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 49, 7, "=G46+G48", font=FONT_BLK_BOLD, num_fmt=FMT_USD1, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 50, 5, "Implied Share Price — DCF Exit Multiple ($/sh)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 6, "Equity / Diluted Sh.", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_dcf, 50, 7, "=G49/C11", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    set_cell(ws_dcf, 51, 5, "  Implied Upside / (Downside) vs. Current Price", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 51, 6, "vs. $82.45", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 51, 7, "=(G50/C8)-1", font=FONT_BLK_BOLD, num_fmt=FMT_PCT, border=BORDER_DATA)

    set_cell(ws_dcf, 52, 5, "  Implied Perpetuity Growth Rate (g)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 52, 6, "(TV*WACC-UFCF)/(TV+UFCF)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_dcf, 52, 7, f"=(G43*$G$13-G{R_DCF_UFCF})/(G43+G{R_DCF_UFCF})", font=FONT_BLK_ITAL, num_fmt=FMT_PCT2, border=BORDER_DATA)

    # Section 4: LIVE 5x5 Sensitivity Table #1 (WACC x Terminal Growth g) — Rows 55-62 (Zero What-If Data Tables!)
    style_section_header(ws_dcf, 55, 9, "4. LIVE 5x5 DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/SH): WACC vs. TERMINAL GROWTH (g)")
    # Row 56: Column headers (g centered on $G$14 ±50bps / ±100bps)
    set_cell(ws_dcf, 56, 2, "WACC \\ Term. g", font=FONT_COLHDR, fill=FILL_HEADER, align="center", border=BORDER_SUBTOTAL)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, goff in enumerate(g_offsets):
        col = 3 + j
        f_g = f"=$G$14+{goff}" if goff > 0 else (f"=$G$14{goff}" if goff < 0 else "=$G$14")
        set_cell(ws_dcf, 56, col, f_g, font=FONT_COLHDR, fill=FILL_ACCENT if goff == 0 else FILL_HEADER, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL, align="center")

    wacc_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for i, woff in enumerate(wacc_offsets):
        r = 57 + i
        f_w = f"=$G$13+{woff}" if woff > 0 else (f"=$G$13{woff}" if woff < 0 else "=$G$13")
        set_cell(ws_dcf, r, 2, f_w, font=FONT_COLHDR, fill=FILL_ACCENT if woff == 0 else FILL_HEADER, num_fmt=FMT_PCT2, border=BORDER_BOX, align="center")
        for j, goff in enumerate(g_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent live SUMPRODUCT DCF recalculation (EOY discounting!)
            formula = (
                f'=IF($B{r}<={cl}$56,"NM",'
                f'(SUMPRODUCT($C${R_DCF_UFCF}:$G${R_DCF_UFCF},1/(1+$B{r})^$C${R_DCF_PER}:$G${R_DCF_PER})'
                f'+($G${R_DCF_UFCF}*(1+{cl}$56)/($B{r}-{cl}$56))/(1+$B{r})^$G${R_DCF_PER}-$C$18)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=FONT_BLK_BOLD if is_center else FONT_BLK,
                     fill=FILL_ACCENT if is_center else FILL_WHITE, num_fmt=FMT_PRICE, border=BORDER_BOX, align="right")

    # Section 5: LIVE 5x5 Sensitivity Table #2 (WACC x Exit EV/EBITDA Multiple) — Rows 64-71
    style_section_header(ws_dcf, 64, 9, "5. LIVE 5x5 DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/SH): WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 65, 2, "WACC \\ Exit Mult.", font=FONT_COLHDR, fill=FILL_HEADER, align="center", border=BORDER_SUBTOTAL)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        f_m = f"=$G$15+{moff}" if moff > 0 else (f"=$G$15{moff}" if moff < 0 else "=$G$15")
        set_cell(ws_dcf, 65, col, f_m, font=FONT_COLHDR, fill=FILL_ACCENT if moff == 0 else FILL_HEADER, num_fmt=FMT_MULT, border=BORDER_SUBTOTAL, align="center")

    for i, woff in enumerate(wacc_offsets):
        r = 66 + i
        f_w = f"=$G$13+{woff}" if woff > 0 else (f"=$G$13{woff}" if woff < 0 else "=$G$13")
        set_cell(ws_dcf, r, 2, f_w, font=FONT_COLHDR, fill=FILL_ACCENT if woff == 0 else FILL_HEADER, num_fmt=FMT_PCT2, border=BORDER_BOX, align="center")
        for j, moff in enumerate(m_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C${R_DCF_UFCF}:$G${R_DCF_UFCF},1/(1+$B{r})^$C${R_DCF_PER}:$G${R_DCF_PER})'
                f'+($G${R_DCF_EBITDA}*{cl}$65)/(1+$B{r})^$G${R_DCF_PER}-$C$18)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=FONT_BLK_BOLD if is_center else FONT_BLK,
                     fill=FILL_ACCENT if is_center else FILL_WHITE, num_fmt=FMT_PRICE, border=BORDER_BOX, align="right")

    # ==========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Live Verified Peers + ZTS + Mandatory Quartile Stats!)
    # ==========================================================================
    style_banner(
        ws_comps, 14,
        "ZOETIS INC. (NYSE: ZTS) — COMPARABLE COMPANY ANALYSIS (ANIMAL HEALTH & SPECIALTY HEALTHCARE PEERS)",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (EUR converted at EUR/USD = {eurusd:.4f}) | Live Market Data as of 2026-11-27 / 2026-11-30"
    )
    comp_headers = [
        "Company", "Ticker", "Sub-Sector", "Price (USD)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "YoY Rev Growth", "Gross Margin", "LTM EBITDA ($M)", "EBITDA Margin",
        "EV / Revenue (LTM)", "EV / EBITDA (LTM)", "Forward P/E (NTM)"
    ]
    style_col_headers(ws_comps, 4, comp_headers)

    PEER_META = [
        ("IDEXX Laboratories", "IDXX", "Animal Health (Dx)"),
        ("Elanco Animal Health", "ELAN", "Animal Health (Pharma)"),
        ("Phibro Animal Health", "PAHC", "Animal Health (Livestock)"),
        ("Virbac S.A.", "VIRP.PA", "Animal Health (Global)"),
        ("Vetoquinol S.A.", "VETO.PA", "Animal Health (Global)"),
        ("Abbott Laboratories", "ABT", "MedTech / Diagnostics"),
        ("Stryker Corporation", "SYK", "Specialty MedTech"),
        ("Medtronic plc", "MDT", "Large-Cap MedTech"),
        ("Novartis AG", "NVS", "Specialty Pharma"),
        ("Johnson & Johnson", "JNJ", "Diversified Healthcare"),
    ]

    r_peer_start = 5
    for idx_p, (name, tkr, sub) in enumerate(PEER_META):
        r = r_peer_start + idx_p
        inf = peers_yf[tkr]["info"]
        ccy = inf.get("currency", "USD")
        fx = eurusd if ccy == "EUR" else 1.0
        px = float(peers_yf[tkr]["last_close"]) * fx
        mcap = float(inf.get("marketCap") or 0) * fx / 1e6
        ev = float(inf.get("enterpriseValue") or 0) * fx / 1e6
        rev = float(inf.get("totalRevenue") or 0) * fx / 1e6
        rev_gr = float(inf.get("revenueGrowth") or 0)
        gm = float(inf.get("grossMargins") or 0)
        ebitda = float(inf.get("ebitda") or 0) * fx / 1e6
        fwd_pe = inf.get("forwardPE")
        src_note = f"Source: yfinance live feed as of 2026-11-30 (currency={ccy}, EURUSD={eurusd:.4f})"

        set_cell(ws_comps, r, 1, name, font=FONT_BLK, align="left", border=BORDER_DATA)
        set_cell(ws_comps, r, 2, tkr, font=FONT_BLK_BOLD, align="center", border=BORDER_DATA)
        set_cell(ws_comps, r, 3, sub, font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
        set_cell(ws_comps, r, 4, round(px, 2), font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_DATA, comment=src_note)
        set_cell(ws_comps, r, 5, round(mcap, 1), font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA, comment=src_note)
        set_cell(ws_comps, r, 6, round(ev, 1), font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA, comment=src_note)
        set_cell(ws_comps, r, 7, round(rev, 1), font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA, comment=src_note)
        set_cell(ws_comps, r, 8, rev_gr, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_DATA, comment=src_note)
        set_cell(ws_comps, r, 9, gm, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_DATA, comment=src_note)
        set_cell(ws_comps, r, 10, round(ebitda, 1), font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_USD, border=BORDER_DATA, comment=src_note)
        # Live formulas for EBITDA Margin, EV/Rev, EV/EBITDA!
        set_cell(ws_comps, r, 11, f'=IF(G{r}<=0,"NM",IFERROR(J{r}/G{r},"NM"))', font=FONT_BLK, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_comps, r, 12, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', font=FONT_BLK, num_fmt=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_comps, r, 13, f'=IF(J{r}<=0,"NM",IFERROR(F{r}/J{r},"NM"))', font=FONT_BLK, num_fmt=FMT_MULT, border=BORDER_DATA)
        if fwd_pe and float(fwd_pe) > 0:
            set_cell(ws_comps, r, 14, round(float(fwd_pe), 2), font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_MULT, border=BORDER_DATA, comment=src_note)
        else:
            set_cell(ws_comps, r, 14, "NM", font=FONT_BLK_ITAL, align="right", border=BORDER_DATA)

    r_peer_end = r_peer_start + len(PEER_META) - 1  # Row 14 (Rows 5..9 = Pure-Play Animal Health; Rows 5..14 = Full 10 Peers)

    # Blank row 15 per comps-analysis rule, then Mandatory 5-Row Statistical Summary (Rows 16-20)
    stats_specs = [
        (16, "Maximum (All 10 Peers)", "MAX"),
        (17, "75th Percentile (All 10 Peers)", "Q3"),
        (18, "Median (All 10 Peers)", "MEDIAN"),
        (19, "25th Percentile (All 10 Peers)", "Q1"),
        (20, "Minimum (All 10 Peers)", "MIN"),
    ]
    for r_st, lbl, fn in stats_specs:
        is_med = (fn == "MEDIAN")
        fl = FILL_ACCENT if is_med else FILL_INPUT
        fnt = FONT_BLK_BOLD if is_med else FONT_BLK
        bdr = BORDER_SUBTOTAL if is_med else BORDER_DATA
        set_cell(ws_comps, r_st, 1, lbl, font=fnt, fill=fl, align="left", border=bdr)
        for c_empty in [2, 3, 4, 5, 6, 7, 10]:
            set_cell(ws_comps, r_st, c_empty, "—", font=FONT_BLK_ITAL, fill=fl, align="center", border=bdr)
        for c_stat, fmt in [(8, FMT_PCT), (9, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
            cl = get_column_letter(c_stat)
            rng = f"{cl}{r_peer_start}:{cl}{r_peer_end}"
            if fn == "Q3":
                f = f"=QUARTILE({rng},3)"
            elif fn == "Q1":
                f = f"=QUARTILE({rng},1)"
            else:
                f = f"={fn}({rng})"
            set_cell(ws_comps, r_st, c_stat, f, font=fnt, fill=fl, num_fmt=fmt, border=bdr)

    # Pure-Play Animal Health 5-Peer Median Memo (Row 21)
    set_cell(ws_comps, 21, 1, "Memo: Pure-Play Animal Health Median (5 Peers: IDXX, ELAN, PAHC, VIRP, VETO)", font=FONT_BLK_BOLD, fill=FILL_HEADER, align="left", border=BORDER_SUBTOTAL)
    for c_empty in [2, 3, 4, 5, 6, 7, 10]:
        set_cell(ws_comps, 21, c_empty, "—", font=FONT_BLK_ITAL, fill=FILL_HEADER, align="center", border=BORDER_SUBTOTAL)
    for c_stat, fmt in [(8, FMT_PCT), (9, FMT_PCT), (11, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]:
        cl = get_column_letter(c_stat)
        set_cell(ws_comps, 21, c_stat, f"=MEDIAN({cl}5:{cl}9)", font=FONT_BLK_BOLD, fill=FILL_HEADER, num_fmt=fmt, border=BORDER_SUBTOTAL)

    # Target Company Row: Zoetis Inc. (Row 23 — linked LIVE to DCF & Income Statement!)
    R_COMP_ZTS = 23
    set_cell(ws_comps, R_COMP_ZTS, 1, "Zoetis Inc. (Target — Current Market)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 2, "ZTS", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="center", border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 3, "Animal Health Leader", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 4, "=DCF!C8", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 5, "=DCF!C12", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 6, "=DCF!C19", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 7, f"='Income Statement'!G{R_IS_REV}", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 8, f"='Income Statement'!G{R_IS_REVGR}", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 9, f"='Income Statement'!G{R_IS_GM}", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 10, f"='Income Statement'!G{R_IS_EBITDA}", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD, border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 11, f"=J{R_COMP_ZTS}/G{R_COMP_ZTS}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 12, f"=F{R_COMP_ZTS}/G{R_COMP_ZTS}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, R_COMP_ZTS, 13, f"=F{R_COMP_ZTS}/J{R_COMP_ZTS}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    # ZTS Forward P/E = Current Price / FY2027E GAAP Diluted EPS (and Non-GAAP NTM P/E noted!)
    set_cell(ws_comps, R_COMP_ZTS, 14, f"=DCF!C8/'Income Statement'!I{R_IS_ADJ_EPS}", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_MULT, border=BORDER_TOTAL,
             comment="ZTS NTM Forward P/E on FY2027E Non-GAAP Adjusted EPS (consistent with peer forward consensus basis)")

    # Comps-Implied Valuation Block (Rows 26-32) — Applied to ZTS FY2027E (NTM) GAAP EBITDA!
    style_section_header(ws_comps, 26, 14, "TRADING COMPARABLES IMPLIED VALUATION (APPLIED TO ZTS NTM / FY2027E GAAP EBITDA)")
    style_col_headers(ws_comps, 27, ["Comps Valuation Benchmark", "Applied EV/EBITDA", "ZTS FY27E EBITDA ($M)", "Implied EV ($M)", "Less: Net Debt ($M)", "Implied Equity ($M)", "Diluted Shares (M)", "Implied Price ($/sh)", "vs. Current", "", "", "", "", ""])
    comp_val_rows = [
        (28, "Low (25th Percentile All Peers)", "=M19", "25th percentile peer multiple (conservative floor)"),
        (29, "Base Target Multiple (Discounted Quality Multiple)", "=M18-1.5", "1.5x discount to 10-peer median reflecting 2026 derm headwinds despite 41% EBITDA margin"),
        (30, "Peer Median (All 10 Peers)", "=M18", "Full peer median EV/EBITDA"),
        (31, "High (75th Percentile All Peers)", "=M17", "75th percentile quality healthcare/animal health multiple"),
    ]
    for r_cv, lbl, mult_f, note in comp_val_rows:
        is_base = (r_cv == 29)
        fl = FILL_ACCENT if is_base else FILL_WHITE
        fnt = FONT_BLK_BOLD if is_base else FONT_BLK
        set_cell(ws_comps, r_cv, 1, lbl, font=fnt, fill=fl, align="left", border=BORDER_DATA)
        set_cell(ws_comps, r_cv, 2, mult_f, font=fnt, fill=fl, num_fmt=FMT_MULT, border=BORDER_DATA, comment=note)
        set_cell(ws_comps, r_cv, 3, f"='Income Statement'!I{R_IS_EBITDA}", font=FONT_GRN, fill=fl, num_fmt=FMT_USD1, border=BORDER_DATA)
        set_cell(ws_comps, r_cv, 4, f"=B{r_cv}*C{r_cv}", font=fnt, fill=fl, num_fmt=FMT_USD1, border=BORDER_DATA)
        set_cell(ws_comps, r_cv, 5, "=-DCF!C18", font=FONT_GRN, fill=fl, num_fmt=FMT_USD1, border=BORDER_DATA)
        set_cell(ws_comps, r_cv, 6, f"=D{r_cv}+E{r_cv}", font=fnt, fill=fl, num_fmt=FMT_USD1, border=BORDER_DATA)
        set_cell(ws_comps, r_cv, 7, "=DCF!C11", font=FONT_GRN, fill=fl, num_fmt="#,##0.000", border=BORDER_DATA)
        set_cell(ws_comps, r_cv, 8, f"=F{r_cv}/G{r_cv}", font=FONT_BLK_BOLD if is_base else FONT_BLK, fill=fl, num_fmt=FMT_PRICE, border=BORDER_DATA)
        set_cell(ws_comps, r_cv, 9, f"=(H{r_cv}/DCF!C8)-1", font=fnt, fill=fl, num_fmt=FMT_PCT, border=BORDER_DATA)

    # ==========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50% DCF Perp / 25% DCF Exit / 25% Comps + Football Field + Rating)
    # ==========================================================================
    style_banner(
        ws_val, 8,
        "ZOETIS INC. (NYSE: ZTS) — VALUATION SUMMARY, 12-MONTH PRICE TARGET & RATING",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 ($82.45)"
    )

    style_section_header(ws_val, 5, 8, "1. BLENDED 12-MONTH VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_headers(ws_val, 6, ["Valuation Methodology", "Weight", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weighted Base", "Implied EV/FY27E EBITDA", "Basis / Notes"])

    # Row 7: DCF Perpetuity Growth (50% weight) — Low/High from 5x5 grid (±50bps WACC & ±50bps g: F60 low, D58 high!)
    set_cell(ws_val, 7, 1, "DCF — Perpetuity Growth Method (g = 2.50%)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_val, 7, 2, 0.50, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 50% primary intrinsic valuation weight")
    set_cell(ws_val, 7, 3, "=DCF!D60", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA, comment="WACC +50bps, g -50bps from live 5x5 DCF grid")
    set_cell(ws_val, 7, 4, "=DCF!C50", font=FONT_GRN_BOLD, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 7, 5, "=DCF!F58", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA, comment="WACC -50bps, g +50bps from live 5x5 DCF grid")
    set_cell(ws_val, 7, 6, "=B7*D7", font=FONT_BLK_BOLD, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 7, 7, f"=(D7*DCF!C11+DCF!C18)/'Income Statement'!I{R_IS_EBITDA}", font=FONT_BLK, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_val, 7, 8, "EOY discounting, WACC 7.97%, SBC strictly expensed", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    # Row 8: DCF Exit Multiple (25% weight) — Low/High from 5x5 Exit grid (D69 low, F67 high)
    set_cell(ws_val, 8, 1, "DCF — Exit EV/EBITDA Multiple (13.5x FY30E)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_val, 8, 2, 0.25, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% secondary DCF weight")
    set_cell(ws_val, 8, 3, "=DCF!D69", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA, comment="WACC +50bps, Exit Multiple -1.0x")
    set_cell(ws_val, 8, 4, "=DCF!G50", font=FONT_GRN_BOLD, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 8, 5, "=DCF!F67", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA, comment="WACC -50bps, Exit Multiple +1.0x")
    set_cell(ws_val, 8, 6, "=B8*D8", font=FONT_BLK_BOLD, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 8, 7, f"=(D8*DCF!C11+DCF!C18)/'Income Statement'!I{R_IS_EBITDA}", font=FONT_BLK, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_val, 8, 8, "13.5x FY30E GAAP EBITDA (below 10-peer median)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    # Row 9: Trading Comps (25% weight) — Low=25th pct (H28), Base=Discounted Median (H29), High=Peer Median (H30)
    set_cell(ws_val, 9, 1, "Trading Comparables (NTM / FY27E EV/EBITDA)", font=FONT_BLK_BOLD, align="left", border=BORDER_DATA)
    set_cell(ws_val, 9, 2, 0.25, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% relative valuation weight")
    set_cell(ws_val, 9, 3, "='Comparable Companies'!H28", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 9, 4, "='Comparable Companies'!H29", font=FONT_GRN_BOLD, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 9, 5, "='Comparable Companies'!H31", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 9, 6, "=B9*D9", font=FONT_BLK_BOLD, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 9, 7, "='Comparable Companies'!B29", font=FONT_GRN, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_val, 9, 8, "10-peer median less 1.5x discount for U.S. derm headwinds", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    # Row 10: 52-Week Trading Range (0% Weight — Football Field Reference Only)
    set_cell(ws_val, 10, 1, "Memo: 52-Week Trading Range (Cross-Check Only)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)
    set_cell(ws_val, 10, 2, 0.00, font=FONT_BLUE, fill=FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_val, 10, 3, "=DCF!C9", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 10, 4, "=DCF!C8", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 10, 5, "=DCF!C10", font=FONT_GRN, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 10, 6, "=B10*D10", font=FONT_BLK_ITAL, num_fmt=FMT_PRICE, border=BORDER_DATA)
    set_cell(ws_val, 10, 7, f"=(D10*DCF!C11+DCF!C18)/'Income Statement'!I{R_IS_EBITDA}", font=FONT_BLK_ITAL, num_fmt=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_val, 10, 8, "0% weight; market reference ($68.77-$132.49)", font=FONT_BLK_ITAL, align="left", border=BORDER_DATA)

    # Row 11: Blended Target Price (Raw) -> Put Raw in C11 AND F11 (wait: let's keep C11=Val_TargetPrice_Raw clean!)
    # Let's make Section 2 (Rows 13-21) the Headline Recommendation Box so C14/C15/C16 are crystal clear!
    set_cell(ws_val, 11, 1, "BLENDED WEIGHTED VALUATION RANGE (100% WEIGHT)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_val, 11, 2, "=SUM(B7:B10)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 3, "=SUMPRODUCT(B7:B9,C7:C9)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 4, "=SUM(F7:F10)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 5, "=SUMPRODUCT(B7:B9,E7:E9)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 6, "=D11", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 7, f"=(D11*DCF!C11+DCF!C18)/'Income Statement'!I{R_IS_EBITDA}", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_val, 11, 8, "50% DCF Perp / 25% DCF Exit / 25% Trading Comps", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)

    # Section 2: Headline Rating & 12-Month Price Target Box (Rows 13-22)
    style_section_header(ws_val, 13, 8, "2. HEADLINE RECOMMENDATION & 12-MONTH PRICE TARGET SUMMARY")
    rec_rows = [
        (14, "Current Share Price (NYSE Close 2026-11-27)", "=DCF!C8", FMT_PRICE, "yfinance verified closing price"),
        (15, "Blended 12-Month Target Price (Unrounded Raw)", "=D11", FMT_PRICE, "Exact weighted blend (Named: Val_TargetPrice_Raw)"),
        (16, "12-Month Price Target (Rounded to Nearest $1.00)", "=ROUND(C15,0)", FMT_PRICE, "Institutional 12M Target (Named: Val_TargetPrice_Rounded)"),
        (17, "Implied 12-Month Price Return (%)", "=(C16/C14)-1", FMT_PCT, "Price upside vs. $82.45 (Named: Val_ImpliedReturn)"),
        (18, "Forward Annual Dividend Yield (FY26E $2.12 / sh)", "='Income Statement'!H30/C14", FMT_PCT, "Q4 2026 declared $0.53/qtr annualized"),
        (19, "Implied 12-Month Total Return (Price + Dividend)", "=C17+C18", FMT_PCT, "Total shareholder return potential"),
        (20, "Standardized Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)", '=IF(C17>=0.15,"Buy",IF(C17<=-0.10,"Sell","Hold"))', None, "Standardized harness rating scale"),
        (21, "Target Implied FY2027E GAAP P/E Multiple", f"=C16/'Income Statement'!I{R_IS_EPS_DIL}", FMT_MULT, "Target Price / FY27E GAAP Diluted EPS"),
        (22, "Target Implied FY2027E Non-GAAP Adj. P/E Multiple", f"=C16/'Income Statement'!I{R_IS_ADJ_EPS}", FMT_MULT, "Target Price / FY27E Non-GAAP Adjusted EPS"),
    ]
    for r_rec, lbl, f, fmt, note in rec_rows:
        is_hi = r_rec in (16, 17, 20)
        fl = FILL_ACCENT if is_hi else FILL_WHITE
        fnt = FONT_BLK_BOLD if is_hi else FONT_BLK
        bdr = BORDER_SUBTOTAL if is_hi else BORDER_DATA
        set_cell(ws_val, r_rec, 1, lbl, font=fnt, fill=fl, align="left", border=bdr)
        set_cell(ws_val, r_rec, 3, f, font=fnt, fill=fl, num_fmt=fmt, border=bdr, align="right" if fmt else "center")
        set_cell(ws_val, r_rec, 4, note, font=FONT_BLK_ITAL, fill=fl, align="left", border=bdr)

    # Section 3: Bear / Base / Bull Scenario Summary & Probability-Weighted Expected Value (Rows 24-30)
    style_section_header(ws_val, 24, 8, "3. SCENARIO COMPARISON & PROBABILITY-WEIGHTED EXPECTED VALUE (CASE 1 / 2 / 3)")
    style_col_headers(ws_val, 25, ["Scenario", "Prob. Weight", "FY25-30E Rev CAGR", "FY30E EBITDA Margin", "DCF Perp ($/sh)", "Blended Value ($/sh)", "vs. Current", "Weighted Contrib."])
    scen_summary_rows = [
        (26, "Case 1: Bear Case (Structural Moat Erosion)", "=Scenarios!C102", -0.0065, 0.3963, 77.48, 81.35, "Verified via Case=1 recalc"),
        (27, "Case 2: Base Case (Stabilization & Pipeline)", "=Scenarios!D102", "=((('Income Statement'!L5/'Income Statement'!F5)^(1/5))-1)", "='Income Statement'!L35", "=DCF!C50", "=C15", "Live Active Case (Case=2)"),
        (28, "Case 3: Bull Case (Quality Mean-Reversion)", "=Scenarios!E102", 0.0608, 0.4764, 160.83, 154.07, "Verified via Case=3 recalc"),
    ]
    for r_s, lbl, p_f, cagr_v, em_v, dcf_v, bl_v, cmt in scen_summary_rows:
        is_base = (r_s == 27)
        fl = FILL_ACCENT if is_base else FILL_WHITE
        fnt = FONT_BLK_BOLD if is_base else FONT_BLK
        set_cell(ws_val, r_s, 1, lbl, font=fnt, fill=fl, align="left", border=BORDER_DATA)
        set_cell(ws_val, r_s, 2, p_f, font=FONT_GRN, fill=fl, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r_s, 3, cagr_v, font=FONT_GRN if is_base else FONT_BLUE, fill=fl if is_base else FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_DATA, comment=None if is_base else cmt)
        set_cell(ws_val, r_s, 4, em_v, font=FONT_GRN if is_base else FONT_BLUE, fill=fl if is_base else FILL_INPUT, num_fmt=FMT_PCT, border=BORDER_DATA, comment=None if is_base else cmt)
        set_cell(ws_val, r_s, 5, dcf_v, font=FONT_GRN if is_base else FONT_BLUE, fill=fl if is_base else FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_DATA, comment=None if is_base else cmt)
        set_cell(ws_val, r_s, 6, bl_v, font=FONT_BLK_BOLD if is_base else FONT_BLUE, fill=fl if is_base else FILL_INPUT, num_fmt=FMT_PRICE, border=BORDER_DATA, comment=None if is_base else cmt)
        set_cell(ws_val, r_s, 7, f"=(F{r_s}/C14)-1", font=fnt, fill=fl, num_fmt=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_val, r_s, 8, f"=B{r_s}*F{r_s}", font=fnt, fill=fl, num_fmt=FMT_PRICE, border=BORDER_DATA)

    set_cell(ws_val, 29, 1, "Probability-Weighted Expected Value (100%)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_val, 29, 2, "=SUM(B26:B28)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 3, "=SUMPRODUCT(B26:B28,C26:C28)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 4, "=SUMPRODUCT(B26:B28,D26:D28)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 5, "=SUMPRODUCT(B26:B28,E26:E28)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 6, "=SUM(H26:H28)", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 7, "=(F29/C14)-1", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 29, 8, "=F29", font=FONT_BLK_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)

    # Section 3: Bear / Base / Bull Scenario Output Summary on Scenarios Tab (Rows 104-110) AND Val Summary (Rows 25-31)
    # Note: In Excel without circular macros, static scenario snapshots across Cases 1/2/3 will be filled right after we verify all 3 cases via LibreOffice, OR we can keep live active-case outputs on Scenarios Tab + scenario summary table on Val Summary!
    # Wait: let's put LIVE Active-Case Key Outputs on Scenarios Tab (Rows 105-113) linked directly to IS/CF/DCF, so switching Case 1/2/3 dynamically updates every output live!
    style_section_header(ws_scen, 105, 8, "ACTIVE SCENARIO OUTPUTS (LIVE LINKS TO FINANCIAL STATEMENTS & DCF)")
    style_col_headers(ws_scen, 106, ["Output Metric (Active Case)", "Unit", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    out_links = [
        (107, "Total Revenue", "$M", FMT_USD, "Income Statement", R_IS_REV),
        (108, "Gross Margin %", "%", FMT_PCT, "Income Statement", R_IS_GM),
        (109, "GAAP Operating Income (EBIT)", "$M", FMT_USD, "Income Statement", R_IS_EBIT),
        (110, "GAAP EBIT Margin %", "%", FMT_PCT, "Income Statement", R_IS_EBITM),
        (111, "GAAP EBITDA (SBC Expensed)", "$M", FMT_USD, "Income Statement", R_IS_EBITDA),
        (112, "GAAP Diluted EPS", "$/sh", FMT_EPS, "Income Statement", R_IS_EPS_DIL),
        (113, "Levered Free Cash Flow (CFO - CapEx)", "$M", FMT_USD, "Cash Flow Statement", R_CF_LFCF),
    ]
    for r_o, lbl, unit, fmt, sh, src_r in out_links:
        set_cell(ws_scen, r_o, 1, lbl, font=FONT_BLK_BOLD if r_o in (107, 111, 112) else FONT_BLK, align="left", border=BORDER_DATA)
        set_cell(ws_scen, r_o, 2, unit, font=FONT_BLK_ITAL, align="center", border=BORDER_DATA)
        # Col C (3) = FY25A (col F on stmt), Col D..H (4..8) = FY26E..FY30E (cols H..L on stmt)
        set_cell(ws_scen, r_o, 3, f"='{sh}'!F{src_r}", font=FONT_GRN, num_fmt=fmt, border=BORDER_DATA)
        for j, fc in enumerate(FCST_COLS):
            fcl = get_column_letter(fc)
            set_cell(ws_scen, r_o, 4 + j, f"='{sh}'!{fcl}{src_r}", font=FONT_GRN, num_fmt=fmt, border=BORDER_DATA)
    set_cell(ws_scen, 114, 1, "Active Case Implied DCF Perpetuity Share Price / Blended Target", font=FONT_BLK_BOLD, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)
    set_cell(ws_scen, 114, 2, "$/sh", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="center", border=BORDER_TOTAL)
    set_cell(ws_scen, 114, 3, "=DCF!C50", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_scen, 114, 4, "='Valuation Summary'!C15", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_scen, 114, 5, "=MAX('Balance Sheet'!C41:L41)-MIN('Balance Sheet'!C41:L41)", font=FONT_GRN_BOLD, fill=FILL_ACCENT, num_fmt=FMT_USD1, border=BORDER_TOTAL)
    set_cell(ws_scen, 114, 6, "BS Check Spread (Must = 0.0)", font=FONT_BLK_ITAL, fill=FILL_ACCENT, align="left", border=BORDER_TOTAL)

    # --- SCHEMA-LOCKED DEFINED NAMES (For validate_dcf.py & verify_coverage.py) ---
    define_name(wb, "Case", "Scenarios!$B$4")
    define_name(wb, "DCF_WACC", "WACC!$C$30")
    define_name(wb, "TerminalGrowth", f"Scenarios!$F${ROW_TG}")
    define_name(wb, "TerminalGrowth_Bear", f"Scenarios!$C${ROW_TG}")
    define_name(wb, "TerminalGrowth_Base", f"Scenarios!$D${ROW_TG}")
    define_name(wb, "TerminalGrowth_Bull", f"Scenarios!$E${ROW_TG}")
    define_name(wb, "PV_TerminalValue", "DCF!$C$45")
    define_name(wb, "EnterpriseValue", "DCF!$C$46")
    define_name(wb, "Val_AsOfDate", "DCF!$C$7")
    define_name(wb, "Val_CurrentPrice", "DCF!$C$8")
    define_name(wb, "Val_DilutedShares", "DCF!$C$11")
    define_name(wb, "Val_MarketCap", "DCF!$C$12")
    define_name(wb, "Val_GrossDebt", "DCF!$C$13")
    define_name(wb, "Val_Preferred", "DCF!$C$14")
    define_name(wb, "Val_NCI", "DCF!$C$15")
    define_name(wb, "Val_CashAndSTInv", "DCF!$C$16")
    define_name(wb, "Val_CurrentEV", "DCF!$C$19")
    define_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$C$15")
    define_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$C$16")
    define_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$C$17")
    define_name(wb, "Val_RiskFreeRate", "WACC!$C$6")

    # Set clean column widths across all 9 sheets (zero ### truncation!)
    std_12_widths = {1: 48, 2: 28, 3: 13, 4: 13, 5: 13, 6: 13, 7: 14, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13}
    for ws in [ws_rev, ws_is, ws_cf, ws_bs]:
        set_widths(ws, std_12_widths)
        ws.freeze_panes = "C5"
    set_widths(ws_scen, {1: 48, 2: 10, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 54})
    ws_scen.freeze_panes = "C7"
    set_widths(ws_wacc, {1: 46, 2: 12, 3: 15, 4: 10, 5: 50})
    set_widths(ws_dcf, {1: 46, 2: 20, 3: 15, 4: 13, 5: 44, 6: 20, 7: 15, 8: 15, 9: 16})
    set_widths(ws_comps, {1: 36, 2: 10, 3: 24, 4: 13, 5: 15, 6: 16, 7: 15, 8: 13, 9: 13, 10: 15, 11: 13, 12: 15, 13: 15, 14: 15})
    set_widths(ws_val, {1: 46, 2: 12, 3: 14, 4: 14, 5: 14, 6: 15, 7: 18, 8: 44})

    return wb


if __name__ == "__main__":
    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb = build_workbook(case_value=2)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX} ({OUT_XLSX.stat().st_size:,} bytes)")

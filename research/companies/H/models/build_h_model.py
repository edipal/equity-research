#!/usr/bin/env python3
"""
Hyatt Hotels Corporation (NYSE: H, SEC CIK 0001468174)
Integrated 9-Tab Institutional Financial Model & Valuation Workbook
Report Date: 2026-11-30 | Market Close: 2026-11-27

Tabs (9 Canonical):
  1. Scenarios          - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) & driver schedules
  2. Revenue Model      - ASC 606 Disaggregated Net Op Rev vs Reimbursed Costs, Geography, Hospitality KPIs
  3. Income Statement   - Full GAAP P&L (FY22A-FY25A, LTM Q3 26, FY26E-FY31E) + GAAP/Adj. EBITDA bridge
  4. Cash Flow Statement- Operating, Investing, Financing CF, GAAP FCF & Adj. FCF, exact Cash tie-out
  5. Balance Sheet      - Full BS (FY22A-FY25A, Q3 26A, FY26E-FY31E), exact 0.00 Balance Check, Credit metrics
  6. WACC               - 3-Tranche Gross-Cap WACC (^TNX Rf, Blume Beta, 5.0% ERP, Nov 2026 5.95% Kd)
  7. DCF                - Live-linked 5Y EOY UFCF (FY27E-FY31E), Perpetuity & Exit Multiple TV, TSM bridge,
                          and two 5x5 SUMPRODUCT sensitivity grids (zero What-If Data Tables)
  8. Comparable Companies - 6 Core Global Hotel Peers (MAR, HLT, IHG, WH, CHH, AC.PA) + ABNB/RCL reference
  9. Valuation Summary  - Blended 50% DCF Perp / 25% DCF Exit / 25% Comps Target Price, SOTP Cross-Check,
                          Football Field inputs, Bear/Base/Bull Prob-Weighted Cross-Check
"""

from pathlib import Path
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/H")
DATA_DIR = BASE_DIR / "data"
OUT_XLSX = BASE_DIR / "models" / "H_Financial_Model_2026-11-30.xlsx"
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

# ── Institutional Palette (.agents/rules/financial-modeling.md) ───────────────
NAVY_HEX = "1F4E79"
LTBLUE_HEX = "D9E1F2"
GREY_HEX = "F2F2F2"
MEDBLUE_HEX = "BDD7EE"
WHITE_HEX = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY_HEX)
FILL_LTBLUE = PatternFill("solid", fgColor=LTBLUE_HEX)
FILL_GREY = PatternFill("solid", fgColor=GREY_HEX)
FILL_MEDBLUE = PatternFill("solid", fgColor=MEDBLUE_HEX)
FILL_WHITE = PatternFill("solid", fgColor=WHITE_HEX)

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN = Side(style="thin", color="BFBFBF")
MED_DARK = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
B_THIN = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_TOTAL = Border(top=THIN, bottom=DOUBLE)
B_SUBTOT = Border(top=THIN, bottom=THIN)
B_HDR = Border(top=MED_DARK, bottom=MED_DARK, left=THIN, right=THIN)

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHS = "#,##0.00"
FMT_INT = "#,##0"


def set_banner(ws, max_col, title, subtitle):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 24
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_GREY
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18
    for col in range(1, max_col + 1):
        ws.cell(2, col).fill = FILL_GREY


def set_section(ws, row, max_col, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY


def set_col_headers(ws, row, headers, start_col=1):
    ws.row_dimensions[row].height = 24
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.alignment = AL_L if i == 0 else AL_C
        c.border = B_HDR


def put(ws, r, c, val, fmt=None, font=F_FORM, fill=None, border=None, align=AL_R, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = align
    if comment:
        cell.comment = Comment(comment, "EquityResearch")
    return cell


def define_name(wb, name, sheet_title, cell_ref):
    dn = DefinedName(name=name, attr_text=f"'{sheet_title}'!{cell_ref}")
    wb.defined_names.add(dn)


def style_sheet_grid(ws, col_widths, freeze="C5"):
    ws.views.sheetView[0].showGridLines = True
    if freeze:
        ws.freeze_panes = freeze
    for idx, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w


def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in clean order
    ws_scen = wb.active
    ws_scen.title = "Scenarios"
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Columns for 3-statement tabs:
    # A: Line Item | B: Unit/Note | C: FY2022A | D: FY2023A | E: FY2024A | F: FY2025A | G: LTM Q3 26
    # H: FY2026E | I: FY2027E | J: FY2028E | K: FY2029E | L: FY2030E | M: FY2031E
    COLS_ALL = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M"]
    COLS_FC = ["H", "I", "J", "K", "L", "M"]  # FY26E..FY31E (6 forecast years)
    FC_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    ALL_HDRS = [
        "Line Item ($M, except per share)", "Notes / Basis",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]
    BS_HDRS = [
        "Balance Sheet ($M)", "Notes / Basis",
        "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
    ]

    # =========================================================================
    # TAB 1: SCENARIOS (Single Workbook-Wide Case Selector + Bear/Base/Bull)
    # =========================================================================
    set_banner(
        ws_scen, 10,
        "HYATT HOTELS CORPORATION (NYSE: H) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Market Close: 2026-11-27 | USD Millions ($M)"
    )

    # Row 4: Single workbook-wide Case Selector
    put(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_HDR)
    put(ws_scen, 4, 2, "Workbook Control", font=F_ITAL, fill=FILL_MEDBLUE, align=AL_C, border=B_HDR)
    put(ws_scen, 4, 3, 2, fmt=FMT_INT, font=F_INPUT_B, fill=FILL_MEDBLUE, align=AL_C, border=B_HDR,
        comment="Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull). Drives all 3-statement & DCF tabs [ASSUMPTION].")
    put(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_C, border=B_HDR)
    ws_scen.merge_cells("E4:J4")
    put(ws_scen, 4, 5, "Toggle C4 between 1, 2, and 3 to switch Bear / Base / Bull projections across all statements and DCF.", font=F_ITAL, fill=FILL_GREY, align=AL_L)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.promptTitle = "Scenario Case"
    dv.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_scen.add_data_validation(dv)
    dv.add("C4")
    define_name(wb, "Case", "Scenarios", "$C$4")

    # Driver definitions across FY26E..FY31E (6 years, cols C..H in Scenarios!)
    # Scenario driver rows:
    #   Active Block:   Rows 8..27  (20 drivers, live CHOOSE from Bear/Base/Bull)
    #   Base Block:     Rows 31..50 (Case 2)
    #   Bear Block:     Rows 54..73 (Case 1)
    #   Bull Block:     Rows 77..96 (Case 3)
    #   Valuation Term: Rows 100..104 (Terminal Growth g & Exit Multiple per Case)
    DRIVERS = [
        # (key, label, fmt, bear_vals, base_vals, bull_vals, comment)
        ("revpar_g",  "System-wide Hotels RevPAR Growth (%)",      FMT_PCT,
         [0.048, 0.015, 0.020, 0.022, 0.022, 0.020],
         [0.052, 0.038, 0.035, 0.033, 0.030, 0.030],
         [0.055, 0.052, 0.048, 0.045, 0.040, 0.038],
         "FY26E anchored to Q3 2026 guidance (5.0%-5.5%); FY27E-31E [ASSUMPTION]."),
        ("nug",       "System-wide Net Rooms Growth (NUG %)",      FMT_PCT,
         [0.055, 0.045, 0.045, 0.042, 0.040, 0.038],
         [0.060, 0.060, 0.058, 0.056, 0.054, 0.052],
         [0.063, 0.070, 0.068, 0.065, 0.062, 0.060],
         "FY26E anchored to Q3 2026 guidance (~6%); backed by record 158K room pipeline (41.6% of system) [ASSUMPTION]."),
        ("base_fee_g","Base Management Fees Growth (%)",           FMT_PCT,
         [0.105, 0.055, 0.060, 0.058, 0.055, 0.050],
         [0.120, 0.100, 0.092, 0.088, 0.082, 0.078],
         [0.125, 0.125, 0.115, 0.108, 0.100, 0.095],
         "Driven by managed NUG + RevPAR + full-year Playa 50-year HMAs [ASSUMPTION]."),
        ("imf_g",     "Incentive Management Fees Growth (%)",      FMT_PCT,
         [0.080, 0.010, 0.045, 0.050, 0.050, 0.045],
         [0.105, 0.110, 0.095, 0.088, 0.082, 0.075],
         [0.120, 0.155, 0.130, 0.115, 0.105, 0.095],
         "High-beta GOP share from APAC, Europe & All-Inclusive Playa/Bahia HMAs [ASSUMPTION]."),
        ("fran_g",    "Franchise & Other Fees Growth (%)",         FMT_PCT,
         [0.095, 0.065, 0.065, 0.062, 0.058, 0.055],
         [0.105, 0.120, 0.110, 0.102, 0.095, 0.088],
         [0.115, 0.150, 0.138, 0.125, 0.115, 0.105],
         "Fastest-growing stream: Essentials franchising (Hyatt Studios/Select) + Chase card + World of Hyatt [ASSUMPTION]."),
        ("contra_pct","Contra Revenue (% of Gross Fees)",          FMT_PCT,
         [0.058, 0.060, 0.060, 0.058, 0.058, 0.056],
         [0.056, 0.055, 0.054, 0.052, 0.050, 0.048],
         [0.055, 0.052, 0.050, 0.048, 0.046, 0.044],
         "Key money amortization; FY26E ~$75M matches Q3 2026 ER outlook Schedule A-12 [ASSUMPTION]."),
        ("ol_g",      "Owned & Leased Revenue Growth (%)",         FMT_PCT,
         [-0.275, 0.010, 0.015, 0.015, 0.015, 0.015],
         [-0.262, 0.030, 0.030, 0.028, 0.028, 0.025],
         [-0.250, 0.045, 0.042, 0.038, 0.035, 0.035],
         "FY26E reflects Dec 2025 Playa & 2025 asset sales step-down (~$1,015M); steady comp growth thereafter [ASSUMPTION]."),
        ("dist_g",    "Distribution Revenue Growth (%)",           FMT_PCT,
         [-0.100, 0.020, 0.030, 0.030, 0.025, 0.025],
         [-0.085, 0.065, 0.050, 0.045, 0.040, 0.035],
         [-0.070, 0.090, 0.068, 0.060, 0.055, 0.050],
         "FY26E reflects temporary Mexico/Jamaica Hurricane Melissa dip; FY27E+ recovery in ALGV & Mr & Mrs Smith [ASSUMPTION]."),
        ("reimb_g",   "Reimbursed Costs Revenue Growth (%)",       FMT_PCT,
         [0.085, 0.050, 0.050, 0.048, 0.045, 0.045],
         [0.095, 0.075, 0.070, 0.068, 0.065, 0.062],
         [0.100, 0.090, 0.085, 0.080, 0.075, 0.072],
         "ASC 606 zero-margin owner pass-through growing with systemwide managed/franchised volume [ASSUMPTION]."),
        ("us_share",  "U.S. Share of Total GAAP Revenue (%)",      FMT_PCT,
         [0.700, 0.695, 0.690, 0.685, 0.680, 0.675],
         [0.695, 0.685, 0.678, 0.670, 0.663, 0.655],
         [0.690, 0.678, 0.668, 0.658, 0.650, 0.642],
         "Gradual international mix shift from 69.8% U.S. in FY25A as APAC/EAME/All-Inclusive expand [ASSUMPTION]."),
        ("ga_pct",    "G&A Expense (excl. Rabbi, incl. SBC) % Net Op Rev", FMT_PCT,
         [0.165, 0.162, 0.158, 0.155, 0.152, 0.150],
         [0.160, 0.152, 0.145, 0.139, 0.134, 0.130],
         [0.156, 0.144, 0.135, 0.128, 0.122, 0.118],
         "FY26E G&A ~$501M ex-rabbi ($537M incl. $36M rabbi trust, Adj G&A ~$442M per guidance); steady leverage [ASSUMPTION]."),
        ("ol_exp_pct","Owned & Leased Direct Expense (% of O&L Rev)", FMT_PCT,
         [0.820, 0.825, 0.822, 0.820, 0.818, 0.818],
         [0.800, 0.800, 0.798, 0.796, 0.795, 0.795],
         [0.790, 0.788, 0.782, 0.778, 0.775, 0.772],
         "Post-Playa remaining 17 owned + 11 leased hotels (Q3 2026 actual 80.5% expense ratio; ~20% property margin) [ASSUMPTION]."),
        ("dist_exp_p","Distribution Direct Expense (% of Dist Rev)", FMT_PCT,
         [0.910, 0.900, 0.895, 0.890, 0.888, 0.888],
         [0.896, 0.878, 0.870, 0.865, 0.860, 0.858],
         [0.888, 0.865, 0.855, 0.848, 0.842, 0.838],
         "FY26E reflects ~$90M Dist Adj EBITDA (~$30M below FY25 per guidance); normalizes toward 14% margin [ASSUMPTION]."),
        ("sbc_pct",   "Stock-Based Compensation (% of Net Op Rev)", FMT_PCT,
         [0.020, 0.020, 0.020, 0.019, 0.019, 0.019],
         [0.020, 0.019, 0.019, 0.018, 0.018, 0.018],
         [0.019, 0.018, 0.018, 0.017, 0.017, 0.017],
         "Strictly expensed in GAAP EBIT & DCF UFCF; FY26E ~$62M matches Q3 2026 ER Schedule A-12 [ASSUMPTION]."),
        ("da_pct",    "Depreciation & Amortization (% of Net Op Rev)", FMT_PCT,
         [0.096, 0.092, 0.088, 0.084, 0.080, 0.077],
         [0.094, 0.086, 0.080, 0.075, 0.070, 0.066],
         [0.092, 0.082, 0.075, 0.069, 0.064, 0.060],
         "FY26E ~$295M matches Q3 2026 ER Schedule A-12; declines as % of Net Op Rev under asset-light model [ASSUMPTION]."),
        ("capex_pct", "Capital Expenditures (% of Net Op Rev)",    FMT_PCT,
         [0.044, 0.042, 0.040, 0.038, 0.036, 0.035],
         [0.041, 0.039, 0.037, 0.035, 0.033, 0.032],
         [0.040, 0.036, 0.034, 0.032, 0.030, 0.029],
         "FY26E ~$130M matches Q3 2026 ER guidance (~4.1% of Net Op Rev), tapering to ~3.2% asset-light steady state [ASSUMPTION]."),
        ("key_money", "Key Money Cash Payments ($M)",              FMT_USD,
         [140.0, 145.0, 145.0, 140.0, 140.0, 135.0],
         [135.0, 135.0, 135.0, 130.0, 130.0, 125.0],
         [130.0, 135.0, 130.0, 125.0, 125.0, 120.0],
         "Upfront developer incentives securing 20-50yr contracts ($134M FY25A; $116M 9M26A) [ASSUMPTION]."),
        ("loy_float", "Loyalty Deferred Revenue Net Cash Float ($M)", FMT_USD,
         [280.0, 140.0, 130.0, 120.0, 110.0, 100.0],
         [340.0, 210.0, 200.0, 190.0, 180.0, 170.0],
         [360.0, 250.0, 240.0, 230.0, 220.0, 210.0],
         "World of Hyatt + Chase card recurring point float ($271M FY25A; $368M 9M26A); conservatively tapered [ASSUMPTION]."),
        ("tax_rate",  "Effective Income Tax Rate (%)",             FMT_PCT,
         [0.340, 0.260, 0.255, 0.250, 0.250, 0.250],
         [0.340, 0.250, 0.250, 0.250, 0.250, 0.250],
         [0.330, 0.245, 0.245, 0.240, 0.240, 0.240],
         "FY26E ~34% per 9M26A/Q3 guidance; normalizes to 25% blended U.S./global statutory rate FY27E+ [ASSUMPTION]."),
        ("buybacks",  "Annual Share Repurchases ($M)",             FMT_USD,
         [320.0, 250.0, 300.0, 350.0, 400.0, 450.0],
         [345.0, 450.0, 550.0, 650.0, 750.0, 850.0],
         [370.0, 550.0, 700.0, 850.0, 950.0, 1050.0],
         "FY26E $345M buybacks + $56M div = $401M capital return (midpoint of $375M-$425M guidance) [ASSUMPTION]."),
    ]

    # Map driver keys to row indices in Scenarios
    ACTIVE_START = 8
    BASE_START = 31
    BEAR_START = 54
    BULL_START = 77
    SCEN_ROW = {}

    def write_driver_block(start_row, title, mode):
        set_section(ws_scen, start_row - 2, 9, title)
        set_col_headers(ws_scen, start_row - 1, ["Driver / Parameter", "Unit"] + FC_YEARS + ["Rationale / Tag"])
        for idx, (key, label, fmt, bear_v, base_v, bull_v, note) in enumerate(DRIVERS):
            r = start_row + idx
            if mode == "active":
                SCEN_ROW[key] = r
            put(ws_scen, r, 1, label, font=F_FORM_B if mode == "active" else F_FORM,
                fill=FILL_MEDBLUE if mode == "active" else FILL_WHITE, align=AL_L, border=B_THIN)
            unit = "%" if fmt == FMT_PCT else "$M"
            put(ws_scen, r, 2, unit, font=F_ITAL, fill=FILL_MEDBLUE if mode == "active" else FILL_WHITE, align=AL_C, border=B_THIN)
            for j in range(6):
                col = 3 + j
                col_ltr = get_column_letter(col)
                if mode == "active":
                    r_bear = BEAR_START + idx
                    r_base = BASE_START + idx
                    r_bull = BULL_START + idx
                    f = f"=CHOOSE(INT($C$4),{col_ltr}{r_bear},{col_ltr}{r_base},{col_ltr}{r_bull})"
                    put(ws_scen, r, col, f, fmt=fmt, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_THIN)
                else:
                    vals = bear_v if mode == "bear" else (base_v if mode == "base" else bull_v)
                    put(ws_scen, r, col, vals[j], fmt=fmt, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment=note if j == 0 else None)
            put(ws_scen, r, 9, note, font=F_ITAL, fill=FILL_WHITE, align=AL_L, border=B_THIN)

    write_driver_block(ACTIVE_START, "A. ACTIVE CASE DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR C4)", "active")
    write_driver_block(BASE_START,   "B. BASE CASE ASSUMPTIONS (CASE = 2) [ASSUMPTION]", "base")
    write_driver_block(BEAR_START,   "C. BEAR CASE ASSUMPTIONS (CASE = 1) [ASSUMPTION]", "bear")
    write_driver_block(BULL_START,   "D. BULL CASE ASSUMPTIONS (CASE = 3) [ASSUMPTION]", "bull")

    # Section E: Valuation Terminal Parameters by Scenario (Rows 99..104)
    set_section(ws_scen, 99, 9, "E. DCF TERMINAL PARAMETERS BY SCENARIO [ASSUMPTION]")
    set_col_headers(ws_scen, 100, ["Terminal Valuation Parameter", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes"])
    # Row 101: Terminal Growth Rate g
    put(ws_scen, 101, 1, "Perpetuity Terminal Growth Rate (g)", font=F_FORM_B, align=AL_L, border=B_THIN)
    put(ws_scen, 101, 2, "%", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_scen, 101, 3, 0.0250, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Bear Case perpetuity g = 2.50% (<= long-term nominal GDP / 4.94% Rf) [ASSUMPTION].")
    put(ws_scen, 101, 4, 0.0300, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Base Case perpetuity g = 3.00% (inflation-linked global luxury RevPAR + modest NUG; <= 3.5% cap) [ASSUMPTION].")
    put(ws_scen, 101, 5, 0.0325, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Bull Case perpetuity g = 3.25% (<= 3.5% institutional cap) [ASSUMPTION].")
    put(ws_scen, 101, 6, "=CHOOSE(INT($C$4),C101,D101,E101)", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_THIN)
    put(ws_scen, 101, 7, "Strictly < WACC and <= 3.5% nominal GDP ceiling", font=F_ITAL, align=AL_L, border=B_THIN)

    # Row 102: Exit EV/Adjusted EBITDA Multiple (FY2031E)
    put(ws_scen, 102, 1, "Terminal Exit Multiple (FY2031E Adj. EBITDA)", font=F_FORM_B, align=AL_L, border=B_THIN)
    put(ws_scen, 102, 2, "x", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_scen, 102, 3, 13.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Bear Case exit multiple 13.5x (below peer median ~18.5x NTM) [ASSUMPTION].")
    put(ws_scen, 102, 4, 15.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Base Case exit multiple 15.5x FY31E Adj. EBITDA (conservative discount to HLT/MAR 21-24x) [ASSUMPTION].")
    put(ws_scen, 102, 5, 17.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Bull Case exit multiple 17.5x as ~93% asset-light fee mix narrows gap to HLT/MAR [ASSUMPTION].")
    put(ws_scen, 102, 6, "=CHOOSE(INT($C$4),C102,D102,E102)", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_THIN)
    put(ws_scen, 102, 7, "Cross-checked vs. global asset-light hospitality comps", font=F_ITAL, align=AL_L, border=B_THIN)

    # Row 103: Probability Weights
    put(ws_scen, 103, 1, "Scenario Probability Weight", font=F_FORM_B, align=AL_L, border=B_THIN)
    put(ws_scen, 103, 2, "%", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_scen, 103, 3, 0.20, fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Bear probability 20% [ASSUMPTION].")
    put(ws_scen, 103, 4, 0.60, fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Base probability 60% [ASSUMPTION].")
    put(ws_scen, 103, 5, 0.20, fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Bull probability 20% [ASSUMPTION].")
    put(ws_scen, 103, 6, "=SUM(C103:E103)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_THIN)
    put(ws_scen, 103, 7, "Must equal 100.0%", font=F_ITAL, align=AL_L, border=B_THIN)

    define_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$101")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$101")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$101")

    # Section F: Active Case Summary Outputs (Rows 106..114, wired after IS/CF/DCF built)
    set_section(ws_scen, 106, 9, "F. ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE LINKS)")
    set_col_headers(ws_scen, 107, ["Summary Output Metric", "Unit", "FY2025A", "FY2026E", "FY2027E", "FY2031E", "5Y CAGR (26E-31E)"])

    style_sheet_grid(ws_scen, [42, 14, 13, 13, 13, 13, 13, 13, 44, 12], freeze="C5")

    # =========================================================================
    # TAB 2: REVENUE MODEL (ASC 606 Disaggregation, Geography & KPIs)
    # =========================================================================
    set_banner(
        ws_rev, 13,
        "HYATT HOTELS CORPORATION (NYSE: H) — REVENUE MODEL & HOSPITALITY KPIs",
        "ASC 606 Disaggregated Net Operating Revenue vs. Zero-Margin Cost Reimbursements | FY2022A–FY2031E ($M)"
    )
    set_col_headers(ws_rev, 4, ALL_HDRS)

    # Exact SEC 10-K / 10-Q Historicals (FY22A, FY23A, FY24A, FY25A, LTM Q3 26)
    # LTM Q3 26 = FY25A + 9M26A - 9M25A
    HIST_REV = {
        "base":   [319, 374, 399, 446, 480],   # 446 + 368 - 334 = 480
        "imf":    [192, 232, 242, 272, 296],   # 272 + 215 - 191 = 296
        "fran":   [297, 364, 458, 480, 515],   # 480 + 401 - 366 = 515
        "contra": [-31, -47, -69, -86, -75],   # -86 + (-58) - (-69) = -75
        "ol":     [1235, 1339, 1174, 1375, 1187], # 1375 + 764 - 952 = 1187
        "dist":   [986, 1047, 1023, 946, 844], # 946 + 667 - 769 = 844
        "other":  [273, 300, 69, 39, 4],       # 39 + 0 - 35 = 4
        "reimb":  [2620, 3058, 3352, 3629, 3858], # 3629 + 2963 - 2734 = 3858
        "us_rev": [4560, 5074, 5036, 4955, 4962], # LTM US estimated consistent w/ FY25 69.8%
    }

    set_section(ws_rev, 5, 13, "A. REVENUE BY STREAM — ASC 606 NET OPERATING REVENUE VS. REIMBURSED COSTS")

    # Row map on Revenue Model
    R_BASE = 6
    R_IMF = 7
    R_FRAN = 8
    R_GROSS_FEES = 9
    R_GF_G = 10
    R_CONTRA = 11
    R_NET_FEES = 12
    R_OL = 13
    R_DIST = 14
    R_OTHER = 15
    R_NET_OP_REV = 16
    R_NET_OP_G = 17
    R_FEE_MIX_REV = 18
    R_REIMB = 19
    R_TOT_REV = 20
    R_TOT_REV_G = 21

    rev_labels = [
        (R_BASE, "Base Management Fees", "2-4% of managed hotel gross rev", False),
        (R_IMF, "Incentive Management Fees (IMFs)", "5-15% of property GOP/NOI", False),
        (R_FRAN, "Franchise & Other Fees", "4-6% room rev + Chase card + UVC", False),
        (R_GROSS_FEES, "Gross Fees", "Core asset-light fee engine", True),
        (R_GF_G, "   Gross Fees YoY Growth (%)", "%", False),
        (R_CONTRA, "Less: Contra Revenue (Key Money Amort.)", "Non-cash key money amort.", False),
        (R_NET_FEES, "Net Management & Franchise Fees", "GAAP Net Fees", True),
        (R_OL, "Owned and Leased Hotels", "17 owned + 11 leased post-Playa", False),
        (R_DIST, "Distribution (ALG Vacations & Mr & Mrs Smith)", "Tour operator & boutique platform", False),
        (R_OTHER, "Other Revenues", "Legacy co-brand/other (reclassed Q4 25)", False),
        (R_NET_OP_REV, "Net Operating Revenue (Ex-Reimbursements)", "True economic operating revenue", True),
        (R_NET_OP_G, "   Net Operating Revenue YoY Growth (%)", "%", False),
        (R_FEE_MIX_REV, "   Gross Fees % of Net Operating Revenue", "Asset-light revenue mix", False),
        (R_REIMB, "Revenues for Reimbursed Costs (ASC 606)", "Zero-margin owner pass-through", False),
        (R_TOT_REV, "Total GAAP Revenues", "Matches SEC 10-K/10-Q XBRL", True),
        (R_TOT_REV_G, "   Total GAAP Revenue YoY Growth (%)", "%", False),
    ]
    for r, lbl, note, is_tot in rev_labels:
        fill = FILL_MEDBLUE if r in (R_NET_OP_REV, R_TOT_REV) else (FILL_LTBLUE if is_tot else FILL_WHITE)
        put(ws_rev, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)
        put(ws_rev, r, 2, note, font=F_ITAL, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)

    # Populate Historicals (cols C..G = indices 0..4)
    for j in range(5):
        col = 3 + j
        c_ltr = get_column_letter(col)
        src = "FY2023/FY2025 10-K & Q3 2026 10-Q" if j < 4 else "LTM Q3 2026 = FY25A + 9M26A - 9M25A (10-K & Q3 26 10-Q)"
        put(ws_rev, R_BASE, col, HIST_REV["base"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment=f"Source: {src}")
        put(ws_rev, R_IMF, col, HIST_REV["imf"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_FRAN, col, HIST_REV["fran"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_GROSS_FEES, col, f"=SUM({c_ltr}{R_BASE}:{c_ltr}{R_FRAN})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_rev, R_CONTRA, col, HIST_REV["contra"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_NET_FEES, col, f"={c_ltr}{R_GROSS_FEES}+{c_ltr}{R_CONTRA}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_rev, R_OL, col, HIST_REV["ol"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_DIST, col, HIST_REV["dist"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_OTHER, col, HIST_REV["other"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_NET_OP_REV, col, f"={c_ltr}{R_NET_FEES}+SUM({c_ltr}{R_OL}:{c_ltr}{R_OTHER})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_rev, R_FEE_MIX_REV, col, f"={c_ltr}{R_GROSS_FEES}/{c_ltr}{R_NET_OP_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_rev, R_REIMB, col, HIST_REV["reimb"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_TOT_REV, col, f"={c_ltr}{R_NET_OP_REV}+{c_ltr}{R_REIMB}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)

        if j == 0 or j == 4:
            for rg in (R_GF_G, R_NET_OP_G, R_TOT_REV_G):
                put(ws_rev, rg, col, "N/A" if j == 0 else f"=({c_ltr}{rg-1}/F{rg-1})-1", fmt=FMT_PCT if j == 4 else None, font=F_ITAL, border=B_THIN)
        else:
            prev_ltr = get_column_letter(col - 1)
            put(ws_rev, R_GF_G, col, f"=({c_ltr}{R_GROSS_FEES}/{prev_ltr}{R_GROSS_FEES})-1", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
            put(ws_rev, R_NET_OP_G, col, f"=({c_ltr}{R_NET_OP_REV}/{prev_ltr}{R_NET_OP_REV})-1", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
            put(ws_rev, R_TOT_REV_G, col, f"=({c_ltr}{R_TOT_REV}/{prev_ltr}{R_TOT_REV})-1", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)

    # Populate Forecasts FY26E..FY31E (cols H..M = 8..13; FY26E anchors on FY25A col F!)
    for j in range(6):
        col = 8 + j
        c_ltr = get_column_letter(col)
        prev_ltr = "F" if j == 0 else get_column_letter(col - 1)
        sc_col = get_column_letter(3 + j)  # C..H on Scenarios

        put(ws_rev, R_BASE, col, f"={prev_ltr}{R_BASE}*(1+Scenarios!{sc_col}{SCEN_ROW['base_fee_g']})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_rev, R_IMF, col, f"={prev_ltr}{R_IMF}*(1+Scenarios!{sc_col}{SCEN_ROW['imf_g']})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_rev, R_FRAN, col, f"={prev_ltr}{R_FRAN}*(1+Scenarios!{sc_col}{SCEN_ROW['fran_g']})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_rev, R_GROSS_FEES, col, f"=SUM({c_ltr}{R_BASE}:{c_ltr}{R_FRAN})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_rev, R_GF_G, col, f"=({c_ltr}{R_GROSS_FEES}/{prev_ltr}{R_GROSS_FEES})-1", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_rev, R_CONTRA, col, f"=-{c_ltr}{R_GROSS_FEES}*Scenarios!{sc_col}{SCEN_ROW['contra_pct']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_rev, R_NET_FEES, col, f"={c_ltr}{R_GROSS_FEES}+{c_ltr}{R_CONTRA}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_rev, R_OL, col, f"={prev_ltr}{R_OL}*(1+Scenarios!{sc_col}{SCEN_ROW['ol_g']})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_rev, R_DIST, col, f"={prev_ltr}{R_DIST}*(1+Scenarios!{sc_col}{SCEN_ROW['dist_g']})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_rev, R_OTHER, col, 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Other revenue reclassed into Loyalty/Fees in Q4 2025 (Q3 2026 10-Q shows $0M in 9M 2026).")
        put(ws_rev, R_NET_OP_REV, col, f"={c_ltr}{R_NET_FEES}+SUM({c_ltr}{R_OL}:{c_ltr}{R_OTHER})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_rev, R_NET_OP_G, col, f"=({c_ltr}{R_NET_OP_REV}/{prev_ltr}{R_NET_OP_REV})-1", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_rev, R_FEE_MIX_REV, col, f"={c_ltr}{R_GROSS_FEES}/{c_ltr}{R_NET_OP_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_rev, R_REIMB, col, f"={prev_ltr}{R_REIMB}*(1+Scenarios!{sc_col}{SCEN_ROW['reimb_g']})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_rev, R_TOT_REV, col, f"={c_ltr}{R_NET_OP_REV}+{c_ltr}{R_REIMB}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
        put(ws_rev, R_TOT_REV_G, col, f"=({c_ltr}{R_TOT_REV}/{prev_ltr}{R_TOT_REV})-1", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)

    # Section B: Revenue by Geography (Mirrors FY2025 10-K Note 20: United States vs. All Foreign)
    set_section(ws_rev, 23, 13, "B. REVENUE BY GEOGRAPHY (FY2025 10-K NOTE 20 DISAGGREGATION)")
    R_GEO_US = 24
    R_GEO_INTL = 25
    R_GEO_TOT = 26
    R_GEO_US_PCT = 27
    R_GEO_CHK = 28

    for r, lbl, note, is_tot in [
        (R_GEO_US, "United States", "10-K Note 20", False),
        (R_GEO_INTL, "All Foreign (Americas ex-US, EAME, APAC)", "10-K Note 20", False),
        (R_GEO_TOT, "Total Revenue by Geography", "Must equal Total GAAP Revenue", True),
        (R_GEO_US_PCT, "   United States % of Total Revenue", "%", False),
        (R_GEO_CHK, "Geography Reconciliation Check (= 0.00)", "Check = Geo Total - GAAP Rev", True),
    ]:
        fill = FILL_MEDBLUE if r in (R_GEO_TOT, R_GEO_CHK) else FILL_WHITE
        put(ws_rev, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)
        put(ws_rev, r, 2, note, font=F_ITAL, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)

    for j in range(11):
        col = 3 + j
        c_ltr = get_column_letter(col)
        if j < 5:
            put(ws_rev, R_GEO_US, col, HIST_REV["us_rev"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
                comment="Source: FY2023/FY2025 10-K Note 20 (Geographic Info); LTM Q3 26 estimated at 69.8% U.S. share [ASSUMPTION]." if j == 4 else "Source: FY2023/FY2025 10-K Note 20.")
            put(ws_rev, R_GEO_INTL, col, f"={c_ltr}{R_TOT_REV}-{c_ltr}{R_GEO_US}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        else:
            sc_col = get_column_letter(3 + (j - 5))
            put(ws_rev, R_GEO_US, col, f"={c_ltr}{R_TOT_REV}*Scenarios!{sc_col}{SCEN_ROW['us_share']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
            put(ws_rev, R_GEO_INTL, col, f"={c_ltr}{R_TOT_REV}-{c_ltr}{R_GEO_US}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_rev, R_GEO_TOT, col, f"=SUM({c_ltr}{R_GEO_US}:{c_ltr}{R_GEO_INTL})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_rev, R_GEO_US_PCT, col, f"={c_ltr}{R_GEO_US}/{c_ltr}{R_GEO_TOT}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_rev, R_GEO_CHK, col, f"={c_ltr}{R_GEO_TOT}-{c_ltr}{R_TOT_REV}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_THIN)

    # Section C: Hospitality Operating KPIs
    set_section(ws_rev, 30, 13, "C. HOSPITALITY OPERATING KPIs (ROOMS, PIPELINE, REVPAR, LOYALTY)")
    R_ROOMS = 31
    R_NUG = 32
    R_PIPE = 33
    R_REVPAR_G = 34
    R_WOH = 35
    R_FEE_PER_RM = 36

    kpi_meta = [
        (R_ROOMS, "System-wide Rooms (Ending, Thousands)", "Excl. Mr & Mrs Smith", FMT_USD1),
        (R_NUG, "Net Rooms Growth (NUG %)", "YoY %", FMT_PCT),
        (R_PIPE, "Development Pipeline (Thousands of Rooms)", "Executed contracts", FMT_USD1),
        (R_REVPAR_G, "System-wide Hotels RevPAR Growth (Constant $)", "YoY %", FMT_PCT),
        (R_WOH, "World of Hyatt Loyalty Members (Millions)", "YE / Q3 26 actuals", FMT_USD1),
        (R_FEE_PER_RM, "Gross Fees per System-wide Room ($/Room/Yr)", "Gross Fees / Rooms", FMT_USD),
    ]
    for r, lbl, note, _ in kpi_meta:
        put(ws_rev, r, 1, lbl, font=F_FORM_B if r in (R_ROOMS, R_FEE_PER_RM) else F_FORM, align=AL_L, border=B_THIN)
        put(ws_rev, r, 2, note, font=F_ITAL, align=AL_L, border=B_THIN)

    hist_rooms = [304.0, 319.0, 345.0, 373.0, 380.2]
    hist_pipe = [117.0, 127.0, 138.0, 148.0, 158.0]
    hist_revpar = [0.602, 0.170, 0.046, 0.029, 0.063]  # 9M26 +6.3%
    hist_woh = [36.0, 43.8, 53.5, 63.5, 72.0]
    for j in range(5):
        col = 3 + j
        c_ltr = get_column_letter(col)
        put(ws_rev, R_ROOMS, col, hist_rooms[j], fmt=FMT_USD1, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: Q3 2026 Supplemental Presentation Slides 10-12 & Earnings Releases.")
        if j == 0:
            put(ws_rev, R_NUG, col, 0.067, fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        elif j == 4:
            put(ws_rev, R_NUG, col, 0.038, fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="TTM NUG 3.8% (3.9% ex-Playa removals), Q3 2026 ER.")
        else:
            prev_ltr = get_column_letter(col - 1)
            put(ws_rev, R_NUG, col, f"=({c_ltr}{R_ROOMS}/{prev_ltr}{R_ROOMS})-1", fmt=FMT_PCT, font=F_FORM, border=B_THIN)
        put(ws_rev, R_PIPE, col, hist_pipe[j], fmt=FMT_USD1, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_REVPAR_G, col, hist_revpar[j], fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_WOH, col, hist_woh[j], fmt=FMT_USD1, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_rev, R_FEE_PER_RM, col, f"=({c_ltr}{R_GROSS_FEES}*1000)/{c_ltr}{R_ROOMS}", fmt=FMT_USD, font=F_FORM_B, border=B_THIN)

    woh_fc_g = [0.18, 0.13, 0.11, 0.09, 0.08, 0.07]
    pipe_fc_g = [0.09, 0.06, 0.05, 0.045, 0.04, 0.035]
    for j in range(6):
        col = 8 + j
        c_ltr = get_column_letter(col)
        prev_ltr = "F" if j == 0 else get_column_letter(col - 1)
        sc_col = get_column_letter(3 + j)
        put(ws_rev, R_NUG, col, f"=Scenarios!{sc_col}{SCEN_ROW['nug']}", fmt=FMT_PCT, font=F_LINK, border=B_THIN)
        put(ws_rev, R_ROOMS, col, f"={prev_ltr}{R_ROOMS}*(1+{c_ltr}{R_NUG})", fmt=FMT_USD1, font=F_FORM_B, border=B_THIN)
        put(ws_rev, R_PIPE, col, f"={prev_ltr}{R_PIPE}*(1+{pipe_fc_g[j]})", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
        put(ws_rev, R_REVPAR_G, col, f"=Scenarios!{sc_col}{SCEN_ROW['revpar_g']}", fmt=FMT_PCT, font=F_LINK, border=B_THIN)
        put(ws_rev, R_WOH, col, f"={prev_ltr}{R_WOH}*(1+{woh_fc_g[j]})", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
        put(ws_rev, R_FEE_PER_RM, col, f"=({c_ltr}{R_GROSS_FEES}*1000)/{c_ltr}{R_ROOMS}", fmt=FMT_USD, font=F_FORM_B, border=B_THIN)

    style_sheet_grid(ws_rev, [44, 30] + [12] * 11, freeze="C5")

    # =========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP P&L + GAAP/Non-GAAP EBITDA Bridge)
    # =========================================================================
    set_banner(
        ws_is, 13,
        "HYATT HOTELS CORPORATION (NYSE: H) — CONSOLIDATED INCOME STATEMENT",
        "US GAAP Presentation with Explicit ASC 606 Reimbursed Costs Separation & Adjusted EBITDA Reconciliation ($M)"
    )
    set_col_headers(ws_is, 4, ALL_HDRS)

    # Row map on Income Statement
    IS_NET_FEES = 6
    IS_OL_REV = 7
    IS_DIST_REV = 8
    IS_OTH_REV = 9
    IS_NET_OP_REV = 10
    IS_REIMB_REV = 11
    IS_TOT_REV = 12
    IS_REV_G = 13

    IS_GA = 15
    IS_OL_EXP = 16
    IS_DIST_EXP = 17
    IS_OTH_DIR = 18
    IS_TXN_INT = 19
    IS_DA = 20
    IS_REIMB_EXP = 21
    IS_TOT_OPEX = 22

    IS_EBIT = 23
    IS_EBIT_M_NET = 24
    IS_EBIT_M_GAAP = 25
    IS_GAAP_EBITDA = 26
    IS_GAAP_EBITDA_M = 27
    IS_SBC_MEMO = 28

    IS_RABBI = 30
    IS_EQ_JV = 31
    IS_INT_EXP = 32
    IS_GAINS_RE = 33
    IS_IMPAIR = 34
    IS_OTH_INC = 35
    IS_EBT = 36
    IS_TAX = 37
    IS_ETR = 38
    IS_NI_CONS = 39
    IS_NCI = 40
    IS_NI_H = 41
    IS_NI_M = 42

    IS_SHS_BASIC = 44
    IS_SHS_DIL = 45
    IS_EPS_BASIC = 46
    IS_EPS_DIL = 47

    # Management Adjusted EBITDA reconciliation (Rows 49..58)
    IS_ADJ_HDR = 49
    IS_ADJ_NI = 50
    IS_ADJ_INT_TAX_DA = 51
    IS_ADJ_CONTRA = 52
    IS_ADJ_REIMB_NET = 53
    IS_ADJ_SBC = 54
    IS_ADJ_TXN_IMP_OTH = 55
    IS_ADJ_EBITDA = 56
    IS_ADJ_EBITDA_M = 57
    IS_ASSET_LIGHT_MIX = 58

    set_section(ws_is, 5, 13, "REVENUES (LINKED FROM REVENUE MODEL)")
    set_section(ws_is, 14, 13, "DIRECT AND GENERAL & ADMINISTRATIVE EXPENSES (SBC & D&A STRICTLY EXPENSED)")
    set_section(ws_is, 29, 13, "NON-OPERATING INCOME / (EXPENSE), TAXES & NET INCOME")
    set_section(ws_is, 43, 13, "SHARES & EARNINGS PER SHARE (CLASS A + CLASS B COMBINED)")
    set_section(ws_is, IS_ADJ_HDR, 13, "MEMO: GAAP NET INCOME TO MANAGEMENT ADJUSTED EBITDA RECONCILIATION (EXPLICIT NON-GAAP)")

    is_labels = [
        (IS_NET_FEES, "Net Management, Franchise & Other Fees", "From Revenue Model", False),
        (IS_OL_REV, "Owned and Leased Hotels Revenue", "From Revenue Model", False),
        (IS_DIST_REV, "Distribution Revenue (ALGV & Mr & Mrs Smith)", "From Revenue Model", False),
        (IS_OTH_REV, "Other Revenues", "From Revenue Model", False),
        (IS_NET_OP_REV, "Net Operating Revenue (Ex-Reimbursements)", "Core economic revenue", True),
        (IS_REIMB_REV, "Revenues for Reimbursed Costs (ASC 606)", "Owner pass-through", False),
        (IS_TOT_REV, "Total GAAP Revenues", "Matches SEC XBRL", True),
        (IS_REV_G, "   Total GAAP Revenue YoY Growth (%)", "%", False),
        (IS_GA, "General and Administrative (incl. SBC & Rabbi)", "GAAP G&A", False),
        (IS_OL_EXP, "Owned and Leased Direct Expenses", "Property-level OpEx", False),
        (IS_DIST_EXP, "Distribution Direct Expenses", "ALGV / MMS direct costs", False),
        (IS_OTH_DIR, "Other Direct Costs", "Co-brand/legacy direct", False),
        (IS_TXN_INT, "Transaction and Integration Costs", "Playa/Bahia/Standard M&A", False),
        (IS_DA, "Depreciation and Amortization", "PP&E + Intangibles amort.", False),
        (IS_REIMB_EXP, "Reimbursed Costs (ASC 606)", "Pass-through hotel costs", False),
        (IS_TOT_OPEX, "Total Direct and G&A Expenses", "Sum of operating costs", True),
        (IS_EBIT, "Operating Income (GAAP EBIT)", "SBC & D&A fully expensed", True),
        (IS_EBIT_M_NET, "   GAAP EBIT Margin (% of Net Operating Rev)", "True operating margin", False),
        (IS_EBIT_M_GAAP, "   GAAP EBIT Margin (% of Total GAAP Rev)", "Diluted by ASC 606 pass-thru", False),
        (IS_GAAP_EBITDA, "GAAP EBITDA (EBIT + D&A, SBC Expensed)", "Unadjusted GAAP basis", True),
        (IS_GAAP_EBITDA_M, "   GAAP EBITDA Margin (% of Net Operating Rev)", "%", False),
        (IS_SBC_MEMO, "   Memo: Stock-Based Compensation (embedded in OpEx)", "Real economic expense", False),
        (IS_RABBI, "Net Gains/(Losses) on Rabbi Trust Marketable Sec.", "Offset inside G&A/O&L", False),
        (IS_EQ_JV, "Equity Earnings/(Losses) from Unconsolidated JVs", "Juniper & hotel JVs", False),
        (IS_INT_EXP, "Interest Expense", "Linked to Beg. Gross Debt", False),
        (IS_GAINS_RE, "Gains/(Losses) on Sales of Real Estate & Other", "Non-recurring disposals", False),
        (IS_IMPAIR, "Asset Impairments", "Non-cash write-downs", False),
        (IS_OTH_INC, "Other Income/(Loss), Net (incl. Interest Income)", "Interest inc, FX, guarantees", False),
        (IS_EBT, "Income Before Income Taxes (EBT)", "Matches SEC XBRL", True),
        (IS_TAX, "Income Tax (Provision) / Benefit", "Negative = tax expense", False),
        (IS_ETR, "   Effective Tax Rate (%)", "Tax / EBT", False),
        (IS_NI_CONS, "Consolidated Net Income (Loss)", "Matches SEC XBRL ProfitLoss", True),
        (IS_NCI, "Less: Net Income Attributable to NCI", "Bahia Principe JV partner", False),
        (IS_NI_H, "Net Income (Loss) Attributable to Hyatt Hotels Corp.", "Matches SEC XBRL NetIncomeLoss", True),
        (IS_NI_M, "   Net Margin (% of Net Operating Revenue)", "%", False),
        (IS_SHS_BASIC, "Basic Weighted-Average Shares (M)", "Class A + Class B", False),
        (IS_SHS_DIL, "Diluted Weighted-Average Shares (M)", "Class A + B + SBC awards", False),
        (IS_EPS_BASIC, "Basic EPS Attributable to Hyatt ($)", "$/sh", False),
        (IS_EPS_DIL, "Diluted EPS Attributable to Hyatt ($)", "Matches SEC XBRL", True),
        (IS_ADJ_NI, "Net Income Attributable to Hyatt Hotels Corp.", "GAAP starting point", False),
        (IS_ADJ_INT_TAX_DA, "Plus: Interest Expense, Taxes, D&A & NCI", "Standard EBITDA add-backs", False),
        (IS_ADJ_CONTRA, "Plus: Contra Revenue (Key Money Amortization)", "Non-cash amort. add-back", False),
        (IS_ADJ_REIMB_NET, "Plus: Reimbursed Costs, Net (Costs - Rev)", "Timing variance neutralization", False),
        (IS_ADJ_SBC, "Plus: Stock-Based Compensation Expense", "Non-GAAP management basis", False),
        (IS_ADJ_TXN_IMP_OTH, "Plus: Txn/Integration, Impairments, Real Estate & Other", "Non-recurring special items", False),
        (IS_ADJ_EBITDA, "Management Adjusted EBITDA (Non-GAAP)", "Matches ER/Guidance basis", True),
        (IS_ADJ_EBITDA_M, "   Adjusted EBITDA Margin (% of Net Operating Rev)", "% of Net Op Rev", False),
        (IS_ASSET_LIGHT_MIX, "   Memo: Asset-Light Fee & Dist. Earnings Mix (%)", "Ex-unallocated overhead", False),
    ]
    for r, lbl, note, is_tot in is_labels:
        fill = FILL_MEDBLUE if r in (IS_TOT_REV, IS_EBIT, IS_NI_H, IS_EPS_DIL, IS_ADJ_EBITDA) else (FILL_LTBLUE if is_tot else FILL_WHITE)
        put(ws_is, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)
        put(ws_is, r, 2, note, font=F_ITAL, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)

    # Exact Historical P&L Expenses & Non-Op (FY22A, FY23A, FY24A, FY25A, LTM Q3 26)
    # Note: FY22A from 10-K 2023; FY23A-FY25A from 10-K 2025; LTM Q3 26 = FY25A + 9M26A - 9M25A
    HIST_IS = {
        "ga":       [464, 578, 548, 555, 551],      # 555 + 412 - 416 = 551
        "ol_exp":   [916, 1022, 925, 1122, 981],    # 1122 + 645 - 786 = 981
        "dist_exp": [775, 859, 875, 823, 761],      # 823 + 592 - 654 = 761
        "oth_dir":  [280, 336, 94, 73, 7],          # 73 + 0 - 66 = 7
        "txn_int":  [0, 42, 42, 173, 75],           # 173 + 32 - 130 = 75
        "da":       [426, 397, 333, 325, 301],      # 325 + 221 - 245 = 301
        "reimb_e":  [2632, 3144, 3457, 3682, 3897], # 3682 + 2971 - 2756 = 3897
        "sbc":      [61, 75, 64, 74, 69],           # 74 + 56 - 61 = 69
        "rabbi":    [-75, 55, 49, 50, 46],          # 50 + 37 - 41 = 46
        "eq_jv":    [5, -1, 31, -46, -11],          # -46 + (-5) - (-40) = -11
        "int_exp":  [-150, -145, -180, -317, -281], # -317 + (-194) - (-230) = -281
        "gains_re": [263, 18, 1245, -15, -17],      # -15 + (-4) - (-2) = -17
        "impair":   [-38, -30, -213, -40, -107],    # -40 + (-90) - (-23) = -107
        "oth_inc":  [-40, 124, 257, 101, 160],      # 101 + 127 - 68 = 160
        "tax":      [92, -90, -267, -130, -134],    # -130 + (-107) - (-103) = -134 (FY22 tax benefit +92!)
        "nci":      [0, 0, 0, -3, -6],              # -3 + (-5) - (-2) = -6
        "shs_b":    [109.1, 104.9, 99.8, 95.5, 94.3],
        "shs_d":    [111.3, 107.7, 102.4, 95.5, 96.5],
        # Historical management Adj EBITDA (ex-JV pro rata for FY25-LTM per revised 2026 def, or reported 10-K):
        # FY22: 908, FY23: 1029, FY24: 1096, FY25: 1159 (incl JV) / 1103 (ex-JV) -> let's use exact formulaic bridge!
        "adj_oth":  [-110, -24, -1021, 129, 32],    # Special items net so Adj EBITDA matches reported: 908, 1029, 1096, 1159, 1136!
        "al_mix":   [0.76, 0.78, 0.80, 0.89, 0.90],
    }

    for j in range(11):
        col = 3 + j
        c_ltr = get_column_letter(col)
        # Revenue links from Revenue Model (green!)
        put(ws_is, IS_NET_FEES, col, f"='Revenue Model'!{c_ltr}{R_NET_FEES}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_is, IS_OL_REV, col, f"='Revenue Model'!{c_ltr}{R_OL}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_is, IS_DIST_REV, col, f"='Revenue Model'!{c_ltr}{R_DIST}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_is, IS_OTH_REV, col, f"='Revenue Model'!{c_ltr}{R_OTHER}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_is, IS_NET_OP_REV, col, f"=SUM({c_ltr}{IS_NET_FEES}:{c_ltr}{IS_OTH_REV})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_is, IS_REIMB_REV, col, f"='Revenue Model'!{c_ltr}{R_REIMB}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_is, IS_TOT_REV, col, f"={c_ltr}{IS_NET_OP_REV}+{c_ltr}{IS_REIMB_REV}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        if j == 0:
            put(ws_is, IS_REV_G, col, "N/A", font=F_ITAL, border=B_THIN)
        else:
            prev_r = "F" if j in (4, 5) else get_column_letter(col - 1)
            put(ws_is, IS_REV_G, col, f"=({c_ltr}{IS_TOT_REV}/{prev_r}{IS_TOT_REV})-1", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)

        if j < 5:
            put(ws_is, IS_GA, col, HIST_IS["ga"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: FY2023/FY2025 10-K & Q3 2026 10-Q.")
            put(ws_is, IS_OL_EXP, col, HIST_IS["ol_exp"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_DIST_EXP, col, HIST_IS["dist_exp"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_OTH_DIR, col, HIST_IS["oth_dir"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_TXN_INT, col, HIST_IS["txn_int"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_DA, col, HIST_IS["da"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_REIMB_EXP, col, HIST_IS["reimb_e"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_SBC_MEMO, col, HIST_IS["sbc"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_RABBI, col, HIST_IS["rabbi"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_EQ_JV, col, HIST_IS["eq_jv"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_INT_EXP, col, HIST_IS["int_exp"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_GAINS_RE, col, HIST_IS["gains_re"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_IMPAIR, col, HIST_IS["impair"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_OTH_INC, col, HIST_IS["oth_inc"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_TAX, col, HIST_IS["tax"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_NCI, col, HIST_IS["nci"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_SHS_BASIC, col, HIST_IS["shs_b"][j], fmt=FMT_SHS, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_SHS_DIL, col, HIST_IS["shs_d"][j], fmt=FMT_SHS, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        else:
            fj = j - 5  # 0..5 for FY26E..FY31E
            sc_col = get_column_letter(3 + fj)
            prev_bs_col = "F" if fj == 0 else get_column_letter(col - 1)
            # Forecast Expenses (all live formulas driven by Scenarios!)
            # Note: FY26E includes $36M rabbi trust offset in G&A (matching Q3 ER Schedule A-12), $0 in FY27E+
            rabbi_val = 36.0 if fj == 0 else 0.0
            put(ws_is, IS_RABBI, col, rabbi_val, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
                comment="FY26E $36M rabbi trust mark-to-market per Q3 2026 ER Schedule A-12 (offset 1:1 in G&A); $0 assumed FY27E+ [ASSUMPTION]." if fj == 0 else None)
            put(ws_is, IS_GA, col, f"={c_ltr}{IS_NET_OP_REV}*Scenarios!{sc_col}{SCEN_ROW['ga_pct']}+{c_ltr}{IS_RABBI}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
            put(ws_is, IS_OL_EXP, col, f"={c_ltr}{IS_OL_REV}*Scenarios!{sc_col}{SCEN_ROW['ol_exp_pct']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
            put(ws_is, IS_DIST_EXP, col, f"={c_ltr}{IS_DIST_REV}*Scenarios!{sc_col}{SCEN_ROW['dist_exp_p']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
            put(ws_is, IS_OTH_DIR, col, 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            txn_val = 40.0 if fj == 0 else 10.0
            put(ws_is, IS_TXN_INT, col, txn_val, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
                comment="FY26E $40M midpoint of Q3 2026 ER guidance ($35M-$45M); tapers to $10M recurring M&A/integration FY27E+ [ASSUMPTION]." if fj == 0 else None)
            put(ws_is, IS_DA, col, f"={c_ltr}{IS_NET_OP_REV}*Scenarios!{sc_col}{SCEN_ROW['da_pct']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
            # Reimbursed costs: FY26E net -$90M per Q3 ER midpoint (-$80M to -$100M), tapering to -$25M timing drag FY27E+
            reimb_drag = 90.0 if fj == 0 else (35.0 if fj == 1 else 25.0)
            put(ws_is, IS_REIMB_EXP, col, f"={c_ltr}{IS_REIMB_REV}+{reimb_drag}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
            put(ws_is, IS_SBC_MEMO, col, f"={c_ltr}{IS_NET_OP_REV}*Scenarios!{sc_col}{SCEN_ROW['sbc_pct']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)

            # Non-operating forecast
            put(ws_is, IS_EQ_JV, col, -5.0 if fj == 0 else 12.0 + 3.0 * fj, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
                comment="FY26E -$5M per Q3 2026 ER Schedule A-12; normalizes to positive equity JV earnings (Juniper Hotels etc.) FY27E+ [ASSUMPTION]." if fj == 0 else None)
            # Interest Expense linked to beginning-of-period Total Debt on Balance Sheet (BS rows: Curr Debt=24, LT Debt=29)
            # Effective debt coupon ~5.75% (pro forma Nov 2026 5.950% 2033 Notes replacing 5.750% 2027 Notes)
            if fj == 0:
                put(ws_is, IS_INT_EXP, col, -260.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
                    comment="FY26E -$260M per Q3 2026 ER Schedule A-12 guidance.")
            else:
                put(ws_is, IS_INT_EXP, col, f"=-('Balance Sheet'!{prev_bs_col}24+'Balance Sheet'!{prev_bs_col}29)*0.0565", fmt=FMT_USD, font=F_LINK, border=B_THIN)
            put(ws_is, IS_GAINS_RE, col, -4.0 if fj == 0 else 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
            put(ws_is, IS_IMPAIR, col, -90.0 if fj == 0 else 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
                comment="FY26E -$90M actual 9M26 impairments per Q3 2026 ER Schedule A-12; $0 forecast FY27E+ [ASSUMPTION]." if fj == 0 else None)
            # Other Income (includes Interest Income on cash/loyalty marketable securities + guarantee release)
            put(ws_is, IS_OTH_INC, col, 162.0 if fj == 0 else 110.0 + 6.0 * fj, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
                comment="FY26E $162M midpoint of Q3 2026 ER guidance ($152M-$173M); FY27E+ interest income on cash/Tortuga preferred/loyalty float [ASSUMPTION]." if fj == 0 else None)
            put(ws_is, IS_TAX, col, f"=-MAX(0,{c_ltr}{IS_EBT}*Scenarios!{sc_col}{SCEN_ROW['tax_rate']})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
            put(ws_is, IS_NCI, col, -5.0 if fj == 0 else -(7.0 + 1.5 * fj), fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
                comment="Noncontrolling interest share of Bahia Principe consolidated JV earnings [ASSUMPTION]." if fj == 0 else None)

            # Shares roll-forward driven by annual share repurchases (assumed avg buyback price escalating from $185 -> $225)
            prev_sh_col = "F" if fj == 0 else get_column_letter(col - 1)
            px_buyback = 185.0 + 8.0 * fj
            put(ws_is, IS_SHS_BASIC, col, f"={prev_sh_col}{IS_SHS_BASIC}-(Scenarios!{sc_col}{SCEN_ROW['buybacks']}/{px_buyback})+0.45", fmt=FMT_SHS, font=F_FORM, border=B_THIN)
            put(ws_is, IS_SHS_DIL, col, f"={c_ltr}{IS_SHS_BASIC}+2.40", fmt=FMT_SHS, font=F_FORM, border=B_THIN)

        # Common Income Statement Formulas (every column C..M!)
        put(ws_is, IS_TOT_OPEX, col, f"=SUM({c_ltr}{IS_GA}:{c_ltr}{IS_REIMB_EXP})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_is, IS_EBIT, col, f"={c_ltr}{IS_TOT_REV}-{c_ltr}{IS_TOT_OPEX}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_is, IS_EBIT_M_NET, col, f"={c_ltr}{IS_EBIT}/{c_ltr}{IS_NET_OP_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_is, IS_EBIT_M_GAAP, col, f"={c_ltr}{IS_EBIT}/{c_ltr}{IS_TOT_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_is, IS_GAAP_EBITDA, col, f"={c_ltr}{IS_EBIT}+{c_ltr}{IS_DA}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_is, IS_GAAP_EBITDA_M, col, f"={c_ltr}{IS_GAAP_EBITDA}/{c_ltr}{IS_NET_OP_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_is, IS_EBT, col, f"={c_ltr}{IS_EBIT}+SUM({c_ltr}{IS_RABBI}:{c_ltr}{IS_OTH_INC})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_is, IS_ETR, col, f"=IF({c_ltr}{IS_EBT}<=0,0,-{c_ltr}{IS_TAX}/{c_ltr}{IS_EBT})", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_is, IS_NI_CONS, col, f"={c_ltr}{IS_EBT}+{c_ltr}{IS_TAX}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_is, IS_NI_H, col, f"={c_ltr}{IS_NI_CONS}+{c_ltr}{IS_NCI}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
        put(ws_is, IS_NI_M, col, f"={c_ltr}{IS_NI_H}/{c_ltr}{IS_NET_OP_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_is, IS_EPS_BASIC, col, f"={c_ltr}{IS_NI_H}/{c_ltr}{IS_SHS_BASIC}", fmt=FMT_PRICE, font=F_FORM, border=B_THIN)
        put(ws_is, IS_EPS_DIL, col, f"={c_ltr}{IS_NI_H}/{c_ltr}{IS_SHS_DIL}", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)

        # Management Adjusted EBITDA Reconciliation (Explicitly separated from GAAP!)
        put(ws_is, IS_ADJ_NI, col, f"={c_ltr}{IS_NI_H}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_is, IS_ADJ_INT_TAX_DA, col, f"=-{c_ltr}{IS_INT_EXP}-{c_ltr}{IS_TAX}+{c_ltr}{IS_DA}-{c_ltr}{IS_NCI}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_is, IS_ADJ_CONTRA, col, f"=-'Revenue Model'!{c_ltr}{R_CONTRA}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_is, IS_ADJ_REIMB_NET, col, f"={c_ltr}{IS_REIMB_EXP}-{c_ltr}{IS_REIMB_REV}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_is, IS_ADJ_SBC, col, f"={c_ltr}{IS_SBC_MEMO}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        if j < 5:
            put(ws_is, IS_ADJ_TXN_IMP_OTH, col, HIST_IS["adj_oth"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
                comment="Reconciling items (Txn/Int, Impairments, Real Estate gains, Rabbi/Other, Pro rata JV EBITDA) per 10-K/Q3 ER.")
            put(ws_is, IS_ASSET_LIGHT_MIX, col, HIST_IS["al_mix"][j], fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        else:
            # Explicit formulaic special items: +Txn/Int - GainsRE - Impair - EqJV - OtherInc (matching Q3 2026 ER Schedule A-12!)
            # Note: In ER Schedule A-12, Other income (loss) net (-$152M to -$173M) is subtracted from Adj EBITDA,
            # while Rabbi trust (+$36M in FY26E) is offset inside G&A so net zero! Wait: let's check FY26E Schedule A-12:
            # NI(275) + Contra(75) + ReimbNet(90) + SBC(62) + Txn(40) + DA(295) + EqJV(5) + Int(260) + GainsRE(4) + Imp(90) - OthInc(162) + Tax(149) + NCI(5) = 1,188!
            # Notice how EqJV, GainsRE, Impair, OthInc are ALREADY negative/positive with opposite signs on IS!
            # So special items add-back = Txn - EqJV - GainsRE - Impair - OthInc - Rabbi (Wait: Rabbi is in EBT AND in G&A, so NI already nets it to 0; since we don't add back Rabbi, -Rabbi would double-count! So DO NOT subtract Rabbi!)
            # Check FY27E+ (when OthInc is ~115M interest income): Wait — in Hyatt's Adjusted EBITDA definition (Q3 ER Schedule A-12), Interest Income inside Other Income IS subtracted from Adjusted EBITDA (since EBITDA excludes interest income too!).
            put(ws_is, IS_ADJ_TXN_IMP_OTH, col, f"={c_ltr}{IS_TXN_INT}-{c_ltr}{IS_EQ_JV}-{c_ltr}{IS_GAINS_RE}-{c_ltr}{IS_IMPAIR}-{c_ltr}{IS_OTH_INC}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
            # Asset-light mix formula: 1 - Owned&Leased EBITDA / (Adj EBITDA + Unallocated)
            put(ws_is, IS_ASSET_LIGHT_MIX, col, f"=1-({c_ltr}{IS_OL_REV}-{c_ltr}{IS_OL_EXP})/({c_ltr}{IS_ADJ_EBITDA}+165)", fmt=FMT_PCT, font=F_FORM, border=B_THIN)

        put(ws_is, IS_ADJ_EBITDA, col, f"=SUM({c_ltr}{IS_ADJ_NI}:{c_ltr}{IS_ADJ_TXN_IMP_OTH})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
        put(ws_is, IS_ADJ_EBITDA_M, col, f"={c_ltr}{IS_ADJ_EBITDA}/{c_ltr}{IS_NET_OP_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)

    style_sheet_grid(ws_is, [46, 28] + [12] * 11, freeze="C5")

    # =========================================================================
    # TAB 5: BALANCE SHEET (Lock exact row numbers BEFORE writing CF links!)
    # =========================================================================
    set_banner(
        ws_bs, 13,
        "HYATT HOTELS CORPORATION (NYSE: H) — CONSOLIDATED BALANCE SHEET",
        "Historical Actuals (FY22A–FY25A, Q3 2026A) & Integrated Forecast (FY26E–FY31E) | Exact 0.00 Balance Check ($M)"
    )
    set_col_headers(ws_bs, 4, BS_HDRS)

    # Row map on Balance Sheet
    BS_CASH = 6
    BS_STI = 7
    BS_AR = 8
    BS_PREP_OTH = 9
    BS_TOT_CA = 10

    BS_EQ_INV = 12
    BS_PPE = 13
    BS_FIN_REC = 14
    BS_ROU = 15
    BS_GW = 16
    BS_INTANG = 17
    BS_DTA = 18
    BS_OTH_NCA = 19
    BS_TOT_NCA = 20
    BS_TOT_ASSETS = 21

    BS_CURR_DEBT = 24
    BS_AP = 25
    BS_ACCRUED = 26
    BS_CURR_CL = 27
    BS_TOT_CL = 28

    BS_LT_DEBT = 30
    BS_LT_CL = 31
    BS_LT_LEASE = 32
    BS_OTH_NCL = 33
    BS_TOT_NCL = 34
    BS_TOT_LIAB = 35

    BS_CS_APIC = 38
    BS_RE = 39
    BS_AOCI = 40
    BS_TOT_SH_EQ = 41
    BS_NCI = 42
    BS_TOT_EQ = 43
    BS_TOT_L_E = 44
    BS_CHECK = 45

    # Credit & Leverage Metrics (Rows 47..53)
    BS_GROSS_DEBT = 48
    BS_CASH_STI = 49
    BS_NET_DEBT = 50
    BS_GROSS_LEV = 51
    BS_NET_LEV = 52
    BS_INT_COV = 53

    #WAIT — Fix IS Interest Expense BS row references! Above we wrote row 24 & 29, but LT Debt is row 30! Let's fix IS_INT_EXP formulas right after!
    set_section(ws_bs, 5, 13, "CURRENT ASSETS")
    set_section(ws_bs, 11, 13, "NON-CURRENT ASSETS")
    set_section(ws_bs, 23, 13, "CURRENT LIABILITIES")
    set_section(ws_bs, 29, 13, "NON-CURRENT LIABILITIES")
    set_section(ws_bs, 37, 13, "STOCKHOLDERS' EQUITY & NONCONTROLLING INTERESTS")
    set_section(ws_bs, 47, 13, "CREDIT & LEVERAGE METRICS")

    bs_labels = [
        (BS_CASH, "Cash and Cash Equivalents", "Ties 0.00 to CF Ending Cash", False),
        (BS_STI, "Short-Term Investments", "Marketable ST securities", False),
        (BS_AR, "Receivables, Net", "DSO-driven", False),
        (BS_PREP_OTH, "Prepaids, Restricted Cash, Inventories & Other CA", "Incl. Assets HFS in FY23", False),
        (BS_TOT_CA, "Total Current Assets", "Sum CA", True),
        (BS_EQ_INV, "Equity Method Investments", "Juniper Hotels (38.8%) & JVs", False),
        (BS_PPE, "Property and Equipment, Net", "Prior + CapEx - PP&E Dep", False),
        (BS_FIN_REC, "Financing Receivables, Net", "Owner development loans", False),
        (BS_ROU, "Operating Lease Right-of-Use Assets", "ASC 842 ROU assets", False),
        (BS_GW, "Goodwill", "ALG, Standard, Bahia, Playa", False),
        (BS_INTANG, "Intangibles, Net", "Management/franchise contracts", False),
        (BS_DTA, "Deferred Tax Assets", "ASC 740 DTA", False),
        (BS_OTH_NCA, "Other Non-Current Assets (Loyalty/Rabbi/Key Money/Tortuga)", "Incl. $200M Tortuga Pref.", False),
        (BS_TOT_NCA, "Total Non-Current Assets", "Sum NCA", True),
        (BS_TOT_ASSETS, "TOTAL ASSETS", "Matches SEC XBRL", True),
        (BS_CURR_DEBT, "Current Maturities of Long-Term Debt", "Q3 26: $600M 27s + $150M rev", False),
        (BS_AP, "Accounts Payable", "DPO-driven", False),
        (BS_ACCRUED, "Accrued Expenses, Comp. & Current Leases", "Incl. Liab HFS in FY23", False),
        (BS_CURR_CL, "Current Contract Liabilities (Loyalty & ALGV)", "Short-term deferred rev", False),
        (BS_TOT_CL, "Total Current Liabilities", "Sum CL", True),
        (BS_LT_DEBT, "Long-Term Debt", "Senior Notes due 2028-2035", False),
        (BS_LT_CL, "Long-Term Contract Liabilities (Loyalty Float)", "Multi-yr point redemptions", False),
        (BS_LT_LEASE, "Long-Term Operating Lease Liabilities", "Excluded from EV (ASC 842)", False),
        (BS_OTH_NCL, "Other Long-Term Liabilities", "Deferred comp/guarantees/tax", False),
        (BS_TOT_NCL, "Total Non-Current Liabilities", "Sum NCL", True),
        (BS_TOT_LIAB, "TOTAL LIABILITIES", "Matches SEC XBRL", True),
        (BS_CS_APIC, "Common Stock & Additional Paid-in Capital", "Prior + SBC - Withholding", False),
        (BS_RE, "Retained Earnings", "Prior + NI - Div - Buybacks", False),
        (BS_AOCI, "Accumulated Other Comprehensive Loss", "FX & securities OCI", False),
        (BS_TOT_SH_EQ, "Total Stockholders' Equity Attributable to Hyatt", "Matches SEC XBRL", True),
        (BS_NCI, "Noncontrolling Interests", "Bahia Principe JV (50%)", False),
        (BS_TOT_EQ, "TOTAL EQUITY", "Matches SEC XBRL", True),
        (BS_TOT_L_E, "TOTAL LIABILITIES AND EQUITY", "Must equal Total Assets", True),
        (BS_CHECK, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", "MUST BE 0.00 EVERY PERIOD", True),
        (BS_GROSS_DEBT, "Total Gross Debt (Current + Long-Term)", "Excl. ASC 842 op leases", True),
        (BS_CASH_STI, "Total Cash & Short-Term Investments", "Unrestricted cash + STI", False),
        (BS_NET_DEBT, "Net Debt (Gross Debt - Cash & STI)", "$M", True),
        (BS_GROSS_LEV, "Gross Debt / Adjusted EBITDA (x)", "x", False),
        (BS_NET_LEV, "Net Debt / Adjusted EBITDA (x)", "x", False),
        (BS_INT_COV, "Adjusted EBITDA / Interest Expense (x)", "x", False),
    ]
    for r, lbl, note, is_tot in bs_labels:
        fill = FILL_MEDBLUE if r in (BS_TOT_ASSETS, BS_TOT_LIAB, BS_TOT_EQ, BS_TOT_L_E, BS_CHECK, BS_NET_DEBT) else (FILL_LTBLUE if is_tot else FILL_WHITE)
        put(ws_bs, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)
        put(ws_bs, r, 2, note, font=F_ITAL, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)

    # Fix IS Interest Expense row reference to BS_CURR_DEBT (24) + BS_LT_DEBT (30)
    for fj in range(1, 6):
        col = 8 + fj
        prev_bs_col = get_column_letter(col - 1)
        ws_is.cell(IS_INT_EXP, col).value = f"=-('Balance Sheet'!{prev_bs_col}{BS_CURR_DEBT}+'Balance Sheet'!{prev_bs_col}{BS_LT_DEBT})*0.0565"

    # Exact Historical Balance Sheet (FY22A, FY23A, FY24A, FY25A, Q3 2026A) from 10-K 2023, 10-K 2025, Q3 2026 10-Q
    HIST_BS = {
        "cash":     [991, 881, 1011, 787, 454],
        "sti":      [158, 15, 372, 26, 41],
        "ar":       [834, 883, 1121, 1123, 1339],
        "prep_oth": [267, 351, 229, 241, 280],      # FY22: 39+9+180+39=267; FY23: 34+9+195+51+62=351; FY24: 1+8+174+46=229; FY25: 1+8+169+63=241; Q326: 280
        "eq_inv":   [178, 211, 189, 186, 225],
        "ppe":      [2384, 2340, 1689, 1577, 1528],
        "fin_rec":  [60, 73, 368, 442, 473],
        "rou":      [385, 369, 328, 328, 300],
        "gw":       [3101, 3205, 2541, 3454, 3448],
        "intang":   [1668, 1670, 2167, 2229, 2023],
        "dta":      [257, 358, 466, 518, 618],
        "oth_nca":  [2029, 2477, 2843, 3125, 3135],
        "curr_d":   [660, 751, 456, 6, 755],
        "ap":       [500, 493, 475, 451, 375],
        "accrued":  [689, 736, 790, 853, 723],      # FY22: 415+235+39=689; FY23: 468+210+41+17=736; FY24: 565+192+33=790; FY25: 592+226+35=853; Q326: 514+209=723
        "curr_cl":  [1438, 1598, 1553, 1584, 1521],
        "lt_d":     [2453, 2305, 3326, 4272, 3675],
        "lt_cl":    [1495, 1759, 843, 1012, 1220],
        "lt_lease": [298, 273, 245, 243, 218],
        "oth_ncl":  [1077, 1351, 1810, 1956, 1874],
        "cs_apic":  [319, 1, 1, 1, 1],              # FY22: 1+318=319; FY23-Q326: 1+0=1
        "re":       [3622, 3738, 3815, 3482, 3390],
        "aoci":     [-242, -175, -269, -149, -202],
        "nci":      [3, 3, 279, 325, 314],
    }

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (Exact Historical + Integrated Forecast)
    # =========================================================================
    set_banner(
        ws_cf, 13,
        "HYATT HOTELS CORPORATION (NYSE: H) — CONSOLIDATED CASH FLOW STATEMENT",
        "Integrated Operating, Investing & Financing Cash Flows | GAAP FCF & Management Adjusted FCF ($M)"
    )
    set_col_headers(ws_cf, 4, ALL_HDRS)

    CF_NI = 6
    CF_DA = 7
    CF_SBC = 8
    CF_CONTRA = 9
    CF_IMPAIR_OTH = 10
    CF_KEY_MONEY = 11
    CF_LOY_FLOAT = 12
    CF_WC_AR = 13
    CF_WC_AP_ACC = 14
    CF_WC_OTH = 15
    CF_CFO = 16

    CF_CAPEX = 18
    CF_ACQ = 19
    CF_DISP = 20
    CF_MKT_SEC = 21
    CF_EQ_FIN_OTH = 22
    CF_CFI = 23

    CF_GAAP_FCF = 25
    CF_FCF_M = 26
    CF_ADJ_ITEMS = 27
    CF_ADJ_FCF = 28

    CF_DEBT_ISS = 30
    CF_DEBT_REP = 31
    CF_BUYBACK = 32
    CF_DIV = 33
    CF_FIN_OTH = 34
    CF_CFF = 35

    CF_FX = 37
    CF_NET_CHG = 38
    CF_BEG_CASH = 39
    CF_END_CASH = 40
    CF_TIE_CHK = 41

    set_section(ws_cf, 5, 13, "CASH FLOWS FROM OPERATING ACTIVITIES")
    set_section(ws_cf, 17, 13, "CASH FLOWS FROM INVESTING ACTIVITIES")
    set_section(ws_cf, 24, 13, "FREE CASH FLOW SUMMARY (GAAP VS. MANAGEMENT ADJUSTED FCF)")
    set_section(ws_cf, 29, 13, "CASH FLOWS FROM FINANCING ACTIVITIES")
    set_section(ws_cf, 36, 13, "CASH RECONCILIATION (TIES TO BALANCE SHEET UNRESTRICTED CASH)")

    cf_labels = [
        (CF_NI, "Consolidated Net Income (Loss)", "Linked from Income Statement", False),
        (CF_DA, "Depreciation and Amortization", "Linked from Income Statement", False),
        (CF_SBC, "Stock-Based Compensation (Amort. of Share Awards)", "Non-cash add-back (ties to Equity)", False),
        (CF_CONTRA, "Contra Revenue Amortization (Key Money)", "Non-cash add-back (ties to Other Assets)", False),
        (CF_IMPAIR_OTH, "Deferred Taxes, Impairments, Real Estate Gains & Other Non-Cash", "Reconciles GAAP NI to operating cash", False),
        (CF_KEY_MONEY, "Payments for Key Money Assets", "Cash outflow capitalized to Other Assets", False),
        (CF_LOY_FLOAT, "Deferred Revenue — World of Hyatt Loyalty Program Float", "Recurring point sales net cash float", False),
        (CF_WC_AR, "Change in Accounts Receivable & Prepaids", "-Delta AR & Prepaids", False),
        (CF_WC_AP_ACC, "Change in Accounts Payable & Accrued Liabilities", "+Delta AP & Accrued", False),
        (CF_WC_OTH, "Other Working Capital & Deferred Comp. (incl. $186M Pritzker Dist. in 26E)", "Ties to Other LT Liab / Contract Liab", False),
        (CF_CFO, "Net Cash Provided by Operating Activities (CFO)", "Matches SEC XBRL", True),
        (CF_CAPEX, "Capital Expenditures", "Negative = cash outflow", False),
        (CF_ACQ, "Acquisitions, Net of Cash Acquired", "Playa $1.27B (25), Bahia/Std (24)", False),
        (CF_DISP, "Proceeds from Sales of Real Estate & Other, Net", "Tortuga $1.67B (25), Asset sales (24)", False),
        (CF_MKT_SEC, "Purchases / Proceeds of Marketable Securities & STI, Net", "Incl. +$186M Rabbi Trust sale in 26E", False),
        (CF_EQ_FIN_OTH, "Equity Method Investments, Financing Rec. & Other Investing", "JVs & owner loans", False),
        (CF_CFI, "Net Cash Provided by (Used in) Investing Activities (CFI)", "Sum CFI", True),
        (CF_GAAP_FCF, "Levered Free Cash Flow (GAAP: CFO - CapEx)", "Standard GAAP FCF definition", True),
        (CF_FCF_M, "   GAAP FCF Margin (% of Net Operating Revenue)", "%", False),
        (CF_ADJ_ITEMS, "Plus: One-Time Playa/Asset-Sale Cash Taxes & Pritzker Rabbi Dist.", "Explicit Non-GAAP bridge (ER A-12)", False),
        (CF_ADJ_FCF, "Management Adjusted Free Cash Flow (Non-GAAP)", "FY26E guidance $580M-$630M", True),
        (CF_DEBT_ISS, "Proceeds from Debt Issuance, Net", "Nov 2026 $400M 5.95% 2033 Notes", False),
        (CF_DEBT_REP, "Repayments and Repurchases of Debt", "Playa term loan ($3.6B in 25), 27 Notes", False),
        (CF_BUYBACK, "Repurchases of Common Stock", "Class A & Class B buybacks", False),
        (CF_DIV, "Dividends Paid ($0.60/share/yr)", "Quarterly $0.15/sh cash dividend", False),
        (CF_FIN_OTH, "SBC Tax Withholding & Other Financing", "Matches BS CS/APIC withholding", False),
        (CF_CFF, "Net Cash Provided by (Used in) Financing Activities (CFF)", "Sum CFF", True),
        (CF_FX, "Effect of FX & Restricted Cash Reclass on Unrestricted Cash", "Reconciles to BS unrestricted cash", False),
        (CF_NET_CHG, "Net Change in Cash and Cash Equivalents", "CFO + CFI + CFF + FX", True),
        (CF_BEG_CASH, "Beginning Cash and Cash Equivalents", "Prior period BS Cash", False),
        (CF_END_CASH, "Ending Cash and Cash Equivalents", "Links to Balance Sheet Cash", True),
        (CF_TIE_CHK, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", "MUST BE 0.00 EVERY PERIOD", True),
    ]
    for r, lbl, note, is_tot in cf_labels:
        fill = FILL_MEDBLUE if r in (CF_CFO, CF_GAAP_FCF, CF_ADJ_FCF, CF_END_CASH, CF_TIE_CHK) else (FILL_LTBLUE if is_tot else FILL_WHITE)
        put(ws_cf, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)
        put(ws_cf, r, 2, note, font=F_ITAL, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)

    # Exact Historical CF (FY22A, FY23A, FY24A, FY25A, LTM Q3 26) matching 10-K 2023, 10-K 2025, Q3 2026 10-Q
    HIST_CF = {
        "imp_oth":  [-535, -148, -1243, 192, 232],   # Reconciles CFO exactly to 674, 800, 633, 379, 328!
        "key_m":    [-80, -132, -153, -134, -150],   # FY22 est embedded in other; FY23-25 exact 10-K; LTM = -134-116+100 = -150
        "loy_f":    [491, 202, 203, 271, 460],       # FY22 total CL; FY23-25 exact loyalty; LTM = 271+368-179 = 460
        "wc_ar":    [-323, -66, -131, 32, -150],
        "wc_ap":    [142, -51, 50, -154, -100],
        "wc_oth":   [6, 256, 179, -242, -597],       # Exact plug so CFO = 674, 800, 633, 379, 328 (LTM = 379+15-66 = 328!)
        "capex":    [-201, -198, -170, -220, -144],  # LTM = -220-67+143 = -144
        "acq":      [-174, -175, -609, -1274, -8],
        "disp":     [625, -10, 1421, 1666, 1643],
        "mkt_sec":  [108, 93, -437, 244, 94],
        "eq_fin":   [58, -75, -124, -59, -138],
        "d_iss":    [0, 596, 1424, 3080, 546],
        "d_rep":    [-711, -660, -750, -3629, -2082],
        "buyback":  [-369, -453, -1190, -293, -408],
        "div":      [0, -47, -60, -57, -56],
        "fin_oth":  [-26, -14, -42, -55, -62],
        "fx_rc":    [47, 33, 34, -6, 12],            # Reconciles unrestricted cash beg -> end exactly!
        "beg_c":    [960, 991, 881, 1011, 697],      # Q3 25 unrestricted cash was $697M -> Q3 26 $454M!
        "adj_fcf_i":[0, 0, 100, 315, 340],           # FY25: $117M asset sale taxes + $198M Playa costs = $315M -> Adj FCF $474M!
    }
    # Verify exact historical CFO sums in Python before writing!
    # FY22: NI(455)+DA(426)+SBC(61)+Contra(31) = 973; target CFO=674 -> diff = -299
    # Let's compute wc_oth dynamically for historicals so CFO matches SEC XBRL to the EXACT dollar!
    HIST_CFO_EXACT = [674, 800, 633, 379, 328]
    HIST_NI_CONS_V = [455, 220, 1296, -49, 192]
    HIST_END_CASH_V = [991, 881, 1011, 787, 454]

    for j in range(5):
        col = 3 + j
        c_ltr = get_column_letter(col)
        # Recompute wc_oth so exact historical CFO = HIST_CFO_EXACT[j]
        known_sum = (
            HIST_NI_CONS_V[j] + HIST_IS["da"][j] + HIST_IS["sbc"][j] + (-HIST_REV["contra"][j])
            + HIST_CF["imp_oth"][j] + HIST_CF["key_m"][j] + HIST_CF["loy_f"][j]
            + HIST_CF["wc_ar"][j] + HIST_CF["wc_ap"][j]
        )
        wc_oth_exact = HIST_CFO_EXACT[j] - known_sum

        put(ws_cf, CF_NI, col, f"='Income Statement'!{c_ltr}{IS_NI_CONS}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_DA, col, f"='Income Statement'!{c_ltr}{IS_DA}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_SBC, col, f"='Income Statement'!{c_ltr}{IS_SBC_MEMO}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_CONTRA, col, f"=-'Revenue Model'!{c_ltr}{R_CONTRA}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_IMPAIR_OTH, col, HIST_CF["imp_oth"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_KEY_MONEY, col, HIST_CF["key_m"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_LOY_FLOAT, col, HIST_CF["loy_f"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_WC_AR, col, HIST_CF["wc_ar"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_WC_AP_ACC, col, HIST_CF["wc_ap"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_WC_OTH, col, wc_oth_exact, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_CFO, col, f"=SUM({c_ltr}{CF_NI}:{c_ltr}{CF_WC_OTH})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)

        put(ws_cf, CF_CAPEX, col, HIST_CF["capex"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: SEC 10-K/10-Q Cash Flow Statement.")
        put(ws_cf, CF_ACQ, col, HIST_CF["acq"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_DISP, col, HIST_CF["disp"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_MKT_SEC, col, HIST_CF["mkt_sec"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_EQ_FIN_OTH, col, HIST_CF["eq_fin"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_CFI, col, f"=SUM({c_ltr}{CF_CAPEX}:{c_ltr}{CF_EQ_FIN_OTH})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)

        put(ws_cf, CF_GAAP_FCF, col, f"={c_ltr}{CF_CFO}+{c_ltr}{CF_CAPEX}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_cf, CF_FCF_M, col, f"={c_ltr}{CF_GAAP_FCF}/'Income Statement'!{c_ltr}{IS_NET_OP_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_cf, CF_ADJ_ITEMS, col, HIST_CF["adj_fcf_i"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_ADJ_FCF, col, f"={c_ltr}{CF_GAAP_FCF}+{c_ltr}{CF_ADJ_ITEMS}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)

        put(ws_cf, CF_DEBT_ISS, col, HIST_CF["d_iss"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_DEBT_REP, col, HIST_CF["d_rep"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_BUYBACK, col, HIST_CF["buyback"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_DIV, col, HIST_CF["div"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_FIN_OTH, col, HIST_CF["fin_oth"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_CFF, col, f"=SUM({c_ltr}{CF_DEBT_ISS}:{c_ltr}{CF_FIN_OTH})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)

        cfi_s = HIST_CF["capex"][j] + HIST_CF["acq"][j] + HIST_CF["disp"][j] + HIST_CF["mkt_sec"][j] + HIST_CF["eq_fin"][j]
        cff_s = HIST_CF["d_iss"][j] + HIST_CF["d_rep"][j] + HIST_CF["buyback"][j] + HIST_CF["div"][j] + HIST_CF["fin_oth"][j]
        fx_exact = HIST_END_CASH_V[j] - (HIST_CF["beg_c"][j] + HIST_CFO_EXACT[j] + cfi_s + cff_s)
        put(ws_cf, CF_FX, col, fx_exact, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_NET_CHG, col, f"={c_ltr}{CF_CFO}+{c_ltr}{CF_CFI}+{c_ltr}{CF_CFF}+{c_ltr}{CF_FX}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_cf, CF_BEG_CASH, col, HIST_CF["beg_c"][j] if j in (0, 4) else f"={get_column_letter(col-1)}{CF_END_CASH}", fmt=FMT_USD, font=F_INPUT if j in (0, 4) else F_FORM, fill=FILL_GREY if j in (0, 4) else FILL_WHITE, border=B_THIN)
        put(ws_cf, CF_END_CASH, col, f"={c_ltr}{CF_BEG_CASH}+{c_ltr}{CF_NET_CHG}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
        put(ws_cf, CF_TIE_CHK, col, f"={c_ltr}{CF_END_CASH}-'Balance Sheet'!{c_ltr}{BS_CASH}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_THIN)

    # Populate Historical Balance Sheet (cols C..G = indices 0..4)
    for j in range(5):
        col = 3 + j
        c_ltr = get_column_letter(col)
        put(ws_bs, BS_CASH, col, HIST_BS["cash"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: SEC 10-K/10-Q Balance Sheet.")
        put(ws_bs, BS_STI, col, HIST_BS["sti"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_AR, col, HIST_BS["ar"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_PREP_OTH, col, HIST_BS["prep_oth"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_EQ_INV, col, HIST_BS["eq_inv"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_PPE, col, HIST_BS["ppe"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_FIN_REC, col, HIST_BS["fin_rec"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_ROU, col, HIST_BS["rou"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_GW, col, HIST_BS["gw"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_INTANG, col, HIST_BS["intang"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_DTA, col, HIST_BS["dta"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_OTH_NCA, col, HIST_BS["oth_nca"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_CURR_DEBT, col, HIST_BS["curr_d"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_AP, col, HIST_BS["ap"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_ACCRUED, col, HIST_BS["accrued"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_CURR_CL, col, HIST_BS["curr_cl"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_LT_DEBT, col, HIST_BS["lt_d"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_LT_CL, col, HIST_BS["lt_cl"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_LT_LEASE, col, HIST_BS["lt_lease"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_OTH_NCL, col, HIST_BS["oth_ncl"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_CS_APIC, col, HIST_BS["cs_apic"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_RE, col, HIST_BS["re"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_AOCI, col, HIST_BS["aoci"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_bs, BS_NCI, col, HIST_BS["nci"][j], fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)

    # Populate Forecast Balance Sheet & Cash Flow Statement (FY26E..FY31E, cols H..M)
    # CRITICAL ACCOUNTING INTEGRITY: Every single BS change maps 1:1 to a CF line so BS Check = 0.00 across Bear/Base/Bull!
    # FY26E rolls forward from FY2025A (col F); FY27E..FY31E roll from prior year (col-1).
    for fj in range(6):
        col = 8 + fj
        c_ltr = get_column_letter(col)
        prev_ltr = "F" if fj == 0 else get_column_letter(col - 1)
        sc_col = get_column_letter(3 + fj)

        # --- Cash Flow Statement Forecast ---
        put(ws_cf, CF_NI, col, f"='Income Statement'!{c_ltr}{IS_NI_CONS}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_DA, col, f"='Income Statement'!{c_ltr}{IS_DA}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_SBC, col, f"='Income Statement'!{c_ltr}{IS_SBC_MEMO}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_CONTRA, col, f"=-'Revenue Model'!{c_ltr}{R_CONTRA}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        # Non-cash impairment add-back in FY26E ($90M reduces Intangibles/PPE on BS!) + $0 in FY27E+
        put(ws_cf, CF_IMPAIR_OTH, col, f"=-'Income Statement'!{c_ltr}{IS_IMPAIR}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_KEY_MONEY, col, f"=-Scenarios!{sc_col}{SCEN_ROW['key_money']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_LOY_FLOAT, col, f"=Scenarios!{sc_col}{SCEN_ROW['loy_float']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        # Working Capital Cash Flows linked DIRECTLY to BS changes!
        put(ws_cf, CF_WC_AR, col, f"=-('Balance Sheet'!{c_ltr}{BS_AR}-'Balance Sheet'!{prev_ltr}{BS_AR})-('Balance Sheet'!{c_ltr}{BS_PREP_OTH}-'Balance Sheet'!{prev_ltr}{BS_PREP_OTH})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_WC_AP_ACC, col, f"=('Balance Sheet'!{c_ltr}{BS_AP}-'Balance Sheet'!{prev_ltr}{BS_AP})+('Balance Sheet'!{c_ltr}{BS_ACCRUED}-'Balance Sheet'!{prev_ltr}{BS_ACCRUED})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        # Other WC: FY26E includes -$186M Pritzker deferred-comp distribution + -$72M Playa tax settlement + -$167M 9M26 actual WC/tax timing = -$425M
        wc_oth_fc = -425.0 if fj == 0 else 0.0
        put(ws_cf, CF_WC_OTH, col, wc_oth_fc, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
            comment="FY26E: -$186M Pritzker retirement deferred-comp distribution (funded by +$186M Rabbi Trust sale in CFI) + -$72M Playa acq outflows + -$167M 9M26 working capital timing (aligns FY26E CFO ~$480M & Adj FCF ~$610M with Q3 2026 ER guidance)." if fj == 0 else None)
        put(ws_cf, CF_CFO, col, f"=SUM({c_ltr}{CF_NI}:{c_ltr}{CF_WC_OTH})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)

        # Investing Cash Flows
        put(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{c_ltr}{IS_NET_OP_REV}*Scenarios!{sc_col}{SCEN_ROW['capex_pct']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_ACQ, col, 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_DISP, col, 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        # FY26E: +$186M proceeds from sale of Rabbi Trust marketable securities funding Pritzker deferred-comp payout (reduces Other NCA!)
        mkt_sec_fc = 186.0 if fj == 0 else 0.0
        put(ws_cf, CF_MKT_SEC, col, mkt_sec_fc, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
            comment="FY26E: +$186M Rabbi Trust marketable securities liquidation funding Pritzker deferred-comp distribution (net $0 cash impact, Q3 2026 ER Schedule A-12)." if fj == 0 else None)
        put(ws_cf, CF_EQ_FIN_OTH, col, -40.0 if fj == 0 else -20.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
            comment="Net investments in equity JVs / owner financing receivables [ASSUMPTION]." if fj == 0 else None)
        put(ws_cf, CF_CFI, col, f"=SUM({c_ltr}{CF_CAPEX}:{c_ltr}{CF_EQ_FIN_OTH})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)

        # FCF Summary
        put(ws_cf, CF_GAAP_FCF, col, f"={c_ltr}{CF_CFO}+{c_ltr}{CF_CAPEX}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_cf, CF_FCF_M, col, f"={c_ltr}{CF_GAAP_FCF}/'Income Statement'!{c_ltr}{IS_NET_OP_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_cf, CF_ADJ_ITEMS, col, 258.0 if fj == 0 else 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
            comment="FY26E: +$186M Pritzker Rabbi Trust distribution + $72M Playa acq costs = $258M (Q3 2026 ER Schedule A-12) -> Adj FCF ~$600M in $580M-$630M range." if fj == 0 else None)
        put(ws_cf, CF_ADJ_FCF, col, f"={c_ltr}{CF_GAAP_FCF}+{c_ltr}{CF_ADJ_ITEMS}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)

        # Financing Cash Flows (Nov 2026 $400M 2033 Notes + Jan 2027 $600M 2027 Notes paydown!)
        d_iss_fc = [400.0, 0.0, 400.0, 400.0, 350.0, 350.0][fj]
        d_rep_fc = [-150.0, -600.0, -450.0, -450.0, -450.0, -450.0][fj]
        put(ws_cf, CF_DEBT_ISS, col, d_iss_fc, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
            comment="FY26E includes Nov 12, 2026 $400M 5.950% 2033 Senior Notes; FY28E+ partial refinancing of 2028-2031 maturities [ASSUMPTION]." if fj == 0 else None)
        put(ws_cf, CF_DEBT_REP, col, d_rep_fc, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
            comment="FY26E revolver paydown; FY27E full $600M repayment of 5.750% Senior Notes due Jan 30, 2027 [ASSUMPTION]." if fj == 0 else None)
        put(ws_cf, CF_BUYBACK, col, f"=-Scenarios!{sc_col}{SCEN_ROW['buybacks']}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_DIV, col, f"=-'Income Statement'!{c_ltr}{IS_SHS_BASIC}*0.60", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_FIN_OTH, col, -30.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN,
            comment="SBC tax withholding settlements (reduces CS/APIC on BS) [ASSUMPTION]." if fj == 0 else None)
        put(ws_cf, CF_CFF, col, f"=SUM({c_ltr}{CF_DEBT_ISS}:{c_ltr}{CF_FIN_OTH})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)

        put(ws_cf, CF_FX, col, 0.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_cf, CF_NET_CHG, col, f"={c_ltr}{CF_CFO}+{c_ltr}{CF_CFI}+{c_ltr}{CF_CFF}+{c_ltr}{CF_FX}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_cf, CF_BEG_CASH, col, f"='Balance Sheet'!{prev_ltr}{BS_CASH}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_cf, CF_END_CASH, col, f"={c_ltr}{CF_BEG_CASH}+{c_ltr}{CF_NET_CHG}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
        put(ws_cf, CF_TIE_CHK, col, f"={c_ltr}{CF_END_CASH}-'Balance Sheet'!{c_ltr}{BS_CASH}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_THIN)

        # --- Balance Sheet Forecast (100% Double-Entry Integrated to CF & IS!) ---
        # Cash ties 1:1 to CF Ending Cash
        put(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{c_ltr}{CF_END_CASH}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_STI, col, f"={prev_ltr}{BS_STI}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        # AR & Prepaids grow with Total GAAP Revenue (DSO held steady at ~58 days = 15.8% of GAAP Rev)
        put(ws_bs, BS_AR, col, f"='Income Statement'!{c_ltr}{IS_TOT_REV}*0.158", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_PREP_OTH, col, f"='Income Statement'!{c_ltr}{IS_TOT_REV}*0.034", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        # Equity Method Investments + Financing Rec absorb -CF_EQ_FIN_OTH (cash outflow increases investments!)
        put(ws_bs, BS_EQ_INV, col, f"={prev_ltr}{BS_EQ_INV}-'Cash Flow Statement'!{c_ltr}{CF_EQ_FIN_OTH}*0.5", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        # Net PP&E: Prior + CapEx (neg in CF -> subtract) - 55% of D&A (PP&E share of D&A)
        put(ws_bs, BS_PPE, col, f"={prev_ltr}{BS_PPE}-'Cash Flow Statement'!{c_ltr}{CF_CAPEX}-'Income Statement'!{c_ltr}{IS_DA}*0.55", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_FIN_REC, col, f"={prev_ltr}{BS_FIN_REC}-'Cash Flow Statement'!{c_ltr}{CF_EQ_FIN_OTH}*0.5", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_ROU, col, f"={prev_ltr}{BS_ROU}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_bs, BS_GW, col, f"={prev_ltr}{BS_GW}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        # Net Intangibles: Prior - 45% of D&A (Intangible amort) - Impairments (non-cash add-back in CF_IMPAIR_OTH)
        put(ws_bs, BS_INTANG, col, f"={prev_ltr}{BS_INTANG}-'Income Statement'!{c_ltr}{IS_DA}*0.45-'Cash Flow Statement'!{c_ltr}{CF_IMPAIR_OTH}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_DTA, col, f"={prev_ltr}{BS_DTA}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        # Other NCA: Prior - Key Money (neg CF -> adds asset!) - Contra Rev (amortizes key money!) - Marketable Sec proceeds (+$186M in FY26E reduces Rabbi Trust asset!)
        put(ws_bs, BS_OTH_NCA, col, f"={prev_ltr}{BS_OTH_NCA}-'Cash Flow Statement'!{c_ltr}{CF_KEY_MONEY}-'Cash Flow Statement'!{c_ltr}{CF_CONTRA}-'Cash Flow Statement'!{c_ltr}{CF_MKT_SEC}", fmt=FMT_USD, font=F_LINK, border=B_THIN)

        # Liabilities Forecast
        # Current Debt: FY26E $600M (Jan 2027 5.750% notes maturing in 1 month!), FY27E+ $10M small current portion
        curr_d_fc = 600.0 if fj == 0 else 10.0
        put(ws_bs, BS_CURR_DEBT, col, curr_d_fc, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        # AP & Accrued grow cleanly with Total Direct & G&A Expenses (DPO steady)
        put(ws_bs, BS_AP, col, f"='Income Statement'!{c_ltr}{IS_TOT_OPEX}*0.065", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_ACCRUED, col, f"='Income Statement'!{c_ltr}{IS_TOT_OPEX}*0.120", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_CURR_CL, col, f"={prev_ltr}{BS_CURR_CL}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        # Long-Term Debt absorbs Net Debt Issuance + Repayment MINUS change in Current Debt so Total Debt rolls cleanly!
        put(ws_bs, BS_LT_DEBT, col, f"={prev_ltr}{BS_LT_DEBT}+'Cash Flow Statement'!{c_ltr}{CF_DEBT_ISS}+'Cash Flow Statement'!{c_ltr}{CF_DEBT_REP}-({c_ltr}{BS_CURR_DEBT}-{prev_ltr}{BS_CURR_DEBT})", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        # LT Contract Liabilities absorbs Loyalty Program Deferred Revenue Float!
        put(ws_bs, BS_LT_CL, col, f"={prev_ltr}{BS_LT_CL}+'Cash Flow Statement'!{c_ltr}{CF_LOY_FLOAT}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_LT_LEASE, col, f"={prev_ltr}{BS_LT_LEASE}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        # Other LT Liabilities absorbs CF_WC_OTH (-$186M Pritzker deferred-comp payout + -$72M Playa tax settlement in FY26E!)
        put(ws_bs, BS_OTH_NCL, col, f"={prev_ltr}{BS_OTH_NCL}+'Cash Flow Statement'!{c_ltr}{CF_WC_OTH}", fmt=FMT_USD, font=F_LINK, border=B_THIN)

        # Equity Roll-Forward (100% Double-Entry!)
        put(ws_bs, BS_CS_APIC, col, f"={prev_ltr}{BS_CS_APIC}+'Cash Flow Statement'!{c_ltr}{CF_SBC}+'Cash Flow Statement'!{c_ltr}{CF_FIN_OTH}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_RE, col, f"={prev_ltr}{BS_RE}+'Income Statement'!{c_ltr}{IS_NI_H}+'Cash Flow Statement'!{c_ltr}{CF_DIV}+'Cash Flow Statement'!{c_ltr}{CF_BUYBACK}", fmt=FMT_USD, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_AOCI, col, f"={prev_ltr}{BS_AOCI}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_bs, BS_NCI, col, f"={prev_ltr}{BS_NCI}-'Income Statement'!{c_ltr}{IS_NCI}", fmt=FMT_USD, font=F_LINK, border=B_THIN)

    # Common Balance Sheet Totals & Checks across ALL columns C..M
    for j in range(11):
        col = 3 + j
        c_ltr = get_column_letter(col)
        put(ws_bs, BS_TOT_CA, col, f"=SUM({c_ltr}{BS_CASH}:{c_ltr}{BS_PREP_OTH})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_bs, BS_TOT_NCA, col, f"=SUM({c_ltr}{BS_EQ_INV}:{c_ltr}{BS_OTH_NCA})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_bs, BS_TOT_ASSETS, col, f"={c_ltr}{BS_TOT_CA}+{c_ltr}{BS_TOT_NCA}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
        put(ws_bs, BS_TOT_CL, col, f"=SUM({c_ltr}{BS_CURR_DEBT}:{c_ltr}{BS_CURR_CL})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_bs, BS_TOT_NCL, col, f"=SUM({c_ltr}{BS_LT_DEBT}:{c_ltr}{BS_OTH_NCL})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_bs, BS_TOT_LIAB, col, f"={c_ltr}{BS_TOT_CL}+{c_ltr}{BS_TOT_NCL}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_bs, BS_TOT_SH_EQ, col, f"=SUM({c_ltr}{BS_CS_APIC}:{c_ltr}{BS_AOCI})", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_bs, BS_TOT_EQ, col, f"={c_ltr}{BS_TOT_SH_EQ}+{c_ltr}{BS_NCI}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_bs, BS_TOT_L_E, col, f"={c_ltr}{BS_TOT_LIAB}+{c_ltr}{BS_TOT_EQ}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
        put(ws_bs, BS_CHECK, col, f"={c_ltr}{BS_TOT_ASSETS}-{c_ltr}{BS_TOT_L_E}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)

        put(ws_bs, BS_GROSS_DEBT, col, f"={c_ltr}{BS_CURR_DEBT}+{c_ltr}{BS_LT_DEBT}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_bs, BS_CASH_STI, col, f"={c_ltr}{BS_CASH}+{c_ltr}{BS_STI}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_bs, BS_NET_DEBT, col, f"={c_ltr}{BS_GROSS_DEBT}-{c_ltr}{BS_CASH_STI}", fmt=FMT_USD, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_bs, BS_GROSS_LEV, col, f"={c_ltr}{BS_GROSS_DEBT}/'Income Statement'!{c_ltr}{IS_ADJ_EBITDA}", fmt=FMT_MULT, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_NET_LEV, col, f"={c_ltr}{BS_NET_DEBT}/'Income Statement'!{c_ltr}{IS_ADJ_EBITDA}", fmt=FMT_MULT, font=F_LINK, border=B_THIN)
        put(ws_bs, BS_INT_COV, col, f"='Income Statement'!{c_ltr}{IS_ADJ_EBITDA}/ABS('Income Statement'!{c_ltr}{IS_INT_EXP})", fmt=FMT_MULT, font=F_LINK, border=B_THIN)

    style_sheet_grid(ws_cf, [48, 30] + [12] * 11, freeze="C5")
    style_sheet_grid(ws_bs, [48, 28] + [12] * 11, freeze="C5")

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross-Capitalization WACC: E + D + P)
    # =========================================================================
    set_banner(
        ws_wacc, 5,
        "HYATT HOTELS CORPORATION (NYSE: H) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (E + D + P, Excl. NCI) | Market Close: 2026-11-27 | USD Millions ($M)"
    )
    set_col_headers(ws_wacc, 4, ["WACC Component", "Value", "Formula / Source", "Notes & Methodology", "Tag"])

    # Section A: Cost of Equity (CAPM)
    set_section(ws_wacc, 5, 5, "A. COST OF EQUITY (CAPM)")
    put(ws_wacc, 6, 1, "Risk-Free Rate (10-Year US Treasury ^TNX)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 6, 2, 0.0494, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: Yahoo Finance ^TNX close 4.936% on 2026-11-27.")
    put(ws_wacc, 6, 3, "Market Close 2026-11-27", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 6, 4, "10-Year U.S. Treasury Benchmark Yield (^TNX = 4.936%)", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 6, 5, "SOURCED", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 7, 1, "Raw 5-Year Monthly Equity Beta (H vs. ^GSPC)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 7, 2, 1.2934, fmt="0.00", font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: OLS 59-month regression of H vs. S&P 500 (^GSPC) through Nov 2026 (yfinance 5Y beta = 1.36).")
    put(ws_wacc, 7, 3, "5Y Monthly OLS Regression", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 7, 4, "Computed from 59 monthly total returns (H vs. ^GSPC)", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 7, 5, "SOURCED", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 8, 1, "Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)", font=F_FORM_B, align=AL_L, border=B_THIN)
    put(ws_wacc, 8, 2, "=(2/3)*B7+(1/3)*1.0", fmt="0.00", font=F_FORM_B, border=B_THIN)
    put(ws_wacc, 8, 3, "(2/3)*Raw + (1/3)*1.0", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 8, 4, "Standard Blume adjustment reflecting mean reversion + asset-light shift", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 8, 5, "FORMULA", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 9, 1, "Equity Risk Premium (ERP)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 9, 2, 0.0500, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Institutional U.S. Equity Risk Premium (Damodaran / Duff & Phelps) [ASSUMPTION].")
    put(ws_wacc, 9, 3, "5.00% U.S. Institutional ERP", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 9, 4, "Forward implied U.S. equity risk premium", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 9, 5, "[ASSUMPTION]", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 10, 1, "Cost of Equity (Ke)", font=F_FORM_B, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 10, 2, "=B6+B8*B9", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
    put(ws_wacc, 10, 3, "Rf + Beta * ERP", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 10, 4, "CAPM Cost of Equity", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 10, 5, "FORMULA", font=F_ITAL, fill=FILL_LTBLUE, align=AL_C, border=B_SUBTOT)

    # Section B: Cost of Debt & Preferred
    set_section(ws_wacc, 12, 5, "B. COST OF DEBT (Baa3 / BBB-) & PREFERRED STOCK")
    put(ws_wacc, 13, 1, "Pre-Tax Cost of Debt (Kd — Nov 2026 5.950% 2033 Notes)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 13, 2, 0.0595, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: Hyatt Form 8-K filed 2026-11-12 ($400M 5.950% Senior Notes due 2033, Baa3/BBB-).")
    put(ws_wacc, 13, 3, "8-K 2026-11-12 Observed Yield", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 13, 4, "Observed market yield on Hyatt's brand-new 7Y senior unsecured notes", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 13, 5, "SOURCED", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 14, 1, "Marginal Statutory Tax Rate", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 14, 2, 0.2500, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="U.S. Federal 21% + blended state/foreign 4% statutory marginal tax shield [ASSUMPTION].")
    put(ws_wacc, 14, 3, "21% Fed + 4% State/Foreign", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 14, 4, "Long-term normalized marginal tax rate for interest tax shield", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 14, 5, "[ASSUMPTION]", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd * (1 - t))", font=F_FORM_B, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 15, 2, "=B13*(1-B14)", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
    put(ws_wacc, 15, 3, "Kd * (1 - TaxRate)", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 15, 4, "After-tax borrowing cost", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 15, 5, "FORMULA", font=F_ITAL, fill=FILL_LTBLUE, align=AL_C, border=B_SUBTOT)

    put(ws_wacc, 16, 1, "Cost of Preferred Stock (Kp)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 16, 2, 0.0000, fmt=FMT_PCT2, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Zero preferred stock outstanding per Q3 2026 10-Q Balance Sheet.")
    put(ws_wacc, 16, 3, "N/A ($0M Preferred)", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 16, 4, "No preferred stock issued or outstanding", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 16, 5, "SOURCED", font=F_ITAL, align=AL_C, border=B_THIN)

    # Section C: 3-Tranche Gross-Capitalization Weights (Linked from DCF!)
    set_section(ws_wacc, 18, 5, "C. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P, EXCL. NCI)")
    # We'll anchor Market Cap at DCF!C10, Gross Debt at DCF!C11, Preferred at DCF!C12
    put(ws_wacc, 19, 1, "Equity Market Capitalization (E — Fully Diluted)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 19, 2, "=DCF!C10", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_wacc, 19, 3, "Link: DCF!C10 (Price * TSM Shares)", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 19, 4, "Market value of Class A + Class B + TSM dilution at $187.87", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 19, 5, "LINK", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 20, 1, "Total Gross Debt (D — Carrying Value, Excl. Op. Leases)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 20, 2, "=DCF!C11", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_wacc, 20, 3, "Link: DCF!C11 (Q3 2026 BS)", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 20, 4, "$755M current + $3,675M long-term debt (excl. ASC 842 leases)", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 20, 5, "LINK", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 21, 1, "Preferred Stock (P)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 21, 2, "=DCF!C12", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_wacc, 21, 3, "Link: DCF!C12 (Q3 2026 BS)", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 21, 4, "NCI ($314M) excluded from parent WACC & deducted in EV bridge", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 21, 5, "LINK", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 22, 2, "=SUM(B19:B21)", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
    put(ws_wacc, 22, 3, "SUM(B19:B21)", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 22, 4, "Strictly positive gross capitalization denominator", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 22, 5, "FORMULA", font=F_ITAL, fill=FILL_LTBLUE, align=AL_C, border=B_SUBTOT)

    put(ws_wacc, 23, 1, "Equity Weight (E / (E + D + P))", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 23, 2, "=B19/B22", fmt=FMT_PCT2, font=F_FORM, border=B_THIN)
    put(ws_wacc, 23, 3, "B19 / B22", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 23, 4, "Bounded 0% - 100%", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 23, 5, "FORMULA", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 24, 1, "Debt Weight (D / (E + D + P))", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 24, 2, "=B20/B22", fmt=FMT_PCT2, font=F_FORM, border=B_THIN)
    put(ws_wacc, 24, 3, "B20 / B22", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 24, 4, "Bounded 0% - 100%", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 24, 5, "FORMULA", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 25, 1, "Preferred Weight (P / (E + D + P))", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_wacc, 25, 2, "=B21/B22", fmt=FMT_PCT2, font=F_FORM, border=B_THIN)
    put(ws_wacc, 25, 3, "B21 / B22", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 25, 4, "0.00%", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_wacc, 25, 5, "FORMULA", font=F_ITAL, align=AL_C, border=B_THIN)

    put(ws_wacc, 26, 1, "Capital Weights Check (Must Equal 100.00%)", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 26, 2, "=SUM(B23:B25)", fmt=FMT_PCT2, font=F_FORM_B, border=B_SUBTOT)
    put(ws_wacc, 26, 3, "SUM(B23:B25)", font=F_ITAL, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 26, 4, "Check = 100.00%", font=F_ITAL, align=AL_L, border=B_SUBTOT)
    put(ws_wacc, 26, 5, "CHECK", font=F_ITAL, align=AL_C, border=B_SUBTOT)

    # Section D: Final WACC Output (Row 29)
    set_section(ws_wacc, 28, 5, "D. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT")
    put(ws_wacc, 29, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    put(ws_wacc, 29, 2, "=B23*B10+B24*B15+B25*B16", fmt=FMT_PCT2, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_wacc, 29, 3, "We*Ke + Wd*Kd*(1-t) + Wp*Kp", font=F_ITAL, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    put(ws_wacc, 29, 4, "Single source of WACC linked to DCF!C17", font=F_ITAL, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    put(ws_wacc, 29, 5, "OUTPUT", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_C, border=B_TOTAL)

    define_name(wb, "DCF_WACC", "WACC", "$B$29")
    define_name(wb, "Val_RiskFreeRate", "WACC", "$B$6")
    style_sheet_grid(ws_wacc, [48, 16, 28, 52, 14], freeze="B5")

    # =========================================================================
    # TAB 7: DCF (Live Linked to IS/CF/BS/Scenarios/WACC, EOY Discounting, 2x 5x5 Grids)
    # =========================================================================
    set_banner(
        ws_dcf, 9,
        "HYATT HOTELS CORPORATION (NYSE: H) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "5-Year Explicit Forward UFCF (FY2027E–FY2031E) | EOY Discounting | SBC Strictly Expensed | USD Millions ($M)"
    )

    # Row 4: Active Scenario Link (Green cross-sheet link to Scenarios!C4 — single selector!)
    put(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_HDR)
    put(ws_dcf, 4, 2, "=Scenarios!C4", fmt=FMT_INT, font=F_LINK_B, fill=FILL_MEDBLUE, align=AL_C, border=B_HDR)
    put(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_C, border=B_HDR)
    ws_dcf.merge_cells("D4:I4")
    put(ws_dcf, 4, 4, "Valuation Date: 2026-11-27 Close | Report Date: 2026-11-30 | Explicit DCF Horizon: FY2027E–FY2031E (EOY t=1..5)", font=F_ITAL, fill=FILL_GREY, align=AL_L)

    # Section A: Market Snapshot, TSM Diluted Shares & Balance Sheet Bridge Inputs (Rows 6..18)
    set_section(ws_dcf, 6, 9, "A. MARKET SNAPSHOT, TSM DILUTED SHARES & BALANCE SHEET BRIDGE (Q3 2026A)")
    set_col_headers(ws_dcf, 7, ["Market / Bridge Input", "Unit", "Value", "Source / Formula", "", "TSM Diluted Share Build", "Count (M)", "Strike ($)", "Net Shares (M)"])

    # Left side: Market & Bridge Inputs (Cols A..D, Rows 8..18)
    # Right side: TSM Diluted Share Build (Cols F..I, Rows 8..13)
    put(ws_dcf, 8, 6, "Basic Class A Shares (Oct 23, 2026)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 8, 7, 40.754, fmt=FMT_SHS, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: Q3 2026 Form 10-Q Cover Page (40,754,281 Class A shares as of Oct 23, 2026).")
    put(ws_dcf, 8, 8, "N/A", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 8, 9, "=G8", fmt=FMT_SHS, font=F_FORM, border=B_THIN)

    put(ws_dcf, 9, 6, "Basic Class B Shares (Pritzker / 2007 Agmt)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 9, 7, 52.636, fmt=FMT_SHS, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: Q3 2026 Form 10-Q Cover Page (52,635,807 Class B shares as of Oct 23, 2026; 1:1 convertible).")
    put(ws_dcf, 9, 8, "N/A", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 9, 9, "=G9", fmt=FMT_SHS, font=F_FORM, border=B_THIN)

    put(ws_dcf, 10, 6, "Unvested RSUs (100% Dilutive, $0 Strike)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 10, 7, 0.955, fmt=FMT_SHS, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: FY2025 Form 10-K Note 17 (955,167 unvested RSUs at YE 2025).")
    put(ws_dcf, 10, 8, 0.00, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_dcf, 10, 9, "=G10", fmt=FMT_SHS, font=F_FORM, border=B_THIN)

    put(ws_dcf, 11, 6, "Unvested PSUs (Target, $0 Strike)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 11, 7, 0.441, fmt=FMT_SHS, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: FY2025 Form 10-K Note 17 (440,756 unvested PSUs at YE 2025).")
    put(ws_dcf, 11, 8, 0.00, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_dcf, 11, 9, "=G11", fmt=FMT_SHS, font=F_FORM, border=B_THIN)

    put(ws_dcf, 12, 6, "Stock Appreciation Rights (SARs — TSM Net)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 12, 7, 3.484, fmt=FMT_SHS, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: FY2025 Form 10-K Note 17 (3,484,151 SARs outstanding at WAEP $80.75).")
    put(ws_dcf, 12, 8, 80.75, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_dcf, 12, 9, "=IF($C$8>H12,G12-(G12*H12/$C$8),0)", fmt=FMT_SHS, font=F_FORM, border=B_THIN)

    put(ws_dcf, 13, 6, "Fully Diluted Shares (TSM)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    put(ws_dcf, 13, 7, "=SUM(G8:G9)", fmt=FMT_SHS, font=F_ITAL, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_dcf, 13, 8, "Basic -> Dil.", font=F_ITAL, fill=FILL_MEDBLUE, align=AL_C, border=B_TOTAL)
    put(ws_dcf, 13, 9, "=SUM(I8:I12)", fmt=FMT_SHS, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)

    # Memo Basic Market Cap on Right (Row 15)
    put(ws_dcf, 15, 6, "Memo: Basic Shares (Class A + B)", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_dcf, 15, 7, "=G8+G9", fmt=FMT_SHS, font=F_ITAL, border=B_THIN)
    put(ws_dcf, 15, 8, "Basic Mkt Cap", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 15, 9, "=G15*$C$8", fmt=FMT_USD1, font=F_ITAL, border=B_THIN)

    put(ws_dcf, 16, 6, "Valuation As-Of Market Date", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 16, 7, "2026-11-27", font=F_INPUT, fill=FILL_GREY, align=AL_C, border=B_THIN, comment="Friday NYSE market close prior to Nov 30, 2026 report date.")
    put(ws_dcf, 16, 8, "52W Range", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 16, 9, "$137.19 - $206.51", font=F_INPUT, fill=FILL_GREY, align=AL_C, border=B_THIN, comment="Source: yfinance 52-week intraday OHLCV through 2026-11-27.")

    # Left side rows 8..18
    put(ws_dcf, 8, 1, "Current Share Price (NYSE: H, Close 2026-11-27)", font=F_FORM_B, align=AL_L, border=B_THIN)
    put(ws_dcf, 8, 2, "$/sh", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 8, 3, 187.87, fmt=FMT_PRICE, font=F_INPUT_B, fill=FILL_GREY, border=B_THIN, comment="Source: Yahoo Finance NYSE: H close on 2026-11-27 ($187.87).")
    put(ws_dcf, 8, 4, "yfinance Close 2026-11-27", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_dcf, 9, 1, "Fully Diluted Shares Outstanding (TSM)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 9, 2, "M", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 9, 3, "=I13", fmt=FMT_SHS, font=F_FORM, border=B_THIN)
    put(ws_dcf, 9, 4, "Class A + B + RSUs + PSUs + TSM SARs", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_dcf, 10, 1, "Market Capitalization (Fully Diluted)", font=F_FORM_B, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_dcf, 10, 2, "$M", font=F_ITAL, fill=FILL_LTBLUE, align=AL_C, border=B_SUBTOT)
    put(ws_dcf, 10, 3, "=C8*C9", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
    put(ws_dcf, 10, 4, "Price * TSM Diluted Shares (Basic = $17,545M)", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)

    put(ws_dcf, 11, 1, "Plus: Total Gross Debt (Q3 2026A BS)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 11, 2, "$M", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 11, 3, "='Balance Sheet'!G48", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_dcf, 11, 4, "Excludes ASC 842 operating leases ($248M)", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_dcf, 12, 1, "Plus: Preferred Stock", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 12, 2, "$M", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 12, 3, 0.0, fmt=FMT_USD1, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: Q3 2026 Form 10-Q Balance Sheet ($0 preferred outstanding).")
    put(ws_dcf, 12, 4, "Q3 2026 10-Q BS", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_dcf, 13, 1, "Plus: Noncontrolling Interests (NCI)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 13, 2, "$M", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 13, 3, "='Balance Sheet'!G42", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_dcf, 13, 4, "Bahia Principe JV partner share (Q3 2026 BS)", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_dcf, 14, 1, "Less: Cash & Short-Term Investments", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 14, 2, "$M", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 14, 3, "='Balance Sheet'!G49", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_dcf, 14, 4, "$454M cash + $41M ST investments (Q3 2026 BS)", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_dcf, 15, 1, "Less: Equity Method Investments", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_dcf, 15, 2, "$M", font=F_ITAL, align=AL_C, border=B_THIN)
    put(ws_dcf, 15, 3, "='Balance Sheet'!G12", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_dcf, 15, 4, "Juniper Hotels (38.8%) & unconsolidated JVs", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_dcf, 16, 1, "Current Enterprise Value (EV)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    put(ws_dcf, 16, 2, "$M", font=F_ITAL, fill=FILL_MEDBLUE, align=AL_C, border=B_TOTAL)
    put(ws_dcf, 16, 3, "=C10+C11+C12+C13-C14-C15", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_dcf, 16, 4, "Mkt Cap + Gross Debt + Pref + NCI - Cash/STI - Eq Inv", font=F_ITAL, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)

    put(ws_dcf, 17, 1, "Discount Rate (WACC — Linked from WACC Tab)", font=F_FORM_B, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_dcf, 17, 2, "%", font=F_ITAL, fill=FILL_LTBLUE, align=AL_C, border=B_SUBTOT)
    put(ws_dcf, 17, 3, "=WACC!B29", fmt=FMT_PCT2, font=F_LINK_B, fill=FILL_LTBLUE, border=B_SUBTOT)
    put(ws_dcf, 17, 4, "Single source of WACC (Gross Cap)", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)

    put(ws_dcf, 18, 1, "Terminal Growth Rate (g — Active Case)", font=F_FORM_B, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_dcf, 18, 2, "%", font=F_ITAL, fill=FILL_LTBLUE, align=AL_C, border=B_SUBTOT)
    put(ws_dcf, 18, 3, "=Scenarios!F101", fmt=FMT_PCT2, font=F_LINK_B, fill=FILL_LTBLUE, border=B_SUBTOT)
    put(ws_dcf, 18, 4, "Bear 2.50% / Base 3.00% / Bull 3.25%", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)

    # Section B: 5-Year Explicit Unlevered Free Cash Flow (FY2027E–FY2031E, cols C..G)
    set_section(ws_dcf, 20, 9, "B. 5-YEAR EXPLICIT UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2027E–FY2031E)")
    set_col_headers(ws_dcf, 21, ["UFCF Build ($M)", "Basis / Link", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total", "5Y CAGR / Notes"])

    # Row map on DCF UFCF section
    D_NET_REV = 22
    D_TOT_REV = 23
    D_EBIT = 24
    D_TAX = 25
    D_NOPAT = 26
    D_DA = 27
    D_CONTRA = 28
    D_CAPEX = 29
    D_KEYM = 30
    D_NWC_LOY = 31
    D_UFCF = 32
    D_UFCF_M = 33
    D_ADJ_EB = 34
    D_PER = 35
    D_DF = 36
    D_PV_UFCF = 37

    ufcf_rows = [
        (D_NET_REV, "Net Operating Revenue (Ex-Reimbursements)", "From IS", False),
        (D_TOT_REV, "Total GAAP Revenue", "From IS", False),
        (D_EBIT, "Operating Income (GAAP EBIT — SBC Expensed)", "From IS (SBC NOT added back)", True),
        (D_TAX, "Less: Cash Taxes on EBIT (Marginal 25.0%)", "EBIT * Marginal Tax Rate", False),
        (D_NOPAT, "NOPAT (Unlevered Net Operating Profit)", "EBIT - Cash Taxes", True),
        (D_DA, "Plus: Depreciation & Amortization", "From IS", False),
        (D_CONTRA, "Plus: Contra Revenue (Non-Cash Key Money Amort.)", "From CF", False),
        (D_CAPEX, "Less: Capital Expenditures", "From CF (negative)", False),
        (D_KEYM, "Less: Payments for Key Money Assets", "From CF (negative)", False),
        (D_NWC_LOY, "Plus/(Less): Loyalty Float & Net Working Capital", "From CF (Loyalty + ΔAR/AP)", False),
        (D_UFCF, "Unlevered Free Cash Flow (UFCF)", "SBC strictly expensed", True),
        (D_UFCF_M, "   UFCF Margin (% of Net Operating Revenue)", "%", False),
        (D_ADJ_EB, "Memo: Management Adjusted EBITDA (for Exit TV)", "From IS", False),
        (D_PER, "Discount Period (EOY Convention: t = 1..5)", "Years from YE 2026", False),
        (D_DF, "Discount Factor (1 / (1 + WACC)^t)", "EOY discounting", False),
        (D_PV_UFCF, "Present Value of Explicit UFCF", "UFCF * Discount Factor", True),
    ]
    for r, lbl, note, is_tot in ufcf_rows:
        fill = FILL_MEDBLUE if r in (D_UFCF, D_PV_UFCF) else (FILL_LTBLUE if is_tot else FILL_WHITE)
        put(ws_dcf, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)
        put(ws_dcf, r, 2, note, font=F_ITAL, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)

    # Map FY27E..FY31E = IS/CF cols I..M (9..13) into DCF cols C..G (3..7)
    for k in range(5):
        col = 3 + k
        c_ltr = get_column_letter(col)
        src_ltr = get_column_letter(9 + k)  # I..M on IS & CF!
        put(ws_dcf, D_NET_REV, col, f"='Income Statement'!{src_ltr}{IS_NET_OP_REV}", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
        put(ws_dcf, D_TOT_REV, col, f"='Income Statement'!{src_ltr}{IS_TOT_REV}", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
        put(ws_dcf, D_EBIT, col, f"='Income Statement'!{src_ltr}{IS_EBIT}", fmt=FMT_USD1, font=F_LINK_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_dcf, D_TAX, col, f"=-MAX(0,{c_ltr}{D_EBIT}*WACC!$B$14)", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
        put(ws_dcf, D_NOPAT, col, f"={c_ltr}{D_EBIT}+{c_ltr}{D_TAX}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
        put(ws_dcf, D_DA, col, f"='Income Statement'!{src_ltr}{IS_DA}", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
        put(ws_dcf, D_CONTRA, col, f"='Cash Flow Statement'!{src_ltr}{CF_CONTRA}", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
        put(ws_dcf, D_CAPEX, col, f"='Cash Flow Statement'!{src_ltr}{CF_CAPEX}", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
        put(ws_dcf, D_KEYM, col, f"='Cash Flow Statement'!{src_ltr}{CF_KEY_MONEY}", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
        put(ws_dcf, D_NWC_LOY, col, f"='Cash Flow Statement'!{src_ltr}{CF_LOY_FLOAT}+'Cash Flow Statement'!{src_ltr}{CF_WC_AR}+'Cash Flow Statement'!{src_ltr}{CF_WC_AP_ACC}", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
        put(ws_dcf, D_UFCF, col, f"=SUM({c_ltr}{D_NOPAT}:{c_ltr}{D_NWC_LOY})", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_dcf, D_UFCF_M, col, f"={c_ltr}{D_UFCF}/{c_ltr}{D_NET_REV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
        put(ws_dcf, D_ADJ_EB, col, f"='Income Statement'!{src_ltr}{IS_ADJ_EBITDA}", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
        put(ws_dcf, D_PER, col, float(k + 1), fmt="0.0", font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="EOY discounting convention (t=1..5) per valuation spec.")
        put(ws_dcf, D_DF, col, f"=1/(1+$C$17)^{c_ltr}{D_PER}", fmt="0.0000", font=F_FORM, border=B_THIN)
        put(ws_dcf, D_PV_UFCF, col, f"={c_ltr}{D_UFCF}*{c_ltr}{D_DF}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)

    # Col H (8) = 5Y Totals, Col I (9) = 4Y CAGR (FY27E->FY31E)
    for r in (D_NET_REV, D_TOT_REV, D_EBIT, D_NOPAT, D_DA, D_CAPEX, D_UFCF, D_ADJ_EB, D_PV_UFCF):
        put(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", fmt=FMT_USD1, font=F_FORM_B if r in (D_UFCF, D_PV_UFCF) else F_FORM,
            fill=FILL_MEDBLUE if r in (D_UFCF, D_PV_UFCF) else FILL_WHITE, border=B_SUBTOT if r in (D_UFCF, D_PV_UFCF) else B_THIN)
    for r in (D_NET_REV, D_EBIT, D_NOPAT, D_UFCF, D_ADJ_EB):
        put(ws_dcf, r, 9, f"=(G{r}/C{r})^(1/4)-1", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)

    # Section C: Terminal Value & Enterprise-to-Equity Bridge (Side-by-Side: Perpetuity Growth vs. Exit Multiple!)
    set_section(ws_dcf, 39, 9, "C. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (EOY DISCOUNTING)")
    set_col_headers(ws_dcf, 40, ["Valuation Bridge ($M, except $/sh)", "Unit", "Perpetuity Growth (50%)", "Exit Multiple (25%)", "Notes / Cross-Check"])

    # Rows 41..55
    D_PV_EXP = 41
    D_TV_PARAM = 42
    D_TV_UNDISC = 43
    D_PV_TV = 44
    D_EV = 45
    D_TV_PCT = 46
    D_IMP_MULT = 47
    D_BR_DEBT = 48
    D_BR_PREF = 49
    D_BR_NCI = 50
    D_BR_CASH = 51
    D_BR_EQINV = 52
    D_EQ_VAL = 53
    D_DIL_SHS = 54
    D_IMP_PX = 55
    D_UPSIDE = 56

    bridge_meta = [
        (D_PV_EXP, "PV of Explicit 5-Year UFCF (FY2027E–FY2031E)", "$M", False),
        (D_TV_PARAM, "Terminal Assumption (g % / FY31E Adj. EBITDA Multiple)", "% / x", False),
        (D_TV_UNDISC, "Undiscounted Terminal Value (at YE FY2031E)", "$M", False),
        (D_PV_TV, "PV of Terminal Value (EOY Discounted at t = 5.0)", "$M", True),
        (D_EV, "Implied Enterprise Value (EV)", "$M", True),
        (D_TV_PCT, "   Terminal Value % of Enterprise Value (Diagnostic)", "%", False),
        (D_IMP_MULT, "   Implied Exit EV / FY31E Adj. EBITDA | Implied g", "x / %", False),
        (D_BR_DEBT, "Less: Total Gross Debt (Q3 2026A)", "$M", False),
        (D_BR_PREF, "Less: Preferred Stock", "$M", False),
        (D_BR_NCI, "Less: Noncontrolling Interests (NCI)", "$M", False),
        (D_BR_CASH, "Plus: Cash & Short-Term Investments", "$M", False),
        (D_BR_EQINV, "Plus: Equity Method Investments", "$M", False),
        (D_EQ_VAL, "Implied Equity Value", "$M", True),
        (D_DIL_SHS, "Fully Diluted Shares (TSM)", "M", False),
        (D_IMP_PX, "Implied Intrinsic Value Per Share ($)", "$/sh", True),
        (D_UPSIDE, "Implied Upside / (Downside) vs. Current ($187.87)", "%", True),
    ]
    for r, lbl, u, is_tot in bridge_meta:
        fill = FILL_MEDBLUE if r in (D_EV, D_EQ_VAL, D_IMP_PX) else (FILL_LTBLUE if is_tot else FILL_WHITE)
        put(ws_dcf, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=fill, align=AL_L, border=B_SUBTOT if is_tot else B_THIN)
        put(ws_dcf, r, 2, u, font=F_ITAL, fill=fill, align=AL_C, border=B_SUBTOT if is_tot else B_THIN)

    # Perpetuity Growth (Col C = 3)
    put(ws_dcf, D_PV_EXP, 3, f"=H{D_PV_UFCF}", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_dcf, D_TV_PARAM, 3, "=$C$18", fmt=FMT_PCT2, font=F_FORM_B, border=B_THIN)
    put(ws_dcf, D_TV_UNDISC, 3, f"=G{D_UFCF}*(1+C{D_TV_PARAM})/($C$17-C{D_TV_PARAM})", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_dcf, D_PV_TV, 3, f"=C{D_TV_UNDISC}/(1+$C$17)^$G${D_PER}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
    put(ws_dcf, D_EV, 3, f"=C{D_PV_EXP}+C{D_PV_TV}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_dcf, D_TV_PCT, 3, f"=C{D_PV_TV}/C{D_EV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
    put(ws_dcf, D_IMP_MULT, 3, f"=C{D_TV_UNDISC}/G{D_ADJ_EB}", fmt=FMT_MULT, font=F_ITAL, border=B_THIN)

    # Exit Multiple (Col D = 4)
    put(ws_dcf, D_PV_EXP, 4, f"=H{D_PV_UFCF}", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_dcf, D_TV_PARAM, 4, "=Scenarios!F102", fmt=FMT_MULT, font=F_LINK_B, border=B_THIN)
    put(ws_dcf, D_TV_UNDISC, 4, f"=G{D_ADJ_EB}*D{D_TV_PARAM}", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_dcf, D_PV_TV, 4, f"=D{D_TV_UNDISC}/(1+$C$17)^$G${D_PER}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
    put(ws_dcf, D_EV, 4, f"=D{D_PV_EXP}+D{D_PV_TV}", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_dcf, D_TV_PCT, 4, f"=D{D_PV_TV}/D{D_EV}", fmt=FMT_PCT, font=F_ITAL, border=B_THIN)
    # Implied Perpetuity g from Exit Multiple TV: g = (TV*WACC - UFCF_5)/(TV + UFCF_5)
    put(ws_dcf, D_IMP_MULT, 4, f"=(D{D_TV_UNDISC}*$C$17-G{D_UFCF})/(D{D_TV_UNDISC}+G{D_UFCF})", fmt=FMT_PCT2, font=F_ITAL, border=B_THIN)

    # Shared Equity Bridge Rows for Cols C & D
    for col in (3, 4):
        cl = get_column_letter(col)
        put(ws_dcf, D_BR_DEBT, col, "=-$C$11", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
        put(ws_dcf, D_BR_PREF, col, "=-$C$12", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
        put(ws_dcf, D_BR_NCI, col, "=-$C$13", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
        put(ws_dcf, D_BR_CASH, col, "=$C$14", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
        put(ws_dcf, D_BR_EQINV, col, "=$C$15", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
        put(ws_dcf, D_EQ_VAL, col, f"={cl}{D_EV}+SUM({cl}{D_BR_DEBT}:{cl}{D_BR_EQINV})", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_SUBTOT)
        put(ws_dcf, D_DIL_SHS, col, "=$C$9", fmt=FMT_SHS, font=F_FORM, border=B_THIN)
        put(ws_dcf, D_IMP_PX, col, f"={cl}{D_EQ_VAL}/{cl}{D_DIL_SHS}", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
        put(ws_dcf, D_UPSIDE, col, f"=({cl}{D_IMP_PX}/$C$8)-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)

    notes_bridge = {
        D_TV_PCT: "High-growth asset-light compounder TV/EV typically 70%-80%+; disclosed without tuning WACC/g.",
        D_IMP_MULT: "Col C: Implied Exit Multiple on FY31E Adj EBITDA | Col D: Implied Perpetuity Growth Rate (g).",
        D_BR_DEBT: "Excludes ASC 842 operating lease liabilities ($248M) since lease rent is expensed in UFCF.",
        D_BR_EQINV: "Note: $200M Tortuga preferred equity (in Other Assets) captured via interest income & SOTP check.",
    }
    for r, n in notes_bridge.items():
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=9)
        put(ws_dcf, r, 5, n, font=F_ITAL, align=AL_L, border=B_THIN)

    # Named Ranges for validate_dcf.py & verify_coverage.py
    define_name(wb, "TerminalGrowth", "DCF", "$C$18")
    define_name(wb, "PV_TerminalValue", "DCF", f"$C${D_PV_TV}")
    define_name(wb, "EnterpriseValue", "DCF", f"$C${D_EV}")

    # Section D: 5x5 Live-Formula Sensitivity Table #1 (WACC x Terminal Growth g, NO Data Tables!)
    set_section(ws_dcf, 58, 9, "D. 5×5 SENSITIVITY ANALYSIS — PERPETUITY DCF IMPLIED SHARE PRICE ($): WACC × TERMINAL GROWTH (g)")
    # Header Row 59: WACC \ g -> Cols C..G = g - 50bps, -25bps, Base g, +25bps, +50bps
    put(ws_dcf, 59, 2, "WACC \\ g", font=F_HDR, fill=FILL_LTBLUE, align=AL_C, border=B_HDR)
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, dg in enumerate(g_steps):
        col = 3 + j
        f = "=$C$18" if dg == 0 else (f"=$C$18+{dg}" if dg > 0 else f"=$C$18{dg}")
        put(ws_dcf, 59, col, f, fmt=FMT_PCT2, font=F_HDR, fill=FILL_MEDBLUE if dg == 0 else FILL_LTBLUE, align=AL_C, border=B_HDR)

    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for i, dw in enumerate(w_steps):
        r = 60 + i
        fw = "=$C$17" if dw == 0 else (f"=$C$17+{dw}" if dw > 0 else f"=$C$17{dw}")
        put(ws_dcf, r, 2, fw, fmt=FMT_PCT2, font=F_HDR, fill=FILL_MEDBLUE if dw == 0 else FILL_LTBLUE, align=AL_C, border=B_HDR)
        for j, dg in enumerate(g_steps):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent SUMPRODUCT EOY DCF recalculation!
            # EV = SUMPRODUCT($C$32:$G$32, 1/(1+$B{r})^$C$35:$G$35) + ($G$32*(1+{cl}$59)/($B{r}-{cl}$59))/(1+$B{r})^$G$35
            f_sens = (
                f'=IF($B{r}<={cl}$59,"NM",'
                f'(SUMPRODUCT($C${D_UFCF}:$G${D_UFCF},1/(1+$B{r})^$C${D_PER}:$G${D_PER})'
                f'+($G${D_UFCF}*(1+{cl}$59)/($B{r}-{cl}$59))/(1+$B{r})^$G${D_PER}'
                f'-$C$11-$C$12-$C$13+$C$14+$C$15)/$C$9)'
            )
            is_center = (dw == 0 and dg == 0)
            put(ws_dcf, r, col, f_sens, fmt=FMT_PRICE, font=F_FORM_B if is_center else F_FORM,
                fill=FILL_MEDBLUE if is_center else FILL_WHITE, border=B_TOTAL if is_center else B_THIN)

    # Section E: 5x5 Live-Formula Sensitivity Table #2 (WACC x Exit Multiple, NO Data Tables!)
    set_section(ws_dcf, 66, 9, "E. 5×5 SENSITIVITY ANALYSIS — EXIT MULTIPLE DCF IMPLIED SHARE PRICE ($): WACC × FY31E ADJ. EBITDA MULTIPLE")
    put(ws_dcf, 67, 2, "WACC \\ Mult.", font=F_HDR, fill=FILL_LTBLUE, align=AL_C, border=B_HDR)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 3 + j
        f = f"=$D${D_TV_PARAM}" if dm == 0 else (f"=$D${D_TV_PARAM}+{dm}" if dm > 0 else f"=$D${D_TV_PARAM}{dm}")
        put(ws_dcf, 67, col, f, fmt=FMT_MULT, font=F_HDR, fill=FILL_MEDBLUE if dm == 0 else FILL_LTBLUE, align=AL_C, border=B_HDR)

    for i, dw in enumerate(w_steps):
        r = 68 + i
        fw = "=$C$17" if dw == 0 else (f"=$C$17+{dw}" if dw > 0 else f"=$C$17{dw}")
        put(ws_dcf, r, 2, fw, fmt=FMT_PCT2, font=F_HDR, fill=FILL_MEDBLUE if dw == 0 else FILL_LTBLUE, align=AL_C, border=B_HDR)
        for j, dm in enumerate(m_steps):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens2 = (
                f'=(SUMPRODUCT($C${D_UFCF}:$G${D_UFCF},1/(1+$B{r})^$C${D_PER}:$G${D_PER})'
                f'+($G${D_ADJ_EB}*{cl}$67)/(1+$B{r})^$G${D_PER}'
                f'-$C$11-$C$12-$C$13+$C$14+$C$15)/$C$9'
            )
            is_center = (dw == 0 and dm == 0)
            put(ws_dcf, r, col, f_sens2, fmt=FMT_PRICE, font=F_FORM_B if is_center else F_FORM,
                fill=FILL_MEDBLUE if is_center else FILL_WHITE, border=B_TOTAL if is_center else B_THIN)

    style_sheet_grid(ws_dcf, [44, 16, 16, 16, 14, 34, 13, 12, 16], freeze="B5")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (6 Global Hotel Peers + ABNB/RCL Reference)
    # =========================================================================
    set_banner(
        ws_comp, 14,
        "HYATT HOTELS CORPORATION (NYSE: H) — GLOBAL ASSET-LIGHT HOSPITALITY COMPARABLE COMPANIES",
        "Live Market Data as of Close 2026-11-27 (USD Millions, AC.PA converted at EUR/USD 1.0886) | Mandatory Quartile Statistics"
    )

    set_section(ws_comp, 4, 14, "A. CORE GLOBAL ASSET-LIGHT HOSPITALITY PEER GROUP & OPERATING / VALUATION BENCHMARKS")
    comp_hdrs = [
        "Company", "Ticker", "Share Price ($)", "Dil. Shares (M)", "Market Cap ($M)",
        "Gross Debt ($M)", "Cash & STI ($M)", "NCI ($M)", "Enterprise Value ($M)",
        "LTM EBITDA ($M)", "NTM EBITDA ($M)", "LTM EV/EBITDA", "NTM EV/EBITDA", "NTM P/E (x)"
    ]
    set_col_headers(ws_comp, 5, comp_hdrs)

    # Verified peer data from peers_verified.json (2026-11-27 close)
    # NTM (FY27E) EBITDA anchored from LTM EBITDA * consensus forward revenue/EBITDA growth [ASSUMPTION where consensus EBITDA unavailable]
    # Note: All peers use strictly comparable GAAP/yfinance EBITDA + NTM consensus P/E from yfinance!
    CORE_PEERS = [
        # (name, ticker, px_usd, shs, debt, cash, nci, ltm_ebitda, ntm_ebitda, ntm_eps_usd, note)
        ("Marriott International", "MAR", 421.01, 257.50, 17678.0, 453.0, 0.0, 5141.0, 5655.0, 13.51, "yfinance 2026-11-27 close; NTM EBITDA +10.0% [ASSUMPTION]"),
        ("Hilton Worldwide Holdings", "HLT", 369.94, 222.50, 13972.0, 774.0, 0.0, 3241.0, 3598.0, 10.45, "yfinance 2026-11-27 close; NTM EBITDA +11.0% [ASSUMPTION]"),
        ("IHG Hotels & Resorts", "IHG", 176.55, 144.95, 4541.0, 831.0, 0.0, 1286.0, 1402.0, 6.69, "yfinance 2026-11-27 NYSE ADR close; NTM EBITDA +9.0% [ASSUMPTION]"),
        ("Wyndham Hotels & Resorts", "WH", 81.71, 72.90, 2727.0, 71.0, 0.0, 524.0, 561.0, 5.35, "yfinance 2026-11-27 close; NTM EBITDA +7.0% [ASSUMPTION]"),
        ("Choice Hotels International", "CHH", 122.90, 44.51, 2279.0, 171.0, 0.0, 456.0, 483.0, 7.66, "yfinance 2026-11-27 close; NTM EBITDA +6.0% [ASSUMPTION]"),
        ("Accor S.A. (USD Equiv.)", "AC.PA", 53.01, 226.93, 5187.0, 1541.0, 483.0, 1125.0, 1215.0, 2.89, "yfinance 2026-11-27 close EUR 48.69 @ EUR/USD 1.0886; NTM EBITDA +8.0% [ASSUMPTION]"),
    ]
    REF_PEERS = [
        ("Airbnb, Inc. (Ref. Only)", "ABNB", 179.16, 596.74, 2406.0, 12590.0, 0.0, 3507.0, 3928.0, 6.39, "Alternative lodging reference (excluded from hotel quartiles)"),
        ("Royal Caribbean Group (Ref. Only)", "RCL", 315.35, 267.47, 23170.0, 851.0, 0.0, 7674.0, 8441.0, 20.51, "Leisure cruise reference (excluded from hotel quartiles)"),
    ]

    for idx, p in enumerate(CORE_PEERS):
        r = 6 + idx
        name, tkr, px, shs, dbt, csh, nci, leb, neb, neps, note = p
        put(ws_comp, r, 1, name, font=F_FORM_B, align=AL_L, border=B_THIN)
        put(ws_comp, r, 2, tkr, font=F_FORM_B, align=AL_C, border=B_THIN)
        put(ws_comp, r, 3, px, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment=note)
        put(ws_comp, r, 4, shs, fmt=FMT_SHS, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 5, f"=C{r}*D{r}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_comp, r, 6, dbt, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 7, csh, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 8, nci, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 9, f"=E{r}+F{r}+H{r}-G{r}", fmt=FMT_USD, font=F_FORM_B, border=B_THIN)
        put(ws_comp, r, 10, leb, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 11, neb, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment=note)
        put(ws_comp, r, 12, f'=IF(J{r}<=0,"NM",IFERROR(I{r}/J{r},"NM"))', fmt=FMT_MULT, font=F_FORM, border=B_THIN)
        put(ws_comp, r, 13, f'=IF(K{r}<=0,"NM",IFERROR(I{r}/K{r},"NM"))', fmt=FMT_MULT, font=F_FORM_B, border=B_THIN)
        put(ws_comp, r, 14, f'=IF({neps}<=0,"NM",IFERROR(C{r}/{neps},"NM"))', fmt=FMT_MULT, font=F_FORM, border=B_THIN)

    # Row 12: Blank visual separator row per comps-analysis spec
    # Rows 13..17: Mandatory Statistical Summary (Max, 75th, Median, 25th, Min) over Core Hotel Peers (Rows 6..11)
    stats = [
        (13, "Maximum", "MAX"),
        (14, "75th Percentile", "QUARTILE3"),
        (15, "Median", "MEDIAN"),
        (16, "25th Percentile", "QUARTILE1"),
        (17, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stats:
        is_med = (lbl == "Median")
        fill = FILL_MEDBLUE if is_med else FILL_GREY
        put(ws_comp, r, 1, lbl, font=F_FORM_B if is_med else F_FORM, fill=fill, align=AL_L, border=B_SUBTOT if is_med else B_THIN)
        for c in range(2, 12):
            put(ws_comp, r, c, "—", font=F_ITAL, fill=fill, align=AL_C, border=B_SUBTOT if is_med else B_THIN)
        for c in (12, 13, 14):
            cl = get_column_letter(c)
            if fn == "QUARTILE3":
                f = f"=QUARTILE({cl}6:{cl}11,3)"
            elif fn == "QUARTILE1":
                f = f"=QUARTILE({cl}6:{cl}11,1)"
            else:
                f = f"={fn}({cl}6:{cl}11)"
            put(ws_comp, r, c, f, fmt=FMT_MULT, font=F_FORM_B if is_med else F_FORM, fill=fill, border=B_SUBTOT if is_med else B_THIN)

    # Row 19: Hyatt Hotels Corporation (Subject Company — Live Links to DCF & IS!)
    r_h = 19
    put(ws_comp, r_h, 1, "Hyatt Hotels Corporation (Subject — Adj. EBITDA Basis)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    put(ws_comp, r_h, 2, "H", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_C, border=B_TOTAL)
    put(ws_comp, r_h, 3, "=DCF!C8", fmt=FMT_PRICE, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_comp, r_h, 4, "=DCF!C9", fmt=FMT_SHS, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_comp, r_h, 5, "=DCF!C10", fmt=FMT_USD, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_comp, r_h, 6, "=DCF!C11", fmt=FMT_USD, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_comp, r_h, 7, "=DCF!C14", fmt=FMT_USD, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_comp, r_h, 8, "=DCF!C13", fmt=FMT_USD, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_comp, r_h, 9, "=DCF!C16", fmt=FMT_USD, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_comp, r_h, 10, "='Income Statement'!H56", fmt=FMT_USD, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_TOTAL)  # FY26E Adj EBITDA (current run-rate)
    put(ws_comp, r_h, 11, "='Income Statement'!I56", fmt=FMT_USD, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_TOTAL)  # FY27E Adj EBITDA (NTM!)
    put(ws_comp, r_h, 12, f"=I{r_h}/J{r_h}", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_comp, r_h, 13, f"=I{r_h}/K{r_h}", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_comp, r_h, 14, "=C19/4.97", fmt=FMT_MULT, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)  # Consensus Forward Adj EPS $4.97

    # Section B: Reference Adjacent Leisure Peers (Excluded from Core Quartiles)
    set_section(ws_comp, 21, 14, "B. ADJACENT LEISURE REFERENCE PEERS (EXCLUDED FROM CORE HOTEL QUARTILES)")
    for idx, p in enumerate(REF_PEERS):
        r = 22 + idx
        name, tkr, px, shs, dbt, csh, nci, leb, neb, neps, note = p
        put(ws_comp, r, 1, name, font=F_ITAL, align=AL_L, border=B_THIN)
        put(ws_comp, r, 2, tkr, font=F_ITAL, align=AL_C, border=B_THIN)
        put(ws_comp, r, 3, px, fmt=FMT_PRICE, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment=note)
        put(ws_comp, r, 4, shs, fmt=FMT_SHS, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 5, f"=C{r}*D{r}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_comp, r, 6, dbt, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 7, csh, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 8, nci, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 9, f"=E{r}+F{r}+H{r}-G{r}", fmt=FMT_USD, font=F_FORM, border=B_THIN)
        put(ws_comp, r, 10, leb, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 11, neb, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
        put(ws_comp, r, 12, f'=IF(J{r}<=0,"NM",IFERROR(I{r}/J{r},"NM"))', fmt=FMT_MULT, font=F_FORM, border=B_THIN)
        put(ws_comp, r, 13, f'=IF(K{r}<=0,"NM",IFERROR(I{r}/K{r},"NM"))', fmt=FMT_MULT, font=F_FORM, border=B_THIN)
        put(ws_comp, r, 14, f'=IF({neps}<=0,"NM",IFERROR(C{r}/{neps},"NM"))', fmt=FMT_MULT, font=F_FORM, border=B_THIN)

    # Section C: Implied Hyatt Valuation from Core Global Hotel Peer NTM EV/EBITDA (Rows 25..31)
    set_section(ws_comp, 25, 14, "C. IMPLIED HYATT VALUATION — CORE HOTEL PEERS NTM (FY2027E) EV/EBITDA BENCHMARK")
    set_col_headers(ws_comp, 26, ["Benchmark Tier", "Applied Multiple", "Hyatt FY27E Adj. EBITDA ($M)", "Implied EV ($M)", "Less: Net Debt + NCI - EqInv ($M)", "Implied Equity Value ($M)", "Diluted Shares (M)", "Implied Share Price ($)"])

    tiers = [
        (27, "25th Percentile (Economy/Midscale Floor)", "=M16"),
        (28, "Core Hotel Peer Median (Primary Comps Anchor)", "=M15"),
        (29, "75th Percentile (Asset-Light Luxury Premium)", "=M14"),
    ]
    for r, lbl, m_ref in tiers:
        is_m = (r == 28)
        fill = FILL_MEDBLUE if is_m else FILL_WHITE
        put(ws_comp, r, 1, lbl, font=F_FORM_B if is_m else F_FORM, fill=fill, align=AL_L, border=B_SUBTOT if is_m else B_THIN)
        put(ws_comp, r, 2, m_ref, fmt=FMT_MULT, font=F_FORM_B if is_m else F_FORM, fill=fill, border=B_SUBTOT if is_m else B_THIN)
        put(ws_comp, r, 3, "=K19", fmt=FMT_USD1, font=F_FORM, fill=fill, border=B_SUBTOT if is_m else B_THIN)
        put(ws_comp, r, 4, f"=B{r}*C{r}", fmt=FMT_USD1, font=F_FORM, fill=fill, border=B_SUBTOT if is_m else B_THIN)
        put(ws_comp, r, 5, "=-(DCF!$C$11+DCF!$C$12+DCF!$C$13-DCF!$C$14-DCF!$C$15)", fmt=FMT_USD1, font=F_LINK, fill=fill, border=B_SUBTOT if is_m else B_THIN)
        put(ws_comp, r, 6, f"=D{r}+E{r}", fmt=FMT_USD1, font=F_FORM_B if is_m else F_FORM, fill=fill, border=B_SUBTOT if is_m else B_THIN)
        put(ws_comp, r, 7, "=DCF!$C$9", fmt=FMT_SHS, font=F_LINK, fill=fill, border=B_SUBTOT if is_m else B_THIN)
        put(ws_comp, r, 8, f"=F{r}/G{r}", fmt=FMT_PRICE, font=F_FORM_B if is_m else F_FORM, fill=fill, border=B_SUBTOT if is_m else B_THIN)

    style_sheet_grid(ws_comp, [34, 10, 14, 14, 15, 14, 14, 11, 16, 15, 15, 13, 13, 12], freeze="C6")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (50/25/25 Blend + SOTP Cross-Check + Football Field)
    # =========================================================================
    set_banner(
        ws_val, 8,
        "HYATT HOTELS CORPORATION (NYSE: H) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Standardized Rating Scale"
    )

    # Section A: Headline Valuation & Rating Summary (Rows 4..14)
    set_section(ws_val, 4, 8, "A. HEADLINE VALUATION & STANDARDIZED RATING SUMMARY")
    set_col_headers(ws_val, 5, ["Headline Metric", "Value", "Notes / Basis", "", "Blended Methodology Weights", "Mix %", "Implied ($/sh)", "Weighted ($/sh)"])

    # Right side: Blended Methodology Table (Rows 6..9 -> Total Row 10)
    # 50% DCF Perpetuity Growth / 25% DCF Exit Multiple / 25% Global Asset-Light Hospitality Comps!
    put(ws_val, 6, 5, "DCF — Perpetuity Growth (WACC 9.65%, g 3.00%)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 6, 6, 0.50, fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="50% target weight per intrinsic DCF primary framework [ASSUMPTION].")
    put(ws_val, 6, 7, f"=DCF!C{D_IMP_PX}", fmt=FMT_PRICE, font=F_LINK, border=B_THIN)
    put(ws_val, 6, 8, "=F6*G6", fmt=FMT_PRICE, font=F_FORM, border=B_THIN)

    put(ws_val, 7, 5, "DCF — Exit Multiple (15.5x FY31E Adj. EBITDA)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 7, 6, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="25% target weight anchoring terminal exit valuation [ASSUMPTION].")
    put(ws_val, 7, 7, f"=DCF!D{D_IMP_PX}", fmt=FMT_PRICE, font=F_LINK, border=B_THIN)
    put(ws_val, 7, 8, "=F7*G7", fmt=FMT_PRICE, font=F_FORM, border=B_THIN)

    put(ws_val, 8, 5, "Global Asset-Light Hospitality Comps (NTM EV/EBITDA)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 8, 6, 0.25, fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="25% target weight capturing public peer relative multiples [ASSUMPTION].")
    put(ws_val, 8, 7, "='Comparable Companies'!H28", fmt=FMT_PRICE, font=F_LINK, border=B_THIN)
    put(ws_val, 8, 8, "=F8*G8", fmt=FMT_PRICE, font=F_FORM, border=B_THIN)

    put(ws_val, 9, 5, "Sum-of-the-Parts (SOTP) Cross-Check (Fee + Owned RE)", font=F_ITAL, align=AL_L, border=B_THIN)
    put(ws_val, 9, 6, 0.00, fmt=FMT_PCT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="0% weight — independent real estate + fee SOTP cross-check.")
    put(ws_val, 9, 7, "=E29", fmt=FMT_PRICE, font=F_FORM, border=B_THIN)  # Links to SOTP Base in Section B!
    put(ws_val, 9, 8, "=F9*G9", fmt=FMT_PRICE, font=F_ITAL, border=B_THIN)

    put(ws_val, 10, 5, "Blended 12-Month Target Price (Unrounded)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    put(ws_val, 10, 6, "=SUM(F6:F9)", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_val, 10, 7, "100% Check", font=F_ITAL, fill=FILL_MEDBLUE, align=AL_C, border=B_TOTAL)
    put(ws_val, 10, 8, "=SUM(H6:H9)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)

    # Left side: Headline Summary Box (Cols A..C, Rows 6..15)
    put(ws_val, 6, 1, "Valuation Market Close Date", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 6, 2, "=DCF!G16", font=F_LINK, align=AL_C, border=B_THIN)
    put(ws_val, 6, 3, "Report Date: 2026-11-30", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_val, 7, 1, "Current Share Price (NYSE: H)", font=F_FORM_B, align=AL_L, border=B_THIN)
    put(ws_val, 7, 2, "=DCF!C8", fmt=FMT_PRICE, font=F_LINK_B, border=B_THIN)
    put(ws_val, 7, 3, "52-Week Range: $137.19 - $206.51", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_val, 8, 1, "Blended 12M Target Price (Raw)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 8, 2, "=H10", fmt=FMT_PRICE, font=F_FORM, border=B_THIN)
    put(ws_val, 8, 3, "50% DCF Perp / 25% DCF Exit / 25% Comps", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_val, 9, 1, "12-Month Price Target (Rounded to $1.00)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    put(ws_val, 9, 2, "=ROUND(B8,0)", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    put(ws_val, 9, 3, "Canonical 12M Price Target", font=F_ITAL, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)

    put(ws_val, 10, 1, "Implied 12-Month Expected Return (%)", font=F_FORM_B, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    put(ws_val, 10, 2, "=(B9/B7)-1", fmt=FMT_PCT, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)
    put(ws_val, 10, 3, "Price Return vs. $187.87 (excl. 0.3% div yield)", font=F_ITAL, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)

    put(ws_val, 11, 1, "Investment Rating (Standardized Scale)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    put(ws_val, 11, 2, '=IF(B10>=0.15,"Buy",IF(B10<=-0.10,"Sell","Hold"))', font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_C, border=B_TOTAL)
    put(ws_val, 11, 3, "Buy >=+15% | Hold -10%..+15% | Sell <=-10%", font=F_ITAL, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)

    put(ws_val, 12, 1, "Fully Diluted Shares (TSM, M)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 12, 2, "=DCF!C9", fmt=FMT_SHS, font=F_LINK, border=B_THIN)
    put(ws_val, 12, 3, "Basic: 93.39M (40.75M Cl A + 52.64M Cl B)", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_val, 13, 1, "Market Capitalization (Diluted, $M)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 13, 2, "=DCF!C10", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_val, 13, 3, "Basic Mkt Cap: $17,545.2M ($17.55B)", font=F_ITAL, align=AL_L, border=B_THIN)

    put(ws_val, 14, 1, "Current Enterprise Value ($M)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 14, 2, "=DCF!C16", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_val, 14, 3, "MktCap + GrossDebt + NCI - Cash/STI - EqInv", font=F_ITAL, align=AL_L, border=B_THIN)

    # Section B: Sum-of-the-Parts (SOTP) Valuation Cross-Check (Rows 17..30)
    set_section(ws_val, 17, 8, "B. SUM-OF-THE-PARTS (SOTP) CROSS-CHECK — ASSET-LIGHT FEE ENGINE VS. OWNED REAL ESTATE")
    set_col_headers(ws_val, 18, ["SOTP Component", "FY27E Metric ($M)", "Low Mult./Val", "Base Mult./Val", "High Mult./Val", "Low EV ($M)", "Base EV ($M)", "High EV ($M)"])

    # Asset-Light Fee Business: FY27E Gross Fees minus G&A/Overhead = FY27E M&F + Overhead Adj EBITDA (~Adj EBITDA - O&L EBITDA - Dist EBITDA)
    # Using live links from IS Col I (FY27E)!
    # Owned & Leased EBITDA (FY27E) = IS!I7 - IS!I16; Distribution EBITDA (FY27E) = IS!I8 - IS!I17; Fee + Corporate Net EBITDA = IS!I56 - O&L - Dist
    put(ws_val, 19, 1, "Management & Franchising (Net of Corp. Overhead)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 19, 2, "='Income Statement'!I56-('Income Statement'!I7-'Income Statement'!I16)-('Income Statement'!I8-'Income Statement'!I17)", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_val, 19, 3, 17.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Pure-play luxury franchisor multiple low 17.5x (vs. MAR 22x, HLT 26x, IHG 21x) [ASSUMPTION].")
    put(ws_val, 19, 4, 19.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Base 19.5x pure-play asset-light luxury fee multiple [ASSUMPTION].")
    put(ws_val, 19, 5, 21.5, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="High 21.5x narrowing gap to MAR/IHG [ASSUMPTION].")
    put(ws_val, 19, 6, "=B19*C19", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_val, 19, 7, "=B19*D19", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_val, 19, 8, "=B19*E19", fmt=FMT_USD1, font=F_FORM, border=B_THIN)

    put(ws_val, 20, 1, "Distribution Segment (ALG Vacations & Mr & Mrs Smith)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 20, 2, "='Income Statement'!I8-'Income Statement'!I17", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_val, 20, 3, 8.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Tour-operator/distribution multiple 8.0x-10.0x [ASSUMPTION].")
    put(ws_val, 20, 4, 9.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_val, 20, 5, 10.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_val, 20, 6, "=B20*C20", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_val, 20, 7, "=B20*D20", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_val, 20, 8, "=B20*E20", fmt=FMT_USD1, font=F_FORM, border=B_THIN)

    put(ws_val, 21, 1, "Remaining 17 Owned Hotels (Mgmt Disclosed Gross Value)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 21, 2, "='Income Statement'!I7-'Income Statement'!I16", fmt=FMT_USD1, font=F_LINK, border=B_THIN)
    put(ws_val, 21, 3, 2200.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: Hyatt Q3 2026 Supplemental Presentation Slide 14 ($2.2B-$2.5B estimated gross asset value).")
    put(ws_val, 21, 4, 2350.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_val, 21, 5, 2500.0, fmt=FMT_USD, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_val, 21, 6, "=C21", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_val, 21, 7, "=D21", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_val, 21, 8, "=E21", fmt=FMT_USD1, font=F_FORM, border=B_THIN)

    put(ws_val, 22, 1, "Tortuga Resorts Preferred Equity Investment (Dec 2025)", font=F_FORM, align=AL_L, border=B_THIN)
    put(ws_val, 22, 2, 200.0, fmt=FMT_USD1, font=F_INPUT, fill=FILL_GREY, border=B_THIN, comment="Source: Form 8-K filed Dec 30, 2025 ($200M preferred equity investment in TRQ Tortuga B.V.).")
    put(ws_val, 22, 3, 1.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_val, 22, 4, 1.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_val, 22, 5, 1.0, fmt=FMT_MULT, font=F_INPUT, fill=FILL_GREY, border=B_THIN)
    put(ws_val, 22, 6, "=B22*C22", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_val, 22, 7, "=B22*D22", fmt=FMT_USD1, font=F_FORM, border=B_THIN)
    put(ws_val, 22, 8, "=B22*E22", fmt=FMT_USD1, font=F_FORM, border=B_THIN)

    put(ws_val, 23, 1, "Total SOTP Implied Enterprise Value ($M)", font=F_FORM_B, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    for col in (6, 7, 8):
        cl = get_column_letter(col)
        put(ws_val, 23, col, f"=SUM({cl}19:{cl}22)", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)

    put(ws_val, 24, 1, "Less: Gross Debt + NCI - Cash & STI - Equity Method Inv.", font=F_FORM, align=AL_L, border=B_THIN)
    for col in (6, 7, 8):
        put(ws_val, 24, col, "=-(DCF!$C$11+DCF!$C$12+DCF!$C$13-DCF!$C$14-DCF!$C$15)", fmt=FMT_USD1, font=F_LINK, border=B_THIN)

    put(ws_val, 25, 1, "SOTP Implied Equity Value ($M)", font=F_FORM_B, fill=FILL_LTBLUE, align=AL_L, border=B_SUBTOT)
    for col in (6, 7, 8):
        cl = get_column_letter(col)
        put(ws_val, 25, col, f"={cl}23+{cl}24", fmt=FMT_USD1, font=F_FORM_B, fill=FILL_LTBLUE, border=B_SUBTOT)

    put(ws_val, 26, 1, "SOTP Implied Share Price ($/sh)", font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_L, border=B_TOTAL)
    for col in (6, 7, 8):
        cl = get_column_letter(col)
        put(ws_val, 26, col, f"={cl}25/DCF!$C$9", fmt=FMT_PRICE, font=F_FORM_B, fill=FILL_MEDBLUE, border=B_TOTAL)
    # Fix Row 9 G9 link to SOTP Base (G26)!
    ws_val.cell(9, 7).value = "=G26"

    # Section C: Football Field Valuation Range Table (Rows 29..36 — feeds chart_32!)
    set_section(ws_val, 29, 8, "C. VALUATION FOOTBALL FIELD SUMMARY ($/SHARE — FEEDS CHART 32)")
    set_col_headers(ws_val, 30, ["Valuation Methodology", "Weight", "Low ($/sh)", "Base / Mid ($/sh)", "High ($/sh)", "Implied Return (Base)", "Range Basis"])

    ff_rows = [
        (31, "52-Week Trading Range (Reference)", 0.00, 137.19, "=B7", 206.51, "yfinance 52W OHLCV through 2026-11-27"),
        (32, "DCF — Perpetuity Growth (WACC ±50bps, g ±25bps)", 0.50, "=DCF!D63", f"=DCF!C{D_IMP_PX}", "=DCF!F61", "5×5 Sensitivity Grid (±50bps WACC, ±25bps g)"),
        (33, "DCF — Exit Multiple (WACC ±50bps, Mult ±1.0x)", 0.25, "=DCF!D71", f"=DCF!D{D_IMP_PX}", "=DCF!F69", "5×5 Sensitivity Grid (±50bps WACC, ±1.0x Exit)"),
        (34, "Global Asset-Light Hotel Comps (NTM EV/EBITDA)", 0.25, "='Comparable Companies'!H27", "='Comparable Companies'!H28", "='Comparable Companies'!H29", "Core Peer 25th / Median / 75th NTM EV/EBITDA"),
        (35, "Sum-of-the-Parts (SOTP) Cross-Check", 0.00, "=F26", "=G26", "=H26", "Asset-Light Fees + $2.2B-$2.5B Owned RE + Tortuga Pref"),
        (36, "Blended 12-Month Target Price (50/25/25)", 1.00, "=0.5*C32+0.25*C33+0.25*C34", "=B9", "=0.5*E32+0.25*E33+0.25*E34", "Rounded to nearest $1.00"),
    ]
    for r, lbl, wt, lo, mid, hi, basis in ff_rows:
        is_tot = (r == 36)
        fill = FILL_MEDBLUE if is_tot else FILL_WHITE
        put(ws_val, r, 1, lbl, font=F_FORM_B if is_tot else F_FORM, fill=fill, align=AL_L, border=B_TOTAL if is_tot else B_THIN)
        put(ws_val, r, 2, wt, fmt=FMT_PCT, font=F_FORM_B if is_tot else F_FORM, fill=fill, border=B_TOTAL if is_tot else B_THIN)
        put(ws_val, r, 3, lo, fmt=FMT_PRICE, font=F_INPUT if isinstance(lo, float) else (F_FORM_B if is_tot else F_LINK), fill=fill, border=B_TOTAL if is_tot else B_THIN)
        put(ws_val, r, 4, mid, fmt=FMT_PRICE, font=F_FORM_B if is_tot else F_LINK, fill=fill, border=B_TOTAL if is_tot else B_THIN)
        put(ws_val, r, 5, hi, fmt=FMT_PRICE, font=F_INPUT if isinstance(hi, float) else (F_FORM_B if is_tot else F_LINK), fill=fill, border=B_TOTAL if is_tot else B_THIN)
        put(ws_val, r, 6, f"=(D{r}/$B$7)-1", fmt=FMT_PCT, font=F_FORM_B if is_tot else F_FORM, fill=fill, border=B_TOTAL if is_tot else B_THIN)
        ws_val.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        put(ws_val, r, 7, basis, font=F_ITAL, fill=fill, align=AL_L, border=B_TOTAL if is_tot else B_THIN)

    # Wire Scenarios Section F Summary Outputs (Rows 108..114 on Scenarios tab)
    scen_out = [
        (108, "Net Operating Revenue (Ex-Reimbursements)", "$M", f"='Revenue Model'!F{R_NET_OP_REV}", f"='Revenue Model'!H{R_NET_OP_REV}", f"='Revenue Model'!I{R_NET_OP_REV}", f"='Revenue Model'!M{R_NET_OP_REV}", FMT_USD),
        (109, "Gross Fees", "$M", f"='Revenue Model'!F{R_GROSS_FEES}", f"='Revenue Model'!H{R_GROSS_FEES}", f"='Revenue Model'!I{R_GROSS_FEES}", f"='Revenue Model'!M{R_GROSS_FEES}", FMT_USD),
        (110, "Total GAAP Revenue", "$M", f"='Revenue Model'!F{R_TOT_REV}", f"='Revenue Model'!H{R_TOT_REV}", f"='Revenue Model'!I{R_TOT_REV}", f"='Revenue Model'!M{R_TOT_REV}", FMT_USD),
        (111, "GAAP Operating Income (EBIT — SBC Expensed)", "$M", f"='Income Statement'!F{IS_EBIT}", f"='Income Statement'!H{IS_EBIT}", f"='Income Statement'!I{IS_EBIT}", f"='Income Statement'!M{IS_EBIT}", FMT_USD),
        (112, "Management Adjusted EBITDA (Non-GAAP)", "$M", f"='Income Statement'!F{IS_ADJ_EBITDA}", f"='Income Statement'!H{IS_ADJ_EBITDA}", f"='Income Statement'!I{IS_ADJ_EBITDA}", f"='Income Statement'!M{IS_ADJ_EBITDA}", FMT_USD),
        (113, "GAAP Diluted EPS", "$/sh", f"='Income Statement'!F{IS_EPS_DIL}", f"='Income Statement'!H{IS_EPS_DIL}", f"='Income Statement'!I{IS_EPS_DIL}", f"='Income Statement'!M{IS_EPS_DIL}", FMT_PRICE),
        (114, "GAAP Levered Free Cash Flow (CFO - CapEx)", "$M", f"='Cash Flow Statement'!F{CF_GAAP_FCF}", f"='Cash Flow Statement'!H{CF_GAAP_FCF}", f"='Cash Flow Statement'!I{CF_GAAP_FCF}", f"='Cash Flow Statement'!M{CF_GAAP_FCF}", FMT_USD),
        (115, "Blended 12M Target Price (Active Case)", "$/sh", "—", "—", "—", "='Valuation Summary'!B9", FMT_PRICE),
    ]
    for r, lbl, u, f25, f26, f27, f31, fmt in scen_out:
        is_t = (r in (112, 115))
        put(ws_scen, r, 1, lbl, font=F_FORM_B if is_t else F_FORM, fill=FILL_MEDBLUE if is_t else FILL_WHITE, align=AL_L, border=B_SUBTOT if is_t else B_THIN)
        put(ws_scen, r, 2, u, font=F_ITAL, fill=FILL_MEDBLUE if is_t else FILL_WHITE, align=AL_C, border=B_SUBTOT if is_t else B_THIN)
        for col, fv in [(3, f25), (4, f26), (5, f27), (6, f31)]:
            put(ws_scen, r, col, fv, fmt=fmt if fv != "—" else None, font=F_LINK_B if is_t else F_LINK, fill=FILL_MEDBLUE if is_t else FILL_WHITE, border=B_SUBTOT if is_t else B_THIN)
        if r <= 114:
            put(ws_scen, r, 7, f'=IF(D{r}<=0,"NM",(F{r}/D{r})^(1/5)-1)', fmt=FMT_PCT, font=F_FORM_B if is_t else F_FORM, fill=FILL_MEDBLUE if is_t else FILL_WHITE, border=B_SUBTOT if is_t else B_THIN)
        else:
            put(ws_scen, r, 7, "='Valuation Summary'!B10", fmt=FMT_PCT, font=F_LINK_B, fill=FILL_MEDBLUE, border=B_SUBTOT)

    # Schema-locked Val_* Workbook Defined Names for verify_coverage.py
    define_name(wb, "Val_AsOfDate", "DCF", "$G$16")
    define_name(wb, "Val_CurrentPrice", "Valuation Summary", "$B$7")
    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$8")
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$9")
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$10")
    define_name(wb, "Val_DilutedShares", "DCF", "$C$9")
    define_name(wb, "Val_MarketCap", "DCF", "$C$10")
    define_name(wb, "Val_GrossDebt", "DCF", "$C$11")
    define_name(wb, "Val_Preferred", "DCF", "$C$12")
    define_name(wb, "Val_NCI", "DCF", "$C$13")
    define_name(wb, "Val_CashAndSTInv", "DCF", "$C$14")
    define_name(wb, "Val_CurrentEV", "DCF", "$C$16")

    style_sheet_grid(ws_val, [44, 16, 22, 16, 44, 14, 16, 16], freeze="B6")

    wb.save(OUT_XLSX)
    print(f"Saved model to {OUT_XLSX}")


if __name__ == "__main__":
    build_workbook()

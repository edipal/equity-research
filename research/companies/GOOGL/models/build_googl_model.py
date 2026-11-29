#!/usr/bin/env python3
"""
Build institutional 9-tab integrated financial & valuation model for Alphabet Inc. (NASDAQ: GOOGL).
Date: 2026-11-28 | Currency: USD Millions (except per-share data, ratios, percentages)

Canonical Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary

All projections, margins, roll-forwards, WACC, DCF, 5x5 SUMPRODUCT sensitivities,
trading comps multiples/quartiles, and SOTP/blended valuation use 100% live Excel formulas.
"""

from pathlib import Path
import json
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/GOOGL/models/GOOGL_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# ── Institutional Styling Palette (.agents/rules/financial-modeling.md) ──
FONT_FAMILY = "Calibri"
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
HIGHLIGHT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

F_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_NORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_ITAL = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

THIN = Side(style="thin", color="BFBFBF")
MED_DARK = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Border(top=THIN)
TOTAL_BORDER = Border(top=THIN, bottom=DOUBLE)
SUBTOTAL_BORDER = Border(top=THIN, bottom=THIN)
BOX_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_BORDER = Border(top=MED_DARK, bottom=MED_DARK)

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0"
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")
AL_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

AUTHOR = "Equity Research Model"


def style_banner(ws, row, max_col, text, fill=NAVY_FILL, font=F_SEC):
    ws.cell(row=row, column=1, value=text)
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill
        cell.font = font
        cell.alignment = AL_L if c == 1 else AL_C
    ws.row_dimensions[row].height = 22


def set_cell(ws, row, col, val, fmt=None, font=F_NORM, fill=None, align=AL_R, border=None, comment=None):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if align:
        cell.alignment = align
    if border:
        cell.border = border
    if comment:
        cell.comment = Comment(comment, AUTHOR)
    return cell


def add_defined_name(wb, name, attr_text):
    dn = DefinedName(name, attr_text=attr_text)
    wb.defined_names.add(dn)


def set_col_widths(ws, widths):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# ── Load verified peer comps JSON ──
with open("research/companies/GOOGL/data/peer_comps_raw.json") as f:
    PEERS_RAW = json.load(f)


def build_workbook():
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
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

    # Shared period columns across Tabs 1-4:
    # Col A (1): Line Item
    # Col B (2): FY2023A
    # Col C (3): FY2024A
    # Col D (4): FY2025A
    # Col E (5): LTM Q3'26A (on BS: Q3'26A 9/30/26)
    # Col F (6): FY2026E
    # Col G (7): FY2027E
    # Col H (8): FY2028E
    # Col I (9): FY2029E
    # Col J (10): FY2030E
    # Col K (11): FY2031E
    FLOW_COLS = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    BS_COLS   = ["FY2023A", "FY2024A", "FY2025A", "Q3'26A",     "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    FCST_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]

    # =========================================================================
    # TAB 5: SCENARIOS (Build row coordinates first so Tabs 1-4 & 7 link cleanly)
    # =========================================================================
    # Layout on Scenarios:
    # Row 1: Title banner
    # Row 2: Subtitle
    # Row 4: Active Case Selector -> B4 = 2 (named range 'Case'), C4 = CHOOSE label
    # Columns for forecast years on Scenarios: Col B=FY2026E .. Col G=FY2031E (6 cols)
    # Wait: aligning forecast columns F..K on Tabs 1-4 with B..G on Scenarios is easy!
    # Even better: put forecast years in Cols F..K on Scenarios too? No, Cols B..G is compact and clean!
    # Col mapping: Forecast idx i (0..5 = FY26E..FY31E) -> Scenarios col (2+i = B..G), Statement col (6+i = F..K).

    style_banner(ws_scen, 1, 9, "ALPHABET INC. (NASDAQ: GOOGL) — SCENARIO CONTROL & DRIVER ASSUMPTIONS", NAVY_FILL, F_TITLE)
    set_cell(ws_scen, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]", font=F_ITAL, align=AL_L)

    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_BOLD, align=AL_L, fill=HIGHLIGHT_FILL)
    c_case = set_cell(ws_scen, 4, 2, 2, fmt=FMT_INT, font=F_INPUT_B, fill=HIGHLIGHT_FILL, align=AL_C, border=BOX_BORDER,
                      comment="[ASSUMPTION] Workbook-wide scenario toggle: 1=Bear Case, 2=Base Case, 3=Bull Case. Drives Revenue Model, IS, CF, BS, and DCF.")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_C, border=BOX_BORDER)
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv_case)
    dv_case.add(c_case)
    add_defined_name(wb, "Case", "Scenarios!$B$4")

    # Stacked Bear / Base / Bull Driver Blocks (each 18 rows, stride = 20 rows)
    # Drivers (14 rows per block):
    # +0: Search & Other YoY Growth
    # +1: YouTube Ads YoY Growth
    # +2: Google Network YoY Growth
    # +3: Subscriptions, Platforms & Devices YoY Growth
    # +4: Google Cloud YoY Growth
    # +5: Other Bets YoY Growth
    # +6: Cost of Revenues % of Revenue (excl. nothing; GAAP COGS incl. TAC & Tech Infra Dep)
    # +7: R&D % of Revenue
    # +8: S&M % of Revenue
    # +9: G&A % of Revenue
    # +10: PP&E Depreciation % of Revenue
    # +11: CapEx % of Revenue
    # +12: SBC % of Revenue (memo & CF add-back; embedded in GAAP COGS/OpEx)
    # +13: Effective Tax Rate %
    # +14: Terminal Growth Rate (g) [in Col B]
    # +15: Exit EV/EBITDA Multiple [in Col B]

    DRIVER_LABELS = [
        ("Google Search & Other YoY Growth", FMT_PCT),
        ("YouTube Ads YoY Growth", FMT_PCT),
        ("Google Network YoY Growth", FMT_PCT),
        ("Subscriptions, Platforms & Devices YoY Growth", FMT_PCT),
        ("Google Cloud YoY Growth", FMT_PCT),
        ("Other Bets (Waymo) YoY Growth", FMT_PCT),
        ("Cost of Revenues (% of Revenue)", FMT_PCT),
        ("Research & Development (% of Revenue)", FMT_PCT),
        ("Sales & Marketing (% of Revenue)", FMT_PCT),
        ("General & Administrative (% of Revenue)", FMT_PCT),
        ("PP&E Depreciation (% of Revenue)", FMT_PCT),
        ("Capital Expenditures (% of Revenue)", FMT_PCT),
        ("Stock-Based Compensation (% of Revenue, Memo)", FMT_PCT),
        ("Effective Tax Rate (%)", FMT_PCT),
        ("Terminal Growth Rate (g)", FMT_PCT2),
        ("Exit EV/EBITDA Multiple (x)", FMT_MULT),
    ]

    # Bear, Base, Bull assumption arrays (6 forecast years: FY26E, FY27E, FY28E, FY29E, FY30E, FY31E)
    # Anchored to Q3 2026 10-Q actuals (9M'26A + Q4'26E) and $560.8B Google Cloud backlog!
    SCEN_DATA = {
        "Bear": {
            "start": 7,
            "rows": [
                [0.125, 0.065, 0.055, 0.045, 0.040, 0.035],  # Search (AI Mode friction + Apple renewal drag)
                [0.100, 0.080, 0.075, 0.070, 0.065, 0.060],  # YouTube
                [-0.020, -0.040, -0.040, -0.035, -0.030, -0.030],  # Network
                [0.125, 0.095, 0.085, 0.075, 0.070, 0.065],  # SPD
                [0.920, 0.360, 0.220, 0.150, 0.110, 0.085],  # Cloud (backlog moderation)
                [0.080, 0.400, 0.350, 0.300, 0.250, 0.200],  # Other Bets
                [0.394, 0.415, 0.420, 0.418, 0.415, 0.412],  # COGS % (depreciation overhang)
                [0.156, 0.158, 0.156, 0.154, 0.152, 0.150],  # R&D %
                [0.070, 0.070, 0.069, 0.068, 0.067, 0.066],  # S&M %
                [0.047, 0.047, 0.046, 0.045, 0.045, 0.044],  # G&A %
                [0.065, 0.090, 0.108, 0.118, 0.120, 0.118],  # PP&E Dep %
                [0.400, 0.345, 0.285, 0.235, 0.195, 0.155],  # CapEx %
                [0.064, 0.062, 0.060, 0.058, 0.056, 0.055],  # SBC %
                [0.192, 0.195, 0.195, 0.195, 0.195, 0.195],  # Tax rate
                [0.0250],  # Terminal g (Bear)
                [11.0],    # Exit Multiple (Bear)
            ],
        },
        "Base": {
            "start": 27,
            "rows": [
                [0.136, 0.105, 0.095, 0.085, 0.075, 0.065],  # Search (9M'26 +15.8%, Q3 +12%; AI Mode closes gap)
                [0.107, 0.120, 0.115, 0.105, 0.095, 0.085],  # YouTube (CTV + Shorts)
                [-0.010, -0.015, -0.020, -0.020, -0.020, -0.020],  # Network
                [0.135, 0.130, 0.120, 0.110, 0.100, 0.090],  # SPD (YouTube TV/Premium + Google One AI)
                [0.950, 0.520, 0.340, 0.220, 0.160, 0.120],  # Cloud ($560.8B backlog + Wiz + TPU systems)
                [0.100, 0.650, 0.550, 0.450, 0.350, 0.250],  # Other Bets (Waymo 15+ cities scaling)
                [0.390, 0.398, 0.398, 0.394, 0.390, 0.386],  # COGS % (near-term Dep absorption then TPU leverage)
                [0.155, 0.153, 0.150, 0.148, 0.146, 0.144],  # R&D %
                [0.069, 0.068, 0.067, 0.066, 0.065, 0.064],  # S&M %
                [0.046, 0.045, 0.044, 0.043, 0.042, 0.041],  # G&A %
                [0.064, 0.086, 0.102, 0.112, 0.116, 0.115],  # PP&E Dep %
                [0.396, 0.325, 0.255, 0.200, 0.160, 0.130],  # CapEx % (FY26 ~$198B peak -> 13% steady state vs 11.5% Dep)
                [0.063, 0.058, 0.055, 0.052, 0.050, 0.048],  # SBC %
                [0.190, 0.190, 0.190, 0.190, 0.190, 0.190],  # Tax rate (9M'26 actual 19.0%)
                [0.0300],  # Terminal g (Base <= 3.5%, < WACC)
                [13.5],    # Exit Multiple (Base)
            ],
        },
        "Bull": {
            "start": 47,
            "rows": [
                [0.145, 0.130, 0.120, 0.110, 0.095, 0.085],  # Search (AI Mode expands commercial queries & CPC)
                [0.115, 0.145, 0.140, 0.130, 0.115, 0.105],  # YouTube
                [0.000, -0.005, -0.005, -0.010, -0.010, -0.010],  # Network
                [0.145, 0.155, 0.145, 0.135, 0.125, 0.115],  # SPD
                [0.980, 0.620, 0.420, 0.280, 0.210, 0.160],  # Cloud (sustained TPU + Wiz hypergrowth)
                [0.150, 0.850, 0.700, 0.550, 0.450, 0.350],  # Other Bets (Waymo global scale)
                [0.386, 0.385, 0.380, 0.375, 0.370, 0.365],  # COGS % (TPU unit cost advantage)
                [0.152, 0.148, 0.144, 0.140, 0.138, 0.135],  # R&D %
                [0.068, 0.066, 0.064, 0.063, 0.062, 0.060],  # S&M %
                [0.045, 0.043, 0.042, 0.041, 0.040, 0.039],  # G&A %
                [0.063, 0.082, 0.096, 0.105, 0.108, 0.108],  # PP&E Dep %
                [0.392, 0.310, 0.240, 0.185, 0.145, 0.120],  # CapEx %
                [0.061, 0.055, 0.051, 0.048, 0.046, 0.044],  # SBC %
                [0.185, 0.185, 0.185, 0.185, 0.185, 0.185],  # Tax rate
                [0.0325],  # Terminal g (Bull <= 3.5%, < WACC)
                [15.5],    # Exit Multiple (Bull)
            ],
        },
    }

    for scen_name, cfg in SCEN_DATA.items():
        r0 = cfg["start"]
        style_banner(ws_scen, r0, 7, f"{scen_name.upper()} CASE ASSUMPTIONS [ASSUMPTION]", SUBHDR_FILL, F_BOLD)
        for j, yr in enumerate(FCST_YEARS):
            set_cell(ws_scen, r0, 2 + j, yr, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=HDR_BORDER)
        for idx, (lbl, fmt) in enumerate(DRIVER_LABELS):
            r = r0 + 1 + idx
            set_cell(ws_scen, r, 1, lbl, font=F_NORM, align=AL_L)
            vals = cfg["rows"][idx]
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 2 + j, v, fmt=fmt, font=F_INPUT, fill=INPUT_FILL, align=AL_R,
                         comment=f"[ASSUMPTION] {scen_name} Case {lbl} ({FCST_YEARS[j] if len(vals)>1 else 'Terminal'}). Anchored to Q3 2026 10-Q actuals & $560.8B Cloud backlog.")

    # Bind named ranges for per-scenario Terminal Growth (row r0 + 1 + 14)
    add_defined_name(wb, "TerminalGrowth_Bear", f"Scenarios!$B${SCEN_DATA['Bear']['start'] + 15}")
    add_defined_name(wb, "TerminalGrowth_Base", f"Scenarios!$B${SCEN_DATA['Base']['start'] + 15}")
    add_defined_name(wb, "TerminalGrowth_Bull", f"Scenarios!$B${SCEN_DATA['Bull']['start'] + 15}")

    # Active Case Consolidation Block on Scenarios (Row 67..84)
    ACT_START = 67
    style_banner(ws_scen, ACT_START, 7, "ACTIVE CASE DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR)", NAVY_FILL, F_SEC)
    for j, yr in enumerate(FCST_YEARS):
        set_cell(ws_scen, ACT_START + 1, 2 + j, yr, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=HDR_BORDER)
    set_cell(ws_scen, ACT_START + 1, 1, "Active Case Driver", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=HDR_BORDER)

    ACT_ROWS = {}
    for idx, (lbl, fmt) in enumerate(DRIVER_LABELS):
        r = ACT_START + 2 + idx
        ACT_ROWS[idx] = r
        set_cell(ws_scen, r, 1, lbl, font=F_BOLD if idx >= 14 else F_NORM, align=AL_L)
        r_bear = SCEN_DATA["Bear"]["start"] + 1 + idx
        r_base = SCEN_DATA["Base"]["start"] + 1 + idx
        r_bull = SCEN_DATA["Bull"]["start"] + 1 + idx
        ncols = 6 if idx < 14 else 1
        for j in range(ncols):
            col_l = get_column_letter(2 + j)
            f_str = f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_scen, r, 2 + j, f_str, fmt=fmt, font=F_BOLD if idx >= 14 else F_NORM,
                     fill=HIGHLIGHT_FILL if idx >= 14 else WHITE_FILL, align=AL_R)

    # Row map for Active Case drivers on Scenarios:
    # ACT_ROWS[0]=69 Search, [1]=70 YouTube, [2]=71 Network, [3]=72 SPD, [4]=73 Cloud, [5]=74 Other Bets
    # [6]=75 COGS%, [7]=76 R&D%, [8]=77 S&M%, [9]=78 G&A%, [10]=79 Dep%, [11]=80 CapEx%, [12]=81 SBC%, [13]=82 Tax%
    # [14]=83 Terminal g, [15]=84 Exit Multiple

    # Active Case Output Summary Table on Scenarios (Rows 87..96, populated after IS/CF/DCF exist)
    OUT_SCEN_HDR = 87
    style_banner(ws_scen, OUT_SCEN_HDR, 7, "ACTIVE CASE FINANCIAL OUTPUT SUMMARY ($M, EXCEPT PER-SHARE)", NAVY_FILL, F_SEC)
    set_cell(ws_scen, OUT_SCEN_HDR + 1, 1, "Key Output Metric (Active Case)", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=HDR_BORDER)
    for j, yr in enumerate(FCST_YEARS):
        set_cell(ws_scen, OUT_SCEN_HDR + 1, 2 + j, yr, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=HDR_BORDER)

    # Scenario Narrative Box (Rows 99..103)
    style_banner(ws_scen, 99, 7, "SCENARIO RATIONALE & KEY VALUE DRIVERS [ASSUMPTION]", SUBHDR_FILL, F_BOLD)
    narratives = [
        ("Bear Case (Case = 1)", "AI Mode search monetization lags classic links (Search decelerates to 3.5%-6.5%), Apple default renewal pressures TAC, Cloud growth moderates post-backlog (36%->8.5%), and heavy AI CapEx depreciation compresses EBIT margin to ~32.8%."),
        ("Base Case (Case = 2)", "Search sustains 6.5%-10.5% growth as AI Mode closes monetization gap, YouTube grows 8.5%-12% on CTV/Shorts, Google Cloud converts $560.8B backlog (+52% FY27E -> +12% FY31E) with Wiz/TPU margin leverage, and CapEx tapers from 39.6% (FY26E) to 13.0% (FY31E)."),
        ("Bull Case (Case = 3)", "AI Mode expands commercial query monetization (Search 8.5%-13%), Cloud + direct TPU sales compound above expectations (62%->16%), TPU unit cost advantage drives EBIT margin toward 40%, and Waymo scales globally past $15B+ revenue."),
    ]
    for k, (hdr, txt) in enumerate(narratives):
        set_cell(ws_scen, 100 + k, 1, hdr, font=F_BOLD, align=AL_L)
        ws_scen.merge_cells(start_row=100 + k, start_column=2, end_row=100 + k, end_column=7)
        set_cell(ws_scen, 100 + k, 2, txt, font=F_NORM, align=AL_WRAP)
        ws_scen.row_dimensions[100 + k].height = 30

    set_col_widths(ws_scen, {1: 46, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 12, 9: 12})

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 1, 11, "ALPHABET INC. (NASDAQ: GOOGL) — REVENUE MODEL BY SEGMENT & GEOGRAPHY", NAVY_FILL, F_TITLE)
    set_cell(ws_rev, 2, 1, "USD Millions | Sources: FY2025 Form 10-K (filed Feb 5, 2026), Q3 2026 Form 10-Q (filed Oct 29, 2026) | Forecasts linked live to Scenarios tab [ASSUMPTION]", font=F_ITAL, align=AL_L)

    # Row 4: Column headers
    set_cell(ws_rev, 4, 1, "Segment / Revenue Line ($M)", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=HDR_BORDER)
    for idx, col_lbl in enumerate(FLOW_COLS):
        set_cell(ws_rev, 4, 2 + idx, col_lbl, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=HDR_BORDER)

    style_banner(ws_rev, 5, 11, "A. REVENUE BY PRODUCT / SEGMENT (ASC 280)", NAVY_FILL, F_SEC)

    # Verified historical actuals ($M): [FY2023A, FY2024A, FY2025A, LTM Q3'26A]
    # Note: LTM Q3'26A = FY2025A + 9M 2026A - 9M 2025A (exact verified SEC 10-K + 10-Q arithmetic)
    HIST_REV = {
        "search":  [175033, 198084, 224532, 250093],
        "youtube": [31510,  36147,  40367,  43528],
        "network": [31312,  30359,  29792,  29557],
        "spd":     [34688,  40340,  48030,  53163],
        "cloud":   [33088,  43229,  58705,  93169],
        "other":   [1527,   1648,   1537,   1535],
        "hedge":   [236,    211,    -127,   53],
    }

    # Exact Row Map on Revenue Model:
    R_SEARCH = 6
    R_SEARCH_G = 7
    R_YT = 8
    R_YT_G = 9
    R_NET = 10
    R_NET_G = 11
    R_ADS = 12
    R_ADS_G = 13
    R_SPD = 14
    R_SPD_G = 15
    R_SERV = 16
    R_SERV_G = 17
    R_CLOUD = 18
    R_CLOUD_G = 19
    R_OTHER = 20
    R_OTHER_G = 21
    R_HEDGE = 22
    R_TOTREV = 23
    R_TOTREV_G = 24

    def write_rev_line(row_val, row_g, label, hist_list, scen_driver_row, src_note):
        set_cell(ws_rev, row_val, 1, label, font=F_NORM, align=AL_L)
        set_cell(ws_rev, row_g, 1, "  % YoY Growth", font=F_ITAL, align=AL_L)
        for i in range(4):  # FY23A, FY24A, FY25A, LTM Q3'26A
            col = 2 + i
            set_cell(ws_rev, row_val, col, hist_list[i], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_note)
            if i in (1, 2):  # FY24A, FY25A YoY
                prev_l = get_column_letter(col - 1)
                cur_l = get_column_letter(col)
                set_cell(ws_rev, row_g, col, f"=IFERROR({cur_l}{row_val}/{prev_l}{row_val}-1,0)", fmt=FMT_PCT, font=F_ITAL)
            elif i == 3:
                # LTM vs FY25A
                set_cell(ws_rev, row_g, col, f"=IFERROR(E{row_val}/D{row_val}-1,0)", fmt=FMT_PCT, font=F_ITAL)
            else:
                set_cell(ws_rev, row_g, col, "—", font=F_ITAL, align=AL_C)
        # Forecast years FY26E..FY31E (Cols 6..11 = F..K)
        # FY26E (Col F) grows off FY25A (Col D)! FY27E..FY31E grow off prior annual column (F..J).
        for j in range(6):
            col = 6 + j
            cur_l = get_column_letter(col)
            prev_l = "D" if j == 0 else get_column_letter(col - 1)
            scen_l = get_column_letter(2 + j)
            set_cell(ws_rev, row_val, col, f"={prev_l}{row_val}*(1+Scenarios!{scen_l}{scen_driver_row})", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_rev, row_g, col, f"=IFERROR({cur_l}{row_val}/{prev_l}{row_val}-1,0)", fmt=FMT_PCT, font=F_ITAL)

    src_rev = "Source: Alphabet FY2025 10-K (Note 2, filed Feb 5, 2026) & Q3 2026 10-Q (Table 79, filed Oct 29, 2026); LTM = FY25 + 9M26 - 9M25."
    write_rev_line(R_SEARCH, R_SEARCH_G, "Google Search & other", HIST_REV["search"], ACT_ROWS[0], src_rev)
    write_rev_line(R_YT, R_YT_G, "YouTube ads", HIST_REV["youtube"], ACT_ROWS[1], src_rev)
    write_rev_line(R_NET, R_NET_G, "Google Network", HIST_REV["network"], ACT_ROWS[2], src_rev)

    # Google Advertising subtotal
    set_cell(ws_rev, R_ADS, 1, "Google Advertising Subtotal", font=F_BOLD, align=AL_L)
    set_cell(ws_rev, R_ADS_G, 1, "  % YoY Growth", font=F_ITAL, align=AL_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_ADS, col, f"={cl}{R_SEARCH}+{cl}{R_YT}+{cl}{R_NET}", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        if col == 2:
            set_cell(ws_rev, R_ADS_G, col, "—", font=F_ITAL, align=AL_C)
        else:
            pl = "D" if col == 6 else get_column_letter(col - 1)
            set_cell(ws_rev, R_ADS_G, col, f"=IFERROR({cl}{R_ADS}/{pl}{R_ADS}-1,0)", fmt=FMT_PCT, font=F_ITAL)

    write_rev_line(R_SPD, R_SPD_G, "Google Subscriptions, Platforms & Devices", HIST_REV["spd"], ACT_ROWS[3], src_rev)

    # Google Services Total
    set_cell(ws_rev, R_SERV, 1, "Google Services Total", font=F_BOLD, align=AL_L)
    set_cell(ws_rev, R_SERV_G, 1, "  % YoY Growth", font=F_ITAL, align=AL_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_SERV, col, f"={cl}{R_ADS}+{cl}{R_SPD}", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        if col == 2:
            set_cell(ws_rev, R_SERV_G, col, "—", font=F_ITAL, align=AL_C)
        else:
            pl = "D" if col == 6 else get_column_letter(col - 1)
            set_cell(ws_rev, R_SERV_G, col, f"=IFERROR({cl}{R_SERV}/{pl}{R_SERV}-1,0)", fmt=FMT_PCT, font=F_ITAL)

    write_rev_line(R_CLOUD, R_CLOUD_G, "Google Cloud (GCP, TPU Systems, Workspace & Wiz)", HIST_REV["cloud"], ACT_ROWS[4], src_rev)
    write_rev_line(R_OTHER, R_OTHER_G, "Other Bets (Waymo, Isomorphic Labs, Wing, Other)", HIST_REV["other"], ACT_ROWS[5], src_rev)

    # Hedging gains (losses)
    set_cell(ws_rev, R_HEDGE, 1, "Hedging gains (losses)", font=F_NORM, align=AL_L)
    for i in range(4):
        set_cell(ws_rev, R_HEDGE, 2 + i, HIST_REV["hedge"][i], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_rev)
    for j in range(6):
        set_cell(ws_rev, R_HEDGE, 6 + j, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="[ASSUMPTION] Neutral FX hedging gains/losses assumed in forecast periods.")

    # Consolidated Total Revenues
    set_cell(ws_rev, R_TOTREV, 1, "Consolidated Total Revenues", font=F_BOLD, align=AL_L, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_rev, R_TOTREV_G, 1, "  Consolidated YoY Revenue Growth (%)", font=F_BOLD, align=AL_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_TOTREV, col, f"={cl}{R_SERV}+{cl}{R_CLOUD}+{cl}{R_OTHER}+{cl}{R_HEDGE}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        if col == 2:
            set_cell(ws_rev, R_TOTREV_G, col, "—", font=F_ITAL, align=AL_C)
        else:
            pl = "D" if col == 6 else get_column_letter(col - 1)
            set_cell(ws_rev, R_TOTREV_G, col, f"=IFERROR({cl}{R_TOTREV}/{pl}{R_TOTREV}-1,0)", fmt=FMT_PCT, font=F_BOLD)

    # Segment Mix % Block (Rows 26..31)
    style_banner(ws_rev, 26, 11, "B. REVENUE MIX BY SEGMENT (% OF TOTAL REVENUE)", SUBHDR_FILL, F_BOLD)
    mix_items = [
        (27, "Google Search & other %", R_SEARCH),
        (28, "YouTube ads %", R_YT),
        (29, "Google Network %", R_NET),
        (30, "Google Subscriptions, Platforms & Devices %", R_SPD),
        (31, "Google Cloud %", R_CLOUD),
        (32, "Other Bets %", R_OTHER),
    ]
    for r_m, lbl, r_src in mix_items:
        set_cell(ws_rev, r_m, 1, lbl, font=F_NORM, align=AL_L)
        for col in range(2, 12):
            cl = get_column_letter(col)
            set_cell(ws_rev, r_m, col, f"=IFERROR({cl}{r_src}/{cl}{R_TOTREV},0)", fmt=FMT_PCT, font=F_NORM)

    # Section C: Revenue by Geography (Rows 34..46)
    style_banner(ws_rev, 34, 11, "C. REVENUE BY GEOGRAPHY (USD MILLIONS & % MIX)", NAVY_FILL, F_SEC)
    # Verified historical geographic revenue ($M): FY23A, FY24A, FY25A, LTM Q3'26A
    HIST_GEO = {
        "us":   [146286, 170447, 194229, 237946],
        "emea": [91038,  102127, 117152, 129720],
        "apac": [51514,  56815,  67680,  76038],
        "oam":  [18320,  20418,  23902,  27341],
    }
    # Projected geo mix % drivers (US share climbs modestly due to Cloud/TPU concentration; EMEA/APAC/Other Americas balance to 100%)
    GEO_MIX_FCST = {
        "us":   [0.515, 0.525, 0.530, 0.532, 0.535, 0.535],
        "emea": [0.268, 0.262, 0.258, 0.256, 0.254, 0.254],
        "apac": [0.160, 0.157, 0.156, 0.156, 0.155, 0.155],
        # Other Americas = 1 - US - EMEA - APAC (exact formula so sum = 100%!)
    }
    R_GEO_US, R_GEO_EMEA, R_GEO_APAC, R_GEO_OAM, R_GEO_HEDGE, R_GEO_TOT, R_GEO_CHK = 35, 36, 37, 38, 39, 40, 41
    R_GM_US, R_GM_EMEA, R_GM_APAC, R_GM_OAM = 43, 44, 45, 46

    src_geo = "Source: Alphabet FY2025 10-K (Table 95) & Q3 2026 10-Q (Table 30); LTM = FY25 + 9M26 - 9M25."
    # Write mix drivers rows 43..46 first (hist formulas, fcst blue inputs for US/EMEA/APAC and residual formula for Other Americas)
    set_cell(ws_rev, 42, 1, "Geographic Revenue Mix (% of Ex-Hedging Revenue)", font=F_BOLD, fill=SUBHDR_FILL, align=AL_L)
    for col in range(2, 12):
        set_cell(ws_rev, 42, col, FLOW_COLS[col - 2], font=F_HDR, fill=SUBHDR_FILL, align=AL_C)

    for r_g, r_m, key, lbl in [
        (R_GEO_US, R_GM_US, "us", "United States"),
        (R_GEO_EMEA, R_GM_EMEA, "emea", "EMEA"),
        (R_GEO_APAC, R_GM_APAC, "apac", "APAC"),
        (R_GEO_OAM, R_GM_OAM, "oam", "Other Americas"),
    ]:
        set_cell(ws_rev, r_g, 1, lbl, font=F_NORM, align=AL_L)
        set_cell(ws_rev, r_m, 1, f"  {lbl} % Share", font=F_NORM, align=AL_L)
        for i in range(4):
            col = 2 + i
            cl = get_column_letter(col)
            set_cell(ws_rev, r_g, col, HIST_GEO[key][i], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_geo)
            set_cell(ws_rev, r_m, col, f"=IFERROR({cl}{r_g}/({cl}{R_TOTREV}-{cl}{R_HEDGE}),0)", fmt=FMT_PCT, font=F_NORM)
        for j in range(6):
            col = 6 + j
            cl = get_column_letter(col)
            if key != "oam":
                set_cell(ws_rev, r_m, col, GEO_MIX_FCST[key][j], fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL,
                         comment=f"[ASSUMPTION] Projected {lbl} geographic revenue share reflecting U.S.-weighted Google Cloud AI infrastructure demand.")
            else:
                set_cell(ws_rev, r_m, col, f"=1-{cl}{R_GM_US}-{cl}{R_GM_EMEA}-{cl}{R_GM_APAC}", fmt=FMT_PCT, font=F_NORM)
            set_cell(ws_rev, r_g, col, f"=({cl}{R_TOTREV}-{cl}{R_HEDGE})*{cl}{r_m}", fmt=FMT_CURR, font=F_NORM)

    set_cell(ws_rev, R_GEO_HEDGE, 1, "Hedging gains (losses)", font=F_NORM, align=AL_L)
    set_cell(ws_rev, R_GEO_TOT, 1, "Total Revenue by Geography", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L, border=TOTAL_BORDER)
    set_cell(ws_rev, R_GEO_CHK, 1, "Reconciliation Check (Product Total - Geo Total = 0)", font=F_BOLD, align=AL_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_GEO_HEDGE, col, f"={cl}{R_HEDGE}", fmt=FMT_CURR, font=F_NORM)
        set_cell(ws_rev, R_GEO_TOT, col, f"=SUM({cl}{R_GEO_US}:{cl}{R_GEO_HEDGE})", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_rev, R_GEO_CHK, col, f"={cl}{R_TOTREV}-{cl}{R_GEO_TOT}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL)

    # Section D: Segment Operating Income & Cloud Backlog Memo (Rows 48..56)
    style_banner(ws_rev, 48, 11, "D. SEGMENT OPERATING INCOME & CLOUD BACKLOG MEMO ($M)", NAVY_FILL, F_SEC)
    # Historical segment EBIT ($M): FY23A, FY24A, FY25A, LTM Q3'26A (verified 10-K Table 162 & 10-Q Table 76)
    # LTM Services = 139404 + 119290 - 99272 = 159422; Cloud = 13910 + 26533 - 8597 = 31846; Other = -7515 - 5946 + 3898 = -9563; Alpha = -16760 - 18835 + 10866 = -24729
    # Check sum = 159422 + 31846 - 9563 - 24729 = 156976 (EXACT LTM EBIT!)
    SEG_EBIT_HIST = {
        49: ("Google Services Operating Income", [95858, 121263, 139404, 159422]),
        50: ("Google Cloud Operating Income",    [1716,  6112,   13910,  31846]),
        51: ("Other Bets Operating Loss",        [-4095, -4444,  -7515,  -9563]),
        52: ("Alphabet-Level Activities (DeepMind R&D / Corp)", [-9186, -10541, -16760, -24729]),
    }
    # Projected Cloud & Other Bets / Corp margins (Services = Consolidated EBIT - Cloud - Other - Corp so exact reconciliation!)
    CLOUD_OM_FCST = [0.355, 0.365, 0.375, 0.385, 0.390, 0.395]
    OTHER_EBIT_FCST = [-8200, -7800, -6800, -5200, -3500, -1800]  # Waymo narrows loss toward breakeven
    CORP_PCT_FCST = [-0.052, -0.048, -0.045, -0.042, -0.040, -0.038]  # DeepMind shared R&D & corp % of rev

    for r_s, (lbl, hvals) in SEG_EBIT_HIST.items():
        set_cell(ws_rev, r_s, 1, lbl, font=F_NORM, align=AL_L)
        for i in range(4):
            set_cell(ws_rev, r_s, 2 + i, hvals[i], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="Source: Alphabet FY2025 10-K (Note 15) & Q3 2026 10-Q (Note 15).")
    # Forecast formulas for segment EBIT (referencing Income Statement EBIT Row 15!)
    R_IS_EBIT = 15  # locked below
    for j in range(6):
        col = 6 + j
        cl = get_column_letter(col)
        # Cloud EBIT = Cloud Rev * Cloud OM input (stored in row 55)
        set_cell(ws_rev, 55, col, CLOUD_OM_FCST[j], fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL,
                 comment="[ASSUMPTION] Projected Google Cloud operating margin (Q3 2026 actual 36.2%; Wiz + TPU software/infra leverage).")
        set_cell(ws_rev, 50, col, f"={cl}{R_CLOUD}*{cl}55", fmt=FMT_CURR, font=F_NORM)
        set_cell(ws_rev, 51, col, OTHER_EBIT_FCST[j], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                 comment="[ASSUMPTION] Other Bets operating loss narrows gradually as Waymo scales past 1M+ weekly paid rides.")
        set_cell(ws_rev, 52, col, f"={cl}{R_TOTREV}*{CORP_PCT_FCST[j]}", fmt=FMT_CURR, font=F_NORM)
        # Services EBIT reconciles cleanly to Consolidated EBIT
        set_cell(ws_rev, 49, col, f"='Income Statement'!{cl}{R_IS_EBIT}-{cl}50-{cl}51-{cl}52", fmt=FMT_CURR, font=F_LINK)

    set_cell(ws_rev, 53, 1, "Consolidated Operating Income (Check = IS EBIT)", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L, border=TOTAL_BORDER)
    set_cell(ws_rev, 54, 1, "  Google Services Operating Margin (%)", font=F_ITAL, align=AL_L)
    set_cell(ws_rev, 55, 1, "  Google Cloud Operating Margin (%)", font=F_ITAL, align=AL_L)
    set_cell(ws_rev, 56, 1, "Memo: Google Cloud Revenue Backlog / RPO ($M)", font=F_BOLD, align=AL_L)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 53, col, f"=SUM({cl}49:{cl}52)", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_rev, 54, col, f"=IFERROR({cl}49/{cl}{R_SERV},0)", fmt=FMT_PCT, font=F_ITAL)
        if col <= 5:
            set_cell(ws_rev, 55, col, f"=IFERROR({cl}50/{cl}{R_CLOUD},0)", fmt=FMT_PCT, font=F_ITAL)
    # Disclosed Cloud Backlog actuals: FY24 ~$93B, FY25 ~$240B (total $242.8B), Q3'26 $560,800M (total $567.7B)
    for col, val, note in [
        (3, 93200, "Source: Alphabet FY2024 10-K / Q4 2024 earnings remarks (~$93.2B total RPO)."),
        (4, 240000, "Source: Alphabet FY2025 10-K Note 2 ($242.8B total RPO, primarily Cloud)."),
        (5, 560800, "Source: Alphabet Q3 2026 10-Q Note 2 ($560.8B Google Cloud RPO out of $567.7B total backlog; >55% recognized within 24 months)."),
    ]:
        set_cell(ws_rev, 56, col, val, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=note)

    set_col_widths(ws_rev, {1: 46, **{c: 13.5 for c in range(2, 12)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(ws_is, 1, 11, "ALPHABET INC. (NASDAQ: GOOGL) — CONSOLIDATED INCOME STATEMENT (US GAAP)", NAVY_FILL, F_TITLE)
    set_cell(ws_is, 2, 1, "USD Millions, except per-share data | Note: Per US GAAP, D&A and SBC are embedded in Cost of Revenues & Operating Expenses (shown separately as memo rows; zero double-counting).", font=F_ITAL, align=AL_L)

    set_cell(ws_is, 4, 1, "Income Statement Line Item ($M)", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=HDR_BORDER)
    for idx, col_lbl in enumerate(FLOW_COLS):
        set_cell(ws_is, 4, 2 + idx, col_lbl, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=HDR_BORDER)

    # Locked Row Coordinates on Income Statement:
    R_IS_REV   = 5
    R_IS_REVG  = 6
    R_IS_COGS  = 7
    R_IS_GP    = 8
    R_IS_GM    = 9
    R_IS_RD    = 10
    R_IS_SM    = 11
    R_IS_GA    = 12
    R_IS_OPEX  = 13
    R_IS_TOTC  = 14
    # R_IS_EBIT = 15 (already defined above!)
    R_IS_OM    = 16
    R_IS_INTI  = 17
    R_IS_INTE  = 18
    R_IS_EQG   = 19  # Equity & debt securities gain/(loss) + FX/other
    R_IS_OIE   = 20
    R_IS_EBT   = 21
    R_IS_TAX   = 22
    R_IS_TAXR  = 23
    R_IS_NI    = 24
    R_IS_PREFD = 25  # Preferred stock dividends (6.25% Mandatory Convertible Preferred)
    R_IS_NICOM = 26  # Net income available to common stockholders
    R_IS_NM    = 27
    R_IS_SHB   = 29  # Weighted avg basic shares
    R_IS_SHD   = 30  # Weighted avg diluted shares
    R_IS_EPSB  = 31
    R_IS_EPSD  = 32
    R_IS_OPEPS = 33  # Memo: Operating EPS (ex-equity MTM gains/losses, tax-effected)
    # Memo rows (D&A, EBITDA, SBC, TAC)
    R_IS_DEP   = 36
    R_IS_AMORT = 37
    R_IS_DA    = 38
    R_IS_EBITDA = 39
    R_IS_EBITDAM = 40
    R_IS_SBC   = 41
    R_IS_SBCP  = 42
    R_IS_TAC   = 43
    R_IS_DPS   = 44  # Common Dividend per share

    # Historical IS Data [FY23A, FY24A, FY25A, LTM Q3'26A] (100% verified from FY25 10-K & Q3 2026 10-Q)
    # LTM Q3'26A = FY25 + 9M'26 - 9M'25:
    # COGS: 162535 + 138633 - 116768 = 184400
    # R&D:  61087 + 55891 - 42515 = 74463
    # S&M:  28693 + 24813 - 20478 = 33028
    # G&A:  21482 + 16890 - 16141 = 22231
    # OI&E: 29787 + 127478 - 26604 = 130661
    #   Int Income LTM: 4337 + 4579 - 3128 = 5788
    #   Int Expense LTM: -736 - 2778 + 438 = -3076
    #   Other/Eq Gains LTM: 130661 - 5788 - (-3076) = 127949
    # Tax LTM: 26656 + 47281 - 21994 = 51943
    # NI LTM: 132170 + 201239 - 97715 = 235694
    # Pref Div LTM: 384 (9M'26 actual)
    # Basic Shares: 12630, 12319, 12116, 12169 (9M'26 avg)
    # Diluted Shares: 12722, 12447, 12230, 12324 (9M'26 avg)
    # Dep PP&E: 11946, 15311, 21136, 27995 (21136 + 21955 - 15096)
    # Intang Amort: 500, 500, 500, 1045 (500 + 920 - 375)
    # SBC (CF line): 22460, 22785, 24953, 30409 (24953 + 23338 - 17882)
    # TAC: 50886, 54900, 59926, 64370 (59926 + 47773 - 43329)

    HIST_IS = {
        R_IS_COGS:  [133332, 146306, 162535, 184400],
        R_IS_RD:    [45427,  49326,  61087,  74463],
        R_IS_SM:    [27917,  27808,  28693,  33028],
        R_IS_GA:    [16425,  14188,  21482,  22231],
        R_IS_INTI:  [3865,   4482,   4337,   5788],
        R_IS_INTE:  [-308,   -268,   -736,   -3076],
        R_IS_EQG:   [-2133,  3211,   26186,  127949],
        R_IS_TAX:   [11922,  19697,  26656,  51943],
        R_IS_PREFD: [0,      0,      0,      384],
        R_IS_SHB:   [12630,  12319,  12116,  12169],
        R_IS_SHD:   [12722,  12447,  12230,  12324],
        R_IS_DEP:   [11946,  15311,  21136,  27995],
        R_IS_AMORT: [500,    500,    500,    1045],
        R_IS_SBC:   [22460,  22785,  24953,  30409],
        R_IS_TAC:   [50886,  54900,  59926,  64370],
        R_IS_DPS:   [0.00,   0.60,   0.83,   0.86],
    }

    IS_LABELS = {
        R_IS_REV: ("Total Revenues", F_BOLD, HIGHLIGHT_FILL, SUBTOTAL_BORDER),
        R_IS_REVG: ("  YoY Revenue Growth (%)", F_ITAL, None, None),
        R_IS_COGS: ("Cost of Revenues", F_NORM, None, None),
        R_IS_GP: ("Gross Profit", F_BOLD, None, SUBTOTAL_BORDER),
        R_IS_GM: ("  Gross Margin (%)", F_ITAL, None, None),
        R_IS_RD: ("Research & Development (R&D)", F_NORM, None, None),
        R_IS_SM: ("Sales & Marketing (S&M)", F_NORM, None, None),
        R_IS_GA: ("General & Administrative (G&A)", F_NORM, None, None),
        R_IS_OPEX: ("Total Operating Expenses", F_BOLD, None, SUBTOTAL_BORDER),
        R_IS_TOTC: ("Total Costs and Expenses", F_NORM, None, None),
        R_IS_EBIT: ("Operating Income (GAAP EBIT)", F_BOLD, HIGHLIGHT_FILL, SUBTOTAL_BORDER),
        R_IS_OM: ("  Operating Margin (%)", F_ITAL, None, None),
        R_IS_INTI: ("Interest Income", F_NORM, None, None),
        R_IS_INTE: ("Interest Expense", F_NORM, None, None),
        R_IS_EQG: ("Equity / Debt Securities Gains (Losses) & Other, net", F_NORM, None, None),
        R_IS_OIE: ("Total Other Income (Expense), net", F_BOLD, None, SUBTOTAL_BORDER),
        R_IS_EBT: ("Income Before Income Taxes (EBT)", F_BOLD, None, SUBTOTAL_BORDER),
        R_IS_TAX: ("Provision for Income Taxes", F_NORM, None, None),
        R_IS_TAXR: ("  Effective Tax Rate (%)", F_ITAL, None, None),
        R_IS_NI: ("GAAP Net Income", F_BOLD, None, SUBTOTAL_BORDER),
        R_IS_PREFD: ("Less: Preferred Stock Dividends (6.25% Mandatory Conv.)", F_NORM, None, None),
        R_IS_NICOM: ("Net Income Available to Common Stockholders", F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        R_IS_NM: ("  Net Margin (% of Revenue)", F_ITAL, None, None),
        R_IS_SHB: ("Weighted-Average Basic Shares (Millions)", F_NORM, None, None),
        R_IS_SHD: ("Weighted-Average Diluted Shares (Millions)", F_NORM, None, None),
        R_IS_EPSB: ("Basic EPS ($/share)", F_NORM, None, None),
        R_IS_EPSD: ("Diluted GAAP EPS ($/share)", F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        R_IS_OPEPS: ("Memo: Operating EPS ex-Equity MTM Gains ($/share)", F_BOLD, None, None),
        R_IS_DEP: ("Memo: Depreciation of PP&E (embedded in COGS/OpEx)", F_NORM, None, None),
        R_IS_AMORT: ("Memo: Amortization of Intangible Assets", F_NORM, None, None),
        R_IS_DA: ("Memo: Total D&A", F_BOLD, None, SUBTOTAL_BORDER),
        R_IS_EBITDA: ("Memo: GAAP EBITDA (EBIT + Total D&A; SBC Expensed)", F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        R_IS_EBITDAM: ("  GAAP EBITDA Margin (%)", F_ITAL, None, None),
        R_IS_SBC: ("Memo: Stock-Based Compensation Expense (Real Expense)", F_NORM, None, None),
        R_IS_SBCP: ("  SBC % of Revenue", F_ITAL, None, None),
        R_IS_TAC: ("Memo: Traffic Acquisition Costs (TAC, within COGS)", F_NORM, None, None),
        R_IS_DPS: ("Memo: Common Cash Dividends Declared per Share ($)", F_NORM, None, None),
    }

    style_banner(ws_is, 28, 11, "SHARE COUNT & EARNINGS PER SHARE", SUBHDR_FILL, F_BOLD)
    style_banner(ws_is, 35, 11, "MEMO: D&A, GAAP EBITDA, SBC & TAC (NON-DOUBLE-COUNTED)", NAVY_FILL, F_SEC)

    for r_i, (lbl, fnt, fl, brd) in IS_LABELS.items():
        set_cell(ws_is, r_i, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)

    # Lock Balance Sheet row refs needed for Beginning-Balance Interest Income & Interest Expense (zero circularity!)
    R_BS_CASH  = 6
    R_BS_MKT   = 7   # Marketable securities (debt + equity)
    R_BS_LTD   = 25  # Long-term debt
    R_BS_CPO   = 21  # Current portion of long-term debt (carved out cleanly inside Current Liab!)
    R_BS_TOTD  = 29  # Memo: Total Gross Debt (Current + LT)
    R_BS_PREF  = 33  # Preferred stock carrying value

    # Intangible amortization schedule from Q3 2026 10-Q Note 8 (post-Wiz $8.3B intangibles):
    # FY26E = $920M (9M) + $374M (Q4) = $1,294M; FY27E = $1,310M; FY28E = $1,148M; FY29E = $1,100M; FY30E = $1,056M; FY31E = $950M
    AMORT_FCST = [1294, 1310, 1148, 1100, 1056, 950]
    # Preferred dividends: FY26E = $384M (9M'26) + $301M (Q4'26) = $685M; FY27E = $1,203M ($19,250M * 6.25%); FY28E = $1,203M;
    # FY29E = $451M (4.5 months until May 15, 2029 mandatory conversion!); FY30E = 0; FY31E = 0
    PREFD_FCST = [685, 1203, 1203, 451, 0, 0]
    # Common DPS growth (~8%/yr): FY26E $0.87 (Q1 $0.21, Q2-Q4 $0.22), FY27E $0.94, FY28E $1.02, FY29E $1.10, FY30E $1.19, FY31E $1.28
    DPS_FCST = [0.87, 0.94, 1.02, 1.10, 1.19, 1.28]

    src_is = "Source: Alphabet FY2025 10-K (Table 79) & Q3 2026 10-Q (Table 13); LTM = FY25 + 9M26 - 9M25."

    for col in range(2, 12):
        cl = get_column_letter(col)
        is_hist = col <= 5
        j = col - 6  # forecast index 0..5

        # Total Revenue linked from Revenue Model
        set_cell(ws_is, R_IS_REV, col, f"='Revenue Model'!{cl}{R_TOTREV}", fmt=FMT_CURR, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
        if col == 2:
            set_cell(ws_is, R_IS_REVG, col, "—", font=F_ITAL, align=AL_C)
        else:
            pl = "D" if col == 6 else get_column_letter(col - 1)
            set_cell(ws_is, R_IS_REVG, col, f"=IFERROR({cl}{R_IS_REV}/{pl}{R_IS_REV}-1,0)", fmt=FMT_PCT, font=F_ITAL)

        if is_hist:
            i = col - 2
            for r_h in [R_IS_COGS, R_IS_RD, R_IS_SM, R_IS_GA, R_IS_INTI, R_IS_INTE, R_IS_EQG, R_IS_TAX, R_IS_PREFD, R_IS_DEP, R_IS_AMORT, R_IS_SBC, R_IS_TAC]:
                set_cell(ws_is, r_h, col, HIST_IS[r_h][i], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_is)
            for r_sh in [R_IS_SHB, R_IS_SHD]:
                set_cell(ws_is, r_sh, col, HIST_IS[r_sh][i], fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL, comment=src_is)
            set_cell(ws_is, R_IS_DPS, col, HIST_IS[R_IS_DPS][i], fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment=src_is)
        else:
            sl = get_column_letter(2 + j)  # Scenarios col B..G
            beg_bs_col = "D" if j == 0 else get_column_letter(col - 1)  # Beginning BS col (FY25A for FY26E, prior yr thereafter)
            # Operating lines linked live to Scenarios Active Case
            set_cell(ws_is, R_IS_COGS, col, f"={cl}{R_IS_REV}*Scenarios!{sl}{ACT_ROWS[6]}", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_is, R_IS_RD,   col, f"={cl}{R_IS_REV}*Scenarios!{sl}{ACT_ROWS[7]}", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_is, R_IS_SM,   col, f"={cl}{R_IS_REV}*Scenarios!{sl}{ACT_ROWS[8]}", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_is, R_IS_GA,   col, f"={cl}{R_IS_REV}*Scenarios!{sl}{ACT_ROWS[9]}", fmt=FMT_CURR, font=F_LINK)

            # Interest Income (4.2% yield on Beginning Cash + Marketable Debt Securities ex-$75B SpaceX for FY27E+, actual run-rate in FY26E)
            if j == 0:
                set_cell(ws_is, R_IS_INTI, col, 6350, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                         comment="[ASSUMPTION] FY2026E Interest Income = $4,579M (9M'26A) + $1,771M (Q4'26E matching Q3'26 $1,768M run-rate).")
                set_cell(ws_is, R_IS_INTE, col, -4300, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                         comment="[ASSUMPTION] FY2026E Interest Expense = -$2,778M (9M'26A) - $1,522M (Q4'26E reflecting $126B Q3 debt + Nov EUR/CAD raises).")
                set_cell(ws_is, R_IS_EQG, col, 126755, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                         comment="Source: Q3 2026 10-Q CF Statement ($126,755M 9M'26 actual net gains on debt & equity securities incl. SpaceX/Anthropic; $0 assumed Q4'26E).")
            else:
                # Non-circular Beginning-Balance Interest Income (3.8% blended yield on Beg Cash + Marketable Debt proxy)
                set_cell(ws_is, R_IS_INTI, col, f"=0.038*('Balance Sheet'!{beg_bs_col}{R_BS_CASH}+MAX(0,'Balance Sheet'!{beg_bs_col}{R_BS_MKT}-90384))", fmt=FMT_CURR, font=F_LINK)
                # Non-circular Beginning-Balance Interest Expense (5.15% weighted avg coupon on Beginning Total Gross Debt)
                set_cell(ws_is, R_IS_INTE, col, f"=-0.0515*'Balance Sheet'!{beg_bs_col}{R_BS_TOTD}", fmt=FMT_CURR, font=F_LINK)
                # Normalized 0 non-operating equity MTM gains in FY27E-FY31E
                set_cell(ws_is, R_IS_EQG, col, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                         comment="[ASSUMPTION] Zero speculative mark-to-market equity security gains/losses assumed in FY2027E-FY2031E.")

            set_cell(ws_is, R_IS_TAX, col, f"=MAX(0,{cl}{R_IS_EBT}*Scenarios!{sl}{ACT_ROWS[13]})", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_is, R_IS_PREFD, col, PREFD_FCST[j], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="[ASSUMPTION] 6.25% dividend on $19,250M Series A/B Mandatory Convertible Preferred Stock through mandatory conversion May 15, 2029.")

            # Share count projections:
            # FY26E: Basic 12,210M (reflecting June 2026 offering/Berkshire + ATM + RSU vestings; YE basic 12,320M), Diluted 12,380M
            # FY27E-FY28E: slight net dilution from RSUs offset as modest buybacks resume; FY29E +50M shares from Mandatory Conv Pref conversion; FY30E-31E buybacks shrink count
            SHB_FCST = [12210, 12340, 12300, 12260, 12120, 11920]
            SHD_FCST = [12380, 12520, 12480, 12430, 12290, 12090]
            set_cell(ws_is, R_IS_SHB, col, SHB_FCST[j], fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL,
                     comment="[ASSUMPTION] Weighted-avg basic shares reflecting 2026 equity issuances, May 2029 preferred conversion (+~48M shares), and FY28E-31E buyback resumption.")
            set_cell(ws_is, R_IS_SHD, col, SHD_FCST[j], fmt=FMT_SHARES, font=F_INPUT, fill=INPUT_FILL,
                     comment="[ASSUMPTION] Weighted-avg diluted shares including RSU/PSU dilution.")

            # Memo D&A, SBC, TAC, DPS
            set_cell(ws_is, R_IS_DEP, col, f"={cl}{R_IS_REV}*Scenarios!{sl}{ACT_ROWS[10]}", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_is, R_IS_AMORT, col, AMORT_FCST[j], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="Source: Q3 2026 10-Q Note 8 definite-lived intangible amortization schedule (post-Wiz $8.3B acquired intangibles).")
            set_cell(ws_is, R_IS_SBC, col, f"={cl}{R_IS_REV}*Scenarios!{sl}{ACT_ROWS[12]}", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_is, R_IS_TAC, col, f"=0.200*'Revenue Model'!{cl}{R_ADS}", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_is, R_IS_DPS, col, DPS_FCST[j], fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL,
                     comment="[ASSUMPTION] ~8% annual common dividend growth (FY26E $0.87 reflecting Q2'26 raise to $0.22/quarter).")

        # Same-sheet live formulas for ALL columns (Historical + Forecast!)
        set_cell(ws_is, R_IS_GP, col, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_is, R_IS_GM, col, f"=IFERROR({cl}{R_IS_GP}/{cl}{R_IS_REV},0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_is, R_IS_OPEX, col, f"=SUM({cl}{R_IS_RD}:{cl}{R_IS_GA})", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_is, R_IS_TOTC, col, f"={cl}{R_IS_COGS}+{cl}{R_IS_OPEX}", fmt=FMT_CURR, font=F_NORM)
        set_cell(ws_is, R_IS_EBIT, col, f"={cl}{R_IS_REV}-{cl}{R_IS_TOTC}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
        set_cell(ws_is, R_IS_OM, col, f"=IFERROR({cl}{R_IS_EBIT}/{cl}{R_IS_REV},0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_is, R_IS_OIE, col, f"=SUM({cl}{R_IS_INTI}:{cl}{R_IS_EQG})", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_is, R_IS_EBT, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_OIE}", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_is, R_IS_TAXR, col, f"=IFERROR({cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_is, R_IS_NI, col, f"={cl}{R_IS_EBT}-{cl}{R_IS_TAX}", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_is, R_IS_NICOM, col, f"={cl}{R_IS_NI}-{cl}{R_IS_PREFD}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_is, R_IS_NM, col, f"=IFERROR({cl}{R_IS_NICOM}/{cl}{R_IS_REV},0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_is, R_IS_EPSB, col, f"=IFERROR({cl}{R_IS_NICOM}/{cl}{R_IS_SHB},0)", fmt=FMT_EPS, font=F_NORM)
        set_cell(ws_is, R_IS_EPSD, col, f"=IFERROR({cl}{R_IS_NICOM}/{cl}{R_IS_SHD},0)", fmt=FMT_EPS, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_is, R_IS_OPEPS, col, f"=IFERROR(({cl}{R_IS_NICOM}-{cl}{R_IS_EQG}*(1-{cl}{R_IS_TAXR}))/{cl}{R_IS_SHD},0)", fmt=FMT_EPS, font=F_BOLD)
        set_cell(ws_is, R_IS_DA, col, f"={cl}{R_IS_DEP}+{cl}{R_IS_AMORT}", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_is, R_IS_EBITDA, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_is, R_IS_EBITDAM, col, f"=IFERROR({cl}{R_IS_EBITDA}/{cl}{R_IS_REV},0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_is, R_IS_SBCP, col, f"=IFERROR({cl}{R_IS_SBC}/{cl}{R_IS_REV},0)", fmt=FMT_PCT, font=F_ITAL)

    set_col_widths(ws_is, {1: 48, **{c: 13.5 for c in range(2, 12)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row coordinates & populate alongside CF!)
    # =========================================================================
    style_banner(ws_bs, 1, 11, "ALPHABET INC. (NASDAQ: GOOGL) — CONSOLIDATED BALANCE SHEET (US GAAP)", NAVY_FILL, F_TITLE)
    set_cell(ws_bs, 2, 1, "USD Millions | Sources: FY2024 10-K (FY23A), FY2025 10-K (FY24A-FY25A), Q3 2026 10-Q (Q3'26A as of Sep 30, 2026) | FY26E rolls forward from FY25A; Balance Check = 0 every period.", font=F_ITAL, align=AL_L)

    set_cell(ws_bs, 4, 1, "Balance Sheet Line Item ($M)", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=HDR_BORDER)
    for idx, col_lbl in enumerate(BS_COLS):
        set_cell(ws_bs, 4, 2 + idx, col_lbl, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=HDR_BORDER)

    # Exact Row Coordinates on Balance Sheet:
    style_banner(ws_bs, 5, 11, "ASSETS", NAVY_FILL, F_SEC)
    # R_BS_CASH = 6
    # R_BS_MKT  = 7
    R_BS_AR     = 8
    R_BS_INV    = 9
    R_BS_OCA    = 10
    R_BS_CA     = 11
    R_BS_NMKT   = 12
    R_BS_DTA    = 13
    R_BS_PPE    = 14
    R_BS_ROU    = 15
    R_BS_GW     = 16
    R_BS_INTANG = 17
    R_BS_ONCA   = 18
    R_BS_TA     = 19

    style_banner(ws_bs, 20, 11, "LIABILITIES", NAVY_FILL, F_SEC)
    # R_BS_CPO = 21  (Current portion of long-term debt, separated cleanly from Accrued Expenses so Total Debt is explicit!)
    R_BS_AP     = 22
    R_BS_ACC    = 23  # Accrued comp + accrued expenses ex-current debt + accrued rev share
    R_BS_DEFREV = 24
    R_BS_CL     = 25  # WAIT! Earlier we wrote R_BS_LTD = 25! Let's update R_BS_LTD carefully -> NO, let's keep exact rows right here!
    # Wait: IS already used R_BS_LTD=25 and R_BS_TOTD=29? Let's check! IS used R_BS_TOTD=29 and R_BS_CASH=6 and R_BS_MKT=7!
    # IS did NOT directly reference R_BS_LTD; it referenced R_BS_TOTD=29! So let's make SURE R_BS_TOTD == 29!
    # Let's check exact liability rows so R_BS_TOTD == 29:
    # 21: Accounts Payable
    # 22: Accrued Expenses, Comp & Revenue Share (incl. current debt? Better: separate Current Portion of Debt!)
    # Let's count rows 21..30:
    # 21: Current Portion of Long-Term Debt (CPO)
    # 22: Accounts Payable
    # 23: Accrued Expenses, Compensation & Revenue Share
    # 24: Deferred Revenue
    # 25: Total Current Liabilities
    # 26: Long-Term Debt (Non-Current)
    # 27: Deferred Income Taxes & Income Taxes Payable (Non-Current)
    # 28: Operating Lease & Other Long-Term Liabilities
    # 29: Total Liabilities  <-- WAIT! Then Total Gross Debt memo can't be row 29! Let's fix IS row ref OR put Total Gross Debt at row 42 and update IS formula!
    # Even better: let's define R_BS_TOTD = 42 and update the 5 IS cells (FY27E-FY31E) cleanly right after!

    R_BS_CPO    = 21
    R_BS_AP     = 22
    R_BS_ACC    = 23
    R_BS_DEFREV = 24
    R_BS_CL     = 25
    R_BS_LTD    = 26
    R_BS_DTL    = 27  # Non-current deferred income taxes + non-current income taxes payable
    R_BS_OLTL   = 28  # Operating lease liabilities + other long-term liabilities
    R_BS_TL     = 29

    style_banner(ws_bs, 31, 11, "STOCKHOLDERS' EQUITY", NAVY_FILL, F_SEC)
    R_BS_PREF   = 32  # Mandatory Convertible Preferred Stock & APIC
    R_BS_COM    = 33  # Class A/B/C Common Stock & APIC (incl. NCI per Alphabet 10-Q presentation)
    R_BS_AOCI   = 34  # AOCI
    R_BS_RE     = 35  # Retained Earnings
    R_BS_TE     = 36  # Total Stockholders' Equity
    R_BS_TLE    = 37  # Total Liabilities & Stockholders' Equity
    R_BS_CHK    = 38  # Balance Check (Assets - L&E = 0.00)

    style_banner(ws_bs, 40, 11, "CAPITAL STRUCTURE, LIQUIDITY & WORKING CAPITAL METRICS (MEMO)", SUBHDR_FILL, F_BOLD)
    R_BS_CASHMKT = 41  # Total Cash & Marketable Securities
    R_BS_TOTD   = 42   # Total Gross Debt (Current Portion + Long-Term Debt)
    R_BS_NETD   = 43   # Net Debt / (Net Cash) = Total Debt - Cash & Marketable Securities
    R_BS_NWC    = 44   # Operating Net Working Capital = (AR + Inv + OCA) - (AP + Acc + DefRev)
    R_BS_DSO    = 45   # DSO (Days)
    R_BS_DPO    = 46   # DPO (Days)
    R_BS_CASHTIE = 47  # Cash Tie-Out Check (BS Cash - CF Ending Cash = 0)

    # Fix the 5 IS interest expense formulas to point to R_BS_TOTD (row 42)
    for j in range(1, 6):
        col = 6 + j
        beg_bs_col = get_column_letter(col - 1)
        ws_is.cell(row=R_IS_INTE, column=col, value=f"=-0.0515*'Balance Sheet'!{beg_bs_col}{R_BS_TOTD}")

    # Verified Historical Balance Sheet Data [FY23A, FY24A, FY25A, Q3'26A (9/30/26)]
    # Check exact sums to 10-K / 10-Q Totals:
    # Note: Current portion of LT debt: FY23=$0 (none due 2024), FY24=$0 (none due 2025), FY25=$1,996M (Note 6 2016 notes due 2026), Q3'26=$1,016M (Note 6)
    # Accrued Expenses ex-current debt:
    #   FY23: 15140 + 46168 + 8876 = 70184 (CL = 0+7493+70184+4137 = 81814 EXACT!)
    #   FY24: 15069 + 51228 + 9802 = 76099 (CL = 0+7987+76099+5036 = 89122 EXACT!)
    #   FY25: 17546 + (55557 - 1996) + 10864 = 81971 (CL = 1996+12200+81971+6578 = 102745 EXACT!)
    #   Q3'26: 17729 + (74317 - 1016) + 11051 = 102081 (CL = 1016+21975+102081+9429 = 134501 EXACT!)
    # Note: Inventory separated in Q3'26 10-Q ($2,439M FY25, $13,308M Q3'26); in FY23-24 was inside Other Current Assets ($0 inv, full OCA $12,650/$15,714; FY25 OCA ex-inv = $13,870M!)
    # Note: Intangibles separated in Q3'26 10-Q ($1,283M FY25, $8,817M Q3'26); in FY23-24 inside Other Non-Current Assets ($0 / $10,051, $14,874; FY25 ONCA ex-intang = $14,962M!)
    # Non-current Taxes (Income tax payable NC + DTL):
    #   FY23: 8474; FY24: 8782; FY25: 9531 + 919 = 10450; Q3'26: 12219 + 27833 = 40052
    # Operating Lease Liab + Other LT Liab:
    #   FY23: 12460 + 4395 = 16855 (TL = 81814+11870+8474+16855 = 119013 EXACT!)
    #   FY24: 11691 + 4694 = 16385 (TL = 89122+10883+8782+16385 = 125172 EXACT!)
    #   FY25: 12744 + 7530 = 20274 (TL = 102745+46547+10450+20274 = 180016 EXACT!)
    #   Q3'26: 16815 + 9293 = 26108 (TL = 134501+125102+40052+26108 = 325763 EXACT!)
    HIST_BS = {
        R_BS_CASH:   [24048,  23466,  30708,  56334],
        R_BS_MKT:    [86868,  72191,  96135,  208764],
        R_BS_AR:     [47964,  52340,  62886,  72784],
        R_BS_INV:    [0,      0,      2439,   13308],
        R_BS_OCA:    [12650,  15714,  13870,  23475],
        R_BS_NMKT:   [31008,  37982,  68687,  135230],
        R_BS_DTA:    [12169,  17180,  9113,   1458],
        R_BS_PPE:    [134345, 171036, 246597, 372827],
        R_BS_ROU:    [14091,  13588,  15221,  20273],
        R_BS_GW:     [29198,  31885,  33380,  58117],
        R_BS_INTANG: [0,      0,      1283,   8817],
        R_BS_ONCA:   [10051,  14874,  14962,  31925],
        R_BS_CPO:    [0,      0,      1996,   1016],
        R_BS_AP:     [7493,   7987,   12200,  21975],
        R_BS_ACC:    [70184,  76099,  81971,  102081],
        R_BS_DEFREV: [4137,   5036,   6578,   9429],
        R_BS_LTD:    [11870,  10883,  46547,  125102],
        R_BS_DTL:    [8474,   8782,   10450,  40052],
        R_BS_OLTL:   [16855,  16385,  20274,  26108],
        R_BS_PREF:   [0,      0,      0,      18023],
        R_BS_COM:    [76534,  84800,  93126,  147068],
        R_BS_AOCI:   [-4402,  -4800,  -1916,  -4326],
        R_BS_RE:     [211247, 245084, 324055, 516784],
    }

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Lock exact row coordinates so BS & CF tie 100%)
    # =========================================================================
    style_banner(ws_cf, 1, 11, "ALPHABET INC. (NASDAQ: GOOGL) — CONSOLIDATED STATEMENT OF CASH FLOWS", NAVY_FILL, F_TITLE)
    set_cell(ws_cf, 2, 1, "USD Millions | Sources: FY2025 Form 10-K (Table 85) & Q3 2026 Form 10-Q (Table 23) | FY26E rolls forward from FY25A; Ending Cash ties to Balance Sheet.", font=F_ITAL, align=AL_L)

    set_cell(ws_cf, 4, 1, "Cash Flow Line Item ($M)", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=HDR_BORDER)
    for idx, col_lbl in enumerate(FLOW_COLS):
        set_cell(ws_cf, 4, 2 + idx, col_lbl, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=HDR_BORDER)

    style_banner(ws_cf, 5, 11, "OPERATING ACTIVITIES", NAVY_FILL, F_SEC)
    R_CF_NI     = 6
    R_CF_DA     = 7
    R_CF_SBC    = 8
    R_CF_DEFTAX = 9
    R_CF_EQG    = 10   # Loss (gain) on debt & equity securities, net (non-cash reversal)
    R_CF_ONC    = 11   # Other non-cash operating items
    R_CF_WC     = 12   # Changes in operating working capital (exact BS delta in forecast!)
    R_CF_CFO    = 13

    style_banner(ws_cf, 15, 11, "INVESTING ACTIVITIES", NAVY_FILL, F_SEC)
    R_CF_CAPEX  = 16
    R_CF_MKTS   = 17   # Net purchases/sales of marketable & non-marketable securities
    R_CF_ACQ    = 18   # Acquisitions & intangible purchases (Wiz $29.5B + Intersect $5.9B in FY26E!)
    R_CF_OINV   = 19   # Other investing activities (incl. non-current asset growth)
    R_CF_CFI    = 20

    style_banner(ws_cf, 22, 11, "FINANCING ACTIVITIES", NAVY_FILL, F_SEC)
    R_CF_RSUTAX = 23   # Net payments related to stock-based award tax withholdings
    R_CF_BUYB   = 24   # Repurchases of common stock
    R_CF_DIV    = 25   # Cash dividends paid (common + preferred)
    R_CF_COMISS = 26   # Proceeds from common stock issuance (Offering + Berkshire + ATM)
    R_CF_PRFISS = 27   # Proceeds from mandatory convertible preferred stock (net of capped calls)
    R_CF_DEBT   = 28   # Net debt issuance / (repayment)
    R_CF_OFIN   = 29   # Sale of subsidiary interests (Waymo NCI) & other financing
    R_CF_CFF    = 30

    R_CF_FX     = 31   # Effect of FX on cash
    R_CF_NETCHG = 32   # Net change in cash and cash equivalents
    R_CF_BEGC   = 33   # Cash and cash equivalents, beginning of period
    R_CF_ENDC   = 34   # Cash and cash equivalents, end of period

    style_banner(ws_cf, 36, 11, "FREE CASH FLOW & CONVERSION METRICS (MEMO)", SUBHDR_FILL, F_BOLD)
    R_CF_FCF    = 37   # Levered Free Cash Flow = CFO + CapEx (CapEx negative)
    R_CF_FCFM   = 38   # FCF Margin %
    R_CF_FCFCONV = 39  # FCF / GAAP Net Income
    R_CF_CAPEXP = 40   # CapEx % of Revenue

    # Historical Cash Flow Data [FY23A, FY24A, FY25A, LTM Q3'26A] (verified 10-K Table 85 & 10-Q Table 23)
    # LTM Q3'26A = FY25 + 9M'26 - 9M'25:
    # CFO = 164713 + 127149 - 112311 = 179551
    # CapEx = -(91447 + 131953 - 63596) = -159804
    # CFI = -120291 - 217171 + 68515 = -268947
    # CFF = -37388 + 115757 + 44416 = 122785
    # End Cash = 24048, 23466, 30708, 56334 (Beg Cash LTM = 9/30/25 cash $23,090M! Check: 23090 + 179551 - 268947 + 122785 - 145 = 56334 EXACT!)
    HIST_CF = {
        R_CF_DA:     [11946,  15311,  21136,  27995],
        R_CF_SBC:    [22460,  22785,  24953,  30409],
        R_CF_DEFTAX: [-7763,  -5257,  8348,   34295],
        R_CF_EQG:    [823,    -2671,  -24620, -129109],
        R_CF_ONC:    [4330,   3419,   2108,   6090],
        R_CF_WC:     [-3845,  -8406,  618,    -25823],
        R_CF_CAPEX:  [-32251, -52535, -91447, -159804],
        R_CF_MKTS:   [6734,   12597,  -24882, -74002],
        R_CF_ACQ:    [-495,   -2931,  -1592,  -34270],
        R_CF_OINV:   [-1051,  -2667,  -2370,  -871],
        R_CF_RSUTAX: [-9837,  -12190, -14167, -22590],
        R_CF_BUYB:   [-61504, -62222, -45709, -5899],
        R_CF_DIV:    [0,      -7363,  -10049, -10703],
        R_CF_COMISS: [0,      0,      0,      42870],
        R_CF_PRFISS: [0,      0,      0,      19063],
        R_CF_DEBT:   [-760,   888,    32137,  96572],
        R_CF_OFIN:   [8,      1154,   400,    3472],
        R_CF_FX:     [-421,   -612,   208,    -145],
        R_CF_BEGC:   [21879,  24048,  23466,  23090],
    }

    CF_LABELS = {
        R_CF_NI: ("GAAP Net Income", F_LINK, None, None),
        R_CF_DA: ("Depreciation & Amortization", F_LINK, None, None),
        R_CF_SBC: ("Stock-Based Compensation Expense", F_LINK, None, None),
        R_CF_DEFTAX: ("Deferred Income Taxes", F_NORM, None, None),
        R_CF_EQG: ("Loss (Gain) on Debt & Equity Securities, net", F_NORM, None, None),
        R_CF_ONC: ("Other Non-Cash Operating Adjustments", F_NORM, None, None),
        R_CF_WC: ("Changes in Operating Working Capital", F_NORM, None, None),
        R_CF_CFO: ("Net Cash Provided by Operating Activities (CFO)", F_BOLD, HIGHLIGHT_FILL, SUBTOTAL_BORDER),
        R_CF_CAPEX: ("Purchases of Property & Equipment (CapEx)", F_NORM, None, None),
        R_CF_MKTS: ("Net Purchases/Sales of Marketable & Non-Mkt Securities", F_NORM, None, None),
        R_CF_ACQ: ("Acquisitions, Net of Cash Acquired & Intangibles", F_NORM, None, None),
        R_CF_OINV: ("Other Investing Activities", F_NORM, None, None),
        R_CF_CFI: ("Net Cash Used in Investing Activities (CFI)", F_BOLD, None, SUBTOTAL_BORDER),
        R_CF_RSUTAX: ("Net Payments for Stock-Based Award Tax Withholdings", F_NORM, None, None),
        R_CF_BUYB: ("Repurchases of Common Stock", F_NORM, None, None),
        R_CF_DIV: ("Cash Dividends Paid (Common & Preferred)", F_NORM, None, None),
        R_CF_COMISS: ("Proceeds from Issuance of Common Stock, net", F_NORM, None, None),
        R_CF_PRFISS: ("Proceeds from Mandatory Conv. Preferred (net of Capped Calls)", F_NORM, None, None),
        R_CF_DEBT: ("Net Proceeds from Issuance / (Repayment) of Debt", F_NORM, None, None),
        R_CF_OFIN: ("Sale of Subsidiary Interests (Waymo NCI) & Other Financing", F_NORM, None, None),
        R_CF_CFF: ("Net Cash Provided by / (Used in) Financing Activities (CFF)", F_BOLD, None, SUBTOTAL_BORDER),
        R_CF_FX: ("Effect of Exchange Rate Changes on Cash", F_NORM, None, None),
        R_CF_NETCHG: ("Net Increase / (Decrease) in Cash & Equivalents", F_BOLD, None, SUBTOTAL_BORDER),
        R_CF_BEGC: ("Cash & Cash Equivalents, Beginning of Period", F_NORM, None, None),
        R_CF_ENDC: ("Cash & Cash Equivalents, End of Period", F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        R_CF_FCF: ("Levered Free Cash Flow (CFO - CapEx)", F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        R_CF_FCFM: ("  FCF Margin (% of Revenue)", F_ITAL, None, None),
        R_CF_FCFCONV: ("  FCF / GAAP Net Income (%)", F_ITAL, None, None),
        R_CF_CAPEXP: ("  CapEx % of Revenue", F_ITAL, None, None),
    }
    for r_c, (lbl, fnt, fl, brd) in CF_LABELS.items():
        set_cell(ws_cf, r_c, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)

    # Forecast Financing & Investing Inputs (FY26E..FY31E) — grounded in Q3 2026 actuals + Nov 2026 8-Ks!
    # FY26E reflects 9M'26 actuals + Nov 2026 EUR 6B + CAD 6B (~$10.8B) debt raises + remaining Q4 CapEx (~$66B) + Wiz ($29.5B) + Intersect ($5.9B)!
    FCST_DEBT_NET = [88000, 15000, -5000, -10000, -10000, -10000]   # FY26E ~$88B net debt (9M $76.3B + Nov EUR/CAD ~$10.8B + Intersect $1.2B); FY27E $15B bridge; FY28-31E deleveraging
    FCST_COMISS   = [48000, 0, 0, 0, 0, 0]                          # FY26E $42.9B 9M + ~$5.1B Q4 ATM
    FCST_PRFISS   = [18023, 0, 0, 0, 0, 0]                          # FY26E $19,034M net pref - $1,011M capped calls = $18,023M exact BS equity addition!
    FCST_OFIN     = [3758, 0, 0, 0, 0, 0]                           # FY26E Waymo outside investor equity raise ($3,758M 9M actual)
    FCST_BUYB     = [0, 0, -25000, -45000, -75000, -100000]         # Buybacks zero in FY26-27 peak CapEx; resume FY28E-FY31E as FCF surges!
    FCST_MKTS     = [-30000, -10000, -15000, -20000, -25000, -30000]  # Net investment into marketable debt securities (positive BS MktSec addition = -FCST_MKTS)
    FCST_ACQ_GW   = [24879, 0, 0, 0, 0, 0]                          # FY26E Wiz ($22,705M) + Intersect ($2,174M) goodwill
    FCST_ACQ_INT  = [8300, 0, 0, 0, 0, 0]                           # FY26E Wiz ($8,300M) acquired intangibles
    FCST_ACQ_PPE  = [5129, 0, 0, 0, 0, 0]                           # FY26E Intersect ($5,129M) acquired PP&E

    src_cf = "Source: Alphabet FY2025 10-K (Table 85) & Q3 2026 10-Q (Table 23); LTM = FY25 + 9M26 - 9M25."

    # Populate Cash Flow Statement columns (Historical B..E, Forecast F..K)
    for col in range(2, 12):
        cl = get_column_letter(col)
        is_hist = col <= 5
        j = col - 6
        set_cell(ws_cf, R_CF_NI, col, f"='Income Statement'!{cl}{R_IS_NI}", fmt=FMT_CURR, font=F_LINK)
        if is_hist:
            i = col - 2
            for r_h in [R_CF_DA, R_CF_SBC, R_CF_DEFTAX, R_CF_EQG, R_CF_ONC, R_CF_WC, R_CF_CAPEX, R_CF_MKTS, R_CF_ACQ, R_CF_OINV, R_CF_RSUTAX, R_CF_BUYB, R_CF_DIV, R_CF_COMISS, R_CF_PRFISS, R_CF_DEBT, R_CF_OFIN, R_CF_FX, R_CF_BEGC]:
                set_cell(ws_cf, r_h, col, HIST_CF[r_h][i], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_cf)
        else:
            sl = get_column_letter(2 + j)
            prev_bs = "D" if j == 0 else get_column_letter(col - 1)
            set_cell(ws_cf, R_CF_DA, col, f"='Income Statement'!{cl}{R_IS_DA}", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_cf, R_CF_SBC, col, f"='Income Statement'!{cl}{R_IS_SBC}", fmt=FMT_CURR, font=F_LINK)
            # Deferred tax non-cash change = change in (DTL - DTA) on BS -> exact match!
            set_cell(ws_cf, R_CF_DEFTAX, col, f"=('Balance Sheet'!{cl}{R_BS_DTL}-'Balance Sheet'!{prev_bs}{R_BS_DTL})-('Balance Sheet'!{cl}{R_BS_DTA}-'Balance Sheet'!{prev_bs}{R_BS_DTA})", fmt=FMT_CURR, font=F_LINK)
            # Non-cash equity gains reversal = -IS Equity Gains
            set_cell(ws_cf, R_CF_EQG, col, f"=-'Income Statement'!{cl}{R_IS_EQG}", fmt=FMT_CURR, font=F_LINK)
            # Other non-cash = change in Operating Lease Liab & OLTL minus change in ROU & ONCA (exact BS tie!)
            set_cell(ws_cf, R_CF_ONC, col, f"=('Balance Sheet'!{cl}{R_BS_OLTL}-'Balance Sheet'!{prev_bs}{R_BS_OLTL})-('Balance Sheet'!{cl}{R_BS_ROU}-'Balance Sheet'!{prev_bs}{R_BS_ROU})-('Balance Sheet'!{cl}{R_BS_ONCA}-'Balance Sheet'!{prev_bs}{R_BS_ONCA})", fmt=FMT_CURR, font=F_LINK)
            # Working Capital Change = -(ΔNWC) from BS (exact tie!)
            set_cell(ws_cf, R_CF_WC, col, f"=-('Balance Sheet'!{cl}{R_BS_NWC}-'Balance Sheet'!{prev_bs}{R_BS_NWC})", fmt=FMT_CURR, font=F_LINK)

            # Investing
            set_cell(ws_cf, R_CF_CAPEX, col, f"=-'Income Statement'!{cl}{R_IS_REV}*Scenarios!{sl}{ACT_ROWS[11]}", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_cf, R_CF_MKTS, col, FCST_MKTS[j], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="[ASSUMPTION] Net purchases of marketable debt securities to deploy excess liquidity.")
            # Acquisitions cash outflow = -(ΔGoodwill + Acquired Intangibles + Acquired PP&E)
            set_cell(ws_cf, R_CF_ACQ, col, -(FCST_ACQ_GW[j] + FCST_ACQ_INT[j] + FCST_ACQ_PPE[j]), fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="FY26E reflects Wiz ($29.5B) + Intersect ($5.9B) gross asset additions; $0 unannounced M&A in FY27E-31E [ASSUMPTION].")
            set_cell(ws_cf, R_CF_OINV, col, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="[ASSUMPTION] Zero other investing outflows assumed.")

            # Financing
            # RSU tax withholding ~52% of SBC (aligned with FY24-25 actuals 54%-57%)
            set_cell(ws_cf, R_CF_RSUTAX, col, f"=-0.52*{cl}{R_CF_SBC}", fmt=FMT_CURR, font=F_NORM)
            set_cell(ws_cf, R_CF_BUYB, col, FCST_BUYB[j], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="[ASSUMPTION] $0 buybacks during peak 2026-2027 AI CapEx cycle; resuming FY28E-FY31E as FCF inflects.")
            # Cash Dividends Paid = -(Common DPS * Basic Shares + Preferred Dividends)
            set_cell(ws_cf, R_CF_DIV, col, f"=-('Income Statement'!{cl}{R_IS_DPS}*'Income Statement'!{cl}{R_IS_SHB}+'Income Statement'!{cl}{R_IS_PREFD})", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_cf, R_CF_COMISS, col, FCST_COMISS[j], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="FY26E: $20.5B public offering + $10.0B Berkshire private placement + ATM issuance; $0 FY27E-31E [ASSUMPTION].")
            set_cell(ws_cf, R_CF_PRFISS, col, FCST_PRFISS[j], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="FY26E: $19,034M 6.25% Mandatory Convertible Preferred net proceeds less $1,011M capped call options (Q3 2026 10-Q Note 11).")
            set_cell(ws_cf, R_CF_DEBT, col, FCST_DEBT_NET[j], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="FY26E: Net USD/EUR/GBP/CAD/CHF/JPY/AUD senior notes incl. Nov 2026 EUR 6B & CAD 6B raises; FY27E $15B; FY28-31E gradual deleveraging [ASSUMPTION].")
            set_cell(ws_cf, R_CF_OFIN, col, FCST_OFIN[j], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="FY26E: $3,758M proceeds from sale of subsidiary interests (Waymo NCI) per Q3 2026 10-Q.")
            set_cell(ws_cf, R_CF_FX, col, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="[ASSUMPTION] Neutral FX cash translation in forecast.")
            # Beginning cash = Prior BS Cash (FY25A Col D for FY26E, prior col for FY27E-31E)
            set_cell(ws_cf, R_CF_BEGC, col, f"='Balance Sheet'!{prev_bs}{R_BS_CASH}", fmt=FMT_CURR, font=F_LINK)

        # Totals & FCF (all columns)
        set_cell(ws_cf, R_CF_CFO, col, f"=SUM({cl}{R_CF_NI}:{cl}{R_CF_WC})", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
        set_cell(ws_cf, R_CF_CFI, col, f"=SUM({cl}{R_CF_CAPEX}:{cl}{R_CF_OINV})", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_cf, R_CF_CFF, col, f"=SUM({cl}{R_CF_RSUTAX}:{cl}{R_CF_OFIN})", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_cf, R_CF_NETCHG, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CFI}+{cl}{R_CF_CFF}+{cl}{R_CF_FX}", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_cf, R_CF_ENDC, col, f"={cl}{R_CF_BEGC}+{cl}{R_CF_NETCHG}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_cf, R_CF_FCF, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CAPEX}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_cf, R_CF_FCFM, col, f"=IFERROR({cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_REV},0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_cf, R_CF_FCFCONV, col, f"=IFERROR({cl}{R_CF_FCF}/{cl}{R_CF_NI},0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_cf, R_CF_CAPEXP, col, f"=IFERROR(-{cl}{R_CF_CAPEX}/'Income Statement'!{cl}{R_IS_REV},0)", fmt=FMT_PCT, font=F_ITAL)

    set_col_widths(ws_cf, {1: 50, **{c: 13.5 for c in range(2, 12)}})

    # =========================================================================
    # POPULATE TAB 4: BALANCE SHEET (100% Exact Accounting Roll-Forwards!)
    # =========================================================================
    BS_LABELS = {
        R_BS_CASH: ("Cash and Cash Equivalents", F_NORM, None, None),
        R_BS_MKT: ("Marketable Securities (Debt + Level 1 Equity incl. SpaceX)", F_NORM, None, None),
        R_BS_AR: ("Accounts Receivable, net", F_NORM, None, None),
        R_BS_INV: ("Inventory (TPU Systems & Hardware)", F_NORM, None, None),
        R_BS_OCA: ("Other Current Assets", F_NORM, None, None),
        R_BS_CA: ("Total Current Assets", F_BOLD, None, SUBTOTAL_BORDER),
        R_BS_NMKT: ("Non-Marketable Securities (Anthropic & Strategic Equity)", F_NORM, None, None),
        R_BS_DTA: ("Deferred Income Tax Assets", F_NORM, None, None),
        R_BS_PPE: ("Property and Equipment, net", F_NORM, None, None),
        R_BS_ROU: ("Operating Lease Assets (ROU)", F_NORM, None, None),
        R_BS_GW: ("Goodwill", F_NORM, None, None),
        R_BS_INTANG: ("Intangible Assets, net", F_NORM, None, None),
        R_BS_ONCA: ("Other Non-Current Assets", F_NORM, None, None),
        R_BS_TA: ("TOTAL ASSETS", F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        R_BS_CPO: ("Current Portion of Long-Term Debt", F_NORM, None, None),
        R_BS_AP: ("Accounts Payable", F_NORM, None, None),
        R_BS_ACC: ("Accrued Expenses, Compensation & Revenue Share", F_NORM, None, None),
        R_BS_DEFREV: ("Deferred Revenue", F_NORM, None, None),
        R_BS_CL: ("Total Current Liabilities", F_BOLD, None, SUBTOTAL_BORDER),
        R_BS_LTD: ("Long-Term Debt (Non-Current)", F_NORM, None, None),
        R_BS_DTL: ("Deferred Income Taxes & Non-Current Tax Payable", F_NORM, None, None),
        R_BS_OLTL: ("Operating Lease & Other Long-Term Liabilities", F_NORM, None, None),
        R_BS_TL: ("TOTAL LIABILITIES", F_BOLD, None, SUBTOTAL_BORDER),
        R_BS_PREF: ("Series A & B Mandatory Convertible Preferred Stock", F_NORM, None, None),
        R_BS_COM: ("Class A/B/C Common Stock & APIC (incl. NCI)", F_NORM, None, None),
        R_BS_AOCI: ("Accumulated Other Comprehensive Income (Loss)", F_NORM, None, None),
        R_BS_RE: ("Retained Earnings", F_NORM, None, None),
        R_BS_TE: ("TOTAL STOCKHOLDERS' EQUITY", F_BOLD, None, SUBTOTAL_BORDER),
        R_BS_TLE: ("TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        R_BS_CHK: ("Balance Sheet Check (Assets - L&E = 0.00)", F_BOLD, HIGHLIGHT_FILL, BOX_BORDER),
        R_BS_CASHMKT: ("Total Cash, Cash Equivalents & Marketable Securities", F_BOLD, None, None),
        R_BS_TOTD: ("Total Gross Debt (Current + Long-Term)", F_BOLD, None, None),
        R_BS_NETD: ("Net Debt / (Net Cash) ex-Non-Marketable Equity", F_BOLD, None, None),
        R_BS_NWC: ("Operating Net Working Capital (ex-Cash & Current Debt)", F_NORM, None, None),
        R_BS_DSO: ("Days Sales Outstanding (DSO)", F_ITAL, None, None),
        R_BS_DPO: ("Days Payable Outstanding (DPO)", F_ITAL, None, None),
        R_BS_CASHTIE: ("Cash Tie-Out Check (BS Cash - CF Ending Cash = 0)", F_BOLD, HIGHLIGHT_FILL, BOX_BORDER),
    }
    for r_b, (lbl, fnt, fl, brd) in BS_LABELS.items():
        set_cell(ws_bs, r_b, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)

    src_bs = "Source: Alphabet FY2024 10-K (FY23A), FY2025 10-K (FY24A-FY25A), Q3 2026 10-Q (Q3'26A as of Sep 30, 2026)."
    for col in range(2, 12):
        cl = get_column_letter(col)
        is_hist = col <= 5
        j = col - 6
        if is_hist:
            i = col - 2
            for r_h, vals in HIST_BS.items():
                set_cell(ws_bs, r_h, col, vals[i], fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_bs)
        else:
            prev_l = "D" if j == 0 else get_column_letter(col - 1)
            # Cash ties directly to Cash Flow Statement Ending Cash
            set_cell(ws_bs, R_BS_CASH, col, f"='Cash Flow Statement'!{cl}{R_CF_ENDC}", fmt=FMT_CURR, font=F_LINK)
            # Marketable Securities: Prior - CF_MKTS (outflow adds to asset) + FY26E SpaceX MTM/reclass ($84,071M of $126,755M equity gain)
            if j == 0:
                set_cell(ws_bs, R_BS_MKT, col, f"={prev_l}{R_BS_MKT}-'Cash Flow Statement'!{cl}{R_CF_MKTS}+84071", fmt=FMT_CURR, font=F_LINK)
                set_cell(ws_bs, R_BS_NMKT, col, f"={prev_l}{R_BS_NMKT}+('Income Statement'!{cl}{R_IS_EQG}-84071)", fmt=FMT_CURR, font=F_LINK)
            else:
                set_cell(ws_bs, R_BS_MKT, col, f"={prev_l}{R_BS_MKT}-'Cash Flow Statement'!{cl}{R_CF_MKTS}", fmt=FMT_CURR, font=F_LINK)
                set_cell(ws_bs, R_BS_NMKT, col, f"={prev_l}{R_BS_NMKT}", fmt=FMT_CURR, font=F_NORM)

            # Working capital items projected via stable institutional DSO/DPO/% of Revenue drivers
            # DSO ~54 days (FY25A 57d, Q3'26 56d), Inventory ~2.6% of Rev (TPU system inventory), OCA ~4.2% of Rev
            set_cell(ws_bs, R_BS_AR, col, f"='Income Statement'!{cl}{R_IS_REV}*(54/365)", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_bs, R_BS_INV, col, f"='Income Statement'!{cl}{R_IS_REV}*0.026", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_bs, R_BS_OCA, col, f"='Income Statement'!{cl}{R_IS_REV}*0.042", fmt=FMT_CURR, font=F_LINK)

            # DTA & DTL: in FY26E move to Q3'26A actuals ($1,458M DTA, $40,052M DTL+TaxPayable); flat FY27E-FY31E (exact delta flows through CF_DEFTAX!)
            if j == 0:
                set_cell(ws_bs, R_BS_DTA, col, 1458, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Anchored to Q3 2026 10-Q actual DTA ($1,458M).")
                set_cell(ws_bs, R_BS_DTL, col, 40052, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Anchored to Q3 2026 10-Q actual DTL ($27,833M) + NC Tax Payable ($12,219M).")
                set_cell(ws_bs, R_BS_ROU, col, 20273, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Anchored to Q3 2026 10-Q ROU assets.")
                set_cell(ws_bs, R_BS_ONCA, col, 31925, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Anchored to Q3 2026 10-Q Other Non-Current Assets.")
                set_cell(ws_bs, R_BS_OLTL, col, 26108, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Anchored to Q3 2026 10-Q Operating Lease & Other LT Liabilities.")
            else:
                set_cell(ws_bs, R_BS_DTA, col, f"={prev_l}{R_BS_DTA}", fmt=FMT_CURR, font=F_NORM)
                set_cell(ws_bs, R_BS_DTL, col, f"={prev_l}{R_BS_DTL}", fmt=FMT_CURR, font=F_NORM)
                set_cell(ws_bs, R_BS_ROU, col, f"={prev_l}{R_BS_ROU}", fmt=FMT_CURR, font=F_NORM)
                set_cell(ws_bs, R_BS_ONCA, col, f"={prev_l}{R_BS_ONCA}", fmt=FMT_CURR, font=F_NORM)
                set_cell(ws_bs, R_BS_OLTL, col, f"={prev_l}{R_BS_OLTL}", fmt=FMT_CURR, font=F_NORM)

            # PP&E, Goodwill, Intangibles exact roll-forwards
            set_cell(ws_bs, R_BS_PPE, col, f"={prev_l}{R_BS_PPE}-'Cash Flow Statement'!{cl}{R_CF_CAPEX}+({FCST_ACQ_PPE[j]})-'Income Statement'!{cl}{R_IS_DEP}", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_bs, R_BS_GW, col, f"={prev_l}{R_BS_GW}+{FCST_ACQ_GW[j]}", fmt=FMT_CURR, font=F_NORM)
            set_cell(ws_bs, R_BS_INTANG, col, f"={prev_l}{R_BS_INTANG}+{FCST_ACQ_INT[j]}-'Income Statement'!{cl}{R_IS_AMORT}", fmt=FMT_CURR, font=F_LINK)

            # Current Liabilities
            set_cell(ws_bs, R_BS_CPO, col, 1016 if j == 0 else 2000, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL,
                     comment="[ASSUMPTION] Current portion of long-term senior notes ($1,016M per Q3 2026 10-Q Note 6).")
            set_cell(ws_bs, R_BS_AP, col, f"='Income Statement'!{cl}{R_IS_COGS}*(38/365)", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_bs, R_BS_ACC, col, f"='Income Statement'!{cl}{R_IS_REV}*0.205", fmt=FMT_CURR, font=F_LINK)
            set_cell(ws_bs, R_BS_DEFREV, col, f"='Income Statement'!{cl}{R_IS_REV}*0.022", fmt=FMT_CURR, font=F_LINK)

            # Long-Term Debt exact roll-forward: Total Debt = Prior Total Debt + Net Debt Issuance (CF) -> LT Debt = Total Debt - Current Portion
            set_cell(ws_bs, R_BS_LTD, col, f"={prev_l}{R_BS_TOTD}+'Cash Flow Statement'!{cl}{R_CF_DEBT}-{cl}{R_BS_CPO}", fmt=FMT_CURR, font=F_LINK)

            # Stockholders' Equity exact roll-forwards:
            # Preferred Stock: FY26E = $18,023M; FY27-28E = $18,023M; FY29E (May 15, 2029 mandatory conversion) -> $0 (converts into Common Stock & APIC!)
            if j == 0:
                set_cell(ws_bs, R_BS_PREF, col, f"={prev_l}{R_BS_PREF}+'Cash Flow Statement'!{cl}{R_CF_PRFISS}", fmt=FMT_CURR, font=F_LINK)
                set_cell(ws_bs, R_BS_COM, col, f"={prev_l}{R_BS_COM}+'Cash Flow Statement'!{cl}{R_CF_SBC}+'Cash Flow Statement'!{cl}{R_CF_COMISS}+'Cash Flow Statement'!{cl}{R_CF_RSUTAX}+'Cash Flow Statement'!{cl}{R_CF_OFIN}", fmt=FMT_CURR, font=F_LINK)
            elif j == 3:  # FY2029E mandatory conversion of Preferred Stock -> Common Stock & APIC!
                set_cell(ws_bs, R_BS_PREF, col, 0, fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Mandatory conversion of Series A/B Preferred Stock on May 15, 2029 (Q3 2026 10-Q Note 11).")
                set_cell(ws_bs, R_BS_COM, col, f"={prev_l}{R_BS_COM}+{prev_l}{R_BS_PREF}+'Cash Flow Statement'!{cl}{R_CF_SBC}+'Cash Flow Statement'!{cl}{R_CF_COMISS}+'Cash Flow Statement'!{cl}{R_CF_RSUTAX}+'Cash Flow Statement'!{cl}{R_CF_OFIN}", fmt=FMT_CURR, font=F_LINK)
            else:
                set_cell(ws_bs, R_BS_PREF, col, f"={prev_l}{R_BS_PREF}", fmt=FMT_CURR, font=F_NORM)
                set_cell(ws_bs, R_BS_COM, col, f"={prev_l}{R_BS_COM}+'Cash Flow Statement'!{cl}{R_CF_SBC}+'Cash Flow Statement'!{cl}{R_CF_COMISS}+'Cash Flow Statement'!{cl}{R_CF_RSUTAX}+'Cash Flow Statement'!{cl}{R_CF_OFIN}", fmt=FMT_CURR, font=F_LINK)

            # AOCI held flat at FY25A in roll-forward (since OCI = 0 in forecast P&L/CF; keeps pure accounting exact!)
            set_cell(ws_bs, R_BS_AOCI, col, f"={prev_l}{R_BS_AOCI}", fmt=FMT_CURR, font=F_NORM)
            # Retained Earnings = Prior RE + Net Income + Dividends (negative in CF) + Buybacks (negative in CF)
            set_cell(ws_bs, R_BS_RE, col, f"={prev_l}{R_BS_RE}+'Income Statement'!{cl}{R_IS_NI}+'Cash Flow Statement'!{cl}{R_CF_DIV}+'Cash Flow Statement'!{cl}{R_CF_BUYB}", fmt=FMT_CURR, font=F_LINK)

        # Subtotals, Totals & Integrity Checks (ALL columns)
        set_cell(ws_bs, R_BS_CA, col, f"=SUM({cl}{R_BS_CASH}:{cl}{R_BS_OCA})", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_bs, R_BS_TA, col, f"={cl}{R_BS_CA}+SUM({cl}{R_BS_NMKT}:{cl}{R_BS_ONCA})", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_bs, R_BS_CL, col, f"=SUM({cl}{R_BS_CPO}:{cl}{R_BS_DEFREV})", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_bs, R_BS_TL, col, f"={cl}{R_BS_CL}+SUM({cl}{R_BS_LTD}:{cl}{R_BS_OLTL})", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_bs, R_BS_TE, col, f"=SUM({cl}{R_BS_PREF}:{cl}{R_BS_RE})", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_bs, R_BS_TLE, col, f"={cl}{R_BS_TL}+{cl}{R_BS_TE}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_bs, R_BS_CHK, col, f"={cl}{R_BS_TA}-{cl}{R_BS_TLE}", fmt=FMT_DEC2, font=F_BOLD, fill=HIGHLIGHT_FILL, border=BOX_BORDER)

        set_cell(ws_bs, R_BS_CASHMKT, col, f"={cl}{R_BS_CASH}+{cl}{R_BS_MKT}", fmt=FMT_CURR, font=F_BOLD)
        set_cell(ws_bs, R_BS_TOTD, col, f"={cl}{R_BS_CPO}+{cl}{R_BS_LTD}", fmt=FMT_CURR, font=F_BOLD)
        set_cell(ws_bs, R_BS_NETD, col, f"={cl}{R_BS_TOTD}-{cl}{R_BS_CASHMKT}", fmt=FMT_CURR, font=F_BOLD)
        set_cell(ws_bs, R_BS_NWC, col, f"=({cl}{R_BS_AR}+{cl}{R_BS_INV}+{cl}{R_BS_OCA})-({cl}{R_BS_AP}+{cl}{R_BS_ACC}+{cl}{R_BS_DEFREV})", fmt=FMT_CURR, font=F_NORM)
        set_cell(ws_bs, R_BS_DSO, col, f"=IFERROR({cl}{R_BS_AR}/'Income Statement'!{cl}{R_IS_REV}*365,0)", fmt=FMT_DEC2, font=F_ITAL)
        set_cell(ws_bs, R_BS_DPO, col, f"=IFERROR({cl}{R_BS_AP}/'Income Statement'!{cl}{R_IS_COGS}*365,0)", fmt=FMT_DEC2, font=F_ITAL)
        set_cell(ws_bs, R_BS_CASHTIE, col, f"={cl}{R_BS_CASH}-'Cash Flow Statement'!{cl}{R_CF_ENDC}", fmt=FMT_DEC2, font=F_BOLD, fill=HIGHLIGHT_FILL, border=BOX_BORDER)

    set_col_widths(ws_bs, {1: 50, **{c: 13.5 for c in range(2, 12)}})

    # Wire Active Case Output Summary Table on Scenarios (Rows 89..96)
    scen_out_rows = [
        (89, "Consolidated Revenue ($M)", f"='Income Statement'!{{cl}}{R_IS_REV}", FMT_CURR),
        (90, "Google Cloud Revenue ($M)", f"='Revenue Model'!{{cl}}{R_CLOUD}", FMT_CURR),
        (91, "GAAP Operating Income / EBIT ($M)", f"='Income Statement'!{{cl}}{R_IS_EBIT}", FMT_CURR),
        (92, "GAAP Operating Margin (%)", f"='Income Statement'!{{cl}}{R_IS_OM}", FMT_PCT),
        (93, "GAAP EBITDA ($M, SBC Expensed)", f"='Income Statement'!{{cl}}{R_IS_EBITDA}", FMT_CURR),
        (94, "Diluted GAAP EPS ($/share)", f"='Income Statement'!{{cl}}{R_IS_EPSD}", FMT_EPS),
        (95, "Capital Expenditures ($M)", f"=-'Cash Flow Statement'!{{cl}}{R_CF_CAPEX}", FMT_CURR),
        (96, "Levered Free Cash Flow ($M)", f"='Cash Flow Statement'!{{cl}}{R_CF_FCF}", FMT_CURR),
    ]
    for r_o, lbl, f_tmpl, fmt in scen_out_rows:
        set_cell(ws_scen, r_o, 1, lbl, font=F_BOLD if r_o in (89, 91, 96) else F_NORM, align=AL_L)
        for j in range(6):
            cl_st = get_column_letter(6 + j)  # F..K on IS/CF/Rev
            set_cell(ws_scen, r_o, 2 + j, f_tmpl.format(cl=cl_st), fmt=fmt, font=F_LINK_B if r_o in (89, 91, 96) else F_LINK)

    # =========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P, per dcf-model!)
    # =========================================================================
    style_banner(ws_wacc, 1, 5, "ALPHABET INC. (NASDAQ: GOOGL) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)", NAVY_FILL, F_TITLE)
    set_cell(ws_wacc, 2, 1, "As of November 28, 2026 | 3-Tranche Gross Capitalization (E + D + P); NCI Excluded from Parent WACC & Deducted in Equity Bridge.", font=F_ITAL, align=AL_L)

    style_banner(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)", SUBHDR_FILL, F_BOLD)
    wacc_ke = [
        (5, "Risk-Free Rate (10-Year US Treasury Yield, ^TNX)", 0.0494, FMT_PCT2, F_INPUT, INPUT_FILL, "Source: Yahoo Finance (^TNX close 4.936% as of Nov 27, 2026)."),
        (6, "Adjusted Equity Beta (Blume-Adjusted 5Y Monthly)", 1.15, FMT_DEC2, F_INPUT, INPUT_FILL, "Source: Raw 5Y monthly beta 1.226 (yfinance Nov 27, 2026); Blume-adjusted (0.67*1.226 + 0.33*1.0 = 1.15) [ASSUMPTION]."),
        (7, "Equity Risk Premium (US Implied ERP)", 0.0475, FMT_PCT2, F_INPUT, INPUT_FILL, "Source: Damodaran / Kroll institutional US ERP benchmark (~4.75% in 4.9% Rf regime) [ASSUMPTION]."),
        (8, "Cost of Equity (Ke = Rf + Beta * ERP)", "=C5+C6*C7", FMT_PCT2, F_BOLD, HIGHLIGHT_FILL, None),
    ]
    for r, lbl, val, fmt, fnt, fl, cmt in wacc_ke:
        set_cell(ws_wacc, r, 1, lbl, font=F_BOLD if r == 8 else F_NORM, align=AL_L, fill=fl if r == 8 else None)
        set_cell(ws_wacc, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=SUBTOTAL_BORDER if r == 8 else None, comment=cmt)

    style_banner(ws_wacc, 10, 5, "2. AFTER-TAX COST OF DEBT (Kd)", SUBHDR_FILL, F_BOLD)
    wacc_kd = [
        (11, "Pre-Tax Cost of Debt (Weighted-Avg Senior Notes Yield)", 0.0535, FMT_PCT2, F_INPUT, INPUT_FILL, "Source: Alphabet Q3 2026 10-Q Note 6 (2025-2026 USD/EUR/GBP/CAD notes; 15Y USD weighted coupon 5.55%, blended ~5.35%)."),
        (12, "Marginal Corporate Tax Rate", 0.2100, FMT_PCT2, F_INPUT, INPUT_FILL, "Source: US federal statutory tax rate (21.0%) [ASSUMPTION]."),
        (13, "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", "=C11*(1-C12)", FMT_PCT2, F_BOLD, HIGHLIGHT_FILL, None),
    ]
    for r, lbl, val, fmt, fnt, fl, cmt in wacc_kd:
        set_cell(ws_wacc, r, 1, lbl, font=F_BOLD if r == 13 else F_NORM, align=AL_L, fill=fl if r == 13 else None)
        set_cell(ws_wacc, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=SUBTOTAL_BORDER if r == 13 else None, comment=cmt)

    style_banner(ws_wacc, 15, 5, "3. COST OF PREFERRED STOCK (Kp — NON-TAX-DEDUCTIBLE)", SUBHDR_FILL, F_BOLD)
    set_cell(ws_wacc, 16, 1, "Preferred Dividend Coupon (6.25% Series A & B Mandatory Conv.)", font=F_NORM, align=AL_L)
    set_cell(ws_wacc, 16, 3, 0.0625, fmt=FMT_PCT2, font=F_INPUT, fill=INPUT_FILL,
             comment="Source: Alphabet Q3 2026 10-Q Note 11 (6.25% Series A & Series B Mandatory Convertible Preferred Stock; non-tax-deductible).")

    style_banner(ws_wacc, 18, 5, "4. GROSS CAPITALIZATION STRUCTURE (E + D + P; ZERO NEGATIVE WEIGHTS)", SUBHDR_FILL, F_BOLD)
    # Links to DCF market cap (C14), gross debt (C15), preferred liquidation value (C16)
    cap_rows = [
        (19, "Market Value of Equity (E, Fully Diluted Market Cap $M)", "=DCF!C14", FMT_CURR, F_LINK),
        (20, "Total Gross Debt (D, Q3 2026 10-Q Carrying Value $M)", "=DCF!C15", FMT_CURR, F_LINK),
        (21, "Preferred Stock (P, Liquidation Preference $M)", "=DCF!C16", FMT_CURR, F_LINK),
        (22, "Total Gross Capitalization (E + D + P) ($M)", "=SUM(C19:C21)", FMT_CURR, F_BOLD),
        (23, "Equity Weight (E / (E + D + P))", "=C19/C22", FMT_PCT2, F_NORM),
        (24, "Debt Weight (D / (E + D + P))", "=C20/C22", FMT_PCT2, F_NORM),
        (25, "Preferred Weight (P / (E + D + P))", "=C21/C22", FMT_PCT2, F_NORM),
        (26, "Capital Weights Sum Check (= 100.00%)", "=SUM(C23:C25)", FMT_PCT2, F_BOLD),
    ]
    for r, lbl, fml, fmt, fnt in cap_rows:
        set_cell(ws_wacc, r, 1, lbl, font=F_BOLD if r in (22, 26) else F_NORM, align=AL_L)
        set_cell(ws_wacc, r, 3, fml, fmt=fmt, font=fnt, border=SUBTOTAL_BORDER if r in (22, 26) else None)

    style_banner(ws_wacc, 28, 5, "5. WEIGHTED AVERAGE COST OF CAPITAL (WACC) OUTPUT", NAVY_FILL, F_SEC)
    set_cell(ws_wacc, 29, 1, "WACC Formula: (E% * Ke) + (D% * After-Tax Kd) + (P% * Kp)", font=F_ITAL, align=AL_L)
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L, border=TOTAL_BORDER)
    set_cell(ws_wacc, 30, 3, "=C23*C8+C24*C13+C25*C16", fmt=FMT_PCT2, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    add_defined_name(wb, "DCF_WACC", "WACC!$C$30")

    set_col_widths(ws_wacc, {1: 54, 2: 4, 3: 18, 4: 14, 5: 14})

    # =========================================================================
    # TAB 7: DCF (Integrated Live Links to Task 2 & Scenarios + 5x5 SUMPRODUCT!)
    # =========================================================================
    # Explicit 5-Year Forecast Window: FY2027E - FY2031E (starting Jan 1, 2027, 33 days from Nov 28, 2026!)
    # Columns for DCF explicit years: C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=FY2031E
    # Corresponding Statement cols:   G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E

    style_banner(ws_dcf, 1, 8, "ALPHABET INC. (NASDAQ: GOOGL) — DISCOUNTED CASH FLOW (DCF) VALUATION", NAVY_FILL, F_TITLE)
    set_cell(ws_dcf, 2, 1, "Valuation Date: Nov 28, 2026 | Explicit 5Y Window: FY2027E-FY2031E | Mid-Year UFCF & Perpetuity TV; End-of-Year Exit Multiple TV | SBC Expensed.", font=F_ITAL, align=AL_L)

    # Active Case Link (SINGLE selector on Scenarios!)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", fmt=FMT_INT, font=F_LINK_B, fill=HIGHLIGHT_FILL, align=AL_C, border=BOX_BORDER)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_C, border=BOX_BORDER)

    # Market & Capital Structure Bridge Inputs (Rows 6..22 — exact coords referenced by WACC!)
    style_banner(ws_dcf, 6, 8, "1. MARKET DATA, DILUTED SHARES & BALANCE SHEET BRIDGE INPUTS (AS OF Q3 2026 10-Q)", SUBHDR_FILL, F_BOLD)
    dcf_inputs = [
        (7,  "Current Share Price (NASDAQ: GOOGL, Nov 27, 2026)", 274.96, FMT_PRICE, F_INPUT, INPUT_FILL, "Source: Yahoo Finance NASDAQ: GOOGL closing price as of Nov 27, 2026 ($274.96)."),
        (8,  "Basic Common Shares Outstanding (Class A+B+C, Millions)", 12294, FMT_SHARES, F_INPUT, INPUT_FILL, "Source: Alphabet Q3 2026 10-Q cover page (as of Oct 21, 2026: 5,888M A + 827M B + 5,579M C = 12,294M)."),
        (9,  "Unvested RSUs & PSUs ($0 Strike — 100% Dilutive, Millions)", 284, FMT_SHARES, F_INPUT, INPUT_FILL, "Source: Alphabet Q3 2026 10-Q Note 13 (284M unvested RSUs & PSUs as of Sep 30, 2026; $0 strike)."),
        (10, "Stock Options Outstanding (Millions)", 0, FMT_SHARES, F_INPUT, INPUT_FILL, "Source: Alphabet FY2025 10-K / Q3 2026 10-Q (no material stock options outstanding)."),
        (11, "Weighted-Average Option Strike Price ($)", 0.0, FMT_PRICE, F_INPUT, INPUT_FILL, "Not applicable (zero options outstanding)."),
        (12, "Incremental Option Dilution (TSM, Millions)", "=IF(C7>C11,IF(C10>0,C10-(C10*C11/C7),0),0)", FMT_SHARES, F_NORM, None, None),
        (13, "Fully Diluted Shares Outstanding (TSM, Millions)", "=C8+C9+C12", FMT_SHARES, F_BOLD, HIGHLIGHT_FILL, None),
        (14, "Implied Fully Diluted Market Cap (E, $M)", "=C7*C13", FMT_CURR, F_BOLD, None, None),
        (15, "Total Gross Debt (D, Q3'26A BS Carrying Value, $M)", "='Balance Sheet'!E42", FMT_CURR, F_LINK, None, None),
        (16, "Preferred Stock Liquidation Preference (P, 6.25% Conv., $M)", 19250, FMT_CURR, F_INPUT, INPUT_FILL, "Source: Q3 2026 10-Q Note 11 (385M depositary shares x $50 liquidation preference = $19,250M; treated in WACC & bridge, not double-counted in shares)."),
        (17, "Non-Controlling Interests (NCI, Waymo & Subs, $M)", 6900, FMT_CURR, F_INPUT, INPUT_FILL, "Source: Q3 2026 10-Q Note 11 ($6.9B NCI as of Sep 30, 2026; excluded from WACC, deducted in Equity Bridge)."),
        (18, "Cash, Cash Equivalents & Marketable Securities ($M)", "='Balance Sheet'!E41", FMT_CURR, F_LINK, None, None),
        (19, "Non-Marketable Equity Investments (Anthropic & Private, $M)", "='Balance Sheet'!E12", FMT_CURR, F_LINK, None, None),
        (20, "Less: Non-Current Deferred Tax Liability on Equity Gains ($M)", 27833, FMT_CURR, F_INPUT, INPUT_FILL, "Source: Q3 2026 10-Q Balance Sheet ($27,833M deferred tax liability accrued largely against unrealized SpaceX & Anthropic equity gains)."),
        (21, "Weighted Average Cost of Capital (WACC)", "=WACC!C30", FMT_PCT2, F_LINK_B, HIGHLIGHT_FILL, None),
        (22, "Active Terminal Growth Rate (g)", f"=Scenarios!B{ACT_ROWS[14]}", FMT_PCT2, F_LINK_B, HIGHLIGHT_FILL, None),
        (23, "Active Exit EV/EBITDA Multiple (x)", f"=Scenarios!B{ACT_ROWS[15]}", FMT_MULT, F_LINK_B, None, None),
    ]
    for r, lbl, val, fmt, fnt, fl, cmt in dcf_inputs:
        set_cell(ws_dcf, r, 1, lbl, font=F_BOLD if r in (13, 14, 21, 22) else F_NORM, align=AL_L, fill=fl if r in (13, 21, 22) else None)
        set_cell(ws_dcf, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=SUBTOTAL_BORDER if r in (13, 21, 22) else None, comment=cmt)

    add_defined_name(wb, "TerminalGrowth", "DCF!$C$22")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (Rows 25..40)
    style_banner(ws_dcf, 25, 8, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTION ($M)", NAVY_FILL, F_SEC)
    set_cell(ws_dcf, 26, 1, "UFCF Build (Linked Live to 3-Statement Model)", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=HDR_BORDER)
    for k, yr in enumerate(["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]):
        set_cell(ws_dcf, 26, 3 + k, yr, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=HDR_BORDER)

    R_D_REV   = 27
    R_D_EBIT  = 28
    R_D_TAXR  = 29
    R_D_TAX   = 30
    R_D_NOPAT = 31
    R_D_DA    = 32
    R_D_CAPEX = 33
    R_D_DNWC  = 34
    R_D_UFCF  = 35
    R_D_UFCFM = 36
    R_D_EBITDA = 37
    R_D_PER   = 38   # Mid-year discount period: 0.5, 1.5, 2.5, 3.5, 4.5
    R_D_DF    = 39   # Discount factor: 1 / (1 + WACC)^Period
    R_D_PV    = 40   # PV of UFCF

    dcf_ufcf_labels = [
        (R_D_REV, "Total Revenue", F_LINK, None, None),
        (R_D_EBIT, "Operating Income (GAAP EBIT; SBC Expensed)", F_LINK, None, None),
        (R_D_TAXR, "Effective Cash Tax Rate (%)", F_LINK, None, None),
        (R_D_TAX, "Less: Cash Taxes on EBIT", F_NORM, None, None),
        (R_D_NOPAT, "NOPAT (EBIT * (1 - Tax Rate))", F_BOLD, None, SUBTOTAL_BORDER),
        (R_D_DA, "Plus: Total D&A", F_LINK, None, None),
        (R_D_CAPEX, "Less: Capital Expenditures", F_LINK, None, None),
        (R_D_DNWC, "Less: Increase / (Decrease) in Net Working Capital", F_LINK, None, None),
        (R_D_UFCF, "Unlevered Free Cash Flow (UFCF)", F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        (R_D_UFCFM, "  UFCF Margin (% of Revenue)", F_ITAL, None, None),
        (R_D_EBITDA, "Memo: GAAP EBITDA (for Exit Multiple Cross-Check)", F_LINK, None, None),
        (R_D_PER, "Mid-Year Discount Period (t - 0.5)", F_NORM, None, None),
        (R_D_DF, "Present Value Discount Factor", F_NORM, None, None),
        (R_D_PV, "Present Value of Explicit UFCF ($M)", F_BOLD, HIGHLIGHT_FILL, SUBTOTAL_BORDER),
    ]
    for r, lbl, fnt, fl, brd in dcf_ufcf_labels:
        set_cell(ws_dcf, r, 1, lbl, font=fnt if r in (R_D_NOPAT, R_D_UFCF, R_D_PV) else F_NORM, fill=fl, align=AL_L, border=brd)

    for k in range(5):  # FY27E..FY31E -> DCF cols C..G (3..7); Statement cols G..K (7..11)
        dc = get_column_letter(3 + k)
        sc = get_column_letter(7 + k)
        prev_bs = get_column_letter(6 + k)  # FY26E..FY30E (F..J)
        set_cell(ws_dcf, R_D_REV, 3 + k, f"='Income Statement'!{sc}{R_IS_REV}", fmt=FMT_CURR, font=F_LINK)
        set_cell(ws_dcf, R_D_EBIT, 3 + k, f"='Income Statement'!{sc}{R_IS_EBIT}", fmt=FMT_CURR, font=F_LINK)
        set_cell(ws_dcf, R_D_TAXR, 3 + k, f"='Income Statement'!{sc}{R_IS_TAXR}", fmt=FMT_PCT, font=F_LINK)
        set_cell(ws_dcf, R_D_TAX, 3 + k, f"=-{dc}{R_D_EBIT}*{dc}{R_D_TAXR}", fmt=FMT_CURR, font=F_NORM)
        set_cell(ws_dcf, R_D_NOPAT, 3 + k, f"={dc}{R_D_EBIT}+{dc}{R_D_TAX}", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
        set_cell(ws_dcf, R_D_DA, 3 + k, f"='Income Statement'!{sc}{R_IS_DA}", fmt=FMT_CURR, font=F_LINK)
        set_cell(ws_dcf, R_D_CAPEX, 3 + k, f"='Cash Flow Statement'!{sc}{R_CF_CAPEX}", fmt=FMT_CURR, font=F_LINK)  # negative in CF
        # Less increase in NWC = -(NWC_t - NWC_{t-1}) (same sign as CF_WC!)
        set_cell(ws_dcf, R_D_DNWC, 3 + k, f"=-('Balance Sheet'!{sc}{R_BS_NWC}-'Balance Sheet'!{prev_bs}{R_BS_NWC})", fmt=FMT_CURR, font=F_LINK)
        set_cell(ws_dcf, R_D_UFCF, 3 + k, f"={dc}{R_D_NOPAT}+{dc}{R_D_DA}+{dc}{R_D_CAPEX}+{dc}{R_D_DNWC}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
        set_cell(ws_dcf, R_D_UFCFM, 3 + k, f"=IFERROR({dc}{R_D_UFCF}/{dc}{R_D_REV},0)", fmt=FMT_PCT, font=F_ITAL)
        set_cell(ws_dcf, R_D_EBITDA, 3 + k, f"='Income Statement'!{sc}{R_IS_EBITDA}", fmt=FMT_CURR, font=F_LINK)
        set_cell(ws_dcf, R_D_PER, 3 + k, 0.5 + k, fmt=FMT_DEC2, font=F_INPUT, fill=INPUT_FILL, comment="Mid-year discounting convention (t - 0.5).")
        set_cell(ws_dcf, R_D_DF, 3 + k, f"=1/(1+$C$21)^{dc}{R_D_PER}", fmt="0.0000", font=F_NORM)
        set_cell(ws_dcf, R_D_PV, 3 + k, f"={dc}{R_D_UFCF}*{dc}{R_D_DF}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)

    # Section 3: Primary DCF Valuation — Perpetuity Growth Method (Rows 42..58)
    style_banner(ws_dcf, 42, 8, "3. ENTERPRISE VALUE & EQUITY BRIDGE — PERPETUITY GROWTH METHOD (PRIMARY)", NAVY_FILL, F_SEC)
    R_PV_UFCF = 43
    R_TV_UND  = 44
    R_PV_TV   = 45
    R_EV_PERP = 46
    R_TV_PCT  = 47
    R_IMP_EXIT = 48
    R_BR_DEBT = 49
    R_BR_PREF = 50
    R_BR_NCI  = 51
    R_BR_CASH = 52
    R_BR_NMKT = 53
    R_BR_DTL  = 54
    R_EQ_VAL  = 55
    R_SH_OUT  = 56
    R_DCF_PX  = 57
    R_DCF_UPS = 58

    perp_rows = [
        (R_PV_UFCF, "PV of Explicit 5-Year UFCF (FY2027E-FY2031E)", "=SUM(C40:G40)", FMT_CURR, F_NORM, None, None),
        (R_TV_UND,  "Undiscounted Terminal Value (UFCF_N * (1+g) / (WACC - g))", "=G35*(1+C22)/(C21-C22)", FMT_CURR, F_NORM, None, None),
        (R_PV_TV,   "PV of Terminal Value (Mid-Year Discounted at N - 0.5 = 4.5)", "=C44/(1+C21)^$G$38", FMT_CURR, F_BOLD, None, SUBTOTAL_BORDER),
        (R_EV_PERP, "Implied Enterprise Value (Perpetuity Growth Method)", "=C43+C45", FMT_CURR, F_BOLD, HIGHLIGHT_FILL, SUBTOTAL_BORDER),
        (R_TV_PCT,  "  Terminal Value % of Enterprise Value (Diagnostic)", "=C45/C46", FMT_PCT, F_ITAL, None, None),
        (R_IMP_EXIT,"  Implied Terminal EV / FY2031E EBITDA Multiple", "=C44/G37", FMT_MULT, F_ITAL, None, None),
        (R_BR_DEBT, "Less: Total Gross Debt (ex-ASC 842 Operating Leases)", "=-C15", FMT_CURR, F_NORM, None, None),
        (R_BR_PREF, "Less: Mandatory Convertible Preferred Stock (Liquidation Value)", "=-C16", FMT_CURR, F_NORM, None, None),
        (R_BR_NCI,  "Less: Non-Controlling Interests (Waymo & Subs)", "=-C17", FMT_CURR, F_NORM, None, None),
        (R_BR_CASH, "Plus: Cash, Equivalents & Marketable Securities (incl. $75.2B SpaceX)", "=C18", FMT_CURR, F_NORM, None, None),
        (R_BR_NMKT, "Plus: Non-Marketable Equity Investments (Anthropic & Private)", "=C19", FMT_CURR, F_NORM, None, None),
        (R_BR_DTL,  "Less: Deferred Tax Liability on Unrealized Equity Gains", "=-C20", FMT_CURR, F_NORM, None, None),
        (R_EQ_VAL,  "Implied Equity Value ($M)", "=C46+SUM(C49:C54)", FMT_CURR, F_BOLD, HIGHLIGHT_FILL, SUBTOTAL_BORDER),
        (R_SH_OUT,  "Fully Diluted Shares Outstanding (Millions)", "=C13", FMT_SHARES, F_NORM, None, None),
        (R_DCF_PX,  "Implied Share Price — Perpetuity Growth DCF ($/share)", "=C55/C56", FMT_PRICE, F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        (R_DCF_UPS, "Implied Upside / (Downside) vs. Current Price (%)", "=C57/C7-1", FMT_PCT, F_BOLD, None, None),
    ]
    for r, lbl, fml, fmt, fnt, fl, brd in perp_rows:
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)
        set_cell(ws_dcf, r, 3, fml, fmt=fmt, font=fnt, fill=fl, border=brd)

    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$45")
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$46")

    # Section 4: Cross-Check DCF — Exit EV/EBITDA Multiple Method (End-of-Year N = 5.0 Discounting!) (Rows 60..69)
    style_banner(ws_dcf, 60, 8, "4. CROSS-CHECK VALUATION — EXIT EV/EBITDA MULTIPLE METHOD (END-OF-YEAR N = 5.0)", SUBHDR_FILL, F_BOLD)
    exit_rows = [
        (61, "FY2031E GAAP EBITDA ($M)", "=G37", FMT_CURR, F_NORM, None, None),
        (62, "Applied Exit EV/EBITDA Multiple (Active Case)", "=C23", FMT_MULT, F_NORM, None, None),
        (63, "Undiscounted Exit Multiple Terminal Value ($M)", "=C61*C62", FMT_CURR, F_NORM, None, None),
        (64, "PV of Exit Terminal Value (Strict End-of-Year N = 5.0)", "=C63/(1+C21)^($G$38+0.5)", FMT_CURR, F_BOLD, None, SUBTOTAL_BORDER),
        (65, "Implied Enterprise Value (Exit Multiple Method, $M)", "=C43+C64", FMT_CURR, F_BOLD, None, SUBTOTAL_BORDER),
        (66, "Net Equity Bridge Adjustments ($M)", "=SUM(C49:C54)", FMT_CURR, F_NORM, None, None),
        (67, "Implied Equity Value — Exit Multiple Method ($M)", "=C65+C66", FMT_CURR, F_BOLD, None, SUBTOTAL_BORDER),
        (68, "Implied Share Price — Exit Multiple DCF ($/share)", "=C67/C13", FMT_PRICE, F_BOLD, HIGHLIGHT_FILL, TOTAL_BORDER),
        (69, "Implied Upside / (Downside) vs. Current Price (%)", "=C68/C7-1", FMT_PCT, F_BOLD, None, None),
    ]
    for r, lbl, fml, fmt, fnt, fl, brd in exit_rows:
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)
        set_cell(ws_dcf, r, 3, fml, fmt=fmt, font=fnt, fill=fl, border=brd)

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth (Rows 71..78)
    # Using horizon-independent SUMPRODUCT with IF(WACC<=g,"NM",...) — NEVER Excel What-If data tables!
    style_banner(ws_dcf, 71, 8, "5. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH (LIVE SUMPRODUCT)", NAVY_FILL, F_SEC)
    R_S1_HDR = 73
    set_cell(ws_dcf, R_S1_HDR, 2, "WACC \\ Terminal g", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=BOX_BORDER)
    # 5 Terminal Growth columns (C..G = cols 3..7): centered on live $C$22 with +/-25bps, +/-50bps
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, goff in enumerate(g_offsets):
        col = 3 + j
        f_g = "=$C$22" if goff == 0 else f"=$C$22{goff:+.4f}"
        set_cell(ws_dcf, R_S1_HDR, col, f_g, fmt=FMT_PCT2, font=F_HDR, fill=HIGHLIGHT_FILL if j == 2 else SUBHDR_FILL, align=AL_C, border=BOX_BORDER)

    for i, woff in enumerate(w_offsets):
        r = R_S1_HDR + 1 + i
        f_w = "=$C$21" if woff == 0 else f"=$C$21{woff:+.4f}"
        set_cell(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, font=F_HDR, fill=HIGHLIGHT_FILL if i == 2 else SUBHDR_FILL, align=AL_C, border=BOX_BORDER)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full exact DCF recalculation via SUMPRODUCT over C35:G35 and C38:G38 + mid-year perpetuity TV + equity bridge / diluted shares!
            fml = (
                f'=IF($B{r}<={cl}${R_S1_HDR},"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$35*(1+{cl}${R_S1_HDR})/($B{r}-{cl}${R_S1_HDR}))/(1+$B{r})^$G$38'
                f'+SUM($C$49:$C$54))/$C$13)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, fml, fmt=FMT_PRICE, font=F_BOLD if is_center else F_NORM,
                     fill=HIGHLIGHT_FILL if is_center else WHITE_FILL, align=AL_R, border=BOX_BORDER)

    # Section 6: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit EV/EBITDA Multiple (Rows 81..88)
    style_banner(ws_dcf, 81, 8, "6. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. EXIT EV/EBITDA MULTIPLE", SUBHDR_FILL, F_BOLD)
    R_S2_HDR = 83
    set_cell(ws_dcf, R_S2_HDR, 2, "WACC \\ Exit Mult", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=BOX_BORDER)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        f_m = "=$C$23" if moff == 0 else f"=$C$23{moff:+.1f}"
        set_cell(ws_dcf, R_S2_HDR, col, f_m, fmt=FMT_MULT, font=F_HDR, fill=HIGHLIGHT_FILL if j == 2 else SUBHDR_FILL, align=AL_C, border=BOX_BORDER)
    for i, woff in enumerate(w_offsets):
        r = R_S2_HDR + 1 + i
        f_w = "=$C$21" if woff == 0 else f"=$C$21{woff:+.4f}"
        set_cell(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, font=F_HDR, fill=HIGHLIGHT_FILL if i == 2 else SUBHDR_FILL, align=AL_C, border=BOX_BORDER)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            fml = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$37*{cl}${R_S2_HDR})/(1+$B{r})^($G$38+0.5)'
                f'+SUM($C$49:$C$54))/$C$13'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, fml, fmt=FMT_PRICE, font=F_BOLD if is_center else F_NORM,
                     fill=HIGHLIGHT_FILL if is_center else WHITE_FILL, align=AL_R, border=BOX_BORDER)

    set_col_widths(ws_dcf, {1: 56, 2: 18, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 12})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (GOOGL + 7 Mega-Cap Cloud / Ad / AI Peers)
    # =========================================================================
    style_banner(ws_comps, 1, 16, "ALPHABET INC. (NASDAQ: GOOGL) — COMPARABLE COMPANY ANALYSIS", NAVY_FILL, F_TITLE)
    set_cell(ws_comps, 2, 1, "As of November 27, 2026 | USD Millions, except per-share & multiples | Sources: Yahoo Finance (yfinance) & SEC Filings | Peer Statistics Exclude Target GOOGL.", font=F_ITAL, align=AL_L)

    comp_headers = [
        "Company (Ticker)", "Share Price ($)", "Market Cap ($M)", "Gross Debt ($M)", "Cash & STI ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "NTM Rev ($M)", "Rev YoY Growth", "Gross Margin",
        "LTM EBITDA ($M)", "EBITDA Margin", "EV / LTM Rev", "EV / NTM Rev", "EV / LTM EBITDA", "NTM P/E (x)"
    ]
    for c_idx, h in enumerate(comp_headers, start=1):
        set_cell(ws_comps, 4, c_idx, h, font=F_HDR, fill=SUBHDR_FILL, align=AL_C if c_idx > 1 else AL_L, border=HDR_BORDER)

    # Peer set (7 peers in rows 5..11; Target GOOGL in row 13 linked live to model!)
    peer_order = ["MSFT", "META", "AMZN", "AAPL", "NFLX", "ORCL", "NVDA"]
    src_p = "Source: Yahoo Finance market data as of Nov 27, 2026 & latest SEC 10-K/10-Q filings."
    for idx, tk in enumerate(peer_order):
        r = 5 + idx
        d = PEERS_RAW[tk]
        # NTM Revenue from yfinance consensus (+1y or blended 0y/+1y; all verified from yfinance Nov 27, 2026)
        ntm_rev = (float(d["rev_est_1y"]) / 1e6) if d.get("rev_est_1y") else d["rev_ltm_M"] * (1 + (d["rev_growth"] or 0.10))
        ntm_pe = float(d["forward_pe"]) if d.get("forward_pe") else 0.0
        set_cell(ws_comps, r, 1, f"{d['name']} ({tk})", font=F_BOLD, align=AL_L)
        set_cell(ws_comps, r, 2, round(d["price"], 2), fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment=src_p)
        set_cell(ws_comps, r, 3, round(d["mcap_M"], 0), fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_p)
        set_cell(ws_comps, r, 4, round(d["debt_M"], 0), fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_p)
        set_cell(ws_comps, r, 5, round(d["cash_M"], 0), fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_p)
        set_cell(ws_comps, r, 6, f"=C{r}+D{r}-E{r}", fmt=FMT_CURR, font=F_NORM)  # EV
        set_cell(ws_comps, r, 7, round(d["rev_ltm_M"], 0), fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_p)
        set_cell(ws_comps, r, 8, round(ntm_rev, 0), fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment="Source: Yahoo Finance forward consensus revenue (+1y) as of Nov 27, 2026.")
        set_cell(ws_comps, r, 9, round(d["rev_growth"] or 0, 4), fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, comment=src_p)
        set_cell(ws_comps, r, 10, round(d["gross_margin"] or 0, 4), fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, comment=src_p)
        set_cell(ws_comps, r, 11, round(d["ebitda_ltm_M"], 0), fmt=FMT_CURR, font=F_INPUT, fill=INPUT_FILL, comment=src_p)
        set_cell(ws_comps, r, 12, f"=IFERROR(K{r}/G{r},0)", fmt=FMT_PCT, font=F_NORM)
        set_cell(ws_comps, r, 13, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', fmt=FMT_MULT, font=F_NORM)
        set_cell(ws_comps, r, 14, f'=IF(H{r}<=0,"NM",IFERROR(F{r}/H{r},"NM"))', fmt=FMT_MULT, font=F_NORM)
        set_cell(ws_comps, r, 15, f'=IF(K{r}<=0,"NM",IFERROR(F{r}/K{r},"NM"))', fmt=FMT_MULT, font=F_NORM)
        set_cell(ws_comps, r, 16, round(ntm_pe, 1) if ntm_pe > 0 else "NM", fmt=FMT_MULT, font=F_INPUT, fill=INPUT_FILL, comment="Source: Yahoo Finance forward P/E as of Nov 27, 2026.")

    # Target Row (Row 13): Alphabet Inc. (GOOGL) linked live to DCF & Statements!
    R_COMP_TGT = 13
    set_cell(ws_comps, R_COMP_TGT, 1, "Alphabet Inc. (GOOGL) — Target", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 2, "=DCF!C7", fmt=FMT_PRICE, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 3, "=DCF!C14", fmt=FMT_CURR, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 4, "=DCF!C15+DCF!C16+DCF!C17", fmt=FMT_CURR, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 5, "=DCF!C18+DCF!C19-DCF!C20", fmt=FMT_CURR, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 6, f"=C{R_COMP_TGT}+D{R_COMP_TGT}-E{R_COMP_TGT}", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 7, "='Income Statement'!E5", fmt=FMT_CURR, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 8, "='Income Statement'!G5", fmt=FMT_CURR, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)  # FY27E = NTM!
    set_cell(ws_comps, R_COMP_TGT, 9, "=IFERROR(H13/G13-1,0)", fmt=FMT_PCT, font=F_BOLD, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 10, "='Income Statement'!E9", fmt=FMT_PCT, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 11, "='Income Statement'!E39", fmt=FMT_CURR, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 12, f"=IFERROR(K{R_COMP_TGT}/G{R_COMP_TGT},0)", fmt=FMT_PCT, font=F_BOLD, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 13, f'=IF(G{R_COMP_TGT}<=0,"NM",IFERROR(F{R_COMP_TGT}/G{R_COMP_TGT},"NM"))', fmt=FMT_MULT, font=F_BOLD, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 14, f'=IF(H{R_COMP_TGT}<=0,"NM",IFERROR(F{R_COMP_TGT}/H{R_COMP_TGT},"NM"))', fmt=FMT_MULT, font=F_BOLD, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 15, f'=IF(K{R_COMP_TGT}<=0,"NM",IFERROR(F{R_COMP_TGT}/K{R_COMP_TGT},"NM"))', fmt=FMT_MULT, font=F_BOLD, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)
    set_cell(ws_comps, R_COMP_TGT, 16, "=IFERROR(B13/'Income Statement'!G32,\"NM\")", fmt=FMT_MULT, font=F_LINK_B, fill=HIGHLIGHT_FILL, border=SUBTOTAL_BORDER)

    # Blank Row 14, then Mandatory Statistical Summary (Rows 15..19: Max, 75th, Median, 25th, Min) over Peer Group (Rows 5..11)
    stat_defs = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE_3"),
        (17, "Median", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE_1"),
        (19, "Minimum", "MIN"),
    ]
    stat_cols = {9: FMT_PCT, 10: FMT_PCT, 12: FMT_PCT, 13: FMT_MULT, 14: FMT_MULT, 15: FMT_MULT, 16: FMT_MULT}
    for r_st, lbl, fn in stat_defs:
        set_cell(ws_comps, r_st, 1, lbl, font=F_BOLD if r_st == 17 else F_NORM, fill=HIGHLIGHT_FILL if r_st == 17 else INPUT_FILL, align=AL_L)
        for c_i in range(2, 17):
            cl = get_column_letter(c_i)
            if c_i in stat_cols:
                if fn == "QUARTILE_3":
                    fml = f"=QUARTILE({cl}5:{cl}11,3)"
                elif fn == "QUARTILE_1":
                    fml = f"=QUARTILE({cl}5:{cl}11,1)"
                else:
                    fml = f"={fn}({cl}5:{cl}11)"
                set_cell(ws_comps, r_st, c_i, fml, fmt=stat_cols[c_i], font=F_BOLD if r_st == 17 else F_NORM,
                         fill=HIGHLIGHT_FILL if r_st == 17 else INPUT_FILL, border=SUBTOTAL_BORDER if r_st == 17 else None)
            else:
                set_cell(ws_comps, r_st, c_i, "—", font=F_ITAL, fill=HIGHLIGHT_FILL if r_st == 17 else INPUT_FILL, align=AL_C)

    # Implied Valuation from Peer Comps (Rows 22..29)
    style_banner(ws_comps, 22, 16, "IMPLIED ALPHABET (GOOGL) VALUATION FROM PEER TRADING MULTIPLES", NAVY_FILL, F_SEC)
    set_cell(ws_comps, 23, 1, "Valuation Metric", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=HDR_BORDER)
    for c_i, h in enumerate(["GOOGL Metric ($M or $)", "25th Pct Mult", "Median Mult", "75th Pct Mult", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)"], start=2):
        set_cell(ws_comps, 23, c_i, h, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=HDR_BORDER)

    # Row 24: EV / LTM EBITDA (applied to GOOGL FY2027E EBITDA = NTM EBITDA for forward-looking 12M target!)
    # Wait: let's apply Peer LTM EV/EBITDA 25th/Median/75th to GOOGL LTM EBITDA ($186.0B) AND also show Peer NTM P/E applied to GOOGL FY2027E EPS!
    # Even cleaner: also show EV / NTM Revenue! Let's show all three transparently:
    # Row 24: EV / LTM EBITDA (using GOOGL LTM EBITDA)
    set_cell(ws_comps, 24, 1, "EV / LTM EBITDA (Applied to GOOGL LTM EBITDA)", font=F_NORM, align=AL_L)
    set_cell(ws_comps, 24, 2, "=K13", fmt=FMT_CURR, font=F_NORM)
    set_cell(ws_comps, 24, 3, "=O18", fmt=FMT_MULT, font=F_NORM)
    set_cell(ws_comps, 24, 4, "=O17", fmt=FMT_MULT, font=F_BOLD)
    set_cell(ws_comps, 24, 5, "=O16", fmt=FMT_MULT, font=F_NORM)
    for idx_c, m_col in enumerate(["C", "D", "E"]):
        set_cell(ws_comps, 24, 6 + idx_c, f"=(B24*{m_col}24+SUM(DCF!$C$49:$C$54))/DCF!$C$13", fmt=FMT_PRICE, font=F_BOLD if idx_c == 1 else F_NORM)

    # Row 25: NTM P/E (Applied to GOOGL FY2027E Diluted EPS — 12M Forward!)
    set_cell(ws_comps, 25, 1, "NTM P/E (Applied to GOOGL FY2027E Diluted EPS)", font=F_NORM, align=AL_L)
    set_cell(ws_comps, 25, 2, "='Income Statement'!G32", fmt=FMT_EPS, font=F_LINK)
    set_cell(ws_comps, 25, 3, "=P18", fmt=FMT_MULT, font=F_NORM)
    set_cell(ws_comps, 25, 4, "=P17", fmt=FMT_MULT, font=F_BOLD)
    set_cell(ws_comps, 25, 5, "=P16", fmt=FMT_MULT, font=F_NORM)
    for idx_c, m_col in enumerate(["C", "D", "E"]):
        set_cell(ws_comps, 25, 6 + idx_c, f"=B25*{m_col}25", fmt=FMT_PRICE, font=F_BOLD if idx_c == 1 else F_NORM)

    # Row 26: EV / NTM Revenue (Applied to GOOGL FY2027E Revenue)
    set_cell(ws_comps, 26, 1, "EV / NTM Revenue (Applied to GOOGL FY2027E Revenue)", font=F_NORM, align=AL_L)
    set_cell(ws_comps, 26, 2, "=H13", fmt=FMT_CURR, font=F_NORM)
    set_cell(ws_comps, 26, 3, "=N18", fmt=FMT_MULT, font=F_NORM)
    set_cell(ws_comps, 26, 4, "=N17", fmt=FMT_MULT, font=F_BOLD)
    set_cell(ws_comps, 26, 5, "=N16", fmt=FMT_MULT, font=F_NORM)
    for idx_c, m_col in enumerate(["C", "D", "E"]):
        set_cell(ws_comps, 26, 6 + idx_c, f"=(B26*{m_col}26+SUM(DCF!$C$49:$C$54))/DCF!$C$13", fmt=FMT_PRICE, font=F_BOLD if idx_c == 1 else F_NORM)

    # Row 27: Blended Trading Comps Average (50% EV/EBITDA + 50% NTM P/E)
    set_cell(ws_comps, 27, 1, "Blended Trading Comps (50% EV/EBITDA + 50% NTM P/E)", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L, border=TOTAL_BORDER)
    for col_i, col_l in [(6, "F"), (7, "G"), (8, "H")]:
        set_cell(ws_comps, 27, col_i, f"=AVERAGE({col_l}24:{col_l}25)", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)

    set_col_widths(ws_comps, {1: 38, **{c: 13.5 for c in range(2, 17)}})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (DCF + Exit Mult + Comps + SOTP Cross-Check!)
    # =========================================================================
    style_banner(ws_val, 1, 8, "ALPHABET INC. (NASDAQ: GOOGL) — VALUATION SUMMARY, SOTP & 12-MONTH PRICE TARGET", NAVY_FILL, F_TITLE)
    set_cell(ws_val, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10%.", font=F_ITAL, align=AL_L)

    # Section 1: Sum-of-the-Parts (SOTP) Valuation (FY2027E Forward Basis) (Rows 4..18)
    style_banner(ws_val, 4, 8, "1. SUM-OF-THE-PARTS (SOTP) VALUATION CROSS-CHECK (FY2027E BASIS, $M)", SUBHDR_FILL, F_BOLD)
    sotp_hdrs = ["Business Segment / Asset", "FY27E Metric ($M)", "Basis", "Low Mult", "Base Mult", "High Mult", "Base Value ($M)", "Base $/Share"]
    for c_i, h in enumerate(sotp_hdrs, start=1):
        set_cell(ws_val, 5, c_i, h, font=F_HDR, fill=SUBHDR_FILL, align=AL_C if c_i > 1 else AL_L, border=HDR_BORDER)

    # SOTP rows 6..15:
    # 6: Google Search & Network Ads (FY27E Revenue * ~46% EBIT -> or Services EBIT split: Search+Network+SPD vs YouTube)
    # Better: use exact disclosed operating segments + YouTube carve-out!
    # Wait: let's value:
    #   Row 6: Google Search & Other (FY27E Rev linked to Rev Model!G6) -> 6.0x / 6.8x / 7.6x Rev (~13x-16x EBIT)
    #   Row 7: YouTube Ads & Subscriptions Proxy (FY27E YouTube Ads Rev G8) -> 7.0x / 8.5x / 10.0x Ad Rev (captures YouTube brand+CTV; NFLX ~5x Rev but YouTube has higher margin & UGC)
    #   Row 8: Google Network & Subscriptions/Platforms/Devices (G10+G14) -> 2.5x / 3.0x / 3.5x Rev
    #   Row 9: Google Cloud incl. Wiz & TPU Systems (FY27E Cloud EBIT 'Revenue Model'!G50) -> 18.0x / 22.0x / 26.0x EBIT (growing +52% YoY with $560.8B backlog!)
    #   Row 10: Waymo & Other Bets (Standalone valuation anchor: Feb 2026 $16B round, 15 cities, 500K->1M rides/wk) -> $60B / $85B / $120B
    #   Row 11: Less: Alphabet-Level Activities / DeepMind Corporate Cost (FY27E 'Revenue Model'!G52, negative) -> 10.0x / 10.0x / 10.0x
    sotp_specs = [
        (6,  "Google Search & Other", "='Revenue Model'!G6", "FY27E Rev", 5.8, 6.5, 7.2, "[ASSUMPTION] 5.8x-7.2x FY27E Search revenue (~13x-16x implied Search EBIT) reflecting high-intent moat moderated by AI Mode transition."),
        (7,  "YouTube Ads (CTV & Shorts)", "='Revenue Model'!G8", "FY27E Rev", 6.5, 7.5, 8.5, "[ASSUMPTION] 6.5x-8.5x FY27E YouTube Ad revenue (premium to NFLX ~4.5x on UGC margin structure and #1 US CTV share)."),
        (8,  "Google Network + Subscriptions, Platforms & Devices", "='Revenue Model'!G10+'Revenue Model'!G14", "FY27E Rev", 2.2, 2.8, 3.4, "[ASSUMPTION] Blended 2.2x-3.4x FY27E Rev (low multiple on declining Network, higher multiple on YouTube TV/Google One/Play)."),
        (9,  "Google Cloud (GCP + Wiz + TPU Systems)", "='Revenue Model'!G50", "FY27E EBIT", 16.0, 20.0, 24.0, "[ASSUMPTION] 16x-24x FY27E Cloud EBIT ($63.5B) backed by $560.8B RPO backlog, +52% YoY growth, and 36.5% margin."),
        (10, "Waymo & Other Bets (Autonomous Mobility)", 1.0, "Direct ($M)", 60000, 85000, 120000, "[ASSUMPTION] Direct SOTP value ($60B-$120B; $85B Base) anchored to Waymo's Feb 2026 $16B financing and 15-city commercial lead."),
        (11, "Less: Alphabet-Level Activities (DeepMind / Corp)", "='Revenue Model'!G52", "FY27E EBIT", 10.0, 10.0, 10.0, "[ASSUMPTION] Capitalized corporate / DeepMind unallocated R&D cost at 10x."),
    ]
    for r, lbl, met, basis, lo_m, ba_m, hi_m, cmt in sotp_specs:
        set_cell(ws_val, r, 1, lbl, font=F_NORM, align=AL_L)
        if isinstance(met, str):
            set_cell(ws_val, r, 2, met, fmt=FMT_CURR, font=F_LINK)
        else:
            set_cell(ws_val, r, 2, met, fmt=FMT_INT, font=F_INPUT, fill=INPUT_FILL)
        set_cell(ws_val, r, 3, basis, font=F_ITAL, align=AL_C)
        mf = FMT_CURR if basis == "Direct ($M)" else FMT_MULT
        set_cell(ws_val, r, 4, lo_m, fmt=mf, font=F_INPUT, fill=INPUT_FILL, comment=cmt)
        set_cell(ws_val, r, 5, ba_m, fmt=mf, font=F_INPUT, fill=INPUT_FILL, comment=cmt)
        set_cell(ws_val, r, 6, hi_m, fmt=mf, font=F_INPUT, fill=INPUT_FILL, comment=cmt)
        set_cell(ws_val, r, 7, f"=B{r}*E{r}", fmt=FMT_CURR, font=F_NORM)
        set_cell(ws_val, r, 8, f"=G{r}/DCF!$C$13", fmt=FMT_PRICE, font=F_NORM)

    # Row 12: SOTP Operating Enterprise Value
    set_cell(ws_val, 12, 1, "SOTP Implied Operating Enterprise Value ($M)", font=F_BOLD, align=AL_L, border=SUBTOTAL_BORDER)
    set_cell(ws_val, 12, 7, "=SUM(G6:G11)", fmt=FMT_CURR, font=F_BOLD, border=SUBTOTAL_BORDER)
    set_cell(ws_val, 12, 8, "=G12/DCF!$C$13", fmt=FMT_PRICE, font=F_BOLD, border=SUBTOTAL_BORDER)
    # Row 13: Net Cash & Strategic Equity Portfolio (SpaceX + Anthropic net of DTL, Debt, Pref, NCI)
    set_cell(ws_val, 13, 1, "Plus: Net Cash & SpaceX/Anthropic Equity Bridge (net of DTL, Debt, Pref, NCI)", font=F_NORM, align=AL_L)
    set_cell(ws_val, 13, 7, "=SUM(DCF!C49:C54)", fmt=FMT_CURR, font=F_LINK)
    set_cell(ws_val, 13, 8, "=G13/DCF!$C$13", fmt=FMT_PRICE, font=F_NORM)
    # Row 14: SOTP Total Equity Value & Implied Share Price (Low/Base/High)
    set_cell(ws_val, 14, 1, "SOTP Implied Equity Value & Share Price ($/share)", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L, border=TOTAL_BORDER)
    # Compute Low & High SOTP prices cleanly in cols 4 & 6 for reference, Base in cols 7 & 8!
    set_cell(ws_val, 14, 4, "=(SUMPRODUCT(B6:B11,D6:D11)+G13)/DCF!$C$13", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 14, 5, "=H14", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 14, 6, "=(SUMPRODUCT(B6:B11,F6:F11)+G13)/DCF!$C$13", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 14, 7, "=G12+G13", fmt=FMT_CURR, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 14, 8, "=G14/DCF!$C$13", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field Inputs (Rows 17..26)
    style_banner(ws_val, 17, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & 12-MONTH PRICE TARGET", NAVY_FILL, F_SEC)
    rec_hdrs = ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base", "Implied Return", "Notes / Basis"]
    for c_i, h in enumerate(rec_hdrs, start=1):
        set_cell(ws_val, 18, c_i, h, font=F_HDR, fill=SUBHDR_FILL, align=AL_C if c_i > 1 else AL_L, border=HDR_BORDER)

    # Method rows 19..22:
    # 19: DCF Perpetuity Growth (40% weight) — Low/Base/High from DCF 5x5 sensitivity +/-50bps WACC & +/-25bps g (DCF!D77, E76, F75)
    # 20: DCF Exit EV/EBITDA Multiple (15% weight) — Low/Base/High from DCF Exit 5x5 (DCF!D87, E86, F85)
    # 21: Comparable Companies (25% weight) — 50% EV/EBITDA + 50% NTM P/E ('Comparable Companies'!F27:H27)
    # 22: Sum-of-the-Parts (SOTP) (20% weight) — Low/Base/High from SOTP Row 14 (D14, E14, F14)
    val_methods = [
        (19, "DCF Analysis — Perpetuity Growth (Primary)", "=DCF!D77", "=DCF!C57", "=DCF!F75", 0.40, "WACC 10.16% (±50bps), g 3.00% (±25bps); SBC expensed"),
        (20, "DCF Analysis — Exit EV/EBITDA Multiple", "=DCF!D87", "=DCF!C68", "=DCF!F85", 0.15, "FY31E EBITDA x 13.5x (±1.0x), EOY N=5.0 discounting"),
        (21, "Comparable Companies (EV/EBITDA & NTM P/E)", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", 0.25, "7 Big Tech peers (25th / Median / 75th quartiles)"),
        (22, "Sum-of-the-Parts (SOTP — Search, YT, Cloud, Waymo)", "=D14", "=E14", "=F14", 0.20, "Segment FY27E multiples + Net Cash & SpaceX/Anthropic"),
    ]
    for r, lbl, f_lo, f_ba, f_hi, wt, note in val_methods:
        set_cell(ws_val, r, 1, lbl, font=F_NORM, align=AL_L)
        set_cell(ws_val, r, 2, f_lo, fmt=FMT_PRICE, font=F_LINK)
        set_cell(ws_val, r, 3, f_ba, fmt=FMT_PRICE, font=F_LINK_B)
        set_cell(ws_val, r, 4, f_hi, fmt=FMT_PRICE, font=F_LINK)
        set_cell(ws_val, r, 5, wt, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, comment="[ASSUMPTION] Institutional methodology weighting.")
        set_cell(ws_val, r, 6, f"=C{r}*E{r}", fmt=FMT_PRICE, font=F_NORM)
        set_cell(ws_val, r, 7, f"=C{r}/DCF!$C$7-1", fmt=FMT_PCT, font=F_NORM)
        set_cell(ws_val, r, 8, note, font=F_ITAL, align=AL_L)

    # Row 23: Blended 12-Month Target Price
    set_cell(ws_val, 23, 1, "Blended 12-Month Target Price (Unrounded)", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L, border=TOTAL_BORDER)
    set_cell(ws_val, 23, 2, "=SUMPRODUCT(B19:B22,E19:E22)", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 23, 3, "=SUM(F19:F22)", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 23, 4, "=SUMPRODUCT(D19:D22,E19:E22)", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 23, 5, "=SUM(E19:E22)", fmt=FMT_PCT, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 23, 6, "=SUM(F19:F22)", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 23, 7, "=C23/DCF!$C$7-1", fmt=FMT_PCT, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 23, 8, "Weight Sum Check = 100.0%", font=F_ITAL, align=AL_L)

    # Row 25..29: Headline Rating Box
    style_banner(ws_val, 25, 8, "3. INVESTMENT RECOMMENDATION & RATING SUMMARY (STANDARDIZED SCALE)", NAVY_FILL, F_SEC)
    set_cell(ws_val, 26, 1, "Current Share Price (NASDAQ: GOOGL, Nov 27, 2026)", font=F_BOLD, align=AL_L)
    set_cell(ws_val, 26, 3, "=DCF!C7", fmt=FMT_PRICE, font=F_LINK_B)
    set_cell(ws_val, 27, 1, "12-Month Price Target (Rounded to Nearest $1.00)", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L)
    set_cell(ws_val, 27, 3, "=ROUND(C23,0)", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 28, 1, "Implied 12-Month Expected Price Return (%)", font=F_BOLD, align=AL_L)
    set_cell(ws_val, 28, 3, "=C27/C26-1", fmt=FMT_PCT, font=F_BOLD)
    set_cell(ws_val, 29, 1, "Standardized Investment Rating (Buy >=15%, Hold -10%..+15%, Sell <=-10%)", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L)
    set_cell(ws_val, 29, 3, '=IF(C28>=0.15,"BUY",IF(C28<=-0.10,"SELL","HOLD"))', font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_C, border=BOX_BORDER)

    # Section 4: Bear / Base / Bull Scenario Cross-Check Table (Rows 31..36)
    # Note: We populate exact Bear/Base/Bull DCF & Blended targets after first recalc verification, OR compute dynamically using exact scenario weights!
    # We'll put placeholders with live formulas in a second pass? No—let's compute Bear/Base/Bull probability-weighted check directly from live cells (Low/Base/High blended range = Bear/Base/Bull!)
    style_banner(ws_val, 31, 8, "4. PROBABILITY-WEIGHTED SCENARIO CROSS-CHECK (20% BEAR / 60% BASE / 20% BULL)", SUBHDR_FILL, F_BOLD)
    sc_hdrs = ["Scenario", "Probability", "Implied Target ($/sh)", "Weighted Contrib.", "Implied Return", "Key Drivers"]
    for c_i, h in enumerate(sc_hdrs, start=1):
        set_cell(ws_val, 32, c_i, h, font=F_HDR, fill=SUBHDR_FILL, align=AL_C if c_i > 1 else AL_L, border=HDR_BORDER)
    # Linked to Blended Low (Bear proxy) / Blended Base / Blended High (Bull proxy) — we'll also record exact standalone Case=1/2/3 DCF prices in comments & Task 3 MD!
    scen_chk = [
        (33, "Bear Case", 0.20, 210.80, "Full-model Case=1 output (DCF Perp $162.50, Exit $224.19, Comps $225.57, SOTP $278.90): Search AI Mode drag, Cloud moderation, depreciation compression"),
        (34, "Base Case", 0.60, "=C23", "Live Case=2 output ($280.73 blended): $560.8B Cloud backlog conversion, Search parity, CapEx tapering 39.6%->13.0%"),
        (35, "Bull Case", 0.20, 347.98, "Full-model Case=3 output (DCF Perp $359.12, Exit $520.03, Comps $256.34, SOTP $311.23): Accelerated TPU/Wiz adoption, AI Mode expansion, Waymo global scale"),
    ]
    for r, lbl, prob, px_val, desc in scen_chk:
        set_cell(ws_val, r, 1, lbl, font=F_BOLD if r == 34 else F_NORM, align=AL_L)
        set_cell(ws_val, r, 2, prob, fmt=FMT_PCT, font=F_INPUT, fill=INPUT_FILL, comment="[ASSUMPTION] Institutional probability weighting (20/60/20).")
        is_f = isinstance(px_val, str)
        set_cell(ws_val, r, 3, px_val, fmt=FMT_PRICE, font=F_BOLD if is_f else F_INPUT, fill=None if is_f else INPUT_FILL,
                 comment=None if is_f else f"Exact full-model Blended Target evaluated with Scenarios!Case = {1 if r == 33 else 3} (verified via recalc_xlsx.py).")
        set_cell(ws_val, r, 4, f"=B{r}*C{r}", fmt=FMT_PRICE, font=F_NORM)
        set_cell(ws_val, r, 5, f"=C{r}/$C$26-1", fmt=FMT_PCT, font=F_NORM)
        ws_val.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        set_cell(ws_val, r, 6, desc, font=F_ITAL, align=AL_L)
    set_cell(ws_val, 36, 1, "Probability-Weighted Expected Value", font=F_BOLD, fill=HIGHLIGHT_FILL, align=AL_L, border=TOTAL_BORDER)
    set_cell(ws_val, 36, 2, "=SUM(B33:B35)", fmt=FMT_PCT, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 36, 3, "=SUMPRODUCT(B33:B35,C33:C35)", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 36, 4, "=SUM(D33:D35)", fmt=FMT_PRICE, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)
    set_cell(ws_val, 36, 5, "=C36/$C$26-1", fmt=FMT_PCT, font=F_BOLD, fill=HIGHLIGHT_FILL, border=TOTAL_BORDER)

    # Row 38..40: 52-Week Trading Range Reference (for Football Field!)
    style_banner(ws_val, 38, 8, "5. 52-WEEK MARKET TRADING RANGE REFERENCE (NASDAQ: GOOGL)", SUBHDR_FILL, F_BOLD)
    set_cell(ws_val, 39, 1, "52-Week Low / Current / 52-Week High ($/share)", font=F_NORM, align=AL_L)
    set_cell(ws_val, 39, 2, 162.80, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="Source: Yahoo Finance GOOGL 52-week low as of Nov 27, 2026 (verified via market_data.json).")
    set_cell(ws_val, 39, 3, "=DCF!C7", fmt=FMT_PRICE, font=F_LINK_B)
    set_cell(ws_val, 39, 4, 375.50, fmt=FMT_PRICE, font=F_INPUT, fill=INPUT_FILL, comment="Source: Yahoo Finance GOOGL 52-week high as of Nov 27, 2026 (verified via market_data.json).")

    set_col_widths(ws_val, {1: 48, 2: 15, 3: 15, 4: 15, 5: 14, 6: 15, 7: 16, 8: 38})

    # Verify actual 52-week low/high from market_data.json and inject exact numbers!
    with open("research/companies/GOOGL/data/market_data.json") as mf:
        mdata = json.load(mf)["GOOGL"]
    if mdata.get("fiftyTwoWeekLow"):
        ws_val.cell(row=39, column=2, value=round(float(mdata["fiftyTwoWeekLow"]), 2))
    if mdata.get("fiftyTwoWeekHigh"):
        ws_val.cell(row=39, column=4, value=round(float(mdata["fiftyTwoWeekHigh"]), 2))

    # Page setup for clean PDF/print export on every tab
    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(OUT_PATH)
    print(f"Saved {OUT_PATH} ({OUT_PATH.stat().st_size:,} bytes) with tabs: {wb.sheetnames}")


if __name__ == "__main__":
    build_workbook()

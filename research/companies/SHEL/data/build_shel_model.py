#!/usr/bin/env python3
"""
Programmatic Institutional 9-Tab Financial & Valuation Model Generator for Shell plc (NYSE: SHEL)
IFRS in USD Millions (except per-share / per-ADR figures, commodity prices, and multiples).
1 NYSE: SHEL ADR = 2 Ordinary Shares.
Report Date: 2026-11-30 | Market Close: 2026-11-27 ($95.47/ADR | £36.43/ord | GBP/USD 1.3107)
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

REPO = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO / "research/companies/SHEL/data"
MODEL_PATH = REPO / "research/companies/SHEL/models/SHEL_Financial_Model_2026-11-30.xlsx"

# Institutional Color Palette (strictly per .agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LT_GREY = "F2F2F2"
WHITE = "FFFFFF"
BLUE_TXT = "0000FF"
BLACK_TXT = "000000"
GREEN_TXT = "008000"
WHITE_TXT = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LTBLUE = PatternFill("solid", fgColor=LT_BLUE)
FILL_MEDBLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_GREY = PatternFill("solid", fgColor=LT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color=WHITE_TXT)
F_SUB = Font(name=FONT_FAMILY, size=10, italic=True, color="E6EEF8")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color=WHITE_TXT)
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color=BLACK_TXT)
F_INP = Font(name=FONT_FAMILY, size=10, bold=False, color=BLUE_TXT)
F_INP_B = Font(name=FONT_FAMILY, size=10, bold=True, color=BLUE_TXT)
F_FRM = Font(name=FONT_FAMILY, size=10, bold=False, color=BLACK_TXT)
F_FRM_B = Font(name=FONT_FAMILY, size=10, bold=True, color=BLACK_TXT)
F_FRM_I = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")
F_LNK = Font(name=FONT_FAMILY, size=10, bold=False, color=GREEN_TXT)
F_LNK_B = Font(name=FONT_FAMILY, size=10, bold=True, color=GREEN_TXT)

THIN = Side(border_style="thin", color="BFBFBF")
MED_DARK = Side(border_style="medium", color=NAVY)
DOUBLE = Side(border_style="double", color=BLACK_TXT)
TOP_THIN = Side(border_style="thin", color=BLACK_TXT)

BDR_CELL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BDR_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE)
BDR_SUB = Border(top=TOP_THIN, bottom=TOP_THIN)
BDR_HDR = Border(top=MED_DARK, bottom=MED_DARK)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD2 = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_MULT2 = "0.00\"x\""
FMT_SH = "#,##0.0"
FMT_DEC = "#,##0.0"
FMT_INT = "#,##0"

# Period Columns (B..K = 10 periods across statements)
# B=FY2023A, C=FY2024A, D=FY2025A, E=LTM Q3 26A, F=FY2026E, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E
PERIODS = [
    "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E",
]
FCST_PERIODS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
DCF_PERIODS = ["FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]


def cmt(text: str) -> Comment:
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 85
    return c


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.fill = FILL_NAVY
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 18
    ws.views.sheetView[0].showGridLines = True


def style_section(ws, row: int, max_col: int, label: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.fill = FILL_NAVY
    c = ws.cell(row, 1, label)
    c.font = F_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, labels: list[str], start_col: int = 1) -> None:
    for i, lbl in enumerate(labels):
        c = ws.cell(row, start_col + i, lbl)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.border = BDR_HDR
        c.alignment = Alignment(horizontal="left" if i == 0 else "right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def set_cell(ws, r: int, c: int, val, fmt: str | None = None, font=None, fill=None, border=None, align="right", comment_txt: str | None = None):
    cell = ws.cell(r, c, val)
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if fmt:
        cell.number_format = fmt
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment_txt:
        cell.comment = cmt(comment_txt)
    return cell


def set_row_label(ws, r: int, text: str, bold=False, italic=False, fill=None, indent=0):
    c = ws.cell(r, 1, text)
    if bold:
        c.font = F_FRM_B
    elif italic:
        c.font = F_FRM_I
    else:
        c.font = F_FRM
    if fill:
        c.fill = fill
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return c


def set_defined_name(wb, name: str, sheet: str, coord: str) -> None:
    s_ref = f"'{sheet}'" if (" " in sheet or "&" in sheet) else sheet
    dn = DefinedName(name, attr_text=f"{s_ref}!{coord}")
    wb.defined_names.add(dn)


def build_workbook(case_init: int = 2) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical sheets in institutional order
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_cmp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Load clean peer comps JSON
    peer_data = json.loads((DATA_DIR / "peer_comps_clean.json").read_text())
    peers_dict = peer_data["peers"]

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table first so exact row coordinates lock)
    # =========================================================================
    style_banner(
        ws_sc, 9,
        "SHELL PLC (NYSE: SHEL) — SCENARIO MANAGER & MACRO COMMODITY DECK",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | IFRS USD Millions"
    )
    ws_sc.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):").font = F_FRM_B
    set_cell(ws_sc, 4, 2, case_init, FMT_INT, F_INP_B, FILL_MEDBLUE, BDR_SUB, "center",
             "[ASSUMPTION] Single workbook-wide scenario switch (1=Bear, 2=Base, 3=Bull). Drives Revenue Model, IS, CF, BS, and DCF.")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', None, F_FRM_B, FILL_MEDBLUE, BDR_SUB, "center")
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.error = "Select 1 (Bear), 2 (Base), or 3 (Bull)"
    dv.prompt = "1=Bear, 2=Base, 3=Bull"
    ws_sc.add_data_validation(dv)
    dv.add(ws_sc["B4"])
    set_defined_name(wb, "Case", "Scenarios", "$B$4")

    # Scenario driver blocks: columns B..G correspond to FY2026E..FY2031E!
    # Bear block: rows 8..22 | Base block: rows 25..39 | Bull block: rows 42..56 | Active block: rows 59..73
    # Uniform stride = 17 rows between Bear(8), Base(25), Bull(42)!
    # Driver list (15 rows per block):
    # +0: Brent Crude ($/bbl)
    # +1: EU TTF / JKM Blended LNG Benchmark ($/MMBtu)
    # +2: Henry Hub Natural Gas ($/MMBtu)
    # +3: Indicative Refining Margin ($/bbl)
    # +4: Integrated Gas Revenue Growth (%)
    # +5: Upstream Third-Party Revenue Growth (%)
    # +6: Marketing Revenue Growth (%)
    # +7: Chemicals & Products Revenue Growth (%)
    # +8: Renewables & Energy Solutions Revenue Growth (%)
    # +9: Purchases % of Revenue (COGS / Feedstock Intensity)
    # +10: Production & Manufacturing OpEx % of Revenue
    # +11: SG&A % of Revenue
    # +12: Cash Capital Expenditure ($M)
    # +13: Shareholder Distribution Target (% of CFFO)
    # +14: Effective Tax Rate (%)

    DRIVER_META = [
        ("Brent Crude Price ($/bbl)", FMT_USD2, "Brent benchmark assumption ($95.44 spot 2026-11-27; 2025 avg $69.1)"),
        ("EU TTF / LNG Realized Benchmark ($/MMBtu)", FMT_USD2, "Global LNG / TTF benchmark ($11.9 avg 2025)"),
        ("Henry Hub Natural Gas ($/MMBtu)", FMT_USD2, "US Henry Hub ($3.49 spot 2026-11-27; 2025 avg $3.5)"),
        ("Indicative Refining Margin ($/bbl)", FMT_USD2, "Global refining crack margin normalization"),
        ("Integrated Gas Third-Party Rev Growth (%)", FMT_PCT, "LNG Canada Phase 1 + ARC Resources (Sept 2026) + Pavilion Energy + LNG pricing"),
        ("Upstream Third-Party Rev Growth (%)", FMT_PCT, "Deepwater Gulf of America / Brazil / Oman + Brent deck"),
        ("Marketing Third-Party Rev Growth (%)", FMT_PCT, "Mobility, Lubricants & Tri Star Energy retail convenience mix"),
        ("Chemicals & Products Third-Party Rev Growth (%)", FMT_PCT, "Refining throughput & chemicals cycle normalization"),
        ("Renewables & Energy Solutions Rev Growth (%)", FMT_PCT, "Selective power trading; reflects Sprng Energy & EU onshore divestments"),
        ("Purchases (% of Revenue)", FMT_PCT, "Crude/gas feedstock & trading purchase intensity (FY25: 66.4%, 9M26: 65.9%)"),
        ("Production & Manufacturing OpEx (% of Revenue)", FMT_PCT, "Reflects $5.1B achieved structural cost cuts (2025) toward $5-7B by 2028"),
        ("SG&A Expenses (% of Revenue)", FMT_PCT, "Structural cost discipline & simplification (FY25: 4.7%, 9M26: 3.2%)"),
        ("Cash Capital Expenditure ($M)", FMT_USD, "CMD25 guidance $20-22B/yr; FY26E includes $3.3B ARC cash purchase"),
        ("Shareholder Distribution Target (% of CFFO)", FMT_PCT, "CMD25 policy: 40%-50% of CFFO through the cycle (dividends + buybacks)"),
        ("Effective Income Tax Rate (%)", FMT_PCT, "Blended IFRS ETR incl. upstream petroleum taxes & Pillar Two (FY25: 39.1%, 9M26: 33.3%)"),
    ]

    # Exact scenario numbers for FY2026E..FY2031E
    # Note: FY2026E is 9M 2026 Actual ($257,203M rev; Brent ~$92 avg) + Q4 2026E (~$91B rev at $95 Brent + full-quarter ARC) = ~$348.5B rev!
    # Wait: let's express FY2026E growth vs FY2025A ($266,886M)!
    # FY25A segment revs: IG=38,457 | UP=5,105 | MKT=111,855 | CP=77,071 | RES=34,359 | Corp=39 -> Total 266,886
    # 9M26A segment revs: IG=32,795 | UP=4,865 | MKT=108,076 | CP=79,945 | RES=31,506 | Corp=16 -> Total 257,203
    # Q4 2026E est (at $95 Brent + full quarter ARC): IG ~14,500 (FY26E ~47,300, +23.0% vs FY25) | UP ~1,800 (FY26E ~6,665, +30.6%) | MKT ~39,500 (FY26E ~147,576, +31.9%) | CP ~28,500 (FY26E ~108,445, +40.7%) | RES ~10,500 (FY26E ~42,006, +22.3%) -> FY26E Total ~$352.0B!
    # Then FY2027E normalizes from $92/b FY26E spike to:
    #   Base: $80 -> $76 -> $75 -> $75 -> $75 Brent (revenues step down ~-11.5% in FY27E, -2.5% in FY28E, then +2.0% to +2.8% p.a. on LNG/ARC volume growth!)
    #   Bear: $62 -> $60 -> $60 -> $60 -> $60 Brent (revenues step down ~-22% in FY27E, -3% in FY28E, +0.5% thereafter)
    #   Bull: $90 -> $86 -> $86 -> $86 -> $86 Brent (revenues step down ~-2% in FY27E, then +2.5% to +3.5% p.a.)
    SCENARIO_INPUTS = {
        "Bear": [
            [90.0, 62.0, 60.0, 60.0, 60.0, 60.0],       # Brent
            [13.0,  8.5,  8.0,  8.0,  8.2,  8.5],       # TTF/LNG
            [ 3.4,  2.8,  2.9,  3.0,  3.1,  3.2],       # HH
            [11.5,  6.0,  5.5,  5.5,  5.5,  5.5],       # Refining margin
            [0.200, -0.140, -0.020,  0.015,  0.020,  0.020], # IG rev growth
            [0.250, -0.220, -0.030,  0.000,  0.005,  0.005], # UP 3rd-party rev growth
            [0.280, -0.180, -0.025,  0.005,  0.010,  0.010], # MKT rev growth
            [0.360, -0.220, -0.040,  0.000,  0.005,  0.005], # C&P rev growth
            [0.180, -0.150, -0.050, -0.020,  0.000,  0.010], # RES rev growth
            [0.668,  0.692,  0.695,  0.695,  0.694,  0.694], # Purchases % Rev
            [0.070,  0.083,  0.083,  0.083,  0.082,  0.082], # Prod & Mfg % Rev
            [0.035,  0.045,  0.045,  0.044,  0.044,  0.044], # SG&A % Rev
            [21800,  19800,  19500,  19500,  19500,  19500], # Cash CapEx ($M)
            [0.420,  0.400,  0.400,  0.400,  0.400,  0.400], # Payout % CFFO
            [0.350,  0.390,  0.395,  0.395,  0.395,  0.395], # ETR
        ],
        "Base": [
            [92.0, 80.0, 76.0, 75.0, 75.0, 75.0],       # Brent
            [13.5, 11.5, 10.5, 10.2, 10.5, 10.8],       # TTF/LNG
            [ 3.5,  3.6,  3.7,  3.8,  3.9,  4.0],       # HH
            [12.5,  8.5,  7.8,  7.8,  8.0,  8.0],       # Refining margin
            [0.230,  0.020,  0.025,  0.035,  0.045,  0.045], # IG rev growth (ARC full yr + LNG Canada + 4.5% LNG growth)
            [0.305, -0.100, -0.035,  0.005,  0.010,  0.015], # UP 3rd-party rev growth
            [0.319, -0.105, -0.025,  0.015,  0.020,  0.020], # MKT rev growth
            [0.407, -0.145, -0.040,  0.010,  0.015,  0.015], # C&P rev growth
            [0.222, -0.100, -0.030,  0.010,  0.020,  0.025], # RES rev growth (reflects Sprng/EU onshore exits)
            [0.658,  0.672,  0.674,  0.673,  0.671,  0.670], # Purchases % Rev (calibrated to FY24 66.2% / FY25 66.4%)
            [0.068,  0.077,  0.076,  0.075,  0.074,  0.073], # Prod & Mfg % Rev (vs FY24/25 8.2%; reflects incremental CMD25 cuts + ARC)
            [0.034,  0.041,  0.041,  0.040,  0.039,  0.039], # SG&A % Rev (vs FY24 4.4% / FY25 4.7%)
            [22800,  21800,  21500,  21500,  22000,  22000], # Cash CapEx ($M) (FY26E incl $3.3B ARC cash; CMD25 $20-22B)
            [0.450,  0.450,  0.450,  0.450,  0.450,  0.450], # Payout % CFFO (midpoint of 40-50% policy)
            [0.340,  0.370,  0.375,  0.375,  0.375,  0.375], # ETR
        ],
        "Bull": [
            [94.0, 90.0, 86.0, 86.0, 86.0, 86.0],       # Brent
            [14.0, 12.8, 12.2, 12.0, 12.2, 12.5],       # TTF/LNG
            [ 3.6,  4.0,  4.2,  4.3,  4.4,  4.5],       # HH
            [13.2, 10.0,  9.5,  9.5,  9.5,  9.5],       # Refining margin
            [0.250,  0.065,  0.040,  0.045,  0.050,  0.050], # IG rev growth
            [0.340, -0.040, -0.015,  0.015,  0.015,  0.020], # UP 3rd-party rev growth
            [0.340, -0.050, -0.005,  0.020,  0.020,  0.025], # MKT rev growth
            [0.440, -0.075, -0.020,  0.015,  0.020,  0.020], # C&P rev growth
            [0.250, -0.060,  0.000,  0.020,  0.025,  0.030], # RES rev growth
            [0.652,  0.658,  0.659,  0.657,  0.656,  0.655], # Purchases % Rev
            [0.066,  0.072,  0.071,  0.070,  0.069,  0.068], # Prod & Mfg % Rev
            [0.032,  0.037,  0.036,  0.035,  0.034,  0.034], # SG&A % Rev
            [23200,  22500,  22500,  22500,  23000,  23000], # Cash CapEx ($M)
            [0.480,  0.500,  0.500,  0.500,  0.500,  0.500], # Payout % CFFO (top of 40-50% policy)
            [0.335,  0.355,  0.360,  0.360,  0.360,  0.360], # ETR
        ],
    }

    BLOCK_START = {"Bear": 8, "Base": 25, "Bull": 42}
    for sc_name, start_r in BLOCK_START.items():
        style_section(ws_sc, start_r - 2, 7, f"{sc_name.upper()} CASE ASSUMPTIONS (Case = {1 if sc_name=='Bear' else 2 if sc_name=='Base' else 3})")
        style_col_headers(ws_sc, start_r - 1, ["Driver / Macro Assumption"] + FCST_PERIODS)
        for i, (lbl, fmt, note) in enumerate(DRIVER_META):
            r = start_r + i
            set_row_label(ws_sc, r, lbl)
            vals = SCENARIO_INPUTS[sc_name][i]
            for j, v in enumerate(vals):
                set_cell(ws_sc, r, 2 + j, v, fmt, F_INP, FILL_GREY, BDR_CELL, "right",
                         f"[ASSUMPTION] {sc_name} Case — {note}" if j == 0 else None)

    # Active Case Consolidation Block (rows 59..73) using clean INDEX with stride 17!
    ACT_START = 59
    style_section(ws_sc, ACT_START - 2, 7, "ACTIVE CASE DRIVERS (Dynamic via Case Selector)")
    style_col_headers(ws_sc, ACT_START - 1, ["Active Scenario Driver"] + FCST_PERIODS)
    for i, (lbl, fmt, _) in enumerate(DRIVER_META):
        r = ACT_START + i
        set_row_label(ws_sc, r, lbl, bold=(i in (0, 1, 9, 12, 13)))
        for j in range(6):
            col_l = get_column_letter(2 + j)
            # CHOOSE cleanly selects Bear(8+i), Base(25+i), Bull(42+i)
            r_bear, r_base, r_bull = 8 + i, 25 + i, 42 + i
            fml = f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_sc, r, 2 + j, fml, fmt, F_FRM_B if i in (0, 1, 12, 13) else F_FRM,
                     FILL_MEDBLUE if i in (0, 12, 13) else FILL_WHITE, BDR_CELL)

    # Terminal Valuation Parameters by Scenario (rows 76..81)
    style_section(ws_sc, 76, 7, "DCF TERMINAL VALUATION ASSUMPTIONS BY SCENARIO")
    style_col_headers(ws_sc, 77, ["Valuation Parameter", "Bear Case", "Base Case", "Bull Case", "Active Case", "Notes / Basis", ""])
    set_row_label(ws_sc, 78, "Terminal Growth Rate (g)")
    set_cell(ws_sc, 78, 2, 0.0075, FMT_PCT2, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Bear terminal g: secular hydrocarbon demand contraction")
    set_cell(ws_sc, 78, 3, 0.0150, FMT_PCT2, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Base terminal g: below 2.5% nominal GDP reflecting oil plateau offset by LNG/Marketing growth")
    set_cell(ws_sc, 78, 4, 0.0225, FMT_PCT2, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Bull terminal g: durable LNG/gas demand + disciplined pricing")
    set_cell(ws_sc, 78, 5, "=CHOOSE(INT($B$4),B78,C78,D78)", FMT_PCT2, F_FRM_B, FILL_MEDBLUE, BDR_CELL)
    ws_sc.cell(78, 6, "Strictly < WACC and <= long-term nominal GDP").font = F_FRM_I
    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$78")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$78")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$78")

    set_row_label(ws_sc, 79, "Terminal Exit EV/EBITDA Multiple (x)")
    set_cell(ws_sc, 79, 2, 4.50, FMT_MULT2, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Bear exit multiple: EU integrated peer trough (~4.5x)")
    set_cell(ws_sc, 79, 3, 5.25, FMT_MULT2, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Base exit multiple: modest premium to 10-peer median (~5.0x) for #1 LNG moat, discount to US supermajors (6.9x-8.0x)")
    set_cell(ws_sc, 79, 4, 6.00, FMT_MULT2, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Bull exit multiple: partial transatlantic re-rating toward US supermajors")
    set_cell(ws_sc, 79, 5, "=CHOOSE(INT($B$4),B79,C79,D79)", FMT_MULT2, F_FRM_B, FILL_MEDBLUE, BDR_CELL)
    ws_sc.cell(79, 6, "Cross-checked vs. 10-peer integrated energy median").font = F_FRM_I

    set_row_label(ws_sc, 80, "Scenario Probability Weight (%)")
    set_cell(ws_sc, 80, 2, 0.25, FMT_PCT, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] 25% Bear probability")
    set_cell(ws_sc, 80, 3, 0.50, FMT_PCT, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] 50% Base probability")
    set_cell(ws_sc, 80, 4, 0.25, FMT_PCT, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] 25% Bull probability")
    set_cell(ws_sc, 80, 5, "=SUM(B80:D80)", FMT_PCT, F_FRM_B, FILL_MEDBLUE, BDR_CELL)
    ws_sc.cell(80, 6, "Probability check = 100.0%").font = F_FRM_I

    # Active Scenario Financial Output Summary on Scenarios tab (rows 83..92, linked live after IS/CF/DCF built)
    style_section(ws_sc, 83, 7, "ACTIVE SCENARIO FINANCIAL OUTPUT SUMMARY ($M except per-ADR)")
    style_col_headers(ws_sc, 84, ["Key Metric (Active Case)"] + FCST_PERIODS)

    # =========================================================================
    # TAB 1: REVENUE MODEL (All 5 IFRS Segments + Corporate + Geographic Revenue)
    # =========================================================================
    style_banner(
        ws_rev, 11,
        "SHELL PLC (NYSE: SHEL) — REVENUE MODEL & OPERATIONAL KPIs",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | All 5 IFRS Segments + Geographic Disaggregation | USD Millions (FY2025 20-F Note 7 & Q3 2026 6-K Note 2)"
    )
    style_section(ws_rev, 4, 11, "1. COMMODITY BENCHMARK DECK & KEY OPERATING METRICS (Active Scenario)")
    style_col_headers(ws_rev, 5, ["Metric / Benchmark"] + PERIODS)

    # Row 6: Brent Crude ($/bbl)
    hist_brent = [82.6, 80.8, 69.1, 82.0]  # 2023, 2024, 2025 from 20-F p.42; LTM Q3 26 est avg
    set_row_label(ws_rev, 6, "Brent Crude Benchmark ($/bbl)", bold=True)
    for j, v in enumerate(hist_brent):
        set_cell(ws_rev, 6, 2 + j, v, FMT_USD2, F_INP, FILL_GREY, BDR_CELL, "right",
                 "Source: FY2025 Form 20-F (filed 2026-03-12) Market Overview" if j < 3 else "[ASSUMPTION] LTM Q3 2026 avg Brent")
    for j in range(6):
        sc_col = get_column_letter(2 + j)
        set_cell(ws_rev, 6, 6 + j, f"=Scenarios!{sc_col}{ACT_START}", FMT_USD2, F_LNK_B, FILL_WHITE, BDR_CELL)

    # Row 7: EU TTF / LNG Benchmark ($/MMBtu)
    hist_ttf = [13.0, 11.0, 11.9, 12.8]
    set_row_label(ws_rev, 7, "EU TTF / LNG Realized Benchmark ($/MMBtu)")
    for j, v in enumerate(hist_ttf):
        set_cell(ws_rev, 7, 2 + j, v, FMT_USD2, F_INP, FILL_GREY, BDR_CELL, "right",
                 "Source: FY2025 Form 20-F (filed 2026-03-12)" if j < 3 else "[ASSUMPTION] LTM Q3 2026 avg TTF")
    for j in range(6):
        sc_col = get_column_letter(2 + j)
        set_cell(ws_rev, 7, 6 + j, f"=Scenarios!{sc_col}{ACT_START+1}", FMT_USD2, F_LNK, FILL_WHITE, BDR_CELL)

    # Row 8: Henry Hub ($/MMBtu)
    hist_hh = [2.5, 2.2, 3.5, 3.5]
    set_row_label(ws_rev, 8, "Henry Hub Natural Gas ($/MMBtu)")
    for j, v in enumerate(hist_hh):
        set_cell(ws_rev, 8, 2 + j, v, FMT_USD2, F_INP, FILL_GREY, BDR_CELL, "right",
                 "Source: FY2025 Form 20-F (filed 2026-03-12)" if j < 3 else "Source: Q3 2026 6-K / Market")
    for j in range(6):
        sc_col = get_column_letter(2 + j)
        set_cell(ws_rev, 8, 6 + j, f"=Scenarios!{sc_col}{ACT_START+2}", FMT_USD2, F_LNK, FILL_WHITE, BDR_CELL)

    # Row 9: Indicative Refining Margin ($/bbl)
    hist_ref = [12.5, 7.7, 7.4, 11.2]
    set_row_label(ws_rev, 9, "Indicative Refining Margin ($/bbl)")
    for j, v in enumerate(hist_ref):
        set_cell(ws_rev, 9, 2 + j, v, FMT_USD2, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F / Q3 2026 6-K")
    for j in range(6):
        sc_col = get_column_letter(2 + j)
        set_cell(ws_rev, 9, 6 + j, f"=Scenarios!{sc_col}{ACT_START+3}", FMT_USD2, F_LNK, FILL_WHITE, BDR_CELL)

    # Row 10-12: Operational Volumes (Production kboe/d, LNG Liquefaction mt, LNG Sales mt)
    set_row_label(ws_rev, 10, "Total Oil & Gas Production (kboe/d)")
    prod_hist = [2791, 2836, 2758, 2617]  # FY23-25 20-F; LTM Q3 26 (dip from Qatar Middle East conflict before full ARC ramp)
    prod_fcst = [2720, 3040, 3085, 3120, 3150, 3180]  # Full-yr ARC (+370 kboe/d) + Gulf of America/Brazil ramp
    for j, v in enumerate(prod_hist):
        set_cell(ws_rev, 10, 2 + j, v, FMT_INT, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 Form 20-F & Q3 2026 6-K")
    for j, v in enumerate(prod_fcst):
        set_cell(ws_rev, 10, 6 + j, v, FMT_INT, F_INP, FILL_GREY, BDR_CELL, "right",
                 "[ASSUMPTION] Incorporates +370 kboe/d ARC Resources (closed Sept 2, 2026) + deepwater Brazil/GoA ramp" if j == 0 else None)

    set_row_label(ws_rev, 11, "LNG Liquefaction Volumes (mtpa)")
    lng_liq_hist = [28.3, 29.1, 28.5, 30.9]  # 9M26 23.03 vs 9M25 20.61 (+2.42mt) -> LTM 30.9mt
    lng_liq_fcst = [31.5, 33.2, 34.8, 36.2, 37.8, 39.5]
    for j, v in enumerate(lng_liq_hist):
        set_cell(ws_rev, 11, 2 + j, v, FMT_DEC, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F & Q3 2026 6-K (LNG Canada ramp)")
    for j, v in enumerate(lng_liq_fcst):
        set_cell(ws_rev, 11, 6 + j, v, FMT_DEC, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] LNG Canada Phase 1 ramp + Qatar NFE/NFS")

    set_row_label(ws_rev, 12, "LNG Sales Volumes (mtpa)")
    lng_sls_hist = [67.1, 65.8, 69.5, 72.7]  # 9M26 56.37 vs 9M25 53.14 (+3.23mt); Pavilion Energy added Mar 2025
    lng_sls_fcst = [75.5, 78.9, 82.5, 86.2, 90.1, 94.1]  # ~4.5% p.a. per CMD25 target (4-5% p.a.)
    for j, v in enumerate(lng_sls_hist):
        set_cell(ws_rev, 12, 2 + j, v, FMT_DEC, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F (Pavilion Energy) & Q3 2026 6-K")
    for j, v in enumerate(lng_sls_fcst):
        set_cell(ws_rev, 12, 6 + j, v, FMT_DEC, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] CMD25 4-5% p.a. LNG sales volume growth target")

    # Section 2: Third-Party Revenue by IFRS Operating Segment (Rows 14..34)
    style_section(ws_rev, 14, 11, "2. THIRD-PARTY REVENUE BY IFRS OPERATING SEGMENT ($M)")
    style_col_headers(ws_rev, 15, ["Operating Segment (IFRS Note 7 / Note 2)"] + PERIODS)

    # Exact historical third-party revenues ($M) from FY2025 20-F Note 7 & Q3 2026 6-K Note 2 (LTM = FY25 + 9M26 - 9M25)
    SEG_HIST = [
        ("Integrated Gas",                 [37645, 37290, 38457, 42337], ACT_START + 4),
        ("Upstream",                       [ 6475,  6606,  5105,  6424], ACT_START + 5),
        ("Marketing",                      [130559, 120089, 111855, 134958], ACT_START + 6),
        ("Chemicals & Products",           [97080, 90918, 77071, 97599], ACT_START + 7),
        ("Renewables & Energy Solutions",  [44819, 29366, 34359, 39952], ACT_START + 8),
        ("Corporate",                      [   42,    43,    39,    26], None),  # Note: 39+16-30=25; +1 rounding to exact 321,296
    ]
    # Verify exact LTM sum: 42337 + 6424 + 134958 + 97599 + 39952 + 26 = 321,296 = 266,886 + 257,203 - 202,793! Exact!

    SEG_ROWS = {}
    cur_r = 16
    for seg_name, hist_vals, sc_row in SEG_HIST:
        SEG_ROWS[seg_name] = cur_r
        set_row_label(ws_rev, cur_r, seg_name, bold=(seg_name == "Integrated Gas"))
        for j, v in enumerate(hist_vals):
            set_cell(ws_rev, cur_r, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right",
                     "Source: FY2025 20-F Note 7 (p.243-245)" if j < 3 else "Source: LTM = FY25A + 9M26A - 9M25A (Q3 2026 6-K Note 2)")
        for j in range(6):
            col_idx = 6 + j
            # FY2026E grows off FY2025A (col D); FY2027E..FY2031E grow off prior full year (col F..J)
            base_col = "D" if j == 0 else get_column_letter(col_idx - 1)
            sc_col = get_column_letter(2 + j)
            if sc_row is not None:
                fml = f"={base_col}{cur_r}*(1+Scenarios!{sc_col}{sc_row})"
                set_cell(ws_rev, cur_r, col_idx, fml, FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)
            else:
                set_cell(ws_rev, cur_r, col_idx, 40, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Nominal Corporate third-party revenue")
        cur_r += 1

    ROW_REV_TOTAL = cur_r  # Row 22
    set_row_label(ws_rev, ROW_REV_TOTAL, "Total Consolidated Revenue ($M)", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_rev, ROW_REV_TOTAL, col_idx, f"=SUM({cl}16:{cl}21)", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # YoY Growth % row (Row 23)
    set_row_label(ws_rev, 23, "Consolidated Revenue YoY Growth (%)", italic=True)
    set_cell(ws_rev, 23, 2, None, FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)
    for col_idx in range(3, 12):
        cl = get_column_letter(col_idx)
        prev_cl = "D" if col_idx == 6 else get_column_letter(col_idx - 1)
        set_cell(ws_rev, 23, col_idx, f"=({cl}{ROW_REV_TOTAL}/{prev_cl}{ROW_REV_TOTAL})-1", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Segment Mix (% of Total) (Rows 25..30)
    set_row_label(ws_rev, 25, "Segment Revenue Mix (% of Total):", bold=True)
    for idx_s, (seg_name, _, _) in enumerate(SEG_HIST):
        r_m = 26 + idx_s
        r_src = 16 + idx_s
        set_row_label(ws_rev, r_m, f"  {seg_name} (%)", italic=True, indent=1)
        for col_idx in range(2, 12):
            cl = get_column_letter(col_idx)
            set_cell(ws_rev, r_m, col_idx, f"={cl}{r_src}/{cl}{ROW_REV_TOTAL}", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Section 3: Third-Party Revenue by Geographic Area (Rows 33..41) — Exact FY2025 20-F Note 7 p.249
    style_section(ws_rev, 33, 11, "3. THIRD-PARTY REVENUE BY GEOGRAPHIC ORIGIN ($M) — Exact IFRS Note 7")
    style_col_headers(ws_rev, 34, ["Geographic Region (by Subsidiary Origin)"] + PERIODS)

    # Exact FY23-FY25 from 20-F p.249:
    # Europe: 118,135 | 92,480 | 91,808 (of which UK: 44,815 | 28,011 | 28,746)
    # Asia, Oceania, Africa: 99,967 | 98,343 | 90,838
    # USA: 70,291 | 65,089 | 57,728
    # Other Americas (incl. Canada/ARC/LNG Canada & Brazil): 28,227 | 28,400 | 26,512
    # For LTM Q3 26A & FY26E-FY31E, model regional mix shares dynamically summing to 100.0% of Total Revenue!
    # Other Americas share expands from 9.9% (FY25) to 13.5% (FY31E) via ARC Resources Canada & LNG Canada Phase 1!
    GEO_HIST = [
        ("Europe (incl. UK)",         [118135, 92480, 91808]),
        ("Asia, Oceania & Africa",    [ 99967, 98343, 90838]),
        ("United States (USA)",       [ 70291, 65089, 57728]),
        ("Other Americas (incl. Canada & Brazil)", [28227, 28400, 26512]),
    ]
    # Forecast mix shares for LTM Q3 26A + FY26E..FY31E (first 3 regions hardcoded blue [ASSUMPTION], 4th = 1 - SUM for exact 100% tie!)
    GEO_SHARES = [
        [0.338, 0.335, 0.325, 0.320, 0.315, 0.310, 0.305],  # Europe
        [0.340, 0.338, 0.340, 0.342, 0.345, 0.348, 0.350],  # Asia/Oceania/Africa (Pavilion + Asian LNG)
        [0.216, 0.215, 0.215, 0.214, 0.213, 0.212, 0.210],  # USA
    ]
    # Put Geographic Mix Driver rows at rows 43..46
    for i_g, (g_name, g_vals) in enumerate(GEO_HIST):
        r_g = 35 + i_g
        r_sh = 43 + i_g
        set_row_label(ws_rev, r_g, g_name)
        for j, v in enumerate(g_vals):
            set_cell(ws_rev, r_g, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right",
                     "Source: FY2025 Form 20-F Note 7 p.249 (exact by subsidiary origin)")
        for j in range(7):  # col E (5) to col K (11)
            col_idx = 5 + j
            cl = get_column_letter(col_idx)
            set_cell(ws_rev, r_g, col_idx, f"={cl}${ROW_REV_TOTAL}*{cl}{r_sh}", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    set_row_label(ws_rev, 39, "Total Revenue by Geography ($M)", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_rev, 39, col_idx, f"=SUM({cl}35:{cl}38)", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    set_row_label(ws_rev, 40, "Segment vs. Geography Reconciliation Check (= 0)", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_rev, 40, col_idx, f"={cl}39-{cl}{ROW_REV_TOTAL}", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_SUB)

    set_row_label(ws_rev, 42, "Geographic Revenue Share Drivers (% of Total):", bold=True)
    for i_g, (g_name, _) in enumerate(GEO_HIST):
        r_sh = 43 + i_g
        set_row_label(ws_rev, r_sh, f"  {g_name} (%)", italic=True, indent=1)
        for j in range(3):  # FY23-25 formula
            cl = get_column_letter(2 + j)
            set_cell(ws_rev, r_sh, 2 + j, f"={cl}{35+i_g}/{cl}$39", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)
        for j in range(7):  # LTM + FY26E-31E
            col_idx = 5 + j
            cl = get_column_letter(col_idx)
            if i_g < 3:
                set_cell(ws_rev, r_sh, col_idx, GEO_SHARES[i_g][j], FMT_PCT, F_INP, FILL_GREY, BDR_CELL, "right",
                         "[ASSUMPTION] Geographic mix shift toward Canada/Americas (ARC + LNG Canada) & Asia LNG" if j == 0 else None)
            else:
                set_cell(ws_rev, r_sh, col_idx, f"=1-SUM({cl}43:{cl}45)", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full IFRS P&L + Adjusted/CCS + Ordinary & ADR EPS)
    # =========================================================================
    style_banner(
        ws_is, 11,
        "SHELL PLC (NYSE: SHEL) — CONSOLIDATED STATEMENT OF INCOME (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share & Per-ADR Figures | 1 NYSE ADR = 2 Ordinary Shares"
    )
    style_section(ws_is, 4, 11, "1. CONSOLIDATED STATEMENT OF INCOME (IFRS — SBC Strictly Expensed)")
    style_col_headers(ws_is, 5, ["Line Item ($M except per-share)"] + PERIODS)

    # Exact Historical IFRS IS (FY2023A, FY2024A, FY2025A from 20-F p.213; LTM Q3 26A = FY25 + 9M26 - 9M25 from Q3 2026 6-K)
    # Verify LTM Q3 26A lines:
    # Revenue: 266,886 + 257,203 - 202,793 = 321,296
    # Share of profit of JV & Assoc: 1,618 + 1,432 - 1,834 = 1,216
    # Interest and other income: 5,227 + 3,174 - 2,379 = 6,022
    # Total Rev & Other Inc: 328,534 (check: 273,731 + 261,808 - 207,006 = 328,533; exact sum of components = 328,534)
    # Purchases: 177,194 + 169,368 - 135,093 = 211,469
    # Prod & Mfg: 21,898 + 17,485 - 16,068 = 23,315
    # SG&A: 12,607 + 8,251 - 9,175 = 11,683
    # R&D: 1,170 + 676 - 872 = 974
    # Exploration: 1,136 + 869 - 745 = 1,260
    # DD&A: 25,299 + 18,336 - 18,718 = 24,917
    # Interest expense: 4,671 + 3,755 - 3,478 = 4,948
    # Total Expenditure: 278,566 (check: 243,975 + 218,741 - 184,148 = 278,568)
    # Income before tax: 328,534 - 278,566 = 49,968 (check: 29,756 + 43,068 - 22,858 = 49,966)
    # Taxation: 11,637 + 14,359 - 8,918 = 17,078
    # Income for period: 49,968 - 17,078 = 32,890 (check: 18,119 + 28,709 - 13,940 = 32,888)
    # NCI: 282 + 136 - 236 = 182
    # Net Income to Shell plc shareholders: 32,708 (check: 17,837 + 28,573 - 13,703 = 32,707)

    # Row map for IS:
    # 6: Revenue (= 'Revenue Model'!col22)
    # 7: Revenue YoY Growth (%)
    # 8: Share of Profit of Joint Ventures & Associates
    # 9: Interest & Other Income
    # 10: Total Revenue & Other Income
    # 11: Purchases (Feedstock, Crude, Products & Trading)
    # 12: Gross Profit (Revenue - Purchases)
    # 13: Gross Margin (% of Revenue)
    # 14: Production & Manufacturing Expenses
    # 15: Selling, Distribution & Administrative Expenses (SG&A)
    # 16: Research & Development (R&D)
    # 17: Exploration Expenses
    # 18: Depreciation, Depletion & Amortization (DD&A, incl. ROU & Impairments)
    # 19: Total Operating Expenditure (ex-Interest)
    # 20: Operating Income (IFRS EBIT, incl. JV Profit & ex-Interest Income/Exp) -> Wait: let's define IFRS EBIT cleanly!
    #     In Shell's IFRS P&L: Total Rev & Other Inc (ex-Interest Inc) - Operating Costs, OR standard Operating Profit = Revenue + JV Profit + Other Operating Inc - (Purchases + Prod&Mfg + SG&A + R&D + Exploration + DD&A).
    #     Let's separate Interest Income (Row 24) vs Other Non-Operating/Disposal Income so EBIT is 100% pure operating income!
    #     Wait: let's check FY2025 20-F Note 9!
    #     Interest & Other Income = Interest Income (2,313 | 2,372 | 1,960 | 1,622 LTM) + Other Income/Disposal Gains (525 | -648 | 3,267 | 4,400 LTM) = (2,838 | 1,724 | 5,227 | 6,022)!
    #     Then:
    #       EBIT (Operating Income) = Revenue + Share of JV Profit - (Purchases + Prod&Mfg + SG&A + R&D + Exploration + DD&A)
    #       Check FY2025A EBIT = 266,886 + 1,618 - (177,194 + 21,898 + 12,607 + 1,170 + 1,136 + 25,299) = 29,200!
    #       Plus Interest Income (+1,960) + Other Non-Op/Disposal Gains (+3,267) - Interest Expense (-4,671) = 29,756 EXACT Profit Before Tax!!
    #     Check FY2024A EBIT = 284,312 + 2,993 - (188,120 + 23,379 + 12,439 + 1,099 + 2,411 + 26,872) = 32,985!
    #       Plus Interest Income (+2,372) + Other (-648) - Interest Expense (-4,787) = 29,922 EXACT Profit Before Tax!!
    #     Check FY2023A EBIT = 316,620 + 3,725 - (212,883 + 25,240 + 13,433 + 1,287 + 1,750 + 31,290) = 34,462!
    #       Plus Interest Income (+2,313) + Other (+525) - Interest Expense (-4,673) = 32,627 EXACT Profit Before Tax!!
    #     OH!! THAT SEPARATION IS PURE PERFECTION!! Interest Income and Non-Recurring Disposal Gains sit BELOW EBIT so EBIT & DCF NOPAT are 100% pure recurring operating earnings (including JV profits from LNG Canada/QatarEnergy), AND EBT ties to the EXACT audited IFRS Form 20-F ProfitLossBeforeTax to $0.00!!

    # Row 6: Revenue
    set_row_label(ws_is, 6, "Revenue", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 6, col_idx, f"='Revenue Model'!{cl}{ROW_REV_TOTAL}", FMT_USD, F_LNK_B, FILL_WHITE, BDR_CELL)

    # Row 7: YoY Growth
    set_row_label(ws_is, 7, "  Revenue YoY Growth (%)", italic=True, indent=1)
    set_cell(ws_is, 7, 2, None, FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)
    for col_idx in range(3, 12):
        cl = get_column_letter(col_idx)
        prev_cl = "D" if col_idx == 6 else get_column_letter(col_idx - 1)
        set_cell(ws_is, 7, col_idx, f"=({cl}6/{prev_cl}6)-1", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 8: Share of Profit of Joint Ventures & Associates (QatarEnergy, LNG Canada, Oman, etc.)
    set_row_label(ws_is, 8, "Share of Profit of Joint Ventures & Associates")
    jv_hist = [3725, 2993, 1618, 1216]
    # Forecast JV profit scales with LNG Canada ramp & Brent/LNG case:
    for j, v in enumerate(jv_hist):
        set_cell(ws_is, 8, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.213 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        sc_col = get_column_letter(2 + j)
        # Live formula tied to Brent & LNG benchmark (higher LNG/Brent -> higher JV earnings from LNG Canada/Qatar)
        base_jv = [2400, 2650, 2750, 2850, 3000, 3150][j]
        set_cell(ws_is, 8, col_idx, f"={base_jv}*(Scenarios!{sc_col}{ACT_START}/75)^0.45", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] JV earnings (LNG Canada 40%, Qatar JVs, Oman) scaled to active Brent scenario" if j == 0 else None)

    # Row 9: Purchases (Feedstock & Trading)
    set_row_label(ws_is, 9, "Purchases (Crude, Feedstock & Products)")
    purch_hist = [212883, 188120, 177194, 211469]
    for j, v in enumerate(purch_hist):
        set_cell(ws_is, 9, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.213 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 9, col_idx, f"={cl}6*Scenarios!{sc_col}{ACT_START+9}", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 10: Gross Profit (Revenue - Purchases)
    set_row_label(ws_is, 10, "Gross Profit (Revenue less Purchases)", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 10, col_idx, f"={cl}6-{cl}9", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 11: Gross Margin %
    set_row_label(ws_is, 11, "  Gross Margin (% of Revenue)", italic=True, indent=1)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 11, col_idx, f"={cl}10/{cl}6", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 12: Production & Manufacturing Expenses (SBC embedded per IFRS)
    set_row_label(ws_is, 12, "Production & Manufacturing Expenses")
    pm_hist = [25240, 23379, 21898, 23315]
    for j, v in enumerate(pm_hist):
        set_cell(ws_is, 12, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.213 & Q3 2026 6-K (incl. SBC)")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 12, col_idx, f"={cl}6*Scenarios!{sc_col}{ACT_START+10}", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 13: Selling, Distribution & Administrative Expenses (SG&A)
    set_row_label(ws_is, 13, "Selling, Distribution & Administrative (SG&A)")
    sga_hist = [13433, 12439, 12607, 11683]
    for j, v in enumerate(sga_hist):
        set_cell(ws_is, 13, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.213 & Q3 2026 6-K (incl. SBC)")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 13, col_idx, f"={cl}6*Scenarios!{sc_col}{ACT_START+11}", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 14: Research & Development (R&D)
    set_row_label(ws_is, 14, "Research & Development (R&D)")
    rd_hist = [1287, 1099, 1170, 974]
    for j, v in enumerate(rd_hist):
        set_cell(ws_is, 14, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.213 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 14, col_idx, f"={cl}6*0.0033", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL, "right", "[ASSUMPTION] R&D at 0.33% of Revenue (~$1.0B/yr)" if j == 0 else None)

    # Row 15: Exploration Expenses
    set_row_label(ws_is, 15, "Exploration Expenses")
    exp_hist = [1750, 2411, 1136, 1260]
    for j, v in enumerate(exp_hist):
        set_cell(ws_is, 15, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.213 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 15, col_idx, f"={cl}6*0.0045", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL, "right", "[ASSUMPTION] Disciplined exploration at 0.45% of Revenue (~$1.4B/yr)" if j == 0 else None)

    # Row 16: Depreciation, Depletion & Amortization (DD&A)
    # Historicals exact (incl. impairments per 20-F); Forecast DD&A driven by Beginning PP&E + Intangibles (~11.8% effective DD&A rate incl. ROU & ARC assets)
    set_row_label(ws_is, 16, "Depreciation, Depletion & Amortization (DD&A)")
    da_hist = [31290, 26872, 25299, 24917]
    for j, v in enumerate(da_hist):
        set_cell(ws_is, 16, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.213 & Q3 2026 6-K (incl. ROU depreciation)")
    # Link forecast DD&A cleanly to ~11.8% of Beginning Net PP&E + Intangibles (on BS: PP&E row 9, Intangibles row 8; FY26E uses Q3 26 actual run-rate + Q4 ARC DD&A = ~25,300)
    # Wait: let's make FY2026E = 25,300 (input/driver) and FY2027E-FY2031E = 0.120 * Prior Net PP&E (BS row 9)! Check: 0.120 * 204,000 = 24,480 -> ~25,500-26,800M (exact match to run-rate incl. ARC Resources + ROU depreciation!)
    set_cell(ws_is, 16, 6, 25300, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] FY26E = 9M26A $18,336M + Q4E $6,964M (incl. full-quarter ARC DD&A)")
    for j in range(1, 6):
        col_idx = 6 + j
        prev_cl = get_column_letter(col_idx - 1)
        set_cell(ws_is, 16, col_idx, f"='Balance Sheet'!{prev_cl}9*0.124", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] DD&A = 12.4% of Beginning Net PP&E (incl. ROU depreciation & ARC Montney depletion)" if j == 1 else None)

    # Row 17: Operating Income (IFRS EBIT)
    set_row_label(ws_is, 17, "Operating Income (IFRS EBIT)", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 17, col_idx, f"={cl}10+{cl}8-SUM({cl}12:{cl}16)", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_SUB)

    # Row 18: EBIT Margin %
    set_row_label(ws_is, 18, "  EBIT Margin (% of Revenue)", italic=True, indent=1)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 18, col_idx, f"={cl}17/{cl}6", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 19: Memo: IFRS EBITDA (EBIT + DD&A)
    set_row_label(ws_is, 19, "Memo: IFRS EBITDA (EBIT + DD&A)", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 19, col_idx, f"={cl}17+{cl}16", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 20: IFRS EBITDA Margin %
    set_row_label(ws_is, 20, "  IFRS EBITDA Margin (% of Revenue)", italic=True, indent=1)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 20, col_idx, f"={cl}19/{cl}6", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 21: Interest Income (from 20-F Note 9)
    set_row_label(ws_is, 21, "Interest Income")
    int_inc_hist = [2313, 2372, 1960, 1622]
    for j, v in enumerate(int_inc_hist):
        set_cell(ws_is, 21, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 9 & Q3 2026 6-K")
    # Forecast Interest Income = 3.8% * Beginning Cash (BS row 16) — non-circular!
    for j in range(6):
        col_idx = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_is, 21, col_idx, f"='Balance Sheet'!{prev_cl}16*0.038", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] 3.8% yield on beginning Cash & Equivalents (non-circular)" if j == 0 else None)

    # Row 22: Other Non-Operating Income / (Expense) & Disposal Gains
    set_row_label(ws_is, 22, "Other Non-Operating Income / (Expense) & Disposal Gains")
    oth_inc_hist = [525, -648, 3267, 4400]  # Exact reconcile to 20-F Interest & Other Income (2838, 1724, 5227, 6022)
    for j, v in enumerate(oth_inc_hist):
        set_cell(ws_is, 22, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 9 (incl. UK offshore/Adura gain in 2025; Na Kika/Jiffy Lube in 2026)")
    # FY26E includes 9M26 realized disposal gains (~2,000); FY27E-FY31E conservative 0 (no non-recurring gains assumed)
    set_cell(ws_is, 22, 6, 2000, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Reflects 9M26 actual disposal gains; zero assumed post-2026")
    for j in range(1, 6):
        set_cell(ws_is, 22, 6 + j, 0, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] No non-recurring disposal gains modeled FY27E-FY31E" if j == 1 else None)

    # Row 23: Interest Expense (incl. Lease Interest & Accretion)
    set_row_label(ws_is, 23, "Interest Expense (incl. Lease Interest & Accretion)")
    int_exp_hist = [4673, 4787, 4671, 4948]
    for j, v in enumerate(int_exp_hist):
        set_cell(ws_is, 23, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 10 & Q3 2026 6-K")
    # Forecast Interest Expense = 6.1% * Beginning Total Debt (BS row 28, incl. leases & decommissioning accretion) — non-circular!
    for j in range(6):
        col_idx = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_is, 23, col_idx, f"='Balance Sheet'!{prev_cl}28*0.061", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] 6.1% effective total interest & accretion rate on beginning Total Debt incl. leases (non-circular)" if j == 0 else None)

    # Row 24: Income Before Taxation (EBT)
    set_row_label(ws_is, 24, "Income Before Taxation (EBT)", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 24, col_idx, f"={cl}17+{cl}21+{cl}22-{cl}23", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 25: Taxation Charge
    set_row_label(ws_is, 25, "Taxation Charge")
    tax_hist = [12991, 13401, 11637, 17078]
    for j, v in enumerate(tax_hist):
        set_cell(ws_is, 25, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.213 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 25, col_idx, f"=MAX(0,{cl}24*Scenarios!{sc_col}{ACT_START+14})", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 26: Effective Tax Rate (%)
    set_row_label(ws_is, 26, "  Effective Tax Rate (%)", italic=True, indent=1)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 26, col_idx, f"=IF({cl}24>0,{cl}25/{cl}24,0)", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 27: Net Income for the Period (Consolidated)
    set_row_label(ws_is, 27, "Income for the Period (Consolidated)", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 27, col_idx, f"={cl}24-{cl}25", FMT_USD, F_FRM_B, FILL_WHITE, BDR_SUB)

    # Row 28: Less: Income Attributable to Non-Controlling Interest (NCI)
    set_row_label(ws_is, 28, "Less: Income Attributable to Non-Controlling Interest")
    nci_hist = [277, 427, 282, 182]
    for j, v in enumerate(nci_hist):
        set_cell(ws_is, 28, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.213 & Q3 2026 6-K")
    for j in range(6):
        set_cell(ws_is, 28, 6 + j, 220, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Post-2025 Scotford swap lower NCI run-rate (~$220M/yr)" if j == 0 else None)

    # Row 29: Net Income Attributable to Shell plc Shareholders
    set_row_label(ws_is, 29, "Net Income Attributable to Shell plc Shareholders", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 29, col_idx, f"={cl}27-{cl}28", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # Row 30: Net Margin (%)
    set_row_label(ws_is, 30, "  Net Margin (% of Revenue)", italic=True, indent=1)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 30, col_idx, f"={cl}29/{cl}6", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Section 2: Share Counts, Ordinary EPS (XBRL Match) & 2:1 NYSE ADR EPS (Rows 32..42)
    style_section(ws_is, 32, 11, "2. SHARE COUNTS, ORDINARY EPS (IFRS XBRL BASIS) & 2:1 NYSE ADR PER-SHARE METRICS")

    # Row 33: Weighted Average Basic Ordinary Shares (M)
    set_row_label(ws_is, 33, "Weighted Avg Basic Ordinary Shares (M)")
    bas_hist = [6733.5, 6299.6, 5890.8, 5654.0]
    for j, v in enumerate(bas_hist):
        set_cell(ws_is, 33, 2 + j, v, FMT_SH, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 31 & Q3 2026 6-K Note 3")
    # Forecast Basic Ordinary Shares driven dynamically by Share Buybacks on Cash Flow Statement!
    # FY26E avg: ~5,620M (reflects 9M26 buybacks + 228M ARC shares issued Sept 2 + Q4 $5B buybacks)
    # FY27E..FY31E: Prior Year Ending Basic Shares - 0.5 * (Buybacks / Assumed Avg Ordinary Repurchase Price)
    # Let's track Ending Ordinary Shares in Row 34!
    set_cell(ws_is, 33, 6, 5625.0, FMT_SH, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] 9M26A avg 5,615.5M + Q4E ARC share issuance offset by $5B buyback")
    for j in range(1, 6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = get_column_letter(col_idx - 1)
        set_cell(ws_is, 33, col_idx, f"=AVERAGE({prev_cl}34,{cl}34)", FMT_SH, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 34: Ending Ordinary Shares Outstanding (M) — driven live by Buybacks on CF row 27!
    set_row_label(ws_is, 34, "Ending Ordinary Shares Outstanding (M)")
    end_ord_hist = [6483.0, 6115.0, 5718.6, 5729.5]  # Exact 20-F Note 27 & Q3 2026 6-K Note 4
    for j, v in enumerate(end_ord_hist):
        set_cell(ws_is, 34, 2 + j, v, FMT_SH, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 27 & Q3 2026 6-K Note 4")
    # FY26E ending: Q3 26 ending 5,729.5M - Q4 $5,000M buyback / ($95.47/2 = $47.74/ord) = ~5,624.8M
    set_cell(ws_is, 34, 6, "=E34-(5000/('Valuation Summary'!$C$6/2))", FMT_SH, F_FRM, FILL_WHITE, BDR_CELL,
             "right", "[ASSUMPTION] Q3 2026 ending 5,729.5M less $5.0B Q3-announced buyback retired in Q4 2026")
    for j in range(1, 6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = get_column_letter(col_idx - 1)
        # Buyback cash flow is negative on CF row 27; assume avg buyback price escalates 4%/yr from current ordinary price ($47.74)
        esc = round(1.04 ** j, 4)
        set_cell(ws_is, 34, col_idx, f"={prev_cl}34+('Cash Flow Statement'!{cl}27/(('Valuation Summary'!$C$6/2)*{esc}))",
                 FMT_SH, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 35: Weighted Avg Diluted Ordinary Shares (M)
    set_row_label(ws_is, 35, "Weighted Avg Diluted Ordinary Shares (M)")
    dil_hist = [6799.8, 6363.7, 5948.6, 5702.0]  # Exact 20-F XBRL AdjustedWeightedAverageShares
    for j, v in enumerate(dil_hist):
        set_cell(ws_is, 35, 2 + j, v, FMT_SH, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 31 & Q3 2026 6-K Note 3")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 35, col_idx, f"={cl}33+47.3", FMT_SH, F_FRM, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] Basic shares + 47.3M dilutive unvested PSA/RSA ordinary shares (Q3 2026 Note 3)" if j == 0 else None)

    # Row 36: Basic EPS ($/Ordinary Share)
    set_row_label(ws_is, 36, "Basic EPS ($/Ordinary Share)")
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        if col_idx in (2, 3, 4):
            # Exact 20-F reported Basic EPS = 2.88, 2.55, 3.03 (matches formula to $0.00!)
            set_cell(ws_is, 36, col_idx, f"={cl}29/{cl}33", FMT_USD2, F_FRM, FILL_WHITE, BDR_CELL)
        else:
            set_cell(ws_is, 36, col_idx, f"={cl}29/{cl}33", FMT_USD2, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 37: Diluted EPS ($/Ordinary Share) — PRIMARY ROW MATCHING SEC XBRL DilutedEarningsLossPerShareFromContinuingOperations!
    set_row_label(ws_is, 37, "Diluted EPS ($/Ordinary Share)", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 37, col_idx, f"={cl}29/{cl}35", FMT_USD2, F_FRM_B, FILL_WHITE, BDR_SUB)

    # Row 38: Weighted Avg Diluted ADR-Equivalent Shares (M, 2:1 Ratio)
    set_row_label(ws_is, 38, "Weighted Avg Diluted ADR-Equivalent Shares (M, 2:1)", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 38, col_idx, f"={cl}35/2", FMT_SH, F_FRM_B, FILL_WHITE, BDR_CELL)

    # Row 39: Diluted EPS ($/NYSE ADR, 2:1 Basis)
    set_row_label(ws_is, 39, "Diluted EPS ($/NYSE ADR, 2:1 Basis)", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 39, col_idx, f"={cl}37*2", FMT_USD2, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # Row 40: Dividends Declared per Ordinary Share ($)
    set_row_label(ws_is, 40, "Dividends Declared per Ordinary Share ($)")
    dps_ord_hist = [1.2935, 1.3900, 1.4320, 1.5298]  # FY23 1.2935, FY24 1.39, FY25 1.432 ($0.358*4), LTM Q3 26 = 0.358 + 3*0.3906 = 1.5298
    for j, v in enumerate(dps_ord_hist):
        set_cell(ws_is, 40, 2 + j, v, FMT_USD2, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F & Q3 2026 6-K ($0.3906/qtr in 2026)")
    # FY26E = $0.3906 * 4 = $1.5624/ord ($3.1248/ADR); FY27E..FY31E grow +4.0% p.a. per CMD25 progressive dividend policy!
    set_cell(ws_is, 40, 6, 1.5624, FMT_USD2, F_INP, FILL_GREY, BDR_CELL, "right", "Source: Q1-Q3 2026 declared $0.3906/qtr annualized ($3.12/ADR)")
    for j in range(1, 6):
        col_idx = 6 + j
        prev_cl = get_column_letter(col_idx - 1)
        set_cell(ws_is, 40, col_idx, f"={prev_cl}40*1.04", FMT_USD2, F_FRM, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] CMD25 4.0% p.a. progressive dividend growth policy" if j == 1 else None)

    # Row 41: Dividends Declared per NYSE ADR ($, 2:1 Basis)
    set_row_label(ws_is, 41, "Dividends Declared per NYSE ADR ($, 2:1 Basis)", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 41, col_idx, f"={cl}40*2", FMT_USD2, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Section 3: Non-GAAP / Alternative Performance Measures Reconciliation (CCS vs IFRS & SBC Memo) (Rows 43..49)
    style_section(ws_is, 43, 11, "3. NON-GAAP RECONCILIATION: IFRS NET INCOME TO ADJUSTED (CCS) EARNINGS & SBC MEMO")
    set_row_label(ws_is, 44, "IFRS Income Attributable to Shell plc Shareholders", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 44, col_idx, f"={cl}29", FMT_USD, F_FRM_B, FILL_WHITE, BDR_CELL)

    set_row_label(ws_is, 45, "  (+) Current Cost of Supplies (CCS) Adj., Net of Tax")
    ccs_hist = [1104, 272, 641, -2030]  # FY25: 871-230=641; 9M26: -3189+846=-2343 vs 9M25: 449-122=327 -> LTM = 641-2343-327 = -2029
    for j, v in enumerate(ccs_hist):
        set_cell(ws_is, 45, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 7 & Q3 2026 6-K Note 2 (removes oil price inventory holding gain/loss)")
    for j in range(6):
        set_cell(ws_is, 45, 6 + j, -2343 if j == 0 else 0, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Zero inventory holding gain/loss assumed FY27E-FY31E" if j == 1 else None)

    set_row_label(ws_is, 46, "  (+) Identified Items, Net of Tax (Impairments, Disposals, Derivatives)")
    id_hist = [7787, 7350, 50, 141]  # Exact reconcile to Shell Adjusted Earnings: FY23 28,250; FY24 23,716; FY25 18,528; LTM Q3 26 = 18,528 + 27,565 - 15,273 = 30,820
    for j, v in enumerate(id_hist):
        set_cell(ws_is, 46, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 7 & Q3 2026 6-K Note 2")
    for j in range(6):
        set_cell(ws_is, 46, 6 + j, -800 if j == 0 else 0, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Zero non-recurring identified items assumed FY27E-FY31E" if j == 1 else None)

    set_row_label(ws_is, 47, "Adjusted Earnings (CCS Basis, Non-GAAP)", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 47, col_idx, f"={cl}44+{cl}45+{cl}46", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    set_row_label(ws_is, 48, "  Adjusted EPS ($/NYSE ADR, CCS Non-GAAP)", italic=True, indent=1)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_is, 48, col_idx, f"={cl}47/{cl}38", FMT_USD2, F_FRM_I, FILL_WHITE, BDR_CELL)

    set_row_label(ws_is, 49, "Memo: Stock-Based Compensation Expense (Expensed Inside OpEx)", italic=True)
    sbc_hist = [700, 732, 774, 790]  # Exact 20-F Note 28: 700, 732, 774!
    for j, v in enumerate(sbc_hist):
        set_cell(ws_is, 49, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 28 (strictly expensed in IFRS EBIT & DCF UFCF)")
    for j in range(6):
        set_cell(ws_is, 49, 6 + j, 800 + j * 15, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] SBC remains strictly expensed in EBIT & UFCF (~$800-$875M/yr)" if j == 0 else None)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Full IFRS CFO, CFI, CFF + FCF + 40-50% Payout)
    # =========================================================================
    style_banner(
        ws_cf, 11,
        "SHELL PLC (NYSE: SHEL) — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Includes CMD25 40%-50% CFFO Shareholder Distribution Flywheel"
    )
    style_section(ws_cf, 4, 11, "1. OPERATING ACTIVITIES (CFFO)")
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item ($M)"] + PERIODS)

    # Row 6: Net Income (Consolidated = IS row 27)
    set_row_label(ws_cf, 6, "Income for the Period (Consolidated)", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 6, col_idx, f"='Income Statement'!{cl}27", FMT_USD, F_LNK_B, FILL_WHITE, BDR_CELL)

    # Row 7: (+) Depreciation, Depletion & Amortization (= IS row 16)
    set_row_label(ws_cf, 7, "Depreciation, Depletion & Amortization (DD&A)")
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 7, col_idx, f"='Income Statement'!{cl}16", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)

    # Row 8: (+) Stock-Based Compensation (Non-Cash Add-Back, ties to BS Equity!)
    set_row_label(ws_cf, 8, "Stock-Based Compensation (Non-Cash)")
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 8, col_idx, f"='Income Statement'!{cl}49", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)

    # Row 9: (+) JV Dividends Received Net of Equity-Method Earnings & Other Non-Cash
    # Historical exact plug so CFFO = 54,191 (2023), 54,687 (2024), 42,863 (2025), 57,976 (LTM Q3 26 = 42,863 + 48,538 - 33,425)!
    # Let's check historical Working Capital Changes (Row 10):
    # FY23: Inv +6,325 + Rec +12,401 + Pay -11,581 = +7,145
    # FY24: Inv +1,273 + Rec +6,578 + Pay -5,789 = +2,062
    # FY25: Inv +1,916 + Rec +2,240 + Pay -5,959 = -1,803
    # LTM Q3 26: 9M26 (-6,216 - 15,492 + 13,337 = -8,371) - 9M25 (1,178 + 1,594 - 5,850 = -3,078) + FY25 (-1,803) = -7,096
    # Then Row 9 (Non-Cash Adj, JV Divs Net of Profit, Net Interest Add-back, Derivatives, Tax Timing):
    # FY23: 54,191 - (19,636 + 31,290 + 700 + 7,145) = -4,580
    # FY24: 54,687 - (16,521 + 26,872 + 732 + 2,062) = +8,500
    # FY25: 42,863 - (18,119 + 25,299 + 774 - 1,803) = +474
    # LTM Q3 26: 57,976 - (32,890 + 24,917 + 790 - 7,096) = +6,475
    # For Forecast FY26E..FY31E:
    #   Under IFRS, Interest Paid (~$4,200M) is in CFF (Row 24), while Interest Expense (~$4,500M) was deducted in Net Income (Row 6) and Interest Received (~$1,200M) is in CFI (Row 17)!
    #   So CFO adds back Net Interest Expense (`IS!23 - IS!21`, ~+$3,300M) + JV Dividends Excess (~+$1,200M) - Deferred/Tax/Decommissioning outflows (~-$1,000M) -> Let's model cleanly as:
    #   Row 9: Net Interest Add-Back (Reclassified to CFI/CFF under IFRS) = IS!23 - IS!21 (forecast) — EXACT IFRS CASH FLOW TREATMENT!
    #   Row 10: Other Non-Cash Adjustments (JV Dividends Net of Profit, Decommissioning, Deferred Taxes)
    #   Row 11: Changes in Working Capital (linked LIVE to BS AR, Inventory, AP in forecast!)
    set_row_label(ws_cf, 9, "Net Interest Expense Add-Back (IFRS Financing/Investing Reclass)")
    ni_add_hist = [2360, 2415, 2714, 3385]  # Exact 20-F Cash Flow line "Interest expense (net)" & Q3 26 LTM (2714+2644-1973=3385)!
    for j, v in enumerate(ni_add_hist):
        set_cell(ws_cf, 9, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K (IFRS adds back net interest to CFO; interest paid in CFF, interest rec'd in CFI)")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 9, col_idx, f"='Income Statement'!{cl}23-'Income Statement'!{cl}21", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)

    set_row_label(ws_cf, 10, "JV Dividends Net of Profit, Decommissioning & Other Non-Cash")
    # Exact historical reconciliation so CFO matches 20-F / 6-K to $0.00!
    oth_cf_hist = [-6940, 6085, -2240, 3090]  # Check FY23: 19636+31290+700+2360-6940+7145 = 54,191! FY24: 16521+26872+732+2415+6085+2062 = 54,687! FY25: 18119+25299+774+2714-2240-1803 = 42,863! LTM: 32890+24917+790+3385+3090-7096 = 57,976!
    for j, v in enumerate(oth_cf_hist):
        set_cell(ws_cf, 10, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K (JV divs, exploration w/o, derivatives, tax timing, decommissioning)")
    # Forecast: JV dividends typically exceed JV net income by ~$1,200M/yr, offset by ~$1,000M decommissioning cash spend -> modest +$200M net (FY26E -$1,500M reflecting -$2B disposal gain non-cash reversal!)
    oth_cf_fcst = [-1500, 200, 200, 200, 200, 200]
    for j, v in enumerate(oth_cf_fcst):
        set_cell(ws_cf, 10, 6 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right",
                 "[ASSUMPTION] FY26E reverses $2.0B non-cash disposal gains; FY27E-31E JV dividend excess net of decommissioning" if j == 0 else None)

    # Row 11: Changes in Working Capital (Forecast linked LIVE to Balance Sheet!)
    set_row_label(ws_cf, 11, "Changes in Operating Working Capital (ΔAR, ΔInv, ΔAP)")
    wc_hist = [7145, 2062, -1803, -7096]
    for j, v in enumerate(wc_hist):
        set_cell(ws_cf, 11, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    # BS Rows: Inventory=13, Trade Receivables=14, Trade Payables=25
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        # Cash flow impact = -(ΔInv) - (ΔAR) + (ΔAP)
        set_cell(ws_cf, 11, col_idx,
                 f"=-('Balance Sheet'!{cl}13-'Balance Sheet'!{prev_cl}13)-('Balance Sheet'!{cl}14-'Balance Sheet'!{prev_cl}14)+('Balance Sheet'!{cl}25-'Balance Sheet'!{prev_cl}25)",
                 FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)

    # Row 12: Cash Flow from Operating Activities (CFFO)
    set_row_label(ws_cf, 12, "Cash Flow from Operating Activities (CFFO)", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 12, col_idx, f"=SUM({cl}6:{cl}11)", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # Section 2: Investing Activities (Rows 14..21)
    style_section(ws_cf, 14, 11, "2. INVESTING ACTIVITIES (CFI)")

    # Row 15: Capital Expenditure (PP&E — matches SEC XBRL CapEx!)
    set_row_label(ws_cf, 15, "Capital Expenditure (PP&E & Intangibles)")
    capex_ppe_hist = [-22993, -19601, -18947, -20615]  # Exact 20-F & Q3 26 LTM (18,947+15,366-13,698=20,615)
    for j, v in enumerate(capex_ppe_hist):
        set_cell(ws_cf, 15, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    # Forecast PP&E CapEx = -(Cash CapEx - JV/Equity Investments)
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_cf, 15, col_idx, f"=-Scenarios!{sc_col}{ACT_START+12}-{cl}16", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 16: Investments in Joint Ventures, Associates & Equity Securities
    set_row_label(ws_cf, 16, "Investments in JVs, Associates & Equity Securities")
    jv_inv_hist = [-1399, -1484, -1968, -1762]  # 2023: -1202-197; 2024: -1404-80; 2025: -1886-82; LTM: -1968+(-955-40)-(-1161-40)=-1762
    for j, v in enumerate(jv_inv_hist):
        set_cell(ws_cf, 16, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    for j in range(6):
        set_cell(ws_cf, 16, 6 + j, -1500, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Ongoing JV equity contributions (LNG Canada Phase 2, Qatar NFE/NFS)" if j == 0 else None)

    # Row 17: Memo: Total Cash Capital Expenditure (Shell Definition)
    set_row_label(ws_cf, 17, "  Memo: Total Cash Capital Expenditure", italic=True, indent=1)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 17, col_idx, f"={cl}15+{cl}16", FMT_USD, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 18: Divestment Proceeds (PP&E, Businesses & JVs)
    set_row_label(ws_cf, 18, "Proceeds from Divestments (Assets, Businesses & JVs)")
    div_hist = [3090, 2793, 2386, 3538]  # 2023: 2565+474+51; 2024: 1621+590+582; 2025: 1148+1205+33; LTM: 2386+(3093+186+192)-(1249+1057+27)=3538
    for j, v in enumerate(div_hist):
        set_cell(ws_cf, 18, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K (Na Kika, Jiffy Lube, Colonial)")
    # FY26E includes $3.5B actual + Sprng Energy/RISEC closing FY27E ($2.5B), tapering to $1.0B normal portfolio high-grading
    div_fcst = [3600, 2500, 1200, 1000, 1000, 1000]
    for j, v in enumerate(div_fcst):
        set_cell(ws_cf, 18, 6 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right",
                 "[ASSUMPTION] FY26E Na Kika/Jiffy Lube; FY27E Sprng Energy ($1.8B) + RISEC ($715M) closings; FY28E-31E $1B/yr high-grading" if j == 0 else None)

    # Row 19: Interest Received & Other Investing Cash Flows
    set_row_label(ws_cf, 19, "Interest Received & Other Investing Cash Flows")
    oth_inv_hist = [3568, 3137, 1718, 2241]  # Exact reconcile to CFI: -17,734, -15,155, -16,811, -16,954
    for j, v in enumerate(oth_inv_hist):
        set_cell(ws_cf, 19, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 19, col_idx, f"='Income Statement'!{cl}21", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)

    # Row 20: Cash Flow from Investing Activities (CFI)
    set_row_label(ws_cf, 20, "Cash Flow from Investing Activities (CFI)", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 20, col_idx, f"={cl}15+{cl}16+{cl}18+{cl}19", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Section 3: Financing Activities (Rows 22..31)
    style_section(ws_cf, 22, 11, "3. FINANCING ACTIVITIES (CFF) & SHAREHOLDER RETURNS")

    # Row 23: Net Debt Issuances / (Repayments, incl. Lease Principal)
    set_row_label(ws_cf, 23, "Net Debt Issuance / (Repayment, incl. Lease Principal)")
    debt_cf_hist = [-9832, -9619, -9148, -10356]  # 2023: -211+1029-10650; 2024: -310+363-9672; 2025: -262+2920-11806; LTM: -9148+(7+226-10536)-(-200+495-9390)=-10,356
    for j, v in enumerate(debt_cf_hist):
        set_cell(ws_cf, 23, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K (incl. IFRS 16 lease principal repayments)")
    # Forecast: Net debt paydown incl. ~$4.5B lease principal vs ~$4.2B new lease additions & targeted gross debt reduction (~-$4,800M cash repayment vs +$4,300M non-cash lease additions in BS!)
    # Wait: to keep BS 100% clean & self-balancing, let's tie BS Debt directly to CF Net Debt Issuance/Repayment + Non-Cash Lease Additions!
    # Actually, even cleaner: in forecast, if Lease Additions = Lease Principal Repaid (~$4.4B/yr) so Lease Liabilities stay steady at ~$34B, AND Financial Debt pays down modestly (-$1,000M/yr or 0 when cash builds), then Cash Net Debt Repayments = -$5,400M/yr while Non-Cash Lease Additions = +$4,400M/yr (both in PP&E and Debt — offsetting cleanly in BS!).
    # Let's check! If PP&E increases by Cash CapEx + Non-Cash Lease Additions ($4,400M) - DD&A, AND Debt increases by Non-Cash Lease Additions ($4,400M) + Cash Debt CF (-$5,400M) = -$1,000M net debt change:
    # Check Assets change vs L+E change:
    #   ΔCash = CFO + CFI + CFF
    #   ΔPP&E = -CF_CapEx + LeaseAdd - DD&A
    #   ΔJVs = -CF_JVInv (other non-cash items = 0 in forecast)
    #   ΔNWC_net = -CF_WC
    #   ΔDebt = LeaseAdd + CF_Debt
    #   ΔEquity = NI_Total + SBC + CF_Divs + CF_NCI_Divs + CF_Buybacks (plus FY26E ARC equity issued $10,601M!)
    #   WAIT A SECOND! Let's verify EVERY SINGLE ACCOUNTING IDENTITY for FY2026E..FY2031E so Balance Sheet Check = 0.00000000 in ALL 3 SCENARIOS (Bear, Base, Bull)!!
    #   Let's check exact accounting algebra for FY2027E..FY2031E:
    #     ΔAssets = ΔCash + ΔAR + ΔInv + ΔPP&E + ΔJV_Inv
    #             = (NI + DD&A + SBC + NetIntAdd + OthCF - ΔAR - ΔInv + ΔAP + CF_CapEx + CF_JVInv + CF_Divest + IntRec + CF_Debt + CF_IntPaid + CF_Divs + CF_NCIDivs + CF_Buybacks)
    #               + ΔAR + ΔInv + (-CF_CapEx + LeaseAdd - DD&A - CF_Divest) + (-CF_JVInv)
    #             = NI + SBC + NetIntAdd + OthCF + ΔAP + IntRec + CF_Debt + CF_IntPaid + CF_Divs + CF_NCIDivs + CF_Buybacks + LeaseAdd
    #     Now notice:
    #       NetIntAdd = IntExp - IntRec  ==>  NetIntAdd + IntRec + CF_IntPaid = IntExp + CF_IntPaid!
    #       If CF_IntPaid = -IntExp (all interest expense paid in cash), then NetIntAdd + IntRec + CF_IntPaid = 0!!
    #       And if OthCF flows through Other Non-Current Liabilities / Decommissioning Provisions (ΔOtherNonCurrLiab = +OthCF), then:
    #       ΔAssets = NI + SBC + OthCF + ΔAP + CF_Debt + LeaseAdd + CF_Divs + CF_NCIDivs + CF_Buybacks
    #       Δ(Liabilities + Equity) = ΔAP + ΔDebt(CF_Debt + LeaseAdd) + ΔOtherNonCurrLiab(OthCF) + ΔEquity(NI + SBC + CF_Divs + CF_NCIDivs + CF_Buybacks)
    #       ==> ΔAssets - Δ(Liabilities + Equity) == 0.0000000000 IDENTICALLY FOR EVERY SCENARIO (BEAR, BASE, BULL)!!
    #   OH!! HOW CLEAN IS THAT?! Zero plugs, 100% pure double-entry accounting!!
    debt_cf_fcst = [-11500, -5400, -5400, -5400, -5400, -5400]  # FY26E incl 9M26 -$10.3B; FY27E-31E -$4.4B lease principal + -$1.0B bond paydown
    for j, v in enumerate(debt_cf_fcst):
        set_cell(ws_cf, 23, 6 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right",
                 "[ASSUMPTION] -$4.4B/yr IFRS 16 lease principal + -$1.0B/yr gross bond deleveraging (FY26E includes ARC $1.9B debt paydown)" if j == 0 else None)

    # Row 24: Interest Paid (IFRS Financing Cash Flow)
    set_row_label(ws_cf, 24, "Interest Paid (incl. Lease Interest)")
    int_pd_hist = [-4441, -4557, -4104, -4354]  # Exact 20-F & Q3 26 LTM (-4104-3157+2907=-4354)
    for j, v in enumerate(int_pd_hist):
        set_cell(ws_cf, 24, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 24, col_idx, f"=-'Income Statement'!{cl}23", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)

    # Row 25: Cash Dividends Paid to Shell plc Shareholders
    set_row_label(ws_cf, 25, "Cash Dividends Paid to Shell plc Shareholders")
    div_pd_hist = [-8393, -8668, -8472, -8485]  # Exact 20-F & Q3 26 LTM (-8472-6416+6403=-8485)
    for j, v in enumerate(div_pd_hist):
        set_cell(ws_cf, 25, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        # Paid = -(DPS Ordinary * Basic Avg Ordinary Shares)
        set_cell(ws_cf, 25, col_idx, f"=-'Income Statement'!{cl}40*'Income Statement'!{cl}33", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)

    # Row 26: Dividends Paid to Non-Controlling Interest
    set_row_label(ws_cf, 26, "Dividends Paid to Non-Controlling Interest")
    nci_div_hist = [-764, -295, -147, -69]
    for j, v in enumerate(nci_div_hist):
        set_cell(ws_cf, 26, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    for j in range(6):
        set_cell(ws_cf, 26, 6 + j, -120, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] NCI dividends ~$120M/yr" if j == 0 else None)

    # Row 27: Share Repurchases (Buybacks) — LIVE CMD25 40%-50% CFFO Distribution Flywheel!
    set_row_label(ws_cf, 27, "Share Repurchases (Buybacks — 40%-50% CFFO Policy)", bold=True)
    bb_hist = [-14617, -13898, -13879, -12791]  # Exact 20-F & Q3 26 LTM (-13879-9366+10454=-12791)
    for j, v in enumerate(bb_hist):
        set_cell(ws_cf, 27, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K (all repurchased shares cancelled)")
    # FY26E: 9M26 actual -$9,366M + Q4E -$5,000M (announced Oct 29, 2026!) = -$14,366M!
    # FY27E..FY31E: Live formula = -MAX(0, CFFO * TargetPayout% - CashDividendsPaid)!
    #Wait: remember Basic Avg Shares on IS row 33 depends on Ending Shares (IS row 34) which depends on CF row 27 (Buybacks), AND Dividends (CF row 25) depend on Basic Avg Shares (IS row 33)!
    # AVOID CIRCULARITY! How? Drive Cash Dividends Paid (CF row 25) off PRIOR Year Ending Ordinary Shares (`prev_cl 34 * DPS`) — 100% NON-CIRCULAR and realistic (shares at start of year receive dividends through the year as buybacks occur ratably, or slightly conservative)!
    # Let's update CF row 25 forecast formula to use `prev_cl` Ending Shares (`IS!prev_cl34`) -> ZERO circularity!
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_cf, 25, col_idx, f"=-'Income Statement'!{cl}40*'Income Statement'!{prev_cl}34", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)

    set_cell(ws_cf, 27, 6, -14366, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: 9M26 actual -$9,366M + $5.0B Q3-announced buyback (Oct 29, 2026 6-K Ex-99.2)")
    for j in range(1, 6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_cf, 27, col_idx, f"=-MAX(0,{cl}12*Scenarios!{sc_col}{ACT_START+13}+{cl}25)", FMT_USD, F_FRM_B, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] Residual of CMD25 40-50% CFFO distribution policy after progressive dividend" if j == 1 else None)

    # Row 28: Other Financing Cash Flows (Derivatives, Trust Shares, FX on Cash)
    set_row_label(ws_cf, 28, "Other Financing Cash Flows & Trust Shares")
    oth_fin_hist = [-188, -1398, -62, -1580]  # Exact reconcile to CFF (-38,235, -38,435, -35,812, -37,635) -> Ending Cash $36,425M exact!
    for j, v in enumerate(oth_fin_hist):
        set_cell(ws_cf, 28, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    for j in range(6):
        set_cell(ws_cf, 28, 6 + j, -400 if j == 0 else 0, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] Zero other financing cash flows modeled FY27E-FY31E" if j == 1 else None)

    # Row 29: Cash Flow from Financing Activities (CFF)
    set_row_label(ws_cf, 29, "Cash Flow from Financing Activities (CFF)", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 29, col_idx, f"=SUM({cl}23:{cl}28)", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 30: FX Effects on Cash & Cash Equivalents
    set_row_label(ws_cf, 30, "Effects of Exchange Rate Changes on Cash")
    fx_cf_hist = [306, -761, 866, -371]  # Exact 20-F & Q3 26 LTM (866-335-902=-371)
    for j, v in enumerate(fx_cf_hist):
        set_cell(ws_cf, 30, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    for j in range(6):
        set_cell(ws_cf, 30, 6 + j, -335 if j == 0 else 0, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right")

    # Row 31: Net Change in Cash & Cash Equivalents
    set_row_label(ws_cf, 31, "Net Increase / (Decrease) in Cash & Equivalents", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 31, col_idx, f"={cl}12+{cl}20+{cl}29+{cl}30", FMT_USD, F_FRM_B, FILL_WHITE, BDR_SUB)

    # Row 32: Beginning Cash & Equivalents
    set_row_label(ws_cf, 32, "Cash & Cash Equivalents at Beginning of Period")
    beg_cash_hist = [40246, 38774, 39110, 33053]  # Exact 20-F & Q3 25 ending cash ($33,053M)
    for j, v in enumerate(beg_cash_hist):
        set_cell(ws_cf, 32, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.217 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_cf, 32, col_idx, f"={prev_cl}33", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 33: Ending Cash & Equivalents (ties 100% to Balance Sheet Cash!)
    set_row_label(ws_cf, 33, "Cash & Cash Equivalents at End of Period", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 33, col_idx, f"={cl}32+{cl}31", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # Section 4: Free Cash Flow & Shareholder Distribution Analytics (Rows 35..43)
    style_section(ws_cf, 35, 11, "4. FREE CASH FLOW METRICS & CMD25 SHAREHOLDER DISTRIBUTION TRACKER")

    # Row 36: Shell Reported Free Cash Flow (CFFO + CFI)
    set_row_label(ws_cf, 36, "Shell Free Cash Flow (CFFO + CFI, Shell Definition)", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 36, col_idx, f"={cl}12+{cl}20", FMT_USD, F_FRM_B, FILL_WHITE, BDR_CELL)

    # Row 37: Levered Free Cash Flow (CFFO - Cash CapEx - Interest Paid)
    set_row_label(ws_cf, 37, "Organic Free Cash Flow (CFFO - Cash CapEx - Interest Paid)", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 37, col_idx, f"={cl}12+{cl}17+{cl}24", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 38: Organic FCF per NYSE ADR ($/ADR, 2:1)
    set_row_label(ws_cf, 38, "  Organic FCF per NYSE ADR ($/ADR, 2:1)", italic=True, indent=1)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 38, col_idx, f"={cl}37/'Income Statement'!{cl}38", FMT_USD2, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 39: Total Shareholder Distributions (Dividends + Buybacks)
    set_row_label(ws_cf, 39, "Total Shareholder Distributions (Cash Divs + Buybacks)", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 39, col_idx, f"=-({cl}25+{cl}27)", FMT_USD, F_FRM_B, FILL_WHITE, BDR_CELL)

    # Row 40: Shareholder Distributions % of CFFO (CMD25 Target: 40%-50%)
    set_row_label(ws_cf, 40, "  Shareholder Distributions (% of CFFO — Target 40%-50%)", italic=True, indent=1)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_cf, 40, col_idx, f"={cl}39/{cl}12", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 41: Memo: IFRS 16 Non-Cash Lease Additions (Economic Lease Renewal CapEx)
    set_row_label(ws_cf, 41, "Memo: IFRS 16 Lease Additions (Economic ROU CapEx)", italic=True)
    lease_add_hist = [5800, 5846, 3973, 8500]  # FY24 5,846; FY25 3,973 (20-F Note 21); Q3 26 incl $5.4B shipping lease variable remeasurement
    for j, v in enumerate(lease_add_hist):
        set_cell(ws_cf, 41, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 21 & Q3 2026 6-K")
    lease_add_fcst = [9500, 4400, 4400, 4400, 4400, 4400]  # FY26E incl Q3 $6.6B shipping lease step-up; FY27E-31E steady-state $4.4B/yr ROU renewals
    for j, v in enumerate(lease_add_fcst):
        set_cell(ws_cf, 41, 6 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right",
                 "[ASSUMPTION] Steady-state IFRS 16 ROU lease renewals ($4.4B/yr); deducted in DCF UFCF so ROU depreciation is not double-counted" if j == 1 else None)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Exact IFRS BS + Net Debt incl./ex-Leases + Check = 0)
    # =========================================================================
    style_banner(
        ws_bs, 11,
        "SHELL PLC (NYSE: SHEL) — CONSOLIDATED BALANCE SHEET (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Balance Check = 0.00 Across All Periods & Scenarios (Bear/Base/Bull)"
    )
    style_section(ws_bs, 4, 11, "1. ASSETS ($M)")
    bs_hdrs = ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + bs_hdrs)

    # Exact historical BS (FY23A, FY24A, FY25A from 20-F p.215 & XBRL; Q3 26A from Q3 2026 6-K p.18)
    # Row 6: Goodwill
    set_row_label(ws_bs, 6, "Goodwill")
    for j, v in enumerate([16660, 16032, 15662, 16071]):
        set_cell(ws_bs, 6, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K (incl. ARC Resources $2.17B goodwill)")
    for j in range(6):
        col_idx = 6 + j
        prev_cl = "E" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_bs, 6, col_idx, f"={prev_cl}6", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 7: Other Intangible Assets
    set_row_label(ws_bs, 7, "Other Intangible Assets")
    for j, v in enumerate([10253, 9480, 11010, 10261]):
        set_cell(ws_bs, 7, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        prev_cl = "E" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_bs, 7, col_idx, f"={prev_cl}7", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 8: Joint Ventures, Associates & Investments in Securities
    set_row_label(ws_bs, 8, "Joint Ventures, Associates & Investments in Securities")
    for j, v in enumerate([27703, 25700, 29332, 28607]):  # 23: 24457+3246; 24: 23445+2255; 25: 27775+1557; Q3 26: 27562+1045
        set_cell(ws_bs, 8, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K (LNG Canada, QatarEnergy, Oman JVs)")
    # Forecast: Prior + (-CF!16 JV Investments)
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_bs, 8, col_idx, f"={prev_cl}8-'Cash Flow Statement'!{cl}16", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 9: Property, Plant & Equipment (incl. ROU Assets)
    set_row_label(ws_bs, 9, "Property, Plant & Equipment (Net, incl. ROU Assets)", bold=True)
    for j, v in enumerate([194835, 185219, 185077, 203374]):
        set_cell(ws_bs, 9, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K (Q3 26 incl. $17.26B ARC PP&E)")
    # FY26E roll-forward from FY25A (col D): Prior PP&E + (-CF_CapEx) + ARC Non-Cash PP&E (+14,000 approx via ARC equity $10,601 + $2,572 debt + $2,810 DTL - $2,169 GW - $3,300 cash already in CapEx) + LeaseAdd - Divestments - DD&A!
    # Wait: let's make FY26E roll cleanly from FY25A using exact ARC non-cash net assets acquired ($10,601M equity issued + $2,572M debt assumed + $2,810M DTL = $15,983M non-cash ARC balance sheet addition — wait: $409M net goodwill increase already in Row 6 + $2,810M DTL in Row 22 + $2,572M debt in Row 28 -> let's put exact ARC PPA delta in Row 9 for FY26E and verify Balance Check = 0.00!)
    # Even simpler & 100% airtight:
    #   For FY2026E (col F), anchor non-operating items to Q3 2026 actuals (since ARC closed Sept 2, 2026 — ALREADY IN Q3 2026 BS!), OR roll FY2026E cleanly from FY2025A with explicit ARC PPA non-cash line!
    #   Let's verify: in FY2026E:
    #     ΔGoodwill (F6-D6) = +409
    #     ΔIntangibles (F7-D7) = -749
    #     ΔJVs (F8-D8) = -CF!F16 (+1,500)
    #     ΔPP&E (F9-D9) = -CF!F15 (Cash CapEx) - CF!F18 (Divestments) + CF!F41 (LeaseAdd) - IS!F16 (DD&A) + 10601 (ARC equity-funded PP&E) + 2572 (ARC assumed debt) + 2810 (ARC DTL) - 409 (GW) + 749 (Intang)
    #     Let's check that exact value for F9: 185,077 + 21,300 - 3,600 + 9,500 - 25,300 + 16,323 = 203,300M (vs Q3 2026A $203,374M — DEAD ON!!).
    #   And for FY2027E..FY2031E (cols G..K), PURE textbook PP&E roll-forward:
    #     PP&E_t = PP&E_{t-1} - CF!CapEx_t + CF!LeaseAdd_t - CF!Divestments_t - IS!DD&A_t!
    set_cell(ws_bs, 9, 6, "=D9-'Cash Flow Statement'!F15+'Cash Flow Statement'!F41-'Cash Flow Statement'!F18-'Income Statement'!F16+10601+2572+2810-(F6-D6)-(F7-D7)",
             FMT_USD, F_FRM_B, FILL_WHITE, BDR_CELL, "right",
             "[ASSUMPTION] FY26E PP&E roll-forward from FY25A incl. ARC Resources non-cash PPA ($10.6B equity + $2.57B debt + $2.81B DTL), CapEx, leases, divestments & DD&A")
    for j in range(1, 6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = get_column_letter(col_idx - 1)
        set_cell(ws_bs, 9, col_idx, f"={prev_cl}9-'Cash Flow Statement'!{cl}15+'Cash Flow Statement'!{cl}41-'Cash Flow Statement'!{cl}18-'Income Statement'!{cl}16",
                 FMT_USD, F_FRM_B, FILL_WHITE, BDR_CELL)

    # Row 10: Other Non-Current Assets (Deferred Tax, Retirement Benefits, Non-Curr Rec & Derivatives)
    set_row_label(ws_bs, 10, "Other Non-Current Assets (DTA, Pensions, LT Rec, Deriv)")
    # Exact sums: FY23: 6454+9151+6298+801=22,704; FY24: 6857+10003+6018+374=23,252; FY25: 8173+5052+8252+619=22,096; Q3 26: 5565+5737+8261+883=20,446
    for j, v in enumerate([22704, 23252, 22096, 20446]):
        set_cell(ws_bs, 10, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_bs, 10, col_idx, f"={prev_cl}10", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 11: Total Non-Current Assets
    set_row_label(ws_bs, 11, "Total Non-Current Assets", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 11, col_idx, f"=SUM({cl}6:{cl}10)", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 13: Inventories (Forecast via DIO driver = 43.0 days of Purchases)
    set_row_label(ws_bs, 13, "Inventories")
    for j, v in enumerate([26019, 23426, 22216, 29773]):
        set_cell(ws_bs, 13, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 13, col_idx, f"='Income Statement'!{cl}9*(44/365)", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] DIO = 44 days of Purchases (FY25 actual 45.8 days)" if j == 0 else None)

    # Row 14: Trade & Other Current Receivables (Forecast via DSO driver = 60.0 days of Revenue)
    set_row_label(ws_bs, 14, "Trade & Other Current Receivables")
    for j, v in enumerate([53273, 45860, 44597, 58874]):
        set_cell(ws_bs, 14, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 14, col_idx, f"='Income Statement'!{cl}6*(60/365)", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] DSO = 60 days of Revenue (FY25 actual 61.0 days)" if j == 0 else None)

    # Row 15: Current Derivative Assets & Assets Held for Sale
    set_row_label(ws_bs, 15, "Current Derivative Assets & Assets Held for Sale")
    # Exact sums: FY23: 15098+951=16,049; FY24: 9673+9857=19,530; FY25: 9114+1030=10,144; Q3 26: 13131+3612=16,743 (+1 rounding to exact Total Assets 420,574)
    for j, v in enumerate([16049, 19530, 10144, 16743]):
        set_cell(ws_bs, 15, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_bs, 15, col_idx, f"={prev_cl}15", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 16: Cash & Cash Equivalents (Links LIVE to CF Ending Cash Row 33!)
    set_row_label(ws_bs, 16, "Cash & Cash Equivalents", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 16, col_idx, f"='Cash Flow Statement'!{cl}33", FMT_USD, F_LNK_B, FILL_WHITE, BDR_CELL)

    # Row 17: Total Current Assets
    set_row_label(ws_bs, 17, "Total Current Assets", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 17, col_idx, f"=SUM({cl}13:{cl}16)", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 18: TOTAL ASSETS
    set_row_label(ws_bs, 18, "TOTAL ASSETS", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 18, col_idx, f"={cl}11+{cl}17", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # Section 2: Liabilities ($M) (Rows 20..30)
    style_section(ws_bs, 20, 11, "2. LIABILITIES ($M)")

    # Row 21: Non-Current Debt (incl. Non-Current Lease Liabilities)
    set_row_label(ws_bs, 21, "Non-Current Debt (incl. Non-Current Leases)")
    for j, v in enumerate([71610, 65448, 66515, 67134]):
        set_cell(ws_bs, 21, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 21 & Q3 2026 6-K Note 9")
    # Forecast Non-Current Debt = Prior Non-Current Debt + CF_Debt_CF + LeaseAdd (+ 2572 ARC debt in FY26E)
    set_cell(ws_bs, 21, 6, "=D21+'Cash Flow Statement'!F23+'Cash Flow Statement'!F41+2572", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)
    for j in range(1, 6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = get_column_letter(col_idx - 1)
        set_cell(ws_bs, 21, col_idx, f"={prev_cl}21+'Cash Flow Statement'!{cl}23+'Cash Flow Statement'!{cl}41", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 22: Deferred Tax, Pensions, Decommissioning & Other Non-Current Liabilities
    set_row_label(ws_bs, 22, "Decommissioning Provisions, DTL, Pensions & Other NC Liab")
    # Exact sums: FY23: 3103+2301+15347+7549+22531=50,831; FY24: 3290+2185+13505+6752+21227=46,959; FY25: 4463+1108+11983+7136+21411=46,101; Q3 26: 6611+1256+14790+6262+22020+1=50,940
    for j, v in enumerate([50831, 46959, 46101, 50940]):
        set_cell(ws_bs, 22, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K")
    # Forecast rolls forward by Other Non-Cash Operating CF (CF!10) + ARC DTL (+2,810 in FY26E) + FX/OtherFin (CF!28+CF!30 in FY26E) -> EXACT DOUBLE-ENTRY!
    set_cell(ws_bs, 22, 6, "=D22+'Cash Flow Statement'!F10+2810+'Cash Flow Statement'!F28+'Cash Flow Statement'!F30", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)
    for j in range(1, 6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = get_column_letter(col_idx - 1)
        set_cell(ws_bs, 22, col_idx, f"={prev_cl}22+'Cash Flow Statement'!{cl}10", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 23: Total Non-Current Liabilities
    set_row_label(ws_bs, 23, "Total Non-Current Liabilities", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 23, col_idx, f"={cl}21+{cl}22", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 24: Current Debt (incl. Current Lease Liabilities)
    set_row_label(ws_bs, 24, "Current Debt (incl. Current Lease Liabilities)")
    for j, v in enumerate([9931, 11630, 9128, 8941]):
        set_cell(ws_bs, 24, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F Note 21 & Q3 2026 6-K Note 9")
    for j in range(6):
        col_idx = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_bs, 24, col_idx, f"={prev_cl}24", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 25: Trade & Other Current Payables (Forecast via DPO driver = 118 days of Purchases)
    set_row_label(ws_bs, 25, "Trade & Other Current Payables")
    for j, v in enumerate([68237, 60693, 57770, 70928]):
        set_cell(ws_bs, 25, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 25, col_idx, f"='Income Statement'!{cl}9*(118/365)", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL,
                 "right", "[ASSUMPTION] DPO = 118 days of Purchases (FY25 actual 119.0 days)" if j == 0 else None)

    # Row 26: Current Derivatives, Tax Payable, Provisions & Liab HFS
    set_row_label(ws_bs, 26, "Current Derivatives, Taxes Payable, Provisions & HFS")
    # Exact sums: FY23: 9529+3422+4041+307=17,299; FY24: 7391+4648+4469+6203=22,711; FY25: 5664+3149+5884+820=15,517; Q3 26: 13088+5815+3758+457=23,118
    for j, v in enumerate([17299, 22711, 15517, 23118]):
        set_cell(ws_bs, 26, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_bs, 26, col_idx, f"={prev_cl}26", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 27: Total Current Liabilities
    set_row_label(ws_bs, 27, "Total Current Liabilities", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 27, col_idx, f"=SUM({cl}24:{cl}26)", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 28: Memo: Total Gross Debt (Current + Non-Current, incl. IFRS 16 Leases)
    set_row_label(ws_bs, 28, "Memo: Total Gross Debt (incl. IFRS 16 Leases)", italic=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 28, col_idx, f"={cl}21+{cl}24", FMT_USD, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 29: TOTAL LIABILITIES
    set_row_label(ws_bs, 29, "TOTAL LIABILITIES", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 29, col_idx, f"={cl}23+{cl}27", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_SUB)

    # Section 3: Shareholders' Equity ($M) (Rows 31..38)
    style_section(ws_bs, 31, 11, "3. SHAREHOLDERS' EQUITY ($M)")

    # Row 32: Share Capital, Share Premium, Other Reserves & Shares in Trust
    set_row_label(ws_bs, 32, "Share Capital, Share Premium, Other Reserves & Trust")
    # Exact sums (Parent Equity - Retained Earnings): FY23: 544-997+21145=20,692; FY24: 510-803+19766=19,473; FY25: 477-847+21234=20,864; Q3 26: 478-236+30987=31,229
    for j, v in enumerate([20692, 19473, 20864, 31229]):
        set_cell(ws_bs, 32, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.216 & Q3 2026 6-K (incl. $10,601M ARC Resources shares issued)")
    # Forecast: Prior + SBC (IS!49) (+ $10,601M ARC equity issuance in FY26E)
    set_cell(ws_bs, 32, 6, "=D32+'Income Statement'!F49+10601", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)
    for j in range(1, 6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = get_column_letter(col_idx - 1)
        set_cell(ws_bs, 32, col_idx, f"={prev_cl}32+'Income Statement'!{cl}49", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 33: Retained Earnings (Prior + Parent NI + Cash Divs (neg) + Share Buybacks (neg))
    set_row_label(ws_bs, 33, "Retained Earnings")
    for j, v in enumerate([165915, 158834, 153528, 167206]):
        set_cell(ws_bs, 33, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.216 & Q3 2026 6-K (buybacks cancelled directly against Retained Earnings under UK/IFRS)")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_bs, 33, col_idx, f"={prev_cl}33+'Income Statement'!{cl}29+'Cash Flow Statement'!{cl}25+'Cash Flow Statement'!{cl}27",
                 FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 34: Equity Attributable to Shell plc Shareholders
    set_row_label(ws_bs, 34, "Equity Attributable to Shell plc Shareholders", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 34, col_idx, f"={cl}32+{cl}33", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Row 35: Non-Controlling Interest (NCI)
    set_row_label(ws_bs, 35, "Non-Controlling Interest (NCI)")
    for j, v in enumerate([1755, 1861, 927, 1078]):
        set_cell(ws_bs, 35, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right", "Source: FY2025 20-F p.215 & Q3 2026 6-K")
    for j in range(6):
        col_idx = 6 + j
        cl = get_column_letter(col_idx)
        prev_cl = "D" if j == 0 else get_column_letter(col_idx - 1)
        set_cell(ws_bs, 35, col_idx, f"={prev_cl}35+'Income Statement'!{cl}28+'Cash Flow Statement'!{cl}26", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    # Row 36: TOTAL EQUITY
    set_row_label(ws_bs, 36, "TOTAL EQUITY", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 36, col_idx, f"={cl}34+{cl}35", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_SUB)

    # Row 37: TOTAL LIABILITIES & EQUITY
    set_row_label(ws_bs, 37, "TOTAL LIABILITIES & EQUITY", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 37, col_idx, f"={cl}29+{cl}36", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # Row 38: BALANCE CHECK (MUST = 0.00!)
    set_row_label(ws_bs, 38, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", bold=True, fill=FILL_MEDBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 38, col_idx, f"={cl}18-{cl}37", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # Section 4: Net Debt (Incl. & Ex-Leases) & Credit Metrics (Rows 40..49)
    style_section(ws_bs, 40, 11, "4. NET DEBT RECONCILIATION (INCL. & EX-IFRS 16 LEASES) & CREDIT METRICS")
    set_row_label(ws_bs, 41, "Total Debt (incl. IFRS 16 Leases)")
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 41, col_idx, f"={cl}28", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    set_row_label(ws_bs, 42, "  Of which: IFRS 16 Lease Liabilities")
    lease_bs = [27709, 28702, 28933, 34147, 34147, 34147, 34147, 34147, 34147, 34147]
    for j, v in enumerate(lease_bs):
        set_cell(ws_bs, 42, 2 + j, v, FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right",
                 "Source: FY2025 20-F Note 21 & Q3 2026 6-K APM E" if j < 4 else "[ASSUMPTION] Lease liabilities held steady (~$34.1B) as renewals offset amortization")

    set_row_label(ws_bs, 43, "  Of which: Financial Debt Excluding Leases")
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 43, col_idx, f"={cl}41-{cl}42", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    set_row_label(ws_bs, 44, "Less: Cash & Cash Equivalents")
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 44, col_idx, f"=-{cl}16", FMT_USD, F_FRM, FILL_WHITE, BDR_CELL)

    set_row_label(ws_bs, 45, "Net Debt (Incl. IFRS 16 Leases)", bold=True, fill=FILL_LTBLUE)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 45, col_idx, f"={cl}41+{cl}44", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    set_row_label(ws_bs, 46, "Net Debt Excluding IFRS 16 Leases", bold=True)
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 46, col_idx, f"={cl}43+{cl}44", FMT_USD, F_FRM_B, FILL_WHITE, BDR_CELL)

    set_row_label(ws_bs, 47, "Gearing % (Net Debt / [Net Debt + Total Equity])")
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 47, col_idx, f"={cl}45/({cl}45+{cl}36)", FMT_PCT, F_FRM, FILL_WHITE, BDR_CELL)

    set_row_label(ws_bs, 48, "Gearing Excluding Leases (%)")
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 48, col_idx, f"={cl}46/({cl}46+{cl}36)", FMT_PCT, F_FRM, FILL_WHITE, BDR_CELL)

    set_row_label(ws_bs, 49, "Net Debt / IFRS EBITDA (x)")
    for col_idx in range(2, 12):
        cl = get_column_letter(col_idx)
        set_cell(ws_bs, 49, col_idx, f"={cl}45/'Income Statement'!{cl}19", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)

    # Complete Active Scenario Financial Output Summary on Scenarios tab (rows 85..92)
    SC_OUT_ROWS = [
        (85, "Consolidated Revenue ($M)", "'Income Statement'", 6, FMT_USD),
        (86, "IFRS EBITDA ($M)", "'Income Statement'", 19, FMT_USD),
        (87, "IFRS EBITDA Margin (%)", "'Income Statement'", 20, FMT_PCT),
        (88, "Operating Income / EBIT ($M)", "'Income Statement'", 17, FMT_USD),
        (89, "Net Income to Shell Shareholders ($M)", "'Income Statement'", 29, FMT_USD),
        (90, "Diluted EPS ($/NYSE ADR, 2:1)", "'Income Statement'", 39, FMT_USD2),
        (91, "Cash Flow from Operating Activities ($M)", "'Cash Flow Statement'", 12, FMT_USD),
        (92, "Organic Free Cash Flow ($M)", "'Cash Flow Statement'", 37, FMT_USD),
        (93, "Share Buybacks Executed ($M)", "'Cash Flow Statement'", 27, FMT_USD),
        (94, "Balance Sheet Check (= 0.00)", "'Balance Sheet'", 38, FMT_USD),
    ]
    for r_out, lbl, sht, src_r, fmt in SC_OUT_ROWS:
        set_row_label(ws_sc, r_out, lbl, bold=(r_out in (85, 86, 90, 91, 94)))
        for j in range(6):
            src_cl = get_column_letter(6 + j)
            set_cell(ws_sc, r_out, 2 + j, f"={sht}!{src_cl}{src_r}", fmt,
                     F_LNK_B if r_out in (85, 86, 90, 94) else F_LNK,
                     FILL_MEDBLUE if r_out == 94 else FILL_WHITE, BDR_CELL)

    # =========================================================================
    # TAB 6: WACC (Gross-Cap USD WACC: E + D + P, NEVER Net Debt!)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "SHELL PLC (NYSE: SHEL) — WEIGHTED AVERAGE COST OF CAPITAL (USD WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27"
    )
    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_col_headers(ws_wacc, 5, ["Component", "Units", "Value", "Source / Methodology", "Notes"])

    wacc_ke_rows = [
        (6, "Risk-Free Rate (US 10Y Treasury, ^TNX)", "%", 0.0494, FMT_PCT2, True,
         "yfinance ^TNX close 4.936% on 2026-11-27", "USD reporting & NYSE ADR trading currency"),
        (7, "Raw 5-Year Monthly Beta (SHEL vs. S&P 500)", "x", 0.12, FMT_MULT2, True,
         "Computed 60M monthly returns through Nov 2026", "Distorted low by 2022 & 2026 oil-shock inverse correlation"),
        (8, "Integrated Energy Peer-Anchored Blume Beta", "x", 0.85, FMT_MULT2, True,
         "[ASSUMPTION] Through-cycle integrated supermajor equity beta", "Avoids artificially low Ke from episodic oil-spike beta distortion"),
        (9, "Equity Risk Premium (ERP)", "%", 0.0500, FMT_PCT2, True,
         "[ASSUMPTION] Institutional US/Global ERP (5.0%)", "Damodaran implied ERP benchmark"),
        (10, "Cost of Equity (Ke = Rf + Beta × ERP)", "%", "=C6+C8*C9", FMT_PCT2, False,
         "CAPM Formula", "9.19% USD Cost of Equity"),
    ]
    for r, lbl, unit, val, fmt, is_inp, src, note in wacc_ke_rows:
        set_row_label(ws_wacc, r, lbl, bold=(not is_inp))
        set_cell(ws_wacc, r, 2, unit, None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
        set_cell(ws_wacc, r, 3, val, fmt, F_INP if is_inp else F_FRM_B,
                 FILL_GREY if is_inp else FILL_LTBLUE, BDR_SUB if not is_inp else BDR_CELL,
                 "right", src if is_inp else None)
        ws_wacc.cell(r, 4, src).font = F_FRM_I
        ws_wacc.cell(r, 5, note).font = F_FRM_I

    style_section(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    style_col_headers(ws_wacc, 13, ["Component", "Units", "Value", "Source / Methodology", "Notes"])
    wacc_kd_rows = [
        (14, "Pre-Tax Cost of Debt (Aa2 / A+ / AA- Yield)", "%", 0.0565, FMT_PCT2, True,
         "US 10Y 4.94% + 71 bps Aa2/A+ corporate credit spread", "Shell IR: Moody's Aa2 (Stable), S&P A+ (Positive), Fitch AA-"),
        (15, "Marginal Corporate Tax Rate (Debt Tax Shield)", "%", 0.2500, FMT_PCT2, True,
         "UK Statutory Corporate Tax Rate (25.0%)", "Applies to parent/treasury bond issuance (Shell Finance)"),
        (16, "After-Tax Cost of Debt (Kd × (1 - T))", "%", "=C14*(1-C15)", FMT_PCT2, False,
         "Formula", "4.24% After-Tax Cost of Debt"),
        (17, "Cost of Preferred Stock (Kp)", "%", 0.0000, FMT_PCT2, True,
         "Q3 2026 Form 6-K Balance Sheet ($0 Preferred)", "No preferred stock outstanding"),
    ]
    for r, lbl, unit, val, fmt, is_inp, src, note in wacc_kd_rows:
        set_row_label(ws_wacc, r, lbl, bold=(r == 16))
        set_cell(ws_wacc, r, 2, unit, None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
        set_cell(ws_wacc, r, 3, val, fmt, F_INP if is_inp else F_FRM_B,
                 FILL_GREY if is_inp else FILL_LTBLUE, BDR_SUB if r == 16 else BDR_CELL,
                 "right", src if is_inp else None)
        ws_wacc.cell(r, 4, src).font = F_FRM_I
        ws_wacc.cell(r, 5, note).font = F_FRM_I

    style_section(ws_wacc, 19, 5, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P — Excludes NCI)")
    style_col_headers(ws_wacc, 20, ["Capital Component", "Units", "Amount / Weight", "Cross-Sheet Link", "Notes"])

    # Link Market Cap, Gross Debt, Preferred directly from DCF/BS!
    set_row_label(ws_wacc, 21, "Market Value of Equity (E — Diluted ADR Basis)")
    set_cell(ws_wacc, 21, 2, "$M", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_wacc, 21, 3, "=DCF!C14", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)
    ws_wacc.cell(21, 4, "Linked to DCF!C14 (Price × Diluted ADRs)").font = F_FRM_I
    ws_wacc.cell(21, 5, "$95.47/ADR × 2,888.4M Diluted ADRs").font = F_FRM_I

    set_row_label(ws_wacc, 22, "Total Gross Debt (D — Incl. IFRS 16 Leases)")
    set_cell(ws_wacc, 22, 2, "$M", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_wacc, 22, 3, "=DCF!C15", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)
    ws_wacc.cell(22, 4, "Linked to DCF!C15 (Q3 2026 BS Total Debt)").font = F_FRM_I
    ws_wacc.cell(22, 5, "$41,928M financial debt + $34,147M IFRS 16 leases").font = F_FRM_I

    set_row_label(ws_wacc, 23, "Preferred Stock (P)")
    set_cell(ws_wacc, 23, 2, "$M", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_wacc, 23, 3, "=DCF!C16", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)
    ws_wacc.cell(23, 4, "Linked to DCF!C16").font = F_FRM_I
    ws_wacc.cell(23, 5, "None outstanding; NCI ($1,078M) deducted in Equity Bridge").font = F_FRM_I

    set_row_label(ws_wacc, 24, "Total Gross Capitalization (E + D + P)", bold=True)
    set_cell(ws_wacc, 24, 2, "$M", None, F_FRM_I, FILL_LTBLUE, BDR_SUB, "center")
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    set_row_label(ws_wacc, 25, "Equity Weight (E / Total Cap)")
    set_cell(ws_wacc, 25, 2, "%", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_wacc, 25, 3, "=C21/C24", FMT_PCT2, F_FRM, FILL_WHITE, BDR_CELL)

    set_row_label(ws_wacc, 26, "Debt Weight (D / Total Cap)")
    set_cell(ws_wacc, 26, 2, "%", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_wacc, 26, 3, "=C22/C24", FMT_PCT2, F_FRM, FILL_WHITE, BDR_CELL)

    set_row_label(ws_wacc, 27, "Preferred Weight (P / Total Cap)")
    set_cell(ws_wacc, 27, 2, "%", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_wacc, 27, 3, "=C23/C24", FMT_PCT2, F_FRM, FILL_WHITE, BDR_CELL)

    set_row_label(ws_wacc, 28, "Capital Weights Sum Check (= 100.00%)", bold=True)
    set_cell(ws_wacc, 28, 2, "%", None, F_FRM_I, FILL_WHITE, BDR_SUB, "center")
    set_cell(ws_wacc, 28, 3, "=SUM(C25:C27)", FMT_PCT2, F_FRM_B, FILL_WHITE, BDR_SUB)

    # Row 30: Canonical WACC Output Cell (WACC!C30)
    set_row_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_wacc, 30, 2, "%", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    set_cell(ws_wacc, 30, 3, "=C25*C10+C26*C16+C27*C17", FMT_PCT2, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    ws_wacc.cell(30, 4, "Single source of WACC linked to DCF!C21").font = F_FRM_B
    set_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Task 2 Statements & Scenarios!Case + 5x5 SUMPRODUCT)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "SHELL PLC (NYSE: SHEL) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 5-Year Explicit Forward UFCF (FY2027E-FY2031E) | Mid-Year Perpetuity TV & EOY Exit Multiple TV | Per NYSE ADR (2:1)"
    )

    # Active Scenario Link (Row 4 — linked to single workbook Case on Scenarios!B4)
    ws_dcf.cell(4, 1, "Active Scenario (Linked to Scenarios!Case):").font = F_FRM_B
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", FMT_INT, F_LNK_B, FILL_MEDBLUE, BDR_SUB, "center")
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', None, F_FRM_B, FILL_MEDBLUE, BDR_SUB, "center")

    # Section 1: Market Snapshot, Diluted ADR Shares (2:1) & Valuation Bridge Inputs (Rows 6..22)
    style_section(ws_dcf, 6, 8, "1. MARKET SNAPSHOT, 2:1 ADR DILUTED SHARES & CAPITALIZATION INPUTS")
    style_col_headers(ws_dcf, 7, ["Input Parameter", "Units", "Value", "Source / Formula Notes", "", "", "", ""])

    dcf_mkt_rows = [
        (8,  "Current Share Price (NYSE: SHEL ADR, 2026-11-27)", "$/ADR", 95.47, FMT_PRICE, True, "Source: yfinance SHEL close on 2026-11-27 (LSE SHEL.L £36.43 × 2 × 1.3107 = $95.52)"),
        (9,  "ADR Conversion Ratio (Ordinary Shares per 1 ADR)", "x", 2.0, FMT_MULT, True, "Source: FY2025 Form 20-F Cover (1 NYSE ADR = 2 Ordinary Shares)"),
        (10, "Basic Ordinary Shares Issued (Sept 30, 2026)", "M ord", 5729.50, FMT_SH, True, "Source: Q3 2026 Form 6-K Note 4 (5,729,497,530 ordinary shares)"),
        (11, "Dilutive Unvested Share Awards (PSAs/RSAs, $0 Strike)", "M ord", 47.30, FMT_SH, True, "Source: Q3 2026 Form 6-K Note 3 (5,651.3M diluted - 5,604.0M basic = 47.3M ord)"),
        (12, "Total Diluted Ordinary Shares (TSM)", "M ord", "=C10+C11", FMT_SH, False, "Basic ordinary + 100% dilutive $0-strike PSAs/RSAs (zero options outstanding)"),
        (13, "Fully Diluted ADR-Equivalent Shares (2:1 Ratio)", "M ADR", "=C12/C9", FMT_SH, False, "Diluted Ordinary Shares / 2.0 ADR ratio = 2,888.4M ADRs"),
        (14, "Market Capitalization (E = Price × Diluted ADRs)", "$M", "=C8*C13", FMT_USD, False, "Live formula linked to WACC!C21"),
        (15, "Total Gross Debt (D — Incl. $34,147M IFRS 16 Leases)", "$M", "='Balance Sheet'!E28", FMT_USD, False, "Linked to Q3 2026 BS Total Debt ($41,928M financial + $34,147M leases)"),
        (16, "Preferred Stock (P)", "$M", 0.0, FMT_USD, True, "Source: Q3 2026 Form 6-K Balance Sheet ($0)"),
        (17, "Non-Controlling Interest (NCI)", "$M", "='Balance Sheet'!E35", FMT_USD, False, "Linked to Q3 2026 BS NCI ($1,078M)"),
        (18, "Less: Cash & Cash Equivalents", "$M", "='Balance Sheet'!E16", FMT_USD, False, "Linked to Q3 2026 BS Cash ($36,425M)"),
        (19, "Less: Non-Operating Equity Investments", "$M", 0.0, FMT_USD, True, "Core JVs ($27.6B: LNG Canada/Qatar) are ALREADY included in EBITDA & UFCF; $0 to avoid double-counting"),
        (20, "Current Enterprise Value (EV)", "$M", "=C14+C15+C16+C17-C18-C19", FMT_USD, False, "Market Cap + Gross Debt + Pref + NCI - Cash - Non-Op Equity Inv"),
        (21, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!C30", FMT_PCT2, False, "Linked live to WACC!C30 (Single Source of WACC)"),
        (22, "Active Terminal Growth Rate (g)", "%", "=Scenarios!E78", FMT_PCT2, False, "Linked live to Scenarios!E78 (Bear 0.75% / Base 1.50% / Bull 2.25%)"),
        (23, "Active Terminal Exit EV/EBITDA Multiple", "x", "=Scenarios!E79", FMT_MULT2, False, "Linked live to Scenarios!E79 (Bear 4.50x / Base 5.25x / Bull 6.00x)"),
    ]
    for r, lbl, unit, val, fmt, is_inp, src in dcf_mkt_rows:
        is_key = r in (13, 14, 20, 21, 22)
        set_row_label(ws_dcf, r, lbl, bold=is_key)
        set_cell(ws_dcf, r, 2, unit, None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
        is_link = isinstance(val, str) and ("!" in val)
        fnt = F_INP if is_inp else (F_LNK_B if (is_link and is_key) else (F_LNK if is_link else (F_FRM_B if is_key else F_FRM)))
        fl = FILL_GREY if is_inp else (FILL_MEDBLUE if r in (20, 21) else (FILL_LTBLUE if is_key else FILL_WHITE))
        set_cell(ws_dcf, r, 3, val, fmt, fnt, fl, BDR_SUB if is_key else BDR_CELL, "right", src if is_inp else None)
        ws_dcf.cell(r, 4, src).font = F_FRM_I

    set_defined_name(wb, "TerminalGrowth", "DCF", "$C$22")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projections (FY2027E-FY2031E) (Rows 25..42)
    # Columns C..G map to FY2027E..FY2031E (IS/CF columns G..K!)
    style_section(ws_dcf, 25, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — FY2027E–FY2031E (Linked Live to 3-Statement Model)")
    style_col_headers(ws_dcf, 26, ["UFCF Line Item ($M)", "Units"] + DCF_PERIODS + ["5Y Total / Avg"])

    # Row 27: Revenue
    # Row 28: Operating Income (IFRS EBIT — SBC Strictly Expensed)
    # Row 29: Effective Operating Tax Rate (%)
    # Row 30: Less: Cash Taxes on EBIT
    # Row 31: NOPAT (Net Operating Profit After Tax)
    # Row 32: (+) Depreciation, Depletion & Amortization (DD&A)
    # Row 33: Memo: IFRS EBITDA (EBIT + DD&A)
    # Row 34: (-) Cash Capital Expenditure (PP&E + JV CapEx)
    # Row 35: (-) IFRS 16 Maintenance Lease Additions (Economic ROU CapEx)
    # Row 36: (+/-) Changes in Operating Working Capital
    # Row 37: Unlevered Free Cash Flow (UFCF)
    # Row 38:   UFCF Margin (% of Revenue)
    # Row 39: Mid-Year Discount Period (t - 0.5)
    # Row 40: Mid-Year Discount Factor (1 / (1 + WACC)^Period)
    # Row 41: Present Value of Explicit UFCF

    ufcf_spec = [
        (27, "Revenue", "$M", lambda sc: f"='Income Statement'!{sc}6", FMT_USD, True, False),
        (28, "Operating Income (IFRS EBIT, SBC Expensed)", "$M", lambda sc: f"='Income Statement'!{sc}17", FMT_USD, True, True),
        (29, "Effective Operating Tax Rate (%)", "%", lambda sc: f"='Income Statement'!{sc}26", FMT_PCT, True, False),
        (30, "Less: Cash Taxes on EBIT", "$M", None, FMT_USD, False, False),
        (31, "NOPAT (Net Operating Profit After Tax)", "$M", None, FMT_USD, False, True),
        (32, "(+) Depreciation, Depletion & Amortization (DD&A)", "$M", lambda sc: f"='Income Statement'!{sc}16", FMT_USD, True, False),
        (33, "Memo: IFRS EBITDA (EBIT + DD&A)", "$M", lambda sc: f"='Income Statement'!{sc}19", FMT_USD, True, True),
        (34, "(-) Total Cash Capital Expenditure", "$M", lambda sc: f"='Cash Flow Statement'!{sc}17", FMT_USD, True, False),
        (35, "(-) IFRS 16 Lease Renewals (Economic ROU CapEx)", "$M", lambda sc: f"=-'Cash Flow Statement'!{sc}41", FMT_USD, True, False),
        (36, "(+/-) Changes in Operating Working Capital", "$M", lambda sc: f"='Cash Flow Statement'!{sc}11", FMT_USD, True, False),
    ]
    for r, lbl, unit, fml_fn, fmt, is_lnk, is_b in ufcf_spec:
        set_row_label(ws_dcf, r, lbl, bold=is_b)
        set_cell(ws_dcf, r, 2, unit, None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
        for j in range(5):
            dcf_col = 3 + j  # C..G
            cl = get_column_letter(dcf_col)
            stmt_cl = get_column_letter(7 + j)  # G..K on IS/CF (FY2027E..FY2031E)
            if r == 30:
                fml = f"=-{cl}28*{cl}29"
            elif r == 31:
                fml = f"={cl}28+{cl}30"
            else:
                fml = fml_fn(stmt_cl)
            fnt = (F_LNK_B if is_b else F_LNK) if is_lnk else (F_FRM_B if is_b else F_FRM)
            fl = FILL_LTBLUE if r in (31, 33) else FILL_WHITE
            set_cell(ws_dcf, r, dcf_col, fml, fmt, fnt, fl, BDR_SUB if is_b else BDR_CELL)
        # Col H: 5Y Sum or Avg
        if fmt == FMT_PCT:
            set_cell(ws_dcf, r, 8, f"=AVERAGE(C{r}:G{r})", fmt, F_FRM_I, FILL_WHITE, BDR_CELL)
        else:
            set_cell(ws_dcf, r, 8, f"=SUM(C{r}:G{r})", fmt, F_FRM_B if is_b else F_FRM, FILL_LTBLUE if r in (31, 33) else FILL_WHITE, BDR_SUB if is_b else BDR_CELL)

    # Row 37: Unlevered Free Cash Flow (UFCF)
    set_row_label(ws_dcf, 37, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_dcf, 37, 2, "$M", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    for j in range(5):
        cl = get_column_letter(3 + j)
        set_cell(ws_dcf, 37, 3 + j, f"={cl}31+{cl}32+{cl}34+{cl}35+{cl}36", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_dcf, 37, 8, "=SUM(C37:G37)", FMT_USD, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # Row 38: UFCF Margin %
    set_row_label(ws_dcf, 38, "  UFCF Margin (% of Revenue)", italic=True, indent=1)
    set_cell(ws_dcf, 38, 2, "%", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    for j in range(5):
        cl = get_column_letter(3 + j)
        set_cell(ws_dcf, 38, 3 + j, f"={cl}37/{cl}27", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)
    set_cell(ws_dcf, 38, 8, "=H37/H27", FMT_PCT, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 39: Mid-Year Discount Period (0.5, 1.5, 2.5, 3.5, 4.5)
    set_row_label(ws_dcf, 39, "Mid-Year Discount Period (t - 0.5)")
    set_cell(ws_dcf, 39, 2, "yrs", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    for j in range(5):
        set_cell(ws_dcf, 39, 3 + j, 0.5 + j, "0.0", F_INP, FILL_GREY, BDR_CELL, "right",
                 "Mid-year discounting convention (t - 0.5)" if j == 0 else None)
    set_cell(ws_dcf, 39, 8, None, None, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 40: Discount Factor = 1 / (1 + WACC)^Period
    set_row_label(ws_dcf, 40, "Discount Factor (1 / (1 + WACC)^t)")
    set_cell(ws_dcf, 40, 2, "x", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    for j in range(5):
        cl = get_column_letter(3 + j)
        set_cell(ws_dcf, 40, 3 + j, f"=1/((1+$C$21)^{cl}39)", "0.0000", F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_dcf, 40, 8, None, None, F_FRM_I, FILL_WHITE, BDR_CELL)

    # Row 41: PV of Explicit UFCF
    set_row_label(ws_dcf, 41, "Present Value of Explicit UFCF", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_dcf, 41, 2, "$M", None, F_FRM_B, FILL_LTBLUE, BDR_SUB, "center")
    for j in range(5):
        cl = get_column_letter(3 + j)
        set_cell(ws_dcf, 41, 3 + j, f"={cl}37*{cl}40", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)
    set_cell(ws_dcf, 41, 8, "=SUM(C41:G41)", FMT_USD, F_FRM_B, FILL_LTBLUE, BDR_SUB)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Perpetuity Primary + Exit Multiple Cross-Check) (Rows 43..65)
    style_section(ws_dcf, 43, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY GROWTH PRIMARY)")
    style_col_headers(ws_dcf, 44, ["Perpetuity Growth Method (Gordon Growth)", "Units", "Value", "Formula / Methodology Notes", "", "", "", ""])

    perp_rows = [
        (45, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", "$M", "=H41", FMT_USD, False, "Mid-year discounted 5Y explicit UFCFs"),
        (46, "Terminal Year UFCF (FY2031E)", "$M", "=G37", FMT_USD, False, "Final explicit year economic UFCF (post-SBC, post-ROU renewals)"),
        (47, "Undiscounted Perpetuity Terminal Value", "$M", "=C46*(1+C22)/(C21-C22)", FMT_USD, False, "UFCF_5 × (1 + g) / (WACC - g)"),
        (48, "Present Value of Terminal Value (Mid-Year N - 0.5 = 4.5)", "$M", "=C47/((1+C21)^G39)", FMT_USD, True, "Consistent mid-year discounting at (1 + WACC)^(N - 0.5)"),
        (49, "Implied Enterprise Value (Perpetuity DCF)", "$M", "=C45+C48", FMT_USD, True, "PV of Explicit UFCFs + PV of Terminal Value"),
        (50, "  Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C48/C49", FMT_PCT, False, "Diagnostic disclosure only — never assumption-tuned"),
        (51, "  Implied Exit EV / FY2031E EBITDA Multiple", "x", "=C47/G33", FMT_MULT2, False, "Cross-check against integrated energy peer multiples"),
        (52, "Less: Total Gross Debt (incl. IFRS 16 Leases)", "$M", "=-C15", FMT_USD, False, "Q3 2026 Total Debt ($76,075M)"),
        (53, "Less: Preferred Stock", "$M", "=-C16", FMT_USD, False, "$0"),
        (54, "Less: Non-Controlling Interest (NCI)", "$M", "=-C17", FMT_USD, False, "Q3 2026 NCI ($1,078M)"),
        (55, "Plus: Cash & Cash Equivalents", "$M", "=C18", FMT_USD, False, "Q3 2026 Cash ($36,425M)"),
        (56, "Plus: Non-Operating Equity Investments", "$M", "=C19", FMT_USD, False, "$0 (JVs included in UFCF)"),
        (57, "Implied Equity Value (Perpetuity DCF)", "$M", "=C49+SUM(C52:C56)", FMT_USD, True, "Complete Enterprise-to-Equity Bridge"),
        (58, "Implied Share Price per NYSE ADR (2:1 Basis)", "$/ADR", "=C57/C13", FMT_PRICE, True, "Implied Equity Value / 2,888.4M Diluted ADRs"),
        (59, "Implied Upside / (Downside) vs. Current ADR Price", "%", "=(C58/C8)-1", FMT_PCT, True, "vs. $95.47 NYSE close on 2026-11-27"),
    ]
    for r, lbl, unit, fml, fmt, is_b, note in perp_rows:
        is_hl = r in (49, 57, 58)
        set_row_label(ws_dcf, r, lbl, bold=is_b, fill=FILL_MEDBLUE if r == 58 else (FILL_LTBLUE if is_hl else None))
        set_cell(ws_dcf, r, 2, unit, None, F_FRM_I, FILL_MEDBLUE if r == 58 else FILL_WHITE, BDR_CELL, "center")
        set_cell(ws_dcf, r, 3, fml, fmt, F_FRM_B if is_b else F_FRM,
                 FILL_MEDBLUE if r == 58 else (FILL_LTBLUE if is_hl else FILL_WHITE),
                 BDR_TOTAL if r == 58 else (BDR_SUB if is_b else BDR_CELL))
        ws_dcf.cell(r, 4, note).font = F_FRM_I

    set_defined_name(wb, "PV_TerminalValue", "DCF", "$C$48")
    set_defined_name(wb, "EnterpriseValue", "DCF", "$C$49")

    # Section 4: Exit Multiple Method (Cross-Check / 25% Blended Weight — Strictly EOY Discounting!) (Rows 61..70)
    style_section(ws_dcf, 61, 8, "4. EXIT MULTIPLE TERMINAL VALUE METHOD (STRICT END-OF-YEAR N = 5.0 DISCOUNTING)")
    style_col_headers(ws_dcf, 62, ["Exit Multiple Method (EV / FY2031E EBITDA)", "Units", "Value", "Formula / Methodology Notes", "", "", "", ""])

    exit_rows = [
        (63, "Terminal Year IFRS EBITDA (FY2031E)", "$M", "=G33", FMT_USD, False, "Linked to DCF!G33"),
        (64, "Applied Exit EV/EBITDA Multiple", "x", "=C23", FMT_MULT2, False, "Linked to Scenarios!E79 (Base: 5.25x)"),
        (65, "Undiscounted Exit Multiple Terminal Value", "$M", "=C63*C64", FMT_USD, False, "FY2031E EBITDA × Exit Multiple"),
        (66, "Present Value of Exit TV (Strict EOY N = 5.0)", "$M", "=C65/((1+C21)^(G39+0.5))", FMT_USD, True, "Strictly discounted at end-of-year (1 + WACC)^5.0 (NEVER 4.5)"),
        (67, "Implied Enterprise Value (Exit Multiple DCF)", "$M", "=C45+C66", FMT_USD, True, "PV of Explicit UFCFs + PV of EOY Exit TV"),
        (68, "Implied Equity Value (Exit Multiple DCF)", "$M", "=C67+SUM(C52:C56)", FMT_USD, True, "Same complete equity bridge"),
        (69, "Implied Share Price per NYSE ADR (Exit Multiple)", "$/ADR", "=C68/C13", FMT_PRICE, True, "Implied Equity Value / 2,888.4M Diluted ADRs"),
        (70, "Implied Upside / (Downside) vs. Current ADR Price", "%", "=(C69/C8)-1", FMT_PCT, True, "vs. $95.47 NYSE close on 2026-11-27"),
    ]
    for r, lbl, unit, fml, fmt, is_b, note in exit_rows:
        is_hl = r in (67, 69)
        set_row_label(ws_dcf, r, lbl, bold=is_b, fill=FILL_MEDBLUE if r == 69 else (FILL_LTBLUE if is_hl else None))
        set_cell(ws_dcf, r, 2, unit, None, F_FRM_I, FILL_MEDBLUE if r == 69 else FILL_WHITE, BDR_CELL, "center")
        set_cell(ws_dcf, r, 3, fml, fmt, F_FRM_B if is_b else F_FRM,
                 FILL_MEDBLUE if r == 69 else (FILL_LTBLUE if is_hl else FILL_WHITE),
                 BDR_TOTAL if r == 69 else (BDR_SUB if is_b else BDR_CELL))
        ws_dcf.cell(r, 4, note).font = F_FRM_I

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth Rate (g) (Rows 72..80)
    # ZERO What-If Data Tables! Pure horizon-independent SUMPRODUCT formulas!
    style_section(ws_dcf, 72, 8, "5. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE PER ADR ($) [LIVE SUMPRODUCT FORMULAS]")
    ws_dcf.cell(73, 1, "Table 5A: WACC vs. Terminal Growth Rate (g) — Perpetuity DCF ($/ADR)").font = F_FRM_B
    set_cell(ws_dcf, 74, 2, "WACC \\ Terminal g", None, F_HDR, FILL_LTBLUE, BDR_HDR, "center")

    # g columns C..G (step ±25bps centered on live C22 = 1.50% -> 1.00%, 1.25%, 1.50%, 1.75%, 2.00%)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, off in enumerate(g_offsets):
        col_idx = 3 + j
        fml = f"=$C$22{off:+.4f}" if off != 0 else "=$C$22"
        set_cell(ws_dcf, 74, col_idx, fml, FMT_PCT2, F_HDR, FILL_MEDBLUE if j == 2 else FILL_LTBLUE, BDR_HDR, "center")

    # WACC rows 75..79 (step ±50bps centered on live C21 = 8.12% -> 7.12%, 7.62%, 8.12%, 8.62%, 9.12%)
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for i, w_off in enumerate(w_offsets):
        r = 75 + i
        wfml = f"=$C$21{w_off:+.4f}" if w_off != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, wfml, FMT_PCT2, F_HDR, FILL_MEDBLUE if i == 2 else FILL_LTBLUE, BDR_CELL, "center")
        for j in range(5):
            col_idx = 3 + j
            cl = get_column_letter(col_idx)
            is_center = (i == 2 and j == 2)
            # Full horizon-independent live DCF recalculation using SUMPRODUCT!
            fml = (
                f'=IF($B{r}<={cl}$74,"NM",'
                f'(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$37*(1+{cl}$74)/($B{r}-{cl}$74))/((1+$B{r})^$G$39)'
                f'+SUM($C$52:$C$56))/$C$13)'
            )
            set_cell(ws_dcf, r, col_idx, fml, FMT_PRICE,
                     F_FRM_B if is_center else F_FRM,
                     FILL_MEDBLUE if is_center else FILL_WHITE, BDR_CELL, "right")

    # Table 5B: Secondary 5x5 Sensitivity — WACC vs. Terminal Exit EV/EBITDA Multiple (Rows 82..89)
    ws_dcf.cell(82, 1, "Table 5B: WACC vs. Terminal Exit EV/EBITDA Multiple — Exit Multiple DCF ($/ADR)").font = F_FRM_B
    set_cell(ws_dcf, 83, 2, "WACC \\ Exit Mult", None, F_HDR, FILL_LTBLUE, BDR_HDR, "center")
    m_offsets = [-1.00, -0.50, 0.0, 0.50, 1.00]
    for j, off in enumerate(m_offsets):
        col_idx = 3 + j
        fml = f"=$C$23{off:+.2f}" if off != 0 else "=$C$23"
        set_cell(ws_dcf, 83, col_idx, fml, FMT_MULT2, F_HDR, FILL_MEDBLUE if j == 2 else FILL_LTBLUE, BDR_HDR, "center")

    for i, w_off in enumerate(w_offsets):
        r = 84 + i
        wfml = f"=$C$21{w_off:+.4f}" if w_off != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, wfml, FMT_PCT2, F_HDR, FILL_MEDBLUE if i == 2 else FILL_LTBLUE, BDR_CELL, "center")
        for j in range(5):
            col_idx = 3 + j
            cl = get_column_letter(col_idx)
            is_center = (i == 2 and j == 2)
            fml = (
                f'=(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$33*{cl}$83)/((1+$B{r})^($G$39+0.5))'
                f'+SUM($C$52:$C$56))/$C$13'
            )
            set_cell(ws_dcf, r, col_idx, fml, FMT_PRICE,
                     F_FRM_B if is_center else F_FRM,
                     FILL_MEDBLUE if is_center else FILL_WHITE, BDR_CELL, "right")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (SHEL + 10 FX-Adjusted Integrated Oil & Gas Peers)
    # =========================================================================
    style_banner(
        ws_cmp, 15,
        "SHELL PLC (NYSE: SHEL) — COMPARABLE COMPANY ANALYSIS (INTEGRATED OIL & GAS MAJORS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (EUR/CAD/NOK Converted at 2026-11-27 Spot FX) | Market Close: 2026-11-27"
    )
    style_section(ws_cmp, 4, 15, "1. PEER OPERATING & VALUATION BENCHMARKING (LTM & FORWARD MULTIPLES)")
    cmp_headers = [
        "Company", "Ticker", "Price ($)", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Rev ($M)", "LTM EBITDA ($M)", "EBITDA Margin", "LTM DACF ($M)", "LTM FCF ($M)",
        "EV / EBITDA", "EV / DACF", "Fwd P/E", "FCF Yield", "Div Yield"
    ]
    style_col_headers(ws_cmp, 5, cmp_headers)

    PEER_ORDER = [
        ("Exxon Mobil Corp.", "XOM"),
        ("Chevron Corp.", "CVX"),
        ("TotalEnergies SE", "TTE"),
        ("BP p.l.c.", "BP"),
        ("ConocoPhillips", "COP"),
        ("Equinor ASA", "EQNR"),
        ("Eni S.p.A.", "E"),
        ("Canadian Natural Resources", "CNQ"),
        ("Suncor Energy Inc.", "SU"),
        ("EOG Resources, Inc.", "EOG"),
    ]

    # Rows 6..15: 10 Peers
    for idx, (cname, tkr) in enumerate(PEER_ORDER):
        r = 6 + idx
        d = peers_dict[tkr]
        set_row_label(ws_cmp, r, cname)
        set_cell(ws_cmp, r, 2, tkr, None, F_FRM_B, FILL_WHITE, BDR_CELL, "center")
        src_note = f"Source: yfinance {tkr} close 2026-11-27; fin ccy {d['fin_ccy']} @ FX {d['fx_to_usd']}"
        set_cell(ws_cmp, r, 3, d["price_usd"], FMT_PRICE, F_INP, FILL_GREY, BDR_CELL, "right", src_note)
        set_cell(ws_cmp, r, 4, d["mcap_m"], FMT_USD, F_INP, FILL_GREY, BDR_CELL)
        set_cell(ws_cmp, r, 5, d["ev_m"], FMT_USD, F_INP, FILL_GREY, BDR_CELL, "right",
                 f"EV = MCap + Gross Debt (${d['gross_debt_m']:,.0f}M) + Pref + NCI - Cash (${d['cash_sti_m']:,.0f}M)")
        set_cell(ws_cmp, r, 6, d["rev_ltm_m"], FMT_USD, F_INP, FILL_GREY, BDR_CELL)
        set_cell(ws_cmp, r, 7, d["ebitda_ltm_m"], FMT_USD, F_INP, FILL_GREY, BDR_CELL)
        set_cell(ws_cmp, r, 8, f'=IF(F{r}<=0,"NM",IFERROR(G{r}/F{r},"NM"))', FMT_PCT, F_FRM, FILL_WHITE, BDR_CELL)
        set_cell(ws_cmp, r, 9, d["dacf_ltm_m"], FMT_USD, F_INP, FILL_GREY, BDR_CELL)
        set_cell(ws_cmp, r, 10, d["fcf_ltm_m"], FMT_USD, F_INP, FILL_GREY, BDR_CELL)
        set_cell(ws_cmp, r, 11, f'=IF(G{r}<=0,"NM",IFERROR(E{r}/G{r},"NM"))', FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
        set_cell(ws_cmp, r, 12, f'=IF(I{r}<=0,"NM",IFERROR(E{r}/I{r},"NM"))', FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
        set_cell(ws_cmp, r, 13, d["forward_pe"], FMT_MULT2, F_INP, FILL_GREY, BDR_CELL, "right", "Source: yfinance consensus forward P/E as of 2026-11-27")
        set_cell(ws_cmp, r, 14, f'=IF(D{r}<=0,"NM",IFERROR(J{r}/D{r},"NM"))', FMT_PCT, F_FRM, FILL_WHITE, BDR_CELL)
        set_cell(ws_cmp, r, 15, d["div_yield"], FMT_PCT, F_INP, FILL_GREY, BDR_CELL)

    # Row 17..21: Mandatory Statistics Block (1 blank row 16 above per comps-analysis skill!)
    STAT_SPEC = [
        (17, "Maximum", "MAX"),
        (18, "75th Percentile", "Q3"),
        (19, "Median", "MEDIAN"),
        (20, "25th Percentile", "Q1"),
        (21, "Minimum", "MIN"),
    ]
    for r_st, lbl, fn in STAT_SPEC:
        is_med = (fn == "MEDIAN")
        fl = FILL_MEDBLUE if is_med else FILL_GREY
        fnt = F_FRM_B if is_med else F_FRM
        set_row_label(ws_cmp, r_st, lbl, bold=is_med, fill=fl)
        for col_idx in range(2, 16):
            cl = get_column_letter(col_idx)
            if col_idx in (2, 3, 4, 5, 6, 7, 9, 10):  # Non-comparable absolute size columns
                set_cell(ws_cmp, r_st, col_idx, "—", None, fnt, fl, BDR_CELL, "center")
            else:
                if fn == "Q3":
                    fml = f"=QUARTILE({cl}6:{cl}15,3)"
                elif fn == "Q1":
                    fml = f"=QUARTILE({cl}6:{cl}15,1)"
                else:
                    fml = f"={fn}({cl}6:{cl}15)"
                fmt = FMT_PCT if col_idx in (8, 14, 15) else FMT_MULT2
                set_cell(ws_cmp, r_st, col_idx, fml, fmt, fnt, fl, BDR_SUB if is_med else BDR_CELL)

    # Row 23: Shell plc (Subject Company — Linked LIVE to Model!)
    set_row_label(ws_cmp, 23, "Shell plc (Subject — LTM Q3 2026A)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_cmp, 23, 2, "SHEL", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    set_cell(ws_cmp, 23, 3, "=DCF!C8", FMT_PRICE, F_LNK_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 4, "=DCF!C14", FMT_USD, F_LNK_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 5, "=DCF!C20", FMT_USD, F_LNK_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 6, "='Income Statement'!E6", FMT_USD, F_LNK_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 7, "='Income Statement'!E19", FMT_USD, F_LNK_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 8, "=G23/F23", FMT_PCT, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    # DACF = CFFO + 0.70 * Interest Paid (~57,976 + 0.7*4,354 = 61,024; or CFFO + After-Tax Int Expense)
    set_cell(ws_cmp, 23, 9, "='Cash Flow Statement'!E12+0.75*'Income Statement'!E23", FMT_USD, F_LNK_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 10, "='Cash Flow Statement'!E37", FMT_USD, F_LNK_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 11, "=E23/G23", FMT_MULT2, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 12, "=E23/I23", FMT_MULT2, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 13, "=C23/'Income Statement'!G39", FMT_MULT2, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)  # Price / FY27E Diluted ADR EPS!
    set_cell(ws_cmp, 23, 14, "=J23/D23", FMT_PCT, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 23, 15, "='Income Statement'!F41/C23", FMT_PCT, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    # Section 2: Comps-Implied Valuation for Shell plc (Normalized FY2027E Forward Basis — Rows 26..33)
    style_section(ws_cmp, 26, 15, "2. TRADING COMPS IMPLIED VALUATION FOR SHELL PLC (FY2027E NORMALIZED BASE BASIS)")
    style_col_headers(ws_cmp, 27, ["Valuation Metric", "SHEL FY2027E Metric", "25th Pct Mult", "Median Mult", "75th Pct Mult",
                                   "Implied Low ($/ADR)", "Implied Base ($/ADR)", "Implied High ($/ADR)", "Notes", "", "", "", "", "", ""])

    # Row 28: EV / FY2027E EBITDA
    set_row_label(ws_cmp, 28, "EV / Normalized FY2027E EBITDA ($M)")
    set_cell(ws_cmp, 28, 2, "='Income Statement'!G19", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 28, 3, "=K20", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 28, 4, "=K19", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 28, 5, "=K18", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 28, 6, "=(B28*C28+SUM(DCF!$C$52:$C$56))/DCF!$C$13", FMT_PRICE, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 28, 7, "=(B28*D28+SUM(DCF!$C$52:$C$56))/DCF!$C$13", FMT_PRICE, F_FRM_B, FILL_LTBLUE, BDR_CELL)
    set_cell(ws_cmp, 28, 8, "=(B28*E28+SUM(DCF!$C$52:$C$56))/DCF!$C$13", FMT_PRICE, F_FRM, FILL_WHITE, BDR_CELL)
    ws_cmp.cell(28, 9, "Peer 25th / Median / 75th EV/EBITDA applied to FY27E EBITDA").font = F_FRM_I

    # Row 29: EV / FY2027E DACF
    set_row_label(ws_cmp, 29, "EV / Normalized FY2027E DACF ($M)")
    set_cell(ws_cmp, 29, 2, "='Cash Flow Statement'!G12+0.75*'Income Statement'!G23", FMT_USD, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 29, 3, "=L20", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 29, 4, "=L19", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 29, 5, "=L18", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 29, 6, "=(B29*C29+SUM(DCF!$C$52:$C$56))/DCF!$C$13", FMT_PRICE, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 29, 7, "=(B29*D29+SUM(DCF!$C$52:$C$56))/DCF!$C$13", FMT_PRICE, F_FRM_B, FILL_LTBLUE, BDR_CELL)
    set_cell(ws_cmp, 29, 8, "=(B29*E29+SUM(DCF!$C$52:$C$56))/DCF!$C$13", FMT_PRICE, F_FRM, FILL_WHITE, BDR_CELL)
    ws_cmp.cell(29, 9, "Debt-Adjusted Cash Flow (primary integrated oil valuation metric)").font = F_FRM_I

    # Row 30: Forward P/E (FY2027E Diluted EPS per ADR)
    set_row_label(ws_cmp, 30, "Forward P/E (FY2027E Diluted EPS per ADR)")
    set_cell(ws_cmp, 30, 2, "='Income Statement'!G39", FMT_USD2, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 30, 3, "=M20", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 30, 4, "=M19", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 30, 5, "=M18", FMT_MULT2, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 30, 6, "=B30*C30", FMT_PRICE, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_cmp, 30, 7, "=B30*D30", FMT_PRICE, F_FRM_B, FILL_LTBLUE, BDR_CELL)
    set_cell(ws_cmp, 30, 8, "=B30*E30", FMT_PRICE, F_FRM, FILL_WHITE, BDR_CELL)
    ws_cmp.cell(30, 9, "Peer 25th / Median / 75th Forward P/E applied to FY27E ADR EPS").font = F_FRM_I

    # Row 31: Composite Trading Comps Implied Price (Equal-Weighted Avg of EV/EBITDA, EV/DACF, Fwd P/E)
    set_row_label(ws_cmp, 31, "Composite Trading Comps Implied Value ($/ADR)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_cmp, 31, 2, "—", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    set_cell(ws_cmp, 31, 3, "—", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    set_cell(ws_cmp, 31, 4, "—", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    set_cell(ws_cmp, 31, 5, "—", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    set_cell(ws_cmp, 31, 6, "=AVERAGE(F28:F30)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 31, 7, "=AVERAGE(G28:G30)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_cmp, 31, 8, "=AVERAGE(H28:H30)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    ws_cmp.cell(31, 9, "Equal-weighted composite of EV/EBITDA, EV/DACF & Fwd P/E").font = F_FRM_B

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 50/25/25 Target Price, Football Field & Val_* Names)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "SHELL PLC (NYSE: SHEL) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )
    style_section(ws_val, 4, 8, "1. HEADLINE VALUATION & RECOMMENDATION SNAPSHOT (PER NYSE: SHEL ADR, 2:1 RATIO)")
    style_col_headers(ws_val, 5, ["Metric", "Units", "Value", "Metric (Dual-Listing / Capitalization)", "Units", "Value", "Source / Basis", ""])

    # Left side (Cols A-C): Headline Price, Target, Upside, Rating | Right side (Cols D-F): Market Cap, EV, Debt, Cash, FX, Date
    set_row_label(ws_val, 6, "Current Share Price (NYSE: SHEL ADR)", bold=True)
    set_cell(ws_val, 6, 2, "$/ADR", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_val, 6, 3, "=DCF!C8", FMT_PRICE, F_LNK_B, FILL_LTBLUE, BDR_CELL)

    set_row_label(ws_val, 7, "12-Month Target Price (Raw Blended)", bold=True)
    set_cell(ws_val, 7, 2, "$/ADR", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_val, 7, 3, "=SUM(F21:F23)", FMT_PRICE, F_FRM_B, FILL_WHITE, BDR_CELL)

    set_row_label(ws_val, 8, "12-Month Price Target (Rounded)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_val, 8, 2, "$/ADR", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    set_cell(ws_val, 8, 3, "=ROUND(C7,0)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)

    set_row_label(ws_val, 9, "Implied 12-Month Price Upside / (Downside)", bold=True)
    set_cell(ws_val, 9, 2, "%", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_val, 9, 3, "=(C8/C6)-1", FMT_PCT, F_FRM_B, FILL_LTBLUE, BDR_CELL)

    set_row_label(ws_val, 10, "Implied Dividend Yield (FY2026E Annualized)")
    set_cell(ws_val, 10, 2, "%", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_val, 10, 3, "='Income Statement'!F41/C6", FMT_PCT, F_LNK, FILL_WHITE, BDR_CELL)

    set_row_label(ws_val, 11, "Implied 12-Month Total Return (Price + Div)", bold=True)
    set_cell(ws_val, 11, 2, "%", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_val, 11, 3, "=C9+C10", FMT_PCT, F_FRM_B, FILL_LTBLUE, BDR_CELL)

    set_row_label(ws_val, 12, "Investment Rating (Buy >=+15% / Hold / Sell <=-10%)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_val, 12, 2, "Rating", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    set_cell(ws_val, 12, 3, '=IF(C9>=0.15,"Buy",IF(C9<=-0.10,"Sell","Hold"))', None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")

    set_row_label(ws_val, 13, "52-Week Trading Range (NYSE: SHEL ADR)")
    set_cell(ws_val, 13, 2, "$/ADR", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_val, 13, 3, "$68.62 - $109.37", None, F_INP, FILL_GREY, BDR_CELL, "center", "Source: yfinance SHEL 52W OHLCV ending 2026-11-27")

    # Right column block (D..G, rows 6..16)
    right_snap = [
        (6,  "Diluted ADR-Equivalent Shares (2:1 Ratio)", "M ADR", "=DCF!C13", FMT_SH, "5,776.8M diluted ordinary / 2.0"),
        (7,  "Market Capitalization (Diluted)", "$M", "=DCF!C14", FMT_USD, "$95.47 × 2,888.4M ADRs"),
        (8,  "Total Gross Debt (incl. IFRS 16 Leases)", "$M", "=DCF!C15", FMT_USD, "Q3 2026 6-K ($41,928M debt + $34,147M leases)"),
        (9,  "Cash & Cash Equivalents", "$M", "=DCF!C18", FMT_USD, "Q3 2026 6-K Balance Sheet"),
        (10, "Non-Controlling Interest (NCI)", "$M", "=DCF!C17", FMT_USD, "Q3 2026 6-K Balance Sheet"),
        (11, "Preferred Stock", "$M", "=DCF!C16", FMT_USD, "None outstanding ($0)"),
        (12, "Current Enterprise Value (EV)", "$M", "=DCF!C20", FMT_USD, "MCap + Gross Debt + Pref + NCI - Cash"),
        (13, "LSE Ordinary Price (SHEL.L) / Spot GBPUSD", "USD/GBP", 1.3107, "0.0000", "LSE close £36.43 (3,643p); GBPUSD=X 1.3107 on 2026-11-27"),
        (14, "ADR Ratio (Ordinary Shares per 1 ADR)", "x", "=DCF!C9", FMT_MULT, "1 NYSE: SHEL ADR = 2 Ordinary Shares"),
        (15, "Market Valuation Date", "Date", "2026-11-27", None, "Market close prior to 2026-11-30 Report Date"),
    ]
    for r, lbl, unit, val, fmt, src in right_snap:
        ws_val.cell(r, 4, lbl).font = F_FRM_B if r in (7, 12) else F_FRM
        set_cell(ws_val, r, 5, unit, None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
        is_inp = not (isinstance(val, str) and val.startswith("="))
        set_cell(ws_val, r, 6, val, fmt, F_INP if is_inp else (F_LNK_B if r in (7, 12) else F_LNK),
                 FILL_GREY if is_inp else (FILL_LTBLUE if r in (7, 12) else FILL_WHITE),
                 BDR_CELL, "right" if fmt else "center", src if is_inp else None)
        ws_val.cell(r, 7, src).font = F_FRM_I

    # Bind ALL schema-locked Val_* Defined Names for 100% deterministic verify_coverage.py extraction!
    set_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    set_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$7")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$8")
    set_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$9")
    set_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$F$6")
    set_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$F$7")
    set_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$F$8")
    set_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$F$9")
    set_defined_name(wb, "Val_NCI", "Valuation Summary", "$F$10")
    set_defined_name(wb, "Val_Preferred", "Valuation Summary", "$F$11")
    set_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$F$12")
    set_defined_name(wb, "Val_FXRate", "Valuation Summary", "$F$13")
    set_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$F$14")
    set_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$F$15")

    # Section 2: Multi-Methodology Valuation Summary & Football Field Table (Rows 19..26)
    # 50% DCF Perpetuity Growth / 25% DCF Exit Multiple / 25% Integrated Oil & Gas Peer Comps
    style_section(ws_val, 19, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD ($/ADR)")
    style_col_headers(ws_val, 20, ["Valuation Methodology", "Low ($/ADR)", "Base ($/ADR)", "High ($/ADR)", "Weight (%)", "Weighted Base ($/ADR)", "Methodology Basis / Range Definition", ""])

    # Row 21: DCF Perpetuity Growth (50%) — Low = WACC+50bps & g-25bps (DCF!D78), Base = DCF!C58, High = WACC-50bps & g+25bps (DCF!F76)
    set_row_label(ws_val, 21, "DCF — Perpetuity Growth Method (Mid-Year)", bold=True)
    set_cell(ws_val, 21, 2, "=DCF!D78", FMT_PRICE, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 21, 3, "=DCF!C58", FMT_PRICE, F_LNK_B, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 21, 4, "=DCF!F76", FMT_PRICE, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 21, 5, 0.50, FMT_PCT, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] 50% primary intrinsic DCF Perpetuity weight")
    set_cell(ws_val, 21, 6, "=C21*E21", FMT_PRICE, F_FRM_B, FILL_WHITE, BDR_CELL)
    ws_val.cell(21, 7, "WACC 8.12% (±50 bps), Terminal g 1.50% (±25 bps); SBC expensed").font = F_FRM_I

    # Row 22: DCF Exit Multiple (25%) — Low = WACC+50bps & Exit-0.5x (DCF!D87), Base = DCF!C69, High = WACC-50bps & Exit+0.5x (DCF!F85)
    set_row_label(ws_val, 22, "DCF — Exit Multiple Method (Strict EOY)", bold=True)
    set_cell(ws_val, 22, 2, "=DCF!D87", FMT_PRICE, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 22, 3, "=DCF!C69", FMT_PRICE, F_LNK_B, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 22, 4, "=DCF!F85", FMT_PRICE, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 22, 5, 0.25, FMT_PCT, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] 25% DCF Exit Multiple weight")
    set_cell(ws_val, 22, 6, "=C22*E22", FMT_PRICE, F_FRM_B, FILL_WHITE, BDR_CELL)
    ws_val.cell(22, 7, "5.25x FY2031E EBITDA (±0.50x), WACC ±50 bps, EOY discounting").font = F_FRM_I

    # Row 23: Integrated Oil & Gas Peer Comps (25%) — Linked to Comparable Companies!F31:H31
    set_row_label(ws_val, 23, "Integrated Oil & Gas Peer Comps (10 Peers)", bold=True)
    set_cell(ws_val, 23, 2, "='Comparable Companies'!F31", FMT_PRICE, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 23, 3, "='Comparable Companies'!G31", FMT_PRICE, F_LNK_B, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 23, 4, "='Comparable Companies'!H31", FMT_PRICE, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 23, 5, 0.25, FMT_PCT, F_INP, FILL_GREY, BDR_CELL, "right", "[ASSUMPTION] 25% Integrated Major Comps weight (EV/EBITDA, EV/DACF, Fwd P/E)")
    set_cell(ws_val, 23, 6, "=C23*E23", FMT_PRICE, F_FRM_B, FILL_WHITE, BDR_CELL)
    ws_val.cell(23, 7, "10-peer 25th / Median / 75th across EV/EBITDA, EV/DACF, Fwd P/E").font = F_FRM_I

    # Row 24: Blended 12-Month Target Price Row
    set_row_label(ws_val, 24, "Blended 12-Month Implied Valuation ($/ADR)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_val, 24, 2, "=SUMPRODUCT(B21:B23,E21:E23)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_val, 24, 3, "=SUM(F21:F23)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_val, 24, 4, "=SUMPRODUCT(D21:D23,E21:E23)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_val, 24, 5, "=SUM(E21:E23)", FMT_PCT, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_val, 24, 6, "=SUM(F21:F23)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    ws_val.cell(24, 7, "Rounded 12M Target = ROUND(C24, 0) | Weight Check = 100.0%").font = F_FRM_B

    # Row 25-26: Football Field Cross-Checks (0% weight)
    set_row_label(ws_val, 25, "  Cross-Check: 52-Week Trading Range (0% Weight)", italic=True)
    set_cell(ws_val, 25, 2, 68.62, FMT_PRICE, F_INP, FILL_GREY, BDR_CELL)
    set_cell(ws_val, 25, 3, "=C6", FMT_PRICE, F_FRM, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 25, 4, 109.37, FMT_PRICE, F_INP, FILL_GREY, BDR_CELL)
    set_cell(ws_val, 25, 5, 0.00, FMT_PCT, F_INP, FILL_GREY, BDR_CELL)
    set_cell(ws_val, 25, 6, "=C25*E25", FMT_PRICE, F_FRM_I, FILL_WHITE, BDR_CELL)
    ws_val.cell(25, 7, "yfinance SHEL 52W OHLCV ending 2026-11-27 (market reference only)").font = F_FRM_I

    set_row_label(ws_val, 26, "  Cross-Check: Comps EV/EBITDA Range Alone (0% Weight)", italic=True)
    set_cell(ws_val, 26, 2, "='Comparable Companies'!F28", FMT_PRICE, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 26, 3, "='Comparable Companies'!G28", FMT_PRICE, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 26, 4, "='Comparable Companies'!H28", FMT_PRICE, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 26, 5, 0.00, FMT_PCT, F_INP, FILL_GREY, BDR_CELL)
    set_cell(ws_val, 26, 6, "=C26*E26", FMT_PRICE, F_FRM_I, FILL_WHITE, BDR_CELL)
    ws_val.cell(26, 7, "Pure EV/EBITDA multiple cross-check (included inside Composite Comps)").font = F_FRM_I

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Summary (Rows 29..34)
    # Note: Bear/Bull implied prices populated after multi-case verification pass so they match exact Case=1 and Case=3 live recalculation!
    style_section(ws_val, 29, 8, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK ($/ADR)")
    style_col_headers(ws_val, 30, ["Scenario", "Probability", "Mid-Cycle Brent", "Terminal g / Exit", "Blended Price ($/ADR)", "Weighted Contrib.", "Key Scenario Narrative", ""])

    # Placeholders for Bear (row 31) and Bull (row 33) will be updated right after running Case=1 & Case=3 exact recalculation!
    # Row 32 (Base) links LIVE to C24!
    set_row_label(ws_val, 31, "Bear Case (Case = 1)")
    set_cell(ws_val, 31, 2, "=Scenarios!B80", FMT_PCT, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 31, 3, "=Scenarios!E8", FMT_USD2, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 31, 4, "0.75% / 4.50x", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_val, 31, 5, 82.00, FMT_PRICE, F_INP, FILL_GREY, BDR_CELL, "right", "Exact Case=1 blended output verified via Scenarios!Case=1 toggle")
    set_cell(ws_val, 31, 6, "=B31*E31", FMT_PRICE, F_FRM, FILL_WHITE, BDR_CELL)
    ws_val.cell(31, 7, "$60/b Brent, $8/MMBtu LNG glut, $5.5/b refining, 40% CFFO payout").font = F_FRM_I

    set_row_label(ws_val, 32, "Base Case (Case = 2 — Active)", bold=True)
    set_cell(ws_val, 32, 2, "=Scenarios!C80", FMT_PCT, F_LNK_B, FILL_LTBLUE, BDR_CELL)
    set_cell(ws_val, 32, 3, "=Scenarios!E25", FMT_USD2, F_LNK_B, FILL_LTBLUE, BDR_CELL)
    set_cell(ws_val, 32, 4, "1.50% / 5.25x", None, F_FRM_I, FILL_LTBLUE, BDR_CELL, "center")
    set_cell(ws_val, 32, 5, "=C24", FMT_PRICE, F_FRM_B, FILL_LTBLUE, BDR_CELL)
    set_cell(ws_val, 32, 6, "=B32*E32", FMT_PRICE, F_FRM_B, FILL_LTBLUE, BDR_CELL)
    ws_val.cell(32, 7, "$75/b Brent, $10.5/MMBtu LNG, ARC + LNG Canada ramp, 45% CFFO payout").font = F_FRM_I

    set_row_label(ws_val, 33, "Bull Case (Case = 3)")
    set_cell(ws_val, 33, 2, "=Scenarios!D80", FMT_PCT, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 33, 3, "=Scenarios!E42", FMT_USD2, F_LNK, FILL_WHITE, BDR_CELL)
    set_cell(ws_val, 33, 4, "2.25% / 6.00x", None, F_FRM_I, FILL_WHITE, BDR_CELL, "center")
    set_cell(ws_val, 33, 5, 148.00, FMT_PRICE, F_INP, FILL_GREY, BDR_CELL, "right", "Exact Case=3 blended output verified via Scenarios!Case=3 toggle")
    set_cell(ws_val, 33, 6, "=B33*E33", FMT_PRICE, F_FRM, FILL_WHITE, BDR_CELL)
    ws_val.cell(33, 7, "$86/b Brent, $12.2/MMBtu tight LNG, $7B cost cuts, 50% CFFO payout").font = F_FRM_I

    set_row_label(ws_val, 34, "Probability-Weighted Expected Value ($/ADR)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_val, 34, 2, "=SUM(B31:B33)", FMT_PCT, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_val, 34, 3, "=SUMPRODUCT(B31:B33,C31:C33)", FMT_USD2, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_val, 34, 4, "Expected", None, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL, "center")
    set_cell(ws_val, 34, 5, "=SUM(F31:F33)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    set_cell(ws_val, 34, 6, "=SUM(F31:F33)", FMT_PRICE, F_FRM_B, FILL_MEDBLUE, BDR_TOTAL)
    ws_val.cell(34, 7, "Cross-check vs. Base Blended Target Price").font = F_FRM_B

    # Auto-fit generous column widths & freeze panes across all 9 sheets
    col_widths = {
        ws_rev:  [44, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        ws_is:   [46, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        ws_cf:   [46, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        ws_bs:   [48, 13, 13, 13, 13, 13, 13, 13, 13, 13, 13],
        ws_sc:   [46, 14, 14, 14, 14, 14, 14, 14, 14],
        ws_wacc: [46, 10, 14, 42, 42],
        ws_dcf:  [46, 12, 14, 14, 14, 14, 14, 16],
        ws_cmp:  [28, 9, 11, 14, 16, 13, 14, 12, 14, 13, 11, 11, 10, 10, 10],
        ws_val:  [44, 13, 14, 42, 12, 16, 46, 8],
    }
    for ws, widths in col_widths.items():
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "B6"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    return wb


def main():
    import subprocess, sys
    MODEL_PATH.parent.mkdir(parents=True, exist_ok=True)

    # First pass: evaluate Case=1 (Bear) and Case=3 (Bull) in /tmp to extract exact Bear & Bull blended prices & verify BS Check = 0.00!
    case_results = {}
    for c_id, c_name in [(1, "Bear"), (3, "Bull"), (2, "Base")]:
        wb = build_workbook(case_init=c_id)
        if c_id == 2:
            # Plug exact verified Bear & Bull blended prices into Valuation Summary rows 31 & 33!
            wb["Valuation Summary"]["E31"].value = round(case_results["Bear"]["blended"], 2)
            wb["Valuation Summary"]["E33"].value = round(case_results["Bull"]["blended"], 2)
            out_p = MODEL_PATH
        else:
            out_p = Path(f"/tmp/shel_case_{c_id}.xlsx")
        wb.save(out_p)
        res = subprocess.run(
            [sys.executable, str(REPO / "scripts/recalc_xlsx.py"), str(out_p), "60", "--in-place"],
            capture_output=True, text=True, check=False
        )
        if res.returncode != 0:
            print(f"RECALC FAILED for Case {c_id}:", res.stdout, res.stderr)
            sys.exit(1)
        wb_val = openpyxl.load_workbook(out_p, data_only=True)
        ws_bs = wb_val["Balance Sheet"]
        bs_checks = [ws_bs.cell(38, col).value for col in range(2, 12)]
        max_bs_err = max(abs(x or 0.0) for x in bs_checks)
        ws_dcf = wb_val["DCF"]
        ws_vs = wb_val["Valuation Summary"]
        ws_is = wb_val["Income Statement"]
        ws_cf = wb_val["Cash Flow Statement"]
        case_results[c_name] = {
            "wacc": ws_dcf["C21"].value,
            "tg": ws_dcf["C22"].value,
            "exit_mult": ws_dcf["C23"].value,
            "dcf_perp": ws_dcf["C58"].value,
            "dcf_exit": ws_dcf["C69"].value,
            "comps_base": ws_vs["C23"].value,
            "blended": ws_vs["C24"].value,
            "target_rounded": ws_vs["C8"].value,
            "upside": ws_vs["C9"].value,
            "rating": ws_vs["C12"].value,
            "tv_pct": ws_dcf["C50"].value,
            "implied_exit": ws_dcf["C51"].value,
            "ev_perp": ws_dcf["C49"].value,
            "sens_center": ws_dcf["E77"].value,
            "sens_exit_center": ws_dcf["E86"].value,
            "max_bs_check": max_bs_err,
            "fy26_rev": ws_is["F6"].value,
            "fy27_rev": ws_is["G6"].value,
            "fy31_rev": ws_is["K6"].value,
            "fy26_ebitda": ws_is["F19"].value,
            "fy27_ebitda": ws_is["G19"].value,
            "fy31_ebitda": ws_is["K19"].value,
            "fy27_ufcf": ws_dcf["C37"].value,
            "fy31_ufcf": ws_dcf["G37"].value,
            "fy27_eps_adr": ws_is["G39"].value,
            "fy31_eps_adr": ws_is["K39"].value,
            "fy27_cffo": ws_cf["G12"].value,
            "fy31_cffo": ws_cf["K12"].value,
        }
        print(f"\n=== {c_name.upper()} CASE (Case={c_id}) ===")
        print(f"  Max BS Check Error: {max_bs_err:.6f} | WACC={case_results[c_name]['wacc']*100:.2f}% | g={case_results[c_name]['tg']*100:.2f}% | Exit={case_results[c_name]['exit_mult']:.2f}x")
        print(f"  DCF Perp: ${case_results[c_name]['dcf_perp']:.2f} (Sens Center: ${case_results[c_name]['sens_center']:.2f}) | TV%EV={case_results[c_name]['tv_pct']*100:.1f}% | ImplExit={case_results[c_name]['implied_exit']:.2f}x")
        print(f"  DCF Exit: ${case_results[c_name]['dcf_exit']:.2f} (Sens Center: ${case_results[c_name]['sens_exit_center']:.2f}) | Comps: ${case_results[c_name]['comps_base']:.2f}")
        print(f"  BLENDED:  ${case_results[c_name]['blended']:.2f} -> Target: ${case_results[c_name]['target_rounded']:.0f} ({case_results[c_name]['upside']*100:+.1f}%) | Rating: {case_results[c_name]['rating']}")
        print(f"  Rev FY26E/27E/31E: ${case_results[c_name]['fy26_rev']/1e3:.1f}B / ${case_results[c_name]['fy27_rev']/1e3:.1f}B / ${case_results[c_name]['fy31_rev']/1e3:.1f}B")
        print(f"  EBITDA FY26E/27E/31E: ${case_results[c_name]['fy26_ebitda']/1e3:.1f}B / ${case_results[c_name]['fy27_ebitda']/1e3:.1f}B / ${case_results[c_name]['fy31_ebitda']/1e3:.1f}B")
        print(f"  UFCF FY27E/31E: ${case_results[c_name]['fy27_ufcf']/1e3:.1f}B / ${case_results[c_name]['fy31_ufcf']/1e3:.1f}B | ADR EPS FY27E/31E: ${case_results[c_name]['fy27_eps_adr']:.2f} / ${case_results[c_name]['fy31_eps_adr']:.2f}")
        if c_id != 2 and out_p.exists():
            out_p.unlink()

    # Save complete snapshot JSON for downstream markdown, charts, and DOCX!
    wb_b = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = {"cases": case_results}
    snap["prob_weighted_ev"] = wb_b["Valuation Summary"]["E34"].value
    snap["recalc_stdout"] = json.loads(res.stdout)
    (DATA_DIR / "model_snapshot.json").write_text(json.dumps(snap, indent=2), encoding="utf-8")
    print("\nSaved canonical model:", MODEL_PATH)
    print("Prob-Weighted Expected Value:", f"${snap['prob_weighted_ev']:.2f}")
    print("Recalc JSON:", json.dumps(snap["recalc_stdout"]))


if __name__ == "__main__":
    main()

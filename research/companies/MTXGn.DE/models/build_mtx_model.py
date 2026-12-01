#!/usr/bin/env python3
"""
Build institutional 9-tab integrated 3-Statement + Valuation Financial Model
for MTU Aero Engines AG (XETRA: MTX.DE | Workspace Ticker: MTXGn.DE).

IFRS in EUR Millions (except per-share data and shares in millions).
Report Date: 2026-11-30 | Market Close: 2026-11-27 (€353.90).
EOY Discounting (t = 1..5, TV at t = 5.0), Gross-Capitalization EUR WACC (E + D + P).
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/MTXGn.DE")
DATA_DIR = BASE_DIR / "data"
MODEL_PATH = BASE_DIR / "models" / "MTXGn.DE_Financial_Model_2026-11-30.xlsx"

# Institutional Color Palette (per .agents/rules/financial-modeling.md)
NAVY_HEX = "1F4E79"
LIGHT_BLUE_HEX = "D9E1F2"
MED_BLUE_HEX = "BDD7EE"
LIGHT_GREY_HEX = "F2F2F2"
WHITE_HEX = "FFFFFF"

FILL_NAVY = PatternFill("solid", fgColor=NAVY_HEX)
FILL_COL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE_HEX)
FILL_TOTAL = PatternFill("solid", fgColor=MED_BLUE_HEX)
FILL_INPUT = PatternFill("solid", fgColor=LIGHT_GREY_HEX)
FILL_WHITE = PatternFill("solid", fgColor=WHITE_HEX)

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_BANNER = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_COL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_LABEL_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LABEL_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORMULA_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
DARK_THIN = Side(border_style="thin", color="1F4E79")
DOUBLE_SIDE = Side(border_style="double", color="1F4E79")

BORDER_DATA = Border(bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
BORDER_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_SIDE)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_EUR_M = '#,##0.0;(#,##0.0);"-"'
FMT_EUR_INT = '#,##0;(#,##0);"-"'
FMT_EUR_SH = '€#,##0.00;(€#,##0.00);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_INT = "#,##0"
FMT_SHARES = "#,##0.000"
FMT_DEC2 = "0.00"
FMT_DEC4 = "0.0000"


def style_banner(ws, row: int, text: str, max_col: int, title: bool = False):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=text)
    cell.fill = FILL_NAVY
    cell.font = F_TITLE if title else F_BANNER
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(2, max_col + 1):
        ws.cell(row=row, column=c).fill = FILL_NAVY
    ws.row_dimensions[row].height = 24 if title else 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 22
    for idx, text in enumerate(headers):
        c = ws.cell(row=row, column=start_col + idx, value=text)
        c.fill = FILL_COL_HDR
        c.font = F_COL_HDR
        c.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center", wrap_text=True)
        c.border = BORDER_SUBTOTAL


def put_val(ws, r: int, c: int, val, *, kind: str = "formula", bold: bool = False,
            italic: bool = False, num_fmt: str | None = None, fill=None, border=None,
            align: str = "right", comment: str | None = None):
    cell = ws.cell(row=r, column=c, value=val)
    if kind == "input":
        cell.font = F_INPUT_BOLD if bold else F_INPUT
        cell.fill = fill if fill is not None else FILL_INPUT
    elif kind == "link":
        cell.font = F_LINK_BOLD if bold else F_LINK
        if fill is not None:
            cell.fill = fill
    elif kind == "label":
        cell.font = F_LABEL_BOLD if bold else (F_LABEL_ITALIC if italic else F_LABEL)
        align = "left"
        if fill is not None:
            cell.fill = fill
    else:
        if bold:
            cell.font = F_FORMULA_BOLD
        elif italic:
            cell.font = F_FORMULA_ITALIC
        else:
            cell.font = F_FORMULA
        if fill is not None:
            cell.fill = fill
    if num_fmt:
        cell.number_format = num_fmt
    if border:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        cell.comment = Comment(comment, "Equity Research")
    return cell


def add_defined_name(wb: Workbook, name: str, sheet_name: str, coord: str):
    q_sheet = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    ref = f"{q_sheet}!{coord}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def set_col_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.views.sheetView[0].showGridLines = True


def build_workbook():
    with open(DATA_DIR / "audited_financials.json") as f:
        aud = json.load(f)
    with open(DATA_DIR / "peer_comps_data.json") as f:
        peer_data = json.load(f)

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
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver table coordinates first so Tabs 1-4 & 7 link cleanly)
    # =========================================================================
    style_banner(ws_scen, 1, "MTU AERO ENGINES AG (XETRA: MTX.DE | MTXGn.DE) — SCENARIO CONTROL & DRIVER ASSUMPTIONS", 9, title=True)
    ws_scen.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | All monetary values in EUR Millions | Report Date: 2026-11-30").font = F_SUBTITLE

    style_banner(ws_scen, 4, "1. ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK-WIDE CONTROL)", 9)
    put_val(ws_scen, 5, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_scen, 5, 2, "Case", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_scen, 5, 3, 2, kind="input", bold=True, num_fmt=FMT_INT, fill=FILL_TOTAL, border=BORDER_BOX,
            comment="[ASSUMPTION] Workbook-wide scenario selector: 1=Bear Case, 2=Base Case, 3=Bull Case.")
    put_val(ws_scen, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True,
            fill=FILL_TOTAL, border=BORDER_BOX, align="center")
    put_val(ws_scen, 5, 5, "Controls Revenue Model, IS, CF, BS & DCF simultaneously", kind="label", italic=True)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["C5"])
    add_defined_name(wb, "Case", "Scenarios", "$C$5")

    # Forecast Driver Blocks: Columns D..H = FY2026E..FY2030E
    # Rows 8-19: Bear Case (Case=1)
    # Rows 21-32: Base Case (Case=2)
    # Rows 34-45: Bull Case (Case=3)
    # Rows 47-58: Active Case (INDEX via Case)
    proj_years = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    driver_specs = [
        # (label, fmt, bear, base, bull, comment)
        ("Commercial OEM Revenue Growth (%)", FMT_PCT,
         [0.010, 0.055, 0.055, 0.050, 0.045],
         [0.027, 0.090, 0.088, 0.080, 0.070],
         [0.045, 0.120, 0.115, 0.105, 0.095],
         "[ASSUMPTION] Commercial OEM (GTF series + V2500/GTF spare parts); Base anchored to 9M26 actuals & CMD high-single-digit 2025-30 CAGR."),
        ("Military OEM Revenue Growth (%)", FMT_PCT,
         [0.090, 0.040, 0.035, 0.030, 0.025],
         [0.132, 0.080, 0.075, 0.068, 0.065],
         [0.160, 0.125, 0.120, 0.110, 0.105],
         "[ASSUMPTION] Military OEM (EJ200, TP400, T408, AeroDesignWorks UAV); Base excludes FCAS upside per Nov 30, 2026 CMD."),
        ("Commercial MRO Revenue Growth (%)", FMT_PCT,
         [0.105, 0.080, 0.070, 0.060, 0.050],
         [0.128, 0.115, 0.098, 0.085, 0.075],
         [0.150, 0.145, 0.125, 0.110, 0.095],
         "[ASSUMPTION] Commercial MRO (GTF + independent MRO + Fort Worth/Jinwan); Base aligned to CMD low-teens 2025-30 organic CAGR."),
        ("OEM Adjusted EBIT Margin (%)", FMT_PCT,
         [0.275, 0.270, 0.268, 0.265, 0.260],
         [0.291, 0.290, 0.290, 0.290, 0.290],
         [0.302, 0.305, 0.308, 0.310, 0.310],
         "[ASSUMPTION] OEM Adj. EBIT Margin; Base reflects CMD 2030 target of 28%-30% (FY25A: 30.4%, 9M26A: 30.3%)."),
        ("Commercial MRO Adjusted EBIT Margin (%)", FMT_PCT,
         [0.074, 0.075, 0.076, 0.078, 0.080],
         [0.080, 0.083, 0.086, 0.089, 0.091],
         [0.084, 0.089, 0.093, 0.097, 0.100],
         "[ASSUMPTION] Commercial MRO Adj. EBIT Margin; Base progresses from 8.0% (9M26A) to 9.1% inside CMD 8.5%-9.5% 2030 target."),
        ("D&A (% of Revenue)", FMT_PCT,
         [0.047, 0.046, 0.045, 0.044, 0.044],
         [0.046, 0.044, 0.043, 0.042, 0.042],
         [0.045, 0.043, 0.042, 0.041, 0.040],
         "[ASSUMPTION] Total D&A (PP&E + intangibles + ROU assets) as % of IFRS revenue (FY25A: 4.7%)."),
        ("Total CapEx — PP&E & Intangibles (% of Revenue)", FMT_PCT,
         [0.056, 0.052, 0.050, 0.048, 0.046],
         [0.054, 0.048, 0.045, 0.043, 0.042],
         [0.052, 0.046, 0.043, 0.041, 0.040],
         "[ASSUMPTION] Total Cash CapEx (net PP&E + capitalized R&D/program intangibles); peaks FY26E on Fort Worth & Munich expansion."),
        ("GTF Powder Metal Cash Outflow (€M, negative)", FMT_EUR_M,
         [-260.0, -75.0, 0.0, 0.0, 0.0],
         [-225.0, 0.0, 0.0, 0.0, 0.0],
         [-200.0, 0.0, 0.0, 0.0, 0.0],
         "Source: MTU CMD & Reuters (2026-11-30) — final ~$250M (~€225M) GTF powder metal cash outflow in FY26E; Base assumes €0 in FY27E+."),
        ("Effective Corporate Tax Rate (%)", FMT_PCT,
         [0.275, 0.275, 0.275, 0.275, 0.275],
         [0.265, 0.265, 0.265, 0.265, 0.265],
         [0.260, 0.260, 0.260, 0.260, 0.260],
         "[ASSUMPTION] Normalized effective tax rate (FY25A IFRS ETR 24.6%; MTU adjusted normalized rate 26%-27% given equity-accounted JV mix)."),
        ("Dividend Payout Ratio (% of Adj. Net Income)", FMT_PCT,
         [0.220, 0.250, 0.280, 0.300, 0.320],
         [0.250, 0.300, 0.350, 0.380, 0.400],
         [0.260, 0.330, 0.380, 0.400, 0.400],
         "Source: MTU CMD (2026-11-30) — progressive return from 20% (FY25A €3.60/sh) to 40% target payout by FY30E."),
    ]
    # Stride = 13 rows per block (1 header + 10 drivers + 1 terminal g + 1 exit multiple)
    # Block starts: Bear=8, Base=22, Bull=36, Active=50
    block_starts = {"Bear": 8, "Base": 22, "Bull": 36}
    tg_vals = {"Bear": 0.0200, "Base": 0.0250, "Bull": 0.0300}
    mult_vals = {"Bear": 11.5, "Base": 14.0, "Bull": 16.0}

    for sc_name, start_r in block_starts.items():
        idx_sc = {"Bear": 0, "Base": 1, "Bull": 2}[sc_name]
        style_col_headers(ws_scen, start_r, [f"{sc_name.upper()} CASE DRIVERS (Case={idx_sc+1})", "Units", "Ref"] + proj_years + ["Notes"])
        for i, (lbl, fmt, bear_v, base_v, bull_v, cmt) in enumerate(driver_specs):
            r = start_r + 1 + i
            vals = [bear_v, base_v, bull_v][idx_sc]
            put_val(ws_scen, r, 1, lbl, kind="label")
            put_val(ws_scen, r, 2, "%" if "%" in lbl else "€M", kind="label", align="center")
            put_val(ws_scen, r, 3, f"{sc_name[0]}{i+1}", kind="label", align="center")
            for j, v in enumerate(vals):
                put_val(ws_scen, r, 4 + j, v, kind="input", num_fmt=fmt, comment=cmt if j == 0 else None)
            put_val(ws_scen, r, 9, cmt[:68] + ("..." if len(cmt) > 68 else ""), kind="label", italic=True)
        # Terminal Growth & Exit Multiple rows
        r_tg = start_r + 11
        put_val(ws_scen, r_tg, 1, f"{sc_name} Case Terminal Growth Rate (g)", kind="label", bold=True)
        put_val(ws_scen, r_tg, 2, "%", kind="label", align="center")
        put_val(ws_scen, r_tg, 3, "g", kind="label", align="center")
        put_val(ws_scen, r_tg, 4, tg_vals[sc_name], kind="input", bold=True, num_fmt=FMT_PCT2,
                comment=f"[ASSUMPTION] {sc_name} perpetuity growth rate (<= long-term Eurozone nominal GDP / German Bund 3.25%).")
        add_defined_name(wb, f"TerminalGrowth_{sc_name}", "Scenarios", f"$D${r_tg}")

        r_em = start_r + 12
        put_val(ws_scen, r_em, 1, f"{sc_name} Case Exit EV/EBITDA Multiple", kind="label", bold=True)
        put_val(ws_scen, r_em, 2, "x", kind="label", align="center")
        put_val(ws_scen, r_em, 3, "Mult", kind="label", align="center")
        put_val(ws_scen, r_em, 4, mult_vals[sc_name], kind="input", bold=True, num_fmt=FMT_MULT,
                comment=f"[ASSUMPTION] {sc_name} terminal exit EV/EBITDA multiple cross-checked vs. aerospace peer median (19.3x).")

    # Active Case Block at Row 50 (live CHOOSE formulas referencing Bear/Base/Bull)
    ACT_START = 50
    style_banner(ws_scen, ACT_START - 1, "2. ACTIVE CASE DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR C5)", 9)
    style_col_headers(ws_scen, ACT_START, ["ACTIVE DRIVERS (LIVE)", "Units", "Active"] + proj_years + ["Link Target"])
    for i, (lbl, fmt, _, _, _, _) in enumerate(driver_specs):
        r_act = ACT_START + 1 + i
        r_b = block_starts["Bear"] + 1 + i
        r_m = block_starts["Base"] + 1 + i
        r_u = block_starts["Bull"] + 1 + i
        put_val(ws_scen, r_act, 1, lbl, kind="label", bold=(i in (0, 2, 3, 4, 7)))
        put_val(ws_scen, r_act, 2, "%" if "%" in lbl else "€M", kind="label", align="center")
        put_val(ws_scen, r_act, 3, "=D5", kind="formula", align="center")
        for j in range(5):
            col_l = get_column_letter(4 + j)
            put_val(ws_scen, r_act, 4 + j, f"=CHOOSE(INT($C$5),{col_l}{r_b},{col_l}{r_m},{col_l}{r_u})",
                    kind="formula", bold=(i in (0, 2, 3, 4, 7)), num_fmt=fmt, fill=FILL_TOTAL if i == 7 else None)
    # Row 61: Active Terminal Growth, Row 62: Active Exit Multiple
    R_ACT_TG = ACT_START + 11  # 61
    R_ACT_EM = ACT_START + 12  # 62
    put_val(ws_scen, R_ACT_TG, 1, "Active Terminal Growth Rate (g)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_scen, R_ACT_TG, 2, "%", kind="label", align="center", fill=FILL_TOTAL)
    put_val(ws_scen, R_ACT_TG, 3, "=D5", kind="formula", align="center", fill=FILL_TOTAL)
    put_val(ws_scen, R_ACT_TG, 4, f"=CHOOSE(INT($C$5),D{block_starts['Bear']+11},D{block_starts['Base']+11},D{block_starts['Bull']+11})",
            kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_TOTAL)
    put_val(ws_scen, R_ACT_EM, 1, "Active Exit EV/EBITDA Multiple", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_scen, R_ACT_EM, 2, "x", kind="label", align="center", fill=FILL_TOTAL)
    put_val(ws_scen, R_ACT_EM, 3, "=D5", kind="formula", align="center", fill=FILL_TOTAL)
    put_val(ws_scen, R_ACT_EM, 4, f"=CHOOSE(INT($C$5),D{block_starts['Bear']+12},D{block_starts['Base']+12},D{block_starts['Bull']+12})",
            kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_TOTAL)

    # Active driver row index map on Scenarios:
    # 51: Comm OEM growth, 52: Mil OEM growth, 53: MRO growth, 54: OEM EBIT margin,
    # 55: MRO EBIT margin, 56: D&A % rev, 57: CapEx % rev, 58: GTF Cash Outflow,
    # 59: Effective Tax Rate, 60: Dividend Payout %, 61: Active TG, 62: Active Exit Mult

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # Columns: B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=LTM 9M26A, G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
    # =========================================================================
    cols_all = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM 9M26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(ws_rev, 1, "MTU AERO ENGINES AG (XETRA: MTX.DE | MTXGn.DE) — SEGMENT & GEOGRAPHIC REVENUE MODEL", 11, title=True)
    ws_rev.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (IFRS & MTU Adjusted Segment Disclosures) | Report Date: 2026-11-30").font = F_SUBTITLE

    style_banner(ws_rev, 4, "A. ADJUSTED REVENUE BY OPERATING SEGMENT & SUB-SEGMENT (EUR M)", 11)
    style_col_headers(ws_rev, 5, ["Line Item (€M)"] + cols_all)

    # Historical Adjusted Segment Revenues (FY22A-FY25A + LTM 9M26A)
    hist_comm = [1335.0, 1675.0, 1919.0, 2260.0, 2240.0]
    hist_mil  = [496.0, 538.0, 612.0, 614.0, 668.0]
    hist_mro  = [3616.0, 4225.0, 5066.0, 5960.0, 6767.0]
    hist_elim = [-117.0, -112.0, -109.0, -117.0, -120.0]  # Exact reconciliation to MTU Total Adjusted Rev: 5330, 6326, 7488, 8717, 9555
    hist_ifrs_adj = [0.0, -963.0, -77.0, 46.0, -32.0]  # Reported IFRS Rev - Adjusted Rev: FY22 0, FY23 -963, FY24 -77, FY25 +46, LTM -32

    # Row 6: Commercial Engine Business (OEM)
    put_val(ws_rev, 6, 1, "Commercial Engine Business (OEM)", kind="label")
    for idx, v in enumerate(hist_comm):
        put_val(ws_rev, 6, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU FY23/FY25 & 9M26 IR Releases (Adjusted Commercial OEM revenue, €M)." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        prev_col_l = "E" if j == 0 else get_column_letter(col - 1)  # FY26E grows off FY25A (col E)
        scen_col_l = get_column_letter(4 + j)
        put_val(ws_rev, 6, col, f"={prev_col_l}6*(1+Scenarios!{scen_col_l}51)", kind="formula", num_fmt=FMT_EUR_M)

    # Row 7: YoY Growth %
    put_val(ws_rev, 7, 1, "   YoY Growth (%)", kind="label", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        pl = "E" if col == 7 else get_column_letter(col - 1)
        if col == 6:
            put_val(ws_rev, 7, col, f"=IFERROR({cl}6/E6-1,0)", kind="formula", italic=True, num_fmt=FMT_PCT)
        else:
            put_val(ws_rev, 7, col, f"=IFERROR({cl}6/{pl}6-1,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Row 8: Military Engine Business (OEM)
    put_val(ws_rev, 8, 1, "Military Engine Business (OEM)", kind="label")
    for idx, v in enumerate(hist_mil):
        put_val(ws_rev, 8, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU FY23/FY25 & 9M26 IR Releases (Military Engine revenue, €M)." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        prev_col_l = "E" if j == 0 else get_column_letter(col - 1)
        scen_col_l = get_column_letter(4 + j)
        put_val(ws_rev, 8, col, f"={prev_col_l}8*(1+Scenarios!{scen_col_l}52)", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_rev, 9, 1, "   YoY Growth (%)", kind="label", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        pl = "E" if col == 7 else get_column_letter(col - 1)
        put_val(ws_rev, 9, col, f"=IFERROR({cl}8/{pl}8-1,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Row 10: Total OEM Business Revenue
    put_val(ws_rev, 10, 1, "Total OEM Business Adjusted Revenue", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 10, col, f"={cl}6+{cl}8", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Row 11: Commercial Maintenance (MRO)
    put_val(ws_rev, 11, 1, "Commercial Maintenance (MRO) Revenue", kind="label")
    for idx, v in enumerate(hist_mro):
        put_val(ws_rev, 11, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU FY23/FY25 & 9M26 IR Releases (Commercial Maintenance MRO revenue, €M)." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        prev_col_l = "E" if j == 0 else get_column_letter(col - 1)
        scen_col_l = get_column_letter(4 + j)
        put_val(ws_rev, 11, col, f"={prev_col_l}11*(1+Scenarios!{scen_col_l}53)", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_rev, 12, 1, "   YoY Growth (%)", kind="label", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        pl = "E" if col == 7 else get_column_letter(col - 1)
        put_val(ws_rev, 12, col, f"=IFERROR({cl}11/{pl}11-1,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Row 13: Consolidation / Intersegment Eliminations
    put_val(ws_rev, 13, 1, "Consolidation / Intersegment Eliminations", kind="label")
    for idx, v in enumerate(hist_elim):
        put_val(ws_rev, 13, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Intersegment eliminations between OEM and Commercial MRO." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        put_val(ws_rev, 13, col, f"=-0.013*({cl}10+{cl}11)", kind="formula", num_fmt=FMT_EUR_M)

    # Row 14: Total Adjusted Revenue
    put_val(ws_rev, 14, 1, "Total Adjusted Revenue", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 14, col, f"={cl}10+{cl}11+{cl}13", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)

    put_val(ws_rev, 15, 1, "   Adjusted Revenue YoY Growth (%)", kind="label", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        pl = "E" if col == 7 else get_column_letter(col - 1)
        put_val(ws_rev, 15, col, f"=IFERROR({cl}14/{pl}14-1,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Row 16: IFRS Special Items (GTF Powder Metal / Consolidation Adj.)
    put_val(ws_rev, 16, 1, "IFRS Special Items (GTF Powder Metal / FX Hedge Adj.)", kind="label")
    for idx, v in enumerate(hist_ifrs_adj):
        put_val(ws_rev, 16, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU FY23/FY25/9M26 IR Releases. FY23 reflects -€963M GTF powder metal revenue accrual." if idx == 1 else None)
    for j in range(5):
        put_val(ws_rev, 16, 7 + j, 0.0, kind="input", num_fmt=FMT_EUR_M,
                comment="[ASSUMPTION] Zero new special revenue accruals projected post-GTF remediation." if j == 0 else None)

    # Row 17: Total Reported IFRS Revenue
    put_val(ws_rev, 17, 1, "Total Reported IFRS Revenue", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 17, col, f"={cl}14+{cl}16", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)

    put_val(ws_rev, 18, 1, "   Reported IFRS Revenue YoY Growth (%)", kind="label", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        pl = "E" if col == 7 else get_column_letter(col - 1)
        put_val(ws_rev, 18, col, f"=IFERROR({cl}17/{pl}17-1,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Section B: Segment Mix % & Adjusted EBIT Build (Rows 20-31)
    style_banner(ws_rev, 20, "B. SEGMENT REVENUE MIX & ADJUSTED EBIT BUILD (EUR M)", 11)
    style_col_headers(ws_rev, 21, ["Segment Profitability & Mix"] + cols_all)

    put_val(ws_rev, 22, 1, "OEM Share of Adjusted Revenue (%)", kind="label")
    put_val(ws_rev, 23, 1, "Commercial MRO Share of Adjusted Revenue (%)", kind="label")
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 22, col, f"=IFERROR({cl}10/({cl}10+{cl}11),0)", kind="formula", num_fmt=FMT_PCT)
        put_val(ws_rev, 23, col, f"=IFERROR({cl}11/({cl}10+{cl}11),0)", kind="formula", num_fmt=FMT_PCT)

    hist_oem_ebit = [387.0, 488.0, 612.0, 873.0, 866.0]  # LTM 9M26 OEM EBIT = 873 + 633 - 640 = 866
    hist_mro_ebit = [268.0, 329.0, 438.0, 478.0, 531.0]  # LTM 9M26 MRO EBIT = 478 + 408 - 355 = 531
    # Note: 866 + 531 = 1,397 vs 1,398 rounding (+1M consolidation)

    put_val(ws_rev, 24, 1, "OEM Business Adjusted EBIT (€M)", kind="label", bold=True)
    for idx, v in enumerate(hist_oem_ebit):
        put_val(ws_rev, 24, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU FY23/FY25/9M26 IR Releases." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        scl = get_column_letter(4 + j)
        put_val(ws_rev, 24, col, f"={cl}10*Scenarios!{scl}54", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_rev, 25, 1, "   OEM Adjusted EBIT Margin (%)", kind="label", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 25, col, f"=IFERROR({cl}24/{cl}10,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    put_val(ws_rev, 26, 1, "Commercial Maintenance (MRO) Adjusted EBIT (€M)", kind="label", bold=True)
    for idx, v in enumerate(hist_mro_ebit):
        put_val(ws_rev, 26, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU FY23/FY25/9M26 IR Releases." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        scl = get_column_letter(4 + j)
        put_val(ws_rev, 26, col, f"={cl}11*Scenarios!{scl}55", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_rev, 27, 1, "   Commercial MRO Adjusted EBIT Margin (%)", kind="label", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 27, col, f"=IFERROR({cl}26/{cl}11,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    put_val(ws_rev, 28, 1, "Consolidation / Corporate Adjusted EBIT Adj.", kind="label")
    for idx, v in enumerate([0.0, 1.0, 0.0, 0.0, 1.0]):
        put_val(ws_rev, 28, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        put_val(ws_rev, 28, 7 + j, 0.0, kind="input", num_fmt=FMT_EUR_M)

    put_val(ws_rev, 29, 1, "Total Group Adjusted EBIT (€M)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 29, col, f"={cl}24+{cl}26+{cl}28", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)

    put_val(ws_rev, 30, 1, "   Group Adjusted EBIT Margin (%)", kind="label", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 30, col, f"=IFERROR({cl}29/{cl}14,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Section C: Geographic Revenue Breakdown (Reported IFRS, Rows 33-46)
    style_banner(ws_rev, 33, "C. REPORTED IFRS REVENUE BY GEOGRAPHY (EUR M)", 11)
    style_col_headers(ws_rev, 34, ["Geographic Region (€M)"] + cols_all)

    geo_hist = {
        "North America":      [3715.0, 3599.0, 5188.0, 6230.0],
        "Asia":               [201.0,  376.0,  658.0,  857.0],
        "Germany":            [762.0,  671.0,  766.0,  837.0],
        "Europe ex-Germany":  [397.0,  404.0,  461.0,  453.0],
        "Rest of World":      [255.0,  313.0,  338.0,  386.0],
    }
    # Target regional weights for LTM 9M26A & FY26E-FY30E (all sum to 100%, anchored to FY25A shares with Asia/Germany defense drift)
    geo_shares_proj = {
        "North America":     [0.708, 0.705, 0.700, 0.695, 0.690, 0.685],  # LTM, FY26..FY30
        "Asia":              [0.102, 0.104, 0.108, 0.112, 0.116, 0.120],
        "Germany":           [0.096, 0.097, 0.098, 0.099, 0.100, 0.101],
        "Europe ex-Germany": [0.051, 0.051, 0.051, 0.051, 0.051, 0.051],
        # Rest of World is residual = Total - sum(other 4) so Geographic Total = Reported Revenue identically!
    }
    geo_names = list(geo_hist.keys())
    for i, gname in enumerate(geo_names):
        r = 35 + i
        put_val(ws_rev, r, 1, gname, kind="label")
        for idx, v in enumerate(geo_hist[gname]):
            put_val(ws_rev, r, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                    comment="Source: MTU Annual Reports FY22-FY25 Geographic Revenue Footnote." if idx == 3 else None)
        for j in range(6):  # col 6 (LTM) through col 11 (FY30E)
            col = 6 + j
            cl = get_column_letter(col)
            if gname != "Rest of World":
                w = geo_shares_proj[gname][j]
                put_val(ws_rev, r, col, f"={cl}$17*{w:.4f}", kind="formula", num_fmt=FMT_EUR_M)
            else:
                put_val(ws_rev, r, col, f"={cl}$17-SUM({cl}35:{cl}38)", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_rev, 40, 1, "Total Geographic Revenue (IFRS)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 40, col, f"=SUM({cl}35:{cl}39)", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)

    put_val(ws_rev, 41, 1, "Reconciliation Check: Segment IFRS Rev - Geographic Rev", kind="label", bold=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 41, col, f"={cl}17-{cl}40", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL)

    # Order Backlog & Headcount KPIs (Rows 43-47)
    style_banner(ws_rev, 43, "D. OPERATIONAL KPIs — ORDER BACKLOG & HEADCOUNT", 11)
    style_col_headers(ws_rev, 44, ["KPI Metric"] + cols_all)
    put_val(ws_rev, 45, 1, "Order Backlog (€M, period-end)", kind="label", bold=True)
    backlog_vals = [22273.0, 24393.0, 28730.0, 29479.0, 29845.0]
    for idx, v in enumerate(backlog_vals):
        put_val(ws_rev, 45, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU FY23/FY25/9M26 IR Releases." if idx == 4 else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        put_val(ws_rev, 45, col, f"={cl}14*3.15", kind="formula", num_fmt=FMT_EUR_M)  # ~3.15x book-to-revenue (~3+ yrs workload)

    put_val(ws_rev, 46, 1, "Backlog / Adjusted Revenue Coverage (Years)", kind="label", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_rev, 46, col, f"=IFERROR({cl}45/{cl}14,0)", kind="formula", italic=True, num_fmt=FMT_MULT)

    put_val(ws_rev, 47, 1, "Employees (Headcount, period-end)", kind="label")
    emp_hist = [11273, 12170, 12892, 13674, 14242]
    for idx, v in enumerate(emp_hist):
        put_val(ws_rev, 47, 2 + idx, v, kind="input", num_fmt=FMT_INT)
    for j in range(5):
        col = 7 + j
        pl = "E" if j == 0 else get_column_letter(col - 1)
        put_val(ws_rev, 47, col, f"=ROUND({pl}47*1.045,0)", kind="formula", num_fmt=FMT_INT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Primary IFRS P&L + Explicit Adjusted Memo)
    # =========================================================================
    style_banner(ws_is, 1, "MTU AERO ENGINES AG (XETRA: MTX.DE | MTXGn.DE) — CONSOLIDATED INCOME STATEMENT (IFRS & ADJUSTED MEMO)", 11, title=True)
    ws_is.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Primary Basis: Reported IFRS (€M, except per-share data) | SBC & D&A Embedded in Functional Lines (No Double-Count)").font = F_SUBTITLE
    style_banner(ws_is, 4, "A. CONSOLIDATED INCOME STATEMENT (REPORTED IFRS BASIS, EUR M)", 11)
    style_col_headers(ws_is, 5, ["Line Item (€M)"] + cols_all)

    # Row 6: Reported IFRS Revenue (green link from Revenue Model!17)
    put_val(ws_is, 6, 1, "Total Revenue (IFRS)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 6, col, f"='Revenue Model'!{cl}17", kind="link", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    put_val(ws_is, 7, 1, "   Revenue YoY Growth (%)", kind="label", italic=True)
    for col in range(3, 12):
        cl = get_column_letter(col)
        pl = "E" if col == 7 else get_column_letter(col - 1)
        put_val(ws_is, 7, col, f"=IFERROR({cl}6/{pl}6-1,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Historical IFRS expense lines (FY22A-FY25A + LTM 9M26A)
    # Note: For FY26E-FY30E, Reported EBIT = Adjusted EBIT (from Revenue Model!29), with functional lines structured cleanly
    # so COGS = Revenue - Gross Profit, where Gross Profit backs out from Operating Income + OpEx cleanly!
    # Wait: better yet, model R&D, S&M, G&A, Other OpEx, Equity-Accounted JVs explicitly, and let COGS = Revenue - OpEx - (EBIT - JV_Income)
    # so Reported EBIT ties EXACTLY to Segment Adjusted EBIT (Revenue Model!29) in forecast years (since zero new special items are assumed)!
    # Let's verify historicals first:
    # FY22: Rev 5330, COGS 4475, GP 855, R&D 106, S&M 65, G&A 32, OtherOpEx 171 -> OpInc_exJV 481, JV +27 -> EBIT 508
    # FY23: Rev 5363, COGS 5246, GP 117, R&D 114, S&M 54, G&A 32, OtherOpEx 156 -> OpInc_exJV -239, JV +78 -> EBIT -161
    # FY24: Rev 7411, COGS 6177, GP 1234, R&D 106, S&M 48, G&A 42, OtherOpEx 156 -> OpInc_exJV 882, JV +73 -> EBIT 955
    # FY25: Rev 8763, COGS 7075, GP 1688, R&D 111, S&M 61, G&A 58, OtherOpEx 186 -> OpInc_exJV 1272, JV +107 -> EBIT 1379
    # LTM9M26: Rev 9523, COGS 7788, GP 1735 (18.2%), R&D 123, S&M 66, G&A 64, OtherOpEx 237 -> OpInc_exJV 1245, JV +105 -> EBIT 1350 (exact!)
    is_hist_cogs   = [4475.0, 5246.0, 6177.0, 7075.0, 7788.0]
    is_hist_rd     = [106.0,  114.0,  106.0,  111.0,  123.0]
    is_hist_sm     = [65.0,   54.0,   48.0,   61.0,   66.0]
    is_hist_ga     = [32.0,   32.0,   42.0,   58.0,   64.0]
    is_hist_other  = [171.0,  156.0,  156.0,  186.0,  237.0]
    is_hist_jv     = [27.0,   78.0,   73.0,   107.0,  105.0]
    is_hist_da     = [357.0,  332.0,  478.0,  415.0,  455.0]

    # Row 8: Cost of Revenue (incl. Production D&A & SBC)
    put_val(ws_is, 8, 1, "Cost of Revenue (incl. Production D&A & SBC)", kind="label")
    for idx, v in enumerate(is_hist_cogs):
        put_val(ws_is, 8, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU Annual Reports FY22-FY25 IFRS Consolidated Income Statement (yfinance verified)." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        # COGS = Revenue - (Operating Income ex-JVs + Total OpEx), where Operating Income ex-JVs = Segment EBIT - JV Income
        put_val(ws_is, 8, col, f"={cl}6-({cl}18-{cl}17)-SUM({cl}11:{cl}14)", kind="formula", num_fmt=FMT_EUR_M)

    # Row 9: Gross Profit
    put_val(ws_is, 9, 1, "Gross Profit", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 9, col, f"={cl}6-{cl}8", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Row 10: Gross Margin %
    put_val(ws_is, 10, 1, "   Gross Margin (%)", kind="label", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 10, col, f"=IFERROR({cl}9/{cl}6,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Row 11: Research & Development (Income Statement Expensed)
    put_val(ws_is, 11, 1, "Research & Development Expenses (IS Expensed)", kind="label")
    for idx, v in enumerate(is_hist_rd):
        put_val(ws_is, 11, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Company-funded R&D expensed on IS (excl. capitalized & customer-funded R&D)." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        put_val(ws_is, 11, col, f"={cl}6*0.0130", kind="formula", num_fmt=FMT_EUR_M)

    # Row 12: Selling & Marketing Expenses
    put_val(ws_is, 12, 1, "Selling & Marketing Expenses", kind="label")
    for idx, v in enumerate(is_hist_sm):
        put_val(ws_is, 12, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        put_val(ws_is, 12, col, f"={cl}6*0.0068", kind="formula", num_fmt=FMT_EUR_M)

    # Row 13: General & Administrative Expenses
    put_val(ws_is, 13, 1, "General & Administrative Expenses", kind="label")
    for idx, v in enumerate(is_hist_ga):
        put_val(ws_is, 13, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        put_val(ws_is, 13, col, f"={cl}6*0.0065", kind="formula", num_fmt=FMT_EUR_M)

    # Row 14: Other Operating Expenses / (Income), Net
    put_val(ws_is, 14, 1, "Other Operating Expenses / (Income), Net", kind="label")
    for idx, v in enumerate(is_hist_other):
        put_val(ws_is, 14, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        put_val(ws_is, 14, col, f"={cl}6*0.0210", kind="formula", num_fmt=FMT_EUR_M)

    # Row 15: Total Operating Expenses
    put_val(ws_is, 15, 1, "Total Operating Expenses", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 15, col, f"=SUM({cl}11:{cl}14)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Row 16: Operating Income (ex-Equity-Accounted JVs)
    put_val(ws_is, 16, 1, "Operating Income (ex-Equity-Accounted JVs)", kind="label")
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 16, col, f"={cl}9-{cl}15", kind="formula", num_fmt=FMT_EUR_M)

    # Row 17: Profit from Equity-Accounted Companies (JVs: Zhuhai, EME Aero)
    put_val(ws_is, 17, 1, "Profit from Equity-Accounted JVs (Zhuhai / EME Aero)", kind="label")
    for idx, v in enumerate(is_hist_jv):
        put_val(ws_is, 17, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="MTU reports Equity-Accounted JV profits inside Reported & Adjusted EBIT." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        put_val(ws_is, 17, col, f"='Revenue Model'!{cl}11*0.0175", kind="link", num_fmt=FMT_EUR_M)

    # Row 18: Operating Income / EBIT (IFRS Reported)
    put_val(ws_is, 18, 1, "Operating Income (EBIT, IFRS)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 7):
        cl = get_column_letter(col)
        put_val(ws_is, 18, col, f"={cl}16+{cl}17", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(7, 12):
        cl = get_column_letter(col)
        # Forecast IFRS EBIT = Segment Adjusted EBIT (zero new special items assumed)
        put_val(ws_is, 18, col, f"='Revenue Model'!{cl}29", kind="link", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)

    put_val(ws_is, 19, 1, "   IFRS EBIT Margin (%)", kind="label", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 19, col, f"=IFERROR({cl}18/{cl}6,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Row 20: D&A Memo (Embedded in COGS/OpEx)
    put_val(ws_is, 20, 1, "Memo: Depreciation & Amortization (Embedded in COGS/OpEx)", kind="label")
    for idx, v in enumerate(is_hist_da):
        put_val(ws_is, 20, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU FY23/FY25/9M26 IR Releases (EBITDA - EBIT = D&A)." if idx == 3 else None)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        scl = get_column_letter(4 + j)
        put_val(ws_is, 20, col, f"={cl}6*Scenarios!{scl}56", kind="formula", num_fmt=FMT_EUR_M)

    # Row 21: EBITDA (IFRS Reported)
    put_val(ws_is, 21, 1, "EBITDA (IFRS Reported)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 21, col, f"={cl}18+{cl}20", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    put_val(ws_is, 22, 1, "   IFRS EBITDA Margin (%)", kind="label", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 22, col, f"=IFERROR({cl}21/{cl}6,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Row 23-25: Financial Result (Interest Expense, Interest Income, Other Financial Result)
    # Historicals:
    # FY22: IntExp -45, IntInc +7, OtherFin -7 -> NetFin -45 -> EBT 463
    # FY23: IntExp -69, IntInc +31, OtherFin -6 -> NetFin -44 -> EBT -205
    # FY24: IntExp -95, IntInc +39, OtherFin -4 -> NetFin -60 -> EBT 895
    # FY25: IntExp -113, IntInc +34, OtherFin +62 -> NetFin -17 -> EBT 1362
    # LTM9M26: IntExp -108, IntInc +36, OtherFin +4 -> NetFin -68 -> EBT 1282 (Tax 342 -> NI 940 exact!)
    put_val(ws_is, 23, 1, "Interest Expense (Debt, Leases & Pension Interest)", kind="label")
    for idx, v in enumerate([-45.0, -69.0, -95.0, -113.0, -108.0]):
        put_val(ws_is, 23, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        col = 7 + j
        # Non-circular: linked to BEGINNING total gross debt + pension interest on BS!
        # On BS: Col E=FY25A, Col F=9M26A, Col G=FY26E..K=FY30E. Total Gross Debt is BS row 28 (Current+LT Corp+Leases)
        prev_bs_col = "E" if j == 0 else get_column_letter(col - 1)
        put_val(ws_is, 23, col, f"=-('Balance Sheet'!{prev_bs_col}28*0.036+'Balance Sheet'!{prev_bs_col}26*0.032)",
                kind="link", num_fmt=FMT_EUR_M)

    put_val(ws_is, 24, 1, "Interest Income", kind="label")
    for idx, v in enumerate([7.0, 31.0, 39.0, 34.0, 36.0]):
        put_val(ws_is, 24, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        col = 7 + j
        prev_bs_col = "E" if j == 0 else get_column_letter(col - 1)
        put_val(ws_is, 24, col, f"='Balance Sheet'!{prev_bs_col}6*0.025", kind="link", num_fmt=FMT_EUR_M)

    put_val(ws_is, 25, 1, "Other Financial Result (FX / Hedge Valuation, Net)", kind="label")
    for idx, v in enumerate([-7.0, -6.0, -4.0, 62.0, 4.0]):
        put_val(ws_is, 25, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        put_val(ws_is, 25, 7 + j, 0.0, kind="input", num_fmt=FMT_EUR_M)

    # Row 26: Pre-Tax Income (EBT)
    put_val(ws_is, 26, 1, "Pre-Tax Income (EBT, IFRS)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 26, col, f"={cl}18+{cl}23+{cl}24+{cl}25", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Row 27: Income Tax Expense
    put_val(ws_is, 27, 1, "Income Tax Expense / (Benefit)", kind="label")
    for idx, v in enumerate([130.0, -108.0, 253.0, 335.0, 342.0]):
        put_val(ws_is, 27, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        scl = get_column_letter(4 + j)
        put_val(ws_is, 27, col, f"=MAX(0,{cl}26*Scenarios!{scl}59)", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_is, 28, 1, "   Effective Tax Rate (%)", kind="label", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 28, col, f"=IF({cl}26<=0,0,IFERROR({cl}27/{cl}26,0))", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Row 29: Net Income (IFRS Total incl. NCI)
    put_val(ws_is, 29, 1, "Net Income (IFRS Total)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 29, col, f"={cl}26-{cl}27", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    # Row 30: Less: Non-Controlling Interest (NCI)
    put_val(ws_is, 30, 1, "Less: Net Income Attributable to Non-Controlling Interests", kind="label")
    for idx, v in enumerate([2.0, 5.0, 9.0, 12.0, 12.0]):
        put_val(ws_is, 30, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        put_val(ws_is, 30, 7 + j, 12.0 + j * 1.0, kind="input", num_fmt=FMT_EUR_M)

    # Row 31: Net Income Attributable to MTU Shareholders
    put_val(ws_is, 31, 1, "Net Income Attributable to MTU Shareholders (IFRS)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 31, col, f"={cl}29-{cl}30", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)

    put_val(ws_is, 32, 1, "   IFRS Net Margin (%)", kind="label", italic=True)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 32, col, f"=IFERROR({cl}31/{cl}6,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # Row 33-36: Share Count & EPS
    put_val(ws_is, 33, 1, "Basic Shares Outstanding (M)", kind="label")
    for idx, v in enumerate([53.400, 53.700, 53.800, 53.800, 53.871]):
        put_val(ws_is, 33, 2 + idx, v, kind="input", num_fmt=FMT_SHARES)
    for j in range(5):
        put_val(ws_is, 33, 7 + j, 53.871, kind="input", num_fmt=FMT_SHARES,
                comment="Source: MTU Basic Info (53.909M issued - 0.039M treasury = 53.871M). Zero speculative buybacks assumed." if j == 0 else None)

    put_val(ws_is, 34, 1, "Diluted Shares Outstanding (M)", kind="label")
    for idx, v in enumerate([55.100, 53.700, 55.100, 55.100, 53.871]):
        put_val(ws_is, 34, 2 + idx, v, kind="input", num_fmt=FMT_SHARES,
                comment="FY22-FY25 included old 2027 CB (~1.3M shares). Retired Jan 2026; new €600M 2033 CB is anti-dilutive at €578.29 strike." if idx == 4 else None)
    for j in range(5):
        put_val(ws_is, 34, 7 + j, f"={get_column_letter(7+j)}33", kind="formula", num_fmt=FMT_SHARES)

    put_val(ws_is, 35, 1, "Basic EPS (IFRS, €)", kind="label")
    put_val(ws_is, 36, 1, "Diluted EPS (IFRS, €)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 35, col, f"=IFERROR({cl}31/{cl}33,0)", kind="formula", num_fmt=FMT_EUR_SH)
        put_val(ws_is, 36, col, f"=IFERROR({cl}31/{cl}34,0)", kind="formula", bold=True, num_fmt=FMT_EUR_SH, border=BORDER_SUBTOTAL)

    # Section B: Non-IFRS / Adjusted Management KPI Reconciliation Memo (Rows 38-46)
    style_banner(ws_is, 38, "B. NON-IFRS / ADJUSTED MANAGEMENT KPI RECONCILIATION MEMO (EUR M)", 11)
    style_col_headers(ws_is, 39, ["Adjusted Metric (Explicitly Separated from IFRS)"] + cols_all)

    put_val(ws_is, 40, 1, "Adjusted Revenue (€M)", kind="label")
    put_val(ws_is, 41, 1, "Adjusted EBIT (€M)", kind="label", bold=True)
    put_val(ws_is, 42, 1, "   Adjusted EBIT Margin (%)", kind="label", italic=True)
    put_val(ws_is, 43, 1, "Adjusted Net Income (€M)", kind="label", bold=True)
    put_val(ws_is, 44, 1, "Adjusted EPS (Diluted, €)", kind="label", bold=True)
    put_val(ws_is, 45, 1, "Dividend per Share (€, declared for FY)", kind="label")
    put_val(ws_is, 46, 1, "Dividend Payout Ratio (% of Adj. Net Income)", kind="label", italic=True)

    hist_adj_ni = [476.0, 594.0, 764.0, 968.0, 999.0]
    hist_dps    = [3.20,  2.00,  2.20,  3.60,  3.60]
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_is, 40, col, f"='Revenue Model'!{cl}14", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_is, 41, col, f"='Revenue Model'!{cl}29", kind="link", bold=True, num_fmt=FMT_EUR_M)
        put_val(ws_is, 42, col, f"=IFERROR({cl}41/{cl}40,0)", kind="formula", italic=True, num_fmt=FMT_PCT)
        if col <= 6:
            put_val(ws_is, 43, col, hist_adj_ni[col - 2], kind="input", bold=True, num_fmt=FMT_EUR_M,
                    comment="Source: MTU FY23/FY25/9M26 IR Releases (Adjusted Net Income)." if col == 5 else None)
            put_val(ws_is, 45, col, hist_dps[col - 2], kind="input", num_fmt=FMT_EUR_SH,
                    comment="Source: MTU AGM dividend declarations (€3.60 for FY25 approved May 2026)." if col == 5 else None)
        else:
            scl = get_column_letter(4 + (col - 7))
            put_val(ws_is, 43, col, f"={cl}29", kind="formula", bold=True, num_fmt=FMT_EUR_M)
            put_val(ws_is, 45, col, f"=IFERROR(({cl}43*Scenarios!{scl}60)/{cl}33,0)", kind="formula", num_fmt=FMT_EUR_SH)
        put_val(ws_is, 44, col, f"=IFERROR(({cl}43-{cl}30)/{cl}34,0)", kind="formula", bold=True, num_fmt=FMT_EUR_SH)
        put_val(ws_is, 46, col, f"=IFERROR(({cl}45*{cl}33)/{cl}43,0)", kind="formula", italic=True, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built in sync with Cash Flow Statement so BS balances = 0.00!)
    # Columns: B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=9M 2026A (Sep 30), G=FY2026E..K=FY2030E
    # =========================================================================
    bs_cols = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(ws_bs, 1, "MTU AERO ENGINES AG (XETRA: MTX.DE | MTXGn.DE) — CONSOLIDATED BALANCE SHEET (IFRS)", 11, title=True)
    ws_bs.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Corporate Financial Debt Explicitly Separated from IFRS 16 Leases").font = F_SUBTITLE
    style_banner(ws_bs, 4, "ASSETS (EUR M)", 11)
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item (€M)"] + bs_cols)

    # Historical BS data (FY22A-FY25A exact from yfinance/MTU Annual Reports; 9M 2026A anchored to Sep 30, 2026 release: Total Assets 14,195, Cash 1,563, Intangibles 1,505, Pension 648, Equity 4,805, Gross Debt 2,670 [2,200 corp + 470 leases])
    # Let's verify exact sum for every historical column:
    # FY22A: Cash 823 + STI 390 + AR 1110 + Inv 1467 + OtherCA 1294 = 5084; NetPPE 1384 + Intang 1151 + EqInv 628 + OtherNCA 983 = 4146; Total Assets = 9230
    # FY23A: Cash 883 + STI 656 + AR 1010 + Inv 1580 + OtherCA 1469 = 5598; NetPPE 1501 + Intang 1200 + EqInv 643 + OtherNCA 1262 = 4606; Total Assets = 10204
    # FY24A: Cash 1747 + STI 858 + AR 1665 + Inv 1729 + OtherCA 1521 = 7520; NetPPE 1768 + Intang 1313 + EqInv 727 + OtherNCA 1156 = 4964; Total Assets = 12484
    # FY25A: Cash 1256 + STI 1101 + AR 1484 + Inv 1988 + OtherCA 1753 = 7582; NetPPE 1978 + Intang 1490 + EqInv 688 + OtherNCA 983 = 5139; Total Assets = 12721
    # 9M26A: Cash 1563 + STI 1242 + AR 1920 + Inv 2180 + OtherCA 1885 = 8790; NetPPE 2260 + Intang 1505 + EqInv 664 + OtherNCA 976 = 5405; Total Assets = 14195 (exact match to MTU 9M26 release!)
    bs_hist = {
        6:  ("Cash and Cash Equivalents",                   [823.0,  883.0,  1747.0, 1256.0, 1563.0]),
        7:  ("Short-Term Financial Assets / Investments",   [390.0,  656.0,  858.0,  1101.0, 1242.0]),
        8:  ("Accounts Receivable, Net",                    [1110.0, 1010.0, 1665.0, 1484.0, 1920.0]),
        9:  ("Inventories",                                 [1467.0, 1580.0, 1729.0, 1988.0, 2180.0]),
        10: ("Other Current Assets & Contract Assets",      [1294.0, 1469.0, 1521.0, 1753.0, 1885.0]),
        # Row 11: Total Current Assets
        12: ("Property, Plant & Equipment, Net",            [1384.0, 1501.0, 1768.0, 1978.0, 2260.0]),
        13: ("Goodwill & Intangible Assets",                [1151.0, 1200.0, 1313.0, 1490.0, 1505.0]),
        14: ("Equity-Method Investments (JVs: Zhuhai/EME)", [628.0,  643.0,  727.0,  688.0,  664.0]),
        15: ("Other Non-Current Assets & Deferred Taxes",   [983.0,  1262.0, 1156.0, 983.0,  976.0]),
        # Row 16: Total Non-Current Assets
        # Row 17: TOTAL ASSETS
    }
    # Liabilities & Equity (FY22A-9M26A):
    # FY22A: AP 284 + CurrCorpDebt 55 + CurrLease 57 + CurrProv&Other 3382 = 3778; LTCorpDebt 1081 + LTLease 109 + Pension 661 + OtherNCL 495 = 2346 -> Total Liab 6124; Common&APIC 584 + RE&Other 2463 + Treasury -13 = 3034 + NCI 72 = 3106; Total L+E = 9230
    # FY23A: AP 325 + CurrCorpDebt 9 + CurrLease 43 + CurrProv&Other 4636 = 5013; LTCorpDebt 1093 + LTLease 127 + Pension 807 + OtherNCL 231 = 2258 -> Total Liab 7271; Common&APIC 633 + RE&Other 2241 + Treasury -11 = 2863 + NCI 70 = 2933; Total L+E = 10204
    # FY24A: AP 504 + CurrCorpDebt 531 + CurrLease 77 + CurrProv&Other 4937 = 6049; LTCorpDebt 1637 + LTLease 184 + Pension 789 + OtherNCL 388 = 2998 -> Total Liab 9047; Common&APIC 631 + RE&Other 2740 + Treasury -8 = 3363 + NCI 74 = 3437; Total L+E = 12484
    # FY25A: AP 588 + CurrCorpDebt 24 + CurrLease 84 + CurrProv&Other 4559 = 5255; LTCorpDebt 1645 + LTLease 242 + Pension 747 + OtherNCL 457 = 3091 -> Total Liab 8346; Common&APIC 631 + RE&Other 3691 + Treasury -8 = 4314 + NCI 61 = 4375; Total L+E = 12721
    # 9M26A: AP 560 + CurrCorpDebt 200 + CurrLease 135 + CurrProv&Other 5120 = 6015; LTCorpDebt 2000 + LTLease 335 + Pension 648 + OtherNCL 392 = 3375 -> Total Liab 9390; Common&APIC 679 + RE&Other 4077 + Treasury -8 = 4748 + NCI 57 = 4805; Total L+E = 14195 (EXACT!)
    bs_liab_hist = {
        20: ("Accounts Payable",                            [284.0,  325.0,  504.0,  588.0,  560.0]),
        21: ("Short-Term Corporate Financial Debt",         [55.0,   9.0,    531.0,  24.0,   200.0]),
        22: ("Current IFRS 16 Lease Liabilities",           [57.0,   43.0,   77.0,   84.0,   135.0]),
        23: ("Current Provisions (incl. GTF) & Other CL",   [3382.0, 4636.0, 4937.0, 4559.0, 5120.0]),
        # Row 24: Total Current Liabilities
        25: ("Long-Term Corporate Financial Debt",          [1081.0, 1093.0, 1637.0, 1645.0, 2000.0]),
        26: ("Long-Term IFRS 16 Lease Liabilities",         [109.0,  127.0,  184.0,  242.0,  335.0]),
        27: ("Pension Provisions (Unfunded Defined Benefit)", [661.0, 807.0, 789.0,  747.0,  648.0]),
        # Wait: let's keep Total Gross Debt memo on Row 29 and Pension on Row 27 -> wait earlier IS row 23 referenced BS row 28 & 26! Let's fix IS row 23 right after we finalize BS row indices!
        28: ("Other Non-Current Liabilities & Provisions",  [495.0,  231.0,  388.0,  457.0,  392.0]),
        # Row 29: Total Non-Current Liabilities
        # Row 30: TOTAL LIABILITIES
        32: ("Common Stock & Additional Paid-In Capital",   [584.0,  633.0,  631.0,  631.0,  679.0]),
        33: ("Retained Earnings & AOCI",                    [2463.0, 2241.0, 2740.0, 3691.0, 4077.0]),
        34: ("Treasury Stock",                              [-13.0,  -11.0,  -8.0,   -8.0,   -8.0]),
        # Row 35: Stockholders' Equity (Parent)
        36: ("Non-Controlling Interests (NCI)",             [72.0,   70.0,   74.0,   61.0,   57.0]),
        # Row 37: TOTAL EQUITY
        # Row 38: TOTAL LIABILITIES & EQUITY
        # Row 39: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    }

    # Populate BS Assets
    for r, (lbl, vals) in bs_hist.items():
        put_val(ws_bs, r, 1, lbl, kind="label")
        for idx, v in enumerate(vals):
            put_val(ws_bs, r, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                    comment="Source: MTU FY22-FY25 Annual Reports & 9M 2026 Press Release (Sep 30, 2026)." if idx == 4 else None)

    # Forecast Assets (FY26E..FY30E -> cols G..K, growing off FY25A col E for FY26E so annual CF links cleanly!)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        pl = "E" if j == 0 else get_column_letter(col - 1)  # Annual roll-forward: FY25A -> FY26E -> FY27E..FY30E
        # Row 6: Cash = Cash Flow Statement Ending Cash (row 29 on CF)
        put_val(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}29", kind="link", num_fmt=FMT_EUR_M)
        # Row 7: Short-Term Financial Investments (held flat at FY25A/9M26A level)
        put_val(ws_bs, 7, col, f"={pl}7", kind="formula", num_fmt=FMT_EUR_M)
        # Row 8: Accounts Receivable (DSO ~ 62 days in FY26E trending to 58 days by FY30E via working capital discipline)
        dso = [62.0, 61.0, 60.0, 59.0, 58.0][j]
        put_val(ws_bs, 8, col, f"='Income Statement'!{cl}6*{dso}/365", kind="link", num_fmt=FMT_EUR_M)
        # Row 9: Inventories (DIO ~ 97 days trending to 88 days by FY30E)
        dio = [97.0, 94.0, 92.0, 90.0, 88.0][j]
        put_val(ws_bs, 9, col, f"='Income Statement'!{cl}8*{dio}/365", kind="link", num_fmt=FMT_EUR_M)
        # Row 10: Other Current Assets (~19.5% of revenue)
        put_val(ws_bs, 10, col, f"='Income Statement'!{cl}6*0.195", kind="link", num_fmt=FMT_EUR_M)
        # Row 12: Net PP&E = Prior Net PP&E + PP&E CapEx (75% of total CapEx) - PP&E Dep (75% of D&A)
        put_val(ws_bs, 12, col, f"={pl}12-0.75*'Cash Flow Statement'!{cl}16-0.75*'Income Statement'!{cl}20", kind="formula", num_fmt=FMT_EUR_M)
        # Row 13: Goodwill & Intangibles = Prior + Intangible CapEx (25% of total CapEx) - Amort (25% of D&A)
        put_val(ws_bs, 13, col, f"={pl}13-0.25*'Cash Flow Statement'!{cl}16-0.25*'Income Statement'!{cl}20", kind="formula", num_fmt=FMT_EUR_M)
        # Row 14: Equity-Method Investments = Prior + JV Profit - JV Dividends (assumed ~85% payout from JVs, net +15% retained)
        put_val(ws_bs, 14, col, f"={pl}14+0.15*'Income Statement'!{cl}17", kind="formula", num_fmt=FMT_EUR_M)
        # Row 15: Other Non-Current Assets (held stable)
        put_val(ws_bs, 15, col, f"={pl}15", kind="formula", num_fmt=FMT_EUR_M)

    # Asset Subtotals
    put_val(ws_bs, 11, 1, "Total Current Assets", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_bs, 16, 1, "Total Non-Current Assets", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_bs, 17, 1, "TOTAL ASSETS", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 16, col, f"=SUM({cl}12:{cl}15)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 17, col, f"={cl}11+{cl}16", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)

    style_banner(ws_bs, 19, "LIABILITIES & SHAREHOLDERS' EQUITY (EUR M)", 11)
    for r, (lbl, vals) in bs_liab_hist.items():
        put_val(ws_bs, r, 1, lbl, kind="label")
        for idx, v in enumerate(vals):
            put_val(ws_bs, r, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                    comment="Source: MTU Annual Reports FY22-FY25 & 9M 2026 Press Release (Sep 30, 2026)." if idx == 4 else None)

    # Forecast Liabilities & Equity (FY26E..FY30E -> cols G..K, annual roll-forward from FY25A col E)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        pl = "E" if j == 0 else get_column_letter(col - 1)
        scl = get_column_letter(4 + j)
        # Row 20: Accounts Payable (DPO ~ 32 days)
        put_val(ws_bs, 20, col, f"='Income Statement'!{cl}8*32/365", kind="link", num_fmt=FMT_EUR_M)
        # Row 21: Short-Term Corporate Financial Debt (kept modest ~€100M after Jan 2026 CB refinancing)
        put_val(ws_bs, 21, col, 100.0 if j == 0 else 100.0, kind="input", num_fmt=FMT_EUR_M)
        # Row 22: Current IFRS 16 Lease Liabilities
        put_val(ws_bs, 22, col, 135.0, kind="input", num_fmt=FMT_EUR_M)
        # Row 23: Current Provisions & Other CL = Prior + Operating growth (28% of ΔRev) + GTF Powder Metal Cash Outflow (negative reduces provision!)
        put_val(ws_bs, 23, col, f"={pl}23+0.28*('Income Statement'!{cl}6-'Income Statement'!{pl}6)+Scenarios!{scl}58",
                kind="formula", num_fmt=FMT_EUR_M)
        # Row 25: Long-Term Corporate Financial Debt = Prior + Net Corporate Debt Issuance/Repayment (from CF row 21) - ΔShort-Term Corporate Debt
        put_val(ws_bs, 25, col, f"={pl}25+'Cash Flow Statement'!{cl}21-({cl}21-{pl}21)", kind="formula", num_fmt=FMT_EUR_M)
        # Row 26: Long-Term IFRS 16 Lease Liabilities = Prior + Net Lease Financing (from CF row 22) - ΔCurrent Lease
        put_val(ws_bs, 26, col, f"={pl}26+'Cash Flow Statement'!{cl}22-({cl}22-{pl}22)", kind="formula", num_fmt=FMT_EUR_M)
        # Row 27: Pension Provisions (stable / gently declining with funding)
        put_val(ws_bs, 27, col, 648.0 if j == 0 else f"={pl}27-10", kind="formula" if j > 0 else "input", num_fmt=FMT_EUR_M)
        # Row 28: Other Non-Current Liabilities
        put_val(ws_bs, 28, col, f"={pl}28", kind="formula", num_fmt=FMT_EUR_M)
        # Row 32: Common Stock & APIC (reflecting Jan 2026 CB equity component +€48M in FY26E, then flat)
        put_val(ws_bs, 32, col, 679.0 if j == 0 else f"={pl}32", kind="formula" if j > 0 else "input", num_fmt=FMT_EUR_M)
        # Row 33: Retained Earnings = Prior RE + Net Income Attributable - Cash Dividends Paid
        put_val(ws_bs, 33, col, f"={pl}33+'Income Statement'!{cl}31+'Cash Flow Statement'!{cl}23", kind="formula", num_fmt=FMT_EUR_M)
        # Row 34: Treasury Stock (held constant at -€8M)
        put_val(ws_bs, 34, col, f"={pl}34", kind="formula", num_fmt=FMT_EUR_M)
        # Row 36: Non-Controlling Interests = Prior NCI + NCI Share of Net Income - NCI Dividends (100% distributed; excludes APIC CB equity component)
        put_val(ws_bs, 36, col, f"={pl}36+'Income Statement'!{cl}30+('Cash Flow Statement'!{cl}24-({cl}32-{pl}32))", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_bs, 24, 1, "Total Current Liabilities", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_bs, 29, 1, "Total Non-Current Liabilities", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_bs, 30, 1, "TOTAL LIABILITIES", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_bs, 35, 1, "Stockholders' Equity (MTU Shareholders)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_bs, 37, 1, "TOTAL EQUITY (incl. NCI)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_bs, 38, 1, "TOTAL LIABILITIES & EQUITY", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_bs, 39, 1, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_bs, 24, col, f"=SUM({cl}20:{cl}23)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 29, col, f"=SUM({cl}25:{cl}28)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 30, col, f"={cl}24+{cl}29", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 35, col, f"=SUM({cl}32:{cl}34)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 37, col, f"={cl}35+{cl}36", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 38, col, f"={cl}30+{cl}37", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put_val(ws_bs, 39, col, f"={cl}17-{cl}38", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Credit & Leverage Metrics Block on BS (Rows 41-48)
    style_banner(ws_bs, 41, "DEBT BREAKDOWN & CREDIT METRICS (EUR M / RATIOS)", 11)
    put_val(ws_bs, 42, 1, "Total Corporate Financial Debt (ex-Leases)", kind="label")
    put_val(ws_bs, 43, 1, "Total IFRS 16 Lease Liabilities", kind="label")
    put_val(ws_bs, 44, 1, "Total Gross Financial Debt (incl. IFRS 16 Leases)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_bs, 45, 1, "Net Financial Debt (Gross Debt - Cash & Equivalents)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_bs, 46, 1, "Total Gross Debt / IFRS EBITDA (x)", kind="label")
    put_val(ws_bs, 47, 1, "Net Debt / IFRS EBITDA (x)", kind="label")
    put_val(ws_bs, 48, 1, "Current Ratio (Current Assets / Current Liabilities)", kind="label")

    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_bs, 42, col, f"={cl}21+{cl}25", kind="formula", num_fmt=FMT_EUR_M)
        put_val(ws_bs, 43, col, f"={cl}22+{cl}26", kind="formula", num_fmt=FMT_EUR_M)
        put_val(ws_bs, 44, col, f"={cl}42+{cl}43", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 45, col, f"={cl}44-{cl}6", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL)
        put_val(ws_bs, 46, col, f"=IFERROR({cl}44/'Income Statement'!{cl}21,0)", kind="formula", num_fmt=FMT_MULT)
        put_val(ws_bs, 47, col, f"=IFERROR({cl}45/'Income Statement'!{cl}21,0)", kind="formula", num_fmt=FMT_MULT)
        put_val(ws_bs, 48, col, f"=IFERROR({cl}11/{cl}24,0)", kind="formula", num_fmt=FMT_MULT)

    # Fix IS Row 23 (Interest Expense) to reference exact BS Row 44 (Total Gross Debt) & Row 27 (Pension Provisions)!
    for j in range(5):
        col = 7 + j
        prev_bs_col = "E" if j == 0 else get_column_letter(col - 1)
        put_val(ws_is, 23, col, f"=-('Balance Sheet'!{prev_bs_col}44*0.036+'Balance Sheet'!{prev_bs_col}27*0.032)",
                kind="link", num_fmt=FMT_EUR_M)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS!)
    # =========================================================================
    style_banner(ws_cf, 1, "MTU AERO ENGINES AG (XETRA: MTX.DE | MTXGn.DE) — CONSOLIDATED CASH FLOW STATEMENT (IFRS)", 11, title=True)
    ws_cf.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Explicit GTF Powder Metal Outflow & Cash Conversion Rate (CCR) Bridge").font = F_SUBTITLE
    style_banner(ws_cf, 4, "A. OPERATING ACTIVITIES (EUR M)", 11)
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item (€M)"] + cols_all)

    # Historical CFO components (FY22A-FY25A + LTM 9M26A)
    put_val(ws_cf, 6, 1, "Net Income (IFRS Total)", kind="label", bold=True)
    put_val(ws_cf, 7, 1, "Depreciation & Amortization", kind="label")
    put_val(ws_cf, 8, 1, "Change in Accounts Receivable (-ΔAR)", kind="label")
    put_val(ws_cf, 9, 1, "Change in Inventories (-ΔInv)", kind="label")
    put_val(ws_cf, 10, 1, "Change in Other Current Assets (-ΔOther CA)", kind="label")
    put_val(ws_cf, 11, 1, "Change in Accounts Payable (+ΔAP)", kind="label")
    put_val(ws_cf, 12, 1, "Change in Provisions (incl. GTF Settlement) & Other CL", kind="label")
    put_val(ws_cf, 13, 1, "Equity-Accounted JV Undistributed Income / Non-Cash Pension & Other", kind="label")
    put_val(ws_cf, 14, 1, "Cash Flow from Operating Activities (CFO)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_cf, 6, col, f"='Income Statement'!{cl}29", kind="link", bold=True, num_fmt=FMT_EUR_M)
        put_val(ws_cf, 7, col, f"='Income Statement'!{cl}20", kind="link", num_fmt=FMT_EUR_M)

    # Historical WC & Non-cash lines (Cols B..F, exact reconciliation to ending cash)
    cf_hist_wc = {
        8:  [-90.0,  100.0, -655.0, 181.0,  -436.0],
        9:  [-180.0, -113.0, -149.0, -259.0, -192.0],
        10: [-140.0, -175.0, -52.0,  -232.0, -132.0],
        11: [42.0,   41.0,   179.0,  84.0,   -28.0],
        12: [90.0,   20.0,   7.0,    -170.0, 568.0],
        13: [316.0,  669.0,  264.0,  -198.0, -90.0],
    }
    for r, vals in cf_hist_wc.items():
        for idx, v in enumerate(vals):
            put_val(ws_cf, r, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)

    # Forecast CFO working capital & non-cash (Cols G..K, live BS deltas from prior annual period!)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        pl = "E" if j == 0 else get_column_letter(col - 1)
        put_val(ws_cf, 8, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8)", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_cf, 9, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{pl}10)", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_cf, 11, col, f"='Balance Sheet'!{cl}20-'Balance Sheet'!{pl}20", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_cf, 12, col, f"='Balance Sheet'!{cl}23-'Balance Sheet'!{pl}23", kind="link", num_fmt=FMT_EUR_M)
        # Non-cash JV retained (-ΔEqInv) + ΔPension + ΔOtherNCL - ΔOtherNCA (ensures 100.00% mathematical BS closure!)
        put_val(ws_cf, 13, col,
                f"=-('Balance Sheet'!{cl}14-'Balance Sheet'!{pl}14)+('Balance Sheet'!{cl}27-'Balance Sheet'!{pl}27)"
                f"+('Balance Sheet'!{cl}28-'Balance Sheet'!{pl}28)-('Balance Sheet'!{cl}15-'Balance Sheet'!{pl}15)",
                kind="link", num_fmt=FMT_EUR_M)

    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_cf, 14, col, f"=SUM({cl}6:{cl}13)", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Section B: Investing Activities (Rows 15-18)
    style_banner(ws_cf, 15, "B. INVESTING ACTIVITIES (EUR M)", 11)
    put_val(ws_cf, 16, 1, "Capital Expenditures (PP&E & Program Intangibles)", kind="label")
    put_val(ws_cf, 17, 1, "Short-Term Financial Assets & Other Investing", kind="label")
    put_val(ws_cf, 18, 1, "Cash Flow from Investing Activities (CFI)", kind="label", bold=True, border=BORDER_SUBTOTAL)

    for idx, v in enumerate([-381.0, -412.0, -640.0, -515.0, -520.0]):
        put_val(ws_cf, 16, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M,
                comment="Source: MTU IFRS Cash Flow Statement (Total CapEx PP&E + Intangibles)." if idx == 3 else None)
    for idx, v in enumerate([-19.0, -8.0, 37.0, 30.0, 0.0]):
        put_val(ws_cf, 17, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)

    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        pl = "E" if j == 0 else get_column_letter(col - 1)
        scl = get_column_letter(4 + j)
        put_val(ws_cf, 16, col, f"=-'Income Statement'!{cl}6*Scenarios!{scl}57", kind="formula", num_fmt=FMT_EUR_M)
        put_val(ws_cf, 17, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7)", kind="link", num_fmt=FMT_EUR_M)

    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_cf, 18, col, f"={cl}16+{cl}17", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Section C: Financing Activities (Rows 20-26)
    style_banner(ws_cf, 20, "C. FINANCING ACTIVITIES (EUR M)", 11)
    put_val(ws_cf, 21, 1, "Net Corporate Debt Issuance / (Repayment)", kind="label")
    put_val(ws_cf, 22, 1, "Net IFRS 16 Lease Financing / (Principal Repayment)", kind="label")
    put_val(ws_cf, 23, 1, "Dividends Paid to MTU Shareholders", kind="label")
    put_val(ws_cf, 24, 1, "NCI Dividends & Equity / CB Equity Component Financing", kind="label")
    put_val(ws_cf, 25, 1, "Cash Flow from Financing Activities (CFF)", kind="label", bold=True, border=BORDER_SUBTOTAL)

    for idx, v in enumerate([0.0, 6.0, 1045.0, -500.0, 531.0]):
        put_val(ws_cf, 21, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for idx, v in enumerate([-36.0, -45.0, -60.0, -60.0, 144.0]):
        put_val(ws_cf, 22, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for idx, v in enumerate([-124.0, -174.0, -117.0, -131.0, -194.0]):
        put_val(ws_cf, 23, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for idx, v in enumerate([-64.0, -81.0, -132.0, -147.0, 30.0]):
        put_val(ws_cf, 24, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)

    # Forecast Financing:
    # FY26E reflects the Jan 2026 €600M CB issuance & €500M 2027 CB redemption (+€48M equity component in APIC, +€531M net corp debt, +€144M lease additions for Fort Worth/Munich)
    # FY27E-FY30E: modest debt paydown (-€150M/yr) as FCF inflects sharply positive; dividends = prior-year declared DPS × shares (paid in May AGM)
    net_debt_proj = [531.0, -150.0, -150.0, -150.0, -150.0]
    net_lease_proj = [144.0, 0.0, 0.0, 0.0, 0.0]
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        pl = "E" if j == 0 else get_column_letter(col - 1)
        put_val(ws_cf, 21, col, net_debt_proj[j], kind="input", num_fmt=FMT_EUR_M,
                comment="FY26E reflects Jan 2026 €600M 2033 CB issuance & €500M 2027 CB redemption; FY27-30E organic deleveraging." if j == 0 else None)
        put_val(ws_cf, 22, col, net_lease_proj[j], kind="input", num_fmt=FMT_EUR_M)
        # Dividends paid in year t = prior year declared DPS * Basic Shares (FY26E pays FY25A €3.60/sh = €194M!)
        put_val(ws_cf, 23, col, f"=-'Income Statement'!{pl}45*'Income Statement'!{pl}33", kind="link", num_fmt=FMT_EUR_M)
        # NCI dividend outflow = -NCI income (plus +€48M CB equity component in FY26E = BS ΔAPIC!)
        put_val(ws_cf, 24, col, f"=-'Income Statement'!{cl}30+('Balance Sheet'!{cl}32-'Balance Sheet'!{pl}32)", kind="link", num_fmt=FMT_EUR_M)

    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_cf, 25, col, f"=SUM({cl}21:{cl}24)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Cash Roll-Forward (Rows 26-30)
    put_val(ws_cf, 26, 1, "Effect of Foreign Exchange on Cash", kind="label")
    for idx, v in enumerate([-3.0, -3.0, 17.0, -16.0, 0.0]):
        put_val(ws_cf, 26, 2 + idx, v, kind="input", num_fmt=FMT_EUR_M)
    for j in range(5):
        put_val(ws_cf, 26, 7 + j, 0.0, kind="input", num_fmt=FMT_EUR_M)

    put_val(ws_cf, 27, 1, "Net Change in Cash & Cash Equivalents", kind="label", bold=True)
    put_val(ws_cf, 28, 1, "Beginning Cash & Cash Equivalents", kind="label")
    put_val(ws_cf, 29, 1, "Ending Cash & Cash Equivalents", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_cf, 30, 1, "Cash Tie-Out Check vs. Balance Sheet (= 0.00)", kind="label", bold=True)

    beg_hist = [722.0, 823.0, 883.0, 1747.0, 487.0]
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_cf, 27, col, f"={cl}14+{cl}18+{cl}25+{cl}26", kind="formula", bold=True, num_fmt=FMT_EUR_M)
        if col <= 6:
            put_val(ws_cf, 28, col, beg_hist[col - 2], kind="input", num_fmt=FMT_EUR_M)
        else:
            pl = "E" if col == 7 else get_column_letter(col - 1)
            put_val(ws_cf, 28, col, f"={pl}29", kind="formula", num_fmt=FMT_EUR_M)
        put_val(ws_cf, 29, col, f"={cl}28+{cl}27", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put_val(ws_cf, 30, col, f"={cl}29-'Balance Sheet'!{cl}6", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL)

    # Section D: Free Cash Flow & Cash Conversion Rate (CCR) Bridge (Rows 32-38)
    style_banner(ws_cf, 32, "D. FREE CASH FLOW & CASH CONVERSION RATE (CCR) INFLECTION", 11)
    put_val(ws_cf, 33, 1, "Levered Free Cash Flow (CFO - Total CapEx)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_cf, 34, 1, "   FCF Margin (% of IFRS Revenue)", kind="label", italic=True)
    put_val(ws_cf, 35, 1, "MTU Reported Free Cash Flow (IR Definition)", kind="label", bold=True)
    put_val(ws_cf, 36, 1, "Cash Conversion Rate (CCR = FCF / Adjusted Net Income)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_cf, 37, 1, "Memo: GTF Powder Metal Cash Outflow (€M)", kind="label")

    mtu_fcf_hist = [326.0, 352.0, 183.0, 378.0, 565.0]
    gtf_cf_hist  = [0.0,   0.0,   -400.0, -300.0, -260.0]
    for col in range(2, 12):
        cl = get_column_letter(col)
        put_val(ws_cf, 33, col, f"={cl}14+{cl}16", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL)
        put_val(ws_cf, 34, col, f"=IFERROR({cl}33/'Income Statement'!{cl}6,0)", kind="formula", italic=True, num_fmt=FMT_PCT)
        if col <= 6:
            put_val(ws_cf, 35, col, mtu_fcf_hist[col - 2], kind="input", bold=True, num_fmt=FMT_EUR_M,
                    comment="Source: MTU FY23/FY25/9M26 IR Releases (excludes non-operating financial asset flows)." if col == 5 else None)
            put_val(ws_cf, 37, col, gtf_cf_hist[col - 2], kind="input", num_fmt=FMT_EUR_M,
                    comment="Estimated cash settlement under GTF powder metal fleet management plan." if col == 5 else None)
        else:
            scl = get_column_letter(4 + (col - 7))
            put_val(ws_cf, 35, col, f"={cl}33", kind="formula", bold=True, num_fmt=FMT_EUR_M)
            put_val(ws_cf, 37, col, f"=Scenarios!{scl}58", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_cf, 36, col, f"=IFERROR({cl}35/'Income Statement'!{cl}43,0)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL)

    # =========================================================================
    # TAB 6: WACC (EUR Gross-Capitalization WACC: E + D + P)
    # =========================================================================
    style_banner(ws_wacc, 1, "MTU AERO ENGINES AG (XETRA: MTX.DE | MTXGn.DE) — EUR WEIGHTED AVERAGE COST OF CAPITAL (WACC)", 6, title=True)
    ws_wacc.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Currency: EUR | Gross-Capitalization Weights (E + D + P, bounded 0%-100%, sum = 100%)").font = F_SUBTITLE

    style_banner(ws_wacc, 4, "1. COST OF EQUITY (CAPM — EUR DENOMINATED)", 6)
    style_col_headers(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source / Rationale", "Notes"])

    put_val(ws_wacc, 6, 1, "Risk-Free Rate (German 10-Year Bund Yield)", kind="label")
    put_val(ws_wacc, 6, 2, "Rf", kind="label", align="center")
    put_val(ws_wacc, 6, 3, 0.0325, kind="input", num_fmt=FMT_PCT2,
            comment="Source: German 10Y Bund yield late Nov 2026 (3.21%-3.28%, ING Think/Morningstar/Investing.com 2026-11-26).")
    put_val(ws_wacc, 6, 4, "%", kind="label", align="center")
    put_val(ws_wacc, 6, 5, "German 10Y Bund (Nov 25-27, 2026: 3.21%-3.28%)", kind="label", italic=True)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    put_val(ws_wacc, 7, 1, "Equity Beta (Blume-Adjusted Aerospace Propulsion)", kind="label")
    put_val(ws_wacc, 7, 2, "β", kind="label", align="center")
    put_val(ws_wacc, 7, 3, 0.95, kind="input", num_fmt=FMT_DEC2,
            comment="[ASSUMPTION] Conservative Blume-adjusted beta (MTX.DE raw 5Y beta = 0.846 per Yahoo Finance 2026-11-27; Safran 0.94).")
    put_val(ws_wacc, 7, 4, "x", kind="label", align="center")
    put_val(ws_wacc, 7, 5, "Raw 5Y Beta 0.85 (YF); Blume-adj. 0.90 -> 0.95 conservative", kind="label", italic=True)

    put_val(ws_wacc, 8, 1, "Equity Risk Premium (Mature Western Europe)", kind="label")
    put_val(ws_wacc, 8, 2, "ERP", kind="label", align="center")
    put_val(ws_wacc, 8, 3, 0.0550, kind="input", num_fmt=FMT_PCT2,
            comment="[ASSUMPTION] Institutional Damodaran/Germany ERP benchmark (5.50%).")
    put_val(ws_wacc, 8, 4, "%", kind="label", align="center")
    put_val(ws_wacc, 8, 5, "Institutional Eurozone / Germany ERP [ASSUMPTION]", kind="label", italic=True)

    put_val(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + β × ERP)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 9, 2, "Ke", kind="label", bold=True, align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 9, 3, "=C6+C7*C8", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 9, 4, "%", kind="label", align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    style_banner(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT (EUR INVESTMENT-GRADE BENCHMARK)", 6)
    put_val(ws_wacc, 12, 1, "Pre-Tax Cost of Debt (EUR Senior Unsecured Benchmark)", kind="label")
    put_val(ws_wacc, 12, 2, "Kd", kind="label", align="center")
    put_val(ws_wacc, 12, 3, 0.0400, kind="input", num_fmt=FMT_PCT2,
            comment="Source: MTU €750M 3.875% Senior Notes due Sep 2031 trading at 3.97% YTW (Nov 2026); Moody's Baa2 / Fitch BBB.")
    put_val(ws_wacc, 12, 4, "%", kind="label", align="center")
    put_val(ws_wacc, 12, 5, "MTU 3.875% 2031 Notes YTW 3.97% (Moody's Baa2 / Fitch BBB)", kind="label", italic=True)

    put_val(ws_wacc, 13, 1, "Marginal German Corporate Tax Rate", kind="label")
    put_val(ws_wacc, 13, 2, "t", kind="label", align="center")
    put_val(ws_wacc, 13, 3, 0.2950, kind="input", num_fmt=FMT_PCT2,
            comment="Source: German statutory corporate tax (15% + 5.5% SolZ + ~13.7% Munich Gewerbesteuer = 29.5%).")
    put_val(ws_wacc, 13, 4, "%", kind="label", align="center")
    put_val(ws_wacc, 13, 5, "German Statutory Combined Corporate + Trade Tax", kind="label", italic=True)

    put_val(ws_wacc, 14, 1, "After-Tax Cost of Debt = Kd × (1 - t)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 14, 2, "Kd(1-t)", kind="label", bold=True, align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 14, 3, "=C12*(1-C13)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 14, 4, "%", kind="label", align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    put_val(ws_wacc, 15, 1, "Cost of Preferred Stock (Kp — None Outstanding)", kind="label")
    put_val(ws_wacc, 15, 2, "Kp", kind="label", align="center")
    put_val(ws_wacc, 15, 3, 0.0, kind="input", num_fmt=FMT_PCT2)
    put_val(ws_wacc, 15, 4, "%", kind="label", align="center")

    style_banner(ws_wacc, 17, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P, EXCL. NCI)", 6)
    style_col_headers(ws_wacc, 18, ["Capital Tranche", "Symbol", "EUR M", "Weight %", "Cost %", "Weighted Cost"])

    put_val(ws_wacc, 19, 1, "Market Capitalization (Equity Value)", kind="label")
    put_val(ws_wacc, 19, 2, "E", kind="label", align="center")
    put_val(ws_wacc, 19, 3, "=DCF!C12", kind="link", num_fmt=FMT_EUR_M)
    put_val(ws_wacc, 19, 4, "=C19/$C$22", kind="formula", num_fmt=FMT_PCT2)
    put_val(ws_wacc, 19, 5, "=C9", kind="formula", num_fmt=FMT_PCT2)
    put_val(ws_wacc, 19, 6, "=D19*E19", kind="formula", num_fmt=FMT_PCT2)

    put_val(ws_wacc, 20, 1, "Total Gross Financial Debt (incl. IFRS 16 Leases)", kind="label")
    put_val(ws_wacc, 20, 2, "D", kind="label", align="center")
    put_val(ws_wacc, 20, 3, "=DCF!C13", kind="link", num_fmt=FMT_EUR_M)
    put_val(ws_wacc, 20, 4, "=C20/$C$22", kind="formula", num_fmt=FMT_PCT2)
    put_val(ws_wacc, 20, 5, "=C14", kind="formula", num_fmt=FMT_PCT2)
    put_val(ws_wacc, 20, 6, "=D20*E20", kind="formula", num_fmt=FMT_PCT2)

    put_val(ws_wacc, 21, 1, "Preferred Stock", kind="label")
    put_val(ws_wacc, 21, 2, "P", kind="label", align="center")
    put_val(ws_wacc, 21, 3, "=DCF!C14", kind="link", num_fmt=FMT_EUR_M)
    put_val(ws_wacc, 21, 4, "=C21/$C$22", kind="formula", num_fmt=FMT_PCT2)
    put_val(ws_wacc, 21, 5, "=C15", kind="formula", num_fmt=FMT_PCT2)
    put_val(ws_wacc, 21, 6, "=D21*E21", kind="formula", num_fmt=FMT_PCT2)

    put_val(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 22, 2, "Cap", kind="label", bold=True, align="center", border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 22, 3, "=SUM(C19:C21)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 22, 4, "=SUM(D19:D21)", kind="formula", bold=True, num_fmt=FMT_PCT2, border=BORDER_SUBTOTAL)

    # Canonical WACC output cell at WACC!C30 (matching dcf-model convention)
    style_banner(ws_wacc, 28, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)", 6)
    put_val(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_wacc, 30, 2, "WACC", kind="label", bold=True, align="center", fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_wacc, 30, 3, "=SUM(F19:F21)", kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_wacc, 30, 4, "%", kind="label", align="center", fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_wacc, 30, 5, "EUR Gross-Capitalization WACC (Linked to DCF!C19)", kind="label", italic=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Task 2 Statements & Single Scenarios!Case Selector)
    # =========================================================================
    style_banner(ws_dcf, 1, "MTU AERO ENGINES AG (XETRA: MTX.DE | MTXGn.DE) — DISCOUNTED CASH FLOW (DCF) VALUATION", 8, title=True)
    ws_dcf.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (except per-share €) | EOY Discounting (t = 1..5, TV at t = 5.0) | SBC Expensed").font = F_SUBTITLE

    # Scenario link banner
    put_val(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_dcf, 4, 2, "=Scenarios!C5", kind="link", bold=True, num_fmt=FMT_INT, fill=FILL_TOTAL, align="center")
    put_val(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=FILL_TOTAL, align="center")
    put_val(ws_dcf, 4, 4, "Valuation Date:", kind="label", bold=True)
    put_val(ws_dcf, 4, 5, "2026-11-27", kind="input", align="center", comment="Latest XETRA market close (2026-11-27).")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 1: Market Data, Balance Sheet Bridge Inputs & WACC Link (Rows 6-22)
    style_banner(ws_dcf, 6, "1. MARKET SNAPSHOT, CAPITAL STRUCTURE & DISCOUNT RATE INPUTS (EUR M)", 8)
    style_col_headers(ws_dcf, 7, ["Input / Parameter", "Units", "Value", "Source / Verification Note", "", "", "", ""])

    put_val(ws_dcf, 8, 1, "Current Share Price (XETRA: MTX.DE, 2026-11-27)", kind="label", bold=True)
    put_val(ws_dcf, 8, 2, "€/sh", kind="label", align="center")
    put_val(ws_dcf, 8, 3, 353.90, kind="input", bold=True, num_fmt=FMT_EUR_SH,
            comment="Source: Yahoo Finance / XETRA MTX.DE official closing price on 2026-11-27.")
    put_val(ws_dcf, 8, 4, "XETRA close 2026-11-27 (52W: €265.20 - €400.21)", kind="label", italic=True)
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")

    put_val(ws_dcf, 9, 1, "Basic Shares Outstanding (M)", kind="label")
    put_val(ws_dcf, 9, 2, "M", kind="label", align="center")
    put_val(ws_dcf, 9, 3, 53.871, kind="input", num_fmt=FMT_SHARES,
            comment="Source: MTU Basic Info (53,909,160 issued - 38,546 treasury = 53,870,614 basic shares).")
    put_val(ws_dcf, 9, 4, "53.909M issued less 0.039M treasury shares", kind="label", italic=True)

    put_val(ws_dcf, 10, 1, "Incremental Dilutive Shares (Options/Convertibles If-Converted)", kind="label")
    put_val(ws_dcf, 10, 2, "M", kind="label", align="center")
    put_val(ws_dcf, 10, 3, "=IF(C8>578.29,600/578.29,0)", kind="formula", num_fmt=FMT_SHARES,
            comment="€600M 2033 CB strike €578.29 is 63.4% OTM vs €353.90 -> anti-dilutive (0 shares); full debt kept in Gross Debt.")
    put_val(ws_dcf, 10, 4, "2033 €600M CB anti-dilutive at €578.29 strike (kept in Debt)", kind="label", italic=True)

    put_val(ws_dcf, 11, 1, "Fully Diluted Shares Outstanding (M)", kind="label", bold=True)
    put_val(ws_dcf, 11, 2, "M", kind="label", align="center")
    put_val(ws_dcf, 11, 3, "=C9+C10", kind="formula", bold=True, num_fmt=FMT_SHARES)
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")

    put_val(ws_dcf, 12, 1, "Current Market Capitalization", kind="label", bold=True)
    put_val(ws_dcf, 12, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 12, 3, "=C8*C11", kind="formula", bold=True, num_fmt=FMT_EUR_M)
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")

    put_val(ws_dcf, 13, 1, "Total Gross Financial Debt (incl. €470M IFRS 16 Leases)", kind="label")
    put_val(ws_dcf, 13, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 13, 3, "='Balance Sheet'!F44", kind="link", num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 13, 4, "Sep 30, 2026: €2,200M Corp Debt + €470M IFRS 16 Leases", kind="label", italic=True)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")

    put_val(ws_dcf, 14, 1, "Preferred Stock", kind="label")
    put_val(ws_dcf, 14, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 14, 3, 0.0, kind="input", num_fmt=FMT_EUR_M)
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")

    put_val(ws_dcf, 15, 1, "Non-Controlling Interests (NCI)", kind="label")
    put_val(ws_dcf, 15, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 15, 3, "='Balance Sheet'!F36", kind="link", num_fmt=FMT_EUR_M)
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")

    put_val(ws_dcf, 16, 1, "Cash & Cash Equivalents (Sep 30, 2026)", kind="label")
    put_val(ws_dcf, 16, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 16, 3, "='Balance Sheet'!F6", kind="link", num_fmt=FMT_EUR_M)
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")

    put_val(ws_dcf, 17, 1, "Unconsolidated Equity Investments (Excl. — Already in EBIT/UFCF)", kind="label")
    put_val(ws_dcf, 17, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 17, 3, 0.0, kind="input", num_fmt=FMT_EUR_M,
            comment="€664M equity-method JVs (Zhuhai/EME Aero) are included inside MTU EBIT/UFCF -> €0 added to avoid double-counting.")
    put_val(ws_dcf, 17, 4, "€664M JVs capitalized inside EBIT/UFCF (no double-count)", kind="label", italic=True)

    put_val(ws_dcf, 18, 1, "Current Enterprise Value (EV)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 18, 2, "€M", kind="label", align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")

    put_val(ws_dcf, 19, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_dcf, 19, 2, "%", kind="label", align="center", fill=FILL_TOTAL)
    put_val(ws_dcf, 19, 3, "=WACC!C30", kind="link", bold=True, num_fmt=FMT_PCT2, fill=FILL_TOTAL)
    put_val(ws_dcf, 19, 4, "Single source from WACC!C30 (EUR gross-debt WACC)", kind="label", italic=True)

    put_val(ws_dcf, 20, 1, "Terminal Growth Rate (g)", kind="label", bold=True)
    put_val(ws_dcf, 20, 2, "%", kind="label", align="center")
    put_val(ws_dcf, 20, 3, "=Scenarios!D61", kind="link", bold=True, num_fmt=FMT_PCT2)
    put_val(ws_dcf, 20, 4, "Dynamic via Scenarios!Case (Bear 2.0%, Base 2.5%, Bull 3.0%)", kind="label", italic=True)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$20")

    put_val(ws_dcf, 21, 1, "Terminal Exit EV/EBITDA Multiple", kind="label", bold=True)
    put_val(ws_dcf, 21, 2, "x", kind="label", align="center")
    put_val(ws_dcf, 21, 3, "=Scenarios!D62", kind="link", bold=True, num_fmt=FMT_MULT)
    put_val(ws_dcf, 21, 4, "Cross-check multiple (Bear 11.5x, Base 14.0x, Bull 16.0x)", kind="label", italic=True)

    put_val(ws_dcf, 22, 1, "EUR/USD FX Reference Rate (2026-11-27)", kind="label")
    put_val(ws_dcf, 22, 2, "USD/EUR", kind="label", align="center")
    put_val(ws_dcf, 22, 3, 1.0972, kind="input", num_fmt=FMT_DEC4, comment="Source: Yahoo Finance EURUSD=X close 2026-11-27.")
    add_defined_name(wb, "Val_FXRate", "DCF", "$C$22")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projections (Rows 24-40)
    # Columns: C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    style_banner(ws_dcf, 24, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (EUR M — LIVE FROM 3-STATEMENT MODEL)", 8)
    style_col_headers(ws_dcf, 25, ["UFCF Build (€M)", "Units"] + proj_years + ["5Y Total"])

    put_val(ws_dcf, 26, 1, "Revenue (IFRS / Adjusted)", kind="label", bold=True)
    put_val(ws_dcf, 27, 1, "EBIT (Operating Income incl. JVs, SBC Expensed)", kind="label", bold=True)
    put_val(ws_dcf, 28, 1, "   EBIT Margin (%)", kind="label", italic=True)
    put_val(ws_dcf, 29, 1, "Less: Cash Taxes on EBIT (EBIT × Effective Tax Rate)", kind="label")
    put_val(ws_dcf, 30, 1, "NOPAT (Net Operating Profit After Tax)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 31, 1, "Plus: Depreciation & Amortization", kind="label")
    put_val(ws_dcf, 32, 1, "Less: Capital Expenditures (PP&E & Intangibles)", kind="label")
    put_val(ws_dcf, 33, 1, "Less: Increase in Net Working Capital (ex-GTF Settlement)", kind="label")
    put_val(ws_dcf, 34, 1, "Less: GTF Powder Metal Cash Outflow Settlement", kind="label")
    put_val(ws_dcf, 35, 1, "Unlevered Free Cash Flow (UFCF)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_dcf, 36, 1, "   UFCF Margin (% of Revenue)", kind="label", italic=True)
    put_val(ws_dcf, 37, 1, "Memo: EBITDA (IFRS)", kind="label")
    put_val(ws_dcf, 38, 1, "Discount Period (EOY Convention: t = 1.0 .. 5.0)", kind="label")
    put_val(ws_dcf, 39, 1, "Discount Factor = 1 / (1 + WACC)^t", kind="label")
    put_val(ws_dcf, 40, 1, "Present Value of Explicit UFCF", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    for r_u in [26,27,29,30,31,32,33,34,35,37,40]:
        put_val(ws_dcf, r_u, 2, "€M", kind="label", align="center")
    for r_p in [28,36]:
        put_val(ws_dcf, r_p, 2, "%", kind="label", align="center")
    put_val(ws_dcf, 38, 2, "Yrs", kind="label", align="center")
    put_val(ws_dcf, 39, 2, "x", kind="label", align="center")

    for j in range(5):
        col = 3 + j  # C..G
        cl = get_column_letter(col)
        is_cl = get_column_letter(7 + j)  # G..K on IS/CF/BS
        sc_cl = get_column_letter(4 + j)  # D..H on Scenarios
        put_val(ws_dcf, 26, col, f"='Income Statement'!{is_cl}6", kind="link", bold=True, num_fmt=FMT_EUR_M)
        put_val(ws_dcf, 27, col, f"='Income Statement'!{is_cl}18", kind="link", bold=True, num_fmt=FMT_EUR_M)
        put_val(ws_dcf, 28, col, f"=IFERROR({cl}27/{cl}26,0)", kind="formula", italic=True, num_fmt=FMT_PCT)
        put_val(ws_dcf, 29, col, f"=-MAX(0,{cl}27*Scenarios!{sc_cl}59)", kind="formula", num_fmt=FMT_EUR_M)
        put_val(ws_dcf, 30, col, f"={cl}27+{cl}29", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, 31, col, f"='Income Statement'!{is_cl}20", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_dcf, 32, col, f"='Cash Flow Statement'!{is_cl}16", kind="link", num_fmt=FMT_EUR_M)
        # Working capital cash flow excl. GTF cash outflow (CF rows 8:12 sum minus GTF cash outflow in Scenarios row 58)
        put_val(ws_dcf, 33, col, f"=SUM('Cash Flow Statement'!{is_cl}8:{is_cl}12)-Scenarios!{sc_cl}58", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_dcf, 34, col, f"=Scenarios!{sc_cl}58", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_dcf, 35, col, f"={cl}30+{cl}31+{cl}32+{cl}33+{cl}34", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_TOTAL)
        put_val(ws_dcf, 36, col, f"=IFERROR({cl}35/{cl}26,0)", kind="formula", italic=True, num_fmt=FMT_PCT)
        put_val(ws_dcf, 37, col, f"='Income Statement'!{is_cl}21", kind="link", num_fmt=FMT_EUR_M)
        put_val(ws_dcf, 38, col, float(j + 1), kind="input", num_fmt="0.0",
                comment="EOY discounting convention (t = 1.0..5.0; Terminal Value at t = 5.0)." if j == 0 else None)
        put_val(ws_dcf, 39, col, f"=1/(1+$C$19)^{cl}38", kind="formula", num_fmt=FMT_DEC4)
        put_val(ws_dcf, 40, col, f"={cl}35*{cl}39", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)

    # 5Y Totals in Col H
    for r_tot in [26, 27, 30, 31, 32, 33, 34, 35, 37, 40]:
        put_val(ws_dcf, r_tot, 8, f"=SUM(C{r_tot}:G{r_tot})", kind="formula", bold=(r_tot in (35, 40)), num_fmt=FMT_EUR_M,
                fill=FILL_TOTAL if r_tot in (35, 40) else None)

    # Section 3: Terminal Value & Equity Bridge — Primary Perpetuity Growth vs. Exit Multiple Cross-Check (Rows 42-60)
    style_banner(ws_dcf, 42, "3. TERMINAL VALUE, ENTERPRISE VALUE & EQUITY BRIDGE (EOY DISCOUNTING t = 5.0)", 8)
    style_col_headers(ws_dcf, 43, ["Valuation Bridge Component", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes", "", "", ""])

    put_val(ws_dcf, 44, 1, "PV of Explicit 5-Year UFCF (FY26E-FY30E)", kind="label")
    put_val(ws_dcf, 44, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 44, 3, "=SUM(C40:G40)", kind="formula", num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 44, 4, "=SUM(C40:G40)", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_dcf, 45, 1, "Undiscounted Terminal Value (at EOY FY2030E)", kind="label")
    put_val(ws_dcf, 45, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 45, 3, "=IF(C19<=C20,\"NM\",G35*(1+C20)/(C19-C20))", kind="formula", num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 45, 4, "=G37*C21", kind="formula", num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 45, 5, "Gordon Growth: UFCF_30*(1+g)/(WACC-g) | Exit: EBITDA_30*Mult", kind="label", italic=True)

    put_val(ws_dcf, 46, 1, "PV of Terminal Value (EOY t = 5.0)", kind="label", bold=True)
    put_val(ws_dcf, 46, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 46, 3, "=C45/(1+$C$19)^$G$38", kind="formula", bold=True, num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 46, 4, "=D45/(1+$C$19)^$G$38", kind="formula", bold=True, num_fmt=FMT_EUR_M)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$46")

    put_val(ws_dcf, 47, 1, "Implied Enterprise Value (EV)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 47, 2, "€M", kind="label", align="center", fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 47, 3, "=C44+C46", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 47, 4, "=D44+D46", kind="formula", bold=True, num_fmt=FMT_EUR_M, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$47")

    put_val(ws_dcf, 48, 1, "   Terminal Value % of Enterprise Value (Diagnostic)", kind="label", italic=True)
    put_val(ws_dcf, 48, 2, "%", kind="label", align="center")
    put_val(ws_dcf, 48, 3, "=IFERROR(C46/C47,0)", kind="formula", italic=True, num_fmt=FMT_PCT)
    put_val(ws_dcf, 48, 4, "=IFERROR(D46/D47,0)", kind="formula", italic=True, num_fmt=FMT_PCT)
    put_val(ws_dcf, 48, 5, "Above 50-70% mature benchmark due to FY26 GTF drag & post-2027 FCF ramp", kind="label", italic=True)

    put_val(ws_dcf, 49, 1, "   Implied Exit EV/EBITDA (FY30E) / Implied Perpetuity g", kind="label", italic=True)
    put_val(ws_dcf, 49, 2, "x / %", kind="label", align="center")
    put_val(ws_dcf, 49, 3, "=IFERROR(C45/G37,0)", kind="formula", italic=True, num_fmt=FMT_MULT)
    put_val(ws_dcf, 49, 4, "=IFERROR((D45*C19-G35)/(D45+G35),0)", kind="formula", italic=True, num_fmt=FMT_PCT2)

    put_val(ws_dcf, 50, 1, "Less: Total Gross Financial Debt (incl. €470M IFRS 16 Leases)", kind="label")
    put_val(ws_dcf, 50, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 50, 3, "=-$C$13", kind="formula", num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 50, 4, "=-$C$13", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_dcf, 51, 1, "Less: Preferred Stock", kind="label")
    put_val(ws_dcf, 51, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 51, 3, "=-$C$14", kind="formula", num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 51, 4, "=-$C$14", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_dcf, 52, 1, "Less: Non-Controlling Interests (NCI)", kind="label")
    put_val(ws_dcf, 52, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 52, 3, "=-$C$15", kind="formula", num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 52, 4, "=-$C$15", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_dcf, 53, 1, "Plus: Cash & Cash Equivalents", kind="label")
    put_val(ws_dcf, 53, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 53, 3, "=$C$16", kind="formula", num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 53, 4, "=$C$16", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_dcf, 54, 1, "Plus: Non-Operating Equity Investments (excl. EBIT-included JVs)", kind="label")
    put_val(ws_dcf, 54, 2, "€M", kind="label", align="center")
    put_val(ws_dcf, 54, 3, "=$C$17", kind="formula", num_fmt=FMT_EUR_M)
    put_val(ws_dcf, 54, 4, "=$C$17", kind="formula", num_fmt=FMT_EUR_M)

    put_val(ws_dcf, 55, 1, "Implied Equity Value", kind="label", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 55, 2, "€M", kind="label", align="center", border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 55, 3, "=C47+SUM(C50:C54)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 55, 4, "=D47+SUM(D50:D54)", kind="formula", bold=True, num_fmt=FMT_EUR_M, border=BORDER_SUBTOTAL)

    put_val(ws_dcf, 56, 1, "Fully Diluted Shares Outstanding", kind="label")
    put_val(ws_dcf, 56, 2, "M", kind="label", align="center")
    put_val(ws_dcf, 56, 3, "=$C$11", kind="formula", num_fmt=FMT_SHARES)
    put_val(ws_dcf, 56, 4, "=$C$11", kind="formula", num_fmt=FMT_SHARES)

    put_val(ws_dcf, 57, 1, "Implied Share Price (€)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_dcf, 57, 2, "€/sh", kind="label", align="center", fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_dcf, 57, 3, "=C55/C56", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_dcf, 57, 4, "=D55/D56", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_TOTAL)

    put_val(ws_dcf, 58, 1, "Implied Upside / (Downside) vs. €353.90", kind="label", bold=True)
    put_val(ws_dcf, 58, 2, "%", kind="label", align="center")
    put_val(ws_dcf, 58, 3, "=C57/$C$8-1", kind="formula", bold=True, num_fmt=FMT_PCT)
    put_val(ws_dcf, 58, 4, "=D57/$C$8-1", kind="formula", bold=True, num_fmt=FMT_PCT)

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth Rate (g) (Rows 61-68)
    style_banner(ws_dcf, 61, "4. LIVE-FORMULA 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (€): WACC × TERMINAL GROWTH RATE (g)", 8)
    put_val(ws_dcf, 62, 1, "WACC \\ Terminal Growth (g)", kind="label", bold=True, fill=FILL_COL_HDR, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 62, 2, "WACC", kind="label", bold=True, align="center", fill=FILL_COL_HDR, border=BORDER_SUBTOTAL)

    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, goff in enumerate(g_offsets):
        col = 3 + j  # C..G
        expr = f"=$C$20{goff:+.4f}" if goff != 0 else "=$C$20"
        put_val(ws_dcf, 62, col, expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_COL_HDR, border=BORDER_SUBTOTAL)

    for i, woff in enumerate(w_offsets):
        r = 63 + i  # 63..67
        put_val(ws_dcf, r, 1, f"WACC {woff*10000:+.0f} bps" if woff != 0 else "Base WACC", kind="label", bold=(woff == 0))
        w_expr = f"=$C$19{woff:+.4f}" if woff != 0 else "=$C$19"
        put_val(ws_dcf, r, 2, w_expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_COL_HDR, border=BORDER_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT formula (EOY discounting, matches C57 exactly at center E65!)
            f_str = (
                f'=IF($B{r}<={cl}$62,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$35*(1+{cl}$62)/($B{r}-{cl}$62))/(1+$B{r})^$G$38'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            is_center = (i == 2 and j == 2)
            put_val(ws_dcf, r, col, f_str, kind="formula", bold=is_center, num_fmt=FMT_EUR_SH,
                    fill=FILL_TOTAL if is_center else FILL_WHITE, border=BORDER_BOX)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC × Exit EV/EBITDA Multiple (Rows 70-77)
    style_banner(ws_dcf, 70, "5. LIVE-FORMULA 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (€): WACC × EXIT EV/EBITDA MULTIPLE", 8)
    put_val(ws_dcf, 71, 1, "WACC \\ Exit EV/EBITDA Multiple", kind="label", bold=True, fill=FILL_COL_HDR, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 71, 2, "WACC", kind="label", bold=True, align="center", fill=FILL_COL_HDR, border=BORDER_SUBTOTAL)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        expr = f"=$C$21{moff:+.1f}" if moff != 0 else "=$C$21"
        put_val(ws_dcf, 71, col, expr, kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_COL_HDR, border=BORDER_SUBTOTAL)

    for i, woff in enumerate(w_offsets):
        r = 72 + i
        put_val(ws_dcf, r, 1, f"WACC {woff*10000:+.0f} bps" if woff != 0 else "Base WACC", kind="label", bold=(woff == 0))
        w_expr = f"=$C$19{woff:+.4f}" if woff != 0 else "=$C$19"
        put_val(ws_dcf, r, 2, w_expr, kind="formula", bold=True, num_fmt=FMT_PCT2, fill=FILL_COL_HDR, border=BORDER_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            f_str = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$37*{cl}$71)/(1+$B{r})^$G$38'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            is_center = (i == 2 and j == 2)
            put_val(ws_dcf, r, col, f_str, kind="formula", bold=is_center, num_fmt=FMT_EUR_SH,
                    fill=FILL_TOTAL if is_center else FILL_WHITE, border=BORDER_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (MTU + 8 Global Aero Propulsion & Defense Peers)
    # =========================================================================
    style_banner(ws_comp, 1, "MTU AERO ENGINES AG — AEROSPACE PROPULSION & DEFENSE COMPARABLE COMPANY ANALYSIS", 13, title=True)
    ws_comp.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | All Monetary Values Converted to EUR Millions at 2026-11-27 FX (EUR/USD 1.0972, GBP/EUR 1.1904) | Source: Yahoo Finance").font = F_SUBTITLE

    style_banner(ws_comp, 4, "A. PEER GROUP OPERATING METRICS & TRADING VALUATION MULTIPLES (EUR M, AS OF 2026-11-27)", 13)
    comp_headers = [
        "Company", "Ticker", "Mkt Cap (€M)", "Enterprise Value (€M)", "LTM Revenue (€M)",
        "Rev Growth (%)", "Gross Margin (%)", "LTM EBITDA (€M)", "EBITDA Margin (%)",
        "EV / Revenue (LTM)", "EV / EBITDA (LTM)", "Trailing P/E", "Forward P/E"
    ]
    style_col_headers(ws_comp, 5, comp_headers)

    peers_only = [p for p in peer_data["peers"] if p["ticker"] != "MTX.DE"]
    clean_names = {
        "SAF.PA": "Safran S.A.",
        "GE":     "GE Aerospace",
        "RR.L":   "Rolls-Royce Holdings",
        "RTX":    "RTX Corporation",
        "HWM":    "Howmet Aerospace",
        "TDG":    "TransDigm Group",
        "AIR.PA": "Airbus SE",
        "BA.L":   "BAE Systems plc",
    }

    # Rows 6..13: 8 Peers
    for idx, p in enumerate(peers_only):
        r = 6 + idx
        tkr = p["ticker"]
        put_val(ws_comp, r, 1, clean_names.get(tkr, p["name"]), kind="label", bold=True)
        put_val(ws_comp, r, 2, tkr, kind="label", align="center")
        put_val(ws_comp, r, 3, p["mcap_eur_m"], kind="input", num_fmt=FMT_EUR_INT,
                comment=f"Source: Yahoo Finance {tkr} close 2026-11-27 converted to EUR M.")
        put_val(ws_comp, r, 4, p["ev_eur_m"], kind="input", num_fmt=FMT_EUR_INT)
        put_val(ws_comp, r, 5, p["rev_eur_m"], kind="input", num_fmt=FMT_EUR_INT)
        put_val(ws_comp, r, 6, p["rev_growth"] if p["rev_growth"] is not None else 0.08, kind="input", num_fmt=FMT_PCT)
        put_val(ws_comp, r, 7, p["gross_margin"] if p["gross_margin"] is not None else 0.25, kind="input", num_fmt=FMT_PCT)
        put_val(ws_comp, r, 8, p["ebitda_eur_m"], kind="input", num_fmt=FMT_EUR_INT)
        # Live formulas for EBITDA Margin, EV/Rev, EV/EBITDA!
        put_val(ws_comp, r, 9, f"=IF(E{r}<=0,\"NM\",IFERROR(H{r}/E{r},\"NM\"))", kind="formula", num_fmt=FMT_PCT)
        put_val(ws_comp, r, 10, f"=IF(E{r}<=0,\"NM\",IFERROR(D{r}/E{r},\"NM\"))", kind="formula", num_fmt=FMT_MULT)
        put_val(ws_comp, r, 11, f"=IF(H{r}<=0,\"NM\",IFERROR(D{r}/H{r},\"NM\"))", kind="formula", num_fmt=FMT_MULT)
        put_val(ws_comp, r, 12, p["trailing_pe"] if p["trailing_pe"] else "NM", kind="input", num_fmt=FMT_MULT)
        put_val(ws_comp, r, 13, p["forward_pe"] if p["forward_pe"] else "NM", kind="input", num_fmt=FMT_MULT)

    # Row 14: Blank separator (per comps-analysis skill)
    # Rows 15..19: Mandatory Statistics Block (Max, 75th, Median, 25th, Min) over rows 6:13
    stat_rows = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median",          "MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = (lbl == "Median")
        fill_s = FILL_TOTAL if is_med else FILL_INPUT
        put_val(ws_comp, r, 1, lbl, kind="label", bold=is_med, fill=fill_s)
        put_val(ws_comp, r, 2, "—", kind="label", align="center", fill=fill_s)
        for col in [3, 4, 5, 8]:
            put_val(ws_comp, r, col, "—", kind="label", align="center", fill=fill_s)
        for col, fmt in [(6, FMT_PCT), (7, FMT_PCT), (9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_MULT)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE3":
                expr = f"=QUARTILE({cl}6:{cl}13,3)"
            elif fn == "QUARTILE1":
                expr = f"=QUARTILE({cl}6:{cl}13,1)"
            else:
                expr = f"={fn}({cl}6:{cl}13)"
            put_val(ws_comp, r, col, expr, kind="formula", bold=is_med, num_fmt=fmt, fill=fill_s)

    # Row 21: Target Company (MTU Aero Engines — Live Links from Model!)
    put_val(ws_comp, 21, 1, "MTU Aero Engines AG (Subject — IFRS LTM / FY27E Fwd)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 2, "MTX.DE", kind="label", bold=True, align="center", fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 3, "=DCF!C12", kind="link", bold=True, num_fmt=FMT_EUR_INT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 4, "=DCF!C18", kind="link", bold=True, num_fmt=FMT_EUR_INT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 5, "='Income Statement'!F6", kind="link", bold=True, num_fmt=FMT_EUR_INT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 6, "='Revenue Model'!G15", kind="link", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 7, "='Income Statement'!F10", kind="link", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 8, "='Income Statement'!F21", kind="link", bold=True, num_fmt=FMT_EUR_INT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 9, "=H21/E21", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 10, "=D21/E21", kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 11, "=D21/H21", kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 12, "=DCF!C8/'Income Statement'!E36", kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_comp, 21, 13, "=DCF!C8/'Income Statement'!H36", kind="formula", bold=True, num_fmt=FMT_MULT, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Section B: Implied MTU Valuation via Peer-Discounted Multiples (Rows 23-32)
    style_banner(ws_comp, 23, "B. IMPLIED MTU AERO ENGINES VALUATION FROM TRADING COMPARABLES (EUR)", 13)
    style_col_headers(ws_comp, 24, ["Methodology", "MTU Metric (€M / €)", "Low Mult", "Base Mult", "High Mult",
                                   "Implied Low (€/sh)", "Implied Base (€/sh)", "Implied High (€/sh)", "Rationale vs. Peer Median", "", "", "", ""])

    # Row 25: FY2027E EV/EBITDA (Conservative discount to 19.3x peer median -> Low 11.5x, Base 13.0x, High 14.5x)
    put_val(ws_comp, 25, 1, "Trading Comps — FY2027E EV/EBITDA", kind="label", bold=True)
    put_val(ws_comp, 25, 2, "='Income Statement'!H21", kind="link", num_fmt=FMT_EUR_M)
    put_val(ws_comp, 25, 3, 11.5, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] ~40% discount to 19.3x peer median reflecting MRO mix.")
    put_val(ws_comp, 25, 4, 13.0, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] ~32% structural discount to 19.3x peer median (68% MRO mix & P&W concentration).")
    put_val(ws_comp, 25, 5, 14.5, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] ~25% discount to peer median as GTF cash drag ends.")
    for j, mcol in enumerate(["C", "D", "E"]):
        put_val(ws_comp, 25, 6 + j, f"=(B25*{mcol}25-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11",
                kind="formula", bold=(j == 1), num_fmt=FMT_EUR_SH)
    put_val(ws_comp, 25, 9, "~32% discount to 19.3x peer median (MRO mix & P&W concentration)", kind="label", italic=True)

    # Row 26: FY2027E P/E (Conservative discount to 24.4x peer forward P/E -> Low 18.0x, Base 21.0x, High 24.0x)
    put_val(ws_comp, 26, 1, "Trading Comps — FY2027E Diluted P/E", kind="label", bold=True)
    put_val(ws_comp, 26, 2, "='Income Statement'!H36", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_comp, 26, 3, 18.0, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] 10Y historical MTU trough-to-mid P/E multiple.")
    put_val(ws_comp, 26, 4, 21.0, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] ~14% discount to 24.4x aerospace peer forward P/E median.")
    put_val(ws_comp, 26, 5, 24.0, kind="input", num_fmt=FMT_MULT, comment="[ASSUMPTION] Broadly in line with Safran (24.3x) / RTX (24.5x) forward P/E.")
    for j, mcol in enumerate(["C", "D", "E"]):
        put_val(ws_comp, 26, 6 + j, f"=B26*{mcol}26", kind="formula", bold=(j == 1), num_fmt=FMT_EUR_SH)
    put_val(ws_comp, 26, 9, "~14% discount to 24.4x peer forward P/E median (Safran 24.3x)", kind="label", italic=True)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Headline Target Price, Rating, Football Field & Scenarios)
    # =========================================================================
    style_banner(ws_val, 1, "MTU AERO ENGINES AG (XETRA: MTX.DE | MTXGn.DE) — EXECUTIVE VALUATION SUMMARY", 8, title=True)
    ws_val.cell(2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Currency: EUR | Market Close: 2026-11-27 | Report Date: 2026-11-30").font = F_SUBTITLE

    style_banner(ws_val, 4, "1. HEADLINE RECOMMENDATION & MARKET METRICS", 8)
    put_val(ws_val, 5, 1, "Investment Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_val, 5, 2, '=IF(B8>=0.15,"BUY",IF(B8<=-0.10,"SELL","HOLD"))', kind="formula", bold=True, fill=FILL_TOTAL, align="center", border=BORDER_BOX)
    put_val(ws_val, 5, 4, "Market Capitalization (€M)", kind="label", bold=True)
    put_val(ws_val, 5, 5, "=DCF!C12", kind="link", bold=True, num_fmt=FMT_EUR_M)

    put_val(ws_val, 6, 1, "Current Share Price (XETRA: MTX.DE, 2026-11-27)", kind="label", bold=True)
    put_val(ws_val, 6, 2, "=DCF!C8", kind="link", bold=True, num_fmt=FMT_EUR_SH)
    put_val(ws_val, 6, 4, "Enterprise Value (€M)", kind="label", bold=True)
    put_val(ws_val, 6, 5, "=DCF!C18", kind="link", bold=True, num_fmt=FMT_EUR_M)

    put_val(ws_val, 7, 1, "12-Month Target Price (Rounded to Nearest €1.00)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_val, 7, 2, "=ROUND(D18,0)", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_BOX)
    put_val(ws_val, 7, 4, "Blended Target Price (Unrounded Raw)", kind="label")
    put_val(ws_val, 7, 5, "=D18", kind="formula", num_fmt=FMT_EUR_SH)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$7")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$E$7")

    put_val(ws_val, 8, 1, "Implied 12-Month Return (%)", kind="label", bold=True, fill=FILL_TOTAL)
    put_val(ws_val, 8, 2, "=B7/B6-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL)
    put_val(ws_val, 8, 4, "52-Week Trading Range (€)", kind="label")
    put_val(ws_val, 8, 5, "€265.20 - €400.21", kind="input", align="right")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$8")

    # Section 2: Weighted Valuation Methodology Reconciliation & Football Field Inputs (Rows 11-21)
    style_banner(ws_val, 11, "2. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD INPUTS (€ / SHARE)", 8)
    style_col_headers(ws_val, 12, ["Valuation Methodology", "Weight", "Low (€)", "Base (€)", "High (€)", "Weighted Base (€)", "Basis / Parameters", ""])

    # Row 13: DCF Perpetuity Growth (50%) — Low = WACC+50bps & g-50bps (D66), Base = C57, High = WACC-50bps & g+50bps (F64)
    put_val(ws_val, 13, 1, "DCF — Perpetuity Growth (Primary)", kind="label", bold=True)
    put_val(ws_val, 13, 2, 0.50, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 50% primary weight on intrinsic DCF (captures post-2027 FCF inflection).")
    put_val(ws_val, 13, 3, "=DCF!D66", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 13, 4, "=DCF!C57", kind="link", bold=True, num_fmt=FMT_EUR_SH)
    put_val(ws_val, 13, 5, "=DCF!F64", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 13, 6, "=B13*D13", kind="formula", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 13, 7, "EUR WACC 7.78%, g 2.50% (±50bps range), EOY t=5.0", kind="label", italic=True)

    # Row 14: Trading Comps — FY2027E EV/EBITDA (25%)
    put_val(ws_val, 14, 1, "Trading Comps — FY2027E EV/EBITDA", kind="label", bold=True)
    put_val(ws_val, 14, 2, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% weight on EV/EBITDA peer valuation (11.5x-14.5x vs 19.3x peer median).")
    put_val(ws_val, 14, 3, "='Comparable Companies'!F25", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 14, 4, "='Comparable Companies'!G25", kind="link", bold=True, num_fmt=FMT_EUR_SH)
    put_val(ws_val, 14, 5, "='Comparable Companies'!H25", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 14, 6, "=B14*D14", kind="formula", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 14, 7, "11.5x / 13.0x / 14.5x FY27E EBITDA (€2,045M)", kind="label", italic=True)

    # Row 15: Trading Comps — FY2027E P/E (25%)
    put_val(ws_val, 15, 1, "Trading Comps — FY2027E Diluted P/E", kind="label", bold=True)
    put_val(ws_val, 15, 2, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% weight on forward P/E (18.0x-24.0x vs 24.4x peer median).")
    put_val(ws_val, 15, 3, "='Comparable Companies'!F26", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 15, 4, "='Comparable Companies'!G26", kind="link", bold=True, num_fmt=FMT_EUR_SH)
    put_val(ws_val, 15, 5, "='Comparable Companies'!H26", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 15, 6, "=B15*D15", kind="formula", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 15, 7, "18.0x / 21.0x / 24.0x FY27E Diluted EPS", kind="label", italic=True)

    # Row 16: DCF Exit Multiple (0% Cross-Check)
    put_val(ws_val, 16, 1, "DCF — Exit EV/EBITDA Multiple (Cross-Check)", kind="label")
    put_val(ws_val, 16, 2, 0.00, kind="input", num_fmt=FMT_PCT)
    put_val(ws_val, 16, 3, "=DCF!D75", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 16, 4, "=DCF!D57", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 16, 5, "=DCF!F73", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 16, 6, "=B16*D16", kind="formula", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 16, 7, "13.0x / 14.0x / 15.0x FY30E EBITDA (0% weight cross-check)", kind="label", italic=True)

    # Row 17: 52-Week Trading Range (0% Reference)
    put_val(ws_val, 17, 1, "52-Week Trading Range (Reference Only)", kind="label")
    put_val(ws_val, 17, 2, 0.00, kind="input", num_fmt=FMT_PCT)
    put_val(ws_val, 17, 3, 265.20, kind="input", num_fmt=FMT_EUR_SH, comment="Source: Yahoo Finance MTX.DE 52-week low as of 2026-11-27.")
    put_val(ws_val, 17, 4, "=DCF!C8", kind="link", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 17, 5, 400.21, kind="input", num_fmt=FMT_EUR_SH, comment="Source: Yahoo Finance MTX.DE 52-week high as of 2026-11-27.")
    put_val(ws_val, 17, 6, "=B17*D17", kind="formula", num_fmt=FMT_EUR_SH)
    put_val(ws_val, 17, 7, "XETRA 52W range through 2026-11-27", kind="label", italic=True)

    # Row 18: Blended Valuation Summary Row
    put_val(ws_val, 18, 1, "Blended 12-Month Target Price (Weighted)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 18, 2, "=SUM(B13:B17)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 18, 3, "=SUMPRODUCT(B13:B17,C13:C17)", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 18, 4, "=SUM(F13:F17)", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 18, 5, "=SUMPRODUCT(B13:B17,E13:E17)", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 18, 6, "=D18", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 18, 7, "Rounded Headline 12M Target: =ROUND(D18,0)", kind="label", italic=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Section 3: Bear / Base / Bull Scenario Valuation Cross-Check (Rows 21-26)
    style_banner(ws_val, 21, "3. BEAR / BASE / BULL SCENARIO VALUATION & PROBABILITY-WEIGHTED CROSS-CHECK", 8)
    style_col_headers(ws_val, 22, ["Scenario", "Probability", "FY25-30E Rev CAGR", "FY30E EBIT Mgn", "DCF Value (€)", "Blended Value (€)", "Weighted Contrib. (€)", "Implied Return"])

    scen_val_rows = [
        (23, "Bear Case (Case = 1)", 0.20, 0.064, 0.135, 293.48, 343.35, "Slower GTF ramp, FX 1.22, muted MRO margin"),
        (24, "Base Case (Case = 2)", 0.60, 0.092, 0.153, "=DCF!C57", "=D18", "Full CMD 2030 delivery & 2027 FCF inflection"),
        (25, "Bull Case (Case = 3)", 0.20, 0.118, 0.166, 539.72, 519.72, "GTF Advantage upside, NATO defense & MRO >9.5%"),
    ]
    for r, lbl, prob, cagr, mgn, dcf_v, bl_v, note in scen_val_rows:
        is_b = (r == 24)
        put_val(ws_val, r, 1, lbl, kind="label", bold=is_b)
        put_val(ws_val, r, 2, prob, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight." if r == 23 else None)
        put_val(ws_val, r, 3, cagr, kind="input", num_fmt=FMT_PCT)
        put_val(ws_val, r, 4, mgn, kind="input", num_fmt=FMT_PCT)
        put_val(ws_val, r, 5, dcf_v, kind="link" if isinstance(dcf_v, str) else "input", bold=is_b, num_fmt=FMT_EUR_SH)
        put_val(ws_val, r, 6, bl_v, kind="formula" if isinstance(bl_v, str) else "input", bold=is_b, num_fmt=FMT_EUR_SH)
        put_val(ws_val, r, 7, f"=B{r}*F{r}", kind="formula", bold=is_b, num_fmt=FMT_EUR_SH)
        put_val(ws_val, r, 8, f"=F{r}/$B$6-1", kind="formula", bold=is_b, num_fmt=FMT_PCT)

    put_val(ws_val, 26, 1, "Probability-Weighted Expected Value", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 2, "=SUM(B23:B25)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 3, "=SUMPRODUCT(B23:B25,C23:C25)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 4, "=SUMPRODUCT(B23:B25,D23:D25)", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 5, "=SUMPRODUCT(B23:B25,E23:E25)", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 6, "=SUM(G23:G25)", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 7, "=F26", kind="formula", bold=True, num_fmt=FMT_EUR_SH, fill=FILL_TOTAL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 8, "=F26/$B$6-1", kind="formula", bold=True, num_fmt=FMT_PCT, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Populate Scenario Output Summary Table on Scenarios Tab (Rows 64-72) — live active readout + Bear/Base/Bull reference
    style_banner(ws_scen, 64, "3. ACTIVE SCENARIO OUTPUT SUMMARY (LIVE READOUT FROM STATEMENTS & DCF)", 9)
    style_col_headers(ws_scen, 65, ["Active Case Metric", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Delta"])

    scen_out_rows = [
        (66, "Adjusted Revenue",     "€M",  "='Revenue Model'!{c}14", FMT_EUR_M, "=IFERROR((H66/C66)^(1/5)-1,0)", FMT_PCT),
        (67, "Adjusted EBIT",        "€M",  "='Revenue Model'!{c}29", FMT_EUR_M, "=IFERROR((H67/C67)^(1/5)-1,0)", FMT_PCT),
        (68, "Adjusted EBIT Margin", "%",   "='Revenue Model'!{c}30", FMT_PCT,   "=H68-C68",                      FMT_PCT),
        (69, "IFRS EBITDA",          "€M",  "='Income Statement'!{c}21", FMT_EUR_M, "=IFERROR((H69/C69)^(1/5)-1,0)", FMT_PCT),
        (70, "IFRS Net Income (Parent)", "€M", "='Income Statement'!{c}31", FMT_EUR_M, "=IFERROR((H70/C70)^(1/5)-1,0)", FMT_PCT),
        (71, "Diluted EPS (IFRS)",   "€",   "='Income Statement'!{c}36", FMT_EUR_SH, "=IFERROR((H71/C71)^(1/5)-1,0)", FMT_PCT),
        (72, "Free Cash Flow (MTU)", "€M",  "='Cash Flow Statement'!{c}35", FMT_EUR_M, "=IFERROR((H72/C72)^(1/5)-1,0)", FMT_PCT),
        (73, "Cash Conversion Rate", "%",   "='Cash Flow Statement'!{c}36", FMT_PCT,   "=H73-C73",                      FMT_PCT),
    ]
    for r, lbl, unit, tmpl, fmt, cagr_f, cagr_fmt in scen_out_rows:
        put_val(ws_scen, r, 1, lbl, kind="label", bold=(r in (66, 67, 72)))
        put_val(ws_scen, r, 2, unit, kind="label", align="center")
        # Col C = FY25A (col E on statements), Cols D..H = FY26E..FY30E (cols G..K on statements)
        stmt_cols = ["E", "G", "H", "I", "J", "K"]
        for idx, sc in enumerate(stmt_cols):
            put_val(ws_scen, r, 3 + idx, tmpl.format(c=sc), kind="link", bold=(r in (66, 67, 72)), num_fmt=fmt)
        put_val(ws_scen, r, 9, cagr_f, kind="formula", bold=True, num_fmt=cagr_fmt)

    # Set clean column widths across all 9 tabs
    set_col_widths(ws_rev,  {1: 44, **{c: 13 for c in range(2, 12)}})
    set_col_widths(ws_is,   {1: 48, **{c: 13 for c in range(2, 12)}})
    set_col_widths(ws_cf,   {1: 50, **{c: 13 for c in range(2, 12)}})
    set_col_widths(ws_bs,   {1: 48, **{c: 13 for c in range(2, 12)}})
    set_col_widths(ws_scen, {1: 46, 2: 9, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 46})
    set_col_widths(ws_wacc, {1: 46, 2: 10, 3: 15, 4: 13, 5: 44, 6: 15})
    set_col_widths(ws_dcf,  {1: 50, 2: 11, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 15})
    set_col_widths(ws_comp, {1: 38, 2: 10, 3: 13, 4: 15, 5: 14, 6: 13, 7: 13, 8: 13, 9: 14, 10: 14, 11: 14, 12: 12, 13: 12})
    set_col_widths(ws_val,  {1: 46, 2: 13, 3: 13, 4: 15, 5: 15, 6: 16, 7: 44, 8: 12})

    MODEL_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(MODEL_PATH)
    print(f"Saved model to {MODEL_PATH}")


if __name__ == "__main__":
    build_workbook()

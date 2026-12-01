#!/usr/bin/env python3
"""
Build institutional 9-tab integrated financial & valuation model for
General Dynamics Corporation (NYSE: GD, SEC CIK 0000040533).

Tabs:
1. Revenue Model (4 Segments + Sub-lines, Segment Operating Earnings, Geography, Customer, Backlog/Deliveries)
2. Income Statement (Full GAAP P&L, FY2022A-FY2025A, LTM Q3 26A, FY2026E-FY2030E; SBC strictly expensed)
3. Cash Flow Statement (CFO, CFI, CFF, Cash Tie-Out, Levered FCF & Conversion)
4. Balance Sheet (Full BS, Balance Check = 0.00 every period, Credit/ROIC/WC Ratios)
5. Scenarios (Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull)
6. WACC (Gross-capitalization E + D + P)
7. DCF (Live-linked UFCF, EOY discounting t=1..5 and TV at t=5.0, live 5x5 SUMPRODUCT sensitivities)
8. Comparable Companies (GD + 8 Hybrid Defense Prime & Business Aviation peers, USD-normalized)
9. Valuation Summary (Multi-methodology Football Field + Bear/Base/Bull Probability Cross-Check)

Every derived value is a live Excel formula. Zero What-If Data Tables.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/GD")
OUT_PATH = BASE_DIR / "models" / "GD_Financial_Model_2026-11-30.xlsx"
PEERS_PATH = BASE_DIR / "data" / "yfinance_peers_detailed.json"

# Institutional Blue/Grey Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=9, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_LABEL_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LABEL_I = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="444444")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_SIDE = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")
MED_NAVY = Side(style="medium", color="1F4E79")

B_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
B_SUB = Border(top=THIN_SIDE, bottom=THIN_SIDE)
B_TOTAL = Border(top=DARK_SIDE, bottom=DOUBLE_SIDE)
B_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_HDR = Border(top=DARK_SIDE, bottom=MED_NAVY)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURR = '#,##0;(#,##0);"-"'
FMT_CURR_DEC = '$#,##0.00;($#,##0.00);"-"'
FMT_CURR_INT = '$#,##0;($#,##0);"-"'
FMT_DEC1 = '#,##0.0;(#,##0.0);"-"'
FMT_DEC2 = '#,##0.00;(#,##0.00);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_INT = "#,##0"

# Column layout for operating statements (Cols B..K = 10 period columns)
# Col B=2: FY2022A, C=3: FY2023A, D=4: FY2024A, E=5: FY2025A, F=6: LTM Q3 26A,
# Col G=7: FY2026E, H=8: FY2027E, I=9: FY2028E, J=10: FY2029E, K=11: FY2030E
PERIOD_HEADERS = [
    "Line Item ($M, except per-share & %)",
    "FY2022A",
    "FY2023A",
    "FY2024A",
    "FY2025A",
    "LTM Q3 26A",
    "FY2026E",
    "FY2027E",
    "FY2028E",
    "FY2029E",
    "FY2030E",
]
HIST_COLS = [2, 3, 4, 5, 6]   # B..F
PROJ_COLS = [7, 8, 9, 10, 11]  # G..K


def set_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = SUBHDR_FILL
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 8


def set_sec_header(ws, row: int, max_col: int, title: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_SEC
    c.fill = NAVY_FILL
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def set_col_headers(ws, row: int, headers: list[str]) -> None:
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = F_COLHDR
        c.fill = SUBHDR_FILL
        c.alignment = AL_L if idx == 1 else AL_C
        c.border = B_HDR
    ws.row_dimensions[row].height = 22


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Harness")
    cell.comment.width = 280
    cell.comment.height = 75


def style_cell(cell, font=F_FORM, num_format=None, fill=None, border=B_DATA, align=AL_R, comment=None) -> None:
    cell.font = font
    if num_format:
        cell.number_format = num_format
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if align:
        cell.alignment = align
    if comment:
        add_comment(cell, comment)


def set_label(ws, row: int, text: str, bold=False, italic=False, fill=None, border=B_DATA) -> None:
    c = ws.cell(row, 1, text)
    c.font = F_LABEL_B if bold else (F_LABEL_I if italic else F_LABEL)
    c.alignment = AL_L
    if fill:
        c.fill = fill
    if border:
        c.border = border
    ws.row_dimensions[row].height = 19


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet_title: str, cell_ref: str) -> None:
    quoted = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{quoted}!{cell_ref}")
    wb.defined_names.add(dn)


def set_col_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def configure_sheet_view(ws, freeze_cell: str = "B5") -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze_cell
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# =============================================================================
# VERIFIED PRIMARY HISTORICAL DATA (FY2022A-FY2025A + LTM Q3 2026A)
# Sources: FY2023 Form 10-K (filed 2024-02-08), FY2025 Form 10-K (filed 2026-01-30),
#          Q3 2026 Form 10-Q (filed 2026-10-30), Q3 2026 Earnings Release (Ex. 99.1)
# =============================================================================
# LTM Q3 26A Flow = FY2025A + 9M 2026A - 9M 2025A

SEG_REV_HIST = {
    # Aerospace
    "aero_mfg":   [5876, 5710, 7811, 9413, 9413 + 7230 - 6590],   # 10,053
    "aero_svc":   [2691, 2911, 3438, 3697, 3697 + 3110 - 2732],   # 4,075
    # Marine Systems
    "marine_sub": [7310, 8631, 10392, 12608, 12608 + 10624 - 9054],  # 14,178
    "marine_surf":[2561, 2698, 2819, 2932, 2932 + 2458 - 2012],      # 3,378
    "marine_rep": [1169, 1132, 1132, 1183, 1183 + 881 - 839],        # 1,225
    # Combat Systems
    "combat_veh": [4581, 5036, 5101, 4970, 4970 + 3503 - 3730],      # 4,743
    "combat_wep": [2024, 2442, 2932, 3104, 3104 + 2417 - 2169],      # 3,352
    "combat_eng": [703,  790,  964,  1172, 1172 + 1039 - 812],       # 1,399
    # Technologies
    "tech_it":    [8195, 8459, 8761, 9057, 9057 + 7182 - 6912],      # 9,327
    "tech_c5isr": [4297, 4463, 4366, 4414, 4414 + 3697 - 3321],      # 4,790
}

SEG_OPINC_HIST = {
    "aero":   [1130, 1182, 1464, 1746, 1746 + 1516 - 1265],  # 1,997
    "marine": [897,  874,  935,  1177, 1177 + 1049 - 832],   # 1,394
    "combat": [1075, 1147, 1276, 1331, 1331 + 958 - 950],    # 1,339
    "tech":   [1227, 1202, 1260, 1277, 1277 + 1024 - 987],   # 1,314
    "corp":   [-118, -160, -139, -175, -175 - 140 + 130],    # -185
}

# Revenue by Geography (FY2022A-FY2025A per Note O of FY2023 & FY2025 10-Ks; LTM Q3 26A derived from U.S. vs Non-U.S. customer disaggregation + regional mix [ASSUMPTION] for LTM sub-regions)
# Note: 9M 2026 U.S. total = U.S. Gov (28,626) + U.S. Commercial (5,151) = 33,777 vs 9M 2025 = 26,158 + 5,186 = 31,344 (+2,433).
# LTM U.S. = 43,314 + 33,777 - 31,344 = 45,747! Non-U.S. LTM = 56,520 - 45,747 = 10,773 (vs FY25 Non-U.S. 9,236).
GEO_REV_HIST = {
    "us":       [33400, 36160, 39759, 43314, 45747],
    "other_na": [934,   961,   1278,  1248,  1400],
    "europe":   [2238,  2765,  3161,  3540,  4260],
    "apac":     [1224,  1086,  1546,  2001,  2340],
    "ame":      [1365,  1147,  1680,  2015,  2280],
    "sa":       [246,   153,   292,   432,   493],
}
# Verify exact sum: 45747+1400+4260+2340+2280+493 = 56,520!

# Revenue by Customer (FY2022A-FY2025A + LTM Q3 26A exact from 10-K/10-Q Note B!)
# FY2022A: DoD 22,250, Non-DoD 4,808, FMS 633 -> US Gov 27,691; US Comm 5,709; Non-US Gov 3,234; Non-US Comm 2,773 -> Total 39,407
# FY2024A: DoD 27,191, Non-DoD 4,810, FMS 1,063 -> US Gov 33,064; US Comm 6,695; Non-US Gov 4,471; Non-US Comm 3,486 -> Total 47,716
# FY2025A: DoW 29,788, Non-DoW 4,954, FMS 1,015 -> US Gov 35,757; US Comm 7,557; Non-US Gov 4,405; Non-US Comm 4,831 -> Total 52,550
# LTM Q3 26A: exact FY25 + 9M26 - 9M25!
CUST_REV_HIST = {
    "us_gov":   [27691, 30327, 33064, 35757, 35757 + 28626 - 26158],  # 38,225
    "us_comm":  [5709,  5833,  6695,  7557,  7557 + 5151 - 5186],     # 7,522
    "nonus_gov":[3234,  3575,  4471,  4405,  4405 + 3608 - 3223],     # 4,790
    "nonus_com":[2773,  2537,  3486,  4831,  4831 + 4756 - 3604],     # 5,983
}

# Income Statement Historicals (Exact SEC 10-K / 10-Q)
IS_HIST = {
    "rev_prod":  [23022, 24595, 28635, 33021, 33021 + 26020 - 23367],  # 35,674
    "rev_svc":   [16385, 17677, 19081, 19529, 19529 + 16121 - 14804],  # 20,846
    "cost_prod": [18981, 20591, 24332, 27965, 27965 + 21838 - 19752],  # 30,051
    "cost_svc":  [13804, 15009, 16020, 16634, 16634 + 13728 - 12609],  # 17,753
    "ga":        [2411,  2427,  2568,  2595,  2595 + 2168 - 1906],     # 2,857
    "ebit":      [4211,  4245,  4796,  5356,  5356 + 4407 - 3904],     # 5,859
    "other_net": [189,   82,    68,    61,    61 + 18 - 51],           # 28
    "int_exp":   [391,   399,   393,   402,   325],                    # LTM interest expense est from Interest,net -226 & IntInc ~99
    "int_inc":   [27,    56,    69,    88,    99],                     # LTM net interest = -314 - 163 + 251 = -226!
    "int_net":   [-364,  -343,  -324,  -314,  -314 - 163 + 251],       # -226
    "ebt":       [4036,  3984,  4540,  5103,  5103 + 4262 - 3704],     # 5,661
    "tax":       [646,   669,   758,   893,   893 + 748 - 637],        # 1,004
    "ni":        [3390,  3315,  3782,  4210,  4210 + 3514 - 3067],     # 4,657
    "dep":       [586,   608,   644,   680,   680 + 525 - 490],        # 715
    "amort":     [298,   255,   242,   244,   244 + 173 - 182],        # 235 (Intangible + finance lease ROU amort per CF!)
    "sbc":       [165,   181,   183,   196,   196 + 169 - 146],        # 219
    "rd":        [490,   510,   565,   486,   460],                    # Company-sponsored R&D (FY23-25 exact 10-K Note A; FY22/LTM est)
    "sh_basic":  [275.31, 273.14, 273.86, 269.08, 270.19],             # Weighted avg basic shares (M)
    "sh_dil":    [278.17, 275.73, 277.49, 272.43, 273.81],             # Weighted avg diluted shares (M)
    "eps_basic": [12.31, 12.14, 13.81, 15.65, 17.24],
    "eps_dil":   [12.19, 12.02, 13.63, 15.45, 17.01],                  # Exact Q4 25 (4.17) + 9M 26 (12.83) ~ 17.00 / 4657/273.81 = 17.01
    "dps":       [5.04,  5.28,  5.68,  6.00,  6.27],                   # Annual declared DPS (2026 annualized $6.36 = $1.59/qtr)
}

# Balance Sheet Historicals (Exact SEC 10-K Dec 31, 2022-2025 + Q3 2026 Oct 4, 2026)
BS_HIST = {
    "cash":       [1242, 1913, 1697, 2333, 4388],
    "ar":         [3008, 3004, 2977, 2406, 2529],
    "unbilled":   [8795, 7997, 8248, 8380, 8906],
    "inv":        [6322, 8578, 9724, 9232, 9124],
    "other_ca":   [1696, 2123, 1740, 1897, 1926],
    "ppe":        [5900, 6198, 6467, 7525, 7853],
    "intang":     [1824, 1656, 1520, 1375, 1231],
    "goodwill":   [20334, 20586, 20556, 21009, 20849],
    "other_nca":  [2464, 2755, 2951, 3092, 3399],
    "st_debt":    [1253, 507,  1502, 1006, 756],
    "ap":         [3398, 3095, 3344, 2678, 3166],
    "cust_adv":   [7436, 9564, 9491, 9824, 11083],
    "other_cl":   [3254, 3266, 3487, 3288, 3821],
    "lt_debt":    [9243, 8754, 7260, 7007, 6260],
    "other_ncl":  [8433, 8325, 8733, 7824, 7827],
    "common":     [482,  482,  482,  482,  482],
    "surplus":    [3556, 3760, 4062, 4403, 4646],
    "re":         [37403, 39270, 41487, 44080, 46299],
    "treasury":   [-20721, -21054, -22450, -22860, -23403],
    "aoci":       [-2152, -1159, -1518, -483, -732],
}

# Cash Flow Statement Historicals (Exact SEC 10-K FY2022-FY2025 + LTM Q3 2026)
CF_HIST = {
    "ni":         [3390, 3315, 3782, 4210, 4657],
    "dep":        [586,  608,  644,  680,  715],
    "amort":      [298,  255,  242,  244,  235],
    "sbc":        [165,  181,  183,  196,  219],
    "def_tax":    [-178, -177, -86,  256,  256 + 335 - 151],     # 440
    "d_ar":       [46,   38,   16,   556,  556 - 123 + 314],     # 747
    "d_unbilled": [-256, 913,  -261, -146, -146 - 480 + 415],    # -211
    "d_inv":      [-980, -2219,-1195, 450, 450 + 108 + 131],     # 689
    "d_ap":       [224,  -303, 247,  -664, -664 + 488 - 119],    # -295
    "d_custadv":  [2082, 2415, 343,  -4,   -4 + 1232 - 45],      # 1,183
    "other_cfo":  [-798, -316, 197,  -658, -658 - 196 - 219],    # -1,073 (FY22 includes -436 tax pay + -362 other)
    "capex":      [-1114,-904, -916, -1161,-1161 - 918 + 552],   # -1,527
    "other_cfi":  [-375, -37,  -37,  -123, -123 + 18 - 130],     # -235
    "div_paid":   [-1369,-1428,-1529,-1593,-1593 - 1263 + 1188], # -1,668
    "debt_repay": [-1000,-1250,-500, -1500,-1500 - 1000 + 1500], # -1,000
    "debt_proc":  [0,    0,    0,    747,  747 + 0 - 747],       # 0
    "buybacks":   [-1229,-434, -1501,-637, -637 - 604 + 600],    # -641
    "other_cff":  [127,  18,   161,  -207, -207 + 87 - 235],     # -355
    "disc_ops":   [20,   -4,   -6,   -10,  -10 - 10 + 8],        # -12
    "beg_cash":   [1603, 1242, 1913, 1697, 2520],                # Q3 2025 ending cash = $2,520M!
}


def build_model(active_case: int = 2, out_path: Path = OUT_PATH) -> Path:
    peers_data = json.loads(PEERS_PATH.read_text())
    cad_usd = float(peers_data["cad_usd"])

    wb = openpyxl.Workbook()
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

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver layout first so all sheets link cleanly!)
    # =========================================================================
    set_banner(
        ws_sc, 8,
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — SCENARIO MANAGER & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers [ASSUMPTION]",
    )
    configure_sheet_view(ws_sc, "B6")

    # Case selector at Scenarios!B4
    set_label(ws_sc, 4, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", bold=True, fill=TOTAL_FILL, border=B_BOX)
    c_case = ws_sc.cell(4, 2, active_case)
    style_cell(c_case, font=F_INPUT_B, num_format=FMT_INT, fill=TOTAL_FILL, border=B_BOX, align=AL_C,
               comment="Workbook-wide Case switch: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, DCF, and Valuation Summary.")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario Case"
    ws_sc.add_data_validation(dv)
    dv.add(c_case)

    c_clbl = ws_sc.cell(4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")')
    style_cell(c_clbl, font=F_FORM_B, fill=TOTAL_FILL, border=B_BOX, align=AL_C)
    ws_sc.merge_cells("D4:H4")
    c_cnote = ws_sc.cell(4, 4, "All operating statements and DCF valuation dynamically update when Scenarios!B4 changes.")
    style_cell(c_cnote, font=F_NOTE, fill=WHITE_FILL, border=B_DATA, align=AL_L)
    ws_sc.row_dimensions[4].height = 22
    ws_sc.row_dimensions[5].height = 8

    # Define 3 uniform 20-row scenario blocks so INDEX(..., (INT(Case)-1)*20 + offset) is clean and auditable!
    # Bear block: Header Row 6, Data Rows 7..24 (18 driver rows) -> stride = 20 (Bear starts row 6, Base starts row 26, Bull starts row 46)
    # Active Case consolidated block: Header Row 66, Data Rows 67..84!
    SCENARIO_DRIVERS = {
        "Bear": {
            "aero_g":       [0.075, 0.045, 0.040, 0.035, 0.030],
            "marine_g":     [0.120, 0.065, 0.055, 0.045, 0.040],
            "combat_g":     [0.010, 0.015, 0.020, 0.020, 0.020],
            "tech_g":       [0.025, 0.020, 0.020, 0.020, 0.020],
            "aero_m":       [0.142, 0.143, 0.145, 0.145, 0.146],
            "marine_m":     [0.072, 0.072, 0.073, 0.074, 0.075],
            "combat_m":     [0.135, 0.134, 0.133, 0.133, 0.133],
            "tech_m":       [0.092, 0.091, 0.091, 0.091, 0.091],
            "corp_pct":     [0.0033, 0.0033, 0.0033, 0.0033, 0.0033],
            "ga_pct":       [0.0505, 0.0500, 0.0495, 0.0490, 0.0490],
            "da_pct":       [0.0172, 0.0172, 0.0173, 0.0173, 0.0173],
            "sbc_pct":      [0.0039, 0.0039, 0.0039, 0.0039, 0.0039],
            "capex_pct":    [0.0285, 0.0285, 0.0265, 0.0255, 0.0250],
            "tax_rate":     [0.180, 0.185, 0.188, 0.190, 0.192],
            "dso":          [17.5, 17.5, 17.5, 17.5, 17.5],
            "dio":          [72.0, 71.0, 70.0, 69.0, 68.5],
            "dpo":          [22.5, 22.5, 22.5, 22.5, 22.5],
            "term_g":       0.0225,
            "exit_mult":    13.0,
        },
        "Base": {
            # FY2026E calibrated directly to Oct 30, 2026 raised guidance ($56.5B-$56.8B rev, ~10.5% OM, $17.20-$17.30 EPS)
            "aero_g":       [0.094, 0.085, 0.075, 0.065, 0.055],   # FY26E ~$14,342M -> FY30E ~$18,799M
            "marine_g":     [0.138, 0.085, 0.075, 0.060, 0.050],   # FY26E ~$19,031M -> FY30E ~$24,691M
            "combat_g":     [0.026, 0.045, 0.045, 0.040, 0.035],   # FY26E ~$9,486M  -> FY30E ~$11,152M
            "tech_g":       [0.038, 0.045, 0.042, 0.040, 0.038],   # FY26E ~$13,983M -> FY30E ~$16,445M
            # Total FY26E Rev = $56,842M (+8.2%), FY27E $60,729M (+6.8%), FY28E $64,539M (+6.3%), FY29E $67,981M (+5.3%), FY30E $71,087M (+4.6%)
            "aero_m":       [0.147, 0.155, 0.162, 0.166, 0.168],
            "marine_m":     [0.075, 0.078, 0.082, 0.085, 0.088],
            "combat_m":     [0.139, 0.141, 0.143, 0.144, 0.145],
            "tech_m":       [0.094, 0.096, 0.097, 0.098, 0.099],
            "corp_pct":     [0.0032, 0.0031, 0.0030, 0.0030, 0.0030],
            "ga_pct":       [0.0495, 0.0485, 0.0478, 0.0472, 0.0468],
            "da_pct":       [0.0170, 0.0170, 0.0170, 0.0170, 0.0170],
            "sbc_pct":      [0.0038, 0.0038, 0.0038, 0.0038, 0.0038],
            "capex_pct":    [0.0273, 0.0268, 0.0245, 0.0230, 0.0220],  # Elevated FY26E-27E (~$1.55B-$1.63B) per CFO Q3 call + EO 14372
            "tax_rate":     [0.176, 0.178, 0.180, 0.182, 0.185],
            "dso":          [16.5, 16.3, 16.0, 15.8, 15.8],
            "dio":          [69.0, 66.5, 64.5, 63.0, 62.0],  # Gulfstream G700/G800 inventory unwind!
            "dpo":          [23.0, 23.2, 23.4, 23.5, 23.5],
            "term_g":       0.0275,
            "exit_mult":    14.5,
        },
        "Bull": {
            "aero_g":       [0.110, 0.115, 0.095, 0.080, 0.068],
            "marine_g":     [0.155, 0.105, 0.090, 0.075, 0.065],
            "combat_g":     [0.040, 0.065, 0.060, 0.055, 0.048],
            "tech_g":       [0.050, 0.060, 0.055, 0.052, 0.048],
            "aero_m":       [0.151, 0.163, 0.172, 0.178, 0.182],
            "marine_m":     [0.078, 0.084, 0.090, 0.094, 0.098],
            "combat_m":     [0.142, 0.146, 0.148, 0.150, 0.152],
            "tech_m":       [0.096, 0.099, 0.101, 0.103, 0.105],
            "corp_pct":     [0.0030, 0.0029, 0.0028, 0.0027, 0.0026],
            "ga_pct":       [0.0485, 0.0472, 0.0462, 0.0455, 0.0450],
            "da_pct":       [0.0168, 0.0168, 0.0168, 0.0168, 0.0168],
            "sbc_pct":      [0.0037, 0.0037, 0.0037, 0.0037, 0.0037],
            "capex_pct":    [0.0265, 0.0255, 0.0230, 0.0215, 0.0205],
            "tax_rate":     [0.173, 0.174, 0.175, 0.176, 0.178],
            "dso":          [16.0, 15.6, 15.3, 15.0, 15.0],
            "dio":          [67.0, 63.5, 61.0, 59.0, 58.0],
            "dpo":          [23.5, 24.0, 24.2, 24.5, 24.5],
            "term_g":       0.0325,
            "exit_mult":    16.0,
        },
    }

    DRIVER_META = [
        ("aero_g",    "Aerospace Revenue Growth (%)", FMT_PCT),
        ("marine_g",  "Marine Systems Revenue Growth (%)", FMT_PCT),
        ("combat_g",  "Combat Systems Revenue Growth (%)", FMT_PCT),
        ("tech_g",    "Technologies Revenue Growth (%)", FMT_PCT),
        ("aero_m",    "Aerospace Operating Margin (%)", FMT_PCT),
        ("marine_m",  "Marine Systems Operating Margin (%)", FMT_PCT),
        ("combat_m",  "Combat Systems Operating Margin (%)", FMT_PCT),
        ("tech_m",    "Technologies Operating Margin (%)", FMT_PCT),
        ("corp_pct",  "Corporate Expense (% of Revenue)", FMT_PCT2),
        ("ga_pct",    "G&A Expense (% of Revenue)", FMT_PCT),
        ("da_pct",    "Total D&A (% of Revenue)", FMT_PCT),
        ("sbc_pct",   "Stock-Based Compensation (% of Revenue)", FMT_PCT2),
        ("capex_pct", "Capital Expenditures (% of Revenue)", FMT_PCT),
        ("tax_rate",  "Effective Income Tax Rate (%)", FMT_PCT),
        ("dso",       "Days Sales Outstanding (DSO, days)", FMT_DEC1),
        ("dio",       "Days Inventory Outstanding (DIO, days)", FMT_DEC1),
        ("dpo",       "Days Payable Outstanding (DPO, days)", FMT_DEC1),
    ]

    SCEN_BLOCK_STARTS = {"Bear": 6, "Base": 27, "Bull": 48}  # stride = 21 rows
    STRIDE = 21
    SCEN_HEADERS = ["Driver / Assumption [ASSUMPTION]", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Terminal / Note", "Basis"]

    for idx_s, sname in enumerate(["Bear", "Base", "Bull"], start=1):
        r0 = SCEN_BLOCK_STARTS[sname]
        set_sec_header(ws_sc, r0, 8, f"CASE {idx_s}: {sname.upper()} CASE ASSUMPTIONS [ASSUMPTION]")
        set_col_headers(ws_sc, r0 + 1, SCEN_HEADERS)
        drv = SCENARIO_DRIVERS[sname]
        for j, (key, label, fmt) in enumerate(DRIVER_META):
            rr = r0 + 2 + j
            set_label(ws_sc, rr, label)
            for k, val in enumerate(drv[key]):
                c = ws_sc.cell(rr, 2 + k, val)
                style_cell(c, font=F_INPUT, num_format=fmt, fill=INPUT_FILL,
                           comment=f"[ASSUMPTION] {sname} Case {label} for FY{2026+k}E, anchored on Q3 2026 actuals & management guidance.")
            ws_sc.cell(rr, 7, "").border = B_DATA
            c_b = ws_sc.cell(rr, 8, "[ASSUMPTION]")
            style_cell(c_b, font=F_NOTE, align=AL_C)
        # Row r0 + 19: Terminal Growth Rate & Exit Multiple
        rr_t = r0 + 19
        set_label(ws_sc, rr_t, f"Terminal Growth Rate (g) — {sname} Case", bold=True, fill=INPUT_FILL)
        c_tg = ws_sc.cell(rr_t, 2, drv["term_g"])
        style_cell(c_tg, font=F_INPUT_B, num_format=FMT_PCT2, fill=INPUT_FILL,
                   comment=f"[ASSUMPTION] {sname} Case perpetuity growth rate g (<=3.5% and < WACC).")
        c_exl = ws_sc.cell(rr_t, 4, "Exit EV/EBITDA Multiple:")
        style_cell(c_exl, font=F_LABEL_B, fill=INPUT_FILL, align=AL_R)
        c_ex = ws_sc.cell(rr_t, 5, drv["exit_mult"])
        style_cell(c_ex, font=F_INPUT_B, num_format=FMT_MULT, fill=INPUT_FILL,
                   comment=f"[ASSUMPTION] {sname} Case FY2030E Exit EV/EBITDA cross-check multiple.")
        ws_sc.cell(rr_t, 7, "EOY t=5.0").font = F_NOTE
        ws_sc.cell(rr_t, 8, "[ASSUMPTION]").font = F_NOTE

    # Active Case Consolidated Block (Rows 69..88) driven dynamically by INDEX/Case!
    ACTIVE_HDR = 69
    set_sec_header(ws_sc, ACTIVE_HDR, 8, "ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMICALLY LINKED TO CASE SELECTOR B4)")
    set_col_headers(ws_sc, ACTIVE_HDR + 1, SCEN_HEADERS)
    ACTIVE_ROW_MAP = {}
    for j, (key, label, fmt) in enumerate(DRIVER_META):
        rr = ACTIVE_HDR + 2 + j
        ACTIVE_ROW_MAP[key] = rr
        set_label(ws_sc, rr, label, bold=(key in ("aero_g", "marine_g", "aero_m", "marine_m")))
        for k in range(5):
            col_l = get_column_letter(2 + k)
            r_bear = SCEN_BLOCK_STARTS["Bear"] + 2 + j
            r_base = SCEN_BLOCK_STARTS["Base"] + 2 + j
            r_bull = SCEN_BLOCK_STARTS["Bull"] + 2 + j
            c = ws_sc.cell(rr, 2 + k, f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})")
            style_cell(c, font=F_FORM, num_format=fmt, fill=WHITE_FILL)
        ws_sc.cell(rr, 7, "=C4").font = F_NOTE
        ws_sc.cell(rr, 8, "Active Formula").font = F_NOTE

    ACTIVE_TERM_ROW = ACTIVE_HDR + 19  # Row 88
    set_label(ws_sc, ACTIVE_TERM_ROW, "Active Terminal Growth Rate (g)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    c_atg = ws_sc.cell(
        ACTIVE_TERM_ROW, 2,
        f"=CHOOSE(INT($B$4),B{SCEN_BLOCK_STARTS['Bear']+19},B{SCEN_BLOCK_STARTS['Base']+19},B{SCEN_BLOCK_STARTS['Bull']+19})"
    )
    style_cell(c_atg, font=F_FORM_B, num_format=FMT_PCT2, fill=TOTAL_FILL, border=B_TOTAL)
    c_aexl = ws_sc.cell(ACTIVE_TERM_ROW, 4, "Active Exit EV/EBITDA:")
    style_cell(c_aexl, font=F_LABEL_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_R)
    c_aex = ws_sc.cell(
        ACTIVE_TERM_ROW, 5,
        f"=CHOOSE(INT($B$4),E{SCEN_BLOCK_STARTS['Bear']+19},E{SCEN_BLOCK_STARTS['Base']+19},E{SCEN_BLOCK_STARTS['Bull']+19})"
    )
    style_cell(c_aex, font=F_FORM_B, num_format=FMT_MULT, fill=TOTAL_FILL, border=B_TOTAL)

    # Named ranges on Scenarios
    add_defined_name(wb, "Case", "Scenarios", "$B$4")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"$B${SCEN_BLOCK_STARTS['Bear']+19}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"$B${SCEN_BLOCK_STARTS['Base']+19}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"$B${SCEN_BLOCK_STARTS['Bull']+19}")

    set_col_widths(ws_sc, {1: 42, 2: 14, 3: 14, 4: 18, 5: 14, 6: 14, 7: 18, 8: 16})

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    set_banner(
        ws_rev, 11,
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — REVENUE & SEGMENT MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except aircraft deliveries) | FY2022A–LTM Q3 26A per SEC 10-K/10-Q; FY2026E–FY2030E [ASSUMPTION]",
    )
    configure_sheet_view(ws_rev, "B6")

    set_sec_header(ws_rev, 4, 11, "A. REVENUE BY OPERATING SEGMENT & MAJOR PRODUCTS/SERVICES (ASC 280)")
    set_col_headers(ws_rev, 5, PERIOD_HEADERS)

    # Helper to write historicals + forecast formulas referencing Scenarios active growth
    # For sub-lines within a segment, FY26E-FY30E grow from FY2025A (col E) for FY26E (col G), and from col-1 for FY27E-FY30E!
    def prev_fy_col(col_idx: int) -> str:
        # Col 7 (FY2026E) links from Col 5 (FY2025A); Cols 8..11 link from Col-1
        return get_column_letter(5 if col_idx == 7 else col_idx - 1)

    def scen_col(col_idx: int) -> str:
        # Col 7 (FY26E) -> Scenarios Col B (2); Col 11 (FY30E) -> Col F (6)
        return get_column_letter(col_idx - 5)

    # Segment rows layout:
    # 6: Aircraft manufacturing, 7: Aircraft services, 8: Total Aerospace, 9: Aerospace YoY %, 10: Aerospace % of Total
    # 11: Nuclear-powered submarines, 12: Surface ships, 13: Repair & other services, 14: Total Marine Systems, 15: Marine YoY %, 16: Marine % of Total
    # 17: Military vehicles, 18: Weapon systems & munitions, 19: Engineering & other services, 20: Total Combat Systems, 21: Combat YoY %, 22: Combat % of Total
    # 23: IT services (GDIT), 24: C5ISR solutions (Mission Systems), 25: Total Technologies, 26: Tech YoY %, 27: Tech % of Total
    # 28: TOTAL CONSOLIDATED REVENUE, 29: Consolidated YoY Growth %

    rev_sub_specs = [
        # (row, label, key, seg_growth_key, sub_delta, comment)
        (6,  "  Aircraft manufacturing (Gulfstream)", "aero_mfg", "aero_g", +0.004, "FY22-25 per 10-K Note B; LTM Q3 26A per Q3 10-Q; G700/G800/G400 ramp [ASSUMPTION]"),
        (7,  "  Aircraft services (Gulfstream & Jet Aviation)", "aero_svc", "aero_g", -0.010, "FBO/MRO services growth across >3,000 installed Gulfstream fleet [ASSUMPTION]"),
        (11, "  Nuclear-powered submarines (Electric Boat)", "marine_sub", "marine_g", +0.008, "Columbia-class SSBN & Virginia-class SSN Block V/VI ramp ($146.9B segment backlog)"),
        (12, "  Surface ships (Bath Iron Works & NASSCO)", "marine_surf", "marine_g", -0.025, "DDG-51 Flight III destroyers (11 in backlog) & T-AO-205 oilers"),
        (13, "  Repair and other marine services", "marine_rep", "marine_g", -0.030, "Navy surface & submarine maintenance/modernization"),
        (17, "  Military vehicles (GDLS & GDELS)", "combat_veh", "combat_g", -0.012, "GDELS Piranha/Eagle Europe +28% offset by U.S. Army M10 Booker exit"),
        (18, "  Weapon systems and munitions (OTS)", "combat_wep", "combat_g", +0.022, "155mm artillery, propellants, & missile motor cases ramp"),
        (19, "  Engineering and other combat services", "combat_eng", "combat_g", -0.005, "Combat systems lifecycle & engineering support"),
        (23, "  Information technology (IT) services (GDIT)", "tech_it", "tech_g", -0.005, "Federal civilian/defense/intel cloud & AI modernization (HIGLAS, NGA UDS)"),
        (24, "  C5ISR solutions (Mission Systems)", "tech_c5isr", "tech_g", +0.010, "Record 9M26 Mission Systems orders; SDA Space Tranches, Type 1 cyber, sub fire-control"),
    ]

    # Segment totals will be driven cleanly by Total Segment = Prior Segment * (1 + Active Seg Growth),
    # with sub-lines allocated proportionally or sub-line 1 = Total - other sub-lines so Total Segment matches Scenarios growth EXACTLY!
    for r, lbl, key, sg_key, delta, cmt in rev_sub_specs:
        set_label(ws_rev, r, lbl)
        for idx, col in enumerate(HIST_COLS):
            c = ws_rev.cell(r, col, SEG_REV_HIST[key][idx])
            style_cell(c, font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=cmt)

    # Now write Segment Totals (Rows 8, 14, 20, 25) and back-solve main sub-line in projection years so segment growth matches Scenarios EXACTLY!
    seg_blocks = [
        (8,  "Total Aerospace",      [6, 7],      "aero_g",   6, [(7, -0.005)]),
        (14, "Total Marine Systems", [11, 12, 13],"marine_g", 11, [(12, -0.020), (13, -0.025)]),
        (20, "Total Combat Systems", [17, 18, 19],"combat_g", 17, [(18, +0.025), (19, -0.005)]),
        (25, "Total Technologies",   [23, 24],    "tech_g",   23, [(24, +0.008)]),
    ]
    for tot_r, tot_lbl, sub_rows, sg_key, lead_sub, other_subs in seg_blocks:
        set_label(ws_rev, tot_r, tot_lbl, bold=True, fill=SUBHDR_FILL, border=B_SUB)
        set_label(ws_rev, tot_r + 1, f"  {tot_lbl.replace('Total ','')} YoY Growth (%)", italic=True)
        set_label(ws_rev, tot_r + 2, f"  {tot_lbl.replace('Total ','')} % of Total Revenue", italic=True)
        for col in HIST_COLS:
            cl = get_column_letter(col)
            c = ws_rev.cell(tot_r, col, f"=SUM({cl}{sub_rows[0]}:{cl}{sub_rows[-1]})")
            style_cell(c, font=F_FORM_B, num_format=FMT_CURR, fill=SUBHDR_FILL, border=B_SUB)
        for col in PROJ_COLS:
            cl = get_column_letter(col)
            p_cl = prev_fy_col(col)
            s_cl = scen_col(col)
            sg_row = ACTIVE_ROW_MAP[sg_key]
            # Total Segment grows cleanly by Scenarios active growth rate
            c_tot = ws_rev.cell(tot_r, col, f"={p_cl}{tot_r}*(1+Scenarios!{s_cl}{sg_row})")
            style_cell(c_tot, font=F_LINK_B, num_format=FMT_CURR, fill=SUBHDR_FILL, border=B_SUB)
            # Non-lead sub-lines grow at segment growth + delta
            other_refs = []
            for orow, od in other_subs:
                c_o = ws_rev.cell(orow, col, f"={p_cl}{orow}*(1+Scenarios!{s_cl}{sg_row}+{od:+.4f})")
                style_cell(c_o, font=F_FORM, num_format=FMT_CURR)
                other_refs.append(f"{cl}{orow}")
            # Lead sub-line = Segment Total - SUM(other sub-lines) -> guarantees exact sum!
            c_l = ws_rev.cell(lead_sub, col, f"={cl}{tot_r}-" + "-".join(other_refs))
            style_cell(c_l, font=F_FORM, num_format=FMT_CURR)

        # YoY Growth & % of Total Revenue
        for col in HIST_COLS + PROJ_COLS:
            cl = get_column_letter(col)
            if col == 2:
                c_g = ws_rev.cell(tot_r + 1, col, "N/A")
                style_cell(c_g, font=F_NOTE, align=AL_C)
            elif col == 6:  # LTM vs FY2025A
                c_g = ws_rev.cell(tot_r + 1, col, f"={cl}{tot_r}/E{tot_r}-1")
                style_cell(c_g, font=F_FORM, num_format=FMT_PCT)
            else:
                p_cl = prev_fy_col(col) if col >= 7 else get_column_letter(col - 1)
                c_g = ws_rev.cell(tot_r + 1, col, f"={cl}{tot_r}/{p_cl}{tot_r}-1")
                style_cell(c_g, font=F_FORM, num_format=FMT_PCT)
            c_p = ws_rev.cell(tot_r + 2, col, f"={cl}{tot_r}/{cl}$28")
            style_cell(c_p, font=F_FORM, num_format=FMT_PCT)

    # Row 28: Total Consolidated Revenue; Row 29: YoY Growth
    set_label(ws_rev, 28, "TOTAL CONSOLIDATED REVENUE", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_label(ws_rev, 29, "  Consolidated Revenue YoY Growth (%)", bold=True, italic=True)
    for col in HIST_COLS + PROJ_COLS:
        cl = get_column_letter(col)
        c = ws_rev.cell(28, col, f"={cl}8+{cl}14+{cl}20+{cl}25")
        style_cell(c, font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        if col == 2:
            cg = ws_rev.cell(29, col, "N/A")
            style_cell(cg, font=F_NOTE, align=AL_C)
        elif col == 6:
            cg = ws_rev.cell(29, col, f"={cl}28/E28-1")
            style_cell(cg, font=F_FORM_B, num_format=FMT_PCT)
        else:
            p_cl = prev_fy_col(col) if col >= 7 else get_column_letter(col - 1)
            cg = ws_rev.cell(29, col, f"={cl}28/{p_cl}28-1")
            style_cell(cg, font=F_FORM_B, num_format=FMT_PCT)

    # Section B: Segment Operating Earnings & Margins (Rows 31..43)
    set_sec_header(ws_rev, 31, 11, "B. SEGMENT OPERATING EARNINGS & MARGINS (FEEDS INCOME STATEMENT)")
    set_col_headers(ws_rev, 32, PERIOD_HEADERS)
    seg_op_rows = [
        (33, "Aerospace Operating Earnings",      "aero",   8,  "aero_m"),
        (34, "  Aerospace Operating Margin (%)",  None,     8,  None),
        (35, "Marine Systems Operating Earnings", "marine", 14, "marine_m"),
        (36, "  Marine Systems Operating Margin (%)", None, 14, None),
        (37, "Combat Systems Operating Earnings", "combat", 20, "combat_m"),
        (38, "  Combat Systems Operating Margin (%)", None, 20, None),
        (39, "Technologies Operating Earnings",   "tech",   25, "tech_m"),
        (40, "  Technologies Operating Margin (%)", None,   25, None),
        (41, "Corporate Operating Expense",       "corp",   28, "corp_pct"),
    ]
    for rr, lbl, key, rev_r, m_key in seg_op_rows:
        if key is not None:
            set_label(ws_rev, rr, lbl, bold=(key != "corp"))
            for idx, col in enumerate(HIST_COLS):
                c = ws_rev.cell(rr, col, SEG_OPINC_HIST[key][idx])
                style_cell(c, font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL,
                           comment="FY22-25 per 10-K Note O; LTM Q3 26A per Q3 2026 10-Q Note L.")
            for col in PROJ_COLS:
                cl = get_column_letter(col)
                s_cl = scen_col(col)
                m_row = ACTIVE_ROW_MAP[m_key]
                sign = "-" if key == "corp" else ""
                c = ws_rev.cell(rr, col, f"={sign}{cl}{rev_r}*Scenarios!{s_cl}{m_row}")
                style_cell(c, font=F_LINK, num_format=FMT_CURR)
        else:
            set_label(ws_rev, rr, lbl, italic=True)
            for col in HIST_COLS + PROJ_COLS:
                cl = get_column_letter(col)
                c = ws_rev.cell(rr, col, f"={cl}{rr-1}/{cl}{rev_r}")
                style_cell(c, font=F_FORM, num_format=FMT_PCT)

    set_label(ws_rev, 42, "TOTAL CONSOLIDATED OPERATING EARNINGS (EBIT)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_label(ws_rev, 43, "  Consolidated Operating Margin (%)", bold=True, italic=True)
    for col in HIST_COLS + PROJ_COLS:
        cl = get_column_letter(col)
        c = ws_rev.cell(42, col, f"={cl}33+{cl}35+{cl}37+{cl}39+{cl}41")
        style_cell(c, font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        cm = ws_rev.cell(43, col, f"={cl}42/{cl}28")
        style_cell(cm, font=F_FORM_B, num_format=FMT_PCT)

    # Section C: Revenue by Geography (Rows 45..54) — exact reconciliation check = 0!
    set_sec_header(ws_rev, 45, 11, "C. REVENUE BY GEOGRAPHY (CUSTOMER LOCATION — 10-K NOTE O)")
    set_col_headers(ws_rev, 46, PERIOD_HEADERS)
    # Mix assumptions for non-US regions in FY26E-FY30E (Europe expands on NATO/GDELS rearmament; APAC/AME grow on Gulfstream)
    geo_specs = [
        (47, "United States",        "us",       None),
        (48, "Other North America",  "other_na", [0.025, 0.024, 0.024, 0.023, 0.023]),
        (49, "Europe",               "europe",   [0.077, 0.081, 0.084, 0.086, 0.088]),
        (50, "Asia / Pacific",       "apac",     [0.042, 0.043, 0.044, 0.045, 0.046]),
        (51, "Africa / Middle East", "ame",      [0.041, 0.042, 0.042, 0.043, 0.043]),
        (52, "South America",        "sa",       [0.009, 0.009, 0.009, 0.009, 0.009]),
    ]
    for rr, lbl, key, shares_p in geo_specs:
        set_label(ws_rev, rr, lbl)
        for idx, col in enumerate(HIST_COLS):
            c = ws_rev.cell(rr, col, GEO_REV_HIST[key][idx])
            style_cell(c, font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL,
                       comment="FY22-25 exact per 10-K Note O; LTM Q3 26A U.S. exact from 10-Q customer mix, non-U.S. split [ASSUMPTION].")
        for idx, col in enumerate(PROJ_COLS):
            cl = get_column_letter(col)
            if shares_p is None:  # US = Total - SUM(non-US)
                c = ws_rev.cell(rr, col, f"={cl}28-SUM({cl}48:{cl}52)")
                style_cell(c, font=F_FORM, num_format=FMT_CURR)
            else:
                c = ws_rev.cell(rr, col, f"={cl}$28*{shares_p[idx]:.4f}")
                style_cell(c, font=F_FORM, num_format=FMT_CURR,
                           comment=f"[ASSUMPTION] Projected {lbl} revenue share ({shares_p[idx]*100:.1f}%) of total revenue.")

    set_label(ws_rev, 53, "Total Revenue by Geography", bold=True, fill=SUBHDR_FILL, border=B_SUB)
    set_label(ws_rev, 54, "Reconciliation Check (Geo - Segment Total = 0)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    for col in HIST_COLS + PROJ_COLS:
        cl = get_column_letter(col)
        c = ws_rev.cell(53, col, f"=SUM({cl}47:{cl}52)")
        style_cell(c, font=F_FORM_B, num_format=FMT_CURR, fill=SUBHDR_FILL, border=B_SUB)
        ck = ws_rev.cell(54, col, f"={cl}53-{cl}28")
        style_cell(ck, font=F_FORM_B, num_format=FMT_DEC2, fill=TOTAL_FILL, border=B_TOTAL)

    # Section D: Memo Operational KPIs (Gulfstream Deliveries & Backlog) (Rows 56..63)
    set_sec_header(ws_rev, 56, 11, "D. OPERATIONAL KPIs — GULFSTREAM DELIVERIES & CONSOLIDATED BACKLOG (MEMO)")
    set_col_headers(ws_rev, 57, PERIOD_HEADERS)
    kpi_rows = [
        (58, "Gulfstream Large-Cabin Deliveries (units)", [96, 89, 118, 136, 142, 144, 154, 162, 168, 172], FMT_INT, "FY22-25 per 10-K/Q4 ER; LTM Q3 26A=136+101-95=142; FY26E-30E [ASSUMPTION]"),
        (59, "Gulfstream Mid-Cabin Deliveries (units)",   [24, 22, 18,  22,  22,  24,  26,  28,  30,  32],  FMT_INT, "G280 transitioning to super-midsize G300 [ASSUMPTION]"),
        (60, "Total Gulfstream Aircraft Deliveries (units)", None, FMT_INT, "Formula sum of Large-Cabin + Mid-Cabin"),
        (61, "Total Funded + Unfunded Backlog ($M)",      [91147, 93628, 90597, 118046, 220339, 218000, 224000, 228000, 232000, 236000], FMT_CURR, "Q3 2026 record $220,339M backlog (+100.6% YoY on $71.6B Virginia/Columbia submarine awards)"),
        (62, "Estimated Potential Contract Value ($M)",   [36570, 38400, 53368, 60893, 50330, 52000, 54000, 55000, 56000, 57000], FMT_CURR, "Unfunded IDIQ & unexercised options per Q3 2026 ER Exhibit H"),
        (63, "Total Estimated Contract Value ($M)",       None, FMT_CURR, "Total Backlog + Estimated Potential Contract Value"),
    ]
    for rr, lbl, vals, fmt, cmt in kpi_rows:
        is_tot = vals is None
        set_label(ws_rev, rr, lbl, bold=is_tot, fill=(SUBHDR_FILL if is_tot else None), border=(B_SUB if is_tot else B_DATA))
        for idx, col in enumerate(HIST_COLS + PROJ_COLS):
            cl = get_column_letter(col)
            if rr == 60:
                c = ws_rev.cell(rr, col, f"={cl}58+{cl}59")
                style_cell(c, font=F_FORM_B, num_format=fmt, fill=SUBHDR_FILL, border=B_SUB)
            elif rr == 63:
                c = ws_rev.cell(rr, col, f"={cl}61+{cl}62")
                style_cell(c, font=F_FORM_B, num_format=fmt, fill=SUBHDR_FILL, border=B_SUB)
            else:
                c = ws_rev.cell(rr, col, vals[idx])
                style_cell(c, font=F_INPUT, num_format=fmt, fill=INPUT_FILL, comment=cmt)

    set_col_widths(ws_rev, {1: 46, **{c: 13.5 for c in range(2, 12)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    set_banner(
        ws_is, 11,
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — CONSOLIDATED INCOME STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | GAAP Basis (SBC & D&A Embedded in Operating Costs / G&A — Never Double-Counted)",
    )
    configure_sheet_view(ws_is, "B6")

    set_sec_header(ws_is, 4, 11, "CONSOLIDATED STATEMENT OF EARNINGS (GAAP)")
    set_col_headers(ws_is, 5, PERIOD_HEADERS)

    # Row map on Income Statement:
    # 6: Products Revenue
    # 7: Services Revenue
    # 8: Total Revenue (= 'Revenue Model'!28)
    # 9:   Revenue YoY Growth (%)
    # 10: Products Operating Costs
    # 11: Services Operating Costs
    # 12: Total Operating Costs (COGS)
    # 13: Gross Profit
    # 14:   Gross Margin (%)
    # 15: General & Administrative (G&A)
    # 16:   G&A % of Revenue
    # 17: Operating Earnings (EBIT) (= 'Revenue Model'!42)
    # 18:   EBIT Margin (%)
    # 19: Interest Expense
    # 20: Interest Income
    # 21: Interest, Net
    # 22: Other Income / (Expense), Net
    # 23: Earnings Before Income Taxes (EBT)
    # 24: Provision for Income Taxes
    # 25:   Effective Tax Rate (%)
    # 26: NET INCOME (GAAP)
    # 27:   Net Margin (%)
    # 28: Weighted Average Basic Shares (M)
    # 29: Weighted Average Diluted Shares (M)
    # 30: Basic EPS ($)
    # 31: Diluted EPS ($)
    # 32: Dividends Declared Per Share ($)
    # 34: MEMO: SUPPLEMENTAL METRICS (D&A, EBITDA, SBC, R&D)
    # 35: Depreciation of PP&E
    # 36: Amortization of Intangibles & Finance Lease ROU
    # 37: Total D&A (Embedded in Operating Costs)
    # 38: GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)
    # 39:   EBITDA Margin (%)
    # 40: Stock-Based Compensation (Memo — Embedded in G&A)
    # 41: Company-Sponsored R&D (Memo — Embedded in Costs)

    labels_is = [
        (6,  "Products Revenue", False, False),
        (7,  "Services Revenue", False, False),
        (8,  "Total Revenue", True, False),
        (9,  "  Revenue YoY Growth (%)", False, True),
        (10, "Products Operating Costs", False, False),
        (11, "Services Operating Costs", False, False),
        (12, "Total Operating Costs (Cost of Sales)", True, False),
        (13, "Gross Profit", True, False),
        (14, "  Gross Margin (%)", False, True),
        (15, "General and Administrative (G&A) Expenses", False, False),
        (16, "  G&A % of Revenue", False, True),
        (17, "Operating Earnings (GAAP EBIT)", True, False),
        (18, "  EBIT Margin (%)", False, True),
        (19, "Interest Expense", False, False),
        (20, "Interest Income", False, False),
        (21, "Interest, Net", True, False),
        (22, "Other Non-Operating Income / (Expense), Net", False, False),
        (23, "Earnings Before Income Taxes (EBT)", True, False),
        (24, "Provision for Income Taxes", False, False),
        (25, "  Effective Tax Rate (%)", False, True),
        (26, "Net Income (GAAP)", True, False),
        (27, "  Net Income Margin (%)", False, True),
        (28, "Weighted Average Basic Shares (M)", False, False),
        (29, "Weighted Average Diluted Shares (M)", False, False),
        (30, "Basic EPS ($)", False, False),
        (31, "Diluted EPS ($)", True, False),
        (32, "Dividends Declared Per Share ($)", False, False),
    ]
    for rr, lbl, bld, itl in labels_is:
        fl = TOTAL_FILL if rr in (8, 17, 26, 31) else (SUBHDR_FILL if rr in (13, 23) else None)
        bd = B_TOTAL if rr in (8, 17, 26, 31) else (B_SUB if rr in (12, 13, 21, 23) else B_DATA)
        set_label(ws_is, rr, lbl, bold=bld, italic=itl, fill=fl, border=bd)

    # Historicals (Cols 2..6)
    for idx, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        # Products & Services Revenue (inputs from 10-K/10-Q; Total Revenue links to Revenue Model!)
        style_cell(ws_is.cell(6, col, IS_HIST["rev_prod"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="SEC 10-K / Q3 2026 10-Q Consolidated Statement of Earnings")
        style_cell(ws_is.cell(7, col, IS_HIST["rev_svc"][idx]),  F_INPUT, FMT_CURR, INPUT_FILL, comment="SEC 10-K / Q3 2026 10-Q Consolidated Statement of Earnings")
        style_cell(ws_is.cell(8, col, f"='Revenue Model'!{cl}28"), F_LINK_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        if col == 2:
            style_cell(ws_is.cell(9, col, "N/A"), F_NOTE, align=AL_C)
        elif col == 6:
            style_cell(ws_is.cell(9, col, f"={cl}8/E8-1"), F_FORM, FMT_PCT)
        else:
            p = get_column_letter(col - 1)
            style_cell(ws_is.cell(9, col, f"={cl}8/{p}8-1"), F_FORM, FMT_PCT)

        style_cell(ws_is.cell(10, col, IS_HIST["cost_prod"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="SEC 10-K / Q3 2026 10-Q")
        style_cell(ws_is.cell(11, col, IS_HIST["cost_svc"][idx]),  F_INPUT, FMT_CURR, INPUT_FILL, comment="SEC 10-K / Q3 2026 10-Q")
        style_cell(ws_is.cell(12, col, f"={cl}10+{cl}11"), F_FORM_B, FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(13, col, f"={cl}8-{cl}12"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_is.cell(14, col, f"={cl}13/{cl}8"), F_FORM, FMT_PCT)
        style_cell(ws_is.cell(15, col, IS_HIST["ga"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="SEC 10-K / Q3 2026 10-Q (includes SBC)")
        style_cell(ws_is.cell(16, col, f"={cl}15/{cl}8"), F_FORM, FMT_PCT)
        style_cell(ws_is.cell(17, col, f"={cl}13-{cl}15"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_is.cell(18, col, f"={cl}17/{cl}8"), F_FORM, FMT_PCT)

        style_cell(ws_is.cell(19, col, -IS_HIST["int_exp"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="Interest expense (negative) per 10-K Note A")
        style_cell(ws_is.cell(20, col, IS_HIST["int_inc"][idx]),  F_INPUT, FMT_CURR, INPUT_FILL, comment="Interest income per 10-K Note A")
        style_cell(ws_is.cell(21, col, f"={cl}19+{cl}20"), F_FORM_B, FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(22, col, IS_HIST["other_net"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="Other non-operating income (pension non-service credit/other) per 10-K")
        style_cell(ws_is.cell(23, col, f"={cl}17+{cl}21+{cl}22"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_is.cell(24, col, IS_HIST["tax"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="Provision for income tax per 10-K / 10-Q")
        style_cell(ws_is.cell(25, col, f"={cl}24/{cl}23"), F_FORM, FMT_PCT)
        style_cell(ws_is.cell(26, col, f"={cl}23-{cl}24"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_is.cell(27, col, f"={cl}26/{cl}8"), F_FORM, FMT_PCT)

        style_cell(ws_is.cell(28, col, IS_HIST["sh_basic"][idx]), F_INPUT, FMT_DEC2, INPUT_FILL, comment="Weighted avg basic shares (M) per 10-K / Q3 10-Q")
        style_cell(ws_is.cell(29, col, IS_HIST["sh_dil"][idx]),   F_INPUT, FMT_DEC2, INPUT_FILL, comment="Weighted avg diluted shares (M) per 10-K / Q3 10-Q")
        style_cell(ws_is.cell(30, col, f"={cl}26/{cl}28"), F_FORM, FMT_CURR_DEC)
        style_cell(ws_is.cell(31, col, f"={cl}26/{cl}29"), F_FORM_B, FMT_CURR_DEC, TOTAL_FILL, B_TOTAL)
        style_cell(ws_is.cell(32, col, IS_HIST["dps"][idx]), F_INPUT, FMT_CURR_DEC, INPUT_FILL, comment="Declared dividends per share per 10-K Note N / Q3 10-Q")

    # Projections (Cols 7..11: FY2026E-FY2030E) — ALL LIVE FORMULAS!
    # Share count trajectory: EO 14372 keeps buybacks at dilution-offset in FY26E-FY28E, modest net reduction in FY29E-FY30E
    # Dividends per share grow +6.0%/yr from FY2025A $6.00 -> FY2026E $6.36 (actual $1.59/qtr!) -> $6.74 -> $7.15 -> $7.58 -> $8.03
    proj_dps = [6.36, 6.74, 7.15, 7.58, 8.03]
    proj_sh_basic = [270.20, 270.00, 269.60, 268.50, 267.00]
    proj_sh_dil   = [273.80, 273.50, 273.00, 271.80, 270.20]

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        p_cl = prev_fy_col(col)
        s_cl = scen_col(col)

        # Revenue: Products = Aero Mfg + Marine Sub + Marine Surf + Combat Veh + Combat Wep; Services = Total - Products
        style_cell(ws_is.cell(6, col, f"='Revenue Model'!{cl}6+'Revenue Model'!{cl}11+'Revenue Model'!{cl}12+'Revenue Model'!{cl}17+'Revenue Model'!{cl}18"), F_LINK, FMT_CURR)
        style_cell(ws_is.cell(7, col, f"={cl}8-{cl}6"), F_FORM, FMT_CURR)
        style_cell(ws_is.cell(8, col, f"='Revenue Model'!{cl}28"), F_LINK_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_is.cell(9, col, f"={cl}8/{p_cl}8-1"), F_FORM, FMT_PCT)

        # EBIT links directly to Revenue Model Segment EBIT sum (Row 42)!
        # G&A = Revenue * Scenarios!ga_pct -> Gross Profit = EBIT + G&A -> Total Operating Costs = Revenue - Gross Profit!
        # Split Product vs Service Costs using historical product-cost share (~62.8% of total COGS, scaling with product rev mix)
        style_cell(ws_is.cell(17, col, f"='Revenue Model'!{cl}42"), F_LINK_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_is.cell(18, col, f"={cl}17/{cl}8"), F_FORM, FMT_PCT)
        style_cell(ws_is.cell(15, col, f"={cl}8*Scenarios!{s_cl}{ACTIVE_ROW_MAP['ga_pct']}"), F_LINK, FMT_CURR)
        style_cell(ws_is.cell(16, col, f"={cl}15/{cl}8"), F_FORM, FMT_PCT)
        style_cell(ws_is.cell(13, col, f"={cl}17+{cl}15"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_is.cell(14, col, f"={cl}13/{cl}8"), F_FORM, FMT_PCT)
        style_cell(ws_is.cell(12, col, f"={cl}8-{cl}13"), F_FORM_B, FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(10, col, f"={cl}12*({cl}6/{cl}8)"), F_FORM, FMT_CURR)
        style_cell(ws_is.cell(11, col, f"={cl}12-{cl}10"), F_FORM, FMT_CURR)

        # Interest Expense on BEGINNING Total Debt (non-circular!): 3.95% avg coupon on GD fixed-rate debt ladder!
        # Interest Income on BEGINNING Cash: 3.80% short-term yield [ASSUMPTION]
        # Balance Sheet rows: Cash = Row 6, ST Debt = Row 17, LT Debt = Row 22
        style_cell(ws_is.cell(19, col, f"=-('Balance Sheet'!{p_cl}17+'Balance Sheet'!{p_cl}22)*0.0395"), F_LINK, FMT_CURR,
                   comment="[ASSUMPTION] 3.95% weighted avg coupon on beginning gross financial debt (non-circular).")
        style_cell(ws_is.cell(20, col, f"='Balance Sheet'!{p_cl}6*0.0380"), F_LINK, FMT_CURR,
                   comment="[ASSUMPTION] 3.80% money-market yield on beginning cash balance (non-circular).")
        style_cell(ws_is.cell(21, col, f"={cl}19+{cl}20"), F_FORM_B, FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(22, col, 30.0), F_INPUT, FMT_CURR, INPUT_FILL,
                   comment="[ASSUMPTION] Modest net pension non-service credit / other income (~$30M/yr vs $18M 9M26, $61M FY25).")
        style_cell(ws_is.cell(23, col, f"={cl}17+{cl}21+{cl}22"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_is.cell(24, col, f"=MAX(0,{cl}23*Scenarios!{s_cl}{ACTIVE_ROW_MAP['tax_rate']})"), F_LINK, FMT_CURR)
        style_cell(ws_is.cell(25, col, f"={cl}24/{cl}23"), F_FORM, FMT_PCT)
        style_cell(ws_is.cell(26, col, f"={cl}23-{cl}24"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_is.cell(27, col, f"={cl}26/{cl}8"), F_FORM, FMT_PCT)

        style_cell(ws_is.cell(28, col, proj_sh_basic[idx]), F_INPUT, FMT_DEC2, INPUT_FILL,
                   comment="[ASSUMPTION] EO 14372 discipline: dilution-offset buybacks FY26E-28E; modest net shrink FY29E-30E.")
        style_cell(ws_is.cell(29, col, proj_sh_dil[idx]), F_INPUT, FMT_DEC2, INPUT_FILL,
                   comment="[ASSUMPTION] Includes ~3.2M-3.6M dilutive options/RSUs consistent with Q3 2026 10-Q Note C.")
        style_cell(ws_is.cell(30, col, f"={cl}26/{cl}28"), F_FORM, FMT_CURR_DEC)
        style_cell(ws_is.cell(31, col, f"={cl}26/{cl}29"), F_FORM_B, FMT_CURR_DEC, TOTAL_FILL, B_TOTAL)
        style_cell(ws_is.cell(32, col, proj_dps[idx]), F_INPUT, FMT_CURR_DEC, INPUT_FILL,
                   comment="[ASSUMPTION] 2026 actual annualized $6.36 ($1.59/qtr); +6.0%/yr Dividend Aristocrat growth.")

    # Memo Section (Rows 34..41)
    set_sec_header(ws_is, 34, 11, "MEMO: D&A, GAAP EBITDA (SBC EXPENSED), SBC & R&D")
    memo_labels = [
        (35, "Depreciation of PP&E (Embedded in Costs)", False, False),
        (36, "Amortization of Intangibles & Finance Lease ROU", False, False),
        (37, "Total Depreciation & Amortization (D&A)", True, False),
        (38, "GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)", True, False),
        (39, "  GAAP EBITDA Margin (%)", False, True),
        (40, "Stock-Based Compensation (Memo — Expensed in G&A)", False, False),
        (41, "Company-Sponsored R&D (Memo — Expensed in Costs)", False, False),
    ]
    for rr, lbl, bld, itl in memo_labels:
        fl = TOTAL_FILL if rr == 38 else (SUBHDR_FILL if rr == 37 else None)
        bd = B_TOTAL if rr == 38 else (B_SUB if rr == 37 else B_DATA)
        set_label(ws_is, rr, lbl, bold=bld, italic=itl, fill=fl, border=bd)

    for idx, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        style_cell(ws_is.cell(35, col, IS_HIST["dep"][idx]),   F_INPUT, FMT_CURR, INPUT_FILL, comment="SEC 10-K / Q3 10-Q Cash Flow Statement")
        style_cell(ws_is.cell(36, col, IS_HIST["amort"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="Intangible + finance lease ROU amortization per CF Statement")
        style_cell(ws_is.cell(37, col, f"={cl}35+{cl}36"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_is.cell(38, col, f"={cl}17+{cl}37"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_is.cell(39, col, f"={cl}38/{cl}8"), F_FORM, FMT_PCT)
        style_cell(ws_is.cell(40, col, IS_HIST["sbc"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="Equity-based compensation per CF Statement (expensed in G&A)")
        style_cell(ws_is.cell(41, col, IS_HIST["rd"][idx]),  F_INPUT, FMT_CURR, INPUT_FILL, comment="Company-sponsored R&D per 10-K Note A (steps down post-G800 cert)")

    proj_amort = [225, 205, 190, 175, 160]  # Finite-lived intangible amortization tapers naturally
    proj_rd_pct = [0.0085, 0.0084, 0.0082, 0.0080, 0.0078]
    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        s_cl = scen_col(col)
        style_cell(ws_is.cell(37, col, f"={cl}8*Scenarios!{s_cl}{ACTIVE_ROW_MAP['da_pct']}"), F_LINK_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_is.cell(36, col, proj_amort[idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="[ASSUMPTION] Finite-lived intangible amortization runoff per 10-K Note H")
        style_cell(ws_is.cell(35, col, f"={cl}37-{cl}36"), F_FORM, FMT_CURR)
        style_cell(ws_is.cell(38, col, f"={cl}17+{cl}37"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_is.cell(39, col, f"={cl}38/{cl}8"), F_FORM, FMT_PCT)
        style_cell(ws_is.cell(40, col, f"={cl}8*Scenarios!{s_cl}{ACTIVE_ROW_MAP['sbc_pct']}"), F_LINK, FMT_CURR)
        style_cell(ws_is.cell(41, col, f"={cl}8*{proj_rd_pct[idx]:.4f}"), F_FORM, FMT_CURR, comment="[ASSUMPTION] Normalized R&D post-G800 certification (~0.8% rev, covering G400/G300)")

    set_col_widths(ws_is, {1: 48, **{c: 13.5 for c in range(2, 12)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Layout locked before CF so CF/BS cross-links match!)
    # =========================================================================
    set_banner(
        ws_bs, 11,
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2022A–FY2025A Dec 31 Actuals; LTM Q3 26A = Oct 4, 2026 Actual; FY2026E–FY2030E [ASSUMPTION]",
    )
    configure_sheet_view(ws_bs, "B6")

    set_sec_header(ws_bs, 4, 11, "CONSOLIDATED BALANCE SHEET (ASSETS, LIABILITIES & SHAREHOLDERS' EQUITY)")
    set_col_headers(ws_bs, 5, PERIOD_HEADERS)

    # Row Map on Balance Sheet:
    # 6: Cash and equivalents (= 'Cash Flow Statement'!34)
    # 7: Accounts receivable
    # 8: Unbilled receivables (Contract Assets)
    # 9: Inventories
    # 10: Other current assets
    # 11: Total Current Assets
    # 12: Property, plant and equipment, net
    # 13: Intangible assets, net
    # 14: Goodwill
    # 15: Other noncurrent assets
    # 16: TOTAL ASSETS
    # 17: Short-term debt & current portion of LT debt
    # 18: Accounts payable
    # 19: Customer advances and deposits (Contract Liabilities)
    # 20: Other current liabilities
    # 21: Total Current Liabilities
    # 22: Long-term debt
    # 23: Other noncurrent liabilities
    # 24: Total Noncurrent Liabilities
    # 25: TOTAL LIABILITIES
    # 26: Common stock ($1 par)
    # 27: Surplus (Additional Paid-in Capital)
    # 28: Retained earnings
    # 29: Treasury stock
    # 30: Accumulated other comprehensive loss (AOCL)
    # 31: TOTAL SHAREHOLDERS' EQUITY
    # 32: TOTAL LIABILITIES & SHAREHOLDERS' EQUITY
    # 33: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    # 35..44: Credit, Working Capital & Return Ratios

    bs_labels = [
        (6,  "Cash and Equivalents", False),
        (7,  "Accounts Receivable", False),
        (8,  "Unbilled Receivables (Contract Assets)", False),
        (9,  "Inventories", False),
        (10, "Other Current Assets", False),
        (11, "Total Current Assets", True),
        (12, "Property, Plant and Equipment, Net", False),
        (13, "Intangible Assets, Net", False),
        (14, "Goodwill", False),
        (15, "Other Noncurrent Assets", False),
        (16, "TOTAL ASSETS", True),
        (17, "Short-Term Debt & Current Portion of LT Debt", False),
        (18, "Accounts Payable", False),
        (19, "Customer Advances & Deposits (Contract Liabilities)", False),
        (20, "Other Current Liabilities", False),
        (21, "Total Current Liabilities", True),
        (22, "Long-Term Debt", False),
        (23, "Other Noncurrent Liabilities", False),
        (24, "Total Noncurrent Liabilities", True),
        (25, "TOTAL LIABILITIES", True),
        (26, "Common Stock ($1 par)", False),
        (27, "Surplus (APIC)", False),
        (28, "Retained Earnings", False),
        (29, "Treasury Stock", False),
        (30, "Accumulated Other Comprehensive Loss (AOCL)", False),
        (31, "TOTAL SHAREHOLDERS' EQUITY", True),
        (32, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", True),
        (33, "BALANCE CHECK (Total Assets - Total L&E = 0.00)", True),
    ]
    for rr, lbl, bld in bs_labels:
        fl = TOTAL_FILL if rr in (16, 32, 33) else (SUBHDR_FILL if rr in (11, 21, 24, 25, 31) else None)
        bd = B_TOTAL if rr in (16, 32, 33) else (B_SUB if rr in (11, 21, 24, 25, 31) else B_DATA)
        set_label(ws_bs, rr, lbl, bold=bld, fill=fl, border=bd)

    bs_keys = [
        (6, "cash"), (7, "ar"), (8, "unbilled"), (9, "inv"), (10, "other_ca"),
        (12, "ppe"), (13, "intang"), (14, "goodwill"), (15, "other_nca"),
        (17, "st_debt"), (18, "ap"), (19, "cust_adv"), (20, "other_cl"),
        (22, "lt_debt"), (23, "other_ncl"),
        (26, "common"), (27, "surplus"), (28, "re"), (29, "treasury"), (30, "aoci"),
    ]
    for idx, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        for rr, k in bs_keys:
            style_cell(ws_bs.cell(rr, col, BS_HIST[k][idx]), F_INPUT, FMT_CURR, INPUT_FILL,
                       comment="SEC 10-K (Dec 31, 2022-2025) / Q3 2026 Form 10-Q (Oct 4, 2026)")
        style_cell(ws_bs.cell(11, col, f"=SUM({cl}6:{cl}10)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_bs.cell(16, col, f"={cl}11+SUM({cl}12:{cl}15)"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_bs.cell(21, col, f"=SUM({cl}17:{cl}20)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_bs.cell(24, col, f"={cl}22+{cl}23"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_bs.cell(25, col, f"={cl}21+{cl}24"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_bs.cell(31, col, f"=SUM({cl}26:{cl}30)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_bs.cell(32, col, f"={cl}25+{cl}31"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_bs.cell(33, col, f"={cl}16-{cl}32"), F_FORM_B, FMT_DEC2, TOTAL_FILL, B_TOTAL)

    # Projected Balance Sheet (Cols 7..11: FY2026E-FY2030E) — exact roll-forward from FY2025A (Col E)!
    # Scheduled debt maturities from Q3 2026 10-Q Note H (repaid cleanly out of cash flow):
    # FY26E: repaid $1,000M (Jun/Aug 26) -> Total Debt $7,013M (ST $1,256M [Apr/Nov 27], LT $5,757M)
    # FY27E: repaid $1,250M -> Total Debt $5,763M (ST $1,006M [May 28], LT $4,757M)
    # FY28E: repaid $1,000M -> Total Debt $4,763M (ST $6M, LT $4,757M)
    # FY29E: repaid $0M     -> Total Debt $4,763M (ST $1,006M [Apr 30], LT $3,757M)
    # FY30E: repaid $1,000M -> Total Debt $3,763M (ST $506M [Jun 31], LT $3,257M)
    proj_st_debt = [1256, 1006, 6, 1006, 506]
    proj_unbilled_pct = [0.154, 0.151, 0.148, 0.146, 0.145]
    proj_otherca_pct  = [0.035, 0.034, 0.034, 0.033, 0.033]
    proj_custadv_pct  = [0.196, 0.194, 0.190, 0.186, 0.183]  # Elevated from Q3 2026 $11.1B advances on $220.3B backlog!
    proj_othercl_pct  = [0.065, 0.064, 0.063, 0.062, 0.062]

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        p_cl = prev_fy_col(col)
        s_cl = scen_col(col)

        # Cash links to Cash Flow Statement Ending Cash (Row 34)
        style_cell(ws_bs.cell(6, col, f"='Cash Flow Statement'!{cl}34"), F_LINK, FMT_CURR)
        # Working Capital Assets
        style_cell(ws_bs.cell(7, col, f"='Income Statement'!{cl}8*Scenarios!{s_cl}{ACTIVE_ROW_MAP['dso']}/365"), F_LINK, FMT_CURR)
        style_cell(ws_bs.cell(8, col, f"='Income Statement'!{cl}8*{proj_unbilled_pct[idx]:.4f}"), F_LINK, FMT_CURR, comment="[ASSUMPTION] Unbilled receivables as % of revenue")
        style_cell(ws_bs.cell(9, col, f"='Income Statement'!{cl}12*Scenarios!{s_cl}{ACTIVE_ROW_MAP['dio']}/365"), F_LINK, FMT_CURR)
        style_cell(ws_bs.cell(10, col, f"='Income Statement'!{cl}8*{proj_otherca_pct[idx]:.4f}"), F_LINK, FMT_CURR)
        style_cell(ws_bs.cell(11, col, f"=SUM({cl}6:{cl}10)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)

        # Noncurrent Assets: PP&E = Prior + CapEx (-CF row 21) - Dep (IS row 35); Intang = Prior - Amort (IS row 36)
        style_cell(ws_bs.cell(12, col, f"={p_cl}12-'Cash Flow Statement'!{cl}21-'Income Statement'!{cl}35"), F_LINK, FMT_CURR)
        style_cell(ws_bs.cell(13, col, f"=MAX(0,{p_cl}13-'Income Statement'!{cl}36)"), F_LINK, FMT_CURR)
        style_cell(ws_bs.cell(14, col, f"={p_cl}14"), F_FORM, FMT_CURR, comment="[ASSUMPTION] Goodwill held constant; no unannounced M&A modeled")
        style_cell(ws_bs.cell(15, col, f"={p_cl}15"), F_FORM, FMT_CURR, comment="[ASSUMPTION] Other noncurrent assets held constant")
        style_cell(ws_bs.cell(16, col, f"={cl}11+SUM({cl}12:{cl}15)"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)

        # Current Liabilities
        style_cell(ws_bs.cell(17, col, proj_st_debt[idx]), F_INPUT, FMT_CURR, INPUT_FILL,
                   comment="[ASSUMPTION] Next-12-month fixed-rate note maturities per Q3 2026 10-Q Note H")
        style_cell(ws_bs.cell(18, col, f"='Income Statement'!{cl}12*Scenarios!{s_cl}{ACTIVE_ROW_MAP['dpo']}/365"), F_LINK, FMT_CURR)
        style_cell(ws_bs.cell(19, col, f"='Income Statement'!{cl}8*{proj_custadv_pct[idx]:.4f}"), F_LINK, FMT_CURR,
                   comment="[ASSUMPTION] Customer advances/deposits supported by $220.3B backlog (Q3 2026 actual $11,083M)")
        style_cell(ws_bs.cell(20, col, f"='Income Statement'!{cl}8*{proj_othercl_pct[idx]:.4f}"), F_LINK, FMT_CURR)
        style_cell(ws_bs.cell(21, col, f"=SUM({cl}17:{cl}20)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)

        # Noncurrent Liabilities: Total Debt_t = Total Debt_{t-1} + Debt Proceeds (CF 27) + Debt Repayment (CF 26) -> LT Debt = Total Debt - ST Debt
        style_cell(ws_bs.cell(22, col, f"=({p_cl}17+{p_cl}22)+'Cash Flow Statement'!{cl}27+'Cash Flow Statement'!{cl}26-{cl}17"), F_LINK, FMT_CURR)
        # Other NCL rolls forward by Deferred Tax Provision (CF row 10)
        style_cell(ws_bs.cell(23, col, f"={p_cl}23+'Cash Flow Statement'!{cl}10"), F_LINK, FMT_CURR)
        style_cell(ws_bs.cell(24, col, f"={cl}22+{cl}23"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_bs.cell(25, col, f"={cl}21+{cl}24"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)

        # Shareholders' Equity exact roll-forwards (zero plugs!)
        style_cell(ws_bs.cell(26, col, f"={p_cl}26"), F_FORM, FMT_CURR)
        style_cell(ws_bs.cell(27, col, f"={p_cl}27+'Income Statement'!{cl}40"), F_LINK, FMT_CURR)  # Prior APIC + SBC
        style_cell(ws_bs.cell(28, col, f"={p_cl}28+'Income Statement'!{cl}26+'Cash Flow Statement'!{cl}25"), F_LINK, FMT_CURR)  # Prior RE + NI - Divs (CF25 is negative)
        style_cell(ws_bs.cell(29, col, f"={p_cl}29+'Cash Flow Statement'!{cl}28"), F_LINK, FMT_CURR)  # Prior Treasury + Buybacks (CF28 is negative)
        style_cell(ws_bs.cell(30, col, f"={p_cl}30"), F_FORM, FMT_CURR, comment="[ASSUMPTION] Zero incremental FX/pension OCI projected")
        style_cell(ws_bs.cell(31, col, f"=SUM({cl}26:{cl}30)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_bs.cell(32, col, f"={cl}25+{cl}31"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_bs.cell(33, col, f"={cl}16-{cl}32"), F_FORM_B, FMT_DEC2, TOTAL_FILL, B_TOTAL)

    # Credit, Working Capital & Return Ratios (Rows 35..44)
    set_sec_header(ws_bs, 35, 11, "CREDIT, LIQUIDITY & RETURN METRICS")
    ratio_specs = [
        (36, "Total Gross Financial Debt ($M)",          FMT_CURR, False),
        (37, "Net Debt / (Net Cash) ($M)",               FMT_CURR, True),
        (38, "Total Gross Debt / GAAP EBITDA (x)",       FMT_MULT, False),
        (39, "Net Debt / GAAP EBITDA (x)",               FMT_MULT, False),
        (40, "Total Debt / Total Equity (%)",            FMT_PCT,  False),
        (41, "Current Ratio (x)",                        FMT_MULT, False),
        (42, "Return on Equity (ROE, Ending Equity)",    FMT_PCT,  False),
        (43, "Return on Invested Capital (NOPAT / IC)",  FMT_PCT,  False),
        (44, "Net Working Capital (Ex-Cash & ST Debt)",  FMT_CURR, False),
    ]
    for rr, lbl, fmt, bld in ratio_specs:
        set_label(ws_bs, rr, lbl, bold=bld, fill=(SUBHDR_FILL if bld else None))
        for col in HIST_COLS + PROJ_COLS:
            cl = get_column_letter(col)
            if rr == 36:
                f = f"={cl}17+{cl}22"
            elif rr == 37:
                f = f"={cl}36-{cl}6"
            elif rr == 38:
                f = f"={cl}36/'Income Statement'!{cl}38"
            elif rr == 39:
                f = f"={cl}37/'Income Statement'!{cl}38"
            elif rr == 40:
                f = f"={cl}36/{cl}31"
            elif rr == 41:
                f = f"={cl}11/{cl}21"
            elif rr == 42:
                f = f"='Income Statement'!{cl}26/{cl}31"
            elif rr == 43:
                f = f"=('Income Statement'!{cl}17*(1-'Income Statement'!{cl}25))/({cl}36+{cl}31-{cl}6)"
            elif rr == 44:
                f = f"=({cl}7+{cl}8+{cl}9+{cl}10)-({cl}18+{cl}19+{cl}20)"
            style_cell(ws_bs.cell(rr, col, f), F_FORM_B if bld else F_FORM, fmt, SUBHDR_FILL if bld else None)

    set_col_widths(ws_bs, {1: 48, **{c: 13.5 for c in range(2, 12)}})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Exact linkage to IS & BS!)
    # =========================================================================
    set_banner(
        ws_cf, 11,
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Exact Tie-Out to Balance Sheet Ending Cash & Levered FCF",
    )
    configure_sheet_view(ws_cf, "B6")

    set_sec_header(ws_cf, 4, 11, "CONSOLIDATED STATEMENT OF CASH FLOWS")
    set_col_headers(ws_cf, 5, PERIOD_HEADERS)

    # Row Map on Cash Flow Statement:
    # 6: Net Income (= 'Income Statement'!26)
    # 7: Depreciation of PP&E (= 'Income Statement'!35)
    # 8: Amortization of Intangibles & Finance Lease ROU (= 'Income Statement'!36)
    # 9: Stock-Based Compensation (= 'Income Statement'!40)
    # 10: Deferred Income Tax Provision / (Benefit)
    # 11: Change in Accounts Receivable
    # 12: Change in Unbilled Receivables
    # 13: Change in Inventories
    # 14: Change in Other Current Assets
    # 15: Change in Accounts Payable
    # 16: Change in Customer Advances & Deposits
    # 17: Change in Other Current Liabilities
    # 18: Other Operating Cash Flows, Net
    # 19: Cash Flow from Operating Activities (CFO)
    # 21: Capital Expenditures (CapEx)
    # 22: Acquisitions & Other Investing, Net
    # 23: Cash Flow from Investing Activities (CFI)
    # 25: Dividends Paid
    # 26: Repayment of Fixed-Rate Debt
    # 27: Proceeds from Debt Issuance
    # 28: Share Repurchases
    # 29: Other Financing Activities, Net
    # 30: Cash Flow from Financing Activities (CFF)
    # 31: Discontinued Operations / FX Effect
    # 32: Net Increase / (Decrease) in Cash
    # 33: Beginning Cash & Equivalents
    # 34: Ending Cash & Equivalents
    # 35: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 37: Levered Free Cash Flow (CFO - CapEx)
    # 38:   FCF Margin (% of Revenue)
    # 39:   FCF Conversion (% of Net Income)
    # 40: Total Change in Net Working Capital (Memo — feeds DCF!)

    cf_labels = [
        (6,  "Net Income (GAAP)", False),
        (7,  "Depreciation of Property, Plant & Equipment", False),
        (8,  "Amortization of Intangibles & Finance Lease ROU", False),
        (9,  "Stock-Based Compensation Expense", False),
        (10, "Deferred Income Tax Provision / (Benefit)", False),
        (11, "(Increase) / Decrease in Accounts Receivable", False),
        (12, "(Increase) / Decrease in Unbilled Receivables", False),
        (13, "(Increase) / Decrease in Inventories", False),
        (14, "(Increase) / Decrease in Other Current Assets", False),
        (15, "Increase / (Decrease) in Accounts Payable", False),
        (16, "Increase / (Decrease) in Customer Advances & Deposits", False),
        (17, "Increase / (Decrease) in Other Current Liabilities", False),
        (18, "Other Operating Activities, Net", False),
        (19, "Cash Provided by Operating Activities (CFO)", True),
        (21, "Capital Expenditures (CapEx)", False),
        (22, "Other Investing Activities, Net", False),
        (23, "Cash Used by Investing Activities (CFI)", True),
        (25, "Dividends Paid", False),
        (26, "Repayment of Fixed-Rate Notes", False),
        (27, "Proceeds from Fixed-Rate Notes", False),
        (28, "Purchases of Common Stock (Share Repurchases)", False),
        (29, "Other Financing Activities, Net", False),
        (30, "Cash Used by Financing Activities (CFF)", True),
        (31, "Net Cash Used by Discontinued Operations", False),
        (32, "Net Increase / (Decrease) in Cash & Equivalents", True),
        (33, "Cash & Equivalents — Beginning of Period", False),
        (34, "Cash & Equivalents — End of Period", True),
        (35, "CASH TIE-OUT CHECK (CF Ending - BS Cash = 0.00)", True),
        (37, "Levered Free Cash Flow (CFO + CapEx)", True),
        (38, "  Levered FCF Margin (% of Revenue)", False),
        (39, "  FCF Conversion (% of GAAP Net Income)", False),
        (40, "Net Working Capital Cash Flow Impact (Memo)", False),
    ]
    for rr, lbl, bld in cf_labels:
        fl = TOTAL_FILL if rr in (19, 34, 35, 37) else (SUBHDR_FILL if rr in (23, 30, 32) else None)
        bd = B_TOTAL if rr in (19, 34, 35, 37) else (B_SUB if rr in (23, 30, 32) else B_DATA)
        set_label(ws_cf, rr, lbl, bold=bld, italic=(rr in (38, 39, 40)), fill=fl, border=bd)

    for idx, col in enumerate(HIST_COLS):
        cl = get_column_letter(col)
        style_cell(ws_cf.cell(6, col, f"='Income Statement'!{cl}26"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(7, col, f"='Income Statement'!{cl}35"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(8, col, f"='Income Statement'!{cl}36"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(9, col, f"='Income Statement'!{cl}40"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(10, col, CF_HIST["def_tax"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="SEC 10-K / Q3 10-Q")
        style_cell(ws_cf.cell(11, col, CF_HIST["d_ar"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(12, col, CF_HIST["d_unbilled"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(13, col, CF_HIST["d_inv"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(14, col, 0), F_INPUT, FMT_CURR, INPUT_FILL, comment="Included in Other Operating, net in historical 10-K presentation")
        style_cell(ws_cf.cell(15, col, CF_HIST["d_ap"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(16, col, CF_HIST["d_custadv"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(17, col, 0), F_INPUT, FMT_CURR, INPUT_FILL, comment="Included in Other Operating, net in historical 10-K presentation")
        style_cell(ws_cf.cell(18, col, CF_HIST["other_cfo"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(19, col, f"=SUM({cl}6:{cl}18)"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)

        style_cell(ws_cf.cell(21, col, CF_HIST["capex"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="Capital expenditures (negative outflow) per 10-K / Q3 10-Q")
        style_cell(ws_cf.cell(22, col, CF_HIST["other_cfi"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(23, col, f"={cl}21+{cl}22"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)

        style_cell(ws_cf.cell(25, col, CF_HIST["div_paid"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(26, col, CF_HIST["debt_repay"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(27, col, CF_HIST["debt_proc"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(28, col, CF_HIST["buybacks"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(29, col, CF_HIST["other_cff"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(30, col, f"=SUM({cl}25:{cl}29)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)

        style_cell(ws_cf.cell(31, col, CF_HIST["disc_ops"][idx]), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(32, col, f"={cl}19+{cl}23+{cl}30+{cl}31"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_cf.cell(33, col, CF_HIST["beg_cash"][idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="Beginning cash per 10-K / Q3 2025 ending cash for LTM")
        style_cell(ws_cf.cell(34, col, f"={cl}33+{cl}32"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_cf.cell(35, col, f"={cl}34-'Balance Sheet'!{cl}6"), F_FORM_B, FMT_DEC2, TOTAL_FILL, B_TOTAL)

        style_cell(ws_cf.cell(37, col, f"={cl}19+{cl}21"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_cf.cell(38, col, f"={cl}37/'Income Statement'!{cl}8"), F_FORM, FMT_PCT)
        style_cell(ws_cf.cell(39, col, f"={cl}37/{cl}6"), F_FORM, FMT_PCT)
        style_cell(ws_cf.cell(40, col, f"=SUM({cl}11:{cl}17)"), F_FORM, FMT_CURR)

    # Projected Cash Flow Statement (Cols 7..11: FY2026E-FY2030E)
    proj_debt_repay = [-1000, -1250, -1000, 0, -1000]  # Exact note maturities from Q3 2026 10-Q Note H
    proj_buybacks   = [-700, -720, -750, -1200, -1500]  # EO 14372: dilution-offset FY26E-28E; gradual resumption FY29E-30E
    proj_def_tax    = [150, 80, 50, 40, 30]

    for idx, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        p_cl = prev_fy_col(col)
        s_cl = scen_col(col)

        style_cell(ws_cf.cell(6, col, f"='Income Statement'!{cl}26"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(7, col, f"='Income Statement'!{cl}35"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(8, col, f"='Income Statement'!{cl}36"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(9, col, f"='Income Statement'!{cl}40"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(10, col, proj_def_tax[idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="[ASSUMPTION] Deferred tax provision (flows identically to BS Other NCL)")

        # Exact working capital deltas vs prior fiscal year BS (Col E for FY26E, Col-1 for FY27E-30E)
        style_cell(ws_cf.cell(11, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{p_cl}7)"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(12, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{p_cl}8)"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(13, col, f"=-('Balance Sheet'!{cl}9-'Balance Sheet'!{p_cl}9)"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(14, col, f"=-('Balance Sheet'!{cl}10-'Balance Sheet'!{p_cl}10)"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(15, col, f"='Balance Sheet'!{cl}18-'Balance Sheet'!{p_cl}18"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(16, col, f"='Balance Sheet'!{cl}19-'Balance Sheet'!{p_cl}19"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(17, col, f"='Balance Sheet'!{cl}20-'Balance Sheet'!{p_cl}20"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(18, col, 0), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(19, col, f"=SUM({cl}6:{cl}18)"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)

        # Investing: CapEx = -Revenue * Scenarios!capex_pct
        style_cell(ws_cf.cell(21, col, f"=-'Income Statement'!{cl}8*Scenarios!{s_cl}{ACTIVE_ROW_MAP['capex_pct']}"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(22, col, 0), F_INPUT, FMT_CURR, INPUT_FILL, comment="[ASSUMPTION] Zero unannounced M&A modeled")
        style_cell(ws_cf.cell(23, col, f"={cl}21+{cl}22"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)

        # Financing: Dividends = -Basic Shares * DPS
        style_cell(ws_cf.cell(25, col, f"=-'Income Statement'!{cl}28*'Income Statement'!{cl}32"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(26, col, proj_debt_repay[idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="[ASSUMPTION] Scheduled fixed-rate note maturities repaid cleanly per Q3 10-Q Note H")
        style_cell(ws_cf.cell(27, col, 0), F_INPUT, FMT_CURR, INPUT_FILL, comment="[ASSUMPTION] Zero new debt issuance required given strong FCF & cash balance")
        style_cell(ws_cf.cell(28, col, proj_buybacks[idx]), F_INPUT, FMT_CURR, INPUT_FILL, comment="[ASSUMPTION] EO 14372 discipline: dilution-offset (~$700M-$750M) FY26E-28E; gradual resumption FY29E-30E")
        style_cell(ws_cf.cell(29, col, 0), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(30, col, f"=SUM({cl}25:{cl}29)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)

        style_cell(ws_cf.cell(31, col, 0), F_INPUT, FMT_CURR, INPUT_FILL)
        style_cell(ws_cf.cell(32, col, f"={cl}19+{cl}23+{cl}30+{cl}31"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_cf.cell(33, col, f"='Balance Sheet'!{p_cl}6"), F_LINK, FMT_CURR)
        style_cell(ws_cf.cell(34, col, f"={cl}33+{cl}32"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_cf.cell(35, col, f"={cl}34-'Balance Sheet'!{cl}6"), F_FORM_B, FMT_DEC2, TOTAL_FILL, B_TOTAL)

        style_cell(ws_cf.cell(37, col, f"={cl}19+{cl}21"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_cf.cell(38, col, f"={cl}37/'Income Statement'!{cl}8"), F_FORM, FMT_PCT)
        style_cell(ws_cf.cell(39, col, f"={cl}37/{cl}6"), F_FORM, FMT_PCT)
        style_cell(ws_cf.cell(40, col, f"=SUM({cl}11:{cl}17)"), F_FORM, FMT_CURR)

    set_col_widths(ws_cf, {1: 48, **{c: 13.5 for c in range(2, 12)}})

    # =========================================================================
    # TAB 6: WACC (Gross Capitalization E + D + P)
    # =========================================================================
    set_banner(
        ws_wacc, 5,
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Weights (E + D + P) | Market Data as of 2026-11-27 Close",
    )
    configure_sheet_view(ws_wacc, "B5")

    set_sec_header(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    set_col_headers(ws_wacc, 5, ["Component", "Value", "Units", "Source / Methodology", "Basis"])

    wacc_rows_ke = [
        (6,  "Risk-Free Rate (10-Year U.S. Treasury Yield)", 0.04936, FMT_PCT2, "%", "Yahoo Finance ^TNX close on 2026-11-27 (4.936%)", "Market Data"),
        (7,  "Raw 5Y Monthly Beta (Memo — Reference Only)", 0.296, FMT_DEC2, "x", "Yahoo Finance 5Y monthly beta (depressed by counter-cyclical defense rallies)", "Market Data"),
        (8,  "Applied Fundamental Equity Beta", 0.72, FMT_DEC2, "x", "Hybrid Defense Prime (~0.65x, 75% wt) + Business Aviation (~0.93x, 25% wt)", "[ASSUMPTION]"),
        (9,  "Equity Risk Premium (ERP)", 0.0500, FMT_PCT2, "%", "Institutional U.S. implied ERP (Damodaran / Kroll benchmark)", "[ASSUMPTION]"),
        (10, "Cost of Equity (Ke = Rf + Beta × ERP)", "=B6+B8*B9", FMT_PCT2, "%", "CAPM Cost of Equity", "Formula"),
    ]
    for rr, lbl, val, fmt, unit, src, basis in wacc_rows_ke:
        is_f = isinstance(val, str)
        set_label(ws_wacc, rr, lbl, bold=is_f, fill=(SUBHDR_FILL if is_f else None), border=(B_SUB if is_f else B_DATA))
        c = ws_wacc.cell(rr, 2, val)
        style_cell(c, F_FORM_B if is_f else F_INPUT, fmt, SUBHDR_FILL if is_f else INPUT_FILL, B_SUB if is_f else B_DATA,
                   comment=None if is_f else f"Source: {src}")
        style_cell(ws_wacc.cell(rr, 3, unit), F_NOTE, align=AL_C)
        style_cell(ws_wacc.cell(rr, 4, src), F_NOTE, align=AL_L)
        style_cell(ws_wacc.cell(rr, 5, basis), F_NOTE, align=AL_C)

    set_sec_header(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    wacc_rows_kd = [
        (13, "Pre-Tax Marginal Cost of Debt (Kd)", 0.0540, FMT_PCT2, "%", "4.936% 10Y UST + 46 bps A/A2 credit spread (GD Aug 2035 notes @ 4.95%)", "[ASSUMPTION]"),
        (14, "Marginal Corporate Tax Rate", 0.2300, FMT_PCT2, "%", "21.0% U.S. federal statutory + 2.0% net state tax shield", "[ASSUMPTION]"),
        (15, "After-Tax Cost of Debt (Kd × (1 - Tax))", "=B13*(1-B14)", FMT_PCT2, "%", "Tax-adjusted marginal cost of debt", "Formula"),
        (16, "Cost of Preferred Stock (Kp)", 0.0000, FMT_PCT2, "%", "No preferred stock outstanding ($0M per Q3 2026 10-Q)", "SEC Filing"),
    ]
    for rr, lbl, val, fmt, unit, src, basis in wacc_rows_kd:
        is_f = isinstance(val, str)
        set_label(ws_wacc, rr, lbl, bold=is_f, fill=(SUBHDR_FILL if is_f else None), border=(B_SUB if is_f else B_DATA))
        c = ws_wacc.cell(rr, 2, val)
        style_cell(c, F_FORM_B if is_f else F_INPUT, fmt, SUBHDR_FILL if is_f else INPUT_FILL, B_SUB if is_f else B_DATA,
                   comment=None if is_f else f"Source: {src}")
        style_cell(ws_wacc.cell(rr, 3, unit), F_NOTE, align=AL_C)
        style_cell(ws_wacc.cell(rr, 4, src), F_NOTE, align=AL_L)
        style_cell(ws_wacc.cell(rr, 5, basis), F_NOTE, align=AL_C)

    set_sec_header(ws_wacc, 18, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P) & FINAL WACC")
    wacc_rows_cap = [
        (19, "Diluted Market Capitalization (E)", "=DCF!C8", FMT_CURR, "$M", "Linked live from DCF!C8 (Current Price × TSM Diluted Shares)", "Cross-Link"),
        (20, "Total Gross Financial Debt (D)", "=DCF!C9", FMT_CURR, "$M", "Linked live from DCF!C9 (Q3 2026 10-Q Note H; excl. ASC 842 op leases)", "Cross-Link"),
        (21, "Preferred Stock (P)", "=DCF!C10", FMT_CURR, "$M", "Linked live from DCF!C10 ($0M per Q3 2026 10-Q)", "Cross-Link"),
        (22, "Total Gross Capitalization (E + D + P)", "=SUM(B19:B21)", FMT_CURR, "$M", "Gross capitalization base (excludes NCI; never uses Net Debt)", "Formula"),
        (23, "Equity Weight (E / (E + D + P))", "=B19/B22", FMT_PCT2, "%", "Bounded 0%–100%", "Formula"),
        (24, "Debt Weight (D / (E + D + P))", "=B20/B22", FMT_PCT2, "%", "Bounded 0%–100%", "Formula"),
        (25, "Preferred Weight (P / (E + D + P))", "=B21/B22", FMT_PCT2, "%", "Bounded 0%–100%", "Formula"),
        (26, "Capital Structure Weight Sum Check (= 100.0%)", "=SUM(B23:B25)", FMT_PCT2, "%", "Must equal 100.00%", "Formula"),
        (27, "Weighted Average Cost of Capital (WACC)", "=B23*B10+B24*B15+B25*B16", FMT_PCT2, "%", "(We × Ke) + (Wd × Kd_after_tax) + (Wp × Kp)", "Output"),
    ]
    for rr, lbl, val, fmt, unit, src, basis in wacc_rows_cap:
        is_tot = rr == 27
        is_sub = rr in (22, 26)
        is_lnk = "!" in val
        set_label(ws_wacc, rr, lbl, bold=(is_tot or is_sub),
                  fill=(TOTAL_FILL if is_tot else (SUBHDR_FILL if is_sub else None)),
                  border=(B_TOTAL if is_tot else (B_SUB if is_sub else B_DATA)))
        c = ws_wacc.cell(rr, 2, val)
        font_c = F_FORM_B if (is_tot or is_sub) else (F_LINK if is_lnk else F_FORM)
        style_cell(c, font_c, fmt,
                   TOTAL_FILL if is_tot else (SUBHDR_FILL if is_sub else WHITE_FILL),
                   B_TOTAL if is_tot else (B_SUB if is_sub else B_DATA))
        style_cell(ws_wacc.cell(rr, 3, unit), F_NOTE, align=AL_C)
        style_cell(ws_wacc.cell(rr, 4, src), F_NOTE, align=AL_L)
        style_cell(ws_wacc.cell(rr, 5, basis), F_NOTE, align=AL_C)

    add_defined_name(wb, "DCF_WACC", "WACC", "$B$27")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$B$6")
    set_col_widths(ws_wacc, {1: 44, 2: 16, 3: 10, 4: 58, 5: 15})

    # =========================================================================
    # TAB 7: DCF (Live-linked UFCF, EOY t=1..5, TV at t=5.0, Live 5x5 Sensitivities)
    # =========================================================================
    set_banner(
        ws_dcf, 9,
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live-Linked to 3-Statement Model & Single Scenarios!Case Switch | EOY Discounting (t = 1..5; TV at t = 5.0) | SBC Expensed",
    )
    configure_sheet_view(ws_dcf, "B5")

    # Section 1: Market Snapshot, Equity Bridge & Valuation Parameters (Rows 4..17)
    set_sec_header(ws_dcf, 4, 9, "1. MARKET DATA, ENTERPRISE-TO-EQUITY BRIDGE & VALUATION PARAMETERS")
    # Put As-Of Date neatly in E4 (wait: row 4 is merged banner; put As-Of Date in row 5 header or cell E6!)
    # Let's place metadata cleanly in Cols E..G alongside Cols A..C!
    set_col_headers(ws_dcf, 5, ["Market & Bridge Parameter", "Units", "Value", "", "TSM Diluted Share Build & Metadata", "Units", "Value", "Source / Basis", ""])

    # Left block (Cols A..C, Rows 6..16)
    dcf_left = [
        (6,  "Current Share Price (2026-11-27 Close)", "$/sh", 363.36, FMT_CURR_DEC, F_INPUT_B, INPUT_FILL, "NYSE / Yahoo Finance closing price on 2026-11-27"),
        (7,  "Fully Diluted Shares Outstanding (TSM)", "M", "=G10", FMT_DEC3 if False else "0.000", F_FORM_B, WHITE_FILL, None),
        (8,  "Current Diluted Market Capitalization", "$M", "=C6*C7", FMT_CURR, F_FORM_B, SUBHDR_FILL, None),
        (9,  "Plus: Total Gross Financial Debt (Q3 2026)", "$M", "='Balance Sheet'!F17+'Balance Sheet'!F22", FMT_CURR, F_LINK, WHITE_FILL, None),
        (10, "Plus: Preferred Stock", "$M", 0.0, FMT_CURR, F_INPUT, INPUT_FILL, "Q3 2026 Form 10-Q ($0M preferred stock outstanding)"),
        (11, "Plus: Non-Controlling Interest (NCI)", "$M", 0.0, FMT_CURR, F_INPUT, INPUT_FILL, "Q3 2026 Form 10-Q ($0M NCI)"),
        (12, "Less: Cash & Marketable Securities (Q3 2026)", "$M", "='Balance Sheet'!F6", FMT_CURR, F_LINK, WHITE_FILL, None),
        (13, "Current Enterprise Value (EV)", "$M", "=C8+C9+C10+C11-C12", FMT_CURR, F_FORM_B, TOTAL_FILL, None),
        (14, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!B27", FMT_PCT2, F_LINK_B, SUBHDR_FILL, None),
        (15, "Active Terminal Growth Rate (g)", "%", "=Scenarios!B88", FMT_PCT2, F_LINK_B, SUBHDR_FILL, None),
        (16, "Active Exit EV/EBITDA Cross-Check Multiple", "x", "=Scenarios!E88", FMT_MULT, F_LINK_B, WHITE_FILL, None),
    ]
    for rr, lbl, unit, val, fmt, fnt, fl, cmt in dcf_left:
        bd = B_TOTAL if rr == 13 else (B_SUB if rr in (8, 14, 15) else B_DATA)
        set_label(ws_dcf, rr, lbl, bold=(rr in (6, 8, 13, 14, 15)), fill=(fl if rr in (8, 13, 14, 15) else None), border=bd)
        style_cell(ws_dcf.cell(rr, 2, unit), F_NOTE, align=AL_C, border=bd)
        style_cell(ws_dcf.cell(rr, 3, val), fnt, fmt, fl, bd, comment=cmt)

    # Right block (Cols E..H, Rows 6..16): TSM Share Count Build + Case Link + AsOfDate
    dcf_right = [
        (6,  "Valuation As-Of Date (Market Close)", "Date", "2026-11-27", None, F_INPUT_B, INPUT_FILL, "Latest NYSE market close prior to 2026-11-30 report date"),
        (7,  "Basic Shares Outstanding (Oct 4, 2026)", "M", 270.224, "0.000", F_INPUT, INPUT_FILL, "Q3 2026 Form 10-Q cover page (270,223,709 shares)"),
        (8,  "Unvested RSUs / PSUs ($0 Strike, 100% Dilutive)", "M", 0.927, "0.000", F_INPUT, INPUT_FILL, "FY2025 10-K Note R (1.334M nonvested less 0.407M RS already in basic)"),
        (9,  "Net ITM Stock Options (TSM @ $363.36)", "M", "=IF(C6>217.93,6.565*(1-217.93/C6),0)", "0.000", F_FORM, WHITE_FILL, "FY2025 10-K Note R WAEP $217.93; ~6.565M net options post-9M26 exercises (reconciles to Q3 10-Q Note C 273.778M diluted shares)"),
        (10, "Fully Diluted Shares (TSM Total)", "M", "=SUM(G7:G9)", "0.000", F_FORM_B, SUBHDR_FILL, "Matches Q3 2026 10-Q Note C (273.778M diluted weighted average shares)"),
        (11, "Active Scenario Case (Linked to Scenarios!B4)", "Case", "=Scenarios!B4", FMT_INT, F_LINK_B, TOTAL_FILL, None),
        (12, "Active Scenario Label", "Text", "=Scenarios!C4", None, F_LINK_B, TOTAL_FILL, None),
        (13, "52-Week Low Price", "$/sh", 306.77, FMT_CURR_DEC, F_INPUT, INPUT_FILL, "NYSE / Yahoo Finance 52-week intraday low through 2026-11-27"),
        (14, "52-Week High Price", "$/sh", 400.00, FMT_CURR_DEC, F_INPUT, INPUT_FILL, "NYSE / Yahoo Finance 52-week intraday high through 2026-11-27"),
        (15, "Net Debt / (Net Cash) (Q3 2026)", "$M", "=C9-C12", FMT_CURR, F_FORM_B, WHITE_FILL, "Gross Debt ($7,016M) less Cash ($4,388M) = $2,628M (0.39x LTM EBITDA)"),
        (16, "Discounting Convention", "Text", "EOY (t=1..5; TV t=5.0)", None, F_NOTE, WHITE_FILL, "End-of-Year discounting applied consistently to explicit UFCF & TV"),
    ]
    for rr, lbl, unit, val, fmt, fnt, fl, cmt in dcf_right:
        bd = B_SUB if rr in (10, 11, 12) else B_DATA
        c_l = ws_dcf.cell(rr, 5, lbl)
        style_cell(c_l, F_LABEL_B if rr in (10, 11, 12) else F_LABEL, fill=(fl if rr in (10, 11, 12) else None), border=bd, align=AL_L)
        style_cell(ws_dcf.cell(rr, 6, unit), F_NOTE, align=AL_C, border=bd)
        style_cell(ws_dcf.cell(rr, 7, val), fnt, fmt, fl, bd, align=AL_C if unit in ("Date", "Text", "Case") else AL_R, comment=cmt)
        style_cell(ws_dcf.cell(rr, 8, cmt if cmt else "Live Formula Link"), F_NOTE, align=AL_L, border=bd)

    # Section 2: Explicit 5-Year Unlevered Free Cash Flow (Rows 19..34)
    # Cols C..G = FY2026E..FY2030E (5 years); Col H = 5Y Sum / CAGR
    set_sec_header(ws_dcf, 19, 9, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — SBC STRICTLY EXPENSED")
    set_col_headers(ws_dcf, 20, ["UFCF Build ($M)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / Avg", "Notes"])

    ufcf_rows = [
        (21, "Total Revenue", "$M", FMT_CURR, False),
        (22, "  Revenue YoY Growth (%)", "%", FMT_PCT, False),
        (23, "GAAP Operating Earnings (EBIT, SBC Expensed)", "$M", FMT_CURR, True),
        (24, "  EBIT Margin (%)", "%", FMT_PCT, False),
        (25, "Effective Cash Tax Rate (%)", "%", FMT_PCT, False),
        (26, "Less: Unlevered Cash Taxes on EBIT", "$M", FMT_CURR, False),
        (27, "NOPAT (Net Operating Profit After Tax)", "$M", FMT_CURR, True),
        (28, "Plus: Depreciation & Amortization (D&A)", "$M", FMT_CURR, False),
        (29, "Less: Capital Expenditures (CapEx)", "$M", FMT_CURR, False),
        (30, "Plus / (Less): Working Capital Cash Flow Impact", "$M", FMT_CURR, False),
        (31, "Unlevered Free Cash Flow (UFCF)", "$M", FMT_CURR, True),
        (32, "  Memo: GAAP EBITDA (EBIT + D&A, SBC Expensed)", "$M", FMT_CURR, False),
        (33, "Discount Period (EOY Convention: t = 1.0 .. 5.0)", "Yrs", FMT_DEC1, False),
        (34, "Discount Factor (= 1 / (1 + WACC)^t)", "x", "0.0000", False),
        (35, "Present Value of Explicit UFCF", "$M", FMT_CURR, True),
    ]
    for rr, lbl, unit, fmt, bld in ufcf_rows:
        fl = TOTAL_FILL if rr in (31, 35) else (SUBHDR_FILL if rr in (23, 27) else None)
        bd = B_TOTAL if rr in (31, 35) else (B_SUB if rr in (23, 27) else B_DATA)
        set_label(ws_dcf, rr, lbl, bold=bld, italic=(rr in (22, 24, 32)), fill=fl, border=bd)
        style_cell(ws_dcf.cell(rr, 2, unit), F_NOTE, align=AL_C, border=bd)

    # Link Cols 3..7 (C..G) on DCF to Cols 7..11 (G..K) on IS/CF!
    for i in range(5):
        d_col = 3 + i  # C..G on DCF
        s_col = 7 + i  # G..K on IS/CF
        dc = get_column_letter(d_col)
        sc = get_column_letter(s_col)

        style_cell(ws_dcf.cell(21, d_col, f"='Income Statement'!{sc}8"), F_LINK, FMT_CURR)
        style_cell(ws_dcf.cell(22, d_col, f"='Income Statement'!{sc}9"), F_LINK, FMT_PCT)
        style_cell(ws_dcf.cell(23, d_col, f"='Income Statement'!{sc}17"), F_LINK_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_dcf.cell(24, d_col, f"={dc}23/{dc}21"), F_FORM, FMT_PCT)
        style_cell(ws_dcf.cell(25, d_col, f"='Income Statement'!{sc}25"), F_LINK, FMT_PCT)
        style_cell(ws_dcf.cell(26, d_col, f"=-MAX(0,{dc}23*{dc}25)"), F_FORM, FMT_CURR)
        style_cell(ws_dcf.cell(27, d_col, f"={dc}23+{dc}26"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
        style_cell(ws_dcf.cell(28, d_col, f"='Income Statement'!{sc}37"), F_LINK, FMT_CURR)
        style_cell(ws_dcf.cell(29, d_col, f"='Cash Flow Statement'!{sc}21"), F_LINK, FMT_CURR)  # Negative outflow
        style_cell(ws_dcf.cell(30, d_col, f"='Cash Flow Statement'!{sc}40"), F_LINK, FMT_CURR)  # Positive=inflow, Negative=outflow
        style_cell(ws_dcf.cell(31, d_col, f"={dc}27+{dc}28+{dc}29+{dc}30"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
        style_cell(ws_dcf.cell(32, d_col, f"='Income Statement'!{sc}38"), F_LINK, FMT_CURR)
        style_cell(ws_dcf.cell(33, d_col, float(i + 1)), F_INPUT, FMT_DEC1, INPUT_FILL, comment="End-of-Year (EOY) discounting period t")
        style_cell(ws_dcf.cell(34, d_col, f"=1/(1+$C$14)^{dc}33"), F_FORM, "0.0000")
        style_cell(ws_dcf.cell(35, d_col, f"={dc}31*{dc}34"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)

    # Col H (8): 5Y Sum / CAGR
    style_cell(ws_dcf.cell(21, 8, "=SUM(C21:G21)"), F_FORM, FMT_CURR)
    style_cell(ws_dcf.cell(22, 8, "=(G21/'Income Statement'!E8)^(1/5)-1"), F_FORM, FMT_PCT)
    style_cell(ws_dcf.cell(23, 8, "=SUM(C23:G23)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
    style_cell(ws_dcf.cell(24, 8, "=AVERAGE(C24:G24)"), F_FORM, FMT_PCT)
    style_cell(ws_dcf.cell(25, 8, "=AVERAGE(C25:G25)"), F_FORM, FMT_PCT)
    style_cell(ws_dcf.cell(26, 8, "=SUM(C26:G26)"), F_FORM, FMT_CURR)
    style_cell(ws_dcf.cell(27, 8, "=SUM(C27:G27)"), F_FORM_B, FMT_CURR, SUBHDR_FILL, B_SUB)
    style_cell(ws_dcf.cell(28, 8, "=SUM(C28:G28)"), F_FORM, FMT_CURR)
    style_cell(ws_dcf.cell(29, 8, "=SUM(C29:G29)"), F_FORM, FMT_CURR)
    style_cell(ws_dcf.cell(30, 8, "=SUM(C30:G30)"), F_FORM, FMT_CURR)
    style_cell(ws_dcf.cell(31, 8, "=SUM(C31:G31)"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)
    style_cell(ws_dcf.cell(32, 8, "=SUM(C32:G32)"), F_FORM, FMT_CURR)
    style_cell(ws_dcf.cell(35, 8, "=SUM(C35:G35)"), F_FORM_B, FMT_CURR, TOTAL_FILL, B_TOTAL)

    ws_dcf.cell(23, 9, "SBC expensed in EBIT").font = F_NOTE
    ws_dcf.cell(30, 9, "+ = Cash inflow; - = outflow").font = F_NOTE
    ws_dcf.cell(31, 9, "NOPAT + D&A - CapEx + WC CF").font = F_NOTE
    ws_dcf.cell(33, 9, "EOY discounting per prompt").font = F_NOTE

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 38..52)
    set_sec_header(ws_dcf, 38, 9, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY PRIMARY vs. EXIT MULTIPLE CROSS-CHECK)")
    set_col_headers(ws_dcf, 39, ["Valuation Output Line", "Units", "Perpetuity (Primary)", "", "Exit Multiple (Cross-Check)", "Units", "Value", "Diagnostic / Note", ""])

    # Left: Perpetuity Growth Primary (Col C, Rows 40..51)
    perp_rows = [
        (40, "PV of Explicit 5-Year UFCFs (FY26E–FY30E)", "$M", "=SUM(C35:G35)", FMT_CURR, F_FORM, WHITE_FILL),
        (41, "Undiscounted Terminal Value (UFCF_5 × (1+g) / (WACC-g))", "$M", "=G31*(1+C15)/(C14-C15)", FMT_CURR, F_FORM, WHITE_FILL),
        (42, "PV of Terminal Value (EOY t = 5.0)", "$M", "=C41/(1+C14)^G33", FMT_CURR, F_FORM_B, SUBHDR_FILL),
        (43, "Implied Enterprise Value (DCF)", "$M", "=C40+C42", FMT_CURR, F_FORM_B, TOTAL_FILL),
        (44, "Terminal Value as % of Enterprise Value", "%", "=C42/C43", FMT_PCT, F_FORM, WHITE_FILL),
        (45, "Less: Total Gross Financial Debt (Q3 2026)", "$M", "=-C9", FMT_CURR, F_FORM, WHITE_FILL),
        (46, "Less: Preferred Stock & NCI", "$M", "=-(C10+C11)", FMT_CURR, F_FORM, WHITE_FILL),
        (47, "Plus: Cash & Marketable Securities (Q3 2026)", "$M", "=C12", FMT_CURR, F_FORM, WHITE_FILL),
        (48, "Implied Equity Value", "$M", "=C43+C45+C46+C47", FMT_CURR, F_FORM_B, SUBHDR_FILL),
        (49, "Implied Share Price (DCF Perpetuity)", "$/sh", "=C48/C7", FMT_CURR_DEC, F_FORM_B, TOTAL_FILL),
        (50, "Implied Upside / (Downside) vs. Current Price", "%", "=C49/C6-1", FMT_PCT, F_FORM_B, SUBHDR_FILL),
        (51, "Implied Exit FY2030E EV / EBITDA Multiple", "x", "=C41/G32", FMT_MULT, F_FORM, WHITE_FILL),
    ]
    for rr, lbl, unit, f, fmt, fnt, fl in perp_rows:
        bd = B_TOTAL if rr in (43, 49) else (B_SUB if rr in (42, 48, 50) else B_DATA)
        set_label(ws_dcf, rr, lbl, bold=(rr in (42, 43, 48, 49, 50)), fill=(fl if rr in (42, 43, 48, 49, 50) else None), border=bd)
        style_cell(ws_dcf.cell(rr, 2, unit), F_NOTE, align=AL_C, border=bd)
        style_cell(ws_dcf.cell(rr, 3, f), fnt, fmt, fl, bd)

    # Right: Exit Multiple Cross-Check (Cols E..H, Rows 40..51)
    exit_rows = [
        (40, "PV of Explicit 5-Year UFCFs", "$M", "=C40", FMT_CURR, F_FORM, WHITE_FILL, "Identical explicit UFCF stream"),
        (41, "Terminal Year (FY2030E) GAAP EBITDA", "$M", "=G32", FMT_CURR, F_FORM, WHITE_FILL, "SBC strictly expensed"),
        (42, "Applied Exit EV / EBITDA Multiple", "x", "=C16", FMT_MULT, F_FORM, WHITE_FILL, "Linked to Scenarios active exit multiple"),
        (43, "Undiscounted Terminal Value (Exit Multiple)", "$M", "=G41*G42", FMT_CURR, F_FORM, WHITE_FILL, "FY2030E EBITDA × Exit Multiple"),
        (44, "PV of Exit Multiple TV (EOY t = 5.0)", "$M", "=G43/(1+C14)^G33", FMT_CURR, F_FORM_B, SUBHDR_FILL, "Strictly discounted at EOY (1+WACC)^5.0"),
        (45, "Implied Enterprise Value (Exit Multiple)", "$M", "=G40+G44", FMT_CURR, F_FORM_B, TOTAL_FILL, "PV Explicit UFCF + PV Exit TV"),
        (46, "Terminal Value % of EV (Exit Multiple)", "%", "=G44/G45", FMT_PCT, F_FORM, WHITE_FILL, "Disclosed without assumption tuning"),
        (47, "Less: Net Debt (Gross Debt - Cash)", "$M", "=-(C9+C10+C11-C12)", FMT_CURR, F_FORM, WHITE_FILL, "Identical Q3 2026 balance-sheet bridge"),
        (48, "Implied Equity Value (Exit Multiple)", "$M", "=G45+G47", FMT_CURR, F_FORM_B, SUBHDR_FILL, "EV - Net Debt"),
        (49, "Implied Share Price (Exit Multiple)", "$/sh", "=G48/C7", FMT_CURR_DEC, F_FORM_B, TOTAL_FILL, "Cross-check vs. Perpetuity DCF"),
        (50, "Implied Upside / (Downside) vs. Current", "%", "=G49/C6-1", FMT_PCT, F_FORM_B, SUBHDR_FILL, "Versus $363.36 NYSE close"),
        (51, "Implied Perpetuity g from Exit Multiple", "%", "=(G43*C14-G31)/(G43+G31)", FMT_PCT2, F_FORM, WHITE_FILL, "Back-solved perpetuity growth rate"),
    ]
    for rr, lbl, unit, f, fmt, fnt, fl, note in exit_rows:
        bd = B_TOTAL if rr in (45, 49) else (B_SUB if rr in (44, 48, 50) else B_DATA)
        style_cell(ws_dcf.cell(rr, 5, lbl), F_LABEL_B if rr in (44, 45, 48, 49, 50) else F_LABEL,
                   fill=(fl if rr in (44, 45, 48, 49, 50) else None), border=bd, align=AL_L)
        style_cell(ws_dcf.cell(rr, 6, unit), F_NOTE, align=AL_C, border=bd)
        style_cell(ws_dcf.cell(rr, 7, f), fnt, fmt, fl, bd)
        style_cell(ws_dcf.cell(rr, 8, note), F_NOTE, align=AL_L, border=bd)

    # Named ranges on DCF (for validate_dcf.py & verify_coverage.py)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$15")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$42")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$43")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$6")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$7")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$8")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$9")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$10")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$11")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$12")
    add_defined_name(ws_dcf.parent, "Val_CurrentEV", "DCF", "$C$13")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$G$6")

    # Section 4: Live-Formula 5x5 Sensitivity Tables (Zero What-If Data Tables!)
    # Table 4A: WACC (±50 bps / ±100 bps) × Terminal Growth g (±50 bps / ±100 bps) — Rows 54..61
    set_sec_header(ws_dcf, 54, 9, "4A. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH RATE (g)")
    ws_dcf.cell(55, 2, "WACC \\ Terminal g").font = F_COLHDR
    ws_dcf.cell(55, 2).fill = SUBHDR_FILL
    ws_dcf.cell(55, 2).alignment = AL_C
    ws_dcf.cell(55, 2).border = B_HDR

    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, dg in enumerate(g_steps):
        col = 3 + j
        expr = "=$C$15" if dg == 0.0 else f"=$C$15{dg:+.4f}"
        c = ws_dcf.cell(55, col, expr)
        style_cell(c, F_COLHDR, FMT_PCT2, TOTAL_FILL if dg == 0.0 else SUBHDR_FILL, B_HDR, AL_C)

    for i, dw in enumerate(w_steps):
        rr = 56 + i
        expr_w = "=$C$14" if dw == 0.0 else f"=$C$14{dw:+.4f}"
        cw = ws_dcf.cell(rr, 2, expr_w)
        style_cell(cw, F_COLHDR, FMT_PCT2, TOTAL_FILL if dw == 0.0 else SUBHDR_FILL, B_BOX, AL_C)
        for j, dg in enumerate(g_steps):
            col = 3 + j
            col_l = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Full horizon-independent live SUMPRODUCT DCF recalculation (EOY discounting t=1..5, TV at t=5.0)
            formula = (
                f'=IF($B{rr}<={col_l}$55,"NM",'
                f'(SUMPRODUCT($C$31:$G$31,1/(1+$B{rr})^$C$33:$G$33)'
                f'+($G$31*(1+{col_l}$55)/($B{rr}-{col_l}$55))/(1+$B{rr})^$G$33'
                f'-$C$9-$C$10-$C$11+$C$12)/$C$7)'
            )
            c = ws_dcf.cell(rr, col, formula)
            style_cell(c, F_FORM_B if is_center else F_FORM, FMT_CURR_DEC,
                       TOTAL_FILL if is_center else WHITE_FILL, B_BOX, AL_R)

    ws_dcf.cell(61, 2, "Center cell E58 matches Base DCF Perpetuity Implied Share Price (C49) exactly.").font = F_NOTE

    # Table 4B: WACC (±50 bps / ±100 bps) × Exit EV/EBITDA Multiple (±1.0x / ±2.0x) — Rows 63..70
    set_sec_header(ws_dcf, 63, 9, "4B. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/EBITDA MULTIPLE")
    ws_dcf.cell(64, 2, "WACC \\ Exit Multiple").font = F_COLHDR
    ws_dcf.cell(64, 2).fill = SUBHDR_FILL
    ws_dcf.cell(64, 2).alignment = AL_C
    ws_dcf.cell(64, 2).border = B_HDR

    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 3 + j
        expr = "=$C$16" if dm == 0.0 else f"=$C$16{dm:+.1f}"
        c = ws_dcf.cell(64, col, expr)
        style_cell(c, F_COLHDR, FMT_MULT, TOTAL_FILL if dm == 0.0 else SUBHDR_FILL, B_HDR, AL_C)

    for i, dw in enumerate(w_steps):
        rr = 65 + i
        expr_w = "=$C$14" if dw == 0.0 else f"=$C$14{dw:+.4f}"
        cw = ws_dcf.cell(rr, 2, expr_w)
        style_cell(cw, F_COLHDR, FMT_PCT2, TOTAL_FILL if dw == 0.0 else SUBHDR_FILL, B_BOX, AL_C)
        for j, dm in enumerate(m_steps):
            col = 3 + j
            col_l = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$31:$G$31,1/(1+$B{rr})^$C$33:$G$33)'
                f'+($G$32*{col_l}$64)/(1+$B{rr})^$G$33'
                f'-$C$9-$C$10-$C$11+$C$12)/$C$7'
            )
            c = ws_dcf.cell(rr, col, formula)
            style_cell(c, F_FORM_B if is_center else F_FORM, FMT_CURR_DEC,
                       TOTAL_FILL if is_center else WHITE_FILL, B_BOX, AL_R)

    ws_dcf.cell(70, 2, "Center cell E67 matches Exit Multiple Cross-Check Price (G49) exactly.").font = F_NOTE

    set_col_widths(ws_dcf, {1: 44, 2: 18, 3: 16, 4: 4, 5: 38, 6: 10, 7: 16, 8: 34, 9: 24})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (GD + 8 Hybrid Defense Prime & BizAv Peers)
    # =========================================================================
    set_banner(
        ws_comp, 14,
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — COMPARABLE COMPANY ANALYSIS",
        f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (BBD-B.TO converted at CADUSD={cad_usd:.4f}) | Market Data as of 2026-11-27 Close",
    )
    configure_sheet_view(ws_comp, "C6")

    set_sec_header(ws_comp, 4, 14, "HYBRID DEFENSE PRIME & BUSINESS AVIATION PEER GROUP (OPERATING & VALUATION BENCHMARKS)")
    comp_headers = [
        "Company", "Ticker", "Sub-Sector", "Price (USD)", "Mkt Cap ($M)", "Net Debt ($M)",
        "EV ($M)", "LTM Rev ($M)", "LTM EBITDA ($M)", "EBITDA Margin", "EV / LTM Rev",
        "EV / LTM EBITDA", "Fwd P/E (NTM)", "Div Yield"
    ]
    set_col_headers(ws_comp, 5, comp_headers)

    # Row 6: GD (Target — live cross-linked to our model!)
    # Rows 7..14: 8 Public Peers (LMT, NOC, RTX, HII, LHX, LDOS, TXT, BBD-B.TO)
    peer_order = [
        ("LMT",      "Lockheed Martin Corp.",      "Defense Prime"),
        ("NOC",      "Northrop Grumman Corp.",     "Defense Prime"),
        ("RTX",      "RTX Corporation",            "Aerospace & Defense"),
        ("HII",      "Huntington Ingalls Ind.",    "Naval Shipbuilding"),
        ("LHX",      "L3Harris Technologies",      "Defense Tech / Primes"),
        ("LDOS",     "Leidos Holdings, Inc.",      "Federal IT / Defense"),
        ("TXT",      "Textron Inc.",               "BizAv & Defense"),
        ("BBD-B.TO", "Bombardier Inc. (USD)",      "Business Aviation"),
    ]

    # Row 6: General Dynamics (highlighted, live-linked!)
    ws_comp.cell(6, 1, "General Dynamics Corp. (Target)")
    ws_comp.cell(6, 2, "GD")
    ws_comp.cell(6, 3, "Hybrid Defense / BizAv")
    ws_comp.cell(6, 4, "=DCF!C6")
    ws_comp.cell(6, 5, "=DCF!C8")
    ws_comp.cell(6, 6, "=DCF!C9-DCF!C12")
    ws_comp.cell(6, 7, "=E6+F6")
    ws_comp.cell(6, 8, "='Income Statement'!F8")
    ws_comp.cell(6, 9, "='Income Statement'!F38")
    ws_comp.cell(6, 10, '=IF(H6<=0,"NM",IFERROR(I6/H6,"NM"))')
    ws_comp.cell(6, 11, '=IF(H6<=0,"NM",IFERROR(G6/H6,"NM"))')
    ws_comp.cell(6, 12, '=IF(I6<=0,"NM",IFERROR(G6/I6,"NM"))')
    ws_comp.cell(6, 13, '=IF(\'Income Statement\'!H31<=0,"NM",IFERROR(D6/\'Income Statement\'!H31,"NM"))')  # Price / FY27E EPS
    ws_comp.cell(6, 14, '=IFERROR(\'Income Statement\'!G32/D6,"NM")')

    comp_fmts = [None, None, None, FMT_CURR_DEC, FMT_CURR, FMT_CURR, FMT_CURR, FMT_CURR, FMT_CURR, FMT_PCT, FMT_MULT, FMT_MULT, FMT_MULT, FMT_PCT]
    for c_i in range(1, 15):
        cell = ws_comp.cell(6, c_i)
        is_lnk = isinstance(cell.value, str) and "!" in cell.value
        style_cell(cell, F_LINK_B if is_lnk else (F_FORM_B if c_i >= 4 else F_LABEL_B),
                   comp_fmts[c_i - 1], TOTAL_FILL, B_SUB,
                   AL_L if c_i in (1, 3) else (AL_C if c_i == 2 else AL_R))
    ws_comp.row_dimensions[6].height = 20

    # Rows 7..14: 8 Peers
    for idx_p, (tkr, cname, subsec) in enumerate(peer_order):
        rr = 7 + idx_p
        p = peers_data["peers"][tkr]
        fx = cad_usd if p["currency"] == "CAD" else 1.0
        px_usd = round(float(p["last_close"]) * fx, 2)
        mcap_m = round(float(p["marketCap"]) * fx / 1e6, 1)
        debt_m = round(float(p["totalDebt"] or 0) / 1e6, 1)
        cash_m = round(float(p["totalCash"] or 0) / 1e6, 1)
        netd_m = round(debt_m - cash_m, 1)
        rev_m  = round(float(p["totalRevenue"]) / 1e6, 1)
        ebitda_m = round(float(p["ebitda"]) / 1e6, 1)
        fwd_pe = round(float(p["forwardPE"]), 2) if p.get("forwardPE") else "NM"
        # yfinance dividendYield is in % (e.g., 1.75 for 1.75%) or decimal — check magnitude
        dr = p.get("dividendRate")
        lc = p.get("last_close")
        dy = (float(dr) / float(lc)) if (dr and lc) else 0.0

        cmt = f"Source: Yahoo Finance as of 2026-11-27 close ({'CAD converted @ '+str(round(cad_usd,4)) if fx != 1.0 else 'USD'})."
        ws_comp.cell(rr, 1, cname)
        ws_comp.cell(rr, 2, tkr)
        ws_comp.cell(rr, 3, subsec)
        ws_comp.cell(rr, 4, px_usd)
        ws_comp.cell(rr, 5, mcap_m)
        ws_comp.cell(rr, 6, netd_m)
        ws_comp.cell(rr, 7, f"=E{rr}+F{rr}")
        ws_comp.cell(rr, 8, rev_m)
        ws_comp.cell(rr, 9, ebitda_m)
        ws_comp.cell(rr, 10, f'=IF(H{rr}<=0,"NM",IFERROR(I{rr}/H{rr},"NM"))')
        ws_comp.cell(rr, 11, f'=IF(H{rr}<=0,"NM",IFERROR(G{rr}/H{rr},"NM"))')
        ws_comp.cell(rr, 12, f'=IF(I{rr}<=0,"NM",IFERROR(G{rr}/I{rr},"NM"))')
        ws_comp.cell(rr, 13, fwd_pe)
        ws_comp.cell(rr, 14, dy)

        for c_i in range(1, 15):
            cell = ws_comp.cell(rr, c_i)
            is_inp = c_i in (4, 5, 6, 8, 9, 13, 14) and not isinstance(cell.value, str)
            style_cell(cell, F_INPUT if is_inp else (F_FORM if c_i >= 4 else F_LABEL),
                       comp_fmts[c_i - 1], INPUT_FILL if is_inp else WHITE_FILL, B_DATA,
                       AL_L if c_i in (1, 3) else (AL_C if c_i == 2 else AL_R),
                       comment=cmt if c_i == 4 else None)
        ws_comp.row_dimensions[rr].height = 19

    # Row 15: Blank visual separation per comps-analysis skill!
    ws_comp.row_dimensions[15].height = 10

    # Rows 16..20: Mandatory Statistical Summary (Max, 75th, Median, 25th, Min — over peers rows 7..14 ONLY, excluding target GD!)
    stat_rows = [
        (16, "Maximum (Peers)",        "MAX"),
        (17, "75th Percentile (Peers)", "Q3"),
        (18, "Median (Peers)",          "MEDIAN"),
        (19, "25th Percentile (Peers)", "Q1"),
        (20, "Minimum (Peers)",         "MIN"),
    ]
    for rr, slbl, func in stat_rows:
        is_med = func == "MEDIAN"
        set_label(ws_comp, rr, slbl, bold=is_med, fill=(TOTAL_FILL if is_med else INPUT_FILL), border=(B_SUB if is_med else B_DATA))
        for c_i in range(2, 15):
            cl = get_column_letter(c_i)
            cell = ws_comp.cell(rr, c_i)
            if c_i in (10, 11, 12, 13, 14):  # Comparable ratios/multiples only!
                if func == "Q3":
                    cell.value = f"=QUARTILE({cl}7:{cl}14,3)"
                elif func == "Q1":
                    cell.value = f"=QUARTILE({cl}7:{cl}14,1)"
                else:
                    cell.value = f"={func}({cl}7:{cl}14)"
                style_cell(cell, F_FORM_B if is_med else F_FORM, comp_fmts[c_i - 1],
                           TOTAL_FILL if is_med else INPUT_FILL, B_SUB if is_med else B_DATA)
            else:
                cell.value = "—"
                style_cell(cell, F_NOTE, fill=(TOTAL_FILL if is_med else INPUT_FILL),
                           border=(B_SUB if is_med else B_DATA), align=AL_C)

    # Section 2 on Comparable Companies: Implied GD Valuation from Peer Multiples (Rows 23..30)
    set_sec_header(ws_comp, 23, 14, "IMPLIED GENERAL DYNAMICS SHARE PRICE FROM PEER TRADING MULTIPLES")
    set_col_headers(ws_comp, 24, ["Valuation Metric", "GD Basis ($M / $)", "25th Pct Mult", "Applied Base Mult", "75th Pct Mult", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Rationale / Premium-Discount Basis", "", "", "", "", ""])
    ws_comp.merge_cells("I24:N24")

    # Row 25: EV / FY2027E EBITDA (Base applied multiple = 14.5x: modest premium to 13.2x peer LTM median for $220.3B backlog, 0.39x leverage & Gulfstream)
    # Row 26: FY2027E P/E (Base applied multiple = 19.5x: modest premium to 18.5x peer Fwd P/E median; Low 17.5x, High 21.5x)
    # Row 27: EV / FY2027E Revenue (Cross-check only)
    comp_imp_specs = [
        (25, "EV / FY2027E EBITDA (Primary Comps #1)", "='Income Statement'!H38", FMT_CURR,
         13.0, 14.5, 16.0, FMT_MULT,
         "=(B25*C25-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7",
         "=(B25*D25-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7",
         "=(B25*E25-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7",
         "14.5x applied vs. ~13.2x hybrid peer median (prime defense LMT/RTX 15.7x–17.5x; Bombardier 18.6x) [ASSUMPTION]"),
        (26, "FY2027E P/E Multiple (Primary Comps #2)", "='Income Statement'!H31", FMT_CURR_DEC,
         17.5, 19.5, 21.5, FMT_MULT,
         "=B26*C26", "=B26*D26", "=B26*E26",
         "19.5x FY27E P/E vs. ~18.5x peer Fwd P/E median; reflects +12% EPS CAGR & Dividend Aristocrat quality [ASSUMPTION]"),
        (27, "EV / FY2027E Revenue (Reference Cross-Check)", "='Income Statement'!H8", FMT_CURR,
         1.60, 1.80, 2.00, FMT_MULT,
         "=(B27*C27-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7",
         "=(B27*D27-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7",
         "=(B27*E27-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7",
         "Reference cross-check (0% PT weight; reflects GD's lower-margin Marine Systems mix vs. pure-play aero)"),
    ]
    for rr, lbl, basis_f, bfmt, m_lo, m_ba, m_hi, mfmt, f_lo, f_ba, f_hi, rat in comp_imp_specs:
        set_label(ws_comp, rr, lbl, bold=(rr in (25, 26)))
        style_cell(ws_comp.cell(rr, 2, basis_f), F_LINK_B, bfmt)
        style_cell(ws_comp.cell(rr, 3, m_lo), F_INPUT, mfmt, INPUT_FILL, comment=f"[ASSUMPTION] Low multiple for {lbl}")
        style_cell(ws_comp.cell(rr, 4, m_ba), F_INPUT_B, mfmt, INPUT_FILL, comment=f"[ASSUMPTION] Base multiple for {lbl}")
        style_cell(ws_comp.cell(rr, 5, m_hi), F_INPUT, mfmt, INPUT_FILL, comment=f"[ASSUMPTION] High multiple for {lbl}")
        style_cell(ws_comp.cell(rr, 6, f_lo), F_FORM, FMT_CURR_DEC)
        style_cell(ws_comp.cell(rr, 7, f_ba), F_FORM_B, FMT_CURR_DEC, SUBHDR_FILL)
        style_cell(ws_comp.cell(rr, 8, f_hi), F_FORM, FMT_CURR_DEC)
        ws_comp.merge_cells(start_row=rr, start_column=9, end_row=rr, end_column=14)
        style_cell(ws_comp.cell(rr, 9, rat), F_NOTE, align=AL_L)

    set_col_widths(ws_comp, {1: 34, 2: 12, 3: 20, 4: 13, 5: 14, 6: 14, 7: 14, 8: 14, 9: 15, 10: 13, 11: 12, 12: 14, 13: 13, 14: 11})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target, Football Field, Scenario Cross-Check)
    # =========================================================================
    set_banner(
        ws_val, 8,
        "GENERAL DYNAMICS CORPORATION (NYSE: GD) — VALUATION SUMMARY & RECOMMENDATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%",
    )
    configure_sheet_view(ws_val, "B5")

    set_sec_header(ws_val, 4, 8, "1. HEADLINE RECOMMENDATION & 12-MONTH PRICE TARGET")
    set_col_headers(ws_val, 5, ["Headline Metric", "Value", "Units", "Basis / Formula Note", "", "", "", ""])
    ws_val.merge_cells("D5:H5")

    # Rows 6..12: Headline outputs (with schema-locked Named Ranges!)
    val_head = [
        (6,  "Current Share Price (2026-11-27 Close)", "=DCF!C6", FMT_CURR_DEC, "$/sh", "NYSE / Yahoo Finance close on 2026-11-27"),
        (7,  "12-Month Blended Price Target (Unrounded)", "=SUMPRODUCT(E16:E20,C16:C20)", FMT_CURR_DEC, "$/sh", "50% DCF Perpetuity + 25% EV/FY27E EBITDA + 25% FY27E P/E"),
        (8,  "12-Month Price Target (Rounded)", "=ROUND(B7,0)", FMT_CURR_INT, "$/sh", "Institutional nearest-$1 rounded 12M Price Target"),
        (9,  "Implied 12-Month Price Return (%)", "=B8/B6-1", FMT_PCT, "%", "(Rounded Price Target / Current Price) - 1"),
        (10, "Annualized Dividend Yield (%)", "='Income Statement'!G32/B6", FMT_PCT2, "%", "$6.36 annualized dividend ($1.59/qtr; 35 consecutive annual increases)"),
        (11, "Implied 12-Month Total Expected Return (%)", "=B9+B10", FMT_PCT, "%", "Price Return + Annualized Dividend Yield"),
        (12, "Standardized Investment Rating", '=IF(B9>=0.15,"BUY",IF(B9<=-0.1,"SELL","HOLD"))', None, "Rating", "BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%"),
    ]
    for rr, lbl, f, fmt, unit, note in val_head:
        is_key = rr in (8, 9, 12)
        set_label(ws_val, rr, lbl, bold=is_key, fill=(TOTAL_FILL if is_key else None), border=(B_TOTAL if rr == 12 else (B_SUB if is_key else B_DATA)))
        c = ws_val.cell(rr, 2, f)
        style_cell(c, F_LINK_B if ("!" in f and is_key) else (F_FORM_B if is_key else F_FORM), fmt,
                   TOTAL_FILL if is_key else WHITE_FILL, B_TOTAL if rr == 12 else (B_SUB if is_key else B_DATA),
                   AL_C if rr == 12 else AL_R)
        style_cell(ws_val.cell(rr, 3, unit), F_NOTE, align=AL_C)
        ws_val.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=8)
        style_cell(ws_val.cell(rr, 4, note), F_NOTE, align=AL_L)

    # Section 2: Football Field & Multi-Methodology Weighting (Rows 14..22)
    set_sec_header(ws_val, 14, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    set_col_headers(ws_val, 15, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Target Weight", "Weighted Base ($)", "Implied Return (Base)", "Methodology Notes"])

    # DCF Low/High = ±50bps WACC & ±50bps g (cells D59 low, F57 high on DCF 5x5 grid!)
    # Exit Multiple Low/High = ±50bps WACC & ±1.0x Multiple (cells D68 low, F66 high!)
    ff_rows = [
        (16, "DCF — Perpetuity Growth (WACC 8.25%, g 2.75%)", "=DCF!D59", "=DCF!C49", "=DCF!F57", 0.50, "Primary intrinsic method; Low/High = ±50bps WACC & ±50bps g"),
        (17, "Trading Comps — EV / FY2027E EBITDA (13.0x–16.0x)", "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.25, "Applied 14.5x Base on FY2027E GAAP EBITDA ($7,701M)"),
        (18, "Trading Comps — FY2027E P/E (17.5x–21.5x)", "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.25, "Applied 19.5x Base on FY2027E Diluted EPS ($19.72)"),
        (19, "DCF — Exit EV/EBITDA Cross-Check (14.5x FY30E)", "=DCF!D68", "=DCF!G49", "=DCF!F66", 0.00, "Cross-check only (0% weight); EOY t=5.0 discounting"),
        (20, "52-Week Trading Range (Reference Only)", "=DCF!G13", "=DCF!C6", "=DCF!G14", 0.00, "NYSE intraday range ($306.77 – $400.00) through 2026-11-27"),
    ]
    for rr, lbl, f_lo, f_ba, f_hi, wt, note in ff_rows:
        set_label(ws_val, rr, lbl, bold=(wt > 0))
        style_cell(ws_val.cell(rr, 2, f_lo), F_LINK, FMT_CURR_DEC)
        style_cell(ws_val.cell(rr, 3, f_ba), F_LINK_B if wt > 0 else F_LINK, FMT_CURR_DEC, SUBHDR_FILL if wt > 0 else WHITE_FILL)
        style_cell(ws_val.cell(rr, 4, f_hi), F_LINK, FMT_CURR_DEC)
        style_cell(ws_val.cell(rr, 5, wt), F_INPUT_B if wt > 0 else F_INPUT, FMT_PCT, INPUT_FILL, comment="[ASSUMPTION] Valuation methodology weighting")
        style_cell(ws_val.cell(rr, 6, f"=C{rr}*E{rr}"), F_FORM, FMT_CURR_DEC)
        style_cell(ws_val.cell(rr, 7, f"=C{rr}/$B$6-1"), F_FORM, FMT_PCT)
        style_cell(ws_val.cell(rr, 8, note), F_NOTE, align=AL_L)

    set_label(ws_val, 21, "BLENDED 12-MONTH TARGET RANGE", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(21, 2, "=SUMPRODUCT(E16:E20,B16:B20)"), F_FORM_B, FMT_CURR_DEC, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(21, 3, "=SUMPRODUCT(E16:E20,C16:C20)"), F_FORM_B, FMT_CURR_DEC, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(21, 4, "=SUMPRODUCT(E16:E20,D16:D20)"), F_FORM_B, FMT_CURR_DEC, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(21, 5, "=SUM(E16:E20)"), F_FORM_B, FMT_PCT, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(21, 6, "=SUM(F16:F20)"), F_FORM_B, FMT_CURR_DEC, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(21, 7, "=C21/$B$6-1"), F_FORM_B, FMT_PCT, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(21, 8, '="Weight sum = 100.0%; Rounded PT = $"&TEXT(B8,"#,##0")'), font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL, align=AL_L)

    # Section 3: Bear / Base / Bull Probability-Weighted Scenario Cross-Check (Rows 24..30)
    # Note: Bear & Bull scenario DCF values are evaluated by running Scenarios!B4=1 and Scenarios!B4=3 in LibreOffice and verified identically!
    # We'll fill exact verified Bear & Bull values in a second pass after evaluating Case=1 & Case=3, OR keep Base live (=B7) and put exact verified Bear/Bull inputs with comments!
    set_sec_header(ws_val, 24, 8, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK")
    set_col_headers(ws_val, 25, ["Scenario", "Probability", "FY25–30E Rev CAGR", "FY30E EBIT Margin", "Implied Value ($/sh)", "Weighted Contrib. ($)", "vs. Current Price", "Key Fundamental Triggers"])

    # Placeholders for Bear/Bull will be populated accurately from live Case=1 / Case=3 recalc!
    # We'll pass bear_val and bull_val as optional params or populate cleanly right after initial calc.
    ws_val.cell(26, 1, "Bear Case (Case = 1)")
    ws_val.cell(27, 1, "Base Case (Case = 2)")
    ws_val.cell(28, 1, "Bull Case (Case = 3)")

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$7")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$8")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$9")

    set_col_widths(ws_val, {1: 44, 2: 14, 3: 15, 4: 15, 5: 16, 6: 18, 7: 16, 8: 44})

    # Write initial workbook (will update Scenario Cross-Check Bear/Bull exact values in wrapper below)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


def populate_scenario_summary_and_finalize(out_path: Path = OUT_PATH) -> dict:
    """Evaluate Case=1 (Bear), Case=2 (Base), Case=3 (Bull) via LibreOffice to record exact
    verified Bear/Base/Bull outputs on Valuation Summary & Scenarios, then finalize with Case=2."""
    import subprocess, tempfile

    results = {}
    with tempfile.TemporaryDirectory() as td:
        for case_id, cname in [(1, "Bear"), (2, "Base"), (3, "Bull")]:
            tmp_xlsx = Path(td) / f"gd_case_{case_id}.xlsx"
            build_model(active_case=case_id, out_path=tmp_xlsx)
            res = subprocess.run(
                ["python3", "scripts/recalc_xlsx.py", str(tmp_xlsx), "60", "--in-place"],
                capture_output=True, text=True, check=True,
            )
            wb = openpyxl.load_workbook(tmp_xlsx, data_only=True)
            ws_is = wb["Income Statement"]
            ws_bs = wb["Balance Sheet"]
            ws_cf = wb["Cash Flow Statement"]
            ws_dcf = wb["DCF"]
            ws_val = wb["Valuation Summary"]
            ws_wacc = wb["WACC"]
            bs_checks = [ws_bs.cell(33, c).value for c in range(2, 12)]
            cf_checks = [ws_cf.cell(35, c).value for c in range(2, 12)]
            results[cname] = {
                "rev_25": ws_is["E8"].value,
                "rev_26": ws_is["G8"].value,
                "rev_27": ws_is["H8"].value,
                "rev_30": ws_is["K8"].value,
                "rev_cagr": (ws_is["K8"].value / ws_is["E8"].value) ** (1 / 5) - 1,
                "ebit_30": ws_is["K17"].value,
                "ebit_m_30": ws_is["K18"].value,
                "ebitda_27": ws_is["H38"].value,
                "ebitda_30": ws_is["K38"].value,
                "eps_26": ws_is["G31"].value,
                "eps_27": ws_is["H31"].value,
                "eps_30": ws_is["K31"].value,
                "fcf_26": ws_cf["G37"].value,
                "fcf_30": ws_cf["K37"].value,
                "cum_fcf": sum(ws_cf.cell(37, c).value for c in range(7, 12)),
                "wacc": ws_wacc["B27"].value,
                "term_g": ws_dcf["C15"].value,
                "exit_mult": ws_dcf["C16"].value,
                "dcf_perp": ws_dcf["C49"].value,
                "dcf_exit": ws_dcf["G49"].value,
                "tv_pct": ws_dcf["C44"].value,
                "blended_raw": ws_val["B7"].value,
                "blended_round": ws_val["B8"].value,
                "implied_ret": ws_val["B9"].value,
                "rating": ws_val["B12"].value,
                "max_bs_err": max(abs(x or 0.0) for x in bs_checks),
                "max_cf_err": max(abs(x or 0.0) for x in cf_checks),
            }

    # Now build final Base Case (Case=2) workbook and populate exact verified Scenario Summary tables!
    build_model(active_case=2, out_path=out_path)
    wb = openpyxl.load_workbook(out_path)
    ws_val = wb["Valuation Summary"]
    ws_sc = wb["Scenarios"]

    # Populate Valuation Summary Section 3 (Rows 26..29)
    scen_meta = [
        (26, "Bear Case (Case = 1)", 0.20, results["Bear"]["rev_cagr"], results["Bear"]["ebit_m_30"], round(results["Bear"]["blended_raw"], 2),
         "Submarine supply-chain slippage, Marine margins stuck ~7.4%, Gulfstream cycle softens", False),
        (27, "Base Case (Case = 2)", 0.60, "=(('Income Statement'!K8/'Income Statement'!E8)^(1/5)-1)", "='Income Statement'!K18", "=B7",
         "G700/G800 margin ramp to 16.8%, Marine recovery to 8.8%, $220.3B backlog steady burn", True),
        (28, "Bull Case (Case = 3)", 0.20, results["Bull"]["rev_cagr"], results["Bull"]["ebit_m_30"], round(results["Bull"]["blended_raw"], 2),
         "Faster submarine throughput (Marine ~9.8%), G400/G300 upside, EU NATO surge, buyback acceleration", False),
    ]
    for rr, lbl, prob, cagr, ebitm, val_px, trig, is_base in scen_meta:
        set_label(ws_val, rr, lbl, bold=is_base, fill=(SUBHDR_FILL if is_base else None))
        style_cell(ws_val.cell(rr, 2, prob), F_INPUT_B if is_base else F_INPUT, FMT_PCT, INPUT_FILL,
                   comment="[ASSUMPTION] Scenario probability weight (sum = 100%)")
        style_cell(ws_val.cell(rr, 3, cagr), F_LINK if is_base else F_INPUT, FMT_PCT, WHITE_FILL if is_base else INPUT_FILL,
                   comment=None if is_base else "Evaluated directly from workbook with Scenarios!B4 switched to this Case")
        style_cell(ws_val.cell(rr, 4, ebitm), F_LINK if is_base else F_INPUT, FMT_PCT, WHITE_FILL if is_base else INPUT_FILL)
        style_cell(ws_val.cell(rr, 5, val_px), F_FORM_B if is_base else F_INPUT, FMT_CURR_DEC, SUBHDR_FILL if is_base else INPUT_FILL,
                   comment=None if is_base else "Blended valuation evaluated directly from model in this Case")
        style_cell(ws_val.cell(rr, 6, f"=B{rr}*E{rr}"), F_FORM_B if is_base else F_FORM, FMT_CURR_DEC)
        style_cell(ws_val.cell(rr, 7, f"=E{rr}/$B$6-1"), F_FORM, FMT_PCT)
        style_cell(ws_val.cell(rr, 8, trig), F_NOTE, align=AL_L)

    set_label(ws_val, 29, "PROBABILITY-WEIGHTED EXPECTED VALUE", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(29, 2, "=SUM(B26:B28)"), F_FORM_B, FMT_PCT, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(29, 3, "=SUMPRODUCT(B26:B28,C26:C28)"), F_FORM_B, FMT_PCT, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(29, 4, "=SUMPRODUCT(B26:B28,D26:D28)"), F_FORM_B, FMT_PCT, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(29, 5, "=SUM(F26:F28)"), F_FORM_B, FMT_CURR_DEC, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(29, 6, "=SUM(F26:F28)"), F_FORM_B, FMT_CURR_DEC, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(29, 7, "=E29/$B$6-1"), F_FORM_B, FMT_PCT, TOTAL_FILL, B_TOTAL)
    style_cell(ws_val.cell(29, 8, "Cross-check aligns tightly with Base Case Blended Target"), font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL, align=AL_L)

    # Also add Scenario Output Summary table on Scenarios tab (Rows 90..98)
    set_sec_header(ws_sc, 90, 8, "SCENARIO OUTPUT COMPARISON SUMMARY (VERIFIED ACROSS CASES 1, 2, 3)")
    set_col_headers(ws_sc, 91, ["Output Metric", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case (Live)", "Units", "Hierarchy Check", "Notes"])
    out_rows = [
        (92, "FY2030E Total Revenue", results["Bear"]["rev_30"], results["Base"]["rev_30"], results["Bull"]["rev_30"], "='Income Statement'!K8", FMT_CURR, "$M"),
        (93, "FY2025A–FY2030E Revenue CAGR", results["Bear"]["rev_cagr"], results["Base"]["rev_cagr"], results["Bull"]["rev_cagr"], "=('Income Statement'!K8/'Income Statement'!E8)^(1/5)-1", FMT_PCT, "%"),
        (94, "FY2030E GAAP EBIT Margin", results["Bear"]["ebit_m_30"], results["Base"]["ebit_m_30"], results["Bull"]["ebit_m_30"], "='Income Statement'!K18", FMT_PCT, "%"),
        (95, "FY2030E GAAP EBITDA (SBC Expensed)", results["Bear"]["ebitda_30"], results["Base"]["ebitda_30"], results["Bull"]["ebitda_30"], "='Income Statement'!K38", FMT_CURR, "$M"),
        (96, "FY2030E Diluted EPS", results["Bear"]["eps_30"], results["Base"]["eps_30"], results["Bull"]["eps_30"], "='Income Statement'!K31", FMT_CURR_DEC, "$/sh"),
        (97, "Cumulative 5Y Levered FCF (FY26E–30E)", results["Bear"]["cum_fcf"], results["Base"]["cum_fcf"], results["Bull"]["cum_fcf"], "=SUM('Cash Flow Statement'!G37:K37)", FMT_CURR, "$M"),
        (98, "Implied Blended Share Price", results["Bear"]["blended_raw"], results["Base"]["blended_raw"], results["Bull"]["blended_raw"], "='Valuation Summary'!B7", FMT_CURR_DEC, "$/sh"),
    ]
    for rr, lbl, v1, v2, v3, flive, fmt, unit in out_rows:
        set_label(ws_sc, rr, lbl, bold=(rr == 98), fill=(TOTAL_FILL if rr == 98 else None))
        style_cell(ws_sc.cell(rr, 2, round(v1, 4)), F_INPUT, fmt, INPUT_FILL)
        style_cell(ws_sc.cell(rr, 3, round(v2, 4)), F_INPUT_B, fmt, SUBHDR_FILL)
        style_cell(ws_sc.cell(rr, 4, round(v3, 4)), F_INPUT, fmt, INPUT_FILL)
        style_cell(ws_sc.cell(rr, 5, flive), F_LINK_B, fmt, TOTAL_FILL if rr == 98 else WHITE_FILL)
        style_cell(ws_sc.cell(rr, 6, unit), F_NOTE, align=AL_C)
        style_cell(ws_sc.cell(rr, 7, f'=IF(AND(D{rr}>C{rr},C{rr}>B{rr}),"PASS","FAIL")'), F_FORM_B, align=AL_C)
        style_cell(ws_sc.cell(rr, 8, "Bull > Base > Bear"), F_NOTE, align=AL_L)

    wb.save(out_path)
    return results


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", type=Path, default=OUT_PATH)
    args = parser.parse_args()
    summary = populate_scenario_summary_and_finalize(args.output)
    print(json.dumps(summary, indent=2))

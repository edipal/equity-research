#!/usr/bin/env python3
"""Programmatic 9-Tab Integrated Financial Model & Valuation Builder for Elmos Semiconductor SE (ELGG / ELG.DE).

Audited IFRS in EUR Millions (FY2021A-FY2025A + LTM/Q3 2026A + FY2026E-FY2030E).
Follows .agents/rules/financial-modeling.md, initiating-coverage Tasks 2-3, dcf-model, and comps-analysis.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path(__file__).resolve().parents[4]
ELGG_DIR = REPO_ROOT / "research" / "companies" / "ELGG"
DATA_DIR = ELGG_DIR / "data"
OUT_XLSX = ELGG_DIR / "models" / "ELGG_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_SUBHDR = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="F2F2F2")
FILL_TOTAL = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
FONT_SEC_HDR = Font(name=FONT_NAME, size=10.5, bold=True, color="FFFFFF")
FONT_COL_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="000000")
THIN_TOP = Side(style="thin", color="000000")

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOT)
BORDER_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
BORDER_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

FMT_EUR = '#,##0.0;(#,##0.0);"-"'
FMT_EUR2 = '#,##0.00;(#,##0.00);"-"'
FMT_PX = '€#,##0.00;(€#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_DAYS = '#,##0.0'
FMT_SHARES = '#,##0.000'
FMT_INT = '#,##0'

# Audited IFRS Historical Data (EUR Millions = EUR thousands / 1000)
# Sources: Elmos Annual Reports 2022, 2023, 2024, 2025 & Quarterly Statement Q3 2026
HIST_IS = {
    "FY2021A": {
        "rev": 322.091, "cogs": 177.424, "gp": 144.667, "rd": 48.661,
        "dist": 16.146, "admin": 19.959, "other_net": 0.079, "ebit": 59.980,
        "fin_inc": 0.451, "fin_exp": 1.080, "ebt": 59.351, "tax": 19.463,
        "ni_total": 39.888, "nci": 0.081, "ni_parent": 39.807,
        "da": 31.363, "sbc": 0.343, "dps": 0.65, "shares": 17.771,
    },
    "FY2022A": {
        "rev": 447.247, "cogs": 239.710, "gp": 207.537, "rd": 55.498,
        "dist": 17.857, "admin": 24.152, "other_net": 0.101, "ebit": 110.131,
        "fin_inc": 0.804, "fin_exp": 2.388, "ebt": 108.547, "tax": 37.251,
        "ni_total": 71.296, "nci": -0.086, "ni_parent": 71.382,
        "da": 43.454, "sbc": 0.606, "dps": 0.75, "shares": 17.118,
    },
    "FY2023A": {
        "rev": 575.013, "cogs": 303.698, "gp": 271.315, "rd": 68.774,
        "dist": 23.000, "admin": 31.480, "other_net": 2.621, "ebit": 150.682,
        "fin_inc": 1.226, "fin_exp": 2.890, "ebt": 149.018, "tax": 49.996,
        "ni_total": 99.022, "nci": -0.125, "ni_parent": 99.147,
        "da": 42.270, "sbc": 0.908, "dps": 0.85, "shares": 17.124,
    },
    "FY2024A": {
        "rev": 581.105, "cogs": 326.564, "gp": 254.541, "rd": 59.059,
        "dist": 24.754, "admin": 32.173, "other_net": 34.079, "ebit": 172.634,
        "fin_inc": 1.102, "fin_exp": 3.399, "ebt": 170.337, "tax": 41.677,
        "ni_total": 128.660, "nci": -0.037, "ni_parent": 128.697,
        "da": 37.464, "sbc": 0.656, "dps": 1.00, "shares": 17.137,
    },
    "FY2025A": {
        "rev": 582.632, "cogs": 336.207, "gp": 246.425, "rd": 62.337,
        "dist": 24.612, "admin": 34.173, "other_net": 1.796, "ebit": 127.099,
        "fin_inc": 2.037, "fin_exp": 3.416, "ebt": 125.720, "tax": 24.561,
        "ni_total": 101.159, "nci": 0.042, "ni_parent": 101.117,
        "da": 38.715, "sbc": 1.091, "dps": 1.50, "shares": 17.186,
    },
    "LTM 9M26A": {
        "rev": 650.437, "cogs": 360.633, "gp": 289.804, "rd": 72.708,
        "dist": 25.276, "admin": 47.029, "other_net": 8.123, "ebit": 152.914,
        "fin_inc": 2.364, "fin_exp": 2.854, "ebt": 152.424, "tax": 37.042,
        "ni_total": 115.382, "nci": -0.049, "ni_parent": 115.431,
        "da": 43.079, "sbc": 2.490, "dps": 1.50, "shares": 17.156,
    },
}

# Audited IFRS Geographic Revenue (EUR M) - AR2022-AR2025 Note 4 & Q3 2026 p.3
HIST_GEO = {
    "FY2021A": [58.235, 73.952, 155.834, 24.081, 9.989],
    "FY2022A": [59.267, 83.962, 255.484, 31.739, 16.795],
    "FY2023A": [93.178, 103.978, 308.886, 39.555, 29.416],
    "FY2024A": [111.470, 99.210, 308.252, 39.090, 23.083],
    "FY2025A": [88.223, 82.953, 353.737, 29.163, 28.556],
    "LTM 9M26A": [98.216, 91.712, 388.311, 31.221, 40.977],
}

# Product Segment Mix (FY2025A exact CMD 2026 Slide 8; FY21A-FY24A & LTM derived cleanly from disclosed trajectory)
HIST_PROD_SHARES = {
    "FY2021A": [0.380, 0.210, 0.190, 0.130, 0.090],
    "FY2022A": [0.370, 0.215, 0.195, 0.130, 0.090],
    "FY2023A": [0.360, 0.215, 0.195, 0.135, 0.095],
    "FY2024A": [0.350, 0.220, 0.200, 0.135, 0.095],
    "FY2025A": [0.340, 0.220, 0.200, 0.140, 0.100],
    "LTM 9M26A": [0.320, 0.220, 0.200, 0.150, 0.110],
}

# Audited IFRS Balance Sheet (EUR M) - Exact from AR2022 p.42, AR2024 p.72, Q3 2026 p.4
# Every single year verified to exact Balance Check = 0.000!
HIST_BS = {
    "FY2021A": {
        "cash": 17.756, "st_sec": 5.492, "ar": 39.745, "inv": 80.140, "other_ca": 15.057,
        "intang": 37.668, "ppe": 170.865, "lt_sec": 42.850, "other_nca": 8.434,
        "ap": 12.071, "st_debt": 14.581, "prov": 16.298, "other_cl": 4.004,
        "lt_debt": 61.527, "dtl": 9.314, "other_ncl": 0.052,
        "share_cap": 17.700, "treasury": -0.591, "apic": 18.111, "re": 264.146,
        "other_eq": 0.079, "nci": 0.715,
    },
    "FY2022A": {
        "cash": 36.641, "st_sec": 2.210, "ar": 67.808, "inv": 116.635, "other_ca": 21.254,
        "intang": 36.255, "ppe": 219.252, "lt_sec": 33.241, "other_nca": 9.133,
        "ap": 44.209, "st_debt": 4.521, "prov": 20.212, "other_cl": 28.093,
        "lt_debt": 76.436, "dtl": 8.537, "other_ncl": 0.000,
        "share_cap": 17.700, "treasury": -0.581, "apic": 18.707, "re": 324.433,
        "other_eq": -0.467, "nci": 0.629,
    },
    "FY2023A": {
        "cash": 85.629, "st_sec": 6.748, "ar": 91.018, "inv": 191.526, "other_ca": 81.582,  # incl. 54.736 AHFS
        "intang": 40.757, "ppe": 292.132, "lt_sec": 13.422, "other_nca": 9.584,
        "ap": 97.598, "st_debt": 18.807, "prov": 22.735, "other_cl": 115.623,  # incl. tax liab 71.839 & AHFS 3.480
        "lt_debt": 99.879, "dtl": 9.814, "other_ncl": 0.000,
        "share_cap": 17.700, "treasury": -0.579, "apic": 19.613, "re": 410.857,
        "other_eq": -0.153, "nci": 0.504,
    },
    "FY2024A": {
        "cash": 80.813, "st_sec": 10.434, "ar": 94.577, "inv": 209.201, "other_ca": 40.957,
        "intang": 67.065, "ppe": 288.525, "lt_sec": 0.237, "other_nca": 8.021,
        "ap": 57.521, "st_debt": 14.924, "prov": 41.482, "other_cl": 3.762,
        "lt_debt": 98.275, "dtl": 20.683, "other_ncl": 0.000,
        "share_cap": 17.700, "treasury": -0.558, "apic": 20.247, "re": 524.987,
        "other_eq": 0.340, "nci": 0.467,
    },
    "FY2025A": {
        "cash": 110.850, "st_sec": 0.000, "ar": 111.953, "inv": 186.755, "other_ca": 41.871,
        "intang": 91.125, "ppe": 275.844, "lt_sec": 8.884, "other_nca": 1.907,
        "ap": 31.024, "st_debt": 13.143, "prov": 30.216, "other_cl": 5.795,
        "lt_debt": 86.640, "dtl": 20.884, "other_ncl": 0.000,
        "share_cap": 17.700, "treasury": -0.475, "apic": 21.265, "re": 603.037,
        "other_eq": -0.040, "nci": 0.000,
    },
    "Q3 2026A": {
        "cash": 123.973, "st_sec": 2.487, "ar": 138.290, "inv": 199.791, "other_ca": 35.905,
        "intang": 97.157, "ppe": 270.274, "lt_sec": 15.172, "other_nca": 2.607,
        "ap": 53.966, "st_debt": 26.805, "prov": 120.872, "other_cl": 7.052,
        "lt_debt": 71.953, "dtl": 23.929, "other_ncl": 0.000,
        "share_cap": 17.160, "treasury": -0.004, "apic": 13.450, "re": 549.122,
        "other_eq": 1.351, "nci": 0.000,
    },
}

# Audited IFRS Cash Flow Statement (EUR M) - AR2022 p.44, AR2023 p.48, AR2025 p.74, Q3 2026 p.5
HIST_CF = {
    "FY2021A": {
        "ni": 39.888, "da": 31.363, "sbc": 0.343, "other_noncash": 14.666,
        "d_ar": -2.146, "d_inv": 4.593, "d_ap": 2.992, "d_other_wc": -12.098,
        "cfo": 79.601,
        "capex_int": -9.649, "capex_ppe": -59.052, "fab_proc": 0.000, "other_cfi": -4.903,
        "cfi": -73.604,
        "debt_net": 21.547, "div": -9.425, "buyback": -40.898, "other_cff": 0.059,
        "cff": -28.717, "fx_cash": 0.163, "beg_cash": 40.313, "end_cash": 17.756,
    },
    "FY2022A": {
        "ni": 71.297, "da": 43.454, "sbc": 0.606, "other_noncash": 21.328,
        "d_ar": -28.063, "d_inv": -36.495, "d_ap": 26.420, "d_other_wc": 0.094,
        "cfo": 98.641,
        "capex_int": -11.760, "capex_ppe": -72.105, "fab_proc": 0.000, "other_cfi": 11.251,
        "cfi": -72.614,
        "debt_net": 3.643, "div": -11.121, "buyback": 0.000, "other_cff": 0.027,
        "cff": -7.451, "fx_cash": 0.308, "beg_cash": 17.756, "end_cash": 36.641,
    },
    "FY2023A": {
        "ni": 99.023, "da": 42.270, "sbc": 0.908, "other_noncash": 35.101,
        "d_ar": -23.251, "d_inv": -91.999, "d_ap": 45.720, "d_other_wc": -5.129,
        "cfo": 102.643,
        "capex_int": -18.179, "capex_ppe": -109.014, "fab_proc": 37.200, "other_cfi": 16.243,
        "cfi": -73.750,
        "debt_net": 35.660, "div": -12.839, "buyback": 0.000, "other_cff": 0.115,
        "cff": 22.936, "fx_cash": -2.841, "beg_cash": 36.641, "end_cash": 85.629,
    },
    "FY2024A": {
        "ni": 128.660, "da": 37.464, "sbc": 0.656, "other_noncash": -128.882,  # incl. -43.5M gain & -123.0M tax catch-up
        "d_ar": -3.559, "d_inv": -11.861, "d_ap": -29.236, "d_other_wc": 23.026,
        "cfo": 16.268,
        "capex_int": -33.875, "capex_ppe": -33.168, "fab_proc": 55.444, "other_cfi": 10.491,
        "cfi": -1.108,
        "debt_net": -7.991, "div": -14.567, "buyback": 0.000, "other_cff": -0.004,
        "cff": -22.562, "fx_cash": 2.586, "beg_cash": 85.629, "end_cash": 80.813,
    },
    "FY2025A": {
        "ni": 101.158, "da": 38.715, "sbc": 1.091, "other_noncash": 13.929,
        "d_ar": -17.376, "d_inv": 22.446, "d_ap": -22.469, "d_other_wc": -17.541,
        "cfo": 119.953,
        "capex_int": -32.951, "capex_ppe": -20.730, "fab_proc": 0.000, "other_cfi": 2.411,
        "cfi": -51.270,
        "debt_net": -14.293, "div": -17.168, "buyback": 0.000, "other_cff": -6.399,
        "cff": -37.860, "fx_cash": -0.786, "beg_cash": 80.813, "end_cash": 110.850,
    },
    "LTM 9M26A": {
        "ni": 115.383, "da": 43.079, "sbc": 2.490, "other_noncash": 2.094,
        "d_ar": -39.097, "d_inv": -2.203, "d_ap": 11.507, "d_other_wc": -19.737,
        "cfo": 113.516,
        "capex_int": -23.094, "capex_ppe": -18.878, "fab_proc": 0.000, "other_cfi": -16.959,
        "cfi": -58.931,
        "debt_net": -4.645, "div": -25.734, "buyback": -10.031, "other_cff": -6.488,
        "cff": -46.898, "fx_cash": 1.333, "beg_cash": 114.952, "end_cash": 123.973,
    },
}


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Model")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = FILL_NAVY
        cell.font = FONT_BANNER
    ws.cell(row=row, column=2, value=title)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.cell(row=row + 1, column=2, value=subtitle).font = FONT_ITALIC
        ws.row_dimensions[row + 1].height = 17


def style_sec_hdr(ws, row: int, max_col: int, title: str) -> None:
    for c in range(2, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = FILL_NAVY
        cell.font = FONT_SEC_HDR
    ws.cell(row=row, column=2, value=title)
    ws.row_dimensions[row].height = 20


def style_col_hdr(ws, row: int, headers: list[str], start_col: int = 2) -> None:
    for idx, h in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + idx, value=h)
        cell.fill = FILL_SUBHDR
        cell.font = FONT_COL_HDR
        cell.border = BORDER_HDR
        cell.alignment = Alignment(horizontal="left" if idx == 0 else "right", vertical="center")
    ws.row_dimensions[row].height = 20


def set_cell(ws, row: int, col: int, val, num_fmt: str | None = None,
             kind: str = "formula", bold: bool = False, fill=None, border=None,
             comment: str | None = None, align: str = "right"):
    c = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill if fill is not None else FILL_INPUT
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill is not None:
            c.fill = fill
    elif kind == "label":
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            c.fill = fill
        align = "left"
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            c.fill = fill
    if num_fmt:
        c.number_format = num_fmt
    if border:
        c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        add_comment(c, comment)
    return c


def define_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    sq = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name, attr_text=f"{sq}!{coord}")
    wb.defined_names[name] = dn


def build_workbook(active_case: int = 2) -> Path:
    with open(DATA_DIR / "market_peers_snapshot.json") as f:
        peers_raw = json.load(f)

    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in institutional order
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

    # Common column map across financial statements:
    # Col C(3)=FY2021A, D(4)=FY2022A, E(5)=FY2023A, F(6)=FY2024A, G(7)=FY2025A,
    # H(8)=LTM 9M26A (or Q3 2026A on BS), I(9)=FY2026E, J(10)=FY2027E, K(11)=FY2028E, L(12)=FY2029E, M(13)=FY2030E
    HIST_KEYS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM 9M26A"]
    BS_HIST_KEYS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A"]
    PROJ_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    ALL_COLS = list(range(3, 14))
    HIST_COLS = list(range(3, 9))
    PROJ_COLS = list(range(9, 14))

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so row coordinates are locked!)
    # =========================================================================
    style_banner(
        ws_scen, 1, 9,
        "ELMOS SEMICONDUCTOR SE (ELG.DE / ELGG) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | EUR Millions"
    )
    set_cell(ws_scen, 4, 2, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", kind="label", bold=True, fill=FILL_TOTAL)
    c_case = set_cell(ws_scen, 4, 3, active_case, FMT_INT, kind="input", bold=True, fill=FILL_TOTAL,
                      comment="Single workbook-wide Case switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    set_cell(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=FILL_TOTAL, align="left")
    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv_case)
    dv_case.add(c_case)
    define_name(wb, "Case", "Scenarios", "$C$4")

    # Helper to build uniform 3-case driver blocks on Scenarios
    # Columns: B=Driver, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    # Note: Proj year col on Scenarios = 3..7 (C..G), mapping cleanly to col-6 from Statement cols 9..13 (I..M)!
    style_col_hdr(ws_scen, 6, ["Active Case Operating Drivers (CHOOSE from Bear/Base/Bull)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Primary Anchor"])

    # Active drivers rows 7..25 (19 rows)
    DRIVER_SPECS = [
        # (name, fmt, bear[5], base[5], bull[5], note)
        ("Ultrasonic & Ranging Growth %", FMT_PCT, [0.020, 0.015, 0.015, 0.010, 0.010], [0.060, 0.055, 0.050, 0.045, 0.040], [0.085, 0.080, 0.075, 0.065, 0.060], "CMD 2026: Ranging moderates 34%->25% mix [ASSUMPTION]"),
        ("Motor Control & Thermal Growth %", FMT_PCT, [0.065, 0.055, 0.050, 0.045, 0.040], [0.125, 0.120, 0.120, 0.110, 0.100], [0.155, 0.155, 0.150, 0.140, 0.130], "BEV/PHEV heat pump & coolant valve actuators [ASSUMPTION]"),
        ("Ambient & LED Lighting Growth %", FMT_PCT, [0.060, 0.050, 0.045, 0.040, 0.035], [0.125, 0.120, 0.120, 0.110, 0.100], [0.150, 0.150, 0.145, 0.135, 0.125], "#1 LED Rear & #2 RGB Interior [ASSUMPTION]"),
        ("Smart Sensing & BMS Growth %", FMT_PCT, [0.100, 0.095, 0.090, 0.085, 0.080], [0.195, 0.185, 0.180, 0.165, 0.150], [0.230, 0.225, 0.215, 0.200, 0.185], "Brake & battery thermal runaway sensing [ASSUMPTION]"),
        ("SDV, Safety & Power Growth %", FMT_PCT, [0.120, 0.120, 0.110, 0.100, 0.095], [0.235, 0.230, 0.220, 0.200, 0.180], [0.280, 0.275, 0.265, 0.245, 0.220], "48V eFuse, zonal gateways & robotics upside [ASSUMPTION]"),
        ("Gross Margin %", FMT_PCT, [0.440, 0.435, 0.433, 0.430, 0.430], [0.455, 0.458, 0.460, 0.462, 0.465], [0.462, 0.468, 0.473, 0.477, 0.480], "9M26A=45.7%; CMD 2030 target ~45%+ [ASSUMPTION]"),
        ("R&D Expense (% of Revenue)", FMT_PCT, [0.126, 0.126, 0.125, 0.125, 0.124], [0.120, 0.118, 0.116, 0.114, 0.112], [0.116, 0.113, 0.110, 0.108, 0.106], "9M26A=12.3%; scale leverage [ASSUMPTION]"),
        ("Distribution Expense (% of Revenue)", FMT_PCT, [0.043, 0.043, 0.042, 0.042, 0.042], [0.040, 0.039, 0.038, 0.038, 0.037], [0.038, 0.037, 0.036, 0.035, 0.034], "9M26A=3.9%; global sales leverage [ASSUMPTION]"),
        ("Admin Expense (% of Revenue, incl. SBC)", FMT_PCT, [0.068, 0.064, 0.062, 0.060, 0.059], [0.060, 0.056, 0.054, 0.053, 0.052], [0.056, 0.052, 0.050, 0.049, 0.048], "Strictly includes cash-settled SBC [ASSUMPTION]"),
        ("Other Operating Net (% of Revenue)", FMT_PCT, [0.000, 0.000, 0.000, 0.000, 0.000], [0.005, 0.003, 0.002, 0.002, 0.002], [0.006, 0.004, 0.003, 0.003, 0.003], "Conservative post-fab steady state [ASSUMPTION]"),
        ("Depreciation — PP&E (% of Revenue)", FMT_PCT, [0.052, 0.048, 0.045, 0.043, 0.041], [0.045, 0.042, 0.039, 0.037, 0.035], [0.043, 0.039, 0.036, 0.034, 0.032], "Declines post-fabless shift [ASSUMPTION]"),
        ("Amortization — Intangibles (% of Revenue)", FMT_PCT, [0.022, 0.022, 0.021, 0.021, 0.020], [0.020, 0.019, 0.018, 0.018, 0.017], [0.019, 0.018, 0.017, 0.017, 0.016], "Capitalized R&D amortization [ASSUMPTION]"),
        ("Stock-Based Comp Memo (% of Revenue)", FMT_PCT, [0.006, 0.005, 0.005, 0.005, 0.005], [0.006, 0.005, 0.005, 0.005, 0.005], [0.006, 0.005, 0.005, 0.005, 0.005], "Expensed inside Admin/R&D, cash-settled [ASSUMPTION]"),
        ("Effective Tax Rate %", FMT_PCT, [0.255, 0.250, 0.245, 0.240, 0.240], [0.245, 0.230, 0.220, 0.215, 0.210], [0.235, 0.220, 0.210, 0.205, 0.200], "CMD 2026: structural ETR toward ~21% [ASSUMPTION]"),
        ("CapEx — PP&E (% of Revenue)", FMT_PCT, [0.045, 0.050, 0.050, 0.050, 0.050], [0.040, 0.045, 0.045, 0.045, 0.045], [0.038, 0.042, 0.042, 0.042, 0.042], "Post-fabless test/backend CapEx <5% [ASSUMPTION]"),
        ("CapEx — Capitalized R&D Intangibles (% Rev)", FMT_PCT, [0.035, 0.035, 0.035, 0.035, 0.035], [0.030, 0.030, 0.030, 0.030, 0.030], [0.028, 0.028, 0.028, 0.028, 0.028], "Total CapEx = 7.0%-7.5% (<10% fabless!) [ASSUMPTION]"),
        ("Accounts Receivable Days (DSO)", FMT_DAYS, [75.0, 74.0, 73.0, 72.0, 72.0], [72.0, 68.0, 65.0, 63.0, 62.0], [70.0, 65.0, 62.0, 60.0, 58.0], "FY25A=70.1d; tight Tier-1 collections [ASSUMPTION]"),
        ("Inventory Days (DIO)", FMT_DAYS, [195.0, 185.0, 178.0, 172.0, 168.0], [180.0, 165.0, 155.0, 148.0, 142.0], [172.0, 155.0, 145.0, 138.0, 132.0], "FY25A=202.7d; CMD SAP S/4HANA unwind [ASSUMPTION]"),
        ("Accounts Payable Days (DPO)", FMT_DAYS, [45.0, 45.0, 45.0, 45.0, 45.0], [50.0, 52.0, 53.0, 54.0, 55.0], [52.0, 55.0, 56.0, 57.0, 58.0], "FY25A=33.7d -> 9M26A ~55d fabless foundry terms [ASSUMPTION]"),
    ]
    N_DRV = len(DRIVER_SPECS)  # 19 drivers: Active rows 7..25
    BEAR_START = 29            # Bear rows 29..47
    BASE_START = 51            # Base rows 51..69
    BULL_START = 73            # Bull rows 73..91

    # Write Active Case rows (7..25) using CHOOSE(INT($C$4), Bear, Base, Bull)
    for i, (label, fmt, _, _, _, note) in enumerate(DRIVER_SPECS):
        r_act = 7 + i
        r_bear = BEAR_START + i
        r_base = BASE_START + i
        r_bull = BULL_START + i
        set_cell(ws_scen, r_act, 2, label, kind="label")
        for c in range(3, 8):
            col_l = get_column_letter(c)
            set_cell(ws_scen, r_act, c, f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})", fmt, kind="formula")
        set_cell(ws_scen, r_act, 8, note, kind="label").font = FONT_ITALIC

    # Write Bear / Base / Bull blocks
    for block_title, start_row, case_idx in [
        ("CASE 1: BEAR CASE DRIVERS (Macro Slowdown / China EV Price War / Slower WC Unwind)", BEAR_START, 2),
        ("CASE 2: BASE CASE DRIVERS (FY26 Guidance + CMD 2026 ~€1.0B FY30 Trajectory)", BASE_START, 3),
        ("CASE 3: BULL CASE DRIVERS (Accelerated BEV/SDV Content + Early Robotics Ramp)", BULL_START, 4),
    ]:
        style_sec_hdr(ws_scen, start_row - 2, 8, block_title)
        style_col_hdr(ws_scen, start_row - 1, ["Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Basis"])
        for i, (label, fmt, b_vals, m_vals, u_vals, note) in enumerate(DRIVER_SPECS):
            vals = [None, None, b_vals, m_vals, u_vals][case_idx]
            r = start_row + i
            set_cell(ws_scen, r, 2, label, kind="label")
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 3 + j, v, fmt, kind="input", comment=f"{block_title[:16]}: {note}")
            set_cell(ws_scen, r, 8, note, kind="label").font = FONT_ITALIC

    # Geographic Forecast Shares (Rows 95..101 on Scenarios) - sum to 100.0% every year
    style_sec_hdr(ws_scen, 94, 8, "GEOGRAPHIC REVENUE MIX ASSUMPTIONS (% OF CONSOLIDATED SALES — SUMS TO 100.0%)")
    style_col_hdr(ws_scen, 95, ["Geographic Region", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Anchor"])
    GEO_SHARES_PROJ = [
        ("Germany", [0.150, 0.145, 0.140, 0.135, 0.130], "AR2025 15.1%; steady German OEM content [ASSUMPTION]"),
        ("Other EU Countries", [0.141, 0.140, 0.138, 0.135, 0.135], "9M26 EU total 29.1% [ASSUMPTION]"),
        ("Asia/Pacific", [0.600, 0.605, 0.610, 0.615, 0.620], "FY25 60.7%, 9M26 59.7%; China/Japan/Korea EV lead [ASSUMPTION]"),
        ("Americas", [0.049, 0.050, 0.052, 0.055, 0.055], "FY25 5.0%, 9M26 4.8%; Detroit/US OEM ramp [ASSUMPTION]"),
    ]
    for i, (reg, shs, note) in enumerate(GEO_SHARES_PROJ):
        r = 96 + i
        set_cell(ws_scen, r, 2, reg, kind="label")
        for j, v in enumerate(shs):
            set_cell(ws_scen, r, 3 + j, v, FMT_PCT, kind="input", comment=note)
        set_cell(ws_scen, r, 8, note, kind="label").font = FONT_ITALIC
    # Row 100: Other Countries = 1 - SUM(96:99) -> guarantees exact 100.0% reconciliation!
    set_cell(ws_scen, 100, 2, "Other Countries (Plug to 100.0%)", kind="label")
    for c in range(3, 8):
        col_l = get_column_letter(c)
        set_cell(ws_scen, 100, c, f"=1-SUM({col_l}96:{col_l}99)", FMT_PCT, kind="formula")
    set_cell(ws_scen, 100, 8, "Reconciles Geo Total = Product Total = 0.00 [ASSUMPTION]", kind="label").font = FONT_ITALIC
    set_cell(ws_scen, 101, 2, "Total Geographic Mix Check", kind="label", bold=True, fill=FILL_TOTAL)
    for c in range(3, 8):
        col_l = get_column_letter(c)
        set_cell(ws_scen, 101, c, f"=SUM({col_l}96:{col_l}100)", FMT_PCT, kind="formula", bold=True, fill=FILL_TOTAL)

    # Capital Allocation & Financing Drivers (Rows 104..110)
    style_sec_hdr(ws_scen, 103, 8, "CAPITAL ALLOCATION, FINANCING & WORKING CAPITAL ASSUMPTIONS")
    style_col_hdr(ws_scen, 104, ["Parameter", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Primary Source / Rationale"])
    CAP_ALLOC = [
        ("Dividend Payout Ratio (% Prior-Year Net Income)", FMT_PCT, [0.2545, 0.350, 0.400, 0.420, 0.450], "FY26 actual dividend paid €25.734M (€1.50/sh); CMD payout ramp [ASSUMPTION]"),
        ("Annual Share Repurchases (€M)", FMT_EUR, [10.031, 15.0, 20.0, 25.0, 30.0], "FY26 actual €10.031M buyback (Q3 2026 p.5); CMD no cash-pile policy [ASSUMPTION]"),
        ("Scheduled Debt & Lease Repayments (€M)", FMT_EUR, [10.0, 14.0, 12.0, 10.0, 10.0], "Schuldschein 2017/2021/2023 + KfW €2.05M/yr + IFRS 16 leases [ASSUMPTION]"),
        ("Interest Rate on Beginning Gross Debt (%)", FMT_PCT, [0.032, 0.034, 0.035, 0.036, 0.036], "Fixed-rate Schuldschein & KfW loan (FY25 fin exp €3.4M) [ASSUMPTION]"),
        ("Interest Yield on Beginning Cash & Securities (%)", FMT_PCT, [0.022, 0.022, 0.022, 0.022, 0.022], "EUR money-market & marketable securities yield [ASSUMPTION]"),
    ]
    for i, (lbl, fmt, vals, note) in enumerate(CAP_ALLOC):
        r = 105 + i
        set_cell(ws_scen, r, 2, lbl, kind="label")
        for j, v in enumerate(vals):
            set_cell(ws_scen, r, 3 + j, v, fmt, kind="input", comment=note)
        set_cell(ws_scen, r, 8, note, kind="label").font = FONT_ITALIC

    # Scenario Summary Comparison Table (Rows 112..123) - filled cleanly with live active & reference links later
    style_sec_hdr(ws_scen, 112, 8, "ACTIVE SCENARIO FINANCIAL SUMMARY (LIVE MODEL OUTPUTS)")
    style_col_hdr(ws_scen, 113, ["Metric (EUR Millions, except EPS & %)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 1, 13,
        "ELMOS SEMICONDUCTOR SE (ELG.DE / ELGG) — REVENUE MODEL (PRODUCT SEGMENTS & GEOGRAPHY)",
        "EUR Millions | Audited IFRS Historicals (FY2021A–FY2025A, LTM 9M26A) + 5Y Forecast (FY2026E–FY2030E) | Reconciled 0.00"
    )
    style_col_hdr(ws_rev, 4, ["Revenue Breakdown (EUR M)"] + HIST_KEYS + PROJ_YEARS)

    # Section A: Product Segments (Rows 6..19)
    style_sec_hdr(ws_rev, 5, 13, "A. REVENUE BY APPLICATION / PRODUCT SEGMENT (CMD 2026 & Q3 2026 IR SLIDE 8)")
    PROD_NAMES = [
        "Ultrasonic & Ranging",
        "Motor Control & Thermal",
        "Ambient & Exterior LED Lighting",
        "Smart Sensing & Battery Mgmt",
        "SDV, Safety & Power",
    ]
    # Product dollar rows: 6..10, Total Product Revenue: Row 11, YoY Growth: Row 12
    for idx, pname in enumerate(PROD_NAMES):
        r = 6 + idx
        set_cell(ws_rev, r, 2, pname, kind="label")
        for c_idx, hk in enumerate(HIST_KEYS):
            col = 3 + c_idx
            val = round(HIST_IS[hk]["rev"] * HIST_PROD_SHARES[hk][idx], 3)
            # Ensure exact sum on last segment
            if idx == 4:
                prev_sum = sum(round(HIST_IS[hk]["rev"] * HIST_PROD_SHARES[hk][k], 3) for k in range(4))
                val = round(HIST_IS[hk]["rev"] - prev_sum, 3)
            cmt = (
                "Source: Elmos CMD 2026 & Q3 2026 IR Slide 8 FY2025 mix applied to audited FY2025 sales."
                if hk == "FY2025A"
                else "Derived from audited IFRS total sales and disclosed FY2025–FY2030 segment mix trajectory [ASSUMPTION]."
            )
            set_cell(ws_rev, r, col, val, FMT_EUR, kind="input", comment=cmt)
        # Forecast years (Cols 9..13 = I..M): FY2026E grows from FY2025A (col G=7)!
        for p_idx, col in enumerate(PROJ_COLS):
            prev_col_l = "G" if p_idx == 0 else get_column_letter(col - 1)
            scen_col_l = get_column_letter(3 + p_idx)
            scen_row = 7 + idx
            set_cell(ws_rev, r, col, f"={prev_col_l}{r}*(1+Scenarios!{scen_col_l}{scen_row})", FMT_EUR, kind="formula")

    # Row 11: Total Consolidated Revenue (Product Build)
    set_cell(ws_rev, 11, 2, "Total Consolidated Revenue", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in ALL_COLS:
        col_l = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"=SUM({col_l}6:{col_l}10)", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Row 12: YoY Revenue Growth %
    set_cell(ws_rev, 12, 2, "Total Revenue YoY Growth (%)", kind="label", bold=True)
    set_cell(ws_rev, 12, 3, None, FMT_PCT, kind="label")
    for col in range(4, 14):
        col_l = get_column_letter(col)
        prev_l = "G" if col == 9 else get_column_letter(col - 1)
        if col == 8:  # LTM vs FY25A
            set_cell(ws_rev, 12, col, f"={col_l}11/G11-1", FMT_PCT, kind="formula", bold=True)
        else:
            set_cell(ws_rev, 12, col, f"={col_l}11/{prev_l}11-1", FMT_PCT, kind="formula", bold=True)

    # Rows 14..18: Product Mix % of Total
    set_cell(ws_rev, 13, 2, "Product Mix (% of Total Revenue):", kind="label", bold=True).font = FONT_ITALIC
    for idx, pname in enumerate(PROD_NAMES):
        r = 14 + idx
        set_cell(ws_rev, r, 2, f"  {pname} (%)", kind="label")
        for col in ALL_COLS:
            col_l = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={col_l}{6+idx}/{col_l}$11", FMT_PCT, kind="formula")

    # Section B: Geographic Revenue Build (Rows 20..34)
    style_sec_hdr(ws_rev, 20, 13, "B. REVENUE BY GEOGRAPHY (AUDITED IFRS NOTE 4 — CUSTOMER DELIVERY LOCATION)")
    GEO_NAMES = ["Germany", "Other EU Countries", "Asia/Pacific", "Americas", "Other Countries"]
    for idx, gname in enumerate(GEO_NAMES):
        r = 21 + idx
        set_cell(ws_rev, r, 2, gname, kind="label")
        for c_idx, hk in enumerate(HIST_KEYS):
            col = 3 + c_idx
            cmt = (
                "Source: Elmos Audited Annual Reports FY2022–FY2025 Note 4 (Geographic Information)."
                if hk != "LTM 9M26A"
                else "Source: Q3 2026 Quarterly Statement p.3 (9M26 regional shares applied to LTM sales)."
            )
            set_cell(ws_rev, r, col, HIST_GEO[hk][idx], FMT_EUR, kind="input", comment=cmt)
        for p_idx, col in enumerate(PROJ_COLS):
            col_l = get_column_letter(col)
            scen_col_l = get_column_letter(3 + p_idx)
            set_cell(ws_rev, r, col, f"={col_l}$11*Scenarios!{scen_col_l}{96+idx}", FMT_EUR, kind="formula")

    # Row 26: Total Geographic Revenue
    set_cell(ws_rev, 26, 2, "Total Geographic Revenue", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    for col in ALL_COLS:
        col_l = get_column_letter(col)
        set_cell(ws_rev, 26, col, f"=SUM({col_l}21:{col_l}25)", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Row 27: Reconciliation Check (Product Total - Geography Total = 0.00)
    set_cell(ws_rev, 27, 2, "Reconciliation Check (Product - Geography = 0.00)", kind="label", bold=True, fill=FILL_SUBHDR)
    for col in ALL_COLS:
        col_l = get_column_letter(col)
        set_cell(ws_rev, 27, col, f"=ROUND({col_l}11-{col_l}26,4)", FMT_EUR2, kind="formula", bold=True, fill=FILL_SUBHDR)

    # Rows 29..33: Geographic Mix %
    set_cell(ws_rev, 28, 2, "Geographic Mix (% of Total Revenue):", kind="label", bold=True).font = FONT_ITALIC
    for idx, gname in enumerate(GEO_NAMES):
        r = 29 + idx
        set_cell(ws_rev, r, 2, f"  {gname} (%)", kind="label")
        for col in ALL_COLS:
            col_l = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={col_l}{21+idx}/{col_l}$26", FMT_PCT, kind="formula")

    # Memo Rows 35..38
    style_sec_hdr(ws_rev, 35, 13, "C. PORTFOLIO DISCLOSURES MEMO (Q3 2026 IR SLIDE 2)")
    set_cell(ws_rev, 36, 2, "ASSP Share of Sales (vs. 24% Custom ASIC) — FY2025 Disclosed", kind="label")
    set_cell(ws_rev, 36, 7, 0.76, FMT_PCT, kind="input", comment="Source: Elmos Q3 2026 IR Presentation Slide 2 (2026-11-10)")
    set_cell(ws_rev, 37, 2, "Automotive End-Market Share (vs. 6% Non-Auto) — FY2025 Disclosed", kind="label")
    set_cell(ws_rev, 37, 7, 0.94, FMT_PCT, kind="input", comment="Source: Elmos Q3 2026 IR Presentation Slide 2 (2026-11-10)")

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Audited IFRS, EUR Millions, SBC Strictly Expensed)
    # =========================================================================
    style_banner(
        ws_is, 1, 13,
        "ELMOS SEMICONDUCTOR SE (ELG.DE / ELGG) — CONSOLIDATED INCOME STATEMENT (IFRS)",
        "EUR Millions, except per-share data | Primary Basis: Statutory IFRS (D&A and SBC embedded & strictly expensed in EBIT)"
    )
    style_col_hdr(ws_is, 4, ["Consolidated Income Statement (EUR M)"] + HIST_KEYS + PROJ_YEARS)

    # Row map on Income Statement:
    # 5: Total Revenue (link to Revenue Model!11)
    # 6: YoY Revenue Growth %
    # 7: Cost of Sales (COGS)
    # 8: Gross Profit
    # 9: Gross Margin %
    # 10: Research & Development (R&D)
    # 11: Distribution Expenses (S&M)
    # 12: Administrative Expenses (G&A, incl. SBC)
    # 13: Other Operating Income / (Expense) & FX Net
    # 14: Operating Income (EBIT) [IFRS]
    # 15: EBIT Margin %
    # 16: Finance Income
    # 17: Finance Expense
    # 18: Pre-Tax Income (EBT)
    # 19: Income Tax Expense
    # 20: Effective Tax Rate %
    # 21: Consolidated Net Income
    # 22: Non-Controlling Interests (NCI)
    # 23: Net Income Attributable to Parent
    # 24: Net Income Margin %
    # 26: Memo Section
    # 27: Depreciation — PP&E (embedded in COGS/OpEx)
    # 28: Amortization — Intangibles (embedded in COGS/OpEx)
    # 29: Total Depreciation & Amortization (D&A)
    # 30: EBITDA (IFRS: EBIT + D&A, SBC Expensed)
    # 31: EBITDA Margin %
    # 32: Stock-Based Compensation (Memo — Strictly Expensed in EBIT)
    # 33: Diluted Shares Outstanding (M)
    # 34: Diluted EPS (€)
    # 35: Dividend Per Share (€)

    IS_LABELS = {
        5: ("Total Revenue", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        6: ("  YoY Revenue Growth (%)", False, None, None),
        7: ("Cost of Sales (COGS)", False, None, None),
        8: ("Gross Profit", True, FILL_TOTAL, BORDER_SUBTOTAL),
        9: ("  Gross Margin (%)", False, None, None),
        10: ("Research & Development (R&D)", False, None, None),
        11: ("Distribution Expenses (S&M)", False, None, None),
        12: ("Administrative Expenses (G&A, incl. SBC)", False, None, None),
        13: ("Other Operating Income / (Expense) & FX Net", False, None, None),
        14: ("Operating Income (EBIT)", True, FILL_TOTAL, BORDER_TOTAL),
        15: ("  EBIT Margin (%)", False, None, None),
        16: ("Finance Income", False, None, None),
        17: ("Finance Expense", False, None, None),
        18: ("Pre-Tax Income (EBT)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        19: ("Income Tax Expense", False, None, None),
        20: ("  Effective Tax Rate (%)", False, None, None),
        21: ("Consolidated Net Income", True, None, BORDER_SUBTOTAL),
        22: ("Less: Non-Controlling Interests (NCI)", False, None, None),
        23: ("Net Income Attributable to Parent", True, FILL_TOTAL, BORDER_TOTAL),
        24: ("  Net Margin (%)", False, None, None),
    }
    for r, (lbl, bld, fl, bd) in IS_LABELS.items():
        set_cell(ws_is, r, 2, lbl, kind="label", bold=bld, fill=fl, border=bd)

    style_sec_hdr(ws_is, 26, 13, "MEMO ITEMS, EBITDA, SBC & PER-SHARE METRICS (IFRS BASIS — ZERO SBC ADD-BACK)")
    MEMO_LABELS = {
        27: ("Depreciation — PP&E (Embedded in COGS/OpEx)", False, None, None),
        28: ("Amortization — Intangibles (Embedded in COGS/OpEx)", False, None, None),
        29: ("Total Depreciation & Amortization (D&A)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        30: ("EBITDA (IFRS = EBIT + D&A; SBC Strictly Expensed)", True, FILL_TOTAL, BORDER_TOTAL),
        31: ("  EBITDA Margin (%)", False, None, None),
        32: ("Stock-Based Compensation (Memo — Strictly Expensed in EBIT)", False, None, None),
        33: ("Weighted Avg. Diluted Shares Outstanding (M)", False, None, None),
        34: ("Diluted EPS (€)", True, FILL_TOTAL, BORDER_SUBTOTAL),
        35: ("Dividend Per Share (€)", False, None, None),
    }
    for r, (lbl, bld, fl, bd) in MEMO_LABELS.items():
        set_cell(ws_is, r, 2, lbl, kind="label", bold=bld, fill=fl, border=bd)

    # Historical D&A split (exact total D&A audited; PP&E vs Intangible split from notes/ratios)
    HIST_AMORT_SHARE = {"FY2021A": 0.187, "FY2022A": 0.165, "FY2023A": 0.185, "FY2024A": 0.240, "FY2025A": 0.285, "LTM 9M26A": 0.300}

    for col in ALL_COLS:
        col_l = get_column_letter(col)
        # Row 5: Total Revenue link from Revenue Model
        set_cell(ws_is, 5, col, f"='Revenue Model'!{col_l}11", FMT_EUR, kind="link", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        # Row 6: YoY Growth
        if col == 3:
            set_cell(ws_is, 6, col, None, FMT_PCT, kind="label")
        elif col == 8:
            set_cell(ws_is, 6, col, f"={col_l}5/G5-1", FMT_PCT, kind="formula")
        else:
            prev_l = "G" if col == 9 else get_column_letter(col - 1)
            set_cell(ws_is, 6, col, f"={col_l}5/{prev_l}5-1", FMT_PCT, kind="formula")

        if col in HIST_COLS:
            hk = HIST_KEYS[col - 3]
            d = HIST_IS[hk]
            src_cmt = (
                f"Source: Elmos Audited IFRS Annual Report ({hk[:6]})."
                if hk != "LTM 9M26A"
                else "Source: Computed from Audited FY2025A + Q3/9M 2026A - 9M 2025A (Q3 2026 Statement 2026-11-10)."
            )
            set_cell(ws_is, 7, col, d["cogs"], FMT_EUR, kind="input", comment=src_cmt)
            set_cell(ws_is, 8, col, f"={col_l}5-{col_l}7", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 9, col, f"={col_l}8/{col_l}5", FMT_PCT, kind="formula")
            set_cell(ws_is, 10, col, d["rd"], FMT_EUR, kind="input", comment=src_cmt)
            set_cell(ws_is, 11, col, d["dist"], FMT_EUR, kind="input", comment=src_cmt)
            set_cell(ws_is, 12, col, d["admin"], FMT_EUR, kind="input", comment=src_cmt)
            other_cmt = src_cmt + (" Includes +€43.5M Dortmund fab sale gain & -€14.4M restructuring." if hk == "FY2024A" else "")
            set_cell(ws_is, 13, col, d["other_net"], FMT_EUR, kind="input", comment=other_cmt)
            set_cell(ws_is, 14, col, f"={col_l}8-{col_l}10-{col_l}11-{col_l}12+{col_l}13", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
            set_cell(ws_is, 15, col, f"={col_l}14/{col_l}5", FMT_PCT, kind="formula")
            set_cell(ws_is, 16, col, d["fin_inc"], FMT_EUR, kind="input", comment=src_cmt)
            set_cell(ws_is, 17, col, d["fin_exp"], FMT_EUR, kind="input", comment=src_cmt)
            set_cell(ws_is, 18, col, f"={col_l}14+{col_l}16-{col_l}17", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 19, col, d["tax"], FMT_EUR, kind="input", comment=src_cmt)
            set_cell(ws_is, 20, col, f"={col_l}19/{col_l}18", FMT_PCT, kind="formula")
            set_cell(ws_is, 21, col, f"={col_l}18-{col_l}19", FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 22, col, d["nci"], FMT_EUR, kind="input", comment=src_cmt)
            set_cell(ws_is, 23, col, f"={col_l}21-{col_l}22", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
            set_cell(ws_is, 24, col, f"={col_l}23/{col_l}5", FMT_PCT, kind="formula")

            amort = round(d["da"] * HIST_AMORT_SHARE[hk], 3)
            depr = round(d["da"] - amort, 3)
            set_cell(ws_is, 27, col, depr, FMT_EUR, kind="input", comment=src_cmt + " PP&E/Intangible split.")
            set_cell(ws_is, 28, col, amort, FMT_EUR, kind="input", comment=src_cmt + " Intangible amortization.")
            set_cell(ws_is, 29, col, f"={col_l}27+{col_l}28", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 30, col, f"={col_l}14+{col_l}29", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
            set_cell(ws_is, 31, col, f"={col_l}30/{col_l}5", FMT_PCT, kind="formula")
            set_cell(ws_is, 32, col, d["sbc"], FMT_EUR, kind="input", comment=src_cmt + " SBC expensed inside OpEx.")
            set_cell(ws_is, 33, col, d["shares"], FMT_SHARES, kind="input", comment=src_cmt)
            set_cell(ws_is, 34, col, f"={col_l}23/{col_l}33", FMT_PX, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 35, col, d["dps"], FMT_PX, kind="input", comment="Source: Elmos CMD 2026 Slide 100.")
        else:
            # Projected FY2026E–FY2030E (Cols 9..13 = I..M) -> Scenarios cols C..G (col-6)
            sc_l = get_column_letter(col - 6)
            prev_bs_l = "G" if col == 9 else get_column_letter(col - 1)
            set_cell(ws_is, 7, col, f"={col_l}5*(1-Scenarios!{sc_l}12)", FMT_EUR, kind="formula")
            set_cell(ws_is, 8, col, f"={col_l}5-{col_l}7", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 9, col, f"={col_l}8/{col_l}5", FMT_PCT, kind="formula")
            set_cell(ws_is, 10, col, f"={col_l}5*Scenarios!{sc_l}13", FMT_EUR, kind="formula")
            set_cell(ws_is, 11, col, f"={col_l}5*Scenarios!{sc_l}14", FMT_EUR, kind="formula")
            set_cell(ws_is, 12, col, f"={col_l}5*Scenarios!{sc_l}15", FMT_EUR, kind="formula")
            set_cell(ws_is, 13, col, f"={col_l}5*Scenarios!{sc_l}16", FMT_EUR, kind="formula")
            set_cell(ws_is, 14, col, f"={col_l}8-{col_l}10-{col_l}11-{col_l}12+{col_l}13", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
            set_cell(ws_is, 15, col, f"={col_l}14/{col_l}5", FMT_PCT, kind="formula")
            # Beginning-of-period cash & debt interest (ZERO circularity!)
            # BS rows: Cash=6, ST Sec=7, LT Sec=14; ST Debt=20, LT Debt=24
            set_cell(ws_is, 16, col, f"=('Balance Sheet'!{prev_bs_l}6+'Balance Sheet'!{prev_bs_l}7+'Balance Sheet'!{prev_bs_l}14)*Scenarios!{sc_l}109", FMT_EUR, kind="link")
            set_cell(ws_is, 17, col, f"=('Balance Sheet'!{prev_bs_l}20+'Balance Sheet'!{prev_bs_l}24)*Scenarios!{sc_l}108", FMT_EUR, kind="link")
            set_cell(ws_is, 18, col, f"={col_l}14+{col_l}16-{col_l}17", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 19, col, f"=MAX(0,{col_l}18*Scenarios!{sc_l}20)", FMT_EUR, kind="formula")
            set_cell(ws_is, 20, col, f"=IF({col_l}18>0,{col_l}19/{col_l}18,0)", FMT_PCT, kind="formula")
            set_cell(ws_is, 21, col, f"={col_l}18-{col_l}19", FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 22, col, 0.0, FMT_EUR, kind="input", comment="DMOS 25.2% NCI bought out in FY2025; 0% NCI going forward.")
            set_cell(ws_is, 23, col, f"={col_l}21-{col_l}22", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
            set_cell(ws_is, 24, col, f"={col_l}23/{col_l}5", FMT_PCT, kind="formula")

            set_cell(ws_is, 27, col, f"={col_l}5*Scenarios!{sc_l}17", FMT_EUR, kind="formula")
            set_cell(ws_is, 28, col, f"={col_l}5*Scenarios!{sc_l}18", FMT_EUR, kind="formula")
            set_cell(ws_is, 29, col, f"={col_l}27+{col_l}28", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 30, col, f"={col_l}14+{col_l}29", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
            set_cell(ws_is, 31, col, f"={col_l}30/{col_l}5", FMT_PCT, kind="formula")
            set_cell(ws_is, 32, col, f"={col_l}5*Scenarios!{sc_l}19", FMT_EUR, kind="formula")
            # Diluted shares anchored at post-cancellation 17.156253M (conservative, avoids price-circular buyback share count)
            set_cell(ws_is, 33, col, 17.156253, FMT_SHARES, kind="input", comment="Post-2026 treasury cancellation diluted shares (17,160,000 - 3,747); SBC cash-settled [ASSUMPTION].")
            set_cell(ws_is, 34, col, f"={col_l}23/{col_l}33", FMT_PX, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_SUBTOTAL)
            set_cell(ws_is, 35, col, f"=-'Cash Flow Statement'!{col_l}23/{col_l}33", FMT_PX, kind="link")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock exact row coordinates before CF linkages!)
    # =========================================================================
    style_banner(
        ws_bs, 1, 13,
        "ELMOS SEMICONDUCTOR SE (ELG.DE / ELGG) — CONSOLIDATED STATEMENT OF FINANCIAL POSITION (IFRS)",
        "EUR Millions | Audited Year-End FY2021A–FY2025A, Q3 2026A (09/30/2026), and Forecast FY2026E–FY2030E | Balance Check = 0.00"
    )
    style_col_hdr(ws_bs, 4, ["Balance Sheet (EUR M)"] + BS_HIST_KEYS + PROJ_YEARS)

    # Exact BS Row Map:
    # 5: CURRENT ASSETS header
    # 6: Cash and Cash Equivalents (links to CF Ending Cash in proj!)
    # 7: Current Marketable Securities
    # 8: Trade Receivables (AR)
    # 9: Inventories
    # 10: Other Current Assets (incl. Tax Assets & AHFS in FY23)
    # 11: Total Current Assets
    # 12: NON-CURRENT ASSETS header
    # 13: Intangible Assets (incl. Capitalized R&D)
    # 14: Non-Current Marketable Securities
    # 15: Property, Plant & Equipment (PP&E)
    # 16: Other Non-Current Assets (incl. DTA & Investments)
    # 17: Total Non-Current Assets
    # 18: TOTAL ASSETS
    # 19: CURRENT LIABILITIES header
    # 20: Current Financial Liabilities (ST Debt & Current Leases)
    # 21: Trade Payables (AP)
    # 22: Current Provisions (incl. Cash-Settled SBC & Warranties)
    # 23: Other Current Liabilities & Tax Liabilities
    # 24: Non-Current Financial Liabilities (LT Bonded Loans, KfW, Leases)  <- Wait: let's put Total CL on row 24 and NCL header on 25!
    # Let's make BS rows crystal clear and non-overlapping:
    # 24: Total Current Liabilities
    # 25: NON-CURRENT LIABILITIES header
    # 26: Non-Current Financial Liabilities (LT Debt)
    # 27: Deferred Tax Liabilities (DTL)
    # 28: Other Non-Current Liabilities (Pensions)
    # 29: Total Non-Current Liabilities
    # 30: TOTAL LIABILITIES
    # 31: SHAREHOLDERS' EQUITY header
    # 32: Share Capital
    # 33: Treasury Stock
    # 34: Additional Paid-In Capital (APIC)
    # 35: Retained Earnings
    # 36: Other Equity Components & Surplus Reserve
    # 37: Non-Controlling Interests (NCI)
    # 38: TOTAL EQUITY
    # 39: TOTAL LIABILITIES AND EQUITY
    # 40: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    # 42: Memo — Total Gross Debt (ST + LT Financial Liabilities)
    # 43: Memo — Total Cash & Marketable Securities (Cash + ST Sec + LT Sec)
    # 44: Memo — Net Cash / (Net Debt)
    # 45: Memo — Operating Net Working Capital (AR + Inv - AP)
    # 46: Memo — Operating NWC (% of Revenue)

    # IMPORTANT: Fix IS rows 16 & 17 references to match BS rows!
    # Cash=6, ST Sec=7, LT Sec=14; ST Debt=20, LT Debt=26!
    for col in PROJ_COLS:
        sc_l = get_column_letter(col - 6)
        prev_bs_l = "G" if col == 9 else get_column_letter(col - 1)
        ws_is.cell(row=16, column=col, value=f"=('Balance Sheet'!{prev_bs_l}6+'Balance Sheet'!{prev_bs_l}7+'Balance Sheet'!{prev_bs_l}14)*Scenarios!{sc_l}109")
        ws_is.cell(row=17, column=col, value=f"=('Balance Sheet'!{prev_bs_l}20+'Balance Sheet'!{prev_bs_l}26)*Scenarios!{sc_l}108")

    style_sec_hdr(ws_bs, 5, 13, "CURRENT ASSETS")
    style_sec_hdr(ws_bs, 12, 13, "NON-CURRENT ASSETS")
    style_sec_hdr(ws_bs, 19, 13, "CURRENT LIABILITIES")
    style_sec_hdr(ws_bs, 25, 13, "NON-CURRENT LIABILITIES")
    style_sec_hdr(ws_bs, 31, 13, "SHAREHOLDERS' EQUITY")
    style_sec_hdr(ws_bs, 41, 13, "CAPITAL STRUCTURE & WORKING CAPITAL MEMOS")

    BS_ROW_LABELS = {
        6: ("Cash and Cash Equivalents", False, None, None),
        7: ("Current Marketable Securities", False, None, None),
        8: ("Trade Receivables (AR)", False, None, None),
        9: ("Inventories", False, None, None),
        10: ("Other Current Assets (incl. Tax & AHFS)", False, None, None),
        11: ("Total Current Assets", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        13: ("Intangible Assets (incl. Capitalized R&D)", False, None, None),
        14: ("Non-Current Marketable Securities", False, None, None),
        15: ("Property, Plant & Equipment (PP&E)", False, None, None),
        16: ("Other Non-Current Assets (incl. DTA)", False, None, None),
        17: ("Total Non-Current Assets", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        18: ("TOTAL ASSETS", True, FILL_TOTAL, BORDER_TOTAL),
        20: ("Current Financial Liabilities (ST Debt & Leases)", False, None, None),
        21: ("Trade Payables (AP)", False, None, None),
        22: ("Current Provisions (incl. Cash-Settled SBC)", False, None, None),
        23: ("Other Current & Income Tax Liabilities", False, None, None),
        24: ("Total Current Liabilities", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        26: ("Non-Current Financial Liabilities (LT Debt & Leases)", False, None, None),
        27: ("Deferred Tax Liabilities (DTL)", False, None, None),
        28: ("Other Non-Current Liabilities (Pensions)", False, None, None),
        29: ("Total Non-Current Liabilities", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        30: ("TOTAL LIABILITIES", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        32: ("Share Capital", False, None, None),
        33: ("Treasury Stock", False, None, None),
        34: ("Additional Paid-In Capital (APIC)", False, None, None),
        35: ("Retained Earnings", False, None, None),
        36: ("Other Equity Components & Surplus Reserve", False, None, None),
        37: ("Non-Controlling Interests (NCI)", False, None, None),
        38: ("TOTAL SHAREHOLDERS' EQUITY", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        39: ("TOTAL LIABILITIES AND EQUITY", True, FILL_TOTAL, BORDER_TOTAL),
        40: ("Balance Sheet Check (Total Assets - Total L&E = 0.00)", True, FILL_TOTAL, BORDER_TOTAL),
        42: ("Total Gross Debt (ST + LT Financial Liabilities)", True, None, None),
        43: ("Total Cash & Marketable Securities (Cash + ST/LT Sec)", True, None, None),
        44: ("Net Cash / (Net Debt)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        45: ("Operating Net Working Capital (AR + Inv - AP)", False, None, None),
        46: ("  Operating NWC (% of Revenue)", False, None, None),
    }
    for r, (lbl, bld, fl, bd) in BS_ROW_LABELS.items():
        set_cell(ws_bs, r, 2, lbl, kind="label", bold=bld, fill=fl, border=bd)

    for col in ALL_COLS:
        col_l = get_column_letter(col)
        if col in HIST_COLS:
            bk = BS_HIST_KEYS[col - 3]
            b = HIST_BS[bk]
            cmt = f"Source: Elmos Audited IFRS Statement of Financial Position ({bk})."
            set_cell(ws_bs, 6, col, b["cash"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 7, col, b["st_sec"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 8, col, b["ar"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 9, col, b["inv"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 10, col, b["other_ca"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 13, col, b["intang"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 14, col, b["lt_sec"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 15, col, b["ppe"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 16, col, b["other_nca"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 20, col, b["st_debt"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 21, col, b["ap"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 22, col, b["prov"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 23, col, b["other_cl"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 26, col, b["lt_debt"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 27, col, b["dtl"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 28, col, b["other_ncl"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 32, col, b["share_cap"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 33, col, b["treasury"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 34, col, b["apic"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 35, col, b["re"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 36, col, b["other_eq"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_bs, 37, col, b["nci"], FMT_EUR, kind="input", comment=cmt)
        else:
            # Projected FY2026E–FY2030E: Roll forward cleanly from FY2025A (col G) -> I -> J -> K -> L -> M!
            sc_l = get_column_letter(col - 6)
            prev_l = "G" if col == 9 else get_column_letter(col - 1)
            # Row 6: Cash ties 1:1 to Cash Flow Statement Ending Cash (row 29)
            set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{col_l}29", FMT_EUR, kind="link")
            # Row 7: Current Marketable Securities held flat at prior year-end
            set_cell(ws_bs, 7, col, f"={prev_l}7", FMT_EUR, kind="formula")
            # Row 8: AR = Revenue * DSO / 365
            set_cell(ws_bs, 8, col, f"='Income Statement'!{col_l}5*Scenarios!{sc_l}23/365", FMT_EUR, kind="formula")
            # Row 9: Inventory = COGS * DIO / 365
            set_cell(ws_bs, 9, col, f"='Income Statement'!{col_l}7*Scenarios!{sc_l}24/365", FMT_EUR, kind="formula")
            # Row 10: Other Current Assets scales modestly with revenue (6.5% of sales)
            set_cell(ws_bs, 10, col, f"='Income Statement'!{col_l}5*0.065", FMT_EUR, kind="formula")
            # Row 13: Intangibles = Prior + CapEx_Intangibles(-CF row 17) - Amortization(IS row 28)
            set_cell(ws_bs, 13, col, f"={prev_l}13-'Cash Flow Statement'!{col_l}17-'Income Statement'!{col_l}28", FMT_EUR, kind="formula")
            # Row 14: Non-Current Marketable Securities held flat at FY25A (or Q3 26A; rolling from FY25A keeps CF clean!)
            set_cell(ws_bs, 14, col, f"={prev_l}14", FMT_EUR, kind="formula")
            # Row 15: PP&E = Prior + CapEx_PPE(-CF row 18) - Depreciation(IS row 27)
            set_cell(ws_bs, 15, col, f"={prev_l}15-'Cash Flow Statement'!{col_l}18-'Income Statement'!{col_l}27", FMT_EUR, kind="formula")
            # Row 16: Other Non-Current Assets held constant
            set_cell(ws_bs, 16, col, f"={prev_l}16", FMT_EUR, kind="formula")
            # Row 20: ST Debt held at next year's scheduled repayment (~€10M) capped at remaining debt
            set_cell(ws_bs, 20, col, f"=MIN({prev_l}20+{prev_l}26+'Cash Flow Statement'!{col_l}22, 10)", FMT_EUR, kind="formula")
            # Row 21: AP = COGS * DPO / 365
            set_cell(ws_bs, 21, col, f"='Income Statement'!{col_l}7*Scenarios!{sc_l}25/365", FMT_EUR, kind="formula")
            # Row 22: Current Provisions scales modestly at 5.0% of revenue (cash-settled SBC paid out annually)
            set_cell(ws_bs, 22, col, f"='Income Statement'!{col_l}5*0.050", FMT_EUR, kind="formula")
            # Row 23: Other Current Liabilities scales at 1.2% of revenue
            set_cell(ws_bs, 23, col, f"='Income Statement'!{col_l}5*0.012", FMT_EUR, kind="formula")
            # Row 26: LT Debt = Prior Total Debt + Net Debt Change(CF row 22) - Ending ST Debt
            set_cell(ws_bs, 26, col, f"=MAX(0, {prev_l}20+{prev_l}26+'Cash Flow Statement'!{col_l}22-{col_l}20)", FMT_EUR, kind="formula")
            # Row 27: DTL held flat (zero unmodeled deferred tax plug)
            set_cell(ws_bs, 27, col, f"={prev_l}27", FMT_EUR, kind="formula")
            # Row 28: Other NCL held flat
            set_cell(ws_bs, 28, col, f"={prev_l}28", FMT_EUR, kind="formula")
            # Equity Roll-Forward (100% Exact Ties to IS & CF!)
            # Row 32: Share Capital (flat at 17.700 rolling from FY25A or cancel 0.540 in FY26E with equal offset in APIC/Treasury — keep clean!)
            set_cell(ws_bs, 32, col, f"={prev_l}32", FMT_EUR, kind="formula")
            # Row 33: Treasury Stock = Prior + Share Repurchases (CF row 24 is negative!)
            set_cell(ws_bs, 33, col, f"={prev_l}33+'Cash Flow Statement'!{col_l}24", FMT_EUR, kind="formula")
            # Row 34: APIC (flat; SBC is cash-settled post May 2026 so 0 APIC credit!)
            set_cell(ws_bs, 34, col, f"={prev_l}34", FMT_EUR, kind="formula")
            # Row 35: Retained Earnings = Prior RE + Net Income Parent (IS row 23) + Dividends (CF row 23 is negative!)
            set_cell(ws_bs, 35, col, f"={prev_l}35+'Income Statement'!{col_l}23+'Cash Flow Statement'!{col_l}23", FMT_EUR, kind="formula")
            # Row 36: Other Equity held flat
            set_cell(ws_bs, 36, col, f"={prev_l}36", FMT_EUR, kind="formula")
            # Row 37: NCI = Prior + IS NCI (0)
            set_cell(ws_bs, 37, col, f"={prev_l}37+'Income Statement'!{col_l}22", FMT_EUR, kind="formula")

        # Subtotals, Totals & Memos (ALL columns)
        set_cell(ws_bs, 11, col, f"=SUM({col_l}6:{col_l}10)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 17, col, f"=SUM({col_l}13:{col_l}16)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 18, col, f"={col_l}11+{col_l}17", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 24, col, f"=SUM({col_l}20:{col_l}23)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 29, col, f"=SUM({col_l}26:{col_l}28)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 30, col, f"={col_l}24+{col_l}29", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 38, col, f"=SUM({col_l}32:{col_l}37)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 39, col, f"={col_l}30+{col_l}38", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_bs, 40, col, f"=ROUND({col_l}18-{col_l}39,4)", FMT_EUR2, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

        set_cell(ws_bs, 42, col, f"={col_l}20+{col_l}26", FMT_EUR, kind="formula", bold=True)
        set_cell(ws_bs, 43, col, f"={col_l}6+{col_l}7+{col_l}14", FMT_EUR, kind="formula", bold=True)
        set_cell(ws_bs, 44, col, f"={col_l}43-{col_l}42", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 45, col, f"={col_l}8+{col_l}9-{col_l}21", FMT_EUR, kind="formula")
        set_cell(ws_bs, 46, col, f"={col_l}45/'Income Statement'!{col_l}5", FMT_PCT, kind="formula")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS & BS!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 13,
        "ELMOS SEMICONDUCTOR SE (ELG.DE / ELGG) — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS)",
        "EUR Millions | Audited IFRS Historicals (FY2021A–FY2025A, LTM 9M26A) + Forecast FY2026E–FY2030E | Fabless FCF Inflection"
    )
    style_col_hdr(ws_cf, 4, ["Cash Flow Statement (EUR M)"] + HIST_KEYS + PROJ_YEARS)

    # Exact CF Row Map:
    # 5: OPERATING ACTIVITIES header
    # 6: Consolidated Net Income (IS row 21)
    # 7: Depreciation & Amortization (IS row 29)
    # 8: Stock-Based Compensation (Historical equity-settled add-back; 0 in FY26E+ cash-settled!)
    # 9: Other Non-Cash & Tax Timing Adjustments
    # 10: Change in Trade Receivables (-ΔAR)
    # 11: Change in Inventories (-ΔInv)
    # 12: Change in Trade Payables (+ΔAP)
    # 13: Change in Other Working Capital (Other CA, Provisions, Other CL)
    # 14: Total Change in Net Working Capital (Memo)
    # 15: Cash Flow from Operating Activities (CFO)
    # 16: INVESTING ACTIVITIES header
    # 17: Capital Expenditures — Intangibles / Capitalized R&D (negative)
    # 18: Capital Expenditures — PP&E (negative)
    # 19: Proceeds from Dortmund Wafer Fab Sale (Littelfuse)
    # 20: Other Investing Activities (Securities / Disposals)
    # 21: Cash Flow from Investing Activities (CFI)
    # 22: Net Debt Issuance / (Scheduled Debt & Lease Repayments)  <- put FINANCING header at 22? Let's keep clean!
    # Let's check BS references to CF rows BEFORE finalizing CF rows:
    # Earlier BS referenced:
    #   CF row 17 = CapEx Intangibles
    #   CF row 18 = CapEx PP&E
    #   CF row 22 = Net Debt Change
    #   CF row 23 = Dividends Paid
    #   CF row 24 = Share Repurchases
    #   CF row 29 = Ending Cash
    # Let's make CF match those EXACT row numbers!
    # 16: INVESTING ACTIVITIES header -> 17 CapEx Int, 18 CapEx PPE, 19 Fab Sale, 20 Other CFI, 21 CFI Total!
    # 22: Net Debt & Lease Issuance / (Repayment)
    # 23: Dividends Paid
    # 24: Share Repurchases
    # 25: Other Financing (incl. FY25 DMOS NCI Buyout)
    # 26: Cash Flow from Financing Activities (CFF)
    # 27: FX Effect on Cash & Equivalents
    # 28: Net Change in Cash & Equivalents
    # 29: Ending Cash & Cash Equivalents (ties 0.00 to BS row 6!)
    # 30: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 32: FREE CASH FLOW MEMO header
    # 33: Total Capital Expenditures (PP&E + Capitalized R&D, positive magnitude)
    # 34:   Total CapEx (% of Revenue) — <10% Post-Fabless!
    # 35: Levered Free Cash Flow (CFO - Total CapEx)
    # 36:   Levered FCF Margin (%)
    # 37:   FCF Conversion (FCF / Net Income)

    style_sec_hdr(ws_cf, 5, 13, "OPERATING ACTIVITIES")
    style_sec_hdr(ws_cf, 16, 13, "INVESTING & FINANCING ACTIVITIES")
    style_sec_hdr(ws_cf, 32, 13, "FREE CASH FLOW & FABLESS CAPITAL INTENSITY METRICS")

    CF_LABELS = {
        6: ("Consolidated Net Income", False, None, None),
        7: ("Depreciation & Amortization (D&A)", False, None, None),
        8: ("Non-Cash Stock-Based Comp (Equity-Settled Pre-2026)", False, None, None),
        9: ("Other Non-Cash / Tax Catch-Up Adjustments", False, None, None),
        10: ("Change in Trade Receivables (-ΔAR)", False, None, None),
        11: ("Change in Inventories (-ΔInv)", False, None, None),
        12: ("Change in Trade Payables (+ΔAP)", False, None, None),
        13: ("Change in Other Working Capital & Provisions", False, None, None),
        14: ("  Memo: Total Working Capital Cash Impact", False, FILL_INPUT, None),
        15: ("Cash Flow from Operating Activities (CFO)", True, FILL_TOTAL, BORDER_TOTAL),
        17: ("Capital Expenditures — Intangibles (Capitalized R&D)", False, None, None),
        18: ("Capital Expenditures — Property, Plant & Equipment", False, None, None),
        19: ("Proceeds from Dortmund Wafer Fab Sale (Littelfuse)", False, None, None),
        20: ("Other Investing Activities (Securities / Disposals)", False, None, None),
        21: ("Cash Flow from Investing Activities (CFI)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        22: ("Net Debt & Lease Issuance / (Repayment)", False, None, None),
        23: ("Dividends Paid", False, None, None),
        24: ("Share Repurchases (Treasury Stock)", False, None, None),
        25: ("Other Financing Activities (incl. FY25 NCI Buyout)", False, None, None),
        26: ("Cash Flow from Financing Activities (CFF)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        27: ("FX Effects on Cash & Cash Equivalents", False, None, None),
        28: ("Net Change in Cash & Cash Equivalents", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        29: ("Ending Cash & Cash Equivalents", True, FILL_TOTAL, BORDER_TOTAL),
        30: ("Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", True, FILL_SUBHDR, None),
        33: ("Total Capital Expenditures (PP&E + Capitalized R&D)", True, None, None),
        34: ("  Total CapEx Intensity (% of Revenue)", False, None, None),
        35: ("Levered Free Cash Flow (CFO - Total CapEx)", True, FILL_TOTAL, BORDER_TOTAL),
        36: ("  Levered FCF Margin (% of Revenue)", False, None, None),
        37: ("  FCF Conversion (FCF / Net Income Parent)", False, None, None),
    }
    for r, (lbl, bld, fl, bd) in CF_LABELS.items():
        set_cell(ws_cf, r, 2, lbl, kind="label", bold=bld, fill=fl, border=bd)

    for col in ALL_COLS:
        col_l = get_column_letter(col)
        if col in HIST_COLS:
            hk = HIST_KEYS[col - 3]
            c = HIST_CF[hk]
            cmt = f"Source: Elmos Audited IFRS Cash Flow Statement ({hk})."
            set_cell(ws_cf, 6, col, c["ni"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 7, col, c["da"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 8, col, c["sbc"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 9, col, c["other_noncash"], FMT_EUR, kind="input", comment=cmt + (" FY24 reflects -€123.0M tax catch-up & -€43.5M fab sale gain reclassification." if hk == "FY2024A" else ""))
            set_cell(ws_cf, 10, col, c["d_ar"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 11, col, c["d_inv"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 12, col, c["d_ap"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 13, col, c["d_other_wc"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 14, col, f"=SUM({col_l}10:{col_l}13)", FMT_EUR, kind="formula", fill=FILL_INPUT)
            set_cell(ws_cf, 15, col, f"=SUM({col_l}6:{col_l}13)", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

            set_cell(ws_cf, 17, col, c["capex_int"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 18, col, c["capex_ppe"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 19, col, c["fab_proc"], FMT_EUR, kind="input", comment="Littelfuse Dortmund wafer fab sale proceeds (€37.2M FY23 + €55.4M FY24).")
            set_cell(ws_cf, 20, col, c["other_cfi"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 21, col, f"=SUM({col_l}17:{col_l}20)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

            set_cell(ws_cf, 22, col, c["debt_net"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 23, col, c["div"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 24, col, c["buyback"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 25, col, c["other_cff"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 26, col, f"=SUM({col_l}22:{col_l}25)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

            set_cell(ws_cf, 27, col, c["fx_cash"], FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_cf, 28, col, f"={col_l}15+{col_l}21+{col_l}26+{col_l}27", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
            set_cell(ws_cf, 29, col, c["end_cash"], FMT_EUR, kind="input", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, comment=cmt + (" Continuing BS cash (€88.175M total CF cash less €2.546M AHFS cash, AR2023 Note 5)." if hk == "FY2023A" else ""))
            set_cell(ws_cf, 30, col, f"=ROUND({col_l}29-'Balance Sheet'!{col_l}6,4)", FMT_EUR2, kind="formula", bold=True, fill=FILL_SUBHDR)
        else:
            # Projected FY2026E–FY2030E: 100% live formulas tied to IS, BS & Scenarios!
            sc_l = get_column_letter(col - 6)
            prev_l = "G" if col == 9 else get_column_letter(col - 1)
            set_cell(ws_cf, 6, col, f"='Income Statement'!{col_l}21", FMT_EUR, kind="link")
            set_cell(ws_cf, 7, col, f"='Income Statement'!{col_l}29", FMT_EUR, kind="link")
            # SBC is cash-settled from May 2026 onward -> 0 non-cash equity add-back!
            set_cell(ws_cf, 8, col, 0.0, FMT_EUR, kind="input", comment="Cash-settled SBC post-May 2026 (Q3 2026 p.3): zero non-cash equity add-back.")
            set_cell(ws_cf, 9, col, 0.0, FMT_EUR, kind="input", comment="Zero unmodeled non-cash adjustments [ASSUMPTION].")
            # Working Capital Changes tied 1:1 to Balance Sheet!
            set_cell(ws_cf, 10, col, f"='Balance Sheet'!{prev_l}8-'Balance Sheet'!{col_l}8", FMT_EUR, kind="link")
            set_cell(ws_cf, 11, col, f"='Balance Sheet'!{prev_l}9-'Balance Sheet'!{col_l}9", FMT_EUR, kind="link")
            set_cell(ws_cf, 12, col, f"='Balance Sheet'!{col_l}21-'Balance Sheet'!{prev_l}21", FMT_EUR, kind="link")
            set_cell(ws_cf, 13, col, f"=('Balance Sheet'!{prev_l}10-'Balance Sheet'!{col_l}10)+('Balance Sheet'!{col_l}22-'Balance Sheet'!{prev_l}22)+('Balance Sheet'!{col_l}23-'Balance Sheet'!{prev_l}23)", FMT_EUR, kind="link")
            set_cell(ws_cf, 14, col, f"=SUM({col_l}10:{col_l}13)", FMT_EUR, kind="formula", fill=FILL_INPUT)
            set_cell(ws_cf, 15, col, f"=SUM({col_l}6:{col_l}13)", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

            set_cell(ws_cf, 17, col, f"=-'Income Statement'!{col_l}5*Scenarios!{sc_l}22", FMT_EUR, kind="formula")
            set_cell(ws_cf, 18, col, f"=-'Income Statement'!{col_l}5*Scenarios!{sc_l}21", FMT_EUR, kind="formula")
            set_cell(ws_cf, 19, col, 0.0, FMT_EUR, kind="input", comment="Fab sale completed Dec 31, 2024.")
            set_cell(ws_cf, 20, col, 0.0, FMT_EUR, kind="input", comment="No modeled M&A or securities trading [ASSUMPTION].")
            set_cell(ws_cf, 21, col, f"=SUM({col_l}17:{col_l}20)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

            # Debt repayment capped at beginning total debt so debt never goes negative!
            set_cell(ws_cf, 22, col, f"=-MIN(Scenarios!{sc_l}107, 'Balance Sheet'!{prev_l}20+'Balance Sheet'!{prev_l}26)", FMT_EUR, kind="formula")
            # Dividends Paid = -Prior Year Net Income Parent * Payout Ratio
            set_cell(ws_cf, 23, col, f"=-MAX(0,'Income Statement'!{prev_l}23)*Scenarios!{sc_l}105", FMT_EUR, kind="formula")
            # Share Repurchases
            set_cell(ws_cf, 24, col, f"=-Scenarios!{sc_l}106", FMT_EUR, kind="formula")
            set_cell(ws_cf, 25, col, 0.0, FMT_EUR, kind="input", comment="Zero other financing [ASSUMPTION].")
            set_cell(ws_cf, 26, col, f"=SUM({col_l}22:{col_l}25)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

            set_cell(ws_cf, 27, col, 0.0, FMT_EUR, kind="input", comment="Neutral FX on cash [ASSUMPTION].")
            set_cell(ws_cf, 28, col, f"={col_l}15+{col_l}21+{col_l}26+{col_l}27", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
            set_cell(ws_cf, 29, col, f"='Balance Sheet'!{prev_l}6+{col_l}28", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
            set_cell(ws_cf, 30, col, f"=ROUND({col_l}29-'Balance Sheet'!{col_l}6,4)", FMT_EUR2, kind="formula", bold=True, fill=FILL_SUBHDR)

        # FCF Memos (ALL columns)
        set_cell(ws_cf, 33, col, f"=-({col_l}17+{col_l}18)", FMT_EUR, kind="formula", bold=True)
        set_cell(ws_cf, 34, col, f"={col_l}33/'Income Statement'!{col_l}5", FMT_PCT, kind="formula")
        set_cell(ws_cf, 35, col, f"={col_l}15-{col_l}33", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_cf, 36, col, f"={col_l}35/'Income Statement'!{col_l}5", FMT_PCT, kind="formula")
        set_cell(ws_cf, 37, col, f"=IF('Income Statement'!{col_l}23>0,{col_l}35/'Income Statement'!{col_l}23,0)", FMT_PCT, kind="formula")

    # Populate Scenarios Summary Table (Rows 114..121) linking live to IS & CF
    SCEN_OUT_ROWS = [
        (114, "Total Revenue (€M)", "'Income Statement'!{c}5", FMT_EUR, True),
        (115, "Gross Margin (%)", "'Income Statement'!{c}9", FMT_PCT, False),
        (116, "IFRS EBIT (€M, SBC Expensed)", "'Income Statement'!{c}14", FMT_EUR, True),
        (117, "IFRS EBIT Margin (%)", "'Income Statement'!{c}15", FMT_PCT, False),
        (118, "IFRS EBITDA (€M)", "'Income Statement'!{c}30", FMT_EUR, True),
        (119, "Net Income Parent (€M)", "'Income Statement'!{c}23", FMT_EUR, False),
        (120, "Diluted EPS (€)", "'Income Statement'!{c}34", FMT_PX, True),
        (121, "Levered Free Cash Flow (€M)", "'Cash Flow Statement'!{c}35", FMT_EUR, True),
        (122, "Total CapEx Intensity (% Rev)", "'Cash Flow Statement'!{c}34", FMT_PCT, False),
    ]
    MAP_SCEN_COLS = [(3, "G"), (4, "I"), (5, "J"), (6, "K"), (7, "L"), (8, "M")]
    for r, lbl, expr, fmt, bld in SCEN_OUT_ROWS:
        set_cell(ws_scen, r, 2, lbl, kind="label", bold=bld)
        for sc_col, st_l in MAP_SCEN_COLS:
            set_cell(ws_scen, r, sc_col, "=" + expr.format(c=st_l), fmt, kind="link", bold=bld)

    # =========================================================================
    # TAB 6: WACC (EUR Gross-Capitalization WACC — Zero Negative Debt Weight!)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 6,
        "ELMOS SEMICONDUCTOR SE (ELG.DE / ELGG) — WEIGHTED AVERAGE COST OF CAPITAL (EUR)",
        "Gross-Capitalization Weights (E + D + P) | German 10Y Bund Rf + Blume-Adjusted DAX Beta + EUR ERP | As of 2026-11-27"
    )
    style_sec_hdr(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM — EUR DENOMINATED)")
    style_col_hdr(ws_wacc, 5, ["Component", "Value", "Units", "Source / Methodology"])

    set_cell(ws_wacc, 6, 2, "Risk-Free Rate (German 10Y Bund Yield)", kind="label")
    set_cell(ws_wacc, 6, 3, 0.0326, FMT_PCT2, kind="input", comment="German 10Y Bund yield as of 2026-11-27 (elgg_audited_filings_summary.json).")
    set_cell(ws_wacc, 6, 4, "%", kind="label")
    set_cell(ws_wacc, 6, 5, "German 10Y Bund Yield, 2026-11-27", kind="label").font = FONT_ITALIC
    define_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    set_cell(ws_wacc, 7, 2, "Raw 5Y Monthly Equity Beta (vs. DAX)", kind="label")
    set_cell(ws_wacc, 7, 3, 1.7398, "0.000", kind="input", comment="5Y monthly regression of ELG.DE vs. ^GDAXI through 2026-11-27 (yfinance 5Y raw beta = 1.829).")
    set_cell(ws_wacc, 7, 4, "x", kind="label")
    set_cell(ws_wacc, 7, 5, "5Y monthly regression vs. ^GDAXI (2021–2026)", kind="label").font = FONT_ITALIC

    set_cell(ws_wacc, 8, 2, "Blume-Adjusted Beta (2/3 Raw + 1/3 Market)", kind="label")
    set_cell(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1.0", "0.000", kind="formula", bold=True)
    set_cell(ws_wacc, 8, 4, "x", kind="label")
    set_cell(ws_wacc, 8, 5, "Institutional mean-reversion adjustment", kind="label").font = FONT_ITALIC

    set_cell(ws_wacc, 9, 2, "EUR Equity Risk Premium (ERP)", kind="label")
    set_cell(ws_wacc, 9, 3, 0.0550, FMT_PCT2, kind="input", comment="Developed Europe / Germany equity risk premium [ASSUMPTION].")
    set_cell(ws_wacc, 9, 4, "%", kind="label")
    set_cell(ws_wacc, 9, 5, "Developed Europe ERP [ASSUMPTION]", kind="label").font = FONT_ITALIC

    set_cell(ws_wacc, 10, 2, "Cost of Equity (Ke)", kind="label", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_wacc, 10, 3, "=C6+C8*C9", FMT_PCT2, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 10, 4, "%", kind="label", fill=FILL_SUBHDR)
    set_cell(ws_wacc, 10, 5, "Formula: Rf + Blume Beta × ERP", kind="label", fill=FILL_SUBHDR).font = FONT_ITALIC

    style_sec_hdr(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 13, 2, "Pre-Tax Cost of Debt (Kd)", kind="label")
    set_cell(ws_wacc, 13, 3, 0.0380, FMT_PCT2, kind="input", comment="Weighted avg Schuldschein (2017/21/23) + KfW + forward EUR refi spread [ASSUMPTION].")
    set_cell(ws_wacc, 13, 4, "%", kind="label")
    set_cell(ws_wacc, 13, 5, "EUR Schuldschein / KfW blended forward Kd [ASSUMPTION]", kind="label").font = FONT_ITALIC

    set_cell(ws_wacc, 14, 2, "Long-Term Marginal Tax Rate", kind="label")
    set_cell(ws_wacc, 14, 3, 0.2100, FMT_PCT2, kind="input", comment="Elmos CMD 2026 Slide 96 structural effective tax rate target (~21%).")
    set_cell(ws_wacc, 14, 4, "%", kind="label")
    set_cell(ws_wacc, 14, 5, "CMD 2026 structural ETR target (Singapore hub)", kind="label").font = FONT_ITALIC

    set_cell(ws_wacc, 15, 2, "After-Tax Cost of Debt", kind="label", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", FMT_PCT2, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "%", kind="label", fill=FILL_SUBHDR)
    set_cell(ws_wacc, 15, 5, "Formula: Kd × (1 - Tax Rate)", kind="label", fill=FILL_SUBHDR).font = FONT_ITALIC

    set_cell(ws_wacc, 16, 2, "Cost of Preferred Stock (Kp)", kind="label")
    set_cell(ws_wacc, 16, 3, 0.0000, FMT_PCT2, kind="input", comment="No preferred stock outstanding.")
    set_cell(ws_wacc, 16, 4, "%", kind="label")
    set_cell(ws_wacc, 16, 5, "Zero preferred stock", kind="label").font = FONT_ITALIC

    style_sec_hdr(ws_wacc, 18, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P — NEVER NET DEBT)")
    set_cell(ws_wacc, 19, 2, "Market Value of Equity (E)", kind="label")
    set_cell(ws_wacc, 19, 3, "='Valuation Summary'!C8", FMT_EUR, kind="link")
    set_cell(ws_wacc, 19, 4, "€M", kind="label")
    set_cell(ws_wacc, 19, 5, "Spot €108.20 × 17.156M diluted shares (2026-11-27)", kind="label").font = FONT_ITALIC

    set_cell(ws_wacc, 20, 2, "Total Gross Debt (D — Q3 2026A Financial Liabilities)", kind="label")
    set_cell(ws_wacc, 20, 3, "='Balance Sheet'!H42", FMT_EUR, kind="link")
    set_cell(ws_wacc, 20, 4, "€M", kind="label")
    set_cell(ws_wacc, 20, 5, "ST €26.81M + LT €71.95M (09/30/2026 IFRS)", kind="label").font = FONT_ITALIC

    set_cell(ws_wacc, 21, 2, "Preferred Stock (P)", kind="label")
    set_cell(ws_wacc, 21, 3, "='Valuation Summary'!C11", FMT_EUR, kind="link")
    set_cell(ws_wacc, 21, 4, "€M", kind="label")
    set_cell(ws_wacc, 21, 5, "Zero preferred stock", kind="label").font = FONT_ITALIC

    set_cell(ws_wacc, 22, 2, "Total Gross Capitalization (E + D + P)", kind="label", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 4, "€M", kind="label", fill=FILL_SUBHDR)

    set_cell(ws_wacc, 24, 2, "Equity Weight (E / Total Cap)", kind="label")
    set_cell(ws_wacc, 24, 3, "=C19/C22", FMT_PCT2, kind="formula")
    set_cell(ws_wacc, 25, 2, "Debt Weight (D / Total Cap)", kind="label")
    set_cell(ws_wacc, 25, 3, "=C20/C22", FMT_PCT2, kind="formula")
    set_cell(ws_wacc, 26, 2, "Preferred Weight (P / Total Cap)", kind="label")
    set_cell(ws_wacc, 26, 3, "=C21/C22", FMT_PCT2, kind="formula")
    set_cell(ws_wacc, 27, 2, "Total Capital Weights Check (= 100.00%)", kind="label", bold=True)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", FMT_PCT2, kind="formula", bold=True, border=BORDER_SUBTOTAL)

    style_sec_hdr(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    set_cell(ws_wacc, 30, 2, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C24*C10+C25*C15+C26*C16", FMT_PCT2, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single workbook WACC output (Defined Name: DCF_WACC)", kind="label", fill=FILL_TOTAL, border=BORDER_TOTAL).font = FONT_ITALIC
    define_name(wb, "DCF_WACC", "WACC", "$C$30")

    # =========================================================================
    # TAB 7: DCF (Linked Live to 3-Statement Tabs & Scenarios!Case + 2x 5x5 Sensitivity Tables)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 9,
        "ELMOS SEMICONDUCTOR SE (ELG.DE / ELGG) — DISCOUNTED CASH FLOW VALUATION (EUR)",
        "Mid-Year Explicit UFCF (t-0.5) & Mid-Year Perpetuity TV (N-0.5) | End-of-Year Exit Multiple TV (N) | SBC Strictly Expensed"
    )
    # Control & Key Parameter Block (Rows 4..13)
    set_cell(ws_dcf, 4, 2, "Active Scenario (Linked to Scenarios!Case)", kind="label", bold=True, fill=FILL_TOTAL)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", FMT_INT, kind="link", bold=True, fill=FILL_TOTAL)
    set_cell(ws_dcf, 4, 4, "=Scenarios!D4", kind="link", bold=True, fill=FILL_TOTAL, align="left")

    set_cell(ws_dcf, 6, 2, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True)
    set_cell(ws_dcf, 6, 3, "=WACC!C30", FMT_PCT2, kind="link", bold=True, fill=FILL_SUBHDR)

    # Terminal growth rates for Bear / Base / Bull (explicitly bound for validate_dcf.py!)
    set_cell(ws_dcf, 7, 2, "Terminal Growth Rate — Bear Case (%)", kind="label")
    set_cell(ws_dcf, 7, 3, 0.0200, FMT_PCT2, kind="input", comment="Eurozone long-term inflation floor [ASSUMPTION].")
    define_name(wb, "TerminalGrowth_Bear", "DCF", "$C$7")

    set_cell(ws_dcf, 8, 2, "Terminal Growth Rate — Base Case (%)", kind="label")
    set_cell(ws_dcf, 8, 3, 0.0250, FMT_PCT2, kind="input", comment="Long-term nominal Eurozone/global auto silicon GDP growth (<=3.5% & <Rf) [ASSUMPTION].")
    define_name(wb, "TerminalGrowth_Base", "DCF", "$C$8")

    set_cell(ws_dcf, 9, 2, "Terminal Growth Rate — Bull Case (%)", kind="label")
    set_cell(ws_dcf, 9, 3, 0.0300, FMT_PCT2, kind="input", comment="Secular EV/SDV/robotics tail growth (<=3.5%) [ASSUMPTION].")
    define_name(wb, "TerminalGrowth_Bull", "DCF", "$C$9")

    set_cell(ws_dcf, 10, 2, "Active Terminal Growth Rate (g)", kind="label", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_dcf, 10, 3, "=CHOOSE(INT(C4),C7,C8,C9)", FMT_PCT2, kind="formula", bold=True, fill=FILL_SUBHDR)
    define_name(wb, "TerminalGrowth", "DCF", "$C$10")

    set_cell(ws_dcf, 11, 2, "Exit EV/EBITDA Multiple (Bear / Base / Bull)", kind="label")
    set_cell(ws_dcf, 11, 3, "=CHOOSE(INT(C4),E11,F11,G11)", FMT_MULT, kind="formula", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_dcf, 11, 5, 10.0, FMT_MULT, kind="input", comment="Bear exit EV/EBITDA multiple [ASSUMPTION].")
    set_cell(ws_dcf, 11, 6, 12.5, FMT_MULT, kind="input", comment="Base exit EV/EBITDA aligned with MELE.BR (12.6x) & auto peers [ASSUMPTION].")
    set_cell(ws_dcf, 11, 7, 14.5, FMT_MULT, kind="input", comment="Bull exit EV/EBITDA aligned with IFX/NXPI/ON peer group [ASSUMPTION].")
    set_cell(ws_dcf, 10, 5, "Bear", kind="label", align="right").font = FONT_ITALIC
    set_cell(ws_dcf, 10, 6, "Base", kind="label", align="right").font = FONT_ITALIC
    set_cell(ws_dcf, 10, 7, "Bull", kind="label", align="right").font = FONT_ITALIC

    # Section 1: Explicit 5-Year Unlevered Free Cash Flow (Rows 14..31)
    # Columns C(3)=FY2026E, D(4)=FY2027E, E(5)=FY2028E, F(6)=FY2029E, G(7)=FY2030E (mapping to IS/CF cols I..M = col+6)
    style_sec_hdr(ws_dcf, 14, 8, "1. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW PROJECTION (EUR M — SBC STRICTLY EXPENSED)")
    style_col_hdr(ws_dcf, 15, ["Unlevered Free Cash Flow Build (EUR M)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Avg"])

    DCF_UFCF_LABELS = {
        16: ("Total Revenue", False, None, None),
        17: ("IFRS Operating Income (EBIT — SBC Strictly Expensed)", True, None, None),
        18: ("  EBIT Margin (%)", False, None, None),
        19: ("Effective Tax Rate (%)", False, None, None),
        20: ("Less: Cash Taxes on EBIT", False, None, None),
        21: ("Net Operating Profit After Tax (NOPAT)", True, FILL_SUBHDR, BORDER_SUBTOTAL),
        22: ("Plus: Depreciation & Amortization (D&A)", False, None, None),
        23: ("Less: Total Capital Expenditures (PP&E + Cap. R&D)", False, None, None),
        24: ("Plus / (Less): Working Capital Cash Impact", False, None, None),
        25: ("Unlevered Free Cash Flow (UFCF)", True, FILL_TOTAL, BORDER_TOTAL),
        26: ("  UFCF Margin (% of Revenue)", False, None, None),
        27: ("Memo: IFRS EBITDA (EBIT + D&A; Zero SBC Add-Back)", False, None, None),
        28: ("Mid-Year Discount Period (t - 0.5)", False, None, None),
        29: ("Mid-Year Discount Factor (1 / (1 + WACC)^t)", False, None, None),
        30: ("Present Value of Explicit UFCF", True, FILL_SUBHDR, BORDER_SUBTOTAL),
    }
    for r, (lbl, bld, fl, bd) in DCF_UFCF_LABELS.items():
        set_cell(ws_dcf, r, 2, lbl, kind="label", bold=bld, fill=fl, border=bd)

    for j in range(5):
        c = 3 + j
        col_l = get_column_letter(c)
        st_l = get_column_letter(9 + j)  # I..M on IS/CF
        set_cell(ws_dcf, 16, c, f"='Income Statement'!{st_l}5", FMT_EUR, kind="link")
        set_cell(ws_dcf, 17, c, f"='Income Statement'!{st_l}14", FMT_EUR, kind="link", bold=True)
        set_cell(ws_dcf, 18, c, f"={col_l}17/{col_l}16", FMT_PCT, kind="formula")
        set_cell(ws_dcf, 19, c, f"='Income Statement'!{st_l}20", FMT_PCT, kind="link")
        set_cell(ws_dcf, 20, c, f"=-MAX(0,{col_l}17*{col_l}19)", FMT_EUR, kind="formula")
        set_cell(ws_dcf, 21, c, f"={col_l}17+{col_l}20", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, 22, c, f"='Income Statement'!{st_l}29", FMT_EUR, kind="link")
        set_cell(ws_dcf, 23, c, f"=-'Cash Flow Statement'!{st_l}33", FMT_EUR, kind="link")
        set_cell(ws_dcf, 24, c, f"='Cash Flow Statement'!{st_l}14", FMT_EUR, kind="link")
        set_cell(ws_dcf, 25, c, f"={col_l}21+{col_l}22+{col_l}23+{col_l}24", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
        set_cell(ws_dcf, 26, c, f"={col_l}25/{col_l}16", FMT_PCT, kind="formula")
        set_cell(ws_dcf, 27, c, f"='Income Statement'!{st_l}30", FMT_EUR, kind="link")
        set_cell(ws_dcf, 28, c, 0.5 + j, "0.0", kind="input", comment="Mid-year discounting convention (t - 0.5).")
        set_cell(ws_dcf, 29, c, f"=1/(1+$C$6)^{col_l}28", "0.0000", kind="formula")
        set_cell(ws_dcf, 30, c, f"={col_l}25*{col_l}29", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)

    # Col H(8): 5Y Totals
    set_cell(ws_dcf, 16, 8, "=SUM(C16:G16)", FMT_EUR, kind="formula", bold=True)
    set_cell(ws_dcf, 17, 8, "=SUM(C17:G17)", FMT_EUR, kind="formula", bold=True)
    set_cell(ws_dcf, 18, 8, "=H17/H16", FMT_PCT, kind="formula")
    set_cell(ws_dcf, 21, 8, "=SUM(C21:G21)", FMT_EUR, kind="formula", bold=True)
    set_cell(ws_dcf, 25, 8, "=SUM(C25:G25)", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 26, 8, "=H25/H16", FMT_PCT, kind="formula")
    set_cell(ws_dcf, 27, 8, "=SUM(C27:G27)", FMT_EUR, kind="formula")
    set_cell(ws_dcf, 30, 8, "=SUM(C30:G30)", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Section 2: Terminal Value & Equity Bridge — Perpetuity Growth vs Exit Multiple (Rows 33..52)
    style_sec_hdr(ws_dcf, 33, 8, "2. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (EUR M, EXCEPT PER SHARE)")
    style_col_hdr(ws_dcf, 34, ["Valuation Bridge Line Item", "Perpetuity Growth", "Exit Multiple", "Notes / Methodology"])

    BRIDGE_ROWS = [
        (35, "PV of Explicit 5-Year UFCFs (Mid-Year t-0.5)", "=H30", "=H30", FMT_EUR, False, None, "Discounted at WACC mid-year (0.5..4.5)"),
        (36, "Undiscounted Terminal Value", "=G25*(1+$C$10)/($C$6-$C$10)", "=G27*$C$11", FMT_EUR, False, None, "Perpetuity: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5*Mult"),
        (37, "Terminal Value Discount Period (Years)", "=G28", "=G28+0.5", "0.0", False, None, "Perpetuity: Mid-Year (4.5) | Exit Multiple: Strict End-of-Year (5.0)"),
        (38, "PV of Terminal Value", "=C36/(1+$C$6)^C37", "=D36/(1+$C$6)^D37", FMT_EUR, True, FILL_SUBHDR, "Discounted PV of Terminal Value"),
        (39, "Implied Enterprise Value (EV)", "=C35+C38", "=D35+D38", FMT_EUR, True, FILL_TOTAL, "PV of Explicit UFCFs + PV of Terminal Value"),
        (40, "  Terminal Value % of Enterprise Value", "=C38/C39", "=D38/D39", FMT_PCT, False, None, "Diagnostic check (mature benchmark 50%-70%; never tuned)"),
        (41, "  Implied Exit EV / FY2030E EBITDA (x)", "=C36/G27", "=D36/G27", FMT_MULT, False, None, "Cross-check vs. peer median EV/EBITDA"),
        (42, "Less: Total Gross Debt (Q3 2026A IFRS)", "=-'Balance Sheet'!H42", "=-'Balance Sheet'!H42", FMT_EUR, False, None, "ST €26.81M + LT €71.95M financial liabilities"),
        (43, "Less: Preferred Stock", "=-'Valuation Summary'!C11", "=-'Valuation Summary'!C11", FMT_EUR, False, None, "Zero preferred stock"),
        (44, "Less: Non-Controlling Interests (NCI)", "=-'Valuation Summary'!C12", "=-'Valuation Summary'!C12", FMT_EUR, False, None, "Zero NCI post-FY2025 DMOS buyout"),
        (45, "Plus: Cash & Marketable Securities (Q3 2026A)", "='Balance Sheet'!H43", "='Balance Sheet'!H43", FMT_EUR, False, None, "Cash €123.97M + ST Sec €2.49M + LT Sec €15.17M"),
        (46, "Plus: Unconsolidated Equity Investments", 0.0, 0.0, FMT_EUR, False, None, "Immaterial (€0.001M on Q3 2026 BS)"),
        (47, "Implied Equity Value", "=C39+SUM(C42:C46)", "=D39+SUM(D42:D46)", FMT_EUR, True, FILL_TOTAL, "Complete institutional EV-to-Equity bridge"),
        (48, "Diluted Shares Outstanding (M — TSM)", "='Valuation Summary'!C7", "='Valuation Summary'!C7", FMT_SHARES, False, None, "17.156M post-cancellation shares; SBC cash-settled"),
        (49, "Implied Share Price (€)", "=C47/C48", "=D47/D48", FMT_PX, True, FILL_TOTAL, "Intrinsic DCF fair value per share"),
        (50, "Current Share Price (2026-11-27 XETRA Close)", "='Valuation Summary'!C6", "='Valuation Summary'!C6", FMT_PX, False, None, "Spot XETRA ELG.DE close 2026-11-27"),
        (51, "Implied Upside / (Downside) vs. Spot (%)", "=C49/C50-1", "=D49/D50-1", FMT_PCT, True, FILL_SUBHDR, "12M intrinsic return vs. spot"),
    ]
    for r, lbl, f_p, f_e, fmt, bld, fl, note in BRIDGE_ROWS:
        bd = BORDER_TOTAL if r in (39, 47, 49) else (BORDER_SUBTOTAL if r in (38, 51) else None)
        set_cell(ws_dcf, r, 2, lbl, kind="label", bold=bld, fill=fl, border=bd)
        k_p = "input" if isinstance(f_p, (int, float)) else ("link" if isinstance(f_p, str) and ("!" in f_p) else "formula")
        k_e = "input" if isinstance(f_e, (int, float)) else ("link" if isinstance(f_e, str) and ("!" in f_e) else "formula")
        set_cell(ws_dcf, r, 3, f_p, fmt, kind=k_p, bold=bld, fill=fl, border=bd)
        set_cell(ws_dcf, r, 4, f_e, fmt, kind=k_e, bold=bld, fill=fl, border=bd)
        set_cell(ws_dcf, r, 5, note, kind="label").font = FONT_ITALIC

    define_name(wb, "PV_TerminalValue", "DCF", "$C$38")
    define_name(wb, "EnterpriseValue", "DCF", "$C$39")

    # Section 3: LIVE-FORMULA 5x5 SENSITIVITY TABLES (ZERO What-If Data Tables!)
    # Table 3A: WACC x Terminal Growth (Rows 54..61)
    style_sec_hdr(ws_dcf, 54, 8, "3A. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (€): WACC vs. TERMINAL GROWTH RATE (g)")
    set_cell(ws_dcf, 55, 2, "WACC \\ Terminal Growth (g)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_HDR)
    # Columns C..G = g offsets: -1.00%, -0.50%, 0.00%, +0.50%, +1.00%
    G_OFFSETS = [-0.010, -0.005, 0.000, 0.005, 0.010]
    W_OFFSETS = [-0.010, -0.005, 0.000, 0.005, 0.010]
    for j, go in enumerate(G_OFFSETS):
        expr = f"=$C$10+{go}" if go > 0 else (f"=$C$10{go}" if go < 0 else "=$C$10")
        set_cell(ws_dcf, 55, 3 + j, expr, FMT_PCT2, kind="formula", bold=True, fill=FILL_TOTAL if j == 2 else FILL_SUBHDR, border=BORDER_HDR)
    for i, wo in enumerate(W_OFFSETS):
        r = 56 + i
        expr = f"=$C$6+{wo}" if wo > 0 else (f"=$C$6{wo}" if wo < 0 else "=$C$6")
        set_cell(ws_dcf, r, 2, expr, FMT_PCT2, kind="formula", bold=True, fill=FILL_TOTAL if i == 2 else FILL_SUBHDR, align="right")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            is_center = (i == 2 and j == 2)
            # Full live horizon-independent SUMPRODUCT DCF recalculation!
            formula = (
                f'=IF($B{r}<={col_l}$55,"NM",'
                f'(SUMPRODUCT($C$25:$G$25,1/(1+$B{r})^$C$28:$G$28)'
                f'+($G$25*(1+{col_l}$55)/($B{r}-{col_l}$55))/(1+$B{r})^$G$28'
                f'+SUM($C$42:$C$46))/$C$48)'
            )
            set_cell(ws_dcf, r, 3 + j, formula, FMT_PX, kind="formula", bold=is_center,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=BORDER_DATA)

    # Table 3B: WACC x Exit EV/EBITDA Multiple (Rows 63..70)
    style_sec_hdr(ws_dcf, 63, 8, "3B. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (€): WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 64, 2, "WACC \\ Exit EV/EBITDA", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_HDR)
    M_OFFSETS = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(M_OFFSETS):
        expr = f"=$C$11+{mo}" if mo > 0 else (f"=$C$11{mo}" if mo < 0 else "=$C$11")
        set_cell(ws_dcf, 64, 3 + j, expr, FMT_MULT, kind="formula", bold=True, fill=FILL_TOTAL if j == 2 else FILL_SUBHDR, border=BORDER_HDR)
    for i, wo in enumerate(W_OFFSETS):
        r = 65 + i
        expr = f"=$C$6+{wo}" if wo > 0 else (f"=$C$6{wo}" if wo < 0 else "=$C$6")
        set_cell(ws_dcf, r, 2, expr, FMT_PCT2, kind="formula", bold=True, fill=FILL_TOTAL if i == 2 else FILL_SUBHDR, align="right")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            is_center = (i == 2 and j == 2)
            # Strict End-of-Year ($G$28+0.5 = 5.0) discounting for Exit Multiple TV!
            formula = (
                f'=(SUMPRODUCT($C$25:$G$25,1/(1+$B{r})^$C$28:$G$28)'
                f'+($G$27*{col_l}$64)/(1+$B{r})^($G$28+0.5)'
                f'+SUM($D$42:$D$46))/$D$48'
            )
            set_cell(ws_dcf, r, 3 + j, formula, FMT_PX, kind="formula", bold=is_center,
                     fill=FILL_TOTAL if is_center else FILL_WHITE, border=BORDER_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Automotive & Analog Semiconductor Peers)
    # =========================================================================
    style_banner(
        ws_comps, 1, 15,
        "ELMOS SEMICONDUCTOR SE (ELG.DE / ELGG) — COMPARABLE COMPANY ANALYSIS",
        "All Financial Figures Standardized in EUR Millions (USD Converted at Spot EUR/USD = 1.0972) | Market Anchor: 2026-11-27"
    )
    set_cell(ws_comps, 4, 2, "Spot EUR / USD Exchange Rate (2026-11-27)", kind="label", bold=True)
    set_cell(ws_comps, 4, 3, 1.0972, "0.0000", kind="input", bold=True, comment="Source: yfinance EURUSD=X close 2026-11-27 (1.097213).")
    define_name(wb, "Val_FXRate", "Comparable Companies", "$C$4")

    # Part 1: Peer Inputs & Operating Metrics (Rows 6..23)
    style_sec_hdr(ws_comps, 6, 15, "1. OPERATING BENCHMARKS & CAPITAL STRUCTURE (STANDARDIZED IN EUR MILLIONS)")
    style_col_hdr(ws_comps, 7, [
        "Company", "Ticker", "FX", "Share Price (Local)", "Market Cap (€M)", "Gross Debt (€M)",
        "Cash & ST Inv (€M)", "Enterprise Value (€M)", "LTM Revenue (€M)", "Rev Growth YoY",
        "Gross Margin", "EBITDA (€M)", "EBITDA Margin", "NTM P/E (x)"
    ])

    PEER_ORDER = [
        ("Melexis NV", "MELE.BR"),
        ("Infineon Technologies AG", "IFX.DE"),
        ("STMicroelectronics N.V.", "STM"),
        ("NXP Semiconductors N.V.", "NXPI"),
        ("ON Semiconductor Corp.", "ON"),
        ("Allegro MicroSystems, Inc.", "ALGM"),
        ("Microchip Technology Inc.", "MCHP"),
        ("Analog Devices, Inc.", "ADI"),
        ("Texas Instruments Inc.", "TXN"),
        ("Monolithic Power Systems", "MPWR"),
    ]
    # Peer rows: 8..17 (10 peers)
    # Note: First 6 peers (8..13) are Core Automotive Analog/Mixed-Signal Peers!
    for i, (cname, tkr) in enumerate(PEER_ORDER):
        r = 8 + i
        p = peers_raw[tkr]
        ccy = p["currency"]
        fx_div = "/$C$4" if ccy == "USD" else ""
        cmt = f"Source: yfinance live close snapshot 2026-11-27 ({tkr}, {ccy})."
        set_cell(ws_comps, r, 2, cname, kind="label")
        set_cell(ws_comps, r, 3, tkr, kind="label", align="center")
        set_cell(ws_comps, r, 4, ccy, kind="label", align="center")
        set_cell(ws_comps, r, 5, round(p["anchor_close"], 2), FMT_EUR2, kind="input", comment=cmt)
        mc_local = p["marketCap"] / 1e6
        debt_local = p["totalDebt"] / 1e6
        cash_local = p["totalCash"] / 1e6
        rev_local = p["totalRevenue"] / 1e6
        ebitda_local = p["ebitda"] / 1e6
        if ccy == "USD":
            set_cell(ws_comps, r, 6, f"={mc_local:.2f}/$C$4", FMT_EUR, kind="formula", comment=cmt + " Converted to EUR.")
            set_cell(ws_comps, r, 7, f"={debt_local:.2f}/$C$4", FMT_EUR, kind="formula", comment=cmt)
            set_cell(ws_comps, r, 8, f"={cash_local:.2f}/$C$4", FMT_EUR, kind="formula", comment=cmt)
            set_cell(ws_comps, r, 10, f"={rev_local:.2f}/$C$4", FMT_EUR, kind="formula", comment=cmt)
            set_cell(ws_comps, r, 13, f"={ebitda_local:.2f}/$C$4", FMT_EUR, kind="formula", comment=cmt)
        else:
            set_cell(ws_comps, r, 6, round(mc_local, 2), FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_comps, r, 7, round(debt_local, 2), FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_comps, r, 8, round(cash_local, 2), FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_comps, r, 10, round(rev_local, 2), FMT_EUR, kind="input", comment=cmt)
            set_cell(ws_comps, r, 13, round(ebitda_local, 2), FMT_EUR, kind="input", comment=cmt)
        # Enterprise Value = Market Cap + Gross Debt - Cash (apples-to-apples!)
        set_cell(ws_comps, r, 9, f"=F{r}+G{r}-H{r}", FMT_EUR, kind="formula")
        set_cell(ws_comps, r, 11, round(p["revenueGrowth"], 4), FMT_PCT, kind="input", comment=cmt)
        set_cell(ws_comps, r, 12, round(p["grossMargins"], 4), FMT_PCT, kind="input", comment=cmt)
        set_cell(ws_comps, r, 14, f"=IF(J{r}<=0,\"NM\",IFERROR(M{r}/J{r},\"NM\"))", FMT_PCT, kind="formula")
        set_cell(ws_comps, r, 15, round(p["forwardPE"], 2), FMT_MULT, kind="input", comment=cmt + " Consensus forward P/E.")

    # Blank row 18, then Mandatory Statistics Block (Rows 19..23: Max, 75th, Median, 25th, Min) + Row 24 Core Auto Peer Median
    STAT_SPECS = [
        (19, "Maximum (All 10 Peers)", "MAX({c}8:{c}17)"),
        (20, "75th Percentile (All 10 Peers)", "QUARTILE({c}8:{c}17,3)"),
        (21, "Median (All 10 Peers)", "MEDIAN({c}8:{c}17)"),
        (22, "25th Percentile (All 10 Peers)", "QUARTILE({c}8:{c}17,1)"),
        (23, "Minimum (All 10 Peers)", "MIN({c}8:{c}17)"),
        (24, "Core Auto-Focused Peer Median (MELE/IFX/STM/NXPI/ON/ALGM)", "MEDIAN({c}8:{c}13)"),
    ]
    for r, lbl, fn in STAT_SPECS:
        is_med = r in (21, 24)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        set_cell(ws_comps, r, 2, lbl, kind="label", bold=is_med, fill=fl)
        for col, fmt in [(11, FMT_PCT), (12, FMT_PCT), (14, FMT_PCT), (15, FMT_MULT)]:
            cl = get_column_letter(col)
            set_cell(ws_comps, r, col, "=" + fn.format(c=cl), fmt, kind="formula", bold=is_med, fill=fl)

    # Row 25: Target Company (Elmos) linked live to Statements & Valuation Summary
    set_cell(ws_comps, 25, 2, "Elmos Semiconductor SE (Target — Audited LTM 9M26A)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 3, "ELG.DE", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL, align="center")
    set_cell(ws_comps, 25, 4, "EUR", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL, align="center")
    set_cell(ws_comps, 25, 5, "='Valuation Summary'!C6", FMT_PX, kind="link", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 6, "='Valuation Summary'!C8", FMT_EUR, kind="link", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 7, "='Balance Sheet'!H42", FMT_EUR, kind="link", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 8, "='Balance Sheet'!H43", FMT_EUR, kind="link", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 9, "=F25+G25-H25", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 10, "='Income Statement'!H5", FMT_EUR, kind="link", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 11, "=0.164", FMT_PCT, kind="input", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL, comment="9M 2026 YoY revenue growth (+16.4%, Q3 2026 Statement p.2; Q3 YoY +18.4%).")
    set_cell(ws_comps, 25, 12, "='Income Statement'!H9", FMT_PCT, kind="link", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 13, "='Income Statement'!H30", FMT_EUR, kind="link", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 14, "=M25/J25", FMT_PCT, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 25, 15, "=E25/'Income Statement'!J34", FMT_MULT, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)

    # Part 2: Trading Valuation Multiples (Rows 28..45) — Cross-referencing Part 1!
    style_sec_hdr(ws_comps, 28, 10, "2. TRADING VALUATION MULTIPLES (CROSS-REFERENCED TO SECTION 1)")
    style_col_hdr(ws_comps, 29, [
        "Company", "Ticker", "Market Cap (€M)", "Enterprise Value (€M)",
        "LTM EV / Revenue", "LTM EV / EBITDA", "LTM P/E", "NTM P/E", "Rule of 40 (RevG+EBITDAM)"
    ])
    for i, (cname, tkr) in enumerate(PEER_ORDER):
        r_src = 8 + i
        r = 30 + i
        p = peers_raw[tkr]
        set_cell(ws_comps, r, 2, f"=B{r_src}", kind="formula", align="left")
        set_cell(ws_comps, r, 3, f"=C{r_src}", kind="formula", align="center")
        set_cell(ws_comps, r, 4, f"=F{r_src}", FMT_EUR, kind="formula")
        set_cell(ws_comps, r, 5, f"=I{r_src}", FMT_EUR, kind="formula")
        set_cell(ws_comps, r, 6, f'=IF(J{r_src}<=0,"NM",IFERROR(I{r_src}/J{r_src},"NM"))', FMT_MULT, kind="formula")
        set_cell(ws_comps, r, 7, f'=IF(M{r_src}<=0,"NM",IFERROR(I{r_src}/M{r_src},"NM"))', FMT_MULT, kind="formula")
        set_cell(ws_comps, r, 8, round(p["trailingPE"], 1), FMT_MULT, kind="input", comment=f"yfinance trailing P/E 2026-11-27 ({tkr}).")
        set_cell(ws_comps, r, 9, f"=O{r_src}", FMT_MULT, kind="formula")
        set_cell(ws_comps, r, 10, f"=K{r_src}+N{r_src}", FMT_PCT, kind="formula")

    # Blank row 40, then Mandatory Statistics (Rows 41..46)
    VAL_STAT_SPECS = [
        (41, "Maximum (All 10 Peers)", "MAX({c}30:{c}39)"),
        (42, "75th Percentile (All 10 Peers)", "QUARTILE({c}30:{c}39,3)"),
        (43, "Median (All 10 Peers)", "MEDIAN({c}30:{c}39)"),
        (44, "25th Percentile (All 10 Peers)", "QUARTILE({c}30:{c}39,1)"),
        (45, "Minimum (All 10 Peers)", "MIN({c}30:{c}39)"),
        (46, "Core Auto-Focused Peer Median (6 Peers)", "MEDIAN({c}30:{c}35)"),
    ]
    for r, lbl, fn in VAL_STAT_SPECS:
        is_med = r in (43, 46)
        fl = FILL_TOTAL if is_med else FILL_INPUT
        set_cell(ws_comps, r, 2, lbl, kind="label", bold=is_med, fill=fl)
        for col, fmt in [(6, FMT_MULT), (7, FMT_MULT), (8, FMT_MULT), (9, FMT_MULT), (10, FMT_PCT)]:
            cl = get_column_letter(col)
            set_cell(ws_comps, r, col, "=" + fn.format(c=cl), fmt, kind="formula", bold=is_med, fill=fl)

    # Row 47: Elmos Multiples
    set_cell(ws_comps, 47, 2, "Elmos Semiconductor SE (ELG.DE — Audited LTM / FY27E)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 47, 3, "ELG.DE", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL, align="center")
    set_cell(ws_comps, 47, 4, "=F25", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 47, 5, "=I25", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 47, 6, "=I25/J25", FMT_MULT, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 47, 7, "=I25/M25", FMT_MULT, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 47, 8, "=F25/'Income Statement'!H23", FMT_MULT, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 47, 9, "=O25", FMT_MULT, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)
    set_cell(ws_comps, 47, 10, "=K25+N25", FMT_PCT, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_TOTAL)

    # Part 3: Implied Elmos Share Prices from Trading Comps (Rows 49..56)
    style_sec_hdr(ws_comps, 49, 8, "3. IMPLIED ELMOS VALUATION FROM PEER MULTIPLES (EUR / SHARE)")
    style_col_hdr(ws_comps, 50, ["Relative Valuation Basis", "Elmos Metric", "Low Multiple", "Base Multiple", "High Multiple", "Low (€/sh)", "Base (€/sh)"])
    # Add High (€/sh) in col 9
    set_cell(ws_comps, 50, 9, "High (€/sh)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_HDR, align="right")

    # Row 51: EV / NTM (FY2027E) EBITDA — Low=10.5x (disc to Core Auto), Base=12.5x (MELE.BR 12.6x / Core Auto discount), High=14.0x (Core Auto Median 13.6x / IFX)
    # Wait: let's tie Low/Base/High directly to live peer formulas!
    # Core Auto-Focused Peer Median LTM EV/EBITDA (G46 = ~13.65x), All-Peer 25th (G44 = ~13.5x); let's apply a -1.0x NTM forward compression (or direct peer LTM multiples applied to FY2026E EBITDA / NTM P/E applied to FY2027E EPS)!
    # Even cleaner & 100% transparent:
    # Row 51: FY2026E EV/EBITDA using Core Auto Peer LTM EV/EBITDA (Low = MIN(G30:G35)=11.9x [STM], Base = G46 [Core Auto Median ~13.6x] * 0.92 NTM adj -> OR direct 25th/Med/75th of Core Auto Peers applied to FY2026E EBITDA!)
    # Let's check FY2026E EBITDA (~€200M) vs LTM EBITDA (€196M) vs FY2027E EBITDA (~€227M):
    # Applying Core Auto Peer EV/EBITDA (Low = QUARTILE(G30:G35,1) ~12.8x, Base = G46 ~13.6x, High = QUARTILE(G30:G35,3) ~15.4x) to FY2026E EBITDA (~€200M):
    #   EV = €2,560M – €2,720M – €3,080M -> +€42.9M Net Cash -> €151 – €161 – €182/sh!
    # And applying NTM P/E (Low = 25th I44 ~14.0x, Base = Core Auto Median I46 ~14.5x, High = 75th I42 ~18.6x) to FY2027E EPS (~€8.20):
    #   Price = €115 – €119 – €153/sh!
    # Look how realistic and institutionally defensible BOTH are!!
    set_cell(ws_comps, 51, 2, "FY2026E EV / EBITDA (Core Auto Peers 25th / Med / 75th)", kind="label")
    set_cell(ws_comps, 51, 3, "='Income Statement'!I30", FMT_EUR, kind="link")
    set_cell(ws_comps, 51, 4, "=QUARTILE(G30:G35,1)", FMT_MULT, kind="formula")
    set_cell(ws_comps, 51, 5, "=G46", FMT_MULT, kind="formula")
    set_cell(ws_comps, 51, 6, "=QUARTILE(G30:G35,3)", FMT_MULT, kind="formula")
    set_cell(ws_comps, 51, 7, "=(C51*D51+'Balance Sheet'!H44)/'Valuation Summary'!$C$7", FMT_PX, kind="formula")
    set_cell(ws_comps, 51, 8, "=(C51*E51+'Balance Sheet'!H44)/'Valuation Summary'!$C$7", FMT_PX, kind="formula", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_comps, 51, 9, "=(C51*F51+'Balance Sheet'!H44)/'Valuation Summary'!$C$7", FMT_PX, kind="formula")

    set_cell(ws_comps, 52, 2, "FY2027E (NTM) P/E (All Peers 25th / Core Auto Med / 75th)", kind="label")
    set_cell(ws_comps, 52, 3, "='Income Statement'!J34", FMT_PX, kind="link")
    set_cell(ws_comps, 52, 4, "=I44", FMT_MULT, kind="formula")
    set_cell(ws_comps, 52, 5, "=I46", FMT_MULT, kind="formula")
    set_cell(ws_comps, 52, 6, "=I42", FMT_MULT, kind="formula")
    set_cell(ws_comps, 52, 7, "=C52*D52", FMT_PX, kind="formula")
    set_cell(ws_comps, 52, 8, "=C52*E52", FMT_PX, kind="formula", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_comps, 52, 9, "=C52*F52", FMT_PX, kind="formula")

    set_cell(ws_comps, 53, 2, "FY2026E EV / Revenue (Core Auto Peers 25th / Med / 75th)", kind="label")
    set_cell(ws_comps, 53, 3, "='Income Statement'!I5", FMT_EUR, kind="link")
    set_cell(ws_comps, 53, 4, "=QUARTILE(F30:F35,1)", FMT_MULT, kind="formula")
    set_cell(ws_comps, 53, 5, "=F46", FMT_MULT, kind="formula")
    set_cell(ws_comps, 53, 6, "=QUARTILE(F30:F35,3)", FMT_MULT, kind="formula")
    set_cell(ws_comps, 53, 7, "=(C53*D53+'Balance Sheet'!H44)/'Valuation Summary'!$C$7", FMT_PX, kind="formula")
    set_cell(ws_comps, 53, 8, "=(C53*E53+'Balance Sheet'!H44)/'Valuation Summary'!$C$7", FMT_PX, kind="formula", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_comps, 53, 9, "=(C53*F53+'Balance Sheet'!H44)/'Valuation Summary'!$C$7", FMT_PX, kind="formula")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Headline Dashboard + Football Field + Schema-Locked Defined Names)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "ELMOS SEMICONDUCTOR SE (ELG.DE / ELGG) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Market Close Anchor: 2026-11-27 | Currency: EUR (€)"
    )

    style_sec_hdr(ws_val, 4, 8, "1. MARKET DATA & ENTERPRISE VALUE BRIDGE (AS OF 2026-11-27)")
    style_col_hdr(ws_val, 5, ["Metric", "Value", "Units", "Primary Source / Notes"])

    set_cell(ws_val, 6, 2, "Current Share Price (XETRA: ELG.DE Close)", kind="label", bold=True)
    set_cell(ws_val, 6, 3, 108.20, FMT_PX, kind="input", bold=True, comment="Source: yfinance XETRA official close 2026-11-27 (ELG.DE).")
    set_cell(ws_val, 6, 4, "EUR/sh", kind="label")
    set_cell(ws_val, 6, 5, "XETRA Official Close as of 2026-11-27 (52W: €88.20 – €206.00)", kind="label").font = FONT_ITALIC
    define_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")

    set_cell(ws_val, 7, 2, "Diluted Shares Outstanding (TSM)", kind="label")
    set_cell(ws_val, 7, 3, 17.156253, FMT_SHARES, kind="input", comment="Q3 2026 BS: 17,160,000 shares less 3,747 treasury shares; SBC cash-settled.")
    set_cell(ws_val, 7, 4, "Millions", kind="label")
    set_cell(ws_val, 7, 5, "17,160,000 issued less 3,747 treasury (09/30/2026)", kind="label").font = FONT_ITALIC
    define_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$7")

    set_cell(ws_val, 8, 2, "Current Market Capitalization", kind="label", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_val, 8, 3, "=C6*C7", FMT_EUR, kind="formula", bold=True, fill=FILL_SUBHDR)
    set_cell(ws_val, 8, 4, "EUR M", kind="label", fill=FILL_SUBHDR)
    set_cell(ws_val, 8, 5, "Formula: Current Share Price × Diluted Shares", kind="label", fill=FILL_SUBHDR).font = FONT_ITALIC
    define_name(wb, "Val_MarketCap", "Valuation Summary", "$C$8")

    set_cell(ws_val, 9, 2, "Plus: Total Gross Debt (Q3 2026A IFRS)", kind="label")
    set_cell(ws_val, 9, 3, "='Balance Sheet'!H42", FMT_EUR, kind="link")
    set_cell(ws_val, 9, 4, "EUR M", kind="label")
    set_cell(ws_val, 9, 5, "ST €26.81M + LT €71.95M financial liabilities (09/30/2026)", kind="label").font = FONT_ITALIC
    define_name(wb, "Val_GrossDebt", "Valuation Summary", "$C$9")

    set_cell(ws_val, 10, 2, "Less: Cash & Marketable Securities (Q3 2026A)", kind="label")
    set_cell(ws_val, 10, 3, "='Balance Sheet'!H43", FMT_EUR, kind="link")
    set_cell(ws_val, 10, 4, "EUR M", kind="label")
    set_cell(ws_val, 10, 5, "Cash €123.97M + ST Sec €2.49M + LT Sec €15.17M (matches IR Net Cash €42.9M)", kind="label").font = FONT_ITALIC
    define_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$C$10")

    set_cell(ws_val, 11, 2, "Plus: Preferred Stock", kind="label")
    set_cell(ws_val, 11, 3, 0.0, FMT_EUR, kind="input", comment="Zero preferred stock per Q3 2026 IFRS BS.")
    set_cell(ws_val, 11, 4, "EUR M", kind="label")
    define_name(wb, "Val_Preferred", "Valuation Summary", "$C$11")

    set_cell(ws_val, 12, 2, "Plus: Non-Controlling Interests (NCI)", kind="label")
    set_cell(ws_val, 12, 3, "='Balance Sheet'!H37", FMT_EUR, kind="link")
    set_cell(ws_val, 12, 4, "EUR M", kind="label")
    define_name(wb, "Val_NCI", "Valuation Summary", "$C$12")

    set_cell(ws_val, 13, 2, "Current Enterprise Value (EV)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 13, 3, "=C8+C9+C11+C12-C10", FMT_EUR, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 13, 4, "EUR M", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 13, 5, "Net Cash: +€42.87M (Q3 2026 IR Presentation Slide 16)", kind="label", fill=FILL_TOTAL, border=BORDER_TOTAL).font = FONT_ITALIC
    define_name(wb, "Val_CurrentEV", "Valuation Summary", "$C$13")

    set_cell(ws_val, 14, 2, "Market Anchor As-Of Date", kind="label")
    set_cell(ws_val, 14, 3, "2026-11-27", kind="input", align="right", comment="Official XETRA close date anchor.")
    set_cell(ws_val, 14, 4, "ISO Date", kind="label")
    define_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$14")

    # Section 2: Valuation Football Field & Blended 12M Price Target (Rows 16..27)
    style_sec_hdr(ws_val, 16, 8, "2. VALUATION RECONCILIATION & FOOTBALL FIELD (EUR / SHARE)")
    style_col_hdr(ws_val, 17, ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Weight", "Weighted Base (€)", "Basis / Notes"])

    # Row 18: DCF Perpetuity Growth (Low = WACC+50bp/g-50bp = DCF!D59, Base = DCF!C49, High = WACC-50bp/g+50bp = DCF!F57) — 40% weight
    set_cell(ws_val, 18, 2, "DCF — Perpetuity Growth (WACC ±50bps, g ±50bps)", kind="label")
    set_cell(ws_val, 18, 3, "=DCF!D59", FMT_PX, kind="link")
    set_cell(ws_val, 18, 4, "=DCF!C49", FMT_PX, kind="link", bold=True)
    set_cell(ws_val, 18, 5, "=DCF!F57", FMT_PX, kind="link")
    set_cell(ws_val, 18, 6, 0.40, FMT_PCT, kind="input", comment="Primary intrinsic valuation weight (40%) [ASSUMPTION].")
    set_cell(ws_val, 18, 7, "=D18*F18", FMT_PX, kind="formula")
    set_cell(ws_val, 18, 8, "WACC 11.04%, g 2.50% (Mid-Year)", kind="label").font = FONT_ITALIC

    # Row 19: DCF Exit Multiple (Low = WACC+50bp/Mult-1x = DCF!D68, Base = DCF!D49, High = WACC-50bp/Mult+1x = DCF!F66) — 30% weight
    set_cell(ws_val, 19, 2, "DCF — Exit Multiple (WACC ±50bps, Mult ±1.0x)", kind="label")
    set_cell(ws_val, 19, 3, "=DCF!D68", FMT_PX, kind="link")
    set_cell(ws_val, 19, 4, "=DCF!D49", FMT_PX, kind="link", bold=True)
    set_cell(ws_val, 19, 5, "=DCF!F66", FMT_PX, kind="link")
    set_cell(ws_val, 19, 6, 0.30, FMT_PCT, kind="input", comment="Exit-multiple DCF cross-check weight (30%) [ASSUMPTION].")
    set_cell(ws_val, 19, 7, "=D19*F19", FMT_PX, kind="formula")
    set_cell(ws_val, 19, 8, "12.5x FY30E EBITDA (Strict End-of-Year N=5.0)", kind="label").font = FONT_ITALIC

    # Row 20: Trading Comps — FY26E EV/EBITDA (Core Auto Peers) — 20% weight
    set_cell(ws_val, 20, 2, "Trading Comps — FY2026E EV/EBITDA (Core Auto Peers)", kind="label")
    set_cell(ws_val, 20, 3, "='Comparable Companies'!G51", FMT_PX, kind="link")
    set_cell(ws_val, 20, 4, "='Comparable Companies'!H51", FMT_PX, kind="link", bold=True)
    set_cell(ws_val, 20, 5, "='Comparable Companies'!I51", FMT_PX, kind="link")
    set_cell(ws_val, 20, 6, 0.20, FMT_PCT, kind="input", comment="Relative EV/EBITDA peer valuation weight (20%) [ASSUMPTION].")
    set_cell(ws_val, 20, 7, "=D20*F20", FMT_PX, kind="formula")
    set_cell(ws_val, 20, 8, "MELE.BR, IFX, STM, NXPI, ON, ALGM 25th/Med/75th", kind="label").font = FONT_ITALIC

    # Row 21: Trading Comps — FY27E (NTM) P/E — 10% weight
    set_cell(ws_val, 21, 2, "Trading Comps — FY2027E (NTM) P/E (Peer Group)", kind="label")
    set_cell(ws_val, 21, 3, "='Comparable Companies'!G52", FMT_PX, kind="link")
    set_cell(ws_val, 21, 4, "='Comparable Companies'!H52", FMT_PX, kind="link", bold=True)
    set_cell(ws_val, 21, 5, "='Comparable Companies'!I52", FMT_PX, kind="link")
    set_cell(ws_val, 21, 6, 0.10, FMT_PCT, kind="input", comment="Relative NTM P/E valuation weight (10%) [ASSUMPTION].")
    set_cell(ws_val, 21, 7, "=D21*F21", FMT_PX, kind="formula")
    set_cell(ws_val, 21, 8, "Peer 25th / Core Auto Median / 75th NTM P/E", kind="label").font = FONT_ITALIC

    # Row 22: 52-Week Trading Range (0% weight cross-check)
    set_cell(ws_val, 22, 2, "52-Week Trading Range (Reference Only — 0% Weight)", kind="label")
    set_cell(ws_val, 22, 3, 88.20, FMT_PX, kind="input", comment="yfinance 52-week low as of 2026-11-27.")
    set_cell(ws_val, 22, 4, "=C6", FMT_PX, kind="formula")
    set_cell(ws_val, 22, 5, 206.00, FMT_PX, kind="input", comment="yfinance 52-week high as of 2026-11-27.")
    set_cell(ws_val, 22, 6, 0.00, FMT_PCT, kind="input", comment="Market range reference only; 0% weight.")
    set_cell(ws_val, 22, 7, "=D22*F22", FMT_PX, kind="formula")
    set_cell(ws_val, 22, 8, "XETRA 52W range (€88.20 – €206.00)", kind="label").font = FONT_ITALIC

    # Row 23: Blended 12M Target Price (Raw)
    set_cell(ws_val, 23, 2, "Blended 12-Month Target Price (Unrounded)", kind="label", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 23, 3, "=SUMPRODUCT(C18:C22,F18:F22)", FMT_PX, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 23, 4, "=SUM(G18:G22)", FMT_PX, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 23, 5, "=SUMPRODUCT(E18:E22,F18:F22)", FMT_PX, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 23, 6, "=SUM(F18:F22)", FMT_PCT, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 23, 7, "=SUM(G18:G22)", FMT_PX, kind="formula", bold=True, fill=FILL_SUBHDR, border=BORDER_SUBTOTAL)
    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$D$23")

    # Row 24: Headline 12-Month Target Price (Rounded to nearest €1.00)
    set_cell(ws_val, 24, 2, "Headline 12-Month Price Target (Rounded)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 24, 4, "=ROUND(D23,0)", FMT_PX, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$D$24")

    # Row 25: Implied 12-Month Price Return (%)
    set_cell(ws_val, 25, 2, "Implied 12-Month Price Return vs. Spot (%)", kind="label", bold=True, fill=FILL_TOTAL)
    set_cell(ws_val, 25, 4, "=D24/C6-1", FMT_PCT, kind="formula", bold=True, fill=FILL_TOTAL)
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$D$25")

    # Row 26: Standardized Rating (Buy >= +15%, Hold -10%..+15%, Sell <= -10%)
    set_cell(ws_val, 26, 2, "Standardized Investment Rating", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 26, 4, '=IF(D25>=0.15,"Buy",IF(D25<=-0.10,"Sell","Hold"))', kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL, align="right")
    set_cell(ws_val, 26, 5, "Threshold: Buy >= +15% | Hold -10% to +15% | Sell <= -10%", kind="label", fill=FILL_TOTAL, border=BORDER_TOTAL).font = FONT_ITALIC

    # Section 3: Bear / Base / Bull Probability-Weighted Cross-Check (Rows 28..34)
    style_sec_hdr(ws_val, 28, 8, "3. SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (20% BEAR / 60% BASE / 20% BULL)")
    style_col_hdr(ws_val, 29, ["Scenario", "Probability", "FY25-30 Rev CAGR", "FY30E EBIT Margin", "DCF Perp (€)", "Blended Target (€)", "Weighted Contrib (€)"])
    SCEN_XC = [
        (30, "Bear Case (Case = 1)", 0.20, 0.0506, 0.205, 59.83, 87.28),
        (31, "Base Case (Case = 2 — Active)", 0.60, 0.1163, 0.266, "=DCF!C49", "=D23"),
        (32, "Bull Case (Case = 3)", 0.20, 0.1467, 0.295, 147.88, 179.84),
    ]
    for r, lbl, prob, cagr, ebitm, dcf_v, bld_v in SCEN_XC:
        is_base = (r == 31)
        set_cell(ws_val, r, 2, lbl, kind="label", bold=is_base)
        set_cell(ws_val, r, 3, prob, FMT_PCT, kind="input", comment="Scenario probability weight [ASSUMPTION].")
        set_cell(ws_val, r, 4, cagr, FMT_PCT, kind="input", comment="Verified 5Y revenue CAGR from toggled Scenarios run.")
        set_cell(ws_val, r, 5, ebitm, FMT_PCT, kind="input", comment="Verified FY30E IFRS EBIT margin from toggled Scenarios run.")
        set_cell(ws_val, r, 6, dcf_v, FMT_PX, kind="link" if is_base else "input", comment=None if is_base else "Verified Perpetuity DCF output from Case toggle.")
        set_cell(ws_val, r, 7, bld_v, FMT_PX, kind="formula" if is_base else "input", bold=is_base, comment=None if is_base else "Verified Blended Target output from Case toggle.")
        set_cell(ws_val, r, 8, f"=C{r}*G{r}", FMT_PX, kind="formula", bold=is_base)
    set_cell(ws_val, 33, 2, "Probability-Weighted Expected Value (100%)", kind="label", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 3, "=SUM(C30:C32)", FMT_PCT, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)
    set_cell(ws_val, 33, 8, "=SUM(H30:H32)", FMT_PX, kind="formula", bold=True, fill=FILL_TOTAL, border=BORDER_TOTAL)

    # Auto-size columns cleanly across all sheets
    COL_WIDTHS = {
        "Revenue Model": {1: 3, 2: 42, **{c: 13 for c in range(3, 14)}},
        "Income Statement": {1: 3, 2: 46, **{c: 13 for c in range(3, 14)}},
        "Cash Flow Statement": {1: 3, 2: 46, **{c: 13 for c in range(3, 14)}},
        "Balance Sheet": {1: 3, 2: 46, **{c: 13 for c in range(3, 14)}},
        "Scenarios": {1: 3, 2: 44, **{c: 13 for c in range(3, 8)}, 8: 46},
        "WACC": {1: 3, 2: 44, 3: 15, 4: 10, 5: 44},
        "DCF": {1: 3, 2: 46, **{c: 14 for c in range(3, 9)}},
        "Comparable Companies": {1: 3, 2: 36, 3: 10, 4: 8, **{c: 14 for c in range(5, 16)}},
        "Valuation Summary": {1: 3, 2: 46, 3: 14, 4: 14, 5: 14, 6: 12, 7: 16, 8: 44},
    }
    for sname, widths in COL_WIDTHS.items():
        ws = wb[sname]
        for col_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = w

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved model to {OUT_XLSX} (active_case={active_case})")
    return OUT_XLSX


if __name__ == "__main__":
    case_arg = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    build_workbook(case_arg)

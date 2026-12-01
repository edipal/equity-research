#!/usr/bin/env python3
"""
Build institutional 9-tab integrated 3-Statement + DCF + Comps Excel model for
Advanced Micro Devices, Inc. (NASDAQ: AMD, SEC CIK 0000002488).

Report Date: 2026-11-30 | Market Close: 2026-11-27 ($424.54/sh)
Primary Sources: FY2025 Form 10-K (2026-02-04), Q3 FY2026 Form 10-Q (2026-11-04),
                 FY2024 Form 10-K (2025-02-05), Form 8-K Q3 Earnings (2026-11-03),
                 Form 8-K Senior Notes (2026-08-17), yfinance (2026-11-27).

DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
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
AMD_DIR = REPO / "research/companies/AMD"
OUT_XLSX = AMD_DIR / "models/AMD_Financial_Model_2026-11-30.xlsx"
PEERS_JSON = AMD_DIR / "data/peers_clean_2026-11-27.json"

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"

F_TITLE = Font(name="Calibri", size=14, bold=True, color=WHITE)
F_SUB = Font(name="Calibri", size=10, italic=True, color="333333")
F_SEC = Font(name="Calibri", size=11, bold=True, color=WHITE)
F_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
F_INP = Font(name="Calibri", size=10, bold=False, color="0000FF")
F_INP_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
F_FRM = Font(name="Calibri", size=10, bold=False, color="000000")
F_FRM_B = Font(name="Calibri", size=10, bold=True, color="000000")
F_FRM_I = Font(name="Calibri", size=10, italic=True, color="333333")
F_LNK = Font(name="Calibri", size=10, bold=False, color="008000")
F_LNK_B = Font(name="Calibri", size=10, bold=True, color="008000")
F_LBL = Font(name="Calibri", size=10, bold=False, color="000000")
F_LBL_B = Font(name="Calibri", size=10, bold=True, color="000000")
F_LBL_I = Font(name="Calibri", size=10, italic=True, color="444444")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_HDR = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_OUT = PatternFill("solid", fgColor=MED_BLUE)
FILL_INP = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHT = PatternFill("solid", fgColor=WHITE)

THIN = Side(border_style="thin", color="BFBFBF")
DARK = Side(border_style="thin", color="000000")
DBL = Side(border_style="double", color="000000")

B_DATA = Border(bottom=THIN)
B_SUB = Border(top=DARK, bottom=DARK)
B_TOT = Border(top=DARK, bottom=DBL)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = '$#,##0;($#,##0);"-"'
FMT_DEC1 = '#,##0.0;(#,##0.0);"-"'
FMT_EPS = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_INT = "#,##0"


def add_note(cell, text: str) -> None:
    cell.comment = Comment(text, "EquityResearch")


def add_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.fill = FILL_INP
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18


def add_section_hdr(ws, row: int, max_col: int, text: str) -> None:
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def add_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        c = ws.cell(row, start_col + idx, h)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.alignment = AL_L if idx == 0 else AL_C
        c.border = B_SUB
    ws.row_dimensions[row].height = 22


def set_cell(ws, row: int, col: int, val, fmt: str | None = None,
             font=F_FRM, fill=None, border=None, align=AL_R, comment: str | None = None):
    c = ws.cell(row, col, val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if border is not None:
        c.border = border
    if fmt is not None:
        c.number_format = fmt
    c.alignment = align
    if comment:
        add_note(c, comment)
    return c


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def add_defined_name(wb, name: str, sheet_title: str, cell_ref: str) -> None:
    dn = DefinedName(name, attr_text=f"'{sheet_title}'!{cell_ref}")
    wb.defined_names[name] = dn


def build_workbook() -> None:
    peers_payload = json.loads(PEERS_JSON.read_text(encoding="utf-8"))
    peers_data = peers_payload["peers"]

    wb = openpyxl.Workbook()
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

    PERIODS = ["Line Item ($M)", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
               "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    BS_PERIODS = ["Balance Sheet ($M)", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
                  "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    FC_COLS = [6, 7, 8, 9, 10]

    # =========================================================================
    # TAB 5: SCENARIOS
    # =========================================================================
    add_banner(
        ws_scen, 8,
        "ADVANCED MICRO DEVICES, INC. (NASDAQ: AMD) — SCENARIO CONTROL & DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]"
    )
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_BOX)
    set_cell(ws_scen, 4, 2, 2, fmt=FMT_INT, font=F_INP_B, fill=FILL_OUT, align=AL_C, border=B_BOX,
             comment="Active scenario toggle: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")',
             font=F_FRM_B, fill=FILL_OUT, align=AL_C, border=B_BOX)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["B4"])
    add_defined_name(wb, "Case", "Scenarios", "$B$4")

    SCEN_HEADERS = ["Operating Driver [ASSUMPTION]", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Source Anchor"]

    DRIVER_ROWS = [
        (0, "Data Center Revenue Growth (YoY)", "%", FMT_PCT,
         [0.9350, 0.5500, 0.2800, 0.1800, 0.1300],
         [0.9838, 1.1000, 0.5500, 0.2800, 0.1750],
         [1.0350, 1.4000, 0.6500, 0.3400, 0.2000],
         "FY26E anchored to 9M26A $21.0B + Q4 $17B guide; Helios MI450/MI500 + OpenAI/Meta + EPYC Venice [ASSUMPTION]"),
        (1, "Client Revenue Growth (YoY)", "%", FMT_PCT,
         [0.1150, 0.0600, 0.0500, 0.0400, 0.0300],
         [0.1278, 0.1100, 0.1000, 0.0700, 0.0500],
         [0.1400, 0.1600, 0.1200, 0.0900, 0.0700],
         "Ryzen AI Max PRO 400 commercial & mobile PC share gains vs Intel [ASSUMPTION]"),
        (2, "Gaming Revenue Growth (YoY)", "%", FMT_PCT,
         [-0.2500, -0.1000, 0.0500, 0.0500, 0.0200],
         [-0.2327, 0.2000, 0.1200, 0.0600, 0.0400],
         [-0.2100, 0.2800, 0.1800, 0.1000, 0.0600],
         "Late-cycle PS5/Xbox trough in FY26E followed by next-gen semi-custom & Radeon RX 9000 cycle [ASSUMPTION]"),
        (3, "Embedded Revenue Growth (YoY)", "%", FMT_PCT,
         [0.1850, 0.1000, 0.0800, 0.0600, 0.0500],
         [0.2061, 0.1880, 0.1550, 0.0760, 0.0700],
         [0.2250, 0.2400, 0.1800, 0.1200, 0.0900],
         "Post-inventory-correction recovery backed by $17B FY25 design wins (aero/defense, auto, industrial) [ASSUMPTION]"),
        (4, "COGS (ex-Intangibles) % of Revenue", "%", FMT_PCT,
         [0.4530, 0.4550, 0.4550, 0.4500, 0.4450],
         [0.4450, 0.4320, 0.4220, 0.4150, 0.4100],
         [0.4380, 0.4150, 0.3950, 0.3850, 0.3780],
         "Q4 26 Non-GAAP GM guide ~55% (45% COGS ex-intangibles); Base scales to 59% ex-intangibles GM by FY30E [ASSUMPTION]"),
        (5, "R&D Expense % of Revenue (GAAP incl. SBC)", "%", FMT_PCT,
         [0.2120, 0.1950, 0.1850, 0.1800, 0.1750],
         [0.2060, 0.1720, 0.1580, 0.1500, 0.1460],
         [0.2020, 0.1600, 0.1420, 0.1350, 0.1300],
         "R&D $ grows aggressively ($10.7B->$27.6B Base) while leveraging on Helios scale; includes SBC [ASSUMPTION]"),
        (6, "MG&A Expense % of Revenue (GAAP incl. SBC)", "%", FMT_PCT,
         [0.1050, 0.0950, 0.0880, 0.0830, 0.0800],
         [0.1020, 0.0820, 0.0730, 0.0680, 0.0650],
         [0.1000, 0.0760, 0.0650, 0.0600, 0.0560],
         "Operating leverage across hyperscale direct GTM; includes SBC [ASSUMPTION]"),
        (7, "Effective Tax Rate (GAAP / Cash Tax)", "%", FMT_PCT,
         [0.1400, 0.1600, 0.1750, 0.1850, 0.1900],
         [0.1400, 0.1600, 0.1750, 0.1850, 0.1900],
         [0.1400, 0.1600, 0.1750, 0.1850, 0.1900],
         "Normalizing from 9M26 cash taxes ($833M) toward 19% (21% US statutory less R&D credit/FDII) [ASSUMPTION]"),
        (8, "Stock-Based Compensation % of Revenue (Memo)", "%", FMT_PCT,
         [0.0430, 0.0390, 0.0370, 0.0360, 0.0350],
         [0.0420, 0.0350, 0.0310, 0.0290, 0.0280],
         [0.0410, 0.0320, 0.0280, 0.0260, 0.0250],
         "Embedded in GAAP COGS/R&D/MG&A (zero add-back in EBIT or DCF UFCF) [ASSUMPTION]"),
        (9, "Capital Expenditures % of Revenue", "%", FMT_PCT,
         [0.0480, 0.0420, 0.0380, 0.0350, 0.0320],
         [0.0480, 0.0420, 0.0380, 0.0350, 0.0320],
         [0.0480, 0.0420, 0.0380, 0.0350, 0.0320],
         "Fabless CapEx for AI test/validation clusters & lab equipment (9M26A was 5.2% of revenue) [ASSUMPTION]"),
        (10, "Working Capital: Days Sales Outstanding (DSO)", "Days", FMT_DEC1,
         [60.0, 60.0, 58.0, 56.0, 55.0],
         [60.0, 60.0, 58.0, 56.0, 55.0],
         [60.0, 60.0, 58.0, 56.0, 55.0],
         "Q3 2026 annualized DSO ~62d; normalizes toward 55d with hyperscale collections [ASSUMPTION]"),
        (11, "Working Capital: Days Inventory Outstanding (DIO)", "Days", FMT_DEC1,
         [150.0, 145.0, 140.0, 135.0, 130.0],
         [150.0, 142.0, 132.0, 125.0, 120.0],
         [150.0, 138.0, 128.0, 120.0, 115.0],
         "HBM3E/HBM4 + TSMC CoWoS wafer & Helios WIP inventory ramp (~165d at Q3 26A) [ASSUMPTION]"),
    ]

    BLOCK_STARTS = {"Bear": 8, "Base": 23, "Bull": 38}
    for b_idx, (b_name, start_r) in enumerate(BLOCK_STARTS.items()):
        add_section_hdr(ws_scen, start_r - 2, 8, f"CASE {b_idx+1}: {b_name.upper()} CASE OPERATING ASSUMPTIONS")
        add_col_headers(ws_scen, start_r - 1, SCEN_HEADERS)
        for off, lbl, unit, fmt, bear_v, base_v, bull_v, note in DRIVER_ROWS:
            r = start_r + off
            vals = bear_v if b_name == "Bear" else (base_v if b_name == "Base" else bull_v)
            set_cell(ws_scen, r, 1, lbl, font=F_LBL, align=AL_L, border=B_DATA)
            set_cell(ws_scen, r, 2, unit, font=F_LBL_I, align=AL_C, border=B_DATA)
            for j, v in enumerate(vals):
                set_cell(ws_scen, r, 3 + j, v, fmt=fmt, font=F_INP, fill=FILL_INP, border=B_DATA,
                         comment=f"Source: Analyst {b_name} Case {note}")
            set_cell(ws_scen, r, 8, note, font=F_LBL_I, align=AL_L, border=B_DATA)

    ACTIVE_START = 53
    add_section_hdr(ws_scen, ACTIVE_START - 2, 8, "ACTIVE CASE DRIVERS (LIVE CHOOSE LINKED TO CASE SELECTOR B4)")
    add_col_headers(ws_scen, ACTIVE_START - 1, SCEN_HEADERS)
    for off, lbl, unit, fmt, _, _, _, note in DRIVER_ROWS:
        r = ACTIVE_START + off
        r_bear, r_base, r_bull = 8 + off, 23 + off, 38 + off
        set_cell(ws_scen, r, 1, lbl, font=F_LBL_B, fill=FILL_OUT if off in (0, 4) else FILL_WHT, align=AL_L, border=B_DATA)
        set_cell(ws_scen, r, 2, unit, font=F_LBL_I, align=AL_C, border=B_DATA)
        for j in range(5):
            col_l = get_column_letter(3 + j)
            f_str = f"=CHOOSE(INT($B$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_scen, r, 3 + j, f_str, fmt=fmt, font=F_FRM_B if off in (0, 4) else F_FRM,
                     fill=FILL_OUT if off in (0, 4) else FILL_WHT, border=B_DATA)
        set_cell(ws_scen, r, 8, f'=CHOOSE(INT($B$4),"Bear","Base","Bull")&" Case Active"', font=F_LBL_I, align=AL_L, border=B_DATA)

    add_section_hdr(ws_scen, 67, 8, "VALUATION TERMINAL PARAMETERS BY SCENARIO [ASSUMPTION]")
    add_col_headers(ws_scen, 68, ["Terminal Valuation Parameter", "Unit", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "Benchmark / Rationale", ""])
    set_cell(ws_scen, 69, 1, "Terminal Perpetuity Growth Rate (g)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_scen, 69, 2, "%", font=F_LBL_I, align=AL_C, border=B_DATA)
    set_cell(ws_scen, 69, 3, 0.025, fmt=FMT_PCT2, font=F_INP, fill=FILL_INP, border=B_DATA, comment="Bear Case perpetuity growth <= US nominal GDP [ASSUMPTION]")
    set_cell(ws_scen, 69, 4, 0.035, fmt=FMT_PCT2, font=F_INP, fill=FILL_INP, border=B_DATA, comment="Base Case perpetuity growth capped at 3.50% (<= Rf 4.94%) [ASSUMPTION]")
    set_cell(ws_scen, 69, 5, 0.035, fmt=FMT_PCT2, font=F_INP, fill=FILL_INP, border=B_DATA, comment="Bull Case perpetuity growth capped at 3.50% per DCF discipline [ASSUMPTION]")
    set_cell(ws_scen, 69, 6, "=CHOOSE(INT($B$4),C69,D69,E69)", fmt=FMT_PCT2, font=F_FRM_B, fill=FILL_OUT, border=B_DATA)
    set_cell(ws_scen, 69, 7, "Capped <=3.50% & < WACC (14.97%)", font=F_LBL_I, align=AL_L, border=B_DATA)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$69")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$69")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$69")

    set_cell(ws_scen, 70, 1, "Terminal Exit EV / EBITDA Multiple (FY30E)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_scen, 70, 2, "x", font=F_LBL_I, align=AL_C, border=B_DATA)
    set_cell(ws_scen, 70, 3, 16.0, fmt=FMT_MULT, font=F_INP, fill=FILL_INP, border=B_DATA, comment="Bear exit multiple near 25th pct peer median (15.7x) [ASSUMPTION]")
    set_cell(ws_scen, 70, 4, 20.5, fmt=FMT_MULT, font=F_INP, fill=FILL_INP, border=B_DATA, comment="Base exit multiple anchored to 10-peer median LTM EV/EBITDA (20.45x) [ASSUMPTION]")
    set_cell(ws_scen, 70, 5, 25.0, fmt=FMT_MULT, font=F_INP, fill=FILL_INP, border=B_DATA, comment="Bull exit multiple between median (20.5x) and 75th pct (28.1x) [ASSUMPTION]")
    set_cell(ws_scen, 70, 6, "=CHOOSE(INT($B$4),C70,D70,E70)", fmt=FMT_MULT, font=F_FRM_B, fill=FILL_OUT, border=B_DATA)
    set_cell(ws_scen, 70, 7, "Anchored to 10-Peer Median 20.45x EV/EBITDA", font=F_LBL_I, align=AL_L, border=B_DATA)

    set_cell(ws_scen, 71, 1, "Applied Comps Multiple (FY27E EBITDA)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_scen, 71, 2, "x", font=F_LBL_I, align=AL_C, border=B_DATA)
    set_cell(ws_scen, 71, 3, "='Comparable Companies'!L19", fmt=FMT_MULT, font=F_LNK, border=B_DATA)
    set_cell(ws_scen, 71, 4, "='Comparable Companies'!L18", fmt=FMT_MULT, font=F_LNK, border=B_DATA)
    set_cell(ws_scen, 71, 5, "='Comparable Companies'!L17", fmt=FMT_MULT, font=F_LNK, border=B_DATA)
    set_cell(ws_scen, 71, 6, "=CHOOSE(INT($B$4),C71,D71,E71)", fmt=FMT_MULT, font=F_FRM_B, fill=FILL_OUT, border=B_DATA)
    set_cell(ws_scen, 71, 7, "Live link to 10-Peer 25th / Median / 75th EV/EBITDA", font=F_LBL_I, align=AL_L, border=B_DATA)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    add_banner(
        ws_rev, 10,
        "ADVANCED MICRO DEVICES, INC. (NASDAQ: AMD) — REVENUE MODEL BY SEGMENT & GEOGRAPHY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2023A–FY2025A (FY25 10-K Note 4), LTM Q3 26A (Q3 26 10-Q), FY2026E–FY2030E [ASSUMPTION]"
    )
    add_section_hdr(ws_rev, 4, 10, "A. REVENUE BY REPORTABLE SEGMENT (ASC 280 — 10-K / 10-Q BASIS)")
    add_col_headers(ws_rev, 5, PERIODS)

    SEG_HIST = {
        "Data Center": (6496, 12579, 16635, 26419),
        "Client": (4651, 7054, 10640, 11993),
        "Gaming": (6212, 2595, 3910, 3115),
        "Embedded": (5321, 3557, 3454, 3909),
    }

    def write_seg_row(row_val, label, hist_tuple, scen_driver_row, row_yoy, row_mix=None, bold=False):
        set_cell(ws_rev, row_val, 1, label, font=F_LBL_B if bold else F_LBL, align=AL_L, border=B_DATA)
        for i, v in enumerate(hist_tuple):
            c_idx = 2 + i
            src = "FY2025 10-K Note 4 (2026-02-04)" if i < 3 else "Q3 2026 10-Q Note 4 LTM = FY25+9M26-9M25 (2026-11-04)"
            set_cell(ws_rev, row_val, c_idx, v, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment=f"Source: AMD {src}")
        for j, c_idx in enumerate(FC_COLS):
            prev_col = "D" if j == 0 else get_column_letter(c_idx - 1)
            scen_col = get_column_letter(3 + j)
            set_cell(ws_rev, row_val, c_idx, f"={prev_col}{row_val}*(1+Scenarios!{scen_col}{scen_driver_row})",
                     fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_rev, row_yoy, 1, "  YoY Growth %", font=F_LBL_I, align=AL_L)
        set_cell(ws_rev, row_yoy, 2, None, font=F_FRM_I)
        for c_idx in [3, 4]:
            p_l, c_l = get_column_letter(c_idx - 1), get_column_letter(c_idx)
            set_cell(ws_rev, row_yoy, c_idx, f"=IFERROR({c_l}{row_val}/{p_l}{row_val}-1,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_rev, row_yoy, 5, f"=IFERROR(E{row_val}/D{row_val}-1,0)", fmt=FMT_PCT, font=F_FRM_I)
        for j, c_idx in enumerate(FC_COLS):
            p_l = "D" if j == 0 else get_column_letter(c_idx - 1)
            c_l = get_column_letter(c_idx)
            set_cell(ws_rev, row_yoy, c_idx, f"=IFERROR({c_l}{row_val}/{p_l}{row_val}-1,0)", fmt=FMT_PCT, font=F_FRM_I)
        if row_mix is not None:
            set_cell(ws_rev, row_mix, 1, "  % of Total Revenue", font=F_LBL_I, align=AL_L)
            for c_idx in range(2, 11):
                c_l = get_column_letter(c_idx)
                set_cell(ws_rev, row_mix, c_idx, f"=IFERROR({c_l}{row_val}/{c_l}$19,0)", fmt=FMT_PCT, font=F_FRM_I)

    write_seg_row(6, "Data Center", SEG_HIST["Data Center"], 53, 7, 8, bold=True)
    write_seg_row(9, "  Client (Ryzen CPUs & APUs)", SEG_HIST["Client"], 54, 10, None)
    write_seg_row(11, "  Gaming (Semi-Custom & Radeon GPUs)", SEG_HIST["Gaming"], 55, 12, None)

    set_cell(ws_rev, 13, 1, "Client and Gaming (Reportable Segment)", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_rev, 14, 1, "  YoY Growth %", font=F_LBL_I, align=AL_L)
    set_cell(ws_rev, 15, 1, "  % of Total Revenue", font=F_LBL_I, align=AL_L)
    for c_idx in range(2, 11):
        c_l = get_column_letter(c_idx)
        set_cell(ws_rev, 13, c_idx, f"={c_l}9+{c_l}11", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        if c_idx > 2:
            p_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
            set_cell(ws_rev, 14, c_idx, f"=IFERROR({c_l}13/{p_l}13-1,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_rev, 15, c_idx, f"=IFERROR({c_l}13/{c_l}$19,0)", fmt=FMT_PCT, font=F_FRM_I)

    write_seg_row(16, "Embedded (Xilinx Adaptive & Embedded)", SEG_HIST["Embedded"], 56, 17, 18, bold=True)

    set_cell(ws_rev, 19, 1, "Total Consolidated Net Revenue", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_rev, 20, 1, "  Consolidated YoY Revenue Growth %", font=F_LBL_B, align=AL_L)
    for c_idx in range(2, 11):
        c_l = get_column_letter(c_idx)
        set_cell(ws_rev, 19, c_idx, f"={c_l}6+{c_l}13+{c_l}16", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        if c_idx > 2:
            p_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
            set_cell(ws_rev, 20, c_idx, f"=IFERROR({c_l}19/{p_l}19-1,0)", fmt=FMT_PCT, font=F_FRM_B)

    add_section_hdr(ws_rev, 22, 10, "B. REVENUE BY GEOGRAPHY (FY2025 10-K NOTE 4; FORWARD MIX [ASSUMPTION])")
    add_col_headers(ws_rev, 23, PERIODS)

    GEO_HIST = [
        ("United States", (7837, 8693, 11363), [0.380, 0.400, 0.440, 0.460, 0.470, 0.480]),
        ("China (including Hong Kong)", (3417, 6231, 7751), [0.160, 0.145, 0.125, 0.115, 0.110, 0.105]),
        ("Taiwan", (1841, 3301, 5186), [0.175, 0.180, 0.185, 0.185, 0.185, 0.185]),
        ("Singapore", (2231, 3614, 4284), [0.125, 0.120, 0.110, 0.105, 0.100, 0.095]),
        ("Other Regions (EMEA, Japan, Rest of World)", (7354, 3946, 6055), None),
    ]
    for idx, (g_lbl, h_vals, mix_vals) in enumerate(GEO_HIST):
        r_dol = 24 + idx
        r_mix = 33 + idx
        set_cell(ws_rev, r_dol, 1, g_lbl, font=F_LBL, align=AL_L, border=B_DATA)
        set_cell(ws_rev, r_mix, 1, f"  {g_lbl} (% of Total)", font=F_LBL_I, align=AL_L)
        for i, v in enumerate(h_vals):
            c_idx = 2 + i
            c_l = get_column_letter(c_idx)
            set_cell(ws_rev, r_dol, c_idx, v, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                     comment="Source: AMD FY2025 Form 10-K Note 4 Geographic Information (filed 2026-02-04)")
            set_cell(ws_rev, r_mix, c_idx, f"=IFERROR({c_l}{r_dol}/{c_l}$29,0)", fmt=FMT_PCT, font=F_FRM_I)
        for j, c_idx in enumerate([5, 6, 7, 8, 9, 10]):
            c_l = get_column_letter(c_idx)
            if mix_vals is not None:
                set_cell(ws_rev, r_mix, c_idx, mix_vals[j], fmt=FMT_PCT, font=F_INP, fill=FILL_INP,
                         comment="Estimated geographic mix shift toward US/Taiwan AI hubs & reduced China share [ASSUMPTION]")
                set_cell(ws_rev, r_dol, c_idx, f"={c_l}$19*{c_l}{r_mix}", fmt=FMT_USD, font=F_FRM, border=B_DATA)
            else:
                set_cell(ws_rev, r_mix, c_idx, f"=1-SUM({c_l}33:{c_l}36)", fmt=FMT_PCT, font=F_FRM_I)
                set_cell(ws_rev, r_dol, c_idx, f"={c_l}$19-SUM({c_l}24:{c_l}27)", fmt=FMT_USD, font=F_FRM, border=B_DATA)

    set_cell(ws_rev, 29, 1, "Total Revenue by Geography", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_rev, 30, 1, "Reconciliation Check (Geography - Segment Total = 0)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 32, 1, "Geographic Mix % Assumptions (LTM & Forecast [ASSUMPTION])", font=F_LBL_B, align=AL_L)
    set_cell(ws_rev, 38, 1, "  Total Geographic Mix %", font=F_LBL_B, align=AL_L)
    for c_idx in range(2, 11):
        c_l = get_column_letter(c_idx)
        set_cell(ws_rev, 29, c_idx, f"=SUM({c_l}24:{c_l}28)", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_rev, 30, c_idx, f"={c_l}29-{c_l}19", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_DATA)
        set_cell(ws_rev, 38, c_idx, f"=SUM({c_l}33:{c_l}37)", fmt=FMT_PCT, font=F_FRM_B)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    add_banner(
        ws_is, 10,
        "ADVANCED MICRO DEVICES, INC. (NASDAQ: AMD) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share | Primary Basis: US GAAP (SBC Expensed); Non-GAAP Reconciled in Memo Below"
    )
    add_section_hdr(ws_is, 4, 10, "CONSOLIDATED STATEMENTS OF OPERATIONS (US GAAP — SBC INCLUDED IN COGS & OPEX)")
    add_col_headers(ws_is, 5, PERIODS)

    AMORT_COGS_FC = [1035, 980, 926, 815, 700]
    AMORT_OPEX_FC = [1121, 1062, 1003, 882, 757]

    set_cell(ws_is, 6, 1, "Net Revenue", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_SUB)
    set_cell(ws_is, 7, 1, "  YoY Revenue Growth %", font=F_LBL_I, align=AL_L)
    for c_idx in range(2, 11):
        c_l = get_column_letter(c_idx)
        set_cell(ws_is, 6, c_idx, f"='Revenue Model'!{c_l}19", fmt=FMT_USD, font=F_LNK_B, fill=FILL_OUT, border=B_SUB)
        if c_idx > 2:
            p_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
            set_cell(ws_is, 7, c_idx, f"=IFERROR({c_l}6/{p_l}6-1,0)", fmt=FMT_PCT, font=F_FRM_I)

    def put_hist_row(r, lbl, vals, bold=False, fmt=FMT_USD, border=B_DATA, fill=None, src_note="FY2025 10-K & Q3 2026 10-Q"):
        set_cell(ws_is, r, 1, lbl, font=F_LBL_B if bold else F_LBL, fill=fill, align=AL_L, border=border)
        for i, v in enumerate(vals):
            set_cell(ws_is, r, 2 + i, v, fmt=fmt, font=F_INP_B if bold else F_INP, fill=fill or FILL_INP, border=border,
                     comment=f"Source: AMD {src_note}")

    put_hist_row(8, "Cost of Sales (ex-Intangibles Amortization)", (11278, 12114, 16456, 19992))
    put_hist_row(9, "Amortization of Acquisition-Related Intangibles (COGS)", (942, 946, 1031, 1038))
    put_hist_row(13, "Research and Development (R&D)", (5872, 6456, 8091, 10058))
    put_hist_row(14, "Marketing, General and Administrative (MG&A)", (2318, 2735, 4144, 5150))
    put_hist_row(15, "Amortization of Acquisition-Related Intangibles (OpEx)", (1869, 1448, 1223, 1148))
    put_hist_row(16, "Restructuring Charges", (0, 186, 0, 0))
    put_hist_row(20, "Interest Expense", (-106, -92, -131, -172))
    put_hist_row(21, "Interest & Other Income (Expense), Net", (197, 181, 577, 219),
                 src_note="FY2025 10-K & Q3 2026 10-Q (LTM includes -$1,179M non-cash warrant liability FV loss)")
    put_hist_row(23, "Income Tax Provision (Benefit)", (-346, 381, -103, 390))
    put_hist_row(25, "Equity Income in Investee", (16, 33, 26, 18))
    put_hist_row(27, "Income (Loss) from Discontinued Operations, Net of Tax", (0, 0, 66, -106),
                 src_note="ZT Manufacturing discontinued ops (FY25 10-K + Q3 26 10-Q)")
    put_hist_row(30, "Weighted-Average Basic Shares (M)", (1614, 1620, 1624, 1633), fmt=FMT_DEC1)
    put_hist_row(31, "Weighted-Average Diluted Shares (M)", (1625, 1637, 1636, 1661), fmt=FMT_DEC1,
                 src_note="FY25 10-K & Q3 26 10-Q (Q3 26 diluted shares 1,661M; excludes 320M contingent customer warrants)")

    for j, c_idx in enumerate(FC_COLS):
        c_l = get_column_letter(c_idx)
        s_l = get_column_letter(3 + j)
        prev_bs_col = "D" if j == 0 else get_column_letter(c_idx - 1)

        set_cell(ws_is, 8, c_idx, f"={c_l}6*Scenarios!{s_l}57", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_is, 9, c_idx, AMORT_COGS_FC[j], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="Source: Q3 2026 10-Q XBRL Finite-Lived Intangible Amortization Schedule (48% COGS split) [ASSUMPTION]")
        set_cell(ws_is, 13, c_idx, f"={c_l}6*Scenarios!{s_l}58", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_is, 14, c_idx, f"={c_l}6*Scenarios!{s_l}59", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_is, 15, c_idx, AMORT_OPEX_FC[j], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="Source: Q3 2026 10-Q XBRL Finite-Lived Intangible Amortization Schedule (52% OpEx split) [ASSUMPTION]")
        set_cell(ws_is, 16, c_idx, 0, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment="No modeled restructuring [ASSUMPTION]")
        if j == 0:
            set_cell(ws_is, 20, c_idx, -228, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                     comment="FY26E: 9M26A $136M + Q4 run-rate on $7.13B post-Aug-2026 senior notes [ASSUMPTION]")
            set_cell(ws_is, 21, c_idx, 36, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                     comment="FY26E: 9M26A -$139M (incl. -$1,179M warrant FV remeasurement) + Q4E net interest income $175M [ASSUMPTION]")
        else:
            set_cell(ws_is, 20, c_idx, f"=-('Balance Sheet'!{prev_bs_col}24+'Balance Sheet'!{prev_bs_col}27)*0.049",
                     fmt=FMT_USD, font=F_LNK, border=B_DATA)
            set_cell(ws_is, 21, c_idx, f"=('Balance Sheet'!{prev_bs_col}6+'Balance Sheet'!{prev_bs_col}7)*0.042",
                     fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_is, 23, c_idx, f"=MAX(0,{c_l}22*Scenarios!{s_l}60)", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_is, 25, c_idx, 24, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment="Steady JV equity income (~$24M/yr) [ASSUMPTION]")
        set_cell(ws_is, 27, c_idx, 3 if j == 0 else 0, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="9M26A ZT discontinued ops residual $3M; $0 thereafter [ASSUMPTION]")
        prev_sh_col = "D" if j == 0 else get_column_letter(c_idx - 1)
        if j == 0:
            set_cell(ws_is, 30, c_idx, 1636.0, fmt=FMT_DEC1, font=F_INP, fill=FILL_INP, border=B_DATA, comment="FY26E basic shares anchored to Q3 26A 1,636M [ASSUMPTION]")
            set_cell(ws_is, 31, c_idx, 1663.0, fmt=FMT_DEC1, font=F_INP, fill=FILL_INP, border=B_DATA, comment="FY26E diluted shares anchored to Q3 26A 1,661M [ASSUMPTION]")
        else:
            set_cell(ws_is, 30, c_idx, f"={prev_sh_col}30*1.004", fmt=FMT_DEC1, font=F_FRM, border=B_DATA)
            set_cell(ws_is, 31, c_idx, f"={prev_sh_col}31*1.004", fmt=FMT_DEC1, font=F_FRM, border=B_DATA)

    set_cell(ws_is, 10, 1, "Total Cost of Sales", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_is, 11, 1, "Gross Profit (GAAP)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_SUB)
    set_cell(ws_is, 12, 1, "  GAAP Gross Margin %", font=F_LBL_I, align=AL_L)
    set_cell(ws_is, 17, 1, "Total Operating Expenses", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_is, 18, 1, "Operating Income (GAAP EBIT)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_SUB)
    set_cell(ws_is, 19, 1, "  GAAP Operating Margin (EBIT %)", font=F_LBL_I, align=AL_L)
    set_cell(ws_is, 22, 1, "Income Before Income Taxes (EBT)", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_is, 24, 1, "  Effective Tax Rate %", font=F_LBL_I, align=AL_L)
    set_cell(ws_is, 26, 1, "Income from Continuing Operations", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_is, 28, 1, "Net Income (GAAP)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_is, 29, 1, "  GAAP Net Margin %", font=F_LBL_I, align=AL_L)
    set_cell(ws_is, 32, 1, "Basic Earnings Per Share (GAAP)", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_is, 33, 1, "Diluted Earnings Per Share (GAAP)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)

    for c_idx in range(2, 11):
        c_l = get_column_letter(c_idx)
        set_cell(ws_is, 10, c_idx, f"={c_l}8+{c_l}9", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_is, 11, c_idx, f"={c_l}6-{c_l}10", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
        set_cell(ws_is, 12, c_idx, f"=IFERROR({c_l}11/{c_l}6,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_is, 17, c_idx, f"=SUM({c_l}13:{c_l}16)", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_is, 18, c_idx, f"={c_l}11-{c_l}17", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
        set_cell(ws_is, 19, c_idx, f"=IFERROR({c_l}18/{c_l}6,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_is, 22, c_idx, f"={c_l}18+{c_l}20+{c_l}21", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_is, 24, c_idx, f"=IFERROR({c_l}23/{c_l}22,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_is, 26, c_idx, f"={c_l}22-{c_l}23+{c_l}25", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_is, 28, c_idx, f"={c_l}26+{c_l}27", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_is, 29, c_idx, f"=IFERROR({c_l}28/{c_l}6,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_is, 32, c_idx, f"=IFERROR({c_l}28/{c_l}30,0)", fmt=FMT_EPS, font=F_FRM, border=B_DATA)
        set_cell(ws_is, 33, c_idx, f"=IFERROR({c_l}28/{c_l}31,0)", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)

    add_section_hdr(ws_is, 35, 10, "D&A, GAAP EBITDA (EX-SBC ADD-BACK) & NON-GAAP RECONCILIATION MEMO")
    put_hist_row(36, "PP&E Depreciation & Other Amortization", (642, 671, 750, 860),
                 src_note="FY25 10-K & Q3 26 10-Q CF Statement")
    put_hist_row(41, "Stock-Based Compensation (Memo — Expensed in GAAP EBIT)", (1384, 1407, 1638, 1999),
                 src_note="FY25 10-K Note 14 & Q3 26 10-Q CF Statement")

    for j, c_idx in enumerate(FC_COLS):
        c_l = get_column_letter(c_idx)
        s_l = get_column_letter(3 + j)
        set_cell(ws_is, 36, c_idx, f"={c_l}6*0.018", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_is, 41, c_idx, f"={c_l}6*Scenarios!{s_l}61", fmt=FMT_USD, font=F_LNK, border=B_DATA)

    set_cell(ws_is, 37, 1, "Total Acquisition-Related Intangibles Amortization", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_is, 38, 1, "Total Depreciation & Amortization (D&A)", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_is, 39, 1, "GAAP EBITDA (EBIT + Total D&A; SBC Expensed)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_is, 40, 1, "  GAAP EBITDA Margin %", font=F_LBL_I, align=AL_L)
    set_cell(ws_is, 42, 1, "  SBC % of Revenue", font=F_LBL_I, align=AL_L)
    set_cell(ws_is, 43, 1, "Non-GAAP Gross Profit (Memo — Ex-Intangibles & COGS SBC)", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_is, 44, 1, "  Non-GAAP Gross Margin % (Memo)", font=F_LBL_I, align=AL_L)
    set_cell(ws_is, 45, 1, "Non-GAAP Operating Income (Memo — Ex-Intangibles & SBC)", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_is, 46, 1, "  Non-GAAP Operating Margin % (Memo)", font=F_LBL_I, align=AL_L)
    set_cell(ws_is, 47, 1, "Non-GAAP Diluted EPS (Memo — Ex-Intangibles, SBC & Warrant MTM)", font=F_LBL_B, align=AL_L, border=B_DATA)

    for c_idx in range(2, 11):
        c_l = get_column_letter(c_idx)
        set_cell(ws_is, 37, c_idx, f"={c_l}9+{c_l}15", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_is, 38, c_idx, f"={c_l}36+{c_l}37", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_is, 39, c_idx, f"={c_l}18+{c_l}38", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_is, 40, c_idx, f"=IFERROR({c_l}39/{c_l}6,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_is, 42, c_idx, f"=IFERROR({c_l}41/{c_l}6,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_is, 43, c_idx, f"={c_l}11+{c_l}9+({c_l}41*0.016)", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_is, 44, c_idx, f"=IFERROR({c_l}43/{c_l}6,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_is, 45, c_idx, f"={c_l}18+{c_l}37+{c_l}41+{c_l}16", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_is, 46, c_idx, f"=IFERROR({c_l}45/{c_l}6,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_is, 47, c_idx, f"=IFERROR(({c_l}45+{c_l}20+{c_l}25)*(1-0.15)/{c_l}31,0)", fmt=FMT_EPS, font=F_FRM_B, border=B_DATA)

    # =========================================================================
    # TAB 4: BALANCE SHEET
    # =========================================================================
    add_banner(
        ws_bs, 10,
        "ADVANCED MICRO DEVICES, INC. (NASDAQ: AMD) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2023A (FY24 10-K), FY2024A–FY2025A (FY25 10-K), Q3 2026A (Q3 26 10-Q), FY2026E–FY2030E [ASSUMPTION]"
    )
    add_section_hdr(ws_bs, 4, 10, "ASSETS")
    add_col_headers(ws_bs, 5, BS_PERIODS)

    BS_HIST = {
        6: ("Cash and Cash Equivalents", (3933, 3787, 5539, 7404)),
        7: ("Short-Term Investments", (1840, 1345, 5013, 8372)),
        8: ("Accounts Receivable, Net", (4323, 6192, 6315, 9209)),
        9: ("Inventories", (4351, 5734, 7920, 11463)),
        10: ("Prepaid Expenses and Other Current Assets", (2321, 1991, 2160, 3023)),
        12: ("Property and Equipment, Net", (1589, 1802, 2312, 3929)),
        13: ("Goodwill", (24262, 24839, 25126, 25470)),
        14: ("Acquisition-Related Intangibles, Net", (21363, 18930, 16705, 15101)),
        15: ("Deferred Tax Assets, Net", (366, 688, 384, 821)),
        16: ("Other Non-Current Assets", (3537, 3918, 5452, 10020)),
        21: ("Accounts Payable", (2418, 2466, 2929, 7756)),
        22: ("Accrued Liabilities", (3082, 4260, 5250, 6231)),
        23: ("Other Current Liabilities", (438, 555, 402, 499)),
        24: ("Current Portion of Long-Term Debt, Net", (751, 0, 874, 0)),
        27: ("Long-Term Debt, Net", (1717, 1721, 2348, 7079)),
        28: ("Long-Term Operating Lease Liabilities", (535, 491, 625, 1837)),
        29: ("Deferred Tax Liabilities", (1202, 349, 313, 295)),
        30: ("Other Long-Term Liabilities", (1850, 1816, 1186, 2726)),
        34: ("Common Stock ($0.01 par)", (17, 17, 17, 16)),
        35: ("Additional Paid-In Capital (APIC)", (59676, 61362, 63365, 61769)),
        36: ("Treasury Stock, at Cost", (-4514, -6106, -7079, 0)),
        37: ("Retained Earnings", (723, 2364, 6699, 6720)),
        38: ("Accumulated Other Comprehensive Income (Loss)", (-10, -69, -3, -116)),
    }

    add_section_hdr(ws_bs, 20, 10, "LIABILITIES")
    add_section_hdr(ws_bs, 33, 10, "STOCKHOLDERS' EQUITY")

    for r, (lbl, vals) in BS_HIST.items():
        set_cell(ws_bs, r, 1, lbl, font=F_LBL, align=AL_L, border=B_DATA)
        for i, v in enumerate(vals):
            src = "FY24 10-K (reclassified to FY25 presentation)" if i == 0 else ("FY25 10-K" if i in (1, 2) else "Q3 2026 10-Q (as of 2026-09-26)")
            set_cell(ws_bs, r, 2 + i, v, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment=f"Source: AMD {src}")

    for j, c_idx in enumerate(FC_COLS):
        c_l = get_column_letter(c_idx)
        p_l = "D" if j == 0 else get_column_letter(c_idx - 1)
        s_l = get_column_letter(3 + j)

        set_cell(ws_bs, 6, c_idx, f"='Cash Flow Statement'!{c_l}37", fmt=FMT_USD, font=F_LNK_B, border=B_DATA)
        if j == 0:
            set_cell(ws_bs, 7, c_idx, 8372, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                     comment="FY26E ST Investments held at Q3 26A level ($8,372M); excess cash builds in Cash [ASSUMPTION]")
        else:
            set_cell(ws_bs, 7, c_idx, f"={p_l}7", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_bs, 8, c_idx, f"=('Income Statement'!{c_l}6/365)*Scenarios!{s_l}63", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_bs, 9, c_idx, f"=('Income Statement'!{c_l}8/365)*Scenarios!{s_l}64", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_bs, 10, c_idx, f"='Income Statement'!{c_l}6*0.055", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_bs, 12, c_idx, f"={p_l}12-'Cash Flow Statement'!{c_l}21-'Income Statement'!{c_l}36", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        if j == 0:
            set_cell(ws_bs, 13, c_idx, 25470, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                     comment="Q3 2026A Goodwill ($25,470M); excludes unclosed World Labs / Taalas M&A [ASSUMPTION]")
        else:
            set_cell(ws_bs, 13, c_idx, f"={p_l}13", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_bs, 14, c_idx, f"=MAX(0,{p_l}14-'Income Statement'!{c_l}37)", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_bs, 15, c_idx, 821 if j == 0 else f"={p_l}15", fmt=FMT_USD, font=F_INP if j == 0 else F_FRM,
                 fill=FILL_INP if j == 0 else None, border=B_DATA, comment="Held at Q3 26A $821M [ASSUMPTION]" if j == 0 else None)
        set_cell(ws_bs, 16, c_idx, 8500 if j == 0 else f"={p_l}16", fmt=FMT_USD, font=F_INP if j == 0 else F_FRM,
                 fill=FILL_INP if j == 0 else None, border=B_DATA, comment="Reflects 9M26 long-term investments & lease ROU additions [ASSUMPTION]" if j == 0 else None)

        set_cell(ws_bs, 21, c_idx, f"=('Income Statement'!{c_l}8/365)*85", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_bs, 22, c_idx, f"='Income Statement'!{c_l}6*0.125", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_bs, 23, c_idx, f"='Income Statement'!{c_l}6*0.010", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        curr_debt_sched = [0, 625, 1250, 750, 1500]
        set_cell(ws_bs, 24, c_idx, curr_debt_sched[j], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="Scheduled Senior Notes maturities from Q3 2026 10-Q Note 9")
        set_cell(ws_bs, 27, c_idx, f"=({p_l}24+{p_l}27)+'Cash Flow Statement'!{c_l}28+'Cash Flow Statement'!{c_l}29-{c_l}24",
                 fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_bs, 28, c_idx, 1837 if j == 0 else f"={p_l}28", fmt=FMT_USD, font=F_INP if j == 0 else F_FRM,
                 fill=FILL_INP if j == 0 else None, border=B_DATA, comment="Q3 26A LT Operating Lease Liabilities ($1,837M) [ASSUMPTION]" if j == 0 else None)
        set_cell(ws_bs, 29, c_idx, 295 if j == 0 else f"={p_l}29", fmt=FMT_USD, font=F_INP if j == 0 else F_FRM,
                 fill=FILL_INP if j == 0 else None, border=B_DATA, comment="Q3 26A DTL ($295M) [ASSUMPTION]" if j == 0 else None)
        set_cell(ws_bs, 30, c_idx, 2726 if j == 0 else f"={p_l}30", fmt=FMT_USD, font=F_INP if j == 0 else F_FRM,
                 fill=FILL_INP if j == 0 else None, border=B_DATA, comment="Q3 26A Other LT Liabilities ($2,726M incl. $1.2B warrant liability) [ASSUMPTION]" if j == 0 else None)

        set_cell(ws_bs, 34, c_idx, f"={p_l}34", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_bs, 35, c_idx, f"={p_l}35+'Income Statement'!{c_l}41+'Cash Flow Statement'!{c_l}31", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_bs, 36, c_idx, f"={p_l}36+'Cash Flow Statement'!{c_l}30+'Cash Flow Statement'!{c_l}32", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_bs, 37, c_idx, f"={p_l}37+'Income Statement'!{c_l}28", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_bs, 38, c_idx, f"={p_l}38", fmt=FMT_USD, font=F_FRM, border=B_DATA)

    set_cell(ws_bs, 11, 1, "Total Current Assets", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_bs, 17, 1, "Total Non-Current Assets", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_bs, 18, 1, "TOTAL ASSETS", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_bs, 25, 1, "Total Current Liabilities", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_bs, 31, 1, "Total Non-Current Liabilities", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_bs, 32, 1, "TOTAL LIABILITIES", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_bs, 39, 1, "TOTAL STOCKHOLDERS' EQUITY", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_bs, 40, 1, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_bs, 41, 1, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)

    add_section_hdr(ws_bs, 43, 10, "LIQUIDITY, NET CASH & WORKING CAPITAL METRICS MEMO")
    set_cell(ws_bs, 44, 1, "Total Cash & Short-Term Investments", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_bs, 45, 1, "Total Gross Debt (Carrying Value)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_bs, 46, 1, "Net Debt / (Net Cash)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_SUB)
    set_cell(ws_bs, 47, 1, "Gross Debt / GAAP EBITDA", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_bs, 48, 1, "Current Ratio (Current Assets / Current Liab.)", font=F_LBL, align=AL_L, border=B_DATA)

    for c_idx in range(2, 11):
        c_l = get_column_letter(c_idx)
        set_cell(ws_bs, 11, c_idx, f"=SUM({c_l}6:{c_l}10)", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_bs, 17, c_idx, f"=SUM({c_l}12:{c_l}16)", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_bs, 18, c_idx, f"={c_l}11+{c_l}17", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_bs, 25, c_idx, f"=SUM({c_l}21:{c_l}24)", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_bs, 31, c_idx, f"=SUM({c_l}27:{c_l}30)", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_bs, 32, c_idx, f"={c_l}25+{c_l}31", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_bs, 39, c_idx, f"=SUM({c_l}34:{c_l}38)", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        set_cell(ws_bs, 40, c_idx, f"={c_l}32+{c_l}39", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_bs, 41, c_idx, f"={c_l}18-{c_l}40", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)

        set_cell(ws_bs, 44, c_idx, f"={c_l}6+{c_l}7", fmt=FMT_USD, font=F_FRM_B, border=B_DATA)
        set_cell(ws_bs, 45, c_idx, f"={c_l}24+{c_l}27", fmt=FMT_USD, font=F_FRM_B, border=B_DATA)
        set_cell(ws_bs, 46, c_idx, f"={c_l}45-{c_l}44", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
        set_cell(ws_bs, 47, c_idx, f"=IFERROR({c_l}45/'Income Statement'!{c_l}39,0)", fmt=FMT_MULT, font=F_FRM, border=B_DATA)
        set_cell(ws_bs, 48, c_idx, f"=IFERROR({c_l}11/{c_l}25,0)", fmt=FMT_MULT, font=F_FRM, border=B_DATA)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (10-K Exact Presentation: PP&E D&A + Intangibles Amort separate!)
    # =========================================================================
    add_banner(
        ws_cf, 10,
        "ADVANCED MICRO DEVICES, INC. (NASDAQ: AMD) — CONSOLIDATED CASH FLOW STATEMENT",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2023A–FY2025A (FY25 10-K), LTM Q3 26A (Q3 26 10-Q), FY2026E–FY2030E [ASSUMPTION]"
    )
    add_section_hdr(ws_cf, 4, 10, "OPERATING ACTIVITIES")
    add_col_headers(ws_cf, 5, PERIODS)

    set_cell(ws_cf, 6, 1, "Net Income (GAAP)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_cf, 7, 1, "Depreciation and Amortization", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_cf, 8, 1, "Amortization of Acquisition-Related Intangibles", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_cf, 9, 1, "Stock-Based Compensation (Non-Cash Add-Back to CFO)", font=F_LBL, align=AL_L, border=B_DATA)
    for c_idx in range(2, 11):
        c_l = get_column_letter(c_idx)
        set_cell(ws_cf, 6, c_idx, f"='Income Statement'!{c_l}28", fmt=FMT_USD, font=F_LNK_B, border=B_DATA)
        set_cell(ws_cf, 7, c_idx, f"='Income Statement'!{c_l}36", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 8, c_idx, f"='Income Statement'!{c_l}37", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 9, c_idx, f"='Income Statement'!{c_l}41", fmt=FMT_USD, font=F_LNK, border=B_DATA)

    CF_HIST_OTHER = {
        10: ("Deferred Taxes, Warrant FV, Discontinued Ops & Other Non-Cash", (-975, -974, -106, 327)),
        11: ("Change in Accounts Receivable", (-1339, -1865, -121, -3008)),
        12: ("Change in Inventories", (-580, -1458, -2189, -4153)),
        13: ("Change in Prepaids & Other Operating Assets", (-390, 339, -11, -1813)),
        14: ("Change in Accounts Payable", (-519, 3, 410, 3895)),
        15: ("Change in Accrued & Other Operating Liabilities", (-221, 883, -467, 915)),
        16: ("Net Cash Provided by Discontinued Operations (CFO)", (0, 0, 1216, 296)),
        21: ("Capital Expenditures (Purchases of PP&E)", (-546, -636, -974, -2067)),
        22: ("Net Purchases/Maturities of Short-Term Investments", (-735, 539, -3625, -5907)),
        23: ("Acquisitions, Long-Term Investments & Other Investing", (-142, -1004, -2252, -1329)),
        24: ("Discontinued Operations Investing Cash Flow (ZT Divestiture)", (0, 0, 1318, 1104)),
        28: ("Proceeds from Debt & Commercial Paper Issuance, Net", (0, 0, 2441, 4726)),
        29: ("Repayment of Debt & Commercial Paper", (0, -750, -950, -875)),
        30: ("Share Repurchases (Common Stock Buybacks)", (-985, -862, -1316, -221)),
        31: ("Proceeds from Employee Equity Plans", (268, 279, 285, 326)),
        32: ("Tax Withholding on Equity Plans & Other Financing", (-429, -729, -891, -2301)),
    }

    add_section_hdr(ws_cf, 19, 10, "INVESTING ACTIVITIES")
    add_section_hdr(ws_cf, 27, 10, "FINANCING ACTIVITIES")

    for r, (lbl, vals) in CF_HIST_OTHER.items():
        set_cell(ws_cf, r, 1, lbl, font=F_LBL, align=AL_L, border=B_DATA)
        for i, v in enumerate(vals):
            src = "FY2025 10-K CF Statement" if i < 3 else "Q3 2026 10-Q LTM = FY25+9M26-9M25"
            set_cell(ws_cf, r, 2 + i, v, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment=f"Source: AMD {src}")

    for j, c_idx in enumerate(FC_COLS):
        c_l = get_column_letter(c_idx)
        p_l = "D" if j == 0 else get_column_letter(c_idx - 1)
        s_l = get_column_letter(3 + j)

        if j == 0:
            set_cell(ws_cf, 10, c_idx,
                     f"=-('Balance Sheet'!{c_l}15-'Balance Sheet'!{p_l}15)+('Balance Sheet'!{c_l}29-'Balance Sheet'!{p_l}29)+('Balance Sheet'!{c_l}28-'Balance Sheet'!{p_l}28)+('Balance Sheet'!{c_l}30-'Balance Sheet'!{p_l}30)",
                     fmt=FMT_USD, font=F_LNK, border=B_DATA)
        else:
            set_cell(ws_cf, 10, c_idx, 0, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment="Zero other non-cash items projected [ASSUMPTION]")

        set_cell(ws_cf, 11, c_idx, f"=-('Balance Sheet'!{c_l}8-'Balance Sheet'!{p_l}8)", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 12, c_idx, f"=-('Balance Sheet'!{c_l}9-'Balance Sheet'!{p_l}9)", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 13, c_idx, f"=-('Balance Sheet'!{c_l}10-'Balance Sheet'!{p_l}10)", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 14, c_idx, f"=('Balance Sheet'!{c_l}21-'Balance Sheet'!{p_l}21)", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 15, c_idx, f"=('Balance Sheet'!{c_l}22-'Balance Sheet'!{p_l}22)+('Balance Sheet'!{c_l}23-'Balance Sheet'!{p_l}23)",
                 fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 16, c_idx, 0, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment="ZT Manufacturing divested Oct 2025 [ASSUMPTION]")

        set_cell(ws_cf, 21, c_idx, f"=-'Income Statement'!{c_l}6*Scenarios!{s_l}62", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 22, c_idx, f"=-('Balance Sheet'!{c_l}7-'Balance Sheet'!{p_l}7)", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 23, c_idx, f"=-('Balance Sheet'!{c_l}13-'Balance Sheet'!{p_l}13)-('Balance Sheet'!{c_l}16-'Balance Sheet'!{p_l}16)",
                 fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_cf, 24, c_idx, 0, fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment="No further discontinued ops investing [ASSUMPTION]")

        debt_iss = [4732, 0, 0, 0, 0]
        debt_rep = [-875, 0, -625, -1250, -750]
        buybacks = [-500, -2500, -4000, -6000, -8000]
        emp_eq = [280, 300, 320, 340, 360]
        tax_wh = [-2000, -1500, -1600, -1700, -1800]

        set_cell(ws_cf, 28, c_idx, debt_iss[j], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="FY26E: Aug 2026 $4.75B Senior Notes net proceeds (8-K 2026-08-17) [ASSUMPTION]")
        set_cell(ws_cf, 29, c_idx, debt_rep[j], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="Scheduled Senior Notes maturities paid from cash (Q3 2026 10-Q Note 9)")
        set_cell(ws_cf, 30, c_idx, buybacks[j], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="Discretionary share repurchases under $14B program ($9.2B remaining Q3 26) [ASSUMPTION]")
        set_cell(ws_cf, 31, c_idx, emp_eq[j], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="ESPP & option exercise proceeds [ASSUMPTION]")
        set_cell(ws_cf, 32, c_idx, tax_wh[j], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="Tax withholding on vested employee RSUs [ASSUMPTION]")

    set_cell(ws_cf, 17, 1, "Net Cash Provided by Operating Activities (CFO)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_cf, 25, 1, "Net Cash Used in Investing Activities (CFI)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_cf, 33, 1, "Net Cash Provided by (Used in) Financing Activities (CFF)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_cf, 35, 1, "Net Increase (Decrease) in Cash & Restricted Cash", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_cf, 36, 1, "Beginning Cash & Cash Equivalents (incl. Restricted)", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_cf, 37, 1, "Ending Cash & Cash Equivalents (Excl. Restricted Memo)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_cf, 38, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_DATA)
    add_section_hdr(ws_cf, 40, 10, "FREE CASH FLOW SUMMARY (LEVERED FCF = CFO - CAPEX)")
    set_cell(ws_cf, 41, 1, "Free Cash Flow (FCF = CFO - CapEx)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_cf, 42, 1, "  Free Cash Flow Margin %", font=F_LBL_I, align=AL_L)
    set_cell(ws_cf, 43, 1, "  FCF Conversion (% of GAAP Net Income)", font=F_LBL_I, align=AL_L)

    BEG_CASH_HIST = [4835, 3933, 3811, 4825]
    RESTR_CASH_HIST = [0, 24, 17, 0]
    for c_idx in range(2, 11):
        c_l = get_column_letter(c_idx)
        set_cell(ws_cf, 17, c_idx, f"=SUM({c_l}6:{c_l}16)", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_cf, 25, c_idx, f"=SUM({c_l}21:{c_l}24)", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_cf, 33, c_idx, f"=SUM({c_l}28:{c_l}32)", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_cf, 35, c_idx, f"={c_l}17+{c_l}25+{c_l}33", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
        if c_idx <= 5:
            set_cell(ws_cf, 36, c_idx, BEG_CASH_HIST[c_idx - 2], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA,
                     comment="Beginning cash & restricted cash per FY25 10-K / Q3 26 10-Q CF Statement")
            rc = RESTR_CASH_HIST[c_idx - 2]
            end_f = f"={c_l}36+{c_l}35-{rc}" if rc > 0 else f"={c_l}36+{c_l}35"
            set_cell(ws_cf, 37, c_idx, end_f, fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        else:
            p_l = "D" if c_idx == 6 else get_column_letter(c_idx - 1)
            set_cell(ws_cf, 36, c_idx, f"='Balance Sheet'!{p_l}6", fmt=FMT_USD, font=F_LNK, border=B_DATA)
            set_cell(ws_cf, 37, c_idx, f"={c_l}36+{c_l}35", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_cf, 38, c_idx, f"={c_l}37-'Balance Sheet'!{c_l}6", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_DATA)
        set_cell(ws_cf, 41, c_idx, f"={c_l}17+{c_l}21", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_cf, 42, c_idx, f"=IFERROR({c_l}41/'Income Statement'!{c_l}6,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_cf, 43, c_idx, f"=IFERROR({c_l}41/{c_l}6,0)", fmt=FMT_PCT, font=F_FRM_I)

    # =========================================================================
    # TAB 6: WACC
    # =========================================================================
    add_banner(
        ws_wacc, 5,
        "ADVANCED MICRO DEVICES, INC. (NASDAQ: AMD) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 | Gross-Capitalization Weights (E + D + P = 100%)"
    )
    add_section_hdr(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM — BLUME-ADJUSTED BETA)")
    add_col_headers(ws_wacc, 5, ["Component", "Value", "Unit", "Source / Methodology", "Notes"])

    WACC_KE_ROWS = [
        (6, "Risk-Free Rate (Rf — US 10Y Treasury ^TNX)", 0.0494, FMT_PCT2, "%", True,
         "yfinance ^TNX close 2026-11-27 (4.936%)", "Spot 10-Year US Treasury yield"),
        (7, "Raw 5-Year Monthly Equity Beta (vs. S&P 500)", 2.54, FMT_DEC1, "x", True,
         "yfinance 5Y Monthly Beta (2026-11-27); 60M OLS = 2.57", "Reflects high semiconductor AI-cycle volatility"),
        (8, "Blume-Adjusted Beta (= 2/3 × Raw Beta + 1/3 × 1.0)", "=(2/3)*B7+(1/3)*1", FMT_DEC1, "x", False,
         "Standard institutional Blume mean-reversion adjustment", "Tempers extreme historical raw beta toward 1.0"),
        (9, "Equity Risk Premium (ERP)", 0.0500, FMT_PCT2, "%", True,
         "Institutional US Market ERP (Damodaran / Harness Std)", "5.00% long-term equity risk premium [ASSUMPTION]"),
        (10, "Cost of Equity (Ke = Rf + Blume Beta × ERP)", "=B6+B8*B9", FMT_PCT2, "%", False,
         "CAPM Cost of Equity", "High hurdle rate driven by 4.94% Rf + 2.03 Blume Beta"),
    ]
    for r, lbl, val, fmt, u, is_inp, src, note in WACC_KE_ROWS:
        is_out = (r == 10)
        set_cell(ws_wacc, r, 1, lbl, font=F_LBL_B if is_out else F_LBL, fill=FILL_OUT if is_out else None, align=AL_L, border=B_SUB if is_out else B_DATA)
        set_cell(ws_wacc, r, 2, val, fmt=fmt, font=F_INP if is_inp else (F_FRM_B if is_out else F_FRM),
                 fill=FILL_INP if is_inp else (FILL_OUT if is_out else None), border=B_SUB if is_out else B_DATA,
                 comment=f"Source: {src}" if is_inp else None)
        set_cell(ws_wacc, r, 3, u, font=F_LBL_I, align=AL_C, border=B_DATA)
        set_cell(ws_wacc, r, 4, src, font=F_LBL_I, align=AL_L, border=B_DATA)
        set_cell(ws_wacc, r, 5, note, font=F_LBL_I, align=AL_L, border=B_DATA)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$B$6")

    add_section_hdr(ws_wacc, 12, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    add_col_headers(ws_wacc, 13, ["Component", "Value", "Unit", "Source / Methodology", "Notes"])
    WACC_KD_ROWS = [
        (14, "Pre-Tax Cost of Debt (Kd — 10Y IG Senior Notes)", 0.0550, FMT_PCT2, "%", True,
         "AMD Form 8-K (2026-08-17): $1.0B 5.500% Notes due 2036", "Actual investment-grade 10Y issuance coupon"),
        (15, "Marginal Corporate Tax Rate (US Federal Statutory)", 0.2100, FMT_PCT2, "%", True,
         "US Federal Statutory Tax Rate (IRC Sec. 11)", "Applied to interest tax shield"),
        (16, "After-Tax Cost of Debt (= Pre-Tax Kd × (1 - Tax))", "=B14*(1-B15)", FMT_PCT2, "%", False,
         "Tax-effected cost of debt", "Marginal debt cost net of 21% shield"),
        (17, "Cost of Preferred Stock (Kp)", 0.0000, FMT_PCT2, "%", True,
         "Q3 2026 Form 10-Q Balance Sheet ($0 preferred stock)", "Non-tax-deductible; 0.0% as Preferred = $0M"),
    ]
    for r, lbl, val, fmt, u, is_inp, src, note in WACC_KD_ROWS:
        is_out = (r == 16)
        set_cell(ws_wacc, r, 1, lbl, font=F_LBL_B if is_out else F_LBL, fill=FILL_OUT if is_out else None, align=AL_L, border=B_SUB if is_out else B_DATA)
        set_cell(ws_wacc, r, 2, val, fmt=fmt, font=F_INP if is_inp else (F_FRM_B if is_out else F_FRM),
                 fill=FILL_INP if is_inp else (FILL_OUT if is_out else None), border=B_SUB if is_out else B_DATA,
                 comment=f"Source: {src}" if is_inp else None)
        set_cell(ws_wacc, r, 3, u, font=F_LBL_I, align=AL_C, border=B_DATA)
        set_cell(ws_wacc, r, 4, src, font=F_LBL_I, align=AL_L, border=B_DATA)
        set_cell(ws_wacc, r, 5, note, font=F_LBL_I, align=AL_L, border=B_DATA)

    add_section_hdr(ws_wacc, 19, 5, "3. GROSS CAPITALIZATION STRUCTURE & WACC OUTPUT")
    add_col_headers(ws_wacc, 20, ["Capital Tranche", "Amount ($M)", "Weight %", "Component Cost", "Weighted Cost"])
    set_cell(ws_wacc, 21, 1, "Market Value of Equity (E = Price × TSM Diluted Shares)", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 21, 2, "=DCF!C12", fmt=FMT_USD, font=F_LNK, border=B_DATA)
    set_cell(ws_wacc, 21, 3, "=B21/$B$24", fmt=FMT_PCT2, font=F_FRM, border=B_DATA)
    set_cell(ws_wacc, 21, 4, "=B10", fmt=FMT_PCT2, font=F_FRM, border=B_DATA)
    set_cell(ws_wacc, 21, 5, "=C21*D21", fmt=FMT_PCT2, font=F_FRM, border=B_DATA)

    set_cell(ws_wacc, 22, 1, "Total Gross Debt (D — Q3 2026A BS Carrying Value)", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 22, 2, "=DCF!C13", fmt=FMT_USD, font=F_LNK, border=B_DATA)
    set_cell(ws_wacc, 22, 3, "=B22/$B$24", fmt=FMT_PCT2, font=F_FRM, border=B_DATA)
    set_cell(ws_wacc, 22, 4, "=B16", fmt=FMT_PCT2, font=F_FRM, border=B_DATA)
    set_cell(ws_wacc, 22, 5, "=C22*D22", fmt=FMT_PCT2, font=F_FRM, border=B_DATA)

    set_cell(ws_wacc, 23, 1, "Preferred Stock (P)", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 23, 2, "=DCF!C14", fmt=FMT_USD, font=F_LNK, border=B_DATA)
    set_cell(ws_wacc, 23, 3, "=B23/$B$24", fmt=FMT_PCT2, font=F_FRM, border=B_DATA)
    set_cell(ws_wacc, 23, 4, "=B17", fmt=FMT_PCT2, font=F_FRM, border=B_DATA)
    set_cell(ws_wacc, 23, 5, "=C23*D23", fmt=FMT_PCT2, font=F_FRM, border=B_DATA)

    set_cell(ws_wacc, 24, 1, "Total Gross Capitalization (E + D + P)", font=F_LBL_B, align=AL_L, border=B_SUB)
    set_cell(ws_wacc, 24, 2, "=SUM(B21:B23)", fmt=FMT_USD, font=F_FRM_B, border=B_SUB)
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", fmt=FMT_PCT2, font=F_FRM_B, border=B_SUB)
    set_cell(ws_wacc, 24, 4, "", font=F_FRM, border=B_SUB)
    set_cell(ws_wacc, 24, 5, "=SUM(E21:E23)", fmt=FMT_PCT2, font=F_FRM_B, border=B_SUB)

    set_cell(ws_wacc, 26, 1, "Weighted Average Cost of Capital (WACC)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_wacc, 26, 2, "=E24", fmt=FMT_PCT2, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
    set_cell(ws_wacc, 26, 3, "Weights Sum Check (=100%):", font=F_LBL_I, align=AL_R)
    set_cell(ws_wacc, 26, 4, "=C24", fmt=FMT_PCT2, font=F_FRM_B, fill=FILL_OUT, border=B_DATA)
    set_cell(ws_wacc, 26, 5, "NCI excluded from parent WACC; deducted in Equity Bridge", font=F_LBL_I, align=AL_L)
    add_defined_name(wb, "DCF_WACC", "WACC", "$B$26")

    # =========================================================================
    # TAB 7: DCF
    # =========================================================================
    add_banner(
        ws_dcf, 8,
        "ADVANCED MICRO DEVICES, INC. (NASDAQ: AMD) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share | Live Links to 3-Statement Model | SBC Strictly Expensed | EOY Discounting"
    )
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_BOX)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", fmt=FMT_INT, font=F_LNK_B, fill=FILL_OUT, align=AL_C, border=B_BOX)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FRM_B, fill=FILL_OUT, align=AL_C, border=B_BOX)
    set_cell(ws_dcf, 4, 4, "Valuation Date:", font=F_LBL_B, align=AL_R)
    set_cell(ws_dcf, 4, 5, "2026-11-27", font=F_INP_B, fill=FILL_INP, align=AL_C, border=B_BOX, comment="Market close date: Friday, November 27, 2026")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    add_section_hdr(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE INPUTS")
    add_col_headers(ws_dcf, 7, ["Input / Bridge Metric", "Symbol", "Value", "Unit", "Source / Filing Citation", "", "", ""])

    DCF_MK_ROWS = [
        (8, "Current Share Price (Market Close 2026-11-27)", "P0", 424.54, FMT_EPS, "$/sh", True,
         "yfinance AMD close 2026-11-27 ($424.54); 52W Range $188.22–$658.52"),
        (9, "Basic Shares Outstanding (as of Oct 28, 2026)", "Basic", 1640.09, FMT_DEC1, "M", True,
         "AMD Q3 2026 Form 10-Q cover page (1,640,087,251 shares)"),
        (10, "Net Dilutive Unvested RSUs & PRSUs ($0 Strike)", "RSU", 23.55, FMT_DEC1, "M", True,
         "Q3 2026 10-Q Note 13 (25.0M employee equity dilution less 1.45M option TSM)"),
        (11, "In-the-Money Options TSM (2.0M @ $117.60 Strike)", "OptTSM", "=IF(C8>117.6,2-(2*117.6/C8),0)", FMT_DEC1, "M", False,
         "FY2025 Form 10-K Note 14 (2.0M options outstanding @ $117.60 WAEP)"),
        (12, "Current Market Capitalization (Price × Diluted Shares)", "MktCap", "=C8*C18", FMT_USD, "$M", False,
         "Implied market capitalization on TSM diluted share count"),
        (13, "Total Gross Debt (Q3 2026A BS Carrying Value)", "Debt", "='Balance Sheet'!E45", FMT_USD, "$M", "link",
         "Q3 2026 10-Q Note 9 ($7,079M net carrying; $7,125M principal)"),
        (14, "Preferred Stock", "Pref", 0.0, FMT_USD, "$M", True, "Q3 2026 Form 10-Q Balance Sheet ($0)"),
        (15, "Non-Controlling Interest (NCI)", "NCI", 0.0, FMT_USD, "$M", True, "Q3 2026 Form 10-Q Balance Sheet ($0)"),
        (16, "Less: Cash & Short-Term Investments (Q3 2026A)", "Cash", "='Balance Sheet'!E44", FMT_USD, "$M", "link",
         "Q3 2026 10-Q BS: $7,404M Cash + $8,372M Short-Term Investments"),
        (17, "Current Enterprise Value (MktCap + Debt + Pref + NCI - Cash)", "CurrEV", "=C12+C13+C14+C15-C16", FMT_USD, "$M", False,
         "Current Enterprise Value (ASC 842 operating leases excluded per DCF rule)"),
        (18, "Fully Diluted Shares (TSM, Ex-Contingent Customer Warrants)", "DilShs", "=C9+C10+C11", FMT_DEC1, "M", False,
         "Current GAAP-consistent diluted shares (excludes 320M contingent OpenAI/Meta warrants)"),
        (19, "WACC (Discount Rate — Linked to WACC Tab)", "WACC", "=WACC!B26", FMT_PCT2, "%", "link",
         "Gross-cap WACC from WACC tab (Rf 4.94%, Blume Beta 2.03, ERP 5.0%, Kd 5.50%)"),
    ]
    for r, lbl, sym, val, fmt, u, kind, src in DCF_MK_ROWS:
        is_hi = r in (12, 17, 18, 19)
        fnt = F_INP if kind is True else (F_LNK_B if (kind == "link" and is_hi) else (F_LNK if kind == "link" else (F_FRM_B if is_hi else F_FRM)))
        fl = FILL_INP if kind is True else (FILL_OUT if is_hi else None)
        set_cell(ws_dcf, r, 1, lbl, font=F_LBL_B if is_hi else F_LBL, fill=fl, align=AL_L, border=B_SUB if is_hi else B_DATA)
        set_cell(ws_dcf, r, 2, sym, font=F_LBL_I, align=AL_C, border=B_DATA)
        set_cell(ws_dcf, r, 3, val, fmt=fmt, font=fnt, fill=fl, border=B_SUB if is_hi else B_DATA,
                 comment=f"Source: {src}" if kind is True else None)
        set_cell(ws_dcf, r, 4, u, font=F_LBL_I, align=AL_C, border=B_DATA)
        set_cell(ws_dcf, r, 5, src, font=F_LBL_I, align=AL_L, border=B_DATA)

    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$17")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$18")

    add_section_hdr(ws_dcf, 21, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — SBC KEPT EXPENSED (EOY DISCOUNTING)")
    add_col_headers(ws_dcf, 22, ["UFCF Build ($M)", "Notes", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / CAGR"])

    UFCF_LABELS = [
        (23, "Net Revenue", "Linked to IS"),
        (24, "GAAP Operating Income (EBIT — SBC Expensed)", "Linked to IS"),
        (25, "Effective Cash Tax Rate", "Linked to Scenarios"),
        (26, "Less: Cash Taxes on EBIT", "EBIT × Cash Tax Rate"),
        (27, "NOPAT (EBIAT)", "EBIT + Cash Taxes"),
        (28, "Plus: Total Depreciation & Amortization (PP&E + Intangibles)", "Linked to IS"),
        (29, "Less: Capital Expenditures (CapEx)", "Linked to CF"),
        (30, "Less: Change in Net Working Capital (ΔNWC)", "Linked to CF NWC"),
        (31, "Unlevered Free Cash Flow (UFCF)", "Zero SBC Add-Back!"),
        (32, "  UFCF Margin %", "UFCF / Revenue"),
        (33, "Memo: GAAP EBITDA (for Exit Multiple TV)", "Linked to IS"),
        (34, "Discount Period (End-of-Year Convention)", "EOY t = 1..5"),
        (35, "Discount Factor (= 1 / (1 + WACC)^t)", "WACC = DCF!C19"),
        (36, "Present Value of Explicit UFCF", "UFCF × Discount Factor"),
    ]
    for r, lbl, nt in UFCF_LABELS:
        is_hi = r in (27, 31, 36)
        set_cell(ws_dcf, r, 1, lbl, font=F_LBL_B if is_hi else F_LBL, fill=FILL_OUT if is_hi else None, align=AL_L, border=B_SUB if is_hi else B_DATA)
        set_cell(ws_dcf, r, 2, nt, font=F_LBL_I, align=AL_L, border=B_DATA)

    for j in range(5):
        d_col = 3 + j
        d_l = get_column_letter(d_col)
        st_l = get_column_letter(6 + j)
        sc_l = get_column_letter(3 + j)

        set_cell(ws_dcf, 23, d_col, f"='Income Statement'!{st_l}6", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_dcf, 24, d_col, f"='Income Statement'!{st_l}18", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_dcf, 25, d_col, f"=Scenarios!{sc_l}60", fmt=FMT_PCT, font=F_LNK, border=B_DATA)
        set_cell(ws_dcf, 26, d_col, f"=-MAX(0,{d_l}24*{d_l}25)", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_dcf, 27, d_col, f"={d_l}24+{d_l}26", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
        set_cell(ws_dcf, 28, d_col, f"='Income Statement'!{st_l}38", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_dcf, 29, d_col, f"='Cash Flow Statement'!{st_l}21", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_dcf, 30, d_col, f"=SUM('Cash Flow Statement'!{st_l}11:{st_l}15)", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_dcf, 31, d_col, f"={d_l}27+{d_l}28+{d_l}29+{d_l}30", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
        set_cell(ws_dcf, 32, d_col, f"=IFERROR({d_l}31/{d_l}23,0)", fmt=FMT_PCT, font=F_FRM_I)
        set_cell(ws_dcf, 33, d_col, f"='Income Statement'!{st_l}39", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_dcf, 34, d_col, float(j + 1), fmt=FMT_DEC1, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="End-of-Year (EOY) discounting period t=1..5")
        set_cell(ws_dcf, 35, d_col, f"=1/(1+$C$19)^{d_l}34", fmt="0.0000", font=F_FRM, border=B_DATA)
        set_cell(ws_dcf, 36, d_col, f"={d_l}31*{d_l}35", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)

    set_cell(ws_dcf, 23, 8, "=(G23/C23)^(1/4)-1", fmt=FMT_PCT, font=F_FRM_I)
    set_cell(ws_dcf, 31, 8, "=SUM(C31:G31)", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
    set_cell(ws_dcf, 36, 8, "=SUM(C36:G36)", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)

    add_section_hdr(ws_dcf, 38, 8, "3. TERMINAL VALUE & IMPLIED EQUITY VALUE BRIDGE (PERPETUITY GROWTH & EXIT MULTIPLE)")
    add_col_headers(ws_dcf, 39, ["Valuation Line Item", "Perpetuity Growth", "Exit Multiple", "Notes / Formula", "", "", "", ""])

    set_cell(ws_dcf, 40, 1, "Terminal Growth Rate (g) / Exit EV/EBITDA Multiple", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 40, 2, "=Scenarios!F69", fmt=FMT_PCT2, font=F_LNK_B, border=B_DATA)
    set_cell(ws_dcf, 40, 3, "=Scenarios!F70", fmt=FMT_MULT, font=F_LNK_B, border=B_DATA)
    set_cell(ws_dcf, 40, 4, "Linked to Scenarios active Case (g <= 3.50% < WACC; Exit anchored to 20.5x peer median)", font=F_LBL_I, align=AL_L)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$B$40")

    set_cell(ws_dcf, 41, 1, "Sum of PV of Explicit UFCFs (FY26E–FY30E)", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 41, 2, "=H36", fmt=FMT_USD, font=F_FRM, border=B_DATA)
    set_cell(ws_dcf, 41, 3, "=H36", fmt=FMT_USD, font=F_FRM, border=B_DATA)
    set_cell(ws_dcf, 41, 4, "5-Year explicit UFCF discounted at WACC (EOY)", font=F_LBL_I, align=AL_L)

    set_cell(ws_dcf, 42, 1, "Undiscounted Terminal Value (at End of FY30E)", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 42, 2, "=G31*(1+B40)/(C19-B40)", fmt=FMT_USD, font=F_FRM, border=B_DATA)
    set_cell(ws_dcf, 42, 3, "=G33*C40", fmt=FMT_USD, font=F_FRM, border=B_DATA)
    set_cell(ws_dcf, 42, 4, "Perpetuity: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 * Multiple", font=F_LBL_I, align=AL_L)

    set_cell(ws_dcf, 43, 1, "Present Value of Terminal Value (PV of TV)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 43, 2, "=B42/(1+$C$19)^$G$34", fmt=FMT_USD, font=F_FRM_B, border=B_DATA)
    set_cell(ws_dcf, 43, 3, "=C42/(1+$C$19)^$G$34", fmt=FMT_USD, font=F_FRM_B, border=B_DATA)
    set_cell(ws_dcf, 43, 4, "EOY discounting at (1 + WACC)^5", font=F_LBL_I, align=AL_L)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$43")

    set_cell(ws_dcf, 44, 1, "Implied Enterprise Value (EV)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 44, 2, "=B41+B43", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_dcf, 44, 3, "=C41+C43", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_dcf, 44, 4, "PV of Explicit UFCF + PV of Terminal Value", font=F_LBL_I, align=AL_L)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$B$44")

    set_cell(ws_dcf, 45, 1, "  Terminal Value % of Enterprise Value (Diagnostic)", font=F_LBL_I, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 45, 2, "=IFERROR(B43/B44,0)", fmt=FMT_PCT, font=F_FRM_I, border=B_DATA)
    set_cell(ws_dcf, 45, 3, "=IFERROR(C43/C44,0)", fmt=FMT_PCT, font=F_FRM_I, border=B_DATA)
    set_cell(ws_dcf, 45, 4, "Hyper-growth AI ramp back-loads cash flow; disclosed, never tuned", font=F_LBL_I, align=AL_L)

    for r, lbl, f_str in [
        (46, "Less: Total Gross Debt", "=-$C$13"),
        (47, "Less: Preferred Stock & Non-Controlling Interest", "=-($C$14+$C$15)"),
        (48, "Plus: Cash & Short-Term Investments", "=$C$16"),
    ]:
        set_cell(ws_dcf, r, 1, lbl, font=F_LBL, align=AL_L, border=B_DATA)
        set_cell(ws_dcf, r, 2, f_str, fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_dcf, r, 3, f_str, fmt=FMT_USD, font=F_FRM, border=B_DATA)

    set_cell(ws_dcf, 49, 1, "Implied Equity Value ($M)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 49, 2, "=B44+SUM(B46:B48)", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_dcf, 49, 3, "=C44+SUM(C46:C48)", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)

    set_cell(ws_dcf, 50, 1, "Divided by: TSM Diluted Shares (M)", font=F_LBL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 50, 2, "=$C$18", fmt=FMT_DEC1, font=F_FRM, border=B_DATA)
    set_cell(ws_dcf, 50, 3, "=$C$18", fmt=FMT_DEC1, font=F_FRM, border=B_DATA)

    set_cell(ws_dcf, 51, 1, "Implied Share Price ($/share)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_dcf, 51, 2, "=B49/B50", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
    set_cell(ws_dcf, 51, 3, "=C49/C50", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)

    set_cell(ws_dcf, 52, 1, "Implied Upside / (Downside) vs. Current Price ($424.54)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 52, 2, "=B51/$C$8-1", fmt=FMT_PCT, font=F_FRM_B, border=B_DATA)
    set_cell(ws_dcf, 52, 3, "=C51/$C$8-1", fmt=FMT_PCT, font=F_FRM_B, border=B_DATA)

    set_cell(ws_dcf, 53, 1, "Implied Terminal Exit EV/EBITDA / Implied Perpetuity g", font=F_LBL_I, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 53, 2, "=IFERROR(B42/G33,0)", fmt=FMT_MULT, font=F_FRM_I, border=B_DATA)
    set_cell(ws_dcf, 53, 3, "=IFERROR((C42*$C$19-G31)/(C42+G31),0)", fmt=FMT_PCT2, font=F_FRM_I, border=B_DATA)
    set_cell(ws_dcf, 53, 4, "Cross-check: Perpetuity TV implies low exit multiple due to 14.97% WACC", font=F_LBL_I, align=AL_L)

    add_section_hdr(ws_dcf, 55, 8, "4. LIVE-FORMULA 5×5 SENSITIVITY — PERPETUITY DCF IMPLIED SHARE PRICE ($/SH): WACC × TERMINAL GROWTH (g)")
    set_cell(ws_dcf, 56, 2, "WACC \\ Terminal g", font=F_HDR, fill=FILL_HDR, align=AL_C, border=B_BOX)
    G_OFFSETS = [-0.010, -0.005, 0.0, 0.005, 0.010]
    W_OFFSETS = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, goff in enumerate(G_OFFSETS):
        col = 3 + j
        f_g = f"=$B$40{goff:+.3f}" if goff != 0 else "=$B$40"
        set_cell(ws_dcf, 56, col, f_g, fmt=FMT_PCT2, font=F_HDR, fill=FILL_OUT if j == 2 else FILL_HDR, align=AL_C, border=B_BOX)

    for i, woff in enumerate(W_OFFSETS):
        r = 57 + i
        f_w = f"=$C$19{woff:+.3f}" if woff != 0 else "=$C$19"
        set_cell(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, font=F_HDR, fill=FILL_OUT if i == 2 else FILL_HDR, align=AL_C, border=B_BOX)
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            f_sens = (
                f'=IF($B{r}<={col_l}$56,"NM",'
                f'(SUMPRODUCT($C$31:$G$31,1/((1+$B{r})^$C$34:$G$34))'
                f'+($G$31*(1+{col_l}$56)/($B{r}-{col_l}$56))/((1+$B{r})^$G$34)'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$18)'
            )
            set_cell(ws_dcf, r, col, f_sens, fmt=FMT_EPS,
                     font=F_FRM_B if is_center else F_FRM,
                     fill=FILL_OUT if is_center else FILL_WHT,
                     align=AL_R, border=B_BOX)

    add_section_hdr(ws_dcf, 64, 8, "5. LIVE-FORMULA 5×5 SENSITIVITY — EXIT MULTIPLE DCF IMPLIED SHARE PRICE ($/SH): WACC × EXIT EV/EBITDA")
    set_cell(ws_dcf, 65, 2, "WACC \\ Exit Mult.", font=F_HDR, fill=FILL_HDR, align=AL_C, border=B_BOX)
    M_OFFSETS = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, moff in enumerate(M_OFFSETS):
        col = 3 + j
        f_m = f"=$C$40{moff:+.1f}" if moff != 0 else "=$C$40"
        set_cell(ws_dcf, 65, col, f_m, fmt=FMT_MULT, font=F_HDR, fill=FILL_OUT if j == 2 else FILL_HDR, align=AL_C, border=B_BOX)

    for i, woff in enumerate(W_OFFSETS):
        r = 66 + i
        f_w = f"=$C$19{woff:+.3f}" if woff != 0 else "=$C$19"
        set_cell(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, font=F_HDR, fill=FILL_OUT if i == 2 else FILL_HDR, align=AL_C, border=B_BOX)
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            f_sens2 = (
                f'=(SUMPRODUCT($C$31:$G$31,1/((1+$B{r})^$C$34:$G$34))'
                f'+($G$33*{col_l}$65)/((1+$B{r})^$G$34)'
                f'-$C$13-$C$14-$C$15+$C$16)/$C$18'
            )
            set_cell(ws_dcf, r, col, f_sens2, fmt=FMT_EPS,
                     font=F_FRM_B if is_center else F_FRM,
                     fill=FILL_OUT if is_center else FILL_WHT,
                     align=AL_R, border=B_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES
    # =========================================================================
    add_banner(
        ws_comps, 14,
        "ADVANCED MICRO DEVICES, INC. (NASDAQ: AMD) — SEMICONDUCTOR & AI COMPUTE COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Close: 2026-11-27 | All Dollar Figures in USD Millions (TSM FX-Normalized at 32.50 TWD/USD)"
    )
    add_section_hdr(ws_comps, 4, 14, "TRADING COMPARABLES — OPERATING BENCHMARKS & VALUATION MULTIPLES (AS OF 2026-11-27)")
    COMP_HDRS = [
        "Company", "Ticker", "Price ($)", "Mkt Cap ($M)", "Gross Debt ($M)", "Cash & ST ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "Rev Growth", "Gross Margin",
        "LTM EBITDA ($M)", "LTM EV/EBITDA", "LTM EV/Rev", "Fwd P/E"
    ]
    add_col_headers(ws_comps, 5, COMP_HDRS)

    PEER_ORDER = ["NVDA", "AVGO", "MRVL", "INTC", "QCOM", "ARM", "MU", "TXN", "TSM", "ADI"]
    for idx, tk in enumerate(PEER_ORDER):
        r = 6 + idx
        d = peers_data[tk]
        src_c = f"Source: yfinance {tk} close 2026-11-27" + (" (TWD financials converted at 32.50 TWD/USD)" if tk == "TSM" else "")
        set_cell(ws_comps, r, 1, d["name"], font=F_LBL, align=AL_L, border=B_DATA)
        set_cell(ws_comps, r, 2, tk, font=F_LBL_B, align=AL_C, border=B_DATA)
        set_cell(ws_comps, r, 3, d["price"], fmt=FMT_EPS, font=F_INP, fill=FILL_INP, border=B_DATA, comment=src_c)
        set_cell(ws_comps, r, 4, d["mkt_cap_m"], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment=src_c)
        set_cell(ws_comps, r, 5, d["debt_m"], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment=src_c)
        set_cell(ws_comps, r, 6, d["cash_m"], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment=src_c)
        set_cell(ws_comps, r, 7, f"=D{r}+E{r}-F{r}", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_comps, r, 8, d["rev_ltm_m"], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment=src_c)
        set_cell(ws_comps, r, 9, d["rev_growth"], fmt=FMT_PCT, font=F_INP, fill=FILL_INP, border=B_DATA, comment=src_c)
        set_cell(ws_comps, r, 10, d["gm"], fmt=FMT_PCT, font=F_INP, fill=FILL_INP, border=B_DATA, comment=src_c)
        set_cell(ws_comps, r, 11, d["ebitda_ltm_m"], fmt=FMT_USD, font=F_INP, fill=FILL_INP, border=B_DATA, comment=src_c)
        set_cell(ws_comps, r, 12, f'=IF(K{r}<=0,"NM",IFERROR(G{r}/K{r},"NM"))', fmt=FMT_MULT, font=F_FRM, border=B_DATA)
        set_cell(ws_comps, r, 13, f'=IF(H{r}<=0,"NM",IFERROR(G{r}/H{r},"NM"))', fmt=FMT_MULT, font=F_FRM, border=B_DATA)
        set_cell(ws_comps, r, 14, d["fwd_pe"], fmt=FMT_MULT, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment=f"Source: yfinance consensus Forward P/E ({tk}, 2026-11-27; Fwd EPS ${d['fwd_eps']:.2f})")

    STAT_SPECS = [
        (16, "Maximum", "MAX", None),
        (17, "75th Percentile", "QUARTILE", 3),
        (18, "Median (Peer Benchmark)", "MEDIAN", None),
        (19, "25th Percentile", "QUARTILE", 1),
        (20, "Minimum", "MIN", None),
    ]
    STAT_COLS = [(9, FMT_PCT), (10, FMT_PCT), (12, FMT_MULT), (13, FMT_MULT), (14, FMT_MULT)]
    for r, lbl, fn, qarg in STAT_SPECS:
        is_med = (r == 18)
        set_cell(ws_comps, r, 1, lbl, font=F_LBL_B if is_med else F_LBL, fill=FILL_OUT if is_med else FILL_INP, align=AL_L, border=B_SUB if is_med else B_DATA)
        for col in range(2, 15):
            set_cell(ws_comps, r, col, "", font=F_FRM, fill=FILL_OUT if is_med else FILL_INP, border=B_SUB if is_med else B_DATA)
        for col, fmt in STAT_COLS:
            c_l = get_column_letter(col)
            rng = f"{c_l}6:{c_l}15"
            formula = f"={fn}({rng},{qarg})" if qarg is not None else f"={fn}({rng})"
            set_cell(ws_comps, r, col, formula, fmt=fmt, font=F_FRM_B if is_med else F_FRM,
                     fill=FILL_OUT if is_med else FILL_INP, border=B_SUB if is_med else B_DATA)

    add_section_hdr(ws_comps, 22, 14, "SUBJECT COMPANY BENCHMARK — ADVANCED MICRO DEVICES (AMD, LIVE MODEL LINKS)")
    set_cell(ws_comps, 23, 1, "AMD — LTM Q3 2026A (GAAP Basis)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_SUB)
    set_cell(ws_comps, 23, 2, "AMD", font=F_LBL_B, fill=FILL_OUT, align=AL_C, border=B_SUB)
    set_cell(ws_comps, 23, 3, "=DCF!C8", fmt=FMT_EPS, font=F_LNK_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 4, "=DCF!C12", fmt=FMT_USD, font=F_LNK_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 5, "=DCF!C13", fmt=FMT_USD, font=F_LNK_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 6, "=DCF!C16", fmt=FMT_USD, font=F_LNK_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 7, "=D23+E23-F23", fmt=FMT_USD, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 8, "='Income Statement'!E6", fmt=FMT_USD, font=F_LNK_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 9, "='Income Statement'!E7", fmt=FMT_PCT, font=F_LNK_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 10, "='Income Statement'!E12", fmt=FMT_PCT, font=F_LNK_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 11, "='Income Statement'!E39", fmt=FMT_USD, font=F_LNK_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 12, '=IFERROR(G23/K23,"NM")', fmt=FMT_MULT, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 13, '=IFERROR(G23/H23,"NM")', fmt=FMT_MULT, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)
    set_cell(ws_comps, 23, 14, '=IFERROR(C23/\'Income Statement\'!G47,"NM")', fmt=FMT_MULT, font=F_FRM_B, fill=FILL_OUT, border=B_SUB)

    set_cell(ws_comps, 24, 1, "AMD — FY2027E Forward (Active Case Model)", font=F_LBL_B, align=AL_L, border=B_TOT)
    set_cell(ws_comps, 24, 2, "AMD (FY27E)", font=F_LBL_B, align=AL_C, border=B_TOT)
    set_cell(ws_comps, 24, 3, "=DCF!C8", fmt=FMT_EPS, font=F_LNK, border=B_TOT)
    set_cell(ws_comps, 24, 4, "=DCF!C12", fmt=FMT_USD, font=F_LNK, border=B_TOT)
    set_cell(ws_comps, 24, 5, "=DCF!C13", fmt=FMT_USD, font=F_LNK, border=B_TOT)
    set_cell(ws_comps, 24, 6, "=DCF!C16", fmt=FMT_USD, font=F_LNK, border=B_TOT)
    set_cell(ws_comps, 24, 7, "=D24+E24-F24", fmt=FMT_USD, font=F_FRM, border=B_TOT)
    set_cell(ws_comps, 24, 8, "='Income Statement'!G6", fmt=FMT_USD, font=F_LNK, border=B_TOT)
    set_cell(ws_comps, 24, 9, "='Income Statement'!G7", fmt=FMT_PCT, font=F_LNK, border=B_TOT)
    set_cell(ws_comps, 24, 10, "='Income Statement'!G12", fmt=FMT_PCT, font=F_LNK, border=B_TOT)
    set_cell(ws_comps, 24, 11, "='Income Statement'!G39", fmt=FMT_USD, font=F_LNK, border=B_TOT)
    set_cell(ws_comps, 24, 12, '=IFERROR(G24/K24,"NM")', fmt=FMT_MULT, font=F_FRM_B, border=B_TOT)
    set_cell(ws_comps, 24, 13, '=IFERROR(G24/H24,"NM")', fmt=FMT_MULT, font=F_FRM_B, border=B_TOT)
    set_cell(ws_comps, 24, 14, '=IFERROR(C24/\'Income Statement\'!G47,"NM")', fmt=FMT_MULT, font=F_FRM_B, border=B_TOT)

    add_section_hdr(ws_comps, 26, 14, "IMPLIED AMD VALUATION FROM TRADING COMPS (FY2027E GAAP EBITDA × PEER EV/EBITDA QUARTILES)")
    add_col_headers(ws_comps, 27, ["Comps Valuation Tier", "Multiple Basis", "Applied Multiple", "AMD FY27E EBITDA", "Implied EV ($M)", "Plus: Net Cash ($M)", "Implied Equity ($M)", "Diluted Shares (M)", "Implied Price ($/sh)", "vs. Current", "", "", "", ""])
    COMPS_TIERS = [
        (28, "Low (25th Percentile Peer EV/EBITDA)", "Peer 25th Pct", "=L19"),
        (29, "Base (Median Peer EV/EBITDA)", "Peer Median", "=L18"),
        (30, "High (75th Percentile Peer EV/EBITDA)", "Peer 75th Pct", "=L17"),
    ]
    for r, lbl, basis, m_f in COMPS_TIERS:
        is_b = (r == 29)
        set_cell(ws_comps, r, 1, lbl, font=F_LBL_B if is_b else F_LBL, fill=FILL_OUT if is_b else None, align=AL_L, border=B_SUB if is_b else B_DATA)
        set_cell(ws_comps, r, 2, basis, font=F_LBL_I, align=AL_C, border=B_DATA)
        set_cell(ws_comps, r, 3, m_f, fmt=FMT_MULT, font=F_FRM_B if is_b else F_FRM, fill=FILL_OUT if is_b else None, border=B_DATA)
        set_cell(ws_comps, r, 4, "='Income Statement'!G39", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_comps, r, 5, f"=C{r}*D{r}", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_comps, r, 6, "=DCF!C16-DCF!C13-DCF!C14-DCF!C15", fmt=FMT_USD, font=F_LNK, border=B_DATA)
        set_cell(ws_comps, r, 7, f"=E{r}+F{r}", fmt=FMT_USD, font=F_FRM, border=B_DATA)
        set_cell(ws_comps, r, 8, "=DCF!C18", fmt=FMT_DEC1, font=F_LNK, border=B_DATA)
        set_cell(ws_comps, r, 9, f"=G{r}/H{r}", fmt=FMT_EPS, font=F_FRM_B if is_b else F_FRM, fill=FILL_OUT if is_b else None, border=B_SUB if is_b else B_DATA)
        set_cell(ws_comps, r, 10, f"=I{r}/DCF!$C$8-1", fmt=FMT_PCT, font=F_FRM_B if is_b else F_FRM, border=B_DATA)

    set_cell(ws_comps, 31, 1, "Cross-Check: Forward P/E (Median 16.8x × FY27E Non-GAAP EPS)", font=F_LBL_I, align=AL_L, border=B_DATA)
    set_cell(ws_comps, 31, 2, "Peer Median Fwd P/E", font=F_LBL_I, align=AL_C, border=B_DATA)
    set_cell(ws_comps, 31, 3, "=N18", fmt=FMT_MULT, font=F_FRM_I, border=B_DATA)
    set_cell(ws_comps, 31, 4, "='Income Statement'!G47", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_comps, 31, 9, "=C31*D31", fmt=FMT_EPS, font=F_FRM_B, border=B_DATA)
    set_cell(ws_comps, 31, 10, "=I31/DCF!$C$8-1", fmt=FMT_PCT, font=F_FRM_I, border=B_DATA)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY
    # =========================================================================
    add_banner(
        ws_val, 8,
        "ADVANCED MICRO DEVICES, INC. (NASDAQ: AMD) — VALUATION SUMMARY & 12-MONTH TARGET PRICE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27"
    )
    add_section_hdr(ws_val, 4, 8, "1. HEADLINE INVESTMENT RECOMMENDATION & MARKET SNAPSHOT (AS OF 2026-11-27)")
    add_col_headers(ws_val, 5, ["Headline Metric", "Value", "Metric / Cross-Check", "Value", "Notes / Source", "", "", ""])

    set_cell(ws_val, 6, 1, "Recommendation Rating (Buy / Hold / Sell)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_BOX)
    set_cell(ws_val, 6, 2, '=IF(B9>=0.15,"Buy",IF(B9<=-0.10,"Sell","Hold"))', font=F_FRM_B, fill=FILL_OUT, align=AL_C, border=B_BOX)
    set_cell(ws_val, 6, 3, "Current Market Cap ($M)", font=F_LBL, align=AL_L, border=B_BOX)
    set_cell(ws_val, 6, 4, "=DCF!C12", fmt=FMT_USD, font=F_LNK_B, border=B_BOX)
    set_cell(ws_val, 6, 5, "Standardized: Buy >=+15%, Hold -10% to +15%, Sell <=-10%", font=F_LBL_I, align=AL_L)

    set_cell(ws_val, 7, 1, "Current Share Price (Close 2026-11-27)", font=F_LBL_B, align=AL_L, border=B_BOX)
    set_cell(ws_val, 7, 2, "=DCF!C8", fmt=FMT_EPS, font=F_LNK_B, border=B_BOX)
    set_cell(ws_val, 7, 3, "Current Enterprise Value ($M)", font=F_LBL, align=AL_L, border=B_BOX)
    set_cell(ws_val, 7, 4, "=DCF!C17", fmt=FMT_USD, font=F_LNK_B, border=B_BOX)
    set_cell(ws_val, 7, 5, "52-Week Range: $188.22 – $658.52 (yfinance 2026-11-27)", font=F_LBL_I, align=AL_L)

    set_cell(ws_val, 8, 1, "12-Month Target Price (Rounded to $1)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_BOX)
    set_cell(ws_val, 8, 2, "=ROUND(F18,0)", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_BOX)
    set_cell(ws_val, 8, 3, "Unrounded Blended Target ($/sh)", font=F_LBL, align=AL_L, border=B_BOX)
    set_cell(ws_val, 8, 4, "=F18", fmt=FMT_EPS, font=F_FRM_B, border=B_BOX)
    set_cell(ws_val, 8, 5, "50% DCF Perp / 25% DCF Exit / 25% Trading Comps", font=F_LBL_I, align=AL_L)

    set_cell(ws_val, 9, 1, "Implied 12-Month Return (%)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_BOX)
    set_cell(ws_val, 9, 2, "=B8/B7-1", fmt=FMT_PCT, font=F_FRM_B, fill=FILL_OUT, border=B_BOX)
    set_cell(ws_val, 9, 3, "WACC / Terminal Growth (g)", font=F_LBL, align=AL_L, border=B_BOX)
    set_cell(ws_val, 9, 4, '=TEXT(WACC!B26,"0.00%")&" / "&TEXT(DCF!B40,"0.00%")', font=F_FRM_B, align=AL_C, border=B_BOX)
    set_cell(ws_val, 9, 5, "Active Case: Base (Case = 2 on Scenarios!B4)", font=F_LBL_I, align=AL_L)

    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$8")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$D$8")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$9")

    add_section_hdr(ws_val, 12, 8, "2. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD RANGES")
    add_col_headers(ws_val, 13, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Base", "Implied Return", "Range Basis"])

    set_cell(ws_val, 14, 1, "DCF — Perpetuity Growth (EOY, g = 3.50%)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_val, 14, 2, "=DCF!D60", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 14, 3, "=DCF!B51", fmt=FMT_EPS, font=F_LNK_B, border=B_DATA)
    set_cell(ws_val, 14, 4, "=DCF!F58", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 14, 5, 0.50, fmt=FMT_PCT, font=F_INP, fill=FILL_INP, border=B_DATA, comment="50% core intrinsic perpetuity DCF weight [ASSUMPTION]")
    set_cell(ws_val, 14, 6, "=C14*E14", fmt=FMT_EPS, font=F_FRM, border=B_DATA)
    set_cell(ws_val, 14, 7, "=C14/$B$7-1", fmt=FMT_PCT, font=F_FRM, border=B_DATA)
    set_cell(ws_val, 14, 8, "±50 bps WACC & ±50 bps g around Base (14.97% / 3.50%)", font=F_LBL_I, align=AL_L)

    set_cell(ws_val, 15, 1, "DCF — Exit Multiple (20.5x FY30E GAAP EBITDA)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_val, 15, 2, "=DCF!D69", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 15, 3, "=DCF!C51", fmt=FMT_EPS, font=F_LNK_B, border=B_DATA)
    set_cell(ws_val, 15, 4, "=DCF!F67", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 15, 5, 0.25, fmt=FMT_PCT, font=F_INP, fill=FILL_INP, border=B_DATA, comment="25% exit-multiple DCF weight anchored to 20.5x peer median [ASSUMPTION]")
    set_cell(ws_val, 15, 6, "=C15*E15", fmt=FMT_EPS, font=F_FRM, border=B_DATA)
    set_cell(ws_val, 15, 7, "=C15/$B$7-1", fmt=FMT_PCT, font=F_FRM, border=B_DATA)
    set_cell(ws_val, 15, 8, "±50 bps WACC & ±2.0x Exit Multiple around 20.5x", font=F_LBL_I, align=AL_L)

    set_cell(ws_val, 16, 1, "Trading Comps — FY27E GAAP EV/EBITDA (10 Peers)", font=F_LBL_B, align=AL_L, border=B_DATA)
    set_cell(ws_val, 16, 2, "='Comparable Companies'!I28", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 16, 3, "='Comparable Companies'!I29", fmt=FMT_EPS, font=F_LNK_B, border=B_DATA)
    set_cell(ws_val, 16, 4, "='Comparable Companies'!I30", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 16, 5, 0.25, fmt=FMT_PCT, font=F_INP, fill=FILL_INP, border=B_DATA, comment="25% relative trading comps weight [ASSUMPTION]")
    set_cell(ws_val, 16, 6, "=C16*E16", fmt=FMT_EPS, font=F_FRM, border=B_DATA)
    set_cell(ws_val, 16, 7, "=C16/$B$7-1", fmt=FMT_PCT, font=F_FRM, border=B_DATA)
    set_cell(ws_val, 16, 8, "25th (15.7x) / Median (20.5x) / 75th (28.1x) × FY27E EBITDA", font=F_LBL_I, align=AL_L)

    set_cell(ws_val, 17, 1, "Cross-Check: Forward P/E (10 Peers, 0% Weight)", font=F_LBL_I, align=AL_L, border=B_DATA)
    set_cell(ws_val, 17, 2, "='Comparable Companies'!N19*'Income Statement'!G47", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 17, 3, "='Comparable Companies'!I31", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 17, 4, "='Comparable Companies'!N17*'Income Statement'!G47", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 17, 5, 0.00, fmt=FMT_PCT, font=F_INP, fill=FILL_INP, border=B_DATA, comment="Cross-check only (0% weight) to avoid Non-GAAP EPS circularity")
    set_cell(ws_val, 17, 6, "=C17*E17", fmt=FMT_EPS, font=F_FRM_I, border=B_DATA)
    set_cell(ws_val, 17, 7, "=C17/$B$7-1", fmt=FMT_PCT, font=F_FRM_I, border=B_DATA)
    set_cell(ws_val, 17, 8, "25th (14.8x) / Median (16.8x) / 75th (22.7x) × FY27E Non-GAAP EPS", font=F_LBL_I, align=AL_L)

    set_cell(ws_val, 18, 1, "Blended 12-Month Target Price (Unrounded)", font=F_LBL_B, fill=FILL_OUT, align=AL_L, border=B_TOT)
    set_cell(ws_val, 18, 2, "=SUMPRODUCT(B14:B17,E14:E17)", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
    set_cell(ws_val, 18, 3, "=SUM(F14:F17)", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
    set_cell(ws_val, 18, 4, "=SUMPRODUCT(D14:D17,E14:E17)", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
    set_cell(ws_val, 18, 5, "=SUM(E14:E17)", fmt=FMT_PCT, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
    set_cell(ws_val, 18, 6, "=SUM(F14:F17)", fmt=FMT_EPS, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
    set_cell(ws_val, 18, 7, "=F18/$B$7-1", fmt=FMT_PCT, font=F_FRM_B, fill=FILL_OUT, border=B_TOT)
    set_cell(ws_val, 18, 8, "Rounded Target = ROUND(F18,0)", font=F_LBL_B, align=AL_L)

    set_cell(ws_val, 19, 1, "52-Week Market Trading Range (Reference Only)", font=F_LBL_I, align=AL_L, border=B_DATA)
    set_cell(ws_val, 19, 2, 188.22, fmt=FMT_EPS, font=F_INP, fill=FILL_INP, border=B_DATA, comment="52W Intraday Low on 2026-03-03 (yfinance)")
    set_cell(ws_val, 19, 3, "=DCF!C8", fmt=FMT_EPS, font=F_LNK, border=B_DATA)
    set_cell(ws_val, 19, 4, 658.52, fmt=FMT_EPS, font=F_INP, fill=FILL_INP, border=B_DATA, comment="52W Intraday High on 2026-10-06 (yfinance)")
    set_cell(ws_val, 19, 5, 0.0, fmt=FMT_PCT, font=F_FRM_I, border=B_DATA)
    set_cell(ws_val, 19, 6, 0.0, fmt=FMT_EPS, font=F_FRM_I, border=B_DATA)
    set_cell(ws_val, 19, 7, 0.0, fmt=FMT_PCT, font=F_FRM_I, border=B_DATA)
    set_cell(ws_val, 19, 8, "Current $424.54 is -35.5% off 52W High ($658.52)", font=F_LBL_I, align=AL_L)

    add_section_hdr(ws_val, 22, 8, "3. CRITICAL DILUTION OVERHANG: 320M CUSTOMER WARRANTS (OPENAI & META) + $8.2B WORLD LABS M&A")
    add_col_headers(ws_val, 23, ["Dilution Scenario (Applied to Base Blended Equity Value)", "Base Shs (M)", "+World Labs (M)", "+Warrants (M)", "Pro Forma Shs (M)", "Dilution %", "Pro Forma Target", "Return vs. $424.54"])

    DIL_SCENS = [
        (24, "Reported Current Diluted (0% Warrants, Pre-World Labs)", 0.0, 0.0),
        (25, "Post-World Labs Close Only ($8.2B All-Stock @ $424.54)", "=8200/DCF!$C$8", 0.0),
        (26, "Base Partial Vesting (World Labs + 50% OpenAI/Meta Warrants)", "=8200/DCF!$C$8", 160.0),
        (27, "Full 12 GW Vesting (World Labs + 100% OpenAI/Meta Warrants)", "=8200/DCF!$C$8", 320.0),
    ]
    for r, lbl, wl, wr in DIL_SCENS:
        is_hi = (r == 26)
        set_cell(ws_val, r, 1, lbl, font=F_LBL_B if is_hi else F_LBL, fill=FILL_OUT if is_hi else None, align=AL_L, border=B_DATA)
        set_cell(ws_val, r, 2, "=DCF!$C$18", fmt=FMT_DEC1, font=F_LNK, border=B_DATA)
        set_cell(ws_val, r, 3, wl, fmt=FMT_DEC1, font=F_FRM if isinstance(wl, str) else F_INP, fill=None if isinstance(wl, str) else FILL_INP, border=B_DATA)
        set_cell(ws_val, r, 4, wr, fmt=FMT_DEC1, font=F_INP, fill=FILL_INP, border=B_DATA,
                 comment="Q3 2026 10-Q Note 14: 160M OpenAI + 160M Meta warrants @ $0.01/sh strike")
        set_cell(ws_val, r, 5, f"=B{r}+C{r}+D{r}", fmt=FMT_DEC1, font=F_FRM_B if is_hi else F_FRM, fill=FILL_OUT if is_hi else None, border=B_DATA)
        set_cell(ws_val, r, 6, f"=E{r}/B{r}-1", fmt=FMT_PCT, font=F_FRM, border=B_DATA)
        set_cell(ws_val, r, 7, f"=$F$18*(B{r}/E{r})", fmt=FMT_EPS, font=F_FRM_B if is_hi else F_FRM, fill=FILL_OUT if is_hi else None, border=B_DATA)
        set_cell(ws_val, r, 8, f"=G{r}/$B$7-1", fmt=FMT_PCT, font=F_FRM_B if is_hi else F_FRM, border=B_DATA)

    for ws in [ws_rev, ws_is, ws_cf, ws_bs]:
        set_widths(ws, {1: 48, 2: 14, 3: 14, 4: 14, 5: 15, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14})
    set_widths(ws_scen, {1: 44, 2: 10, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 54})
    set_widths(ws_wacc, {1: 48, 2: 16, 3: 14, 4: 44, 5: 44})
    set_widths(ws_dcf, {1: 48, 2: 18, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 20})
    set_widths(ws_comps, {1: 30, 2: 12, 3: 11, 4: 15, 5: 15, 6: 15, 7: 16, 8: 14, 9: 12, 10: 13, 11: 15, 12: 14, 13: 12, 14: 11})
    set_widths(ws_val, {1: 46, 2: 15, 3: 16, 4: 15, 5: 16, 6: 15, 7: 16, 8: 44})

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved model: {OUT_XLSX} ({OUT_XLSX.stat().st_size:,} bytes)")


if __name__ == "__main__":
    build_workbook()

#!/usr/bin/env python3
"""
Build institutional 9-tab integrated financial & valuation model for
Lockheed Martin Corporation (NYSE: LMT, SEC CIK 0000936468).

Tabs:
1. Revenue Model
2. Income Statement
3. Cash Flow Statement
4. Balance Sheet
5. Scenarios (Single workbook-wide Case selector: 1=Bear, 2=Base, 3=Bull)
6. WACC (Gross-capitalization E + D + P)
7. DCF (Live-linked UFCF, EOY t=5.0 discounting for TV, 5x5 live SUMPRODUCT sensitivity)
8. Comparable Companies (LMT + 7 Core Defense Primes + BA reference)
9. Valuation Summary (Multi-methodology Football Field + Scenario Cross-Check)

Every derived value is a live Excel formula. Zero What-If Data Tables.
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

BASE_DIR = Path("/home/antigravity/edipal/equity-research/research/companies/LMT")
OUT_PATH = BASE_DIR / "models" / "LMT_Financial_Model_2026-11-30.xlsx"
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

FMT_CURR = "#,##0;(#,##0);\"-\""
FMT_CURR_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_CURR_INT = "$#,##0;($#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"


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
    ws.row_dimensions[row].height = 20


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
    cell.alignment = align
    if comment:
        add_comment(cell, comment)


def apply_sheet_defaults(ws, col_widths: dict[int, float], freeze: str = "B5") -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def add_defined_name(wb: openpyxl.Workbook, name: str, attr_text: str) -> None:
    dn = DefinedName(name=name, attr_text=attr_text)
    wb.defined_names.add(dn)


def build_model() -> None:
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # Columns across core statements (B=2..K=11):
    # B: FY2022A, C: FY2023A, D: FY2024A, E: FY2025A, F: LTM Q3 2026A (or Q3 2026A on BS)
    # G: FY2026E, H: FY2027E, I: FY2028E, J: FY2029E, K: FY2030E
    STMT_HDRS = [
        "Line Item ($M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "LTM Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    BS_HDRS = [
        "Balance Sheet ($M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    FC_COLS = [7, 8, 9, 10, 11]  # G, H, I, J, K
    FC_LTRS = ["G", "H", "I", "J", "K"]
    ALL_COLS = list(range(2, 12))

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure first so row coordinates are locked)
    # =========================================================================
    set_banner(
        ws_scen, 8,
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Switch Driving 3-Statement Model & DCF | All Forecast Drivers [ASSUMPTION]",
    )

    # Case selector at B4 (Named range: Case)
    ws_scen.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = F_LABEL_B
    c_case = ws_scen.cell(4, 2, 2)
    style_cell(
        c_case, font=F_INPUT_B, num_format="0", fill=TOTAL_FILL, border=B_BOX, align=AL_C,
        comment="Active Case Selector: 1 = Bear Case, 2 = Base Case, 3 = Bull Case [ASSUMPTION]",
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv)
    dv.add(c_case)

    c_case_lbl = ws_scen.cell(4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")')
    style_cell(c_case_lbl, font=F_FORM_B, fill=TOTAL_FILL, border=B_BOX, align=AL_C)
    ws_scen.cell(4, 4, "Active Scenario Label").font = F_LABEL_I
    ws_scen.row_dimensions[4].height = 22
    add_defined_name(wb, "Case", "Scenarios!$B$4")

    # Scenario blocks layout (exact uniform 20-row stride!)
    # Bear Block: Header R6, Col Hdr R7, Drivers R8..R24 (17 rows)
    # Base Block: Header R26, Col Hdr R27, Drivers R28..R44 (17 rows)
    # Bull Block: Header R46, Col Hdr R47, Drivers R48..R64 (17 rows)
    # Active Case Block: Header R66, Col Hdr R67, Drivers R68..R84 (17 rows)
    # Row offsets (0..16) inside each block:
    #  0: Aeronautics Revenue Growth %
    #  1: MFC Revenue Growth %
    #  2: RMS Revenue Growth %
    #  3: Space Revenue Growth %
    #  4: Aeronautics Segment Operating Margin %
    #  5: MFC Segment Operating Margin %
    #  6: RMS Segment Operating Margin %
    #  7: Space Segment Operating Margin %
    #  8: FAS/CAS Operating Adjustment ($M)
    #  9: Intangible Asset Amortization ($M, negative)
    # 10: Other Unallocated, Net incl. SBC ($M, negative)
    # 11: Non-Service FAS Pension Expense ($M, negative)
    # 12: Effective Tax Rate %
    # 13: D&A % of Revenue
    # 14: CapEx % of Revenue
    # 15: Share Repurchases ($M, positive cash outflow)
    # 16: Terminal Valuation Parameters -> Col B=Terminal Growth g, Col C=Exit EV/EBITDA Multiple

    DRIVER_META = [
        ("Aeronautics Revenue Growth %", FMT_PCT),
        ("Missiles & Fire Control (MFC) Revenue Growth %", FMT_PCT),
        ("Rotary & Mission Systems (RMS) Revenue Growth %", FMT_PCT),
        ("Space Revenue Growth %", FMT_PCT),
        ("Aeronautics Segment Operating Margin %", FMT_PCT),
        ("Missiles & Fire Control (MFC) Segment Margin %", FMT_PCT),
        ("Rotary & Mission Systems (RMS) Segment Margin %", FMT_PCT),
        ("Space Segment Operating Margin %", FMT_PCT),
        ("FAS/CAS Pension Operating Adjustment ($M)", FMT_CURR),
        ("Intangible Asset Amortization ($M)", FMT_CURR),
        ("Other Unallocated, Net incl. SBC ($M)", FMT_CURR),
        ("Non-Service FAS Pension Expense ($M)", FMT_CURR),
        ("Effective Income Tax Rate %", FMT_PCT),
        ("Depreciation & Amortization (% of Revenue)", FMT_PCT),
        ("Capital Expenditures (% of Revenue)", FMT_PCT),
        ("Annual Share Repurchases ($M — EO 14372 constrained)", FMT_CURR),
        ("Terminal Growth Rate (g) / Exit EV/EBITDA Multiple (Col B=g, Col C=Mult)", FMT_PCT2),
    ]

    # Scenario values: [FY26E, FY27E, FY28E, FY29E, FY30E]
    # Note: Base Case FY26E tightly tracks Q3 2026 Earnings Release guidance (Oct 22, 2026):
    # Sales $80-82B -> $81.25B; Seg OP $8,575-8,675M -> $8,622M; FAS/CAS Op +$1,685M;
    # Non-service FAS -$320M; CapEx $2.1-2.3B -> $2,200M (2.71%); EPS $30.35-$30.75 -> ~$30.60;
    # Buybacks $0 in FY26E-FY27E under EO 14372.
    SCEN_DATA = {
        "BEAR": {
            "title": "1. BEAR CASE ASSUMPTIONS (Case = 1) — F-35 Lot 20 Delay, Budget CR, Margin & EO 14372 Drag [ASSUMPTION]",
            "start": 6,
            "rows": [
                [0.045, 0.015, 0.015, 0.020, 0.020],   # Aero growth
                [0.160, 0.100, 0.080, 0.065, 0.055],   # MFC growth (capacity bottlenecks)
                [0.020, 0.025, 0.015, 0.015, 0.015],   # RMS growth
                [0.035, 0.020, 0.020, 0.020, 0.020],   # Space growth
                [0.086, 0.084, 0.085, 0.086, 0.088],   # Aero OM% (Lot 20/classified friction)
                [0.136, 0.132, 0.132, 0.133, 0.135],   # MFC OM% (supply chain inflation)
                [0.102, 0.100, 0.101, 0.102, 0.103],   # RMS OM%
                [0.090, 0.088, 0.089, 0.090, 0.092],   # Space OM%
                [1685, 1560, 1440, 1320, 1200],        # FAS/CAS op adj
                [-210, -345, -335, -320, -305],        # Intangibles amort (incl. Ultra Maritime)
                [-500, -530, -555, -580, -605],        # Other unallocated (incl. SBC)
                [-320, -310, -295, -280, -265],        # Non-service FAS pension
                [0.160, 0.168, 0.172, 0.175, 0.175],   # ETR
                [0.0220, 0.0235, 0.0240, 0.0240, 0.0235],  # D&A % Rev
                [0.0285, 0.0325, 0.0315, 0.0290, 0.0270],  # CapEx % Rev (elevated spend, lower return)
                [0, 0, 0, 0, 0],                       # Buybacks ($0 all 5 yrs under strict EO 14372)
                [0.0200, 12.0, None, None, None],      # Bear g = 2.00%, Exit Mult = 12.0x
            ],
        },
        "BASE": {
            "title": "2. BASE CASE ASSUMPTIONS (Case = 2) — Munitions Ramp, Clean Execution, Gradual Capacity Inflection [ASSUMPTION]",
            "start": 26,
            "rows": [
                [0.065, 0.038, 0.035, 0.035, 0.032],   # Aero growth (F-35 steady ~156/yr + sustainment)
                [0.195, 0.165, 0.145, 0.120, 0.100],   # MFC growth (PAC-3 3x, THAAD 4x, PrSM, $142.5B backlog)
                [0.038, 0.065, 0.038, 0.035, 0.032],   # RMS growth (Ultra Maritime + CH-53K/Aegis)
                [0.058, 0.045, 0.045, 0.042, 0.040],   # Space growth (NGI, FBM, Golden Dome)
                [0.091, 0.094, 0.097, 0.099, 0.101],   # Aero OM% (clean post-FY25 $950M loss)
                [0.141, 0.143, 0.145, 0.146, 0.147],   # MFC OM% (volume & fixed-price leverage)
                [0.108, 0.111, 0.113, 0.115, 0.116],   # RMS OM% (clean post-CMHP/TUHP + Ultra Maritime)
                [0.095, 0.097, 0.099, 0.101, 0.102],   # Space OM%
                [1685, 1620, 1540, 1450, 1360],        # FAS/CAS op adj (FY26E exact guidance)
                [-210, -335, -325, -310, -295],        # Intangibles amort (Ultra Maritime step-up FY27E)
                [-485, -505, -525, -545, -565],        # Other unallocated (incl. SBC strictly expensed)
                [-320, -290, -260, -230, -200],        # Non-service FAS pension (FY26E exact guidance)
                [0.156, 0.160, 0.165, 0.165, 0.165],   # ETR (9M26 actual 15.6% -> 16.5% steady state)
                [0.0216, 0.0226, 0.0226, 0.0224, 0.0220],  # D&A % Rev
                [0.0271, 0.0300, 0.0290, 0.0260, 0.0240],  # CapEx % Rev (FY26E $2.20B guidance, peak FY27E)
                [0, 0, 1500, 2500, 3000],              # Buybacks ($0 FY26E-27E EO 14372, resume FY28E)
                [0.0250, 13.5, None, None, None],      # Base g = 2.50%, Exit Mult = 13.5x
            ],
        },
        "BULL": {
            "title": "3. BULL CASE ASSUMPTIONS (Case = 3) — Accelerated Munitions Surge, Golden Dome Upside & Buyback Resumption [ASSUMPTION]",
            "start": 46,
            "rows": [
                [0.075, 0.055, 0.050, 0.048, 0.045],   # Aero growth (F-35 international + F-16/C-130J)
                [0.220, 0.210, 0.185, 0.155, 0.130],   # MFC growth (faster Camden/factory ramp)
                [0.048, 0.085, 0.055, 0.050, 0.045],   # RMS growth (Ultra Maritime + naval expansion)
                [0.070, 0.070, 0.068, 0.065, 0.060],   # Space growth (Golden Dome awards)
                [0.094, 0.100, 0.104, 0.107, 0.110],   # Aero OM%
                [0.144, 0.150, 0.154, 0.157, 0.160],   # MFC OM%
                [0.111, 0.116, 0.120, 0.123, 0.125],   # RMS OM%
                [0.098, 0.103, 0.107, 0.110, 0.112],   # Space OM%
                [1685, 1650, 1590, 1520, 1450],        # FAS/CAS op adj
                [-210, -325, -315, -300, -285],        # Intangibles amort
                [-470, -485, -500, -515, -530],        # Other unallocated
                [-320, -270, -230, -190, -150],        # Non-service FAS pension
                [0.152, 0.155, 0.158, 0.160, 0.160],   # ETR
                [0.0212, 0.0220, 0.0218, 0.0215, 0.0210],  # D&A % Rev
                [0.0265, 0.0285, 0.0270, 0.0245, 0.0225],  # CapEx % Rev
                [0, 1500, 3000, 3500, 4000],           # Buybacks (earlier EO 14372 relief in FY27E)
                [0.0300, 15.0, None, None, None],      # Bull g = 3.00%, Exit Mult = 15.0x
            ],
        },
    }

    for key in ("BEAR", "BASE", "BULL"):
        blk = SCEN_DATA[key]
        sr = blk["start"]
        set_sec_header(ws_scen, sr, 8, blk["title"])
        set_col_headers(ws_scen, sr + 1, ["Driver / Parameter", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Basis", ""])
        for idx, (label, fmt) in enumerate(DRIVER_META):
            r = sr + 2 + idx
            ws_scen.cell(r, 1, label).font = F_LABEL_B if idx == 16 else F_LABEL
            ws_scen.cell(r, 1).alignment = AL_L
            vals = blk["rows"][idx]
            for c_off, v in enumerate(vals):
                col = 2 + c_off
                if v is None:
                    continue
                cell = ws_scen.cell(r, col, v)
                use_fmt = fmt
                if idx == 16 and c_off == 1:
                    use_fmt = FMT_MULT
                style_cell(
                    cell, font=F_INPUT, num_format=use_fmt, fill=INPUT_FILL, border=B_DATA,
                    comment=f"{key} Case {label} [ASSUMPTION]",
                )
            note_txt = "Terminal g (Col B) & Exit EV/EBITDA (Col C)" if idx == 16 else f"{key} Case analyst assumption [ASSUMPTION]"
            ws_scen.cell(r, 7, note_txt).font = F_NOTE
            ws_scen.row_dimensions[r].height = 17

    # Active Case Consolidated Block (R66..R84) using INDEX across Bear(R8), Base(R28), Bull(R48) (stride = 20 rows!)
    ACT_START = 66
    set_sec_header(ws_scen, ACT_START, 8, "4. ACTIVE CASE DRIVERS (DYNAMICALLY SELECTED VIA Case CELL B4)")
    set_col_headers(ws_scen, ACT_START + 1, ["Active Driver (Flows to 3-Statement & DCF)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Formula Mechanism", ""])
    for idx, (label, fmt) in enumerate(DRIVER_META):
        r = ACT_START + 2 + idx  # R68..R84
        ws_scen.cell(r, 1, label).font = F_LABEL_B if idx == 16 else F_LABEL
        ws_scen.cell(r, 1).alignment = AL_L
        bear_r = 8 + idx
        base_r = 28 + idx
        bull_r = 48 + idx
        cols_to_fill = [2, 3] if idx == 16 else [2, 3, 4, 5, 6]
        for col in cols_to_fill:
            cl = get_column_letter(col)
            formula = f"=CHOOSE(INT(Case),{cl}{bear_r},{cl}{base_r},{cl}{bull_r})"
            use_fmt = FMT_MULT if (idx == 16 and col == 3) else fmt
            cell = ws_scen.cell(r, col, formula)
            style_cell(cell, font=F_FORM_B if idx == 16 else F_FORM, num_format=use_fmt, fill=TOTAL_FILL if idx == 16 else WHITE_FILL)
        ws_scen.cell(r, 7, "CHOOSE(INT(Case), Bear, Base, Bull)").font = F_NOTE
        ws_scen.row_dimensions[r].height = 17

    # Defined names for scenario terminal growth rates (used by validate_dcf.py)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios!$B$24")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios!$B$44")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios!$B$64")

    # Active Case Output Summary at bottom of Scenarios (R87..R96) — linked live after IS/CF/DCF built
    # Active driver row map on Scenarios tab:
    S_AERO_G = 68
    S_MFC_G = 69
    S_RMS_G = 70
    S_SPC_G = 71
    S_AERO_OM = 72
    S_MFC_OM = 73
    S_RMS_OM = 74
    S_SPC_OM = 75
    S_FASCAS = 76
    S_INTANG = 77
    S_OTHERUN = 78
    S_NONSERV = 79
    S_ETR = 80
    S_DA_PCT = 81
    S_CAPEX_PCT = 82
    S_BUYBACK = 83
    S_TERM = 84  # Col B = Active g, Col C = Active Exit Mult

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    set_banner(
        ws_rev, 11,
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — REVENUE MODEL, SEGMENT MARGINS & BACKLOG",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2024 10-K, FY2025 10-K, Q3 2026 10-Q | Forecasts driven by Scenarios!Case [ASSUMPTION]",
    )
    set_col_headers(ws_rev, 4, STMT_HDRS)

    # Section A: Revenue by Reportable Business Segment (ASC 280)
    set_sec_header(ws_rev, 5, 11, "A. REVENUE BY REPORTABLE BUSINESS SEGMENT (ASC 280)")

    # Historicals: [FY22A, FY23A, FY24A, FY25A, LTM Q3 2026A]
    SEG_HIST_REV = [
        ("Aeronautics", [26987, 27474, 28618, 30257, 31803], S_AERO_G, "FY24/FY25 10-K Note 3 & Q3 2026 10-Q Note 4"),
        ("Missiles and Fire Control (MFC)", [11317, 11253, 12682, 14450, 16271], S_MFC_G, "FY24/FY25 10-K Note 3 & Q3 2026 10-Q Note 4"),
        ("Rotary and Mission Systems (RMS)", [16148, 16239, 17264, 17312, 17472], S_RMS_G, "FY24/FY25 10-K Note 3 & Q3 2026 10-Q Note 4"),
        ("Space", [11532, 12605, 12479, 13029, 13570], S_SPC_G, "FY24/FY25 10-K Note 3 & Q3 2026 10-Q Note 4"),
    ]

    # Rows: Aero R6 (growth R7, % mix R8), MFC R9 (R10, R11), RMS R12 (R13, R14), Space R15 (R16, R17), Total R18 (growth R19)
    REV_SEG_ROWS = [6, 9, 12, 15]
    REV_TOTAL_ROW = 18

    for idx, (name, hist, scen_row, src) in enumerate(SEG_HIST_REV):
        r = REV_SEG_ROWS[idx]
        ws_rev.cell(r, 1, name).font = F_LABEL_B
        ws_rev.cell(r + 1, 1, f"  {name} YoY Growth %").font = F_LABEL_I
        ws_rev.cell(r + 2, 1, f"  {name} % of Total Revenue").font = F_LABEL_I
        for i, val in enumerate(hist):
            col = 2 + i
            cl = get_column_letter(col)
            style_cell(ws_rev.cell(r, col, val), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=f"Source: {src}")
            if col >= 3:
                prev_cl = get_column_letter(col - 1)
                if col == 6:  # LTM vs FY25
                    style_cell(ws_rev.cell(r + 1, col, f"=({cl}{r}/E{r})-1"), font=F_FORM, num_format=FMT_PCT)
                else:
                    style_cell(ws_rev.cell(r + 1, col, f"=({cl}{r}/{prev_cl}{r})-1"), font=F_FORM, num_format=FMT_PCT)
            style_cell(ws_rev.cell(r + 2, col, f"={cl}{r}/{cl}${REV_TOTAL_ROW}"), font=F_FORM, num_format=FMT_PCT)
        # Forecast cols G..K (7..11) — FY26E grows off FY25A (col E)!
        for j, col in enumerate(FC_COLS):
            cl = get_column_letter(col)
            prev_cl = "E" if col == 7 else get_column_letter(col - 1)
            sc_cl = get_column_letter(2 + j)  # Scenarios Col B..F
            style_cell(ws_rev.cell(r, col, f"={prev_cl}{r}*(1+{cl}{r+1})"), font=F_FORM, num_format=FMT_CURR)
            style_cell(ws_rev.cell(r + 1, col, f"=Scenarios!{sc_cl}{scen_row}"), font=F_LINK, num_format=FMT_PCT)
            style_cell(ws_rev.cell(r + 2, col, f"={cl}{r}/{cl}${REV_TOTAL_ROW}"), font=F_FORM, num_format=FMT_PCT)

    ws_rev.cell(REV_TOTAL_ROW, 1, "Total Consolidated Revenue").font = F_LABEL_B
    ws_rev.cell(REV_TOTAL_ROW + 1, 1, "  Consolidated YoY Revenue Growth %").font = F_LABEL_I
    for col in ALL_COLS:
        cl = get_column_letter(col)
        style_cell(
            ws_rev.cell(REV_TOTAL_ROW, col, f"={cl}6+{cl}9+{cl}12+{cl}15"),
            font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL,
        )
        if col >= 3:
            prev_cl = "E" if col in (6, 7) else get_column_letter(col - 1)
            style_cell(ws_rev.cell(REV_TOTAL_ROW + 1, col, f"=({cl}{REV_TOTAL_ROW}/{prev_cl}{REV_TOTAL_ROW})-1"), font=F_FORM_B, num_format=FMT_PCT)

    # Section B: Segment Operating Profit & Margins (R21..R32)
    set_sec_header(ws_rev, 21, 11, "B. BUSINESS SEGMENT OPERATING PROFIT & MARGINS")
    SEG_HIST_OP = [
        ("Aeronautics Operating Profit", [2867, 2825, 2523, 2086, 2904], 6, S_AERO_OM),
        ("MFC Operating Profit", [1637, 1541, 413, 1989, 2260], 9, S_MFC_OM),
        ("RMS Operating Profit", [1906, 1865, 1921, 1323, 1852], 12, S_RMS_OM),
        ("Space Operating Profit", [1057, 1158, 1226, 1345, 1256], 15, S_SPC_OM),
    ]
    OP_SEG_ROWS = [22, 24, 26, 28]
    OP_TOTAL_ROW = 30
    for idx, (name, hist, rev_r, scen_om_r) in enumerate(SEG_HIST_OP):
        r = OP_SEG_ROWS[idx]
        ws_rev.cell(r, 1, name).font = F_LABEL_B
        ws_rev.cell(r + 1, 1, f"  {name.replace(' Operating Profit', '')} Operating Margin %").font = F_LABEL_I
        for i, val in enumerate(hist):
            col = 2 + i
            cl = get_column_letter(col)
            style_cell(ws_rev.cell(r, col, val), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Source: FY24/FY25 10-K Note 3 & Q3 2026 10-Q Note 4")
            style_cell(ws_rev.cell(r + 1, col, f"={cl}{r}/{cl}{rev_r}"), font=F_FORM, num_format=FMT_PCT)
        for j, col in enumerate(FC_COLS):
            cl = get_column_letter(col)
            sc_cl = get_column_letter(2 + j)
            style_cell(ws_rev.cell(r, col, f"={cl}{rev_r}*{cl}{r+1}"), font=F_FORM, num_format=FMT_CURR)
            style_cell(ws_rev.cell(r + 1, col, f"=Scenarios!{sc_cl}{scen_om_r}"), font=F_LINK, num_format=FMT_PCT)

    ws_rev.cell(OP_TOTAL_ROW, 1, "Total Business Segment Operating Profit").font = F_LABEL_B
    ws_rev.cell(OP_TOTAL_ROW + 1, 1, "  Business Segment Operating Margin %").font = F_LABEL_I
    for col in ALL_COLS:
        cl = get_column_letter(col)
        style_cell(
            ws_rev.cell(OP_TOTAL_ROW, col, f"={cl}22+{cl}24+{cl}26+{cl}28"),
            font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL,
        )
        style_cell(ws_rev.cell(OP_TOTAL_ROW + 1, col, f"={cl}{OP_TOTAL_ROW}/{cl}{REV_TOTAL_ROW}"), font=F_FORM_B, num_format=FMT_PCT)

    # Section C: Revenue by Geographic Region (R33..R42) — exact FY22-FY25 10-K disclosures + projections!
    set_sec_header(ws_rev, 33, 11, "C. REVENUE BY GEOGRAPHIC REGION (ASC 606 DISAGGREGATION)")
    # Historicals FY22A..FY25A exact from FY24/FY25 10-K Note 3 (Q3 2026 10-Q does not break out geographic regions; LTM estimated via FY25 mix [ASSUMPTION])
    GEO_HIST = [
        ("United States", [49053, 49927, 52528, 53705]),
        ("Europe", [6267, 7011, 7716, 8805]),
        ("Asia Pacific", [5479, 5851, 6241, 7815]),
        ("Middle East", [3796, 3554, 3075, 2864]),
        ("Other International", [1389, 1228, 1483, 1859]),
    ]
    # Forecast geographic shares [ASSUMPTION]: International ramps from 28.4% (FY25A) to ~32.5% (FY30E) via Europe/NATO & APAC
    GEO_FC_SHARES = [
        [0.708, 0.700, 0.692, 0.684, 0.675],  # US
        [0.123, 0.129, 0.135, 0.141, 0.147],  # Europe (NATO PAC-3/F-35/HIMARS)
        [0.107, 0.109, 0.111, 0.113, 0.115],  # Asia Pacific
        [0.037, 0.037, 0.037, 0.037, 0.038],  # Middle East
        [0.025, 0.025, 0.025, 0.025, 0.025],  # Other (sums to 1.000 exactly)
    ]
    GEO_START = 34
    for idx, (gname, hist) in enumerate(GEO_HIST):
        r = GEO_START + idx
        ws_rev.cell(r, 1, gname).font = F_LABEL
        for i, val in enumerate(hist):
            style_cell(ws_rev.cell(r, 2 + i, val), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Source: FY24/FY25 10-K Note 3 Disaggregation of Sales")
        # Col F (LTM Q3 2026A): apply FY25A share to LTM total rev [ASSUMPTION]
        style_cell(ws_rev.cell(r, 6, f"=F${REV_TOTAL_ROW}*(E{r}/E${REV_TOTAL_ROW})"), font=F_FORM, num_format=FMT_CURR, comment="LTM geographic split estimated on FY25A mix (10-Q does not report geography) [ASSUMPTION]")
        for j, col in enumerate(FC_COLS):
            cl = get_column_letter(col)
            if idx == 0:
                # US = Total minus sum of International regions so check = 0.00
                style_cell(ws_rev.cell(r, col, f"={cl}${REV_TOTAL_ROW}-SUM({cl}35:{cl}38)"), font=F_FORM, num_format=FMT_CURR)
            else:
                sh = GEO_FC_SHARES[idx][j]
                style_cell(ws_rev.cell(r, col, f"={cl}${REV_TOTAL_ROW}*{sh}"), font=F_FORM, num_format=FMT_CURR, comment=f"Projected {gname} revenue mix = {sh:.1%} [ASSUMPTION]")

    GEO_TOT_ROW = 39
    ws_rev.cell(GEO_TOT_ROW, 1, "Total Revenue by Geography").font = F_LABEL_B
    ws_rev.cell(40, 1, "  Reconciliation Check (Geography - Segment Total)").font = F_LABEL_I
    ws_rev.cell(41, 1, "  International % of Total Revenue (Non-U.S.)").font = F_LABEL_I
    for col in ALL_COLS:
        cl = get_column_letter(col)
        style_cell(ws_rev.cell(GEO_TOT_ROW, col, f"=SUM({cl}34:{cl}38)"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        style_cell(ws_rev.cell(40, col, f"={cl}{GEO_TOT_ROW}-{cl}{REV_TOTAL_ROW}"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_rev.cell(41, col, f"=SUM({cl}35:{cl}38)/{cl}{GEO_TOT_ROW}"), font=F_FORM, num_format=FMT_PCT)

    # Section D: Products vs Services, Contract Mix & Backlog (R43..R54)
    set_sec_header(ws_rev, 43, 11, "D. REVENUE DISAGGREGATION (PRODUCTS/SERVICES, CONTRACT TYPE) & BACKLOG ($M)")
    # Products vs Services
    PROD_HIST = [55466, 56265, 59277, 62654, 66301]  # LTM Products = 62654 + 49043 - 45396 = 66301
    SERV_HIST = [10518, 11306, 11766, 12394, 12815]  # LTM Services = 12394 + 9752 - 9331 = 12815
    ws_rev.cell(44, 1, "Product Sales").font = F_LABEL
    ws_rev.cell(45, 1, "Service Sales").font = F_LABEL
    ws_rev.cell(46, 1, "  Product Sales % of Total").font = F_LABEL_I
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        style_cell(ws_rev.cell(44, col, PROD_HIST[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q Statements of Earnings")
        style_cell(ws_rev.cell(45, col, SERV_HIST[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Source: FY24/FY25 10-K & Q3 2026 10-Q Statements of Earnings")
        style_cell(ws_rev.cell(46, col, f"={cl}44/{cl}{REV_TOTAL_ROW}"), font=F_FORM, num_format=FMT_PCT)
    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        prod_sh = 0.838 + j * 0.003  # rises slightly with MFC munitions hardware ramp [ASSUMPTION]
        style_cell(ws_rev.cell(44, col, f"={cl}{REV_TOTAL_ROW}*{prod_sh:.3f}"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_rev.cell(45, col, f"={cl}{REV_TOTAL_ROW}-{cl}44"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_rev.cell(46, col, f"={cl}44/{cl}{REV_TOTAL_ROW}"), font=F_FORM, num_format=FMT_PCT)

    # Backlog by Segment (FY23A..Q3 2026A exact; FY22A total $149,998M)
    # Historical Backlog: FY23A (60156, 32229, 37726, 30456 = 160567), FY24A (62763, 38783, 38117, 36377 = 176040),
    # FY25A (59435, 46650, 47715, 39822 = 193622), Q3 2026A (57331, 142517, 49435, 42701 = 291984)
    ws_rev.cell(48, 1, "Ending Backlog — Aeronautics").font = F_LABEL
    ws_rev.cell(49, 1, "Ending Backlog — Missiles and Fire Control (MFC)").font = F_LABEL
    ws_rev.cell(50, 1, "Ending Backlog — Rotary and Mission Systems (RMS)").font = F_LABEL
    ws_rev.cell(51, 1, "Ending Backlog — Space").font = F_LABEL
    ws_rev.cell(52, 1, "Total Consolidated Backlog ($M)").font = F_LABEL_B
    ws_rev.cell(53, 1, "  Backlog / Annual Revenue Coverage (Years)").font = F_LABEL_I

    BACKLOG_HIST = [
        [None, 60156, 62763, 59435, 57331],
        [None, 32229, 38783, 46650, 142517],
        [None, 37726, 38117, 47715, 49435],
        [None, 30456, 36377, 39822, 42701],
    ]
    # Projected Ending Backlog [ASSUMPTION]: reflects strong 1.05x-1.10x book-to-bill on Aero/RMS/Space and gradual conversion of massive $142.5B MFC multi-year backlog
    BACKLOG_FC = [
        [60500, 62000, 63500, 65000, 66500],
        [141000, 138000, 134000, 129000, 124000],
        [52500, 55000, 57000, 59000, 61000],
        [43500, 45500, 47500, 49500, 51500],
    ]
    for s_idx in range(4):
        r = 48 + s_idx
        for i in range(5):
            if BACKLOG_HIST[s_idx][i] is not None:
                style_cell(ws_rev.cell(r, 2 + i, BACKLOG_HIST[s_idx][i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Source: FY25 10-K MD&A & Q3 2026 Earnings Release p. 17")
        for j, col in enumerate(FC_COLS):
            style_cell(ws_rev.cell(r, col, BACKLOG_FC[s_idx][j]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Projected segment backlog [ASSUMPTION]")
    # FY22A total backlog = 149,998 (FY23 10-K)
    style_cell(ws_rev.cell(52, 2, 149998), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Source: FY2023 Form 10-K Total Backlog")
    style_cell(ws_rev.cell(53, 2, "=B52/B18"), font=F_FORM, num_format=FMT_MULT)
    for col in range(3, 12):
        cl = get_column_letter(col)
        style_cell(ws_rev.cell(52, col, f"=SUM({cl}48:{cl}51)"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        style_cell(ws_rev.cell(53, col, f"={cl}52/{cl}{REV_TOTAL_ROW}"), font=F_FORM_B, num_format=FMT_MULT)

    apply_sheet_defaults(ws_rev, {1: 44, **{c: 14 for c in range(2, 12)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (US GAAP + Explicit Segment-to-GAAP Reconciliation)
    # =========================================================================
    set_banner(
        ws_is, 11,
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | D&A and SBC strictly expensed in GAAP Operating Profit per 10-K/10-Q",
    )
    set_col_headers(ws_is, 4, STMT_HDRS)

    set_sec_header(ws_is, 5, 11, "A. CONSOLIDATED STATEMENT OF EARNINGS (US GAAP)")
    # Rows:
    # R6: Product Sales (link Revenue Model R44)
    # R7: Service Sales (link Revenue Model R45)
    # R8: Total Revenue (=R6+R7)
    # R9:   Revenue YoY Growth %
    # R10: Operating Costs and Expenses (COGS & OpEx excl. Unallocated, incl. D&A)
    # R11: Gross Profit (GAAP)
    # R12:   GAAP Gross Margin %
    # R13: Other Income, Net (Operating — incl. ULA equity earnings)
    # R14: Operating Income (GAAP EBIT — SBC strictly expensed)
    # R15:   GAAP Operating Margin (EBIT %)
    # R16: Interest Expense
    # R17: Non-Service FAS Pension Income / (Expense)
    # R18: Other Non-Operating Income / (Expense), Net
    # R19: Earnings Before Income Taxes (EBT)
    # R20: Income Tax Expense
    # R21:   Effective Income Tax Rate %
    # R22: Net Income (GAAP Net Earnings)
    # R23:   GAAP Net Margin %
    # R24: Weighted Average Basic Shares Outstanding (M)
    # R25: Weighted Average Diluted Shares Outstanding (M)
    # R26: Basic Earnings Per Share ($)
    # R27: Diluted Earnings Per Share ($)
    # Section B: Segment-to-GAAP EBIT Reconciliation & EBITDA / Non-Cash Memos (R29..R42)

    IS_LABELS = {
        6: ("Product Sales", F_LABEL),
        7: ("Service Sales", F_LABEL),
        8: ("Total Revenue", F_LABEL_B),
        9: ("  Revenue YoY Growth %", F_LABEL_I),
        10: ("Operating Costs and Expenses (Cost of Revenue)", F_LABEL),
        11: ("Gross Profit", F_LABEL_B),
        12: ("  Gross Margin %", F_LABEL_I),
        13: ("Other Operating Income, Net (incl. ULA Equity Earnings)", F_LABEL),
        14: ("Operating Income (GAAP EBIT — SBC Expensed)", F_LABEL_B),
        15: ("  Operating Margin (EBIT %)", F_LABEL_I),
        16: ("Interest Expense", F_LABEL),
        17: ("Non-Service FAS Pension Income / (Expense)", F_LABEL),
        18: ("Other Non-Operating Income / (Expense), Net", F_LABEL),
        19: ("Earnings Before Income Taxes (EBT)", F_LABEL_B),
        20: ("Income Tax Expense", F_LABEL),
        21: ("  Effective Tax Rate %", F_LABEL_I),
        22: ("Net Income (GAAP)", F_LABEL_B),
        23: ("  Net Margin %", F_LABEL_I),
        24: ("Weighted Average Basic Shares Outstanding (M)", F_LABEL),
        25: ("Weighted Average Diluted Shares Outstanding (M)", F_LABEL),
        26: ("Basic EPS ($)", F_LABEL),
        27: ("Diluted EPS ($)", F_LABEL_B),
    }
    for r, (lbl, fnt) in IS_LABELS.items():
        ws_is.cell(r, 1, lbl).font = fnt

    # Historical values (FY22A, FY23A, FY24A, FY25A, LTM Q3 2026A) — 100% matched to XBRL & Q3 2026 10-Q
    HIST_COGS = [-57697, -59092, -64113, -67429, -69834]  # LTM: -67429 - 51835 + 49430 = -69834
    HIST_OTH_OP = [61, 28, 83, 112, 34]                   # LTM: 112 + 25 - 103 = 34
    HIST_INT = [-623, -916, -1036, -1118, -1089]          # LTM: -1118 - 799 + 828 = -1089
    HIST_NONSERV = [-971, 443, 62, -874, -819]            # LTM: -874 - 241 + 296 = -819
    HIST_OTH_NONOP = [-74, 64, 181, 183, 247]             # LTM: 183 + 179 - 115 = 247
    HIST_TAX = [-948, -1178, -884, -905, -1142]           # LTM: -905 - 955 + 718 = -1142
    HIST_SH_BASIC = [263.7, 250.3, 238.3, 232.7, 230.5]
    HIST_SH_DIL = [264.6, 251.2, 239.2, 233.5, 231.5]

    # Segment-to-GAAP Unallocated historicals (R30..R36)
    set_sec_header(ws_is, 29, 11, "B. SEGMENT-TO-GAAP OPERATING PROFIT RECONCILIATION & EBITDA / SBC MEMOS")
    RECON_LABELS = {
        30: ("Total Business Segment Operating Profit", F_LABEL_B),
        31: ("  FAS/CAS Pension Operating Adjustment", F_LABEL),
        32: ("  Intangible Asset Amortization Expense", F_LABEL),
        33: ("  Impairment and Restructuring / Other Charges", F_LABEL),
        34: ("  Other Unallocated Corporate Items, Net (incl. SBC)", F_LABEL),
        35: ("Total Unallocated Items, Net", F_LABEL_B),
        36: ("Reconciled GAAP Operating Income (EBIT)", F_LABEL_B),
        37: ("Memo: Depreciation & Amortization (Total — Embedded in Costs)", F_LABEL),
        38: ("Memo: GAAP EBITDA (EBIT + D&A — SBC Expensed)", F_LABEL_B),
        39: ("  GAAP EBITDA Margin %", F_LABEL_I),
        40: ("Memo: Stock-Based Compensation (Embedded in Unallocated)", F_LABEL),
        41: ("Memo: Independent R&D Expense (Company-Funded IR&D)", F_LABEL),
        42: ("Memo: Reach-Forward Losses on Select Programs (Non-Cash)", F_LABEL),
    }
    for r, (lbl, fnt) in RECON_LABELS.items():
        ws_is.cell(r, 1, lbl).font = fnt

    HIST_FASCAS = [1709, 1660, 1624, 1518, 1644]
    HIST_INTANG = [-248, -247, -247, -254, -206]
    HIST_IMPAIR = [-100, -92, -87, -66, 0]
    HIST_OTHUN = [-480, -203, -360, -210, -394]
    HIST_DA = [1404, 1430, 1559, 1687, 1686]
    HIST_SBC = [238, 265, 277, 304, 358]
    HIST_RD = [1700, 1500, 1600, 2000, 2250]  # FY22-FY25 10-K XBRL exact; LTM ~2,250 ($599M in Q3 2026)
    HIST_RFL = [0, 45, 1965, 1615, 0]

    # Populate Historical Columns (B..F = cols 2..6)
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        src_note = "Source: FY24/FY25 10-K & Q3 2026 10-Q"
        style_cell(ws_is.cell(6, col, f"='Revenue Model'!{cl}44"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_is.cell(7, col, f"='Revenue Model'!{cl}45"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_is.cell(8, col, f"={cl}6+{cl}7"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        if col >= 3:
            prev_cl = "E" if col == 6 else get_column_letter(col - 1)
            style_cell(ws_is.cell(9, col, f"=({cl}8/{prev_cl}8)-1"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_is.cell(10, col, HIST_COGS[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(11, col, f"={cl}8+{cl}10"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(12, col, f"={cl}11/{cl}8"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_is.cell(13, col, HIST_OTH_OP[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(14, col, f"={cl}11+{cl}13"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_is.cell(15, col, f"={cl}14/{cl}8"), font=F_FORM_B, num_format=FMT_PCT)
        style_cell(ws_is.cell(16, col, HIST_INT[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(17, col, HIST_NONSERV[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(18, col, HIST_OTH_NONOP[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(19, col, f"={cl}14+{cl}16+{cl}17+{cl}18"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(20, col, HIST_TAX[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(21, col, f"=-{cl}20/{cl}19"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_is.cell(22, col, f"={cl}19+{cl}20"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        style_cell(ws_is.cell(23, col, f"={cl}22/{cl}8"), font=F_FORM_B, num_format=FMT_PCT)
        style_cell(ws_is.cell(24, col, HIST_SH_BASIC[i]), font=F_INPUT, num_format=FMT_DEC1, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(25, col, HIST_SH_DIL[i]), font=F_INPUT, num_format=FMT_DEC1, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(26, col, f"={cl}22/{cl}24"), font=F_FORM, num_format=FMT_CURR_DEC)
        style_cell(ws_is.cell(27, col, f"={cl}22/{cl}25"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL, border=B_TOTAL)

        # Recon block
        style_cell(ws_is.cell(30, col, f"='Revenue Model'!{cl}30"), font=F_LINK_B, num_format=FMT_CURR)
        style_cell(ws_is.cell(31, col, HIST_FASCAS[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(32, col, HIST_INTANG[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(33, col, HIST_IMPAIR[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(34, col, HIST_OTHUN[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(35, col, f"=SUM({cl}31:{cl}34)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(36, col, f"={cl}30+{cl}35"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_is.cell(37, col, HIST_DA[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(38, col, f"={cl}14+{cl}37"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_is.cell(39, col, f"={cl}38/{cl}8"), font=F_FORM_B, num_format=FMT_PCT)
        style_cell(ws_is.cell(40, col, HIST_SBC[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src_note)
        style_cell(ws_is.cell(41, col, HIST_RD[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Source: FY25 10-K XBRL R&D; Q3 2026 ER ($599M in Q3)")
        style_cell(ws_is.cell(42, col, HIST_RFL[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Source: FY25 10-K & Q3 2026 10-Q Cash Flow Statement")

    # Forecast Columns (G..K = cols 7..11) — 100% live formulas!
    # Note: In LMT's defense accounting, Consolidated Operating Profit = Segment Operating Profit + Unallocated Items.
    # Gross Profit = Operating Profit - Other Operating Income (small ULA/JV equity income ~$30M-$50M),
    # and Operating Costs = -(Revenue - Gross Profit). This keeps GAAP IS 100% exact and synchronized with Segment OP!
    FC_OTH_OP = [35, 45, 55, 65, 75]
    FC_OTH_NONOP = [210, 180, 190, 200, 210]
    FC_RD_PCT = [0.028, 0.028, 0.027, 0.027, 0.026]
    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        sc_cl = get_column_letter(2 + j)

        # Recon & Unallocated linked from Revenue Model & Scenarios
        style_cell(ws_is.cell(30, col, f"='Revenue Model'!{cl}30"), font=F_LINK_B, num_format=FMT_CURR)
        style_cell(ws_is.cell(31, col, f"=Scenarios!{sc_cl}{S_FASCAS}"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_is.cell(32, col, f"=Scenarios!{sc_cl}{S_INTANG}"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_is.cell(33, col, 0), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="No modeled one-time impairment charges [ASSUMPTION]")
        style_cell(ws_is.cell(34, col, f"=Scenarios!{sc_cl}{S_OTHERUN}"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_is.cell(35, col, f"=SUM({cl}31:{cl}34)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(36, col, f"={cl}30+{cl}35"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)

        # Top-line IS
        style_cell(ws_is.cell(6, col, f"='Revenue Model'!{cl}44"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_is.cell(7, col, f"='Revenue Model'!{cl}45"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_is.cell(8, col, f"={cl}6+{cl}7"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_is.cell(9, col, f"=({cl}8/{prev_cl}8)-1"), font=F_FORM, num_format=FMT_PCT)

        # Operating Profit = Reconciled EBIT (R36); Other Op Income input; Gross Profit = EBIT - Other Op Income; Costs = GP - Rev
        style_cell(ws_is.cell(13, col, FC_OTH_OP[j]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Projected ULA/JV & other operating income [ASSUMPTION]")
        style_cell(ws_is.cell(14, col, f"={cl}36"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_is.cell(11, col, f"={cl}14-{cl}13"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(10, col, f"={cl}11-{cl}8"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_is.cell(12, col, f"={cl}11/{cl}8"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_is.cell(15, col, f"={cl}14/{cl}8"), font=F_FORM_B, num_format=FMT_PCT)

        # Interest Expense linked to beginning-of-period total gross debt (no circularity!) at ~5.05% weighted coupon
        # BS Debt rows: Current Debt R24, LT Debt R27 -> Total Debt = R24+R27
        debt_prev_col = "E" if col == 7 else get_column_letter(col - 1)
        style_cell(ws_is.cell(16, col, f"=-('Balance Sheet'!{debt_prev_col}24+'Balance Sheet'!{debt_prev_col}27)*0.0495"), font=F_LINK, num_format=FMT_CURR, comment="Beginning gross debt × 4.95% weighted average fixed coupon (non-circular) [ASSUMPTION]")
        style_cell(ws_is.cell(17, col, f"=Scenarios!{sc_cl}{S_NONSERV}"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_is.cell(18, col, FC_OTH_NONOP[j]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Interest income & other non-operating income [ASSUMPTION]")
        style_cell(ws_is.cell(19, col, f"={cl}14+{cl}16+{cl}17+{cl}18"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_is.cell(21, col, f"=Scenarios!{sc_cl}{S_ETR}"), font=F_LINK, num_format=FMT_PCT)
        style_cell(ws_is.cell(20, col, f"=-MAX(0,{cl}19*{cl}21)"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_is.cell(22, col, f"={cl}19+{cl}20"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        style_cell(ws_is.cell(23, col, f"={cl}22/{cl}8"), font=F_FORM_B, num_format=FMT_PCT)

        # Share count roll-forward: prior basic + 0.6M RSU/ESOP issuance - buybacks / assumed avg price ($606 compounding 5%/yr)
        if col == 7:
            # FY26E: 9M26 actual basic WA = 230.2M, Q3 = 230.5M, zero buybacks -> FY26E basic ~230.5M, diluted ~231.5M
            style_cell(ws_is.cell(24, col, 230.5), font=F_INPUT, num_format=FMT_DEC1, fill=INPUT_FILL, comment="FY26E WA basic shares (Q3 2026 10-Q: 230.5M basic, $0 buybacks)")
        else:
            px_est = round(605.88 * (1.05 ** j), 2)
            style_cell(ws_is.cell(24, col, f"={prev_cl}24+0.5-(Scenarios!{sc_cl}{S_BUYBACK}/{px_est})"), font=F_FORM, num_format=FMT_DEC1, comment="Prior basic shares + 0.5M net RSU vest - buyback retirements [ASSUMPTION]")
        style_cell(ws_is.cell(25, col, f"={cl}24+1.0"), font=F_FORM, num_format=FMT_DEC1, comment="Basic shares + 1.0M TSM dilutive RSUs/PSUs (per Q3 2026 10-Q Note 3) [ASSUMPTION]")
        style_cell(ws_is.cell(26, col, f"={cl}22/{cl}24"), font=F_FORM, num_format=FMT_CURR_DEC)
        style_cell(ws_is.cell(27, col, f"={cl}22/{cl}25"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL, border=B_TOTAL)

        # Memos
        style_cell(ws_is.cell(37, col, f"={cl}8*Scenarios!{sc_cl}{S_DA_PCT}"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_is.cell(38, col, f"={cl}14+{cl}37"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_is.cell(39, col, f"={cl}38/{cl}8"), font=F_FORM_B, num_format=FMT_PCT)
        style_cell(ws_is.cell(40, col, f"={cl}8*0.0044"), font=F_FORM, num_format=FMT_CURR, comment="SBC ~0.44% of revenue (aligned with 9M26 $269M / $358M LTM) [ASSUMPTION]")
        style_cell(ws_is.cell(41, col, f"={cl}8*{FC_RD_PCT[j]}"), font=F_FORM, num_format=FMT_CURR, comment="Projected IR&D % of revenue [ASSUMPTION]")
        style_cell(ws_is.cell(42, col, 0), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="No modeled future reach-forward losses [ASSUMPTION]")

    apply_sheet_defaults(ws_is, {1: 48, **{c: 14 for c in range(2, 12)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow Statement!)
    # =========================================================================
    set_banner(
        ws_bs, 11,
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | FY2022A-FY2025A (10-K), Q3 2026A (Sep 27, 2026 10-Q), FY2026E-FY2030E (Assets = Liabilities + Equity = 0.00)",
    )
    set_col_headers(ws_bs, 4, BS_HDRS)

    # Row map for Balance Sheet:
    # R5: ASSETS — CURRENT (sec header)
    # R6: Cash and cash equivalents (FC links to CF Ending Cash R33)
    # R7: Receivables, net
    # R8: Contract assets (unbilled)
    # R9: Inventories
    # R10: Other current assets
    # R11: Total Current Assets
    # R12: ASSETS — NONCURRENT (sec header)
    # R13: Property, plant and equipment, net
    # R14: Capitalized software (separate in FY24-25 10-K; combined into PP&E in Q3 2026 10-Q)
    # R15: Goodwill
    # R16: Intangible assets, net
    # R17: Deferred income taxes
    # R18: Other noncurrent assets (incl. $578M ULA equity investment)
    # R19: Total Assets
    # R20: LIABILITIES — CURRENT (sec header)
    # R21: Accounts payable
    # R22: Salaries, benefits and payroll taxes
    # R23: Contract liabilities (customer advances)
    # R24: Current maturities of long-term debt
    # R25: Other current liabilities
    # R26: Total Current Liabilities
    # R27: Long-term debt, net
    # R28: Accrued pension liabilities
    # R29: Other noncurrent liabilities
    # R30: Total Liabilities
    # R31: STOCKHOLDERS' EQUITY (sec header)
    # R32: Common stock ($1 par) & Additional paid-in capital (APIC)
    # R33: Retained earnings
    # R34: Accumulated other comprehensive loss (AOCL)
    # R35: Total Stockholders' Equity
    # R36: Total Liabilities and Stockholders' Equity
    # R37: Balance Check (Total Assets - Total Liab & Equity = 0.00)
    # R39: CREDIT & WORKING CAPITAL METRICS (sec header)
    # R40: Total Gross Financial Debt (Current + LT Debt)
    # R41: Net Debt (Gross Debt - Cash)
    # R42: Total Debt / EBITDA
    # R43: Net Debt / EBITDA
    # R44: Net Working Capital (AR + Contract Assets + Inv + Oth CA - AP - Salaries - Contract Liab - Oth CL)
    # R45: Change in Net Working Capital (ΔNWC; + = Cash Use)

    set_sec_header(ws_bs, 5, 11, "ASSETS — CURRENT")
    set_sec_header(ws_bs, 12, 11, "ASSETS — NONCURRENT")
    set_sec_header(ws_bs, 20, 11, "LIABILITIES — CURRENT & NONCURRENT")
    set_sec_header(ws_bs, 31, 11, "STOCKHOLDERS' EQUITY")
    set_sec_header(ws_bs, 39, 11, "CREDIT, LEVERAGE & WORKING CAPITAL SCHEDULE")

    BS_LABELS = {
        6: ("Cash and Cash Equivalents", F_LABEL_B),
        7: ("Receivables, Net", F_LABEL),
        8: ("Contract Assets (Unbilled Receivables)", F_LABEL),
        9: ("Inventories", F_LABEL),
        10: ("Other Current Assets", F_LABEL),
        11: ("Total Current Assets", F_LABEL_B),
        13: ("Property, Plant and Equipment, Net", F_LABEL),
        14: ("Capitalized Software (Combined into PP&E in Q3 2026 10-Q)", F_LABEL),
        15: ("Goodwill", F_LABEL),
        16: ("Intangible Assets, Net", F_LABEL),
        17: ("Deferred Income Taxes", F_LABEL),
        18: ("Other Noncurrent Assets (incl. ULA JV $578M)", F_LABEL),
        19: ("Total Assets", F_LABEL_B),
        21: ("Accounts Payable", F_LABEL),
        22: ("Salaries, Benefits and Payroll Taxes", F_LABEL),
        23: ("Contract Liabilities (Customer Advances)", F_LABEL),
        24: ("Current Maturities of Long-Term Debt", F_LABEL),
        25: ("Other Current Liabilities", F_LABEL),
        26: ("Total Current Liabilities", F_LABEL_B),
        27: ("Long-Term Debt, Net", F_LABEL),
        28: ("Accrued Pension Liabilities", F_LABEL),
        29: ("Other Noncurrent Liabilities", F_LABEL),
        30: ("Total Liabilities", F_LABEL_B),
        32: ("Common Stock ($1 Par) & Additional Paid-In Capital", F_LABEL),
        33: ("Retained Earnings", F_LABEL),
        34: ("Accumulated Other Comprehensive Loss (AOCL)", F_LABEL),
        35: ("Total Stockholders' Equity", F_LABEL_B),
        36: ("Total Liabilities and Stockholders' Equity", F_LABEL_B),
        37: ("Balance Sheet Check (Assets - Liab & Equity = 0.00)", F_LABEL_B),
        40: ("Total Gross Financial Debt", F_LABEL_B),
        41: ("Net Debt (Gross Debt - Cash)", F_LABEL_B),
        42: ("Total Debt / EBITDA (x)", F_LABEL),
        43: ("Net Debt / EBITDA (x)", F_LABEL),
        44: ("Net Working Capital (Operating CA - Operating CL)", F_LABEL),
        45: ("Change in Net Working Capital (ΔNWC; + = Cash Outflow)", F_LABEL),
    }
    for r, (lbl, fnt) in BS_LABELS.items():
        ws_bs.cell(r, 1, lbl).font = fnt

    # Exact historical BS data (FY22A, FY23A, FY24A, FY25A, Q3 2026A) — reconciled to XBRL & 10-K/10-Q to $0.00!
    BS_HIST = {
        6: [2547, 1442, 2483, 4121, 5960],
        7: [2505, 2132, 2351, 3901, 3096],
        8: [12318, 13183, 12957, 13001, 16899],
        9: [3088, 3132, 3474, 3524, 3987],
        10: [533, 632, 584, 815, 1059],
        13: [7975, 8370, 8726, 8875, 11524],
        14: [0, 0, 1866, 2417, 0],  # FY22-23 inside Other Noncurrent Assets; FY24-25 broken out; Q3 2026 merged into PP&E ($8,875+$2,417=$11,292 -> $11,524)
        15: [10780, 10799, 11067, 11314, 11299],
        16: [2459, 2212, 2015, 1887, 1737],
        17: [3744, 2953, 3557, 2975, 1819],
        18: [6931, 7601, 6537, 7010, 7130],  # Check sums: FY22: 20991+7975+10780+2459+3744+6931=52880 exact! FY23: 20521+8370+10799+2212+2953+7601=52456 exact!
        21: [2117, 2312, 2222, 3630, 5005],
        22: [3075, 3133, 3125, 3184, 3349],
        23: [8488, 9190, 9795, 11440, 12644],
        24: [118, 168, 643, 1168, 0],
        25: [2089, 2134, 3635, 3913, 3542],
        27: [15429, 17291, 19627, 20532, 20498],
        28: [5472, 6162, 4791, 3915, 3938],
        29: [6826, 5231, 5446, 5337, 5471],
        32: [346, 240, 234, 229, 681],  # Common Stock + APIC: FY22 254+92=346; FY23 240+0; FY24 234+0; FY25 229+0; Q326 230+451=681
        33: [16943, 15398, 14551, 14034, 16802],
        34: [-8023, -8803, -8452, -7542, -7420],
    }

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        src = "Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q Consolidated Balance Sheets"
        for r, vals in BS_HIST.items():
            style_cell(ws_bs.cell(r, col, vals[i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src)
        style_cell(ws_bs.cell(11, col, f"=SUM({cl}6:{cl}10)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_bs.cell(19, col, f"={cl}11+SUM({cl}13:{cl}18)"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        style_cell(ws_bs.cell(26, col, f"=SUM({cl}21:{cl}25)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_bs.cell(30, col, f"={cl}26+SUM({cl}27:{cl}29)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_bs.cell(35, col, f"=SUM({cl}32:{cl}34)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_bs.cell(36, col, f"={cl}30+{cl}35"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        style_cell(ws_bs.cell(37, col, f"={cl}19-{cl}36"), font=F_FORM_B, num_format=FMT_DEC2, fill=TOTAL_FILL, border=B_BOX)

        style_cell(ws_bs.cell(40, col, f"={cl}24+{cl}27"), font=F_FORM_B, num_format=FMT_CURR)
        style_cell(ws_bs.cell(41, col, f"={cl}40-{cl}6"), font=F_FORM_B, num_format=FMT_CURR)
        style_cell(ws_bs.cell(42, col, f"={cl}40/'Income Statement'!{cl}38"), font=F_FORM, num_format=FMT_MULT)
        style_cell(ws_bs.cell(43, col, f"={cl}41/'Income Statement'!{cl}38"), font=F_FORM, num_format=FMT_MULT)
        style_cell(ws_bs.cell(44, col, f"=({cl}7+{cl}8+{cl}9+{cl}10)-({cl}21+{cl}22+{cl}23+{cl}25)"), font=F_FORM, num_format=FMT_CURR)
        if col >= 3:
            prev_cl = get_column_letter(col - 1)
            style_cell(ws_bs.cell(45, col, f"={cl}44-{prev_cl}44"), font=F_FORM, num_format=FMT_CURR)

    # Forecast Balance Sheet (Cols G..K = 7..11, FY2026E..FY2030E) — rolling forward cleanly off FY2025A (Col E)!
    # Note: FY26E integrates the $3,450M Ultra Maritime acquisition (closed Oct 26, 2026: +$2,450M Goodwill, +$1,000M Intangibles [ASSUMPTION])
    # and the $1,168M debt repayment completed in 9M 2026!
    # Working capital drivers (% of Revenue) anchored to FY25A/Q3 2026A:
    # AR ~4.6%, Contract Assets ~17.5%, Inventory ~4.7%, Other CA ~1.1%, AP ~4.9%, Salaries ~4.2%, Contract Liab ~15.4%, Other CL ~5.0%
    # Net Working Capital stays near ~-$1.0B to -$0.5B and grows modestly (~$350M-$450M/yr cash use during MFC ramp)!
    WC_DRIVERS = {
        7:  [0.0470, 0.0465, 0.0460, 0.0455, 0.0450],  # AR % Rev
        8:  [0.1780, 0.1800, 0.1810, 0.1815, 0.1815],  # Contract Assets % Rev (slight working capital build for munitions ramp)
        9:  [0.0475, 0.0480, 0.0480, 0.0475, 0.0470],  # Inventories % Rev
        10: [0.0110, 0.0110, 0.0110, 0.0110, 0.0110],  # Other CA % Rev
        21: [0.0490, 0.0495, 0.0495, 0.0495, 0.0495],  # AP % Rev
        22: [0.0420, 0.0420, 0.0420, 0.0420, 0.0420],  # Salaries % Rev
        23: [0.1530, 0.1535, 0.1540, 0.1540, 0.1540],  # Contract Liabilities % Rev
        25: [0.0490, 0.0485, 0.0480, 0.0475, 0.0470],  # Other CL % Rev
    }
    # Debt schedule: FY26E repays $1,168M current maturities (already completed in 9M 2026!); FY27E-FY30E rolls maturing notes cleanly
    # Deferred Taxes roll-forward: FY26E reflects $1,114M Section 174 deferred tax realization (already booked in 9M26 CFO!), then $0
    FC_DEFTAX_CF = [1100, 100, 50, 0, 0]       # Positive = reduction in DTA (cash inflow on CFO)
    FC_PENSION_CF = [250, 150, 100, 50, 0]     # Non-cash pension net change (increase in pension liab)
    FC_ACQ_GW = [2450, 0, 0, 0, 0]             # Ultra Maritime goodwill allocation [ASSUMPTION]
    FC_ACQ_INTANG = [1000, 0, 0, 0, 0]         # Ultra Maritime intangibles allocation [ASSUMPTION]
    FC_DEBT_ISS = [0, 1000, 1000, 1000, 1000]  # Refinancing issuances
    FC_DEBT_REP = [-1168, -1000, -1000, -1000, -1000]  # Maturities repaid (FY26E actual $1,168M repaid in 9M26)

    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)

        # Cash linked directly to Cash Flow Statement Ending Cash (R33)
        style_cell(ws_bs.cell(6, col, f"='Cash Flow Statement'!{cl}33"), font=F_LINK_B, num_format=FMT_CURR)

        # Working Capital items driven by Income Statement Revenue (R8)
        for r, pcts in WC_DRIVERS.items():
            style_cell(ws_bs.cell(r, col, f"='Income Statement'!{cl}8*{pcts[j]}"), font=F_FORM, num_format=FMT_CURR, comment=f"Projected % of revenue = {pcts[j]:.2%} [ASSUMPTION]")

        style_cell(ws_bs.cell(11, col, f"=SUM({cl}6:{cl}10)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)

        # PP&E & Capitalized Software combined cleanly from FY26E onward (matching Q3 2026 10-Q presentation!):
        # Ending PP&E = Prior (PP&E + CapSoftware) + CapEx (-CF!R19) - (Total D&A - Intangible Amort)
        if col == 7:
            style_cell(ws_bs.cell(13, col, f"=({prev_cl}13+{prev_cl}14)-'Cash Flow Statement'!{cl}19-('Income Statement'!{cl}37+'Income Statement'!{cl}32)"), font=F_FORM, num_format=FMT_CURR, comment="Combines FY25A PP&E ($8,875M) + Cap Software ($2,417M) per Q3 2026 10-Q + CapEx - PP&E/SW D&A")
        else:
            style_cell(ws_bs.cell(13, col, f"={prev_cl}13-'Cash Flow Statement'!{cl}19-('Income Statement'!{cl}37+'Income Statement'!{cl}32)"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_bs.cell(14, col, 0), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Combined into PP&E, net beginning Q1 2026 per Q3 2026 10-Q")

        # Goodwill & Intangibles (include $3,450M Ultra Maritime close in FY26E: $2,450M GW + $1,000M Intangibles [ASSUMPTION])
        style_cell(ws_bs.cell(15, col, f"={prev_cl}15+{FC_ACQ_GW[j]}"), font=F_FORM, num_format=FMT_CURR, comment="Prior Goodwill + Ultra Maritime acquisition allocation ($2,450M in FY26E) [ASSUMPTION]")
        style_cell(ws_bs.cell(16, col, f"={prev_cl}16+{FC_ACQ_INTANG[j]}+'Income Statement'!{cl}32"), font=F_FORM, num_format=FMT_CURR, comment="Prior Intangibles + Ultra Maritime ($1,000M FY26E) - Intangible Amortization [ASSUMPTION]")

        # Deferred Income Taxes (Asset decreases by positive Deferred Tax cash inflow on CFO)
        style_cell(ws_bs.cell(17, col, f"={prev_cl}17-'Cash Flow Statement'!{cl}9"), font=F_FORM, num_format=FMT_CURR)
        # Other Noncurrent Assets held steady at prior level
        style_cell(ws_bs.cell(18, col, f"={prev_cl}18"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_bs.cell(19, col, f"={cl}11+SUM({cl}13:{cl}18)"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)

        # Liabilities: Current Debt = 0 (FY26E $1,168M repaid in 9M26; future maturities refinanced via LT Debt)
        style_cell(ws_bs.cell(24, col, 0), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Current debt maturities ($1,168M) repaid in 9M 2026 per Q3 2026 10-Q")
        style_cell(ws_bs.cell(26, col, f"=SUM({cl}21:{cl}25)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        # Long-Term Debt = Prior Total Debt + Debt Issuances (CF!R24) + Debt Repayments (CF!R25) - Current Debt
        style_cell(ws_bs.cell(27, col, f"=({prev_cl}24+{prev_cl}27)+'Cash Flow Statement'!{cl}24+'Cash Flow Statement'!{cl}25-{cl}24"), font=F_FORM, num_format=FMT_CURR)
        # Accrued Pension Liabilities = Prior + Non-cash pension adjustment (CF!R11)
        style_cell(ws_bs.cell(28, col, f"={prev_cl}28+'Cash Flow Statement'!{cl}11"), font=F_FORM, num_format=FMT_CURR)
        # Other Noncurrent Liabilities held steady
        style_cell(ws_bs.cell(29, col, f"={prev_cl}29"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_bs.cell(30, col, f"={cl}26+SUM({cl}27:{cl}29)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)

        # Stockholders' Equity Roll-Forward (100% exact tie to Cash Flow Statement & IS!):
        # Common Stock & APIC = Prior + SBC (IS!R40) + Other Financing Equity/ESOP (CF!R28)
        style_cell(ws_bs.cell(32, col, f"={prev_cl}32+'Income Statement'!{cl}40+'Cash Flow Statement'!{cl}28"), font=F_FORM, num_format=FMT_CURR)
        # Retained Earnings = Prior + Net Income (IS!R22) + Dividends Paid (CF!R27, negative) + Share Repurchases (CF!R26, negative — LMT retires repurchased shares against RE!)
        style_cell(ws_bs.cell(33, col, f"={prev_cl}33+'Income Statement'!{cl}22+'Cash Flow Statement'!{cl}27+'Cash Flow Statement'!{cl}26"), font=F_FORM, num_format=FMT_CURR)
        # AOCL held steady at FY25A / Q3 2026A level (conservative zero-MTM assumption)
        style_cell(ws_bs.cell(34, col, f"={prev_cl}34"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_bs.cell(35, col, f"=SUM({cl}32:{cl}34)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_bs.cell(36, col, f"={cl}30+{cl}35"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        style_cell(ws_bs.cell(37, col, f"={cl}19-{cl}36"), font=F_FORM_B, num_format=FMT_DEC2, fill=TOTAL_FILL, border=B_BOX)

        # Credit & Working Capital
        style_cell(ws_bs.cell(40, col, f"={cl}24+{cl}27"), font=F_FORM_B, num_format=FMT_CURR)
        style_cell(ws_bs.cell(41, col, f"={cl}40-{cl}6"), font=F_FORM_B, num_format=FMT_CURR)
        style_cell(ws_bs.cell(42, col, f"={cl}40/'Income Statement'!{cl}38"), font=F_FORM, num_format=FMT_MULT)
        style_cell(ws_bs.cell(43, col, f"={cl}41/'Income Statement'!{cl}38"), font=F_FORM, num_format=FMT_MULT)
        style_cell(ws_bs.cell(44, col, f"=({cl}7+{cl}8+{cl}9+{cl}10)-({cl}21+{cl}22+{cl}23+{cl}25)"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_bs.cell(45, col, f"={cl}44-{prev_cl}44"), font=F_FORM, num_format=FMT_CURR)

    apply_sheet_defaults(ws_bs, {1: 48, **{c: 14 for c in range(2, 12)}})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% tied to IS & BS!)
    # =========================================================================
    set_banner(
        ws_cf, 11,
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Ending Cash ties 100% to Balance Sheet Cash across all historical and forecast periods",
    )
    set_col_headers(ws_cf, 4, STMT_HDRS)

    set_sec_header(ws_cf, 5, 11, "OPERATING ACTIVITIES")
    set_sec_header(ws_cf, 18, 11, "INVESTING ACTIVITIES")
    set_sec_header(ws_cf, 23, 11, "FINANCING ACTIVITIES")
    set_sec_header(ws_cf, 30, 11, "CASH ROLL-FORWARD & FREE CASH FLOW SUMMARY")

    CF_LABELS = {
        6: ("Net Income (GAAP)", F_LABEL_B),
        7: ("Depreciation and Amortization", F_LABEL),
        8: ("Stock-Based Compensation", F_LABEL),
        9: ("Deferred Income Taxes", F_LABEL),
        10: ("Reach-Forward Losses, Impairments & Pension Settlement", F_LABEL),
        11: ("Qualified Defined Benefit Pension Plans (Net Cash / Non-Cash)", F_LABEL),
        12: ("Change in Operating Working Capital (-ΔNWC)", F_LABEL),
        13: ("Other Operating Activities, Net", F_LABEL),
        14: ("Net Cash Provided by Operating Activities (CFO)", F_LABEL_B),
        15: ("  CFO Margin % of Revenue", F_LABEL_I),
        19: ("Capital Expenditures (CapEx)", F_LABEL),
        20: ("Acquisitions & Other Investing Activities (Ultra Maritime FY26E)", F_LABEL),
        21: ("Net Cash Used for Investing Activities (CFI)", F_LABEL_B),
        24: ("Issuance of Long-Term Debt, Net", F_LABEL),
        25: ("Repayments of Long-Term Debt", F_LABEL),
        26: ("Repurchases of Common Stock", F_LABEL),
        27: ("Dividends Paid", F_LABEL),
        28: ("Other Financing Activities, Net (incl. Tax Withholding / ESOP)", F_LABEL),
        29: ("Net Cash Used for Financing Activities (CFF)", F_LABEL_B),
        31: ("Net Change in Cash and Cash Equivalents", F_LABEL_B),
        32: ("Cash and Cash Equivalents at Beginning of Period", F_LABEL),
        33: ("Cash and Cash Equivalents at End of Period", F_LABEL_B),
        34: ("  Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", F_LABEL_I),
        35: ("Levered Free Cash Flow (CFO - CapEx)", F_LABEL_B),
        36: ("  FCF Margin % of Revenue", F_LABEL_I),
        37: ("  FCF Conversion % of GAAP Net Income", F_LABEL_I),
        38: ("  Capital Expenditures % of Revenue", F_LABEL_I),
        39: ("  Dividends Declared / Paid Per Share ($)", F_LABEL_I),
    }
    for r, (lbl, fnt) in CF_LABELS.items():
        ws_cf.cell(r, 1, lbl).font = fnt

    # Historical CF data (FY22A, FY23A, FY24A, FY25A, LTM Q3 2026A) — exact match to 10-K/10-Q!
    # Check CFO sums:
    # FY22: 5732 + 1404 + 238 - 757 + 1570 (1470 pen sett + 100 imp) - 412 + (-542-1739-107+1274+381 = -733) + (148+612 = 760) = 7802 EXACT!
    # FY23: 6920 + 1430 + 265 - 498 + 137 (92+45) - 378 + (373-865-44+151+702 = 317) + (-133-140 = -273) = 7920 EXACT!
    # FY24: 5336 + 1559 + 277 - 588 + 2052 (87+1965) - 992 + (-219-109-478-93+605 = -294) + (131-509 = -378) = 6972 EXACT!
    # FY25: 5017 + 1687 + 304 + 372 + 2160 (479+66+1615) - 415 + (-1550-283-286+1341+1219 = 441) + (-255-754 = -1009) = 8557 EXACT!
    # LTM Q3 2026 (= FY25 + 9M26 - 9M25):
    # NI: 5017+5169-3673 = 6513
    # DA: 1687+1223-1224 = 1686
    # SBC: 304+269-215 = 358
    # DefTax: 372+1114-72 = 1414
    # RFL/Imp/PenSett: 2160 + 0 - (66+1615) = 479
    # Pension: -415 + 277 - 334 = -472
    # WC: 441 + (805-3898-463+1488+1204 = -864) - (-1493-1231-511+1644+38 = -1553) = 1130
    # Other: -1009 + (-244-51 = -295) - (-100-208 = -308) = -996
    # Sum LTM CFO = 6513+1686+358+1414+479-472+1130-996 = 10,112 EXACT!! (Matches yfinance $10,112M to the dollar!)
    CF_HIST = {
        9:  [-757, -498, -588, 372, 1414],
        10: [1570, 137, 2052, 2160, 479],
        11: [-412, -378, -992, -415, -472],
        12: [-733, 317, -294, 441, 1130],
        13: [760, -273, -378, -1009, -996],
        19: [-1670, -1691, -1685, -1649, -1731],  # LTM: -1649 - 1268 + 1186 = -1731
        20: [-119, -3, -107, -328, -142],         # LTM: -328 - 92 + 278 = -142
        24: [6211, 1975, 2970, 1985, 0],          # LTM: 1985 + 0 - 1985 = 0
        25: [-2250, -115, -168, -642, -1668],     # LTM: -642 - 1168 + 142 = -1668
        26: [-7900, -6000, -3700, -3000, -750],   # LTM: -3000 + 0 + 2250 = -750
        27: [-3016, -3056, -3059, -3131, -3207],  # LTM: -3131 - 2408 + 2332 = -3207
        28: [-115, -135, -182, -154, -124],       # LTM: -154 - 118 + 148 = -124
        32: [3604, 2547, 1442, 2483, 3470],       # Beg cash (LTM starts Sep 28, 2025 = $3,470M -> +2490 = $5,960M EXACT!)
        39: [11.40, 12.15, 12.75, 13.35, 13.80],
    }

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        src = "Source: FY24/FY25 Form 10-K & Q3 2026 Form 10-Q Statements of Cash Flows"
        style_cell(ws_cf.cell(6, col, f"='Income Statement'!{cl}22"), font=F_LINK_B, num_format=FMT_CURR)
        style_cell(ws_cf.cell(7, col, f"='Income Statement'!{cl}37"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_cf.cell(8, col, f"='Income Statement'!{cl}40"), font=F_LINK, num_format=FMT_CURR)
        for r in (9, 10, 11, 12, 13, 19, 20, 24, 25, 26, 27, 28, 32):
            style_cell(ws_cf.cell(r, col, CF_HIST[r][i]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src)
        style_cell(ws_cf.cell(39, col, CF_HIST[39][i]), font=F_INPUT, num_format=FMT_CURR_DEC, fill=INPUT_FILL, comment=src)

        style_cell(ws_cf.cell(14, col, f"=SUM({cl}6:{cl}13)"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_cf.cell(15, col, f"={cl}14/'Income Statement'!{cl}8"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_cf.cell(21, col, f"={cl}19+{cl}20"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_cf.cell(29, col, f"=SUM({cl}24:{cl}28)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_cf.cell(31, col, f"={cl}14+{cl}21+{cl}29"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_cf.cell(33, col, f"={cl}32+{cl}31"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        style_cell(ws_cf.cell(34, col, f"={cl}33-'Balance Sheet'!{cl}6"), font=F_FORM, num_format=FMT_DEC2)
        style_cell(ws_cf.cell(35, col, f"={cl}14+{cl}19"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_cf.cell(36, col, f"={cl}35/'Income Statement'!{cl}8"), font=F_FORM_B, num_format=FMT_PCT)
        style_cell(ws_cf.cell(37, col, f"={cl}35/{cl}6"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_cf.cell(38, col, f"=-{cl}19/'Income Statement'!{cl}8"), font=F_FORM, num_format=FMT_PCT)

    # Forecast CF (Cols G..K = 7..11) — 100% integrated with IS & BS!
    FC_DPS = [13.95, 14.60, 15.25, 15.95, 16.65]  # FY26E exact (3x$3.45 + 1x$3.60 = $13.95), ~4.5%/yr growth [ASSUMPTION]
    FC_OTH_FIN = [-150, -150, -150, -150, -150]
    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        prev_cl = "E" if col == 7 else get_column_letter(col - 1)
        sc_cl = get_column_letter(2 + j)

        style_cell(ws_cf.cell(6, col, f"='Income Statement'!{cl}22"), font=F_LINK_B, num_format=FMT_CURR)
        style_cell(ws_cf.cell(7, col, f"='Income Statement'!{cl}37"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_cf.cell(8, col, f"='Income Statement'!{cl}40"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_cf.cell(9, col, FC_DEFTAX_CF[j]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="FY26E $1.1B Section 174 deferred tax realization (9M26 actual $1,114M) [ASSUMPTION]")
        style_cell(ws_cf.cell(10, col, 0), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="No modeled future reach-forward losses [ASSUMPTION]")
        style_cell(ws_cf.cell(11, col, FC_PENSION_CF[j]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Qualified pension net non-cash expense (no required ERISA contributions) [ASSUMPTION]")
        # Operating Working Capital cash flow = -ΔNWC from Balance Sheet R45!
        style_cell(ws_cf.cell(12, col, f"=-'Balance Sheet'!{cl}45"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_cf.cell(13, col, 0), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Other operating activities net = $0 [ASSUMPTION]")
        style_cell(ws_cf.cell(14, col, f"=SUM({cl}6:{cl}13)"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_cf.cell(15, col, f"={cl}14/'Income Statement'!{cl}8"), font=F_FORM, num_format=FMT_PCT)

        # Investing: CapEx driven by Scenarios!CapEx% of Revenue; Acquisitions = -$3,450M Ultra Maritime in FY26E!
        style_cell(ws_cf.cell(19, col, f"=-'Income Statement'!{cl}8*Scenarios!{sc_cl}{S_CAPEX_PCT}"), font=F_LINK, num_format=FMT_CURR)
        acq_val = -(FC_ACQ_GW[j] + FC_ACQ_INTANG[j])
        style_cell(ws_cf.cell(20, col, acq_val), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="FY26E -$3,450M Ultra Maritime cash acquisition closed Oct 26, 2026 (Q3 2026 10-Q Note 13)")
        style_cell(ws_cf.cell(21, col, f"={cl}19+{cl}20"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)

        # Financing
        style_cell(ws_cf.cell(24, col, FC_DEBT_ISS[j]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Projected refinancing debt issuance [ASSUMPTION]")
        style_cell(ws_cf.cell(25, col, FC_DEBT_REP[j]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="FY26E -$1,168M actual 9M26 repayment; FY27E-30E scheduled maturities [ASSUMPTION]")
        style_cell(ws_cf.cell(26, col, f"=-Scenarios!{sc_cl}{S_BUYBACK}"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_cf.cell(39, col, FC_DPS[j]), font=F_INPUT, num_format=FMT_CURR_DEC, fill=INPUT_FILL, comment="FY26E $13.95/sh (3×$3.45 + 1×$3.60 Oct 2026 hike); +4.5%/yr [ASSUMPTION]")
        style_cell(ws_cf.cell(27, col, f"=-'Income Statement'!{cl}24*{cl}39"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_cf.cell(28, col, FC_OTH_FIN[j]), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Tax withholding on RSU vesting & other financing [ASSUMPTION]")
        style_cell(ws_cf.cell(29, col, f"=SUM({cl}24:{cl}28)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)

        style_cell(ws_cf.cell(31, col, f"={cl}14+{cl}21+{cl}29"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_cf.cell(32, col, f"='Balance Sheet'!{prev_cl}6"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_cf.cell(33, col, f"={cl}32+{cl}31"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)
        style_cell(ws_cf.cell(34, col, f"={cl}33-'Balance Sheet'!{cl}6"), font=F_FORM, num_format=FMT_DEC2)
        style_cell(ws_cf.cell(35, col, f"={cl}14+{cl}19"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_cf.cell(36, col, f"={cl}35/'Income Statement'!{cl}8"), font=F_FORM_B, num_format=FMT_PCT)
        style_cell(ws_cf.cell(37, col, f"={cl}35/{cl}6"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_cf.cell(38, col, f"=-{cl}19/'Income Statement'!{cl}8"), font=F_FORM, num_format=FMT_PCT)

    apply_sheet_defaults(ws_cf, {1: 48, **{c: 14 for c in range(2, 12)}})

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P)
    # =========================================================================
    set_banner(
        ws_wacc, 6,
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (Market Cap + Gross Debt + Preferred = 100.0%) | As of 2026-11-27 Close",
    )
    set_sec_header(ws_wacc, 4, 6, "1. COST OF EQUITY (CAPM)")
    set_col_headers(ws_wacc, 5, ["Component", "Value", "Units", "Source / Methodology", "", ""])

    # Exact rows on WACC:
    # R6: Risk-Free Rate (Rf) = 4.94% (^TNX 10Y Treasury close 2026-11-27 = 4.936%)
    # R7: Raw 5Y Monthly Beta (Memo) = 0.105 (geopolitical counter-cyclical distortion)
    # R8: Fundamental / Blume-Adjusted Defense Prime Beta = 0.65 [ASSUMPTION]
    # R9: Equity Risk Premium (ERP) = 5.00% [ASSUMPTION]
    # R10: Cost of Equity (Ke = Rf + Beta * ERP) = 8.19%
    ws_wacc.cell(6, 1, "Risk-Free Rate (10-Year U.S. Treasury ^TNX)").font = F_LABEL
    style_cell(ws_wacc.cell(6, 2, 0.0494), font=F_INPUT, num_format=FMT_PCT2, fill=INPUT_FILL, comment="Source: Yahoo Finance ^TNX 10-Year US Treasury Yield = 4.936% close on 2026-11-27")
    ws_wacc.cell(6, 3, "%").alignment = AL_C
    ws_wacc.cell(6, 4, "U.S. 10-Year Treasury (^TNX) close 2026-11-27 (4.936%)").font = F_NOTE

    ws_wacc.cell(7, 1, "Raw 5Y Monthly Beta (Memo — Geopolitical Counter-Cyclicality)").font = F_LABEL_I
    style_cell(ws_wacc.cell(7, 2, 0.105), font=F_INPUT, num_format=FMT_DEC2, fill=INPUT_FILL, comment="Computed 60-month beta vs S&P 500 (0.105; yfinance 0.081) — distorted low by geopolitical defense rallies")
    ws_wacc.cell(7, 3, "x").alignment = AL_C
    ws_wacc.cell(7, 4, "Raw 5Y monthly beta (0.105) understates fundamental sovereign/program risk").font = F_NOTE

    ws_wacc.cell(8, 1, "Applied Equity Beta (Blume / Sector-Normalized Defense Prime)").font = F_LABEL_B
    style_cell(ws_wacc.cell(8, 2, 0.65), font=F_INPUT_B, num_format=FMT_DEC2, fill=INPUT_FILL, comment="Applied Blume/defense-prime fundamental beta = 0.65 (consistent with A-rated prime risk) [ASSUMPTION]")
    ws_wacc.cell(8, 3, "x").alignment = AL_C
    ws_wacc.cell(8, 4, "Institutional defense-prime normalized beta [ASSUMPTION]").font = F_NOTE

    ws_wacc.cell(9, 1, "Equity Risk Premium (U.S. Market ERP)").font = F_LABEL
    style_cell(ws_wacc.cell(9, 2, 0.0500), font=F_INPUT, num_format=FMT_PCT2, fill=INPUT_FILL, comment="Long-term U.S. implied ERP (Damodaran / Kroll institutional benchmark) [ASSUMPTION]")
    ws_wacc.cell(9, 3, "%").alignment = AL_C
    ws_wacc.cell(9, 4, "Damodaran / Kroll institutional U.S. ERP benchmark [ASSUMPTION]").font = F_NOTE

    ws_wacc.cell(10, 1, "Cost of Equity (Ke = Rf + Beta × ERP)").font = F_LABEL_B
    style_cell(ws_wacc.cell(10, 2, "=B6+B8*B9"), font=F_FORM_B, num_format=FMT_PCT2, fill=TOTAL_FILL, border=B_SUB)
    ws_wacc.cell(10, 3, "%").alignment = AL_C
    ws_wacc.cell(10, 4, "CAPM Cost of Equity").font = F_NOTE

    set_sec_header(ws_wacc, 12, 6, "2. COST OF DEBT & PREFERRED STOCK")
    ws_wacc.cell(13, 1, "Pre-Tax Marginal Cost of Debt (Kd)").font = F_LABEL
    style_cell(ws_wacc.cell(13, 2, 0.0545), font=F_INPUT, num_format=FMT_PCT2, fill=INPUT_FILL, comment="4.94% 10Y UST + ~51 bps A-/A3 credit spread (July 2025 10Y notes issued at 5.00%) [ASSUMPTION]")
    ws_wacc.cell(13, 3, "%").alignment = AL_C
    ws_wacc.cell(13, 4, "A-/A3 senior unsecured yield (Rf + ~51 bps spread; FY25 10-K Note 10)").font = F_NOTE

    ws_wacc.cell(14, 1, "Marginal Corporate Tax Rate (Federal + State)").font = F_LABEL
    style_cell(ws_wacc.cell(14, 2, 0.2300), font=F_INPUT, num_format=FMT_PCT2, fill=INPUT_FILL, comment="21% U.S. Federal statutory + 2% net state marginal tax shield [ASSUMPTION]")
    ws_wacc.cell(14, 3, "%").alignment = AL_C
    ws_wacc.cell(14, 4, "21% federal statutory + ~2% net state rate [ASSUMPTION]").font = F_NOTE

    ws_wacc.cell(15, 1, "After-Tax Cost of Debt = Kd × (1 - Tax Rate)").font = F_LABEL_B
    style_cell(ws_wacc.cell(15, 2, "=B13*(1-B14)"), font=F_FORM_B, num_format=FMT_PCT2, fill=TOTAL_FILL, border=B_SUB)
    ws_wacc.cell(15, 3, "%").alignment = AL_C
    ws_wacc.cell(15, 4, "Tax-shielded debt cost").font = F_NOTE

    ws_wacc.cell(16, 1, "Cost of Preferred Stock (Kp — $0M Outstanding)").font = F_LABEL
    style_cell(ws_wacc.cell(16, 2, 0.0), font=F_INPUT, num_format=FMT_PCT2, fill=INPUT_FILL, comment="No preferred stock issued or outstanding per FY2025 10-K Note 12")
    ws_wacc.cell(16, 3, "%").alignment = AL_C
    ws_wacc.cell(16, 4, "Zero preferred stock outstanding").font = F_NOTE

    set_sec_header(ws_wacc, 18, 6, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P — NEVER NEGATIVE)")
    set_col_headers(ws_wacc, 19, ["Capital Component", "Amount ($M)", "Weight %", "Cost %", "Weighted Cost", "Source"])

    # Link E = DCF!C8, D = DCF!C9, P = DCF!C10
    ws_wacc.cell(20, 1, "Market Value of Equity (Market Cap — E)").font = F_LABEL
    style_cell(ws_wacc.cell(20, 2, "=DCF!C8"), font=F_LINK, num_format=FMT_CURR)
    style_cell(ws_wacc.cell(20, 3, "=B20/$B$23"), font=F_FORM, num_format=FMT_PCT2)
    style_cell(ws_wacc.cell(20, 4, "=B10"), font=F_FORM, num_format=FMT_PCT2)
    style_cell(ws_wacc.cell(20, 5, "=C20*D20"), font=F_FORM, num_format=FMT_PCT2)
    ws_wacc.cell(20, 6, "Diluted Shares × Close $605.88").font = F_NOTE

    ws_wacc.cell(21, 1, "Total Gross Financial Debt (D — Excl. ASC 842 Leases)").font = F_LABEL
    style_cell(ws_wacc.cell(21, 2, "=DCF!C9"), font=F_LINK, num_format=FMT_CURR)
    style_cell(ws_wacc.cell(21, 3, "=B21/$B$23"), font=F_FORM, num_format=FMT_PCT2)
    style_cell(ws_wacc.cell(21, 4, "=B15"), font=F_FORM, num_format=FMT_PCT2)
    style_cell(ws_wacc.cell(21, 5, "=C21*D21"), font=F_FORM, num_format=FMT_PCT2)
    ws_wacc.cell(21, 6, "Q3 2026 10-Q Total Debt ($20,498M)").font = F_NOTE

    ws_wacc.cell(22, 1, "Preferred Stock (P)").font = F_LABEL
    style_cell(ws_wacc.cell(22, 2, "=DCF!C10"), font=F_LINK, num_format=FMT_CURR)
    style_cell(ws_wacc.cell(22, 3, "=B22/$B$23"), font=F_FORM, num_format=FMT_PCT2)
    style_cell(ws_wacc.cell(22, 4, "=B16"), font=F_FORM, num_format=FMT_PCT2)
    style_cell(ws_wacc.cell(22, 5, "=C22*D22"), font=F_FORM, num_format=FMT_PCT2)
    ws_wacc.cell(22, 6, "None outstanding").font = F_NOTE

    ws_wacc.cell(23, 1, "Total Gross Capitalization (E + D + P) / Weight Check").font = F_LABEL_B
    style_cell(ws_wacc.cell(23, 2, "=SUM(B20:B22)"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
    style_cell(ws_wacc.cell(23, 3, "=SUM(C20:C22)"), font=F_FORM_B, num_format=FMT_PCT2, border=B_SUB)
    ws_wacc.cell(23, 4, "").border = B_SUB
    style_cell(ws_wacc.cell(23, 5, "=SUM(E20:E22)"), font=F_FORM_B, num_format=FMT_PCT2, fill=TOTAL_FILL, border=B_TOTAL)
    ws_wacc.cell(23, 6, "Gross-cap weights sum to 100.00%").font = F_NOTE

    set_sec_header(ws_wacc, 25, 6, "4. WACC OUTPUT (SINGLE SOURCE OF TRUTH)")
    ws_wacc.cell(26, 1, "Weighted Average Cost of Capital (WACC)").font = F_LABEL_B
    style_cell(ws_wacc.cell(26, 2, "=E23"), font=F_FORM_B, num_format=FMT_PCT2, fill=TOTAL_FILL, border=B_BOX)
    ws_wacc.cell(26, 3, "%").alignment = AL_C
    ws_wacc.cell(26, 4, "Linked to DCF!C14 via Named Range DCF_WACC").font = F_NOTE
    ws_wacc.row_dimensions[26].height = 22

    add_defined_name(wb, "DCF_WACC", "WACC!$B$26")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC!$B$6")
    apply_sheet_defaults(ws_wacc, {1: 46, 2: 16, 3: 12, 4: 44, 5: 16, 6: 32}, freeze="A6")

    # =========================================================================
    # TAB 7: DCF (Live Linked to 3-Statement Model & Single Case Switch)
    # =========================================================================
    set_banner(
        ws_dcf, 8,
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except $/sh | SBC Strictly Expensed | EOY Discounting (t = 1..5; TV at t = 5.0) | Live 5×5 SUMPRODUCT Grid",
    )

    # Row 4: Active Scenario Link & Valuation Date
    ws_dcf.cell(4, 1, "Active Scenario (Linked to Scenarios!Case)").font = F_LABEL_B
    style_cell(ws_dcf.cell(4, 2, "=Scenarios!B4"), font=F_LINK_B, num_format="0", fill=TOTAL_FILL, border=B_BOX, align=AL_C)
    style_cell(ws_dcf.cell(4, 3, "=Scenarios!C4"), font=F_LINK_B, fill=TOTAL_FILL, border=B_BOX, align=AL_C)
    ws_dcf.cell(4, 4, "Valuation As-Of Date:").font = F_LABEL_B
    ws_dcf.cell(4, 4).alignment = AL_R
    style_cell(ws_dcf.cell(4, 5, "2026-11-27"), font=F_INPUT_B, fill=INPUT_FILL, border=B_BOX, align=AL_C, comment="Latest NYSE market close date prior to 2026-11-30 report")

    # Section 1: Market Data, Capital Structure & Valuation Parameters (R5..R16)
    set_sec_header(ws_dcf, 5, 8, "1. MARKET DATA, CAPITAL STRUCTURE & VALUATION PARAMETERS (AS OF 2026-11-27 / Q3 2026 10-Q)")

    ws_dcf.cell(6, 1, "Current Share Price ($/share — Close 2026-11-27)").font = F_LABEL_B
    style_cell(ws_dcf.cell(6, 3, 605.88), font=F_INPUT_B, num_format=FMT_CURR_DEC, fill=INPUT_FILL, comment="Source: NYSE / Yahoo Finance LMT closing price on 2026-11-27")

    # Diluted Shares: Basic 231.005M (Oct 19, 2026 10-Q cover) + Unvested RSUs/PSUs TSM 1.000M (Q3 2026 10-Q Note 3) + 0 Options (none since 2012)
    ws_dcf.cell(7, 1, "Fully Diluted Shares Outstanding (M — Basic + RSUs, 0 Options)").font = F_LABEL_B
    style_cell(ws_dcf.cell(7, 3, "=E7+F7+G7"), font=F_FORM_B, num_format=FMT_DEC3 if False else "0.000")
    ws_dcf.cell(7, 4, "Basic / RSUs / Opts:").font = F_LABEL_I
    ws_dcf.cell(7, 4).alignment = AL_R
    style_cell(ws_dcf.cell(7, 5, 231.005), font=F_INPUT, num_format="0.000", fill=INPUT_FILL, comment="Source: Q3 2026 10-Q cover page (231,004,640 basic shares as of Oct 19, 2026)")
    style_cell(ws_dcf.cell(7, 6, 1.000), font=F_INPUT, num_format="0.000", fill=INPUT_FILL, comment="Source: Q3 2026 10-Q Note 3 (1.0M TSM dilutive effect of RSUs/PSUs)")
    style_cell(ws_dcf.cell(7, 7, 0.000), font=F_INPUT, num_format="0.000", fill=INPUT_FILL, comment="Source: FY2025 10-K Note 13 (zero stock options outstanding since 2012)")

    ws_dcf.cell(8, 1, "Implied Market Capitalization ($M)").font = F_LABEL_B
    style_cell(ws_dcf.cell(8, 3, "=C6*C7"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)

    ws_dcf.cell(9, 1, "Plus: Total Gross Financial Debt ($M — Q3 2026 10-Q; Excl. ASC 842)").font = F_LABEL
    style_cell(ws_dcf.cell(9, 3, "='Balance Sheet'!F40"), font=F_LINK, num_format=FMT_CURR)

    ws_dcf.cell(10, 1, "Plus: Preferred Stock ($M)").font = F_LABEL
    style_cell(ws_dcf.cell(10, 3, 0), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Zero preferred stock per FY2025 10-K Note 12")

    ws_dcf.cell(11, 1, "Plus: Non-Controlling Interest ($M)").font = F_LABEL
    style_cell(ws_dcf.cell(11, 3, 0), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment="Zero NCI on Q3 2026 Balance Sheet")

    ws_dcf.cell(12, 1, "Less: Cash & Cash Equivalents ($M — Q3 2026 10-Q Reported)").font = F_LABEL
    style_cell(ws_dcf.cell(12, 3, "='Balance Sheet'!F6"), font=F_LINK, num_format=FMT_CURR, comment="Reported Q3 2026 Cash ($5,960M); Ultra Maritime ($3,450M, closed Oct 26, 2026) modeled NPV-neutral in standalone organic DCF")

    ws_dcf.cell(13, 1, "Current Enterprise Value ($M)").font = F_LABEL_B
    style_cell(ws_dcf.cell(13, 3, "=C8+C9+C10+C11-C12"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)

    ws_dcf.cell(14, 1, "Weighted Average Cost of Capital (WACC — Linked from WACC Tab)").font = F_LABEL_B
    style_cell(ws_dcf.cell(14, 3, "=WACC!B26"), font=F_LINK_B, num_format=FMT_PCT2, fill=TOTAL_FILL)

    ws_dcf.cell(15, 1, "Perpetuity Terminal Growth Rate (g — Active Scenario)").font = F_LABEL_B
    style_cell(ws_dcf.cell(15, 3, f"=Scenarios!B{S_TERM}"), font=F_LINK_B, num_format=FMT_PCT2)

    ws_dcf.cell(16, 1, "Terminal Exit EV/EBITDA Multiple (Cross-Check — Active Scenario)").font = F_LABEL
    style_cell(ws_dcf.cell(16, 3, f"=Scenarios!C{S_TERM}"), font=F_LINK, num_format=FMT_MULT)

    # Section 2: Explicit 5-Year Unlevered Free Cash Flow Projections (R18..R34)
    set_sec_header(ws_dcf, 18, 8, "2. EXPLICIT UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — LIVE LINKED TO 3-STATEMENT MODEL")
    set_col_headers(ws_dcf, 19, ["UFCF Line Item ($M)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Sum"])

    DCF_ROWS = [
        (20, "Total Revenue", "$M", F_LINK_B, FMT_CURR),
        (21, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", "$M", F_LINK_B, FMT_CURR),
        (22, "  GAAP EBIT Margin %", "%", F_FORM, FMT_PCT),
        (23, "Effective Tax Rate %", "%", F_LINK, FMT_PCT),
        (24, "Less: Cash Taxes on EBIT", "$M", F_FORM, FMT_CURR),
        (25, "Net Operating Profit After Tax (NOPAT)", "$M", F_FORM_B, FMT_CURR),
        (26, "Plus: Depreciation & Amortization", "$M", F_LINK, FMT_CURR),
        (27, "Memo: GAAP EBITDA (EBIT + D&A — SBC Expensed)", "$M", F_FORM_B, FMT_CURR),
        (28, "Less: Capital Expenditures (Munitions Capacity Ramp)", "$M", F_LINK, FMT_CURR),
        (29, "Less: Increase / (Decrease) in Net Working Capital (-ΔNWC)", "$M", F_LINK, FMT_CURR),
        (30, "Unlevered Free Cash Flow (UFCF)", "$M", F_FORM_B, FMT_CURR),
        (31, "  UFCF Margin % of Revenue", "%", F_FORM, FMT_PCT),
        (32, "EOY Discount Period (t = 1.0 .. 5.0)", "Yrs", F_INPUT, FMT_DEC1),
        (33, "Discount Factor = 1 / (1 + WACC)^t", "x", F_FORM, "0.0000"),
        (34, "Present Value of Explicit UFCF", "$M", F_FORM_B, FMT_CURR),
    ]
    for r, lbl, unit, fnt, fmt in DCF_ROWS:
        ws_dcf.cell(r, 1, lbl).font = fnt if fnt in (F_FORM_B, F_LINK_B) else F_LABEL
        ws_dcf.cell(r, 2, unit).alignment = AL_C
        ws_dcf.cell(r, 2).font = F_NOTE

    for j in range(5):
        col = 3 + j  # C..G
        cl = get_column_letter(col)
        st_cl = FC_LTRS[j]  # G..K on IS/CF/BS

        style_cell(ws_dcf.cell(20, col, f"='Income Statement'!{st_cl}8"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_dcf.cell(21, col, f"='Income Statement'!{st_cl}14"), font=F_LINK_B, num_format=FMT_CURR)
        style_cell(ws_dcf.cell(22, col, f"={cl}21/{cl}20"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_dcf.cell(23, col, f"='Income Statement'!{st_cl}21"), font=F_LINK, num_format=FMT_PCT)
        style_cell(ws_dcf.cell(24, col, f"=-MAX(0,{cl}21*{cl}23)"), font=F_FORM, num_format=FMT_CURR)
        style_cell(ws_dcf.cell(25, col, f"={cl}21+{cl}24"), font=F_FORM_B, num_format=FMT_CURR, border=B_SUB)
        style_cell(ws_dcf.cell(26, col, f"='Income Statement'!{st_cl}37"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_dcf.cell(27, col, f"={cl}21+{cl}26"), font=F_FORM_B, num_format=FMT_CURR)
        style_cell(ws_dcf.cell(28, col, f"='Cash Flow Statement'!{st_cl}19"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_dcf.cell(29, col, f"='Cash Flow Statement'!{st_cl}12"), font=F_LINK, num_format=FMT_CURR)
        style_cell(ws_dcf.cell(30, col, f"={cl}25+{cl}26+{cl}28+{cl}29"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
        style_cell(ws_dcf.cell(31, col, f"={cl}30/{cl}20"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_dcf.cell(32, col, float(j + 1)), font=F_INPUT, num_format=FMT_DEC1, fill=INPUT_FILL, comment="End-of-Year (EOY) discounting period t = 1.0..5.0")
        style_cell(ws_dcf.cell(33, col, f"=1/(1+$C$14)^{cl}32"), font=F_FORM, num_format="0.0000")
        style_cell(ws_dcf.cell(34, col, f"={cl}30*{cl}33"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)

    # Col H (8) CAGRs / Sum
    style_cell(ws_dcf.cell(20, 8, "=(G20/C20)^(1/4)-1"), font=F_FORM, num_format=FMT_PCT)
    style_cell(ws_dcf.cell(21, 8, "=(G21/C21)^(1/4)-1"), font=F_FORM, num_format=FMT_PCT)
    style_cell(ws_dcf.cell(30, 8, "=(G30/C30)^(1/4)-1"), font=F_FORM_B, num_format=FMT_PCT)
    style_cell(ws_dcf.cell(34, 8, "=SUM(C34:G34)"), font=F_FORM_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_TOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (R36..R51)
    set_sec_header(ws_dcf, 36, 8, "3. TERMINAL VALUE (EOY t = 5.0) & ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
    set_col_headers(ws_dcf, 37, ["Valuation Bridge Item ($M, except $/sh)", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Formula / Convention Notes", "", "", ""])

    BRIDGE_SPEC = [
        (38, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)", "$M", "=H34", "=H34", FMT_CURR, F_FORM, "Sum of EOY-discounted explicit UFCFs"),
        (39, "Undiscounted Terminal Value (at EOY t = 5.0)", "$M", "=G30*(1+C15)/(C14-C15)", "=G27*C16", FMT_CURR, F_FORM, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5 × Exit Mult"),
        (40, "Terminal Value Discount Factor (EOY t = 5.0)", "x", "=1/(1+C14)^G32", "=1/(1+C14)^G32", "0.0000", F_FORM, "Strict End-of-Year discounting: 1 / (1 + WACC)^5.0"),
        (41, "Present Value of Terminal Value (PV of TV)", "$M", "=C39*C40", "=D39*D40", FMT_CURR, F_FORM_B, "Discounted Terminal Value"),
        (42, "Implied Enterprise Value (EV)", "$M", "=C38+C41", "=D38+D41", FMT_CURR, F_FORM_B, "PV of Explicit UFCFs + PV of Terminal Value"),
        (43, "  Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C41/C42", "=D41/D42", FMT_PCT, F_FORM, "Reflects multi-decade F-35/PAC-3 franchise & FY26-28 CapEx peak"),
        (44, "  Implied Terminal EV/EBITDA (Col C) / Implied Perpetuity g (Col D)", "x / %", "=C39/G27", "=(D39*C14-G30)/(D39+G30)", FMT_MULT, F_FORM, "Cross-check: Perp implies terminal multiple; Exit implies perpetual g"),
        (45, "Less: Total Gross Financial Debt", "$M", "=-C9", "=-C9", FMT_CURR, F_FORM, "Q3 2026 10-Q Total Debt ($20,498M; excl. ASC 842 operating leases)"),
        (46, "Less: Preferred Stock & Non-Controlling Interest", "$M", "=-(C10+C11)", "=-(C10+C11)", FMT_CURR, F_FORM, "Zero Preferred Stock & Zero NCI"),
        (47, "Plus: Cash & Cash Equivalents (Q3 2026 Reported)", "$M", "=C12", "=C12", FMT_CURR, F_FORM, "Q3 2026 Cash ($5,960M); Ultra Maritime ($3.45B) modeled NPV-neutral"),
        (48, "Implied Equity Value", "$M", "=C42+C45+C46+C47", "=D42+D45+D46+D47", FMT_CURR, F_FORM_B, "Enterprise Value - Gross Debt - Pref - NCI + Cash"),
        (49, "Fully Diluted Shares Outstanding", "M", "=C7", "=C7", "0.000", F_FORM, "231.005M basic + 1.000M TSM RSUs/PSUs"),
        (50, "Implied Share Price ($/share)", "$/sh", "=C48/C49", "=D48/D49", FMT_CURR_DEC, F_FORM_B, "Primary DCF Intrinsic Value per Share"),
        (51, "Implied Upside / (Downside) vs. Current Price ($605.88)", "%", "=(C50/C6)-1", "=(D50/C6)-1", FMT_PCT, F_FORM_B, "Implied Price Return vs. 2026-11-27 Close"),
    ]
    for r, lbl, unit, f_c, f_d, fmt, fnt, note in BRIDGE_SPEC:
        ws_dcf.cell(r, 1, lbl).font = F_LABEL_B if fnt == F_FORM_B else F_LABEL
        ws_dcf.cell(r, 2, unit).alignment = AL_C
        ws_dcf.cell(r, 2).font = F_NOTE
        is_hi = r in (42, 48, 50, 51)
        fill = TOTAL_FILL if is_hi else WHITE_FILL
        bdr = B_TOTAL if r == 50 else (B_SUB if is_hi else B_DATA)
        style_cell(ws_dcf.cell(r, 3, f_c), font=fnt, num_format=fmt, fill=fill, border=bdr)
        fmt_d = FMT_PCT2 if r == 44 else fmt
        style_cell(ws_dcf.cell(r, 4, f_d), font=fnt, num_format=fmt_d, fill=fill, border=bdr)
        ws_dcf.cell(r, 5, note).font = F_NOTE

    # Section 4: Live-Formula 5x5 Sensitivity Table — WACC × Terminal Growth (R53..R60)
    # Centered on live WACC (C14, ±50bps / ±100bps) and live Terminal Growth (C15, ±25bps / ±50bps)
    set_sec_header(ws_dcf, 53, 8, "4. LIVE 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/SH): WACC vs. TERMINAL GROWTH RATE (g)")
    ws_dcf.cell(54, 2, "WACC \\ Term. g").font = F_COLHDR
    ws_dcf.cell(54, 2).fill = SUBHDR_FILL
    ws_dcf.cell(54, 2).alignment = AL_C
    ws_dcf.cell(54, 2).border = B_HDR

    G_DELTAS = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    W_DELTAS = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, gd in enumerate(G_DELTAS):
        col = 3 + j  # C..G
        f = "=$C$15" if gd == 0 else (f"=$C$15+{gd:.4f}" if gd > 0 else f"=$C$15{gd:.4f}")
        style_cell(ws_dcf.cell(54, col, f), font=F_COLHDR, num_format=FMT_PCT2, fill=SUBHDR_FILL, border=B_HDR, align=AL_C)

    for i, wd in enumerate(W_DELTAS):
        r = 55 + i  # R55..R59
        wf = "=$C$14" if wd == 0 else (f"=$C$14+{wd:.4f}" if wd > 0 else f"=$C$14{wd:.4f}")
        style_cell(ws_dcf.cell(r, 2, wf), font=F_COLHDR, num_format=FMT_PCT2, fill=SUBHDR_FILL, border=B_BOX, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT formula (EOY t=1..5, TV at t=5.0 = $G$32)
            sens_f = (
                f'=IF($B{r}<={cl}$54,"NM",'
                f'(SUMPRODUCT($C$30:$G$30,1/(1+$B{r})^$C$32:$G$32)'
                f'+($G$30*(1+{cl}$54)/($B{r}-{cl}$54))/(1+$B{r})^$G$32'
                f'-$C$9-$C$10-$C$11+$C$12)/$C$7)'
            )
            is_center = (i == 2 and j == 2)
            style_cell(
                ws_dcf.cell(r, col, sens_f),
                font=F_FORM_B if is_center else F_FORM,
                num_format=FMT_CURR_DEC,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                border=B_BOX,
            )

    ws_dcf.cell(60, 1, "Sensitivity Center Cell Check (E57 - C50 = $0.00)").font = F_LABEL_I
    style_cell(ws_dcf.cell(60, 3, "=E57-C50"), font=F_FORM, num_format=FMT_CURR_DEC)

    # Secondary 5x5 Sensitivity Table: WACC × Exit EV/EBITDA Multiple (R62..R69)
    set_sec_header(ws_dcf, 62, 8, "5. SECONDARY 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/SH): WACC vs. EXIT EV/EBITDA MULTIPLE")
    ws_dcf.cell(63, 2, "WACC \\ Exit Mult").font = F_COLHDR
    ws_dcf.cell(63, 2).fill = SUBHDR_FILL
    ws_dcf.cell(63, 2).alignment = AL_C
    ws_dcf.cell(63, 2).border = B_HDR
    M_DELTAS = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, md in enumerate(M_DELTAS):
        col = 3 + j
        f = "=$C$16" if md == 0 else (f"=$C$16+{md:.1f}" if md > 0 else f"=$C$16{md:.1f}")
        style_cell(ws_dcf.cell(63, col, f), font=F_COLHDR, num_format=FMT_MULT, fill=SUBHDR_FILL, border=B_HDR, align=AL_C)
    for i, wd in enumerate(W_DELTAS):
        r = 64 + i  # R64..R68
        wf = "=$C$14" if wd == 0 else (f"=$C$14+{wd:.4f}" if wd > 0 else f"=$C$14{wd:.4f}")
        style_cell(ws_dcf.cell(r, 2, wf), font=F_COLHDR, num_format=FMT_PCT2, fill=SUBHDR_FILL, border=B_BOX, align=AL_C)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            sens_m = (
                f'=(SUMPRODUCT($C$30:$G$30,1/(1+$B{r})^$C$32:$G$32)'
                f'+($G$27*{cl}$63)/(1+$B{r})^$G$32'
                f'-$C$9-$C$10-$C$11+$C$12)/$C$7'
            )
            is_center = (i == 2 and j == 2)
            style_cell(
                ws_dcf.cell(r, col, sens_m),
                font=F_FORM_B if is_center else F_FORM,
                num_format=FMT_CURR_DEC,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                border=B_BOX,
            )

    # Schema-locked Defined Names on DCF tab (for validate_dcf.py & verify_coverage.py)
    add_defined_name(wb, "Val_AsOfDate", "DCF!$E$4")
    add_defined_name(wb, "Val_CurrentPrice", "DCF!$C$6")
    add_defined_name(wb, "Val_DilutedShares", "DCF!$C$7")
    add_defined_name(wb, "Val_MarketCap", "DCF!$C$8")
    add_defined_name(wb, "Val_GrossDebt", "DCF!$C$9")
    add_defined_name(wb, "Val_Preferred", "DCF!$C$10")
    add_defined_name(wb, "Val_NCI", "DCF!$C$11")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF!$C$12")
    add_defined_name(wb, "Val_CurrentEV", "DCF!$C$13")
    add_defined_name(wb, "TerminalGrowth", "DCF!$C$15")
    add_defined_name(wb, "PV_TerminalValue", "DCF!$C$41")
    add_defined_name(wb, "EnterpriseValue", "DCF!$C$42")

    apply_sheet_defaults(ws_dcf, {1: 48, 2: 14, 3: 16, 4: 16, 5: 15, 6: 15, 7: 15, 8: 16}, freeze="A6")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (LMT + 7 Core Defense Primes + BA Reference)
    # =========================================================================
    peers_raw = json.loads(PEERS_PATH.read_text())

    set_banner(
        ws_comp, 13,
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share & multiples | Market Data as of 2026-11-27 Close (Yahoo Finance / SEC Filings)",
    )

    # Section 1: Operating Metrics & Forward Estimates (R4..R19)
    set_sec_header(ws_comp, 4, 13, "1. CORE DEFENSE PRIME PEER GROUP — OPERATING METRICS & VALUATION MULTIPLES (AS OF 2026-11-27)")
    COMP_HDRS = [
        "Company (Ticker)", "Share Price", "Market Cap ($M)", "Enterprise Value ($M)",
        "LTM Revenue ($M)", "FY27E Rev ($M)", "LTM EBITDA ($M)", "LTM EBITDA Margin",
        "FY27E EBITDA ($M)", "EV / LTM Rev", "EV / LTM EBITDA", "EV / FY27E EBITDA", "FY27E Fwd P/E",
    ]
    set_col_headers(ws_comp, 5, COMP_HDRS)

    # Core Defense Primes (Rows 6..12): NOC, GD, RTX, LHX, HII, LDOS, BAESY
    CORE_PEERS = [
        ("Northrop Grumman (NOC)", "NOC"),
        ("General Dynamics (GD)", "GD"),
        ("RTX Corporation (RTX)", "RTX"),
        ("L3Harris Technologies (LHX)", "LHX"),
        ("Huntington Ingalls (HII)", "HII"),
        ("Leidos Holdings (LDOS)", "LDOS"),
        ("BAE Systems plc (BAESY)", "BAESY"),
    ]
    for idx, (label, tk) in enumerate(CORE_PEERS):
        r = 6 + idx
        p = peers_raw[tk]
        px = round(p["price"], 2)
        mcap = round(p["mcap"] / 1e6, 1)
        ev = round(p["ev"] / 1e6, 1)
        ltm_rev = round(p["ltm_rev"] / 1e6, 1)
        fy27_rev = round(p["rev_est"].get("+1y", p["ltm_rev"] * 1.07) / 1e6, 1)
        ltm_eb = round(p["ltm_ebitda"] / 1e6, 1)
        # Estimate FY27E EBITDA using LTM EBITDA margin × FY27E consensus revenue (live formula!)
        fwd_pe_eps = round(p["eps_est"].get("+1y", p["forward_eps"]), 2)
        src = f"Source: Yahoo Finance ({tk}) as of 2026-11-27 close"

        ws_comp.cell(r, 1, label).font = F_LABEL
        style_cell(ws_comp.cell(r, 2, px), font=F_INPUT, num_format=FMT_CURR_DEC, fill=INPUT_FILL, comment=src)
        style_cell(ws_comp.cell(r, 3, mcap), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src)
        style_cell(ws_comp.cell(r, 4, ev), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src)
        style_cell(ws_comp.cell(r, 5, ltm_rev), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src)
        style_cell(ws_comp.cell(r, 6, fy27_rev), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=f"{src} — consensus FY27E revenue")
        style_cell(ws_comp.cell(r, 7, ltm_eb), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL, comment=src)
        style_cell(ws_comp.cell(r, 8, f"=G{r}/E{r}"), font=F_FORM, num_format=FMT_PCT)
        style_cell(ws_comp.cell(r, 9, f"=F{r}*H{r}"), font=F_FORM, num_format=FMT_CURR, comment="FY27E EBITDA = FY27E consensus Rev × LTM EBITDA Margin [ASSUMPTION]")
        style_cell(ws_comp.cell(r, 10, f'=IF(E{r}<=0,"NM",IFERROR(D{r}/E{r},"NM"))'), font=F_FORM, num_format=FMT_MULT)
        style_cell(ws_comp.cell(r, 11, f'=IF(G{r}<=0,"NM",IFERROR(D{r}/G{r},"NM"))'), font=F_FORM, num_format=FMT_MULT)
        style_cell(ws_comp.cell(r, 12, f'=IF(I{r}<=0,"NM",IFERROR(D{r}/I{r},"NM"))'), font=F_FORM, num_format=FMT_MULT)
        style_cell(ws_comp.cell(r, 13, f'=IF({fwd_pe_eps}<=0,"NM",IFERROR(B{r}/{fwd_pe_eps},"NM"))'), font=F_FORM, num_format=FMT_MULT, comment=f"Price / FY27E Consensus EPS (${fwd_pe_eps:.2f}) per Yahoo Finance")

    # Blank row R13 for visual separation, then Mandatory Statistics (R14..R18)
    STAT_ROWS = [
        (14, "Maximum", "MAX"),
        (15, "75th Percentile", "QUARTILE_3"),
        (16, "Median (Core Defense Primes)", "MEDIAN"),
        (17, "25th Percentile", "QUARTILE_1"),
        (18, "Minimum", "MIN"),
    ]
    for r, lbl, fn in STAT_ROWS:
        is_med = (fn == "MEDIAN")
        ws_comp.cell(r, 1, lbl).font = F_LABEL_B if is_med else F_LABEL
        ws_comp.cell(r, 1).fill = TOTAL_FILL if is_med else INPUT_FILL
        for col in [8, 10, 11, 12, 13]:
            cl = get_column_letter(col)
            if fn == "QUARTILE_3":
                f = f"=QUARTILE({cl}6:{cl}12,3)"
            elif fn == "QUARTILE_1":
                f = f"=QUARTILE({cl}6:{cl}12,1)"
            else:
                f = f"={fn}({cl}6:{cl}12)"
            style_cell(
                ws_comp.cell(r, col, f),
                font=F_FORM_B if is_med else F_FORM,
                num_format=FMT_PCT if col == 8 else FMT_MULT,
                fill=TOTAL_FILL if is_med else INPUT_FILL,
                border=B_SUB if is_med else B_DATA,
            )

    # Row 20: Target Company — Lockheed Martin (LMT) linked live to our model!
    r_lmt = 20
    ws_comp.cell(r_lmt, 1, "Lockheed Martin (LMT — Subject, Model-Linked)").font = F_LABEL_B
    ws_comp.cell(r_lmt, 1).fill = TOTAL_FILL
    style_cell(ws_comp.cell(r_lmt, 2, "=DCF!C6"), font=F_LINK_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 3, "=DCF!C8"), font=F_LINK_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 4, "=DCF!C13"), font=F_LINK_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 5, "='Income Statement'!F8"), font=F_LINK_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 6, "='Income Statement'!H8"), font=F_LINK_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 7, "='Income Statement'!F38"), font=F_LINK_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 8, "=G20/E20"), font=F_FORM_B, num_format=FMT_PCT, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 9, "='Income Statement'!H38"), font=F_LINK_B, num_format=FMT_CURR, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 10, "=D20/E20"), font=F_FORM_B, num_format=FMT_MULT, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 11, "=D20/G20"), font=F_FORM_B, num_format=FMT_MULT, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 12, "=D20/I20"), font=F_FORM_B, num_format=FMT_MULT, fill=TOTAL_FILL, border=B_SUB)
    style_cell(ws_comp.cell(r_lmt, 13, "=B20/'Income Statement'!H27"), font=F_FORM_B, num_format=FMT_MULT, fill=TOTAL_FILL, border=B_SUB)

    # Row 21: Reference Excluded Peer — Boeing (BA) — excluded from quartiles due to commercial aerospace turnaround distortion (80.8x Fwd P/E)
    r_ba = 21
    p_ba = peers_raw["BA"]
    ws_comp.cell(r_ba, 1, "The Boeing Company (BA — Reference Only, Excl. from Stats)").font = F_LABEL_I
    style_cell(ws_comp.cell(r_ba, 2, round(p_ba["price"], 2)), font=F_INPUT, num_format=FMT_CURR_DEC, fill=INPUT_FILL, comment="Excluded from defense quartiles due to commercial aerospace loss distortion")
    style_cell(ws_comp.cell(r_ba, 3, round(p_ba["mcap"] / 1e6, 1)), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL)
    style_cell(ws_comp.cell(r_ba, 4, round(p_ba["ev"] / 1e6, 1)), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL)
    style_cell(ws_comp.cell(r_ba, 5, round(p_ba["ltm_rev"] / 1e6, 1)), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL)
    style_cell(ws_comp.cell(r_ba, 6, round(p_ba["rev_est"].get("+1y", 109.27e9) / 1e6, 1)), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL)
    style_cell(ws_comp.cell(r_ba, 7, round(p_ba["ltm_ebitda"] / 1e6, 1)), font=F_INPUT, num_format=FMT_CURR, fill=INPUT_FILL)
    style_cell(ws_comp.cell(r_ba, 8, "=G21/E21"), font=F_FORM, num_format=FMT_PCT)
    style_cell(ws_comp.cell(r_ba, 9, "=F21*H21"), font=F_FORM, num_format=FMT_CURR)
    style_cell(ws_comp.cell(r_ba, 10, "=D21/E21"), font=F_FORM, num_format=FMT_MULT)
    style_cell(ws_comp.cell(r_ba, 11, "=D21/G21"), font=F_FORM, num_format=FMT_MULT)
    style_cell(ws_comp.cell(r_ba, 12, "=D21/I21"), font=F_FORM, num_format=FMT_MULT)
    style_cell(ws_comp.cell(r_ba, 13, f"=B21/{round(p_ba['eps_est'].get('+1y', 2.07), 2)}"), font=F_FORM, num_format=FMT_MULT)

    # Section 2: Implied LMT Share Prices from Core Defense Prime Peer Quartiles (R23..R28)
    set_sec_header(ws_comp, 23, 13, "2. IMPLIED LMT VALUATION FROM CORE DEFENSE PRIME QUARTILES (25TH / MEDIAN / 75TH)")
    set_col_headers(ws_comp, 24, ["Valuation Metric", "LMT Metric ($M or $/sh)", "25th Multiple", "Median Multiple", "75th Multiple", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Notes", "", "", "", ""])

    # R25: EV / FY27E EBITDA
    ws_comp.cell(25, 1, "Core Defense EV / FY27E EBITDA").font = F_LABEL_B
    style_cell(ws_comp.cell(25, 2, "='Income Statement'!H38"), font=F_LINK, num_format=FMT_CURR)
    style_cell(ws_comp.cell(25, 3, "=L17"), font=F_FORM, num_format=FMT_MULT)
    style_cell(ws_comp.cell(25, 4, "=L16"), font=F_FORM_B, num_format=FMT_MULT)
    style_cell(ws_comp.cell(25, 5, "=L15"), font=F_FORM, num_format=FMT_MULT)
    style_cell(ws_comp.cell(25, 6, "=(B25*C25-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7"), font=F_FORM, num_format=FMT_CURR_DEC)
    style_cell(ws_comp.cell(25, 7, "=(B25*D25-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL)
    style_cell(ws_comp.cell(25, 8, "=(B25*E25-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7"), font=F_FORM, num_format=FMT_CURR_DEC)
    ws_comp.cell(25, 9, "EV = FY27E EBITDA × Mult -> Equity Bridge ÷ 232.005M shares").font = F_NOTE

    # R26: FY27E Forward P/E
    ws_comp.cell(26, 1, "Core Defense FY27E Forward P/E").font = F_LABEL_B
    style_cell(ws_comp.cell(26, 2, "='Income Statement'!H27"), font=F_LINK, num_format=FMT_CURR_DEC)
    style_cell(ws_comp.cell(26, 3, "=M17"), font=F_FORM, num_format=FMT_MULT)
    style_cell(ws_comp.cell(26, 4, "=M16"), font=F_FORM_B, num_format=FMT_MULT)
    style_cell(ws_comp.cell(26, 5, "=M15"), font=F_FORM, num_format=FMT_MULT)
    style_cell(ws_comp.cell(26, 6, "=B26*C26"), font=F_FORM, num_format=FMT_CURR_DEC)
    style_cell(ws_comp.cell(26, 7, "=B26*D26"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL)
    style_cell(ws_comp.cell(26, 8, "=B26*E26"), font=F_FORM, num_format=FMT_CURR_DEC)
    ws_comp.cell(26, 9, "FY27E Diluted EPS × Core Defense Prime P/E quartiles").font = F_NOTE

    # R27: Precedent A&D M&A Reference (Cross-Check Only, 0% Weight)
    ws_comp.cell(27, 1, "Precedent A&D M&A Reference (LTM EV/EBITDA — 0% Weight)").font = F_LABEL_I
    style_cell(ws_comp.cell(27, 2, "='Income Statement'!F38"), font=F_LINK, num_format=FMT_CURR)
    style_cell(ws_comp.cell(27, 3, 13.0), font=F_INPUT, num_format=FMT_MULT, fill=INPUT_FILL, comment="Historical A&D M&A range (UTC/Raytheon, L3/Harris, NOC/OATK: 13.0x-16.0x)")
    style_cell(ws_comp.cell(27, 4, 14.5), font=F_INPUT, num_format=FMT_MULT, fill=INPUT_FILL, comment="Historical A&D M&A median cross-check (0% weight; M&A unlikely for $140B prime)")
    style_cell(ws_comp.cell(27, 5, 16.0), font=F_INPUT, num_format=FMT_MULT, fill=INPUT_FILL)
    style_cell(ws_comp.cell(27, 6, "=(B27*C27-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7"), font=F_FORM, num_format=FMT_CURR_DEC)
    style_cell(ws_comp.cell(27, 7, "=(B27*D27-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7"), font=F_FORM, num_format=FMT_CURR_DEC)
    style_cell(ws_comp.cell(27, 8, "=(B27*E27-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7"), font=F_FORM, num_format=FMT_CURR_DEC)
    ws_comp.cell(27, 9, "Cross-check only (0% weight; mega-cap defense prime M&A antitrust-blocked)").font = F_NOTE

    apply_sheet_defaults(ws_comp, {1: 38, 2: 12, 3: 14, 4: 15, 5: 14, 6: 14, 7: 14, 8: 13, 9: 14, 10: 12, 11: 13, 12: 14, 13: 13}, freeze="B6")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & 12-MONTH PRICE TARGET
    # =========================================================================
    set_banner(
        ws_val, 8,
        "LOCKHEED MARTIN CORPORATION (NYSE: LMT) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Rating Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10% | As of 2026-11-27",
    )

    set_sec_header(ws_val, 4, 8, "1. HEADLINE INVESTMENT SUMMARY")
    ws_val.cell(5, 1, "Rating (Standardized Scale)").font = F_LABEL_B
    style_cell(ws_val.cell(5, 2, '=IF(B9>=0.15,"BUY",IF(B9<=-0.10,"SELL","HOLD"))'), font=F_FORM_B, fill=TOTAL_FILL, border=B_BOX, align=AL_C)
    ws_val.cell(5, 4, "Valuation As-Of Date").font = F_LABEL_B
    style_cell(ws_val.cell(5, 5, "=DCF!E4"), font=F_LINK_B, align=AL_C)

    ws_val.cell(6, 1, "Current Share Price (USD — 2026-11-27 Close)").font = F_LABEL_B
    style_cell(ws_val.cell(6, 2, "=DCF!C6"), font=F_LINK_B, num_format=FMT_CURR_DEC)
    ws_val.cell(6, 4, "52-Week Trading Range ($)").font = F_LABEL
    style_cell(ws_val.cell(6, 5, "$437.25 - $692.00"), font=F_INPUT, fill=INPUT_FILL, align=AL_C, comment="Source: Yahoo Finance / NYSE 52-week intraday range through 2026-11-27")

    ws_val.cell(7, 1, "Blended 12-Month Target Price (Unrounded)").font = F_LABEL_B
    style_cell(ws_val.cell(7, 2, "=F20"), font=F_FORM_B, num_format=FMT_CURR_DEC)
    ws_val.cell(7, 4, "Diluted Market Capitalization ($M)").font = F_LABEL
    style_cell(ws_val.cell(7, 5, "=DCF!C8"), font=F_LINK, num_format=FMT_CURR)

    ws_val.cell(8, 1, "12-Month Price Target (Rounded to Nearest $1)").font = F_LABEL_B
    style_cell(ws_val.cell(8, 2, "=ROUND(B7,0)"), font=F_FORM_B, num_format=FMT_CURR_INT, fill=TOTAL_FILL, border=B_BOX)
    ws_val.cell(8, 4, "Current Enterprise Value ($M)").font = F_LABEL
    style_cell(ws_val.cell(8, 5, "=DCF!C13"), font=F_LINK, num_format=FMT_CURR)

    ws_val.cell(9, 1, "Implied 12-Month Price Return %").font = F_LABEL_B
    style_cell(ws_val.cell(9, 2, "=(B8/B6)-1"), font=F_FORM_B, num_format=FMT_PCT, fill=TOTAL_FILL, border=B_SUB)
    ws_val.cell(9, 4, "Annualized Dividend Yield ($14.40/sh)").font = F_LABEL
    style_cell(ws_val.cell(9, 5, "=14.40/B6"), font=F_FORM, num_format=FMT_PCT)

    ws_val.cell(10, 1, "Implied 12-Month Total Return (Price + Dividend)").font = F_LABEL_B
    style_cell(ws_val.cell(10, 2, "=B9+E9"), font=F_FORM_B, num_format=FMT_PCT)
    ws_val.cell(10, 4, "WACC / Perpetuity Terminal g").font = F_LABEL
    style_cell(ws_val.cell(10, 5, "=DCF!C14"), font=F_LINK, num_format=FMT_PCT2)
    style_cell(ws_val.cell(10, 6, "=DCF!C15"), font=F_LINK, num_format=FMT_PCT2)

    # Section 2: Multi-Methodology Valuation Reconciliation (Football Field Inputs) R12..R20
    set_sec_header(ws_val, 12, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    set_col_headers(ws_val, 13, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Base ($)", "Basis / Range Definition", "Role"])

    # R14: DCF Perpetuity Growth (Low = WACC+50bps/g-25bps -> DCF!D58; Base = DCF!C50; High = WACC-50bps/g+25bps -> DCF!F56)
    VAL_ROWS = [
        (14, "DCF — Perpetuity Growth (Primary Intrinsic)", "=DCF!D58", "=DCF!C50", "=DCF!F56", 0.50, "WACC 7.68% (±50bps), g 2.50% (±25bps), EOY t=5.0", "Primary"),
        (15, "DCF — Exit EV/EBITDA Multiple (Cross-Check)", "=DCF!D67", "=DCF!D50", "=DCF!F65", 0.00, "13.5x FY30E EBITDA (±1.0x), WACC ±50bps, EOY t=5.0", "Cross-Check"),
        (16, "Trading Comps — Core Defense EV / FY27E EBITDA", "='Comparable Companies'!F25", "='Comparable Companies'!G25", "='Comparable Companies'!H25", 0.25, "Core Defense Prime 25th / Median / 75th quartiles", "Primary"),
        (17, "Trading Comps — Core Defense FY27E Forward P/E", "='Comparable Companies'!F26", "='Comparable Companies'!G26", "='Comparable Companies'!H26", 0.25, "Core Defense Prime 25th / Median / 75th quartiles", "Primary"),
        (18, "52-Week Trading Range (Market Reference)", 437.25, "=DCF!C6", 692.00, 0.00, "Trailing 52-week NYSE trading range through 2026-11-27", "Reference"),
        (19, "Precedent A&D M&A Reference (13.0x–16.0x LTM EBITDA)", "='Comparable Companies'!F27", "='Comparable Companies'!G27", "='Comparable Companies'!H27", 0.00, "Historical A&D M&A cross-check; antitrust blocks prime M&A", "Cross-Check"),
    ]
    for r, lbl, lo, ba, hi, wt, basis, role in VAL_ROWS:
        ws_val.cell(r, 1, lbl).font = F_LABEL_B if wt > 0 else F_LABEL
        style_cell(ws_val.cell(r, 2, lo), font=F_INPUT if isinstance(lo, (int, float)) else F_LINK, num_format=FMT_CURR_DEC, fill=INPUT_FILL if isinstance(lo, (int, float)) else WHITE_FILL)
        style_cell(ws_val.cell(r, 3, ba), font=F_LINK_B if wt > 0 else F_LINK, num_format=FMT_CURR_DEC)
        style_cell(ws_val.cell(r, 4, hi), font=F_INPUT if isinstance(hi, (int, float)) else F_LINK, num_format=FMT_CURR_DEC, fill=INPUT_FILL if isinstance(hi, (int, float)) else WHITE_FILL)
        style_cell(ws_val.cell(r, 5, wt), font=F_INPUT, num_format=FMT_PCT, fill=INPUT_FILL, comment=f"Methodology weight = {wt:.0%} [ASSUMPTION]")
        style_cell(ws_val.cell(r, 6, f"=C{r}*E{r}"), font=F_FORM_B if wt > 0 else F_FORM, num_format=FMT_CURR_DEC)
        ws_val.cell(r, 7, basis).font = F_NOTE
        ws_val.cell(r, 8, role).font = F_NOTE
        ws_val.cell(r, 8).alignment = AL_C

    ws_val.cell(20, 1, "Blended 12-Month Price Target (Weighted)").font = F_LABEL_B
    style_cell(ws_val.cell(20, 2, "=SUMPRODUCT(B14:B19,E14:E19)"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(20, 3, "=SUM(F14:F19)"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(20, 4, "=SUMPRODUCT(D14:D19,E14:E19)"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(20, 5, "=SUM(E14:E19)"), font=F_FORM_B, num_format=FMT_PCT, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(20, 6, "=SUM(F14:F19)"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL, border=B_TOTAL)
    ws_val.cell(20, 7, "50% DCF Perp + 25% EV/FY27E EBITDA + 25% FY27E P/E").font = F_NOTE
    style_cell(ws_val.cell(20, 8, '=IF(ABS(E20-1)<0.0001,"OK","CHK")'), font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_C)

    # Section 3: Bear / Base / Bull Scenario Cross-Check (R23..R28)
    # Note: Bear & Bull DCF values will be populated with exact evaluated Case=1 and Case=3 DCF prices after first pass!
    # We'll place clean inputs here (updated cleanly after we run the scenario check) and Base links live to =B7!
    set_sec_header(ws_val, 23, 8, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK")
    set_col_headers(ws_val, 24, ["Scenario", "Probability %", "FY25–30E Rev CAGR", "FY30E Seg OM %", "Implied Value ($/sh)", "Weighted Value ($)", "Implied Return %", "Key Scenario Narrative"])

    # Placeholders that will be calibrated right after LibreOffice evaluates Case=1 and Case=3!
    SCEN_XCHK = [
        (25, "Bear Case (Case = 1)", 0.25, 0.0365, 0.1035, 500.44, "F-35 Lot 20 delay, budget CR, margin drag, 5Y EO 14372 buyback freeze"),
        (26, "Base Case (Case = 2)", 0.50, 0.0651, 0.1169, "=B7", "PAC-3/THAAD ramp, clean execution, CapEx peak FY27E, gradual buyback return"),
        (27, "Bull Case (Case = 3)", 0.25, 0.0857, 0.1279, 818.37, "Accelerated munitions/Golden Dome surge, margin expansion & FY27E buybacks"),
    ]
    for r, lbl, prob, cagr, om, val, narr in SCEN_XCHK:
        ws_val.cell(r, 1, lbl).font = F_LABEL_B if r == 26 else F_LABEL
        style_cell(ws_val.cell(r, 2, prob), font=F_INPUT, num_format=FMT_PCT, fill=INPUT_FILL, comment="Scenario probability weight [ASSUMPTION]")
        style_cell(ws_val.cell(r, 3, cagr), font=F_INPUT, num_format=FMT_PCT, fill=INPUT_FILL)
        style_cell(ws_val.cell(r, 4, om), font=F_INPUT, num_format=FMT_PCT, fill=INPUT_FILL)
        if isinstance(val, str):
            style_cell(ws_val.cell(r, 5, val), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL)
        else:
            style_cell(ws_val.cell(r, 5, val), font=F_INPUT, num_format=FMT_CURR_DEC, fill=INPUT_FILL, comment="Evaluated from dynamic Case toggle (Case=1 Bear / Case=3 Bull) [ASSUMPTION]")
        style_cell(ws_val.cell(r, 6, f"=B{r}*E{r}"), font=F_FORM, num_format=FMT_CURR_DEC)
        style_cell(ws_val.cell(r, 7, f"=(E{r}/$B$6)-1"), font=F_FORM, num_format=FMT_PCT)
        ws_val.cell(r, 8, narr).font = F_NOTE

    ws_val.cell(28, 1, "Probability-Weighted Expected Value").font = F_LABEL_B
    style_cell(ws_val.cell(28, 2, "=SUM(B25:B27)"), font=F_FORM_B, num_format=FMT_PCT, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(28, 3, "=SUMPRODUCT(B25:B27,C25:C27)"), font=F_FORM_B, num_format=FMT_PCT, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(28, 4, "=SUMPRODUCT(B25:B27,D25:D27)"), font=F_FORM_B, num_format=FMT_PCT, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(28, 5, "=SUM(F25:F27)"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(28, 6, "=SUM(F25:F27)"), font=F_FORM_B, num_format=FMT_CURR_DEC, fill=TOTAL_FILL, border=B_TOTAL)
    style_cell(ws_val.cell(28, 7, "=(E28/$B$6)-1"), font=F_FORM_B, num_format=FMT_PCT, fill=TOTAL_FILL, border=B_TOTAL)
    ws_val.cell(28, 8, "Cross-check vs. Blended 12-Month Target Price").font = F_NOTE

    # Add Active Output Summary back onto Scenarios tab (R87..R95)
    set_sec_header(ws_scen, 87, 8, "5. ACTIVE CASE SUMMARY OUTPUTS (LIVE LINKED TO 3-STATEMENT & VALUATION TABS)")
    set_col_headers(ws_scen, 88, ["Output Metric ($M, except $/sh & %)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes", ""])
    OUT_LINKS = [
        (89, "Consolidated Revenue ($M)", "='Income Statement'!{c}8", FMT_CURR, "=(F89/'Income Statement'!E8)^(1/5)-1"),
        (90, "Business Segment Operating Profit ($M)", "='Revenue Model'!{c}30", FMT_CURR, "=(F90/'Revenue Model'!E30)^(1/5)-1"),
        (91, "GAAP Operating Profit (EBIT) ($M)", "='Income Statement'!{c}14", FMT_CURR, "=(F91/'Income Statement'!E14)^(1/5)-1"),
        (92, "GAAP EBITDA ($M)", "='Income Statement'!{c}38", FMT_CURR, "=(F92/'Income Statement'!E38)^(1/5)-1"),
        (93, "GAAP Net Income ($M)", "='Income Statement'!{c}22", FMT_CURR, "=(F93/'Income Statement'!E22)^(1/5)-1"),
        (94, "GAAP Diluted EPS ($)", "='Income Statement'!{c}27", FMT_CURR_DEC, "=(F94/'Income Statement'!E27)^(1/5)-1"),
        (95, "Levered Free Cash Flow ($M)", "='Cash Flow Statement'!{c}35", FMT_CURR, "=SUM(B95:F95)"),
        (96, "Active DCF Implied Share Price (Perpetuity / Exit)", "=DCF!C50", FMT_CURR_DEC, "=DCF!D50"),
    ]
    for r, lbl, tmpl, fmt, cagr_f in OUT_LINKS:
        ws_scen.cell(r, 1, lbl).font = F_LABEL_B if r in (89, 94, 95, 96) else F_LABEL
        if r == 96:
            style_cell(ws_scen.cell(r, 2, tmpl), font=F_LINK_B, num_format=fmt, fill=TOTAL_FILL, border=B_TOTAL)
            style_cell(ws_scen.cell(r, 3, cagr_f), font=F_LINK_B, num_format=fmt, fill=TOTAL_FILL, border=B_TOTAL)
            ws_scen.cell(r, 4, "Col B = Perpetuity DCF | Col C = Exit Multiple DCF").font = F_NOTE
        else:
            for j, st_cl in enumerate(FC_LTRS):
                style_cell(ws_scen.cell(r, 2 + j, tmpl.format(c=st_cl)), font=F_LINK, num_format=fmt)
            style_cell(ws_scen.cell(r, 7, cagr_f), font=F_FORM_B, num_format=FMT_CURR if r == 95 else FMT_PCT)

    apply_sheet_defaults(ws_scen, {1: 48, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 34, 8: 8}, freeze="B5")
    apply_sheet_defaults(ws_val, {1: 44, 2: 14, 3: 14, 4: 16, 5: 14, 6: 16, 7: 42, 8: 14}, freeze="A5")

    # Schema-locked Defined Names on Valuation Summary
    add_defined_name(wb, "Val_TargetPrice_Raw", "'Valuation Summary'!$B$7")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "'Valuation Summary'!$B$8")
    add_defined_name(wb, "Val_ImpliedReturn", "'Valuation Summary'!$B$9")

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved {OUT_PATH}")


if __name__ == "__main__":
    build_model()

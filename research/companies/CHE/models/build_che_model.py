#!/usr/bin/env python3
"""Institutional Integrated 3-Statement + DCF + Comps + SOTP Financial Model Builder
Company: Chemed Corporation (NYSE: CHE, SEC CIK 0000019584)
Report Date: 2026-11-30 | Market Close: 2026-11-27
All dollar figures in USD Millions ($M) except per-share data, ADC, Admissions, and ratios.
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

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/CHE/data"
OUT_XLSX = REPO_ROOT / "research/companies/CHE/models/CHE_Financial_Model_2026-11-30.xlsx"
OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
B_DATA = Border(bottom=THIN)
B_TOTAL = Border(top=THIN, bottom=DOUBLE)
B_SUBTOT = Border(top=THIN, bottom=THIN)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")
AL_W = Alignment(horizontal="left", vertical="center", wrap_text=True)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD0 = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.000"
FMT_INT = "#,##0"
FMT_DAYS = "#,##0.0"

AUTHOR = "EquityResearchHarness"


def cmt(text: str) -> Comment:
    c = Comment(text, AUTHOR)
    c.width = 280
    c.height = 75
    return c


def set_cell(ws, row: int, col: int, val, *, font=F_FORM, fill=None, fmt=None, align=AL_R, border=None, comment=None):
    cell = ws.cell(row=row, column=col, value=val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if fmt is not None:
        cell.number_format = fmt
    if align is not None:
        cell.alignment = align
    if border is not None:
        cell.border = border
    if comment is not None:
        cell.comment = cmt(comment)
    return cell


def add_banner(ws, title: str, subtitle: str, max_col: int):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    set_cell(ws, 1, 1, title, font=F_BANNER, fill=NAVY_FILL, align=AL_L)
    ws.row_dimensions[1].height = 24
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    set_cell(ws, 2, 1, subtitle, font=F_NOTE, fill=SUBHDR_FILL, align=AL_L)
    ws.row_dimensions[2].height = 18


def add_section_hdr(ws, row: int, text: str, max_col: int):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    set_cell(ws, row, 1, text, font=F_SEC, fill=NAVY_FILL, align=AL_L)
    for c in range(2, max_col + 1):
        ws.cell(row=row, column=c).fill = NAVY_FILL
    ws.row_dimensions[row].height = 20


def add_col_hdrs(ws, row: int, labels: list[str]):
    for idx, lbl in enumerate(labels, start=1):
        set_cell(ws, row, idx, lbl, font=F_HDR, fill=SUBHDR_FILL, align=AL_L if idx == 1 else AL_C, border=B_SUBTOT)
    ws.row_dimensions[row].height = 20


def add_defined_name(wb, name: str, sheet: str, coord: str):
    safe_sheet = f"'{sheet}'" if " " in sheet else sheet
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    attr = f"{safe_sheet}!${col_part}${row_part}"
    dn = DefinedName(name=name, attr_text=attr)
    wb.defined_names[name] = dn


def style_sheet_basics(ws, col_widths: dict[int, float], freeze="B5"):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    for col_idx, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def build_workbook(case_init: int = 2) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 10 tabs in clean institutional order
    ws_val = wb.create_sheet("Valuation Summary")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_scen = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_sotp = wb.create_sheet("SOTP Valuation")

    # =========================================================================
    # PERIOD COLUMN MAP (Consistent across Revenue Model, IS, CF, BS)
    # Col A (1): Line Item Label
    # Col B (2): Units / Notes
    # Col C (3): FY2021A
    # Col D (4): FY2022A
    # Col E (5): FY2023A
    # Col F (6): FY2024A
    # Col G (7): FY2025A
    # Col H (8): LTM Q3 26A  (or Q3 2026A on Balance Sheet — valuation anchor!)
    # Col I (9): FY2026E
    # Col J (10): FY2027E
    # Col K (11): FY2028E
    # Col L (12): FY2029E
    # Col M (13): FY2030E
    # =========================================================================
    HIST_COLS = [3, 4, 5, 6, 7]
    LTM_COL = 8
    PROJ_COLS = [9, 10, 11, 12, 13]
    ALL_COLS = HIST_COLS + [LTM_COL] + PROJ_COLS
    PERIOD_HDRS = [
        "Line Item", "Basis",
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "LTM Q3 26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]
    BS_HDRS = [
        "Line Item", "Basis",
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
        "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
    ]

    # Load verified peer data
    peer_data = json.loads((DATA_DIR / "peer_comps_detailed.json").read_text())

    # =========================================================================
    # TAB 6: SCENARIOS (Single Workbook-Wide Case Selector & Driver Matrix)
    # =========================================================================
    add_banner(
        ws_scen,
        "CHEMED CORPORATION (NYSE: CHE) — SCENARIO CONTROL & ASSUMPTION DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Projections [ASSUMPTION]",
        9,
    )
    set_cell(ws_scen, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=F_HDR, align=AL_L)
    set_cell(
        ws_scen, 4, 3, case_init, font=F_INPUT_B, fill=TOTAL_FILL, fmt=FMT_INT, align=AL_C, border=B_BOX,
        comment="Workbook-wide Case Selector: 1=Bear, 2=Base, 3=Bull. Drives all 3-statement & DCF projections [ASSUMPTION]."
    )
    set_cell(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_BOX)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.errorTitle = "Invalid Scenario"
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add(ws_scen["C4"])
    add_defined_name(wb, "Case", "Scenarios", "C4")

    # Scenario driver block layout (rows 7..45):
    # Each driver has 3 scenario rows (Bear, Base, Bull) + 1 Active CHOOSE row across Cols D..H (FY2026E..FY2030E)
    add_section_hdr(ws_scen, 6, "OPERATING ASSUMPTION DRIVERS BY SCENARIO (FY2026E–FY2030E) [ASSUMPTION]", 9)
    add_col_hdrs(ws_scen, 7, ["Driver / Parameter", "Case", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Source"])

    # Structured drivers: (key, label, units, fmt, bear_list, base_list, bull_list, rationale)
    SCEN_DRIVERS = [
        ("vitas_g", "VITAS Net Revenue YoY Growth", "%", FMT_PCT,
         [0.075, 0.045, 0.040, 0.038, 0.035],
         [0.097, 0.080, 0.072, 0.068, 0.065],
         [0.110, 0.098, 0.090, 0.085, 0.080],
         "Base: 9M26 +9.0% & Q3 +12.2%, zero FL cap, CMS FY27 +2.3% rate + 5.5% ADC growth [ASSUMPTION]"),
        ("rr_g", "Roto-Rooter Net Revenue YoY Growth", "%", FMT_PCT,
         [0.035, 0.055, 0.025, 0.020, 0.020],
         [0.053, 0.095, 0.050, 0.045, 0.042],
         [0.065, 0.115, 0.070, 0.062, 0.058],
         "Base: FY27E includes full-year wrap of $96M 2026 CA/TX/NY franchise buys (RotoCo $50-55M rev) [ASSUMPTION]"),
        ("cogs_pct", "Consolidated Cost of Services (ex-D&A) % of Revenue", "%", FMT_PCT,
         [0.666, 0.666, 0.667, 0.667, 0.667],
         [0.659, 0.652, 0.648, 0.645, 0.642],
         [0.654, 0.643, 0.637, 0.632, 0.627],
         "Base: VITAS FL cap elimination & RotoCo branch leverage vs. 67.5% FY25A / 66.8% 9M26A [ASSUMPTION]"),
        ("sga_pct", "Consolidated SG&A (incl. SBC) % of Revenue", "%", FMT_PCT,
         [0.168, 0.169, 0.169, 0.169, 0.169],
         [0.168, 0.167, 0.165, 0.164, 0.163],
         [0.167, 0.165, 0.162, 0.160, 0.158],
         "Includes GAAP SBC (~1.5% of rev strictly expensed) + Roto-Rooter digital marketing [ASSUMPTION]"),
        ("sbc_pct", "Stock-Based Compensation % of Revenue (Memo in SG&A)", "%", FMT_PCT,
         [0.0155, 0.0155, 0.0155, 0.0155, 0.0155],
         [0.0150, 0.0148, 0.0146, 0.0144, 0.0142],
         [0.0145, 0.0142, 0.0140, 0.0138, 0.0136],
         "Consistent with FY25A 1.53% ($38.7M) and 9M26A 1.60% ($32.3M); NEVER added back in UFCF [ASSUMPTION]"),
        ("capex_pct", "Capital Expenditures % of Revenue", "%", FMT_PCT,
         [0.026, 0.026, 0.026, 0.026, 0.026],
         [0.025, 0.025, 0.025, 0.025, 0.025],
         [0.024, 0.024, 0.024, 0.024, 0.024],
         "Matches 5Y historical CapEx intensity (2.0%–2.7% of rev) [ASSUMPTION]"),
        ("da_pct", "Depreciation & Amortization % of Revenue", "%", FMT_PCT,
         [0.0260, 0.0260, 0.0260, 0.0260, 0.0260],
         [0.0255, 0.0255, 0.0252, 0.0250, 0.0248],
         [0.0250, 0.0248, 0.0245, 0.0242, 0.0240],
         "Matches FY25A 2.56% ($64.8M) and 9M26A 2.54% ($51.3M) [ASSUMPTION]"),
        ("tax_rate", "Effective Income Tax Rate", "%", FMT_PCT,
         [0.255, 0.255, 0.255, 0.255, 0.255],
         [0.245, 0.245, 0.245, 0.245, 0.245],
         [0.240, 0.240, 0.240, 0.240, 0.240],
         "Base aligns with FY26 guidance (24.5%) & FY24A actual (24.4%) [ASSUMPTION]"),
        ("buyback_m", "Annual Share Repurchases ($M)", "$M", FMT_USD,
         [360.0, 150.0, 175.0, 200.0, 225.0],
         [380.0, 225.0, 260.0, 300.0, 325.0],
         [400.0, 275.0, 325.0, 375.0, 425.0],
         "9M26A actual $350.0M; Base balances revolver paydown in FY27-28E with 3-4% annual share retirement [ASSUMPTION]"),
    ]

    scen_active_rows: dict[str, int] = {}
    r = 8
    for key, label, units, num_fmt, bear_v, base_v, bull_v, rat in SCEN_DRIVERS:
        r_bear, r_base, r_bull, r_act = r, r + 1, r + 2, r + 3
        for rr_idx, (cname, vals) in enumerate([("Bear (1)", bear_v), ("Base (2)", base_v), ("Bull (3)", bull_v)]):
            row_i = r + rr_idx
            set_cell(ws_scen, row_i, 1, label if rr_idx == 0 else "", font=F_FORM_B if rr_idx == 0 else F_FORM, align=AL_L)
            set_cell(ws_scen, row_i, 2, cname, font=F_FORM_I, align=AL_C)
            set_cell(ws_scen, row_i, 3, units, font=F_FORM_I, align=AL_C)
            for idx_y, v in enumerate(vals):
                set_cell(ws_scen, row_i, 4 + idx_y, v, font=F_INPUT, fill=INPUT_FILL, fmt=num_fmt,
                         comment=f"{label} — {cname}: {rat}")
            if rr_idx == 0:
                set_cell(ws_scen, row_i, 9, rat, font=F_NOTE, align=AL_W)
        # Active row using CHOOSE(INT(Case), Bear, Base, Bull)
        set_cell(ws_scen, r_act, 1, f"Active: {label}", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
        set_cell(ws_scen, r_act, 2, '=CHOOSE(INT($C$4),"Bear","Base","Bull")', font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_SUBTOT)
        set_cell(ws_scen, r_act, 3, units, font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_SUBTOT)
        for idx_y in range(5):
            col_l = get_column_letter(4 + idx_y)
            set_cell(ws_scen, r_act, 4 + idx_y, f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                     font=F_FORM_B, fill=TOTAL_FILL, fmt=num_fmt, border=B_SUBTOT)
        set_cell(ws_scen, r_act, 9, "Live active driver linked across statements", font=F_NOTE, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
        scen_active_rows[key] = r_act
        r += 5

    # Active Scenario Summary Output Table on Scenarios tab (linked live to IS / CF / DCF)
    r_scen_out_hdr = r + 1
    add_section_hdr(ws_scen, r_scen_out_hdr, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE LINKS)", 9)
    add_col_hdrs(ws_scen, r_scen_out_hdr + 1, ["Metric", "Source Tab", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Notes"])

    # Placeholder rows — populated after IS/CF/DCF row coordinates are locked!
    r_sc_rev = r_scen_out_hdr + 2
    r_sc_ebitda = r_scen_out_hdr + 3
    r_sc_ebitda_m = r_scen_out_hdr + 4
    r_sc_ni = r_scen_out_hdr + 5
    r_sc_eps = r_scen_out_hdr + 6
    r_sc_fcf = r_scen_out_hdr + 7

    # =========================================================================
    # TAB 2: REVENUE MODEL (Two-Segment Bottom-Up Build + Payor/Service Detail)
    # =========================================================================
    add_banner(
        ws_rev,
        "CHEMED CORPORATION (NYSE: CHE) — TWO-SEGMENT REVENUE MODEL (VITAS & ROTO-ROOTER)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) except ADC, Admissions & Per-Day Rates | FY2021A–FY2025A, LTM Q3 26A, FY2026E–FY2030E",
        13,
    )
    add_col_hdrs(ws_rev, 4, PERIOD_HDRS)

    # --- SECTION A: VITAS HEALTHCARE ---
    add_section_hdr(ws_rev, 5, "A. VITAS HEALTHCARE SEGMENT — REVENUE BY CARE LEVEL & OPERATING KPIs", 13)
    # Historical exact figures ($M from 10-K Note 2 & 10-Q Note 2)
    # LTM Q3 26A = FY25A + 9M26A - 9M25A
    vitas_hist = {
        "routine": [1069.766, 1039.211, 1136.437, 1326.488, 1444.494, 1444.494 + 1168.407 - 1072.014],
        "inpatient": [113.187, 102.361, 112.419, 120.604, 133.048, 133.048 + 108.006 - 100.145],
        "continuous": [94.338, 77.000, 85.674, 99.746, 86.661, 86.661 + 58.689 - 68.222],
        "other": [12.142, 12.438, 13.582, 19.455, 22.926, 22.926 + 18.204 - 16.898],
        "med_cap": [-6.597, -7.868, -8.000, -8.414, -27.161, -27.161 + (-3.703) - (-24.786)],
        "concessions": [-11.530, -12.004, -14.196, -13.597, -14.305, -14.305 + (-17.663) - (-9.875)],
        "room_board": [-10.060, -9.574, -10.851, -13.304, -15.562, -15.562 + (-11.178) - (-11.277)],
    }

    R_V_ROUT, R_V_INP, R_V_CONT, R_V_OTH = 6, 7, 8, 9
    R_V_GROSS = 10
    R_V_CAP, R_V_CONC, R_V_RB = 11, 12, 13
    R_V_NET = 14
    R_V_GR = 15
    R_V_PCT = 16
    R_V_ADC = 17
    R_V_ADM = 18
    R_V_RPD = 19

    v_labels = [
        (R_V_ROUT, "Routine Home Care", "routine", "10-K Note 2 / 10-Q Note 2"),
        (R_V_INP, "General Inpatient Care", "inpatient", "10-K Note 2 / 10-Q Note 2"),
        (R_V_CONT, "Continuous Home Care", "continuous", "10-K Note 2 / 10-Q Note 2"),
        (R_V_OTH, "Other (Respite, Self-Pay, etc.)", "other", "10-K Note 2 / 10-Q Note 2"),
    ]
    for row_i, lbl, key, src in v_labels:
        set_cell(ws_rev, row_i, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_rev, row_i, 2, "$M", font=F_FORM_I, align=AL_C)
        for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_rev, row_i, col_i, round(vitas_hist[key][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment=f"Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q ({src}). LTM = FY25 + 9M26 - 9M25.")
        # Project care lines proportionally to projected Gross Revenue (growing off FY25A mix -> clean reconciliation)
        for col_i in PROJ_COLS:
            cl = get_column_letter(col_i)
            prev_cl = "G" if col_i == 9 else get_column_letter(col_i - 1)
            # Care lines grow with active VITAS net revenue growth + contra-rev normalization in FY26E
            if key == "routine":
                set_cell(ws_rev, row_i, col_i, f"={cl}{R_V_GROSS}-SUM({cl}{R_V_INP}:{cl}{R_V_OTH})", font=F_FORM, fmt=FMT_USD)
            elif key == "inpatient":
                set_cell(ws_rev, row_i, col_i, f"={cl}{R_V_GROSS}*0.080", font=F_FORM, fmt=FMT_USD)
            elif key == "continuous":
                set_cell(ws_rev, row_i, col_i, f"={cl}{R_V_GROSS}*0.044", font=F_FORM, fmt=FMT_USD)
            else:
                set_cell(ws_rev, row_i, col_i, f"={cl}{R_V_GROSS}*0.014", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_rev, R_V_GROSS, 1, "VITAS Gross Patient Revenue Subtotal", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_rev, R_V_GROSS, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    for col_i in HIST_COLS + [LTM_COL]:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_V_GROSS, col_i, f"=SUM({cl}{R_V_ROUT}:{cl}{R_V_OTH})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
    for col_i in PROJ_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_V_GROSS, col_i, f"={cl}{R_V_NET}-SUM({cl}{R_V_CAP}:{cl}{R_V_RB})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)

    # Contra-revenue lines
    contra_v = [
        (R_V_CAP, "Medicare Cap Billing Limitation", "med_cap", [-5.5, -6.0, -6.5, -7.0, -7.5], "Zero FL cap in FY26E+; small accruals across 4-5 minor provider numbers [ASSUMPTION]"),
        (R_V_CONC, "Implicit Price Concessions", "concessions", [-22.0, -23.5, -25.0, -26.5, -28.0], "~1.2% of gross revenue per 9M26 trend [ASSUMPTION]"),
        (R_V_RB, "Room and Board, Net", "room_board", [-15.5, -16.5, -17.5, -18.5, -19.5], "~0.9% of gross revenue per 9M26 trend [ASSUMPTION]"),
    ]
    for row_i, lbl, key, proj_vals, note in contra_v:
        set_cell(ws_rev, row_i, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_rev, row_i, 2, "$M", font=F_FORM_I, align=AL_C)
        for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_rev, row_i, col_i, round(vitas_hist[key][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment=f"Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q Note 2.")
        for idx_p, col_i in enumerate(PROJ_COLS):
            set_cell(ws_rev, row_i, col_i, proj_vals[idx_p], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD, comment=note)

    set_cell(ws_rev, R_V_NET, 1, "VITAS Net Patient Revenue", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_rev, R_V_NET, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    for col_i in HIST_COLS + [LTM_COL]:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_V_NET, col_i, f"={cl}{R_V_GROSS}+SUM({cl}{R_V_CAP}:{cl}{R_V_RB})", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
    for idx_p, col_i in enumerate(PROJ_COLS):
        prev_cl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        sc_col = get_column_letter(4 + idx_p)
        set_cell(ws_rev, R_V_NET, col_i, f"={prev_cl}{R_V_NET}*(1+Scenarios!{sc_col}{scen_active_rows['vitas_g']})",
                 font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    set_cell(ws_rev, R_V_GR, 1, "  VITAS YoY Revenue Growth (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_rev, R_V_GR, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_rev, R_V_GR, 3, None, font=F_FORM_I, align=AL_C)
    for col_i in [4, 5, 6, 7]:
        cl, pcl = get_column_letter(col_i), get_column_letter(col_i - 1)
        set_cell(ws_rev, R_V_GR, col_i, f"=IFERROR({cl}{R_V_NET}/{pcl}{R_V_NET}-1,0)", font=F_FORM_I, fmt=FMT_PCT)
    set_cell(ws_rev, R_V_GR, LTM_COL, f"=IFERROR(H{R_V_NET}/G{R_V_NET}-1,0)", font=F_FORM_I, fmt=FMT_PCT)
    for col_i in PROJ_COLS:
        cl = get_column_letter(col_i)
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        set_cell(ws_rev, R_V_GR, col_i, f"=IFERROR({cl}{R_V_NET}/{pcl}{R_V_NET}-1,0)", font=F_FORM_I, fmt=FMT_PCT)

    set_cell(ws_rev, R_V_PCT, 1, "  VITAS % of Consolidated Revenue", font=F_FORM_I, align=AL_L)
    set_cell(ws_rev, R_V_PCT, 2, "%", font=F_FORM_I, align=AL_C)
    # Linked to Consolidated Revenue row R_TOT_REV (defined below = 35)
    R_TOT_REV = 35
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_V_PCT, col_i, f"=IFERROR({cl}{R_V_NET}/{cl}{R_TOT_REV},0)", font=F_FORM_I, fmt=FMT_PCT)

    # VITAS Operational KPIs (ADC, Admissions, Avg Rev/Patient-Day)
    set_cell(ws_rev, R_V_ADC, 1, "Memo: VITAS Average Daily Census (ADC)", font=F_FORM_I, align=AL_L)
    set_cell(ws_rev, R_V_ADC, 2, "Patients", font=F_FORM_I, align=AL_C)
    adc_hist = [None, 17325, 18613, 21171, 22338, 23619]  # FY22-25A actuals + 9M26A avg (Q326=24,428)
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        if adc_hist[idx_c] is not None:
            set_cell(ws_rev, R_V_ADC, col_i, adc_hist[idx_c], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_INT,
                     comment="Source: Chemed FY2023 10-K, Q4 2025 8-K, Q3 2026 8-K (9M26 ADC=23,619; Q326=24,428).")
    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        # Derived from Projected Net Revenue / (Avg Rev per Patient Day * 365)
        set_cell(ws_rev, R_V_ADC, col_i, f"=({cl}{R_V_NET}*1000000)/({cl}{R_V_RPD}*365)", font=F_FORM_I, fmt=FMT_INT)

    set_cell(ws_rev, R_V_ADM, 1, "Memo: VITAS Total Admissions", font=F_FORM_I, align=AL_L)
    set_cell(ws_rev, R_V_ADM, 2, "Patients", font=F_FORM_I, align=AL_C)
    adm_hist = [None, 60774, 63431, 67447, 70817, 74933]  # LTM = 70817 + 57514 - 53398 = 74,933
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        if adm_hist[idx_c] is not None:
            set_cell(ws_rev, R_V_ADM, col_i, adm_hist[idx_c], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_INT,
                     comment="Source: Chemed FY2023 10-K, Q4 2025 8-K, Q3 2026 8-K (LTM = FY25 + 9M26 - 9M25).")
    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_V_ADM, col_i, f"={cl}{R_V_ADC}*3.18", font=F_FORM_I, fmt=FMT_INT)

    set_cell(ws_rev, R_V_RPD, 1, "Memo: Implied Avg Net Revenue per Patient-Day", font=F_FORM_I, align=AL_L)
    set_cell(ws_rev, R_V_RPD, 2, "$/Day", font=F_FORM_I, align=AL_C)
    for col_i in [4, 5, 6, 7, 8]:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_V_RPD, col_i, f"=IFERROR(({cl}{R_V_NET}*1000000)/({cl}{R_V_ADC}*365),0)", font=F_FORM_I, fmt=FMT_PRICE)
    # Projected RPD grows at CMS ~2.3%–2.5% annual rate update
    cms_rpd_g = [0.024, 0.023, 0.024, 0.024, 0.024]
    for idx_p, col_i in enumerate(PROJ_COLS):
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        set_cell(ws_rev, R_V_RPD, col_i, f"={pcl}{R_V_RPD}*(1+{cms_rpd_g[idx_p]})", font=F_FORM_I, fmt=FMT_PRICE,
                 comment="Projected net revenue/patient-day indexed to CMS FY27 +2.3% final rule & ~2.4% long-term market basket [ASSUMPTION].")

    # --- SECTION B: ROTO-ROOTER ---
    add_section_hdr(ws_rev, 21, "B. ROTO-ROOTER SEGMENT — REVENUE BY SERVICE LINE", 13)
    rr_hist = {
        "drain": [254.773, 261.606, 249.069, 237.534, 231.794, 231.794 + 175.710 - 170.553],
        "plumb": [176.051, 194.274, 196.695, 181.370, 182.721, 182.721 + 145.727 - 137.097],
        "excav": [215.190, 222.945, 233.196, 227.413, 238.390, 238.390 + 186.322 - 177.833],
        "other_core": [1.138, 0.708, 0.936, 0.883, 0.786, 0.786 + 0.856 - 0.595],
        "water": [153.115, 169.434, 185.550, 178.016, 190.216, 190.216 + 143.587 - 149.183],
        "ic": [76.858, 84.442, 85.749, 72.777, 69.405, 69.405 + 51.751 - 52.682],
        "franch": [5.068, 5.591, 5.658, 5.814, 5.718, 5.718 + 4.539 - 4.262],
        "other": [15.576, 16.859, 19.083, 23.329, 18.894, 18.894 + 13.649 - 14.127],
        "conc": [-19.754, -22.460, -26.584, -26.827, -38.047, -38.047 + (-21.199) - (-27.032)],
    }
    R_RR_DR, R_RR_PL, R_RR_EX, R_RR_OC = 22, 23, 24, 25
    R_RR_WR, R_RR_IC, R_RR_FR, R_RR_OT = 26, 27, 28, 29
    R_RR_GROSS = 30
    R_RR_CONC = 31
    R_RR_NET = 32
    R_RR_GR = 33
    R_RR_PCT = 34

    rr_lines = [
        (R_RR_DR, "Drain Cleaning", "drain", 0.242),
        (R_RR_PL, "Plumbing Repair & Installation", "plumb", 0.205),
        (R_RR_EX, "Excavation", "excav", 0.262),
        (R_RR_OC, "Other Short-Term Core", "other_core", 0.001),
        (R_RR_WR, "Water Restoration", "water", 0.205),
        (R_RR_IC, "Independent Contractors", "ic", 0.062),
        (R_RR_FR, "Franchisee Fees", "franch", 0.005),
        (R_RR_OT, "Other Revenue (Product Sales / Misc.)", "other", 0.018),
    ]
    for row_i, lbl, key, mix_w in rr_lines:
        set_cell(ws_rev, row_i, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_rev, row_i, 2, "$M", font=F_FORM_I, align=AL_C)
        for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_rev, row_i, col_i, round(rr_hist[key][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment="Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q Note 2.")
        for col_i in PROJ_COLS:
            cl = get_column_letter(col_i)
            if key == "drain":
                set_cell(ws_rev, row_i, col_i, f"={cl}{R_RR_GROSS}-SUM({cl}{R_RR_PL}:{cl}{R_RR_OT})", font=F_FORM, fmt=FMT_USD)
            else:
                set_cell(ws_rev, row_i, col_i, f"={cl}{R_RR_GROSS}*{mix_w}", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_rev, R_RR_GROSS, 1, "Roto-Rooter Gross Revenue", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_rev, R_RR_GROSS, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    for col_i in HIST_COLS + [LTM_COL]:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_RR_GROSS, col_i, f"=SUM({cl}{R_RR_DR}:{cl}{R_RR_OT})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
    for col_i in PROJ_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_RR_GROSS, col_i, f"={cl}{R_RR_NET}-{cl}{R_RR_CONC}", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)

    set_cell(ws_rev, R_RR_CONC, 1, "Implicit Price Concessions & Credit Memos", font=F_FORM, align=AL_L)
    set_cell(ws_rev, R_RR_CONC, 2, "$M", font=F_FORM_I, align=AL_C)
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        set_cell(ws_rev, R_RR_CONC, col_i, round(rr_hist["conc"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q Note 2.")
    for col_i in PROJ_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_RR_CONC, col_i, f"=-{cl}{R_RR_NET}*0.032", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_rev, R_RR_NET, 1, "Roto-Rooter Net Revenue", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_rev, R_RR_NET, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    for col_i in HIST_COLS + [LTM_COL]:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_RR_NET, col_i, f"={cl}{R_RR_GROSS}+{cl}{R_RR_CONC}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
    for idx_p, col_i in enumerate(PROJ_COLS):
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        sc_col = get_column_letter(4 + idx_p)
        set_cell(ws_rev, R_RR_NET, col_i, f"={pcl}{R_RR_NET}*(1+Scenarios!{sc_col}{scen_active_rows['rr_g']})",
                 font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    set_cell(ws_rev, R_RR_GR, 1, "  Roto-Rooter YoY Revenue Growth (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_rev, R_RR_GR, 2, "%", font=F_FORM_I, align=AL_C)
    for col_i in [4, 5, 6, 7]:
        cl, pcl = get_column_letter(col_i), get_column_letter(col_i - 1)
        set_cell(ws_rev, R_RR_GR, col_i, f"=IFERROR({cl}{R_RR_NET}/{pcl}{R_RR_NET}-1,0)", font=F_FORM_I, fmt=FMT_PCT)
    set_cell(ws_rev, R_RR_GR, LTM_COL, f"=IFERROR(H{R_RR_NET}/G{R_RR_NET}-1,0)", font=F_FORM_I, fmt=FMT_PCT)
    for col_i in PROJ_COLS:
        cl = get_column_letter(col_i)
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        set_cell(ws_rev, R_RR_GR, col_i, f"=IFERROR({cl}{R_RR_NET}/{pcl}{R_RR_NET}-1,0)", font=F_FORM_I, fmt=FMT_PCT)

    set_cell(ws_rev, R_RR_PCT, 1, "  Roto-Rooter % of Consolidated Revenue", font=F_FORM_I, align=AL_L)
    set_cell(ws_rev, R_RR_PCT, 2, "%", font=F_FORM_I, align=AL_C)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_RR_PCT, col_i, f"=IFERROR({cl}{R_RR_NET}/{cl}{R_TOT_REV},0)", font=F_FORM_I, fmt=FMT_PCT)

    # --- SECTION C: CONSOLIDATED TOTAL & GEOGRAPHIC / PAYOR NOTE ---
    set_cell(ws_rev, R_TOT_REV, 1, "CONSOLIDATED SERVICE REVENUES & SALES", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_rev, R_TOT_REV, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_rev, R_TOT_REV, col_i, f"={cl}{R_V_NET}+{cl}{R_RR_NET}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    R_TOT_GR = 36
    set_cell(ws_rev, R_TOT_GR, 1, "  Consolidated YoY Revenue Growth (%)", font=F_FORM_B, align=AL_L)
    set_cell(ws_rev, R_TOT_GR, 2, "%", font=F_FORM_I, align=AL_C)
    for col_i in [4, 5, 6, 7]:
        cl, pcl = get_column_letter(col_i), get_column_letter(col_i - 1)
        set_cell(ws_rev, R_TOT_GR, col_i, f"=IFERROR({cl}{R_TOT_REV}/{pcl}{R_TOT_REV}-1,0)", font=F_FORM_B, fmt=FMT_PCT)
    set_cell(ws_rev, R_TOT_GR, LTM_COL, f"=IFERROR(H{R_TOT_REV}/G{R_TOT_REV}-1,0)", font=F_FORM_B, fmt=FMT_PCT)
    for col_i in PROJ_COLS:
        cl = get_column_letter(col_i)
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        set_cell(ws_rev, R_TOT_GR, col_i, f"=IFERROR({cl}{R_TOT_REV}/{pcl}{R_TOT_REV}-1,0)", font=F_FORM_B, fmt=FMT_PCT)

    add_section_hdr(ws_rev, 38, "C. VITAS PAYOR MIX & GEOGRAPHIC CONCENTRATION DISCLOSURE (10-K NOTE 2 & NOTE 5)", 13)
    payor_hist = {
        "medicare": [1181.715, 1133.784, 1244.496, 1445.294, 1558.832, 1558.832 + 1252.513 - 1162.234],
        "medicaid": [60.960, 54.032, 56.654, 62.082, 57.291, 57.291 + 47.823 - 42.379],
        "comm": [34.616, 30.756, 33.380, 39.462, 48.080, 48.080 + 34.766 - 35.768],
    }
    for idx_r, (lbl, key, w) in enumerate([
        ("VITAS Medicare Direct Care Revenue", "medicare", 0.937),
        ("VITAS Medicaid Direct Care Revenue", "medicaid", 0.035),
        ("VITAS Commercial Insurance Direct Care Revenue", "comm", 0.028),
    ]):
        row_i = 39 + idx_r
        set_cell(ws_rev, row_i, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_rev, row_i, 2, "$M", font=F_FORM_I, align=AL_C)
        for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_rev, row_i, col_i, round(payor_hist[key][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment="Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q Note 2 (Payor Disaggregation).")
        for col_i in PROJ_COLS:
            cl = get_column_letter(col_i)
            set_cell(ws_rev, row_i, col_i, f"=({cl}{R_V_GROSS}-{cl}{R_V_OTH})*{w}", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_rev, 42, 1, "Geographic Note (10-K Note 5): >98% U.S. domestic; minor Canadian Roto-Rooter revenue not separately disaggregated.", font=F_NOTE, align=AL_L)
    ws_rev.merge_cells("A42:M42")

    # =========================================================================
    # TAB 3: INCOME STATEMENT (Full GAAP P&L — SBC Strictly Expensed + Non-GAAP Memo)
    # =========================================================================
    add_banner(
        ws_is,
        "CHEMED CORPORATION (NYSE: CHE) — CONSOLIDATED INCOME STATEMENT (GAAP PRIMARY + NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) except per-share data | Stock-Based Compensation STRICTLY EXPENSED in GAAP EBIT & EBITDA",
        13,
    )
    add_col_hdrs(ws_is, 4, PERIOD_HDRS)

    # Exact Row Coordinates (LOCKED!)
    R_IS_REV = 5
    R_IS_REV_G = 6
    R_IS_COGS = 7
    R_IS_GP = 8
    R_IS_GM = 9
    R_IS_SGA = 10
    R_IS_DEP = 11
    R_IS_AMORT = 12
    R_IS_OTH_OP = 13
    R_IS_TOT_OP = 14
    R_IS_EBIT = 15
    R_IS_EBIT_M = 16
    R_IS_INT_EXP = 17
    R_IS_OTH_INC = 18
    R_IS_EBT = 19
    R_IS_TAX = 20
    R_IS_ETR = 21
    R_IS_NI = 22
    R_IS_NM = 23
    R_IS_SH_BAS = 24
    R_IS_SH_DIL = 25
    R_IS_EPS_BAS = 26
    R_IS_EPS_DIL = 27
    # Memo section (GAAP EBITDA + Non-GAAP Reconciliation)
    R_IS_DA_TOT = 29
    R_IS_EBITDA = 30
    R_IS_EBITDA_M = 31
    R_IS_SBC_MEMO = 32
    R_IS_ADJ_EBITDA = 33
    R_IS_ADJ_EBITDA_M = 34
    R_IS_ADJ_NI = 35
    R_IS_ADJ_EPS = 36

    # Historical IS Data ($M exact from 10-K FY2025, 10-K FY2023, 10-Q Q3 2026)
    # LTM Q3 26A = FY25A + 9M26A - 9M25A
    is_hist = {
        "cogs": [1369.458, 1369.877, 1465.602, 1576.939, 1706.794, 1706.794 + 1351.507 - 1289.778],
        "sga": [366.727, 358.727, 395.120, 424.360, 417.188, 417.188 + 340.993 - 311.685],
        "dep": [49.011, 49.102, 50.802, 52.864, 54.557, 54.557 + 42.997 - 40.798],
        "amort": [10.040, 10.070, 10.063, 10.185, 10.284, 10.284 + 8.263 - 7.713],
        "oth_op": [0.987, 3.691, 2.261, 0.446, 2.909, 2.909 + 7.740 - 3.075],
        "int_exp": [-1.868, -4.584, -3.108, -1.780, -1.750, -1.750 + (-4.398) - (-1.229)],
        "oth_inc": [9.144, -9.233, 12.906, 34.752, 19.282, 19.282 + 11.071 - 13.970],
        "tax": [-81.764, -80.055, -77.858, -97.466, -90.540, -90.540 + (-71.224) - (-61.846)],
        "sh_bas": [15.671, 14.929, 15.050, 15.024, 14.398, 13.450],
        "sh_dil": [15.938, 15.099, 15.200, 15.186, 14.460, 13.485],
        "sbc": [31.420, 33.612, 40.793, 52.110, 38.680, 38.680 + 32.260 - 28.554],
        "adj_ebitda": [434.5, 439.8, 444.5, 482.1, 445.5, 445.5 + 371.847 - 326.070],
        "adj_ni": [298.8, 286.6, 308.6, 351.2, 311.580, 311.580 + 246.146 - 221.701],
    }

    # Row 5: Revenue (green link from Revenue Model)
    set_cell(ws_is, R_IS_REV, 1, "Service Revenues and Sales", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
    set_cell(ws_is, R_IS_REV, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_SUBTOT)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_is, R_IS_REV, col_i, f"='Revenue Model'!{cl}{R_TOT_REV}", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_SUBTOT)

    set_cell(ws_is, R_IS_REV_G, 1, "  YoY Revenue Growth (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_is, R_IS_REV_G, 2, "%", font=F_FORM_I, align=AL_C)
    for col_i in [4, 5, 6, 7]:
        cl, pcl = get_column_letter(col_i), get_column_letter(col_i - 1)
        set_cell(ws_is, R_IS_REV_G, col_i, f"=IFERROR({cl}{R_IS_REV}/{pcl}{R_IS_REV}-1,0)", font=F_FORM_I, fmt=FMT_PCT)
    set_cell(ws_is, R_IS_REV_G, LTM_COL, f"=IFERROR(H{R_IS_REV}/G{R_IS_REV}-1,0)", font=F_FORM_I, fmt=FMT_PCT)
    for col_i in PROJ_COLS:
        cl = get_column_letter(col_i)
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        set_cell(ws_is, R_IS_REV_G, col_i, f"=IFERROR({cl}{R_IS_REV}/{pcl}{R_IS_REV}-1,0)", font=F_FORM_I, fmt=FMT_PCT)

    # Row 7: COGS (ex-D&A per 10-K presentation)
    set_cell(ws_is, R_IS_COGS, 1, "Cost of Services Provided & Goods Sold (ex-D&A)", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_COGS, 2, "$M", font=F_FORM_I, align=AL_C)
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        set_cell(ws_is, R_IS_COGS, col_i, round(is_hist["cogs"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q Consolidated Statements of Income.")
    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        sc_col = get_column_letter(4 + idx_p)
        set_cell(ws_is, R_IS_COGS, col_i, f"={cl}{R_IS_REV}*Scenarios!{sc_col}{scen_active_rows['cogs_pct']}", font=F_FORM, fmt=FMT_USD)

    # Row 8-9: Service Contribution (ex-D&A; Chemed does not present a statutory Gross Profit line on its 10-K IS)
    set_cell(ws_is, R_IS_GP, 1, "Service Contribution (Rev less Cost of Services, ex-D&A)", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_is, R_IS_GP, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    set_cell(ws_is, R_IS_GM, 1, "  Service Contribution Margin (ex-D&A, %)", font=F_FORM_I, align=AL_L)
    set_cell(ws_is, R_IS_GM, 2, "%", font=F_FORM_I, align=AL_C)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_is, R_IS_GP, col_i, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
        set_cell(ws_is, R_IS_GM, col_i, f"=IFERROR({cl}{R_IS_GP}/{cl}{R_IS_REV},0)", font=F_FORM_I, fmt=FMT_PCT)

    # Row 10: SG&A (incl. SBC!)
    set_cell(ws_is, R_IS_SGA, 1, "Selling, General & Administrative Expenses (incl. SBC)", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_SGA, 2, "$M", font=F_FORM_I, align=AL_C)
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        set_cell(ws_is, R_IS_SGA, col_i, round(is_hist["sga"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q. Includes all GAAP Stock-Based Compensation.")
    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        sc_col = get_column_letter(4 + idx_p)
        set_cell(ws_is, R_IS_SGA, col_i, f"={cl}{R_IS_REV}*Scenarios!{sc_col}{scen_active_rows['sga_pct']}", font=F_FORM, fmt=FMT_USD)

    # Row 11-12: Depreciation & Amortization
    set_cell(ws_is, R_IS_DEP, 1, "Depreciation", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_DEP, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_AMORT, 1, "Amortization of Intangibles", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_AMORT, 2, "$M", font=F_FORM_I, align=AL_C)
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        set_cell(ws_is, R_IS_DEP, col_i, round(is_hist["dep"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed 10-K/10-Q Statements of Income.")
        set_cell(ws_is, R_IS_AMORT, col_i, round(is_hist["amort"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed 10-K/10-Q Statements of Income (includes Roto-Rooter reacquired franchise amortization).")
    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        sc_col = get_column_letter(4 + idx_p)
        # Amortization = ~$11.2M (FY26E) ramping modestly with RotoCo intangibles then flat ~$11.5M; Dep = Total D&A - Amort
        amort_p = [11.2, 12.0, 12.0, 11.5, 11.5][idx_p]
        set_cell(ws_is, R_IS_AMORT, col_i, amort_p, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Projected intangible amortization incl. 2026 Roto-Rooter franchise acquisitions [ASSUMPTION].")
        set_cell(ws_is, R_IS_DEP, col_i, f"={cl}{R_IS_REV}*Scenarios!{sc_col}{scen_active_rows['da_pct']}-{cl}{R_IS_AMORT}",
                 font=F_FORM, fmt=FMT_USD)

    # Row 13: Other Operating Expenses
    set_cell(ws_is, R_IS_OTH_OP, 1, "Other Operating Expenses (Legal Settlements / Misc.)", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_OTH_OP, 2, "$M", font=F_FORM_I, align=AL_C)
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        set_cell(ws_is, R_IS_OTH_OP, col_i, round(is_hist["oth_op"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed 10-K/10-Q Statements of Income.")
    for idx_p, col_i in enumerate(PROJ_COLS):
        # FY26E reflects 9M26 actual $7.7M legal/acq expenses; FY27-30E normalized ~$2.0M
        set_cell(ws_is, R_IS_OTH_OP, col_i, 8.0 if idx_p == 0 else 2.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="FY26E reflects 9M26 actual $7.7M legal/acquisition items; FY27E-30E normalized [ASSUMPTION].")

    # Row 14: Total Costs & Expenses
    set_cell(ws_is, R_IS_TOT_OP, 1, "Total Costs and Expenses", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_is, R_IS_TOT_OP, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_is, R_IS_TOT_OP, col_i, f"={cl}{R_IS_COGS}+SUM({cl}{R_IS_SGA}:{cl}{R_IS_OTH_OP})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)

    # Row 15-16: Operating Income (EBIT) & Margin
    set_cell(ws_is, R_IS_EBIT, 1, "Operating Income (GAAP EBIT)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_is, R_IS_EBIT, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    set_cell(ws_is, R_IS_EBIT_M, 1, "  GAAP Operating Margin (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_is, R_IS_EBIT_M, 2, "%", font=F_FORM_I, align=AL_C)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_is, R_IS_EBIT, col_i, f"={cl}{R_IS_REV}-{cl}{R_IS_TOT_OP}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_is, R_IS_EBIT_M, col_i, f"=IFERROR({cl}{R_IS_EBIT}/{cl}{R_IS_REV},0)", font=F_FORM_I, fmt=FMT_PCT)

    # Row 17: Interest Expense (non-circular beginning debt balance on BS row R_BS_LTD=24!)
    R_BS_CASH = 6
    R_BS_LTD = 24
    set_cell(ws_is, R_IS_INT_EXP, 1, "Interest Expense", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_INT_EXP, 2, "$M", font=F_FORM_I, align=AL_C)
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        set_cell(ws_is, R_IS_INT_EXP, col_i, round(is_hist["int_exp"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed 10-K/10-Q Statements of Income.")
    for idx_p, col_i in enumerate(PROJ_COLS):
        if idx_p == 0:
            # FY26E: 9M actual ($4.4M) + Q4 (~$3.2M on $236M revolver @ ~5.5%) = -$7.6M
            set_cell(ws_is, R_IS_INT_EXP, col_i, -7.6, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment="FY26E: 9M26A actual -$4.4M + Q4 interest on $236M revolver at SOFR+100bps (~5.75%) [ASSUMPTION].")
        else:
            pcl = get_column_letter(col_i - 1)
            set_cell(ws_is, R_IS_INT_EXP, col_i, f"=-('Balance Sheet'!{pcl}{R_BS_LTD}*WACC!$C$17+1.5)",
                     font=F_LINK, fmt=FMT_USD,
                     comment="Non-circular: Prior-year ending debt * pre-tax Kd + ~$1.5M revolver commitment/LC fees [ASSUMPTION].")

    # Row 18: Other Income/(Expense) - net (interest income on prior cash)
    set_cell(ws_is, R_IS_OTH_INC, 1, "Other Income / (Expense), Net", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_OTH_INC, 2, "$M", font=F_FORM_I, align=AL_C)
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        set_cell(ws_is, R_IS_OTH_INC, col_i, round(is_hist["oth_inc"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed 10-K/10-Q Statements of Income (includes deferred comp trust MTM & interest income).")
    for idx_p, col_i in enumerate(PROJ_COLS):
        if idx_p == 0:
            set_cell(ws_is, R_IS_OTH_INC, col_i, 11.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment="FY26E: reflects 9M26A actual $11.1M (def comp trust gains + interest income) [ASSUMPTION].")
        else:
            pcl = get_column_letter(col_i - 1)
            set_cell(ws_is, R_IS_OTH_INC, col_i, f"='Balance Sheet'!{pcl}{R_BS_CASH}*0.040", font=F_LINK, fmt=FMT_USD)

    # Row 19: EBT
    set_cell(ws_is, R_IS_EBT, 1, "Income Before Income Taxes (EBT)", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_is, R_IS_EBT, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_is, R_IS_EBT, col_i, f"={cl}{R_IS_EBIT}+{cl}{R_IS_INT_EXP}+{cl}{R_IS_OTH_INC}", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)

    # Row 20-21: Income Taxes & ETR
    set_cell(ws_is, R_IS_TAX, 1, "Income Tax Expense", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_TAX, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_ETR, 1, "  Effective Tax Rate (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_is, R_IS_ETR, 2, "%", font=F_FORM_I, align=AL_C)
    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col_i)
        set_cell(ws_is, R_IS_TAX, col_i, round(is_hist["tax"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed 10-K/10-Q Statements of Income.")
        set_cell(ws_is, R_IS_ETR, col_i, f"=IFERROR(-{cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", font=F_FORM_I, fmt=FMT_PCT)
    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        sc_col = get_column_letter(4 + idx_p)
        set_cell(ws_is, R_IS_TAX, col_i, f"=-MAX(0,{cl}{R_IS_EBT})*Scenarios!{sc_col}{scen_active_rows['tax_rate']}", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_is, R_IS_ETR, col_i, f"=IFERROR(-{cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", font=F_FORM_I, fmt=FMT_PCT)

    # Row 22-23: Net Income & Net Margin
    set_cell(ws_is, R_IS_NI, 1, "GAAP Net Income", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_is, R_IS_NI, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    set_cell(ws_is, R_IS_NM, 1, "  GAAP Net Profit Margin (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_is, R_IS_NM, 2, "%", font=F_FORM_I, align=AL_C)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_is, R_IS_NI, col_i, f"={cl}{R_IS_EBT}+{cl}{R_IS_TAX}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_is, R_IS_NM, col_i, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_REV},0)", font=F_FORM_I, fmt=FMT_PCT)

    # Row 24-27: Shares & EPS (Projected share count declines with active buybacks!)
    set_cell(ws_is, R_IS_SH_BAS, 1, "Weighted Average Basic Shares", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_SH_BAS, 2, "Millions", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_SH_DIL, 1, "Weighted Average Diluted Shares", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_SH_DIL, 2, "Millions", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_EPS_BAS, 1, "GAAP Basic EPS", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_EPS_BAS, 2, "$/sh", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_EPS_DIL, 1, "GAAP Diluted EPS", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_is, R_IS_EPS_DIL, 2, "$/sh", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)

    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col_i)
        set_cell(ws_is, R_IS_SH_BAS, col_i, is_hist["sh_bas"][idx_c], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES,
                 comment="Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q.")
        set_cell(ws_is, R_IS_SH_DIL, col_i, is_hist["sh_dil"][idx_c], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES,
                 comment="Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q.")
        set_cell(ws_is, R_IS_EPS_BAS, col_i, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_SH_BAS},0)", font=F_FORM, fmt=FMT_PRICE)
        set_cell(ws_is, R_IS_EPS_DIL, col_i, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_SH_DIL},0)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)

    # Projected shares: FY26E avg diluted ~13.28M (9M26A avg = 13.329M, Q326 = 13.135M), then retired by Buybacks / Est. Avg Price + ~0.12M option issuance
    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        sc_col = get_column_letter(4 + idx_p)
        if idx_p == 0:
            set_cell(ws_is, R_IS_SH_BAS, col_i, 13.210, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES,
                     comment="FY26E weighted average basic shares (9M26A = 13.300M, Q326 = 13.058M) [ASSUMPTION].")
            set_cell(ws_is, R_IS_SH_DIL, col_i, 13.280, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES,
                     comment="FY26E weighted average diluted shares (9M26A = 13.329M, Q326 = 13.135M) [ASSUMPTION].")
        else:
            pcl = get_column_letter(col_i - 1)
            # Net share reduction = Buybacks / (Current Price * 1.05^t) - 0.08M net option/PSU issuance
            px_esc = 1.05 ** idx_p
            set_cell(ws_is, R_IS_SH_BAS, col_i,
                     f"=MAX(8.0,{pcl}{R_IS_SH_BAS}-Scenarios!{sc_col}{scen_active_rows['buyback_m']}/('Valuation Summary'!$C$6*{px_esc:.4f})+0.08)",
                     font=F_FORM, fmt=FMT_SHARES)
            set_cell(ws_is, R_IS_SH_DIL, col_i, f"={cl}{R_IS_SH_BAS}+0.16", font=F_FORM, fmt=FMT_SHARES)
        set_cell(ws_is, R_IS_EPS_BAS, col_i, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_SH_BAS},0)", font=F_FORM, fmt=FMT_PRICE)
        set_cell(ws_is, R_IS_EPS_DIL, col_i, f"=IFERROR({cl}{R_IS_NI}/{cl}{R_IS_SH_DIL},0)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)

    # Memo Section: GAAP EBITDA (SBC Expensed) vs. Management Non-GAAP Reconciliation
    add_section_hdr(ws_is, 28, "MEMO: GAAP EBITDA (SBC EXPENSED) & EXPLICIT NON-GAAP RECONCILIATION", 13)
    set_cell(ws_is, R_IS_DA_TOT, 1, "Total Depreciation & Amortization (D&A)", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_DA_TOT, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_EBITDA, 1, "GAAP EBITDA (EBIT + D&A; SBC Strictly Expensed)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
    set_cell(ws_is, R_IS_EBITDA, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_SUBTOT)
    set_cell(ws_is, R_IS_EBITDA_M, 1, "  GAAP EBITDA Margin (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_is, R_IS_EBITDA_M, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_SBC_MEMO, 1, "Memo: Stock-Based Compensation (Embedded in SG&A)", font=F_FORM_I, align=AL_L)
    set_cell(ws_is, R_IS_SBC_MEMO, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_ADJ_EBITDA, 1, "Non-GAAP Adjusted EBITDA (Mgmt Basis, Excl. SBC & Discrete)", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_ADJ_EBITDA, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_ADJ_EBITDA_M, 1, "  Non-GAAP Adjusted EBITDA Margin (%)", font=F_FORM_I, align=AL_L)
    set_cell(ws_is, R_IS_ADJ_EBITDA_M, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_ADJ_NI, 1, "Non-GAAP Adjusted Net Income (Mgmt Basis)", font=F_FORM, align=AL_L)
    set_cell(ws_is, R_IS_ADJ_NI, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_is, R_IS_ADJ_EPS, 1, "Non-GAAP Adjusted Diluted EPS (Mgmt Basis)", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_is, R_IS_ADJ_EPS, 2, "$/sh", font=F_FORM_I, align=AL_C, border=B_SUBTOT)

    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col_i)
        set_cell(ws_is, R_IS_DA_TOT, col_i, f"={cl}{R_IS_DEP}+{cl}{R_IS_AMORT}", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_is, R_IS_EBITDA, col_i, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA_TOT}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_SUBTOT)
        set_cell(ws_is, R_IS_EBITDA_M, col_i, f"=IFERROR({cl}{R_IS_EBITDA}/{cl}{R_IS_REV},0)", font=F_FORM_I, fmt=FMT_PCT)
        set_cell(ws_is, R_IS_SBC_MEMO, col_i, round(is_hist["sbc"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed 10-K Note 4 / Cash Flow Statement (Option + Noncash LTIP + Director stock comp).")
        set_cell(ws_is, R_IS_ADJ_EBITDA, col_i, round(is_hist["adj_ebitda"][idx_c], 2), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed Earnings Releases (Non-GAAP Adjusted EBITDA reconciliation; strictly separated from GAAP).")
        set_cell(ws_is, R_IS_ADJ_EBITDA_M, col_i, f"=IFERROR({cl}{R_IS_ADJ_EBITDA}/{cl}{R_IS_REV},0)", font=F_FORM_I, fmt=FMT_PCT)
        set_cell(ws_is, R_IS_ADJ_NI, col_i, round(is_hist["adj_ni"][idx_c], 2), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed Earnings Releases (Non-GAAP Adjusted Net Income reconciliation).")
        set_cell(ws_is, R_IS_ADJ_EPS, col_i, f"=IFERROR({cl}{R_IS_ADJ_NI}/{cl}{R_IS_SH_DIL},0)", font=F_FORM_B, fmt=FMT_PRICE, border=B_SUBTOT)

    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        sc_col = get_column_letter(4 + idx_p)
        set_cell(ws_is, R_IS_DA_TOT, col_i, f"={cl}{R_IS_DEP}+{cl}{R_IS_AMORT}", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_is, R_IS_EBITDA, col_i, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA_TOT}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_SUBTOT)
        set_cell(ws_is, R_IS_EBITDA_M, col_i, f"=IFERROR({cl}{R_IS_EBITDA}/{cl}{R_IS_REV},0)", font=F_FORM_I, fmt=FMT_PCT)
        set_cell(ws_is, R_IS_SBC_MEMO, col_i, f"={cl}{R_IS_REV}*Scenarios!{sc_col}{scen_active_rows['sbc_pct']}", font=F_FORM_I, fmt=FMT_USD)
        set_cell(ws_is, R_IS_ADJ_EBITDA, col_i, f"={cl}{R_IS_EBITDA}+{cl}{R_IS_SBC_MEMO}+{cl}{R_IS_OTH_OP}", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_is, R_IS_ADJ_EBITDA_M, col_i, f"=IFERROR({cl}{R_IS_ADJ_EBITDA}/{cl}{R_IS_REV},0)", font=F_FORM_I, fmt=FMT_PCT)
        # Adjusted NI = GAAP NI + (SBC + Reacquired Franchise Amort + Other Op) * (1 - TaxRate)
        set_cell(ws_is, R_IS_ADJ_NI, col_i, f"={cl}{R_IS_NI}+({cl}{R_IS_SBC_MEMO}+{cl}{R_IS_AMORT}*0.92+{cl}{R_IS_OTH_OP})*(1-{cl}{R_IS_ETR})",
                 font=F_FORM, fmt=FMT_USD)
        set_cell(ws_is, R_IS_ADJ_EPS, col_i, f"=IFERROR({cl}{R_IS_ADJ_NI}/{cl}{R_IS_SH_DIL},0)", font=F_FORM_B, fmt=FMT_PRICE, border=B_SUBTOT)

    # =========================================================================
    # TAB 5: BALANCE SHEET (Full Integrated BS + Balance Check = 0.00 Every Year)
    # Note: Built alongside Cash Flow Statement with exact row coordinates locked!
    # =========================================================================
    add_banner(
        ws_bs,
        "CHEMED CORPORATION (NYSE: CHE) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | FY2021A–FY2025A, Q3 2026A (Latest Actual Bridge Anchor), FY2026E–FY2030E",
        13,
    )
    add_col_hdrs(ws_bs, 4, BS_HDRS)

    # Locked BS Row Coordinates
    R_BS_CASH = 6
    R_BS_AR = 7
    R_BS_INV = 8
    R_BS_PREP = 9
    R_BS_CA = 10
    R_BS_DEFCOMP_A = 11
    R_BS_PPE = 12
    R_BS_ROU = 13
    R_BS_INTANG = 14
    R_BS_GW = 15
    R_BS_OTHA = 16
    R_BS_TA = 17
    # Liabilities
    R_BS_AP = 19
    R_BS_STD = 20
    R_BS_ACCR_INS = 21
    R_BS_ACCR_COMP = 22
    R_BS_OTH_CL = 23
    R_BS_CL = 24  # Wait: update R_BS_LTD below! Let's check exact rows carefully!
    # WAIT — earlier IS linked R_BS_LTD = 24! Let's keep R_BS_LTD = 26 and fix IS formula reference right after!
    R_BS_DTL = 25
    R_BS_LTD = 26
    R_BS_DEFCOMP_L = 27
    R_BS_LT_LEASE = 28
    R_BS_OTH_L = 29
    R_BS_TL = 30
    # Equity
    R_BS_CAP_APIC = 32
    R_BS_RE = 33
    R_BS_TREAS = 34
    R_BS_DEF_EQ = 35
    R_BS_EQ = 36
    R_BS_TLE = 37
    R_BS_CHK = 38
    # Working capital & leverage memos
    R_BS_NWC = 40
    R_BS_DSO = 41
    R_BS_DPO = 42
    R_BS_TOT_DEBT = 43
    R_BS_NET_DEBT = 44

    # Fix IS Interest Expense cross-sheet link to exact R_BS_LTD = 26!
    for idx_p, col_i in enumerate(PROJ_COLS):
        if idx_p > 0:
            pcl = get_column_letter(col_i - 1)
            ws_is.cell(row=R_IS_INT_EXP, column=col_i).value = f"=-('Balance Sheet'!{pcl}{R_BS_LTD}*WACC!$C$17+1.5)"

    # Exact Historical BS ($M from FY2021 XBRL, FY2023 10-K, FY2025 10-K, Q3 2026 10-Q)
    bs_hist = {
        "cash":       [32.895, 74.126, 263.958, 178.350, 74.515, 48.427],
        "ar":         [137.217, 139.408, 181.511, 171.163, 182.575, 254.861],
        "inv":        [10.109, 10.272, 12.004, 8.193, 7.543, 7.748],
        "prep":       [50.065, 48.806, 43.370, 37.042, 37.983, 54.692],  # Prepaid taxes + Prepaid expenses
        "defcomp_a":  [98.884, 93.196, 106.126, 130.960, 140.347, 144.845],
        "ppe":        [193.680, 199.714, 203.840, 200.837, 205.662, 216.961],
        "rou":        [125.048, 135.662, 126.387, 127.323, 131.151, 144.029],
        "intang":     [108.096, 99.726, 90.264, 92.206, 82.764, 78.791],
        "gw":         [578.591, 581.295, 585.017, 666.744, 666.999, 754.758],
        "otha":       [8.138, 59.807, 55.618, 55.757, 8.650, 13.327],
        # Liabilities
        "ap":         [73.024, 41.884, 64.034, 44.146, 64.459, 65.297],
        "std":        [0.000, 5.000, 0.000, 0.000, 0.000, 0.000],
        "accr_ins":   [55.918, 58.515, 58.568, 56.703, 62.054, 77.044],
        "accr_comp":  [95.598, 87.350, 88.381, 92.073, 58.329, 89.044],
        "oth_cl":     [77.859, 104.456, 101.067, 92.773, 102.288, 99.549],  # ST lease + Income taxes + Accrued legal + Other curr liab
        "dtl":        [23.183, 38.613, 30.321, 25.945, 19.313, 18.855],
        "ltd":        [185.000, 92.500, 0.000, 0.000, 0.000, 236.000],
        "defcomp_l":  [98.597, 92.330, 104.069, 126.035, 136.139, 142.421],
        "lt_lease":   [100.629, 110.513, 100.776, 98.538, 102.867, 114.985],
        "oth_l":      [9.642, 12.136, 13.003, 13.369, 13.335, 13.823],
        # Equity
        "cap_apic":   [1080.855, 1186.695, 1378.457, 1521.598, 1629.792, 1731.270],  # Capital Stock + Paid-in Capital
        "re":         [1970.311, 2197.918, 2446.925, 2721.832, 2955.375, 3135.794],
        "treas":      [-2430.094, -2588.145, -2719.588, -3126.660, -3608.117, -4008.128],
        "def_eq":     [2.201, 2.247, 2.082, 2.223, 2.355, 2.485],
    }

    # Cash Flow Statement Row Coordinates (Locked BEFORE writing BS Cash links!)
    R_CF_NI = 6
    R_CF_DA = 7
    R_CF_SBC = 8
    R_CF_OTH_NC = 9
    R_CF_D_AR = 10
    R_CF_D_INV = 11
    R_CF_D_PREP = 12
    R_CF_D_AP = 13
    R_CF_D_ACCR = 14
    R_CF_D_NWC_TOT = 15
    R_CF_CFO = 16
    R_CF_CAPEX = 18
    R_CF_ACQ = 19
    R_CF_OTH_I = 20
    R_CF_CFI = 21
    R_CF_DEBT = 23
    R_CF_BUYBACK = 24
    R_CF_DIV = 25
    R_CF_OPT_PROC = 26
    R_CF_OTH_F = 27
    R_CF_CFF = 28
    R_CF_NET_CHG = 30
    R_CF_BEG_CASH = 31
    R_CF_END_CASH = 32
    R_CF_FCF = 34
    R_CF_FCF_M = 35
    R_CF_FCF_CONV = 36
    R_CF_TIE = 37

    add_section_hdr(ws_bs, 5, "ASSETS", 13)
    bs_asset_rows = [
        (R_BS_CASH, "Cash and Cash Equivalents", "cash"),
        (R_BS_AR, "Accounts Receivable, Net", "ar"),
        (R_BS_INV, "Inventories", "inv"),
        (R_BS_PREP, "Prepaid Expenses & Prepaid Taxes", "prep"),
    ]
    for row_i, lbl, key in bs_asset_rows:
        set_cell(ws_bs, row_i, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_bs, row_i, 2, "$M", font=F_FORM_I, align=AL_C)
        for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_bs, row_i, col_i, round(bs_hist[key][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment="Source: Chemed FY2021-FY2025 10-K / XBRL & Q3 2026 10-Q Balance Sheets.")

    # Projected Current Assets (FY26E-FY30E roll cleanly from FY25A Col G!)
    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        # Cash = CF Ending Cash
        set_cell(ws_bs, R_BS_CASH, col_i, f"='Cash Flow Statement'!{cl}{R_CF_END_CASH}", font=F_LINK, fmt=FMT_USD)
        # AR = 31.0 DSO in FY26E (reflecting Q326 RotoCo/VITAS ramp), normalizing to 29.0 DSO by FY30E
        dso_p = [31.0, 30.0, 29.5, 29.0, 29.0][idx_p]
        set_cell(ws_bs, R_BS_AR, col_i, f"='Income Statement'!{cl}{R_IS_REV}*{dso_p}/365", font=F_FORM, fmt=FMT_USD)
        # Inventory = 0.30% of rev (service business minimal inventory)
        set_cell(ws_bs, R_BS_INV, col_i, f"='Income Statement'!{cl}{R_IS_REV}*0.003", font=F_FORM, fmt=FMT_USD)
        # Prepaids = 1.65% of rev
        set_cell(ws_bs, R_BS_PREP, col_i, f"='Income Statement'!{cl}{R_IS_REV}*0.0165", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_bs, R_BS_CA, 1, "Total Current Assets", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, R_BS_CA, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_bs, R_BS_CA, col_i, f"=SUM({cl}{R_BS_CASH}:{cl}{R_BS_PREP})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)

    bs_nca_rows = [
        (R_BS_DEFCOMP_A, "Deferred Compensation Plan Trust Assets", "defcomp_a"),
        (R_BS_PPE, "Properties and Equipment, Net (PP&E)", "ppe"),
        (R_BS_ROU, "Operating Lease Right-of-Use Assets", "rou"),
        (R_BS_INTANG, "Identifiable Intangible Assets, Net", "intang"),
        (R_BS_GW, "Goodwill", "gw"),
        (R_BS_OTHA, "Other Non-Current Assets", "otha"),
    ]
    for row_i, lbl, key in bs_nca_rows:
        set_cell(ws_bs, row_i, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_bs, row_i, 2, "$M", font=F_FORM_I, align=AL_C)
        for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_bs, row_i, col_i, round(bs_hist[key][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment="Source: Chemed 10-K & Q3 2026 10-Q Balance Sheets.")

    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        # Def Comp Trust Assets held constant at FY26E Q3 actual ($144.845M) matched with liability
        set_cell(ws_bs, R_BS_DEFCOMP_A, col_i, f"={pcl}{R_BS_DEFCOMP_A}", font=F_FORM, fmt=FMT_USD)
        # PP&E roll-forward: Prior PP&E - CF CapEx (negative on CF) + Acq PP&E (FY26E $4.657M) - IS Depreciation
        acq_ppe = "+4.657" if idx_p == 0 else ""
        set_cell(ws_bs, R_BS_PPE, col_i, f"={pcl}{R_BS_PPE}-'Cash Flow Statement'!{cl}{R_CF_CAPEX}{acq_ppe}-'Income Statement'!{cl}{R_IS_DEP}",
                 font=F_FORM, fmt=FMT_USD)
        # Operating Lease ROU held constant from prior period (matched with LT Lease Liab -> net cash impact 0)
        set_cell(ws_bs, R_BS_ROU, col_i, f"={pcl}{R_BS_ROU}", font=F_FORM, fmt=FMT_USD)
        # Intangibles roll-forward: Prior Intang + Acq Intang (FY26E $3.804M) - IS Amortization
        acq_int = "+3.804" if idx_p == 0 else ""
        set_cell(ws_bs, R_BS_INTANG, col_i, f"=MAX(0,{pcl}{R_BS_INTANG}{acq_int}-'Income Statement'!{cl}{R_IS_AMORT})",
                 font=F_FORM, fmt=FMT_USD)
        # Goodwill roll-forward: Prior GW + Acq Goodwill (FY26E = -CF Acq - 4.657 - 3.804 = $87.589M; FY27-30E = -CF Acq)
        if idx_p == 0:
            set_cell(ws_bs, R_BS_GW, col_i, f"={pcl}{R_BS_GW}-'Cash Flow Statement'!{cl}{R_CF_ACQ}-4.657-3.804", font=F_FORM, fmt=FMT_USD)
        else:
            set_cell(ws_bs, R_BS_GW, col_i, f"={pcl}{R_BS_GW}-'Cash Flow Statement'!{cl}{R_CF_ACQ}", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_OTHA, col_i, f"={pcl}{R_BS_OTHA}", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_bs, R_BS_TA, 1, "TOTAL ASSETS", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_bs, R_BS_TA, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_bs, R_BS_TA, col_i, f"={cl}{R_BS_CA}+SUM({cl}{R_BS_DEFCOMP_A}:{cl}{R_BS_OTHA})",
                 font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    # --- LIABILITIES ---
    add_section_hdr(ws_bs, 18, "LIABILITIES", 13)
    bs_cl_rows = [
        (R_BS_AP, "Accounts Payable", "ap"),
        (R_BS_STD, "Short-Term / Current Portion of Debt", "std"),
        (R_BS_ACCR_INS, "Accrued Insurance Liabilities", "accr_ins"),
        (R_BS_ACCR_COMP, "Accrued Compensation", "accr_comp"),
        (R_BS_OTH_CL, "Short-Term Lease & Other Current Liabilities", "oth_cl"),
    ]
    for row_i, lbl, key in bs_cl_rows:
        set_cell(ws_bs, row_i, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_bs, row_i, 2, "$M", font=F_FORM_I, align=AL_C)
        for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_bs, row_i, col_i, round(bs_hist[key][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment="Source: Chemed 10-K & Q3 2026 10-Q Balance Sheets.")

    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        # AP = 14.0 DPO of COGS
        set_cell(ws_bs, R_BS_AP, col_i, f"='Income Statement'!{cl}{R_IS_COGS}*14.0/365", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_STD, col_i, 0.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD, comment="No current maturities under 5Y revolver [ASSUMPTION].")
        set_cell(ws_bs, R_BS_ACCR_INS, col_i, f"='Income Statement'!{cl}{R_IS_REV}*0.028", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_ACCR_COMP, col_i, f"='Income Statement'!{cl}{R_IS_REV}*0.031", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_OTH_CL, col_i, f"='Income Statement'!{cl}{R_IS_REV}*0.039", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_bs, R_BS_CL, 1, "Total Current Liabilities", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, R_BS_CL, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_bs, R_BS_CL, col_i, f"=SUM({cl}{R_BS_AP}:{cl}{R_BS_OTH_CL})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)

    bs_ncl_rows = [
        (R_BS_DTL, "Deferred Income Taxes", "dtl"),
        (R_BS_LTD, "Long-Term Debt (Revolving Credit Facility)", "ltd"),
        (R_BS_DEFCOMP_L, "Deferred Compensation Liabilities", "defcomp_l"),
        (R_BS_LT_LEASE, "Long-Term Operating Lease Liabilities (ASC 842)", "lt_lease"),
        (R_BS_OTH_L, "Other Non-Current Liabilities", "oth_l"),
    ]
    for row_i, lbl, key in bs_ncl_rows:
        set_cell(ws_bs, row_i, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_bs, row_i, 2, "$M", font=F_FORM_I, align=AL_C)
        for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_bs, row_i, col_i, round(bs_hist[key][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment="Source: Chemed 10-K & Q3 2026 10-Q Balance Sheets. ASC 842 operating leases excluded from financial debt.")

    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        set_cell(ws_bs, R_BS_DTL, col_i, f"={pcl}{R_BS_DTL}", font=F_FORM, fmt=FMT_USD)
        # Long-Term Debt roll-forward = Prior LTD + Net Debt Draw/(Repayment) from CF!
        set_cell(ws_bs, R_BS_LTD, col_i, f"=MAX(0,{pcl}{R_BS_LTD}+'Cash Flow Statement'!{cl}{R_CF_DEBT})", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_DEFCOMP_L, col_i, f"={pcl}{R_BS_DEFCOMP_L}", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_LT_LEASE, col_i, f"={pcl}{R_BS_LT_LEASE}", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_OTH_L, col_i, f"={pcl}{R_BS_OTH_L}", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_bs, R_BS_TL, 1, "TOTAL LIABILITIES", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, R_BS_TL, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_bs, R_BS_TL, col_i, f"={cl}{R_BS_CL}+SUM({cl}{R_BS_DTL}:{cl}{R_BS_OTH_L})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)

    # --- STOCKHOLDERS' EQUITY ---
    add_section_hdr(ws_bs, 31, "STOCKHOLDERS' EQUITY", 13)
    bs_eq_rows = [
        (R_BS_CAP_APIC, "Capital Stock & Paid-In Capital", "cap_apic"),
        (R_BS_RE, "Retained Earnings", "re"),
        (R_BS_TREAS, "Treasury Stock, at Cost", "treas"),
        (R_BS_DEF_EQ, "Deferred Compensation Payable in Company Stock", "def_eq"),
    ]
    for row_i, lbl, key in bs_eq_rows:
        set_cell(ws_bs, row_i, 1, lbl, font=F_FORM, align=AL_L)
        set_cell(ws_bs, row_i, 2, "$M", font=F_FORM_I, align=AL_C)
        for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
            set_cell(ws_bs, row_i, col_i, round(bs_hist[key][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                     comment="Source: Chemed 10-K & Q3 2026 10-Q Balance Sheets.")

    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        # Capital Stock & APIC = Prior + SBC + Option Exercise Proceeds
        set_cell(ws_bs, R_BS_CAP_APIC, col_i,
                 f"={pcl}{R_BS_CAP_APIC}+'Cash Flow Statement'!{cl}{R_CF_SBC}+'Cash Flow Statement'!{cl}{R_CF_OPT_PROC}",
                 font=F_LINK, fmt=FMT_USD)
        # Retained Earnings = Prior + Net Income + Dividends (negative on CF)
        set_cell(ws_bs, R_BS_RE, col_i,
                 f"={pcl}{R_BS_RE}+'Income Statement'!{cl}{R_IS_NI}+'Cash Flow Statement'!{cl}{R_CF_DIV}",
                 font=F_LINK, fmt=FMT_USD)
        # Treasury Stock = Prior + Share Repurchases (negative on CF) + Other Financing (tax withholding surrenders)
        set_cell(ws_bs, R_BS_TREAS, col_i,
                 f"={pcl}{R_BS_TREAS}+'Cash Flow Statement'!{cl}{R_CF_BUYBACK}+'Cash Flow Statement'!{cl}{R_CF_OTH_F}",
                 font=F_LINK, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_DEF_EQ, col_i, f"={pcl}{R_BS_DEF_EQ}", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_bs, R_BS_EQ, 1, "TOTAL STOCKHOLDERS' EQUITY", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, R_BS_EQ, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    set_cell(ws_bs, R_BS_TLE, 1, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_bs, R_BS_TLE, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    set_cell(ws_bs, R_BS_CHK, 1, "BALANCE SHEET CHECK (Assets - L&E = 0.00)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_BOX)
    set_cell(ws_bs, R_BS_CHK, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_BOX)

    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_bs, R_BS_EQ, col_i, f"=SUM({cl}{R_BS_CAP_APIC}:{cl}{R_BS_DEF_EQ})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
        set_cell(ws_bs, R_BS_TLE, col_i, f"={cl}{R_BS_TL}+{cl}{R_BS_EQ}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_bs, R_BS_CHK, col_i, f"=ROUND({cl}{R_BS_TA}-{cl}{R_BS_TLE},2)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_BOX)

    # Working Capital & Leverage Memos
    add_section_hdr(ws_bs, 39, "WORKING CAPITAL, DEBT & LIQUIDITY METRICS", 13)
    set_cell(ws_bs, R_BS_NWC, 1, "Operating Net Working Capital (ex-Cash & ST Debt)", font=F_FORM, align=AL_L)
    set_cell(ws_bs, R_BS_NWC, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_bs, R_BS_DSO, 1, "  Days Sales Outstanding (DSO)", font=F_FORM_I, align=AL_L)
    set_cell(ws_bs, R_BS_DSO, 2, "Days", font=F_FORM_I, align=AL_C)
    set_cell(ws_bs, R_BS_DPO, 1, "  Days Payable Outstanding (DPO)", font=F_FORM_I, align=AL_L)
    set_cell(ws_bs, R_BS_DPO, 2, "Days", font=F_FORM_I, align=AL_C)
    set_cell(ws_bs, R_BS_TOT_DEBT, 1, "Total Gross Financial Debt (ex-ASC 842 Operating Leases)", font=F_FORM_B, align=AL_L)
    set_cell(ws_bs, R_BS_TOT_DEBT, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_bs, R_BS_NET_DEBT, 1, "Net Debt / (Net Cash)", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_bs, R_BS_NET_DEBT, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)

    for col_i in ALL_COLS:
        cl = get_column_letter(col_i)
        set_cell(ws_bs, R_BS_NWC, col_i, f"=({cl}{R_BS_CA}-{cl}{R_BS_CASH})-({cl}{R_BS_CL}-{cl}{R_BS_STD})", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_DSO, col_i, f"=IFERROR({cl}{R_BS_AR}/'Income Statement'!{cl}{R_IS_REV}*365,0)", font=F_FORM_I, fmt=FMT_DAYS)
        set_cell(ws_bs, R_BS_DPO, col_i, f"=IFERROR({cl}{R_BS_AP}/'Income Statement'!{cl}{R_IS_COGS}*365,0)", font=F_FORM_I, fmt=FMT_DAYS)
        set_cell(ws_bs, R_BS_TOT_DEBT, col_i, f"={cl}{R_BS_STD}+{cl}{R_BS_LTD}", font=F_FORM_B, fmt=FMT_USD)
        set_cell(ws_bs, R_BS_NET_DEBT, col_i, f"={cl}{R_BS_TOT_DEBT}-{cl}{R_BS_CASH}", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)

    # =========================================================================
    # TAB 4: CASH FLOW STATEMENT (Exact SEC Historicals + Integrated Forecasts)
    # =========================================================================
    add_banner(
        ws_cf,
        "CHEMED CORPORATION (NYSE: CHE) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Fully Integrated with IS & BS (Cash Tie-Out = 0.00)",
        13,
    )
    add_col_hdrs(ws_cf, 4, PERIOD_HDRS)

    # Exact Historical CF ($M from FY2023/FY2025 10-K & Q3 2026 10-Q; LTM = FY25 + 9M26 - 9M25)
    cf_hist = {
        "oth_nc":   [-24.942, 1.139, -3.977, 9.574, 43.063, 43.063 + (-2.444) - 34.482],
        "d_ar":     [-8.431, -2.414, -41.488, 10.678, -11.596, -11.596 + (-71.304) - (-44.403)],
        "d_inv":    [-3.014, -0.162, -1.732, 3.831, 0.650, 0.650 + (-0.205) - (-0.045)],
        "d_prep":   [-6.511, 2.397, 0.087, 4.237, -0.844, -0.844 + (-11.528) - (-8.603)],
        "d_ap":     [9.832, 15.343, -9.348, -9.279, -5.194, -5.194 + 27.783 - 10.102],
        "d_accr":   [-20.401, -0.996, 11.748, 2.182, -6.217, -6.217 + (-7.685) - (-2.162)],
        "capex":    [-58.675, -57.325, -56.854, -49.531, -62.795, -62.795 + (-51.355) - (-46.447)],
        "acq":      [0.000, -3.529, -3.994, -97.400, -0.225, -0.225 + (-96.050) - (-0.225)],
        "oth_i":    [0.918, 1.452, 0.206, 3.020, 3.680, 3.680 + (-0.014) - 3.283],
        "debt":     [185.000, -87.500, -97.500, 0.000, 0.000, 236.000],
        "buyback":  [-576.042, -114.515, -67.697, -361.389, -431.500, -431.500 + (-350.042) - (-256.944)],
        "div":      [-22.016, -22.017, -23.502, -27.092, -31.695, -31.695 + (-25.234) - (-23.196)],
        "opt_proc": [35.848, 44.968, 102.192, 56.517, 27.152, 27.152 + 30.281 - 27.152],
        "oth_f":    [-3.410, -30.189, 6.682, -27.230, 3.276, -8.000],
        "beg_cash": [162.675, 32.895, 74.126, 263.958, 178.350, 129.752],
    }
    # Ensure exact CFO sum for FY2021-FY2025 matches 10-K to $0.001M by checking oth_nc residual!
    cfo_exact = [308.597, 309.886, 330.299, 417.497, 388.272, 388.272 + 229.622 - 254.739]
    ni_exact = [268.550, 249.624, 272.509, 301.999, 265.238, 265.238 + 205.653 - 188.487]
    da_exact = [59.051, 59.172, 60.865, 63.049, 64.841, 64.841 + 51.260 - 48.511]
    sbc_exact = is_hist["sbc"]
    for i in range(6):
        nwc_s = cf_hist["d_ar"][i] + cf_hist["d_inv"][i] + cf_hist["d_prep"][i] + cf_hist["d_ap"][i] + cf_hist["d_accr"][i]
        cf_hist["oth_nc"][i] = round(cfo_exact[i] - (ni_exact[i] + da_exact[i] + sbc_exact[i] + nwc_s), 3)
    # Also ensure LTM CFF reconciles Beg Cash $129.752M to End Cash $48.427M
    ltm_cfi = cf_hist["capex"][5] + cf_hist["acq"][5] + cf_hist["oth_i"][5]
    ltm_cff_req = (48.427 - 129.752) - cfo_exact[5] - ltm_cfi
    cf_hist["oth_f"][5] = round(ltm_cff_req - (cf_hist["debt"][5] + cf_hist["buyback"][5] + cf_hist["div"][5] + cf_hist["opt_proc"][5]), 3)

    add_section_hdr(ws_cf, 5, "OPERATING ACTIVITIES", 13)
    set_cell(ws_cf, R_CF_NI, 1, "Net Income", font=F_FORM_B, align=AL_L)
    set_cell(ws_cf, R_CF_DA, 1, "Depreciation and Amortization", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_SBC, 1, "Stock-Based Compensation (Non-Cash)", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_OTH_NC, 1, "Deferred Taxes & Other Operating Adjustments", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_D_AR, 1, "  (Increase) / Decrease in Accounts Receivable", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_D_INV, 1, "  (Increase) / Decrease in Inventories", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_D_PREP, 1, "  (Increase) / Decrease in Prepaid Expenses & Taxes", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_D_AP, 1, "  Increase / (Decrease) in Accounts Payable", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_D_ACCR, 1, "  Increase / (Decrease) in Accrued & Other Current Liabilities", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_D_NWC_TOT, 1, "Total Changes in Operating Working Capital", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_cf, R_CF_CFO, 1, "Net Cash Provided by Operating Activities (CFO)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)

    for rr in [R_CF_NI, R_CF_DA, R_CF_SBC, R_CF_OTH_NC, R_CF_D_AR, R_CF_D_INV, R_CF_D_PREP, R_CF_D_AP, R_CF_D_ACCR, R_CF_D_NWC_TOT, R_CF_CFO]:
        set_cell(ws_cf, rr, 2, "$M", font=F_FORM_I, align=AL_C, fill=TOTAL_FILL if rr == R_CF_CFO else None)

    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col_i)
        set_cell(ws_cf, R_CF_NI, col_i, f"='Income Statement'!{cl}{R_IS_NI}", font=F_LINK_B, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_DA, col_i, f"='Income Statement'!{cl}{R_IS_DA_TOT}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_SBC, col_i, f"='Income Statement'!{cl}{R_IS_SBC_MEMO}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_OTH_NC, col_i, cf_hist["oth_nc"][idx_c], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Deferred taxes, litigation, lease & other operating non-cash items per 10-K/10-Q CF Statement.")
        set_cell(ws_cf, R_CF_D_AR, col_i, round(cf_hist["d_ar"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_INV, col_i, round(cf_hist["d_inv"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_PREP, col_i, round(cf_hist["d_prep"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_AP, col_i, round(cf_hist["d_ap"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_ACCR, col_i, round(cf_hist["d_accr"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_NWC_TOT, col_i, f"=SUM({cl}{R_CF_D_AR}:{cl}{R_CF_D_ACCR})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
        set_cell(ws_cf, R_CF_CFO, col_i, f"=SUM({cl}{R_CF_NI}:{cl}{R_CF_OTH_NC})+{cl}{R_CF_D_NWC_TOT}",
                 font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        set_cell(ws_cf, R_CF_NI, col_i, f"='Income Statement'!{cl}{R_IS_NI}", font=F_LINK_B, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_DA, col_i, f"='Income Statement'!{cl}{R_IS_DA_TOT}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_SBC, col_i, f"='Income Statement'!{cl}{R_IS_SBC_MEMO}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_OTH_NC, col_i, 0.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD, comment="Assumed neutral non-cash working adjustments [ASSUMPTION].")
        # Exact BS Working Capital deltas (ensures Balance Sheet balances to 0.00!)
        set_cell(ws_cf, R_CF_D_AR, col_i, f"=-('Balance Sheet'!{cl}{R_BS_AR}-'Balance Sheet'!{pcl}{R_BS_AR})", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_INV, col_i, f"=-('Balance Sheet'!{cl}{R_BS_INV}-'Balance Sheet'!{pcl}{R_BS_INV})", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_PREP, col_i, f"=-('Balance Sheet'!{cl}{R_BS_PREP}-'Balance Sheet'!{pcl}{R_BS_PREP})", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_AP, col_i, f"='Balance Sheet'!{cl}{R_BS_AP}-'Balance Sheet'!{pcl}{R_BS_AP}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_ACCR, col_i,
                 f"=SUM('Balance Sheet'!{cl}{R_BS_ACCR_INS}:{cl}{R_BS_OTH_CL})-SUM('Balance Sheet'!{pcl}{R_BS_ACCR_INS}:{pcl}{R_BS_OTH_CL})",
                 font=F_LINK, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_D_NWC_TOT, col_i, f"=SUM({cl}{R_CF_D_AR}:{cl}{R_CF_D_ACCR})", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
        set_cell(ws_cf, R_CF_CFO, col_i, f"=SUM({cl}{R_CF_NI}:{cl}{R_CF_OTH_NC})+{cl}{R_CF_D_NWC_TOT}",
                 font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    # Investing Activities
    add_section_hdr(ws_cf, 17, "INVESTING ACTIVITIES", 13)
    set_cell(ws_cf, R_CF_CAPEX, 1, "Capital Expenditures (CapEx)", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_ACQ, 1, "Business Combinations / Acquisitions, Net of Cash", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_OTH_I, 1, "Proceeds from Asset Sales & Other Investing", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_CFI, 1, "Net Cash Used in Investing Activities (CFI)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    for rr in [R_CF_CAPEX, R_CF_ACQ, R_CF_OTH_I, R_CF_CFI]:
        set_cell(ws_cf, rr, 2, "$M", font=F_FORM_I, align=AL_C, fill=TOTAL_FILL if rr == R_CF_CFI else None)

    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col_i)
        set_cell(ws_cf, R_CF_CAPEX, col_i, round(cf_hist["capex"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Source: Chemed FY2023/FY2025 10-K & Q3 2026 10-Q Cash Flow Statement.")
        set_cell(ws_cf, R_CF_ACQ, col_i, round(cf_hist["acq"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="FY24: $85M Covenant Health + RR franchises; 9M26: $96.05M RotoCo + 5 RR franchises.")
        set_cell(ws_cf, R_CF_OTH_I, col_i, round(cf_hist["oth_i"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_CFI, col_i, f"=SUM({cl}{R_CF_CAPEX}:{cl}{R_CF_OTH_I})", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        sc_col = get_column_letter(4 + idx_p)
        set_cell(ws_cf, R_CF_CAPEX, col_i, f"=-'Income Statement'!{cl}{R_IS_REV}*Scenarios!{sc_col}{scen_active_rows['capex_pct']}",
                 font=F_FORM, fmt=FMT_USD)
        # FY26E reflects exact 9M26A $96.05M acquisitions; FY27-30E modest $20M/yr tuck-in allowance
        set_cell(ws_cf, R_CF_ACQ, col_i, -96.050 if idx_p == 0 else -20.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="FY26E actual 9M26 franchise acquisitions ($96.05M); FY27E-30E normalized $20M tuck-in budget [ASSUMPTION].")
        set_cell(ws_cf, R_CF_OTH_I, col_i, 0.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_CFI, col_i, f"=SUM({cl}{R_CF_CAPEX}:{cl}{R_CF_OTH_I})", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    # Financing Activities (includes automated Minimum Cash / Revolver Sweep!)
    add_section_hdr(ws_cf, 22, "FINANCING ACTIVITIES", 13)
    set_cell(ws_cf, R_CF_DEBT, 1, "Net Revolver / Long-Term Debt Borrowings (Repayments)", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_BUYBACK, 1, "Purchases of Treasury Stock (Share Repurchases)", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_DIV, 1, "Cash Dividends Paid", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_OPT_PROC, 1, "Proceeds from Exercise of Stock Options", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_OTH_F, 1, "Tax Withholding Surrenders & Other Financing", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_CFF, 1, "Net Cash Provided by / (Used in) Financing Activities (CFF)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    for rr in [R_CF_DEBT, R_CF_BUYBACK, R_CF_DIV, R_CF_OPT_PROC, R_CF_OTH_F, R_CF_CFF]:
        set_cell(ws_cf, rr, 2, "$M", font=F_FORM_I, align=AL_C, fill=TOTAL_FILL if rr == R_CF_CFF else None)

    for idx_c, col_i in enumerate(HIST_COLS + [LTM_COL]):
        cl = get_column_letter(col_i)
        set_cell(ws_cf, R_CF_DEBT, col_i, round(cf_hist["debt"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_BUYBACK, col_i, round(cf_hist["buyback"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_DIV, col_i, round(cf_hist["div"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_OPT_PROC, col_i, round(cf_hist["opt_proc"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_OTH_F, col_i, round(cf_hist["oth_f"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_CFF, col_i, f"=SUM({cl}{R_CF_DEBT}:{cl}{R_CF_OTH_F})", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    # Projected Financing: Automated Revolver Sweep (Min Cash = $60M) so Cash NEVER goes negative in ANY scenario!
    for idx_p, col_i in enumerate(PROJ_COLS):
        cl = get_column_letter(col_i)
        pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
        sc_col = get_column_letter(4 + idx_p)
        set_cell(ws_cf, R_CF_BUYBACK, col_i, f"=-Scenarios!{sc_col}{scen_active_rows['buyback_m']}", font=F_LINK, fmt=FMT_USD)
        div_vals = [-34.0, -35.5, -37.0, -38.5, -40.0][idx_p]
        set_cell(ws_cf, R_CF_DIV, col_i, div_vals, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Growing quarterly dividend (~$2.56–$3.50/sh annualized on shrinking share count) [ASSUMPTION].")
        set_cell(ws_cf, R_CF_OPT_PROC, col_i, 35.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Historical average stock option exercise proceeds (9M26A=$30.3M) [ASSUMPTION].")
        set_cell(ws_cf, R_CF_OTH_F, col_i, -9.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD,
                 comment="Capital stock surrendered for SBC payroll tax withholding (~$9M/yr) [ASSUMPTION].")
        # Revolver Sweep: Target Min Cash = $60.0M.
        # Cash_Before_Debt = Beg_Cash + CFO + CFI + Buyback + Div + OptProc + OthF
        # If Cash_Before_Debt < 60 -> Draw (60 - Cash_Before_Debt); Else Pay down up to Prior Debt!
        cash_pre = f"({cl}{R_CF_BEG_CASH}+{cl}{R_CF_CFO}+{cl}{R_CF_CFI}+SUM({cl}{R_CF_BUYBACK}:{cl}{R_CF_OTH_F}))"
        set_cell(ws_cf, R_CF_DEBT, col_i,
                 f"=IF({cash_pre}<60, 60-{cash_pre}, -MIN('Balance Sheet'!{pcl}{R_BS_LTD}, {cash_pre}-60))",
                 font=F_FORM, fmt=FMT_USD,
                 comment="Automated Revolver / Minimum Cash ($60M) Sweep: draws revolver if cash < $60M, repays revolver with excess cash [ASSUMPTION].")
        set_cell(ws_cf, R_CF_CFF, col_i, f"=SUM({cl}{R_CF_DEBT}:{cl}{R_CF_OTH_F})", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    # Cash Roll-Forward & FCF Metrics
    add_section_hdr(ws_cf, 29, "CASH ROLL-FORWARD & FREE CASH FLOW SUMMARY", 13)
    set_cell(ws_cf, R_CF_NET_CHG, 1, "Net Increase / (Decrease) in Cash & Equivalents", font=F_FORM_B, align=AL_L)
    set_cell(ws_cf, R_CF_BEG_CASH, 1, "Beginning Cash and Cash Equivalents", font=F_FORM, align=AL_L)
    set_cell(ws_cf, R_CF_END_CASH, 1, "Ending Cash and Cash Equivalents", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_cf, R_CF_FCF, 1, "Levered Free Cash Flow (CFO - CapEx)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
    set_cell(ws_cf, R_CF_FCF_M, 1, "  Free Cash Flow Margin (% of Revenue)", font=F_FORM_I, align=AL_L)
    set_cell(ws_cf, R_CF_FCF_CONV, 1, "  FCF Conversion (% of GAAP Net Income)", font=F_FORM_I, align=AL_L)
    set_cell(ws_cf, R_CF_TIE, 1, "Cash Flow to Balance Sheet Tie-Out Check (= 0.00)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_BOX)

    for rr, u in [(R_CF_NET_CHG, "$M"), (R_CF_BEG_CASH, "$M"), (R_CF_END_CASH, "$M"),
                  (R_CF_FCF, "$M"), (R_CF_FCF_M, "%"), (R_CF_FCF_CONV, "%"), (R_CF_TIE, "$M")]:
        set_cell(ws_cf, rr, 2, u, font=F_FORM_I, align=AL_C, fill=TOTAL_FILL if rr in (R_CF_END_CASH, R_CF_FCF, R_CF_TIE) else None)

    for idx_c, col_i in enumerate(ALL_COLS):
        cl = get_column_letter(col_i)
        set_cell(ws_cf, R_CF_NET_CHG, col_i, f"={cl}{R_CF_CFO}+{cl}{R_CF_CFI}+{cl}{R_CF_CFF}", font=F_FORM_B, fmt=FMT_USD)
        if col_i in HIST_COLS + [LTM_COL]:
            set_cell(ws_cf, R_CF_BEG_CASH, col_i, round(cf_hist["beg_cash"][idx_c], 3), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD)
        else:
            pcl = "G" if col_i == 9 else get_column_letter(col_i - 1)
            set_cell(ws_cf, R_CF_BEG_CASH, col_i, f"={pcl}{R_CF_END_CASH}", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_cf, R_CF_END_CASH, col_i, f"={cl}{R_CF_BEG_CASH}+{cl}{R_CF_NET_CHG}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_cf, R_CF_FCF, col_i, f"={cl}{R_CF_CFO}+{cl}{R_CF_CAPEX}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_SUBTOT)
        set_cell(ws_cf, R_CF_FCF_M, col_i, f"=IFERROR({cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_REV},0)", font=F_FORM_I, fmt=FMT_PCT)
        set_cell(ws_cf, R_CF_FCF_CONV, col_i, f"=IFERROR({cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_NI},0)", font=F_FORM_I, fmt=FMT_PCT)
        set_cell(ws_cf, R_CF_TIE, col_i, f"=ROUND({cl}{R_CF_END_CASH}-'Balance Sheet'!{cl}{R_BS_CASH},2)",
                 font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_BOX)

    # Wire Scenarios tab summary output rows now that IS & CF rows are locked!
    scen_out_map = [
        (r_sc_rev, "Consolidated Revenue", "Income Statement", "$M", R_IS_REV, FMT_USD, True),
        (r_sc_ebitda, "GAAP EBITDA (SBC Expensed)", "Income Statement", "$M", R_IS_EBITDA, FMT_USD, True),
        (r_sc_ebitda_m, "GAAP EBITDA Margin", "Income Statement", "%", R_IS_EBITDA_M, FMT_PCT, False),
        (r_sc_ni, "GAAP Net Income", "Income Statement", "$M", R_IS_NI, FMT_USD, True),
        (r_sc_eps, "GAAP Diluted EPS", "Income Statement", "$/sh", R_IS_EPS_DIL, FMT_PRICE, True),
        (r_sc_fcf, "Levered Free Cash Flow", "Cash Flow Statement", "$M", R_CF_FCF, FMT_USD, True),
    ]
    for row_i, lbl, stab, u, srow, nfmt, has_cagr in scen_out_map:
        set_cell(ws_scen, row_i, 1, lbl, font=F_FORM_B if u != "%" else F_FORM_I, align=AL_L)
        set_cell(ws_scen, row_i, 2, stab, font=F_FORM_I, align=AL_C)
        set_cell(ws_scen, row_i, 3, u, font=F_FORM_I, align=AL_C)
        for idx_p, col_i in enumerate(PROJ_COLS):
            src_cl = get_column_letter(col_i)
            set_cell(ws_scen, row_i, 4 + idx_p, f"='{stab}'!{src_cl}{srow}", font=F_LINK, fmt=nfmt)
        if has_cagr:
            set_cell(ws_scen, row_i, 9, f"=IFERROR((H{row_i}/'{stab}'!G{srow})^(1/5)-1,0)", font=F_FORM_B, fmt=FMT_PCT)
        else:
            set_cell(ws_scen, row_i, 9, f"=H{row_i}-'{stab}'!G{srow}", font=F_FORM_I, fmt="+0.0%;(0.0%)")

    # =========================================================================
    # TAB 7: WACC (Gross-Capitalization E + D + P Build)
    # =========================================================================
    add_banner(
        ws_wacc,
        "CHEMED CORPORATION (NYSE: CHE) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27",
        5,
    )
    add_col_hdrs(ws_wacc, 4, ["WACC Component", "Units", "Value", "Formula / Basis", "Source / Notes"])

    add_section_hdr(ws_wacc, 5, "1. COST OF EQUITY (CAPM — BLUME-ADJUSTED BETA)", 5)
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 6, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 6, 3, 0.04936, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="Source: Yahoo Finance ^TNX 10-Year US Treasury Yield close on 2026-11-27 (4.936%).")
    set_cell(ws_wacc, 6, 4, "Spot 10Y Treasury", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 6, 5, "^TNX Close 2026-11-27 = 4.936%", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 7, 1, "Raw 5-Year Monthly Equity Beta (vs. S&P 500)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 7, 2, "x", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 7, 3, 0.4654, font=F_INPUT, fill=INPUT_FILL, fmt="0.000",
             comment="Source: 60-month OLS regression of CHE vs. ^GSPC total return through 2026-11-27 (yfinance).")
    set_cell(ws_wacc, 7, 4, "Cov(CHE,SPX)/Var(SPX)", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 7, 5, "5Y monthly regression (60 obs)", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 8, 1, "Blume-Adjusted Equity Beta", font=F_FORM_B, align=AL_L)
    set_cell(ws_wacc, 8, 2, "x", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 8, 3, "=(2/3)*C7+(1/3)*1", font=F_FORM_B, fmt="0.000")
    set_cell(ws_wacc, 8, 4, "(2/3)*Raw Beta + 1/3", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 8, 5, "Institutional mean-reversion adjustment", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 9, 1, "Equity Risk Premium (ERP)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 9, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 9, 3, 0.0500, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="Standard institutional U.S. Equity Risk Premium (5.00%) [ASSUMPTION].")
    set_cell(ws_wacc, 9, 4, "Damodaran / Market ERP", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 9, 5, "Institutional U.S. ERP [ASSUMPTION]", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 10, 1, "Size / Company-Specific Risk Premium", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 10, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 10, 3, 0.0000, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="None applied; $7.5B liquid NYSE mid-cap with fortress cash generation [ASSUMPTION].")
    set_cell(ws_wacc, 10, 4, "Mid-cap liquid NYSE", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 10, 5, "No arbitrary alpha premium", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 11, 1, "Cost of Equity (Ke)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
    set_cell(ws_wacc, 11, 2, "%", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_SUBTOT)
    set_cell(ws_wacc, 11, 3, "=C6+C8*C9+C10", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PCT2, border=B_SUBTOT)
    set_cell(ws_wacc, 11, 4, "Rf + Beta * ERP + SRP", font=F_FORM_I, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
    set_cell(ws_wacc, 11, 5, "CAPM Cost of Equity", font=F_NOTE, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)

    add_section_hdr(ws_wacc, 13, "2. COST OF DEBT & PREFERRED STOCK", 5)
    set_cell(ws_wacc, 14, 1, "Reference Rate (SOFR Proxy)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 14, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 14, 3, 0.0475, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="Estimated SOFR benchmark as of Nov 2026 [ASSUMPTION].")
    set_cell(ws_wacc, 14, 4, "Floating benchmark", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 14, 5, "April 2026 Credit Agreement base", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 15, 1, "Revolving Credit Facility Applicable Spread", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 15, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 15, 3, 0.0100, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="Source: Q3 2026 Form 10-Q Note 5 (Sixth Amended Credit Agreement priced at SOFR + 100 bps).")
    set_cell(ws_wacc, 15, 4, "Tier 1 Leverage (<1.0x)", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 15, 5, "Q3 2026 10-Q Note 5: SOFR + 100 bps", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 16, 1, "Marginal Corporate Tax Rate", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 16, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 16, 3, 0.2450, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2,
             comment="Source: FY2026 guidance (24.5%) & FY2024 actual ETR (24.4%).")
    set_cell(ws_wacc, 16, 4, "Federal + State Blended", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 16, 5, "Matches FY26E effective tax rate", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 17, 1, "Pre-Tax Cost of Debt (Kd)", font=F_FORM_B, align=AL_L)
    set_cell(ws_wacc, 17, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 17, 3, "=C14+C15", font=F_FORM_B, fmt=FMT_PCT2)
    set_cell(ws_wacc, 17, 4, "SOFR + Credit Spread", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 17, 5, "5.75% pre-tax revolver cost", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 18, 1, "After-Tax Cost of Debt", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
    set_cell(ws_wacc, 18, 2, "%", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_SUBTOT)
    set_cell(ws_wacc, 18, 3, "=C17*(1-C16)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PCT2, border=B_SUBTOT)
    set_cell(ws_wacc, 18, 4, "Pre-Tax Kd * (1 - Tax)", font=F_FORM_I, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
    set_cell(ws_wacc, 18, 5, "Tax-shielded cost of debt", font=F_NOTE, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)

    set_cell(ws_wacc, 19, 1, "Cost of Preferred Stock (Kp)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 19, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 19, 3, 0.0000, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="No preferred stock outstanding ($0M).")
    set_cell(ws_wacc, 19, 4, "N/A ($0 Preferred)", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 19, 5, "Zero preferred stock on BS", font=F_NOTE, align=AL_L)

    add_section_hdr(ws_wacc, 21, "3. GROSS-CAPITALIZATION STRUCTURE & WACC OUTPUT", 5)
    set_cell(ws_wacc, 22, 1, "Market Value of Equity (E — Diluted Market Cap)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 22, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 22, 3, "=DCF!C12", font=F_LINK, fmt=FMT_USD)
    set_cell(ws_wacc, 22, 4, "Spot Price * TSM Shares", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 22, 5, "Linked live from DCF sheet", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 23, 1, "Total Gross Financial Debt (D — ex-Operating Leases)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 23, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 23, 3, "=DCF!C13", font=F_LINK, fmt=FMT_USD)
    set_cell(ws_wacc, 23, 4, "Q3 2026A Revolver Debt", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 23, 5, "Gross debt (never Net Debt)", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 24, 1, "Preferred Stock (P)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 24, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 24, 3, "=DCF!C14", font=F_LINK, fmt=FMT_USD)
    set_cell(ws_wacc, 24, 4, "Q3 2026A Balance Sheet", font=F_FORM_I, align=AL_L)
    set_cell(ws_wacc, 24, 5, "Zero preferred stock", font=F_NOTE, align=AL_L)

    set_cell(ws_wacc, 25, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_wacc, 25, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    set_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
    set_cell(ws_wacc, 25, 4, "E + D + P", font=F_FORM_I, align=AL_L, border=B_SUBTOT)
    set_cell(ws_wacc, 25, 5, "Strictly positive gross cap", font=F_NOTE, align=AL_L, border=B_SUBTOT)

    set_cell(ws_wacc, 26, 1, "Equity Weight (E / Total Cap)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 26, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 26, 3, "=C22/C25", font=F_FORM, fmt=FMT_PCT2)
    set_cell(ws_wacc, 27, 1, "Debt Weight (D / Total Cap)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 27, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 27, 3, "=C23/C25", font=F_FORM, fmt=FMT_PCT2)
    set_cell(ws_wacc, 28, 1, "Preferred Weight (P / Total Cap)", font=F_FORM, align=AL_L)
    set_cell(ws_wacc, 28, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_wacc, 28, 3, "=C24/C25", font=F_FORM, fmt=FMT_PCT2)
    set_cell(ws_wacc, 29, 1, "Weight Sum Check (= 100.00%)", font=F_FORM_I, align=AL_L, border=B_SUBTOT)
    set_cell(ws_wacc, 29, 2, "%", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    set_cell(ws_wacc, 29, 3, "=SUM(C26:C28)", font=F_FORM_B, fmt=FMT_PCT2, border=B_SUBTOT)

    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "%", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C26*C11+C27*C18+C28*C19", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PCT2, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "We*Ke + Wd*Kd(1-T) + Wp*Kp", font=F_FORM_I, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Primary DCF Discount Rate", font=F_NOTE, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "C30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    # =========================================================================
    # TAB 8: DCF (EOY Discounting, SBC Strictly Expensed, Live SUMPRODUCT 5x5)
    # =========================================================================
    add_banner(
        ws_dcf,
        "CHEMED CORPORATION (NYSE: CHE) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live-Linked to 3-Statement Model & Scenarios!Case | EOY Discounting | SBC Strictly Expensed",
        8,
    )

    # Active Scenario Display (Single Case Selector linked from Scenarios!C4)
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case):", font=F_HDR, align=AL_L)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_INT, align=AL_C, border=B_BOX)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_BOX)

    add_section_hdr(ws_dcf, 6, "1. MARKET ANCHORS, DILUTED SHARES (TSM) & ENTERPRISE VALUE BRIDGE", 8)
    add_col_hdrs(ws_dcf, 7, ["Valuation Anchor / Bridge Input", "Units", "Value", "Source / Methodology", "", "", "", ""])

    set_cell(ws_dcf, 8, 1, "Current Share Price (Market Close 2026-11-27)", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 8, 2, "$/sh", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 8, 3, 563.86, font=F_INPUT_B, fill=INPUT_FILL, fmt=FMT_PRICE,
             comment="Source: NYSE / Yahoo Finance official closing price on 2026-11-27 ($563.86).")
    set_cell(ws_dcf, 8, 4, "NYSE Close 2026-11-27 (yfinance)", font=F_NOTE, align=AL_L)

    set_cell(ws_dcf, 9, 1, "Basic Shares Outstanding (2026-09-30)", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 9, 2, "M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 9, 3, 13.015, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_SHARES,
             comment="Source: Q3 2026 Form 10-Q Cover Page (13,014,915 shares outstanding as of September 30, 2026).")
    set_cell(ws_dcf, 9, 4, "Q3 2026 10-Q Cover (13,014,915)", font=F_NOTE, align=AL_L)

    set_cell(ws_dcf, 10, 1, "Unvested PSUs / Stock Awards ($0 Strike) + ITM Options (TSM)", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 10, 2, "M", font=F_FORM_I, align=AL_C)
    # 0.039M PSUs (Q3 2026 10-Q Note 4) + 1.357M options @ $493.96 avg strike (FY25 10-K Note 4) via live TSM!
    set_cell(ws_dcf, 10, 3, "=0.039+IF(C8>493.96,1.356511-(1.356511*493.96/C8),0)", font=F_FORM, fmt=FMT_SHARES,
             comment="TSM Dilution: 0.039M unvested PSUs (Q326 10-Q Note 4) + 1.357M options @ $493.96 WAEP (FY25 10-K Note 4).")
    set_cell(ws_dcf, 10, 4, "0.039M PSUs + 1.357M opts @ $493.96 TSM", font=F_NOTE, align=AL_L)

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares (Treasury Stock Method)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
    set_cell(ws_dcf, 11, 2, "M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_SUBTOT)
    set_cell(ws_dcf, 11, 3, "=C9+C10", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_SHARES, border=B_SUBTOT)
    set_cell(ws_dcf, 11, 4, "Spot TSM Fully Diluted Shares", font=F_NOTE, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)

    set_cell(ws_dcf, 12, 1, "Market Capitalization (Diluted)", font=F_FORM_B, align=AL_L)
    set_cell(ws_dcf, 12, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 12, 3, "=C8*C11", font=F_FORM_B, fmt=FMT_USD)

    set_cell(ws_dcf, 13, 1, "Plus: Total Gross Financial Debt (Q3 2026A, ex-Operating Leases)", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 13, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!H43", font=F_LINK, fmt=FMT_USD)

    set_cell(ws_dcf, 14, 1, "Plus: Preferred Stock", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 14, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 14, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD, comment="Zero preferred stock on Q3 2026 Balance Sheet.")

    set_cell(ws_dcf, 15, 1, "Plus: Non-Controlling Interest (NCI)", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 15, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 15, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD, comment="Zero non-controlling interest on Q3 2026 Balance Sheet.")

    set_cell(ws_dcf, 16, 1, "Less: Cash & Cash Equivalents (Q3 2026A)", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 16, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!H6", font=F_LINK, fmt=FMT_USD)

    set_cell(ws_dcf, 17, 1, "Less: Equity Method Investments", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 17, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 17, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD, comment="Deferred comp trust assets offset by deferred comp liabilities (excluded).")

    set_cell(ws_dcf, 18, 1, "Current Net Debt / (Net Cash)", font=F_FORM_B, align=AL_L)
    set_cell(ws_dcf, 18, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 18, 3, "=C13+C14+C15-C16-C17", font=F_FORM_B, fmt=FMT_USD)

    set_cell(ws_dcf, 19, 1, "Current Enterprise Value (EV)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_dcf, 19, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    set_cell(ws_dcf, 19, 3, "=C12+C18", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    # Terminal Parameters (Driven by Case Selector!)
    add_section_hdr(ws_dcf, 21, "2. DISCOUNT RATE & TERMINAL VALUE ASSUMPTIONS (CASE-DRIVEN)", 8)
    set_cell(ws_dcf, 22, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L)
    set_cell(ws_dcf, 22, 2, "%", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C)
    set_cell(ws_dcf, 22, 3, "=WACC!C30", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_PCT2)
    set_cell(ws_dcf, 22, 4, "Linked live from WACC!C30 (Gross-Cap WACC)", font=F_NOTE, align=AL_L)

    # Bear / Base / Bull Terminal Growth (g) & Exit Multiples
    set_cell(ws_dcf, 23, 1, "Terminal Perpetuity Growth Rate (g) — Bear / Base / Bull", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 23, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 23, 3, "=CHOOSE(INT($B$4),D23,E23,F23)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PCT2)
    set_cell(ws_dcf, 23, 4, 0.0225, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="Bear Case terminal growth g = 2.25% [ASSUMPTION].")
    set_cell(ws_dcf, 23, 5, 0.0300, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="Base Case terminal growth g = 3.00% (aging demographic tailwind, <= Rf 4.94%) [ASSUMPTION].")
    set_cell(ws_dcf, 23, 6, 0.0325, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT2, comment="Bull Case terminal growth g = 3.25% [ASSUMPTION].")
    set_cell(ws_dcf, 23, 7, "Bear | Base | Bull", font=F_NOTE, align=AL_L)

    set_cell(ws_dcf, 24, 1, "Terminal Exit EV/EBITDA Multiple — Bear / Base / Bull", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, 24, 2, "x", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, 24, 3, "=CHOOSE(INT($B$4),D24,E24,F24)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_MULT)
    set_cell(ws_dcf, 24, 4, 13.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="Bear exit multiple 13.0x GAAP EBITDA (25th pct peer range) [ASSUMPTION].")
    set_cell(ws_dcf, 24, 5, 15.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="Base exit multiple 15.5x GAAP EBITDA (discount to 16.6x current 10-peer median) [ASSUMPTION].")
    set_cell(ws_dcf, 24, 6, 17.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="Bull exit multiple 17.5x GAAP EBITDA (75th pct peer range) [ASSUMPTION].")
    set_cell(ws_dcf, 24, 7, "Bear | Base | Bull", font=F_NOTE, align=AL_L)

    add_defined_name(wb, "TerminalGrowth", "DCF", "C23")
    add_defined_name(wb, "TerminalGrowth_Bear", "DCF", "D23")
    add_defined_name(wb, "TerminalGrowth_Base", "DCF", "E23")
    add_defined_name(ws_dcf.parent, "TerminalGrowth_Bull", "DCF", "F23")

    # Section 3: 5-Year Unlevered Free Cash Flow Schedule (EOY Discounting!)
    add_section_hdr(ws_dcf, 26, "3. 5-YEAR UNLEVERED FREE CASH FLOW PROJECTION (EOY DISCOUNTING; SBC STRICTLY EXPENSED)", 8)
    add_col_hdrs(ws_dcf, 27, ["Unlevered FCF Line Item", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Notes"])

    R_D_REV, R_D_EBIT, R_D_TAX, R_D_NOPAT = 28, 29, 30, 31
    R_D_DA, R_D_CAPEX, R_D_DNWC, R_D_UFCF = 32, 33, 34, 35
    R_D_EBITDA = 36
    R_D_PER, R_D_DF, R_D_PV = 37, 38, 39

    dcf_rows_meta = [
        (R_D_REV, "Consolidated Revenue", "$M", F_LINK),
        (R_D_EBIT, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", "$M", F_LINK_B),
        (R_D_TAX, "Less: Cash Taxes on EBIT (EBIT * Effective Tax Rate)", "$M", F_FORM),
        (R_D_NOPAT, "Net Operating Profit After Tax (NOPAT)", "$M", F_FORM_B),
        (R_D_DA, "Plus: Depreciation & Amortization (D&A)", "$M", F_LINK),
        (R_D_CAPEX, "Less: Capital Expenditures (CapEx)", "$M", F_LINK),
        (R_D_DNWC, "Less: Increase / Plus: Decrease in Operating NWC", "$M", F_LINK),
        (R_D_UFCF, "Unlevered Free Cash Flow (UFCF — Zero SBC Add-Back)", "$M", F_FORM_B),
        (R_D_EBITDA, "Memo: GAAP EBITDA (SBC Strictly Expensed)", "$M", F_LINK),
        (R_D_PER, "Discount Period (End-of-Year Convention)", "Years", F_INPUT),
        (R_D_DF, "Discount Factor = 1 / (1 + WACC)^t", "Factor", F_FORM),
        (R_D_PV, "Present Value of Explicit UFCF", "$M", F_FORM_B),
    ]
    for r_i, lbl, u, fnt in dcf_rows_meta:
        is_hl = r_i in (R_D_UFCF, R_D_PV)
        set_cell(ws_dcf, r_i, 1, lbl, font=fnt, fill=TOTAL_FILL if is_hl else None, align=AL_L,
                 border=B_TOTAL if is_hl else (B_SUBTOT if r_i == R_D_NOPAT else None))
        set_cell(ws_dcf, r_i, 2, u, font=F_FORM_I, fill=TOTAL_FILL if is_hl else None, align=AL_C,
                 border=B_TOTAL if is_hl else (B_SUBTOT if r_i == R_D_NOPAT else None))

    for idx_y in range(5):
        d_col = 3 + idx_y  # Cols C..G on DCF tab
        d_cl = get_column_letter(d_col)
        m_cl = get_column_letter(PROJ_COLS[idx_y])  # Cols I..M on IS/CF/BS
        set_cell(ws_dcf, R_D_REV, d_col, f"='Income Statement'!{m_cl}{R_IS_REV}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_dcf, R_D_EBIT, d_col, f"='Income Statement'!{m_cl}{R_IS_EBIT}", font=F_LINK_B, fmt=FMT_USD)
        set_cell(ws_dcf, R_D_TAX, d_col, f"=-MAX(0,{d_cl}{R_D_EBIT})*'Income Statement'!{m_cl}{R_IS_ETR}", font=F_FORM, fmt=FMT_USD)
        set_cell(ws_dcf, R_D_NOPAT, d_col, f"={d_cl}{R_D_EBIT}+{d_cl}{R_D_TAX}", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
        set_cell(ws_dcf, R_D_DA, d_col, f"='Income Statement'!{m_cl}{R_IS_DA_TOT}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_dcf, R_D_CAPEX, d_col, f"='Cash Flow Statement'!{m_cl}{R_CF_CAPEX}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_dcf, R_D_DNWC, d_col, f"='Cash Flow Statement'!{m_cl}{R_CF_D_NWC_TOT}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_dcf, R_D_UFCF, d_col, f"={d_cl}{R_D_NOPAT}+{d_cl}{R_D_DA}+{d_cl}{R_D_CAPEX}+{d_cl}{R_D_DNWC}",
                 font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_dcf, R_D_EBITDA, d_col, f"='Income Statement'!{m_cl}{R_IS_EBITDA}", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_dcf, R_D_PER, d_col, float(idx_y + 1), font=F_INPUT, fill=INPUT_FILL, fmt="0.0",
                 comment="End-of-year (EOY) discounting period t = 1..5.")
        set_cell(ws_dcf, R_D_DF, d_col, f"=1/(1+$C$22)^{d_cl}{R_D_PER}", font=F_FORM, fmt="0.0000")
        set_cell(ws_dcf, R_D_PV, d_col, f"={d_cl}{R_D_UFCF}*{d_cl}{R_D_DF}", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    set_cell(ws_dcf, R_D_UFCF, 8, "=SUM(C35:G35)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
    set_cell(ws_dcf, R_D_PV, 8, "=SUM(C39:G39)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    # Section 4: Terminal Value & Implied Share Price (Perpetuity Growth + Exit Multiple)
    add_section_hdr(ws_dcf, 41, "4. TERMINAL VALUE, ENTERPRISE-TO-EQUITY BRIDGE & IMPLIED SHARE PRICE", 8)
    add_col_hdrs(ws_dcf, 42, ["DCF Valuation Output", "Units", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Formula / Notes", "", "", ""])

    R_TV_UNDISC, R_TV_PV, R_PV_UFCF_SUM, R_EV_IMP = 43, 44, 45, 46
    R_TV_PCT, R_EQ_IMP, R_PX_IMP, R_UPSIDE = 47, 48, 49, 50
    R_IMP_EXIT_M = 51

    set_cell(ws_dcf, R_TV_UNDISC, 1, "Undiscounted Terminal Value (FY2030E)", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, R_TV_UNDISC, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, R_TV_UNDISC, 3, "=G35*(1+C23)/(C22-C23)", font=F_FORM, fmt=FMT_USD)
    set_cell(ws_dcf, R_TV_UNDISC, 4, "=G36*C24", font=F_FORM, fmt=FMT_USD)
    set_cell(ws_dcf, R_TV_UNDISC, 5, "PGR: UFCF_5*(1+g)/(WACC-g) | Exit: EBITDA_5*Mult", font=F_NOTE, align=AL_L)

    set_cell(ws_dcf, R_TV_PV, 1, "Present Value of Terminal Value (EOY Discounted at t = 5.0)", font=F_FORM_B, align=AL_L)
    set_cell(ws_dcf, R_TV_PV, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, R_TV_PV, 3, "=C43/(1+$C$22)^$G$37", font=F_FORM_B, fmt=FMT_USD)
    set_cell(ws_dcf, R_TV_PV, 4, "=D43/(1+$C$22)^$G$37", font=F_FORM_B, fmt=FMT_USD)
    set_cell(ws_dcf, R_TV_PV, 5, "Strict EOY discounting: TV / (1 + WACC)^5", font=F_NOTE, align=AL_L)

    set_cell(ws_dcf, R_PV_UFCF_SUM, 1, "Present Value of 5-Year Explicit UFCFs", font=F_FORM, align=AL_L)
    set_cell(ws_dcf, R_PV_UFCF_SUM, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, R_PV_UFCF_SUM, 3, "=H39", font=F_FORM, fmt=FMT_USD)
    set_cell(ws_dcf, R_PV_UFCF_SUM, 4, "=H39", font=F_FORM, fmt=FMT_USD)

    set_cell(ws_dcf, R_EV_IMP, 1, "Implied Enterprise Value (EV)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_SUBTOT)
    set_cell(ws_dcf, R_EV_IMP, 2, "$M", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_SUBTOT)
    set_cell(ws_dcf, R_EV_IMP, 3, "=C44+C45", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_SUBTOT)
    set_cell(ws_dcf, R_EV_IMP, 4, "=D44+D45", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_SUBTOT)

    set_cell(ws_dcf, R_TV_PCT, 1, "  Terminal Value % of Implied EV (Diagnostic Disclosure)", font=F_FORM_I, align=AL_L)
    set_cell(ws_dcf, R_TV_PCT, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, R_TV_PCT, 3, "=C44/C46", font=F_FORM_I, fmt=FMT_PCT)
    set_cell(ws_dcf, R_TV_PCT, 4, "=D44/D46", font=F_FORM_I, fmt=FMT_PCT)
    set_cell(ws_dcf, R_TV_PCT, 5, "Mature compounder with 8.04% WACC & 5Y horizon; disclosed & cross-checked", font=F_NOTE, align=AL_L)

    set_cell(ws_dcf, R_EQ_IMP, 1, "Implied Equity Value (EV - Gross Debt - Pref - NCI + Cash + Inv)", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_dcf, R_EQ_IMP, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    set_cell(ws_dcf, R_EQ_IMP, 3, "=C46-$C$13-$C$14-$C$15+$C$16+$C$17", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
    set_cell(ws_dcf, R_EQ_IMP, 4, "=D46-$C$13-$C$14-$C$15+$C$16+$C$17", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)

    set_cell(ws_dcf, R_PX_IMP, 1, "Implied Share Price ($/share)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_dcf, R_PX_IMP, 2, "$/sh", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    set_cell(ws_dcf, R_PX_IMP, 3, "=C48/$C$11", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_dcf, R_PX_IMP, 4, "=D48/$C$11", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)

    set_cell(ws_dcf, R_UPSIDE, 1, "Implied Return vs. Current Price ($563.86)", font=F_FORM_B, align=AL_L)
    set_cell(ws_dcf, R_UPSIDE, 2, "%", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, R_UPSIDE, 3, "=C49/$C$8-1", font=F_FORM_B, fmt="+0.0%;(0.0%)")
    set_cell(ws_dcf, R_UPSIDE, 4, "=D49/$C$8-1", font=F_FORM_B, fmt="+0.0%;(0.0%)")

    set_cell(ws_dcf, R_IMP_EXIT_M, 1, "Implied Terminal EV / FY2030E GAAP EBITDA (Cross-Check)", font=F_FORM_I, align=AL_L)
    set_cell(ws_dcf, R_IMP_EXIT_M, 2, "x", font=F_FORM_I, align=AL_C)
    set_cell(ws_dcf, R_IMP_EXIT_M, 3, "=C43/G36", font=F_FORM_I, fmt=FMT_MULT)
    set_cell(ws_dcf, R_IMP_EXIT_M, 4, "=C24", font=F_FORM_I, fmt=FMT_MULT)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "C44")
    add_defined_name(wb, "EnterpriseValue", "DCF", "C46")

    # Section 5: TWO Live 5x5 Sensitivity Tables (SUMPRODUCT — ZERO What-If Data Tables!)
    add_section_hdr(ws_dcf, 53, "5A. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH (g)", 8)
    # Table 5A: Rows 55..60, Cols B..G (Header row 55: Col C..G = g offsets -1.0%,-0.5%,0,+0.5%,+1.0%; Col B rows 56..60 = WACC offsets)
    set_cell(ws_dcf, 55, 2, "WACC \\ g", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_BOX)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, gs in enumerate(g_steps):
        col_i = 3 + j
        expr = "=$C$23" if gs == 0 else f"=$C$23+({gs:.4f})"
        set_cell(ws_dcf, 55, col_i, expr, font=F_HDR, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, fmt=FMT_PCT2, align=AL_C, border=B_BOX)

    for i, ws_step in enumerate(w_steps):
        row_i = 56 + i
        expr_w = "=$C$22" if ws_step == 0 else f"=$C$22+({ws_step:.4f})"
        set_cell(ws_dcf, row_i, 2, expr_w, font=F_HDR, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, fmt=FMT_PCT2, align=AL_C, border=B_BOX)
        for j in range(5):
            col_i = 3 + j
            cl = get_column_letter(col_i)
            is_center = (i == 2 and j == 2)
            # Horizon-independent SUMPRODUCT EOY DCF formula!
            formula = (
                f'=IF($B{row_i}<={cl}$55,"NM",'
                f'(SUMPRODUCT($C$35:$G$35/((1+$B{row_i})^$C$37:$G$37))'
                f'+($G$35*(1+{cl}$55)/($B{row_i}-{cl}$55))/((1+$B{row_i})^$G$37)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            set_cell(ws_dcf, row_i, col_i, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, fmt=FMT_PRICE, align=AL_R, border=B_BOX)

    # Table 5B: WACC vs. Exit Multiple (5x5 live SUMPRODUCT!)
    add_section_hdr(ws_dcf, 62, "5B. SENSITIVITY ANALYSIS: IMPLIED SHARE PRICE ($) — WACC vs. EXIT EV/EBITDA MULTIPLE", 8)
    set_cell(ws_dcf, 64, 2, "WACC \\ Exit", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_BOX)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col_i = 3 + j
        expr = "=$C$24" if ms == 0 else f"=$C$24+({ms:.1f})"
        set_cell(ws_dcf, 64, col_i, expr, font=F_HDR, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, fmt=FMT_MULT, align=AL_C, border=B_BOX)

    for i, ws_step in enumerate(w_steps):
        row_i = 65 + i
        expr_w = "=$C$22" if ws_step == 0 else f"=$C$22+({ws_step:.4f})"
        set_cell(ws_dcf, row_i, 2, expr_w, font=F_HDR, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, fmt=FMT_PCT2, align=AL_C, border=B_BOX)
        for j in range(5):
            col_i = 3 + j
            cl = get_column_letter(col_i)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$35:$G$35/((1+$B{row_i})^$C$37:$G$37))'
                f'+($G$36*{cl}$64)/((1+$B{row_i})^$G$37)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            set_cell(ws_dcf, row_i, col_i, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, fmt=FMT_PRICE, align=AL_R, border=B_BOX)

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES (10 Live-Verified Peers + Quartiles)
    # =========================================================================
    add_banner(
        ws_comps,
        "CHEMED CORPORATION (NYSE: CHE) — COMPARABLE COMPANY ANALYSIS (HOSPICE/POST-ACUTE & HOME SERVICES)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 Close (yfinance) | USD Millions ($M) | Financial Debt Excludes Operating Leases",
        14,
    )
    comp_hdrs = [
        "Company", "Ticker", "Peer Group", "Price ($)", "Market Cap", "Total Debt", "Cash & STI",
        "Enterprise Value", "LTM Revenue", "Rev Growth", "Gross Margin", "LTM EBITDA", "EBITDA Margin",
        "EV / LTM EBITDA"
    ]
    # Actually let's include EV/Rev, EV/EBITDA, and Fwd P/E cleanly (16 cols)!
    comp_hdrs = [
        "Company", "Ticker", "Sub-Sector", "Price ($)", "Mkt Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "NCI / Pref ($M)", "EV ($M)", "LTM Rev ($M)", "Rev Growth", "LTM EBITDA ($M)", "EBITDA Margin",
        "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E"
    ]
    ws_comps.unmerge_cells("A1:N1"); ws_comps.unmerge_cells("A2:N2")
    add_banner(
        ws_comps,
        "CHEMED CORPORATION (NYSE: CHE) — COMPARABLE COMPANY ANALYSIS (10 PUBLIC PEERS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Close: 2026-11-27 | USD Millions ($M) | AMED Excluded (Acquired by UNH/Optum 2025)",
        16,
    )
    add_col_hdrs(ws_comps, 4, comp_hdrs)

    # Rows 5..9: Hospice / Post-Acute Peers (5); Rows 10..14: Home Services Peers (5)
    for idx_p, p in enumerate(peer_data):
        row_i = 5 + idx_p
        set_cell(ws_comps, row_i, 1, p["name"], font=F_FORM_B, align=AL_L)
        set_cell(ws_comps, row_i, 2, p["ticker"], font=F_FORM_B, align=AL_C)
        set_cell(ws_comps, row_i, 3, p["group"], font=F_FORM_I, align=AL_C)
        set_cell(ws_comps, row_i, 4, p["price"], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PRICE,
                 comment=f"Source: Yahoo Finance closing price on {p['price_date']}.")
        set_cell(ws_comps, row_i, 5, p["mcap_m"], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD0,
                 comment="Source: yfinance sharesOutstanding * 2026-11-27 close.")
        set_cell(ws_comps, row_i, 6, p["total_debt_m"], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD0,
                 comment="Source: Latest quarterly BS financial debt (excluding ASC 842 operating leases for apples-to-apples EV).")
        set_cell(ws_comps, row_i, 7, p["cash_m"], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD0)
        set_cell(ws_comps, row_i, 8, round(p["nci_m"] + p["pref_m"], 1), font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD0)
        set_cell(ws_comps, row_i, 9, f"=E{row_i}+F{row_i}+H{row_i}-G{row_i}", font=F_FORM_B, fmt=FMT_USD0)
        set_cell(ws_comps, row_i, 10, p["ltm_rev_m"], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD0)
        set_cell(ws_comps, row_i, 11, p["rev_growth"], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT)
        set_cell(ws_comps, row_i, 12, p["ltm_ebitda_m"], font=F_INPUT, fill=INPUT_FILL, fmt=FMT_USD0)
        set_cell(ws_comps, row_i, 13, f"=IFERROR(L{row_i}/J{row_i},0)", font=F_FORM, fmt=FMT_PCT)
        set_cell(ws_comps, row_i, 14, f'=IF(J{row_i}<=0,"NM",IFERROR(I{row_i}/J{row_i},"NM"))', font=F_FORM, fmt=FMT_MULT)
        set_cell(ws_comps, row_i, 15, f'=IF(L{row_i}<=0,"NM",IFERROR(I{row_i}/L{row_i},"NM"))', font=F_FORM_B, fmt=FMT_MULT)
        fwd_pe_v = round(p["price"] / p["forward_eps"], 1) if p.get("forward_eps") and p["forward_eps"] > 0 else "NM"
        set_cell(ws_comps, row_i, 16, fwd_pe_v, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT if fwd_pe_v != "NM" else "@",
                 comment="Source: yfinance 2026-11-27 close / consensus forward EPS.")

    # Blank row 15, then mandatory All-10 Statistics Block (Rows 16..20)
    stats_defs = [
        (16, "Maximum (All 10 Peers)", "MAX", None),
        (17, "75th Percentile (All 10 Peers)", "QUARTILE", 3),
        (18, "Median (All 10 Peers)", "MEDIAN", None),
        (19, "25th Percentile (All 10 Peers)", "QUARTILE", 1),
        (20, "Minimum (All 10 Peers)", "MIN", None),
    ]
    for row_i, lbl, fn, qarg in stats_defs:
        is_med = (fn == "MEDIAN")
        fl = TOTAL_FILL if is_med else INPUT_FILL
        fnt = F_FORM_B if is_med else F_FORM
        set_cell(ws_comps, row_i, 1, lbl, font=fnt, fill=fl, align=AL_L, border=B_SUBTOT if is_med else None)
        for col_i in range(2, 17):
            cl = get_column_letter(col_i)
            if col_i in (11, 13, 14, 15, 16):
                expr = f"={fn}({cl}5:{cl}14)" if qarg is None else f"={fn}({cl}5:{cl}14,{qarg})"
                nfmt = FMT_PCT if col_i in (11, 13) else FMT_MULT
                set_cell(ws_comps, row_i, col_i, expr, font=fnt, fill=fl, fmt=nfmt, border=B_SUBTOT if is_med else None)
            else:
                set_cell(ws_comps, row_i, col_i, "—", font=F_FORM_I, fill=fl, align=AL_C, border=B_SUBTOT if is_med else None)

    # Sub-Sector Medians (Rows 22..23 — fed into SOTP Valuation!)
    add_section_hdr(ws_comps, 21, "SUB-SECTOR PEER MEDIANS (SOTP BENCHMARKS) & CHEMED TARGET COMPARISON", 16)
    for row_i, lbl, r1, r2 in [
        (22, "Hospice / Post-Acute Care Median (5 Peers: ADUS, ENSG, PNTG, EHC, BTSG)", 5, 9),
        (23, "Home Services / Route-Based Median (5 Peers: ROL, FTDR, FIX, WSO, POOL)", 10, 14),
    ]:
        set_cell(ws_comps, row_i, 1, lbl, font=F_FORM_B, fill=SUBHDR_FILL, align=AL_L)
        for col_i in range(2, 17):
            cl = get_column_letter(col_i)
            if col_i in (11, 13, 14, 15, 16):
                nfmt = FMT_PCT if col_i in (11, 13) else FMT_MULT
                set_cell(ws_comps, row_i, col_i, f"=MEDIAN({cl}{r1}:{cl}{r2})", font=F_FORM_B, fill=SUBHDR_FILL, fmt=nfmt)
            else:
                set_cell(ws_comps, row_i, col_i, "—", font=F_FORM_I, fill=SUBHDR_FILL, align=AL_C)

    # Row 24: Chemed Target Row (Live Links!)
    set_cell(ws_comps, 24, 1, "Chemed Corporation (Target — GAAP Basis, SBC Expensed)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_comps, 24, 2, "CHE", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    set_cell(ws_comps, 24, 3, "Hospice + Home Svcs", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    set_cell(ws_comps, 24, 4, "=DCF!C8", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_comps, 24, 5, "=DCF!C12", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD0, border=B_TOTAL)
    set_cell(ws_comps, 24, 6, "=DCF!C13", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD0, border=B_TOTAL)
    set_cell(ws_comps, 24, 7, "=DCF!C16", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD0, border=B_TOTAL)
    set_cell(ws_comps, 24, 8, "=DCF!C14+DCF!C15", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD0, border=B_TOTAL)
    set_cell(ws_comps, 24, 9, "=DCF!C19", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD0, border=B_TOTAL)
    set_cell(ws_comps, 24, 10, "='Income Statement'!H5", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD0, border=B_TOTAL)
    set_cell(ws_comps, 24, 11, "='Income Statement'!H6", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comps, 24, 12, "='Income Statement'!H30", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_USD0, border=B_TOTAL)
    set_cell(ws_comps, 24, 13, "=L24/J24", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comps, 24, 14, "=I24/J24", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comps, 24, 15, "=I24/L24", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comps, 24, 16, "=DCF!C8/'Income Statement'!J36", font=F_LINK_B, fill=TOTAL_FILL, fmt=FMT_MULT, border=B_TOTAL)

    # Trading Comps Implied Valuation Block (Rows 26..33 — applies 25th / Base NTM-adjusted / 75th multiples to FY2027E GAAP EBITDA!)
    add_section_hdr(ws_comps, 26, "TRADING COMPARABLES IMPLIED VALUATION (FY2027E / NTM GAAP EBITDA BASIS)", 16)
    add_col_hdrs(ws_comps, 27, ["Implied Valuation Metric", "Units", "Low (25th Pct / Discount)", "Base (NTM Peer-Anchored)", "High (75th Pct / Premium)", "Methodology / Notes"] + [""]*10)

    set_cell(ws_comps, 28, 1, "Chemed NTM / FY2027E GAAP EBITDA (SBC Expensed)", font=F_FORM, align=AL_L)
    set_cell(ws_comps, 28, 2, "$M", font=F_FORM_I, align=AL_C)
    for col_i in (3, 4, 5):
        set_cell(ws_comps, 28, col_i, "='Income Statement'!J30", font=F_LINK, fmt=FMT_USD)
    set_cell(ws_comps, 28, 6, "Live link to FY2027E GAAP EBITDA (Case-driven)", font=F_NOTE, align=AL_L)

    set_cell(ws_comps, 29, 1, "Applied NTM EV / EBITDA Multiple", font=F_FORM, align=AL_L)
    set_cell(ws_comps, 29, 2, "x", font=F_FORM_I, align=AL_C)
    # Low = 25th pct LTM * 0.96 (~12.8x), Base = Median LTM * 0.93 (~15.5x NTM equiv), High = 75th pct LTM * 0.97 (~17.0x)
    set_cell(ws_comps, 29, 3, "=ROUND(O19*0.97,1)", font=F_FORM, fmt=FMT_MULT)
    set_cell(ws_comps, 29, 4, "=ROUND(O18*0.93,1)", font=F_FORM_B, fmt=FMT_MULT)
    set_cell(ws_comps, 29, 5, "=ROUND(O17*0.97,1)", font=F_FORM, fmt=FMT_MULT)
    set_cell(ws_comps, 29, 6, "LTM-to-NTM step-down (~0.93x-0.97x) applied to 10-peer quartiles/median", font=F_NOTE, align=AL_L)

    set_cell(ws_comps, 30, 1, "Implied Enterprise Value (EV)", font=F_FORM_B, align=AL_L)
    set_cell(ws_comps, 30, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_comps, 31, 1, "Less: Current Net Debt (Q3 2026A)", font=F_FORM, align=AL_L)
    set_cell(ws_comps, 31, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_comps, 32, 1, "Implied Equity Value", font=F_FORM_B, align=AL_L)
    set_cell(ws_comps, 32, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_comps, 33, 1, "Implied Share Price — Trading Comps ($/sh)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_comps, 33, 2, "$/sh", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)

    for col_i in (3, 4, 5):
        cl = get_column_letter(col_i)
        set_cell(ws_comps, 30, col_i, f"={cl}28*{cl}29", font=F_FORM_B, fmt=FMT_USD)
        set_cell(ws_comps, 31, col_i, "=-DCF!$C$18", font=F_LINK, fmt=FMT_USD)
        set_cell(ws_comps, 32, col_i, f"={cl}30+{cl}31", font=F_FORM_B, fmt=FMT_USD)
        set_cell(ws_comps, 33, col_i, f"={cl}32/DCF!$C$11", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)

    # =========================================================================
    # TAB 10: SOTP VALUATION (VITAS + Roto-Rooter - Corporate Overhead - Net Debt)
    # =========================================================================
    add_banner(
        ws_sotp,
        "CHEMED CORPORATION (NYSE: CHE) — SUM-OF-THE-PARTS (SOTP) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | FY2027E Segment GAAP EBITDA (SBC Expensed in Corporate Overhead) | Anchored to Sub-Sector Peer Medians",
        8,
    )
    add_col_hdrs(ws_sotp, 4, ["Segment / Component", "FY2027E Rev ($M)", "EBITDA Margin", "FY2027E EBITDA ($M)", "Low Mult", "Base Mult", "High Mult", "Base Implied EV ($M)"])

    # Row 5: VITAS Healthcare (FY27E Rev linked from Revenue Model J14; Segment EBITDA margin ~18.6% Base = EBIT ~17.3% + D&A 1.3%)
    set_cell(ws_sotp, 5, 1, "VITAS Healthcare (U.S. Hospice #1)", font=F_FORM_B, align=AL_L)
    set_cell(ws_sotp, 5, 2, "='Revenue Model'!J14", font=F_LINK, fmt=FMT_USD)
    set_cell(ws_sotp, 5, 3, '=CHOOSE(INT(Case),0.165,0.186,0.200)', font=F_FORM, fmt=FMT_PCT,
             comment="FY27E VITAS GAAP EBITDA margin: Q326 ex-cap was 20.2%; FY25 incl. $27M cap was 16.5%; Base 18.6% [ASSUMPTION].")
    set_cell(ws_sotp, 5, 4, "=B5*C5", font=F_FORM_B, fmt=FMT_USD)
    set_cell(ws_sotp, 5, 5, 14.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="Low hospice multiple (ADUS/EHC range) [ASSUMPTION].")
    set_cell(ws_sotp, 5, 6, 16.5, font=F_INPUT_B, fill=INPUT_FILL, fmt=FMT_MULT, comment="Base hospice multiple vs. 17.1x Hospice/Post-Acute peer median [ASSUMPTION].")
    set_cell(ws_sotp, 5, 7, 18.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="High hospice multiple (ENSG/PNTG/BTSG premium range) [ASSUMPTION].")
    set_cell(ws_sotp, 5, 8, "=D5*F5", font=F_FORM_B, fmt=FMT_USD)

    # Row 6: Roto-Rooter (FY27E Rev linked from Revenue Model J32; Segment EBITDA margin ~22.8% Base as RotoCo integrates)
    set_cell(ws_sotp, 6, 1, "Roto-Rooter (Plumbing, Drain & Water Restoration)", font=F_FORM_B, align=AL_L)
    set_cell(ws_sotp, 6, 2, "='Revenue Model'!J32", font=F_LINK, fmt=FMT_USD)
    set_cell(ws_sotp, 6, 3, '=CHOOSE(INT(Case),0.208,0.228,0.245)', font=F_FORM, fmt=FMT_PCT,
             comment="FY27E Roto-Rooter GAAP EBITDA margin: Q326 was 20.6% during digital/M&A ramp; recovering toward 22.8% [ASSUMPTION].")
    set_cell(ws_sotp, 6, 4, "=B6*C6", font=F_FORM_B, fmt=FMT_USD)
    set_cell(ws_sotp, 6, 5, 13.5, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="Low home-services multiple (FTDR/POOL range) [ASSUMPTION].")
    set_cell(ws_sotp, 6, 6, 15.8, font=F_INPUT_B, fill=INPUT_FILL, fmt=FMT_MULT, comment="Base home-services multiple vs. 16.4x Home Services peer median [ASSUMPTION].")
    set_cell(ws_sotp, 6, 7, 17.8, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT, comment="High home-services multiple (WSO/ROL range) [ASSUMPTION].")
    set_cell(ws_sotp, 6, 8, "=D6*F6", font=F_FORM_B, fmt=FMT_USD)

    # Row 7: Corporate Overhead (incl. ALL Stock-Based Compensation! Reconciled so VITAS + RR + Corp = Consolidated FY27E GAAP EBITDA!)
    set_cell(ws_sotp, 7, 1, "Less: Corporate Overhead (incl. 100% of GAAP SBC)", font=F_FORM, align=AL_L)
    set_cell(ws_sotp, 7, 2, 0.0, font=F_FORM_I, fmt=FMT_USD)
    set_cell(ws_sotp, 7, 3, "=IFERROR(D7/'Income Statement'!J5,0)", font=F_FORM_I, fmt=FMT_PCT)
    set_cell(ws_sotp, 7, 4, "='Income Statement'!J30-D5-D6", font=F_LINK_B, fmt=FMT_USD,
             comment="Exact plug to Consolidated FY2027E GAAP EBITDA (~-$70M incl. ~$44M SBC + ~$26M corporate G&A).")
    set_cell(ws_sotp, 7, 5, 14.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT)
    set_cell(ws_sotp, 7, 6, 15.0, font=F_INPUT_B, fill=INPUT_FILL, fmt=FMT_MULT, comment="Corporate overhead capitalized at blended EV/EBITDA multiple [ASSUMPTION].")
    set_cell(ws_sotp, 7, 7, 16.0, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_MULT)
    set_cell(ws_sotp, 7, 8, "=D7*F7", font=F_FORM_B, fmt=FMT_USD)

    # Row 8: Total Consolidated SOTP Reconciliation
    set_cell(ws_sotp, 8, 1, "Total Implied Enterprise Value (SOTP)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_sotp, 8, 2, "=SUM(B5:B7)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
    set_cell(ws_sotp, 8, 3, "=D8/B8", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_sotp, 8, 4, "=SUM(D5:D7)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)
    set_cell(ws_sotp, 8, 5, "=(D5*E5+D6*E6+D7*E7)/D8", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_sotp, 8, 6, "=H8/D8", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_sotp, 8, 7, "=(D5*G5+D6*G6+D7*G7)/D8", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_sotp, 8, 8, "=SUM(H5:H7)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_USD, border=B_TOTAL)

    # SOTP Low / Base / High Equity Bridge (Rows 10..15)
    add_section_hdr(ws_sotp, 10, "SOTP ENTERPRISE-TO-EQUITY BRIDGE (LOW / BASE / HIGH)", 8)
    add_col_hdrs(ws_sotp, 11, ["SOTP Bridge Line", "Units", "Low Case", "Base Case", "High Case", "Notes", "", ""])
    set_cell(ws_sotp, 12, 1, "Implied SOTP Enterprise Value", font=F_FORM_B, align=AL_L)
    set_cell(ws_sotp, 12, 2, "$M", font=F_FORM_I, align=AL_C)
    set_cell(ws_sotp, 12, 3, "=D5*E5+D6*E6+D7*E7", font=F_FORM_B, fmt=FMT_USD)
    set_cell(ws_sotp, 12, 4, "=H8", font=F_FORM_B, fmt=FMT_USD)
    set_cell(ws_sotp, 12, 5, "=D5*G5+D6*G6+D7*G7", font=F_FORM_B, fmt=FMT_USD)

    set_cell(ws_sotp, 13, 1, "Less: Current Net Debt (Q3 2026A: $236.0M Debt - $48.4M Cash)", font=F_FORM, align=AL_L)
    set_cell(ws_sotp, 13, 2, "$M", font=F_FORM_I, align=AL_C)
    for col_i in (3, 4, 5):
        set_cell(ws_sotp, 13, col_i, "=-DCF!$C$18", font=F_LINK, fmt=FMT_USD)

    set_cell(ws_sotp, 14, 1, "Implied SOTP Equity Value", font=F_FORM_B, align=AL_L, border=B_SUBTOT)
    set_cell(ws_sotp, 14, 2, "$M", font=F_FORM_I, align=AL_C, border=B_SUBTOT)
    set_cell(ws_sotp, 15, 1, "Implied SOTP Share Price ($/share)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_sotp, 15, 2, "$/sh", font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_TOTAL)
    for col_i in (3, 4, 5):
        cl = get_column_letter(col_i)
        set_cell(ws_sotp, 14, col_i, f"={cl}12+{cl}13", font=F_FORM_B, fmt=FMT_USD, border=B_SUBTOT)
        set_cell(ws_sotp, 15, col_i, f"={cl}14/DCF!$C$11", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)

    # =========================================================================
    # TAB 1: VALUATION SUMMARY (Executive Dashboard + Blended 40/20/20/20 Target)
    # =========================================================================
    add_banner(
        ws_val,
        "CHEMED CORPORATION (NYSE: CHE) — VALUATION SUMMARY & EXECUTIVE TEARSHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]",
        8,
    )

    add_section_hdr(ws_val, 4, "1. HEADLINE INVESTMENT RATING & MARKET SNAPSHOT (AS OF 2026-11-27 CLOSE)", 8)
    snap_left = [
        (5, "Investment Rating (Standardized Buy/Hold/Sell)", '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))', "@", True, True),
        (6, "Current Share Price (2026-11-27 Close)", "=DCF!C8", FMT_PRICE, True, False),
        (7, "12-Month Price Target (Blended Raw)", "=G24", FMT_PRICE, False, False),
        (8, "12-Month Price Target (Rounded)", "=ROUND(C7,0)", FMT_PRICE, True, True),
        (9, "Implied 12-Month Price Return (%)", "=C8/C6-1", "+0.0%;(0.0%)", True, True),
        (10, "Valuation As-Of Date (Market Close)", "2026-11-27", "@", False, False),
    ]
    for r_i, lbl, expr, nfmt, is_b, is_hl in snap_left:
        set_cell(ws_val, r_i, 1, lbl, font=F_FORM_B if is_b else F_FORM, fill=TOTAL_FILL if is_hl else None, align=AL_L)
        set_cell(ws_val, r_i, 3, expr, font=F_FORM_B if is_b else (F_INPUT if not str(expr).startswith("=") else F_FORM),
                 fill=TOTAL_FILL if is_hl else (INPUT_FILL if not str(expr).startswith("=") else None), fmt=nfmt, align=AL_R, border=B_BOX if is_hl else None)

    snap_right = [
        (5, "52-Week Trading Range ($/sh)", "$365.21 - $566.58", "@"),
        (6, "Fully Diluted Shares (TSM, M)", "=DCF!C11", FMT_SHARES),
        (7, "Market Capitalization ($M)", "=DCF!C12", FMT_USD),
        (8, "Total Gross Debt ($M, Q3 2026A)", "=DCF!C13", FMT_USD),
        (9, "Cash & Equivalents ($M, Q3 2026A)", "=DCF!C16", FMT_USD),
        (10, "Enterprise Value ($M)", "=DCF!C19", FMT_USD),
    ]
    for r_i, lbl, expr, nfmt in snap_right:
        set_cell(ws_val, r_i, 5, lbl, font=F_FORM, align=AL_L)
        ws_val.merge_cells(start_row=r_i, start_column=5, end_row=r_i, end_column=6)
        is_lit = not str(expr).startswith("=")
        set_cell(ws_val, r_i, 7, expr, font=F_INPUT if is_lit else F_LINK_B, fill=INPUT_FILL if is_lit else None, fmt=nfmt, align=AL_R)

    # Extra hidden/clean bridge cells for schema-locked Val_* Defined Names
    set_cell(ws_val, 11, 5, "Preferred Stock ($M)", font=F_FORM_I, align=AL_L)
    set_cell(ws_val, 11, 7, "=DCF!C14", font=F_LINK, fmt=FMT_USD)
    set_cell(ws_val, 12, 5, "Non-Controlling Interest ($M)", font=F_FORM_I, align=AL_L)
    set_cell(ws_val, 12, 7, "=DCF!C15", font=F_LINK, fmt=FMT_USD)
    set_cell(ws_val, 11, 1, "52-Week Low ($/sh)", font=F_FORM_I, align=AL_L)
    set_cell(ws_val, 11, 3, 365.21, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PRICE, comment="Source: yfinance 52W Low ending 2026-11-27.")
    set_cell(ws_val, 12, 1, "52-Week High ($/sh)", font=F_FORM_I, align=AL_L)
    set_cell(ws_val, 12, 3, 566.58, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PRICE, comment="Source: yfinance 52W High ending 2026-11-27 (hit 2026-11-24).")

    # Schema-locked Defined Names for verify_coverage.py
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "C6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C7")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C8")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C9")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "C10")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "G6")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "G7")
    add_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "G8")
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "G9")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "G10")
    add_defined_name(wb, "Val_Preferred", "Valuation Summary", "G11")
    add_defined_name(wb, "Val_NCI", "Valuation Summary", "G12")

    # Section 2: Multi-Methodology Blended Valuation Table (40% DCF PGR / 20% DCF Exit / 20% Comps / 20% SOTP)
    add_section_hdr(ws_val, 18, "2. BLENDED VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS (40% / 20% / 20% / 20%)", 8)
    add_col_hdrs(ws_val, 19, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Low", "Weighted Base", "Weighted High"])

    val_methods = [
        (20, "DCF — Perpetuity Growth (WACC 8.04%, g 3.00% ±50bps)", "=DCF!D59", "=DCF!C49", "=DCF!F57", 0.40),
        (21, "DCF — Terminal Exit Multiple (15.5x FY30E GAAP EBITDA)", "=DCF!D68", "=DCF!D49", "=DCF!F66", 0.20),
        (22, "Trading Comparables (NTM/FY27E GAAP EBITDA vs. 10 Peers)", "='Comparable Companies'!C33", "='Comparable Companies'!D33", "='Comparable Companies'!E33", 0.20),
        (23, "Sum-of-the-Parts (VITAS + Roto-Rooter - Corp - Net Debt)", "='SOTP Valuation'!C15", "='SOTP Valuation'!D15", "='SOTP Valuation'!E15", 0.20),
    ]
    for row_i, lbl, lo_f, ba_f, hi_f, w in val_methods:
        set_cell(ws_val, row_i, 1, lbl, font=F_FORM_B, align=AL_L)
        set_cell(ws_val, row_i, 2, lo_f, font=F_LINK, fmt=FMT_PRICE)
        set_cell(ws_val, row_i, 3, ba_f, font=F_LINK_B, fmt=FMT_PRICE)
        set_cell(ws_val, row_i, 4, hi_f, font=F_LINK, fmt=FMT_PRICE)
        set_cell(ws_val, row_i, 5, w, font=F_INPUT, fill=INPUT_FILL, fmt=FMT_PCT,
                 comment="Institutional blended weighting: 40% DCF PGR / 20% DCF Exit / 20% Comps / 20% SOTP [ASSUMPTION].")
        set_cell(ws_val, row_i, 6, f"=B{row_i}*E{row_i}", font=F_FORM, fmt=FMT_PRICE)
        set_cell(ws_val, row_i, 7, f"=C{row_i}*E{row_i}", font=F_FORM_B, fmt=FMT_PRICE)
        set_cell(ws_val, row_i, 8, f"=D{row_i}*E{row_i}", font=F_FORM, fmt=FMT_PRICE)

    # Row 24: Blended Totals
    set_cell(ws_val, 24, 1, "BLENDED 12-MONTH INTRINSIC VALUE / TARGET PRICE", font=F_FORM_B, fill=TOTAL_FILL, align=AL_L, border=B_TOTAL)
    set_cell(ws_val, 24, 2, "=F24", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 24, 3, "=G24", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 24, 4, "=H24", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 24, 5, "=SUM(E20:E23)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 24, 6, "=SUM(F20:F23)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 24, 7, "=SUM(G20:G23)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 24, 8, "=SUM(H20:H23)", font=F_FORM_B, fill=TOTAL_FILL, fmt=FMT_PRICE, border=B_TOTAL)

    # Section 3: Financial & Valuation Summary Table (FY2023A–FY2028E — directly feeds Page 1 Tearsheet!)
    add_section_hdr(ws_val, 26, "3. SUMMARY FINANCIAL & VALUATION METRICS (FY2023A–FY2028E)", 8)
    add_col_hdrs(ws_val, 27, ["Metric ($M, except EPS & Multiples)", "Units", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"])

    # Cols E, F, G, I, J, K on IS & CF
    sum_cols = ["E", "F", "G", "I", "J", "K"]
    sum_rows = [
        (28, "Consolidated Revenue", "$M", "Income Statement", R_IS_REV, FMT_USD, True),
        (29, "  YoY Revenue Growth", "%", "Income Statement", R_IS_REV_G, FMT_PCT, False),
        (30, "Service Contribution (ex-D&A)", "$M", "Income Statement", R_IS_GP, FMT_USD, False),
        (31, "  Service Margin (ex-D&A)", "%", "Income Statement", R_IS_GM, FMT_PCT, False),
        (32, "GAAP EBITDA (SBC Expensed)", "$M", "Income Statement", R_IS_EBITDA, FMT_USD, True),
        (33, "  GAAP EBITDA Margin", "%", "Income Statement", R_IS_EBITDA_M, FMT_PCT, False),
        (34, "GAAP Operating Income (EBIT)", "$M", "Income Statement", R_IS_EBIT, FMT_USD, False),
        (35, "GAAP Net Income", "$M", "Income Statement", R_IS_NI, FMT_USD, False),
        (36, "GAAP Diluted EPS", "$/sh", "Income Statement", R_IS_EPS_DIL, FMT_PRICE, True),
        (37, "Non-GAAP Adjusted Diluted EPS (Mgmt Memo)", "$/sh", "Income Statement", R_IS_ADJ_EPS, FMT_PRICE, False),
        (38, "Levered Free Cash Flow (CFO - CapEx)", "$M", "Cash Flow Statement", R_CF_FCF, FMT_USD, False),
    ]
    for r_i, lbl, u, stab, srow, nfmt, is_b in sum_rows:
        set_cell(ws_val, r_i, 1, lbl, font=F_FORM_B if is_b else F_FORM, align=AL_L)
        set_cell(ws_val, r_i, 2, u, font=F_FORM_I, align=AL_C)
        for idx_c, scl in enumerate(sum_cols):
            set_cell(ws_val, r_i, 3 + idx_c, f"='{stab}'!{scl}{srow}", font=F_LINK_B if is_b else F_LINK, fmt=nfmt)

    # Implied Valuation Multiples at Current Price ($563.86)
    mult_rows = [
        (39, "EV / Revenue (at Current EV)", "x", "=$G$10/{col}28"),
        (40, "EV / GAAP EBITDA (at Current EV)", "x", "=$G$10/{col}32"),
        (41, "GAAP P/E (at Current Price)", "x", "=$C$6/{col}36"),
        (42, "Adjusted P/E (at Current Price)", "x", "=$C$6/{col}37"),
    ]
    for r_i, lbl, u, expr_tmpl in mult_rows:
        set_cell(ws_val, r_i, 1, lbl, font=F_FORM_B if r_i in (40, 41) else F_FORM, align=AL_L)
        set_cell(ws_val, r_i, 2, u, font=F_FORM_I, align=AL_C)
        for idx_c in range(6):
            cl = get_column_letter(3 + idx_c)
            set_cell(ws_val, r_i, 3 + idx_c, expr_tmpl.format(col=cl), font=F_FORM_B if r_i in (40, 41) else F_FORM, fmt=FMT_MULT)

    # Column widths & clean view settings across ALL 10 sheets
    style_sheet_basics(ws_val, {1: 48, 2: 11, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 15}, freeze="B5")
    for ws_stmt in (ws_rev, ws_is, ws_cf, ws_bs):
        widths = {1: 48, 2: 10}
        for c in range(3, 14):
            widths[c] = 13.5
        style_sheet_basics(ws_stmt, widths, freeze="C5")
    style_sheet_basics(ws_scen, {1: 46, 2: 16, 3: 10, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 52}, freeze="B8")
    style_sheet_basics(ws_wacc, {1: 46, 2: 10, 3: 15, 4: 26, 5: 38}, freeze="B5")
    style_sheet_basics(ws_dcf, {1: 50, 2: 12, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 22}, freeze="B5")
    comp_w = {1: 36, 2: 9, 3: 20, 4: 11, 5: 13, 6: 12, 7: 11, 8: 12, 9: 13, 10: 13, 11: 11, 12: 14, 13: 13, 14: 12, 15: 14, 16: 12}
    style_sheet_basics(ws_comps, comp_w, freeze="D5")
    style_sheet_basics(ws_sotp, {1: 46, 2: 15, 3: 14, 4: 17, 5: 12, 6: 12, 7: 12, 8: 18}, freeze="B5")

    return wb


if __name__ == "__main__":
    wb = build_workbook(case_init=2)
    wb.save(OUT_XLSX)
    print(f"Saved {OUT_XLSX} ({len(wb.sheetnames)} sheets: {wb.sheetnames})")

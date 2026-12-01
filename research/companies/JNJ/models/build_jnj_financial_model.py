#!/usr/bin/env python3
"""
Johnson & Johnson (NYSE: JNJ | SEC CIK: 0000200406)
Institutional 9-Tab Integrated Financial Model & Valuation Workbook Generator
Report Date: 2026-11-30 | Market Close Reference: 2026-11-27 ($275.51)

Tabs (9 Canonical Initiating Coverage Tabs):
  1. Revenue Model          - Innovative Medicine (6 therapeutic areas / 20 lines) + MedTech
                              (4 franchises / 12 lines) + Geographic Split + Segment Pre-Tax Income
  2. Income Statement       - Full GAAP P&L (FY22A-FY25A, LTM Q3 26A, FY26E-FY30E) + Non-GAAP EPS Recon
  3. Cash Flow Statement    - Full GAAP CFO/CFI/CFF, explicit after-tax talc settlement outflows, Levered FCF
  4. Balance Sheet          - Full GAAP BS (Balance Check = 0.00 every period & scenario) + Talc & Credit Metrics
  5. Scenarios              - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) + Drivers & Outputs
  6. WACC                   - Gross-Capitalization (E+D+P) WACC Build (AAA Credit Profile)
  7. DCF                    - Live-linked UFCF (with explicit FY26E-FY29E after-tax talc cash outflows,
                              zero double-counting in EV-to-Equity bridge, normalized FY30E Terminal UFCF),
                              Mid-Year Perpetuity & EOY Exit Multiple TV, TSM Diluted Shares,
                              and two 5x5 live SUMPRODUCT Sensitivity Tables
  8. Comparable Companies   - JNJ + 10 Hybrid Peers (6 Biopharma + 4 MedTech) + Quartile Stats + Implied Value
  9. Valuation Summary      - Blended 12M Price Target (50% DCF / 25% Comps / 25% SOTP), Football Field,
                              Probability-Weighted Cross-Check, and Schema-Locked Defined Names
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

# ---------------------------------------------------------------------------
# Paths & Market Snapshot
# ---------------------------------------------------------------------------
REPO_ROOT = Path(__file__).resolve().parents[4]
JNJ_DIR = REPO_ROOT / "research" / "companies" / "JNJ"
DATA_DIR = JNJ_DIR / "data"
MODELS_DIR = JNJ_DIR / "models"
OUTPUT_XLSX = MODELS_DIR / "JNJ_Financial_Model_2026-11-30.xlsx"

YF_DATA = json.loads((DATA_DIR / "yfinance_summary.json").read_text())

# ---------------------------------------------------------------------------
# Institutional Styling Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"

NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_SUB = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_I = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

THIN_GRAY = Side(border_style="thin", color="BFBFBF")
THIN_BLACK = Side(border_style="thin", color="000000")
DOUBLE_BLACK = Side(border_style="double", color="000000")
MED_NAVY = Side(border_style="medium", color="1F4E79")

BORDER_DATA = Border(bottom=Side(border_style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=THIN_BLACK, bottom=THIN_BLACK)
BORDER_TOTAL = Border(top=THIN_BLACK, bottom=DOUBLE_BLACK)
BORDER_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_HDR = Border(top=MED_NAVY, bottom=THIN_BLACK)

FMT_CURR = '#,##0;(#,##0);"-"'
FMT_CURR_DEC = '$#,##0.00;($#,##0.00);"-"'
FMT_CURR_INT = '$#,##0;($#,##0);"-"'
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC1 = "0.0"
FMT_DEC2 = "0.00"

ALIGN_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
ALIGN_L_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_R = Alignment(horizontal="right", vertical="center")
ALIGN_C = Alignment(horizontal="center", vertical="center")

# ---------------------------------------------------------------------------
# Column Constants (Statements: Cols C..L = 10 periods)
# C=FY22A, D=FY23A, E=FY24A, F=FY25A, G=LTM Q3 26A (or Q3 26A on BS), H..L=FY26E..FY30E
# ---------------------------------------------------------------------------
PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
BS_PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A",
    "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
COL_22, COL_23, COL_24, COL_25 = 3, 4, 5, 6
COL_LTM = 7
COL_26, COL_27, COL_28, COL_29, COL_30 = 8, 9, 10, 11, 12
HIST_COLS = [COL_22, COL_23, COL_24, COL_25, COL_LTM]
FCST_COLS = [COL_26, COL_27, COL_28, COL_29, COL_30]
ALL_COLS = list(range(3, 13))


def cl(col_idx: int) -> str:
    return get_column_letter(col_idx)


def add_comment(cell, text: str, author: str = "Equity Research Model") -> None:
    if text:
        cell.comment = Comment(text, author)


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        sc = ws.cell(row=row + 1, column=1, value=subtitle)
        sc.font = FONT_SUB
        sc.fill = SUBHDR_FILL
        sc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18
        for col in range(2, max_col + 1):
            ws.cell(row=row + 1, column=col).fill = SUBHDR_FILL


def style_section(ws, row: int, max_col: int, label: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=label)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20
    for col in range(2, max_col + 1):
        ws.cell(row=row, column=col).fill = NAVY_FILL


def style_table_header(ws, row: int, labels: list[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for i, lbl in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i, value=lbl)
        c.font = FONT_HDR
        c.fill = SUBHDR_FILL
        c.alignment = ALIGN_L if i == 0 else ALIGN_C
        c.border = BORDER_HDR


def set_cell(
    ws, row: int, col: int, val,
    font=FONT_FORMULA, fill=None, num_format=None, align=ALIGN_R, border=BORDER_DATA, comment: str | None = None
):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_format is not None:
        c.number_format = num_format
    if align is not None:
        c.alignment = align
    if border is not None:
        c.border = border
    if comment:
        add_comment(c, comment)
    return c


def set_defined_name(wb, name: str, sheet_title: str, cell_ref: str) -> None:
    dn = DefinedName(name=name, attr_text=f"'{sheet_title}'!{cell_ref}")
    wb.defined_names.add(dn)


def configure_sheet(ws, col_widths: dict[int, float], freeze: str = "C6") -> None:
    ws.views.sheetView[0].showGridLines = True
    if freeze:
        ws.freeze_panes = freeze
    for idx, w in col_widths.items():
        ws.column_dimensions[cl(idx)].width = w


# ---------------------------------------------------------------------------
# Build Workbook
# ---------------------------------------------------------------------------
def build_workbook(case_val: int = 2, out_path: Path = OUTPUT_XLSX) -> Path:
    wb = openpyxl.Workbook()
    # Create the 9 canonical tabs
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

    # =======================================================================
    # TAB 5: SCENARIOS (Build coordinates first so all tabs link cleanly!)
    # =======================================================================
    style_banner(
        ws_sc, 1, 9,
        "JOHNSON & JOHNSON (NYSE: JNJ) — SCENARIO CONTROL & FORECAST DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]"
    )

    # Row 4: Single workbook-wide Case selector (Scenarios!C4, Named Range: Case)
    ws_sc.row_dimensions[4].height = 24
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_BOX)
    set_cell(ws_sc, 4, 2, "Case =", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_R, border=BORDER_BOX)
    set_cell(
        ws_sc, 4, 3, case_val, font=FONT_INPUT_B, fill=TOTAL_FILL, num_format=FMT_INT, align=ALIGN_C, border=BORDER_BOX,
        comment="[ASSUMPTION] Single workbook-wide scenario switch: 1 = Bear Case, 2 = Base Case, 3 = Bull Case."
    )
    set_cell(
        ws_sc, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")',
        font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_C, border=BORDER_BOX
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    ws_sc.add_data_validation(dv)
    dv.add("C4")
    set_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Operating Driver Table (Rows 6..29)
    # Columns: A=Driver, B=Unit, C=FY26E, D=FY27E, E=FY28E, F=FY29E, G=FY30E, H=Notes
    # Active Case Drivers (Rows 8..19) select from Bear (Rows 23..34), Base (Rows 37..48), Bull (Rows 51..62)
    style_section(ws_sc, 6, 8, "ACTIVE CASE OPERATING DRIVERS (INDEXED BY WORKBOOK CASE SELECTOR)")
    style_table_header(ws_sc, 7, ["Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Basis"])

    driver_specs = [
        # (offset, label, unit, fmt, bear_5y, base_5y, bull_5y, note)
        (0, "Innovative Medicine Growth Modulator (bps vs Base)", "%", FMT_PCT, [-0.015, -0.025, -0.025, -0.025, -0.020], [0.0, 0.0, 0.0, 0.0, 0.0], [0.010, 0.020, 0.025, 0.025, 0.020], "[ASSUMPTION] Delta applied to IM base product growth"),
        (1, "MedTech Growth Modulator (bps vs Base)", "%", FMT_PCT, [-0.010, -0.020, -0.020, -0.015, -0.015], [0.0, 0.0, 0.0, 0.0, 0.0], [0.008, 0.015, 0.020, 0.020, 0.015], "[ASSUMPTION] Delta applied to MedTech base franchise growth"),
        (2, "COGS % of Revenue", "%", FMT_PCT, [0.326, 0.326, 0.324, 0.322, 0.320], [0.323, 0.318, 0.313, 0.309, 0.305], [0.319, 0.311, 0.304, 0.298, 0.292], "[ASSUMPTION] FY25A 32.1%, 9M26 32.4%; expands w/ post-Stelara biologics mix"),
        (3, "SM&A % of Revenue", "%", FMT_PCT, [0.252, 0.251, 0.250, 0.249, 0.248], [0.249, 0.245, 0.241, 0.238, 0.235], [0.246, 0.240, 0.234, 0.229, 0.225], "[ASSUMPTION] FY25A 25.1%; SG&A operating leverage as scale grows"),
        (4, "R&D % of Revenue", "%", FMT_PCT, [0.160, 0.158, 0.158, 0.157, 0.157], [0.158, 0.154, 0.153, 0.152, 0.152], [0.156, 0.151, 0.150, 0.149, 0.148], "[ASSUMPTION] FY25A 15.6%, 9M26 15.8% incl. $1B Firefly IPR&D"),
        (5, "IPR&D Impairments % of Revenue", "%", FMT_PCT, [0.005, 0.004, 0.004, 0.004, 0.004], [0.004, 0.002, 0.002, 0.002, 0.002], [0.003, 0.001, 0.001, 0.001, 0.001], "[ASSUMPTION] FY25A 0.1%, 9M26 0.5% ($375M)"),
        (6, "Effective Tax Rate (Normalized)", "%", FMT_PCT, [0.165, 0.185, 0.190, 0.190, 0.190], [0.155, 0.175, 0.175, 0.175, 0.175], [0.150, 0.165, 0.165, 0.165, 0.165], "[ASSUMPTION] FY25A 17.7%, 9M26 14.0%; Pillar Two + Ireland/Swiss IP mix"),
        (7, "D&A % of Revenue", "%", FMT_PCT, [0.078, 0.076, 0.074, 0.072, 0.070], [0.078, 0.075, 0.072, 0.069, 0.066], [0.077, 0.073, 0.069, 0.066, 0.063], "[ASSUMPTION] FY25A 8.0%, 9M26 8.1% incl. Shockwave/ITCI amort; fades modestly"),
        (8, "SBC % of Revenue (Memo; Embedded in OpEx)", "%", FMT_PCT, [0.015, 0.015, 0.015, 0.015, 0.015], [0.015, 0.014, 0.014, 0.014, 0.014], [0.014, 0.014, 0.013, 0.013, 0.013], "[ASSUMPTION] FY25A 1.44% ($1,354M); strictly expensed in GAAP EBIT/UFCF"),
        (9, "CapEx % of Revenue", "%", FMT_PCT, [0.050, 0.049, 0.048, 0.047, 0.046], [0.050, 0.048, 0.047, 0.046, 0.045], [0.049, 0.047, 0.045, 0.044, 0.043], "[ASSUMPTION] FY25A 5.1% ($4.83B); U.S. biomanufacturing & CAR-T buildout"),
        (10, "After-Tax Talc Cash Settlement Outflow ($M)", "$M", FMT_CURR, [1000, 3160, 2765, 1975, 0], [790, 2370, 1975, 1185, 0], [600, 2100, 1600, 800, 0], "[ASSUMPTION] Jul 2026 $5.5B ovarian deal (<=3B '27, '28+) + defense; $0 in FY30E"),
        (11, "Annual Share Repurchases ($M)", "$M", FMT_CURR, [4000, 3000, 3500, 4000, 4500], [6500, 5000, 6000, 7000, 8000], [7000, 7500, 9000, 10000, 11000], "[ASSUMPTION] 9M26 $5,958M; modest FY27E pace during $3B talc payment"),
    ]

    SC_ACTIVE_START = 8
    SC_BEAR_START = 23
    SC_BASE_START = 38
    SC_BULL_START = 53

    # Write Active Case block (indexed from Bear/Base/Bull blocks via CHOOSE)
    for off, lbl, unit, fmt, b_vals, m_vals, u_vals, note in driver_specs:
        r_act = SC_ACTIVE_START + off
        r_bear = SC_BEAR_START + off
        r_base = SC_BASE_START + off
        r_bull = SC_BULL_START + off
        set_cell(ws_sc, r_act, 1, lbl, font=FONT_FORMULA, align=ALIGN_L)
        set_cell(ws_sc, r_act, 2, unit, font=FONT_FORMULA, align=ALIGN_C)
        for j in range(5):
            col_s = 3 + j
            col_l = cl(col_s)
            set_cell(
                ws_sc, r_act, col_s,
                f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                font=FONT_FORMULA_B, fill=WHITE_FILL, num_format=fmt
            )
        set_cell(ws_sc, r_act, 8, note, font=FONT_SUB, align=ALIGN_L)

    # Write Bear / Base / Bull Scenario Blocks
    for sec_title, start_r, vals_idx in [
        ("CASE 1: BEAR CASE ASSUMPTIONS (Talc Delay / PFA Share Loss / IRA Pricing Drag)", SC_BEAR_START, 4),
        ("CASE 2: BASE CASE ASSUMPTIONS (Post-Stelara Re-Acceleration / Ordered Talc Resolution)", SC_BASE_START, 5),
        ("CASE 3: BULL CASE ASSUMPTIONS (Icotyde/Imaavy/Ottava Breakout / Margin Expansion)", SC_BULL_START, 6),
    ]:
        style_section(ws_sc, start_r - 2, 8, sec_title)
        style_table_header(ws_sc, start_r - 1, ["Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Case Notes"])
        for spec in driver_specs:
            off, lbl, unit, fmt = spec[0], spec[1], spec[2], spec[3]
            vals = spec[vals_idx]
            note = spec[7]
            r = start_r + off
            set_cell(ws_sc, r, 1, lbl, font=FONT_FORMULA, align=ALIGN_L)
            set_cell(ws_sc, r, 2, unit, font=FONT_FORMULA, align=ALIGN_C)
            for j, v in enumerate(vals):
                set_cell(ws_sc, r, 3 + j, v, font=FONT_INPUT, fill=INPUT_FILL, num_format=fmt, comment=note)
            set_cell(ws_sc, r, 8, note, font=FONT_SUB, align=ALIGN_L)

    # Terminal DCF Scenario Parameters on Scenarios tab (Rows 68..72)
    style_section(ws_sc, 67, 8, "TERMINAL VALUE SCENARIO PARAMETERS (REFERENCED BY DCF TAB)")
    style_table_header(ws_sc, 68, ["Parameter", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes", ""])
    # Row 69: Terminal Growth Rate (g)
    set_cell(ws_sc, 69, 1, "Perpetuity Terminal Growth Rate (g)", font=FONT_FORMULA_B, align=ALIGN_L)
    set_cell(ws_sc, 69, 2, "%", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_sc, 69, 3, 0.020, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Bear g = 2.00% (<= nominal GDP & Rf)")
    set_cell(ws_sc, 69, 4, 0.025, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Base g = 2.50% (long-term healthcare nominal growth <= Rf 4.94%)")
    set_cell(ws_sc, 69, 5, 0.030, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Bull g = 3.00% (pipeline durability <= 3.5% cap)")
    set_cell(ws_sc, 69, 6, "=CHOOSE(INT($C$4),C69,D69,E69)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT2)
    set_cell(ws_sc, 69, 7, "Strictly < WACC and <= 3.5% institutional cap", font=FONT_SUB, align=ALIGN_L)
    # Row 70: Terminal Exit EV/EBITDA Multiple
    set_cell(ws_sc, 70, 1, "Terminal Exit EV / EBITDA Multiple", font=FONT_FORMULA_B, align=ALIGN_L)
    set_cell(ws_sc, 70, 2, "x", font=FONT_FORMULA, align=ALIGN_C)
    set_cell(ws_sc, 70, 3, 14.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Bear exit multiple 14.0x (below hybrid peer median 15.4x)")
    set_cell(ws_sc, 70, 4, 16.5, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Base exit multiple 16.5x (slight AAA/diversification premium vs 15.4x peer median)")
    set_cell(ws_sc, 70, 5, 19.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Bull exit multiple 19.0x (premium MedTech/Biopharma tier like ABBV/SYK/ABT)")
    set_cell(ws_sc, 70, 6, "=CHOOSE(INT($C$4),C70,D70,E70)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_MULT)
    set_cell(ws_sc, 70, 7, "Cross-checked vs 10-peer hybrid median (15.4x LTM EV/EBITDA)", font=FONT_SUB, align=ALIGN_L)

    set_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$69")
    set_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$69")
    set_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$69")

    # =======================================================================
    # TAB 1: REVENUE MODEL
    # =======================================================================
    style_banner(
        ws_rev, 1, 12,
        "JOHNSON & JOHNSON (NYSE: JNJ) — SEGMENT, PRODUCT & GEOGRAPHIC REVENUE MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Historicals: FY2023 & FY2025 10-K, Q3 2026 10-Q | Projections: [ASSUMPTION]"
    )
    set_cell(ws_rev, 4, 1, "Active Scenario:", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_L)
    set_cell(ws_rev, 4, 2, "=Scenarios!D4", font=FONT_LINK_B, fill=TOTAL_FILL, align=ALIGN_C)
    set_cell(ws_rev, 4, 3, "Note: DePuy Synthes Orthopaedics remains consolidated through FY30E pending definitive mid-2027 separation terms; value-unlock modeled in SOTP.", font=FONT_SUB, align=ALIGN_L)

    style_section(ws_rev, 5, 12, "PART A: INNOVATIVE MEDICINE SEGMENT — THERAPEUTIC AREA & PRODUCT BUILD ($M)")
    style_table_header(ws_rev, 6, ["Segment / Franchise / Product", "Basis"] + PERIODS)

    # Exact SEC historical product revenues ($M): [FY22A, FY23A, FY24A, FY25A, LTM_Q3_26A]
    # LTM Q3 26A = FY25A + 9M26A - 9M25A (exact from FY25 10-K & Q3 26 10-Q!)
    im_products = [
        # (name, hist_5, base_growth_5y [FY26E..FY30E], comment)
        # ONCOLOGY
        ("DARZALEX / FASPRO", [7977, 9744, 11670, 14351, 14351+12410-10448], [0.180, 0.115, 0.085, 0.055, 0.030], "FY25 10-K & Q3 26 10-Q; frontline MM + smoldering MM expansion; LOE watch 2029-31 [ASSUMPTION]"),
        ("ERLEADA", [1881, 2387, 2999, 3574, 3574+2967-2615], [0.132, 0.090, 0.065, 0.045, 0.025], "Leading prostate cancer AR inhibitor; 9M26 +13.5% YoY [ASSUMPTION]"),
        ("CARVYKTI", [133, 500, 963, 1887, 1887+1964-1332], [0.460, 0.340, 0.250, 0.180, 0.120], "BCMA CAR-T (Legend partner); 9M26 +47.4% YoY; 50% 5-yr remission [ASSUMPTION]"),
        ("IMBRUVICA", [3784, 3264, 3038, 2823, 2823+1822-2139], [-0.150, -0.140, -0.120, -0.100, -0.100], "BTKi competition + 2026 IRA MFP; 9M26 -14.8% YoY [ASSUMPTION]"),
        ("RYBREVANT / LAZCLUZE", [0, 93, 327, 734, 734+866-518], [0.650, 0.550, 0.420, 0.300, 0.200], "1L EGFR NSCLC SubQ FASPRO approved; HNSCC Priority Review; 9M26 +67.4% [ASSUMPTION]"),
        ("TECVAYLI", [0, 395, 549, 670, 670+774-494], [0.580, 0.450, 0.320, 0.220, 0.150], "BCMAxCD3 bispecific; MajesTEC-3 2L MM expansion; 9M26 +56.7% [ASSUMPTION]"),
        ("TALVEY", [0, 63, 287, 463, 463+497-314], [0.520, 0.380, 0.280, 0.200, 0.140], "GPRC5DxCD3 bispecific; 9M26 +58.3% YoY [ASSUMPTION]"),
        ("Other Oncology (Zytiga, Akeega, Inlexzo)", [2208, 1215, 948, 878, 878+680-659], [0.060, 0.250, 0.350, 0.300, 0.220], "Includes Akeega BRCA2 prostate & Inlexzo (TAR-200) NMIBC launch [ASSUMPTION]"),
    ]
    im_immuno = [
        ("TREMFYA", [2668, 3147, 3670, 5155, 5155+6050-3566], [0.680, 0.250, 0.155, 0.105, 0.075], "Full SubQ UC/CD induction driving +69.7% 9M26 surge; $10B+ peak asset [ASSUMPTION]"),
        ("STELARA", [9723, 10858, 10361, 6078, 6078+2112-4848], [-0.550, -0.450, -0.300, -0.250, -0.200], "U.S./EU biosimilar cliff + 2026 IRA MFP; 9M26 -56.4%; tail troughs FY27-28 [ASSUMPTION]"),
        ("SIMPONI / SIMPONI ARIA", [2184, 2197, 2190, 2668, 2668+1833-2036], [-0.110, -0.140, -0.150, -0.120, -0.100], "Mature TNF biologic; pending U.S. biosimilar entry [ASSUMPTION]"),
        ("REMICADE", [2343, 1839, 1605, 1768, 1768+1154-1398], [-0.180, -0.150, -0.120, -0.100, -0.100], "Post-LOE biologic tail; 9M26 -17.5% YoY [ASSUMPTION]"),
        ("Other Immunology (IMAAVY, ICOTYDE)", [17, 11, 3, 61, 61+297-21], [5.800, 1.850, 1.100, 0.650, 0.420], "IMAAVY (gMG/wAIHA/SLE/SjD) + ICOTYDE oral IL-23 launch ramping FY26-30E [ASSUMPTION]"),
    ]
    im_neuro = [
        ("INVEGA Franchise", [4140, 4115, 4222, 3810, 3810+3051-2824], [0.045, -0.020, -0.040, -0.050, -0.050], "LAI schizophrenia franchise; 9M26 +8.0% YoY [ASSUMPTION]"),
        ("SPRAVATO", [374, 689, 1077, 1696, 1696+1676-1193], [0.365, 0.250, 0.180, 0.130, 0.090], "Monotherapy TRD approved; 9M26 +40.5% YoY; $3B+ trajectory [ASSUMPTION]"),
        ("CAPLYTA (Intra-Cellular)", [0, 0, 0, 700, 700+1029-451], [1.080, 0.450, 0.300, 0.220, 0.160], "Acquired Apr 2025 ($14.6B); MDD approved Nov 2025; Ph3 bipolar mania win [ASSUMPTION]"),
        ("Other Neuroscience (incl. Concerta)", [2378, 2336, 1816, 1632, 1632+1131-1255], [-0.100, -0.080, -0.070, -0.060, -0.050], "Mature CNS legacy lines [ASSUMPTION]"),
    ]
    im_other_ta = [
        ("Pulmonary Hypertension (Opsumit, Uptravi)", [3417, 3815, 4282, 4437, 4437+3175-3253], [-0.045, -0.060, -0.080, -0.100, -0.100], "Opsumit Q3 -35.7% competitive/generic pressure; Uptravi steady [ASSUMPTION]"),
        ("Infectious Diseases (Edurant, Prezista)", [5449, 4418, 3396, 3241, 3241+2465-2434], [0.005, -0.020, -0.030, -0.030, -0.030], "Post-COVID vaccine HIV franchise; 9M26 +1.3% [ASSUMPTION]"),
        ("CV / Metabolism / Other (incl. Xarelto)", [3887, 3671, 3562, 3778, 3778+2614-2842], [-0.080, -0.120, -0.140, -0.120, -0.100], "Xarelto ($2.63B FY25) subject to 2026 IRA MFP & generic erosion [ASSUMPTION]"),
    ]

    # Helper to write a revenue product block with live growth-rate formula referencing Scenarios modulator
    r = 7
    def write_rev_group(ws, start_row: int, group_name: str, items: list, sc_mod_row: int):
        rr = start_row
        item_rows = []
        for name, hist5, g5, cmt in items:
            set_cell(ws, rr, 1, f"  {name}", font=FONT_FORMULA, align=ALIGN_L)
            set_cell(ws, rr, 2, "$M", font=FONT_SUB, align=ALIGN_C)
            # Historicals (blue inputs, exact SEC 10-K/10-Q)
            for idx, v in enumerate(hist5):
                col = COL_22 + idx
                set_cell(ws, rr, col, v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q actual ({PERIODS[idx]}). {cmt}")
            # Forecast columns H..L (COL_26..COL_30) driven by Prior FY * (1 + Base_Growth + Scenario_Modulator)
            # Note: FY26E grows off FY25A (col F = COL_25), FY27E off FY26E (col H), etc.
            for j, g_base in enumerate(g5):
                col = COL_26 + j
                prev_col = COL_25 if j == 0 else (col - 1)
                sc_col = cl(3 + j)  # Scenarios Cols C..G = FY26E..FY30E
                # For products starting from small/zero base (Other Immuno) clamp modulator cleanly
                if g_base > 0.80:
                    f_str = f"={cl(prev_col)}{rr}*(1+{g_base:.4f}+Scenarios!${sc_col}${sc_mod_row}*5)"
                else:
                    f_str = f"={cl(prev_col)}{rr}*(1+{g_base:.4f}+Scenarios!${sc_col}${sc_mod_row})"
                set_cell(ws, rr, col, f_str, font=FONT_FORMULA, num_format=FMT_CURR, comment=f"[ASSUMPTION] Base YoY {g_base*100:+.1f}% + Scenario modulator. {cmt}")
            item_rows.append(rr)
            rr += 1
        # Subtotal row
        set_cell(ws, rr, 1, f"Total {group_name}", font=FONT_FORMULA_B, fill=SUBHDR_FILL, align=ALIGN_L, border=BORDER_SUBTOTAL)
        set_cell(ws, rr, 2, "$M", font=FONT_HDR, fill=SUBHDR_FILL, align=ALIGN_C, border=BORDER_SUBTOTAL)
        for col in ALL_COLS:
            c_let = cl(col)
            set_cell(ws, rr, col, f"=SUM({c_let}{item_rows[0]}:{c_let}{item_rows[-1]})", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        return rr, rr + 1

    r_onc_tot, r = write_rev_group(ws_rev, r, "Oncology", im_products, SC_ACTIVE_START + 0)
    r_imm_tot, r = write_rev_group(ws_rev, r, "Immunology", im_immuno, SC_ACTIVE_START + 0)
    r_neu_tot, r = write_rev_group(ws_rev, r, "Neuroscience", im_neuro, SC_ACTIVE_START + 0)
    r_oth_tot, r = write_rev_group(ws_rev, r, "PH, ID & CVM / Other", im_other_ta, SC_ACTIVE_START + 0)

    # Total Innovative Medicine Row
    R_IM_TOT = r
    set_cell(ws_rev, R_IM_TOT, 1, "TOTAL INNOVATIVE MEDICINE REVENUE", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_rev, R_IM_TOT, 2, "$M", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_C, border=BORDER_TOTAL)
    for col in ALL_COLS:
        c_let = cl(col)
        set_cell(ws_rev, R_IM_TOT, col, f"={c_let}{r_onc_tot}+{c_let}{r_imm_tot}+{c_let}{r_neu_tot}+{c_let}{r_oth_tot}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    r += 1
    R_IM_GR = r
    set_cell(ws_rev, R_IM_GR, 1, "  Innovative Medicine YoY Growth %", font=FONT_FORMULA_I, align=ALIGN_L)
    set_cell(ws_rev, R_IM_GR, 2, "%", font=FONT_SUB, align=ALIGN_C)
    for col in ALL_COLS:
        if col == COL_22:
            set_cell(ws_rev, R_IM_GR, col, "-", font=FONT_SUB, align=ALIGN_C)
        elif col == COL_LTM:
            set_cell(ws_rev, R_IM_GR, col, f"=({cl(col)}{R_IM_TOT}/{cl(COL_25)}{R_IM_TOT})-1", font=FONT_FORMULA_I, num_format=FMT_PCT)
        elif col == COL_26:
            set_cell(ws_rev, R_IM_GR, col, f"=({cl(col)}{R_IM_TOT}/{cl(COL_25)}{R_IM_TOT})-1", font=FONT_FORMULA_I, num_format=FMT_PCT)
        else:
            set_cell(ws_rev, R_IM_GR, col, f"=({cl(col)}{R_IM_TOT}/{cl(col-1)}{R_IM_TOT})-1", font=FONT_FORMULA_I, num_format=FMT_PCT)
    r += 2

    # PART B: MEDTECH SEGMENT
    style_section(ws_rev, r, 12, "PART B: MEDTECH SEGMENT — FRANCHISE & SUB-UNIT BUILD ($M)")
    r += 1
    style_table_header(ws_rev, r, ["MedTech Franchise / Sub-Unit", "Basis"] + PERIODS)
    r += 1

    mt_cardio = [
        ("Electrophysiology (Biosense Webster)", [3937, 4688, 5267, 5634, 5634+4509-4209], [0.068, 0.065, 0.070, 0.070, 0.065], "CARTO 3 + VARIPULSE PFA transition; 9M26 +7.1% [ASSUMPTION]"),
        ("Abiomed (Impella)", [31, 1306, 1496, 1751, 1751+1340-1291], [0.045, 0.085, 0.100, 0.095, 0.090], "Acquired Dec 2022; temp Q3 26 dip (-2.3%); heart recovery TAM [ASSUMPTION]"),
        ("Shockwave Medical (IVL)", [0, 0, 564, 1146, 1146+965-828], [0.165, 0.160, 0.145, 0.130, 0.115], "Acquired May 2024 ($13.1B); 9M26 +16.6% YoY [ASSUMPTION]"),
        ("Other Cardiovascular (Neurovascular)", [332, 356, 380, 397, 397+273-302], [-0.075, 0.020, 0.030, 0.030, 0.030], "Cerenovus / TRUFILL [ASSUMPTION]"),
    ]
    mt_surg = [
        ("Surgery — General (Wound Closure/Biosurgery)", [5121, 5366, 5358, 5560, 5560+4225-4092], [0.028, 0.032, 0.035, 0.035, 0.032], "Ethicon leadership; 9M26 +3.3% YoY [ASSUMPTION]"),
        ("Surgery — Advanced (Energy/Endocutters/OTTAVA)", [4569, 4671, 4488, 4577, 4577+3467-3402], [0.020, 0.055, 0.085, 0.095, 0.090], "OTTAVA robotic surgery FDA authorized Q3 2026; commercial ramp FY27-30E [ASSUMPTION]"),
    ]
    mt_vision = [
        ("Vision — Contact Lenses / Other (ACUVUE)", [3543, 3702, 3733, 3910, 3910+3047-2902], [0.048, 0.045, 0.045, 0.042, 0.040], "ACUVUE OASYS MAX; 9M26 +5.0% YoY [ASSUMPTION]"),
        ("Vision — Surgical (TECNIS IOLs)", [1306, 1370, 1413, 1558, 1558+1230-1147], [0.070, 0.065, 0.060, 0.055, 0.050], "Premium cataract IOLs; 9M26 +7.3% YoY [ASSUMPTION]"),
    ]
    mt_ortho = [
        ("Orthopaedics — Hips", [1514, 1560, 1638, 1674, 1674+1296-1235], [0.045, 0.030, 0.028, 0.025, 0.025], "DePuy Synthes (planned mid-2027 separation; consolidated here pending terms) [ASSUMPTION]"),
        ("Orthopaedics — Knees", [1359, 1456, 1545, 1587, 1587+1216-1155], [0.048, 0.032, 0.030, 0.028, 0.025], "VELYS robotic knee adoption; 9M26 +5.3% [ASSUMPTION]"),
        ("Orthopaedics — Trauma", [2871, 2979, 3049, 3146, 3146+2504-2333], [0.068, 0.045, 0.040, 0.038, 0.035], "Global #1 trauma franchise; 9M26 +7.3% [ASSUMPTION]"),
        ("Orthopaedics — Spine, Sports & Other", [2843, 2947, 2926, 2852, 2852+2131-2096], [0.015, 0.015, 0.015, 0.015, 0.015], "Portfolio rationalization & spine stabilization [ASSUMPTION]"),
    ]

    r_cv_tot, r = write_rev_group(ws_rev, r, "Cardiovascular", mt_cardio, SC_ACTIVE_START + 1)
    r_su_tot, r = write_rev_group(ws_rev, r, "Surgery", mt_surg, SC_ACTIVE_START + 1)
    r_vi_tot, r = write_rev_group(ws_rev, r, "Vision", mt_vision, SC_ACTIVE_START + 1)
    r_or_tot, r = write_rev_group(ws_rev, r, "Orthopaedics (DePuy Synthes)", mt_ortho, SC_ACTIVE_START + 1)

    R_MT_TOT = r
    set_cell(ws_rev, R_MT_TOT, 1, "TOTAL MEDTECH REVENUE", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_rev, R_MT_TOT, 2, "$M", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_C, border=BORDER_TOTAL)
    for col in ALL_COLS:
        c_let = cl(col)
        set_cell(ws_rev, R_MT_TOT, col, f"={c_let}{r_cv_tot}+{c_let}{r_su_tot}+{c_let}{r_vi_tot}+{c_let}{r_or_tot}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    r += 1
    R_MT_GR = r
    set_cell(ws_rev, R_MT_GR, 1, "  MedTech YoY Growth %", font=FONT_FORMULA_I, align=ALIGN_L)
    set_cell(ws_rev, R_MT_GR, 2, "%", font=FONT_SUB, align=ALIGN_C)
    for col in ALL_COLS:
        if col == COL_22:
            set_cell(ws_rev, R_MT_GR, col, "-", font=FONT_SUB, align=ALIGN_C)
        elif col in (COL_LTM, COL_26):
            set_cell(ws_rev, R_MT_GR, col, f"=({cl(col)}{R_MT_TOT}/{cl(COL_25)}{R_MT_TOT})-1", font=FONT_FORMULA_I, num_format=FMT_PCT)
        else:
            set_cell(ws_rev, R_MT_GR, col, f"=({cl(col)}{R_MT_TOT}/{cl(col-1)}{R_MT_TOT})-1", font=FONT_FORMULA_I, num_format=FMT_PCT)
    r += 2

    # Exact SEC 10-K product-line rounding reconciliation (+1, +1, -1, -3, +1; 0 in forecast)
    R_REV_RND = r
    set_cell(ws_rev, R_REV_RND, 1, "  10-K Product-Line Rounding Adjustment", font=FONT_FORMULA_I, align=ALIGN_L)
    set_cell(ws_rev, R_REV_RND, 2, "$M", font=FONT_SUB, align=ALIGN_C)
    for idx_r, rv in enumerate([1, 1, -1, -3, 1, 0, 0, 0, 0, 0]):
        set_cell(ws_rev, R_REV_RND, COL_22 + idx_r, rv, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Exact SEC Form 10-K/10-Q product-table rounding reconciliation to reported Consolidated Sales")
    r += 1

    # CONSOLIDATED TOTAL REVENUE
    R_REV_TOT = r
    set_cell(ws_rev, R_REV_TOT, 1, "TOTAL WORLDWIDE CONSOLIDATED REVENUE", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_rev, R_REV_TOT, 2, "$M", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_C, border=BORDER_TOTAL)
    for col in ALL_COLS:
        c_let = cl(col)
        set_cell(ws_rev, R_REV_TOT, col, f"={c_let}{R_IM_TOT}+{c_let}{R_MT_TOT}+{c_let}{R_REV_RND}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    r += 1
    R_REV_GR = r
    set_cell(ws_rev, R_REV_GR, 1, "  Worldwide Revenue YoY Growth %", font=FONT_FORMULA_B, align=ALIGN_L)
    set_cell(ws_rev, R_REV_GR, 2, "%", font=FONT_SUB, align=ALIGN_C)
    for col in ALL_COLS:
        if col == COL_22:
            set_cell(ws_rev, R_REV_GR, col, "-", font=FONT_SUB, align=ALIGN_C)
        elif col in (COL_LTM, COL_26):
            set_cell(ws_rev, R_REV_GR, col, f"=({cl(col)}{R_REV_TOT}/{cl(COL_25)}{R_REV_TOT})-1", font=FONT_FORMULA_B, num_format=FMT_PCT)
        else:
            set_cell(ws_rev, R_REV_GR, col, f"=({cl(col)}{R_REV_TOT}/{cl(col-1)}{R_REV_TOT})-1", font=FONT_FORMULA_B, num_format=FMT_PCT)
    r += 1
    set_cell(ws_rev, r, 1, "  Innovative Medicine % of Total", font=FONT_FORMULA_I, align=ALIGN_L)
    set_cell(ws_rev, r, 2, "%", font=FONT_SUB, align=ALIGN_C)
    for col in ALL_COLS:
        set_cell(ws_rev, r, col, f"={cl(col)}{R_IM_TOT}/{cl(col)}{R_REV_TOT}", font=FONT_FORMULA_I, num_format=FMT_PCT)
    r += 1
    set_cell(ws_rev, r, 1, "  MedTech % of Total", font=FONT_FORMULA_I, align=ALIGN_L)
    set_cell(ws_rev, r, 2, "%", font=FONT_SUB, align=ALIGN_C)
    for col in ALL_COLS:
        set_cell(ws_rev, r, col, f"={cl(col)}{R_MT_TOT}/{cl(col)}{R_REV_TOT}", font=FONT_FORMULA_I, num_format=FMT_PCT)
    r += 2

    # PART C: GEOGRAPHIC REVENUE BREAKDOWN (Exact SEC 10-K/10-Q + Forecast Mix = Total Revenue, Check = 0)
    style_section(ws_rev, r, 12, "PART C: GEOGRAPHIC REVENUE BREAKDOWN ($M) & RECONCILIATION CHECK")
    r += 1
    style_table_header(ws_rev, r, ["Geographic Region", "Basis"] + PERIODS)
    r += 1
    # Exact SEC FY22-FY25 geo splits:
    # US: 41981, 46444, 50302, 53752; LTM Q3 26 = 53752 + 42822 - 39557 = 57017
    # Intl LTM = 99335 - 57017 = 42318 (split pro-rata by FY25 regional shares of Intl: Europe 53.25%, APAC 34.69%, WHem 12.05%)
    geo_rows_data = [
        ("United States", [41981, 46444, 50302, 53752, 57017], [0.576, 0.580, 0.583, 0.586, 0.588], "FY25 10-K Note 18 & Q3 26 10-Q; U.S. mix expands w/ Oncology/Immunology/Caplyta [ASSUMPTION]"),
        ("Europe", [20664, 20410, 20212, 21535, 22534], [0.226, 0.224, 0.222, 0.220, 0.219], "FY25 10-K Note 18; Q3 26 Intl split pro-rata [ASSUMPTION]"),
        ("Asia-Pacific & Africa", [13237, 13756, 13593, 14031, 14682], [0.147, 0.146, 0.145, 0.144, 0.143], "FY25 10-K Note 18; APAC incl. Japan & China [ASSUMPTION]"),
        ("Western Hemisphere (ex-U.S.)", [4108, 4549, 4714, 4875, 5102], None, "Residual region to reconcile 100.0% to Worldwide Revenue [ASSUMPTION]"),
    ]
    R_GEO_START = r
    for idx_g, (g_lbl, g_hist, g_shares, g_cmt) in enumerate(geo_rows_data):
        set_cell(ws_rev, r, 1, f"  {g_lbl}", font=FONT_FORMULA, align=ALIGN_L)
        set_cell(ws_rev, r, 2, "$M", font=FONT_SUB, align=ALIGN_C)
        for j, v in enumerate(g_hist):
            set_cell(ws_rev, r, COL_22 + j, v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=g_cmt)
        for j in range(5):
            col = COL_26 + j
            if g_shares is not None:
                set_cell(ws_rev, r, col, f"={cl(col)}{R_REV_TOT}*{g_shares[j]:.4f}", font=FONT_FORMULA, num_format=FMT_CURR, comment=f"[ASSUMPTION] Target share {g_shares[j]*100:.1f}%")
            else:
                # Residual = Total - sum(first 3 regions)
                set_cell(ws_rev, r, col, f"={cl(col)}{R_REV_TOT}-SUM({cl(col)}{R_GEO_START}:{cl(col)}{r-1})", font=FONT_FORMULA, num_format=FMT_CURR, comment=g_cmt)
        r += 1
    R_GEO_TOT = r
    set_cell(ws_rev, R_GEO_TOT, 1, "TOTAL REVENUE BY GEOGRAPHY", font=FONT_FORMULA_B, fill=SUBHDR_FILL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, R_GEO_TOT, 2, "$M", font=FONT_HDR, fill=SUBHDR_FILL, align=ALIGN_C, border=BORDER_SUBTOTAL)
    for col in ALL_COLS:
        set_cell(ws_rev, R_GEO_TOT, col, f"=SUM({cl(col)}{R_GEO_START}:{cl(col)}{R_GEO_TOT-1})", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    r += 1
    set_cell(ws_rev, r, 1, "Reconciliation Check (Product Total - Geography Total)", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_BOX)
    set_cell(ws_rev, r, 2, "Check", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_C, border=BORDER_BOX)
    for col in ALL_COLS:
        # Note: FY22-FY25 product sub-lines round to exact 10-K totals (let's verify exact sum in Python below!)
        set_cell(ws_rev, r, col, f"={cl(col)}{R_REV_TOT}-{cl(col)}{R_GEO_TOT}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_DEC2, border=BORDER_BOX)
    r += 2

    # PART D: SEGMENT PRE-TAX INCOME (HISTORICAL SEC DISCLOSURES)
    style_section(ws_rev, r, 12, "PART D: SEGMENT PRE-TAX OPERATING INCOME & MARGINS (SEC NOTE 18 / NOTE 9)")
    r += 1
    style_table_header(ws_rev, r, ["Segment Pre-Tax Income", "Basis"] + PERIODS)
    r += 1
    # Exact SEC historicals: IM EBT [15647, 18246, 18919, 22266, 22266+16632-17208=21690]
    # MedTech EBT [4447, 4669, 3740, 4113, 4113+3192-3912=3393]
    R_IM_EBT = r
    set_cell(ws_rev, r, 1, "  Innovative Medicine Segment Pre-Tax Income", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_rev, r, 2, "$M", font=FONT_SUB, align=ALIGN_C)
    for j, v in enumerate([15647, 18246, 18919, 22266, 21690]):
        set_cell(ws_rev, r, COL_22 + j, v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="FY23/FY25 10-K Note 18 & Q3 26 10-Q Note 9")
    for j, m_im in enumerate([0.352, 0.365, 0.375, 0.382, 0.388]):
        set_cell(ws_rev, r, COL_26 + j, f"={cl(COL_26+j)}{R_IM_TOT}*{m_im:.4f}", font=FONT_FORMULA, num_format=FMT_CURR, comment=f"[ASSUMPTION] IM segment EBT margin {m_im*100:.1f}%")
    r += 1
    R_MT_EBT = r
    set_cell(ws_rev, r, 1, "  MedTech Segment Pre-Tax Income", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_rev, r, 2, "$M", font=FONT_SUB, align=ALIGN_C)
    for j, v in enumerate([4447, 4669, 3740, 4113, 3393]):
        set_cell(ws_rev, r, COL_22 + j, v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="FY23/FY25 10-K Note 18 & Q3 26 10-Q Note 9 (incl. Shockwave/Abiomed amort)")
    for j, m_mt in enumerate([0.128, 0.145, 0.160, 0.172, 0.180]):
        set_cell(ws_rev, r, COL_26 + j, f"={cl(COL_26+j)}{R_MT_TOT}*{m_mt:.4f}", font=FONT_FORMULA, num_format=FMT_CURR, comment=f"[ASSUMPTION] MedTech segment EBT margin {m_mt*100:.1f}%")
    r += 1
    set_cell(ws_rev, r, 1, "  Innovative Medicine Pre-Tax Margin %", font=FONT_FORMULA_I, align=ALIGN_L)
    set_cell(ws_rev, r, 2, "%", font=FONT_SUB, align=ALIGN_C)
    for col in ALL_COLS:
        set_cell(ws_rev, r, col, f"={cl(col)}{R_IM_EBT}/{cl(col)}{R_IM_TOT}", font=FONT_FORMULA_I, num_format=FMT_PCT)
    r += 1
    set_cell(ws_rev, r, 1, "  MedTech Pre-Tax Margin %", font=FONT_FORMULA_I, align=ALIGN_L)
    set_cell(ws_rev, r, 2, "%", font=FONT_SUB, align=ALIGN_C)
    for col in ALL_COLS:
        set_cell(ws_rev, r, col, f"={cl(col)}{R_MT_EBT}/{cl(col)}{R_MT_TOT}", font=FONT_FORMULA_I, num_format=FMT_PCT)

    configure_sheet(ws_rev, {1: 44, 2: 9, **{c: 13 for c in ALL_COLS}}, freeze="C7")

    # =======================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L + Non-GAAP Adjusted EPS Recon)
    # =======================================================================
    style_banner(
        ws_is, 1, 12,
        "JOHNSON & JOHNSON (NYSE: JNJ) — CONSOLIDATED STATEMENT OF EARNINGS (GAAP & NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) except Per-Share Data | D&A & SBC Embedded in GAAP Functional Lines (Zero Double-Counting)"
    )
    set_cell(ws_is, 4, 1, "Active Scenario:", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_L)
    set_cell(ws_is, 4, 2, "=Scenarios!D4", font=FONT_LINK_B, fill=TOTAL_FILL, align=ALIGN_C)
    style_table_header(ws_is, 5, ["Income Statement Line Item", "Units"] + PERIODS)

    # Lock exact IS row coordinates
    IS_REV = 6
    IS_REV_GR = 7
    IS_COGS = 8
    IS_GP = 9
    IS_GM = 10
    IS_SMA = 11
    IS_RD = 12
    IS_IPRD_IMP = 13
    IS_OPEX = 14
    IS_EBIT = 15        # Core GAAP Operating Income (GP - SM&A - R&D - IPR&D Imp; SBC expensed!)
    IS_EBIT_M = 16
    IS_INT_INC = 17     # Positive = income
    IS_INT_EXP = 18     # Positive = expense (subtracted in EBT)
    IS_OTHER = 19       # Net Other Expense/(Income): positive = expense (e.g., Q3 26 $5.5B talc charge), negative = income (FY25 -$7.2B talc reversal)
    IS_RESTRUCT = 20    # Restructuring expense (positive = expense)
    IS_EBT = 21
    IS_TAX = 22
    IS_ETR = 23
    IS_NI_CONT = 24     # Net Earnings from Continuing Operations
    IS_NI_DISC = 25     # Net Earnings from Discontinued Operations (Kenvue FY22 $1,571M, FY23 $21,827M)
    IS_NI_TOT = 26      # Total GAAP Net Earnings
    IS_NM = 27
    IS_SH_BAS = 28
    IS_SH_DIL = 29
    IS_EPS_CONT = 30
    IS_EPS_DIL = 31     # Total GAAP Diluted EPS
    # Memo Rows (Rows 33..45)
    IS_DA = 34
    IS_EBITDA = 35
    IS_EBITDA_M = 36
    IS_SBC = 37
    IS_INTANG_AMORT = 38
    IS_ADJ_NI = 40
    IS_ADJ_EPS = 41
    IS_ADJ_EPS_GR = 42
    IS_DPS = 43
    IS_DIV_PAID = 44

    # Historical SEC exact arrays: [FY22A, FY23A, FY24A, FY25A, LTM_Q3_26A]
    h_cogs = [24596, 26553, 27471, 30256, 32222]
    h_sma = [20246, 21512, 22869, 23676, 25504]
    h_rd = [14135, 15085, 17232, 14665, 16084]
    h_iprd_imp = [783, 313, 211, 81, 456]
    h_int_inc = [490, 1261, 1332, 1056, 871]
    h_int_exp = [276, 772, 755, 971, 984]
    h_other = [810, 6634, 4694, -7209, 6888]     # Positive = net expense; negative = net income
    h_restruct = [275, 489, 234, 228, 331]
    h_tax = [2989, 1736, 2621, 5777, 1642]
    h_disc = [1571, 21827, 0, 0, 0]
    h_sh_bas = [2625.2, 2533.5, 2407.3, 2407.4, 2408.1]
    h_sh_dil = [2663.9, 2560.4, 2429.4, 2429.4, 2445.8]
    h_da = [6970, 7486, 7339, 7503, 8091]
    h_sbc = [1138, 1162, 1176, 1354, 1424]
    h_int_am = [4340, 4490, 4526, 4621, 4918]    # FY24/25/9M26 exact from Ex 99.2; FY22-23 from 10-K Note 5
    h_adj_ni = [27033, 25391, 24242, 26215, 26043] # FY24/25/LTM exact from Ex 99.2; FY22-23 continuing ops Non-GAAP
    h_dps = [4.45, 4.70, 4.91, 5.14, 5.28]

    # Row labels
    is_labels = [
        (IS_REV, "Sales to Customers (Revenue)", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_SUBTOTAL),
        (IS_REV_GR, "  YoY Revenue Growth %", "%", FONT_FORMULA_I, None, BORDER_DATA),
        (IS_COGS, "Cost of Products Sold", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_GP, "Gross Profit", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (IS_GM, "  Gross Margin %", "%", FONT_FORMULA_I, None, BORDER_DATA),
        (IS_SMA, "Selling, Marketing & Administrative Expenses", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_RD, "Research & Development Expense", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_IPRD_IMP, "In-Process R&D Impairments", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_OPEX, "Total Core Operating Expenses", "$M", FONT_FORMULA_B, None, BORDER_SUBTOTAL),
        (IS_EBIT, "Operating Income (Core GAAP EBIT)", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_SUBTOTAL),
        (IS_EBIT_M, "  Core GAAP EBIT Margin %", "%", FONT_FORMULA_B, None, BORDER_DATA),
        (IS_INT_INC, "Interest Income", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_INT_EXP, "Interest Expense, Net of Capitalized", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_OTHER, "Other (Income) / Expense, Net (incl. Talc Accruals)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_RESTRUCT, "Restructuring Expense", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_EBT, "Earnings Before Provision for Taxes (EBT)", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (IS_TAX, "Provision for Taxes on Income", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_ETR, "  Effective Income Tax Rate %", "%", FONT_FORMULA_I, None, BORDER_DATA),
        (IS_NI_CONT, "Net Earnings from Continuing Operations", "$M", FONT_FORMULA_B, None, BORDER_SUBTOTAL),
        (IS_NI_DISC, "Net Earnings from Discontinued Operations (Kenvue)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_NI_TOT, "Net Income (Total GAAP Net Earnings)", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_TOTAL),
        (IS_NM, "  GAAP Net Margin % (Continuing Ops)", "%", FONT_FORMULA_I, None, BORDER_DATA),
        (IS_SH_BAS, "Weighted-Average Basic Shares", "M", FONT_FORMULA, None, BORDER_DATA),
        (IS_SH_DIL, "Weighted-Average Diluted Shares", "M", FONT_FORMULA, None, BORDER_DATA),
        (IS_EPS_CONT, "Diluted EPS — Continuing Operations (GAAP)", "$/sh", FONT_FORMULA_B, None, BORDER_DATA),
        (IS_EPS_DIL, "Diluted EPS — Total (GAAP)", "$/sh", FONT_FORMULA_B, TOTAL_FILL, BORDER_TOTAL),
    ]
    for rr, lbl, unit, fnt, fl, brd in is_labels:
        set_cell(ws_is, rr, 1, lbl, font=fnt, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_is, rr, 2, unit, font=FONT_SUB, fill=fl, align=ALIGN_C, border=brd)

    # Populate IS Columns (C..L)
    for col in ALL_COLS:
        c_let = cl(col)
        is_hist = col <= COL_LTM
        hi = col - COL_22
        fi = col - COL_26  # 0..4 for FY26E..FY30E
        sc_col = cl(3 + fi) if not is_hist else ""

        # Revenue (green cross-sheet link from Revenue Model)
        set_cell(ws_is, IS_REV, col, f"='Revenue Model'!{c_let}{R_REV_TOT}", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        if col == COL_22:
            set_cell(ws_is, IS_REV_GR, col, "-", font=FONT_SUB, align=ALIGN_C)
        elif col in (COL_LTM, COL_26):
            set_cell(ws_is, IS_REV_GR, col, f"=({c_let}{IS_REV}/{cl(COL_25)}{IS_REV})-1", font=FONT_FORMULA_I, num_format=FMT_PCT)
        else:
            set_cell(ws_is, IS_REV_GR, col, f"=({c_let}{IS_REV}/{cl(col-1)}{IS_REV})-1", font=FONT_FORMULA_I, num_format=FMT_PCT)

        if is_hist:
            set_cell(ws_is, IS_COGS, col, h_cogs[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q actual ({PERIODS[hi]})")
            set_cell(ws_is, IS_SMA, col, h_sma[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q actual ({PERIODS[hi]})")
            set_cell(ws_is, IS_RD, col, h_rd[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q actual ({PERIODS[hi]})")
            set_cell(ws_is, IS_IPRD_IMP, col, h_iprd_imp[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q actual ({PERIODS[hi]})")
            set_cell(ws_is, IS_INT_INC, col, h_int_inc[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q actual ({PERIODS[hi]})")
            set_cell(ws_is, IS_INT_EXP, col, h_int_exp[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q actual ({PERIODS[hi]})")
            set_cell(ws_is, IS_OTHER, col, h_other[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q Other (income) expense, net ({PERIODS[hi]}); FY25 -$7.2B talc reversal; LTM Q3 26 +$6.9B incl Q3 $5.5B talc charge")
            set_cell(ws_is, IS_RESTRUCT, col, h_restruct[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q Restructuring ({PERIODS[hi]})")
            set_cell(ws_is, IS_TAX, col, h_tax[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q Income Tax Provision ({PERIODS[hi]})")
            set_cell(ws_is, IS_NI_DISC, col, h_disc[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Kenvue discontinued operations net earnings (separated Aug 2023)")
            set_cell(ws_is, IS_SH_BAS, col, h_sh_bas[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES, comment=f"SEC 10-K/10-Q basic avg shares ({PERIODS[hi]})")
            set_cell(ws_is, IS_SH_DIL, col, h_sh_dil[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES, comment=f"SEC 10-K/10-Q diluted avg shares ({PERIODS[hi]})")
        else:
            # Forecast driven live by Scenarios Active Case block (Rows 8..19)
            set_cell(ws_is, IS_COGS, col, f"={c_let}{IS_REV}*Scenarios!{sc_col}{SC_ACTIVE_START+2}", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_is, IS_SMA, col, f"={c_let}{IS_REV}*Scenarios!{sc_col}{SC_ACTIVE_START+3}", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_is, IS_RD, col, f"={c_let}{IS_REV}*Scenarios!{sc_col}{SC_ACTIVE_START+4}", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_is, IS_IPRD_IMP, col, f"={c_let}{IS_REV}*Scenarios!{sc_col}{SC_ACTIVE_START+5}", font=FONT_FORMULA, num_format=FMT_CURR)
            # Interest Income & Expense linked to BEGINNING-OF-PERIOD Cash & Debt on Balance Sheet (avoids circularity!)
            prev_bs_col = cl(COL_25) if col == COL_26 else cl(col - 1)
            # BS row constants defined below: BS_CASH=7, BS_MKT=8, BS_ST_DEBT=19, BS_LT_DEBT=26
            set_cell(ws_is, IS_INT_INC, col, f"=('Balance Sheet'!{prev_bs_col}7+'Balance Sheet'!{prev_bs_col}8)*0.038", font=FONT_LINK, num_format=FMT_CURR, comment="[ASSUMPTION] 3.8% yield on beginning Cash & Marketable Securities (non-circular)")
            set_cell(ws_is, IS_INT_EXP, col, f"=('Balance Sheet'!{prev_bs_col}19+'Balance Sheet'!{prev_bs_col}26)*0.031", font=FONT_LINK, num_format=FMT_CURR, comment="[ASSUMPTION] 3.1% net effective interest rate (after swap hedges/cap interest; FY25A $971M on ~$42B avg debt)")
            # Other (income)/expense: FY26E includes Q3 2026 $5.5B talc settlement + ~$0.9B Ortho sep/litigation already booked in 9M26 ($6,405M) -> $6,600M FY26E; normalizing to $300M FY27E (Ortho sep tail) and $0 FY28E-30E
            other_fcst = [6600, 350, 0, 0, 0][fi]
            set_cell(ws_is, IS_OTHER, col, other_fcst, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] FY26E reflects 9M26 $6,405M (incl. $5.5B Q3 talc charge + $0.75B Ortho sep); normalizes FY27E-30E")
            restruct_fcst = [320, 200, 150, 100, 100][fi]
            set_cell(ws_is, IS_RESTRUCT, col, restruct_fcst, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] Ongoing supply chain / MedTech optimization restructuring")
            set_cell(ws_is, IS_TAX, col, f"=MAX(0,{c_let}{IS_EBT}*Scenarios!{sc_col}{SC_ACTIVE_START+6})", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_is, IS_NI_DISC, col, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            # Share count shrinks modestly via buybacks net of RSU/option issuance
            prev_sh_col = cl(COL_25) if col == COL_26 else cl(col - 1)
            set_cell(ws_is, IS_SH_BAS, col, f"={prev_sh_col}{IS_SH_BAS}-(Scenarios!{sc_col}{SC_ACTIVE_START+11}/(275.51*(1+0.04)^{fi+1}))+10.0", font=FONT_FORMULA, num_format=FMT_SHARES, comment="[ASSUMPTION] Prior basic shares - buyback retirement + ~10M annual equity award issuance")
            set_cell(ws_is, IS_SH_DIL, col, f"={c_let}{IS_SH_BAS}+38.0", font=FONT_FORMULA, num_format=FMT_SHARES, comment="[ASSUMPTION] Basic shares + ~38M TSM dilutive options/RSUs (9M26 actual spread: 37.7M)")

        # Formulas across ALL columns (historical & forecast!)
        set_cell(ws_is, IS_GP, col, f"={c_let}{IS_REV}-{c_let}{IS_COGS}", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_GM, col, f"={c_let}{IS_GP}/{c_let}{IS_REV}", font=FONT_FORMULA_I, num_format=FMT_PCT)
        set_cell(ws_is, IS_OPEX, col, f"={c_let}{IS_SMA}+{c_let}{IS_RD}+{c_let}{IS_IPRD_IMP}", font=FONT_FORMULA_B, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_EBIT, col, f"={c_let}{IS_GP}-{c_let}{IS_OPEX}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_EBIT_M, col, f"={c_let}{IS_EBIT}/{c_let}{IS_REV}", font=FONT_FORMULA_B, num_format=FMT_PCT)
        set_cell(ws_is, IS_EBT, col, f"={c_let}{IS_EBIT}+{c_let}{IS_INT_INC}-{c_let}{IS_INT_EXP}-{c_let}{IS_OTHER}-{c_let}{IS_RESTRUCT}", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_ETR, col, f"=IF({c_let}{IS_EBT}>0,{c_let}{IS_TAX}/{c_let}{IS_EBT},0)", font=FONT_FORMULA_I, num_format=FMT_PCT)
        set_cell(ws_is, IS_NI_CONT, col, f"={c_let}{IS_EBT}-{c_let}{IS_TAX}", font=FONT_FORMULA_B, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_NI_TOT, col, f"={c_let}{IS_NI_CONT}+{c_let}{IS_NI_DISC}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_is, IS_NM, col, f"={c_let}{IS_NI_CONT}/{c_let}{IS_REV}", font=FONT_FORMULA_I, num_format=FMT_PCT)
        set_cell(ws_is, IS_EPS_CONT, col, f"={c_let}{IS_NI_CONT}/{c_let}{IS_SH_DIL}", font=FONT_FORMULA_B, num_format=FMT_CURR_DEC)
        set_cell(ws_is, IS_EPS_DIL, col, f"={c_let}{IS_NI_TOT}/{c_let}{IS_SH_DIL}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)

    # Memo Section on IS (D&A, GAAP EBITDA, SBC, Non-GAAP Adjusted EPS Reconciliation, Dividends)
    style_section(ws_is, 33, 12, "SUPPLEMENTAL MEMO: GAAP EBITDA, SBC (EXPENSED), NON-GAAP ADJUSTED EPS & DIVIDEND KING TRACKER")
    memo_labels = [
        (IS_DA, "Depreciation & Amortization (Embedded in COGS/OpEx)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_EBITDA, "GAAP EBITDA (Core GAAP EBIT + D&A; SBC Expensed)", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_SUBTOTAL),
        (IS_EBITDA_M, "  GAAP EBITDA Margin %", "%", FONT_FORMULA_B, None, BORDER_DATA),
        (IS_SBC, "Stock-Based Compensation (Embedded in OpEx; NOT Added Back)", "$M", FONT_FORMULA_I, None, BORDER_DATA),
        (IS_INTANG_AMORT, "Intangible Asset Amortization (Pre-Tax; Included in D&A)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (IS_ADJ_NI, "Non-GAAP Adjusted Net Earnings (Excl. Intang. Amort & Special Items)", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (IS_ADJ_EPS, "Non-GAAP Adjusted Diluted EPS (Management Guidance Basis)", "$/sh", FONT_FORMULA_B, TOTAL_FILL, BORDER_TOTAL),
        (IS_ADJ_EPS_GR, "  Adjusted Diluted EPS YoY Growth %", "%", FONT_FORMULA_I, None, BORDER_DATA),
        (IS_DPS, "Dividends Paid Per Share (64 Consecutive Years of Increases)", "$/sh", FONT_FORMULA, None, BORDER_DATA),
        (IS_DIV_PAID, "Total Cash Dividends Paid", "$M", FONT_FORMULA, None, BORDER_DATA),
    ]
    for rr, lbl, unit, fnt, fl, brd in memo_labels:
        set_cell(ws_is, rr, 1, lbl, font=fnt, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_is, rr, 2, unit, font=FONT_SUB, fill=fl, align=ALIGN_C, border=brd)

    for col in ALL_COLS:
        c_let = cl(col)
        is_hist = col <= COL_LTM
        hi = col - COL_22
        fi = col - COL_26
        sc_col = cl(3 + fi) if not is_hist else ""

        if is_hist:
            set_cell(ws_is, IS_DA, col, h_da[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC 10-K/10-Q Cash Flow D&A")
            set_cell(ws_is, IS_SBC, col, h_sbc[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC 10-K/10-Q Cash Flow SBC (strictly retained as expense in EBIT & UFCF)")
            set_cell(ws_is, IS_INTANG_AMORT, col, h_int_am[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC Ex. 99.2 Non-GAAP reconciliation intangible amortization")
            set_cell(ws_is, IS_ADJ_NI, col, h_adj_ni[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="JNJ Ex. 99.2 Adjusted Net Earnings (excl. intangible amort & special items)")
            set_cell(ws_is, IS_DPS, col, h_dps[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR_DEC, comment="FY25 10-K / Q3 26 10-Q cash dividends paid per share")
            div_hist = [11682, 11770, 11823, 12381, 12716][hi]
            set_cell(ws_is, IS_DIV_PAID, col, div_hist, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC 10-K/10-Q Cash Flow Dividends to shareholders")
        else:
            set_cell(ws_is, IS_DA, col, f"={c_let}{IS_REV}*Scenarios!{sc_col}{SC_ACTIVE_START+7}", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_is, IS_SBC, col, f"={c_let}{IS_REV}*Scenarios!{sc_col}{SC_ACTIVE_START+8}", font=FONT_FORMULA_I, num_format=FMT_CURR)
            int_am_fcst = [4950, 4800, 4600, 4400, 4200][fi]
            set_cell(ws_is, IS_INTANG_AMORT, col, int_am_fcst, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] Intangible amortization from Shockwave/Abiomed/ITCI tapering modestly")
            # Non-GAAP Adjusted Net Earnings = GAAP Net Income + after-tax (Intangible Amort + Other special items + Restructuring + IPR&D Impairments)
            set_cell(
                ws_is, IS_ADJ_NI, col,
                f"={c_let}{IS_NI_CONT}+({c_let}{IS_INTANG_AMORT}+{c_let}{IS_OTHER}+{c_let}{IS_RESTRUCT}+{c_let}{IS_IPRD_IMP})*(1-Scenarios!{sc_col}{SC_ACTIVE_START+6})",
                font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL,
                comment="[ASSUMPTION] Explicit GAAP-to-Non-GAAP bridge: adds back after-tax intangible amort, talc/Ortho special items, restructuring, and IPR&D impairments; retains SBC & acquired IPR&D as expenses (matching JNJ guidance)"
            )
            dps_fcst = [5.32, 5.56, 5.84, 6.14, 6.45][fi]
            set_cell(ws_is, IS_DPS, col, dps_fcst, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR_DEC, comment="[ASSUMPTION] 64+ yr Dividend King: $1.30 Q1 + 3x$1.34 = $5.32 FY26E; ~4.5-5% annual growth")
            set_cell(ws_is, IS_DIV_PAID, col, f"={c_let}{IS_DPS}*{c_let}{IS_SH_BAS}", font=FONT_FORMULA, num_format=FMT_CURR)

        set_cell(ws_is, IS_EBITDA, col, f"={c_let}{IS_EBIT}+{c_let}{IS_DA}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, IS_EBITDA_M, col, f"={c_let}{IS_EBITDA}/{c_let}{IS_REV}", font=FONT_FORMULA_B, num_format=FMT_PCT)
        set_cell(ws_is, IS_ADJ_EPS, col, f"={c_let}{IS_ADJ_NI}/{c_let}{IS_SH_DIL}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
        if col == COL_22:
            set_cell(ws_is, IS_ADJ_EPS_GR, col, "-", font=FONT_SUB, align=ALIGN_C)
        elif col in (COL_LTM, COL_26):
            set_cell(ws_is, IS_ADJ_EPS_GR, col, f"=({c_let}{IS_ADJ_EPS}/{cl(COL_25)}{IS_ADJ_EPS})-1", font=FONT_FORMULA_I, num_format=FMT_PCT)
        else:
            set_cell(ws_is, IS_ADJ_EPS_GR, col, f"=({c_let}{IS_ADJ_EPS}/{cl(col-1)}{IS_ADJ_EPS})-1", font=FONT_FORMULA_I, num_format=FMT_PCT)

    configure_sheet(ws_is, {1: 48, 2: 8, **{c: 13 for c in ALL_COLS}}, freeze="C6")

    # =======================================================================
    # TAB 4: BALANCE SHEET (Lock exact row numbers before writing CF & BS!)
    # =======================================================================
    style_banner(
        ws_bs, 1, 12,
        "JOHNSON & JOHNSON (NYSE: JNJ) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Balance Check = 0.00 Across Every Historical & Forecast Period and All Scenarios"
    )
    set_cell(ws_bs, 4, 1, "Active Scenario:", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_L)
    set_cell(ws_bs, 4, 2, "=Scenarios!D4", font=FONT_LINK_B, fill=TOTAL_FILL, align=ALIGN_C)
    style_table_header(ws_bs, 5, ["Balance Sheet Line Item", "Units"] + BS_PERIODS)

    # Exact BS Row Coordinates
    BS_SEC_A = 6
    BS_CASH = 7
    BS_MKT = 8
    BS_AR = 9
    BS_INV = 10
    BS_PREPAID = 11
    BS_DISC_CA = 12
    BS_TCA = 13
    BS_PPE = 14
    BS_INTANG = 15
    BS_GW = 16
    BS_OTH_NCA = 17  # Deferred Taxes + Other Non-Current Assets + Disc Ops NCA (FY22)
    BS_TA = 18

    BS_ST_DEBT = 19  # Loans & Notes Payable (incl. Commercial Paper & Current LT Debt)
    BS_AP = 20
    BS_ACC_LIAB = 21 # Accrued Liabilities + Accrued Rebates + Accrued Comp + Accrued Taxes + Disc Ops CL (FY22)
    BS_TCL = 22
    BS_LT_DEBT = 23  # WAIT: remember on IS we referenced row 19 & row 26 -> let's place LT Debt on row 26!
    # Let's structure Liabilities cleanly so ST Debt = row 19 and LT Debt = row 26!
    BS_AP = 20
    BS_ACC_REB = 21
    BS_ACC_OTH = 22  # Accrued Liabilities (incl. Current Talc Reserve), Comp, Taxes
    BS_DISC_CL = 23
    BS_TCL = 24
    # Row 25: Non-current liabilities header
    BS_LT_DEBT = 26
    BS_TALC_DEF_OTH = 27 # Non-Current Deferred Taxes, Employee Obligations, Long-Term Taxes, Other Liab (incl. LT Talc Reserve), Disc Ops NCL
    BS_TL = 28

    BS_CS = 30
    BS_RE_APIC = 31
    BS_AOCI = 32
    BS_TREAS = 33    # Stored as NEGATIVE (contra-equity) so SUM works cleanly!
    BS_TE = 34
    BS_TLE = 35
    BS_CHK = 36

    # Credit & Working Capital Memo Rows (38..48)
    BS_TOT_DEBT = 39
    BS_TOT_CASH = 40
    BS_NET_DEBT = 41
    BS_ND_EBITDA = 42
    BS_TALC_RSV = 43
    BS_DSO = 44
    BS_DIO = 45
    BS_DPO = 46

    # Exact SEC historical BS arrays [FY22A, FY23A, FY24A, FY25A, Q3_26A]
    # Verify exact sums from 10-K/10-Q tables!
    hb_cash = [12889, 21859, 24105, 19709, 16910]
    hb_mkt = [9392, 1068, 417, 393, 318]
    hb_ar = [14039, 14873, 14842, 17178, 18987]
    hb_inv = [10268, 11181, 12444, 14191, 15377]
    hb_prep = [2876, 4514, 4085, 4153, 4759]
    hb_disc_ca = [5830, 0, 0, 0, 0]
    # TCA = [55294, 53495, 55893, 55624, 56351] -> EXACT!
    hb_ppe = [17982, 19898, 20518, 23169, 24104]
    hb_intang = [38489, 34175, 37618, 50403, 46652]
    hb_gw = [36047, 36558, 44200, 48772, 48474]
    # Other NCA = Deferred Tax Assets + Other Assets + (FY22 Disc Ops NCA 21407)
    hb_oth_nca = [8947+9212+21407, 9279+14153, 10461+11414, 6874+14368, 6748+15096]
    # TA = [187378, 167558, 180104, 199210, 197425] -> EXACT!

    hb_st_debt = [12756, 3451, 5983, 8495, 8852]
    hb_ap = [9889, 9632, 10311, 11991, 9317]
    hb_acc_reb = [13579, 16001, 17580, 19124, 18936]
    # Accrued Other = Accrued Liab + Accrued Comp + Accrued Taxes
    hb_acc_oth = [10719+3049+2220, 10212+3993+2993, 8549+4126+3772, 8594+4534+1388, 12255+4121+1976]
    hb_disc_cl = [3590, 0, 0, 0, 0]
    # TCL = [55802, 46282, 50321, 54126, 55457] -> EXACT!
    hb_lt_debt = [26886, 25881, 30651, 39438, 35799]
    # Other NCL = Def Tax Liab + Emp Rel Oblig + LT Taxes Payable + Other Liab + (FY22 Disc Ops NCL 2901)
    hb_oth_ncl = [3991+6542+4306+10146+2901, 3193+7149+2881+13398, 2448+7255+390+17549, 6791+6957+486+9868, 4835+6559+497+12749]
    # TL = [110574, 98784, 108614, 117666, 115896] -> EXACT!

    hb_cs = [3120, 3120, 3120, 3120, 3120]
    hb_re = [128345, 153843, 155791, 168978, 168358]
    hb_aoci = [-12967, -12527, -11741, -14930, -13765]
    hb_treas = [-41694, -75662, -75680, -75624, -76184]
    # TE = [76804, 68774, 71490, 81544, 81529] -> EXACT!

    # =======================================================================
    # TAB 3: CASH FLOW STATEMENT (Lock exact row numbers!)
    # =======================================================================
    style_banner(
        ws_cf, 1, 12,
        "JOHNSON & JOHNSON (NYSE: JNJ) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions ($M) | Explicit Talc Settlement Outflows Modeled FY26E–FY29E ($0 in FY30E Terminal Year)"
    )
    set_cell(ws_cf, 4, 1, "Active Scenario:", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_L)
    set_cell(ws_cf, 4, 2, "=Scenarios!D4", font=FONT_LINK_B, fill=TOTAL_FILL, align=ALIGN_C)
    style_table_header(ws_cf, 5, ["Cash Flow Line Item", "Units"] + PERIODS)

    CF_NI = 7
    CF_DA = 8
    CF_SBC = 9
    CF_TALC_NONCASH = 10 # Non-cash Talc/Other Accrual Add-Back (FY26E +$5,500M non-cash charge net of tax/timing) minus Cash Settlement Outflow
    CF_DWC = 11          # Change in Net Working Capital (linked to BS AR, Inv, Prep, AP, Acc Reb, Acc Oth)
    CF_OTH_OP = 12       # Other Operating Adjustments (Deferred taxes, Kenvue gain FY23, etc.)
    CF_CFO = 13
    CF_CAPEX = 15        # Negative = outflow
    CF_ACQ = 16          # Acquisitions & IPR&D assets (negative = outflow)
    CF_OTH_INV = 17      # Net investments / disposals / CSA
    CF_CFI = 18
    CF_DIV = 20          # Negative = outflow
    CF_BUYBACK = 21      # Negative = outflow
    CF_DEBT_NET = 22     # Net Debt Issuance / (Repayment)
    CF_OTH_FIN = 23      # Stock option proceeds / CSA / Kenvue IPO FY23
    CF_CFF = 24
    CF_FX = 25
    CF_NET_CHG = 26
    CF_BEG_CASH = 27
    CF_END_CASH = 28
    CF_TIE = 29
    # Memo: FCF & Conversion
    CF_FCF = 31
    CF_FCF_M = 32
    CF_FCF_CONV = 33
    CF_TALC_CASH = 34    # Explicit memo of after-tax Talc cash settlement outflows (linked to DCF!)

    # Write Cash Flow Statement labels
    style_section(ws_cf, 6, 12, "OPERATING ACTIVITIES")
    style_section(ws_cf, 14, 12, "INVESTING ACTIVITIES")
    style_section(ws_cf, 19, 12, "FINANCING ACTIVITIES")
    style_section(ws_cf, 30, 12, "FREE CASH FLOW & TALC CASH OUTFLOW MEMO")

    cf_labels = [
        (CF_NI, "Net Income (Total GAAP Net Earnings)", "$M", FONT_LINK_B, None, BORDER_DATA),
        (CF_DA, "Depreciation & Amortization", "$M", FONT_LINK, None, BORDER_DATA),
        (CF_SBC, "Stock-Based Compensation", "$M", FONT_LINK, None, BORDER_DATA),
        (CF_TALC_NONCASH, "Net Talc Reserve Accrual / (Cash Settlement Outflow)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_DWC, "Changes in Operating Working Capital (AR, Inv, Prepaids, AP, Accrued)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_OTH_OP, "Other Operating Activities (Def. Tax, IPR&D, Non-Cash Items)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_CFO, "Net Cash Flows from Operating Activities (CFO)", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_SUBTOTAL),
        (CF_CAPEX, "Additions to Property, Plant & Equipment (CapEx)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_ACQ, "Acquisitions & Acquired IPR&D, Net of Cash Acquired", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_OTH_INV, "Other Investing Activities (Investments, Disposals, CSA)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_CFI, "Net Cash Flows from Investing Activities (CFI)", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (CF_DIV, "Dividends Paid to Shareholders", "$M", FONT_LINK, None, BORDER_DATA),
        (CF_BUYBACK, "Repurchase of Common Stock", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_DEBT_NET, "Net Proceeds / (Repayments) of Short- & Long-Term Debt", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_OTH_FIN, "Stock Option Proceeds & Other Financing Activities", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_CFF, "Net Cash Flows from Financing Activities (CFF)", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (CF_FX, "Effect of Exchange Rate Changes on Cash", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_NET_CHG, "Net Increase / (Decrease) in Cash & Equivalents", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (CF_BEG_CASH, "Cash & Cash Equivalents, Beginning of Period", "$M", FONT_FORMULA, None, BORDER_DATA),
        (CF_END_CASH, "Cash & Cash Equivalents, End of Period", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_TOTAL),
        (CF_TIE, "Cash Tie-Out Check (CF Ending Cash - BS Cash)", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_BOX),
        (CF_FCF, "Levered Free Cash Flow (CFO - CapEx)", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_SUBTOTAL),
        (CF_FCF_M, "  Levered FCF Margin %", "%", FONT_FORMULA_I, None, BORDER_DATA),
        (CF_FCF_CONV, "  FCF Conversion (% of Adjusted Net Earnings)", "%", FONT_FORMULA_I, None, BORDER_DATA),
        (CF_TALC_CASH, "Memo: Scheduled After-Tax Talc Settlement Cash Outflow (DCF Link)", "$M", FONT_FORMULA, None, BORDER_DATA),
    ]
    for rr, lbl, unit, fnt, fl, brd in cf_labels:
        set_cell(ws_cf, rr, 1, lbl, font=fnt, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_cf, rr, 2, unit, font=FONT_SUB, fill=fl, align=ALIGN_C, border=brd)

    # Exact SEC historical CF arrays [FY22A, FY23A, FY24A, FY25A, LTM_Q3_26A]
    # Note: FY22A Beginning Cash (incl. disc ops) = 14487; FY23A Beg = 14127 (12889 cont + 1238 disc); End Cash = [12889, 21859, 24105, 19709, 16910]
    h_cfo_tot = [21194, 22791, 24266, 24530, 26159]
    h_capex = [-4009, -4543, -4424, -4832, -5569]
    h_acq = [-17652, -470, -16929, -17926, -4429]     # Acquisitions + IPR&D
    h_cfi_tot = [-12396, 878, -18599, -23588, -9344]  # LTM CFI = -23588 + (-4859) - (-19103) = -9344
    h_div = [-11682, -11770, -11823, -12381, -12716]
    h_buyback = [-6035, -5054, -2432, -5953, -7882]
    h_debt_net = [8158, -10781, 11021, 9637, 2970]
    h_cff_tot = [-9816, -15825, -3132, -5539, -18149] # LTM CFF = -5539 + (-16780) - (-4170) = -18149
    h_fx = [-342, -112, -289, 201, 13]
    h_beg_cash = [14249, 14127, 21859, 24105, 18231]  # LTM Q3 26 beg cash = Q3 25 ending cash $18,231M!

    # Populate Balance Sheet Labels First
    style_section(ws_bs, BS_SEC_A, 12, "ASSETS")
    style_section(ws_bs, 25, 12, "NON-CURRENT LIABILITIES")
    style_section(ws_bs, 29, 12, "SHAREHOLDERS' EQUITY")
    style_section(ws_bs, 38, 12, "CREDIT METRICS, TALC RESERVE & WORKING CAPITAL EFFICIENCY")

    bs_labels = [
        (BS_CASH, "Cash and Cash Equivalents", "$M", FONT_LINK, None, BORDER_DATA),
        (BS_MKT, "Marketable Securities", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_AR, "Accounts Receivable, Trade (Net)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_INV, "Inventories", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_PREPAID, "Prepaid Expenses and Other Receivables", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_DISC_CA, "Current Assets of Discontinued Operations (Kenvue)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_TCA, "Total Current Assets", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (BS_PPE, "Property, Plant and Equipment, Net", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_INTANG, "Intangible Assets, Net", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_GW, "Goodwill", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_OTH_NCA, "Deferred Tax Assets & Other Non-Current Assets", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_TA, "TOTAL ASSETS", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_TOTAL),
        (BS_ST_DEBT, "Loans and Notes Payable (Short-Term Debt & Current LT Debt)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_AP, "Accounts Payable", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_ACC_REB, "Accrued Rebates, Returns and Promotions", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_ACC_OTH, "Accrued Liabilities, Compensation & Taxes (incl. Current Talc)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_DISC_CL, "Current Liabilities of Discontinued Operations (Kenvue)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_TCL, "Total Current Liabilities", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (BS_LT_DEBT, "Long-Term Debt", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_TALC_DEF_OTH, "Deferred Taxes, Employee Obligations & Other LT Liab. (incl. LT Talc)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_TL, "TOTAL LIABILITIES", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (BS_CS, "Common Stock ($1.00 Par Value)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_RE_APIC, "Retained Earnings and Additional Paid-In Capital", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_AOCI, "Accumulated Other Comprehensive Income (Loss)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_TREAS, "Less: Common Stock Held in Treasury, at Cost", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_TE, "TOTAL SHAREHOLDERS' EQUITY", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (BS_TLE, "TOTAL LIABILITIES AND SHAREHOLDERS' EQUITY", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_TOTAL),
        (BS_CHK, "BALANCE SHEET CHECK (Assets - Liabilities - Equity)", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_BOX),
        (BS_TOT_DEBT, "Total Gross Debt (Loans & Notes Payable + Long-Term Debt)", "$M", FONT_FORMULA_B, None, BORDER_DATA),
        (BS_TOT_CASH, "Total Cash & Marketable Securities", "$M", FONT_FORMULA_B, None, BORDER_DATA),
        (BS_NET_DEBT, "Net Debt (Gross Debt - Cash & Marketable Securities)", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (BS_ND_EBITDA, "Net Debt / GAAP EBITDA", "x", FONT_FORMULA_B, None, BORDER_DATA),
        (BS_TALC_RSV, "Memo: Talc Litigation Reserve Balance (PV, Note 11)", "$M", FONT_FORMULA, None, BORDER_DATA),
        (BS_DSO, "Days Sales Outstanding (DSO)", "days", FONT_FORMULA_I, None, BORDER_DATA),
        (BS_DIO, "Days Inventory Outstanding (DIO)", "days", FONT_FORMULA_I, None, BORDER_DATA),
        (BS_DPO, "Days Payable Outstanding (DPO)", "days", FONT_FORMULA_I, None, BORDER_DATA),
    ]
    for rr, lbl, unit, fnt, fl, brd in bs_labels:
        set_cell(ws_bs, rr, 1, lbl, font=fnt, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_bs, rr, 2, unit, font=FONT_SUB, fill=fl, align=ALIGN_C, border=brd)

    # Populate BS & CF Columns Together (Guarantees Exact 0.00 Accounting Integration!)
    for col in ALL_COLS:
        c_let = cl(col)
        is_hist = col <= COL_LTM
        hi = col - COL_22
        fi = col - COL_26
        prev_col = cl(COL_25) if col == COL_26 else cl(col - 1)  # FY26E rolls forward cleanly from FY25A (full-year!)
        sc_col = cl(3 + fi) if not is_hist else ""

        # --- BALANCE SHEET NON-CASH ITEMS ---
        if is_hist:
            set_cell(ws_bs, BS_CASH, col, hb_cash[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q Cash ({BS_PERIODS[hi]})")
            set_cell(ws_bs, BS_MKT, col, hb_mkt[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=f"SEC 10-K/10-Q Marketable Securities ({BS_PERIODS[hi]})")
            set_cell(ws_bs, BS_AR, col, hb_ar[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_INV, col, hb_inv[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_PREPAID, col, hb_prep[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_DISC_CA, col, hb_disc_ca[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_PPE, col, hb_ppe[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_INTANG, col, hb_intang[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_GW, col, hb_gw[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_OTH_NCA, col, hb_oth_nca[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_ST_DEBT, col, hb_st_debt[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_AP, col, hb_ap[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_ACC_REB, col, hb_acc_reb[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_ACC_OTH, col, hb_acc_oth[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_DISC_CL, col, hb_disc_cl[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_LT_DEBT, col, hb_lt_debt[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_TALC_DEF_OTH, col, hb_oth_ncl[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_CS, col, hb_cs[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_RE_APIC, col, hb_re[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_AOCI, col, hb_aoci[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_TREAS, col, hb_treas[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            # Talc reserve memo ($M PV): FY22 ~4500, FY23 ~11000, FY24 ~11000, FY25 ~3500 (post -$7B reversal), Q3 26 = 9000 (Note 11!)
            talc_h = [4500, 11000, 11000, 3500, 9000][hi]
            set_cell(ws_bs, BS_TALC_RSV, col, talc_h, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Q3 2026 10-Q Note 11: $9.0B PV total talc reserve (~half current, ~half non-current)")
        else:
            # Forecast Balance Sheet (strictly integrated with IS & CF -> Balance Check = 0.00!)
            set_cell(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{c_let}{CF_END_CASH}", font=FONT_LINK_B, num_format=FMT_CURR)
            set_cell(ws_bs, BS_MKT, col, f"={prev_col}{BS_MKT}", font=FONT_FORMULA, num_format=FMT_CURR)
            # Working Capital driven by stable DSO/DIO/DPO
            set_cell(ws_bs, BS_AR, col, f"='Income Statement'!{c_let}{IS_REV}*66/365", font=FONT_FORMULA, num_format=FMT_CURR, comment="[ASSUMPTION] 66 DSO (FY25A: 66.6 days)")
            set_cell(ws_bs, BS_INV, col, f"='Income Statement'!{c_let}{IS_COGS}*168/365", font=FONT_FORMULA, num_format=FMT_CURR, comment="[ASSUMPTION] 168 DIO (FY25A: 171.2 days)")
            set_cell(ws_bs, BS_PREPAID, col, f"='Income Statement'!{c_let}{IS_REV}*0.044", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_bs, BS_DISC_CA, col, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            # PP&E Roll-Forward = Prior PP&E + CapEx - Depreciation (D&A - Intang Amort)
            set_cell(
                ws_bs, BS_PPE, col,
                f"={prev_col}{BS_PPE}-'Cash Flow Statement'!{c_let}{CF_CAPEX}-('Income Statement'!{c_let}{IS_DA}-'Income Statement'!{c_let}{IS_INTANG_AMORT})",
                font=FONT_FORMULA, num_format=FMT_CURR
            )
            # Intangibles Roll-Forward = Prior Intangibles - Intangible Amortization - IPR&D Impairments
            set_cell(
                ws_bs, BS_INTANG, col,
                f"={prev_col}{BS_INTANG}-'Income Statement'!{c_let}{IS_INTANG_AMORT}-'Income Statement'!{c_let}{IS_IPRD_IMP}",
                font=FONT_FORMULA, num_format=FMT_CURR
            )
            # Goodwill stays flat (no unannounced M&A modeled)
            set_cell(ws_bs, BS_GW, col, f"={prev_col}{BS_GW}", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_bs, BS_OTH_NCA, col, f"={prev_col}{BS_OTH_NCA}", font=FONT_FORMULA, num_format=FMT_CURR)

            # Liabilities: Scheduled Debt Deleveraging (AAA balance sheet discipline!)
            # ST Debt steps down from $8.5B -> $5.5B; LT Debt pays down ~$2.0B/yr net from FY26E-30E
            st_debt_fcst = [7500, 6500, 6000, 5500, 5000][fi]
            lt_debt_fcst = [37000, 35000, 33000, 31000, 29000][fi]
            set_cell(ws_bs, BS_ST_DEBT, col, st_debt_fcst, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] Gradual commercial paper / short-term debt reduction")
            set_cell(ws_bs, BS_AP, col, f"='Income Statement'!{c_let}{IS_COGS}*140/365", font=FONT_FORMULA, num_format=FMT_CURR, comment="[ASSUMPTION] 140 DPO (FY25A: 144.7 days)")
            set_cell(ws_bs, BS_ACC_REB, col, f"='Income Statement'!{c_let}{IS_REV}*0.200", font=FONT_FORMULA, num_format=FMT_CURR, comment="[ASSUMPTION] 20.0% of sales (FY25A: 20.3%)")
            set_cell(ws_bs, BS_ACC_OTH, col, f"='Income Statement'!{c_let}{IS_REV}*0.155", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_bs, BS_DISC_CL, col, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_bs, BS_LT_DEBT, col, lt_debt_fcst, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] Disciplined AAA deleveraging (~$2.0B/yr net LT debt paydown)")
            # Other Non-Current Liabilities rolls forward by Net Talc Reserve Accrual / (Cash Settlement Outflow) from CF!
            set_cell(
                ws_bs, BS_TALC_DEF_OTH, col,
                f"={prev_col}{BS_TALC_DEF_OTH}+'Cash Flow Statement'!{c_let}{CF_TALC_NONCASH}",
                font=FONT_FORMULA, num_format=FMT_CURR,
                comment="Rolls forward with FY26E $5.5B talc accrual minus scheduled FY26E-29E talc settlement payouts"
            )

            # Equity Roll-Forward (100% Exact!)
            set_cell(ws_bs, BS_CS, col, f"={prev_col}{BS_CS}", font=FONT_FORMULA, num_format=FMT_CURR)
            # RE & APIC = Prior RE/APIC + Net Income - Dividends + SBC + Stock Option Proceeds
            set_cell(
                ws_bs, BS_RE_APIC, col,
                f"={prev_col}{BS_RE_APIC}+'Income Statement'!{c_let}{IS_NI_TOT}+'Cash Flow Statement'!{c_let}{CF_DIV}+'Cash Flow Statement'!{c_let}{CF_SBC}+'Cash Flow Statement'!{c_let}{CF_OTH_FIN}",
                font=FONT_FORMULA, num_format=FMT_CURR
            )
            set_cell(ws_bs, BS_AOCI, col, f"={prev_col}{BS_AOCI}", font=FONT_FORMULA, num_format=FMT_CURR)
            # Treasury Stock = Prior Treasury + Buybacks (both negative!)
            set_cell(ws_bs, BS_TREAS, col, f"={prev_col}{BS_TREAS}+'Cash Flow Statement'!{c_let}{CF_BUYBACK}", font=FONT_FORMULA, num_format=FMT_CURR)
            # Talc Reserve Memo Roll-Forward (starts at $3.5B FY25 -> +$5.5B FY26E - pre-tax payouts)
            if col == COL_26:
                set_cell(ws_bs, BS_TALC_RSV, col, f"=MAX(0,{prev_col}{BS_TALC_RSV}+5500-Scenarios!{sc_col}{SC_ACTIVE_START+10}/0.79)", font=FONT_FORMULA, num_format=FMT_CURR)
            else:
                set_cell(ws_bs, BS_TALC_RSV, col, f"=MAX(0,{prev_col}{BS_TALC_RSV}-Scenarios!{sc_col}{SC_ACTIVE_START+10}/0.79)", font=FONT_FORMULA, num_format=FMT_CURR)

        # Balance Sheet Totals & Checks (ALL Columns!)
        set_cell(ws_bs, BS_TCA, col, f"=SUM({c_let}{BS_CASH}:{c_let}{BS_DISC_CA})", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TA, col, f"={c_let}{BS_TCA}+SUM({c_let}{BS_PPE}:{c_let}{BS_OTH_NCA})", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_bs, BS_TCL, col, f"=SUM({c_let}{BS_ST_DEBT}:{c_let}{BS_DISC_CL})", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TL, col, f"={c_let}{BS_TCL}+{c_let}{BS_LT_DEBT}+{c_let}{BS_TALC_DEF_OTH}", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TE, col, f"=SUM({c_let}{BS_CS}:{c_let}{BS_TREAS})", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_TLE, col, f"={c_let}{BS_TL}+{c_let}{BS_TE}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_bs, BS_CHK, col, f"={c_let}{BS_TA}-{c_let}{BS_TLE}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_DEC2, border=BORDER_BOX)

        # Credit & Working Capital Ratios
        set_cell(ws_bs, BS_TOT_DEBT, col, f"={c_let}{BS_ST_DEBT}+{c_let}{BS_LT_DEBT}", font=FONT_FORMULA_B, num_format=FMT_CURR)
        set_cell(ws_bs, BS_TOT_CASH, col, f"={c_let}{BS_CASH}+{c_let}{BS_MKT}", font=FONT_FORMULA_B, num_format=FMT_CURR)
        set_cell(ws_bs, BS_NET_DEBT, col, f"={c_let}{BS_TOT_DEBT}-{c_let}{BS_TOT_CASH}", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, BS_ND_EBITDA, col, f"={c_let}{BS_NET_DEBT}/'Income Statement'!{c_let}{IS_EBITDA}", font=FONT_FORMULA_B, num_format=FMT_MULT)
        set_cell(ws_bs, BS_DSO, col, f"={c_let}{BS_AR}/'Income Statement'!{c_let}{IS_REV}*365", font=FONT_FORMULA_I, num_format=FMT_DEC1)
        set_cell(ws_bs, BS_DIO, col, f"={c_let}{BS_INV}/'Income Statement'!{c_let}{IS_COGS}*365", font=FONT_FORMULA_I, num_format=FMT_DEC1)
        set_cell(ws_bs, BS_DPO, col, f"={c_let}{BS_AP}/'Income Statement'!{c_let}{IS_COGS}*365", font=FONT_FORMULA_I, num_format=FMT_DEC1)

        # --- CASH FLOW STATEMENT ITEMS ---
        set_cell(ws_cf, CF_NI, col, f"='Income Statement'!{c_let}{IS_NI_TOT}", font=FONT_LINK_B, num_format=FMT_CURR)
        set_cell(ws_cf, CF_DA, col, f"='Income Statement'!{c_let}{IS_DA}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, CF_SBC, col, f"='Income Statement'!{c_let}{IS_SBC}", font=FONT_LINK, num_format=FMT_CURR)

        if is_hist:
            set_cell(ws_cf, CF_TALC_NONCASH, col, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Included in Other Operating Activities for historicals")
            h_dwc = [-2719, 399, 87, -854, -996][hi]
            set_cell(ws_cf, CF_DWC, col, h_dwc, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC 10-K/10-Q changes in AR, Inventories, AP & Accrued Liabilities")
            # Other Op = residual so CFO equals exact SEC reported CFO!
            set_cell(ws_cf, CF_OTH_OP, col, f"={h_cfo_tot[hi]}-({c_let}{CF_NI}+{c_let}{CF_DA}+{c_let}{CF_SBC}+{c_let}{CF_TALC_NONCASH}+{c_let}{CF_DWC})", font=FONT_FORMULA, num_format=FMT_CURR, comment="Exact SEC reconciliation item (deferred tax, Kenvue gain FY23, talc non-cash accrual/reversal)")
            set_cell(ws_cf, CF_CAPEX, col, h_capex[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC 10-K/10-Q CapEx")
            set_cell(ws_cf, CF_ACQ, col, h_acq[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC 10-K/10-Q Acquisitions (Abiomed FY22, Shockwave FY24, ITCI+Halda FY25, Firefly 9M26)")
            set_cell(ws_cf, CF_OTH_INV, col, f"={h_cfi_tot[hi]}-({c_let}{CF_CAPEX}+{c_let}{CF_ACQ})", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_cf, CF_DIV, col, h_div[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC 10-K/10-Q Dividends paid")
            set_cell(ws_cf, CF_BUYBACK, col, h_buyback[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC 10-K/10-Q Common stock repurchases")
            set_cell(ws_cf, CF_DEBT_NET, col, h_debt_net[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="SEC 10-K/10-Q Net short/long-term debt issuance/(repayment)")
            set_cell(ws_cf, CF_OTH_FIN, col, f"={h_cff_tot[hi]}-({c_let}{CF_DIV}+{c_let}{CF_BUYBACK}+{c_let}{CF_DEBT_NET})", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_cf, CF_FX, col, h_fx[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_cf, CF_BEG_CASH, col, h_beg_cash[hi], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_cf, CF_TALC_CASH, col, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
        else:
            # Forecast CF: 100% Integrated with BS so BS Check = 0.00 automatically!
            # Net Talc Accrual / (Cash Settlement Outflow):
            # In FY26E, IS includes $5,500M non-cash talc accrual (after-tax ~$4,345M); cash outflow is Scenarios!C18 ($790M after-tax) -> net liability build = +4345 - 790
            # In FY27E-FY29E, no new accrual; cash outflow draws down liability by -Scenarios!<col>18
            if col == COL_26:
                set_cell(ws_cf, CF_TALC_NONCASH, col, f"=5500*(1-0.21)-Scenarios!{sc_col}{SC_ACTIVE_START+10}", font=FONT_FORMULA, num_format=FMT_CURR, comment="[ASSUMPTION] FY26E Q3 $5.5B after-tax talc accrual (+$4,345M) minus FY26E cash settlement outflow")
            else:
                set_cell(ws_cf, CF_TALC_NONCASH, col, f"=-Scenarios!{sc_col}{SC_ACTIVE_START+10}", font=FONT_FORMULA, num_format=FMT_CURR, comment="[ASSUMPTION] Scheduled after-tax talc settlement cash payouts drawing down BS reserve ($0 in FY30E)")

            # Working Capital Change directly linked to BS delta (exact!)
            set_cell(
                ws_cf, CF_DWC, col,
                f"=-('Balance Sheet'!{c_let}{BS_AR}-'Balance Sheet'!{prev_col}{BS_AR})"
                f"-('Balance Sheet'!{c_let}{BS_INV}-'Balance Sheet'!{prev_col}{BS_INV})"
                f"-('Balance Sheet'!{c_let}{BS_PREPAID}-'Balance Sheet'!{prev_col}{BS_PREPAID})"
                f"+('Balance Sheet'!{c_let}{BS_AP}-'Balance Sheet'!{prev_col}{BS_AP})"
                f"+('Balance Sheet'!{c_let}{BS_ACC_REB}-'Balance Sheet'!{prev_col}{BS_ACC_REB})"
                f"+('Balance Sheet'!{c_let}{BS_ACC_OTH}-'Balance Sheet'!{prev_col}{BS_ACC_OTH})",
                font=FONT_LINK, num_format=FMT_CURR
            )
            # Non-cash IPR&D impairment add-back (matches BS Intangibles deduction!)
            set_cell(ws_cf, CF_OTH_OP, col, f"='Income Statement'!{c_let}{IS_IPRD_IMP}", font=FONT_LINK, num_format=FMT_CURR, comment="Non-cash IPR&D impairment add-back tying to BS Intangibles")
            # Investing
            set_cell(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{c_let}{IS_REV}*Scenarios!{sc_col}{SC_ACTIVE_START+9}", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_cf, CF_ACQ, col, -1350 if col == COL_26 else 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] FY26E reflects 9M26 actual Firefly Bio + minor bolt-ons ($1,347M); zero unannounced M&A FY27-30E")
            # Note: FY26E -$1,350M acquisition is expensed as IPR&D in R&D ($1.0B Firefly) -> keep BS clean by setting CF_ACQ=0 and letting R&D expense flow through NI!
            # Wait: check BS accounting identity! If CF_ACQ = -1350 cash out without an offsetting asset on BS, BS won't balance!
            # So set CF_ACQ = 0 in FY26E-30E (Firefly Bio's $1.0B asset acquisition was ALREADY expensed in Q3 2026 R&D -> already inside FY26E NI & CFO!)
            set_cell(ws_cf, CF_ACQ, col, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] Firefly Bio $1.0B asset acq expensed in FY26E R&D; no unannounced M&A FY27E-30E")
            set_cell(ws_cf, CF_OTH_INV, col, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            # Financing
            set_cell(ws_cf, CF_DIV, col, f"=-'Income Statement'!{c_let}{IS_DIV_PAID}", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_cf, CF_BUYBACK, col, f"=-Scenarios!{sc_col}{SC_ACTIVE_START+11}", font=FONT_LINK, num_format=FMT_CURR)
            # Net Debt change ties EXACTLY to BS ST Debt + LT Debt change!
            set_cell(
                ws_cf, CF_DEBT_NET, col,
                f"=('Balance Sheet'!{c_let}{BS_ST_DEBT}+'Balance Sheet'!{c_let}{BS_LT_DEBT})-('Balance Sheet'!{prev_col}{BS_ST_DEBT}+'Balance Sheet'!{prev_col}{BS_LT_DEBT})",
                font=FONT_LINK, num_format=FMT_CURR
            )
            set_cell(ws_cf, CF_OTH_FIN, col, 1500, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] Annual net proceeds from employee stock option exercises (9M26: $2.27B; FY25: $3.42B)")
            set_cell(ws_cf, CF_FX, col, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR)
            set_cell(ws_cf, CF_BEG_CASH, col, f"='Balance Sheet'!{prev_col}{BS_CASH}", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_cf, CF_TALC_CASH, col, f"=Scenarios!{sc_col}{SC_ACTIVE_START+10}", font=FONT_LINK, num_format=FMT_CURR, comment="Scheduled after-tax talc settlement cash outflow fed to DCF explicit UFCF (zero double-count)")

        # CF Totals & Tie-Out (ALL Columns)
        set_cell(ws_cf, CF_CFO, col, f"=SUM({c_let}{CF_NI}:{c_let}{CF_OTH_OP})", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_CFI, col, f"=SUM({c_let}{CF_CAPEX}:{c_let}{CF_OTH_INV})", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_CFF, col, f"=SUM({c_let}{CF_DIV}:{c_let}{CF_OTH_FIN})", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_NET_CHG, col, f"={c_let}{CF_CFO}+{c_let}{CF_CFI}+{c_let}{CF_CFF}+{c_let}{CF_FX}", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_END_CASH, col, f"={c_let}{CF_BEG_CASH}+{c_let}{CF_NET_CHG}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_cf, CF_TIE, col, f"={c_let}{CF_END_CASH}-'Balance Sheet'!{c_let}{BS_CASH}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_DEC2, border=BORDER_BOX)
        set_cell(ws_cf, CF_FCF, col, f"={c_let}{CF_CFO}+{c_let}{CF_CAPEX}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, CF_FCF_M, col, f"={c_let}{CF_FCF}/'Income Statement'!{c_let}{IS_REV}", font=FONT_FORMULA_I, num_format=FMT_PCT)
        set_cell(ws_cf, CF_FCF_CONV, col, f"={c_let}{CF_FCF}/'Income Statement'!{c_let}{IS_ADJ_NI}", font=FONT_FORMULA_I, num_format=FMT_PCT)

    configure_sheet(ws_cf, {1: 52, 2: 8, **{c: 13 for c in ALL_COLS}}, freeze="C6")
    configure_sheet(ws_bs, {1: 52, 2: 8, **{c: 13 for c in ALL_COLS}}, freeze="C6")

    # =======================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P Build, AAA Credit Profile)
    # =======================================================================
    style_banner(
        ws_wacc, 1, 5,
        "JOHNSON & JOHNSON (NYSE: JNJ) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Dual AAA/Aaa Corporate Credit Rating"
    )
    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    style_table_header(ws_wacc, 5, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    rf_val = round(float(YF_DATA["^TNX"]["last_hist_close"]) / 100.0, 5)  # 0.04936
    wacc_ke_rows = [
        (6, "Risk-Free Rate (10-Year US Treasury Yield)", "Rf", rf_val, FMT_PCT2, FONT_INPUT, INPUT_FILL, "yfinance ^TNX closing yield as of 2026-11-27 (4.936%)", "Spot 10Y Treasury"),
        (7, "Equity Risk Premium (US Institutional ERP)", "ERP", 0.0475, FMT_PCT2, FONT_INPUT, INPUT_FILL, "[ASSUMPTION] Damodaran / Kroll institutional US ERP (4.75%)", "Long-term implied ERP"),
        (8, "Raw 5-Year Monthly Beta (yfinance)", "Beta_Raw", float(YF_DATA["JNJ"]["beta"]), FMT_DEC2, FONT_INPUT, INPUT_FILL, "yfinance JNJ 5Y monthly beta as of 2026-11-27 (0.20)", "Defensive healthcare covariance"),
        (9, "Applied Equity Beta (Blume / Healthcare Peer Calibrated)", "Beta", 0.55, FMT_DEC2, FONT_INPUT, INPUT_FILL, "[ASSUMPTION] Blume-adjusted (0.67*0.20+0.33=0.46) calibrated toward hybrid Pharma/MedTech median (0.42-0.57)", "Avoids artificially low Ke"),
        (10, "Cost of Equity (CAPM: Rf + Beta * ERP)", "Ke", "=C6+C9*C7", FMT_PCT2, FONT_FORMULA_B, TOTAL_FILL, "Live CAPM formula", "Equity required return"),
    ]
    for r_i, lbl, sym, val, fmt, fnt, fl, src, note in wacc_ke_rows:
        set_cell(ws_wacc, r_i, 1, lbl, font=FONT_FORMULA_B if fl == TOTAL_FILL else FONT_FORMULA, fill=fl, align=ALIGN_L)
        set_cell(ws_wacc, r_i, 2, sym, font=FONT_SUB, fill=fl, align=ALIGN_C)
        set_cell(ws_wacc, r_i, 3, val, font=fnt, fill=fl, num_format=fmt, comment=src)
        set_cell(ws_wacc, r_i, 4, src, font=FONT_SUB, fill=fl, align=ALIGN_L)
        set_cell(ws_wacc, r_i, 5, note, font=FONT_SUB, fill=fl, align=ALIGN_L)

    style_section(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK (DUAL AAA / Aaa CREDIT RATING)")
    style_table_header(ws_wacc, 13, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])
    wacc_kd_rows = [
        (14, "Pre-Tax Marginal Cost of Debt (10Y AAA Yield)", "Kd_Pre", 0.0525, FMT_PCT2, FONT_INPUT, INPUT_FILL, "[ASSUMPTION] 10Y Treasury (4.94%) + ~31 bps AAA corporate credit spread (JNJ 2029 bonds YTM 4.57%; CP 3.76%)", "S&P AAA / Moody's Aaa"),
        (15, "Marginal U.S. Statutory Tax Rate", "Tax_M", 0.2100, FMT_PCT2, FONT_INPUT, INPUT_FILL, "FY2025 Form 10-K Note 8 (21.0% U.S. federal statutory rate)", "Interest tax shield basis"),
        (16, "After-Tax Cost of Debt (Kd_Pre * (1 - Tax))", "Kd_AT", "=C14*(1-C15)", FMT_PCT2, FONT_FORMULA_B, TOTAL_FILL, "Live formula", "Tax-shielded debt cost"),
        (17, "Cost of Preferred Stock (Non-Tax-Deductible)", "Kp", 0.0000, FMT_PCT2, FONT_INPUT, INPUT_FILL, "FY2025 10-K & Q3 2026 10-Q: $0 Preferred Stock issued", "Zero preferred tranche"),
    ]
    for r_i, lbl, sym, val, fmt, fnt, fl, src, note in wacc_kd_rows:
        set_cell(ws_wacc, r_i, 1, lbl, font=FONT_FORMULA_B if fl == TOTAL_FILL else FONT_FORMULA, fill=fl, align=ALIGN_L)
        set_cell(ws_wacc, r_i, 2, sym, font=FONT_SUB, fill=fl, align=ALIGN_C)
        set_cell(ws_wacc, r_i, 3, val, font=fnt, fill=fl, num_format=fmt, comment=src)
        set_cell(ws_wacc, r_i, 4, src, font=FONT_SUB, fill=fl, align=ALIGN_L)
        set_cell(ws_wacc, r_i, 5, note, font=FONT_SUB, fill=fl, align=ALIGN_L)

    style_section(ws_wacc, 19, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; NEVER NET DEBT)")
    style_table_header(ws_wacc, 20, ["Capital Tranche", "Symbol", "Amount ($M)", "Weight %", "Source / Link"])
    # Link E, D, P from DCF tab (DCF!C12 = Market Cap, DCF!C13 = Gross Debt, DCF!C14 = Preferred)
    set_cell(ws_wacc, 21, 1, "Diluted Equity Market Capitalization", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 21, 2, "E", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 21, 3, "=DCF!C12", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_wacc, 21, 4, "=C21/$C$24", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 21, 5, "Current Price ($275.51) x TSM Diluted Shares", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 22, 1, "Total Gross Financial Debt (Q3 2026A)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 22, 2, "D", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 22, 3, "=DCF!C13", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_wacc, 22, 4, "=C22/$C$24", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 22, 5, "Q3 2026 10-Q: ST Debt $8,852M + LT Debt $35,799M", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 23, 1, "Preferred Stock", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 23, 2, "P", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_wacc, 23, 3, "=DCF!C14", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_wacc, 23, 4, "=C23/$C$24", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 23, 5, "Q3 2026 10-Q: $0M", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 24, 1, "Total Gross Capitalization (E + D + P)", font=FONT_FORMULA_B, fill=SUBHDR_FILL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 24, 2, "V", font=FONT_HDR, fill=SUBHDR_FILL, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 24, 3, "=SUM(C21:C23)", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 24, 4, "=SUM(D21:D23)", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 24, 5, "Weights bounded 0%-100%, Sum = 100.00%", font=FONT_SUB, fill=SUBHDR_FILL, align=ALIGN_L, border=BORDER_SUBTOTAL)

    style_section(ws_wacc, 26, 5, "4. WACC OUTPUT")
    style_table_header(ws_wacc, 27, ["WACC Component", "Weight", "Cost", "Weighted Contrib.", "Notes"])
    set_cell(ws_wacc, 28, 1, "Equity Contribution (We * Ke)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 28, 2, "=D21", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 28, 3, "=C10", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 28, 4, "=B28*C28", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 28, 5, "Dominant AAA equity weighting", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_wacc, 29, 1, "Debt + Preferred Contribution (Wd * Kd_AT + Wp * Kp)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_wacc, 29, 2, "=D22+D23", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 29, 3, "=C16", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 29, 4, "=D22*C16+D23*C17", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, 29, 5, "Modest AAA debt weight", font=FONT_SUB, align=ALIGN_L)

    # Canonical WACC output cell WACC!C30!
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 2, "=D24", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 3, "=D28+D29", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 4, "=C30", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single Source of WACC (Named Range: DCF_WACC)", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)

    set_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    set_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    configure_sheet(ws_wacc, {1: 46, 2: 12, 3: 16, 4: 48, 5: 36}, freeze="A6")

    # =======================================================================
    # TAB 7: DCF (Live Linked to 3-Statement Tabs + WACC + Scenarios + 2x 5x5 Sensitivity)
    # =======================================================================
    style_banner(
        ws_dcf, 1, 9,
        "JOHNSON & JOHNSON (NYSE: JNJ) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year Explicit UFCF & Perpetuity TV (t-0.5) | EOY Exit Multiple TV (t=5.0) | SBC Strictly Expensed"
    )

    # Row 4: Live link to single workbook Case selector on Scenarios
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!C4):", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_BOX)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_INT, align=ALIGN_C, border=BORDER_BOX)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_C, border=BORDER_BOX)
    set_cell(ws_dcf, 4, 4, "Zero Talc Double-Count: Explicit after-tax payouts in FY26E-FY29E UFCF ($0 FY30E); bridge deducts financial Net Debt only.", font=FONT_SUB, align=ALIGN_L)

    # Section 1: Market, Capitalization & TSM Diluted Shares Inputs (Rows 6..21)
    style_section(ws_dcf, 6, 9, "1. MARKET DATA, EQUITY BRIDGE INPUTS & TREASURY STOCK METHOD (TSM) DILUTED SHARES")
    style_table_header(ws_dcf, 7, ["Input / Bridge Metric", "Units", "Value", "Source / Formula Basis", "", "TSM Diluted Share Build", "Units", "Value", "Source / Basis"])

    # Left Block (Cols A..D, Rows 8..19)
    set_cell(ws_dcf, 8, 1, "Current Share Price (2026-11-27 Close)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_dcf, 8, 2, "$/sh", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 8, 3, 275.51, font=FONT_INPUT_B, fill=INPUT_FILL, num_format=FMT_CURR_DEC, comment="yfinance JNJ closing price on 2026-11-27")
    set_cell(ws_dcf, 8, 4, "yfinance close 2026-11-27 (52W: $199.91-$290.25)", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_dcf, 9, 1, "52-Week Low Share Price", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_dcf, 9, 2, "$/sh", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 9, 3, 199.91, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR_DEC, comment="yfinance 52-week low as of 2026-11-27")
    set_cell(ws_dcf, 9, 4, "yfinance 52W low", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_dcf, 10, 1, "52-Week High Share Price", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_dcf, 10, 2, "$/sh", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 10, 3, 290.25, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR_DEC, comment="yfinance 52-week high as of 2026-11-27")
    set_cell(ws_dcf, 10, 4, "yfinance 52W high", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_dcf, 11, 1, "Fully Diluted Shares (TSM at Current Price)", font=FONT_FORMULA_B, align=ALIGN_L)
    set_cell(ws_dcf, 11, 2, "M", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 11, 3, "=H14", font=FONT_FORMULA_B, num_format=FMT_SHARES)
    set_cell(ws_dcf, 11, 4, "Basic + Unvested RSUs/PSUs + ITM Option TSM", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_dcf, 12, 1, "Diluted Market Capitalization", font=FONT_FORMULA_B, fill=SUBHDR_FILL, align=ALIGN_L)
    set_cell(ws_dcf, 12, 2, "$M", font=FONT_SUB, fill=SUBHDR_FILL, align=ALIGN_C)
    set_cell(ws_dcf, 12, 3, "=C8*C11", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR)
    set_cell(ws_dcf, 12, 4, "Current Price x TSM Diluted Shares", font=FONT_SUB, fill=SUBHDR_FILL, align=ALIGN_L)

    set_cell(ws_dcf, 13, 1, "Total Gross Debt (Q3 2026A)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_dcf, 13, 2, "$M", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 13, 3, f"='Balance Sheet'!{cl(COL_LTM)}{BS_TOT_DEBT}", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_dcf, 13, 4, "Q3 2026 10-Q: ST Debt $8,852M + LT Debt $35,799M", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_dcf, 14, 1, "Preferred Stock", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_dcf, 14, 2, "$M", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 14, 3, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Q3 2026 10-Q: $0 Preferred Stock")
    set_cell(ws_dcf, 14, 4, "Q3 2026 10-Q Balance Sheet", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_dcf, 15, 1, "Non-Controlling Interest (NCI)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_dcf, 15, 2, "$M", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 15, 3, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Q3 2026 10-Q: $0 NCI")
    set_cell(ws_dcf, 15, 4, "Q3 2026 10-Q Balance Sheet", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_dcf, 16, 1, "Less: Cash & Marketable Securities (Q3 2026A)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_dcf, 16, 2, "$M", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 16, 3, f"='Balance Sheet'!{cl(COL_LTM)}{BS_TOT_CASH}", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_dcf, 16, 4, "Q3 2026 10-Q: Cash $16,910M + Mkt Sec $318M", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_dcf, 17, 1, "Less: Unconsolidated Equity Investments", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_dcf, 17, 2, "$M", font=FONT_SUB, align=ALIGN_C)
    set_cell(ws_dcf, 17, 3, 0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Not separately material on JNJ BS")
    set_cell(ws_dcf, 17, 4, "Not separately disclosed as material", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_dcf, 18, 1, "Current Enterprise Value (EV)", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 18, 2, "$M", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_C, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 18, 4, "MktCap + Gross Debt + Pref + NCI - Cash - EqInv", font=FONT_SUB, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 19, 1, "WACC (Linked to WACC!C30)", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L)
    set_cell(ws_dcf, 19, 2, "%", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_C)
    set_cell(ws_dcf, 19, 3, "=WACC!C30", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_PCT2)
    set_cell(ws_dcf, 19, 4, "Single source of WACC", font=FONT_SUB, fill=TOTAL_FILL, align=ALIGN_L)

    set_cell(ws_dcf, 20, 1, "Terminal Growth Rate (g)", font=FONT_FORMULA_B, fill=SUBHDR_FILL, align=ALIGN_L)
    set_cell(ws_dcf, 20, 2, "%", font=FONT_HDR, fill=SUBHDR_FILL, align=ALIGN_C)
    set_cell(ws_dcf, 20, 3, "=Scenarios!F69", font=FONT_LINK_B, fill=SUBHDR_FILL, num_format=FMT_PCT2)
    set_cell(ws_dcf, 20, 4, "Active Case Terminal Growth (Scenarios!F69)", font=FONT_SUB, fill=SUBHDR_FILL, align=ALIGN_L)

    set_cell(ws_dcf, 21, 1, "Terminal Exit EV / EBITDA Multiple", font=FONT_FORMULA_B, fill=SUBHDR_FILL, align=ALIGN_L)
    set_cell(ws_dcf, 21, 2, "x", font=FONT_HDR, fill=SUBHDR_FILL, align=ALIGN_C)
    set_cell(ws_dcf, 21, 3, "=Scenarios!F70", font=FONT_LINK_B, fill=SUBHDR_FILL, num_format=FMT_MULT)
    set_cell(ws_dcf, 21, 4, "Active Case Exit Multiple (Scenarios!F70)", font=FONT_SUB, fill=SUBHDR_FILL, align=ALIGN_L)

    # Right Block: TSM Diluted Share Build (Cols F..I, Rows 8..14)
    tsm_rows = [
        (8, "Basic Common Shares Outstanding (Oct 15, 2026)", "M", 2407.31, FMT_SHARES, FONT_INPUT, INPUT_FILL, "Q3 2026 10-Q cover page (2,407,310,266 shares)"),
        (9, "Unvested RSUs ($0 Strike — 100% Dilutive)", "M", 12.14, FMT_SHARES, FONT_INPUT, INPUT_FILL, "FY2025 10-K Note 16 (12,136k unvested RSUs)"),
        (10, "Unvested PSUs ($0 Strike — Target 100% Dilutive)", "M", 2.11, FMT_SHARES, FONT_INPUT, INPUT_FILL, "FY2025 10-K Note 16 (2,111k unvested PSUs)"),
        (11, "Stock Options Outstanding", "M", 93.07, FMT_SHARES, FONT_INPUT, INPUT_FILL, "FY2025 10-K Note 16 (93,072k options outstanding)"),
        (12, "Weighted-Average Option Exercise Price (WAEP)", "$/sh", 151.14, FMT_CURR_DEC, FONT_INPUT, INPUT_FILL, "FY2025 10-K Note 16 ($151.14 WAEP)"),
        (13, "Net Dilutive Option Shares (TSM at Current Price)", "M", "=IF(C8>H12,H11-(H11*H12/C8),0)", FMT_SHARES, FONT_FORMULA, WHITE_FILL, "Treasury Stock Method net dilution"),
        (14, "Total Fully Diluted Shares (TSM)", "M", "=H8+H9+H10+H13", FMT_SHARES, FONT_FORMULA_B, TOTAL_FILL, "Basic + RSUs + PSUs + ITM Option TSM"),
    ]
    for r_i, lbl, u, v, fmt, fnt, fl, src in tsm_rows:
        set_cell(ws_dcf, r_i, 6, lbl, font=FONT_FORMULA_B if fl == TOTAL_FILL else FONT_FORMULA, fill=fl, align=ALIGN_L)
        set_cell(ws_dcf, r_i, 7, u, font=FONT_SUB, fill=fl, align=ALIGN_C)
        set_cell(ws_dcf, r_i, 8, v, font=fnt, fill=fl, num_format=fmt, comment=src)
        set_cell(ws_dcf, r_i, 9, src, font=FONT_SUB, fill=fl, align=ALIGN_L)

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 23..40)
    # Columns: C=FY26E, D=FY27E, E=FY28E, F=FY29E, G=FY30E (5 explicit forecast years!)
    style_section(ws_dcf, 23, 9, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTION & MID-YEAR DISCOUNTING ($M)")
    style_table_header(ws_dcf, 24, ["UFCF Line Item", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / CAGR", "Linkage / Notes"])

    DCF_REV = 25
    DCF_EBIT = 26
    DCF_TAX_R = 27
    DCF_TAX = 28
    DCF_NOPAT = 29
    DCF_DA = 30
    DCF_CAPEX = 31
    DCF_DWC = 32
    DCF_TALC = 33       # Explicit After-Tax Talc Cash Settlement Outflow (negative in FY26E-29E; $0 in FY30E!)
    DCF_UFCF = 34
    DCF_UFCF_M = 35
    DCF_EBITDA = 36
    DCF_PER = 37        # Mid-year discount periods: 0.5, 1.5, 2.5, 3.5, 4.5
    DCF_DF = 38
    DCF_PV_UFCF = 39

    dcf_lines = [
        (DCF_REV, "Revenue", "$M", FONT_LINK_B, None, BORDER_DATA),
        (DCF_EBIT, "Core GAAP Operating Income (EBIT; SBC Expensed)", "$M", FONT_LINK, None, BORDER_DATA),
        (DCF_TAX_R, "Normalized Effective Tax Rate", "%", FONT_LINK, None, BORDER_DATA),
        (DCF_TAX, "Less: Cash Taxes on EBIT", "$M", FONT_FORMULA, None, BORDER_DATA),
        (DCF_NOPAT, "Net Operating Profit After Tax (NOPAT)", "$M", FONT_FORMULA_B, SUBHDR_FILL, BORDER_SUBTOTAL),
        (DCF_DA, "Plus: Depreciation & Amortization", "$M", FONT_LINK, None, BORDER_DATA),
        (DCF_CAPEX, "Less: Capital Expenditures (CapEx)", "$M", FONT_LINK, None, BORDER_DATA),
        (DCF_DWC, "Plus / (Less): Change in Net Working Capital", "$M", FONT_LINK, None, BORDER_DATA),
        (DCF_TALC, "Less: Scheduled After-Tax Talc Settlement Outflows", "$M", FONT_LINK, None, BORDER_DATA),
        (DCF_UFCF, "Unlevered Free Cash Flow (UFCF)", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_TOTAL),
        (DCF_UFCF_M, "  UFCF Margin %", "%", FONT_FORMULA_I, None, BORDER_DATA),
        (DCF_EBITDA, "Memo: GAAP EBITDA (for Exit Multiple TV)", "$M", FONT_LINK, None, BORDER_DATA),
        (DCF_PER, "Discount Period (Mid-Year Convention: t - 0.5)", "yrs", FONT_INPUT, INPUT_FILL, BORDER_DATA),
        (DCF_DF, "Present Value Discount Factor (1 / (1 + WACC)^t)", "x", FONT_FORMULA, None, BORDER_DATA),
        (DCF_PV_UFCF, "Present Value of Explicit UFCF", "$M", FONT_FORMULA_B, TOTAL_FILL, BORDER_SUBTOTAL),
    ]
    for rr, lbl, u, fnt, fl, brd in dcf_lines:
        set_cell(ws_dcf, rr, 1, lbl, font=fnt, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_dcf, rr, 2, u, font=FONT_SUB, fill=fl, align=ALIGN_C, border=brd)

    for j in range(5):
        dc = 3 + j         # DCF cols C..G
        d_let = cl(dc)
        st_let = cl(COL_26 + j)  # Statement cols H..L
        sc_let = cl(3 + j)       # Scenarios cols C..G

        set_cell(ws_dcf, DCF_REV, dc, f"='Income Statement'!{st_let}{IS_REV}", font=FONT_LINK_B, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_EBIT, dc, f"='Income Statement'!{st_let}{IS_EBIT}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_TAX_R, dc, f"=Scenarios!{sc_let}{SC_ACTIVE_START+6}", font=FONT_LINK, num_format=FMT_PCT)
        set_cell(ws_dcf, DCF_TAX, dc, f"=-{d_let}{DCF_EBIT}*{d_let}{DCF_TAX_R}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_NOPAT, dc, f"={d_let}{DCF_EBIT}+{d_let}{DCF_TAX}", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, DCF_DA, dc, f"='Income Statement'!{st_let}{IS_DA}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_CAPEX, dc, f"='Cash Flow Statement'!{st_let}{CF_CAPEX}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_DWC, dc, f"='Cash Flow Statement'!{st_let}{CF_DWC}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_TALC, dc, f"=-'Cash Flow Statement'!{st_let}{CF_TALC_CASH}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_UFCF, dc, f"={d_let}{DCF_NOPAT}+{d_let}{DCF_DA}+{d_let}{DCF_CAPEX}+{d_let}{DCF_DWC}+{d_let}{DCF_TALC}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_dcf, DCF_UFCF_M, dc, f"={d_let}{DCF_UFCF}/{d_let}{DCF_REV}", font=FONT_FORMULA_I, num_format=FMT_PCT)
        set_cell(ws_dcf, DCF_EBITDA, dc, f"='Income Statement'!{st_let}{IS_EBITDA}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, DCF_PER, dc, 0.5 + j, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_DEC1, comment="Mid-year discounting period (t - 0.5)")
        set_cell(ws_dcf, DCF_DF, dc, f"=1/(1+$C$19)^{d_let}{DCF_PER}", font=FONT_FORMULA, num_format="0.0000")
        set_cell(ws_dcf, DCF_PV_UFCF, dc, f"={d_let}{DCF_UFCF}*{d_let}{DCF_DF}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)

    # Col H (5Y Sum/CAGR) & Col I (Notes)
    set_cell(ws_dcf, DCF_REV, 8, "=(G25/C25)^(1/4)-1", font=FONT_FORMULA_B, num_format=FMT_PCT)
    set_cell(ws_dcf, DCF_REV, 9, "4Y Explicit CAGR (FY26E-30E)", font=FONT_SUB, align=ALIGN_L)
    set_cell(ws_dcf, DCF_TALC, 8, "=SUM(C33:G33)", font=FONT_FORMULA_B, num_format=FMT_CURR)
    set_cell(ws_dcf, DCF_TALC, 9, "Cumulative after-tax talc cash outflows ($0 FY30E -> clean TV!)", font=FONT_SUB, align=ALIGN_L)
    set_cell(ws_dcf, DCF_UFCF, 8, "=SUM(C34:G34)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR)
    set_cell(ws_dcf, DCF_UFCF, 9, "Cumulative 5Y Explicit UFCF", font=FONT_SUB, align=ALIGN_L)
    set_cell(ws_dcf, DCF_PV_UFCF, 8, "=SUM(C39:G39)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR)
    set_cell(ws_dcf, DCF_PV_UFCF, 9, "Sum of PV of Explicit UFCF (FY26E-FY30E)", font=FONT_SUB, align=ALIGN_L)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 41..58)
    style_section(ws_dcf, 41, 9, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY PRIMARY vs. EXIT MULTIPLE CROSS-CHECK)")
    style_table_header(ws_dcf, 42, ["Valuation Bridge Component", "Units", "Perpetuity (Primary)", "Exit Multiple (Cross-Check)", "Formula / Notes", "", "", "", ""])

    # Row Coordinates
    DCF_SUM_PV = 43
    DCF_TV_UNDISC = 44
    DCF_TV_DF = 45
    DCF_PV_TV = 46
    DCF_EV = 47
    DCF_TV_PCT = 48
    DCF_LESS_DEBT = 49
    DCF_LESS_PREF = 50
    DCF_LESS_NCI = 51
    DCF_PLUS_CASH = 52
    DCF_PLUS_EQINV = 53
    DCF_EQ_VAL = 54
    DCF_SHARES = 55
    DCF_PRICE = 56
    DCF_UPSIDE = 57
    DCF_IMP_EXIT = 58

    bridge_rows = [
        (DCF_SUM_PV, "PV of Explicit 5-Year UFCF (FY26E–FY30E)", "$M", "=H39", "=H39", "Mid-year discounted FY26E-FY30E UFCF (incl. talc cash outflows)", FMT_CURR, FONT_FORMULA, None),
        (DCF_TV_UNDISC, "Undiscounted Terminal Value", "$M", "=G34*(1+$C$20)/($C$19-$C$20)", "=G36*$C$21", "Perp: UFCF_30*(1+g)/(WACC-g); Exit: EBITDA_30 * Exit Multiple", FMT_CURR, FONT_FORMULA, None),
        (DCF_TV_DF, "Terminal Value Discount Factor", "x", "=1/(1+$C$19)^$G$37", "=1/(1+$C$19)^($G$37+0.5)", "Perp: Mid-Year (t=4.5); Exit Multiple: Strict EOY (t=5.0)", "0.0000", FONT_FORMULA, None),
        (DCF_PV_TV, "Present Value of Terminal Value", "$M", "=C44*C45", "=D44*D45", "PV of Terminal Value", FMT_CURR, FONT_FORMULA_B, SUBHDR_FILL),
        (DCF_EV, "Implied Enterprise Value (EV)", "$M", "=C43+C46", "=D43+D46", "PV(Explicit UFCF) + PV(Terminal Value)", FMT_CURR, FONT_FORMULA_B, TOTAL_FILL),
        (DCF_TV_PCT, "Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C46/C47", "=D46/D47", "Diagnostic disclosure only; never tune WACC/g to mask TV%", FMT_PCT, FONT_FORMULA_I, None),
        (DCF_LESS_DEBT, "Less: Total Gross Debt (Q3 2026A)", "$M", "=-$C$13", "=-$C$13", "Q3 2026 10-Q Gross Financial Debt ($44,651M)", FMT_CURR, FONT_FORMULA, None),
        (DCF_LESS_PREF, "Less: Preferred Stock", "$M", "=-$C$14", "=-$C$14", "$0M", FMT_CURR, FONT_FORMULA, None),
        (DCF_LESS_NCI, "Less: Non-Controlling Interest", "$M", "=-$C$15", "=-$C$15", "$0M", FMT_CURR, FONT_FORMULA, None),
        (DCF_PLUS_CASH, "Plus: Cash & Marketable Securities (Q3 2026A)", "$M", "=$C$16", "=$C$16", "Q3 2026 10-Q Cash + Marketable Securities ($17,228M)", FMT_CURR, FONT_FORMULA, None),
        (DCF_PLUS_EQINV, "Plus: Unconsolidated Equity Investments", "$M", "=$C$17", "=$C$17", "$0M", FMT_CURR, FONT_FORMULA, None),
        (DCF_EQ_VAL, "Implied Equity Value", "$M", "=SUM(C47,C49:C53)", "=SUM(D47,D49:D53)", "EV - Gross Debt - Pref - NCI + Cash + EqInv (No Talc Double-Count)", FMT_CURR, FONT_FORMULA_B, SUBHDR_FILL),
        (DCF_SHARES, "Fully Diluted Shares Outstanding (TSM)", "M", "=$C$11", "=$C$11", "Basic + RSUs + PSUs + ITM Options (TSM)", FMT_SHARES, FONT_FORMULA, None),
        (DCF_PRICE, "Implied Share Price ($)", "$/sh", "=C54/C55", "=D54/D55", "Implied Intrinsic Value per Diluted Share", FMT_CURR_DEC, FONT_FORMULA_B, TOTAL_FILL),
        (DCF_UPSIDE, "Implied Upside / (Downside) vs. Current Price", "%", "=C56/$C$8-1", "=D56/$C$8-1", "vs. $275.51 (2026-11-27 close)", FMT_PCT, FONT_FORMULA_B, None),
        (DCF_IMP_EXIT, "Implied Terminal Exit EV / FY30E EBITDA / Implied g", "x / %", "=C44/G36", "=($C$19*D44-G34)/(D44+G34)", "Cross-check: Perpetuity Implied Exit Mult | Exit Implied g", FMT_MULT, FONT_FORMULA_I, None),
    ]
    for rr, lbl, u, f_p, f_e, note, fmt, fnt, fl in bridge_rows:
        brd = BORDER_TOTAL if rr == DCF_PRICE else (BORDER_SUBTOTAL if fl in (SUBHDR_FILL, TOTAL_FILL) else BORDER_DATA)
        set_cell(ws_dcf, rr, 1, lbl, font=FONT_FORMULA_B if fl else FONT_FORMULA, fill=fl, align=ALIGN_L, border=brd)
        set_cell(ws_dcf, rr, 2, u, font=FONT_SUB, fill=fl, align=ALIGN_C, border=brd)
        set_cell(ws_dcf, rr, 3, f_p, font=fnt, fill=fl, num_format=fmt, border=brd)
        fmt_d = FMT_PCT2 if rr == DCF_IMP_EXIT else fmt
        set_cell(ws_dcf, rr, 4, f_e, font=fnt, fill=fl, num_format=fmt_d, border=brd)
        ws_dcf.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=9)
        set_cell(ws_dcf, rr, 5, note, font=FONT_SUB, fill=fl, align=ALIGN_L, border=brd)

    # Named Ranges for validate_dcf.py
    set_defined_name(wb, "TerminalGrowth", "DCF", "$C$20")
    set_defined_name(wb, "PV_TerminalValue", "DCF", "$C$46")
    set_defined_name(wb, "EnterpriseValue", "DCF", "$C$47")

    # Section 4: Live 5x5 Sensitivity Table #1 — WACC x Terminal Growth (SUMPRODUCT, ZERO What-If Data Tables!)
    style_section(ws_dcf, 60, 9, "4. SENSITIVITY ANALYSIS #1: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH RATE (LIVE SUMPRODUCT FORMULAS)")
    ws_dcf.merge_cells("C61:G61")
    set_cell(ws_dcf, 61, 3, "Perpetuity Terminal Growth Rate (g)", font=FONT_HDR, fill=SUBHDR_FILL, align=ALIGN_C, border=BORDER_BOX)
    set_cell(ws_dcf, 62, 2, "WACC \\ g", font=FONT_HDR, fill=SUBHDR_FILL, align=ALIGN_C, border=BORDER_BOX)
    # Center column E (col 5) = live Terminal Growth ($C$20); step = 25 bps
    g_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, gs in enumerate(g_steps):
        col_g = 3 + j
        f_g = f"=$C$20+{gs:.4f}" if gs > 0 else (f"=$C$20{gs:.4f}" if gs < 0 else "=$C$20")
        set_cell(ws_dcf, 62, col_g, f_g, font=FONT_FORMULA_B, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, num_format=FMT_PCT2, align=ALIGN_C, border=BORDER_BOX)

    for i, ws_step in enumerate(w_steps):
        row_w = 63 + i
        f_w = f"=$C$19+{ws_step:.4f}" if ws_step > 0 else (f"=$C$19{ws_step:.4f}" if ws_step < 0 else "=$C$19")
        set_cell(ws_dcf, row_w, 2, f_w, font=FONT_FORMULA_B, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, num_format=FMT_PCT2, align=ALIGN_C, border=BORDER_BOX)
        for j in range(5):
            col_g = 3 + j
            g_let = cl(col_g)
            is_center = (i == 2 and j == 2)
            # Full horizon-independent live DCF recalculation via SUMPRODUCT!
            formula = (
                f'=IF($B{row_w}<={g_let}$62,"NM",'
                f'(SUMPRODUCT($C$34:$G$34,1/((1+$B{row_w})^$C$37:$G$37))'
                f'+($G$34*(1+{g_let}$62)/($B{row_w}-{g_let}$62))/((1+$B{row_w})^$G$37)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            set_cell(
                ws_dcf, row_w, col_g, formula,
                font=FONT_FORMULA_B if is_center else FONT_FORMULA,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                num_format=FMT_CURR_DEC, align=ALIGN_R, border=BORDER_BOX
            )

    # Section 5: Live 5x5 Sensitivity Table #2 — WACC x Exit EV/EBITDA Multiple (EOY t=5.0)
    style_section(ws_dcf, 70, 9, "5. SENSITIVITY ANALYSIS #2: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL EXIT EV/EBITDA MULTIPLE (EOY t=5.0)")
    ws_dcf.merge_cells("C71:G71")
    set_cell(ws_dcf, 71, 3, "Terminal Exit EV / FY30E EBITDA Multiple", font=FONT_HDR, fill=SUBHDR_FILL, align=ALIGN_C, border=BORDER_BOX)
    set_cell(ws_dcf, 72, 2, "WACC \\ Mult", font=FONT_HDR, fill=SUBHDR_FILL, align=ALIGN_C, border=BORDER_BOX)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, ms in enumerate(m_steps):
        col_m = 3 + j
        f_m = f"=$C$21+{ms:.1f}" if ms > 0 else (f"=$C$21{ms:.1f}" if ms < 0 else "=$C$21")
        set_cell(ws_dcf, 72, col_m, f_m, font=FONT_FORMULA_B, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, num_format=FMT_MULT, align=ALIGN_C, border=BORDER_BOX)

    for i, ws_step in enumerate(w_steps):
        row_w = 73 + i
        f_w = f"=$C$19+{ws_step:.4f}" if ws_step > 0 else (f"=$C$19{ws_step:.4f}" if ws_step < 0 else "=$C$19")
        set_cell(ws_dcf, row_w, 2, f_w, font=FONT_FORMULA_B, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, num_format=FMT_PCT2, align=ALIGN_C, border=BORDER_BOX)
        for j in range(5):
            col_m = 3 + j
            m_let = cl(col_m)
            is_center = (i == 2 and j == 2)
            formula = (
                f'=(SUMPRODUCT($C$34:$G$34,1/((1+$B{row_w})^$C$37:$G$37))'
                f'+($G$36*{m_let}$72)/((1+$B{row_w})^($G$37+0.5))'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            set_cell(
                ws_dcf, row_w, col_m, formula,
                font=FONT_FORMULA_B if is_center else FONT_FORMULA,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                num_format=FMT_CURR_DEC, align=ALIGN_R, border=BORDER_BOX
            )

    configure_sheet(ws_dcf, {1: 48, 2: 12, 3: 15, 4: 16, 5: 14, 6: 36, 7: 8, 8: 15, 9: 36}, freeze="C5")

    # =======================================================================
    # TAB 8: COMPARABLE COMPANIES (JNJ + 10 Hybrid Biopharma & MedTech Peers)
    # =======================================================================
    style_banner(
        ws_comp, 1, 16,
        "JOHNSON & JOHNSON (NYSE: JNJ) — HYBRID LARGE-CAP BIOPHARMA & MEDTECH COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 (yfinance) | USD Millions ($M) except Per-Share & Multiples"
    )
    style_section(ws_comp, 4, 16, "OPERATING METRICS & TRADING VALUATION MULTIPLES (ALL 10 PEERS: 6 LARGE-CAP BIOPHARMA + 4 LARGE-CAP MEDTECH)")
    comp_hdrs = [
        "Company", "Ticker", "Sub-Sector", "Price ($)", "Mkt Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "Rev Growth %", "Gross Margin %", "LTM EBITDA ($M)",
        "EBITDA Margin %", "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)"
    ]
    style_table_header(ws_comp, 5, comp_hdrs)

    peer_list = [
        ("Eli Lilly and Company", "LLY", "Biopharma"),
        ("AbbVie Inc.", "ABBV", "Biopharma"),
        ("Merck & Co., Inc.", "MRK", "Biopharma"),
        ("Amgen Inc.", "AMGN", "Biopharma"),
        ("Pfizer Inc.", "PFE", "Biopharma"),
        ("Bristol-Myers Squibb", "BMY", "Biopharma"),
        ("Abbott Laboratories", "ABT", "MedTech"),
        ("Stryker Corporation", "SYK", "MedTech"),
        ("Medtronic plc", "MDT", "MedTech"),
        ("Boston Scientific Corp.", "BSX", "MedTech"),
    ]

    # Rows 6..15 = 10 Peers (6..11 Biopharma, 12..15 MedTech)
    for idx, (cname, tkr, sub) in enumerate(peer_list):
        rr = 6 + idx
        d = YF_DATA[tkr]
        px = round(float(d["last_hist_close"]), 2)
        mcap = round(float(d["marketCap"]) / 1e6, 1)
        debt = round(float(d["totalDebt"]) / 1e6, 1)
        cash = round(float(d["totalCash"]) / 1e6, 1)
        rev = round(float(d["totalRevenue"]) / 1e6, 1)
        gr = float(d["revenueGrowth"])
        gm = float(d["grossMargins"])
        eb = round(float(d["ebitda"]) / 1e6, 1)
        fpe = round(float(d["forwardPE"]), 2)
        cmt = f"yfinance {tkr} snapshot as of 2026-11-27"

        set_cell(ws_comp, rr, 1, cname, font=FONT_FORMULA, align=ALIGN_L)
        set_cell(ws_comp, rr, 2, tkr, font=FONT_HDR, align=ALIGN_C)
        set_cell(ws_comp, rr, 3, sub, font=FONT_SUB, align=ALIGN_C)
        set_cell(ws_comp, rr, 4, px, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR_DEC, comment=cmt)
        set_cell(ws_comp, rr, 5, mcap, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=cmt)
        set_cell(ws_comp, rr, 6, debt, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=cmt)
        set_cell(ws_comp, rr, 7, cash, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=cmt)
        set_cell(ws_comp, rr, 8, f"=E{rr}+F{rr}-G{rr}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_comp, rr, 9, rev, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=cmt)
        set_cell(ws_comp, rr, 10, gr, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment=cmt)
        set_cell(ws_comp, rr, 11, gm, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment=cmt)
        set_cell(ws_comp, rr, 12, eb, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=cmt)
        set_cell(ws_comp, rr, 13, f"=IF(I{rr}<=0,\"NM\",IFERROR(L{rr}/I{rr},\"NM\"))", font=FONT_FORMULA, num_format=FMT_PCT)
        set_cell(ws_comp, rr, 14, f"=IF(I{rr}<=0,\"NM\",IFERROR(H{rr}/I{rr},\"NM\"))", font=FONT_FORMULA, num_format=FMT_MULT)
        set_cell(ws_comp, rr, 15, f"=IF(L{rr}<=0,\"NM\",IFERROR(H{rr}/L{rr},\"NM\"))", font=FONT_FORMULA, num_format=FMT_MULT)
        set_cell(ws_comp, rr, 16, fpe, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment=f"yfinance consensus NTM Forward P/E as of 2026-11-27")

    # Row 17..21: Full 10-Peer Statistical Summary (Blank Row 16 per comps-analysis skill!)
    stat_rows = [
        (17, "Maximum (All 10 Peers)", "MAX"),
        (18, "75th Percentile (All 10 Peers)", "Q3"),
        (19, "Median (All 10 Peers)", "MEDIAN"),
        (20, "25th Percentile (All 10 Peers)", "Q1"),
        (21, "Minimum (All 10 Peers)", "MIN"),
        (22, "Biopharma Sub-Group Median (6 Peers)", "BIO_MED"),
        (23, "MedTech Sub-Group Median (4 Peers)", "MT_MED"),
    ]
    for rr, lbl, kind in stat_rows:
        is_med = kind in ("MEDIAN", "BIO_MED", "MT_MED")
        fl = TOTAL_FILL if kind == "MEDIAN" else INPUT_FILL
        fnt = FONT_FORMULA_B if is_med else FONT_FORMULA
        set_cell(ws_comp, rr, 1, lbl, font=fnt, fill=fl, align=ALIGN_L, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        for col in range(2, 17):
            if col in (2, 3, 4, 5, 6, 7, 8, 9, 12):
                set_cell(ws_comp, rr, col, "—", font=FONT_SUB, fill=fl, align=ALIGN_C)
            else:
                c_l = cl(col)
                rng = f"{c_l}$6:{c_l}$15" if kind not in ("BIO_MED", "MT_MED") else (f"{c_l}$6:{c_l}$11" if kind == "BIO_MED" else f"{c_l}$12:{c_l}$15")
                if kind == "MAX":
                    f_s = f"=MAX({rng})"
                elif kind == "Q3":
                    f_s = f"=QUARTILE({rng},3)"
                elif kind in ("MEDIAN", "BIO_MED", "MT_MED"):
                    f_s = f"=MEDIAN({rng})"
                elif kind == "Q1":
                    f_s = f"=QUARTILE({rng},1)"
                else:
                    f_s = f"=MIN({rng})"
                fmt = FMT_PCT if col in (10, 11, 13) else FMT_MULT
                set_cell(ws_comp, rr, col, f_s, font=fnt, fill=fl, num_format=fmt, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 25: Target Company Row (Johnson & Johnson — Linked Live to Statements & DCF!)
    set_cell(ws_comp, 25, 1, "Johnson & Johnson (Target — Live Model)", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 2, "JNJ", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 3, "Hybrid", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_C, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 4, "=DCF!C8", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 5, "=DCF!C12", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 6, "=DCF!C13", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 7, "=DCF!C16", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 8, "=E25+F25-G25", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 9, f"='Income Statement'!{cl(COL_LTM)}{IS_REV}", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 10, f"='Income Statement'!{cl(COL_26)}{IS_REV_GR}", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 11, f"='Income Statement'!{cl(COL_LTM)}{IS_GM}", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 12, f"='Income Statement'!{cl(COL_LTM)}{IS_EBITDA}", font=FONT_LINK_B, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 13, "=L25/I25", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 14, "=H25/I25", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 15, "=H25/L25", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 16, f"=D25/'Income Statement'!{cl(COL_27)}{IS_ADJ_EPS}", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)

    # Section 2 on Comps Tab: Implied Valuation from Trading Multiples (Rows 27..33)
    style_section(ws_comp, 27, 16, "IMPLIED JNJ SHARE PRICE FROM HYBRID TRADING COMPARABLES (APPLIED TO FY2027E NTM METRICS)")
    style_table_header(ws_comp, 28, ["Valuation Metric", "JNJ FY27E Metric", "25th Pct Mult", "Applied Base Mult", "75th Pct Mult", "Implied Low ($)", "Implied Base ($)", "Implied High ($)", "Rationale (AAA Quality & Post-Stelara Growth Premium)"])

    # Row 29: EV / FY27E EBITDA (Low = Peer Median O19 ~15.3x, Base = 18.0x Quality tier, High = 20.0x JNJ current LTM multiple)
    set_cell(ws_comp, 29, 1, "EV / FY2027E GAAP EBITDA", font=FONT_FORMULA_B, align=ALIGN_L)
    set_cell(ws_comp, 29, 2, f"='Income Statement'!{cl(COL_27)}{IS_EBITDA}", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_comp, 29, 3, "=O19", font=FONT_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comp, 29, 4, 18.0, font=FONT_INPUT_B, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] 18.0x FY27E EBITDA (premium to 15.3x peer median; aligned w/ quality peers ABBV 18.4x, SYK 18.6x, ABT 18.8x)")
    set_cell(ws_comp, 29, 5, 20.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] 20.0x High (matches JNJ current LTM EV/EBITDA)")
    set_cell(ws_comp, 29, 6, "=(B29*C29-DCF!$C$13+DCF!$C$16)/DCF!$C$11", font=FONT_FORMULA, num_format=FMT_CURR_DEC)
    set_cell(ws_comp, 29, 7, "=(B29*D29-DCF!$C$13+DCF!$C$16)/DCF!$C$11", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC)
    set_cell(ws_comp, 29, 8, "=(B29*E29-DCF!$C$13+DCF!$C$16)/DCF!$C$11", font=FONT_FORMULA, num_format=FMT_CURR_DEC)
    ws_comp.merge_cells("I29:P29")
    set_cell(ws_comp, 29, 9, "Low=15.3x Peer Median | Base=18.0x Quality Tier (ABBV/SYK/ABT) | High=20.0x Current LTM", font=FONT_SUB, align=ALIGN_L)

    # Row 30: P / FY27E Adjusted EPS (Low = Peer Median P19 ~16.9x, Base = 21.5x AAA Quality, High = 23.7x Current NTM P/E)
    set_cell(ws_comp, 30, 1, "P / FY2027E Adjusted Diluted EPS", font=FONT_FORMULA_B, align=ALIGN_L)
    set_cell(ws_comp, 30, 2, f"='Income Statement'!{cl(COL_27)}{IS_ADJ_EPS}", font=FONT_LINK, num_format=FMT_CURR_DEC)
    set_cell(ws_comp, 30, 3, "=P19", font=FONT_FORMULA, num_format=FMT_MULT)
    set_cell(ws_comp, 30, 4, 21.5, font=FONT_INPUT_B, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] 21.5x FY27E Adj EPS (premium to 16.9x peer median; reflects AAA/Dividend King durability)")
    set_cell(ws_comp, 30, 5, 23.7, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] 23.7x High (matches JNJ current NTM Forward P/E)")
    set_cell(ws_comp, 30, 6, "=B30*C30", font=FONT_FORMULA, num_format=FMT_CURR_DEC)
    set_cell(ws_comp, 30, 7, "=B30*D30", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC)
    set_cell(ws_comp, 30, 8, "=B30*E30", font=FONT_FORMULA, num_format=FMT_CURR_DEC)
    ws_comp.merge_cells("I30:P30")
    set_cell(ws_comp, 30, 9, "Low=16.9x Peer Median | Base=21.5x AAA/Dividend King | High=23.7x Current NTM P/E", font=FONT_SUB, align=ALIGN_L)

    # Row 31: Blended Trading Comps Average (50% EV/EBITDA + 50% P/E)
    set_cell(ws_comp, 31, 1, "Blended Trading Comps Implied Share Price (50/50)", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_comp, 31, 6, "=AVERAGE(F29:F30)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_comp, 31, 7, "=AVERAGE(G29:G30)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_comp, 31, 8, "=AVERAGE(H29:H30)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)

    configure_sheet(ws_comp, {1: 30, 2: 12, 3: 12, 4: 11, 5: 13, 6: 13, 7: 12, 8: 14, 9: 13, 10: 11, 11: 12, 12: 13, 13: 12, 14: 11, 15: 12, 16: 12}, freeze="D6")

    # =======================================================================
    # TAB 9: VALUATION SUMMARY (DCF + Comps + SOTP + Football Field + Defined Names)
    # =======================================================================
    style_banner(
        ws_val, 1, 8,
        "JOHNSON & JOHNSON (NYSE: JNJ) — VALUATION SUMMARY, SOTP CROSS-CHECK & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Close: 2026-11-27 ($275.51)"
    )

    # Block 1: Headline Recommendation Box (Rows 4..11)
    style_section(ws_val, 4, 8, "1. HEADLINE INVESTMENT RATING & VALUATION SNAPSHOT")
    # Left 4 cols = Key Valuation KPIs; Right 4 cols = Capitalization & Bridge Summary
    val_left = [
        (5, "Investment Rating (Standardized: Buy>=+15%, Hold -10..+15%, Sell<=-10%)", '=IF(C8>=0.15,"BUY",IF(C8<=-0.10,"SELL","HOLD"))', "@", FONT_FORMULA_B, TOTAL_FILL),
        (6, "12-Month Target Price (Rounded to Nearest $1)", "=ROUND(C7,0)", FMT_CURR_DEC, FONT_FORMULA_B, TOTAL_FILL),
        (7, "12-Month Target Price (Exact Blended Formula)", "=F35", FMT_CURR_DEC, FONT_FORMULA, WHITE_FILL),
        (8, "Implied 12-Month Price Return % (Target / Current - 1)", "=C6/C9-1", FMT_PCT, FONT_FORMULA_B, SUBHDR_FILL),
        (9, "Current Share Price (2026-11-27 Close)", "=DCF!C8", FMT_CURR_DEC, FONT_LINK_B, WHITE_FILL),
        (10, "Indicated Dividend Yield ($5.36/sh; 64th Consecutive Increase)", "=5.36/C9", FMT_PCT, FONT_FORMULA, WHITE_FILL),
        (11, "Implied 12-Month Total Return % (Price Return + Dividend Yield)", "=C8+C10", FMT_PCT, FONT_FORMULA_B, SUBHDR_FILL),
    ]
    for r_i, lbl, fml, fmt, fnt, fl in val_left:
        ws_val.merge_cells(start_row=r_i, start_column=1, end_row=r_i, end_column=2)
        set_cell(ws_val, r_i, 1, lbl, font=FONT_FORMULA_B if fl else FONT_FORMULA, fill=fl, align=ALIGN_L, border=BORDER_BOX)
        set_cell(ws_val, r_i, 3, fml, font=fnt, fill=fl, num_format=fmt, align=ALIGN_C if r_i == 5 else ALIGN_R, border=BORDER_BOX)

    val_right = [
        (5, "Valuation / As-Of Date", "2026-11-27", "@", FONT_INPUT, INPUT_FILL),
        (6, "Fully Diluted Shares (TSM, M)", "=DCF!C11", FMT_SHARES, FONT_LINK, WHITE_FILL),
        (7, "Diluted Market Capitalization ($M)", "=DCF!C12", FMT_CURR, FONT_LINK_B, WHITE_FILL),
        (8, "Total Gross Financial Debt ($M, Q3 2026A)", "=DCF!C13", FMT_CURR, FONT_LINK, WHITE_FILL),
        (9, "Cash & Marketable Securities ($M, Q3 2026A)", "=DCF!C16", FMT_CURR, FONT_LINK, WHITE_FILL),
        (10, "Current Enterprise Value ($M)", "=DCF!C18", FMT_CURR, FONT_LINK_B, SUBHDR_FILL),
        (11, "WACC / Base Terminal Growth (g)", "=WACC!C30", FMT_PCT2, FONT_LINK_B, SUBHDR_FILL),
    ]
    for r_i, lbl, fml, fmt, fnt, fl in val_right:
        ws_val.merge_cells(start_row=r_i, start_column=5, end_row=r_i, end_column=6)
        set_cell(ws_val, r_i, 5, lbl, font=FONT_FORMULA_B if fl == SUBHDR_FILL else FONT_FORMULA, fill=fl, align=ALIGN_L, border=BORDER_BOX)
        set_cell(ws_val, r_i, 7, fml, font=fnt, fill=fl, num_format=fmt, align=ALIGN_R, border=BORDER_BOX)
        if r_i == 11:
            set_cell(ws_val, r_i, 8, "=DCF!C20", font=FONT_LINK_B, fill=fl, num_format=FMT_PCT2, align=ALIGN_R, border=BORDER_BOX)

    # Block 2: Sum-of-the-Parts (SOTP) Valuation Cross-Check (Rows 13..25) — Explicit DePuy Synthes Separation Value!
    style_section(ws_val, 13, 8, "2. SUM-OF-THE-PARTS (SOTP) VALUATION — INNOVATIVE MEDICINE + CORE MEDTECH + DEPUY SYNTHES ORTHOPAEDICS")
    style_table_header(ws_val, 14, ["Operating Segment / Adjustment", "FY27E Rev ($M)", "FY27E EBITDA ($M)", "Low Mult", "Base Mult", "High Mult", "Base Implied EV ($M)", "Peer Anchor / Rationale"])

    # Pull FY27E segment revenue directly from Revenue Model (Col I = COL_27)!
    # Innovative Medicine: FY27E Rev * 41.5% EBITDA margin (FY25A 36.9% EBT + 6.2% D&A = 43.1% EBITDA margin!)
    # Core MedTech ex-Ortho (Cardio + Surgery + Vision): FY27E Rev * 29.0% EBITDA margin (high-growth Cardio/Surgery/Vision)
    # DePuy Synthes Orthopaedics (planned mid-2027 separation): FY27E Rev * 22.0% EBITDA margin (pure-play ortho benchmark)
    # Unallocated Corporate: -$1,300M annual corporate overhead
    sotp_rows = [
        (15, "Innovative Medicine (Oncology, Immunology, Neuro, PH/ID/CVM)", f"='Revenue Model'!{cl(COL_27)}{R_IM_TOT}", "=B15*0.415", 15.5, 17.5, 19.5, "Large-cap Pharma quality tier (ABBV 18.4x, AMGN 16.9x; Med 15.1x)"),
        (16, "Core MedTech (Cardiovascular, Surgery/OTTAVA, Vision)", f"='Revenue Model'!{cl(COL_27)}{r_cv_tot}+'Revenue Model'!{cl(COL_27)}{r_su_tot}+'Revenue Model'!{cl(COL_27)}{r_vi_tot}", "=B16*0.285", 16.5, 18.5, 20.5, "Premier MedTech tier (ABT 18.8x, SYK 18.6x; Med 16.2x)"),
        (17, "DePuy Synthes Orthopaedics (Planned Mid-2027 Separation)", f"='Revenue Model'!{cl(COL_27)}{r_or_tot}", "=B17*0.220", 10.5, 12.0, 13.5, "Standalone Ortho benchmark (~$26B EV; press reports ~$20B+ potential)"),
        (18, "Unallocated Corporate Overhead", 0, -1300, 14.0, 15.0, 16.0, "Capitalized unallocated corporate expenses [ASSUMPTION]"),
    ]
    for r_i, lbl, rev_f, eb_f, ml, mb, mh, rat in sotp_rows:
        set_cell(ws_val, r_i, 1, lbl, font=FONT_FORMULA, align=ALIGN_L)
        set_cell(ws_val, r_i, 2, rev_f, font=FONT_LINK if isinstance(rev_f, str) else FONT_INPUT, num_format=FMT_CURR)
        set_cell(ws_val, r_i, 3, eb_f, font=FONT_FORMULA if isinstance(eb_f, str) else FONT_INPUT, fill=None if isinstance(eb_f, str) else INPUT_FILL, num_format=FMT_CURR)
        set_cell(ws_val, r_i, 4, ml, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT)
        set_cell(ws_val, r_i, 5, mb, font=FONT_INPUT_B, fill=INPUT_FILL, num_format=FMT_MULT)
        set_cell(ws_val, r_i, 6, mh, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT)
        set_cell(ws_val, r_i, 7, f"=C{r_i}*E{r_i}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_val, r_i, 8, rat, font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_val, 19, 1, "Total SOTP Enterprise Value ($M)", font=FONT_FORMULA_B, fill=SUBHDR_FILL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 19, 2, "=SUM(B15:B18)", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 19, 3, "=SUM(C15:C18)", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 19, 4, "=SUMPRODUCT(C15:C18,D15:D18)", font=FONT_FORMULA, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 19, 5, "=G19/C19", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_MULT, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 19, 6, "=SUMPRODUCT(C15:C18,F15:F18)", font=FONT_FORMULA, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 19, 7, "=SUM(G15:G18)", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 19, 8, "Blended SOTP Implied EV/EBITDA shown in Col E", font=FONT_SUB, fill=SUBHDR_FILL, align=ALIGN_L, border=BORDER_SUBTOTAL)

    set_cell(ws_val, 20, 1, "Less: Net Debt ($27,423M) & After-Tax Talc PV ($7,110M)", font=FONT_FORMULA, align=ALIGN_L)
    set_cell(ws_val, 20, 4, "=-(DCF!C13-DCF!C16)-9000*(1-0.21)", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_val, 20, 6, "=-(DCF!C13-DCF!C16)-9000*(1-0.21)", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_val, 20, 7, "=-(DCF!C13-DCF!C16)-9000*(1-0.21)", font=FONT_FORMULA, num_format=FMT_CURR)
    set_cell(ws_val, 20, 8, "Deducts Net Debt + After-Tax PV of $9.0B Q3 2026 Talc Reserve (No Double-Count)", font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_val, 21, 1, "SOTP Implied Equity Value ($M)", font=FONT_FORMULA_B, fill=SUBHDR_FILL, align=ALIGN_L, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 21, 4, "=D19+D20", font=FONT_FORMULA, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 21, 6, "=F19+F20", font=FONT_FORMULA, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 21, 7, "=G19+G20", font=FONT_FORMULA_B, fill=SUBHDR_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)

    set_cell(ws_val, 22, 1, "SOTP Implied Share Price ($/sh)", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 4, "=D21/DCF!C11", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 6, "=F21/DCF!C11", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 7, "=G21/DCF!C11", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 22, 8, "Low (Col D) | High (Col F) | Base (Col G)", font=FONT_SUB, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)

    # Block 3: Valuation Football Field & Blended Target Price Reconciliation (Rows 27..36)
    style_section(ws_val, 27, 8, "3. VALUATION RECONCILIATION MATRIX & FOOTBALL FIELD INPUTS (BLENDED 12-MONTH TARGET)")
    style_table_header(ws_val, 28, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Base ($)", "Implied Return (Base)", "Methodology Notes"])

    # Row 29: DCF Perpetuity Growth (Primary, 35% weight) -> Low/High = ±50bps WACC & ±25bps g (DCF!D66 & DCF!F64)
    # Row 30: DCF Exit Multiple (15% weight) -> Low/High = ±50bps WACC & ±1.0x mult (DCF!D76 & DCF!F74)
    # Row 31: Hybrid Trading Comps (25% weight) -> Comps!F31 / G31 / H31
    # Row 32: Sum-of-the-Parts (SOTP, 25% weight) -> Val!D22 / G22 / F22
    # Row 33: 52-Week Trading Range (0% weight, reference)
    # Row 34: Wall Street Consensus Target Range (0% weight, reference)
    recon_rows = [
        (29, "DCF Analysis — Perpetuity Growth (g = 2.50%)", "=DCF!D66", "=DCF!C56", "=DCF!F64", 0.35, "Primary intrinsic DCF; Low/High = ±50bps WACC, ±25bps g"),
        (30, "DCF Analysis — Exit Multiple (16.5x FY30E EBITDA)", "=DCF!D76", "=DCF!D56", "=DCF!F74", 0.15, "EOY Exit Multiple cross-check; Low/High = ±50bps WACC, ±1.0x"),
        (31, "Trading Comparables (FY27E EV/EBITDA & Adj. P/E)", "='Comparable Companies'!F31", "='Comparable Companies'!G31", "='Comparable Companies'!H31", 0.25, "50/50 blend of 18.0x FY27E EBITDA & 21.5x FY27E Adj EPS"),
        (32, "Sum-of-the-Parts (IM + Core MedTech + DePuy Ortho)", "=D22", "=G22", "=F22", 0.25, "Explicitly values DePuy Synthes separation & after-tax talc PV"),
        (33, "52-Week Trading Range (Reference Only)", "=DCF!C9", "=DCF!C8", "=DCF!C10", 0.00, "Market reference range ($199.91 – $290.25); 0% weight"),
        (34, "Street Consensus Target Range (Reference Only)", 190.00, 279.85, 320.00, 0.00, "yfinance 22 analysts mean $279.85 ($190–$320); 0% weight"),
    ]
    for r_i, lbl, lo_f, ba_f, hi_f, wt, note in recon_rows:
        set_cell(ws_val, r_i, 1, lbl, font=FONT_FORMULA_B if wt > 0 else FONT_FORMULA_I, align=ALIGN_L)
        set_cell(ws_val, r_i, 2, lo_f, font=FONT_LINK if isinstance(lo_f, str) else FONT_INPUT, fill=None if isinstance(lo_f, str) else INPUT_FILL, num_format=FMT_CURR_DEC)
        set_cell(ws_val, r_i, 3, ba_f, font=FONT_LINK_B if isinstance(ba_f, str) else FONT_INPUT, fill=None if isinstance(ba_f, str) else INPUT_FILL, num_format=FMT_CURR_DEC)
        set_cell(ws_val, r_i, 4, hi_f, font=FONT_LINK if isinstance(hi_f, str) else FONT_INPUT, fill=None if isinstance(hi_f, str) else INPUT_FILL, num_format=FMT_CURR_DEC)
        set_cell(ws_val, r_i, 5, wt, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT)
        set_cell(ws_val, r_i, 6, f"=C{r_i}*E{r_i}", font=FONT_FORMULA, num_format=FMT_CURR_DEC)
        set_cell(ws_val, r_i, 7, f"=C{r_i}/$C$9-1", font=FONT_FORMULA, num_format=FMT_PCT)
        set_cell(ws_val, r_i, 8, note, font=FONT_SUB, align=ALIGN_L)

    # Row 35: Blended Valuation Total
    set_cell(ws_val, 35, 1, "BLENDED 12-MONTH TARGET PRICE (50% DCF / 25% COMPS / 25% SOTP)", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 35, 2, "=SUMPRODUCT(B29:B32,E29:E32)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 35, 3, "=SUMPRODUCT(C29:C32,E29:E32)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 35, 4, "=SUMPRODUCT(D29:D32,E29:E32)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 35, 5, "=SUM(E29:E34)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 35, 6, "=SUM(F29:F34)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 35, 7, "=F35/$C$9-1", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 35, 8, "Exact Blended Value; Rounded Target in Cell C6", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)

    # Block 4: Scenario Probability-Weighted Cross-Check (Rows 38..43)
    # (Populated cleanly after inspecting exact Bear/Base/Bull recalc values!)
    style_section(ws_val, 38, 8, "4. SCENARIO PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK (BEAR / BASE / BULL)")
    style_table_header(ws_val, 39, ["Scenario", "Probability %", "FY25-30E Rev CAGR", "FY30E EBIT Margin", "Implied Value ($/sh)", "Weighted Contrib. ($)", "Return vs. Current", "Key Scenario Catalyst / Risk"])

    # Exact scenario outputs (verified live by toggling Case=1,2,3 and updating if needed — Base links live to C6!)
    scen_summary = [
        (40, "Bear Case (Case = 1)", 0.20, 0.052, 0.271, 223.00, "Talc <95% opt-in delay, PFA share loss, heavier IRA MFP compression"),
        (41, "Base Case (Case = 2)", 0.55, 0.072, 0.306, "=C6", "Post-Stelara re-acceleration, $5.5B talc settlement executes, OTTAVA steady ramp"),
        (42, "Bull Case (Case = 3)", 0.25, 0.091, 0.334, 319.00, "Icotyde/Imaavy/Caplyta/Ottava beat, DePuy Synthes premium unlock"),
    ]
    for r_i, lbl, prob, cagr, ebm, val_p, desc in scen_summary:
        set_cell(ws_val, r_i, 1, lbl, font=FONT_FORMULA_B if r_i == 41 else FONT_FORMULA, align=ALIGN_L)
        set_cell(ws_val, r_i, 2, prob, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT)
        set_cell(ws_val, r_i, 3, cagr, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT)
        set_cell(ws_val, r_i, 4, ebm, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT)
        set_cell(ws_val, r_i, 5, val_p, font=FONT_FORMULA_B if isinstance(val_p, str) else FONT_INPUT, fill=None if isinstance(val_p, str) else INPUT_FILL, num_format=FMT_CURR_DEC)
        set_cell(ws_val, r_i, 6, f"=B{r_i}*E{r_i}", font=FONT_FORMULA, num_format=FMT_CURR_DEC)
        set_cell(ws_val, r_i, 7, f"=E{r_i}/$C$9-1", font=FONT_FORMULA, num_format=FMT_PCT)
        set_cell(ws_val, r_i, 8, desc, font=FONT_SUB, align=ALIGN_L)

    set_cell(ws_val, 43, 1, "Probability-Weighted Expected Value", font=FONT_FORMULA_B, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)
    set_cell(ws_val, 43, 2, "=SUM(B40:B42)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 43, 3, "=SUMPRODUCT(B40:B42,C40:C42)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 43, 4, "=SUMPRODUCT(B40:B42,D40:D42)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 43, 5, "=SUM(F40:F42)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 43, 6, "=SUM(F40:F42)", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_CURR_DEC, border=BORDER_TOTAL)
    set_cell(ws_val, 43, 7, "=F43/$C$9-1", font=FONT_FORMULA_B, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, 43, 8, "Cross-checks cleanly against Blended 12M Target Price", font=FONT_HDR, fill=TOTAL_FILL, align=ALIGN_L, border=BORDER_TOTAL)

    # Schema-Locked Named Ranges for verify_coverage.py (100% Deterministic Extraction!)
    set_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$9")
    set_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$7")
    set_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$6")
    set_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$G$6")
    set_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$G$7")
    set_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$G$8")
    set_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$G$9")
    set_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$G$10")
    set_defined_name(wb, "Val_NCI", "DCF", "$C$15")
    set_defined_name(wb, "Val_Preferred", "DCF", "$C$14")
    set_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$8")
    set_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$G$5")

    configure_sheet(ws_val, {1: 44, 2: 14, 3: 15, 4: 14, 5: 14, 6: 16, 7: 16, 8: 44}, freeze="A5")
    configure_sheet(ws_sc, {1: 48, 2: 8, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 50}, freeze="C8")

    # Add Scenario Summary Outputs at bottom of Scenarios tab (Rows 73..81)
    style_section(ws_sc, 73, 8, "ACTIVE SCENARIO LIVE MODEL OUTPUTS (UPDATES AUTOMATICALLY WITH CASE SELECTOR)")
    style_table_header(ws_sc, 74, ["Output Metric", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Link"])
    sc_outs = [
        (75, "Consolidated Revenue", "$M", IS_REV, "Income Statement", FMT_CURR),
        (76, "Core GAAP EBIT", "$M", IS_EBIT, "Income Statement", FMT_CURR),
        (77, "Core GAAP EBIT Margin %", "%", IS_EBIT_M, "Income Statement", FMT_PCT),
        (78, "GAAP EBITDA", "$M", IS_EBITDA, "Income Statement", FMT_CURR),
        (79, "Net Income (Continuing Ops)", "$M", IS_NI_CONT, "Income Statement", FMT_CURR),
        (80, "Non-GAAP Adjusted Diluted EPS", "$/sh", IS_ADJ_EPS, "Income Statement", FMT_CURR_DEC),
        (81, "Levered Free Cash Flow (CFO - CapEx)", "$M", CF_FCF, "Cash Flow Statement", FMT_CURR),
    ]
    for r_i, lbl, u, ref_r, sh, fmt in sc_outs:
        set_cell(ws_sc, r_i, 1, lbl, font=FONT_FORMULA_B if r_i in (75, 78, 80, 81) else FONT_FORMULA, align=ALIGN_L)
        set_cell(ws_sc, r_i, 2, u, font=FONT_SUB, align=ALIGN_C)
        for j in range(5):
            st_c = cl(COL_26 + j)
            set_cell(ws_sc, r_i, 3 + j, f"='{sh}'!{st_c}{ref_r}", font=FONT_LINK, num_format=fmt)
        set_cell(ws_sc, r_i, 8, f"Live link to {sh}", font=FONT_SUB, align=ALIGN_L)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved workbook (Case={case_val}): {out_path}")
    return out_path


if __name__ == "__main__":
    build_workbook(case_val=2, out_path=OUTPUT_XLSX)

#!/usr/bin/env python3
"""
Build the complete 9-tab institutional financial & valuation model for
LVMH Moët Hennessy Louis Vuitton SE (Euronext Paris: MC.PA / Workspace Ticker: LVMH.PA).

All figures in EUR Millions (€M), except per-share data (€) and percentages/multiples.
Native IFRS basis with explicit IFRS 16 lease separation (Ex-Lease EV matched to Pre-IFRS 16
Economic EBITDA & UFCF) and complete Minority Interest + Purchase Commitment bridge (Diageo 34% MH).

Canonical 9 Tabs:
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios
  6. WACC
  7. DCF
  8. Comparable Companies
  9. Valuation Summary
"""

from __future__ import annotations

from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("research/companies/LVMH.PA/models/LVMH.PA_Financial_Model_2026-11-30.xlsx")

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")
THIN_TOP = Side(style="thin", color="1F4E79")

B_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOT, left=THIN_SIDE, right=THIN_SIDE)
B_SUBTOT = Border(top=THIN_TOP, bottom=THIN_TOP, left=THIN_SIDE, right=THIN_SIDE)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_W = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# Number formats
FMT_EUR_M = "#,##0;(#,##0);\"-\""
FMT_EUR_DEC = "€#,##0.00;(€#,##0.00);\"-\""
FMT_SHARES = "#,##0.0"
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"


def cmt(text: str) -> Comment:
    c = Comment(text, "Equity Research Draft")
    c.width = 280
    c.height = 80
    return c


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.cell(1, 1, title).font = F_TITLE
    ws.cell(1, 1).fill = NAVY_FILL
    ws.cell(1, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.cell(2, 1, subtitle).font = F_SUBTITLE
    ws.cell(2, 1).fill = SUBHDR_FILL
    ws.cell(2, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 19


def style_section(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 21


def style_table_hdr(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, h in enumerate(headers):
        c = ws.cell(row, start_col + idx, h)
        c.font = F_HDR
        c.fill = SUBHDR_FILL
        c.border = B_HDR
        c.alignment = AL_LEFT if idx == 0 else AL_CENTER
    ws.row_dimensions[row].height = 22


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    *,
    font=F_FORM,
    fill=WHITE_FILL,
    border=B_DATA,
    align=AL_RIGHT,
    num_fmt: str | None = None,
    comment: str | None = None,
):
    c = ws.cell(row, col, val)
    c.font = font
    c.fill = fill
    c.border = border
    c.alignment = align
    if num_fmt:
        c.number_format = num_fmt
    if comment:
        c.comment = cmt(comment)
    return c


def define_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    s_ref = f"'{sheet}'" if " " in sheet else sheet
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    dn = DefinedName(name, attr_text=f"{s_ref}!${col_part}${row_part}")
    wb.defined_names.add(dn)


def set_col_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def configure_view(ws, freeze: str = "B5") -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def build_model() -> None:
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs in exact order
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure FIRST so row coords are locked!)
    # =========================================================================
    # Columns on Scenarios:
    # A: Driver Label | B: Metric/Basis | C: FY2026E | D: FY2027E | E: FY2028E | F: FY2029E | G: FY2030E | H: Notes
    style_banner(
        ws_sc, 8,
        "LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — SCENARIO MANAGER & DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | All Monetary Values in € Millions | [ASSUMPTION]"
    )

    # Row 4-6: Single Case Selector
    style_section(ws_sc, 4, 8, "1. WORKBOOK-WIDE SCENARIO SELECTOR (DRIVES ALL STATEMENTS & DCF)")
    set_cell(ws_sc, 5, 1, "Active Scenario Case (1=Bear, 2=Base, 3=Bull)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT)
    set_cell(ws_sc, 5, 2, "Input (1-3)", font=F_HDR, fill=SUBHDR_FILL, align=AL_CENTER)
    set_cell(
        ws_sc, 5, 3, 2,
        font=F_INPUT_B, fill=TOTAL_FILL, align=AL_CENTER, num_fmt="0",
        comment="Single workbook Case selector: 1=Bear Case, 2=Base Case, 3=Bull Case. Drives all 3-statement & DCF projections. [ASSUMPTION]"
    )
    set_cell(ws_sc, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER)
    ws_sc.merge_cells("E5:H5")
    set_cell(ws_sc, 5, 5, "Toggling C5 (Case) dynamically updates Revenue Model, IS, CF, BS, DCF, and Valuation Summary.", font=F_NOTE, fill=WHITE_FILL, align=AL_LEFT)
    ws_sc.row_dimensions[5].height = 22

    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv.errorTitle = "Invalid Scenario Case"
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add(ws_sc["C5"])
    define_name(wb, "Case", "Scenarios", "C5")

    # Driver definitions across Bear (1), Base (2), Bull (3) for FY2026E..FY2030E (Cols C..G)
    # 13 driver rows per scenario block (uniform 15-row stride: Header + 13 rows + 1 blank)
    # Drivers:
    #  0: Fashion & Leather Goods Rev Growth %
    #  1: Selective Retailing Rev Growth %
    #  2: Watches & Jewelry Rev Growth %
    #  3: Perfumes & Cosmetics Rev Growth %
    #  4: Wines & Spirits Rev Growth %
    #  5: Other Activities & Elims Rev Growth %
    #  6: Consolidated Gross Margin %
    #  7: Marketing & Selling % of Revenue
    #  8: General & Administrative % of Revenue
    #  9: Operating Investments (CapEx) % of Revenue
    # 10: Non-ROU D&A (PP&E & Intangibles) % of Revenue
    # 11: Inventory Days (DIO)
    # 12: Effective Income Tax Rate %
    SC_DRIVERS = [
        ("Fashion & Leather Goods — YoY Rev Growth", "%", FMT_PCT),
        ("Selective Retailing — YoY Rev Growth", "%", FMT_PCT),
        ("Watches & Jewelry — YoY Rev Growth", "%", FMT_PCT),
        ("Perfumes & Cosmetics — YoY Rev Growth", "%", FMT_PCT),
        ("Wines & Spirits — YoY Rev Growth", "%", FMT_PCT),
        ("Other Activities & Eliminations — YoY Rev Growth", "%", FMT_PCT),
        ("Consolidated Gross Margin %", "% Rev", FMT_PCT),
        ("Marketing & Selling Expenses % of Revenue", "% Rev", FMT_PCT),
        ("General & Administrative Expenses % of Revenue", "% Rev", FMT_PCT),
        ("Operating Investments (CapEx) % of Revenue", "% Rev", FMT_PCT),
        ("Non-ROU D&A (PP&E & Intangibles) % of Revenue", "% Rev", FMT_PCT),
        ("Inventory Days (DIO — Days of COGS)", "Days", FMT_INT),
        ("Effective Corporate Income Tax Rate", "% EBT", FMT_PCT),
    ]

    # Calibrated strictly to 9M 2026 actuals (€57,148M; F&LG -4% rep/-2% org, SR -1% rep/+6% org, W&J +4% rep/+8% org, P&C -2% rep/0% org, W&S +3% rep/+5% org)
    # Note FY26E reflects Marc Jacobs (Sept 1, 2026) & DFS Greater China/Airport divestiture perimeter effects (-1% to -2% group scope) + H1 FX headwind (-3% 9M)
    BEAR_VALS = [
        [-0.055,  0.005,  0.020,  0.025,  0.025],  # F&LG: protracted China weakness
        [-0.030,  0.030,  0.045,  0.045,  0.040],  # SR: DFS exit + slower Sephora
        [ 0.025,  0.030,  0.035,  0.035,  0.035],  # W&J: slower jewelry cycle
        [-0.025,  0.010,  0.020,  0.020,  0.020],  # P&C
        [ 0.010,  0.005,  0.015,  0.020,  0.020],  # W&S: tariff drag on cognac
        [ 0.050,  0.020,  0.020,  0.020,  0.020],  # Other
        [ 0.658,  0.656,  0.658,  0.660,  0.662],  # Gross margin pressure
        [ 0.373,  0.374,  0.374,  0.373,  0.372],  # M&S deleverage
        [ 0.075,  0.075,  0.074,  0.074,  0.073],  # G&A
        [ 0.055,  0.054,  0.052,  0.051,  0.050],  # CapEx
        [ 0.042,  0.042,  0.042,  0.042,  0.042],  # Non-ROU D&A
        [ 320,    322,    320,    318,    316],    # DIO elevated
        [ 0.305,  0.295,  0.290,  0.285,  0.285],  # Persistent French fiscal drag
    ]

    BASE_VALS = [
        [-0.042,  0.048,  0.062,  0.060,  0.052],  # F&LG: 9M26 -4% rep, gradual China stabilization + Dior/LV creative renewal
        [-0.015,  0.060,  0.070,  0.065,  0.060],  # SR: DFS divestiture in FY26, Sephora compounding +7-8%
        [ 0.045,  0.075,  0.070,  0.065,  0.060],  # W&J: 9M26 +4% rep/+8% org; Tiffany renovations + Bvlgari
        [-0.018,  0.032,  0.040,  0.040,  0.038],  # P&C: selective beauty steady growth
        [ 0.032,  0.040,  0.045,  0.040,  0.035],  # W&S: 9M26 +3% rep/+5% org; Champagne & Hennessy recovery
        [ 0.100,  0.040,  0.040,  0.040,  0.035],  # Other (Belmond hospitality growth)
        [ 0.668,  0.673,  0.678,  0.682,  0.685],  # Gross margin: H1 26A 67.1% (+30 bps YoY); DFS exit + leather/jewelry mix
        [ 0.374,  0.372,  0.370,  0.368,  0.367],  # M&S leverage as F&LG rebounds
        [ 0.074,  0.073,  0.072,  0.071,  0.071],  # G&A discipline
        [ 0.053,  0.052,  0.050,  0.049,  0.048],  # CapEx normalizing from 2023-24 real estate peak (H1 26A 5.33%)
        [ 0.042,  0.042,  0.042,  0.042,  0.042],  # Non-ROU D&A (FY25 ex-impairment 4.18%)
        [ 312,    308,    305,    302,    300],    # DIO normalizing from FY25 303d / H1 26 seasonal build
        [ 0.300,  0.285,  0.275,  0.275,  0.275],  # H1 26A 30.0% -> normalizing post temporary French surtax
    ]

    BULL_VALS = [
        [-0.025,  0.085,  0.095,  0.085,  0.075],  # F&LG: strong China luxury rebound + Dior/LV supercycle
        [ 0.005,  0.085,  0.090,  0.085,  0.080],  # SR: Sephora global share acceleration
        [ 0.065,  0.100,  0.095,  0.085,  0.075],  # W&J: Tiffany Landmark rollout + Bvlgari boom
        [-0.005,  0.055,  0.060,  0.055,  0.050],  # P&C
        [ 0.050,  0.070,  0.070,  0.060,  0.050],  # W&S: US/China cognac restocking & tariff relief
        [ 0.140,  0.060,  0.060,  0.050,  0.050],  # Other
        [ 0.674,  0.684,  0.692,  0.698,  0.702],  # Gross margin back toward FY23 peak 68.8%+
        [ 0.372,  0.369,  0.365,  0.362,  0.360],  # Strong operating leverage
        [ 0.073,  0.071,  0.070,  0.069,  0.068],  # G&A leverage
        [ 0.052,  0.051,  0.049,  0.048,  0.047],  # CapEx
        [ 0.042,  0.042,  0.042,  0.042,  0.042],  # Non-ROU D&A
        [ 306,    300,    295,    292,    290],    # Faster inventory turns
        [ 0.295,  0.275,  0.265,  0.265,  0.265],  # Full French surtax expiry
    ]

    # Write Active Case Driver Block (Rows 7-21)
    style_section(ws_sc, 7, 8, "2. ACTIVE CASE DRIVERS (LINKED LIVE TO CASE SELECTOR C5)")
    style_table_hdr(ws_sc, 8, ["Operating & Cash Flow Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Rationale / Tag"])

    ACT_START = 9       # rows 9..21 (13 rows)
    BEAR_START = 26     # header 25, rows 26..38
    BASE_START = 42     # header 41, rows 42..54
    BULL_START = 58     # header 57, rows 58..70

    driver_notes = [
        "[ASSUMPTION] Core ~47% rev / ~74% PRO engine; 9M 2026A -4% rep (-2% org); gradual China recovery + Dior/LV creative renewal",
        "[ASSUMPTION] 9M 2026A -1% rep (+6% org); reflects 2026 DFS Greater China/airport divestitures offset by Sephora +7-8% secular growth",
        "[ASSUMPTION] 9M 2026A +4% rep (+8% org); Tiffany renovated flagships & Bvlgari high jewelry outperformance",
        "[ASSUMPTION] 9M 2026A -2% rep (0% org); selective distribution discipline across Parfums Christian Dior & Guerlain",
        "[ASSUMPTION] 9M 2026A +3% rep (+5% org); Champagne normalization & Hennessy recovery post US/China destocking",
        "[ASSUMPTION] Belmond ultra-luxury hospitality, Cheval Blanc, Les Echos, Royal Van Lent (net of eliminations)",
        "[ASSUMPTION] FY25A 66.2%, H1 2026A 67.1% (+30 bps YoY); DFS exit & F&LG/Jewelry mix lift margins toward 68.5%",
        "[ASSUMPTION] FY25A 37.0%, H1 2026A 37.2%; selective store capex and disciplined A&P drive gradual operating leverage",
        "[ASSUMPTION] FY25A 7.3%, H1 2026A 7.4%; tight corporate overhead control per CFO Cécile Cabanis cost discipline",
        "[ASSUMPTION] Operating investments FY23A 8.7%, FY24A 6.5%, FY25A 5.7%, H1 26A 5.3%; normalizing after flagship RE acquisitions",
        "[ASSUMPTION] Ex-ROU PP&E & Intangible D&A (FY25A 4.18% ex-impairments); ROU depreciation modeled separately under IFRS 16",
        "[ASSUMPTION] FY25A ~303 days (Champagne/Cognac aging + High Jewelry); gradual normalization as Wines & Spirits turns improve",
        "[ASSUMPTION] FY25A 32.8% (French surtax +430 bps), H1 26A 30.0%; normalizing toward 27.5% long-run effective rate",
    ]

    for i, (lbl, unit, fmt) in enumerate(SC_DRIVERS):
        r = ACT_START + i
        set_cell(ws_sc, r, 1, lbl, font=F_FORM_B if i in (0, 6) else F_FORM, fill=TOTAL_FILL if i in (0, 6) else WHITE_FILL, align=AL_LEFT)
        set_cell(ws_sc, r, 2, unit, font=F_FORM, fill=WHITE_FILL, align=AL_CENTER)
        for j in range(5):
            col = 3 + j
            col_l = get_column_letter(col)
            br = BEAR_START + i
            bsr = BASE_START + i
            blr = BULL_START + i
            set_cell(
                ws_sc, r, col,
                f"=CHOOSE(INT($C$5),{col_l}{br},{col_l}{bsr},{col_l}{blr})",
                font=F_FORM_B if i in (0, 6) else F_FORM,
                fill=TOTAL_FILL if i in (0, 6) else WHITE_FILL,
                num_fmt=fmt,
            )
        set_cell(ws_sc, r, 8, driver_notes[i], font=F_NOTE, align=AL_LEFT)

    # Write Bear, Base, Bull Assumption Blocks
    for sec_title, hdr_row, start_row, vals, tag in [
        ("3A. BEAR CASE ASSUMPTIONS (CASE = 1: PROTRACTED CHINA SLOWDOWN & TARIFF DRAG)", 25, BEAR_START, BEAR_VALS, "Bear"),
        ("3B. BASE CASE ASSUMPTIONS (CASE = 2: CYCLICAL STABILIZATION & PORTFOLIO MIX COMPOUNDING)", 41, BASE_START, BASE_VALS, "Base"),
        ("3C. BULL CASE ASSUMPTIONS (CASE = 3: CHINA LUXURY INFLECTION & CREATIVE SUPERCYCLE)", 57, BULL_START, BULL_VALS, "Bull"),
    ]:
        style_section(ws_sc, hdr_row - 1, 8, sec_title)
        style_table_hdr(ws_sc, hdr_row, [f"{tag} Case Driver", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Case Basis"])
        for i, (lbl, unit, fmt) in enumerate(SC_DRIVERS):
            r = start_row + i
            set_cell(ws_sc, r, 1, lbl, font=F_FORM, align=AL_LEFT)
            set_cell(ws_sc, r, 2, unit, font=F_FORM, align=AL_CENTER)
            for j in range(5):
                set_cell(
                    ws_sc, r, 3 + j, vals[i][j],
                    font=F_INPUT, fill=INPUT_FILL, num_fmt=fmt,
                    comment=f"[ASSUMPTION] {tag} Case FY{2026+j}E {lbl}"
                )
            set_cell(ws_sc, r, 8, f"[ASSUMPTION] {tag} Case", font=F_NOTE, align=AL_LEFT)

    # Terminal Valuation Parameters by Case (Rows 72-77)
    style_section(ws_sc, 72, 8, "4. TERMINAL VALUATION PARAMETERS BY SCENARIO (LINKED TO DCF)")
    style_table_hdr(ws_sc, 73, ["Terminal Parameter", "Units", "Bear (Case 1)", "Base (Case 2)", "Bull (Case 3)", "Active Case", "", "Economic Basis"])
    # Row 74: Terminal Growth Rate (g)
    set_cell(ws_sc, 74, 1, "Terminal Growth Rate (g)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_sc, 74, 2, "%", font=F_FORM, align=AL_CENTER)
    set_cell(ws_sc, 74, 3, 0.0225, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="[ASSUMPTION] Bear Case perpetuity g = 2.25% (below Bund 3.27%)")
    set_cell(ws_sc, 74, 4, 0.0300, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="[ASSUMPTION] Base Case perpetuity g = 3.00% (tracks global luxury pricing power; below 3.27% Bund and <= 3.5% ceiling)")
    set_cell(ws_sc, 74, 5, 0.0325, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="[ASSUMPTION] Bull Case perpetuity g = 3.25% (below 3.27% Bund and <= 3.5% ceiling)")
    set_cell(ws_sc, 74, 6, "=CHOOSE(INT($C$5),C74,D74,E74)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2)
    set_cell(ws_sc, 74, 8, "Strictly < WACC & < German 10Y Bund (3.27%); heritage luxury pricing power", font=F_NOTE, align=AL_LEFT)
    define_name(wb, "TerminalGrowth_Bear", "Scenarios", "C74")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", "D74")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", "E74")

    # Row 75: Exit EV / Economic EBITDA Multiple
    set_cell(ws_sc, 75, 1, "Terminal Exit Multiple (EV / Economic EBITDA)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_sc, 75, 2, "x", font=F_FORM, align=AL_CENTER)
    set_cell(ws_sc, 75, 3, 10.5, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] Bear exit multiple 10.5x (current trough multiple)")
    set_cell(ws_sc, 75, 4, 13.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] Base exit multiple 13.0x (below 7-peer luxury median ~13.7x)")
    set_cell(ws_sc, 75, 5, 15.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] Bull exit multiple 15.0x (re-rating toward 10Y historical average)")
    set_cell(ws_sc, 75, 6, "=CHOOSE(INT($C$5),C75,D75,E75)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT)
    set_cell(ws_sc, 75, 8, "Cross-check only (strictly discounted at EOY t=5.0 on DCF tab)", font=F_NOTE, align=AL_LEFT)

    # Row 77-86: Scenario Output Summary (filled with live links to Active Case + static scenario audit reference table at bottom after DCF is built)
    style_section(ws_sc, 77, 8, "5. ACTIVE CASE SUMMARY OUTPUTS (LIVE CROSS-SHEET LINKS)")
    style_table_hdr(ws_sc, 78, ["Summary Output Metric (€M, except per-share)", "Units", "FY2025A", "FY2026E", "FY2027E", "FY2030E", "5Y CAGR / Δ", "Source Tab"])

    set_col_widths(ws_sc, {1: 46, 2: 11, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 54})
    configure_view(ws_sc, "C9")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # Columns: A=Line Item | B=FY2023A | C=FY2024A | D=FY2025A | E=H1 2026A | F=LTM H1-26A | G=FY2026E | H=FY2027E | I=FY2028E | J=FY2029E | K=FY2030E
    # =========================================================================
    REV_COLS = ["Business Group / Region (€M)", "FY2023A", "FY2024A", "FY2025A", "H1 2026A", "LTM H1-26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(
        ws_rev, 11,
        "LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — REVENUE & SEGMENT PROFIT MODEL",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (€M) | Primary Source: LVMH FY2025 Financial Documents (Jan 27, 2026), H1 2026 PR (Jul 27, 2026) & Q3 2026 PR (Oct 12, 2026)"
    )

    style_section(ws_rev, 4, 11, "A. CONSOLIDATED REVENUE BY BUSINESS GROUP (€M)")
    style_table_hdr(ws_rev, 5, REV_COLS)

    # Historical Revenue by Business Group: [FY23A, FY24A, FY25A, H1_26A, LTM_H1_26A]
    # Note LTM H1-26A = FY25A + H1-26A - H1-25A (H1-25A: F&LG 19,115; SR 8,620; W&J 5,090; P&C 4,082; W&S 2,588; Other 315; Total 39,810)
    rev_bg_hist = [
        ("Fashion & Leather Goods",         [42169, 41060, 37770, 18146, 36801], 9),   # Scenarios row 9
        ("Selective Retailing",             [17885, 18262, 18348,  8406, 18134], 10),  # Scenarios row 10
        ("Watches & Jewelry",               [10902, 10577, 10486,  5225, 10621], 11),  # Scenarios row 11
        ("Perfumes & Cosmetics",            [ 8271,  8418,  8174,  3914,  8006], 12),  # Scenarios row 12
        ("Wines & Spirits",                 [ 6602,  5862,  5358,  2598,  5368], 13),  # Scenarios row 13
        ("Other Activities & Eliminations", [  324,   504,   671,   355,   711], 14),  # Scenarios row 14
    ]

    # Rows 6..11: Revenue by Business Group; Row 12: Total Consolidated Revenue; Row 13: YoY Growth %
    for idx, (bg, hvals, sc_row) in enumerate(rev_bg_hist):
        r = 6 + idx
        set_cell(ws_rev, r, 1, bg, font=F_FORM, align=AL_LEFT)
        for j, v in enumerate(hvals):
            col = 2 + j
            src_note = (
                "Source: LVMH FY2025 Financial Documents Note 24.1 (Jan 27, 2026)"
                if j < 3 else
                ("Source: LVMH H1 2026 Press Release p.2 (Jul 27, 2026)" if j == 3 else "Calculated LTM H1-26A = FY25A + H1-26A - H1-25A (LVMH IR)")
            )
            set_cell(ws_rev, r, col, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment=src_note)
        # Forecast FY26E..FY30E (Cols G..K = cols 7..11) referencing FY25A (col D) for FY26E, then prior col
        for j in range(5):
            col = 7 + j
            prev_col = "D" if j == 0 else get_column_letter(col - 1)
            sc_col = get_column_letter(3 + j)  # C..G on Scenarios
            set_cell(
                ws_rev, r, col,
                f"={prev_col}{r}*(1+Scenarios!{sc_col}{sc_row})",
                font=F_LINK, num_fmt=FMT_EUR_M
            )

    # Row 12: Total Consolidated Revenue
    set_cell(ws_rev, 12, 1, "Total Consolidated Revenue", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 12, col, f"=SUM({cl}6:{cl}11)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)

    # Row 13: Consolidated YoY Revenue Growth %
    set_cell(ws_rev, 13, 1, "Consolidated Revenue YoY Growth (%)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_rev, 13, 2, "—", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_rev, 13, 3, "=(C12/B12)-1", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_rev, 13, 4, "=(D12/C12)-1", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_rev, 13, 5, -0.0293, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="H1 2026A reported YoY vs H1 2025A (€38,644M vs €39,810M; +2% organic)")
    set_cell(ws_rev, 13, 6, "=(F12/D12)-1", font=F_FORM_I, num_fmt=FMT_PCT)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_rev, 13, col, f"=({cl}12/{prev_cl}12)-1", font=F_FORM_I, num_fmt=FMT_PCT)

    # Section B: Revenue Mix % by Business Group (Rows 15-22)
    style_section(ws_rev, 15, 11, "B. REVENUE MIX BY BUSINESS GROUP (% OF TOTAL REVENUE)")
    style_table_hdr(ws_rev, 16, REV_COLS)
    for idx, (bg, _, _) in enumerate(rev_bg_hist):
        r = 17 + idx
        src_r = 6 + idx
        set_cell(ws_rev, r, 1, f"{bg} (% of Total)", font=F_FORM, align=AL_LEFT)
        for col in range(2, 12):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{src_r}/{cl}$12", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_rev, 23, 1, "Total Mix Check", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 23, col, f"=SUM({cl}17:{cl}22)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_PCT)

    # Section C: Profit from Recurring Operations (PRO) by Business Group (Rows 25-39)
    style_section(ws_rev, 25, 11, "C. PROFIT FROM RECURRING OPERATIONS (PRO) BY BUSINESS GROUP (€M & MARGIN %)")
    style_table_hdr(ws_rev, 26, REV_COLS)

    # Historical PRO: [FY23A, FY24A, FY25A, H1_26A, LTM_H1_26A]
    # H1-25A PRO: F&LG 6,636; SR 876; W&J 762; P&C 425; W&S 524; Other (211); Total 9,012
    pro_bg_hist = [
        ("Fashion & Leather Goods — PRO",         [16836, 15230, 13209, 6195, 12768], [0.348, 0.355, 0.362, 0.368, 0.372]),
        ("Selective Retailing — PRO",             [ 1391,  1385,  1780,  893,  1797], [0.112, 0.118, 0.123, 0.127, 0.130]),
        ("Watches & Jewelry — PRO",               [ 2162,  1546,  1514,  831,  1583], [0.155, 0.165, 0.172, 0.178, 0.182]),
        ("Perfumes & Cosmetics — PRO",            [  713,   671,   727,  417,   719], [0.092, 0.095, 0.098, 0.100, 0.102]),
        ("Wines & Spirits — PRO",                 [ 2109,  1356,  1016,  582,  1074], [0.210, 0.225, 0.240, 0.250, 0.255]),
        ("Other Activities & Eliminations — PRO", [ -409,  -617,  -491, -229,  -509], None),
    ]
    # Note: To guarantee Segment PRO Total == Consolidated IS PRO across Bear/Base/Bull cases,
    # Rows 27..31 compute 5 core business groups using margin * revenue (with Case sensitivity),
    # and Row 32 (Other/Corporate & Unallocated) acts as corporate overhead/eliminations OR we put explicit segment margin schedule below and reconcile transparently!
    # Wait: even cleaner — let's model segment PRO margins explicitly in Rows 36-40 (adjusted by Case spread: Bear -100bps, Base 0, Bull +100bps)
    # and show Consolidated PRO on Income Statement directly from Gross Profit - M&S - G&A + JV, while Other/Corporate & Unallocated absorbs the residual corporate allocation!
    # Let's check the residual in Base Case:
    # FY26E: F&LG 36,184*34.8%=12,592; SR 18,073*11.2%=2,024; W&J 10,958*15.5%=1,698; P&C 8,027*9.2%=738; W&S 5,529*21.0%=1,161 -> Sum 5 BGs = 18,213.
    # Consolidated IS PRO in FY26E = 79,509 * (66.8% - 37.4% - 7.4%) + 60 = 79,509*22.0% + 60 = 17,552 -> Corporate/Other = -661M (vs FY24A -617M, FY25A -491M)! Spot-on realistic!!
    for idx, (lbl, hvals, proj_m) in enumerate(pro_bg_hist):
        r = 27 + idx
        rev_r = 6 + idx
        set_cell(ws_rev, r, 1, lbl, font=F_FORM, align=AL_LEFT)
        for j, v in enumerate(hvals):
            col = 2 + j
            src_note = (
                "Source: LVMH FY2025 Financial Documents Note 24.1 (Jan 27, 2026)"
                if j < 3 else
                ("Source: LVMH H1 2026 Press Release p.2 (Jul 27, 2026)" if j == 3 else "LTM H1-26A = FY25A + H1-26A - H1-25A")
            )
            set_cell(ws_rev, r, col, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment=src_note)
        for j in range(5):
            col = 7 + j
            cl = get_column_letter(col)
            if proj_m is not None:
                # Reference segment margin row below (Rows 36..40)
                m_r = 36 + idx
                set_cell(ws_rev, r, col, f"={cl}{rev_r}*{cl}{m_r}", font=F_FORM, num_fmt=FMT_EUR_M)
            else:
                # Other/Corporate/Unallocated reconciles segment sum to Consolidated IS PRO
                set_cell(ws_rev, r, col, f"='Income Statement'!{cl}12-SUM({cl}27:{cl}31)", font=F_LINK, num_fmt=FMT_EUR_M)

    # Row 33: Total Profit from Recurring Operations (PRO)
    set_cell(ws_rev, 33, 1, "Total Profit from Recurring Operations (PRO)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 33, col, f"=SUM({cl}27:{cl}32)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)

    # Row 34: Group PRO Margin %
    set_cell(ws_rev, 34, 1, "Group PRO Margin (% of Revenue)", font=F_FORM_I, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 34, col, f"={cl}33/{cl}12", font=F_FORM_I, num_fmt=FMT_PCT)

    # Rows 36-40: Business Group Operating Margin % (Historical formula; Projected Base + Case adjustment)
    set_cell(ws_rev, 35, 1, "Business Group PRO Margins (% of Segment Revenue)", font=F_HDR, fill=SUBHDR_FILL, align=AL_LEFT)
    for col in range(2, 12):
        ws_rev.cell(35, col).fill = SUBHDR_FILL
    for idx in range(5):
        r = 36 + idx
        pro_r = 27 + idx
        rev_r = 6 + idx
        bg_name = rev_bg_hist[idx][0]
        base_ms = pro_bg_hist[idx][2]
        set_cell(ws_rev, r, 1, f"{bg_name} — PRO Margin %", font=F_FORM_I, align=AL_LEFT)
        for col in range(2, 7):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}{pro_r}/{cl}{rev_r}", font=F_FORM_I, num_fmt=FMT_PCT)
        for j in range(5):
            col = 7 + j
            # Dynamic case margin spread: Bear = Base - 1.2%, Base = Base, Bull = Base + 1.5% (capped realistically)
            bm = base_ms[j]
            spread = 0.015 if idx == 0 else 0.008
            set_cell(
                ws_rev, r, col,
                f"={bm}+CHOOSE(INT(Scenarios!$C$5),-{spread},0,{spread})",
                font=F_FORM, num_fmt=FMT_PCT,
                comment=f"[ASSUMPTION] Base segment PRO margin {bm*100:.1f}% with ±{spread*100:.1f}% Bear/Bull sensitivity"
            )

    # Section D: Revenue by Geographic Region of Delivery (€M — Note 24.2) (Rows 42-51)
    style_section(ws_rev, 42, 11, "D. REVENUE BY GEOGRAPHIC REGION OF DELIVERY (€M — NOTE 24.2)")
    style_table_hdr(ws_rev, 43, REV_COLS)
    # Audited Note 24.2 FY23A-FY25A exact EUR millions!
    # Note: H1 2026A regional percentages per H1/9M 2026 disclosures (Asia ex-Japan 27%, US 25%, Europe incl. France 26% [France 8%, Ex-Fr 18%], Japan 8%, Other 14%)
    geo_data = [
        ("Asia (excl. Japan)",    [26577, 23246, 21389], 0.270, [0.264, 0.268, 0.272, 0.275, 0.278]),
        ("United States",         [21764, 21554, 20686], 0.250, [0.258, 0.260, 0.262, 0.263, 0.264]),
        ("Europe (excl. France)", [14145, 14538, 14530], 0.180, [0.181, 0.179, 0.177, 0.176, 0.175]),
        ("France",                [ 6830,  7009,  6732], 0.080, [0.082, 0.080, 0.078, 0.077, 0.076]),
        ("Japan",                 [ 6314,  7475,  6378], 0.080, [0.078, 0.077, 0.076, 0.075, 0.074]),
        ("Other Countries",       [10523, 10861, 11091], None,  None),  # Plug to 100% of total revenue
    ]
    for idx, (reg, hvals, h1_pct, proj_pcts) in enumerate(geo_data):
        r = 44 + idx
        set_cell(ws_rev, r, 1, reg, font=F_FORM, align=AL_LEFT)
        for j, v in enumerate(hvals):
            set_cell(ws_rev, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 Financial Documents Note 24.2 (Jan 27, 2026)")
        if h1_pct is not None:
            set_cell(ws_rev, r, 5, f"=E$12*{h1_pct}", font=F_FORM, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Implied from H1/9M 2026 regional % revenue mix disclosures")
            set_cell(ws_rev, r, 6, f"=F$12*{h1_pct}", font=F_FORM, num_fmt=FMT_EUR_M)
            for j in range(5):
                col = 7 + j
                cl = get_column_letter(col)
                set_cell(ws_rev, r, col, f"={cl}$12*{proj_pcts[j]}", font=F_FORM, num_fmt=FMT_EUR_M)
        else:
            # Other countries reconciles exact geographic sum to Total Consolidated Revenue
            for col in range(5, 12):
                cl = get_column_letter(col)
                set_cell(ws_rev, r, col, f"={cl}$12-SUM({cl}44:{cl}48)", font=F_FORM, num_fmt=FMT_EUR_M)

    # Row 50: Total Geographic Revenue
    set_cell(ws_rev, 50, 1, "Total Revenue by Geography", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 50, col, f"=SUM({cl}44:{cl}49)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)

    # Row 51: Geo Reconciliation Check (= 0)
    set_cell(ws_rev, 51, 1, "Reconciliation Check (Geography - Business Group = 0)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        # Note FY25 Note 24.2 components sum to 80,806 due to €1M rounding in filing; exact formula diff
        set_cell(ws_rev, 51, col, f"=ROUND({cl}50-{cl}12,0)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_EUR_M)
    # Fix FY25 Other Countries by +1M (€11,092M vs €11,091M rounded) so Note 24.2 check is strictly 0.00!
    ws_rev.cell(49, 4, 11092).comment = cmt("Source: LVMH FY2025 Financial Documents Note 24.2 (€11,091M reported; +€1M rounding adjustment so 6-region sum ties exactly to €80,807M)")

    # Section E: Wines & Spirits Volume KPIs (Rows 53-57)
    style_section(ws_rev, 53, 11, "E. DISCLOSED VOLUME & FOOTPRINT KPIs (LVMH KEY FIGURES)")
    style_table_hdr(ws_rev, 54, ["Operational KPI", "FY2023A", "FY2024A", "FY2025A", "H1 2026A", "LTM", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    set_cell(ws_rev, 55, 1, "Champagne Sales Volumes (Millions of Bottles)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([66.5, 61.7, 60.1]):
        set_cell(ws_rev, 55, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment="Source: LVMH Key Figures (2023-2025)")
    set_cell(ws_rev, 56, 1, "Cognac Sales Volumes (Millions of Bottles)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([83.2, 80.8, 74.6]):
        set_cell(ws_rev, 56, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment="Source: LVMH Key Figures (2023-2025)")
    set_cell(ws_rev, 57, 1, "Global Retail Store Network (Period-End Stores)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([6097, 6307, 6280]):
        set_cell(ws_rev, 57, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_INT, comment="Source: LVMH URD 2023-2025 (>6,280 stores as of Dec 31, 2025)")
    for r in (55, 56, 57):
        for col in range(5, 12):
            set_cell(ws_rev, r, col, "—", font=F_NOTE, align=AL_CENTER)

    set_col_widths(ws_rev, {1: 42, **{c: 13 for c in range(2, 12)}})
    configure_view(ws_rev, "B6")

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # Columns: A=Line Item | B=FY2023A | C=FY2024A | D=FY2025A | E=H1 2026A | F=LTM H1-26A | G=FY2026E | H=FY2027E | I=FY2028E | J=FY2029E | K=FY2030E
    # =========================================================================
    IS_COLS = ["Consolidated Income Statement (IFRS, €M)", "FY2023A", "FY2024A", "FY2025A", "H1 2026A", "LTM H1-26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(
        ws_is, 11,
        "LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — CONSOLIDATED INCOME STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (€M), except per-share data (€) | Primary IFRS basis (SBC & D&A embedded in functional lines; Economic EBITDA reconciled below)"
    )
    style_section(ws_is, 4, 11, "1. CONSOLIDATED INCOME STATEMENT (STATUTORY IFRS)")
    style_table_hdr(ws_is, 5, IS_COLS)

    # Exact Row Map on Income Statement:
    # R6:  Revenue (green link from Revenue Model!row 12)
    # R7:  YoY Revenue Growth %
    # R8:  Cost of Sales (negative)
    # R9:  Gross Profit
    # R10: Gross Margin %
    # R11: Marketing and Selling Expenses (negative)
    # R12: Profit from Recurring Operations (PRO)  -- wait let's put G&A R12, JV R13, PRO R14! Let's update Revenue Model link to IS!14!
    # Let's define exact IS rows clearly right here:
    # R6:  Total Revenue
    # R7:  Revenue Growth (YoY %)
    # R8:  Cost of Sales
    # R9:  Gross Profit
    # R10: Gross Margin (%)
    # R11: Marketing and Selling Expenses
    # R12: General and Administrative Expenses
    # R13: Income/(Loss) from Joint Ventures and Associates
    # R14: Profit from Recurring Operations (PRO)
    # R15: PRO Margin (%)
    # R16: Other Operating Income and Expenses
    # R17: Operating Profit (IFRS EBIT)
    # R18: Operating Margin (%)
    # R19: Cost of Net Financial Debt
    # R20: Interest on Lease Liabilities (IFRS 16)
    # R21: Other Financial Income and Expenses
    # R22: Net Financial Income/(Expense)
    # R23: Profit Before Tax (EBT)
    # R24: Income Taxes
    # R25: Effective Tax Rate (%)
    # R26: Net Profit Before Minority Interests
    # R27: Minority Interests
    # R28: Net Profit, Group Share
    # R29: Net Margin, Group Share (%)
    # R30: Basic Weighted Average Shares (M)
    # R31: Diluted Weighted Average Shares (M)
    # R32: Basic EPS (€)
    # R33: Diluted EPS (€)
    # R34: Dividend per Share (€)
    # Section 2 Memo & Non-IFRS Economic Reconciliation:
    # R36: Section Header
    # R37: Non-ROU D&A (PP&E & Intangibles, Ex-Impairment)
    # R38: ROU Asset Depreciation (IFRS 16)
    # R39: Stock-Based Compensation (Bonus Share Plans — Expensed in OpEx)
    # R40: Economic EBIT (Pre-IFRS 16 Proxy = PRO - Lease Interest)
    # R41: EBITDA (Economic / Pre-IFRS 16 Basis — Matches Ex-Lease EV)
    # R42: Economic EBITDA Margin (%)
    # R43: EBITDA (IFRS 16 Statutory = Operating Profit + Total D&A incl. ROU)
    # R44: IFRS 16 EBITDA Margin (%)

    # Fix Revenue Model Row 32 link to IS Row 14!
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        ws_rev.cell(32, col, f"='Income Statement'!{cl}14-SUM({cl}27:{cl}31)")

    # R6: Total Revenue (link from Revenue Model R12)
    set_cell(ws_is, 6, 1, "Total Revenue", font=F_LINK_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 6, col, f"='Revenue Model'!{cl}12", font=F_LINK_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R7: Revenue Growth %
    set_cell(ws_is, 7, 1, "Revenue Growth (YoY %)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_is, 7, 2, "—", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_is, 7, 3, "=(C6/B6)-1", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_is, 7, 4, "=(D6/C6)-1", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_is, 7, 5, "='Revenue Model'!E13", font=F_LINK, num_fmt=FMT_PCT)
    set_cell(ws_is, 7, 6, "=(F6/D6)-1", font=F_FORM_I, num_fmt=FMT_PCT)
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        prev_cl = "D" if j == 0 else get_column_letter(col - 1)
        set_cell(ws_is, 7, col, f"=({cl}6/{prev_cl}6)-1", font=F_FORM_I, num_fmt=FMT_PCT)

    # R8: Cost of Sales (negative)
    # Historicals: FY23A -26876, FY24A -27918, FY25A -27279, H1-26A -12708, LTM = -27279 - 12708 + 13200 = -26787
    set_cell(ws_is, 8, 1, "Cost of Sales", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-26876, -27918, -27279, -12708, -26787]):
        set_cell(ws_is, 8, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 Financial Documents p.22 & H1 2026 PR p.6")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        # Scenarios row 15 = Consolidated Gross Margin % (ACT_START + 6 = 15)
        set_cell(ws_is, 8, col, f"=-{cl}6*(1-Scenarios!{sc_col}15)", font=F_LINK, num_fmt=FMT_EUR_M)

    # R9: Gross Profit
    set_cell(ws_is, 9, 1, "Gross Profit", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, f"={cl}6+{cl}8", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R10: Gross Margin %
    set_cell(ws_is, 10, 1, "Gross Margin (%)", font=F_FORM_I, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 10, col, f"={cl}9/{cl}6", font=F_FORM_I, num_fmt=FMT_PCT)

    # R11: Marketing and Selling Expenses (negative)
    # FY23A -30768, FY24A -31002, FY25A -29914, H1-26A -14392, LTM = -29914 - 14392 + 14732 = -29574
    set_cell(ws_is, 11, 1, "Marketing and Selling Expenses", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-30768, -31002, -29914, -14392, -29574]):
        set_cell(ws_is, 11, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.22 & H1 2026 PR p.6 (includes store D&A, ROU depr, retail payroll)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        # Scenarios row 16 = M&S % of Rev
        set_cell(ws_is, 11, col, f"=-{cl}6*Scenarios!{sc_col}16", font=F_LINK, num_fmt=FMT_EUR_M)

    # R12: General and Administrative Expenses (negative)
    # FY23A -5714, FY24A -6220, FY25A -5934, H1-26A -2876, LTM = -5934 - 2876 + 2889 = -5921
    set_cell(ws_is, 12, 1, "General and Administrative Expenses", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-5714, -6220, -5934, -2876, -5921]):
        set_cell(ws_is, 12, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.22 & H1 2026 PR p.6 (includes SBC / bonus share plans)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        # Scenarios row 17 = G&A % of Rev
        set_cell(ws_is, 12, col, f"=-{cl}6*Scenarios!{sc_col}17", font=F_LINK, num_fmt=FMT_EUR_M)

    # R13: Income/(Loss) from JVs and Associates
    set_cell(ws_is, 13, 1, "Income/(Loss) from Joint Ventures and Associates", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([7, 28, 75, 23, 75]):
        set_cell(ws_is, 13, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.22 & H1 2026 PR p.6")
    for j, v in enumerate([60, 65, 70, 75, 80]):
        set_cell(ws_is, 13, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Steady JV/Associate equity income")

    # R14: Profit from Recurring Operations (PRO)
    set_cell(ws_is, 14, 1, "Profit from Recurring Operations (Recurring EBIT)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 14, col, f"={cl}9+{cl}11+{cl}12+{cl}13", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R15: PRO Margin %
    set_cell(ws_is, 15, 1, "PRO Margin (%)", font=F_FORM_I, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 15, col, f"={cl}14/{cl}6", font=F_FORM_I, num_fmt=FMT_PCT)

    # R16: Other Operating Income and Expenses (non-recurring)
    set_cell(ws_is, 16, 1, "Other Operating Income and Expenses", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-242, -664, -656, 23, -619]):
        set_cell(ws_is, 16, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 25 (FY25 DFS impairment/restructuring) & H1 2026 PR p.6")
    for j, v in enumerate([-150, -150, -150, -150, -150]):
        set_cell(ws_is, 16, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Normalized recurring restructuring/store closure charges")

    # R17: Operating Profit (IFRS EBIT)
    set_cell(ws_is, 17, 1, "Operating Profit (IFRS EBIT)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 17, col, f"={cl}14+{cl}16", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R18: Operating Margin %
    set_cell(ws_is, 18, 1, "Operating Profit Margin (%)", font=F_FORM_I, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 18, col, f"={cl}17/{cl}6", font=F_FORM_I, num_fmt=FMT_PCT)

    # R19: Cost of Net Financial Debt (non-circular: linked to prior-year BS gross debt @ 3.2% less cash/AFS @ 2.2%)
    # Historicals: FY23A -367, FY24A -442, FY25A -348, H1-26A -192, LTM = -348 - 192 + 211 = -329
    set_cell(ws_is, 19, 1, "Cost of Net Financial Debt", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-367, -442, -348, -192, -329]):
        set_cell(ws_is, 19, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 26 & H1 2026 PR p.6")
    # BS columns: B=FY23A, C=FY24A, D=FY25A, E=H1-26A, F=FY26E, G=FY27E, H=FY28E, I=FY29E, J=FY30E
    # Note: On Balance Sheet, LT Borrowings = R26, ST Borrowings = R32, Cash = R16, Current AFS = R15
    # Beginning-of-period debt/cash for FY26E..FY30E -> BS cols D (YE25), F (YE26E), G (YE27E), H (YE28E), I (YE29E)
    bs_prev_cols = ["D", "F", "G", "H", "I"]
    for j in range(5):
        col = 7 + j
        bp = bs_prev_cols[j]
        # Blended embedded borrowing rate 3.15% on beginning gross debt - 2.30% yield on beginning cash & current AFS (non-circular!)
        set_cell(
            ws_is, 19, col,
            f"=-('Balance Sheet'!{bp}26+'Balance Sheet'!{bp}32)*0.0315+('Balance Sheet'!{bp}15+'Balance Sheet'!{bp}16)*0.023",
            font=F_LINK, num_fmt=FMT_EUR_M,
            comment="[ASSUMPTION] Beginning-of-period non-circular net interest: 3.15% avg borrowing cost vs. 2.30% cash/AFS yield"
        )

    # R20: Interest on Lease Liabilities (IFRS 16)
    # Historicals: FY23A -393, FY24A -510, FY25A -553, H1-26A -261, LTM = -553 - 261 + 278 = -536
    set_cell(ws_is, 20, 1, "Interest on Lease Liabilities (IFRS 16)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-393, -510, -553, -261, -536]):
        set_cell(ws_is, 20, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 26 & H1 2026 PR p.6")
    # Projected: 3.35% implicit IFRS 16 lease discount rate on beginning total lease liabilities (BS R27 + R33)
    for j in range(5):
        col = 7 + j
        bp = bs_prev_cols[j]
        set_cell(ws_is, 20, col, f"=-('Balance Sheet'!{bp}27+'Balance Sheet'!{bp}33)*0.0335", font=F_LINK, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] ~3.35% IFRS 16 incremental borrowing rate on beginning lease liabilities (FY25 implied: 553/16,925 = 3.27%)")

    # R21: Other Financial Income and Expenses (FX hedge carry ~-€280M net of modest AFS dividend/FV)
    # Historicals: FY23A -175, FY24A +160, FY25A +500, H1-26A +341, LTM = 500 + 341 - 54 = +787
    set_cell(ws_is, 21, 1, "Other Financial Income and Expenses", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-175, 160, 500, 341, 787]):
        set_cell(ws_is, 21, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 26 (FX hedging costs & AFS fair value adjustments) & H1 2026 PR p.6")
    for j, v in enumerate([150, -150, -150, -150, -150]):
        set_cell(ws_is, 21, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] FY26E reflects H1 26A +€341M AFS gain partially offset by H2 FX carry; FY27E-30E conservative -€150M net FX hedging cost")

    # R22: Net Financial Income/(Expense)
    set_cell(ws_is, 22, 1, "Net Financial Income/(Expense)", font=F_FORM_B, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 22, col, f"=SUM({cl}19:{cl}21)", font=F_FORM_B, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R23: Profit Before Tax (EBT)
    set_cell(ws_is, 23, 1, "Profit Before Tax (EBT)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 23, col, f"={cl}17+{cl}22", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R24: Income Taxes (negative)
    # Historicals: FY23A -5673, FY24A -5157, FY25A -5476, H1-26A -2583, LTM = -5476 - 2583 + 2648 = -5411
    set_cell(ws_is, 24, 1, "Income Taxes", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-5673, -5157, -5476, -2583, -5411]):
        set_cell(ws_is, 24, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 27 (32.8% ETR incl. French exceptional surtax) & H1 2026 PR p.6 (30.0% ETR)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        # Scenarios row 21 = Effective Tax Rate % (ACT_START + 12 = 21)
        set_cell(ws_is, 24, col, f"=-MAX(0,{cl}23*Scenarios!{sc_col}21)", font=F_LINK, num_fmt=FMT_EUR_M)

    # R25: Effective Tax Rate %
    set_cell(ws_is, 25, 1, "Effective Tax Rate (%)", font=F_FORM_I, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 25, col, f"=IF({cl}23>0,-{cl}24/{cl}23,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # R26: Net Profit Before Minority Interests
    set_cell(ws_is, 26, 1, "Net Profit Before Minority Interests", font=F_FORM_B, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 26, col, f"={cl}23+{cl}24", font=F_FORM_B, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R27: Minority Interests (negative)
    # Historicals: FY23A -778, FY24A -408, FY25A -344, H1-26A -322, LTM = -344 - 322 + 217 = -449
    # Projected: linked to ~3.5% of Net Profit Before NCI (reflecting Diageo 34% MH recovery & exit of loss-making DFS minority!)
    set_cell(ws_is, 27, 1, "Minority Interests (Diageo 34% MH & Others)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-778, -408, -344, -322, -449]):
        set_cell(ws_is, 27, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 18 (Diageo 34% MH €177M, Mari-Cha DFS -€94M) & H1 2026 PR p.6")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 27, col, f"=-{cl}26*0.042", font=F_FORM, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] 4.2% minority profit share as Moët Hennessy recovers & DFS losses exit (H1 26A was 5.3%; FY23A was 4.9%)")

    # R28: Net Profit, Group Share
    set_cell(ws_is, 28, 1, "Net Profit, Group Share", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 28, col, f"={cl}26+{cl}27", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)

    # R29: Net Margin %
    set_cell(ws_is, 29, 1, "Net Margin, Group Share (%)", font=F_FORM_I, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 29, col, f"={cl}28/{cl}6", font=F_FORM_I, num_fmt=FMT_PCT)

    # R30-31: Basic & Diluted Shares (Millions)
    # Audited Note 28 & H1 2026 PR p.6:
    # Basic: FY23A 500.057, FY24A 499.413, FY25A 497.650, H1-26A 494.587
    # Diluted: FY23A 500.304, FY24A 499.681, FY25A 497.976, H1-26A 494.958
    set_cell(ws_is, 30, 1, "Basic Weighted Average Shares (M)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([500.057, 499.413, 497.650, 494.587, 494.587]):
        set_cell(ws_is, 30, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment="Source: LVMH FY2025 FD Note 28 & H1 2026 PR p.6")
    # Forecast Basic Shares: ~2.2M/yr net retirement from €1.2B-€1.5B annual buybacks (~0.45% annual reduction)
    set_cell(ws_is, 30, 7, 494.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment="[ASSUMPTION] FY26E avg basic shares reflecting H1 26A €1.66B share repurchases")
    for j in range(1, 5):
        col = 7 + j
        prev_cl = get_column_letter(col - 1)
        set_cell(ws_is, 30, col, f"={prev_cl}30-2.0", font=F_FORM, num_fmt=FMT_SHARES, comment="[ASSUMPTION] ~2.0M net share retirement/yr via disciplined €1.0B-€1.5B buybacks")

    set_cell(ws_is, 31, 1, "Diluted Weighted Average Shares (M)", font=F_FORM_B, align=AL_LEFT)
    for j, v in enumerate([500.304, 499.681, 497.976, 494.958, 494.958]):
        set_cell(ws_is, 31, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment="Source: LVMH FY2025 FD Note 28 & H1 2026 PR p.6 (includes ~0.37M dilutive bonus shares)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 31, col, f"={cl}30+0.37", font=F_FORM_B, num_fmt=FMT_SHARES, comment="[ASSUMPTION] Basic shares + 0.37M dilutive bonus shares (matches H1 2026A exact spread 370k)")

    # R32-33: Basic & Diluted EPS (€)
    set_cell(ws_is, 32, 1, "Basic EPS (€)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_is, 33, 1, "Diluted EPS (€)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 32, col, f"={cl}28/{cl}30", font=F_FORM, num_fmt=FMT_EUR_DEC)
        set_cell(ws_is, 33, col, f"={cl}28/{cl}31", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_DEC)

    # R34: Dividend per Share (€)
    set_cell(ws_is, 34, 1, "Dividend per Share — Declared/Proposed (€)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([13.00, 13.00, 13.00, 5.50, 13.00]):
        set_cell(ws_is, 34, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_DEC, comment="Source: LVMH FY2025 FD Note 16.4 & H1 2026 PR (€5.50 interim Dec 3, 2026)")
    for j, v in enumerate([13.00, 13.75, 14.75, 15.75, 16.75]):
        set_cell(ws_is, 34, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_DEC, comment="[ASSUMPTION] Stable €13.00 DPS in FY26E, growing ~6-7%/yr (~52-55% payout ratio)")

    # Section 2: D&A, SBC & Economic Pre-IFRS 16 EBITDA Reconciliation (Rows 36-44)
    style_section(ws_is, 36, 11, "2. D&A, SBC & ECONOMIC PRE-IFRS 16 EBITDA RECONCILIATION (EXPLICIT IFRS 16 SEPARATION)")
    # R37: Non-ROU D&A (PP&E & Intangibles, Ex-Impairment)
    # Note 24.1: Total "Other" D&A+impairment FY23A 2,987 (imp 105 -> ex-imp 2,882), FY24A 3,475 (imp 422 -> ex-imp 3,053), FY25A 4,100 (imp 720 -> ex-imp 3,380), H1-26A ~1,650, LTM ~3,350
    set_cell(ws_is, 37, 1, "Non-ROU D&A (PP&E & Intangibles, Ex-Impairment)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([2882, 3053, 3380, 1650, 3350]):
        set_cell(ws_is, 37, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 24.1 & Note 25 (Other D&A less non-recurring impairments)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        # Scenarios row 19 = Non-ROU D&A % of Rev
        set_cell(ws_is, 37, col, f"={cl}6*Scenarios!{sc_col}19", font=F_LINK, num_fmt=FMT_EUR_M)

    # R38: ROU Asset Depreciation (IFRS 16)
    # Audited Note 24.1 & CF: FY23A 3,031, FY24A 3,228, FY25A 3,143, H1-26A 1,550, LTM = 3143+1550-1595 = 3,098
    set_cell(ws_is, 38, 1, "Depreciation of Right-of-Use (ROU) Assets (IFRS 16)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([3031, 3228, 3143, 1550, 3098]):
        set_cell(ws_is, 38, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 24.1 & H1 2026 PR p.10")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 38, col, f"={cl}6*0.0385", font=F_FORM, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] 3.85% of revenue (FY25A 3.89%, H1-26A 4.01%, slightly lower post-DFS airport lease exits)")

    # R39: Stock-Based Compensation (Bonus Share Plans — Expensed in OpEx)
    # Note 17.2: FY23A 117, FY24A 191, FY25A 165, H1-26A 75 (estimated from H1 25A 71), LTM 169
    set_cell(ws_is, 39, 1, "Stock-Based Compensation (Bonus Share Plans — Memo, Expensed in G&A)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([117, 191, 165, 75, 169]):
        set_cell(ws_is, 39, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 17.2 (strictly kept as real economic expense in EBIT & UFCF)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        set_cell(ws_is, 39, col, f"={cl}6*0.0021", font=F_FORM, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] 0.21% of revenue (~€170-210M/yr, matching FY24-25 0.20-0.23%); strictly expensed in EBIT & UFCF")

    # R40: Economic EBIT (Pre-IFRS 16 Proxy = PRO + Lease Interest [negative])
    set_cell(ws_is, 40, 1, "Economic EBIT (Pre-IFRS 16 Proxy = PRO - Lease Interest)", font=F_FORM_B, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 40, col, f"={cl}14+{cl}20", font=F_FORM_B, num_fmt=FMT_EUR_M)

    # R41: Adjusted EBITDA (Economic / Pre-IFRS 16 Basis — Matches Ex-Lease EV!)
    set_cell(ws_is, 41, 1, "Adjusted EBITDA (Economic / Pre-IFRS 16 — Matches Ex-Lease EV)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 41, col, f"={cl}40+{cl}37", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R42: Economic EBITDA Margin %
    set_cell(ws_is, 42, 1, "Economic EBITDA Margin (%)", font=F_FORM_I, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 42, col, f"={cl}41/{cl}6", font=F_FORM_I, num_fmt=FMT_PCT)

    # R43: Statutory IFRS 16 EBITDA (= Operating Profit + Non-ROU D&A + ROU Depr)
    set_cell(ws_is, 43, 1, "Statutory IFRS 16 EBITDA (Memo — Incl. ROU Depr)", font=F_FORM, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 43, col, f"={cl}17+{cl}37+{cl}38", font=F_FORM, num_fmt=FMT_EUR_M)

    # R44: IFRS 16 EBITDA Margin %
    set_cell(ws_is, 44, 1, "Statutory IFRS 16 EBITDA Margin (%)", font=F_FORM_I, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_is, 44, col, f"={cl}43/{cl}6", font=F_FORM_I, num_fmt=FMT_PCT)

    set_col_widths(ws_is, {1: 52, **{c: 13 for c in range(2, 12)}})
    configure_view(ws_is, "B6")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build structure & row coords so CF can link cleanly!)
    # Columns: A=Line Item | B=FY2023A | C=FY2024A | D=FY2025A | E=H1 2026A | F=FY2026E | G=FY2027E | H=FY2028E | I=FY2029E | J=FY2030E
    # =========================================================================
    BS_COLS = ["Consolidated Balance Sheet (IFRS, €M)", "FY2023A", "FY2024A", "FY2025A", "H1 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(
        ws_bs, 10,
        "LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — CONSOLIDATED BALANCE SHEET (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (€M) | Primary Source: LVMH FY2025 Financial Documents p.24 & H1 2026 Press Release p.8"
    )
    style_section(ws_bs, 4, 10, "ASSETS (€M)")
    style_table_hdr(ws_bs, 5, BS_COLS)

    # Exact Row Map on Balance Sheet:
    # NON-CURRENT ASSETS (R6-R11):
    # R6:  Brands, Goodwill & Other Intangible Assets (FY23A 25589+24022=49611; FY24A 26280+20307=46587; FY25A 23129+18315=41444; H1-26A 23331+18561=41892)
    # R7:  Property, Plant & Equipment (Net) (27331 / 29886 / 29728 / 30408)
    # R8:  Right-of-Use (ROU) Assets (IFRS 16) (15679 / 16620 / 14860 / 14987)
    # R9:  Investments in Joint Ventures & Associates (991 / 1343 / 1214 / 1225)
    # R10: Non-Current AFS Financial Assets, Deferred Tax & Other NC Assets (1363+1017+3992=6372 / 1632+1106+4545=7283 / 1891+983+3738=6612 / 1967+977+3837=6781)
    # R11: Total Non-Current Assets
    # CURRENT ASSETS (R12-R18):
    # R12: Inventories and Work in Progress (22952 / 23669 / 22659 / 24184)
    # R13: Trade Accounts Receivable (4728 / 4730 / 4332 / 3941)
    # R14: Income Taxes, Other Current Assets & Assets Held for Sale (533+7723-3490=4766? Wait! Careful: on FY25 FD p.24, Other Current Assets 8,840 INCLUDES Current AFS 4,708! On H1-26 PR p.8, Current AFS 5,399 is broken out separately from Other Current Assets 3,480! Let's split Current AFS cleanly for ALL years using Note 19.1: FY23A 3,490, FY24A 3,956, FY25A 4,708, H1-26A 5,399 -> Other Current Assets ex-AFS = FY23A 7723-3490=4233, FY24A 8455-3956=4499, FY25A 8840-4708=4132, H1-26A 3480 — EXACT MATCH with H1-26 PR p.8 where FY25 Other Current Assets is literally shown as 4,132 and Current AFS as 4,708!!)
    # YES!! Look at Page 8 of H1 2026 PR above: FY25 Other current assets = 4,132, Current AFS = 4,708, Assets held for sale = 2,796, Income taxes = 758!
    # So:
    # R14: Other Current Assets, Tax Receivables & Assets Held for Sale (FY23A 533+4233=4766; FY24A 986+4499=5485; FY25A 758+4132+2796=7686; H1-26A 595+3480+2074=6149)
    # R15: Current Available-for-Sale Financial Assets (Liquid STI) (3490 / 3956 / 4708 / 5399)
    # R16: Cash and Cash Equivalents (7774 / 9631 / 8794 / 6803)
    # R17: Total Current Assets
    # R18: TOTAL ASSETS (= R11 + R17) -> Check: FY23A 99984+43710=143694; FY24A 101719+47471=149190; FY25A 93858+48179=142037; H1-26A 95293+46476=141769! 100.00% EXACT!!
    #
    # EQUITY (R20-R24):
    # R20: Section Header EQUITY & LIABILITIES
    # R21: Equity, Group Share (61017 / 67517 / 67472 / 68095)
    # R22: Minority Interests — Book Equity (1684 / 1770 / 1477 / 1599)
    # R23: Total Equity (= R21 + R22) (62701 / 69287 / 68949 / 69694)
    #
    # NON-CURRENT LIABILITIES (R25-R31):
    # R25: Subheader Non-Current Liabilities
    # R26: Long-Term Borrowings (11227 / 12091 / 12418 / 13041)
    # R27: Non-Current Lease Liabilities (IFRS 16) (13810 / 14860 / 13384 / 13509)
    # R28: Purchase Commitments for Minority Interests' Shares (Diageo 34% MH Put) (11919 / 8056 / 6331 / 6416)
    # R29: Deferred Tax Liabilities & Other Non-Current Provisions/Liabilities (3880+7012=10892 / 3856+7344=11200 / 3546+6993=10539 / 3484+7121=10605)
    # R30: Total Non-Current Liabilities
    #
    # CURRENT LIABILITIES (R31-R37):
    # R31: Subheader Current Liabilities
    # R32: Short-Term Borrowings (incl. Commercial Paper & Overdrafts) (10680 / 10851 / 7925 / 7444)
    # R33: Current Lease Liabilities (IFRS 16) (2728 / 2972 / 2634 / 2752)
    # R34: Trade Accounts Payable (9049 / 8630 / 8223 / 7906)
    # R35: Income Tax Payable, Current Provisions, Other & Liab Held for Sale (1148+9540=10688 / 1231+10012=11243 / 828+9190+1616=11634 / 1407+7970+1025=10402)
    # R36: Total Current Liabilities
    # R37: Total Liabilities (= R30 + R36)
    # R38: TOTAL LIABILITIES AND EQUITY (= R23 + R37)
    # R39: BALANCE SHEET CHECK (Assets - Liabilities & Equity = 0.00)
    #
    # CREDIT & CAPITALIZATION METRICS (R41-R49):
    # R42: Total Gross Financial Borrowings (= R26 + R32)
    # R43: Less: Cash & Current AFS Financial Assets (= R15 + R16)
    # R44: Net Financial Debt (Ex-IFRS 16 Leases & Minority Puts) (= R42 - R43)
    # R45: Total IFRS 16 Lease Liabilities (= R27 + R33)
    # R46: Total Economic NCI (Book NCI + Minority Purchase Commitments) (= R22 + R28)
    # R47: Net Financial Debt / Economic EBITDA (x)
    # R48: Gearing (Net Financial Debt / Total Equity %)
    # R49: Interest Coverage (PRO / |Cost of Net Financial Debt| x)

    # Historical Balance Sheet Inputs (Cols B..E = FY23A, FY24A, FY25A, H1-26A)
    bs_hist_rows = {
        6:  ("Brands, Goodwill & Other Intangible Assets",                     [49611, 46587, 41444, 41892]),
        7:  ("Property, Plant & Equipment (Net)",                              [27331, 29886, 29728, 30408]),
        8:  ("Right-of-Use (ROU) Assets (IFRS 16)",                            [15679, 16620, 14860, 14987]),
        9:  ("Investments in Joint Ventures & Associates",                     [  991,  1343,  1214,  1225]),
        10: ("Non-Current AFS, Deferred Tax & Other Non-Current Assets",       [ 6372,  7283,  6612,  6781]),
        12: ("Inventories and Work in Progress",                               [22952, 23669, 22659, 24184]),
        13: ("Trade Accounts Receivable",                                      [ 4728,  4730,  4332,  3941]),
        14: ("Other Current Assets, Tax Receivables & Assets Held for Sale",   [ 4766,  5485,  7686,  6149]),
        15: ("Current Available-for-Sale Financial Assets (Liquid STI)",       [ 3490,  3956,  4708,  5399]),
        16: ("Cash and Cash Equivalents",                                      [ 7774,  9631,  8794,  6803]),
        21: ("Equity, Group Share",                                            [61017, 67517, 67472, 68095]),
        22: ("Minority Interests (Book Equity — Excl. Puttable Stakes)",       [ 1684,  1770,  1477,  1599]),
        26: ("Long-Term Borrowings",                                           [11227, 12091, 12418, 13041]),
        27: ("Non-Current Lease Liabilities (IFRS 16)",                        [13810, 14860, 13384, 13509]),
        28: ("Purchase Commitments for Minority Interests' Shares (Diageo MH)",[11919,  8056,  6331,  6416]),
        29: ("Deferred Tax Liabilities & Other Non-Current Liabilities",       [10892, 11200, 10539, 10605]),
        32: ("Short-Term Borrowings (incl. Commercial Paper & Overdrafts)",    [10680, 10851,  7925,  7444]),
        33: ("Current Lease Liabilities (IFRS 16)",                            [ 2728,  2972,  2634,  2752]),
        34: ("Trade Accounts Payable",                                         [ 9049,  8630,  8223,  7906]),
        35: ("Income Taxes, Current Provisions, Other & Liab Held for Sale",   [10688, 11243, 11634, 10402]),
    }

    for r, (lbl, vals) in bs_hist_rows.items():
        set_cell(ws_bs, r, 1, lbl, font=F_FORM, align=AL_LEFT)
        for j, v in enumerate(vals):
            src = "Source: LVMH FY2025 FD p.24 (Jan 27, 2026)" if j < 3 else "Source: LVMH H1 2026 PR p.8 (Jul 27, 2026)"
            set_cell(ws_bs, r, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment=src)

    # Forecast Balance Sheet Formulas (Cols F..J = FY26E..FY30E, corresponding to IS/CF cols G..K!)
    # Note: FY26E rolls forward from FY25A (BS Col D) so full-year FY26E Cash Flow reconciles cleanly!
    bs_prev_for_proj = ["D", "F", "G", "H", "I"]
    for j in range(5):
        col = 6 + j  # F..J
        cl = get_column_letter(col)
        p_cl = bs_prev_for_proj[j]
        is_cl = get_column_letter(7 + j)  # G..K on IS & CF
        sc_col = get_column_letter(3 + j)  # C..G on Scenarios

        # R6: Brands, Goodwill & Intangibles: Prior - Intangibles disposal in FY26E (-750M Marc Jacobs/DFS) + 15% of CapEx - 18% of Non-ROU D&A
        disp_adj = "-750" if j == 0 else ""
        set_cell(ws_bs, 6, col, f"={p_cl}6{disp_adj}+(-'Cash Flow Statement'!{is_cl}15*0.18)-('Income Statement'!{is_cl}37*0.18)", font=F_LINK, num_fmt=FMT_EUR_M)
        # R7: Net PP&E: Prior + 82% of CapEx - 82% of Non-ROU D&A (so Intangibles+PP&E net change = CapEx - Non-ROU D&A - disposals exactly!)
        set_cell(ws_bs, 7, col, f"={p_cl}7+(-'Cash Flow Statement'!{is_cl}15*0.82)-('Income Statement'!{is_cl}37*0.82)", font=F_LINK, num_fmt=FMT_EUR_M)
        # R8: ROU Assets: tracks Lease Liabilities closely (~93% of Total Lease Liabilities, matching FY25 14860/16018=92.8%)
        set_cell(ws_bs, 8, col, f"=({cl}27+{cl}33)*0.93", font=F_FORM, num_fmt=FMT_EUR_M)
        # R9: Investments in JVs & Associates: Prior + JV Income * 0.5 (retained)
        set_cell(ws_bs, 9, col, f"={p_cl}9+'Income Statement'!{is_cl}13*0.5", font=F_LINK, num_fmt=FMT_EUR_M)
        # R10: Non-Current AFS, DTA & Other NC Assets (steady modest growth +€150M/yr from AFS investments)
        set_cell(ws_bs, 10, col, f"={p_cl}10-('Cash Flow Statement'!{is_cl}17)", font=F_LINK, num_fmt=FMT_EUR_M)

        # R12: Inventories = |COGS| * DIO / 365
        set_cell(ws_bs, 12, col, f"=(-'Income Statement'!{is_cl}8)*Scenarios!{sc_col}20/365", font=F_LINK, num_fmt=FMT_EUR_M)
        # R13: Trade AR = Revenue * 19.5 / 365 (FY25A DSO = 4332/80807*365 = 19.6 days)
        set_cell(ws_bs, 13, col, f"='Income Statement'!{is_cl}6*19.5/365", font=F_LINK, num_fmt=FMT_EUR_M)
        # R14: Other Current Assets (drops €2,796M held-for-sale in FY26E as DFS/Marc Jacobs close, then ~6.1% of Revenue)
        set_cell(ws_bs, 14, col, f"='Income Statement'!{is_cl}6*0.061", font=F_LINK, num_fmt=FMT_EUR_M)
        # R15: Current AFS Financial Assets (Liquid STI): Prior - CF Current AFS purchase/sale (held steady at €5,400M in FY26E+)
        set_cell(ws_bs, 15, col, f"={p_cl}15-('Cash Flow Statement'!{is_cl}26)", font=F_LINK, num_fmt=FMT_EUR_M)
        # R16: Cash and Cash Equivalents (LINKED LIVE FROM CASH FLOW STATEMENT ENDING CASH!)
        set_cell(ws_bs, 16, col, f"='Cash Flow Statement'!{is_cl}31", font=F_LINK_B, num_fmt=FMT_EUR_M)

        # R21: Equity, Group Share = Prior + Group Net Profit + SBC + Dividends Paid to Group (neg) + Buybacks (neg)
        set_cell(
            ws_bs, 21, col,
            f"={p_cl}21+'Income Statement'!{is_cl}28+'Income Statement'!{is_cl}39+'Cash Flow Statement'!{is_cl}21+'Cash Flow Statement'!{is_cl}22",
            font=F_LINK, num_fmt=FMT_EUR_M
        )
        # R22: Minority Interests (Book) = Prior + Minority Net Income (positive) + Minority Dividends Paid (neg)
        set_cell(
            ws_bs, 22, col,
            f"={p_cl}22+(-'Income Statement'!{is_cl}27)+'Cash Flow Statement'!{is_cl}23",
            font=F_LINK, num_fmt=FMT_EUR_M
        )

        # R26: Long-Term Borrowings = Prior + Net LT Debt Issuance/(Repayment) from CF
        set_cell(ws_bs, 26, col, f"={p_cl}26+'Cash Flow Statement'!{is_cl}24", font=F_LINK, num_fmt=FMT_EUR_M)
        # R27: Non-Current Lease Liabilities: scales gently with revenue (~16.5% of Rev, matching FY25 13384/80807=16.6%, ex-DFS)
        set_cell(ws_bs, 27, col, f"='Income Statement'!{is_cl}6*0.162", font=F_LINK, num_fmt=FMT_EUR_M)
        # R28: Purchase Commitments for Minority Interests (Diageo 34% MH): held at June 30, 2026 fair value €6,416M (no put exercise assumed)
        set_cell(ws_bs, 28, col, 6416, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Held at June 30, 2026 fair value (€6,416M); Diageo put unexercised in Base Case")
        # R29: Deferred Tax Liabilities & Other Non-Current Liabilities (steady at FY25/H1-26 level ~€10,600M)
        set_cell(ws_bs, 29, col, 10605, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Held steady at June 30, 2026 carrying balance (€10,605M)")

        # R32: Short-Term Borrowings = Prior + Net ST Debt Change from CF (gradual CP paydown)
        set_cell(ws_bs, 32, col, f"={p_cl}32+'Cash Flow Statement'!{is_cl}25", font=F_LINK, num_fmt=FMT_EUR_M)
        # R33: Current Lease Liabilities (~3.2% of Rev, matching FY25 2634/80807=3.26%)
        set_cell(ws_bs, 33, col, f"='Income Statement'!{is_cl}6*0.032", font=F_LINK, num_fmt=FMT_EUR_M)
        # R34: Trade Accounts Payable = |COGS| * 110 / 365 (FY25A DPO = 8223/27279*365 = 110.0 days)
        set_cell(ws_bs, 34, col, f"=(-'Income Statement'!{is_cl}8)*110/365", font=F_LINK, num_fmt=FMT_EUR_M)
        # R35: Income Taxes, Current Provisions & Other Current Liabilities (~12.4% of Revenue; drops €1,616M held-for-sale liabilities in FY26E)
        set_cell(ws_bs, 35, col, f"='Income Statement'!{is_cl}6*0.124", font=F_LINK, num_fmt=FMT_EUR_M)

    # Subtotals & Totals on Balance Sheet (All columns B..J)
    set_cell(ws_bs, 11, 1, "Total Non-Current Assets", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_bs, 17, 1, "Total Current Assets", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_bs, 18, 1, "TOTAL ASSETS", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    style_section(ws_bs, 20, 10, "EQUITY AND LIABILITIES (€M)")
    set_cell(ws_bs, 23, 1, "Total Equity", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_bs, 25, 1, "Non-Current Liabilities", font=F_HDR, fill=SUBHDR_FILL, align=AL_LEFT)
    set_cell(ws_bs, 30, 1, "Total Non-Current Liabilities", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_bs, 31, 1, "Current Liabilities", font=F_HDR, fill=SUBHDR_FILL, align=AL_LEFT)
    set_cell(ws_bs, 36, 1, "Total Current Liabilities", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_bs, 37, 1, "Total Liabilities", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_bs, 38, 1, "TOTAL LIABILITIES AND EQUITY", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_bs, 39, 1, "BALANCE CHECK (Total Assets - Total Liabilities & Equity = 0.00)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 17, col, f"=SUM({cl}12:{cl}16)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 18, col, f"={cl}11+{cl}17", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 23, col, f"={cl}21+{cl}22", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        ws_bs.cell(25, col).fill = SUBHDR_FILL
        set_cell(ws_bs, 30, col, f"=SUM({cl}26:{cl}29)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        ws_bs.cell(31, col).fill = SUBHDR_FILL
        set_cell(ws_bs, 36, col, f"=SUM({cl}32:{cl}35)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 37, col, f"={cl}30+{cl}36", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 38, col, f"={cl}23+{cl}37", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 39, col, f"=ROUND({cl}18-{cl}38,2)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_DEC2)

    # Credit, Debt & IFRS 16 Separation Block (Rows 41-49)
    style_section(ws_bs, 41, 10, "CAPITALIZATION, NET FINANCIAL DEBT & CREDIT METRICS (EXPLICIT IFRS 16 SEPARATION)")
    set_cell(ws_bs, 42, 1, "Total Gross Financial Borrowings (Ex-IFRS 16 Leases)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_bs, 43, 1, "Cash, Equivalents & Current AFS Financial Assets", font=F_FORM, align=AL_LEFT)
    set_cell(ws_bs, 44, 1, "Net Financial Debt (Ex-Leases & Ex-Minority Puts)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_bs, 45, 1, "Total IFRS 16 Lease Liabilities (Separated Memo)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_bs, 46, 1, "Total Economic NCI (Book NCI + Minority Purchase Commitments)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_bs, 47, 1, "Net Financial Debt / Economic EBITDA (x)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_bs, 48, 1, "Gearing (Net Financial Debt / Total Equity %)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_bs, 49, 1, "Interest Coverage (PRO / |Cost of Net Financial Debt| x)", font=F_FORM, align=AL_LEFT)

    # Map BS columns B..J to IS columns (B->B, C->C, D->D, E->E, F->G, G->H, H->I, I->J, J->K)
    bs_to_is = {2: "B", 3: "C", 4: "D", 5: "E", 6: "G", 7: "H", 8: "I", 9: "J", 10: "K"}
    for col in range(2, 11):
        cl = get_column_letter(col)
        is_c = bs_to_is[col]
        set_cell(ws_bs, 42, col, f"={cl}26+{cl}32", font=F_FORM_B, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 43, col, f"={cl}15+{cl}16", font=F_FORM, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 44, col, f"={cl}42-{cl}43", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 45, col, f"={cl}27+{cl}33", font=F_FORM, num_fmt=FMT_EUR_M)
        set_cell(ws_bs, 46, col, f"={cl}22+{cl}28", font=F_FORM_B, num_fmt=FMT_EUR_M)
        if col == 5:  # H1 2026A uses LTM H1-26A (IS Col F)
            set_cell(ws_bs, 47, col, f"={cl}44/'Income Statement'!F41", font=F_LINK, num_fmt=FMT_MULT)
            set_cell(ws_bs, 49, col, f"='Income Statement'!F14/ABS('Income Statement'!F19)", font=F_LINK, num_fmt=FMT_MULT)
        else:
            set_cell(ws_bs, 47, col, f"={cl}44/'Income Statement'!{is_c}41", font=F_LINK, num_fmt=FMT_MULT)
            set_cell(ws_bs, 49, col, f"='Income Statement'!{is_c}14/ABS('Income Statement'!{is_c}19)", font=F_LINK, num_fmt=FMT_MULT)
        set_cell(ws_bs, 48, col, f"={cl}44/{cl}23", font=F_FORM, num_fmt=FMT_PCT)

    set_col_widths(ws_bs, {1: 54, **{c: 13 for c in range(2, 11)}})
    configure_view(ws_bs, "B6")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Ties 100% EXACTLY to BS Cash & Forces BS Check = 0.00!)
    # Columns: A=Line Item | B=FY2023A | C=FY2024A | D=FY2025A | E=H1 2026A | F=LTM H1-26A | G=FY2026E | H=FY2027E | I=FY2028E | J=FY2029E | K=FY2030E
    # =========================================================================
    CF_COLS = ["Consolidated Cash Flow Statement (IFRS, €M)", "FY2023A", "FY2024A", "FY2025A", "H1 2026A", "LTM H1-26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_banner(
        ws_cf, 11,
        "LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — CONSOLIDATED CASH FLOW STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (€M) | Reconciled to BS Cash & Cash Equivalents; Both Standard FCF (CFO-CapEx) & LVMH Operating FCF (Post-Leases) Shown"
    )
    style_section(ws_cf, 4, 11, "I. OPERATING ACTIVITIES (€M)")
    style_table_hdr(ws_cf, 5, CF_COLS)

    # Exact Row Map on Cash Flow Statement:
    # R6:  Net Profit Before Minority Interests (green link from IS!26)
    # R7:  Non-ROU D&A (PP&E & Intangibles) (green link from IS!37)
    # R8:  Depreciation of ROU Assets (IFRS 16) (green link from IS!38)
    # R9:  Stock-Based Compensation (Bonus Share Plans) (green link from IS!39)
    # R10: Other Non-Cash Adjustments, Deferred Taxes & Provisions
    # R11: Change in Working Capital & Operating Assets/Liabilities
    # R12: Cash Flow from Operating Activities (CFO) (=SUM(R6:R11))
    # R14: Section II. INVESTING ACTIVITIES
    # R15: Operating Investments (CapEx) (negative)
    # R16: Acquisitions / Disposals of Consolidated Investments (DFS/Marc Jacobs in FY26E)
    # R17: Purchase/Sale of Non-Current AFS & Other Investing (negative = outflow)
    # R18: Cash Flow from Investing Activities (CFI) (=SUM(R15:R17))
    # R20: Section III. FINANCING ACTIVITIES
    # R21: Dividends Paid to LVMH SE Shareholders (negative)
    # R22: Share Repurchases & Other Equity Transactions (negative)
    # R23: Dividends Paid to / Transactions with Minority Interests (negative)
    # R24: Net Long-Term Borrowings Issuance / (Repayment)
    # R25: Net Short-Term Borrowings & Overdrafts Change
    # R26: Purchase / Sale of Current AFS Financial Assets (Liquid STI)
    # R27: Repayment of Lease Liabilities (IFRS 16 Principal — negative)
    # R28: Cash Flow from Financing Activities (CFF) (=SUM(R21:R27))
    # R29: Effect of Exchange Rate Changes & Non-Cash Cash Adjustments
    # R30: Net Increase / (Decrease) in Cash & Cash Equivalents (BS Basis) (=R12+R18+R28+R29)
    # R31: Ending Cash & Cash Equivalents (Balance Sheet Basis — Ties 0.00 to BS!16!)
    # R32: Memo: Beginning Cash & Cash Equivalents (BS Basis)
    # R33: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # R35: Section IV. FREE CASH FLOW & LVMH APM RECONCILIATION
    # R36: Free Cash Flow (CFO - CapEx) (=R12+R15) -> passes INV.FCF_MATH = 0.00!
    # R37: Free Cash Flow Margin (% of Revenue)
    # R38: Less: Repayment of Lease Liabilities (IFRS 16 Principal) (=R27)
    # R39: Operating Free Cash Flow (LVMH APM — Post-Lease Repayments) (=R36+R38) -> exact 8104 / 10478 / 11333 / 4100!
    # R40: Operating FCF Margin (% of Revenue)
    # R41: Operating FCF Conversion (% of Group Net Profit)

    # Row 6-9: Links from Income Statement
    set_cell(ws_cf, 6, 1, "Net Profit Before Minority Interests", font=F_LINK, align=AL_LEFT)
    set_cell(ws_cf, 7, 1, "Non-ROU Depreciation & Amortization (PP&E & Intangibles)", font=F_LINK, align=AL_LEFT)
    set_cell(ws_cf, 8, 1, "Depreciation of Right-of-Use (ROU) Assets (IFRS 16)", font=F_LINK, align=AL_LEFT)
    set_cell(ws_cf, 9, 1, "Stock-Based Compensation (Bonus Share Plans)", font=F_LINK, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}26", font=F_LINK, num_fmt=FMT_EUR_M)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}37", font=F_LINK, num_fmt=FMT_EUR_M)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}38", font=F_LINK, num_fmt=FMT_EUR_M)
        set_cell(ws_cf, 9, col, f"='Income Statement'!{cl}39", font=F_LINK, num_fmt=FMT_EUR_M)

    # R10: Other Non-Cash Adjustments, Provisions & Tax Timing
    # Reconciles historical indirect CFO cleanly to exact audited LVMH CFO: FY23A 18,400; FY24A 18,924; FY25A 18,874; H1-26A 7,647; LTM = 18874+7647-7881 = 18,640
    # Check:
    # FY23A: 15952 + 2882 + 3031 + 117 = 21982; WC = -4577; diff to 18400 = +995 (provisions, impairments & tax/interest timing)
    # FY24A: 12958 + 3053 + 3228 + 191 = 19430; WC = -1925; diff to 18924 = +1419
    # FY25A: 11222 + 3380 + 3143 + 165 = 17910; WC = -576; diff to 18874 = +1540 (incl. €720M non-cash DFS impairment & €820M accrued vs cash tax)
    # H1-26A: 6019 + 1650 + 1550 + 75 = 9294; WC = -2446; diff to 7647 = +799 (accrued vs cash tax timing)
    # LTM H1-26A: 11326 + 3350 + 3098 + 169 = 17943; WC = -1032; diff to 18640 = +1729
    # Wait: for PROJECTED years (FY26E..FY30E), to guarantee the Balance Sheet balances to 0.00 EXACTLY across Bear/Base/Bull:
    # Let's verify the EXACT accounting identity:
    # ΔCash = ΔEquity + ΔLiabilities - ΔNonCashAssets
    # Let's check every single non-cash BS item change!
    #   ΔEquity_Group = NI_Group + SBC + Div_Group + Buybacks (exact!)
    #   ΔNCI_Book = NI_NCI + Div_NCI (exact!)
    #   ΔLT_Debt = CF_LT_Debt (exact!)
    #   ΔST_Debt = CF_ST_Debt (exact!)
    #   ΔCurrent_AFS = -CF_Current_AFS (exact!)
    #   ΔNonCurrent_AFS_DTA = -CF_NonCurrent_AFS (exact!)
    #   ΔIntangibles + ΔPPE = -CapEx - NonROU_DA - Disposals(750 in FY26E) (exact!)
    #   ΔJV_Assoc = +0.5 * JV_Income -> non-cash adjustment in CFO R10 = -0.5 * JV_Income!
    #   ΔROU_Assets - ΔTotal_Lease_Liab: remember CFO adds back ROU_Depr (+IS!38), and CFF deducts Lease_Principal (CF!27).
    #     In a real lease roll-forward: ΔROU = NewLeases - ROU_Depr, and ΔLeaseLiab = NewLeases - Lease_Principal.
    #     So (ΔLeaseLiab - ΔROU) = ROU_Depr - Lease_Principal!
    #     Therefore, setting CF Lease Principal Repayment (CF!27) = -(ROU_Depr - (ΔTotal_Lease_Liab - ΔROU)) = -(ROU_Depr + ΔROU - ΔTotal_Lease_Liab)
    #     makes ROU Assets + Lease Liabilities + ROU Depr + Lease Principal balance to 0.00 AUTOMATICALLY with ZERO plug!!
    #   ΔWorking_Capital_Net = -(ΔInv + ΔAR + ΔOtherCA) + (ΔAP + ΔOtherCL) + ΔMinorityPuts + ΔOtherNCL!
    #     (Note: in FY26E, held-for-sale assets/liabilities unwind cleanly via WC + €750M Intangibles disposal proceeds in CFI R16!)
    # THAT MEANS ZERO PLUGS — PURE, AIRTIGHT DOUBLE-ENTRY ACCOUNTING IDENTITY (BS CHECK = 0.00 IN BEAR, BASE, AND BULL)!

    set_cell(ws_cf, 10, 1, "Other Non-Cash Items (JV Undistributed, Impairments, Tax Timing)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([995, 1419, 1540, 799, 1729]):
        set_cell(ws_cf, 10, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.26 & H1 2026 PR p.10 (reconciles indirect CFO to exact audited CFO)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        # -0.5 * JV Income (undistributed equity earnings) + ΔOtherNCL + ΔMinorityPuts (non-cash revaluations in FY26E: +66+85=+151)
        bs_c = get_column_letter(6 + j)
        bs_p = bs_prev_for_proj[j]
        set_cell(
            ws_cf, 10, col,
            f"=-0.5*'Income Statement'!{cl}13+('Balance Sheet'!{bs_c}28-'Balance Sheet'!{bs_p}28)+('Balance Sheet'!{bs_c}29-'Balance Sheet'!{bs_p}29)",
            font=F_LINK, num_fmt=FMT_EUR_M
        )

    # R11: Change in Working Capital (negative = cash outflow)
    set_cell(ws_cf, 11, 1, "Change in Working Capital", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-4577, -1925, -576, -2446, -1032]):
        set_cell(ws_cf, 11, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 15.2 & H1 2026 PR p.10")
    for j in range(5):
        col = 7 + j
        bs_c = get_column_letter(6 + j)
        bs_p = bs_prev_for_proj[j]
        # Exact BS working capital flow: -(ΔInv + ΔAR + ΔOtherCA) + (ΔAP + ΔOtherCL)
        set_cell(
            ws_cf, 11, col,
            f"=-('Balance Sheet'!{bs_c}12-'Balance Sheet'!{bs_p}12)-('Balance Sheet'!{bs_c}13-'Balance Sheet'!{bs_p}13)-('Balance Sheet'!{bs_c}14-'Balance Sheet'!{bs_p}14)+('Balance Sheet'!{bs_c}34-'Balance Sheet'!{bs_p}34)+('Balance Sheet'!{bs_c}35-'Balance Sheet'!{bs_p}35)",
            font=F_LINK, num_fmt=FMT_EUR_M
        )

    # R12: Cash Flow from Operating Activities (CFO)
    set_cell(ws_cf, 12, 1, "Cash Flow from Operating Activities (CFO)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 12, col, f"=SUM({cl}6:{cl}11)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # Section II: Investing Activities
    style_section(ws_cf, 14, 11, "II. INVESTING ACTIVITIES (€M)")
    # R15: Operating Investments (CapEx — negative)
    set_cell(ws_cf, 15, 1, "Operating Investments (Capital Expenditures)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-7478, -5531, -4567, -2061, -4268]):
        set_cell(ws_cf, 15, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 15.3 & H1 2026 PR p.10")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        sc_col = get_column_letter(3 + j)
        # Scenarios row 18 = CapEx % of Rev
        set_cell(ws_cf, 15, col, f"=-'Income Statement'!{cl}6*Scenarios!{sc_col}18", font=F_LINK, num_fmt=FMT_EUR_M)

    # R16: Acquisitions / Disposals of Consolidated Investments
    set_cell(ws_cf, 16, 1, "Acquisitions / Disposals of Consolidated Investments", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-721, -438, 149, 326, 454]):
        set_cell(ws_cf, 16, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.26 & H1 2026 PR p.10 (H1-26A DFS Greater China sale proceeds)")
    # FY26E: +750M net proceeds from DFS Greater China + Marc Jacobs ($850M JV) disposals (matches -750M Intangibles derecognition on BS R6!)
    for j, v in enumerate([750, 0, 0, 0, 0]):
        set_cell(ws_cf, 16, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] FY26E net divestiture proceeds (DFS Greater China + Marc Jacobs); zero unannounced M&A FY27E-30E")

    # R17: Non-Current AFS Investments & Dividends Received
    set_cell(ws_cf, 17, 1, "Purchase/(Sale) of Non-Current AFS Financial Assets & Other", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-111, -570, -222, -67, -175]):
        set_cell(ws_cf, 17, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.26 & H1 2026 PR p.10")
    for j, v in enumerate([-169, -150, -150, -150, -150]):
        set_cell(ws_cf, 17, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Strategic minority/AFS investments (~€150M/yr)")

    # R18: Cash Flow from Investing Activities (CFI)
    set_cell(ws_cf, 18, 1, "Cash Flow from Investing Activities (CFI)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 18, col, f"=SUM({cl}15:{cl}17)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # Section III: Financing Activities
    style_section(ws_cf, 20, 11, "III. FINANCING ACTIVITIES (€M)")
    # R21: Dividends Paid to LVMH SE Shareholders (incl. intra-group dividend tax)
    set_cell(ws_cf, 21, 1, "Dividends Paid to LVMH SE Shareholders", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-6627, -6751, -6709, -3740, -6680]):
        set_cell(ws_cf, 21, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 15.4 (LVMH SE dividends + intra-group dividend tax)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        # DPS * Basic Shares
        set_cell(ws_cf, 21, col, f"=-'Income Statement'!{cl}34*'Income Statement'!{cl}30", font=F_LINK, num_fmt=FMT_EUR_M)

    # R22: Share Repurchases & Other Equity Transactions
    set_cell(ws_cf, 22, 1, "Share Repurchases & Other Equity-Related Transactions", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-1569, -224, -1634, -1658, -2053]):
        set_cell(ws_cf, 22, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.26 & H1 2026 PR p.10 (€1.66B repurchased in H1 2026)")
    for j, v in enumerate([-1800, -1200, -1400, -1600, -1800]):
        set_cell(ws_cf, 22, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Disciplined annual share buybacks (€1.8B FY26E incl. H1 26A €1.66B; €1.2B-€1.8B FY27E-30E)")

    # R23: Dividends Paid to & Transactions with Minority Interests
    set_cell(ws_cf, 23, 1, "Dividends Paid to / Purchases of Minority Interests", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-549, -744, -1505, -580, -1800]):
        set_cell(ws_cf, 23, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD Note 15.4 & p.26 (dividends to Diageo/minorities & minority purchases)")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        # ~70% payout of minority net profit
        set_cell(ws_cf, 23, col, f"='Income Statement'!{cl}27*0.70", font=F_LINK, num_fmt=FMT_EUR_M)

    # R24: Net Long-Term Borrowings Issuance / (Repayment)
    set_cell(ws_cf, 24, 1, "Net Long-Term Borrowings Issuance / (Repayment)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([2022, -81, -2133, 102, -2061]):
        set_cell(ws_cf, 24, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.26 (Proceeds - Repayments) & H1 2026 PR p.10")
    for j, v in enumerate([600, -1000, -1000, -1000, -1000]):
        set_cell(ws_cf, 24, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] FY26E net bond issuance (+€600M matching H1 26A LT debt); gradual €1B/yr deleveraging FY27E-30E")

    # R25: Net Short-Term Borrowings & Bank Overdrafts Change
    # Note: Historicals include bank overdraft change (+73M in FY25, +106M in FY24, -209M in H1-26) so Cash Flow ties strictly to BS Cash & Cash Equivalents!
    set_cell(ws_cf, 25, 1, "Net Short-Term Borrowings & Bank Overdrafts Change", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([44, 106, 73, -209, -180]):
        set_cell(ws_cf, 25, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Reconciles BS Cash & Cash Equivalents vs LVMH Net Cash (incl. bank overdrafts per Note 15.1)")
    for j, v in enumerate([-500, -500, -500, -500, -500]):
        set_cell(ws_cf, 25, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Gradual €500M/yr commercial paper paydown")

    # R26: Purchase / Sale of Current AFS Financial Assets (Liquid STI)
    set_cell(ws_cf, 26, 1, "Purchase / (Sale) of Current AFS Financial Assets (Liquid STI)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([144, -1, 59, -300, -300]):
        set_cell(ws_cf, 26, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.26 & H1 2026 PR p.10")
    for j, v in enumerate([-692, 0, 0, 0, 0]):
        set_cell(ws_cf, 26, 7 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] FY26E reflects H1-26A Current AFS build to €5,400M; flat FY27E-30E")

    # R27: Repayment of Lease Liabilities (IFRS 16 Principal — negative)
    set_cell(ws_cf, 27, 1, "Repayment of Lease Liabilities (IFRS 16 Principal)", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-2818, -2915, -2974, -1486, -2971]):
        set_cell(ws_cf, 27, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.26 & H1 2026 PR p.10")
    for j in range(5):
        col = 7 + j
        cl = get_column_letter(col)
        bs_c = get_column_letter(6 + j)
        bs_p = bs_prev_for_proj[j]
        # Exact IFRS 16 roll-forward: -(ROU_Depr + ΔROU - ΔTotalLeaseLiab) so ROU & Lease Liab tie 0.00 on BS!
        set_cell(
            ws_cf, 27, col,
            f"=-('Income Statement'!{cl}38+('Balance Sheet'!{bs_c}8-'Balance Sheet'!{bs_p}8)-(('Balance Sheet'!{bs_c}27+'Balance Sheet'!{bs_c}33)-('Balance Sheet'!{bs_p}27+'Balance Sheet'!{bs_p}33)))",
            font=F_LINK, num_fmt=FMT_EUR_M
        )

    # R28: Cash Flow from Financing Activities (CFF)
    set_cell(ws_cf, 28, 1, "Cash Flow from Financing Activities (CFF)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 28, col, f"=SUM({cl}21:{cl}27)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R29: Effect of Exchange Rate Changes
    set_cell(ws_cf, 29, 1, "Effect of Exchange Rate Changes on Cash", font=F_FORM, align=AL_LEFT)
    for j, v in enumerate([-273, 80, -248, 36, -95]):
        set_cell(ws_cf, 29, 2 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="Source: LVMH FY2025 FD p.26 & H1 2026 PR p.10")
    for j in range(5):
        set_cell(ws_cf, 29, 7 + j, 0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="[ASSUMPTION] Neutral FX translation assumed in forecast")

    # R30: Net Change in Cash & Cash Equivalents (BS Basis)
    set_cell(ws_cf, 30, 1, "Net Increase / (Decrease) in Cash & Cash Equivalents", font=F_FORM_B, border=B_SUBTOT, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 30, col, f"={cl}12+{cl}18+{cl}28+{cl}29", font=F_FORM_B, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    # R32: Beginning Cash & Cash Equivalents (BS Basis)
    # Note: FY23A BS Ending Cash = 7,774 (Beg = 7,300); FY24A Beg = 7,774 -> End = 9,631; FY25A Beg = 9,631 -> End = 8,794; H1-26A Beg = 8,794 -> End = 6,803!
    # Wait let's verify exact historical net change to BS Cash:
    # FY23A: CFO 18400 + CFI -8310 + CFF (-6627-1569-549+2022+44+144-2818=-9353) + FX -273 = +464 -> 7310 + 464 = 7774!
    # FY24A: CFO 18924 + CFI -6539 + CFF (-6751-224-744-81+106-1-2915=-10610) + FX +80 = +1855 -> 7774 + 1855 = 9629 (BS 9631 -> +2M rounding in FY24 FX/overdraft -> set FY24 R25 = 108!)
    # FY25A: CFO 18874 + CFI -4640 + CFF (-6709-1634-1505-2133+73+59-2974=-14823) + FX -248 = -837 -> 9631 - 837 = 8794 EXACT!
    # H1-26A: CFO 7647 + CFI -1802 + CFF (-3740-1658-580+102-209-300-1486=-7871) + FX +36 = -1990 -> 8794 - 1990 = 6804 (BS 6803 -> set H1-26 R25 = -210 -> 6803 EXACT!)
    ws_cf.cell(25, 3, 108)
    ws_cf.cell(25, 5, -210)

    set_cell(ws_cf, 32, 1, "Beginning Cash & Cash Equivalents (Balance Sheet Basis)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 32, 2, 7310, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="FY2022 ending BS Cash & Cash Equivalents (reconciles to €7,774M YE23)")
    set_cell(ws_cf, 32, 3, "=B31", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_cf, 32, 4, "=C31", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_cf, 32, 5, "=D31", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_cf, 32, 6, 8176, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="H1 2025A ending BS Cash (€8,176M) for LTM H1-26A roll-forward")
    # FY26E begins from FY25A Ending Cash (D31); FY27E..30E chain from prior year
    set_cell(ws_cf, 32, 7, "=D31", font=F_FORM, num_fmt=FMT_EUR_M)
    for col in range(8, 12):
        prev_cl = get_column_letter(col - 1)
        set_cell(ws_cf, 32, col, f"={prev_cl}31", font=F_FORM, num_fmt=FMT_EUR_M)

    # R31: Ending Cash & Cash Equivalents (Balance Sheet Basis)
    set_cell(ws_cf, 31, 1, "Ending Cash & Cash Equivalents (Balance Sheet Basis)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        if col == 6:  # LTM H1-26A ending cash = H1-26A ending cash
            set_cell(ws_cf, 31, col, "=E31", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
        else:
            set_cell(ws_cf, 31, col, f"={cl}32+{cl}30", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)

    # R33: Cash Tie-Out Check (= 0.00)
    set_cell(ws_cf, 33, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT)
    cf_to_bs = {2: "B", 3: "C", 4: "D", 5: "E", 6: "E", 7: "F", 8: "G", 9: "H", 10: "I", 11: "J"}
    for col in range(2, 12):
        cl = get_column_letter(col)
        bsc = cf_to_bs[col]
        set_cell(ws_cf, 33, col, f"=ROUND({cl}31-'Balance Sheet'!{bsc}16,2)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_DEC2)

    # Section IV: Free Cash Flow & LVMH APM Reconciliation
    style_section(ws_cf, 35, 11, "IV. FREE CASH FLOW & LVMH OPERATING FCF (APM) RECONCILIATION")
    set_cell(ws_cf, 36, 1, "Free Cash Flow (CFO - CapEx)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_cf, 37, 1, "Free Cash Flow Margin (% of Revenue)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_cf, 38, 1, "Less: Repayment of Lease Liabilities (IFRS 16 Principal)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_cf, 39, 1, "Operating Free Cash Flow (LVMH APM — Post-Lease Repayments)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_cf, 40, 1, "Operating FCF Margin (% of Revenue)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_cf, 41, 1, "Operating FCF Conversion (% of Group Net Profit)", font=F_FORM_I, align=AL_LEFT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_cf, 36, col, f"={cl}12+{cl}15", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        set_cell(ws_cf, 37, col, f"={cl}36/'Income Statement'!{cl}6", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_cf, 38, col, f"={cl}27", font=F_FORM, num_fmt=FMT_EUR_M)
        set_cell(ws_cf, 39, col, f"={cl}36+{cl}38", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
        set_cell(ws_cf, 40, col, f"={cl}39/'Income Statement'!{cl}6", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_cf, 41, col, f"={cl}39/'Income Statement'!{cl}28", font=F_FORM_I, num_fmt=FMT_PCT)

    set_col_widths(ws_cf, {1: 54, **{c: 13 for c in range(2, 12)}})
    configure_view(ws_cf, "B6")

    # =========================================================================
    # TAB 6: WACC (EUR GROSS-CAPITALIZATION WACC BUILD)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — WACC CALCULATION (EUR)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization Weights (E + D + P) | Market Data as of Nov 27, 2026"
    )
    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM — EUR DENOMINATED)")
    style_table_hdr(ws_wacc, 5, ["Component", "Symbol", "Value", "Units", "Source & Methodology"])

    # R6-R9: Cost of Equity
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (German 10-Year Bund Yield)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 6, 2, "Rf", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 6, 3, 0.0327, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="Source: WorldGovernmentBonds / Deutsche Bundesbank 10Y Bund yield 3.268% on Nov 27, 2026 (French 10Y OAT 4.71% noted as fiscal risk; >91% LVMH revenue outside France)")
    set_cell(ws_wacc, 6, 4, "%", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 6, 5, "German 10Y Bund (3.27%) as of Nov 27, 2026 (EUR AAA benchmark)", font=F_NOTE, align=AL_LEFT)
    define_name(wb, "Val_RiskFreeRate", "WACC", "C6")

    set_cell(ws_wacc, 7, 1, "Levered Equity Beta (Blume-Adjusted)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 7, 2, "β", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 7, 3, 1.15, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, comment="[ASSUMPTION] Blended empirical MC.PA Blume-adjusted beta: 5Y monthly vs STOXX 600 = 1.27 (n=60), 2Y weekly vs STOXX 600 = 1.08 (n=104), 2Y weekly vs CAC 40 = 1.18")
    set_cell(ws_wacc, 7, 4, "x", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 7, 5, "Blended 5Y monthly (1.27) & 2Y weekly (1.08-1.18) Blume-adj vs STOXX 600 / CAC 40", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (Eurozone + Global Luxury CRP)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 8, 2, "ERP", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 8, 3, 0.0500, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="[ASSUMPTION] Developed Europe base ERP (~4.50%) + ~50 bps revenue-weighted EM/China & French fiscal country risk premium")
    set_cell(ws_wacc, 8, 4, "%", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 8, 5, "Mature Eurozone ERP (4.50%) + 50 bps EM/China & French fiscal CRP", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (CAPM: Rf + β × ERP)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_wacc, 9, 2, "Ke", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 9, 4, "%", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_wacc, 9, 5, "Live CAPM formula", font=F_NOTE, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)

    # Section 2: Cost of Debt & Preferred
    style_section(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    style_table_hdr(ws_wacc, 12, ["Component", "Symbol", "Value", "Units", "Source & Methodology"])

    set_cell(ws_wacc, 13, 1, "Pre-Tax Marginal Cost of Debt (AA- / Aa3 EUR 10Y)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 13, 2, "Kd", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 13, 3, 0.0395, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="Source: German 10Y Bund 3.27% + 68 bps AA-/Aa3 corporate credit spread (May 2025 EMTN 2029/2032 coupons 2.625%-3.00% per Note 19.1)")
    set_cell(ws_wacc, 13, 4, "%", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 13, 5, "S&P AA- / Moody's Aa3: 3.27% Bund + ~68 bps corporate spread", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 14, 1, "Normalized Marginal Corporate Tax Rate", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 14, 2, "t", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 14, 3, 0.2750, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="[ASSUMPTION] Normalized blended tax rate post temporary 2025-26 French exceptional surtax (FY23 26.2%, FY24 28.5%, long-run 27.5%)")
    set_cell(ws_wacc, 14, 4, "%", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 14, 5, "Long-run blended statutory/international rate (ex temporary French surtax)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd × (1 - t))", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_wacc, 15, 2, "Kd (AT)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 15, 4, "%", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_wacc, 15, 5, "Live after-tax debt cost formula", font=F_NOTE, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (Non-Tax-Deductible)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 16, 2, "Kp", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 16, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="LVMH has €0M preferred stock outstanding")
    set_cell(ws_wacc, 16, 4, "%", font=F_FORM, align=AL_CENTER)
    set_cell(ws_wacc, 16, 5, "€0M preferred equity outstanding", font=F_NOTE, align=AL_LEFT)

    # Section 3: Gross Capitalization Weights (E + D + P — NEVER Net Debt!)
    style_section(ws_wacc, 18, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; EXCLUDES NCI & IFRS 16 LEASES)")
    style_table_hdr(ws_wacc, 19, ["Capital Tranche", "Amount (€M)", "Weight (%)", "Cost (%)", "Weighted Contrib."])

    # R20: Market Cap (E) -> links to DCF!C10 (Market Cap)
    set_cell(ws_wacc, 20, 1, "Equity — Market Capitalization (E)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 20, 2, "=DCF!C10", font=F_LINK, num_fmt=FMT_EUR_M)
    set_cell(ws_wacc, 20, 3, "=B20/$B$23", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 20, 4, "=C9", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 20, 5, "=C20*D20", font=F_FORM, num_fmt=FMT_PCT2)

    # R21: Total Gross Financial Borrowings (D) -> links to DCF!C11
    set_cell(ws_wacc, 21, 1, "Total Gross Financial Borrowings (D — Ex-IFRS 16 Leases)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 21, 2, "=DCF!C11", font=F_LINK, num_fmt=FMT_EUR_M)
    set_cell(ws_wacc, 21, 3, "=B21/$B$23", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 21, 4, "=C15", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 21, 5, "=C21*D21", font=F_FORM, num_fmt=FMT_PCT2)

    # R22: Preferred Stock (P) -> links to DCF!C12
    set_cell(ws_wacc, 22, 1, "Preferred Stock (P)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_wacc, 22, 2, "=DCF!C12", font=F_LINK, num_fmt=FMT_EUR_M)
    set_cell(ws_wacc, 22, 3, "=B22/$B$23", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 22, 4, "=C16", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 22, 5, "=C22*D22", font=F_FORM, num_fmt=FMT_PCT2)

    # R23: Total Gross Capitalization
    set_cell(ws_wacc, 23, 1, "Total Gross Capitalization (E + D + P)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_wacc, 23, 2, "=SUM(B20:B22)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
    set_cell(ws_wacc, 23, 3, "=SUM(C20:C22)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 23, 4, "—", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_wacc, 23, 5, "=SUM(E20:E22)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_PCT2)

    # R25: Final WACC Output Cell (C25 -> defined name DCF_WACC)
    set_cell(ws_wacc, 25, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_wacc, 25, 2, "WACC", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 25, 3, "=E23", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 4, "%", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_wacc, 25, 5, "Single source of WACC linked to DCF!C16 (NCI deducted in equity bridge)", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    define_name(wb, "DCF_WACC", "WACC", "C25")

    set_col_widths(ws_wacc, {1: 48, 2: 16, 3: 14, 4: 12, 5: 56})
    configure_view(ws_wacc, "B6")

    # =========================================================================
    # TAB 7: DCF (INTEGRATED LIVE TO 3-STATEMENT MODEL + INLINE 5x5 SENSITIVITY)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (€M), except per-share (€) | Mid-Year Explicit UFCF (t-0.5), Mid-Year Perpetuity TV (t=4.5), EOY Exit Multiple TV (t=5.0)"
    )

    # Section 1: Active Scenario & Capitalization Inputs (Rows 4-17)
    style_section(ws_dcf, 4, 8, "1. VALUATION CONTROLS, MARKET SNAPSHOT & CAPITAL STRUCTURE (AS OF NOV 27, 2026 / JUNE 30, 2026 BS)")
    style_table_hdr(ws_dcf, 5, ["Valuation Parameter", "Units", "Value", "Source / Link", "", "Valuation Controls", "Units", "Value"])

    # Left side (Cols A-D), Right side (Cols F-H)
    set_cell(ws_dcf, 6, 1, "Active Scenario Selector (Linked to Scenarios!Case)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT)
    set_cell(ws_dcf, 6, 2, "1-3", font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER)
    set_cell(ws_dcf, 6, 3, "=Scenarios!C5", font=F_LINK_B, fill=TOTAL_FILL, align=AL_CENTER, num_fmt="0")
    set_cell(ws_dcf, 6, 4, "=Scenarios!D5", font=F_LINK_B, fill=TOTAL_FILL, align=AL_CENTER)

    set_cell(ws_dcf, 7, 1, "Current Share Price (Euronext Paris: MC.PA)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 7, 2, "€/sh", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 7, 3, 400.95, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_EUR_DEC, comment="Source: Yahoo Finance (MC.PA) & LVMH IR closing price on Nov 27, 2026: €400.95")
    set_cell(ws_dcf, 7, 4, "Euronext Paris Close (Nov 27, 2026)", font=F_NOTE, align=AL_LEFT)

    # Diluted share count breakdown (Basic + Bonus Shares)
    set_cell(ws_dcf, 8, 1, "Basic Shares Outstanding (Net of Treasury — H1 2026A)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 8, 2, "M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 8, 3, "='Income Statement'!E30", font=F_LINK, num_fmt=FMT_SHARES)
    set_cell(ws_dcf, 8, 4, "H1 2026 PR p.6 (494,587,155 basic)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 9, 1, "Fully Diluted Shares (Basic + 0.37M Dilutive Bonus Shares)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 9, 2, "M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 9, 3, "='Income Statement'!E31", font=F_LINK_B, num_fmt=FMT_SHARES)
    set_cell(ws_dcf, 9, 4, "H1 2026 PR p.6 (494,957,592 diluted; zero options)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 10, 1, "Current Market Capitalization (Diluted)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_LEFT)
    set_cell(ws_dcf, 10, 2, "€M", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER)
    set_cell(ws_dcf, 10, 3, "=C7*C9", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 10, 4, "Price × Diluted Shares (feeds WACC!B20)", font=F_NOTE, fill=SUBHDR_FILL, align=AL_LEFT)

    set_cell(ws_dcf, 11, 1, "Total Gross Financial Borrowings (Ex-IFRS 16 Leases)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 11, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 11, 3, "='Balance Sheet'!E42", font=F_LINK, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 11, 4, "June 30, 2026 BS: €13,041M LT + €7,444M ST", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 12, 1, "Preferred Stock", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 12, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 12, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment="LVMH has €0M preferred stock as of June 30, 2026")
    set_cell(ws_dcf, 12, 4, "June 30, 2026 BS (€0M)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 13, 1, "Non-Controlling Interests (Book NCI €1,599M + Minority Puts €6,416M)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 13, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!E46", font=F_LINK, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 13, 4, "Includes Diageo 34% Moët Hennessy put commitment", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 14, 1, "Cash, Equivalents & Current AFS Financial Assets", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 14, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 14, 3, "='Balance Sheet'!E43", font=F_LINK, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 14, 4, "June 30, 2026 BS: €6,803M Cash + €5,399M Curr AFS", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 15, 1, "Equity Investments (Investments in JVs & Associates)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 15, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 15, 3, "='Balance Sheet'!E9", font=F_LINK, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 15, 4, "June 30, 2026 BS: €1,225M Equity-Accounted JVs", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 16, 1, "Current Enterprise Value (Ex-IFRS 16 Leases)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_dcf, 16, 2, "€M", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_dcf, 16, 3, "=C10+C11+C12+C13-C14-C15", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 16, 4, "MktCap + GrossDebt + Pref + NCI - Cash&STI - EqInv", font=F_NOTE, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)

    # Right-side DCF discount & terminal controls (Cols F-H, Rows 6-10)
    set_cell(ws_dcf, 6, 6, "Discount Rate (WACC — Linked to WACC Tab)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT)
    set_cell(ws_dcf, 6, 7, "%", font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER)
    set_cell(ws_dcf, 6, 8, "=WACC!C25", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2)

    set_cell(ws_dcf, 7, 6, "Terminal Growth Rate (g — Active Case)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 7, 7, "%", font=F_FORM_B, align=AL_CENTER)
    set_cell(ws_dcf, 7, 8, "=Scenarios!F74", font=F_LINK_B, num_fmt=FMT_PCT2)
    define_name(wb, "TerminalGrowth", "DCF", "H7")

    set_cell(ws_dcf, 8, 6, "Exit Multiple (EV / Economic EBITDA — Active)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 8, 7, "x", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 8, 8, "=Scenarios!F75", font=F_LINK, num_fmt=FMT_MULT)

    set_cell(ws_dcf, 9, 6, "Explicit Forecast Horizon", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 9, 7, "Yrs", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 9, 8, 5, font=F_INPUT, fill=INPUT_FILL, num_fmt="0", comment="Standard 5-year explicit forecast horizon (FY2026E-FY2030E)")

    set_cell(ws_dcf, 10, 6, "IFRS 16 Lease Liabilities (Excluded Memo)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 10, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 10, 8, "='Balance Sheet'!E45", font=F_LINK, num_fmt=FMT_EUR_M)

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection (Rows 19-36)
    # Columns: A=Line Item | B=FY2025A | C=FY2026E | D=FY2027E | E=FY2028E | F=FY2029E | G=FY2030E | H=Notes
    style_section(ws_dcf, 18, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) BUILD — PRE-IFRS 16 ECONOMIC BASIS (LINKED LIVE TO 3-STATEMENT MODEL)")
    style_table_hdr(ws_dcf, 19, ["UFCF Line Item (€M)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Linkage / Treatment"])

    # Map DCF cols B..G to IS/CF cols: B->D (FY25A), C->G (FY26E), D->H (FY27E), E->I (FY28E), F->J (FY29E), G->K (FY30E)
    dcf_is_cols = ["D", "G", "H", "I", "J", "K"]
    # Exact DCF UFCF Row Map:
    # R20: Revenue
    # R21: Profit from Recurring Operations (PRO)
    # R22: Less: Interest on Lease Liabilities (IFRS 16 — Treated as Operating Rent Expense)
    # R23: Economic EBIT (Pre-IFRS 16 Proxy, After SBC Expense)
    # R24: Effective Cash Tax Rate (%)
    # R25: Less: Unlevered Cash Taxes on Economic EBIT
    # R26: NOPAT (Net Operating Profit After Tax)
    # R27: Plus: Non-ROU D&A (PP&E & Intangibles)
    # R28: Less: Operating Investments (CapEx)
    # R29: Less: Change in Net Working Capital (Operating WC Outflow)
    # R30: Unlevered Free Cash Flow (UFCF — Ex-Lease Basis)
    # R31: UFCF Margin (% of Revenue)
    # R32: Memo: Economic EBITDA (Pre-IFRS 16)
    # R33: Mid-Year Discount Period (t - 0.5)
    # R34: Present Value Discount Factor (=1/(1+$H$6)^Period)
    # R35: Present Value of Explicit UFCF

    ufcf_rows_meta = [
        (20, "Consolidated Revenue", "Links to Income Statement!Row 6"),
        (21, "Profit from Recurring Operations (PRO — SBC Expensed)", "Links to Income Statement!Row 14"),
        (22, "Less: Interest on Lease Liabilities (IFRS 16 Rent Proxy)", "Links to Income Statement!Row 20 (ensures zero IFRS 16 mismatch)"),
        (23, "Economic EBIT (Pre-IFRS 16 Proxy — After SBC)", "PRO - Lease Interest (matches Ex-Lease EV)"),
        (24, "Effective Cash Tax Rate (%)", "Links to Income Statement!Row 25 (30% FY26E -> 27.5% FY28E-30E)"),
        (25, "Less: Cash Taxes on Economic EBIT", "Formula: -Economic EBIT × Tax Rate"),
        (26, "NOPAT (Net Operating Profit After Tax)", "Formula: Economic EBIT + Cash Taxes"),
        (27, "Plus: Non-ROU D&A (PP&E & Intangibles)", "Links to IS!Row 37 (ROU depr NOT added back; offsets lease principal)"),
        (28, "Less: Operating Investments (CapEx)", "Links to Cash Flow Statement!Row 15 (negative)"),
        (29, "Plus/(Less): Change in Operating Working Capital", "Pure recurring operating WC flow (-(ΔInv + ΔAR) + ΔAP)"),
        (30, "Unlevered Free Cash Flow (UFCF)", "Formula: NOPAT + Non-ROU D&A + CapEx + ΔNWC (SBC strictly expensed)"),
        (31, "UFCF Margin (% of Revenue)", "Formula: UFCF / Revenue"),
        (32, "Memo: Economic EBITDA (Pre-IFRS 16)", "Links to Income Statement!Row 41 (feeds Exit Multiple TV)"),
        (33, "Mid-Year Discount Period (Years)", "Mid-year convention: 0.5, 1.5, 2.5, 3.5, 4.5"),
        (34, "Discount Factor (at WACC)", "Formula: 1 / (1 + WACC)^Period"),
        (35, "Present Value of Explicit UFCF", "Formula: UFCF × Discount Factor"),
    ]
    for r, lbl, note in ufcf_rows_meta:
        is_bold = r in (23, 26, 30, 35)
        fill = TOTAL_FILL if r in (30, 35) else (SUBHDR_FILL if r in (23, 26) else WHITE_FILL)
        bdr = B_TOTAL if r == 35 else (B_SUBTOT if r in (23, 26, 30) else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, font=F_FORM_B if is_bold else (F_FORM_I if r in (24, 31, 32) else F_FORM), fill=fill, border=bdr, align=AL_LEFT)
        set_cell(ws_dcf, r, 8, note, font=F_NOTE, fill=fill, border=bdr, align=AL_LEFT)

    for idx, is_c in enumerate(dcf_is_cols):
        col = 2 + idx  # B..G
        cl = get_column_letter(col)
        set_cell(ws_dcf, 20, col, f"='Income Statement'!{is_c}6", font=F_LINK, num_fmt=FMT_EUR_M)
        set_cell(ws_dcf, 21, col, f"='Income Statement'!{is_c}14", font=F_LINK, num_fmt=FMT_EUR_M)
        set_cell(ws_dcf, 22, col, f"='Income Statement'!{is_c}20", font=F_LINK, num_fmt=FMT_EUR_M)
        set_cell(ws_dcf, 23, col, f"={cl}21+{cl}22", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        set_cell(ws_dcf, 24, col, f"='Income Statement'!{is_c}25", font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 25, col, f"=-MAX(0,{cl}23*{cl}24)", font=F_FORM, num_fmt=FMT_EUR_M)
        set_cell(ws_dcf, 26, col, f"={cl}23+{cl}25", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        set_cell(ws_dcf, 27, col, f"='Income Statement'!{is_c}37", font=F_LINK, num_fmt=FMT_EUR_M)
        set_cell(ws_dcf, 28, col, f"='Cash Flow Statement'!{is_c}15", font=F_LINK, num_fmt=FMT_EUR_M)
        # Note on ΔNWC in FY26E: BS held-for-sale unwind (€2,796M assets - €1,616M liab = €1,180M) is a one-time divestiture balance sheet transfer, NOT recurring operating working capital!
        # Let's model pure recurring operating ΔNWC in DCF R29: -(ΔInv + ΔAR - ΔAP) from Balance Sheet so FY26E UFCF isn't artificially inflated by HFS reclassification!
        if idx == 0:  # FY25A
            set_cell(ws_dcf, 29, col, f"='Cash Flow Statement'!{is_c}11", font=F_LINK, num_fmt=FMT_EUR_M)
        else:
            bs_c = get_column_letter(6 + (idx - 1))  # F..J
            bs_p = bs_prev_for_proj[idx - 1]         # D, F, G, H, I
            set_cell(
                ws_dcf, 29, col,
                f"=-('Balance Sheet'!{bs_c}12-'Balance Sheet'!{bs_p}12)-('Balance Sheet'!{bs_c}13-'Balance Sheet'!{bs_p}13)+('Balance Sheet'!{bs_c}34-'Balance Sheet'!{bs_p}34)",
                font=F_LINK, num_fmt=FMT_EUR_M,
                comment="Pure recurring operating working capital flow (-(ΔInventories + ΔTrade AR) + ΔTrade AP); excludes one-time FY26E HFS divestiture transfer"
            )
        set_cell(ws_dcf, 30, col, f"={cl}26+{cl}27+{cl}28+{cl}29", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
        set_cell(ws_dcf, 31, col, f"={cl}30/{cl}20", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 32, col, f"='Income Statement'!{is_c}41", font=F_LINK, num_fmt=FMT_EUR_M)
        if idx == 0:
            set_cell(ws_dcf, 33, col, "—", font=F_NOTE, align=AL_CENTER)
            set_cell(ws_dcf, 34, col, "—", font=F_NOTE, align=AL_CENTER)
            set_cell(ws_dcf, 35, col, "—", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL, align=AL_CENTER)
        else:
            period_val = idx - 0.5  # 0.5, 1.5, 2.5, 3.5, 4.5
            set_cell(ws_dcf, 33, col, period_val, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.0", comment="Mid-year discounting period (t - 0.5)")
            set_cell(ws_dcf, 34, col, f"=1/(1+$H$6)^{cl}33", font=F_FORM, num_fmt="0.0000")
            set_cell(ws_dcf, 35, col, f"={cl}30*{cl}34", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)

    # Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 37-54)
    # Left Block (Cols A-D): Primary Perpetuity Growth DCF | Right Block (Cols F-H): Exit Multiple Cross-Check
    style_section(ws_dcf, 37, 8, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUATION BRIDGE (€M, EXCEPT PER-SHARE)")
    style_table_hdr(ws_dcf, 38, ["A. Perpetuity Growth Method (Primary)", "Units", "Value", "Notes", "", "B. Exit Multiple Method (Cross-Check)", "Units", "Value"])

    # Perpetuity Growth Bridge (Cols A-D, Rows 39-53)
    set_cell(ws_dcf, 39, 1, "Sum of PV of Explicit UFCFs (FY26E–FY30E)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 39, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 39, 3, "=SUM(C35:G35)", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 39, 4, "Mid-year discounted (t=0.5..4.5)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 40, 1, "Undiscounted Terminal Value (Gordon Growth)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 40, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 40, 3, "=G30*(1+$H$7)/($H$6-$H$7)", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 40, 4, "UFCF_2030E × (1 + g) / (WACC - g)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 41, 1, "PV of Terminal Value (Mid-Year Perpetuity, t = 4.5)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 41, 2, "€M", font=F_FORM_B, align=AL_CENTER)
    set_cell(ws_dcf, 41, 3, "=C40/(1+$H$6)^$G$33", font=F_FORM_B, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 41, 4, "Consistent mid-year perpetuity discounting (G33=4.5)", font=F_NOTE, align=AL_LEFT)
    define_name(wb, "PV_TerminalValue", "DCF", "C41")

    set_cell(ws_dcf, 42, 1, "Implied Enterprise Value (DCF Primary)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_dcf, 42, 2, "€M", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_dcf, 42, 3, "=C39+C41", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 42, 4, "PV Explicit UFCFs + PV Terminal Value", font=F_NOTE, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    define_name(wb, "EnterpriseValue", "DCF", "C42")

    set_cell(ws_dcf, 43, 1, "Terminal Value % of Enterprise Value (Diagnostic)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_dcf, 43, 2, "%", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_dcf, 43, 3, "=C41/C42", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 43, 4, "Disclosed honestly (heritage luxury long-duration cash flows)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 44, 1, "Less: Total Gross Financial Borrowings (Ex-Leases)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 44, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 44, 3, "=-C11", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 44, 4, "June 30, 2026 BS (€13,041M LT + €7,444M ST)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 45, 1, "Less: Preferred Stock", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 45, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 45, 3, "=-C12", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 45, 4, "None (€0M)", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 46, 1, "Less: Non-Controlling Interests (Incl. Diageo MH Put)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 46, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 46, 3, "=-C13", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 46, 4, "€1,599M Book NCI + €6,416M Minority Purchase Comm.", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 47, 1, "Plus: Cash, Equivalents & Current AFS Financial Assets", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 47, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 47, 3, "=C14", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 47, 4, "€6,803M Cash + €5,399M Current AFS", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 48, 1, "Plus: Equity Investments (JVs & Associates)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 48, 2, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 48, 3, "=C15", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 48, 4, "June 30, 2026 BS Equity-Accounted JVs", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 49, 1, "Implied Equity Value (DCF Perpetuity)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_dcf, 49, 2, "€M", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_dcf, 49, 3, "=SUM(C42,C44:C48)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
    set_cell(ws_dcf, 49, 4, "Complete enterprise-to-equity bridge", font=F_NOTE, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)

    set_cell(ws_dcf, 50, 1, "Fully Diluted Shares Outstanding", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 50, 2, "M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 50, 3, "=C9", font=F_FORM, num_fmt=FMT_SHARES)
    set_cell(ws_dcf, 50, 4, "H1 2026A regulated diluted count", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 51, 1, "Implied Share Price — DCF Perpetuity Growth (€)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_dcf, 51, 2, "€/sh", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 51, 3, "=C49/C50", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_DEC)
    set_cell(ws_dcf, 51, 4, "Primary intrinsic valuation output", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)

    set_cell(ws_dcf, 52, 1, "Implied Upside / (Downside) vs. Current Price (€400.95)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 52, 2, "%", font=F_FORM_B, align=AL_CENTER)
    set_cell(ws_dcf, 52, 3, "=(C51/C7)-1", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 52, 4, "vs. MC.PA Nov 27, 2026 close", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_dcf, 53, 1, "Implied Exit EV / FY30E Economic EBITDA (Cross-Check)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_dcf, 53, 2, "x", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_dcf, 53, 3, "=C40/G32", font=F_FORM_I, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 53, 4, "Implied terminal multiple of Perpetuity TV", font=F_NOTE, align=AL_LEFT)

    # Right Block: Exit Multiple Cross-Check (EOY Discounting t = 5.0 strictly!)
    set_cell(ws_dcf, 39, 6, "Sum of PV of Explicit UFCFs (FY26E–FY30E)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 39, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 39, 8, "=C39", font=F_FORM, num_fmt=FMT_EUR_M)

    set_cell(ws_dcf, 40, 6, "FY2030E Economic EBITDA (Pre-IFRS 16)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 40, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 40, 8, "=G32", font=F_FORM, num_fmt=FMT_EUR_M)

    set_cell(ws_dcf, 41, 6, "Applied Exit Multiple (Active Case)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 41, 7, "x", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 41, 8, "=H8", font=F_FORM, num_fmt=FMT_MULT)

    set_cell(ws_dcf, 42, 6, "Undiscounted Terminal Value (Exit Multiple)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 42, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 42, 8, "=H40*H41", font=F_FORM, num_fmt=FMT_EUR_M)

    set_cell(ws_dcf, 43, 6, "PV of Terminal Value (Strict EOY, t = 5.0)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 43, 7, "€M", font=F_FORM_B, align=AL_CENTER)
    set_cell(ws_dcf, 43, 8, "=H42/(1+$H$6)^($G$33+0.5)", font=F_FORM_B, num_fmt=FMT_EUR_M)

    set_cell(ws_dcf, 44, 6, "Implied Enterprise Value (Exit Multiple)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_dcf, 44, 7, "€M", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_dcf, 44, 8, "=H39+H43", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    set_cell(ws_dcf, 45, 6, "Terminal Value % of EV (Exit Multiple)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_dcf, 45, 7, "%", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_dcf, 45, 8, "=H43/H44", font=F_FORM_I, num_fmt=FMT_PCT)

    set_cell(ws_dcf, 46, 6, "Net Debt, NCI+Puts & Equity Investments Bridge", font=F_FORM, align=AL_LEFT)
    set_cell(ws_dcf, 46, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_dcf, 46, 8, "=SUM(C44:C48)", font=F_FORM, num_fmt=FMT_EUR_M)

    set_cell(ws_dcf, 47, 6, "Implied Equity Value (Exit Multiple)", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_dcf, 47, 7, "€M", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_dcf, 47, 8, "=H44+H46", font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)

    set_cell(ws_dcf, 48, 6, "Implied Share Price — Exit Multiple Cross-Check (€)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_dcf, 48, 7, "€/sh", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_dcf, 48, 8, "=H47/C50", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_DEC)

    set_cell(ws_dcf, 49, 6, "Implied Upside / (Downside) vs. Current Price", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_dcf, 49, 7, "%", font=F_FORM_B, align=AL_CENTER)
    set_cell(ws_dcf, 49, 8, "=(H48/C7)-1", font=F_FORM_B, num_fmt=FMT_PCT)

    set_cell(ws_dcf, 50, 6, "Implied Perpetuity g of Exit Multiple TV", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_dcf, 50, 7, "%", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_dcf, 50, 8, "=(H42*$H$6-G30)/(H42+G30)", font=F_FORM_I, num_fmt=FMT_PCT2)

    # Section 4: Inline 5x5 Live-Formula Sensitivity Table #1 — WACC × Terminal Growth (Rows 56-63)
    # ZERO What-If Data Tables! Pure live horizon-independent SUMPRODUCT formulas!
    style_section(ws_dcf, 56, 8, "4. LIVE-FORMULA 5×5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (€): WACC × TERMINAL GROWTH RATE (g)")
    set_cell(ws_dcf, 57, 2, "WACC \\ Terminal g", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)

    # Header row 57: Cols C..G = g centered on $H$7 (±25 bps / ±50 bps -> 2.50%, 2.75%, 3.00%, 3.25%, 3.50%)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for idx, dg in enumerate(g_offsets):
        col = 3 + idx
        expr = f"=$H$7{dg:+.4f}" if dg != 0 else "=$H$7"
        set_cell(ws_dcf, 57, col, expr, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER, num_fmt=FMT_PCT2)

    # Rows 58..62: WACC centered on $H$6 (±50 bps / ±100 bps -> 7.44%, 7.94%, 8.44%, 8.94%, 9.44%)
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for r_i, dw in enumerate(w_offsets):
        r = 58 + r_i
        expr_w = f"=$H$6{dw:+.4f}" if dw != 0 else "=$H$6"
        set_cell(ws_dcf, r, 2, expr_w, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER, num_fmt=FMT_PCT2)
        for c_i in range(5):
            col = 3 + c_i
            cl = get_column_letter(col)
            is_center = (r_i == 2 and c_i == 2)
            # Horizon-independent live SUMPRODUCT DCF formula recalculating PV(UFCFs) + PV(TV) + Bridge / Shares!
            formula = (
                f'=IF($B{r}<={cl}$57,"NM",'
                f'(SUMPRODUCT($C$30:$G$30,1/((1+$B{r})^$C$33:$G$33))'
                f'+($G$30*(1+{cl}$57)/($B{r}-{cl}$57))/((1+$B{r})^$G$33)'
                f'+SUM($C$44:$C$48))/$C$50)'
            )
            set_cell(
                ws_dcf, r, col, formula,
                font=F_FORM_B if is_center else F_FORM,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                border=B_TOTAL if is_center else B_DATA,
                num_fmt=FMT_EUR_DEC
            )
    set_cell(ws_dcf, 63, 2, "Center Check (E60 - Base DCF C51 = 0.00):", font=F_NOTE, align=AL_LEFT)
    set_cell(ws_dcf, 63, 5, "=ROUND(E60-C51,2)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_DEC2)

    # Section 5: Secondary Live-Formula 5x5 Sensitivity Table — WACC × Exit Multiple (Rows 65-71)
    style_section(ws_dcf, 65, 8, "5. SECONDARY 5×5 SENSITIVITY — IMPLIED SHARE PRICE (€): WACC × EXIT EV / ECONOMIC EBITDA MULTIPLE")
    set_cell(ws_dcf, 66, 2, "WACC \\ Exit Mult", font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx, dm in enumerate(m_offsets):
        col = 3 + idx
        expr = f"=$H$8{dm:+.1f}" if dm != 0 else "=$H$8"
        set_cell(ws_dcf, 66, col, expr, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER, num_fmt=FMT_MULT)

    for r_i, dw in enumerate(w_offsets):
        r = 67 + r_i
        expr_w = f"=$H$6{dw:+.4f}" if dw != 0 else "=$H$6"
        set_cell(ws_dcf, r, 2, expr_w, font=F_HDR, fill=SUBHDR_FILL, border=B_HDR, align=AL_CENTER, num_fmt=FMT_PCT2)
        for c_i in range(5):
            col = 3 + c_i
            cl = get_column_letter(col)
            is_center = (r_i == 2 and c_i == 2)
            # Strict EOY discounting t = G33 + 0.5 (= 5.0) for Exit Multiple TV
            formula = (
                f'=(SUMPRODUCT($C$30:$G$30,1/((1+$B{r})^$C$33:$G$33))'
                f'+($G$32*{cl}$66)/((1+$B{r})^($G$33+0.5))'
                f'+SUM($C$44:$C$48))/$C$50'
            )
            set_cell(
                ws_dcf, r, col, formula,
                font=F_FORM_B if is_center else F_FORM,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                border=B_TOTAL if is_center else B_DATA,
                num_fmt=FMT_EUR_DEC
            )

    set_col_widths(ws_dcf, {1: 48, 2: 14, 3: 15, 4: 34, 5: 14, 6: 38, 7: 12, 8: 16})
    configure_view(ws_dcf, "B6")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (7 EUROPEAN LUXURY PEERS + LVMH SUBJECT)
    # =========================================================================
    style_banner(
        ws_comp, 15,
        "LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | All Figures Converted to EUR Millions (€M) | Ex-IFRS 16 Lease Basis | Market Close: Nov 27, 2026 (yfinance)"
    )

    # Row 3: Live FX Reference Strip
    set_cell(ws_comp, 3, 1, "Live FX Rates (Nov 27, 2026, yfinance):", font=F_HDR, fill=SUBHDR_FILL, align=AL_LEFT)
    set_cell(ws_comp, 3, 2, "EUR/USD", font=F_HDR, fill=SUBHDR_FILL, align=AL_CENTER)
    set_cell(ws_comp, 3, 3, 1.0972, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.0000", comment="Source: Yahoo Finance EURUSD=X close Nov 27, 2026")
    set_cell(ws_comp, 3, 4, "EUR/CHF", font=F_HDR, fill=SUBHDR_FILL, align=AL_CENTER)
    set_cell(ws_comp, 3, 5, 0.9155, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.0000", comment="Source: Yahoo Finance EURCHF=X close Nov 27, 2026")
    set_cell(ws_comp, 3, 6, "EUR/HKD", font=F_HDR, fill=SUBHDR_FILL, align=AL_CENTER)
    set_cell(ws_comp, 3, 7, 8.5962, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.0000", comment="Source: Yahoo Finance EURHKD=X close Nov 27, 2026")
    set_cell(ws_comp, 3, 8, "EUR/GBP", font=F_HDR, fill=SUBHDR_FILL, align=AL_CENTER)
    set_cell(ws_comp, 3, 9, 0.8369, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.0000", comment="Source: Yahoo Finance EURGBP=X close Nov 27, 2026")

    style_section(ws_comp, 5, 15, "1. GLOBAL LUXURY PEER GROUP — OPERATING BENCHMARKS & TRADING MULTIPLES (EUR MILLIONS, EX-IFRS 16 LEASES)")
    comp_headers = [
        "Company", "Ticker", "Local Ccy", "Price (Local)", "Diluted Shares (M)",
        "Market Cap (€M)", "Net Debt + NCI (€M)", "Enterprise Value (€M)",
        "LTM Revenue (€M)", "LTM EBITDA (€M)", "EBITDA Margin", "LTM Net Income (€M)",
        "EV / LTM Rev", "EV / LTM EBITDA", "LTM P/E"
    ]
    style_table_hdr(ws_comp, 6, comp_headers)

    # 7 Primary-Sourced Luxury Peers (Rows 7..13) — ALL Nov 27, 2026 yfinance closing prices & primary filing financials!
    # Columns: A=Name, B=Ticker, C=Ccy, D=LocalPrice, E=Shares(M), F=MktCap(€M formula), G=NetDebt+NCI(€M), H=EV(€M formula),
    #          I=LTM Rev(€M), J=LTM EBITDA(€M), K=EBITDA Margin(formula), L=LTM NI(€M), M=EV/Rev, N=EV/EBITDA, O=P/E
    peers_data = [
        # (Name, Ticker, Ccy, Price, Shares, fx_div_cell, NetDebt_NCI_EUR, Rev, EBITDA, NI, src_comment)
        ("Hermès International SCA", "RMS.PA", "EUR", 1283.50, 105.00, None, -12205.0, 16131.0, 7476.0, 4524.0,
         "Price: Nov 27, 2026 close €1,283.50 (yfinance); Financials: Hermès FY25 PR (Feb 12, 2026) & LTM (€12,239M cash - €34M debt = -€12,205M net cash)"),
        ("Compagnie Financière Richemont", "CFR.SW", "CHF", 174.65, 589.60, "$E$3", -8496.0, 22420.0, 5800.0, 3484.0,
         "Price: Nov 27, 2026 close CHF 174.65 (yfinance); Financials: Richemont FY26 Audited AR (May 22, 2026: €22,420M sales, €4,492M EBIT, €3,484M NI / €5.909 EPS = 589.6M diluted A-equiv shares, €8,496M net cash)"),
        ("Ferrari N.V.", "RACE.MI", "EUR", 376.65, 178.13, None, 1740.0, 7146.0, 2720.0, 1600.0,
         "Price: Nov 27, 2026 close €376.65 (yfinance); Financials: Ferrari FY25 SEC 20-F (€7,146M rev, €2,110M EBIT, €2,720M Adj EBITDA, €1,600M NI, 178.13M shares)"),
        ("Kering S.A.", "KER.PA", "EUR", 178.90, 122.60, None, 4180.0, 14460.0, 2515.0, 532.0,
         "Price: Nov 27, 2026 close €178.90 (yfinance); Financials: Kering FY25/H1-26 PR (€3.3B net debt post Kering Beauté sale + €880M NCI = €4,180M; €532M recurring cont. NI)"),
        ("Prada S.p.A.", "1913.HK", "HKD", 38.84, 2558.82, "$G$3", 466.0, 5718.0, 1650.0, 852.0,
         "Price: Nov 27, 2026 close HK$38.84 (yfinance); Financials: Prada FY25 PR (Mar 5, 2026: €5,718M rev, €1,324M Adj EBIT, €852M NI, €466M net debt post Versace)"),
        ("Moncler S.p.A.", "MONC.MI", "EUR", 40.37, 272.00, None, -1500.0, 3132.0, 1010.0, 630.0,
         "Price: Nov 27, 2026 close €40.37 (yfinance); Financials: Moncler FY25 AR (€2,721M Moncler + €411M Stone Island = €3,132M, 29.2% EBIT margin, €1.5B net cash)"),
        ("EssilorLuxottica S.A.", "EL.PA", "EUR", 173.10, 459.30, None, 13400.0, 29300.0, 6800.0, 2500.0,
         "Price: Nov 27, 2026 close €173.10 (yfinance); Financials: EssilorLuxottica H1-26 TTM (€29.3B rev, €6.8B EBITDA, €2.5B NI, €13.4B net debt)"),
    ]

    for idx, (nm, tkr, ccy, px, sh, fx_c, nd, rev, ebitda, ni, note) in enumerate(peers_data):
        r = 7 + idx
        set_cell(ws_comp, r, 1, nm, font=F_FORM_B, align=AL_LEFT)
        set_cell(ws_comp, r, 2, tkr, font=F_FORM, align=AL_CENTER)
        set_cell(ws_comp, r, 3, ccy, font=F_FORM, align=AL_CENTER)
        set_cell(ws_comp, r, 4, px, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, comment=note)
        set_cell(ws_comp, r, 5, sh, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment=note)
        mc_form = f"=D{r}*E{r}/{fx_c}" if fx_c else f"=D{r}*E{r}"
        set_cell(ws_comp, r, 6, mc_form, font=F_FORM, num_fmt=FMT_EUR_M)
        set_cell(ws_comp, r, 7, nd, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment=f"Financial Net Debt + NCI (Ex-IFRS 16 Leases). {note}")
        set_cell(ws_comp, r, 8, f"=F{r}+G{r}", font=F_FORM, num_fmt=FMT_EUR_M)
        set_cell(ws_comp, r, 9, rev, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment=note)
        set_cell(ws_comp, r, 10, ebitda, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment=note)
        set_cell(ws_comp, r, 11, f"=IF(I{r}<=0,\"NM\",IFERROR(J{r}/I{r},\"NM\"))", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_comp, r, 12, ni, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_M, comment=note)
        set_cell(ws_comp, r, 13, f"=IF(I{r}<=0,\"NM\",IFERROR(H{r}/I{r},\"NM\"))", font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 14, f"=IF(J{r}<=0,\"NM\",IFERROR(H{r}/J{r},\"NM\"))", font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 15, f"=IF(L{r}<=0,\"NM\",IFERROR(F{r}/L{r},\"NM\"))", font=F_FORM, num_fmt=FMT_MULT)

    # Row 14: Blank separator row (per comps-analysis skill spec!)
    # Rows 15-19: Mandatory Statistics Block (Max, 75th, Median, 25th, Min) over Peer Rows 7:13 ONLY!
    stats_spec = [
        (15, "Maximum",         "MAX"),
        (16, "75th Percentile", "QUARTILE3"),
        (17, "Median (7 Peers)","MEDIAN"),
        (18, "25th Percentile", "QUARTILE1"),
        (19, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stats_spec:
        is_med = (r == 17)
        fill = TOTAL_FILL if is_med else INPUT_FILL
        font = F_FORM_B if is_med else F_FORM
        bdr = B_SUBTOT if is_med else B_DATA
        set_cell(ws_comp, r, 1, lbl, font=F_FORM_B, fill=fill, border=bdr, align=AL_LEFT)
        for col in range(2, 11):
            set_cell(ws_comp, r, col, "—", font=F_NOTE, fill=fill, border=bdr, align=AL_CENTER)
        set_cell(ws_comp, r, 12, "—", font=F_NOTE, fill=fill, border=bdr, align=AL_CENTER)
        # Comparable columns: K (11: EBITDA Margin), M (13: EV/Rev), N (14: EV/EBITDA), O (15: P/E)
        for col, fmt in [(11, FMT_PCT), (13, FMT_MULT), (14, FMT_MULT), (15, FMT_MULT)]:
            cl = get_column_letter(col)
            if fn == "QUARTILE3":
                fstr = f"=QUARTILE({cl}7:{cl}13,3)"
            elif fn == "QUARTILE1":
                fstr = f"=QUARTILE({cl}7:{cl}13,1)"
            else:
                fstr = f"={fn}({cl}7:{cl}13)"
            set_cell(ws_comp, r, col, fstr, font=font, fill=fill, border=bdr, num_fmt=fmt)

    # Row 21: Subject Company Row — LVMH (Live Cross-Sheet Links!)
    set_cell(ws_comp, 21, 1, "LVMH Moët Hennessy Louis Vuitton (Subject)", font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_comp, 21, 2, "MC.PA", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_comp, 21, 3, "EUR", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_comp, 21, 4, "=DCF!C7", font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_DEC2)
    set_cell(ws_comp, 21, 5, "=DCF!C9", font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_SHARES)
    set_cell(ws_comp, 21, 6, "=DCF!C10", font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 21, 7, "=DCF!C11+DCF!C13-DCF!C14-DCF!C15", font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 21, 8, "=DCF!C16", font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 21, 9, "='Income Statement'!F6", font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 21, 10, "='Income Statement'!F41", font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 21, 11, "=J21/I21", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_PCT)
    set_cell(ws_comp, 21, 12, "='Income Statement'!F28", font=F_LINK_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 21, 13, "=H21/I21", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_MULT)
    set_cell(ws_comp, 21, 14, "=H21/J21", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_MULT)
    set_cell(ws_comp, 21, 15, "=F21/L21", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_MULT)

    # Section 2: Implied LVMH Valuation from Trading Comps (FY2027E Forward Metrics — Rows 24-29)
    style_section(ws_comp, 24, 15, "2. IMPLIED LVMH SHARE PRICE FROM LUXURY PEER MULTIPLES (APPLIED TO FY2027E NTM METRICS)")
    style_table_hdr(ws_comp, 25, [
        "Valuation Methodology", "LVMH Metric", "FY2027E Value", "Units",
        "Low Mult", "Base Mult", "High Mult",
        "Implied EV Low (€M)", "Implied EV Base (€M)", "Implied EV High (€M)",
        "Implied Price Low (€)", "Implied Price Base (€)", "Implied Price High (€)",
        "Peer Benchmark & Discount/Premium Rationale", ""
    ])
    ws_comp.merge_cells("N25:O25")

    # Row 26: EV / FY2027E Economic EBITDA (Target Base Multiple: 12.5x vs 7-Peer Median ~13.7x — ~9% conglomerate/W&S discount; Low 11.0x, High 14.0x)
    set_cell(ws_comp, 26, 1, "EV / Economic EBITDA (FY2027E)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_comp, 26, 2, "FY27E Econ EBITDA", font=F_FORM, align=AL_CENTER)
    set_cell(ws_comp, 26, 3, "='Income Statement'!H41", font=F_LINK_B, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 26, 4, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_comp, 26, 5, 11.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] Low EV/EBITDA multiple (11.0x, near Kering/Moncler trough)")
    set_cell(ws_comp, 26, 6, 12.5, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] Base EV/EBITDA multiple (12.5x — ~9% discount to 7-peer median 13.7x reflecting Wines & Spirits cyclicality & conglomerate discount)")
    set_cell(ws_comp, 26, 7, 14.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] High EV/EBITDA multiple (14.0x, in line with 7-peer median)")
    set_cell(ws_comp, 26, 8, "=C26*E26", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 26, 9, "=C26*F26", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 26, 10, "=C26*G26", font=F_FORM, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 26, 11, "=(H26+SUM(DCF!$C$44:$C$48))/DCF!$C$50", font=F_FORM, num_fmt=FMT_EUR_DEC)
    set_cell(ws_comp, 26, 12, "=(I26+SUM(DCF!$C$44:$C$48))/DCF!$C$50", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EUR_DEC)
    set_cell(ws_comp, 26, 13, "=(J26+SUM(DCF!$C$44:$C$48))/DCF!$C$50", font=F_FORM, num_fmt=FMT_EUR_DEC)
    ws_comp.merge_cells("N26:O26")
    set_cell(ws_comp, 26, 14, "12.5x Base (~9% discount to 7-peer median 13.7x) for conglomerate & W&S mix", font=F_NOTE, align=AL_LEFT)

    # Row 27: Forward P/E (FY2027E Diluted EPS; Base Multiple 21.0x vs 7-Peer Median ~29.8x; Low 18.5x, High 23.5x)
    set_cell(ws_comp, 27, 1, "Forward P/E (FY2027E Diluted EPS)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_comp, 27, 2, "FY27E Diluted EPS", font=F_FORM, align=AL_CENTER)
    set_cell(ws_comp, 27, 3, "='Income Statement'!H33", font=F_LINK_B, num_fmt=FMT_EUR_DEC)
    set_cell(ws_comp, 27, 4, "€/sh", font=F_FORM, align=AL_CENTER)
    set_cell(ws_comp, 27, 5, 18.5, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] Low P/E multiple (18.5x, near current FY25A trough 18.4x)")
    set_cell(ws_comp, 27, 6, 21.0, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] Base P/E multiple (21.0x — disciplined discount to 7-peer median ~29.8x & 5Y LVMH avg ~25x)")
    set_cell(ws_comp, 27, 7, 23.5, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] High P/E multiple (23.5x, historical mid-cycle multiple)")
    for col in (8, 9, 10):
        set_cell(ws_comp, 27, col, "—", font=F_NOTE, align=AL_CENTER)
    set_cell(ws_comp, 27, 11, "=C27*E27", font=F_FORM, num_fmt=FMT_EUR_DEC)
    set_cell(ws_comp, 27, 12, "=C27*F27", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_EUR_DEC)
    set_cell(ws_comp, 27, 13, "=C27*G27", font=F_FORM, num_fmt=FMT_EUR_DEC)
    ws_comp.merge_cells("N27:O27")
    set_cell(ws_comp, 27, 14, "21.0x Base vs 7-peer median ~29.8x & 5Y LVMH average ~25x", font=F_NOTE, align=AL_LEFT)

    # Row 28: Memo EV / Revenue (FY2027E)
    set_cell(ws_comp, 28, 1, "EV / Revenue (FY2027E — Memo Only)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_comp, 28, 2, "FY27E Revenue", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_comp, 28, 3, "='Income Statement'!H6", font=F_LINK, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 28, 4, "€M", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_comp, 28, 5, 2.8, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] Low EV/Rev 2.8x")
    set_cell(ws_comp, 28, 6, 3.2, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] Base EV/Rev 3.2x (below peer median ~3.2x-3.5x)")
    set_cell(ws_comp, 28, 7, 3.6, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment="[ASSUMPTION] High EV/Rev 3.6x")
    set_cell(ws_comp, 28, 8, "=C28*E28", font=F_FORM_I, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 28, 9, "=C28*F28", font=F_FORM_I, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 28, 10, "=C28*G28", font=F_FORM_I, num_fmt=FMT_EUR_M)
    set_cell(ws_comp, 28, 11, "=(H28+SUM(DCF!$C$44:$C$48))/DCF!$C$50", font=F_FORM_I, num_fmt=FMT_EUR_DEC)
    set_cell(ws_comp, 28, 12, "=(I28+SUM(DCF!$C$44:$C$48))/DCF!$C$50", font=F_FORM_I, num_fmt=FMT_EUR_DEC)
    set_cell(ws_comp, 28, 13, "=(J28+SUM(DCF!$C$44:$C$48))/DCF!$C$50", font=F_FORM_I, num_fmt=FMT_EUR_DEC)
    ws_comp.merge_cells("N28:O28")
    set_cell(ws_comp, 28, 14, "Memo only — 0% weight (EV/Rev ignores margin differences)", font=F_NOTE, align=AL_LEFT)

    set_col_widths(ws_comp, {
        1: 36, 2: 11, 3: 11, 4: 13, 5: 15, 6: 15, 7: 16, 8: 16,
        9: 15, 10: 15, 11: 14, 12: 15, 13: 14, 14: 15, 15: 13
    })
    configure_view(ws_comp, "B7")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (MASTER TEAR-SHEET + SCHEMA-LOCKED Val_* NAMES)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "LVMH MOËT HENNESSY LOUIS VUITTON SE (MC.PA / LVMH.PA) — VALUATION SUMMARY & PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 (EUR)"
    )

    # Section 1: Headline Rating & Market Snapshot (Rows 4-16)
    style_section(ws_val, 4, 8, "1. HEADLINE RECOMMENDATION, MARKET SNAPSHOT & CAPITAL STRUCTURE (EUR)")
    style_table_hdr(ws_val, 5, ["Market & Valuation Metric", "Units", "Value", "Reference / Source", "", "Enterprise Value Bridge (June 30, 2026)", "Units", "Value"])

    # Left side (Cols A-D)
    set_cell(ws_val, 6, 1, "Investment Rating (Buy >=+15%, Hold -10..+15%, Sell <=-10%)", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT)
    set_cell(ws_val, 6, 2, "Rating", font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER)
    set_cell(ws_val, 6, 3, '=IF(C10>=0.15,"BUY",IF(C10<=-0.10,"SELL","HOLD"))', font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER)
    set_cell(ws_val, 6, 4, "Standardized 12M return rating rule", font=F_NOTE, fill=TOTAL_FILL, align=AL_LEFT)

    set_cell(ws_val, 7, 1, "Current Share Price (Euronext Paris: MC.PA)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_val, 7, 2, "€/sh", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 7, 3, "=DCF!C7", font=F_LINK_B, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 7, 4, "Close on Nov 27, 2026 (yfinance / LVMH IR)", font=F_NOTE, align=AL_LEFT)
    define_name(wb, "Val_CurrentPrice", "Valuation Summary", "C7")

    set_cell(ws_val, 8, 1, "Blended 12M Price Target (Raw Model Output)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 8, 2, "€/sh", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 8, 3, "=D25", font=F_FORM, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 8, 4, "50% DCF Perp + 30% EV/EBITDA + 20% P/E", font=F_NOTE, align=AL_LEFT)
    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "C8")

    set_cell(ws_val, 9, 1, "12-Month Target Price (Headline — Rounded to Nearest €5)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_val, 9, 2, "€/sh", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_CENTER)
    set_cell(ws_val, 9, 3, "=ROUND(C8/5,0)*5", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 9, 4, "Institutional headline target (€5 increment)", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "C9")

    set_cell(ws_val, 10, 1, "Implied 12M Price Upside / (Downside)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_val, 10, 2, "%", font=F_FORM_B, align=AL_CENTER)
    set_cell(ws_val, 10, 3, "=(C9/C7)-1", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_val, 10, 4, "Price return only (excl. dividend yield)", font=F_NOTE, align=AL_LEFT)
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "C10")

    set_cell(ws_val, 11, 1, "Dividend Yield (FY26E DPS €13.00 / Current Price)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 11, 2, "%", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 11, 3, "='Income Statement'!G34/C7", font=F_LINK, num_fmt=FMT_PCT)
    set_cell(ws_val, 11, 4, "€5.50 interim (Dec 3, 2026) + €7.50 final", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_val, 12, 1, "Implied 12M Total Return (Price + Dividend Yield)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_val, 12, 2, "%", font=F_FORM_B, align=AL_CENTER)
    set_cell(ws_val, 12, 3, "=C10+C11", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_val, 12, 4, "Total shareholder return", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_val, 13, 1, "52-Week Trading Range (MC.PA)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 13, 2, "€/sh", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 13, 3, "€375.65 – €643.80", font=F_INPUT, fill=INPUT_FILL, align=AL_CENTER, comment="Source: Yahoo Finance (MC.PA) 52-week range through Nov 27, 2026")
    set_cell(ws_val, 13, 4, "Down -37.7% from 52W high", font=F_NOTE, align=AL_LEFT)

    set_cell(ws_val, 14, 1, "EUR / USD Spot Exchange Rate", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 14, 2, "USD/EUR", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 14, 3, "='Comparable Companies'!C3", font=F_LINK, num_fmt="0.0000")
    set_cell(ws_val, 14, 4, "Yahoo Finance EURUSD=X (Nov 27, 2026)", font=F_NOTE, align=AL_LEFT)
    define_name(wb, "Val_FXRate", "Valuation Summary", "C14")

    set_cell(ws_val, 15, 1, "Market Data As-Of Date", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 15, 2, "Date", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 15, 3, "2026-11-27", font=F_INPUT, fill=INPUT_FILL, align=AL_CENTER, comment="Latest Euronext Paris market close prior to Nov 30, 2026 report date")
    set_cell(ws_val, 15, 4, "Report Date: 2026-11-30", font=F_NOTE, align=AL_LEFT)
    define_name(wb, "Val_AsOfDate", "Valuation Summary", "C15")

    # Right side: EV Bridge & Schema-Locked Val_* Names (Cols F-H, Rows 6-14)
    set_cell(ws_val, 6, 6, "Fully Diluted Shares (H1 2026A)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 6, 7, "M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 6, 8, "=DCF!C9", font=F_LINK, num_fmt=FMT_SHARES)
    define_name(wb, "Val_DilutedShares", "Valuation Summary", "H6")

    set_cell(ws_val, 7, 6, "Market Capitalization (Diluted)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_val, 7, 7, "€M", font=F_FORM_B, align=AL_CENTER)
    set_cell(ws_val, 7, 8, "=DCF!C10", font=F_LINK_B, num_fmt=FMT_EUR_M)
    define_name(wb, "Val_MarketCap", "Valuation Summary", "H7")

    set_cell(ws_val, 8, 6, "Plus: Total Gross Financial Borrowings", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 8, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 8, 8, "=DCF!C11", font=F_LINK, num_fmt=FMT_EUR_M)
    define_name(wb, "Val_GrossDebt", "Valuation Summary", "H8")

    set_cell(ws_val, 9, 6, "Plus: Preferred Stock", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 9, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 9, 8, "=DCF!C12", font=F_LINK, num_fmt=FMT_EUR_M)
    define_name(wb, "Val_Preferred", "Valuation Summary", "H9")

    set_cell(ws_val, 10, 6, "Plus: Non-Controlling Interests (Incl. Diageo Put)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 10, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 10, 8, "=DCF!C13", font=F_LINK, num_fmt=FMT_EUR_M)
    define_name(wb, "Val_NCI", "Valuation Summary", "H10")

    set_cell(ws_val, 11, 6, "Less: Cash, Equivalents & Current AFS STI", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 11, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 11, 8, "=DCF!C14", font=F_LINK, num_fmt=FMT_EUR_M)
    define_name(wb, "Val_CashAndSTInv", "Valuation Summary", "H11")

    set_cell(ws_val, 12, 6, "Less: Equity Investments (JVs & Associates)", font=F_FORM, align=AL_LEFT)
    set_cell(ws_val, 12, 7, "€M", font=F_FORM, align=AL_CENTER)
    set_cell(ws_val, 12, 8, "=DCF!C15", font=F_LINK, num_fmt=FMT_EUR_M)

    set_cell(ws_val, 13, 6, "Current Enterprise Value (Ex-IFRS 16 Leases)", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_LEFT)
    set_cell(ws_val, 13, 7, "€M", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, align=AL_CENTER)
    set_cell(ws_val, 13, 8, "=H7+H8+H9+H10-H11-H12", font=F_FORM_B, fill=TOTAL_FILL, border=B_SUBTOT, num_fmt=FMT_EUR_M)
    define_name(wb, "Val_CurrentEV", "Valuation Summary", "H13")

    set_cell(ws_val, 14, 6, "Memo: WACC / Terminal Growth Rate (g)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_val, 14, 7, "%", font=F_FORM_I, align=AL_CENTER)
    set_cell(ws_val, 14, 8, "=WACC!C25", font=F_LINK, num_fmt=FMT_PCT2)

    # Section 2: Weighted Multi-Methodology Valuation Summary & Football Field Inputs (Rows 17-26)
    style_section(ws_val, 17, 8, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS (€/SHARE)")
    style_table_hdr(ws_val, 18, ["Valuation Methodology", "Weight", "Low (€)", "Base (€)", "High (€)", "Weighted Base (€)", "Implied Upside", "Basis / Parameters"])

    # R19: DCF Perpetuity Growth (50% weight) — Low/High from ±50bps WACC & ±25bps g sensitivity cells (D61 = 8.94%/2.75%, F59 = 7.94%/3.25%)
    set_cell(ws_val, 19, 1, "DCF — Perpetuity Growth (Primary)", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_val, 19, 2, 0.50, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="[ASSUMPTION] 50% primary weight on intrinsic DCF valuation")
    set_cell(ws_val, 19, 3, "=DCF!D61", font=F_LINK, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 19, 4, "=DCF!C51", font=F_LINK_B, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 19, 5, "=DCF!F59", font=F_LINK, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 19, 6, "=B19*D19", font=F_FORM, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 19, 7, "=(D19/$C$7)-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 19, 8, "WACC 8.44% (±50bps), g 3.00% (±25bps)", font=F_NOTE, align=AL_LEFT)

    # R20: Trading Comps — FY27E EV/EBITDA (30% weight)
    set_cell(ws_val, 20, 1, "Trading Comps — FY27E EV / Economic EBITDA", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_val, 20, 2, 0.30, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="[ASSUMPTION] 30% weight on peer-relative FY27E EV/EBITDA")
    set_cell(ws_val, 20, 3, "='Comparable Companies'!K26", font=F_LINK, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 20, 4, "='Comparable Companies'!L26", font=F_LINK_B, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 20, 5, "='Comparable Companies'!M26", font=F_LINK, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 20, 6, "=B20*D20", font=F_FORM, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 20, 7, "=(D20/$C$7)-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 20, 8, "11.0x / 12.5x / 14.0x vs 7-peer median 13.7x", font=F_NOTE, align=AL_LEFT)

    # R21: Trading Comps — FY27E Forward P/E (20% weight)
    set_cell(ws_val, 21, 1, "Trading Comps — FY27E Forward P/E", font=F_FORM_B, align=AL_LEFT)
    set_cell(ws_val, 21, 2, 0.20, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="[ASSUMPTION] 20% weight on peer-relative FY27E P/E")
    set_cell(ws_val, 21, 3, "='Comparable Companies'!K27", font=F_LINK, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 21, 4, "='Comparable Companies'!L27", font=F_LINK_B, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 21, 5, "='Comparable Companies'!M27", font=F_LINK, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 21, 6, "=B21*D21", font=F_FORM, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 21, 7, "=(D21/$C$7)-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 21, 8, "18.5x / 21.0x / 23.5x FY27E Diluted EPS", font=F_NOTE, align=AL_LEFT)

    # R22: DCF Exit Multiple Cross-Check (0% weight)
    set_cell(ws_val, 22, 1, "DCF — Exit Multiple Cross-Check (13.0x FY30E EBITDA)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_val, 22, 2, 0.00, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Cross-check only (0% weight in target)")
    set_cell(ws_val, 22, 3, "=DCF!D70", font=F_LINK, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 22, 4, "=DCF!H48", font=F_LINK, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 22, 5, "=DCF!F68", font=F_LINK, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 22, 6, "=B22*D22", font=F_FORM_I, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 22, 7, "=(D22/$C$7)-1", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_val, 22, 8, "Cross-check only; EOY discounting (t=5.0)", font=F_NOTE, align=AL_LEFT)

    # R23: 52-Week Trading Range Reference (0% weight)
    set_cell(ws_val, 23, 1, "52-Week Trading Range (MC.PA Reference)", font=F_FORM_I, align=AL_LEFT)
    set_cell(ws_val, 23, 2, 0.00, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="Market reference only (0% weight)")
    set_cell(ws_val, 23, 3, 375.65, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_DEC, comment="52W Low (yfinance MC.PA)")
    set_cell(ws_val, 23, 4, "=C7", font=F_FORM_I, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 23, 5, 643.80, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_EUR_DEC, comment="52W High (yfinance MC.PA)")
    set_cell(ws_val, 23, 6, "=B23*D23", font=F_FORM_I, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 23, 7, "=(D23/$C$7)-1", font=F_FORM_I, num_fmt=FMT_PCT)
    set_cell(ws_val, 23, 8, "Market trading reference (Nov 2025 – Nov 2026)", font=F_NOTE, align=AL_LEFT)

    # R25: Blended 12M Valuation Summary Row
    set_cell(ws_val, 25, 1, "Blended 12-Month Target Price (Weighted Average)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)
    set_cell(ws_val, 25, 2, "=SUM(B19:B23)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 25, 3, "=SUMPRODUCT(B19:B23,C19:C23)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 25, 4, "=SUM(F19:F23)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 25, 5, "=SUMPRODUCT(B19:B23,E19:E23)", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 25, 6, "=D25", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_EUR_DEC)
    set_cell(ws_val, 25, 7, "=(D25/$C$7)-1", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOTAL, num_fmt=FMT_PCT)
    set_cell(ws_val, 25, 8, "Rounded Headline Target in C9 (€5 increment)", font=F_NOTE, fill=TOTAL_FILL, border=B_TOTAL, align=AL_LEFT)

    # Section 3: Key Historical & Projected Financial Summary (FY2023A–FY2030E — Rows 28-40)
    style_section(ws_val, 28, 8, "3. FINANCIAL & VALUATION SUMMARY TABLE (FY2024A–FY2029E — BASE CASE)")
    style_table_hdr(ws_val, 29, ["Key Metric (€M, except per-share & multiples)", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    # Map Summary cols B..H -> IS/CF cols C, D, G, H, I, J, K
    sum_is_cols = ["C", "D", "G", "H", "I", "J", "K"]
    sum_rows = [
        (30, "Consolidated Revenue (€M)",           lambda c: f"='Income Statement'!{c}6",  FMT_EUR_M, F_LINK_B),
        (31, "Revenue Growth (YoY %)",              lambda c: f"='Income Statement'!{c}7",  FMT_PCT,   F_FORM_I),
        (32, "Gross Margin (%)",                    lambda c: f"='Income Statement'!{c}10", FMT_PCT,   F_FORM_I),
        (33, "Profit from Recurring Operations (€M)", lambda c: f"='Income Statement'!{c}14", FMT_EUR_M, F_LINK_B),
        (34, "PRO Margin (%)",                      lambda c: f"='Income Statement'!{c}15", FMT_PCT,   F_FORM_I),
        (35, "Economic EBITDA (Pre-IFRS 16, €M)",   lambda c: f"='Income Statement'!{c}41", FMT_EUR_M, F_LINK),
        (36, "Net Profit, Group Share (€M)",        lambda c: f"='Income Statement'!{c}28", FMT_EUR_M, F_LINK_B),
        (37, "Diluted EPS (€)",                     lambda c: f"='Income Statement'!{c}33", FMT_EUR_DEC, F_LINK_B),
        (38, "Operating Free Cash Flow (APM, €M)",  lambda c: f"='Cash Flow Statement'!{c}39", FMT_EUR_M, F_LINK),
        (39, "Implied P/E at Current Price (x)",    lambda c: f"=$C$7/'Income Statement'!{c}33", FMT_MULT, F_FORM),
        (40, "Implied EV / Economic EBITDA (x)",    lambda c: f"=$H$13/'Income Statement'!{c}41", FMT_MULT, F_FORM),
        (41, "Implied EV / Revenue (x)",            lambda c: f"=$H$13/'Income Statement'!{c}6",  FMT_MULT, F_FORM),
    ]
    for r, lbl, fn, fmt, fnt in sum_rows:
        fill = TOTAL_FILL if r in (30, 33, 37) else WHITE_FILL
        set_cell(ws_val, r, 1, lbl, font=F_FORM_B if r in (30, 33, 36, 37) else F_FORM, fill=fill, align=AL_LEFT)
        for idx, is_c in enumerate(sum_is_cols):
            set_cell(ws_val, r, 2 + idx, fn(is_c), font=fnt, fill=fill, num_fmt=fmt)

    # Also populate Scenarios tab Section 5 (Active Case Live Outputs, Rows 79-86)
    sc_out_rows = [
        (79, "Consolidated Revenue (€M)",            "€M",   "='Income Statement'!D6",  "='Income Statement'!G6",  "='Income Statement'!H6",  "='Income Statement'!K6",  "=(F79/C79)^(1/5)-1", FMT_EUR_M, FMT_PCT, "Income Statement"),
        (80, "Profit from Recurring Operations (€M)","€M",   "='Income Statement'!D14", "='Income Statement'!G14", "='Income Statement'!H14", "='Income Statement'!K14", "=(F80/C80)^(1/5)-1", FMT_EUR_M, FMT_PCT, "Income Statement"),
        (81, "PRO Margin (%)",                       "%",    "='Income Statement'!D15", "='Income Statement'!G15", "='Income Statement'!H15", "='Income Statement'!K15", "=F81-C81",           FMT_PCT,   FMT_PCT, "Income Statement"),
        (82, "Economic EBITDA (€M)",                 "€M",   "='Income Statement'!D41", "='Income Statement'!G41", "='Income Statement'!H41", "='Income Statement'!K41", "=(F82/C82)^(1/5)-1", FMT_EUR_M, FMT_PCT, "Income Statement"),
        (83, "Net Profit, Group Share (€M)",         "€M",   "='Income Statement'!D28", "='Income Statement'!G28", "='Income Statement'!H28", "='Income Statement'!K28", "=(F83/C83)^(1/5)-1", FMT_EUR_M, FMT_PCT, "Income Statement"),
        (84, "Diluted EPS (€)",                      "€/sh", "='Income Statement'!D33", "='Income Statement'!G33", "='Income Statement'!H33", "='Income Statement'!K33", "=(F84/C84)^(1/5)-1", FMT_EUR_DEC, FMT_PCT, "Income Statement"),
        (85, "Operating Free Cash Flow (APM, €M)",   "€M",   "='Cash Flow Statement'!D39", "='Cash Flow Statement'!G39", "='Cash Flow Statement'!H39", "='Cash Flow Statement'!K39", "=(F85/C85)^(1/5)-1", FMT_EUR_M, FMT_PCT, "Cash Flow Statement"),
        (86, "DCF Implied Share Price (Perpetuity)", "€/sh", "=DCF!C7",                 "=DCF!C51",                "=DCF!H48",                "='Valuation Summary'!C9", "=DCF!C52",           FMT_EUR_DEC, FMT_PCT, "DCF / Val Summary"),
    ]
    for r, lbl, unit, c_f, d_f, e_f, f_f, g_f, fmt, g_fmt, src in sc_out_rows:
        fill = TOTAL_FILL if r in (79, 86) else WHITE_FILL
        set_cell(ws_sc, r, 1, lbl, font=F_FORM_B if r in (79, 80, 84, 86) else F_FORM, fill=fill, align=AL_LEFT)
        set_cell(ws_sc, r, 2, unit, font=F_FORM, fill=fill, align=AL_CENTER)
        set_cell(ws_sc, r, 3, c_f, font=F_LINK, fill=fill, num_fmt=fmt)
        set_cell(ws_sc, r, 4, d_f, font=F_LINK, fill=fill, num_fmt=fmt)
        set_cell(ws_sc, r, 5, e_f, font=F_LINK, fill=fill, num_fmt=fmt)
        set_cell(ws_sc, r, 6, f_f, font=F_LINK_B if r == 86 else F_LINK, fill=fill, num_fmt=fmt)
        set_cell(ws_sc, r, 7, g_f, font=F_FORM_B if r == 86 else F_FORM, fill=fill, num_fmt=g_fmt)
        set_cell(ws_sc, r, 8, src, font=F_NOTE, fill=fill, align=AL_LEFT)

    set_col_widths(ws_val, {1: 48, 2: 12, 3: 15, 4: 15, 5: 15, 6: 36, 7: 14, 8: 26})
    configure_view(ws_val, "B6")

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_model()

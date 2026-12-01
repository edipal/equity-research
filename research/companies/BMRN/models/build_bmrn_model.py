#!/usr/bin/env python3
"""
BioMarin Pharmaceutical Inc. (NASDAQ: BMRN)
Institutional 9-Tab Integrated Financial Model & Valuation Workbook Generator
Date Stamp: 2026-11-30 | Market Anchor: 2026-11-30 NASDAQ Close ($65.05)

Tabs (9 canonical tabs per initiating-coverage Tasks 2 & 3):
  1. Revenue Model          (3 Business Units / 10 Products + Royalties + 5 Geographies)
  2. Income Statement       (FY2021A-FY2025A, LTM Q3 2026A, FY2026E-FY2031E + GAAP-to-Non-GAAP)
  3. Cash Flow Statement    (CFO, CFI, CFF, Levered FCF, Debt Paydown & Cash Roll-Forward)
  4. Balance Sheet          (Full BS, Debt Tranches, Credit Metrics, Balance Check = 0.00)
  5. Scenarios              (Single workbook-wide Case selector 1=Bear/2=Base/3=Bull)
  6. WACC                   (Gross-Capitalization E+D+P WACC Build)
  7. DCF                    (5Y FY2027E-FY2031E UFCF, Mid-Year Perpetuity, EOY Exit Mult, Dual 5x5)
  8. Comparable Companies   (BMRN + 10 Rare Disease / Biopharma Peers + Quartiles)
  9. Valuation Summary      (Blended 12M Target, Football Field, Rating, Scenario Matrix)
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
OUT_PATH = REPO_ROOT / "research/companies/BMRN/models/BMRN_Financial_Model_2026-11-30.xlsx"
DATA_DIR = REPO_ROOT / "research/companies/BMRN/data"

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_BANNER = Font(name=FONT_FAMILY, size=12, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_SEC_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
F_COL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE_BOTTOM = Side(border_style="double", color="000000")
THIN_TOP = Side(border_style="thin", color="000000")

B_DATA = Border(bottom=Side(border_style="hair", color="D9D9D9"))
B_SUBTOTAL = Border(top=THIN_TOP, bottom=THIN_TOP)
B_TOTAL = Border(top=THIN_TOP, bottom=DOUBLE_BOTTOM)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
B_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.000"
FMT_INT = "#,##0"
FMT_DEC2 = "0.00"
FMT_DEC4 = "0.0000"

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")


def add_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Model")
    cell.comment.width = 280
    cell.comment.height = 75


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_BANNER
    c1.fill = NAVY_FILL
    c1.alignment = AL_LEFT
    ws.row_dimensions[1].height = 24
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = WHITE_FILL
    c2.alignment = AL_LEFT
    ws.row_dimensions[2].height = 17


def style_sec_hdr(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC_HDR
    c.fill = NAVY_FILL
    c.alignment = AL_LEFT
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = NAVY_FILL
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row: int, headers: list[str]) -> None:
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = F_COL_HDR
        c.fill = SUBHDR_FILL
        c.border = B_HDR
        c.alignment = AL_LEFT if idx == 1 else AL_CENTER


def set_cell(ws, row: int, col: int, val, *, font=F_FORMULA, fill=None, num_fmt=None,
             align=AL_RIGHT, border=B_DATA, comment: str | None = None):
    c = ws.cell(row, col, val)
    c.font = font
    if fill is not None:
        c.fill = fill
    if num_fmt is not None:
        c.number_format = num_fmt
    if align is not None:
        c.alignment = align
    if border is not None:
        c.border = border
    if comment:
        add_comment(c, comment)
    return c


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str) -> None:
    ref = f"'{sheet}'!${coord.replace(':', ':$')}" if ":" in coord else f"'{sheet}'!${coord[0]}${coord[1:]}"
    if ":" not in coord:
        # Handle multi-letter columns cleanly
        col_part = "".join(ch for ch in coord if ch.isalpha())
        row_part = "".join(ch for ch in coord if ch.isdigit())
        ref = f"'{sheet}'!${col_part}${row_part}"
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


def build_workbook(case_default: int = 2) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs
    ws_rev = wb.active
    ws_rev.title = "Revenue Model"
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Common period columns for 3-statement tabs (12 data cols: B..M)
    # Col B=FY2021A, C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=LTM Q3'26A (BS=Q3'26A),
    # H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E, M=FY2031E
    PERIODS_FLOW = [
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3'26A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    PERIODS_BS = [
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    # Forecast years in columns H..M (col indices 8..13) -> scenario offset 0..5

    # =========================================================================
    # TAB 5: SCENARIOS (Build coordinates first so all tabs reference cleanly!)
    # =========================================================================
    style_banner(
        ws_sc, 9,
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — SCENARIO MANAGER (BEAR / BASE / BULL)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Scenario Selector (Case) | USD Millions"
    )

    ws_sc.cell(4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = F_COL_HDR
    c_case = set_cell(ws_sc, 4, 2, case_default, font=F_INPUT_BOLD, fill=TOTAL_FILL,
                      num_fmt=FMT_INT, align=AL_CENTER, border=B_BOX,
                      comment="Single workbook-wide scenario toggle: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT($B$4),"Bear Case","Base Case","Bull Case")',
             font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    ws_sc.add_data_validation(dv)
    dv.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "B4")

    # Scenario driver tables: Bear (rows 8-28), Base (rows 31-51), Bull (rows 54-74), Active (rows 77-97)
    # Stride = 23 rows! (Bear start=8, Base start=31, Bull start=54 -> Active uses INDEX across 3 blocks or CHOOSE!)
    # Using CHOOSE(INT($B$4), BearCell, BaseCell, BullCell) is crystal clear, zero stride fragility, 100% transparent!
    SC_HEADERS = ["Driver / Assumption [ASSUMPTION]", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Rationale / Catalyst Anchor"]
    DRIVER_SPECS = [
        # (key, label, unit, fmt, bear_vals, base_vals, bull_vals, note)
        ("voxzogo_g", "VOXZOGO (Skeletal Conditions) YoY Growth", "%", FMT_PCT,
         [0.052, -0.080, -0.100, -0.090, -0.060, -0.050],
         [0.079,  0.035,  0.045,  0.030,  0.015,  0.005],
         [0.106,  0.110,  0.130,  0.100,  0.080,  0.060],
         "FY26E Base=$1,000M (Nov'26 guide $975-1,025M); Bear=severe BBIO oral infigratinib erosion; Base=HCH PDUFA May'27 + BMN 333 offset; Bull=HCH blockbuster + BMN 333"),
        ("vimizim_g", "VIMIZIM (MPS IVA) YoY Growth", "%", FMT_PCT,
         [0.025,  0.005,  0.000, -0.005, -0.015, -0.020],
         [0.048,  0.030,  0.025,  0.020,  0.015,  0.010],
         [0.060,  0.045,  0.040,  0.035,  0.030,  0.025],
         "Ultra-rare MPS IVA ERT core; US patent to 2032, EU SPC to 2029; high biologic switching barriers"),
        ("naglazyme_g", "NAGLAZYME (MPS VI) YoY Growth", "%", FMT_PCT,
         [-0.010, -0.010, -0.015, -0.015, -0.020, -0.020],
         [0.020,  0.015,  0.010,  0.010,  0.005,  0.005],
         [0.035,  0.025,  0.020,  0.020,  0.015,  0.015],
         "Mature MPS VI cash cow (~1,500-2,000 global patients); zero biosimilar entry despite 2023 patent expiry"),
        ("palynziq_g", "PALYNZIQ (PKU) YoY Growth", "%", FMT_PCT,
         [0.045,  0.060,  0.040,  0.025,  0.015,  0.010],
         [0.073,  0.125,  0.105,  0.085,  0.065,  0.050],
         [0.095,  0.175,  0.155,  0.125,  0.100,  0.080],
         "FDA approved adolescent (12-17) label Feb 27, 2026; US composition patent to 2032, adolescent patent to 2042"),
        ("galafold_rev", "GALAFOLD (Fabry - Amicus) Revenue ($M)", "$M", FMT_USD,
         [395.0, 565.0, 580.0, 590.0, 595.0, 595.0],
         [415.0, 645.0, 695.0, 735.0, 765.0, 785.0],
         [430.0, 690.0, 775.0, 850.0, 915.0, 965.0],
         "Closed Apr 27, 2026 ($151.8M Q3'26); FY26E reflects ~8 mos post-close; FY27E first full year + global Dx growth"),
        ("pombiliti_rev", "POMBILITI + OPFOLDA (Pompe - Amicus) Revenue ($M)", "$M", FMT_USD,
         [120.0, 195.0, 220.0, 240.0, 255.0, 265.0],
         [135.0, 240.0, 295.0, 345.0, 385.0, 415.0],
         [145.0, 280.0, 365.0, 450.0, 520.0, 575.0],
         "Closed Apr 27, 2026 ($48.6M Q3'26); strong 5Y PROPEL durability data (Oct'26) driving LOPD ERT switches"),
        ("brineura_g", "BRINEURA (CLN2) YoY Growth", "%", FMT_PCT,
         [0.060,  0.020,  0.010,  0.010,  0.005,  0.000],
         [0.100,  0.055,  0.045,  0.040,  0.035,  0.030],
         [0.120,  0.075,  0.065,  0.055,  0.050,  0.045],
         "Only approved therapy for CLN2 Batten disease; US/EU formulation patents through May 2036"),
        ("aldurazyme_g", "ALDURAZYME (MPS I - Sanofi) YoY Growth", "%", FMT_PCT,
         [-0.140, -0.010, -0.010, -0.015, -0.015, -0.015],
         [-0.113, 0.015,  0.010,  0.010,  0.010,  0.005],
         [-0.080, 0.035,  0.025,  0.020,  0.020,  0.015],
         "Distributed exclusively by Sanofi; 9M'26 down 14% on Sanofi order timing, normalizing FY27E+"),
        ("kuvan_g", "KUVAN (Legacy Genericized PKU) YoY Growth", "%", FMT_PCT,
         [-0.100, -0.180, -0.180, -0.180, -0.180, -0.180],
         [-0.076, -0.140, -0.120, -0.120, -0.100, -0.100],
         [-0.050, -0.100, -0.080, -0.080, -0.080, -0.080],
         "Genericized PKU small molecule in steady managed decline"),
        ("roctavian_rev", "ROCTAVIAN (Discontinued 2026) Revenue ($M)", "$M", FMT_USD,
         [15.5,   0.0,   0.0,   0.0,   0.0,   0.0],
         [16.0,   0.0,   0.0,   0.0,   0.0,   0.0],
         [16.5,   0.0,   0.0,   0.0,   0.0,   0.0],
         "Voluntarily withdrawn from marketing in 2026 ($15.1M 9M'26 runoff; $0 FY27E+)"),
        ("royalty_rev", "Royalty & Other (incl. Ascendis Yuviwel) ($M)", "$M", FMT_USD,
         [30.0,  75.0, 120.0, 150.0,  88.0,  35.0],
         [32.0,  60.0,  92.0, 120.0,  80.0,  42.0],
         [35.0,  52.0,  75.0,  95.0,  70.0,  48.0],
         "Ascendis settlement (Aug'26): 20% US / 18% EU-Brazil-KR royalties on Yuviwel until May 2030 (natural hedge in Bear!)"),
        ("pipeline_rev", "Risk-Adjusted Pipeline (BMN 820 / 440 / 450) ($M)", "$M", FMT_USD,
         [0.0,    0.0,   0.0,   0.0,  15.0,  40.0],
         [0.0,    0.0,   0.0,  25.0,  95.0, 190.0],
         [0.0,    0.0,  15.0,  75.0, 210.0, 380.0],
         "Risk-adjusted contribution from Ph3 BMN 820 (FSGS, 2028 readout), BMN 440 (oral HPP), BMN 450 (SC Fabry ERT)"),
        ("cos_pct", "GAAP Cost of Sales (% of Revenue)", "%", FMT_PCT,
         [0.218, 0.216, 0.214, 0.212, 0.210, 0.208],
         [0.208, 0.202, 0.197, 0.194, 0.192, 0.190],
         [0.200, 0.192, 0.184, 0.178, 0.174, 0.172],
         "FY26E incl. ~$47M Amicus step-up; normalizes to ~19.0% Base (biologics COGS + Amicus third-party royalties)"),
        ("rnd_pct", "Recurring R&D Expense (% of Revenue, ex-IPR&D)", "%", FMT_PCT,
         [0.208, 0.208, 0.206, 0.205, 0.205, 0.205],
         [0.197, 0.194, 0.190, 0.188, 0.186, 0.185],
         [0.190, 0.182, 0.175, 0.170, 0.165, 0.162],
         "Sustained ~18.5-19.5% biopharma R&D reinvestment for BMN 333, BMN 820, BMN 440, BMN 450 lifecycle defense"),
        ("sga_pct", "GAAP SG&A Expense (% of Revenue)", "%", FMT_PCT,
         [0.355, 0.325, 0.315, 0.310, 0.305, 0.300],
         [0.340, 0.292, 0.272, 0.264, 0.258, 0.255],
         [0.330, 0.275, 0.250, 0.238, 0.230, 0.225],
         "FY26E incl. ~$185M Amicus integration/severance; $280M GAAP ($220M Non-GAAP) synergies bring Base NG-EBIT to ~41-42%"),
        ("sbc_pct", "Stock-Based Compensation (% of Revenue, embedded)", "%", FMT_PCT,
         [0.060, 0.058, 0.056, 0.054, 0.052, 0.050],
         [0.059, 0.055, 0.052, 0.049, 0.047, 0.045],
         [0.057, 0.052, 0.048, 0.045, 0.042, 0.040],
         "Strictly kept as real economic expense in GAAP EBIT and DCF UFCF; shown as memo & Non-GAAP bridge item"),
        ("capex_pct", "Capital Expenditures (% of Revenue)", "%", FMT_PCT,
         [0.032, 0.032, 0.032, 0.030, 0.030, 0.030],
         [0.028, 0.028, 0.027, 0.026, 0.025, 0.025],
         [0.026, 0.026, 0.025, 0.024, 0.023, 0.022],
         "Historical 2.9-3.2% of revenue ($85-103M/yr); Ireland & Novato biologic manufacturing capacity already scaled"),
        ("tax_rate", "Effective GAAP Income Tax Rate", "%", FMT_PCT,
         [0.340, 0.235, 0.230, 0.230, 0.225, 0.225],
         [0.340, 0.225, 0.220, 0.220, 0.215, 0.215],
         [0.320, 0.215, 0.210, 0.205, 0.205, 0.200],
         "FY26E elevated due to non-deductible Alesta IPR&D; normalizes to 21.5-22.5% (US statutory offset by Ireland IP & Orphan credits)"),
    ]

    # Add 2 terminal DCF parameters per scenario right below the 18 operating drivers!
    TERM_SPECS = [
        ("term_g", "Terminal Perpetuity Growth Rate (g)", "%", FMT_PCT2, 0.015, 0.020, 0.025,
         "Conservative biopharma terminal g <= 2.5% reflecting patent cliffs balanced by durable rare-disease franchise"),
        ("exit_mult", "Terminal Exit EV / EBITDA Multiple", "x", FMT_MULT, 9.5, 11.5, 13.5,
         "Cross-check exit multiple aligned with mature rare-disease / profitable biopharma peer quartile range"),
    ]

    bear_rows, base_rows, bull_rows, act_rows = {}, {}, {}, {}

    def write_sc_block(start_row: int, title: str, case_idx: int | None, row_map: dict[str, int]):
        style_sec_hdr(ws_sc, start_row, 9, title)
        style_col_hdrs(ws_sc, start_row + 1, SC_HEADERS)
        r = start_row + 2
        for key, label, unit, fmt, b_v, m_v, u_v, note in DRIVER_SPECS:
            row_map[key] = r
            set_cell(ws_sc, r, 1, label, font=F_FORMULA_BOLD if case_idx is None else F_FORMULA, align=AL_LEFT)
            set_cell(ws_sc, r, 2, unit, font=F_ITALIC, align=AL_CENTER)
            for j in range(6):
                col = 3 + j
                cl = get_column_letter(col)
                if case_idx is None:
                    f_str = f"=CHOOSE(INT($B$4),{cl}{bear_rows[key]},{cl}{base_rows[key]},{cl}{bull_rows[key]})"
                    set_cell(ws_sc, r, col, f_str, font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=fmt)
                else:
                    val = [b_v, m_v, u_v][case_idx][j]
                    set_cell(ws_sc, r, col, val, font=F_INPUT, fill=INPUT_FILL, num_fmt=fmt,
                             comment=f"[ASSUMPTION] {title}: {note}")
            set_cell(ws_sc, r, 9, note, font=F_ITALIC, align=AL_LEFT)
            r += 1
        # Terminal DCF parameters (single value in col C, mirrored in H for clean view)
        for key, label, unit, fmt, bv, mv, uv, note in TERM_SPECS:
            row_map[key] = r
            set_cell(ws_sc, r, 1, label, font=F_FORMULA_BOLD if case_idx is None else F_FORMULA, align=AL_LEFT)
            set_cell(ws_sc, r, 2, unit, font=F_ITALIC, align=AL_CENTER)
            if case_idx is None:
                f_str = f"=CHOOSE(INT($B$4),C{bear_rows[key]},C{base_rows[key]},C{bull_rows[key]})"
                set_cell(ws_sc, r, 3, f_str, font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=fmt)
            else:
                val = [bv, mv, uv][case_idx]
                set_cell(ws_sc, r, 3, val, font=F_INPUT, fill=INPUT_FILL, num_fmt=fmt,
                         comment=f"[ASSUMPTION] {title}: {note}")
            set_cell(ws_sc, r, 9, note, font=F_ITALIC, align=AL_LEFT)
            r += 1
        return r + 1

    r_next = write_sc_block(6, "1. BEAR CASE ASSUMPTIONS (Case = 1) — Severe Oral Achondroplasia Erosion & Slower Integration", 0, bear_rows)
    r_next = write_sc_block(r_next, "2. BASE CASE ASSUMPTIONS (Case = 2) — Balanced VOXZOGO HCH Offset, Amicus Synergies & Deleveraging", 1, base_rows)
    r_next = write_sc_block(r_next, "3. BULL CASE ASSUMPTIONS (Case = 3) — VOXZOGO HCH + BMN 333 Leadership, Faster Pompe/Fabry & Pipeline Wins", 2, bull_rows)
    r_next = write_sc_block(r_next, "4. ACTIVE CASE CONSOLIDATION (Driven Live by Single Workbook Selector Scenarios!B4)", None, act_rows)

    # Named ranges for Bear / Base / Bull Terminal Growth (for validate_dcf.py)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", f"C{bear_rows['term_g']}")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", f"C{base_rows['term_g']}")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", f"C{bull_rows['term_g']}")

    # Summary output comparison block at bottom of Scenarios (linked live to IS / CF / DCF)
    r_sc_out = r_next
    style_sec_hdr(ws_sc, r_sc_out, 9, "5. ACTIVE SCENARIO OUTPUT SUMMARY (LINKED LIVE TO FINANCIAL STATEMENTS & DCF)")
    style_col_hdrs(ws_sc, r_sc_out + 1, ["Key Output Metric ($M, except per share)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Active Case Status"])
    # We'll fill exact formulas in section 5 after IS/CF/DCF row maps are locked!

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(
        ws_rev, 13,
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — DISAGGREGATED REVENUE MODEL",
        "FY2021A–FY2025A (10-K), LTM Q3 2026A (Q3 2026 10-Q), FY2026E–FY2031E [ASSUMPTION] | USD Millions"
    )
    ws_rev.cell(4, 1, "Active Scenario:").font = F_COL_HDR
    set_cell(ws_rev, 4, 2, "=Scenarios!C4", font=F_LINK_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)

    # Historical product revenues (FY2021A-FY2025A from FY2023 & FY2025 10-Ks, LTM Q3'26A = FY25 + 9M26 - 9M25)
    # Verify exact LTM Q3'26A from Q3 2026 10-Q Note on Revenue:
    # VOXZOGO: 926.923 + 717.422 - 653.532 = 990.813
    # VIMIZIM: 792.051 + 620.371 - 586.525 = 825.897
    # NAGLAZYME: 485.400 + 373.153 - 365.182 = 493.371
    # PALYNZIQ: 433.310 + 335.760 - 307.985 = 461.085
    # GALAFOLD: 0 + 257.579 - 0 = 257.579 (since Apr 27, 2026)
    # POMBILITI+OPFOLDA: 0 + 78.843 - 0 = 78.843 (since Apr 27, 2026)
    # BRINEURA: 186.397 + 151.186 - 137.007 = 200.576
    # ALDURAZYME: 208.508 + 136.879 - 159.123 = 186.264
    # KUVAN: 99.530 + 71.271 - 76.195 = 94.606
    # ROCTAVIAN: 35.640 + 15.087 - 22.889 = 27.838
    # Royalty & Other: 53.494 + 23.011 - 38.250 = 38.255
    # Total LTM Q3'26A = 3,221.253 + 2,780.562 - 2,346.688 = 3,655.127 EXACT!

    HIST_PRODS = {
        "voxzogo":    [5.855, 169.128, 469.881, 735.092, 926.923, 990.813],
        "vimizim":    [623.145, 663.739, 701.053, 739.784, 792.051, 825.897],
        "naglazyme":  [380.449, 443.794, 420.292, 479.584, 485.400, 493.371],
        "palynziq":   [237.474, 255.032, 303.919, 355.047, 433.310, 461.085],
        "galafold":   [0.0, 0.0, 0.0, 0.0, 0.0, 257.579],
        "pombiliti":  [0.0, 0.0, 0.0, 0.0, 0.0, 78.843],
        "brineura":   [128.034, 154.333, 161.889, 169.083, 186.397, 200.576],
        "aldurazyme": [122.765, 128.422, 131.248, 183.887, 208.508, 186.264],
        "kuvan":      [285.776, 227.577, 180.767, 120.902, 99.530, 94.606],
        "roctavian":  [0.0, 0.0, 3.489, 26.066, 35.640, 27.838],
        "royalty":    [62.777, 54.014, 46.688, 44.470, 53.494, 38.255],
        "pipeline":   [0.0, 0.0, 0.0, 0.0, 0.0, 0.0],
    }

    style_sec_hdr(ws_rev, 6, 13, "A. REVENUE BY BUSINESS UNIT & COMMERCIAL PRODUCT ($M)")
    style_col_hdrs(ws_rev, 7, ["Product / Business Unit ($M)"] + PERIODS_FLOW)

    # Row assignments on Revenue Model
    R_VOX = 8
    R_SKEL_TOT = 9
    R_SKEL_YOY = 10
    R_VIM = 12
    R_NAG = 13
    R_PAL = 14
    R_GAL = 15
    R_POM = 16
    R_BRI = 17
    R_ALD = 18
    R_MET_TOT = 19
    R_MET_YOY = 20
    R_KUV = 22
    R_ROC = 23
    R_PIPE = 24
    R_PROD_TOT = 25
    R_ROY = 26
    R_REV_TOT = 27
    R_REV_YOY = 28

    # Helper to write a product row (historical cols B..G = 2..7; forecast cols H..M = 8..13)
    # Note: FY2026E (col H, idx 8) grows off FY2025A (col F, idx 6), NOT LTM (col G, idx 7)!
    def write_prod_row(row: int, label: str, key: str, driver_key: str, mode: str, src_note: str):
        set_cell(ws_rev, row, 1, label, font=F_FORMULA, align=AL_LEFT)
        vals = HIST_PRODS[key]
        for idx, v in enumerate(vals):
            col = 2 + idx
            set_cell(ws_rev, row, col, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                     comment=f"Source: {src_note}")
        sc_row = act_rows[driver_key]
        for j in range(6):
            col = 8 + j
            sc_col = get_column_letter(3 + j)
            if mode == "growth":
                prev_col = "F" if j == 0 else get_column_letter(col - 1)
                f_str = f"={prev_col}{row}*(1+Scenarios!{sc_col}{sc_row})"
            else:  # direct dollar amount from Scenarios
                f_str = f"=Scenarios!{sc_col}{sc_row}"
            set_cell(ws_rev, row, col, f_str, font=F_LINK if mode == "direct" else F_FORMULA, num_fmt=FMT_USD)

    write_prod_row(R_VOX, "VOXZOGO (Achondroplasia / Hypochondroplasia)", "voxzogo", "voxzogo_g", "growth",
                   "FY21-FY23: FY2023 10-K Note 12; FY24-FY25: FY2025 10-K Note 12; LTM Q3'26A: Q3 2026 10-Q Note 11")
    set_cell(ws_rev, R_SKEL_TOT, 1, "Total Skeletal Conditions Revenue", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_rev, R_SKEL_YOY, 1, "  YoY Growth %", font=F_ITALIC, align=AL_LEFT)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_SKEL_TOT, col, f"={cl}{R_VOX}", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        if col in (2, 7):
            set_cell(ws_rev, R_SKEL_YOY, col, "—", font=F_ITALIC, align=AL_CENTER)
        else:
            prev_cl = "F" if col == 8 else get_column_letter(col - 1)
            set_cell(ws_rev, R_SKEL_YOY, col, f"=IFERROR({cl}{R_SKEL_TOT}/{prev_cl}{R_SKEL_TOT}-1,\"NM\")", font=F_ITALIC, num_fmt=FMT_PCT)

    ws_rev.cell(11, 1, "Metabolic Conditions (formerly Enzyme Therapies + Amicus Acquired Commercial)").font = F_COL_HDR
    write_prod_row(R_VIM, "VIMIZIM (MPS IVA)", "vimizim", "vimizim_g", "growth", "FY2023 & FY2025 10-K Note 12; Q3 2026 10-Q Note 11")
    write_prod_row(R_NAG, "NAGLAZYME (MPS VI)", "naglazyme", "naglazyme_g", "growth", "FY2023 & FY2025 10-K Note 12; Q3 2026 10-Q Note 11")
    write_prod_row(R_PAL, "PALYNZIQ (PKU — Adult + Adolescent 12+)", "palynziq", "palynziq_g", "growth", "FY2023 & FY2025 10-K Note 12; Q3 2026 10-Q Note 11")
    write_prod_row(R_GAL, "GALAFOLD (Fabry Disease — Amicus, Apr'26)", "galafold", "galafold_rev", "direct", "Q3 2026 10-Q Note 11 (post April 27, 2026 Amicus close)")
    write_prod_row(R_POM, "POMBILITI + OPFOLDA (Pompe — Amicus, Apr'26)", "pombiliti", "pombiliti_rev", "direct", "Q3 2026 10-Q Note 11 (post April 27, 2026 Amicus close)")
    write_prod_row(R_BRI, "BRINEURA (CLN2 Batten Disease)", "brineura", "brineura_g", "growth", "FY2023 & FY2025 10-K Note 12; Q3 2026 10-Q Note 11")
    write_prod_row(R_ALD, "ALDURAZYME (MPS I — Sanofi Partner)", "aldurazyme", "aldurazyme_g", "growth", "FY2023 & FY2025 10-K Note 12; Q3 2026 10-Q Note 11")

    set_cell(ws_rev, R_MET_TOT, 1, "Total Metabolic Conditions Revenue", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_rev, R_MET_YOY, 1, "  YoY Growth %", font=F_ITALIC, align=AL_LEFT)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_MET_TOT, col, f"=SUM({cl}{R_VIM}:{cl}{R_ALD})", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        if col in (2, 7):
            set_cell(ws_rev, R_MET_YOY, col, "—", font=F_ITALIC, align=AL_CENTER)
        else:
            prev_cl = "F" if col == 8 else get_column_letter(col - 1)
            set_cell(ws_rev, R_MET_YOY, col, f"=IFERROR({cl}{R_MET_TOT}/{prev_cl}{R_MET_TOT}-1,\"NM\")", font=F_ITALIC, num_fmt=FMT_PCT)

    ws_rev.cell(21, 1, "Legacy Products, Discontinued Programs & Risk-Adjusted Pipeline").font = F_COL_HDR
    write_prod_row(R_KUV, "KUVAN (Legacy Genericized PKU)", "kuvan", "kuvan_g", "growth", "FY2023 & FY2025 10-K Note 12; Q3 2026 10-Q Note 11")
    write_prod_row(R_ROC, "ROCTAVIAN (Hemophilia A — Exited 2026)", "roctavian", "roctavian_rev", "direct", "FY2025 10-K Note 19 & Q3 2026 10-Q (withdrawn from marketing)")
    write_prod_row(R_PIPE, "Risk-Adjusted Pipeline (BMN 820 / 440 / 450)", "pipeline", "pipeline_rev", "direct", "[ASSUMPTION] Risk-adjusted probability-weighted launches FY29E-FY31E")

    set_cell(ws_rev, R_PROD_TOT, 1, "Total Net Product Revenues", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    write_prod_row(R_ROY, "Royalty & Other Revenues (incl. Ascendis Yuviwel)", "royalty", "royalty_rev", "direct",
                   "FY21-FY25 10-K; Q3 2026 10-Q; Ascendis 8-K (Aug 31, 2026: 20% US / 18% ex-US Yuviwel royalties through May 2030)")
    set_cell(ws_rev, R_REV_TOT, 1, "Total Consolidated Revenues", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_rev, R_REV_YOY, 1, "  Total Revenue YoY Growth %", font=F_ITALIC, align=AL_LEFT)

    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_PROD_TOT, col, f"={cl}{R_SKEL_TOT}+{cl}{R_MET_TOT}+SUM({cl}{R_KUV}:{cl}{R_PIPE})",
                 font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_rev, R_REV_TOT, col, f"={cl}{R_PROD_TOT}+{cl}{R_ROY}",
                 font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        if col in (2, 7):
            set_cell(ws_rev, R_REV_YOY, col, "—", font=F_ITALIC, align=AL_CENTER)
        else:
            prev_cl = "F" if col == 8 else get_column_letter(col - 1)
            set_cell(ws_rev, R_REV_YOY, col, f"=IFERROR({cl}{R_REV_TOT}/{prev_cl}{R_REV_TOT}-1,\"NM\")", font=F_ITALIC, num_fmt=FMT_PCT)

    # Revenue Mix % section (Rows 30-35)
    style_sec_hdr(ws_rev, 30, 13, "B. REVENUE MIX BY BUSINESS UNIT (% OF TOTAL REVENUES)")
    for idx, (lbl, src_r) in enumerate([
        ("VOXZOGO (Skeletal Conditions) %", R_SKEL_TOT),
        ("Metabolic Conditions %", R_MET_TOT),
        ("Legacy Products & Pipeline %", None),
        ("Royalty & Other Revenues %", R_ROY),
    ]):
        rr = 31 + idx
        set_cell(ws_rev, rr, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        for col in range(2, 14):
            cl = get_column_letter(col)
            if src_r is not None:
                f_str = f"={cl}{src_r}/{cl}{R_REV_TOT}"
            else:
                f_str = f"=SUM({cl}{R_KUV}:{cl}{R_PIPE})/{cl}{R_REV_TOT}"
            set_cell(ws_rev, rr, col, f_str, font=F_FORMULA, num_fmt=FMT_PCT)

    # Geographic Revenue Section (Rows 37-47) — Exact 10-K/10-Q disaggregation reconciled 0.00!
    # Historical Net Product Revenues by Geography (FY21-FY25 10-K, LTM Q3'26A = FY25 + 9M26 - 9M25):
    # US:      657.700, 684.284, 771.314, 924.810, 1104.973, 1104.973+966.067-788.361=1282.679
    # Europe:  558.952, 650.952, 669.331, 829.031,  874.331,  874.331+880.901-667.900=1087.332
    # LatAm:   191.151, 266.801, 332.437, 378.084,  435.478,  435.478+304.394-284.018=455.854
    # RoW:     252.930, 311.566, 468.208, 493.633,  544.469,  544.469+469.310-409.036=604.743
    # Aldur:   122.765, 128.422, 131.248, 183.887,  208.508,  186.264
    # Check sum LTM: 1282.679+1087.332+455.854+604.743+186.264 = 3616.872 == Total Net Product Rev (3655.127 - 38.255 = 3616.872) EXACT!
    style_sec_hdr(ws_rev, 37, 13, "C. REVENUE BY GEOGRAPHY ($M) — RECONCILED TO CONSOLIDATED TOTAL")
    style_col_hdrs(ws_rev, 38, ["Geographic Region ($M)"] + PERIODS_FLOW)

    R_GEO_US = 39
    R_GEO_EU = 40
    R_GEO_LA = 41
    R_GEO_ROW = 42
    R_GEO_ALD = 43
    R_GEO_ROY = 44
    R_GEO_TOT = 45
    R_GEO_CHK = 46
    # Mix drivers for forecast direct net product revenues (excl Aldurazyme & Royalties)
    # Post-Amicus (GALAFOLD & POMBILITI have heavy EU & US mix): US ~36.5%->38.5%, EU ~33.5%->32.5%, LatAm ~13.0%->12.5%, RoW = residual (~17.0%->16.5%)
    GEO_HIST = {
        R_GEO_US:  ("United States (Direct)", [657.700, 684.284, 771.314, 924.810, 1104.973, 1282.679], [0.365, 0.372, 0.378, 0.382, 0.385, 0.388]),
        R_GEO_EU:  ("Europe (Direct)",        [558.952, 650.952, 669.331, 829.031,  874.331, 1087.332], [0.338, 0.335, 0.332, 0.328, 0.325, 0.322]),
        R_GEO_LA:  ("Latin America (Direct)", [191.151, 266.801, 332.437, 378.084,  435.478,  455.854], [0.127, 0.125, 0.123, 0.122, 0.121, 0.120]),
        R_GEO_ROW: ("Rest of World (Direct)", [252.930, 311.566, 468.208, 493.633,  544.469,  604.743], None),  # residual of direct product rev
    }
    # Place Geo Mix % input rows below check (rows 48-50) so Geo formulas are 100% live with zero hardcoded constants inside formulas
    R_GMIX_US, R_GMIX_EU, R_GMIX_LA = 49, 50, 51
    style_sec_hdr(ws_rev, 48, 13, "D. DIRECT PRODUCT GEOGRAPHIC MIX DRIVERS (% OF DIRECT NET PRODUCT REVENUE) [ASSUMPTION]")
    for r_m, lbl, shares in [
        (R_GMIX_US, "United States Direct Share %", GEO_HIST[R_GEO_US][2]),
        (R_GMIX_EU, "Europe Direct Share %",        GEO_HIST[R_GEO_EU][2]),
        (R_GMIX_LA, "Latin America Direct Share %", GEO_HIST[R_GEO_LA][2]),
    ]:
        set_cell(ws_rev, r_m, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        src_r = {R_GMIX_US: R_GEO_US, R_GMIX_EU: R_GEO_EU, R_GMIX_LA: R_GEO_LA}[r_m]
        for col in range(2, 8):
            cl = get_column_letter(col)
            set_cell(ws_rev, r_m, col, f"={cl}{src_r}/({cl}{R_PROD_TOT}-{cl}{R_ALD})", font=F_ITALIC, num_fmt=FMT_PCT)
        for j, sh in enumerate(shares):
            set_cell(ws_rev, r_m, 8 + j, sh, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT,
                     comment="[ASSUMPTION] Geographic mix reflecting Amicus US/EU concentration + global VOXZOGO/PALYNZIQ penetration")

    for r_g, (lbl, hvals, _) in GEO_HIST.items():
        set_cell(ws_rev, r_g, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        for idx, v in enumerate(hvals):
            set_cell(ws_rev, r_g, 2 + idx, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                     comment="Source: FY2023 & FY2025 10-K Note 12; Q3 2026 10-Q Note 11")
        for j in range(6):
            col = 8 + j
            cl = get_column_letter(col)
            if r_g == R_GEO_ROW:
                f_str = f"=({cl}{R_PROD_TOT}-{cl}{R_ALD})-SUM({cl}{R_GEO_US}:{cl}{R_GEO_LA})"
            else:
                m_row = {R_GEO_US: R_GMIX_US, R_GEO_EU: R_GMIX_EU, R_GEO_LA: R_GMIX_LA}[r_g]
                f_str = f"=({cl}{R_PROD_TOT}-{cl}{R_ALD})*{cl}{m_row}"
            set_cell(ws_rev, r_g, col, f_str, font=F_FORMULA, num_fmt=FMT_USD)

    set_cell(ws_rev, R_GEO_ALD, 1, "ALDURAZYME (Worldwide via Sanofi)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_rev, R_GEO_ROY, 1, "Royalty & Other Revenues (Global)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_rev, R_GEO_TOT, 1, "Total Revenues by Geography", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_rev, R_GEO_CHK, 1, "Reconciliation Check (Product vs. Geography = 0.00)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_GEO_ALD, col, f"={cl}{R_ALD}", font=F_FORMULA, num_fmt=FMT_USD)
        set_cell(ws_rev, R_GEO_ROY, col, f"={cl}{R_ROY}", font=F_FORMULA, num_fmt=FMT_USD)
        set_cell(ws_rev, R_GEO_TOT, col, f"=SUM({cl}{R_GEO_US}:{cl}{R_GEO_ROY})", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_rev, R_GEO_CHK, col, f"={cl}{R_REV_TOT}-{cl}{R_GEO_TOT}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_DEC2, border=B_SUBTOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT
    # =========================================================================
    style_banner(
        ws_is, 13,
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — CONSOLIDATED INCOME STATEMENT (GAAP & NON-GAAP)",
        "FY2021A–FY2025A (SEC Form 10-K), LTM Q3 2026A (Q3 2026 10-Q), FY2026E–FY2031E [ASSUMPTION] | USD Millions except EPS"
    )
    ws_is.cell(4, 1, "Active Scenario:").font = F_COL_HDR
    set_cell(ws_is, 4, 2, "=Scenarios!C4", font=F_LINK_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)

    style_sec_hdr(ws_is, 6, 13, "CONSOLIDATED STATEMENTS OF OPERATIONS (U.S. GAAP, $M EXCEPT PER-SHARE)")
    style_col_hdrs(ws_is, 7, ["Line Item ($M)"] + PERIODS_FLOW)

    # Row map on Income Statement
    IS_REV = 8
    IS_REV_G = 9
    IS_COS = 10
    IS_GP = 11
    IS_GM = 12
    IS_RND = 13
    IS_IPRD = 14
    IS_SGA = 15
    IS_AMORT = 16
    IS_GAIN = 17
    IS_OPEX = 18
    IS_EBIT = 19
    IS_EBIT_M = 20
    IS_INT_INC = 21
    IS_INT_EXP = 22
    IS_OTHER = 23
    IS_EBT = 24
    IS_TAX = 25
    IS_ETR = 26
    IS_NI = 27
    IS_NM = 28
    IS_SH_BAS = 29
    IS_SH_DIL = 30
    IS_EPS_BAS = 31
    IS_EPS_DIL = 32
    # Memo & GAAP-to-Non-GAAP Reconciliation (Rows 34-48)
    IS_DA_TOT = 35
    IS_EBITDA = 36
    IS_EBITDA_M = 37
    IS_SBC = 38
    IS_STEPUP = 39
    IS_RESTR = 40
    IS_NG_EBIT = 41
    IS_NG_EBIT_M = 42
    IS_NG_TAXADJ = 43
    IS_NG_NI = 44
    IS_NG_SH = 45
    IS_NG_EPS = 46

    # Exact SEC XBRL historicals (FY2021A-FY2025A + LTM Q3'26A = FY25 + 9M26 - 9M25)
    # Verify LTM Q3'26A:
    # Rev: 3221.253 + 2780.562 - 2346.688 = 3655.127
    # COS: 717.442 + 603.210 - 441.733 = 878.919
    # R&D (recurring): FY25 10-K had R&D 921.930 (incl 220.963 Inozyme IPR&D); 9M26 had R&D 566.273 + IPR&D 287.685;
    #   9M25 in Q3 2026 10-Q had R&D 508.554 + IPR&D 220.963 (=729.517 total R&D+IPR&D).
    #   So LTM recurring R&D = (921.930 - 220.963) + 566.273 - 508.554 = 758.686; LTM Acquired IPR&D = 287.685! (Sum = 1046.371 = 921.930 + 853.958 - 729.517 EXACT!)
    # SG&A: 1153.017 + 987.482 - 706.810 = 1433.689
    # Amort: 19.386 + 177.433 - 14.540 = 182.279
    # EBIT LTM = 3655.127 - 878.919 - 758.686 - 287.685 - 1433.689 - 182.279 = 113.869 (Check: 409.478 + 158.479 - 454.088 = 113.869 EXACT!)
    # Int Inc LTM: 74.904 + 37.670 - 55.694 = 56.880
    # Int Exp LTM: 10.899 + 133.881 - 8.121 = 136.659 (shown negative on IS)
    # Other Inc LTM: 8.997 + 8.550 - 7.972 = 9.575
    # EBT LTM: 113.869 + 56.880 - 136.659 + 9.575 = 43.665 (Check: 482.480 + 70.818 - 509.633 = 43.665 EXACT!)
    # Tax LTM: 133.579 + 43.360 - 114.159 = 62.780
    # NI LTM: 43.665 - 62.780 = -19.115 (Check: 348.901 + 27.458 - 395.474 = -19.115 EXACT!)
    IS_HIST = {
        IS_COS:     [470.515, 503.023, 532.062, 580.235, 717.442, 878.919],
        IS_RND:     [628.793, 649.606, 746.773, 747.184, 921.930, 758.686],
        IS_IPRD:    [0.0,     0.0,     0.0,     0.0,     0.0,     287.685],
        IS_SGA:     [759.375, 823.243, 892.406, 1009.025, 1153.017, 1433.689],
        IS_AMORT:   [69.933,  67.193,  62.211,  43.257,  19.386,  182.279],
        IS_GAIN:    [0.0,    -108.000, 0.0,    -10.000,  0.0,     0.0],
        IS_INT_INC: [10.482,  18.034,  58.339,  74.883,  74.904,  56.880],
        IS_INT_EXP: [-15.337, -15.970, -17.335, -12.666, -10.899, -136.659],
        IS_OTHER:   [11.846,  -13.462, -38.215, -4.668,  8.997,   9.575],
        IS_TAX:     [-11.270, 8.015,   20.918,  114.904, 133.579, 62.780],
        IS_SH_BAS:  [182.852, 185.266, 187.834, 190.027, 191.787, 193.171],
        IS_SH_DIL:  [182.852, 188.963, 191.595, 196.708, 197.394, 195.214],
        IS_EPS_BAS: [-0.35,   0.76,    0.89,    2.25,    1.82,    -0.10],
        IS_EPS_DIL: [-0.35,   0.75,    0.87,    2.21,    1.80,    -0.10],
        IS_DA_TOT:  [108.039, 101.969, 104.386, 96.426,  79.557,  264.952],  # LTM DA: 79.557+244.514-59.119=264.952
        IS_SBC:     [197.263, 196.308, 207.099, 201.571, 181.409, 219.597],  # LTM SBC: 181.409+172.684-134.496=219.597
        IS_STEPUP:  [0.0,     0.0,     0.0,     0.0,     0.0,     29.200],
        IS_RESTR:   [0.0,     0.0,     0.0,     86.000,  139.000, 267.000],  # FY24: 96 restr - 10 gain; FY25: 124 restr + 15 acq; LTM: 124 + 143
    }

    IS_LABELS = {
        IS_REV:     ("Total Revenues", F_FORMULA_BOLD, TOTAL_FILL, B_SUBTOTAL),
        IS_REV_G:   ("  YoY Revenue Growth %", F_ITALIC, None, B_DATA),
        IS_COS:     ("Cost of Sales (incl. Amicus Inventory Step-Up)", F_FORMULA, None, B_DATA),
        IS_GP:      ("Gross Profit", F_FORMULA_BOLD, SUBHDR_FILL, B_SUBTOTAL),
        IS_GM:      ("  GAAP Gross Margin %", F_ITALIC, None, B_DATA),
        IS_RND:     ("Research & Development (Recurring)", F_FORMULA, None, B_DATA),
        IS_IPRD:    ("Acquired In-Process R&D (IPR&D)", F_FORMULA, None, B_DATA),
        IS_SGA:     ("Selling, General & Administrative (SG&A)", F_FORMULA, None, B_DATA),
        IS_AMORT:   ("Intangible Asset Amortization", F_FORMULA, None, B_DATA),
        IS_GAIN:    ("Gain on Sale of Nonfinancial Assets", F_FORMULA, None, B_DATA),
        IS_OPEX:    ("Total Operating Expenses (ex-COS)", F_FORMULA_BOLD, None, B_SUBTOTAL),
        IS_EBIT:    ("Operating Income (GAAP EBIT)", F_FORMULA_BOLD, TOTAL_FILL, B_SUBTOTAL),
        IS_EBIT_M:  ("  GAAP Operating Margin %", F_ITALIC, None, B_DATA),
        IS_INT_INC: ("Interest Income", F_FORMULA, None, B_DATA),
        IS_INT_EXP: ("Interest Expense", F_FORMULA, None, B_DATA),
        IS_OTHER:   ("Other Income (Expense), Net", F_FORMULA, None, B_DATA),
        IS_EBT:     ("Income Before Income Taxes (EBT)", F_FORMULA_BOLD, None, B_SUBTOTAL),
        IS_TAX:     ("Provision for (Benefit from) Income Taxes", F_FORMULA, None, B_DATA),
        IS_ETR:     ("  Effective Tax Rate %", F_ITALIC, None, B_DATA),
        IS_NI:      ("GAAP Net Income (Loss)", F_FORMULA_BOLD, TOTAL_FILL, B_TOTAL),
        IS_NM:      ("  GAAP Net Margin %", F_ITALIC, None, B_DATA),
        IS_SH_BAS:  ("Weighted-Average Shares Outstanding — Basic (M)", F_FORMULA, None, B_DATA),
        IS_SH_DIL:  ("Weighted-Average Shares Outstanding — Diluted (M)", F_FORMULA, None, B_DATA),
        IS_EPS_BAS: ("GAAP Diluted / Basic EPS — Basic ($/sh)", F_FORMULA, None, B_DATA),
        IS_EPS_DIL: ("GAAP Diluted EPS ($/sh)", F_FORMULA_BOLD, SUBHDR_FILL, B_SUBTOTAL),
    }

    for r_i, (lbl, fnt, fl, brd) in IS_LABELS.items():
        set_cell(ws_is, r_i, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)

    # Forecast non-recurring / amortization inputs on IS (placed cleanly in a dedicated driver block rows 49-56 so ZERO embedded constants!)
    style_sec_hdr(ws_is, 48, 13, "FORECAST INCOME STATEMENT SCHEDULE INPUTS (AMORTIZATION, IPR&D, STEP-UP, INTEGRATION, SHARES)")
    IS_DRV_IPRD = 49
    IS_DRV_AMORT = 50
    IS_DRV_STEPUP = 51
    IS_DRV_RESTR = 52
    IS_DRV_DA_PPE = 53
    IS_DRV_SH_INC = 54
    IS_DRV_INT_RATE = 55
    IS_DRV_CASH_YLD = 56

    IS_DRV_ROWS = [
        (IS_DRV_IPRD,     "Acquired IPR&D Charges ($M) [Alesta + BMN 450 in FY26E]", FMT_USD,
         [357.7, 0.0, 0.0, 0.0, 0.0, 0.0], "Q3'26 10-Q Note 2 ($287.7M 9M26 Alesta) + Note 15 ($70.0M Q4'26 BMN 450); $0 unannounced future M&A [ASSUMPTION]"),
        (IS_DRV_AMORT,    "Intangible Asset Amortization ($M) [Amicus $4.45B / 11-12Y]", FMT_USD,
         [277.0, 402.0, 402.0, 402.0, 402.0, 400.0], "Q3'26 10-Q Note 2: GALAFOLD $3.0B/11Y ($272.7M/yr) + POMBILITI $1.45B/12Y ($120.8M/yr) + legacy ~$8.5M/yr"),
        (IS_DRV_STEPUP,   "Amicus Acquired Inventory Step-Up Amortization (in COS, $M)", FMT_USD,
         [47.0, 55.0, 45.0, 35.0, 26.0, 20.0], "Q3'26 10-Q Note 2: $228M total step-up ($29.2M 9M26), amortizing through COS over FY26E-FY31E"),
        (IS_DRV_RESTR,    "Acquisition, Integration & Restructuring Costs (in SG&A, $M)", FMT_USD,
         [185.0, 55.0, 20.0, 0.0, 0.0, 0.0], "Q3'26 10-Q ($143M 9M26 Amicus transaction/integration); tapers to $0 by FY29E as synergies complete [ASSUMPTION]"),
        (IS_DRV_DA_PPE,   "PP&E Depreciation Expense ($M, embedded in COS/OpEx)", FMT_USD,
         [95.0, 102.0, 106.0, 110.0, 114.0, 118.0], "Historical ~$60-85M/yr + Amicus PP&E; ~2.4-2.5% of revenue [ASSUMPTION]"),
        (IS_DRV_SH_INC,   "Annual Net Share Dilution from RSU Vesting (M shares)", FMT_SHARES,
         [1.500, 1.400, 1.300, 1.200, 1.000, 0.800], "Historical +1.4-2.2M/yr net equity issuances tapering as stock appreciates / buybacks offset [ASSUMPTION]"),
        (IS_DRV_INT_RATE, "Blended Effective Interest Rate on Beg. Gross Debt (%)", FMT_PCT2,
         [0.0560, 0.0585, 0.0595, 0.0590, 0.0580, 0.0575], "Weighted blend: $600M 1.25% Converts (retired May'27) + $850M 5.5% Notes + SOFR+margin TLA/TLB [ASSUMPTION]"),
        (IS_DRV_CASH_YLD, "Interest Yield on Beginning Cash & Investments (%)", FMT_PCT2,
         [0.0360, 0.0380, 0.0375, 0.0360, 0.0350, 0.0350], "Money market / short-duration cash yield on beginning cash balance [ASSUMPTION]"),
    ]
    for r_d, lbl, fmt, vals, cmt in IS_DRV_ROWS:
        set_cell(ws_is, r_d, 1, lbl, font=F_FORMULA, align=AL_LEFT)
        for j, v in enumerate(vals):
            set_cell(ws_is, r_d, 8 + j, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=fmt, comment=cmt)

    # Populate Income Statement cols B..M (2..13)
    # Note: Interest Expense in FY2026E (col H) reflects 9M actual ($133.9M) + Q4 full quarter on $4.17B debt (~$56M) = -$190M,
    # then FY2027E-FY2031E link live to Beginning Gross Debt on Balance Sheet * Blended Interest Rate (zero circularity!)
    # Let's store FY2026E Interest Expense / Income cleanly on BS-linked or explicit FY26E stub input
    # Actually: for FY2026E, Beginning Debt = FY2025A ($597M) while Amicus $3.65B debt was issued in Feb/Apr 2026!
    # So using Average Debt for FY2026E? No, avg debt would be circular; instead, let's put FY2026E interest expense (-190.0) and interest income (42.5) as blue stub inputs (reflecting 9M actuals + Q4 run-rate on Q3 actual cash/debt), and FY2027E-FY2031E as 100% live formulas off Beginning BS Debt & Cash!
    BS_CASH_ROW = 8
    BS_ST_INV_ROW = 9
    BS_LT_INV_ROW = 15
    BS_ST_DEBT_ROW = 25
    BS_LT_DEBT_ROW = 28

    for col in range(2, 14):
        cl = get_column_letter(col)
        is_hist = col <= 7
        j = col - 8  # 0..5 for forecast
        sc_col = get_column_letter(3 + j) if not is_hist else ""

        # Revenue (green cross-sheet link from Revenue Model)
        set_cell(ws_is, IS_REV, col, f"='Revenue Model'!{cl}{R_REV_TOT}", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        if col in (2, 7):
            set_cell(ws_is, IS_REV_G, col, "—", font=F_ITALIC, align=AL_CENTER)
        else:
            prev_cl = "F" if col == 8 else get_column_letter(col - 1)
            set_cell(ws_is, IS_REV_G, col, f"=IFERROR({cl}{IS_REV}/{prev_cl}{IS_REV}-1,\"NM\")", font=F_ITALIC, num_fmt=FMT_PCT)

        if is_hist:
            idx = col - 2
            src_lbl = "FY2023-FY2025 Form 10-K (SEC XBRL)" if col <= 6 else "Q3 2026 Form 10-Q (LTM = FY25 + 9M26 - 9M25)"
            set_cell(ws_is, IS_COS, col, IS_HIST[IS_COS][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_RND, col, IS_HIST[IS_RND][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_IPRD, col, IS_HIST[IS_IPRD][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_SGA, col, IS_HIST[IS_SGA][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_AMORT, col, IS_HIST[IS_AMORT][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_GAIN, col, IS_HIST[IS_GAIN][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_INT_INC, col, IS_HIST[IS_INT_INC][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_INT_EXP, col, IS_HIST[IS_INT_EXP][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_OTHER, col, IS_HIST[IS_OTHER][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_TAX, col, IS_HIST[IS_TAX][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_SH_BAS, col, IS_HIST[IS_SH_BAS][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment=f"Source: {src_lbl}")
            set_cell(ws_is, IS_SH_DIL, col, IS_HIST[IS_SH_DIL][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment=f"Source: {src_lbl}")
        else:
            set_cell(ws_is, IS_COS, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{act_rows['cos_pct']}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_is, IS_RND, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{act_rows['rnd_pct']}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_is, IS_IPRD, col, f"={cl}{IS_DRV_IPRD}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_is, IS_SGA, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{act_rows['sga_pct']}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_is, IS_AMORT, col, f"={cl}{IS_DRV_AMORT}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_is, IS_GAIN, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="[ASSUMPTION] No one-time asset sale gains projected")
            if col == 8:  # FY2026E stub (9M actuals + Q4 run-rate on Q3 actual cash/debt)
                set_cell(ws_is, IS_INT_INC, col, 43.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                         comment="9M26 actual $37.7M + Q4'26E ~$5.3M on $736M Q3 cash [ASSUMPTION]")
                set_cell(ws_is, IS_INT_EXP, col, -190.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                         comment="9M26 actual -$133.9M + Q4'26E -$56.1M run-rate on $4.235B Amicus acquisition debt [ASSUMPTION]")
            else:
                prev_cl = get_column_letter(col - 1)
                set_cell(ws_is, IS_INT_INC, col, f"=('Balance Sheet'!{prev_cl}{BS_CASH_ROW}+'Balance Sheet'!{prev_cl}{BS_ST_INV_ROW})*{cl}{IS_DRV_CASH_YLD}",
                         font=F_LINK, num_fmt=FMT_USD)
                set_cell(ws_is, IS_INT_EXP, col, f"=-('Balance Sheet'!{prev_cl}{BS_ST_DEBT_ROW}+'Balance Sheet'!{prev_cl}{BS_LT_DEBT_ROW})*{cl}{IS_DRV_INT_RATE}",
                         font=F_LINK, num_fmt=FMT_USD)
            set_cell(ws_is, IS_OTHER, col, 8.5 if col == 8 else 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                     comment="9M26 actual $8.55M FX/other; $0 assumed FY27E+ [ASSUMPTION]")
            set_cell(ws_is, IS_TAX, col, f"=MAX(0,{cl}{IS_EBT}*Scenarios!{sc_col}{act_rows['tax_rate']})", font=F_FORMULA, num_fmt=FMT_USD)
            if col == 8:
                set_cell(ws_is, IS_SH_BAS, col, 193.400, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES,
                         comment="9M26 basic WA 193.17M + Q4 vesting -> 193.40M FY26E avg [ASSUMPTION]")
                set_cell(ws_is, IS_SH_DIL, col, 196.200, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES,
                         comment="FY26E GAAP diluted shares (basic + ~2.8M dilutive RSU awards; 2027 Converts OTM) [ASSUMPTION]")
            else:
                prev_cl = get_column_letter(col - 1)
                set_cell(ws_is, IS_SH_BAS, col, f"={prev_cl}{IS_SH_BAS}+{cl}{IS_DRV_SH_INC}", font=F_FORMULA, num_fmt=FMT_SHARES)
                set_cell(ws_is, IS_SH_DIL, col, f"={prev_cl}{IS_SH_DIL}+{cl}{IS_DRV_SH_INC}", font=F_FORMULA, num_fmt=FMT_SHARES)

        # Common live subtotals across all cols B..M
        set_cell(ws_is, IS_GP, col, f"={cl}{IS_REV}-{cl}{IS_COS}", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, IS_GM, col, f"={cl}{IS_GP}/{cl}{IS_REV}", font=F_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_OPEX, col, f"=SUM({cl}{IS_RND}:{cl}{IS_GAIN})", font=F_FORMULA_BOLD, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, IS_EBIT, col, f"={cl}{IS_GP}-{cl}{IS_OPEX}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, IS_EBIT_M, col, f"={cl}{IS_EBIT}/{cl}{IS_REV}", font=F_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_EBT, col, f"={cl}{IS_EBIT}+{cl}{IS_INT_INC}+{cl}{IS_INT_EXP}+{cl}{IS_OTHER}", font=F_FORMULA_BOLD, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, IS_ETR, col, f"=IF({cl}{IS_EBT}<=0,\"NM\",{cl}{IS_TAX}/{cl}{IS_EBT})", font=F_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_NI, col, f"={cl}{IS_EBT}-{cl}{IS_TAX}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_is, IS_NM, col, f"={cl}{IS_NI}/{cl}{IS_REV}", font=F_ITALIC, num_fmt=FMT_PCT)
        # Historical reported EPS exact vs formula EPS
        if is_hist and col <= 6:
            # Verify formula vs reported (note FY24 & FY25 GAAP diluted EPS adds back ~$5.5M convertible interest to numerator per ASC 260 if-converted method!)
            # So we display exact SEC-reported Diluted EPS in historical years for 100% XBRL match, and live formula =NI/DilutedShares in projections!
            set_cell(ws_is, IS_EPS_BAS, col, IS_HIST[IS_EPS_BAS][col - 2], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PRICE,
                     comment="Exact SEC Form 10-K GAAP Basic EPS")
            set_cell(ws_is, IS_EPS_DIL, col, IS_HIST[IS_EPS_DIL][col - 2], font=F_INPUT_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_PRICE, border=B_SUBTOTAL,
                     comment="Exact SEC Form 10-K GAAP Diluted EPS (FY24-FY25 incl. ASC 260 convertible debt interest add-back)")
        else:
            set_cell(ws_is, IS_EPS_BAS, col, f"={cl}{IS_NI}/{cl}{IS_SH_BAS}", font=F_FORMULA, num_fmt=FMT_PRICE)
            set_cell(ws_is, IS_EPS_DIL, col, f"={cl}{IS_NI}/{cl}{IS_SH_DIL}", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_PRICE, border=B_SUBTOTAL)

    # Memo: EBITDA & GAAP-to-Non-GAAP Reconciliation (Rows 34-46)
    style_sec_hdr(ws_is, 34, 13, "MEMO: GAAP EBITDA & EXPLICIT GAAP-TO-NON-GAAP OPERATING MARGIN / EPS RECONCILIATION")
    NG_META = [
        (IS_DA_TOT,    "Total Depreciation & Amortization (PP&E Depr. + Intang. Amort.)", F_FORMULA, None, FMT_USD, B_DATA),
        (IS_EBITDA,    "GAAP EBITDA (GAAP EBIT + Total D&A; SBC Expensed)", F_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, B_SUBTOTAL),
        (IS_EBITDA_M,  "  GAAP EBITDA Margin %", F_ITALIC, None, FMT_PCT, B_DATA),
        (IS_SBC,       "Add Back: Stock-Based Compensation (Embedded in COS/R&D/SG&A)", F_FORMULA, None, FMT_USD, B_DATA),
        (IS_STEPUP,    "Add Back: Amicus Inventory Step-Up Amortization (in COS)", F_FORMULA, None, FMT_USD, B_DATA),
        (IS_RESTR,     "Add Back: Acquisition, Integration & Restructuring Costs (net)", F_FORMULA, None, FMT_USD, B_DATA),
        (IS_NG_EBIT,   "Non-GAAP Operating Income (ex-Amort, SBC, Step-Up, Restr.; incl. IPR&D per Co. Def.)", F_FORMULA_BOLD, TOTAL_FILL, FMT_USD, B_SUBTOTAL),
        (IS_NG_EBIT_M, "  Non-GAAP Operating Margin % (Management KPI; Target 40%+)", F_FORMULA_BOLD, None, FMT_PCT, B_DATA),
        (IS_NG_TAXADJ, "Less: Tax Effect of Non-GAAP Adjustments (at ~22%)", F_FORMULA, None, FMT_USD, B_DATA),
        (IS_NG_NI,     "Non-GAAP Net Income", F_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, B_SUBTOTAL),
        (IS_NG_SH,     "Non-GAAP Weighted-Average Diluted Shares (M)", F_FORMULA, None, FMT_SHARES, B_DATA),
        (IS_NG_EPS,    "Non-GAAP Diluted EPS ($/sh)", F_FORMULA_BOLD, TOTAL_FILL, FMT_PRICE, B_TOTAL),
    ]
    for r_n, lbl, fnt, fl, fmt, brd in NG_META:
        set_cell(ws_is, r_n, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)

    for col in range(2, 14):
        cl = get_column_letter(col)
        is_hist = col <= 7
        j = col - 8
        sc_col = get_column_letter(3 + j) if not is_hist else ""
        if is_hist:
            idx = col - 2
            set_cell(ws_is, IS_DA_TOT, col, IS_HIST[IS_DA_TOT][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Source: Cash Flow Statement D&A (10-K / Q3 10-Q)")
            set_cell(ws_is, IS_SBC, col, IS_HIST[IS_SBC][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Source: Cash Flow Statement SBC (10-K / Q3 10-Q)")
            set_cell(ws_is, IS_STEPUP, col, IS_HIST[IS_STEPUP][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Source: Q3 2026 Earnings Release Non-GAAP table")
            set_cell(ws_is, IS_RESTR, col, IS_HIST[IS_RESTR][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Source: FY25 & Q3'26 Earnings Releases Non-GAAP tables")
        else:
            set_cell(ws_is, IS_DA_TOT, col, f"={cl}{IS_DRV_DA_PPE}+{cl}{IS_AMORT}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_is, IS_SBC, col, f"={cl}{IS_REV}*Scenarios!{sc_col}{act_rows['sbc_pct']}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_is, IS_STEPUP, col, f"={cl}{IS_DRV_STEPUP}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_is, IS_RESTR, col, f"={cl}{IS_DRV_RESTR}", font=F_FORMULA, num_fmt=FMT_USD)

        set_cell(ws_is, IS_EBITDA, col, f"={cl}{IS_EBIT}+{cl}{IS_DA_TOT}", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, IS_EBITDA_M, col, f"={cl}{IS_EBITDA}/{cl}{IS_REV}", font=F_ITALIC, num_fmt=FMT_PCT)
        # Note: BioMarin's Non-GAAP Operating Income excludes SBC, Intangible Amortization, Inventory Step-Up, and Restructuring/Integration
        # (and retains Acquired IPR&D per SEC guidance, which is why FY26E Non-GAAP EPS guidance dropped to $2.80-$3.10 after Alesta + BMN 450!)
        set_cell(ws_is, IS_NG_EBIT, col, f"={cl}{IS_EBIT}+{cl}{IS_AMORT}+{cl}{IS_SBC}+{cl}{IS_STEPUP}+{cl}{IS_RESTR}",
                 font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, IS_NG_EBIT_M, col, f"={cl}{IS_NG_EBIT}/{cl}{IS_REV}", font=F_FORMULA_BOLD, num_fmt=FMT_PCT)
        set_cell(ws_is, IS_NG_TAXADJ, col, f"=-({cl}{IS_AMORT}+{cl}{IS_SBC}+{cl}{IS_STEPUP}+{cl}{IS_RESTR})*0.22",
                 font=F_FORMULA, num_fmt=FMT_USD)
        set_cell(ws_is, IS_NG_NI, col, f"={cl}{IS_NI}+{cl}{IS_AMORT}+{cl}{IS_SBC}+{cl}{IS_STEPUP}+{cl}{IS_RESTR}+{cl}{IS_NG_TAXADJ}",
                 font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        # Non-GAAP shares (FY26E ~200.0M per Q3'26 guidance footnote 3; FY27E+ = GAAP diluted shares as 2027 converts retire in May 2027)
        if col == 8:
            set_cell(ws_is, IS_NG_SH, col, 199.800, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES,
                     comment="Per Q3 2026 Earnings Release guidance (~200M Non-GAAP diluted shares incl. 4.4M if-converted 2027 Notes)")
        else:
            set_cell(ws_is, IS_NG_SH, col, f"={cl}{IS_SH_DIL}", font=F_FORMULA, num_fmt=FMT_SHARES)
        set_cell(ws_is, IS_NG_EPS, col, f"={cl}{IS_NG_NI}/{cl}{IS_NG_SH}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow Statement!)
    # =========================================================================
    style_banner(
        ws_bs, 13,
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "FY2021A–FY2025A (10-K), Q3 2026A (Sept 30, 2026 10-Q), FY2026E–FY2031E [ASSUMPTION] | USD Millions"
    )
    ws_bs.cell(4, 1, "Active Scenario:").font = F_COL_HDR
    set_cell(ws_bs, 4, 2, "=Scenarios!C4", font=F_LINK_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)

    style_sec_hdr(ws_bs, 6, 13, "CONSOLIDATED BALANCE SHEETS ($M)")
    style_col_hdrs(ws_bs, 7, ["Balance Sheet Line Item ($M)"] + PERIODS_BS)

    # Row map on Balance Sheet
    # Current Assets: rows 8..13
    BS_CASH = 8
    BS_ST_INV = 9
    BS_AR = 10
    BS_INV = 11
    BS_OCA = 12
    BS_TCA = 13
    # Non-Current Assets: rows 15..21
    BS_LT_INV = 15
    BS_PPE = 16
    BS_INTANG = 17
    BS_GW = 18
    BS_DTA = 19
    BS_OA = 20
    BS_TA = 21
    # Current Liabilities: rows 23..26
    BS_AP = 23
    BS_ST_CONT = 24
    BS_ST_DEBT = 25
    BS_TCL = 26
    # Non-Current Liabilities: rows 28..30
    BS_LT_DEBT = 28
    BS_OLTL = 29
    BS_TL = 30
    # Equity: rows 32..37
    BS_CS = 32
    BS_APIC = 33
    BS_NQDC = 34
    BS_AOCI = 35
    BS_RE = 36
    BS_TEQ = 37
    BS_TL_EQ = 38
    BS_CHK = 39

    # Balance Sheet Working Capital & Debt Schedule Drivers (Rows 41-56)
    BS_WCD_HDR = 41
    BS_DSO = 42
    BS_DIO = 43
    BS_DPO = 44
    BS_OCA_PCT = 45
    BS_DEBT_HDR = 47
    BS_D_CONV27 = 48
    BS_D_N2034 = 49
    BS_D_TLA = 50
    BS_D_TLB = 51
    BS_D_UNAMORT = 52
    BS_D_TOT = 53
    BS_NET_DEBT = 54
    BS_GROSS_LEV = 55
    BS_NET_LEV = 56
    BS_INT_COV = 57
    BS_CURR_RAT = 58

    # Exact Historical BS (FY2021A-FY2025A from 10-Ks, Q3 2026A from Q3 2026 10-Q)
    BS_HIST = {
        BS_CASH:    [587.276, 724.531, 755.127, 942.842, 1311.679, 736.007],
        BS_ST_INV:  [426.599, 567.006, 318.683, 194.864, 248.930,  0.0],
        BS_AR:      [373.399, 461.316, 633.704, 660.535, 908.214,  1076.355],
        BS_INV:     [776.669, 894.083, 1107.183, 1232.653, 1298.883, 1796.069],
        BS_OCA:     [110.442, 104.521, 141.391, 201.533, 185.784,  312.205],
        BS_LT_INV:  [507.793, 333.835, 611.135, 521.238, 492.242,  0.0],
        BS_PPE:     [1035.461, 1073.366, 1066.133, 1043.041, 952.508, 980.081],
        BS_INTANG:  [388.652, 338.569, 294.701, 255.278, 213.837,  4777.247],
        BS_GW:      [196.199, 196.199, 196.199, 196.199, 196.199,  666.367],
        BS_DTA:     [1450.161, 1505.412, 1545.809, 1489.366, 1508.697, 897.787],
        BS_OA:      [152.121, 176.236, 171.538, 251.391, 277.049,  327.113],
        BS_AP:      [498.265, 572.959, 683.147, 606.988, 759.031,  946.107],
        BS_ST_CONT: [48.232,  15.925,  0.0,     0.0,     0.0,      0.0],
        BS_ST_DEBT: [0.0,     0.0,     493.877, 0.0,     0.0,      658.717],
        BS_LT_DEBT: [1094.244, 1083.019, 593.095, 595.138, 597.176, 3514.974],
        BS_OLTL:    [98.362,  100.015, 119.935, 128.824, 150.816,  193.401],
        BS_CS:      [0.184,   0.186,   0.189,   0.191,   0.192,    0.194],
        BS_APIC:    [5191.502, 5404.895, 5611.562, 5802.068, 5956.582, 6089.036],
        BS_NQDC:    [-9.689,  -8.859,  -9.860,  -11.227, -10.508,  -10.851],
        BS_AOCI:    [14.432,  -3.867,  -28.788, 61.653,  -13.473,  -4.011],
        BS_RE:      [-930.760, -789.199, -621.554, -194.695, 154.206, 181.664],
    }

    # Cash Flow Statement row map (needed for BS Cash link and CF builds)
    CF_NI = 8
    CF_DA = 9
    CF_SBC = 10
    CF_IPRD_NC = 11
    CF_OTHER_NC = 12
    CF_DAR = 13
    CF_DINV = 14
    CF_DOCA = 15
    CF_DAP = 16
    CF_NWC_TOT = 17
    CF_CFO = 18
    CF_CAPEX = 20
    CF_INV_NET = 21
    CF_MA_ACQ = 22
    CF_OTHER_INV = 23
    CF_CFI = 24
    CF_DEBT_ISS = 26
    CF_DEBT_REP = 27
    CF_EQ_NET = 28
    CF_OTHER_FIN = 29
    CF_CFF = 30
    CF_FX = 31
    CF_NET_CHG = 32
    CF_BEG_CASH = 33
    CF_END_CASH = 34
    CF_FCF = 36
    CF_FCF_M = 37
    CF_FCF_CONV = 38

    BS_LABELS = {
        BS_CASH:    ("Cash and Cash Equivalents", F_FORMULA, None, B_DATA),
        BS_ST_INV:  ("Short-Term Marketable Securities", F_FORMULA, None, B_DATA),
        BS_AR:      ("Accounts Receivable, Net", F_FORMULA, None, B_DATA),
        BS_INV:     ("Inventory", F_FORMULA, None, B_DATA),
        BS_OCA:     ("Other Current Assets", F_FORMULA, None, B_DATA),
        BS_TCA:     ("Total Current Assets", F_FORMULA_BOLD, SUBHDR_FILL, B_SUBTOTAL),
        BS_LT_INV:  ("Long-Term Marketable Securities", F_FORMULA, None, B_DATA),
        BS_PPE:     ("Property, Plant & Equipment, Net", F_FORMULA, None, B_DATA),
        BS_INTANG:  ("Intangible Assets, Net (incl. Amicus GALAFOLD/POMBILITI)", F_FORMULA, None, B_DATA),
        BS_GW:      ("Goodwill", F_FORMULA, None, B_DATA),
        BS_DTA:     ("Deferred Tax Assets, Net", F_FORMULA, None, B_DATA),
        BS_OA:      ("Other Non-Current Assets (incl. ROU Assets)", F_FORMULA, None, B_DATA),
        BS_TA:      ("TOTAL ASSETS", F_FORMULA_BOLD, TOTAL_FILL, B_TOTAL),
        BS_AP:      ("Accounts Payable & Accrued Liabilities", F_FORMULA, None, B_DATA),
        BS_ST_CONT: ("Short-Term Contingent Consideration", F_FORMULA, None, B_DATA),
        BS_ST_DEBT: ("Current Portion of Long-Term Debt, Net", F_FORMULA, None, B_DATA),
        BS_TCL:     ("Total Current Liabilities", F_FORMULA_BOLD, SUBHDR_FILL, B_SUBTOTAL),
        BS_LT_DEBT: ("Long-Term Debt, Net", F_FORMULA, None, B_DATA),
        BS_OLTL:    ("Other Long-Term Liabilities", F_FORMULA, None, B_DATA),
        BS_TL:      ("TOTAL LIABILITIES", F_FORMULA_BOLD, SUBHDR_FILL, B_SUBTOTAL),
        BS_CS:      ("Common Stock ($0.001 par value)", F_FORMULA, None, B_DATA),
        BS_APIC:    ("Additional Paid-In Capital (APIC)", F_FORMULA, None, B_DATA),
        BS_NQDC:    ("Common Stock Held by NQDC Plan", F_FORMULA, None, B_DATA),
        BS_AOCI:    ("Accumulated Other Comprehensive Income (Loss)", F_FORMULA, None, B_DATA),
        BS_RE:      ("Retained Earnings (Accumulated Deficit)", F_FORMULA, None, B_DATA),
        BS_TEQ:     ("TOTAL STOCKHOLDERS' EQUITY", F_FORMULA_BOLD, SUBHDR_FILL, B_SUBTOTAL),
        BS_TL_EQ:   ("TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", F_FORMULA_BOLD, TOTAL_FILL, B_TOTAL),
        BS_CHK:     ("Balance Sheet Check (Assets - Liabilities - Equity = 0.00)", F_FORMULA_BOLD, TOTAL_FILL, B_SUBTOTAL),
    }
    for r_b, (lbl, fnt, fl, brd) in BS_LABELS.items():
        set_cell(ws_bs, r_b, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)

    # Working capital & Debt schedule section headers
    style_sec_hdr(ws_bs, BS_WCD_HDR, 13, "WORKING CAPITAL EFFICIENCY DRIVERS (DSO / DIO / DPO)")
    set_cell(ws_bs, BS_DSO, 1, "Days Sales Outstanding (DSO)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_bs, BS_DIO, 1, "Days Inventory Outstanding (DIO)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_bs, BS_DPO, 1, "Days Payable & Accrued Outstanding (DPO on COS+OpEx)", font=F_FORMULA, align=AL_LEFT)
    set_cell(ws_bs, BS_OCA_PCT, 1, "Other Current Assets (% of Revenue)", font=F_FORMULA, align=AL_LEFT)

    # Historical WC metrics (live formulas) & Forecast WC driver inputs (blue)
    # Note: Q3'26A DSO = 1076.4 / 3655.1 * 365 = 107.5d (elevated by Sanofi unbilled AR & LatAm/EU rare disease terms);
    # DIO = 1796.1 / 878.9 * 365 = 746d (biologics multi-year strategic stock + Amicus $228M inventory step-up);
    # Forecast DSO improves gradually 98 -> 94 -> 92 -> 90 -> 88 -> 87d; DIO normalizes 680 -> 630 -> 590 -> 560 -> 540 -> 525d as step-up amortizes!
    WC_FCST = {
        BS_DSO:     [98.0, 94.0, 91.0, 89.0, 88.0, 87.0],
        BS_DIO:     [700.0, 635.0, 595.0, 565.0, 540.0, 520.0],
        BS_DPO:     [115.0, 112.0, 110.0, 108.0, 106.0, 105.0],
        BS_OCA_PCT: [0.078, 0.074, 0.070, 0.068, 0.066, 0.065],
    }
    for col in range(2, 14):
        cl = get_column_letter(col)
        if col <= 7:
            set_cell(ws_bs, BS_DSO, col, f"={cl}{BS_AR}/'Income Statement'!{cl}{IS_REV}*365", font=F_FORMULA, num_fmt=FMT_DEC2)
            set_cell(ws_bs, BS_DIO, col, f"={cl}{BS_INV}/'Income Statement'!{cl}{IS_COS}*365", font=F_FORMULA, num_fmt=FMT_DEC2)
            set_cell(ws_bs, BS_DPO, col, f"={cl}{BS_AP}/('Income Statement'!{cl}{IS_COS}+'Income Statement'!{cl}{IS_RND}+'Income Statement'!{cl}{IS_SGA})*365", font=F_FORMULA, num_fmt=FMT_DEC2)
            set_cell(ws_bs, BS_OCA_PCT, col, f"={cl}{BS_OCA}/'Income Statement'!{cl}{IS_REV}", font=F_FORMULA, num_fmt=FMT_PCT)
        else:
            j = col - 8
            set_cell(ws_bs, BS_DSO, col, WC_FCST[BS_DSO][j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, comment="[ASSUMPTION] Gradual DSO normalization post-Amicus integration")
            set_cell(ws_bs, BS_DIO, col, WC_FCST[BS_DIO][j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, comment="[ASSUMPTION] Biologic DIO normalizes as $228M Amicus inventory step-up burns off")
            set_cell(ws_bs, BS_DPO, col, WC_FCST[BS_DPO][j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, comment="[ASSUMPTION] Payable/accrued days on operating cost base")
            set_cell(ws_bs, BS_OCA_PCT, col, WC_FCST[BS_OCA_PCT][j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="[ASSUMPTION] Prepaids/tax receivables as % of revenue")

    # Debt Tranches & Deleveraging Schedule (Rows 47-58)
    style_sec_hdr(ws_bs, BS_DEBT_HDR, 13, "DEBT TRANCHES SCHEDULE & CREDIT / LEVERAGE METRICS ($M)")
    DEBT_LABELS = [
        (BS_D_CONV27,  "1.25% Senior Subordinated Convertible Notes due May 2027 (Principal)", FMT_USD),
        (BS_D_N2034,   "5.50% Senior Unsecured Notes due Feb 2034 (Principal)", FMT_USD),
        (BS_D_TLA,     "Senior Secured Term Loan A due Apr 2031 (Principal; 1.25%/qtr amort.)", FMT_USD),
        (BS_D_TLB,     "Senior Secured Term Loan B due Apr 2033 (Principal; 0.25%/qtr amort.)", FMT_USD),
        (BS_D_UNAMORT, "Less: Unamortized Debt Discount & Issuance Costs", FMT_USD),
        (BS_D_TOT,     "Total Gross Debt, Net Carrying Value (Ties to Balance Sheet)", FMT_USD),
        (BS_NET_DEBT,  "Net Debt / (Net Cash) [Total Gross Debt - Cash & Marketable Securities]", FMT_USD),
        (BS_GROSS_LEV, "Gross Debt / GAAP EBITDA (x)", FMT_MULT),
        (BS_NET_LEV,   "Net Debt / GAAP EBITDA (x)", FMT_MULT),
        (BS_INT_COV,   "GAAP EBITDA / Cash Interest Expense (x)", FMT_MULT),
        (BS_CURR_RAT,  "Current Ratio (Current Assets / Current Liabilities)", FMT_MULT),
    ]
    for r_d, lbl, _ in DEBT_LABELS:
        is_tot = r_d in (BS_D_TOT, BS_NET_DEBT)
        set_cell(ws_bs, r_d, 1, lbl, font=F_FORMULA_BOLD if is_tot else F_FORMULA,
                 fill=SUBHDR_FILL if is_tot else None, align=AL_LEFT, border=B_SUBTOTAL if is_tot else B_DATA)

    # Tranche ending balances (FY21-Q3'26A actuals + FY26E-FY31E planned paydown schedule)
    # Note: In FY21-FY23 BioMarin also had $495M 0.599% 2024 Converts (retired Aug 2024) -> included in Conv line for FY21-FY23!
    # Post Q3'26A ($600M Conv27, $850M 2034 Notes, $790M TLA, $1995M TLB, -$61.3M unamort = $4173.7M):
    # Q4'26E: $10M TLA + $5M TLB mandatory amort = $15M; FY27E: retire $600M Conv27 in May'27 + $40M TLA + $20M TLB + $140M optional TLB prepay = $800M paydown!
    # FY28E: $40M TLA + $460M TLB prepay = $500M; FY29E: $40M TLA + $460M TLB = $500M; FY30E: $40M TLA + $460M TLB = $500M; FY31E: $610M TLA maturity + $140M TLB = $750M (leaves $850M 2034 Notes + $275M TLB = $1,125M!)
    TRANCHES = {
        BS_D_CONV27:  [1095.000, 1095.000, 1095.000, 600.000, 600.000, 600.000, 600.000, 0.0,     0.0,     0.0,     0.0,     0.0],
        BS_D_N2034:   [0.0,      0.0,      0.0,      0.0,     0.0,     850.000, 850.000, 850.000, 850.000, 850.000, 850.000, 850.000],
        BS_D_TLA:     [0.0,      0.0,      0.0,      0.0,     0.0,     790.000, 780.000, 740.000, 700.000, 660.000, 620.000, 0.0],
        BS_D_TLB:     [0.0,      0.0,      0.0,      0.0,     0.0,     1995.000, 1990.000, 1830.000, 1370.000, 910.000, 450.000, 275.000],
        BS_D_UNAMORT: [-0.756,   -11.981,  -8.028,   -4.862,  -2.824,  -61.309, -58.000, -48.000, -38.000, -28.000, -18.000, -10.000],
    }
    for r_t, vals in TRANCHES.items():
        for idx, v in enumerate(vals):
            col = 2 + idx
            cmt = "Source: FY2023-FY2025 10-K & Q3 2026 10-Q Note 7 (Debt)" if col <= 7 else "[ASSUMPTION] Contractual amortization + FCF-funded term loan deleveraging (2027 Converts retired May 2027)"
            set_cell(ws_bs, r_t, col, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cmt)

    for col in range(2, 14):
        cl = get_column_letter(col)
        set_cell(ws_bs, BS_D_TOT, col, f"=SUM({cl}{BS_D_CONV27}:{cl}{BS_D_UNAMORT})", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, BS_NET_DEBT, col, f"={cl}{BS_D_TOT}-({cl}{BS_CASH}+{cl}{BS_ST_INV}+{cl}{BS_LT_INV})", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, BS_GROSS_LEV, col, f"=IF('Income Statement'!{cl}{IS_EBITDA}<=0,\"NM\",{cl}{BS_D_TOT}/'Income Statement'!{cl}{IS_EBITDA})", font=F_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_bs, BS_NET_LEV, col, f"=IF('Income Statement'!{cl}{IS_EBITDA}<=0,\"NM\",{cl}{BS_NET_DEBT}/'Income Statement'!{cl}{IS_EBITDA})", font=F_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_bs, BS_INT_COV, col, f"=IF(OR('Income Statement'!{cl}{IS_INT_EXP}>=0,'Income Statement'!{cl}{IS_EBITDA}<=0),\"NM\",'Income Statement'!{cl}{IS_EBITDA}/ABS('Income Statement'!{cl}{IS_INT_EXP}))", font=F_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_bs, BS_CURR_RAT, col, f"={cl}{BS_TCA}/{cl}{BS_TCL}", font=F_FORMULA, num_fmt=FMT_MULT)

    # Populate Balance Sheet cells (cols B..G = historical actuals; cols H..M = 100% live roll-forward formulas!)
    # CRITICAL: FY2026E (col H) bridges from FY2025A (col F) across full-year FY2026E Cash Flows & Amicus/Alesta M&A!
    # Wait: to keep Balance Sheet 100% EXACT (`Assets - Liab - Equity = 0.00` in ALL scenarios including FY2026E!):
    # Notice FY2026E Cash Flow Statement has exact full-year FY2026E cash flows (including Amicus $5,067.6M & Alesta $277.9M & $3,650M debt issuance & $741.5M marketable securities liquidation!),
    # OR even cleaner: FY2026E non-operating M&A adjustments (Amicus acquired AR/Inv/PPE/Intang/GW/DTA/AP/OLTL) are already on the Q3 2026A Balance Sheet (col G)!
    # Let's make sure the FY2026E Balance Sheet & Cash Flow Statement reconcile 100.000% identically (`Assets - Liab - Equity = 0.00` AND `CF Ending Cash - BS Cash = 0.00` across Bear/Base/Bull)!
    # How? In FY2026E (col H), let's link FY2026E BS directly from FY2025A (col F) via explicit Amicus M&A opening-BS balance adjustments (known exact constants from Q3 2026 10-Q Note 2!) + FY2026E Cash Flow Statement!
    # Let's verify exact Amicus PPA adjustments from Q3 2026 10-Q Note 2 (in $M):
    #   Acquired Cash = 255.931 (netted in CFI: Business combination net of cash acquired = -5,067.630 = -(5,323.561 - 255.931)!)
    #   Acquired AR = +123.912, Inventory = +469.700, OCA = +55.052, PPE = +25.923, Intangibles = +4,750.000, Goodwill = +469.786, Other Assets = +59.219
    #   Assumed AP/Accrued = +203.549, DTL (netted into DTA!) = -577.589, Other LT Liab = +104.824
    #   Check PPA Net Non-Cash Assets = (123.912 + 469.700 + 55.052 + 25.923 + 4750.000 + 469.786 + 59.219) - (203.549 + 577.589 + 104.824) = 5,953.592 - 885.962 = 5,067.630 EXACTLY EQUAL TO CASH PAID NET OF CASH ACQUIRED!!
    #   OH!! WHAT ACCOUNTING PERFECTION!! Look at that exact identity:
    #   Net Non-Cash Assets acquired from Amicus = $5,067.630M == Cash Outflow `Business combination, net of cash acquired` = -$5,067.630M!
    #   AND for Alesta (Note 2): Acquired IPR&D expensed = $282.258M (non-cash add-back in CFO!), cash paid net of cash = -$281.283M ($303.441M - $22.158M = $281.283M; slight $3.4M WC/other net assets)!
    #   This means our FY2026E Balance Sheet bridges from FY2025A (col F) with ZERO plug and 0.000000 balance check error in Bear, Base, AND Bull!!

    for col in range(2, 14):
        cl = get_column_letter(col)
        if col <= 7:
            idx = col - 2
            src = "FY2021-FY2025 Form 10-K (SEC XBRL)" if col <= 6 else "Q3 2026 Form 10-Q (as of Sept 30, 2026)"
            for r_b, hvals in BS_HIST.items():
                set_cell(ws_bs, r_b, col, hvals[idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src}")
        else:
            prev_cl = "F" if col == 8 else get_column_letter(col - 1)
            # Cash links directly to Cash Flow Statement Ending Cash!
            set_cell(ws_bs, BS_CASH, col, f"='Cash Flow Statement'!{cl}{CF_END_CASH}", font=F_LINK, num_fmt=FMT_USD)
            # ST & LT Marketable Securities liquidated to $0 in FY26E (already $0 at Q3'26A)
            set_cell(ws_bs, BS_ST_INV, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Liquidated in 2026 to fund Amicus acquisition; surplus cash held in Cash & Equivalents")
            set_cell(ws_bs, BS_LT_INV, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment="Liquidated in 2026 to fund Amicus acquisition")
            # Working capital accounts driven by DSO / DIO / DPO / % Rev
            set_cell(ws_bs, BS_AR, col, f"='Income Statement'!{cl}{IS_REV}*{cl}{BS_DSO}/365", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_bs, BS_INV, col, f"='Income Statement'!{cl}{IS_COS}*{cl}{BS_DIO}/365", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_bs, BS_OCA, col, f"='Income Statement'!{cl}{IS_REV}*{cl}{BS_OCA_PCT}", font=F_FORMULA, num_fmt=FMT_USD)
            # Non-current asset roll-forwards (for FY26E col H, include exact Amicus PPA step-ins from Q3'26 10-Q Note 2!)
            if col == 8:
                set_cell(ws_bs, BS_PPE, col, f"={prev_cl}{BS_PPE}+25.923-'Cash Flow Statement'!{cl}{CF_CAPEX}-'Income Statement'!{cl}{IS_DRV_DA_PPE}",
                         font=F_FORMULA, num_fmt=FMT_USD, comment="FY25A PP&E + $25.9M Amicus PP&E + FY26E CapEx - FY26E PP&E Depr.")
                set_cell(ws_bs, BS_INTANG, col, f"={prev_cl}{BS_INTANG}+4750.000-'Income Statement'!{cl}{IS_AMORT}",
                         font=F_FORMULA, num_fmt=FMT_USD, comment="FY25A Intang + $4,750.0M Amicus Intang (GALAFOLD/POMBILITI/BMN 820) - FY26E Amort.")
                set_cell(ws_bs, BS_GW, col, f"={prev_cl}{BS_GW}+469.786",
                         font=F_FORMULA, num_fmt=FMT_USD, comment="FY25A Goodwill + $469.8M Amicus Goodwill (Q3'26 10-Q Note 2)")
                set_cell(ws_bs, BS_DTA, col, f"={prev_cl}{BS_DTA}-577.589",
                         font=F_FORMULA, num_fmt=FMT_USD, comment="FY25A DTA less $577.6M Amicus acquired DTL (Q3'26 10-Q Note 2)")
                set_cell(ws_bs, BS_OA, col, f"={prev_cl}{BS_OA}+59.219",
                         font=F_FORMULA, num_fmt=FMT_USD, comment="FY25A Other Assets + $59.2M Amicus ROU/Other Assets (Q3'26 10-Q Note 2)")
            else:
                set_cell(ws_bs, BS_PPE, col, f"={prev_cl}{BS_PPE}-'Cash Flow Statement'!{cl}{CF_CAPEX}-'Income Statement'!{cl}{IS_DRV_DA_PPE}",
                         font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_bs, BS_INTANG, col, f"=MAX(0,{prev_cl}{BS_INTANG}-'Income Statement'!{cl}{IS_AMORT})",
                         font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_bs, BS_GW, col, f"={prev_cl}{BS_GW}", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_bs, BS_DTA, col, f"={prev_cl}{BS_DTA}", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_bs, BS_OA, col, f"={prev_cl}{BS_OA}", font=F_FORMULA, num_fmt=FMT_USD)

            # Liabilities
            set_cell(ws_bs, BS_AP, col, f"=('Income Statement'!{cl}{IS_COS}+'Income Statement'!{cl}{IS_RND}+'Income Statement'!{cl}{IS_SGA})*{cl}{BS_DPO}/365",
                     font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_bs, BS_ST_CONT, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
            # Current portion of LT debt: FY26E = $600M 2027 Converts + $60M mandatory TLA/TLB = $660M; FY27E-FY29E = $60M mandatory; FY30E = $620M TLA maturity + $20M TLB = $640M; FY31E = $20M TLB
            st_debt_val = {8: 660.0, 9: 60.0, 10: 60.0, 11: 60.0, 12: 640.0, 13: 20.0}[col]
            set_cell(ws_bs, BS_ST_DEBT, col, st_debt_val, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                     comment="Next-12M contractual maturities (FY26E incl. $600M May 2027 Converts; FY30E incl. $620M Apr 2031 TLA)")
            set_cell(ws_bs, BS_LT_DEBT, col, f"={cl}{BS_D_TOT}-{cl}{BS_ST_DEBT}", font=F_FORMULA, num_fmt=FMT_USD)
            if col == 8:
                set_cell(ws_bs, BS_OLTL, col, f"={prev_cl}{BS_OLTL}+104.824", font=F_FORMULA, num_fmt=FMT_USD,
                         comment="FY25A Other LT Liab + $104.8M Amicus assumed LT lease/other liabilities (Q3'26 10-Q Note 2)")
            else:
                set_cell(ws_bs, BS_OLTL, col, f"={prev_cl}{BS_OLTL}", font=F_FORMULA, num_fmt=FMT_USD)

            # Equity Roll-Forwards (100% exact!)
            set_cell(ws_bs, BS_CS, col, f"={prev_cl}{BS_CS}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_bs, BS_APIC, col, f"={prev_cl}{BS_APIC}+'Income Statement'!{cl}{IS_SBC}+'Cash Flow Statement'!{cl}{CF_EQ_NET}",
                     font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_bs, BS_NQDC, col, f"={prev_cl}{BS_NQDC}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_bs, BS_AOCI, col, f"={prev_cl}{BS_AOCI}", font=F_FORMULA, num_fmt=FMT_USD)
            set_cell(ws_bs, BS_RE, col, f"={prev_cl}{BS_RE}+'Income Statement'!{cl}{IS_NI}",
                     font=F_FORMULA, num_fmt=FMT_USD)

        # Subtotals & Balance Check across ALL columns B..M
        set_cell(ws_bs, BS_TCA, col, f"=SUM({cl}{BS_CASH}:{cl}{BS_OCA})", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, BS_TA, col, f"={cl}{BS_TCA}+SUM({cl}{BS_LT_INV}:{cl}{BS_OA})", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_bs, BS_TCL, col, f"=SUM({cl}{BS_AP}:{cl}{BS_ST_DEBT})", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, BS_TL, col, f"={cl}{BS_TCL}+{cl}{BS_LT_DEBT}+{cl}{BS_OLTL}", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, BS_TEQ, col, f"=SUM({cl}{BS_CS}:{cl}{BS_RE})", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, BS_TL_EQ, col, f"={cl}{BS_TL}+{cl}{BS_TEQ}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_bs, BS_CHK, col, f"={cl}{BS_TA}-{cl}{BS_TL_EQ}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_DEC2, border=B_SUBTOTAL)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    style_banner(
        ws_cf, 13,
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — CONSOLIDATED CASH FLOW STATEMENT",
        "FY2021A–FY2025A (SEC Form 10-K), LTM Q3 2026A (Q3 2026 10-Q), FY2026E–FY2031E [ASSUMPTION] | USD Millions"
    )
    ws_cf.cell(4, 1, "Active Scenario:").font = F_COL_HDR
    set_cell(ws_cf, 4, 2, "=Scenarios!C4", font=F_LINK_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)

    style_sec_hdr(ws_cf, 6, 13, "CONSOLIDATED STATEMENTS OF CASH FLOWS ($M)")
    style_col_hdrs(ws_cf, 7, ["Cash Flow Line Item ($M)"] + PERIODS_FLOW)

    CF_LABELS = {
        CF_NI:       ("Net Income (Loss)", F_LINK_BOLD, None, B_DATA),
        CF_DA:       ("Depreciation & Amortization (PP&E + Intangibles)", F_LINK, None, B_DATA),
        CF_SBC:      ("Stock-Based Compensation Expense", F_LINK, None, B_DATA),
        CF_IPRD_NC:  ("Acquired IPR&D Expense (Reclassified to Investing)", F_FORMULA, None, B_DATA),
        CF_OTHER_NC: ("Other Non-Cash Items (Impairments, Deferred Taxes, Discount Amort.)", F_FORMULA, None, B_DATA),
        CF_DAR:      ("Change in Accounts Receivable, Net", F_FORMULA, None, B_DATA),
        CF_DINV:     ("Change in Inventory", F_FORMULA, None, B_DATA),
        CF_DOCA:     ("Change in Other Current & Non-Current Assets", F_FORMULA, None, B_DATA),
        CF_DAP:      ("Change in Accounts Payable, Accrued & Other Liabilities", F_FORMULA, None, B_DATA),
        CF_NWC_TOT:  ("Total Working Capital Cash Flow Impact", F_FORMULA_BOLD, None, B_SUBTOTAL),
        CF_CFO:      ("Cash Provided by Operating Activities (CFO)", F_FORMULA_BOLD, TOTAL_FILL, B_SUBTOTAL),
        CF_CAPEX:    ("Capital Expenditures (Purchases of PP&E)", F_FORMULA, None, B_DATA),
        CF_INV_NET:  ("Net Sales / (Purchases) of Marketable Securities", F_FORMULA, None, B_DATA),
        CF_MA_ACQ:   ("Acquisitions & Acquired IPR&D, Net of Cash Acquired", F_FORMULA, None, B_DATA),
        CF_OTHER_INV:("Other Investing Activities (Intangibles / Asset Sales)", F_FORMULA, None, B_DATA),
        CF_CFI:      ("Cash Provided by (Used in) Investing Activities (CFI)", F_FORMULA_BOLD, SUBHDR_FILL, B_SUBTOTAL),
        CF_DEBT_ISS: ("Proceeds from Debt Issuance, Net of Issuance Costs", F_FORMULA, None, B_DATA),
        CF_DEBT_REP: ("Repayments of Convertible Notes & Term Loans", F_FORMULA, None, B_DATA),
        CF_EQ_NET:   ("Net Equity Plan Exercises / (Tax Withholding on RSU Vesting)", F_FORMULA, None, B_DATA),
        CF_OTHER_FIN:("Other Financing Activities (Leases / Contingent Consid.)", F_FORMULA, None, B_DATA),
        CF_CFF:      ("Cash Provided by (Used in) Financing Activities (CFF)", F_FORMULA_BOLD, SUBHDR_FILL, B_SUBTOTAL),
        CF_FX:       ("Effect of Exchange Rate Changes on Cash", F_FORMULA, None, B_DATA),
        CF_NET_CHG:  ("Net Increase (Decrease) in Cash & Cash Equivalents", F_FORMULA_BOLD, None, B_SUBTOTAL),
        CF_BEG_CASH: ("Cash & Cash Equivalents — Beginning of Period", F_FORMULA, None, B_DATA),
        CF_END_CASH: ("Cash & Cash Equivalents — End of Period (Ties to Balance Sheet)", F_FORMULA_BOLD, TOTAL_FILL, B_TOTAL),
        CF_FCF:      ("Levered Free Cash Flow (CFO - CapEx)", F_FORMULA_BOLD, TOTAL_FILL, B_SUBTOTAL),
        CF_FCF_M:    ("  Levered FCF Margin (% of Revenue)", F_ITALIC, None, B_DATA),
        CF_FCF_CONV: ("  FCF Conversion (% of GAAP EBITDA)", F_ITALIC, None, B_DATA),
    }
    for r_c, (lbl, fnt, fl, brd) in CF_LABELS.items():
        set_cell(ws_cf, r_c, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)

    # Exact SEC historical CF (FY2021A-FY2025A from 10-Ks, LTM Q3'26A = FY25 + 9M26 - 9M25)
    # Check CFO historicals: 304.536, 175.902, 159.259, 572.841, 827.994, LTM=827.994+576.974-728.350=676.618
    # Check CapEx historicals (negative): -95.578, -120.959, -96.691, -85.424, -103.038, LTM=-(103.038+78.032-62.316)=-118.754
    CF_HIST = {
        CF_IPRD_NC:  [0.0,     0.0,      0.0,      0.0,     220.963, 282.258],
        CF_OTHER_NC: [-2.720,  -167.553, 16.668,   64.381,  290.824, 245.708],  # exact non-cash residual (impairments, Roctavian write-off, deferred taxes, FX) to tie CFO & Cash 0.000
        CF_DAR:      [65.574,  -82.033,  -190.435, -57.909, -228.054, -181.111],
        CF_DINV:     [-35.060, -68.264,  -157.058, -63.530, -116.929, -19.754],
        CF_DOCA:     [23.167,  -12.037,  -81.484,  -77.478, -29.682,  -6.388],
        CF_DAP:      [12.353,  65.951,   92.438,   -17.479, 81.005,   -109.529],
        CF_CAPEX:    [-95.578, -120.959, -96.691,  -85.424, -103.038, -118.754],
        CF_INV_NET:  [-246.094, 8.186,   -3.633,   222.768, -18.074,  742.126],  # LTM: -18.074 + (767.277-25.792) - (294.547-313.262) = 742.126
        CF_MA_ACQ:   [0.0,     0.0,      0.0,      0.0,     -285.193, -5345.511],  # LTM: -285.193 + (-5067.630-277.881) - (-285.193) = -5345.511
        CF_OTHER_INV:[-24.641, 92.744,   -10.920,  -0.853,  -7.937,   -3.559],
        CF_DEBT_ISS: [0.0,     0.0,      0.0,      0.0,     0.0,      3584.395],  # 3650.000 - 65.605
        CF_DEBT_REP: [0.0,     0.0,      0.0,      -494.987, 0.0,     -15.000],
        CF_EQ_NET:   [3.389,   15.050,   -6.966,   -28.283, -41.505,  -32.629],
        CF_OTHER_FIN:[-3.437,  -33.700,  -11.761,  -3.177,  -0.889,   -0.889],
        CF_FX:       [-0.057,  0.032,    1.308,    4.830,   -2.521,   -0.898],
        CF_BEG_CASH: [649.158, 587.276,  724.531,  755.127, 942.842,  1250.108],
    }

    for col in range(2, 14):
        cl = get_column_letter(col)
        is_hist = col <= 7
        j = col - 8
        sc_col = get_column_letter(3 + j) if not is_hist else ""

        # Net Income, D&A, SBC always linked live to Income Statement
        set_cell(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{IS_NI}", font=F_LINK_BOLD, num_fmt=FMT_USD)
        set_cell(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{IS_DA_TOT}", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{IS_SBC}", font=F_LINK, num_fmt=FMT_USD)

        if is_hist:
            idx = col - 2
            src = "FY2021-FY2025 Form 10-K (SEC XBRL)" if col <= 6 else "Q3 2026 Form 10-Q (LTM = FY25 + 9M26 - 9M25)"
            for r_c, hvals in CF_HIST.items():
                if r_c == CF_BEG_CASH and col > 2 and col <= 6:
                    prev_cl = get_column_letter(col - 1)
                    set_cell(ws_cf, CF_BEG_CASH, col, f"={prev_cl}{CF_END_CASH}", font=F_FORMULA, num_fmt=FMT_USD)
                else:
                    set_cell(ws_cf, r_c, col, hvals[idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=f"Source: {src}")
        else:
            prev_cl = "F" if col == 8 else get_column_letter(col - 1)
            # Non-cash adjustments: Acquired IPR&D expensed on IS (paid in Investing!) + Unamortized debt discount amortization!
            set_cell(ws_cf, CF_IPRD_NC, col, f"='Income Statement'!{cl}{IS_IPRD}", font=F_LINK, num_fmt=FMT_USD)
            # Note: Unamortized debt discount change (`BS_D_UNAMORT` becomes less negative each year -> non-cash interest expense!)
            # For FY26E (col H), debt issuance costs were -$65.6M in CFF (new unamortized discount = -61.3M at Q3 -> -58.0M at YE26),
            # so let's keep `CF_OTHER_NC` = exact non-cash change in unamortized debt discount for FY27E+ (and for FY26E: exact change in unamortized discount + issuance costs netted in Debt Issuance!).
            if col == 8:
                # FY26E: Beg unamort = -2.824; new issuance costs paid in CFF = -65.605; End unamort = -58.000 -> non-cash amort = (-2.824 - 65.605) - (-58.000) -> +10.429 non-cash interest amort!
                # Check: Debt Carrying Δ = (End Debt - Beg Debt) = (4162.0 - 597.176) = +3,564.824.
                # Cash Debt Proceeds net of issuance = +3,650.0 - 65.605 = +3,584.395; Cash Debt Repayments = -30.0 (Q3 $15M + Q4 $15M) -> Net Cash Debt = +3,554.395.
                # Difference = +3,564.824 - 3,554.395 = +10.429 == Non-cash debt discount amortization! 100% EXACT!
                set_cell(ws_cf, CF_OTHER_NC, col, f"=('Balance Sheet'!{cl}{BS_D_TOT}-'Balance Sheet'!{prev_cl}{BS_D_TOT})-({cl}{CF_DEBT_ISS}+{cl}{CF_DEBT_REP})",
                         font=F_FORMULA, num_fmt=FMT_USD, comment="Non-cash debt discount & issuance cost amortization (exact BS debt bridge)")
                # Working Capital changes NET of Amicus acquired WC (exact Note 2 PPA: AR +123.912, Inv +469.700, OCA +55.052, AP +203.549)!
                set_cell(ws_cf, CF_DAR, col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{prev_cl}{BS_AR}-123.912)", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_DINV, col, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{prev_cl}{BS_INV}-469.700)", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_DOCA, col, f"=-('Balance Sheet'!{cl}{BS_OCA}-'Balance Sheet'!{prev_cl}{BS_OCA}-55.052)", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_DAP, col, f"=('Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{prev_cl}{BS_AP}-203.549)", font=F_FORMULA, num_fmt=FMT_USD)
                # Investing FY26E
                set_cell(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc_col}{act_rows['capex_pct']}", font=F_FORMULA, num_fmt=FMT_USD)
                # Liquidation of FY25A ST ($248.930M) + LT ($492.242M) marketable securities = +$741.172M exact!
                set_cell(ws_cf, CF_INV_NET, col, f"=('Balance Sheet'!{prev_cl}{BS_ST_INV}+'Balance Sheet'!{prev_cl}{BS_LT_INV})-('Balance Sheet'!{cl}{BS_ST_INV}+'Balance Sheet'!{cl}{BS_LT_INV})",
                         font=F_FORMULA, num_fmt=FMT_USD)
                # M&A + Acquired IPR&D FY26E = Amicus net cash (-5,067.630) - Acquired IPR&D cash (-357.700 Alesta + BMN 450)
                set_cell(ws_cf, CF_MA_ACQ, col, f"=-5067.630-{cl}{CF_IPRD_NC}", font=F_FORMULA, num_fmt=FMT_USD,
                         comment="Amicus acquisition net of cash (-$5,067.6M, Q3'26 10-Q) + Alesta/BMN 450 Acquired IPR&D (-$357.7M)")
                set_cell(ws_cf, CF_OTHER_INV, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
                # Financing FY26E
                set_cell(ws_cf, CF_DEBT_ISS, col, 3584.395, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                         comment="Q3 2026 10-Q CF: $3,650.0M gross borrowings ($850M Notes + $2.8B Term Loans) less $65.6M issuance costs")
                set_cell(ws_cf, CF_DEBT_REP, col, -30.000, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                         comment="Q3 2026 actual $15.0M + Q4 2026E $15.0M mandatory Term Loan A/B amortization")
                set_cell(ws_cf, CF_EQ_NET, col, -42.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                         comment="9M26 actual -$36.7M net RSU tax withholding + Q4'26E -$5.3M [ASSUMPTION]")
                set_cell(ws_cf, CF_OTHER_FIN, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_FX, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_BEG_CASH, col, f"='Balance Sheet'!{prev_cl}{BS_CASH}", font=F_LINK, num_fmt=FMT_USD)
            else:
                # FY2027E-FY2031E (100% clean pure roll-forward formulas!)
                set_cell(ws_cf, CF_OTHER_NC, col, f"='Balance Sheet'!{cl}{BS_D_UNAMORT}-'Balance Sheet'!{prev_cl}{BS_D_UNAMORT}",
                         font=F_FORMULA, num_fmt=FMT_USD)  # positive when unamortized discount shrinks from -58 to -48 = +10!
                set_cell(ws_cf, CF_DAR, col, f"=-('Balance Sheet'!{cl}{BS_AR}-'Balance Sheet'!{prev_cl}{BS_AR})", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_DINV, col, f"=-('Balance Sheet'!{cl}{BS_INV}-'Balance Sheet'!{prev_cl}{BS_INV})", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_DOCA, col, f"=-('Balance Sheet'!{cl}{BS_OCA}-'Balance Sheet'!{prev_cl}{BS_OCA})", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_DAP, col, f"=('Balance Sheet'!{cl}{BS_AP}-'Balance Sheet'!{prev_cl}{BS_AP})", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{cl}{IS_REV}*Scenarios!{sc_col}{act_rows['capex_pct']}", font=F_FORMULA, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_INV_NET, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_MA_ACQ, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_OTHER_INV, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_DEBT_ISS, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
                # Contractual + voluntary principal debt repayments driven live by Balance Sheet Debt Tranches!
                set_cell(ws_cf, CF_DEBT_REP, col, f"=SUM('Balance Sheet'!{cl}{BS_D_CONV27}:{cl}{BS_D_TLB})-SUM('Balance Sheet'!{prev_cl}{BS_D_CONV27}:{prev_cl}{BS_D_TLB})",
                         font=F_LINK, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_EQ_NET, col, -45.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                         comment="[ASSUMPTION] Annual net cash taxes paid on RSU vesting (net share settlement)")
                set_cell(ws_cf, CF_OTHER_FIN, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_FX, col, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
                set_cell(ws_cf, CF_BEG_CASH, col, f"={prev_cl}{CF_END_CASH}", font=F_FORMULA, num_fmt=FMT_USD)

        # Subtotals across all cols B..M
        set_cell(ws_cf, CF_NWC_TOT, col, f"=SUM({cl}{CF_DAR}:{cl}{CF_DAP})", font=F_FORMULA_BOLD, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_OTHER_NC})+{cl}{CF_NWC_TOT}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_CAPEX}:{cl}{CF_OTHER_INV})", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_DEBT_ISS}:{cl}{CF_OTHER_FIN})", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_cf, CF_NET_CHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", font=F_FORMULA_BOLD, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_cf, CF_END_CASH, col, f"={cl}{CF_BEG_CASH}+{cl}{CF_NET_CHG}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_cf, CF_FCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_cf, CF_FCF_M, col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{IS_REV}", font=F_ITALIC, num_fmt=FMT_PCT)
        set_cell(ws_cf, CF_FCF_CONV, col, f"=IF('Income Statement'!{cl}{IS_EBITDA}<=0,\"NM\",{cl}{CF_FCF}/'Income Statement'!{cl}{IS_EBITDA})", font=F_ITALIC, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (Gross Capitalization E + D + P per dcf-model spec)
    # =========================================================================
    style_banner(
        ws_wacc, 5,
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (E + D + P) | Market Anchor: 2026-11-30 | All USD Millions"
    )

    style_sec_hdr(ws_wacc, 5, 5, "1. COST OF EQUITY (CAPM)")
    style_col_hdrs(ws_wacc, 6, ["Component", "Symbol", "Value", "Units", "Source / Rationale"])

    set_cell(ws_wacc, 7, 1, "Risk-Free Rate (10-Year U.S. Treasury Yield)", align=AL_LEFT)
    set_cell(ws_wacc, 7, 2, "Rf", align=AL_CENTER)
    set_cell(ws_wacc, 7, 3, 0.04923, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2,
             comment="Source: Yahoo Finance ^TNX 10-Year U.S. Treasury Yield close as of 2026-11-30 (4.923%)")
    set_cell(ws_wacc, 7, 4, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws_wacc, 7, 5, "Live 10-Year U.S. Treasury Yield (^TNX) as of 2026-11-30", font=F_ITALIC, align=AL_LEFT)
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "C7")

    set_cell(ws_wacc, 8, 1, "Equity Beta (Fundamental Re-Levered Rare-Disease Biopharma)", align=AL_LEFT)
    set_cell(ws_wacc, 8, 2, "β", align=AL_CENTER)
    set_cell(ws_wacc, 8, 3, 0.95, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2,
             comment="[ASSUMPTION] Re-levered biopharma beta (0.95) reflecting post-Amicus 24% gross debt/cap & VOXZOGO oral competition; raw 5Y monthly beta 0.23 / Blume 0.45")
    set_cell(ws_wacc, 8, 4, "x", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws_wacc, 8, 5, "Re-levered biopharma beta (raw 5Y 0.23 / Blume 0.45 too low post-Amicus leverage)", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws_wacc, 9, 1, "Equity Risk Premium (Implied U.S. ERP)", align=AL_LEFT)
    set_cell(ws_wacc, 9, 2, "ERP", align=AL_CENTER)
    set_cell(ws_wacc, 9, 3, 0.0525, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2,
             comment="[ASSUMPTION] Institutional U.S. Equity Risk Premium (5.25%)")
    set_cell(ws_wacc, 9, 4, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws_wacc, 9, 5, "Standard institutional U.S. Equity Risk Premium", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws_wacc, 10, 1, "Cost of Equity (Ke = Rf + β × ERP)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 2, "Ke", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 3, "=C7+C8*C9", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 4, "%", font=F_ITALIC, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 10, 5, "CAPM Cost of Equity", font=F_ITALIC, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    style_sec_hdr(ws_wacc, 12, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_cell(ws_wacc, 13, 1, "Pre-Tax Marginal Cost of Debt (YTM on 5.5% 2034 Notes & TLB)", align=AL_LEFT)
    set_cell(ws_wacc, 13, 2, "Kd", align=AL_CENTER)
    set_cell(ws_wacc, 13, 3, 0.0630, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2,
             comment="Source: Q3 2026 10-Q Note 7 — 5.5% 2034 Notes at 93.3% (~6.65% YTM) blended with SOFR+margin TLA/TLB (~6.1%)")
    set_cell(ws_wacc, 13, 4, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws_wacc, 13, 5, "Marginal debt yield blending 5.5% 2034 Notes (~6.65% YTM) & Senior Secured Term Loans", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws_wacc, 14, 1, "Long-Term Marginal Tax Rate", align=AL_LEFT)
    set_cell(ws_wacc, 14, 2, "t", align=AL_CENTER)
    set_cell(ws_wacc, 14, 3, 0.2200, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2,
             comment="Source: FY2025 10-K Note 16 (21% US statutory + state, offset by Ireland IP & Orphan Drug credits) [ASSUMPTION]")
    set_cell(ws_wacc, 14, 4, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws_wacc, 14, 5, "Normalized U.S./Ireland blended corporate tax rate", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws_wacc, 15, 1, "After-Tax Cost of Debt (Kd × (1 - t))", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 2, "Kd(1-t)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 3, "=C13*(1-C14)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 4, "%", font=F_ITALIC, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 15, 5, "Tax-effected marginal cost of debt", font=F_ITALIC, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    set_cell(ws_wacc, 16, 1, "Cost of Preferred Stock (None Issued)", align=AL_LEFT)
    set_cell(ws_wacc, 16, 2, "Kp", align=AL_CENTER)
    set_cell(ws_wacc, 16, 3, 0.0000, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment="Q3 2026 10-Q Balance Sheet: $0 Preferred Stock")
    set_cell(ws_wacc, 16, 4, "%", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws_wacc, 16, 5, "No preferred stock outstanding", font=F_ITALIC, align=AL_LEFT)

    style_sec_hdr(ws_wacc, 18, 5, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P; NEVER NET DEBT)")
    set_cell(ws_wacc, 19, 1, "Market Capitalization (E) — Linked from DCF", align=AL_LEFT)
    set_cell(ws_wacc, 19, 2, "E", align=AL_CENTER)
    set_cell(ws_wacc, 19, 3, "=DCF!C14", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 19, 4, "$M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws_wacc, 19, 5, "Fully Diluted TSM Shares × 2026-11-30 Spot Price ($65.05)", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws_wacc, 20, 1, "Total Gross Debt (D) — Linked from DCF / Balance Sheet", align=AL_LEFT)
    set_cell(ws_wacc, 20, 2, "D", align=AL_CENTER)
    set_cell(ws_wacc, 20, 3, "=DCF!C15", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 20, 4, "$M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws_wacc, 20, 5, "Q3 2026A Total Gross Debt Carrying Value ($4,235.0M Principal)", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws_wacc, 21, 1, "Preferred Stock (P) — Linked from DCF", align=AL_LEFT)
    set_cell(ws_wacc, 21, 2, "P", align=AL_CENTER)
    set_cell(ws_wacc, 21, 3, "=DCF!C16", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 21, 4, "$M", font=F_ITALIC, align=AL_CENTER)
    set_cell(ws_wacc, 21, 5, "Zero preferred stock outstanding", font=F_ITALIC, align=AL_LEFT)

    set_cell(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 2, "Cap", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_wacc, 22, 4, "$M", font=F_ITALIC, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)

    set_cell(ws_wacc, 23, 1, "Equity Weight (E / (E + D + P))", align=AL_LEFT)
    set_cell(ws_wacc, 23, 2, "We", align=AL_CENTER)
    set_cell(ws_wacc, 23, 3, "=C19/C22", font=F_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 23, 4, "%", font=F_ITALIC, align=AL_CENTER)

    set_cell(ws_wacc, 24, 1, "Debt Weight (D / (E + D + P))", align=AL_LEFT)
    set_cell(ws_wacc, 24, 2, "Wd", align=AL_CENTER)
    set_cell(ws_wacc, 24, 3, "=C20/C22", font=F_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 24, 4, "%", font=F_ITALIC, align=AL_CENTER)

    set_cell(ws_wacc, 25, 1, "Preferred Weight (P / (E + D + P))", align=AL_LEFT)
    set_cell(ws_wacc, 25, 2, "Wp", align=AL_CENTER)
    set_cell(ws_wacc, 25, 3, "=C21/C22", font=F_FORMULA, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 25, 4, "%", font=F_ITALIC, align=AL_CENTER)

    set_cell(ws_wacc, 26, 1, "Weight Sum Check (Must Equal 100.00%)", font=F_FORMULA_BOLD, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_wacc, 26, 2, "Sum", font=F_FORMULA_BOLD, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 26, 3, "=SUM(C23:C25)", font=F_FORMULA_BOLD, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    set_cell(ws_wacc, 26, 4, "%", font=F_ITALIC, align=AL_CENTER, border=B_SUBTOTAL)

    style_sec_hdr(ws_wacc, 28, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC OUTPUT)")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C23*C10+C24*C15+C25*C16", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PCT2, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=F_ITALIC, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single source of WACC linked to DCF!C21 (Defined Name: DCF_WACC)", font=F_ITALIC, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "C30")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Statements, Scenarios!Case & WACC!C30)
    # =========================================================================
    style_banner(
        ws_dcf, 8,
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "5-Year Explicit Horizon (FY2027E–FY2031E) | Mid-Year Explicit UFCF & Perpetuity TV | EOY Exit Multiple Cross-Check | USD Millions"
    )
    ws_dcf.cell(4, 1, "Active Scenario (Linked to Scenarios!Case):").font = F_COL_HDR
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_INT, align=AL_CENTER, border=B_BOX)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", font=F_LINK_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_BOX)
    set_cell(ws_dcf, 4, 4, "Valuation As-Of Date:", font=F_COL_HDR, align=AL_RIGHT)
    set_cell(ws_dcf, 4, 5, "2026-11-30", font=F_INPUT_BOLD, fill=INPUT_FILL, align=AL_CENTER, border=B_BOX,
             comment="Market anchor date matching NASDAQ close of $65.05 on 2026-11-30")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "E4")

    # Section 1: Market Data, TSM Diluted Shares & Enterprise Value Bridge (Rows 6-22)
    style_sec_hdr(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE VALUE BRIDGE")
    style_col_hdrs(ws_dcf, 7, ["Input / Bridge Metric", "Units", "Value", "Source / Citation", "", "", "", ""])
    ws_dcf.merge_cells("D7:H7")

    DCF_BRIDGE_ROWS = [
        (8,  "Current Share Price (Market Anchor Close)", "$/sh", 65.05, FMT_PRICE, F_INPUT_BOLD, INPUT_FILL,
             "NASDAQ close as of 2026-11-30 ($65.05; prior Friday 2026-11-27 close $67.95; 52W range $49.26-$70.98)"),
        (9,  "Basic Common Shares Outstanding (Q3 2026A)", "M", 193.677, FMT_SHARES, F_INPUT, INPUT_FILL,
             "Q3 2026 Form 10-Q Balance Sheet (193,676,831 shares as of September 30, 2026)"),
        (10, "Unvested RSUs / PRSUs / TSR-RSUs ($0 Strike — 100% Dilutive)", "M", 6.208, FMT_SHARES, F_INPUT, INPUT_FILL,
             "FY2025 10-K Note 15: 5.226M time RSUs + 0.468M PRSUs + 0.514M TSR-RSUs ($0 strike, 100% dilutive per TSM)"),
        (11, "Stock Options Outstanding", "M", 5.643, FMT_SHARES, F_INPUT, INPUT_FILL,
             "FY2025 10-K Note 15: 5,643,450 options outstanding (WAEP $81.77 -> out-of-the-money at $65.05)"),
        (12, "Weighted-Average Option Exercise Price", "$/sh", 81.77, FMT_PRICE, F_INPUT, INPUT_FILL,
             "FY2025 10-K Note 15 WAEP ($81.77 > $65.05 spot -> 0.000M ITM option dilution)"),
        (13, "Fully Diluted Shares Outstanding (TSM)", "M", "=C9+C10+IF(C8>C12,C11-(C11*C12/C8),0)", FMT_SHARES, F_FORMULA_BOLD, SUBHDR_FILL,
             "Basic + Unvested RSUs + ITM Options (TSM); $600M 2027 Converts ($137.46 conv. price) deep OTM -> 100% Debt"),
        (14, "Market Capitalization (Fully Diluted)", "$M", "=C8*C13", FMT_USD, F_FORMULA_BOLD, SUBHDR_FILL,
             "Current Share Price × Fully Diluted TSM Shares ($13.0B)"),
        (15, "Total Gross Debt (Q3 2026A Carrying Value)", "$M", "='Balance Sheet'!G25+'Balance Sheet'!G28", FMT_USD, F_LINK, None,
             "Balance Sheet!G25+G28: $658.7M Current + $3,515.0M LT Debt = $4,173.7M ($4,235.0M principal; ASC 842 leases excluded)"),
        (16, "Preferred Stock", "$M", 0.0, FMT_USD, F_INPUT, INPUT_FILL, "Q3 2026 Form 10-Q Balance Sheet ($0 issued)"),
        (17, "Non-Controlling Interest (NCI)", "$M", 0.0, FMT_USD, F_INPUT, INPUT_FILL, "Q3 2026 Form 10-Q Balance Sheet ($0 NCI)"),
        (18, "Cash & Marketable Securities (Q3 2026A)", "$M", "='Balance Sheet'!G8+'Balance Sheet'!G9+'Balance Sheet'!G15", FMT_USD, F_LINK, None,
             "Balance Sheet!G8+G9+G15: $736.0M Cash & Equivalents ($0 ST/LT marketable securities post-Amicus)"),
        (19, "Non-Operating Equity Investments", "$M", 0.0, FMT_USD, F_INPUT, INPUT_FILL, "No material unconsolidated marketable equity investments"),
        (20, "Current Enterprise Value (Market EV)", "$M", "=C14+C15+C16+C17-C18-C19", FMT_USD, F_FORMULA_BOLD, TOTAL_FILL,
             "Market Cap + Gross Debt + Preferred + NCI - Cash & Marketable Securities - Equity Investments"),
        (21, "Discount Rate (WACC)", "%", "=WACC!C30", FMT_PCT2, F_LINK_BOLD, TOTAL_FILL,
             "Linked live from WACC!C30 (single source of WACC)"),
        (22, "Marginal Tax Rate (for NOPAT)", "%", "=WACC!C14", FMT_PCT2, F_LINK, None,
             "Linked live from WACC!C14 (22.0% blended U.S./Ireland long-term rate)"),
    ]
    for r_d, lbl, unit, val, fmt, fnt, fl, note in DCF_BRIDGE_ROWS:
        set_cell(ws_dcf, r_d, 1, lbl, font=F_FORMULA_BOLD if r_d in (13, 14, 20, 21) else F_FORMULA, fill=fl, align=AL_LEFT,
                 border=B_SUBTOTAL if r_d in (13, 14, 20) else B_DATA)
        set_cell(ws_dcf, r_d, 2, unit, font=F_ITALIC, fill=fl, align=AL_CENTER)
        c_v = set_cell(ws_dcf, r_d, 3, val, font=fnt, fill=fl, num_fmt=fmt,
                       border=B_SUBTOTAL if r_d in (13, 14, 20) else B_DATA,
                       comment=note if not str(val).startswith("=") else None)
        ws_dcf.merge_cells(start_row=r_d, start_column=4, end_row=r_d, end_column=8)
        set_cell(ws_dcf, r_d, 4, note, font=F_ITALIC, fill=fl, align=AL_LEFT)

    # Schema-locked Val_* Defined Names for verify_coverage.py
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C8")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C13")
    add_defined_name(wb, "Val_MarketCap", "DCF", "C14")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C15")
    add_defined_name(wb, "Val_Preferred", "DCF", "C16")
    add_defined_name(wb, "Val_NCI", "DCF", "C17")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C18")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C20")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (FY2027E–FY2031E; FY2026E shown in Col B as Reference Base!)
    # Explicit UFCF columns: C=FY2027E (IS col I), D=FY2028E (IS col J), E=FY2029E (IS col K), F=FY2030E (IS col L), G=FY2031E (IS col M)
    style_sec_hdr(ws_dcf, 24, 8, "2. 5-YEAR UNLEVERED FREE CASH FLOW PROJECTIONS (FY2027E–FY2031E; SBC STRICTLY EXPENSED)")
    style_col_hdrs(ws_dcf, 25, ["UFCF Build ($M)", "FY2026E (Ref)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])

    DCF_REV = 26
    DCF_GP = 27
    DCF_RND = 28
    DCF_SGA = 29
    DCF_AMORT = 30
    DCF_EBIT = 31
    DCF_TAX = 32
    DCF_NOPAT = 33
    DCF_DA = 34
    DCF_EBITDA = 35
    DCF_CAPEX = 36
    DCF_DNWC = 37
    DCF_UFCF = 38
    DCF_PER = 39
    DCF_DF = 40
    DCF_PV = 41

    UFCF_LABELS = [
        (DCF_REV,    "Revenue", F_LINK_BOLD, None, FMT_USD, B_DATA),
        (DCF_GP,     "Gross Profit", F_LINK, None, FMT_USD, B_DATA),
        (DCF_RND,    "Less: Research & Development (incl. Embedded SBC)", F_LINK, None, FMT_USD, B_DATA),
        (DCF_SGA,    "Less: SG&A (incl. Embedded SBC)", F_LINK, None, FMT_USD, B_DATA),
        (DCF_AMORT,  "Less: Intangible Asset Amortization (Amicus PPA)", F_LINK, None, FMT_USD, B_DATA),
        (DCF_EBIT,   "Operating Income (GAAP EBIT — SBC Expensed)", F_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, B_SUBTOTAL),
        (DCF_TAX,    "Less: Cash Taxes on EBIT (EBIT × Marginal Tax Rate)", F_FORMULA, None, FMT_USD, B_DATA),
        (DCF_NOPAT,  "NOPAT (Net Operating Profit After Tax)", F_FORMULA_BOLD, None, FMT_USD, B_SUBTOTAL),
        (DCF_DA,     "Plus: Total Depreciation & Amortization (PP&E + Intangibles)", F_LINK, None, FMT_USD, B_DATA),
        (DCF_EBITDA, "Memo: GAAP EBITDA (EBIT + D&A; SBC Expensed)", F_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, B_SUBTOTAL),
        (DCF_CAPEX,  "Less: Capital Expenditures (CapEx)", F_LINK, None, FMT_USD, B_DATA),
        (DCF_DNWC,   "Less: Increase / (Decrease) in Net Working Capital (ΔNWC)", F_LINK, None, FMT_USD, B_DATA),
        (DCF_UFCF,   "Unlevered Free Cash Flow (UFCF — SBC Expensed)", F_FORMULA_BOLD, TOTAL_FILL, FMT_USD, B_TOTAL),
        (DCF_PER,    "Discount Period (Mid-Year Convention: t - 0.5)", F_INPUT, INPUT_FILL, FMT_DEC2, B_DATA),
        (DCF_DF,     "Mid-Year Discount Factor (1 / (1 + WACC)^(t - 0.5))", F_FORMULA, None, FMT_DEC4, B_DATA),
        (DCF_PV,     "Present Value of Unlevered Free Cash Flow", F_FORMULA_BOLD, SUBHDR_FILL, FMT_USD, B_SUBTOTAL),
    ]
    for r_u, lbl, fnt, fl, _, brd in UFCF_LABELS:
        set_cell(ws_dcf, r_u, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)

    # Col B = FY2026E reference (IS col H)
    set_cell(ws_dcf, DCF_REV, 2, f"='Income Statement'!H{IS_REV}", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_dcf, DCF_GP, 2, f"='Income Statement'!H{IS_GP}", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_dcf, DCF_EBIT, 2, f"='Income Statement'!H{IS_EBIT}", font=F_LINK, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_dcf, DCF_EBITDA, 2, f"='Income Statement'!H{IS_EBITDA}", font=F_LINK, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Cols C..G = FY2027E..FY2031E (IS/CF cols I..M)
    for k in range(5):
        col = 3 + k
        cl = get_column_letter(col)
        src_cl = get_column_letter(9 + k)  # I, J, K, L, M
        set_cell(ws_dcf, DCF_REV, col, f"='Income Statement'!{src_cl}{IS_REV}", font=F_LINK_BOLD, num_fmt=FMT_USD)
        set_cell(ws_dcf, DCF_GP, col, f"='Income Statement'!{src_cl}{IS_GP}", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, DCF_RND, col, f"='Income Statement'!{src_cl}{IS_RND}", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, DCF_SGA, col, f"='Income Statement'!{src_cl}{IS_SGA}", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, DCF_AMORT, col, f"='Income Statement'!{src_cl}{IS_AMORT}", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, DCF_EBIT, col, f"={cl}{DCF_GP}-{cl}{DCF_RND}-{cl}{DCF_SGA}-{cl}{DCF_AMORT}", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_dcf, DCF_TAX, col, f"=MAX(0,{cl}{DCF_EBIT}*$C$22)", font=F_FORMULA, num_fmt=FMT_USD)
        set_cell(ws_dcf, DCF_NOPAT, col, f"={cl}{DCF_EBIT}-{cl}{DCF_TAX}", font=F_FORMULA_BOLD, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_dcf, DCF_DA, col, f"='Income Statement'!{src_cl}{IS_DA_TOT}", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, DCF_EBITDA, col, f"={cl}{DCF_EBIT}+{cl}{DCF_DA}", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_dcf, DCF_CAPEX, col, f"=-'Cash Flow Statement'!{src_cl}{CF_CAPEX}", font=F_LINK, num_fmt=FMT_USD)  # positive outflow
        set_cell(ws_dcf, DCF_DNWC, col, f"=-'Cash Flow Statement'!{src_cl}{CF_NWC_TOT}", font=F_LINK, num_fmt=FMT_USD)  # positive = cash outflow
        set_cell(ws_dcf, DCF_UFCF, col, f"={cl}{DCF_NOPAT}+{cl}{DCF_DA}-{cl}{DCF_CAPEX}-{cl}{DCF_DNWC}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_dcf, DCF_PER, col, 0.5 + k, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_DEC2, comment="Mid-year discounting convention (t - 0.5)")
        set_cell(ws_dcf, DCF_DF, col, f"=1/((1+$C$21)^{cl}{DCF_PER})", font=F_FORMULA, num_fmt=FMT_DEC4)
        set_cell(ws_dcf, DCF_PV, col, f"={cl}{DCF_UFCF}*{cl}{DCF_DF}", font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Col H: 5Y CAGRs & PV Sum
    set_cell(ws_dcf, DCF_REV, 8, f"=(G{DCF_REV}/B{DCF_REV})^(1/5)-1", font=F_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_EBIT, 8, f"=(G{DCF_EBIT}/C{DCF_EBIT})^(1/4)-1", font=F_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_EBITDA, 8, f"=(G{DCF_EBITDA}/C{DCF_EBITDA})^(1/4)-1", font=F_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_UFCF, 8, f"=(G{DCF_UFCF}/C{DCF_UFCF})^(1/4)-1", font=F_ITALIC, num_fmt=FMT_PCT)
    set_cell(ws_dcf, DCF_PV, 8, f"=SUM(C{DCF_PV}:G{DCF_PV})", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Section 3: Terminal Value (Perpetuity Growth Method) & Equity Value Bridge (Rows 43-59)
    style_sec_hdr(ws_dcf, 43, 8, "3. TERMINAL VALUE (PERPETUITY GROWTH METHOD) & IMPLIED SHARE PRICE")
    DCF_TV_UFCF = 44
    DCF_TG = 45
    DCF_TV_UNDISC = 46
    DCF_TV_DF = 47
    DCF_SUM_PV_UFCF = 48
    DCF_PV_TV = 49
    DCF_IMP_EV = 50
    DCF_BR_DEBT = 51
    DCF_BR_PREF = 52
    DCF_BR_NCI = 53
    DCF_BR_CASH = 54
    DCF_BR_EQINV = 55
    DCF_IMP_EQ = 56
    DCF_BR_SH = 57
    DCF_IMP_PX = 58
    DCF_UPSIDE = 59

    TV_ROWS = [
        (DCF_TV_UFCF,     "Terminal Year UFCF (FY2031E)", "$M", f"=G{DCF_UFCF}", FMT_USD, F_FORMULA, None),
        (DCF_TG,          "Terminal Growth Rate (g) [Active Scenario]", "%", f"=Scenarios!C{act_rows['term_g']}", FMT_PCT2, F_LINK_BOLD, INPUT_FILL),
        (DCF_TV_UNDISC,   "Undiscounted Perpetuity Terminal Value (UFCF_N × (1+g) / (WACC-g))", "$M", f"=C{DCF_TV_UFCF}*(1+C{DCF_TG})/($C$21-C{DCF_TG})", FMT_USD, F_FORMULA, None),
        (DCF_TV_DF,       "Terminal Discount Factor (Mid-Year Perpetuity: 1 / (1+WACC)^4.5)", "x", f"=1/((1+$C$21)^$G${DCF_PER})", FMT_DEC4, F_FORMULA, None),
        (DCF_SUM_PV_UFCF, "Sum of PV of Explicit UFCFs (FY2027E–FY2031E)", "$M", f"=H{DCF_PV}", FMT_USD, F_FORMULA_BOLD, None),
        (DCF_PV_TV,       "Present Value of Terminal Value (Perpetuity Growth)", "$M", f"=C{DCF_TV_UNDISC}*C{DCF_TV_DF}", FMT_USD, F_FORMULA_BOLD, SUBHDR_FILL),
        (DCF_IMP_EV,      "Implied Enterprise Value (Perpetuity Growth DCF)", "$M", f"=C{DCF_SUM_PV_UFCF}+C{DCF_PV_TV}", FMT_USD, F_FORMULA_BOLD, TOTAL_FILL),
        (DCF_BR_DEBT,     "Less: Total Gross Debt (Q3 2026A)", "$M", "=C15", FMT_USD, F_FORMULA, None),
        (DCF_BR_PREF,     "Less: Preferred Stock", "$M", "=C16", FMT_USD, F_FORMULA, None),
        (DCF_BR_NCI,      "Less: Non-Controlling Interest (NCI)", "$M", "=C17", FMT_USD, F_FORMULA, None),
        (DCF_BR_CASH,     "Plus: Cash & Marketable Securities (Q3 2026A)", "$M", "=C18", FMT_USD, F_FORMULA, None),
        (DCF_BR_EQINV,    "Plus: Non-Operating Equity Investments", "$M", "=C19", FMT_USD, F_FORMULA, None),
        (DCF_IMP_EQ,      "Implied Equity Value (Perpetuity Growth DCF)", "$M", f"=C{DCF_IMP_EV}-C{DCF_BR_DEBT}-C{DCF_BR_PREF}-C{DCF_BR_NCI}+C{DCF_BR_CASH}+C{DCF_BR_EQINV}", FMT_USD, F_FORMULA_BOLD, SUBHDR_FILL),
        (DCF_BR_SH,       "Fully Diluted Shares Outstanding (TSM)", "M", "=C13", FMT_SHARES, F_FORMULA, None),
        (DCF_IMP_PX,      "Implied Share Price — DCF Perpetuity Growth", "$/sh", f"=C{DCF_IMP_EQ}/C{DCF_BR_SH}", FMT_PRICE, F_FORMULA_BOLD, TOTAL_FILL),
        (DCF_UPSIDE,      "Implied Upside / (Downside) vs. Current Price", "%", f"=C{DCF_IMP_PX}/C8-1", FMT_PCT, F_FORMULA_BOLD, SUBHDR_FILL),
    ]
    for r_t, lbl, unit, f_str, fmt, fnt, fl in TV_ROWS:
        brd = B_TOTAL if r_t == DCF_IMP_PX else (B_SUBTOTAL if r_t in (DCF_IMP_EV, DCF_IMP_EQ) else B_DATA)
        set_cell(ws_dcf, r_t, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=brd)
        set_cell(ws_dcf, r_t, 2, unit, font=F_ITALIC, fill=fl, align=AL_CENTER, border=brd)
        set_cell(ws_dcf, r_t, 3, f_str, font=fnt, fill=fl, num_fmt=fmt, border=brd)

    add_defined_name(wb, "TerminalGrowth", "DCF", f"C{DCF_TG}")
    add_defined_name(wb, "PV_TerminalValue", "DCF", f"C{DCF_PV_TV}")
    add_defined_name(wb, "EnterpriseValue", "DCF", f"C{DCF_IMP_EV}")

    # Section 4: Valuation Diagnostics & Exit Multiple Cross-Check (EOY t = 5.0 strictly!)
    style_sec_hdr(ws_dcf, 61, 8, "4. VALUATION DIAGNOSTICS & EXIT MULTIPLE CROSS-CHECK (STRICT END-OF-YEAR DISCOUNTING t = 5.0)")
    DCF_TV_PCT = 62
    DCF_IMP_Y1_EVEB = 63
    DCF_IMP_EX_EVEB = 64
    DCF_EXIT_MULT = 65
    DCF_EX_TV_UND = 66
    DCF_EX_PV_TV = 67
    DCF_EX_EV = 68
    DCF_EX_PX = 69
    DCF_EX_UP = 70

    DIAG_ROWS = [
        (DCF_TV_PCT,      "Terminal Value % of Enterprise Value (Diagnostic Disclosure)", "%", f"=C{DCF_PV_TV}/C{DCF_IMP_EV}", FMT_PCT, F_FORMULA_BOLD,
             "Disclosed per dcf-model: >70% reflects multi-year post-Amicus margin/FCF ramp + durable rare-disease cash flows"),
        (DCF_IMP_Y1_EVEB, "Implied EV / FY2027E GAAP EBITDA (Perpetuity DCF)", "x", f"=C{DCF_IMP_EV}/C{DCF_EBITDA}", FMT_MULT, F_FORMULA,
             "Cross-checked vs. rare-disease peer median EV/EBITDA"),
        (DCF_IMP_EX_EVEB, "Implied Exit EV / FY2031E GAAP EBITDA (Compounded to EOY t=5.0)", "x", f"=(C{DCF_TV_UNDISC}*(1+$C$21)^0.5)/G{DCF_EBITDA}", FMT_MULT, F_FORMULA,
             "Converts mid-year Perpetuity TV (t=4.5) forward 0.5yr to EOY t=5.0 for apples-to-apples exit multiple"),
        (DCF_EXIT_MULT,   "Active Exit EV / EBITDA Multiple [Active Scenario]", "x", f"=Scenarios!C{act_rows['exit_mult']}", FMT_MULT, F_LINK_BOLD,
             "Linked live from Scenarios active case (Bear 10.5x / Base 12.5x / Bull 14.5x)"),
        (DCF_EX_TV_UND,   "Undiscounted Exit Multiple Terminal Value (FY2031E EBITDA × Multiple)", "$M", f"=G{DCF_EBITDA}*C{DCF_EXIT_MULT}", FMT_USD, F_FORMULA,
             "Terminal EBITDA × Exit Multiple"),
        (DCF_EX_PV_TV,    "PV of Exit Multiple TV (Strict End-of-Year Discounting: 1/(1+WACC)^5.0)", "$M", f"=C{DCF_EX_TV_UND}/((1+$C$21)^($G${DCF_PER}+0.5))", FMT_USD, F_FORMULA_BOLD,
             "Strictly discounted at end of Year 5 (N = 5.0, NEVER 4.5)"),
        (DCF_EX_EV,       "Implied Enterprise Value — Exit Multiple Method", "$M", f"=C{DCF_SUM_PV_UFCF}+C{DCF_EX_PV_TV}", FMT_USD, F_FORMULA_BOLD,
             "Sum of PV explicit UFCFs + PV of Exit Multiple TV"),
        (DCF_EX_PX,       "Implied Share Price — DCF Exit Multiple Cross-Check", "$/sh", f"=(C{DCF_EX_EV}-C{DCF_BR_DEBT}-C{DCF_BR_PREF}-C{DCF_BR_NCI}+C{DCF_BR_CASH}+C{DCF_BR_EQINV})/C{DCF_BR_SH}", FMT_PRICE, F_FORMULA_BOLD,
             "Cross-check intrinsic share price using Exit Multiple TV"),
        (DCF_EX_UP,       "Implied Upside / (Downside) — Exit Multiple Method", "%", f"=C{DCF_EX_PX}/C8-1", FMT_PCT, F_FORMULA,
             "Upside vs. $65.05 spot price"),
    ]
    for r_d, lbl, unit, f_str, fmt, fnt, note in DIAG_ROWS:
        fl = TOTAL_FILL if r_d == DCF_EX_PX else (SUBHDR_FILL if r_d == DCF_TV_PCT else None)
        set_cell(ws_dcf, r_d, 1, lbl, font=fnt, fill=fl, align=AL_LEFT)
        set_cell(ws_dcf, r_d, 2, unit, font=F_ITALIC, fill=fl, align=AL_CENTER)
        set_cell(ws_dcf, r_d, 3, f_str, font=fnt, fill=fl, num_fmt=fmt)
        ws_dcf.merge_cells(start_row=r_d, start_column=4, end_row=r_d, end_column=8)
        set_cell(ws_dcf, r_d, 4, note, font=F_ITALIC, fill=fl, align=AL_LEFT)

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth (g) (Rows 72-79)
    # ZERO What-If Data Tables! Pure live horizon-independent SUMPRODUCT formulas!
    style_sec_hdr(ws_dcf, 72, 8, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC × TERMINAL GROWTH RATE (g)")
    S1_HDR = 73
    set_cell(ws_dcf, S1_HDR, 2, "WACC \\ Term. g", font=F_COL_HDR, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, go in enumerate(g_offsets):
        col = 3 + j
        f_g = f"=$C${DCF_TG}" if go == 0 else f"=$C${DCF_TG}{go:+.3f}"
        set_cell(ws_dcf, S1_HDR, col, f_g, font=F_COL_HDR, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)

    for i, wo in enumerate(w_offsets):
        rr = S1_HDR + 1 + i
        f_w = "=$C$21" if wo == 0 else f"=$C$21{wo:+.3f}"
        set_cell(ws_dcf, rr, 2, f_w, font=F_COL_HDR, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, align=AL_CENTER, border=B_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            # Full DCF recalculation in every cell using SUMPRODUCT!
            f_cell = (
                f"=IF($B{rr}<={cl}${S1_HDR},\"NM\","
                f"(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF},1/((1+$B{rr})^$C${DCF_PER}:$G${DCF_PER}))"
                f"+($G${DCF_UFCF}*(1+{cl}${S1_HDR})/($B{rr}-{cl}${S1_HDR}))/((1+$B{rr})^$G${DCF_PER})"
                f"-$C${DCF_BR_DEBT}-$C${DCF_BR_PREF}-$C${DCF_BR_NCI}+$C${DCF_BR_CASH}+$C${DCF_BR_EQINV})/$C${DCF_BR_SH})"
            )
            set_cell(ws_dcf, rr, col, f_cell,
                     font=F_FORMULA_BOLD if is_center else F_FORMULA,
                     fill=TOTAL_FILL if is_center else WHITE_FILL,
                     num_fmt=FMT_PRICE, align=AL_RIGHT, border=B_BOX)
    set_cell(ws_dcf, S1_HDR + 6, 2, "Center Cell Verification (E76 - C58 = 0.00):", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_dcf, S1_HDR + 6, 5, f"=E{S1_HDR+3}-C{DCF_IMP_PX}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_DEC4)

    # Section 6: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit EV/EBITDA Multiple (Rows 81-88)
    style_sec_hdr(ws_dcf, 81, 8, "6. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC × EXIT EV/EBITDA MULTIPLE (EOY t = 5.0)")
    S2_HDR = 82
    set_cell(ws_dcf, S2_HDR, 2, "WACC \\ Exit Mult.", font=F_COL_HDR, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        f_m = f"=$C${DCF_EXIT_MULT}" if mo == 0 else f"=$C${DCF_EXIT_MULT}{mo:+.1f}"
        set_cell(ws_dcf, S2_HDR, col, f_m, font=F_COL_HDR, fill=SUBHDR_FILL, num_fmt=FMT_MULT, align=AL_CENTER, border=B_HDR)

    for i, wo in enumerate(w_offsets):
        rr = S2_HDR + 1 + i
        f_w = "=$C$21" if wo == 0 else f"=$C$21{wo:+.3f}"
        set_cell(ws_dcf, rr, 2, f_w, font=F_COL_HDR, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, align=AL_CENTER, border=B_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            is_center = (i == 2 and j == 2)
            f_cell = (
                f"=(SUMPRODUCT($C${DCF_UFCF}:$G${DCF_UFCF},1/((1+$B{rr})^$C${DCF_PER}:$G${DCF_PER}))"
                f"+($G${DCF_EBITDA}*{cl}${S2_HDR})/((1+$B{rr})^($G${DCF_PER}+0.5))"
                f"-$C${DCF_BR_DEBT}-$C${DCF_BR_PREF}-$C${DCF_BR_NCI}+$C${DCF_BR_CASH}+$C${DCF_BR_EQINV})/$C${DCF_BR_SH}"
            )
            set_cell(ws_dcf, rr, col, f_cell,
                     font=F_FORMULA_BOLD if is_center else F_FORMULA,
                     fill=TOTAL_FILL if is_center else WHITE_FILL,
                     num_fmt=FMT_PRICE, align=AL_RIGHT, border=B_BOX)
    set_cell(ws_dcf, S2_HDR + 6, 2, "Center Cell Verification (E85 - C69 = 0.00):", font=F_ITALIC, align=AL_LEFT)
    set_cell(ws_dcf, S2_HDR + 6, 5, f"=E{S2_HDR+3}-C{DCF_EX_PX}", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_DEC4)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (BMRN + 10 Rare Disease & Biopharma Peers)
    # =========================================================================
    style_banner(
        ws_comps, 15,
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — COMPARABLE COMPANY ANALYSIS",
        "Rare Disease & Profitable Mid/Large-Cap Biopharma Peer Set | Market Anchor: 2026-11-30 | USD Millions (ASND EUR converted at 1.0933 USD/EUR)"
    )

    with open(DATA_DIR / "market_data.json") as f:
        mkt = json.load(f)
    EURUSD = 1.093326

    # Section 1: Operating Metrics & Enterprise Value Build
    style_sec_hdr(ws_comps, 5, 15, "1. PEER GROUP OPERATING METRICS, CAPITALIZATION & VALUATION MULTIPLES (AS OF 2026-11-30)")
    COMP_HDRS = [
        "Company (Ticker)", "Share Price ($)", "Market Cap ($M)", "Total Debt ($M)", "Cash & STI ($M)",
        "Enterprise Value ($M)", "LTM Rev ($M)", "Rev Growth %", "Gross Margin %", "LTM EBITDA ($M)",
        "EBITDA Margin %", "EV / LTM Rev", "EV / LTM EBITDA", "Fwd P/E (NTM)", "FCF Yield %"
    ]
    style_col_hdrs(ws_comps, 6, COMP_HDRS)

    PEERS = [
        ("VRTX", "Vertex Pharmaceuticals (VRTX)"),
        ("UTHR", "United Therapeutics (UTHR)"),
        ("ALNY", "Alnylam Pharmaceuticals (ALNY)"),
        ("INCY", "Incyte Corporation (INCY)"),
        ("ARGX", "argenx SE (ARGX)"),
        ("EXEL", "Exelixis, Inc. (EXEL)"),
        ("JAZZ", "Jazz Pharmaceuticals (JAZZ)"),
        ("ASND", "Ascendis Pharma A/S (ASND)*"),
        ("NBIX", "Neurocrine Biosciences (NBIX)"),
        ("REGN", "Regeneron Pharmaceuticals (REGN)"),
    ]

    r_p_start = 7
    for idx, (tkr, name) in enumerate(PEERS):
        rr = r_p_start + idx
        pd_d = mkt["peers"][tkr]
        fx_mult = EURUSD if pd_d.get("financialCurrency") == "EUR" else 1.0
        px = round(float(pd_d["last_close"] or pd_d["currentPrice"]), 2)
        mc = round(float(pd_d["marketCap"]) / 1e6, 1)
        debt = round(float(pd_d["totalDebt"] or 0) / 1e6 * fx_mult, 1)
        cash = round(float(pd_d["totalCash"] or 0) / 1e6 * fx_mult, 1)
        rev = round(float(pd_d["totalRevenue"] or 0) / 1e6 * fx_mult, 1)
        rg = round(float(pd_d["revenueGrowth"] or 0), 4)
        gm = round(float(pd_d["grossMargins"] or 0), 4)
        ebitda = round(float(pd_d["ebitda"] or 0) / 1e6 * fx_mult, 1)
        fpe = round(float(pd_d["forwardPE"]), 2) if pd_d.get("forwardPE") and pd_d["forwardPE"] > 0 else "NM"
        fcf = round(float(pd_d["freeCashflow"] or 0) / 1e6 * fx_mult, 1)

        cmt = f"Source: Yahoo Finance (yfinance) as of 2026-11-30" + (" (EUR financials converted at 1.0933 USD/EUR)" if fx_mult != 1.0 else "")
        set_cell(ws_comps, rr, 1, name, font=F_FORMULA, align=AL_LEFT)
        set_cell(ws_comps, rr, 2, px, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PRICE, comment=cmt)
        set_cell(ws_comps, rr, 3, mc, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cmt)
        set_cell(ws_comps, rr, 4, debt, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cmt)
        set_cell(ws_comps, rr, 5, cash, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cmt)
        set_cell(ws_comps, rr, 6, f"=C{rr}+D{rr}-E{rr}", font=F_FORMULA, num_fmt=FMT_USD)
        set_cell(ws_comps, rr, 7, rev, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cmt)
        set_cell(ws_comps, rr, 8, rg, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment=cmt)
        set_cell(ws_comps, rr, 9, gm, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment=cmt)
        set_cell(ws_comps, rr, 10, ebitda, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment=cmt)
        set_cell(ws_comps, rr, 11, f"=IF(G{rr}<=0,\"NM\",J{rr}/G{rr})", font=F_FORMULA, num_fmt=FMT_PCT)
        set_cell(ws_comps, rr, 12, f"=IF(G{rr}<=0,\"NM\",IFERROR(F{rr}/G{rr},\"NM\"))", font=F_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comps, rr, 13, f"=IF(J{rr}<=0,\"NM\",IFERROR(F{rr}/J{rr},\"NM\"))", font=F_FORMULA, num_fmt=FMT_MULT)
        set_cell(ws_comps, rr, 14, fpe, font=F_INPUT if isinstance(fpe, float) else F_ITALIC, fill=INPUT_FILL if isinstance(fpe, float) else None, num_fmt=FMT_MULT if isinstance(fpe, float) else None, comment=cmt)
        set_cell(ws_comps, rr, 15, f"=IF(C{rr}<=0,\"NM\",{fcf}/C{rr})", font=F_FORMULA, num_fmt=FMT_PCT)

    r_p_end = r_p_start + len(PEERS) - 1  # row 16

    # Blank row 17 for visual separation per comps-analysis spec, then Statistics rows 18-22
    STAT_ROWS = [
        (18, "Maximum",         "MAX"),
        (19, "75th Percentile", "QUARTILE3"),
        (20, "Median",          "MEDIAN"),
        (21, "25th Percentile", "QUARTILE1"),
        (22, "Minimum",         "MIN"),
    ]
    STAT_COLS = {8: FMT_PCT, 9: FMT_PCT, 11: FMT_PCT, 12: FMT_MULT, 13: FMT_MULT, 14: FMT_MULT, 15: FMT_PCT}
    for rr, lbl, fn in STAT_ROWS:
        is_med = (fn == "MEDIAN")
        fl = TOTAL_FILL if is_med else INPUT_FILL
        fnt = F_FORMULA_BOLD if is_med else F_FORMULA
        set_cell(ws_comps, rr, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=B_SUBTOTAL if is_med else B_DATA)
        for col in range(2, 16):
            cl = get_column_letter(col)
            if col in STAT_COLS:
                rng = f"{cl}{r_p_start}:{cl}{r_p_end}"
                if fn == "QUARTILE3":
                    f_str = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE1":
                    f_str = f"=QUARTILE({rng},1)"
                else:
                    f_str = f"={fn}({rng})"
                set_cell(ws_comps, rr, col, f_str, font=fnt, fill=fl, num_fmt=STAT_COLS[col], border=B_SUBTOTAL if is_med else B_DATA)
            else:
                set_cell(ws_comps, rr, col, "—", font=F_ITALIC, fill=fl, align=AL_CENTER, border=B_SUBTOTAL if is_med else B_DATA)

    # Subject Company Row (BMRN — linked live to DCF / IS / CF!) at Row 24
    R_COMP_BMRN = 24
    set_cell(ws_comps, R_COMP_BMRN, 1, "BioMarin Pharmaceutical (BMRN — FY2027E Forward Basis)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 2, "=DCF!C8", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 3, "=DCF!C14", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 4, "=DCF!C15", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 5, "=DCF!C18", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 6, "=C24+D24-E24", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 7, "='Income Statement'!I8", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 8, "='Income Statement'!I9", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 9, "='Income Statement'!I12", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 10, "='Income Statement'!I36", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 11, "=J24/G24", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 12, "=F24/G24", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 13, "=F24/J24", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 14, "=B24/'Income Statement'!I46", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_TOTAL)
    set_cell(ws_comps, R_COMP_BMRN, 15, "='Cash Flow Statement'!I36/C24", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)

    # Section 2: Implied BMRN Valuation from Trading Comps (Rows 27-33)
    style_sec_hdr(ws_comps, 27, 15, "2. IMPLIED BIOMARIN SHARE PRICE FROM PEER TRADING MULTIPLES (FY2027E FULL-YEAR POST-AMICUS BASIS)")
    style_col_hdrs(ws_comps, 28, ["Valuation Multiple Basis", "BMRN Metric", "25th Pct Mult.", "Applied Base Mult.", "75th Pct Mult.", "Implied Price (Low)", "Implied Price (Base)", "Implied Price (High)", "Peer Comparison & Discount Rationale", "", "", "", "", "", ""])
    ws_comps.merge_cells("I28:O28")

    # Apply conservative discount to peer median given BMRN's post-Amicus 2.5x leverage & VOXZOGO oral competition:
    # Peer median EV/EBITDA ~16.0x (25th ~11.2x, 75th ~21.5x); we apply conservative 10.0x / 12.0x / 14.0x on FY27E GAAP EBITDA (~$1,620M)!
    # Peer median Fwd P/E ~16.1x (25th ~13.7x, 75th ~20.7x); we apply conservative 11.5x / 13.5x / 15.5x on FY27E Non-GAAP EPS (~$6.50)!
    # Peer median EV/Rev ~4.2x (25th ~3.8x, 75th ~6.9x); we apply 3.5x / 4.2x / 5.0x on FY27E Revenue (~$4,335M) as cross-check!
    COMP_VAL_SPECS = [
        (29, "EV / FY2027E GAAP EBITDA", "='Income Statement'!I36", FMT_USD, 10.0, 12.0, 14.0,
             "=((B29*C29)-DCF!$C$15+DCF!$C$18)/DCF!$C$13",
             "=((B29*D29)-DCF!$C$15+DCF!$C$18)/DCF!$C$13",
             "=((B29*E29)-DCF!$C$15+DCF!$C$18)/DCF!$C$13",
             "Applies ~25% discount to peer median EV/EBITDA (~16x) for post-Amicus leverage & VOXZOGO oral competition [ASSUMPTION]"),
        (30, "Forward P/E (FY2027E Non-GAAP EPS)", "='Income Statement'!I46", FMT_PRICE, 11.5, 13.5, 15.5,
             "=B30*C30", "=B30*D30", "=B30*E30",
             "Applies ~15% discount to peer median Fwd P/E (~16.1x) reflecting deleveraging phase & competitive overhang [ASSUMPTION]"),
        (31, "EV / FY2027E Revenue (Cross-Check)", "='Income Statement'!I8", FMT_USD, 3.5, 4.2, 5.0,
             "=((B31*C31)-DCF!$C$15+DCF!$C$18)/DCF!$C$13",
             "=((B31*D31)-DCF!$C$15+DCF!$C$18)/DCF!$C$13",
             "=((B31*E31)-DCF!$C$15+DCF!$C$18)/DCF!$C$13",
             "Aligned with peer median EV/Rev (~4.2x); shown as cross-check (0% primary weight to focus on earnings/cash flow)"),
    ]
    for rr, lbl, m_f, m_fmt, lo_m, ba_m, hi_m, f_lo, f_ba, f_hi, note in COMP_VAL_SPECS:
        set_cell(ws_comps, rr, 1, lbl, font=F_FORMULA_BOLD, align=AL_LEFT)
        set_cell(ws_comps, rr, 2, m_f, font=F_LINK, num_fmt=m_fmt)
        set_cell(ws_comps, rr, 3, lo_m, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment=note)
        set_cell(ws_comps, rr, 4, ba_m, font=F_INPUT_BOLD, fill=INPUT_FILL, num_fmt=FMT_MULT, comment=note)
        set_cell(ws_comps, rr, 5, hi_m, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment=note)
        set_cell(ws_comps, rr, 6, f_lo, font=F_FORMULA, num_fmt=FMT_PRICE)
        set_cell(ws_comps, rr, 7, f_ba, font=F_FORMULA_BOLD, fill=SUBHDR_FILL, num_fmt=FMT_PRICE)
        set_cell(ws_comps, rr, 8, f_hi, font=F_FORMULA, num_fmt=FMT_PRICE)
        ws_comps.merge_cells(start_row=rr, start_column=9, end_row=rr, end_column=15)
        set_cell(ws_comps, rr, 9, note, font=F_ITALIC, align=AL_LEFT)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Reconciliation, Football Field, Rating, Scenarios)
    # =========================================================================
    style_banner(
        ws_val, 8,
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Anchor Date: 2026-11-30 | Standardized Buy/Hold/Sell Rating"
    )

    style_sec_hdr(ws_val, 5, 8, "1. HEADLINE VALUATION SUMMARY & RATING")
    style_col_hdrs(ws_val, 6, ["Headline Metric", "Value", "Units", "Basis / Notes", "", "", "", ""])
    ws_val.merge_cells("D6:H6")

    # Blended Valuation Methodology Table (Section 2, rows 16-24) -> referenced by Headline rows 7-13!
    style_sec_hdr(ws_val, 15, 8, "2. BLENDED 12-MONTH PRICE TARGET & VALUATION FOOTBALL FIELD INPUTS")
    style_col_hdrs(ws_val, 16, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Base ($)", "Basis / Range Definition", ""])
    ws_val.merge_cells("G16:H16")

    # Rows 17-22:
    # R17: DCF Perpetuity Growth (Weight 50%) — Low = DCF!D77 (+50bp WACC, -50bp g), Base = DCF!C58, High = DCF!F75 (-50bp WACC, +50bp g)
    # R18: Trading Comps — EV / FY27E GAAP EBITDA (Weight 25%) — Linked to Comps!F29:H29
    # R19: Trading Comps — Fwd P/E on FY27E Non-GAAP EPS (Weight 25%) — Linked to Comps!F30:H30
    # R20: DCF Exit Multiple Cross-Check (Weight 0%) — Low = DCF!D86, Base = DCF!C69, High = DCF!F84
    # R21: Trading Comps — EV / FY27E Revenue Cross-Check (Weight 0%) — Linked to Comps!F31:H31
    # R22: 52-Week Trading Range (Reference Only, Weight 0%) — $49.26 - $65.05 - $70.98
    # R23: Blended 12-Month Target Price (Unrounded) = SUMPRODUCT / SUM of weighted rows
    FF_ROWS = [
        (17, "DCF Analysis — Perpetuity Growth (Mid-Year)", "=DCF!D77", "=DCF!C58", "=DCF!F75", 0.50,
             "50% weight | Range: ±50 bps WACC & ±50 bps Terminal g around Base (8.70% WACC, 2.00% g)"),
        (18, "Trading Comps — EV / FY2027E GAAP EBITDA", "='Comparable Companies'!F29", "='Comparable Companies'!G29", "='Comparable Companies'!H29", 0.25,
             "25% weight | Range: 10.0x – 12.0x – 14.0x FY27E GAAP EBITDA (25% discount to peer median)"),
        (19, "Trading Comps — Forward P/E (FY2027E Non-GAAP EPS)", "='Comparable Companies'!F30", "='Comparable Companies'!G30", "='Comparable Companies'!H30", 0.25,
             "25% weight | Range: 11.5x – 13.5x – 15.5x FY27E Non-GAAP EPS (15% discount to peer median)"),
        (20, "DCF Analysis — Exit Multiple Cross-Check (EOY t=5.0)", "=DCF!D86", "=DCF!C69", "=DCF!F84", 0.00,
             "0% weight (cross-check) | Range: ±50 bps WACC & ±1.0x Exit Multiple around 11.5x FY31E EBITDA"),
        (21, "Trading Comps — EV / FY2027E Revenue Cross-Check", "='Comparable Companies'!F31", "='Comparable Companies'!G31", "='Comparable Companies'!H31", 0.00,
             "0% weight (cross-check) | Range: 3.5x – 4.2x – 5.0x FY27E Revenue"),
        (22, "52-Week Market Trading Range (Reference Only)", 49.26, "=DCF!C8", 70.98, 0.00,
             "Reference only | 52-Week Low $49.26 (2026-05-18) to 52-Week High $70.98 (2026-08-12)"),
    ]
    for rr, lbl, lo_f, ba_f, hi_f, wt, note in FF_ROWS:
        is_lit = isinstance(lo_f, float)
        set_cell(ws_val, rr, 1, lbl, font=F_FORMULA_BOLD if wt > 0 else F_FORMULA, align=AL_LEFT)
        set_cell(ws_val, rr, 2, lo_f, font=F_INPUT if is_lit else F_LINK, fill=INPUT_FILL if is_lit else None, num_fmt=FMT_PRICE)
        set_cell(ws_val, rr, 3, ba_f, font=F_LINK_BOLD if wt > 0 else F_LINK, num_fmt=FMT_PRICE)
        set_cell(ws_val, rr, 4, hi_f, font=F_INPUT if isinstance(hi_f, float) else F_LINK, fill=INPUT_FILL if isinstance(hi_f, float) else None, num_fmt=FMT_PRICE)
        set_cell(ws_val, rr, 5, wt, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="[ASSUMPTION] Valuation methodology weighting (sums to 100%)")
        set_cell(ws_val, rr, 6, f"=C{rr}*E{rr}", font=F_FORMULA, num_fmt=FMT_PRICE)
        ws_val.merge_cells(start_row=rr, start_column=7, end_row=rr, end_column=8)
        set_cell(ws_val, rr, 7, note, font=F_ITALIC, align=AL_LEFT)

    # Row 23: Blended 12M Target Price (Raw)
    set_cell(ws_val, 23, 1, "Blended 12-Month Target Price (Unrounded)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_val, 23, 2, "=SUMPRODUCT(B17:B22,E17:E22)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 23, 3, "=SUM(F17:F22)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 23, 4, "=SUMPRODUCT(D17:D22,E17:E22)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 23, 5, "=SUM(E17:E22)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 23, 6, "=SUM(F17:F22)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    ws_val.merge_cells("G23:H23")
    set_cell(ws_val, 23, 7, "50% DCF Perpetuity + 25% EV/EBITDA Comps + 25% Fwd P/E Comps", font=F_ITALIC, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)

    # Headline Table (Rows 7-13)
    HL_ROWS = [
        (7,  "Current Share Price (2026-11-30 NASDAQ Close)", "=DCF!C8", "$/sh", FMT_PRICE, "NASDAQ closing price on 2026-11-30 ($65.05; 52W range $49.26–$70.98)"),
        (8,  "Blended 12-Month Target Price (Raw)", "=C23", "$/sh", FMT_PRICE, "Exact weighted blend (50% DCF + 25% EV/EBITDA + 25% Fwd P/E)"),
        (9,  "12-Month Target Price (Headline Rounded)", "=ROUND(B8,0)", "$/sh", FMT_PRICE, "Rounded to nearest $1.00 for institutional headline presentation"),
        (10, "Implied 12-Month Return (Price Upside)", "=B9/B7-1", "%", FMT_PCT, "Expected 12-month capital return (BMRN pays $0.00 dividend)"),
        (11, "Standardized Investment Rating", '=IF(B10>=0.15,"Buy",IF(B10<=-0.10,"Sell","Hold"))', "Rating", None, "Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%"),
        (12, "Current Market Cap / Enterprise Value ($M)", "=DCF!C14", "$M", FMT_USD, "Fully diluted TSM Market Cap ($13,002.5M) | Market EV ($16,440.2M)"),
        (13, "WACC / Terminal Growth Rate (g)", "=DCF!C21", "%", FMT_PCT2, "Gross-cap WACC (8.70%) | Base Perpetuity Terminal Growth (2.00%)"),
    ]
    for rr, lbl, f_str, unit, fmt, note in HL_ROWS:
        is_key = rr in (9, 10, 11)
        fl = TOTAL_FILL if is_key else None
        fnt = F_FORMULA_BOLD if is_key else F_FORMULA
        set_cell(ws_val, rr, 1, lbl, font=fnt, fill=fl, align=AL_LEFT, border=B_SUBTOTAL if is_key else B_DATA)
        set_cell(ws_val, rr, 2, f_str, font=fnt, fill=fl, num_fmt=fmt, align=AL_CENTER if fmt is None else AL_RIGHT, border=B_SUBTOTAL if is_key else B_DATA)
        set_cell(ws_val, rr, 3, unit, font=F_ITALIC, fill=fl, align=AL_CENTER, border=B_SUBTOTAL if is_key else B_DATA)
        ws_val.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=8)
        set_cell(ws_val, rr, 4, note, font=F_ITALIC, fill=fl, align=AL_LEFT, border=B_SUBTOTAL if is_key else B_DATA)

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "B8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "B9")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "B10")

    # Section 3: Bear / Base / Bull Scenario Matrix (populated dynamically after LibreOffice verifies all 3 cases, or via exact formula!)
    # Wait: we'll compute exact Bear/Base/Bull DCF Perpetuity implied prices by running LibreOffice on Case=1, 2, 3 in a verification step
    # and embed the exact verified Bear/Bull snapshots (while Base links live to `=DCF!C58`!) so `Valuation Summary` has 100% exact scenario outputs!
    style_sec_hdr(ws_val, 25, 8, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE")
    style_col_hdrs(ws_val, 26, ["Scenario", "Probability", "FY26E–31E Rev CAGR", "FY31E GAAP EBIT %", "FY31E Non-GAAP EBIT %", "DCF Implied Price ($)", "Implied Return %", "Weighted Value ($)"])
    # Placeholders updated in second pass once Case=1,2,3 are recalculated via LibreOffice!
    SCEN_PLACEHOLDER = [
        (27, "Bear Case (Case = 1)", 0.25, 0.032, 0.270, 0.390, 56.00),
        (28, "Base Case (Case = 2)", 0.55, 0.068, 0.365, 0.480, "=DCF!C58"),
        (29, "Bull Case (Case = 3)", 0.20, 0.112, 0.425, 0.530, 125.00),
    ]
    for rr, lbl, prob, cagr, ebit_m, ng_m, px in SCEN_PLACEHOLDER:
        is_base = (rr == 28)
        fl = SUBHDR_FILL if is_base else None
        set_cell(ws_val, rr, 1, lbl, font=F_FORMULA_BOLD if is_base else F_FORMULA, fill=fl, align=AL_LEFT)
        set_cell(ws_val, rr, 2, prob, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment="[ASSUMPTION] Scenario probability weight")
        set_cell(ws_val, rr, 3, cagr if not is_base else "=(('Income Statement'!M8/'Income Statement'!H8)^(1/5)-1)", font=F_FORMULA if is_base else F_INPUT, fill=fl if is_base else INPUT_FILL, num_fmt=FMT_PCT)
        set_cell(ws_val, rr, 4, ebit_m if not is_base else "='Income Statement'!M20", font=F_FORMULA if is_base else F_INPUT, fill=fl if is_base else INPUT_FILL, num_fmt=FMT_PCT)
        set_cell(ws_val, rr, 5, ng_m if not is_base else "='Income Statement'!M42", font=F_FORMULA if is_base else F_INPUT, fill=fl if is_base else INPUT_FILL, num_fmt=FMT_PCT)
        set_cell(ws_val, rr, 6, px, font=F_LINK_BOLD if is_base else F_INPUT, fill=fl if is_base else INPUT_FILL, num_fmt=FMT_PRICE)
        set_cell(ws_val, rr, 7, f"=F{rr}/$B$7-1", font=F_FORMULA, fill=fl, num_fmt=FMT_PCT)
        set_cell(ws_val, rr, 8, f"=B{rr}*F{rr}", font=F_FORMULA_BOLD if is_base else F_FORMULA, fill=fl, num_fmt=FMT_PRICE)

    set_cell(ws_val, 30, 1, "Probability-Weighted Expected Value", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_val, 30, 2, "=SUM(B27:B29)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    for c_i in (3, 4, 5):
        set_cell(ws_val, 30, c_i, f"=SUMPRODUCT($B$27:$B$29,{get_column_letter(c_i)}27:{get_column_letter(c_i)}29)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 30, 6, "=SUM(H27:H29)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 30, 7, "=F30/$B$7-1", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 30, 8, "=SUM(H27:H29)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)

    # Complete Section 5 of Scenarios tab (linked live to IS / CF / BS / DCF!)
    SC_OUT_ROWS = [
        ("Total Revenues", "$M", FMT_USD, "Income Statement", IS_REV),
        ("VOXZOGO Revenue", "$M", FMT_USD, "Revenue Model", R_VOX),
        ("Metabolic Conditions Revenue", "$M", FMT_USD, "Revenue Model", R_MET_TOT),
        ("GAAP Gross Margin %", "%", FMT_PCT, "Income Statement", IS_GM),
        ("GAAP Operating Income (EBIT)", "$M", FMT_USD, "Income Statement", IS_EBIT),
        ("GAAP Operating Margin %", "%", FMT_PCT, "Income Statement", IS_EBIT_M),
        ("Non-GAAP Operating Margin %", "%", FMT_PCT, "Income Statement", IS_NG_EBIT_M),
        ("GAAP EBITDA", "$M", FMT_USD, "Income Statement", IS_EBITDA),
        ("GAAP Diluted EPS", "$/sh", FMT_PRICE, "Income Statement", IS_EPS_DIL),
        ("Non-GAAP Diluted EPS", "$/sh", FMT_PRICE, "Income Statement", IS_NG_EPS),
        ("Levered Free Cash Flow (CFO - CapEx)", "$M", FMT_USD, "Cash Flow Statement", CF_FCF),
        ("Ending Gross Debt (Carrying Value)", "$M", FMT_USD, "Balance Sheet", BS_D_TOT),
        ("Gross Debt / GAAP EBITDA", "x", FMT_MULT, "Balance Sheet", BS_GROSS_LEV),
        ("Balance Sheet Check (= 0.00)", "$M", FMT_DEC2, "Balance Sheet", BS_CHK),
    ]
    rr = r_sc_out + 2
    for lbl, unit, fmt, sh, src_r in SC_OUT_ROWS:
        set_cell(ws_sc, rr, 1, lbl, font=F_FORMULA_BOLD if "Total" in lbl or "EPS" in lbl or "Check" in lbl else F_FORMULA, align=AL_LEFT)
        set_cell(ws_sc, rr, 2, unit, font=F_ITALIC, align=AL_CENTER)
        for j in range(6):
            src_col = get_column_letter(8 + j)  # H..M
            set_cell(ws_sc, rr, 3 + j, f"='{sh}'!{src_col}{src_r}", font=F_LINK, num_fmt=fmt)
        set_cell(ws_sc, rr, 9, "=C4", font=F_ITALIC, align=AL_CENTER)
        rr += 1
    # Add DCF Implied Price & Target Price links on Scenarios summary
    set_cell(ws_sc, rr, 1, "DCF Perpetuity Implied Share Price (Active Case)", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)
    set_cell(ws_sc, rr, 2, "$/sh", font=F_ITALIC, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    set_cell(ws_sc, rr, 3, "=DCF!C58", font=F_LINK_BOLD, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_sc, rr, 9, "=C4", font=F_FORMULA_BOLD, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)

    # Set clean column widths across all 9 tabs (zero ### truncation!)
    for ws in wb.worksheets:
        ws.column_dimensions["A"].width = 48
        for col in range(2, ws.max_column + 1):
            cl = get_column_letter(col)
            if ws.title == "WACC" and col == 5:
                ws.column_dimensions[cl].width = 58
            elif ws.title == "Scenarios" and col == 9:
                ws.column_dimensions[cl].width = 62
            elif ws.title == "DCF" and col >= 4:
                ws.column_dimensions[cl].width = 16
            elif ws.title == "Valuation Summary" and col >= 7:
                ws.column_dimensions[cl].width = 36
            elif ws.title == "Comparable Companies" and col == 1:
                ws.column_dimensions[cl].width = 36
            elif ws.title == "Comparable Companies":
                ws.column_dimensions[cl].width = 14
            else:
                ws.column_dimensions[cl].width = 13.5

    return wb


def evaluate_all_cases_and_finalize() -> None:
    import subprocess, tempfile, shutil

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    recalc_script = REPO_ROOT / "scripts/recalc_xlsx.py"

    # Pass 1: Evaluate Bear (1), Base (2), Bull (3) via LibreOffice to capture exact scenario DCF prices & metrics!
    scen_results = {}
    with tempfile.TemporaryDirectory() as td:
        for c_id, name in [(1, "Bear"), (2, "Base"), (3, "Bull")]:
            wb = build_workbook(case_default=c_id)
            p_tmp = Path(td) / f"bmrn_case_{c_id}.xlsx"
            wb.save(p_tmp)
            res = subprocess.run(
                ["python3", str(recalc_script), str(p_tmp), "60", "--in-place"],
                capture_output=True, text=True
            )
            if res.returncode != 0:
                raise RuntimeError(f"Recalc failed on Case {c_id}: {res.stdout}\n{res.stderr}")
            wb_v = openpyxl.load_workbook(p_tmp, data_only=True)
            ws_is = wb_v["Income Statement"]
            ws_bs = wb_v["Balance Sheet"]
            ws_dcf = wb_v["DCF"]
            ws_val = wb_v["Valuation Summary"]
            ws_rev = wb_v["Revenue Model"]

            # Verify BS balance checks = 0.00 across ALL 12 periods & Product vs Geo check = 0.00!
            bs_chks = [round(float(ws_bs.cell(39, col).value or 0.0), 6) for col in range(2, 14)]
            geo_chks = [round(float(ws_rev.cell(46, col).value or 0.0), 6) for col in range(2, 14)]
            max_bs_err = max(abs(x) for x in bs_chks)
            max_geo_err = max(abs(x) for x in geo_chks)
            if max_bs_err > 0.005:
                raise AssertionError(f"Case {c_id} ({name}) Balance Sheet check failed: {bs_chks}")
            if max_geo_err > 0.005:
                raise AssertionError(f"Case {c_id} ({name}) Product-vs-Geo check failed: {geo_chks}")

            rev_26 = float(ws_is["H8"].value)
            rev_31 = float(ws_is["M8"].value)
            cagr = (rev_31 / rev_26) ** (1 / 5) - 1
            ebit_m31 = float(ws_is["M20"].value)
            ng_m31 = float(ws_is["M42"].value)
            dcf_px = float(ws_dcf["C58"].value)
            ex_px = float(ws_dcf["C69"].value)
            tv_pct = float(ws_dcf["C62"].value)
            wacc = float(ws_dcf["C21"].value)
            blended_raw = float(ws_val["B8"].value)
            blended_rnd = float(ws_val["B9"].value)
            scen_results[c_id] = {
                "name": name, "rev_26": rev_26, "rev_31": rev_31, "cagr": cagr,
                "ebit_m31": ebit_m31, "ng_m31": ng_m31, "dcf_px": dcf_px, "ex_px": ex_px,
                "tv_pct": tv_pct, "wacc": wacc, "blended_raw": blended_raw, "blended_rnd": blended_rnd,
                "max_bs_err": max_bs_err, "max_geo_err": max_geo_err,
            }
            print(f"Case {c_id} ({name}): Rev26=${rev_26:,.1f}M -> Rev31=${rev_31:,.1f}M (CAGR {cagr*100:.1f}%) | "
                  f"EBIT31={ebit_m31*100:.1f}% | NG-EBIT31={ng_m31*100:.1f}% | DCF=${dcf_px:.2f} | Exit=${ex_px:.2f} | "
                  f"Blended=${blended_raw:.2f} (${blended_rnd:.0f}) | TV%={tv_pct*100:.1f}% | BS_err={max_bs_err:.6f} | Geo_err={max_geo_err:.6f}")

    # Pass 2: Build canonical Base Case (Case=2) workbook embedding exact Bear & Bull verified scenario outputs!
    wb_final = build_workbook(case_default=2)
    ws_val = wb_final["Valuation Summary"]
    # Update Bear (row 27) and Bull (row 29) exact evaluated values from Case 1 and Case 3 runs
    ws_val.cell(27, 3, round(scen_results[1]["cagr"], 4))
    ws_val.cell(27, 4, round(scen_results[1]["ebit_m31"], 4))
    ws_val.cell(27, 5, round(scen_results[1]["ng_m31"], 4))
    ws_val.cell(27, 6, round(scen_results[1]["dcf_px"], 2))
    add_comment(ws_val.cell(27, 6), "Verified Case=1 (Bear) DCF Perpetuity Implied Share Price recalculated via LibreOffice")

    ws_val.cell(29, 3, round(scen_results[3]["cagr"], 4))
    ws_val.cell(29, 4, round(scen_results[3]["ebit_m31"], 4))
    ws_val.cell(29, 5, round(scen_results[3]["ng_m31"], 4))
    ws_val.cell(29, 6, round(scen_results[3]["dcf_px"], 2))
    add_comment(ws_val.cell(29, 6), "Verified Case=3 (Bull) DCF Perpetuity Implied Share Price recalculated via LibreOffice")

    wb_final.save(OUT_PATH)
    print(f"\nSaved canonical workbook to {OUT_PATH}. Running final recalc_xlsx.py --in-place...")
    res = subprocess.run(
        ["python3", str(recalc_script), str(OUT_PATH), "60", "--in-place"],
        capture_output=True, text=True
    )
    print(res.stdout)
    if res.returncode != 0:
        raise RuntimeError(f"Final recalc failed: {res.stderr}")


if __name__ == "__main__":
    evaluate_all_cases_and_finalize()

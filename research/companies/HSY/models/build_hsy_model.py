#!/usr/bin/env python3
"""
Programmatic builder for The Hershey Company (NYSE: HSY) Integrated 9-Tab
Institutional Financial & Valuation Model.

Deliverable: research/companies/HSY/models/HSY_Financial_Model_2026-11-30.xlsx
Report Date: 2026-11-30 | Market Close: 2026-11-27 ($182.77) | SEC CIK: 0000047111

Tabs (9 canonical tabs):
  1. Revenue Model          - Segments (NA Confectionery, NA Salty Snacks, Int'l) & Geography
  2. Income Statement       - US GAAP primary P&L + Non-GAAP Memo/Reconciliation
  3. Cash Flow Statement    - CFO, CFI, CFF, FCF, Revolver/Min-Cash Sweep, Cash Tie-Out
  4. Balance Sheet          - Full Assets/Liabilities/Equity + 0.00 Balance Check
  5. Scenarios              - Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull)
  6. WACC                   - Gross-Cap (E+D+P) WACC (^TNX Rf + Blume Beta + 5.0% ERP + IG Kd)
  7. DCF                    - Live-linked EOY UFCF, Perpetuity + Exit Multiple TV, 5x5 SUMPRODUCT grids
  8. Comparable Companies   - 10 live global packaged food/snacking peers + Quartiles
  9. Valuation Summary      - 50% DCF Perp / 25% DCF Exit / 25% Comps (0% Precedents), Football Field

Zero What-If Data Tables. Zero circular references. 100% live Excel formulas.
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

REPO_ROOT = Path(__file__).resolve().parents[4]
DATA_DIR = REPO_ROOT / "research" / "companies" / "HSY" / "data"
DEFAULT_OUT = REPO_ROOT / "research" / "companies" / "HSY" / "models" / "HSY_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_BANNER = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
FONT_SUBBANNER = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_FORMULA_ITAL = Font(name="Calibri", size=10, italic=True, color="333333")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="595959")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="1F4E79")

BORDER_DATA = Border(bottom=THIN)
BORDER_SUBTOTAL = Border(top=THIN, bottom=THIN)
BORDER_TOTAL = Border(top=THIN, bottom=DOUBLE)
BORDER_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT_CURR = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_EPS = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_DAYS = "0.0"

AUTHOR = "Equity Research Model"

# Period Columns across Operating Tabs (B=Label, C..L = 10 periods)
# C=FY2022A, D=FY2023A, E=FY2024A, F=FY2025A, G=LTM Q3 26A (or Q3 2026A on BS),
# H=FY2026E, I=FY2027E, J=FY2028E, K=FY2029E, L=FY2030E
PERIOD_HEADERS_FLOW = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
PERIOD_HEADERS_BS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
COLS = ["C", "D", "E", "F", "G", "H", "I", "J", "K", "L"]  # 0..9
PROJ_COLS = ["H", "I", "J", "K", "L"]  # 5..9


def add_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.views.sheetView[0].showGridLines = True
    end_col = get_column_letter(max_col)
    ws.merge_cells(f"B1:{end_col}1")
    ws.merge_cells(f"B2:{end_col}2")
    ws["B1"] = title
    ws["B1"].font = FONT_BANNER
    ws["B1"].fill = NAVY_FILL
    ws["B1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws["B2"] = subtitle
    ws["B2"].font = FONT_SUBBANNER
    ws["B2"].fill = NAVY_FILL
    ws["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18


def style_section_row(ws, row: int, label: str, max_col: int) -> None:
    for c in range(2, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = NAVY_FILL
        cell.font = FONT_SEC
    ws.cell(row=row, column=2, value=label)
    ws.cell(row=row, column=2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 19


def style_header_row(ws, row: int, labels: list[str], start_col: int = 2) -> None:
    ws.row_dimensions[row].height = 20
    for idx, text in enumerate(labels):
        cell = ws.cell(row=row, column=start_col + idx, value=text)
        cell.fill = HEADER_FILL
        cell.font = FONT_HDR
        cell.alignment = Alignment(
            horizontal="left" if idx == 0 else "right",
            vertical="center",
            wrap_text=True,
        )
        cell.border = BORDER_SUBTOTAL


def set_cell(
    ws,
    coord: str,
    value,
    *,
    font: Font = FONT_FORMULA,
    fill: PatternFill | None = None,
    num_format: str | None = None,
    border: Border | None = BORDER_DATA,
    align: str = "right",
    comment: str | None = None,
) -> None:
    cell = ws[coord]
    cell.value = value
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if num_format:
        cell.number_format = num_format
    if border is not None:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        cell.comment = Comment(comment, AUTHOR)


def add_defined_name(wb, name: str, sheet_name: str, coord: str) -> None:
    quoted = f"'{sheet_name}'" if " " in sheet_name else sheet_name
    dn = DefinedName(name=name, attr_text=f"{quoted}!{coord}")
    wb.defined_names.add(dn)


def set_col_widths(ws, widths: dict[str, float]) -> None:
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width


def build_model(output_path: Path, case_num: int = 2) -> None:
    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in exact order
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

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure & lock row map FIRST!)
    # =========================================================================
    add_banner(
        ws_scen,
        9,
        "THE HERSHEY COMPANY (NYSE: HSY) — SCENARIO MANAGER & OPERATING DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook Case Selector (1=Bear, 2=Base, 3=Bull) | USD Millions",
    )
    ws_scen["B4"] = "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)"
    ws_scen["B4"].font = FONT_FORMULA_BOLD
    set_cell(
        ws_scen, "C4", case_num,
        font=FONT_INPUT_BOLD, fill=TOTAL_FILL, num_format="0", border=BORDER_BOX, align="center",
        comment="Workbook-wide Case Selector: 1 = Bear Case, 2 = Base Case, 3 = Bull Case [ASSUMPTION]",
    )
    set_cell(
        ws_scen, "D4", '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")',
        font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_BOX, align="center",
    )
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv)
    dv.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Driver Blocks: Columns D=FY2026E, E=FY2027E, F=FY2028E, G=FY2029E, H=FY2030E
    # Row Map for Scenarios tab:
    # Block 1: ACTIVE CASE (Rows 7..22) -> CHOOSE(INT($C$4), Bear, Base, Bull)
    # Block 2: BEAR CASE   (Rows 25..40)
    # Block 3: BASE CASE   (Rows 43..58)
    # Block 4: BULL CASE   (Rows 61..76)
    # Valuation Terminal Parameters (Rows 79..85)
    SCEN_DRIVERS = [
        ("NA Confectionery Revenue Growth %", FMT_PCT),     # offset 0
        ("NA Salty Snacks Revenue Growth %", FMT_PCT),      # offset 1
        ("International Revenue Growth %", FMT_PCT),        # offset 2
        ("GAAP Gross Margin %", FMT_PCT),                   # offset 3
        ("SM&A Expense (% of Revenue)", FMT_PCT),           # offset 4
        ("Business Realignment Costs ($M)", FMT_CURR),      # offset 5
        ("Effective Income Tax Rate %", FMT_PCT),           # offset 6
        ("D&A (% of Revenue)", FMT_PCT),                    # offset 7
        ("CapEx (% of Revenue)", FMT_PCT),                  # offset 8
        ("Intangible Amortization ($M)", FMT_CURR),         # offset 9
        ("Stock-Based Compensation (% of Revenue)", FMT_PCT), # offset 10
        ("Days Sales Outstanding (DSO)", FMT_DAYS),         # offset 11
        ("Days Inventory Outstanding (DIO)", FMT_DAYS),     # offset 12
        ("Days Payable Outstanding (DPO)", FMT_DAYS),       # offset 13
        ("Annual Share Repurchases ($M)", FMT_CURR),        # offset 14
        ("Dividend Growth Rate (% YoY)", FMT_PCT),          # offset 15
    ]

    BEAR_VALS = [
        [0.030, -0.012, 0.002, 0.005, 0.008],   # NA Conf
        [0.185, 0.035, 0.035, 0.030, 0.030],    # NA Salty
        [-0.025, -0.020, 0.005, 0.010, 0.010],  # Int'l
        [0.405, 0.395, 0.400, 0.402, 0.405],    # GAAP GM
        [0.215, 0.214, 0.212, 0.211, 0.210],    # SM&A %
        [22.0,  10.0,  0.0,   0.0,   0.0],      # Realignment
        [0.250, 0.245, 0.245, 0.245, 0.245],    # Tax Rate
        [0.044, 0.044, 0.044, 0.043, 0.043],    # D&A %
        [0.037, 0.040, 0.039, 0.039, 0.038],    # CapEx %
        [99.9,  98.8,  98.8,  97.6,  96.0],     # Intang Amort (10-K Note 3)
        [0.006, 0.006, 0.006, 0.006, 0.006],    # SBC %
        [25.5,  26.0,  26.0,  26.0,  26.0],     # DSO
        [72.0,  73.0,  73.0,  73.0,  73.0],     # DIO
        [63.0,  62.0,  62.0,  62.0,  62.0],     # DPO
        [450.0, 250.0, 250.0, 250.0, 250.0],    # Buybacks ($M)
        [0.020, 0.015, 0.015, 0.015, 0.015],    # Div Growth
    ]
    BASE_VALS = [
        [0.036, 0.018, 0.021, 0.020, 0.020],    # NA Conf (FY26E total = +5.01% matching Q3 guidance ~5%)
        [0.200, 0.075, 0.070, 0.065, 0.060],    # NA Salty (LesserEvil +20% FY26E, then +6-7.5%)
        [-0.010, 0.020, 0.035, 0.035, 0.030],   # Int'l (rationalization FY26E, recovery FY27E+)
        [0.411, 0.418, 0.428, 0.432, 0.435],    # GAAP GM (FY26E Q3 guidance anchor -> FY30E 43.5% vs FY24 Adj 43.3%)
        [0.214, 0.208, 0.205, 0.203, 0.202],    # SM&A % (Q4 mktg surge + AAA $400M run-rate leverage)
        [18.0,  0.0,   0.0,   0.0,   0.0],      # Realignment (AAA concludes 2026)
        [0.250, 0.240, 0.240, 0.240, 0.240],    # Tax Rate (FY26E ~25% per guidance -> 24% normalized)
        [0.044, 0.043, 0.042, 0.041, 0.040],    # D&A %
        [0.0366, 0.038, 0.038, 0.037, 0.037],   # CapEx % (~$450M FY26E per guidance)
        [99.9,  98.8,  98.8,  97.6,  96.0],     # Intang Amort (FY2025 10-K Note 3 exact schedule)
        [0.0058, 0.0058, 0.0058, 0.0058, 0.0058], # SBC % (~$71M-$79M, expensed in EBIT!)
        [24.5,  24.5,  24.5,  24.5,  24.5],     # DSO (FY25A = 22.8d, Q3 seasonal higher)
        [69.0,  67.0,  66.0,  65.0,  65.0],     # DIO (FY25A = 67.1d)
        [64.5,  64.5,  64.5,  64.5,  64.5],     # DPO (FY25A = 59.0d, Q3 = 64.5d)
        [450.0, 500.0, 550.0, 600.0, 650.0],    # Buybacks (9M26A=$439.4M; $500M June 2026 auth)
        [0.040, 0.035, 0.035, 0.035, 0.035],    # Div Growth
    ]
    BULL_VALS = [
        [0.040, 0.032, 0.034, 0.032, 0.030],    # NA Conf
        [0.215, 0.110, 0.105, 0.095, 0.085],    # NA Salty
        [0.000, 0.045, 0.060, 0.055, 0.050],    # Int'l
        [0.416, 0.435, 0.448, 0.453, 0.458],    # GAAP GM (full cocoa normalization to ~$3,500-$4,000/MT)
        [0.212, 0.202, 0.199, 0.197, 0.196],    # SM&A %
        [15.0,  0.0,   0.0,   0.0,   0.0],      # Realignment
        [0.248, 0.235, 0.235, 0.235, 0.235],    # Tax Rate
        [0.043, 0.042, 0.041, 0.040, 0.039],    # D&A %
        [0.036, 0.037, 0.037, 0.036, 0.036],    # CapEx %
        [99.9,  98.8,  98.8,  97.6,  96.0],     # Intang Amort
        [0.0056, 0.0056, 0.0056, 0.0056, 0.0056], # SBC %
        [24.0,  23.5,  23.5,  23.5,  23.5],     # DSO
        [67.0,  64.0,  63.0,  62.0,  62.0],     # DIO
        [65.5,  66.0,  66.0,  66.0,  66.0],     # DPO
        [450.0, 700.0, 800.0, 900.0, 1000.0],   # Buybacks
        [0.045, 0.050, 0.050, 0.050, 0.050],    # Div Growth
    ]

    SCEN_COLS = ["D", "E", "F", "G", "H"]  # FY26E..FY30E
    ACTIVE_START = 8
    BEAR_START = 27
    BASE_START = 46
    BULL_START = 65

    # Active Case Block
    style_section_row(ws_scen, 6, "ACTIVE CASE OPERATING DRIVERS (DRIVEN BY CASE SELECTOR)", 9)
    style_header_row(ws_scen, 7, ["Driver", "Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes"], start_col=2)
    for idx, (lbl, fmt) in enumerate(SCEN_DRIVERS):
        r_act = ACTIVE_START + idx
        r_bear = BEAR_START + idx
        r_base = BASE_START + idx
        r_bull = BULL_START + idx
        set_cell(ws_scen, f"B{r_act}", lbl, font=FONT_FORMULA, align="left")
        set_cell(ws_scen, f"C{r_act}", "Active", font=FONT_FORMULA_ITAL, align="center")
        for col in SCEN_COLS:
            set_cell(
                ws_scen, f"{col}{r_act}",
                f"=CHOOSE(INT($C$4),{col}{r_bear},{col}{r_base},{col}{r_bull})",
                font=FONT_FORMULA, num_format=fmt,
            )
        set_cell(ws_scen, f"I{r_act}", "Live CHOOSE link", font=FONT_NOTE, align="left")

    # Helper for Bear / Base / Bull blocks
    for blk_title, start_r, vals, tag in [
        ("CASE 1: BEAR CASE DRIVERS (Prolonged Elasticity & Re-Elevated Cocoa)", BEAR_START, BEAR_VALS, "Bear"),
        ("CASE 2: BASE CASE DRIVERS (Guidance-Anchored Recovery & Gradual Normalization)", BASE_START, BASE_VALS, "Base"),
        ("CASE 3: BULL CASE DRIVERS (Full Cocoa Normalization & Salty Snacks Outperformance)", BULL_START, BULL_VALS, "Bull"),
    ]:
        style_section_row(ws_scen, start_r - 2, blk_title, 9)
        style_header_row(ws_scen, start_r - 1, ["Driver", "Case", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Source / Rationale"], start_col=2)
        for idx, (lbl, fmt) in enumerate(SCEN_DRIVERS):
            r = start_r + idx
            set_cell(ws_scen, f"B{r}", lbl, font=FONT_FORMULA, align="left")
            set_cell(ws_scen, f"C{r}", tag, font=FONT_FORMULA_ITAL, align="center")
            for c_i, col in enumerate(SCEN_COLS):
                cmt = (
                    "Source: FY2025 10-K Note 3 intangible amortization schedule (filed 2026-02-17)."
                    if idx == 9
                    else f"[ASSUMPTION] {tag} Case driver anchored to Q3 FY2026 10-Q / Earnings Release (2026-10-29)."
                )
                set_cell(
                    ws_scen, f"{col}{r}", vals[idx][c_i],
                    font=FONT_INPUT, fill=INPUT_FILL, num_format=fmt, comment=cmt,
                )
            set_cell(ws_scen, f"I{r}", "10-K Note 3" if idx == 9 else f"[ASSUMPTION] {tag} case", font=FONT_NOTE, align="left")

    # Valuation Terminal Parameters (Rows 83..89)
    style_section_row(ws_scen, 83, "VALUATION TERMINAL & MULTIPLES ASSUMPTIONS BY SCENARIO", 9)
    style_header_row(ws_scen, 84, ["Parameter", "Active Case", "Bear (1)", "Base (2)", "Bull (3)", "Notes", "", ""], start_col=2)
    # Row 85: Terminal Growth Rate (g)
    set_cell(ws_scen, "B85", "Terminal Growth Rate (g)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_scen, "C85", "=CHOOSE(INT($C$4),D85,E85,F85)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT2)
    set_cell(ws_scen, "D85", 0.0150, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Bear perpetuity g (1.50%): below-inflation mature confectionery growth.")
    set_cell(ws_scen, "E85", 0.0200, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Base perpetuity g (2.00%): disciplined long-term nominal staple growth <= long-run GDP/Rf.")
    set_cell(ws_scen, "F85", 0.0250, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Bull perpetuity g (2.50%): salty snacks mix + international recovery.")
    set_cell(ws_scen, "G85", "Strictly < WACC & <= 3.5%", font=FONT_NOTE, align="left")

    add_defined_name(wb, "TerminalGrowth", "Scenarios", "$C$85")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$D$85")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$E$85")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$F$85")

    # Row 86: Terminal Exit EV/EBITDA Multiple
    set_cell(ws_scen, "B86", "Terminal Exit EV/EBITDA Multiple (x)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_scen, "C86", "=CHOOSE(INT($C$4),D86,E86,F86)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_MULT)
    set_cell(ws_scen, "D86", 10.5, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Bear exit multiple (10.5x): aligns with 10-peer packaged food median (10.4x).")
    set_cell(ws_scen, "E86", 12.5, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Base exit multiple (12.5x): premium to 10.4x peer median, discount to MDLZ 14.6x / NESN 17.0x.")
    set_cell(ws_scen, "F86", 14.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Bull exit multiple (14.0x): re-rating toward global confectionery leaders (MDLZ 14.6x).")
    set_cell(ws_scen, "G86", "Cross-checked vs. 10-peer comps", font=FONT_NOTE, align="left")

    # Row 87: Trading Comps Target EV/EBITDA Multiple (applied to FY2027E EBITDA)
    set_cell(ws_scen, "B87", "Trading Comps Target EV/EBITDA (FY27E)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_scen, "C87", "=CHOOSE(INT($C$4),D87,E87,F87)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_MULT)
    set_cell(ws_scen, "D87", 10.5, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Bear comps multiple (10.5x FY27E EBITDA): peer median.")
    set_cell(ws_scen, "E87", 12.5, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Base comps multiple (12.5x FY27E EBITDA): +2.1x premium to peer median for +700bps EBITDA margin advantage.")
    set_cell(ws_scen, "F87", 14.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment="[ASSUMPTION] Bull comps multiple (14.0x FY27E EBITDA): snacking leader multiple.")
    set_cell(ws_scen, "G87", "Applied to NTM/FY27E EBITDA", font=FONT_NOTE, align="left")

    # Scenario Output Summary (Populated below after Statements & Valuation are wired; rows 90..97)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    add_banner(
        ws_rev, 12,
        "THE HERSHEY COMPANY (NYSE: HSY) — REVENUE MODEL (SEGMENTS & GEOGRAPHY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2022A–LTM Q3 2026A (SEC 10-K/10-Q) | Forecast: FY2026E–FY2030E [ASSUMPTION]",
    )
    style_section_row(ws_rev, 4, "A. NET SALES BY REPORTABLE SEGMENT ($M)", 12)
    style_header_row(ws_rev, 5, ["Line Item ($M)"] + PERIOD_HEADERS_FLOW, start_col=2)

    # Historicals exact ($M) from FY2024 10-K, FY2025 10-K Note 13, Q3 2026 10-Q Note 13
    seg_hist = {
        6: ("North America Confectionery", [8536.480, 9123.139, 9118.590, 9479.709, 9798.450], 0),
        7: ("North America Salty Snacks",  [1029.405, 1092.689, 1135.720, 1271.299, 1487.560], 1),
        8: ("International",               [853.409,  949.164,  947.953,  941.568,  971.994],  2),
    }
    for row_i, (lbl, vals, scen_off) in seg_hist.items():
        set_cell(ws_rev, f"B{row_i}", lbl, font=FONT_FORMULA, align="left")
        for idx, v in enumerate(vals):
            col = COLS[idx]
            src = (
                "Source: FY2024 10-K Note 13 (filed 2025-02-18)." if idx == 0 else
                "Source: FY2025 10-K Note 13 (filed 2026-02-17)." if idx in (1, 2, 3) else
                "Source: LTM Q3 2026 = FY25A + 9M26A - 9M25A per Q3 2026 10-Q Note 13 (filed 2026-10-29)."
            )
            set_cell(ws_rev, f"{col}{row_i}", v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
        # Projections H..L (FY26E anchors on FY25A col F; FY27E..30E anchor on prior col)
        for p_idx, col in enumerate(PROJ_COLS):
            prev_col = "F" if p_idx == 0 else PROJ_COLS[p_idx - 1]
            scen_col = SCEN_COLS[p_idx]
            scen_row = ACTIVE_START + scen_off
            set_cell(
                ws_rev, f"{col}{row_i}",
                f"={prev_col}{row_i}*(1+Scenarios!{scen_col}{scen_row})",
                font=FONT_LINK, num_format=FMT_CURR,
            )

    # Row 9: Total Consolidated Net Sales
    set_cell(ws_rev, "B9", "Total Consolidated Net Sales", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    for col in COLS:
        set_cell(ws_rev, f"{col}9", f"=SUM({col}6:{col}8)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)

    # YoY Growth % (Rows 11..14)
    set_cell(ws_rev, "B11", "NA Confectionery YoY Growth %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_rev, "B12", "NA Salty Snacks YoY Growth %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_rev, "B13", "International YoY Growth %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_rev, "B14", "Total Consolidated YoY Growth %", font=FONT_FORMULA_BOLD, align="left")
    for r_g, r_src in [(11, 6), (12, 7), (13, 8), (14, 9)]:
        set_cell(ws_rev, f"C{r_g}", "N/A", font=FONT_NOTE, align="right")
        for idx in range(1, len(COLS)):
            col = COLS[idx]
            prev = "F" if idx == 5 else ("F" if idx == 4 else COLS[idx - 1])
            # For LTM Q3 26A (idx 4), show vs FY25A
            fnt = FONT_FORMULA_BOLD if r_g == 14 else FONT_FORMULA_ITAL
            set_cell(ws_rev, f"{col}{r_g}", f"=IFERROR({col}{r_src}/{prev}{r_src}-1,0)", font=fnt, num_format=FMT_PCT)

    # Segment Mix % (Rows 16..18)
    for r_m, r_src, lbl in [
        (16, 6, "NA Confectionery % of Total"),
        (17, 7, "NA Salty Snacks % of Total"),
        (18, 8, "International % of Total"),
    ]:
        set_cell(ws_rev, f"B{r_m}", lbl, font=FONT_FORMULA_ITAL, align="left")
        for col in COLS:
            set_cell(ws_rev, f"{col}{r_m}", f"={col}{r_src}/{col}$9", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)

    # Section B: Geographic Net Sales (Rows 20..26)
    style_section_row(ws_rev, 20, "B. NET SALES BY GEOGRAPHY ($M) — PER 10-K / 10-Q NOTE 13", 12)
    style_header_row(ws_rev, 21, ["Geographic Region ($M)"] + PERIOD_HEADERS_FLOW, start_col=2)
    geo_us = [9121.166, 9752.314, 9771.343, 10251.643, 10754.113]
    geo_oth = [1298.128, 1412.678, 1430.920, 1440.933, 1503.891]
    set_cell(ws_rev, "B22", "United States", font=FONT_FORMULA, align="left")
    set_cell(ws_rev, "B23", "All Other Countries (Canada & International)", font=FONT_FORMULA, align="left")
    for idx in range(5):
        col = COLS[idx]
        src = "Source: FY2024/FY2025 10-K Note 13 & Q3 2026 10-Q Note 13."
        set_cell(ws_rev, f"{col}22", geo_us[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
        set_cell(ws_rev, f"{col}23", geo_oth[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
    # Forecast Geography: All Other Countries = International + Canada (~5.25% of NA Confectionery, matching historical ~$500M Canada share); US = Total - All Other
    for col in PROJ_COLS:
        set_cell(ws_rev, f"{col}23", f"={col}8+0.0525*{col}6", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_rev, f"{col}22", f"={col}9-{col}23", font=FONT_FORMULA, num_format=FMT_CURR)

    set_cell(ws_rev, "B24", "Total Geographic Net Sales", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_rev, "B25", "United States % of Total", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_rev, "B26", "Reconciliation Check (Geo - Segment = 0.00)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, align="left")
    for col in COLS:
        set_cell(ws_rev, f"{col}24", f"=SUM({col}22:{col}23)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_rev, f"{col}25", f"={col}22/{col}24", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)
        set_cell(ws_rev, f"{col}26", f"={col}24-{col}9", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR)

    # Section C: Historical Segment Income Memo (Rows 28..35)
    style_section_row(ws_rev, 28, "C. HISTORICAL SEGMENT OPERATING INCOME & MARGIN MEMO (10-K / 10-Q NOTE 13)", 12)
    style_header_row(ws_rev, 29, ["Segment Income ($M)"] + PERIOD_HEADERS_FLOW[:5] + ["", "", "", "", ""], start_col=2)
    seg_inc = {
        30: ("NA Confectionery Segment Income", [2811.066, 3117.044, 2945.688, 2493.732, 3169.803]),
        31: ("NA Salty Snacks Segment Income",  [159.935,  158.333,  199.390,  241.353,  219.541]),
        32: ("International Segment Income",    [107.927,  148.259,  111.519,  3.318,    -51.490]),
    }
    for row_i, (lbl, vals) in seg_inc.items():
        set_cell(ws_rev, f"B{row_i}", lbl, font=FONT_FORMULA, align="left")
        for idx, v in enumerate(vals):
            set_cell(ws_rev, f"{COLS[idx]}{row_i}", v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR,
                     comment="Source: FY2024/FY2025 10-K Note 13 & Q3 2026 10-Q Note 13.")
    set_cell(ws_rev, "B33", "Total Segment Income (Pre-Unallocated)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    for idx in range(5):
        col = COLS[idx]
        set_cell(ws_rev, f"{col}33", f"=SUM({col}30:{col}32)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    for r_m, r_i, r_s, lbl in [
        (34, 30, 6, "NA Confectionery Segment Margin %"),
        (35, 31, 7, "NA Salty Snacks Segment Margin %"),
        (36, 32, 8, "International Segment Margin %"),
    ]:
        set_cell(ws_rev, f"B{r_m}", lbl, font=FONT_FORMULA_ITAL, align="left")
        for idx in range(5):
            col = COLS[idx]
            set_cell(ws_rev, f"{col}{r_m}", f"={col}{r_i}/{col}{r_s}", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (US GAAP Primary + Non-GAAP Memo Below)
    # =========================================================================
    add_banner(
        ws_is, 12,
        "THE HERSHEY COMPANY (NYSE: HSY) — CONSOLIDATED INCOME STATEMENT (US GAAP PRIMARY)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions (except per-share) | D&A & SBC embedded in COGS/SM&A per US GAAP; Non-GAAP Memo explicitly reconciled below",
    )
    style_section_row(ws_is, 4, "US GAAP CONSOLIDATED STATEMENT OF INCOME ($M, EXCEPT PER SHARE)", 12)
    style_header_row(ws_is, 5, ["Line Item"] + PERIOD_HEADERS_FLOW, start_col=2)

    # Exact Row Map on Income Statement:
    # 6: Net Sales (green link to Revenue Model!9)
    # 7: YoY Revenue Growth %
    # 8: Cost of Sales
    # 9: Gross Profit
    # 10: Gross Margin %
    # 11: Selling, Marketing & Administrative Expense (SM&A)
    # 12: SM&A % of Revenue
    # 13: Business Realignment Costs
    # 14: Operating Profit (EBIT)
    # 15: Operating Margin (EBIT %)
    # 16: Interest Expense, net
    # 17: Other (Income) Expense, net
    # 18: Income Before Income Taxes (EBT)
    # 19: Provision for Income Taxes
    # 20: Effective Tax Rate %
    # 21: Net Income (US GAAP)
    # 22: Net Margin %
    # 23: Weighted-Average Diluted Shares (M)
    # 24: Diluted EPS (US GAAP, $/sh)
    # 25: Cash Dividends Paid per Common Share ($/sh)
    # 27: MEMO: GAAP EBITDA & NON-CASH EXPENSE BREAKDOWN
    # 28: Depreciation & Amortization (D&A, embedded in COGS/SM&A)
    # 29: EBITDA (GAAP EBIT + D&A, SBC Expensed)
    # 30: EBITDA Margin %
    # 31: Stock-Based Compensation (SBC, embedded in SM&A)
    # 32: Memo: Advertising & Consumer Marketing Expense
    # 33: Memo: Research & Development Expense
    # 35: NON-GAAP ADJUSTED RECONCILIATION MEMO (EXPLICITLY SEPARATED)
    # 36: Non-GAAP Adjusted Gross Profit
    # 37: Non-GAAP Adjusted Gross Margin %
    # 38: Non-GAAP Adjusted Operating Profit
    # 39: Non-GAAP Adjusted Operating Margin %
    # 40: Non-GAAP Adjusted Diluted EPS ($/sh)

    set_cell(ws_is, "B6", "Net Sales", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_is, "B7", "YoY Growth %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_is, "B8", "Cost of Sales", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B9", "Gross Profit", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_is, "B10", "Gross Margin %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_is, "B11", "Selling, Marketing & Administrative Expense (SM&A)", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B12", "SM&A % of Net Sales", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_is, "B13", "Business Realignment Costs", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B14", "Operating Profit (EBIT)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_is, "B15", "Operating Margin (EBIT %)", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_is, "B16", "Interest Expense, net", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B17", "Other (Income) Expense, net", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B18", "Income Before Income Taxes (EBT)", font=FONT_FORMULA_BOLD, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_is, "B19", "Provision for Income Taxes", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B20", "Effective Tax Rate %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_is, "B21", "Net Income", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_is, "B22", "Net Margin %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_is, "B23", "Weighted-Average Diluted Shares (M)", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B24", "Diluted EPS ($/share)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_is, "B25", "Dividends Paid per Common Share ($/sh)", font=FONT_FORMULA_ITAL, align="left")

    hist_cogs = [5920.509, 6167.176, 5901.375, 7769.885, 7116.121]
    hist_sma  = [2236.009, 2436.508, 2373.621, 2460.569, 2587.611]
    hist_real = [1.989,    0.441,    29.035,   20.594,   8.372]
    hist_int  = [137.557,  151.785,  165.655,  190.206,  196.531]
    hist_oth  = [206.159,  237.218,  258.641,  37.114,   30.859]
    hist_tax  = [272.254,  310.077,  252.697,  330.949,  524.909]
    hist_sh   = [206.575,  205.547,  203.487,  203.379,  201.692]
    hist_dps  = [3.874,    4.456,    5.480,    5.480,    5.700]

    for idx, col in enumerate(COLS):
        # Net Sales linked to Revenue Model
        set_cell(ws_is, f"{col}6", f"='Revenue Model'!{col}9", font=FONT_LINK_BOLD, num_format=FMT_CURR)
        if idx == 0:
            set_cell(ws_is, f"{col}7", "N/A", font=FONT_NOTE, align="right")
        else:
            prev = "F" if idx in (4, 5) else COLS[idx - 1]
            set_cell(ws_is, f"{col}7", f"={col}6/{prev}6-1", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)

        if idx < 5:
            src = (
                "Source: FY2024 10-K (filed 2025-02-18)." if idx == 0 else
                "Source: FY2025 10-K (filed 2026-02-17)." if idx in (1, 2, 3) else
                "Source: LTM Q3 2026 = FY25A + 9M26A - 9M25A per Q3 2026 10-Q (filed 2026-10-29)."
            )
            set_cell(ws_is, f"{col}8",  hist_cogs[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_is, f"{col}11", hist_sma[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_is, f"{col}13", hist_real[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_is, f"{col}16", hist_int[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_is, f"{col}17", hist_oth[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_is, f"{col}19", hist_tax[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_is, f"{col}23", hist_sh[idx],   font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES, comment=src)
            set_cell(ws_is, f"{col}25", hist_dps[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_EPS, comment=src)
        else:
            p_i = idx - 5  # 0..4
            sc = SCEN_COLS[p_i]
            prev_bs = "F" if p_i == 0 else PROJ_COLS[p_i - 1]
            # Cost of Sales = Revenue * (1 - Gross Margin)
            set_cell(ws_is, f"{col}8",  f"={col}6*(1-Scenarios!{sc}{ACTIVE_START+3})", font=FONT_LINK, num_format=FMT_CURR)
            # SM&A = Revenue * SM&A %
            set_cell(ws_is, f"{col}11", f"={col}6*Scenarios!{sc}{ACTIVE_START+4}", font=FONT_LINK, num_format=FMT_CURR)
            # Realignment
            set_cell(ws_is, f"{col}13", f"=Scenarios!{sc}{ACTIVE_START+5}", font=FONT_LINK, num_format=FMT_CURR)
            # Interest Expense, net (Non-circular: beginning gross debt * 4.25% weighted coupon - beginning cash * 3.50%)
            # Note: FY25A ending gross debt = $5,403.1M * 4.25% - $925.9M * 3.50% = $197.2M (~$200M guidance!)
            set_cell(
                ws_is, f"{col}16",
                f"=MAX(0,('Balance Sheet'!{prev_bs}33+'Balance Sheet'!{prev_bs}34+'Balance Sheet'!{prev_bs}36)*0.0425-'Balance Sheet'!{prev_bs}7*0.035)",
                font=FONT_LINK, num_format=FMT_CURR,
            )
            # Other expense, net ($8.0M per Q3 2026 guidance of $5M-$10M)
            set_cell(ws_is, f"{col}17", 8.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR,
                     comment="Source: Q3 2026 Earnings Release FY2026 guidance ($5M-$10M periodic pension/benefit costs) [ASSUMPTION].")
            # Taxes = MAX(0, EBT * Effective Tax Rate)
            set_cell(ws_is, f"{col}19", f"=MAX(0,{col}18*Scenarios!{sc}{ACTIVE_START+6})", font=FONT_LINK, num_format=FMT_CURR)
            # Diluted Shares roll-forward: Prior Shares - (Buybacks / Assumed Avg Buyback Price) + SBC dilution offset
            prev_sh_col = "F" if p_i == 0 else PROJ_COLS[p_i - 1]
            # Anchor FY26E diluted shares to ~201.6M (matching Q3 2026 10-Q Note 16 weighted avg 201.692M; 9M avg 202.711M -> FY26E ~202.0M)
            if p_i == 0:
                set_cell(ws_is, f"{col}23", 201.80, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES,
                         comment="[ASSUMPTION] FY2026E weighted-average diluted shares (9M26A=202.71M, Q3=201.69M after $439.4M buybacks).")
            else:
                set_cell(
                    ws_is, f"{col}23",
                    f"={prev_sh_col}23-('Cash Flow Statement'!{col}22*-1)/(WACC!$C$7*(1.03^{p_i}))+0.35",
                    font=FONT_LINK, num_format=FMT_SHARES,
                )
            # DPS growing at scenario dividend growth rate
            prev_dps_col = "F" if p_i == 0 else PROJ_COLS[p_i - 1]
            set_cell(ws_is, f"{col}25", f"={prev_dps_col}25*(1+Scenarios!{sc}{ACTIVE_START+15})", font=FONT_LINK, num_format=FMT_EPS)

        # Subtotals & Margins (Live Formulas every column!)
        set_cell(ws_is, f"{col}9",  f"={col}6-{col}8", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, f"{col}10", f"={col}9/{col}6", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)
        set_cell(ws_is, f"{col}12", f"={col}11/{col}6", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)
        set_cell(ws_is, f"{col}14", f"={col}9-{col}11-{col}13", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, f"{col}15", f"={col}14/{col}6", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)
        set_cell(ws_is, f"{col}18", f"={col}14-{col}16-{col}17", font=FONT_FORMULA_BOLD, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, f"{col}20", f"=IF({col}18>0,{col}19/{col}18,0)", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)
        set_cell(ws_is, f"{col}21", f"={col}18-{col}19", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_is, f"{col}22", f"={col}21/{col}6", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)
        set_cell(ws_is, f"{col}24", f"={col}21/{col}23", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_EPS, border=BORDER_TOTAL)

    # Memo Block: D&A, EBITDA, SBC, Advertising, R&D (Rows 27..33)
    style_section_row(ws_is, 27, "MEMO: GAAP EBITDA & NON-CASH OPERATING EXPENSE DISCLOSURE (SBC KEPT EXPENSED)", 12)
    set_cell(ws_is, "B28", "Depreciation & Amortization (D&A, embedded in COGS/SM&A)", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B29", "EBITDA (GAAP EBIT + D&A; SBC Expensed)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_is, "B30", "EBITDA Margin %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_is, "B31", "Stock-Based Compensation (SBC, embedded in SM&A)", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B32", "Memo: Advertising Expense (embedded in SM&A)", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_is, "B33", "Memo: Research & Development Expense (embedded in SM&A)", font=FONT_FORMULA_ITAL, align="left")

    hist_da  = [378.959, 419.815, 455.255, 503.701, 537.892]
    hist_sbc = [65.991,  81.021,  44.414,  65.460,  72.152]
    hist_adv = [542.0,   604.853, 600.094, 611.951, 665.0]
    hist_rd  = [48.0,    50.030,  55.798,  61.655,  64.0]
    for idx, col in enumerate(COLS):
        if idx < 5:
            set_cell(ws_is, f"{col}28", hist_da[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Source: SEC 10-K / Q3 2026 10-Q Cash Flow Statement.")
            set_cell(ws_is, f"{col}31", hist_sbc[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Source: SEC 10-K / Q3 2026 10-Q Cash Flow Statement.")
            set_cell(ws_is, f"{col}32", hist_adv[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Source: FY2025 10-K Note 1 (FY23-25 exact); FY22/LTM estimate [ASSUMPTION].")
            set_cell(ws_is, f"{col}33", hist_rd[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Source: FY2025 10-K Note 1 (FY23-25 exact); FY22/LTM estimate [ASSUMPTION].")
        else:
            sc = SCEN_COLS[idx - 5]
            set_cell(ws_is, f"{col}28", f"={col}6*Scenarios!{sc}{ACTIVE_START+7}", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_is, f"{col}31", f"={col}6*Scenarios!{sc}{ACTIVE_START+10}", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_is, f"{col}32", f"={col}6*0.056", font=FONT_FORMULA_ITAL, num_format=FMT_CURR)
            set_cell(ws_is, f"{col}33", f"={col}6*0.0053", font=FONT_FORMULA_ITAL, num_format=FMT_CURR)
        set_cell(ws_is, f"{col}29", f"={col}14+{col}28", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_is, f"{col}30", f"={col}29/{col}6", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)

    # Non-GAAP Memo Block (Rows 35..40 — strictly separated from GAAP!)
    style_section_row(ws_is, 35, "NON-GAAP ADJUSTED RECONCILIATION MEMO (EXCL. DERIVATIVE MTM, REALIGNMENT & M&A)", 12)
    set_cell(ws_is, "B36", "Derivative MTM Losses / (Gains) in COGS ($M)", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B37", "Non-GAAP Adjusted Gross Margin %", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_is, "B38", "Non-GAAP Adjusted Operating Profit ($M)", font=FONT_FORMULA, align="left")
    set_cell(ws_is, "B39", "Non-GAAP Adjusted Operating Margin %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_is, "B40", "Non-GAAP Adjusted Diluted EPS ($/sh)", font=FONT_FORMULA_BOLD, align="left")
    # Historical Non-GAAP exact per Q4 2025 8-K & Q3 2026 8-K
    ng_mtm = [78.182, 58.939, -460.437, 423.161, -150.846]
    ng_gm  = [0.439,  0.453,  0.433,    0.372,   0.407]
    ng_op  = [2375.0, 2678.0, 2595.253, 1970.465, 2533.297]
    ng_eps = [8.52,   9.59,   9.37,     6.31,    8.58]
    for idx, col in enumerate(COLS):
        if idx < 5:
            src_ng = "Source: Q4 FY2025 8-K (2026-02-05) & Q3 FY2026 8-K (2026-10-29) Non-GAAP reconciliations."
            set_cell(ws_is, f"{col}36", ng_mtm[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src_ng)
            set_cell(ws_is, f"{col}37", ng_gm[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment=src_ng)
            set_cell(ws_is, f"{col}38", ng_op[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src_ng)
            set_cell(ws_is, f"{col}39", f"={col}38/{col}6", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)
            set_cell(ws_is, f"{col}40", ng_eps[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_EPS, comment=src_ng)
        else:
            # Forward forecast assumes zero unforecastable MTM gains/losses; FY26E reflects $0.52/sh realignment + M&A integration gap per Q3 guidance
            set_cell(ws_is, f"{col}36", 0.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] Future commodity derivative MTM assumed zero.")
            set_cell(ws_is, f"{col}37", f"={col}10", font=FONT_FORMULA_BOLD, num_format=FMT_PCT)
            adj_add = 125.0 if idx == 5 else 0.0  # FY26E realignment + LesserEvil/Sour Strips integration costs
            set_cell(ws_is, f"{col}38", f"={col}14+{adj_add}", font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_is, f"{col}39", f"={col}38/{col}6", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)
            set_cell(ws_is, f"{col}40", f"={col}24+({adj_add}*(1-{col}20))/{col}23", font=FONT_FORMULA_BOLD, num_format=FMT_EPS)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Lock row coordinates before Cash Flow Statement!)
    # =========================================================================
    add_banner(
        ws_bs, 12,
        "THE HERSHEY COMPANY (NYSE: HSY) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2022A–Q3 2026A (SEC 10-K/10-Q) | Forecast FY2026E–FY2030E rolls from FY2025A",
    )
    style_section_row(ws_bs, 4, "ASSETS ($M)", 12)
    style_header_row(ws_bs, 5, ["Balance Sheet Line Item ($M)"] + PERIOD_HEADERS_BS, start_col=2)

    # Exact Row Map on Balance Sheet:
    # 7: Cash and Cash Equivalents
    # 8: Accounts Receivable - Trade, net
    # 9: Inventories
    # 10: Prepaid Expenses and Other Current Assets
    # 11: Total Current Assets
    # 13: Property, Plant & Equipment, net
    # 14: Goodwill
    # 15: Other Intangibles, net
    # 16: Other Non-Current Assets
    # 17: Deferred Income Taxes (Asset)
    # 18: Total Non-Current Assets
    # 19: TOTAL ASSETS
    # 22: LIABILITIES ($M) header
    # 24: Accounts Payable
    # 25: Accrued Liabilities
    # 26: Accrued Income Taxes
    # 27: Short-Term Debt
    # 28: Current Portion of Long-Term Debt
    # 29: Total Current Liabilities
    # 31: Long-Term Debt
    # 32: Other Long-Term Liabilities
    # 33: Deferred Income Taxes (Liability)  -- WAIT let's keep Debt rows ultra-clean!
    # Let's check exact row numbers referenced earlier in IS row 16!
    # In IS row 16 we wrote: 'Balance Sheet'!{prev_bs}33 + 34 + 36 -> let's align BS rows cleanly or update IS row 16!
    # Better: assign exact constants for EVERY BS row and update IS row 16 cleanly using those constants!

    BS_CASH = 7
    BS_AR = 8
    BS_INV = 9
    BS_PREPAID = 10
    BS_TOT_CA = 11
    BS_PPE = 13
    BS_GW = 14
    BS_INTANG = 15
    BS_OTH_NCA = 16
    BS_DTA = 17
    BS_TOT_NCA = 18
    BS_TOT_A = 19

    BS_AP = 23
    BS_ACCR = 24
    BS_ACCR_TAX = 25
    BS_ST_DEBT = 26
    BS_CURR_LTD = 27
    BS_TOT_CL = 28
    BS_LT_DEBT = 30
    BS_OTH_LTL = 31
    BS_DTL = 32
    BS_TOT_L = 33

    BS_PREF = 36
    BS_COMM = 37
    BS_CLASSB = 38
    BS_APIC = 39
    BS_RE = 40
    BS_TREAS = 41
    BS_AOCI = 42
    BS_TOT_EQ = 43
    BS_TOT_LE = 44
    BS_CHECK = 46

    # Fix IS row 16 interest formula to point to exact BS_ST_DEBT (26), BS_CURR_LTD (27), BS_LT_DEBT (30), BS_CASH (7)!
    for p_i, col in enumerate(PROJ_COLS):
        prev_bs = "F" if p_i == 0 else PROJ_COLS[p_i - 1]
        ws_is[f"{col}16"].value = (
            f"=MAX(0,('Balance Sheet'!{prev_bs}{BS_ST_DEBT}+'Balance Sheet'!{prev_bs}{BS_CURR_LTD}"
            f"+'Balance Sheet'!{prev_bs}{BS_LT_DEBT})*0.0425-'Balance Sheet'!{prev_bs}{BS_CASH}*0.035)"
        )

    bs_hist = {
        BS_CASH:     ("Cash and Cash Equivalents",       [463.889, 401.902, 730.746, 925.859, 676.688]),
        BS_AR:       ("Accounts Receivable, net",        [711.203, 823.617, 800.402, 729.547, 1113.419]),
        BS_INV:      ("Inventories",                     [1173.119, 1340.996, 1254.094, 1429.254, 1608.756]),
        BS_PREPAID:  ("Prepaid Expenses and Other",      [272.195, 345.588, 974.215, 504.239, 463.592]),
        BS_PPE:      ("Property, Plant & Equipment, net",[2769.702, 3309.678, 3458.853, 3529.608, 3496.716]),
        BS_GW:       ("Goodwill",                        [2606.956, 2696.050, 2705.753, 2996.005, 2985.813]),
        BS_INTANG:   ("Other Intangibles, net",          [1966.269, 1879.229, 1873.866, 2475.698, 2422.394]),
        BS_OTH_NCA:  ("Other Non-Current Assets",        [944.989, 1061.427, 1111.867, 1123.285, 1098.092]),
        BS_DTA:      ("Deferred Income Taxes (Asset)",   [40.498,  44.454,  37.065,  27.802,  27.357]),
        BS_AP:       ("Accounts Payable",                [970.558, 1086.183, 1159.177, 1255.701, 1414.863]),
        BS_ACCR:     ("Accrued Liabilities",             [832.518, 867.815, 807.341, 970.597, 1049.633]),
        BS_ACCR_TAX: ("Accrued Income Taxes",            [6.710,   29.457,  51.036,  63.725,  20.469]),
        BS_ST_DEBT:  ("Short-Term Debt",                 [693.790, 719.839, 1306.976, 218.546, 436.012]),
        BS_CURR_LTD: ("Current Portion of Long-Term Debt",[753.578, 305.058, 604.965, 503.327, 197.843]),
        BS_LT_DEBT:  ("Long-Term Debt",                  [3343.977, 3789.132, 3190.210, 4681.194, 4492.634]),
        BS_OTH_LTL:  ("Other Long-Term Liabilities",     [719.742, 660.673, 688.259, 731.917, 626.345]),
        BS_DTL:      ("Deferred Income Taxes (Liability)",[328.403, 345.698, 424.243, 679.540, 779.312]),
        BS_PREF:     ("Preferred Stock",                 [0.0,     0.0,     0.0,     0.0,     0.0]),
        BS_COMM:     ("Common Stock",                    [163.439, 166.939, 166.939, 166.939, 166.939]),
        BS_CLASSB:   ("Class B Common Stock",            [58.114,  54.614,  54.614,  54.614,  54.614]),
        BS_APIC:     ("Additional Paid-In Capital",      [1296.572, 1345.580, 1377.226, 1426.651, 1461.186]),
        BS_RE:       ("Retained Earnings",               [3589.781, 4562.263, 5698.316, 5495.449, 6109.635]),
        BS_TREAS:    ("Treasury Stock, at cost",         [-1556.029, -1800.232, -2278.551, -2259.553, -2687.363]),
        BS_AOCI:     ("Accumulated Other Comprehensive Loss", [-252.333, -230.078, -303.890, -247.350, -229.295]),
    }

    style_section_row(ws_bs, 21, "LIABILITIES ($M)", 12)
    style_section_row(ws_bs, 35, "STOCKHOLDERS' EQUITY ($M)", 12)

    for r_i, (lbl, vals) in bs_hist.items():
        set_cell(ws_bs, f"B{r_i}", lbl, font=FONT_FORMULA, align="left")
        for idx, v in enumerate(vals):
            src = (
                "Source: SEC XBRL / FY2024 10-K." if idx in (0, 1) else
                "Source: FY2025 10-K (filed 2026-02-17)." if idx in (2, 3) else
                "Source: Q3 FY2026 10-Q (as of Sep 27, 2026; filed 2026-10-29)."
            )
            set_cell(ws_bs, f"{COLS[idx]}{r_i}", v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)

    # Forecast Balance Sheet Roll-Forwards (FY2026E..FY2030E rolling from FY2025A col F!)
    # Note: CF Cash row will be CF_END_CASH = 28; CF CapEx = 15; CF Debt Net = 19; CF Divs = 21; CF Buybacks = 22
    CF_NI = 6
    CF_DA = 7
    CF_SBC = 8
    CF_OTH_NONCASH = 9
    CF_DAR = 10
    CF_DINV = 11
    CF_DPREP = 12
    CF_DAP = 13
    CF_DACCR = 14
    CF_OTH_WC = 15
    CF_CFO = 16
    CF_CAPEX = 18
    CF_ACQ = 19
    CF_CFI = 20
    CF_DEBT_NET = 22
    CF_DIVS = 23
    CF_BUYBACK = 24
    CF_OTH_FIN = 25
    CF_CFF = 26
    CF_FX = 27
    CF_NET_CHG = 28
    CF_BEG_CASH = 29
    CF_END_CASH = 30

    # Fix IS row 23 buyback link to exact CF_BUYBACK (24)!
    for p_i in range(1, len(PROJ_COLS)):
        col = PROJ_COLS[p_i]
        prev_sh_col = PROJ_COLS[p_i - 1]
        ws_is[f"{col}23"].value = (
            f"={prev_sh_col}23-('Cash Flow Statement'!{col}{CF_BUYBACK}*-1)/(WACC!$C$7*(1.03^{p_i}))+0.35"
        )

    for p_i, col in enumerate(PROJ_COLS):
        prev = "F" if p_i == 0 else PROJ_COLS[p_i - 1]
        sc = SCEN_COLS[p_i]
        # Cash links to Cash Flow Statement Ending Cash
        set_cell(ws_bs, f"{col}{BS_CASH}", f"='Cash Flow Statement'!{col}{CF_END_CASH}", font=FONT_LINK, num_format=FMT_CURR)
        # Working Capital Assets
        set_cell(ws_bs, f"{col}{BS_AR}", f"='Income Statement'!{col}6*Scenarios!{sc}{ACTIVE_START+11}/365", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_INV}", f"='Income Statement'!{col}8*Scenarios!{sc}{ACTIVE_START+12}/365", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_PREPAID}", f"={prev}{BS_PREPAID}", font=FONT_FORMULA, num_format=FMT_CURR)
        # PP&E = Prior PP&E + CapEx - (Total D&A - Intangible Amort)
        set_cell(
            ws_bs, f"{col}{BS_PPE}",
            f"={prev}{BS_PPE}-'Cash Flow Statement'!{col}{CF_CAPEX}-('Income Statement'!{col}28-Scenarios!{sc}{ACTIVE_START+9})",
            font=FONT_LINK, num_format=FMT_CURR,
        )
        # Goodwill flat; Intangibles amortize per 10-K Note 3
        set_cell(ws_bs, f"{col}{BS_GW}", f"={prev}{BS_GW}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_INTANG}", f"=MAX(0,{prev}{BS_INTANG}-Scenarios!{sc}{ACTIVE_START+9})", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_OTH_NCA}", f"={prev}{BS_OTH_NCA}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_DTA}", f"={prev}{BS_DTA}", font=FONT_FORMULA, num_format=FMT_CURR)

        # Working Capital Liabilities
        set_cell(ws_bs, f"{col}{BS_AP}", f"='Income Statement'!{col}8*Scenarios!{sc}{ACTIVE_START+13}/365", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_ACCR}", f"='Income Statement'!{col}6*0.082", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_ACCR_TAX}", f"={prev}{BS_ACCR_TAX}", font=FONT_FORMULA, num_format=FMT_CURR)

        # Debt Schedule (Roll forward from FY25A; Net Debt Issuance/Repayment adjusts LT Debt & ST Debt cleanly)
        # ST Debt held at $250M operational CP; Current LT Debt scheduled maturities ($197.8M FY26E, $500M FY27E, $300M FY28E, $500M FY29E, $350M FY30E)
        curr_ltd_sched = [197.8, 500.0, 300.0, 500.0, 350.0][p_i]
        set_cell(ws_bs, f"{col}{BS_ST_DEBT}", 250.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR,
                 comment="[ASSUMPTION] Normalized short-term commercial paper / foreign bank lines.")
        set_cell(ws_bs, f"{col}{BS_CURR_LTD}", curr_ltd_sched, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR,
                 comment="Source: Q3 FY2026 10-Q Note 4 scheduled senior note maturities.")
        # Long-Term Debt absorbs exact total debt roll-forward: Total Debt = Prior Total Debt + Net Debt Flow (CF_DEBT_NET)
        set_cell(
            ws_bs, f"{col}{BS_LT_DEBT}",
            f"=({prev}{BS_ST_DEBT}+{prev}{BS_CURR_LTD}+{prev}{BS_LT_DEBT})+'Cash Flow Statement'!{col}{CF_DEBT_NET}-{col}{BS_ST_DEBT}-{col}{BS_CURR_LTD}",
            font=FONT_LINK, num_format=FMT_CURR,
        )
        set_cell(ws_bs, f"{col}{BS_OTH_LTL}", f"={prev}{BS_OTH_LTL}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_DTL}", f"={prev}{BS_DTL}", font=FONT_FORMULA, num_format=FMT_CURR)

        # Stockholders' Equity Roll-Forward
        set_cell(ws_bs, f"{col}{BS_PREF}", 0.0, font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_COMM}", f"={prev}{BS_COMM}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_CLASSB}", f"={prev}{BS_CLASSB}", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_APIC}", f"={prev}{BS_APIC}+'Income Statement'!{col}31", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_RE}", f"={prev}{BS_RE}+'Income Statement'!{col}21+'Cash Flow Statement'!{col}{CF_DIVS}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_TREAS}", f"={prev}{BS_TREAS}+'Cash Flow Statement'!{col}{CF_BUYBACK}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}{BS_AOCI}", f"={prev}{BS_AOCI}", font=FONT_FORMULA, num_format=FMT_CURR)

    # Balance Sheet Subtotals, Totals & Mandatory Balance Check
    set_cell(ws_bs, f"B{BS_TOT_CA}", "Total Current Assets", font=FONT_FORMULA_BOLD, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_bs, f"B{BS_TOT_NCA}", "Total Non-Current Assets", font=FONT_FORMULA_BOLD, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_bs, f"B{BS_TOT_A}", "Total Assets", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_bs, f"B{BS_TOT_CL}", "Total Current Liabilities", font=FONT_FORMULA_BOLD, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_bs, f"B{BS_TOT_L}", "Total Liabilities", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_bs, f"B{BS_TOT_EQ}", "Total Stockholders' Equity", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_bs, f"B{BS_TOT_LE}", "Total Liabilities and Stockholders' Equity", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_bs, f"B{BS_CHECK}", "Balance Sheet Check (Assets - L&E = 0.00)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_BOX, align="left")

    # Credit & Leverage Memo Rows (48..52)
    style_section_row(ws_bs, 48, "CREDIT & LEVERAGE METRICS MEMO", 12)
    set_cell(ws_bs, "B49", "Total Gross Debt ($M)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_bs, "B50", "Net Debt ($M)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_bs, "B51", "Total Gross Debt / EBITDA (x)", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_bs, "B52", "Net Debt / EBITDA (x)", font=FONT_FORMULA_ITAL, align="left")

    for col in COLS:
        set_cell(ws_bs, f"{col}{BS_TOT_CA}", f"=SUM({col}{BS_CASH}:{col}{BS_PREPAID})", font=FONT_FORMULA_BOLD, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, f"{col}{BS_TOT_NCA}", f"=SUM({col}{BS_PPE}:{col}{BS_DTA})", font=FONT_FORMULA_BOLD, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, f"{col}{BS_TOT_A}", f"={col}{BS_TOT_CA}+{col}{BS_TOT_NCA}", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_bs, f"{col}{BS_TOT_CL}", f"=SUM({col}{BS_AP}:{col}{BS_CURR_LTD})", font=FONT_FORMULA_BOLD, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, f"{col}{BS_TOT_L}", f"={col}{BS_TOT_CL}+SUM({col}{BS_LT_DEBT}:{col}{BS_DTL})", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, f"{col}{BS_TOT_EQ}", f"=SUM({col}{BS_PREF}:{col}{BS_AOCI})", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, f"{col}{BS_TOT_LE}", f"={col}{BS_TOT_L}+{col}{BS_TOT_EQ}", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
        set_cell(ws_bs, f"{col}{BS_CHECK}", f"={col}{BS_TOT_A}-{col}{BS_TOT_LE}", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_BOX)

        set_cell(ws_bs, f"{col}49", f"={col}{BS_ST_DEBT}+{col}{BS_CURR_LTD}+{col}{BS_LT_DEBT}", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}50", f"={col}49-{col}{BS_CASH}", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
        set_cell(ws_bs, f"{col}51", f"={col}49/'Income Statement'!{col}29", font=FONT_LINK, num_format=FMT_MULT)
        set_cell(ws_bs, f"{col}52", f"={col}50/'Income Statement'!{col}29", font=FONT_LINK, num_format=FMT_MULT)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT
    # =========================================================================
    add_banner(
        ws_cf, 12,
        "THE HERSHEY COMPANY (NYSE: HSY) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2022A–LTM Q3 2026A | Forecast FY2026E–FY2030E rolls from FY2025A Ending Cash",
    )
    style_section_row(ws_cf, 4, "OPERATING, INVESTING & FINANCING CASH FLOWS ($M)", 12)
    style_header_row(ws_cf, 5, ["Cash Flow Line Item ($M)"] + PERIOD_HEADERS_FLOW, start_col=2)

    cf_labels = {
        CF_NI: "Net Income",
        CF_DA: "Depreciation & Amortization",
        CF_SBC: "Stock-Based Compensation",
        CF_OTH_NONCASH: "Deferred Taxes, Unrealized Derivatives & Other Non-Cash",
        CF_DAR: "Change in Accounts Receivable",
        CF_DINV: "Change in Inventories",
        CF_DPREP: "Change in Prepaid Expenses & Other",
        CF_DAP: "Change in Accounts Payable",
        CF_DACCR: "Change in Accrued Liabilities",
        CF_OTH_WC: "Other Working Capital & Operating Changes",
        CF_CFO: "Cash from Operating Activities (CFO)",
        CF_CAPEX: "Capital Expenditures (incl. Software)",
        CF_ACQ: "Acquisitions, Tax Credit Investments & Other Investing",
        CF_CFI: "Cash from Investing Activities (CFI)",
        CF_DEBT_NET: "Net Debt Issuance / (Repayment) & Min-Cash Sweep",
        CF_DIVS: "Cash Dividends Paid",
        CF_BUYBACK: "Share Repurchases (Treasury Stock)",
        CF_OTH_FIN: "Stock Option Exercises, Tax Withholding & Other Financing",
        CF_CFF: "Cash from Financing Activities (CFF)",
        CF_FX: "Effect of FX on Cash",
        CF_NET_CHG: "Net Change in Cash and Cash Equivalents",
        CF_BEG_CASH: "Beginning Cash and Cash Equivalents",
        CF_END_CASH: "Ending Cash and Cash Equivalents",
    }
    for r_i, lbl in cf_labels.items():
        bold = r_i in (CF_CFO, CF_CFI, CF_CFF, CF_NET_CHG, CF_END_CASH)
        fill = TOTAL_FILL if r_i in (CF_CFO, CF_CFI, CF_CFF, CF_END_CASH) else None
        bdr = BORDER_TOTAL if r_i == CF_END_CASH else (BORDER_SUBTOTAL if bold else BORDER_DATA)
        set_cell(ws_cf, f"B{r_i}", lbl, font=FONT_FORMULA_BOLD if bold else FONT_FORMULA, fill=fill, border=bdr, align="left")

    # Historicals exact (FY22A, FY23A, FY24A, FY25A, LTM Q3 26A)
    # Note: In 10-K/10-Q, AP & Accrued are combined on CF statement; put combined in CF_DAP and 0 in CF_DACCR for historicals so CFO sums identically!
    cf_hist_oth_nc = [345.993, 330.004, -120.650, 784.851, 319.149]
    cf_hist_dar    = [-38.165, -102.080, 4.456,   98.968,  -129.789]
    cf_hist_dinv   = [-186.963,-157.153, 68.831,  -133.320, 128.450]
    cf_hist_dprep  = [-14.507, -22.444,  -89.809, -153.534, 111.887]
    cf_hist_dap    = [216.479, 50.234,   28.901,  163.495, -149.861]
    cf_hist_daccr  = [0.0,     0.0,      0.0,     0.0,     0.0]
    cf_hist_othwc  = [-84.767, -137.994, -81.041, 64.487,  -118.125]
    cf_hist_capex  = [-519.481,-771.109, -605.942,-454.622,-443.071]
    cf_hist_acq    = [-267.895,-427.567, -354.372,-824.095,-747.535]
    cf_hist_debt   = [-250.374, 14.727,  300.647, 279.421, -281.471]
    cf_hist_divs   = [-775.030,-889.071, -1084.802,-1085.296,-1130.565]
    cf_hist_buyb   = [-388.964,-264.913, -494.191, 0.0,    -439.354]
    cf_hist_othfin = [-1.357,  -8.994,   -18.155, 2.518,   -16.339]
    cf_hist_fx     = [9.887,   -38.250,  54.063,  -0.180,  6.650]
    cf_hist_beg    = [329.266, 463.889,  401.902, 730.746, 1163.017]

    # Memo rows on CF:
    # 32: Free Cash Flow (Levered: CFO + CapEx)
    # 33: FCF Margin %
    # 34: Working Capital Cash Flow (Sum of ΔWC)
    # 35: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 37: Minimum Cash Target Input ($M) = 500.0
    set_cell(ws_cf, "B32", "Levered Free Cash Flow (CFO - CapEx)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_cf, "B33", "Levered FCF Margin %", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_cf, "B34", "Total Working Capital Cash Flow (ΔNWC)", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_cf, "B35", "Cash Tie-Out Check (CF End Cash - BS Cash = 0.00)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_BOX, align="left")
    set_cell(ws_cf, "B37", "Minimum Cash Balance Floor ($M)", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_cf, "C37", 500.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="[ASSUMPTION] Minimum operational cash target for revolver sweep.")

    for idx, col in enumerate(COLS):
        # NI, D&A, SBC linked to IS
        set_cell(ws_cf, f"{col}{CF_NI}", f"='Income Statement'!{col}21", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, f"{col}{CF_DA}", f"='Income Statement'!{col}28", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_cf, f"{col}{CF_SBC}", f"='Income Statement'!{col}31", font=FONT_LINK, num_format=FMT_CURR)

        if idx < 5:
            src = "Source: FY2024/FY2025 10-K & Q3 2026 10-Q Cash Flow Statements."
            set_cell(ws_cf, f"{col}{CF_OTH_NONCASH}", cf_hist_oth_nc[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_DAR}",         cf_hist_dar[idx],    font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_DINV}",        cf_hist_dinv[idx],   font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_DPREP}",       cf_hist_dprep[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_DAP}",         cf_hist_dap[idx],    font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_DACCR}",       cf_hist_daccr[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_OTH_WC}",      cf_hist_othwc[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_CAPEX}",       cf_hist_capex[idx],  font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_ACQ}",         cf_hist_acq[idx],    font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_DEBT_NET}",    cf_hist_debt[idx],   font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_DIVS}",        cf_hist_divs[idx],   font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_BUYBACK}",     cf_hist_buyb[idx],   font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_OTH_FIN}",     cf_hist_othfin[idx], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_FX}",          cf_hist_fx[idx],     font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
            set_cell(ws_cf, f"{col}{CF_BEG_CASH}",    cf_hist_beg[idx],    font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment=src)
        else:
            p_i = idx - 5
            prev = "F" if p_i == 0 else PROJ_COLS[p_i - 1]
            sc = SCEN_COLS[p_i]
            set_cell(ws_cf, f"{col}{CF_OTH_NONCASH}", 0.0, font=FONT_FORMULA, num_format=FMT_CURR)
            # Working Capital deltas linked directly to Balance Sheet!
            set_cell(ws_cf, f"{col}{CF_DAR}",   f"=-('Balance Sheet'!{col}{BS_AR}-'Balance Sheet'!{prev}{BS_AR})", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_cf, f"{col}{CF_DINV}",  f"=-('Balance Sheet'!{col}{BS_INV}-'Balance Sheet'!{prev}{BS_INV})", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_cf, f"{col}{CF_DPREP}", f"=-('Balance Sheet'!{col}{BS_PREPAID}-'Balance Sheet'!{prev}{BS_PREPAID})", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_cf, f"{col}{CF_DAP}",   f"=('Balance Sheet'!{col}{BS_AP}-'Balance Sheet'!{prev}{BS_AP})", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_cf, f"{col}{CF_DACCR}", f"=('Balance Sheet'!{col}{BS_ACCR}-'Balance Sheet'!{prev}{BS_ACCR})", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_cf, f"{col}{CF_OTH_WC}", 0.0, font=FONT_FORMULA, num_format=FMT_CURR)
            # CapEx = -Revenue * CapEx %
            set_cell(ws_cf, f"{col}{CF_CAPEX}", f"=-'Income Statement'!{col}6*Scenarios!{sc}{ACTIVE_START+8}", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_cf, f"{col}{CF_ACQ}",   0.0, font=FONT_FORMULA, num_format=FMT_CURR)
            # Dividends Paid = -(DPS * Diluted Shares * 0.972 blended Class B 10% lower dividend ratio)
            set_cell(ws_cf, f"{col}{CF_DIVS}", f"=-'Income Statement'!{col}25*'Income Statement'!{col}23*0.972", font=FONT_LINK, num_format=FMT_CURR)
            # Share Repurchases from Scenarios
            set_cell(ws_cf, f"{col}{CF_BUYBACK}", f"=-Scenarios!{sc}{ACTIVE_START+14}", font=FONT_LINK, num_format=FMT_CURR)
            set_cell(ws_cf, f"{col}{CF_OTH_FIN}", 0.0, font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_cf, f"{col}{CF_FX}",      0.0, font=FONT_FORMULA, num_format=FMT_CURR)
            set_cell(ws_cf, f"{col}{CF_BEG_CASH}", f"={prev}{CF_END_CASH}", font=FONT_FORMULA, num_format=FMT_CURR)
            # Debt Issuance / Repayment with Minimum Cash Floor Sweep (keeps Cash >= $500M and pays down modest excess debt if desired)
            # Planned debt paydown = -$150M/yr when cash before debt > MinCash + $150M; else borrow shortfall to keep Cash >= $500M!
            set_cell(
                ws_cf, f"{col}{CF_DEBT_NET}",
                f"=IF({col}{CF_BEG_CASH}+{col}{CF_CFO}+{col}{CF_CFI}+{col}{CF_DIVS}+{col}{CF_BUYBACK}<$C$37,"
                f"$C$37-({col}{CF_BEG_CASH}+{col}{CF_CFO}+{col}{CF_CFI}+{col}{CF_DIVS}+{col}{CF_BUYBACK}),"
                f"-MIN(150,MAX(0,{col}{CF_BEG_CASH}+{col}{CF_CFO}+{col}{CF_CFI}+{col}{CF_DIVS}+{col}{CF_BUYBACK}-$C$37)))",
                font=FONT_FORMULA, num_format=FMT_CURR,
            )

        # Subtotals (Live formulas every column!)
        set_cell(ws_cf, f"{col}{CF_CFO}", f"=SUM({col}{CF_NI}:{col}{CF_OTH_WC})", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, f"{col}{CF_CFI}", f"=SUM({col}{CF_CAPEX}:{col}{CF_ACQ})", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, f"{col}{CF_CFF}", f"=SUM({col}{CF_DEBT_NET}:{col}{CF_OTH_FIN})", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, f"{col}{CF_NET_CHG}", f"={col}{CF_CFO}+{col}{CF_CFI}+{col}{CF_CFF}+{col}{CF_FX}", font=FONT_FORMULA_BOLD, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, f"{col}{CF_END_CASH}", f"={col}{CF_BEG_CASH}+{col}{CF_NET_CHG}", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)

        set_cell(ws_cf, f"{col}32", f"={col}{CF_CFO}+{col}{CF_CAPEX}", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, f"{col}33", f"={col}32/'Income Statement'!{col}6", font=FONT_LINK, num_format=FMT_PCT)
        set_cell(ws_cf, f"{col}34", f"=SUM({col}{CF_DAR}:{col}{CF_OTH_WC})", font=FONT_FORMULA_ITAL, num_format=FMT_CURR)
        set_cell(ws_cf, f"{col}35", f"={col}{CF_END_CASH}-'Balance Sheet'!{col}{BS_CASH}", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_BOX)

    # =========================================================================
    # TAB 6: WACC (Gross-Cap E + D + P, ^TNX Rf + Blume Beta + 5.0% ERP + IG Kd)
    # =========================================================================
    add_banner(
        ws_wacc, 6,
        "THE HERSHEY COMPANY (NYSE: HSY) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P) | Market Close: 2026-11-27 | USD Millions",
    )
    style_section_row(ws_wacc, 4, "1. MARKET DATA & ENTERPRISE VALUE BRIDGE (AS OF 2026-11-27)", 6)
    style_header_row(ws_wacc, 5, ["Input / Metric", "Value", "Units", "Source / Methodology", ""], start_col=2)

    # Exact Row Map on WACC:
    # 6: Valuation As-Of Date (Val_AsOfDate)
    # 7: Current Share Price (Val_CurrentPrice)
    # 8: Basic Common + Class B Shares Outstanding (M)
    # 9: Dilutive Unvested RSUs / PSUs (M)
    # 10: Stock Options Outstanding (M)
    # 11: Option Weighted-Average Exercise Price ($)
    # 12: TSM Net Option Dilution (M)
    # 13: Fully Diluted Shares Outstanding (Val_DilutedShares)
    # 14: Equity Market Capitalization (E) (Val_MarketCap)
    # 15: Total Gross Debt (D) (Val_GrossDebt)
    # 16: Preferred Stock (P) (Val_Preferred)
    # 17: Non-Controlling Interest (NCI) (Val_NCI)
    # 18: Less: Cash & Short-Term Investments (Val_CashAndSTInv)
    # 19: Current Enterprise Value (Val_CurrentEV)
    # 21: 2. COST OF EQUITY (CAPM)
    # 22: Risk-Free Rate (10Y UST ^TNX) (Val_RiskFreeRate)
    # 23: Raw 5-Year Monthly Beta (HSY vs. S&P 500)
    # 24: Blume-Adjusted Equity Beta ((2/3)*Raw + (1/3)*1.0)
    # 25: Equity Risk Premium (ERP)
    # 26: Cost of Equity (Ke)
    # 28: 3. COST OF DEBT & PREFERRED STOCK
    # 29: Investment-Grade Credit Spread (Moody's A1 / S&P A)
    # 30: Pre-Tax Cost of Debt (Kd)
    # 31: Marginal Corporate Tax Rate
    # 32: After-Tax Cost of Debt (Kd * (1 - t))
    # 33: Cost of Preferred Stock (Kp)
    # 35: 4. GROSS-CAPITALIZATION WEIGHTS & WACC OUTPUT
    # 36: Total Gross Capitalization (E + D + P)
    # 37: Equity Weight (E / (E + D + P))
    # 38: Debt Weight (D / (E + D + P))
    # 39: Preferred Weight (P / (E + D + P))
    # 40: Capital Weights Sum Check (= 100.00%)
    # 41: WEIGHTED AVERAGE COST OF CAPITAL (WACC)  --> Named DCF_WACC!

    set_cell(ws_wacc, "B6", "Market Close / Valuation Date", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C6", "2026-11-27", font=FONT_INPUT, fill=INPUT_FILL, align="right", comment="Source: Friday market close prior to 2026-11-30 report date.")
    set_cell(ws_wacc, "D6", "ISO Date", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E6", "Latest completed NYSE trading session close", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B7", "Current Share Price (NYSE: HSY)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_wacc, "C7", 182.77, font=FONT_INPUT_BOLD, fill=INPUT_FILL, num_format=FMT_PRICE, comment="Source: Yahoo Finance HSY closing price on 2026-11-27 ($182.77).")
    set_cell(ws_wacc, "D7", "$/share", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E7", "Yahoo Finance close 2026-11-27 (52W: $156.16–$239.48)", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B8", "Combined Basic Shares (Common 146.37M + Class B 54.61M)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C8", 200.980389, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES, comment="Source: Q3 FY2026 10-Q Cover Page (as of Oct 26, 2026): 146,366,875 Common + 54,613,514 Class B.")
    set_cell(ws_wacc, "D8", "Millions", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E8", "Q3 FY2026 10-Q cover (Oct 26, 2026)", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B9", "Dilutive Unvested PSUs / RSUs ($0 Strike)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C9", 0.469, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES, comment="Source: Q3 FY2026 10-Q Note 16 (469 thousand dilutive PSUs/RSUs).")
    set_cell(ws_wacc, "D9", "Millions", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E9", "Q3 FY2026 10-Q Note 16 (EPS denominator)", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B10", "Employee Stock Options Outstanding", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C10", 0.368560, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_SHARES, comment="Source: FY2025 10-K Note 11 (368,560 options outstanding at WAEP $110.30).")
    set_cell(ws_wacc, "D10", "Millions", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E10", "FY2025 10-K Note 11", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B11", "Option Weighted-Average Exercise Price", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C11", 110.30, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PRICE, comment="Source: FY2025 10-K Note 11 ($110.30 WAEP).")
    set_cell(ws_wacc, "D11", "$/share", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E11", "FY2025 10-K Note 11", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B12", "Treasury Stock Method (TSM) Net Option Dilution", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C12", "=IF(C7>C11,C10-(C10*C11/C7),0)", font=FONT_FORMULA, num_format=FMT_SHARES)
    set_cell(ws_wacc, "D12", "Millions", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E12", "Live TSM formula: IF(Price>Strike, Opts*(1-Strike/Price), 0)", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B13", "Fully Diluted Shares Outstanding (TSM)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_wacc, "C13", "=C8+C9+C12", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_SHARES, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, "D13", "Millions", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E13", "Matches Q3 FY2026 weighted-avg diluted shares (201.69M)", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B14", "Equity Market Capitalization (E)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_wacc, "C14", "=C7*C13", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
    set_cell(ws_wacc, "D14", "$M", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E14", "Current Price x Fully Diluted Shares", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B15", "Total Gross Debt (D) — excl. ASC 842 Operating Leases", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C15", f"='Balance Sheet'!G{BS_ST_DEBT}+'Balance Sheet'!G{BS_CURR_LTD}+'Balance Sheet'!G{BS_LT_DEBT}", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_wacc, "D15", "$M", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E15", "Q3 FY2026 10-Q BS: ST $436.0M + Curr LT $197.8M + LT $4,492.6M (incl. $75.6M finance leases)", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B16", "Preferred Stock (P)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C16", f"='Balance Sheet'!G{BS_PREF}", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_wacc, "D16", "$M", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E16", "Q3 FY2026 10-Q BS: None issued", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B17", "Non-Controlling Interest (NCI)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C17", 0.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_CURR, comment="Source: Q3 FY2026 10-Q BS ($0 NCI).")
    set_cell(ws_wacc, "D17", "$M", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E17", "Q3 FY2026 10-Q BS: None", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B18", "Less: Cash and Cash Equivalents", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C18", f"='Balance Sheet'!G{BS_CASH}", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_wacc, "D18", "$M", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E18", "Q3 FY2026 10-Q BS (Sep 27, 2026)", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B19", "Current Enterprise Value (EV)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_wacc, "C19", "=C14+C15+C16+C17-C18", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)
    set_cell(ws_wacc, "D19", "$M", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E19", "Market Cap + Gross Debt + Pref + NCI - Cash", font=FONT_NOTE, align="left")

    # Section 2: Cost of Equity
    style_section_row(ws_wacc, 21, "2. COST OF EQUITY (CAPM WITH BLUME-ADJUSTED BETA)", 6)
    set_cell(ws_wacc, "B22", "Risk-Free Rate (10-Year US Treasury, ^TNX)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C22", 0.04936, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="Source: Yahoo Finance ^TNX closing yield on 2026-11-27 (4.936%).")
    set_cell(ws_wacc, "D22", "%", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E22", "Yahoo Finance ^TNX close 2026-11-27", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B23", "Raw 5-Year Monthly Equity Beta (HSY vs. S&P 500)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C23", 0.0270, font=FONT_INPUT, fill=INPUT_FILL, num_format="0.000", comment="Source: OLS 60-month regression of HSY vs. ^GSPC monthly returns through Nov 2026 (0.0270; Yahoo Finance 5Y beta = 0.068).")
    set_cell(ws_wacc, "D23", "x", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E23", "60-month empirical regression through 2026-11-27", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B24", "Blume-Adjusted Beta ((2/3)*Raw + (1/3)*1.0)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_wacc, "C24", "=(2/3)*C23+(1/3)*1", font=FONT_FORMULA_BOLD, num_format="0.000")
    set_cell(ws_wacc, "D24", "x", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E24", "Blume mean-reversion adjustment toward market beta 1.0", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B25", "Equity Risk Premium (ERP)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C25", 0.0500, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] Institutional U.S. Equity Risk Premium (5.00%, Damodaran/Kroll benchmark).")
    set_cell(ws_wacc, "D25", "%", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E25", "Standard institutional US ERP [ASSUMPTION]", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B26", "Cost of Equity (Ke = Rf + Blume Beta x ERP)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_wacc, "C26", "=C22+C24*C25", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, "D26", "%", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E26", "Reflects hyper-defensive consumer staple cash flow profile", font=FONT_NOTE, align="left")

    # Section 3: Cost of Debt
    style_section_row(ws_wacc, 28, "3. AFTER-TAX COST OF DEBT & PREFERRED STOCK", 6)
    set_cell(ws_wacc, "B29", "Investment-Grade Credit Spread (Moody's A1 / S&P A)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C29", 0.00614, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] 61.4 bps A1/A 10Y IG spread over 4.936% 10Y UST, cross-checked vs. HSY Feb 2025 5.10% 2035 notes.")
    set_cell(ws_wacc, "D29", "%", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E29", "Cross-checked vs. HSY 5.10% 2035 senior notes (Q3 10-Q Note 4)", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B30", "Pre-Tax Cost of Debt (Kd = Rf + Credit Spread)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C30", "=C22+C29", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, "D30", "%", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E30", "Marginal long-term IG borrowing cost (5.55%)", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B31", "Marginal Corporate Tax Rate", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C31", 0.2400, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="[ASSUMPTION] 21% US Federal + ~3% net state/local statutory rate (aligned with HSY ~24.4% 9M26 effective rate).")
    set_cell(ws_wacc, "D31", "%", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E31", "US Federal 21% + blended state ~3%", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B32", "After-Tax Cost of Debt (Kd * (1 - Tax Rate))", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_wacc, "C32", "=C30*(1-C31)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT2, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, "D32", "%", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E32", "Tax-shielded IG debt cost", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B33", "Cost of Preferred Stock (Kp)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C33", 0.0, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT2, comment="No preferred stock outstanding.")
    set_cell(ws_wacc, "D33", "%", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E33", "Not applicable ($0 preferred)", font=FONT_NOTE, align="left")

    # Section 4: Capital Weights & WACC
    style_section_row(ws_wacc, 35, "4. GROSS-CAPITALIZATION WEIGHTS (E + D + P) & FINAL WACC", 6)
    set_cell(ws_wacc, "B36", "Total Gross Capitalization (E + D + P)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_wacc, "C36", "=C14+C15+C16", font=FONT_FORMULA_BOLD, num_format=FMT_CURR)
    set_cell(ws_wacc, "D36", "$M", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E36", "Excludes NCI; strictly positive gross-cap basis", font=FONT_NOTE, align="left")

    set_cell(ws_wacc, "B37", "Equity Weight (E / Total Cap)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C37", "=C14/C36", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, "D37", "%", font=FONT_NOTE, align="center")

    set_cell(ws_wacc, "B38", "Debt Weight (D / Total Cap)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C38", "=C15/C36", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, "D38", "%", font=FONT_NOTE, align="center")

    set_cell(ws_wacc, "B39", "Preferred Weight (P / Total Cap)", font=FONT_FORMULA, align="left")
    set_cell(ws_wacc, "C39", "=C16/C36", font=FONT_FORMULA, num_format=FMT_PCT2)
    set_cell(ws_wacc, "D39", "%", font=FONT_NOTE, align="center")

    set_cell(ws_wacc, "B40", "Capital Weights Sum Check (= 100.00%)", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_wacc, "C40", "=SUM(C37:C39)", font=FONT_FORMULA_ITAL, num_format=FMT_PCT2)
    set_cell(ws_wacc, "D40", "%", font=FONT_NOTE, align="center")

    set_cell(ws_wacc, "B41", "Weighted Average Cost of Capital (WACC)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_wacc, "C41", "=C37*C26+C38*C32+C39*C33", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT2, border=BORDER_TOTAL)
    set_cell(ws_wacc, "D41", "%", font=FONT_NOTE, align="center")
    set_cell(ws_wacc, "E41", "Single authoritative discount rate linked to DCF", font=FONT_NOTE, align="left")

    # Register Schema-Locked Defined Names on WACC
    add_defined_name(wb, "Val_AsOfDate",      "WACC", "$C$6")
    add_defined_name(wb, "Val_CurrentPrice",  "WACC", "$C$7")
    add_defined_name(wb, "Val_DilutedShares", "WACC", "$C$13")
    add_defined_name(wb, "Val_MarketCap",     "WACC", "$C$14")
    add_defined_name(wb, "Val_GrossDebt",     "WACC", "$C$15")
    add_defined_name(wb, "Val_Preferred",     "WACC", "$C$16")
    add_defined_name(wb, "Val_NCI",           "WACC", "$C$17")
    add_defined_name(wb, "Val_CashAndSTInv",  "WACC", "$C$18")
    add_defined_name(wb, "Val_CurrentEV",     "WACC", "$C$19")
    add_defined_name(wb, "Val_RiskFreeRate",  "WACC", "$C$22")
    add_defined_name(wb, "DCF_WACC",          "WACC", "$C$41")

    # =========================================================================
    # TAB 7: DCF (Live-Linked EOY Discounting, Perpetuity + Exit Multiple, 5x5 Grids)
    # =========================================================================
    add_banner(
        ws_dcf, 9,
        "THE HERSHEY COMPANY (NYSE: HSY) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Live-Linked to 3-Statement Model & Single Scenarios!Case | EOY Discounting | SBC Strictly Expensed | USD Millions",
    )
    # Control Header (Rows 4..5)
    set_cell(ws_dcf, "B4", "Active Scenario (Linked to Scenarios!Case)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_dcf, "C4", "=Scenarios!C4", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format="0", align="center")
    set_cell(ws_dcf, "D4", "=Scenarios!D4", font=FONT_LINK_BOLD, fill=TOTAL_FILL, align="center")
    set_cell(ws_dcf, "E4", "Discounting Convention:", font=FONT_FORMULA_ITAL, align="right")
    set_cell(ws_dcf, "F4", "End-of-Year (EOY)", font=FONT_FORMULA_BOLD, align="center")
    set_cell(ws_dcf, "G4", "WACC:", font=FONT_FORMULA_BOLD, align="right")
    set_cell(ws_dcf, "H4", "=WACC!C41", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT2)

    # Section 1: Explicit 5-Year Unlevered Free Cash Flow (Rows 7..21)
    # Columns D=FY2026E, E=FY2027E, F=FY2028E, G=FY2029E, H=FY2030E
    style_section_row(ws_dcf, 6, "1. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) BUILD — SBC EXPENSED", 9)
    style_header_row(ws_dcf, 7, ["Line Item ($M)", "Units", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Link / Basis"], start_col=2)

    DCF_COLS = ["D", "E", "F", "G", "H"]  # map to PROJ_COLS H, I, J, K, L on IS/CF
    dcf_rows = [
        (8,  "Net Sales", "$M", FMT_CURR, FONT_LINK_BOLD),
        (9,  "Operating Profit (GAAP EBIT, SBC Expensed)", "$M", FMT_CURR, FONT_LINK_BOLD),
        (10, "Effective Cash Tax Rate %", "%", FMT_PCT, FONT_LINK),
        (11, "Less: Cash Taxes on EBIT", "$M", FMT_CURR, FONT_FORMULA),
        (12, "Net Operating Profit After Tax (NOPAT)", "$M", FMT_CURR, FONT_FORMULA_BOLD),
        (13, "Plus: Depreciation & Amortization (D&A)", "$M", FMT_CURR, FONT_LINK),
        (14, "Less: Capital Expenditures (CapEx)", "$M", FMT_CURR, FONT_LINK),
        (15, "Plus / (Less): Change in Net Working Capital (CF Impact)", "$M", FMT_CURR, FONT_LINK),
        (16, "Unlevered Free Cash Flow (UFCF)", "$M", FMT_CURR, FONT_FORMULA_BOLD),
        (17, "UFCF Margin (% of Revenue)", "%", FMT_PCT, FONT_FORMULA_ITAL),
        (18, "Memo: GAAP EBITDA (SBC Expensed)", "$M", FMT_CURR, FONT_LINK),
        (19, "Discount Period (EOY Convention)", "Years", "0.0", FONT_INPUT),
        (20, "Discount Factor (1 / (1 + WACC)^t)", "x", "0.0000", FONT_FORMULA),
        (21, "Present Value of Explicit UFCF", "$M", FMT_CURR, FONT_FORMULA_BOLD),
    ]
    for r_i, lbl, unit, _, fnt in dcf_rows:
        fill = TOTAL_FILL if r_i in (12, 16, 21) else None
        bdr = BORDER_TOTAL if r_i == 21 else (BORDER_SUBTOTAL if r_i in (12, 16) else BORDER_DATA)
        set_cell(ws_dcf, f"B{r_i}", lbl, font=fnt if fnt != FONT_LINK else FONT_FORMULA, fill=fill, border=bdr, align="left")
        set_cell(ws_dcf, f"C{r_i}", unit, font=FONT_NOTE, fill=fill, border=bdr, align="center")

    notes_dcf = {
        8: "Linked to Income Statement",
        9: "SBC remains expensed per policy",
        10: "Linked to Income Statement ETR",
        11: "EBIT x Tax Rate",
        12: "EBIT - Cash Taxes",
        13: "Linked to Income Statement D&A",
        14: "Linked to Cash Flow CapEx (negative)",
        15: "Linked to Cash Flow ΔNWC",
        16: "NOPAT + D&A + CapEx + ΔNWC",
        17: "UFCF / Revenue",
        18: "Used for Exit Multiple TV",
        19: "EOY discounting (1, 2, 3, 4, 5)",
        20: "1 / (1 + DCF_WACC)^t",
        21: "UFCF x Discount Factor",
    }
    for r_i, txt in notes_dcf.items():
        set_cell(ws_dcf, f"I{r_i}", txt, font=FONT_NOTE, align="left")

    for p_i, dcol in enumerate(DCF_COLS):
        scol = PROJ_COLS[p_i]  # H..L on IS/CF
        set_cell(ws_dcf, f"{dcol}8",  f"='Income Statement'!{scol}6", font=FONT_LINK_BOLD, num_format=FMT_CURR)
        set_cell(ws_dcf, f"{dcol}9",  f"='Income Statement'!{scol}14", font=FONT_LINK_BOLD, num_format=FMT_CURR)
        set_cell(ws_dcf, f"{dcol}10", f"='Income Statement'!{scol}20", font=FONT_LINK, num_format=FMT_PCT)
        set_cell(ws_dcf, f"{dcol}11", f"=-{dcol}9*{dcol}10", font=FONT_FORMULA, num_format=FMT_CURR)
        set_cell(ws_dcf, f"{dcol}12", f"={dcol}9+{dcol}11", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, f"{dcol}13", f"='Income Statement'!{scol}28", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, f"{dcol}14", f"='Cash Flow Statement'!{scol}{CF_CAPEX}", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, f"{dcol}15", f"='Cash Flow Statement'!{scol}34", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, f"{dcol}16", f"={dcol}12+{dcol}13+{dcol}14+{dcol}15", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, f"{dcol}17", f"={dcol}16/{dcol}8", font=FONT_FORMULA_ITAL, num_format=FMT_PCT)
        set_cell(ws_dcf, f"{dcol}18", f"='Income Statement'!{scol}29", font=FONT_LINK, num_format=FMT_CURR)
        set_cell(ws_dcf, f"{dcol}19", float(p_i + 1), font=FONT_INPUT, fill=INPUT_FILL, num_format="0.0", comment="End-of-Year (EOY) discount period.")
        set_cell(ws_dcf, f"{dcol}20", f"=1/(1+$H$4)^{dcol}19", font=FONT_FORMULA, num_format="0.0000")
        set_cell(ws_dcf, f"{dcol}21", f"={dcol}16*{dcol}20", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_CURR, border=BORDER_TOTAL)

    # Section 2: Terminal Value & Enterprise-to-Equity Valuation Bridge (Side-by-Side Perpetuity & Exit Multiple!)
    # Rows 23..40
    style_section_row(ws_dcf, 23, "2. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (PERPETUITY GROWTH & EXIT MULTIPLE)", 9)
    style_header_row(ws_dcf, 24, ["Valuation Component", "Perpetuity Growth", "Exit Multiple", "Units", "Notes / Diagnostic", "", "", ""], start_col=2)

    bridge_defs = [
        (25, "Sum of PV of Explicit 5Y UFCFs", "=SUM(D21:H21)", "=SUM(D21:H21)", "$M", FMT_CURR, False, "EOY discounted FY26E–FY30E UFCF"),
        (26, "Terminal Parameter (g / Exit EV/EBITDA)", "=Scenarios!C85", "=Scenarios!C86", "% / x", None, False, "Linked to single Scenarios!Case selector"),
        (27, "Undiscounted Terminal Value", "=H16*(1+C26)/($H$4-C26)", "=H18*D26", "$M", FMT_CURR, False, "Gordon Growth vs. FY30E EBITDA x Exit Multiple"),
        (28, "PV of Terminal Value (EOY Discounted, t = 5.0)", "=C27/(1+$H$4)^H19", "=D27/(1+$H$4)^H19", "$M", FMT_CURR, True, "Discounted at (1 + WACC)^5"),
        (29, "Implied Enterprise Value (EV)", "=C25+C28", "=D25+D28", "$M", FMT_CURR, True, "PV of Explicit UFCF + PV of Terminal Value"),
        (30, "Terminal Value % of Enterprise Value (Diagnostic)", "=C28/C29", "=D28/D29", "%", FMT_PCT, False, "Low-beta defensive staple (>70% TV/EV disclosed, NOT tuned)"),
        (31, "Implied Exit EV / FY30E EBITDA (Cross-Check)", "=C27/H18", "=D26", "x", FMT_MULT, False, "Perpetuity TV implied terminal multiple"),
        (32, "Less: Total Gross Debt (Q3 2026A)", "=-WACC!C15", "=-WACC!C15", "$M", FMT_CURR, False, "Excludes ASC 842 operating lease liabilities"),
        (33, "Less: Preferred Stock", "=-WACC!C16", "=-WACC!C16", "$M", FMT_CURR, False, "None ($0)"),
        (34, "Less: Non-Controlling Interest (NCI)", "=-WACC!C17", "=-WACC!C17", "$M", FMT_CURR, False, "None ($0)"),
        (35, "Plus: Cash and Cash Equivalents (Q3 2026A)", "=WACC!C18", "=WACC!C18", "$M", FMT_CURR, False, "Q3 FY2026 10-Q Cash ($676.7M)"),
        (36, "Implied Equity Value", "=C29+C32+C33+C34+C35", "=D29+D32+D33+D34+D35", "$M", FMT_CURR, True, "EV - Gross Debt - Pref - NCI + Cash"),
        (37, "Fully Diluted Shares Outstanding (TSM)", "=WACC!C13", "=WACC!C13", "M", FMT_SHARES, False, "Common + Class B + RSUs + TSM Options"),
        (38, "Implied Share Price ($/share)", "=C36/C37", "=D36/D37", "$/sh", FMT_PRICE, True, "Primary intrinsic equity value per share"),
        (39, "Current Share Price (2026-11-27)", "=WACC!C7", "=WACC!C7", "$/sh", FMT_PRICE, False, "NYSE close 2026-11-27"),
        (40, "Implied Upside / (Downside) %", "=C38/C39-1", "=D38/D39-1", "%", FMT_PCT, True, "vs. Current Price ($182.77)"),
    ]
    for r_i, lbl, f_perp, f_exit, unit, fmt, is_bold, note in bridge_defs:
        fill = TOTAL_FILL if r_i in (29, 36, 38) else None
        bdr = BORDER_TOTAL if r_i == 38 else (BORDER_SUBTOTAL if is_bold else BORDER_DATA)
        set_cell(ws_dcf, f"B{r_i}", lbl, font=FONT_FORMULA_BOLD if is_bold else FONT_FORMULA, fill=fill, border=bdr, align="left")
        fnt_c = FONT_LINK if "!" in f_perp else (FONT_FORMULA_BOLD if is_bold else FONT_FORMULA)
        fnt_d = FONT_LINK if "!" in f_exit else (FONT_FORMULA_BOLD if is_bold else FONT_FORMULA)
        fmt_c = FMT_PCT2 if r_i == 26 else fmt
        fmt_d = FMT_MULT if r_i == 26 else fmt
        set_cell(ws_dcf, f"C{r_i}", f_perp, font=fnt_c, fill=fill, num_format=fmt_c, border=bdr)
        set_cell(ws_dcf, f"D{r_i}", f_exit, font=fnt_d, fill=fill, num_format=fmt_d, border=bdr)
        set_cell(ws_dcf, f"E{r_i}", unit, font=FONT_NOTE, fill=fill, border=bdr, align="center")
        set_cell(ws_dcf, f"F{r_i}", note, font=FONT_NOTE, align="left")

    # Register validate_dcf.py Named Ranges on DCF!
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$28")
    add_defined_name(wb, "EnterpriseValue",  "DCF", "$C$29")

    # Section 3: Centered 5x5 Sensitivity Table 1 (WACC x Terminal Growth g) — 100% Live SUMPRODUCT!
    # Rows 43..49 (Header row 44; Data rows 45..49; Cols C..G)
    style_section_row(ws_dcf, 42, "3. SENSITIVITY ANALYSIS: DCF PERPETUITY IMPLIED SHARE PRICE ($/SH) — WACC vs. TERMINAL GROWTH (g)", 9)
    set_cell(ws_dcf, "B44", "WACC \\ Terminal g", font=FONT_HDR, fill=HEADER_FILL, border=BORDER_BOX, align="center")
    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    SENS_COLS = ["C", "D", "E", "F", "G"]
    for c_i, g_off in enumerate(g_offsets):
        col = SENS_COLS[c_i]
        expr = f"=$C$26{g_off:+.4f}" if g_off != 0 else "=$C$26"
        set_cell(ws_dcf, f"{col}44", expr, font=FONT_HDR, fill=TOTAL_FILL if c_i == 2 else HEADER_FILL, num_format=FMT_PCT2, border=BORDER_BOX, align="center")

    for r_i, w_off in enumerate(w_offsets):
        row = 45 + r_i
        expr_w = f"=$H$4{w_off:+.4f}" if w_off != 0 else "=$H$4"
        set_cell(ws_dcf, f"B{row}", expr_w, font=FONT_HDR, fill=TOTAL_FILL if r_i == 2 else HEADER_FILL, num_format=FMT_PCT2, border=BORDER_BOX, align="center")
        for c_i, col in enumerate(SENS_COLS):
            is_center = (r_i == 2 and c_i == 2)
            # Full EOY DCF recalculation via SUMPRODUCT (zero What-If Data Table!)
            formula = (
                f'=IF($B{row}<={col}$44,"NM",'
                f'((SUMPRODUCT($D$16:$H$16,1/(1+$B{row})^$D$19:$H$19)'
                f'+($H$16*(1+{col}$44)/($B{row}-{col}$44))/(1+$B{row})^$H$19)'
                f'+$C$32+$C$33+$C$34+$C$35)/$C$37)'
            )
            set_cell(
                ws_dcf, f"{col}{row}", formula,
                font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                num_format=FMT_PRICE, border=BORDER_BOX, align="right",
            )
    set_cell(ws_dcf, "H47", "<- Base WACC / Base g Center Cell = C38", font=FONT_NOTE, align="left")

    # Section 4: Centered 5x5 Sensitivity Table 2 (WACC x Exit EV/EBITDA Multiple) — 100% Live SUMPRODUCT!
    # Rows 52..58 (Header row 53; Data rows 54..58; Cols C..G)
    style_section_row(ws_dcf, 51, "4. SENSITIVITY ANALYSIS: DCF EXIT MULTIPLE IMPLIED SHARE PRICE ($/SH) — WACC vs. EXIT EV/EBITDA", 9)
    set_cell(ws_dcf, "B53", "WACC \\ Exit Mult", font=FONT_HDR, fill=HEADER_FILL, border=BORDER_BOX, align="center")
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for c_i, m_off in enumerate(m_offsets):
        col = SENS_COLS[c_i]
        expr = f"=$D$26{m_off:+.1f}" if m_off != 0 else "=$D$26"
        set_cell(ws_dcf, f"{col}53", expr, font=FONT_HDR, fill=TOTAL_FILL if c_i == 2 else HEADER_FILL, num_format=FMT_MULT, border=BORDER_BOX, align="center")

    for r_i, w_off in enumerate(w_offsets):
        row = 54 + r_i
        expr_w = f"=$H$4{w_off:+.4f}" if w_off != 0 else "=$H$4"
        set_cell(ws_dcf, f"B{row}", expr_w, font=FONT_HDR, fill=TOTAL_FILL if r_i == 2 else HEADER_FILL, num_format=FMT_PCT2, border=BORDER_BOX, align="center")
        for c_i, col in enumerate(SENS_COLS):
            is_center = (r_i == 2 and c_i == 2)
            formula = (
                f'=((SUMPRODUCT($D$16:$H$16,1/(1+$B{row})^$D$19:$H$19)'
                f'+($H$18*{col}$53)/(1+$B{row})^$H$19)'
                f'+$D$32+$D$33+$D$34+$D$35)/$D$37'
            )
            set_cell(
                ws_dcf, f"{col}{row}", formula,
                font=FONT_FORMULA_BOLD if is_center else FONT_FORMULA,
                fill=TOTAL_FILL if is_center else WHITE_FILL,
                num_format=FMT_PRICE, border=BORDER_BOX, align="right",
            )
    set_cell(ws_dcf, "H56", "<- Base WACC / Base Exit Center Cell = D38", font=FONT_NOTE, align="left")

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 Live Global Packaged Food / Snacking Peers)
    # =========================================================================
    add_banner(
        ws_comps, 14,
        "THE HERSHEY COMPANY (NYSE: HSY) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 10 Live Public Global Confectionery & Packaged Food Peers | USD Millions | As of 2026-11-27",
    )
    peer_raw = json.loads((DATA_DIR / "peer_comps_raw.json").read_text())
    chf_usd = 1.198322  # Verified Yahoo Finance CHFUSD=X close 2026-11-27
    peer_order = [
        ("MDLZ", "Mondelez International, Inc."),
        ("NESN.SW", "Nestle S.A. (USD @ 1.1983 CHF/USD)"),
        ("PEP", "PepsiCo, Inc."),
        ("GIS", "General Mills, Inc."),
        ("CPB", "The Campbell's Company"),
        ("KHC", "The Kraft Heinz Company"),
        ("SJM", "The J.M. Smucker Company"),
        ("MKC", "McCormick & Company, Inc."),
        ("HRL", "Hormel Foods Corporation"),
        ("CAG", "ConAgra Brands, Inc."),
    ]

    style_section_row(ws_comps, 4, "TRADING COMPARABLES — OPERATING METRICS & VALUATION MULTIPLES ($M)", 14)
    style_header_row(
        ws_comps, 5,
        [
            "Company", "Ticker", "Market Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
            "Enterprise Value ($M)", "LTM Revenue ($M)", "Rev Growth %", "Gross Margin %",
            "LTM EBITDA ($M)", "EBITDA Margin %", "EV / Rev (LTM)", "EV / EBITDA (LTM)",
        ],
        start_col=2,
    )
    # Add Forward P/E in col O (col 15) -> let's expand banner to 15!
    ws_comps.unmerge_cells("B1:N1")
    ws_comps.unmerge_cells("B2:N2")
    ws_comps.merge_cells("B1:O1")
    ws_comps.merge_cells("B2:O2")
    ws_comps.cell(row=4, column=15).fill = NAVY_FILL
    set_cell(ws_comps, "O5", "Forward P/E (x)", font=FONT_HDR, fill=HEADER_FILL, border=BORDER_SUBTOTAL, align="right")

    # Peer rows 6..15
    for idx, (tkr, name) in enumerate(peer_order):
        r = 6 + idx
        d = peer_raw[tkr]
        fx = chf_usd if d["currency"] == "CHF" else 1.0
        mcap_v = d["marketCap"] * fx / 1e6
        debt_v = d["totalDebt"] * fx / 1e6
        cash_v = d["totalCash"] * fx / 1e6
        rev_v  = d["totalRevenue"] * fx / 1e6
        ebitda_v = d["ebitda"] * fx / 1e6
        src_p = f"Source: Yahoo Finance ({tkr}) as of Nov 2026" + (" (CHF converted at 1.198322 close 2026-11-27)." if fx != 1.0 else ".")

        set_cell(ws_comps, f"B{r}", name, font=FONT_FORMULA, align="left")
        set_cell(ws_comps, f"C{r}", tkr, font=FONT_FORMULA_BOLD, align="center")
        set_cell(ws_comps, f"D{r}", mcap_v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_INT, comment=src_p)
        set_cell(ws_comps, f"E{r}", debt_v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_INT, comment=src_p)
        set_cell(ws_comps, f"F{r}", cash_v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_INT, comment=src_p)
        set_cell(ws_comps, f"G{r}", f"=D{r}+E{r}-F{r}", font=FONT_FORMULA, num_format=FMT_INT)
        set_cell(ws_comps, f"H{r}", rev_v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_INT, comment=src_p)
        set_cell(ws_comps, f"I{r}", d["revenueGrowth"], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment=src_p)
        set_cell(ws_comps, f"J{r}", d["grossMargins"], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment=src_p)
        set_cell(ws_comps, f"K{r}", ebitda_v, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_INT, comment=src_p)
        set_cell(ws_comps, f"L{r}", f"=IF(H{r}<=0,\"NM\",K{r}/H{r})", font=FONT_FORMULA, num_format=FMT_PCT)
        set_cell(ws_comps, f"M{r}", f"=IF(H{r}<=0,\"NM\",IFERROR(G{r}/H{r},\"NM\"))", font=FONT_FORMULA, num_format=FMT_MULT)
        set_cell(ws_comps, f"N{r}", f"=IF(K{r}<=0,\"NM\",IFERROR(G{r}/K{r},\"NM\"))", font=FONT_FORMULA, num_format=FMT_MULT)
        set_cell(ws_comps, f"O{r}", d["forwardPE"], font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_MULT, comment=src_p)

    # One blank row (Row 16), then Statistics Block (Rows 17..21) — NO "STATISTICS" header row per comps-analysis skill!
    stat_rows = [
        (17, "Maximum",         "MAX"),
        (18, "75th Percentile", "QUARTILE3"),
        (19, "Median",          "MEDIAN"),
        (20, "25th Percentile", "QUARTILE1"),
        (21, "Minimum",         "MIN"),
    ]
    for r, lbl, fn in stat_rows:
        is_med = (fn == "MEDIAN")
        fill = TOTAL_FILL if is_med else INPUT_FILL
        fnt = FONT_FORMULA_BOLD if is_med else FONT_FORMULA
        set_cell(ws_comps, f"B{r}", lbl, font=fnt, fill=fill, align="left")
        for c_let in ["C", "D", "E", "F", "G", "H", "K"]:
            set_cell(ws_comps, f"{c_let}{r}", "—", font=FONT_NOTE, fill=fill, align="center")
        for c_let, fmt in [("I", FMT_PCT), ("J", FMT_PCT), ("L", FMT_PCT), ("M", FMT_MULT), ("N", FMT_MULT), ("O", FMT_MULT)]:
            rng = f"{c_let}$6:{c_let}$15"
            if fn == "QUARTILE3":
                expr = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE1":
                expr = f"=QUARTILE({rng},1)"
            else:
                expr = f"={fn}({rng})"
            set_cell(ws_comps, f"{c_let}{r}", expr, font=fnt, fill=fill, num_format=fmt)

    # Row 23: Target Company (HSY) Live-Linked Comparison Row
    set_cell(ws_comps, "B23", "The Hershey Company (Target — Live Linked)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_comps, "C23", "HSY", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_comps, "D23", "=WACC!C14", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, "E23", "=WACC!C15", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, "F23", "=WACC!C18", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, "G23", "=WACC!C19", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, "H23", "='Income Statement'!G6", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, "I23", "='Income Statement'!G7", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, "J23", "='Income Statement'!G10", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, "K23", "='Income Statement'!G29", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_INT, border=BORDER_TOTAL)
    set_cell(ws_comps, "L23", "=K23/H23", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_comps, "M23", "=G23/H23", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, "N23", "=G23/K23", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)
    set_cell(ws_comps, "O23", "=WACC!C7/'Income Statement'!I24", font=FONT_LINK_BOLD, fill=TOTAL_FILL, num_format=FMT_MULT, border=BORDER_TOTAL)

    # Trading Comps Implied Valuation Block (Rows 25..32)
    style_section_row(ws_comps, 25, "IMPLIED TRADING COMPS VALUATION FOR HSY (APPLIED TO FY2027E NTM EBITDA)", 15)
    style_header_row(ws_comps, 26, ["Valuation Case", "Applied Multiple", "HSY FY27E EBITDA", "Implied EV ($M)", "Less: Net Debt ($M)", "Implied Equity ($M)", "Implied Price ($/sh)", "vs. Current %"], start_col=2)
    comps_cases = [
        (27, "Low (Bear / Peer Median Anchor)", "=Scenarios!D87"),
        (28, "Active Case (Linked to Scenarios!Case)", "=Scenarios!C87"),
        (29, "Base Case (Confectionery/Margin Premium)", "=Scenarios!E87"),
        (30, "High (Bull / Snacking Leader Multiple)", "=Scenarios!F87"),
    ]
    for r, lbl, mult_f in comps_cases:
        is_act = (r == 28)
        fill = TOTAL_FILL if is_act else None
        fnt = FONT_FORMULA_BOLD if is_act else FONT_FORMULA
        set_cell(ws_comps, f"B{r}", lbl, font=fnt, fill=fill, align="left")
        set_cell(ws_comps, f"C{r}", mult_f, font=FONT_LINK_BOLD if is_act else FONT_LINK, fill=fill, num_format=FMT_MULT)
        set_cell(ws_comps, f"D{r}", "='Income Statement'!I29", font=FONT_LINK, fill=fill, num_format=FMT_CURR)
        set_cell(ws_comps, f"E{r}", f"=C{r}*D{r}", font=fnt, fill=fill, num_format=FMT_CURR)
        set_cell(ws_comps, f"F{r}", "=WACC!C15-WACC!C18", font=FONT_LINK, fill=fill, num_format=FMT_CURR)
        set_cell(ws_comps, f"G{r}", f"=E{r}-F{r}", font=fnt, fill=fill, num_format=FMT_CURR)
        set_cell(ws_comps, f"H{r}", f"=G{r}/WACC!C13", font=FONT_FORMULA_BOLD if is_act else FONT_FORMULA, fill=fill, num_format=FMT_PRICE)
        set_cell(ws_comps, f"I{r}", f"=H{r}/WACC!C7-1", font=fnt, fill=fill, num_format=FMT_PCT)

    set_cell(ws_comps, "B32", "Peer Exclusion Notes: Kellanova (K) excluded (acquired/delisted by Mars, Inc.); LIND.SW excluded (no active listing); LISN.SW excluded (Yahoo dual-class Market Cap/EV distortion); TSN excluded (commodity meat processor).", font=FONT_NOTE, align="left")

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (50% DCF Perp / 25% DCF Exit / 25% Comps)
    # =========================================================================
    add_banner(
        ws_val, 8,
        "THE HERSHEY COMPANY (NYSE: HSY) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Blended 50% DCF Perp / 25% DCF Exit / 25% Comps | Market Close: 2026-11-27",
    )
    style_section_row(ws_val, 4, "1. HEADLINE INVESTMENT RECOMMENDATION & VALUATION SNAPSHOT", 8)
    style_header_row(ws_val, 5, ["Headline Metric", "Value", "Notes / Basis", "", "", "", ""], start_col=2)

    # Row 6..15 Headline Summary
    # Note: Blended Raw Target computed at Row 24 (Col G), Rounded Target at Row 10 (Col C)
    set_cell(ws_val, "B6", "Valuation As-Of Date (Market Close)", font=FONT_FORMULA, align="left")
    set_cell(ws_val, "C6", "=WACC!C6", font=FONT_LINK, align="right")
    set_cell(ws_val, "D6", "Report Date: 2026-11-30", font=FONT_NOTE, align="left")

    set_cell(ws_val, "B7", "Current Share Price (NYSE: HSY)", font=FONT_FORMULA_BOLD, align="left")
    set_cell(ws_val, "C7", "=WACC!C7", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, "D7", "52-Week Range: $156.16 – $239.48 (Yahoo Finance)", font=FONT_NOTE, align="left")

    set_cell(ws_val, "B8", "52-Week Low / High ($/sh)", font=FONT_FORMULA, align="left")
    set_cell(ws_val, "C8", 156.16, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PRICE, comment="Source: Yahoo Finance HSY 52W intraday low (2026-10-01).")
    set_cell(ws_val, "D8", 239.48, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PRICE, comment="Source: Yahoo Finance HSY 52W intraday high (2026-03-02).")

    set_cell(ws_val, "B9", "Blended 12M Price Target (Unrounded)", font=FONT_FORMULA, align="left")
    set_cell(ws_val, "C9", "=G24", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, "D9", "50% DCF Perpetuity + 25% DCF Exit Multiple + 25% Trading Comps", font=FONT_NOTE, align="left")

    set_cell(ws_val, "B10", "12-Month Target Price (Rounded to $1.00)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_val, "C10", "=ROUND(C9,0)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, "D10", "Headline 12-Month Price Target", font=FONT_NOTE, align="left")

    set_cell(ws_val, "B11", "Implied 12-Month Price Return (%)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_SUBTOTAL, align="left")
    set_cell(ws_val, "C11", "=C10/C7-1", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_SUBTOTAL)
    set_cell(ws_val, "D11", "Capital appreciation vs. $182.77 close (excl. ~3.1% dividend yield)", font=FONT_NOTE, align="left")

    set_cell(ws_val, "B12", "Investment Rating (Standardized Buy/Hold/Sell)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_val, "C12", '=IF(C11>=0.15,"Buy",IF(C11<=-0.10,"Sell","Hold"))', font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_val, "D12", "Thresholds: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%", font=FONT_NOTE, align="left")

    set_cell(ws_val, "B13", "Current Equity Market Cap / Enterprise Value ($M)", font=FONT_FORMULA, align="left")
    set_cell(ws_val, "C13", "=WACC!C14", font=FONT_LINK, num_format=FMT_CURR)
    set_cell(ws_val, "D13", "=WACC!C19", font=FONT_LINK, num_format=FMT_CURR)

    # Register Schema-Locked Target Defined Names
    add_defined_name(wb, "Val_TargetPrice_Raw",     "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_ImpliedReturn",       "Valuation Summary", "$C$11")

    # Section 2: Blended Multi-Methodology Valuation Table (Rows 18..25)
    style_section_row(ws_val, 18, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & WEIGHTING", 8)
    style_header_row(ws_val, 19, ["Valuation Methodology", "Low ($/sh)", "Active / Base ($/sh)", "High ($/sh)", "Weight %", "Weighted Base ($/sh)", "Key Anchor"], start_col=2)

    # Row 20: DCF Perpetuity Growth (Low = +50bps WACC / -50bps g -> DCF!D48; High = -50bps WACC / +50bps g -> DCF!F46)
    set_cell(ws_val, "B20", "DCF — Perpetuity Growth (EOY)", font=FONT_FORMULA, align="left")
    set_cell(ws_val, "C20", "=DCF!D48", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, "D20", "=DCF!C38", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, "E20", "=DCF!F46", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, "F20", 0.50, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="[ASSUMPTION] 50% primary intrinsic valuation weight.")
    set_cell(ws_val, "G20", "=D20*F20", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, "H20", "WACC 6.39%, g 2.00% (±50bps range)", font=FONT_NOTE, align="left")

    # Row 21: DCF Exit Multiple (Low = +50bps WACC / -1x -> DCF!D57; High = -50bps WACC / +1x -> DCF!F55)
    set_cell(ws_val, "B21", "DCF — Exit Multiple (EOY)", font=FONT_FORMULA, align="left")
    set_cell(ws_val, "C21", "=DCF!D57", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, "D21", "=DCF!D38", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, "E21", "=DCF!F55", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, "F21", 0.25, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="[ASSUMPTION] 25% exit-multiple DCF weight.")
    set_cell(ws_val, "G21", "=D21*F21", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, "H21", "12.5x FY30E EBITDA (11.5x–13.5x range)", font=FONT_NOTE, align="left")

    # Row 22: Trading Comparables (FY27E EBITDA)
    set_cell(ws_val, "B22", "Trading Comparables (FY27E EV/EBITDA)", font=FONT_FORMULA, align="left")
    set_cell(ws_val, "C22", "='Comparable Companies'!H27", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, "D22", "='Comparable Companies'!H28", font=FONT_LINK_BOLD, num_format=FMT_PRICE)
    set_cell(ws_val, "E22", "='Comparable Companies'!H30", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, "F22", 0.25, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="[ASSUMPTION] 25% relative trading comps weight.")
    set_cell(ws_val, "G22", "=D22*F22", font=FONT_FORMULA, num_format=FMT_PRICE)
    set_cell(ws_val, "H22", "10.5x – 12.5x – 14.0x FY27E EBITDA", font=FONT_NOTE, align="left")

    # Row 23: Precedent M&A Transactions (Cross-Check Only, 0% Weight due to 79.0% Hershey Trust Voting Control)
    set_cell(ws_val, "B23", "Precedent Confectionery M&A (Cross-Check Only)", font=FONT_FORMULA_ITAL, align="left")
    set_cell(ws_val, "C23", "=(15.0*'Income Statement'!G29-(WACC!C15-WACC!C18))/WACC!C13", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, "D23", "=(16.5*'Income Statement'!G29-(WACC!C15-WACC!C18))/WACC!C13", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, "E23", "=(18.0*'Income Statement'!G29-(WACC!C15-WACC!C18))/WACC!C13", font=FONT_LINK, num_format=FMT_PRICE)
    set_cell(ws_val, "F23", 0.00, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="0% weight: Hershey Trust holds 79.0% voting control (DEF 14A 2026), blocking hostile M&A.")
    set_cell(ws_val, "G23", "=D23*F23", font=FONT_FORMULA_ITAL, num_format=FMT_PRICE)
    set_cell(ws_val, "H23", "0% weight (Hershey Trust 79.0% voting block; Mars/Kellanova ~16.5x ref)", font=FONT_NOTE, align="left")

    # Row 24: Blended 12M Price Target
    set_cell(ws_val, "B24", "Blended 12-Month Target Price", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_val, "C24", "=SUMPRODUCT(C20:C23,F20:F23)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, "D24", "=SUMPRODUCT(D20:D23,F20:F23)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, "E24", "=SUMPRODUCT(E20:E23,F20:F23)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, "F24", "=SUM(F20:F23)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, "G24", "=SUM(G20:G23)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, "H24", "Rounds to $208.00 (+13.8% -> HOLD)", font=FONT_NOTE, align="left")

    # Section 3: Implied Multiples at Current Price vs. Target Price (Rows 27..33)
    style_section_row(ws_val, 27, "3. IMPLIED VALUATION MULTIPLES (CURRENT PRICE vs. 12M TARGET PRICE)", 8)
    style_header_row(ws_val, 28, ["Multiple", "Current ($182.77)", "At 12M Target", "Peer Median", "Commentary", "", ""], start_col=2)
    mult_rows = [
        (29, "EV / LTM Revenue",      "=WACC!C19/'Income Statement'!G6",  "=(C10*WACC!C13+WACC!C15-WACC!C18)/'Income Statement'!G6", "='Comparable Companies'!M19", "Premium reflects 41.9% GM vs 34.0% peer med"),
        (30, "EV / FY2026E EBITDA",   "=WACC!C19/'Income Statement'!H29", "=(C10*WACC!C13+WACC!C15-WACC!C18)/'Income Statement'!H29", "='Comparable Companies'!N19", "FY26E transition trough -> FY27E normalization"),
        (31, "EV / FY2027E EBITDA",   "=WACC!C19/'Income Statement'!I29", "=(C10*WACC!C13+WACC!C15-WACC!C18)/'Income Statement'!I29", "='Comparable Companies'!N19", "Target implies ~14.6x FY27E EBITDA vs MDLZ 14.6x"),
        (32, "P / FY2026E GAAP EPS",  "=C7/'Income Statement'!H24",       "=C10/'Income Statement'!H24",                             "='Comparable Companies'!O19", "FY26E GAAP EPS $8.16 (in $8.00-$8.26 guidance)"),
        (33, "P / FY2027E GAAP EPS",  "=C7/'Income Statement'!I24",       "=C10/'Income Statement'!I24",                             "='Comparable Companies'!O19", "FY27E recovery EPS $9.33"),
    ]
    for r, lbl, f_cur, f_tgt, f_med, note in mult_rows:
        set_cell(ws_val, f"B{r}", lbl, font=FONT_FORMULA, align="left")
        set_cell(ws_val, f"C{r}", f_cur, font=FONT_LINK, num_format=FMT_MULT)
        set_cell(ws_val, f"D{r}", f_tgt, font=FONT_FORMULA_BOLD, num_format=FMT_MULT)
        set_cell(ws_val, f"E{r}", f_med, font=FONT_LINK, num_format=FMT_MULT)
        set_cell(ws_val, f"F{r}", note, font=FONT_NOTE, align="left")

    # Section 4: Bear / Base / Bull Scenario Valuation Summary & Probability-Weighted Cross-Check (Rows 35..41)
    style_section_row(ws_val, 35, "4. SCENARIO ANALYSIS SUMMARY (VERIFIED VIA LIVE CASE 1/2/3 TOGGLE)", 8)
    style_header_row(ws_val, 36, ["Scenario", "Probability", "5Y Rev CAGR", "FY30E EBITDA Mgn", "Blended Value ($/sh)", "Implied Return %", "Weighted Value ($/sh)"], start_col=2)
    scen_sum = [
        (37, "Bear Case (Case = 1)", 0.25, 0.0123, 0.238, 140.30, "Prolonged elasticity, re-elevated cocoa >$6,500/MT"),
        (38, "Base Case (Case = 2)", 0.50, 0.0314, 0.273, "=C9",  "Guidance-anchored recovery, cocoa ~$4,500-$5,400/MT"),
        (39, "Bull Case (Case = 3)", 0.25, 0.0453, 0.301, 278.06, "Full cocoa normalization <$4,000/MT + Salty Snacks beat"),
    ]
    for r, lbl, prob, cagr, ebm, val_px, note in scen_sum:
        is_base = (r == 38)
        fill = TOTAL_FILL if is_base else None
        set_cell(ws_val, f"B{r}", lbl, font=FONT_FORMULA_BOLD if is_base else FONT_FORMULA, fill=fill, align="left")
        set_cell(ws_val, f"C{r}", prob, font=FONT_INPUT, fill=INPUT_FILL, num_format=FMT_PCT, comment="[ASSUMPTION] Subjective scenario probability weight.")
        set_cell(ws_val, f"D{r}", cagr, font=FONT_INPUT if not is_base else FONT_LINK, fill=INPUT_FILL if not is_base else fill, num_format=FMT_PCT, comment=None if is_base else "Verified Case 1/3 toggle output.")
        set_cell(ws_val, f"E{r}", ebm,  font=FONT_INPUT if not is_base else FONT_LINK, fill=INPUT_FILL if not is_base else fill, num_format=FMT_PCT, comment=None if is_base else "Verified Case 1/3 toggle output.")
        if is_base:
            ws_val[f"D{r}"].value = "=Scenarios!C94"
            ws_val[f"E{r}"].value = "='Income Statement'!L30"
        set_cell(ws_val, f"F{r}", val_px, font=FONT_FORMULA_BOLD if is_base else FONT_INPUT, fill=fill if is_base else INPUT_FILL, num_format=FMT_PRICE, comment=None if is_base else "Verified live Case 1/3 toggle blended target.")
        set_cell(ws_val, f"G{r}", f"=F{r}/$C$7-1", font=FONT_FORMULA_BOLD if is_base else FONT_FORMULA, fill=fill, num_format=FMT_PCT)
        set_cell(ws_val, f"H{r}", f"=C{r}*F{r}", font=FONT_FORMULA_BOLD if is_base else FONT_FORMULA, fill=fill, num_format=FMT_PRICE)

    set_cell(ws_val, "B40", "Probability-Weighted Expected Value", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, border=BORDER_TOTAL, align="left")
    set_cell(ws_val, "C40", "=SUM(C37:C39)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, "D40", "—", font=FONT_NOTE, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_val, "E40", "—", font=FONT_NOTE, fill=TOTAL_FILL, border=BORDER_TOTAL, align="center")
    set_cell(ws_val, "F40", "=SUM(H37:H39)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)
    set_cell(ws_val, "G40", "=F40/$C$7-1", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PCT, border=BORDER_TOTAL)
    set_cell(ws_val, "H40", "=SUM(H37:H39)", font=FONT_FORMULA_BOLD, fill=TOTAL_FILL, num_format=FMT_PRICE, border=BORDER_TOTAL)

    # =========================================================================
    # COMPLETE SCENARIOS TAB OUTPUT SUMMARY (Rows 90..96)
    # =========================================================================
    style_section_row(ws_scen, 90, "ACTIVE CASE SUMMARY OUTPUTS (DYNAMICALLY UPDATED BY CASE SELECTOR)", 9)
    style_header_row(ws_scen, 91, ["Output Metric", "Active Value", "Units", "Formula Source", "", "", "", ""], start_col=2)
    out_rows = [
        (92, "FY2026E Net Sales", "='Income Statement'!H6", "$M", FMT_CURR),
        (93, "FY2030E Net Sales", "='Income Statement'!L6", "$M", FMT_CURR),
        (94, "FY2025A–FY2030E Revenue CAGR", "=('Income Statement'!L6/'Income Statement'!F6)^(1/5)-1", "%", FMT_PCT),
        (95, "FY2030E EBITDA & Margin", "='Income Statement'!L29", "$M", FMT_CURR),
        (96, "FY2026E / FY2027E GAAP Diluted EPS", "='Income Statement'!H24", "$/sh", FMT_EPS),
        (97, "Cumulative 5Y Levered FCF (FY26E–FY30E)", "=SUM('Cash Flow Statement'!H32:L32)", "$M", FMT_CURR),
        (98, "DCF Perpetuity Implied Share Price", "=DCF!C38", "$/sh", FMT_PRICE),
        (99, "DCF Exit Multiple Implied Share Price", "=DCF!D38", "$/sh", FMT_PRICE),
        (100,"Trading Comps Implied Share Price (FY27E)", "='Comparable Companies'!H28", "$/sh", FMT_PRICE),
        (101,"Blended 12M Target Price (Unrounded)", "='Valuation Summary'!C9", "$/sh", FMT_PRICE),
        (102,"Max Balance Sheet Imbalance Across All Periods", "=MAX(ABS('Balance Sheet'!C46:L46))", "$M", FMT_CURR),
    ]
    # Note: avoid array formula MAX(ABS(...)) in Calc/Excel without CSE -> use MAX('Balance Sheet'!C46:L46)-MIN('Balance Sheet'!C46:L46) or SUMPRODUCT(ABS(...))!
    for r, lbl, expr, unit, fmt in out_rows:
        if r == 102:
            expr = "=SUMPRODUCT(ABS('Balance Sheet'!C46:L46))"
        set_cell(ws_scen, f"B{r}", lbl, font=FONT_FORMULA_BOLD if r in (101, 102) else FONT_FORMULA, fill=TOTAL_FILL if r in (101, 102) else None, align="left")
        set_cell(ws_scen, f"C{r}", expr, font=FONT_LINK_BOLD if r in (101, 102) else FONT_LINK, fill=TOTAL_FILL if r in (101, 102) else None, num_format=fmt)
        set_cell(ws_scen, f"D{r}", unit, font=FONT_NOTE, align="center")
        set_cell(ws_scen, f"E{r}", "Live cross-sheet output", font=FONT_NOTE, align="left")

    # =========================================================================
    # COLUMN WIDTHS & PAGE SETUP ACROSS ALL 9 TABS
    # =========================================================================
    std_widths = {"A": 3, "B": 46, "C": 14, "D": 14, "E": 14, "F": 14, "G": 15, "H": 14, "I": 14, "J": 14, "K": 14, "L": 14}
    for ws in (ws_rev, ws_is, ws_cf, ws_bs):
        set_col_widths(ws, std_widths)
    set_col_widths(ws_scen, {"A": 3, "B": 44, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 34})
    set_col_widths(ws_wacc, {"A": 3, "B": 50, "C": 16, "D": 12, "E": 54, "F": 4})
    set_col_widths(ws_dcf,  {"A": 3, "B": 46, "C": 16, "D": 15, "E": 14, "F": 14, "G": 14, "H": 14, "I": 36})
    set_col_widths(ws_comps, {"A": 3, "B": 36, "C": 10, "D": 14, "E": 13, "F": 12, "G": 15, "H": 14, "I": 12, "J": 12, "K": 14, "L": 13, "M": 12, "N": 14, "O": 13})
    set_col_widths(ws_val,  {"A": 3, "B": 44, "C": 15, "D": 16, "E": 15, "F": 14, "G": 16, "H": 44})

    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved model (Case={case_num}) -> {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", type=Path, default=DEFAULT_OUT)
    parser.add_argument("--case", type=int, default=2, choices=[1, 2, 3])
    args = parser.parse_args()
    build_model(args.output, case_num=args.case)

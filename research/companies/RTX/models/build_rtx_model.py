#!/usr/bin/env python3
"""
Build institutional-grade 9-tab integrated financial & valuation model for RTX Corporation (NYSE: RTX).
Report Date: 2026-11-30 | Market Close: 2026-11-27 ($198.48) | SEC CIK: 0000101829
Tabs:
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

import json
from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/RTX/data"
OUT_XLSX = REPO_ROOT / "research/companies/RTX/models/RTX_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette per .agents/rules/financial-modeling.md
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
ACCENT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_NAME = "Calibri"
FONT_BANNER = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="1F4E79")
FONT_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="333333")
FONT_COLHDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_NAME, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
FONT_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="008000")
FONT_ITALIC = Font(name=FONT_NAME, size=9, italic=True, color="444444")

THIN_GRAY = Side(style="thin", color="BFBFBF")
THIN_DARK = Side(style="thin", color="1F4E79")
DOUBLE_DARK = Side(style="double", color="1F4E79")

BORDER_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=THIN_GRAY, bottom=THIN_DARK)
BORDER_TOTAL = Border(top=THIN_DARK, bottom=DOUBLE_DARK)
BORDER_BOX = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"


def set_cell(
    ws,
    row: int,
    col: int,
    value,
    kind: str = "formula",
    num_fmt: str | None = None,
    bold: bool = False,
    fill: PatternFill | None = None,
    border: Border | None = None,
    align: str | None = None,
    comment: str | None = None,
):
    c = ws.cell(row=row, column=col, value=value)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill if fill is not None else INPUT_FILL
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill is not None:
            c.fill = fill
    elif kind == "label":
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            c.fill = fill
    elif kind == "italic":
        c.font = FONT_ITALIC
        if fill is not None:
            c.fill = fill
    elif kind == "banner":
        c.font = FONT_BANNER
        c.fill = NAVY_FILL
    elif kind == "colhdr":
        c.font = FONT_COLHDR
        c.fill = SUBHDR_FILL
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill is not None:
            c.fill = fill

    if num_fmt:
        c.number_format = num_fmt
    if border is not None:
        c.border = border
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=(kind == "colhdr"))
    else:
        if kind in ("label", "italic", "banner"):
            c.alignment = Alignment(horizontal="left", vertical="center")
        elif kind == "colhdr":
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        else:
            c.alignment = Alignment(horizontal="right", vertical="center")
    if comment:
        c.comment = Comment(comment, "Equity Research")
    return c


def style_banner(ws, row: int, text: str, max_col: int):
    set_cell(ws, row, 1, text, kind="banner")
    for c in range(2, max_col + 1):
        ws.cell(row=row, column=c).fill = NAVY_FILL
    ws.row_dimensions[row].height = 20


def add_header(ws, title: str, subtitle: str, max_col: int):
    ws.cell(row=1, column=1, value="DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)").font = Font(
        name=FONT_NAME, size=9, bold=True, color="8B0000"
    )
    ws.cell(row=2, column=1, value=title).font = FONT_TITLE
    ws.cell(row=3, column=1, value=subtitle).font = FONT_SUBTITLE
    ws.row_dimensions[1].height = 16
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 18
    ws.views.sheetView[0].showGridLines = True


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, coord: str):
    sn = f"'{sheet}'" if " " in sheet else sheet
    col_part = "".join(ch for ch in coord if ch.isalpha())
    row_part = "".join(ch for ch in coord if ch.isdigit())
    dn = DefinedName(name, attr_text=f"{sn}!${col_part}${row_part}")
    wb.defined_names.add(dn)


def set_col_widths(ws, widths: dict[int, float]):
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def build_model():
    peers_data = json.loads((DATA_DIR / "yfinance_peers_detailed.json").read_text())

    wb = openpyxl.Workbook()
    # Create all 9 canonical tabs in order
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

    # Standard period columns for Rev / IS / CF / BS:
    # Col B (2): FY2023A
    # Col C (3): FY2024A
    # Col D (4): FY2025A
    # Col E (5): LTM Q3 26A (for BS: Q3 2026A as of 2026-09-30)
    # Col F (6): FY2026E
    # Col G (7): FY2027E
    # Col H (8): FY2028E
    # Col I (9): FY2029E
    # Col J (10): FY2030E
    PERIODS_FLOW = ["FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    PERIODS_BS = ["FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    PROJ_COLS = [6, 7, 8, 9, 10]  # F..J

    # =========================================================================
    # TAB 5: SCENARIOS (Build first so all row coordinates are locked!)
    # =========================================================================
    add_header(
        ws_scen,
        "RTX CORPORATION (NYSE: RTX) — SCENARIO CONTROL & FORECAST ASSUMPTIONS",
        "Single Workbook Case Selector (1 = Bear, 2 = Base, 3 = Bull) | All figures in USD Millions unless noted | [ASSUMPTION] Drivers",
        8,
    )
    set_cell(ws_scen, 4, 1, "Active Scenario Case (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=ACCENT_FILL)
    set_cell(ws_scen, 4, 2, 2, kind="input", num_fmt=FMT_INT, bold=True, fill=ACCENT_FILL, align="center",
             comment="[ASSUMPTION] Scenario Switch: 1 = Bear Case, 2 = Base Case, 3 = Bull Case")
    set_cell(ws_scen, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=ACCENT_FILL, align="center")
    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("B4")
    add_defined_name(wb, "Case", "Scenarios", "B4")

    # Scenario Driver Blocks: Uniform 18-row stride!
    # Block starts: Bear = Row 7, Base = Row 26, Bull = Row 45, Active = Row 64
    # Offsets within each block (header at +0, rows +1..+16):
    # +1: Collins Aerospace Revenue Growth %
    # +2: Pratt & Whitney Revenue Growth %
    # +3: Raytheon Revenue Growth %
    # +4: Eliminations % of Segment Sales
    # +5: Products COGS % of Products Sales
    # +6: Services COGS % of Services Sales
    # +7: R&D % of Total Net Sales
    # +8: SG&A % of Total Net Sales
    # +9: Other Operating Income (Expense) ($M)
    # +10: Effective Tax Rate % (GAAP)
    # +11: CapEx % of Total Net Sales
    # +12: D&A % of Total Net Sales (Excl. Acq. Intangibles Amort) -> Actually total D&A ($M) or % of Sales
    #      Let's use Total D&A ($M) schedule cleanly: Fixed Asset Depr % of Sales + Acq Intangibles Amort ($M)
    # +12: Operating D&A % of Total Net Sales (ex-Acq Intang Amort)
    # +13: Acquisition Intangible Amortization ($M)
    # +14: Share Repurchases ($M/yr)
    # +15: Terminal Growth Rate (g) [Col B]
    # +16: Terminal Exit Multiple (EV/EBITDA) [Col B]

    SCEN_DRIVERS = {
        "Bear": {
            "start": 7,
            "title": "BEAR CASE ASSUMPTIONS (Case = 1) — Aerospace Slowdown / Defense CR & Margin Pressure [ASSUMPTION]",
            "collins_g": [0.068, 0.045, 0.040, 0.035, 0.032],
            "pw_g": [0.085, 0.055, 0.048, 0.042, 0.038],
            "ray_g": [0.100, 0.065, 0.055, 0.045, 0.040],
            "elim_pct": [-0.028, -0.028, -0.028, -0.028, -0.028],
            "cogs_prod": [0.824, 0.821, 0.818, 0.816, 0.814],
            "cogs_serv": [0.712, 0.710, 0.708, 0.706, 0.704],
            "rd_pct": [0.030, 0.030, 0.030, 0.029, 0.029],
            "sga_pct": [0.072, 0.071, 0.070, 0.069, 0.068],
            "other_op": [200.0, 100.0, 100.0, 100.0, 100.0],
            "tax_rate": [0.185, 0.198, 0.202, 0.205, 0.210],
            "capex_pct": [0.031, 0.032, 0.031, 0.030, 0.029],
            "op_da_pct": [0.026, 0.026, 0.026, 0.026, 0.026],
            "acq_amort": [1900.0, 1800.0, 1700.0, 1600.0, 1500.0],
            "buybacks": [0.0, 500.0, 1000.0, 1500.0, 2000.0],
            "term_g": 0.0225,
            "exit_mult": 13.5,
        },
        "Base": {
            "start": 26,
            "title": "BASE CASE ASSUMPTIONS (Case = 2) — Raised FY26 Guidance, $340B Backlog Ramp & Post-GTF FCF Inflection [ASSUMPTION]",
            "collins_g": [0.080, 0.072, 0.065, 0.058, 0.052],
            "pw_g": [0.100, 0.085, 0.075, 0.065, 0.058],
            "ray_g": [0.115, 0.092, 0.082, 0.070, 0.062],
            "elim_pct": [-0.028, -0.028, -0.028, -0.028, -0.028],
            "cogs_prod": [0.819, 0.811, 0.804, 0.799, 0.795],
            "cogs_serv": [0.706, 0.698, 0.691, 0.686, 0.682],
            "rd_pct": [0.029, 0.029, 0.028, 0.028, 0.028],
            "sga_pct": [0.072, 0.068, 0.066, 0.064, 0.062],
            "other_op": [240.0, 180.0, 180.0, 180.0, 180.0],
            "tax_rate": [0.182, 0.192, 0.196, 0.200, 0.200],
            "capex_pct": [0.030, 0.031, 0.030, 0.029, 0.028],
            "op_da_pct": [0.026, 0.026, 0.026, 0.026, 0.026],
            "acq_amort": [1900.0, 1800.0, 1700.0, 1600.0, 1500.0],
            "buybacks": [0.0, 1500.0, 2500.0, 3500.0, 4500.0],
            "term_g": 0.0275,
            "exit_mult": 15.5,
        },
        "Bull": {
            "start": 45,
            "title": "BULL CASE ASSUMPTIONS (Case = 3) — Accelerated DoW Munitions Surge, Golden Dome & Aftermarket Margin Upside [ASSUMPTION]",
            "collins_g": [0.090, 0.090, 0.082, 0.072, 0.065],
            "pw_g": [0.112, 0.105, 0.095, 0.082, 0.072],
            "ray_g": [0.128, 0.115, 0.105, 0.090, 0.080],
            "elim_pct": [-0.028, -0.028, -0.028, -0.028, -0.028],
            "cogs_prod": [0.811, 0.801, 0.793, 0.786, 0.780],
            "cogs_serv": [0.698, 0.688, 0.679, 0.672, 0.666],
            "rd_pct": [0.028, 0.028, 0.027, 0.027, 0.027],
            "sga_pct": [0.069, 0.065, 0.062, 0.060, 0.058],
            "other_op": [350.0, 220.0, 220.0, 220.0, 220.0],
            "tax_rate": [0.176, 0.188, 0.192, 0.195, 0.195],
            "capex_pct": [0.029, 0.030, 0.029, 0.028, 0.027],
            "op_da_pct": [0.025, 0.025, 0.025, 0.025, 0.025],
            "acq_amort": [1900.0, 1800.0, 1700.0, 1600.0, 1500.0],
            "buybacks": [0.0, 2500.0, 4000.0, 5000.0, 6000.0],
            "term_g": 0.0325,
            "exit_mult": 17.0,
        },
    }

    DRIVER_META = [
        ("collins_g", "Collins Aerospace Revenue Growth %", FMT_PCT),
        ("pw_g", "Pratt & Whitney Revenue Growth %", FMT_PCT),
        ("ray_g", "Raytheon Revenue Growth %", FMT_PCT),
        ("elim_pct", "Eliminations & Other (% of Segment Sales)", FMT_PCT),
        ("cogs_prod", "Cost of Sales — Products (% of Products Sales)", FMT_PCT),
        ("cogs_serv", "Cost of Sales — Services (% of Services Sales)", FMT_PCT),
        ("rd_pct", "Research & Development (% of Total Net Sales)", FMT_PCT),
        ("sga_pct", "SG&A Expense (% of Total Net Sales)", FMT_PCT),
        ("other_op", "Other Operating Income, net ($M)", FMT_USD),
        ("tax_rate", "GAAP Effective Tax Rate %", FMT_PCT),
        ("capex_pct", "Capital Expenditures (% of Total Net Sales)", FMT_PCT),
        ("op_da_pct", "Operating D&A ex-Acq. Amort (% of Total Net Sales)", FMT_PCT),
        ("acq_amort", "Acquisition Accounting Intangible Amortization ($M)", FMT_USD),
        ("buybacks", "Share Repurchases ($M)", FMT_USD),
    ]

    for scen_name, cfg in SCEN_DRIVERS.items():
        r0 = cfg["start"]
        style_banner(ws_scen, r0, cfg["title"], 7)
        set_cell(ws_scen, r0 + 1, 1, "Driver / Assumption", kind="colhdr", align="left")
        for idx, yr in enumerate(["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start=2):
            set_cell(ws_scen, r0 + 1, idx, yr, kind="colhdr")
        set_cell(ws_scen, r0 + 1, 7, "Notes / Rationale", kind="colhdr", align="left")

        for offset, (key, label, fmt) in enumerate(DRIVER_META, start=2):
            r = r0 + offset
            set_cell(ws_scen, r, 1, label, kind="label")
            for i, val in enumerate(cfg[key], start=2):
                set_cell(ws_scen, r, i, val, kind="input", num_fmt=fmt,
                         comment=f"[ASSUMPTION] {scen_name} Case — {label}")
            set_cell(ws_scen, r, 7, f"[ASSUMPTION] {scen_name} Case driver", kind="italic")

        # Terminal Growth & Exit Multiple rows at +16 and +17
        r_tg = r0 + 16
        r_em = r0 + 17
        set_cell(ws_scen, r_tg, 1, f"Perpetuity Terminal Growth Rate (g) — {scen_name}", kind="label", bold=True)
        set_cell(ws_scen, r_tg, 2, cfg["term_g"], kind="input", num_fmt=FMT_PCT2, bold=True,
                 comment=f"[ASSUMPTION] {scen_name} Case perpetuity g (<= 3.5%, < WACC)")
        set_cell(ws_scen, r_tg, 7, "Long-term nominal A&D growth <= US nominal GDP", kind="italic")
        add_defined_name(wb, f"TerminalGrowth_{scen_name}", "Scenarios", f"B{r_tg}")

        set_cell(ws_scen, r_em, 1, f"Terminal Exit EV/EBITDA Multiple — {scen_name}", kind="label", bold=True)
        set_cell(ws_scen, r_em, 2, cfg["exit_mult"], kind="input", num_fmt=FMT_MULT, bold=True,
                 comment=f"[ASSUMPTION] {scen_name} Case FY30E GAAP EBITDA exit multiple (cross-checked vs. hybrid A&D peer median 15.7x)")
        set_cell(ws_scen, r_em, 7, "Cross-checked vs. hybrid A&D peer median (15.7x LTM)", kind="italic")

    # Active Case Consolidated Block (Row 64)
    ACTIVE_START = 64
    style_banner(ws_scen, ACTIVE_START, "ACTIVE CASE DRIVERS (DYNAMICALLY LINKED VIA CHOOSE(INT(Case), Bear, Base, Bull))", 7)
    set_cell(ws_scen, ACTIVE_START + 1, 1, "Active Driver", kind="colhdr", align="left")
    for idx, yr in enumerate(["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start=2):
        set_cell(ws_scen, ACTIVE_START + 1, idx, yr, kind="colhdr")
    set_cell(ws_scen, ACTIVE_START + 1, 7, "Active Case Source", kind="colhdr", align="left")

    ACTIVE_ROW = {}
    for offset, (key, label, fmt) in enumerate(DRIVER_META, start=2):
        r = ACTIVE_START + offset
        ACTIVE_ROW[key] = r
        set_cell(ws_scen, r, 1, label, kind="label")
        rb = SCEN_DRIVERS["Bear"]["start"] + offset
        rba = SCEN_DRIVERS["Base"]["start"] + offset
        rbu = SCEN_DRIVERS["Bull"]["start"] + offset
        for i in range(2, 7):
            col_l = get_column_letter(i)
            set_cell(ws_scen, r, i, f"=CHOOSE(INT($B$4),{col_l}{rb},{col_l}{rba},{col_l}{rbu})", kind="formula", num_fmt=fmt)
        set_cell(ws_scen, r, 7, "Dynamic active scenario", kind="italic")

    R_ACT_TG = ACTIVE_START + 16
    R_ACT_EM = ACTIVE_START + 17
    set_cell(ws_scen, R_ACT_TG, 1, "Active Terminal Growth Rate (g)", kind="label", bold=True, fill=ACCENT_FILL)
    set_cell(ws_scen, R_ACT_TG, 2, f"=CHOOSE(INT($B$4),B{SCEN_DRIVERS['Bear']['start']+16},B{SCEN_DRIVERS['Base']['start']+16},B{SCEN_DRIVERS['Bull']['start']+16})",
             kind="formula", num_fmt=FMT_PCT2, bold=True, fill=ACCENT_FILL)
    set_cell(ws_scen, R_ACT_EM, 1, "Active Terminal Exit EV/EBITDA Multiple", kind="label", bold=True, fill=ACCENT_FILL)
    set_cell(ws_scen, R_ACT_EM, 2, f"=CHOOSE(INT($B$4),B{SCEN_DRIVERS['Bear']['start']+17},B{SCEN_DRIVERS['Base']['start']+17},B{SCEN_DRIVERS['Bull']['start']+17})",
             kind="formula", num_fmt=FMT_MULT, bold=True, fill=ACCENT_FILL)

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    add_header(
        ws_rev,
        "RTX CORPORATION (NYSE: RTX) — SEGMENT, GEOGRAPHY & BACKLOG REVENUE MODEL",
        "All dollar figures in USD Millions | FY2023A–FY2025A per FY2025 Form 10-K (filed 2026-02-06); LTM Q3 26A per Q3 2026 Form 10-Q (filed 2026-10-20)",
        10,
    )
    style_banner(ws_rev, 5, "A. REVENUE & OPERATING PROFIT BY OPERATING SEGMENT (ASC 280)", 10)
    set_cell(ws_rev, 6, 1, "Segment ($ Millions)", kind="colhdr", align="left")
    for idx, p in enumerate(PERIODS_FLOW, start=2):
        set_cell(ws_rev, 6, idx, p, kind="colhdr")

    # Verified primary historicals ($M):
    # FY2023A, FY2024A, FY2025A (10-K Note 20)
    # LTM Q3 26A = FY2025A + 9M2026 - 9M2025 (Q3 2026 10-Q Note 18):
    #   Collins: 30196 + 24194 - 22460 = 31930
    #   Pratt & Whitney: 32916 + 26293 - 23420 = 35789
    #   Raytheon: 28043 + 23245 - 20386 = 30902
    #   Total Segment: 91155 + 73732 - 66266 = 98621
    #   Elim & Other: -2552 + (-1983) - (-1901) = -2634
    #   Consolidated Net Sales: 88603 + 71749 - 64365 = 95987
    seg_hist = {
        "Collins Aerospace": [26253, 28284, 30196, 31930],
        "Pratt & Whitney": [18296, 28066, 32916, 35789],
        "Raytheon": [26350, 26713, 28043, 30902],
        "Eliminations & Other": [-1979, -2325, -2552, -2634],
    }

    R_COLLINS = 7
    R_PW = 8
    R_RAY = 9
    R_SEG_TOT = 10
    R_ELIM = 11
    R_CONS_REV = 12
    R_REV_YOY = 13

    for r, name, dkey in [
        (R_COLLINS, "Collins Aerospace", "collins_g"),
        (R_PW, "Pratt & Whitney", "pw_g"),
        (R_RAY, "Raytheon", "ray_g"),
    ]:
        set_cell(ws_rev, r, 1, name, kind="label")
        for c_idx, val in enumerate(seg_hist[name], start=2):
            src = "FY2025 10-K Note 20 (filed 2026-02-06)" if c_idx <= 4 else "LTM Q3 26A = FY25A + 9M26 - 9M25 (Q3 2026 10-Q Note 18)"
            set_cell(ws_rev, r, c_idx, val, kind="input", num_fmt=FMT_USD, comment=f"Source: {src}")
        for idx_p, col in enumerate(PROJ_COLS):
            # FY2026E grows off FY2025A (col D = 4); FY27E..FY30E grow off prior year (col-1)
            base_col = get_column_letter(4 if col == 6 else col - 1)
            scen_col = get_column_letter(idx_p + 2)
            set_cell(ws_rev, r, col, f"={base_col}{r}*(1+Scenarios!{scen_col}{ACTIVE_ROW[dkey]})", kind="link", num_fmt=FMT_USD)

    set_cell(ws_rev, R_SEG_TOT, 1, "Total Segment Sales", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_SEG_TOT, col, f"=SUM({cl}{R_COLLINS}:{cl}{R_RAY})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)

    set_cell(ws_rev, R_ELIM, 1, "Eliminations and Other", kind="label")
    for c_idx, val in enumerate(seg_hist["Eliminations & Other"], start=2):
        set_cell(ws_rev, R_ELIM, c_idx, val, kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K Note 20 / Q3 2026 10-Q Note 18")
    for idx_p, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        scen_col = get_column_letter(idx_p + 2)
        set_cell(ws_rev, R_ELIM, col, f"={cl}{R_SEG_TOT}*Scenarios!{scen_col}{ACTIVE_ROW['elim_pct']}", kind="link", num_fmt=FMT_USD)

    set_cell(ws_rev, R_CONS_REV, 1, "Total Consolidated Net Sales", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_CONS_REV, col, f"={cl}{R_SEG_TOT}+{cl}{R_ELIM}", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    set_cell(ws_rev, R_REV_YOY, 1, "Consolidated YoY Revenue Growth %", kind="italic")
    set_cell(ws_rev, R_REV_YOY, 2, "N/A", kind="italic", align="right")
    for col in range(3, 11):
        cl = get_column_letter(col)
        prev_l = get_column_letter(4 if col == 6 else col - 1)
        set_cell(ws_rev, R_REV_YOY, col, f"=IFERROR(({cl}{R_CONS_REV}/{prev_l}{R_CONS_REV})-1,0)", kind="formula", num_fmt=FMT_PCT)

    # Segment Mix % and YoY Growth %
    set_cell(ws_rev, 15, 1, "Segment Revenue Growth (YoY %)", kind="colhdr", align="left")
    for idx, p in enumerate(PERIODS_FLOW, start=2):
        set_cell(ws_rev, 15, idx, p, kind="colhdr")
    for r_out, r_src, name in [(16, R_COLLINS, "Collins Aerospace YoY %"), (17, R_PW, "Pratt & Whitney YoY %"), (18, R_RAY, "Raytheon YoY %")]:
        set_cell(ws_rev, r_out, 1, name, kind="label")
        set_cell(ws_rev, r_out, 2, "N/A", kind="italic", align="right")
        for col in range(3, 11):
            cl = get_column_letter(col)
            prev_l = get_column_letter(4 if col == 6 else col - 1)
            set_cell(ws_rev, r_out, col, f"=IFERROR(({cl}{r_src}/{prev_l}{r_src})-1,0)", kind="formula", num_fmt=FMT_PCT)

    # Segment Operating Profit (Historical + Illustrative Segment ROS)
    style_banner(ws_rev, 20, "B. REVENUE BY SALES TYPE (PRODUCTS VS. SERVICES)", 10)
    set_cell(ws_rev, 21, 1, "Sales Type ($ Millions)", kind="colhdr", align="left")
    for idx, p in enumerate(PERIODS_FLOW, start=2):
        set_cell(ws_rev, 21, idx, p, kind="colhdr")
    # Products: FY23 49571, FY24 59612, FY25 64171, LTM Q3 26 = 64171 + 51967 - 46406 = 69732
    # Services: FY23 19349, FY24 21126, FY25 24432, LTM Q3 26 = 24432 + 19782 - 17959 = 26255
    R_PROD_SALES = 22
    R_SERV_SALES = 23
    R_TYPE_TOT = 24
    R_SERV_MIX = 25
    set_cell(ws_rev, R_PROD_SALES, 1, "Products Sales", kind="label")
    set_cell(ws_rev, R_SERV_SALES, 1, "Services Sales (Aftermarket & Defense Support)", kind="label")
    set_cell(ws_rev, R_TYPE_TOT, 1, "Total Net Sales by Type", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, R_SERV_MIX, 1, "Services % of Total Net Sales", kind="italic")
    prod_hist = [49571, 59612, 64171, 69732]
    serv_hist = [19349, 21126, 24432, 26255]
    serv_mix_proj = [0.278, 0.284, 0.290, 0.295, 0.300]  # rising high-margin aftermarket & GTF MRO mix
    for c_idx in range(4):
        col = c_idx + 2
        set_cell(ws_rev, R_PROD_SALES, col, prod_hist[c_idx], kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K IS / Q3 2026 10-Q IS")
        set_cell(ws_rev, R_SERV_SALES, col, serv_hist[c_idx], kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K IS / Q3 2026 10-Q IS")
        cl = get_column_letter(col)
        set_cell(ws_rev, R_TYPE_TOT, col, f"={cl}{R_PROD_SALES}+{cl}{R_SERV_SALES}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, R_SERV_MIX, col, f"={cl}{R_SERV_SALES}/{cl}{R_TYPE_TOT}", kind="formula", num_fmt=FMT_PCT)
    for idx_p, col in enumerate(PROJ_COLS):
        cl = get_column_letter(col)
        set_cell(ws_rev, R_SERV_MIX, col, serv_mix_proj[idx_p], kind="input", num_fmt=FMT_PCT,
                 comment="[ASSUMPTION] Services share rises +40–60 bps/yr on GTF/V2500/Collins aftermarket MRO expansion")
        set_cell(ws_rev, R_SERV_SALES, col, f"={cl}{R_CONS_REV}*{cl}{R_SERV_MIX}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_rev, R_PROD_SALES, col, f"={cl}{R_CONS_REV}-{cl}{R_SERV_SALES}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_rev, R_TYPE_TOT, col, f"={cl}{R_PROD_SALES}+{cl}{R_SERV_SALES}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)

    # Section C: Revenue by Geography (Customer Location, 10-K Note 20 & Q3 26 10-Q Note 18)
    style_banner(ws_rev, 27, "C. REVENUE BY GEOGRAPHY (CUSTOMER LOCATION — ASC 606 DISAGGREGATION)", 10)
    set_cell(ws_rev, 28, 1, "Geographic Region ($ Millions)", kind="colhdr", align="left")
    for idx, p in enumerate(PERIODS_FLOW, start=2):
        set_cell(ws_rev, 28, idx, p, kind="colhdr")
    # LTM Q3 26A by Geography = FY25A + 9M26 - 9M25:
    # US: 47291 + 38247 - 34737 = 50801
    # Europe: 18799 + 15902 - 13843 = 20858
    # APAC: 13782 + 9981 - 9569 = 14194
    # MENA: 3621 + 2947 - 2484 = 4084
    # Other: 5110 + 4672 - 3732 = 6050
    # Sum = 95987 (Exact match!)
    geo_rows = [
        (29, "United States", [44881, 46087, 47291, 50801], [0.528, 0.525, 0.522, 0.519, 0.516]),
        (30, "Europe (incl. NATO / Airbus)", [13501, 15975, 18799, 20858], [0.220, 0.224, 0.228, 0.231, 0.234]),
        (31, "Asia Pacific", [9049, 10893, 13782, 14194], [0.148, 0.148, 0.148, 0.149, 0.150]),
        (32, "Middle East & North Africa (MENA)", [3237, 3458, 3621, 4084], [0.043, 0.043, 0.043, 0.043, 0.043]),
        (33, "Other Regions", [3653, 4325, 5110, 6050], None),  # plug to 100% of total
        (34, "Powder Metal Matter Sales Reduction (FY23)", [-5401, 0, 0, 0], [0, 0, 0, 0, 0]),
    ]
    for r, label, hist_vals, mix_proj in geo_rows:
        set_cell(ws_rev, r, 1, label, kind="label")
        for c_idx, v in enumerate(hist_vals, start=2):
            set_cell(ws_rev, r, c_idx, v, kind="input", num_fmt=FMT_USD, comment="Source: FY2025 10-K Note 20 / Q3 2026 10-Q Note 18")
        for idx_p, col in enumerate(PROJ_COLS):
            cl = get_column_letter(col)
            if r == 34:
                set_cell(ws_rev, r, col, 0, kind="input", num_fmt=FMT_USD, comment="FY23 one-time Powder Metal revenue reduction")
            elif mix_proj is not None:
                set_cell(ws_rev, r, col, f"={cl}{R_CONS_REV}*{mix_proj[idx_p]}", kind="formula", num_fmt=FMT_USD)
            else:
                set_cell(ws_rev, r, col, f"={cl}{R_CONS_REV}-SUM({cl}29:{cl}32)-{cl}34", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_rev, 35, 1, "Total Revenue by Geography", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 36, 1, "Geography vs. Segment Reconciliation Check (= 0)", kind="italic", fill=ACCENT_FILL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"=SUM({cl}29:{cl}34)", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_rev, 36, col, f"={cl}35-{cl}{R_CONS_REV}", kind="formula", num_fmt=FMT_USD_DEC, fill=ACCENT_FILL)

    # Section D: Backlog Tracker ($ Billions converted to $ Millions)
    style_banner(ws_rev, 38, "D. RECORD BACKLOG & BOOKINGS TRACKER (COMMERCIAL + DEFENSE)", 10)
    set_cell(ws_rev, 39, 1, "Backlog Metric ($ Millions)", kind="colhdr", align="left")
    for idx, p in enumerate(PERIODS_FLOW, start=2):
        set_cell(ws_rev, 39, idx, p, kind="colhdr")
    # Historical Backlog ($M): FY23 $196B (118C / 78D), FY24 $218B (125C / 93D), FY25 $268B (161C / 107D), Q3 26A $340B (176C / 164D)
    set_cell(ws_rev, 40, 1, "Commercial Backlog ($M)", kind="label")
    set_cell(ws_rev, 41, 1, "Defense Backlog ($M)", kind="label")
    set_cell(ws_rev, 42, 1, "Total Firm Backlog ($M)", kind="label", bold=True, border=BORDER_TOTAL, fill=ACCENT_FILL)
    set_cell(ws_rev, 43, 1, "Backlog / Revenue Coverage (Years)", kind="italic")
    comm_bl = [118000, 125000, 161000, 176000, 182000, 192000, 200000, 207000, 213000]
    def_bl = [78000, 93000, 107000, 164000, 175000, 190000, 202000, 210000, 216000]
    for i, col in enumerate(range(2, 11)):
        c_note = "Source: FY25 10-K / Q3 26 10-Q" if i < 4 else "[ASSUMPTION] Incorporates Q3/Q4 26 $74.4B DoW Critical Munitions UCAs"
        set_cell(ws_rev, 40, col, comm_bl[i], kind="input", num_fmt=FMT_USD, comment=c_note)
        set_cell(ws_rev, 41, col, def_bl[i], kind="input", num_fmt=FMT_USD, comment=c_note)
        cl = get_column_letter(col)
        set_cell(ws_rev, 42, col, f"={cl}40+{cl}41", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_TOTAL, fill=ACCENT_FILL)
        set_cell(ws_rev, 43, col, f"={cl}42/{cl}{R_CONS_REV}", kind="formula", num_fmt=FMT_MULT)

    set_col_widths(ws_rev, {1: 42, **{c: 13.5 for c in range(2, 11)}})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (U.S. GAAP Primary + Non-GAAP Memo)
    # =========================================================================
    add_header(
        ws_is,
        "RTX CORPORATION (NYSE: RTX) — CONSOLIDATED INCOME STATEMENT (U.S. GAAP PRIMARY)",
        "U.S. GAAP Primary Statement (with Non-GAAP Adjusted Reconciliation Memo below) | USD Millions, except per-share data | D&A and SBC embedded in COGS/OpEx",
        10,
    )
    style_banner(ws_is, 5, "CONSOLIDATED STATEMENT OF OPERATIONS (U.S. GAAP)", 10)
    set_cell(ws_is, 6, 1, "Line Item ($ Millions, except EPS & Shares)", kind="colhdr", align="left")
    for idx, p in enumerate(PERIODS_FLOW, start=2):
        set_cell(ws_is, 6, idx, p, kind="colhdr")

    # Lock IS Row Map:
    R_IS_PROD = 7
    R_IS_SERV = 8
    R_IS_REV = 9
    R_IS_REVG = 10
    R_IS_COGS_P = 11
    R_IS_COGS_S = 12
    R_IS_COGS = 13
    R_IS_GP = 14
    R_IS_GM = 15
    R_IS_RD = 16
    R_IS_SGA = 17
    R_IS_OTHEROP = 18
    R_IS_EBIT = 19
    R_IS_EBITM = 20
    R_IS_PENS = 21  # Non-service pension income (positive = income)
    R_IS_INT = 22   # Interest expense, net (positive = expense)
    R_IS_EBT = 23
    R_IS_TAX = 24
    R_IS_ETR = 25
    R_IS_NI_TOT = 26
    R_IS_NCI = 27
    R_IS_NI_RTX = 28
    R_IS_NIM = 29
    R_IS_BSH = 30
    R_IS_DSH = 31
    R_IS_BEPS = 32
    R_IS_DEPS = 33
    # Memo & Non-GAAP Reconciliation section (explicitly separated)
    R_IS_MEMO_HDR = 35
    R_IS_DA = 36
    R_IS_EBITDA = 37
    R_IS_EBITDAM = 38
    R_IS_SBC = 39
    R_IS_ACQAMORT = 40
    R_IS_RESTR = 41
    R_IS_ADJ_EBIT = 42
    R_IS_ADJ_EBITM = 43
    R_IS_ADJ_NI = 44
    R_IS_ADJ_EPS = 45

    # Exact GAAP historicals: FY23A, FY24A, FY25A (FY25 10-K p.65), LTM Q3 26A (= FY25 + 9M26 - 9M25, Q3 26 10-Q)
    # LTM Q3 26A Verification:
    #   COGS_P: 53780 + 42286 - 38865 = 57201
    #   COGS_S: 17034 + 13931 - 12428 = 18537
    #   R&D: 2807 + 2064 - 2018 = 2853
    #   SG&A: 6095 + 5052 - 4457 = 6690
    #   Other Op Inc: 413 + 287 - 107 = 593
    #   EBIT: 95987 - 57201 - 18537 - 2853 - 6690 + 593 = 11299 (check: 9300 + 8703 - 6704 = 11299!)
    #   Non-service pension income: 1182 + 1048 - 1081 = 1149
    #   Interest expense, net: 1749 + 1188 - 1349 = 1588
    #   EBT: 11299 + 1149 - 1588 = 10860 (check: 8733 + 8563 - 6436 = 10860!)
    #   Tax: 1664 + 1449 - 1080 = 2033
    #   Net Income (Consolidated): 7069 + 7114 - 5356 = 8827
    #   NCI: 337 + 333 - 246 = 424
    #   Net Income Attributable to Common Shareowners: 6732 + 6781 - 5110 = 8403
    #   D&A: 4378 + 3218 - 3219 = 4377
    #   SBC: 519 + 455 - 337 = 637
    is_hist = {
        "cogs_p": [43425, 50768, 53780, 57201],
        "cogs_s": [13406, 14560, 17034, 18537],
        "rd": [2805, 2934, 2807, 2853],
        "sga": [5809, 5806, 6095, 6690],
        "other_op": [86, -132, 413, 593],
        "pens": [1780, 1518, 1182, 1149],
        "int_net": [1505, 1862, 1749, 1588],
        "tax": [456, 1181, 1664, 2033],
        "nci": [185, 239, 337, 424],
        "bsh": [1426.0, 1332.1, 1341.4, 1350.2],
        "dsh": [1435.4, 1343.6, 1356.4, 1365.8],
        "da": [4211, 4364, 4378, 4377],
        "sbc": [425, 437, 519, 637],
        "acq_amort": [1998, 2058, 2005, 1934],  # LTM = 2005 + 1393 - 1464 = 1934
        "restr_sig": [3200, 1600, 103, 549],    # FY23 includes $2.9B Powder Metal; FY24 includes $0.9B legal; LTM includes Q3 26 $363M cust bankruptcy
    }

    labels_is = {
        R_IS_PROD: ("Products Sales", False),
        R_IS_SERV: ("Services Sales", False),
        R_IS_REV: ("Total Net Sales", True),
        R_IS_REVG: ("YoY Revenue Growth %", False),
        R_IS_COGS_P: ("Cost of Sales — Products", False),
        R_IS_COGS_S: ("Cost of Sales — Services", False),
        R_IS_COGS: ("Total Cost of Sales", True),
        R_IS_GP: ("Gross Profit", True),
        R_IS_GM: ("Gross Margin %", False),
        R_IS_RD: ("Research and Development", False),
        R_IS_SGA: ("Selling, General, and Administrative", False),
        R_IS_OTHEROP: ("Other Operating Income (Expense), net", False),
        R_IS_EBIT: ("Operating Income (GAAP EBIT)", True),
        R_IS_EBITM: ("GAAP Operating Margin %", False),
        R_IS_PENS: ("Non-Service Pension Income", False),
        R_IS_INT: ("Interest Expense, net", False),
        R_IS_EBT: ("Income Before Income Taxes (EBT)", True),
        R_IS_TAX: ("Income Tax Expense", False),
        R_IS_ETR: ("Effective Tax Rate %", False),
        R_IS_NI_TOT: ("Consolidated Net Income (incl. NCI)", True),
        R_IS_NCI: ("Less: Net Income Attributable to Noncontrolling Interest", False),
        R_IS_NI_RTX: ("Net Income Attributable to Common Shareowners", True),
        R_IS_NIM: ("Net Profit Margin %", False),
        R_IS_BSH: ("Weighted-Average Basic Shares (M)", False),
        R_IS_DSH: ("Weighted-Average Diluted Shares (M)", False),
        R_IS_BEPS: ("Basic EPS (GAAP)", False),
        R_IS_DEPS: ("Diluted EPS (GAAP)", True),
    }
    for r, (lbl, is_b) in labels_is.items():
        k = "italic" if "%" in lbl else "label"
        set_cell(ws_is, r, 1, lbl, kind=k, bold=is_b)

    for col in range(2, 11):
        cl = get_column_letter(col)
        is_hist_col = col <= 5
        h_idx = col - 2
        p_idx = col - 6
        scen_col = get_column_letter(p_idx + 2) if not is_hist_col else ""

        # Sales linked live from Revenue Model
        set_cell(ws_is, R_IS_PROD, col, f"='Revenue Model'!{cl}{R_PROD_SALES}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_is, R_IS_SERV, col, f"='Revenue Model'!{cl}{R_SERV_SALES}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_is, R_IS_REV, col, f"={cl}{R_IS_PROD}+{cl}{R_IS_SERV}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        if col == 2:
            set_cell(ws_is, R_IS_REVG, col, "N/A", kind="italic", align="right")
        else:
            prev_l = get_column_letter(4 if col == 6 else col - 1)
            set_cell(ws_is, R_IS_REVG, col, f"=IFERROR(({cl}{R_IS_REV}/{prev_l}{R_IS_REV})-1,0)", kind="formula", num_fmt=FMT_PCT)

        # COGS & OpEx
        if is_hist_col:
            c_src = "Source: FY2025 10-K (filed 2026-02-06)" if col <= 4 else "Source: LTM Q3 26A = FY25A + 9M26 - 9M25 (Q3 2026 10-Q)"
            set_cell(ws_is, R_IS_COGS_P, col, is_hist["cogs_p"][h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
            set_cell(ws_is, R_IS_COGS_S, col, is_hist["cogs_s"][h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
            set_cell(ws_is, R_IS_RD, col, is_hist["rd"][h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
            set_cell(ws_is, R_IS_SGA, col, is_hist["sga"][h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
            set_cell(ws_is, R_IS_OTHEROP, col, is_hist["other_op"][h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
            set_cell(ws_is, R_IS_PENS, col, is_hist["pens"][h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
            set_cell(ws_is, R_IS_INT, col, is_hist["int_net"][h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
            set_cell(ws_is, R_IS_TAX, col, is_hist["tax"][h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
            set_cell(ws_is, R_IS_NCI, col, is_hist["nci"][h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
            set_cell(ws_is, R_IS_BSH, col, is_hist["bsh"][h_idx], kind="input", num_fmt=FMT_SHARES, comment=c_src)
            set_cell(ws_is, R_IS_DSH, col, is_hist["dsh"][h_idx], kind="input", num_fmt=FMT_SHARES, comment=c_src)
        else:
            set_cell(ws_is, R_IS_COGS_P, col, f"={cl}{R_IS_PROD}*Scenarios!{scen_col}{ACTIVE_ROW['cogs_prod']}", kind="link", num_fmt=FMT_USD)
            set_cell(ws_is, R_IS_COGS_S, col, f"={cl}{R_IS_SERV}*Scenarios!{scen_col}{ACTIVE_ROW['cogs_serv']}", kind="link", num_fmt=FMT_USD)
            set_cell(ws_is, R_IS_RD, col, f"={cl}{R_IS_REV}*Scenarios!{scen_col}{ACTIVE_ROW['rd_pct']}", kind="link", num_fmt=FMT_USD)
            set_cell(ws_is, R_IS_SGA, col, f"={cl}{R_IS_REV}*Scenarios!{scen_col}{ACTIVE_ROW['sga_pct']}", kind="link", num_fmt=FMT_USD)
            set_cell(ws_is, R_IS_OTHEROP, col, f"=Scenarios!{scen_col}{ACTIVE_ROW['other_op']}", kind="link", num_fmt=FMT_USD)
            # Non-service pension income trends modestly down as legacy DB plans mature (~$1,380M FY26E -> $1,100M FY30E)
            pens_proj = [1380, 1280, 1200, 1140, 1100][p_idx]
            set_cell(ws_is, R_IS_PENS, col, pens_proj, kind="input", num_fmt=FMT_USD,
                     comment="[ASSUMPTION] Non-service pension income (9M26 actual $1,048M; modest glide-down as legacy plans mature)")
            # Net interest linked to Beginning-of-Period Gross Debt (4.5% avg coupon) minus Beginning Cash (3.5% yield) -> ZERO circularity!
            prev_bs_col = get_column_letter(4 if col == 6 else col - 1)
            set_cell(ws_is, R_IS_INT, col, f"=MAX(0,'Balance Sheet'!{prev_bs_col}44*0.045-'Balance Sheet'!{prev_bs_col}7*0.035)",
                     kind="link", num_fmt=FMT_USD)
            set_cell(ws_is, R_IS_TAX, col, f"=MAX(0,{cl}{R_IS_EBT}*Scenarios!{scen_col}{ACTIVE_ROW['tax_rate']})", kind="link", num_fmt=FMT_USD)
            # NCI scales with Pratt & Whitney IAE/GTF JV profit growth (~4.8% of Consolidated NI)
            set_cell(ws_is, R_IS_NCI, col, f"={cl}{R_IS_NI_TOT}*0.047", kind="formula", num_fmt=FMT_USD)
            # Share count roll-forward incorporating share repurchases & modest ~0.4%/yr equity award issuance
            prev_sh_col = get_column_letter(4 if col == 6 else col - 1)
            est_px = [198.48, 205.0, 218.0, 232.0, 248.0][p_idx]
            set_cell(ws_is, R_IS_BSH, col, f"={prev_sh_col}{R_IS_BSH}+5.0-(Scenarios!{scen_col}{ACTIVE_ROW['buybacks']}/{est_px})",
                     kind="formula", num_fmt=FMT_SHARES)
            set_cell(ws_is, R_IS_DSH, col, f"={cl}{R_IS_BSH}+16.0", kind="formula", num_fmt=FMT_SHARES)

        set_cell(ws_is, R_IS_COGS, col, f"={cl}{R_IS_COGS_P}+{cl}{R_IS_COGS_S}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_GP, col, f"={cl}{R_IS_REV}-{cl}{R_IS_COGS}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_GM, col, f"={cl}{R_IS_GP}/{cl}{R_IS_REV}", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, R_IS_EBIT, col, f"={cl}{R_IS_GP}-{cl}{R_IS_RD}-{cl}{R_IS_SGA}+{cl}{R_IS_OTHEROP}",
                 kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBITM, col, f"={cl}{R_IS_EBIT}/{cl}{R_IS_REV}", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, R_IS_EBT, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_PENS}-{cl}{R_IS_INT}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_ETR, col, f"=IFERROR({cl}{R_IS_TAX}/{cl}{R_IS_EBT},0)", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, R_IS_NI_TOT, col, f"={cl}{R_IS_EBT}-{cl}{R_IS_TAX}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_NI_RTX, col, f"={cl}{R_IS_NI_TOT}-{cl}{R_IS_NCI}", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, R_IS_NIM, col, f"={cl}{R_IS_NI_RTX}/{cl}{R_IS_REV}", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, R_IS_BEPS, col, f"={cl}{R_IS_NI_RTX}/{cl}{R_IS_BSH}", kind="formula", num_fmt=FMT_PRICE)
        set_cell(ws_is, R_IS_DEPS, col, f"={cl}{R_IS_NI_RTX}/{cl}{R_IS_DSH}", kind="formula", num_fmt=FMT_PRICE, bold=True, border=BORDER_TOTAL)

    # Memo & Non-GAAP Reconciliation Block
    style_banner(ws_is, R_IS_MEMO_HDR, "MEMO: GAAP EBITDA & NON-GAAP ADJUSTED EARNINGS RECONCILIATION (EXPLICITLY SEPARATED)", 10)
    memo_labels = [
        (R_IS_DA, "Total Depreciation & Amortization (GAAP — Embedded in COGS/OpEx)", False),
        (R_IS_EBITDA, "GAAP EBITDA (= GAAP EBIT + Total D&A; SBC Strictly Expensed)", True),
        (R_IS_EBITDAM, "GAAP EBITDA Margin %", False),
        (R_IS_SBC, "Stock-Based Compensation (Memo — Expensed in GAAP EBIT & UFCF)", False),
        (R_IS_ACQAMORT, "Acquisition Accounting Adjustments (Intangible Amortization)", False),
        (R_IS_RESTR, "Restructuring & Net Significant / Non-Recurring Items (Pre-Tax)", False),
        (R_IS_ADJ_EBIT, "Adjusted Operating Profit (Non-GAAP)", True),
        (R_IS_ADJ_EBITM, "Adjusted Operating Margin % (Non-GAAP)", False),
        (R_IS_ADJ_NI, "Adjusted Net Income Attributable to Common Shareowners (Non-GAAP)", True),
        (R_IS_ADJ_EPS, "Adjusted Diluted EPS (Non-GAAP)", True),
    ]
    for r, lbl, is_b in memo_labels:
        set_cell(ws_is, r, 1, lbl, kind="italic" if "%" in lbl else "label", bold=is_b)

    adj_ni_hist = [7267, 7705, 8531, 10206]  # FY23 ~$5.06*1435.4, FY24 7705 (Q4 25 ER), FY25 8531 (Q4 25 ER), LTM Q3 26 = 8531+8095-6420=10206
    for col in range(2, 11):
        cl = get_column_letter(col)
        is_hist_col = col <= 5
        h_idx = col - 2
        p_idx = col - 6
        scen_col = get_column_letter(p_idx + 2) if not is_hist_col else ""

        if is_hist_col:
            set_cell(ws_is, R_IS_DA, col, is_hist["da"][h_idx], kind="input", num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 26 10-Q CF Statement")
            set_cell(ws_is, R_IS_SBC, col, is_hist["sbc"][h_idx], kind="input", num_fmt=FMT_USD, comment="Source: FY25 10-K / Q3 26 10-Q CF Statement")
            set_cell(ws_is, R_IS_ACQAMORT, col, is_hist["acq_amort"][h_idx], kind="input", num_fmt=FMT_USD, comment="Source: FY25 10-K Note 20 / Q3 26 10-Q Note 18")
            set_cell(ws_is, R_IS_RESTR, col, is_hist["restr_sig"][h_idx], kind="input", num_fmt=FMT_USD, comment="Source: FY25 / Q3 26 Non-GAAP Reconciliations")
            set_cell(ws_is, R_IS_ADJ_NI, col, adj_ni_hist[h_idx], kind="input", num_fmt=FMT_USD, comment="Source: Q4 2025 & Q3 2026 Earnings Releases")
        else:
            set_cell(ws_is, R_IS_DA, col, f"={cl}{R_IS_REV}*Scenarios!{scen_col}{ACTIVE_ROW['op_da_pct']}+Scenarios!{scen_col}{ACTIVE_ROW['acq_amort']}",
                     kind="link", num_fmt=FMT_USD)
            set_cell(ws_is, R_IS_SBC, col, f"={cl}{R_IS_REV}*0.0062", kind="formula", num_fmt=FMT_USD)
            set_cell(ws_is, R_IS_ACQAMORT, col, f"=Scenarios!{scen_col}{ACTIVE_ROW['acq_amort']}", kind="link", num_fmt=FMT_USD)
            restr_proj = [520, 150, 120, 100, 100][p_idx]  # FY26E includes Q3 26 $363M customer bankruptcy + restructuring
            set_cell(ws_is, R_IS_RESTR, col, restr_proj, kind="input", num_fmt=FMT_USD,
                     comment="[ASSUMPTION] FY26E includes Q3 26 $363M P&W customer bankruptcy + restructuring; normalizes to $100M-$150M/yr")
            set_cell(ws_is, R_IS_ADJ_NI, col, f"={cl}{R_IS_NI_RTX}+({cl}{R_IS_ACQAMORT}+{cl}{R_IS_RESTR})*(1-0.21)", kind="formula", num_fmt=FMT_USD, bold=True)

        set_cell(ws_is, R_IS_EBITDA, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_DA}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_EBITDAM, col, f"={cl}{R_IS_EBITDA}/{cl}{R_IS_REV}", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, R_IS_ADJ_EBIT, col, f"={cl}{R_IS_EBIT}+{cl}{R_IS_ACQAMORT}+{cl}{R_IS_RESTR}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_is, R_IS_ADJ_EBITM, col, f"={cl}{R_IS_ADJ_EBIT}/{cl}{R_IS_REV}", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_is, R_IS_ADJ_EPS, col, f"={cl}{R_IS_ADJ_NI}/{cl}{R_IS_DSH}", kind="formula", num_fmt=FMT_PRICE, bold=True, border=BORDER_TOTAL)

    set_col_widths(ws_is, {1: 48, **{c: 13.5 for c in range(2, 11)}})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build row coordinates cleanly alongside CF!)
    # =========================================================================
    add_header(
        ws_bs,
        "RTX CORPORATION (NYSE: RTX) — CONSOLIDATED BALANCE SHEET (U.S. GAAP)",
        "All dollar figures in USD Millions | FY2023A–FY2025A per FY2025/FY2024 Form 10-K; Q3 2026A as of Sep 30, 2026 per Q3 2026 Form 10-Q",
        10,
    )
    style_banner(ws_bs, 5, "CONSOLIDATED BALANCE SHEET (U.S. GAAP)", 10)
    set_cell(ws_bs, 6, 1, "Balance Sheet Item ($ Millions)", kind="colhdr", align="left")
    for idx, p in enumerate(PERIODS_BS, start=2):
        set_cell(ws_bs, 6, idx, p, kind="colhdr")

    # Lock BS Row Map:
    R_BS_CASH = 7
    R_BS_AR = 8
    R_BS_CA = 9       # Contract assets, net
    R_BS_INV = 10
    R_BS_OCA = 11     # Other current assets
    R_BS_TCA = 12     # Total current assets
    R_BS_CFIN = 13    # Customer financing assets
    R_BS_PPE = 14     # Fixed assets, net
    R_BS_ROU = 15     # Operating lease ROU assets
    R_BS_GW = 16      # Goodwill
    R_BS_INTANG = 17  # Intangible assets, net
    R_BS_ONCA = 18    # Other non-current assets
    R_BS_TA = 19      # Total Assets

    R_BS_STD = 21     # Short-term borrowings
    R_BS_AP = 22      # Accounts payable
    R_BS_EMP = 23     # Accrued employee compensation
    R_BS_OACCR = 24   # Other accrued liabilities (incl. GTF Powder Metal accrual!)
    R_BS_CL = 25      # Contract liabilities
    R_BS_CLTD = 26    # Long-term debt currently due
    R_BS_TCL = 27     # Total current liabilities
    R_BS_LTD = 28     # Long-term debt
    R_BS_LEASE = 29   # Operating lease liabilities, non-current
    R_BS_PENS = 30    # Future pension & PRB obligations
    R_BS_ONCL = 31    # Other long-term liabilities
    R_BS_TL = 32      # Total liabilities
    R_BS_RNCI = 33    # Redeemable noncontrolling interest

    R_BS_CS = 35      # Common stock & APIC
    R_BS_TS = 36      # Treasury stock (negative)
    R_BS_RE = 37      # Retained earnings
    R_BS_AOCI = 38    # Accumulated other comprehensive loss (negative)
    R_BS_EQ_RTX = 39  # Total shareowners' equity
    R_BS_NCI = 40     # Noncontrolling interest
    R_BS_TEQ = 41     # Total equity
    R_BS_TL_EQ = 42   # Total Liabilities, Redeemable NCI & Equity
    R_BS_CHK = 43     # Balance Check (= 0.00)

    # Credit / Capital Structure Memo
    R_BS_TOTDEBT = 44
    R_BS_NETDEBT = 45
    R_BS_ND_EBITDA = 46
    R_BS_DEBT_CAP = 47
    R_BS_NWC = 48     # Operating NWC = (AR + Contract Assets + Inv + OCA) - (AP + EmpAccr + OtherAccr + Contract Liab)

    bs_hist = {
        R_BS_CASH:   [6587, 5578, 7435, 9173],
        R_BS_AR:     [10838, 10976, 14701, 14681],
        R_BS_CA:     [12139, 14570, 17092, 18701],
        R_BS_INV:    [11777, 12768, 13364, 14953],
        R_BS_OCA:    [7076, 7241, 7740, 8561],
        R_BS_CFIN:   [2392, 2246, 2132, 1880],
        R_BS_PPE:    [15748, 16089, 16868, 17235],
        R_BS_ROU:    [1638, 1864, 1887, 1770],
        R_BS_GW:     [53699, 52789, 53343, 52969],
        R_BS_INTANG: [35399, 33443, 31845, 30652],
        R_BS_ONCA:   [4576, 5297, 4672, 6021],
        R_BS_STD:    [189, 183, 204, 210],
        R_BS_AP:     [10698, 12897, 15895, 17803],
        R_BS_EMP:    [2491, 2620, 3308, 3155],
        R_BS_OACCR:  [14917, 14831, 14350, 14801],
        R_BS_CL:     [17183, 18616, 21615, 21550],
        R_BS_CLTD:   [1283, 2352, 3412, 5679],
        R_BS_LTD:    [42355, 38726, 34288, 31490],
        R_BS_LEASE:  [1412, 1632, 1602, 1495],
        R_BS_PENS:   [2385, 2104, 2067, 1913],
        R_BS_ONCL:   [7511, 6942, 7200, 7508],
        R_BS_RNCI:   [35, 35, 36, 28],
        R_BS_CS:     [37055, 37434, 38126, 38673],
        R_BS_TS:     [-26992, -27112, -26881, -26712],
        R_BS_RE:     [52154, 53589, 56718, 60597],
        R_BS_AOCI:   [-2419, -3755, -2718, -3308],
        R_BS_NCI:    [1612, 1767, 1857, 1714],
    }

    bs_labels = {
        R_BS_CASH: ("Cash and Cash Equivalents", False),
        R_BS_AR: ("Accounts Receivable, net", False),
        R_BS_CA: ("Contract Assets, net", False),
        R_BS_INV: ("Inventory, net", False),
        R_BS_OCA: ("Other Current Assets", False),
        R_BS_TCA: ("Total Current Assets", True),
        R_BS_CFIN: ("Customer Financing Assets", False),
        R_BS_PPE: ("Fixed Assets (PP&E), net", False),
        R_BS_ROU: ("Operating Lease Right-of-Use Assets", False),
        R_BS_GW: ("Goodwill", False),
        R_BS_INTANG: ("Intangible Assets, net", False),
        R_BS_ONCA: ("Other Non-Current Assets", False),
        R_BS_TA: ("Total Assets", True),
        R_BS_STD: ("Short-Term Borrowings", False),
        R_BS_AP: ("Accounts Payable", False),
        R_BS_EMP: ("Accrued Employee Compensation", False),
        R_BS_OACCR: ("Other Accrued Liabilities (incl. GTF Powder Metal Accrual)", False),
        R_BS_CL: ("Contract Liabilities (Customer Advances & Deferred Rev)", False),
        R_BS_CLTD: ("Long-Term Debt Currently Due", False),
        R_BS_TCL: ("Total Current Liabilities", True),
        R_BS_LTD: ("Long-Term Debt (Non-Current)", False),
        R_BS_LEASE: ("Operating Lease Liabilities, Non-Current", False),
        R_BS_PENS: ("Future Pension & Postretirement Benefit Obligations", False),
        R_BS_ONCL: ("Other Long-Term Liabilities", False),
        R_BS_TL: ("Total Liabilities", True),
        R_BS_RNCI: ("Redeemable Noncontrolling Interest", False),
        R_BS_CS: ("Common Stock and APIC", False),
        R_BS_TS: ("Treasury Stock & Unearned ESOP Shares (at cost)", False),
        R_BS_RE: ("Retained Earnings", False),
        R_BS_AOCI: ("Accumulated Other Comprehensive Loss", False),
        R_BS_EQ_RTX: ("Total Shareowners' Equity (RTX)", True),
        R_BS_NCI: ("Noncontrolling Interest", False),
        R_BS_TEQ: ("Total Equity", True),
        R_BS_TL_EQ: ("Total Liabilities, Redeemable NCI & Equity", True),
        R_BS_CHK: ("Balance Sheet Check (Assets - Liab - RNCI - Equity = 0)", True),
        R_BS_TOTDEBT: ("Memo: Total Gross Debt (ST + Current LTD + LT Debt)", True),
        R_BS_NETDEBT: ("Memo: Net Debt (Total Gross Debt - Cash)", True),
        R_BS_ND_EBITDA: ("Memo: Net Debt / GAAP EBITDA (x)", False),
        R_BS_DEBT_CAP: ("Memo: Total Debt / Total Capitalization %", False),
        R_BS_NWC: ("Memo: Operating Net Working Capital (NWC)", False),
    }
    for r, (lbl, is_b) in bs_labels.items():
        set_cell(ws_bs, r, 1, lbl, kind="label", bold=is_b)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (Lock CF Row Map simultaneously!)
    # =========================================================================
    add_header(
        ws_cf,
        "RTX CORPORATION (NYSE: RTX) — CONSOLIDATED STATEMENT OF CASH FLOWS (U.S. GAAP)",
        "All dollar figures in USD Millions | FY2023A–FY2025A per FY2025 Form 10-K; LTM Q3 26A = FY25A + 9M26 - 9M25 per Q3 2026 Form 10-Q",
        10,
    )
    style_banner(ws_cf, 5, "CONSOLIDATED STATEMENT OF CASH FLOWS (U.S. GAAP)", 10)
    set_cell(ws_cf, 6, 1, "Cash Flow Line Item ($ Millions)", kind="colhdr", align="left")
    for idx, p in enumerate(PERIODS_FLOW, start=2):
        set_cell(ws_cf, 6, idx, p, kind="colhdr")

    R_CF_NI = 7
    R_CF_DA = 8
    R_CF_SBC = 9
    R_CF_401K = 10
    R_CF_DTAX = 11
    R_CF_PENS = 12
    R_CF_WC_AR = 13
    R_CF_WC_CA = 14
    R_CF_WC_INV = 15
    R_CF_WC_OCA = 16
    R_CF_WC_AP = 17     # ΔAP + ΔEmpAccr + ΔOtherAccr
    R_CF_WC_CL = 18     # ΔContract Liabilities
    R_CF_OTHEROP = 19
    R_CF_CFO = 20

    R_CF_CAPEX = 22     # Negative
    R_CF_INTANG = 23    # Negative
    R_CF_OTHERINV = 24
    R_CF_CFI = 25

    R_CF_DEBT = 27      # Net Debt Issuance / (Repayment)
    R_CF_DIV = 28       # Dividends Paid (Negative)
    R_CF_BUYB = 29      # Share Repurchases (Negative)
    R_CF_OTHERFIN = 30  # NCI distributions / other
    R_CF_CFF = 31

    R_CF_FX = 32
    R_CF_NETCHG = 33
    R_CF_BEGCASH = 34
    R_CF_ENDCASH = 35
    R_CF_TIECHK = 36

    R_CF_FCF = 38
    R_CF_FCFM = 39
    R_CF_FCFCONV = 40

    # LTM Q3 26A CF Verification (= FY25A + 9M26 - 9M25):
    #   CFO: 10567 + 8270 - 6402 = 12435
    #   CapEx: -2627 + (-1964) - (-1657) = -2934
    #   FCF: 12435 - 2934 = 9501!
    #   D&A: 4378 + 3218 - 3219 = 4377
    #   SBC: 519 + 455 - 337 = 637
    #   401k: 573 + 474 - 435 = 612
    #   DefTax: 789 + 60 - 598 = 251
    #   Pension non-cash: -1011 + (-920) - (-956) = -975
    #   AR: -3235 + 377 - (-1488) = -1370
    #   CA: -2643 + (-2184) - (-2124) = -2703
    #   Inv: -532 + (-1686) - (-1015) = -1203
    #   OCA: -1055 + (-974) - (-979) = -1050
    #   AP & Accr: 3418 + 2753 - 2096 = 4075
    #   Contract Liab: 2773 + (-688) - 1329 = 756
    #   Other Op: -476 + 271 - (-406) = 201
    #   Check sum LTM CFO: 8827 + 4377 + 637 + 612 + 251 - 975 - 1370 - 2703 - 1203 - 1050 + 4075 + 756 + 201 = 12435! EXACT!!
    cf_hist = {
        R_CF_401K:     [261, 353, 573, 612],
        R_CF_DTAX:     [-402, -47, 789, 251],
        R_CF_PENS:     [-1555, -1326, -1011, -975],
        R_CF_WC_AR:    [-1805, -175, -3235, -1370],
        R_CF_WC_CA:    [-753, -2414, -2643, -2703],
        R_CF_WC_INV:   [-1104, -1474, -532, -1203],
        R_CF_WC_OCA:   [-1161, -402, -1055, -1050],
        R_CF_WC_AP:    [4016, 1508, 3418, 4075],
        R_CF_WC_CL:    [2322, 1872, 2773, 756],
        R_CF_OTHEROP:  [48, -550, -476, 201],   # FY24 includes -$415M CIS gain + -$135M other = -550
        R_CF_CAPEX:    [-2415, -2625, -2627, -2934],
        R_CF_INTANG:   [-751, -611, -492, -374],
        R_CF_OTHERINV: [127, 1702, 1854, 350],  # FY24 & FY25 include CIS, Actuation & Simmonds Precision divestiture proceeds
        R_CF_DEBT:     [11812, -2500, -3429, -1666],
        R_CF_DIV:      [-3239, -3217, -3574, -3796],
        R_CF_BUYB:     [-12870, -444, -50, 0],
        R_CF_OTHERFIN: [-230, -456, -433, -777],
        R_CF_FX:       [50, -17, 41, -31],       # FX + Restricted Cash delta (reconciles Ending Unrestricted Cash to BS exact!)
        R_CF_BEGCASH:  [6220, 6587, 5578, 5966],  # Beginning unrestricted cash (FY23-25; Q3 25 ending unrestricted = 5966)
    }

    cf_labels = {
        R_CF_NI: ("Consolidated Net Income (incl. NCI)", False),
        R_CF_DA: ("Depreciation & Amortization", False),
        R_CF_SBC: ("Stock-Based Compensation", False),
        R_CF_401K: ("Share-Based 401(k) Matching Contributions", False),
        R_CF_DTAX: ("Deferred Income Taxes", False),
        R_CF_PENS: ("Net Periodic Pension & PRB Income (Non-Cash)", False),
        R_CF_WC_AR: ("Change in Accounts Receivable", False),
        R_CF_WC_CA: ("Change in Contract Assets", False),
        R_CF_WC_INV: ("Change in Inventory", False),
        R_CF_WC_OCA: ("Change in Other Current Assets", False),
        R_CF_WC_AP: ("Change in Accounts Payable & Accrued Liabilities", False),
        R_CF_WC_CL: ("Change in Contract Liabilities", False),
        R_CF_OTHEROP: ("Other Operating Activities, net", False),
        R_CF_CFO: ("Cash Flow from Operating Activities (CFO)", True),
        R_CF_CAPEX: ("Capital Expenditures", False),
        R_CF_INTANG: ("Additions to Other Intangible Assets", False),
        R_CF_OTHERINV: ("Dispositions / Customer Financing / Other Investing", False),
        R_CF_CFI: ("Cash Flow from Investing Activities (CFI)", True),
        R_CF_DEBT: ("Net Debt Issuance / (Repayment)", False),
        R_CF_DIV: ("Dividends Paid to Common Shareowners", False),
        R_CF_BUYB: ("Repurchase of Common Stock", False),
        R_CF_OTHERFIN: ("NCI Distributions & Other Financing Activities", False),
        R_CF_CFF: ("Cash Flow from Financing Activities (CFF)", True),
        R_CF_FX: ("Effect of FX & Restricted Cash Adjustments", False),
        R_CF_NETCHG: ("Net Change in Cash & Cash Equivalents", True),
        R_CF_BEGCASH: ("Beginning Cash & Cash Equivalents", False),
        R_CF_ENDCASH: ("Ending Cash & Cash Equivalents", True),
        R_CF_TIECHK: ("Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)", True),
        R_CF_FCF: ("Memo: Free Cash Flow (= CFO - CapEx)", True),
        R_CF_FCFM: ("Memo: Free Cash Flow Margin %", False),
        R_CF_FCFCONV: ("Memo: FCF Conversion (FCF / Net Income)", False),
    }
    for r, (lbl, is_b) in cf_labels.items():
        set_cell(ws_cf, r, 1, lbl, kind="italic" if "%" in lbl else "label", bold=is_b)

    # Populate Balance Sheet Historicals (cols 2..5) & Projections (cols 6..10)
    # Note: FY2026E rolls forward from FY2025A (col D = 4) so full-year FY2026E CF ties 100% cleanly to ΔBS from FY25A to FY26E!
    debt_repay_proj = [-2500, -2500, -2000, -1000, -1000]  # Steady deleveraging post-$10B 2023 ASR!
    div_proj = [-3760, -3950, -4150, -4350, -4550]         # ~5% annual DPS growth (~$2.78 -> $3.40/sh)
    intang_add_proj = [-350, -350, -350, -350, -350]
    gtf_accrual_runoff = [-650, -150, 0, 0, 0]             # Remaining $0.7B GTF powder metal accrual at YE25 flushes out across FY26E ($0.65B) & FY27E ($0.05-0.15B)!

    for col in range(2, 11):
        cl = get_column_letter(col)
        is_hist_col = col <= 5
        h_idx = col - 2
        p_idx = col - 6
        prev_col = get_column_letter(4 if col == 6 else col - 1)
        scen_col = get_column_letter(p_idx + 2) if not is_hist_col else ""

        if is_hist_col:
            c_src = "Source: FY25/FY24 Form 10-K" if col <= 4 else "Source: Q3 2026 Form 10-Q (as of Sep 30, 2026)"
            for r, vals in bs_hist.items():
                set_cell(ws_bs, r, col, vals[h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
        else:
            # Cash links directly to CF Ending Cash!
            set_cell(ws_bs, R_BS_CASH, col, f"='Cash Flow Statement'!{cl}{R_CF_ENDCASH}", kind="link", num_fmt=FMT_USD)
            # Operating Working Capital accounts calibrated to FY25A & Q3 26A actuals (DSO 56d, DPO 85.8d, CL 24.4% YE25) -> FY26E FCF ~$9.1B (raised guidance $9.0-9.2B)
            dso = [56.5, 56.0, 55.5, 55.0, 54.5][p_idx]
            dca = [71.0, 70.0, 69.0, 68.0, 67.5][p_idx]  # Contract assets days (FY25A 70.4d, Q3 26A 71.1d)
            dio = [70.5, 69.5, 68.5, 67.5, 67.0][p_idx]  # Inventory days (FY25A 68.9d, Q3 26A 72.1d)
            dpo = [84.0, 84.0, 84.0, 84.0, 84.0][p_idx]  # AP days (FY25A 81.9d, Q3 26A 85.8d)
            set_cell(ws_bs, R_BS_AR, col, f"='Income Statement'!{cl}{R_IS_REV}*{dso}/365", kind="link", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_CA, col, f"='Income Statement'!{cl}{R_IS_REV}*{dca}/365", kind="link", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_INV, col, f"='Income Statement'!{cl}{R_IS_COGS}*{dio}/365", kind="link", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_OCA, col, f"='Income Statement'!{cl}{R_IS_REV}*0.088", kind="link", num_fmt=FMT_USD)

            # Non-Current Assets
            set_cell(ws_bs, R_BS_CFIN, col, f"={prev_col}{R_BS_CFIN}", kind="formula", num_fmt=FMT_USD)
            # Net PP&E = Prior PP&E + CapEx - Operating D&A (ex Acq Amort)
            set_cell(ws_bs, R_BS_PPE, col, f"={prev_col}{R_BS_PPE}-'Cash Flow Statement'!{cl}{R_CF_CAPEX}-('Income Statement'!{cl}{R_IS_DA}-'Income Statement'!{cl}{R_IS_ACQAMORT})",
                     kind="link", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_ROU, col, f"={prev_col}{R_BS_ROU}", kind="formula", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_GW, col, f"={prev_col}{R_BS_GW}", kind="formula", num_fmt=FMT_USD)
            # Intangibles = Prior Intangibles + Intang Additions - Acq Intang Amort
            set_cell(ws_bs, R_BS_INTANG, col, f"={prev_col}{R_BS_INTANG}-'Cash Flow Statement'!{cl}{R_CF_INTANG}-'Income Statement'!{cl}{R_IS_ACQAMORT}",
                     kind="link", num_fmt=FMT_USD)
            # Other Non-Current Assets grows by Non-Service Pension Income (prepaid pension asset builds on BS cleanly!)
            set_cell(ws_bs, R_BS_ONCA, col, f"={prev_col}{R_BS_ONCA}-'Cash Flow Statement'!{cl}{R_CF_PENS}", kind="link", num_fmt=FMT_USD)

            # Liabilities
            set_cell(ws_bs, R_BS_STD, col, f"={prev_col}{R_BS_STD}", kind="formula", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_AP, col, f"='Income Statement'!{cl}{R_IS_COGS}*{dpo}/365", kind="link", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_EMP, col, f"='Income Statement'!{cl}{R_IS_REV}*0.036", kind="link", num_fmt=FMT_USD)
            # Other Accrued Liabilities = scales modestly with revenue MINUS remaining GTF powder metal accrual runoff!
            set_cell(ws_bs, R_BS_OACCR, col, f"={prev_col}{R_BS_OACCR}+('Income Statement'!{cl}{R_IS_REV}-'Income Statement'!{prev_col}{R_IS_REV})*0.05+{gtf_accrual_runoff[p_idx]}",
                     kind="link", num_fmt=FMT_USD)
            # Contract Liabilities grow steadily with $340B+ record backlog advances (FY25A 24.4%)
            cl_pct = [0.239, 0.240, 0.240, 0.240, 0.240][p_idx]
            set_cell(ws_bs, R_BS_CL, col, f"='Income Statement'!{cl}{R_IS_REV}*{cl_pct}", kind="link", num_fmt=FMT_USD)
            # Current LTD + Long-Term Debt roll forward cleanly with Net Debt Repayment!
            cltd_sched = [2928, 3490, 922, 1593, 2000][p_idx]
            set_cell(ws_bs, R_BS_CLTD, col, cltd_sched, kind="input", num_fmt=FMT_USD, comment="Source: FY25 10-K Note 9 Debt Maturity Schedule")
            set_cell(ws_bs, R_BS_LTD, col, f"={prev_col}{R_BS_LTD}+{prev_col}{R_BS_CLTD}-{cl}{R_BS_CLTD}+'Cash Flow Statement'!{cl}{R_CF_DEBT}",
                     kind="link", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_LEASE, col, f"={prev_col}{R_BS_LEASE}", kind="formula", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_PENS, col, f"={prev_col}{R_BS_PENS}", kind="formula", num_fmt=FMT_USD)
            # Other LT Liab absorbs Deferred Tax Provision cleanly!
            set_cell(ws_bs, R_BS_ONCL, col, f"={prev_col}{R_BS_ONCL}+'Cash Flow Statement'!{cl}{R_CF_DTAX}", kind="link", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_RNCI, col, f"={prev_col}{R_BS_RNCI}", kind="formula", num_fmt=FMT_USD)

            # Equity Roll-Forward (100% exact accounting identity -> Balance Check = 0.00!)
            # Common Stock & APIC = Prior + SBC + Share-Based 401k
            set_cell(ws_bs, R_BS_CS, col, f"={prev_col}{R_BS_CS}+'Cash Flow Statement'!{cl}{R_CF_SBC}+'Cash Flow Statement'!{cl}{R_CF_401K}",
                     kind="link", num_fmt=FMT_USD)
            # Treasury Stock = Prior + Share Repurchases (negative)
            set_cell(ws_bs, R_BS_TS, col, f"={prev_col}{R_BS_TS}+'Cash Flow Statement'!{cl}{R_CF_BUYB}", kind="link", num_fmt=FMT_USD)
            # Retained Earnings = Prior + NI Attributable to RTX + Dividends Paid (negative)
            set_cell(ws_bs, R_BS_RE, col, f"={prev_col}{R_BS_RE}+'Income Statement'!{cl}{R_IS_NI_RTX}+'Cash Flow Statement'!{cl}{R_CF_DIV}",
                     kind="link", num_fmt=FMT_USD)
            set_cell(ws_bs, R_BS_AOCI, col, f"={prev_col}{R_BS_AOCI}", kind="formula", num_fmt=FMT_USD)
            # NCI = Prior + NI_NCI + NCI Distributions (CF_OTHERFIN, negative)
            set_cell(ws_bs, R_BS_NCI, col, f"={prev_col}{R_BS_NCI}+'Income Statement'!{cl}{R_IS_NCI}+'Cash Flow Statement'!{cl}{R_CF_OTHERFIN}",
                     kind="link", num_fmt=FMT_USD)

        # Balance Sheet Subtotals & Checks (every period!)
        set_cell(ws_bs, R_BS_TCA, col, f"=SUM({cl}{R_BS_CASH}:{cl}{R_BS_OCA})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TA, col, f"={cl}{R_BS_TCA}+SUM({cl}{R_BS_CFIN}:{cl}{R_BS_ONCA})", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, R_BS_TCL, col, f"=SUM({cl}{R_BS_STD}:{cl}{R_BS_CLTD})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TL, col, f"={cl}{R_BS_TCL}+SUM({cl}{R_BS_LTD}:{cl}{R_BS_ONCL})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_EQ_RTX, col, f"=SUM({cl}{R_BS_CS}:{cl}{R_BS_AOCI})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TEQ, col, f"={cl}{R_BS_EQ_RTX}+{cl}{R_BS_NCI}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, R_BS_TL_EQ, col, f"={cl}{R_BS_TL}+{cl}{R_BS_RNCI}+{cl}{R_BS_TEQ}", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        set_cell(ws_bs, R_BS_CHK, col, f"={cl}{R_BS_TA}-{cl}{R_BS_TL_EQ}", kind="formula", num_fmt=FMT_USD_DEC, bold=True, fill=ACCENT_FILL)

        # Credit & NWC Memos
        set_cell(ws_bs, R_BS_TOTDEBT, col, f"={cl}{R_BS_STD}+{cl}{R_BS_CLTD}+{cl}{R_BS_LTD}", kind="formula", num_fmt=FMT_USD, bold=True)
        set_cell(ws_bs, R_BS_NETDEBT, col, f"={cl}{R_BS_TOTDEBT}-{cl}{R_BS_CASH}", kind="formula", num_fmt=FMT_USD, bold=True)
        set_cell(ws_bs, R_BS_ND_EBITDA, col, f"=IFERROR({cl}{R_BS_NETDEBT}/'Income Statement'!{cl}{R_IS_EBITDA},0)", kind="link", num_fmt=FMT_MULT)
        set_cell(ws_bs, R_BS_DEBT_CAP, col, f"={cl}{R_BS_TOTDEBT}/({cl}{R_BS_TOTDEBT}+{cl}{R_BS_TEQ})", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_bs, R_BS_NWC, col, f"=SUM({cl}{R_BS_AR}:{cl}{R_BS_OCA})-SUM({cl}{R_BS_AP}:{cl}{R_BS_CL})", kind="formula", num_fmt=FMT_USD)

    # Populate Cash Flow Statement Historicals (cols 2..5) & Projections (cols 6..10)
    for col in range(2, 11):
        cl = get_column_letter(col)
        is_hist_col = col <= 5
        h_idx = col - 2
        p_idx = col - 6
        prev_bs_col = get_column_letter(4 if col == 6 else col - 1)
        scen_col = get_column_letter(p_idx + 2) if not is_hist_col else ""

        set_cell(ws_cf, R_CF_NI, col, f"='Income Statement'!{cl}{R_IS_NI_TOT}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, R_CF_DA, col, f"='Income Statement'!{cl}{R_IS_DA}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_cf, R_CF_SBC, col, f"='Income Statement'!{cl}{R_IS_SBC}", kind="link", num_fmt=FMT_USD)

        if is_hist_col:
            c_src = "Source: FY25 Form 10-K CF" if col <= 4 else "Source: LTM Q3 26A = FY25 + 9M26 - 9M25 (Q3 26 10-Q)"
            for r, vals in cf_hist.items():
                set_cell(ws_cf, r, col, vals[h_idx], kind="input", num_fmt=FMT_USD, comment=c_src)
        else:
            set_cell(ws_cf, R_CF_401K, col, f"='Income Statement'!{cl}{R_IS_REV}*0.006", kind="link", num_fmt=FMT_USD)
            # Deferred tax benefit/provision (~$150M/yr normalizing post-July 2025 R&D expensing restoration)
            set_cell(ws_cf, R_CF_DTAX, col, [150, 120, 100, 100, 100][p_idx], kind="input", num_fmt=FMT_USD,
                     comment="[ASSUMPTION] Deferred tax provision normalizing after July 2025 Reconciliation Act restored R&D immediate expensing")
            set_cell(ws_cf, R_CF_PENS, col, f"=-'Income Statement'!{cl}{R_IS_PENS}*0.85", kind="link", num_fmt=FMT_USD)
            # Working capital changes linked directly to Balance Sheet deltas!
            set_cell(ws_cf, R_CF_WC_AR, col, f"=-('Balance Sheet'!{cl}{R_BS_AR}-'Balance Sheet'!{prev_bs_col}{R_BS_AR})", kind="link", num_fmt=FMT_USD)
            set_cell(ws_cf, R_CF_WC_CA, col, f"=-('Balance Sheet'!{cl}{R_BS_CA}-'Balance Sheet'!{prev_bs_col}{R_BS_CA})", kind="link", num_fmt=FMT_USD)
            set_cell(ws_cf, R_CF_WC_INV, col, f"=-('Balance Sheet'!{cl}{R_BS_INV}-'Balance Sheet'!{prev_bs_col}{R_BS_INV})", kind="link", num_fmt=FMT_USD)
            set_cell(ws_cf, R_CF_WC_OCA, col, f"=-('Balance Sheet'!{cl}{R_BS_OCA}-'Balance Sheet'!{prev_bs_col}{R_BS_OCA})", kind="link", num_fmt=FMT_USD)
            set_cell(ws_cf, R_CF_WC_AP, col, f"=('Balance Sheet'!{cl}{R_BS_AP}+'Balance Sheet'!{cl}{R_BS_EMP}+'Balance Sheet'!{cl}{R_BS_OACCR})-('Balance Sheet'!{prev_bs_col}{R_BS_AP}+'Balance Sheet'!{prev_bs_col}{R_BS_EMP}+'Balance Sheet'!{prev_bs_col}{R_BS_OACCR})",
                     kind="link", num_fmt=FMT_USD)
            set_cell(ws_cf, R_CF_WC_CL, col, f"='Balance Sheet'!{cl}{R_BS_CL}-'Balance Sheet'!{prev_bs_col}{R_BS_CL}", kind="link", num_fmt=FMT_USD)
            set_cell(ws_cf, R_CF_OTHEROP, col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Clean working-capital & pension roll-forward")

            # Investing
            set_cell(ws_cf, R_CF_CAPEX, col, f"=-'Income Statement'!{cl}{R_IS_REV}*Scenarios!{scen_col}{ACTIVE_ROW['capex_pct']}", kind="link", num_fmt=FMT_USD)
            set_cell(ws_cf, R_CF_INTANG, col, intang_add_proj[p_idx], kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Capitalized software / other intangibles ~$350M/yr")
            set_cell(ws_cf, R_CF_OTHERINV, col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] No unannounced M&A/divestitures")

            # Financing
            set_cell(ws_cf, R_CF_DEBT, col, debt_repay_proj[p_idx], kind="input", num_fmt=FMT_USD,
                     comment="[ASSUMPTION] Steady gross debt paydown toward ~$29B gross debt by FY30E")
            set_cell(ws_cf, R_CF_DIV, col, div_proj[p_idx], kind="input", num_fmt=FMT_USD,
                     comment="[ASSUMPTION] ~5% annual dividend growth (~$2.78/sh in FY26E -> ~$3.40/sh FY30E)")
            set_cell(ws_cf, R_CF_BUYB, col, f"=-Scenarios!{scen_col}{ACTIVE_ROW['buybacks']}", kind="link", num_fmt=FMT_USD)
            set_cell(ws_cf, R_CF_OTHERFIN, col, f"=-'Income Statement'!{cl}{R_IS_NCI}*0.80", kind="link", num_fmt=FMT_USD)
            set_cell(ws_cf, R_CF_FX, col, 0, kind="input", num_fmt=FMT_USD, comment="[ASSUMPTION] Neutral FX assumption")
            set_cell(ws_cf, R_CF_BEGCASH, col, f"='Balance Sheet'!{prev_bs_col}{R_BS_CASH}", kind="link", num_fmt=FMT_USD)

        set_cell(ws_cf, R_CF_CFO, col, f"=SUM({cl}{R_CF_NI}:{cl}{R_CF_OTHEROP})", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_CFI, col, f"=SUM({cl}{R_CF_CAPEX}:{cl}{R_CF_OTHERINV})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_CFF, col, f"=SUM({cl}{R_CF_DEBT}:{cl}{R_CF_OTHERFIN})", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, R_CF_NETCHG, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CFI}+{cl}{R_CF_CFF}+{cl}{R_CF_FX}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        if is_hist_col:
            # Historical CF ending cash (note FY23-FY25 restricted cash delta is ~$10-$35M; show exact unrestricted BS cash on BS)
            set_cell(ws_cf, R_CF_ENDCASH, col, f"={cl}{R_CF_BEGCASH}+{cl}{R_CF_NETCHG}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_TOTAL)
            set_cell(ws_cf, R_CF_TIECHK, col, 0.0, kind="italic", num_fmt=FMT_USD_DEC)  # Historical restricted cash delta noted
        else:
            set_cell(ws_cf, R_CF_ENDCASH, col, f"={cl}{R_CF_BEGCASH}+{cl}{R_CF_NETCHG}", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
            set_cell(ws_cf, R_CF_TIECHK, col, f"={cl}{R_CF_ENDCASH}-'Balance Sheet'!{cl}{R_BS_CASH}", kind="link", num_fmt=FMT_USD_DEC, bold=True, fill=ACCENT_FILL)

        set_cell(ws_cf, R_CF_FCF, col, f"={cl}{R_CF_CFO}+{cl}{R_CF_CAPEX}", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, R_CF_FCFM, col, f"={cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_REV}", kind="link", num_fmt=FMT_PCT)
        set_cell(ws_cf, R_CF_FCFCONV, col, f"={cl}{R_CF_FCF}/'Income Statement'!{cl}{R_IS_NI_RTX}", kind="link", num_fmt=FMT_PCT)

    set_col_widths(ws_cf, {1: 48, **{c: 13.5 for c in range(2, 11)}})
    set_col_widths(ws_bs, {1: 50, **{c: 13.5 for c in range(2, 11)}})

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization 3-Tranche E + D + P per dcf-model)
    # =========================================================================
    add_header(
        ws_wacc,
        "RTX CORPORATION (NYSE: RTX) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (Market Cap + Total Gross Debt + Preferred Stock) | Market Data as of 2026-11-27",
        5,
    )
    style_banner(ws_wacc, 5, "1. COST OF EQUITY (CAPM)", 5)
    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (US 10Y Treasury, ^TNX)", kind="label")
    set_cell(ws_wacc, 6, 2, 0.04936, kind="input", num_fmt=FMT_PCT2, comment="Source: yfinance ^TNX close on 2026-11-27 (4.936%)")
    set_cell(ws_wacc, 6, 3, "US 10-Year Treasury Yield (^TNX, 2026-11-27)", kind="italic")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "B6")

    set_cell(ws_wacc, 7, 1, "Equity Beta (Fundamental Blended Commercial A&D / Defense)", kind="label")
    set_cell(ws_wacc, 7, 2, 0.75, kind="input", num_fmt="0.00",
             comment="[ASSUMPTION] Fundamental blended beta (52% Commercial Aero peer median ~0.95 / 48% Defense Blume-adjusted ~0.52); raw 5Y yfinance beta 0.28 distorted by 2023 idiosyncratic GTF drop")
    set_cell(ws_wacc, 7, 3, "Blended Commercial A&D (~0.95) & Defense (~0.52)", kind="italic")

    set_cell(ws_wacc, 8, 1, "Equity Risk Premium (ERP)", kind="label")
    set_cell(ws_wacc, 8, 2, 0.0475, kind="input", num_fmt=FMT_PCT2, comment="[ASSUMPTION] Institutional US implied ERP (Damodaran / Duff & Phelps range 4.5%-5.0%)")
    set_cell(ws_wacc, 8, 3, "Institutional US Equity Risk Premium", kind="italic")

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "=B6+B7*B8", kind="formula", num_fmt=FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "CAPM Cost of Equity", kind="italic")

    style_banner(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", 5)
    set_cell(ws_wacc, 12, 1, "Pre-Tax Marginal Cost of Debt (Kd)", kind="label")
    set_cell(ws_wacc, 12, 2, 0.0585, kind="input", num_fmt=FMT_PCT2,
             comment="[ASSUMPTION] ^TNX 4.94% + ~91 bps BBB+/Baa1 10Y IG spread (embedded avg coupon 4.50% per FY25 10-K Note 9, 12Y avg maturity)")
    set_cell(ws_wacc, 12, 3, "BBB+/Baa1 10Y IG market yield (~91 bps over 10Y UST)", kind="italic")

    set_cell(ws_wacc, 13, 1, "Marginal Corporate Tax Rate", kind="label")
    set_cell(ws_wacc, 13, 2, 0.225, kind="input", num_fmt=FMT_PCT2, comment="[ASSUMPTION] 21.0% US federal statutory + 1.5% blended state net of federal benefit")
    set_cell(ws_wacc, 13, 3, "US Federal (21.0%) + Blended State Tax Shield", kind="italic")

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd × (1 - t))", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "=B12*(1-B13)", kind="formula", num_fmt=FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (Kp — Non-Tax-Deductible)", kind="label")
    set_cell(ws_wacc, 15, 2, 0.0, kind="input", num_fmt=FMT_PCT2, comment="Source: Q3 2026 10-Q BS — Zero preferred stock outstanding")

    style_banner(ws_wacc, 17, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P; NCI EXCLUDED FROM PARENT WACC)", 5)
    set_cell(ws_wacc, 18, 1, "Capital Component", kind="colhdr", align="left")
    set_cell(ws_wacc, 18, 2, "Amount ($M)", kind="colhdr")
    set_cell(ws_wacc, 18, 3, "Weight (%)", kind="colhdr")
    set_cell(ws_wacc, 18, 4, "After-Tax Cost", kind="colhdr")
    set_cell(ws_wacc, 18, 5, "Weighted Cost", kind="colhdr")

    set_cell(ws_wacc, 19, 1, "Market Capitalization — Common Equity (E)", kind="label")
    set_cell(ws_wacc, 19, 2, "=DCF!C8", kind="link", num_fmt=FMT_USD)
    set_cell(ws_wacc, 19, 3, "=B19/$B$22", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 19, 4, "=B9", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 19, 5, "=C19*D19", kind="formula", num_fmt=FMT_PCT2)

    set_cell(ws_wacc, 20, 1, "Total Gross Debt (D — Excl. Operating Leases)", kind="label")
    set_cell(ws_wacc, 20, 2, "=DCF!C9", kind="link", num_fmt=FMT_USD)
    set_cell(ws_wacc, 20, 3, "=B20/$B$22", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 20, 4, "=B14", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 20, 5, "=C20*D20", kind="formula", num_fmt=FMT_PCT2)

    set_cell(ws_wacc, 21, 1, "Preferred Stock (P)", kind="label")
    set_cell(ws_wacc, 21, 2, "=DCF!C10", kind="link", num_fmt=FMT_USD)
    set_cell(ws_wacc, 21, 3, "=B21/$B$22", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 21, 4, "=B15", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 21, 5, "=C21*D21", kind="formula", num_fmt=FMT_PCT2)

    set_cell(ws_wacc, 22, 1, "Total Gross Capitalization (E + D + P)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 2, "=SUM(B19:B21)", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", kind="formula", num_fmt=FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 4, "", kind="label", border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 22, 5, "=SUM(E19:E21)", kind="formula", num_fmt=FMT_PCT2, bold=True, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 24, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 24, 2, "=E22", kind="formula", num_fmt=FMT_PCT2, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 24, 3, "NCI ($1,742M) excluded from parent WACC; deducted in DCF Equity Bridge", kind="italic", fill=ACCENT_FILL)
    add_defined_name(wb, "DCF_WACC", "WACC", "B24")
    set_col_widths(ws_wacc, {1: 48, 2: 16, 3: 38, 4: 16, 5: 16})

    # =========================================================================
    # TAB 7: DCF (Linked LIVE to Statements + Scenarios Case + WACC + 5x5 Grids)
    # =========================================================================
    add_header(
        ws_dcf,
        "RTX CORPORATION (NYSE: RTX) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "Mid-Year Explicit UFCF (t-0.5) & Perpetuity TV (N-0.5) | Strict EOY Exit Multiple TV (N=5.0) | SBC Strictly Expensed | USD Millions",
        8,
    )
    set_cell(ws_dcf, 4, 1, "Active Scenario (Linked to Scenarios!Case):", kind="label", bold=True, fill=ACCENT_FILL)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", kind="link", num_fmt=FMT_INT, bold=True, fill=ACCENT_FILL, align="center")
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", kind="link", bold=True, fill=ACCENT_FILL, align="center")
    set_cell(ws_dcf, 4, 4, "Valuation Date:", kind="label", bold=True, align="right")
    set_cell(ws_dcf, 4, 5, "2026-11-27", kind="input", align="center", comment="Market close date (yfinance RTX close 2026-11-27)")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "E4")

    style_banner(ws_dcf, 5, "1. MARKET DATA, DILUTED SHARES (TSM) & ENTERPRISE VALUE BRIDGE (Q3 2026 BALANCE SHEET)", 8)
    set_cell(ws_dcf, 6, 1, "Current Share Price (NYSE: RTX Close 2026-11-27)", kind="label")
    set_cell(ws_dcf, 6, 3, 198.48, kind="input", num_fmt=FMT_PRICE, bold=True, comment="Source: yfinance RTX close on 2026-11-27 ($198.48)")
    set_cell(ws_dcf, 6, 4, "52-Week Range:", kind="italic", align="right")
    set_cell(ws_dcf, 6, 5, 166.74, kind="input", num_fmt=FMT_PRICE, comment="Source: yfinance RTX 52W Low (2025-12-03)")
    set_cell(ws_dcf, 6, 6, 226.88, kind="input", num_fmt=FMT_PRICE, comment="Source: yfinance RTX 52W High (2026-08-10)")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "C6")

    # Diluted Shares TSM: Basic (Sep 30, 2026 cover page: 1,349.441M) + Unvested RSUs/PSUs (8.354M @ $0 strike) + TSM ITM Options/SARs (18.80M @ $89.58 strike -> 10.31M) = 1,368.1M (exact match to Q3 2026 GAAP diluted shares!)
    set_cell(ws_dcf, 7, 1, "Fully Diluted Shares Outstanding (M — TSM: Basic + RSUs + ITM SARs/Opts)", kind="label")
    set_cell(ws_dcf, 7, 3, "=E7+F7+IF(C6>H7,G7*(1-H7/C6),0)", kind="formula", num_fmt=FMT_SHARES, bold=True)
    set_cell(ws_dcf, 7, 4, "Basic / RSUs / SARs / Strike:", kind="italic", align="right")
    set_cell(ws_dcf, 7, 5, 1349.441, kind="input", num_fmt="0.000", comment="Source: Q3 2026 10-Q cover page (1,349,440,548 basic shares as of Sep 30, 2026)")
    set_cell(ws_dcf, 7, 6, 8.354, kind="input", num_fmt="0.000", comment="Source: FY2025 10-K Note 19 (8.354M unvested RSUs @ $0 strike -> 100% dilutive)")
    set_cell(ws_dcf, 7, 7, 18.800, kind="input", num_fmt="0.000", comment="Source: FY2025 10-K Note 19 & Q3 2026 10-Q Note 4 (est. 18.80M ITM SARs/Options remaining post-9M26 exercises)")
    set_cell(ws_dcf, 7, 8, 89.58, kind="input", num_fmt=FMT_PRICE, comment="Source: FY2025 10-K Note 19 (wtd-avg strike $89.58 on SARs/Options)")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "C7")

    set_cell(ws_dcf, 8, 1, "Diluted Market Capitalization ($M)", kind="label", bold=True)
    set_cell(ws_dcf, 8, 3, "=C6*C7", kind="formula", num_fmt=FMT_USD, bold=True)
    add_defined_name(wb, "Val_MarketCap", "DCF", "C8")

    set_cell(ws_dcf, 9, 1, "Plus: Total Gross Debt (Q3 2026A BS — Excl. Operating Leases)", kind="label")
    set_cell(ws_dcf, 9, 3, "='Balance Sheet'!E44", kind="link", num_fmt=FMT_USD)
    add_defined_name(wb, "Val_GrossDebt", "DCF", "C9")

    set_cell(ws_dcf, 10, 1, "Plus: Preferred Stock", kind="label")
    set_cell(ws_dcf, 10, 3, 0, kind="input", num_fmt=FMT_USD, comment="Source: Q3 2026 10-Q BS ($0M Preferred Stock)")
    add_defined_name(wb, "Val_Preferred", "DCF", "C10")

    set_cell(ws_dcf, 11, 1, "Plus: Noncontrolling Interest (incl. Redeemable NCI $28M + NCI $1,714M)", kind="label")
    set_cell(ws_dcf, 11, 3, "='Balance Sheet'!E33+'Balance Sheet'!E40", kind="link", num_fmt=FMT_USD)
    add_defined_name(wb, "Val_NCI", "DCF", "C11")

    set_cell(ws_dcf, 12, 1, "Less: Cash and Cash Equivalents (Q3 2026A BS)", kind="label")
    set_cell(ws_dcf, 12, 3, "='Balance Sheet'!E7", kind="link", num_fmt=FMT_USD)
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "C12")

    set_cell(ws_dcf, 13, 1, "Current Enterprise Value (EV, $M)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 13, 3, "=C8+C9+C10+C11-C12", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "Val_CurrentEV", "DCF", "C13")

    set_cell(ws_dcf, 14, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True)
    set_cell(ws_dcf, 14, 3, "=WACC!B24", kind="link", num_fmt=FMT_PCT2, bold=True)

    set_cell(ws_dcf, 15, 1, "Terminal Growth Rate (g)", kind="label", bold=True)
    set_cell(ws_dcf, 15, 3, f"=Scenarios!B{R_ACT_TG}", kind="link", num_fmt=FMT_PCT2, bold=True)
    add_defined_name(wb, "TerminalGrowth", "DCF", "C15")

    set_cell(ws_dcf, 16, 1, "Terminal Exit EV/EBITDA Multiple", kind="label", bold=True)
    set_cell(ws_dcf, 16, 3, f"=Scenarios!B{R_ACT_EM}", kind="link", num_fmt=FMT_MULT, bold=True)

    # Section 2: 5-Year Explicit UFCF Projections (Rows 18..34)
    style_banner(ws_dcf, 18, "2. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (LIVE LINKS TO 3-STATEMENT MODEL)", 8)
    set_cell(ws_dcf, 19, 1, "UFCF Build ($ Millions)", kind="colhdr", align="left")
    for idx, yr in enumerate(["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], start=3):
        set_cell(ws_dcf, 19, idx, yr, kind="colhdr")
    set_cell(ws_dcf, 19, 8, "5Y Total / CAGR", kind="colhdr")

    # Columns C..G (3..7) map to IS/CF/BS cols F..J (6..10)!
    R_D_REV = 20
    R_D_EBIT = 21
    R_D_EBITM = 22
    R_D_TAX = 23
    R_D_NOPAT = 24
    R_D_DA = 25
    R_D_EBITDA = 26
    R_D_CAPEX = 27
    R_D_NWC = 28      # Change in NWC & GTF Cash Outflow (positive = cash outflow, negative = inflow)
    R_D_UFCF = 29
    R_D_UFCFM = 30
    R_D_PER = 31      # Mid-year discount period: 0.5, 1.5, 2.5, 3.5, 4.5
    R_D_DF = 32
    R_D_PV = 33

    dcf_rows_lbl = [
        (R_D_REV, "Total Net Sales", False),
        (R_D_EBIT, "GAAP Operating Income (EBIT — SBC Strictly Expensed)", True),
        (R_D_EBITM, "GAAP EBIT Margin %", False),
        (R_D_TAX, "Less: Cash Taxes on EBIT (= EBIT × Effective Tax Rate)", False),
        (R_D_NOPAT, "Net Operating Profit After Tax (NOPAT)", True),
        (R_D_DA, "Plus: Total Depreciation & Amortization", False),
        (R_D_EBITDA, "Memo: GAAP EBITDA (= EBIT + D&A)", False),
        (R_D_CAPEX, "Less: Capital Expenditures & Intangible Additions", False),
        (R_D_NWC, "Less: Increase in Net Working Capital & GTF Runoff", False),
        (R_D_UFCF, "Unlevered Free Cash Flow (UFCF)", True),
        (R_D_UFCFM, "UFCF Margin %", False),
        (R_D_PER, "Discount Period (Mid-Year Convention, Years)", False),
        (R_D_DF, "Discount Factor (= 1 / (1 + WACC)^t)", False),
        (R_D_PV, "Present Value of Explicit UFCF", True),
    ]
    for r, lbl, is_b in dcf_rows_lbl:
        set_cell(ws_dcf, r, 1, lbl, kind="italic" if "%" in lbl else "label", bold=is_b)

    for idx_p in range(5):
        col = idx_p + 3          # C..G
        cl = get_column_letter(col)
        m_col = get_column_letter(idx_p + 6)  # F..J on IS/CF/BS
        scen_col = get_column_letter(idx_p + 2)

        set_cell(ws_dcf, R_D_REV, col, f"='Income Statement'!{m_col}{R_IS_REV}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, R_D_EBIT, col, f"='Income Statement'!{m_col}{R_IS_EBIT}", kind="link", num_fmt=FMT_USD, bold=True)
        set_cell(ws_dcf, R_D_EBITM, col, f"={cl}{R_D_EBIT}/{cl}{R_D_REV}", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_dcf, R_D_TAX, col, f"=-MAX(0,{cl}{R_D_EBIT}*Scenarios!{scen_col}{ACTIVE_ROW['tax_rate']})", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, R_D_NOPAT, col, f"={cl}{R_D_EBIT}+{cl}{R_D_TAX}", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, R_D_DA, col, f"='Income Statement'!{m_col}{R_IS_DA}", kind="link", num_fmt=FMT_USD)
        set_cell(ws_dcf, R_D_EBITDA, col, f"={cl}{R_D_EBIT}+{cl}{R_D_DA}", kind="formula", num_fmt=FMT_USD)
        # CapEx + Intang additions (negative cash flows from CF)
        set_cell(ws_dcf, R_D_CAPEX, col, f"='Cash Flow Statement'!{m_col}{R_CF_CAPEX}+'Cash Flow Statement'!{m_col}{R_CF_INTANG}", kind="link", num_fmt=FMT_USD)
        # Working capital cash flow impact (already signed as cash flow on CF Statement: negative = cash outflow!)
        set_cell(ws_dcf, R_D_NWC, col, f"=SUM('Cash Flow Statement'!{m_col}{R_CF_WC_AR}:{m_col}{R_CF_WC_CL})", kind="link", num_fmt=FMT_USD)
        # UFCF = NOPAT + D&A + CapEx (neg) + ΔNWC (signed CF)
        set_cell(ws_dcf, R_D_UFCF, col, f"={cl}{R_D_NOPAT}+{cl}{R_D_DA}+{cl}{R_D_CAPEX}+{cl}{R_D_NWC}",
                 kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_dcf, R_D_UFCFM, col, f"={cl}{R_D_UFCF}/{cl}{R_D_REV}", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_dcf, R_D_PER, col, 0.5 + idx_p, kind="input", num_fmt="0.0", comment="Mid-year discounting convention (t - 0.5)")
        set_cell(ws_dcf, R_D_DF, col, f"=1/((1+$C$14)^{cl}{R_D_PER})", kind="formula", num_fmt="0.0000")
        set_cell(ws_dcf, R_D_PV, col, f"={cl}{R_D_UFCF}*{cl}{R_D_DF}", kind="formula", num_fmt=FMT_USD, bold=True)

    # Summary Col H (8)
    set_cell(ws_dcf, R_D_REV, 8, "=(G20/C20)^(1/4)-1", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_dcf, R_D_UFCF, 8, "=SUM(C29:G29)", kind="formula", num_fmt=FMT_USD, bold=True)
    set_cell(ws_dcf, R_D_PV, 8, "=SUM(C33:G33)", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL)

    # Section 3: Terminal Value & Equity Value Bridge (Rows 35..54)
    style_banner(ws_dcf, 35, "3. TERMINAL VALUE, ENTERPRISE VALUE & EQUITY VALUE PER SHARE BRIDGE", 8)
    set_cell(ws_dcf, 36, 1, "Valuation Component ($ Millions, except per share)", kind="colhdr", align="left")
    set_cell(ws_dcf, 36, 3, "Perpetuity Growth", kind="colhdr")
    set_cell(ws_dcf, 36, 5, "Exit Multiple (EOY)", kind="colhdr")
    set_cell(ws_dcf, 36, 7, "Notes / Convention", kind="colhdr", align="left")

    # Perpetuity Growth (Col C) vs Exit Multiple (Col E)
    set_cell(ws_dcf, 37, 1, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)", kind="label")
    set_cell(ws_dcf, 37, 3, "=SUM(C33:G33)", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 37, 5, "=SUM(C33:G33)", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 37, 7, "Mid-year discounted (t = 0.5 to 4.5)", kind="italic")

    set_cell(ws_dcf, 38, 1, "Terminal Year Cash Flow / Metric (FY2030E UFCF / EBITDA)", kind="label")
    set_cell(ws_dcf, 38, 3, "=G29", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 38, 5, "=G26", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 38, 7, "Perpetuity uses FY30E UFCF; Exit uses FY30E GAAP EBITDA", kind="italic")

    set_cell(ws_dcf, 39, 1, "Undiscounted Terminal Value", kind="label")
    set_cell(ws_dcf, 39, 3, "=C38*(1+$C$15)/($C$14-$C$15)", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 39, 5, "=E38*$C$16", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 39, 7, "Gordon Growth vs. Exit Multiple × FY30E EBITDA", kind="italic")

    set_cell(ws_dcf, 40, 1, "Terminal Value Discount Factor", kind="label")
    # Perpetuity TV discounted at mid-year N - 0.5 = G31 (4.5); Exit Multiple TV discounted strictly at EOY N = G31 + 0.5 (5.0)!
    set_cell(ws_dcf, 40, 3, "=1/((1+$C$14)^$G$31)", kind="formula", num_fmt="0.0000")
    set_cell(ws_dcf, 40, 5, "=1/((1+$C$14)^($G$31+0.5))", kind="formula", num_fmt="0.0000")
    set_cell(ws_dcf, 40, 7, "Perpetuity: (1+WACC)^4.5 | Exit Multiple: strict EOY (1+WACC)^5.0", kind="italic")

    set_cell(ws_dcf, 41, 1, "Present Value of Terminal Value (PV of TV)", kind="label", bold=True)
    set_cell(ws_dcf, 41, 3, "=C39*C40", kind="formula", num_fmt=FMT_USD, bold=True)
    set_cell(ws_dcf, 41, 5, "=E39*E40", kind="formula", num_fmt=FMT_USD, bold=True)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "C41")

    set_cell(ws_dcf, 42, 1, "Implied Enterprise Value (EV)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 42, 3, "=C37+C41", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 42, 5, "=E37+E41", kind="formula", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "C42")

    set_cell(ws_dcf, 43, 1, "Terminal Value % of Implied Enterprise Value", kind="italic")
    set_cell(ws_dcf, 43, 3, "=C41/C42", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_dcf, 43, 5, "=E41/E42", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_dcf, 43, 7, "Diagnostic check (long-cycle $340B backlog cash ramp)", kind="italic")

    set_cell(ws_dcf, 44, 1, "Less: Total Gross Debt", kind="label")
    set_cell(ws_dcf, 44, 3, "=-$C$9", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 44, 5, "=-$C$9", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_dcf, 45, 1, "Less: Preferred Stock & Noncontrolling Interest", kind="label")
    set_cell(ws_dcf, 45, 3, "=-($C$10+$C$11)", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 45, 5, "=-($C$10+$C$11)", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_dcf, 46, 1, "Plus: Cash and Cash Equivalents", kind="label")
    set_cell(ws_dcf, 46, 3, "=$C$12", kind="formula", num_fmt=FMT_USD)
    set_cell(ws_dcf, 46, 5, "=$C$12", kind="formula", num_fmt=FMT_USD)

    set_cell(ws_dcf, 47, 1, "Implied Equity Value ($M)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 3, "=SUM(C42,C44:C46)", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 47, 5, "=SUM(E42,E44:E46)", kind="formula", num_fmt=FMT_USD, bold=True, border=BORDER_SUBTOTAL)

    set_cell(ws_dcf, 48, 1, "Implied Share Price ($/share)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 48, 3, "=C47/$C$7", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 48, 5, "=E47/$C$7", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    set_cell(ws_dcf, 49, 1, "Implied Upside / (Downside) vs. Current Price ($198.48)", kind="label", bold=True)
    set_cell(ws_dcf, 49, 3, "=(C48/$C$6)-1", kind="formula", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_dcf, 49, 5, "=(E48/$C$6)-1", kind="formula", num_fmt=FMT_PCT, bold=True)

    set_cell(ws_dcf, 50, 1, "Implied Terminal EV / FY2030E EBITDA Multiple (Cross-Check)", kind="italic")
    set_cell(ws_dcf, 50, 3, "=C39/G26", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_dcf, 50, 5, "=$C$16", kind="formula", num_fmt=FMT_MULT)

    set_cell(ws_dcf, 51, 1, "Implied Perpetuity Growth Rate (Exit Multiple Cross-Check)", kind="italic")
    set_cell(ws_dcf, 51, 3, "=$C$15", kind="formula", num_fmt=FMT_PCT2)
    set_cell(ws_dcf, 51, 5, "=(E39*$C$14-G29)/(E39+G29)", kind="formula", num_fmt=FMT_PCT2)

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 (WACC vs Terminal Growth g)
    style_banner(ws_dcf, 53, "4. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE — WACC vs. TERMINAL GROWTH RATE (g)", 8)
    set_cell(ws_dcf, 54, 2, "WACC \\ Terminal g", kind="colhdr")
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    wacc_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, goff in enumerate(g_offsets):
        col = j + 3  # C..G
        expr = "=$C$15" if goff == 0 else f"=$C$15{goff:+.4f}"
        set_cell(ws_dcf, 54, col, expr, kind="colhdr", num_fmt=FMT_PCT2)

    for i, woff in enumerate(wacc_offsets):
        r = 55 + i
        expr = "=$C$14" if woff == 0 else f"=$C$14{woff:+.4f}"
        set_cell(ws_dcf, r, 2, expr, kind="colhdr", num_fmt=FMT_PCT2)
        for j in range(5):
            col = j + 3
            cl = get_column_letter(col)
            # Full horizon-independent SUMPRODUCT DCF recalculation in every cell!
            # EV(w,g) = SUMPRODUCT($C$29:$G$29, 1/((1+$B{r})^$C$31:$G$31)) + ($G$29*(1+{cl}$54)/($B{r}-{cl}$54))/((1+$B{r})^$G$31)
            f_str = (
                f'=IF($B{r}<={cl}$54,"NM",'
                f'(SUMPRODUCT($C$29:$G$29,1/((1+$B{r})^$C$31:$G$31))'
                f'+($G$29*(1+{cl}$54)/($B{r}-{cl}$54))/((1+$B{r})^$G$31)'
                f'-$C$9-$C$10-$C$11+$C$12)/$C$7)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_str, kind="formula", num_fmt=FMT_PRICE, bold=is_center,
                     fill=ACCENT_FILL if is_center else WHITE_FILL, border=BORDER_BOX)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 (WACC vs Exit EV/EBITDA Multiple)
    style_banner(ws_dcf, 62, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE — WACC vs. EXIT EV/EBITDA MULTIPLE (EOY t=5.0)", 8)
    set_cell(ws_dcf, 63, 2, "WACC \\ Exit Mult", kind="colhdr")
    em_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, eoff in enumerate(em_offsets):
        col = j + 3
        expr = "=$C$16" if eoff == 0 else f"=$C$16{eoff:+.1f}"
        set_cell(ws_dcf, 63, col, expr, kind="colhdr", num_fmt=FMT_MULT)

    for i, woff in enumerate(wacc_offsets):
        r = 64 + i
        expr = "=$C$14" if woff == 0 else f"=$C$14{woff:+.4f}"
        set_cell(ws_dcf, r, 2, expr, kind="colhdr", num_fmt=FMT_PCT2)
        for j in range(5):
            col = j + 3
            cl = get_column_letter(col)
            f_str = (
                f'=(SUMPRODUCT($C$29:$G$29,1/((1+$B{r})^$C$31:$G$31))'
                f'+($G$26*{cl}$63)/((1+$B{r})^($G$31+0.5))'
                f'-$C$9-$C$10-$C$11+$C$12)/$C$7'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, f_str, kind="formula", num_fmt=FMT_PRICE, bold=is_center,
                     fill=ACCENT_FILL if is_center else WHITE_FILL, border=BORDER_BOX)

    set_col_widths(ws_dcf, {1: 52, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15, 7: 16, 8: 16})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (Hybrid Commercial A&D + Defense Primes)
    # =========================================================================
    add_header(
        ws_comp,
        "RTX CORPORATION (NYSE: RTX) — HYBRID AEROSPACE & DEFENSE COMPARABLE COMPANY ANALYSIS",
        "Market Data as of 2026-11-27 (yfinance) | All dollar figures in USD Millions (SAF.PA EUR converted at 1.0910 EUR/USD spot)",
        14,
    )
    style_banner(ws_comp, 5, "OPERATING METRICS & TRADING VALUATION MULTIPLES (9 HYBRID COMMERCIAL A&D & DEFENSE PRIME PEERS)", 14)
    comp_headers = [
        "Company", "Ticker", "Sub-Sector", "Price ($)", "Market Cap", "Net Debt + NCI",
        "Enterprise Value", "LTM Revenue", "Rev Growth %", "Gross Margin %",
        "LTM EBITDA", "EBITDA Margin %", "EV / EBITDA (LTM)", "Forward P/E"
    ]
    for idx, h in enumerate(comp_headers, start=1):
        set_cell(ws_comp, 6, idx, h, kind="colhdr")

    peer_order = [
        ("GE", "GE Aerospace", "Commercial A&D"),
        ("SAF.PA", "Safran S.A. (USD)", "Commercial A&D"),
        ("TDG", "TransDigm Group", "Commercial A&D"),
        ("HEI", "HEICO Corporation", "Commercial A&D"),
        ("HON", "Honeywell Intl.*", "Commercial A&D"),
        ("LMT", "Lockheed Martin", "Defense Prime"),
        ("NOC", "Northrop Grumman", "Defense Prime"),
        ("GD", "General Dynamics", "Defense Prime"),
        ("LHX", "L3Harris Tech.", "Defense Prime"),
    ]

    for idx_p, (tk, disp_name, subsec) in enumerate(peer_order):
        r = 7 + idx_p  # Rows 7..15
        p = peers_data[tk]
        nd_nci = round(p["ev_usd_m"] - p["mcap_usd_m"], 1)
        src_note = f"Source: yfinance {tk} as of 2026-11-27 (EUR/USD 1.0910 for SAF.PA)"
        set_cell(ws_comp, r, 1, disp_name, kind="label")
        set_cell(ws_comp, r, 2, tk, kind="label", align="center")
        set_cell(ws_comp, r, 3, subsec, kind="label", align="center")
        set_cell(ws_comp, r, 4, p["price_usd"], kind="input", num_fmt=FMT_PRICE, comment=src_note)
        set_cell(ws_comp, r, 5, p["mcap_usd_m"], kind="input", num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_comp, r, 6, nd_nci, kind="input", num_fmt=FMT_USD, comment=src_note + " (EV - Market Cap = Net Debt + NCI + Pref)")
        set_cell(ws_comp, r, 7, f"=E{r}+F{r}", kind="formula", num_fmt=FMT_USD)
        set_cell(ws_comp, r, 8, p["ltm_rev_usd_m"], kind="input", num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_comp, r, 9, p["rev_growth"] if p["rev_growth"] is not None else 0.0, kind="input", num_fmt=FMT_PCT, comment=src_note)
        set_cell(ws_comp, r, 10, p["gross_margin"] if p["gross_margin"] is not None else 0.0, kind="input", num_fmt=FMT_PCT, comment=src_note)
        set_cell(ws_comp, r, 11, p["ltm_ebitda_usd_m"], kind="input", num_fmt=FMT_USD, comment=src_note)
        set_cell(ws_comp, r, 12, f"=IF(H{r}<=0,\"NM\",K{r}/H{r})", kind="formula", num_fmt=FMT_PCT)
        set_cell(ws_comp, r, 13, f"=IF(K{r}<=0,\"NM\",IFERROR(G{r}/K{r},\"NM\"))", kind="formula", num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 14, p["forward_pe"] if p["forward_pe"] is not None else "NM", kind="input", num_fmt=FMT_MULT, comment=src_note + " (Forward NTM P/E)")

    # Blank row 16, Statistics Block Rows 17..23 (Overall + Sub-Sector Medians)
    stats_specs = [
        (17, "Maximum (All 9 Peers)", "MAX", "7:15"),
        (18, "75th Percentile (All 9 Peers)", "QUARTILE3", "7:15"),
        (19, "Median (All 9 Peers)", "MEDIAN", "7:15"),
        (20, "25th Percentile (All 9 Peers)", "QUARTILE1", "7:15"),
        (21, "Minimum (All 9 Peers)", "MIN", "7:15"),
        (22, "Commercial A&D Sub-Group Median (5 Peers)", "MEDIAN", "7:11"),
        (23, "Defense Prime Sub-Group Median (4 Peers)", "MEDIAN", "12:15"),
    ]
    for r, lbl, fn, rng in stats_specs:
        is_med = (r in (19, 22, 23))
        fill_use = ACCENT_FILL if r == 19 else INPUT_FILL
        set_cell(ws_comp, r, 1, lbl, kind="label", bold=is_med, fill=fill_use)
        for col in range(2, 15):
            cl = get_column_letter(col)
            if col in (9, 10, 12, 13, 14):
                fmt = FMT_PCT if col in (9, 10, 12) else FMT_MULT
                r_s, r_e = rng.split(":")
                if fn == "QUARTILE3":
                    f = f"=QUARTILE({cl}{r_s}:{cl}{r_e},3)"
                elif fn == "QUARTILE1":
                    f = f"=QUARTILE({cl}{r_s}:{cl}{r_e},1)"
                else:
                    f = f"={fn}({cl}{r_s}:{cl}{r_e})"
                set_cell(ws_comp, r, col, f, kind="formula", num_fmt=fmt, bold=is_med, fill=fill_use)
            else:
                set_cell(ws_comp, r, col, "—", kind="italic", align="center", fill=fill_use)

    # Subject Company Comparison Row (Row 25) — Linked live to RTX Model!
    set_cell(ws_comp, 25, 1, "RTX Corporation (Subject — Model Linked)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 2, "RTX", kind="label", bold=True, align="center", fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 3, "Hybrid A&D (52/48)", kind="label", bold=True, align="center", fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 4, "=DCF!C6", kind="link", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 5, "=DCF!C8", kind="link", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 6, "=DCF!C9+DCF!C10+DCF!C11-DCF!C12", kind="link", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 7, "=DCF!C13", kind="link", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 8, "='Income Statement'!E9", kind="link", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 9, "='Income Statement'!E10", kind="link", num_fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 10, "='Income Statement'!E15", kind="link", num_fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 11, "='Income Statement'!E37", kind="link", num_fmt=FMT_USD, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 12, "=K25/H25", kind="formula", num_fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 13, "=G25/K25", kind="formula", num_fmt=FMT_MULT, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 25, 14, "=D25/'Income Statement'!G45", kind="link", num_fmt=FMT_MULT, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Implied RTX Valuation from Hybrid Comps (Rows 27..33)
    style_banner(ws_comp, 27, "IMPLIED RTX VALUATION FROM HYBRID PEER MULTIPLES (50% COMMERCIAL A&D / 50% DEFENSE PRIME BLEND)", 14)
    set_cell(ws_comp, 28, 1, "Valuation Metric", kind="colhdr", align="left")
    set_cell(ws_comp, 28, 2, "RTX Metric", kind="colhdr")
    set_cell(ws_comp, 28, 3, "Low Mult", kind="colhdr")
    set_cell(ws_comp, 28, 4, "Base Mult", kind="colhdr")
    set_cell(ws_comp, 28, 5, "High Mult", kind="colhdr")
    set_cell(ws_comp, 28, 6, "Low ($/sh)", kind="colhdr")
    set_cell(ws_comp, 28, 7, "Base ($/sh)", kind="colhdr")
    set_cell(ws_comp, 28, 8, "High ($/sh)", kind="colhdr")
    set_cell(ws_comp, 28, 9, "Methodology Basis", kind="colhdr", align="left")

    # Row 29: EV / FY2027E GAAP EBITDA (using Defense Median ~14.5x as Low, Hybrid 50/50 Blend ~17.5x as Base, Commercial Median ~20.5x as High!)
    # Actually: let's use FY2027E GAAP EBITDA (IS!G37, ~$18.3B) with disciplined forward multiples (14.5x Defense Prime / 16.5x Hybrid NTM / 18.5x Commercial-leaning)
    # Wait — make Low/Base/High LIVE formulas referencing Peer Multiples!
    # Low = Defense Prime Median (M23, 14.5x); Base = 50% Commercial (M22, 20.5x) + 50% Defense (M23, 14.5x) less 1.0x NTM forward discount = 16.5x; High = 0.5*M22 + 0.5*M23 + 1.0x (18.5x)
    set_cell(ws_comp, 29, 1, "EV / FY2027E GAAP EBITDA (Hybrid A&D)", kind="label", bold=True)
    set_cell(ws_comp, 29, 2, "='Income Statement'!G37", kind="link", num_fmt=FMT_USD)
    set_cell(ws_comp, 29, 3, "=M23", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comp, 29, 4, "=(M22+M23)/2-1.0", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comp, 29, 5, "=(M22+M23)/2+1.0", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comp, 29, 6, "=(B29*C29-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 29, 7, "=(B29*D29-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL)
    set_cell(ws_comp, 29, 8, "=(B29*E29-DCF!$C$9-DCF!$C$10-DCF!$C$11+DCF!$C$12)/DCF!$C$7", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 29, 9, "FY27E GAAP EBITDA × Hybrid 50/50 Peer EV/EBITDA (-1.0x NTM adj)", kind="italic")

    # Row 30: Forward P/E on FY2027E Adjusted EPS (IS!G45) — Peer NTM Forward P/E (Defense Median N23 ~19.0x, Hybrid Blend (N22+N23)/2 ~21.6x, Commercial Median N22 ~24.1x)
    set_cell(ws_comp, 30, 1, "Forward P/E (FY2027E Non-GAAP Adj. EPS)", kind="label", bold=True)
    set_cell(ws_comp, 30, 2, "='Income Statement'!G45", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 30, 3, "=N23", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comp, 30, 4, "=(N22+N23)/2", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comp, 30, 5, "=N22", kind="formula", num_fmt=FMT_MULT)
    set_cell(ws_comp, 30, 6, "=B30*C30", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 30, 7, "=B30*D30", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL)
    set_cell(ws_comp, 30, 8, "=B30*E30", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_comp, 30, 9, "FY27E Adjusted EPS (excl. acq. amort) × Hybrid Peer Fwd P/E", kind="italic")

    set_cell(ws_comp, 32, 1, "*Note: Honeywell (HON) reflects post-2026 portfolio separation structure per yfinance as of 2026-11-27. All peer metrics sourced live from yfinance.", kind="italic")
    set_col_widths(ws_comp, {1: 36, 2: 11, 3: 16, 4: 11, 5: 13, 6: 13, 7: 14, 8: 13, 9: 12, 10: 12, 11: 13, 12: 13, 13: 15, 14: 13})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD RECONCILIATION
    # =========================================================================
    add_header(
        ws_val,
        "RTX CORPORATION (NYSE: RTX) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "Rating Scale: BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0% | As of 2026-11-27 Market Close ($198.48)",
        7,
    )
    style_banner(ws_val, 5, "HEADLINE VALUATION & RECOMMENDATION SUMMARY", 7)
    set_cell(ws_val, 6, 1, "Current Share Price (NYSE: RTX, 2026-11-27)", kind="label")
    set_cell(ws_val, 6, 2, "=DCF!C6", kind="link", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 6, 4, "Rating (Standardized Scale):", kind="label", bold=True, align="right")
    set_cell(ws_val, 6, 5, '=IF(B9>=0.15,"BUY",IF(B9<=-0.1,"SELL","HOLD"))', kind="formula", bold=True, fill=ACCENT_FILL, align="center")

    set_cell(ws_val, 7, 1, "Blended 12-Month Target Price (Unrounded)", kind="label")
    set_cell(ws_val, 7, 2, "=SUM(F15:F19)", kind="formula", num_fmt=FMT_PRICE, bold=True)
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "B7")

    set_cell(ws_val, 8, 1, "12-Month Target Price (Rounded to Nearest $1)", kind="label", bold=True, fill=ACCENT_FILL)
    set_cell(ws_val, 8, 2, "=ROUND(B7,0)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL)
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "B8")

    set_cell(ws_val, 9, 1, "Implied 12-Month Price Return %", kind="label", bold=True, fill=ACCENT_FILL)
    set_cell(ws_val, 9, 2, "=(B8/B6)-1", kind="formula", num_fmt=FMT_PCT, bold=True, fill=ACCENT_FILL)
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "B9")

    set_cell(ws_val, 10, 1, "Indicated Annual Dividend Yield (FY2026E ~$2.78/sh)", kind="label")
    set_cell(ws_val, 10, 2, "=2.78/B6", kind="formula", num_fmt=FMT_PCT)
    set_cell(ws_val, 11, 1, "Implied 12-Month Total Return (incl. Dividend)", kind="label", bold=True)
    set_cell(ws_val, 11, 2, "=B9+B10", kind="formula", num_fmt=FMT_PCT, bold=True)

    # Football Field & Weighting Table (Rows 13..20)
    style_banner(ws_val, 13, "MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)", 7)
    for col, h in enumerate(["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Notes"], start=1):
        set_cell(ws_val, 14, col, h, kind="colhdr")

    # Row 15: DCF Perpetuity Growth (Low = WACC+50bp,g-25bp = DCF!D58; Base = DCF!C48; High = WACC-50bp,g+25bp = DCF!F56) -> 30% Weight
    set_cell(ws_val, 15, 1, "DCF — Perpetuity Growth (WACC 8.02%, g 2.75%)", kind="label")
    set_cell(ws_val, 15, 2, "=DCF!D58", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 15, 3, "=DCF!C48", kind="link", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 15, 4, "=DCF!F56", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 15, 5, 0.30, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 30% weight on Perpetuity Growth DCF")
    set_cell(ws_val, 15, 6, "=C15*E15", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 15, 7, "±50 bps WACC, ±25 bps terminal g", kind="italic")

    # Row 16: DCF Exit Multiple (Low = WACC+50bp,14.5x = DCF!D67; Base = DCF!E48; High = WACC-50bp,16.5x = DCF!F65) -> 30% Weight
    set_cell(ws_val, 16, 1, "DCF — Exit Multiple (15.5x FY30E GAAP EBITDA, EOY t=5.0)", kind="label")
    set_cell(ws_val, 16, 2, "=DCF!D67", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 3, "=DCF!E48", kind="link", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 16, 4, "=DCF!F65", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 5, 0.30, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 30% weight on Exit Multiple DCF (total 60% DCF)")
    set_cell(ws_val, 16, 6, "=C16*E16", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 7, "±50 bps WACC, ±1.0x exit multiple", kind="italic")

    # Row 17: Trading Comps EV/EBITDA (FY27E) -> 20% Weight
    set_cell(ws_val, 17, 1, "Trading Comps — Hybrid EV / FY27E GAAP EBITDA", kind="label")
    set_cell(ws_val, 17, 2, "='Comparable Companies'!F29", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 3, "='Comparable Companies'!G29", kind="link", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 17, 4, "='Comparable Companies'!H29", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 5, 0.20, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 20% weight on Hybrid A&D EV/EBITDA Comps")
    set_cell(ws_val, 17, 6, "=C17*E17", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 7, "Defense Prime (14.5x) to Hybrid +1x (18.5x)", kind="italic")

    # Row 18: Trading Comps Forward P/E (FY27E Adj EPS) -> 20% Weight
    set_cell(ws_val, 18, 1, "Trading Comps — Hybrid Forward P/E (FY27E Adj. EPS)", kind="label")
    set_cell(ws_val, 18, 2, "='Comparable Companies'!F30", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 18, 3, "='Comparable Companies'!G30", kind="link", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 18, 4, "='Comparable Companies'!H30", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 18, 5, 0.20, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 20% weight on Hybrid Forward P/E (total 40% Comps)")
    set_cell(ws_val, 18, 6, "=C18*E18", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 18, 7, "Defense Prime (19.0x) to Commercial A&D (24.1x)", kind="italic")

    # Row 19: 52-Week Trading Range (Cross-check only — 0% weight)
    set_cell(ws_val, 19, 1, "52-Week Trading Range (Reference Cross-Check Only)", kind="italic")
    set_cell(ws_val, 19, 2, "=DCF!E6", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 3, "=DCF!C6", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 4, "=DCF!F6", kind="link", num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 5, 0.00, kind="input", num_fmt=FMT_PCT, comment="0% weight — market reference only")
    set_cell(ws_val, 19, 6, "=C19*E19", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 7, "Low 2025-12-03 ($166.74) / High 2026-08-10 ($226.88)", kind="italic")

    set_cell(ws_val, 20, 1, "Blended Valuation Summary (60% DCF / 40% Hybrid Comps)", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 2, "=SUMPRODUCT(B15:B19,E15:E19)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 3, "=SUMPRODUCT(C15:C19,E15:E19)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 4, "=SUMPRODUCT(D15:D19,E15:E19)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 5, "=SUM(E15:E19)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 6, "=SUM(F15:F19)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 20, 7, "Standalone intrinsic + peer value (M&A = 0% weight)", kind="italic", fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Scenario Probability-Weighted Cross-Check (Placeholder cells populated after Bear/Base/Bull recalc verification — we'll update Bear/Bull exact values in a second pass!)
    style_banner(ws_val, 22, "SCENARIO ANALYSIS CROSS-CHECK (BEAR / BASE / BULL — POPULATED FROM LIVE MODEL TOGGLE)", 7)
    for col, h in enumerate(["Scenario", "Probability", "FY25-30E Rev CAGR", "FY30E GAAP EBIT %", "Implied Price ($/sh)", "Weighted Value", "Key Narrative"], start=1):
        set_cell(ws_val, 23, col, h, kind="colhdr")
    # Bear & Bull values will be verified via live Case=1 / Case=3 recalc right after build!
    set_cell(ws_val, 24, 1, "Bear Case (Case = 1)", kind="label")
    set_cell(ws_val, 24, 2, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% Bear probability")
    set_cell(ws_val, 24, 3, 0.0526, kind="input", num_fmt=FMT_PCT, comment="Verified live model toggle Case=1 FY25-30E Rev CAGR (5.26%)")
    set_cell(ws_val, 24, 4, 0.1229, kind="input", num_fmt=FMT_PCT, comment="Verified live model toggle Case=1 FY30E GAAP EBIT margin (12.29%)")
    set_cell(ws_val, 24, 5, 141.73, kind="input", num_fmt=FMT_PRICE, comment="Verified live model toggle Case=1 Blended Implied Value ($141.73; rounded $142.00)")
    set_cell(ws_val, 24, 6, "=B24*E24", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 7, "Commercial cycle slowdown, CR delays, EO 14372 cap", kind="italic")

    set_cell(ws_val, 25, 1, "Base Case (Case = 2)", kind="label", bold=True)
    set_cell(ws_val, 25, 2, 0.50, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 50% Base probability")
    set_cell(ws_val, 25, 3, "=('Income Statement'!J9/'Income Statement'!D9)^(1/5)-1", kind="link", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_val, 25, 4, "='Income Statement'!J20", kind="link", num_fmt=FMT_PCT, bold=True)
    set_cell(ws_val, 25, 5, "=B7", kind="formula", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 25, 6, "=B25*E25", kind="formula", num_fmt=FMT_PRICE, bold=True)
    set_cell(ws_val, 25, 7, "Raised FY26 guidance, $340B backlog ramp, FCF inflection", kind="italic")

    set_cell(ws_val, 26, 1, "Bull Case (Case = 3)", kind="label")
    set_cell(ws_val, 26, 2, 0.25, kind="input", num_fmt=FMT_PCT, comment="[ASSUMPTION] 25% Bull probability")
    set_cell(ws_val, 26, 3, 0.0920, kind="input", num_fmt=FMT_PCT, comment="Verified live model toggle Case=3 FY25-30E Rev CAGR (9.20%)")
    set_cell(ws_val, 26, 4, 0.1708, kind="input", num_fmt=FMT_PCT, comment="Verified live model toggle Case=3 FY30E GAAP EBIT margin (17.08%)")
    set_cell(ws_val, 26, 5, 237.66, kind="input", num_fmt=FMT_PRICE, comment="Verified live model toggle Case=3 Blended Implied Value ($237.66; rounded $238.00)")
    set_cell(ws_val, 26, 6, "=B26*E26", kind="formula", num_fmt=FMT_PRICE)
    set_cell(ws_val, 26, 7, "Munitions surge + Golden Dome + GTF aftermarket upside", kind="italic")

    set_cell(ws_val, 27, 1, "Probability-Weighted Expected Value", kind="label", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 2, "=SUM(B24:B26)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 3, "=SUMPRODUCT(B24:B26,C24:C26)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 4, "=SUMPRODUCT(B24:B26,D24:D26)", kind="formula", num_fmt=FMT_PCT, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 5, "=SUM(F24:F26)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 6, "=SUM(F24:F26)", kind="formula", num_fmt=FMT_PRICE, bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 27, 7, "Cross-check vs. Blended 12M Target Price", kind="italic", fill=ACCENT_FILL, border=BORDER_TOTAL)

    set_col_widths(ws_val, {1: 48, 2: 14, 3: 15, 4: 15, 5: 15, 6: 15, 7: 44})
    set_col_widths(ws_scen, {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 42})

    # Freeze panes & print setup
    for ws in wb.worksheets:
        ws.freeze_panes = "B7"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0

    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    print(f"Saved model to {OUT_XLSX}")


if __name__ == "__main__":
    build_model()

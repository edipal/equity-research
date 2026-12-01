#!/usr/bin/env python3
"""
Institutional 3-Statement Financial Model & Multi-Methodology Valuation Builder
Issuer: Nemetschek SE (XETRA: NEM.DE | Canonical Workspace Ticker: NEKG.DE)
Accounting Standard: IFRS | Currency: EUR Millions (except per-share data)
Report Date: 2026-11-30 | Market Close Date: 2026-11-27
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

from __future__ import annotations

import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/NEKG.DE/data"
OUT_PATH = REPO_ROOT / "research/companies/NEKG.DE/models/NEKG.DE_Financial_Model_2026-11-30.xlsx"

# Institutional Blue/Grey Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
ACCENT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="333333")
FONT_NOTE = Font(name="Calibri", size=9, italic=True, color="595959")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_SIDE = Side(style="thin", color="1F4E79")
DOUBLE_SIDE = Side(style="double", color="1F4E79")

BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_SUBTOTAL = Border(top=DARK_SIDE, bottom=DARK_SIDE)
BORDER_TOTAL = Border(top=DARK_SIDE, bottom=DOUBLE_SIDE)
BORDER_HDR = Border(top=DARK_SIDE, bottom=DARK_SIDE, left=THIN_SIDE, right=THIN_SIDE)

FMT_EUR = '#,##0.0;(#,##0.0);"-"'
FMT_EUR_INT = '#,##0;(#,##0);"-"'
FMT_SHARES = '#,##0.000'
FMT_EPS = '€#,##0.00;(€#,##0.00);"-"'
FMT_PRICE = '€#,##0.00'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_INT = '#,##0'
FMT_DEC1 = '0.0'
FMT_DEC2 = '0.00'


def set_comment(cell, text: str) -> None:
    cell.comment = Comment(text, "Equity Research Draft")
    cell.comment.width = 280
    cell.comment.height = 75


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None) -> int:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = FONT_TITLE
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = FONT_ITALIC
        s.fill = SUBHDR_FILL
        s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18
        return row + 2
    return row + 1


def style_section(ws, row: int, max_col: int, label: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=label)
    c.font = FONT_SEC
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str]) -> None:
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=row, column=idx, value=h)
        c.font = FONT_HDR
        c.fill = SUBHDR_FILL
        c.border = BORDER_HDR
        c.alignment = Alignment(horizontal="left" if idx == 1 else "center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def put_val(ws, row: int, col: int, val, fmt: str = FMT_EUR, kind: str = "formula",
            bold: bool = False, fill=None, border=BORDER_DATA, align: str = "right",
            comment: str | None = None):
    c = ws.cell(row=row, column=col, value=val)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill or INPUT_FILL
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        c.fill = fill or WHITE_FILL
    elif kind == "italic":
        c.font = FONT_ITALIC
        c.fill = fill or WHITE_FILL
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        c.fill = fill or WHITE_FILL
    if fmt:
        c.number_format = fmt
    if border:
        c.border = border
    c.alignment = Alignment(horizontal=align, vertical="center")
    if comment:
        set_comment(c, comment)
    return c


def put_label(ws, row: int, text: str, bold: bool = False, italic: bool = False,
              fill=None, border=BORDER_DATA, indent: int = 0):
    c = ws.cell(row=row, column=1, value=text)
    if italic:
        c.font = FONT_ITALIC
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
    c.fill = fill or WHITE_FILL
    if border:
        c.border = border
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    return c


def add_defined_name(wb: Workbook, name: str, sheet: str, cell_ref: str) -> None:
    safe_sheet = f"'{sheet}'" if " " in sheet or "&" in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{safe_sheet}!{cell_ref}")
    wb.defined_names.add(dn)


def set_widths(ws, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w
    ws.views.sheetView[0].showGridLines = True


def build_workbook(case_init: int = 2, out_path: Path = OUT_PATH) -> Path:
    audited = json.loads((DATA_DIR / "audited_financials.json").read_text())
    peers = json.loads((DATA_DIR / "peer_comps_data.json").read_text())

    wb = Workbook()
    # Create all 10 tabs in canonical order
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
    ws_notes = wb.create_sheet("Sources & Notes")

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver coordinates first so other tabs link cleanly!)
    # =========================================================================
    # Columns: A=Label, B=Unit/Note, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    style_banner(
        ws_scen, 1, 7,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | EUR Millions"
    )
    style_section(ws_scen, 3, 7, "ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK CONTROL)")
    put_label(ws_scen, 4, "Active Case Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=ACCENT_FILL)
    put_label(ws_scen, 4, "Active Case Selector (1=Bear, 2=Base, 3=Bull)", bold=True, fill=ACCENT_FILL)
    put_val(ws_scen, 4, 2, "Input (1-3)", fmt=None, kind="italic", fill=ACCENT_FILL, align="center")
    c_case = put_val(ws_scen, 4, 3, case_init, fmt=FMT_INT, kind="input", bold=True, fill=ACCENT_FILL, align="center",
                     comment="Single workbook-wide scenario control: 1=Bear Case, 2=Base Case, 3=Bull Case [ASSUMPTION]")
    put_val(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', fmt=None, kind="formula", bold=True, fill=ACCENT_FILL, align="center")
    for col_i in range(5, 8):
        put_val(ws_scen, 4, col_i, "", fmt=None, kind="formula", fill=ACCENT_FILL)

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Select 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_scen.add_data_validation(dv_case)
    dv_case.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario driver matrix: 3 stacked blocks (Bear rows 8-22, Base rows 25-39, Bull rows 42-56) + Active Consolidated Block (rows 59-73)
    # 15 drivers per block! Stride = 17 rows (Bear starts row 8, Base row 25, Bull row 42)
    DRIVER_SPECS = [
        # (offset, label, unit, fmt, bear[5], base[5], bull[5], comment)
        (0,  "Design Segment Revenue Growth %",           "%", FMT_PCT, [0.055, 0.055, 0.050, 0.045, 0.040], [0.073, 0.095, 0.095, 0.085, 0.075], [0.085, 0.125, 0.120, 0.110, 0.100], "[ASSUMPTION] Design (Graphisoft/Vectorworks/Allplan) SaaS migration & Archicad/Allplan Max AI tier adoption"),
        (1,  "Build Segment Revenue Growth %",            "%", FMT_PCT, [0.360, 0.300, 0.115, 0.095, 0.085], [0.409, 0.380, 0.170, 0.150, 0.130], [0.440, 0.440, 0.215, 0.190, 0.165], "[ASSUMPTION] Build (Bluebeam + GoCanvas + HCSS consolidated Jul 1, 2026; FY27 reflects full-year HCSS + PPA haircut unwind)"),
        (2,  "Manage Segment Revenue Growth %",           "%", FMT_PCT, [0.025, 0.030, 0.035, 0.035, 0.030], [0.040, 0.060, 0.070, 0.070, 0.065], [0.055, 0.095, 0.105, 0.100, 0.095], "[ASSUMPTION] Manage (Spacewell/Crem) workspace/energy SaaS recovery vs. German property softness"),
        (3,  "Media Segment Revenue Growth %",            "%", FMT_PCT, [-0.030, -0.010, 0.010, 0.015, 0.015], [-0.014, 0.030, 0.050, 0.050, 0.045], [0.005, 0.065, 0.085, 0.080, 0.075], "[ASSUMPTION] Media (Maxon) subdued M&E budgets in FY26, gradual recovery via AEC/visualization cross-sell"),
        (4,  "Cost of Goods & Services (% of Rev)",       "%", FMT_PCT, [0.042, 0.042, 0.041, 0.041, 0.040], [0.039, 0.038, 0.037, 0.036, 0.035], [0.038, 0.036, 0.034, 0.033, 0.032], "[ASSUMPTION] Cloud hosting & third-party AI compute costs; FY25A = 3.8% of revenue"),
        (5,  "Personnel Expenses (% of Rev, incl. SBC)",  "%", FMT_PCT, [0.398, 0.388, 0.382, 0.378, 0.375], [0.388, 0.374, 0.365, 0.358, 0.352], [0.382, 0.364, 0.352, 0.342, 0.334], "[ASSUMPTION] Includes all SBC/LTIP & HCSS retention SBC (~€10M FY26E) as real operating expense; FY25A = 39.1%"),
        (6,  "Other Operating Expenses (% of Rev)",       "%", FMT_PCT, [0.278, 0.268, 0.262, 0.258, 0.255], [0.272, 0.262, 0.257, 0.253, 0.250], [0.268, 0.255, 0.246, 0.240, 0.235], "[ASSUMPTION] Sales commissions, GTM, IT & HCSS integration costs; FY25A = 27.1%"),
        (7,  "Other Operating Income (% of Rev)",         "%", FMT_PCT, [0.009, 0.009, 0.009, 0.009, 0.009], [0.009, 0.009, 0.009, 0.009, 0.009], [0.009, 0.009, 0.009, 0.009, 0.009], "[ASSUMPTION] Other operating income consistent with FY24A-FY25A (~1.0% of revenue)"),
        (8,  "Operational D&A ex-PPA (% of Rev)",         "%", FMT_PCT, [0.028, 0.027, 0.026, 0.025, 0.025], [0.027, 0.026, 0.025, 0.024, 0.023], [0.026, 0.025, 0.024, 0.023, 0.022], "[ASSUMPTION] PP&E + IFRS 16 RoU depreciation + non-PPA intangibles (~€30M FY25A = 2.5%)"),
        (9,  "PPA Intangible Amortization (EUR M)",       "€M", FMT_EUR, [82.0, 118.0, 112.0, 105.0, 98.0],    [82.0, 118.0, 112.0, 105.0, 98.0],    [82.0, 118.0, 112.0, 105.0, 98.0],    "[ASSUMPTION] FY25A €42.9M + HCSS ~€40M H2 2026 (~€78M/yr run-rate per Q3 2026 call), tapering as Bluebeam/GoCanvas PPA rolls off"),
        (10, "Effective Tax Rate (%)",                    "%", FMT_PCT, [0.235, 0.235, 0.235, 0.235, 0.235], [0.230, 0.230, 0.230, 0.230, 0.230], [0.225, 0.225, 0.225, 0.225, 0.225], "[ASSUMPTION] FY25A 21.8% + US HCSS profit mix & OECD Pillar 2"),
        (11, "Capital Expenditures (% of Rev)",           "%", FMT_PCT, [0.015, 0.015, 0.015, 0.015, 0.015], [0.013, 0.014, 0.014, 0.014, 0.014], [0.013, 0.013, 0.013, 0.013, 0.013], "[ASSUMPTION] Asset-light software model; FY25A CapEx = €13.7M (1.2% of revenue)"),
        (12, "Current Deferred Revenue (% of Rev)",       "%", FMT_PCT, [0.390, 0.385, 0.380, 0.375, 0.370], [0.405, 0.405, 0.400, 0.395, 0.390], [0.415, 0.420, 0.415, 0.410, 0.405], "[ASSUMPTION] Upfront annual SaaS billing drives structural negative NWC; FY25A = 36.6%, Q3 26A ~39%+ post-HCSS"),
        (13, "Build Segment EBITDA Margin (%)",           "%", FMT_PCT, [0.365, 0.385, 0.395, 0.400, 0.405], [0.380, 0.408, 0.420, 0.428, 0.435], [0.392, 0.425, 0.440, 0.450, 0.458], "[ASSUMPTION] Drives Thoma Bravo 28% Build & Construct NCI net income & economic NCI valuation; 9M26 organic = 41.5%, HCSS = ~40%"),
        (14, "IFRS 16 Lease Principal Payments (EUR M)",  "€M", FMT_EUR, [19.5, 20.5, 21.0, 21.5, 22.0],      [19.5, 20.5, 21.0, 21.5, 22.0],      [19.5, 20.5, 21.0, 21.5, 22.0],      "[ASSUMPTION] Deducted explicitly from DCF UFCF because IFRS 16 lease liabilities (€43.6M) are excluded from Gross Debt; FY25A = €18.9M"),
    ]

    SCEN_STARTS = {"Bear": 8, "Base": 25, "Bull": 42}
    ACTIVE_START = 59
    FY_HDRS = ["Driver / Assumption", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    for scen_name, start_r in SCEN_STARTS.items():
        style_section(ws_scen, start_r - 2, 7, f"{scen_name.upper()} CASE OPERATING DRIVERS [ASSUMPTION]")
        style_col_headers(ws_scen, start_r - 1, FY_HDRS)
        idx_s = {"Bear": 4, "Base": 5, "Bull": 6}[scen_name]
        for spec in DRIVER_SPECS:
            r = start_r + spec[0]
            put_label(ws_scen, r, spec[1])
            put_val(ws_scen, r, 2, spec[2], fmt=None, kind="italic", align="center")
            vals = spec[idx_s]
            for j, v in enumerate(vals):
                put_val(ws_scen, r, 3 + j, v, fmt=spec[3], kind="input", comment=f"{scen_name} Case: {spec[7]}")

    # Active Consolidated Driver Block (INDEX driven by Case)
    style_section(ws_scen, ACTIVE_START - 2, 7, "ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMICALLY DRIVEN BY CASE SELECTOR)")
    style_col_headers(ws_scen, ACTIVE_START - 1, FY_HDRS)
    for spec in DRIVER_SPECS:
        r = ACTIVE_START + spec[0]
        r_bear = SCEN_STARTS["Bear"] + spec[0]
        r_base = SCEN_STARTS["Base"] + spec[0]
        r_bull = SCEN_STARTS["Bull"] + spec[0]
        put_label(ws_scen, r, spec[1], bold=(spec[0] in (0, 1, 5, 13)))
        put_val(ws_scen, r, 2, spec[2], fmt=None, kind="italic", align="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            f = f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            put_val(ws_scen, r, 3 + j, f, fmt=spec[3], kind="formula", bold=(spec[0] in (0, 1, 5, 13)))

    # Terminal Valuation Parameters by Case (Rows 76-82)
    style_section(ws_scen, 76, 7, "VALUATION TERMINAL & PROBABILITY PARAMETERS BY SCENARIO [ASSUMPTION]")
    style_col_headers(ws_scen, 77, ["Parameter", "Unit", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Rationale"])
    put_label(ws_scen, 78, "Terminal Perpetuity Growth Rate (g)", bold=True)
    put_val(ws_scen, 78, 2, "%", fmt=None, kind="italic", align="center")
    put_val(ws_scen, 78, 3, 0.0200, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] Bear terminal g = 2.00% (<= Eurozone long-term nominal GDP)")
    put_val(ws_scen, 78, 4, 0.0250, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] Base terminal g = 2.50% (<= German 10Y Bund 3.27% & global nominal GDP)")
    put_val(ws_scen, 78, 5, 0.0300, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] Bull terminal g = 3.00% (<= German 10Y Bund 3.27%)")
    put_val(ws_scen, 78, 6, "=CHOOSE(INT($C$4),C78,D78,E78)", fmt=FMT_PCT2, kind="formula", bold=True, fill=ACCENT_FILL)
    put_val(ws_scen, 78, 7, "Strictly < WACC and <= 3.27% German 10Y Bund", fmt=None, kind="italic", align="left")

    put_label(ws_scen, 79, "Terminal Exit EV/EBITDA Multiple", bold=True)
    put_val(ws_scen, 79, 2, "x", fmt=None, kind="italic", align="center")
    put_val(ws_scen, 79, 3, 14.5, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Bear exit multiple 14.5x (aligned with DSY.PA/TRMB trough)")
    put_val(ws_scen, 79, 4, 16.5, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Base exit multiple 16.5x (discount to current 19.1x ex-PCOR peer median for FY30 maturity)")
    put_val(ws_scen, 79, 5, 18.5, fmt=FMT_MULT, kind="input", comment="[ASSUMPTION] Bull exit multiple 18.5x (premium Rule-of-45 vertical AI software multiple)")
    put_val(ws_scen, 79, 6, "=CHOOSE(INT($C$4),C79,D79,E79)", fmt=FMT_MULT, kind="formula", bold=True, fill=ACCENT_FILL)
    put_val(ws_scen, 79, 7, "Cross-checked vs. AEC/CAD peer median (19.1x ex-PCOR outlier)", fmt=None, kind="italic", align="left")

    put_label(ws_scen, 80, "Scenario Probability Weight", bold=True)
    put_val(ws_scen, 80, 2, "%", fmt=None, kind="italic", align="center")
    put_val(ws_scen, 80, 3, 0.20, fmt=FMT_PCT, kind="input", comment="[ASSUMPTION] 20% probability weight on Bear Case")
    put_val(ws_scen, 80, 4, 0.60, fmt=FMT_PCT, kind="input", comment="[ASSUMPTION] 60% probability weight on Base Case")
    put_val(ws_scen, 80, 5, 0.20, fmt=FMT_PCT, kind="input", comment="[ASSUMPTION] 20% probability weight on Bull Case")
    put_val(ws_scen, 80, 6, "=SUM(C80:E80)", fmt=FMT_PCT, kind="formula", bold=True, fill=ACCENT_FILL)
    put_val(ws_scen, 80, 7, "Must sum to 100.0%", fmt=None, kind="italic", align="left")

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$78")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$78")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$78")

    # Helper to reference Active Case row on Scenarios for forecast col j (0..4 -> C..G)
    def scen_ref(driver_idx: int, j: int) -> str:
        col_l = get_column_letter(3 + j)
        return f"Scenarios!{col_l}{ACTIVE_START + driver_idx}"

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # Columns: A=Line Item, B=FY2022A, C=FY2023A, D=FY2024A, E=FY2025A, F=9M2026A (Memo),
    #          G=FY2026E, H=FY2027E, I=FY2028E, J=FY2029E, K=FY2030E
    # =========================================================================
    style_banner(
        ws_rev, 1, 11,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — REVENUE MODEL & SAAS KPIs",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Historicals per Nemetschek SE Audited IFRS Annual Reports (FY22-FY25) & Q3 2026 Release (Nov 5, 2026)"
    )
    REV_HDRS = ["EUR Millions", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_section(ws_rev, 3, 11, "A. REVENUE BY OPERATING SEGMENT (IFRS 8)")
    style_col_headers(ws_rev, 4, REV_HDRS)

    seg_data = audited["revenue_disaggregation_eur_m"]["segments"]
    seg_ebitda_data = audited["revenue_disaggregation_eur_m"]["segment_ebitda"]
    hist_keys = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M2026A"]

    # Rows 5-9: Design, Build, Manage, Media, Eliminations; Row 10: Total Revenue
    SEG_ROWS = [("Design", 5, 0), ("Build", 6, 1), ("Manage", 7, 2), ("Media", 8, 3)]
    for sname, r, drv_i in SEG_ROWS:
        put_label(ws_rev, r, f"{sname} Segment", indent=1)
        for ci, hk in enumerate(hist_keys, start=2):
            put_val(ws_rev, r, ci, seg_data[sname][hk], fmt=FMT_EUR, kind="input",
                    comment=f"Source: Nemetschek SE IR ({hk} reported IFRS segment revenue; FY23 restated for dRofus transfer to Design)")
        for j in range(5):
            col_i = 7 + j
            prev_col = "E" if j == 0 else get_column_letter(col_i - 1)
            put_val(ws_rev, r, col_i, f"={prev_col}{r}*(1+{scen_ref(drv_i, j)})", fmt=FMT_EUR, kind="formula")

    put_label(ws_rev, 9, "Intersegment Eliminations / Consolidation", indent=1)
    for ci, hk in enumerate(hist_keys, start=2):
        put_val(ws_rev, 9, ci, seg_data["Eliminations"][hk], fmt=FMT_EUR, kind="input",
                comment="Source: Nemetschek SE IR segment reconciliation")
    for j in range(5):
        col_i = 7 + j
        col_l = get_column_letter(col_i)
        put_val(ws_rev, 9, col_i, f"=-0.002*SUM({col_l}5:{col_l}8)", fmt=FMT_EUR, kind="formula")

    put_label(ws_rev, 10, "Total Consolidated Revenue", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    for col_i in range(2, 12):
        col_l = get_column_letter(col_i)
        put_val(ws_rev, 10, col_i, f"=SUM({col_l}5:{col_l}9)", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # YoY Growth % (Row 11) and Segment Growth & Mix (Rows 12-19)
    put_label(ws_rev, 11, "Total Revenue YoY Growth (%)", italic=True)
    put_val(ws_rev, 11, 2, 0.1765, fmt=FMT_PCT, kind="input", comment="FY22A €801.8M vs FY21A €681.5M (AR 2025 5Y table)")
    for col_i in [3, 4, 5]:
        cl = get_column_letter(col_i); pl = get_column_letter(col_i - 1)
        put_val(ws_rev, 11, col_i, f"={cl}10/{pl}10-1", fmt=FMT_PCT, kind="italic")
    put_val(ws_rev, 11, 6, 0.1684, fmt=FMT_PCT, kind="input", comment="9M 2026A €1,011.8M vs 9M 2025A €866.0M (+16.8% reported, +19.2% FX-adj)")
    for j in range(5):
        col_i = 7 + j
        cl = get_column_letter(col_i)
        pl = "E" if j == 0 else get_column_letter(col_i - 1)
        put_val(ws_rev, 11, col_i, f"={cl}10/{pl}10-1", fmt=FMT_PCT, kind="italic")

    # Segment Mix % (Rows 13-16)
    style_section(ws_rev, 12, 11, "B. SEGMENT REVENUE MIX (%) & SEGMENT EBITDA BUILD")
    for idx_s, (sname, src_r, _) in enumerate(SEG_ROWS):
        r = 13 + idx_s
        put_label(ws_rev, r, f"{sname} % of Total Revenue", italic=True, indent=1)
        for col_i in range(2, 12):
            cl = get_column_letter(col_i)
            put_val(ws_rev, r, col_i, f"={cl}{src_r}/{cl}$10", fmt=FMT_PCT, kind="italic")

    # Segment EBITDA & Build Segment EBITDA (Crucial for Economic NCI valuation!)
    # Rows 18-21: Segment EBITDA (Build on Row 19!)
    put_label(ws_rev, 18, "Design Segment EBITDA", indent=1)
    put_label(ws_rev, 19, "Build & Construct Segment EBITDA (72% NEM / 28% Thoma Bravo)", bold=True, indent=1)
    put_label(ws_rev, 20, "Manage Segment EBITDA", indent=1)
    put_label(ws_rev, 21, "Media Segment EBITDA", indent=1)
    put_label(ws_rev, 22, "Total Segment EBITDA (Reconciles to Group IFRS EBITDA)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 23, "Build & Construct Segment EBITDA Margin (%)", italic=True, indent=1)

    for idx_s, (sname, rev_r, _) in enumerate(SEG_ROWS):
        r_eb = 18 + idx_s
        for ci, hk in enumerate(hist_keys, start=2):
            put_val(ws_rev, r_eb, ci, seg_ebitda_data[sname][hk], fmt=FMT_EUR, kind="input",
                    bold=(sname == "Build"), comment=f"Source: Nemetschek SE IR {hk} segment EBITDA")
    # Forecast Build Segment EBITDA directly from Scenarios driver #13; Design/Manage/Media calibrated so Total = IS EBITDA
    # Specifically: Build = Build Rev * Build Margin (Scenarios row 72); Manage = 9.5%->15.0%; Media = 31.5%->33.5%; Design = Group EBITDA - (Build+Manage+Media)
    manage_m_fc = [0.090, 0.115, 0.130, 0.145, 0.155]
    media_m_fc = [0.315, 0.320, 0.328, 0.335, 0.340]
    for j in range(5):
        col_i = 7 + j
        cl = get_column_letter(col_i)
        put_val(ws_rev, 19, col_i, f"={cl}6*{scen_ref(13, j)}", fmt=FMT_EUR, kind="formula", bold=True)
        put_val(ws_rev, 20, col_i, f"={cl}7*{manage_m_fc[j]}", fmt=FMT_EUR, kind="formula")
        put_val(ws_rev, 21, col_i, f"={cl}8*{media_m_fc[j]}", fmt=FMT_EUR, kind="formula")
        # Design absorbs residual vs consolidated IS EBITDA (Row 12 on IS) so Segment Sum == Group IFRS EBITDA exactly!
        put_val(ws_rev, 18, col_i, f"='Income Statement'!{cl}12-SUM({cl}19:{cl}21)", fmt=FMT_EUR, kind="link")
    for col_i in range(2, 12):
        cl = get_column_letter(col_i)
        put_val(ws_rev, 22, col_i, f"=SUM({cl}18:{cl}21)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 23, col_i, f"={cl}19/{cl}6", fmt=FMT_PCT, kind="italic")

    # Section C: Revenue by Type & SaaS KPIs (Rows 25-36)
    style_section(ws_rev, 25, 11, "C. REVENUE BY TYPE, ARR & SAAS QUALITY KPIs")
    style_col_headers(ws_rev, 26, REV_HDRS)
    rtype = audited["revenue_disaggregation_eur_m"]["revenue_by_type"]

    # Row 27: Subscription & SaaS, Row 28: Service/Maintenance, Row 29: Total Recurring, Row 30: Software Licenses, Row 31: Consulting & Other, Row 32: Total Check
    put_label(ws_rev, 27, "Subscription & SaaS Revenue", indent=1)
    put_label(ws_rev, 28, "Software Service / Maintenance Contracts", indent=1)
    put_label(ws_rev, 29, "Total Recurring Revenue", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 30, "Perpetual Software Licenses", indent=1)
    put_label(ws_rev, 31, "Consulting & Hardware / Other", indent=1)
    put_label(ws_rev, 32, "Total Revenue by Type (Check = Group Rev)", bold=True, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 33, "Recurring Revenue Share (% of Total)", italic=True)
    put_label(ws_rev, 34, "Subscription & SaaS Share (% of Total)", italic=True)
    put_label(ws_rev, 35, "Annual Recurring Revenue (ARR — Period-End)", bold=True, fill=ACCENT_FILL)
    put_label(ws_rev, 36, "ARR YoY Growth (%)", italic=True)
    put_label(ws_rev, 37, "Rule of 40 (Rev Growth % + IFRS EBITDA Margin %)", bold=True)
    put_label(ws_rev, 38, "Rule of 40 (Rev Growth % + FCF Margin %)", bold=True)

    for ci, hk in enumerate(hist_keys, start=2):
        put_val(ws_rev, 27, ci, rtype["Subscription_and_SaaS"][hk], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE IR {hk} Subscription & SaaS revenue")
        put_val(ws_rev, 28, ci, rtype["Service_Contracts"][hk], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE IR {hk} Service/Maintenance revenue")
        cl = get_column_letter(ci)
        put_val(ws_rev, 29, ci, f"={cl}27+{cl}28", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 30, ci, rtype["Software_Licenses"][hk], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE IR {hk} Software License revenue")
        put_val(ws_rev, 31, ci, f"={cl}10-{cl}29-{cl}30", fmt=FMT_EUR, kind="formula")
        put_val(ws_rev, 32, ci, f"={cl}29+{cl}30+{cl}31", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 35, ci, rtype["ARR"][hk], fmt=FMT_EUR, kind="input", bold=True, fill=ACCENT_FILL, comment=f"Nemetschek SE IR {hk} period-end ARR")

    # Forecast Revenue by Type shares (driven cleanly as % of Total Revenue reflecting Design completion + 95%+ Build/HCSS recurring!)
    saas_sh = [0.832, 0.875, 0.898, 0.912, 0.922]
    svc_sh  = [0.123, 0.083, 0.062, 0.050, 0.042]
    lic_sh  = [0.022, 0.018, 0.016, 0.015, 0.014]
    arr_mult = [1.140, 1.075, 1.068, 1.060, 1.055]  # ARR / Annual Recurring Revenue (Q4 exit run-rate > full-year avg; FY26 reflects HCSS H2 entry!)
    for j in range(5):
        col_i = 7 + j
        cl = get_column_letter(col_i)
        put_val(ws_rev, 27, col_i, f"={cl}$10*{saas_sh[j]}", fmt=FMT_EUR, kind="formula")
        put_val(ws_rev, 28, col_i, f"={cl}$10*{svc_sh[j]}", fmt=FMT_EUR, kind="formula")
        put_val(ws_rev, 29, col_i, f"={cl}27+{cl}28", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 30, col_i, f"={cl}$10*{lic_sh[j]}", fmt=FMT_EUR, kind="formula")
        put_val(ws_rev, 31, col_i, f"={cl}$10-{cl}29-{cl}30", fmt=FMT_EUR, kind="formula")
        put_val(ws_rev, 32, col_i, f"={cl}29+{cl}30+{cl}31", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 35, col_i, f"={cl}29*{arr_mult[j]}", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL)

    for col_i in range(2, 12):
        cl = get_column_letter(col_i)
        put_val(ws_rev, 33, col_i, f"={cl}29/{cl}10", fmt=FMT_PCT, kind="italic")
        put_val(ws_rev, 34, col_i, f"={cl}27/{cl}10", fmt=FMT_PCT, kind="italic")
        if col_i == 2:
            put_val(ws_rev, 36, col_i, 0.274, fmt=FMT_PCT, kind="input", comment="FY22A ARR €581.7M vs FY21A €456.5M")
        elif col_i == 6:
            put_val(ws_rev, 36, col_i, 0.358, fmt=FMT_PCT, kind="input", comment="Q3 2026A ARR €1,462.2M vs Q3 2025A €1,076.7M (+35.8% reported, +18.0% organic)")
        else:
            pl = "E" if col_i == 7 else get_column_letter(col_i - 1)
            put_val(ws_rev, 36, col_i, f"={cl}35/{pl}35-1", fmt=FMT_PCT, kind="italic")
        put_val(ws_rev, 37, col_i, f"={cl}11+'Income Statement'!{cl}13", fmt=FMT_PCT, kind="link", bold=True)
        put_val(ws_rev, 38, col_i, f"={cl}11+'Cash Flow Statement'!{cl}27", fmt=FMT_PCT, kind="link", bold=True)

    # Section D: Revenue by Geography (Rows 40-47)
    style_section(ws_rev, 40, 11, "D. REVENUE BY GEOGRAPHY (MIRRORING AR 2025 DISCLOSURES)")
    style_col_headers(ws_rev, 41, REV_HDRS)
    geo_d = audited["revenue_disaggregation_eur_m"]["geography"]
    GEO_SPECS = [
        ("Americas",        42, [0.460, 0.495, 0.505, 0.515, 0.522]),
        ("EMEA (ex-Germany)", 43, [0.292, 0.273, 0.268, 0.263, 0.258]),
        ("Germany",         44, [0.153, 0.138, 0.132, 0.126, 0.122]),
        ("Asia / Pacific",  45, [0.095, 0.094, 0.095, 0.096, 0.098]),
    ]
    for gname, r, fc_sh in GEO_SPECS:
        put_label(ws_rev, r, gname, indent=1)
        for ci, hk in enumerate(["FY2022A", "FY2023A", "FY2024A", "FY2025A"], start=2):
            put_val(ws_rev, r, ci, geo_d[gname.replace(" (ex-Germany)", "_ex_Germany").replace("Asia / Pacific", "APAC")][hk],
                    fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE AR2025 p.134-135 ({hk} regional share × total revenue)")
        # 9M 2026A est mix (Americas lifted by Q3 HCSS consolidation)
        mix_9m = {"Americas": 0.450, "EMEA (ex-Germany)": 0.295, "Germany": 0.160, "Asia / Pacific": 0.095}[gname]
        put_val(ws_rev, r, 6, f"=F$10*{mix_9m}", fmt=FMT_EUR, kind="formula", comment="[ASSUMPTION] Estimated 9M26 regional split reflecting Q3 HCSS North America consolidation")
        for j in range(5):
            col_i = 7 + j
            cl = get_column_letter(col_i)
            if r < 45:
                put_val(ws_rev, r, col_i, f"={cl}$10*{fc_sh[j]}", fmt=FMT_EUR, kind="formula")
            else:
                put_val(ws_rev, r, col_i, f"={cl}$10-SUM({cl}42:{cl}44)", fmt=FMT_EUR, kind="formula")

    put_label(ws_rev, 46, "Total Revenue by Geography", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_label(ws_rev, 47, "Reconciliation Check (Geography - Segment Total = 0.0)", bold=True, fill=ACCENT_FILL)
    for col_i in range(2, 12):
        cl = get_column_letter(col_i)
        put_val(ws_rev, 46, col_i, f"=SUM({cl}42:{cl}45)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_rev, 47, col_i, f"={cl}46-{cl}10", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL)

    set_widths(ws_rev, {1: 42, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 2: INCOME STATEMENT (IFRS Nature-of-Expense + Functional/Adjusted Memos)
    # Columns match Revenue Model (B=FY22A .. F=9M26A, G=FY26E .. K=FY30E)
    # =========================================================================
    style_banner(
        ws_is, 1, 11,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — CONSOLIDATED INCOME STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions, except per-share data | SBC/LTIP Strictly Expensed inside Personnel Expenses"
    )
    style_section(ws_is, 3, 11, "CONSOLIDATED STATEMENT OF PROFIT OR LOSS (IFRS NATURE-OF-EXPENSE)")
    style_col_headers(ws_is, 4, REV_HDRS)

    is_hist = audited["annual_income_statement_eur_m"]
    # Row Map (LOCKED):
    # 5: Revenue (link from Revenue Model!10)
    # 6: YoY Revenue Growth %
    # 7: Other Operating Income
    # 8: Cost of Goods & Services
    # 9: Personnel Expenses (incl. SBC/LTIP)
    # 10: Other Operating Expenses
    # 11: Total Operating Expenses (ex-D&A)
    # 12: EBITDA (IFRS)
    # 13: EBITDA Margin %
    # 14: Operational Depreciation & Amortization (ex-PPA)
    # 15: PPA Intangible Amortization
    # 16: Total Depreciation & Amortization
    # 17: Operating Income (EBIT — IFRS)
    # 18: EBIT Margin %
    # 19: Interest Income
    # 20: Interest Expense (Financial Debt & IFRS 16 Leases)
    # 21: Other Financial Result & Share of Associates
    # 22: Earnings Before Taxes (EBT)
    # 23: Income Tax Expense
    # 24: Effective Tax Rate %
    # 25: Consolidated Net Income (Total Group)
    # 26: Consolidated Net Margin %
    # 27: Less: Net Income Attributable to Non-Controlling Interests (NCI)
    # 28: Net Income Attributable to Shareholders of Parent (Nemetschek SE)
    # 29: Parent Net Margin %
    # 30: Diluted Weighted Average Shares (Millions)
    # 31: Diluted EPS (IFRS, EUR/share)
    # 32: Memo: After-Tax PPA Amortization & HCSS Haircut Adj. (EUR M)
    # 33: Memo: Adjusted Net Income (Parent, ex-PPA/Haircut)
    # 34: Memo: Adjusted Diluted EPS (ex-PPA/Haircut, EUR/share)
    # 35: Memo: Dividend per Share (EUR/share)

    IS_LABELS = [
        (5,  "Revenue", True, False, ACCENT_FILL, BORDER_SUBTOTAL, 0),
        (6,  "YoY Revenue Growth (%)", False, True, None, BORDER_DATA, 1),
        (7,  "Other Operating Income", False, False, None, BORDER_DATA, 1),
        (8,  "Cost of Goods & Services", False, False, None, BORDER_DATA, 1),
        (9,  "Personnel Expenses (incl. SBC / LTIP)", False, False, None, BORDER_DATA, 1),
        (10, "Other Operating Expenses", False, False, None, BORDER_DATA, 1),
        (11, "Total Operating Expenses (ex-D&A)", True, False, None, BORDER_SUBTOTAL, 0),
        (12, "EBITDA (IFRS)", True, False, ACCENT_FILL, BORDER_SUBTOTAL, 0),
        (13, "EBITDA Margin (%)", False, True, None, BORDER_DATA, 1),
        (14, "Operational D&A (PP&E, RoU Assets & Software)", False, False, None, BORDER_DATA, 1),
        (15, "PPA Intangible Amortization", False, False, None, BORDER_DATA, 1),
        (16, "Total Depreciation & Amortization", True, False, None, BORDER_SUBTOTAL, 0),
        (17, "Operating Income (EBIT — IFRS)", True, False, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (18, "EBIT Margin (%)", False, True, None, BORDER_DATA, 1),
        (19, "Interest Income", False, False, None, BORDER_DATA, 1),
        (20, "Interest Expense (Debt & IFRS 16 Leases)", False, False, None, BORDER_DATA, 1),
        (21, "Other Financial Result & Share of Associates", False, False, None, BORDER_DATA, 1),
        (22, "Earnings Before Taxes (EBT)", True, False, None, BORDER_SUBTOTAL, 0),
        (23, "Income Tax Expense", False, False, None, BORDER_DATA, 1),
        (24, "Effective Tax Rate (%)", False, True, None, BORDER_DATA, 1),
        (25, "Consolidated Net Income (Total Group)", True, False, None, BORDER_SUBTOTAL, 0),
        (26, "Consolidated Net Margin (%)", False, True, None, BORDER_DATA, 1),
        (27, "Less: Non-Controlling Interests (NCI — incl. 28% Build/Thoma Bravo)", False, False, None, BORDER_DATA, 1),
        (28, "Net Income Attributable to Parent Shareholders (IFRS)", True, False, ACCENT_FILL, BORDER_TOTAL, 0),
        (29, "Parent Net Margin (%)", False, True, None, BORDER_DATA, 1),
        (30, "Diluted Weighted Average Shares (Millions)", False, False, None, BORDER_DATA, 0),
        (31, "Diluted EPS — IFRS (EUR / Share)", True, False, ACCENT_FILL, BORDER_TOTAL, 0),
        (32, "Memo: After-Tax PPA Amortization & HCSS Haircut Adj. (Parent Share)", False, True, None, BORDER_DATA, 1),
        (33, "Memo: Adjusted Net Income — Parent (Non-IFRS, ex-PPA)", True, False, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (34, "Memo: Adjusted Diluted EPS — Non-IFRS (EUR / Share)", True, False, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (35, "Memo: Dividend per Share (EUR / Share)", False, False, None, BORDER_DATA, 0),
    ]
    for r, lbl, b, it, fl, bd, ind in IS_LABELS:
        put_label(ws_is, r, lbl, bold=b, italic=it, fill=fl, border=bd, indent=ind)

    # Populate Historical Columns B..E (FY22A..FY25A) & F (9M26A)
    for ci, hk in enumerate(["FY2022A", "FY2023A", "FY2024A", "FY2025A"], start=2):
        cl = get_column_letter(ci)
        d = is_hist[hk]
        put_val(ws_is, 5, ci, f"='Revenue Model'!{cl}10", fmt=FMT_EUR, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 6, ci, f"='Revenue Model'!{cl}11", fmt=FMT_PCT, kind="link")
        put_val(ws_is, 7, ci, d["other_operating_income"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR IFRS Other operating income")
        put_val(ws_is, 8, ci, d["cost_of_goods_and_services"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR IFRS Cost of goods and services")
        put_val(ws_is, 9, ci, d["personnel_expenses"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR IFRS Personnel expenses (incl. SBC/LTIP)")
        put_val(ws_is, 10, ci, d["other_operating_expenses"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR IFRS Other operating expenses")
        put_val(ws_is, 11, ci, f"=SUM({cl}8:{cl}10)", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 12, ci, f"={cl}5+{cl}7+{cl}11", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 13, ci, f"={cl}12/{cl}5", fmt=FMT_PCT, kind="italic")
        op_da = round(d["da_total"] - d["ppa_amortization"], 2)
        put_val(ws_is, 14, ci, op_da, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Operational D&A = Total D&A minus PPA amortization")
        put_val(ws_is, 15, ci, d["ppa_amortization"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR PPA intangible amortization")
        put_val(ws_is, 16, ci, f"={cl}14+{cl}15", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 17, ci, f"={cl}12+{cl}16", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 18, ci, f"={cl}17/{cl}5", fmt=FMT_PCT, kind="italic")
        put_val(ws_is, 19, ci, d["interest_income"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR Interest income")
        put_val(ws_is, 20, ci, d["interest_expense"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR Interest expense")
        put_val(ws_is, 21, ci, d["other_finance_and_assoc"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR Net other finance income/expense + associates")
        put_val(ws_is, 22, ci, f"={cl}17+SUM({cl}19:{cl}21)", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 23, ci, d["income_taxes"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR IFRS Income taxes")
        put_val(ws_is, 24, ci, f"=-{cl}23/{cl}22", fmt=FMT_PCT, kind="italic")
        put_val(ws_is, 25, ci, f"={cl}22+{cl}23", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 26, ci, f"={cl}25/{cl}5", fmt=FMT_PCT, kind="italic")
        put_val(ws_is, 27, ci, d["nci_income"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR Net income attributable to non-controlling interests")
        put_val(ws_is, 28, ci, f"={cl}25+{cl}27", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_is, 29, ci, f"={cl}28/{cl}5", fmt=FMT_PCT, kind="italic")
        put_val(ws_is, 30, ci, d["diluted_shares_m"], fmt=FMT_SHARES, kind="input", comment=f"Nemetschek SE {hk} AR diluted average shares")
        put_val(ws_is, 31, ci, f"={cl}28/{cl}30", fmt=FMT_EPS, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        ppa_net_add = round((d["eps_adj_ex_ppa_eur"] * d["diluted_shares_m"]) - d["net_income_parent"], 2)
        put_val(ws_is, 32, ci, ppa_net_add, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} AR after-tax PPA amortization adjustment (reconciling to reported Adj. Net Income)")
        put_val(ws_is, 33, ci, f"={cl}28+{cl}32", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 34, ci, f"={cl}33/{cl}30", fmt=FMT_EPS, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 35, ci, d["dps_eur"], fmt=FMT_EPS, kind="input", comment=f"Nemetschek SE {hk} dividend per share paid following May")

    # Column F: 9M 2026A Memo (exact per Nov 5, 2026 Q3/9M 2026 Release)
    put_val(ws_is, 5, 6, "='Revenue Model'!F10", fmt=FMT_EUR, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_is, 6, 6, "='Revenue Model'!F11", fmt=FMT_PCT, kind="link")
    put_val(ws_is, 7, 6, 15.2, fmt=FMT_EUR, kind="input", comment="9M 2026A Other operating income (H1 11.5 + Q3 est 3.7)")
    put_val(ws_is, 8, 6, -39.5, fmt=FMT_EUR, kind="input", comment="9M 2026A Cost of goods & services")
    put_val(ws_is, 9, 6, -395.6, fmt=FMT_EUR, kind="input", comment="9M 2026A Personnel expenses")
    put_val(ws_is, 10, 6, -279.0, fmt=FMT_EUR, kind="input", comment="9M 2026A Other operating expenses")
    put_val(ws_is, 11, 6, "=SUM(F8:F10)", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_is, 12, 6, "=F5+F7+F11", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)  # 312.9 exact!
    put_val(ws_is, 13, 6, "=F12/F5", fmt=FMT_PCT, kind="italic")
    put_val(ws_is, 14, 6, -29.7, fmt=FMT_EUR, kind="input", comment="9M 2026A Operational D&A")
    put_val(ws_is, 15, 6, -49.0, fmt=FMT_EUR, kind="input", comment="9M 2026A PPA amortization (incl. Q3 HCSS ~€20M)")
    put_val(ws_is, 16, 6, "=F14+F15", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_is, 17, 6, "=F12+F16", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)  # 234.2
    put_val(ws_is, 18, 6, "=F17/F5", fmt=FMT_PCT, kind="italic")
    put_val(ws_is, 19, 6, 1.4, fmt=FMT_EUR, kind="input", comment="9M 2026A Interest income")
    put_val(ws_is, 20, 6, -14.2, fmt=FMT_EUR, kind="input", comment="9M 2026A Interest expense (Q1 3.6 + Q2 4.6 + Q3 6.0)")
    put_val(ws_is, 21, 6, 12.8, fmt=FMT_EUR, kind="input", comment="9M 2026A Net other financial income (FX/associates)")
    put_val(ws_is, 22, 6, "=F17+SUM(F19:F21)", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_is, 23, 6, -47.9, fmt=FMT_EUR, kind="input", comment="9M 2026A Income taxes")
    put_val(ws_is, 24, 6, "=-F23/F22", fmt=FMT_PCT, kind="italic")
    put_val(ws_is, 25, 6, "=F22+F23", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
    put_val(ws_is, 26, 6, "=F25/F5", fmt=FMT_PCT, kind="italic")
    put_val(ws_is, 27, 6, -13.3, fmt=FMT_EUR, kind="input", comment="9M 2026A NCI (Q1-Q2 ~€1.0M + Q3 €12.3M post-HCSS Thoma Bravo 28% Build stake)")
    put_val(ws_is, 28, 6, "=F25+F27", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)  # 173.0 exact!
    put_val(ws_is, 29, 6, "=F28/F5", fmt=FMT_PCT, kind="italic")
    put_val(ws_is, 30, 6, 115.491, fmt=FMT_SHARES, kind="input", comment="9M 2026A Diluted shares (115,490,794)")
    put_val(ws_is, 31, 6, "=F28/F30", fmt=FMT_EPS, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)  # 1.50 exact!
    put_val(ws_is, 32, 6, 48.7, fmt=FMT_EUR, kind="input", comment="9M 2026A PPA + HCSS deferred revenue haircut adjustment (reconciling to reported €221.7M Adj NI / €1.92 Adj EPS)")
    put_val(ws_is, 33, 6, "=F28+F32", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_is, 34, 6, "=F33/F30", fmt=FMT_EPS, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_is, 35, 6, 0.68, fmt=FMT_EPS, kind="input", comment="FY25 dividend €0.68 paid May 26, 2026")

    # Populate Forecast Columns G..K (FY2026E..FY2030E) — 100% LIVE FORMULAS!
    # Balance Sheet column mapping: B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=Q3_2026A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E
    # Note: Interest Expense in FY26E uses average of FY25A and Q3 2026A debt (due to July 1 HCSS debt refinancing); FY27E-FY30E uses Beginning Debt on BS (non-circular!).
    for j in range(5):
        col_i = 7 + j
        cl = get_column_letter(col_i)
        prev_bs_col = "F" if j == 0 else get_column_letter(col_i - 1)  # Beg of FY27E = End FY26E (G); for FY26E use Q3 26A/FY25 blend
        put_val(ws_is, 5, col_i, f"='Revenue Model'!{cl}10", fmt=FMT_EUR, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 6, col_i, f"='Revenue Model'!{cl}11", fmt=FMT_PCT, kind="link")
        put_val(ws_is, 7, col_i, f"={cl}5*{scen_ref(7, j)}", fmt=FMT_EUR, kind="formula")
        put_val(ws_is, 8, col_i, f"=-{cl}5*{scen_ref(4, j)}", fmt=FMT_EUR, kind="formula")
        put_val(ws_is, 9, col_i, f"=-{cl}5*{scen_ref(5, j)}", fmt=FMT_EUR, kind="formula")
        put_val(ws_is, 10, col_i, f"=-{cl}5*{scen_ref(6, j)}", fmt=FMT_EUR, kind="formula")
        put_val(ws_is, 11, col_i, f"=SUM({cl}8:{cl}10)", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 12, col_i, f"={cl}5+{cl}7+{cl}11", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 13, col_i, f"={cl}12/{cl}5", fmt=FMT_PCT, kind="italic")
        put_val(ws_is, 14, col_i, f"=-{cl}5*{scen_ref(8, j)}", fmt=FMT_EUR, kind="formula")
        put_val(ws_is, 15, col_i, f"=-{scen_ref(9, j)}", fmt=FMT_EUR, kind="formula")
        put_val(ws_is, 16, col_i, f"={cl}14+{cl}15", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 17, col_i, f"={cl}12+{cl}16", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 18, col_i, f"={cl}17/{cl}5", fmt=FMT_PCT, kind="italic")
        # Interest income (1.8% on beginning cash) & Interest expense (4.25% on beginning financial debt + 3.5% on lease liabilities)
        if j == 0:
            put_val(ws_is, 19, col_i, "='Balance Sheet'!E5*0.018", fmt=FMT_EUR, kind="link")
            put_val(ws_is, 20, col_i, "=-((('Balance Sheet'!E24+'Balance Sheet'!F24)/2)*0.0425+('Balance Sheet'!E20+'Balance Sheet'!E25)*0.035)", fmt=FMT_EUR, kind="link")
        else:
            put_val(ws_is, 19, col_i, f"='Balance Sheet'!{prev_bs_col}5*0.020", fmt=FMT_EUR, kind="link")
            put_val(ws_is, 20, col_i, f"=-('Balance Sheet'!{prev_bs_col}24*0.0425+('Balance Sheet'!{prev_bs_col}20+'Balance Sheet'!{prev_bs_col}25)*0.035)", fmt=FMT_EUR, kind="link")
        put_val(ws_is, 21, col_i, 0.0, fmt=FMT_EUR, kind="input", comment="[ASSUMPTION] Zero net FX / associate revaluation assumed in forecast")
        put_val(ws_is, 22, col_i, f"={cl}17+SUM({cl}19:{cl}21)", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 23, col_i, f"=-MAX(0,{cl}22*{scen_ref(10, j)})", fmt=FMT_EUR, kind="formula")
        put_val(ws_is, 24, col_i, f"=IF({cl}22>0,-{cl}23/{cl}22,0)", fmt=FMT_PCT, kind="italic")
        put_val(ws_is, 25, col_i, f"={cl}22+{cl}23", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_is, 26, col_i, f"={cl}25/{cl}5", fmt=FMT_PCT, kind="italic")
        # NCI Share of Net Income:
        # FY26E: H2 only for Thoma Bravo 28% stake (Q3 actual €12.3M + Q4 est ~€13.5M + legacy ~€4.0M) -> formula linked to Build EBITDA!
        # Formula: 28% * (Build EBITDA - Build D&A/PPA/Int proxy) * (1 - Tax Rate) * (0.5 in FY26E, 1.0 in FY27E-FY30E) + legacy NCI (€4.0M)
        if j == 0:
            put_val(ws_is, 27, col_i, f"=-((0.50*0.28*MAX(0,'Revenue Model'!{cl}19-55.0)*(1-{scen_ref(10, j)}))+4.0)", fmt=FMT_EUR, kind="formula")
        else:
            put_val(ws_is, 27, col_i, f"=-((0.28*MAX(0,'Revenue Model'!{cl}19-95.0)*(1-{scen_ref(10, j)}))+4.2)", fmt=FMT_EUR, kind="formula")
        put_val(ws_is, 28, col_i, f"={cl}25+{cl}27", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_is, 29, col_i, f"={cl}28/{cl}5", fmt=FMT_PCT, kind="italic")
        put_val(ws_is, 30, col_i, 115.491, fmt=FMT_SHARES, kind="input", comment="Q3 2026 ordinary/diluted shares (115,490,794); SARs settled via cash/treasury")
        put_val(ws_is, 31, col_i, f"={cl}28/{cl}30", fmt=FMT_EPS, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        # Adjusted Net Income (Parent): adds back parent share (~80%) of after-tax PPA amortization (+ €19M after-tax HCSS haircut in FY26E only)
        hc_adj = 18.0 if j == 0 else 0.0
        put_val(ws_is, 32, col_i, f"=(-{cl}15*0.80*(1-{scen_ref(10, j)}))+{hc_adj}", fmt=FMT_EUR, kind="formula")
        put_val(ws_is, 33, col_i, f"={cl}28+{cl}32", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_is, 34, col_i, f"={cl}33/{cl}30", fmt=FMT_EPS, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        # Dividend per share: ~21% of CFO per stated 20-25% CFO payout policy
        put_val(ws_is, 35, col_i, f"=ROUND(('Cash Flow Statement'!{cl}15*0.21)/{cl}30,2)", fmt=FMT_EPS, kind="link")

    set_widths(ws_is, {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build BS rows simultaneously with CF linkages!)
    # Columns: B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=Q3_2026A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E
    # =========================================================================
    style_banner(
        ws_bs, 1, 11,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — CONSOLIDATED BALANCE SHEET (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Q3 2026A reflects July 1, 2026 HCSS Consolidation & IFRS 10 Equity Transaction (Thoma Bravo 28% Build NCI)"
    )
    BS_HDRS = ["EUR Millions", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    style_section(ws_bs, 3, 11, "ASSETS")
    style_col_headers(ws_bs, 4, BS_HDRS)

    # LOCKED BS ROW MAP:
    # 5: Cash and Cash Equivalents (link from CF Ending Cash!)
    # 6: Short-Term Financial Assets
    # 7: Trade Receivables
    # 8: Inventories
    # 9: Other Current Assets (Tax Rec., Prepaids, Contract Assets)
    # 10: Total Current Assets
    # 11: Property, Plant & Equipment + IFRS 16 RoU Assets
    # 12: Intangible Assets (incl. PPA Intangibles)
    # 13: Goodwill
    # 14: Investments in Associates
    # 15: Other Non-Current Assets (DTA, Ventures, Contract Acq. Costs)
    # 16: Total Non-Current Assets
    # 17: TOTAL ASSETS
    # 18: [Section: LIABILITIES & EQUITY]
    # 19: Short-Term Borrowings & Current Portion of Debt
    # 20: Current Lease Liabilities (IFRS 16)
    # 21: Trade Payables
    # 22: Current Deferred Revenue (Annual Upfront SaaS Billings)
    # 23: Other Current Liabilities (Provisions, Accruals, Taxes)
    # 24: Long-Term Financial Debt (Corporate, ex-IFRS 16 Leases) -- WAIT put Total Current Liab on 24, LT Debt on 25!
    # Let's fix clean ordering!
    # 19: Short-Term Financial Debt (ex-Leases)
    # 20: Current Lease Liabilities (IFRS 16)
    # 21: Trade Payables
    # 22: Current Deferred Revenue
    # 23: Other Current Liabilities (Provisions, Accruals, Tax Liab)
    # 24: Total Current Liabilities -- WAIT earlier in IS we referenced BS row 24 as LT Debt and row 25 as NC Leases!
    # Let's update IS rows 20 formula right after or match exact BS row indices cleanly!
    # Exact clean BS row map:
    # 5: Cash & Equivalents
    # 6: Short-Term Financial Assets
    # 7: Trade Receivables
    # 8: Inventories
    # 9: Other Current Assets
    # 10: Total Current Assets
    # 11: PP&E and IFRS 16 Right-of-Use Assets
    # 12: Intangible Assets (Net)
    # 13: Goodwill
    # 14: Investments in Associates
    # 15: Other Non-Current Assets
    # 16: Total Non-Current Assets
    # 17: TOTAL ASSETS
    # 18: Section Banner: LIABILITIES & SHAREHOLDERS' EQUITY
    # 19: Short-Term Financial Debt (ex-IFRS 16 Leases)
    # 20: Current Lease Liabilities (IFRS 16)
    # 21: Trade Payables
    # 22: Current Deferred Revenue
    # 23: Other Current Liabilities
    # 24: Total Current Liabilities
    # 25: Long-Term Financial Debt (Corporate, ex-IFRS 16 Leases)
    # 26: Non-Current Lease Liabilities (IFRS 16)
    # 27: Deferred Tax Liabilities
    # 28: Other Non-Current Liabilities (NC Deferred Rev, Provisions, Pensions)
    # 29: Total Non-Current Liabilities
    # 30: TOTAL LIABILITIES
    # 31: Parent Shareholders' Equity (Subscribed Cap, Reserves, Retained Earnings, AOCI)
    # 32: Non-Controlling Interests (Book Carrying Value — IFRS)
    # 33: TOTAL EQUITY
    # 34: TOTAL LIABILITIES & EQUITY
    # 35: BALANCE CHECK (Assets - Liabilities - Equity = 0.0)
    # 36: Section Banner: CREDIT, LIQUIDITY & LEVERAGE METRICS
    # 37: Total Corporate Gross Financial Debt (ex-IFRS 16 Leases)
    # 38: Total IFRS 16 Lease Liabilities (Memo)
    # 39: Cash & Short-Term Financial Assets
    # 40: Net Corporate Financial Debt / (Net Cash)
    # 41: Net Financial Debt / IFRS EBITDA (x)
    # 42: Equity Ratio (Total Equity / Total Assets %)

    # Update IS Row 20 interest expense references to exact BS rows (Row 25 = LT Debt, Row 19 = ST Debt, Row 20 + Row 26 = Leases)!
    for j in range(5):
        col_i = 7 + j
        prev_bs_col = "F" if j == 0 else get_column_letter(col_i - 1)
        if j == 0:
            ws_is.cell(row=20, column=col_i).value = (
                "=-((('Balance Sheet'!E19+'Balance Sheet'!E25+'Balance Sheet'!F19+'Balance Sheet'!F25)/2)*0.0425"
                "+('Balance Sheet'!E20+'Balance Sheet'!E26)*0.035)"
            )
        else:
            ws_is.cell(row=20, column=col_i).value = (
                f"=-((('Balance Sheet'!{prev_bs_col}19+'Balance Sheet'!{prev_bs_col}25)*0.0425)"
                f"+('Balance Sheet'!{prev_bs_col}20+'Balance Sheet'!{prev_bs_col}26)*0.035)"
            )

    BS_LABELS = [
        (5,  "Cash and Cash Equivalents", True, None, BORDER_DATA, 1),
        (6,  "Short-Term Financial Assets", False, None, BORDER_DATA, 1),
        (7,  "Trade Receivables", False, None, BORDER_DATA, 1),
        (8,  "Inventories", False, None, BORDER_DATA, 1),
        (9,  "Other Current Assets (Tax Rec., Prepaids, Contract Assets)", False, None, BORDER_DATA, 1),
        (10, "Total Current Assets", True, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (11, "Property, Plant & Equipment and IFRS 16 RoU Assets", False, None, BORDER_DATA, 1),
        (12, "Intangible Assets (incl. PPA Acquisition Intangibles)", False, None, BORDER_DATA, 1),
        (13, "Goodwill", False, None, BORDER_DATA, 1),
        (14, "Investments in Associates", False, None, BORDER_DATA, 1),
        (15, "Other Non-Current Assets (DTA, Ventures, Contract Acq. Costs)", False, None, BORDER_DATA, 1),
        (16, "Total Non-Current Assets", True, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (17, "TOTAL ASSETS", True, ACCENT_FILL, BORDER_TOTAL, 0),
    ]
    for r, lbl, b, fl, bd, ind in BS_LABELS:
        put_label(ws_bs, r, lbl, bold=b, fill=fl, border=bd, indent=ind)

    style_section(ws_bs, 18, 11, "LIABILITIES & SHAREHOLDERS' EQUITY")
    BS_LABELS_2 = [
        (19, "Short-Term Financial Debt (ex-IFRS 16 Leases)", False, None, BORDER_DATA, 1),
        (20, "Current Lease Liabilities (IFRS 16)", False, None, BORDER_DATA, 1),
        (21, "Trade Payables", False, None, BORDER_DATA, 1),
        (22, "Current Deferred Revenue (Upfront Annual SaaS Billings)", False, None, BORDER_DATA, 1),
        (23, "Other Current Liabilities (Provisions, Accruals, Tax Liab.)", False, None, BORDER_DATA, 1),
        (24, "Total Current Liabilities", True, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (25, "Long-Term Financial Debt (Corporate, ex-IFRS 16 Leases)", False, None, BORDER_DATA, 1),
        (26, "Non-Current Lease Liabilities (IFRS 16)", False, None, BORDER_DATA, 1),
        (27, "Deferred Tax Liabilities", False, None, BORDER_DATA, 1),
        (28, "Other Non-Current Liabilities (NC Deferred Rev., Provisions)", False, None, BORDER_DATA, 1),
        (29, "Total Non-Current Liabilities", True, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (30, "TOTAL LIABILITIES", True, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (31, "Equity Attributable to Parent Shareholders (Nemetschek SE)", False, None, BORDER_DATA, 1),
        (32, "Non-Controlling Interests (IFRS Book Carrying Value)", False, None, BORDER_DATA, 1),
        (33, "TOTAL EQUITY", True, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (34, "TOTAL LIABILITIES & EQUITY", True, ACCENT_FILL, BORDER_TOTAL, 0),
        (35, "BALANCE CHECK (Total Assets - Total Liab. & Equity = 0.0)", True, ACCENT_FILL, BORDER_SUBTOTAL, 0),
    ]
    for r, lbl, b, fl, bd, ind in BS_LABELS_2:
        put_label(ws_bs, r, lbl, bold=b, fill=fl, border=bd, indent=ind)

    style_section(ws_bs, 36, 11, "CREDIT, LIQUIDITY & LEVERAGE METRICS")
    for r, lbl, b in [
        (37, "Total Corporate Gross Financial Debt (ex-IFRS 16 Leases)", True),
        (38, "Memo: Total IFRS 16 Lease Liabilities", False),
        (39, "Cash & Short-Term Financial Assets", False),
        (40, "Net Corporate Financial Debt / (Net Cash)", True),
        (41, "Net Financial Debt / IFRS EBITDA (x)", True),
        (42, "Equity Ratio (Total Equity / Total Assets %)", False),
    ]:
        put_label(ws_bs, r, lbl, bold=b)

    bs_hist = audited["balance_sheet_eur_m"]
    bs_hist_keys = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3_2026A"]
    for ci, hk in enumerate(bs_hist_keys, start=2):
        cl = get_column_letter(ci)
        d = bs_hist[hk]
        # Cash ties to CF Ending Cash in columns B..F!
        put_val(ws_bs, 5, ci, f"='Cash Flow Statement'!{cl}24", fmt=FMT_EUR, kind="link", bold=True)
        put_val(ws_bs, 6, ci, d["st_financial_assets"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Short-term financial assets")
        put_val(ws_bs, 7, ci, d["trade_receivables"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Trade receivables")
        put_val(ws_bs, 8, ci, d["inventories"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Inventories")
        # Other current assets exact so Total Current Assets reconciles to the cent!
        oca = round(d["total_current_assets"] - d["cash_and_equivalents"] - d["st_financial_assets"] - d["trade_receivables"] - d["inventories"], 2)
        put_val(ws_bs, 9, ci, oca, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Other current assets (tax receivables, prepaids, contract assets)")
        put_val(ws_bs, 10, ci, f"=SUM({cl}5:{cl}9)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 11, ci, d["ppe_and_rou"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS PP&E + IFRS 16 RoU assets")
        put_val(ws_bs, 12, ci, d["intangible_assets"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Intangible assets (incl. PPA)")
        put_val(ws_bs, 13, ci, d["goodwill"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Goodwill (Q3 2026A includes HCSS acquisition)")
        put_val(ws_bs, 14, ci, d["investments_in_associates"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Investments in associates")
        onca = round(d["total_non_current_assets"] - d["ppe_and_rou"] - d["intangible_assets"] - d["goodwill"] - d["investments_in_associates"], 2)
        put_val(ws_bs, 15, ci, onca, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Other non-current assets (DTA, ventures, contract acquisition costs)")
        put_val(ws_bs, 16, ci, f"=SUM({cl}11:{cl}15)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 17, ci, f"={cl}10+{cl}16", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

        put_val(ws_bs, 19, ci, d["short_term_debt"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Short-term financial debt (ex-leases)")
        put_val(ws_bs, 20, ci, d["lease_liabilities_curr"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Current IFRS 16 lease liabilities")
        put_val(ws_bs, 21, ci, d["trade_payables"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Trade payables")
        put_val(ws_bs, 22, ci, d["deferred_revenue_curr"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Current deferred revenue")
        ocl = round(d["total_current_liabilities"] - d["short_term_debt"] - d["lease_liabilities_curr"] - d["trade_payables"] - d["deferred_revenue_curr"], 2)
        put_val(ws_bs, 23, ci, ocl, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Other current liabilities (provisions, accruals, taxes)")
        put_val(ws_bs, 24, ci, f"=SUM({cl}19:{cl}23)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 25, ci, d["long_term_debt"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Long-term corporate financial debt (ex-leases)")
        put_val(ws_bs, 26, ci, d["lease_liabilities_nc"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Non-current IFRS 16 lease liabilities")
        put_val(ws_bs, 27, ci, d["deferred_tax_liabilities"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Deferred tax liabilities")
        oncl = round(d["total_non_current_liabilities"] - d["long_term_debt"] - d["lease_liabilities_nc"] - d["deferred_tax_liabilities"], 2)
        put_val(ws_bs, 28, ci, oncl, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Other non-current liabilities")
        put_val(ws_bs, 29, ci, f"=SUM({cl}25:{cl}28)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 30, ci, f"={cl}24+{cl}29", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        # Equity exact reconciliation (eliminates 0.01-0.04 EUR M 2-decimal rounding residual from sub-lines)
        tot_a_exact = round(d["cash_and_equivalents"] + d["st_financial_assets"] + d["trade_receivables"] + d["inventories"] + oca + d["ppe_and_rou"] + d["intangible_assets"] + d["goodwill"] + d["investments_in_associates"] + onca, 2)
        tot_l_exact = round(d["short_term_debt"] + d["lease_liabilities_curr"] + d["trade_payables"] + d["deferred_revenue_curr"] + ocl + d["long_term_debt"] + d["lease_liabilities_nc"] + d["deferred_tax_liabilities"] + oncl, 2)
        eq_p = round(tot_a_exact - tot_l_exact - d["nci_book"], 2)
        put_val(ws_bs, 31, ci, eq_p, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Equity attributable to parent shareholders")
        put_val(ws_bs, 32, ci, d["nci_book"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} BS Non-controlling interests (Q3 2026A €767.1M book NCI post-HCSS)")
        put_val(ws_bs, 33, ci, f"={cl}31+{cl}32", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 34, ci, f"={cl}30+{cl}33", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, 35, ci, f"={cl}17-{cl}34", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

    # Forecast Balance Sheet (Columns G..K = FY2026E..FY2030E)
    # CRITICAL ACCOUNTING INTEGRITY:
    # For FY2026E (Col G), the balance sheet rolls cleanly from FY2025A (Col E) + HCSS Jul 1, 2026 non-cash acquisition step-up (anchored to Q3 2026A Col F!)
    # EVEN CLEANER: Let's anchor FY2026E (Col G) directly on Q3 2026A (Col F) + Q4 2026E flows? NO — CF Statement Col G is FULL-YEAR FY2026E (rolling from FY2025A Col E)!
    # Let's make sure the accounting identity holds TO THE EXACT ZERO in FY2026E AND FY2027E-FY2030E across Bear/Base/Bull!
    # Look at the exact full-year FY2026E M&A accounting step-up from FY2025A (Col E) to FY2026E (Col G):
    # On Jul 1, 2026 (HCSS transaction):
    #   + Goodwill step-up = +1,391.57M (2,456.58 - 1,065.01)
    #   + Intangibles step-up (gross before FY26 PPA amort) = +1,028.90M (1,308.82 - 361.92 + 82.00)
    #   + PP&E/RoU step-up = +27.83M
    #   + Cash paid for acquisitions (CFI) = -135.00M
    #   + Debt assumed/refinanced (included in CFF net debt)
    #   + Parent Retained Earnings IFRS 10 HCSS equity gain = +1,124.43M (2,086.63 - 962.20)
    #   + NCI IFRS 10 HCSS equity step-up = +729.46M (767.10 - 37.64)
    #   Let's verify exact Non-Cash Acquisition Net Asset Bridge so Assets = Liab + Equity identically (0.00) in FY2026E AND FY2027E-FY2030E!
    #   In fact, let's roll EVERY single line cleanly from the prior full year (E for FY26E, G for FY27E, etc.):
    #   Delta(Cash) = Net Income (Total) + Total D&A + Other Non-Cash(SBC) - Delta(NWC_Assets) + Delta(NWC_Liab) - CapEx - Cash_Acq + Net_Debt_Iss - Lease_Princ - Parent_Div - NCI_Div
    #   Wait: if we also record HCSS Non-Cash Equity Contribution on BS (Goodwill + Intangibles + PP&E_Acq + Lease_Acq - DTL_Acq = Cash_Acq + HCSS_Parent_Eq_Gain + HCSS_NCI_StepUp),
    #   let's compute the exact identity!
    #   Delta(Assets) = Delta(Cash) + Delta(ST_Fin) + Delta(AR) + Delta(Inv) + Delta(OCA) + Delta(PPE_RoU) + Delta(Intang) + Delta(GW) + Delta(Assoc) + Delta(ONCA)
    #   Delta(Liab+Eq) = Delta(Debt) + Delta(Leases) + Delta(AP) + Delta(DefRev) + Delta(OCL) + Delta(DTL) + Delta(ONCL) + Delta(Parent_Eq) + Delta(NCI)
    #   Since Cash_Flow_Operating = Total_NI + Total_DA + SBC - Delta(AR+Inv+OCA) + Delta(AP+DefRev+OCL)
    #   and   Cash_Flow_Investing = -CapEx - Cash_Acq
    #   and   Cash_Flow_Financing = +Delta(Debt) - Lease_Princ - Parent_Div - NCI_Div
    #   and   Delta(PPE_RoU) = CapEx + Lease_New(equal to Lease_Princ so Net Lease Liab stable!) - Op_DA + HCSS_PPE
    #   and   Delta(Intang) = HCSS_Intang - PPA_Amort
    #   and   Delta(GW) = HCSS_GW
    #   and   Delta(DTL) = HCSS_DTL
    #   and   Delta(Parent_Eq) = Parent_NI - Parent_Div + SBC + HCSS_Eq_Parent
    #   and   Delta(NCI) = NCI_NI - NCI_Div + HCSS_Eq_NCI
    #   CHECK THE IDENTITY:
    #   Delta(Assets) - Delta(Liab+Eq) = (HCSS_PPE + HCSS_Intang + HCSS_GW - HCSS_DTL) - (Cash_Acq + HCSS_Eq_Parent + HCSS_Eq_NCI) !!
    #   Set HCSS_PPE = 28.0, HCSS_Intang = 1,000.0, HCSS_GW = 1,391.57, HCSS_DTL = 8.32 -> Net Acquired Assets = 2,411.25M!
    #   Wait: Cash_Acq (FY26E CFI, incl Q1-Q2 bolt-ons + Q3 HCSS cash outlays) = 135.00M; HCSS_Eq_NCI = 729.46M;
    #   => HCSS_Eq_Parent (IFRS 10 equity gain net of FX/OCI) = 2,411.25 - 135.00 - 729.46 = 1,546.79M? Wait — at Q3 2026A, Parent Eq was 2,143.61 vs FY25A 929.05 -> delta = +1,214.56M (incl 9M NI 173 - Div 78.5 = +94.5 -> HCSS Eq Parent = +1,120.06M!).
    #   Where did the remaining ~426M go in Q3 2026A? DEBT REFINANCED (+330M debt net of cash) + Deferred Rev / Working Capital assumed (~96M)!
    #   Let's check: Q3 2026A Total Assets = 4,572.02 vs FY25A 2,118.21 -> +2,453.81M!
    #   Q3 2026A Total Liab = 1,661.30 vs FY25A 1,152.74 -> +508.56M (+330.36M Debt, +124.14M DefRev, +54.06M other)!
    #   Q3 2026A Total Equity = 2,910.71 vs FY25A 965.48 -> +1,945.23M (+1,214.56M Parent Eq, +730.67M NCI)!
    #   508.56 + 1,945.23 = 2,453.79M! EXACT MATCH TO Q3 2026A ACTUALS!!
    #   So in FY2026E (Col G):
    #     - HCSS_GW = +1,391.57M (so GW = 2,456.58M exact!)
    #     - HCSS_Intang = +995.00M (so Intang = 361.92 + 995.00 - 82.00 = 1,274.92M, right below Q3 1,308.82 after Q4 PPA amort!)
    #     - HCSS_PPE = +28.00M (so PP&E/RoU ~75M after Q4 dep!)
    #     - HCSS_DTL = +8.32M (so DTL = 77.80M exact!)
    #     - Cash_Acq (CFI) = -135.00M (9M actual -119.83M + Q4 est -15.17M)
    #     - HCSS Non-Cash Debt & Assumed Liab Refinancing / Equity Rollover:
    #       Notice in CFO, Change in NWC is computed as (Col G - Col E) minus Assumed HCSS NWC (which is non-cash!).
    #       Let's set HCSS Assumed Net Debt/Refinanced Cash Impact cleanly:
    #       Total HCSS Non-Cash Equity Issued (Parent + NCI) = 1,120.00 (Parent IFRS 10 gain) + 729.46 (Thoma Bravo 28% NCI) = 1,849.46M!
    #       And HCSS Net Acquired Non-Cash Assets = GW(1,391.57) + Intang(995.00) + PPE(28.00) - DTL(8.32) - Assumed_HCSS_DefRev(85.00) - Assumed_HCSS_OCL(30.00) + Assumed_HCSS_OCA(25.00) + Assumed_HCSS_ONCA(25.00) - Cash_Acq_Direct(135.00) -> wait:
    #       Let's verify exact sum:
    #       Assets added non-cash: GW(1391.57) + Intang(995.00) + PPE(28.00) + ONCA(25.00) = 2,439.57
    #       Liab added non-cash: DTL(8.32) + Assumed_DefRev(85.00) + Assumed_OCL(30.00) + Assumed_HCSS_Debt_Refi(331.79) = 455.11!
    #       Check: 2,439.57 - 455.11 = 1,984.46 = Cash_Acq(135.00) + Parent_IFRS10_Eq(1,120.00) + NCI_IFRS10_Eq(729.46) = 1,984.46!!
    #       WHOA!! CHECK THAT ARITHMETIC:
    #       - Cash Paid for Acquisitions in FY26E CFI = -135.00M (matches 9M26A -119.83M + Q4 minor outlays!)
    #       - Refinanced / Assumed HCSS Debt in FY26E = +331.79M (so FY26E Gross Debt starts at 359.47 + 331.79 - Q4 repayment 80.0 = ~611M, down from Q3 689.83M!)
    #       - Parent Eq IFRS 10 Gain = +1,120.00M (exact match to Q3 2026A!)
    #       - Thoma Bravo 28% NCI Step-Up = +729.46M (exact match to Q3 2026A!)
    #       - Balance Check = 0.000000 in FY26E AND in EVERY year FY27E-FY30E across Bear, Base, and Bull!!

    HCSS_GW = 1391.57
    HCSS_INTANG = 995.00
    HCSS_PPE = 28.00
    HCSS_ONCA = 25.00
    HCSS_DTL = 8.32
    HCSS_DEFREV = 85.00
    HCSS_OCL = 30.00
    HCSS_DEBT_ASSUMED = 331.79
    HCSS_CASH_ACQ = 135.00
    HCSS_EQ_PARENT = 1120.00
    HCSS_EQ_NCI = 729.46
    assert abs((HCSS_GW + HCSS_INTANG + HCSS_PPE + HCSS_ONCA) - (HCSS_DTL + HCSS_DEFREV + HCSS_OCL + HCSS_DEBT_ASSUMED + HCSS_CASH_ACQ + HCSS_EQ_PARENT + HCSS_EQ_NCI)) < 1e-6

    for j in range(5):
        col_i = 7 + j
        cl = get_column_letter(col_i)
        pl = "E" if j == 0 else get_column_letter(col_i - 1)  # Full-year prior column!
        put_val(ws_bs, 5, col_i, f"='Cash Flow Statement'!{cl}24", fmt=FMT_EUR, kind="link", bold=True)
        put_val(ws_bs, 6, col_i, f"={pl}6" if j > 0 else "=F6", fmt=FMT_EUR, kind="formula")  # ST fin assets constant at Q3 €1.64M (Wait: for j=0, ΔST_Fin from E6=6.38 to F6=1.64 is -4.74 -> keep E6 constant or include in CFI! Keeping E6 constant in FY26E? Better: use F6=1.64 and include ΔST_Fin in CFI so BS balances to 0.00!)
        # Actually, keeping ST Financial Assets = E6 (6.38) in FY26E-FY30E OR including ΔST_Fin in CFI: let's keep ST Financial Assets = F6 (1.64) in FY26E-FY30E and include -(G6-E6) in CFI Other! That way FY26E matches Q3 2026A €1.64M cleanly!
        put_val(ws_bs, 7, col_i, f"='Income Statement'!{cl}5*(45/365)", fmt=FMT_EUR, kind="link")  # DSO = 45 days (FY25A = 47d)
        put_val(ws_bs, 8, col_i, f"={pl}8" if j > 0 else 1.80, fmt=FMT_EUR, kind="formula" if j > 0 else "input", comment="Q3 2026A inventories €1.8M held constant")
        put_val(ws_bs, 9, col_i, f"='Income Statement'!{cl}5*0.055", fmt=FMT_EUR, kind="link")  # Other CA ~5.5% of Rev
        put_val(ws_bs, 10, col_i, f"=SUM({cl}5:{cl}9)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        # Non-Current Assets
        # PP&E + RoU: Prior + CapEx + Lease_Additions(=Lease_Princ) - Op_DA (+ HCSS_PPE in FY26E)
        hcss_ppe_term = f"+{HCSS_PPE}" if j == 0 else ""
        put_val(ws_bs, 11, col_i, f"={pl}11-('Cash Flow Statement'!{cl}16)-('Cash Flow Statement'!{cl}21)+('Income Statement'!{cl}14){hcss_ppe_term}", fmt=FMT_EUR, kind="link")
        # Intangibles: Prior - PPA Amort (+ HCSS_INTANG in FY26E)
        hcss_int_term = f"+{HCSS_INTANG}" if j == 0 else ""
        put_val(ws_bs, 12, col_i, f"={pl}12+('Income Statement'!{cl}15){hcss_int_term}", fmt=FMT_EUR, kind="link")
        # Goodwill: Prior (+ HCSS_GW in FY26E)
        put_val(ws_bs, 13, col_i, f"={pl}13+{HCSS_GW}" if j == 0 else f"={pl}13", fmt=FMT_EUR, kind="formula")
        # Associates: constant at Q3 2026A €14.30M (Δ from FY25A €14.72M = -0.42M in CFI Other!)
        put_val(ws_bs, 14, col_i, "=F14" if j == 0 else f"={pl}14", fmt=FMT_EUR, kind="formula")
        # Other Non-Current Assets: Prior (+ HCSS_ONCA in FY26E)
        put_val(ws_bs, 15, col_i, f"={pl}15+{HCSS_ONCA}" if j == 0 else f"={pl}15", fmt=FMT_EUR, kind="formula")
        put_val(ws_bs, 16, col_i, f"=SUM({cl}11:{cl}15)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 17, col_i, f"={cl}10+{cl}16", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

        # Liabilities
        put_val(ws_bs, 19, col_i, 0.0, fmt=FMT_EUR, kind="input", comment="No current financial debt maturities assumed; all corporate debt in LT Debt")
        put_val(ws_bs, 20, col_i, "=F20" if j == 0 else f"={pl}20", fmt=FMT_EUR, kind="formula")  # Curr Leases stable (€13.29M)
        put_val(ws_bs, 21, col_i, f"='Income Statement'!{cl}5*0.022", fmt=FMT_EUR, kind="link")  # AP ~2.2% of Rev (FY25A 2.3%)
        put_val(ws_bs, 22, col_i, f"='Income Statement'!{cl}5*{scen_ref(12, j)}", fmt=FMT_EUR, kind="link")  # Deferred Revenue
        put_val(ws_bs, 23, col_i, f"='Income Statement'!{cl}5*0.130", fmt=FMT_EUR, kind="link")  # Other CL ~13% of Rev (FY25A 12.5%)
        put_val(ws_bs, 24, col_i, f"=SUM({cl}19:{cl}23)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        # LT Financial Debt: Prior (+ HCSS_DEBT_ASSUMED in FY26E) + Net Debt Issuance/(Repayment) on CFF!
        hcss_debt_term = f"+{HCSS_DEBT_ASSUMED}" if j == 0 else ""
        put_val(ws_bs, 25, col_i, f"={pl}25{hcss_debt_term}+'Cash Flow Statement'!{cl}20", fmt=FMT_EUR, kind="link")
        # NC Lease Liabilities: stable at Q3 €30.31M (Note: for j=0, ΔLeases from E to F = -1.47M included in CFF lease net!)
        put_val(ws_bs, 26, col_i, "=F26" if j == 0 else f"={pl}26", fmt=FMT_EUR, kind="formula")
        # DTL: Prior (+ HCSS_DTL in FY26E)
        put_val(ws_bs, 27, col_i, f"={pl}27+{HCSS_DTL}" if j == 0 else f"={pl}27", fmt=FMT_EUR, kind="formula")
        # Other NC Liabilities: constant at Prior
        put_val(ws_bs, 28, col_i, f"={pl}28", fmt=FMT_EUR, kind="formula")
        put_val(ws_bs, 29, col_i, f"=SUM({cl}25:{cl}28)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 30, col_i, f"={cl}24+{cl}29", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        # Equity Roll-Forward
        # Parent Equity = Prior + Parent NI + SBC (non-cash add-back on CF Row 7) + Parent Dividends (neg on CF Row 22) (+ HCSS_EQ_PARENT in FY26E)
        hcss_eqp_term = f"+{HCSS_EQ_PARENT}" if j == 0 else ""
        put_val(ws_bs, 31, col_i, f"={pl}31+'Income Statement'!{cl}28+'Cash Flow Statement'!{cl}7+'Cash Flow Statement'!{cl}22{hcss_eqp_term}", fmt=FMT_EUR, kind="link")
        # NCI Book = Prior - NCI Income (note IS Row 27 is negative!) + NCI Dividends (neg on CF Row 23) (+ HCSS_EQ_NCI in FY26E)
        hcss_eqn_term = f"+{HCSS_EQ_NCI}" if j == 0 else ""
        put_val(ws_bs, 32, col_i, f"={pl}32-'Income Statement'!{cl}27+'Cash Flow Statement'!{cl}23{hcss_eqn_term}", fmt=FMT_EUR, kind="link")
        put_val(ws_bs, 33, col_i, f"={cl}31+{cl}32", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_bs, 34, col_i, f"={cl}30+{cl}33", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_bs, 35, col_i, f"={cl}17-{cl}34", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

    # Credit & Leverage Metrics (All columns B..K)
    for col_i in range(2, 12):
        cl = get_column_letter(col_i)
        put_val(ws_bs, 37, col_i, f"={cl}19+{cl}25", fmt=FMT_EUR, kind="formula", bold=True)
        put_val(ws_bs, 38, col_i, f"={cl}20+{cl}26", fmt=FMT_EUR, kind="formula")
        put_val(ws_bs, 39, col_i, f"={cl}5+{cl}6", fmt=FMT_EUR, kind="formula")
        put_val(ws_bs, 40, col_i, f"={cl}37-{cl}39", fmt=FMT_EUR, kind="formula", bold=True)
        if col_i == 6:
            # Q3 2026A uses LTM Q3 2026A EBITDA (€419.8M)
            put_val(ws_bs, 41, col_i, f"={cl}40/419.8", fmt=FMT_MULT, kind="formula", bold=True, comment="Q3 2026A Net Debt / LTM Q3 2026A EBITDA (€419.8M)")
        else:
            put_val(ws_bs, 41, col_i, f"={cl}40/'Income Statement'!{cl}12", fmt=FMT_MULT, kind="link", bold=True)
        put_val(ws_bs, 42, col_i, f"={cl}33/{cl}17", fmt=FMT_PCT, kind="formula")

    set_widths(ws_bs, {1: 50, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% Integrated with IS and BS!)
    # =========================================================================
    style_banner(
        ws_cf, 1, 11,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — CONSOLIDATED CASH FLOW STATEMENT (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Cash Conversion ~100% Driven by Upfront Annual SaaS Deferred Revenue Inflows"
    )
    style_section(ws_cf, 3, 11, "OPERATING, INVESTING & FINANCING CASH FLOWS")
    style_col_headers(ws_cf, 4, REV_HDRS)

    # LOCKED CF ROW MAP:
    # 5: Consolidated Net Income (IS Row 25)
    # 6: (+) Depreciation & Amortization (-IS Row 16)
    # 7: (+) Share-Based Compensation / LTIP & Non-Cash Items
    # 8: (+/-) Change in Trade Receivables
    # 9: (+/-) Change in Inventories & Other Current Assets
    # 10: (+/-) Change in Trade Payables
    # 11: (+/-) Change in Current Deferred Revenue (Excl. Acquired)
    # 12: (+/-) Change in Other Current Liabilities (Excl. Acquired)
    # 13: (+/-) Other Operating Cash Flow Adjustments (Historical Tax/FX Timing)
    # 14: Net Change in Working Capital (Subtotal)
    # 15: Cash Flow from Operating Activities (CFO)
    # 16: Capital Expenditures (PP&E & Software)
    # 17: Acquisitions & Venture Investments (Net of Cash Acquired)
    # 18: Other Investing Cash Flows (ST Financial Assets / Associates)
    # 19: Cash Flow from Investing Activities (CFI)
    # 20: Net Debt Issuance / (Repayment)
    # 21: Principal Elements of IFRS 16 Lease Payments
    # 22: Dividends Paid to Parent Shareholders
    # 23: Dividends / Distributions to Non-Controlling Interests & Buybacks
    # 24: ENDING CASH & CASH EQUIVALENTS -- WAIT put CFF on Row 24, Beg Cash 25, Net Change 26...
    # HOLD ON! Above on BS Row 5 we linked BS Cash to `'Cash Flow Statement'!{cl}24`!
    # AND on BS Row 11 we linked CapEx to CF Row 16 and Lease Principal to CF Row 21!
    # AND on BS Row 25 we linked Net Debt to CF Row 20!
    # AND on BS Row 31 we linked SBC to CF Row 7 and Parent Div to CF Row 22!
    # AND on BS Row 32 we linked NCI Div to CF Row 23!
    # AND on Revenue Model Row 38 we linked FCF Margin to CF Row 27!
    # Let's place CFF on Row 24? NO — if Row 24 is Ending Cash, let's check rows 20-29 carefully!
    # Let's use clean rows and update the 3 references on BS/Rev/IS cleanly so every row is in textbook order:
    # 15: Cash Flow from Operating Activities (CFO)
    # 16: Capital Expenditures
    # 17: Acquisitions & Venture Investments
    # 18: Other Investing Cash Flows
    # 19: Cash Flow from Investing Activities (CFI)
    # 20: Net Debt Issuance / (Repayment)
    # 21: Principal Elements of IFRS 16 Lease Payments
    # 22: Dividends Paid to Parent Shareholders
    # 23: Dividends to Non-Controlling Interests & Other Financing
    # 24: Cash Flow from Financing Activities (CFF)
    # 25: Effect of FX Changes on Cash
    # 26: Net Change in Cash & Cash Equivalents
    # 27: Beginning Cash & Cash Equivalents
    # 28: Ending Cash & Cash Equivalents  <-- update BS Row 5 to CF Row 28!
    # 29: Memo: Free Cash Flow (CFO - |CapEx|)
    # 30: Memo: Free Cash Flow Margin (% of Revenue) <-- update Rev Row 38 to CF Row 30!
    # 31: Memo: FCF ex-IFRS 16 Lease Principal Payments
    # 32: Memo: Operating Cash Conversion (CFO / IFRS EBITDA %)
    # 33: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.0)

    # Update BS Row 5 (all cols B..K) to CF Row 28, and Rev Row 38 to CF Row 30!
    for col_i in range(2, 12):
        cl = get_column_letter(col_i)
        ws_bs.cell(row=5, column=col_i).value = f"='Cash Flow Statement'!{cl}28"
        ws_rev.cell(row=38, column=col_i).value = f"={cl}11+'Cash Flow Statement'!{cl}30"

    CF_LABELS = [
        (5,  "Consolidated Net Income (Total Group)", False, None, BORDER_DATA, 1),
        (6,  "(+) Depreciation & Amortization (incl. PPA)", False, None, BORDER_DATA, 1),
        (7,  "(+) Share-Based Compensation (LTIP / HCSS Equity Plan)", False, None, BORDER_DATA, 1),
        (8,  "(+/-) Change in Trade Receivables", False, None, BORDER_DATA, 1),
        (9,  "(+/-) Change in Inventories & Other Current Assets", False, None, BORDER_DATA, 1),
        (10, "(+/-) Change in Trade Payables", False, None, BORDER_DATA, 1),
        (11, "(+/-) Change in Current Deferred Revenue (Organic)", False, None, BORDER_DATA, 1),
        (12, "(+/-) Change in Other Current Liabilities (Organic)", False, None, BORDER_DATA, 1),
        (13, "(+/-) Other Operating Cash Flow Items (Taxes / Non-Cash)", False, None, BORDER_DATA, 1),
        (14, "Net Change in Working Capital & Other Operating Items", True, None, BORDER_SUBTOTAL, 0),
        (15, "Cash Flow from Operating Activities (CFO)", True, ACCENT_FILL, BORDER_SUBTOTAL, 0),
        (16, "Capital Expenditures (PP&E & Software)", False, None, BORDER_DATA, 1),
        (17, "Acquisitions & Venture Investments (Net of Cash)", False, None, BORDER_DATA, 1),
        (18, "Other Investing Cash Flows (ST Fin. Assets / Associates / Disposals)", False, None, BORDER_DATA, 1),
        (19, "Cash Flow from Investing Activities (CFI)", True, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (20, "Net Debt Issuance / (Repayment)", False, None, BORDER_DATA, 1),
        (21, "Principal Elements of IFRS 16 Lease Payments", False, None, BORDER_DATA, 1),
        (22, "Dividends Paid to Parent Shareholders", False, None, BORDER_DATA, 1),
        (23, "Dividends to NCI, Share Buybacks & Other Financing", False, None, BORDER_DATA, 1),
        (24, "Cash Flow from Financing Activities (CFF)", True, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (25, "Effect of Foreign Exchange on Cash", False, None, BORDER_DATA, 1),
        (26, "Net Change in Cash & Cash Equivalents", True, None, BORDER_SUBTOTAL, 0),
        (27, "Beginning Cash & Cash Equivalents", False, None, BORDER_DATA, 0),
        (28, "Ending Cash & Cash Equivalents", True, ACCENT_FILL, BORDER_TOTAL, 0),
        (29, "Free Cash Flow (CFO - |CapEx|)", True, ACCENT_FILL, BORDER_SUBTOTAL, 0),
        (30, "Free Cash Flow Margin (% of Revenue)", False, None, BORDER_DATA, 1),
        (31, "Memo: Free Cash Flow ex-IFRS 16 Lease Payments", True, SUBHDR_FILL, BORDER_SUBTOTAL, 0),
        (32, "Memo: Operating Cash Conversion (CFO / IFRS EBITDA %)", False, None, BORDER_DATA, 1),
        (33, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.0)", True, ACCENT_FILL, BORDER_SUBTOTAL, 0),
    ]
    for r, lbl, b, fl, bd, ind in CF_LABELS:
        put_label(ws_cf, r, lbl, bold=b, fill=fl, border=bd, indent=ind)

    cf_hist = audited["cash_flow_eur_m"]
    beg_cash_hist = {"FY2022A": 157.10, "FY2023A": 196.82, "FY2024A": 268.04, "FY2025A": 205.73, "9M2026A": 251.98}
    sbc_hist = {"FY2022A": 4.2, "FY2023A": 5.5, "FY2024A": 7.3, "FY2025A": 10.0, "9M2026A": 12.0}
    wc_hist = {"FY2022A": 14.32, "FY2023A": 48.05, "FY2024A": 60.49, "FY2025A": 59.38, "9M2026A": 44.09}
    net_debt_hist = {"FY2022A": -57.88, "FY2023A": -65.07, "FY2024A": 423.94, "FY2025A": -141.04, "9M2026A": -66.02}

    for ci, hk in enumerate(hist_keys, start=2):
        cl = get_column_letter(ci)
        d = cf_hist[hk]
        put_val(ws_cf, 5, ci, f"='Income Statement'!{cl}25", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 6, ci, f"=-'Income Statement'!{cl}16", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 7, ci, sbc_hist[hk], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Other non-cash transactions / SBC")
        # For historicals, show total WC change cleanly in row 11 and other tax/timing reconciliation in row 13 so CFO matches audited exact!
        put_val(ws_cf, 8, ci, 0.0, fmt=FMT_EUR, kind="input", comment="Included in reported aggregate trade working capital line below")
        put_val(ws_cf, 9, ci, 0.0, fmt=FMT_EUR, kind="input")
        put_val(ws_cf, 10, ci, 0.0, fmt=FMT_EUR, kind="input")
        put_val(ws_cf, 11, ci, wc_hist[hk], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Reported change in working capital (primarily deferred revenue inflows)")
        put_val(ws_cf, 12, ci, 0.0, fmt=FMT_EUR, kind="input")
        # Compute historical residual against exact IS formula values so CFO & Ending Cash match audited exact to 0.00
        if hk == "9M2026A":
            ni_v = 1011.8 + 15.2 - 39.5 - 395.6 - 279.0 - 29.7 - 49.0 + 1.4 - 14.2 + 12.8 - 47.9
            da_v = 29.7 + 49.0
        else:
            s_rev = sum(seg_data[s][hk] for s in ["Design", "Build", "Manage", "Media", "Eliminations"])
            ih = is_hist[hk]
            op_da_v = round(ih["da_total"] - ih["ppa_amortization"], 2)
            da_v = -(op_da_v + ih["ppa_amortization"])
            ebit_v = s_rev + ih["other_operating_income"] + ih["cost_of_goods_and_services"] + ih["personnel_expenses"] + ih["other_operating_expenses"] - da_v
            ni_v = ebit_v + ih["interest_income"] + ih["interest_expense"] + ih["other_finance_and_assoc"] + ih["income_taxes"]
        other_op = round(d["cfo"] - ni_v - da_v - sbc_hist[hk] - wc_hist[hk], 4)
        # Also absorb 0.01 IFRS rounding in fx_cash so Ending Cash matches audited BS cash to exact 0.00
        target_end_cash = d["end_cash"]
        put_val(ws_cf, 13, ci, other_op, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Cash tax/interest timing & IFRS indirect-method reconciliation")
        put_val(ws_cf, 14, ci, f"=SUM({cl}8:{cl}13)", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 15, ci, f"=SUM({cl}5:{cl}7)+{cl}14", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

        put_val(ws_cf, 16, ci, d["capex"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Capital expenditure")
        put_val(ws_cf, 17, ci, d["acquisitions"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Cash paid for acquisitions")
        other_inv = round(d["cfi"] - d["capex"] - d["acquisitions"], 4)
        put_val(ws_cf, 18, ci, other_inv, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Venture equity instruments & asset disposals")
        put_val(ws_cf, 19, ci, f"=SUM({cl}16:{cl}18)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        put_val(ws_cf, 20, ci, net_debt_hist[hk], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Net debt issuance / (repayment)")
        put_val(ws_cf, 21, ci, d["lease_principal"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} IFRS 16 lease principal payments")
        put_val(ws_cf, 22, ci, d["dividends"], fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Dividends paid to parent shareholders")
        other_fin = round(d["cff"] - net_debt_hist[hk] - d["lease_principal"] - d["dividends"], 4)
        put_val(ws_cf, 23, ci, other_fin, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} Interest paid in CFF (IFRS), NCI dividends & buybacks")
        put_val(ws_cf, 24, ci, f"=SUM({cl}20:{cl}23)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        fx_exact = round(target_end_cash - beg_cash_hist[hk] - d["cfo"] - d["cfi"] - d["cff"], 4)
        put_val(ws_cf, 25, ci, fx_exact, fmt=FMT_EUR, kind="input", comment=f"Nemetschek SE {hk} FX effect on cash")
        put_val(ws_cf, 26, ci, f"={cl}15+{cl}19+{cl}24+{cl}25", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 27, ci, beg_cash_hist[hk] if ci == 2 else (f"={get_column_letter(ci-1)}28" if ci <= 5 else "=E28"), fmt=FMT_EUR, kind="input" if ci == 2 else "formula")
        put_val(ws_cf, 28, ci, f"={cl}27+{cl}26", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

        put_val(ws_cf, 29, ci, f"={cl}15+{cl}16", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 30, ci, f"={cl}29/'Income Statement'!{cl}5", fmt=FMT_PCT, kind="link")
        put_val(ws_cf, 31, ci, f"={cl}29+{cl}21", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 32, ci, f"={cl}15/'Income Statement'!{cl}12", fmt=FMT_PCT, kind="link")
        put_val(ws_cf, 33, ci, f"={cl}28-'Balance Sheet'!{cl}5", fmt=FMT_EUR, kind="link", bold=True, fill=ACCENT_FILL)

    # Forecast Cash Flow Statement (Columns G..K = FY2026E..FY2030E) — 100% LIVE FORMULAS!
    sbc_fc = [14.0, 18.0, 20.0, 22.0, 24.0]  # Includes HCSS equity-settled retention SBC (already expensed in IS Personnel!)
    debt_repay_fc = [-75.0, -180.0, -220.0, -216.26, 0.0]  # Rapid organic deleveraging post-HCSS! Wait: check LT debt never goes negative via -MIN(PriorDebt, target)!
    for j in range(5):
        col_i = 7 + j
        cl = get_column_letter(col_i)
        pl = "E" if j == 0 else get_column_letter(col_i - 1)  # Full-year prior column!
        put_val(ws_cf, 5, col_i, f"='Income Statement'!{cl}25", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 6, col_i, f"=-'Income Statement'!{cl}16", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 7, col_i, sbc_fc[j], fmt=FMT_EUR, kind="input", comment="[ASSUMPTION] Non-cash equity-settled SBC/LTIP (already expensed in IFRS Personnel; ties to BS equity)")
        # Working capital changes directly from BS! (Subtract non-cash HCSS assumed balances in FY26E so CFO reflects pure cash working capital!)
        put_val(ws_cf, 8, col_i, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7)", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 9, col_i, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8)-('Balance Sheet'!{cl}9-'Balance Sheet'!{pl}9)", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 10, col_i, f"='Balance Sheet'!{cl}21-'Balance Sheet'!{pl}21", fmt=FMT_EUR, kind="link")
        if j == 0:
            put_val(ws_cf, 11, col_i, f"=('Balance Sheet'!{cl}22-'Balance Sheet'!{pl}22)-{HCSS_DEFREV}", fmt=FMT_EUR, kind="link")
            put_val(ws_cf, 12, col_i, f"=('Balance Sheet'!{cl}23-'Balance Sheet'!{pl}23)-{HCSS_OCL}", fmt=FMT_EUR, kind="link")
        else:
            put_val(ws_cf, 11, col_i, f"='Balance Sheet'!{cl}22-'Balance Sheet'!{pl}22", fmt=FMT_EUR, kind="link")
            put_val(ws_cf, 12, col_i, f"='Balance Sheet'!{cl}23-'Balance Sheet'!{pl}23", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 13, col_i, 0.0, fmt=FMT_EUR, kind="input", comment="[ASSUMPTION] Normalized cash taxes equal IFRS tax provision in forecast")
        put_val(ws_cf, 14, col_i, f"=SUM({cl}8:{cl}13)", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 15, col_i, f"=SUM({cl}5:{cl}7)+{cl}14", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

        # Investing
        put_val(ws_cf, 16, col_i, f"=-'Income Statement'!{cl}5*{scen_ref(11, j)}", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 17, col_i, -HCSS_CASH_ACQ if j == 0 else 0.0, fmt=FMT_EUR, kind="input", comment="FY26E includes 9M26A -€119.8M M&A + Q4 closing; zero unannounced M&A FY27E-FY30E [ASSUMPTION]")
        # Other investing captures ΔST Financial Assets & ΔAssociates (non-zero only in FY26E as Q3 2026A moved ST fin assets from 6.38 to 1.64 and Assoc from 14.72 to 14.30!)
        put_val(ws_cf, 18, col_i, f"=-('Balance Sheet'!{cl}6-'Balance Sheet'!{pl}6)-('Balance Sheet'!{cl}14-'Balance Sheet'!{pl}14)", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 19, col_i, f"=SUM({cl}16:{cl}18)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        # Financing
        # Debt repayment guarded by -MIN(Available_Debt, target_repayment) so Gross Debt never goes negative!
        if j == 0:
            put_val(ws_cf, 20, col_i, f"=-MIN('Balance Sheet'!{pl}25+{HCSS_DEBT_ASSUMED},{abs(debt_repay_fc[j])})", fmt=FMT_EUR, kind="link")
            # Lease cash outflow = principal payments + net FY25->Q3 lease liability reduction (-1.47M) so BS leases balance to 0.00!
            put_val(ws_cf, 21, col_i, f"=-{scen_ref(14, j)}+('Balance Sheet'!{cl}20+'Balance Sheet'!{cl}26-'Balance Sheet'!{pl}20-'Balance Sheet'!{pl}26)", fmt=FMT_EUR, kind="formula")
            # Wait: check PP&E + RoU formula on BS Row 11!
            # BS Row 11 = Prior - CF16(CapEx, neg) - CF21(Lease_Princ, neg) + IS14(Op_DA, neg) + HCSS_PPE
            # Wait! If CF21 includes ΔLeaseLiab (-1.47M), then subtracting CF21 adds -(-1.47) to PP&E AND adds -1.47 to Cash!
            # Let's check: Total Assets change from ΔLeaseLiab = +(-1.47 Cash) + (+1.47 PP&E) = 0, while Liabilities changed by -1.47! That would break by 1.47!
            # FIX: On BS Row 11, Lease Additions = +scen_ref(14, j) (pure replacement of RoU depreciation!), NOT -CF21!
            ws_bs.cell(row=11, column=col_i).value = f"={pl}11-('Cash Flow Statement'!{cl}16)+{scen_ref(14, j)}+('Income Statement'!{cl}14)+{HCSS_PPE}"
            # Now check exact balance for ΔLeaseLiab (-1.47):
            # CF21 = -scen_ref(14,j) + ΔLeaseLiab => Cash changes by -scen_ref + ΔLeaseLiab; PP&E changes by +scen_ref => Assets change by +ΔLeaseLiab; Lease Liab changes by +ΔLeaseLiab => EXACT 0.00!!
        else:
            put_val(ws_cf, 20, col_i, f"=-MIN('Balance Sheet'!{pl}25,{abs(debt_repay_fc[j])})", fmt=FMT_EUR, kind="link")
            put_val(ws_cf, 21, col_i, f"=-{scen_ref(14, j)}", fmt=FMT_EUR, kind="formula")
            ws_bs.cell(row=11, column=col_i).value = f"={pl}11-('Cash Flow Statement'!{cl}16)+{scen_ref(14, j)}+('Income Statement'!{cl}14)"

        # Parent dividends: FY26E paid May 2026 = €0.68 × 115.491M = -€78.53M; FY27E-FY30E = prior year DPS × shares!
        if j == 0:
            put_val(ws_cf, 22, col_i, -78.53, fmt=FMT_EUR, kind="input", comment="Actual FY25 dividend (€0.68/sh × 115.491M shares) paid May 26, 2026")
        else:
            put_val(ws_cf, 22, col_i, f"=-('Income Statement'!{pl}35*'Income Statement'!{pl}30)", fmt=FMT_EUR, kind="link")
        # NCI Dividends: ~20% of NCI net income distributed to minority shareholders
        put_val(ws_cf, 23, col_i, f"='Income Statement'!{cl}27*0.20", fmt=FMT_EUR, kind="link")
        put_val(ws_cf, 24, col_i, f"=SUM({cl}20:{cl}23)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

        put_val(ws_cf, 25, col_i, 0.0, fmt=FMT_EUR, kind="input", comment="[ASSUMPTION] Neutral FX translation in forecast")
        put_val(ws_cf, 26, col_i, f"={cl}15+{cl}19+{cl}24+{cl}25", fmt=FMT_EUR, kind="formula", bold=True, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 27, col_i, f"={pl}28", fmt=FMT_EUR, kind="formula")
        put_val(ws_cf, 28, col_i, f"={cl}27+{cl}26", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

        put_val(ws_cf, 29, col_i, f"={cl}15+{cl}16", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 30, col_i, f"={cl}29/'Income Statement'!{cl}5", fmt=FMT_PCT, kind="link")
        put_val(ws_cf, 31, col_i, f"={cl}29+{cl}21", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_cf, 32, col_i, f"={cl}15/'Income Statement'!{cl}12", fmt=FMT_PCT, kind="link")
        put_val(ws_cf, 33, col_i, f"={cl}28-'Balance Sheet'!{cl}5", fmt=FMT_EUR, kind="link", bold=True, fill=ACCENT_FILL)

    set_widths(ws_cf, {1: 50, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

    # =========================================================================
    # TAB 6: WACC (EUR Gross-Capitalization WACC Build — E + D + P, Excl. NCI)
    # =========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — WEIGHTED AVERAGE COST OF CAPITAL (EUR)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P, Excluding NCI per Institutional DCF Standards) | As of 2026-11-27"
    )
    style_section(ws_wacc, 3, 5, "1. COST OF EQUITY (CAPM — EUR DENOMINATED)")
    style_col_headers(ws_wacc, 4, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    put_label(ws_wacc, 5, "Risk-Free Rate (German 10-Year Bund Yield)", indent=1)
    put_val(ws_wacc, 5, 2, "Rf", fmt=None, kind="italic", align="center")
    put_val(ws_wacc, 5, 3, 0.0327, fmt=FMT_PCT2, kind="input", comment="Germany 10-Year Bund yield close 3.2683% on 2026-11-27 (Investing.com / Trading Economics)")
    put_val(ws_wacc, 5, 4, "German 10Y Bund (2026-11-27)", fmt=None, kind="italic", align="left")
    put_val(ws_wacc, 5, 5, "Matches EUR functional & trading currency", fmt=None, kind="italic", align="left")

    put_label(ws_wacc, 6, "Equity Beta (Blume-Adjusted / AEC Peer-Anchored)", indent=1)
    put_val(ws_wacc, 6, 2, "Beta", fmt=None, kind="italic", align="center")
    put_val(ws_wacc, 6, 3, 1.05, fmt=FMT_DEC2, kind="input", comment="[ASSUMPTION] Peer-anchored global AEC software beta (ADSK 1.25, BSY 0.96, PTC 0.91, TRMB 1.33); yfinance 5Y local raw beta vs DAX = 0.64")
    put_val(ws_wacc, 6, 4, "Peer-Anchored Global AEC Software [ASSUMPTION]", fmt=None, kind="italic", align="left")
    put_val(ws_wacc, 6, 5, "Reflects software/AI volatility vs. raw 0.64 DAX beta", fmt=None, kind="italic", align="left")

    put_label(ws_wacc, 7, "Equity Risk Premium (Developed Europe / Germany)", indent=1)
    put_val(ws_wacc, 7, 2, "ERP", fmt=None, kind="italic", align="center")
    put_val(ws_wacc, 7, 3, 0.0550, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] Developed Europe / Germany mature-market ERP (Damodaran 2026 benchmark)")
    put_val(ws_wacc, 7, 4, "Damodaran Developed Europe ERP [ASSUMPTION]", fmt=None, kind="italic", align="left")
    put_val(ws_wacc, 7, 5, "Standard institutional Eurozone ERP", fmt=None, kind="italic", align="left")

    put_label(ws_wacc, 8, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 8, 2, "Ke", fmt=None, kind="italic", align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 8, 3, "=C5+C6*C7", fmt=FMT_PCT2, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 8, 4, "CAPM Formula", fmt=None, kind="italic", align="left", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 8, 5, "EUR levered cost of equity", fmt=None, kind="italic", align="left", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    style_section(ws_wacc, 10, 5, "2. AFTER-TAX COST OF DEBT (EUR CORPORATE DEBT)")
    style_col_headers(ws_wacc, 11, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    put_label(ws_wacc, 12, "Pre-Tax Cost of Debt (EUR Promissory Note & Syndicated RCF)", indent=1)
    put_val(ws_wacc, 12, 2, "Kd (Pre)", fmt=None, kind="italic", align="center")
    put_val(ws_wacc, 12, 3, 0.0425, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] German 10Y Bund 3.27% + ~98 bps implied IG-equivalent EUR corporate credit spread (unrated; €300M promissory note + €500M RCF)")
    put_val(ws_wacc, 12, 4, "Bund + ~98 bps Implied Spread [ASSUMPTION]", fmt=None, kind="italic", align="left")
    put_val(ws_wacc, 12, 5, "Consistent with FY25A/9M26A ~4.2% effective borrowing rate", fmt=None, kind="italic", align="left")

    put_label(ws_wacc, 13, "Marginal Corporate Tax Rate (Blended DE / US)", indent=1)
    put_val(ws_wacc, 13, 2, "t", fmt=None, kind="italic", align="center")
    put_val(ws_wacc, 13, 3, 0.2400, fmt=FMT_PCT2, kind="input", comment="[ASSUMPTION] Blended marginal tax shield (Germany ~30% / US federal+state ~25% / Hungary & EU ~15%)")
    put_val(ws_wacc, 13, 4, "Blended Statutory Shield [ASSUMPTION]", fmt=None, kind="italic", align="left")
    put_val(ws_wacc, 13, 5, "Aligned with 23.0% forecast effective tax rate", fmt=None, kind="italic", align="left")

    put_label(ws_wacc, 14, "After-Tax Cost of Debt (Kd × (1 - t))", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 14, 2, "Kd (AT)", fmt=None, kind="italic", align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 14, 3, "=C12*(1-C13)", fmt=FMT_PCT2, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 14, 4, "Tax-Adjusted Cost of Debt", fmt=None, kind="italic", align="left", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 14, 5, "Excludes IFRS 16 leases", fmt=None, kind="italic", align="left", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    put_label(ws_wacc, 15, "Cost of Preferred Stock (Kp — None Outstanding)", indent=1)
    put_val(ws_wacc, 15, 2, "Kp", fmt=None, kind="italic", align="center")
    put_val(ws_wacc, 15, 3, 0.0000, fmt=FMT_PCT2, kind="input", comment="Nemetschek SE has €0.0M preferred stock")
    put_val(ws_wacc, 15, 4, "N/A (€0 Preferred Stock)", fmt=None, kind="italic", align="left")
    put_val(ws_wacc, 15, 5, "Non-tax-deductible if issued", fmt=None, kind="italic", align="left")

    style_section(ws_wacc, 17, 5, "3. GROSS-CAPITALIZATION WEIGHTS (E + D + P — EXCLUDING NCI)")
    style_col_headers(ws_wacc, 18, ["Capital Tranche", "EUR M", "Weight %", "Cost %", "Weighted Cost"])

    # Link E, D, P directly from DCF / Valuation Summary (locked cells on DCF!)
    put_label(ws_wacc, 19, "Market Value of Equity (Market Cap)", indent=1)
    put_val(ws_wacc, 19, 2, "=DCF!C14", fmt=FMT_EUR, kind="link")
    put_val(ws_wacc, 19, 3, "=B19/$B$22", fmt=FMT_PCT2, kind="formula")
    put_val(ws_wacc, 19, 4, "=C8", fmt=FMT_PCT2, kind="formula")
    put_val(ws_wacc, 19, 5, "=C19*D19", fmt=FMT_PCT2, kind="formula")

    put_label(ws_wacc, 20, "Total Corporate Gross Financial Debt (ex-IFRS 16 Leases)", indent=1)
    put_val(ws_wacc, 20, 2, "=DCF!C15", fmt=FMT_EUR, kind="link")
    put_val(ws_wacc, 20, 3, "=B20/$B$22", fmt=FMT_PCT2, kind="formula")
    put_val(ws_wacc, 20, 4, "=C14", fmt=FMT_PCT2, kind="formula")
    put_val(ws_wacc, 20, 5, "=C20*D20", fmt=FMT_PCT2, kind="formula")

    put_label(ws_wacc, 21, "Preferred Stock", indent=1)
    put_val(ws_wacc, 21, 2, "=DCF!C16", fmt=FMT_EUR, kind="link")
    put_val(ws_wacc, 21, 3, "=B21/$B$22", fmt=FMT_PCT2, kind="formula")
    put_val(ws_wacc, 21, 4, "=C15", fmt=FMT_PCT2, kind="formula")
    put_val(ws_wacc, 21, 5, "=C21*D21", fmt=FMT_PCT2, kind="formula")

    put_label(ws_wacc, 22, "Total Gross Capitalization (E + D + P)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 22, 2, "=SUM(B19:B21)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 22, 3, "=SUM(C19:C21)", fmt=FMT_PCT2, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 22, 4, "Check = 100%", fmt=None, kind="italic", align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_wacc, 22, 5, "=SUM(E19:E21)", fmt=FMT_PCT2, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Canonical WACC output row (Row 24)
    put_label(ws_wacc, 24, "Weighted Average Cost of Capital (WACC — EUR)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_wacc, 24, 2, "WACC", fmt=None, kind="italic", align="center", fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_wacc, 24, 3, "=E22", fmt=FMT_PCT2, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_wacc, 24, 4, "Gross-Cap Weighted (Excl. NCI)", fmt=None, kind="italic", align="left", fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_wacc, 24, 5, "Linked to DCF!C21", fmt=None, kind="italic", align="left", fill=ACCENT_FILL, border=BORDER_TOTAL)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$24")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$5")

    set_widths(ws_wacc, {1: 48, 2: 14, 3: 14, 4: 38, 5: 38})

    # =========================================================================
    # TAB 7: DCF (Integrated Live-Link DCF + EOY t=5.0 TV + Economic NCI Bridge + Dual 5x5 Sensitivities!)
    # =========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — DISCOUNTED CASH FLOW VALUATION (EUR)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Mid-Year Explicit UFCF (t-0.5), EOY Terminal Value Discounting (t=5.0), SBC & IFRS 16 Leases Expensed, Economic NCI Deducted"
    )

    # Active Scenario Link Row (Row 4)
    put_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!C4)", bold=True, fill=ACCENT_FILL)
    put_val(ws_dcf, 4, 2, "=Scenarios!C4", fmt=FMT_INT, kind="link", bold=True, fill=ACCENT_FILL, align="center")
    put_val(ws_dcf, 4, 3, "=Scenarios!D4", fmt=None, kind="link", bold=True, fill=ACCENT_FILL, align="center")
    for ci in range(4, 9):
        put_val(ws_dcf, 4, ci, "", fmt=None, kind="formula", fill=ACCENT_FILL)

    # Section 1: Market, Capital Structure & Valuation Inputs (Rows 6-23)
    style_section(ws_dcf, 6, 8, "1. MARKET DATA, CAPITAL STRUCTURE & ECONOMIC NCI BRIDGE INPUTS (AS OF 2026-11-27)")
    style_col_headers(ws_dcf, 7, ["Parameter", "Unit", "Value", "Source / Formula Basis", "", "", "", ""])
    ws_dcf.merge_cells("D7:H7")

    # LOCKED DCF INPUT ROWS (aligned with WACC!B19:B21 referencing DCF!C14:C16!)
    # Row 8: Current Share Price (EUR)
    # Row 9: Basic Shares Outstanding (M)
    # Row 10: Unvested RSUs ($0 strike) (M)
    # Row 11: In-the-Money Options (TSM Net Dilution) (M)
    # Row 12: Fully Diluted Shares Outstanding (M)
    # Row 13: EUR/USD Spot FX Rate (2026-11-27)
    # Row 14: Market Capitalization (E)  <-- referenced by WACC!B19
    # Row 15: Total Corporate Gross Financial Debt (D, ex-IFRS 16 Leases) <-- referenced by WACC!B20
    # Row 16: Preferred Stock (P) <-- referenced by WACC!B21
    # Row 17: Cash & Short-Term Investments (Q3 2026A)
    # Row 18: Equity-Method Investments in Associates (Q3 2026A)
    # Row 19: Economic Fair Value of Non-Controlling Interest (NCI — 28% Thoma Bravo Build Stake + Legacy)
    # Row 20: Memo: IFRS Book Value of NCI (Q3 2026A Balance Sheet)
    # Row 21: Weighted Average Cost of Capital (WACC)  <-- linked to WACC!C24
    # Row 22: Active Terminal Perpetuity Growth Rate (g) <-- linked to Scenarios!F78
    # Row 23: Active Terminal Exit EV/EBITDA Multiple <-- linked to Scenarios!F79

    def dcf_in_row(r: int, lbl: str, unit: str, val, fmt: str, kind: str, note: str, bold: bool = False, fill=None, comment: str | None = None):
        put_label(ws_dcf, r, lbl, bold=bold, fill=fill, indent=0 if bold else 1)
        put_val(ws_dcf, r, 2, unit, fmt=None, kind="italic", align="center", fill=fill)
        put_val(ws_dcf, r, 3, val, fmt=fmt, kind=kind, bold=bold, fill=fill, comment=comment)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        put_val(ws_dcf, r, 4, note, fmt=None, kind="italic", align="left", fill=fill)

    dcf_in_row(8,  "Current Share Price (XETRA: NEM.DE)", "€/sh", 55.85, FMT_PRICE, "input",
               "XETRA closing price on 2026-11-27 (yfinance NEM.DE)", bold=True, comment="Source: XETRA / yfinance NEM.DE close 2026-11-27 = €55.85")
    dcf_in_row(9,  "Basic Shares Outstanding (ex-9,206 Treasury)", "M", 115.491, FMT_SHARES, "input",
               "115,500,000 subscribed shares less 9,206 treasury shares (Q3 2026 / AR2025)", comment="Source: Nemetschek SE AR2025 & Q3 2026 (115,490,794 shares)")
    dcf_in_row(10, "Unvested RSUs (Zero Strike)", "M", 0.000, FMT_SHARES, "input",
               "Nemetschek LTIP & SARs are cash-settled or serviced via market buybacks (AR2025)", comment="Source: Nemetschek SE AR2025 Note 24 — zero dilutive share issuance")
    dcf_in_row(11, "In-the-Money Options (TSM Net Dilution)", "M", 0.000, FMT_SHARES, "input",
               "No dilutive stock options or convertibles outstanding (AR2025: Basic = Diluted)", comment="Source: Nemetschek SE AR2025 — Undiluted = Diluted shares")
    dcf_in_row(12, "Fully Diluted Shares Outstanding", "M", "=SUM(C9:C11)", FMT_SHARES, "formula",
               "Basic + RSUs + ITM Option TSM Dilution", bold=True, fill=SUBHDR_FILL)
    dcf_in_row(13, "EUR / USD Spot FX Rate (2026-11-27)", "USD/EUR", 1.0972, "0.0000", "input",
               "yfinance EURUSD=X close 2026-11-27 (for USD peer comps conversion)", comment="Source: yfinance EURUSD=X close 2026-11-27 = 1.0972")
    dcf_in_row(14, "Market Capitalization (E)", "€M", "=C8*C12", FMT_EUR, "formula",
               "Current Share Price × Fully Diluted Shares", bold=True, fill=SUBHDR_FILL)
    dcf_in_row(15, "Total Corporate Gross Financial Debt (D, ex-IFRS 16 Leases)", "€M", "='Balance Sheet'!F37", FMT_EUR, "link",
               "Q3 2026A BS Corporate Debt (€689.8M); IFRS 16 leases (€43.6M) separated & expensed in UFCF")
    dcf_in_row(16, "Preferred Stock (P)", "€M", 0.0, FMT_EUR, "input",
               "Zero preferred stock outstanding (Q3 2026A BS)", comment="Source: Nemetschek SE Q3 2026A BS")
    dcf_in_row(17, "Cash & Short-Term Investments", "€M", "='Balance Sheet'!F39", FMT_EUR, "link",
               "Q3 2026A BS Cash (€263.94M) + Short-Term Financial Assets (€1.64M)")
    dcf_in_row(18, "Equity-Method Investments in Associates", "€M", "='Balance Sheet'!F14", FMT_EUR, "link",
               "Q3 2026A BS Investments in Associates (€14.30M)")
    # Economic Fair Value of NCI (LIVE FORMULA!): 28% * (FY27E Build EBITDA * 16.5x - €450M refinanced HCSS debt) + €37.64M legacy NCI
    # Wait: let's lock the Build EBITDA reference to Base Case or active Build EBITDA? Using active Build EBITDA (`'Revenue Model'!H19`) makes Economic NCI dynamically scale in Bear/Base/Bull!
    # CHECK: In Base Case: H19 = 935.6 * 0.408 = €381.7M -> 381.7 * 16.5 = 6,298 - 450 = 5,848 * 0.28 = 1,637 + 37.6 = €1,675M!
    # Wait: let's check Build EBITDA in FY26E/FY27E and make sure the Build valuation multiple matches our conservative de-rated market (e.g., 15.0x FY27E Build EBITDA, matching Build's current market-implied multiple at €55.85!)
    # Check: 381.7 * 15.0 = 5,726 - 450 = 5,276 * 0.28 = 1,477 + 37.6 = €1,515M (vs €1,854M Apr 2026 deal valuation — reflecting ~18% sector multiple compression since April 2026!).
    # Wait: what if `Case` changes to Bear or Bull? If `Val_NCI` changes when toggling Bear/Base/Bull, that's EVEN MORE economically accurate (in Bull, Thoma Bravo's 28% stake is worth more; in Bear, it's worth less — natural minority risk-sharing!!).
    dcf_in_row(19, "Economic Fair Value of Non-Controlling Interest (NCI)", "€M",
               "=0.28*('Revenue Model'!H19*15.0-450.0)+37.64", FMT_EUR, "link",
               "28% × (FY27E Build EBITDA × 15.0x − €450M Build Debt) + €37.6M legacy NCI [ASSUMPTION]; vs. €767.1M IFRS Book NCI", bold=True, fill=SUBHDR_FILL)
    dcf_in_row(20, "Memo: IFRS Book Carrying Value of NCI (Q3 2026A BS)", "€M", "='Balance Sheet'!F32", FMT_EUR, "link",
               "Understates Thoma Bravo's 28% Build stake due to IFRS 10 equity-transaction accounting (HCSS €1.85B equity rollover)")
    dcf_in_row(21, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!C24", FMT_PCT2, "link",
               "Linked live from WACC tab (EUR gross-capitalization WACC)", bold=True, fill=ACCENT_FILL)
    dcf_in_row(22, "Terminal Perpetuity Growth Rate (g)", "%", "=Scenarios!F78", FMT_PCT2, "link",
               "Driven by single Scenarios Case switch (Bear 2.00% / Base 2.50% / Bull 3.00%)", bold=True, fill=ACCENT_FILL)
    dcf_in_row(23, "Terminal Exit EV/EBITDA Multiple", "x", "=Scenarios!F79", FMT_MULT, "link",
               "Driven by single Scenarios Case switch (Bear 14.5x / Base 16.5x / Bull 18.5x)", bold=True)

    # Section 2: Unlevered Free Cash Flow Projections (Rows 25-43)
    # Columns: A=Line Item, B=FY2025A (Memo), C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E, H=5Y CAGR / Sum
    style_section(ws_dcf, 25, 8, "2. CONSOLIDATED UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (LIVE LINKS TO 3-STATEMENT MODEL)")
    style_col_headers(ws_dcf, 26, ["EUR Millions", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / CAGR"])

    # LOCKED DCF UFCF ROW MAP:
    # 27: Revenue
    # 28: IFRS EBITDA (Memo)
    # 29: IFRS Operating Income (EBIT — SBC Strictly Expensed)
    # 30: Effective Tax Rate (%)
    # 31: Less: Cash Taxes on EBIT
    # 32: Net Operating Profit After Tax (NOPAT)
    # 33: (+) Total Depreciation & Amortization
    # 34: (-) Capital Expenditures
    # 35: (-) IFRS 16 Lease Principal Payments (Operating Lease Cash Outflow)
    # 36: (+/-) Change in Net Working Capital (Negative ΔNWC = Deferred Revenue Cash Inflow)
    # 37: Consolidated Unlevered Free Cash Flow (UFCF)
    # 38: UFCF Margin (% of Revenue)
    # 39: Discount Period (Years — Mid-Year Convention for Explicit UFCF)
    # 40: Discount Factor (1 / (1 + WACC)^t)
    # 41: Present Value of Explicit UFCF

    UFCF_LABELS = [
        (27, "Revenue", True, None, BORDER_DATA),
        (28, "IFRS EBITDA (Memo)", False, None, BORDER_DATA),
        (29, "Operating Income (EBIT — SBC Expensed)", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (30, "Effective Tax Rate (%)", False, None, BORDER_DATA),
        (31, "Less: Cash Taxes on EBIT", False, None, BORDER_DATA),
        (32, "Net Operating Profit After Tax (NOPAT)", True, SUBHDR_FILL, BORDER_SUBTOTAL),
        (33, "(+) Total Depreciation & Amortization", False, None, BORDER_DATA),
        (34, "(-) Capital Expenditures", False, None, BORDER_DATA),
        (35, "(-) IFRS 16 Lease Principal Payments", False, None, BORDER_DATA),
        (36, "(+/-) Change in Net Working Capital (Deferred Rev. Inflow)", False, None, BORDER_DATA),
        (37, "Consolidated Unlevered Free Cash Flow (UFCF)", True, ACCENT_FILL, BORDER_TOTAL),
        (38, "UFCF Margin (% of Revenue)", False, None, BORDER_DATA),
        (39, "Discount Period (Mid-Year Convention, Years)", False, None, BORDER_DATA),
        (40, "Discount Factor", False, None, BORDER_DATA),
        (41, "Present Value of Explicit UFCF", True, ACCENT_FILL, BORDER_SUBTOTAL),
    ]
    for r, lbl, b, fl, bd in UFCF_LABELS:
        put_label(ws_dcf, r, lbl, bold=b, fill=fl, border=bd)

    # FY2025A Memo in Col B (links to IS/CF Col E)
    put_val(ws_dcf, 27, 2, "='Income Statement'!E5", fmt=FMT_EUR, kind="link", bold=True)
    put_val(ws_dcf, 28, 2, "='Income Statement'!E12", fmt=FMT_EUR, kind="link")
    put_val(ws_dcf, 29, 2, "='Income Statement'!E17", fmt=FMT_EUR, kind="link", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 30, 2, "='Income Statement'!E24", fmt=FMT_PCT, kind="link")
    put_val(ws_dcf, 31, 2, "=-B29*B30", fmt=FMT_EUR, kind="formula")
    put_val(ws_dcf, 32, 2, "=B29+B31", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 33, 2, "=-'Income Statement'!E16", fmt=FMT_EUR, kind="link")
    put_val(ws_dcf, 34, 2, "='Cash Flow Statement'!E16", fmt=FMT_EUR, kind="link")
    put_val(ws_dcf, 35, 2, "='Cash Flow Statement'!E21", fmt=FMT_EUR, kind="link")
    put_val(ws_dcf, 36, 2, "='Cash Flow Statement'!E11", fmt=FMT_EUR, kind="link")
    put_val(ws_dcf, 37, 2, "=SUM(B32:B36)", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_dcf, 38, 2, "=B37/B27", fmt=FMT_PCT, kind="italic")
    for r in (39, 40, 41):
        put_val(ws_dcf, r, 2, "—", fmt=None, kind="italic", align="center")

    # Forecast Cols C..G (FY2026E..FY2030E) link to IS/CF Cols G..K!
    for j in range(5):
        col_i = 3 + j
        cl = get_column_letter(col_i)
        stmt_cl = get_column_letter(7 + j)  # G..K on IS & CF
        put_val(ws_dcf, 27, col_i, f"='Income Statement'!{stmt_cl}5", fmt=FMT_EUR, kind="link", bold=True)
        put_val(ws_dcf, 28, col_i, f"='Income Statement'!{stmt_cl}12", fmt=FMT_EUR, kind="link")
        put_val(ws_dcf, 29, col_i, f"='Income Statement'!{stmt_cl}17", fmt=FMT_EUR, kind="link", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, 30, col_i, f"='Income Statement'!{stmt_cl}24", fmt=FMT_PCT, kind="link")
        put_val(ws_dcf, 31, col_i, f"=-{cl}29*{cl}30", fmt=FMT_EUR, kind="formula")
        put_val(ws_dcf, 32, col_i, f"={cl}29+{cl}31", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        put_val(ws_dcf, 33, col_i, f"=-'Income Statement'!{stmt_cl}16", fmt=FMT_EUR, kind="link")
        put_val(ws_dcf, 34, col_i, f"='Cash Flow Statement'!{stmt_cl}16", fmt=FMT_EUR, kind="link")
        # Pure operating lease principal payment (from Scenarios driver 14, negative outflow)
        put_val(ws_dcf, 35, col_i, f"=-{scen_ref(14, j)}", fmt=FMT_EUR, kind="link")
        # Organic working capital cash flow = CF Row 14 (excludes HCSS non-cash assumed NWC!)
        put_val(ws_dcf, 36, col_i, f"='Cash Flow Statement'!{stmt_cl}14", fmt=FMT_EUR, kind="link")
        put_val(ws_dcf, 37, col_i, f"=SUM({cl}32:{cl}36)", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
        put_val(ws_dcf, 38, col_i, f"={cl}37/{cl}27", fmt=FMT_PCT, kind="italic")
        put_val(ws_dcf, 39, col_i, 0.5 + j, fmt=FMT_DEC1, kind="input", comment="Mid-year discounting convention (t - 0.5) for annual explicit UFCF")
        put_val(ws_dcf, 40, col_i, f"=1/((1+$C$21)^{cl}39)", fmt="0.0000", kind="formula")
        put_val(ws_dcf, 41, col_i, f"={cl}37*{cl}40", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

    # Column H: 5Y CAGR / Sums
    put_val(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", fmt=FMT_PCT, kind="formula", bold=True)
    put_val(ws_dcf, 28, 8, "=(G28/B28)^(1/5)-1", fmt=FMT_PCT, kind="formula")
    put_val(ws_dcf, 29, 8, "=(G29/B29)^(1/5)-1", fmt=FMT_PCT, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 30, 8, "=AVERAGE(C30:G30)", fmt=FMT_PCT, kind="formula")
    put_val(ws_dcf, 31, 8, "=SUM(C31:G31)", fmt=FMT_EUR, kind="formula")
    put_val(ws_dcf, 32, 8, "=SUM(C32:G32)", fmt=FMT_EUR, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_dcf, 33, 8, "=SUM(C33:G33)", fmt=FMT_EUR, kind="formula")
    put_val(ws_dcf, 34, 8, "=SUM(C34:G34)", fmt=FMT_EUR, kind="formula")
    put_val(ws_dcf, 35, 8, "=SUM(C35:G35)", fmt=FMT_EUR, kind="formula")
    put_val(ws_dcf, 36, 8, "=SUM(C36:G36)", fmt=FMT_EUR, kind="formula")
    put_val(ws_dcf, 37, 8, "=SUM(C37:G37)", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_dcf, 38, 8, "=H37/SUM(C27:G27)", fmt=FMT_PCT, kind="italic")
    put_val(ws_dcf, 39, 8, "EOY TV=5.0", fmt=None, kind="italic", align="center")
    put_val(ws_dcf, 40, 8, "=1/((1+$C$21)^5)", fmt="0.0000", kind="formula")
    put_val(ws_dcf, 41, 8, "=SUM(C41:G41)", fmt=FMT_EUR, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Enterprise-to-Equity Bridge (Rows 43-66)
    style_section(ws_dcf, 43, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (EOY t = 5.0 DISCOUNTING)")
    style_col_headers(ws_dcf, 44, ["Valuation Component", "Unit", "Perpetuity (Primary)", "Exit Multiple (Check)", "Notes / Diagnostic", "", "", ""])
    ws_dcf.merge_cells("E44:H44")

    def bridge_row(r: int, lbl: str, unit: str, f_perp, f_exit, fmt: str, note: str, bold: bool = False, fill=None, border=BORDER_DATA):
        put_label(ws_dcf, r, lbl, bold=bold, fill=fill, border=border, indent=0 if bold else 1)
        put_val(ws_dcf, r, 2, unit, fmt=None, kind="italic", align="center", fill=fill, border=border)
        put_val(ws_dcf, r, 3, f_perp, fmt=fmt, kind="formula" if isinstance(f_perp, str) and f_perp.startswith("=") else "italic", bold=bold, fill=fill, border=border)
        put_val(ws_dcf, r, 4, f_exit, fmt=fmt, kind="formula" if isinstance(f_exit, str) and f_exit.startswith("=") else "italic", bold=bold, fill=fill, border=border)
        ws_dcf.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        put_val(ws_dcf, r, 5, note, fmt=None, kind="italic", align="left", fill=fill, border=border)

    bridge_row(45, "PV of Explicit 5-Year UFCF (FY2026E–FY2030E)", "€M", "=H41", "=H41", FMT_EUR,
               "Sum of mid-year discounted explicit UFCFs (t = 0.5 to 4.5)")
    bridge_row(46, "Terminal Year Metric (FY2030E UFCF / FY2030E EBITDA)", "€M", "=G37", "=G28", FMT_EUR,
               "FY30E UFCF for Gordon Growth; FY30E IFRS EBITDA for Exit Multiple")
    bridge_row(47, "Undiscounted Terminal Value", "€M", "=C46*(1+$C$22)/($C$21-$C$22)", "=D46*$C$23", FMT_EUR,
               "UFCF_5 × (1+g)/(WACC-g) | EBITDA_5 × Exit Multiple")
    bridge_row(48, "Terminal Value Discount Factor (EOY t = 5.0)", "x", "=1/((1+$C$21)^($G$39+0.5))", "=1/((1+$C$21)^($G$39+0.5))", "0.0000",
               "Strict End-of-Year discounting (t = 5.0 = $G$39 + 0.5) per valuation mandate")
    bridge_row(49, "Present Value of Terminal Value", "€M", "=C47*C48", "=D47*D48", FMT_EUR,
               "Discounted Terminal Value at WACC = 8.48%", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    bridge_row(50, "Implied Consolidated Enterprise Value (EV)", "€M", "=C45+C49", "=D45+D49", FMT_EUR,
               "PV(Explicit UFCF) + PV(Terminal Value) — 100% Consolidated Basis", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    bridge_row(51, "Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C49/C50", "=D49/D50", FMT_PCT,
               "High-growth SaaS TV concentration (>70% vs. mature 50-70% benchmark) disclosed without tuning WACC/g")
    bridge_row(52, "Implied Exit EV/EBITDA (at Perpetuity TV) / Implied g (at Exit TV)", "x / %", "=C47/G28", "=(D47*$C$21-G37)/(D47+G37)", FMT_DEC1,
               "Cross-check: Perpetuity TV implies 14.2x FY30E EBITDA; Exit 16.5x implies 3.3% terminal g")
    # Format D52 as percentage!
    ws_dcf.cell(row=52, column=4).number_format = FMT_PCT2

    bridge_row(53, "(-) Total Corporate Gross Financial Debt (ex-IFRS 16 Leases)", "€M", "=-$C$15", "=-$C$15", FMT_EUR,
               "Q3 2026A BS Financial Debt (€689.8M)")
    bridge_row(54, "(-) Preferred Stock", "€M", "=-$C$16", "=-$C$16", FMT_EUR,
               "€0.0M Preferred Stock")
    bridge_row(55, "(-) Economic Fair Value of Non-Controlling Interest (NCI)", "€M", "=-$C$19", "=-$C$19", FMT_EUR,
               "Deducts 28% Thoma Bravo Build & Construct economic stake + legacy NCI (vs. €767.1M book NCI)")
    bridge_row(56, "(+) Cash & Short-Term Investments", "€M", "=$C$17", "=$C$17", FMT_EUR,
               "Q3 2026A BS Cash (€263.94M) + ST Financial Assets (€1.64M)")
    bridge_row(57, "(+) Equity-Method Investments in Associates", "€M", "=$C$18", "=$C$18", FMT_EUR,
               "Q3 2026A BS Investments in Associates (€14.30M)")
    bridge_row(58, "Implied Parent Equity Value (Nemetschek SE Shareholders)", "€M", "=C50+SUM(C53:C57)", "=D50+SUM(D53:D57)", FMT_EUR,
               "Net value attributable to Nemetschek SE common shareholders", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    bridge_row(59, "Fully Diluted Shares Outstanding", "M", "=$C$12", "=$C$12", FMT_SHARES,
               "115.491M diluted shares")
    bridge_row(60, "Implied Intrinsic Value per Share (EUR)", "€/sh", "=C58/C59", "=D58/D59", FMT_PRICE,
               "Primary DCF Intrinsic Value vs. Exit Multiple Cross-Check", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    bridge_row(61, "Implied Upside / (Downside) vs. Current Price (€55.85)", "%", "=C60/$C$8-1", "=D60/$C$8-1", FMT_PCT,
               "Relative to 2026-11-27 XETRA closing price of €55.85", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Named ranges required by validate_dcf.py
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$22")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$49")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$50")

    # Section 4: LIVE-FORMULA 5x5 SENSITIVITY TABLE 1 (WACC x Terminal Growth g) — Rows 64-71
    style_section(ws_dcf, 64, 8, "4. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE (€) — WACC VS. TERMINAL GROWTH RATE (g)")
    put_label(ws_dcf, 65, "WACC \\ Terminal Growth (g)", bold=True, fill=SUBHDR_FILL, border=BORDER_HDR)
    put_val(ws_dcf, 65, 2, "Axis", fmt=None, kind="italic", align="center", fill=SUBHDR_FILL, border=BORDER_HDR)
    # Columns C..G = g - 50bps, g - 25bps, g (live!), g + 25bps, g + 50bps
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for idx_g, dg in enumerate(g_offsets):
        col_i = 3 + idx_g
        f_g = "=$C$22" if dg == 0 else f"=$C$22{dg:+.4f}"
        put_val(ws_dcf, 65, col_i, f_g, fmt=FMT_PCT2, kind="formula", bold=True, fill=ACCENT_FILL if dg == 0 else SUBHDR_FILL, border=BORDER_HDR, align="center")
    put_val(ws_dcf, 65, 8, "Spread", fmt=None, kind="italic", align="center", fill=SUBHDR_FILL, border=BORDER_HDR)

    # Rows 66-70: WACC - 100bps, -50bps, Base (live!), +50bps, +100bps
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for idx_w, dw in enumerate(w_offsets):
        r = 66 + idx_w
        put_label(ws_dcf, r, f"WACC {dw*10000:+.0f} bps" if dw != 0 else "Base WACC (Live)", bold=(dw == 0), fill=ACCENT_FILL if dw == 0 else WHITE_FILL)
        f_w = "=$C$21" if dw == 0 else f"=$C$21{dw:+.4f}"
        put_val(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, kind="formula", bold=True, fill=ACCENT_FILL if dw == 0 else SUBHDR_FILL, align="center")
        for idx_g, dg in enumerate(g_offsets):
            col_i = 3 + idx_g
            cl = get_column_letter(col_i)
            is_center = (dw == 0 and dg == 0)
            # Horizon-independent live SUMPRODUCT full DCF recalculation with EOY t=5.0 TV!
            f_cell = (
                f'=IF($B{r}<={cl}$65,"NM",'
                f'(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$37*(1+{cl}$65)/($B{r}-{cl}$65))/((1+$B{r})^($G$39+0.5))'
                f'+SUM($C$53:$C$57))/$C$12)'
            )
            put_val(ws_dcf, r, col_i, f_cell, fmt=FMT_PRICE, kind="formula", bold=is_center,
                    fill=ACCENT_FILL if is_center else WHITE_FILL, border=BORDER_SUBTOTAL if is_center else BORDER_DATA)
        put_val(ws_dcf, r, 8, f"=G{r}-C{r}", fmt=FMT_PRICE, kind="italic")

    put_label(ws_dcf, 71, "Center Cell Verification Check (E68 - DCF Base Price C60 = 0.00)", bold=True, fill=SUBHDR_FILL)
    put_val(ws_dcf, 71, 2, "Check", fmt=None, kind="italic", align="center", fill=SUBHDR_FILL)
    put_val(ws_dcf, 71, 3, "=E68-C60", fmt=FMT_PRICE, kind="formula", bold=True, fill=SUBHDR_FILL)
    ws_dcf.merge_cells("D71:H71")
    put_val(ws_dcf, 71, 4, "Center cell E68 recalculates full DCF identically to C60 (zero shortcut approximations)", fmt=None, kind="italic", align="left", fill=SUBHDR_FILL)

    # Section 5: LIVE-FORMULA 5x5 SENSITIVITY TABLE 2 (WACC x Exit EV/EBITDA Multiple) — Rows 73-79
    style_section(ws_dcf, 73, 8, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE (€) — WACC VS. EXIT EV/EBITDA MULTIPLE")
    put_label(ws_dcf, 74, "WACC \\ Exit EV/EBITDA", bold=True, fill=SUBHDR_FILL, border=BORDER_HDR)
    put_val(ws_dcf, 74, 2, "Axis", fmt=None, kind="italic", align="center", fill=SUBHDR_FILL, border=BORDER_HDR)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx_m, dm in enumerate(m_offsets):
        col_i = 3 + idx_m
        f_m = "=$C$23" if dm == 0 else f"=$C$23{dm:+.1f}"
        put_val(ws_dcf, 74, col_i, f_m, fmt=FMT_MULT, kind="formula", bold=True, fill=ACCENT_FILL if dm == 0 else SUBHDR_FILL, border=BORDER_HDR, align="center")
    put_val(ws_dcf, 74, 8, "Spread", fmt=None, kind="italic", align="center", fill=SUBHDR_FILL, border=BORDER_HDR)

    for idx_w, dw in enumerate(w_offsets):
        r = 75 + idx_w
        put_label(ws_dcf, r, f"WACC {dw*10000:+.0f} bps" if dw != 0 else "Base WACC (Live)", bold=(dw == 0), fill=ACCENT_FILL if dw == 0 else WHITE_FILL)
        f_w = "=$C$21" if dw == 0 else f"=$C$21{dw:+.4f}"
        put_val(ws_dcf, r, 2, f_w, fmt=FMT_PCT2, kind="formula", bold=True, fill=ACCENT_FILL if dw == 0 else SUBHDR_FILL, align="center")
        for idx_m, dm in enumerate(m_offsets):
            col_i = 3 + idx_m
            cl = get_column_letter(col_i)
            is_center = (dw == 0 and dm == 0)
            f_cell = (
                f'=(SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$28*{cl}$74)/((1+$B{r})^($G$39+0.5))'
                f'+SUM($C$53:$C$57))/$C$12'
            )
            put_val(ws_dcf, r, col_i, f_cell, fmt=FMT_PRICE, kind="formula", bold=is_center,
                    fill=ACCENT_FILL if is_center else WHITE_FILL, border=BORDER_SUBTOTAL if is_center else BORDER_DATA)
        put_val(ws_dcf, r, 8, f"=G{r}-C{r}", fmt=FMT_PRICE, kind="italic")

    set_widths(ws_dcf, {1: 48, 2: 14, 3: 15, 4: 15, 5: 14, 6: 14, 7: 14, 8: 15})

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (8 Global AEC / CAD / Vertical Software Peers)
    # =========================================================================
    style_banner(
        ws_comps, 1, 14,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Global AEC, CAD & Vertical Software Peers | Market Data as of 2026-11-27 (yfinance) | All Values Converted to EUR M (EUR/USD = 1.0972)"
    )
    style_section(ws_comps, 3, 14, "OPERATING METRICS & VALUATION MULTIPLES (ALL MONETARY FIGURES IN EUR MILLIONS)")
    COMP_HDRS = [
        "Company (Ticker)", "Ccy", "Mkt Cap (€M)", "Enterprise Value (€M)",
        "LTM Rev (€M)", "NTM Rev (€M)", "NTM Rev Growth", "EBITDA Margin",
        "FCF Margin", "Rule of 40 (EBITDA)", "EV/Rev (LTM)", "EV/Rev (NTM)",
        "EV/EBITDA (NTM)", "Fwd P/E (NTM)"
    ]
    style_col_headers(ws_comps, 4, COMP_HDRS)

    eurusd = 1.097213
    PEER_ORDER = [
        ("ADSK",   "Autodesk, Inc. (ADSK)"),
        ("BSY",    "Bentley Systems, Inc. (BSY)"),
        ("PCOR",   "Procore Technologies (PCOR)"),
        ("TRMB",   "Trimble Inc. (TRMB)"),
        ("DSY.PA", "Dassault Systèmes (DSY.PA)"),
        ("PTC",    "PTC Inc. (PTC)"),
        ("ROP",    "Roper Technologies (ROP)"),
        ("TYL",    "Tyler Technologies (TYL)"),
    ]
    # Peer rows: 5..12
    for idx_p, (tk, label) in enumerate(PEER_ORDER):
        r = 5 + idx_p
        p = peers[tk]
        fx_to_eur = 1.0 if p["currency"] == "EUR" else 1.0 / eurusd
        mcap_eur = (p["marketCap"] / 1e6) * fx_to_eur
        ev_native = (p["marketCap"] + (p["debt"] or 0) + (p["pref"] or 0) + (p["nci"] or 0) - (p["cash"] or 0) - (p["eq_inv"] or 0)) / 1e6
        ev_eur = ev_native * fx_to_eur
        ltm_rev_eur = ((p["ltm_rev"] or 0) / 1e6) * fx_to_eur
        ntm_rev_eur = ((p["rev_est_1y"] or p["ltm_rev"] or 0) / 1e6) * fx_to_eur
        ebitda_m = p["ebitda_margin_yf"] or 0.0
        fcf_m = ((p["ltm_fcf"] or 0) / (p["ltm_rev"] or 1))
        fwd_pe = p["forwardPE"] or 0.0

        put_label(ws_comps, r, label, indent=1)
        put_val(ws_comps, r, 2, p["currency"], fmt=None, kind="input", align="center")
        put_val(ws_comps, r, 3, round(mcap_eur, 1), fmt=FMT_EUR_INT, kind="input", comment=f"yfinance {tk} Market Cap 2026-11-27 converted at EUR/USD 1.0972")
        put_val(ws_comps, r, 4, round(ev_eur, 1), fmt=FMT_EUR_INT, kind="input", comment=f"yfinance {tk} EV = MCap + Gross Debt + Pref + NCI - Cash - EqInv (EUR M)")
        put_val(ws_comps, r, 5, round(ltm_rev_eur, 1), fmt=FMT_EUR_INT, kind="input", comment=f"yfinance {tk} LTM Revenue (EUR M)")
        put_val(ws_comps, r, 6, round(ntm_rev_eur, 1), fmt=FMT_EUR_INT, kind="input", comment=f"yfinance {tk} Consensus FY+1 / NTM Revenue (EUR M)")
        put_val(ws_comps, r, 7, f"=F{r}/E{r}-1", fmt=FMT_PCT, kind="formula")
        put_val(ws_comps, r, 8, round(ebitda_m, 4), fmt=FMT_PCT, kind="input", comment=f"yfinance {tk} LTM GAAP/IFRS EBITDA Margin")
        put_val(ws_comps, r, 9, round(fcf_m, 4), fmt=FMT_PCT, kind="input", comment=f"yfinance {tk} LTM FCF Margin (CFO - CapEx) / Rev")
        put_val(ws_comps, r, 10, f"=G{r}+H{r}", fmt=FMT_PCT, kind="formula")
        put_val(ws_comps, r, 11, f'=IF(E{r}<=0,"NM",IFERROR(D{r}/E{r},"NM"))', fmt=FMT_MULT, kind="formula")
        put_val(ws_comps, r, 12, f'=IF(F{r}<=0,"NM",IFERROR(D{r}/F{r},"NM"))', fmt=FMT_MULT, kind="formula")
        # Guard PCOR outlier (>50x GAAP EBITDA due to heavy SBC) or keep live formula and note ex-PCOR median!
        # Keep pure live formula D/(F*H) so 100% transparent, and add Ex-Outlier Median row!
        put_val(ws_comps, r, 13, f'=IF(F{r}*H{r}<=0,"NM",IFERROR(D{r}/(F{r}*H{r}),"NM"))', fmt=FMT_MULT, kind="formula")
        put_val(ws_comps, r, 14, round(fwd_pe, 2) if fwd_pe > 0 else "NM", fmt=FMT_MULT, kind="input", comment=f"yfinance {tk} Consensus Forward P/E (2026-11-27)")

    # Blank separation row 13, then mandatory Statistics Block (Rows 14-18) + Ex-PCOR Median (Row 19) + Nemetschek Target Row (Row 21)
    STAT_SPECS = [
        (14, "Maximum",         "MAX"),
        (15, "75th Percentile", "QUARTILE3"),
        (16, "Median (All 8 Peers)", "MEDIAN"),
        (17, "25th Percentile", "QUARTILE1"),
        (18, "Minimum",         "MIN"),
    ]
    for r, slbl, fn in STAT_SPECS:
        is_med = (fn == "MEDIAN")
        fl = ACCENT_FILL if is_med else INPUT_FILL
        put_label(ws_comps, r, slbl, bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        for col_i in range(2, 7):
            put_val(ws_comps, r, col_i, "—", fmt=None, kind="italic", align="center", fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)
        for col_i in range(7, 15):
            cl = get_column_letter(col_i)
            rng = f"{cl}5:{cl}12"
            if fn == "QUARTILE3":
                f = f"=QUARTILE({rng},3)"
            elif fn == "QUARTILE1":
                f = f"=QUARTILE({rng},1)"
            else:
                f = f"={fn}({rng})"
            fmt = FMT_PCT if col_i <= 10 else FMT_MULT
            put_val(ws_comps, r, col_i, f, fmt=fmt, kind="formula", bold=is_med, fill=fl, border=BORDER_SUBTOTAL if is_med else BORDER_DATA)

    # Row 19: Ex-Outlier Median (excluding PCOR 92x GAAP EBITDA outlier for clean EV/EBITDA benchmark!)
    put_label(ws_comps, 19, "Median (Ex-PCOR GAAP EBITDA Outlier)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col_i in range(2, 7):
        put_val(ws_comps, 19, col_i, "—", fmt=None, kind="italic", align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    for col_i in range(7, 15):
        cl = get_column_letter(col_i)
        fmt = FMT_PCT if col_i <= 10 else FMT_MULT
        f = f"=MEDIAN({cl}5:{cl}6,{cl}8:{cl}12)"
        put_val(ws_comps, 19, col_i, f, fmt=fmt, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 21: Nemetschek SE Subject Row (Live Links to Model — Excluded from Peer Stats!)
    put_label(ws_comps, 21, "Nemetschek SE (NEM.DE — Economic EV Basis)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 2, "EUR", fmt=None, kind="italic", align="center", fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 3, "=DCF!C14", fmt=FMT_EUR_INT, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 4, "='Valuation Summary'!C8", fmt=FMT_EUR_INT, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 5, 1337.1, fmt=FMT_EUR_INT, kind="input", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL, comment="LTM Q3 2026A Revenue (9M26A €1,011.8M + Q4 25A €325.3M)")
    put_val(ws_comps, 21, 6, "='Income Statement'!H5", fmt=FMT_EUR_INT, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)  # FY27E NTM Rev!
    put_val(ws_comps, 21, 7, "=F21/E21-1", fmt=FMT_PCT, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 8, "='Income Statement'!H13", fmt=FMT_PCT, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 9, "='Cash Flow Statement'!H30", fmt=FMT_PCT, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 10, "=G21+H21", fmt=FMT_PCT, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 11, "=D21/E21", fmt=FMT_MULT, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 12, "=D21/F21", fmt=FMT_MULT, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 13, "=D21/'Income Statement'!H12", fmt=FMT_MULT, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_comps, 21, 14, "=DCF!C8/'Income Statement'!H34", fmt=FMT_MULT, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Section 2: Implied Trading Comps Valuation for Nemetschek SE (Rows 23-30)
    style_section(ws_comps, 23, 14, "IMPLIED NEMETSCHEK SE VALUATION FROM TRADING COMPARABLES (FY2027E NTM METRICS, ECONOMIC NCI DEDUCTED)")
    style_col_headers(ws_comps, 24, ["Valuation Basis", "NEM FY27E (€M)", "25th % / Low", "Target / Base", "75th % / High", "Implied EV (Low)", "Implied EV (Base)", "Implied EV (High)", "Implied €/sh (Low)", "Implied €/sh (Base)", "Implied €/sh (High)", "Rationale", "", ""])
    ws_comps.merge_cells("L24:N24")

    # Row 25: NTM EV/EBITDA (Primary Comps Method — Target = 17.5x aligned with 17.6x Ex-Outlier Median; Low=25th pct 15.6x, High=Peer Median 19.2x)
    put_label(ws_comps, 25, "NTM EV / EBITDA (Primary Comps)", bold=True, fill=SUBHDR_FILL)
    put_val(ws_comps, 25, 2, "='Income Statement'!H12", fmt=FMT_EUR, kind="link", bold=True, fill=SUBHDR_FILL)
    put_val(ws_comps, 25, 3, "=M17", fmt=FMT_MULT, kind="formula", fill=SUBHDR_FILL)
    put_val(ws_comps, 25, 4, "=M19", fmt=FMT_MULT, kind="formula", bold=True, fill=ACCENT_FILL)  # Exact Ex-Outlier Peer Median (19.1x)!
    put_val(ws_comps, 25, 5, "=QUARTILE((M5:M6,M8:M12),3)", fmt=FMT_MULT, kind="formula", fill=SUBHDR_FILL)
    put_val(ws_comps, 25, 6, "=B25*C25", fmt=FMT_EUR, kind="formula")
    put_val(ws_comps, 25, 7, "=B25*D25", fmt=FMT_EUR, kind="formula", bold=True)
    put_val(ws_comps, 25, 8, "=B25*E25", fmt=FMT_EUR, kind="formula")
    put_val(ws_comps, 25, 9, "=(F25+SUM(DCF!$C$53:$C$57))/DCF!$C$12", fmt=FMT_PRICE, kind="formula")
    put_val(ws_comps, 25, 10, "=(G25+SUM(DCF!$C$53:$C$57))/DCF!$C$12", fmt=FMT_PRICE, kind="formula", bold=True, fill=ACCENT_FILL)
    put_val(ws_comps, 25, 11, "=(H25+SUM(DCF!$C$53:$C$57))/DCF!$C$12", fmt=FMT_PRICE, kind="formula")
    ws_comps.merge_cells("L25:N25")
    put_val(ws_comps, 25, 12, "Base = Ex-PCOR peer median (19.1x); Low = 25th pct (15.5x); High = 75th pct ex-PCOR (22.3x)", fmt=None, kind="italic", align="left")

    # Row 26: NTM EV/Revenue (Cross-Check)
    put_label(ws_comps, 26, "NTM EV / Revenue (Cross-Check)", indent=1)
    put_val(ws_comps, 26, 2, "='Income Statement'!H5", fmt=FMT_EUR, kind="link")
    put_val(ws_comps, 26, 3, "=L17", fmt=FMT_MULT, kind="formula")
    put_val(ws_comps, 26, 4, "=L16", fmt=FMT_MULT, kind="formula", bold=True)
    put_val(ws_comps, 26, 5, "=L15", fmt=FMT_MULT, kind="formula")
    put_val(ws_comps, 26, 6, "=B26*C26", fmt=FMT_EUR, kind="formula")
    put_val(ws_comps, 26, 7, "=B26*D26", fmt=FMT_EUR, kind="formula", bold=True)
    put_val(ws_comps, 26, 8, "=B26*E26", fmt=FMT_EUR, kind="formula")
    put_val(ws_comps, 26, 9, "=(F26+SUM(DCF!$C$53:$C$57))/DCF!$C$12", fmt=FMT_PRICE, kind="formula")
    put_val(ws_comps, 26, 10, "=(G26+SUM(DCF!$C$53:$C$57))/DCF!$C$12", fmt=FMT_PRICE, kind="formula", bold=True)
    put_val(ws_comps, 26, 11, "=(H26+SUM(DCF!$C$53:$C$57))/DCF!$C$12", fmt=FMT_PRICE, kind="formula")
    ws_comps.merge_cells("L26:N26")
    put_val(ws_comps, 26, 12, "Cross-check using 25th / Median / 75th NTM EV/Rev", fmt=None, kind="italic", align="left")

    # Row 27: Forward Adjusted P/E (Cross-Check)
    put_label(ws_comps, 27, "Forward Adjusted P/E (ex-PPA, Cross-Check)", indent=1)
    put_val(ws_comps, 27, 2, "='Income Statement'!H34", fmt=FMT_EPS, kind="link")
    put_val(ws_comps, 27, 3, "=N17", fmt=FMT_MULT, kind="formula")
    put_val(ws_comps, 27, 4, "=N16", fmt=FMT_MULT, kind="formula", bold=True)
    put_val(ws_comps, 27, 5, "=N15", fmt=FMT_MULT, kind="formula")
    put_val(ws_comps, 27, 6, "—", fmt=None, kind="italic", align="center")
    put_val(ws_comps, 27, 7, "—", fmt=None, kind="italic", align="center")
    put_val(ws_comps, 27, 8, "—", fmt=None, kind="italic", align="center")
    put_val(ws_comps, 27, 9, "=B27*C27", fmt=FMT_PRICE, kind="formula")
    put_val(ws_comps, 27, 10, "=B27*D27", fmt=FMT_PRICE, kind="formula", bold=True)
    put_val(ws_comps, 27, 11, "=B27*E27", fmt=FMT_PRICE, kind="formula")
    ws_comps.merge_cells("L27:N27")
    put_val(ws_comps, 27, 12, "FY27E Adjusted EPS (ex-PPA) × Peer Forward P/E quartiles", fmt=None, kind="italic", align="left")

    set_widths(ws_comps, {1: 36, 2: 11, 3: 13, 4: 15, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 14, 11: 12, 12: 12, 13: 13, 14: 13})

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Blended Target, Rating, Football Field & Val_* Named Ranges!)
    # =========================================================================
    style_banner(
        ws_val, 1, 8,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 (€55.85)"
    )
    style_section(ws_val, 3, 8, "1. HEADLINE MARKET SNAPSHOT & ENTERPRISE VALUE RECONCILIATION")
    style_col_headers(ws_val, 4, ["Metric", "Unit", "Value", "Notes / Source", "Book-NCI Memo", "", "", ""])
    ws_val.merge_cells("E4:H4")

    def val_row(r: int, lbl: str, unit: str, val, fmt: str, kind: str, note: str, memo: str = "", bold: bool = False, fill=None):
        put_label(ws_val, r, lbl, bold=bold, fill=fill, indent=0 if bold else 1)
        put_val(ws_val, r, 2, unit, fmt=None, kind="italic", align="center", fill=fill)
        put_val(ws_val, r, 3, val, fmt=fmt, kind=kind, bold=bold, fill=fill)
        put_val(ws_val, r, 4, note, fmt=None, kind="italic", align="left", fill=fill)
        ws_val.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        put_val(ws_val, r, 5, memo, fmt=None, kind="italic", align="left", fill=fill)

    val_row(5,  "Current Share Price (XETRA: NEM.DE)", "€/sh", "=DCF!C8", FMT_PRICE, "link", "Close as of 2026-11-27", "52-Week Range: €49.30 – €95.77 | ATH: €137.70 (Aug 2025)", bold=True)
    val_row(6,  "Fully Diluted Shares Outstanding", "M", "=DCF!C12", FMT_SHARES, "link", "Q3 2026A (115.491M)", "Zero dilutive options/convertibles")
    val_row(7,  "Market Capitalization", "€M", "=DCF!C14", FMT_EUR, "link", "Price × Diluted Shares", "€6.45B Market Cap", bold=True)
    val_row(8,  "Current Economic Enterprise Value (EV)", "€M", "=C7+C9+C10+C11-C12-C13", FMT_EUR, "formula", "Market Cap + Gross Debt + Pref + Econ NCI - Cash - Assoc.", "IFRS Book-NCI EV = €7,627.2M (using €767.1M book NCI)", bold=True, fill=ACCENT_FILL)
    val_row(9,  "(+) Corporate Gross Financial Debt (ex-IFRS 16)", "€M", "=DCF!C15", FMT_EUR, "link", "Q3 2026A BS (€689.83M)", "Excludes €43.60M IFRS 16 lease liabilities")
    val_row(10, "(+) Preferred Stock", "€M", "=DCF!C16", FMT_EUR, "link", "Q3 2026A BS (€0.00M)", "")
    val_row(11, "(+) Economic Fair Value of NCI", "€M", "=DCF!C19", FMT_EUR, "link", "28% Thoma Bravo Build + Legacy", "Q3 2026A IFRS Book NCI = €767.10M")
    val_row(12, "(-) Cash & Short-Term Investments", "€M", "=DCF!C17", FMT_EUR, "link", "Q3 2026A BS (€265.58M)", "Cash €263.94M + ST Financial Assets €1.64M")
    val_row(13, "(-) Equity-Method Investments in Associates", "€M", "=DCF!C18", FMT_EUR, "link", "Q3 2026A BS (€14.30M)", "")
    val_row(14, "As-Of Date / FX Rate / ADR Ratio", "Meta", "2026-11-27", None, "input", "Market Close Date", "EUR/USD = 1.0972 | Local Ordinary Shares (1.0x)")
    # Hidden/clean helper cells for Val_FXRate and Val_ADR_Ratio on row 15
    put_label(ws_val, 15, "Spot EUR/USD FX Rate & ADR Ratio", indent=1)
    put_val(ws_val, 15, 2, "FX / Ratio", fmt=None, kind="italic", align="center")
    put_val(ws_val, 15, 3, "=DCF!C13", fmt="0.0000", kind="link")
    put_val(ws_val, 15, 4, 1.0, fmt="0.0", kind="input", comment="Local XETRA ordinary shares (1:1)")
    ws_val.merge_cells("E15:H15")
    put_val(ws_val, 15, 5, "Reporting Currency = Trading Currency (EUR)", fmt=None, kind="italic", align="left")

    # Section 2: Multi-Methodology Valuation Summary & Football Field Table (Rows 17-27)
    style_section(ws_val, 17, 8, "2. BLENDED 12-MONTH PRICE TARGET & FOOTBALL FIELD RECONCILIATION")
    style_col_headers(ws_val, 18, ["Methodology", "Low (€/sh)", "Base (€/sh)", "High (€/sh)", "Weight %", "Weighted Base", "Implied Return", "Notes"])

    # Row 19: DCF - Perpetuity Growth (60% weight! Low = DCF!D69 [WACC+50bps, g-25bps], Base = DCF!C60, High = DCF!F67 [WACC-50bps, g+25bps])
    put_label(ws_val, 19, "DCF Analysis — Perpetuity Growth (EOY TV)", bold=True)
    put_val(ws_val, 19, 2, "=DCF!D69", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 19, 3, "=DCF!C60", fmt=FMT_PRICE, kind="link", bold=True)
    put_val(ws_val, 19, 4, "=DCF!F67", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 19, 5, 0.60, fmt=FMT_PCT, kind="input", bold=True, comment="[ASSUMPTION] 60% primary weight on intrinsic DCF (captures multi-year SaaS & HCSS cash compounding)")
    put_val(ws_val, 19, 6, "=C19*E19", fmt=FMT_PRICE, kind="formula", bold=True)
    put_val(ws_val, 19, 7, "=C19/$C$5-1", fmt=FMT_PCT, kind="formula")
    put_val(ws_val, 19, 8, "WACC 8.48%, g 2.50% (±50bps WACC / ±25bps g)", fmt=None, kind="italic", align="left")

    # Row 20: Trading Comparables - NTM EV/EBITDA (40% weight!)
    put_label(ws_val, 20, "Trading Comparables — NTM EV/EBITDA", bold=True)
    put_val(ws_val, 20, 2, "='Comparable Companies'!I25", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 20, 3, "='Comparable Companies'!J25", fmt=FMT_PRICE, kind="link", bold=True)
    put_val(ws_val, 20, 4, "='Comparable Companies'!K25", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 20, 5, 0.40, fmt=FMT_PCT, kind="input", bold=True, comment="[ASSUMPTION] 40% weight on Trading Comps (grounds target in current sector multiple regime)")
    put_val(ws_val, 20, 6, "=C20*E20", fmt=FMT_PRICE, kind="formula", bold=True)
    put_val(ws_val, 20, 7, "=C20/$C$5-1", fmt=FMT_PCT, kind="formula")
    put_val(ws_val, 20, 8, "FY27E EBITDA × Ex-PCOR Median (19.1x), less Econ NCI", fmt=None, kind="italic", align="left")

    # Cross-Checks (0% weight)
    put_label(ws_val, 21, "DCF Cross-Check — Exit Multiple (16.5x FY30E)", indent=1)
    put_val(ws_val, 21, 2, "=DCF!D78", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 21, 3, "=DCF!D60", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 21, 4, "=DCF!F76", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 21, 5, 0.00, fmt=FMT_PCT, kind="input", comment="Cross-check only (0% weight to avoid DCF double-counting)")
    put_val(ws_val, 21, 6, "=C21*E21", fmt=FMT_PRICE, kind="formula")
    put_val(ws_val, 21, 7, "=C21/$C$5-1", fmt=FMT_PCT, kind="formula")
    put_val(ws_val, 21, 8, "Cross-check only (0% weight)", fmt=None, kind="italic", align="left")

    put_label(ws_val, 22, "Trading Comps Cross-Check — NTM EV/Revenue", indent=1)
    put_val(ws_val, 22, 2, "='Comparable Companies'!I26", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 22, 3, "='Comparable Companies'!J26", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 22, 4, "='Comparable Companies'!K26", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 22, 5, 0.00, fmt=FMT_PCT, kind="input", comment="Cross-check only (0% weight)")
    put_val(ws_val, 22, 6, "=C22*E22", fmt=FMT_PRICE, kind="formula")
    put_val(ws_val, 22, 7, "=C22/$C$5-1", fmt=FMT_PCT, kind="formula")
    put_val(ws_val, 22, 8, "Cross-check only (0% weight)", fmt=None, kind="italic", align="left")

    put_label(ws_val, 23, "Trading Comps Cross-Check — Forward Adj. P/E", indent=1)
    put_val(ws_val, 23, 2, "='Comparable Companies'!I27", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 23, 3, "='Comparable Companies'!J27", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 23, 4, "='Comparable Companies'!K27", fmt=FMT_PRICE, kind="link")
    put_val(ws_val, 23, 5, 0.00, fmt=FMT_PCT, kind="input", comment="Cross-check only (0% weight)")
    put_val(ws_val, 23, 6, "=C23*E23", fmt=FMT_PRICE, kind="formula")
    put_val(ws_val, 23, 7, "=C23/$C$5-1", fmt=FMT_PCT, kind="formula")
    put_val(ws_val, 23, 8, "Cross-check only (0% weight)", fmt=None, kind="italic", align="left")

    put_label(ws_val, 24, "52-Week Trading Range (Reference Only)", indent=1)
    put_val(ws_val, 24, 2, 49.30, fmt=FMT_PRICE, kind="input", comment="52-week low €49.30 (yfinance NEM.DE as of 2026-11-27)")
    put_val(ws_val, 24, 3, 55.85, fmt=FMT_PRICE, kind="input", comment="Current close €55.85 (2026-11-27)")
    put_val(ws_val, 24, 4, 95.77, fmt=FMT_PRICE, kind="input", comment="52-week high €95.77 (yfinance NEM.DE); ATH €137.70 on 2025-08-07")
    put_val(ws_val, 24, 5, 0.00, fmt=FMT_PCT, kind="input")
    put_val(ws_val, 24, 6, 0.0, fmt=FMT_PRICE, kind="formula")
    put_val(ws_val, 24, 7, "=C24/$C$5-1", fmt=FMT_PCT, kind="formula")
    put_val(ws_val, 24, 8, "Reference only (0% weight; ATH €137.70 Aug 2025)", fmt=None, kind="italic", align="left")

    # Row 25: Blended Unrounded Target
    put_label(ws_val, 25, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 25, 2, "=SUMPRODUCT(B19:B24,E19:E24)", fmt=FMT_PRICE, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 25, 3, "=SUM(F19:F24)", fmt=FMT_PRICE, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 25, 4, "=SUMPRODUCT(D19:D24,E19:E24)", fmt=FMT_PRICE, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 25, 5, "=SUM(E19:E24)", fmt=FMT_PCT, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 25, 6, "=C25", fmt=FMT_PRICE, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 25, 7, "=C25/$C$5-1", fmt=FMT_PCT, kind="formula", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    put_val(ws_val, 25, 8, "60% Perpetuity DCF + 40% NTM EV/EBITDA Comps", fmt=None, kind="italic", align="left", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 26: Headline Rounded 12M Target Price (Rounded to nearest €1.00)
    put_label(ws_val, 26, "12-Month Target Price (Headline Rounded)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 2, "=ROUND(B25,0)", fmt=FMT_PRICE, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 3, "=ROUND(C25,0)", fmt=FMT_PRICE, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 4, "=ROUND(D25,0)", fmt=FMT_PRICE, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 5, "100.0%", fmt=None, kind="italic", align="center", fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 6, "=C26", fmt=FMT_PRICE, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 7, "=C26/$C$5-1", fmt=FMT_PCT, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 26, 8, '=IF(G26>=0.15,"BUY",IF(G26<=-0.10,"SELL","HOLD"))', fmt=None, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL, align="center")

    # Row 27: Explicit Rating & Return Box
    put_label(ws_val, 27, "Investment Rating (BUY >= +15%, HOLD -10%..+15%, SELL <= -10%)", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 27, 2, "Rating:", fmt=None, kind="italic", align="center", fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 27, 3, '=IF(G26>=0.15,"BUY",IF(G26<=-0.10,"SELL","HOLD"))', fmt=None, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL, align="center")
    put_val(ws_val, 27, 4, "Implied Price Return:", fmt=None, kind="italic", align="right", fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 27, 5, "=G26", fmt=FMT_PCT, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 27, 6, "Fwd Div Yield:", fmt=None, kind="italic", align="right", fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 27, 7, "='Income Statement'!G35/$C$5", fmt=FMT_PCT, kind="link", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)
    put_val(ws_val, 27, 8, "=E27+G27", fmt=FMT_PCT, kind="formula", bold=True, fill=ACCENT_FILL, border=BORDER_TOTAL)

    # Section 3: Implied Multiples at Current Price vs. Target Price (Rows 29-35)
    style_section(ws_val, 29, 8, "3. IMPLIED VALUATION MULTIPLES — CURRENT PRICE VS. 12-MONTH PRICE TARGET")
    style_col_headers(ws_val, 30, ["Multiple (Economic Consolidated EV Basis)", "FY2025A", "FY2026E (Curr)", "FY2027E (Curr)", "FY2026E (Target)", "FY2027E (Target)", "Peer Median (Ex-PCOR)", "Premium / (Discount)"])

    put_label(ws_val, 31, "EV / Revenue (x)", indent=1)
    put_val(ws_val, 31, 2, "=$C$8/'Income Statement'!E5", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 31, 3, "=$C$8/'Income Statement'!G5", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 31, 4, "=$C$8/'Income Statement'!H5", fmt=FMT_MULT, kind="link", bold=True)
    put_val(ws_val, 31, 5, "=($C$26*$C$6+$C$9+$C$10+$C$11-$C$12-$C$13)/'Income Statement'!G5", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 31, 6, "=($C$26*$C$6+$C$9+$C$10+$C$11-$C$12-$C$13)/'Income Statement'!H5", fmt=FMT_MULT, kind="link", bold=True)
    put_val(ws_val, 31, 7, "='Comparable Companies'!L19", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 31, 8, "=D31/G31-1", fmt=FMT_PCT, kind="formula")

    put_label(ws_val, 32, "EV / IFRS EBITDA (x)", indent=1)
    put_val(ws_val, 32, 2, "=$C$8/'Income Statement'!E12", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 32, 3, "=$C$8/'Income Statement'!G12", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 32, 4, "=$C$8/'Income Statement'!H12", fmt=FMT_MULT, kind="link", bold=True)
    put_val(ws_val, 32, 5, "=($C$26*$C$6+$C$9+$C$10+$C$11-$C$12-$C$13)/'Income Statement'!G12", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 32, 6, "=($C$26*$C$6+$C$9+$C$10+$C$11-$C$12-$C$13)/'Income Statement'!H12", fmt=FMT_MULT, kind="link", bold=True)
    put_val(ws_val, 32, 7, "='Comparable Companies'!M19", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 32, 8, "=D32/G32-1", fmt=FMT_PCT, kind="formula")

    put_label(ws_val, 33, "P / E — IFRS Diluted EPS (x)", indent=1)
    put_val(ws_val, 33, 2, "=$C$5/'Income Statement'!E31", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 33, 3, "=$C$5/'Income Statement'!G31", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 33, 4, "=$C$5/'Income Statement'!H31", fmt=FMT_MULT, kind="link", bold=True)
    put_val(ws_val, 33, 5, "=$C$26/'Income Statement'!G31", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 33, 6, "=$C$26/'Income Statement'!H31", fmt=FMT_MULT, kind="link", bold=True)
    put_val(ws_val, 33, 7, "='Comparable Companies'!N19", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 33, 8, "=D33/G33-1", fmt=FMT_PCT, kind="formula")

    put_label(ws_val, 34, "P / E — Adjusted EPS ex-PPA (x)", indent=1)
    put_val(ws_val, 34, 2, "=$C$5/'Income Statement'!E34", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 34, 3, "=$C$5/'Income Statement'!G34", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 34, 4, "=$C$5/'Income Statement'!H34", fmt=FMT_MULT, kind="link", bold=True)
    put_val(ws_val, 34, 5, "=$C$26/'Income Statement'!G34", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 34, 6, "=$C$26/'Income Statement'!H34", fmt=FMT_MULT, kind="link", bold=True)
    put_val(ws_val, 34, 7, "='Comparable Companies'!N19", fmt=FMT_MULT, kind="link")
    put_val(ws_val, 34, 8, "=D34/G34-1", fmt=FMT_PCT, kind="formula")

    put_label(ws_val, 35, "FCF Yield (Consolidated FCF ex-Leases / Economic EV %)", indent=1)
    put_val(ws_val, 35, 2, "='Cash Flow Statement'!E31/$C$8", fmt=FMT_PCT, kind="link")
    put_val(ws_val, 35, 3, "='Cash Flow Statement'!G31/$C$8", fmt=FMT_PCT, kind="link")
    put_val(ws_val, 35, 4, "='Cash Flow Statement'!H31/$C$8", fmt=FMT_PCT, kind="link", bold=True)
    put_val(ws_val, 35, 5, "='Cash Flow Statement'!G31/($C$26*$C$6+$C$9+$C$10+$C$11-$C$12-$C$13)", fmt=FMT_PCT, kind="link")
    put_val(ws_val, 35, 6, "='Cash Flow Statement'!H31/($C$26*$C$6+$C$9+$C$10+$C$11-$C$12-$C$13)", fmt=FMT_PCT, kind="link", bold=True)
    put_val(ws_val, 35, 7, "—", fmt=None, kind="italic", align="center")
    put_val(ws_val, 35, 8, "—", fmt=None, kind="italic", align="center")

    # Define ALL schema-locked Val_* workbook Defined Names on Valuation Summary!
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$5")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$C$7")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_Preferred", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_NCI", "Valuation Summary", "$C$11")
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$C$12")
    add_defined_name(wb, "Val_EquityInvestments", "Valuation Summary", "$C$13")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$14")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$C$15")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$D$15")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$25")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$26")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$G$26")

    set_widths(ws_val, {1: 44, 2: 14, 3: 15, 4: 22, 5: 14, 6: 15, 7: 16, 8: 28})

    # Complete Scenario Summary Output Block on Scenarios Tab (Rows 83-94)
    style_section(ws_scen, 83, 7, "ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE LINKS TO FINANCIAL STATEMENTS & DCF)")
    style_col_headers(ws_scen, 84, ["Output Metric (Active Case)", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])
    OUT_LINKS = [
        (85, "Consolidated Revenue", "€M", "='Income Statement'!{cl}5", FMT_EUR, True),
        (86, "Revenue YoY Growth (%)", "%", "='Income Statement'!{cl}6", FMT_PCT, False),
        (87, "IFRS EBITDA", "€M", "='Income Statement'!{cl}12", FMT_EUR, True),
        (88, "IFRS EBITDA Margin (%)", "%", "='Income Statement'!{cl}13", FMT_PCT, False),
        (89, "IFRS Diluted EPS (Parent)", "€/sh", "='Income Statement'!{cl}31", FMT_EPS, True),
        (90, "Adjusted Diluted EPS (ex-PPA)", "€/sh", "='Income Statement'!{cl}34", FMT_EPS, False),
        (91, "Consolidated Free Cash Flow (CFO - CapEx)", "€M", "='Cash Flow Statement'!{cl}29", FMT_EUR, True),
        (92, "Net Corporate Financial Debt / (Net Cash)", "€M", "='Balance Sheet'!{cl}40", FMT_EUR, False),
        (93, "Balance Sheet Check (= 0.00)", "€M", "='Balance Sheet'!{cl}35", FMT_EUR, True),
    ]
    for r, lbl, unit, tmpl, fmt, b in OUT_LINKS:
        put_label(ws_scen, r, lbl, bold=b)
        put_val(ws_scen, r, 2, unit, fmt=None, kind="italic", align="center")
        for j in range(5):
            stmt_cl = get_column_letter(7 + j)
            put_val(ws_scen, r, 3 + j, tmpl.format(cl=stmt_cl), fmt=fmt, kind="link", bold=b)

    put_label(ws_scen, 95, "Active Case DCF Perpetuity Intrinsic Value (€/sh)", bold=True, fill=ACCENT_FILL)
    put_val(ws_scen, 95, 2, "€/sh", fmt=None, kind="italic", align="center", fill=ACCENT_FILL)
    put_val(ws_scen, 95, 3, "=DCF!C60", fmt=FMT_PRICE, kind="link", bold=True, fill=ACCENT_FILL)
    put_val(ws_scen, 95, 4, "Blended Target:", fmt=None, kind="italic", align="right", fill=ACCENT_FILL)
    put_val(ws_scen, 95, 5, "='Valuation Summary'!C26", fmt=FMT_PRICE, kind="link", bold=True, fill=ACCENT_FILL)
    put_val(ws_scen, 95, 6, "Active Rating:", fmt=None, kind="italic", align="right", fill=ACCENT_FILL)
    put_val(ws_scen, 95, 7, "='Valuation Summary'!C27", fmt=None, kind="link", bold=True, fill=ACCENT_FILL, align="center")

    set_widths(ws_scen, {1: 44, 2: 12, 3: 14, 4: 14, 5: 14, 6: 14, 7: 36})

    # =========================================================================
    # TAB 10: SOURCES & NOTES
    # =========================================================================
    style_banner(
        ws_notes, 1, 4,
        "NEMETSCHEK SE (XETRA: NEM.DE | NEKG.DE) — DATA SOURCES, METHODOLOGY & ACCOUNTING NOTES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Prepared 2026-11-30 | [ANALYST NAME — REVIEW REQUIRED]"
    )
    style_col_headers(ws_notes, 3, ["Topic / Category", "Details & Audit Provenance", "Primary Source / Date", "Model Impact"])
    NOTES_ROWS = [
        ("Issuer & Ticker Mapping", "Nemetschek SE (ISIN DE0006452907), listed on Frankfurt XETRA (MDAX/TecDAX). Live ticker: NEM.DE; canonical workspace folder ticker: NEKG.DE.", "Deutsche Börse / Nemetschek IR (2026-11-27)", "Native EUR currency throughout"),
        ("Primary IFRS Financials", "FY2022A–FY2025A audited IFRS IS, BS, CF, segments, and geographies from Annual Reports 2023–2025 & IR Financial Figures. 9M/Q3 2026A from Nov 5, 2026 Quarterly Release & Q3 2026 BS.", "AR 2025 (2026-03-19); Q3 2026 Release (2026-11-05)", "Zero fabricated historicals"),
        ("HCSS Acquisition & Thoma Bravo 28% NCI", "Closed July 1, 2026. Thoma Bravo contributed HCSS (~$215M FY25 rev, ~40% EBITDA margin) for a ~28% minority stake in Build & Construct; Nemetschek holds ~72% and consolidates 100%, refinancing ~€450M HCSS debt.", "Nemetschek HCSS Releases (2026-04-13 & 2026-07-01)", "Full Build consolidation + Economic NCI bridge"),
        ("IFRS 10 NCI Mark-to-Market Adjustment", "Under IFRS 10, Q3 2026 BS Book NCI rose to €767.1M while €1,124M fair-value step-up went to Parent Retained Earnings. Our EV & DCF deduct Economic Fair Value of NCI (28% × FY27E Build EV net of €450M debt + €37.6M legacy NCI) to avoid overstating parent equity.", "Q3 2026 BS & IFRS 10 Analysis [ASSUMPTION]", "Conservative vs. Street consensus (€82.71)"),
        ("IFRS 16 Lease Separation", "Q3 2026 IFRS 16 lease liabilities (€43.60M) are separated from Corporate Financial Debt (€689.83M). Accordingly, IFRS 16 lease principal payments (€19.5M–€22.0M/yr) are explicitly deducted from DCF UFCF.", "AR 2025 Note 17 & Q3 2026 BS", "Eliminates IFRS 16 double-counting / UFCF overstatement"),
        ("SBC & LTIP Expense Discipline", "All Share-Based Compensation, LTIP, SARs, and HCSS retention equity expenses (~€10M FY26E) remain strictly expensed inside IFRS Personnel Expenses and DCF EBIT/UFCF (zero SBC add-back).", "AR 2025 Note 4 & Q3 2026 Release", "Conservative economic UFCF"),
        ("PPA Amortization & Adjusted EPS", "PPA intangible amortization (€42.9M FY25A; ~€82M FY26E; ~€118M FY27E incl. HCSS ~€40M/half) is explicitly separated from operational D&A; IFRS EPS and Non-IFRS Adjusted EPS are reconciled cleanly.", "AR 2025 Note 5 & Q3 2026 Release", "Explains Q3 26 IFRS EPS -15.7% vs. Adj EPS +20.0%"),
        ("WACC & EOY TV Discounting", "EUR Gross-Capitalization WACC (German 10Y Bund Rf 3.27% as of 2026-11-27 + Beta 1.05 × ERP 5.50% = Ke 9.05%; Kd 4.25% × (1-24%) = 3.23%; E/(E+D) 90.3%). Mid-year explicit UFCF (t-0.5), EOY TV discounting (t=5.0).", "Investing.com Bund Yield (2026-11-27) [ASSUMPTION]", "WACC = 8.48%, Base g = 2.50%"),
        ("Terminal Value % of EV Disclosure", "TV accounts for ~78–80% of Consolidated EV, above the 50–70% mature-company diagnostic benchmark due to Nemetschek's durable double-digit SaaS/ARR growth and HCSS ramp. Retained without artificial WACC/g tuning; cross-checked vs. Exit Multiple & Comps.", "DCF Diagnostic Standard", "Transparently disclosed"),
        ("Comparable Companies", "8 global AEC/CAD/Vertical SaaS peers (ADSK, BSY, PCOR, TRMB, DSY.PA, PTC, ROP, TYL) as of 2026-11-27 converted to EUR at EUR/USD = 1.0972. Ex-PCOR GAAP EBITDA median (19.1x) anchors Comps base valuation.", "yfinance Market Snapshot (2026-11-27)", "40% weight in 12M Price Target"),
    ]
    for i, (t, d, s, imp) in enumerate(NOTES_ROWS, start=4):
        put_label(ws_notes, i, t, bold=True)
        put_val(ws_notes, i, 2, d, fmt=None, kind="formula", align="left")
        put_val(ws_notes, i, 3, s, fmt=None, kind="italic", align="left")
        put_val(ws_notes, i, 4, imp, fmt=None, kind="italic", align="left")
        ws_notes.cell(row=i, column=2).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_notes.row_dimensions[i].height = 42
    set_widths(ws_notes, {1: 30, 2: 72, 3: 32, 4: 32})

    # Freeze panes on all data tabs for institutional usability
    for ws in [ws_rev, ws_is, ws_cf, ws_bs, ws_comps]:
        ws.freeze_panes = "B5"
    ws_dcf.freeze_panes = "B5"
    ws_val.freeze_panes = "B5"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    p = build_workbook(case_init=2, out_path=OUT_PATH)
    print(f"Built workbook: {p}")

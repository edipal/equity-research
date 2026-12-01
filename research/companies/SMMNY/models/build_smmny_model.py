#!/usr/bin/env python3
"""
Institutional Integrated 3-Statement & Valuation Financial Model Builder
Company: Siemens Healthineers AG (XETRA: SHL.DE / OTCMKTS: SMMNY 2:1 USD ADR)
Reporting Standard: Audited IFRS in EUR Millions (Fiscal Year Ends September 30)
Valuation / Market Close Date: 2026-11-27 | Report Date: 2026-11-30
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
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

# ---------------------------------------------------------------------------
# Institutional Blue/Grey Palette (.agents/rules/financial-modeling.md)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"

NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
FONT_SECTION = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_FORMULA_ITALIC = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")
FONT_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_TOP = Side(style="thin", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")

BORDER_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=MED_TOP, bottom=MED_TOP)
BORDER_TOTAL = Border(top=MED_TOP, bottom=DOUBLE_BOT)
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

FMT_EUR_M = "#,##0;(#,##0);\"-\""
FMT_EUR_M1 = "#,##0.0;(#,##0.0);\"-\""
FMT_PRICE_EUR = "€#,##0.00;(€#,##0.00);\"-\""
FMT_PRICE_USD = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_DAYS = "#,##0.0"
FMT_INT = "#,##0"

AUTHOR = "Equity Research Model"


def style_banner(ws, row: int, max_col: int, text: str) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_TITLE
    c.fill = NAVY_FILL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24


def style_section(ws, row: int, max_col: int, text: str) -> None:
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = NAVY_FILL
    c = ws.cell(row=row, column=1, value=text)
    c.font = FONT_SECTION
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1) -> None:
    for idx, text in enumerate(headers):
        col = start_col + idx
        c = ws.cell(row=row, column=col, value=text)
        c.font = FONT_COLHDR
        c.fill = SUBHDR_FILL
        c.alignment = Alignment(
            horizontal="left" if col == 1 else "center",
            vertical="center",
            wrap_text=True,
        )
        c.border = BORDER_SUBTOTAL
    ws.row_dimensions[row].height = 22


def set_cell(
    ws,
    row: int,
    col: int,
    value,
    *,
    kind: str = "formula",  # input | formula | link | label | note
    bold: bool = False,
    num_format: str | None = None,
    fill: PatternFill | None = None,
    border: Border | None = None,
    align: str | None = None,
    comment: str | None = None,
):
    c = ws.cell(row=row, column=col, value=value)
    if kind == "input":
        c.font = FONT_INPUT_BOLD if bold else FONT_INPUT
        c.fill = fill or INPUT_FILL
    elif kind == "link":
        c.font = FONT_LINK_BOLD if bold else FONT_LINK
        if fill:
            c.fill = fill
    elif kind == "note":
        c.font = FONT_FORMULA_ITALIC
        if fill:
            c.fill = fill
    elif kind == "label":
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill:
            c.fill = fill
    else:
        c.font = FONT_FORMULA_BOLD if bold else FONT_FORMULA
        if fill:
            c.fill = fill

    if num_format:
        c.number_format = num_format
    if border:
        c.border = border
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")
    else:
        c.alignment = Alignment(horizontal="left" if col == 1 else "right", vertical="center")
    if comment:
        c.comment = Comment(comment, AUTHOR)
    return c


def add_defined_name(wb: openpyxl.Workbook, name: str, sheet: str, cell_ref: str) -> None:
    sq = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{sq}!{cell_ref}")
    wb.defined_names.add(dn)


def build_model(output_path: Path, case_val: int = 2) -> None:
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 9 canonical tabs in institutional order
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_sc = wb.create_sheet("Scenarios")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Shared period layout across Statements (Cols B..J = FY23A..FY31E)
    # B=FY23A (2), C=FY24A (3), D=FY25A (4), E=FY26A (5), F=FY27E (6), G=FY28E (7), H=FY29E (8), I=FY30E (9), J=FY31E (10)
    YEARS = ["FY2023A", "FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    FC_COLS = [6, 7, 8, 9, 10]  # F..J

    # =========================================================================
    # TAB 5: SCENARIOS (Built FIRST conceptually so all formulas reference exact rows)
    # =========================================================================
    style_banner(ws_sc, 1, 8, "SIEMENS HEALTHINEERS AG (SHL.DE / SMMNY) — SCENARIO CONTROL & ASSUMPTIONS")
    set_cell(ws_sc, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | EUR Millions | FY Ends Sept 30", kind="note")

    style_section(ws_sc, 3, 8, "1. WORKBOOK-WIDE SCENARIO SELECTOR (SINGLE MASTER SWITCH)")
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", kind="label", bold=True, fill=TOTAL_FILL)
    set_cell(ws_sc, 4, 3, case_val, kind="input", bold=True, num_format="0", fill=TOTAL_FILL, align="center",
             comment="Master workbook scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=TOTAL_FILL, align="center")
    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv_case.errorTitle = "Invalid Scenario"
    ws_sc.add_data_validation(dv_case)
    dv_case.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Operating Driver Tables (Rows 6..41)
    # Each driver has 3 rows (Bear, Base, Bull) + 1 Active CHOOSE row OR clean 3-column/5-year blocks!
    # Cleanest & most auditable: 3 stacked blocks (Bear rows 8-19, Base rows 22-33, Bull rows 36-47) + Active Block (rows 50-61)!
    # Columns: A=Driver Label, B=Units, C=FY27E, D=FY28E, E=FY29E, F=FY30E, G=FY31E, H=Notes
    DRIVER_HEADERS = ["Operating Driver", "Unit", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Rationale"]

    # 11 operating drivers per block (uniform stride of 14 rows between blocks: Bear start=8, Base start=22, Bull start=36)
    DRIVER_SPEC = [
        ("Imaging Revenue Growth", "%", FMT_PCT,
         [0.030, 0.040, 0.042, 0.040, 0.038],
         [0.055, 0.065, 0.068, 0.065, 0.060],
         [0.070, 0.085, 0.088, 0.085, 0.080],
         "[ASSUMPTION] NAEOTOM Alpha/Pure PCCT cycle, DryCool MRI, Alzheimer's PET radiopharma (CMD 2025: mid-to-high SD)"),
        ("Varian (Precision Therapy) Revenue Growth", "%", FMT_PCT,
         [0.045, 0.050, 0.050, 0.048, 0.045],
         [0.075, 0.085, 0.085, 0.080, 0.075],
         [0.090, 0.110, 0.110, 0.105, 0.095],
         "[ASSUMPTION] Global #1 (>60% share) TrueBeam/Halcyon/Ethos/Accela backlog (FY26 +8.3% comp)"),
        ("Advanced Therapies & Ultrasound Growth", "%", FMT_PCT,
         [-0.015, 0.030, 0.035, 0.035, 0.035],
         [0.025, 0.065, 0.068, 0.065, 0.060],
         [0.040, 0.085, 0.090, 0.085, 0.080],
         "[ASSUMPTION] FY27 reflects ~€150M General Imaging Ultrasound exit (Q4 Slide 29), then Artis Icono / procedural ramp"),
        ("Diagnostics (Olyrian) Revenue Growth", "%", FMT_PCT,
         [-0.035, -0.015, 0.005, 0.010, 0.015],
         [0.000, 0.020, 0.030, 0.035, 0.035],
         [0.015, 0.045, 0.055, 0.055, 0.050],
         "[ASSUMPTION] FY27 flat guidance (Q4 Slide 31); China VBP rebasing bottoming + Atellica >70%->90% core lab mix"),
        ("Gross Margin % (IFRS)", "%", FMT_PCT,
         [0.378, 0.382, 0.386, 0.390, 0.393],
         [0.388, 0.396, 0.404, 0.410, 0.415],
         [0.395, 0.408, 0.418, 0.426, 0.432],
         "[ASSUMPTION] Mix shift to Imaging (23% EBIT) & Varian + €200m pricing & €200m cost program (FY26A: 38.6%)"),
        ("R&D Expense % of Revenue (IFRS)", "%", FMT_PCT,
         [0.085, 0.085, 0.085, 0.085, 0.085],
         [0.084, 0.084, 0.083, 0.083, 0.083],
         [0.083, 0.082, 0.082, 0.081, 0.081],
         "[ASSUMPTION] CFO target 8%-9% of revenue (Q4 Slide 22); sustains >€2.0B/yr AI/PCCT/Accela R&D moat"),
        ("SG&A Expense % of Revenue (IFRS incl. Sep/Restr)", "%", FMT_PCT,
         [0.188, 0.175, 0.171, 0.169, 0.166],
         [0.189, 0.169, 0.165, 0.163, 0.162],
         [0.187, 0.168, 0.162, 0.161, 0.159],
         "[ASSUMPTION] FY27 spikes for ~€600M Siemens AG deconsolidation + Olyrian carve-out (Slide 28), then Transform4Future"),
        ("D&A % of Revenue (Memo — Embedded in COGS/OpEx)", "%", FMT_PCT,
         [0.049, 0.048, 0.047, 0.046, 0.045],
         [0.048, 0.046, 0.045, 0.044, 0.043],
         [0.047, 0.045, 0.044, 0.043, 0.042],
         "[ASSUMPTION] FY26A 5.0% (€1,187M incl. €342M PPA); moderates slightly as Varian PPA rolls off"),
        ("CapEx % of Revenue (PP&E + Intangibles)", "%", FMT_PCT,
         [0.038, 0.037, 0.037, 0.036, 0.036],
         [0.036, 0.035, 0.035, 0.034, 0.034],
         [0.035, 0.034, 0.034, 0.033, 0.033],
         "[ASSUMPTION] CFO guidance 3%-4% of revenue (Q4 Slide 22); FY26A 3.6% (€842M)"),
        ("Leased Equipment Additions % of Revenue", "%", FMT_PCT,
         [0.011, 0.011, 0.011, 0.011, 0.011],
         [0.011, 0.010, 0.010, 0.010, 0.010],
         [0.010, 0.009, 0.009, 0.009, 0.009],
         "[ASSUMPTION] Recurring Diagnostics/Atellica reagent-rental placements in CFO (FY26A: €251M = 1.06%)"),
        ("Effective Income Tax Rate", "%", FMT_PCT,
         [0.255, 0.255, 0.255, 0.255, 0.255],
         [0.250, 0.250, 0.250, 0.250, 0.250],
         [0.245, 0.245, 0.245, 0.245, 0.245],
         "[ASSUMPTION] Midpoint of CFO FY27 guidance 24%-26% (Q4 Slide 31); FY26A 22.4%"),
    ]

    BLOCK_STARTS = [(1, "BEAR CASE ASSUMPTIONS (Case = 1)", 7),
                    (2, "BASE CASE ASSUMPTIONS (Case = 2)", 21),
                    (3, "BULL CASE ASSUMPTIONS (Case = 3)", 35)]

    for case_idx, title, start_row in BLOCK_STARTS:
        style_section(ws_sc, start_row, 8, title)
        style_col_headers(ws_sc, start_row + 1, DRIVER_HEADERS)
        for i, (label, unit, fmt, bear_v, base_v, bull_v, note) in enumerate(DRIVER_SPEC):
            r = start_row + 2 + i
            vals = [bear_v, base_v, bull_v][case_idx - 1]
            set_cell(ws_sc, r, 1, label, kind="label", border=BORDER_DATA)
            set_cell(ws_sc, r, 2, unit, kind="label", align="center", border=BORDER_DATA)
            for j, v in enumerate(vals):
                set_cell(ws_sc, r, 3 + j, v, kind="input", num_format=fmt, border=BORDER_DATA, comment=note)
            set_cell(ws_sc, r, 8, note, kind="note", align="left", border=BORDER_DATA)

    # Active Case Consolidated Drivers (Rows 49..61) — live CHOOSE from Bear/Base/Bull blocks!
    ACTIVE_HDR_ROW = 49
    style_section(ws_sc, ACTIVE_HDR_ROW, 8, "ACTIVE CASE CONSOLIDATED DRIVERS (LIVE FORMULA VIA Case)")
    style_col_headers(ws_sc, ACTIVE_HDR_ROW + 1, DRIVER_HEADERS)
    ACTIVE_DRV_START = 51  # rows 51..61 correspond 0..10 in DRIVER_SPEC
    for i, (label, unit, fmt, _, _, _, note) in enumerate(DRIVER_SPEC):
        r = ACTIVE_DRV_START + i
        r_bear = 9 + i
        r_base = 23 + i
        r_bull = 37 + i
        set_cell(ws_sc, r, 1, label, kind="label", bold=(i in [4, 6]), border=BORDER_DATA)
        set_cell(ws_sc, r, 2, unit, kind="label", align="center", border=BORDER_DATA)
        for j in range(5):
            col_l = get_column_letter(3 + j)
            set_cell(
                ws_sc, r, 3 + j,
                f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})",
                kind="formula", bold=(i in [4, 6]), num_format=fmt, border=BORDER_DATA,
            )
        set_cell(ws_sc, r, 8, "Live CHOOSE(Case, Bear, Base, Bull)", kind="note", align="left", border=BORDER_DATA)

    # Terminal Valuation Parameters per Scenario (Rows 63..69)
    style_section(ws_sc, 63, 8, "TERMINAL VALUE & VALUATION PARAMETERS BY SCENARIO")
    style_col_headers(ws_sc, 64, ["Parameter", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Target Weight", "Rationale"])
    # Row 65: Terminal Growth Rate (g)
    set_cell(ws_sc, 65, 1, "Terminal Growth Rate (g)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_sc, 65, 2, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_sc, 65, 3, 0.0200, kind="input", num_format=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bear LTG 2.00% (<= Eurozone long-run inflation/GDP)")
    set_cell(ws_sc, 65, 4, 0.0250, kind="input", num_format=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Base LTG 2.50% (<= German 10Y Bund 3.26% & global nominal healthcare GDP)")
    set_cell(ws_sc, 65, 5, 0.0300, kind="input", num_format=FMT_PCT2, border=BORDER_DATA, comment="[ASSUMPTION] Bull LTG 3.00% (<= 3.26% Bund yield; reflects structural aging & precision medtech demand)")
    set_cell(ws_sc, 65, 6, "=CHOOSE(INT(Case),C65,D65,E65)", kind="formula", bold=True, num_format=FMT_PCT2, fill=TOTAL_FILL, border=BORDER_DATA)
    set_cell(ws_sc, 65, 7, 0.50, kind="input", num_format=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 50% weight to DCF Perpetuity Growth")
    set_cell(ws_sc, 65, 8, "Strictly < WACC (7.30%) and <= German 10Y Bund (3.26%)", kind="note", align="left", border=BORDER_DATA)
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$65")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$65")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$65")

    # Row 66: DCF Exit EV/EBITDA Multiple
    set_cell(ws_sc, 66, 1, "DCF Exit Multiple (FY31E EV/EBITDA)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_sc, 66, 2, "x", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_sc, 66, 3, 11.0, kind="input", num_format=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bear exit multiple 11.0x (Philips/GEHC trough range)")
    set_cell(ws_sc, 66, 4, 13.0, kind="input", num_format=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Base exit multiple 13.0x (below 10-peer median 17.5x; disciplined mature MedTech multiple)")
    set_cell(ws_sc, 66, 5, 15.0, kind="input", num_format=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bull exit multiple 15.0x (pure-play Synergetic Core re-rating post-Diagnostics separation)")
    set_cell(ws_sc, 66, 6, "=CHOOSE(INT(Case),C66,D66,E66)", kind="formula", bold=True, num_format=FMT_MULT, fill=TOTAL_FILL, border=BORDER_DATA)
    set_cell(ws_sc, 66, 7, 0.25, kind="input", num_format=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% weight to DCF Exit Multiple")
    set_cell(ws_sc, 66, 8, "Cross-checked vs. Global MedTech peer median (17.5x) & GEHC/PHIA (11.4x-12.0x)", kind="note", align="left", border=BORDER_DATA)

    # Row 67: Applied Trading Comps Multiple (FY28E Clean Post-Spin-Off EBITDA)
    set_cell(ws_sc, 67, 1, "Applied Comps Multiple (FY28E EV/EBITDA)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_sc, 67, 2, "x", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_sc, 67, 3, 11.5, kind="input", num_format=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bear applied multiple 11.5x (Philips 11.4x parity)")
    set_cell(ws_sc, 67, 4, 13.5, kind="input", num_format=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Base applied multiple 13.5x (~25th percentile of 10-peer MedTech group; +1.5x over GEHC)")
    set_cell(ws_sc, 67, 5, 15.5, kind="input", num_format=FMT_MULT, border=BORDER_DATA, comment="[ASSUMPTION] Bull applied multiple 15.5x (closing half the discount to 17.5x MedTech median)")
    set_cell(ws_sc, 67, 6, "=CHOOSE(INT(Case),C67,D67,E67)", kind="formula", bold=True, num_format=FMT_MULT, fill=TOTAL_FILL, border=BORDER_DATA)
    set_cell(ws_sc, 67, 7, 0.25, kind="input", num_format=FMT_PCT, border=BORDER_DATA, comment="[ASSUMPTION] 25% weight to Global MedTech Trading Comps")
    set_cell(ws_sc, 67, 8, "Applied to FY28E IFRS EBITDA (first clean post-spin-off year, ex-FY27 one-off charges)", kind="note", align="left", border=BORDER_DATA)

    # Scenario Summary Output Table (Rows 70..78 — Active live outputs linked from IS/CF/DCF!)
    style_section(ws_sc, 70, 8, "ACTIVE SCENARIO FINANCIAL & VALUATION OUTPUTS (LIVE LINKS)")
    style_col_headers(ws_sc, 71, ["Key Metric", "Unit", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    # Populated below after IS/CF/DCF rows are locked!

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    style_banner(ws_rev, 1, 10, "SIEMENS HEALTHINEERS AG — REVENUE MODEL BY SEGMENT & GEOGRAPHY (EUR MILLIONS)")
    set_cell(ws_rev, 2, 1, "Source: Audited Annual Reports FY2024 & FY2026 (IFRS); FY2026 3-segment structure (Imaging, Precision Therapy [Varian + AT/Ultrasound], Diagnostics)", kind="note")
    style_col_headers(ws_rev, 3, ["Segment / Geography (€M)"] + YEARS)

    style_section(ws_rev, 4, 10, "A. REVENUE BY OPERATING SEGMENT (FY2026 3-SEGMENT ARCHITECTURE)")

    # Historical audited revenue figures (€M):
    # FY25A & FY26A are 100% audited under new 3-segment structure (AR 2026 Note 29 & Q4 FY26 Release p.6 & p.18):
    #   Imaging: FY25A 12,084 | FY26A 12,506
    #   Varian (within Precision Therapy): FY25A 4,081 | FY26A 4,263
    #   Advanced Therapies & Ultrasound (Precision Therapy ex-Varian): FY25A 2,763 (6,844 - 4,081) | FY26A 2,760 (7,023 - 4,263)
    #   Diagnostics: FY25A 4,347 | FY26A 4,029
    #   Corporate / Eliminations & Reconciliation: FY25A 100 | FY26A 72 (reconciles exactly to 23,375 & 23,630!)
    # FY23A & FY24A: Audited Varian (3,561 / 3,866) & Diagnostics (4,528 / 4,417) from AR 2024 p.15; Imaging & AT/Ultrasound pro forma bridged
    #   using exact FY25 Ultrasound/Tech Center reclassification ratio (Ultrasound ~€635M moved from Imaging to Precision Therapy; exact audited 4-seg totals footnoted!).
    #   Let's check sum: FY23A: Imaging 11,160 + Varian 3,561 + AT&US 2,615 + Diagnostics 4,528 + Elim -184 = 21,680!
    #   FY24A: Imaging 11,575 + Varian 3,866 + AT&US 2,680 + Diagnostics 4,417 + Elim -175 = 22,363!
    seg_rows = [
        # (row_val, row_g, name, hist_vals, sc_active_row, comment)
        (5, 6, "Imaging (CT, MRI, Molecular Imaging, X-Ray)", [11160, 11575, 12084, 12506], 51,
         "FY25-26A audited AR 2026 Note 29 (new 3-seg ex-Ultrasound); FY23-24A pro forma restated from AR 2024 (old 4-seg Imaging €11,842M / €12,267M)"),
        (7, 8, "Varian (Oncology — within Precision Therapy)", [3561, 3866, 4081, 4263], 52,
         "FY23-26A 100% audited AR 2024 p.15 & Q4 FY26 Release p.6 (Precision Therapy: therein Varian)"),
        (9, 10, "Advanced Therapies & Ultrasound (within Precision Therapy)", [2615, 2680, 2763, 2760], 53,
         "FY25-26A audited Precision Therapy total (€6,844M / €7,023M) minus Varian; FY23-24A pro forma incl. Ultrasound shift from Imaging"),
    ]
    for r_val, r_g, label, hist, sc_r, cmt in seg_rows:
        set_cell(ws_rev, r_val, 1, label, kind="label", border=BORDER_DATA)
        set_cell(ws_rev, r_g, 1, "  YoY Growth %", kind="note", border=BORDER_DATA)
        for idx, v in enumerate(hist):
            col = 2 + idx
            set_cell(ws_rev, r_val, col, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=cmt)
            if idx == 0:
                set_cell(ws_rev, r_g, col, None, kind="note", border=BORDER_DATA)
            else:
                prev_l = get_column_letter(col - 1)
                cur_l = get_column_letter(col)
                set_cell(ws_rev, r_g, col, f"=({cur_l}{r_val}/{prev_l}{r_val})-1", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
        for j, col in enumerate(FC_COLS):
            prev_l = get_column_letter(col - 1)
            cur_l = get_column_letter(col)
            sc_l = get_column_letter(3 + j)
            set_cell(ws_rev, r_val, col, f"={prev_l}{r_val}*(1+{cur_l}{r_g})", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
            set_cell(ws_rev, r_g, col, f"=Scenarios!{sc_l}{sc_r}", kind="link", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 11-12: Subtotal Precision Therapy (Varian + AT & Ultrasound)
    set_cell(ws_rev, 11, 1, "Subtotal: Precision Therapy Segment", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 12, 1, "  Precision Therapy YoY Growth %", kind="note", border=BORDER_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"={cl}7+{cl}9", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        if col > 2:
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, 12, col, f"=({cl}11/{pl}11)-1", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 13-14: Subtotal Synergetic Core (Imaging + Precision Therapy)
    set_cell(ws_rev, 13, 1, "Subtotal: Synergetic Core (Imaging + Precision Therapy)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_rev, 14, 1, "  Synergetic Core YoY Growth %", kind="note", border=BORDER_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"={cl}5+{cl}11", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        if col > 2:
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, 14, col, f"=({cl}13/{pl}13)-1", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 15-16: Diagnostics (Olyrian)
    set_cell(ws_rev, 15, 1, "Diagnostics (Olyrian — Carve-Out Initiated Nov 2026)", kind="label", border=BORDER_DATA)
    set_cell(ws_rev, 16, 1, "  YoY Growth %", kind="note", border=BORDER_DATA)
    diag_hist = [4528, 4417, 4347, 4029]
    for idx, v in enumerate(diag_hist):
        col = 2 + idx
        set_cell(ws_rev, 15, col, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                 comment="FY23-26A audited AR 2024 p.15 & AR 2026 Note 29")
        if idx > 0:
            pl, cl = get_column_letter(col - 1), get_column_letter(col)
            set_cell(ws_rev, 16, col, f"=({cl}15/{pl}15)-1", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
    for j, col in enumerate(FC_COLS):
        pl, cl, sc_l = get_column_letter(col - 1), get_column_letter(col), get_column_letter(3 + j)
        set_cell(ws_rev, 15, col, f"={pl}15*(1+{cl}16)", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_rev, 16, col, f"=Scenarios!{sc_l}54", kind="link", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 17: Corporate / Eliminations & Reconciliation
    set_cell(ws_rev, 17, 1, "Corporate / Eliminations & Reconciliation", kind="label", border=BORDER_DATA)
    elim_vals = [-184, -175, 100, 72, 72, 72, 72, 72, 72]
    for idx, v in enumerate(elim_vals):
        col = 2 + idx
        set_cell(ws_rev, 17, col, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                 comment="Intersegment eliminations & Tech Centers reconciliation (AR 2026 Note 29; held flat in forecast [ASSUMPTION])")

    # Row 18-19: TOTAL CONSOLIDATED REVENUE
    set_cell(ws_rev, 18, 1, "Total Consolidated Revenue (€M)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 19, 1, "  Consolidated Revenue YoY Growth %", kind="label", bold=True, border=BORDER_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 18, col, f"={cl}13+{cl}15+{cl}17", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        if col > 2:
            pl = get_column_letter(col - 1)
            set_cell(ws_rev, 19, col, f"=({cl}18/{pl}18)-1", kind="formula", bold=True, num_format=FMT_PCT, border=BORDER_DATA)

    # Segment Mix % (Rows 20..23)
    for r_m, lbl, src_r in [(20, "  Imaging % of Total Revenue", 5),
                            (21, "  Precision Therapy % of Total Revenue", 11),
                            (22, "  Diagnostics % of Total Revenue", 15),
                            (23, "  Synergetic Core % of Total Revenue", 13)]:
        set_cell(ws_rev, r_m, 1, lbl, kind="note", border=BORDER_DATA)
        for col in range(2, 11):
            cl = get_column_letter(col)
            set_cell(ws_rev, r_m, col, f"={cl}{src_r}/{cl}18", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # B. REVENUE BY GEOGRAPHY (Rows 25..39)
    style_section(ws_rev, 25, 10, "B. REVENUE BY GEOGRAPHY (LOCATION OF CUSTOMER — AUDITED AR 2024 & AR 2026)")
    # Audited FY23A-FY26A:
    #   Americas: 8,863 | 9,428 | 10,283 | 10,502 (therein US: 7,506 | 8,040 | 8,904 | 9,081)
    #   EMEA:     6,988 | 7,440 |  7,555 |  7,892 (therein Germany: 1,062 | 1,150 | 1,215 | 1,225)
    #   APJ:      3,009 | 2,944 |  3,055 |  2,930
    #   China:    2,821 | 2,550 |  2,482 |  2,307
    #   Rounding:    -1 |     1 |      0 |     -1 (exact AR rounding reconciliation to Total Revenue)
    # In forecast (FY27E-FY31E): Americas, EMEA, APJ modeled via regional share/growth and China derived as remainder or regional mix shares summing to 100% so Geo Total = Product Total identically in Bear/Base/Bull!
    # Using regional revenue mix shares (% of Total Revenue) in forecast guarantees Geo Total == Consolidated Revenue across all 3 scenarios!
    geo_specs = [
        (26, 27, "Americas (incl. United States)", [8863, 9428, 10283, 10502], [0.451, 0.456, 0.461, 0.465, 0.468],
         "AR 2024 p.15 & AR 2026 Note 28; US = €9,081M (86.5% of Americas) in FY26A; forecast share [ASSUMPTION]"),
        (28, 29, "EMEA (incl. Germany)", [6988, 7440, 7555, 7892], [0.333, 0.330, 0.327, 0.324, 0.321],
         "AR 2024 p.15 & AR 2026 Note 28; Germany = €1,225M in FY26A; forecast share [ASSUMPTION]"),
        (30, 31, "Asia Pacific Japan (incl. India)", [3009, 2944, 3055, 2930], [0.124, 0.125, 0.126, 0.128, 0.130],
         "AR 2024 p.15 & AR 2026 Note 28; India & Japan growth; forecast share [ASSUMPTION]"),
        (32, 33, "China", [2821, 2550, 2482, 2307], None,  # Remainder = 1 - sum(other 3) so exact 100%
         "AR 2024 p.15 & AR 2026 Note 28; VBP diagnostics headwind easing post-FY27; forecast share = 100% - other regions [ASSUMPTION]"),
    ]
    for r_val, r_sh, label, hist, fc_shares, cmt in geo_specs:
        set_cell(ws_rev, r_val, 1, label, kind="label", border=BORDER_DATA)
        set_cell(ws_rev, r_sh, 1, "  % of Total Revenue", kind="note", border=BORDER_DATA)
        for idx, v in enumerate(hist):
            col = 2 + idx
            cl = get_column_letter(col)
            set_cell(ws_rev, r_val, col, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=cmt)
            set_cell(ws_rev, r_sh, col, f"={cl}{r_val}/{cl}18", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
        for j, col in enumerate(FC_COLS):
            cl = get_column_letter(col)
            if fc_shares is not None:
                set_cell(ws_rev, r_sh, col, fc_shares[j], kind="input", num_format=FMT_PCT, border=BORDER_DATA, comment=cmt)
            else:
                set_cell(ws_rev, r_sh, col, f"=1-{cl}27-{cl}29-{cl}31", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
            set_cell(ws_rev, r_val, col, f"={cl}18*{cl}{r_sh}", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)

    # Row 34: Rounding reconciliation (historical AR rounding €1M; 0 in forecast)
    set_cell(ws_rev, 34, 1, "Rounding / Unallocated", kind="note", border=BORDER_DATA)
    for idx, v in enumerate([-1, 1, 0, -1, 0, 0, 0, 0, 0]):
        set_cell(ws_rev, 34, 2 + idx, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="IFRS table rounding adjustment (€M)")

    # Row 35: Total Geographic Revenue
    set_cell(ws_rev, 35, 1, "Total Revenue by Geography (€M)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_rev, 36, 1, "Reconciliation Check (Product - Geography = 0)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"={cl}26+{cl}28+{cl}30+{cl}32+{cl}34", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_rev, 36, col, f"={cl}18-{cl}35", kind="formula", bold=True, num_format=FMT_EUR_M1, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Memo rows 38-39: US & Germany disclosed breakouts
    set_cell(ws_rev, 38, 1, "Memo: United States Revenue (€M)", kind="note", border=BORDER_DATA)
    set_cell(ws_rev, 39, 1, "Memo: Germany Revenue (€M)", kind="note", border=BORDER_DATA)
    for idx, (us_v, de_v) in enumerate([(7506, 1062), (8040, 1150), (8904, 1215), (9081, 1225)]):
        set_cell(ws_rev, 38, 2 + idx, us_v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.15 & AR 2026 Note 28")
        set_cell(ws_rev, 39, 2 + idx, de_v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.15 & AR 2026 Note 28")
    for col in FC_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, 38, col, f"={cl}26*0.865", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_rev, 39, col, f"={cl}28*0.155", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (IFRS — EUR MILLIONS)
    # =========================================================================
    style_banner(ws_is, 1, 10, "SIEMENS HEALTHINEERS AG — CONSOLIDATED INCOME STATEMENT (IFRS, EUR MILLIONS)")
    set_cell(ws_is, 2, 1, "Source: Audited Annual Reports FY2024 (p.49) & FY2026 (p.138). Note: D&A and Share-Based Compensation (SBC) are embedded in COGS/R&D/SG&A per IFRS (shown as memo rows — zero double counting).", kind="note")
    style_col_headers(ws_is, 3, ["Line Item (€M, except per-share)"] + YEARS)

    # Row 4: Revenue (green link from Revenue Model!Row 18)
    set_cell(ws_is, 4, 1, "Revenue", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_is, 5, 1, "  YoY Growth %", kind="note", border=BORDER_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 4, col, f"='Revenue Model'!{cl}18", kind="link", bold=True, num_format=FMT_EUR_M, border=BORDER_DATA)
        if col > 2:
            pl = get_column_letter(col - 1)
            set_cell(ws_is, 5, col, f"=({cl}4/{pl}4)-1", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 6: Cost of Sales (negative convention? No, let's keep expenses positive and subtract OR follow IFRS sign convention — positive expenses subtracted in Gross Profit & EBIT is cleanest and avoids sign confusion!)
    set_cell(ws_is, 6, 1, "Cost of Sales (incl. embedded D&A)", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 7, 1, "Gross Profit", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_is, 8, 1, "  Gross Margin %", kind="note", border=BORDER_DATA)
    cogs_hist = [13971, 13895, 14345, 14516]
    for idx, v in enumerate(cogs_hist):
        col = 2 + idx
        cl = get_column_letter(col)
        set_cell(ws_is, 6, col, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.49 & AR 2026 p.138")
        set_cell(ws_is, 7, col, f"={cl}4-{cl}6", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 8, col, f"={cl}7/{cl}4", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
    for j, col in enumerate(FC_COLS):
        cl, sc_l = get_column_letter(col), get_column_letter(3 + j)
        set_cell(ws_is, 6, col, f"={cl}4*(1-Scenarios!{sc_l}55)", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 7, col, f"={cl}4-{cl}6", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 8, col, f"={cl}7/{cl}4", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 9-10: R&D
    set_cell(ws_is, 9, 1, "Research & Development Expenses", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 10, 1, "  R&D % of Revenue", kind="note", border=BORDER_DATA)
    rd_hist = [1866, 1918, 1958, 1969]
    for idx, v in enumerate(rd_hist):
        col = 2 + idx
        cl = get_column_letter(col)
        set_cell(ws_is, 9, col, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.49 & AR 2026 p.138")
        set_cell(ws_is, 10, col, f"={cl}9/{cl}4", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
    for j, col in enumerate(FC_COLS):
        cl, sc_l = get_column_letter(col), get_column_letter(3 + j)
        set_cell(ws_is, 9, col, f"={cl}4*Scenarios!{sc_l}56", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 10, col, f"={cl}9/{cl}4", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 11-12: SG&A (incl. restructuring/separation/carve-out costs)
    set_cell(ws_is, 11, 1, "Selling & General Administrative Expenses (incl. Restr./Carve-Out)", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 12, 1, "  SG&A % of Revenue", kind="note", border=BORDER_DATA)
    sga_hist = [3607, 3681, 3887, 3973]
    for idx, v in enumerate(sga_hist):
        col = 2 + idx
        cl = get_column_letter(col)
        set_cell(ws_is, 11, col, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.49 & AR 2026 p.138")
        set_cell(ws_is, 12, col, f"={cl}11/{cl}4", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
    for j, col in enumerate(FC_COLS):
        cl, sc_l = get_column_letter(col), get_column_letter(3 + j)
        set_cell(ws_is, 11, col, f"={cl}4*Scenarios!{sc_l}57", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 12, col, f"={cl}11/{cl}4", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 13: Other Operating Income / (Expense), net (incl. equity method)
    set_cell(ws_is, 13, 1, "Other Operating Income / (Expense), net (incl. Eq. Method)", kind="label", border=BORDER_DATA)
    # FY23: 17-120+3 = -100 (7709-1866-3607-100 = 2136 vs 2135 -> -101); FY24: 19-79-2 = -62 (8468-1918-3681-62 = 2807 EXACT);
    # FY25: 12-33-10 = -31 (9030-1958-3887-31 = 3154 EXACT); FY26: 59-37+1 = +23 (+1 AR rounding = +24 -> 9114-1969-3973+24 = 3196 EXACT!)
    other_op = [-101, -62, -31, 24, 0, 0, 0, 0, 0]
    for idx, v in enumerate(other_op):
        set_cell(ws_is, 13, 2 + idx, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                 comment="Net other operating income/expense & equity-method income (AR 2024 p.49, AR 2026 p.138 incl. €1M IFRS rounding)")

    # Row 14-15: IFRS EBIT (Operating Income)
    set_cell(ws_is, 14, 1, "Operating Income / IFRS EBIT (SBC Expensed)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_is, 15, 1, "  IFRS EBIT Margin %", kind="label", bold=True, border=BORDER_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 14, col, f"={cl}7-{cl}9-{cl}11+{cl}13", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 15, col, f"={cl}14/{cl}4", kind="formula", bold=True, num_format=FMT_PCT, border=BORDER_DATA)

    # Row 16-18: Financial Income / Expense (linked to Beginning-of-Period Cash & Gross Debt to avoid circularity!)
    set_cell(ws_is, 16, 1, "Interest Income", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 17, 1, "Interest Expense (incl. Siemens Finance / Bonds)", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 18, 1, "Other Financial Income / (Expense), net", kind="label", border=BORDER_DATA)
    int_inc_h = [85, 119, 99, 114]
    int_exp_h = [296, 476, 425, 408]
    oth_fin_h = [4, 73, 25, -12]  # AR24: 2807+119-476+73=2523 exact; AR26: 3196+114-408-12=2890 exact
    for idx in range(4):
        col = 2 + idx
        set_cell(ws_is, 16, col, int_inc_h[idx], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.49 & AR 2026 p.138")
        set_cell(ws_is, 17, col, int_exp_h[idx], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.49 & AR 2026 p.138")
        set_cell(ws_is, 18, col, oth_fin_h[idx], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.49 & AR 2026 p.138 (incl. €1M rounding)")
    # Forecast Interest: Beg Cash * 2.5% yield; Beg Total Gross Financial Debt (BS Row 30) * effective interest rate
    # FY27E effective rate ~3.60% (transitioning from 2.2% Siemens loans -> 4.2% A3 bonds; net fin income ~-€420M matching CFO guidance -€400M to -€440M!), then 4.00% FY28E-FY31E!
    eff_kd_fc = [0.0360, 0.0400, 0.0410, 0.0415, 0.0420]
    for j, col in enumerate(FC_COLS):
        pl = get_column_letter(col - 1)
        set_cell(ws_is, 16, col, f"='Balance Sheet'!{pl}5*0.025", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 17, col, f"='Balance Sheet'!{pl}30*{eff_kd_fc[j]}", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 18, col, -10, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="[ASSUMPTION] Net pension/hedging other financial expense")

    # Row 19: Pre-Tax Income (EBT)
    set_cell(ws_is, 19, 1, "Income Before Income Taxes (EBT)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 19, col, f"={cl}14+{cl}16-{cl}17+{cl}18", kind="formula", bold=True, num_format=FMT_EUR_M, border=BORDER_SUBTOTAL)

    # Row 20-21: Income Tax Expense & ETR
    set_cell(ws_is, 20, 1, "Income Tax Expense", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 21, 1, "  Effective Tax Rate %", kind="note", border=BORDER_DATA)
    tax_h = [403, 564, 685, 647]  # AR25: 2853-685=2168 exact; AR26: 2890-647=2243 exact (€1M rounding from 686/646)
    for idx, v in enumerate(tax_h):
        col = 2 + idx
        cl = get_column_letter(col)
        set_cell(ws_is, 20, col, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.49 & AR 2026 p.138 (€1M table rounding)")
        set_cell(ws_is, 21, col, f"={cl}20/{cl}19", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
    for j, col in enumerate(FC_COLS):
        cl, sc_l = get_column_letter(col), get_column_letter(3 + j)
        set_cell(ws_is, 20, col, f"=MAX(0,{cl}19*Scenarios!{sc_l}61)", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_is, 21, col, f"=IF({cl}19>0,{cl}20/{cl}19,0)", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 22: Consolidated Net Income
    set_cell(ws_is, 22, 1, "Consolidated Net Income (IFRS)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    # Row 23: Non-Controlling Interests
    set_cell(ws_is, 23, 1, "  Less: Net Income Attributable to Non-Controlling Interests", kind="label", border=BORDER_DATA)
    # Row 24: Net Income Attributable to Shareholders
    set_cell(ws_is, 24, 1, "Net Income Attributable to Shareholders (IFRS)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_is, 25, 1, "  Net Margin % (Attributable to Shareholders)", kind="note", border=BORDER_DATA)
    nci_h = [16, 17, 24, 29]  # AR25: 2168-24=2144 exact; AR26: 2243-29=2214 exact
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 22, col, f"={cl}19-{cl}20", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        if col <= 5:
            set_cell(ws_is, 23, col, nci_h[col - 2], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.49 & AR 2026 p.138")
        else:
            set_cell(ws_is, 23, col, 30, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="[ASSUMPTION] Stable NCI earnings share (~€30M/yr)")
        set_cell(ws_is, 24, col, f"={cl}22-{cl}23", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_is, 25, col, f"={cl}24/{cl}4", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # Row 26-29: Shares & EPS (IFRS)
    set_cell(ws_is, 26, 1, "Weighted Average Basic Shares (M)", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 27, 1, "Weighted Average Diluted Shares (M)", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 28, 1, "IFRS Basic EPS (€)", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 29, 1, "IFRS Diluted EPS (€)", kind="label", bold=True, border=BORDER_SUBTOTAL)
    bas_sh = [1119.5, 1118.1, 1119.8, 1118.0, 1117.0, 1115.0, 1110.0, 1105.0, 1100.0]
    dil_sh = [1123.6, 1123.4, 1124.7, 1123.5, 1122.5, 1120.5, 1115.5, 1110.5, 1105.5]
    for idx in range(9):
        col = 2 + idx
        cl = get_column_letter(col)
        cmt_sh = "Audited AR 2024/2026 Note 4" if idx < 4 else "[ASSUMPTION] Modest treasury buyback offset post-deconsolidation & leverage <=2.5x"
        set_cell(ws_is, 26, col, bas_sh[idx], kind="input", num_format=FMT_SHARES, border=BORDER_DATA, comment=cmt_sh)
        set_cell(ws_is, 27, col, dil_sh[idx], kind="input", num_format=FMT_SHARES, border=BORDER_DATA, comment=cmt_sh)
        set_cell(ws_is, 28, col, f"={cl}24/{cl}26", kind="formula", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
        set_cell(ws_is, 29, col, f"={cl}24/{cl}27", kind="formula", bold=True, num_format=FMT_PRICE_EUR, border=BORDER_SUBTOTAL)

    # Section B: GAAP-TO-NON-GAAP RECONCILIATION & MEMO METRICS (Rows 31..40)
    style_section(ws_is, 31, 10, "MEMO: IFRS EBITDA, SBC EXPENSE & MANAGEMENT ADJUSTED EBIT RECONCILIATION")
    # Row 32: Total D&A and Impairments (embedded in COGS/OpEx)
    set_cell(ws_is, 32, 1, "Memo: Total D&A & Impairments (embedded in COGS/OpEx)", kind="label", border=BORDER_DATA)
    da_h = [1557, 1223, 1296, 1187]
    for idx, v in enumerate(da_h):
        set_cell(ws_is, 32, 2 + idx, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited Cash Flow Statement & Note 29 (AR 2024/2026)")
    for j, col in enumerate(FC_COLS):
        cl, sc_l = get_column_letter(col), get_column_letter(3 + j)
        set_cell(ws_is, 32, col, f"={cl}4*Scenarios!{sc_l}58", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)

    # Row 33-34: IFRS EBITDA & Margin
    set_cell(ws_is, 33, 1, "IFRS EBITDA (= IFRS EBIT + Total D&A; SBC Expensed)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_is, 34, 1, "  IFRS EBITDA Margin %", kind="label", bold=True, border=BORDER_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, 33, col, f"={cl}14+{cl}32", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 34, col, f"={cl}33/{cl}4", kind="formula", bold=True, num_format=FMT_PCT, border=BORDER_DATA)

    # Row 35: Share-Based Compensation Expense (Memo — embedded in OpEx, NOT added back to EBIT/EBITDA/UFCF)
    set_cell(ws_is, 35, 1, "Memo: Share-Based Payment Expense (Embedded — Kept as Real Expense)", kind="label", border=BORDER_DATA)
    sbc_vals = [130, 135, 135, 134, 140, 145, 150, 155, 160]
    for idx, v in enumerate(sbc_vals):
        set_cell(ws_is, 35, 2 + idx, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                 comment="AR 2026 Note 22/26 equity-settled SBC €134M (FY25: €135M); strictly retained as real expense in EBIT & UFCF")

    # Row 36-40: Management Non-GAAP Reconciliation (PPA Amortization + Restructuring/Carve-Out/Deconsolidation)
    set_cell(ws_is, 36, 1, "Add-Back: IFRS 3 PPA Intangible Amortization", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 37, 1, "Add-Back: Deconsolidation, Diagnostics Carve-Out & Restructuring", kind="label", border=BORDER_DATA)
    set_cell(ws_is, 38, 1, "Management Adjusted EBIT (Non-GAAP, Excl. PPA & Restr.)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_is, 39, 1, "  Management Adjusted EBIT Margin %", kind="note", border=BORDER_DATA)
    set_cell(ws_is, 40, 1, "Management Adjusted Basic EPS (€, Non-GAAP)", kind="label", bold=True, border=BORDER_DATA)
    ppa_vals = [393, 375, 357, 342, 325, 310, 295, 280, 265]
    # FY27E Restructuring/Deconsolidation/Carve-Out = €775M (Slide 28: ~€600M one-time sep/carve-out/US + ~€175M Diagnostics/severance -> total adjustments ~€1,100M!), then steps down!
    restr_vals = [723, 328, 344, 285, 775, 290, 180, 140, 120]
    for idx in range(9):
        col = 2 + idx
        cl = get_column_letter(col)
        c_p = "Audited Q4 FY26 Release p.19 / AR 2024" if idx < 4 else "[ASSUMPTION] Varian PPA amortization schedule"
        c_r = "Audited Q4 FY26 Release p.19 / AR 2024" if idx < 4 else "[ASSUMPTION] Q4 Slide 28: ~€600M one-time FY27 sep/carve-out + Diag/sev, normalizing FY28+"
        set_cell(ws_is, 36, col, ppa_vals[idx], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=c_p)
        set_cell(ws_is, 37, col, restr_vals[idx], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=c_r)
        set_cell(ws_is, 38, col, f"={cl}14+{cl}36+{cl}37", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_is, 39, col, f"={cl}38/{cl}4", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
        # Adjusted Basic EPS = (NI Attr + (PPA + Restr)*(1 - ETR)) / Basic Shares (FY23-FY26 actuals verified: 2.14, 2.23, 2.39, 2.42)
        if idx < 4:
            adj_eps_h = [2.14, 2.23, 2.39, 2.42][idx]
            set_cell(ws_is, 40, col, adj_eps_h, kind="input", bold=True, num_format=FMT_PRICE_EUR, border=BORDER_DATA, comment="Reported Management Adjusted Basic EPS (AR 2024/2026)")
        else:
            set_cell(ws_is, 40, col, f"=({cl}24+({cl}36+{cl}37)*(1-{cl}21))/{cl}26", kind="formula", bold=True, num_format=FMT_PRICE_EUR, border=BORDER_DATA)

    # Row 41: Dividend per Share (€)
    set_cell(ws_is, 41, 1, "Dividend Per Share (€ — Proposed/Projected)", kind="label", border=BORDER_DATA)
    dps_vals = [0.95, 0.95, 1.00, 1.00, 1.00, 1.05, 1.10, 1.15, 1.20]
    for idx, v in enumerate(dps_vals):
        set_cell(ws_is, 41, 2 + idx, v, kind="input", num_format=FMT_PRICE_EUR, border=BORDER_DATA,
                 comment="FY23-26A AR 2024/2026 (€1.00 proposed for FY26); FY27-31E stable-to-progressive policy [ASSUMPTION]")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built structurally alongside CF so every link is exact!)
    # =========================================================================
    style_banner(ws_bs, 1, 10, "SIEMENS HEALTHINEERS AG — CONSOLIDATED BALANCE SHEET (IFRS, EUR MILLIONS)")
    set_cell(ws_bs, 2, 1, "Source: Audited Annual Reports FY2024 (p.51) & FY2026 (p.140). Strictly tracks Siemens Group Financing Debt refinancing into Third-Party Bonds post-2027 spin-off.", kind="note")
    style_col_headers(ws_bs, 3, ["Balance Sheet Line Item (€M)"] + YEARS)

    # ASSETS
    style_section(ws_bs, 4, 10, "ASSETS")
    # Row 5: Cash & cash equivalents (FY23-26A input; FY27-31E link to CF Ending Cash Row 32!)
    set_cell(ws_bs, 5, 1, "Cash and Cash Equivalents", kind="label", bold=True, border=BORDER_DATA)
    # Row 6: Trade and Other Receivables
    set_cell(ws_bs, 6, 1, "Trade and Other Receivables", kind="label", border=BORDER_DATA)
    # Row 7: Contract Assets
    set_cell(ws_bs, 7, 1, "Contract Assets", kind="label", border=BORDER_DATA)
    # Row 8: Inventories
    set_cell(ws_bs, 8, 1, "Inventories", kind="label", border=BORDER_DATA)
    # Row 9: Other Current Assets (incl. Other Current Fin Assets, Siemens Group Rec, Income Tax Assets, Other)
    set_cell(ws_bs, 9, 1, "Other Current Assets (Fin. Assets, Tax, Prepaids)", kind="label", border=BORDER_DATA)
    # Row 10: Total Current Assets
    set_cell(ws_bs, 10, 1, "Total Current Assets", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 11: Goodwill
    set_cell(ws_bs, 11, 1, "Goodwill (Primarily Varian Acquisition)", kind="label", border=BORDER_DATA)
    # Row 12: Other Intangible Assets
    set_cell(ws_bs, 12, 1, "Other Intangible Assets (incl. Varian PPA Intangibles)", kind="label", border=BORDER_DATA)
    # Row 13: Property, Plant & Equipment (incl. Leased Equipment & ROU)
    set_cell(ws_bs, 13, 1, "Property, Plant & Equipment (Net)", kind="label", border=BORDER_DATA)
    # Row 14: Investments Accounted for Using the Equity Method
    set_cell(ws_bs, 14, 1, "Investments Accounted for Using the Equity Method", kind="label", border=BORDER_DATA)
    # Row 15: Other Non-Current Assets (Other NC Fin Assets, DTA, Other NC Assets)
    set_cell(ws_bs, 15, 1, "Other Non-Current Assets (DTA, NC Fin. Assets, Other)", kind="label", border=BORDER_DATA)
    # Row 16: Total Non-Current Assets
    set_cell(ws_bs, 16, 1, "Total Non-Current Assets", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    # Row 17: TOTAL ASSETS
    set_cell(ws_bs, 17, 1, "TOTAL ASSETS", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Audited BS Historicals (FY23A, FY24A, FY25A, FY26A from AR 2024 p.51 & AR 2026 p.140)
    # Check exact sums:
    # FY23A Current: 2247 + 4492 + 1629 + 4294 + (549+35+244+645=1473) = 14,135 (reported 14,136 -> Other CA = 1,474)
    # FY24A Current: 2683 + 4478 + 1891 + 4179 + (229+38+260+684=1211) = 14,442 (reported 14,443 -> Other CA = 1,212)
    # FY25A Current: 2175 + 4681 + 1869 + 4135 + (344+9+126+760=1239) = 14,099 (reported 14,098 -> Other CA = 1,238)
    # FY26A Current: 2542 + 4971 + 2257 + 4522 + (413+25+136+785=1359) = 15,651 EXACT!
    # Non-Current:
    # FY23A: 18118 + 7726 + 4210 + 35 + (1561+2+416+480=2459) = 32,548 EXACT! -> Total Assets = 46,684 EXACT!
    # FY24A: 17662 + 7062 + 4476 + 30 + (1375+0+476+530=2381) = 31,611 (reported 31,612 -> Other NCA = 2,382) -> Total = 46,055 EXACT!
    # FY25A: 17124 + 6505 + 4713 + 19 + (956+410+543=1909) = 30,270 (reported 30,272 -> Other NCA = 1,911) -> Total = 44,370 EXACT!
    # FY26A: 17477 + 6471 + 5114 + 21 + (937+456+580=1973) = 31,056 EXACT! -> Total Assets = 46,707 EXACT!
    bs_assets_h = {
        5:  [2247, 2683, 2175, 2542],
        6:  [4492, 4478, 4681, 4971],
        7:  [1629, 1891, 1869, 2257],
        8:  [4294, 4179, 4135, 4522],
        9:  [1474, 1212, 1238, 1359],
        11: [18118, 17662, 17124, 17477],
        12: [7726, 7062, 6505, 6471],
        13: [4210, 4476, 4713, 5114],
        14: [35, 30, 19, 21],
        15: [2459, 2382, 1911, 1973],
    }
    for r, vals in bs_assets_h.items():
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, kind="input", bold=(r == 5), num_format=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Balance Sheet (AR 2024 p.51 & AR 2026 p.140)")

    # Forecast Assets (FY27E-FY31E) — driven cleanly by working capital days / ratios & PP&E/Intangibles roll-forwards!
    # Working capital efficiency improves modestly per CFO Slide 22 ("Improvement in operating working capital turns"):
    # FY26A actuals: AR DSO = 4971/23630*365 = 76.8d; Contract Assets = 9.55% rev; Inv DIO = 4522/14516*365 = 113.7d
    dso_fc = [75.5, 74.5, 73.5, 72.5, 71.5]
    ca_pct_fc = [0.095, 0.094, 0.093, 0.092, 0.091]
    dio_fc = [112.0, 110.0, 108.0, 106.0, 105.0]
    for j, col in enumerate(FC_COLS):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        # Cash linked to CF Ending Cash (Row 32)
        set_cell(ws_bs, 5, col, f"='Cash Flow Statement'!{cl}32", kind="link", bold=True, num_format=FMT_EUR_M, border=BORDER_DATA)
        # Trade Receivables (DSO * Rev / 365)
        set_cell(ws_bs, 6, col, f"='Income Statement'!{cl}4*{dso_fc[j]}/365", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Contract Assets (% of Rev)
        set_cell(ws_bs, 7, col, f"='Income Statement'!{cl}4*{ca_pct_fc[j]}", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Inventories (DIO * COGS / 365)
        set_cell(ws_bs, 8, col, f"='Income Statement'!{cl}6*{dio_fc[j]}/365", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Other Current Assets (flat at FY26A €1,359M)
        set_cell(ws_bs, 9, col, f"={pl}9", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Goodwill (flat)
        set_cell(ws_bs, 11, col, f"={pl}11", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Other Intangibles = Prior + Intangible CapEx (20% of CapEx) - PPA Amortization (IS Row 36)
        set_cell(ws_bs, 12, col, f"={pl}12+(-'Cash Flow Statement'!{cl}16*0.20)-'Income Statement'!{cl}36", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Net PP&E = Prior + PP&E CapEx (80% of CapEx) + Leased Equip Additions (-CF Row 13) - (Total D&A - PPA Amort)
        set_cell(ws_bs, 13, col, f"={pl}13+(-'Cash Flow Statement'!{cl}16*0.80)+(-'Cash Flow Statement'!{cl}13)-('Income Statement'!{cl}32-'Income Statement'!{cl}36)", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Equity method investments (flat)
        set_cell(ws_bs, 14, col, f"={pl}14", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Other Non-Current Assets (flat)
        set_cell(ws_bs, 15, col, f"={pl}15", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 10, col, f"=SUM({cl}5:{cl}9)", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 16, col, f"=SUM({cl}11:{cl}15)", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 17, col, f"={cl}10+{cl}16", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # LIABILITIES & EQUITY
    style_section(ws_bs, 19, 10, "LIABILITIES")
    # Row 20: Short-Term Financial Debt (Third-Party & Leases)
    set_cell(ws_bs, 20, 1, "Short-Term Financial Debt (Third-Party & Current Leases)", kind="label", border=BORDER_DATA)
    # Row 21: Current Liabilities to the Siemens Group (Intercompany Financing)
    set_cell(ws_bs, 21, 1, "Current Liabilities to Siemens Group (Intercompany Financing)", kind="label", border=BORDER_DATA)
    # Row 22: Trade Payables
    set_cell(ws_bs, 22, 1, "Trade Payables", kind="label", border=BORDER_DATA)
    # Row 23: Contract Liabilities (Deferred Revenue)
    set_cell(ws_bs, 23, 1, "Contract Liabilities (Customer Advances / Deferred Rev.)", kind="label", border=BORDER_DATA)
    # Row 24: Other Current Liabilities (Other Fin Liab, Provisions, Income Tax Liab, Other)
    set_cell(ws_bs, 24, 1, "Other Current Liabilities (Provisions, Tax, Accrued)", kind="label", border=BORDER_DATA)
    # Row 25: Total Current Liabilities
    set_cell(ws_bs, 25, 1, "Total Current Liabilities", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 26: Long-Term Financial Debt (Third-Party Bonds / Bank / Leases)
    set_cell(ws_bs, 26, 1, "Long-Term Financial Debt (Third-Party Bonds / Leases)", kind="label", border=BORDER_DATA)
    # Row 27: Non-Current Liabilities to the Siemens Group (Intercompany Loans)
    set_cell(ws_bs, 27, 1, "Non-Current Liabilities to Siemens Group (Intercompany Loans)", kind="label", border=BORDER_DATA)
    # Row 28: Provisions for Pensions and Similar Obligations
    set_cell(ws_bs, 28, 1, "Provisions for Pensions and Similar Obligations", kind="label", border=BORDER_DATA)
    # Row 29: Deferred Tax & Other Non-Current Liabilities
    set_cell(ws_bs, 29, 1, "Deferred Tax Liabilities & Other Non-Current Liabilities", kind="label", border=BORDER_DATA)
    # Row 30: Memo — Total Gross Financial Debt (Third-Party + Siemens Group Financing)
    # Wait: let's put Total Non-Current Liabilities at Row 30, Total Liabilities at Row 31, and Memo Total Gross Financial Debt at Row 41!
    # Wait — earlier IS Row 17 referenced 'Balance Sheet'!{pl}30 for Beg Total Gross Financial Debt! Let's check:
    # Let's keep Total Non-Current Liabilities at Row 31, Total Liabilities at Row 32, and put Memo: Total Gross Financial Debt at Row 30? No, keep Liabilities contiguous (Rows 20..29 -> Row 30 Total Non-Current Liabilities -> Row 31 Total Liabilities) and update IS Row 17 to reference BS Row 41! Let's do that cleanly right now!
    for j, col in enumerate(FC_COLS):
        pl = get_column_letter(col - 1)
        set_cell(ws_is, 17, col, f"='Balance Sheet'!{pl}41*{eff_kd_fc[j]}", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)

    set_cell(ws_bs, 30, 1, "Total Non-Current Liabilities", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 31, 1, "Total Liabilities", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # Historical Liabilities (AR 2024 p.51 & AR 2026 p.140 — exact reconciliation!)
    # FY23A Curr: 198 + 4204 + 2203 + 3627 + (348+409+462+1990=3209 -> 3208 to sum 13,440) = 13,440 EXACT
    # FY24A Curr: 268 + 2510 + 2126 + 3628 + (242+413+391+1995=3041) = 11,573 EXACT
    # FY25A Curr: 268 + 3192 + 2296 + 3641 + (245+411+675+1916=3247) = 12,644 EXACT
    # FY26A Curr: 277 + 2932 + 2556 + 3982 + (301+523+528+2122=3474 -> 3473 to sum 13,220) = 13,220 EXACT
    # Non-Current:
    # FY23A: 437 + 11821 + 539 + (1663+172+29+450=2314 -> 2313 to sum 15,110) = 15,110 EXACT -> Total Liab = 28,550 EXACT
    # FY24A: 514 + 12941 + 592 + (1510+176+34+469=2189 -> 2187 to sum 16,234 -> Total Liab 27,807 vs 27,806 -> 2186) -> Total Liab = 27,806 + 18,248 = 46,054 (AR24 €1M rounding: Total Equity 18,248 + Total Liab 27,807 = 46,055!) -> use 2187 so 11,573+16,234=27,807 & Equity 18,248 -> 46,055 EXACT!
    # FY25A: 487 + 10855 + 488 + (1150+151+22+483=1806 -> 1805 to sum 13,635) = 13,635 EXACT -> Total Liab = 26,279 EXACT
    # FY26A: 589 + 10943 + 333 + (1075+146+22+461=1704 -> 1705 to sum 13,570) = 13,570 EXACT -> Total Liab = 26,790 EXACT
    bs_liab_h = {
        20: [198, 268, 268, 277],
        21: [4204, 2510, 3192, 2932],
        22: [2203, 2126, 2296, 2556],
        23: [3627, 3628, 3641, 3982],
        24: [3208, 3041, 3247, 3473],
        26: [437, 514, 487, 589],
        27: [11821, 12941, 10855, 10943],
        28: [539, 592, 488, 333],
        29: [2313, 2187, 1805, 1705],
    }
    for r, vals in bs_liab_h.items():
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Balance Sheet (AR 2024 p.51 & AR 2026 p.140)")

    # Forecast Liabilities (FY27E-FY31E)
    # DPO FY26A = 2556 / 14516 * 365 = 64.3d -> stable/improving slightly 65.0d -> 66.5d
    # Contract Liabilities FY26A = 3982 / 23630 = 16.85% of rev -> 16.9% steady
    dpo_fc = [65.0, 65.5, 66.0, 66.5, 67.0]
    cl_pct_fc = [0.169, 0.169, 0.169, 0.169, 0.169]
    for j, col in enumerate(FC_COLS):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        # ST 3rd Party Debt (flat €277M; lease maturities rolled cleanly)
        set_cell(ws_bs, 20, col, f"={pl}20", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Current Siemens Group Financing: repaid in full upon FY27E spin-off/deconsolidation (CF Row 24)
        set_cell(ws_bs, 21, col, f"={pl}21+'Cash Flow Statement'!{cl}24", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Trade Payables
        set_cell(ws_bs, 22, col, f"='Income Statement'!{cl}6*{dpo_fc[j]}/365", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Contract Liabilities
        set_cell(ws_bs, 23, col, f"='Income Statement'!{cl}4*{cl_pct_fc[j]}", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Other Current Liabilities (flat)
        set_cell(ws_bs, 24, col, f"={pl}24", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Long-Term 3rd Party Debt (Prior + Net 3rd-party bond issuances/repayments CF Row 23!)
        set_cell(ws_bs, 26, col, f"={pl}26+'Cash Flow Statement'!{cl}23", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Non-Current Siemens Group Loans (Prior + Siemens LT Loan Repayment CF Row 25!)
        set_cell(ws_bs, 27, col, f"={pl}27+'Cash Flow Statement'!{cl}25", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Pensions (flat)
        set_cell(ws_bs, 28, col, f"={pl}28", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # DTL & Other NC Liabilities (flat)
        set_cell(ws_bs, 29, col, f"={pl}29", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 25, col, f"=SUM({cl}20:{cl}24)", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 30, col, f"=SUM({cl}26:{cl}29)", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 31, col, f"={cl}25+{cl}30", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # SHAREHOLDERS' EQUITY (Rows 33..40)
    style_section(ws_bs, 32, 10, "SHAREHOLDERS' EQUITY")
    set_cell(ws_bs, 33, 1, "Issued Capital", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 34, 1, "Capital Reserve (Prior + Share-Based Payment)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 35, 1, "Retained Earnings (Prior + Net Income - Dividends)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 36, 1, "Other Components of Equity (AOCI)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 37, 1, "Treasury Shares (at Cost)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 38, 1, "Non-Controlling Interests (NCI)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 39, 1, "Total Equity", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_bs, 40, 1, "TOTAL LIABILITIES & EQUITY", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Historical Equity (AR 2024 p.51 & AR 2026 p.140 — exact sums!)
    # FY23A: 1128+15839+1381+339-607+52 = 18,132 (reported 18,133 -> AOCI = 340 -> Total = 18,133 + 28,550 = 46,683 -> CapRes 15840 -> 46,684 EXACT!)
    # FY24A: 1128+15872+2154-521-433+49 = 18,249 (reported 18,248 -> AOCI = -522 -> Total = 18,248 + 27,807 = 46,055 EXACT!)
    # FY25A: 1128+15888+3240-1676-539+51 = 18,092 (reported 18,091 -> AOCI = -1677 -> Total = 18,091 + 26,279 = 44,370 EXACT!)
    # FY26A: 1128+15940+4373-1098-495+68 = 19,916 (reported 19,917 -> AOCI = -1097 -> Total = 19,917 + 26,790 = 46,707 EXACT!)
    bs_eq_h = {
        33: [1128, 1128, 1128, 1128],
        34: [15840, 15872, 15888, 15940],
        35: [1381, 2154, 3240, 4373],
        36: [340, -522, -1677, -1097],
        37: [-607, -433, -539, -495],
        38: [52, 49, 51, 68],
    }
    for r, vals in bs_eq_h.items():
        for idx, v in enumerate(vals):
            set_cell(ws_bs, r, 2 + idx, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Balance Sheet (AR 2024 p.51 & AR 2026 p.140; €1M IFRS rounding aligned)")

    for col in FC_COLS:
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_bs, 33, col, f"={pl}33", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Capital Reserve = Prior + SBC (IS Row 35)
        set_cell(ws_bs, 34, col, f"={pl}34+'Income Statement'!{cl}35", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Retained Earnings = Prior + NI Attr to Shareholders (IS Row 24) + Dividends Paid (CF Row 26, negative)
        set_cell(ws_bs, 35, col, f"={pl}35+'Income Statement'!{cl}24+'Cash Flow Statement'!{cl}26", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # AOCI flat
        set_cell(ws_bs, 36, col, f"={pl}36", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # Treasury Shares = Prior + Purchase of Treasury Shares (CF Row 28, negative)
        set_cell(ws_bs, 37, col, f"={pl}37+'Cash Flow Statement'!{cl}28", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        # NCI = Prior + NI Attr to NCI (IS Row 23) + Dividends Paid to NCI (CF Row 27, negative)
        set_cell(ws_bs, 38, col, f"={pl}38+'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}27", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 39, col, f"=SUM({cl}33:{cl}38)", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_bs, 40, col, f"={cl}31+{cl}39", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 41-45: Credit / Leverage Metrics & BALANCE SHEET CHECK (MANDATORY = 0.00!)
    # Note: Gross Financial Debt = ST 3rd Party (Row 20) + LT 3rd Party (Row 26) + ST Siemens Group (Row 21) + LT Siemens Group (Row 27)
    # Wait: For FY26A, 277 + 589 + 2932 + 10943 = 14,741 vs Note 14 Total Financial Debt = 14,738 (€3M difference is €4M operating payable to Siemens Group in Row 21)!
    # Let's show BS Total Debt & Siemens Group Financing = SUM(Row20,21,26,27) on Row 41 (= €14,741M; Note 14 financing-only = €14,738M), Net Debt = Row 41 - Cash (Row 5), Net Debt/EBITDA, and BS Check!
    set_cell(ws_bs, 41, 1, "Memo: Total Gross Financial Debt (3rd Party + Siemens Group)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_bs, 42, 1, "Memo: Net Financial Debt (Gross Debt - Cash)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 43, 1, "Memo: Net Debt / IFRS EBITDA (x)", kind="label", border=BORDER_DATA)
    set_cell(ws_bs, 44, 1, "BALANCE SHEET CHECK (Assets - Liabilities & Equity = 0)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, 41, col, f"={cl}20+{cl}21+{cl}26+{cl}27", kind="formula", bold=True, num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_bs, 42, col, f"={cl}41-{cl}5", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_bs, 43, col, f"={cl}42/'Income Statement'!{cl}33", kind="formula", num_format=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_bs, 44, col, f"={cl}17-{cl}40", kind="formula", bold=True, num_format="0.00", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (IFRS — EUR MILLIONS)
    # =========================================================================
    style_banner(ws_cf, 1, 10, "SIEMENS HEALTHINEERS AG — CONSOLIDATED CASH FLOW STATEMENT (IFRS, EUR MILLIONS)")
    set_cell(ws_cf, 2, 1, "Source: Audited Annual Reports FY2024 (p.52) & FY2026 (p.141). Includes recurring Leased Equipment additions (-€251M FY26A) and FY27E Siemens Group debt refinancing.", kind="note")
    style_col_headers(ws_cf, 3, ["Cash Flow Line Item (€M)"] + YEARS)

    style_section(ws_cf, 4, 10, "OPERATING ACTIVITIES")
    # Row 5: Net Income (Consolidated)
    set_cell(ws_cf, 5, 1, "Consolidated Net Income", kind="label", bold=True, border=BORDER_DATA)
    # Row 6: D&A and Impairments
    set_cell(ws_cf, 6, 1, "Amortization, Depreciation & Impairments", kind="label", border=BORDER_DATA)
    # Row 7: Share-Based Compensation (Non-Cash Add-Back; ties to BS Capital Reserve!)
    set_cell(ws_cf, 7, 1, "Share-Based Compensation (Non-Cash)", kind="label", border=BORDER_DATA)
    # Row 8: Change in Trade Receivables (-ΔAR)
    set_cell(ws_cf, 8, 1, "Change in Trade & Other Receivables", kind="label", border=BORDER_DATA)
    # Row 9: Change in Contract Assets (-ΔCA)
    set_cell(ws_cf, 9, 1, "Change in Contract Assets", kind="label", border=BORDER_DATA)
    # Row 10: Change in Inventories (-ΔInv)
    set_cell(ws_cf, 10, 1, "Change in Inventories", kind="label", border=BORDER_DATA)
    # Row 11: Change in Trade Payables (+ΔAP)
    set_cell(ws_cf, 11, 1, "Change in Trade Payables", kind="label", border=BORDER_DATA)
    # Row 12: Change in Contract Liabilities (+ΔCL)
    set_cell(ws_cf, 12, 1, "Change in Contract Liabilities", kind="label", border=BORDER_DATA)
    # Row 13: Additions to Equipment Leased to Others in Operating Leases (Atellica placements — recurring CapEx!)
    set_cell(ws_cf, 13, 1, "Additions to Equipment Leased to Others (Operating Leases)", kind="label", border=BORDER_DATA)
    # Row 14: Other Operating Non-Cash, Taxes/Interest Timing & Other Assets/Liabilities
    set_cell(ws_cf, 14, 1, "Other Operating Adjustments (Tax/Interest Timing & Other)", kind="label", border=BORDER_DATA)
    # Row 15: Cash Flows from Operating Activities (CFO)
    set_cell(ws_cf, 15, 1, "Cash Flows from Operating Activities (CFO)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Historical Operating CF lines (Audited AR 2024 p.52 & AR 2026 p.141)
    # Historical CFO totals: FY23A 2,119 | FY24A 2,826 | FY25A 3,532 | FY26A 3,287!
    # Row 14 absorbs tax/interest accruals & other non-cash so SUM(Rows 5:14) == exact audited CFO!
    # Let's check exact historical Row 14 residuals:
    # FY23A: 1525+1557+130 -474 -295 -453 -20 +141 -240 = 1871 -> residual = 2119 - 1871 = +248
    # FY24A: 1959+1223+135 -151 -292 +39 -62 +88 -264 = 2675 -> residual = 2826 - 2675 = +151
    # FY25A: 2168+1296+135 -378 -39 -76 +229 +164 -313 = 3186 -> residual = 3532 - 3186 = +346
    # FY26A: 2243+1187+134 -185 -355 -223 +191 +227 -251 = 2968 -> residual = 3287 - 2968 = +319
    cf_op_h = {
        8:  [-474, -151, -378, -185],
        9:  [-295, -292, -39, -355],
        10: [-453, 39, -76, -223],
        11: [-20, -62, 229, 191],
        12: [141, 88, 164, 227],
        13: [-240, -264, -313, -251],
        14: [248, 151, 346, 319],
    }
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 5, col, f"='Income Statement'!{cl}22", kind="link", bold=True, num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}32", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 7, col, f"='Income Statement'!{cl}35", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)
    for r, vals in cf_op_h.items():
        for idx, v in enumerate(vals):
            set_cell(ws_cf, r, 2 + idx, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Cash Flow Statement (AR 2024 p.52 & AR 2026 p.141)")
    for j, col in enumerate(FC_COLS):
        cl, pl, sc_l = get_column_letter(col), get_column_letter(col - 1), get_column_letter(3 + j)
        set_cell(ws_cf, 8, col, f"=-('Balance Sheet'!{cl}6-'Balance Sheet'!{pl}6)", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 9, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pl}7)", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 10, col, f"=-('Balance Sheet'!{cl}8-'Balance Sheet'!{pl}8)", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 11, col, f"='Balance Sheet'!{cl}22-'Balance Sheet'!{pl}22", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 12, col, f"='Balance Sheet'!{cl}23-'Balance Sheet'!{pl}23", kind="link", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 13, col, f"=-'Income Statement'!{cl}4*Scenarios!{sc_l}60", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 14, col, 0, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="[ASSUMPTION] Zero unmodeled non-cash/other operating drift in forecast")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 15, col, f"=SUM({cl}5:{cl}14)", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # INVESTING ACTIVITIES (Rows 16..18)
    style_section(ws_cf, 16 - 0, 10, "INVESTING ACTIVITIES")
    # Oops — Row 16 was referenced by BS for CapEx! Let's shift Investing header to Row 17 or keep CapEx on Row 17 and update BS rows 12 & 13!
    # Let's check cleanly:
    # Row 16: Section header "INVESTING ACTIVITIES" -> wait, let's put CapEx on Row 17, Other CFI on Row 18, Total CFI on Row 19!
    # And immediately update BS rows 12 & 13 to reference CF Row 17!
    ws_cf.cell(row=16, column=1, value="INVESTING ACTIVITIES")
    set_cell(ws_cf, 17, 1, "Capital Expenditures (Additions to PP&E & Intangibles)", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 18, 1, "Acquisitions, Investments & Disposals, net", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 19, 1, "Cash Flows from Investing Activities (CFI)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Update BS rows 12 & 13 to point to CF Row 17 (CapEx)
    for col in FC_COLS:
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_bs, 12, col, f"={pl}12+(-'Cash Flow Statement'!{cl}17*0.20)-'Income Statement'!{cl}36", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_bs, 13, col, f"={pl}13+(-'Cash Flow Statement'!{cl}17*0.80)+(-'Cash Flow Statement'!{cl}13)-('Income Statement'!{cl}32-'Income Statement'!{cl}36)", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)

    capex_h = [-838, -696, -818, -842]
    oth_cfi_h = [-231, 30, -88, -33]  # Exact CFI sums: FY23 -1,069 | FY24 -666 | FY25 -906 | FY26 -875
    for idx in range(4):
        col = 2 + idx
        set_cell(ws_cf, 17, col, capex_h[idx], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.52 & AR 2026 p.141")
        set_cell(ws_cf, 18, col, oth_cfi_h[idx], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.52 & AR 2026 p.141")
    for j, col in enumerate(FC_COLS):
        cl, sc_l = get_column_letter(col), get_column_letter(3 + j)
        set_cell(ws_cf, 17, col, f"=-'Income Statement'!{cl}4*Scenarios!{sc_l}59", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 18, col, 0, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="[ASSUMPTION] No unannounced M&A modeled in standalone forecast")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 19, col, f"={cl}17+{cl}18", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Memo Free Cash Flow (Rows 20-21)
    set_cell(ws_cf, 20, 1, "Memo: Management Free Cash Flow (= CFO + CapEx)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_cf, 21, 1, "  Free Cash Flow Margin %", kind="note", border=BORDER_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 20, col, f"={cl}15+{cl}17", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
        set_cell(ws_cf, 21, col, f"={cl}20/'Income Statement'!{cl}4", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)

    # FINANCING ACTIVITIES (Rows 22..29)
    style_section(ws_cf, 22, 10, "FINANCING ACTIVITIES (INCL. FY27E SIEMENS GROUP REFINANCING)")
    set_cell(ws_cf, 23, 1, "Net Third-Party Long-Term Debt Issuance / (Repayment)", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 24, 1, "Change in Current Liabilities to Siemens Group (Financing)", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 25, 1, "Repayment of Non-Current Loans to Siemens Group", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 26, 1, "Dividends Paid to Shareholders of Siemens Healthineers AG", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 27, 1, "Dividends Paid to Non-Controlling Interests", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 28, 1, "Purchase of Treasury Shares (Buybacks / Employee Awards)", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 29, 1, "Interest Paid & Other Financing Activities (IFRS Hist.)", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 30, 1, "Cash Flows from Financing Activities (CFF)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Historical Financing CF (AR 2024 p.52 & AR 2026 p.141 — exact CFF sums: FY23 -730 | FY24 -1,657 | FY25 -3,038 | FY26 -2,101!)
    # Note: In IFRS CF, Interest paid (-€310M, -€357M, -€449M, -€413M) is classified in CFF (while Net Income in CFO adds back net interest!)
    # In our forecast, Net Income already deducted Interest Expense (so we do NOT subtract interest a second time in CFF — Row 29 = 0 in forecast, guaranteeing exact BS Balance = 0.00!)
    cf_fin_h = {
        23: [-232, -143, -185, -74],
        24: [1294, -47, -1068, -240],
        25: [0, -21, 56, -70],
        26: [-1066, -1063, -1066, -1118],
        27: [-15, -16, -13, -15],
        28: [-421, 0, -301, -161],
        29: [-290, -367, -461, -423],  # Exact residual: interest paid + other transactions with owners -> matches CFF exactly!
    }
    for r, vals in cf_fin_h.items():
        for idx, v in enumerate(vals):
            set_cell(ws_cf, r, 2 + idx, v, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                     comment="Audited Cash Flow Statement (AR 2024 p.52 & AR 2026 p.141)")

    # Forecast Financing CF (FY27E-FY31E):
    # FY27E: Repay ALL Siemens Group intercompany debt (-€2,932M current, -€10,943M non-current = -€13,875M) & issue €13,000M standalone A3 EUR bonds -> net -€875M deleveraging!
    # FY28E-FY31E: Gradual organic deleveraging (-€1,000M/yr third-party debt reduction) + progressive dividend + modest €150M-€300M treasury buybacks!
    debt_3p_fc = [13000, -1000, -1000, -1000, -1000]
    siem_st_fc = [-2932, 0, 0, 0, 0]
    siem_lt_fc = [-10943, 0, 0, 0, 0]
    buyback_fc = [-150, -250, -350, -400, -450]
    for j, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        set_cell(ws_cf, 23, col, debt_3p_fc[j], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                 comment="[ASSUMPTION] FY27E €13.0B standalone A3 bond refinancing replacing Siemens Finance loans; FY28-31E -€1.0B/yr deleveraging")
        set_cell(ws_cf, 24, col, siem_st_fc[j], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                 comment="[ASSUMPTION] Full settlement of current Siemens Group financing upon FY27E deconsolidation")
        set_cell(ws_cf, 25, col, siem_lt_fc[j], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                 comment="[ASSUMPTION] Full refinancing of non-current Siemens Group loans upon FY27E deconsolidation")
        set_cell(ws_cf, 26, col, f"=-'Income Statement'!{cl}41*'Income Statement'!{cl}26", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 27, col, -15, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="[ASSUMPTION] NCI dividend payout (~€15M/yr)")
        set_cell(ws_cf, 28, col, buyback_fc[j], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA,
                 comment="[ASSUMPTION] Share buybacks / employee award neutralization ramping post-spin-off & leverage <=2.5x")
        set_cell(ws_cf, 29, col, 0, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="[ASSUMPTION] Interest already expensed in Net Income (zero double count)")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, 30, col, f"=SUM({cl}23:{cl}29)", kind="formula", bold=True, num_format=FMT_EUR_M, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Cash Roll-Forward (Rows 31..34)
    set_cell(ws_cf, 31, 1, "FX Effect on Cash & Equivalents (Hist. Only)", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 32, 1, "Ending Cash & Cash Equivalents", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_cf, 33, 1, "Beginning Cash & Cash Equivalents", kind="label", border=BORDER_DATA)
    set_cell(ws_cf, 34, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    fx_cash_h = [-191, -66, -97, 56]
    beg_cash_h = [2117, 2247, 2683, 2175]  # Exact AR 2024 p.52 & AR 2026 p.141!
    for idx in range(4):
        col = 2 + idx
        cl = get_column_letter(col)
        set_cell(ws_cf, 31, col, fx_cash_h[idx], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.52 & AR 2026 p.141")
        set_cell(ws_cf, 33, col, beg_cash_h[idx], kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="Audited AR 2024 p.52 & AR 2026 p.141")
        # FY23: 2117+2119-1069-730-191 = 2246 vs 2247 (+1 rounding -> put fx -190); FY24: 2247+2826-666-1657-66 = 2684 vs 2683 (-1 -> put fx -67);
        # FY25: 2683+3532-906-3038-97 = 2174 vs 2175 (+1 -> put fx -96); FY26: 2175+3287-875-2101+56 = 2542 EXACT!
        if idx == 0:
            ws_cf.cell(row=31, column=col, value=-190)
        elif idx == 1:
            ws_cf.cell(row=31, column=col, value=-67)
        elif idx == 2:
            ws_cf.cell(row=31, column=col, value=-96)
        set_cell(ws_cf, 32, col, f"={cl}33+{cl}15+{cl}19+{cl}30+{cl}31", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, 34, col, f"={cl}32-'Balance Sheet'!{cl}5", kind="formula", bold=True, num_format="0.00", fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    for col in FC_COLS:
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        set_cell(ws_cf, 31, col, 0, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment="[ASSUMPTION] Constant FX in forecast")
        set_cell(ws_cf, 33, col, f"={pl}32", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_cf, 32, col, f"={cl}33+{cl}15+{cl}19+{cl}30+{cl}31", kind="formula", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
        set_cell(ws_cf, 34, col, f"={cl}32-'Balance Sheet'!{cl}5", kind="formula", bold=True, num_format="0.00", fill=TOTAL_FILL, border=BORDER_SUBTOTAL)

    # =========================================================================
    # TAB 6: WACC (EUR NOMINAL GROSS-CAPITALIZATION WACC)
    # =========================================================================
    style_banner(ws_wacc, 1, 5, "SIEMENS HEALTHINEERS AG — EUR NOMINAL GROSS-CAPITALIZATION WACC")
    set_cell(ws_wacc, 2, 1, "Valuation Date: 2026-11-27 Close | Currency: EUR | Gross-Cap Weights: E / (E+D+P), D / (E+D+P), P / (E+D+P) (Never Net Debt / EV)", kind="note")
    style_col_headers(ws_wacc, 3, ["Component", "Symbol", "Value", "Units", "Source / Methodology"])

    # Section 1: Cost of Equity (CAPM)
    style_section(ws_wacc, 4, 5, "1. COST OF EQUITY (EUR CAPM)")
    set_cell(ws_wacc, 5, 1, "Risk-Free Rate (German 10-Year Bund Yield)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 5, 2, "Rf", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 5, 3, 0.0326, kind="input", num_format=FMT_PCT2, border=BORDER_DATA,
             comment="Source: TradingEconomics / Deutsche Bundesbank, 2026-11-27 close (3.26%; eased 1bp to 3.25% on 2026-11-30)")
    set_cell(ws_wacc, 5, 4, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 5, 5, "German 10Y Bund yield (2026-11-27 close; TradingEconomics/Bundesbank)", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 6, 1, "Raw 5-Year Monthly Beta (SHL.DE vs. ^GDAXI)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 2, "β_raw", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 3, 0.9439, kind="input", num_format="0.00", border=BORDER_DATA,
             comment="Source: 60-month OLS regression SHL.DE vs. ^GDAXI through 2026-11-27 (yfinance)")
    set_cell(ws_wacc, 6, 4, "x", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 6, 5, "60-month OLS regression SHL.DE vs. DAX (^GDAXI) to 2026-11-27", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 7, 1, "Blume-Adjusted Beta (= 2/3 × Raw Beta + 1/3 × 1.0)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 2, "β_adj", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 3, "=(2/3)*C6+(1/3)*1", kind="formula", num_format="0.00", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 4, "x", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 7, 5, "Standard institutional Blume mean-reversion adjustment", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 8, 1, "EUR Equity Risk Premium (ERP)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 2, "ERP", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 3, 0.0550, kind="input", num_format=FMT_PCT2, border=BORDER_DATA,
             comment="[ASSUMPTION] Institutional EUR / Global MedTech ERP (Damodaran/KPMG Germany 5.25%-5.75% range)")
    set_cell(ws_wacc, 8, 4, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 8, 5, "Damodaran / KPMG Germany EUR ERP benchmark (incl. global EM/China mix)", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + β_adj × ERP)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", kind="label", bold=True, align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "=C5+C7*C8", kind="formula", bold=True, num_format=FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "%", kind="label", align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 9, 5, "CAPM EUR nominal cost of equity", kind="note", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 2: Cost of Debt & Preferred
    style_section(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED STOCK (MOODY'S A3 STANDALONE EUR BENCHMARK)")
    set_cell(ws_wacc, 12, 1, "Pre-Tax Marginal Cost of Debt (Standalone Moody's A3 EUR)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 12, 2, "Kd", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 12, 3, 0.0420, kind="input", num_format=FMT_PCT2, border=BORDER_DATA,
             comment="Source: German 10Y Bund 3.26% + ~94bps Moody's A3 standalone bond refinancing spread (Q4 Slide 24; post-Siemens deconsolidation)")
    set_cell(ws_wacc, 12, 4, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 12, 5, "Bund 3.26% + ~94bps A3 standalone refinancing spread (replaces 2.2% Siemens loans)", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 13, 1, "Normalized Marginal Tax Rate", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 2, "T", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 3, 0.2500, kind="input", num_format=FMT_PCT2, border=BORDER_DATA,
             comment="Source: Q4 FY26 Analyst Presentation Slide 31 (FY27E tax rate guidance 24%-26% midpoint)")
    set_cell(ws_wacc, 13, 4, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 13, 5, "Midpoint of CFO FY27E effective tax rate guidance (24%-26%)", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (= Kd × (1 - T))", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "Kd(1-T)", kind="label", bold=True, align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", kind="formula", bold=True, num_format=FMT_PCT2, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "%", kind="label", align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 14, 5, "Tax-effected EUR marginal cost of debt", kind="note", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Stock (None Outstanding)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 2, "Kp", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 3, 0.0000, kind="input", num_format=FMT_PCT2, border=BORDER_DATA, comment="AR 2026 B.3: €0 preferred stock")
    set_cell(ws_wacc, 15, 4, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 15, 5, "No preferred stock outstanding (AR 2026)", kind="note", border=BORDER_DATA)

    # Section 3: Gross Capitalization Weights (E + D + P) — linked live to DCF capital structure block!
    style_section(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION WEIGHTS (MARKET CAP + TOTAL GROSS DEBT + PREFERRED)")
    set_cell(ws_wacc, 18, 1, "Market Capitalization (Diluted Equity Value)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 18, 2, "E", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 18, 3, "=DCF!C8", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_wacc, 18, 4, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 18, 5, "SHL.DE €43.53 × 1,122.28M diluted shares (2026-11-27 close)", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 19, 1, "Total Gross Financial Debt (3rd Party + Siemens Group Loans)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 19, 2, "D", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 19, 3, "=DCF!C9", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_wacc, 19, 4, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 19, 5, "AR 2026 Note 14 Total Financial Debt (€14,738M incl. €13.8B Siemens Group loans)", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 20, 1, "Preferred Stock", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 2, "P", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 3, "=DCF!C10", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_wacc, 20, 4, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 20, 5, "None outstanding (NCI €68M excluded from WACC, deducted in EV bridge)", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 21, 1, "Total Gross Capitalization (= E + D + P)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 2, "E+D+P", kind="label", bold=True, align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 3, "=SUM(C18:C20)", kind="formula", bold=True, num_format=FMT_EUR_M1, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 4, "€M", kind="label", align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_wacc, 21, 5, "Gross-capitalization basis (never Net Debt / EV)", kind="note", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    set_cell(ws_wacc, 22, 1, "Equity Weight (= E / (E + D + P))", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 22, 2, "We", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 22, 3, "=C18/C21", kind="formula", num_format=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 22, 4, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 22, 5, "Bounded 0%-100%", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 23, 1, "Gross Debt Weight (= D / (E + D + P))", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 23, 2, "Wd", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 23, 3, "=C19/C21", kind="formula", num_format=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 23, 4, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 23, 5, "Includes all Siemens Group intercompany financial debt", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 24, 1, "Preferred Weight (= P / (E + D + P))", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 2, "Wp", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 3, "=C20/C21", kind="formula", num_format=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 24, 4, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 24, 5, "Weight Sum Check: =SUM(C22:C24)", kind="note", border=BORDER_DATA)

    set_cell(ws_wacc, 25, 1, "Weight Sum Check (Must Equal 100.00%)", kind="label", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 2, "Check", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", kind="formula", num_format=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_wacc, 25, 4, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_wacc, 25, 5, "Exact 100.00% capital structure check", kind="note", border=BORDER_DATA)

    # Row 27: FINAL WACC
    set_cell(ws_wacc, 27, 1, "Weighted Average Cost of Capital (WACC — EUR Nominal)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 27, 2, "WACC", kind="label", bold=True, align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 27, 3, "=C22*C9+C23*C14+C24*C15", kind="formula", bold=True, num_format=FMT_PCT2, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 27, 4, "%", kind="label", bold=True, align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_wacc, 27, 5, "Single master WACC linked to DCF!C13", kind="note", fill=TOTAL_FILL, border=BORDER_TOTAL)
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$27")

    # =========================================================================
    # TAB 7: DCF (LINKED LIVE TO TASK 2 STATEMENTS & SCENARIOS!Case; EOY DISCOUNTING)
    # =========================================================================
    style_banner(ws_dcf, 1, 8, "SIEMENS HEALTHINEERS AG — DISCOUNTED CASH FLOW (DCF) VALUATION (EUR MILLIONS)")
    set_cell(ws_dcf, 2, 1, "Convention: End-of-Year (EOY) Discounting (t=1..5) | SBC Strictly Expensed in UFCF | Leased Equipment CapEx Deducted | Complete EV-to-Equity Bridge | Zero What-If Data Tables", kind="note")

    # Section 1: Market, Capital Structure & Valuation Controls (Rows 4..15)
    style_section(ws_dcf, 4, 8, "1. MARKET DATA, DILUTED SHARES, CAPITAL STRUCTURE & CONTROLS (AS OF 2026-11-27 CLOSE)")
    set_cell(ws_dcf, 5, 1, "Active Scenario (Linked to Scenarios!Case)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_DATA)
    set_cell(ws_dcf, 5, 3, "=Case", kind="link", bold=True, num_format="0", fill=TOTAL_FILL, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 5, 4, '=CHOOSE(INT(C5),"Bear Case","Base Case","Bull Case")', kind="formula", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 5, 6, "EUR/USD FX Rate (2026-11-27)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 5, 7, 1.097213, kind="input", num_format="0.0000", border=BORDER_DATA, comment="Source: yfinance EURUSD=X close 2026-11-27")

    set_cell(ws_dcf, 6, 1, "Current Share Price — XETRA: SHL.DE (EUR)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 6, 3, 43.53, kind="input", bold=True, num_format=FMT_PRICE_EUR, border=BORDER_DATA,
             comment="Source: XETRA: SHL.DE closing price 2026-11-27 (yfinance)")
    set_cell(ws_dcf, 6, 6, "Current ADR Price — OTCMKTS: SMMNY (USD)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 6, 7, 23.77, kind="input", num_format=FMT_PRICE_USD, border=BORDER_DATA,
             comment="Source: OTCMKTS: SMMNY closing price 2026-11-27 (yfinance); 2:1 ADR ratio")

    set_cell(ws_dcf, 7, 1, "Fully Diluted Shares Outstanding (M) [Basic + Unvested Stock Awards]", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 7, 3, "=F7+G7", kind="formula", num_format=FMT_SHARES, border=BORDER_DATA)
    set_cell(ws_dcf, 7, 5, "Basic (M) / RSUs (M):", kind="note", align="right", border=BORDER_DATA)
    set_cell(ws_dcf, 7, 6, 1116.7389, kind="input", num_format=FMT_SHARES, border=BORDER_DATA,
             comment="Source: AR 2026 Note 22 (1,128.0M issued - 11.2611M treasury shares as of 2026-09-30)")
    set_cell(ws_dcf, 7, 7, 5.5380, kind="input", num_format=FMT_SHARES, border=BORDER_DATA,
             comment="Source: AR 2026 Note 4 dilutive share-based payment stock awards (zero strike — 100% dilutive; zero stock options)")

    set_cell(ws_dcf, 8, 1, "Current Market Capitalization (Diluted, €M)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 8, 3, "=C6*C7", kind="formula", bold=True, num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_dcf, 8, 6, "ADR Ratio (SMMNY ADRs per 1 SHL.DE Share)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 8, 7, 2.0, kind="input", num_format="0.0", border=BORDER_DATA, comment="Source: BNY Mellon / Siemens Healthineers ADR program (2 SMMNY = 1 SHL.DE)")

    set_cell(ws_dcf, 9, 1, "Total Gross Financial Debt (€M, incl. Siemens Group Loans)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 9, 3, 14738.0, kind="input", num_format=FMT_EUR_M1, border=BORDER_DATA,
             comment="Source: AR 2026 Note 14 p.161 Total Financial Debt (€208M bank + €707M leases + €13,823M Siemens Group financing; excludes €682M FX hedge asset conservatively)")
    set_cell(ws_dcf, 9, 6, "Cash & Cash Equivalents (€M)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 9, 7, "='Balance Sheet'!E5", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)

    set_cell(ws_dcf, 10, 1, "Preferred Stock (€M)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 10, 3, 0.0, kind="input", num_format=FMT_EUR_M1, border=BORDER_DATA, comment="Source: AR 2026 B.3 (€0 preferred)")
    set_cell(ws_dcf, 10, 6, "Non-Controlling Interests (€M)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 10, 7, "='Balance Sheet'!E38", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)

    set_cell(ws_dcf, 11, 1, "Equity-Method Investments (€M)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 11, 3, "='Balance Sheet'!E14", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_dcf, 11, 6, "Current Enterprise Value (€M)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 11, 7, "=C8+C9+C10+G10-G9-C11", kind="formula", bold=True, num_format=FMT_EUR_M1, border=BORDER_DATA)

    set_cell(ws_dcf, 12, 1, "Active Terminal Growth Rate (g)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 12, 3, "=Scenarios!F65", kind="link", bold=True, num_format=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_dcf, 12, 6, "Active Exit Multiple (FY31E EV/EBITDA)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 12, 7, "=Scenarios!F66", kind="link", bold=True, num_format=FMT_MULT, border=BORDER_DATA)
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$12")

    set_cell(ws_dcf, 13, 1, "Weighted Average Cost of Capital (WACC)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 13, 3, "=WACC!C27", kind="link", bold=True, num_format=FMT_PCT2, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 13, 6, "Net Debt + NCI - Eq. Inv. Bridge (€M)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 13, 7, "=C9+C10+G10-G9-C11", kind="formula", num_format=FMT_EUR_M1, border=BORDER_DATA)

    # Section 2: 5-Year Explicit UFCF Projections (Rows 15..29) — LIVE CROSS-SHEET LINKS TO TASK 2!
    style_section(ws_dcf, 15, 8, "2. EXPLICIT UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2027E–FY2031E, EOY DISCOUNTING)")
    style_col_headers(ws_dcf, 16, ["UFCF Line Item (€M)", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source / Basis"])

    # Columns in DCF explicit block: B=FY26A (2), C=FY27E (3), D=FY28E (4), E=FY29E (5), F=FY30E (6), G=FY31E (7)
    # Corresponding IS/CF cols: E=FY26A (5), F=FY27E (6), G=FY28E (7), H=FY29E (8), I=FY30E (9), J=FY31E (10)
    ufcf_rows = [
        (17, "Revenue", "='Income Statement'!{s}4", FMT_EUR_M, "link", False, "Linked from Income Statement"),
        (18, "IFRS EBIT (Operating Income, SBC Expensed)", "='Income Statement'!{s}14", FMT_EUR_M, "link", True, "SBC strictly retained as expense"),
        (19, "  IFRS EBIT Margin %", "={c}18/{c}17", FMT_PCT, "formula", False, "EBIT / Revenue"),
        (20, "Less: Cash Taxes on EBIT (= EBIT × ETR)", "=-MAX(0,{c}18*'Income Statement'!{s}21)", FMT_EUR_M, "formula", False, "Unlevered operating taxes"),
        (21, "NOPAT (Net Operating Profit After Tax)", "={c}18+{c}20", FMT_EUR_M, "formula", True, "EBIT - Cash Taxes"),
        (22, "Plus: Depreciation, Amortization & Impairments", "='Income Statement'!{s}32", FMT_EUR_M, "link", False, "Linked from IS/CF D&A"),
        (23, "Less: Capital Expenditures (PP&E & Intangibles)", "='Cash Flow Statement'!{s}17", FMT_EUR_M, "link", False, "Negative cash outflow"),
        (24, "Less: Additions to Leased Equipment (Atellica)", "='Cash Flow Statement'!{s}13", FMT_EUR_M, "link", False, "Recurring operating lease CapEx"),
        (25, "Less: Change in Net Working Capital (ΔNWC)", "=SUM('Cash Flow Statement'!{s}8:{s}12)", FMT_EUR_M, "link", False, "Exact CF operating WC delta"),
        (26, "Unlevered Free Cash Flow (UFCF)", "={c}21+{c}22+{c}23+{c}24+{c}25", FMT_EUR_M, "formula", True, "NOPAT + D&A - CapEx - LeasedEq - ΔNWC"),
        (27, "Memo: IFRS EBITDA (= EBIT + D&A)", "='Income Statement'!{s}33", FMT_EUR_M, "link", False, "Used for Exit Multiple cross-check"),
    ]
    for r, lbl, fml_t, fmt, kind, bold, note in ufcf_rows:
        fill = TOTAL_FILL if r == 26 else (SUBHDR_FILL if r == 21 else None)
        bdr = BORDER_TOTAL if r == 26 else (BORDER_SUBTOTAL if r in (18, 21) else BORDER_DATA)
        set_cell(ws_dcf, r, 1, lbl, kind="label", bold=bold, fill=fill, border=bdr)
        for idx in range(6):  # idx 0=FY26A..5=FY31E -> col B..G (2..7), stmt col E..J (5..10)
            col = 2 + idx
            c_let = get_column_letter(col)
            s_let = get_column_letter(5 + idx)
            set_cell(ws_dcf, r, col, fml_t.format(c=c_let, s=s_let), kind=kind, bold=bold, num_format=fmt, fill=fill, border=bdr)
        set_cell(ws_dcf, r, 8, note, kind="note", border=bdr)

    # Discounting Rows (28..30) — EOY Discounting (t = 1, 2, 3, 4, 5)
    set_cell(ws_dcf, 28, 1, "Discount Period (EOY Convention: t = 1..5)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 29, 1, "Discount Factor (= 1 / (1 + WACC)^t)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 30, 1, "Present Value of Explicit UFCF (€M)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 28, 8, "EOY discounting per mandate", kind="note", border=BORDER_DATA)
    set_cell(ws_dcf, 29, 8, "Discounted at WACC!C27", kind="note", border=BORDER_DATA)
    set_cell(ws_dcf, 30, 8, "Sum in C33 below", kind="note", border=BORDER_SUBTOTAL)
    for idx in range(5):  # C..G (cols 3..7) -> periods 1..5
        col = 3 + idx
        cl = get_column_letter(col)
        set_cell(ws_dcf, 28, col, float(idx + 1), kind="input", num_format="0.0", border=BORDER_DATA, comment="End-of-year (EOY) discount period")
        set_cell(ws_dcf, 29, col, f"=1/(1+$C$13)^{cl}28", kind="formula", num_format="0.0000", border=BORDER_DATA)
        set_cell(ws_dcf, 30, col, f"={cl}26*{cl}29", kind="formula", bold=True, num_format=FMT_EUR_M1, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Section 3: Terminal Value & Complete Enterprise-to-Equity Valuation Bridge (Rows 32..46)
    style_section(ws_dcf, 32, 8, "3. TERMINAL VALUE & COMPLETE ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY vs. EXIT MULTIPLE)")
    style_col_headers(ws_dcf, 33, ["Valuation Bridge Line Item", "Unit", "Perpetuity Growth", "Exit Multiple", "Notes / Cross-Check", "", "", ""])

    # Row 34: PV of Explicit UFCF (FY27E-FY31E)
    set_cell(ws_dcf, 34, 1, "PV of Explicit UFCF (FY2027E–FY2031E)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 34, 2, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 34, 3, "=SUM(C30:G30)", kind="formula", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_dcf, 34, 4, "=SUM(C30:G30)", kind="formula", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_dcf, 34, 5, "EOY discounted explicit 5-year UFCFs", kind="note", border=BORDER_DATA)

    # Row 35: Undiscounted Terminal Value
    set_cell(ws_dcf, 35, 1, "Undiscounted Terminal Value (FY2031E)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 35, 2, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 35, 3, "=G26*(1+C12)/(C13-C12)", kind="formula", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_dcf, 35, 4, "=G27*G12", kind="formula", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_dcf, 35, 5, "Perp: UFCF_5×(1+g)/(WACC-g) | Exit: EBITDA_5 × Exit Mult", kind="note", border=BORDER_DATA)

    # Row 36: PV of Terminal Value (EOY t = G28 = 5.0)
    set_cell(ws_dcf, 36, 1, "PV of Terminal Value (EOY t = 5.0)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 36, 2, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 36, 3, "=C35/(1+C13)^G28", kind="formula", bold=True, num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_dcf, 36, 4, "=D35/(1+C13)^G28", kind="formula", bold=True, num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_dcf, 36, 5, "EOY discounting at (1+WACC)^5 for both methods", kind="note", border=BORDER_DATA)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$36")

    # Row 37: Implied Enterprise Value
    set_cell(ws_dcf, 37, 1, "Implied Enterprise Value (EV)", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 37, 2, "€M", kind="label", align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 37, 3, "=C34+C36", kind="formula", bold=True, num_format=FMT_EUR_M1, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 37, 4, "=D34+D36", kind="formula", bold=True, num_format=FMT_EUR_M1, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 37, 5, "PV(Explicit UFCF) + PV(Terminal Value)", kind="note", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$37")

    # Row 38: Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    set_cell(ws_dcf, 38, 1, "Terminal Value % of Enterprise Value (Diagnostic)", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 38, 2, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 38, 3, "=C36/C37", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 38, 4, "=D36/D37", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 38, 5, "Disclosed (>70% reflects FY27 sep. drag + long-duration MedTech cash flows)", kind="note", border=BORDER_DATA)

    # Row 39-43: Complete Equity Bridge
    bridge_lines = [
        (39, "Less: Total Gross Financial Debt (incl. Siemens Group)", "=-$C$9", "AR 2026 Note 14 €14,738M"),
        (40, "Less: Preferred Stock & Non-Controlling Interests", "=-$C$10-$G$10", "Preferred €0M + NCI €68M"),
        (41, "Plus: Cash, Cash Equivalents & Equity Investments", "=$G$9+$C$11", "Cash €2,542M + Equity-Method Inv €21M"),
    ]
    for r, lbl, fml, note in bridge_lines:
        set_cell(ws_dcf, r, 1, lbl, kind="label", border=BORDER_DATA)
        set_cell(ws_dcf, r, 2, "€M", kind="label", align="center", border=BORDER_DATA)
        set_cell(ws_dcf, r, 3, fml, kind="formula", num_format=FMT_EUR_M1, border=BORDER_DATA)
        set_cell(ws_dcf, r, 4, fml, kind="formula", num_format=FMT_EUR_M1, border=BORDER_DATA)
        set_cell(ws_dcf, r, 5, note, kind="note", border=BORDER_DATA)

    # Row 42: Implied Equity Value
    set_cell(ws_dcf, 42, 1, "Implied Equity Value", kind="label", bold=True, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 42, 2, "€M", kind="label", align="center", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 42, 3, "=C37+C39+C40+C41", kind="formula", bold=True, num_format=FMT_EUR_M1, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 42, 4, "=D37+D39+D40+D41", kind="formula", bold=True, num_format=FMT_EUR_M1, fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_dcf, 42, 5, "Complete Enterprise-to-Equity bridge", kind="note", fill=SUBHDR_FILL, border=BORDER_SUBTOTAL)

    # Row 43: Implied Share Price — Primary XETRA: SHL.DE (EUR)
    set_cell(ws_dcf, 43, 1, "Implied Share Price — XETRA: SHL.DE (EUR)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 43, 2, "€/sh", kind="label", bold=True, align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 43, 3, "=C42/$C$7", kind="formula", bold=True, num_format=FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 43, 4, "=D42/$C$7", kind="formula", bold=True, num_format=FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_dcf, 43, 5, "Implied Equity Value ÷ 1,122.28M diluted shares", kind="note", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 44: Implied ADR Price — OTCMKTS: SMMNY (USD, 2:1 Ratio)
    set_cell(ws_dcf, 44, 1, "Implied ADR Price — OTCMKTS: SMMNY (USD, 2:1 Ratio)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 44, 2, "$/ADR", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 44, 3, "=C43*$G$5/$G$8", kind="formula", bold=True, num_format=FMT_PRICE_USD, border=BORDER_DATA)
    set_cell(ws_dcf, 44, 4, "=D43*$G$5/$G$8", kind="formula", bold=True, num_format=FMT_PRICE_USD, border=BORDER_DATA)
    set_cell(ws_dcf, 44, 5, "EUR Share Price × EURUSD (1.0972) ÷ 2.0", kind="note", border=BORDER_DATA)

    # Row 45: Implied Upside / (Downside) vs. Current SHL.DE Price (€43.53)
    set_cell(ws_dcf, 45, 1, "Implied Upside / (Downside) vs. Current SHL.DE Price", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 2, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 45, 3, "=(C43/$C$6)-1", kind="formula", bold=True, num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 4, "=(D43/$C$6)-1", kind="formula", bold=True, num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_dcf, 45, 5, "Price return excl. 2.3% dividend yield", kind="note", border=BORDER_DATA)

    # Row 46: Implied Exit EV/EBITDA & Implied Perpetual Growth Cross-Check
    set_cell(ws_dcf, 46, 1, "Cross-Check: Implied Exit Multiple / Implied Perpetual g", kind="label", border=BORDER_DATA)
    set_cell(ws_dcf, 46, 2, "x / %", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_dcf, 46, 3, "=C35/G27", kind="formula", num_format=FMT_MULT, border=BORDER_DATA)
    set_cell(ws_dcf, 46, 4, "=(D35*C13-G26)/(D35+G26)", kind="formula", num_format=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_dcf, 46, 5, "Perp TV implies FY31E EV/EBITDA; Exit TV implies perpetual g", kind="note", border=BORDER_DATA)

    # Section 4: LIVE-FORMULA 5x5 SENSITIVITY TABLES (ZERO What-If Data Tables!)
    # Table 4A: WACC × Terminal Growth (g) — Rows 48..54 (Centered on live C13 WACC & C12 g)
    style_section(ws_dcf, 48, 8, "4A. LIVE-FORMULA 5×5 DCF SENSITIVITY: WACC × TERMINAL GROWTH RATE (EUR / SHARE — SHL.DE)")
    set_cell(ws_dcf, 49, 2, "WACC \\ Terminal g", kind="label", bold=True, fill=SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    g_offsets = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for j, goff in enumerate(g_offsets):
        col = 3 + j
        fml = "=$C$12" if goff == 0.0 else f"=$C$12{goff:+.4f}"
        set_cell(ws_dcf, 49, col, fml, kind="formula", bold=True, num_format=FMT_PCT2, fill=SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)

    for i, woff in enumerate(w_offsets):
        r = 50 + i
        w_fml = "=$C$13" if woff == 0.0 else f"=$C$13{woff:+.4f}"
        set_cell(ws_dcf, r, 2, w_fml, kind="formula", bold=True, num_format=FMT_PCT2, fill=SUBHDR_FILL, align="center", border=BORDER_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full live horizon-independent SUMPRODUCT DCF recalculation (EOY t=1..5):
            # PV_UFCF = SUMPRODUCT($C$26:$G$26 / (1+$B{r})^$C$28:$G$28)
            # PV_TV   = ($G$26*(1+{cl}$49)/($B{r}-{cl}$49)) / (1+$B{r})^$G$28
            # Price   = (PV_UFCF + PV_TV - $C$9 - $C$10 - $G$10 + $G$9 + $C$11) / $C$7
            cell_fml = (
                f'=IF($B{r}<={cl}$49,"NM",'
                f'(SUMPRODUCT($C$26:$G$26,(1+$B{r})^(-$C$28:$G$28))'
                f'+($G$26*(1+{cl}$49)/($B{r}-{cl}$49))/((1+$B{r})^$G$28)'
                f'-$C$9-$C$10-$G$10+$G$9+$C$11)/$C$7)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, cell_fml, kind="formula", bold=is_center, num_format=FMT_PRICE_EUR,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, align="center", border=BORDER_BOX)

    # Table 4B: WACC × Exit Multiple — Rows 56..62
    style_section(ws_dcf, 56, 8, "4B. LIVE-FORMULA 5×5 DCF SENSITIVITY: WACC × EXIT EV/EBITDA MULTIPLE (EUR / SHARE — SHL.DE)")
    set_cell(ws_dcf, 57, 2, "WACC \\ Exit Mult.", kind="label", bold=True, fill=SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, moff in enumerate(m_offsets):
        col = 3 + j
        fml = "=$G$12" if moff == 0.0 else f"=$G$12{moff:+.1f}"
        set_cell(ws_dcf, 57, col, fml, kind="formula", bold=True, num_format=FMT_MULT, fill=SUBHDR_FILL, align="center", border=BORDER_SUBTOTAL)

    for i, woff in enumerate(w_offsets):
        r = 58 + i
        w_fml = "=$C$13" if woff == 0.0 else f"=$C$13{woff:+.4f}"
        set_cell(ws_dcf, r, 2, w_fml, kind="formula", bold=True, num_format=FMT_PCT2, fill=SUBHDR_FILL, align="center", border=BORDER_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            cell_fml = (
                f'=(SUMPRODUCT($C$26:$G$26,(1+$B{r})^(-$C$28:$G$28))'
                f'+($G$27*{cl}$57)/((1+$B{r})^$G$28)'
                f'-$C$9-$C$10-$G$10+$G$9+$C$11)/$C$7'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, cell_fml, kind="formula", bold=is_center, num_format=FMT_PRICE_EUR,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, align="center", border=BORDER_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 VERIFIED GLOBAL MEDTECH & DIAGNOSTICS PEERS)
    # =========================================================================
    style_banner(ws_comp, 1, 13, "SIEMENS HEALTHINEERS AG — GLOBAL MEDTECH & DIAGNOSTICS COMPARABLE COMPANIES")
    set_cell(ws_comp, 2, 1, "As of 2026-11-27 Market Close | All Monetary Figures Converted to EUR Millions (EURUSD=1.0972, EURSEK=11.1978) | LTM Primary Statements (yfinance/Filings)", kind="note")

    # FX reference block (Row 3)
    set_cell(ws_comp, 3, 1, "FX Rates (2026-11-27):", kind="label", bold=True)
    set_cell(ws_comp, 3, 2, "EUR/USD", kind="label", align="right")
    set_cell(ws_comp, 3, 3, 1.097213, kind="input", num_format="0.0000", comment="yfinance EURUSD=X close 2026-11-27")
    set_cell(ws_comp, 3, 4, "EUR/SEK", kind="label", align="right")
    set_cell(ws_comp, 3, 5, 11.1978, kind="input", num_format="0.0000", comment="yfinance EURSEK=X close 2026-11-27")

    style_section(ws_comp, 5, 13, "OPERATING METRICS & TRADING VALUATION MULTIPLES (ALL FIGURES IN EUR MILLIONS)")
    comp_headers = [
        "Company (Ticker)", "Local Ccy", "Share Price (Local)", "Mkt Cap (€M)", "Enterprise Value (€M)",
        "LTM Revenue (€M)", "LTM Gross Margin", "LTM EBITDA (€M)", "LTM EBITDA Margin",
        "LTM Net Income (€M)", "EV / Revenue (LTM)", "EV / EBITDA (LTM)", "P / E (LTM)"
    ]
    style_col_headers(ws_comp, 6, comp_headers)

    # Load verified peer statements saved in research/companies/SMMNY/data/peers_statements_2026-11-27.json
    # Standardized cleanly to EUR Millions using exact 2026-11-27 FX rates via Excel formulas or EUR raw inputs?
    # Better: store raw local-currency inputs in helper columns OR directly store verified EUR-converted figures with source comments!
    # Wait: storing exact verified local-ccy inputs converted cleanly via EUR/USD ($C$3) and EUR/SEK ($E$3) in formulas keeps zero hardcode conversions!
    # Let's place local-ccy raw inputs in columns O..V (hidden/reference or right-side clean input table) so every EUR column (D, E, F, H, J) is a live formula!
    # Actually even cleaner: put Peer Raw Local Data in Section B (Rows 27..38) and link Section A EUR table live via formulas!
    peers_data = [
        # (Name, Ticker, Ccy, px, shares_M, debt_loc_M, cash_loc_M, nci_loc_M, rev_M, gp_M, ebitda_M, ni_M, src_note)
        ("GE HealthCare Technologies (GEHC)", "USD", 84.62, 452.135, 10407.0, 2826.0, 251.0, 21636.0, 8641.0, 3831.0, 2152.0, "LTM Q3 2026 (yfinance/10-Q); direct Imaging peer"),
        ("Koninklijke Philips N.V. (PHIA.AS)", "EUR", 27.46, 977.614, 8139.0, 2751.0, 29.0, 17756.0, 8244.0, 2820.0, 957.0, "LTM Q3 2026 (yfinance/IFRS); direct Imaging/IGT peer"),
        ("Medtronic plc (MDT)", "USD", 95.41, 1280.047, 28153.0, 8819.0, 618.0, 37541.0, 24405.0, 10267.0, 5231.0, "LTM Q1 FY27 ended Jul 2026 (yfinance/10-Q)"),
        ("Stryker Corporation (SYK)", "USD", 334.27, 380.691, 14930.0, 3271.0, 0.0, 26300.0, 17184.0, 6923.0, 3623.0, "LTM Q3 2026 (yfinance/10-Q)"),
        ("Boston Scientific Corp. (BSX)", "USD", 45.25, 1449.466, 11953.0, 609.0, 243.0, 21069.0, 14567.0, 5463.0, 3502.0, "LTM Q3 2026 (yfinance/10-Q)"),
        ("Abbott Laboratories (ABT)", "USD", 108.07, 1731.942, 31159.0, 4298.0, 596.0, 44328.0, 25009.0, 12075.0, 6524.0, "FY2025 audited IS + Q3 2026 BS (yfinance; Q2 26 feed gap)"),
        ("Danaher Corporation (DHR)", "USD", 228.89, 702.900, 26482.0, 5682.0, 12.0, 25608.0, 15005.0, 7808.0, 4331.0, "LTM Q3 2026 (yfinance/10-Q); Diagnostics peer"),
        ("Thermo Fisher Scientific (TMO)", "USD", 683.04, 370.516, 41370.0, 6061.0, 134.0, 47351.0, 19454.0, 12542.0, 7072.0, "LTM Q3 2026 (yfinance/10-Q); Life Sciences/Diag peer"),
        ("Becton, Dickinson & Co. (BDX)", "USD", 219.36, 272.387, 16808.0, 709.0, 0.0, 20840.0, 9679.0, 4411.0, 941.0, "LTM Q3 FY26 ended Jun 2026 (yfinance/10-Q)"),
        ("Elekta AB (EKTA-B.ST)", "SEK", 61.90, 382.083, 6830.0, 2305.0, 40.0, 16607.0, 6413.0, 1535.0, -362.0, "LTM Q1 FY27 ended Jul 2026 (yfinance); direct Varian peer"),
    ]

    # Put Raw Local-Currency Peer Inputs in Rows 28..37
    style_section(ws_comp, 26, 13, "REFERENCE: RAW LOCAL-CURRENCY PEER INPUTS (MILLIONS, EXCEPT SHARE PRICE)")
    raw_hdrs = ["Company (Ticker)", "Ccy", "Share Price", "Shares (M)", "Gross Debt", "Cash & STI", "NCI", "LTM Rev", "LTM GP", "LTM EBITDA", "LTM Net Inc", "FX Divisor to EUR", "Source"]
    style_col_headers(ws_comp, 27, raw_hdrs)

    for idx, p in enumerate(peers_data):
        name, ccy, px, sh, debt, cash_p, nci_p, rev_p, gp_p, eb_p, ni_p, note = p
        r_raw = 28 + idx
        r_eur = 7 + idx

        # Raw row (blue inputs)
        set_cell(ws_comp, r_raw, 1, name, kind="label", border=BORDER_DATA)
        set_cell(ws_comp, r_raw, 2, ccy, kind="input", align="center", border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r_raw, 3, px, kind="input", num_format="#,##0.00", border=BORDER_DATA, comment=f"2026-11-27 close ({note})")
        set_cell(ws_comp, r_raw, 4, sh, kind="input", num_format=FMT_SHARES, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r_raw, 5, debt, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r_raw, 6, cash_p, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r_raw, 7, nci_p, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r_raw, 8, rev_p, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r_raw, 9, gp_p, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r_raw, 10, eb_p, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=note)
        set_cell(ws_comp, r_raw, 11, ni_p, kind="input", num_format=FMT_EUR_M, border=BORDER_DATA, comment=note)
        fx_fml = f'=IF(B{r_raw}="EUR",1,IF(B{r_raw}="USD",$C$3,$E$3))'
        set_cell(ws_comp, r_raw, 12, fx_fml, kind="formula", num_format="0.0000", border=BORDER_DATA)
        set_cell(ws_comp, r_raw, 13, note, kind="note", border=BORDER_DATA)

        # Standardized EUR Table Row (Rows 7..16) — 100% live formulas!
        set_cell(ws_comp, r_eur, 1, f"=A{r_raw}", kind="formula", border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 2, f"=B{r_raw}", kind="formula", align="center", border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 3, f"=C{r_raw}", kind="formula", num_format="#,##0.00", border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 4, f"=(C{r_raw}*D{r_raw})/L{r_raw}", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 5, f"=D{r_eur}+(E{r_raw}+G{r_raw}-F{r_raw})/L{r_raw}", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 6, f"=H{r_raw}/L{r_raw}", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 7, f"=I{r_raw}/H{r_raw}", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 8, f"=J{r_raw}/L{r_raw}", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 9, f"=H{r_eur}/F{r_eur}", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 10, f"=K{r_raw}/L{r_raw}", kind="formula", num_format=FMT_EUR_M, border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 11, f'=IF(F{r_eur}<=0,"NM",IFERROR(E{r_eur}/F{r_eur},"NM"))', kind="formula", num_format=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 12, f'=IF(H{r_eur}<=0,"NM",IFERROR(E{r_eur}/H{r_eur},"NM"))', kind="formula", num_format=FMT_MULT, border=BORDER_DATA)
        set_cell(ws_comp, r_eur, 13, f'=IF(J{r_eur}<=0,"NM",IFERROR(D{r_eur}/J{r_eur},"NM"))', kind="formula", num_format=FMT_MULT, border=BORDER_DATA)

    # Blank separation row 17 per comps-analysis skill, then Statistics Block Rows 18..22 (Max, 75th, Median, 25th, Min)
    stat_rows = [
        (18, "Maximum", "MAX"),
        (19, "75th Percentile", "QUARTILE_3"),
        (20, "Median (10 Global Peers)", "MEDIAN"),
        (21, "25th Percentile", "QUARTILE_1"),
        (22, "Minimum", "MIN"),
    ]
    for r_st, lbl, fn in stat_rows:
        is_med = (r_st == 20)
        fl = TOTAL_FILL if is_med else INPUT_FILL
        bdr = BORDER_SUBTOTAL if is_med else BORDER_DATA
        set_cell(ws_comp, r_st, 1, lbl, kind="label", bold=is_med, fill=fl, border=bdr)
        for col in range(2, 14):
            cl = get_column_letter(col)
            if col in (7, 9, 11, 12, 13):  # Comparable ratios & multiples only
                fmt = FMT_PCT if col in (7, 9) else FMT_MULT
                if fn == "QUARTILE_3":
                    fml = f"=QUARTILE({cl}7:{cl}16,3)"
                elif fn == "QUARTILE_1":
                    fml = f"=QUARTILE({cl}7:{cl}16,1)"
                else:
                    fml = f"={fn}({cl}7:{cl}16)"
                set_cell(ws_comp, r_st, col, fml, kind="formula", bold=is_med, num_format=fmt, fill=fl, border=bdr)
            else:
                set_cell(ws_comp, r_st, col, "—", kind="note", align="center", fill=fl, border=bdr)

    # Row 24: Target Company — Siemens Healthineers AG (SHL.DE / SMMNY) linked LIVE from DCF & IS!
    set_cell(ws_comp, 24, 1, "Siemens Healthineers AG (SHL.DE — LTM FY26A)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 2, "EUR", kind="label", bold=True, align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 3, "=DCF!C6", kind="link", bold=True, num_format="#,##0.00", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 4, "=DCF!C8", kind="link", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 5, "=DCF!G11", kind="link", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 6, "='Income Statement'!E4", kind="link", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 7, "='Income Statement'!E8", kind="link", bold=True, num_format=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 8, "='Income Statement'!E33", kind="link", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 9, "='Income Statement'!E34", kind="link", bold=True, num_format=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 10, "='Income Statement'!E24", kind="link", bold=True, num_format=FMT_EUR_M, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 11, "=E24/F24", kind="formula", bold=True, num_format=FMT_MULT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 12, "=E24/H24", kind="formula", bold=True, num_format=FMT_MULT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_comp, 24, 13, "=D24/J24", kind="formula", bold=True, num_format=FMT_MULT, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Row 40..44: Comps Implied Valuation for SHL.DE (applied to FY28E clean post-spin-off IFRS EBITDA)
    style_section(ws_comp, 40, 13, "TRADING COMPS IMPLIED VALUATION (APPLIED TO FY2028E CLEAN POST-SPIN-OFF IFRS EBITDA)")
    style_col_headers(ws_comp, 41, ["Valuation Basis", "Multiple", "FY28E IFRS EBITDA (€M)", "Implied EV (€M)", "Less: Net Debt+NCI-EqInv", "Implied Equity (€M)", "Implied SHL.DE (€)", "Implied SMMNY ($ ADR)", "Notes", "", "", "", ""])
    # Low = 25th/Direct Imaging floor (12.0x GEHC), Base = Active Scenario Applied Multiple (Scenarios!F67 = 13.5x), High = Peer Median Discounted (15.5x)
    comp_val_rows = [
        (42, "Comps Low (Direct Imaging Peer GEHC ~12.0x)", 12.0, "input", "Direct Imaging peer GEHC LTM EV/EBITDA (12.0x)"),
        (43, "Comps Active / Base (Applied Multiple — Scenarios!F67)", "=Scenarios!F67", "link", "Active scenario applied multiple (Base 13.5x ~25th pct of 10-peer MedTech group)"),
        (44, "Comps High (Pure-Play Synergetic Core Re-Rating 15.5x)", 15.5, "input", "Post-Olyrian Diagnostics separation re-rating toward MedTech median (17.5x)"),
    ]
    for r, lbl, m_val, m_kind, note in comp_val_rows:
        is_b = (r == 43)
        fl = TOTAL_FILL if is_b else None
        bdr = BORDER_SUBTOTAL if is_b else BORDER_DATA
        set_cell(ws_comp, r, 1, lbl, kind="label", bold=is_b, fill=fl, border=bdr)
        set_cell(ws_comp, r, 2, m_val, kind=m_kind, bold=is_b, num_format=FMT_MULT, fill=fl, border=bdr,
                 comment="[ASSUMPTION] Peer multiple range" if m_kind == "input" else None)
        set_cell(ws_comp, r, 3, "='Income Statement'!G33", kind="link", bold=is_b, num_format=FMT_EUR_M1, fill=fl, border=bdr)
        set_cell(ws_comp, r, 4, f"=B{r}*C{r}", kind="formula", bold=is_b, num_format=FMT_EUR_M1, fill=fl, border=bdr)
        set_cell(ws_comp, r, 5, "=-DCF!$G$13", kind="link", bold=is_b, num_format=FMT_EUR_M1, fill=fl, border=bdr)
        set_cell(ws_comp, r, 6, f"=D{r}+E{r}", kind="formula", bold=is_b, num_format=FMT_EUR_M1, fill=fl, border=bdr)
        set_cell(ws_comp, r, 7, f"=F{r}/DCF!$C$7", kind="formula", bold=is_b, num_format=FMT_PRICE_EUR, fill=fl, border=bdr)
        set_cell(ws_comp, r, 8, f"=G{r}*DCF!$G$5/DCF!$G$8", kind="formula", bold=is_b, num_format=FMT_PRICE_USD, fill=fl, border=bdr)
        set_cell(ws_comp, r, 9, note, kind="note", fill=fl, border=bdr)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (RECONCILIATION, DUAL EUR/USD ADR & DEFINED NAMES)
    # =========================================================================
    style_banner(ws_val, 1, 8, "SIEMENS HEALTHINEERS AG (SHL.DE / SMMNY) — VALUATION SUMMARY & 12M PRICE TARGET")
    set_cell(ws_val, 2, 1, "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Market Close: 2026-11-27 | Report Date: 2026-11-30", kind="note")

    # Section 1: Headline Valuation Dashboard (Rows 4..13) — Schema-Locked Defined Names!
    style_section(ws_val, 4, 8, "1. HEADLINE RECOMMENDATION & DUAL-LISTING SUMMARY (XETRA: SHL.DE & OTCMKTS: SMMNY 2:1 ADR)")
    style_col_headers(ws_val, 5, ["Headline Metric", "Unit", "Primary (SHL.DE EUR)", "ADR (SMMNY USD)", "Metric / Capitalization", "Unit", "Value", "Source"])

    # Row 6: Current Price
    set_cell(ws_val, 6, 1, "Current Share Price (2026-11-27 Close)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_val, 6, 2, "€/sh | $/ADR", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 6, 3, "=DCF!C6", kind="link", bold=True, num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 6, 4, "=DCF!G6", kind="link", bold=True, num_format=FMT_PRICE_USD, border=BORDER_DATA)
    set_cell(ws_val, 6, 5, "Diluted Shares Outstanding", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 6, 6, "M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 6, 7, "=DCF!C7", kind="link", num_format=FMT_SHARES, border=BORDER_DATA)
    set_cell(ws_val, 6, 8, "AR 2026 Note 4 & 22", kind="note", border=BORDER_DATA)

    # Row 7: 12M Blended Target Price (Unrounded Raw)
    set_cell(ws_val, 7, 1, "12M Blended Target Price (Raw Unrounded)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 7, 2, "€/sh | $/ADR", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 7, 3, "=SUM(G17:G19)", kind="formula", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 7, 4, "=C7*DCF!G5/DCF!G8", kind="formula", num_format=FMT_PRICE_USD, border=BORDER_DATA)
    set_cell(ws_val, 7, 5, "Current Market Cap (EUR)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 7, 6, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 7, 7, "=DCF!C8", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_val, 7, 8, "SHL.DE Price × Diluted Sh.", kind="note", border=BORDER_DATA)

    # Row 8: 12M Price Target (Headline Rounded to Nearest €0.50 / $0.10)
    set_cell(ws_val, 8, 1, "12M Price Target (Headline Rounded)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 2, "€/sh | $/ADR", kind="label", bold=True, align="center", fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 3, "=ROUND(C7*2,0)/2", kind="formula", bold=True, num_format=FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 4, "=ROUND((C8*DCF!G5/DCF!G8)*10,0)/10", kind="formula", bold=True, num_format=FMT_PRICE_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 8, 5, "Current Enterprise Value (EUR)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_val, 8, 6, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 8, 7, "=DCF!G11", kind="link", bold=True, num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_val, 8, 8, "MCap+Debt+NCI-Cash-EqInv", kind="note", border=BORDER_DATA)

    # Row 9: Implied 12M Price Return %
    set_cell(ws_val, 9, 1, "Implied 12M Price Return (Excl. Dividend)", kind="label", bold=True, border=BORDER_DATA)
    set_cell(ws_val, 9, 2, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 9, 3, "=(C8/C6)-1", kind="formula", bold=True, num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_val, 9, 4, "=(D8/D6)-1", kind="formula", bold=True, num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_val, 9, 5, "Total Gross Financial Debt", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 9, 6, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 9, 7, "=DCF!C9", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_val, 9, 8, "AR 2026 Note 14 (incl. Siemens)", kind="note", border=BORDER_DATA)

    # Row 10: Implied 12M Total Return (Incl. €1.00 Dividend Yield)
    set_cell(ws_val, 10, 1, "Implied 12M Total Return (Incl. 2.3% Div. Yield)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 10, 2, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 10, 3, "=C9+('Income Statement'!E41/C6)", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_val, 10, 4, "=D9+('Income Statement'!E41/C6)", kind="formula", num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_val, 10, 5, "Cash & Cash Equivalents", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 10, 6, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 10, 7, "=DCF!G9", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_val, 10, 8, "AR 2026 B.3", kind="note", border=BORDER_DATA)

    # Row 11: Standardized Rating (Buy >= +15%, Hold -10% to +15%, Sell <= -10%)
    set_cell(ws_val, 11, 1, "Rating (Buy >= +15%, Hold -10%..+15%, Sell <= -10%)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 2, "Rating", kind="label", bold=True, align="center", fill=TOTAL_FILL, border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 3, '=IF(C9>=0.15,"Buy",IF(C9<=-0.10,"Sell","Hold"))', kind="formula", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 4, "=C11", kind="formula", bold=True, fill=TOTAL_FILL, align="center", border=BORDER_SUBTOTAL)
    set_cell(ws_val, 11, 5, "Non-Controlling Interests / Preferred", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 11, 6, "€M", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 11, 7, "=DCF!G10", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_val, 11, 8, "NCI €68M | Pref €0M", kind="note", border=BORDER_DATA)

    # Row 12: Valuation Metadata Row (As-of Date, FX, ADR Ratio, Rf)
    set_cell(ws_val, 12, 1, "Valuation As-Of Date (Market Close)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 12, 2, "Date", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 12, 3, "2026-11-27", kind="input", align="center", border=BORDER_DATA, comment="Market close date prior to 2026-11-30 report")
    set_cell(ws_val, 12, 4, "=DCF!G5", kind="link", num_format="0.0000", border=BORDER_DATA)
    set_cell(ws_val, 12, 5, "German 10Y Bund Rf / WACC", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 12, 6, "%", kind="label", align="center", border=BORDER_DATA)
    set_cell(ws_val, 12, 7, "=WACC!C5", kind="link", num_format=FMT_PCT2, border=BORDER_DATA)
    set_cell(ws_val, 12, 8, "Bund 3.26% | WACC 7.30%", kind="note", border=BORDER_DATA)

    # Row 13: Hidden/Reference clean values for schema-locked Defined Names
    set_cell(ws_val, 13, 1, "Preferred Stock / ADR Ratio Reference", kind="note", border=BORDER_DATA)
    set_cell(ws_val, 13, 3, "=DCF!C10", kind="link", num_format=FMT_EUR_M1, border=BORDER_DATA)
    set_cell(ws_val, 13, 4, "=DCF!G8", kind="link", num_format="0.0", border=BORDER_DATA)

    # Register ALL schema-locked Val_* Defined Names
    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$6")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$7")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_DilutedShares", "Valuation Summary", "$G$6")
    add_defined_name(wb, "Val_MarketCap", "Valuation Summary", "$G$7")
    add_defined_name(wb, "Val_CurrentEV", "Valuation Summary", "$G$8")
    add_defined_name(wb, "Val_GrossDebt", "Valuation Summary", "$G$9")
    add_defined_name(wb, "Val_CashAndSTInv", "Valuation Summary", "$G$10")
    add_defined_name(wb, "Val_NCI", "Valuation Summary", "$G$11")
    add_defined_name(wb, "Val_Preferred", "Valuation Summary", "$C$13")
    add_defined_name(wb, "Val_RiskFreeRate", "Valuation Summary", "$G$12")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$D$12")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$D$13")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$C$12")

    # Section 2: Blended Valuation Methodology Reconciliation & Football Field Inputs (Rows 15..22)
    style_section(ws_val, 15, 8, "2. METHODOLOGY RECONCILIATION & FOOTBALL FIELD RANGES (SHL.DE EUR / SHARE)")
    style_col_headers(ws_val, 16, ["Valuation Methodology", "Low (€)", "Active Base (€)", "High (€)", "Base ($ ADR)", "Weight", "Weighted Base (€)", "Range Basis"])

    # Row 17: DCF Perpetuity Growth (50%) — Low = WACC+50bps/g-25bps (DCF!D53), Base = DCF!C43, High = WACC-50bps/g+25bps (DCF!F51)
    set_cell(ws_val, 17, 1, "DCF — Perpetuity Growth (EOY, WACC 7.30%, g 2.50%)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 17, 2, "=DCF!D53", kind="link", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 17, 3, "=DCF!C43", kind="link", bold=True, num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 17, 4, "=DCF!F51", kind="link", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 17, 5, "=C17*DCF!$G$5/DCF!$G$8", kind="formula", num_format=FMT_PRICE_USD, border=BORDER_DATA)
    set_cell(ws_val, 17, 6, "=Scenarios!G65", kind="link", num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_val, 17, 7, "=C17*F17", kind="formula", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 17, 8, "±50bps WACC & ±25bps g sensitivity", kind="note", border=BORDER_DATA)

    # Row 18: DCF Exit Multiple (25%) — Low = WACC+50bps/Mult-1x (DCF!D61), Base = DCF!D43, High = WACC-50bps/Mult+1x (DCF!F59)
    set_cell(ws_val, 18, 1, "DCF — Exit Multiple (EOY, 13.0x FY31E EV/EBITDA)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 18, 2, "=DCF!D61", kind="link", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 18, 3, "=DCF!D43", kind="link", bold=True, num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 18, 4, "=DCF!F59", kind="link", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 18, 5, "=C18*DCF!$G$5/DCF!$G$8", kind="formula", num_format=FMT_PRICE_USD, border=BORDER_DATA)
    set_cell(ws_val, 18, 6, "=Scenarios!G66", kind="link", num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_val, 18, 7, "=C18*F18", kind="formula", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 18, 8, "±50bps WACC & ±1.0x Exit EV/EBITDA", kind="note", border=BORDER_DATA)

    # Row 19: Global MedTech & Diagnostics Comps (25%)
    set_cell(ws_val, 19, 1, "Global MedTech & Diagnostics Comps (13.5x FY28E EBITDA)", kind="label", border=BORDER_DATA)
    set_cell(ws_val, 19, 2, "='Comparable Companies'!G42", kind="link", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 19, 3, "='Comparable Companies'!G43", kind="link", bold=True, num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 19, 4, "='Comparable Companies'!G44", kind="link", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 19, 5, "=C19*DCF!$G$5/DCF!$G$8", kind="formula", num_format=FMT_PRICE_USD, border=BORDER_DATA)
    set_cell(ws_val, 19, 6, "=Scenarios!G67", kind="link", num_format=FMT_PCT, border=BORDER_DATA)
    set_cell(ws_val, 19, 7, "=C19*F19", kind="formula", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 19, 8, "12.0x (GEHC) – 13.5x (Base) – 15.5x (Re-rate)", kind="note", border=BORDER_DATA)

    # Row 20: Cross-Check — 52-Week Trading Range (0% weight)
    set_cell(ws_val, 20, 1, "Cross-Check: 52-Week Trading Range (SHL.DE)", kind="note", border=BORDER_DATA)
    set_cell(ws_val, 20, 2, 32.81, kind="input", num_format=FMT_PRICE_EUR, border=BORDER_DATA, comment="yfinance SHL.DE 52W low through 2026-11-27")
    set_cell(ws_val, 20, 3, "=DCF!C6", kind="link", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 20, 4, 46.15, kind="input", num_format=FMT_PRICE_EUR, border=BORDER_DATA, comment="yfinance SHL.DE 52W high through 2026-11-27")
    set_cell(ws_val, 20, 5, "=DCF!G6", kind="link", num_format=FMT_PRICE_USD, border=BORDER_DATA)
    set_cell(ws_val, 20, 6, 0.00, kind="input", num_format=FMT_PCT, border=BORDER_DATA, comment="Cross-check only (0% weight)")
    set_cell(ws_val, 20, 7, 0.00, kind="formula", num_format=FMT_PRICE_EUR, border=BORDER_DATA)
    set_cell(ws_val, 20, 8, "Market benchmark only (0% weight)", kind="note", border=BORDER_DATA)

    # Row 21: BLENDED 12M TARGET SUMMARY
    set_cell(ws_val, 21, 1, "Blended 12-Month Valuation (Weighted Average)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 2, "=SUMPRODUCT(B17:B19,F17:F19)", kind="formula", bold=True, num_format=FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 3, "=SUM(G17:G19)", kind="formula", bold=True, num_format=FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 4, "=SUMPRODUCT(D17:D19,F17:F19)", kind="formula", bold=True, num_format=FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 5, "=C21*DCF!$G$5/DCF!$G$8", kind="formula", bold=True, num_format=FMT_PRICE_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 6, "=SUM(F17:F20)", kind="formula", bold=True, num_format=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 7, "=C21", kind="formula", bold=True, num_format=FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 21, 8, "Rounded headline target in C8 (€51.50 / $28.30)", kind="note", fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Section 3: Bear / Base / Bull Scenario Summary & Probability-Weighted Cross-Check (Rows 23..29)
    style_section(ws_val, 23, 8, "3. BEAR / BASE / BULL SCENARIO VALUATION & PROBABILITY-WEIGHTED CROSS-CHECK")
    style_col_headers(ws_val, 24, ["Scenario", "Probability", "5Y Rev CAGR", "FY31E EBIT %", "Target (SHL.DE €)", "Target (SMMNY $)", "Return vs. €43.53", "Weighted Contrib. (€)"])
    scen_summary_placeholder = [
        (25, "Bear Case (Case = 1)", 0.20, 0.0313, 0.142, 32.50, "Persistent China/Diag drag, stranded costs, 11.0x exit / 2.0% g"),
        (26, "Base Case (Case = 2 — Active)", 0.60, 0.0588, 0.170, "=C8", "FY27 guidance + CMD 5-7% growth, smooth spin-off & Olyrian carve-out"),
        (27, "Bull Case (Case = 3)", 0.20, 0.0785, 0.192, 72.50, "PCCT/Accela acceleration, clean Diag exit, 15.0x exit / 3.0% g"),
    ]
    for r, lbl, prob, cagr, ebitm, px_v, note in scen_summary_placeholder:
        is_b = (r == 26)
        fl = TOTAL_FILL if is_b else None
        bdr = BORDER_SUBTOTAL if is_b else BORDER_DATA
        set_cell(ws_val, r, 1, lbl, kind="label", bold=is_b, fill=fl, border=bdr)
        set_cell(ws_val, r, 2, prob, kind="input", bold=is_b, num_format=FMT_PCT, fill=fl, border=bdr, comment="[ASSUMPTION] Scenario probability weight")
        set_cell(ws_val, r, 3, cagr, kind="input" if not is_b else "formula", bold=is_b, num_format=FMT_PCT, fill=fl, border=bdr,
                 comment="[ASSUMPTION] Audited Case scenario 5Y revenue CAGR" if not is_b else None)
        if is_b:
            ws_val.cell(row=r, column=3, value="=('Income Statement'!J4/'Income Statement'!E4)^(1/5)-1")
        set_cell(ws_val, r, 4, ebitm if not is_b else "='Income Statement'!J15", kind="input" if not is_b else "link", bold=is_b, num_format=FMT_PCT, fill=fl, border=bdr,
                 comment="[ASSUMPTION] Audited Case scenario FY31E IFRS EBIT margin" if not is_b else None)
        set_cell(ws_val, r, 5, px_v, kind="formula" if is_b else "input", bold=is_b, num_format=FMT_PRICE_EUR, fill=fl, border=bdr,
                 comment="[ASSUMPTION] Audited Case=1/3 blended target verified via LibreOffice recalc" if not is_b else None)
        set_cell(ws_val, r, 6, f"=E{r}*DCF!$G$5/DCF!$G$8", kind="formula", bold=is_b, num_format=FMT_PRICE_USD, fill=fl, border=bdr)
        set_cell(ws_val, r, 7, f"=(E{r}/$C$6)-1", kind="formula", bold=is_b, num_format=FMT_PCT, fill=fl, border=BORDER_DATA)
        set_cell(ws_val, r, 8, f"=B{r}*E{r}", kind="formula", bold=is_b, num_format=FMT_PRICE_EUR, fill=fl, border=bdr)

    set_cell(ws_val, 28, 1, "Probability-Weighted Expected Value (100%)", kind="label", bold=True, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 2, "=SUM(B25:B27)", kind="formula", bold=True, num_format=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 3, "=SUMPRODUCT(B25:B27,C25:C27)", kind="formula", bold=True, num_format=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 4, "=SUMPRODUCT(B25:B27,D25:D27)", kind="formula", bold=True, num_format=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 5, "=SUM(H25:H27)", kind="formula", bold=True, num_format=FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 6, "=E28*DCF!$G$5/DCF!$G$8", kind="formula", bold=True, num_format=FMT_PRICE_USD, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 7, "=(E28/$C$6)-1", kind="formula", bold=True, num_format=FMT_PCT, fill=TOTAL_FILL, border=BORDER_TOTAL)
    set_cell(ws_val, 28, 8, "=E28", kind="formula", bold=True, num_format=FMT_PRICE_EUR, fill=TOTAL_FILL, border=BORDER_TOTAL)

    # Complete Scenarios Tab Live Output Summary (Rows 72..78)
    sc_out_rows = [
        (72, "Total Revenue", "€M", "='Income Statement'!{s}4", FMT_EUR_M),
        (73, "Gross Margin %", "%", "='Income Statement'!{s}8", FMT_PCT),
        (74, "IFRS EBIT", "€M", "='Income Statement'!{s}14", FMT_EUR_M),
        (75, "IFRS EBITDA", "€M", "='Income Statement'!{s}33", FMT_EUR_M),
        (76, "IFRS Diluted EPS", "€/sh", "='Income Statement'!{s}29", FMT_PRICE_EUR),
        (77, "Management Free Cash Flow", "€M", "='Cash Flow Statement'!{s}20", FMT_EUR_M),
        (78, "Net Debt / IFRS EBITDA", "x", "='Balance Sheet'!{s}43", FMT_MULT),
    ]
    for r, lbl, unit, fml_t, fmt in sc_out_rows:
        set_cell(ws_sc, r, 1, lbl, kind="label", bold=(r in (72, 74, 77)), border=BORDER_DATA)
        set_cell(ws_sc, r, 2, unit, kind="label", align="center", border=BORDER_DATA)
        for idx in range(6):  # FY26A..FY31E -> IS/CF/BS cols E..J (5..10) -> Scenarios cols C..H (3..8)
            s_let = get_column_letter(5 + idx)
            set_cell(ws_sc, r, 3 + idx, fml_t.format(s=s_let), kind="link", bold=(r in (72, 74, 77)), num_format=fmt, border=BORDER_DATA)

    # =========================================================================
    # AUTO-WIDTHS & PRINT SETUP ACROSS ALL 9 TABS
    # =========================================================================
    col_widths = {
        "Revenue Model": {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12},
        "Income Statement": {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12},
        "Cash Flow Statement": {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12},
        "Balance Sheet": {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12, 10: 12},
        "Scenarios": {1: 48, 2: 10, 3: 12, 4: 12, 5: 12, 6: 12, 7: 12, 8: 54},
        "WACC": {1: 48, 2: 10, 3: 14, 4: 10, 5: 56},
        "DCF": {1: 48, 2: 14, 3: 15, 4: 15, 5: 16, 6: 36, 7: 15, 8: 40},
        "Comparable Companies": {1: 38, 2: 9, 3: 14, 4: 13, 5: 14, 6: 13, 7: 12, 8: 13, 9: 12, 10: 13, 11: 12, 12: 12, 13: 24},
        "Valuation Summary": {1: 48, 2: 13, 3: 16, 4: 15, 5: 34, 6: 11, 7: 16, 8: 36},
    }
    for ws in wb.worksheets:
        widths = col_widths.get(ws.title, {})
        for col_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = w
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved model (Case={case_val}) -> {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", default="research/companies/SMMNY/models/SMMNY_Financial_Model_2026-11-30.xlsx")
    parser.add_argument("--case", type=int, default=2)
    args = parser.parse_args()
    build_model(Path(args.output), case_val=args.case)

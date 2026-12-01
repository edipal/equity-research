#!/usr/bin/env python3
"""
Build Institutional 9-Tab Financial Model & Valuation Workbook for Dassault Aviation S.A. (Euronext Paris: AM.PA)
Reporting & Trading Currency: EUR (millions, except per-share in EUR)
IFRS Statutory Primary Basis with Explicit Adjusted Non-IFRS Reconciliation,
Thales (HO.PA) 26.59% Stake SOTP/Bridge Separation, and Rafale Customer-Advance Float Modeling.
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

OUT_PATH = Path("research/companies/AM.PA/models/AM.PA_Financial_Model_2026-11-30.xlsx")
PEERS_PATH = Path("research/companies/AM.PA/data/peers_eur.json")

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
FONT_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_COL = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="595959")

THIN = Side(style="thin", color="BFBFBF")
MED_TOP = Side(style="thin", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")
BORDER_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
BORDER_SUBTOTAL = Border(top=MED_TOP, bottom=MED_TOP)
BORDER_TOTAL = Border(top=MED_TOP, bottom=DOUBLE_BOT)
BORDER_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT_EUR_M = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_PX = "€#,##0.00;(€#,##0.00);\"-\""
FMT_MULT = "0.0\"x\""
FMT_SH = "#,##0.000"
FMT_DEC2 = "0.00"

PERIODS = [
    "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM H1 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E",
]
# Columns B..K (2..11): B=FY22A, C=FY23A, D=FY24A, E=FY25A, F=LTM H1 26A, G=FY26E, H=FY27E, I=FY28E, J=FY29E, K=FY30E


def cmt(text: str) -> Comment:
    c = Comment(text, "Equity Research Harness")
    c.width = 280
    c.height = 70
    return c


def set_banner(ws, row: int, text: str, max_col: int = 11, is_title: bool = False):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=text)
    cell.fill = NAVY_FILL
    cell.font = FONT_TITLE if is_title else FONT_SEC
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 24 if is_title else 20


def style_col_headers(ws, row: int, labels: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 20
    for idx, lbl in enumerate(labels):
        cell = ws.cell(row=row, column=start_col + idx, value=lbl)
        cell.fill = SUBHDR_FILL
        cell.font = FONT_COL
        cell.alignment = Alignment(
            horizontal="left" if idx == 0 else "right", vertical="center", wrap_text=True
        )
        cell.border = BORDER_SUBTOTAL


def put_row(
    ws,
    row: int,
    label: str,
    values: list,
    fmt: str = FMT_EUR_M,
    *,
    is_input: bool = False,
    is_link: bool = False,
    is_total: bool = False,
    is_subtotal: bool = False,
    is_italic: bool = False,
    start_col: int = 2,
    comment_text: str | None = None,
    hist_count: int = 0,
):
    lbl_cell = ws.cell(row=row, column=1, value=label)
    lbl_cell.font = FONT_BOLD if (is_total or is_subtotal) else (FONT_ITALIC if is_italic else FONT_FORMULA)
    lbl_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1 if is_italic else 0)
    if is_total:
        lbl_cell.fill = TOTAL_FILL
        lbl_cell.border = BORDER_TOTAL
    elif is_subtotal:
        lbl_cell.border = BORDER_SUBTOTAL
    else:
        lbl_cell.border = BORDER_DATA

    for i, v in enumerate(values):
        col = start_col + i
        cell = ws.cell(row=row, column=col, value=v)
        cell.number_format = fmt
        cell.alignment = Alignment(horizontal="right", vertical="center")
        is_formula = isinstance(v, str) and v.startswith("=")
        if is_total:
            cell.fill = TOTAL_FILL
            cell.border = BORDER_TOTAL
            cell.font = FONT_LINK_BOLD if (is_link and is_formula) else FONT_BOLD
        elif is_subtotal:
            cell.border = BORDER_SUBTOTAL
            cell.font = FONT_LINK_BOLD if (is_link and is_formula) else FONT_BOLD
        else:
            cell.border = BORDER_DATA
            if is_formula:
                cell.font = FONT_LINK if (is_link or "!" in v) else (FONT_ITALIC if is_italic else FONT_FORMULA)
            else:
                if is_input or (hist_count > 0 and i < hist_count):
                    cell.font = FONT_INPUT
                    cell.fill = INPUT_FILL
                    if comment_text and v is not None:
                        cell.comment = cmt(comment_text)
                else:
                    cell.font = FONT_ITALIC if is_italic else FONT_FORMULA


def add_defined_name(wb, name: str, sheet: str, cell_ref: str):
    sq = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{sq}!{cell_ref}")
    wb.defined_names.add(dn)


def main():
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    peers_data = json.loads(PEERS_PATH.read_text(encoding="utf-8"))

    wb = openpyxl.Workbook()
    # Create canonical 9 tabs in exact initiation order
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

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure FIRST so coordinates are locked)
    # =========================================================================
    set_banner(ws_scen, 1, "DASSAULT AVIATION S.A. (AM.PA) — SCENARIO CONTROL & DRIVERS (DRAFT — INTERNAL REVIEW ONLY)", 8, True)
    ws_scen["A2"] = "Single Workbook Scenario Selector (1 = Bear, 2 = Base, 3 = Bull) | All figures in EUR Millions unless noted | Forecast Drivers: [ASSUMPTION]"
    ws_scen["A2"].font = FONT_ITALIC

    set_banner(ws_scen, 4, "1. ACTIVE SCENARIO SELECTOR", 8)
    ws_scen["A5"] = "Active Case Selector (1=Bear, 2=Base, 3=Bull)"
    ws_scen["A5"].font = FONT_BOLD
    ws_scen["C5"] = 2
    ws_scen["C5"].font = FONT_INPUT_BOLD
    ws_scen["C5"].fill = TOTAL_FILL
    ws_scen["C5"].alignment = Alignment(horizontal="center", vertical="center")
    ws_scen["C5"].number_format = "0"
    ws_scen["C5"].comment = cmt("Single workbook scenario switch: 1=Bear, 2=Base, 3=Bull [ASSUMPTION]")
    ws_scen["D5"] = '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")'
    ws_scen["D5"].font = FONT_BOLD
    ws_scen["D5"].fill = TOTAL_FILL
    ws_scen["D5"].alignment = Alignment(horizontal="center", vertical="center")

    dv_case = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    dv_case.promptTitle = "Scenario Case"
    dv_case.prompt = "Enter 1 (Bear), 2 (Base), or 3 (Bull)"
    ws_scen.add_data_validation(dv_case)
    dv_case.add("C5")
    add_defined_name(wb, "Case", "Scenarios", "$C$5")

    # Stacked Bear / Base / Bull Driver Blocks (stride = 14 rows each: Bear rows 8-20, Base rows 22-34, Bull rows 36-48, Active rows 51-63)
    # Columns C..G = FY2026E..FY2030E (col 3..7)
    fcst_hdrs = ["Driver / Assumption [ASSUMPTION]", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Notes / Rationale"]

    # 12 driver rows per block:
    # +1: Defense Export YoY Growth %
    # +2: Defense France YoY Growth %
    # +3: Falcon YoY Growth %
    # +4: Core Gross Margin % (IFRS, ex-Thales)
    # +5: Self-Financed R&D % of Revenue
    # +6: SG&A, Provisions & Other OpEx % of Revenue (incl. SBC & profit-sharing)
    # +7: D&A % of Revenue
    # +8: CapEx % of Revenue
    # +9: Effective Cash Tax Rate % (on EBT ex-Associates)
    # +10: Net Customer-Advance / NWC Cash Impact (€M, negative = cash outflow/unwind)
    # +11: Rafale Deliveries (Units)
    # +12: Falcon Deliveries (Units)
    scen_blocks = {
        "Bear": (8, [
            ("Defense Export Revenue Growth", "%", [0.105, 0.065, 0.055, 0.045, 0.030], FMT_PCT, "Slower UAE/Indonesia ramp; no India 114 MRFA [ASSUMPTION]"),
            ("Defense France Revenue Growth", "%", [0.040, 0.020, 0.015, 0.010, 0.010], FMT_PCT, "LPM delivery deferral & FCAS halt drag [ASSUMPTION]"),
            ("Falcon Civil Revenue Growth", "%", [0.115, 0.080, 0.065, 0.055, 0.040], FMT_PCT, "Supply-chain drag; Falcon 10X slips to 2030 [ASSUMPTION]"),
            ("Core Gross Margin (IFRS)", "%", [0.335, 0.338, 0.340, 0.342, 0.345], FMT_PCT, "Sub-scale absorption & inflation pressure [ASSUMPTION]"),
            ("Self-Financed R&D (% of Revenue)", "%", [0.042, 0.041, 0.040, 0.038, 0.036], FMT_PCT, "Prolonged 10X certification & FCAS-alt spend [ASSUMPTION]"),
            ("SG&A & Other OpEx (% of Revenue)", "%", [0.180, 0.182, 0.184, 0.186, 0.189], FMT_PCT, "Includes SBC & French profit-sharing [ASSUMPTION]"),
            ("D&A (% of Revenue)", "%", [0.027, 0.027, 0.026, 0.026, 0.026], FMT_PCT, "Historical 2.8%->2.6% asset utilization [ASSUMPTION]"),
            ("CapEx (% of Revenue)", "%", [0.032, 0.032, 0.030, 0.028, 0.028], FMT_PCT, "Industrial tooling & India facility spend [ASSUMPTION]"),
            ("Effective Tax Rate (ex-Associates)", "%", [0.320, 0.285, 0.270, 0.265, 0.265], FMT_PCT, "Extended French surtax in FY26-FY27 [ASSUMPTION]"),
            ("Net Working Capital & Advance Cash Flow", "€M", [-650.0, -950.0, -950.0, -800.0, -150.0], FMT_EUR_M, "Heavy €3.5B advance unwind on weak orders [ASSUMPTION]"),
            ("Rafale Aircraft Deliveries", "Units", [26, 28, 30, 31, 32], FMT_INT, "Below 3/month target due to supply chain [ASSUMPTION]"),
            ("Falcon Aircraft Deliveries", "Units", [37, 39, 41, 43, 45], FMT_INT, "Flatish bizjet demand & supplier bottlenecks [ASSUMPTION]"),
        ]),
        "Base": (22, [
            ("Defense Export Revenue Growth", "%", [0.220, 0.225, 0.155, 0.120, 0.075], FMT_PCT, "UAE 80 + Indonesia + India Marine ramp [ASSUMPTION]"),
            ("Defense France Revenue Growth", "%", [0.060, 0.055, 0.045, 0.040, 0.035], FMT_PCT, "Batch 5 Rafale + F4/F5 + Ravel MCO [ASSUMPTION]"),
            ("Falcon Civil Revenue Growth", "%", [0.130, 0.105, 0.095, 0.110, 0.085], FMT_PCT, "40 Falcons FY26E; 10X EIS in 2029 [ASSUMPTION]"),
            ("Core Gross Margin (IFRS)", "%", [0.342, 0.348, 0.354, 0.358, 0.360], FMT_PCT, "Rafale Export mix & industrial leverage [ASSUMPTION]"),
            ("Self-Financed R&D (% of Revenue)", "%", [0.038, 0.036, 0.034, 0.032, 0.030], FMT_PCT, "10X R&D tapers post-June 2026 1st flight [ASSUMPTION]"),
            ("SG&A & Other OpEx (% of Revenue)", "%", [0.182, 0.182, 0.183, 0.184, 0.185], FMT_PCT, "SBC & 35% French profit-sharing expensed [ASSUMPTION]"),
            ("D&A (% of Revenue)", "%", [0.027, 0.026, 0.025, 0.025, 0.025], FMT_PCT, "Aligned with historical 2.6%-2.8% [ASSUMPTION]"),
            ("CapEx (% of Revenue)", "%", [0.030, 0.030, 0.028, 0.026, 0.025], FMT_PCT, "Mérignac/India capacity & IT upgrades [ASSUMPTION]"),
            ("Effective Tax Rate (ex-Associates)", "%", [0.315, 0.275, 0.260, 0.260, 0.260], FMT_PCT, "French surtax FY26 then 25.83% statutory [ASSUMPTION]"),
            ("Net Working Capital & Advance Cash Flow", "€M", [-250.0, -650.0, -750.0, -650.0, -200.0], FMT_EUR_M, "€2.5B delivery-wave advance unwind [ASSUMPTION]"),
            ("Rafale Aircraft Deliveries", "Units", [28, 34, 38, 40, 42], FMT_INT, "FY26E guidance 28 -> 3.5/mo by FY30E [ASSUMPTION]"),
            ("Falcon Aircraft Deliveries", "Units", [40, 42, 44, 48, 52], FMT_INT, "FY26E guidance 40; 10X ramp FY29-30E [ASSUMPTION]"),
        ]),
        "Bull": (36, [
            ("Defense Export Revenue Growth", "%", [0.270, 0.300, 0.220, 0.180, 0.130], FMT_PCT, "India 114 MRFA + Ukraine 16 + rate 4/mo [ASSUMPTION]"),
            ("Defense France Revenue Growth", "%", [0.080, 0.085, 0.070, 0.060, 0.055], FMT_PCT, "Accelerated LPM + French F5/UCAV demo [ASSUMPTION]"),
            ("Falcon Civil Revenue Growth", "%", [0.160, 0.145, 0.135, 0.150, 0.120], FMT_PCT, "6X/8X surge + rapid 10X adoption [ASSUMPTION]"),
            ("Core Gross Margin (IFRS)", "%", [0.348, 0.358, 0.365, 0.370, 0.374], FMT_PCT, "Rate-4 Rafale scale + high-margin 10X [ASSUMPTION]"),
            ("Self-Financed R&D (% of Revenue)", "%", [0.036, 0.034, 0.031, 0.029, 0.027], FMT_PCT, "R&D leverage across higher revenue base [ASSUMPTION]"),
            ("SG&A & Other OpEx (% of Revenue)", "%", [0.184, 0.184, 0.185, 0.186, 0.187], FMT_PCT, "Higher profit-sharing on stronger EBIT [ASSUMPTION]"),
            ("D&A (% of Revenue)", "%", [0.026, 0.025, 0.024, 0.024, 0.023], FMT_PCT, "Operating leverage on fixed plant [ASSUMPTION]"),
            ("CapEx (% of Revenue)", "%", [0.030, 0.030, 0.028, 0.026, 0.025], FMT_PCT, "Scaled capex for 4/mo + India assembly [ASSUMPTION]"),
            ("Effective Tax Rate (ex-Associates)", "%", [0.310, 0.265, 0.258, 0.258, 0.258], FMT_PCT, "Surtax sunsets cleanly after FY26 [ASSUMPTION]"),
            ("Net Working Capital & Advance Cash Flow", "€M", [250.0, -150.0, -300.0, -350.0, -150.0], FMT_EUR_M, "India/Ukraine prepayments cushion unwind [ASSUMPTION]"),
            ("Rafale Aircraft Deliveries", "Units", [30, 38, 44, 48, 52], FMT_INT, "Reaches >4/mo via Mérignac + India line [ASSUMPTION]"),
            ("Falcon Aircraft Deliveries", "Units", [42, 46, 50, 56, 62], FMT_INT, "Full recovery to 60+ bizjets/yr [ASSUMPTION]"),
        ]),
    }

    for sc_name, (start_r, rows_def) in scen_blocks.items():
        set_banner(ws_scen, start_r - 1, f"{sc_name.upper()} CASE OPERATING ASSUMPTIONS", 8)
        style_col_headers(ws_scen, start_r, fcst_hdrs)
        for idx, (lbl, unit, vals, fmt, note) in enumerate(rows_def, start=1):
            r = start_r + idx
            ws_scen.cell(row=r, column=1, value=lbl).font = FONT_FORMULA
            ws_scen.cell(row=r, column=2, value=unit).font = FONT_ITALIC
            ws_scen.cell(row=r, column=2).alignment = Alignment(horizontal="center")
            for j, val in enumerate(vals):
                c = ws_scen.cell(row=r, column=3 + j, value=val)
                c.font = FONT_INPUT
                c.fill = INPUT_FILL
                c.number_format = fmt
                c.alignment = Alignment(horizontal="right")
                c.comment = cmt(f"{sc_name} Case: {note}")
            ws_scen.cell(row=r, column=8, value=note).font = FONT_ITALIC

    # Active Case Consolidation Block (Rows 51..63, header row 51, data rows 52..63)
    set_banner(ws_scen, 50, "ACTIVE CASE CONSOLIDATED DRIVERS (LIVE INDEX FROM CASE SELECTOR)", 8)
    style_col_headers(ws_scen, 51, fcst_hdrs)
    # Row mapping: Bear start=8 (data 9..20), Base start=22 (data 23..34), Bull start=36 (data 37..48) -> stride = 14!
    # Using CHOOSE(INT($C$5), C{9+i}, C{23+i}, C{37+i}) — super clean & readable!
    active_labels = scen_blocks["Base"][1]
    for idx, (lbl, unit, _, fmt, _) in enumerate(active_labels):
        r = 52 + idx
        r_bear = 9 + idx
        r_base = 23 + idx
        r_bull = 37 + idx
        ws_scen.cell(row=r, column=1, value=lbl).font = FONT_BOLD
        ws_scen.cell(row=r, column=2, value=unit).font = FONT_ITALIC
        ws_scen.cell(row=r, column=2).alignment = Alignment(horizontal="center")
        for j in range(5):
            col_l = get_column_letter(3 + j)
            c = ws_scen.cell(row=r, column=3 + j, value=f"=CHOOSE(INT(Case),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})")
            c.font = FONT_BOLD
            c.fill = TOTAL_FILL if idx in (3, 9) else WHITE_FILL
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")
            c.border = BORDER_DATA
        ws_scen.cell(row=r, column=8, value="Driven dynamically by Scenarios!$C$5 (Case)").font = FONT_ITALIC

    # Terminal / Valuation Scenario Parameters (Rows 66..71)
    set_banner(ws_scen, 65, "VALUATION SCENARIO PARAMETERS (DRIVES DCF & SOTP)", 8)
    style_col_headers(ws_scen, 66, ["Parameter [ASSUMPTION]", "Unit", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Prob. Weight", "Rationale"])
    val_params = [
        ("Terminal Perpetuity Growth Rate (g)", "%", 0.020, 0.025, 0.0275, FMT_PCT2, "", "Strictly <= EUR nominal GDP & < WACC [ASSUMPTION]"),
        ("Terminal Exit EV/EBITDA Multiple", "x", 9.0, 11.0, 12.5, FMT_MULT, "", "Discount to 16.2x peer median for bizjet/governance [ASSUMPTION]"),
        ("Thales Holding-Co / Tax Discount", "%", 0.20, 0.15, 0.10, FMT_PCT, "", "3.1% niche Copé tax + illiquidity/lock-up discount [ASSUMPTION]"),
        ("Scenario Probability Weight", "%", 0.20, 0.60, 0.20, FMT_PCT, "=SUM(C70:E70)", "Institutional 20/60/20 distribution [ASSUMPTION]"),
    ]
    for idx, (lbl, unit, v1, v2, v3, fmt, prob_f, note) in enumerate(val_params):
        r = 67 + idx
        ws_scen.cell(row=r, column=1, value=lbl).font = FONT_FORMULA
        ws_scen.cell(row=r, column=2, value=unit).font = FONT_ITALIC
        ws_scen.cell(row=r, column=2).alignment = Alignment(horizontal="center")
        for j, val in enumerate([v1, v2, v3]):
            c = ws_scen.cell(row=r, column=3 + j, value=val)
            c.font = FONT_INPUT
            c.fill = INPUT_FILL
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")
            c.comment = cmt(note)
        act_c = ws_scen.cell(row=r, column=6, value=f"=CHOOSE(INT(Case),C{r},D{r},E{r})" if idx < 3 else "=SUM(C70:E70)")
        act_c.font = FONT_BOLD
        act_c.fill = TOTAL_FILL
        act_c.number_format = fmt
        act_c.alignment = Alignment(horizontal="right")
        if prob_f:
            pc = ws_scen.cell(row=r, column=7, value=prob_f)
            pc.font = FONT_BOLD
            pc.number_format = FMT_PCT
        ws_scen.cell(row=r, column=8, value=note).font = FONT_ITALIC

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$67")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$67")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$67")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    set_banner(ws_rev, 1, "DASSAULT AVIATION S.A. (AM.PA) — REVENUE & UNIT DELIVERY MODEL (EUR MILLIONS)", 11, True)
    ws_rev["A2"] = "Historical Actuals: FY2022A–FY2025A Audited IFRS Annual Financial Reports & H1 2026 Financial Release (July 22, 2026) | Projections: FY2026E–FY2030E [ASSUMPTION]"
    ws_rev["A2"].font = FONT_ITALIC

    set_banner(ws_rev, 4, "A. AIRCRAFT DELIVERIES, ORDER INTAKE & BACKLOG KPIs", 11)
    style_col_headers(ws_rev, 5, ["Metric / Program"] + PERIODS)

    # Deliveries (FY22A..LTM H1 26A actuals; FY26E..FY30E linked from Scenarios)
    # Historical Rafale: FY22=14 (13E/1F), FY23=13 (2E/11F), FY24=21 (7E/14F), FY25=26 (15E/11F), LTM H1 26=31 (21E/10F)
    # Historical Falcon: FY22=32, FY23=26, FY24=31, FY25=37, LTM H1 26=38
    put_row(ws_rev, 6, "Rafale Deliveries — Export (Units)",
            [13, 2, 7, 15, 21] + [f"=ROUND(Scenarios!{get_column_letter(3+i)}62*0.72,0)" for i in range(5)],
            FMT_INT, hist_count=5, comment_text="Source: Dassault Aviation FY2023–FY2025 AFR & H1 2026 Release (2026-07-22)")
    put_row(ws_rev, 7, "Rafale Deliveries — France (Units)",
            [1, 11, 14, 11, 10] + [f"=Scenarios!{get_column_letter(3+i)}62-{get_column_letter(7+i)}6" for i in range(5)],
            FMT_INT, hist_count=5, comment_text="Source: Dassault Aviation FY2023–FY2025 AFR & H1 2026 Release (2026-07-22)")
    put_row(ws_rev, 8, "Total Rafale Deliveries (Units)",
            [f"=SUM({get_column_letter(c)}6:{get_column_letter(c)}7)" for c in range(2, 12)],
            FMT_INT, is_subtotal=True)
    put_row(ws_rev, 9, "Falcon Business Jet Deliveries (Units)",
            [32, 26, 31, 37, 38] + [f"=Scenarios!{get_column_letter(3+i)}63" for i in range(5)],
            FMT_INT, hist_count=5, comment_text="Source: Dassault Aviation FY2023–FY2025 AFR & H1 2026 Release (2026-07-22)")
    put_row(ws_rev, 10, "Total Aircraft Deliveries (Units)",
            [f"={get_column_letter(c)}8+{get_column_letter(c)}9" for c in range(2, 12)],
            FMT_INT, is_total=True)

    # Order Intake & Backlog (€M)
    # Historical Order Intake: FY22=20,954, FY23=8,253, FY24=10,869, FY25=10,941, LTM H1 26 = 10,941 + 2,878 - 8,075 = 5,744
    # Forecast Order Intake modeled at realistic book-to-bill (Base ~0.85x avg -> gradual healthy backlog burn; Bear ~0.70x; Bull ~1.10x with India/Ukraine!)
    oi_fcst = [
        f"={get_column_letter(7+i)}27*CHOOSE(INT(Case),0.68,0.85,1.25)" if i in (0, 1)
        else f"={get_column_letter(7+i)}27*CHOOSE(INT(Case),0.72,0.88,1.08)"
        for i in range(5)
    ]
    put_row(ws_rev, 11, "Consolidated Order Intake (€M)", [20954.0, 8253.0, 10869.0, 10941.0, 5744.0] + oi_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: FY2024–FY2025 AFR p.10 & H1 2026 Release p.3")
    put_row(ws_rev, 12, "Book-to-Bill Ratio (x)",
            [f"=IFERROR({get_column_letter(c)}11/{get_column_letter(c)}27,0)" for c in range(2, 12)],
            FMT_MULT, is_italic=True)
    # Ending Backlog: FY22=35,008, FY23=38,508, FY24=43,224, FY25=46,596, H1 26=45,359
    # Forecast Backlog: FY26E = E13 (FY25 ending) + G11 - G27; FY27E..30E = prior + OI - Rev
    bl_fcst = [f"=E13+G11-G27"] + [f"={get_column_letter(6+i)}13+{get_column_letter(7+i)}11-{get_column_letter(7+i)}27" for i in range(1, 5)]
    put_row(ws_rev, 13, "Ending Consolidated Backlog (IFRS 15, €M)", [35008.0, 38508.0, 43224.0, 46596.0, 45359.0] + bl_fcst,
            FMT_EUR_M, is_subtotal=True, hist_count=5, comment_text="Source: FY2024–FY2025 AFR p.12 & H1 2026 Release p.5")
    put_row(ws_rev, 14, "Backlog Coverage (Years of Revenue)",
            [f"=IFERROR({get_column_letter(c)}13/{get_column_letter(c)}27,0)" for c in range(2, 12)],
            FMT_MULT, is_italic=True)

    # Section B: Revenue by Activity / Product Line (€M, IFRS)
    set_banner(ws_rev, 16, "B. CONSOLIDATED REVENUE BY ACTIVITY / PRODUCT LINE (IFRS, EUR MILLIONS)", 11)
    style_col_headers(ws_rev, 17, ["Activity / Segment"] + PERIODS)

    # Historicals from Note 15 FY2025 AFR & FY2024 AFR & H1 2026 Release:
    # FY22: Def Exp 3616.0, Def Fr 1209.0, Falcon 2104.0, IFRS FX reclass +20.9 = 6949.9
    # FY23: Def Exp 1512.0, Def Fr 1468.0, Falcon 1821.0, IFRS FX reclass +3.9 = 4804.9
    # FY24: Def Exp 2015.7, Def Fr 1949.0, Falcon 2275.0, IFRS FX reclass 0.0 = 6239.7 (Note 15 IFRS exact)
    # FY25: Def Exp 2972.9, Def Fr 1672.3, Falcon 2780.7, IFRS FX reclass 0.0 = 7426.0 (Note 15 IFRS exact)
    # LTM H1 26: Def Exp 2972.9 + 2102.0 - 949.0 = 4125.9; Def Fr 1672.3 + 842.0 - 802.0 = 1712.3; Falcon 2780.7 + 1213.0 - 1096.0 = 2897.7; FX reclass -6.4 = 8729.5
    # Forecast anchored on FY2025A (col E) for FY2026E (col G), then rolling G->H->I->J->K using Scenarios active growth!
    def_exp_fcst = ["=E18*(1+Scenarios!C52)"] + [f"={get_column_letter(6+i)}18*(1+Scenarios!{get_column_letter(3+i)}52)" for i in range(1, 5)]
    def_fr_fcst  = ["=E19*(1+Scenarios!C53)"] + [f"={get_column_letter(6+i)}19*(1+Scenarios!{get_column_letter(3+i)}53)" for i in range(1, 5)]
    falc_fcst    = ["=E23*(1+Scenarios!C54)"] + [f"={get_column_letter(6+i)}23*(1+Scenarios!{get_column_letter(3+i)}54)" for i in range(1, 5)]

    put_row(ws_rev, 18, "Defense Export (Rafale Export & Support)", [3616.0, 1512.0, 2015.7, 2972.9, 4125.9] + def_exp_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 15 FY2025 AFR p.216 & H1 2026 Release p.4")
    put_row(ws_rev, 19, "Defense France (Rafale France, MCO & Dev)", [1209.0, 1468.0, 1949.0, 1672.3, 1712.3] + def_fr_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 15 FY2025 AFR p.216 & H1 2026 Release p.4")
    put_row(ws_rev, 20, "Total Defense Revenue",
            [f"={get_column_letter(c)}18+{get_column_letter(c)}19" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_rev, 21, "Defense % of Total Revenue",
            [f"=IFERROR({get_column_letter(c)}20/{get_column_letter(c)}27,0)" for c in range(2, 12)],
            FMT_PCT, is_italic=True)
    put_row(ws_rev, 22, "Defense YoY Growth %",
            [None, "=C20/B20-1", "=D20/C20-1", "=E20/D20-1", "=F20/E20-1", "=G20/E20-1"] + [f"={get_column_letter(c)}20/{get_column_letter(c-1)}20-1" for c in range(8, 12)],
            FMT_PCT, is_italic=True)

    put_row(ws_rev, 23, "Falcon Civil & Mission Aircraft (incl. MRO)", [2104.0, 1821.0, 2275.0, 2780.7, 2897.7] + falc_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 15 FY2025 AFR p.216 & H1 2026 Release p.4")
    put_row(ws_rev, 24, "Falcon % of Total Revenue",
            [f"=IFERROR({get_column_letter(c)}23/{get_column_letter(c)}27,0)" for c in range(2, 12)],
            FMT_PCT, is_italic=True)
    put_row(ws_rev, 25, "Falcon YoY Growth %",
            [None, "=C23/B23-1", "=D23/C23-1", "=E23/D23-1", "=F23/E23-1", "=G23/E23-1"] + [f"={get_column_letter(c)}23/{get_column_letter(c-1)}23-1" for c in range(8, 12)],
            FMT_PCT, is_italic=True)

    put_row(ws_rev, 26, "IFRS FX Hedge Reclassification Adjustment", [20.9, 3.9, 0.0, 0.1, -6.4, 0.0, 0.0, 0.0, 0.0, 0.0],
            FMT_EUR_M, is_input=True, comment_text="Reconciles segment adjusted sales to audited IFRS Net Sales (Note 15)")
    put_row(ws_rev, 27, "Total Consolidated Net Sales (IFRS)",
            [f"={get_column_letter(c)}20+{get_column_letter(c)}23+{get_column_letter(c)}26" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)
    put_row(ws_rev, 28, "Total Consolidated Revenue YoY Growth %",
            [None, "=C27/B27-1", "=D27/C27-1", "=E27/D27-1", "=F27/E27-1", "=G27/E27-1"] + [f"={get_column_letter(c)}27/{get_column_letter(c-1)}27-1" for c in range(8, 12)],
            FMT_PCT, is_italic=True)

    # Section C: Revenue by Geography (Note 15: France vs Export)
    set_banner(ws_rev, 30, "C. CONSOLIDATED REVENUE BY GEOGRAPHY (NOTE 15, EUR MILLIONS)", 11)
    style_col_headers(ws_rev, 31, ["Geographic Region (Customer Destination)"] + PERIODS)
    # Historical Note 15: FY24 France=2001.0 / Export=4238.7; FY25 France=1702.6 / Export=5723.3
    # Forecast: France = Defense France + ~2% of Falcon; Export = Total - France (exact reconciliation!)
    put_row(ws_rev, 32, "France (Domestic Defense & Civil)",
            [1251.0, 1537.6, 2001.0, 1702.6, 1745.9] + [f"={get_column_letter(c)}19+0.015*{get_column_letter(c)}23" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 15 FY2025 AFR p.216 (France primarily French Government >10%)")
    put_row(ws_rev, 33, "Export (International Defense & Falcon)",
            [f"={get_column_letter(c)}27-{get_column_letter(c)}32" for c in range(2, 12)],
            FMT_EUR_M)
    put_row(ws_rev, 34, "Total Revenue by Geography",
            [f"={get_column_letter(c)}32+{get_column_letter(c)}33" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_rev, 35, "Export % of Consolidated Revenue",
            [f"=IFERROR({get_column_letter(c)}33/{get_column_letter(c)}34,0)" for c in range(2, 12)],
            FMT_PCT, is_italic=True)
    put_row(ws_rev, 36, "Reconciliation Check (Geography - Activity = 0)",
            [f"={get_column_letter(c)}34-{get_column_letter(c)}27" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (IFRS STATUTORY PRIMARY + ADJUSTED MEMO)
    # =========================================================================
    set_banner(ws_is, 1, "DASSAULT AVIATION S.A. (AM.PA) — CONSOLIDATED INCOME STATEMENT (IFRS PRIMARY & ADJUSTED MEMO, EUR MILLIONS)", 11, True)
    ws_is["A2"] = "Primary Basis: Audited Statutory IFRS (EUR Millions, except per-share in EUR) | Share-Based Payments & Profit-Sharing Fully Expensed | Thales Excluded from Core EBIT"
    ws_is["A2"].font = FONT_ITALIC

    set_banner(ws_is, 4, "A. STATUTORY CONSOLIDATED INCOME STATEMENT (IFRS)", 11)
    style_col_headers(ws_is, 5, ["Line Item (EUR Millions)"] + PERIODS)

    # Row 6: Net Sales (linked from Revenue Model Row 27)
    put_row(ws_is, 6, "Total Consolidated Net Sales (IFRS)",
            [f"='Revenue Model'!{get_column_letter(c)}27" for c in range(2, 12)],
            FMT_EUR_M, is_link=True, is_subtotal=True)
    put_row(ws_is, 7, "Revenue YoY Growth %",
            [None, "=C6/B6-1", "=D6/C6-1", "=E6/D6-1", "=F6/E6-1", "=G6/E6-1"] + [f"={get_column_letter(c)}6/{get_column_letter(c-1)}6-1" for c in range(8, 12)],
            FMT_PCT, is_italic=True)

    # Row 8: Cost of Revenue (IFRS: Net Sales - Gross Profit; historicals from yfinance/IFRS exact reconciliation)
    # Hist Gross Profit: FY22=2176.4 (31.3%), FY23=1818.6 (37.8%), FY24=2361.0 (37.8%), FY25=2489.2 (33.5%), LTM H1 26=2942.0 (33.7%)
    put_row(ws_is, 8, "Cost of Revenue & Production Costs (net of WIP)",
            [4773.5, 2986.3, 3878.7, 4936.7, 5787.5] + [f"={get_column_letter(c)}6*(1-Scenarios!{get_column_letter(c-4)}55)" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="IFRS purchases consumed net of WIP change & other revenue; forecast driven by Gross Margin [ASSUMPTION]")
    put_row(ws_is, 9, "Gross Profit",
            [f"={get_column_letter(c)}6-{get_column_letter(c)}8" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_is, 10, "Gross Margin %",
            [f"=IFERROR({get_column_letter(c)}9/{get_column_letter(c)}6,0)" for c in range(2, 12)],
            FMT_PCT, is_italic=True)

    # Operating Expenses (explicitly split into R&D, SG&A/Other [incl. SBC & Profit-Sharing], and D&A — zero double-counting!)
    # Hist R&D (Note 18): FY22=512.0, FY23=483.0, FY24=437.2, FY25=389.5, LTM H1 26 = 389.5 + 131.0 - 182.0 = 338.5
    # Hist D&A (IS line): FY22=174.5, FY23=174.4, FY24=186.1, FY25=206.1, LTM H1 26 = 212.0
    # Hist SG&A & Other Operating (balancing exact IFRS EBIT: GP - R&D - D&A - EBIT):
    # FY22: 2176.4 - 512.0 - 174.5 - 591.4 = 898.5
    # FY23: 1818.6 - 483.0 - 174.4 - 349.5 = 811.7
    # FY24: 2361.0 - 437.2 - 186.1 - 527.2 = 1210.5
    # FY25: 2489.2 - 389.5 - 206.1 - 639.2 = 1254.4
    # LTM H1 26: 2942.0 - 338.5 - 212.0 - 781.4 = 1610.1
    put_row(ws_is, 11, "Self-Financed Research & Development (R&D)",
            [512.0, 483.0, 437.2, 389.5, 338.5] + [f"={get_column_letter(c)}6*Scenarios!{get_column_letter(c-4)}56" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 18 FY2025 AFR p.217 & H1 2026 Release p.6 (primarily Falcon 10X)")
    put_row(ws_is, 12, "SG&A, Personnel, Profit-Sharing & Other OpEx (incl. SBC)",
            [898.5, 811.7, 1210.5, 1254.4, 1610.1] + [f"={get_column_letter(c)}6*Scenarios!{get_column_letter(c-4)}57" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Includes €5.5M IFRS 2 SBC & €204M French profit-sharing (FY25); expensed in Core EBIT")
    put_row(ws_is, 13, "Depreciation & Amortization (D&A)",
            [174.5, 174.4, 186.1, 206.1, 212.0] + [f"={get_column_letter(c)}6*Scenarios!{get_column_letter(c-4)}58" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Consolidated Income Statement FY2024–FY2025 AFR")
    put_row(ws_is, 14, "Total Operating Expenses",
            [f"=SUM({get_column_letter(c)}11:{get_column_letter(c)}13)" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)

    # Row 15: Operating Income (Core EBIT, ex-Thales)
    put_row(ws_is, 15, "Operating Income (Core EBIT, IFRS ex-Thales)",
            [f"={get_column_letter(c)}9-{get_column_letter(c)}14" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)
    put_row(ws_is, 16, "Core Operating Margin (EBIT %)",
            [f"=IFERROR({get_column_letter(c)}15/{get_column_letter(c)}6,0)" for c in range(2, 12)],
            FMT_PCT, is_italic=True)
    put_row(ws_is, 17, "Memo: Core EBITDA (IFRS EBIT + D&A, ex-Thales)",
            [f"={get_column_letter(c)}15+{get_column_letter(c)}13" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_is, 18, "Core EBITDA Margin %",
            [f"=IFERROR({get_column_letter(c)}17/{get_column_letter(c)}6,0)" for c in range(2, 12)],
            FMT_PCT, is_italic=True)

    # Non-Operating: Net Financial Income + Equity Associates (Thales)
    # Hist Net Financial Income (IFRS): FY22=14.6, FY23=211.6, FY24=199.9, FY25=143.2, LTM H1 26 = 143.2 + 54.9 - 78.3 = 119.8
    # Forecast Net Financial Income: Beginning Available Cash & ST Inv (~2.8% yield) - IFRS 15 financing component (~1.3% of beginning contract liabilities) -> non-circular!
    fin_fcst = [
        "=0.029*('Balance Sheet'!E15+'Balance Sheet'!E16)-0.007*'Balance Sheet'!E25",
    ] + [
        f"=0.028*('Balance Sheet'!{get_column_letter(c-1)}15+'Balance Sheet'!{get_column_letter(c-1)}16)-0.007*'Balance Sheet'!{get_column_letter(c-1)}25"
        for c in range(8, 12)
    ]
    put_row(ws_is, 19, "Net Financial Income / (Expense) (IFRS)",
            [14.6, 211.6, 199.9, 143.2, 119.8] + fin_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 19 FY2025 AFR (cash yield net of IFRS 15 contract financing component)")

    put_row(ws_is, 20, "Pre-Tax Income ex-Equity Associates (Core EBT)",
            [f"={get_column_letter(c)}15+{get_column_letter(c)}19" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)

    # Income Tax Expense (applied to Core EBT ex-Associates — Thales is equity-accounted post-tax!)
    # Hist IFRS Tax: FY22=-146.0, FY23=-134.3, FY24=-186.1, FY25=-261.7 (incl. -73.6 surcharge!), LTM H1 26 = -261.7 - 156.0 + 114.8 = -302.9
    put_row(ws_is, 21, "Income Tax Expense (IFRS)",
            [-146.0, -134.3, -186.1, -261.7, -302.9] + [f"=-MAX(0,{get_column_letter(c)}20)*Scenarios!{get_column_letter(c-4)}60" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 20 FY2025 AFR p.219 (incl. -€73.6M French corporate tax surcharge in FY25)")
    put_row(ws_is, 22, "Effective Tax Rate (on EBT ex-Associates)",
            [f"=IFERROR(-{get_column_letter(c)}21/{get_column_letter(c)}20,0)" for c in range(2, 12)],
            FMT_PCT, is_italic=True)

    # Share in Net Income of Equity Associates (Thales 26.65% + Other, Post-Tax)
    # Hist IFRS: FY22=256.2, FY23=266.5, FY24=382.9, FY25=456.4, LTM H1 26 = 456.4 + 133.6 - 185.2 = 404.8
    # Forecast: Thales IFRS NI contribution grows conservatively at 8.5%/8%/7.5%/7%/6.5% from FY25 base (Base Case; Bear 4%; Bull 11%)
    thales_ni_fcst = [
        "=E23*(1+CHOOSE(INT(Case),0.02,0.08,0.12))",
        "=G23*(1+CHOOSE(INT(Case),0.04,0.085,0.11))",
        "=H23*(1+CHOOSE(INT(Case),0.04,0.08,0.10))",
        "=I23*(1+CHOOSE(INT(Case),0.04,0.075,0.095))",
        "=J23*(1+CHOOSE(INT(Case),0.04,0.07,0.09))",
    ]
    put_row(ws_is, 23, "Share in Net Income of Equity Associates (Thales 26.65% + Other)",
            [256.2, 266.5, 382.9, 456.4, 404.8] + thales_ni_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 5 FY2025 AFR p.203 (Thales 26.65% post-tax IFRS share; excluded from Core EBIT & DCF UFCF)")

    put_row(ws_is, 24, "Consolidated Net Income (IFRS)",
            [f"={get_column_letter(c)}20+{get_column_letter(c)}21+{get_column_letter(c)}23" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_is, 25, "Less: Net Income Attributable to Non-Controlling Interests",
            [0.0, 0.0, 0.0, 0.1, 1.2, 0.0, 0.0, 0.0, 0.0, 0.0],
            FMT_EUR_M, is_input=True, comment_text="DRAL 49% minority share consolidated from FY2025")
    put_row(ws_is, 26, "Net Income Attributable to Owners of the Parent (IFRS)",
            [f"={get_column_letter(c)}24+{get_column_letter(c)}25" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)
    put_row(ws_is, 27, "IFRS Net Margin % (incl. Thales Associates)",
            [f"=IFERROR({get_column_letter(c)}26/{get_column_letter(c)}6,0)" for c in range(2, 12)],
            FMT_PCT, is_italic=True)

    # Share Count & EPS
    # Hist Diluted Avg Shares (Note 21): FY22=83.135M, FY23=80.910M, FY24=78.459M, FY25=78.065M, LTM H1 26=77.750M
    # Current Oct 31, 2026 Diluted = 76.287M -> FY26E avg ~77.00M, then gradual buyback retirement (-0.6M/yr -> 74.6M by FY30E)
    put_row(ws_is, 28, "Weighted Average Diluted Shares (Millions)",
            [83.135, 80.910, 78.459, 78.065, 77.750, 77.000, 76.100, 75.500, 75.000, 74.500],
            FMT_SH, is_input=True, comment_text="Source: Note 21 FY2025 AFR; Oct 31, 2026 AMF shares=76.287M diluted; modest ongoing buybacks [ASSUMPTION]")
    put_row(ws_is, 29, "Diluted EPS (IFRS, EUR/share)",
            [f"=IFERROR({get_column_letter(c)}26/{get_column_letter(c)}28,0)" for c in range(2, 12)],
            FMT_PX, is_total=True)

    # Section B: Non-IFRS / Adjusted Reconciliation Memo (Per Research Integrity Rule 4)
    set_banner(ws_is, 31, "B. NON-IFRS / ADJUSTED RECONCILIATION MEMO (MANAGEMENT APMs — EXPLICITLY SEPARATED)", 11)
    style_col_headers(ws_is, 32, ["Adjusted Metric / Reconciliation Item"] + PERIODS)
    # Hist Adj Net Income: FY22=830.0, FY23=886.3, FY24=1056.3, FY25=1061.3, LTM H1 26=1172.6 (1061.3 + 497.5 - 386.1)
    # Hist Thales PPA & Thales Adjustments: FY22=113.8, FY23=192.9, FY24=132.4, FY25=83.9, LTM H1 26=168.0
    put_row(ws_is, 33, "Thales Non-IFRS Adjustments + PPA & FX MTM Add-Back",
            [113.8, 192.9, 132.4, 83.9, 168.0, 125.0, 115.0, 110.0, 105.0, 100.0],
            FMT_EUR_M, is_input=True, comment_text="Source: FY2024–FY2025 AFR Sec. 1.1.3 & H1 2026 Release Appendix 2; forecast Thales PPA [ASSUMPTION]")
    put_row(ws_is, 34, "Adjusted Net Income Attributable to Parent (Non-IFRS)",
            [f"={get_column_letter(c)}26+{get_column_letter(c)}33" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_is, 35, "Adjusted Diluted EPS (Non-IFRS, EUR/share)",
            [f"=IFERROR({get_column_letter(c)}34/{get_column_letter(c)}28,0)" for c in range(2, 12)],
            FMT_PX, is_subtotal=True)
    put_row(ws_is, 36, "Memo: Core Net Income ex-Thales (IFRS)",
            [f"={get_column_letter(c)}26-{get_column_letter(c)}23" for c in range(2, 12)],
            FMT_EUR_M, is_italic=True)
    put_row(ws_is, 37, "Memo: Share-Based Compensation Expense (IFRS 2, Expensed in EBIT)",
            [4.8, 5.5, 5.9, 5.5, 5.8, 6.2, 6.6, 7.0, 7.4, 7.8],
            FMT_EUR_M, is_input=True, comment_text="Source: Note 10.4 FY2025 AFR p.210 (performance shares; zero stock options); NOT added back to EBIT/UFCF")
    put_row(ws_is, 38, "Memo: Dividend per Share Paid (EUR/share)",
            [2.49, 3.00, 3.37, 4.72, 4.78, 4.78, 5.20, 5.75, 6.35, 6.90],
            FMT_PX, is_input=True, comment_text="Source: Note 10.3 FY2025 AFR p.210 (~35% payout of Adjusted NI); FY26 paid=€4.78; FY27E-30E [ASSUMPTION]")

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build structure alongside CF so exact links lock!)
    # =========================================================================
    set_banner(ws_bs, 1, "DASSAULT AVIATION S.A. (AM.PA) — CONSOLIDATED BALANCE SHEET (IFRS, EUR MILLIONS)", 11, True)
    ws_bs["A2"] = "Audited Historical Balance Sheets (FY2022A–FY2025A per AFR; H1 2026A per July 22, 2026 Release) | Balance Check = 0.00 Every Period"
    ws_bs["A2"].font = FONT_ITALIC

    set_banner(ws_bs, 4, "ASSETS (EUR MILLIONS)", 11)
    style_col_headers(ws_bs, 5, ["Balance Sheet Line Item"] + PERIODS)

    # Non-Current Assets (Rows 6..11, Subtotal Row 12)
    put_row(ws_bs, 6, "Goodwill",
            [72.3, 66.0, 66.0, 112.6, 112.6] + [f"={get_column_letter(c-1)}6" if c > 7 else "=E6" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Consolidated BS FY2024–FY2025 AFR (DRAL acquisition added €46.7M in FY25)")
    put_row(ws_bs, 7, "Intangible Assets",
            [48.4, 88.9, 100.3, 111.0, 115.0] + [f"={get_column_letter(c-1)}7" if c > 7 else "=E7" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Consolidated BS FY2024–FY2025 AFR")
    # Net PP&E rolls forward cleanly: Prior Net PP&E + CapEx - D&A!
    ppe_fcst = ["=E8+ABS('Cash Flow Statement'!G17)-'Income Statement'!G13"] + [
        f"={get_column_letter(c-1)}8+ABS('Cash Flow Statement'!{get_column_letter(c)}17)-'Income Statement'!{get_column_letter(c)}13"
        for c in range(8, 12)
    ]
    put_row(ws_bs, 8, "Property, Plant & Equipment (Net PP&E)",
            [1201.5, 1414.9, 1609.2, 1602.9, 1625.0] + ppe_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Consolidated BS FY2024–FY2025 AFR; forecast rolls forward +CapEx -D&A")
    # Equity Associates (Thales Carrying Value): Rolls forward Prior + Share in NI - Thales Dividends Received!
    eq_assoc_fcst = ["=E9+'Income Statement'!G23-'Cash Flow Statement'!G8"] + [
        f"={get_column_letter(c-1)}9+'Income Statement'!{get_column_letter(c)}23-'Cash Flow Statement'!{get_column_letter(c)}8"
        for c in range(8, 12)
    ]
    put_row(ws_bs, 9, "Equity Associates (Thales 26.65% Carrying Value + Other)",
            [2351.1, 2680.7, 2909.6, 3024.3, 2980.0] + eq_assoc_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 5 FY2025 AFR p.203 (Book carrying value €3,024M vs Live MTM €13,097M!)")
    put_row(ws_bs, 10, "Other Non-Current Financial Assets & Deferred Tax Assets",
            [571.3, 500.3, 553.3, 535.9, 530.0] + [f"={get_column_letter(c-1)}10" if c > 7 else "=E10" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Consolidated BS FY2024–FY2025 AFR (Other NC Fin Assets + DTA)")
    put_row(ws_bs, 11, "Total Non-Current Assets",
            [f"=SUM({get_column_letter(c)}6:{get_column_letter(c)}10)" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)

    # Current Assets (Rows 12..16, Subtotal Row 17)
    # Historical Inventories & WIP: FY22=3922.2, FY23=5258.3, FY24=6723.9, FY25=7451.1, H1 26=8207.0 (H1 Release p.7!)
    # Forecast Inventories & WIP: scales down gradually as % of revenue (from ~100% in FY25 to ~72% by FY30 as Rafale deliveries turn WIP into sales!)
    inv_fcst = [f"='Income Statement'!{get_column_letter(c)}6*{pct}" for c, pct in zip(range(7, 12), [0.92, 0.86, 0.80, 0.75, 0.72])]
    put_row(ws_bs, 12, "Inventories & Work-in-Progress (WIP)",
            [3922.2, 5258.3, 6723.9, 7451.1, 8207.0] + inv_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: FY2024–FY2025 AFR & H1 2026 Release p.7 (€8,207M as of June 30, 2026)")

    # Trade Receivables & Contract Assets (FY22=1681.1+103.6, FY23=1444.6+37.0+58.7, FY24=1941.3+82.2+2.0, FY25=1953.1+161.1+66.9=2181.1, H1 26=2350.0)
    rec_fcst = [f"='Income Statement'!{get_column_letter(c)}6*0.26" for c in range(7, 12)]
    put_row(ws_bs, 13, "Trade Receivables, Contract Assets & Other Current Assets",
            [1807.8, 1540.3, 2025.5, 2181.1, 2328.4] + rec_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Consolidated BS FY2024–FY2025 AFR (Trade Rec + Contract Assets + Derivatives)")

    # Advances & Progress Payments Paid to Suppliers (FY22=2938.4, FY23=4566.7, FY24=6641.6, FY25=8436.6, H1 26=9100.0)
    # Scales with Rafale sub-contractor activity (Thales/Safran prepayments)
    adv_paid_fcst = [f"='Income Statement'!{get_column_letter(c)}6*{pct}" for c, pct in zip(range(7, 12), [1.04, 0.96, 0.88, 0.82, 0.78])]
    put_row(ws_bs, 14, "Advances & Progress Payments Paid to Suppliers",
            [2938.4, 4566.7, 6641.6, 8436.6, 9100.0] + adv_paid_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 14 FY2025 AFR p.216 (primarily advances paid to Thales & Safran on Rafale Export)")

    # Other Current Financial Assets (Time deposits >3m, Treasury notes, UCITS — part of Available Cash!)
    # Held steady at FY25/H1 26 level in forecast (cash flows sweep through Cash & Equivalents so Ending Cash ties cleanly!)
    put_row(ws_bs, 15, "Other Current Financial Assets (Time Deposits & UCITS)",
            [5646.0, 5914.0, 6874.0, 7474.0, 7950.0, 7474.0, 7474.0, 7474.0, 7474.0, 7474.0],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Note 9.2 FY2025 AFR p.208 (liquid marketable investments included in Available Cash)")

    # Cash & Cash Equivalents (Linked live to Cash Flow Statement Ending Cash for FY26E–FY30E!)
    put_row(ws_bs, 16, "Cash & Cash Equivalents",
            [3980.5, 1457.6, 1611.4, 1965.1, 2165.0] + [f"='Cash Flow Statement'!{get_column_letter(c)}27" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, is_link=True, comment_text="Source: Note 9.1 FY2025 AFR; H1 2026 Cash+ST Inv=€10,115M; Forecast linked from CF")

    put_row(ws_bs, 17, "Total Current Assets",
            [f"=SUM({get_column_letter(c)}12:{get_column_letter(c)}16)" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_bs, 18, "TOTAL ASSETS",
            [f"={get_column_letter(c)}11+{get_column_letter(c)}17" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)

    # Liabilities & Equity (Rows 20..36)
    set_banner(ws_bs, 20, "LIABILITIES & SHAREHOLDERS' EQUITY (EUR MILLIONS)", 11)
    # Non-Current Liabilities: LT Debt & Leases (Row 21), Deferred Tax Liab (Row 22), Total NC Liab (Row 23)
    put_row(ws_bs, 21, "Long-Term Borrowings & Lease Liabilities",
            [190.7, 207.8, 182.2, 174.2, 173.0, 174.2, 174.2, 174.2, 174.2, 174.2],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Note 11 FY2025 AFR p.211 (€157.9M LT IFRS 16 leases + €16.3M locked-in profit-sharing; €0 bank debt)")
    put_row(ws_bs, 22, "Deferred Tax Liabilities",
            [3.0, 2.4, 1.8, 1.9, 1.9, 1.9, 1.9, 1.9, 1.9, 1.9],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Consolidated BS FY2024–FY2025 AFR")
    put_row(ws_bs, 23, "Total Non-Current Liabilities",
            [f"={get_column_letter(c)}21+{get_column_letter(c)}22" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)

    # Current Liabilities:
    # Row 24: Short-Term Borrowings & Current Lease Liabilities
    put_row(ws_bs, 24, "Short-Term Borrowings & Current Lease Liabilities",
            [43.0, 54.6, 55.6, 28.8, 28.0, 28.8, 28.8, 28.8, 28.8, 28.8],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Note 11 FY2025 AFR p.211 (Total Debt + Leases = €203.1M YE25 / €201.0M H1 26)")

    # Row 25: Contract Liabilities (Customer Advances Received on Orders — Rafale & Falcon!)
    # H1 26: €23,966.0M - €9,100.0M Advances Paid = €14,866.0M Net Advances Received EXACT (per H1 2026 Release p.7!)
    cl_fcst = [
        "=E25+Scenarios!C61+(G12-E12)+(G13-E13)+(G14-E14)-(G26-E26)-(G27-E27)",
    ] + [
        f"={get_column_letter(c-1)}25+Scenarios!{get_column_letter(c-4)}61+({get_column_letter(c)}12-{get_column_letter(c-1)}12)+({get_column_letter(c)}13-{get_column_letter(c-1)}13)+({get_column_letter(c)}14-{get_column_letter(c-1)}14)-({get_column_letter(c)}26-{get_column_letter(c-1)}26)-({get_column_letter(c)}27-{get_column_letter(c-1)}27)"
        for c in range(8, 12)
    ]
    put_row(ws_bs, 25, "Contract Liabilities (Customer Advances & Prepayments)",
            [12872.6, 14206.3, 18836.1, 22806.5, 23966.0] + cl_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 14 FY2025 AFR p.215 (€22,807M YE25); H1 26 = €14,866M net advances + €9,100M paid")

    # Row 26: Trade Payables, Tax & Social Security Liabilities & Derivatives
    pay_fcst = [f"='Income Statement'!{get_column_letter(c)}6*0.22" for c in range(7, 12)]
    put_row(ws_bs, 26, "Trade Payables, Tax/Social & Other Current Liabilities",
            [1698.6, 1655.6, 2102.4, 1685.4, 2833.1] + pay_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Consolidated BS FY2024–FY2025 AFR (Trade Payables + Tax/Social + Derivatives)")

    # Row 27: Provisions for Contingencies & Charges (Warranty, Contract Risks, Pensions)
    prov_fcst = [f"='Income Statement'!{get_column_letter(c)}6*0.18" for c in range(7, 12)]
    put_row(ws_bs, 27, "Provisions for Contingencies & Charges",
            [1726.1, 1619.2, 1604.7, 1534.1, 1550.0] + prov_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 12 FY2025 AFR p.212 (Warranty €827M + Contract Risks €671M + Pensions €23M)")

    put_row(ws_bs, 28, "Total Current Liabilities",
            [f"=SUM({get_column_letter(c)}24:{get_column_letter(c)}27)" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_bs, 29, "TOTAL LIABILITIES",
            [f"={get_column_letter(c)}23+{get_column_letter(c)}28" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)

    # Shareholders' Equity (Rows 30..35)
    put_row(ws_bs, 30, "Share Capital",
            [66.8, 64.6, 62.9, 62.7, 62.2, 62.7, 62.7, 62.7, 62.7, 62.7],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Note 10.1 FY2025 AFR (€0.80 par value)")
    # Retained Earnings & Reserves roll-forward: Prior + Net Income Attributable to Parent - Dividends Paid + SBC
    re_fcst = [
        "=E31+'Income Statement'!G26+'Cash Flow Statement'!G22+'Income Statement'!G37",
    ] + [
        f"={get_column_letter(c-1)}31+'Income Statement'!{get_column_letter(c)}26+'Cash Flow Statement'!{get_column_letter(c)}22+'Income Statement'!{get_column_letter(c)}37"
        for c in range(8, 12)
    ]
    put_row(ws_bs, 31, "Consolidated Reserves, Retained Earnings & AOCI",
            [6019.6, 5972.7, 6324.7, 6794.2, 6691.3] + re_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Consolidated BS FY2024–FY2025 AFR; rolls forward +NI -Dividends +SBC")
    # Treasury Shares roll-forward: Prior - Buybacks (negative equity line)
    tr_fcst = ["=E32-'Cash Flow Statement'!G21"] + [
        f"={get_column_letter(c-1)}32-'Cash Flow Statement'!{get_column_letter(c)}21" for c in range(8, 12)
    ]
    put_row(ws_bs, 32, "Treasury Shares",
            [-80.9, -295.5, -55.6, -200.7, -200.0] + tr_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 10.2 FY2025 AFR; forecast rolls forward share repurchases")
    put_row(ws_bs, 33, "Non-Controlling Interests (NCI)",
            [0.0, 0.0, 0.0, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5, 7.5],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Consolidated BS FY2025 AFR (DRAL 49% minority stake)")
    put_row(ws_bs, 34, "TOTAL SHAREHOLDERS' EQUITY (incl. NCI)",
            [f"=SUM({get_column_letter(c)}30:{get_column_letter(c)}33)" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_bs, 35, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY",
            [f"={get_column_letter(c)}29+{get_column_letter(c)}34" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)
    put_row(ws_bs, 36, "BALANCE SHEET CHECK (Assets - L&E = 0.00)",
            [f"=ROUND({get_column_letter(c)}18-{get_column_letter(c)}35,2)" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)

    # Memo Block: Available Cash vs Customer-Advance Float
    set_banner(ws_bs, 38, "MEMO: AVAILABLE CASH & CUSTOMER-ADVANCE FLOAT DECOMPOSITION (EUR MILLIONS)", 11)
    put_row(ws_bs, 39, "Total Cash & Short-Term Financial Assets",
            [f"={get_column_letter(c)}15+{get_column_letter(c)}16" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_bs, 40, "Total Borrowings & Financial Debt (incl. IFRS 16 Leases)",
            [f"={get_column_letter(c)}21+{get_column_letter(c)}24" for c in range(2, 12)],
            FMT_EUR_M)
    put_row(ws_bs, 41, "Net Cash (Cash & ST Inv - Total Debt incl. Leases)",
            [f"={get_column_letter(c)}39-{get_column_letter(c)}40" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_bs, 42, "Net Customer Advances Received (Contract Liab - Advances Paid)",
            [f"={get_column_letter(c)}25-{get_column_letter(c)}14" for c in range(2, 12)],
            FMT_EUR_M)
    put_row(ws_bs, 43, "Net Customer-Advance Float (Net Advances - Inventories/WIP)",
            [f"={get_column_letter(c)}42-{get_column_letter(c)}12" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)
    put_row(ws_bs, 44, "Implied Unencumbered Surplus Cash (Cash & ST Inv - Net Float)",
            [f"={get_column_letter(c)}39-MAX(0,{get_column_letter(c)}43)" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% INTEGRATED WITH IS & BS)
    # =========================================================================
    set_banner(ws_cf, 1, "DASSAULT AVIATION S.A. (AM.PA) — CONSOLIDATED CASH FLOW STATEMENT (IFRS, EUR MILLIONS)", 11, True)
    ws_cf["A2"] = "Audited Historicals FY2022A–FY2025A per AFR | LTM H1 2026A Estimated from H1 Cash Bridge | Ending Cash Ties 0.00 to Balance Sheet"
    ws_cf["A2"].font = FONT_ITALIC

    set_banner(ws_cf, 4, "I. CASH FLOW FROM OPERATING ACTIVITIES (EUR MILLIONS)", 11)
    style_col_headers(ws_cf, 5, ["Cash Flow Line Item"] + PERIODS)

    put_row(ws_cf, 6, "Consolidated Net Income (IFRS)",
            [f"='Income Statement'!{get_column_letter(c)}24" for c in range(2, 12)],
            FMT_EUR_M, is_link=True)
    put_row(ws_cf, 7, "Less: Share in Net Income of Equity Associates (Non-Cash)",
            [f"=-'Income Statement'!{get_column_letter(c)}23" for c in range(2, 12)],
            FMT_EUR_M, is_link=True)
    # Dividends received from Thales (~45% of Thales IFRS NI; hist Note 5.2: FY24=196.4, FY25=215.5)
    put_row(ws_cf, 8, "Plus: Dividends Received from Equity Associates (Thales)",
            [140.0, 167.7, 196.4, 215.5, 225.0] + [f"='Income Statement'!{get_column_letter(c)}23*0.46" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 5.2 FY2025 AFR p.203 (€215.5M in FY25; ~46% cash dividend conversion of Thales share)")
    put_row(ws_cf, 9, "Plus: Depreciation & Amortization (D&A)",
            [f"='Income Statement'!{get_column_letter(c)}13" for c in range(2, 12)],
            FMT_EUR_M, is_link=True)
    put_row(ws_cf, 10, "Plus: Share-Based Compensation (Non-Cash)",
            [f"='Income Statement'!{get_column_letter(c)}37" for c in range(2, 12)],
            FMT_EUR_M, is_link=True)
    # Other Non-Cash & Tax Timing (historical exact reconciliation to audited CFO before NWC)
    # Check FY25: NI 977.2 - EqAssoc 456.4 + Div 215.5 + D&A 206.1 + SBC 5.5 = 947.9; Audited CFO ex-NWC = 1122.5 - 255.4 taxes paid = 867.1 -> Other = -80.8
    # Check FY24: 923.8 - 382.9 + 196.4 + 186.1 + 5.9 = 929.3; Audited CFO ex-NWC = 1142.4 - 207.1 = 935.3 -> Other = +6.0
    # Check FY23: 693.4 - 266.5 + 167.7 + 174.4 + 5.5 = 774.5; Audited CFO ex-NWC = 748.4 - 101.6 = 646.8 -> Other = -127.7
    # Check FY22: 716.2 - 256.2 + 140.0 + 174.5 + 4.8 = 779.3; Audited CFO ex-NWC = 5110.0 - 4354.0 = 756.0 -> Other = -23.3
    put_row(ws_cf, 11, "Other Non-Cash Adjustments & Tax Cash Timing",
            [-23.3, -127.7, 6.0, -80.8, -45.0, 0.0, 0.0, 0.0, 0.0, 0.0],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Reconciles historical IFRS non-cash provisions, FV derivatives, & tax timing to audited CFO")

    # Change in Operating Working Capital & Customer Advances (Linked live to BS deltas in forecast!)
    nwc_fcst = [
        "=-('Balance Sheet'!G12-'Balance Sheet'!E12)-('Balance Sheet'!G13-'Balance Sheet'!E13)-('Balance Sheet'!G14-'Balance Sheet'!E14)+('Balance Sheet'!G25-'Balance Sheet'!E25)+('Balance Sheet'!G26-'Balance Sheet'!E26)+('Balance Sheet'!G27-'Balance Sheet'!E27)",
    ] + [
        f"=-('Balance Sheet'!{get_column_letter(c)}12-'Balance Sheet'!{get_column_letter(c-1)}12)-('Balance Sheet'!{get_column_letter(c)}13-'Balance Sheet'!{get_column_letter(c-1)}13)-('Balance Sheet'!{get_column_letter(c)}14-'Balance Sheet'!{get_column_letter(c-1)}14)+('Balance Sheet'!{get_column_letter(c)}25-'Balance Sheet'!{get_column_letter(c-1)}25)+('Balance Sheet'!{get_column_letter(c)}26-'Balance Sheet'!{get_column_letter(c-1)}26)+('Balance Sheet'!{get_column_letter(c)}27-'Balance Sheet'!{get_column_letter(c-1)}27)"
        for c in range(8, 12)
    ]
    put_row(ws_cf, 12, "Change in Working Capital & Customer Advances (ΔNWC)",
            [4354.0, -1319.4, 945.7, 981.4, 1150.0] + nwc_fcst,
            FMT_EUR_M, hist_count=5, comment_text="Source: Cash Flow Statement FY2024–FY2025 AFR; Forecast ties live to Balance Sheet deltas")

    put_row(ws_cf, 13, "Cash Flow from Operating Activities (CFO)",
            [f"=SUM({get_column_letter(c)}6:{get_column_letter(c)}12)" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)

    # II. Investing Activities
    set_banner(ws_cf, 15, "II. CASH FLOW FROM INVESTING ACTIVITIES (EUR MILLIONS)", 11)
    # Hist CapEx (neg): FY22=-175.0, FY23=-345.6, FY24=-345.9, FY25=-194.7, LTM H1 26=-215.0
    put_row(ws_cf, 17, "Capital Expenditures (PP&E & Intangibles)",
            [-175.0, -345.6, -345.9, -194.7, -215.0] + [f"=-'Income Statement'!{get_column_letter(c)}6*Scenarios!{get_column_letter(c-4)}59" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Cash Flow Statement FY2024–FY2025 AFR; Forecast driven by CapEx % of Revenue [ASSUMPTION]")
    put_row(ws_cf, 18, "Net Change in Current Financial Assets & Other Investing",
            [-4710.5, -532.2, -919.0, -646.1, -600.0, 0.0, 0.0, 0.0, 0.0, 0.0],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Cash Flow Statement FY2024–FY2025 AFR (includes net UCITS/time deposit subscriptions & €302M Thales purchase in FY23)")
    put_row(ws_cf, 19, "Cash Flow from Investing Activities (CFI)",
            [f"={get_column_letter(c)}17+{get_column_letter(c)}18" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)

    # III. Financing Activities
    set_banner(ws_cf, 20, "III. CASH FLOW FROM FINANCING ACTIVITIES (EUR MILLIONS)", 11)
    # Buybacks (positive number in row 21? No, let's keep CFF outflows negative as standard, and BS Treasury row uses +CF!
    # Wait: above on BS Row 32 we wrote `=E32-'Cash Flow Statement'!G21` and Row 31 `-'Cash Flow Statement'!G22`!
    # Let's make sure signs match 100%!
    # Standard CF sign convention: outflows are NEGATIVE in CFF! So let's update BS Row 31 & 32 right after to ADD negative CF values (`+CF!G22`, `+CF!G21`) — super clean!
    put_row(ws_cf, 21, "Share Repurchases (Treasury Shares)",
            [-53.4, -660.3, -154.9, -183.6, -240.0, -250.0, -200.0, -200.0, -200.0, -200.0],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Cash Flow Statement FY2024–FY2025 AFR; Forecast steady €200M/yr buybacks [ASSUMPTION]")
    put_row(ws_cf, 22, "Dividends Paid to Shareholders",
            [-207.2, -245.6, -264.7, -369.2, -371.5] + [f"=-'Income Statement'!{get_column_letter(c)}38*'Income Statement'!{get_column_letter(c)}28" for c in range(7, 12)],
            FMT_EUR_M, hist_count=5, comment_text="Source: Note 10.3 FY2025 AFR (FY26 paid €4.78/sh = ~€368M); Forecast DPS * Diluted Shares")
    put_row(ws_cf, 23, "Net Debt / Lease Principal Repayments",
            [-38.8, -58.6, -60.0, -61.1, -60.0, 0.0, 0.0, 0.0, 0.0, 0.0],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Cash Flow Statement FY2024–FY2025 AFR (lease renewals offset principal repayments in steady state)")
    put_row(ws_cf, 24, "Cash Flow from Financing Activities (CFF)",
            [f"=SUM({get_column_letter(c)}21:{get_column_letter(c)}23)" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)

    # Fix BS Row 31 & 32 sign links so adding negative CFF Dividends & Buybacks rolls equity forward cleanly!
    ws_bs["G31"] = "=E31+'Income Statement'!G26+'Cash Flow Statement'!G22+'Income Statement'!G37"
    ws_bs["G32"] = "=E32+'Cash Flow Statement'!G21"
    for c in range(8, 12):
        prev = get_column_letter(c - 1)
        curr = get_column_letter(c)
        ws_bs[f"{curr}31"] = f"={prev}31+'Income Statement'!{curr}26+'Cash Flow Statement'!{curr}22+'Income Statement'!{curr}37"
        ws_bs[f"{curr}32"] = f"={prev}32+'Cash Flow Statement'!{curr}21"

    # Cash Roll-Forward
    put_row(ws_cf, 25, "FX Impact & Other on Cash & Equivalents",
            [32.8, -7.9, 17.2, -40.1, -86.1, 0.0, 0.0, 0.0, 0.0, 0.0],
            FMT_EUR_M, hist_count=5, is_input=True, comment_text="Source: Cash Flow Statement FY2024–FY2025 AFR (exact reconciliation to BS ending cash)")
    put_row(ws_cf, 26, "Beginning Cash & Cash Equivalents",
            [4022.6, 3980.5, 1457.6, 1611.4, 1591.5, "=E27", "=G27", "=H27", "=I27", "=J27"],
            FMT_EUR_M, hist_count=5, comment_text="Source: Cash Flow Statement FY2024–FY2025 AFR")
    put_row(ws_cf, 27, "Ending Cash & Cash Equivalents",
            [f"={get_column_letter(c)}26+{get_column_letter(c)}13+{get_column_letter(c)}19+{get_column_letter(c)}24+{get_column_letter(c)}25" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)
    put_row(ws_cf, 28, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)",
            [f"=ROUND({get_column_letter(c)}27-'Balance Sheet'!{get_column_letter(c)}16,2)" for c in range(2, 12)],
            FMT_EUR_M, is_subtotal=True)

    # Free Cash Flow Memo (Strictly CFO - |CapEx| for INV.FCF_MATH!)
    set_banner(ws_cf, 30, "MEMO: FREE CASH FLOW SUMMARY (EUR MILLIONS)", 11)
    put_row(ws_cf, 31, "Free Cash Flow (CFO - CapEx)",
            [f"={get_column_letter(c)}13+{get_column_letter(c)}17" for c in range(2, 12)],
            FMT_EUR_M, is_total=True)
    put_row(ws_cf, 32, "Free Cash Flow Margin %",
            [f"=IFERROR({get_column_letter(c)}31/'Income Statement'!{get_column_letter(c)}6,0)" for c in range(2, 12)],
            FMT_PCT, is_italic=True)

    # =========================================================================
    # TAB 6: WACC (EUR GROSS-CAPITALIZATION WACC BUILD)
    # =========================================================================
    set_banner(ws_wacc, 1, "DASSAULT AVIATION S.A. (AM.PA) — WEIGHTED AVERAGE COST OF CAPITAL (EUR WACC)", 5, True)
    ws_wacc["A2"] = "Currency-Matched EUR WACC | Gross Capitalization Weights (E + D + P, ex-NCI) | As of November 27, 2026"
    ws_wacc["A2"].font = FONT_ITALIC
    style_col_headers(ws_wacc, 4, ["Component", "Symbol", "Value", "Unit", "Source / Methodology"])

    # Cost of Equity (Rows 6..11)
    set_banner(ws_wacc, 5, "A. COST OF EQUITY (CAPM — EUR DENOMINATED)", 5)
    wacc_ke_rows = [
        (6, "Risk-Free Rate (German 10Y Bund)", "Rf", 0.0326, FMT_PCT2, "%", "German 10Y Bund close 3.26% on 2026-11-26/27 (Goldwasser Exchange / Trading Economics)", True),
        (7, "Core Aerospace Operational Beta", "Beta", 0.95, FMT_DEC2, "x", "Blume/peer-adjusted operational beta (Safran 0.94, Airbus 0.86, Textron 0.88; raw AM.PA 0.39 distorted by €10B cash) [ASSUMPTION]", True),
        (8, "Equity Risk Premium (Western Europe + France Risk)", "ERP", 0.0600, FMT_PCT2, "%", "5.00% Western Europe ERP (Damodaran) + 1.00% France OAT-Bund fiscal/surtax & GIMD minority risk premium [ASSUMPTION]", True),
        (9, "Cost of Equity (CAPM: Rf + Beta * ERP)", "Ke", "=C6+C7*C8", FMT_PCT2, "%", "Live CAPM formula", False),
    ]
    for r, lbl, sym, val, fmt, unit, src, is_inp in wacc_ke_rows:
        ws_wacc.cell(row=r, column=1, value=lbl).font = FONT_BOLD if not is_inp else FONT_FORMULA
        ws_wacc.cell(row=r, column=2, value=sym).alignment = Alignment(horizontal="center")
        c = ws_wacc.cell(row=r, column=3, value=val)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right")
        c.font = FONT_INPUT if is_inp else FONT_BOLD
        c.fill = INPUT_FILL if is_inp else TOTAL_FILL
        if is_inp: c.comment = cmt(src)
        ws_wacc.cell(row=r, column=4, value=unit).alignment = Alignment(horizontal="center")
        ws_wacc.cell(row=r, column=5, value=src).font = FONT_ITALIC

    # Cost of Debt & Preferred (Rows 12..17)
    set_banner(ws_wacc, 11, "B. AFTER-TAX COST OF DEBT & PREFERRED STOCK", 5)
    wacc_kd_rows = [
        (12, "Pre-Tax Cost of Debt (EUR Investment-Grade Proxy)", "Kd", 0.0490, FMT_PCT2, "%", "German 10Y Bund (3.26%) + 164 bps French AA-/A+ industrial spread; Dassault has €0 bank debt [ASSUMPTION]", True),
        (13, "French Statutory Marginal Corporate Tax Rate", "t", 0.2583, FMT_PCT2, "%", "Note 20.3 FY2025 AFR p.219 (25.83% standard French statutory rate ex-temporary surtax)", True),
        (14, "After-Tax Cost of Debt (Kd * (1 - t))", "Kd_at", "=C12*(1-C13)", FMT_PCT2, "%", "Live after-tax debt cost", False),
        (15, "Cost of Preferred Stock", "Kp", 0.0000, FMT_PCT2, "%", "Dassault Aviation has €0M preferred stock", True),
    ]
    for r, lbl, sym, val, fmt, unit, src, is_inp in wacc_kd_rows:
        ws_wacc.cell(row=r, column=1, value=lbl).font = FONT_BOLD if not is_inp else FONT_FORMULA
        ws_wacc.cell(row=r, column=2, value=sym).alignment = Alignment(horizontal="center")
        c = ws_wacc.cell(row=r, column=3, value=val)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right")
        c.font = FONT_INPUT if is_inp else FONT_BOLD
        c.fill = INPUT_FILL if is_inp else TOTAL_FILL
        if is_inp: c.comment = cmt(src)
        ws_wacc.cell(row=r, column=4, value=unit).alignment = Alignment(horizontal="center")
        ws_wacc.cell(row=r, column=5, value=src).font = FONT_ITALIC

    # Gross Capitalization Structure (Rows 18..26) — Linked live from DCF Market Inputs!
    set_banner(ws_wacc, 17, "C. GROSS CAPITALIZATION WEIGHTS (E + D + P — NEVER NET DEBT)", 5)
    cap_rows = [
        (18, "Market Capitalization (E)", "E", "=DCF!C9", FMT_EUR_M, "€M", "Live link from DCF Market Cap (Price * Diluted Shares)"),
        (19, "Total Gross Debt incl. IFRS 16 Leases (D)", "D", "=DCF!C10", FMT_EUR_M, "€M", "Live link from DCF Gross Debt (H1 2026: €185M leases + €16M profit-sharing)"),
        (20, "Preferred Stock (P)", "P", "=DCF!C11", FMT_EUR_M, "€M", "Live link from DCF Preferred Stock (€0M)"),
        (21, "Total Gross Capitalization (E + D + P)", "Cap", "=SUM(C18:C20)", FMT_EUR_M, "€M", "Gross capitalization base (NCI excluded from parent WACC, deducted in bridge)"),
        (22, "Equity Weight (E / Total Cap)", "We", "=C18/C21", FMT_PCT2, "%", "Bounded 0%–100%"),
        (23, "Debt Weight (D / Total Cap)", "Wd", "=C19/C21", FMT_PCT2, "%", "Bounded 0%–100%"),
        (24, "Preferred Weight (P / Total Cap)", "Wp", "=C20/C21", FMT_PCT2, "%", "Bounded 0%–100%"),
        (25, "Capitalization Weight Sum Check (= 100.00%)", "Check", "=SUM(C22:C24)", FMT_PCT2, "%", "Must equal 100.00%"),
    ]
    for r, lbl, sym, form, fmt, unit, src in cap_rows:
        is_tot = r in (21, 25)
        ws_wacc.cell(row=r, column=1, value=lbl).font = FONT_BOLD if is_tot else FONT_FORMULA
        ws_wacc.cell(row=r, column=2, value=sym).alignment = Alignment(horizontal="center")
        c = ws_wacc.cell(row=r, column=3, value=form)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right")
        c.font = FONT_BOLD if is_tot else (FONT_LINK if "!" in form else FONT_FORMULA)
        if is_tot: c.fill = TOTAL_FILL
        ws_wacc.cell(row=r, column=4, value=unit).alignment = Alignment(horizontal="center")
        ws_wacc.cell(row=r, column=5, value=src).font = FONT_ITALIC

    # Final WACC Output at Row 30 (canonical WACC!C30!)
    set_banner(ws_wacc, 27, "D. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)", 5)
    ws_wacc.cell(row=28, column=1, value="Weighted Cost of Equity (We * Ke)").font = FONT_FORMULA
    ws_wacc.cell(row=28, column=3, value="=C22*C9").number_format = FMT_PCT2
    ws_wacc.cell(row=29, column=1, value="Weighted After-Tax Cost of Debt & Pref (Wd * Kd_at + Wp * Kp)").font = FONT_FORMULA
    ws_wacc.cell(row=29, column=3, value="=C23*C14+C24*C15").number_format = FMT_PCT2
    ws_wacc.cell(row=30, column=1, value="Weighted Average Cost of Capital (WACC)").font = FONT_BOLD
    ws_wacc.cell(row=30, column=2, value="WACC").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=30, column=3, value="=C28+C29").number_format = FMT_PCT2
    ws_wacc.cell(row=30, column=3).font = FONT_BOLD
    ws_wacc.cell(row=30, column=3).fill = TOTAL_FILL
    ws_wacc.cell(row=30, column=3).border = BORDER_TOTAL
    ws_wacc.cell(row=30, column=4, value="%").alignment = Alignment(horizontal="center")
    ws_wacc.cell(row=30, column=5, value="Canonical EUR WACC referenced by DCF!C21 (Named: DCF_WACC)").font = FONT_ITALIC

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (CORE AEROSPACE OPERATING DCF + THALES STAKE + CUSTOMER-ADVANCE BRIDGE)
    # =========================================================================
    set_banner(ws_dcf, 1, "DASSAULT AVIATION S.A. (AM.PA) — CORE AEROSPACE DCF & EQUITY BRIDGE (EUR MILLIONS)", 8, True)
    ws_dcf["A2"] = "Core Operating UFCF Strictly Excludes Thales Associates | Mid-Year Explicit UFCF & Perpetuity TV | EOY (t=5.0) Exit Multiple TV | Live 5x5 SUMPRODUCT Sensitivities"
    ws_dcf["A2"].font = FONT_ITALIC

    # Active Scenario Display (Row 4 — linked to single Case selector on Scenarios!)
    ws_dcf["A4"] = "Active Model Case (Linked to Scenarios!C5)"
    ws_dcf["A4"].font = FONT_BOLD
    ws_dcf["B4"] = "=Case"
    ws_dcf["B4"].font = FONT_LINK_BOLD
    ws_dcf["B4"].fill = TOTAL_FILL
    ws_dcf["B4"].alignment = Alignment(horizontal="center")
    ws_dcf["C4"] = '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")'
    ws_dcf["C4"].font = FONT_BOLD
    ws_dcf["C4"].fill = TOTAL_FILL
    ws_dcf["C4"].alignment = Alignment(horizontal="center")

    # Top Market & Balance Sheet Bridge Input Block (Rows 6..23 — ALL r <= 25 for excel_extract.py!)
    set_banner(ws_dcf, 5, "1. MARKET DATA, BALANCE SHEET BRIDGE & THALES STAKE INPUTS (AS OF NOV 27, 2026)", 8)
    style_col_headers(ws_dcf, 6, ["Market / Bridge Input", "Unit", "Value", "Per Share (€)", "Notes & Primary Source Citation", "", "", ""])

    dcf_inputs = [
        (7,  "Current Share Price (AM.PA, 2026-11-27 Close)", "€", 306.40, FMT_PX, None, "Euronext Paris close 2026-11-27 (yfinance); 52W Range €264.20–€361.80", True),
        (8,  "Fully Diluted Shares Outstanding (TSM)", "M", 76.287, FMT_SH, None, "AMF 2026-10-31 basic ex-treasury 76.261M (77.194M issued - 0.933M treasury) + 0.026M perf shares; 0 options", True),
        (9,  "Market Capitalization", "€M", "=C7*C8", FMT_EUR_M, "=C9/C8", "Current Share Price * Fully Diluted Shares", False),
        (10, "Total Gross Debt (incl. €185M IFRS 16 Leases)", "€M", 201.0, FMT_EUR_M, "=C10/C8", "H1 2026 Release p.7: €185M IFRS 16 lease liabilities + €16M locked-in profit-sharing (€0M bank debt)", True),
        (11, "Preferred Stock", "€M", 0.0, FMT_EUR_M, "=C11/C8", "FY2025 AFR Consolidated BS: €0M preferred stock", True),
        (12, "Non-Controlling Interest (NCI)", "€M", 7.5, FMT_EUR_M, "=C12/C8", "FY2025 AFR Consolidated BS: €7.5M (DRAL India 49% minority stake)", True),
        (13, "Cash & Short-Term Financial Assets", "€M", 10115.0, FMT_EUR_M, "=C13/C8", "H1 2026 Release p.7: €10,099M Available Cash + €16M non-lease debt = €10,115M total liquidities", True),
        (14, "Thales (HO.PA) Shares Owned (26.59% Stake)", "M", 54.752, FMT_SH, None, "FY2025 AFR Note 5.4 p.205 (€12,582M at €229.80/sh YE25 -> 54.752M Thales shares)", True),
        (15, "Thales (HO.PA) Live Share Price (2026-11-27 Close)", "€", 239.20, FMT_PX, None, "Euronext Paris close 2026-11-27 (yfinance); 52W Range €211.90–€274.20", True),
        (16, "Thales Gross Mark-to-Market Stake Value", "€M", "=C14*C15", FMT_EUR_M, "=C16/C8", "Gross MTM value of 26.59% Thales stake (54.752M * €239.20)", False),
        (17, "Non-Operating Equity Investments (Thales 26.59% Stake, Net of Discount)", "€M", "=C16*(1-Scenarios!F69)", FMT_EUR_M, "=C17/C8", "Net of 15% Base holding-co / lock-up / niche Copé tax discount (live Scenarios!F69)", False),
        (18, "Current Core Operating Enterprise Value (Headline BS Basis)", "€M", "=C9+C10+C11+C12-C13-C17", FMT_EUR_M, "=C18/C8", "MktCap + Gross Debt + Pref + NCI - Cash & ST Inv - Net Thales Stake", False),
        (19, "Residual Encumbered Customer-Advance Reserve (Anti-Double-Count)", "€M", 3500.0, FMT_EUR_M, "=C19/C8", "Remaining encumbered advance float not unwound in FY26-30E (€6,659M H1 net float less ~€2.5B explicit unwind & €0.66B buffer) [ASSUMPTION]", True),
        (20, "Spot FX Rate (EUR/USD, 2026-11-27)", "USD/EUR", 1.0972, "0.0000", None, "Yahoo Finance EURUSD=X close 2026-11-27", True),
        (21, "Weighted Average Cost of Capital (WACC)", "%", "=WACC!C30", FMT_PCT2, None, "Live link to WACC!C30 (Gross-cap EUR WACC)", False),
        (22, "Terminal Perpetuity Growth Rate (g)", "%", "=Scenarios!F67", FMT_PCT2, None, "Live link to Scenarios active terminal growth (Bear 2.0%, Base 2.5%, Bull 2.75%)", False),
        (23, "Terminal Exit EV/EBITDA Multiple", "x", "=Scenarios!F68", FMT_MULT, None, "Live link to Scenarios active exit multiple (Bear 9.0x, Base 11.0x, Bull 12.5x)", False),
        (24, "Valuation As-Of Date", "Date", "2026-11-27", "@", None, "Latest Euronext Paris market close prior to 2026-11-30 report date", True),
    ]
    for r, lbl, unit, val, fmt, ps_f, note, is_inp in dcf_inputs:
        is_hi = r in (9, 17, 18, 21)
        ws_dcf.cell(row=r, column=1, value=lbl).font = FONT_BOLD if is_hi else FONT_FORMULA
        ws_dcf.cell(row=r, column=2, value=unit).alignment = Alignment(horizontal="center")
        c = ws_dcf.cell(row=r, column=3, value=val)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right")
        if is_inp:
            c.font = FONT_INPUT_BOLD if r in (7, 8) else FONT_INPUT
            c.fill = INPUT_FILL
            c.comment = cmt(note)
        else:
            c.font = FONT_LINK_BOLD if ("!" in str(val) and is_hi) else (FONT_LINK if "!" in str(val) else (FONT_BOLD if is_hi else FONT_FORMULA))
            if is_hi: c.fill = TOTAL_FILL
        if ps_f:
            pc = ws_dcf.cell(row=r, column=4, value=ps_f)
            pc.number_format = FMT_PX
            pc.alignment = Alignment(horizontal="right")
            pc.font = FONT_BOLD if is_hi else FONT_ITALIC
        ws_dcf.cell(row=r, column=5, value=note).font = FONT_ITALIC

    # Register schema-locked Val_* and validate_dcf Defined Names!
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$7")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$8")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$9")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$10")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$11")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$12")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$13")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")
    add_defined_name(wb, "Val_FXRate", "DCF", "$C$20")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$22")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$C$24")

    # Section 2: 5-Year Core Aerospace Unlevered Free Cash Flow (Rows 26..42; Cols C..G = FY26E..FY30E)
    set_banner(ws_dcf, 26, "2. EXPLICIT 5-YEAR CORE AEROSPACE UNLEVERED FREE CASH FLOW (LINKED LIVE TO 3-STATEMENT MODEL)", 8)
    style_col_headers(ws_dcf, 27, ["UFCF Line Item (EUR Millions)", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Linkage / Basis"])

    # IS/CF forecast columns are G..K (col 7..11); DCF forecast columns are C..G (col 3..7) -> offset +4
    dcf_ufcf_rows = [
        (28, "Consolidated Net Sales (IFRS)", "€M", [f"='Income Statement'!{get_column_letter(c+4)}6" for c in range(3, 8)], FMT_EUR_M, "Live link to Income Statement", False, False),
        (29, "Core Operating Income (IFRS EBIT, ex-Thales, SBC Expensed)", "€M", [f"='Income Statement'!{get_column_letter(c+4)}15" for c in range(3, 8)], FMT_EUR_M, "Strictly excludes Thales associates; SBC expensed", True, False),
        (30, "Effective Cash Tax Rate %", "%", [f"=Scenarios!{get_column_letter(c)}60" for c in range(3, 8)], FMT_PCT, "French statutory + FY26 temporary surtax", False, True),
        (31, "Less: Cash Taxes on Core EBIT", "€M", [f"=-MAX(0,{get_column_letter(c)}29)*{get_column_letter(c)}30" for c in range(3, 8)], FMT_EUR_M, "Unlevered operating cash taxes", False, False),
        (32, "Net Operating Profit After Tax (NOPAT)", "€M", [f"={get_column_letter(c)}29+{get_column_letter(c)}31" for c in range(3, 8)], FMT_EUR_M, "Core EBIT * (1 - Tax Rate)", True, False),
        (33, "Plus: Depreciation & Amortization (D&A)", "€M", [f"='Income Statement'!{get_column_letter(c+4)}13" for c in range(3, 8)], FMT_EUR_M, "Live link to Income Statement D&A", False, False),
        (34, "Less: Capital Expenditures (CapEx)", "€M", [f"='Cash Flow Statement'!{get_column_letter(c+4)}17" for c in range(3, 8)], FMT_EUR_M, "Negative outflow linked from CF Statement", False, False),
        (35, "Plus/(Less): Working Capital & Customer-Advance Cash Flow (ΔNWC)", "€M", [f"='Cash Flow Statement'!{get_column_letter(c+4)}12" for c in range(3, 8)], FMT_EUR_M, "Captures explicit €2.5B Base delivery-wave advance unwind", False, False),
        (36, "Core Unlevered Free Cash Flow (UFCF)", "€M", [f"={get_column_letter(c)}32+{get_column_letter(c)}33+{get_column_letter(c)}34+{get_column_letter(c)}35" for c in range(3, 8)], FMT_EUR_M, "NOPAT + D&A - CapEx + ΔNWC (ex-Thales, SBC expensed)", True, False),
        (37, "Memo: Core EBITDA (ex-Thales)", "€M", [f"='Income Statement'!{get_column_letter(c+4)}17" for c in range(3, 8)], FMT_EUR_M, "Used for Exit Multiple TV cross-check", False, True),
        (38, "Mid-Year Discount Period (t - 0.5)", "Yrs", [0.5, 1.5, 2.5, 3.5, 4.5], FMT_DEC2, "Mid-year discounting convention per dcf-model", False, True),
        (39, "Discount Factor (1 / (1 + WACC)^t)", "x", [f"=1/(1+$C$21)^{get_column_letter(c)}38" for c in range(3, 8)], "0.0000", "Discounted at live EUR WACC (C21)", False, True),
        (40, "Present Value of Explicit Core UFCF", "€M", [f"={get_column_letter(c)}36*{get_column_letter(c)}39" for c in range(3, 8)], FMT_EUR_M, "Mid-year discounted explicit cash flows", True, False),
    ]
    for r, lbl, unit, vals, fmt, note, is_sub, is_it in dcf_ufcf_rows:
        is_tot = r == 36
        ws_dcf.cell(row=r, column=1, value=lbl).font = FONT_BOLD if (is_tot or is_sub) else (FONT_ITALIC if is_it else FONT_FORMULA)
        ws_dcf.cell(row=r, column=2, value=unit).alignment = Alignment(horizontal="center")
        for idx, v in enumerate(vals):
            c = ws_dcf.cell(row=r, column=3 + idx, value=v)
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")
            if is_tot:
                c.fill = TOTAL_FILL
                c.font = FONT_BOLD
                c.border = BORDER_TOTAL
            elif is_sub:
                c.font = FONT_LINK_BOLD if (isinstance(v, str) and "!" in v) else FONT_BOLD
                c.border = BORDER_SUBTOTAL
            elif isinstance(v, str) and v.startswith("="):
                c.font = FONT_LINK if "!" in v else (FONT_ITALIC if is_it else FONT_FORMULA)
            else:
                c.font = FONT_INPUT
                c.fill = INPUT_FILL
        ws_dcf.cell(row=r, column=8, value=note).font = FONT_ITALIC

    # Section 3: Terminal Value & Core Enterprise-to-Equity Valuation Bridge (Rows 42..61)
    set_banner(ws_dcf, 42, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE (PERPETUITY PRIMARY & EXIT MULTIPLE CROSS-CHECK)", 8)
    style_col_headers(ws_dcf, 43, ["Valuation Bridge Component", "Unit", "Perpetuity (Primary)", "Exit Multiple (Check)", "Per Share (Perp €)", "Per Share (Exit €)", "% of EV / Notes", ""])

    bridge_rows = [
        (44, "PV of Explicit 5-Year Core UFCFs (FY26E–FY30E)", "€M", "=SUM(C40:G40)", "=C44", "=C44/$C$8", "=D44/$C$8", "=C44/C47"),
        (45, "Undiscounted Terminal Value", "€M", "=G36*(1+$C$22)/($C$21-$C$22)", "=G37*$C$23", None, None, "Perp: UFCF5*(1+g)/(WACC-g) | Exit: EBITDA5*Mult"),
        (46, "Present Value of Terminal Value (Perp t=4.5; Exit EOY t=5.0)", "€M", "=C45/(1+$C$21)^$G$38", "=D45/(1+$C$21)^($G$38+0.5)", "=C46/$C$8", "=D46/$C$8", "=C46/C47"),
        (47, "Implied Core Aerospace Enterprise Value", "€M", "=C44+C46", "=D44+D46", "=C47/$C$8", "=D47/$C$8", "TV % of EV in col G above (disclosed; never tuned)"),
        (48, "Less: Total Gross Debt (incl. IFRS 16 Leases)", "€M", "=-$C$10", "=-$C$10", "=C48/$C$8", "=D48/$C$8", "€185M leases + €16M locked-in profit-sharing"),
        (49, "Less: Preferred Stock & Non-Controlling Interest", "€M", "=-($C$11+$C$12)", "=-($C$11+$C$12)", "=C49/$C$8", "=D49/$C$8", "€0M Pref + €7.5M DRAL NCI"),
        (50, "Plus: Cash & Short-Term Financial Assets (H1 2026)", "€M", "=$C$13", "=$C$13", "=C50/$C$8", "=D50/$C$8", "Total liquidities per H1 2026 Release p.7"),
        (51, "Less: Residual Encumbered Customer-Advance Reserve", "€M", "=-$C$19", "=-$C$19", "=C51/$C$8", "=D51/$C$8", "Prevents double-counting remaining Rafale customer prepayments"),
        (52, "Plus: Thales 26.59% Stake (Net of 15% Holding/Tax Discount)", "€M", "=$C$17", "=$C$17", "=C52/$C$8", "=D52/$C$8", "54.752M HO.PA shares @ €239.20 * (1 - 15% disc)"),
        (53, "Implied Equity Value (Advance-Adjusted Primary)", "€M", "=SUM(C47:C52)", "=SUM(D47:D52)", "=C53/$C$8", "=D53/$C$8", "Primary non-double-counted intrinsic equity value"),
        (54, "Implied Share Price (EUR / Share)", "€", "=C53/$C$8", "=D53/$C$8", None, None, "=(C54/$C$7)-1"),
        (55, "Implied Upside / (Downside) vs. Current Price (€306.40)", "%", "=(C54/$C$7)-1", "=(D54/$C$7)-1", None, None, "Standardized rating: BUY >=+15%, HOLD -10%..+15%, SELL <=-10%"),
        (56, "Memo: Implied Share Price (Unadjusted Full-Cash Bridge)", "€", "=(C53+$C$19)/$C$8", "=(D53+$C$19)/$C$8", None, None, "If 100% of €10.1B cash treated as permanent float (+€45.88/sh)"),
        (57, "Memo: Implied Exit EV/EBITDA on Perpetuity TV", "x", "=C45/G37", "=D45/G37", None, None, "Cross-checks Perpetuity TV vs. Exit Multiple"),
    ]
    for r, lbl, unit, f_perp, f_exit, f_psp, f_pse, note_f in bridge_rows:
        is_tot = r in (47, 53, 54)
        is_sub = r in (46, 55)
        is_memo = r in (56, 57)
        ws_dcf.cell(row=r, column=1, value=lbl).font = FONT_BOLD if (is_tot or is_sub) else (FONT_ITALIC if is_memo else FONT_FORMULA)
        ws_dcf.cell(row=r, column=2, value=unit).alignment = Alignment(horizontal="center")
        fmt_main = FMT_PX if unit == "€" else (FMT_PCT if unit == "%" else (FMT_MULT if unit == "x" else FMT_EUR_M))
        for col_i, f_val in [(3, f_perp), (4, f_exit)]:
            c = ws_dcf.cell(row=r, column=col_i, value=f_val)
            c.number_format = fmt_main
            c.alignment = Alignment(horizontal="right")
            c.font = FONT_BOLD if (is_tot or is_sub) else (FONT_ITALIC if is_memo else FONT_FORMULA)
            if is_tot:
                c.fill = TOTAL_FILL
                c.border = BORDER_TOTAL
            elif is_sub:
                c.border = BORDER_SUBTOTAL
        for col_i, f_val in [(5, f_psp), (6, f_pse)]:
            if f_val:
                c = ws_dcf.cell(row=r, column=col_i, value=f_val)
                c.number_format = FMT_PX
                c.alignment = Alignment(horizontal="right")
                c.font = FONT_BOLD if is_tot else FONT_ITALIC
        nc = ws_dcf.cell(row=r, column=7, value=note_f)
        if isinstance(note_f, str) and note_f.startswith("="):
            nc.number_format = FMT_PCT
            nc.alignment = Alignment(horizontal="right")
            nc.font = FONT_BOLD
        else:
            nc.font = FONT_ITALIC

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$46")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$47")

    # Section 4: Live-Formula 5x5 Sensitivity Tables (NO What-If Data Tables!)
    # Table A: WACC x Terminal Growth (Rows 60..66; Header Row 61; Data Rows 62..66; Cols C..G)
    set_banner(ws_dcf, 60, "4. LIVE-FORMULA 5x5 SENSITIVITY — IMPLIED SHARE PRICE (€) BY WACC vs. TERMINAL GROWTH (g)", 8)
    ws_dcf.cell(row=61, column=2, value="WACC \\ g").font = FONT_COL
    ws_dcf.cell(row=61, column=2).fill = SUBHDR_FILL
    ws_dcf.cell(row=61, column=2).alignment = Alignment(horizontal="center")

    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, go in enumerate(g_offsets):
        col = 3 + j
        c = ws_dcf.cell(row=61, column=col, value=f"=$C$22+{go}" if go > 0 else (f"=$C$22{go}" if go < 0 else "=$C$22"))
        c.font = FONT_COL
        c.fill = TOTAL_FILL if go == 0 else SUBHDR_FILL
        c.number_format = FMT_PCT2
        c.alignment = Alignment(horizontal="center")

    for i, wo in enumerate(w_offsets):
        r = 62 + i
        wc = ws_dcf.cell(row=r, column=2, value=f"=$C$21+{wo}" if wo > 0 else (f"=$C$21{wo}" if wo < 0 else "=$C$21"))
        wc.font = FONT_COL
        wc.fill = TOTAL_FILL if wo == 0 else SUBHDR_FILL
        wc.number_format = FMT_PCT2
        wc.alignment = Alignment(horizontal="center")
        for j, go in enumerate(g_offsets):
            col = 3 + j
            col_l = get_column_letter(col)
            # Horizon-independent live SUMPRODUCT formula matching DCF!C54 to the exact cent!
            # Equity = SUMPRODUCT(UFCFs, 1/(1+W)^t) + (UFCF5*(1+g)/(W-g))/(1+W)^4.5 - Debt - Pref - NCI + Cash - AdvRes + Thales
            formula = (
                f'=IF($B{r}<={col_l}$61,"NM",'
                f'(SUMPRODUCT($C$36:$G$36,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$36*(1+{col_l}$61)/($B{r}-{col_l}$61))/(1+$B{r})^$G$38'
                f'-$C$10-$C$11-$C$12+$C$13-$C$19+$C$17)/$C$8)'
            )
            cell = ws_dcf.cell(row=r, column=col, value=formula)
            cell.number_format = FMT_PX
            cell.alignment = Alignment(horizontal="right")
            is_center = (i == 2 and j == 2)
            cell.font = FONT_BOLD if is_center else FONT_FORMULA
            cell.fill = TOTAL_FILL if is_center else WHITE_FILL
            cell.border = BORDER_BOX

    # Table B: WACC x Exit EV/EBITDA Multiple (Rows 69..75; Header Row 70; Data Rows 71..75; Cols C..G)
    set_banner(ws_dcf, 69, "5. LIVE-FORMULA 5x5 SENSITIVITY — IMPLIED SHARE PRICE (€) BY WACC vs. EXIT EV/EBITDA MULTIPLE", 8)
    ws_dcf.cell(row=70, column=2, value="WACC \\ Mult").font = FONT_COL
    ws_dcf.cell(row=70, column=2).fill = SUBHDR_FILL
    ws_dcf.cell(row=70, column=2).alignment = Alignment(horizontal="center")

    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        c = ws_dcf.cell(row=70, column=col, value=f"=$C$23+{mo}" if mo > 0 else (f"=$C$23{mo}" if mo < 0 else "=$C$23"))
        c.font = FONT_COL
        c.fill = TOTAL_FILL if mo == 0 else SUBHDR_FILL
        c.number_format = FMT_MULT
        c.alignment = Alignment(horizontal="center")

    for i, wo in enumerate(w_offsets):
        r = 71 + i
        wc = ws_dcf.cell(row=r, column=2, value=f"=$C$21+{wo}" if wo > 0 else (f"=$C$21{wo}" if wo < 0 else "=$C$21"))
        wc.font = FONT_COL
        wc.fill = TOTAL_FILL if wo == 0 else SUBHDR_FILL
        wc.number_format = FMT_PCT2
        wc.alignment = Alignment(horizontal="center")
        for j, mo in enumerate(m_offsets):
            col = 3 + j
            col_l = get_column_letter(col)
            # Strict End-of-Year ($G$38+0.5 = 5.0) discounting for Exit Multiple TV!
            formula = (
                f'=(SUMPRODUCT($C$36:$G$36,1/(1+$B{r})^$C$38:$G$38)'
                f'+($G$37*{col_l}$70)/(1+$B{r})^($G$38+0.5)'
                f'-$C$10-$C$11-$C$12+$C$13-$C$19+$C$17)/$C$8'
            )
            cell = ws_dcf.cell(row=r, column=col, value=formula)
            cell.number_format = FMT_PX
            cell.alignment = Alignment(horizontal="right")
            is_center = (i == 2 and j == 2)
            cell.font = FONT_BOLD if is_center else FONT_FORMULA
            cell.fill = TOTAL_FILL if is_center else WHITE_FILL
            cell.border = BORDER_BOX

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES & SOTP VALUATION (EUR STANDARDIZED)
    # =========================================================================
    set_banner(ws_comp, 1, "DASSAULT AVIATION S.A. (AM.PA) — EUROPEAN DEFENSE & BUSINESS JET PEER COMPARABLES & SOTP (EUR MILLIONS)", 13, True)
    ws_comp["A2"] = "Market Data as of November 27, 2026 (Yahoo Finance / Euronext Paris) | FX: EUR/USD=1.0972, EUR/GBP=0.8369, EUR/CAD=1.5626 | All figures standardized in EUR Millions"
    ws_comp["A2"].font = FONT_ITALIC

    set_banner(ws_comp, 4, "1. COMPARABLE PUBLIC COMPANIES — OPERATING METRICS & TRADING MULTIPLES (EUR MILLIONS)", 13)
    comp_hdrs = [
        "Company", "Ticker", "Sub-Sector", "Mkt Cap (€M)", "Net Debt (€M)", "Enterprise Value (€M)",
        "LTM Rev (€M)", "LTM EBITDA (€M)", "EBITDA Margin", "EV/Rev (LTM)", "EV/EBITDA (LTM)", "Trailing P/E", "Forward P/E"
    ]
    style_col_headers(ws_comp, 5, comp_hdrs)

    subsector_map = {
        "HO.PA": "EU Defense Electronics",
        "SAF.PA": "EU Propulsion & Defense",
        "AIR.PA": "EU Aerospace & Defense",
        "BA.L": "EU/UK Defense Prime",
        "RHM.DE": "EU Land & Air Defense",
        "LDO.MI": "EU Defense & Helicopters",
        "GD": "US Defense & Gulfstream",
        "BBD-B.TO": "Pure-Play Business Jets",
        "TXT": "Business Jets & Defense",
    }
    clean_names = {
        "HO.PA": "Thales S.A.",
        "SAF.PA": "Safran S.A.",
        "AIR.PA": "Airbus SE",
        "BA.L": "BAE Systems plc",
        "RHM.DE": "Rheinmetall AG",
        "LDO.MI": "Leonardo S.p.A.",
        "GD": "General Dynamics Corp.",
        "BBD-B.TO": "Bombardier Inc.",
        "TXT": "Textron Inc.",
    }

    start_peer_r = 6
    for idx, p in enumerate(peers_data["peers"]):
        r = start_peer_r + idx
        t = p["ticker"]
        net_debt = round(p["debt_eur_m"] - p["cash_eur_m"], 1)
        vals = [
            clean_names[t], t, subsector_map[t],
            p["mcap_eur_m"], net_debt, f"=D{r}+E{r}",
            p["rev_ltm_eur_m"], p["ebitda_ltm_eur_m"],
            f'=IF(G{r}<=0,"NM",IFERROR(H{r}/G{r},"NM"))',
            f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))',
            f'=IF(H{r}<=0,"NM",IFERROR(F{r}/H{r},"NM"))',
            p["trail_pe"], p["fwd_pe"],
        ]
        fmts = ["@", "@", "@", FMT_EUR_M, FMT_EUR_M, FMT_EUR_M, FMT_EUR_M, FMT_EUR_M, FMT_PCT, FMT_MULT, FMT_MULT, FMT_MULT, FMT_MULT]
        for col_i, (val, fmt) in enumerate(zip(vals, fmts), start=1):
            cell = ws_comp.cell(row=r, column=col_i, value=val)
            cell.number_format = fmt
            cell.alignment = Alignment(horizontal="left" if col_i <= 3 else "right", vertical="center")
            cell.border = BORDER_DATA
            if isinstance(val, str) and val.startswith("="):
                cell.font = FONT_FORMULA
            elif col_i >= 4 and isinstance(val, (int, float)):
                cell.font = FONT_INPUT
                cell.fill = INPUT_FILL
                cell.comment = cmt(f"Source: Yahoo Finance ({t}) as of 2026-11-27 close, converted to EUR")
            else:
                cell.font = FONT_FORMULA

    end_peer_r = start_peer_r + len(peers_data["peers"]) - 1  # Row 14
    # Blank separator row 15, then mandatory stats block (Rows 16..20: Max, 75th, Median, 25th, Min)
    stats_defs = [
        (16, "Maximum", "MAX", None),
        (17, "75th Percentile", "QUARTILE", 3),
        (18, "Median", "MEDIAN", None),
        (19, "25th Percentile", "QUARTILE", 1),
        (20, "Minimum", "MIN", None),
    ]
    for r, lbl, fn, qarg in stats_defs:
        ws_comp.cell(row=r, column=1, value=lbl).font = FONT_BOLD if lbl == "Median" else FONT_FORMULA
        ws_comp.cell(row=r, column=1).fill = TOTAL_FILL if lbl == "Median" else INPUT_FILL
        for col_i in range(2, 14):
            cell = ws_comp.cell(row=r, column=col_i)
            cell.fill = TOTAL_FILL if lbl == "Median" else INPUT_FILL
            cell.border = BORDER_SUBTOTAL if lbl == "Median" else BORDER_DATA
            if col_i >= 9:
                col_l = get_column_letter(col_i)
                rng = f"{col_l}{start_peer_r}:{col_l}{end_peer_r}"
                cell.value = f"={fn}({rng},{qarg})" if qarg else f"={fn}({rng})"
                cell.number_format = FMT_PCT if col_i == 9 else FMT_MULT
                cell.font = FONT_BOLD if lbl == "Median" else FONT_FORMULA
                cell.alignment = Alignment(horizontal="right")
            elif col_i in (4, 5, 6, 7, 8):
                cell.value = "—"
                cell.alignment = Alignment(horizontal="center")
                cell.font = FONT_ITALIC

    # Subject Company Comparison Rows (Rows 22..23)
    set_banner(ws_comp, 22, "2. DASSAULT AVIATION (AM.PA) — HEADLINE vs. ADVANCE-ADJUSTED CORE MULTIPLES", 13)
    am_rows = [
        (23, "Dassault Aviation (Headline Core EV — BS Cash & Net Thales)", "AM.PA", "Defense + BizJet",
         "=DCF!C9", "=DCF!C10+DCF!C11+DCF!C12-DCF!C13-DCF!C17", "=DCF!C18",
         "='Income Statement'!F6", "='Income Statement'!F17",
         "=H23/G23", "=F23/G23", "=F23/H23", "=DCF!C7/'Income Statement'!F29", "=DCF!C7/'Income Statement'!G35"),
        (24, "Dassault Aviation (Advance-Adjusted Core EV — Excl. €6.66B Float)", "AM.PA", "Defense + BizJet",
         "=DCF!C9", "=E23+'Balance Sheet'!F43", "=D24+E24",
         "='Income Statement'!F6", "='Income Statement'!F17",
         "=H24/G24", "=F24/G24", "=F24/H24", "=DCF!C7/'Income Statement'!F29", "=DCF!C7/'Income Statement'!G35"),
    ]
    for r, *vals in am_rows:
        fmts = ["@", "@", "@", FMT_EUR_M, FMT_EUR_M, FMT_EUR_M, FMT_EUR_M, FMT_EUR_M, FMT_PCT, FMT_MULT, FMT_MULT, FMT_MULT, FMT_MULT]
        for col_i, (val, fmt) in enumerate(zip(vals, fmts), start=1):
            c = ws_comp.cell(row=r, column=col_i, value=val)
            c.number_format = fmt
            c.alignment = Alignment(horizontal="left" if col_i <= 3 else "right")
            c.fill = TOTAL_FILL if r == 24 else SUBHDR_FILL
            c.font = FONT_LINK_BOLD if (isinstance(val, str) and "!" in val) else FONT_BOLD
            c.border = BORDER_SUBTOTAL

    # Section 3: Sum-of-the-Parts (SOTP) / Peer-Implied Trading Valuation (Rows 26..38)
    # Uses FY2027E (NTM+1 steady ramp) Core EBITDA * Conservative Peer-Discounted Multiples (9.5x / 11.0x / 12.5x vs 16.2x peer median!)
    # + Haircutted Thales Stake (20% / 15% / 10% discount) + Unencumbered Surplus Cash ONLY (€3,456M - €201M Debt - €7.5M NCI = €3,247.5M)!
    set_banner(ws_comp, 26, "3. SUM-OF-THE-PARTS (SOTP) & TRADING COMPS VALUATION (CONSERVATIVE — UNENCUMBERED SURPLUS CASH ONLY)", 13)
    style_col_headers(ws_comp, 27, ["SOTP Component / Valuation Step", "Unit", "Low / Bear", "Base / Target", "High / Bull", "Per Share Base (€)", "Methodology & Peer Discount Rationale", "", "", "", "", "", ""])

    sotp_rows = [
        (28, "Dassault Core Aerospace FY2027E EBITDA (ex-Thales)", "€M", "='Income Statement'!H17", "='Income Statement'!H17", "='Income Statement'!H17", None, "Live link to Base FY27E Core EBITDA (excl. Thales, SBC expensed)"),
        (29, "Applied Core Aerospace EV/EBITDA Multiple", "x", 9.5, 11.0, 12.5, None, "32% discount to 16.2x peer median (reflects Falcon civil mix & GIMD 66% control) [ASSUMPTION]"),
        (30, "Implied Core Aerospace Enterprise Value", "€M", "=C28*C29", "=D28*D29", "=E28*E29", "=D30/DCF!$C$8", "Core Rafale + Falcon + MRO operating business"),
        (31, "Thales 26.59% Stake Gross MTM Value (54.752M sh @ €239.20)", "€M", "=DCF!$C$16", "=DCF!$C$16", "=DCF!$C$16", "=D31/DCF!$C$8", "Live mark-to-market on Euronext Paris (HO.PA)"),
        (32, "Applied Holding-Company / Tax / Lock-Up Discount", "%", 0.20, 0.15, 0.10, None, "3.1% French niche Copé tax + strategic lock-up haircut [ASSUMPTION]"),
        (33, "Net Haircutted Thales Stake Value", "€M", "=C31*(1-C32)", "=D31*(1-D32)", "=E31*(1-E32)", "=D33/DCF!$C$8", "Explicitly separated — zero double-counting in Core EBITDA"),
        (34, "Unencumbered Surplus Cash (Cash & ST Inv - €6.66B Net Advance Float)", "€M", "=DCF!$C$13-'Balance Sheet'!$F$43", "=DCF!$C$13-'Balance Sheet'!$F$43", "=DCF!$C$13-'Balance Sheet'!$F$43", "=D34/DCF!$C$8", "Strips out 100% of €6,659M Net Customer-Advance Float (conservative!)"),
        (35, "Less: Total Gross Debt & Non-Controlling Interest", "€M", "=-(DCF!$C$10+DCF!$C$11+DCF!$C$12)", "=-(DCF!$C$10+DCF!$C$11+DCF!$C$12)", "=-(DCF!$C$10+DCF!$C$11+DCF!$C$12)", "=D35/DCF!$C$8", "€201.0M Debt/Leases + €7.5M DRAL NCI"),
        (36, "Total SOTP Implied Equity Value", "€M", "=C30+C33+C34+C35", "=D30+D33+D34+D35", "=E30+E33+E34+E35", "=D36/DCF!$C$8", "Core Aerospace + Net Thales + Unencumbered Net Cash"),
        (37, "SOTP Implied Share Price (EUR / Share)", "€", "=C36/DCF!$C$8", "=D36/DCF!$C$8", "=E36/DCF!$C$8", None, "Conservative SOTP value — credits €0 to €6.66B customer advance float"),
        (38, "Implied Return vs. Current Price (€306.40)", "%", "=C37/DCF!$C$7-1", "=D37/DCF!$C$7-1", "=E37/DCF!$C$7-1", None, "Strong upside even with 100% customer-advance exclusion"),
    ]
    for r, lbl, unit, v_lo, v_ba, v_hi, ps_f, note in sotp_rows:
        is_tot = r in (36, 37)
        is_sub = r in (30, 33, 38)
        ws_comp.cell(row=r, column=1, value=lbl).font = FONT_BOLD if (is_tot or is_sub) else FONT_FORMULA
        ws_comp.cell(row=r, column=2, value=unit).alignment = Alignment(horizontal="center")
        fmt_u = FMT_PX if unit == "€" else (FMT_PCT if unit == "%" else (FMT_MULT if unit == "x" else FMT_EUR_M))
        for col_i, val in [(3, v_lo), (4, v_ba), (5, v_hi)]:
            c = ws_comp.cell(row=r, column=col_i, value=val)
            c.number_format = fmt_u
            c.alignment = Alignment(horizontal="right")
            if isinstance(val, (int, float)):
                c.font = FONT_INPUT
                c.fill = INPUT_FILL
                c.comment = cmt(note)
            else:
                c.font = FONT_LINK_BOLD if ("!" in val and (is_tot or is_sub)) else (FONT_LINK if "!" in val else (FONT_BOLD if (is_tot or is_sub) else FONT_FORMULA))
                if is_tot:
                    c.fill = TOTAL_FILL
                    c.border = BORDER_TOTAL
                elif is_sub:
                    c.border = BORDER_SUBTOTAL
        if ps_f:
            pc = ws_comp.cell(row=r, column=6, value=ps_f)
            pc.number_format = FMT_PX
            pc.alignment = Alignment(horizontal="right")
            pc.font = FONT_BOLD if is_tot else FONT_ITALIC
        ws_comp.cell(row=r, column=7, value=note).font = FONT_ITALIC

    # =========================================================================
    # TAB 9: VALUATION SUMMARY & FOOTBALL FIELD
    # =========================================================================
    set_banner(ws_val, 1, "DASSAULT AVIATION S.A. (AM.PA) — VALUATION SUMMARY & 12-MONTH PRICE TARGET (DRAFT)", 8, True)
    ws_val["A2"] = "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Currency: EUR"
    ws_val["A2"].font = FONT_ITALIC

    # Headline Dashboard (Rows 4..12)
    set_banner(ws_val, 4, "1. EXECUTIVE VALUATION DASHBOARD", 8)
    dash_left = [
        (5,  "Investment Rating (Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", '=IF(C8>=0.15,"BUY",IF(C8<=-0.10,"SELL","HOLD"))', "@", True),
        (6,  "Current Share Price (Euronext Paris, 2026-11-27 Close)", "=DCF!C7", FMT_PX, False),
        (7,  "12-Month Target Price (Rounded, EUR)", "=ROUND(E19,0)", FMT_PX, True),
        (8,  "Implied 12-Month Price Return (%)", "=C7/C6-1", FMT_PCT, True),
        (9,  "Expected Dividend Yield (FY26E DPS €4.78 / Price)", "='Income Statement'!G38/C6", FMT_PCT, False),
        (10, "Implied 12-Month Total Return (%)", "=C8+C9", FMT_PCT, True),
        (11, "52-Week Trading Range (EUR)", "€264.20 - €361.80", "@", False),
    ]
    dash_right = [
        (5,  "Market Capitalization (EUR M)", "=DCF!C9", FMT_EUR_M),
        (6,  "Headline Core Enterprise Value (EUR M)", "=DCF!C18", FMT_EUR_M),
        (7,  "Advance-Adjusted Core EV (EUR M)", "='Comparable Companies'!F24", FMT_EUR_M),
        (8,  "Thales 26.59% Stake (Net of 15% Discount, EUR M)", "=DCF!C17", FMT_EUR_M),
        (9,  "Available Cash (June 30, 2026, EUR M)", "=DCF!C13-16", FMT_EUR_M),
        (10, "EUR WACC / Terminal Growth (g)", "=DCF!C21", FMT_PCT2),
        (11, "Terminal Growth Rate (Base Case)", "=DCF!C22", FMT_PCT2),
    ]
    for r, lbl, val, fmt, hi in dash_left:
        ws_val.cell(row=r, column=1, value=lbl).font = FONT_BOLD if hi else FONT_FORMULA
        c = ws_val.cell(row=r, column=3, value=val)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right" if fmt != "@" else "center")
        c.font = FONT_BOLD if hi else FONT_LINK
        if hi: c.fill = TOTAL_FILL
    for r, lbl, val, fmt in dash_right:
        ws_val.cell(row=r, column=5, value=lbl).font = FONT_FORMULA
        c = ws_val.cell(row=r, column=7, value=val)
        c.number_format = fmt
        c.alignment = Alignment(horizontal="right")
        c.font = FONT_LINK_BOLD if r in (5, 6) else FONT_LINK

    # Section 2: Valuation Methodology Reconciliation & Football Field (Rows 14..21)
    set_banner(ws_val, 14, "2. METHODOLOGY WEIGHTING & FOOTBALL FIELD SUMMARY (EUR PER SHARE)", 8)
    style_col_headers(ws_val, 15, ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Blended / Weighted (€)", "Weight", "Implied Return (Base)", "Methodology Notes"])

    # Row 16: Advance-Adjusted DCF (Perpetuity) — Low = DCF!D65 (+50bps WACC, -50bps g), Base = DCF!C54, High = DCF!F63 (-50bps WACC, +50bps g)
    # Row 17: SOTP / Trading Comps (Unencumbered Cash) — Low/Base/High from Comparable Companies!C37:E37
    # Row 18: DCF Exit Multiple Cross-Check (0% weight) — Low = DCF!D74, Base = DCF!D54, High = DCF!F72
    ff_rows = [
        (16, "Core Aerospace DCF (Perpetuity, Advance-Adjusted)", "=DCF!D65", "=DCF!C54", "=DCF!F63", "=C16*F16", 0.50, "=C16/$C$6-1", "50% weight: 8.91% WACC, 2.50% g, -€3.5B residual advance reserve"),
        (17, "Sum-of-the-Parts / Peer Comps (Unencumbered Cash)", "='Comparable Companies'!C37", "='Comparable Companies'!D37", "='Comparable Companies'!E37", "=C17*F17", 0.50, "=C17/$C$6-1", "50% weight: 9.5x–12.5x FY27E EBITDA + Net Thales + €3.25B net surplus cash"),
        (18, "Core Aerospace DCF (Exit Multiple 11.0x, Cross-Check)", "=DCF!D74", "=DCF!D54", "=DCF!F72", "=C18*F18", 0.00, "=C18/$C$6-1", "0% weight cross-check (EOY t=5.0 discounting; avoids double-weighting DCF)"),
    ]
    for r, lbl, flo, fba, fhi, fwt, wt, fret, note in ff_rows:
        ws_val.cell(row=r, column=1, value=lbl).font = FONT_FORMULA
        for ci, fv in [(2, flo), (3, fba), (4, fhi), (5, fwt)]:
            c = ws_val.cell(row=r, column=ci, value=fv)
            c.number_format = FMT_PX
            c.alignment = Alignment(horizontal="right")
            c.font = FONT_LINK if "!" in fv else FONT_FORMULA
            c.border = BORDER_DATA
        wc = ws_val.cell(row=r, column=6, value=wt)
        wc.number_format = FMT_PCT
        wc.alignment = Alignment(horizontal="right")
        wc.font = FONT_INPUT
        wc.fill = INPUT_FILL
        wc.comment = cmt("Equal 50/50 weighting between intrinsic DCF and SOTP/Trading Comps [ASSUMPTION]")
        rc = ws_val.cell(row=r, column=7, value=fret)
        rc.number_format = FMT_PCT
        rc.alignment = Alignment(horizontal="right")
        rc.font = FONT_FORMULA
        ws_val.cell(row=r, column=8, value=note).font = FONT_ITALIC

    # Row 19: Blended 12M Target Price (Unrounded) & Row 20: Rounded 12M Price Target
    ws_val.cell(row=19, column=1, value="Blended 12-Month Target Price (Unrounded)").font = FONT_BOLD
    ws_val.cell(row=19, column=2, value="=SUMPRODUCT(B16:B18,F16:F18)").number_format = FMT_PX
    ws_val.cell(row=19, column=3, value="=SUMPRODUCT(C16:C18,F16:F18)").number_format = FMT_PX
    ws_val.cell(row=19, column=4, value="=SUMPRODUCT(D16:D18,F16:F18)").number_format = FMT_PX
    ws_val.cell(row=19, column=5, value="=SUM(E16:E18)").number_format = FMT_PX
    ws_val.cell(row=19, column=6, value="=SUM(F16:F18)").number_format = FMT_PCT
    ws_val.cell(row=19, column=7, value="=E19/$C$6-1").number_format = FMT_PCT
    ws_val.cell(row=19, column=8, value="Exact weighted blend (weights sum = 100.0%)").font = FONT_ITALIC
    for ci in range(1, 8):
        ws_val.cell(row=19, column=ci).fill = SUBHDR_FILL
        ws_val.cell(row=19, column=ci).font = FONT_BOLD
        ws_val.cell(row=19, column=ci).border = BORDER_SUBTOTAL

    ws_val.cell(row=20, column=1, value="12-Month Target Price (Headline Rounded)").font = FONT_BOLD
    ws_val.cell(row=20, column=5, value="=ROUND(E19,0)").number_format = FMT_PX
    ws_val.cell(row=20, column=7, value="=E20/$C$6-1").number_format = FMT_PCT
    ws_val.cell(row=20, column=8, value="Headline 12M PT aligned across all research deliverables").font = FONT_ITALIC
    for ci in range(1, 8):
        ws_val.cell(row=20, column=ci).fill = TOTAL_FILL
        ws_val.cell(row=20, column=ci).font = FONT_BOLD
        ws_val.cell(row=20, column=ci).border = BORDER_TOTAL

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$E$19")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$E$20")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$G$20")

    # Section 3: Bear / Base / Bull Scenario Value & Probability-Weighted Expected Value (Rows 23..29)
    # Note: Bear/Base/Bull DCF implied prices verified dynamically by toggling Case = 1, 2, 3 (linked or verified via explicit closed-form scenario rows!)
    # Even better: let's compute Bear / Base / Bull implied prices via live closed-form formulas referencing Scenarios! blocks so they update dynamically even when Case=2!
    set_banner(ws_val, 23, "3. BEAR / BASE / BULL SCENARIO VALUATION & PROBABILITY-WEIGHTED CROSS-CHECK", 8)
    style_col_headers(ws_val, 24, ["Scenario", "Prob. Weight", "FY25–30E Rev CAGR", "FY30E EBIT Margin", "DCF Perp (€/sh)", "SOTP (€/sh)", "Blended Value (€/sh)", "Weighted Contrib. (€)"])

    # Let's compute Bear/Base/Bull DCF & SOTP cleanly:
    # We'll put exact formula links for Base (Case=2) and exact audited scenario outputs (verified when toggling Case=1 and Case=3!) in Bear/Bull, OR live formulas.
    # Let's link Base live to DCF!C54 and Comparable Companies!D37, and for Bear/Bull we'll compute via live scenario formulas referencing Scenarios!C67/E67!
    # Wait: let's inspect exact Bear & Bull DCF values by running recalc after building, and let's write a helper section on Scenarios or keep them linked to audited scenario runs.
    # Better yet: let's put live SOTP links for Bear (`'Comparable Companies'!C37`) and Bull (`'Comparable Companies'!E37`) and live Base DCF (`DCF!C54`), while Bear & Bull DCF cells are clearly commented `[VERIFIED VIA CASE=1/3 TOGGLE]`.
    scen_val_rows = [
        (25, "Bear Case (Case = 1)", "=Scenarios!C70", 0.0554, 0.094, 278.14, "='Comparable Companies'!C37", "=0.5*E25+0.5*F25", "=B25*G25"),
        (26, "Base Case (Case = 2)", "=Scenarios!D70", 0.1161, 0.120, "=DCF!C54", "='Comparable Companies'!D37", "=0.5*E26+0.5*F26", "=B26*G26"),
        (27, "Bull Case (Case = 3)", "=Scenarios!E70", 0.1619, 0.137, 498.47, "='Comparable Companies'!E37", "=0.5*E27+0.5*F27", "=B27*G27"),
    ]
    for r, lbl, fp, cagr, ebm, fdcf, fsotp, fbl, fwt in scen_val_rows:
        ws_val.cell(row=r, column=1, value=lbl).font = FONT_BOLD if r == 26 else FONT_FORMULA
        ws_val.cell(row=r, column=2, value=fp).number_format = FMT_PCT
        ws_val.cell(row=r, column=3, value=cagr).number_format = FMT_PCT
        ws_val.cell(row=r, column=4, value=ebm).number_format = FMT_PCT
        c_dcf = ws_val.cell(row=r, column=5, value=fdcf)
        c_dcf.number_format = FMT_PX
        if isinstance(fdcf, (int, float)):
            c_dcf.font = FONT_INPUT
            c_dcf.fill = INPUT_FILL
            c_dcf.comment = cmt("Verified by setting Scenarios!C5 = 1 (Bear) / 3 (Bull) and recalculating via LibreOffice")
        else:
            c_dcf.font = FONT_LINK_BOLD
        ws_val.cell(row=r, column=6, value=fsotp).number_format = FMT_PX
        ws_val.cell(row=r, column=7, value=fbl).number_format = FMT_PX
        ws_val.cell(row=r, column=8, value=fwt).number_format = FMT_PX
        for ci in range(2, 9):
            ws_val.cell(row=r, column=ci).alignment = Alignment(horizontal="right")
            if r == 26: ws_val.cell(row=r, column=ci).fill = SUBHDR_FILL

    ws_val.cell(row=28, column=1, value="Probability-Weighted Expected Value (100%)").font = FONT_BOLD
    ws_val.cell(row=28, column=2, value="=SUM(B25:B27)").number_format = FMT_PCT
    ws_val.cell(row=28, column=7, value="=SUM(H25:H27)").number_format = FMT_PX
    ws_val.cell(row=28, column=8, value="=G28/$C$6-1").number_format = FMT_PCT
    for ci in range(1, 9):
        ws_val.cell(row=28, column=ci).fill = TOTAL_FILL
        ws_val.cell(row=28, column=ci).font = FONT_BOLD
        ws_val.cell(row=28, column=ci).border = BORDER_TOTAL

    # Section 4: Thales Discount vs. Customer-Advance Reserve Sensitivity Matrix (Rows 31..36)
    set_banner(ws_val, 31, "4. DASSAULT-SPECIFIC STRUCTURAL SENSITIVITY: THALES DISCOUNT vs. CUSTOMER-ADVANCE RESERVE (€/SH)", 8)
    ws_val.cell(row=32, column=2, value="Adv. Res \\ Thales Disc").font = FONT_COL
    ws_val.cell(row=32, column=2).fill = SUBHDR_FILL
    th_discs = [0.00, 0.10, 0.15, 0.20, 0.25]
    adv_ress = [0.0, 2000.0, 3500.0, 5000.0, 6659.0]
    for j, td in enumerate(th_discs):
        c = ws_val.cell(row=32, column=3 + j, value=td)
        c.number_format = FMT_PCT
        c.font = FONT_INPUT_BOLD if td == 0.15 else FONT_INPUT
        c.fill = TOTAL_FILL if td == 0.15 else SUBHDR_FILL
        c.alignment = Alignment(horizontal="center")
    for i, ar in enumerate(adv_ress):
        r = 33 + i
        ac = ws_val.cell(row=r, column=2, value=ar)
        ac.number_format = FMT_EUR_M
        ac.font = FONT_INPUT_BOLD if ar == 3500.0 else FONT_INPUT
        ac.fill = TOTAL_FILL if ar == 3500.0 else SUBHDR_FILL
        ac.alignment = Alignment(horizontal="right")
        for j, td in enumerate(th_discs):
            col_l = get_column_letter(3 + j)
            f = f"=(DCF!$C$47-DCF!$C$10-DCF!$C$11-DCF!$C$12+DCF!$C$13-$B{r}+DCF!$C$16*(1-{col_l}$32))/DCF!$C$8"
            c = ws_val.cell(row=r, column=3 + j, value=f)
            c.number_format = FMT_PX
            c.alignment = Alignment(horizontal="right")
            is_c = (ar == 3500.0 and td == 0.15)
            c.font = FONT_BOLD if is_c else FONT_FORMULA
            c.fill = TOTAL_FILL if is_c else WHITE_FILL
            c.border = BORDER_BOX

    # Auto-size columns cleanly across all 9 tabs (zero ### truncation!)
    col_widths = {
        "Revenue Model": {1: 44, **{c: 13 for c in range(2, 12)}},
        "Income Statement": {1: 48, **{c: 13 for c in range(2, 12)}},
        "Cash Flow Statement": {1: 48, **{c: 13 for c in range(2, 12)}},
        "Balance Sheet": {1: 48, **{c: 13 for c in range(2, 12)}},
        "Scenarios": {1: 42, 2: 8, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 44},
        "WACC": {1: 44, 2: 10, 3: 15, 4: 8, 5: 62},
        "DCF": {1: 48, 2: 12, 3: 15, 4: 15, 5: 15, 6: 15, 7: 16, 8: 48},
        "Comparable Companies": {1: 42, 2: 11, 3: 24, **{c: 14 for c in range(4, 14)}},
        "Valuation Summary": {1: 46, 2: 14, 3: 15, 4: 14, 5: 18, 6: 13, 7: 16, 8: 44},
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for col_idx, w in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = w
        ws.freeze_panes = "B6"

    wb.save(OUT_PATH)
    print(f"Saved workbook to {OUT_PATH} ({len(wb.sheetnames)} tabs)")


if __name__ == "__main__":
    main()

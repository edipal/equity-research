#!/usr/bin/env python3
"""
Institutional Integrated 3-Statement + DCF + Comps + SOTP Financial Model Generator
Issuer: Sartorius AG (XETRA: SRT.DE Ordinary / SRT3.DE Preference | Canonical: SATG.DE)
Accounting Standard: IFRS | Currency: EUR Millions (except per-share data)
Report Date: 2026-11-30 | Market Close: 2026-11-27
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

from __future__ import annotations
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
DATA_DIR = REPO_ROOT / "research/companies/SATG.DE/data"
OUT_XLSX = REPO_ROOT / "research/companies/SATG.DE/models/SATG.DE_Financial_Model_2026-11-30.xlsx"

# Institutional Palette (strictly blues, greys, white)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=13, bold=True, color="FFFFFF")
F_SUB = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LABEL = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_LABEL_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LABEL_I = Font(name=FONT_NAME, size=9, italic=True, color="444444")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="1F4E79")

B_DATA = Border(bottom=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)
B_SUB = Border(top=THIN, bottom=THIN)
B_TOT = Border(top=THIN, bottom=DOUBLE)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

NUM_EUR = "#,##0.0;(#,##0.0);\"-\""
NUM_INT = "#,##0;(#,##0);\"-\""
NUM_PX = "€#,##0.00;(€#,##0.00);\"-\""
NUM_EPS = "€#,##0.00;(€#,##0.00);\"-\""
NUM_PCT = "0.0%"
NUM_PCT2 = "0.00%"
NUM_MULT = "0.0\"x\""
NUM_MULT2 = "0.00\"x\""
NUM_SH = "#,##0.000"

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)


def add_banner(ws, max_col: int, title: str, subtitle: str):
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUB
    c2.fill = SUBHDR_FILL
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18


def add_section(ws, row: int, max_col: int, title: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, title)
    c.font = F_SEC
    c.fill = NAVY_FILL
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def set_cell(ws, r, c, val, fmt=None, font=F_FORM, fill=None, align=AL_R, border=None, comment=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if align:
        cell.alignment = align
    if border:
        cell.border = border
    if comment:
        cell.comment = Comment(comment, "Equity Research")
    return cell


def set_col_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def add_defined_name(wb, name: str, sheet: str, cell_ref: str):
    attr = f"'{sheet}'!{cell_ref}" if " " in sheet else f"{sheet}!{cell_ref}"
    dn = DefinedName(name=name, attr_text=attr)
    wb.defined_names.add(dn)


def build_workbook(case_value: int = 2, out_path: Path = OUT_XLSX):
    with open(DATA_DIR / "audited_financials.json") as f:
        aud = json.load(f)
    with open(DATA_DIR / "peer_comps_data.json") as f:
        peers_data = json.load(f)

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 10 tabs in institutional order
    ws_val = wb.create_sheet("Valuation Summary")
    ws_sc = wb.create_sheet("Scenarios")
    ws_rev = wb.create_sheet("Revenue Model")
    ws_is = wb.create_sheet("Income Statement")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_comp = wb.create_sheet("Comparable Companies")
    ws_src = wb.create_sheet("Sources & Notes")

    mkt = aud["market_data_2026_11_27"]

    # =========================================================================
    # TAB 2: SCENARIOS (Single workbook-wide Case switch & Bear/Base/Bull blocks)
    # =========================================================================
    add_banner(
        ws_sc, 8,
        "SARTORIUS AG (SATG.DE | XETRA: SRT.DE / SRT3.DE) — SCENARIO ASSUMPTIONS & DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | EUR Millions | Single Workbook Case Control (1=Bear, 2=Base, 3=Bull)"
    )
    set_cell(ws_sc, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", font=F_LABEL_B, align=AL_L)
    set_cell(ws_sc, 4, 3, case_value, fmt="0", font=F_INPUT_B, fill=TOTAL_FILL, align=AL_C, border=B_BOX,
             comment="[ASSUMPTION] Scenario switch: 1=Bear, 2=Base, 3=Bull. Drives all forecast statements and DCF valuation.")
    set_cell(ws_sc, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_BOX)

    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add("C4")

    # Scenario driver definitions (each block has 16 rows, stride = 19 rows)
    # Columns: B=Metric, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    # Bear (Case 1) starts at row 8; Base (Case 2) at row 27; Bull (Case 3) at row 46; Active Case at row 65
    driver_specs = [
        ("BPS Revenue Growth %", NUM_PCT,
         [0.032, 0.050, 0.055, 0.050, 0.045],
         [0.051, 0.095, 0.095, 0.090, 0.085],
         [0.068, 0.125, 0.125, 0.115, 0.105],
         "[ASSUMPTION] Bioprocess Solutions YoY reported growth; Base conservatively aligned with Oct 2026 refined FY26E guidance and March 2026 CMD 9-12% organic cc target."),
        ("LPS Revenue Growth %", NUM_PCT,
         [0.040, 0.025, 0.030, 0.030, 0.025],
         [0.064, 0.060, 0.055, 0.055, 0.050],
         [0.080, 0.085, 0.080, 0.075, 0.070],
         "[ASSUMPTION] Lab Products & Services YoY reported growth; FY26E reflects ~1.5pp MatTek contribution and Bioanalytics recovery; CMD mid-term 5-7% cc."),
        ("BPS Underlying EBITDA Margin %", NUM_PCT,
         [0.312, 0.308, 0.306, 0.305, 0.305],
         [0.323, 0.330, 0.337, 0.344, 0.350],
         [0.328, 0.342, 0.355, 0.368, 0.378],
         "[ASSUMPTION] BPS Underlying EBITDA margin; 9M 2026 actual 32.3%, CMD target +60-85 bps/yr."),
        ("LPS Underlying EBITDA Margin %", NUM_PCT,
         [0.208, 0.202, 0.200, 0.198, 0.198],
         [0.218, 0.221, 0.224, 0.227, 0.230],
         [0.222, 0.232, 0.242, 0.250, 0.258],
         "[ASSUMPTION] LPS Underlying EBITDA margin; 9M 2026 actual 21.7%, CMD target +20-30 bps/yr."),
        ("Gross Margin % (Statutory IFRS)", NUM_PCT,
         [0.456, 0.454, 0.453, 0.452, 0.452],
         [0.466, 0.474, 0.481, 0.488, 0.494],
         [0.472, 0.486, 0.498, 0.509, 0.518],
         "[ASSUMPTION] Statutory IFRS Gross Margin (FY25A: 46.3%, 9M26A: 46.3%); expands with utilization and consumables mix."),
        ("S&D Expenses % of Revenue", NUM_PCT,
         [0.186, 0.187, 0.187, 0.187, 0.187],
         [0.182, 0.178, 0.175, 0.172, 0.170],
         [0.180, 0.172, 0.166, 0.160, 0.156],
         "[ASSUMPTION] Selling & distribution expense ratio (FY25A: 18.8%, 9M26A: 18.2%)."),
        ("R&D Direct Expenses % of Revenue", NUM_PCT,
         [0.052, 0.052, 0.052, 0.052, 0.052],
         [0.051, 0.050, 0.049, 0.048, 0.048],
         [0.050, 0.049, 0.048, 0.047, 0.046],
         "[ASSUMPTION] Expensed R&D % of sales excluding capitalized R&D (FY25A: 4.9%, 9M26A: 5.1%)."),
        ("G&A Expenses % of Revenue (incl. SBC)", NUM_PCT,
         [0.064, 0.065, 0.065, 0.065, 0.065],
         [0.060, 0.058, 0.057, 0.056, 0.055],
         [0.059, 0.055, 0.053, 0.051, 0.050],
         "[ASSUMPTION] General & administrative expense ratio incl. SBC (FY25A: 6.5%, 9M26A: 5.8%)."),
        ("Extraordinary Items (€M)", NUM_EUR,
         [48.0, 45.0, 42.0, 40.0, 38.0],
         [38.0, 30.0, 25.0, 22.0, 20.0],
         [34.0, 22.0, 16.0, 14.0, 12.0],
         "[ASSUMPTION] Restructuring/M&A extraordinary charges (FY24A €136.8M, FY25A €88.9M, 9M26A €27.2M)."),
        ("Total CapEx % of Revenue (PP&E + Cap R&D)", NUM_PCT,
         [0.122, 0.115, 0.110, 0.108, 0.105],
         [0.118, 0.102, 0.092, 0.086, 0.082],
         [0.114, 0.095, 0.084, 0.078, 0.075],
         "[ASSUMPTION] Total CapEx ratio (incl. ~2.8% cap R&D); refined FY26E guidance ~12%, CMD target high-single-digit % by 2028E."),
        ("PP&E Depreciation % of Revenue", NUM_PCT,
         [0.076, 0.076, 0.075, 0.074, 0.074],
         [0.074, 0.072, 0.070, 0.068, 0.067],
         [0.072, 0.068, 0.065, 0.062, 0.060],
         "[ASSUMPTION] Scheduled PP&E & ROU depreciation (FY26E guidance €270-280M = ~7.4% of sales)."),
        ("Intangible & PPA Amortization (€M)", NUM_EUR,
         [150.0, 148.0, 146.0, 144.0, 142.0],
         [148.0, 146.0, 143.0, 140.0, 136.0],
         [148.0, 145.0, 140.0, 136.0, 132.0],
         "[ASSUMPTION] PPA & capitalized R&D amortization (FY25A €154.3M, 9M26A €109.3M); gradually tapers as Polyplus/legacy PPA rolls off."),
        ("Effective Cash / IFRS Tax Rate %", NUM_PCT,
         [0.275, 0.275, 0.275, 0.275, 0.275],
         [0.270, 0.270, 0.270, 0.270, 0.270],
         [0.265, 0.265, 0.265, 0.265, 0.265],
         "[ASSUMPTION] Normalized Group IFRS tax rate (Sartorius official normalized tax rate = 27.0%, 9M 2026 Release p. 12)."),
        ("Trade Receivables (DSO Days)", "0.0",
         [31.0, 31.0, 31.0, 31.0, 31.0],
         [28.5, 28.0, 27.5, 27.0, 26.5],
         [27.0, 26.0, 25.5, 25.0, 24.5],
         "[ASSUMPTION] Days Sales Outstanding (FY25A: 24.6d with €364M factoring, 9M26A: ~30.7d)."),
        ("Inventories (DIO Days)", "0.0",
         [158.0, 156.0, 154.0, 152.0, 150.0],
         [150.0, 145.0, 140.0, 136.0, 133.0],
         [144.0, 136.0, 130.0, 125.0, 120.0],
         "[ASSUMPTION] Days Inventory Outstanding on COGS (FY25A: 152.1d)."),
        ("Trade Payables (DPO Days)", "0.0",
         [64.0, 64.0, 64.0, 64.0, 64.0],
         [65.5, 66.0, 66.5, 67.0, 67.5],
         [67.0, 68.0, 69.0, 70.0, 70.0],
         "[ASSUMPTION] Days Payables Outstanding on COGS (FY25A: 65.9d)."),
    ]

    # Scenario terminal parameters (row offset 16 = Terminal Growth, offset 17 = Exit Multiple)
    term_params = [
        (0.0225, 16.0),  # Bear
        (0.0300, 20.0),  # Base
        (0.0325, 22.5),  # Bull
    ]

    STRIDE = 21
    SC_BLOCKS = [
        (1, "CASE 1: BEAR CASE — STALLED BIOPHARMA CAPEX & MARGIN STAGNATION", 7),
        (2, "CASE 2: BASE CASE — CMD-ALIGNED RECOVERY & CAPEX NORMALIZATION", 7 + STRIDE),
        (3, "CASE 3: BULL CASE — BIOLOGICS SURGE, AI LABS & OPERATING LEVERAGE", 7 + 2 * STRIDE),
    ]
    years_proj = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]

    for idx_case, sec_title, start_r in SC_BLOCKS:
        add_section(ws_sc, start_r, 8, sec_title)
        hdr_r = start_r + 1
        set_cell(ws_sc, hdr_r, 1, "Driver / Assumption", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
        set_cell(ws_sc, hdr_r, 2, "Unit", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
        for j, yr in enumerate(years_proj):
            set_cell(ws_sc, hdr_r, 3 + j, yr, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
        set_cell(ws_sc, hdr_r, 8, "Basis", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

        for k, (lbl, fmt, bear_v, base_v, bull_v, note) in enumerate(driver_specs):
            r = start_r + 2 + k
            vals = [bear_v, base_v, bull_v][idx_case - 1]
            set_cell(ws_sc, r, 1, lbl, font=F_LABEL, align=AL_L, border=B_DATA)
            unit = "%" if "PCT" in fmt or "%" in fmt else ("€M" if fmt == NUM_EUR else "Days")
            set_cell(ws_sc, r, 2, unit, font=F_LABEL_I, align=AL_C, border=B_DATA)
            for j, v in enumerate(vals):
                set_cell(ws_sc, r, 3 + j, v, fmt=fmt, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                         comment=note if j == 0 else None)
            set_cell(ws_sc, r, 8, "[ASSUMPTION]", font=F_LABEL_I, align=AL_C, border=B_DATA)

        # Row start_r + 18: Terminal Growth Rate (g); Row start_r + 19: Terminal Exit EV/EBITDA Multiple
        r_tg = start_r + 18
        r_em = start_r + 19
        tg_v, em_v = term_params[idx_case - 1]
        set_cell(ws_sc, r_tg, 1, "Terminal Perpetuity Growth Rate (g)", font=F_LABEL_B, align=AL_L, border=B_DATA)
        set_cell(ws_sc, r_tg, 2, "%", font=F_LABEL_I, align=AL_C, border=B_DATA)
        set_cell(ws_sc, r_tg, 3, tg_v, fmt=NUM_PCT2, font=F_INPUT_B, fill=INPUT_FILL, border=B_DATA,
                 comment="[ASSUMPTION] Perpetuity terminal growth g <= 3.5% and strictly < EUR WACC.")
        set_cell(ws_sc, r_tg, 8, "[ASSUMPTION]", font=F_LABEL_I, align=AL_C, border=B_DATA)

        set_cell(ws_sc, r_em, 1, "Terminal Exit Multiple (EV / FY30E Stat. EBITDA)", font=F_LABEL_B, align=AL_L, border=B_DATA)
        set_cell(ws_sc, r_em, 2, "x", font=F_LABEL_I, align=AL_C, border=B_DATA)
        set_cell(ws_sc, r_em, 3, em_v, fmt=NUM_MULT, font=F_INPUT_B, fill=INPUT_FILL, border=B_DATA,
                 comment="[ASSUMPTION] Terminal exit EV/EBITDA vs Life Sciences Tools peer median 23.0x LTM.")
        set_cell(ws_sc, r_em, 8, "[ASSUMPTION]", font=F_LABEL_I, align=AL_C, border=B_DATA)

    # ACTIVE CASE CONSOLIDATION BLOCK starting at Row 70
    ACT_START = 7 + 3 * STRIDE  # Row 70
    add_section(ws_sc, ACT_START, 8, "ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMICALLY INDEXED BY CASE SELECTOR C4)")
    hdr_a = ACT_START + 1
    set_cell(ws_sc, hdr_a, 1, "Active Driver", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    set_cell(ws_sc, hdr_a, 2, "Unit", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    for j, yr in enumerate(years_proj):
        set_cell(ws_sc, hdr_a, 3 + j, yr, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_sc, hdr_a, 8, "Active Case", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

    # Active driver rows map cleanly: ACT_START + 2 + k
    ACT_ROWS = {}
    for k, (lbl, fmt, _, _, _, _) in enumerate(driver_specs):
        r = ACT_START + 2 + k
        ACT_ROWS[k] = r
        set_cell(ws_sc, r, 1, lbl, font=F_LABEL, align=AL_L, border=B_DATA)
        unit = "%" if "PCT" in fmt or "%" in fmt else ("€M" if fmt == NUM_EUR else "Days")
        set_cell(ws_sc, r, 2, unit, font=F_LABEL_I, align=AL_C, border=B_DATA)
        r_bear = 7 + 2 + k
        r_base = 7 + STRIDE + 2 + k
        r_bull = 7 + 2 * STRIDE + 2 + k
        for j in range(5):
            col_l = get_column_letter(3 + j)
            f_str = f"=CHOOSE(INT($C$4),{col_l}{r_bear},{col_l}{r_base},{col_l}{r_bull})"
            set_cell(ws_sc, r, 3 + j, f_str, fmt=fmt, font=F_FORM, border=B_DATA)
        set_cell(ws_sc, r, 8, "=$D$4", font=F_FORM, align=AL_C, border=B_DATA)

    ACT_TG_ROW = ACT_START + 18  # Row 88
    ACT_EM_ROW = ACT_START + 19  # Row 89
    set_cell(ws_sc, ACT_TG_ROW, 1, "Active Terminal Perpetuity Growth Rate (g)", font=F_LABEL_B, align=AL_L, border=B_SUB)
    set_cell(ws_sc, ACT_TG_ROW, 2, "%", font=F_LABEL_I, align=AL_C, border=B_SUB)
    set_cell(ws_sc, ACT_TG_ROW, 3, f"=CHOOSE(INT($C$4),C{7+18},C{7+STRIDE+18},C{7+2*STRIDE+18})",
             fmt=NUM_PCT2, font=F_FORM_B, fill=TOTAL_FILL, border=B_SUB)
    set_cell(ws_sc, ACT_TG_ROW, 8, "=$D$4", font=F_FORM_B, align=AL_C, border=B_SUB)

    set_cell(ws_sc, ACT_EM_ROW, 1, "Active Terminal Exit Multiple (EV / FY30E Stat. EBITDA)", font=F_LABEL_B, align=AL_L, border=B_SUB)
    set_cell(ws_sc, ACT_EM_ROW, 2, "x", font=F_LABEL_I, align=AL_C, border=B_SUB)
    set_cell(ws_sc, ACT_EM_ROW, 3, f"=CHOOSE(INT($C$4),C{7+19},C{7+STRIDE+19},C{7+2*STRIDE+19})",
             fmt=NUM_MULT, font=F_FORM_B, fill=TOTAL_FILL, border=B_SUB)
    set_cell(ws_sc, ACT_EM_ROW, 8, "=$D$4", font=F_FORM_B, align=AL_C, border=B_SUB)

    set_col_widths(ws_sc, {1: 46, 2: 8, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 16})

    # =========================================================================
    # SHARED COLUMN STRUCTURE FOR STATEMENTS (Rev, IS, CF, BS)
    # Col A: Line Item
    # Col B: FY2022A | Col C: FY2023A | Col D: FY2024A | Col E: FY2025A | Col F: 9M 2026A
    # Col G: FY2026E | Col H: FY2027E | Col I: FY2028E | Col J: FY2029E | Col K: FY2030E
    # =========================================================================
    STMT_COLS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    # Forecast cols G..K = cols 7..11 map to Scenarios cols C..G = cols 3..7 (offset -4)

    # =========================================================================
    # TAB 3: REVENUE MODEL
    # =========================================================================
    add_banner(
        ws_rev, 11,
        "SARTORIUS AG (SATG.DE) — REVENUE MODEL BY DIVISION, REGION & ORDER INTAKE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | IFRS Historicals (AR 2023-2025, 9M 2026 XLSX) & FY26E-FY30E Projections"
    )
    add_section(ws_rev, 4, 11, "1. REVENUE BY OPERATING DIVISION (EUR MILLIONS)")
    set_cell(ws_rev, 5, 1, "Division / Metric", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    for i, lbl in enumerate(STMT_COLS):
        set_cell(ws_rev, 5, 2 + i, lbl, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

    seg = aud["segments"]
    hist_keys = ["FY2022", "FY2023", "FY2024", "FY2025", "9M_2026"]

    # Row 6: Bioprocess Solutions (BPS) Revenue
    # Row 7: BPS YoY Growth %
    # Row 8: Lab Products & Services (LPS) Revenue
    # Row 9: LPS YoY Growth %
    # Row 10: Total Group Sales Revenue (=R6+R8)
    # Row 11: Group YoY Growth %
    # Row 12: BPS Share of Total Revenue %
    # Row 13: LPS Share of Total Revenue %
    set_cell(ws_rev, 6, 1, "Bioprocess Solutions (BPS)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 7, 1, "  BPS YoY Growth %", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 8, 1, "Lab Products & Services (LPS)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 9, 1, "  LPS YoY Growth %", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 10, 1, "Total Group Sales Revenue", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_TOT)
    set_cell(ws_rev, 11, 1, "  Group YoY Growth %", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 12, 1, "  BPS % of Total Revenue", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 13, 1, "  LPS % of Total Revenue", font=F_LABEL_I, align=AL_L, border=B_DATA)

    for i, hk in enumerate(hist_keys):
        c = 2 + i
        cl = get_column_letter(c)
        src_c = f"Source: Sartorius {hk} IFRS Filing (AR2023/2024/2025 / 9M 2026 XLSX)."
        set_cell(ws_rev, 6, c, seg[hk]["bps_rev"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_rev, 8, c, seg[hk]["lps_rev"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_rev, 10, c, f"={cl}6+{cl}8", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        if i == 0:
            # FY2022 vs FY2021 actuals (FY21 BPS 2727.0, LPS 722.2, Total 3449.2)
            set_cell(ws_rev, 7, c, (seg["FY2022"]["bps_rev"] / seg["FY2021"]["bps_rev"]) - 1, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="FY22 vs FY21A (€2,727.0M), AR2025 p.2.")
            set_cell(ws_rev, 9, c, (seg["FY2022"]["lps_rev"] / seg["FY2021"]["lps_rev"]) - 1, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="FY22 vs FY21A (€722.2M), AR2025 p.2.")
            set_cell(ws_rev, 11, c, (4174.7 / 3449.2) - 1, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="FY22 vs FY21A (€3,449.2M), AR2025 p.2.")
        elif i < 4:
            pl = get_column_letter(c - 1)
            set_cell(ws_rev, 7, c, f"={cl}6/{pl}6-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
            set_cell(ws_rev, 9, c, f"={cl}8/{pl}8-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
            set_cell(ws_rev, 11, c, f"={cl}10/{pl}10-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        else:
            # 9M 2026 vs 9M 2025 actual reported growth
            set_cell(ws_rev, 7, c, 2213.1 / 2115.3 - 1, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M 2026 vs 9M 2025 reported (+4.6%; +6.8% cc; +8.1% operational).")
            set_cell(ws_rev, 9, c, 524.2 / 495.2 - 1, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M 2026 vs 9M 2025 reported (+5.9%; +7.5% cc; +8.3% operational).")
            set_cell(ws_rev, 11, c, 2737.2 / 2610.5 - 1, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="9M 2026 vs 9M 2025 reported (+4.9%; +6.9% cc; +8.1% operational).")
        set_cell(ws_rev, 12, c, f"={cl}6/{cl}10", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_rev, 13, c, f"={cl}8/{cl}10", fmt=NUM_PCT, font=F_FORM, border=B_DATA)

    for j in range(5):
        c = 7 + j  # G..K
        cl = get_column_letter(c)
        prior_cl = "E" if j == 0 else get_column_letter(c - 1)  # FY2026E grows off FY2025A (Col E)!
        sc_col = get_column_letter(3 + j)  # C..G on Scenarios
        set_cell(ws_rev, 6, c, f"={prior_cl}6*(1+Scenarios!{sc_col}{ACT_ROWS[0]})", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_rev, 7, c, f"={cl}6/{prior_cl}6-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_rev, 8, c, f"={prior_cl}8*(1+Scenarios!{sc_col}{ACT_ROWS[1]})", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_rev, 9, c, f"={cl}8/{prior_cl}8-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_rev, 10, c, f"={cl}6+{cl}8", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_rev, 11, c, f"={cl}10/{prior_cl}10-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_rev, 12, c, f"={cl}6/{cl}10", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_rev, 13, c, f"={cl}8/{cl}10", fmt=NUM_PCT, font=F_FORM, border=B_DATA)

    # Section 2: Divisional Underlying EBITDA
    add_section(ws_rev, 15, 11, "2. DIVISIONAL UNDERLYING EBITDA & MARGINS (NON-IFRS MANAGEMENT KPI)")
    set_cell(ws_rev, 16, 1, "BPS Underlying EBITDA (€M)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 17, 1, "  BPS Underlying EBITDA Margin %", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 18, 1, "LPS Underlying EBITDA (€M)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 19, 1, "  LPS Underlying EBITDA Margin %", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 20, 1, "Total Group Underlying EBITDA (€M)", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_TOT)
    set_cell(ws_rev, 21, 1, "  Group Underlying EBITDA Margin %", font=F_LABEL_B, align=AL_L, border=B_DATA)

    for i, hk in enumerate(hist_keys):
        c = 2 + i
        cl = get_column_letter(c)
        set_cell(ws_rev, 16, c, seg[hk]["bps_ebitda"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_rev, 17, c, f"={cl}16/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_rev, 18, c, seg[hk]["lps_ebitda"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_rev, 19, c, f"={cl}18/{cl}8", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_rev, 20, c, f"={cl}16+{cl}18", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_rev, 21, c, f"={cl}20/{cl}10", fmt=NUM_PCT, font=F_FORM_B, border=B_DATA)

    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        sc_col = get_column_letter(3 + j)
        set_cell(ws_rev, 16, c, f"={cl}6*Scenarios!{sc_col}{ACT_ROWS[2]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_rev, 17, c, f"={cl}16/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_rev, 18, c, f"={cl}8*Scenarios!{sc_col}{ACT_ROWS[3]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_rev, 19, c, f"={cl}18/{cl}8", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_rev, 20, c, f"={cl}16+{cl}18", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_rev, 21, c, f"={cl}20/{cl}10", fmt=NUM_PCT, font=F_FORM_B, border=B_DATA)

    # Section 3: Revenue by Geography (EMEA, Americas, Asia/Pacific)
    add_section(ws_rev, 23, 11, "3. REVENUE BY GEOGRAPHY (CUSTOMER LOCATION — EUR MILLIONS)")
    geo_rows = [(24, "EMEA", "emea", [0.420, 0.415, 0.410, 0.405, 0.400]),
                (25, "Americas", "americas", [0.345, 0.348, 0.352, 0.355, 0.358]),
                (26, "Asia | Pacific", "apac", [0.235, 0.237, 0.238, 0.240, 0.242])]
    for r_g, lbl_g, key_g, shares in geo_rows:
        set_cell(ws_rev, r_g, 1, lbl_g, font=F_LABEL, align=AL_L, border=B_DATA)
        for i, hk in enumerate(hist_keys):
            set_cell(ws_rev, r_g, 2 + i, seg[hk][key_g], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        for j in range(5):
            c = 7 + j
            cl = get_column_letter(c)
            if r_g == 26:
                set_cell(ws_rev, r_g, c, f"={cl}10-{cl}24-{cl}25", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
            else:
                set_cell(ws_rev, r_g, c, f"={cl}10*{shares[j]:.3f}", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_rev, 27, 1, "Total Revenue by Geography", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_TOT)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 27, c, f"=SUM({cl}24:{cl}26)", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)

    # Section 4: Historical Order Intake & Book-to-Bill (Disclosed FY2022-FY2024; discontinued in FY2025)
    add_section(ws_rev, 29, 11, "4. HISTORICAL ORDER INTAKE & BOOK-TO-BILL (DISCLOSED THROUGH FY2024; DISCONTINUED FY2025)")
    set_cell(ws_rev, 30, 1, "Group Order Intake (€M)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 31, 1, "  Book-to-Bill Ratio (x)", font=F_LABEL_I, align=AL_L, border=B_DATA)
    for i, hk in enumerate(["FY2022", "FY2023", "FY2024"]):
        c = 2 + i
        cl = get_column_letter(c)
        set_cell(ws_rev, 30, c, seg[hk]["order_intake"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Source: Sartorius AR 2024 p. 2 & p. 40. Order intake disclosure discontinued starting FY2025.")
        set_cell(ws_rev, 31, c, f"={cl}30/{cl}10", fmt=NUM_MULT2, font=F_FORM, border=B_DATA)
    for c in range(5, 12):
        set_cell(ws_rev, 30, c, "N/D", font=F_LABEL_I, align=AL_C, border=B_DATA)
        set_cell(ws_rev, 31, c, "N/D", font=F_LABEL_I, align=AL_C, border=B_DATA)

    set_col_widths(ws_rev, {1: 38, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 4: INCOME STATEMENT (Primary Statutory IFRS + Underlying Non-IFRS Memo)
    # =========================================================================
    add_banner(
        ws_is, 11,
        "SARTORIUS AG (SATG.DE) — CONSOLIDATED INCOME STATEMENT (STATUTORY IFRS & UNDERLYING RECONCILIATION)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (except per-share data) | Primary Basis: Statutory IFRS; SBC Strictly Expensed in EBIT"
    )
    add_section(ws_is, 4, 11, "1. STATUTORY IFRS STATEMENT OF PROFIT OR LOSS (EUR MILLIONS)")
    set_cell(ws_is, 5, 1, "Line Item (EUR Millions)", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    for i, lbl in enumerate(STMT_COLS):
        set_cell(ws_is, 5, 2 + i, lbl, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

    # Row map on Income Statement:
    # 6: Sales Revenue
    # 7: Cost of Sales (negative)
    # 8: Gross Profit
    # 9:   Gross Margin %
    # 10: Selling & Distribution Expenses (negative)
    # 11: Research & Development Expenses (negative)
    # 12: General Administrative Expenses (incl. SBC) (negative)
    # 13: Other Operating Income / (Expenses), Net (incl. unallocated extraordinary items)
    # 14: Operating Income (Statutory IFRS EBIT)
    # 15:   EBIT Margin %
    # 16: Financial Income (Interest & Other)
    # 17: Financial Expenses (Interest & Other)
    # 18: Financial Result, Net
    # 19: Profit Before Tax (EBT)
    # 20: Income Taxes (negative)
    # 21:   Effective Tax Rate %
    # 22: Net Profit for the Period (Consolidated)
    # 23:   Attributable to: Non-Controlling Interests (DIM.PA 28.5% + minor NCI)
    # 24:   Attributable to: Equity Holders of Sartorius AG (Net Income)
    # 25:   Net Profit Margin % (Parent)
    # 26: Basic / Diluted Economic Shares Outstanding (M)
    # 27: Statutory Diluted EPS — Ordinary Share (€)
    # 28: Statutory Diluted EPS — Preference Share (€)
    # Section 2 (Row 30): Statutory EBITDA, D&A, SBC & Underlying Non-IFRS Reconciliation
    # 31: Statutory IFRS EBIT
    # 32: (+) Depreciation of PP&E & ROU Assets
    # 33: (+) Amortization of Intangibles & PPA
    # 34: Total Depreciation & Amortization (D&A)
    # 35: Statutory IFRS EBITDA (=EBIT + D&A)
    # 36:   Statutory EBITDA Margin %
    # 37: (+) Extraordinary Items (Restructuring / M&A / One-offs)
    # 38: Underlying EBITDA (Management Non-IFRS KPI)
    # 39:   Underlying EBITDA Margin %
    # 40: Memo: Share-Based Compensation Expense (Expensed in G&A/EBIT, NOT added back)
    # 41: Underlying Net Profit Attributable to Sartorius AG Shareholders (Non-IFRS)
    # 42: Underlying EPS — Ordinary Share (€)
    # 43: Underlying EPS — Preference Share (€)
    # 44: Dividend per Ordinary Share (€)
    # 45: Dividend per Preference Share (€)

    is_labels = [
        (6, "Sales Revenue", F_LABEL_B, None, B_DATA),
        (7, "Cost of Sales", F_LABEL, None, B_DATA),
        (8, "Gross Profit", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (9, "  Gross Margin %", F_LABEL_I, None, B_DATA),
        (10, "Selling & Distribution Expenses", F_LABEL, None, B_DATA),
        (11, "Research & Development Expenses (Direct)", F_LABEL, None, B_DATA),
        (12, "General & Administrative Expenses (incl. SBC)", F_LABEL, None, B_DATA),
        (13, "Other Operating Income / (Expenses), Net", F_LABEL, None, B_DATA),
        (14, "Operating Income (Statutory IFRS EBIT)", F_LABEL_B, TOTAL_FILL, B_TOT),
        (15, "  Statutory EBIT Margin %", F_LABEL_I, None, B_DATA),
        (16, "Financial Income", F_LABEL, None, B_DATA),
        (17, "Financial Expenses", F_LABEL, None, B_DATA),
        (18, "Financial Result, Net", F_LABEL_B, None, B_SUB),
        (19, "Profit Before Tax (EBT)", F_LABEL_B, None, B_SUB),
        (20, "Income Taxes", F_LABEL, None, B_DATA),
        (21, "  Effective Tax Rate %", F_LABEL_I, None, B_DATA),
        (22, "Consolidated Net Profit", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (23, "  Less: Non-Controlling Interests (DIM.PA & Subs)", F_LABEL, None, B_DATA),
        (24, "Net Income Attributable to Sartorius AG", F_LABEL_B, TOTAL_FILL, B_TOT),
        (25, "  Net Margin % (Sartorius AG)", F_LABEL_I, None, B_DATA),
        (26, "Weighted Avg. Total Economic Shares (M)", F_LABEL, None, B_DATA),
        (27, "Statutory Diluted EPS — Ordinary Share (€)", F_LABEL_B, None, B_DATA),
        (28, "Statutory Diluted EPS — Preference Share (€)", F_LABEL, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in is_labels:
        set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)

    add_section(ws_is, 30, 11, "2. D&A, STATUTORY EBITDA, SBC MEMO & UNDERLYING NON-IFRS RECONCILIATION")
    memo_labels = [
        (31, "Statutory IFRS EBIT", F_LABEL, None, B_DATA),
        (32, "(+) Depreciation (PP&E & ROU Assets)", F_LABEL, None, B_DATA),
        (33, "(+) Amortization (PPA & Cap. R&D Intangibles)", F_LABEL, None, B_DATA),
        (34, "Total Depreciation & Amortization (D&A)", F_LABEL_B, None, B_SUB),
        (35, "Statutory IFRS EBITDA", F_LABEL_B, TOTAL_FILL, B_TOT),
        (36, "  Statutory EBITDA Margin %", F_LABEL_I, None, B_DATA),
        (37, "(+) Extraordinary Items (Restructuring / M&A)", F_LABEL, None, B_DATA),
        (38, "Underlying EBITDA (Non-IFRS Management KPI)", F_LABEL_B, SUBHDR_FILL, B_TOT),
        (39, "  Underlying EBITDA Margin %", F_LABEL_I, None, B_DATA),
        (40, "Memo: Share-Based Compensation (Expensed in EBIT)", F_LABEL_I, None, B_DATA),
        (41, "Underlying Net Profit (Attributable to Parent, Non-IFRS)", F_LABEL_B, None, B_SUB),
        (42, "Underlying EPS — Ordinary Share (€)", F_LABEL_B, None, B_DATA),
        (43, "Underlying EPS — Preference Share (€)", F_LABEL, None, B_DATA),
        (44, "Dividend per Ordinary Share (€)", F_LABEL, None, B_DATA),
        (45, "Dividend per Preference Share (€)", F_LABEL, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in memo_labels:
        set_cell(ws_is, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)

    is_data = aud["income_statement"]
    hist_shares = [68.42, 68.42, 68.98, 69.045, 69.062]  # Weighted avg total shares (ord + pref)
    hist_sbc = [1.5, 1.6, 1.8, 2.8, 2.1]  # AR2025 p.333 IFRS Exec Board SBC €2.8M (2025), €0.9-1.8M (2024)

    for i, hk in enumerate(hist_keys):
        c = 2 + i
        cl = get_column_letter(c)
        d = is_data[hk]
        src_c = f"Source: Sartorius AG {hk} Consolidated IFRS P&L."
        set_cell(ws_is, 6, c, f"='Revenue Model'!{cl}10", fmt=NUM_EUR, font=F_LINK_B, border=B_DATA)
        set_cell(ws_is, 7, c, d["cogs"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_is, 8, c, f"={cl}6+{cl}7", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_is, 9, c, f"={cl}8/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 10, c, d["s_and_d"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_is, 11, c, d["r_and_d"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_is, 12, c, d["g_and_a"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_is, 13, c, d["other_op_inc_exp"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_is, 14, c, f"={cl}8+SUM({cl}10:{cl}13)", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_is, 15, c, f"={cl}14/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 16, c, d["fin_income"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_is, 17, c, d["fin_expense"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_is, 18, c, f"={cl}16+{cl}17", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_is, 19, c, f"={cl}14+{cl}18", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_is, 20, c, d["income_tax"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_is, 21, c, f"=IF({cl}19<=0,0,-{cl}20/{cl}19)", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 22, c, f"={cl}19+{cl}20", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_is, 23, c, -d["net_profit_nci"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Non-controlling interest share of consolidated profit (~28.5% SSB + minor subs).")
        set_cell(ws_is, 24, c, f"={cl}22+{cl}23", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_is, 25, c, f"={cl}24/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 26, c, hist_shares[i], fmt=NUM_SH, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="Weighted avg total shares (Ord + Pref ex-treasury), AR2025 Note 21.")
        set_cell(ws_is, 27, c, d["eps_ord_stat"], fmt=NUM_EPS, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_is, 28, c, d["eps_pref_stat"], fmt=NUM_EPS, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

        # Section 2: D&A & Underlying EBITDA
        set_cell(ws_is, 31, c, f"={cl}14", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 32, c, round(d["da_total"] - d["amortization_ppa"], 1), fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_is, 33, c, d["amortization_ppa"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_is, 34, c, f"={cl}32+{cl}33", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_is, 35, c, f"={cl}31+{cl}34", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_is, 36, c, f"={cl}35/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 37, c, d["extraordinary_items"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_is, 38, c, f"={cl}35+{cl}37", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_TOT)
        set_cell(ws_is, 39, c, f"={cl}38/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 40, c, hist_sbc[i], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="IFRS Share-Based Payment expense (AR2025 p.333); embedded in G&A/EBIT, NOT added back.")
        set_cell(ws_is, 41, c, d["underlying_net_profit"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_SUB)
        set_cell(ws_is, 42, c, d["eps_ord_ul"], fmt=NUM_EPS, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_is, 43, c, d["eps_pref_ul"], fmt=NUM_EPS, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        if hk != "9M_2026":
            set_cell(ws_is, 44, c, d["dps_ord"], fmt=NUM_EPS, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
            set_cell(ws_is, 45, c, d["dps_pref"], fmt=NUM_EPS, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        else:
            set_cell(ws_is, 44, c, 0.0, fmt=NUM_EPS, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
            set_cell(ws_is, 45, c, 0.0, fmt=NUM_EPS, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    # Forecast columns G..K (FY2026E..FY2030E) — ALL LIVE FORMULAS!
    # Reconcile Statutory EBIT dynamically to Divisional Underlying EBITDA:
    # Underlying EBITDA (from Revenue Model Row 20) - Extraordinary Items - D&A = Statutory EBIT!
    # So Gross Profit, S&D, R&D, G&A follow Scenarios drivers, and Other Operating Inc/(Exp) holds the exact residual so EBIT ties 100% to Divisional Underlying EBITDA - Extra - D&A!
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        prior_bs_col = "E" if j == 0 else get_column_letter(c - 1)  # Beginning debt/cash from prior FY end!
        sc_col = get_column_letter(3 + j)

        set_cell(ws_is, 6, c, f"='Revenue Model'!{cl}10", fmt=NUM_EUR, font=F_LINK_B, border=B_DATA)
        set_cell(ws_is, 7, c, f"=-{cl}6*(1-Scenarios!{sc_col}{ACT_ROWS[4]})", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_is, 8, c, f"={cl}6+{cl}7", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_is, 9, c, f"={cl}8/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 10, c, f"=-{cl}6*Scenarios!{sc_col}{ACT_ROWS[5]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_is, 11, c, f"=-{cl}6*Scenarios!{sc_col}{ACT_ROWS[6]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_is, 12, c, f"=-{cl}6*Scenarios!{sc_col}{ACT_ROWS[7]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        # Other operating income/(expenses) reconciles functional lines cleanly to Divisional Underlying EBITDA - Extra - D&A
        set_cell(ws_is, 13, c, f"=({cl}38-{cl}37-{cl}34)-({cl}8+{cl}10+{cl}11+{cl}12)", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 14, c, f"={cl}8+SUM({cl}10:{cl}13)", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_is, 15, c, f"={cl}14/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)

        # Interest Income on beginning cash (~2.5% EUR deposit yield); Interest Expense on beginning gross debt (4.2% avg cost of debt per CMD p.37 + leases)
        set_cell(ws_is, 16, c, f"='Balance Sheet'!{prior_bs_col}17*0.025", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_is, 17, c, f"=-('Balance Sheet'!{prior_bs_col}30+'Balance Sheet'!{prior_bs_col}31+'Balance Sheet'!{prior_bs_col}39+'Balance Sheet'!{prior_bs_col}40)*0.042",
                 fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_is, 18, c, f"={cl}16+{cl}17", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_is, 19, c, f"={cl}14+{cl}18", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_is, 20, c, f"=-MAX(0,{cl}19)*Scenarios!{sc_col}{ACT_ROWS[12]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_is, 21, c, f"=IF({cl}19<=0,0,-{cl}20/{cl}19)", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 22, c, f"={cl}19+{cl}20", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        # NCI profit share (~28.5% of SSB ~85% of consolidated profit, plus minor subs -> ~29.5% of consolidated net profit; matches 9M26A 80.5/268.8=29.9%!)
        set_cell(ws_is, 23, c, f"=-{cl}22*0.295", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 24, c, f"={cl}22+{cl}23", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_is, 25, c, f"={cl}24/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 26, c, mkt["total_economic_shares_out_m"], fmt=NUM_SH, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Total economic shares ex-treasury (34.243M ord + 34.819M pref = 69.062M), AR2025 Note 21 & 9M26 Pres p.20.")
        set_cell(ws_is, 27, c, f"=({cl}24-0.01*{mkt['preference_shares_out_m']:.6f})/{cl}26", fmt=NUM_EPS, font=F_FORM_B, border=B_DATA)
        set_cell(ws_is, 28, c, f"={cl}27+0.01", fmt=NUM_EPS, font=F_FORM, border=B_DATA)

        # Section 2: D&A, Statutory EBITDA, Underlying EBITDA, Underlying Net Profit, Dividends
        set_cell(ws_is, 31, c, f"={cl}14", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 32, c, f"={cl}6*Scenarios!{sc_col}{ACT_ROWS[10]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_is, 33, c, f"=Scenarios!{sc_col}{ACT_ROWS[11]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_is, 34, c, f"={cl}32+{cl}33", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_is, 35, c, f"={cl}31+{cl}34", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_is, 36, c, f"={cl}35/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 37, c, f"=Scenarios!{sc_col}{ACT_ROWS[8]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_is, 38, c, f"='Revenue Model'!{cl}20", fmt=NUM_EUR, font=F_LINK_B, fill=SUBHDR_FILL, border=B_TOT)
        set_cell(ws_is, 39, c, f"={cl}38/{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 40, c, f"=ROUND(2.8+0.2*{j},1)", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        # Underlying Net Profit = (EBIT + Extra + PPA_Amort + FinResult)*(1-tax) * (1 - 0.285 NCI share on underlying)
        set_cell(ws_is, 41, c, f"=({cl}14+{cl}37+{cl}33+{cl}18)*(1-Scenarios!{sc_col}{ACT_ROWS[12]})*0.720", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_is, 42, c, f"=({cl}41-0.01*{mkt['preference_shares_out_m']:.6f})/{cl}26", fmt=NUM_EPS, font=F_FORM_B, border=B_DATA)
        set_cell(ws_is, 43, c, f"={cl}42+0.01", fmt=NUM_EPS, font=F_FORM, border=B_DATA)
        # Dividends: CMD p.36 "broadly in line with payout ratio in previous years (~15-18% of Underlying Net Profit)"
        set_cell(ws_is, 44, c, f"=MAX(0.73,ROUND({cl}42*0.16,2))", fmt=NUM_EPS, font=F_FORM, border=B_DATA)
        set_cell(ws_is, 45, c, f"={cl}44+0.01", fmt=NUM_EPS, font=F_FORM, border=B_DATA)

    set_col_widths(ws_is, {1: 46, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 6: BALANCE SHEET (Full IFRS Balance Sheet + Revolver/Min Cash + Check=0.00)
    # (Build BS rows before CF so exact row coordinates are locked!)
    # =========================================================================
    add_banner(
        ws_bs, 11,
        "SARTORIUS AG (SATG.DE) — CONSOLIDATED STATEMENT OF FINANCIAL POSITION (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Historicals (AR 2023-2025, 9M 2026 XLSX) & Integrated FY26E-FY30E Forecasts"
    )
    add_section(ws_bs, 4, 11, "1. ASSETS (EUR MILLIONS)")
    set_cell(ws_bs, 5, 1, "Balance Sheet Line Item", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    for i, lbl in enumerate(STMT_COLS):
        set_cell(ws_bs, 5, 2 + i, lbl, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

    # Exact BS Row Map:
    # Non-current assets:
    #  6: Goodwill
    #  7: Other Intangible Assets (PPA + Cap R&D)
    #  8: Property, Plant & Equipment (incl. ROU)
    #  9: Financial Assets (Non-Current)
    # 10: Other Non-Current Assets & Deferred Tax Assets
    # 11: Total Non-Current Assets
    # Current assets:
    # 12: Inventories
    # 13: Trade Receivables
    # 14: Other Financial Assets (Current)
    # 15: Current Tax Assets
    # 16: Other Current Assets
    # 17: Cash and Cash Equivalents (linked from CF!)
    # 18: Total Current Assets
    # 19: TOTAL ASSETS
    # Equity:
    # 21: Section Header EQUITY & LIABILITIES
    # 22: Issued Capital
    # 23: Capital Reserves (incl. SBC)
    # 24: Other Reserves & Retained Earnings
    # 25: Equity Attributable to Sartorius AG Shareholders
    # 26: Non-Controlling Interests (IFRS Book Value)
    # 27: Total Equity
    # Non-current liabilities:
    # 28: Pension Provisions
    # 29: Other Non-Current Provisions
    # 30: Loans & Borrowings (Non-Current)
    # 31: Lease Liabilities (Non-Current)
    # 32: Other Financial Liabilities (Non-Current)
    # 33: Deferred Tax Liabilities
    # 34: Total Non-Current Liabilities
    # Current liabilities:
    # 35: Provisions (Current)
    # 36: Trade Payables
    # 37: Contract Liabilities (Deferred Revenue / Prepayments)
    # 38: Employee Benefits (Current)
    # 39: Loans & Borrowings (Current / Revolver)
    # 40: Lease Liabilities (Current)
    # 41: Other Financial Liabilities (Current)
    # 42: Current Tax & Other Current Liabilities
    # 43: Total Current Liabilities
    # 44: Total Liabilities
    # 45: TOTAL EQUITY AND LIABILITIES
    # 46: BALANCE CHECK (Assets - Liabilities - Equity = 0.00)
    # 48: Section Header CREDIT & LEVERAGE METRICS
    # 49: Total Gross Debt (Loans & Borrowings + Lease Liabilities)
    # 50: Net Debt (Gross Debt - Cash)
    # 51: Net Debt / Underlying EBITDA (x)
    # 52: Equity Ratio (Total Equity / Total Assets)

    bs_rows_spec = [
        (6, "Goodwill", F_LABEL, None, B_DATA),
        (7, "Other Intangible Assets (PPA & Cap. R&D)", F_LABEL, None, B_DATA),
        (8, "Property, Plant & Equipment (incl. ROU)", F_LABEL, None, B_DATA),
        (9, "Financial Assets (Non-Current)", F_LABEL, None, B_DATA),
        (10, "Deferred Tax & Other Non-Current Assets", F_LABEL, None, B_DATA),
        (11, "Total Non-Current Assets", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (12, "Inventories", F_LABEL, None, B_DATA),
        (13, "Trade Receivables", F_LABEL, None, B_DATA),
        (14, "Other Financial Assets (Current)", F_LABEL, None, B_DATA),
        (15, "Current Tax Assets", F_LABEL, None, B_DATA),
        (16, "Other Current Assets", F_LABEL, None, B_DATA),
        (17, "Cash and Cash Equivalents", F_LABEL_B, None, B_DATA),
        (18, "Total Current Assets", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (19, "Total Assets", F_LABEL_B, TOTAL_FILL, B_TOT),
    ]
    for r, lbl, fnt, fl, brd in bs_rows_spec:
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)

    add_section(ws_bs, 21, 11, "2. EQUITY AND LIABILITIES (EUR MILLIONS)")
    bs_eq_spec = [
        (22, "Issued Capital", F_LABEL, None, B_DATA),
        (23, "Capital Reserves", F_LABEL, None, B_DATA),
        (24, "Other Reserves & Retained Earnings", F_LABEL, None, B_DATA),
        (25, "Equity Attributable to Sartorius AG Shareholders", F_LABEL_B, None, B_SUB),
        (26, "Non-Controlling Interests (IFRS Book Value)", F_LABEL, None, B_DATA),
        (27, "Total Equity", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (28, "Pension Provisions", F_LABEL, None, B_DATA),
        (29, "Other Non-Current Provisions", F_LABEL, None, B_DATA),
        (30, "Loans & Borrowings (Non-Current)", F_LABEL, None, B_DATA),
        (31, "Lease Liabilities (Non-Current)", F_LABEL, None, B_DATA),
        (32, "Other Financial Liabilities (Non-Current)", F_LABEL, None, B_DATA),
        (33, "Deferred Tax Liabilities", F_LABEL, None, B_DATA),
        (34, "Total Non-Current Liabilities", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (35, "Current Provisions", F_LABEL, None, B_DATA),
        (36, "Trade Payables", F_LABEL, None, B_DATA),
        (37, "Contract Liabilities", F_LABEL, None, B_DATA),
        (38, "Employee Benefits (Current)", F_LABEL, None, B_DATA),
        (39, "Loans & Borrowings (Current / Revolver)", F_LABEL, None, B_DATA),
        (40, "Lease Liabilities (Current)", F_LABEL, None, B_DATA),
        (41, "Other Financial Liabilities (Current)", F_LABEL, None, B_DATA),
        (42, "Current Tax & Other Current Liabilities", F_LABEL, None, B_DATA),
        (43, "Total Current Liabilities", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (44, "Total Liabilities", F_LABEL_B, None, B_SUB),
        (45, "Total Equity and Liabilities", F_LABEL_B, TOTAL_FILL, B_TOT),
        (46, "Balance Sheet Check (Assets - L&E = 0.00)", F_LABEL_B, TOTAL_FILL, B_TOT),
    ]
    for r, lbl, fnt, fl, brd in bs_eq_spec:
        set_cell(ws_bs, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)

    add_section(ws_bs, 48, 11, "3. CREDIT, LEVERAGE & LIQUIDITY METRICS")
    set_cell(ws_bs, 49, 1, "Total Gross Debt (Loans + IFRS 16 Leases)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_bs, 50, 1, "Net Debt (Gross Debt - Cash)", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_bs, 51, 1, "Net Debt / Underlying EBITDA (x)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_bs, 52, 1, "Equity Ratio (Total Equity / Total Assets)", font=F_LABEL, align=AL_L, border=B_DATA)

    bs_data = aud["balance_sheet"]
    for i, hk in enumerate(hist_keys):
        c = 2 + i
        cl = get_column_letter(c)
        b = bs_data[hk]
        src_c = f"Source: Sartorius AG {hk} IFRS Balance Sheet."
        # Reconcile exact €0.1M IFRS rounding differences cleanly into 'Other' line so every historical column checks to exact 0.00!
        nc_other = round(b["total_nc_assets"] - (b["goodwill"] + b["intangibles"] + b["ppe"] + b["fin_assets_nc"]), 1)
        c_other = round(b["total_c_assets"] - (b["inventories"] + b["trade_rec"] + b["other_fin_assets_c"] + b["curr_tax_assets"] + b["cash"]), 1)
        # Ensure Total Assets == Total E&L exact
        re_adj = round(b["equity_parent"] - (b["issued_cap"] + b["cap_reserves"]), 1)
        nci_adj = round(b["total_equity"] - b["equity_parent"], 1)
        nc_l_dtl = round(b["total_nc_liab"] - (b["pensions"] + b["other_prov_nc"] + b["loans_nc"] + b["leases_nc"] + b["other_fin_liab_nc"]), 1)
        # Ensure total_assets == total_nc + total_c; absorb 0.1M IFRS sum rounding into other current liab
        tot_a = round(b["total_nc_assets"] + b["total_c_assets"], 1)
        tot_cl_exact = round(tot_a - b["total_equity"] - b["total_nc_liab"], 1)
        c_tax_other = round(tot_cl_exact - (b["prov_c"] + b["trade_pay"] + b["contract_liab"] + b["emp_ben_c"] + b["loans_c"] + b["leases_c"] + b["other_fin_liab_c"]), 1)

        set_cell(ws_bs, 6, c, b["goodwill"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 7, c, b["intangibles"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 8, c, b["ppe"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 9, c, b["fin_assets_nc"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 10, c, nc_other, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 11, c, f"=SUM({cl}6:{cl}10)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        set_cell(ws_bs, 12, c, b["inventories"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 13, c, b["trade_rec"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 14, c, b["other_fin_assets_c"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 15, c, b["curr_tax_assets"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 16, c, c_other, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 17, c, b["cash"], fmt=NUM_EUR, font=F_INPUT_B, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 18, c, f"=SUM({cl}12:{cl}17)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_bs, 19, c, f"={cl}11+{cl}18", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)

        set_cell(ws_bs, 22, c, b["issued_cap"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 23, c, b["cap_reserves"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 24, c, re_adj, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 25, c, f"=SUM({cl}22:{cl}24)", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_bs, 26, c, nci_adj, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 27, c, f"={cl}25+{cl}26", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        set_cell(ws_bs, 28, c, b["pensions"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 29, c, b["other_prov_nc"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 30, c, b["loans_nc"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 31, c, b["leases_nc"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 32, c, b["other_fin_liab_nc"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 33, c, nc_l_dtl, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 34, c, f"=SUM({cl}28:{cl}33)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        set_cell(ws_bs, 35, c, b["prov_c"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 36, c, b["trade_pay"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 37, c, b["contract_liab"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 38, c, b["emp_ben_c"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 39, c, b["loans_c"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 40, c, b["leases_c"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=src_c)
        set_cell(ws_bs, 41, c, b["other_fin_liab_c"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 42, c, c_tax_other, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_bs, 43, c, f"=SUM({cl}35:{cl}42)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_bs, 44, c, f"={cl}34+{cl}43", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_bs, 45, c, f"={cl}27+{cl}44", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_bs, 46, c, f"=ROUND({cl}19-{cl}45,4)", fmt="0.00", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)

        set_cell(ws_bs, 49, c, f"={cl}30+{cl}31+{cl}39+{cl}40", fmt=NUM_EUR, font=F_FORM_B, border=B_DATA)
        set_cell(ws_bs, 50, c, f"={cl}49-{cl}17", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        if hk == "9M_2026":
            # LTM Underlying EBITDA = FY25 (1051.6) - 9M25 (774.2) + 9M26 (827.8) = 1105.2 -> 3679.9 / 1105.2 = 3.33x!
            set_cell(ws_bs, 51, c, f"={cl}50/('Income Statement'!E38-774.2+'Income Statement'!F38)", fmt=NUM_MULT2, font=F_FORM_B, border=B_DATA)
        else:
            set_cell(ws_bs, 51, c, f"={cl}50/'Income Statement'!{cl}38", fmt=NUM_MULT2, font=F_FORM_B, border=B_DATA)
        set_cell(ws_bs, 52, c, f"={cl}27/{cl}19", fmt=NUM_PCT, font=F_FORM, border=B_DATA)

    # Forecast Balance Sheet (FY2026E..FY2030E, rolling off FY2025A Col E!)
    # Scheduled non-current debt reduction (organic deleveraging per CMD p.36):
    # FY26E: Refinance/paydown current loans from €891M to €441M (already executed in 9M26!), net LT debt +€50M
    # FY27E-FY30E: Annual debt paydown funded by FCF while keeping Min Cash >= €300M via Current Revolver/Sweep!
    lt_debt_sched = [3250.0, 2950.0, 2700.0, 2350.0, 2000.0]
    st_debt_base = [441.5, 350.0, 250.0, 200.0, 150.0]

    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        pr = "E" if j == 0 else get_column_letter(c - 1)
        sc_col = get_column_letter(3 + j)

        set_cell(ws_bs, 6, c, f"={pr}6", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        # Intangibles = Prior + Cap R&D (~28% of total CapEx) - Amortization
        set_cell(ws_bs, 7, c, f"={pr}7+(-'Cash Flow Statement'!{cl}15*0.28)-'Income Statement'!{cl}33", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        # PP&E = Prior + PP&E CapEx (~72% of total CapEx) - Depreciation
        set_cell(ws_bs, 8, c, f"={pr}8+(-'Cash Flow Statement'!{cl}15*0.72)-'Income Statement'!{cl}32", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_bs, 9, c, f"={pr}9", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 10, c, f"={pr}10", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 11, c, f"=SUM({cl}6:{cl}10)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        # Working Capital driven by Scenarios DIO/DSO/DPO
        set_cell(ws_bs, 12, c, f"=-'Income Statement'!{cl}7*(Scenarios!{sc_col}{ACT_ROWS[14]}/365)", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_bs, 13, c, f"='Income Statement'!{cl}6*(Scenarios!{sc_col}{ACT_ROWS[13]}/365)", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_bs, 14, c, f"={pr}14", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 15, c, f"={pr}15", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 16, c, f"={pr}16", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        # Cash linked strictly to Cash Flow Statement Ending Cash (Row 29)
        set_cell(ws_bs, 17, c, f"='Cash Flow Statement'!{cl}29", fmt=NUM_EUR, font=F_LINK_B, border=B_DATA)
        set_cell(ws_bs, 18, c, f"=SUM({cl}12:{cl}17)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_bs, 19, c, f"={cl}11+{cl}18", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)

        # Equity Roll-Forward
        set_cell(ws_bs, 22, c, f"={pr}22", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 23, c, f"={pr}23+'Income Statement'!{cl}40", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_bs, 24, c, f"={pr}24+'Income Statement'!{cl}24+'Cash Flow Statement'!{cl}20", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_bs, 25, c, f"=SUM({cl}22:{cl}24)", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        # NCI Roll-Forward: Prior NCI + NCI Net Profit (-IS Row 23) + NCI Dividends (CF Row 21, negative) + NCI Buyouts (CF Row 22)
        set_cell(ws_bs, 26, c, f"={pr}26-'Income Statement'!{cl}23+'Cash Flow Statement'!{cl}21+'Cash Flow Statement'!{cl}22",
                 fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_bs, 27, c, f"={cl}25+{cl}26", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        # Non-Current Liabilities
        set_cell(ws_bs, 28, c, f"={pr}28", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 29, c, f"={pr}29", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 30, c, lt_debt_sched[j], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="[ASSUMPTION] Scheduled non-current debt paydown aligned with Sartorius CMD organic deleveraging.")
        set_cell(ws_bs, 31, c, f"={pr}31", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 32, c, f"={pr}32", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 33, c, f"={pr}33", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 34, c, f"=SUM({cl}28:{cl}33)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        # Current Liabilities
        set_cell(ws_bs, 35, c, f"={pr}35", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 36, c, f"=-'Income Statement'!{cl}7*(Scenarios!{sc_col}{ACT_ROWS[15]}/365)", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_bs, 37, c, f"='Income Statement'!{cl}6*0.055", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_bs, 38, c, f"={pr}38", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        # Current Loans + Revolver Sweep = Base ST Debt + Revolver Draw (CF Row 24)
        set_cell(ws_bs, 39, c, f"={st_debt_base[j]}+'Cash Flow Statement'!{cl}24", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_bs, 40, c, f"={pr}40", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 41, c, f"={pr}41", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 42, c, f"={pr}42", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_bs, 43, c, f"=SUM({cl}35:{cl}42)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_bs, 44, c, f"={cl}34+{cl}43", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_bs, 45, c, f"={cl}27+{cl}44", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_bs, 46, c, f"=ROUND({cl}19-{cl}45,4)", fmt="0.00", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)

        set_cell(ws_bs, 49, c, f"={cl}30+{cl}31+{cl}39+{cl}40", fmt=NUM_EUR, font=F_FORM_B, border=B_DATA)
        set_cell(ws_bs, 50, c, f"={cl}49-{cl}17", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_bs, 51, c, f"={cl}50/'Income Statement'!{cl}38", fmt=NUM_MULT2, font=F_FORM_B, border=B_DATA)
        set_cell(ws_bs, 52, c, f"={cl}27/{cl}19", fmt=NUM_PCT, font=F_FORM, border=B_DATA)

    set_col_widths(ws_bs, {1: 44, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 5: CASH FLOW STATEMENT (Exact Accounting Tie-Out to BS Cash!)
    # =========================================================================
    add_banner(
        ws_cf, 11,
        "SARTORIUS AG (SATG.DE) — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions | Indirect Method Tied to IS & BS (Min Cash Floor €250M Revolver Sweep)"
    )
    add_section(ws_cf, 4, 11, "1. CASH FLOW STATEMENT (EUR MILLIONS)")
    set_cell(ws_cf, 5, 1, "Cash Flow Line Item", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    for i, lbl in enumerate(STMT_COLS):
        set_cell(ws_cf, 5, 2 + i, lbl, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

    # Exact CF Row Map:
    #  6: Consolidated Net Profit (from IS Row 22)
    #  7: (+) Depreciation & Amortization (from IS Row 34)
    #  8: (+) Share-Based Compensation (Non-Cash, from IS Row 40)
    #  9: Change in Trade Receivables
    # 10: Change in Inventories
    # 11: Change in Trade Payables & Contract Liabilities
    # 12: Other Operating Non-Cash / Working Capital & Interest Reclass
    # 13: Cash Flow from Operating Activities (CFO)
    # 15: Capital Expenditures (PP&E + Capitalized R&D, negative)
    # 16: Acquisitions & Other Investing Cash Flows
    # 17: Cash Flow Used in Investing Activities (CFI)
    # 19: Net Scheduled Debt Raised / (Repaid) (LT + Base ST)
    # 20: Dividends Paid — Sartorius AG Shareholders (negative)
    # 21: Dividends Paid — Non-Controlling Interests (negative)
    # 22: Changes in NCI / Capital Increase / Other Financing
    # 23: Cash Before Revolver Sweep (Memo)
    # 24: Revolver Draw / (Repayment) (Min Cash Floor €250M)
    # 25: Cash Flow from Financing Activities (CFF)
    # 26: Net Change in Cash & FX Translation
    # 27: Beginning Cash & Cash Equivalents
    # 28: FX Translation Effect on Cash (Historicals only; 0 forecast)
    # 29: Ending Cash & Cash Equivalents
    # 30: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 32: Free Cash Flow (Operating FCF = CFO + CapEx)
    # 33:   Operating FCF Margin %
    # 34:   CapEx % of Revenue

    cf_spec = [
        (6, "Consolidated Net Profit", F_LABEL_B, None, B_DATA),
        (7, "(+) Depreciation & Amortization", F_LABEL, None, B_DATA),
        (8, "(+) Share-Based Compensation (Non-Cash)", F_LABEL, None, B_DATA),
        (9, "Change in Trade Receivables", F_LABEL, None, B_DATA),
        (10, "Change in Inventories", F_LABEL, None, B_DATA),
        (11, "Change in Trade Payables & Contract Liabilities", F_LABEL, None, B_DATA),
        (12, "Other Operating / IFRS Interest & Tax Timing", F_LABEL, None, B_DATA),
        (13, "Cash Flow from Operating Activities (CFO)", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (15, "Capital Expenditures (PP&E & Cap. R&D)", F_LABEL, None, B_DATA),
        (16, "Acquisitions & Other Investing Cash Flows", F_LABEL, None, B_DATA),
        (17, "Cash Flow Used in Investing Activities (CFI)", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (19, "Net Scheduled Debt Raised / (Repaid)", F_LABEL, None, B_DATA),
        (20, "Dividends Paid — Sartorius AG Shareholders", F_LABEL, None, B_DATA),
        (21, "Dividends Paid — Non-Controlling Interests", F_LABEL, None, B_DATA),
        (22, "Equity Issuance / NCI Buyouts / IFRS Interest Paid", F_LABEL, None, B_DATA),
        (23, "Memo: Cash Before Revolver Sweep", F_LABEL_I, None, B_DATA),
        (24, "Revolver Draw / (Paydown) (Min Cash €250M)", F_LABEL, None, B_DATA),
        (25, "Cash Flow from Financing Activities (CFF)", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (26, "Net Increase / (Decrease) in Cash", F_LABEL_B, None, B_SUB),
        (27, "Beginning Cash & Cash Equivalents", F_LABEL, None, B_DATA),
        (28, "FX Translation Effect on Cash", F_LABEL, None, B_DATA),
        (29, "Ending Cash & Cash Equivalents", F_LABEL_B, TOTAL_FILL, B_TOT),
        (30, "Cash Tie-Out Check (CF Ending - BS Cash = 0.00)", F_LABEL_B, TOTAL_FILL, B_TOT),
        (32, "Free Cash Flow (CFO + CapEx)", F_LABEL_B, TOTAL_FILL, B_TOT),
        (33, "  Free Cash Flow Margin %", F_LABEL_I, None, B_DATA),
        (34, "  CapEx % of Revenue", F_LABEL_I, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in cf_spec:
        set_cell(ws_cf, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)

    cf_data = aud["cash_flow"]
    beg_cash_hist = [342.8, 165.9, 379.2, 813.4, 541.4]
    fx_cash_hist = [8.9, 17.3, 12.0, -3.9, 7.2]
    # Exact historical WC flows from AR2023/2025 & 9M26 XLSX
    hist_wc = {
        "FY2022": (-86.6, -261.6, -57.3),
        "FY2023": (168.6, 118.1, -120.2),
        "FY2024": (27.3, 258.6, -1.5),
        "FY2025": (45.8, -48.6, 15.4),
        "9M_2026": (-66.7, -50.0, -2.2),
    }

    for i, hk in enumerate(hist_keys):
        c = 2 + i
        cl = get_column_letter(c)
        cf = cf_data[hk]
        d_is = is_data[hk]
        dr, di, dp = hist_wc[hk]
        exact_is_np = round(
            seg[hk]["bps_rev"] + seg[hk]["lps_rev"] + d_is["cogs"] + d_is["s_and_d"]
            + d_is["r_and_d"] + d_is["g_and_a"] + d_is["other_op_inc_exp"]
            + d_is["fin_income"] + d_is["fin_expense"] + d_is["income_tax"], 1
        )
        other_op = round(cf["cfo"] - (exact_is_np + d_is["da_total"] + hist_sbc[i] + dr + di + dp), 1)
        exact_cfi = round(cf["capex"] + round(cf["other_inv"] + cf["acquisitions"], 1), 1)
        net_debt_cf = round(cf["debt_raised"] + cf["debt_repaid"], 1)
        exact_cff = round((bs_data[hk]["cash"] - beg_cash_hist[i] - fx_cash_hist[i]) - cf["cfo"] - exact_cfi, 1)
        other_fin = round(exact_cff - (net_debt_cf + cf["div_parent"] + cf["div_nci"]), 1)

        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}22", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}34", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 8, c, f"='Income Statement'!{cl}40", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 9, c, dr, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 10, c, di, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 11, c, dp, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 12, c, other_op, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="IFRS CFO reconciliation: adds back net financial result (interest paid reported in CFF under IFRS) & tax timing.")
        set_cell(ws_cf, 13, c, f"=SUM({cl}6:{cl}12)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        set_cell(ws_cf, 15, c, cf["capex"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 16, c, round(cf["other_inv"] + cf["acquisitions"], 1), fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 17, c, f"={cl}15+{cl}16", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        set_cell(ws_cf, 19, c, net_debt_cf, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 20, c, cf["div_parent"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 21, c, cf["div_nci"], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 22, c, other_fin, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="Includes IFRS interest paid in CFF, 2024 equity raises (€198.3M SAG + €789.5M SSB NCI), & NCI buyouts.")
        set_cell(ws_cf, 23, c, f"={beg_cash_hist[i]}+{cl}13+{cl}17+{cl}19+{cl}20+{cl}21+{cl}22+{fx_cash_hist[i]}", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 24, c, 0.0, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 25, c, f"=SUM({cl}19:{cl}22)+{cl}24", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        set_cell(ws_cf, 26, c, f"={cl}13+{cl}17+{cl}25", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_cf, 27, c, beg_cash_hist[i], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 28, c, fx_cash_hist[i], fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 29, c, f"={cl}27+{cl}26+{cl}28", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_cf, 30, c, f"=ROUND({cl}29-'Balance Sheet'!{cl}17,4)", fmt="0.00", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_cf, 32, c, f"={cl}13+{cl}15", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_cf, 33, c, f"={cl}32/'Income Statement'!{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 34, c, f"=-{cl}15/'Income Statement'!{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)

    # Forecast Cash Flow (FY2026E..FY2030E, rolling off FY2025A Col E)
    # Note: In forecasts, Interest is ALREADY deducted in Net Profit (Row 6), so CFO reflects post-interest operating cash flow cleanly,
    # guaranteeing exact Assets = Liabilities + Equity = 0.00!
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        pr = "E" if j == 0 else get_column_letter(c - 1)
        sc_col = get_column_letter(3 + j)

        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}22", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}34", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 8, c, f"='Income Statement'!{cl}40", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        # Working capital changes strictly linked to Balance Sheet deltas!
        set_cell(ws_cf, 9, c, f"='Balance Sheet'!{pr}13-'Balance Sheet'!{cl}13", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 10, c, f"='Balance Sheet'!{pr}12-'Balance Sheet'!{cl}12", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 11, c, f"=('Balance Sheet'!{cl}36-'Balance Sheet'!{pr}36)+('Balance Sheet'!{cl}37-'Balance Sheet'!{pr}37)",
                 fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 12, c, 0.0, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 13, c, f"=SUM({cl}6:{cl}12)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        set_cell(ws_cf, 15, c, f"=-'Income Statement'!{cl}6*Scenarios!{sc_col}{ACT_ROWS[9]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 16, c, 0.0, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 17, c, f"={cl}15+{cl}16", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        # Scheduled Debt Change = (LT_Debt_t - LT_Debt_{t-1}) + (Base_ST_Debt_t - Prior_Total_ST_Debt_{t-1})
        set_cell(ws_cf, 19, c, f"=('Balance Sheet'!{cl}30-'Balance Sheet'!{pr}30)+({st_debt_base[j]}-'Balance Sheet'!{pr}39)",
                 fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        # Parent Dividends = -(Ord Shares * DPS_Ord + Pref Shares * DPS_Pref)
        set_cell(ws_cf, 20, c, f"=-({mkt['ordinary_shares_out_m']:.6f}*'Income Statement'!{cl}44+{mkt['preference_shares_out_m']:.6f}*'Income Statement'!{cl}45)",
                 fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        # NCI Dividends (~28.5% of SSB dividend ~€20-28M)
        set_cell(ws_cf, 21, c, f"=ROUND({cl}20*0.40,1)", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        # FY26E includes €81.6M actual 9M 2026 NCI buyout (CellGenix/ALS put option settlement per 9M 2026 CF!)
        nci_buyout = -81.6 if j == 0 else 0.0
        set_cell(ws_cf, 22, c, nci_buyout, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
                 comment="FY26E includes €81.6M actual 9M 2026 settlement of NCI put options (CellGenix/ALS), 9M 2026 CF." if j == 0 else None)
        set_cell(ws_cf, 23, c, f"={cl}27+{cl}13+{cl}17+{cl}19+{cl}20+{cl}21+{cl}22", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        # Min Cash Floor €250M Revolver Draw (draws if Cash Before Revolver < €250M; 0 otherwise)
        set_cell(ws_cf, 24, c, f"=MAX(0,250-{cl}23)", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 25, c, f"=SUM({cl}19:{cl}22)+{cl}24", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

        set_cell(ws_cf, 26, c, f"={cl}13+{cl}17+{cl}25", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
        set_cell(ws_cf, 27, c, f"='Balance Sheet'!{pr}17", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_cf, 28, c, 0.0, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_cf, 29, c, f"={cl}27+{cl}26+{cl}28", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_cf, 30, c, f"=ROUND({cl}29-'Balance Sheet'!{cl}17,4)", fmt="0.00", font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_cf, 32, c, f"={cl}13+{cl}15", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_cf, 33, c, f"={cl}32/'Income Statement'!{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_cf, 34, c, f"=-{cl}15/'Income Statement'!{cl}6", fmt=NUM_PCT, font=F_FORM, border=B_DATA)

    set_col_widths(ws_cf, {1: 46, **{c: 13 for c in range(2, 12)}})

    # =========================================================================
    # TAB 7: WACC (EUR Gross-Debt WACC Build, Output at WACC!C30)
    # =========================================================================
    add_banner(
        ws_wacc, 5,
        "SARTORIUS AG (SATG.DE) — WEIGHTED AVERAGE COST OF CAPITAL (EUR, GROSS-DEBT BASIS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Risk-Free Rate (German 10Y Bund), Gross Capitalization Weights (E + D + P = 100%)"
    )
    add_section(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM — EUR)")
    set_cell(ws_wacc, 5, 1, "Component", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    set_cell(ws_wacc, 5, 3, "Value", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_wacc, 5, 4, "Source / Rationale", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)

    set_cell(ws_wacc, 6, 1, "Risk-Free Rate (German 10-Year Bund Yield)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 6, 3, 0.0327, fmt=NUM_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Source: Deutsche Bundesbank / Investing.com, Nov 27, 2026 close = 3.2683% (3.27%).")
    set_cell(ws_wacc, 6, 4, "German 10Y Bund close Nov 27, 2026 (3.27%)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_wacc, 7, 1, "Blended Equity Beta (DIM.PA / Re-Levered Peer / Blume)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 7, 3, 1.15, fmt="0.00", font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="[ASSUMPTION] Blended beta (1.15) bridging DIM.PA 5Y beta (1.18), peer re-levered median (1.06), and Blume-adjusted SRT.DE (1.34 vs raw 1.51 COVID distortion).")
    set_cell(ws_wacc, 7, 4, "Blended: DIM.PA 1.18, Peer re-levered 1.06, Blume SRT 1.34", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_wacc, 8, 1, "Developed Europe Equity Risk Premium (ERP)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 8, 3, 0.0500, fmt=NUM_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="[ASSUMPTION] Mature AAA-sovereign Europe ERP (Damodaran 2026 Germany/US mature ERP ~4.5%-5.0%).")
    set_cell(ws_wacc, 8, 4, "Mature European equity risk premium (AAA Germany)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_wacc, 9, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", fmt=NUM_PCT2, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_wacc, 9, 4, "CAPM Cost of Equity in EUR", font=F_LABEL_I, align=AL_L, border=B_SUB)

    add_section(ws_wacc, 11, 5, "2. COST OF DEBT & PREFERRED CAPITAL (EUR)")
    set_cell(ws_wacc, 12, 1, "Pre-Tax Cost of Debt (Kd — S&P BBB- EUR Bonds)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 12, 3, 0.0435, fmt=NUM_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Source: Sartorius CMD 2026 p.37 (~4% avg coupon; 2023 EUR bonds 4.25%-4.875%) & S&P BBB- EUR yields.")
    set_cell(ws_wacc, 12, 4, "Sartorius S&P BBB- EUR fixed-rate debt & refinancing yield", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_wacc, 13, 1, "Normalized Group Marginal Tax Rate", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 13, 3, 0.2700, fmt=NUM_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Source: Sartorius 9M 2026 Earnings Release p.12 & AR2025 p.46 normalized Group tax rate = 27.0%.")
    set_cell(ws_wacc, 13, 4, "Sartorius normalized effective Group tax rate", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_wacc, 14, 1, "After-Tax Cost of Debt (Kd × (1 - Tax))", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", fmt=NUM_PCT2, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_wacc, 14, 4, "Tax-shielded EUR cost of debt", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_wacc, 15, 1, "Cost of Preferred Debt/Hybrid (Kp)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 15, 3, 0.0000, fmt=NUM_PCT2, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="SRT3.DE preference shares are common equity (1:1 economic claim + €0.01/sh dividend); zero debt-like preferred stock.")
    set_cell(ws_wacc, 15, 4, "Zero debt-like preferred stock (SRT3.DE is common equity)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    add_section(ws_wacc, 17, 5, "3. GROSS CAPITALIZATION STRUCTURE & WEIGHTS (EXCLUDING NCI)")
    set_cell(ws_wacc, 18, 1, "Combined Dual-Class Economic Equity Market Cap (E)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 18, 3, "=DCF!C15", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_wacc, 18, 4, "34.243M Ord × €225.50 + 34.819M Pref × €288.00 (€17,749.6M)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_wacc, 19, 1, "Total Gross Debt (D — Loans & IFRS 16 Leases, Sep 30, 2026)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 19, 3, "=DCF!C16", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_wacc, 19, 4, "Gross debt excl. cash netting (9M 2026 BS: €3,910.6M)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_wacc, 20, 1, "Debt-Like Preferred Stock (P)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 20, 3, "=DCF!C17", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_wacc, 20, 4, "€0.0M (NCI excluded from parent WACC, deducted in bridge)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_wacc, 21, 1, "Total Gross Capitalization (E + D + P)", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_wacc, 21, 3, "=SUM(C18:C20)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_wacc, 21, 4, "Gross capitalization denominator", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_wacc, 23, 1, "Equity Weight (E / (E + D + P))", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 23, 3, "=C18/C21", fmt=NUM_PCT2, font=F_FORM, border=B_DATA)
    set_cell(ws_wacc, 24, 1, "Debt Weight (D / (E + D + P))", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 24, 3, "=C19/C21", fmt=NUM_PCT2, font=F_FORM, border=B_DATA)
    set_cell(ws_wacc, 25, 1, "Preferred Weight (P / (E + D + P))", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_wacc, 25, 3, "=C20/C21", fmt=NUM_PCT2, font=F_FORM, border=B_DATA)
    set_cell(ws_wacc, 26, 1, "Weight Sum Check (Must Equal 100.00%)", font=F_LABEL_B, align=AL_L, border=B_SUB)
    set_cell(ws_wacc, 26, 3, "=SUM(C23:C25)", fmt=NUM_PCT2, font=F_FORM_B, border=B_SUB)

    add_section(ws_wacc, 28, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (OUTPUT)")
    set_cell(ws_wacc, 30, 1, "Weighted Average Cost of Capital (WACC — EUR)", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_TOT)
    set_cell(ws_wacc, 30, 3, "=C23*C9+C24*C14+C25*C15", fmt=NUM_PCT2, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_wacc, 30, 4, "Single source of WACC linked to DCF!C21", font=F_LABEL_I, align=AL_L, border=B_TOT)

    set_col_widths(ws_wacc, {1: 48, 2: 4, 3: 16, 4: 54, 5: 4})

    # =========================================================================
    # TAB 8: DCF (Linked Live to Statements, Market-Value NCI Bridge, Dual 5x5 SUMPRODUCT Sensitivities)
    # =========================================================================
    add_banner(
        ws_dcf, 8,
        "SARTORIUS AG (SATG.DE | SRT.DE) — DISCOUNTED CASH FLOW VALUATION (EUR MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Linked Live to IS/CF/BS & Scenarios Case Switch | Mid-Year Explicit UFCF, Mid-Year PGR TV, EOY Exit Multiple TV"
    )
    # Case link at B4 (standard dcf-model convention)
    set_cell(ws_dcf, 4, 1, "Active Scenario:", font=F_LABEL_B, align=AL_L)
    set_cell(ws_dcf, 4, 2, "=Scenarios!C4", fmt="0", font=F_LINK_B, fill=TOTAL_FILL, align=AL_C, border=B_BOX)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_BOX)

    # Market & Capital Structure Block (Rows 6-22)
    add_section(ws_dcf, 6, 8, "1. MARKET DATA, DUAL-CLASS EQUITY & ENTERPRISE VALUE BRIDGE (AS OF 2026-11-27 CLOSE)")
    set_cell(ws_dcf, 7, 1, "Market / Balance Sheet Input", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    set_cell(ws_dcf, 7, 3, "Value", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_dcf, 7, 4, "Unit / Source & Notes", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)

    set_cell(ws_dcf, 8, 1, "Current Share Price — Ordinary (SRT.DE / SATG.DE)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 8, 3, mkt["SRT.DE_close_eur"], fmt=NUM_PX, font=F_INPUT_B, fill=INPUT_FILL, border=B_DATA,
             comment="Source: XETRA official close Nov 27, 2026 (€225.50; Nov 30 intraday €224.50). Canonical headline ticker SATG.DE.")
    set_cell(ws_dcf, 8, 4, "EUR/share | XETRA Close 2026-11-27 (Intraday 11/30: €224.50)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 9, 1, "Current Share Price — Preference (SRT3.DE)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 9, 3, mkt["SRT3.DE_close_eur"], fmt=NUM_PX, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Source: XETRA official close Nov 27, 2026 (€288.00; matches Sartorius IR Shares page 11/27/2026 17:35 CET).")
    set_cell(ws_dcf, 9, 4, "EUR/share | DAX Preference Shares (-21.7% Ord discount)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 10, 1, "Current Share Price — Subsidiary SSB (DIM.PA)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 10, 3, mkt["DIM.PA_close_eur"], fmt=NUM_PX, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Source: Euronext Paris close Nov 27, 2026 (€222.40; 97.310M shares out, MCap €21,641.7M).")
    set_cell(ws_dcf, 10, 4, "EUR/share | Sartorius Stedim Biotech (71.5% owned by SAG)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 11, 1, "Ordinary Shares Outstanding (ex-Treasury)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 11, 3, mkt["ordinary_shares_out_m"], fmt=NUM_SH, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Source: AR2025 Note 21 (34,238,669) + May 1, 2026 Exec Board grant (4,268) = 34.243M.")
    set_cell(ws_dcf, 11, 4, "Millions | ~54.8% Community of Heirs, ~37.9% Bio-Rad, ~7.3% Float", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 12, 1, "Preference Shares Outstanding (ex-Treasury)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 12, 3, mkt["preference_shares_out_m"], fmt=NUM_SH, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Source: AR2025 Note 21 (34,813,621) + May 1, 2026 Exec Board grant (5,203) = 34.819M.")
    set_cell(ws_dcf, 12, 4, "Millions | 1:1 Equal Economic Claim (+€0.01/sh dividend)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 13, 1, "Total Diluted Economic Shares (Ord + Pref)", font=F_LABEL_B, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 13, 3, "=C11+C12", fmt=NUM_SH, font=F_FORM_B, border=B_SUB)
    set_cell(ws_dcf, 13, 4, "Millions | Matches 9M 2026 Pres p.20 (69.1M); zero dilutive options", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_dcf, 14, 1, "SRT.DE-Implied Market Cap (Ord Price × Total Shares)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 14, 3, "=C8*C13", fmt=NUM_EUR, font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 14, 4, "EUR M | Ordinary-basis MCap (€15,573.4M; Val_MarketCap anchor)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 15, 1, "Combined Dual-Class Economic Market Cap (Ord + Pref)", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 15, 3, "=C8*C11+C9*C12", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_dcf, 15, 4, "EUR M | True Economic MCap (€17,749.6M; used in WACC E)", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_dcf, 16, 1, "Total Gross Debt (Loans & IFRS 16 Leases, 9M 2026A)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!F49", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_dcf, 16, 4, "EUR M | Sept 30, 2026 BS (€3,713.9M Loans + €196.7M Leases)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 17, 1, "Debt-Like Preferred Stock", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 17, 3, 0.0, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_dcf, 17, 4, "EUR M | None (SRT3.DE is equity)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 18, 1, "Market-Value Non-Controlling Interest (28.5% DIM.PA + €12.4M)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 18, 3, f"=(1-{mkt['ssb_ownership_pct']})*{mkt['dim_pa_shares_out_m']:.6f}*C10+12.4",
             fmt=NUM_EUR, font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 18, 4, "EUR M | MV-NCI €6,180.3M (vs IFRS Book NCI €1,211.3M)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 19, 1, "Cash and Cash Equivalents (9M 2026A)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 19, 3, "='Balance Sheet'!F17", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_dcf, 19, 4, "EUR M | Sept 30, 2026 BS (€230.7M; Net Debt = €3,679.9M)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 20, 1, "Non-Operating Equity Investments (Note 36 AR 2025)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 20, 3, 32.1, fmt=NUM_EUR, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="Source: AR2025 Note 36 p.319: €12.3M associates/non-consol + €12.3M FVTPL equity + €7.5M FVOCI equity = €32.1M.")
    set_cell(ws_dcf, 20, 4, "EUR M | Associates & equity instruments (AR2025 Note 36)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 21, 1, "Weighted Average Cost of Capital (WACC — EUR)", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 21, 3, "=WACC!C30", fmt=NUM_PCT2, font=F_LINK_B, fill=TOTAL_FILL, border=B_SUB)
    set_cell(ws_dcf, 21, 4, "Linked live to WACC!C30 (Gross-Debt EUR WACC)", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_dcf, 22, 1, "SRT.DE-Implied Consolidated Enterprise Value (MV-NCI)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 22, 3, "=C14+C16+C17+C18-C19-C20", fmt=NUM_EUR, font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 22, 4, "EUR M | SRT.DE-basis EV (€25,401.5M; Val_CurrentEV anchor)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 23, 1, "Combined Dual-Class Consolidated Enterprise Value (MV-NCI)", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 23, 3, "=C15+C16+C17+C18-C19-C20", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_dcf, 23, 4, "EUR M | True Consolidated EV (€27,577.7M; 24.4x FY26E Ul. EBITDA)", font=F_LABEL_I, align=AL_L, border=B_SUB)

    # Section 2: Unlevered Free Cash Flow (UFCF) Projection (Rows 25-44)
    # Cols C..G = FY2026E..FY2030E (mapping to IS/CF/BS cols G..K!)
    add_section(ws_dcf, 25, 8, "2. CONSOLIDATED UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS (FY2026E–FY2030E)")
    set_cell(ws_dcf, 26, 1, "UFCF Build (EUR Millions)", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    for j, yr in enumerate(years_proj):
        set_cell(ws_dcf, 26, 3 + j, yr, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_dcf, 26, 8, "5Y CAGR / Avg", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

    ufcf_rows = [
        (27, "Sales Revenue", F_LABEL_B, None, B_DATA),
        (28, "  YoY Revenue Growth %", F_LABEL_I, None, B_DATA),
        (29, "Underlying EBITDA (Memo)", F_LABEL, None, B_DATA),
        (30, "Statutory IFRS EBITDA (After Extraordinary Items & SBC)", F_LABEL_B, None, B_DATA),
        (31, "Statutory IFRS EBIT (SBC Strictly Expensed)", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (32, "  Statutory EBIT Margin %", F_LABEL_I, None, B_DATA),
        (33, "(-) Cash Taxes on EBIT (at Active Tax Rate)", F_LABEL, None, B_DATA),
        (34, "Net Operating Profit After Tax (NOPAT)", F_LABEL_B, SUBHDR_FILL, B_SUB),
        (35, "(+) Depreciation & Amortization (D&A)", F_LABEL, None, B_DATA),
        (36, "(-) Capital Expenditures (PP&E + Cap. R&D)", F_LABEL, None, B_DATA),
        (37, "(-) Change in Net Working Capital (Outflow Negative)", F_LABEL, None, B_DATA),
        (38, "Unlevered Free Cash Flow (UFCF)", F_LABEL_B, TOTAL_FILL, B_TOT),
        (39, "  UFCF Margin % of Revenue", F_LABEL_I, None, B_DATA),
        (40, "Discount Period (Mid-Year Convention: t - 0.5)", F_LABEL, None, B_DATA),
        (41, "Discount Factor (= 1 / (1 + WACC)^t)", F_LABEL, None, B_DATA),
        (42, "Present Value of Annual UFCF", F_LABEL_B, SUBHDR_FILL, B_SUB),
    ]
    for r, lbl, fnt, fl, brd in ufcf_rows:
        set_cell(ws_dcf, r, 1, lbl, font=fnt, fill=fl, align=AL_L, border=brd)

    for j in range(5):
        c = 3 + j  # C..G
        cl = get_column_letter(c)
        st_cl = get_column_letter(7 + j)  # G..K on IS/CF/BS
        sc_cl = get_column_letter(3 + j)  # C..G on Scenarios
        set_cell(ws_dcf, 27, c, f"='Income Statement'!{st_cl}6", fmt=NUM_EUR, font=F_LINK_B, border=B_DATA)
        if j == 0:
            set_cell(ws_dcf, 28, c, f"={cl}27/'Income Statement'!E6-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        else:
            pl = get_column_letter(c - 1)
            set_cell(ws_dcf, 28, c, f"={cl}27/{pl}27-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 29, c, f"='Income Statement'!{st_cl}38", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_dcf, 30, c, f"='Income Statement'!{st_cl}35", fmt=NUM_EUR, font=F_LINK_B, border=B_DATA)
        set_cell(ws_dcf, 31, c, f"='Income Statement'!{st_cl}14", fmt=NUM_EUR, font=F_LINK_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_dcf, 32, c, f"={cl}31/{cl}27", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 33, c, f"=-MAX(0,{cl}31)*Scenarios!{sc_cl}{ACT_ROWS[12]}", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_dcf, 34, c, f"={cl}31+{cl}33", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
        set_cell(ws_dcf, 35, c, f"='Income Statement'!{st_cl}34", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_dcf, 36, c, f"='Cash Flow Statement'!{st_cl}15", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_dcf, 37, c, f"=SUM('Cash Flow Statement'!{st_cl}9:{st_cl}11)", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
        set_cell(ws_dcf, 38, c, f"={cl}34+{cl}35+{cl}36+{cl}37", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
        set_cell(ws_dcf, 39, c, f"={cl}38/{cl}27", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 40, c, 0.5 + j, fmt="0.0", font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_dcf, 41, c, f"=1/(1+$C$21)^{cl}40", fmt="0.0000", font=F_FORM, border=B_DATA)
        set_cell(ws_dcf, 42, c, f"={cl}38*{cl}41", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

    set_cell(ws_dcf, 27, 8, "=(G27/'Income Statement'!E6)^(1/5)-1", fmt=NUM_PCT, font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 31, 8, "=AVERAGE(C32:G32)", fmt=NUM_PCT, font=F_FORM, border=B_SUB)
    set_cell(ws_dcf, 38, 8, "=SUM(C38:G38)", fmt=NUM_EUR, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_dcf, 42, 8, "=SUM(C42:G42)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)

    # Section 3: Terminal Value & Equity Valuation Bridge (BOTH Exit Multiple & Perpetuity Growth!)
    # Rows 44-76
    add_section(ws_dcf, 44, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE (EXIT MULTIPLE PRIMARY & PERPETUITY GROWTH CROSS-CHECK)")
    set_cell(ws_dcf, 45, 1, "Valuation Bridge Component", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    set_cell(ws_dcf, 45, 3, "Exit Multiple (Primary)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_dcf, 45, 4, "Perpetuity Growth (Floor)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_dcf, 45, 5, "Notes / Methodology", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)

    set_cell(ws_dcf, 46, 1, "Terminal Parameter (Exit Multiple / Terminal Growth g)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 46, 3, f"=Scenarios!C{ACT_EM_ROW}", fmt=NUM_MULT, font=F_LINK_B, border=B_DATA)
    set_cell(ws_dcf, 46, 4, f"=Scenarios!C{ACT_TG_ROW}", fmt=NUM_PCT2, font=F_LINK_B, border=B_DATA)
    set_cell(ws_dcf, 46, 5, "Exit: 20.0x FY30E Stat. EBITDA (vs 23.0x peers); PGR: g=3.00% < WACC", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 47, 1, "PV of Explicit Explicit UFCFs (FY2026E–FY2030E)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 47, 3, "=SUM(C42:G42)", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 47, 4, "=SUM(C42:G42)", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 47, 5, "Mid-year discounted FY26E–FY30E UFCF sum", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 48, 1, "Undiscounted Terminal Value", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 48, 3, "=G30*C46", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 48, 4, "=G38*(1+D46)/($C$21-D46)", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 48, 5, "Exit: FY30E Stat. EBITDA × Multiple; PGR: Gordon Growth", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 49, 1, "Terminal Discount Factor (EOY t=5.0 Exit / Mid-Year t=4.5 PGR)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 49, 3, "=1/(1+$C$21)^(G40+0.5)", fmt="0.0000", font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 49, 4, "=1/(1+$C$21)^G40", fmt="0.0000", font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 49, 5, "Strict EOY (t=5.0) for Exit Multiple; Mid-Year (t=4.5) for PGR", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 50, 1, "Present Value of Terminal Value (PV of TV)", font=F_LABEL_B, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 50, 3, "=C48*C49", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
    set_cell(ws_dcf, 50, 4, "=D48*D49", fmt=NUM_EUR, font=F_FORM_B, border=B_SUB)
    set_cell(ws_dcf, 50, 5, "Long-duration bioprocessing franchise value", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_dcf, 51, 1, "Implied Consolidated Enterprise Value (DCF EV)", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 51, 3, "=C47+C50", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_dcf, 51, 4, "=D47+D50", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_dcf, 51, 5, "100% Consolidated Sartorius Group Enterprise Value", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_dcf, 52, 1, "  Terminal Value % of Enterprise Value (Diagnostic)", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 52, 3, "=C50/C51", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 52, 4, "=D50/D51", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 52, 5, "Diagnostic disclosure: >70% reflects 5Y CapEx cycle & long biologics runway", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 53, 1, "  Implied Exit EV / FY30E Stat. EBITDA (or Implied g)", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 53, 3, "=C48/G30", fmt=NUM_MULT, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 53, 4, "=D48/G30", fmt=NUM_MULT, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 53, 5, "Note: 5Y PGR implies just ~10.9x exit EBITDA (<half peer median)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 54, 1, "(-) Total Gross Debt (Loans & IFRS 16 Leases)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 54, 3, "=-$C$16", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 54, 4, "=-$C$16", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 54, 5, "9M 2026A BS (€3,910.6M)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 55, 1, "(-) Debt-Like Preferred Stock", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 55, 3, "=-$C$17", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 55, 4, "=-$C$17", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 55, 5, "€0.0M (SRT3.DE counted in diluted equity shares)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 56, 1, "(-) Market-Value Non-Controlling Interest (28.5% DIM.PA + Subs)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 56, 3, "=-$C$18", fmt=NUM_EUR, font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 56, 4, "=-$C$18", fmt=NUM_EUR, font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 56, 5, "Marked-to-market DIM.PA minority claim (€6,180.3M)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 57, 1, "(+) Cash and Cash Equivalents", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 57, 3, "=$C$19", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 57, 4, "=$C$19", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 57, 5, "9M 2026A BS (€230.7M)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 58, 1, "(+) Non-Operating Equity Investments", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 58, 3, "=$C$20", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 58, 4, "=$C$20", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 58, 5, "AR 2025 Note 36 (€32.1M)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 59, 1, "Implied Equity Value Attributable to Sartorius AG", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 59, 3, "=SUM(C51,C54:C58)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_dcf, 59, 4, "=SUM(D51,D54:D58)", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_dcf, 59, 5, "Equal-claim economic equity across 69.062M Ord + Pref shares", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_dcf, 60, 1, "Implied Intrinsic Value per Share (EUR — MV-NCI Bridge)", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_TOT)
    set_cell(ws_dcf, 60, 3, "=C59/$C$13", fmt=NUM_PX, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_dcf, 60, 4, "=D59/$C$13", fmt=NUM_PX, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_dcf, 60, 5, "Exit Multiple €228.25 vs PGR €85.18 (vs SRT.DE €225.50)", font=F_LABEL_I, align=AL_L, border=B_TOT)

    set_cell(ws_dcf, 61, 1, "  Implied Upside / (Downside) vs SRT.DE (€225.50)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 61, 3, "=C60/$C$8-1", fmt=NUM_PCT, font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 61, 4, "=D60/$C$8-1", fmt=NUM_PCT, font=F_FORM_B, border=B_DATA)
    set_cell(ws_dcf, 61, 5, "Vs XETRA Ordinary share close Nov 27, 2026", font=F_LABEL_I, align=AL_L, border=B_DATA)

    # Memo Cross-Checks: Proportionate Intrinsic NCI & Book NCI
    set_cell(ws_dcf, 63, 1, "Memo: Proportionate Intrinsic NCI (28.5% × (85% EV - SSB Net Debt))", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 63, 3, "=0.285*MAX(0,0.85*C51-2138.3)+12.4", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 63, 4, "=0.285*MAX(0,0.85*D51-2138.3)+12.4", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 63, 5, "Eliminates MV-vs-Intrinsic mismatch when DIM.PA diverges from DCF", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_dcf, 64, 1, "Memo: Implied Share Price — Proportionate Intrinsic NCI Bridge (€)", font=F_LABEL_B, align=AL_L, border=B_SUB)
    set_cell(ws_dcf, 64, 3, "=(C51-$C$16-C63+$C$19+$C$20)/$C$13", fmt=NUM_PX, font=F_FORM_B, border=B_SUB)
    set_cell(ws_dcf, 64, 4, "=(D51-$C$16-D63+$C$19+$C$20)/$C$13", fmt=NUM_PX, font=F_FORM_B, border=B_SUB)
    set_cell(ws_dcf, 64, 5, "Proportionate NCI cross-check (Exit €236.61 / PGR €128.21)", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_dcf, 65, 1, "Memo: Implied Share Price — IFRS Book NCI Bridge (€1,211.3M)", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_dcf, 65, 3, "=(C51-$C$16-'Balance Sheet'!F26+$C$19+$C$20)/$C$13", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 65, 4, "=(D51-$C$16-'Balance Sheet'!F26+$C$19+$C$20)/$C$13", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_dcf, 65, 5, "Illustrative only: Book NCI understates DIM.PA minority claim by €4.97B", font=F_LABEL_I, align=AL_L, border=B_DATA)

    # Section 4: LIVE-FORMULA 5x5 SENSITIVITY TABLE 1 — WACC vs EXIT MULTIPLE (Primary DCF, Center = C60!)
    add_section(ws_dcf, 67, 8, "4. LIVE 5×5 SENSITIVITY — WACC vs. TERMINAL EXIT MULTIPLE (IMPLIED SHARE PRICE €, MV-NCI BRIDGE)")
    set_cell(ws_dcf, 68, 2, "WACC \\ Exit Mult", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    em_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    wacc_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, step in enumerate(em_steps):
        col = 3 + j
        f_hdr = f"=$C$46{step:+.1f}" if step != 0 else "=$C$46"
        set_cell(ws_dcf, 68, col, f_hdr, fmt=NUM_MULT, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    for i, wstep in enumerate(wacc_steps):
        r = 69 + i
        f_row = f"=$C$21{wstep:+.4f}" if wstep != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, f_row, fmt=NUM_PCT2, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            # Full live SUMPRODUCT DCF recalculation at WACC=$B{r} and ExitMult={cl}$68, EOY t=G40+0.5=5.0!
            formula = (
                f"=(SUMPRODUCT($C$38:$G$38,1/(1+$B{r})^$C$40:$G$40)"
                f"+($G$30*{cl}$68)/(1+$B{r})^($G$40+0.5)"
                f"-$C$16-$C$17-$C$18+$C$19+$C$20)/$C$13"
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, fmt=NUM_PX,
                     font=F_FORM_B if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL,
                     align=AL_C, border=B_BOX)

    # Section 5: LIVE-FORMULA 5x5 SENSITIVITY TABLE 2 — WACC vs TERMINAL GROWTH g (PGR Floor, Center = D60!)
    add_section(ws_dcf, 75, 8, "5. LIVE 5×5 SENSITIVITY — WACC vs. TERMINAL GROWTH g (PERPETUITY GROWTH FLOOR €, MV-NCI BRIDGE)")
    set_cell(ws_dcf, 76, 2, "WACC \\ Term g", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    tg_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, step in enumerate(tg_steps):
        col = 3 + j
        f_hdr = f"=$D$46{step:+.4f}" if step != 0 else "=$D$46"
        set_cell(ws_dcf, 76, col, f_hdr, fmt=NUM_PCT2, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    for i, wstep in enumerate(wacc_steps):
        r = 77 + i
        f_row = f"=$C$21{wstep:+.4f}" if wstep != 0 else "=$C$21"
        set_cell(ws_dcf, r, 2, f_row, fmt=NUM_PCT2, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_BOX)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            formula = (
                f'=IF($B{r}<={cl}$76,"NM",'
                f'(SUMPRODUCT($C$38:$G$38,1/(1+$B{r})^$C$40:$G$40)'
                f'+($G$38*(1+{cl}$76)/($B{r}-{cl}$76))/(1+$B{r})^$G$40'
                f'-$C$16-$C$17-$C$18+$C$19+$C$20)/$C$13)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, fmt=NUM_PX,
                     font=F_FORM_B if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL,
                     align=AL_C, border=B_BOX)

    set_col_widths(ws_dcf, {1: 48, 2: 16, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 16})

    # =========================================================================
    # TAB 9: COMPARABLE COMPANIES (8 External Peers Converted to EUR + DIM.PA & SATG.DE Benchmarks)
    # =========================================================================
    add_banner(
        ws_comp, 13,
        "SARTORIUS AG (SATG.DE) — GLOBAL BIOPROCESSING & LIFE SCIENCE TOOLS COMPARABLE COMPANIES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | EUR Millions (FX: EUR/USD 1.0890, CHF/EUR 1.0898) | As of 2026-11-27 | Excludes WAT (BD Merger) & BIO (37.9% SRT Holder)"
    )
    add_section(ws_comp, 4, 13, "1. PEER OPERATING BENCHMARKS & TRADING VALUATION MULTIPLES (LTM — EUR MILLIONS)")
    comp_hdrs = [
        "Company", "Ticker", "Market Cap (€M)", "Enterprise Value (€M)",
        "LTM Revenue (€M)", "YoY Rev Growth", "Gross Margin", "LTM EBITDA (€M)",
        "EBITDA Margin", "EV / Revenue", "EV / EBITDA", "Forward P/E", "5Y Beta"
    ]
    for idx, h in enumerate(comp_hdrs, 1):
        set_cell(ws_comp, 5, idx, h, font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

    peers = peers_data["peers"]
    for idx, p in enumerate(peers):
        r = 6 + idx
        c_src = f"Source: Yahoo Finance (yfinance) snapshot Nov 27/30, 2026; converted from {p['orig_ccy']} to EUR."
        set_cell(ws_comp, r, 1, p["name"], font=F_LABEL_B, align=AL_L, border=B_DATA)
        set_cell(ws_comp, r, 2, p["ticker"], font=F_LABEL, align=AL_C, border=B_DATA)
        set_cell(ws_comp, r, 3, p["mcap_eur_m"], fmt=NUM_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=c_src)
        set_cell(ws_comp, r, 4, p["ev_eur_m"], fmt=NUM_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=c_src)
        set_cell(ws_comp, r, 5, p["rev_ltm_eur_m"], fmt=NUM_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=c_src)
        set_cell(ws_comp, r, 6, p["rev_growth_yoy"], fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_comp, r, 7, p["gross_margin"], fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_comp, r, 8, p["ebitda_ltm_eur_m"], fmt=NUM_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment=c_src)
        set_cell(ws_comp, r, 9, f"=IF(E{r}<=0,\"NM\",H{r}/E{r})", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
        set_cell(ws_comp, r, 10, f"=IF(E{r}<=0,\"NM\",D{r}/E{r})", fmt=NUM_MULT, font=F_FORM, border=B_DATA)
        set_cell(ws_comp, r, 11, f"=IF(H{r}<=0,\"NM\",D{r}/H{r})", fmt=NUM_MULT, font=F_FORM, border=B_DATA)
        set_cell(ws_comp, r, 12, p["forward_pe"], fmt=NUM_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
        set_cell(ws_comp, r, 13, p["beta"], fmt="0.00", font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    # Blank row 14; Statistics rows 15-19 (Max, 75th, Median, 25th, Min)
    stats = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE_3"),
        (17, "Median (Peer Benchmark)", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE_1"),
        (19, "Minimum", "MIN"),
    ]
    for r_s, lbl_s, fn in stats:
        is_med = (fn == "MEDIAN")
        fl = TOTAL_FILL if is_med else INPUT_FILL
        fnt = F_FORM_B if is_med else F_FORM
        set_cell(ws_comp, r_s, 1, lbl_s, font=F_LABEL_B if is_med else F_LABEL, fill=fl, align=AL_L, border=B_SUB if is_med else B_DATA)
        set_cell(ws_comp, r_s, 2, "", fill=fl, border=B_SUB if is_med else B_DATA)
        for col in [3, 4, 5, 8]:
            set_cell(ws_comp, r_s, col, "—", font=F_LABEL_I, fill=fl, align=AL_C, border=B_SUB if is_med else B_DATA)
        for col, fmt in [(6, NUM_PCT), (7, NUM_PCT), (9, NUM_PCT), (10, NUM_MULT), (11, NUM_MULT), (12, NUM_MULT), (13, "0.00")]:
            cl = get_column_letter(col)
            if fn == "QUARTILE_3":
                f_str = f"=QUARTILE({cl}6:{cl}13,3)"
            elif fn == "QUARTILE_1":
                f_str = f"=QUARTILE({cl}6:{cl}13,1)"
            else:
                f_str = f"={fn}({cl}6:{cl}13)"
            set_cell(ws_comp, r_s, col, f_str, fmt=fmt, font=fnt, fill=fl, border=B_SUB if is_med else B_DATA)

    # Section 2: Sartorius Group & Subsidiary DIM.PA Positioning (Rows 21-25)
    add_section(ws_comp, 21, 13, "2. SARTORIUS AG & SUBSIDIARY SARTORIUS STEDIM BIOTECH (DIM.PA) BENCHMARKING")
    # Row 22: Sartorius AG (Dual-Class Economic EV / FY26E Underlying EBITDA)
    set_cell(ws_comp, 22, 1, "Sartorius AG (Dual-Class Econ. Basis, FY26E)", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_comp, 22, 2, "SATG.DE", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_C, border=B_SUB)
    set_cell(ws_comp, 22, 3, "=DCF!C15", fmt=NUM_INT, font=F_LINK_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 4, "=DCF!C23", fmt=NUM_INT, font=F_LINK_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 5, "='Income Statement'!G6", fmt=NUM_INT, font=F_LINK_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 6, "='Revenue Model'!G11", fmt=NUM_PCT, font=F_LINK, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 7, "='Income Statement'!G9", fmt=NUM_PCT, font=F_LINK, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 8, "='Income Statement'!G38", fmt=NUM_INT, font=F_LINK_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 9, "=H22/E22", fmt=NUM_PCT, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 10, "=D22/E22", fmt=NUM_MULT, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 11, "=D22/H22", fmt=NUM_MULT, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 12, "=DCF!C8/'Income Statement'!G42", fmt=NUM_MULT, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_comp, 22, 13, "=WACC!C7", fmt="0.00", font=F_LINK, fill=SUBHDR_FILL, border=B_SUB)

    # Row 23: Sartorius Stedim Biotech (DIM.PA) — 71.5% Owned Listed Subsidiary
    set_cell(ws_comp, 23, 1, "Sartorius Stedim Biotech (71.5% Sub, LTM)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_comp, 23, 2, "DIM.PA", font=F_LABEL, align=AL_C, border=B_DATA)
    set_cell(ws_comp, 23, 3, f"={mkt['dim_pa_shares_out_m']:.6f}*DCF!C10", fmt=NUM_INT, font=F_FORM, border=B_DATA)
    set_cell(ws_comp, 23, 4, "=C23+2138.3+12.4", fmt=NUM_INT, font=F_FORM, border=B_DATA)
    set_cell(ws_comp, 23, 5, 3061.0, fmt=NUM_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="SSB LTM Q3 2026 Revenue (€2,967M FY25 - €2,195M 9M25 + €2,289M 9M26).")
    set_cell(ws_comp, 23, 6, 0.065, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_comp, 23, 7, 0.446, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_comp, 23, 8, 947.0, fmt=NUM_INT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA, comment="SSB LTM Q3 2026 Underlying EBITDA (€914M FY25 - €683M 9M25 + €716M 9M26).")
    set_cell(ws_comp, 23, 9, "=H23/E23", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_comp, 23, 10, "=D23/E23", fmt=NUM_MULT, font=F_FORM, border=B_DATA)
    set_cell(ws_comp, 23, 11, "=D23/H23", fmt=NUM_MULT, font=F_FORM, border=B_DATA)
    set_cell(ws_comp, 23, 12, 36.8, fmt=NUM_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_comp, 23, 13, 1.18, fmt="0.00", font=F_INPUT, fill=INPUT_FILL, border=B_DATA)

    # Section 3: Implied Comps Valuation of Sartorius AG (Rows 26-34)
    add_section(ws_comp, 26, 13, "3. IMPLIED TRADING COMPS VALUATION FOR SARTORIUS AG (APPLIED TO FY2027E UNDERLYING EBITDA)")
    set_cell(ws_comp, 27, 1, "Applied Multiple Basis", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    set_cell(ws_comp, 27, 3, "Applied Mult", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_comp, 27, 4, "FY27E Ul. EBITDA", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_comp, 27, 5, "Implied EV (€M)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_comp, 27, 6, "Less Net Debt & MV-NCI", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_comp, 27, 7, "Implied Equity (€M)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_comp, 27, 8, "Implied Share Price", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

    comp_cases = [
        (28, "Low (25th Percentile / Leverage Discount)", 18.0),
        (29, "Base Target Multiple (~9% Disc. to 23.0x LTM Peer Median)", 21.0),
        (30, "High (75th Percentile / Bioprocessing Premium)", 24.5),
    ]
    for r_c, lbl_c, mult_v in comp_cases:
        is_b = (r_c == 29)
        fl = TOTAL_FILL if is_b else None
        set_cell(ws_comp, r_c, 1, lbl_c, font=F_LABEL_B if is_b else F_LABEL, fill=fl, align=AL_L, border=B_SUB if is_b else B_DATA)
        set_cell(ws_comp, r_c, 3, mult_v, fmt=NUM_MULT, font=F_INPUT_B if is_b else F_INPUT, fill=INPUT_FILL, border=B_SUB if is_b else B_DATA,
                 comment="[ASSUMPTION] Forward FY27E EV/Underlying EBITDA multiple anchored to 23.0x peer LTM median less ~2.0x discount for Sartorius 3.3x leverage.")
        set_cell(ws_comp, r_c, 4, "='Income Statement'!H38", fmt=NUM_EUR, font=F_LINK, fill=fl, border=B_SUB if is_b else B_DATA)
        set_cell(ws_comp, r_c, 5, f"=C{r_c}*D{r_c}", fmt=NUM_EUR, font=F_FORM_B if is_b else F_FORM, fill=fl, border=B_SUB if is_b else B_DATA)
        set_cell(ws_comp, r_c, 6, "=-DCF!$C$16-DCF!$C$18+DCF!$C$19+DCF!$C$20", fmt=NUM_EUR, font=F_LINK, fill=fl, border=B_SUB if is_b else B_DATA)
        set_cell(ws_comp, r_c, 7, f"=E{r_c}+F{r_c}", fmt=NUM_EUR, font=F_FORM_B if is_b else F_FORM, fill=fl, border=B_SUB if is_b else B_DATA)
        set_cell(ws_comp, r_c, 8, f"=G{r_c}/DCF!$C$13", fmt=NUM_PX, font=F_FORM_B if is_b else F_FORM, fill=fl, border=B_SUB if is_b else B_DATA)

    set_col_widths(ws_comp, {1: 42, 2: 10, 3: 15, 4: 17, 5: 15, 6: 16, 7: 14, 8: 15, 9: 14, 10: 13, 11: 13, 12: 12, 13: 10})

    # =========================================================================
    # TAB 1: VALUATION SUMMARY (Headline Rating, SOTP HoldCo NAV, Dual-Class Spread, Blended Target, Football Field)
    # =========================================================================
    add_banner(
        ws_val, 8,
        "SARTORIUS AG (SATG.DE | XETRA: SRT.DE / SRT3.DE) — INITIATING COVERAGE VALUATION SUMMARY",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Analyst: [ANALYST NAME — REVIEW REQUIRED]"
    )

    # Block 1: Executive Headline Summary (Rows 4-14)
    add_section(ws_val, 4, 8, "1. HEADLINE RECOMMENDATION & MARKET SNAPSHOT (ANCHORED ON XETRA: SRT.DE / SATG.DE)")
    set_cell(ws_val, 5, 1, "Headline Metric", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    set_cell(ws_val, 5, 3, "Value", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 5, 5, "Dual-Class & Structural Context", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)

    set_cell(ws_val, 6, 1, "Recommendation / Rating", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_val, 6, 3, '=IF(C10>=0.15,"BUY",IF(C10<=-0.10,"SELL","HOLD"))', font=F_FORM_B, fill=TOTAL_FILL, align=AL_C, border=B_SUB)
    set_cell(ws_val, 6, 5, "Standardized Scale: BUY >= +15%, HOLD -10% to +15%, SELL <= -10%", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_val, 7, 1, "Current Share Price — SRT.DE Ordinary (SATG.DE)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_val, 7, 3, "=DCF!C8", fmt=NUM_PX, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 7, 5, "XETRA Official Close Nov 27, 2026 (SRT3.DE Preference: €288.00)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 8, 1, "12-Month Target Price — Raw Blended (€)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 8, 3, "=SUMPRODUCT(C21:C24,D21:D24)", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 8, 5, "Weighted blend: 40% DCF Exit + 10% DCF PGR + 25% Comps + 25% SOTP", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 9, 1, "12-Month Target Price — Rounded Headline (€)", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_TOT)
    set_cell(ws_val, 9, 3, "=MROUND(C8,1)", fmt=NUM_PX, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 9, 5, "Headline target on SRT.DE (implies -23.6% vs SRT3.DE €288.00)", font=F_LABEL_I, align=AL_L, border=B_TOT)

    set_cell(ws_val, 10, 1, "Implied 12-Month Price Return vs SRT.DE (%)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_val, 10, 3, "=C9/C7-1", fmt=NUM_PCT, font=F_FORM_B, border=B_DATA)
    set_cell(ws_val, 10, 5, "Plus ~0.3% FY26E dividend yield (€0.73/sh Ord)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 11, 1, "SRT.DE-Implied Market Cap / Combined Economic MCap (€M)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 11, 3, "=DCF!C14", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 11, 4, "=DCF!C15", fmt=NUM_EUR, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 11, 5, "Col C: SRT.DE-basis €15,573.4M | Col D: Dual-Class Economic €17,749.6M", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 12, 1, "SRT.DE-Implied EV / Combined Consolidated EV (€M)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 12, 3, "=DCF!C22", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 12, 4, "=DCF!C23", fmt=NUM_EUR, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 12, 5, "Col C: €25,401.5M | Col D: True Dual-Class EV €27,577.7M (MV-NCI)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 13, 1, "EUR/USD FX Rate / Valuation As-Of Date", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 13, 3, mkt["eur_usd_fx"], fmt="0.0000", font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_val, 13, 4, "2026-11-27", font=F_INPUT, fill=INPUT_FILL, align=AL_C, border=B_DATA)
    set_cell(ws_val, 13, 5, "ADR Ratio = 1.0 (Local XETRA EUR listing)", font=F_LABEL_I, align=AL_L, border=B_DATA)
    set_cell(ws_val, 14, 3, 1.0, fmt="0.0", font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_val, 14, 1, "Share / ADR Conversion Ratio", font=F_LABEL_I, align=AL_L, border=B_DATA)

    # Block 2: HoldCo Sum-of-the-Parts (SOTP) Valuation (Rows 27-36 — placed below weighted table, referenced cleanly!)
    # Let's place Block 2 = Weighted Valuation Reconciliation (Rows 19-25) and Block 3 = SOTP HoldCo NAV (Rows 27-37)!
    add_section(ws_val, 19, 8, "2. MULTI-METHOD VALUATION RECONCILIATION & WEIGHTED 12-MONTH PRICE TARGET")
    hdr_v2 = ["Methodology", "", "Implied Value (€)", "Weight", "Weighted (€)", "Implied Return", "Football Low (€)", "Football High (€)"]
    for ci, h in enumerate(hdr_v2, 1):
        set_cell(ws_val, 20, ci, h, font=F_HDR, fill=SUBHDR_FILL, align=AL_C if ci > 1 else AL_L, border=B_HDR)

    # Row 21: DCF — Exit Multiple (40%)
    set_cell(ws_val, 21, 1, "DCF — Exit Multiple (20.0x FY30E Stat. EBITDA, WACC 7.96%)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_val, 21, 3, "=DCF!C60", fmt=NUM_PX, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 21, 4, 0.40, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="[ASSUMPTION] 40% weight: primary intrinsic method for long-duration bioprocessing compounder.")
    set_cell(ws_val, 21, 5, "=C21*D21", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 21, 6, "=C21/$C$7-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 21, 7, "=DCF!C73", fmt=NUM_PX, font=F_LINK, border=B_DATA)  # High WACC, Low Mult
    set_cell(ws_val, 21, 8, "=DCF!G69", fmt=NUM_PX, font=F_LINK, border=B_DATA)  # Low WACC, High Mult

    # Row 22: DCF — Perpetuity Growth (10%)
    set_cell(ws_val, 22, 1, "DCF — Perpetuity Growth (g = 3.00%, WACC 7.96%, Cash Floor)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 22, 3, "=DCF!D60", fmt=NUM_PX, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 22, 4, 0.10, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="[ASSUMPTION] 10% weight: cash-yield valuation discipline check (5Y horizon truncates biologics runway).")
    set_cell(ws_val, 22, 5, "=C22*D22", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 22, 6, "=C22/$C$7-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 22, 7, "=DCF!C81", fmt=NUM_PX, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 22, 8, "=DCF!G77", fmt=NUM_PX, font=F_LINK, border=B_DATA)

    # Row 23: Comparable Companies (25%)
    set_cell(ws_val, 23, 1, "Comparable Companies (21.0x FY27E Ul. EBITDA vs 23.0x Peers)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 23, 3, "='Comparable Companies'!H29", fmt=NUM_PX, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 23, 4, 0.25, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="[ASSUMPTION] 25% weight: relative public market pricing against 8 global life science tools peers.")
    set_cell(ws_val, 23, 5, "=C23*D23", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 23, 6, "=C23/$C$7-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 23, 7, "='Comparable Companies'!H28", fmt=NUM_PX, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 23, 8, "='Comparable Companies'!H30", fmt=NUM_PX, font=F_LINK, border=B_DATA)

    # Row 24: HoldCo SOTP NAV (25%)
    set_cell(ws_val, 24, 1, "HoldCo SOTP NAV (71.5% DIM.PA MTM + LPS 16.5x − Parent ND)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 24, 3, "=C36", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 24, 4, 0.25, fmt=NUM_PCT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA,
             comment="[ASSUMPTION] 25% weight: market look-through value of 71.5% listed DIM.PA stake plus standalone LPS.")
    set_cell(ws_val, 24, 5, "=C24*D24", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 24, 6, "=C24/$C$7-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 24, 7, "=E36", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 24, 8, "=F36", fmt=NUM_PX, font=F_FORM, border=B_DATA)

    # Row 25: Blended Total
    set_cell(ws_val, 25, 1, "Blended 12-Month Target Price (Raw / Rounded Headline €220.00)", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_TOT)
    set_cell(ws_val, 25, 3, "=SUM(E21:E24)", fmt=NUM_PX, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 25, 4, "=SUM(D21:D24)", fmt=NUM_PCT, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 25, 5, "=C9", fmt=NUM_PX, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 25, 6, "=C10", fmt=NUM_PCT, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 25, 7, "=MIN(G21,G23,G24)", fmt=NUM_PX, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 25, 8, "=MAX(H21,H23,H24)", fmt=NUM_PX, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)

    # Block 3: HoldCo SOTP / Look-Through Valuation (Rows 27-37)
    add_section(ws_val, 27, 8, "3. HOLDCO SUM-OF-THE-PARTS (SOTP) / LOOK-THROUGH NAV CROSS-CHECK")
    set_cell(ws_val, 28, 1, "SOTP Component", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    set_cell(ws_val, 28, 3, "Base (€M / €)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 28, 4, "Per Share (€)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 28, 5, "Low (14.0x LPS)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 28, 6, "High (19.0x LPS)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 28, 7, "Notes", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)

    set_cell(ws_val, 29, 1, "71.5% Stake in Listed Sartorius Stedim Biotech (DIM.PA)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_val, 29, 3, f"={mkt['ssb_ownership_pct']}*'Comparable Companies'!C23", fmt=NUM_EUR, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 29, 4, "=C29/DCF!$C$13", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 29, 5, "=C29", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 29, 6, "=C29", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 29, 7, "71.5% × €21,641.7M MCap = €224.06/sh alone!", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 30, 1, "Standalone LPS / Research Solutions FY26E Ul. EBITDA", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 30, 3, "='Revenue Model'!G18", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 30, 4, "", border=B_DATA)
    set_cell(ws_val, 30, 5, 14.0, fmt=NUM_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_val, 30, 6, 19.0, fmt=NUM_MULT, font=F_INPUT, fill=INPUT_FILL, border=B_DATA)
    set_cell(ws_val, 30, 7, "Base multiple = 16.5x (discount to MTD/A/WAT 26-28x)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 31, 1, "(+) Standalone LPS Division Implied EV (16.5x Base)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_val, 31, 3, "=C30*16.5", fmt=NUM_EUR, font=F_FORM_B, border=B_DATA)
    set_cell(ws_val, 31, 4, "=C31/DCF!$C$13", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 31, 5, "=C30*E30", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 31, 6, "=C30*F30", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 31, 7, "Lab balances, pipettes, bioanalytics & MatTek", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 32, 1, "(-) Parent + LPS Standalone Net Debt (Group ND − SSB ND)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 32, 3, "=-('Balance Sheet'!F50-2138.3)", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 32, 4, "=C32/DCF!$C$13", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 32, 5, "=C32", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 32, 6, "=C32", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 32, 7, "€3,679.9M Group ND − €2,138.3M SSB ND = €1,541.6M", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 33, 1, "(+) Non-Operating Equity Investments", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 33, 3, "=DCF!C20", fmt=NUM_EUR, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 33, 4, "=C33/DCF!$C$13", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 33, 5, "=C33", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 33, 6, "=C33", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 33, 7, "AR 2025 Note 36 (€32.1M)", font=F_LABEL_I, align=AL_L, border=B_DATA)

    set_cell(ws_val, 34, 1, "SOTP Implied Equity Value Attributable to Sartorius AG (€M)", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_SUB)
    set_cell(ws_val, 34, 3, "=C29+C31+C32+C33", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_val, 34, 4, "", fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_val, 34, 5, "=E29+E31+E32+E33", fmt=NUM_EUR, font=F_FORM, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_val, 34, 6, "=F29+F31+F32+F33", fmt=NUM_EUR, font=F_FORM, fill=SUBHDR_FILL, border=B_SUB)
    set_cell(ws_val, 34, 7, "0% holdco discount applied (2028 trust dissolution catalyst)", font=F_LABEL_I, align=AL_L, border=B_SUB)

    set_cell(ws_val, 36, 1, "SOTP Implied NAV per Sartorius AG Share (€)", font=F_LABEL_B, fill=TOTAL_FILL, align=AL_L, border=B_TOT)
    set_cell(ws_val, 36, 3, "=C34/DCF!$C$13", fmt=NUM_PX, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 36, 4, "=C36/C7-1", fmt=NUM_PCT, font=F_FORM_B, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 36, 5, "=E34/DCF!$C$13", fmt=NUM_PX, font=F_FORM, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 36, 6, "=F34/DCF!$C$13", fmt=NUM_PX, font=F_FORM, fill=TOTAL_FILL, border=B_TOT)
    set_cell(ws_val, 36, 7, "SRT.DE trades at -5.8% disc to SOTP; SRT3.DE at +20.2% prem!", font=F_LABEL_I, align=AL_L, border=B_TOT)

    # Block 4: Dual-Class Equity Spread & Arbitrage Summary (Rows 39-44)
    add_section(ws_val, 39, 8, "4. DUAL-CLASS SHARE PARITY & RELATIVE VALUE (SRT.DE ORDINARY vs. SRT3.DE PREFERENCE)")
    set_cell(ws_val, 40, 1, "Share Class", font=F_HDR, fill=SUBHDR_FILL, align=AL_L, border=B_HDR)
    set_cell(ws_val, 40, 2, "Ticker", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 40, 3, "Shares (M)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 40, 4, "Price (€)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 40, 5, "Class MCap (€M)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 40, 6, "Target (€)", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 40, 7, "Implied Return", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)
    set_cell(ws_val, 40, 8, "Implied Stance", font=F_HDR, fill=SUBHDR_FILL, align=AL_C, border=B_HDR)

    set_cell(ws_val, 41, 1, "Ordinary Shares (Voting, ~7.3% Free Float)", font=F_LABEL_B, align=AL_L, border=B_DATA)
    set_cell(ws_val, 41, 2, "SRT.DE", font=F_LABEL_B, align=AL_C, border=B_DATA)
    set_cell(ws_val, 41, 3, "=DCF!C11", fmt=NUM_SH, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 41, 4, "=DCF!C8", fmt=NUM_PX, font=F_LINK_B, border=B_DATA)
    set_cell(ws_val, 41, 5, "=C41*D41", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 41, 6, "=C9", fmt=NUM_PX, font=F_FORM_B, border=B_DATA)
    set_cell(ws_val, 41, 7, "=F41/D41-1", fmt=NUM_PCT, font=F_FORM_B, border=B_DATA)
    set_cell(ws_val, 41, 8, "=C6", font=F_FORM_B, align=AL_C, border=B_DATA)

    set_cell(ws_val, 42, 1, "Preference Shares (Non-Voting, DAX, +€0.01 Div)", font=F_LABEL, align=AL_L, border=B_DATA)
    set_cell(ws_val, 42, 2, "SRT3.DE", font=F_LABEL, align=AL_C, border=B_DATA)
    set_cell(ws_val, 42, 3, "=DCF!C12", fmt=NUM_SH, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 42, 4, "=DCF!C9", fmt=NUM_PX, font=F_LINK, border=B_DATA)
    set_cell(ws_val, 42, 5, "=C42*D42", fmt=NUM_EUR, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 42, 6, "=C9", fmt=NUM_PX, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 42, 7, "=F42/D42-1", fmt=NUM_PCT, font=F_FORM, border=B_DATA)
    set_cell(ws_val, 42, 8, '=IF(G42>=0.15,"BUY",IF(G42<=-0.10,"SELL","HOLD"))', font=F_FORM, align=AL_C, border=B_DATA)

    set_cell(ws_val, 43, 1, "Combined Economic Equity / Ordinary Discount to Pref", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_TOT)
    set_cell(ws_val, 43, 2, "BLENDED", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_C, border=B_TOT)
    set_cell(ws_val, 43, 3, "=C41+C42", fmt=NUM_SH, font=F_FORM_B, fill=SUBHDR_FILL, border=B_TOT)
    set_cell(ws_val, 43, 4, "=E43/C43", fmt=NUM_PX, font=F_FORM_B, fill=SUBHDR_FILL, border=B_TOT)
    set_cell(ws_val, 43, 5, "=E41+E42", fmt=NUM_EUR, font=F_FORM_B, fill=SUBHDR_FILL, border=B_TOT)
    set_cell(ws_val, 43, 6, "=D41/D42-1", fmt=NUM_PCT, font=F_FORM_B, fill=SUBHDR_FILL, border=B_TOT)
    set_cell(ws_val, 43, 7, "=C9/D43-1", fmt=NUM_PCT, font=F_FORM_B, fill=SUBHDR_FILL, border=B_TOT)
    set_cell(ws_val, 43, 8, "Ord -21.7% vs Pref", font=F_LABEL_I, fill=SUBHDR_FILL, align=AL_C, border=B_TOT)

    set_col_widths(ws_val, {1: 48, 2: 11, 3: 16, 4: 15, 5: 16, 6: 16, 7: 16, 8: 18})

    # =========================================================================
    # TAB 10: SOURCES & NOTES
    # =========================================================================
    add_banner(
        ws_src, 4,
        "SARTORIUS AG (SATG.DE) — DATA SOURCES, ACCOUNTING & METHODOLOGY NOTES",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Primary IFRS Disclosures & Valuation Conventions"
    )
    notes_rows = [
        ("Issuer & Tickers", "Sartorius Aktiengesellschaft (Göttingen, Germany). Canonical ticker: SATG.DE (Ordinary shares XETRA: SRT.DE, ISIN DE0007165607; Preference shares XETRA: SRT3.DE, ISIN DE0007165631). Listed 71.5%-owned subsidiary: Sartorius Stedim Biotech S.A. (Euronext Paris: DIM.PA)."),
        ("Primary Filings", "Sartorius AG Annual Reports FY2023 (Feb 16, 2024), FY2024 (Feb 17, 2025), FY2025 (Feb 16, 2026); H1 2026 First-Half Financial Report (Jul 22, 2026); 9M 2026 Earnings Release, Financial Data XLSX & Conference Call Presentation (Oct 22, 2026); Capital Markets Day 2026 Presentation (Mar 17, 2026); S&P Global RatingsDirect (Apr 30, 2026)."),
        ("Market Data Date", "Official XETRA / Euronext Paris closing prices as of November 27, 2026: SRT.DE €225.50, SRT3.DE €288.00, DIM.PA €222.40 (matching Sartorius IR Shares page 11/27/2026 17:35 CET). Intraday Nov 30, 2026 quotes: SRT.DE €224.50, SRT3.DE €288.80, DIM.PA €222.80. German 10Y Bund yield: 3.27% (Nov 27, 2026). FX: EUR/USD 1.0890, CHF/EUR 1.0898."),
        ("Dual Share Class & EV Rigor", "Ordinary (34.243M) and Preference (34.819M) shares carry 1:1 equal economic claims (+€0.01/sh preference dividend). Combined Economic Market Cap = €17,749.6M (blended €257.01/sh) is used in WACC gross-debt weights (E/(E+D)). SRT.DE-implied Market Cap (€15,573.4M = 69.062M × €225.50) and corresponding EV (€25,401.5M) are anchored alongside Combined Dual-Class EV (€27,577.7M) for deterministic single-ticker reconciliation."),
        ("Market-Value NCI vs Book NCI", "Sartorius AG consolidates 100% of DIM.PA while owning 71.5% of share capital (~83% voting rights). Market-Value NCI = 28.5% × €21,641.7M DIM.PA MCap + €12.4M SSB-level minor NCI = €6,180.3M (vs IFRS Book NCI €1,211.3M as of Sept 30, 2026 — a €4.97B mark-to-market gap). DCF also discloses a Proportionate Intrinsic NCI bridge cross-check."),
        ("SBC & Non-IFRS Treatment", "Share-Based Compensation (€2.8M FY25A Executive Board IFRS expense) is strictly expensed inside Statutory IFRS G&A, EBIT, and DCF UFCF (never added back). Management's Non-IFRS 'Underlying EBITDA' excludes extraordinary items (€88.9M FY25A; €27.2M 9M26A) and is reconciled explicitly from Statutory IFRS EBIT."),
        ("IFRS 18 & 2027 Realignment", "Starting Jan 1, 2027, Sartorius adopts IFRS 18 (Underlying EBITDA reconciled from Operating Profit) and reorganizes segments under 'One Sartorius' into Bioprocessing Solutions (1:1 aligned with listed DIM.PA ~€2,967M FY25) and Research Solutions (ex-SSB ~€690M FY25) plus intercompany eliminations (~-€119M). Executive Board roles realign to CEO Michael Grosse, CFO Florian Funck, CPO René Fáber, and CCO Alexandra Gatzemeyer."),
        ("2028 Governance Catalyst", "The Horst Sartorius Community of Heirs (54.8% of outstanding voting ordinary shares, administered by executor Dr. Lothar Kappich) dissolves in July 2028. Bio-Rad Laboratories holds 37.9% of outstanding ordinaries (27.5% of preferences) and could rise to ~40.2% via settlement of a 2021 heir loan — creating a major 2028 liquidity/governance catalyst for SRT.DE's -21.7% discount to SRT3.DE."),
    ]
    for idx, (k, v) in enumerate(notes_rows, 4):
        set_cell(ws_src, idx, 1, k, font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_L, border=B_BOX)
        ws_src.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
        set_cell(ws_src, idx, 2, v, font=F_LABEL, align=AL_LW, border=B_BOX)
        ws_src.row_dimensions[idx].height = 42
    set_col_widths(ws_src, {1: 28, 2: 40, 3: 40, 4: 40})

    # =========================================================================
    # SCHEMA-LOCKED DEFINED NAMES (For validate_dcf.py & verify_coverage.py)
    # =========================================================================
    add_defined_name(wb, "Case", "Scenarios", "$C$4")
    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$D$46")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$51")
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$50")

    add_defined_name(wb, "Val_CurrentPrice", "Valuation Summary", "$C$7")
    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$C$8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$C$9")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$C$10")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$13")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$14")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$22")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$16")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$17")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$18")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$19")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")
    add_defined_name(wb, "Val_FXRate", "Valuation Summary", "$C$13")
    add_defined_name(wb, "Val_ADR_Ratio", "Valuation Summary", "$C$14")
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$D$13")

    # Page setup for clean PDF/print output
    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"Saved model (Case={case_value}) -> {out_path}")


if __name__ == "__main__":
    import sys
    cv = int(sys.argv[1]) if len(sys.argv) > 1 else 2
    op = Path(sys.argv[2]) if len(sys.argv) > 2 else OUT_XLSX
    build_workbook(case_value=cv, out_path=op)

#!/usr/bin/env python3
"""
Novo Nordisk A/S (NYSE: NVO 1:1 USD ADR / CPH: NOVO-B.CO, SEC CIK 0000353278)
Institutional 9-Tab Integrated Financial & Valuation Model Generator (IFRS, DKK Millions)

Report Date: 2026-11-30 | Market Close: 2026-11-27
Primary Sources:
  - FY2025 Form 20-F & Annual Report (filed 2026-02-04, SEC EDGAR CIK 0000353278)
  - Q3 / 9M 2026 Form 6-K Interim Financial Report (filed 2026-11-04)
  - Q2 / H1 2026 Form 6-K (filed 2026-08-04) & AGM Form 6-K (filed 2026-03-26)
  - Market Close Data (2026-11-27): Yahoo Finance (NVO $41.07, NOVO-B.CO DKK 280.60, DKK=X 6.8126)
  - Danish 10Y Government Bond Yield (3.07% as of Nov 27/30, 2026, Danmarks Nationalbank / TradingEconomics)

Tabs (9 canonical tabs):
  1. Revenue Model
  2. Income Statement
  3. Cash Flow Statement
  4. Balance Sheet
  5. Scenarios (Single workbook Case selector 1=Bear, 2=Base, 3=Bull)
  6. WACC (DKK Nominal Gross-Capitalization WACC)
  7. DCF (Live cross-sheet 5Y FY2027E-FY2031E UFCF + Perp TV + Exit TV + two 5x5 live sensitivities)
  8. Comparable Companies (10 Global Biopharma Peers, USD Millions as of 2026-11-27)
  9. Valuation Summary (50% DCF Perp / 25% DCF Exit / 25% Comps -> USD NVO & DKK NOVO-B.CO Target)
"""

from __future__ import annotations

from pathlib import Path
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/NVO/models/NVO_Financial_Model_2026-11-30.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# Institutional Blue/Grey Palette (.agents/rules/financial-modeling.md)
NAVY = "1F4E79"
LIGHT_BLUE = "D9E1F2"
MED_BLUE = "BDD7EE"
LIGHT_GREY = "F2F2F2"
WHITE = "FFFFFF"

FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color=WHITE)
F_SUBTITLE = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color=WHITE)
F_COLHDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_NAME, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="555555")

FILL_NAVY = PatternFill("solid", fgColor=NAVY)
FILL_LBLUE = PatternFill("solid", fgColor=LIGHT_BLUE)
FILL_MBLUE = PatternFill("solid", fgColor=MED_BLUE)
FILL_GREY = PatternFill("solid", fgColor=LIGHT_GREY)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)

THIN = Side(style="thin", color="BFBFBF")
MED_DARK = Side(style="medium", color=NAVY)
DOUBLE = Side(style="double", color="000000")

B_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
B_SUB = Border(top=THIN, bottom=THIN)
B_TOTAL = Border(top=THIN, bottom=DOUBLE)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_HDR = Border(top=MED_DARK, bottom=MED_DARK)

FMT_NUM = "#,##0;(#,##0);\"-\""
FMT_DEC1 = "#,##0.0;(#,##0.0);\"-\""
FMT_DEC2 = "#,##0.00;(#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_USD = "$#,##0.00;($#,##0.00);\"-\""
FMT_DKK = "#,##0.00;(#,##0.00);\"-\""
FMT_USD_M = "$#,##0;($#,##0);\"-\""

AUTHOR = "Equity Research Model"


def cmt(text: str) -> Comment:
    c = Comment(text, AUTHOR)
    c.width = 280
    c.height = 75
    return c


def set_banner(ws, max_col: int, title: str, subtitle: str):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.cell(1, 1, title).font = F_BANNER
    ws.cell(1, 1).fill = FILL_NAVY
    ws.cell(1, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws.cell(2, 1, subtitle).font = F_SUBTITLE
    ws.cell(2, 1).fill = FILL_GREY
    ws.cell(2, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 17


def set_sec(ws, row: int, max_col: int, title: str):
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.fill = FILL_NAVY
        cell.font = F_SEC
    ws.cell(row, 1, title).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def set_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    for i, h in enumerate(headers):
        col = start_col + i
        cell = ws.cell(row, col, h)
        cell.font = F_COLHDR
        cell.fill = FILL_LBLUE
        cell.border = B_HDR
        cell.alignment = Alignment(horizontal="left" if i == 0 else "center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 24


def style_cell(cell, font=F_FORM, fill=None, fmt=None, border=B_DATA, align="right", note=None):
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if fmt is not None:
        cell.number_format = fmt
    if border is not None:
        cell.border = border
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if note:
        cell.comment = cmt(note)


def add_defined_name(wb, name: str, sheet_title: str, cell_ref: str):
    st = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name=name, attr_text=f"{st}!{cell_ref}")
    wb.defined_names.add(dn)


def build_model():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create 9 canonical tabs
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

    # Common column layout for 3-statement tabs:
    # A: Line Item | B: Unit | C: FY2023A | D: FY2024A | E: FY2025A | F: FY2026E | G: FY2027E | H: FY2028E | I: FY2029E | J: FY2030E | K: FY2031E | L: (blank) | M: 9M 2026A / Q3 2026A
    YEARS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Col indices: C=3 (FY23A), D=4 (FY24A), E=5 (FY25A), F=6 (FY26E), G=7 (FY27E), H=8 (FY28E), I=9 (FY29E), J=10 (FY30E), K=11 (FY31E), M=13 (9M26A/Q326A)

    # =========================================================================
    # TAB 5: SCENARIOS (Build driver structure FIRST so exact row coords are locked!)
    # =========================================================================
    set_banner(
        ws_sc, 9,
        "NOVO NORDISK A/S (NYSE: NVO / CPH: NOVO-B.CO) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | All Monetary Figures in DKK Millions | Single Workbook Case Toggle (1=Bear, 2=Base, 3=Bull)"
    )

    # Case selector block (Row 4-6)
    set_sec(ws_sc, 4, 9, "1. ACTIVE SCENARIO CONTROL (SINGLE WORKBOOK-WIDE SELECTOR)")
    ws_sc.cell(5, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)").font = F_FORM_B
    ws_sc.cell(5, 1).alignment = Alignment(horizontal="left", vertical="center")
    c_case = ws_sc.cell(5, 2, 2)
    style_cell(c_case, font=F_INPUT_B, fill=FILL_MBLUE, fmt="0", border=B_BOX, align="center",
               note="[ASSUMPTION] Workbook Case Selector: 1 = Bear Case, 2 = Base Case, 3 = Bull Case. Linked across Revenue Model, IS, CF, BS, and DCF.")
    c_case_lbl = ws_sc.cell(5, 3, '=CHOOSE(INT(B5),"Bear Case","Base Case","Bull Case")')
    style_cell(c_case_lbl, font=F_FORM_B, fill=FILL_MBLUE, border=B_BOX, align="center")
    ws_sc.cell(5, 4, "Toggle B5 between 1, 2, and 3 to dynamically recalculate all statements, FCF, BS checks, and DCF valuation.").font = F_NOTE
    ws_sc.merge_cells("D5:I5")
    ws_sc.row_dimensions[5].height = 22

    dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv_case.error = "Case must be 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv_case)
    dv_case.add(c_case)
    add_defined_name(wb, "Case", "Scenarios", "$B$5")

    # Scenario driver definitions: 18 operating drivers across FY2026E-FY2031E (Cols D:I -> 6 forecast years)
    # Row layout on Scenarios:
    #   Active Case block: Rows 9..26 (18 rows, header at Row 8)
    #   Bear Case block (Case 1): Rows 30..47 (header at Row 29)
    #   Base Case block (Case 2): Rows 51..68 (header at Row 50)
    #   Bull Case block (Case 3): Rows 72..89 (header at Row 71)
    #   Terminal Valuation Parameters: Rows 93..96 (header at Row 92)
    #   Scenario Output Comparison Table: Rows 100..112 (header at Row 99)

    DRIVER_META = [
        # (key, label, unit, fmt, bear_vals, base_vals, bull_vals, comment)
        ("ozempic_g", "Ozempic (Injectable) YoY Growth", "%", FMT_PCT,
         [-0.080, -0.140, -0.070, -0.060, -0.060, -0.140],
         [-0.045, -0.090, -0.025, -0.020, -0.025, -0.085],
         [-0.025, -0.045,  0.015,  0.015,  0.010, -0.045],
         "[ASSUMPTION] Reflects 9M26A -3% CER, 2027 US IRA $274 MFP + $675 WAC reset & China/IO LOE, and 2031 EU/JP semaglutide LOE."),
        ("oral_diab_g", "Ozempic Pill / Rybelsus YoY Growth", "%", FMT_PCT,
         [-0.120, -0.100, -0.040, -0.030, -0.040, -0.100],
         [-0.095, -0.040,  0.030,  0.040,  0.030, -0.050],
         [-0.070,  0.020,  0.090,  0.090,  0.070,  0.000],
         "[ASSUMPTION] Reflects May 2026 US Ozempic pill launch (+100% NBRx vs Rybelsus) offset by 2027 IRA MFP & China erosion."),
        ("victoza_g", "Victoza YoY Growth", "%", FMT_PCT,
         [-0.720, -0.450, -0.400, -0.350, -0.350, -0.350],
         [-0.700, -0.400, -0.350, -0.300, -0.300, -0.300],
         [-0.680, -0.350, -0.300, -0.250, -0.250, -0.250],
         "[ASSUMPTION] Post-LOE liraglutide generic erosion (9M26A -74% CER)."),
        ("wegovy_inj_g", "Wegovy Injectable YoY Growth", "%", FMT_PCT,
         [-0.040, -0.140, -0.060, -0.050, -0.060, -0.150],
         [-0.015, -0.080,  0.000,  0.010,  0.000, -0.080],
         [ 0.015, -0.020,  0.060,  0.060,  0.040, -0.030],
         "[ASSUMPTION] 9M26A +4% CER (US -15%, IO +38%); 2027 reflects US 50% WAC cut to $675 + Bridge volume + Lilly Zepbound competition."),
        ("wegovy_pill_rev", "Wegovy Pill (Oral 25mg) Sales (DKKM)", "DKKM", FMT_NUM,
         [15000, 21000, 26000, 30000, 33000, 34000],
         [16800, 29000, 38500, 46000, 51500, 52500],
         [18500, 36000, 50000, 62000, 70000, 74000],
         "[ASSUMPTION] Launched Jan 2026 (9M26A DKK 10,868M, Q326A DKK 5,394M in 8 markets); rapid global oral GLP-1 uptake vs Lilly orforglipron."),
        ("saxenda_g", "Saxenda YoY Growth", "%", FMT_PCT,
         [-0.580, -0.450, -0.400, -0.350, -0.350, -0.350],
         [-0.550, -0.400, -0.350, -0.300, -0.300, -0.300],
         [-0.520, -0.350, -0.300, -0.250, -0.250, -0.250],
         "[ASSUMPTION] Post-LOE liraglutide obesity runoff (9M26A -55% CER)."),
        ("nextgen_rev", "Next-Gen Obesity & MASH (CagriSema / Zenagamtide / EFX)", "DKKM", FMT_NUM,
         [0,  2000,  6500, 12500, 19500, 27500],
         [0,  4500, 14500, 27500, 42500, 58500],
         [0,  7500, 23000, 44000, 68000, 94000],
         "[ASSUMPTION] CagriSema H1 2027 FDA decision/launch, Efruxifermin MASH (~2028), Zenagamtide sc/oral (~2029-2030) bridging 2031-32 LOE."),
        ("insulin_g", "Total Insulin & Other Diabetes YoY Growth", "%", FMT_PCT,
         [-0.080, -0.050, -0.045, -0.040, -0.040, -0.040],
         [-0.060, -0.030, -0.025, -0.025, -0.025, -0.025],
         [-0.040, -0.015, -0.010, -0.010, -0.010, -0.010],
         "[ASSUMPTION] Mature insulin portfolio (9M26A -4% CER) partially offset by Awiqli once-weekly insulin & Kyinsu roll-out."),
        ("rare_g", "Rare Disease (Blood & Endocrine) YoY Growth", "%", FMT_PCT,
         [ 0.020,  0.030,  0.040,  0.035,  0.030,  0.025],
         [ 0.040,  0.075,  0.085,  0.075,  0.065,  0.055],
         [ 0.060,  0.110,  0.125,  0.110,  0.095,  0.085],
         "[ASSUMPTION] 9M26A +6% CER; driven by Sogroya label expansion, Alhemo, and Frehemgo (denecimig) EU turn-of-year & US H1 2027 launches."),
        ("us_share_adj", "US Operations Share of Underlying Sales", "%", FMT_PCT,
         [0.515, 0.470, 0.460, 0.455, 0.450, 0.440],
         [0.520, 0.490, 0.490, 0.495, 0.500, 0.495],
         [0.525, 0.505, 0.515, 0.525, 0.535, 0.535],
         "[ASSUMPTION] 9M26A US Adj share = 51.9% (down from 56.0% in FY25A); 2027 reflects US IRA/WAC price reset, then CagriSema/oral mix."),
        ("cogs_pct", "Core Cost of Goods Sold (% of Adjusted Sales)", "%", FMT_PCT,
         [0.205, 0.232, 0.230, 0.228, 0.226, 0.235],
         [0.197, 0.220, 0.214, 0.208, 0.205, 0.212],
         [0.194, 0.208, 0.200, 0.195, 0.190, 0.194],
         "[ASSUMPTION] 9M26A Adj COGS = 19.7% (Adj GM 80.3%); FY26E also includes DKK 4,061M Q326 mfg impairment; FY27E reflects US price cut."),
        ("sd_pct", "Sales & Distribution (% of Adjusted Sales)", "%", FMT_PCT,
         [0.192, 0.198, 0.195, 0.192, 0.190, 0.192],
         [0.186, 0.192, 0.188, 0.184, 0.180, 0.180],
         [0.183, 0.186, 0.180, 0.175, 0.170, 0.168],
         "[ASSUMPTION] 9M26A S&D = 18.5% (-12% CER on 2025 transformation savings); moderated slightly for CagriSema/oral launches."),
        ("rd_pct", "Core R&D Expense (% of Adjusted Sales)", "%", FMT_PCT,
         [0.168, 0.175, 0.174, 0.172, 0.170, 0.170],
         [0.165, 0.172, 0.170, 0.168, 0.166, 0.166],
         [0.162, 0.166, 0.163, 0.160, 0.158, 0.158],
         "[ASSUMPTION] 9M26A Adj R&D = 16.2% (excl. DKK 10,976M 9M26 pipeline impairments); funds Phase 3 Zenagamtide, EFX, CagriSema, UBT251."),
        ("admin_pct", "Administrative Costs (% of Adjusted Sales)", "%", FMT_PCT,
         [0.017, 0.018, 0.018, 0.018, 0.018, 0.018],
         [0.016, 0.017, 0.016, 0.016, 0.016, 0.016],
         [0.015, 0.016, 0.015, 0.015, 0.014, 0.014],
         "[ASSUMPTION] 9M26A Admin = 1.6% (-15% CER on headcount restructuring from 77.3k to 69.5k)."),
        ("da_pct", "Recurring D&A Excl. Major Impairments (% of Adj Sales)", "%", FMT_PCT,
         [0.062, 0.072, 0.072, 0.070, 0.068, 0.068],
         [0.060, 0.068, 0.066, 0.064, 0.063, 0.063],
         [0.058, 0.064, 0.061, 0.058, 0.056, 0.055],
         "[ASSUMPTION] Reflects elevated DKK 240.8B PP&E base (Q326A) + Catalent know-how amortization (FY25A D&A = 14,666M = 4.7%)."),
        ("capex_pct", "PP&E CapEx (% of Adjusted Sales)", "%", FMT_PCT,
         [0.162, 0.135, 0.115, 0.100, 0.090, 0.085],
         [0.160, 0.125, 0.105, 0.090, 0.080, 0.075],
         [0.158, 0.115, 0.095, 0.082, 0.072, 0.068],
         "[ASSUMPTION] FY26E ~DKK 50B per Q326 guidance (down from DKK 60.1B FY25A peak), moderating progressively per mgmt outlook."),
        ("tax_rate", "Effective Income Tax Rate", "%", FMT_PCT,
         [0.220, 0.225, 0.225, 0.225, 0.225, 0.225],
         [0.220, 0.220, 0.220, 0.220, 0.220, 0.220],
         [0.218, 0.215, 0.215, 0.215, 0.215, 0.215],
         "[ASSUMPTION] Danish statutory tax rate 22.0% (matches FY26 guidance 21%-23% and 9M26A 21.9%)."),
        ("buyback_dkk", "Annual Share Repurchases (DKKM)", "DKKM", FMT_NUM,
         [13500, 0, 2000, 5000, 8000, 8000],
         [14500, 15000, 22000, 28000, 35000, 38000],
         [15000, 25000, 38000, 48000, 55000, 60000],
         "[ASSUMPTION] FY26E reflects DKK 15B buyback program (DKK 11.6B completed through Nov 2, 2026); pauses in Bear FY27E to protect liquidity."),
    ]

    FC_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Map driver keys to Active Case rows (Rows 9..26)
    ACTIVE_START = 9
    BEAR_START = 30
    BASE_START = 51
    BULL_START = 72
    DRV_ROW = {d[0]: ACTIVE_START + idx for idx, d in enumerate(DRIVER_META)}

    # Section 2: Active Case Drivers (live CHOOSE formulas!)
    set_sec(ws_sc, 7, 9, "2. ACTIVE CASE DRIVERS (LIVE FORMULA CONSOLIDATION VIA CASE SELECTOR)")
    set_col_headers(ws_sc, 8, ["Operating Driver", "Unit", "Active Case"] + FC_YEARS)
    for idx, (key, lbl, unit, fmt, bear_v, base_v, bull_v, note) in enumerate(DRIVER_META):
        r_act = ACTIVE_START + idx
        r_bear = BEAR_START + idx
        r_base = BASE_START + idx
        r_bull = BULL_START + idx
        ws_sc.cell(r_act, 1, lbl).font = F_FORM
        ws_sc.cell(r_act, 2, unit).alignment = Alignment(horizontal="center")
        ws_sc.cell(r_act, 2).font = F_NOTE
        ws_sc.cell(r_act, 3, "=C$5").font = F_FORM_I
        ws_sc.cell(r_act, 3).alignment = Alignment(horizontal="center")
        for j in range(6):
            col = 4 + j
            cl = get_column_letter(col)
            cell = ws_sc.cell(r_act, col, f"=CHOOSE(INT($B$5),{cl}{r_bear},{cl}{r_base},{cl}{r_bull})")
            style_cell(cell, font=F_FORM_B if key in ("wegovy_pill_rev", "nextgen_rev") else F_FORM,
                       fill=FILL_WHITE, fmt=fmt, border=B_DATA)

    # Sections 3, 4, 5: Bear / Base / Bull Input Blocks
    blocks = [
        (28, 29, BEAR_START, "3. BEAR CASE ASSUMPTIONS (CASE 1 — DEEP IRA/LOE EROSION & LILLY SHARE LOSS)", 4),
        (49, 50, BASE_START, "4. BASE CASE ASSUMPTIONS (CASE 2 — 2027 PRICING RESET FOLLOWED BY ORAL & PIPELINE RECOVERY)", 5),
        (70, 71, BULL_START, "5. BULL CASE ASSUMPTIONS (CASE 3 — WEGOVY PILL & NEXT-GEN PIPELINE BREAKOUT)", 6),
    ]
    for sec_r, hdr_r, start_r, title, val_idx in blocks:
        set_sec(ws_sc, sec_r, 9, title)
        set_col_headers(ws_sc, hdr_r, ["Operating Driver", "Unit", "Basis"] + FC_YEARS)
        for idx, meta in enumerate(DRIVER_META):
            key, lbl, unit, fmt = meta[0], meta[1], meta[2], meta[3]
            vals = meta[val_idx]
            note = meta[7]
            r = start_r + idx
            ws_sc.cell(r, 1, lbl).font = F_FORM
            ws_sc.cell(r, 2, unit).font = F_NOTE
            ws_sc.cell(r, 2).alignment = Alignment(horizontal="center")
            ws_sc.cell(r, 3, "[ASSUMPTION]").font = F_NOTE
            ws_sc.cell(r, 3).alignment = Alignment(horizontal="center")
            for j, v in enumerate(vals):
                cell = ws_sc.cell(r, 4 + j, v)
                style_cell(cell, font=F_INPUT, fill=FILL_GREY, fmt=fmt, border=B_DATA, note=note if j == 0 else None)

    # Section 6: Terminal Valuation Parameters (Rows 91-96)
    set_sec(ws_sc, 91, 9, "6. TERMINAL VALUATION PARAMETERS (BEAR / BASE / BULL)")
    set_col_headers(ws_sc, 92, ["Terminal Valuation Parameter", "Unit", "Active Case", "Bear (1)", "Base (2)", "Bull (3)", "Rationale / Source", "", ""])
    ws_sc.merge_cells("G92:I92")

    # Row 93: Perpetuity Terminal Growth Rate (g)
    ws_sc.cell(93, 1, "Perpetuity Terminal Growth Rate (g)").font = F_FORM_B
    ws_sc.cell(93, 2, "%").alignment = Alignment(horizontal="center")
    style_cell(ws_sc.cell(93, 3, "=CHOOSE(INT($B$5),D93,E93,F93)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_PCT2, border=B_BOX)
    style_cell(ws_sc.cell(93, 4, 0.0100), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT2, border=B_BOX, note="[ASSUMPTION] Bear g = 1.00% reflecting sharp 2032 US semaglutide LOE cliff and weaker Zenagamtide/CagriSema uptake.")
    style_cell(ws_sc.cell(93, 5, 0.0175), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT2, border=B_BOX, note="[ASSUMPTION] Base g = 1.75% (below 3.07% Danish 10Y Rf & nominal GDP) explicitly pricing 2032 US semaglutide LOE drag offset by next-gen pipeline.")
    style_cell(ws_sc.cell(93, 6, 0.0225), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT2, border=B_BOX, note="[ASSUMPTION] Bull g = 2.25% reflecting successful Zenagamtide + Efruxifermin + Rare Disease franchise expansion post-2032.")
    ws_sc.merge_cells("G93:I93")
    ws_sc.cell(93, 7, "Strictly < WACC and <= Danish 10Y Rf (3.07%); reflects 2032 US semaglutide LOE drag.").font = F_NOTE

    # Row 94: Exit EV/EBITDA Multiple (FY2031E)
    ws_sc.cell(94, 1, "Terminal Exit EV / EBITDA Multiple (FY2031E)").font = F_FORM_B
    ws_sc.cell(94, 2, "x").alignment = Alignment(horizontal="center")
    style_cell(ws_sc.cell(94, 3, "=CHOOSE(INT($B$5),D94,E94,F94)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_MULT, border=B_BOX)
    style_cell(ws_sc.cell(94, 4, 8.5), font=F_INPUT, fill=FILL_GREY, fmt=FMT_MULT, border=B_BOX, note="[ASSUMPTION] Bear exit multiple 8.5x (at low end of global biopharma peers BMY/PFE ~8.5x-8.6x).")
    style_cell(ws_sc.cell(94, 5, 10.5), font=F_INPUT, fill=FILL_GREY, fmt=FMT_MULT, border=B_BOX, note="[ASSUMPTION] Base exit multiple 10.5x (~25% discount to 14.0x global biopharma median, reflecting mature 2031-32 semaglutide LOE profile).")
    style_cell(ws_sc.cell(94, 6, 12.5), font=F_INPUT, fill=FILL_GREY, fmt=FMT_MULT, border=B_BOX, note="[ASSUMPTION] Bull exit multiple 12.5x (still below 14.0x global biopharma median, reflecting successful pipeline transition).")
    ws_sc.merge_cells("G94:I94")
    ws_sc.cell(94, 7, "Discounted strictly at EOY Year 5 (1+WACC)^5; cross-checked vs 14.0x peer median.").font = F_NOTE

    add_defined_name(wb, "TerminalGrowth", "Scenarios", "$C$93")
    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$D$93")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$E$93")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$F$93")

    # =========================================================================
    # TAB 1: REVENUE MODEL
    # =========================================================================
    set_banner(
        ws_rev, 13,
        "NOVO NORDISK A/S — REVENUE MODEL BY SEGMENT, PRODUCT & GEOGRAPHY (DKK MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2025 Form 20-F Note 2.2 & Q3 2026 Form 6-K App. 5-6 | Forecasts Driven Live by Scenarios!Case"
    )
    set_col_headers(ws_rev, 4, ["Revenue Line Item", "Unit"] + YEARS + ["", "9M 2026A"])
    ws_rev.cell(4, 12).fill = FILL_WHITE
    ws_rev.cell(4, 12).border = Border()

    set_sec(ws_rev, 5, 13, "A. REVENUE BY SEGMENT & PRODUCT (OBESITY & DIABETES CARE + RARE DISEASE)")

    # Helper to write historicals C:E + M and forecast formulas F:K
    # Exact row map on Revenue Model:
    # 6: Ozempic (Injectable)
    # 7: Ozempic Pill / Rybelsus
    # 8: Victoza
    # 9: Subtotal GLP-1 Diabetes
    # 10:   YoY Growth %
    # 11: Wegovy Injectable
    # 12: Wegovy Pill (Oral 25mg)
    # 13: Saxenda
    # 14: Next-Gen Obesity & MASH (CagriSema / Zenagamtide / EFX)
    # 15: Subtotal Obesity Care
    # 16:   YoY Growth %
    # 17: Long-Acting Insulin (Tresiba/Awiqli/Xultophy/Levemir)
    # 18: Premix Insulin (Ryzodeg/NovoMix)
    # 19: Fast-Acting Insulin (NovoRapid/Fiasp)
    # 20: Human Insulin
    # 21: Other Diabetes Care
    # 22: Subtotal Insulin & Other Diabetes
    # 23: Total Obesity & Diabetes Care (Underlying Adjusted)
    # 24:   % of Underlying Sales
    # 25: Rare Blood Disorders (NovoSeven/Alhemo/Frehemgo/Hemophilia)
    # 26: Rare Endocrine Disorders (Norditropin/Sogroya)
    # 27: Other Rare Disease (HRT)
    # 28: Total Rare Disease (Blood & Endocrine Disorders)
    # 29:   % of Underlying Sales
    # 30: Underlying Adjusted Net Sales (Excl. 340B Provision Reversal)
    # 31:   Underlying YoY Growth %
    # 32: One-Time 340B Rebate Provision Reversal (Q1 2026)
    # 33: TOTAL REPORTED IFRS NET SALES
    # 34:   Reported YoY Growth %

    SRC_20F = "Source: FY2025 Form 20-F / Annual Report Note 2.2 (filed 2026-02-04)."
    SRC_Q3 = "Source: Q3 2026 Form 6-K Appendix 5 & 6 (filed 2026-11-04). Adjusted sales exclude Q1 2026 DKK 26,760M 340B reversal."

    rev_hist_rows = [
        # (row, label, [2023, 2024, 2025], 9m26_adj, driver_key, mode)
        (6,  "Ozempic® (Injectable GLP-1 Diabetes)", [95718, 120342, 127089], 88906, "ozempic_g", "growth"),
        (7,  "Ozempic® Pill / Rybelsus® (Oral GLP-1 Diabetes)", [18750, 23301, 22093], 14738, "oral_diab_g", "growth"),
        (8,  "Victoza® (Liraglutide Diabetes)", [8664, 5482, 3020], 620, "victoza_g", "growth"),
        (11, "Wegovy® Injectable (Obesity)", [31343, 58206, 79106], 58126, "wegovy_inj_g", "growth"),
        (12, "Wegovy® Pill (Oral Semaglutide 25mg — Launched Jan 2026)", [0, 0, 0], 10868, "wegovy_pill_rev", "direct"),
        (13, "Saxenda® (Liraglutide Obesity)", [10289, 6940, 3241], 1216, "saxenda_g", "growth"),
        (14, "Next-Gen Obesity & MASH (CagriSema / Zenagamtide / EFX)", [0, 0, 0], 0, "nextgen_rev", "direct"),
        (17, "Long-Acting Insulin (Tresiba® / Awiqli® / Xultophy® / Levemir®)", [14905, 19095, 18755], 13023, "insulin_g", "growth"),
        (18, "Premix Insulin (Ryzodeg® / NovoMix®)", [9574, 10789, 10315], 7604, "insulin_g", "growth"),
        (19, "Fast-Acting Insulin (NovoRapid® / Fiasp®)", [15949, 18522, 18583], 13025, "insulin_g", "growth"),
        (20, "Human Insulin", [7594, 6967, 5484], 3199, "insulin_g", "growth"),
        (21, "Other Diabetes Care", [2312, 2120, 1770], 1795, "insulin_g", "growth"),
        (25, "Rare Blood Disorders (NovoSeven® / Hemophilia / Alhemo® / Frehemgo®)", [11776, 12138, 11955], 8584, "rare_g", "growth"),
        (26, "Rare Endocrine Disorders (Norditropin® / Sogroya®)", [3836, 4993, 5959], 4679, "rare_g", "growth"),
        (27, "Other Rare Disease (HRT — Vagifem® / Activelle®)", [1551, 1508, 1694], 1363, "rare_g", "growth"),
    ]

    for r, lbl, hvals, v9m, dkey, mode in rev_hist_rows:
        ws_rev.cell(r, 1, lbl).font = F_FORM
        ws_rev.cell(r, 2, "DKKM").font = F_NOTE
        ws_rev.cell(r, 2).alignment = Alignment(horizontal="center")
        for idx, hv in enumerate(hvals):
            style_cell(ws_rev.cell(r, 3 + idx, hv), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_20F if idx == 2 else None)
        # Forecast F:K (cols 6..11 -> Scenarios cols D:I = 4..9)
        sc_r = DRV_ROW[dkey]
        for j in range(6):
            col = 6 + j
            sc_col_l = get_column_letter(4 + j)
            prev_col_l = get_column_letter(col - 1)
            if mode == "growth":
                fstr = f"={prev_col_l}{r}*(1+Scenarios!{sc_col_l}{sc_r})"
            else:
                fstr = f"=Scenarios!{sc_col_l}{sc_r}"
            style_cell(ws_rev.cell(r, col, fstr), font=F_LINK, fill=FILL_WHITE, fmt=FMT_NUM)
        # 9M 2026A (Col M = 13)
        style_cell(ws_rev.cell(r, 13, v9m), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_Q3)

    # Subtotals on Revenue Model
    def add_sum_row(ws, r, lbl, formula_tpl, bold=True, fill=FILL_LBLUE, border=B_SUB, fmt=FMT_NUM):
        ws.cell(r, 1, lbl).font = F_FORM_B if bold else F_FORM
        ws.cell(r, 2, "DKKM" if fmt == FMT_NUM else "%").font = F_NOTE
        ws.cell(r, 2).alignment = Alignment(horizontal="center")
        for col in list(range(3, 12)) + [13]:
            cl = get_column_letter(col)
            cell = ws.cell(r, col, formula_tpl.format(c=cl, p=get_column_letter(col - 1)))
            style_cell(cell, font=F_FORM_B if bold else F_FORM_I, fill=fill, fmt=fmt, border=border)

    add_sum_row(ws_rev, 9, "Subtotal: GLP-1 Diabetes", "=SUM({c}6:{c}8)")
    # YoY growth row 10
    ws_rev.cell(10, 1, "  GLP-1 Diabetes YoY Growth %").font = F_FORM_I
    ws_rev.cell(10, 2, "%").font = F_NOTE; ws_rev.cell(10, 2).alignment = Alignment(horizontal="center")
    ws_rev.cell(10, 3, "—").alignment = Alignment(horizontal="center")
    for col in range(4, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        style_cell(ws_rev.cell(10, col, f"=IFERROR({cl}9/{pl}9-1,0)"), font=F_FORM_I, fmt=FMT_PCT)
    ws_rev.cell(10, 13, "—").alignment = Alignment(horizontal="center")

    add_sum_row(ws_rev, 15, "Subtotal: Obesity Care", "=SUM({c}11:{c}14)")
    ws_rev.cell(16, 1, "  Obesity Care YoY Growth %").font = F_FORM_I
    ws_rev.cell(16, 2, "%").font = F_NOTE; ws_rev.cell(16, 2).alignment = Alignment(horizontal="center")
    ws_rev.cell(16, 3, "—").alignment = Alignment(horizontal="center")
    for col in range(4, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        style_cell(ws_rev.cell(16, col, f"=IFERROR({cl}15/{pl}15-1,0)"), font=F_FORM_I, fmt=FMT_PCT)
    ws_rev.cell(16, 13, "—").alignment = Alignment(horizontal="center")

    add_sum_row(ws_rev, 22, "Subtotal: Insulin & Other Diabetes", "=SUM({c}17:{c}21)")
    add_sum_row(ws_rev, 23, "Total Obesity & Diabetes Care (Underlying)", "={c}9+{c}15+{c}22", fill=FILL_MBLUE)
    add_sum_row(ws_rev, 24, "  % of Underlying Net Sales", "=IFERROR({c}23/{c}30,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    add_sum_row(ws_rev, 28, "Total Rare Disease (Blood & Endocrine Disorders)", "=SUM({c}25:{c}27)", fill=FILL_MBLUE)
    add_sum_row(ws_rev, 29, "  % of Underlying Net Sales", "=IFERROR({c}28/{c}30,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    add_sum_row(ws_rev, 30, "Underlying Net Sales (Excl. Q1 2026 340B Reversal)", "={c}23+{c}28", fill=FILL_LBLUE, border=B_SUB)
    ws_rev.cell(31, 1, "  Underlying YoY Growth %").font = F_FORM_I
    ws_rev.cell(31, 2, "%").font = F_NOTE; ws_rev.cell(31, 2).alignment = Alignment(horizontal="center")
    ws_rev.cell(31, 3, "—").alignment = Alignment(horizontal="center")
    for col in range(4, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        style_cell(ws_rev.cell(31, col, f"=IFERROR({cl}30/{pl}30-1,0)"), font=F_FORM_I, fmt=FMT_PCT)
    ws_rev.cell(31, 13, "—").alignment = Alignment(horizontal="center")

    # Row 32: One-Time 340B Provision Reversal (Q1 2026 actual = 26,760; 0 in FY23-25 as already inside historical product lines or FY27-31)
    ws_rev.cell(32, 1, "One-Time US 340B Rebate Provision Reversal (Q1 2026)").font = F_FORM
    ws_rev.cell(32, 2, "DKKM").font = F_NOTE; ws_rev.cell(32, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 0), (4, 0), (5, 0), (6, 26760), (7, 0), (8, 0), (9, 0), (10, 0), (11, 0), (13, 26760)]:
        style_cell(ws_rev.cell(32, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM,
                   note="Source: Q3 2026 Form 6-K App. 6 & 7 (filed 2026-11-04). One-time USD 4.2B (DKK 26,760M) 340B provision reversal recognized in Q1 2026." if col in (6, 13) else None)

    add_sum_row(ws_rev, 33, "TOTAL REPORTED IFRS NET SALES", "={c}30+{c}32", fill=FILL_MBLUE, border=B_TOTAL)
    ws_rev.cell(34, 1, "  Reported IFRS Net Sales YoY Growth %").font = F_FORM_I
    ws_rev.cell(34, 2, "%").font = F_NOTE; ws_rev.cell(34, 2).alignment = Alignment(horizontal="center")
    ws_rev.cell(34, 3, "—").alignment = Alignment(horizontal="center")
    for col in range(4, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        style_cell(ws_rev.cell(34, col, f"=IFERROR({cl}33/{pl}33-1,0)"), font=F_FORM_I, fmt=FMT_PCT)
    ws_rev.cell(34, 13, "—").alignment = Alignment(horizontal="center")

    # Section B: Revenue by Geography (Rows 36..49)
    set_sec(ws_rev, 36, 13, "B. REVENUE BY GEOGRAPHY (US OPERATIONS vs. INTERNATIONAL OPERATIONS — RECONCILED 0.00)")
    # Rows:
    # 37: US Operations (Underlying Excl. Q1 2026 340B)
    # 38: US Operations — Q1 2026 340B Reversal
    # 39: Total US Operations (Reported)
    # 40:   % of Total Reported Sales
    # 41: EUCAN (Europe & Canada)
    # 42: Emerging Markets (LatAm / Middle East / Africa)
    # 43: APAC (Japan / Korea / Oceania / SEA)
    # 44: Region China (Mainland China / HK / Taiwan)
    # 45: Total International Operations
    # 46:   % of Total Reported Sales
    # 47: TOTAL NET SALES BY GEOGRAPHY
    # 48: Reconciliation Check (Product Total - Geography Total = 0.00)

    # Historicals (FY23A, FY24A, FY25A, 9M26A Adj):
    # US: 127534, 167402, 173166 | 9M26A Adj: 118134 (+ 26760 340B = 144894 reported)
    # EUCAN: 48148, 57547, 66091 | 9M26A: 56988
    # EM: 24784, 29515, 30436 | 9M26A: 22652
    # APAC: 15108, 17438, 20713 | 9M26A: 15194
    # China: 16687, 18501, 18658 | 9M26A: 14778
    # IO sub-region shares in forecast (blue assumptions in Col B or dedicated mini-mix; cleanly split IO total across EUCAN 53%, EM 20%, APAC 14%, China 13% shifting slightly as China LOE hits in 2026-27!)
    ws_rev.cell(37, 1, "US Operations (Underlying, Excl. Q1 2026 340B Reversal)").font = F_FORM
    ws_rev.cell(37, 2, "DKKM").font = F_NOTE; ws_rev.cell(37, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 127534), (4, 167402), (5, 173166), (13, 118134)]:
        style_cell(ws_rev.cell(37, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_20F if col == 5 else (SRC_Q3 if col == 13 else None))
    us_sh_row = DRV_ROW["us_share_adj"]
    for j in range(6):
        col = 6 + j
        cl = get_column_letter(col)
        sc_cl = get_column_letter(4 + j)
        style_cell(ws_rev.cell(37, col, f"={cl}30*Scenarios!{sc_cl}{us_sh_row}"), font=F_LINK, fmt=FMT_NUM)

    ws_rev.cell(38, 1, "US Operations — Q1 2026 340B Rebate Provision Reversal").font = F_FORM
    ws_rev.cell(38, 2, "DKKM").font = F_NOTE; ws_rev.cell(38, 2).alignment = Alignment(horizontal="center")
    for col in list(range(3, 12)) + [13]:
        cl = get_column_letter(col)
        style_cell(ws_rev.cell(38, col, f"={cl}32"), font=F_FORM, fmt=FMT_NUM)

    add_sum_row(ws_rev, 39, "Total US Operations (Reported)", "={c}37+{c}38", fill=FILL_LBLUE)
    add_sum_row(ws_rev, 40, "  US Operations % of Total Reported Sales", "=IFERROR({c}39/{c}47,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    # IO sub-regions: Forecast IO Total = Underlying Total - US Underlying; split via transparent IO region weights (rows 51-54)
    # Put IO sub-region share assumptions in Rows 51-54 so ZERO hardcoded percentages exist inside formulas!
    set_sec(ws_rev, 50, 13, "C. INTERNATIONAL OPERATIONS SUB-REGION MIX ASSUMPTIONS (% OF INTERNATIONAL OPERATIONS)")
    io_mix = [
        (51, "EUCAN Share of International Operations", [0.520, 0.540, 0.545, 0.545, 0.545, 0.535], "[ASSUMPTION] 9M26A EUCAN = 52.0% of IO (+19% CER); rising on Wegovy pill & CagriSema EU launches, easing slightly on 2031 EU LOE."),
        (52, "Emerging Markets Share of International Operations", [0.207, 0.205, 0.205, 0.210, 0.215, 0.220], "[ASSUMPTION] 9M26A EM = 20.7% of IO; resilient long-term obesity/diabetes volume penetration."),
        (53, "APAC Share of International Operations", [0.139, 0.145, 0.145, 0.145, 0.145, 0.145], "[ASSUMPTION] 9M26A APAC = 13.9% of IO; Japan/Korea/Australia Wegovy & insulin stability."),
        (54, "Region China Share of International Operations (Residual = 100% - Others)", None, "[ASSUMPTION] 9M26A China = 13.5% of IO; declines toward ~10% on 2026-27 China semaglutide LOE & VBP pricing."),
    ]
    for r, lbl, vals, note in io_mix:
        ws_rev.cell(r, 1, lbl).font = F_FORM
        ws_rev.cell(r, 2, "%").font = F_NOTE; ws_rev.cell(r, 2).alignment = Alignment(horizontal="center")
        for col in [3, 4, 5, 13]:
            cl = get_column_letter(col)
            src_r = r - 10  # 51->41, 52->42, 53->43, 54->44
            style_cell(ws_rev.cell(r, col, f"=IFERROR({cl}{src_r}/{cl}45,0)"), font=F_FORM_I, fmt=FMT_PCT)
        if vals is not None:
            for j, v in enumerate(vals):
                style_cell(ws_rev.cell(r, 6 + j, v), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, note=note if j == 0 else None)
        else:
            for j in range(6):
                cl = get_column_letter(6 + j)
                style_cell(ws_rev.cell(r, 6 + j, f"=1-SUM({cl}51:{cl}53)"), font=F_FORM, fmt=FMT_PCT)

    io_regions = [
        (41, "EUCAN (Europe & Canada)", [48148, 57547, 66091], 56988, 51),
        (42, "Emerging Markets (LatAm / Middle East / Africa)", [24784, 29515, 30436], 22652, 52),
        (43, "APAC (Japan / Korea / Oceania / SEA)", [15108, 17438, 20713], 15194, 53),
        (44, "Region China (Mainland China / HK / Taiwan)", [16687, 18501, 18658], 14778, 54),
    ]
    for r, lbl, hvals, v9m, mix_r in io_regions:
        ws_rev.cell(r, 1, lbl).font = F_FORM
        ws_rev.cell(r, 2, "DKKM").font = F_NOTE; ws_rev.cell(r, 2).alignment = Alignment(horizontal="center")
        for idx, hv in enumerate(hvals):
            style_cell(ws_rev.cell(r, 3 + idx, hv), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_20F if idx == 2 else None)
        for j in range(6):
            col = 6 + j
            cl = get_column_letter(col)
            style_cell(ws_rev.cell(r, col, f"=({cl}30-{cl}37)*{cl}{mix_r}"), font=F_FORM, fmt=FMT_NUM)
        style_cell(ws_rev.cell(r, 13, v9m), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_Q3)

    add_sum_row(ws_rev, 45, "Total International Operations", "=SUM({c}41:{c}44)", fill=FILL_LBLUE)
    add_sum_row(ws_rev, 46, "  International Operations % of Total Reported Sales", "=IFERROR({c}45/{c}47,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)
    add_sum_row(ws_rev, 47, "TOTAL REPORTED NET SALES BY GEOGRAPHY", "={c}39+{c}45", fill=FILL_MBLUE, border=B_TOTAL)
    add_sum_row(ws_rev, 48, "Reconciliation Check (Segment Total - Geography Total = 0.00)", "={c}33-{c}47", fill=FILL_MBLUE, border=B_BOX, fmt=FMT_DEC2)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (IFRS, DKK MILLIONS — SBC STRICTLY EXPENSED!)
    # =========================================================================
    set_banner(
        ws_is, 13,
        "NOVO NORDISK A/S — CONSOLIDATED INCOME STATEMENT (IFRS, DKK MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2025 Form 20-F (filed 2026-02-04) & Q3 2026 Form 6-K (filed 2026-11-04) | SBC & D&A Embedded in Functional Lines (Zero Double-Count)"
    )
    set_col_headers(ws_is, 4, ["Income Statement Line Item", "Unit"] + YEARS + ["", "9M 2026A"])
    ws_is.cell(4, 12).fill = FILL_WHITE; ws_is.cell(4, 12).border = Border()

    set_sec(ws_is, 5, 13, "1. CONSOLIDATED IFRS INCOME STATEMENT (DKK MILLIONS, EXCEPT PER-SHARE DATA)")
    # Exact row map on Income Statement:
    # 6:  Net Sales (IFRS) [link from Revenue Model!Row 33]
    # 7:    YoY Sales Growth %
    # 8:  Cost of Goods Sold (COGS)
    # 9:  Gross Profit (IFRS)
    # 10:   Gross Margin %
    # 11: Sales & Distribution Costs
    # 12: Research & Development Costs
    # 13: Administrative Costs
    # 14: Other Operating Income / (Expenses), net
    # 15: Operating Profit (IFRS EBIT — SBC Strictly Expensed)
    # 16:   EBIT Margin %
    # 17: Financial Income
    # 18: Financial Expenses
    # 19: Net Financial Items
    # 20: Profit Before Income Taxes (EBT)
    # 21: Income Taxes
    # 22:   Effective Tax Rate %
    # 23: NET PROFIT (IFRS)
    # 24:   Net Profit Margin %
    # 25: Weighted-Average Basic Shares (M)
    # 26: Weighted-Average Diluted Shares (M)
    # 27: Basic Earnings Per Share (DKK)
    # 28: Diluted Earnings Per Share (DKK)
    # 29: Diluted Earnings Per Share (USD @ Spot FX)
    #
    # Section 2 (Memo: D&A, EBITDA, SBC, Non-IFRS Adjusted Metrics & Dividends):
    # 32: Depreciation & Amortisation (Recurring, Excl. Major Impairments)
    # 33: Impairment Losses & Reversals (Non-Cash)
    # 34: Total D&A and Impairment Losses (Matches CF Statement)
    # 35: IFRS EBITDA (= EBIT + Total D&A + Impairments; SBC Expensed)
    # 36:   IFRS EBITDA Margin %
    # 37: Core Recurring EBITDA (= Adjusted EBIT + Recurring D&A; SBC Expensed)
    # 38:   Core Recurring EBITDA Margin %
    # 39: Stock-Based Compensation (Memo — Embedded in OpEx/COGS; NOT Added Back)
    # 40: Non-IFRS Adjusted Net Sales (Excl. 340B Provision Reversal)
    # 41: Non-IFRS Adjusted Operating Profit (EBIT)
    # 42:   Adjusted EBIT Margin %
    # 43: Non-IFRS Adjusted Net Profit
    # 44: Non-IFRS Adjusted Diluted EPS (DKK)
    # 45: Cash Dividend Declared Per Share (DKK)
    # 46:   Dividend Payout Ratio (% of IFRS Net Profit)

    SRC_IS = "Source: FY2025 Form 20-F Consolidated Income Statement p. 83 (filed 2026-02-04)."
    SRC_IS_Q3 = "Source: Q3 2026 Form 6-K Appendix 1 & 7 (filed 2026-11-04)."

    # Row 6: Net Sales linked from Revenue Model Row 33
    ws_is.cell(6, 1, "Net Sales (IFRS)").font = F_LINK_B
    ws_is.cell(6, 2, "DKKM").font = F_NOTE; ws_is.cell(6, 2).alignment = Alignment(horizontal="center")
    for col in list(range(3, 12)) + [13]:
        cl = get_column_letter(col)
        style_cell(ws_is.cell(6, col, f"='Revenue Model'!{cl}33"), font=F_LINK_B, fill=FILL_LBLUE, fmt=FMT_NUM, border=B_SUB)

    # Row 7: YoY Growth
    ws_is.cell(7, 1, "  YoY Net Sales Growth %").font = F_FORM_I
    ws_is.cell(7, 2, "%").font = F_NOTE; ws_is.cell(7, 2).alignment = Alignment(horizontal="center")
    ws_is.cell(7, 3, "—").alignment = Alignment(horizontal="center")
    for col in range(4, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        style_cell(ws_is.cell(7, col, f"=IFERROR({cl}6/{pl}6-1,0)"), font=F_FORM_I, fmt=FMT_PCT)
    ws_is.cell(7, 13, "—").alignment = Alignment(horizontal="center")

    # Row 8: COGS (positive magnitude; GP = Sales - COGS)
    # Note: In FY2026E, COGS = Adjusted Sales * cogs_pct + 4,061 (Q326 manufacturing impairment already booked in 9M26A!)
    ws_is.cell(8, 1, "Cost of Goods Sold (incl. Mfg Depreciation & Impairments)").font = F_FORM
    ws_is.cell(8, 2, "DKKM").font = F_NOTE; ws_is.cell(8, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 35765), (4, 44522), (5, 58788), (13, 48935)]:
        style_cell(ws_is.cell(8, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_IS if col == 5 else (SRC_IS_Q3 if col == 13 else None))
    r_cogs_d = DRV_ROW["cogs_pct"]
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col); sc_cl = get_column_letter(4 + j)
        # Include 9M26A DKK 4,061M manufacturing impairment in FY26E COGS (via Row 49 impairment schedule below!)
        fstr = f"='Revenue Model'!{cl}30*Scenarios!{sc_cl}{r_cogs_d}+{cl}49"
        style_cell(ws_is.cell(8, col, fstr), font=F_LINK, fmt=FMT_NUM)

    # Row 9: Gross Profit
    add_sum_row(ws_is, 9, "Gross Profit (IFRS)", "={c}6-{c}8", fill=FILL_LBLUE)
    add_sum_row(ws_is, 10, "  Gross Margin %", "=IFERROR({c}9/{c}6,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    # Row 11: Sales & Distribution
    ws_is.cell(11, 1, "Sales and Distribution Costs").font = F_FORM
    ws_is.cell(11, 2, "DKKM").font = F_NOTE; ws_is.cell(11, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 56743), (4, 62101), (5, 64310), (13, 42106)]:
        style_cell(ws_is.cell(11, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_IS if col == 5 else None)
    r_sd_d = DRV_ROW["sd_pct"]
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col); sc_cl = get_column_letter(4 + j)
        style_cell(ws_is.cell(11, col, f"='Revenue Model'!{cl}30*Scenarios!{sc_cl}{r_sd_d}"), font=F_LINK, fmt=FMT_NUM)

    # Row 12: R&D (FY26E includes 9M26A DKK 10,976M major pipeline impairments in Row 50!)
    ws_is.cell(12, 1, "Research and Development Costs (incl. Pipeline Impairments)").font = F_FORM
    ws_is.cell(12, 2, "DKKM").font = F_NOTE; ws_is.cell(12, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 32443), (4, 48062), (5, 52039), (13, 47974)]:
        style_cell(ws_is.cell(12, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_IS if col == 5 else None)
    r_rd_d = DRV_ROW["rd_pct"]
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col); sc_cl = get_column_letter(4 + j)
        style_cell(ws_is.cell(12, col, f"='Revenue Model'!{cl}30*Scenarios!{sc_cl}{r_rd_d}+{cl}50"), font=F_LINK, fmt=FMT_NUM)

    # Row 13: Administrative Costs
    ws_is.cell(13, 1, "Administrative Costs").font = F_FORM
    ws_is.cell(13, 2, "DKKM").font = F_NOTE; ws_is.cell(13, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 4855), (4, 5276), (5, 5969), (13, 3673)]:
        style_cell(ws_is.cell(13, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_IS if col == 5 else None)
    r_adm_d = DRV_ROW["admin_pct"]
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col); sc_cl = get_column_letter(4 + j)
        style_cell(ws_is.cell(13, col, f"='Revenue Model'!{cl}30*Scenarios!{sc_cl}{r_adm_d}"), font=F_LINK, fmt=FMT_NUM)

    # Row 14: Other Operating Income / (Expenses), net (signed: + income, - expense)
    ws_is.cell(14, 1, "Other Operating Income / (Expenses), net").font = F_FORM
    ws_is.cell(14, 2, "DKKM").font = F_NOTE; ws_is.cell(14, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 119), (4, -2103), (5, -300), (6, -2400), (7, -500), (8, -400), (9, -400), (10, -400), (11, -400), (13, -2128)]:
        style_cell(ws_is.cell(14, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM,
                   note="Source: FY25 20-F & Q3 2026 6-K (9M26A -2,128M); [ASSUMPTION] FY26E -2,400M normalizing to -400M/yr." if col in (5, 6) else None)

    # Row 15: Operating Profit (EBIT)
    add_sum_row(ws_is, 15, "Operating Profit (IFRS EBIT — SBC Expensed)", "={c}9-{c}11-{c}12-{c}13+{c}14", fill=FILL_MBLUE)
    add_sum_row(ws_is, 16, "  Operating Profit (EBIT) Margin %", "=IFERROR({c}15/{c}6,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    # Row 17-19: Financial Income, Financial Expenses, Net Financials (linked to BoP Cash & Debt from FY27E+ to avoid circularity!)
    # Interest yield assumptions in Rows 51-52 (Cash Yield 2.5%, Debt Cost 3.45%)
    ws_is.cell(17, 1, "Financial Income (Interest & FX Hedge Gains)").font = F_FORM
    ws_is.cell(17, 2, "DKKM").font = F_NOTE; ws_is.cell(17, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 2945), (4, 6198), (5, 9660), (6, 4800), (13, 6924)]:
        style_cell(ws_is.cell(17, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM,
                   note="Source: FY25 20-F & Q326 6-K (FX hedges + interest); FY26E Net Financials guided at -1.6B." if col in (5, 6) else None)
    for col in range(7, 12):
        pl = get_column_letter(col - 1); cl = get_column_letter(col)
        # BoP (Cash + Marketable Securities) * Cash Yield (Row 51)
        style_cell(ws_is.cell(17, col, f"=('Balance Sheet'!{pl}19+'Balance Sheet'!{pl}17)*{cl}51"), font=F_LINK, fmt=FMT_NUM)

    ws_is.cell(18, 1, "Financial Expenses (Interest & FX Hedge Losses)").font = F_FORM
    ws_is.cell(18, 2, "DKKM").font = F_NOTE; ws_is.cell(18, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 845), (4, 7346), (5, 6778), (6, 6400), (13, 6133)]:
        style_cell(ws_is.cell(18, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM,
                   note="Source: FY25 20-F & Q326 6-K; FY26E implies Net Financials = -1,600M matching Q326 guidance (-1.6B)." if col in (5, 6) else None)
    for col in range(7, 12):
        pl = get_column_letter(col - 1); cl = get_column_letter(col)
        # BoP Total Borrowings (NC + Curr) * Pre-Tax Cost of Debt (Row 52)
        style_cell(ws_is.cell(18, col, f"=('Balance Sheet'!{pl}28+'Balance Sheet'!{pl}34)*{cl}52"), font=F_LINK, fmt=FMT_NUM)

    add_sum_row(ws_is, 19, "Net Financial Items", "={c}17-{c}18", bold=False, fill=FILL_WHITE, border=B_SUB)
    add_sum_row(ws_is, 20, "Profit Before Income Taxes (EBT)", "={c}15+{c}19", fill=FILL_LBLUE)

    # Row 21: Income Taxes
    ws_is.cell(21, 1, "Income Taxes").font = F_FORM
    ws_is.cell(21, 2, "DKKM").font = F_NOTE; ws_is.cell(21, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 20991), (4, 26203), (5, 28106), (13, 24195)]:
        style_cell(ws_is.cell(21, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_IS if col == 5 else None)
    r_tax_d = DRV_ROW["tax_rate"]
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col); sc_cl = get_column_letter(4 + j)
        style_cell(ws_is.cell(21, col, f"=MAX(0,{cl}20*Scenarios!{sc_cl}{r_tax_d})"), font=F_LINK, fmt=FMT_NUM)

    add_sum_row(ws_is, 22, "  Effective Tax Rate %", "=IFERROR({c}21/{c}20,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)
    add_sum_row(ws_is, 23, "NET PROFIT (IFRS)", "={c}20-{c}21", fill=FILL_MBLUE, border=B_TOTAL)
    add_sum_row(ws_is, 24, "  Net Profit Margin %", "=IFERROR({c}23/{c}6,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    # Rows 25-26: Basic & Diluted Shares (linked to buybacks in CF / Scenarios!)
    # Avg buyback execution price assumption in Row 53 (DKK 300 in FY26E rising gradually to DKK 450 in FY31E)
    ws_is.cell(25, 1, "Weighted-Average Basic Shares Outstanding").font = F_FORM
    ws_is.cell(25, 2, "M sh").font = F_NOTE; ws_is.cell(25, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 4482.8), (4, 4453.9), (5, 4443.0), (13, 4431.8)]:
        style_cell(ws_is.cell(25, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_DEC1, note="Source: FY25 20-F Note 4.1 & Q326 6-K." if col == 5 else None)
    r_bb_d = DRV_ROW["buyback_dkk"]
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col); pl = get_column_letter(col - 1); sc_cl = get_column_letter(4 + j)
        # Prior basic shares - 0.5 * (Buyback DKKM / Avg Repurchase Price DKK) + 3.0M RSU net issuance (offsetting)
        # Note: in FY26E, already bought 41.7M shares through Nov 2; avg shares ~4,426M -> formula: Prior - (Buyback/AvgPx)*0.55 + 3.0
        style_cell(ws_is.cell(25, col, f"={pl}25-(Scenarios!{sc_cl}{r_bb_d}/{cl}53)*0.65+2.5"), font=F_LINK, fmt=FMT_DEC1)

    ws_is.cell(26, 1, "Weighted-Average Diluted Shares Outstanding").font = F_FORM
    ws_is.cell(26, 2, "M sh").font = F_NOTE; ws_is.cell(26, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 4494.8), (4, 4463.0), (5, 4447.7), (13, 4435.8)]:
        style_cell(ws_is.cell(26, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_DEC1, note="Source: FY25 20-F Note 4.1 & Q326 6-K App. 7 (4,435.8M 9M26A; 4,422.9M Q326A)." if col in (5, 13) else None)
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col)
        style_cell(ws_is.cell(26, col, f"={cl}25+4.7"), font=F_FORM, fmt=FMT_DEC1)

    add_sum_row(ws_is, 27, "Basic Earnings Per Share (IFRS, DKK)", "=IFERROR({c}23/{c}25,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_DEC2)
    add_sum_row(ws_is, 28, "Diluted Earnings Per Share (IFRS, DKK)", "=IFERROR({c}23/{c}26,0)", bold=True, fill=FILL_MBLUE, border=B_SUB, fmt=FMT_DEC2)
    add_sum_row(ws_is, 29, "Diluted Earnings Per Share (USD @ Spot FX)", "=IFERROR({c}28/DCF!$C$9,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_USD)

    # Section 2: Supplemental Memo (EBITDA, D&A, SBC, Non-IFRS Adjusted Metrics, Dividends)
    set_sec(ws_is, 31, 13, "2. SUPPLEMENTAL MEMO: D&A, EBITDA (SBC EXPENSED), NON-IFRS ADJUSTED METRICS & DIVIDENDS")

    # Row 32: Recurring D&A (Excl. Major Impairments)
    ws_is.cell(32, 1, "Depreciation & Amortisation (Recurring, Excl. Impairments)").font = F_FORM
    ws_is.cell(32, 2, "DKKM").font = F_NOTE; ws_is.cell(32, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 7289), (4, 8545), (5, 14666), (13, 12737)]:
        style_cell(ws_is.cell(32, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="Source: FY25 20-F Note 2.2 (D&A excl. impairments: 7,289 / 8,545 / 14,666)." if col == 5 else None)
    r_da_d = DRV_ROW["da_pct"]
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col); sc_cl = get_column_letter(4 + j)
        style_cell(ws_is.cell(32, col, f"='Revenue Model'!{cl}30*Scenarios!{sc_cl}{r_da_d}"), font=F_LINK, fmt=FMT_NUM)

    # Row 33: Impairment Losses & Reversals (= Row 49 + Row 50 in forecast!)
    ws_is.cell(33, 1, "Impairment Losses & Reversals (Non-Cash)").font = F_FORM
    ws_is.cell(33, 2, "DKKM").font = F_NOTE; ws_is.cell(33, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 2124), (4, 10562), (5, 7316), (13, 15475)]:
        style_cell(ws_is.cell(33, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="Source: FY25 20-F Note 2.2 & Q326 6-K App. 7 (9M26A includes ziltivekimab 4.6B, monlunabant 4.0B, mfg 4.1B)." if col in (5, 13) else None)
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col)
        style_cell(ws_is.cell(33, col, f"={cl}49+{cl}50"), font=F_FORM, fmt=FMT_NUM)

    add_sum_row(ws_is, 34, "Total Depreciation, Amortisation & Impairments", "={c}32+{c}33", bold=False, fill=FILL_WHITE, border=B_SUB)
    add_sum_row(ws_is, 35, "IFRS EBITDA (= IFRS EBIT + Total D&A & Impairments; SBC Expensed)", "={c}15+{c}34", bold=True, fill=FILL_LBLUE)
    add_sum_row(ws_is, 36, "  IFRS EBITDA Margin %", "=IFERROR({c}35/{c}6,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    # Row 40: Non-IFRS Adjusted Net Sales (Excl. 340B)
    add_sum_row(ws_is, 40, "Non-IFRS Adjusted Net Sales (Excl. 340B Reversal)", "='Revenue Model'!{c}30", bold=False, fill=FILL_WHITE, border=B_DATA)
    # Row 41: Non-IFRS Adjusted EBIT (= Reported EBIT - 340B Reversal + Major Impairments)
    add_sum_row(ws_is, 41, "Non-IFRS Adjusted Operating Profit (EBIT, Excl. 340B & Major Impairments)", "={c}15-'Revenue Model'!{c}32+{c}49+{c}50", bold=True, fill=FILL_LBLUE)
    add_sum_row(ws_is, 42, "  Non-IFRS Adjusted EBIT Margin %", "=IFERROR({c}41/{c}40,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    # Row 37-38: Core Recurring EBITDA (= Adjusted EBIT + Recurring D&A; SBC Expensed!)
    add_sum_row(ws_is, 37, "Core Recurring EBITDA (= Adjusted EBIT + Recurring D&A; SBC Expensed)", "={c}41+{c}32", bold=True, fill=FILL_MBLUE)
    add_sum_row(ws_is, 38, "  Core Recurring EBITDA Margin %", "=IFERROR({c}37/{c}40,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    # Row 39: SBC Memo (strictly expensed!)
    ws_is.cell(39, 1, "Stock-Based Compensation (Memo — Embedded in OpEx/COGS; NOT Added Back)").font = F_FORM_I
    ws_is.cell(39, 2, "DKKM").font = F_NOTE; ws_is.cell(39, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 2149), (4, 2289), (5, 1435), (6, 1650), (7, 1800), (8, 1950), (9, 2100), (10, 2250), (11, 2400), (13, 1200)]:
        style_cell(ws_is.cell(39, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM,
                   note="Source: FY25 20-F Note 5.1 (2,149 / 2,289 / 1,435 DKKM); strictly expensed in EBIT & UFCF." if col == 5 else None)

    # Row 43-44: Non-IFRS Adjusted Net Profit & Adjusted Diluted EPS
    ws_is.cell(43, 1, "Non-IFRS Adjusted Net Profit (Excl. 340B & Major Impairments, Net of Tax)").font = F_FORM
    ws_is.cell(43, 2, "DKKM").font = F_NOTE; ws_is.cell(43, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 86229), (4, 110557), (5, 116407), (13, 82502)]:
        style_cell(ws_is.cell(43, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="Source: FY25 20-F Five-Year Overview & Q326 6-K App. 7." if col in (5, 13) else None)
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_is.cell(43, col, f"={cl}23-('Revenue Model'!{cl}32-{cl}49-{cl}50)*(1-{cl}22)"), font=F_FORM, fmt=FMT_NUM)

    add_sum_row(ws_is, 44, "Non-IFRS Adjusted Diluted EPS (DKK)", "=IFERROR({c}43/{c}26,0)", bold=True, fill=FILL_LBLUE, border=B_SUB, fmt=FMT_DEC2)

    # Row 45-46: Dividend Per Share & Payout Ratio (50% target payout policy on Adjusted/IFRS earnings!)
    ws_is.cell(45, 1, "Dividend Declared Per Share (DKK — ~50% Payout Policy)").font = F_FORM
    ws_is.cell(45, 2, "DKK/sh").font = F_NOTE; ws_is.cell(45, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 9.40), (4, 11.40), (5, 11.70), (13, 3.75)]:
        style_cell(ws_is.cell(45, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_DEC2, note="Source: FY25 20-F Note 4.2 (9.40 / 11.40 / 11.70 DKK); 9M26A shows Aug 2026 interim dividend 3.75 DKK." if col in (5, 13) else None)
    # Forecast DPS = MAX(11.70, ROUND(0.50 * Adjusted Diluted EPS, 2)) -> preserves progressive dividend floor!
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_is.cell(45, col, f"=MAX(11.70,ROUND(0.50*{cl}44,2))"), font=F_FORM, fmt=FMT_DEC2)
    add_sum_row(ws_is, 46, "  Dividend Payout Ratio (% of Adjusted Net Profit)", "=IFERROR(({c}45*{c}25)/{c}43,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)

    # Section 3: Auxiliary Modeling Inputs on IS (Rows 48-53)
    set_sec(ws_is, 48, 13, "3. AUXILIARY MODELING INPUTS (2026 MAJOR IMPAIRMENTS, INTEREST RATES & BUYBACK PRICE)")
    aux_is = [
        (49, "Major Mfg Impairment in COGS (Q3 2026 Actual = 4,061M)", "DKKM", FMT_NUM, [0, 0, 0, 4061, 0, 0, 0, 0, 0], 4061, "Source: Q3 2026 6-K App. 7 (DKK 4,061M manufacturing network right-sizing impairment in Q3 2026)."),
        (50, "Major Pipeline Impairments in R&D (9M 2026 Actual = 10,976M)", "DKKM", FMT_NUM, [0, 0, 0, 10976, 0, 0, 0, 0, 0], 10976, "Source: Q3 2026 6-K App. 7 (ziltivekimab 4.6B + monlunabant 4.0B + other pipeline 2.3B = 10,976M)."),
        (51, "Interest Yield on Beginning Cash & Marketable Securities", "%", FMT_PCT2, [0.025, 0.025, 0.025, 0.025, 0.025, 0.025, 0.025, 0.025, 0.025], 0.025, "[ASSUMPTION] EUR/DKK money-market yield 2.50% applied to BoP Cash + Marketable Securities."),
        (52, "Effective Pre-Tax Borrowing Rate on Beginning Gross Debt", "%", FMT_PCT2, [0.031, 0.034, 0.0345, 0.0345, 0.0345, 0.0345, 0.0345, 0.0345, 0.0345], 0.0345, "Source: FY25 20-F Note 4.6 Eurobond schedule (EUR 16.3B outstanding, 2.375%-4.00% 2025 tranches; 3.45% blended Kd)."),
        (53, "Assumed Average Share Repurchase Price (DKK/sh)", "DKK/sh", FMT_DEC2, [650.0, 780.0, 520.0, 300.0, 340.0, 380.0, 415.0, 445.0, 470.0], 277.2, "[ASSUMPTION] 9M26A actual avg DKK 277.2/sh (41.7M shares for DKK 11.56B); forecast rises with intrinsic re-rating."),
    ]
    for r, lbl, unit, fmt, vals, v9m, note in aux_is:
        ws_is.cell(r, 1, lbl).font = F_FORM
        ws_is.cell(r, 2, unit).font = F_NOTE; ws_is.cell(r, 2).alignment = Alignment(horizontal="center")
        for idx, v in enumerate(vals):
            style_cell(ws_is.cell(r, 3 + idx, v), font=F_INPUT, fill=FILL_GREY, fmt=fmt, note=note if idx == 3 else None)
        style_cell(ws_is.cell(r, 13, v9m), font=F_INPUT, fill=FILL_GREY, fmt=fmt)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Build exact row map BEFORE CF so CF links NWC cleanly!)
    # =========================================================================
    set_banner(
        ws_bs, 13,
        "NOVO NORDISK A/S — CONSOLIDATED BALANCE SHEET (IFRS, DKK MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2025 Form 20-F p. 85 & Q3 2026 Form 6-K App. 3 (Sep 30, 2026) | Balance Check = 0.00 Across Bear/Base/Bull"
    )
    set_col_headers(ws_bs, 4, ["Balance Sheet Line Item", "Unit"] + YEARS + ["", "Q3 2026A"])
    ws_bs.cell(4, 12).fill = FILL_WHITE; ws_bs.cell(4, 12).border = Border()

    # Exact Row Map on Balance Sheet:
    # 5:  SECTION: ASSETS
    # 6:  Intangible Assets (Excl. Goodwill)
    # 7:  Goodwill
    # 8:  Property, Plant & Equipment (incl. ROU Assets)
    # 9:  Investments in Associated Companies
    # 10: Deferred Income Tax Assets
    # 11: Other Non-Current Receivables & Financial Assets
    # 12: Total Non-Current Assets
    # 13: Inventories
    # 14: Trade Receivables
    # 15: Tax Receivables
    # 16: Other Current Receivables & Prepayments
    # 17: Marketable Securities
    # 18: Derivative Financial Instruments (Assets)
    # 19: Cash at Bank (Linked from Cash Flow Statement!)
    # 20: Total Current Assets
    # 21: TOTAL ASSETS
    #
    # 23: SECTION: EQUITY & LIABILITIES
    # 24: Share Capital
    # 25: Treasury Shares (Nominal Value)
    # 26: Retained Earnings
    # 27: Other Reserves (AOCI)
    # 28: (Wait -> put Total Equity at Row 28? No! Put Total Equity at Row 28, Non-Current Borrowings at Row 29? Let's keep exact indices consistent with IS Row 18!)
    # CHECK: Above in IS Row 18 we referenced Balance Sheet Row 28 (NC Borrowings) and Row 34 (Curr Borrowings)! Let's verify exact rows:
    # Let's place:
    # 23: Share Capital
    # 24: Treasury Shares (Nominal)
    # 25: Retained Earnings
    # 26: Other Reserves (AOCI)
    # 27: TOTAL EQUITY
    # 28: Non-Current Borrowings (incl. IFRS 16 Leases)  <-- MATCHES IS ROW 18!
    # 29: Deferred Income Tax Liabilities
    # 30: Retirement Benefit Obligations
    # 31: Non-Current Provisions
    # 32: Non-Current Sales Deductions & Product Returns
    # 33: Total Non-Current Liabilities
    # 34: Current Borrowings (incl. Current IFRS 16 Leases) <-- MATCHES IS ROW 18!
    # 35: Trade Payables
    # 36: Tax Payables
    # 37: Other Current Liabilities
    # 38: Derivative Financial Instruments (Liabilities)
    # 39: Current Provisions
    # 40: Current Sales Deductions & Product Returns (Rebates / 340B)
    # 41: Total Current Liabilities
    # 42: TOTAL LIABILITIES
    # 43: TOTAL EQUITY AND LIABILITIES
    # 44: BALANCE SHEET CHECK (Total Assets - Total Equity & Liabilities = 0.00)
    # 45: Cash Tie-Out Check (BS Cash - CF Ending Cash = 0.00)
    #
    # Section 2: Credit, Liquidity & Working Capital Drivers (Rows 47..60)
    # 48: Total Gross Borrowings (Current + Non-Current, incl. IFRS 16 Leases)
    # 49: Total Cash & Marketable Securities
    # 50: Net Debt (IFRS incl. Leases)
    # 51: Net Debt / Core Recurring EBITDA (x)
    # 52: EBITDA / Financial Expenses (x)
    # 53: Current Ratio (x)
    # 54: Minimum Cash Floor Check (>= DKK 15,000M)
    # 56: Working Capital Assumptions (DSO, DIO, DPO, Sales Deductions % of Adj Sales)

    SRC_BS = "Source: FY2025 Form 20-F Consolidated Balance Sheet p. 85 (filed 2026-02-04); FY23 from FY2024 20-F XBRL."
    SRC_BS_Q3 = "Source: Q3 2026 Form 6-K Appendix 3 (as of 30 Sep 2026, filed 2026-11-04)."

    set_sec(ws_bs, 5, 13, "1. ASSETS (DKK MILLIONS)")

    # Working capital & balance sheet forecast assumptions (Rows 57..62)
    set_sec(ws_bs, 56, 13, "3. WORKING CAPITAL & ASSET ROLL-FORWARD DRIVERS")
    bs_drv = [
        (57, "Days Sales Outstanding (DSO — Trade Receivables / Adj Sales)", "Days", FMT_DEC1, [82.0, 82.0, 80.0, 78.0, 76.0, 75.0], "[ASSUMPTION] Historical DSO ~84d (FY25A); normalizes slightly toward 75d as US rebate netting simplifies post-2027 WAC cut."),
        (58, "Days Inventory Outstanding (DIO — Inventories / Core COGS)", "Days", FMT_DEC1, [305.0, 290.0, 275.0, 265.0, 260.0, 255.0], "[ASSUMPTION] FY25A DIO ~308d reflecting GLP-1 API inventory build; normalizes toward 255d as supply stabilizes."),
        (59, "Days Payables Outstanding (DPO — Trade Payables / Core COGS)", "Days", FMT_DEC1, [115.0, 115.0, 115.0, 115.0, 115.0, 115.0], "[ASSUMPTION] Stable ~115d trade payables terms (FY25A 123d)."),
        (60, "Current Sales Deductions & Rebates (% of Adj Sales)", "%", FMT_PCT, [0.345, 0.325, 0.320, 0.315, 0.310, 0.305], "[ASSUMPTION] FY25A 43.1%; steps down in FY26E on Q126 DKK 26.8B 340B reversal & FY27E on 35%-50% US WAC list price cut (smaller gross-to-net!)."),
        (61, "Annual Intangible Asset Additions (BD / Licensing, DKKM)", "DKKM", FMT_NUM, [3000, 4500, 5000, 5000, 5000, 5000], "[ASSUMPTION] 9M26A DKK 1,306M (vs DKK 29.97B Akero in FY25A); ongoing bolt-on licensing DKK 4.5B-5.0B/yr."),
        (62, "Scheduled Net Debt Repayment / (Issuance) (DKKM, - = Repay)", "DKKM", FMT_NUM, ["=CHOOSE(INT(Scenarios!$B$5),0,0,0)", "=CHOOSE(INT(Scenarios!$B$5),0,-8000,-10000)", "=CHOOSE(INT(Scenarios!$B$5),0,-10000,-12000)", "=CHOOSE(INT(Scenarios!$B$5),-5000,-10000,-12000)", "=CHOOSE(INT(Scenarios!$B$5),-5000,-8000,-10000)", "=CHOOSE(INT(Scenarios!$B$5),-5000,-8000,-10000)"], "[ASSUMPTION] Case-responsive deleveraging: preserves liquidity in Bear Case (Cash >= DKK 15B) while retiring 2027-2031 Eurobonds in Base/Bull."),
    ]
    for r, lbl, unit, fmt, vals, note in bs_drv:
        ws_bs.cell(r, 1, lbl).font = F_FORM
        ws_bs.cell(r, 2, unit).font = F_NOTE; ws_bs.cell(r, 2).alignment = Alignment(horizontal="center")
        for col in [3, 4, 5, 13]:
            ws_bs.cell(r, col, "—").alignment = Alignment(horizontal="center")
        for j, v in enumerate(vals):
            is_f = isinstance(v, str) and v.startswith("=")
            style_cell(ws_bs.cell(r, 6 + j, v), font=F_LINK if is_f else F_INPUT, fill=FILL_WHITE if is_f else FILL_GREY, fmt=fmt, note=note if j == 0 else None)

    # Row 6: Intangible Assets (Excl. Goodwill)
    # Roll-forward: Prior + Intangible Additions (Row 61) - Intangible Amortization (30% of Recurring D&A) - Pipeline Impairments (IS Row 50)
    # Wait: let's split Recurring D&A cleanly: PP&E Depr = 70% of IS Row 32, Intangible Amort = 30% of IS Row 32 (FY25A: Intang Amort ~5.0B / 14.7B = 34%, Q326 9M: 4,963 / 12,737 = 39%; let's use exact 35% Intang Amort / 65% PP&E Depr! And Mfg Impairment IS Row 49 reduces PP&E!)
    # That way Total D&A + Impairments on CF = (PP&E Depr + Mfg Imp) + (Intang Amort + Pipeline Imp) = IS Row 34 EXACTLY, so BS balances 0.00!
    ws_bs.cell(6, 1, "Intangible Assets (Excl. Goodwill)").font = F_FORM
    ws_bs.cell(6, 2, "DKKM").font = F_NOTE; ws_bs.cell(6, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 60406), (4, 90804), (5, 110208), (13, 92351)]:
        style_cell(ws_bs.cell(6, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_BS if col == 5 else (SRC_BS_Q3 if col == 13 else None))
    for col in range(6, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        style_cell(ws_bs.cell(6, col, f"={pl}6+{cl}61-0.35*'Income Statement'!{cl}32-'Income Statement'!{cl}50"), font=F_FORM, fmt=FMT_NUM)

    # Row 7: Goodwill (held constant)
    ws_bs.cell(7, 1, "Goodwill").font = F_FORM
    ws_bs.cell(7, 2, "DKKM").font = F_NOTE; ws_bs.cell(7, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 0), (4, 20017), (5, 19845), (13, 19422)]:
        style_cell(ws_bs.cell(7, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="Source: FY25 20-F Note 3.2 (Catalent PPA goodwill; reclassified out of Intangibles effective Jan 1, 2025)." if col == 5 else None)
    for col in range(6, 12):
        pl = get_column_letter(col - 1)
        style_cell(ws_bs.cell(7, col, f"={pl}7"), font=F_FORM, fmt=FMT_NUM)

    # Row 8: PP&E (= Prior PP&E + CapEx - 0.65 * Recurring D&A - Mfg Impairments IS Row 49)
    ws_bs.cell(8, 1, "Property, Plant and Equipment (incl. ROU Assets)").font = F_FORM
    ws_bs.cell(8, 2, "DKKM").font = F_NOTE; ws_bs.cell(8, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 90961), (4, 161680), (5, 208378), (13, 240787)]:
        style_cell(ws_bs.cell(8, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_BS if col == 5 else None)
    for col in range(6, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        style_cell(ws_bs.cell(8, col, f"={pl}8-'Cash Flow Statement'!{cl}15-0.65*'Income Statement'!{cl}32-'Income Statement'!{cl}49"), font=F_LINK, fmt=FMT_NUM)

    # Rows 9-11: Associates, DTA, Other NC Assets (held flat in forecast)
    nc_flat = [
        (9,  "Investments in Associated Companies", [410, 400, 366], 219),
        (10, "Deferred Income Tax Assets", [20380, 24648, 23647], 26881),
        (11, "Other Non-Current Receivables & Financial Assets", [2683, 6293, 8005], 8732),
    ]
    for r, lbl, hvals, vq3 in nc_flat:
        ws_bs.cell(r, 1, lbl).font = F_FORM
        ws_bs.cell(r, 2, "DKKM").font = F_NOTE; ws_bs.cell(r, 2).alignment = Alignment(horizontal="center")
        for idx, hv in enumerate(hvals):
            style_cell(ws_bs.cell(r, 3 + idx, hv), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_BS if idx == 2 else None)
        for col in range(6, 12):
            pl = get_column_letter(col - 1)
            style_cell(ws_bs.cell(r, col, f"={pl}{r}"), font=F_FORM, fmt=FMT_NUM)
        style_cell(ws_bs.cell(r, 13, vq3), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_BS_Q3 if r == 9 else None)

    add_sum_row(ws_bs, 12, "Total Non-Current Assets", "=SUM({c}6:{c}11)", fill=FILL_LBLUE)

    # Current Assets (Rows 13-19)
    # Row 13: Inventories = Core COGS * DIO / 365
    ws_bs.cell(13, 1, "Inventories").font = F_FORM
    ws_bs.cell(13, 2, "DKKM").font = F_NOTE; ws_bs.cell(13, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 31811), (4, 40849), (5, 49623), (13, 51205)]:
        style_cell(ws_bs.cell(13, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_bs.cell(13, col, f"=('Income Statement'!{cl}8-'Income Statement'!{cl}49)*{cl}58/365"), font=F_LINK, fmt=FMT_NUM)

    # Row 14: Trade Receivables = Adjusted Sales * DSO / 365
    ws_bs.cell(14, 1, "Trade Receivables").font = F_FORM
    ws_bs.cell(14, 2, "DKKM").font = F_NOTE; ws_bs.cell(14, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 64770), (4, 71949), (5, 70856), (13, 95118)]:
        style_cell(ws_bs.cell(14, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_bs.cell(14, col, f"='Revenue Model'!{cl}30*{cl}57/365"), font=F_LINK, fmt=FMT_NUM)

    # Rows 15-18: Tax Receivables, Other Current Receivables, Marketable Securities, Derivatives Assets (held flat from FY25A)
    ca_flat = [
        (15, "Tax Receivables", [2423, 2853, 4848], 3851),
        (16, "Other Current Receivables & Prepayments", [8068, 13503, 13482], 11637),
        (17, "Marketable Securities", [15838, 10653, 498], 2201),
        (18, "Derivative Financial Instruments (Assets)", [2344, 6326, 6682], 2605),
    ]
    for r, lbl, hvals, vq3 in ca_flat:
        ws_bs.cell(r, 1, lbl).font = F_FORM
        ws_bs.cell(r, 2, "DKKM").font = F_NOTE; ws_bs.cell(r, 2).alignment = Alignment(horizontal="center")
        for idx, hv in enumerate(hvals):
            style_cell(ws_bs.cell(r, 3 + idx, hv), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
        for col in range(6, 12):
            pl = get_column_letter(col - 1)
            style_cell(ws_bs.cell(r, col, f"={pl}{r}"), font=F_FORM, fmt=FMT_NUM)
        style_cell(ws_bs.cell(r, 13, vq3), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)

    # Row 19: Cash at Bank (FY23-25 & Q326 historicals; FY26E-FY31E linked LIVE from Cash Flow Statement Row 27!)
    ws_bs.cell(19, 1, "Cash at Bank (Cash & Cash Equivalents)").font = F_FORM_B
    ws_bs.cell(19, 2, "DKKM").font = F_NOTE; ws_bs.cell(19, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 14392), (4, 15655), (5, 26464), (13, 44151)]:
        style_cell(ws_bs.cell(19, col, val), font=F_INPUT_B, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_BS if col == 5 else (SRC_BS_Q3 if col == 13 else None))
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_bs.cell(19, col, f"='Cash Flow Statement'!{cl}27"), font=F_LINK_B, fmt=FMT_NUM)

    add_sum_row(ws_bs, 20, "Total Current Assets", "=SUM({c}13:{c}19)", fill=FILL_LBLUE)
    add_sum_row(ws_bs, 21, "TOTAL ASSETS", "={c}12+{c}20", fill=FILL_MBLUE, border=B_TOTAL)

    # EQUITY & LIABILITIES (Rows 22..43)
    set_sec(ws_bs, 22, 13, "2. EQUITY & LIABILITIES (DKK MILLIONS)")

    # Row 23: Share Capital
    ws_bs.cell(23, 1, "Share Capital").font = F_FORM
    ws_bs.cell(23, 2, "DKKM").font = F_NOTE; ws_bs.cell(23, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 451), (4, 446), (5, 446), (13, 446)]:
        style_cell(ws_bs.cell(23, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for col in range(6, 12):
        pl = get_column_letter(col - 1)
        style_cell(ws_bs.cell(23, col, f"={pl}23"), font=F_FORM, fmt=FMT_NUM)

    # Row 24: Treasury Shares (Nominal Value)
    ws_bs.cell(24, 1, "Treasury Shares (Nominal Value)").font = F_FORM
    ws_bs.cell(24, 2, "DKKM").font = F_NOTE; ws_bs.cell(24, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, -5), (4, -2), (5, -2), (13, -6)]:
        style_cell(ws_bs.cell(24, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for col in range(6, 12):
        pl = get_column_letter(col - 1)
        style_cell(ws_bs.cell(24, col, f"={pl}24"), font=F_FORM, fmt=FMT_NUM)

    # Row 25: Retained Earnings (= Prior RE + IFRS Net Profit + SBC [non-cash equity credit] + Dividends Paid [neg CF] + Buybacks [neg CF])
    # NOTE: Under Danish IFRS (AR Note 4.3), Novo deducts treasury share repurchase cash cost directly from Retained Earnings and credits SBC directly to Retained Earnings!
    ws_bs.cell(25, 1, "Retained Earnings (Roll-Forward: Prior + NI + SBC - Dividends - Buybacks)").font = F_FORM
    ws_bs.cell(25, 2, "DKKM").font = F_NOTE; ws_bs.cell(25, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 104839), (4, 144448), (5, 195298), (13, 220552)]:
        style_cell(ws_bs.cell(25, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="Source: FY25 20-F & Q326 6-K; per Note 4.3, buybacks & SBC flow directly through Retained Earnings." if col == 5 else None)
    for col in range(6, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        style_cell(ws_bs.cell(25, col, f"={pl}25+'Income Statement'!{cl}23+'Income Statement'!{cl}39+'Cash Flow Statement'!{cl}21+'Cash Flow Statement'!{cl}20"), font=F_LINK, fmt=FMT_NUM)

    # Row 26: Other Reserves (AOCI)
    ws_bs.cell(26, 1, "Other Reserves (AOCI)").font = F_FORM
    ws_bs.cell(26, 2, "DKKM").font = F_NOTE; ws_bs.cell(26, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 1276), (4, -1406), (5, -1695), (13, -3190)]:
        style_cell(ws_bs.cell(26, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for col in range(6, 12):
        pl = get_column_letter(col - 1)
        style_cell(ws_bs.cell(26, col, f"={pl}26"), font=F_FORM, fmt=FMT_NUM)

    add_sum_row(ws_bs, 27, "TOTAL SHAREHOLDERS' EQUITY", "=SUM({c}23:{c}26)", fill=FILL_MBLUE)

    # Row 28: Non-Current Borrowings (Roll-forward: Prior + Net Debt Issuance/(Repayment) from Row 62)
    ws_bs.cell(28, 1, "Borrowings — Non-Current (Eurobonds & IFRS 16 Leases)").font = F_FORM
    ws_bs.cell(28, 2, "DKKM").font = F_NOTE; ws_bs.cell(28, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 20528), (4, 89674), (5, 118941), (13, 117742)]:
        style_cell(ws_bs.cell(28, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="Source: FY25 20-F Note 4.6 & Q326 6-K App. 3 (incl. non-current IFRS 16 leases)." if col in (5, 13) else None)
    for col in range(6, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        style_cell(ws_bs.cell(28, col, f"=MAX(0,{pl}28+{cl}62)"), font=F_FORM, fmt=FMT_NUM)

    # Rows 29-32: Non-Current Liabilities held flat
    ncl_flat = [
        (29, "Deferred Income Tax Liabilities", [10162, 5515, 6611], 3583),
        (30, "Retirement Benefit Obligations", [742, 903, 861], 665),
        (31, "Provisions — Non-Current", [6649, 6982, 5730], 8262),
        (32, "Sales Deductions & Product Returns — Non-Current", [189, 1456, 1051], 1656),
    ]
    for r, lbl, hvals, vq3 in ncl_flat:
        ws_bs.cell(r, 1, lbl).font = F_FORM
        ws_bs.cell(r, 2, "DKKM").font = F_NOTE; ws_bs.cell(r, 2).alignment = Alignment(horizontal="center")
        for idx, hv in enumerate(hvals):
            style_cell(ws_bs.cell(r, 3 + idx, hv), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
        for col in range(6, 12):
            pl = get_column_letter(col - 1)
            style_cell(ws_bs.cell(r, col, f"={pl}{r}"), font=F_FORM, fmt=FMT_NUM)
        style_cell(ws_bs.cell(r, 13, vq3), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)

    add_sum_row(ws_bs, 33, "Total Non-Current Liabilities", "=SUM({c}28:{c}32)", fill=FILL_LBLUE)

    # Row 34: Current Borrowings (held steady at ~12,017 rolling short-term maturities/leases)
    ws_bs.cell(34, 1, "Borrowings — Current (Current Eurobond Maturities, CP & Leases)").font = F_FORM
    ws_bs.cell(34, 2, "DKKM").font = F_NOTE; ws_bs.cell(34, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 6478), (4, 13113), (5, 12017), (13, 16738)]:
        style_cell(ws_bs.cell(34, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for col in range(6, 12):
        pl = get_column_letter(col - 1)
        style_cell(ws_bs.cell(34, col, f"={pl}34"), font=F_FORM, fmt=FMT_NUM)

    # Row 35: Trade Payables = Core COGS * DPO / 365
    ws_bs.cell(35, 1, "Trade Payables").font = F_FORM
    ws_bs.cell(35, 2, "DKKM").font = F_NOTE; ws_bs.cell(35, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 25606), (4, 17140), (5, 19758), (13, 15217)]:
        style_cell(ws_bs.cell(35, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_bs.cell(35, col, f"=('Income Statement'!{cl}8-'Income Statement'!{cl}49)*{cl}59/365"), font=F_LINK, fmt=FMT_NUM)

    # Rows 36-39: Tax Payables, Other Current Liabilities, Derivatives, Current Provisions
    cl_flat = [
        (36, "Tax Payables", [7116, 9716, 8416], 27586),
        (37, "Other Current Liabilities", [28705, 35372, 39721], 41787),
        (38, "Derivative Financial Instruments (Liabilities)", [1272, 7531, 2026], 4963),
        (39, "Provisions — Current", [0, 289, 374], 2888),
    ]
    for r, lbl, hvals, vq3 in cl_flat:
        ws_bs.cell(r, 1, lbl).font = F_FORM
        ws_bs.cell(r, 2, "DKKM").font = F_NOTE; ws_bs.cell(r, 2).alignment = Alignment(horizontal="center")
        for idx, hv in enumerate(hvals):
            style_cell(ws_bs.cell(r, 3 + idx, hv), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
        for col in range(6, 12):
            pl = get_column_letter(col - 1)
            style_cell(ws_bs.cell(r, col, f"={pl}{r}"), font=F_FORM, fmt=FMT_NUM)
        style_cell(ws_bs.cell(r, 13, vq3), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)

    # Row 40: Current Sales Deductions & Product Returns (FY23 was inside Current Provisions = 100,478; FY24=134,453, FY25=133,349, Q326=140,271)
    ws_bs.cell(40, 1, "Sales Deductions & Product Returns — Current (US Rebates / 340B)").font = F_FORM
    ws_bs.cell(40, 2, "DKKM").font = F_NOTE; ws_bs.cell(40, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 100478), (4, 134453), (5, 133349), (13, 140271)]:
        style_cell(ws_bs.cell(40, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="Source: FY25 20-F Note 2.1 (reclassified from Provisions effective 2025; FY23 shown here for comparability)." if col in (3, 5) else None)
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_bs.cell(40, col, f"='Revenue Model'!{cl}30*{cl}60"), font=F_LINK, fmt=FMT_NUM)

    add_sum_row(ws_bs, 41, "Total Current Liabilities", "=SUM({c}34:{c}40)", fill=FILL_LBLUE)
    add_sum_row(ws_bs, 42, "TOTAL LIABILITIES", "={c}33+{c}41", fill=FILL_LBLUE)
    add_sum_row(ws_bs, 43, "TOTAL EQUITY AND LIABILITIES", "={c}27+{c}42", fill=FILL_MBLUE, border=B_TOTAL)

    # Mandatory Balance Check & Cash Tie-Out Check
    add_sum_row(ws_bs, 44, "BALANCE SHEET CHECK (Total Assets - Total Equity & Liab = 0.00)", "={c}21-{c}43", fill=FILL_MBLUE, border=B_BOX, fmt=FMT_DEC2)
    add_sum_row(ws_bs, 45, "CASH TIE-OUT CHECK (BS Cash - CF Ending Cash = 0.00)", "={c}19-'Cash Flow Statement'!{c}27", fill=FILL_MBLUE, border=B_BOX, fmt=FMT_DEC2)

    # Section 2: Credit & Liquidity Metrics (Rows 47..54)
    set_sec(ws_bs, 47, 13, "2B. CREDIT, LEVERAGE & LIQUIDITY METRICS")
    add_sum_row(ws_bs, 48, "Total Gross Borrowings (Current + Non-Current, incl. IFRS 16 Leases)", "={c}28+{c}34", bold=True, fill=FILL_WHITE, border=B_DATA)
    add_sum_row(ws_bs, 49, "Total Cash & Marketable Securities", "={c}19+{c}17", bold=True, fill=FILL_WHITE, border=B_DATA)
    add_sum_row(ws_bs, 50, "Net Debt (IFRS incl. Leases; Positive = Net Debt)", "={c}48-{c}49", bold=True, fill=FILL_LBLUE, border=B_SUB)
    add_sum_row(ws_bs, 51, "Net Debt / Core Recurring EBITDA", "=IFERROR({c}50/'Income Statement'!{c}37,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_MULT)
    add_sum_row(ws_bs, 52, "Core Recurring EBITDA / Financial Expenses", "=IFERROR('Income Statement'!{c}37/'Income Statement'!{c}18,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_MULT)
    add_sum_row(ws_bs, 53, "Current Ratio (Current Assets / Current Liabilities)", "=IFERROR({c}20/{c}41,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_MULT)
    ws_bs.cell(54, 1, "Minimum Cash Floor Check (Cash >= DKK 15,000M)").font = F_FORM_B
    ws_bs.cell(54, 2, "Check").font = F_NOTE; ws_bs.cell(54, 2).alignment = Alignment(horizontal="center")
    for col in list(range(3, 12)) + [13]:
        cl = get_column_letter(col)
        style_cell(ws_bs.cell(54, col, f'=IF({cl}19>=15000,"PASS","BELOW MIN")'), font=F_FORM_B, fill=FILL_MBLUE, border=B_BOX, align="center")

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% INTEGRATED WITH IS & BS!)
    # =========================================================================
    set_banner(
        ws_cf, 13,
        "NOVO NORDISK A/S — CONSOLIDATED CASH FLOW STATEMENT (IFRS, DKK MILLIONS)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Historicals: FY2025 Form 20-F p. 84 & Q3 2026 Form 6-K App. 2 | FCF = CFO - PP&E CapEx (Per 2026 Reporting Definition)"
    )
    set_col_headers(ws_cf, 4, ["Cash Flow Line Item", "Unit"] + YEARS + ["", "9M 2026A"])
    ws_cf.cell(4, 12).fill = FILL_WHITE; ws_cf.cell(4, 12).border = Border()

    # Exact Row Map on Cash Flow Statement:
    # 5:  SECTION: OPERATING ACTIVITIES
    # 6:  Net Profit (IFRS) [link from IS Row 23]
    # 7:  Depreciation, Amortisation & Impairment Losses [link from IS Row 34]
    # 8:  Stock-Based Compensation (Non-Cash Add-Back; Ties to BS RE Credit) [link from IS Row 39]
    # 9:  Other Non-Cash Items & Net Tax/Interest Accrual Timing (Hist only; 0 in forecast)
    # 10: Change in Net Working Capital (Delta AR, Inv, AP, Sales Deductions — Linked from BS!)
    # 11: Net Cash Flows from Operating Activities (CFO)
    # 13: SECTION: INVESTING ACTIVITIES
    # 14: Purchase of Intangible Assets (Negative) [linked from BS Row 61]
    # 15: Purchase of Property, Plant & Equipment (CapEx, Negative) [linked from Scenarios!capex_pct]
    # 16: Acquisitions & Net Marketable Securities / Other Investing
    # 17: Net Cash Flows from Investing Activities (CFI)
    # 19: SECTION: FINANCING ACTIVITIES
    # 20: Purchase of Treasury Shares (Share Repurchases, Negative) [linked from Scenarios!buyback_dkk]
    # 21: Dividends Paid (Negative) [linked from IS Row 45 * Basic Shares]
    # 22: Net Proceeds / (Repayment) of Borrowings [linked from BS Row 62]
    # 23: Net Cash Flows from Financing Activities (CFF)
    # 24: FX Gains / (Losses) on Cash & Equivalents
    # 25: Net Change in Cash & Cash Equivalents
    # 26: Cash & Cash Equivalents — Beginning of Period
    # 27: CASH & CASH EQUIVALENTS — END OF PERIOD (Ties to BS Row 19!)
    # 29: MEMO: FREE CASH FLOW & CAPITAL RETURNS
    # 30: Free Cash Flow (Novo Definition: CFO - PP&E CapEx)
    # 31:   FCF Margin (% of Underlying Net Sales)
    # 32:   FCF Conversion (% of Adjusted Net Profit)
    # 33: Total Cash Returned to Shareholders (Dividends + Buybacks)

    SRC_CF = "Source: FY2025 Form 20-F Cash Flow Statement p. 84 (filed 2026-02-04)."
    SRC_CF_Q3 = "Source: Q3 2026 Form 6-K Appendix 2 (filed 2026-11-04)."

    set_sec(ws_cf, 5, 13, "1. CASH FLOWS FROM OPERATING ACTIVITIES (DKK MILLIONS)")

    # Row 6: Net Profit (linked from IS Row 23)
    ws_cf.cell(6, 1, "Net Profit (IFRS)").font = F_LINK_B
    ws_cf.cell(6, 2, "DKKM").font = F_NOTE; ws_cf.cell(6, 2).alignment = Alignment(horizontal="center")
    for col in list(range(3, 12)) + [13]:
        cl = get_column_letter(col)
        style_cell(ws_cf.cell(6, col, f"='Income Statement'!{cl}23"), font=F_LINK_B, fmt=FMT_NUM)

    # Row 7: D&A + Impairments (linked from IS Row 34)
    ws_cf.cell(7, 1, "Depreciation, Amortisation and Impairment Losses").font = F_LINK
    ws_cf.cell(7, 2, "DKKM").font = F_NOTE; ws_cf.cell(7, 2).alignment = Alignment(horizontal="center")
    for col in list(range(3, 12)) + [13]:
        cl = get_column_letter(col)
        style_cell(ws_cf.cell(7, col, f"='Income Statement'!{cl}34"), font=F_LINK, fmt=FMT_NUM)

    # Row 8: SBC (Non-cash add-back matching BS Retained Earnings credit!)
    ws_cf.cell(8, 1, "Stock-Based Compensation (Non-Cash; Matches BS Equity Credit)").font = F_LINK
    ws_cf.cell(8, 2, "DKKM").font = F_NOTE; ws_cf.cell(8, 2).alignment = Alignment(horizontal="center")
    for col in list(range(3, 12)) + [13]:
        cl = get_column_letter(col)
        style_cell(ws_cf.cell(8, col, f"='Income Statement'!{cl}39"), font=F_LINK, fmt=FMT_NUM)

    # Row 9: Other Non-Cash Items & Tax/Interest Payment Timing (reconciling historicals exactly; 0 in forecast)
    # Check FY23A: CFO=108,908; NI(83,683)+DA(9,413)+SBC(2,149)+WC(19,713) = 114,958 -> Other = -6,050 (= Taxes IS 20,991 - Taxes Paid 25,897 + Int Net 581 + Other non-cash ex-SBC -1,725)
    # Check FY24A: CFO=120,968; NI(100,988)+DA(19,107)+SBC(2,289)+WC(2,589) = 124,973 -> Other = -4,005
    # Check FY25A: CFO=119,102; NI(102,434)+DA(21,982)+SBC(1,435)+WC(3,737) = 129,588 -> Other = -10,486
    # Check 9M26A: CFO=120,993; NI(86,286)+DA(28,212)+SBC(1,200)+WC(-18,586) = 97,112 -> Other = +23,881 (mainly Taxes IS 24,195 - Taxes Paid 7,707 = +16,488 + Other non-cash +7,393)
    ws_cf.cell(9, 1, "Other Non-Cash Items & Income Tax / Interest Timing").font = F_FORM
    ws_cf.cell(9, 2, "DKKM").font = F_NOTE; ws_cf.cell(9, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, -6050), (4, -4005), (5, -10486), (6, 0), (7, 0), (8, 0), (9, 0), (10, 0), (11, 0), (13, 23881)]:
        style_cell(ws_cf.cell(9, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM,
                   note="Reconciles IFRS taxes accrued vs paid, interest timing & other non-cash items to audited CFO." if col == 5 else None)

    # Row 10: Change in Net Working Capital (Forecast linked LIVE to BS working capital deltas!)
    # Working capital items moving on BS in forecast: Inventories (Row 13), Trade Rec (Row 14), Trade Payables (Row 35), Sales Deductions (Row 40)
    # Sign convention: Increase in Asset = Cash Outflow (negative); Increase in Liability = Cash Inflow (positive)!
    # Delta WC = -(Inv_t - Inv_{t-1}) - (AR_t - AR_{t-1}) + (AP_t - AP_{t-1}) + (SalesDed_t - SalesDed_{t-1})
    ws_cf.cell(10, 1, "Changes in Net Working Capital (Inv, AR, AP & Sales Deductions)").font = F_FORM
    ws_cf.cell(10, 2, "DKKM").font = F_NOTE; ws_cf.cell(10, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, 19713), (4, 2589), (5, 3737), (13, -18586)]:
        style_cell(ws_cf.cell(10, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note=SRC_CF if col == 5 else (SRC_CF_Q3 if col == 13 else None))
    for col in range(6, 12):
        cl, pl = get_column_letter(col), get_column_letter(col - 1)
        fstr = (f"=-('Balance Sheet'!{cl}13-'Balance Sheet'!{pl}13)"
                f"-('Balance Sheet'!{cl}14-'Balance Sheet'!{pl}14)"
                f"+('Balance Sheet'!{cl}35-'Balance Sheet'!{pl}35)"
                f"+('Balance Sheet'!{cl}40-'Balance Sheet'!{pl}40)")
        style_cell(ws_cf.cell(10, col, fstr), font=F_LINK, fmt=FMT_NUM)

    add_sum_row(ws_cf, 11, "Net Cash Flows from Operating Activities (CFO)", "=SUM({c}6:{c}10)", fill=FILL_MBLUE)

    # Investing Activities (Rows 13-17)
    set_sec(ws_cf, 13, 13, "2. CASH FLOWS FROM INVESTING ACTIVITIES (DKK MILLIONS)")

    # Row 14: Purchase of Intangible Assets (negative)
    ws_cf.cell(14, 1, "Purchase of Intangible Assets (BD / Licensing / Akero in FY25)").font = F_FORM
    ws_cf.cell(14, 2, "DKKM").font = F_NOTE; ws_cf.cell(14, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, -13090), (4, -4145), (5, -29973), (13, -1306)]:
        style_cell(ws_cf.cell(14, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="FY25 includes Akero Therapeutics USD 4.7B asset acquisition." if col == 5 else None)
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_cf.cell(14, col, f"=-'Balance Sheet'!{cl}61"), font=F_LINK, fmt=FMT_NUM)

    # Row 15: Purchase of PP&E (CapEx, negative)
    ws_cf.cell(15, 1, "Purchase of Property, Plant and Equipment (CapEx)").font = F_FORM
    ws_cf.cell(15, 2, "DKKM").font = F_NOTE; ws_cf.cell(15, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, -25806), (4, -47164), (5, -60140), (13, -37213)]:
        style_cell(ws_cf.cell(15, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="FY25 peak DKK 60.1B; Q326 guidance ~DKK 50B for FY26E." if col == 5 else None)
    r_cap_d = DRV_ROW["capex_pct"]
    for j in range(6):
        col = 6 + j; cl = get_column_letter(col); sc_cl = get_column_letter(4 + j)
        style_cell(ws_cf.cell(15, col, f"=-'Revenue Model'!{cl}30*Scenarios!{sc_cl}{r_cap_d}"), font=F_LINK, fmt=FMT_NUM)

    # Row 16: Acquisitions & Net Marketable Securities / Other Investing
    # Check FY23: CFI=-43,892 -> -13,090 - 25,806 = -38,896 -> Other = -4,996
    # Check FY24: CFI=-128,895 -> -4,145 - 47,164 = -51,309 -> Other = -77,586 (Catalent -82,163 + Mkt Sec net +5,363 -786)
    # Check FY25: CFI=-79,158 -> -29,973 - 60,140 = -90,113 -> Other = +10,955 (Mkt Sec net +10,146 + Catalent settlement +1,004 - 195)
    # Check 9M26: CFI=-39,576 -> -1,306 - 37,213 = -38,519 -> Other = -1,057 (Mkt Sec -1,701 + Int Recd +636 + other +8)
    ws_cf.cell(16, 1, "Business Acquisitions, Marketable Securities & Other Investing").font = F_FORM
    ws_cf.cell(16, 2, "DKKM").font = F_NOTE; ws_cf.cell(16, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, -4996), (4, -77586), (5, 10955), (6, 0), (7, 0), (8, 0), (9, 0), (10, 0), (11, 0), (13, -1057)]:
        style_cell(ws_cf.cell(16, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="FY24 includes DKK 82.2B Catalent 3-site fill-finish acquisition." if col == 4 else None)

    add_sum_row(ws_cf, 17, "Net Cash Flows from Investing Activities (CFI)", "=SUM({c}14:{c}16)", fill=FILL_LBLUE)

    # Financing Activities (Rows 19-23)
    set_sec(ws_cf, 19, 13, "3. CASH FLOWS FROM FINANCING ACTIVITIES (DKK MILLIONS)")

    # Row 20: Purchase of Treasury Shares (Buybacks, negative)
    ws_cf.cell(20, 1, "Purchase of Treasury Shares (Share Repurchases)").font = F_FORM
    ws_cf.cell(20, 2, "DKKM").font = F_NOTE; ws_cf.cell(20, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, -29924), (4, -20181), (5, -1388), (13, -10002)]:
        style_cell(ws_cf.cell(20, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for j in range(6):
        col = 6 + j; sc_cl = get_column_letter(4 + j)
        style_cell(ws_cf.cell(20, col, f"=-Scenarios!{sc_cl}{r_bb_d}"), font=F_LINK, fmt=FMT_NUM)

    # Row 21: Dividends Paid (negative)
    ws_cf.cell(21, 1, "Dividends Paid to Shareholders").font = F_FORM
    ws_cf.cell(21, 2, "DKKM").font = F_NOTE; ws_cf.cell(21, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, -31767), (4, -44140), (5, -51763), (13, -51896)]:
        style_cell(ws_cf.cell(21, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_cf.cell(21, col, f"=-'Income Statement'!{cl}45*'Income Statement'!{cl}25"), font=F_LINK, fmt=FMT_NUM)

    # Row 22: Net Borrowings / (Repayments) & Financing Interest (Hist reconciled; Forecast = BS Row 62)
    # Check FY23: CFF=-63,158 -> -29,924 - 31,767 = -61,691 -> Debt = -1,467
    # Check FY24: CFF=+8,735 -> -20,181 - 44,140 = -64,321 -> Debt = +73,056 (= 79,391 - 6,335)
    # Check FY25: CFF=-28,408 -> -1,388 - 51,763 = -53,151 -> Debt = +24,743 (= 103,931 - 79,188)
    # Check 9M26: CFF=-63,587 -> -10,002 - 51,896 = -61,898 -> Debt & Int Paid = -1,689 (= 35,284 - 33,720 - 3,253)
    ws_cf.cell(22, 1, "Net Proceeds / (Repayment) of Borrowings & Leases").font = F_FORM
    ws_cf.cell(22, 2, "DKKM").font = F_NOTE; ws_cf.cell(22, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, -1467), (4, 73056), (5, 24743), (13, -1689)]:
        style_cell(ws_cf.cell(22, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)
    for col in range(6, 12):
        cl = get_column_letter(col)
        style_cell(ws_cf.cell(22, col, f"='Balance Sheet'!{cl}62"), font=F_LINK, fmt=FMT_NUM)

    add_sum_row(ws_cf, 23, "Net Cash Flows from Financing Activities (CFF)", "=SUM({c}20:{c}22)", fill=FILL_LBLUE)

    # Row 24: FX on Cash
    ws_cf.cell(24, 1, "Exchange Gains / (Losses) on Cash and Cash Equivalents").font = F_FORM
    ws_cf.cell(24, 2, "DKKM").font = F_NOTE; ws_cf.cell(24, 2).alignment = Alignment(horizontal="center")
    for col, val in [(3, -119), (4, 455), (5, -727), (6, 0), (7, 0), (8, 0), (9, 0), (10, 0), (11, 0), (13, -143)]:
        style_cell(ws_cf.cell(24, col, val), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM)

    add_sum_row(ws_cf, 25, "Net Change in Cash and Cash Equivalents", "={c}11+{c}17+{c}23+{c}24", fill=FILL_LBLUE)

    # Row 26: Beginning Cash
    ws_cf.cell(26, 1, "Cash and Cash Equivalents — Beginning of Period").font = F_FORM
    ws_cf.cell(26, 2, "DKKM").font = F_NOTE; ws_cf.cell(26, 2).alignment = Alignment(horizontal="center")
    style_cell(ws_cf.cell(26, 3, 12653), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="FY2022 ending cash per FY2025 20-F Cash Flow Statement p. 84.")
    for col in range(4, 12):
        pl = get_column_letter(col - 1)
        style_cell(ws_cf.cell(26, col, f"={pl}27"), font=F_FORM, fmt=FMT_NUM)
    style_cell(ws_cf.cell(26, 13, 26464), font=F_INPUT, fill=FILL_GREY, fmt=FMT_NUM, note="FY2025 ending cash = 9M 2026 beginning cash.")

    add_sum_row(ws_cf, 27, "CASH AND CASH EQUIVALENTS — END OF PERIOD", "={c}26+{c}25", fill=FILL_MBLUE, border=B_TOTAL)

    # Section 4: Free Cash Flow & Capital Returns Memo (Rows 29-33)
    set_sec(ws_cf, 29, 13, "4. FREE CASH FLOW & SHAREHOLDER CAPITAL RETURNS MEMO")
    add_sum_row(ws_cf, 30, "Free Cash Flow (CFO - PP&E CapEx; Matches Novo 2026 Definition)", "={c}11+{c}15", fill=FILL_MBLUE)
    add_sum_row(ws_cf, 31, "  FCF Margin (% of Underlying Net Sales)", "=IFERROR({c}30/'Revenue Model'!{c}30,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)
    add_sum_row(ws_cf, 32, "  FCF Conversion (% of Adjusted Net Profit)", "=IFERROR({c}30/'Income Statement'!{c}43,0)", bold=False, fill=FILL_WHITE, border=B_DATA, fmt=FMT_PCT)
    add_sum_row(ws_cf, 33, "Total Cash Returned to Shareholders (Dividends + Buybacks)", "=-({c}20+{c}21)", bold=True, fill=FILL_LBLUE)

    # =========================================================================
    # TAB 6: WACC (DKK NOMINAL GROSS-CAPITALIZATION WACC — OUTPUT AT WACC!C30!)
    # =========================================================================
    set_banner(
        ws_wacc, 6,
        "NOVO NORDISK A/S — WEIGHTED AVERAGE COST OF CAPITAL (DKK NOMINAL GROSS-CAP WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Currency-Matched DKK WACC | Gross-Cap Weights: E + D + P = 100.0% (NCI = 0)"
    )
    set_col_headers(ws_wacc, 4, ["WACC Component", "Unit", "Value", "Source / Methodology Notes", "", ""])
    ws_wacc.merge_cells("D4:F4")

    set_sec(ws_wacc, 5, 6, "1. COST OF EQUITY (CAPM — DKK NOMINAL)")
    wacc_eq = [
        (6,  "Risk-Free Rate (Rf — Danish 10-Year Government Bond Yield)", "%", 0.0307, FMT_PCT2, True, "Source: Danmarks Nationalbank / TradingEconomics Danish 10Y Government Bond yield (3.07% as of Nov 27/30, 2026)."),
        (7,  "Blume-Adjusted Equity Beta (2/3 Raw + 1/3 x 1.0)", "x", 0.95, FMT_DEC2, True, "[ASSUMPTION] Blended Blume-adjusted beta (between 5Y monthly Blume 0.77 and 2Y weekly Blume 1.10 vs ^GSPC), reflecting GLP-1 policy volatility."),
        (8,  "Equity Risk Premium (ERP — Denmark AAA Sovereign Market)", "%", 0.0525, FMT_PCT2, True, "Source: Damodaran developed-market ERP (5.25% Denmark AAA sovereign, 0.00% country risk premium)."),
        (9,  "Cost of Equity (Ke = Rf + Beta x ERP)", "%", "=C6+C7*C8", FMT_PCT2, False, "CAPM Cost of Equity in DKK nominal terms."),
    ]
    for r, lbl, unit, val, fmt, is_inp, note in wacc_eq:
        ws_wacc.cell(r, 1, lbl).font = F_FORM_B if r == 9 else F_FORM
        ws_wacc.cell(r, 2, unit).font = F_NOTE; ws_wacc.cell(r, 2).alignment = Alignment(horizontal="center")
        style_cell(ws_wacc.cell(r, 3, val), font=F_INPUT if is_inp else F_FORM_B, fill=FILL_GREY if is_inp else FILL_LBLUE, fmt=fmt, border=B_SUB if r == 9 else B_DATA, note=note if is_inp else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        ws_wacc.cell(r, 4, note).font = F_NOTE

    set_sec(ws_wacc, 11, 6, "2. COST OF DEBT & PREFERRED STOCK (AFTER-TAX)")
    wacc_dt = [
        (12, "Pre-Tax Cost of Debt (Kd — Eurobond/DKK Marginal Yield)", "%", 0.0345, FMT_PCT2, True, "Source: FY2025 Form 20-F Note 4.6 Eurobond schedule (EUR 16.3B outstanding, 10Y 2035-37 tranches at 3.375%-3.625%, hedged to DKK)."),
        (13, "Marginal Corporate Tax Rate (Denmark Statutory)", "%", 0.2200, FMT_PCT2, True, "Source: Danish statutory corporate tax rate (22.0%; matches Q3 2026 guidance 21%-23%)."),
        (14, "After-Tax Cost of Debt (Kd x (1 - Tax Rate))", "%", "=C12*(1-C13)", FMT_PCT2, False, "Tax-effected cost of debt in DKK."),
        (15, "Cost of Preferred Stock (Kp — Non-Tax-Deductible)", "%", 0.0000, FMT_PCT2, True, "Source: Q3 2026 Balance Sheet (Preferred Stock = DKK 0M)."),
    ]
    for r, lbl, unit, val, fmt, is_inp, note in wacc_dt:
        ws_wacc.cell(r, 1, lbl).font = F_FORM_B if r == 14 else F_FORM
        ws_wacc.cell(r, 2, unit).font = F_NOTE; ws_wacc.cell(r, 2).alignment = Alignment(horizontal="center")
        style_cell(ws_wacc.cell(r, 3, val), font=F_INPUT if is_inp else F_FORM_B, fill=FILL_GREY if is_inp else FILL_LBLUE, fmt=fmt, border=B_SUB if r == 14 else B_DATA, note=note if is_inp else None)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        ws_wacc.cell(r, 4, note).font = F_NOTE

    set_sec(ws_wacc, 17, 6, "3. GROSS CAPITAL STRUCTURE WEIGHTS (E + D + P = 100.0%; NEVER NET DEBT)")
    wacc_cap = [
        (18, "Diluted Equity Market Capitalization (E)", "DKKM", "=DCF!C12", FMT_NUM, F_LINK, "Linked live from DCF!C12 (Current NVO Price $41.07 x 6.8126 DKK/USD x 4,413.95M TSM Diluted Shares)."),
        (19, "Total Gross Debt (D — Current + Non-Current Borrowings)", "DKKM", "=DCF!C13", FMT_NUM, F_LINK, "Linked live from DCF!C13 (Q3 2026A Total IFRS Borrowings DKK 134,480M incl. DKK 8,403M IFRS 16 leases)."),
        (20, "Preferred Stock (P)", "DKKM", "=DCF!C14", FMT_NUM, F_LINK, "Linked live from DCF!C14 (DKK 0M per Q3 2026 Balance Sheet)."),
        (21, "Total Gross Capitalization (E + D + P)", "DKKM", "=SUM(C18:C20)", FMT_NUM, F_FORM_B, "Gross capitalization denominator (NCI = DKK 0M; excluded from parent WACC)."),
        (22, "Equity Weight (E / Total Cap)", "%", "=C18/C21", FMT_PCT2, F_FORM, "Bounded 0%-100%."),
        (23, "Debt Weight (D / Total Cap)", "%", "=C19/C21", FMT_PCT2, F_FORM, "Bounded 0%-100%."),
        (24, "Preferred Weight (P / Total Cap)", "%", "=C20/C21", FMT_PCT2, F_FORM, "Bounded 0%-100%."),
        (25, "Capital Structure Weight Sum Check (= 100.00%)", "%", "=SUM(C22:C24)", FMT_PCT2, F_FORM_B, "Must equal exactly 100.00%."),
    ]
    for r, lbl, unit, val, fmt, fnt, note in wacc_cap:
        ws_wacc.cell(r, 1, lbl).font = F_FORM_B if r in (21, 25) else F_FORM
        ws_wacc.cell(r, 2, unit).font = F_NOTE; ws_wacc.cell(r, 2).alignment = Alignment(horizontal="center")
        style_cell(ws_wacc.cell(r, 3, val), font=fnt, fill=FILL_LBLUE if r in (21, 25) else FILL_WHITE, fmt=fmt, border=B_SUB if r in (21, 25) else B_DATA)
        ws_wacc.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        ws_wacc.cell(r, 4, note).font = F_NOTE

    set_sec(ws_wacc, 27, 6, "4. WEIGHTED AVERAGE COST OF CAPITAL (DKK NOMINAL)")
    ws_wacc.cell(28, 1, "Weighted Cost of Equity (We x Ke)").font = F_FORM
    ws_wacc.cell(28, 2, "%").alignment = Alignment(horizontal="center")
    style_cell(ws_wacc.cell(28, 3, "=C22*C9"), font=F_FORM, fmt=FMT_PCT2)
    ws_wacc.cell(29, 1, "Weighted After-Tax Cost of Debt + Preferred").font = F_FORM
    ws_wacc.cell(29, 2, "%").alignment = Alignment(horizontal="center")
    style_cell(ws_wacc.cell(29, 3, "=C23*C14+C24*C15"), font=F_FORM, fmt=FMT_PCT2)

    ws_wacc.cell(30, 1, "Weighted Average Cost of Capital (WACC)").font = F_FORM_B
    ws_wacc.cell(30, 2, "%").alignment = Alignment(horizontal="center")
    style_cell(ws_wacc.cell(30, 3, "=C28+C29"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_PCT2, border=B_TOTAL)
    ws_wacc.merge_cells("D30:F30")
    ws_wacc.cell(30, 4, "Primary DKK nominal discount rate linked live into DCF!C21 (named DCF_WACC).").font = F_FORM_B

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (LIVE CROSS-SHEET 5Y FY2027E-FY2031E UFCF + SENSITIVITIES)
    # =========================================================================
    set_banner(
        ws_dcf, 9,
        "NOVO NORDISK A/S (NYSE: NVO / CPH: NOVO-B.CO) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | DKK Millions | 5Y Forward Horizon (FY2027E-FY2031E) | Mid-Year UFCF & Perp TV (t-0.5); EOY Exit TV (N=5.0) | SBC Strictly Expensed"
    )

    # Row 4: Scenario link & Valuation As-Of Date
    ws_dcf.cell(4, 1, "Active Scenario (Linked to Scenarios!Case)").font = F_FORM_B
    style_cell(ws_dcf.cell(4, 2, "=Scenarios!B5"), font=F_LINK_B, fill=FILL_MBLUE, fmt="0", border=B_BOX, align="center")
    style_cell(ws_dcf.cell(4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")'), font=F_FORM_B, fill=FILL_MBLUE, border=B_BOX, align="center")
    ws_dcf.cell(4, 4, "Market Close Date:").font = F_FORM_B; ws_dcf.cell(4, 4).alignment = Alignment(horizontal="right")
    style_cell(ws_dcf.cell(4, 5, "2026-11-27"), font=F_INPUT_B, fill=FILL_GREY, border=B_BOX, align="center", note="Market close valuation date (Friday, 2026-11-27; Report Date 2026-11-30).")
    ws_dcf.cell(4, 6, "Reporting Currency: DKKM").font = F_NOTE
    ws_dcf.merge_cells("F4:I4")

    # Section 1: Market Data, TSM Diluted Shares & Equity Bridge Inputs (Rows 6..23)
    set_sec(ws_dcf, 6, 9, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE-TO-EQUITY BRIDGE INPUTS (AS OF 2026-11-27 / Q3 2026A)")
    set_col_headers(ws_dcf, 7, ["Market & Bridge Input", "Unit", "Value", "Source / Notes", "", "TSM Diluted Share Build", "Unit", "Value", "Source"])
    ws_dcf.merge_cells("D7:E7")

    # Left side (Cols A-E): Market & EV Bridge
    dcf_left = [
        (8,  "Current Share Price (NYSE: NVO, 1:1 USD ADR)", "USD/sh", 41.07, FMT_USD, True, "yfinance close 2026-11-27 (52W: $35.12 - $64.16; 5Y High: $148.15)."),
        (9,  "Spot FX Rate (DKK per 1 USD — DKK=X)", "DKK/USD", 6.8126, "0.0000", True, "yfinance spot close 2026-11-27 (DKK=X / USDDKK=X = 6.8126)."),
        (10, "Implied Home Share Price (DKK Parity; CPH Close 280.60)", "DKK/sh", "=C8*C9", FMT_DKK, False, "NVO USD ADR x Spot FX (vs CPH: NOVO-B.CO close DKK 280.60, 0.29% parity diff)."),
        (11, "Fully Diluted Shares Outstanding (TSM)", "M sh", "=H11", FMT_DEC2, False, "Basic A+B shares (4,409.25M) + Unvested RSUs (4.70M) + ITM Options (0.00M)."),
        (12, "Current Diluted Market Capitalization (DKK)", "DKKM", "=C10*C11", FMT_NUM, False, "USD Market Cap = $181.3B (= $41.07 x 4,413.95M)."),
        (13, "Plus: Total Gross Borrowings (Q3 2026A, incl. IFRS 16 Leases)", "DKKM", "='Balance Sheet'!M48", FMT_NUM, False, "Q3 2026 6-K App. 3: NC 117,742M + Curr 16,738M = 134,480M (incl. 8,403M leases)."),
        (14, "Plus: Preferred Stock (Q3 2026A)", "DKKM", 0, FMT_NUM, True, "Q3 2026 6-K App. 3: DKK 0M."),
        (15, "Plus: Non-Controlling Interest (Q3 2026A)", "DKKM", 0, FMT_NUM, True, "Q3 2026 6-K App. 3: DKK 0M (100% attributable to parent shareholders)."),
        (16, "Less: Cash & Marketable Securities (Q3 2026A)", "DKKM", "='Balance Sheet'!M49", FMT_NUM, False, "Q3 2026 6-K App. 3: Cash at bank 44,151M + Marketable securities 2,201M = 46,352M."),
        (17, "Less: Investments in Associated Companies (Q3 2026A)", "DKKM", "='Balance Sheet'!M9", FMT_NUM, False, "Q3 2026 6-K App. 3: Equity-method associates DKK 219M."),
        (18, "Current Enterprise Value (EV, DKK)", "DKKM", "=C12+C13+C14+C15-C16-C17", FMT_NUM, False, "Full institutional EV = MCap + Gross Debt + Pref + NCI - Cash - Equity Investments."),
        (19, "Current Net Debt (Excl. Equity Investments, DKK)", "DKKM", "=C13+C14+C15-C16", FMT_NUM, False, "IFRS Net Debt incl. leases = DKK 88,128M (Excl. leases = DKK 79,725M per Q3 6-K App. 7)."),
        (20, "CPH: NOVO-B.CO Actual Close (2026-11-27 Reference)", "DKK/sh", 280.60, FMT_DKK, True, "yfinance close 2026-11-27 (52W: DKK 224.25 - DKK 409.95)."),
        (21, "Discount Rate — DKK Nominal WACC (Linked to WACC!C30)", "%", "=WACC!C30", FMT_PCT2, False, "Single source of WACC from WACC!C30 (gross-cap DKK WACC)."),
        (22, "ADR-to-Ordinary Share Ratio (NYSE: NVO : NOVO-B.CO)", "x", 1.0, FMT_DEC1, True, "1 NYSE: NVO ADR = 1 Class B ordinary share (DKK 0.10 nominal)."),
    ]
    for r, lbl, unit, val, fmt, is_inp, note in dcf_left:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (12, 18, 21) else F_FORM
        ws_dcf.cell(r, 2, unit).font = F_NOTE; ws_dcf.cell(r, 2).alignment = Alignment(horizontal="center")
        fnt = F_INPUT if is_inp else (F_LINK_B if r == 21 else (F_LINK if isinstance(val, str) and "!" in val else (F_FORM_B if r in (12, 18) else F_FORM)))
        fl = FILL_GREY if is_inp else (FILL_MBLUE if r in (18, 21) else (FILL_LBLUE if r == 12 else FILL_WHITE))
        style_cell(ws_dcf.cell(r, 3, val), font=fnt, fill=fl, fmt=fmt, border=B_SUB if r in (12, 18, 21) else B_DATA, note=note if is_inp else None)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        ws_dcf.cell(r, 4, note).font = F_NOTE

    # Right side (Cols F-I): TSM Diluted Share Build
    tsm_right = [
        (8,  "Basic Common Shares Outstanding (A+B, Nov 2, 2026)", "M sh", 4409.25, FMT_DEC2, True, "Q326 6-K p.13: 4,465.00M issued - 55.755M treasury."),
        (9,  "Unvested Restricted Stock Units (RSUs — $0 Strike)", "M sh", 4.70, FMT_DEC2, True, "FY25 20-F Note 4.1/5.1 & Q326 RSU plans (100% dilutive)."),
        (10, "Net Dilutive Stock Options (TSM; 0 Options Issued)", "M sh", 0.00, FMT_DEC2, True, "FY25 20-F Note 5.1: Zero stock options / convertibles."),
        (11, "Total Fully Diluted Shares Outstanding (TSM)", "M sh", "=SUM(H8:H10)", FMT_DEC2, False, "Basic + Unvested RSUs + ITM Options TSM."),
        (12, "52-Week Low (NYSE: NVO, USD)", "USD/sh", 35.12, FMT_USD, True, "yfinance 52W OHLCV ending 2026-11-27."),
        (13, "52-Week High (NYSE: NVO, USD)", "USD/sh", 64.16, FMT_USD, True, "yfinance 52W OHLCV ending 2026-11-27."),
        (14, "52-Week Low (CPH: NOVO-B.CO, DKK)", "DKK/sh", 224.25, FMT_DKK, True, "yfinance 52W OHLCV ending 2026-11-27."),
        (15, "52-Week High (CPH: NOVO-B.CO, DKK)", "DKK/sh", 409.95, FMT_DKK, True, "yfinance 52W OHLCV ending 2026-11-27."),
        (16, "Active Case Perpetuity g (Linked to Scenarios!C93)", "%", "=Scenarios!C93", FMT_PCT2, False, "Linked to Scenarios!C93 (Case-driven)."),
        (17, "Active Terminal Exit EV/EBITDA Multiple (FY31E)", "x", "=Scenarios!C94", FMT_MULT, False, "Linked to Scenarios!C94 (Case-driven)."),
        (18, "Current EV / FY2027E Core EBITDA", "x", "=C18/C29", FMT_MULT, False, "Current EV vs Year 1 forward EBITDA."),
        (19, "Current Price / FY2027E Adjusted Diluted EPS", "x", "=C10/'Income Statement'!G44", FMT_MULT, False, "Current parity price vs FY27E Adj EPS."),
    ]
    for r, lbl, unit, val, fmt, is_inp, note in tsm_right:
        ws_dcf.cell(r, 6, lbl).font = F_FORM_B if r == 11 else F_FORM
        ws_dcf.cell(r, 7, unit).font = F_NOTE; ws_dcf.cell(r, 7).alignment = Alignment(horizontal="center")
        fnt = F_INPUT if is_inp else (F_LINK if isinstance(val, str) and "!" in val else (F_FORM_B if r == 11 else F_FORM))
        style_cell(ws_dcf.cell(r, 8, val), font=fnt, fill=FILL_GREY if is_inp else (FILL_LBLUE if r == 11 else FILL_WHITE), fmt=fmt, border=B_SUB if r == 11 else B_DATA, note=note if is_inp else None)
        ws_dcf.cell(r, 9, note).font = F_NOTE

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projection (FY2027E - FY2031E)
    # Columns C:G = FY2027E, FY2028E, FY2029E, FY2030E, FY2031E (linking to IS/CF cols G:K!)
    set_sec(ws_dcf, 24, 9, "2. 5-YEAR EXPLICIT UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (FY2027E–FY2031E, DKKM — SBC EXPENSED)")
    set_col_headers(ws_dcf, 25, ["UFCF Line Item", "Unit", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y Total / CAGR", "Source Link"])

    # Exact Row Map on DCF Section 2:
    # 26: Net Sales (IFRS / Underlying) [IS G6:K6]
    # 27: Operating Profit (IFRS EBIT — SBC Strictly Expensed) [IS G15:K15]
    # 28:   EBIT Margin %
    # 29: Core EBITDA (= EBIT + Recurring D&A; SBC Expensed) [IS G37:K37]
    # 30: Effective Cash Tax Rate % [IS G22:K22]
    # 31: Less: Cash Taxes on EBIT (= EBIT x Tax Rate)
    # 32: Net Operating Profit After Tax (NOPAT)
    # 33: Plus: Depreciation & Amortisation [IS G32:K32]
    # 34: Less: Capital Expenditures (PP&E CapEx, shown negative) [CF G15:K15]
    # 35: Less: Recurring Intangible / BD Additions (shown negative) [CF G14:K14]
    # 36: Plus / (Less): Change in Net Working Capital [CF G10:K10]
    # 37: UNLEVERED FREE CASH FLOW (UFCF)
    # 38:   UFCF Margin %
    # 39: Discount Period (Mid-Year Convention: 0.5, 1.5, 2.5, 3.5, 4.5)
    # 40: Discount Factor (= 1 / (1 + WACC)^Period)
    # 41: Present Value of Explicit UFCF

    ufcf_specs = [
        (26, "Net Sales (Linked from Income Statement)", "DKKM", FMT_NUM, "='Income Statement'!{sc}6", F_LINK, "=(G26/C26)^(1/4)-1", FMT_PCT, "IS Row 6"),
        (27, "Operating Profit (IFRS EBIT — SBC Expensed)", "DKKM", FMT_NUM, "='Income Statement'!{sc}15", F_LINK_B, "=(G27/C27)^(1/4)-1", FMT_PCT, "IS Row 15"),
        (28, "  EBIT Margin %", "%", FMT_PCT, "=IFERROR({c}27/{c}26,0)", F_FORM_I, "=AVERAGE(C28:G28)", FMT_PCT, "Derived"),
        (29, "EBITDA (EBIT + D&A; SBC Expensed)", "DKKM", FMT_NUM, "='Income Statement'!{sc}37", F_LINK, "=(G29/C29)^(1/4)-1", FMT_PCT, "IS Row 37"),
        (30, "Effective Cash Tax Rate %", "%", FMT_PCT, "='Income Statement'!{sc}22", F_LINK, "=AVERAGE(C30:G30)", FMT_PCT, "IS Row 22"),
        (31, "Less: Cash Taxes on EBIT", "DKKM", FMT_NUM, "=-MAX(0,{c}27*{c}30)", F_FORM, "=SUM(C31:G31)", FMT_NUM, "Derived"),
        (32, "Net Operating Profit After Tax (NOPAT)", "DKKM", FMT_NUM, "={c}27+{c}31", F_FORM_B, "=SUM(C32:G32)", FMT_NUM, "EBIT - Tax"),
        (33, "Plus: Depreciation & Amortisation", "DKKM", FMT_NUM, "='Income Statement'!{sc}32", F_LINK, "=SUM(C33:G33)", FMT_NUM, "IS Row 32"),
        (34, "Less: Capital Expenditures (PP&E CapEx)", "DKKM", FMT_NUM, "='Cash Flow Statement'!{sc}15", F_LINK, "=SUM(C34:G34)", FMT_NUM, "CF Row 15"),
        (35, "Less: Recurring Intangible / BD Additions", "DKKM", FMT_NUM, "='Cash Flow Statement'!{sc}14", F_LINK, "=SUM(C35:G35)", FMT_NUM, "CF Row 14"),
        (36, "Plus / (Less): Change in Net Working Capital", "DKKM", FMT_NUM, "='Cash Flow Statement'!{sc}10", F_LINK, "=SUM(C36:G36)", FMT_NUM, "CF Row 10"),
        (37, "UNLEVERED FREE CASH FLOW (UFCF)", "DKKM", FMT_NUM, "=SUM({c}32:{c}36)", F_FORM_B, "=SUM(C37:G37)", FMT_NUM, "NOPAT+DA-CapEx-Int+dWC"),
        (38, "  UFCF Margin (% of Sales)", "%", FMT_PCT, "=IFERROR({c}37/{c}26,0)", F_FORM_I, "=AVERAGE(C38:G38)", FMT_PCT, "Derived"),
    ]
    for r, lbl, unit, fmt, ftpl, fnt, tot_f, tot_fmt, src_lbl in ufcf_specs:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (27, 32, 37) else F_FORM
        ws_dcf.cell(r, 2, unit).font = F_NOTE; ws_dcf.cell(r, 2).alignment = Alignment(horizontal="center")
        fl = FILL_MBLUE if r == 37 else (FILL_LBLUE if r == 32 else FILL_WHITE)
        bd = B_TOTAL if r == 37 else (B_SUB if r == 32 else B_DATA)
        for j in range(5):
            col = 3 + j
            cl = get_column_letter(col)
            sc = get_column_letter(7 + j)  # G..K on IS/CF
            style_cell(ws_dcf.cell(r, col, ftpl.format(c=cl, sc=sc)), font=fnt, fill=fl, fmt=fmt, border=bd)
        style_cell(ws_dcf.cell(r, 8, tot_f), font=F_FORM_B if r in (32, 37) else F_FORM, fill=fl, fmt=tot_fmt, border=bd)
        ws_dcf.cell(r, 9, src_lbl).font = F_NOTE

    # Row 39: Mid-Year Discount Periods (0.5, 1.5, 2.5, 3.5, 4.5)
    ws_dcf.cell(39, 1, "Discount Period (Mid-Year Convention: t - 0.5)").font = F_FORM
    ws_dcf.cell(39, 2, "Yrs").font = F_NOTE; ws_dcf.cell(39, 2).alignment = Alignment(horizontal="center")
    for j, p in enumerate([0.5, 1.5, 2.5, 3.5, 4.5]):
        style_cell(ws_dcf.cell(39, 3 + j, p), font=F_INPUT, fill=FILL_GREY, fmt=FMT_DEC1, note="Mid-year discounting convention (t - 0.5)." if j == 0 else None)
    ws_dcf.cell(39, 8, "—").alignment = Alignment(horizontal="center")
    ws_dcf.cell(39, 9, "Mid-Year").font = F_NOTE

    # Row 40: Discount Factor
    ws_dcf.cell(40, 1, "Discount Factor (= 1 / (1 + WACC)^Period)").font = F_FORM
    ws_dcf.cell(40, 2, "x").font = F_NOTE; ws_dcf.cell(40, 2).alignment = Alignment(horizontal="center")
    for j in range(5):
        cl = get_column_letter(3 + j)
        style_cell(ws_dcf.cell(40, 3 + j, f"=1/(1+$C$21)^{cl}39"), font=F_FORM, fmt="0.0000")
    ws_dcf.cell(40, 8, "—").alignment = Alignment(horizontal="center")
    ws_dcf.cell(40, 9, "WACC!C30").font = F_NOTE

    # Row 41: PV of Explicit UFCF
    ws_dcf.cell(41, 1, "Present Value of Explicit UFCF").font = F_FORM_B
    ws_dcf.cell(41, 2, "DKKM").font = F_NOTE; ws_dcf.cell(41, 2).alignment = Alignment(horizontal="center")
    for j in range(5):
        cl = get_column_letter(3 + j)
        style_cell(ws_dcf.cell(41, 3 + j, f"={cl}37*{cl}40"), font=F_FORM_B, fill=FILL_LBLUE, fmt=FMT_NUM, border=B_SUB)
    style_cell(ws_dcf.cell(41, 8, "=SUM(C41:G41)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_NUM, border=B_SUB)
    ws_dcf.cell(41, 9, "Sum PV UFCF").font = F_NOTE

    # Section 3: Terminal Value & Equity Valuation Bridge (Perpetuity Growth & Exit Multiple Side-by-Side!)
    # Rows 43..56: Primary Perpetuity Growth (Cols A-D) & Cross-Check Exit Multiple (Cols F-I)
    set_sec(ws_dcf, 43, 9, "3. TERMINAL VALUE & EQUITY BRIDGE — PERPETUITY GROWTH (PRIMARY) vs. EXIT MULTIPLE (CROSS-CHECK)")
    set_col_headers(ws_dcf, 44, ["A. Perpetuity Growth Method (Mid-Year TV)", "Unit", "Value", "Notes", "", "B. Exit Multiple Method (Strict EOY N=5.0 TV)", "Unit", "Value", "Notes"])
    ws_dcf.cell(44, 5).fill = FILL_WHITE; ws_dcf.cell(44, 5).border = Border()

    perp_rows = [
        (45, "Sum of PV of Explicit UFCFs (FY27E–FY31E)", "DKKM", "=H41", FMT_NUM, F_FORM, "Mid-year discounted FY27E–FY31E UFCFs"),
        (46, "Undiscounted Terminal Value [UFCF5*(1+g)/(WACC-g)]", "DKKM", "=G37*(1+H16)/(C21-H16)", FMT_NUM, F_FORM, "Gordon Growth at active g & WACC"),
        (47, "Present Value of Terminal Value (Mid-Year t=4.5)", "DKKM", "=C46/(1+C21)^G39", FMT_NUM, F_FORM_B, "Consistent mid-year discounting (N-0.5=4.5)"),
        (48, "Implied Enterprise Value (EV)", "DKKM", "=C45+C47", FMT_NUM, F_FORM_B, "PV Explicit UFCF + PV Terminal Value"),
        (49, "  Terminal Value % of Enterprise Value (Diagnostic)", "%", "=C47/C48", FMT_PCT, F_FORM_I, "Disclosed diagnostic (never assumption-tuned)"),
        (50, "Less: Total Gross Borrowings (incl. IFRS 16 Leases)", "DKKM", "=-C13", FMT_NUM, F_FORM, "Q3 2026A Total Borrowings"),
        (51, "Less: Preferred Stock & Non-Controlling Interest", "DKKM", "=-C14-C15", FMT_NUM, F_FORM, "DKK 0M"),
        (52, "Plus: Cash, Marketable Securities & Associates", "DKKM", "=C16+C17", FMT_NUM, F_FORM, "Q3 2026A Cash 44.2B + Mkt Sec 2.2B + Assoc 0.2B"),
        (53, "Implied Equity Value (DKK)", "DKKM", "=C48+C50+C51+C52", FMT_NUM, F_FORM_B, "EV - Gross Debt + Cash & Associates"),
        (54, "Implied Share Price — Home (CPH: NOVO-B.CO, DKK)", "DKK/sh", "=C53/C11", FMT_DKK, F_FORM_B, "Implied Equity Value / 4,413.95M TSM shares"),
        (55, "Implied Share Price — ADR (NYSE: NVO, USD)", "USD/sh", "=C54/C9", FMT_USD, F_FORM_B, "DKK Implied Price / 6.8126 Spot FX (1:1 ADR)"),
        (56, "Implied Upside / (Downside) vs. Current NVO Price", "%", "=C55/C8-1", FMT_PCT, F_FORM_B, "vs. $41.07 close on 2026-11-27"),
    ]
    exit_rows = [
        (45, "Sum of PV of Explicit UFCFs (FY27E–FY31E)", "DKKM", "=H41", FMT_NUM, F_FORM, "Identical explicit UFCF present value"),
        (46, "Undiscounted Exit TV [FY31E EBITDA x Exit Mult]", "DKKM", "=G29*H17", FMT_NUM, F_FORM, "FY31E EBITDA x active exit multiple"),
        (47, "Present Value of Exit TV (Strict EOY t=5.0)", "DKKM", "=H46/(1+C21)^(G39+0.5)", FMT_NUM, F_FORM_B, "Strict EOY (1+WACC)^5.0 (NEVER 4.5!)"),
        (48, "Implied Enterprise Value (Exit Multiple EV)", "DKKM", "=H45+H47", FMT_NUM, F_FORM_B, "PV Explicit UFCF + PV Exit TV"),
        (49, "  Implied Exit EV/EBITDA (Perp Method Cross-Check)", "x", "=C46/G29", FMT_MULT, F_FORM_I, "Perp TV / FY31E EBITDA"),
        (50, "Less: Total Gross Borrowings (incl. IFRS 16 Leases)", "DKKM", "=-C13", FMT_NUM, F_FORM, "Q3 2026A Total Borrowings"),
        (51, "Less: Preferred Stock & Non-Controlling Interest", "DKKM", "=-C14-C15", FMT_NUM, F_FORM, "DKK 0M"),
        (52, "Plus: Cash, Marketable Securities & Associates", "DKKM", "=C16+C17", FMT_NUM, F_FORM, "Q3 2026A Cash + Mkt Sec + Associates"),
        (53, "Implied Equity Value — Exit Method (DKK)", "DKKM", "=H48+H50+H51+H52", FMT_NUM, F_FORM_B, "Exit EV - Gross Debt + Cash & Associates"),
        (54, "Implied Share Price — Home (CPH: NOVO-B.CO, DKK)", "DKK/sh", "=H53/C11", FMT_DKK, F_FORM_B, "Implied Equity Value / 4,413.95M TSM shares"),
        (55, "Implied Share Price — ADR (NYSE: NVO, USD)", "USD/sh", "=H54/C9", FMT_USD, F_FORM_B, "DKK Implied Price / 6.8126 Spot FX (1:1 ADR)"),
        (56, "Implied Upside / (Downside) vs. Current NVO Price", "%", "=H55/C8-1", FMT_PCT, F_FORM_B, "vs. $41.07 close on 2026-11-27"),
    ]
    for r, lbl, unit, val, fmt, fnt, note in perp_rows:
        ws_dcf.cell(r, 1, lbl).font = F_FORM_B if r in (48, 53, 54, 55, 56) else F_FORM
        ws_dcf.cell(r, 2, unit).font = F_NOTE; ws_dcf.cell(r, 2).alignment = Alignment(horizontal="center")
        fl = FILL_MBLUE if r in (54, 55) else (FILL_LBLUE if r in (48, 53, 56) else FILL_WHITE)
        bd = B_TOTAL if r == 55 else (B_SUB if r in (48, 53, 54) else B_DATA)
        style_cell(ws_dcf.cell(r, 3, val), font=fnt, fill=fl, fmt=fmt, border=bd)
        ws_dcf.cell(r, 4, note).font = F_NOTE
    for r, lbl, unit, val, fmt, fnt, note in exit_rows:
        ws_dcf.cell(r, 6, lbl).font = F_FORM_B if r in (48, 53, 54, 55, 56) else F_FORM
        ws_dcf.cell(r, 7, unit).font = F_NOTE; ws_dcf.cell(r, 7).alignment = Alignment(horizontal="center")
        fl = FILL_MBLUE if r in (54, 55) else (FILL_LBLUE if r in (48, 53, 56) else FILL_WHITE)
        bd = B_TOTAL if r == 55 else (B_SUB if r in (48, 53, 54) else B_DATA)
        style_cell(ws_dcf.cell(r, 8, val), font=fnt, fill=fl, fmt=fmt, border=bd)
        ws_dcf.cell(r, 9, note).font = F_NOTE

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$47")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$48")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    add_defined_name(wb, "Val_FXRate", "DCF", "$C$9")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")
    add_defined_name(wb, "Val_ADR_Ratio", "DCF", "$C$22")
    add_defined_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 4: Inline 5x5 Live-Formula Sensitivity Tables (ZERO What-If Data Tables!)
    # Table 1 (Rows 59..66): WACC (+/-50/100 bps) x Terminal Growth g (+/-50/100 bps) -> Implied USD ADR Price
    set_sec(ws_dcf, 58, 9, "4. LIVE-FORMULA 5x5 SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE (NYSE: NVO, USD / 1:1 ADR)")
    ws_dcf.cell(59, 1, "Table 4A: WACC vs. Perpetuity Terminal Growth Rate (g) — Implied NVO ADR Price (USD)").font = F_FORM_B
    ws_dcf.cell(60, 1, "WACC \\ Terminal g").font = F_COLHDR
    ws_dcf.cell(60, 1).fill = FILL_LBLUE; ws_dcf.cell(60, 1).alignment = Alignment(horizontal="center")

    # g axis in C60:G60 centered on H16 (Base 1.75% -> 0.75%, 1.25%, 1.75%, 2.25%, 2.75%)
    g_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    w_offsets = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    ws_dcf.cell(60, 2, "Axis").font = F_COLHDR; ws_dcf.cell(60, 2).fill = FILL_LBLUE; ws_dcf.cell(60, 2).alignment = Alignment(horizontal="center")
    for j, go in enumerate(g_offsets):
        col = 3 + j
        fstr = "=$H$16" if go == 0 else (f"=$H$16{go:+.4f}")
        style_cell(ws_dcf.cell(60, col, fstr), font=F_COLHDR, fill=FILL_MBLUE if go == 0 else FILL_LBLUE, fmt=FMT_PCT2, border=B_HDR, align="center")

    for i, wo in enumerate(w_offsets):
        r = 61 + i
        ws_dcf.cell(r, 1, "Base WACC" if wo == 0 else f"WACC {wo*10000:+.0f} bps").font = F_FORM_B if wo == 0 else F_FORM
        wf = "=$C$21" if wo == 0 else f"=$C$21{wo:+.4f}"
        style_cell(ws_dcf.cell(r, 2, wf), font=F_COLHDR, fill=FILL_MBLUE if wo == 0 else FILL_LBLUE, fmt=FMT_PCT2, border=B_BOX, align="center")
        for j, go in enumerate(g_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            # Full horizon-independent SUMPRODUCT DCF recalculation in every cell!
            f_sens = (
                f'=IF($B{r}<={cl}$60,"NM",'
                f'((SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$37*(1+{cl}$60)/($B{r}-{cl}$60))/((1+$B{r})^$G$39)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)/$C$9)'
            )
            is_center = (wo == 0 and go == 0)
            style_cell(ws_dcf.cell(r, col, f_sens), font=F_FORM_B if is_center else F_FORM,
                       fill=FILL_MBLUE if is_center else FILL_WHITE, fmt=FMT_USD, border=B_BOX)

    # Center check cell
    ws_dcf.cell(63, 8, "Center Cell Check (=0.00):").font = F_FORM_I
    style_cell(ws_dcf.cell(63, 9, "=E63-C55"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_DEC2, border=B_BOX)

    # Table 4B (Rows 68..74): WACC (+/-50/100 bps) x Exit EV/EBITDA Multiple (+/-1.0x/2.0x) -> Implied USD ADR Price
    ws_dcf.cell(67, 1, "Table 4B: WACC vs. Terminal Exit EV/EBITDA Multiple (FY31E) — Implied NVO ADR Price (USD)").font = F_FORM_B
    ws_dcf.cell(68, 1, "WACC \\ Exit Mult").font = F_COLHDR
    ws_dcf.cell(68, 1).fill = FILL_LBLUE; ws_dcf.cell(68, 1).alignment = Alignment(horizontal="center")
    ws_dcf.cell(68, 2, "Axis").font = F_COLHDR; ws_dcf.cell(68, 2).fill = FILL_LBLUE; ws_dcf.cell(68, 2).alignment = Alignment(horizontal="center")
    m_offsets = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, mo in enumerate(m_offsets):
        col = 3 + j
        fstr = "=$H$17" if mo == 0 else f"=$H$17{mo:+.1f}"
        style_cell(ws_dcf.cell(68, col, fstr), font=F_COLHDR, fill=FILL_MBLUE if mo == 0 else FILL_LBLUE, fmt=FMT_MULT, border=B_HDR, align="center")
    for i, wo in enumerate(w_offsets):
        r = 69 + i
        ws_dcf.cell(r, 1, "Base WACC" if wo == 0 else f"WACC {wo*10000:+.0f} bps").font = F_FORM_B if wo == 0 else F_FORM
        wf = "=$C$21" if wo == 0 else f"=$C$21{wo:+.4f}"
        style_cell(ws_dcf.cell(r, 2, wf), font=F_COLHDR, fill=FILL_MBLUE if wo == 0 else FILL_LBLUE, fmt=FMT_PCT2, border=B_BOX, align="center")
        for j, mo in enumerate(m_offsets):
            col = 3 + j
            cl = get_column_letter(col)
            f_sens2 = (
                f'=((SUMPRODUCT($C$37:$G$37,1/((1+$B{r})^$C$39:$G$39))'
                f'+($G$29*{cl}$68)/((1+$B{r})^($G$39+0.5))'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)/$C$9'
            )
            is_center = (wo == 0 and mo == 0)
            style_cell(ws_dcf.cell(r, col, f_sens2), font=F_FORM_B if is_center else F_FORM,
                       fill=FILL_MBLUE if is_center else FILL_WHITE, fmt=FMT_USD, border=B_BOX)
    ws_dcf.cell(71, 8, "Center Cell Check (=0.00):").font = F_FORM_I
    style_cell(ws_dcf.cell(71, 9, "=E71-H55"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_DEC2, border=B_BOX)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (10 GLOBAL BIOPHARMA PEERS, USD MILLIONS)
    # =========================================================================
    set_banner(
        ws_comp, 13,
        "GLOBAL LARGE-CAP BIOPHARMA — COMPARABLE COMPANY ANALYSIS (USD MILLIONS, AS OF 2026-11-27)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | 10 Global Biopharma Peers (LLY, AZN, NVS, RO.SW, JNJ, ABBV, MRK, SNY, GSK, AMGN) | FX: DKK/USD 6.8126, CHF/USD 0.8345"
    )
    set_sec(ws_comp, 4, 13, "1. PEER GROUP OPERATING METRICS & TRADING VALUATION MULTIPLES")
    set_col_headers(ws_comp, 5, [
        "Company (Ticker)", "Share Price\n(USD)", "Market Cap\n($M)", "Enterprise Value\n($M)",
        "LTM Revenue\n($M)", "Rev Growth\n(YoY)", "Gross\nMargin", "LTM EBITDA\n($M)",
        "EBITDA\nMargin", "EV / Rev\n(LTM)", "EV / EBITDA\n(LTM)", "Forward P/E\n(NTM)", "Div\nYield"
    ])

    # Verified 2026-11-27 peer dataset from repo coverage models & SEC filings (all 10 requested peers!)
    PEERS = [
        # (name, price_usd, mcap_m, ev_m, rev_m, rev_g, gm, ebitda_m, fwd_pe, div_y, src)
        ("Eli Lilly and Company (LLY)",       1392.38, 1243667, 1284874, 86462,  0.386, 0.836, 46489, 27.34, 0.005, "2026-11-27 close ($1,392.38); LLY Q3 2026 10-Q & FY25 10-K."),
        ("AstraZeneca PLC (ADR) (AZN)",        183.69,  283756,  311148, 62384,  0.067, 0.818, 21280, 16.17, 0.017, "2026-11-27 close ($183.69); AZN Q3 2026 6-K & FY25 20-F."),
        ("Novartis AG (ADR) (NVS)",            154.08,  292385,  330032, 55379,  0.021, 0.776, 23131, 16.96, 0.030, "2026-11-27 close ($154.08); NVS Q3 2026 6-K & FY25 20-F."),
        ("Roche Holding AG (RO.SW, USD eq.)",  494.67,  395089,  427204, 75445, -0.012, 0.742, 28717, 18.74, 0.024, "2026-11-27 close (CHF 412.80 / 0.8345 = $494.67); RO.SW filings."),
        ("Johnson & Johnson (JNJ)",            275.51,  661592,  690661, 99335,  0.059, 0.678, 34502, 23.67, 0.019, "2026-11-27 close ($275.51); JNJ Q3 2026 10-Q & FY25 10-K."),
        ("AbbVie Inc. (ABBV)",                 291.88,  519421,  586520, 66014,  0.103, 0.737, 31851, 17.90, 0.024, "2026-11-27 close ($291.88); ABBV Q3 2026 10-Q & FY25 10-K."),
        ("Merck & Co., Inc. (MRK)",            141.32,  350163,  392695, 67378,  0.047, 0.752, 29492, 15.84, 0.025, "2026-11-27 close ($141.32); MRK Q3 2026 10-Q & FY25 10-K."),
        ("Sanofi (ADR) (SNY)",                  53.34,  128585,  142257, 50982,  0.157, 0.743, 14773,  9.82, 0.045, "2026-11-27 close ($53.34); SNY FY25 20-F & 2026 6-K."),
        ("GSK plc (ADR) (GSK)",                 50.95,  102253,  122577, 33543,  0.040, 0.738, 11492, 10.23, 0.036, "2026-11-27 close ($50.95); GSK FY25 20-F & 2026 6-K."),
        ("Amgen Inc. (AMGN)",                  474.08,  260219,  301036, 38903,  0.072, 0.709, 17850, 21.85, 0.021, "2026-11-27 close ($474.08); AMGN Q3 2026 10-Q & FY25 10-K."),
    ]
    for idx, (nm, px, mc, ev, rev, rg, gm, ebitda, fpe, dy, src) in enumerate(PEERS):
        r = 6 + idx
        ws_comp.cell(r, 1, nm).font = F_FORM
        style_cell(ws_comp.cell(r, 2, px), font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD, note=src)
        style_cell(ws_comp.cell(r, 3, mc), font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD_M)
        style_cell(ws_comp.cell(r, 4, ev), font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD_M)
        style_cell(ws_comp.cell(r, 5, rev), font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD_M)
        style_cell(ws_comp.cell(r, 6, rg), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT)
        style_cell(ws_comp.cell(r, 7, gm), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT)
        style_cell(ws_comp.cell(r, 8, ebitda), font=F_INPUT, fill=FILL_GREY, fmt=FMT_USD_M)
        # Live formulas for EBITDA Margin, EV/Rev, EV/EBITDA!
        style_cell(ws_comp.cell(r, 9, f'=IF(E{r}<=0,"NM",IFERROR(H{r}/E{r},"NM"))'), font=F_FORM, fmt=FMT_PCT)
        style_cell(ws_comp.cell(r, 10, f'=IF(E{r}<=0,"NM",IFERROR(D{r}/E{r},"NM"))'), font=F_FORM, fmt=FMT_MULT)
        style_cell(ws_comp.cell(r, 11, f'=IF(H{r}<=0,"NM",IFERROR(D{r}/H{r},"NM"))'), font=F_FORM, fmt=FMT_MULT)
        style_cell(ws_comp.cell(r, 12, fpe), font=F_INPUT, fill=FILL_GREY, fmt=FMT_MULT)
        style_cell(ws_comp.cell(r, 13, dy), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT)

    # Blank row 16 -> Mandatory Statistics Block (Rows 17..21: Max, 75th, Median, 25th, Min)
    stats = [
        (17, "Maximum",         "MAX"),
        (18, "75th Percentile", "Q3"),
        (19, "Median",          "MEDIAN"),
        (20, "25th Percentile", "Q1"),
        (21, "Minimum",         "MIN"),
    ]
    stat_cols = [(6, FMT_PCT), (7, FMT_PCT), (9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT), (13, FMT_PCT)]
    for r, lbl, fn in stats:
        ws_comp.cell(r, 1, lbl).font = F_FORM_B if lbl == "Median" else F_FORM
        for c in range(1, 14):
            ws_comp.cell(r, c).fill = FILL_MBLUE if lbl == "Median" else FILL_GREY
            ws_comp.cell(r, c).border = B_SUB if lbl == "Median" else B_DATA
        for c in [2, 3, 4, 5, 8]:
            ws_comp.cell(r, c, "—").alignment = Alignment(horizontal="center")
        for c, fmt in stat_cols:
            cl = get_column_letter(c)
            if fn == "Q3":
                fstr = f"=QUARTILE({cl}6:{cl}15,3)"
            elif fn == "Q1":
                fstr = f"=QUARTILE({cl}6:{cl}15,1)"
            else:
                fstr = f"={fn}({cl}6:{cl}15)"
            style_cell(ws_comp.cell(r, c, fstr), font=F_FORM_B if lbl == "Median" else F_FORM,
                       fill=FILL_MBLUE if lbl == "Median" else FILL_GREY, fmt=fmt, border=B_SUB if lbl == "Median" else B_DATA)

    # Row 23: Target Row — Novo Nordisk A/S (NYSE: NVO) linked LIVE!
    ws_comp.cell(23, 1, "Novo Nordisk A/S (NYSE: NVO — Target, FY26E Adj / FY27E NTM)").font = F_LINK_B
    nvo_comp = [
        (2, "=DCF!C8", FMT_USD),
        (3, "=DCF!C12/DCF!C9", FMT_USD_M),
        (4, "=DCF!C18/DCF!C9", FMT_USD_M),
        (5, "='Revenue Model'!F30/DCF!C9", FMT_USD_M),
        (6, "='Revenue Model'!F31", FMT_PCT),
        (7, "=('Income Statement'!F9-'Revenue Model'!F32+'Income Statement'!F49)/'Revenue Model'!F30", FMT_PCT),
        (8, "='Income Statement'!F37/DCF!C9", FMT_USD_M),
        (9, "=H23/E23", FMT_PCT),
        (10, "=D23/E23", FMT_MULT),
        (11, "=D23/H23", FMT_MULT),
        (12, "=DCF!C10/'Income Statement'!G44", FMT_MULT),
        (13, "='Income Statement'!F45/DCF!C10", FMT_PCT),
    ]
    for c, fstr, fmt in nvo_comp:
        style_cell(ws_comp.cell(23, c, fstr), font=F_LINK_B if "!" in fstr else F_FORM_B, fill=FILL_MBLUE, fmt=fmt, border=B_TOTAL)

    # Section 2: Implied Valuation for Novo Nordisk from Peer Trading Multiples (Rows 25..31)
    set_sec(ws_comp, 25, 13, "2. IMPLIED VALUATION FOR NOVO NORDISK A/S FROM PEER MULTIPLES (25TH / MEDIAN / 75TH — USD ADR & DKK HOME)")
    set_col_headers(ws_comp, 26, [
        "Implied Comps Valuation Method", "Target Metric\n(FY2027E DKKM / DKK)", "25th Pctile\nMultiple",
        "Median\nMultiple", "75th Pctile\nMultiple", "Implied NVO\n25th (USD)", "Implied NVO\nMedian (USD)",
        "Implied NVO\n75th (USD)", "Implied NOVO-B\nMedian (DKK)", "Methodology / Basis", "", "", ""
    ])
    ws_comp.merge_cells("J26:M26")

    # Row 27: EV / EBITDA (FY27E Core EBITDA = IS!G37)
    ws_comp.cell(27, 1, "EV / EBITDA (Peer Multiples x FY2027E Core EBITDA)").font = F_FORM
    style_cell(ws_comp.cell(27, 2, "='Income Statement'!G37"), font=F_LINK, fmt=FMT_NUM)
    style_cell(ws_comp.cell(27, 3, "=K20"), font=F_FORM, fmt=FMT_MULT)
    style_cell(ws_comp.cell(27, 4, "=K19"), font=F_FORM_B, fmt=FMT_MULT)
    style_cell(ws_comp.cell(27, 5, "=K18"), font=F_FORM, fmt=FMT_MULT)
    # Implied USD price = ((EBITDA_DKK * Mult - GrossDebt + Cash + Assoc) / Shares) / FX
    for col_i, m_col in [(6, "C"), (7, "D"), (8, "E")]:
        f_imp = f"=((($B27*{m_col}27)-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11)/DCF!$C$9"
        style_cell(ws_comp.cell(27, col_i, f_imp), font=F_FORM_B if col_i == 7 else F_FORM, fill=FILL_LBLUE if col_i == 7 else FILL_WHITE, fmt=FMT_USD)
    style_cell(ws_comp.cell(27, 9, "=G27*DCF!$C$9"), font=F_FORM_B, fill=FILL_LBLUE, fmt=FMT_DKK)
    ws_comp.merge_cells("J27:M27")
    ws_comp.cell(27, 10, "Peer EV/EBITDA quartiles applied to FY27E Core EBITDA less IFRS Net Debt + Associates.").font = F_NOTE

    # Row 28: Forward P/E (FY27E Adjusted Diluted EPS = IS!G44)
    ws_comp.cell(28, 1, "Forward P/E (Peer NTM P/E x FY2027E Adjusted Diluted EPS)").font = F_FORM
    style_cell(ws_comp.cell(28, 2, "='Income Statement'!G44"), font=F_LINK, fmt=FMT_DEC2)
    style_cell(ws_comp.cell(28, 3, "=L20"), font=F_FORM, fmt=FMT_MULT)
    style_cell(ws_comp.cell(28, 4, "=L19"), font=F_FORM_B, fmt=FMT_MULT)
    style_cell(ws_comp.cell(28, 5, "=L18"), font=F_FORM, fmt=FMT_MULT)
    for col_i, m_col in [(6, "C"), (7, "D"), (8, "E")]:
        f_imp = f"=($B28*{m_col}28)/DCF!$C$9"
        style_cell(ws_comp.cell(28, col_i, f_imp), font=F_FORM_B if col_i == 7 else F_FORM, fill=FILL_LBLUE if col_i == 7 else FILL_WHITE, fmt=FMT_USD)
    style_cell(ws_comp.cell(28, 9, "=G28*DCF!$C$9"), font=F_FORM_B, fill=FILL_LBLUE, fmt=FMT_DKK)
    ws_comp.merge_cells("J28:M28")
    ws_comp.cell(28, 10, "Peer Forward P/E quartiles applied to FY27E Adjusted Diluted EPS (post-IRA/WAC pricing reset).").font = F_NOTE

    # Row 29: Blended Trading Comps (50% EV/EBITDA + 50% Forward P/E)
    ws_comp.cell(29, 1, "Blended Trading Comps (50% EV/EBITDA + 50% NTM P/E)").font = F_FORM_B
    for c in range(2, 6):
        ws_comp.cell(29, c, "—").alignment = Alignment(horizontal="center")
        ws_comp.cell(29, c).fill = FILL_MBLUE; ws_comp.cell(29, c).border = B_TOTAL
    for c in [6, 7, 8]:
        cl = get_column_letter(c)
        style_cell(ws_comp.cell(29, c, f"=0.5*{cl}27+0.5*{cl}28"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_USD, border=B_TOTAL)
    style_cell(ws_comp.cell(29, 9, "=G29*DCF!$C$9"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_DKK, border=B_TOTAL)
    ws_comp.merge_cells("J29:M29")
    ws_comp.cell(29, 10, "Balanced relative valuation (25% total weight in Valuation Summary; Low=25th, Base=Median, High=75th).").font = F_FORM_B

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (50% DCF PERP / 25% DCF EXIT / 25% COMPS)
    # =========================================================================
    set_banner(
        ws_val, 9,
        "NOVO NORDISK A/S (NYSE: NVO / CPH: NOVO-B.CO) — VALUATION SUMMARY & 12-MONTH TARGET PRICE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Report Date: 2026-11-30 | Market Close: 2026-11-27 | Standardized Rating: Buy (>=+15%) / Hold / Sell (<=-10%)"
    )

    # Headline Rating & Target Box (Rows 4..13)
    set_sec(ws_val, 4, 9, "1. HEADLINE RECOMMENDATION & DUAL-LISTING 12-MONTH TARGET PRICE")
    set_col_headers(ws_val, 5, ["Headline Metric", "NYSE: NVO (USD ADR)", "CPH: NOVO-B.CO (DKK)", "Notes / Basis", "", "", "", "", ""])
    ws_val.merge_cells("D5:I5")

    val_head = [
        (6,  "Investment Rating (Standardized Scale)", '=IF(B10>=0.15,"Buy",IF(B10<=-0.10,"Sell","Hold"))', "=B6", "@", "@", "Buy (>= +15.0%), Hold (-10.0% to +15.0%), Sell (<= -10.0%)."),
        (7,  "Current Share Price (2026-11-27 Close)", "=DCF!C8", "=DCF!C20", FMT_USD, FMT_DKK, "Live yfinance close 2026-11-27 (FX: 6.8126 DKK/USD; 1:1 ADR)."),
        (8,  "Blended 12-Month Target Price (Raw)", "=D20", "=B8*DCF!C9", FMT_USD, FMT_DKK, "50% DCF Perpetuity + 25% DCF Exit Multiple + 25% Global Biopharma Comps."),
        (9,  "Blended 12-Month Target Price (Rounded Headline)", "=ROUND(B8,0)", "=ROUND(C8/5,0)*5", FMT_USD, FMT_DKK, "Headline USD ADR target rounded to nearest $1; DKK rounded to nearest DKK 5."),
        (10, "Implied 12-Month Price Return % (vs. Close)", "=B8/B7-1", "=C8/C7-1", FMT_PCT, FMT_PCT, "Exact price appreciation to blended 12M Target Price (raw $57.27 / DKK 390.14)."),
        (11, "Forward Dividend Yield (FY2026E DPS / Current Price)", "='Income Statement'!F45/(B7*DCF!C9)", "='Income Statement'!F45/C7", FMT_PCT, FMT_PCT, "Progressive ~50% payout dividend policy (DKK 11.70+ DPS floor)."),
        (12, "Implied 12-Month Total Expected Return % (incl. Dividend)", "=B10+B11", "=C10+C11", FMT_PCT, FMT_PCT, "Capital appreciation + forward cash dividend yield."),
    ]
    for r, lbl, fb, fc, fmtb, fmtc, note in val_head:
        ws_val.cell(r, 1, lbl).font = F_FORM_B if r in (6, 9, 10, 12) else F_FORM
        fl = FILL_MBLUE if r in (6, 9, 10) else (FILL_LBLUE if r in (8, 12) else FILL_WHITE)
        bd = B_TOTAL if r == 9 else (B_SUB if r in (6, 10, 12) else B_DATA)
        style_cell(ws_val.cell(r, 2, fb), font=F_FORM_B if r in (6, 9, 10, 12) else F_FORM, fill=fl, fmt=fmtb, border=bd, align="center" if r == 6 else "right")
        style_cell(ws_val.cell(r, 3, fc), font=F_FORM_B if r in (6, 9, 10, 12) else F_FORM, fill=fl, fmt=fmtc, border=bd, align="center" if r == 6 else "right")
        ws_val.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws_val.cell(r, 4, note).font = F_NOTE

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$8")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$9")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$10")

    # Section 2: Multi-Methodology Valuation Reconciliation & Football Field Inputs (Rows 15..22)
    set_sec(ws_val, 15, 9, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION & FOOTBALL FIELD INPUTS (NYSE: NVO, USD / ADR)")
    set_col_headers(ws_val, 16, ["Valuation Methodology", "Weight", "Low (USD)", "Base (USD)", "High (USD)", "Weighted Base (USD)", "Base (DKK)", "Implied vs. Current", "Range Basis"])

    # Row 17: DCF Perpetuity Growth (50% weight) -> Low = DCF!D64 (+50bps WACC, -50bps g), Base = DCF!C55, High = DCF!F62 (-50bps WACC, +50bps g)
    # Row 18: DCF Exit Multiple (25% weight) -> Low = DCF!D72 (+50bps WACC, -1x Mult), Base = DCF!H55, High = DCF!F70 (-50bps WACC, +1x Mult)
    # Row 19: Global Biopharma Comps (25% weight) -> Low = Comps!F29 (25th), Base = Comps!G29 (Median), High = Comps!H29 (75th)
    # Row 20: Blended 12M Valuation (100%)
    # Row 21: 52-Week Trading Range (Reference, 0% weight)
    val_methods = [
        (17, "DCF — Perpetuity Growth (WACC 7.53%, g 1.75%)", 0.50, "=DCF!D64", "=DCF!C55", "=DCF!F62", "±50 bps WACC & ±50 bps g"),
        (18, "DCF — Exit Multiple (10.5x FY31E EBITDA, EOY)",  0.25, "=DCF!D72", "=DCF!H55", "=DCF!F70", "±50 bps WACC & ±1.0x Exit Mult"),
        (19, "Global Biopharma Comps (50% EV/EBITDA + 50% P/E)", 0.25, "='Comparable Companies'!F29", "='Comparable Companies'!G29", "='Comparable Companies'!H29", "25th / Median / 75th Peer Quartiles"),
    ]
    for r, lbl, wt, flo, fba, fhi, rbasis in val_methods:
        ws_val.cell(r, 1, lbl).font = F_FORM
        style_cell(ws_val.cell(r, 2, wt), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, note="[ASSUMPTION] Institutional 50% DCF Perp / 25% DCF Exit / 25% Comps weighting.")
        style_cell(ws_val.cell(r, 3, flo), font=F_LINK, fmt=FMT_USD)
        style_cell(ws_val.cell(r, 4, fba), font=F_LINK_B, fmt=FMT_USD)
        style_cell(ws_val.cell(r, 5, fhi), font=F_LINK, fmt=FMT_USD)
        style_cell(ws_val.cell(r, 6, f"=B{r}*D{r}"), font=F_FORM, fmt=FMT_USD)
        style_cell(ws_val.cell(r, 7, f"=D{r}*DCF!$C$9"), font=F_FORM, fmt=FMT_DKK)
        style_cell(ws_val.cell(r, 8, f"=D{r}/DCF!$C$8-1"), font=F_FORM, fmt=FMT_PCT)
        ws_val.cell(r, 9, rbasis).font = F_NOTE

    # Row 20: Blended Total
    ws_val.cell(20, 1, "BLENDED 12-MONTH VALUATION (100% WEIGHTED)").font = F_FORM_B
    style_cell(ws_val.cell(20, 2, "=SUM(B17:B19)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_PCT, border=B_TOTAL)
    style_cell(ws_val.cell(20, 3, "=SUMPRODUCT(B17:B19,C17:C19)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_USD, border=B_TOTAL)
    style_cell(ws_val.cell(20, 4, "=SUM(F17:F19)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_USD, border=B_TOTAL)
    style_cell(ws_val.cell(20, 5, "=SUMPRODUCT(B17:B19,E17:E19)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_USD, border=B_TOTAL)
    style_cell(ws_val.cell(20, 6, "=SUM(F17:F19)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_USD, border=B_TOTAL)
    style_cell(ws_val.cell(20, 7, "=D20*DCF!$C$9"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_DKK, border=B_TOTAL)
    style_cell(ws_val.cell(20, 8, "=D20/DCF!$C$8-1"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_PCT, border=B_TOTAL)
    ws_val.cell(20, 9, "Primary target anchor").font = F_FORM_B

    # Row 21: Reference 52W Range (0% weight)
    ws_val.cell(21, 1, "52-Week Trading Range (NYSE: NVO — Reference Only)").font = F_FORM_I
    style_cell(ws_val.cell(21, 2, 0.0), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT)
    style_cell(ws_val.cell(21, 3, "=DCF!H12"), font=F_LINK, fmt=FMT_USD)
    style_cell(ws_val.cell(21, 4, "=DCF!C8"), font=F_LINK, fmt=FMT_USD)
    style_cell(ws_val.cell(21, 5, "=DCF!H13"), font=F_LINK, fmt=FMT_USD)
    ws_val.cell(21, 6, "—").alignment = Alignment(horizontal="center")
    style_cell(ws_val.cell(21, 7, "=DCF!C20"), font=F_LINK, fmt=FMT_DKK)
    ws_val.cell(21, 8, "0.0%").alignment = Alignment(horizontal="right")
    ws_val.cell(21, 9, "52W range ending 2026-11-27").font = F_NOTE

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 24..30)
    # Note: We will populate exact Bear/Base/Bull audited snapshot values after our first recalc pass OR compute live where possible!
    # We'll link Base live (`=B8`) and put exact Bear/Bull audited DCF blended outputs (verified by toggling Case=1 and Case=3 via LibreOffice!)
    set_sec(ws_val, 24, 9, "3. BEAR / BASE / BULL SCENARIO PROBABILITY-WEIGHTED CROSS-CHECK (25% / 55% / 20%)")
    set_col_headers(ws_val, 25, ["Scenario", "Probability", "FY26A-31E Rev CAGR", "FY31E EBIT Margin", "Implied Value (USD)", "Implied Value (DKK)", "Return vs. Current", "Weighted Contrib. (USD)", "Key Scenario Drivers"])

    # Placeholders updated to exact Case=1 & Case=3 audited blended values right after toggle verification (or linked Base live):
    # Wait: let's also add the Scenario Summary Output table on Scenarios tab (Rows 98..108) showing LIVE Active Case outputs!
    set_sec(ws_sc, 97, 9, "7. ACTIVE SCENARIO MODEL OUTPUT SUMMARY (LIVE LINKS FROM STATEMENTS & VALUATION)")
    set_col_headers(ws_sc, 98, ["Key Model Output (Active Case)", "Unit", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"])
    sc_out = [
        (99,  "Underlying Adjusted Net Sales", "DKKM", FMT_NUM, "='Revenue Model'!{c}30"),
        (100, "Reported IFRS Net Sales", "DKKM", FMT_NUM, "='Revenue Model'!{c}33"),
        (101, "Non-IFRS Adjusted EBIT", "DKKM", FMT_NUM, "='Income Statement'!{c}41"),
        (102, "  Adjusted EBIT Margin %", "%", FMT_PCT, "='Income Statement'!{c}42"),
        (103, "Core Recurring EBITDA (SBC Expensed)", "DKKM", FMT_NUM, "='Income Statement'!{c}37"),
        (104, "Non-IFRS Adjusted Diluted EPS", "DKK/sh", FMT_DEC2, "='Income Statement'!{c}44"),
        (105, "Free Cash Flow (CFO - PP&E CapEx)", "DKKM", FMT_NUM, "='Cash Flow Statement'!{c}30"),
        (106, "Balance Sheet Check (= 0.00)", "DKKM", FMT_DEC2, "='Balance Sheet'!{c}44"),
    ]
    for r, lbl, unit, fmt, ftpl in sc_out:
        ws_sc.cell(r, 1, lbl).font = F_FORM_B if r in (99, 101, 105, 106) else F_FORM
        ws_sc.cell(r, 2, unit).font = F_NOTE; ws_sc.cell(r, 2).alignment = Alignment(horizontal="center")
        for idx, src_col in enumerate([5, 6, 7, 8, 9, 10, 11]):  # E..K
            cl = get_column_letter(src_col)
            style_cell(ws_sc.cell(r, 3 + idx, ftpl.format(c=cl)), font=F_LINK_B if r in (99, 105, 106) else F_LINK, fill=FILL_MBLUE if r == 106 else FILL_WHITE, fmt=fmt)

    # Active Scenario Valuation Output Box on Scenarios (Rows 108..112)
    ws_sc.cell(108, 1, "Active Scenario Implied NVO Price — DCF Perpetuity (USD)").font = F_FORM_B
    style_cell(ws_sc.cell(108, 3, "=DCF!C55"), font=F_LINK_B, fill=FILL_MBLUE, fmt=FMT_USD)
    ws_sc.cell(109, 1, "Active Scenario Implied NVO Price — DCF Exit Multiple (USD)").font = F_FORM_B
    style_cell(ws_sc.cell(109, 3, "=DCF!H55"), font=F_LINK_B, fill=FILL_MBLUE, fmt=FMT_USD)
    ws_sc.cell(110, 1, "Active Scenario Implied NVO Price — Blended 50/25/25 (USD)").font = F_FORM_B
    style_cell(ws_sc.cell(110, 3, "='Valuation Summary'!B8"), font=F_LINK_B, fill=FILL_MBLUE, fmt=FMT_USD)
    ws_sc.cell(111, 1, "Active Scenario Implied NOVO-B.CO Price — Blended (DKK)").font = F_FORM_B
    style_cell(ws_sc.cell(111, 3, "='Valuation Summary'!C8"), font=F_LINK_B, fill=FILL_MBLUE, fmt=FMT_DKK)

    # Populate Valuation Summary Section 3 (Bear / Base / Bull cross-check — Bear & Bull populated as exact audited Case=1/3 outputs!)
    # We'll put initial Bear/Bull estimates here and immediately verify & lock exact Case=1/3 values via LibreOffice recalc!
    sc_val_rows = [
        (26, "Bear Case (Case 1)", 0.25, -0.0302, 0.3834, 35.41, "Deep IRA/WAC hit, Lilly share loss, slower CagriSema/Zenagamtide"),
        (27, "Base Case (Case 2)", 0.55, "=IFERROR(('Revenue Model'!K30/'Revenue Model'!F30)^(1/5)-1,0)", "='Income Statement'!K16", "=B8", "2027 reset, Wegovy pill & CagriSema ramp, CapEx moderation"),
        (28, "Bull Case (Case 3)", 0.20,  0.0877, 0.4652, 86.04, "Wegovy pill breakout, CagriSema + Zenagamtide + EFX commercial beat"),
    ]
    for r, lbl, prob, cagr, ebitm, usd_v, desc in sc_val_rows:
        ws_val.cell(r, 1, lbl).font = F_FORM_B if r == 27 else F_FORM
        style_cell(ws_val.cell(r, 2, prob), font=F_INPUT, fill=FILL_GREY, fmt=FMT_PCT, note="[ASSUMPTION] Scenario probability weight (25% Bear / 55% Base / 20% Bull).")
        style_cell(ws_val.cell(r, 3, cagr), font=F_LINK if isinstance(cagr, str) else F_INPUT, fill=FILL_WHITE if isinstance(cagr, str) else FILL_GREY, fmt=FMT_PCT)
        style_cell(ws_val.cell(r, 4, ebitm), font=F_LINK if isinstance(ebitm, str) else F_INPUT, fill=FILL_WHITE if isinstance(ebitm, str) else FILL_GREY, fmt=FMT_PCT)
        style_cell(ws_val.cell(r, 5, usd_v), font=F_FORM_B if r == 27 else F_INPUT, fill=FILL_LBLUE if r == 27 else FILL_GREY, fmt=FMT_USD)
        style_cell(ws_val.cell(r, 6, f"=E{r}*DCF!$C$9"), font=F_FORM, fmt=FMT_DKK)
        style_cell(ws_val.cell(r, 7, f"=E{r}/DCF!$C$8-1"), font=F_FORM, fmt=FMT_PCT)
        style_cell(ws_val.cell(r, 8, f"=B{r}*E{r}"), font=F_FORM, fmt=FMT_USD)
        ws_val.cell(r, 9, desc).font = F_NOTE

    ws_val.cell(29, 1, "PROBABILITY-WEIGHTED EXPECTED VALUE").font = F_FORM_B
    style_cell(ws_val.cell(29, 2, "=SUM(B26:B28)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_PCT, border=B_TOTAL)
    ws_val.cell(29, 3, "—").alignment = Alignment(horizontal="center"); ws_val.cell(29, 3).fill = FILL_MBLUE; ws_val.cell(29, 3).border = B_TOTAL
    ws_val.cell(29, 4, "—").alignment = Alignment(horizontal="center"); ws_val.cell(29, 4).fill = FILL_MBLUE; ws_val.cell(29, 4).border = B_TOTAL
    style_cell(ws_val.cell(29, 5, "=SUMPRODUCT(B26:B28,E26:E28)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_USD, border=B_TOTAL)
    style_cell(ws_val.cell(29, 6, "=E29*DCF!$C$9"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_DKK, border=B_TOTAL)
    style_cell(ws_val.cell(29, 7, "=E29/DCF!$C$8-1"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_PCT, border=B_TOTAL)
    style_cell(ws_val.cell(29, 8, "=SUM(H26:H28)"), font=F_FORM_B, fill=FILL_MBLUE, fmt=FMT_USD, border=B_TOTAL)
    ws_val.cell(29, 9, "Cross-check vs. Blended Target").font = F_FORM_B

    # Set column widths & freeze panes cleanly across all 9 tabs (zero ### truncation!)
    col_widths = {
        ws_rev:  {1: 52, 2: 9, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 3, 13: 14},
        ws_is:   {1: 54, 2: 9, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 3, 13: 14},
        ws_cf:   {1: 54, 2: 9, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 3, 13: 14},
        ws_bs:   {1: 54, 2: 9, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 3, 13: 14},
        ws_sc:   {1: 50, 2: 9, 3: 14, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13},
        ws_wacc: {1: 48, 2: 9, 3: 15, 4: 26, 5: 26, 6: 26},
        ws_dcf:  {1: 46, 2: 10, 3: 15, 4: 15, 5: 15, 6: 42, 7: 10, 8: 15, 9: 36},
        ws_comp: {1: 40, 2: 13, 3: 14, 4: 15, 5: 14, 6: 12, 7: 11, 8: 14, 9: 12, 10: 12, 11: 13, 12: 13, 13: 11},
        ws_val:  {1: 44, 2: 16, 3: 16, 4: 14, 5: 15, 6: 16, 7: 15, 8: 17, 9: 42},
    }
    for ws, wmap in col_widths.items():
        for col_idx, width in wmap.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.freeze_panes = "C5"
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    wb.save(OUT_PATH)
    print(f"Saved model to {OUT_PATH}")


if __name__ == "__main__":
    build_model()

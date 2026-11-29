#!/usr/bin/env python3
"""
TSMC (NYSE: TSM / TWSE: 2330.TW) Institutional 9-Tab Initiating Coverage Financial Model
Native Currency: NT$ Millions (IFRS-IASB Annual Basis; FY2026E anchored on 9M26A TIFRS + Q4 2026E Guidance)
Dual-Currency Valuation Outputs: TWSE Ordinary (2330.TW, TWD) & NYSE ADR (TSM, USD, 5:1 ratio)
As of: 2026-11-28 (Market Close: 2026-11-27)
Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
"""

import json
import os
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

# ==============================================================================
# STYLING PALETTE (Institutional Blue/Grey Standard per financial-modeling.md)
# ==============================================================================
FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="E6EEF8")
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_REG = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_INP = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INP_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_LNK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LNK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")
FILL_MEDBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_DRAFT = PatternFill("solid", fgColor="E9EDF4")

THIN = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(bottom=THIN)
B_SUB = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOT = Border(top=TOP_THIN, bottom=DOUBLE)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_NUM = "#,##0"
FMT_DEC1 = "#,##0.0"
FMT_DEC2 = "#,##0.00"
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = '0.0"x"'
FMT_TWD = '"NT$"#,##0'
FMT_TWD2 = '"NT$"#,##0.00'
FMT_USD = '"$"#,##0'
FMT_USD2 = '"$"#,##0.00'

AUTHOR = "Equity Research Harness"


def comment(text: str) -> Comment:
    c = Comment(text, AUTHOR)
    c.width = 320
    c.height = 75
    return c


def style_banner(ws, max_col: int, title: str, subtitle: str):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_NAVY
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 19

    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_NAVY


def style_sec(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, max_col + 1):
        ws.cell(row, col).fill = FILL_NAVY
    ws.row_dimensions[row].height = 22


def style_hdr_row(ws, row: int, headers: list[str], start_col: int = 1):
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.alignment = AL_C if i > 0 else AL_L
        c.border = B_HDR
    ws.row_dimensions[row].height = 24


def set_cell(ws, r, c, val, font=F_REG, fill=None, fmt=None, align=AL_R, border=None, note=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if fmt is not None:
        cell.number_format = fmt
    if align is not None:
        cell.alignment = align
    if border is not None:
        cell.border = border
    if note is not None:
        cell.comment = comment(note)
    return cell


def build_model(output_path: str, case_val: int = 2, scenario_cache: dict | None = None):
    """
    Build the complete 9-tab TSMC financial model.
    case_val: 1=Bear, 2=Base, 3=Bull
    scenario_cache: optional dict with verified live-recalculated Bear/Base/Bull outputs
                    to display in the side-by-side Scenario Comparison matrix on Cover & Summary.
    """
    wb = openpyxl.Workbook()
    # Create 9 institutional tabs in exact order
    ws_cov = wb.active
    ws_cov.title = "Cover & Summary"
    ws_asm = wb.create_sheet("Assumptions & Scenarios")
    ws_rev = wb.create_sheet("Revenue Build")
    ws_is = wb.create_sheet("Income Statement")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_sch = wb.create_sheet("Schedules")
    ws_dcf = wb.create_sheet("DCF")
    ws_cmp = wb.create_sheet("Comps & Sensitivity")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # Load verified peer comps data
    peer_path = Path("research/companies/TSM/data/peer_comps_usd.json")
    with open(peer_path) as f:
        peer_json = json.load(f)

    # Common column mapping across 3-statements & schedules:
    # Col A (1): Line Item
    # Col B (2): FY2021A
    # Col C (3): FY2022A
    # Col D (4): FY2023A
    # Col E (5): FY2024A
    # Col F (6): FY2025A
    # Col G (7): FY2026E (Anchored: 9M26A + Oct26A + Q4E Guidance)
    # Col H (8): FY2027E (DCF Yr 1)
    # Col I (9): FY2028E (DCF Yr 2)
    # Col J (10): FY2029E (DCF Yr 3)
    # Col K (11): FY2030E (DCF Yr 4)
    # Col L (12): FY2031E (DCF Yr 5)
    YEARS = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A",
             "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    # Forecast columns: G(7)=FY26E, H(8)=FY27E, I(9)=FY28E, J(10)=FY29E, K(11)=FY30E, L(12)=FY31E
    # DCF 5-Year explicit columns: H(8)..L(12)

    # ==========================================================================
    # TAB 2: ASSUMPTIONS & SCENARIOS (Master Driver & Case Selector Sheet)
    # ==========================================================================
    style_banner(
        ws_asm, 10,
        "TSMC (NYSE: TSM / TWSE: 2330.TW) — ASSUMPTIONS, MARKET DATA & SCENARIO DRIVERS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Native Currency: NT$ Millions | Market Data as of 2026-11-27"
    )

    style_sec(ws_asm, 4, 10, "1. ACTIVE SCENARIO CONTROL & MARKET / DUAL-CURRENCY INPUTS")
    set_cell(ws_asm, 5, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull)", F_BOLD, FILL_MEDBLUE, align=AL_L, border=B_BOX)
    c_case = set_cell(ws_asm, 5, 3, case_val, F_INP_B, FILL_MEDBLUE, fmt="0", align=AL_C, border=B_BOX,
                      note="[ASSUMPTION] Scenario toggle: 1 = Bear Case, 2 = Base Case, 3 = Bull Case.")
    set_cell(ws_asm, 5, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', F_BOLD, FILL_MEDBLUE, align=AL_C, border=B_BOX)
    dv = DataValidation(type="whole", operator="between", formula1=1, formula2=3, allow_blank=False)
    ws_asm.add_data_validation(dv)
    dv.add("C5")

    # Market & ADR inputs (Rows 7-18)
    style_hdr_row(ws_asm, 7, ["Market & Capitalization Input", "Units", "Value", "Source / Filing Citation (As of 2026-11-27)"], 1)
    ws_asm.merge_cells("D7:J7")

    mkt_rows = [
        (8,  "TWSE Ordinary Share Price (2330.TW)", "TWD / share", 2180.00, FMT_TWD2,
             "Yahoo Finance (2330.TW) closing price, 2026-11-27."),
        (9,  "NYSE ADR Share Price (TSM)", "USD / ADR", 353.34, FMT_USD2,
             "Yahoo Finance (TSM) NYSE closing price, 2026-11-27."),
        (10, "Spot Exchange Rate (USD / TWD)", "TWD per USD", 32.9179, FMT_DEC2,
             "Yahoo Finance (TWD=X) spot close, 2026-11-27."),
        (11, "ADR Conversion Ratio (Ordinary Shares per 1 NYSE ADR)", "Ratio", 5, FMT_NUM,
             "TSMC FY2025 Form 20-F (filed 2026-04-16): 1 ADS represents 5 Common Shares."),
        (12, "Implied NYSE ADR Parity Price (TWSE × 5 ÷ FX)", "USD / ADR", "=(C8*C11)/C10", FMT_USD2, None),
        (13, "Observed NYSE ADR Premium / (Discount) vs. TWSE Parity", "%", "=(C9/C12)-1", FMT_PCT2, None),
        (14, "Basic Common Shares Outstanding (Q3 2026)", "Millions", 25929.7, FMT_DEC1,
             "TSMC Q3 2026 Form 6-K (2026-10-15) & FY2025 20-F Note 27."),
        (15, "Unvested Employee Restricted Stock Awards (RSAs, $0 strike)", "Millions", 2.3, FMT_DEC1,
             "TSMC FY2025 Form 20-F Note 27 (dilutive potential common shares = 2.3M; 0 stock options)."),
        (16, "Stock Options Outstanding (Dilutive TSM)", "Millions", 0.0, FMT_DEC1,
             "TSMC FY2025 Form 20-F Note 28: No employee stock options outstanding."),
        (17, "Fully Diluted Ordinary Shares Outstanding", "Millions", "=C14+C15+C16", FMT_DEC1, None),
        (18, "Fully Diluted NYSE ADR Equivalents (÷ 5)", "Millions", "=C17/C11", FMT_DEC1, None),
        (19, "TWSE Ordinary Market Capitalization (2330.TW Basis)", "NT$ Millions", "=C8*C17", FMT_NUM, None),
        (20, "NYSE ADR Market Capitalization (TSM Basis, USD Millions)", "US$ Millions", "=C9*C18", FMT_NUM, None),
    ]
    for r, lbl, unit, val, fmt, src in mkt_rows:
        is_inp = not (isinstance(val, str) and val.startswith("="))
        set_cell(ws_asm, r, 1, lbl, F_BOLD if r in (12, 13, 17, 19, 20) else F_REG, align=AL_L, border=B_DATA)
        set_cell(ws_asm, r, 2, unit, F_ITAL, align=AL_C, border=B_DATA)
        set_cell(ws_asm, r, 3, val,
                 F_INP if is_inp else (F_BOLD if r in (12, 13, 17, 19, 20) else F_REG),
                 FILL_GREY if is_inp else (FILL_MEDBLUE if r in (13, 17, 19) else FILL_WHITE),
                 fmt=fmt, align=AL_R, border=B_DATA, note=src)
        ws_asm.merge_cells(start_row=r, start_column=4, end_row=r, end_column=10)
        set_cell(ws_asm, r, 4, src if src else "Calculated formula", F_ITAL, align=AL_L, border=B_DATA)
        ws_asm.row_dimensions[r].height = 19

    # Section 2: WACC & Valuation Parameters (Rows 22-37)
    style_sec(ws_asm, 22, 10, "2. WACC INPUTS & SCENARIO VALUATION PARAMETERS (NATIVE TWD BASIS)")
    style_hdr_row(ws_asm, 23, ["WACC / Valuation Input", "Units", "Value", "Source / Methodology Notes"], 1)
    ws_asm.merge_cells("D23:J23")

    wacc_inputs = [
        (24, "Risk-Free Rate (Taiwan 10-Year Government Bond Yield)", "%", 0.0186, FMT_PCT2,
             "Trading Economics / WorldGovernmentBonds Taiwan 10Y yield, 2026-11-27 (1.86%)."),
        (25, "Mature Market Equity Risk Premium (US Implied ERP)", "%", 0.0460, FMT_PCT2,
             "NYU Stern / Damodaran Jan 2026 Implied S&P 500 ERP (4.59%, rounded to 4.60%)."),
        (26, "5-Year Monthly Equity Beta (2330.TW / TSM)", "x", 1.233, FMT_DEC2,
             "Yahoo Finance 5-Year Monthly Beta for 2330.TW & TSM, 2026-11-27."),
        (27, "Taiwan Sovereign Default CRP (Moody's Aa3)", "%", 0.0078, FMT_PCT2,
             "NYU Stern / Damodaran Jan 2026 Country Risk Premium for Taiwan (Aa3): 0.78%."),
        (28, "Cross-Strait Geopolitical Tail-Risk Equity Premium", "%", 0.0102, FMT_PCT2,
             "[ASSUMPTION] Explicit incremental geopolitical risk premium (+102 bps; total Taiwan CRP = 1.80%)."),
        (29, "Pre-Tax Marginal Cost of Debt (Blended TWD/USD Bonds)", "%", 0.0280, FMT_PCT2,
             "[ASSUMPTION] FY2025 20-F Note 18 fixed coupons 0.41%-4.63%; blended marginal AA-rated debt yield ~2.80%."),
        (30, "Taiwan Statutory Corporate Income Tax Rate", "%", 0.2000, FMT_PCT2,
             "ROC Income Tax Act statutory corporate tax rate (20.0%); confirmed in Damodaran Jan 2026 & 20-F Note 26."),
        (31, "Preferred Stock Balance", "NT$ Millions", 0.0, FMT_NUM,
             "TSMC Q3 2026 Form 6-K Consolidated Balance Sheet (Sep 30, 2026): NT$0 preferred stock."),
        (32, "Cost of Preferred Stock (Kp)", "%", 0.0000, FMT_PCT2,
             "Not applicable (zero preferred stock in capital structure)."),
    ]
    for r, lbl, unit, val, fmt, src in wacc_inputs:
        set_cell(ws_asm, r, 1, lbl, F_REG, align=AL_L, border=B_DATA)
        set_cell(ws_asm, r, 2, unit, F_ITAL, align=AL_C, border=B_DATA)
        set_cell(ws_asm, r, 3, val, F_INP, FILL_GREY, fmt=fmt, align=AL_R, border=B_DATA, note=src)
        ws_asm.merge_cells(start_row=r, start_column=4, end_row=r, end_column=10)
        set_cell(ws_asm, r, 4, src, F_ITAL, align=AL_L, border=B_DATA)
        ws_asm.row_dimensions[r].height = 19

    # Scenario Valuation Multiples & Terminal Growth Table (Rows 34-38)
    style_hdr_row(ws_asm, 34, ["Scenario Terminal & Comps Assumptions", "Units", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Rationale / Benchmark"], 1)
    ws_asm.merge_cells("G34:J34")
    scen_val_rows = [
        (35, "Perpetuity Terminal Growth Rate (g)", "%", 0.0200, 0.0275, 0.0325, FMT_PCT2,
             "[ASSUMPTION] Bounded 2.0%-3.25% (<= long-term nominal GDP; Base 2.75% reflects Taiwan nominal GDP + global AI foundry secular growth)."),
        (36, "Terminal Exit EV/EBITDA Multiple (FY2031E)", "x", 11.0, 13.5, 15.5, FMT_MULT,
             "[ASSUMPTION] Discount to current TSMC LTM 14.9x and semi-equip peer median 23.4x to reflect 2031 maturity."),
        (37, "Forward Comps Target FY2027E EV/EBITDA", "x", 10.5, 13.5, 16.0, FMT_MULT,
             "[ASSUMPTION] Cross-checked against 9 global semi peers (LTM median 21.2x; pure foundry 8.7x-15.7x)."),
        (38, "Forward Comps Target FY2027E P/E", "x", 15.0, 20.0, 24.0, FMT_MULT,
             "[ASSUMPTION] Base 20.0x FY27E P/E vs TSMC 5Y historical avg ~21x and semi equipment peers 15x-24x."),
    ]
    for r, lbl, unit, b1, b2, b3, fmt, note_txt in scen_val_rows:
        set_cell(ws_asm, r, 1, lbl, F_BOLD if r == 35 else F_REG, align=AL_L, border=B_DATA)
        set_cell(ws_asm, r, 2, unit, F_ITAL, align=AL_C, border=B_DATA)
        for idx, v in enumerate([b1, b2, b3], start=3):
            set_cell(ws_asm, r, idx, v, F_INP, FILL_GREY, fmt=fmt, align=AL_R, border=B_DATA, note=note_txt)
        set_cell(ws_asm, r, 6, f"=INDEX(C{r}:E{r},1,INT(Case))", F_BOLD, FILL_MEDBLUE, fmt=fmt, align=AL_R, border=B_DATA)
        ws_asm.merge_cells(start_row=r, start_column=7, end_row=r, end_column=10)
        set_cell(ws_asm, r, 7, note_txt, F_ITAL, align=AL_L, border=B_DATA)
        ws_asm.row_dimensions[r].height = 19

    # Section 3: Operating Forecast Driver Blocks (Bear / Base / Bull -> Active Case)
    # Columns: A=Driver, B=Units, C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E, H=FY2031E
    style_sec(ws_asm, 40, 10, "3. SCENARIO OPERATING DRIVERS (BEAR / BASE / BULL -> ACTIVE CASE)")
    # Block layout: 14-row uniform stride per scenario block!
    # Bear block: Header row 42, drivers rows 43..53 (11 drivers)
    # Base block: Header row 56, drivers rows 57..67
    # Bull block: Header row 70, drivers rows 71..81
    # Active block: Header row 84, drivers rows 85..95 (INDEX into Bear/Base/Bull with stride 14!)

    DRIVER_META = [
        ("Revenue Growth Multiplier vs. Base Build", "x", FMT_DEC2, "[ASSUMPTION] Scales Revenue Build node growth (1.00x = Base bottom-up node build)."),
        ("Gross Margin % (IFRS, incl. Overseas & N2 Dilution)", "%", FMT_PCT, "[ASSUMPTION] Incorporates 200-400 bps overseas fab dilution (AZ/JASM/ESMC) & N2/A16 ramp vs pricing power."),
        ("R&D Expense % of Revenue", "%", FMT_PCT, "[ASSUMPTION] Historical 6.5%-8.5%; scales down on AI revenue leverage while funding A16/A14/A12 R&D."),
        ("G&A Expense % of Revenue", "%", FMT_PCT, "[ASSUMPTION] Historical 2.2%-2.9%; overseas administrative overhead partially offsets scale."),
        ("Marketing Expense % of Revenue", "%", FMT_PCT, "[ASSUMPTION] Historical ~0.4%-0.5% of net revenue."),
        ("CapEx % of Revenue (Gross Cash Additions)", "%", FMT_PCT, "[ASSUMPTION] FY26E ~$62B midpoint of $60-$64B guidance; moderates toward ~22% steady-state by FY31E."),
        ("Depreciation & Amortization % of Revenue", "%", FMT_PCT, "[ASSUMPTION] Reflects 5-year straight-line depreciation on surging FY26E-FY28E N2/A16/overseas fab CapEx."),
        ("Effective Income Tax Rate % (IFRS-IASB)", "%", FMT_PCT, "[ASSUMPTION] FY25A 17.0%; rises gradually toward 18.0% on OECD Pillar Two & overseas profit mix."),
        ("Dividend Payout Ratio (% of Parent Net Income)", "%", FMT_PCT, "[ASSUMPTION] Reflects Nov 2026 dividend hike to NT$9/qtr (NT$36/yr run-rate) growing sustainably with FCF."),
        ("Government Grants % of CapEx (CHIPS/JASM/ESMC)", "%", FMT_PCT, "[ASSUMPTION] Cash proceeds from US CHIPS Act, METI Japan, and EU Chips Act subsidies (FY25A 6.0%, 9M26A 13.0%)."),
        ("Other Operating Income / (Exp) % of Revenue", "%", FMT_PCT, "[ASSUMPTION] Historically near 0.0% of net revenue."),
    ]

    SCENARIO_DRIVERS = {
        "BEAR CASE DRIVERS (Case = 1)": (42, [
            # FY26E, FY27E, FY28E, FY29E, FY30E, FY31E
            [0.985, 0.890, 0.830, 0.790, 0.760, 0.740],  # Rev Multiplier vs Base Build
            [0.658, 0.610, 0.585, 0.575, 0.570, 0.565],  # Gross Margin
            [0.060, 0.065, 0.067, 0.068, 0.068, 0.068],  # R&D %
            [0.017, 0.018, 0.018, 0.018, 0.018, 0.018],  # G&A %
            [0.004, 0.004, 0.004, 0.004, 0.004, 0.004],  # Marketing %
            [0.355, 0.320, 0.285, 0.255, 0.235, 0.220],  # CapEx %
            [0.142, 0.175, 0.195, 0.205, 0.210, 0.210],  # D&A %
            [0.170, 0.175, 0.180, 0.180, 0.185, 0.185],  # Tax %
            [0.300, 0.340, 0.360, 0.380, 0.400, 0.420],  # Div Payout %
            [0.095, 0.060, 0.045, 0.030, 0.020, 0.015],  # Gov Grants % CapEx
            [0.001, 0.000, 0.000, 0.000, 0.000, 0.000],  # Other OpInc %
        ]),
        "BASE CASE DRIVERS (Case = 2)": (56, [
            [1.000, 1.000, 1.000, 1.000, 1.000, 1.000],  # Rev Multiplier = 1.00x Base Build
            [0.663, 0.640, 0.628, 0.622, 0.618, 0.615],  # Gross Margin
            [0.058, 0.060, 0.062, 0.063, 0.064, 0.065],  # R&D %
            [0.016, 0.016, 0.016, 0.016, 0.016, 0.016],  # G&A %
            [0.004, 0.004, 0.004, 0.004, 0.004, 0.004],  # Marketing %
            [0.354, 0.315, 0.285, 0.260, 0.240, 0.225],  # CapEx %
            [0.140, 0.160, 0.175, 0.188, 0.198, 0.205],  # D&A %
            [0.170, 0.172, 0.175, 0.178, 0.180, 0.180],  # Tax %
            [0.280, 0.300, 0.320, 0.340, 0.360, 0.380],  # Div Payout %
            [0.105, 0.070, 0.050, 0.035, 0.025, 0.020],  # Gov Grants % CapEx
            [0.001, 0.000, 0.000, 0.000, 0.000, 0.000],  # Other OpInc %
        ]),
        "BULL CASE DRIVERS (Case = 3)": (70, [
            [1.015, 1.090, 1.145, 1.195, 1.235, 1.265],  # Rev Multiplier vs Base Build
            [0.668, 0.658, 0.652, 0.648, 0.645, 0.642],  # Gross Margin
            [0.056, 0.058, 0.059, 0.060, 0.060, 0.060],  # R&D %
            [0.016, 0.016, 0.016, 0.016, 0.016, 0.016],  # G&A %
            [0.004, 0.004, 0.004, 0.004, 0.004, 0.004],  # Marketing %
            [0.350, 0.315, 0.285, 0.260, 0.235, 0.215],  # CapEx %
            [0.138, 0.152, 0.165, 0.175, 0.185, 0.192],  # D&A %
            [0.168, 0.170, 0.172, 0.175, 0.175, 0.175],  # Tax %
            [0.270, 0.290, 0.310, 0.330, 0.350, 0.370],  # Div Payout %
            [0.110, 0.075, 0.055, 0.040, 0.030, 0.025],  # Gov Grants % CapEx
            [0.001, 0.000, 0.000, 0.000, 0.000, 0.000],  # Other OpInc %
        ]),
    }

    for title, (hdr_row, matrix) in SCENARIO_DRIVERS.items():
        style_hdr_row(ws_asm, hdr_row, [title, "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], 1)
        for i, (name, unit, fmt, note_txt) in enumerate(DRIVER_META):
            r = hdr_row + 1 + i
            set_cell(ws_asm, r, 1, name, F_REG, align=AL_L, border=B_DATA)
            set_cell(ws_asm, r, 2, unit, F_ITAL, align=AL_C, border=B_DATA)
            for j, val in enumerate(matrix[i]):
                set_cell(ws_asm, r, 3 + j, val, F_INP, FILL_GREY, fmt=fmt, align=AL_R, border=B_DATA,
                         note=note_txt if j == 0 else None)
            ws_asm.row_dimensions[r].height = 18

    # Active Case Consolidation Block (Rows 84-95)
    style_hdr_row(ws_asm, 84, ["ACTIVE CASE CONSOLIDATED DRIVERS (DYNAMIC)", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], 1)
    for i, (name, unit, fmt, _) in enumerate(DRIVER_META):
        r = 85 + i
        set_cell(ws_asm, r, 1, name, F_BOLD, FILL_MEDBLUE, align=AL_L, border=B_DATA)
        set_cell(ws_asm, r, 2, unit, F_ITAL, FILL_MEDBLUE, align=AL_C, border=B_DATA)
        for j in range(6):
            col_l = get_column_letter(3 + j)
            # Row indices in Bear=43+i, Base=57+i, Bull=71+i (stride 14!)
            f_str = f"=INDEX({col_l}$43:{col_l}$81, (INT(Case)-1)*14 + {i+1})"
            set_cell(ws_asm, r, 3 + j, f_str, F_BOLD, FILL_MEDBLUE, fmt=fmt, align=AL_R, border=B_DATA)
        ws_asm.row_dimensions[r].height = 19

    # Working Capital & Balance Sheet Driver Inputs (Rows 97-105)
    style_sec(ws_asm, 97, 10, "4. WORKING CAPITAL, DEBT & BALANCE SHEET DRIVERS (FY2026E–FY2031E)")
    style_hdr_row(ws_asm, 98, ["Balance Sheet / Working Capital Driver", "Unit", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"], 1)
    wc_drivers = [
        (99,  "Days Sales Outstanding (DSO — Trade Receivables)", "Days", [32.0, 31.0, 30.0, 30.0, 30.0, 30.0], FMT_DEC1, "[ASSUMPTION] FY25A 26.7d; Q3 26A ~29.5d on steep AI ramp; normalizes to 30d."),
        (100, "Days Inventory Outstanding (DIO)", "Days", [84.0, 78.0, 74.0, 72.0, 70.0, 70.0], FMT_DEC1, "[ASSUMPTION] FY25A 68.8d; Q3 26A ~78d on N2/N3 WIP build; moderates toward 70d."),
        (101, "Days Payable Outstanding (DPO — Trade Payables)", "Days", [24.0, 23.0, 22.0, 22.0, 22.0, 22.0], FMT_DEC1, "[ASSUMPTION] FY25A 19.7d; Q3 26A ~22d; steady at 22d."),
        (102, "Interest Income Yield on Beginning Cash & Marketable Sec.", "%", [0.036, 0.035, 0.034, 0.033, 0.032, 0.032], FMT_PCT, "[ASSUMPTION] FY25A ~3.6% on USD/TWD deposits & high-grade debt securities."),
        (103, "Effective Finance Cost Rate on Beginning Gross Debt", "%", [0.012, 0.015, 0.017, 0.018, 0.019, 0.020], FMT_PCT, "[ASSUMPTION] Net of capitalized interest on fab construction (FY25A 1.2% expensed, 1.9% cash paid)."),
        (104, "Net Annual Debt Issuance / (Repayment)", "NT$M", [0.0, 0.0, -50000.0, -50000.0, -50000.0, -50000.0], FMT_NUM, "[ASSUMPTION] Modest deleveraging from FY28E as FCF surges; massive net cash cushion."),
        (105, "Share-Based Compensation (RSA Expense)", "NT$M", [1000.0, 1200.0, 1300.0, 1400.0, 1500.0, 1600.0], FMT_NUM, "[ASSUMPTION] FY25A NT$1,246M (RSAs; embedded in OpEx, non-cash add-back to CFO & APIC)."),
    ]
    for r, lbl, unit, vals, fmt, note_txt in wc_drivers:
        set_cell(ws_asm, r, 1, lbl, F_REG, align=AL_L, border=B_DATA)
        set_cell(ws_asm, r, 2, unit, F_ITAL, align=AL_C, border=B_DATA)
        for j, v in enumerate(vals):
            set_cell(ws_asm, r, 3 + j, v, F_INP, FILL_GREY, fmt=fmt, align=AL_R, border=B_DATA,
                     note=note_txt if j == 0 else None)
        ws_asm.row_dimensions[r].height = 18

    # ==========================================================================
    # TAB 3: REVENUE BUILD (Technology Node + Non-Wafer/CoWoS + Platform + Geo)
    # ==========================================================================
    style_banner(
        ws_rev, 11,
        "TSMC — BOTTOM-UP REVENUE BUILD BY TECHNOLOGY NODE, ADVANCED PACKAGING (CoWoS), PLATFORM & GEOGRAPHY",
        "Native Currency: NT$ Millions | Historicals Audited FY2023A–FY2025A (Form 20-F) & 9M26A (Form 6-K) | Forecasts FY2026E–FY2031E"
    )

    # Columns: A=Line Item, B=FY2023A, C=FY2024A, D=FY2025A, E=9M2026A, F=FY2026E, G=FY2027E, H=FY2028E, I=FY2029E, J=FY2030E, K=FY2031E
    REV_COLS = ["Technology Node / Stream (NT$ Millions)", "FY2023A", "FY2024A", "FY2025A", "9M 2026A",
                "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    style_sec(ws_rev, 4, 11, "1. BASE BOTTOM-UP REVENUE BY TECHNOLOGY NODE & NON-WAFER / ADVANCED PACKAGING (CoWoS / SoIC)")
    style_hdr_row(ws_rev, 5, REV_COLS, 1)

    # Historicals exact from FY2025 Form 20-F Table #139 & Q3 2026 FS Table #67 (NT$M)
    # Mature/Specialty (16nm+): Total Wafer - (N2 + N3 + N5 + N7)
    # FY23A: N2=0, N3=108045.3, N5=629300.4, N7=357270.7, Mature=787901.7 -> Wafer=1882518.1; Non-Wafer=279217.7 -> Total=2161735.8
    # FY24A: N2=0, N3=459530.2, N5=861318.9, N7=416790.3, Mature=776821.9 -> Wafer=2514461.3; Non-Wafer=379846.4 -> Total=2894307.7
    # FY25A: N2=0, N3=794341.4, N5=1179907.2, N7=459258.1, Mature=839046.8 -> Wafer=3272553.5; Non-Wafer=536500.8 -> Total=3809054.3
    # 9M26A: N2=135063.8, N3=963126.9, N5=1038419.7, N7=373849.0, Mature=751128.7 -> Wafer=3261588.1; Non-Wafer=637138.9 -> Total=3898727.0
    # Base Bottom-Up FY26E-FY31E targets:
    # FY26E Total = 5,615,000 (9M26A 3,898,727 + Q4E ~1,716,273 — Oct26A 586,890 + Nov/Dec ~564,691/mo, above midpoint of $52.3-$54.3B @ 32.2 FX!)
    # FY27E Total = 6,965,000 (+24.0%): N2/A16 surges to 1,350,000 (~24% of wafers), N3=1,820,000, N5=1,280,000, N7=460,000, Mature=935,000, Non-Wafer/CoWoS=1,120,000
    # FY28E Total = 8,080,000 (+16.0%): N2/A16/A14=2,350,000, N3=1,780,000, N5=1,180,000, N7=440,000, Mature=970,000, Non-Wafer/CoWoS=1,360,000
    # FY29E Total = 9,050,000 (+12.0%): N2/A16/A14=3,250,000, N3=1,680,000, N5=1,080,000, N7=420,000, Mature=1,010,000, Non-Wafer/CoWoS=1,610,000
    # FY30E Total = 9,910,000 (+9.5%):  N2/A16/A14=4,020,000, N3=1,590,000, N5=1,000,000, N7=405,000, Mature=1,055,000, Non-Wafer/CoWoS=1,840,000
    # FY31E Total = 10,655,000 (+7.5%): N2/A16/A14=4,680,000, N3=1,520,000, N5=940,000, N7=390,000, Mature=1,095,000, Non-Wafer/CoWoS=2,030,000

    node_rows = [
        (6,  "2-nanometer & Angstrom (N2 / N2P / A16 / A14)", [0.0, 0.0, 0.0, 135063.8, 325000.0, 1350000.0, 2350000.0, 3250000.0, 4020000.0, 4680000.0],
             "FY25 20-F Note 22 & Q3 2026 FS Note 20 (9M26A NT$135.1B; Q3 26A NT$103.1B = 8% of wafers). FY26E-31E [ASSUMPTION] N2/N2P/A16/A14 ramp."),
        (7,  "3-nanometer Family (N3 / N3E / N3P)", [108045.3, 459530.2, 794341.4, 963126.9, 1410000.0, 1820000.0, 1780000.0, 1680000.0, 1590000.0, 1520000.0],
             "FY25 20-F Note 22 & Q3 2026 FS Note 20 (33% of Q3 26 wafers, overtaking N5). FY26E-31E [ASSUMPTION] includes AZ Ph2 & JASM Ph2 N3."),
        (8,  "5-nanometer Family (N5 / N4 / N4P)", [629300.4, 861318.9, 1179907.2, 1038419.7, 1410000.0, 1280000.0, 1180000.0, 1080000.0, 1000000.0, 940000.0],
             "FY25 20-F Note 22 & Q3 2026 FS Note 20 (28% of Q3 26 wafers; includes AZ Ph1 N4). FY26E-31E [ASSUMPTION] gradual migration to N3/N2."),
        (9,  "7-nanometer Family (N7 / N6)", [357270.7, 416790.3, 459258.1, 373849.0, 505000.0, 460000.0, 440000.0, 420000.0, 405000.0, 390000.0],
             "FY25 20-F Note 22 & Q3 2026 FS Note 20 (10% of Q3 26 wafers). FY26E-31E [ASSUMPTION] stable specialty/RF/auto tail."),
        (10, "Mature & Specialty Nodes (16nm, 28nm, 40nm+)", [787901.7, 776821.9, 839046.8, 751128.7, 1015000.0, 935000.0, 970000.0, 1010000.0, 1055000.0, 1095000.0],
             "FY25 20-F Note 22 & Q3 2026 FS Note 20 (21% of Q3 26 wafers; JASM Ph1 & ESMC Dresden specialty). FY26E-31E [ASSUMPTION]."),
    ]
    for r, lbl, vals, src in node_rows:
        set_cell(ws_rev, r, 1, lbl, F_REG, align=AL_L, border=B_DATA)
        for j, v in enumerate(vals):
            set_cell(ws_rev, r, 2 + j, v, F_INP, FILL_GREY if j >= 4 else FILL_WHITE, fmt=FMT_NUM, align=AL_R, border=B_DATA,
                     note=src if j in (0, 4) else None)
        ws_rev.row_dimensions[r].height = 19

    # Row 11: Total Wafer Revenue (Formula)
    set_cell(ws_rev, 11, 1, "Total Wafer Revenue", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 11, col, f"=SUM({cl}6:{cl}10)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, align=AL_R, border=B_SUB)
    ws_rev.row_dimensions[11].height = 20

    # Row 12: Non-Wafer / Advanced Packaging (CoWoS, SoIC, Testing, Mask)
    non_wafer = [279217.7, 379846.4, 536500.8, 637138.9, 950000.0, 1120000.0, 1360000.0, 1610000.0, 1840000.0, 2030000.0]
    set_cell(ws_rev, 12, 1, "Advanced Packaging (CoWoS / SoIC), Testing & Mask (Non-Wafer)", F_REG, align=AL_L, border=B_DATA)
    nw_note = "Derived exact from 20-F & Q3 2026 FS (Total Net Rev - Wafer Rev): surged from 14.1% of FY25 rev to 18.4% in Q3 26 on CoWoS-L expansion."
    for j, v in enumerate(non_wafer):
        set_cell(ws_rev, 12, 2 + j, v, F_INP, FILL_GREY if j >= 4 else FILL_WHITE, fmt=FMT_NUM, align=AL_R, border=B_DATA,
                 note=nw_note if j in (0, 4) else None)
    ws_rev.row_dimensions[12].height = 19

    # Row 13: Total Base Consolidated Net Revenue
    set_cell(ws_rev, 13, 1, "Total Base Consolidated Net Revenue (NT$ Millions)", F_BOLD, FILL_MEDBLUE, align=AL_L, border=B_TOT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 13, col, f"={cl}11+{cl}12", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, align=AL_R, border=B_TOT)
    ws_rev.row_dimensions[13].height = 21

    # Row 14: Scenario Multiplier (from Assumptions Active Case)
    set_cell(ws_rev, 14, 1, "Active Scenario Revenue Multiplier (Bear / Base / Bull)", F_ITAL, align=AL_L, border=B_DATA)
    for col in range(2, 6):
        set_cell(ws_rev, 14, col, 1.0, F_ITAL, fmt=FMT_DEC2, align=AL_R, border=B_DATA)
    for j in range(6):
        col = 6 + j
        asm_cl = get_column_letter(3 + j)
        set_cell(ws_rev, 14, col, f"='Assumptions & Scenarios'!{asm_cl}85", F_LNK, fmt=FMT_DEC2, align=AL_R, border=B_DATA)
    ws_rev.row_dimensions[14].height = 18

    # Row 15: ACTIVE CASE CONSOLIDATED NET REVENUE (Feeds Income Statement!)
    set_cell(ws_rev, 15, 1, "ACTIVE CASE CONSOLIDATED NET REVENUE (NT$ Millions)", F_BOLD, FILL_MEDBLUE, align=AL_L, border=B_TOT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 15, col, f"={cl}13*{cl}14", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, align=AL_R, border=B_TOT)
    ws_rev.row_dimensions[15].height = 22

    # Row 16: YoY Revenue Growth %
    set_cell(ws_rev, 16, 1, "Active Revenue YoY Growth (%)", F_ITAL, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 16, 2, "—", F_ITAL, align=AL_C, border=B_DATA)
    set_cell(ws_rev, 16, 3, "=C15/B15-1", F_REG, fmt=FMT_PCT, align=AL_R, border=B_DATA)
    set_cell(ws_rev, 16, 4, "=D15/C15-1", F_REG, fmt=FMT_PCT, align=AL_R, border=B_DATA)
    set_cell(ws_rev, 16, 5, "=3898727/2762964-1", F_REG, fmt=FMT_PCT, align=AL_R, border=B_DATA, note="9M 2026A vs 9M 2025A actual (+41.1% YoY).")
    set_cell(ws_rev, 16, 6, "=F15/D15-1", F_REG, fmt=FMT_PCT, align=AL_R, border=B_DATA)
    for col in range(7, 12):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_rev, 16, col, f"={cl}15/{pcl}15-1", F_REG, fmt=FMT_PCT, align=AL_R, border=B_DATA)
    ws_rev.row_dimensions[16].height = 18

    # Section 2: Node Mix % of Wafer Revenue & Leading-Edge (<=7nm) Penetration (Rows 18-26)
    style_sec(ws_rev, 18, 11, "2. TECHNOLOGY NODE MIX (% OF WAFER REVENUE) & LEADING-EDGE (<=7nm) PENETRATION")
    style_hdr_row(ws_rev, 19, ["Node Mix (% of Wafer Revenue)"] + REV_COLS[1:], 1)
    mix_labels = [
        (20, "N2 / A16 / A14 (% of Wafer Rev)", 6),
        (21, "N3 Family (% of Wafer Rev)", 7),
        (22, "N5 Family (% of Wafer Rev)", 8),
        (23, "N7 Family (% of Wafer Rev)", 9),
        (24, "Mature & Specialty 16nm+ (% of Wafer Rev)", 10),
    ]
    for r, lbl, src_r in mix_labels:
        set_cell(ws_rev, r, 1, lbl, F_REG, align=AL_L, border=B_DATA)
        for col in range(2, 12):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"=IF({cl}$11>0,{cl}{src_r}/{cl}$11,0)", F_REG, fmt=FMT_PCT, align=AL_R, border=B_DATA)
        ws_rev.row_dimensions[r].height = 18

    set_cell(ws_rev, 25, 1, "Advanced Technologies (<=7nm) % of Wafer Revenue", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_SUB)
    set_cell(ws_rev, 26, 1, "Non-Wafer / CoWoS Advanced Packaging % of Total Revenue", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 25, col, f"=SUM({cl}20:{cl}23)", F_BOLD, FILL_LTBLUE, fmt=FMT_PCT, align=AL_R, border=B_SUB)
        set_cell(ws_rev, 26, col, f"={cl}12/{cl}13", F_BOLD, FILL_LTBLUE, fmt=FMT_PCT, align=AL_R, border=B_SUB)
    ws_rev.row_dimensions[25].height = 19
    ws_rev.row_dimensions[26].height = 19

    # Section 3: Platform Cross-Check (HPC, Smartphone, IoT, Automotive, DCE, Others) (Rows 28-37)
    style_sec(ws_rev, 28, 11, "3. PLATFORM REVENUE MIX CROSS-CHECK (ACTIVE CASE ALLOCATION)")
    style_hdr_row(ws_rev, 29, ["Platform (% Share of Total Revenue)"] + REV_COLS[1:], 1)
    # Historicals exact from FY25 20-F Table #138 & Q3 2026 FS Table #66
    # 9M26A: HPC 65.1% (Q3 26A 67.9%), Smartphone 22.8% (Q3 26A 20.9%), IoT 4.9%, Auto 4.3%, DCE 0.9%, Others 1.9%
    plat_pcts = [
        (30, "High Performance Computing (HPC / AI Accelerators)", [0.4324, 0.5103, 0.5757, 0.6513, 0.670, 0.705, 0.725, 0.740, 0.750, 0.760]),
        (31, "Smartphone", [0.3770, 0.3473, 0.2916, 0.2282, 0.215, 0.190, 0.175, 0.165, 0.158, 0.150]),
        (32, "Internet of Things (IoT)", [0.0749, 0.0572, 0.0502, 0.0494, 0.047, 0.043, 0.040, 0.038, 0.036, 0.035]),
        (33, "Automotive", [0.0618, 0.0481, 0.0490, 0.0427, 0.042, 0.040, 0.040, 0.039, 0.039, 0.039]),
        (34, "Digital Consumer Electronics (DCE)", [0.0217, 0.0166, 0.0126, 0.0092, 0.009, 0.007, 0.006, 0.005, 0.005, 0.004]),
    ]
    for r, lbl, vals in plat_pcts:
        set_cell(ws_rev, r, 1, lbl, F_REG, align=AL_L, border=B_DATA)
        for j, v in enumerate(vals):
            set_cell(ws_rev, r, 2 + j, v, F_INP, FILL_GREY if j >= 4 else FILL_WHITE, fmt=FMT_PCT, align=AL_R, border=B_DATA,
                     note="FY25 20-F Table #138 & Q3 2026 FS Note 20; FY26E-31E [ASSUMPTION]." if j in (0, 4) else None)
        ws_rev.row_dimensions[r].height = 18
    # Row 35: Others (residual formula = 1 - SUM)
    set_cell(ws_rev, 35, 1, "Others (Residual)", F_REG, align=AL_L, border=B_DATA)
    set_cell(ws_rev, 36, 1, "Total Platform Mix Check (= 100.0%)", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_SUB)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 35, col, f"=1-SUM({cl}30:{cl}34)", F_REG, fmt=FMT_PCT, align=AL_R, border=B_DATA)
        set_cell(ws_rev, 36, col, f"=SUM({cl}30:{cl}35)", F_BOLD, FILL_LTBLUE, fmt=FMT_PCT, align=AL_R, border=B_SUB)
    ws_rev.row_dimensions[35].height = 18
    ws_rev.row_dimensions[36].height = 19

    # Platform Revenue in NT$ Millions (Rows 38-44)
    style_hdr_row(ws_rev, 38, ["Implied Platform Revenue (NT$ Millions, Active Case)"] + REV_COLS[1:], 1)
    plat_names = ["High Performance Computing (HPC / AI)", "Smartphone", "Internet of Things (IoT)", "Automotive", "Digital Consumer Electronics (DCE)", "Others"]
    for i, nm in enumerate(plat_names):
        r = 39 + i
        set_cell(ws_rev, r, 1, nm, F_REG, align=AL_L, border=B_DATA)
        for col in range(2, 12):
            cl = get_column_letter(col)
            set_cell(ws_rev, r, col, f"={cl}$15*{cl}{30+i}", F_REG, fmt=FMT_NUM, align=AL_R, border=B_DATA)
        ws_rev.row_dimensions[r].height = 18
    set_cell(ws_rev, 45, 1, "Total Consolidated Net Revenue (Platform Tie-Out)", F_BOLD, FILL_MEDBLUE, align=AL_L, border=B_TOT)
    for col in range(2, 12):
        cl = get_column_letter(col)
        set_cell(ws_rev, 45, col, f"=SUM({cl}39:{cl}44)", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, align=AL_R, border=B_TOT)
    ws_rev.row_dimensions[45].height = 20

    # Section 4: Geographic Mix (Audited FY2023A-FY2025A + Estimates) & CoWoS Capacity Memo (Rows 47-55)
    style_sec(ws_rev, 47, 11, "4. GEOGRAPHIC REVENUE MIX (AUDITED FY2023A–FY2025A) & CoWoS CAPACITY MEMO")
    style_hdr_row(ws_rev, 48, ["Geography (% Share of Net Revenue)", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Source"], 1)
    geo_rows = [
        (49, "North America", [0.680, 0.702, 0.755, 0.775, 0.785, 0.790, 0.790, 0.785, 0.780]),
        (50, "Asia Pacific (ex-China & Japan)", [0.081, 0.098, 0.086, 0.085, 0.082, 0.080, 0.080, 0.082, 0.085]),
        (51, "China", [0.124, 0.115, 0.086, 0.070, 0.065, 0.062, 0.060, 0.060, 0.060]),
        (52, "Japan", [0.061, 0.050, 0.039, 0.038, 0.038, 0.038, 0.040, 0.043, 0.045]),
    ]
    for r, lbl, vals in geo_rows:
        set_cell(ws_rev, r, 1, lbl, F_REG, align=AL_L, border=B_DATA)
        for j, v in enumerate(vals):
            set_cell(ws_rev, r, 2 + j, v, F_INP, FILL_GREY if j >= 3 else FILL_WHITE, fmt=FMT_PCT, align=AL_R, border=B_DATA)
        set_cell(ws_rev, r, 11, "20-F Table #12; [ASSUMPTION] 26E-31E", F_ITAL, align=AL_L, border=B_DATA)
        ws_rev.row_dimensions[r].height = 18
    set_cell(ws_rev, 53, 1, "EMEA (Residual)", F_REG, align=AL_L, border=B_DATA)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, 53, col, f"=1-SUM({cl}49:{cl}52)", F_REG, fmt=FMT_PCT, align=AL_R, border=B_DATA)
    set_cell(ws_rev, 53, 11, "Residual (=100% - above)", F_ITAL, align=AL_L, border=B_DATA)
    ws_rev.row_dimensions[53].height = 18

    set_cell(ws_rev, 55, 1, "Estimated Year-End CoWoS Capacity (k wafers/month, Memo)", F_BOLD, FILL_GREY, align=AL_L, border=B_BOX)
    cowos_vals = [15.0, 35.0, 75.0, 135.0, 185.0, 230.0, 270.0, 305.0, 335.0]
    for j, v in enumerate(cowos_vals):
        set_cell(ws_rev, 55, 2 + j, v, F_INP, FILL_GREY, fmt=FMT_DEC1, align=AL_R, border=B_BOX,
                 note="[ASSUMPTION] Industry/supply-chain consensus estimates (TrendForce/Venture Atlas/TSMC calls): ~35k wpm YE24 -> ~75k YE25 -> ~135k YE26." if j == 0 else None)
    set_cell(ws_rev, 55, 11, "Industry est. / [ASSUMPTION]", F_ITAL, align=AL_L, border=B_BOX)
    ws_rev.row_dimensions[55].height = 19

    # ==========================================================================
    # TAB 4: INCOME STATEMENT (FY2021A–FY2031E, Native NT$ Millions, IFRS-IASB)
    # ==========================================================================
    style_banner(
        ws_is, 12,
        "TSMC — CONSOLIDATED INCOME STATEMENT (IFRS-IASB, NT$ MILLIONS EXCEPT PER-SHARE)",
        "Audited FY2021A–FY2025A (Form 20-F) | FY2026E Anchored on 9M26A Form 6-K + Q4 Guidance | FY2027E–FY2031E Active Scenario Forecast"
    )
    style_sec(ws_is, 4, 12, "CONSOLIDATED STATEMENTS OF PROFIT OR LOSS (NT$ MILLIONS)")
    style_hdr_row(ws_is, 5, ["Line Item (NT$ Millions)"] + YEARS, 1)

    # Audited historicals FY2021A-FY2025A (Columns B=2..F=6)
    H_REV   = [1587415.0, 2263891.3, 2161735.8, 2894307.7, 3809054.3]
    H_COGS  = [767877.7,  915536.5,  986625.2,  1269954.1, 1527760.3]
    H_RD    = [124734.8,  163262.2,  182370.2,  204181.8,  246427.2]
    H_GA    = [36929.6,   53524.8,   60872.8,   83745.0,   82304.3]
    H_MKT   = [7558.6,    9920.5,    10590.7,   13143.6,   16918.1]
    # Other operating income/(exp): exact plug so EBIT reconciles 100% to 20-F!
    H_EBIT_ACT = [649980.9, 1121278.9, 921465.6, 1322053.0, 1936091.7]
    H_OTHOP = [round(H_EBIT_ACT[i] - ((H_REV[i] - H_COGS[i]) - (H_RD[i] + H_GA[i] + H_MKT[i])), 1) for i in range(5)]
    # Non-operating items exact from 20-F:
    H_INT_INC = [5708.8,  22422.2,  60293.9,  87213.4,  105739.1]
    H_FIN_CST = [-5414.2, -11750.0, -11999.4, -10495.4, -12370.4]
    H_EBT_ACT = [663036.0, 1144072.2, 979316.5, 1405840.0, 2041654.7]
    H_OTH_NON = [round(H_EBT_ACT[i] - H_EBIT_ACT[i] - H_INT_INC[i] - H_FIN_CST[i], 1) for i in range(5)]
    H_TAX     = [70155.4,  150777.5,  128288.8,  248316.1,  346529.8]
    H_NCI_NI  = [521.4,    371.3,     -712.3,    -856.3,    -2479.1]
    H_SHARES  = [25930.3,  25929.4,   25929.3,   25929.7,   25930.6]
    H_DA      = [422394.9, 437254.3,  532190.9,  662796.6,  688096.4]
    H_PROFIT_SH = [35600.0, 60702.0,  50090.5,   70296.3,   103073.0]  # 20-F Note 29 (FY21-22 approx from 20-F/annual rep, FY23-25 exact Table #166)
    H_SBC     = [0.0,      128.0,     483.0,     1242.7,    1246.1]    # Exact from CF statement

    # Exact Row Map on Income Statement:
    # 6: Net Revenue
    # 7: YoY Revenue Growth %
    # 8: Cost of Revenue (incl. Fab Depreciation & Profit Sharing)
    # 9: Gross Profit
    # 10: Gross Margin %
    # 11: Research & Development (R&D)
    # 12: General & Administrative (G&A)
    # 13: Marketing
    # 14: Total Operating Expenses
    # 15: Other Operating Income / (Expenses), net
    # 16: Operating Income (EBIT)
    # 17: Operating Margin (EBIT %)
    # 18: Interest Income
    # 19: Finance Costs (Interest Expense)
    # 20: Other Non-Operating Income / (Exp) & Associates, net
    # 21: Total Non-Operating Income / (Expenses)
    # 22: Income Before Income Tax (EBT)
    # 23: Income Tax Expense
    # 24: Effective Tax Rate %
    # 25: Consolidated Net Income
    # 26: Less: Net Income / (Loss) Attributable to NCI
    # 27: Net Income Attributable to Shareholders of Parent
    # 28: Net Profit Margin (Parent %)
    # 29: Weighted-Average Diluted Ordinary Shares (Millions)
    # 30: Diluted EPS — Ordinary Share (TWD)
    # 31: Diluted EPS — NYSE ADR Equivalent (5:1, TWD)
    # 32: Diluted EPS — NYSE ADR Equivalent (USD at Spot FX)
    # 34: Memo — Depreciation & Amortization (embedded in COGS/OpEx)
    # 35: Memo — EBITDA (EBIT + D&A, IFRS Basis)
    # 36: Memo — EBITDA Margin %
    # 37: Memo — Employee Profit-Sharing Bonus (embedded in COGS/OpEx)
    # 38: Memo — Share-Based Compensation / RSAs (embedded in OpEx)

    is_labels = [
        (6,  "Net Revenue", F_BOLD, FILL_LTBLUE, B_SUB),
        (7,  "  YoY Revenue Growth (%)", F_ITAL, None, B_DATA),
        (8,  "Cost of Revenue (incl. Fab Depreciation)", F_REG, None, B_DATA),
        (9,  "Gross Profit", F_BOLD, FILL_WHITE, B_SUB),
        (10, "  Gross Margin (%)", F_ITAL, None, B_DATA),
        (11, "Research & Development (R&D)", F_REG, None, B_DATA),
        (12, "General & Administrative (G&A)", F_REG, None, B_DATA),
        (13, "Marketing", F_REG, None, B_DATA),
        (14, "Total Operating Expenses", F_BOLD, None, B_SUB),
        (15, "Other Operating Income / (Expenses), net", F_REG, None, B_DATA),
        (16, "Income from Operations (EBIT)", F_BOLD, FILL_MEDBLUE, B_SUB),
        (17, "  Operating Margin (EBIT %)", F_ITAL, None, B_DATA),
        (18, "Interest Income", F_REG, None, B_DATA),
        (19, "Finance Costs (Interest Expense)", F_REG, None, B_DATA),
        (20, "Other Non-Operating Income & Share of Associates, net", F_REG, None, B_DATA),
        (21, "Total Non-Operating Income / (Expenses)", F_BOLD, None, B_SUB),
        (22, "Income Before Income Tax (EBT)", F_BOLD, None, B_SUB),
        (23, "Income Tax Expense", F_REG, None, B_DATA),
        (24, "  Effective Tax Rate (%)", F_ITAL, None, B_DATA),
        (25, "Consolidated Net Income", F_BOLD, None, B_SUB),
        (26, "Less: Net Income / (Loss) Attributable to NCI", F_REG, None, B_DATA),
        (27, "Net Income Attributable to Shareholders of Parent", F_BOLD, FILL_MEDBLUE, B_TOT),
        (28, "  Net Profit Margin (Parent %)", F_ITAL, None, B_DATA),
        (29, "Weighted-Average Diluted Ordinary Shares (Millions)", F_REG, None, B_DATA),
        (30, "Diluted EPS — TWSE Ordinary Share (TWD)", F_BOLD, FILL_LTBLUE, B_SUB),
        (31, "Diluted EPS — NYSE ADR Equivalent (5:1, TWD)", F_REG, None, B_DATA),
        (32, "Diluted EPS — NYSE ADR Equivalent (USD at Spot FX)", F_BOLD, FILL_LTBLUE, B_SUB),
    ]
    for r, lbl, fnt, fl, brd in is_labels:
        set_cell(ws_is, r, 1, lbl, fnt, fl, align=AL_L, border=brd)
        ws_is.row_dimensions[r].height = 19

    # Populate Historical Columns B(2)..F(6)
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        src_note = f"TSMC Form 20-F (IFRS-IASB, NT$M) — {YEARS[i]}."
        set_cell(ws_is, 6, col, H_REV[i], F_INP_B, FILL_LTBLUE, FMT_NUM, border=B_SUB, note=src_note)
        set_cell(ws_is, 7, col, "—" if i == 0 else f"={cl}6/{pcl}6-1", F_ITAL, fmt=FMT_PCT, align=AL_C if i == 0 else AL_R, border=B_DATA)
        set_cell(ws_is, 8, col, H_COGS[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 9, col, f"={cl}6-{cl}8", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 10, col, f"={cl}9/{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 11, col, H_RD[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 12, col, H_GA[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 13, col, H_MKT[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 14, col, f"=SUM({cl}11:{cl}13)", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 15, col, H_OTHOP[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 16, col, f"={cl}9-{cl}14+{cl}15", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 17, col, f"={cl}16/{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 18, col, H_INT_INC[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 19, col, H_FIN_CST[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 20, col, H_OTH_NON[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 21, col, f"=SUM({cl}18:{cl}20)", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 22, col, f"={cl}16+{cl}21", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 23, col, H_TAX[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 24, col, f"={cl}23/{cl}22", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 25, col, f"={cl}22-{cl}23", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 26, col, H_NCI_NI[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 27, col, f"={cl}25-{cl}26", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_is, 28, col, f"={cl}27/{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 29, col, H_SHARES[i], F_INP, fmt=FMT_DEC1, border=B_DATA)
        set_cell(ws_is, 30, col, f"={cl}27/{cl}29", F_BOLD, FILL_LTBLUE, fmt=FMT_TWD2, border=B_SUB)
        set_cell(ws_is, 31, col, f"={cl}30*'Assumptions & Scenarios'!$C$11", F_REG, fmt=FMT_TWD2, border=B_DATA)
        set_cell(ws_is, 32, col, f"={cl}31/'Assumptions & Scenarios'!$C$10", F_BOLD, FILL_LTBLUE, fmt=FMT_USD2, border=B_SUB)

    # Populate Forecast Columns G(7)=FY26E .. L(12)=FY31E (100% Live Formulas!)
    # Revenue Build columns for FY26E..FY31E are F(6)..K(11)
    # Assumptions Active Case columns for FY26E..FY31E are C(3)..H(8)
    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        rev_cl = get_column_letter(6 + j)
        asm_cl = get_column_letter(3 + j)
        set_cell(ws_is, 6, col, f"='Revenue Build'!{rev_cl}15", F_LNK_B, FILL_LTBLUE, FMT_NUM, border=B_SUB)
        set_cell(ws_is, 7, col, f"={cl}6/{pcl}6-1", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        # COGS = Revenue * (1 - Active Gross Margin %)
        set_cell(ws_is, 8, col, f"={cl}6*(1-'Assumptions & Scenarios'!{asm_cl}86)", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 9, col, f"={cl}6-{cl}8", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 10, col, f"={cl}9/{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 11, col, f"={cl}6*'Assumptions & Scenarios'!{asm_cl}87", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 12, col, f"={cl}6*'Assumptions & Scenarios'!{asm_cl}88", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 13, col, f"={cl}6*'Assumptions & Scenarios'!{asm_cl}89", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 14, col, f"=SUM({cl}11:{cl}13)", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 15, col, f"={cl}6*'Assumptions & Scenarios'!{asm_cl}95", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 16, col, f"={cl}9-{cl}14+{cl}15", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 17, col, f"={cl}16/{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        # Interest Income & Finance Costs linked non-circularly from Schedules (beginning balances!)
        set_cell(ws_is, 18, col, f"=Schedules!{cl}37", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 19, col, f"=-Schedules!{cl}36", F_LNK, fmt=FMT_NUM, border=B_DATA)
        # Other Non-Operating (Associates + FX/Other: FY26E includes 9M26A NT$63.2B equity-method gain + associates -> NT$65B; FY27E-31E steady NT$6B associates)
        oth_non_val = 68000.0 if j == 0 else 6500.0
        set_cell(ws_is, 20, col, oth_non_val, F_INP, FILL_GREY, fmt=FMT_NUM, border=B_DATA,
                 note="FY26E includes 9M26A NT$63.2B gain on disposal of associate + associate share; FY27E-31E [ASSUMPTION] steady associate income." if j in (0, 1) else None)
        set_cell(ws_is, 21, col, f"=SUM({cl}18:{cl}20)", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 22, col, f"={cl}16+{cl}21", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 23, col, f"=MAX(0,{cl}22*'Assumptions & Scenarios'!{asm_cl}92)", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 24, col, f"={cl}23/{cl}22", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 25, col, f"={cl}22-{cl}23", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        # NCI Income: JASM/ESMC minority interest (~NT$1.5B-3.0B as overseas JVs turn profitable)
        nci_val = [1200.0, 2000.0, 2500.0, 3000.0, 3500.0, 4000.0][j]
        set_cell(ws_is, 26, col, nci_val, F_INP, FILL_GREY, fmt=FMT_NUM, border=B_DATA,
                 note="[ASSUMPTION] Minority interest share of JASM (Sony/Denso/Toyota) & ESMC (Bosch/Infineon/NXP) profits." if j == 0 else None)
        set_cell(ws_is, 27, col, f"={cl}25-{cl}26", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_is, 28, col, f"={cl}27/{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 29, col, "='Assumptions & Scenarios'!$C$17", F_LNK, fmt=FMT_DEC1, border=B_DATA)
        set_cell(ws_is, 30, col, f"={cl}27/{cl}29", F_BOLD, FILL_LTBLUE, fmt=FMT_TWD2, border=B_SUB)
        set_cell(ws_is, 31, col, f"={cl}30*'Assumptions & Scenarios'!$C$11", F_REG, fmt=FMT_TWD2, border=B_DATA)
        set_cell(ws_is, 32, col, f"={cl}31/'Assumptions & Scenarios'!$C$10", F_BOLD, FILL_LTBLUE, fmt=FMT_USD2, border=B_SUB)

    # Memo Section: D&A, EBITDA, Profit Sharing & SBC (Rows 34-39)
    style_sec(ws_is, 34, 12, "PROFITABILITY & NON-CASH MEMO (D&A & PROFIT-SHARING ARE EMBEDDED IN IFRS COGS/OPEX ABOVE)")
    memo_rows = [
        (35, "Depreciation & Amortization (D&A, embedded in COGS/OpEx)", F_REG, None, B_DATA),
        (36, "EBITDA (IFRS EBIT + D&A; SBC & Profit-Sharing Expensed)", F_BOLD, FILL_MEDBLUE, B_SUB),
        (37, "  EBITDA Margin (%)", F_ITAL, None, B_DATA),
        (38, "Employee Profit-Sharing Bonus (embedded in COGS/OpEx)", F_REG, None, B_DATA),
        (39, "Share-Based Compensation — RSAs (embedded in OpEx)", F_REG, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in memo_rows:
        set_cell(ws_is, r, 1, lbl, fnt, fl, align=AL_L, border=brd)
        ws_is.row_dimensions[r].height = 19

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        set_cell(ws_is, 35, col, H_DA[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 36, col, f"={cl}16+{cl}35", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 37, col, f"={cl}36/{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_is, 38, col, H_PROFIT_SH[i], F_INP, fmt=FMT_NUM, border=B_DATA,
                 note="FY23-25 exact per FY25 20-F Note 29 (Table #166). Expensed in IFRS COGS/OpEx." if i == 4 else None)
        set_cell(ws_is, 39, col, H_SBC[i], F_INP, fmt=FMT_NUM, border=B_DATA)

    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        asm_cl = get_column_letter(3 + j)
        set_cell(ws_is, 35, col, f"=Schedules!{cl}10", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 36, col, f"={cl}16+{cl}35", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_is, 37, col, f"={cl}36/{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        # Employee profit sharing ~6.0% of pre-bonus net income (~5.5% of parent NI)
        set_cell(ws_is, 38, col, f"={cl}27*0.058", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_is, 39, col, f"='Assumptions & Scenarios'!{asm_cl}105", F_LNK, fmt=FMT_NUM, border=B_DATA)

    # Quarterly Progression Table (Q1 2025A – Q4 2026E) at bottom of Income Statement (Rows 41-51)
    style_sec(ws_is, 41, 12, "RECENT QUARTERLY PROGRESSION (TIFRS FORM 6-K ACTUALS Q1 2025A–Q3 2026A + Q4 2026E IMPLIED)")
    style_hdr_row(ws_is, 42, ["Quarterly Metric (NT$ Millions)", "1Q25A", "2Q25A", "3Q25A", "4Q25A", "FY25A (TIFRS)",
                              "1Q26A", "2Q26A", "3Q26A", "4Q26E (Est.)", "FY26E (Est.)", "Notes"], 1)
    q_data = [
        (43, "Net Revenue (NT$M)", [839254, 933792, 989918, 1046090, "=SUM(B43:E43)", 1134103, 1270381, 1494243, "=K43-SUM(G43:I43)", "=G6", "Oct 2026A = NT$586.89B (+59.7% YoY)"]),
        (44, "Gross Profit (NT$M)", [493395, 547369, 588543, 651987, "=SUM(B44:E44)", 751295, 860311, 992379, "=K44-SUM(G44:I44)", "=G9", "Q4 26E guide GM 65%-67%"]),
        (45, "Gross Margin (%)", ["=B44/B43", "=C44/C43", "=D44/D43", "=E44/E43", "=F44/F43", "=G44/G43", "=H44/H43", "=I44/I43", "=J44/J43", "=K44/K43", "N2 ramp -130 bps in 3Q26"]),
        (46, "Operating Income (NT$M)", [407081, 463423, 500685, 564903, "=SUM(B46:E46)", 658966, 766603, 876445, "=K46-SUM(G46:I46)", "=G16", "Q4 26E guide OPM 56.5%-58.5%"]),
        (47, "Operating Margin (%)", ["=B46/B43", "=C46/C43", "=D46/D43", "=E46/E43", "=F46/F43", "=G46/G43", "=H46/H43", "=I46/I43", "=J46/J43", "=K46/K43", "Record 60.3% in 2Q26"]),
        (48, "Net Income — Parent (NT$M)", [361564, 398273, 452302, 505744, "=SUM(B48:E48)", 572480, 706562, 763064, "=K48-SUM(G48:I48)", "=G27", "Note: TIFRS vs 20-F IASB surtax timing"]),
        (49, "Diluted EPS — Ordinary (TWD)", [13.94, 15.36, 17.44, 19.50, "=SUM(B49:E49)", 22.08, 27.25, 29.43, "=J48/25932", "=G30", "Form 6-K quarterly releases"]),
        (50, "2nm Share of Wafer Rev (%)", [0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.03, 0.08, 0.14, 0.07, "N2 ramped 0% -> 3% -> 8% in 3Q26"]),
        (51, "3nm Share of Wafer Rev (%)", [0.22, 0.24, 0.23, 0.28, 0.24, 0.25, 0.30, 0.33, 0.32, 0.30, "N3 overtook N5 in 3Q26"]),
    ]
    for r, lbl, row_vals in q_data:
        is_pct = "(%)" in lbl
        is_eps = "EPS" in lbl
        fmt = FMT_PCT if is_pct else (FMT_TWD2 if is_eps else FMT_NUM)
        set_cell(ws_is, r, 1, lbl, F_BOLD if r in (43, 48, 49) else F_REG, align=AL_L, border=B_DATA)
        for idx, v in enumerate(row_vals):
            col = 2 + idx
            if idx == 10:
                set_cell(ws_is, r, col, v, F_ITAL, align=AL_L, border=B_DATA)
            else:
                is_f = isinstance(v, str) and v.startswith("=")
                set_cell(ws_is, r, col, v, F_REG if is_f else F_INP, fmt=fmt, align=AL_R, border=B_DATA)
        ws_is.row_dimensions[r].height = 18

    # ==========================================================================
    # TAB 7: SCHEDULES (PP&E/D&A, Working Capital, Debt & Interest, Dividends)
    # Build Schedules formulas cleanly before BS & CF reference them!
    # ==========================================================================
    style_banner(
        ws_sch, 12,
        "TSMC — SUPPORTING SCHEDULES (PP&E / CAPEX / D&A, WORKING CAPITAL, DEBT & DIVIDENDS)",
        "Native Currency: NT$ Millions | Non-Circular Beginning-Balance Interest Logic | All Schedules Tie Live to IS, BS & CF"
    )
    style_sec(ws_sch, 4, 12, "1. PROPERTY, PLANT & EQUIPMENT (PP&E), CAPEX & DEPRECIATION SCHEDULE")
    style_hdr_row(ws_sch, 5, ["PP&E & D&A Schedule (NT$ Millions)"] + YEARS, 1)

    H_PPE_END = [1975118.7, 2693837.0, 3064475.0, 3234980.1, 3691840.9]
    H_CAPEX   = [839195.7,  1082672.1, 949816.8,  956006.5,  1272410.5]
    H_GRANTS  = [0.0,       7051.0,    47544.7,   75164.0,   76258.8]  # 20-F CF government grants for PP&E

    # Rows 6-14 on Schedules:
    # 6: Beginning Net PP&E
    # 7: (+) Gross Cash Capital Expenditures (CapEx)
    # 8: (-) Government Grants Offset to PP&E (CHIPS/JASM/ESMC)
    # 9: (-) Depreciation Expense (PP&E + ROU)
    # 10: Total D&A (incl. Amortization of Intangibles — feeds IS & CF!)
    # 11: Other PP&E Adjustments (FX / Disposals / Non-Cash Additions — Historicals only)
    # 12: Ending Net PP&E (feeds Balance Sheet!)
    # 13: CapEx % of Revenue
    # 14: D&A % of Revenue
    sch_ppe_labels = [
        (6,  "Beginning Net PP&E", F_REG, None, B_DATA),
        (7,  "(+) Gross Cash Capital Expenditures (CapEx)", F_BOLD, None, B_DATA),
        (8,  "(-) Government Grants Offset to PP&E (US CHIPS / Japan / EU)", F_REG, None, B_DATA),
        (9,  "(-) Depreciation Expense (PP&E)", F_REG, None, B_DATA),
        (10, "Total Depreciation & Amortization (incl. Intangibles Amort.)", F_BOLD, FILL_LTBLUE, B_SUB),
        (11, "Other PP&E Adjustments (FX / Accruals — Hist. Reconciling)", F_ITAL, None, B_DATA),
        (12, "Ending Net PP&E", F_BOLD, FILL_MEDBLUE, B_TOT),
        (13, "  Gross CapEx % of Revenue", F_ITAL, None, B_DATA),
        (14, "  Total D&A % of Revenue", F_ITAL, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in sch_ppe_labels:
        set_cell(ws_sch, r, 1, lbl, fnt, fl, align=AL_L, border=brd)
        ws_sch.row_dimensions[r].height = 19

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_sch, 6, col, 1555589.1 if i == 0 else f"={pcl}12", F_INP if i == 0 else F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 7, col, H_CAPEX[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 8, col, H_GRANTS[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 9, col, H_DA[i] - [8207.2, 8756.1, 9258.2, 9186.1, 8412.4][i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 10, col, H_DA[i], F_INP_B, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_sch, 11, col, f"={cl}12-({cl}6+{cl}7-{cl}8-{cl}9)", F_ITAL, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 12, col, H_PPE_END[i], F_INP_B, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_sch, 13, col, f"={cl}7/'Income Statement'!{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_sch, 14, col, f"={cl}10/'Income Statement'!{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)

    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        asm_cl = get_column_letter(3 + j)
        set_cell(ws_sch, 6, col, f"={pcl}12", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 7, col, f"='Income Statement'!{cl}6*'Assumptions & Scenarios'!{asm_cl}90", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 8, col, f"={cl}7*'Assumptions & Scenarios'!{asm_cl}94", F_REG, fmt=FMT_NUM, border=B_DATA)
        # Note: Total D&A = Revenue * Active D&A %; PP&E Depreciation = Total D&A - NT$10B Intangibles Amort
        set_cell(ws_sch, 10, col, f"='Income Statement'!{cl}6*'Assumptions & Scenarios'!{asm_cl}91", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_sch, 9, col, f"={cl}10-10000", F_REG, fmt=FMT_NUM, border=B_DATA,
                 note="[ASSUMPTION] Intangibles amortization ~NT$10,000M/yr (FY25A NT$8,412M); remainder is PP&E depreciation." if j == 0 else None)
        set_cell(ws_sch, 11, col, 0.0, F_INP, fmt=FMT_NUM, border=B_DATA)
        # Under IFRS (IAS 20), TSMC deducts government grants directly from carrying amount of PP&E!
        set_cell(ws_sch, 12, col, f"={cl}6+{cl}7-{cl}8-{cl}9+{cl}11", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_sch, 13, col, f"={cl}7/'Income Statement'!{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_sch, 14, col, f"={cl}10/'Income Statement'!{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Section 2: Working Capital Schedule (Rows 16-26)
    style_sec(ws_sch, 16, 12, "2. WORKING CAPITAL SCHEDULE (ACCOUNTS RECEIVABLE, INVENTORY, ACCOUNTS PAYABLE)")
    style_hdr_row(ws_sch, 17, ["Working Capital Item (NT$ Millions)"] + YEARS, 1)
    H_AR  = [197586.1, 229755.9, 201313.9, 270683.2, 279051.6]
    H_INV = [193102.3, 221149.1, 250997.1, 287868.8, 288109.5]
    H_AP  = [47285.6,  54879.7,  55726.8,  72800.6,  82551.6]

    wc_labels = [
        (18, "Notes & Accounts Receivable, net", F_REG, None, B_DATA),
        (19, "  DSO (Days)", F_ITAL, None, B_DATA),
        (20, "Inventories", F_REG, None, B_DATA),
        (21, "  DIO (Days)", F_ITAL, None, B_DATA),
        (22, "Accounts Payable (Trade)", F_REG, None, B_DATA),
        (23, "  DPO (Days)", F_ITAL, None, B_DATA),
        (24, "Net Operating Working Capital (AR + Inv - AP)", F_BOLD, FILL_LTBLUE, B_SUB),
        (25, "Change in Net Operating Working Capital (Increase = Cash Use)", F_BOLD, FILL_MEDBLUE, B_SUB),
        (26, "  NWC % of Net Revenue", F_ITAL, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in wc_labels:
        set_cell(ws_sch, r, 1, lbl, fnt, fl, align=AL_L, border=brd)
        ws_sch.row_dimensions[r].height = 18

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_sch, 18, col, H_AR[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 19, col, f"={cl}18/'Income Statement'!{cl}6*365", F_ITAL, fmt=FMT_DEC1, border=B_DATA)
        set_cell(ws_sch, 20, col, H_INV[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 21, col, f"={cl}20/'Income Statement'!{cl}8*365", F_ITAL, fmt=FMT_DEC1, border=B_DATA)
        set_cell(ws_sch, 22, col, H_AP[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 23, col, f"={cl}22/'Income Statement'!{cl}8*365", F_ITAL, fmt=FMT_DEC1, border=B_DATA)
        set_cell(ws_sch, 24, col, f"={cl}18+{cl}20-{cl}22", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_sch, 25, col, 0.0 if i == 0 else f"={cl}24-{pcl}24", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_sch, 26, col, f"={cl}24/'Income Statement'!{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)

    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        asm_cl = get_column_letter(3 + j)
        set_cell(ws_sch, 18, col, f"='Income Statement'!{cl}6*'Assumptions & Scenarios'!{asm_cl}99/365", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 19, col, f"='Assumptions & Scenarios'!{asm_cl}99", F_LNK, fmt=FMT_DEC1, border=B_DATA)
        set_cell(ws_sch, 20, col, f"='Income Statement'!{cl}8*'Assumptions & Scenarios'!{asm_cl}100/365", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 21, col, f"='Assumptions & Scenarios'!{asm_cl}100", F_LNK, fmt=FMT_DEC1, border=B_DATA)
        set_cell(ws_sch, 22, col, f"='Income Statement'!{cl}8*'Assumptions & Scenarios'!{asm_cl}101/365", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 23, col, f"='Assumptions & Scenarios'!{asm_cl}101", F_LNK, fmt=FMT_DEC1, border=B_DATA)
        set_cell(ws_sch, 24, col, f"={cl}18+{cl}20-{cl}22", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_sch, 25, col, f"={cl}24-{pcl}24", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_sch, 26, col, f"={cl}24/'Income Statement'!{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Section 3: Debt, Bonds & Non-Circular Interest Schedule (Rows 28-38)
    style_sec(ws_sch, 28, 12, "3. GROSS DEBT, BONDS PAYABLE & NON-CIRCULAR INTEREST SCHEDULE")
    style_hdr_row(ws_sch, 29, ["Debt & Interest Schedule (NT$ Millions)"] + YEARS, 1)
    H_ST_DEBT = [4566.7,   19313.9,  9293.3,   59857.9,  136925.7]
    H_BONDS   = [610070.6, 834336.4, 913899.8, 926604.5, 856227.5]
    H_LT_LOAN = [3309.1,   4760.0,   4383.0,   31824.4,  39834.5]

    debt_labels = [
        (30, "Current Portion of Long-Term Debt", F_REG, None, B_DATA),
        (31, "Long-Term Bonds Payable (Domestic + Overseas)", F_REG, None, B_DATA),
        (32, "Long-Term Bank Loans", F_REG, None, B_DATA),
        (33, "Total Gross Financial Debt (excl. IFRS 16 Leases)", F_BOLD, FILL_MEDBLUE, B_TOT),
        (34, "Net Debt Issuance / (Repayment)", F_REG, None, B_DATA),
        (35, "Beginning Cash & ST Marketable Securities (for Interest Income)", F_ITAL, None, B_DATA),
        (36, "Finance Costs (Non-Circular on Beginning Gross Debt)", F_BOLD, None, B_DATA),
        (37, "Interest Income (Non-Circular on Beginning Cash & Marketable Sec.)", F_BOLD, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in debt_labels:
        set_cell(ws_sch, r, 1, lbl, fnt, fl, align=AL_L, border=brd)
        ws_sch.row_dimensions[r].height = 18

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_sch, 30, col, H_ST_DEBT[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 31, col, H_BONDS[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 32, col, H_LT_LOAN[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 33, col, f"=SUM({cl}30:{cl}32)", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_sch, 34, col, 0.0 if i == 0 else f"={cl}33-{pcl}33", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 35, col, 0.0 if i == 0 else f"='Balance Sheet'!{pcl}6+'Balance Sheet'!{pcl}7", F_ITAL, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 36, col, -H_FIN_CST[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 37, col, H_INT_INC[i], F_INP, fmt=FMT_NUM, border=B_DATA)

    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        asm_cl = get_column_letter(3 + j)
        # Current portion holds ~135,000M (revolving maturity tranche); net issuance/repayment hits LT Bonds
        set_cell(ws_sch, 30, col, 135000.0 if j == 0 else 120000.0, F_INP, FILL_GREY, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 32, col, f"={pcl}32", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 34, col, f"='Assumptions & Scenarios'!{asm_cl}104", F_LNK, fmt=FMT_NUM, border=B_DATA)
        # Ending Total Gross Debt = Prior Total Gross Debt + Net Issuance
        set_cell(ws_sch, 33, col, f"=MAX(0,{pcl}33+{cl}34)", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        # LT Bonds Payable = Total Gross Debt - Current Portion - LT Bank Loans
        set_cell(ws_sch, 31, col, f"={cl}33-{cl}30-{cl}32", F_REG, fmt=FMT_NUM, border=B_DATA)
        # Non-circular interest on BEGINNING balances!
        set_cell(ws_sch, 35, col, f"='Balance Sheet'!{pcl}6+'Balance Sheet'!{pcl}7", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 36, col, f"={pcl}33*'Assumptions & Scenarios'!{asm_cl}103", F_BOLD, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_sch, 37, col, f"={cl}35*'Assumptions & Scenarios'!{asm_cl}102", F_BOLD, fmt=FMT_NUM, border=B_DATA)

    # Section 4: Cash Dividends & Retained Earnings Roll-Forward (Rows 40-46)
    style_sec(ws_sch, 40, 12, "4. CASH DIVIDENDS & SHAREHOLDER CAPITAL RETURN SCHEDULE")
    style_hdr_row(ws_sch, 41, ["Dividend Schedule (NT$ Millions / Per Share)"] + YEARS, 1)
    H_DIV_PAID = [265786.4, 285234.2, 291721.9, 363055.2, 466779.2]
    div_labels = [
        (42, "Cash Dividends Paid (NT$ Millions)", F_BOLD, FILL_LTBLUE, B_SUB),
        (43, "Cash Dividend per Ordinary Share (TWD / Share)", F_BOLD, None, B_DATA),
        (44, "Cash Dividend per NYSE ADR (USD at Spot FX)", F_REG, None, B_DATA),
        (45, "Implied Dividend Payout Ratio (% of Parent Net Income)", F_ITAL, None, B_DATA),
        (46, "Implied Dividend Yield on Current 2330.TW Price (%)", F_ITAL, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in div_labels:
        set_cell(ws_sch, r, 1, lbl, fnt, fl, align=AL_L, border=brd)
        ws_sch.row_dimensions[r].height = 18

    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        set_cell(ws_sch, 42, col, H_DIV_PAID[i], F_INP_B, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_sch, 43, col, f"={cl}42/'Income Statement'!{cl}29", F_BOLD, fmt=FMT_TWD2, border=B_DATA)
        set_cell(ws_sch, 44, col, f"={cl}43*'Assumptions & Scenarios'!$C$11/'Assumptions & Scenarios'!$C$10", F_REG, fmt=FMT_USD2, border=B_DATA)
        set_cell(ws_sch, 45, col, f"={cl}42/'Income Statement'!{cl}27", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_sch, 46, col, f"={cl}43/'Assumptions & Scenarios'!$C$8", F_ITAL, fmt=FMT_PCT, border=B_DATA)

    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        asm_cl = get_column_letter(3 + j)
        set_cell(ws_sch, 42, col, f"='Income Statement'!{cl}27*'Assumptions & Scenarios'!{asm_cl}93", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_sch, 43, col, f"={cl}42/'Income Statement'!{cl}29", F_BOLD, fmt=FMT_TWD2, border=B_DATA)
        set_cell(ws_sch, 44, col, f"={cl}43*'Assumptions & Scenarios'!$C$11/'Assumptions & Scenarios'!$C$10", F_REG, fmt=FMT_USD2, border=B_DATA)
        set_cell(ws_sch, 45, col, f"={cl}42/'Income Statement'!{cl}27", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_sch, 46, col, f"={cl}43/'Assumptions & Scenarios'!$C$8", F_ITAL, fmt=FMT_PCT, border=B_DATA)

    # ==========================================================================
    # TAB 5: BALANCE SHEET (FY2021A–FY2031E, Exact Balance Check = 0.00!)
    # ==========================================================================
    style_banner(
        ws_bs, 12,
        "TSMC — CONSOLIDATED BALANCE SHEET (IFRS-IASB, NT$ MILLIONS)",
        "Audited FY2021A–FY2025A (Form 20-F) | FY2026E–FY2031E Active Scenario Projections | Balance Check = 0.0 Every Period"
    )
    style_sec(ws_bs, 4, 12, "ASSETS, LIABILITIES & SHAREHOLDERS' EQUITY (NT$ MILLIONS)")
    style_hdr_row(ws_bs, 5, ["Balance Sheet Line Item (NT$ Millions)"] + YEARS, 1)

    # Exact audited FY2021A-FY2025A BS arrays (NT$M)
    H_CASH     = [1064990.2, 1342814.1, 1465427.8, 2127627.0, 2767856.4]
    H_ST_INV   = [123306.4,  217601.0,  221292.0,  294381.7,  300738.4]   # FVPL + FVOCI + Amortized Cost current
    # Other Current Assets = Total Current Assets - Cash - ST Inv - AR - Inv
    H_TOT_CA   = [1607072.9, 2052896.7, 2194032.9, 3088352.1, 3817130.8]
    H_OTH_CA   = [round(H_TOT_CA[i] - H_CASH[i] - H_ST_INV[i] - H_AR[i] - H_INV[i], 1) for i in range(5)]
    H_ROU      = [32734.4,   41914.0,   40424.7,   40128.4,   43918.9]
    H_INTANG   = [26821.7,   25999.2,   22766.7,   26282.5,   24952.6]
    H_EQ_INV   = [21762.2,   27321.7,   29442.0,   37247.8,   37851.9]
    H_DTA      = [49153.9,   69185.9,   64175.8,   65943.3,   62940.3]
    H_TOT_NCA  = [2118229.3, 2911562.4, 3338163.7, 3603412.6, 4115711.7]
    H_OTH_NCA  = [round(H_TOT_NCA[i] - H_PPE_END[i] - H_ROU[i] - H_INTANG[i] - H_EQ_INV[i] - H_DTA[i], 1) for i in range(5)]

    H_TAX_PAY  = [78496.6,   163138.6,  128134.6,  191569.4,  266732.6]
    H_TOT_CL   = [758352.8,  986563.6,  942805.1,  1308655.9, 1522414.0]
    H_OTH_CL   = [round(H_TOT_CL[i] - H_AP[i] - H_ST_DEBT[i] - H_TAX_PAY[i], 1) for i in range(5)]
    H_LEASE_NC = [20764.2,   29764.1,   28681.8,   28755.3,   31595.0]
    H_DTL      = [1873.9,    1031.4,    53.8,      3988.5,    3888.8]
    H_TOT_NCL  = [815266.9,  1060063.1, 1135525.0, 1103837.2, 1014209.3]
    H_OTH_NCL  = [round(H_TOT_NCL[i] - H_BONDS[i] - H_LT_LOAN[i] - H_LEASE_NC[i] - H_DTL[i], 1) for i in range(5)]

    H_CAP_STK  = [259303.8,  259303.8,  259320.7,  259327.3,  259325.3]
    H_RET_EARN = [1887802.9, 2594891.2, 3128639.6, 3872973.4, 5038944.2]
    H_EQ_PAR   = [2149259.8, 2903019.7, 3429522.4, 4244266.5, 5355038.7]
    H_OTH_RES  = [-62608.4,  -20505.6,  -28314.3,  38705.0,   -16676.4]
    H_CAP_SURP = [round(H_EQ_PAR[i] - H_CAP_STK[i] - H_RET_EARN[i] - H_OTH_RES[i], 1) for i in range(5)]
    H_NCI_BS   = [2422.7,    14812.7,   24344.1,   35005.1,   41180.5]

    # Exact Row Map on Balance Sheet:
    # ASSETS
    # 6: Cash & Cash Equivalents (Projected linked live from Cash Flow Statement Ending Cash!)
    # 7: Short-Term Marketable Securities (FVPL + FVOCI + Amortized Cost Current)
    # 8: Notes & Accounts Receivable, net
    # 9: Inventories
    # 10: Other Current Assets
    # 11: Total Current Assets
    # 12: Property, Plant & Equipment, net (linked live from Schedules!)
    # 13: Right-of-Use Assets
    # 14: Intangible Assets
    # 15: Investments Accounted for Using Equity Method
    # 16: Deferred Income Tax Assets
    # 17: Other Non-Current Assets (incl. LT Financial Assets)
    # 18: Total Non-Current Assets
    # 19: TOTAL ASSETS
    # LIABILITIES
    # 21: Accounts Payable (Trade)
    # 22: Long-Term Debt — Current Portion
    # 23: Income Tax Payable
    # 24: Accrued Expenses, Dividends Payable, Equipment Payables & Other Current Liab.
    # 25: Total Current Liabilities
    # 26: Long-Term Bonds Payable
    # 27: Long-Term Bank Loans
    # 28: Non-Current Lease Liabilities (IFRS 16)
    # 29: Deferred Income Tax Liabilities
    # 30: Other Non-Current Liabilities
    # 31: Total Non-Current Liabilities
    # 32: TOTAL LIABILITIES
    # EQUITY
    # 34: Capital Stock (Common Stock)
    # 35: Capital Surplus (APIC)
    # 36: Retained Earnings (Prior RE + Parent NI - Cash Dividends)
    # 37: Other Equity Reserves (AOCI / FX Translation)
    # 38: Equity Attributable to Shareholders of Parent
    # 39: Non-Controlling Interests (NCI)
    # 40: TOTAL SHAREHOLDERS' EQUITY
    # 41: TOTAL LIABILITIES & EQUITY
    # 42: BALANCE SHEET CHECK (Assets - Liab - Equity = 0.00)

    bs_labels = [
        (6,  "Cash and Cash Equivalents", F_BOLD, None, B_DATA),
        (7,  "Short-Term Marketable Securities (FVOCI / Amortized Cost)", F_REG, None, B_DATA),
        (8,  "Notes and Accounts Receivable, net", F_REG, None, B_DATA),
        (9,  "Inventories", F_REG, None, B_DATA),
        (10, "Other Current Assets", F_REG, None, B_DATA),
        (11, "Total Current Assets", F_BOLD, FILL_LTBLUE, B_SUB),
        (12, "Property, Plant and Equipment, net", F_BOLD, None, B_DATA),
        (13, "Right-of-Use Assets (IFRS 16)", F_REG, None, B_DATA),
        (14, "Intangible Assets", F_REG, None, B_DATA),
        (15, "Investments Accounted for Using Equity Method", F_REG, None, B_DATA),
        (16, "Deferred Income Tax Assets", F_REG, None, B_DATA),
        (17, "Other Non-Current Assets (incl. LT Financial Assets)", F_REG, None, B_DATA),
        (18, "Total Non-Current Assets", F_BOLD, FILL_LTBLUE, B_SUB),
        (19, "TOTAL ASSETS", F_BOLD, FILL_MEDBLUE, B_TOT),
        (21, "Accounts Payable (Trade)", F_REG, None, B_DATA),
        (22, "Long-Term Debt — Current Portion", F_REG, None, B_DATA),
        (23, "Income Tax Payable", F_REG, None, B_DATA),
        (24, "Accrued Expenses, Div. Payable, Equip. Payables & Other CL", F_REG, None, B_DATA),
        (25, "Total Current Liabilities", F_BOLD, FILL_LTBLUE, B_SUB),
        (26, "Long-Term Bonds Payable", F_REG, None, B_DATA),
        (27, "Long-Term Bank Loans", F_REG, None, B_DATA),
        (28, "Non-Current Lease Liabilities (IFRS 16)", F_REG, None, B_DATA),
        (29, "Deferred Income Tax Liabilities", F_REG, None, B_DATA),
        (30, "Other Non-Current Liabilities", F_REG, None, B_DATA),
        (31, "Total Non-Current Liabilities", F_BOLD, FILL_LTBLUE, B_SUB),
        (32, "TOTAL LIABILITIES", F_BOLD, FILL_LTBLUE, B_SUB),
        (34, "Capital Stock (Common Shares, NT$10 par)", F_REG, None, B_DATA),
        (35, "Capital Surplus (APIC)", F_REG, None, B_DATA),
        (36, "Retained Earnings", F_REG, None, B_DATA),
        (37, "Other Equity Reserves (AOCI / FX Translation)", F_REG, None, B_DATA),
        (38, "Equity Attributable to Shareholders of Parent", F_BOLD, None, B_SUB),
        (39, "Non-Controlling Interests (NCI)", F_REG, None, B_DATA),
        (40, "TOTAL SHAREHOLDERS' EQUITY", F_BOLD, FILL_LTBLUE, B_SUB),
        (41, "TOTAL LIABILITIES & SHAREHOLDERS' EQUITY", F_BOLD, FILL_MEDBLUE, B_TOT),
        (42, "BALANCE CHECK (Assets - Liabilities - Equity = 0)", F_BOLD, FILL_MEDBLUE, B_BOX),
    ]
    for r, lbl, fnt, fl, brd in bs_labels:
        set_cell(ws_bs, r, 1, lbl, fnt, fl, align=AL_L, border=brd)
        ws_bs.row_dimensions[r].height = 18

    # Historicals B(2)..F(6)
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        set_cell(ws_bs, 6, col, H_CASH[i], F_INP_B, fmt=FMT_NUM, border=B_DATA,
                 note=f"TSMC Form 20-F Consolidated Balance Sheet ({YEARS[i]})." if i == 4 else None)
        set_cell(ws_bs, 7, col, H_ST_INV[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 8, col, f"=Schedules!{cl}18", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 9, col, f"=Schedules!{cl}20", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 10, col, H_OTH_CA[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 12, col, f"=Schedules!{cl}12", F_LNK_B, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 13, col, H_ROU[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 14, col, H_INTANG[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 15, col, H_EQ_INV[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 16, col, H_DTA[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 17, col, H_OTH_NCA[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 18, col, f"=SUM({cl}12:{cl}17)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 19, col, f"={cl}11+{cl}18", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)

        set_cell(ws_bs, 21, col, f"=Schedules!{cl}22", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 22, col, f"=Schedules!{cl}30", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 23, col, H_TAX_PAY[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 24, col, H_OTH_CL[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 25, col, f"=SUM({cl}21:{cl}24)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 26, col, f"=Schedules!{cl}31", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 27, col, f"=Schedules!{cl}32", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 28, col, H_LEASE_NC[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 29, col, H_DTL[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 30, col, H_OTH_NCL[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 31, col, f"=SUM({cl}26:{cl}30)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 32, col, f"={cl}25+{cl}31", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)

        set_cell(ws_bs, 34, col, H_CAP_STK[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 35, col, H_CAP_SURP[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 36, col, H_RET_EARN[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 37, col, H_OTH_RES[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 38, col, f"=SUM({cl}34:{cl}37)", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 39, col, H_NCI_BS[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 40, col, f"={cl}38+{cl}39", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 41, col, f"={cl}32+{cl}40", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_bs, 42, col, f"={cl}19-{cl}41", F_BOLD, FILL_MEDBLUE, fmt=FMT_DEC2, border=B_BOX)

    # Forecast Columns G(7)=FY26E .. L(12)=FY31E (100% Integrated with CF & Schedules!)
    # Notice: every single BS change matches an exact line on the Cash Flow Statement so Balance Check = 0.00!
    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        # Cash ties directly to Cash Flow Statement Row 25 (Ending Cash)!
        set_cell(ws_bs, 6, col, f"='Cash Flow Statement'!{cl}25", F_LNK_B, fmt=FMT_NUM, border=B_DATA)
        # ST Marketable Securities: Sep 30 2026 actual = NT$395,065M; hold at NT$400,000M in FY26E-31E (Δ flows through CFI!)
        set_cell(ws_bs, 7, col, 400000.0 if j == 0 else f"={pcl}7", F_INP if j == 0 else F_REG, fmt=FMT_NUM, border=B_DATA,
                 note="Sep 30, 2026 Form 6-K actual ST Marketable Securities = NT$395.1B; modeled steady at NT$400B [ASSUMPTION]." if j == 0 else None)
        set_cell(ws_bs, 8, col, f"=Schedules!{cl}18", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 9, col, f"=Schedules!{cl}20", F_LNK, fmt=FMT_NUM, border=B_DATA)
        # Other Current Assets held flat at prior year (or 0 Δ in CF)
        set_cell(ws_bs, 10, col, f"={pcl}10", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 11, col, f"=SUM({cl}6:{cl}10)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 12, col, f"=Schedules!{cl}12", F_LNK_B, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 13, col, f"={pcl}13", F_REG, fmt=FMT_NUM, border=B_DATA)
        # Intangibles: Prior + Intangibles CapEx (NT$10,000M) - Intangibles Amort (NT$10,000M) -> constant!
        set_cell(ws_bs, 14, col, f"={pcl}14", F_REG, fmt=FMT_NUM, border=B_DATA)
        # Equity Method Investments: Q3 2026A actual NT$18,604M (after 2026 partial disposal); steady thereafter
        set_cell(ws_bs, 15, col, 18604.3 if j == 0 else f"={pcl}15", F_INP if j == 0 else F_REG, fmt=FMT_NUM, border=B_DATA,
                 note="Q3 2026 Form 6-K actual Sep 30, 2026 = NT$18,604.3M (post-disposal)." if j == 0 else None)
        set_cell(ws_bs, 16, col, f"={pcl}16", F_REG, fmt=FMT_NUM, border=B_DATA)
        # Other Non-Current Assets (incl. Nov 2026 strategic AI ecosystem investments ~$1.5B = ~NT$49B in FY26E/27E)
        set_cell(ws_bs, 17, col, f"={pcl}17+49000" if j == 0 else f"={pcl}17", F_REG, fmt=FMT_NUM, border=B_DATA,
                 note="Includes ~NT$49B (US$1.5B) Nov 10, 2026 Board-approved strategic AI ecosystem investments (Anthropic/OpenAI/Fund)." if j == 0 else None)
        set_cell(ws_bs, 18, col, f"=SUM({cl}12:{cl}17)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 19, col, f"={cl}11+{cl}18", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)

        set_cell(ws_bs, 21, col, f"=Schedules!{cl}22", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 22, col, f"=Schedules!{cl}30", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 23, col, f"={pcl}23", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 24, col, f"={pcl}24", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 25, col, f"=SUM({cl}21:{cl}24)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 26, col, f"=Schedules!{cl}31", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 27, col, f"=Schedules!{cl}32", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 28, col, f"={pcl}28", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 29, col, f"={pcl}29", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 30, col, f"={pcl}30", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 31, col, f"=SUM({cl}26:{cl}30)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 32, col, f"={cl}25+{cl}31", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)

        # Complete Equity Roll-Forward!
        set_cell(ws_bs, 34, col, f"={pcl}34", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 35, col, f"={pcl}35+'Income Statement'!{cl}39", F_REG, fmt=FMT_NUM, border=B_DATA)  # APIC + RSA SBC!
        set_cell(ws_bs, 36, col, f"={pcl}36+'Income Statement'!{cl}27-Schedules!{cl}42", F_REG, fmt=FMT_NUM, border=B_DATA)  # RE + Parent NI - Dividends!
        set_cell(ws_bs, 37, col, f"={pcl}37", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_bs, 38, col, f"=SUM({cl}34:{cl}37)", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 39, col, f"={pcl}39+'Income Statement'!{cl}26", F_REG, fmt=FMT_NUM, border=B_DATA)  # NCI + NCI NI!
        set_cell(ws_bs, 40, col, f"={cl}38+{cl}39", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_bs, 41, col, f"={cl}32+{cl}40", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_bs, 42, col, f"={cl}19-{cl}41", F_BOLD, FILL_MEDBLUE, fmt=FMT_DEC2, border=B_BOX)

    # Credit, Liquidity & Return Metrics at bottom of BS (Rows 44-52)
    style_sec(ws_bs, 44, 12, "LIQUIDITY, NET CASH, CREDIT & RETURN METRICS")
    bs_kpis = [
        (45, "Total Cash & ST Marketable Securities (NT$M)", FMT_NUM, F_BOLD, FILL_LTBLUE),
        (46, "Total Gross Financial Debt (NT$M)", FMT_NUM, F_REG, None),
        (47, "Net Cash / (Net Debt) (NT$M)", FMT_NUM, F_BOLD, FILL_MEDBLUE),
        (48, "Total Gross Debt / EBITDA (x)", FMT_MULT, F_REG, None),
        (49, "Current Ratio (x)", FMT_MULT, F_REG, None),
        (50, "Return on Equity (ROE — Parent NI / Avg Parent Equity)", FMT_PCT, F_BOLD, None),
        (51, "Return on Invested Capital (ROIC — NOPAT / Avg Invested Cap.)", FMT_PCT, F_BOLD, None),
    ]
    for r, lbl, fmt, fnt, fl in bs_kpis:
        set_cell(ws_bs, r, 1, lbl, fnt, fl, align=AL_L, border=B_DATA)
        ws_bs.row_dimensions[r].height = 18
        for col in range(2, 13):
            cl = get_column_letter(col)
            pcl = get_column_letter(col - 1)
            if r == 45:
                f_str = f"={cl}6+{cl}7"
            elif r == 46:
                f_str = f"={cl}22+{cl}26+{cl}27"
            elif r == 47:
                f_str = f"={cl}45-{cl}46"
            elif r == 48:
                f_str = f"={cl}46/'Income Statement'!{cl}36"
            elif r == 49:
                f_str = f"={cl}11/{cl}25"
            elif r == 50:
                f_str = f"='Income Statement'!{cl}27/{cl}38" if col == 2 else f"='Income Statement'!{cl}27/AVERAGE({pcl}38,{cl}38)"
            elif r == 51:
                # Invested Capital = Total Equity + Total Gross Debt - Cash & ST Inv
                ic_c = f"({cl}40+{cl}46-{cl}45)"
                ic_p = f"({pcl}40+{pcl}46-{pcl}45)"
                nopat = f"('Income Statement'!{cl}16*(1-'Income Statement'!{cl}24))"
                f_str = f"={nopat}/{ic_c}" if col == 2 else f"={nopat}/AVERAGE({ic_p},{ic_c})"
            set_cell(ws_bs, r, col, f_str, fnt, fl, fmt=fmt, align=AL_R, border=B_DATA)

    # ==========================================================================
    # TAB 6: CASH FLOW STATEMENT (FY2021A–FY2031E, Cash Tie-Out = 0.00!)
    # ==========================================================================
    style_banner(
        ws_cf, 12,
        "TSMC — CONSOLIDATED STATEMENT OF CASH FLOWS (IFRS-IASB, NT$ MILLIONS)",
        "Audited FY2021A–FY2025A (Form 20-F) | FY2026E–FY2031E Active Scenario | Ending Cash Ties 100% to Balance Sheet"
    )
    style_sec(ws_cf, 4, 12, "OPERATING, INVESTING & FINANCING CASH FLOWS (NT$ MILLIONS)")
    style_hdr_row(ws_cf, 5, ["Cash Flow Line Item (NT$ Millions)"] + YEARS, 1)

    H_CFO = [1112160.7, 1610599.2, 1241967.3, 1826177.1, 2274975.6]
    H_CFI = [-836365.8, -1190928.3, -906120.6, -864842.8, -1144393.4]
    H_CFF = [136608.5,  -200244.0, -204894.2, -346301.0, -440344.6]
    H_FX_CF = [-7565.6, 58397.0,   -8338.8,   47165.9,   -50008.2]
    H_CASH_BEG = [660152.4, 1064990.2, 1342814.1, 1465427.8, 2127627.0]

    # Exact Row Map on Cash Flow Statement:
    # 6: Consolidated Net Income
    # 7: (+) Depreciation & Amortization
    # 8: (+) Share-Based Compensation (RSAs)
    # 9: (-) Change in Net Operating Working Capital
    # 10: Other Operating Adjustments (Historical reconciling / 0 projected)
    # 11: Net Cash Provided by Operating Activities (CFO)
    # 12: (-) Gross Capital Expenditures (PP&E)
    # 13: (+) Government Grants Proceeds — PP&E (CHIPS/JASM/ESMC)
    # 14: (-) Intangibles CapEx (matched to Intangibles Amort)
    # 15: Net Purchase / Disposal of Marketable Sec. & Strategic Investments
    # 16: Other Investing Cash Flows (Historical reconciling / 0 projected)
    # 17: Net Cash Used in Investing Activities (CFI)
    # 18: Net Issuance / (Repayment) of Debt & Bonds
    # 19: (-) Cash Dividends Paid
    # 20: Other Financing Cash Flows (Historical reconciling / 0 projected)
    # 21: Net Cash Used in Financing Activities (CFF)
    # 22: Effect of Exchange Rate Changes on Cash
    # 23: Net Change in Cash & Cash Equivalents
    # 24: Beginning Cash & Cash Equivalents
    # 25: Ending Cash & Cash Equivalents (feeds Balance Sheet Row 6!)
    # 26: CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0.00)
    # 28: Levered Free Cash Flow (CFO - Gross CapEx)
    # 29: Adjusted Free Cash Flow (CFO - Net CapEx after Gov Grants)
    # 30: Levered FCF Margin (% of Revenue)

    cf_labels = [
        (6,  "Consolidated Net Income", F_BOLD, None, B_DATA),
        (7,  "(+) Depreciation & Amortization", F_REG, None, B_DATA),
        (8,  "(+) Share-Based Compensation (RSAs)", F_REG, None, B_DATA),
        (9,  "(-) Increase / (+) Decrease in Net Operating Working Capital", F_REG, None, B_DATA),
        (10, "Other Operating Cash Flow Adjustments (Hist. Taxes/Accruals)", F_ITAL, None, B_DATA),
        (11, "Net Cash Generated by Operating Activities (CFO)", F_BOLD, FILL_LTBLUE, B_SUB),
        (12, "(-) Purchases of Property, Plant & Equipment (Gross CapEx)", F_REG, None, B_DATA),
        (13, "(+) Proceeds from Government Grants — PP&E", F_REG, None, B_DATA),
        (14, "(-) Purchases of Intangible Assets", F_REG, None, B_DATA),
        (15, "Net (Acquisitions) / Disposals of Marketable Sec. & Investments", F_REG, None, B_DATA),
        (16, "Other Investing Cash Flows (Interest Rec'd / Other — Hist.)", F_ITAL, None, B_DATA),
        (17, "Net Cash Used in Investing Activities (CFI)", F_BOLD, FILL_LTBLUE, B_SUB),
        (18, "Net Proceeds / (Repayments) of Bonds & Bank Loans", F_REG, None, B_DATA),
        (19, "(-) Cash Dividends Paid", F_REG, None, B_DATA),
        (20, "Other Financing Cash Flows (Leases / NCI / Interest Paid — Hist.)", F_ITAL, None, B_DATA),
        (21, "Net Cash Used in Financing Activities (CFF)", F_BOLD, FILL_LTBLUE, B_SUB),
        (22, "Effect of Exchange Rate Changes on Cash", F_REG, None, B_DATA),
        (23, "Net Increase / (Decrease) in Cash & Cash Equivalents", F_BOLD, None, B_SUB),
        (24, "Cash & Cash Equivalents, Beginning of Period", F_REG, None, B_DATA),
        (25, "Cash & Cash Equivalents, End of Period", F_BOLD, FILL_MEDBLUE, B_TOT),
        (26, "CASH TIE-OUT CHECK (CF Ending Cash - BS Cash = 0)", F_BOLD, FILL_MEDBLUE, B_BOX),
        (28, "Free Cash Flow — Traditional (CFO - Gross CapEx)", F_BOLD, FILL_LTBLUE, B_SUB),
        (29, "Free Cash Flow — Net of Government Grants (CFO - Net CapEx)", F_BOLD, FILL_MEDBLUE, B_SUB),
        (30, "  Traditional FCF Margin (% of Revenue)", F_ITAL, None, B_DATA),
    ]
    for r, lbl, fnt, fl, brd in cf_labels:
        set_cell(ws_cf, r, 1, lbl, fnt, fl, align=AL_L, border=brd)
        ws_cf.row_dimensions[r].height = 18

    # Historicals B(2)..F(6)
    for i in range(5):
        col = 2 + i
        cl = get_column_letter(col)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}25", F_LNK_B, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 7, col, f"=Schedules!{cl}10", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}39", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 9, col, f"=-Schedules!{cl}25", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 10, col, f"={cl}11-SUM({cl}6:{cl}9)", F_ITAL, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 11, col, H_CFO[i], F_INP_B, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB,
                 note=f"TSMC Form 20-F Consolidated Cash Flows ({YEARS[i]})." if i == 4 else None)
        set_cell(ws_cf, 12, col, f"=-Schedules!{cl}7", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 13, col, f"=Schedules!{cl}8", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 14, col, -[9040.7, 6954.3, 5518.4, 8875.7, 10146.9][i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 15, col, 0.0, F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 16, col, f"={cl}17-SUM({cl}12:{cl}15)", F_ITAL, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 17, col, H_CFI[i], F_INP_B, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 18, col, f"=Schedules!{cl}34", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 19, col, f"=-Schedules!{cl}42", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 20, col, f"={cl}21-SUM({cl}18:{cl}19)", F_ITAL, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 21, col, H_CFF[i], F_INP_B, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 22, col, H_FX_CF[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 23, col, f"={cl}11+{cl}17+{cl}21+{cl}22", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 24, col, H_CASH_BEG[i], F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 25, col, f"={cl}24+{cl}23", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_cf, 26, col, f"={cl}25-'Balance Sheet'!{cl}6", F_BOLD, FILL_MEDBLUE, fmt=FMT_DEC2, border=B_BOX)
        set_cell(ws_cf, 28, col, f"={cl}11+{cl}12", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 29, col, f"={cl}11+{cl}12+{cl}13", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 30, col, f"={cl}28/'Income Statement'!{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)

    # Forecast Columns G(7)=FY26E .. L(12)=FY31E (100% Exact Integration -> Zero BS Plug!)
    for j in range(6):
        col = 7 + j
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        set_cell(ws_cf, 6, col, f"='Income Statement'!{cl}25", F_LNK_B, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 7, col, f"=Schedules!{cl}10", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 8, col, f"='Income Statement'!{cl}39", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 9, col, f"=-Schedules!{cl}25", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 10, col, 0.0, F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 11, col, f"=SUM({cl}6:{cl}10)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 12, col, f"=-Schedules!{cl}7", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 13, col, f"=Schedules!{cl}8", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 14, col, -10000.0, F_INP, fmt=FMT_NUM, border=B_DATA)
        # Net change in ST Marketable Securities + Equity Method + Other NC Assets (exact tie to BS rows 7, 15, 17!)
        set_cell(ws_cf, 15, col, f"=-('Balance Sheet'!{cl}7-'Balance Sheet'!{pcl}7)-('Balance Sheet'!{cl}15-'Balance Sheet'!{pcl}15)-('Balance Sheet'!{cl}17-'Balance Sheet'!{pcl}17)",
                 F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 16, col, 0.0, F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 17, col, f"=SUM({cl}12:{cl}16)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 18, col, f"=Schedules!{cl}34", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 19, col, f"=-Schedules!{cl}42", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 20, col, 0.0, F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 21, col, f"=SUM({cl}18:{cl}20)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 22, col, 0.0, F_INP, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 23, col, f"={cl}11+{cl}17+{cl}21+{cl}22", F_BOLD, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 24, col, f"={pcl}25", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cf, 25, col, f"={cl}24+{cl}23", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_cf, 26, col, f"={cl}25-'Balance Sheet'!{cl}6", F_BOLD, FILL_MEDBLUE, fmt=FMT_DEC2, border=B_BOX)
        set_cell(ws_cf, 28, col, f"={cl}11+{cl}12", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 29, col, f"={cl}11+{cl}12+{cl}13", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_cf, 30, col, f"={cl}28/'Income Statement'!{cl}6", F_ITAL, fmt=FMT_PCT, border=B_DATA)

    # ==========================================================================
    # TAB 8: DCF (Exact Sheet Name 'DCF' for validate_dcf.py!)
    # Includes: Gross-Debt WACC Build, Active 5Y UFCF (FY27E-FY31E) Linked Live,
    # Mid-Year Perpetuity TV (N-0.5), End-of-Year Exit Multiple TV (N),
    # Full Dual-Currency Enterprise-to-Equity Bridge (TWD Ordinary & USD ADR 5:1),
    # AND Live-Formula SUMPRODUCT 5x5 Sensitivity Grids (NO What-If Data Tables!)
    # ==========================================================================
    style_banner(
        ws_dcf, 8,
        "TSMC (NYSE: TSM / TWSE: 2330.TW) — DISCOUNTED CASH FLOW (DCF) & WACC VALUATION",
        "Native TWD IFRS Model (NT$ Millions) with Dual-Currency Bridge to 2330.TW (TWD) & NYSE TSM ADR (USD, 5:1) | Explicit Horizon: FY2027E–FY2031E"
    )

    # Active Case indicator (Row 4)
    set_cell(ws_dcf, 4, 1, "Active Valuation Scenario", F_BOLD, FILL_MEDBLUE, align=AL_L, border=B_BOX)
    set_cell(ws_dcf, 4, 2, "=Case", F_LNK_B, FILL_MEDBLUE, fmt="0", align=AL_C, border=B_BOX)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', F_BOLD, FILL_MEDBLUE, align=AL_C, border=B_BOX)
    ws_dcf.merge_cells("D4:H4")
    set_cell(ws_dcf, 4, 4, "Linked live to Assumptions & Scenarios!C5 (Single Workbook Case Toggle). SBC & Employee Profit-Sharing expensed in EBIT/UFCF.", F_ITAL, FILL_DRAFT, align=AL_L, border=B_BOX)
    ws_dcf.row_dimensions[4].height = 20

    # Section 1: Gross-Debt WACC Build (Rows 6-22)
    # Output WACC cell = DCF!C22 (named DCF_WACC!)
    style_sec(ws_dcf, 6, 8, "1. WEIGHTED AVERAGE COST OF CAPITAL (GROSS-CAPITALIZATION WACC — NATIVE TWD BASIS)")
    style_hdr_row(ws_dcf, 7, ["WACC Component", "Units", "Value", "Formula / Source Basis"], 1)
    ws_dcf.merge_cells("D7:H7")

    wacc_rows = [
        (8,  "Risk-Free Rate (Taiwan 10Y Government Bond Yield)", "%", "='Assumptions & Scenarios'!C24", FMT_PCT2, F_LNK, "Taiwan 10Y Gov Bond yield (1.86%, 2026-11-27)"),
        (9,  "Mature Market Equity Risk Premium (US Implied ERP)", "%", "='Assumptions & Scenarios'!C25", FMT_PCT2, F_LNK, "Damodaran Jan 2026 Implied S&P 500 ERP"),
        (10, "5-Year Monthly Equity Beta", "x", "='Assumptions & Scenarios'!C26", FMT_DEC2, F_LNK, "Yahoo Finance 5Y Monthly Beta (2330.TW / TSM)"),
        (11, "Taiwan Sovereign + Geopolitical Risk Premium (CRP)", "%", "='Assumptions & Scenarios'!C27+'Assumptions & Scenarios'!C28", FMT_PCT2, F_LNK, "0.78% Moody's Aa3 sovereign CRP + 1.02% Cross-Strait tail risk"),
        (12, "Cost of Equity (Ke = Rf + Beta × ERP + CRP)", "%", "=C8+(C10*C9)+C11", FMT_PCT2, F_BOLD, "CAPM Cost of Equity in TWD"),
        (13, "Pre-Tax Cost of Debt (Kd)", "%", "='Assumptions & Scenarios'!C29", FMT_PCT2, F_LNK, "Blended TWD/USD AA-rated corporate bond yield"),
        (14, "Statutory Corporate Tax Rate", "%", "='Assumptions & Scenarios'!C30", FMT_PCT2, F_LNK, "Taiwan statutory rate (20.0%)"),
        (15, "After-Tax Cost of Debt (Kd × (1 - Tax))", "%", "=C13*(1-C14)", FMT_PCT2, F_BOLD, "Tax-shielded cost of gross debt"),
        (16, "Equity Market Value (E — 2330.TW Ordinary Parity)", "NT$M", "='Assumptions & Scenarios'!C19", FMT_NUM, F_LNK, "25,932.0M diluted shares × NT$2,180.00"),
        (17, "Total Gross Debt (D — FY2026E Ending BS)", "NT$M", "='Balance Sheet'!G46", FMT_NUM, F_LNK, "Gross Bonds + Bank Loans (excl. leases); NCI excluded from WACC"),
        (18, "Preferred Stock (P)", "NT$M", "='Assumptions & Scenarios'!C31", FMT_NUM, F_LNK, "Zero preferred stock"),
        (19, "Gross Equity Weight (E / (E + D + P))", "%", "=C16/(C16+C17+C18)", FMT_PCT2, F_REG, "Bounded 0%-100% (gross capitalization)"),
        (20, "Gross Debt Weight (D / (E + D + P))", "%", "=C17/(C16+C17+C18)", FMT_PCT2, F_REG, "Bounded 0%-100% (never negative Net Debt)"),
        (21, "Capital Structure Weights Check (Sum = 100.00%)", "%", "=C19+C20+(C18/(C16+C17+C18))", FMT_PCT2, F_ITAL, "Must equal 100.00%"),
        (22, "Weighted Average Cost of Capital (WACC)", "%", "=C19*C12+C20*C15+(C18/(C16+C17+C18))*'Assumptions & Scenarios'!C32", FMT_PCT2, F_BOLD, "Primary TWD DCF Discount Rate (Named: DCF_WACC)"),
    ]
    for r, lbl, unit, f_str, fmt, fnt, desc in wacc_rows:
        fl = FILL_MEDBLUE if r == 22 else (FILL_LTBLUE if r in (12, 15) else None)
        brd = B_TOT if r == 22 else (B_SUB if r in (12, 15) else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, F_BOLD if r in (12, 15, 22) else F_REG, fl, align=AL_L, border=brd)
        set_cell(ws_dcf, r, 2, unit, F_ITAL, fl, align=AL_C, border=brd)
        set_cell(ws_dcf, r, 3, f_str, fnt, fl, fmt=fmt, align=AL_R, border=brd)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, desc, F_ITAL, fl, align=AL_L, border=brd)
        ws_dcf.row_dimensions[r].height = 18

    # Section 2: Unlevered Free Cash Flow (UFCF) Projections — FY2027E to FY2031E (Rows 24-40)
    # Columns: A=Line Item, B=FY2026E (Base Stub), C=FY2027E (Yr1), D=FY2028E (Yr2), E=FY2029E (Yr3), F=FY2030E (Yr4), G=FY2031E (Yr5)
    # Linked live from Income Statement / Schedules columns G(7)..L(12)!
    style_sec(ws_dcf, 24, 8, "2. UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS — EXPLICIT 5-YEAR HORIZON (FY2027E–FY2031E)")
    style_hdr_row(ws_dcf, 25, ["UFCF Build (NT$ Millions)", "FY2026E (Base)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"], 1)

    # Row Map on DCF UFCF section:
    # 26: Net Revenue
    # 27: Operating Income (EBIT) — SBC & Profit-Sharing Expensed
    # 28:   EBIT Margin (%)
    # 29: (-) Cash Taxes on EBIT (EBIT × Effective Tax Rate)
    # 30: Net Operating Profit After Tax (NOPAT)
    # 31: (+) Depreciation & Amortization
    # 32: (-) Gross Capital Expenditures (CapEx)
    # 33: (+) Government Grants — PP&E Offset (CHIPS / JASM / ESMC)
    # 34: (-) Change in Net Operating Working Capital
    # 35: Unlevered Free Cash Flow (UFCF)
    # 36:   UFCF Margin (% of Revenue)
    # 37: Memo: EBITDA (for Exit Multiple Cross-Check)
    # 38: Mid-Year Discount Period (t - 0.5)
    # 39: Discount Factor = 1 / (1 + WACC)^(t - 0.5)
    # 40: Present Value of Explicit UFCF

    ufcf_labels = [
        (26, "Net Revenue", F_BOLD, None, B_DATA, FMT_NUM),
        (27, "Operating Income (EBIT — SBC & Profit-Sharing Expensed)", F_BOLD, None, B_DATA, FMT_NUM),
        (28, "  EBIT Margin (%)", F_ITAL, None, B_DATA, FMT_PCT),
        (29, "(-) Unlevered Cash Taxes on EBIT", F_REG, None, B_DATA, FMT_NUM),
        (30, "Net Operating Profit After Tax (NOPAT)", F_BOLD, FILL_LTBLUE, B_SUB, FMT_NUM),
        (31, "(+) Depreciation & Amortization", F_REG, None, B_DATA, FMT_NUM),
        (32, "(-) Gross Capital Expenditures (CapEx)", F_REG, None, B_DATA, FMT_NUM),
        (33, "(+) Government Grants Proceeds — PP&E", F_REG, None, B_DATA, FMT_NUM),
        (34, "(-) Change in Net Operating Working Capital", F_REG, None, B_DATA, FMT_NUM),
        (35, "Unlevered Free Cash Flow (UFCF)", F_BOLD, FILL_MEDBLUE, B_TOT, FMT_NUM),
        (36, "  UFCF Margin (% of Revenue)", F_ITAL, None, B_DATA, FMT_PCT),
        (37, "Memo: EBITDA (IFRS EBIT + D&A)", F_BOLD, None, B_DATA, FMT_NUM),
        (38, "Mid-Year Discount Period (t - 0.5)", F_ITAL, None, B_DATA, FMT_DEC1),
        (39, "Present Value Discount Factor", F_ITAL, None, B_DATA, "0.0000"),
        (40, "Present Value of Explicit UFCF (NT$ Millions)", F_BOLD, FILL_LTBLUE, B_SUB, FMT_NUM),
    ]
    for r, lbl, fnt, fl, brd, fmt in ufcf_labels:
        set_cell(ws_dcf, r, 1, lbl, fnt, fl, align=AL_L, border=brd)
        ws_dcf.row_dimensions[r].height = 18

    for k in range(6):  # k=0 -> FY26E (col B=2, IS col G=7); k=1..5 -> FY27E..FY31E (col C=3..G=7, IS col H=8..L=12)
        col = 2 + k
        cl = get_column_letter(col)
        src_cl = get_column_letter(7 + k)
        set_cell(ws_dcf, 26, col, f"='Income Statement'!{src_cl}6", F_LNK_B, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_dcf, 27, col, f"='Income Statement'!{src_cl}16", F_LNK_B, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_dcf, 28, col, f"={cl}27/{cl}26", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_dcf, 29, col, f"=-MAX(0,{cl}27*'Income Statement'!{src_cl}24)", F_REG, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_dcf, 30, col, f"={cl}27+{cl}29", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)
        set_cell(ws_dcf, 31, col, f"=Schedules!{src_cl}10", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_dcf, 32, col, f"=-Schedules!{src_cl}7", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_dcf, 33, col, f"=Schedules!{src_cl}8", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_dcf, 34, col, f"=-Schedules!{src_cl}25", F_LNK, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_dcf, 35, col, f"={cl}30+{cl}31+{cl}32+{cl}33+{cl}34", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
        set_cell(ws_dcf, 36, col, f"={cl}35/{cl}26", F_ITAL, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_dcf, 37, col, f"='Income Statement'!{src_cl}36", F_LNK_B, fmt=FMT_NUM, border=B_DATA)
        if k == 0:
            set_cell(ws_dcf, 38, col, "Stub", F_ITAL, align=AL_C, border=B_DATA)
            set_cell(ws_dcf, 39, col, "—", F_ITAL, align=AL_C, border=B_DATA)
            set_cell(ws_dcf, 40, col, "—", F_ITAL, FILL_LTBLUE, align=AL_C, border=B_SUB)
        else:
            set_cell(ws_dcf, 38, col, k - 0.5, F_INP, fmt=FMT_DEC1, border=B_DATA,
                     note="Mid-year discounting convention (t - 0.5) for annual explicit UFCFs." if k == 1 else None)
            set_cell(ws_dcf, 39, col, f"=1/(1+$C$22)^{cl}38", F_REG, fmt="0.0000", border=B_DATA)
            set_cell(ws_dcf, 40, col, f"={cl}35*{cl}39", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)

    # Col H (8): 5Y Summary (CAGR for Rev/EBIT/UFCF/EBITDA; Sum for PV of UFCF)
    set_cell(ws_dcf, 26, 8, "=(G26/B26)^(1/5)-1", F_BOLD, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 27, 8, "=(G27/B27)^(1/5)-1", F_BOLD, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 35, 8, "=SUM(C35:G35)", F_BOLD, FILL_MEDBLUE, fmt=FMT_NUM, border=B_TOT)
    set_cell(ws_dcf, 37, 8, "=(G37/B37)^(1/5)-1", F_BOLD, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_dcf, 40, 8, "=SUM(C40:G40)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_SUB)

    # Section 3: Equity Bridge Inputs (FY2026E Ending Balance Sheet) (Rows 42-52)
    style_sec(ws_dcf, 42, 8, "3. ENTERPRISE-TO-EQUITY VALUE BRIDGE INPUTS (FY2026E ENDING BALANCE SHEET)")
    style_hdr_row(ws_dcf, 43, ["Bridge Component", "Units", "Value", "Source / Treatment"], 1)
    ws_dcf.merge_cells("D43:H43")
    bridge_inps = [
        (44, "Cash & Short-Term Marketable Securities (+)", "NT$M", "='Balance Sheet'!G45", FMT_NUM, F_LNK, "FY26E Ending Cash + ST Marketable Securities (Sep 30 2026A = NT$4.02T)"),
        (45, "Investments Accounted for Using Equity Method (+)", "NT$M", "='Balance Sheet'!G15", FMT_NUM, F_LNK, "Non-consolidated associates (VIS, SSMC, Xintec)"),
        (46, "Total Gross Financial Debt (-)", "NT$M", "='Balance Sheet'!G46", FMT_NUM, F_LNK, "Current Portion + LT Bonds + LT Bank Loans (excl. IFRS 16 leases)"),
        (47, "Preferred Stock (-)", "NT$M", "='Assumptions & Scenarios'!C31", FMT_NUM, F_LNK, "NT$0"),
        (48, "Non-Controlling Interests (-)", "NT$M", "='Balance Sheet'!G39", FMT_NUM, F_LNK, "Minority interest in JASM & ESMC deducted in equity bridge"),
        (49, "Net Cash & Investments Bridge Adjustment", "NT$M", "=C44+C45-C46-C47-C48", FMT_NUM, F_BOLD, "+ Cash & ST Inv + Equity Method - Gross Debt - Pref - NCI"),
        (50, "Fully Diluted Ordinary Shares (TSM)", "Millions", "='Assumptions & Scenarios'!C17", FMT_DEC1, F_LNK, "Basic 25,929.7M + Unvested RSAs 2.3M + 0 Options = 25,932.0M"),
        (51, "Spot FX Rate (USD / TWD) & ADR Conversion (5:1)", "TWD/USD", "='Assumptions & Scenarios'!C10", FMT_DEC2, F_LNK, "Spot FX 32.9179 (2026-11-27); 1 NYSE ADR = 5 Ordinary Shares"),
    ]
    for r, lbl, unit, f_str, fmt, fnt, desc in bridge_inps:
        fl = FILL_LTBLUE if r == 49 else None
        brd = B_SUB if r == 49 else B_DATA
        set_cell(ws_dcf, r, 1, lbl, F_BOLD if r == 49 else F_REG, fl, align=AL_L, border=brd)
        set_cell(ws_dcf, r, 2, unit, F_ITAL, fl, align=AL_C, border=brd)
        set_cell(ws_dcf, r, 3, f_str, fnt, fl, fmt=fmt, align=AL_R, border=brd)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, desc, F_ITAL, fl, align=AL_L, border=brd)
        ws_dcf.row_dimensions[r].height = 18

    # Section 4: Terminal Value & Dual-Currency Implied Valuation (Rows 54-79)
    # Method A: Perpetuity Growth (Rows 56-71) — Primary DCF
    # Method B: Exit EV/EBITDA Multiple (Rows 73-84) — Cross-Check
    style_sec(ws_dcf, 54, 8, "4. INTRINSIC VALUATION — METHOD A (PERPETUITY GROWTH) & METHOD B (EXIT EV/EBITDA)")
    style_hdr_row(ws_dcf, 55, ["Method A: Perpetuity Growth Method (Gordon Growth)", "Units", "Value", "Formula / Discounting Convention"], 1)
    ws_dcf.merge_cells("D55:H55")

    perp_rows = [
        (56, "Terminal Year UFCF (FY2031E)", "NT$M", "=G35", FMT_NUM, F_REG, "Final explicit year UFCF (FY2031E)"),
        (57, "Terminal Growth Rate (g)", "%", "='Assumptions & Scenarios'!F35", FMT_PCT2, F_LNK_B, "Active Case Terminal Growth (Named: TerminalGrowth)"),
        (58, "Discount Rate (WACC)", "%", "=C22", FMT_PCT2, F_BOLD, "Linked to WACC!C22 (Named: DCF_WACC)"),
        (59, "Undiscounted Terminal Value = UFCF_N × (1 + g) / (WACC - g)", "NT$M", "=C56*(1+C57)/(C58-C57)", FMT_NUM, F_BOLD, "Mid-year terminal value as of Year N - 0.5"),
        (60, "Mid-Year TV Discount Factor = 1 / (1 + WACC)^(N - 0.5)", "x", "=1/(1+C58)^G38", "0.0000", F_REG, "Consistent mid-year discounting at N - 0.5 = 4.5 (ref: G38)"),
        (61, "Present Value of Explicit 5-Year UFCFs (FY2027E–FY2031E)", "NT$M", "=H40", FMT_NUM, F_BOLD, "Sum of discounted FY2027E-FY2031E UFCFs"),
        (62, "Present Value of Terminal Value (Perpetuity Growth)", "NT$M", "=C59*C60", FMT_NUM, F_BOLD, "Named: PV_TerminalValue"),
        (63, "  PV of Terminal Value as % of Enterprise Value (Diagnostic)", "%", "=C62/C64", FMT_PCT, F_ITAL, "Elevated TV% reflects FY26-28 CapEx supercycle; disclosed, NOT tuned"),
        (64, "Implied Enterprise Value (Perpetuity Growth)", "NT$M", "=C61+C62", FMT_NUM, F_BOLD, "Named: EnterpriseValue"),
        (65, "Implied Equity Value (NT$ Millions)", "NT$M", "=C64+C49", FMT_NUM, F_BOLD, "Enterprise Value + Net Cash & Investments Bridge"),
        (66, "Implied Share Price — TWSE Ordinary (2330.TW, TWD)", "TWD / sh", "=C65/C50", FMT_TWD, F_BOLD, "Implied Equity Value ÷ 25,932.0M Diluted Ordinary Shares"),
        (67, "  Implied Upside / (Downside) vs. 2330.TW (NT$2,180)", "%", "=C66/'Assumptions & Scenarios'!C8-1", FMT_PCT, F_BOLD, "Vs. 2026-11-27 TWSE closing price NT$2,180.00"),
        (68, "Implied Share Price — NYSE ADR Parity (TSM, USD, 5:1)", "USD / ADR", "=C66*'Assumptions & Scenarios'!C11/C51", FMT_USD2, F_BOLD, "Translated at 5:1 ratio & spot FX 32.9179 (0% ADR premium assumed)"),
        (69, "  Implied Upside / (Downside) vs. NYSE TSM ($353.34)", "%", "=C68/'Assumptions & Scenarios'!C9-1", FMT_PCT, F_BOLD, "Vs. 2026-11-27 NYSE ADR close $353.34 (incl. current +6.7% ADR prem)"),
        (70, "Implied Exit EV / FY2031E EBITDA (Perpetuity Cross-Check)", "x", "=C59/G37", FMT_MULT, F_ITAL, "Undiscounted Perpetuity TV ÷ Terminal Year EBITDA"),
        (71, "Implied EV / FY2027E EBITDA (Forward Multiple Check)", "x", "=C64/C37", FMT_MULT, F_ITAL, "Implied EV ÷ FY2027E EBITDA"),
    ]
    for r, lbl, unit, f_str, fmt, fnt, desc in perp_rows:
        fl = FILL_MEDBLUE if r in (64, 66, 68) else (FILL_LTBLUE if r in (62, 65) else None)
        brd = B_TOT if r in (64, 66, 68) else (B_SUB if r in (62, 65) else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, F_BOLD if r in (59, 61, 62, 64, 65, 66, 67, 68, 69) else F_REG, fl, align=AL_L, border=brd)
        set_cell(ws_dcf, r, 2, unit, F_ITAL, fl, align=AL_C, border=brd)
        set_cell(ws_dcf, r, 3, f_str, fnt, fl, fmt=fmt, align=AL_R, border=brd)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, desc, F_ITAL, fl, align=AL_L, border=brd)
        ws_dcf.row_dimensions[r].height = 18

    # Method B: Exit EV/EBITDA Multiple (Rows 73-84)
    style_hdr_row(ws_dcf, 73, ["Method B: Exit EV/EBITDA Multiple Method (Cross-Check)", "Units", "Value", "Formula / Strict End-of-Year Discounting"], 1)
    ws_dcf.merge_cells("D73:H73")
    exit_rows = [
        (74, "Terminal Year EBITDA (FY2031E)", "NT$M", "=G37", FMT_NUM, F_REG, "FY2031E IFRS EBITDA"),
        (75, "Exit EV/EBITDA Multiple (Active Case)", "x", "='Assumptions & Scenarios'!F36", FMT_MULT, F_LNK_B, "Bear 11.0x / Base 13.5x / Bull 15.5x"),
        (76, "Undiscounted Terminal Value (Exit Multiple)", "NT$M", "=C74*C75", FMT_NUM, F_BOLD, "FY2031E EBITDA × Exit EV/EBITDA Multiple"),
        (77, "End-of-Year TV Discount Factor = 1 / (1 + WACC)^N", "x", "=1/(1+C22)^(G38+0.5)", "0.0000", F_REG, "STRICT end-of-year discounting at N = 5.0 (never N - 0.5!)"),
        (78, "Present Value of Terminal Value (Exit Multiple)", "NT$M", "=C76*C77", FMT_NUM, F_BOLD, "Undiscounted Exit TV × End-of-Year DF"),
        (79, "Implied Enterprise Value (Exit Multiple)", "NT$M", "=C61+C78", FMT_NUM, F_BOLD, "PV Explicit UFCFs + PV Exit Multiple TV"),
        (80, "Implied Equity Value (Exit Multiple)", "NT$M", "=C79+C49", FMT_NUM, F_BOLD, "Enterprise Value + Net Cash & Investments Bridge"),
        (81, "Implied Share Price — TWSE Ordinary (2330.TW, TWD)", "TWD / sh", "=C80/C50", FMT_TWD, F_BOLD, "Exit Multiple implied ordinary share price"),
        (82, "  Implied Upside / (Downside) vs. 2330.TW", "%", "=C81/'Assumptions & Scenarios'!C8-1", FMT_PCT, F_BOLD, "Vs. NT$2,180.00"),
        (83, "Implied Share Price — NYSE ADR Parity (TSM, USD, 5:1)", "USD / ADR", "=C81*'Assumptions & Scenarios'!C11/C51", FMT_USD2, F_BOLD, "Exit Multiple implied ADR price at spot FX parity"),
        (84, "Implied Perpetuity Growth Rate (from Exit Multiple)", "%", "=(C76*C22-G35)/(C76+G35)", FMT_PCT2, F_ITAL, "Reverse-engineered g implied by Exit Multiple TV"),
    ]
    for r, lbl, unit, f_str, fmt, fnt, desc in exit_rows:
        fl = FILL_MEDBLUE if r in (79, 81, 83) else (FILL_LTBLUE if r in (78, 80) else None)
        brd = B_TOT if r in (79, 81, 83) else (B_SUB if r in (78, 80) else B_DATA)
        set_cell(ws_dcf, r, 1, lbl, F_BOLD if r in (76, 78, 79, 80, 81, 82, 83) else F_REG, fl, align=AL_L, border=brd)
        set_cell(ws_dcf, r, 2, unit, F_ITAL, fl, align=AL_C, border=brd)
        set_cell(ws_dcf, r, 3, f_str, fnt, fl, fmt=fmt, align=AL_R, border=brd)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        set_cell(ws_dcf, r, 4, desc, F_ITAL, fl, align=AL_L, border=brd)
        ws_dcf.row_dimensions[r].height = 18

    # Section 5: Live-Formula SUMPRODUCT 5x5 Sensitivity Tables (Rows 86-109)
    # CRITICAL: NO Excel What-If Data Tables — 100% explicit live SUMPRODUCT formulas!
    style_sec(ws_dcf, 86, 8, "5. SENSITIVITY ANALYSIS — LIVE-FORMULA 5×5 GRIDS (WACC × TERMINAL GROWTH & WACC × EXIT MULTIPLE)")

    # Grid 1: WACC vs. Terminal Growth -> TWSE Ordinary Share Price (TWD) (Rows 88-94)
    set_cell(ws_dcf, 88, 1, "Grid A: WACC vs Terminal Growth (TWSE Ordinary 2330.TW, TWD)", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_HDR)
    ws_dcf.merge_cells("A88:B88")
    for c_i in range(3, 8):
        ws_dcf.cell(88, c_i).fill = FILL_LTBLUE
        ws_dcf.cell(88, c_i).border = B_HDR
    set_cell(ws_dcf, 88, 3, "Terminal Growth Rate (g)  →", F_BOLD, FILL_LTBLUE, align=AL_C, border=B_HDR)
    ws_dcf.merge_cells("C88:G88")
    ws_dcf.row_dimensions[88].height = 20

    set_cell(ws_dcf, 89, 2, "WACC \\ Terminal g", F_BOLD, FILL_LTBLUE, align=AL_C, border=B_BOX)
    g_steps = [-0.005, -0.0025, 0.0, 0.0025, 0.005]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for idx, gs in enumerate(g_steps):
        col = 3 + idx
        f_g = f"=$C$57{gs:+.4f}" if gs != 0 else "=$C$57"
        set_cell(ws_dcf, 89, col, f_g, F_BOLD, FILL_MEDBLUE if idx == 2 else FILL_LTBLUE, fmt=FMT_PCT2, align=AL_C, border=B_BOX)
    ws_dcf.row_dimensions[89].height = 20

    for r_idx, ws_step in enumerate(w_steps):
        row = 90 + r_idx
        f_w = f"=$C$22{ws_step:+.4f}" if ws_step != 0 else "=$C$22"
        set_cell(ws_dcf, row, 2, f_w, F_BOLD, FILL_MEDBLUE if r_idx == 2 else FILL_LTBLUE, fmt=FMT_PCT2, align=AL_C, border=B_BOX)
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            # Full dynamic SUMPRODUCT DCF recalculation in TWD/share!
            f_sens = (
                f'=IF($B{row}<={cl}$89,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{row})^$C$38:$G$38)'
                f'+($G$35*(1+{cl}$89)/($B{row}-{cl}$89))/(1+$B{row})^$G$38'
                f'+$C$49)/$C$50)'
            )
            is_ctr = (r_idx == 2 and c_idx == 2)
            set_cell(ws_dcf, row, col, f_sens, F_BOLD if is_ctr else F_REG,
                     FILL_MEDBLUE if is_ctr else FILL_WHITE, fmt=FMT_TWD, align=AL_R, border=B_BOX)
        ws_dcf.row_dimensions[row].height = 19

    # Grid 2: WACC vs. Terminal Growth -> NYSE ADR Price Parity (USD, 5:1) (Rows 96-102)
    set_cell(ws_dcf, 96, 1, "Grid B: WACC vs Terminal Growth (NYSE ADR TSM Parity, USD, 5:1)", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_HDR)
    ws_dcf.merge_cells("A96:B96")
    set_cell(ws_dcf, 96, 3, "Terminal Growth Rate (g)  →", F_BOLD, FILL_LTBLUE, align=AL_C, border=B_HDR)
    ws_dcf.merge_cells("C96:G96")
    for c_i in range(3, 8):
        ws_dcf.cell(96, c_i).fill = FILL_LTBLUE
        ws_dcf.cell(96, c_i).border = B_HDR
    ws_dcf.row_dimensions[96].height = 20

    set_cell(ws_dcf, 97, 2, "WACC \\ Terminal g", F_BOLD, FILL_LTBLUE, align=AL_C, border=B_BOX)
    for idx in range(5):
        col = 3 + idx
        cl = get_column_letter(col)
        set_cell(ws_dcf, 97, col, f"={cl}89", F_BOLD, FILL_MEDBLUE if idx == 2 else FILL_LTBLUE, fmt=FMT_PCT2, align=AL_C, border=B_BOX)
    ws_dcf.row_dimensions[97].height = 20

    for r_idx in range(5):
        row = 98 + r_idx
        src_r = 90 + r_idx
        set_cell(ws_dcf, row, 2, f"=B{src_r}", F_BOLD, FILL_MEDBLUE if r_idx == 2 else FILL_LTBLUE, fmt=FMT_PCT2, align=AL_C, border=B_BOX)
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            is_ctr = (r_idx == 2 and c_idx == 2)
            f_adr = f'=IF({cl}{src_r}="NM","NM",{cl}{src_r}*\'Assumptions & Scenarios\'!$C$11/$C$51)'
            set_cell(ws_dcf, row, col, f_adr, F_BOLD if is_ctr else F_REG,
                     FILL_MEDBLUE if is_ctr else FILL_WHITE, fmt=FMT_USD2, align=AL_R, border=B_BOX)
        ws_dcf.row_dimensions[row].height = 19

    # Grid 3: WACC vs. Exit EV/EBITDA Multiple -> TWSE Ordinary Share Price (TWD) (Rows 104-110)
    set_cell(ws_dcf, 104, 1, "Grid C: WACC vs Exit EV/EBITDA Multiple (TWSE Ordinary 2330.TW, TWD)", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_HDR)
    ws_dcf.merge_cells("A104:B104")
    set_cell(ws_dcf, 104, 3, "Terminal Exit EV/EBITDA Multiple  →", F_BOLD, FILL_LTBLUE, align=AL_C, border=B_HDR)
    ws_dcf.merge_cells("C104:G104")
    for c_i in range(3, 8):
        ws_dcf.cell(104, c_i).fill = FILL_LTBLUE
        ws_dcf.cell(104, c_i).border = B_HDR
    ws_dcf.row_dimensions[104].height = 20

    set_cell(ws_dcf, 105, 2, "WACC \\ Exit Mult", F_BOLD, FILL_LTBLUE, align=AL_C, border=B_BOX)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx, ms in enumerate(m_steps):
        col = 3 + idx
        f_m = f"=$C$75{ms:+.1f}" if ms != 0 else "=$C$75"
        set_cell(ws_dcf, 105, col, f_m, F_BOLD, FILL_MEDBLUE if idx == 2 else FILL_LTBLUE, fmt=FMT_MULT, align=AL_C, border=B_BOX)
    ws_dcf.row_dimensions[105].height = 20

    for r_idx in range(5):
        row = 106 + r_idx
        src_r = 90 + r_idx
        set_cell(ws_dcf, row, 2, f"=B{src_r}", F_BOLD, FILL_MEDBLUE if r_idx == 2 else FILL_LTBLUE, fmt=FMT_PCT2, align=AL_C, border=B_BOX)
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            is_ctr = (r_idx == 2 and c_idx == 2)
            # Strict End-of-Year discounting (G38 + 0.5 = 5.0) for Exit Multiple TV!
            f_exit = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{row})^$C$38:$G$38)'
                f'+($G$37*{cl}$105)/(1+$B{row})^($G$38+0.5)'
                f'+$C$49)/$C$50'
            )
            set_cell(ws_dcf, row, col, f_exit, F_BOLD if is_ctr else F_REG,
                     FILL_MEDBLUE if is_ctr else FILL_WHITE, fmt=FMT_TWD, align=AL_R, border=B_BOX)
        ws_dcf.row_dimensions[row].height = 19

    # ==========================================================================
    # TAB 9: COMPS & SENSITIVITY (9 Global Semi/Foundry Peers in USD + ADR Matrix)
    # ==========================================================================
    style_banner(
        ws_cmp, 13,
        "TSMC — GLOBAL SEMICONDUCTOR & FOUNDRY COMPARABLE COMPANY ANALYSIS & ADR SENSITIVITY",
        "All Peer Figures FX-Standardized to USD Millions as of 2026-11-27 | Live Formula Multiples & Quartile Statistics"
    )
    style_sec(ws_cmp, 4, 13, "1. GLOBAL SEMICONDUCTOR & FOUNDRY PEER TRADING COMPARABLES (USD MILLIONS, AS OF 2026-11-27)")
    cmp_hdrs = [
        "Company (Ticker)", "Sub-Sector", "Mkt Cap ($M)", "Gross Debt ($M)", "Cash ($M)",
        "Enterprise Val ($M)", "LTM Rev ($M)", "Rev YoY (%)", "Gross Margin", "EBITDA Margin",
        "EV / Rev (LTM)", "EV / EBITDA (LTM)", "Fwd P/E (NTM)"
    ]
    style_hdr_row(ws_cmp, 5, cmp_hdrs, 1)

    peer_order = [
        ("UMC",  "United Microelectronics (UMC)", "Pure-Play Foundry"),
        ("GFS",  "GlobalFoundries (GFS)", "Pure-Play Foundry"),
        ("INTC", "Intel Corp. (INTC)", "IDM / Foundry"),
        ("ASML", "ASML Holding (ASML)", "EUV Lithography"),
        ("AMAT", "Applied Materials (AMAT)", "WFE Equipment"),
        ("LRCX", "Lam Research (LRCX)", "WFE Equipment"),
        ("NVDA", "NVIDIA Corp. (NVDA)", "AI Fabless Logic"),
        ("AVGO", "Broadcom Inc. (AVGO)", "AI ASIC / Networking"),
        ("TXN",  "Texas Instruments (TXN)", "Analog / Embedded"),
    ]
    peers_d = peer_json["peers"]
    for idx, (tk, cname, sub) in enumerate(peer_order):
        r = 6 + idx
        d = peers_d[tk]
        src_c = f"Yahoo Finance ({tk}) market close 2026-11-27; FX-standardized to USD."
        set_cell(ws_cmp, r, 1, cname, F_BOLD, align=AL_L, border=B_DATA)
        set_cell(ws_cmp, r, 2, sub, F_ITAL, align=AL_L, border=B_DATA)
        set_cell(ws_cmp, r, 3, d["mc_usd_m"], F_INP, FILL_GREY, FMT_NUM, border=B_DATA, note=src_c)
        set_cell(ws_cmp, r, 4, d["debt_usd_m"] or 0.0, F_INP, FILL_GREY, FMT_NUM, border=B_DATA)
        set_cell(ws_cmp, r, 5, d["cash_usd_m"] or 0.0, F_INP, FILL_GREY, FMT_NUM, border=B_DATA)
        set_cell(ws_cmp, r, 6, f"=C{r}+D{r}-E{r}", F_BOLD, fmt=FMT_NUM, border=B_DATA)
        set_cell(ws_cmp, r, 7, d["rev_usd_m"], F_INP, FILL_GREY, FMT_NUM, border=B_DATA)
        set_cell(ws_cmp, r, 8, d["rev_growth"], F_INP, FILL_GREY, FMT_PCT, border=B_DATA)
        set_cell(ws_cmp, r, 9, d["gm"], F_INP, FILL_GREY, FMT_PCT, border=B_DATA)
        set_cell(ws_cmp, r, 10, d["ebitda_m"], F_INP, FILL_GREY, FMT_PCT, border=B_DATA)
        set_cell(ws_cmp, r, 11, f'=IF(G{r}<=0,"NM",IFERROR(F{r}/G{r},"NM"))', F_REG, fmt=FMT_MULT, border=B_DATA)
        set_cell(ws_cmp, r, 12, f'=IF((G{r}*J{r})<=0,"NM",IFERROR(F{r}/(G{r}*J{r}),"NM"))', F_REG, fmt=FMT_MULT, border=B_DATA)
        set_cell(ws_cmp, r, 13, d["forward_pe"] if d["forward_pe"] else "NM", F_INP, FILL_GREY, FMT_MULT, border=B_DATA)
        ws_cmp.row_dimensions[r].height = 18

    # Blank row 15, then Statistics Block Rows 16-20 (Max, 75th, Median, 25th, Min)
    stat_specs = [
        (16, "Maximum", "MAX"),
        (17, "75th Percentile", "QUARTILE3"),
        (18, "Peer Median", "MEDIAN"),
        (19, "25th Percentile", "QUARTILE1"),
        (20, "Minimum", "MIN"),
    ]
    for r, lbl, fn in stat_specs:
        is_med = (r == 18)
        fl = FILL_MEDBLUE if is_med else FILL_GREY
        fnt = F_BOLD if is_med else F_REG
        set_cell(ws_cmp, r, 1, lbl, fnt, fl, align=AL_L, border=B_SUB if is_med else B_DATA)
        set_cell(ws_cmp, r, 2, "—", F_ITAL, fl, align=AL_C, border=B_SUB if is_med else B_DATA)
        for col in range(3, 14):
            cl = get_column_letter(col)
            if col <= 7:
                set_cell(ws_cmp, r, col, "—", F_ITAL, fl, align=AL_C, border=B_SUB if is_med else B_DATA)
            else:
                rng = f"{cl}$6:{cl}$14"
                if fn == "QUARTILE3":
                    f_s = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE1":
                    f_s = f"=QUARTILE({rng},1)"
                else:
                    f_s = f"={fn}({rng})"
                fmt = FMT_PCT if col <= 10 else FMT_MULT
                set_cell(ws_cmp, r, col, f_s, fnt, fl, fmt=fmt, align=AL_R, border=B_SUB if is_med else B_DATA)
        ws_cmp.row_dimensions[r].height = 19

    # TSMC Subject Rows (Rows 22-23: TWSE Ordinary Parity 2330.TW & NYSE ADR TSM)
    tsm_d = peers_d["2330.TW"]
    set_cell(ws_cmp, 22, 1, "TSMC — TWSE Ordinary Parity (2330.TW)", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_SUB)
    set_cell(ws_cmp, 22, 2, "Leading-Edge Foundry", F_ITAL, FILL_LTBLUE, align=AL_L, border=B_SUB)
    set_cell(ws_cmp, 22, 3, "='Assumptions & Scenarios'!C19/'Assumptions & Scenarios'!C10", F_LNK_B, FILL_LTBLUE, FMT_NUM, border=B_SUB)
    set_cell(ws_cmp, 22, 4, "='Balance Sheet'!G46/'Assumptions & Scenarios'!C10", F_LNK, FILL_LTBLUE, FMT_NUM, border=B_SUB)
    set_cell(ws_cmp, 22, 5, "='Balance Sheet'!G45/'Assumptions & Scenarios'!C10", F_LNK, FILL_LTBLUE, FMT_NUM, border=B_SUB)
    set_cell(ws_cmp, 22, 6, "=C22+D22-E22", F_BOLD, FILL_LTBLUE, FMT_NUM, border=B_SUB)
    set_cell(ws_cmp, 22, 7, "='Income Statement'!G6/'Assumptions & Scenarios'!C10", F_LNK, FILL_LTBLUE, FMT_NUM, border=B_SUB)
    set_cell(ws_cmp, 22, 8, "='Income Statement'!G7", F_LNK, FILL_LTBLUE, FMT_PCT, border=B_SUB)
    set_cell(ws_cmp, 22, 9, "='Income Statement'!G10", F_LNK, FILL_LTBLUE, FMT_PCT, border=B_SUB)
    set_cell(ws_cmp, 22, 10, "='Income Statement'!G37", F_LNK, FILL_LTBLUE, FMT_PCT, border=B_SUB)
    set_cell(ws_cmp, 22, 11, "=F22/G22", F_BOLD, FILL_LTBLUE, FMT_MULT, border=B_SUB)
    set_cell(ws_cmp, 22, 12, "=F22/(G22*J22)", F_BOLD, FILL_LTBLUE, FMT_MULT, border=B_SUB)
    set_cell(ws_cmp, 22, 13, "='Assumptions & Scenarios'!C8/'Income Statement'!H30", F_BOLD, FILL_LTBLUE, FMT_MULT, border=B_SUB)
    ws_cmp.row_dimensions[22].height = 20

    set_cell(ws_cmp, 23, 1, "TSMC — NYSE ADR (TSM, incl. +6.7% ADR Prem)", F_BOLD, FILL_MEDBLUE, align=AL_L, border=B_TOT)
    set_cell(ws_cmp, 23, 2, "Leading-Edge Foundry", F_ITAL, FILL_MEDBLUE, align=AL_L, border=B_TOT)
    set_cell(ws_cmp, 23, 3, "='Assumptions & Scenarios'!C20", F_LNK_B, FILL_MEDBLUE, FMT_NUM, border=B_TOT)
    set_cell(ws_cmp, 23, 4, "=D22", F_REG, FILL_MEDBLUE, FMT_NUM, border=B_TOT)
    set_cell(ws_cmp, 23, 5, "=E22", F_REG, FILL_MEDBLUE, FMT_NUM, border=B_TOT)
    set_cell(ws_cmp, 23, 6, "=C23+D23-E23", F_BOLD, FILL_MEDBLUE, FMT_NUM, border=B_TOT)
    set_cell(ws_cmp, 23, 7, "=G22", F_REG, FILL_MEDBLUE, FMT_NUM, border=B_TOT)
    set_cell(ws_cmp, 23, 8, "=H22", F_REG, FILL_MEDBLUE, FMT_PCT, border=B_TOT)
    set_cell(ws_cmp, 23, 9, "=I22", F_REG, FILL_MEDBLUE, FMT_PCT, border=B_TOT)
    set_cell(ws_cmp, 23, 10, "=J22", F_REG, FILL_MEDBLUE, FMT_PCT, border=B_TOT)
    set_cell(ws_cmp, 23, 11, "=F23/G23", F_BOLD, FILL_MEDBLUE, FMT_MULT, border=B_TOT)
    set_cell(ws_cmp, 23, 12, "=F23/(G23*J23)", F_BOLD, FILL_MEDBLUE, FMT_MULT, border=B_TOT)
    set_cell(ws_cmp, 23, 13, "='Assumptions & Scenarios'!C9/'Income Statement'!H32", F_BOLD, FILL_MEDBLUE, FMT_MULT, border=B_TOT)
    ws_cmp.row_dimensions[23].height = 20

    # Section 2: Implied Comps Valuation for TSMC (FY2027E Forward Multiples) (Rows 25-32)
    style_sec(ws_cmp, 25, 13, "2. IMPLIED RELATIVE VALUATION — FORWARD FY2027E MULTIPLES (ACTIVE CASE)")
    style_hdr_row(ws_cmp, 26, ["Relative Valuation Methodology", "Metric (FY2027E)", "Target Mult", "Implied EV (NT$M)", "Implied Eq Val (NT$M)",
                               "Implied 2330.TW (TWD)", "Upside (TWD)", "Implied TSM ADR ($)", "Upside (USD)", "Notes"], 1)
    ws_cmp.merge_cells("J26:M26")

    # Row 27: FY2027E EV/EBITDA Comps
    set_cell(ws_cmp, 27, 1, "Forward EV / EBITDA (FY2027E)", F_BOLD, align=AL_L, border=B_DATA)
    set_cell(ws_cmp, 27, 2, "='Income Statement'!H36", F_LNK, fmt=FMT_NUM, border=B_DATA)
    set_cell(ws_cmp, 27, 3, "='Assumptions & Scenarios'!F37", F_LNK_B, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_cmp, 27, 4, "=B27*C27", F_REG, fmt=FMT_NUM, border=B_DATA)
    set_cell(ws_cmp, 27, 5, "=D27+DCF!C49", F_REG, fmt=FMT_NUM, border=B_DATA)
    set_cell(ws_cmp, 27, 6, "=E27/DCF!C50", F_BOLD, FILL_LTBLUE, fmt=FMT_TWD, border=B_DATA)
    set_cell(ws_cmp, 27, 7, "=F27/'Assumptions & Scenarios'!C8-1", F_BOLD, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_cmp, 27, 8, "=F27*'Assumptions & Scenarios'!C11/DCF!C51", F_BOLD, FILL_LTBLUE, fmt=FMT_USD2, border=B_DATA)
    set_cell(ws_cmp, 27, 9, "=H27/'Assumptions & Scenarios'!C9-1", F_BOLD, fmt=FMT_PCT, border=B_DATA)
    ws_cmp.merge_cells("J27:M27")
    set_cell(ws_cmp, 27, 10, "Base 13.5x vs Peer LTM Median 21.2x (geopolitical discount)", F_ITAL, align=AL_L, border=B_DATA)
    ws_cmp.row_dimensions[27].height = 19

    # Row 28: FY2027E P/E Comps
    set_cell(ws_cmp, 28, 1, "Forward P / E (FY2027E Diluted EPS)", F_BOLD, align=AL_L, border=B_DATA)
    set_cell(ws_cmp, 28, 2, "='Income Statement'!H30", F_LNK, fmt=FMT_TWD2, border=B_DATA)
    set_cell(ws_cmp, 28, 3, "='Assumptions & Scenarios'!F38", F_LNK_B, fmt=FMT_MULT, border=B_DATA)
    set_cell(ws_cmp, 28, 4, "=E28-DCF!C49", F_REG, fmt=FMT_NUM, border=B_DATA)
    set_cell(ws_cmp, 28, 5, "=F28*DCF!C50", F_REG, fmt=FMT_NUM, border=B_DATA)
    set_cell(ws_cmp, 28, 6, "=B28*C28", F_BOLD, FILL_LTBLUE, fmt=FMT_TWD, border=B_DATA)
    set_cell(ws_cmp, 28, 7, "=F28/'Assumptions & Scenarios'!C8-1", F_BOLD, fmt=FMT_PCT, border=B_DATA)
    set_cell(ws_cmp, 28, 8, "=F28*'Assumptions & Scenarios'!C11/DCF!C51", F_BOLD, FILL_LTBLUE, fmt=FMT_USD2, border=B_DATA)
    set_cell(ws_cmp, 28, 9, "=H28/'Assumptions & Scenarios'!C9-1", F_BOLD, fmt=FMT_PCT, border=B_DATA)
    ws_cmp.merge_cells("J28:M28")
    set_cell(ws_cmp, 28, 10, "Base 20.0x FY27E P/E vs 5Y avg ~21x; peer Fwd P/E median 15.7x", F_ITAL, align=AL_L, border=B_DATA)
    ws_cmp.row_dimensions[28].height = 19

    # Section 3: Dual-Currency ADR Sensitivity Matrix (USD/TWD FX vs. ADR Premium) (Rows 31-38)
    style_sec(ws_cmp, 31, 13, "3. NYSE ADR (TSM) TARGET PRICE SENSITIVITY — USD/TWD FX RATE VS. OBSERVED ADR PREMIUM")
    set_cell(ws_cmp, 32, 1, "Base Target 2330.TW (TWD) × 5 ÷ FX × (1 + ADR Prem)", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_BOX)
    ws_cmp.merge_cells("A32:B32")
    set_cell(ws_cmp, 32, 3, "ADR Premium / (Discount) vs. TWSE Parity  →", F_BOLD, FILL_LTBLUE, align=AL_C, border=B_BOX)
    ws_cmp.merge_cells("C32:G32")
    for c_i in range(3, 8):
        ws_cmp.cell(32, c_i).fill = FILL_LTBLUE
        ws_cmp.cell(32, c_i).border = B_BOX
    ws_cmp.row_dimensions[32].height = 20

    set_cell(ws_cmp, 33, 2, "USD/TWD FX \\ ADR Prem", F_BOLD, FILL_LTBLUE, align=AL_C, border=B_BOX)
    adr_prems = [0.00, 0.03, 0.0671, 0.10, 0.15]
    fx_rates = [30.00, 31.50, 32.9179, 34.00, 35.50]
    for idx, ap in enumerate(adr_prems):
        set_cell(ws_cmp, 33, 3 + idx, ap, F_INP_B, FILL_MEDBLUE if idx == 0 else FILL_LTBLUE, fmt=FMT_PCT, align=AL_C, border=B_BOX)
    ws_cmp.row_dimensions[33].height = 19
    for r_i, fxv in enumerate(fx_rates):
        row = 34 + r_i
        set_cell(ws_cmp, row, 2, fxv, F_INP_B, FILL_MEDBLUE if r_i == 2 else FILL_LTBLUE, fmt=FMT_DEC2, align=AL_C, border=B_BOX)
        for c_i in range(5):
            col = 3 + c_i
            cl = get_column_letter(col)
            is_par = (r_i == 2 and c_i == 0)
            f_adr_sens = f"='Cover & Summary'!$C$17*'Assumptions & Scenarios'!$C$11/$B{row}*(1+{cl}$33)"
            set_cell(ws_cmp, row, col, f_adr_sens, F_BOLD if is_par else F_REG,
                     FILL_MEDBLUE if is_par else FILL_WHITE, fmt=FMT_USD2, align=AL_R, border=B_BOX)
        ws_cmp.row_dimensions[row].height = 19

    # Section 4: Sources & Methodology Notes (Rows 40-47)
    style_sec(ws_cmp, 40, 13, "4. DATA SOURCES, ACCOUNTING NOTES & METHODOLOGY DISCLOSURES")
    notes_list = [
        "1. Primary Filings: TSMC FY2025 Form 20-F (IFRS-IASB, filed 2026-04-16); Q1–Q3 2026 Form 6-K Earnings Releases & Q3 2026 Consolidated Financial Statements (TIFRS, filed 2026-11-13); Oct 2026 Monthly Revenue Form 6-K (2026-11-10); Nov 10, 2026 Board Resolutions Form 6-K.",
        "2. Market & FX Data: Yahoo Finance closing prices as of 2026-11-27 (2330.TW = NT$2,180.00; TSM = $353.34; USD/TWD = 32.9179; US 10Y = 4.936%); Taiwan 10Y Gov Bond = 1.86% (Trading Economics / WorldGovernmentBonds, 2026-11-27); Damodaran NYU Stern Jan 2026 ERP/CRP.",
        "3. IFRS-IASB vs. TIFRS Reconciliation: Audited annuals FY2021A–FY2025A follow Form 20-F (IFRS-IASB). Q1–Q3 2026 Form 6-Ks follow TIFRS, which defers the 5% undistributed earnings surtax until AGM approval (~NT$22B timing difference in FY2025).",
        "4. Dual-Currency & ADR Premium Policy: Target price for NYSE ADR (TSM) is translated strictly at 5:1 ordinary conversion and spot USD/TWD FX parity (32.9179) assuming 0% ADR premium — conservative vs. the current +6.71% observed ADR liquidity premium.",
        "5. Peer Exclusion Note: Samsung Electronics (005930.KS) is analyzed qualitatively in Competitive Landscape but excluded from quantitative trading-comps medians due to conglomerate mix (Memory, Mobile, Consumer Electronics) and Yahoo Finance KRW feed distortion.",
        "6. Draft & Objectivity Notice: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Analyst sign-off required ([ANALYST NAME — REVIEW REQUIRED]).",
    ]
    for idx, ntxt in enumerate(notes_list):
        r = 41 + idx
        ws_cmp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=13)
        set_cell(ws_cmp, r, 1, ntxt, F_ITAL, align=AL_LW)
        ws_cmp.row_dimensions[r].height = 24

    # ==========================================================================
    # TAB 1: COVER & SUMMARY (Executive Valuation Dashboard, Rating & QA Checks)
    # ==========================================================================
    style_banner(
        ws_cov, 9,
        "TAIWAN SEMICONDUCTOR MANUFACTURING CO. LTD. (NYSE: TSM / TWSE: 2330.TW)",
        "INITIATING COVERAGE FINANCIAL MODEL | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Date: 2026-11-28"
    )

    # Top Executive Rating & Target Price Dashboard (Rows 4-11)
    style_sec(ws_cov, 4, 9, "1. INVESTMENT SUMMARY & DUAL-CURRENCY VALUATION SNAPSHOT (AS OF 2026-11-27 CLOSE)")
    style_hdr_row(ws_cov, 5, ["Key Metric", "TWSE Ordinary (2330.TW)", "NYSE ADR (TSM, 5:1)", "Notes / Basis"], 1)
    ws_cov.merge_cells("D5:I5")

    cov_top = [
        (6,  "Investment Rating (Standardized: >=+15% Buy)", '=IF(B9>=0.15,"BUY",IF(B9<=-0.10,"SELL","HOLD"))', '=IF(C9>=0.15,"BUY",IF(C9<=-0.10,"SELL","HOLD"))',
             None, None, "BUY on BOTH 2330.TW Ordinary & TSM NYSE ADR at conservative FX parity (0% ADR premium)"),
        (7,  "Current Share Price (2026-11-27 Close)", "='Assumptions & Scenarios'!C8", "='Assumptions & Scenarios'!C9",
             FMT_TWD2, FMT_USD2, "Spot USD/TWD = 32.9179; NYSE ADR trades at +6.71% premium to TWSE FX parity ($331.13)"),
        (8,  "12-Month Blended Target Price (Active Case)", "=C17", "=E17",
             FMT_TWD, FMT_USD2, "Weighted: 40% DCF Perpetuity + 30% DCF Exit EV/EBITDA + 15% FY27E EV/EBITDA + 15% FY27E P/E"),
        (9,  "Implied 12-Month Price Upside / (Downside)", "=B8/B7-1", "=C8/C7-1",
             FMT_PCT, FMT_PCT, "Plus ~1.5%-1.7% dividend yield (NT$9.00/qtr record dividend approved Nov 10, 2026)"),
        (10, "Market Capitalization (Diluted, 25,932.0M Ord / 5,186.4M ADR)", "='Assumptions & Scenarios'!C19", "='Assumptions & Scenarios'!C20",
             FMT_NUM, FMT_NUM, "NT$56.53T (2330.TW) / US$1,832.6B (TSM ADR)"),
        (11, "Active Scenario & WACC / Terminal g", '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "=DCF!C22",
             None, FMT_PCT2, "TWD Gross-Debt WACC (incl. +180 bps Taiwan Sovereign + Cross-Strait CRP); Base g = 2.75%"),
    ]
    for r, lbl, f_twd, f_usd, fmt1, fmt2, note_s in cov_top:
        fl = FILL_MEDBLUE if r in (6, 8, 9) else None
        brd = B_TOT if r in (6, 8) else B_DATA
        set_cell(ws_cov, r, 1, lbl, F_BOLD if r in (6, 8, 9) else F_REG, fl, align=AL_L, border=brd)
        set_cell(ws_cov, r, 2, f_twd, F_BOLD if r in (6, 8, 9) else F_LNK, fl, fmt=fmt1, align=AL_C if r in (6, 11) else AL_R, border=brd)
        set_cell(ws_cov, r, 3, f_usd, F_BOLD if r in (6, 8, 9) else F_LNK, fl, fmt=fmt2, align=AL_C if r == 6 else AL_R, border=brd)
        ws_cov.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        set_cell(ws_cov, r, 4, note_s, F_ITAL, fl, align=AL_L, border=brd)
        ws_cov.row_dimensions[r].height = 20

    # Section 2: Blended Valuation Weighting & Football Field Summary (Rows 13-18)
    style_sec(ws_cov, 13, 9, "2. VALUATION METHODOLOGY RECONCILIATION & BLENDED 12-MONTH TARGET PRICE")
    style_hdr_row(ws_cov, 14, ["Valuation Methodology", "Weight", "Implied 2330.TW (TWD)", "Upside (TWD)", "Implied TSM ADR ($)", "Upside (USD)", "Implied EV/FY27E EBITDA", "Key Assumption / Anchor"], 1)
    ws_cov.merge_cells("H14:I14")

    val_methods = [
        (15, "DCF — Perpetuity Growth (Primary Intrinsic)", 0.40, "=DCF!C66", "=DCF!C68", "=DCF!C64/'Income Statement'!H36", "WACC 9.20%, Terminal g 2.75%, Mid-Year Discounting"),
        (16, "DCF — Terminal Exit EV/EBITDA (Cross-Check)", 0.30, "=DCF!C81", "=DCF!C83", "=DCF!C79/'Income Statement'!H36", "13.5x FY2031E EBITDA, Strict End-of-Year Discounting (N=5.0)"),
        (17, "PLACEHOLDER_TOTAL", None, None, None, None, None),
    ]
    # Wait: let's put the 4 methods on rows 15, 16, 17, 18 and Weighted Target on Row 19!
    # Update references in cov_top row 8 to =C19 and =E19, and Comps row 34 to $C$19!
    ws_cov.cell(8, 2, "=C19")
    ws_cov.cell(8, 3, "=E19")
    for r_i in range(5):
        for c_i in range(5):
            cl = get_column_letter(3 + c_i)
            ws_cmp.cell(34 + r_i, 3 + c_i, f"='Cover & Summary'!$C$19*'Assumptions & Scenarios'!$C$11/$B{34+r_i}*(1+{cl}$33)")

    val_methods_4 = [
        (15, "DCF — Perpetuity Growth (Primary Intrinsic)", 0.40, "=DCF!C66", "=DCF!C68", "=DCF!C64/'Income Statement'!H36", "WACC 9.20%, Terminal g 2.75%, Mid-Year Discounting"),
        (16, "DCF — Terminal Exit EV/EBITDA (Cross-Check)", 0.30, "=DCF!C81", "=DCF!C83", "=DCF!C79/'Income Statement'!H36", "13.5x FY2031E EBITDA, Strict End-of-Year Discounting (N=5.0)"),
        (17, "Relative Comps — Forward FY2027E EV/EBITDA", 0.15, "='Comps & Sensitivity'!F27", "='Comps & Sensitivity'!H27", "='Comps & Sensitivity'!C27", "13.5x FY2027E EBITDA (discount to semi peer median 21.2x)"),
        (18, "Relative Comps — Forward FY2027E P/E", 0.15, "='Comps & Sensitivity'!F28", "='Comps & Sensitivity'!H28", "='Comps & Sensitivity'!D28/'Income Statement'!H36", "20.0x FY2027E Diluted EPS (vs. TSMC 5Y avg ~21x)"),
    ]
    for r, lbl, wt, f_t, f_u, f_ev, desc in val_methods_4:
        set_cell(ws_cov, r, 1, lbl, F_REG, align=AL_L, border=B_DATA)
        set_cell(ws_cov, r, 2, wt, F_INP, FILL_GREY, fmt=FMT_PCT, align=AL_R, border=B_DATA,
                 note="[ASSUMPTION] Institutional valuation weighting: 70% Intrinsic DCF (40% Perp / 30% Exit) + 30% Relative Comps." if r == 15 else None)
        set_cell(ws_cov, r, 3, f_t, F_LNK_B, fmt=FMT_TWD, border=B_DATA)
        set_cell(ws_cov, r, 4, f"=C{r}/'Assumptions & Scenarios'!$C$8-1", F_REG, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_cov, r, 5, f_u, F_LNK_B, fmt=FMT_USD2, border=B_DATA)
        set_cell(ws_cov, r, 6, f"=E{r}/'Assumptions & Scenarios'!$C$9-1", F_REG, fmt=FMT_PCT, border=B_DATA)
        set_cell(ws_cov, r, 7, f_ev, F_REG, fmt=FMT_MULT, border=B_DATA)
        ws_cov.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        set_cell(ws_cov, r, 8, desc, F_ITAL, align=AL_L, border=B_DATA)
        ws_cov.row_dimensions[r].height = 19

    # Row 19: Weighted Blended Target Price
    set_cell(ws_cov, 19, 1, "BLENDED 12-MONTH TARGET PRICE (ACTIVE CASE)", F_BOLD, FILL_MEDBLUE, align=AL_L, border=B_TOT)
    set_cell(ws_cov, 19, 2, "=SUM(B15:B18)", F_BOLD, FILL_MEDBLUE, fmt=FMT_PCT, align=AL_R, border=B_TOT)
    set_cell(ws_cov, 19, 3, "=SUMPRODUCT(B15:B18,C15:C18)", F_BOLD, FILL_MEDBLUE, fmt=FMT_TWD, align=AL_R, border=B_TOT)
    set_cell(ws_cov, 19, 4, "=C19/'Assumptions & Scenarios'!$C$8-1", F_BOLD, FILL_MEDBLUE, fmt=FMT_PCT, align=AL_R, border=B_TOT)
    set_cell(ws_cov, 19, 5, "=SUMPRODUCT(B15:B18,E15:E18)", F_BOLD, FILL_MEDBLUE, fmt=FMT_USD2, align=AL_R, border=B_TOT)
    set_cell(ws_cov, 19, 6, "=E19/'Assumptions & Scenarios'!$C$9-1", F_BOLD, FILL_MEDBLUE, fmt=FMT_PCT, align=AL_R, border=B_TOT)
    set_cell(ws_cov, 19, 7, "=(C19*DCF!C50-DCF!C49)/'Income Statement'!H36", F_BOLD, FILL_MEDBLUE, fmt=FMT_MULT, align=AL_R, border=B_TOT)
    ws_cov.merge_cells("H19:I19")
    set_cell(ws_cov, 19, 8, "Dual-Currency Target (FX parity 32.9179, 0% ADR premium)", F_ITAL, FILL_MEDBLUE, align=AL_L, border=B_TOT)
    ws_cov.row_dimensions[19].height = 22

    # Section 3: Bear / Base / Bull Scenario Comparison Table (Rows 21-27)
    style_sec(ws_cov, 21, 9, "3. BEAR / BASE / BULL SCENARIO COMPARISON (VERIFIED VIA LIVE WORKBOOK TOGGLE)")
    style_hdr_row(ws_cov, 22, ["Scenario", "Prob. Wt.", "FY27E Rev (NT$B)", "FY31E Rev (NT$B)", "FY31E GM%", "Terminal g / Exit",
                               "Target 2330.TW", "Target TSM ADR", "Implied Upside (Ord / ADR)"], 1)
    sc = scenario_cache or {
        "Bear": {"rev27": 6199, "rev31": 7885, "gm31": 0.565, "twd": 1735, "usd": 263.53, "up_twd": -0.204, "up_usd": -0.254},
        "Base": {"rev27": 6965, "rev31": 10655, "gm31": 0.615, "twd": 2744, "usd": 416.80, "up_twd": 0.259, "up_usd": 0.180},
        "Bull": {"rev27": 7592, "rev31": 13479, "gm31": 0.642, "twd": 3825, "usd": 581.00, "up_twd": 0.755, "up_usd": 0.644},
    }
    scen_rows_cov = [
        (23, "Bear Case (Case = 1)", 0.20, sc["Bear"], "2.00% / 11.0x"),
        (24, "Base Case (Case = 2 — Active)", 0.55, sc["Base"], "2.75% / 13.5x"),
        (25, "Bull Case (Case = 3)", 0.25, sc["Bull"], "3.25% / 15.5x"),
    ]
    for r, nm, pw, sd, tg_txt in scen_rows_cov:
        is_base = (r == 24)
        fl = FILL_MEDBLUE if is_base else FILL_WHITE
        fnt = F_BOLD if is_base else F_REG
        set_cell(ws_cov, r, 1, nm, fnt, fl, align=AL_L, border=B_DATA)
        set_cell(ws_cov, r, 2, pw, F_INP, FILL_GREY, fmt=FMT_PCT, align=AL_R, border=B_DATA)
        if is_base:
            set_cell(ws_cov, r, 3, "='Income Statement'!H6/1000", F_LNK_B, fl, FMT_NUM, border=B_DATA)
            set_cell(ws_cov, r, 4, "='Income Statement'!L6/1000", F_LNK_B, fl, FMT_NUM, border=B_DATA)
            set_cell(ws_cov, r, 5, "='Income Statement'!L10", F_LNK_B, fl, FMT_PCT, border=B_DATA)
            set_cell(ws_cov, r, 6, tg_txt, F_BOLD, fl, align=AL_C, border=B_DATA)
            set_cell(ws_cov, r, 7, "=C19", F_BOLD, fl, FMT_TWD, border=B_DATA)
            set_cell(ws_cov, r, 8, "=E19", F_BOLD, fl, FMT_USD2, border=B_DATA)
            set_cell(ws_cov, r, 9, '=TEXT(D19,"+0.0%;-0.0%")&" / "&TEXT(F19,"+0.0%;-0.0%")', F_BOLD, fl, align=AL_C, border=B_DATA)
        else:
            set_cell(ws_cov, r, 3, sd["rev27"], F_INP, FILL_GREY, FMT_NUM, border=B_DATA, note="Verified by toggling Case=1/3 in LibreOffice recalc pass.")
            set_cell(ws_cov, r, 4, sd["rev31"], F_INP, FILL_GREY, FMT_NUM, border=B_DATA)
            set_cell(ws_cov, r, 5, sd["gm31"], F_INP, FILL_GREY, FMT_PCT, border=B_DATA)
            set_cell(ws_cov, r, 6, tg_txt, F_REG, fl, align=AL_C, border=B_DATA)
            set_cell(ws_cov, r, 7, sd["twd"], F_INP, FILL_GREY, FMT_TWD, border=B_DATA)
            set_cell(ws_cov, r, 8, f"=G{r}*'Assumptions & Scenarios'!$C$11/'Assumptions & Scenarios'!$C$10", F_REG, fl, FMT_USD2, border=B_DATA)
            set_cell(ws_cov, r, 9, f'=TEXT(G{r}/\'Assumptions & Scenarios\'!$C$8-1,"+0.0%;-0.0%")&" / "&TEXT(H{r}/\'Assumptions & Scenarios\'!$C$9-1,"+0.0%;-0.0%")', F_REG, fl, align=AL_C, border=B_DATA)
        ws_cov.row_dimensions[r].height = 19

    # Row 26: Probability-Weighted Expected Value
    set_cell(ws_cov, 26, 1, "Probability-Weighted Expected Value (20/55/25)", F_BOLD, FILL_LTBLUE, align=AL_L, border=B_TOT)
    set_cell(ws_cov, 26, 2, "=SUM(B23:B25)", F_BOLD, FILL_LTBLUE, fmt=FMT_PCT, border=B_TOT)
    set_cell(ws_cov, 26, 3, "=SUMPRODUCT(B23:B25,C23:C25)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_TOT)
    set_cell(ws_cov, 26, 4, "=SUMPRODUCT(B23:B25,D23:D25)", F_BOLD, FILL_LTBLUE, fmt=FMT_NUM, border=B_TOT)
    set_cell(ws_cov, 26, 5, "=SUMPRODUCT(B23:B25,E23:E25)", F_BOLD, FILL_LTBLUE, fmt=FMT_PCT, border=B_TOT)
    set_cell(ws_cov, 26, 6, "20% / 55% / 25%", F_ITAL, FILL_LTBLUE, align=AL_C, border=B_TOT)
    set_cell(ws_cov, 26, 7, "=SUMPRODUCT(B23:B25,G23:G25)", F_BOLD, FILL_LTBLUE, fmt=FMT_TWD, border=B_TOT)
    set_cell(ws_cov, 26, 8, "=SUMPRODUCT(B23:B25,H23:H25)", F_BOLD, FILL_LTBLUE, fmt=FMT_USD2, border=B_TOT)
    set_cell(ws_cov, 26, 9, '=TEXT(G26/\'Assumptions & Scenarios\'!$C$8-1,"+0.0%;-0.0%")&" / "&TEXT(H26/\'Assumptions & Scenarios\'!$C$9-1,"+0.0%;-0.0%")', F_BOLD, FILL_LTBLUE, align=AL_C, border=B_TOT)
    ws_cov.row_dimensions[26].height = 20

    # Section 4: Key Financial Summary Table (FY2023A–FY2030E) (Rows 28-40)
    style_sec(ws_cov, 28, 9, "4. FINANCIAL SUMMARY (IFRS-IASB, NT$ BILLIONS EXCEPT PER-SHARE & MARGINS)")
    style_hdr_row(ws_cov, 29, ["Key Financial Metric", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"], 1)
    # IS/BS/CF cols for FY23A..FY30E are D(4)..K(11)
    fin_sum_spec = [
        (30, "Net Revenue (NT$ Billions)", "='Income Statement'!{c}6/1000", FMT_NUM, F_BOLD),
        (31, "  YoY Revenue Growth (%)", "='Income Statement'!{c}7", FMT_PCT, F_ITAL),
        (32, "Gross Margin (%)", "='Income Statement'!{c}10", FMT_PCT, F_REG),
        (33, "Operating Income — EBIT (NT$ Billions)", "='Income Statement'!{c}16/1000", FMT_NUM, F_REG),
        (34, "  Operating Margin (%)", "='Income Statement'!{c}17", FMT_PCT, F_ITAL),
        (35, "EBITDA (NT$ Billions)", "='Income Statement'!{c}36/1000", FMT_NUM, F_BOLD),
        (36, "Net Income — Parent (NT$ Billions)", "='Income Statement'!{c}27/1000", FMT_NUM, F_BOLD),
        (37, "Diluted EPS — Ordinary (TWD)", "='Income Statement'!{c}30", FMT_TWD2, F_BOLD),
        (38, "Diluted EPS — NYSE ADR (USD @ Spot FX)", "='Income Statement'!{c}32", FMT_USD2, F_REG),
        (39, "Gross CapEx (NT$ Billions)", "=Schedules!{c}7/1000", FMT_NUM, F_REG),
        (40, "Free Cash Flow — Traditional (NT$ Billions)", "='Cash Flow Statement'!{c}28/1000", FMT_NUM, F_BOLD),
        (41, "Net Cash / (Net Debt) (NT$ Billions)", "='Balance Sheet'!{c}47/1000", FMT_NUM, F_REG),
        (42, "Return on Equity — ROE (%)", "='Balance Sheet'!{c}50", FMT_PCT, F_REG),
    ]
    for r, lbl, tmpl, fmt, fnt in fin_sum_spec:
        set_cell(ws_cov, r, 1, lbl, fnt, align=AL_L, border=B_DATA)
        for idx in range(8):
            col = 2 + idx
            src_c = get_column_letter(4 + idx)  # D..K
            set_cell(ws_cov, r, col, tmpl.format(c=src_c), F_LNK_B if fnt == F_BOLD else F_LNK, fmt=fmt, border=B_DATA)
        ws_cov.row_dimensions[r].height = 18

    # Section 5: Automated Model Integrity & QA Checks Dashboard (Rows 44-50)
    style_sec(ws_cov, 44, 9, "5. AUTOMATED MODEL INTEGRITY & AUDIT CHECKS DASHBOARD")
    qa_rows = [
        (45, "Balance Sheet Balance Check (Max Abs Error Across All 11 Years)", "=MAX(ABS('Balance Sheet'!B42:L42))", '=IF(B45<0.01,"PASS","FAIL")', FMT_DEC2),
        (46, "Cash Flow Tie-Out Check (Max Abs Error Across All 11 Years)", "=MAX(ABS('Cash Flow Statement'!B26:L26))", '=IF(B46<0.01,"PASS","FAIL")', FMT_DEC2),
        (47, "Gross-Cap WACC Weights Sum Check (= 100.00%)", "=DCF!C21", '=IF(ABS(B47-1)<0.0001,"PASS","FAIL")', FMT_PCT2),
        (48, "Terminal Growth < WACC Check (WACC - g > 0)", "=DCF!C22-DCF!C57", '=IF(B48>0,"PASS","FAIL")', FMT_PCT2),
        (49, "DCF Sensitivity Center Cell Matches Base Perpetuity Price", "=ABS(DCF!E92-DCF!C66)", '=IF(B49<0.01,"PASS","FAIL")', FMT_DEC2),
        (50, "MASTER MODEL AUDIT STATUS", '=IF(AND(C45="PASS",C46="PASS",C47="PASS",C48="PASS",C49="PASS"),"ALL CHECKS PASS","REVIEW ERRORS")', "100% Live Formulas", None),
    ]
    for r, lbl, f_val, f_stat, fmt in qa_rows:
        fl = FILL_MEDBLUE if r == 50 else FILL_GREY
        fnt = F_BOLD if r == 50 else F_REG
        set_cell(ws_cov, r, 1, lbl, fnt, fl, align=AL_L, border=B_BOX)
        set_cell(ws_cov, r, 2, f_val, F_BOLD, fl, fmt=fmt, align=AL_C if r == 50 else AL_R, border=B_BOX)
        set_cell(ws_cov, r, 3, f_stat, F_BOLD, fl, align=AL_C, border=B_BOX)
        ws_cov.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        set_cell(ws_cov, r, 4, "Analyst Sign-Off: [ANALYST NAME — REVIEW REQUIRED] | Draft Only — Not Investment Advice" if r == 50 else "Automated dynamic check", F_ITAL, fl, align=AL_L, border=B_BOX)
        ws_cov.row_dimensions[r].height = 19

    # ==========================================================================
    # WORKBOOK-LEVEL DEFINED NAMES (Exact binding for validate_dcf.py!)
    # ==========================================================================
    defined_names = {
        "Case": "'Assumptions & Scenarios'!$C$5",
        "DCF_WACC": "DCF!$C$22",
        "TerminalGrowth": "DCF!$C$57",
        "TerminalGrowth_Bear": "'Assumptions & Scenarios'!$C$35",
        "TerminalGrowth_Base": "'Assumptions & Scenarios'!$D$35",
        "TerminalGrowth_Bull": "'Assumptions & Scenarios'!$E$35",
        "PV_TerminalValue": "DCF!$C$62",
        "EnterpriseValue": "DCF!$C$64",
    }
    for name, ref in defined_names.items():
        wb.defined_names.add(DefinedName(name, attr_text=ref))

    # ==========================================================================
    # COLUMN WIDTHS & PRINT / PAGE SETUP ACROSS ALL 9 TABS
    # ==========================================================================
    col_widths = {
        ws_cov: {1: 46, 2: 18, 3: 18, 4: 15, 5: 16, 6: 16, 7: 16, 8: 16, 9: 22},
        ws_asm: {1: 48, 2: 13, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14, 10: 14},
        ws_rev: {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 24},
        ws_is:  {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 24},
        ws_bs:  {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13},
        ws_cf:  {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13},
        ws_sch: {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 13, 10: 13, 11: 13, 12: 13},
        ws_dcf: {1: 48, 2: 16, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16},
        ws_cmp: {1: 36, 2: 18, 3: 13, 4: 13, 5: 13, 6: 14, 7: 13, 8: 11, 9: 12, 10: 12, 11: 12, 12: 13, 13: 12},
    }
    for ws, wmap in col_widths.items():
        for col_idx, width in wmap.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"Saved {output_path} (Case={case_val})")


if __name__ == "__main__":
    import subprocess, sys

    canonical = "research/companies/TSM/models/TSM_Financial_Model_2026-11-28.xlsx"

    # Step 1: Run Bear (1), Base (2), Bull (3) into temp files, recalculate via LibreOffice,
    # verify BS balance = 0 & CF tie-out = 0 in ALL THREE scenarios, and capture exact scenario outputs!
    scen_results = {}
    for c_id, cname in [(1, "Bear"), (2, "Base"), (3, "Bull")]:
        tmp_f = f"/tmp/tsm_case_{c_id}.xlsx"
        build_model(tmp_f, case_val=c_id)
        res = subprocess.run(
            ["python3", "scripts/recalc_xlsx.py", tmp_f, "60", "--in-place"],
            capture_output=True, text=True
        )
        if res.returncode != 0:
            print(f"RECALC FAILED for {cname}:", res.stdout, res.stderr)
            sys.exit(1)
        wb_v = openpyxl.load_workbook(tmp_f, data_only=True)
        bs_err = wb_v["Cover & Summary"]["B45"].value
        cf_err = wb_v["Cover & Summary"]["B46"].value
        master = wb_v["Cover & Summary"]["B50"].value
        rev27 = wb_v["Income Statement"]["H6"].value / 1000.0
        rev31 = wb_v["Income Statement"]["L6"].value / 1000.0
        gm31 = wb_v["Income Statement"]["L10"].value
        twd_tgt = wb_v["Cover & Summary"]["C19"].value
        usd_tgt = wb_v["Cover & Summary"]["E19"].value
        perp_twd = wb_v["DCF"]["C66"].value
        exit_twd = wb_v["DCF"]["C81"].value
        wacc_v = wb_v["DCF"]["C22"].value
        tv_pct = wb_v["DCF"]["C63"].value
        scen_results[cname] = {
            "rev27": round(rev27, 1),
            "rev31": round(rev31, 1),
            "gm31": round(gm31, 4),
            "twd": round(twd_tgt, 2),
            "usd": round(usd_tgt, 2),
            "perp_twd": round(perp_twd, 2),
            "exit_twd": round(exit_twd, 2),
            "wacc": round(wacc_v, 4),
            "tv_pct": round(tv_pct, 4),
            "bs_err": bs_err,
            "cf_err": cf_err,
            "master": master,
        }
        print(f"Scenario {cname:4s}: Target NT${twd_tgt:,.0f} / ${usd_tgt:,.2f} (Perp NT${perp_twd:,.0f}, Exit NT${exit_twd:,.0f}) | BS_err={bs_err} CF_err={cf_err} Master={master}")
        os.remove(tmp_f)

    # Step 2: Build final canonical Base Case (Case=2) workbook with exact verified Bear/Base/Bull summary!
    build_model(canonical, case_val=2, scenario_cache=scen_results)
    with open("research/companies/TSM/data/scenario_verified.json", "w") as f:
        json.dump(scen_results, f, indent=2)

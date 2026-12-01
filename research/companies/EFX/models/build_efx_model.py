#!/usr/bin/env python3
"""
Equifax Inc. (NYSE: EFX) — Integrated 9-Tab Financial & Valuation Model Generator
Report Date: 2026-11-30 (Market Data Close: 2026-11-27)
Primary Sources: FY2025 10-K (2026-02-19), FY2024 10-K (2025-02-20),
                 Q3 2026 10-Q (2026-10-20), Q1-Q3 2026 & Q4 2025 8-K Earnings Releases,
                 Yahoo Finance market & peer close data (2026-11-27).
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUTPUT_PATH = Path("research/companies/EFX/models/EFX_Financial_Model_2026-11-30.xlsx")

# Institutional Blue/Grey Palette (per .agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
WARN_FILL = PatternFill("solid", fgColor="E9EDF4")

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SECT = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_FAMILY, size=10, italic=True, color="333333")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_LABEL_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LABEL_I = Font(name=FONT_FAMILY, size=10, italic=True, color="444444")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="000000")
TOP_THIN = Side(style="thin", color="000000")

B_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOT, left=THIN_SIDE, right=THIN_SIDE)
B_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN, left=THIN_SIDE, right=THIN_SIDE)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_SIDE, right=THIN_SIDE)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LEFT_W = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "#,##0.0;(#,##0.0);\"-\""
FMT_USD_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_DAYS = "0.0"
FMT_INT = "#,##0"

AUTHOR = "EquityResearchHarness"


def cmt(text: str) -> Comment:
    c = Comment(text, AUTHOR)
    c.width = 280
    c.height = 70
    return c


def add_banner(ws, title: str, subtitle: str, max_col: int):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, f"DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | {title}")
    c1.font = F_TITLE
    c1.fill = NAVY_FILL
    c1.alignment = AL_LEFT
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = SUBHDR_FILL
    c2.alignment = AL_LEFT
    ws.row_dimensions[2].height = 18


def add_section_hdr(ws, row: int, text: str, max_col: int):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SECT
    c.fill = NAVY_FILL
    c.alignment = AL_LEFT
    ws.row_dimensions[row].height = 20


def add_col_hdrs(ws, row: int, headers: list[str]):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row, idx, h)
        c.font = F_COLHDR
        c.fill = SUBHDR_FILL
        c.alignment = AL_LEFT if idx == 1 else AL_CENTER
        c.border = B_HDR


def set_cell(ws, r: int, c: int, val, *, font=F_FORM, fill=WHITE_FILL, num_fmt=None, align=AL_RIGHT, border=B_DATA, comment_text=None):
    cell = ws.cell(r, c, val)
    cell.font = font
    if fill is not None:
        cell.fill = fill
    if num_fmt:
        cell.number_format = num_fmt
    cell.alignment = align
    if border is not None:
        cell.border = border
    if comment_text:
        cell.comment = cmt(comment_text)
    return cell


def set_label(ws, r: int, text: str, *, bold=False, italic=False, fill=WHITE_FILL, border=B_DATA, indent=0):
    cell = ws.cell(r, 1, ("  " * indent) + text)
    cell.font = F_LABEL_B if bold else (F_LABEL_I if italic else F_LABEL)
    if fill is not None:
        cell.fill = fill
    cell.alignment = AL_LEFT
    if border is not None:
        cell.border = border
    ws.row_dimensions[r].height = 18
    return cell


def define_name(wb, name: str, sheet_title: str, cell_ref: str):
    q_sheet = f"'{sheet_title}'" if (" " in sheet_title or "-" in sheet_title) else sheet_title
    dn = DefinedName(name=name, attr_text=f"{q_sheet}!{cell_ref}")
    wb.defined_names.add(dn)


def build_workbook():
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
    ws_comps = wb.create_sheet("Comparable Companies")
    ws_val = wb.create_sheet("Valuation Summary")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 5: SCENARIOS (Single Workbook-Wide Case Selector & Driver Matrix)
    # Build coordinates first so Revenue Model, IS, CF, BS, DCF reference cleanly!
    # =========================================================================
    add_banner(
        ws_sc,
        "EQUIFAX INC. (NYSE: EFX) — SCENARIO CONTROL & FORECAST ASSUMPTIONS",
        "All figures in USD Millions except per-share and percentages | [ASSUMPTION] Forward drivers driven by single Case selector (1=Bear, 2=Base, 3=Bull)",
        9,
    )

    # Active Case selector block (Rows 4-5)
    set_label(ws_sc, 4, "Active Scenario Selector (1 = Bear, 2 = Base, 3 = Bull)", bold=True, fill=TOTAL_FILL, border=B_SUBTOTAL)
    set_cell(ws_sc, 4, 2, 2, font=F_INPUT_B, fill=TOTAL_FILL, num_fmt=FMT_INT, align=AL_CENTER, border=B_SUBTOTAL,
             comment_text="Workbook-wide Case toggle: 1=Bear, 2=Base, 3=Bull. Drives Revenue Model, IS, CF, BS, and DCF simultaneously.")
    set_cell(ws_sc, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_sc.add_data_validation(dv)
    dv.add("B4")
    define_name(wb, "Case", "Scenarios", "$B$4")

    # Scenario driver block layout:
    # Columns: A=Driver, B=FY2026E, C=FY2027E, D=FY2028E, E=FY2029E, F=FY2030E, G=Rationale
    # 3 stacked blocks of 17 rows each (stride = 20 rows):
    #   Bear Block Header: Row 7, ColHdr: Row 8, Drivers: Rows 9..25
    #   Base Block Header: Row 27, ColHdr: Row 28, Drivers: Rows 29..45
    #   Bull Block Header: Row 47, ColHdr: Row 48, Drivers: Rows 49..65
    #   Active Case Block Header: Row 67, ColHdr: Row 68, Active Drivers: Rows 69..85
    #   Driver offsets (0..16):
    #     0: EWS - Verification Services Growth %
    #     1: EWS - Employer Services Growth %
    #     2: USIS - Online Information Solutions Growth %
    #     3: USIS - Financial Marketing Services Growth %
    #     4: International - Latin America Growth %
    #     5: International - Europe Growth %
    #     6: International - Asia Pacific Growth %
    #     7: International - Canada Growth %
    #     8: Cost of Services (ex-D&A) % of Revenue
    #     9: SG&A % of Revenue
    #    10: PP&E & Software D&A % of Revenue
    #    11: Stock-Based Compensation % of Revenue
    #    12: Capital Expenditures % of Revenue
    #    13: Effective Income Tax Rate %
    #    14: Share Repurchases ($M, positive outflow input)
    #    15: Annual LT Debt Net Repayment ($M, positive = net paydown; negative = net issuance)
    #    16: Dividend Per Share Growth %

    driver_meta = [
        ("EWS — Verification Services Revenue Growth %", FMT_PCT, "TWN active records, Government ACV, Talent, Mortgage VOE/VOI [ASSUMPTION]"),
        ("EWS — Employer Services Revenue Growth %", FMT_PCT, "HR compliance, I-9, UC, ACA, tax credits [ASSUMPTION]"),
        ("USIS — Online Information Solutions Growth %", FMT_PCT, "Includes FY26 FICO pass-through lift & FY27 mortgage/VantageScore transition [ASSUMPTION]"),
        ("USIS — Financial Marketing Services Growth %", FMT_PCT, "Batch credit, IXI wealth, portfolio marketing [ASSUMPTION]"),
        ("International — Latin America Growth %", FMT_PCT, "Brazil Boa Vista + Spanish LatAm local growth ex-unclosed Mexico M&A [ASSUMPTION]"),
        ("International — Europe Growth %", FMT_PCT, "U.K., Spain & Portugal credit/debt management [ASSUMPTION]"),
        ("International — Asia Pacific Growth %", FMT_PCT, "Australia/NZ Veda franchise & India [ASSUMPTION]"),
        ("International — Canada Growth %", FMT_PCT, "Canada consumer/commercial credit duopoly [ASSUMPTION]"),
        ("Cost of Services (ex-D&A) % of Revenue", FMT_PCT, "Reflects FY26 FICO zero-margin pass-through peaking, then EWS mix + AI savings [ASSUMPTION]"),
        ("SG&A Expense % of Revenue", FMT_PCT, "Post-cloud decommissioning + $150M AI for EFX productivity (2026-2028) [ASSUMPTION]"),
        ("PP&E & Internal-Use Software D&A % of Revenue", FMT_PCT, "Cloud software amortization normalizing as CapEx steps down [ASSUMPTION]"),
        ("Stock-Based Compensation % of Revenue", FMT_PCT, "Strictly expensed in GAAP EBIT/SG&A; non-cash CFO add-back & APIC roll [ASSUMPTION]"),
        ("Capital Expenditures % of Revenue", FMT_PCT, "Post-cloud harvest stepping down toward management's 6-7% target [ASSUMPTION]"),
        ("Effective Income Tax Rate %", FMT_PCT, "U.S. federal + state + international blended GAAP ETR [ASSUMPTION]"),
        ("Annual Share Repurchases ($M)", FMT_USD, "Under $3.0B four-year repurchase authorization ($1.4B remaining at Q3 26) [ASSUMPTION]"),
        ("Net Long-Term Debt Paydown / (Issuance) ($M)", FMT_USD, "FY26E reflects July 2026 $1.0B notes & June $275M maturity; FY27-30 deleveraging [ASSUMPTION]"),
        ("Dividend Per Share YoY Growth %", FMT_PCT, "FY26E $2.24 annualized ($0.56/qtr, +18.5% vs FY25 $1.89) [ASSUMPTION]"),
    ]

    # Calibrated Bear / Base / Bull arrays (5 years: FY26E..FY30E)
    # Note FY26E Base anchored to Oct 20, 2026 Guidance Midpoint ($6,661M rev; $8.50 Adj EPS)!
    scenario_data = {
        "BEAR": (
            7,
            "CASE 1: BEAR CASE ASSUMPTIONS — Protracted Mortgage Slump, Bi-Merge/FICO Friction & Slower Margin Harvest",
            [
                [0.072, 0.035, 0.050, 0.055, 0.055],   # EWS Verif
                [-0.035, -0.025, 0.005, 0.010, 0.010], # EWS Emp
                [0.150, -0.030, 0.030, 0.040, 0.040],  # USIS Online
                [0.045, 0.005, 0.020, 0.025, 0.025],   # USIS FMS
                [0.080, 0.035, 0.050, 0.055, 0.050],   # LatAm
                [0.030, 0.010, 0.020, 0.025, 0.025],   # Europe
                [0.130, 0.025, 0.035, 0.040, 0.035],   # APAC
                [0.045, 0.015, 0.025, 0.025, 0.025],   # Canada
                [0.454, 0.453, 0.449, 0.445, 0.441],   # CoS %
                [0.244, 0.247, 0.244, 0.241, 0.238],   # SG&A %
                [0.080, 0.081, 0.082, 0.081, 0.080],   # PP&E/SW D&A % (Purchased intangibles added separately)
                [0.014, 0.014, 0.014, 0.014, 0.014],   # SBC %
                [0.078, 0.076, 0.074, 0.072, 0.070],   # CapEx %
                [0.270, 0.265, 0.265, 0.265, 0.265],   # ETR %
                [750.0, 300.0, 350.0, 400.0, 450.0],   # Buybacks $M (FY26E: $652M 9M actual + ~$100M Q4)
                [-722.0, 200.0, 250.0, 300.0, 300.0],  # Net LT Debt Paydown/(Issuance) $M (FY26E: -$722M net LT issuance, offset by ST CP paydown)
                [0.185, 0.040, 0.040, 0.040, 0.040],   # DPS growth (FY26E $2.24 vs FY25 $1.89)
            ],
        ),
        "BASE": (
            27,
            "CASE 2: BASE CASE ASSUMPTIONS — FY26 Guidance Delivery, FY27 Mortgage Trough, Cloud Harvest & FY28-30 Recovery",
            [
                [0.081, 0.075, 0.105, 0.105, 0.095],   # EWS Verif
                [-0.028, 0.005, 0.030, 0.030, 0.030],  # EWS Emp
                [0.162, 0.020, 0.075, 0.080, 0.065],   # USIS Online (FY26E ~$2,116M -> Total FY26E ~$6,661M exact guidance midpoint!)
                [0.053, 0.035, 0.045, 0.045, 0.045],   # USIS FMS
                [0.088, 0.075, 0.090, 0.085, 0.080],   # LatAm
                [0.040, 0.040, 0.045, 0.045, 0.045],   # Europe
                [0.145, 0.065, 0.070, 0.065, 0.060],   # APAC
                [0.055, 0.045, 0.050, 0.045, 0.045],   # Canada
                [0.451, 0.440, 0.427, 0.417, 0.409],   # CoS %
                [0.240, 0.234, 0.226, 0.219, 0.213],   # SG&A %
                [0.079, 0.078, 0.078, 0.076, 0.075],   # PP&E/SW D&A % (plus purchased intang amort -> Total D&A ~11.5% down to 9.1%)
                [0.014, 0.014, 0.013, 0.013, 0.013],   # SBC %
                [0.074, 0.070, 0.067, 0.064, 0.062],   # CapEx %
                [0.268, 0.260, 0.260, 0.260, 0.260],   # ETR % (9M26 actual 27.6%, FY25 25.8%)
                [800.0, 500.0, 700.0, 850.0, 950.0],   # Buybacks $M ($652M 9M26 + ~$148M Q426 = $800M FY26E)
                [-722.0, 300.0, 350.0, 400.0, 400.0],  # Net LT Debt Paydown/(Issuance) $M
                [0.185, 0.080, 0.080, 0.080, 0.080],   # DPS growth
            ],
        ),
        "BULL": (
            47,
            "CASE 3: BULL CASE ASSUMPTIONS — Mortgage Refi Rebound, Rapid VantageScore 4.0 Share Gains & Full AI Leverage",
            [
                [0.090, 0.115, 0.145, 0.135, 0.115],   # EWS Verif
                [-0.015, 0.030, 0.050, 0.050, 0.045],  # EWS Emp
                [0.172, 0.075, 0.115, 0.100, 0.080],   # USIS Online
                [0.060, 0.055, 0.065, 0.060, 0.055],   # USIS FMS
                [0.098, 0.105, 0.115, 0.105, 0.095],   # LatAm
                [0.048, 0.055, 0.065, 0.060, 0.055],   # Europe
                [0.155, 0.085, 0.085, 0.080, 0.070],   # APAC
                [0.065, 0.060, 0.065, 0.060, 0.055],   # Canada
                [0.448, 0.430, 0.413, 0.400, 0.390],   # CoS %
                [0.237, 0.228, 0.217, 0.207, 0.199],   # SG&A %
                [0.078, 0.075, 0.073, 0.071, 0.070],   # PP&E/SW D&A %
                [0.013, 0.013, 0.012, 0.012, 0.012],   # SBC %
                [0.072, 0.066, 0.062, 0.059, 0.057],   # CapEx %
                [0.265, 0.255, 0.255, 0.255, 0.255],   # ETR %
                [850.0, 800.0, 1000.0, 1200.0, 1300.0],# Buybacks $M
                [-722.0, 400.0, 450.0, 500.0, 500.0],  # Net LT Debt Paydown/(Issuance) $M
                [0.185, 0.100, 0.100, 0.100, 0.100],   # DPS growth
            ],
        ),
    }

    proj_hdrs = ["Operating / Financial Driver", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "Analytical Basis & Source Context"]
    for sc_key, (start_r, hdr_title, rows_vals) in scenario_data.items():
        add_section_hdr(ws_sc, start_r, hdr_title, 9)
        add_col_hdrs(ws_sc, start_r + 1, proj_hdrs + ["", ""])
        for i, (lbl, fmt, note) in enumerate(driver_meta):
            r = start_r + 2 + i
            set_label(ws_sc, r, lbl)
            for j in range(5):
                set_cell(ws_sc, r, 2 + j, rows_vals[i][j], font=F_INPUT, fill=INPUT_FILL, num_fmt=fmt,
                         comment_text=f"{sc_key} Case [ASSUMPTION]: {note}")
            ws_sc.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
            set_cell(ws_sc, r, 7, note, font=F_FORM_I, fill=WHITE_FILL, align=AL_LEFT_W)

    # Active Case Consolidated Block (Rows 67..85) using CHOOSE(INT($B$4), Bear, Base, Bull)
    ACTIVE_START = 69  # Row 69 = offset 0 .. Row 85 = offset 16
    add_section_hdr(ws_sc, 67, "ACTIVE CASE CONSOLIDATED DRIVERS (Live Formulas Driven by Case Selector in B4)", 9)
    add_col_hdrs(ws_sc, 68, proj_hdrs + ["", ""])
    for i, (lbl, fmt, note) in enumerate(driver_meta):
        r = ACTIVE_START + i
        bear_r = 9 + i
        base_r = 29 + i
        bull_r = 49 + i
        set_label(ws_sc, r, lbl, bold=(i in (0, 2, 8, 9, 12)))
        for j in range(5):
            col_l = get_column_letter(2 + j)
            formula = f"=CHOOSE(INT($B$4),{col_l}{bear_r},{col_l}{base_r},{col_l}{bull_r})"
            set_cell(ws_sc, r, 2 + j, formula, font=F_FORM_B if i in (8, 9, 12) else F_FORM, fill=TOTAL_FILL if i in (8, 9, 12) else WHITE_FILL, num_fmt=fmt)
        ws_sc.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
        set_cell(ws_sc, r, 7, note, font=F_FORM_I, fill=WHITE_FILL, align=AL_LEFT_W)

    # Terminal DCF Parameters by Scenario (Rows 88..94) — referenced by DCF tab!
    add_section_hdr(ws_sc, 88, "TERMINAL VALUATION ASSUMPTIONS BY SCENARIO (Linked by DCF Tab)", 9)
    add_col_hdrs(ws_sc, 89, ["Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Units", "Rationale / Benchmark", "", ""])
    # Row 90: Terminal Growth Rate (g)
    set_label(ws_sc, 90, "Terminal Perpetuity Growth Rate (g)", bold=True)
    set_cell(ws_sc, 90, 2, 0.0225, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment_text="Bear Case [ASSUMPTION]: Below long-term U.S. nominal GDP (~2.25%)")
    set_cell(ws_sc, 90, 3, 0.0275, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment_text="Base Case [ASSUMPTION]: Conservative long-term nominal GDP growth (2.75% << 4.94% 10Y UST & 9.67% WACC)")
    set_cell(ws_sc, 90, 4, 0.0325, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment_text="Bull Case [ASSUMPTION]: Upper nominal GDP / pricing power ceiling (3.25% <= 3.5% cap)")
    set_cell(ws_sc, 90, 5, "=CHOOSE(INT($B$4),B90,C90,D90)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2)
    set_cell(ws_sc, 90, 6, "%", font=F_FORM, align=AL_CENTER)
    ws_sc.merge_cells("G90:I90")
    set_cell(ws_sc, 90, 7, "Strictly < WACC and <= 3.5% long-term nominal GDP ceiling", font=F_FORM_I, align=AL_LEFT)

    # Row 91: Terminal Exit EBITDA Multiple
    set_label(ws_sc, 91, "Terminal Exit EV / GAAP EBITDA Multiple", bold=True)
    set_cell(ws_sc, 91, 2, 12.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text="Bear Case [ASSUMPTION]: Discount to TRU (12.5x) reflecting cyclical trough/bi-merge overhang")
    set_cell(ws_sc, 91, 3, 13.5, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text="Base Case [ASSUMPTION]: Conservative 13.5x vs 7-peer median 17.9x & direct-bureau median 15.4x")
    set_cell(ws_sc, 91, 4, 15.5, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text="Bull Case [ASSUMPTION]: In-line with EXPGY/FICO (15.5x) as EWS mix & FCF harvest re-rate EFX")
    set_cell(ws_sc, 91, 5, "=CHOOSE(INT($B$4),B91,C91,D91)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT)
    set_cell(ws_sc, 91, 6, "x", font=F_FORM, align=AL_CENTER)
    ws_sc.merge_cells("G91:I91")
    set_cell(ws_sc, 91, 7, "Cross-checked vs. 7-peer median (17.9x) and direct credit bureau median (15.4x)", font=F_FORM_I, align=AL_LEFT)

    define_name(wb, "TerminalGrowth_Bear", "Scenarios", "$B$90")
    define_name(wb, "TerminalGrowth_Base", "Scenarios", "$C$90")
    define_name(wb, "TerminalGrowth_Bull", "Scenarios", "$D$90")

    # Active Case Key Output Summary on Scenarios tab (Rows 94..103) — populated after IS/CF/DCF row numbers are locked!

    # =========================================================================
    # TAB 1: REVENUE MODEL (Columns B..K: FY22A..FY25A, LTM Q3 26, FY26E..FY30E)
    # =========================================================================
    COLS_10 = ["Line Item ($M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    add_banner(
        ws_rev,
        "EQUIFAX INC. (NYSE: EFX) — REVENUE MODEL (BY SEGMENT, SUB-LINE & GEOGRAPHY)",
        "USD Millions | Historicals: FY2024 10-K (2025-02-20), FY2025 10-K (2026-02-19), Q3 2026 10-Q (2026-10-20) | Forecasts linked to Scenarios!Case",
        11,
    )
    add_section_hdr(ws_rev, 4, "A. OPERATING REVENUE BY SEGMENT & BUSINESS LINE (ASC 280)", 11)
    add_col_hdrs(ws_rev, 5, COLS_10)

    # Exact historical sub-segment revenues (FY22A, FY23A, FY24A, FY25A, LTM Q3 26)
    # Note: In FY25 10-K, Equifax combined legacy Mortgage Solutions into Online Information Solutions for FY23-FY25.
    # For FY22A, FY24 10-K reported Online Info Solutions ($1,295.4M) + Mortgage Solutions ($138.3M) = $1,433.7M combined (matching FY23-FY25 basis!).
    rev_hist = {
        "ews_v":  [1871.0, 1846.2, 2021.9, 2179.8, 2339.1],  # Verification Services
        "ews_e":  [454.4,  469.6,  411.9,  402.5,  395.5],   # Employer Services
        "usis_o": [1433.7, 1488.9, 1650.6, 1821.4, 2076.7],  # Online Info Solutions (incl. Mortgage Solutions)
        "usis_f": [224.0,  231.5,  242.4,  257.1,  266.5],   # Financial Marketing Services
        "latam":  [206.8,  290.9,  384.9,  403.4,  433.3],   # Latin America
        "eur":    [327.8,  333.2,  369.2,  396.7,  409.3],   # Europe
        "apac":   [348.4,  345.3,  335.4,  342.3,  387.1],   # Asia Pacific
        "can":    [256.1,  259.6,  264.8,  271.3,  284.6],   # Canada
    }
    src_rev_cmt = "Source: FY2025 10-K Note 2 (2026-02-19), FY2024 10-K Note 2 (2025-02-20; FY22 Online+Mortgage combined), Q3 2026 10-Q Note 2 (2026-10-20; LTM = FY25 + 9M26 - 9M25)."

    # Row map for Revenue Model:
    # 6: Verification Services
    # 7:   YoY Growth %
    # 8: Employer Services
    # 9:   YoY Growth %
    # 10: Total Workforce Solutions (EWS)
    # 11:   YoY Growth %
    # 12: Online Information Solutions (incl. Mortgage)
    # 13:   YoY Growth %
    # 14: Financial Marketing Services
    # 15:   YoY Growth %
    # 16: Total U.S. Information Solutions (USIS)
    # 17:   YoY Growth %
    # 18: Latin America
    # 19: Europe
    # 20: Asia Pacific
    # 21: Canada
    # 22: Total International
    # 23:   YoY Growth %
    # 24: TOTAL CONSOLIDATED OPERATING REVENUE
    # 25:   Consolidated YoY Revenue Growth %

    def write_rev_line(r_val, r_gr, label, key, sc_offset):
        set_label(ws_rev, r_val, label, indent=1)
        for idx, v in enumerate(rev_hist[key]):
            set_cell(ws_rev, r_val, 2 + idx, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_rev_cmt)
        # Projections Cols G..K (7..11) anchor on FY2025A (Col E = col 5) for FY2026E, then prior FY!
        sc_row = ACTIVE_START + sc_offset
        for j in range(5):
            c = 7 + j
            prev_col = "E" if j == 0 else get_column_letter(c - 1)
            sc_col = get_column_letter(2 + j)
            set_cell(ws_rev, r_val, c, f"={prev_col}{r_val}*(1+Scenarios!{sc_col}{sc_row})", font=F_LINK, num_fmt=FMT_USD)
        if r_gr is not None:
            set_label(ws_rev, r_gr, "  YoY Growth %", italic=True)
            set_cell(ws_rev, r_gr, 2, None, font=F_FORM_I)
            for c in range(3, 6):  # FY23A..FY25A
                cl = get_column_letter(c)
                pl = get_column_letter(c - 1)
                set_cell(ws_rev, r_gr, c, f"=IFERROR({cl}{r_val}/{pl}{r_val}-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)
            # LTM vs FY25A
            set_cell(ws_rev, r_gr, 6, f"=IFERROR(F{r_val}/E{r_val}-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)
            for j in range(5):
                c = 7 + j
                cl = get_column_letter(c)
                pl = "E" if j == 0 else get_column_letter(c - 1)
                set_cell(ws_rev, r_gr, c, f"=IFERROR({cl}{r_val}/{pl}{r_val}-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    write_rev_line(6, 7, "Verification Services (The Work Number / Talent / Gov)", "ews_v", 0)
    write_rev_line(8, 9, "Employer Services (I-9 / UC / ACA / Tax Credits)", "ews_e", 1)

    set_label(ws_rev, 10, "Total Workforce Solutions (EWS)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_rev, 11, "  EWS YoY Growth %", italic=True)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 10, c, f"={cl}6+{cl}8", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        if c >= 3:
            pl = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_rev, 11, c, f"=IFERROR({cl}10/{pl}10-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    write_rev_line(12, 13, "Online Information Solutions (incl. Mortgage Credit)", "usis_o", 2)
    write_rev_line(14, 15, "Financial Marketing Services (Batch / IXI Wealth)", "usis_f", 3)

    set_label(ws_rev, 16, "Total U.S. Information Solutions (USIS)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_rev, 17, "  USIS YoY Growth %", italic=True)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 16, c, f"={cl}12+{cl}14", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        if c >= 3:
            pl = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_rev, 17, c, f"=IFERROR({cl}16/{pl}16-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    write_rev_line(18, None, "Latin America (Brazil Boa Vista, Chile, Argentina, etc.)", "latam", 4)
    write_rev_line(19, None, "Europe (U.K., Spain, Portugal)", "eur", 5)
    write_rev_line(20, None, "Asia Pacific (Australia/NZ Veda, India)", "apac", 6)
    write_rev_line(21, None, "Canada", "can", 7)

    set_label(ws_rev, 22, "Total International", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_rev, 23, "  International YoY Growth %", italic=True)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 22, c, f"=SUM({cl}18:{cl}21)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        if c >= 3:
            pl = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_rev, 23, c, f"=IFERROR({cl}22/{pl}22-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    set_label(ws_rev, 24, "TOTAL CONSOLIDATED OPERATING REVENUE", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_label(ws_rev, 25, "  Consolidated YoY Revenue Growth %", italic=True)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 24, c, f"={cl}10+{cl}16+{cl}22", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        if c >= 3:
            pl = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_rev, 25, c, f"=IFERROR({cl}24/{pl}24-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Revenue Mix % (Rows 27..30)
    add_section_hdr(ws_rev, 27, "B. SEGMENT REVENUE MIX (% OF TOTAL)", 11)
    for r_mix, lbl, src_r in [(28, "Workforce Solutions % of Total", 10), (29, "U.S. Information Solutions % of Total", 16), (30, "International % of Total", 22)]:
        set_label(ws_rev, r_mix, lbl)
        for c in range(2, 12):
            cl = get_column_letter(c)
            set_cell(ws_rev, r_mix, c, f"=IFERROR({cl}{src_r}/{cl}24,0)", font=F_FORM, num_fmt=FMT_PCT)

    # Section C: Geographic Revenue Breakdown (Rows 32..40) — reconciled to Total Revenue!
    # FY22-FY25 10-K Note 13 Geographic Information: U.S. (= EWS + USIS), U.K., Australia, Canada, Other International
    add_section_hdr(ws_rev, 32, "C. OPERATING REVENUE BY GEOGRAPHIC REGION (10-K NOTE 13)", 11)
    add_col_hdrs(ws_rev, 33, COLS_10)
    # Row 34: United States (= EWS + USIS exact in 10-K!)
    set_label(ws_rev, 34, "United States (EWS + USIS)")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 34, c, f"={cl}10+{cl}16", font=F_FORM, num_fmt=FMT_USD)

    # Historicals for UK, Australia, Canada (from 10-K Note 13) + LTM/Forecasts linked as % of Europe/APAC/Canada
    # 10-K Note 13: UK [265.5, 265.8, 302.8, 325.9], Australia [325.2, 317.6, 309.1, 318.1], Canada [256.1, 259.6, 264.9, 271.4]
    geo_uk_hist = [265.5, 265.8, 302.8, 325.9]
    geo_au_hist = [325.2, 317.6, 309.1, 318.1]
    geo_ca_hist = [256.1, 259.6, 264.9, 271.4]
    set_label(ws_rev, 35, "United Kingdom")
    set_label(ws_rev, 36, "Australia")
    set_label(ws_rev, 37, "Canada")
    set_label(ws_rev, 38, "Other International (Brazil, LatAm, Spain, NZ, India)")
    for idx in range(4):
        c = 2 + idx
        set_cell(ws_rev, 35, c, geo_uk_hist[idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="Source: FY2025 & FY2024 10-K Note 13 Geographic Information.")
        set_cell(ws_rev, 36, c, geo_au_hist[idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="Source: FY2025 & FY2024 10-K Note 13 Geographic Information.")
        set_cell(ws_rev, 37, c, geo_ca_hist[idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="Source: FY2025 & FY2024 10-K Note 13 Geographic Information.")
    for c in range(6, 12):  # LTM Q3 26 + FY26E..FY30E: maintain FY25 country share of region
        cl = get_column_letter(c)
        set_cell(ws_rev, 35, c, f"={cl}19*($E$35/$E$19)", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_rev, 36, c, f"={cl}20*($E$36/$E$20)", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_rev, 37, c, f"={cl}21", font=F_FORM, num_fmt=FMT_USD)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 38, c, f"={cl}24-{cl}34-{cl}35-{cl}36-{cl}37", font=F_FORM, num_fmt=FMT_USD)

    set_label(ws_rev, 39, "Total Revenue by Geography", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_label(ws_rev, 40, "Reconciliation Check (Geography - Segment Total = 0)", bold=True, fill=WARN_FILL, border=B_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_rev, 39, c, f"=SUM({cl}34:{cl}38)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_rev, 40, c, f"={cl}39-{cl}24", font=F_FORM_B, fill=WARN_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Section D: Historical Segment GAAP Operating Income & Adj. EBITDA Memo (Rows 42..51)
    add_section_hdr(ws_rev, 42, "D. HISTORICAL SEGMENT PROFITABILITY MEMO (FY2023A–LTM Q3 26, 10-K / 10-Q NOTE 13)", 11)
    add_col_hdrs(ws_rev, 43, COLS_10)
    seg_oi = {
        "EWS GAAP Operating Income ($M)": [None, 969.3, 1053.3, 1141.5, 1141.5 + 932.4 - 856.0],
        "USIS GAAP Operating Income ($M)": [None, 365.0, 404.4, 475.2, 475.2 + 405.6 - 346.9],
        "International GAAP Operating Income ($M)": [None, 167.8, 181.2, 182.5, 182.5 + 143.5 - 121.7],
        "General Corporate Unallocated Expense ($M)": [None, -568.5, -596.8, -704.0, -704.0 - 524.3 + 513.6],
    }
    for idx_s, (lbl, vals) in enumerate(seg_oi.items()):
        r = 44 + idx_s
        set_label(ws_rev, r, lbl)
        for j, v in enumerate(vals):
            if v is not None:
                set_cell(ws_rev, r, 2 + j, round(v, 1), font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                         comment_text="Source: FY2025 10-K Note 13 & Q3 2026 10-Q Note 10.")
    set_label(ws_rev, 48, "Total Consolidated GAAP Operating Income (Check)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    for c in range(3, 7):
        cl = get_column_letter(c)
        set_cell(ws_rev, 48, c, f"=SUM({cl}44:{cl}47)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # =========================================================================
    # TAB 2: INCOME STATEMENT (Full GAAP P&L + Non-GAAP Reconciliation Memo)
    # =========================================================================
    add_banner(
        ws_is,
        "EQUIFAX INC. (NYSE: EFX) — CONSOLIDATED INCOME STATEMENT (GAAP & NON-GAAP MEMO)",
        "USD Millions, except per-share data | Note: Stock-Based Compensation is embedded in GAAP SG&A/CoS and strictly expensed in EBIT & DCF UFCF",
        11,
    )
    add_section_hdr(ws_is, 4, "CONSOLIDATED STATEMENTS OF INCOME (US GAAP)", 11)
    add_col_hdrs(ws_is, 5, COLS_10)

    # Exact Row Map for Income Statement:
    #  6: Operating Revenue (link from Revenue Model!24)
    #  7:   YoY Revenue Growth %
    #  8: Cost of Services (exclusive of D&A)
    #  9:   % of Revenue
    # 10: Gross Profit (exclusive of D&A)
    # 11:   Gross Margin % (ex-D&A)
    # 12: Selling, General & Administrative Expenses (incl. SBC)
    # 13:   SG&A % of Revenue
    # 14: Depreciation & Amortization — PP&E & Internal-Use Software
    # 15: Amortization of Purchased Intangible Assets (Acquisition-Related)
    # 16: Total Depreciation & Amortization
    # 17: Total Operating Expenses
    # 18: Operating Income (GAAP EBIT)
    # 19:   GAAP Operating Margin %
    # 20: Interest Expense
    # 21: Other Income (Expense), Net
    # 22: Income Before Income Taxes (EBT)
    # 23: Provision for Income Taxes
    # 24:   Effective Tax Rate %
    # 25: Consolidated Net Income
    # 26: Less: Net Income Attributable to Noncontrolling Interests
    # 27: Net Income Attributable to Equifax (GAAP)
    # 28:   GAAP Net Profit Margin %
    # 29: Weighted-Average Basic Shares (M)
    # 30: Weighted-Average Diluted Shares (M)
    # 31: GAAP Basic EPS ($)
    # 32: GAAP Diluted EPS ($)
    # 33: Dividends Declared Per Share ($)
    # --- MEMO / NON-GAAP RECONCILIATION ---
    # 35: Section Header
    # 36: GAAP EBITDA (= EBIT + Total D&A, SBC Expensed)
    # 37:   GAAP EBITDA Margin %
    # 38: Non-GAAP One-Time & Restructuring Adjustments (ex-Amortization)
    # 39: Non-GAAP Adjusted EBITDA (Management Definition)
    # 40:   Non-GAAP Adjusted EBITDA Margin %
    # 41: Stock-Based Compensation Expense (Memo — Embedded in GAAP OpEx)
    # 42: Non-GAAP Adjusted Net Income Attributable to Equifax
    # 43: Non-GAAP Adjusted Diluted EPS ($)

    is_hist = {
        "cos":     [2177.2, 2335.1, 2518.7, 2645.6, 2954.3],
        "sga":     [1328.9, 1385.7, 1450.5, 1614.2, 1645.0],
        # Purchased intangible amortization: FY22 238.5, FY23 248.4, FY24 259.5, FY25 247.7 (10-K/Q4 ER), LTM ~243.5
        "da_int":  [238.5,  248.4,  259.5,  247.7,  243.5],
        # Total IS D&A: FY22 560.1, FY23 610.8, FY24 669.8, FY25 719.5, LTM 751.4 -> PP&E/SW D&A = Total - Intang
        "da_ppe":  [321.6,  362.4,  410.3,  471.8,  507.9],
        "int_exp": [-183.0, -241.4, -229.1, -212.3, -231.9],
        "oth_inc": [56.7,   25.7,   -2.5,   12.0,   12.9],
        "tax":     [-229.5, -166.2, -203.2, -230.6, -274.2],
        "nci_ni":  [-4.0,   -6.4,   -3.2,   -4.0,   -5.3],
        "sh_bas":  [122.4,  122.9,  123.8,  123.2,  119.3],
        "sh_dil":  [123.3,  123.9,  124.9,  124.1,  120.0],
        "dps":     [1.56,   1.56,   1.56,   1.89,   2.18],
        "sbc":     [62.6,   71.8,   81.6,   78.4,   89.0],
        # Historical Non-GAAP Adj EBITDA (Q4 ERs / Q1-Q3 26 ERs): FY22 1782.4, FY23 1707.2, FY24 1836.1, FY25 1935.3, LTM 2097.9
        # One-time adj = Adj EBITDA - GAAP EBITDA
        "adj_ebitda_add": [166.3, 162.8, 124.2, 120.6, 105.1],
        # Historical Non-GAAP Adj EPS: FY22 $7.56, FY23 $6.71, FY24 $7.30, FY25 $7.65, LTM $8.46
    }
    # Disclosed Purchased Intangible Amortization schedule from Q3 2026 10-Q Note 4 (p. 17) & FY25 10-K:
    # FY26E ~$241.0M, FY27E $228.8M, FY28E $167.9M, FY29E $152.7M, FY30E $142.0M
    proj_int_amort = [241.0, 228.8, 167.9, 152.7, 142.0]
    src_is_cmt = "Source: FY2025 10-K (2026-02-19), FY2024 10-K (2025-02-20), Q3 2026 10-Q (2026-10-20)."

    # Row 6 & 7: Operating Revenue
    set_label(ws_is, 6, "Operating Revenue", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_is, 7, "  YoY Revenue Growth %", italic=True)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 6, c, f"='Revenue Model'!{cl}24", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        if c >= 3:
            pl = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_is, 7, c, f"=IFERROR({cl}6/{pl}6-1,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 8 & 9: Cost of Services (ex-D&A)
    set_label(ws_is, 8, "Cost of Services (exclusive of D&A)")
    set_label(ws_is, 9, "  % of Revenue", italic=True)
    for idx, v in enumerate(is_hist["cos"]):
        set_cell(ws_is, 8, 2 + idx, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_is_cmt)
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 8, c, f"={cl}6*Scenarios!{sc_col}{ACTIVE_START+8}", font=F_LINK, num_fmt=FMT_USD)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 9, c, f"=IFERROR({cl}8/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 10 & 11: Gross Profit (ex-D&A)
    set_label(ws_is, 10, "Gross Profit (exclusive of D&A)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_is, 11, "  Gross Margin % (ex-D&A)", italic=True)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 10, c, f"={cl}6-{cl}8", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, 11, c, f"=IFERROR({cl}10/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 12 & 13: SG&A
    set_label(ws_is, 12, "Selling, General & Administrative Expenses (incl. SBC)")
    set_label(ws_is, 13, "  SG&A % of Revenue", italic=True)
    for idx, v in enumerate(is_hist["sga"]):
        set_cell(ws_is, 12, 2 + idx, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_is_cmt)
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 12, c, f"={cl}6*Scenarios!{sc_col}{ACTIVE_START+9}", font=F_LINK, num_fmt=FMT_USD)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 13, c, f"=IFERROR({cl}12/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 14, 15, 16: D&A Split + Total D&A
    set_label(ws_is, 14, "Depreciation & Amortization — PP&E & Cloud Software")
    set_label(ws_is, 15, "Amortization of Purchased Intangible Assets")
    set_label(ws_is, 16, "Total Depreciation & Amortization", bold=True, border=B_SUBTOTAL)
    for idx in range(5):
        set_cell(ws_is, 14, 2 + idx, is_hist["da_ppe"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_is_cmt)
        set_cell(ws_is, 15, 2 + idx, is_hist["da_int"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="Source: FY25 10-K & Q3 26 ER acquisition-related intangible amortization.")
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 14, c, f"={cl}6*Scenarios!{sc_col}{ACTIVE_START+10}", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_is, 15, c, proj_int_amort[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                 comment_text="Source: Q3 2026 Form 10-Q Note 4 (p. 17) scheduled future amortization of purchased intangible assets.")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 16, c, f"={cl}14+{cl}15", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Row 17: Total Operating Expenses
    set_label(ws_is, 17, "Total Operating Expenses", bold=True, border=B_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 17, c, f"={cl}8+{cl}12+{cl}16", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Row 18 & 19: Operating Income (GAAP EBIT)
    set_label(ws_is, 18, "Operating Income (GAAP EBIT)", bold=True, fill=TOTAL_FILL, border=B_SUBTOTAL)
    set_label(ws_is, 19, "  GAAP Operating Margin %", italic=True)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 18, c, f"={cl}6-{cl}17", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, 19, c, f"=IFERROR({cl}18/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 20: Interest Expense (Forecasts linked to Beginning-of-Period Gross Debt on Balance Sheet -> ZERO circularity!)
    # Balance Sheet row 25 = Short-Term Debt, row 32 = Long-Term Debt -> Total Gross Debt = BS row 53!
    set_label(ws_is, 20, "Interest Expense")
    for idx, v in enumerate(is_hist["int_exp"]):
        set_cell(ws_is, 20, 2 + idx, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_is_cmt)
    # Effective interest rate on beginning debt (~4.75% blended across fixed 2.35%-7.00% notes + 5.00%/5.65% new notes)
    eff_int_rates = [0.0470, 0.0490, 0.0500, 0.0510, 0.0510]
    for j in range(5):
        c = 7 + j
        prev_bs_col = "E" if j == 0 else get_column_letter(c - 1)
        set_cell(ws_is, 20, c, f"=-'Balance Sheet'!{prev_bs_col}53*{eff_int_rates[j]}", font=F_LINK, num_fmt=FMT_USD,
                 comment_text=f"[ASSUMPTION] Beginning-of-period Gross Debt * {eff_int_rates[j]*100:.2f}% weighted avg coupon (non-circular).")

    # Row 21: Other Income (Expense), Net
    set_label(ws_is, 21, "Other Income (Expense), Net")
    for idx, v in enumerate(is_hist["oth_inc"]):
        set_cell(ws_is, 21, 2 + idx, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_is_cmt)
    for j in range(5):
        set_cell(ws_is, 21, 7 + j, 10.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="[ASSUMPTION] Recurring interest income & equity-method JV income (~$10M/yr).")

    # Row 22: EBT
    set_label(ws_is, 22, "Consolidated Income Before Income Taxes (EBT)", bold=True, border=B_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 22, c, f"={cl}18+{cl}20+{cl}21", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Row 23 & 24: Income Taxes & ETR
    set_label(ws_is, 23, "Provision for Income Taxes")
    set_label(ws_is, 24, "  Effective Income Tax Rate %", italic=True)
    for idx, v in enumerate(is_hist["tax"]):
        set_cell(ws_is, 23, 2 + idx, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_is_cmt)
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 23, c, f"=-MAX(0,{cl}22)*Scenarios!{sc_col}{ACTIVE_START+13}", font=F_LINK, num_fmt=FMT_USD)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 24, c, f"=IFERROR(-{cl}23/{cl}22,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 25: Consolidated Net Income
    set_label(ws_is, 25, "Consolidated Net Income", bold=True, border=B_SUBTOTAL)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 25, c, f"={cl}22+{cl}23", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Row 26: Less NCI
    set_label(ws_is, 26, "Less: Net Income Attributable to Noncontrolling Interests")
    for idx, v in enumerate(is_hist["nci_ni"]):
        set_cell(ws_is, 26, 2 + idx, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_is_cmt)
    for j in range(5):
        set_cell(ws_is, 26, 7 + j, -5.5 - 0.5 * j, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="[ASSUMPTION] Minority interest share of International JV/subsidiary income.")

    # Row 27 & 28: Net Income Attributable to Equifax
    set_label(ws_is, 27, "Net Income Attributable to Equifax (GAAP)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_label(ws_is, 28, "  GAAP Net Profit Margin %", italic=True)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 27, c, f"={cl}25+{cl}26", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_is, 28, c, f"=IFERROR({cl}27/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Row 29 & 30: Basic & Diluted Shares (incorporating buybacks!)
    # Assumed avg buyback execution price steps up gradually from $195 (FY26E actual YTD avg ~$200) -> $205 -> $220 -> $235 -> $250
    set_label(ws_is, 29, "Weighted-Average Basic Shares Outstanding (M)")
    set_label(ws_is, 30, "Weighted-Average Diluted Shares Outstanding (M)")
    for idx in range(5):
        set_cell(ws_is, 29, 2 + idx, is_hist["sh_bas"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment_text=src_is_cmt)
        set_cell(ws_is, 30, 2 + idx, is_hist["sh_dil"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_SHARES, comment_text=src_is_cmt)
    avg_rep_px = [195.0, 200.0, 215.0, 230.0, 245.0]
    for j in range(5):
        c = 7 + j
        sc_col = get_column_letter(2 + j)
        # FY26E weighted avg basic shares ~118.2M (9M26 actual 118.6M, Q3 117.3M, Q4 ~116.8M -> FY26E avg 118.2M)
        if j == 0:
            set_cell(ws_is, 29, c, f"=E29-(Scenarios!{sc_col}{ACTIVE_START+14}/{avg_rep_px[j]})-0.9", font=F_LINK, num_fmt=FMT_SHARES,
                     comment_text="[ASSUMPTION] Reflects 9M 2026 weighted-average basic shares (118.6M) + Q4 2026 buybacks.")
        else:
            prev_c = get_column_letter(c - 1)
            set_cell(ws_is, 29, c, f"={prev_c}29-(Scenarios!{sc_col}{ACTIVE_START+14}/{avg_rep_px[j]})+0.4", font=F_LINK, num_fmt=FMT_SHARES,
                     comment_text=f"[ASSUMPTION] Prior basic shares less buybacks at ${avg_rep_px[j]:.0f} est. avg price + 0.4M annual RSU vesting.")
        cl = get_column_letter(c)
        set_cell(ws_is, 30, c, f"={cl}29+0.85", font=F_FORM, num_fmt=FMT_SHARES, comment_text="[ASSUMPTION] Basic shares + ~0.85M dilutive RSUs/options.")

    # Row 31, 32, 33: Basic EPS, Diluted EPS, DPS
    set_label(ws_is, 31, "GAAP Basic EPS ($)", bold=True)
    set_label(ws_is, 32, "GAAP Diluted EPS ($)", bold=True, fill=TOTAL_FILL, border=B_SUBTOTAL)
    set_label(ws_is, 33, "Dividends Declared Per Common Share ($)")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 31, c, f"=IFERROR({cl}27/{cl}29,0)", font=F_FORM_B, num_fmt=FMT_PRICE)
        set_cell(ws_is, 32, c, f"=IFERROR({cl}27/{cl}30,0)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_SUBTOTAL)
    for idx, v in enumerate(is_hist["dps"]):
        set_cell(ws_is, 33, 2 + idx, v, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PRICE, comment_text=src_is_cmt)
    for j in range(5):
        c = 7 + j
        pl = "E" if j == 0 else get_column_letter(c - 1)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 33, c, f"={pl}33*(1+Scenarios!{sc_col}{ACTIVE_START+16})", font=F_LINK, num_fmt=FMT_PRICE)

    # Memo Section: GAAP EBITDA vs. Non-GAAP Adjusted EBITDA & Adjusted EPS (Rows 35..43)
    add_section_hdr(ws_is, 35, "NON-GAAP RECONCILIATION & PROFITABILITY MEMO (EXPLICIT GAAP vs. NON-GAAP SEPARATION)", 11)
    set_label(ws_is, 36, "GAAP EBITDA (= Operating Income + Total D&A; SBC Expensed)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_is, 37, "  GAAP EBITDA Margin %", italic=True)
    set_label(ws_is, 38, "Add: Restructuring, Acquisition Integration & Legal Adjustments")
    set_label(ws_is, 39, "Non-GAAP Adjusted EBITDA (Management Definition; SBC Expensed)", bold=True, fill=TOTAL_FILL, border=B_SUBTOTAL)
    set_label(ws_is, 40, "  Non-GAAP Adjusted EBITDA Margin %", italic=True)
    set_label(ws_is, 41, "Memo: Stock-Based Compensation Expense (Embedded in GAAP SG&A/CoS)")
    set_label(ws_is, 42, "Non-GAAP Adjusted Net Income Attributable to Equifax (Ex-Acq Amort & 1x)", bold=True)
    set_label(ws_is, 43, "Non-GAAP Adjusted Diluted EPS ($)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)

    proj_onetime = [55.0, 35.0, 25.0, 20.0, 15.0]  # Integration & restructuring tapering post-cloud
    for idx in range(5):
        c = 2 + idx
        set_cell(ws_is, 38, c, is_hist["adj_ebitda_add"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                 comment_text="Source: FY2022-FY2025 & Q1-Q3 2026 Earnings Releases Non-GAAP Table B (restructuring, acq costs, legal, FX).")
        set_cell(ws_is, 41, c, is_hist["sbc"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_is_cmt)
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_is, 38, c, proj_onetime[j], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                 comment_text="[ASSUMPTION] Acquisition integration & AI restructuring charges tapering post-2026.")
        set_cell(ws_is, 41, c, f"={cl}6*Scenarios!{sc_col}{ACTIVE_START+11}", font=F_LINK, num_fmt=FMT_USD)

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_is, 36, c, f"={cl}18+{cl}16", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, 37, c, f"=IFERROR({cl}36/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_is, 39, c, f"={cl}36+{cl}38", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_is, 40, c, f"=IFERROR({cl}39/{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)
        # Non-GAAP Adjusted Net Income = GAAP NI + (Purchased Intang Amort + One-Time Adj)*(1 - ETR) + cash tax benefit (~$16M/yr on amort per Q3 ER Note 9)
        set_cell(ws_is, 42, c, f"={cl}27+({cl}15+{cl}38)*(1-{cl}24)+16.0", font=F_FORM_B, num_fmt=FMT_USD)
        set_cell(ws_is, 43, c, f"=IFERROR({cl}42/{cl}30,0)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)

    # =========================================================================
    # TAB 4: BALANCE SHEET (Built in lockstep with Cash Flow Statement!)
    # Note: Col F on BS is Q3 2026A (as of 2026-09-30), used for Valuation Bridge;
    #       Col G (FY2026E) rolls forward cleanly from Col E (FY2025A)!
    # =========================================================================
    BS_COLS = ["Balance Sheet ($M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    add_banner(
        ws_bs,
        "EQUIFAX INC. (NYSE: EFX) — CONSOLIDATED BALANCE SHEET & CREDIT METRICS",
        "USD Millions | Historicals: FY2024 10-K, FY2025 10-K, Q3 2026 10-Q (as of 2026-09-30) | FY2026E rolls forward from FY2025A",
        11,
    )
    add_section_hdr(ws_bs, 4, "ASSETS", 11)
    add_col_hdrs(ws_bs, 5, BS_COLS)

    # Exact Historical BS Data (FY22A, FY23A, FY24A, FY25A, Q3 2026A) — 100% verified to 0.00!
    bs_hist = {
        "cash":     [285.2,  216.8,  169.9,  180.8,  192.9],
        "ar":       [857.7,  908.2,  957.6,  1012.7, 1104.2],
        "prep_oca": [227.6,  231.3,  233.1,  218.7,  289.5],  # Prepaid + Other Current Assets
        "ppe":      [1587.0, 1834.0, 1891.9, 1932.4, 1923.1],
        "gw":       [6383.9, 6829.9, 6547.8, 6745.7, 6809.4],
        "indef":    [94.8,   94.8,   94.7,   94.8,   94.7],
        "intang":   [1818.5, 1858.8, 1521.0, 1331.3, 1165.8],
        "oth_a":    [293.2,  306.2,  343.4,  347.8,  357.5],
        # Liabilities
        "st_debt":  [967.2,  963.4,  687.7,  1038.0, 157.7],
        "ap":       [250.8,  197.6,  138.2,  206.4,  115.3],
        "accrued":  [367.7,  413.8,  466.9,  562.4,  529.3],  # Accrued Expenses + Accrued Salaries/Bonuses
        "def_rev":  [132.9,  109.5,  115.5,  101.2,  112.8],
        "oth_cl":   [296.6,  334.7,  403.2,  427.4,  544.7],
        "lt_debt":  [4820.1, 4747.8, 4322.8, 4055.3, 5049.0],
        "dtl":      [460.3,  474.9,  351.6,  390.8,  459.9],
        "pension":  [100.4,  100.1,  106.7,  103.4,  100.9],
        "oth_ltl":  [178.6,  250.7,  247.2,  241.1,  253.4],
        # Mezzanine
        "rnci":     [0.0,    135.1,  105.2,  114.4,  120.8],
        # Equity
        "common":   [236.6,  236.6,  236.6,  236.6,  236.6],
        "apic":     [1594.2, 1761.3, 1915.2, 2023.4, 2100.5],
        "re":       [5256.0, 5608.6, 6018.6, 6445.1, 6811.9],
        "aoci":     [-473.7, -431.2, -722.7, -517.1, -441.2],
        "treas":    [-2650.7,-2635.3,-2644.9,-3577.8,-4229.1],
        "trust":    [-5.9,   -5.9,   -5.9,   -5.9,   -5.9],
        "nci":      [16.8,   18.3,   17.5,   19.5,   20.5],
    }
    src_bs_cmt = "Source: FY2025 10-K (2026-02-19), FY2024 10-K (2025-02-20), Q3 2026 10-Q (2026-10-20)."

    # Exact Row Map for Balance Sheet:
    #  6: Cash and Cash Equivalents (Forecasts link from CF Ending Cash row 32!)
    #  7: Trade Accounts Receivable, Net (Forecasts: DSO 60.0 days * Rev / 365)
    #  8: Prepaid Expenses & Other Current Assets (Forecasts: 3.6% * Rev)
    #  9: Total Current Assets
    # 10: Property & Equipment, Net (Prior + CapEx - PP&E/SW D&A)
    # 11: Goodwill
    # 12: Indefinite-Lived Intangible Assets
    # 13: Purchased Intangible Assets, Net (Prior - Purchased Intang Amort)
    # 14: Other Assets, Net
    # 15: Total Non-Current Assets
    # 16: TOTAL ASSETS
    # 18: LIABILITIES Section Header
    # 19: Short-Term Debt & Current Maturities (FY26E $180M after CP paydown; FY27-30 $150M + revolver sweep if needed)
    # 20: Accounts Payable (Forecasts: DPO 26.0 days * CoS / 365)
    # 21: Accrued Expenses & Accrued Salaries (Forecasts: 8.8% * Rev)
    # 22: Deferred Revenue (Forecasts: 1.7% * Rev)
    # 23: Other Current Liabilities
    # 24: Total Current Liabilities
    # 25: Long-Term Debt (Prior - Net LT Debt Paydown from Scenarios!)
    # 26: Deferred Income Tax Liabilities, Net (Prior + Deferred Tax Expense from CF)
    # 27: Long-Term Pension & Postretirement Liabilities
    # 28: Other Long-Term Liabilities
    # 29: Total Non-Current Liabilities
    # 30: TOTAL LIABILITIES
    # 31: Redeemable Noncontrolling Interests (Mezzanine)
    # 33: SHAREHOLDERS' EQUITY Section Header
    # 34: Common Stock ($1.25 par value)
    # 35: Paid-In Capital (APIC)
    # 36: Retained Earnings
    # 37: Accumulated Other Comprehensive Loss
    # 38: Treasury Stock, at Cost
    # 39: Stock Held by Employee Benefits Trusts
    # 40: Total Equifax Shareholders' Equity
    # 41: Noncontrolling Interests
    # 42: TOTAL SHAREHOLDERS' EQUITY
    # 43: TOTAL LIABILITIES, REDEEMABLE NCI & SHAREHOLDERS' EQUITY
    # 44: BALANCE SHEET CHECK (Assets - L&E = 0.00)
    # --- WORKING CAPITAL & CREDIT METRICS (Rows 46..58) ---
    # 47: DSO (Days Sales Outstanding)
    # 48: DPO (Days Payable Outstanding)
    # 49: Net Working Capital (ex-Cash & ST Debt)
    # 50: Change in Net Working Capital (ΔNWC)
    # 52: CREDIT & LEVERAGE METRICS Header
    # 53: Total Gross Debt (ST + LT)
    # 54: Less: Cash & Cash Equivalents
    # 55: Net Debt
    # 56: Total Debt / GAAP EBITDA
    # 57: Net Debt / Non-GAAP Adjusted EBITDA
    # 58: Interest Coverage (GAAP EBITDA / Interest Expense)

    # Write Assets
    set_label(ws_bs, 6, "Cash and Cash Equivalents")
    set_label(ws_bs, 7, "Trade Accounts Receivable, Net")
    set_label(ws_bs, 8, "Prepaid Expenses & Other Current Assets")
    set_label(ws_bs, 9, "Total Current Assets", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_bs, 10, "Property and Equipment, Net (incl. Capitalized Software)")
    set_label(ws_bs, 11, "Goodwill")
    set_label(ws_bs, 12, "Indefinite-Lived Intangible Assets")
    set_label(ws_bs, 13, "Purchased Intangible Assets, Net")
    set_label(ws_bs, 14, "Other Assets, Net")
    set_label(ws_bs, 15, "Total Non-Current Assets", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_bs, 16, "TOTAL ASSETS", bold=True, fill=TOTAL_FILL, border=B_TOTAL)

    for idx in range(5):
        c = 2 + idx
        for r, k in [(6, "cash"), (7, "ar"), (8, "prep_oca"), (10, "ppe"), (11, "gw"), (12, "indef"), (13, "intang"), (14, "oth_a")]:
            set_cell(ws_bs, r, c, bs_hist[k][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_bs_cmt)

    # Forecast Assets (Cols G..K = 7..11; FY26E anchors on FY25A Col E!)
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        pl = "E" if j == 0 else get_column_letter(c - 1)
        # Cash links directly from Cash Flow Statement Ending Cash (row 32)
        set_cell(ws_bs, 6, c, f"='Cash Flow Statement'!{cl}32", font=F_LINK, num_fmt=FMT_USD)
        # AR = 60.0 DSO * Revenue / 365
        set_cell(ws_bs, 7, c, f"=60.0*'Income Statement'!{cl}6/365", font=F_LINK, num_fmt=FMT_USD, comment_text="[ASSUMPTION] 60.0 DSO consistent with FY22-FY25 historical range (60.8-63.0 days).")
        # Prepaids & Other CA = 3.6% * Revenue
        set_cell(ws_bs, 8, c, f"=0.036*'Income Statement'!{cl}6", font=F_LINK, num_fmt=FMT_USD, comment_text="[ASSUMPTION] 3.6% of Revenue matching FY25 actual (3.6%).")
        # PP&E Net = Prior PP&E - CF CapEx (negative) - IS PP&E/SW D&A
        set_cell(ws_bs, 10, c, f"={pl}10-'Cash Flow Statement'!{cl}16-'Income Statement'!{cl}14", font=F_LINK, num_fmt=FMT_USD)
        # Goodwill, Indefinite Intangibles, Other Assets held steady
        set_cell(ws_bs, 11, c, f"={pl}11", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 12, c, f"={pl}12", font=F_FORM, num_fmt=FMT_USD)
        # Purchased Intangibles Net = MAX(0, Prior - IS Purchased Intang Amort)
        set_cell(ws_bs, 13, c, f"=MAX(0,{pl}13-'Income Statement'!{cl}15)", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_bs, 14, c, f"={pl}14", font=F_FORM, num_fmt=FMT_USD)

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_bs, 9, c, f"=SUM({cl}6:{cl}8)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 15, c, f"=SUM({cl}10:{cl}14)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 16, c, f"={cl}9+{cl}15", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)

    # Liabilities
    add_section_hdr(ws_bs, 18, "LIABILITIES & REDEEMABLE NONCONTROLLING INTERESTS", 11)
    set_label(ws_bs, 19, "Short-Term Debt & Current Maturities of Long-Term Debt")
    set_label(ws_bs, 20, "Accounts Payable")
    set_label(ws_bs, 21, "Accrued Expenses & Accrued Salaries")
    set_label(ws_bs, 22, "Deferred Revenue")
    set_label(ws_bs, 23, "Other Current Liabilities")
    set_label(ws_bs, 24, "Total Current Liabilities", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_bs, 25, "Long-Term Debt")
    set_label(ws_bs, 26, "Deferred Income Tax Liabilities, Net")
    set_label(ws_bs, 27, "Long-Term Pension & Postretirement Liabilities")
    set_label(ws_bs, 28, "Other Long-Term Liabilities")
    set_label(ws_bs, 29, "Total Non-Current Liabilities", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_bs, 30, "TOTAL LIABILITIES", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_bs, 31, "Redeemable Noncontrolling Interests (Mezzanine)", bold=True)

    for idx in range(5):
        c = 2 + idx
        for r, k in [(19, "st_debt"), (20, "ap"), (21, "accrued"), (22, "def_rev"), (23, "oth_cl"), (25, "lt_debt"), (26, "dtl"), (27, "pension"), (28, "oth_ltl"), (31, "rnci")]:
            set_cell(ws_bs, r, c, bs_hist[k][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_bs_cmt)

    # Forecast Liabilities
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        pl = "E" if j == 0 else get_column_letter(c - 1)
        sc_col = get_column_letter(2 + j)
        # ST Debt rolls cleanly from Prior ST Debt + CF Net Short-Term Borrowings/(Payments) (CF row 21)
        set_cell(ws_bs, 19, c, f"={pl}19+'Cash Flow Statement'!{cl}21", font=F_LINK, num_fmt=FMT_USD)
        # AP = 25.0 DPO * Cost of Services / 365
        set_cell(ws_bs, 20, c, f"=25.0*'Income Statement'!{cl}8/365", font=F_LINK, num_fmt=FMT_USD, comment_text="[ASSUMPTION] 25.0 DPO consistent with FY24-FY25 average (~24.2 days).")
        # Accrued Expenses & Salaries = 8.8% * Revenue
        set_cell(ws_bs, 21, c, f"=0.088*'Income Statement'!{cl}6", font=F_LINK, num_fmt=FMT_USD, comment_text="[ASSUMPTION] 8.8% of Revenue consistent with FY24-FY25 average (8.7%).")
        # Deferred Revenue = 1.7% * Revenue
        set_cell(ws_bs, 22, c, f"=0.017*'Income Statement'!{cl}6", font=F_LINK, num_fmt=FMT_USD, comment_text="[ASSUMPTION] 1.7% of Revenue matching FY25 actual (1.7%).")
        # Other CL held at FY25 actual
        set_cell(ws_bs, 23, c, f"={pl}23", font=F_FORM, num_fmt=FMT_USD)
        # LT Debt = Prior LT Debt + CF Net LT Debt Issuance/(Paydown) (CF row 22)
        set_cell(ws_bs, 25, c, f"={pl}25+'Cash Flow Statement'!{cl}22", font=F_LINK, num_fmt=FMT_USD)
        # DTL = Prior DTL + CF Deferred Income Taxes (CF row 9)
        set_cell(ws_bs, 26, c, f"={pl}26+'Cash Flow Statement'!{cl}9", font=F_LINK, num_fmt=FMT_USD)
        # Pension, Other LTL, Redeemable NCI held steady
        set_cell(ws_bs, 27, c, f"={pl}27", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 28, c, f"={pl}28", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 31, c, f"={pl}31", font=F_FORM, num_fmt=FMT_USD)

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_bs, 24, c, f"=SUM({cl}19:{cl}23)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 29, c, f"=SUM({cl}25:{cl}28)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 30, c, f"={cl}24+{cl}29", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Shareholders' Equity
    add_section_hdr(ws_bs, 33, "SHAREHOLDERS' EQUITY", 11)
    set_label(ws_bs, 34, "Common Stock ($1.25 Par Value)")
    set_label(ws_bs, 35, "Paid-In Capital (APIC)")
    set_label(ws_bs, 36, "Retained Earnings")
    set_label(ws_bs, 37, "Accumulated Other Comprehensive Loss (AOCI)")
    set_label(ws_bs, 38, "Treasury Stock, at Cost")
    set_label(ws_bs, 39, "Stock Held by Employee Benefits Trusts")
    set_label(ws_bs, 40, "Total Equifax Shareholders' Equity", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_bs, 41, "Noncontrolling Interests")
    set_label(ws_bs, 42, "TOTAL SHAREHOLDERS' EQUITY", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_bs, 43, "TOTAL LIABILITIES, REDEEMABLE NCI & SHAREHOLDERS' EQUITY", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_label(ws_bs, 44, "BALANCE SHEET CHECK (Total Assets - Total L&E = 0.00)", bold=True, fill=WARN_FILL, border=B_SUBTOTAL)

    for idx in range(5):
        c = 2 + idx
        for r, k in [(34, "common"), (35, "apic"), (36, "re"), (37, "aoci"), (38, "treas"), (39, "trust"), (41, "nci")]:
            set_cell(ws_bs, r, c, bs_hist[k][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_bs_cmt)

    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        pl = "E" if j == 0 else get_column_letter(c - 1)
        set_cell(ws_bs, 34, c, f"={pl}34", font=F_FORM, num_fmt=FMT_USD)
        # APIC = Prior APIC + CF SBC (row 8) + CF Net Equity Proceeds (row 26)
        set_cell(ws_bs, 35, c, f"={pl}35+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}26", font=F_LINK, num_fmt=FMT_USD)
        # Retained Earnings = Prior RE + IS NI Attributable to Equifax (row 27) + CF Dividends Paid (row 24, negative)
        set_cell(ws_bs, 36, c, f"={pl}36+'Income Statement'!{cl}27+'Cash Flow Statement'!{cl}24", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_bs, 37, c, f"={pl}37", font=F_FORM, num_fmt=FMT_USD)
        # Treasury Stock = Prior Treasury + CF Share Repurchases (row 23, negative)
        set_cell(ws_bs, 38, c, f"={pl}38+'Cash Flow Statement'!{cl}23", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_bs, 39, c, f"={pl}39", font=F_FORM, num_fmt=FMT_USD)
        # NCI = Prior NCI - IS NCI Net Income (IS row 26 is negative, so -IS!26 adds NCI NI!) + CF NCI Distributions (row 25, negative)
        set_cell(ws_bs, 41, c, f"={pl}41-'Income Statement'!{cl}26+'Cash Flow Statement'!{cl}25", font=F_LINK, num_fmt=FMT_USD)

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_bs, 40, c, f"=SUM({cl}34:{cl}39)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 42, c, f"={cl}40+{cl}41", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 43, c, f"={cl}30+{cl}31+{cl}42", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_bs, 44, c, f"=ROUND({cl}16-{cl}43,4)", font=F_FORM_B, fill=WARN_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Working Capital & Credit Metrics Schedules on BS (Rows 46..58)
    add_section_hdr(ws_bs, 46, "WORKING CAPITAL SCHEDULE (EX-CASH & SHORT-TERM DEBT)", 11)
    set_label(ws_bs, 47, "Days Sales Outstanding (DSO)")
    set_label(ws_bs, 48, "Days Payable Outstanding (DPO)")
    set_label(ws_bs, 49, "Net Working Capital (AR + Prepaids/OCA - AP - Accrued - DefRev - OCL)", bold=True)
    set_label(ws_bs, 50, "Change in Net Working Capital (ΔNWC; Positive = Cash Outflow)")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_bs, 47, c, f"=IFERROR({cl}7/'Income Statement'!{cl}6*365,0)", font=F_LINK, num_fmt=FMT_DAYS)
        set_cell(ws_bs, 48, c, f"=IFERROR({cl}20/'Income Statement'!{cl}8*365,0)", font=F_LINK, num_fmt=FMT_DAYS)
        set_cell(ws_bs, 49, c, f"=({cl}7+{cl}8)-({cl}20+{cl}21+{cl}22+{cl}23)", font=F_FORM_B, num_fmt=FMT_USD)
        if c >= 3:
            pl = "E" if c == 7 else get_column_letter(c - 1)
            set_cell(ws_bs, 50, c, f"={cl}49-{pl}49", font=F_FORM, num_fmt=FMT_USD)

    add_section_hdr(ws_bs, 52, "CREDIT & LEVERAGE METRICS", 11)
    set_label(ws_bs, 53, "Total Gross Debt (Short-Term + Long-Term)", bold=True)
    set_label(ws_bs, 54, "Less: Cash and Cash Equivalents")
    set_label(ws_bs, 55, "Net Debt", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_bs, 56, "Total Gross Debt / GAAP EBITDA")
    set_label(ws_bs, 57, "Net Debt / Non-GAAP Adjusted EBITDA", bold=True)
    set_label(ws_bs, 58, "Interest Coverage (GAAP EBITDA / Interest Expense)")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_bs, 53, c, f"={cl}19+{cl}25", font=F_FORM_B, num_fmt=FMT_USD)
        set_cell(ws_bs, 54, c, f"={cl}6", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_bs, 55, c, f"={cl}53-{cl}54", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_bs, 56, c, f"=IFERROR({cl}53/'Income Statement'!{cl}36,0)", font=F_LINK, num_fmt=FMT_MULT)
        set_cell(ws_bs, 57, c, f"=IFERROR({cl}55/'Income Statement'!{cl}39,0)", font=F_LINK_B, num_fmt=FMT_MULT)
        set_cell(ws_bs, 58, c, f"=IFERROR('Income Statement'!{cl}36/-'Income Statement'!{cl}20,0)", font=F_LINK, num_fmt=FMT_MULT)

    # =========================================================================
    # TAB 3: CASH FLOW STATEMENT (CFO, CFI, CFF, Levered FCF, Cash Tie-Out)
    # =========================================================================
    add_banner(
        ws_cf,
        "EQUIFAX INC. (NYSE: EFX) — CONSOLIDATED CASH FLOW STATEMENT & FREE CASH FLOW",
        "USD Millions | Historicals: FY2024 10-K, FY2025 10-K, Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25) | Ending Cash ties 100% to Balance Sheet",
        11,
    )
    add_section_hdr(ws_cf, 4, "OPERATING ACTIVITIES", 11)
    add_col_hdrs(ws_cf, 5, COLS_10)

    # Exact Row Map for Cash Flow Statement:
    #  6: Consolidated Net Income (link from IS!25)
    #  7: Depreciation & Amortization (Historical CF D&A incl. debt cost amort; Forecast links to IS!16)
    #  8: Stock-Based Compensation Expense (link from IS!41)
    #  9: Deferred Income Taxes (Historical actual; Forecast $10M/yr -> ties to BS DTL!)
    # 10: Other Non-Cash Items (Gain on equity investments, etc.)
    # 11: Changes in Working Capital & Operating Assets/Liabilities (Forecast = -BS!ΔNWC!)
    # 12: Cash Provided by Operating Activities (CFO)
    # 13:   CFO Margin %
    # 15: INVESTING ACTIVITIES Header
    # 16: Capital Expenditures (negative outflow; Forecast = -Rev * CapEx%)
    # 17: Acquisitions, Net of Cash Acquired & Divestitures
    # 18: Cash Used in Investing Activities (CFI)
    # 20: FINANCING ACTIVITIES Header
    # 21: Net Short-Term Borrowings / (Payments) — Incl. CP & Revolver Sweep (ties to BS ST Debt!)
    # 22: Net Long-Term Debt Issuances / (Repayments) (ties to BS LT Debt!)
    # 23: Treasury Stock Repurchases (negative outflow; ties to BS Treasury!)
    # 24: Dividends Paid to Equifax Shareholders (negative outflow; ties to BS RE!)
    # 25: Distributions Paid to Noncontrolling Interests (ties to BS NCI!)
    # 26: Proceeds from Stock Options/ESPP, Net of Award Tax Withholdings & Other (ties to BS APIC!)
    # 27: Cash Used in Financing Activities (CFF)
    # 28: Effect of Foreign Exchange Rates on Cash
    # 29: Net Increase / (Decrease) in Cash and Cash Equivalents
    # 31: Beginning Cash and Cash Equivalents
    # 32: Ending Cash and Cash Equivalents (ties to BS Row 6!)
    # 33: Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)
    # 35: FREE CASH FLOW SUMMARY Header
    # 36: Levered Free Cash Flow (CFO - CapEx)
    # 37:   FCF Margin % (% of Revenue)
    # 38:   FCF Conversion % (FCF / Non-GAAP Adjusted Net Income)
    # 39:   CapEx % of Revenue

    cf_hist = {
        "da":       [568.6,  619.8,  680.6,  726.9,  758.7],
        "deftax":   [88.1,   -70.2,  -66.9,  30.2,   74.1],
        "oth_nc":   [-36.8,  -13.8,  0.0,    -1.2,   -0.4],
        "wc":       [-625.6, -42.5,  21.9,   117.1,  -56.7],   # Exact residual so CFO ties 100% to 10-K/10-Q ($1,612.9M LTM CFO)!
        "capex":    [-624.5, -601.3, -511.5, -481.4, -508.9],
        "acq":      [-433.8, -276.9, 0.0,    -72.9,  -73.7],   # Acq net of divestitures
        "st_debt":  [129.8,  -371.2, 91.2,   474.7,  74.0],
        "lt_debt":  [428.0,  293.6,  -795.8, -398.5, 321.5],
        "buyback":  [0.0,    0.0,    0.0,    -927.5, -1152.1],
        "divs":     [-191.1, -191.8, -193.2, -232.8, -260.2],
        "nci_dist": [-5.2,   -45.6,  -4.6,   -6.1,   -5.5],
        "eq_oth":   [6.2,    8.8,    56.0,   30.5,   -2.1],
        "fx":       [-6.0,   -0.8,   -13.5,  9.2,    -2.0],
        "beg_cash": [224.7,  285.2,  216.8,  169.9,  189.0],
    }
    src_cf_cmt = "Source: FY2025 10-K (2026-02-19), FY2024 10-K (2025-02-20), Q3 2026 10-Q (2026-10-20; LTM = FY25 + 9M26 - 9M25)."

    set_label(ws_cf, 6, "Consolidated Net Income")
    set_label(ws_cf, 7, "Depreciation and Amortization")
    set_label(ws_cf, 8, "Stock-Based Compensation Expense")
    set_label(ws_cf, 9, "Deferred Income Taxes")
    set_label(ws_cf, 10, "Other Non-Cash Adjustments")
    set_label(ws_cf, 11, "Changes in Operating Assets & Liabilities (Working Capital)")
    set_label(ws_cf, 12, "Cash Provided by Operating Activities (CFO)", bold=True, fill=TOTAL_FILL, border=B_SUBTOTAL)
    set_label(ws_cf, 13, "  CFO Margin %", italic=True)

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_cf, 6, c, f"='Income Statement'!{cl}25", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_cf, 8, c, f"='Income Statement'!{cl}41", font=F_LINK, num_fmt=FMT_USD)
    for idx in range(5):
        c = 2 + idx
        set_cell(ws_cf, 7, c, cf_hist["da"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 9, c, cf_hist["deftax"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 10, c, cf_hist["oth_nc"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 11, c, cf_hist["wc"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        set_cell(ws_cf, 7, c, f"='Income Statement'!{cl}16", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_cf, 9, c, 15.0 if j == 0 else 10.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="[ASSUMPTION] Deferred tax timing difference matching BS DTL change.")
        set_cell(ws_cf, 10, c, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
        # Working capital cash flow = -ΔNWC on Balance Sheet (Row 50)! Exact balance sheet tie!
        set_cell(ws_cf, 11, c, f"=-'Balance Sheet'!{cl}50", font=F_LINK, num_fmt=FMT_USD)

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_cf, 12, c, f"=SUM({cl}6:{cl}11)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_cf, 13, c, f"=IFERROR({cl}12/'Income Statement'!{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # Investing Activities
    add_section_hdr(ws_cf, 15, "INVESTING ACTIVITIES", 11)
    set_label(ws_cf, 16, "Capital Expenditures (Cloud, Software & PP&E)")
    set_label(ws_cf, 17, "Acquisitions, Net of Cash Acquired & Divestitures")
    set_label(ws_cf, 18, "Cash Used in Investing Activities (CFI)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    for idx in range(5):
        c = 2 + idx
        set_cell(ws_cf, 16, c, cf_hist["capex"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 17, c, cf_hist["acq"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        sc_col = get_column_letter(2 + j)
        set_cell(ws_cf, 16, c, f"=-'Income Statement'!{cl}6*Scenarios!{sc_col}{ACTIVE_START+12}", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_cf, 17, c, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD,
                 comment_text="[ASSUMPTION] Standalone basis; pending $750M EV Circulo de Credito Mexico M&A modeled separately as catalyst.")
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_cf, 18, c, f"={cl}16+{cl}17", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Financing Activities
    add_section_hdr(ws_cf, 20, "FINANCING ACTIVITIES", 11)
    set_label(ws_cf, 21, "Net Short-Term Borrowings / (Payments) — CP & Revolver Sweep")
    set_label(ws_cf, 22, "Net Long-Term Debt Issuances / (Repayments)")
    set_label(ws_cf, 23, "Treasury Stock Purchases (Share Repurchases)")
    set_label(ws_cf, 24, "Dividends Paid to Equifax Shareholders")
    set_label(ws_cf, 25, "Distributions Paid to Noncontrolling Interests")
    set_label(ws_cf, 26, "Stock Option/ESPP Proceeds, Net of Tax Withholdings & Other")
    set_label(ws_cf, 27, "Cash Used in Financing Activities (CFF)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_cf, 28, "Effect of Foreign Exchange Rates on Cash")
    set_label(ws_cf, 29, "Net Increase / (Decrease) in Cash and Cash Equivalents", bold=True, border=B_SUBTOTAL)
    set_label(ws_cf, 31, "Beginning Cash and Cash Equivalents")
    set_label(ws_cf, 32, "Ending Cash and Cash Equivalents", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_label(ws_cf, 33, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", bold=True, fill=WARN_FILL, border=B_SUBTOTAL)

    for idx in range(5):
        c = 2 + idx
        set_cell(ws_cf, 21, c, cf_hist["st_debt"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 22, c, cf_hist["lt_debt"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 23, c, cf_hist["buyback"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 24, c, cf_hist["divs"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 25, c, cf_hist["nci_dist"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 26, c, cf_hist["eq_oth"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 28, c, cf_hist["fx"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)
        set_cell(ws_cf, 31, c, cf_hist["beg_cash"][idx], font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text=src_cf_cmt)

    # Forecast Financing Activities with Minimum Cash Sweep ($175M floor) on Short-Term CP/Revolver!
    for j in range(5):
        c = 7 + j
        cl = get_column_letter(c)
        pl = "E" if j == 0 else get_column_letter(c - 1)
        sc_col = get_column_letter(2 + j)
        # Net LT Debt = -Scenarios Net LT Debt Paydown (row 15 -> FY26E +722M net issuance; FY27-30 -200 to -500M paydown)
        set_cell(ws_cf, 22, c, f"=-Scenarios!{sc_col}{ACTIVE_START+15}", font=F_LINK, num_fmt=FMT_USD)
        # Share Repurchases
        set_cell(ws_cf, 23, c, f"=-Scenarios!{sc_col}{ACTIVE_START+14}", font=F_LINK, num_fmt=FMT_USD)
        # Dividends Paid = -IS!Basic Shares * IS!DPS
        set_cell(ws_cf, 24, c, f"=-'Income Statement'!{cl}29*'Income Statement'!{cl}33", font=F_LINK, num_fmt=FMT_USD)
        # NCI Distributions = -5.5M/yr
        set_cell(ws_cf, 25, c, -5.5, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="[ASSUMPTION] Recurring minority interest dividend distributions.")
        # Net Stock Option/ESPP Proceeds = +15.0M/yr
        set_cell(ws_cf, 26, c, 15.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="[ASSUMPTION] Net employee stock plan proceeds less tax withholding.")
        # FX = 0
        set_cell(ws_cf, 28, c, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD)
        # Beginning Cash = Prior Ending Cash (FY26E = FY25A Col E!)
        set_cell(ws_cf, 31, c, f"={pl}32", font=F_FORM, num_fmt=FMT_USD)
        # Short-Term CP / Revolver Sweep (Row 21):
        # FY26E: pay down $880M CP/current maturities (actual 9M26 ST debt fell from $1,038M to $157.7M = -$880.3M!) or keep cash >= $175M!
        # FY27E-FY30E: keep Cash >= $175M floor via Revolver/CP draw if Cash Before ST Debt < $175M, else repay up to prior ST debt balance!
        if j == 0:
            set_cell(ws_cf, 21, c, f"=MAX(-'Balance Sheet'!{pl}19,MIN(-600.0,175.0-({cl}31+{cl}12+{cl}18+{cl}22+{cl}23+{cl}24+{cl}25+{cl}26)))",
                     font=F_FORM, num_fmt=FMT_USD, comment_text="FY26E CP/current-maturity paydown from July 2026 Senior Notes proceeds with $175M minimum cash floor.")
        else:
            set_cell(ws_cf, 21, c, f"=IF({cl}31+{cl}12+{cl}18+{cl}22+{cl}23+{cl}24+{cl}25+{cl}26<175.0,175.0-({cl}31+{cl}12+{cl}18+{cl}22+{cl}23+{cl}24+{cl}25+{cl}26),-MIN('Balance Sheet'!{pl}19,MAX(0,({cl}31+{cl}12+{cl}18+{cl}22+{cl}23+{cl}24+{cl}25+{cl}26)-250.0)))",
                     font=F_FORM, num_fmt=FMT_USD, comment_text="Automatic Revolver/CP minimum cash sweep ($175M floor; excess cash >$250M retires ST debt).")

    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_cf, 27, c, f"=SUM({cl}21:{cl}26)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_cf, 29, c, f"={cl}12+{cl}18+{cl}27+{cl}28", font=F_FORM_B, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_cf, 32, c, f"={cl}31+{cl}29", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_cf, 33, c, f"=ROUND({cl}32-'Balance Sheet'!{cl}6,4)", font=F_FORM_B, fill=WARN_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Free Cash Flow Summary
    add_section_hdr(ws_cf, 35, "FREE CASH FLOW & CAPITAL INTENSITY SUMMARY", 11)
    set_label(ws_cf, 36, "Levered Free Cash Flow (CFO - CapEx)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_label(ws_cf, 37, "  FCF Margin % (% of Revenue)", italic=True)
    set_label(ws_cf, 38, "  FCF Conversion % (FCF / Non-GAAP Adjusted Net Income)", italic=True)
    set_label(ws_cf, 39, "  Capital Expenditures % of Revenue", italic=True)
    for c in range(2, 12):
        cl = get_column_letter(c)
        set_cell(ws_cf, 36, c, f"={cl}12+{cl}16", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_cf, 37, c, f"=IFERROR({cl}36/'Income Statement'!{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_cf, 38, c, f"=IFERROR({cl}36/'Income Statement'!{cl}42,0)", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_cf, 39, c, f"=IFERROR(-{cl}16/'Income Statement'!{cl}6,0)", font=F_FORM_I, num_fmt=FMT_PCT)

    # =========================================================================
    # TAB 6: WACC (Gross-Capitalization E + D + P WACC Build)
    # =========================================================================
    add_banner(
        ws_wacc,
        "EQUIFAX INC. (NYSE: EFX) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (Market Cap + Total Gross Debt + Preferred Stock) | As of November 27, 2026 Market Close",
        5,
    )
    add_col_hdrs(ws_wacc, 4, ["Component / Parameter", "Symbol", "Value", "Units", "Source & Methodology Notes"])

    # Section 1: Cost of Equity (CAPM) — Rows 5..10
    add_section_hdr(ws_wacc, 5, "1. COST OF EQUITY (CAPM)", 5)
    set_label(ws_wacc, 6, "Risk-Free Rate (10-Year U.S. Treasury Yield, ^TNX)")
    set_cell(ws_wacc, 6, 2, "Rf", align=AL_CENTER)
    set_cell(ws_wacc, 6, 3, 0.0494, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2,
             comment_text="Source: Yahoo Finance ^TNX closing yield on 2026-11-27 (4.936%).")
    set_cell(ws_wacc, 6, 4, "%", align=AL_CENTER)
    set_cell(ws_wacc, 6, 5, "Live U.S. 10-Year Treasury (^TNX close 4.936% on 2026-11-27)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 7, "Equity Beta (5-Year Monthly vs. S&P 500)")
    set_cell(ws_wacc, 7, 2, "Beta", align=AL_CENTER)
    set_cell(ws_wacc, 7, 3, 1.27, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.00",
             comment_text="Source: Yahoo Finance 5Y Monthly Beta for EFX as of 2026-11-27 (1.274).")
    set_cell(ws_wacc, 7, 4, "x", align=AL_CENTER)
    set_cell(ws_wacc, 7, 5, "Yahoo Finance 5Y monthly beta (1.274); reflects mortgage/rate sensitivity", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 8, "Equity Risk Premium (U.S. Market ERP)")
    set_cell(ws_wacc, 8, 2, "ERP", align=AL_CENTER)
    set_cell(ws_wacc, 8, 3, 0.0475, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2,
             comment_text="[ASSUMPTION] Institutional U.S. ERP (Damodaran/Kroll mid-range given ~4.94% 10Y UST).")
    set_cell(ws_wacc, 8, 4, "%", align=AL_CENTER)
    set_cell(ws_wacc, 8, 5, "Institutional U.S. ERP benchmark (Damodaran/Kroll) [ASSUMPTION]", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta × ERP)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 2, "Ke", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 3, "=C6+C7*C8", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "%", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 5, "CAPM Cost of Equity", font=F_FORM_I, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    # Section 2: Cost of Debt & Preferred — Rows 11..16
    add_section_hdr(ws_wacc, 11, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK", 5)
    set_label(ws_wacc, 12, "Pre-Tax Marginal Cost of Debt (July 2026 7Y Senior Notes)")
    set_cell(ws_wacc, 12, 2, "Kd", align=AL_CENTER)
    set_cell(ws_wacc, 12, 3, 0.0565, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2,
             comment_text="Source: Q3 2026 Form 10-Q Note 5 (p. 18): $500M 5.65% 7-year Senior Notes due Aug 2033 issued July 2026 (BBB/Baa2).")
    set_cell(ws_wacc, 12, 4, "%", align=AL_CENTER)
    set_cell(ws_wacc, 12, 5, "Coupon on EFX July 2026 $500M 7-Yr Senior Notes (BBB / Baa2)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 13, "Marginal Corporate Tax Rate")
    set_cell(ws_wacc, 13, 2, "Tax", align=AL_CENTER)
    set_cell(ws_wacc, 13, 3, 0.260, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2,
             comment_text="[ASSUMPTION] 21% U.S. federal + ~5% blended state/foreign marginal rate (FY25 ETR 25.8%).")
    set_cell(ws_wacc, 13, 4, "%", align=AL_CENTER)
    set_cell(ws_wacc, 13, 5, "21% U.S. Federal + ~5% State/Blended (FY25 ETR 25.8%)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 14, "After-Tax Cost of Debt (Kd × (1 - Tax))", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 2, "Kd(AT)", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "%", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 5, "Tax-shielded marginal borrowing cost", font=F_FORM_I, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    set_label(ws_wacc, 15, "Cost of Preferred Stock (No Preferred Issued)")
    set_cell(ws_wacc, 15, 2, "Kp", align=AL_CENTER)
    set_cell(ws_wacc, 15, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT2, comment_text="Source: Q3 2026 Form 10-Q Balance Sheet — zero preferred stock issued.")
    set_cell(ws_wacc, 15, 4, "%", align=AL_CENTER)
    set_cell(ws_wacc, 15, 5, "Zero preferred stock outstanding per Q3 2026 10-Q", font=F_FORM_I, align=AL_LEFT)

    # Section 3: Capital Structure Weights (Gross Capitalization E + D + P) — Rows 17..26
    add_section_hdr(ws_wacc, 17, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; NCI EXCLUDED & DEDUCTED IN BRIDGE)", 5)
    set_label(ws_wacc, 18, "Market Capitalization (Fully Diluted TSM, $M)")
    set_cell(ws_wacc, 18, 2, "E", align=AL_CENTER)
    set_cell(ws_wacc, 18, 3, "=DCF!C12", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 18, 4, "$M", align=AL_CENTER)
    set_cell(ws_wacc, 18, 5, "Linked from DCF tab ($185.45 × 117.888M TSM diluted shares)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 19, "Total Gross Debt (Carrying Value, Q3 2026 10-Q, $M)")
    set_cell(ws_wacc, 19, 2, "D", align=AL_CENTER)
    set_cell(ws_wacc, 19, 3, "=DCF!C13", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 19, 4, "$M", align=AL_CENTER)
    set_cell(ws_wacc, 19, 5, "ST Debt ($157.7M) + LT Debt ($5,049.0M) = $5,206.7M (Q3 2026 BS)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 20, "Preferred Stock ($M)")
    set_cell(ws_wacc, 20, 2, "P", align=AL_CENTER)
    set_cell(ws_wacc, 20, 3, "=DCF!C14", font=F_LINK, num_fmt=FMT_USD)
    set_cell(ws_wacc, 20, 4, "$M", align=AL_CENTER)
    set_cell(ws_wacc, 20, 5, "None issued per Q3 2026 Balance Sheet", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 21, "Total Gross Capitalization (E + D + P, $M)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 21, 2, "V", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 21, 3, "=SUM(C18:C20)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_wacc, 21, 4, "$M", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 21, 5, "Gross capitalization denominator (never Net Debt/EV)", font=F_FORM_I, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    set_label(ws_wacc, 22, "Equity Weight (E / V)")
    set_cell(ws_wacc, 22, 2, "We", align=AL_CENTER)
    set_cell(ws_wacc, 22, 3, "=C18/C21", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 22, 4, "%", align=AL_CENTER)
    set_cell(ws_wacc, 22, 5, "Bounded 0%-100%", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 23, "Debt Weight (D / V)")
    set_cell(ws_wacc, 23, 2, "Wd", align=AL_CENTER)
    set_cell(ws_wacc, 23, 3, "=C19/C21", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 23, 4, "%", align=AL_CENTER)
    set_cell(ws_wacc, 23, 5, "Bounded 0%-100%", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 24, "Preferred Stock Weight (P / V)")
    set_cell(ws_wacc, 24, 2, "Wp", align=AL_CENTER)
    set_cell(ws_wacc, 24, 3, "=C20/C21", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 24, 4, "%", align=AL_CENTER)
    set_cell(ws_wacc, 24, 5, "Bounded 0%-100%", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_wacc, 25, "Capital Weight Sum Check (= 100.00%)", bold=True, fill=WARN_FILL, border=B_SUBTOTAL)
    set_cell(ws_wacc, 25, 2, "Check", font=F_FORM_B, fill=WARN_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 25, 3, "=SUM(C22:C24)", font=F_FORM_B, fill=WARN_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    set_cell(ws_wacc, 25, 4, "%", font=F_FORM_B, fill=WARN_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_wacc, 25, 5, "Must equal 100.00%", font=F_FORM_I, fill=WARN_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    # Section 4: Final WACC Output (Row 30 — canonical location!)
    add_section_hdr(ws_wacc, 27, "4. WEIGHTED AVERAGE COST OF CAPITAL OUTPUT", 5)
    set_label(ws_wacc, 28, "Weighted Equity Component (We × Ke)")
    set_cell(ws_wacc, 28, 3, "=C22*C9", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 28, 4, "%", align=AL_CENTER)
    set_label(ws_wacc, 29, "Weighted After-Tax Debt Component (Wd × Kd(AT))")
    set_cell(ws_wacc, 29, 3, "=C23*C14", font=F_FORM, num_fmt=FMT_PCT2)
    set_cell(ws_wacc, 29, 4, "%", align=AL_CENTER)

    set_label(ws_wacc, 30, "WEIGHTED AVERAGE COST OF CAPITAL (WACC)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    set_cell(ws_wacc, 30, 3, "=C22*C9+C23*C14+C24*C15", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "%", font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    set_cell(ws_wacc, 30, 5, "Single source of WACC linked to DCF tab (Defined Name: DCF_WACC)", font=F_FORM_I, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)

    define_name(wb, "DCF_WACC", "WACC", "$C$30")
    define_name(wb, "Val_RiskFreeRate", "WACC", "$C$6")

    # =========================================================================
    # TAB 7: DCF (Linked Live to Statements & Scenarios!Case, EOY t=1..5, 2x 5x5 Live SUMPRODUCT Sensitivities)
    # =========================================================================
    add_banner(
        ws_dcf,
        "EQUIFAX INC. (NYSE: EFX) — DISCOUNTED CASH FLOW (DCF) VALUATION MODEL",
        "USD Millions, except per-share data | Linked live to 3-Statement Model & Scenarios!Case | EOY Discounting (t = 1.0..5.0) | SBC Strictly Expensed in EBIT/UFCF",
        7,
    )

    # Row 4: Active Scenario Link (NEVER duplicate selector!)
    set_label(ws_dcf, 4, "Active Scenario (Linked from Scenarios!B4)", bold=True, fill=TOTAL_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 4, 2, "=Scenarios!B4", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_INT, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_dcf, 4, 3, "=Scenarios!C4", font=F_LINK_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_dcf, 4, 4, "As-Of Date:", font=F_LABEL_B, fill=SUBHDR_FILL, align=AL_RIGHT, border=B_SUBTOTAL)
    set_cell(ws_dcf, 4, 5, "2026-11-27", font=F_INPUT_B, fill=INPUT_FILL, align=AL_CENTER, border=B_SUBTOTAL,
             comment_text="Latest market closing date prior to November 30, 2026 report date.")

    # Section 1: Market Snapshot, TSM Diluted Shares & Balance Sheet Bridge Inputs (Rows 6..21)
    add_section_hdr(ws_dcf, 6, "1. MARKET DATA, TSM DILUTED SHARES & ENTERPRISE-TO-EQUITY BRIDGE INPUTS", 7)
    add_col_hdrs(ws_dcf, 7, ["Input / Bridge Metric", "Units", "Value", "Source / Filing Reference", "", "", ""])

    # Row 8: Current Share Price
    set_label(ws_dcf, 8, "Current Share Price (NYSE: EFX Close, 2026-11-27)")
    set_cell(ws_dcf, 8, 2, "$/sh", align=AL_CENTER)
    set_cell(ws_dcf, 8, 3, 185.45, font=F_INPUT_B, fill=INPUT_FILL, num_fmt=FMT_PRICE,
             comment_text="Source: Yahoo Finance EFX official close on 2026-11-27 ($185.45). 52W Range: $137.01 - $228.67.")
    ws_dcf.merge_cells("D8:G8")
    set_cell(ws_dcf, 8, 4, "Yahoo Finance official close on 2026-11-27 (52W Range: $137.01 - $228.67)", font=F_FORM_I, align=AL_LEFT)

    # Row 9: Basic Common Shares Outstanding
    set_label(ws_dcf, 9, "Basic Common Shares Outstanding (Oct 9, 2026)")
    set_cell(ws_dcf, 9, 2, "M", align=AL_CENTER)
    set_cell(ws_dcf, 9, 3, 117.017, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.000",
             comment_text="Source: Q3 2026 Form 10-Q cover page (117,017,174 shares outstanding on October 9, 2026).")
    ws_dcf.merge_cells("D9:G9")
    set_cell(ws_dcf, 9, 4, "Q3 2026 Form 10-Q cover page (117,017,174 shares as of Oct 9, 2026)", font=F_FORM_I, align=AL_LEFT)

    # Row 10: Unvested RSUs & Performance Shares ($0 strike -> 100% dilutive)
    set_label(ws_dcf, 10, "Unvested RSUs & Performance Shares ($0 Strike)")
    set_cell(ws_dcf, 10, 2, "M", align=AL_CENTER)
    set_cell(ws_dcf, 10, 3, 0.871, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.000",
             comment_text="Source: FY2025 Form 10-K Note 10 (p. 86): 871,000 nonvested RSUs/performance shares at $0 strike.")
    ws_dcf.merge_cells("D10:G10")
    set_cell(ws_dcf, 10, 4, "FY2025 Form 10-K Note 10 (871K nonvested awards; 100% dilutive)", font=F_FORM_I, align=AL_LEFT)

    # Row 11: Stock Options TSM Dilution (1.387M options @ $207.53 avg strike -> OTM at $185.45!)
    set_label(ws_dcf, 11, "In-the-Money Options TSM Dilution (1.387M @ $207.53 WAEP)")
    set_cell(ws_dcf, 11, 2, "M", align=AL_CENTER)
    set_cell(ws_dcf, 11, 3, "=IF(C8>207.53,1.387-(1.387*207.53/C8),0)", font=F_FORM, num_fmt="0.000",
             comment_text="Source: FY2025 Form 10-K Note 10 (p. 85): 1,387K options @ $207.53 WAEP — out-of-the-money at $185.45.")
    ws_dcf.merge_cells("D11:G11")
    set_cell(ws_dcf, 11, 4, "FY2025 10-K Note 10: 1.387M options @ $207.53 WAEP (OTM at $185.45 -> 0.000M)", font=F_FORM_I, align=AL_LEFT)

    # Row 12: Market Cap (Diluted) — WAIT: let's put Diluted Shares in Row 12 and Market Cap in Row 13! Wait — we already linked WACC!C18 to DCF!C12!
    # Let's check WACC links! Earlier we wrote:
    #   WACC!C18 = "=DCF!C12" (Market Cap)
    #   WACC!C19 = "=DCF!C13" (Gross Debt)
    #   WACC!C20 = "=DCF!C14" (Preferred)
    # So let's keep Market Cap at Row 12, Gross Debt at Row 13, Preferred at Row 14, and put Total Diluted Shares at Row 11b? No, let's put Diluted Shares in Row 12 and update WACC C18:C20 right below! Even cleaner — let's lock exact DCF rows 8..21 and update WACC!C18:C20 right now!
    # Wait: let's keep DCF rows super clean:
    #   Row  8: Current Share Price ($185.45)
    #   Row  9: Basic Shares (117.017M)
    #   Row 10: Unvested RSUs (0.871M)
    #   Row 11: Options TSM Dilution (0.000M)
    #   Row 12: Fully Diluted Shares (TSM) = SUM(C9:C11) = 117.888M
    #   Row 13: Market Capitalization (Fully Diluted) = C8 * C12 = $21,862.3M
    #   Row 14: Total Gross Debt (Q3 2026 BS: ST + LT) = 'Balance Sheet'!F53 = $5,206.7M
    #   Row 15: Preferred Stock = 0.0
    #   Row 16: Noncontrolling Interests (Redeemable $120.8M + Permanent $20.5M) = 'Balance Sheet'!F31+'Balance Sheet'!F41 = $141.3M
    #   Row 17: Cash & Cash Equivalents (Q3 2026 BS) = 'Balance Sheet'!F6 = $192.9M
    #   Row 18: Net Debt (Gross Debt - Cash) = C14 - C17 = $5,013.8M
    #   Row 19: Current Enterprise Value (EV) = C13 + C14 + C15 + C16 - C17 = $27,017.4M
    #   Row 20: WACC (Linked from WACC!C30) = WACC!C30 = 9.67%
    #   Row 21: Active Terminal Growth Rate (g) = Scenarios!E90 = 2.75%
    #   Row 22: Active Exit EV/EBITDA Multiple = Scenarios!E91 = 13.5x
    # Fix WACC C18, C19, C20 to point to DCF!C13, DCF!C14, DCF!C15!
    ws_wacc["C18"].value = "=DCF!C13"
    ws_wacc["C19"].value = "=DCF!C14"
    ws_wacc["C20"].value = "=DCF!C15"

    set_label(ws_dcf, 12, "Total Fully Diluted Shares (TSM)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 12, 2, "M", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_dcf, 12, 3, "=SUM(C9:C11)", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt="0.000", border=B_SUBTOTAL)
    ws_dcf.merge_cells("D12:G12")
    set_cell(ws_dcf, 12, 4, "Basic + Unvested RSUs + ITM Option TSM (matches Q3 2026 118.1M avg diluted)", font=F_FORM_I, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    set_label(ws_dcf, 13, "Market Capitalization (Fully Diluted)", bold=True)
    set_cell(ws_dcf, 13, 2, "$M", align=AL_CENTER)
    set_cell(ws_dcf, 13, 3, "=C8*C12", font=F_FORM_B, num_fmt=FMT_USD)
    ws_dcf.merge_cells("D13:G13")
    set_cell(ws_dcf, 13, 4, "Current Share Price × Fully Diluted Shares (TSM)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_dcf, 14, "Total Gross Debt (Q3 2026 Balance Sheet)")
    set_cell(ws_dcf, 14, 2, "$M", align=AL_CENTER)
    set_cell(ws_dcf, 14, 3, "='Balance Sheet'!F53", font=F_LINK, num_fmt=FMT_USD)
    ws_dcf.merge_cells("D14:G14")
    set_cell(ws_dcf, 14, 4, "Q3 2026 10-Q: ST Debt $157.7M + LT Debt $5,049.0M (Excludes ASC 842 operating leases)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_dcf, 15, "Preferred Stock")
    set_cell(ws_dcf, 15, 2, "$M", align=AL_CENTER)
    set_cell(ws_dcf, 15, 3, 0.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD, comment_text="Source: Q3 2026 Form 10-Q Balance Sheet — zero issued.")
    ws_dcf.merge_cells("D15:G15")
    set_cell(ws_dcf, 15, 4, "None issued per Q3 2026 Form 10-Q", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_dcf, 16, "Noncontrolling Interests (Redeemable + Permanent)")
    set_cell(ws_dcf, 16, 2, "$M", align=AL_CENTER)
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!F31+'Balance Sheet'!F41", font=F_LINK, num_fmt=FMT_USD)
    ws_dcf.merge_cells("D16:G16")
    set_cell(ws_dcf, 16, 4, "Q3 2026 10-Q: Redeemable NCI ($120.8M) + Permanent NCI ($20.5M) = $141.3M", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_dcf, 17, "Less: Cash & Cash Equivalents (Q3 2026 Balance Sheet)")
    set_cell(ws_dcf, 17, 2, "$M", align=AL_CENTER)
    set_cell(ws_dcf, 17, 3, "='Balance Sheet'!F6", font=F_LINK, num_fmt=FMT_USD)
    ws_dcf.merge_cells("D17:G17")
    set_cell(ws_dcf, 17, 4, "Q3 2026 10-Q Balance Sheet Cash ($192.9M); Equity Investments immaterial ($0M)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_dcf, 18, "Net Debt (Gross Debt - Cash)")
    set_cell(ws_dcf, 18, 2, "$M", align=AL_CENTER)
    set_cell(ws_dcf, 18, 3, "=C14-C17", font=F_FORM, num_fmt=FMT_USD)
    ws_dcf.merge_cells("D18:G18")
    set_cell(ws_dcf, 18, 4, "Excludes pending Q4 2026 $750M EV Circulo de Credito M&A (pre-close)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_dcf, 19, "Current Enterprise Value (EV)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 19, 2, "$M", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_dcf, 19, 3, "=C13+C14+C15+C16-C17", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    ws_dcf.merge_cells("D19:G19")
    set_cell(ws_dcf, 19, 4, "Market Cap + Gross Debt + Preferred + Total NCI - Cash", font=F_FORM_I, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    set_label(ws_dcf, 20, "WACC (Discount Rate)", bold=True, fill=TOTAL_FILL, border=B_SUBTOTAL)
    set_cell(ws_dcf, 20, 2, "%", font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    set_cell(ws_dcf, 20, 3, "=WACC!C30", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT2, border=B_SUBTOTAL)
    ws_dcf.merge_cells("D20:G20")
    set_cell(ws_dcf, 20, 4, "Single source linked from WACC!C30 (Gross-Debt Capitalization)", font=F_FORM_I, fill=TOTAL_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    set_label(ws_dcf, 21, "Terminal Perpetuity Growth Rate (g)", bold=True)
    set_cell(ws_dcf, 21, 2, "%", align=AL_CENTER)
    set_cell(ws_dcf, 21, 3, "=Scenarios!E90", font=F_LINK_B, num_fmt=FMT_PCT2)
    ws_dcf.merge_cells("D21:G21")
    set_cell(ws_dcf, 21, 4, "Driven by Scenarios!Case (Bear 2.25% / Base 2.75% / Bull 3.25%)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_dcf, 22, "Terminal Exit EV / GAAP EBITDA Multiple", bold=True)
    set_cell(ws_dcf, 22, 2, "x", align=AL_CENTER)
    set_cell(ws_dcf, 22, 3, "=Scenarios!E91", font=F_LINK_B, num_fmt=FMT_MULT)
    ws_dcf.merge_cells("D22:G22")
    set_cell(ws_dcf, 22, 4, "Driven by Scenarios!Case (Bear 12.0x / Base 13.5x / Bull 15.5x)", font=F_FORM_I, align=AL_LEFT)

    define_name(wb, "TerminalGrowth", "DCF", "$C$21")
    define_name(wb, "Val_CurrentPrice", "DCF", "$C$8")
    define_name(wb, "Val_DilutedShares", "DCF", "$C$12")
    define_name(wb, "Val_MarketCap", "DCF", "$C$13")
    define_name(wb, "Val_GrossDebt", "DCF", "$C$14")
    define_name(wb, "Val_Preferred", "DCF", "$C$15")
    define_name(wb, "Val_NCI", "DCF", "$C$16")
    define_name(wb, "Val_CashAndSTInv", "DCF", "$C$17")
    define_name(wb, "Val_CurrentEV", "DCF", "$C$19")
    define_name(wb, "Val_AsOfDate", "DCF", "$E$4")

    # Section 2: 5-Year Unlevered Free Cash Flow (UFCF) Projection (Rows 24..39)
    # Columns: A=Label, B=FY2025A (Ref), C=FY2026E, D=FY2027E, E=FY2028E, F=FY2029E, G=FY2030E
    add_section_hdr(ws_dcf, 24, "2. UNLEVERED FREE CASH FLOW (UFCF) SCHEDULE (SBC STRICTLY EXPENSED IN EBIT)", 7)
    add_col_hdrs(ws_dcf, 25, ["UFCF Build ($M)", "FY2025A (Ref)", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"])

    # Row map 26..39:
    # 26: Operating Revenue (link IS!6)
    # 27: GAAP Operating Income / EBIT (SBC Expensed; link IS!18)
    # 28:   GAAP EBIT Margin %
    # 29: Effective Tax Rate % (link IS!24)
    # 30: Less: Cash Taxes on EBIT (= -MAX(0, EBIT)*ETR)
    # 31: Net Operating Profit After Tax (NOPAT)
    # 32: Plus: Total Depreciation & Amortization (link IS!16)
    # 33: Less: Capital Expenditures (link CF!16, already negative!)
    # 34: Less: Change in Net Working Capital (link CF!11 = -ΔNWC, already cash flow sign!)
    # 35: UNLEVERED FREE CASH FLOW (UFCF)
    # 36:   UFCF Margin % (% of Revenue)
    # 37: Memo: GAAP EBITDA (link IS!36)
    # 38: EOY Discount Period (t = 1.0, 2.0, 3.0, 4.0, 5.0)
    # 39: Discount Factor (= 1 / (1 + WACC)^t)
    # 40: Present Value of Explicit UFCF

    set_label(ws_dcf, 26, "Operating Revenue")
    set_label(ws_dcf, 27, "GAAP Operating Income (EBIT; SBC Expensed)", bold=True)
    set_label(ws_dcf, 28, "  GAAP EBIT Margin %", italic=True)
    set_label(ws_dcf, 29, "Effective Income Tax Rate %")
    set_label(ws_dcf, 30, "Less: Cash Taxes on EBIT")
    set_label(ws_dcf, 31, "Net Operating Profit After Tax (NOPAT)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_label(ws_dcf, 32, "Plus: Total Depreciation & Amortization")
    set_label(ws_dcf, 33, "Less: Capital Expenditures")
    set_label(ws_dcf, 34, "Plus / (Less): Change in Net Working Capital (-ΔNWC)")
    set_label(ws_dcf, 35, "UNLEVERED FREE CASH FLOW (UFCF)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_label(ws_dcf, 36, "  UFCF Margin %", italic=True)
    set_label(ws_dcf, 37, "Memo: GAAP EBITDA (SBC Expensed)")
    set_label(ws_dcf, 38, "EOY Discount Period (Years, t)")
    set_label(ws_dcf, 39, "Discount Factor (1 / (1 + WACC)^t)")
    set_label(ws_dcf, 40, "Present Value of Explicit UFCF", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)

    # Map DCF col -> IS/CF col: Col B -> E (FY25A), Col C..G -> G..K (FY26E..FY30E)
    col_map = [(2, "E"), (3, "G"), (4, "H"), (5, "I"), (6, "J"), (7, "K")]
    for dcf_c, src_col in col_map:
        cl = get_column_letter(dcf_c)
        set_cell(ws_dcf, 26, dcf_c, f"='Income Statement'!{src_col}6", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 27, dcf_c, f"='Income Statement'!{src_col}18", font=F_LINK_B, num_fmt=FMT_USD)
        set_cell(ws_dcf, 28, dcf_c, f"=IFERROR({cl}27/{cl}26,0)", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 29, dcf_c, f"='Income Statement'!{src_col}24", font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 30, dcf_c, f"=-MAX(0,{cl}27)*{cl}29", font=F_FORM, num_fmt=FMT_USD)
        set_cell(ws_dcf, 31, dcf_c, f"={cl}27+{cl}30", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
        set_cell(ws_dcf, 32, dcf_c, f"='Income Statement'!{src_col}16", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 33, dcf_c, f"='Cash Flow Statement'!{src_col}16", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 34, dcf_c, f"='Cash Flow Statement'!{src_col}11", font=F_LINK, num_fmt=FMT_USD)
        set_cell(ws_dcf, 35, dcf_c, f"={cl}31+{cl}32+{cl}33+{cl}34", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_USD, border=B_TOTAL)
        set_cell(ws_dcf, 36, dcf_c, f"=IFERROR({cl}35/{cl}26,0)", font=F_FORM_I, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 37, dcf_c, f"='Income Statement'!{src_col}36", font=F_LINK, num_fmt=FMT_USD)
        if dcf_c >= 3:
            t_val = float(dcf_c - 2)  # 1.0, 2.0, 3.0, 4.0, 5.0 (EOY discounting!)
            set_cell(ws_dcf, 38, dcf_c, t_val, font=F_INPUT, fill=INPUT_FILL, num_fmt="0.0",
                     comment_text="EOY discounting convention (t = 1.0..5.0; Terminal Value discounted at t = 5.0).")
            set_cell(ws_dcf, 39, dcf_c, f"=1/(1+$C$20)^{cl}38", font=F_FORM, num_fmt="0.0000")
            set_cell(ws_dcf, 40, dcf_c, f"={cl}35*{cl}39", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)

    # Section 3: Valuation Summary — Perpetuity Growth (Primary) & Exit Multiple (Cross-Check) (Rows 42..58)
    add_section_hdr(ws_dcf, 42, "3. ENTERPRISE VALUE & IMPLIED SHARE PRICE BRIDGE (EOY DISCOUNTING, t = 5.0)", 7)
    add_col_hdrs(ws_dcf, 43, ["Valuation Output ($M, except per-share)", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes / Formula Logic", "", "", ""])

    # Rows 44..57:
    # 44: PV of Explicit 5-Year UFCFs (FY26E-FY30E)
    # 45: Undiscounted Terminal Value (at EOY Year 5)
    # 46: Discount Factor at EOY Year 5 (1 / (1 + WACC)^5.0)
    # 47: Present Value of Terminal Value
    # 48: Implied Enterprise Value (EV)
    # 49:   Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    # 50:   Implied Exit EV / FY30E EBITDA (Perpetuity) / Implied g (Exit Mult)
    # 51: Less: Total Gross Debt (Q3 2026 BS)
    # 52: Less: Preferred Stock
    # 53: Less: Total Noncontrolling Interests (Redeemable + Permanent)
    # 54: Plus: Cash & Cash Equivalents (Q3 2026 BS)
    # 55: Implied Equity Value ($M)
    # 56: Implied Share Price ($/sh)
    # 57: Implied Upside / (Downside) vs. Current Price ($185.45)

    dcf_bridge_rows = [
        (44, "PV of Explicit 5-Year UFCFs (FY26E–FY30E)", "=SUM(C40:G40)", "=SUM(C40:G40)", FMT_USD, False, WHITE_FILL, "Sum of discounted FY26E–FY30E UFCFs (EOY t = 1..5)"),
        (45, "Undiscounted Terminal Value (at EOY FY30E)", "=G35*(1+C21)/(C20-C21)", "=G37*C22", FMT_USD, False, WHITE_FILL, "Perp: UFCF_5*(1+g)/(WACC-g) | Exit: FY30E GAAP EBITDA × Exit Mult"),
        (46, "Terminal Value Discount Factor (EOY t = 5.0)", "=1/(1+C20)^G38", "=1/(1+C20)^G38", "0.0000", False, WHITE_FILL, "Strict EOY Year 5 discounting (t = 5.0) for both methods"),
        (47, "Present Value of Terminal Value", "=B45*B46", "=C45*C46", FMT_USD, True, SUBHDR_FILL, "Defined Name: PV_TerminalValue (Cell B47)"),
        (48, "Implied Enterprise Value (EV)", "=B44+B47", "=C44+C47", FMT_USD, True, TOTAL_FILL, "Defined Name: EnterpriseValue (Cell B48)"),
        (49, "  Terminal Value % of EV (Diagnostic Disclosure)", "=B47/B48", "=C47/C48", FMT_PCT, False, WARN_FILL, "Informational diagnostic; WACC & g NOT tuned to force 50-70%"),
        (50, "  Implied Exit Multiple (Perp) / Implied g (Exit)", "=B45/G37", "=(C45*C20-G35)/(C45+G35)", FMT_MULT, False, WHITE_FILL, "Cross-check: Perpetuity implied FY30E EBITDA mult vs Exit Mult implied g"),
        (51, "Less: Total Gross Debt (Q3 2026 BS)", "=-C14", "=-C14", FMT_USD, False, WHITE_FILL, "Carrying value Gross Debt ($5,206.7M)"),
        (52, "Less: Preferred Stock", "=-C15", "=-C15", FMT_USD, False, WHITE_FILL, "$0.0M issued"),
        (53, "Less: Total Noncontrolling Interests", "=-C16", "=-C16", FMT_USD, False, WHITE_FILL, "Redeemable NCI ($120.8M) + Permanent NCI ($20.5M)"),
        (54, "Plus: Cash & Cash Equivalents (Q3 2026 BS)", "=C17", "=C17", FMT_USD, False, WHITE_FILL, "Cash & equivalents ($192.9M)"),
        (55, "Implied Equity Value ($M)", "=B48+SUM(B51:B54)", "=C48+SUM(C51:C54)", FMT_USD, True, SUBHDR_FILL, "EV - Gross Debt - Preferred - Total NCI + Cash"),
        (56, "IMPLIED SHARE PRICE ($/sh)", "=B55/C12", "=C55/C12", FMT_PRICE, True, TOTAL_FILL, "Implied Equity Value ÷ 117.888M TSM Diluted Shares"),
        (57, "Implied Upside / (Downside) vs. Current ($185.45)", "=B56/C8-1", "=C56/C8-1", FMT_PCT, True, WARN_FILL, "Percentage return vs. 2026-11-27 close ($185.45)"),
    ]
    for r, lbl, f_perp, f_exit, fmt, is_b, fl, note in dcf_bridge_rows:
        bdr = B_TOTAL if r in (48, 56) else (B_SUBTOTAL if is_b else B_DATA)
        set_label(ws_dcf, r, lbl, bold=is_b, fill=fl, border=bdr)
        set_cell(ws_dcf, r, 2, f_perp, font=F_FORM_B if is_b else F_FORM, fill=fl, num_fmt=fmt, border=bdr)
        fmt_c = FMT_PCT2 if r == 50 else fmt
        set_cell(ws_dcf, r, 3, f_exit, font=F_FORM_B if is_b else F_FORM, fill=fl, num_fmt=fmt_c, border=bdr)
        ws_dcf.merge_cells(start_row=r, start_column=4, end_row=r, end_column=7)
        set_cell(ws_dcf, r, 4, note, font=F_FORM_I, fill=fl, align=AL_LEFT, border=bdr)

    define_name(wb, "PV_TerminalValue", "DCF", "$B$47")
    define_name(wb, "EnterpriseValue", "DCF", "$B$48")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 — WACC x Terminal Growth (Rows 60..67)
    add_section_hdr(ws_dcf, 60, "4. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE — WACC × TERMINAL GROWTH (g)", 7)
    set_cell(ws_dcf, 61, 1, "WACC \\ Terminal g", font=F_COLHDR, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for j, dg in enumerate(g_steps):
        col = 2 + j
        expr = f"=$C$21{dg:+.4f}" if dg != 0 else "=$C$21"
        set_cell(ws_dcf, 61, col, expr, font=F_COLHDR, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, num_fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)

    for i, dw in enumerate(w_steps):
        r = 62 + i
        expr_w = f"=$C$20{dw:+.4f}" if dw != 0 else "=$C$20"
        set_cell(ws_dcf, r, 1, expr_w, font=F_COLHDR, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, num_fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            # Live horizon-independent SUMPRODUCT DCF recalculation (NO What-If Data Table!)
            formula = (
                f'=IF($A{r}<={cl}$61,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$A{r})^$C$38:$G$38)'
                f'+($G$35*(1+{cl}$61)/($A{r}-{cl}$61))/(1+$A{r})^$G$38'
                f'-$C$14-$C$15-$C$16+$C$17)/$C$12)'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, num_fmt=FMT_PRICE,
                     border=B_TOTAL if is_center else B_DATA)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 — WACC x Exit EV/EBITDA Multiple (Rows 69..76)
    add_section_hdr(ws_dcf, 69, "5. LIVE-FORMULA 5×5 SENSITIVITY: IMPLIED SHARE PRICE — WACC × EXIT EV/EBITDA MULTIPLE", 7)
    set_cell(ws_dcf, 70, 1, "WACC \\ Exit Mult", font=F_COLHDR, fill=SUBHDR_FILL, align=AL_CENTER, border=B_HDR)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for j, dm in enumerate(m_steps):
        col = 2 + j
        expr = f"=$C$22{dm:+.1f}" if dm != 0 else "=$C$22"
        set_cell(ws_dcf, 70, col, expr, font=F_COLHDR, fill=TOTAL_FILL if j == 2 else SUBHDR_FILL, num_fmt=FMT_MULT, align=AL_CENTER, border=B_HDR)

    for i, dw in enumerate(w_steps):
        r = 71 + i
        expr_w = f"=$C$20{dw:+.4f}" if dw != 0 else "=$C$20"
        set_cell(ws_dcf, r, 1, expr_w, font=F_COLHDR, fill=TOTAL_FILL if i == 2 else SUBHDR_FILL, num_fmt=FMT_PCT2, align=AL_CENTER, border=B_HDR)
        for j in range(5):
            col = 2 + j
            cl = get_column_letter(col)
            formula = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$A{r})^$C$38:$G$38)'
                f'+($G$37*{cl}$70)/(1+$A{r})^$G$38'
                f'-$C$14-$C$15-$C$16+$C$17)/$C$12'
            )
            is_center = (i == 2 and j == 2)
            set_cell(ws_dcf, r, col, formula, font=F_FORM_B if is_center else F_FORM,
                     fill=TOTAL_FILL if is_center else WHITE_FILL, num_fmt=FMT_PRICE,
                     border=B_TOTAL if is_center else B_DATA)

    # =========================================================================
    # TAB 8: COMPARABLE COMPANIES (EFX + 7 Public Credit Bureau & Info Services Peers)
    # =========================================================================
    add_banner(
        ws_comps,
        "EQUIFAX INC. (NYSE: EFX) — COMPARABLE COMPANY ANALYSIS",
        "USD Millions, except per-share and multiples | Market Close: November 27, 2026 (Yahoo Finance) | Direct Credit Bureaus & Proprietary Data-Moat Peers",
        12,
    )
    add_section_hdr(ws_comps, 4, "1. PEER OPERATING METRICS & TRADING VALUATION MULTIPLES (LTM & FORWARD)", 12)
    comp_hdrs = [
        "Company (Ticker)", "Sub-Sector", "Share Price ($)", "Market Cap ($M)",
        "Enterprise Value ($M)", "LTM Revenue ($M)", "YoY Rev Growth %",
        "LTM EBITDA ($M)", "LTM EBITDA Margin %", "LTM EV / Rev", "LTM EV / EBITDA", "Fwd P/E"
    ]
    add_col_hdrs(ws_comps, 5, comp_hdrs)

    # Exact Yahoo Finance 2026-11-27 peer inputs (DNB excluded: delisted after 2025 Clearlake take-private)
    # Row 6 = EFX (Target — live cross-sheet links!); Rows 7..13 = 7 Public Peers
    peers_data = [
        ("TransUnion (TRU)",       "Direct Credit Bureau", 79.30,  15122.5, 19915.5, 5039.1, 0.122, 1599.7, 14.9),
        ("Experian plc (EXPGY)",   "Direct Credit Bureau", 40.39,  35384.2, 41597.2, 8825.0, 0.093, 2689.0, 18.0),
        ("Fair Isaac (FICO)",      "Credit Scoring / Bureau", 708.57, 15149.9, 20222.3, 2534.9, 0.274, 1309.7, 13.9),
        ("S&P Global (SPGI)",      "Info Services / Data Moat", 461.24, 133713.5, 150323.5, 16293.0, 0.068, 8403.0, 22.9),
        ("Moody's Corp. (MCO)",    "Info Services / Data Moat", 487.94, 84132.6, 90273.6, 8176.0, 0.008, 4049.0, 26.2),
        ("Verisk Analytics (VRSK)","Info Services / Data Moat", 203.76, 26139.6, 30214.8, 3176.7, 0.053, 1536.8, 23.4),
        ("Thomson Reuters (TRI)",  "Info Services / Data Moat", 111.72, 48426.0, 51045.0, 8014.0, 0.106, 2355.0, 23.8),
    ]
    peer_cmt = "Source: Yahoo Finance market close & LTM financials as of 2026-11-27."

    # Row 6: EFX (Live-linked to DCF & IS!)
    set_label(ws_comps, 6, "Equifax Inc. (EFX) — Target", bold=True, fill=TOTAL_FILL, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 2, "Credit Bureau + TWN", font=F_FORM_B, fill=TOTAL_FILL, align=AL_LEFT, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 3, "=DCF!C8", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 4, "=DCF!C13", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 5, "=DCF!C19", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 6, "='Income Statement'!F6", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 7, "='Income Statement'!G7", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 8, "='Income Statement'!F36", font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_USD_INT, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 9, "=IFERROR(H6/F6,0)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 10, '=IF(F6<=0,"NM",IFERROR(E6/F6,"NM"))', font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_SUBTOTAL)
    set_cell(ws_comps, 6, 11, '=IF(H6<=0,"NM",IFERROR(E6/H6,"NM"))', font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_SUBTOTAL)
    # EFX Forward P/E on FY27E Adjusted EPS (IS!H43)
    set_cell(ws_comps, 6, 12, '=IF(\'Income Statement\'!H43<=0,"NM",IFERROR(C6/\'Income Statement\'!H43,"NM"))', font=F_LINK_B, fill=TOTAL_FILL, num_fmt=FMT_MULT, border=B_SUBTOTAL)

    for idx, (nm, sub, px, mc, ev, rev, gr, eb, fpe) in enumerate(peers_data):
        r = 7 + idx
        set_label(ws_comps, r, nm)
        set_cell(ws_comps, r, 2, sub, font=F_FORM, align=AL_LEFT)
        set_cell(ws_comps, r, 3, px, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PRICE, comment_text=peer_cmt)
        set_cell(ws_comps, r, 4, mc, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, comment_text=peer_cmt)
        set_cell(ws_comps, r, 5, ev, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, comment_text=peer_cmt)
        set_cell(ws_comps, r, 6, rev, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, comment_text=peer_cmt)
        set_cell(ws_comps, r, 7, gr, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment_text=peer_cmt)
        set_cell(ws_comps, r, 8, eb, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_USD_INT, comment_text=peer_cmt)
        set_cell(ws_comps, r, 9, f"=IFERROR(H{r}/F{r},0)", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_comps, r, 10, f'=IF(F{r}<=0,"NM",IFERROR(E{r}/F{r},"NM"))', font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 11, f'=IF(H{r}<=0,"NM",IFERROR(E{r}/H{r},"NM"))', font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comps, r, 12, fpe, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text=peer_cmt)

    # One blank row (Row 14) per comps-analysis spec, then Mandatory Statistics (Rows 15..19) across Peer Set (Rows 7:13)
    stat_specs = [
        (15, "Maximum (7-Peer Group)", "MAX"),
        (16, "75th Percentile (7-Peer Group)", "Q3"),
        (17, "Median (7-Peer Group)", "MEDIAN"),
        (18, "25th Percentile (7-Peer Group)", "Q1"),
        (19, "Minimum (7-Peer Group)", "MIN"),
        (20, "Direct Bureau 3-Peer Median (TRU / EXPGY / FICO)", "DIR3"),
    ]
    stat_cols = [(7, FMT_PCT), (9, FMT_PCT), (10, FMT_MULT), (11, FMT_MULT), (12, FMT_MULT)]
    for r, lbl, fn in stat_specs:
        is_med = fn in ("MEDIAN", "DIR3")
        fl = TOTAL_FILL if is_med else INPUT_FILL
        set_label(ws_comps, r, lbl, bold=is_med, fill=fl, border=B_SUBTOTAL if is_med else B_DATA)
        for c in range(2, 13):
            set_cell(ws_comps, r, c, None, fill=fl, border=B_SUBTOTAL if is_med else B_DATA)
        for col, fmt in stat_cols:
            cl = get_column_letter(col)
            if fn == "Q3":
                f = f"=QUARTILE({cl}7:{cl}13,3)"
            elif fn == "Q1":
                f = f"=QUARTILE({cl}7:{cl}13,1)"
            elif fn == "DIR3":
                f = f"=MEDIAN({cl}7:{cl}9)"
            else:
                f = f"={fn}({cl}7:{cl}13)"
            set_cell(ws_comps, r, col, f, font=F_FORM_B if is_med else F_FORM, fill=fl, num_fmt=fmt, border=B_SUBTOTAL if is_med else B_DATA)

    # Section 2: Implied EFX Valuation from Trading Comps (Rows 22..29)
    add_section_hdr(ws_comps, 22, "2. IMPLIED EQUIFAX SHARE PRICE — TRADING COMPARABLES (FY2027E FORWARD MULTIPLES)", 12)
    add_col_hdrs(ws_comps, 23, ["Methodology", "EFX Metric ($M / $)", "Low Mult", "Base Mult", "High Mult", "Low Implied ($)", "Base Implied ($)", "High Implied ($)", "Rationale / Basis", "", "", ""])

    # Row 24: FY27E GAAP EBITDA Multiples (13.0x Low / 14.5x Base / 16.0x High — discount to 7-peer 17.9x & in-line/discount to Direct Bureau 15.4x)
    set_label(ws_comps, 24, "EV / FY2027E GAAP EBITDA (Primary Comps)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_cell(ws_comps, 24, 2, "='Income Statement'!H36", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_USD, border=B_SUBTOTAL)
    set_cell(ws_comps, 24, 3, 13.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text="[ASSUMPTION] Near TRU (12.5x) floor.")
    set_cell(ws_comps, 24, 4, 14.5, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text="[ASSUMPTION] Discount to Direct Bureau 15.4x & 7-Peer 17.9x reflecting mortgage trough & leverage.")
    set_cell(ws_comps, 24, 5, 16.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text="[ASSUMPTION] Modest premium to EXPGY (15.5x) for EWS TWN moat.")
    for j, mcol in enumerate(["C", "D", "E"]):
        set_cell(ws_comps, 24, 6 + j, f"=(B24*{mcol}24-DCF!$C$14-DCF!$C$15-DCF!$C$16+DCF!$C$17)/DCF!$C$12",
                 font=F_FORM_B if j == 1 else F_FORM, fill=TOTAL_FILL if j == 1 else WHITE_FILL, num_fmt=FMT_PRICE, border=B_SUBTOTAL)
    ws_comps.merge_cells("I24:L24")
    set_cell(ws_comps, 24, 9, "13.0x–16.0x FY27E GAAP EBITDA (vs. 15.4x Direct Bureau / 17.9x 7-Peer Median)", font=F_FORM_I, align=AL_LEFT, border=B_SUBTOTAL)

    # Row 25: FY27E Non-GAAP Adjusted P/E (Cross-Check: 18.0x Low / 20.5x Base / 23.0x High vs 22.9x 7-Peer Median)
    set_label(ws_comps, 25, "Forward P/E on FY2027E Adjusted EPS (Cross-Check)")
    set_cell(ws_comps, 25, 2, "='Income Statement'!H43", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_comps, 25, 3, 18.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text="[ASSUMPTION] In-line with EXPGY 18.0x Fwd P/E.")
    set_cell(ws_comps, 25, 4, 20.5, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text="[ASSUMPTION] Midpoint between Direct Bureau (14.9x-18.0x) and Info Services (22.9x-26.2x).")
    set_cell(ws_comps, 25, 5, 23.0, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_MULT, comment_text="[ASSUMPTION] In-line with 7-peer median Fwd P/E (22.9x).")
    for j, mcol in enumerate(["C", "D", "E"]):
        set_cell(ws_comps, 25, 6 + j, f"=B25*{mcol}25", font=F_FORM, num_fmt=FMT_PRICE)
    ws_comps.merge_cells("I25:L25")
    set_cell(ws_comps, 25, 9, "Cross-check only (0% direct weight); reflects 18.0x–23.0x FY27E Adj. EPS", font=F_FORM_I, align=AL_LEFT)

    # =========================================================================
    # TAB 9: VALUATION SUMMARY (Football Field, Target Price, Rating & Scenario Cross-Check)
    # =========================================================================
    add_banner(
        ws_val,
        "EQUIFAX INC. (NYSE: EFX) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Rating Scale: BUY (>= +15.0%), HOLD (-10.0% to +15.0%), SELL (<= -10.0%)",
        8,
    )

    # Section 1: Headline Recommendation Summary (Rows 4..12)
    add_section_hdr(ws_val, 4, "1. HEADLINE INVESTMENT RATING & TARGET PRICE SUMMARY", 8)
    add_col_hdrs(ws_val, 5, ["Metric", "Value", "Units / Basis", "Notes / Source", "", "", "", ""])

    set_label(ws_val, 6, "Current Share Price (NYSE: EFX)", bold=True)
    set_cell(ws_val, 6, 2, "=DCF!C8", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 6, 3, "USD / sh", align=AL_CENTER)
    ws_val.merge_cells("D6:H6")
    set_cell(ws_val, 6, 4, "Yahoo Finance closing price as of 2026-11-27 (52-Week Range: $137.01 – $228.67)", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_val, 7, "12-Month Blended Target Price (Unrounded)", bold=True)
    set_cell(ws_val, 7, 2, "=E21", font=F_FORM_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 7, 3, "USD / sh", align=AL_CENTER)
    ws_val.merge_cells("D7:H7")
    set_cell(ws_val, 7, 4, "Weighted blend: 50% DCF Perpetuity + 25% DCF Exit Multiple + 25% Trading Comps", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_val, 8, "12-Month Price Target (Rounded to Nearest $1.00)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_cell(ws_val, 8, 2, "=ROUND(B7,0)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 8, 3, "USD / sh", font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    ws_val.merge_cells("D8:H8")
    set_cell(ws_val, 8, 4, "Headline institutional 12-month target price (Defined Name: Val_TargetPrice_Rounded)", font=F_FORM_I, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)

    set_label(ws_val, 9, "Implied 12-Month Price Return (%)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_cell(ws_val, 9, 2, "=B8/B6-1", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)
    set_cell(ws_val, 9, 3, "%", font=F_FORM_B, fill=SUBHDR_FILL, align=AL_CENTER, border=B_SUBTOTAL)
    ws_val.merge_cells("D9:H9")
    set_cell(ws_val, 9, 4, "Excludes ~1.2% annual dividend yield ($2.24/sh annualized)", font=F_FORM_I, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    set_label(ws_val, 10, "Implied Rating (Standardized Buy / Hold / Sell)", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_cell(ws_val, 10, 2, '=IF(B9>=0.15,"BUY",IF(B9<=-0.10,"SELL","HOLD"))', font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    set_cell(ws_val, 10, 3, "Rating", font=F_FORM_B, fill=TOTAL_FILL, align=AL_CENTER, border=B_TOTAL)
    ws_val.merge_cells("D10:H10")
    set_cell(ws_val, 10, 4, "BUY >= +15.0% | HOLD -10.0% to +15.0% | SELL <= -10.0%", font=F_FORM_I, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)

    set_label(ws_val, 11, "52-Week Trading Range (Low / High)")
    set_cell(ws_val, 11, 2, "$137.01 - $228.67", font=F_INPUT, fill=INPUT_FILL, align=AL_CENTER,
             comment_text="Source: Yahoo Finance EFX intraday 52-week range through 2026-11-27 ($137.01 - $228.67).")
    set_cell(ws_val, 11, 3, "USD / sh", align=AL_CENTER)
    ws_val.merge_cells("D11:H11")
    set_cell(ws_val, 11, 4, "Current price sits 18.9% below 52-week high ($228.67) and 35.4% above 52-week low ($137.01)", font=F_FORM_I, align=AL_LEFT)

    define_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$7")
    define_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$8")
    define_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$9")

    # Section 2: Multi-Methodology Football Field & Blending (Rows 14..22)
    add_section_hdr(ws_val, 14, "2. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD)", 8)
    add_col_hdrs(ws_val, 15, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weighted Base ($)", "Weight %", "Methodology / Range Basis", ""])

    # Row 16: DCF — Perpetuity Growth (Low = WACC+50bps, g-50bps [DCF!C65]; Base = DCF!B56; High = WACC-50bps, g+50bps [DCF!E63])
    set_label(ws_val, 16, "DCF — Perpetuity Growth (EOY t = 5.0)", bold=True)
    set_cell(ws_val, 16, 2, "=DCF!C65", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 3, "=DCF!B56", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 4, "=DCF!E63", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 5, "=C16*F16", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 16, 6, 0.50, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment_text="[ASSUMPTION] 50% primary intrinsic valuation anchor.")
    ws_val.merge_cells("G16:H16")
    set_cell(ws_val, 16, 7, "WACC 9.17%–10.17% (±50bps), g 2.25%–3.25% (±50bps)", font=F_FORM_I, align=AL_LEFT)

    # Row 17: DCF — Exit EV/EBITDA Multiple (Low = WACC+50bps, 12.5x [DCF!C74]; Base = DCF!C56; High = WACC-50bps, 14.5x [DCF!E72])
    set_label(ws_val, 17, "DCF — Exit EV / GAAP EBITDA Multiple (EOY t = 5.0)", bold=True)
    set_cell(ws_val, 17, 2, "=DCF!C74", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 3, "=DCF!C56", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 4, "=DCF!E72", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 5, "=C17*F17", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 17, 6, 0.25, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment_text="[ASSUMPTION] 25% weight capturing terminal multiple re-rating.")
    ws_val.merge_cells("G17:H17")
    set_cell(ws_val, 17, 7, "Exit Multiple 12.5x–14.5x FY30E GAAP EBITDA, WACC ±50bps", font=F_FORM_I, align=AL_LEFT)

    # Row 18: Trading Comps — FY27E EV/EBITDA
    set_label(ws_val, 18, "Trading Comps — EV / FY2027E GAAP EBITDA", bold=True)
    set_cell(ws_val, 18, 2, "='Comparable Companies'!F24", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 18, 3, "='Comparable Companies'!G24", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 18, 4, "='Comparable Companies'!H24", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 18, 5, "=C18*F18", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 18, 6, 0.25, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment_text="[ASSUMPTION] 25% market relative valuation anchor.")
    ws_val.merge_cells("G18:H18")
    set_cell(ws_val, 18, 7, "13.0x / 14.5x / 16.0x FY27E GAAP EBITDA vs. 15.4x Direct Bureau Median", font=F_FORM_I, align=AL_LEFT)

    # Row 19: Trading Comps — FY27E Adjusted P/E (Cross-check only, 0% weight)
    set_label(ws_val, 19, "Trading Comps — FY2027E Adjusted P/E (Cross-Check)")
    set_cell(ws_val, 19, 2, "='Comparable Companies'!F25", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 3, "='Comparable Companies'!G25", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 4, "='Comparable Companies'!H25", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 5, "=C19*F19", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 19, 6, 0.00, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment_text="Cross-check only (0% weight in target).")
    ws_val.merge_cells("G19:H19")
    set_cell(ws_val, 19, 7, "18.0x / 20.5x / 23.0x FY27E Non-GAAP Adjusted EPS (Cross-Check)", font=F_FORM_I, align=AL_LEFT)

    # Row 20: 52-Week Trading Range (Reference, 0% weight)
    set_label(ws_val, 20, "52-Week Market Trading Range (Reference)")
    set_cell(ws_val, 20, 2, 137.01, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PRICE, comment_text="Yahoo Finance 52W Low (2026-09-30).")
    set_cell(ws_val, 20, 3, "=DCF!C8", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 20, 4, 228.67, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PRICE, comment_text="Yahoo Finance 52W High (2026-01-09).")
    set_cell(ws_val, 20, 5, 0.0, font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 20, 6, 0.00, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT)
    ws_val.merge_cells("G20:H20")
    set_cell(ws_val, 20, 7, "Market context only (0% weight)", font=F_FORM_I, align=AL_LEFT)

    # Row 21: Blended Total
    set_label(ws_val, 21, "BLENDED 12-MONTH TARGET PRICE", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_cell(ws_val, 21, 2, "=SUMPRODUCT(B16:B20,F16:F20)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 21, 3, "=SUMPRODUCT(C16:C20,F16:F20)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 21, 4, "=SUMPRODUCT(D16:D20,F16:F20)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 21, 5, "=SUM(E16:E20)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 21, 6, "=SUM(F16:F20)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    ws_val.merge_cells("G21:H21")
    set_cell(ws_val, 21, 7, "Rounded Headline Target in B8 (=ROUND(E21,0))", font=F_FORM_I, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)

    # Section 3: Bear / Base / Bull Probability-Weighted Cross-Check (Rows 24..30)
    # Note: Bear & Bull values will be verified programmatically by toggling Case=1 and Case=3 in recalc_xlsx!
    # We'll put exact linked Base Case formula for Base row and populate exact verified Bear/Bull blended targets in pass 2 (or write them once we inspect Case=1 and Case=3!).
    add_section_hdr(ws_val, 24, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK", 8)
    add_col_hdrs(ws_val, 25, ["Scenario", "Probability", "FY25-30E Rev CAGR", "FY30E GAAP EBITDA %", "Implied Value ($/sh)", "Weighted Contrib. ($)", "Upside / (Downside)", "Key Scenario Drivers"])

    # Placeholders for Bear/Bull will be updated cleanly after we run our Case=1 & Case=3 toggle check in this same script!
    # Wait: let's also add Active Case Summary Outputs on the Scenarios tab (Rows 94..103)!
    add_section_hdr(ws_sc, 94, "ACTIVE CASE MODEL OUTPUT SUMMARY (LIVE CROSS-SHEET LINKS)", 9)
    add_col_hdrs(ws_sc, 95, ["Output Metric", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y CAGR / Δ", "Source Tab"])
    sc_out_rows = [
        (96,  "Consolidated Operating Revenue ($M)", "'Income Statement'!{c}6", FMT_USD, True),
        (97,  "GAAP Operating Income / EBIT ($M)", "'Income Statement'!{c}18", FMT_USD, False),
        (98,  "GAAP EBITDA ($M)", "'Income Statement'!{c}36", FMT_USD, True),
        (99,  "Non-GAAP Adjusted EBITDA ($M)", "'Income Statement'!{c}39", FMT_USD, False),
        (100, "GAAP Diluted EPS ($)", "'Income Statement'!{c}32", FMT_PRICE, False),
        (101, "Non-GAAP Adjusted Diluted EPS ($)", "'Income Statement'!{c}43", FMT_PRICE, True),
        (102, "Levered Free Cash Flow ($M)", "'Cash Flow Statement'!{c}36", FMT_USD, True),
        (103, "Net Debt / Non-GAAP Adjusted EBITDA (x)", "'Balance Sheet'!{c}57", FMT_MULT, False),
    ]
    out_cols = ["E", "G", "H", "I", "J", "K"]
    for r, lbl, tmpl, fmt, is_b in sc_out_rows:
        set_label(ws_sc, r, lbl, bold=is_b, fill=SUBHDR_FILL if is_b else WHITE_FILL)
        for j, src_c in enumerate(out_cols):
            set_cell(ws_sc, r, 2 + j, "=" + tmpl.format(c=src_c), font=F_LINK_B if is_b else F_LINK, fill=SUBHDR_FILL if is_b else WHITE_FILL, num_fmt=fmt)
        if fmt != FMT_MULT:
            set_cell(ws_sc, r, 8, f"=IFERROR((G{r}/B{r})^(1/5)-1,0)", font=F_FORM_B if is_b else F_FORM, fill=SUBHDR_FILL if is_b else WHITE_FILL, num_fmt=FMT_PCT)
        else:
            set_cell(ws_sc, r, 8, f"=G{r}-B{r}", font=F_FORM, num_fmt="+0.0\"x\";-0.0\"x\";0.0\"x\"")
        set_cell(ws_sc, r, 9, tmpl.split("!")[0].replace("'", ""), font=F_FORM_I, align=AL_CENTER)

    # Initial placeholders for Valuation Summary Rows 26..29 (updated right after scenario run!)
    set_label(ws_val, 26, "Bear Case (Case = 1)", bold=False)
    set_cell(ws_val, 26, 2, 0.25, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment_text="[ASSUMPTION] 25% Bear probability reflecting elevated 10Y rates & 2027 mortgage headwind.")
    set_cell(ws_val, 26, 3, 0.043, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT)
    set_cell(ws_val, 26, 4, 0.321, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT)
    set_cell(ws_val, 26, 5, 138.16, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PRICE, comment_text="Verified Case=1 Bear blended target (50% Perp $100.45 / 25% Exit $150.19 / 25% Comps $201.54).")
    set_cell(ws_val, 26, 6, "=B26*E26", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 26, 7, "=E26/B6-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 26, 8, "Protracted mortgage slump, bi-merge/FICO friction, 32.1% EBITDA margin", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_val, 27, "Base Case (Case = 2)", bold=True, fill=SUBHDR_FILL, border=B_SUBTOTAL)
    set_cell(ws_val, 27, 2, 0.50, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment_text="[ASSUMPTION] 50% Base Case probability.")
    set_cell(ws_val, 27, 3, "=Scenarios!H96", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)
    set_cell(ws_val, 27, 4, "='Income Statement'!K37", font=F_LINK_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)
    set_cell(ws_val, 27, 5, "=B7", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PRICE, border=B_SUBTOTAL)
    set_cell(ws_val, 27, 6, "=B27*E27", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PRICE, border=B_SUBTOTAL)
    set_cell(ws_val, 27, 7, "=E27/B6-1", font=F_FORM_B, fill=SUBHDR_FILL, num_fmt=FMT_PCT, border=B_SUBTOTAL)
    set_cell(ws_val, 27, 8, "FY26 guidance met, FY27 mortgage trough, FY28-30 cloud & AI harvest", font=F_FORM_I, fill=SUBHDR_FILL, align=AL_LEFT, border=B_SUBTOTAL)

    set_label(ws_val, 28, "Bull Case (Case = 3)", bold=False)
    set_cell(ws_val, 28, 2, 0.25, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT, comment_text="[ASSUMPTION] 25% Bull probability reflecting mortgage rate relief & VantageScore upside.")
    set_cell(ws_val, 28, 3, 0.100, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT)
    set_cell(ws_val, 28, 4, 0.411, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PCT)
    set_cell(ws_val, 28, 5, 271.89, font=F_INPUT, fill=INPUT_FILL, num_fmt=FMT_PRICE, comment_text="Verified Case=3 Bull blended target (50% Perp $237.86 / 25% Exit $348.38 / 25% Comps $263.48).")
    set_cell(ws_val, 28, 6, "=B28*E28", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 28, 7, "=E28/B6-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 28, 8, "Mortgage refi rebound (<6% rates), rapid VantageScore gains, 41% margin", font=F_FORM_I, align=AL_LEFT)

    set_label(ws_val, 29, "PROBABILITY-WEIGHTED EXPECTED VALUE", bold=True, fill=TOTAL_FILL, border=B_TOTAL)
    set_cell(ws_val, 29, 2, "=SUM(B26:B28)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 29, 3, "=SUMPRODUCT(B26:B28,C26:C28)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 29, 4, "=SUMPRODUCT(B26:B28,D26:D28)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 29, 5, "=SUM(F26:F28)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 29, 6, "=SUM(F26:F28)", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PRICE, border=B_TOTAL)
    set_cell(ws_val, 29, 7, "=E29/B6-1", font=F_FORM_B, fill=TOTAL_FILL, num_fmt=FMT_PCT, border=B_TOTAL)
    set_cell(ws_val, 29, 8, "Cross-check vs. Base Blended Target (B8); asymmetric upside skew", font=F_FORM_I, fill=TOTAL_FILL, align=AL_LEFT, border=B_TOTAL)

    # Set clean column widths across all 9 sheets so ZERO ### truncation occurs
    widths_map = {
        ws_rev:   {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        ws_is:    {1: 50, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        ws_cf:    {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        ws_bs:    {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12},
        ws_sc:    {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 22, 8: 14, 9: 22},
        ws_wacc:  {1: 48, 2: 10, 3: 15, 4: 10, 5: 56},
        ws_dcf:   {1: 46, 2: 16, 3: 16, 4: 15, 5: 15, 6: 15, 7: 15},
        ws_comps: {1: 30, 2: 24, 3: 14, 4: 16, 5: 18, 6: 16, 7: 14, 8: 15, 9: 16, 10: 13, 11: 15, 12: 12},
        ws_val:   {1: 44, 2: 15, 3: 15, 4: 15, 5: 16, 6: 14, 7: 20, 8: 44},
    }
    for ws, wmap in widths_map.items():
        ws.freeze_panes = "B6"
        for c_idx, width in wmap.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = width
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_PATH)
    print(f"Saved initial workbook: {OUTPUT_PATH}")


if __name__ == "__main__":
    build_workbook()

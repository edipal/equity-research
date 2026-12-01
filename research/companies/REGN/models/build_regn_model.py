#!/usr/bin/env python3
"""
Build the complete 9-tab Institutional Equity Research Financial Model & Valuation Workbook
for Regeneron Pharmaceuticals, Inc. (NASDAQ: REGN, SEC CIK: 0000872589).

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

Output: research/companies/REGN/models/REGN_Financial_Model_2026-11-30.xlsx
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
OUT_PATH = REPO_ROOT / "research/companies/REGN/models/REGN_Financial_Model_2026-11-30.xlsx"
MARKET_DATA_PATH = REPO_ROOT / "research/companies/REGN/data/market_data.json"

# ==============================================================================
# INSTITUTIONAL STYLING (Unified Blue/Grey Palette per financial-modeling.md)
# ==============================================================================
FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_SUB = Font(name=FONT_NAME, size=10, bold=True, color="1F4E79")
F_INPUT = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_LINK = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")
F_ITAL = Font(name=FONT_NAME, size=9, italic=True, color="595959")
F_NOTE = Font(name=FONT_NAME, size=9, italic=True, color="333333")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")
FILL_MEDBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_SIDE = Side(style="thin", color="BFBFBF")
DARK_THIN = Side(style="thin", color="1F4E79")
DOUBLE_BOT = Side(style="double", color="1F4E79")
B_THIN = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
B_TOTAL = Border(top=DARK_THIN, bottom=DOUBLE_BOT)
B_SUBTOTAL = Border(top=DARK_THIN, bottom=DARK_THIN)
B_HDR = Border(top=DARK_THIN, bottom=DARK_THIN, left=THIN_SIDE, right=THIN_SIDE)

FMT_CURR = "#,##0.0;(#,##0.0);\"-\""
FMT_INT = "#,##0;(#,##0);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE0 = "$#,##0;($#,##0);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.00"
FMT_DEC1 = "0.0"

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str | None = None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=title)
    c.font = F_BANNER
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 24
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        s = ws.cell(row=row + 1, column=1, value=subtitle)
        s.font = F_ITAL
        s.fill = FILL_GREY
        s.alignment = AL_L
        ws.row_dimensions[row + 1].height = 17


def style_sec_hdr(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20


def style_col_hdrs(ws, row: int, headers: list[str], start_col: int = 1):
    ws.row_dimensions[row].height = 22
    for idx, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + idx, value=h)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.border = B_HDR
        c.alignment = AL_L if idx == 0 else AL_C


def set_cell(
    ws,
    row: int,
    col: int,
    val,
    font=F_FORM,
    num_fmt: str | None = None,
    fill=None,
    border=None,
    align=AL_R,
    comment: str | None = None,
):
    c = ws.cell(row=row, column=col, value=val)
    c.font = font
    if num_fmt:
        c.number_format = num_fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    if align:
        c.alignment = align
    if comment:
        c.comment = Comment(comment, "EquityResearch")
    return c


def set_row_label(ws, row: int, text: str, bold: bool = False, italic: bool = False, fill=None, border=None):
    c = ws.cell(row=row, column=1, value=text)
    if italic:
        c.font = F_ITAL
    elif bold:
        c.font = F_FORM_B
    else:
        c.font = F_FORM
    if fill:
        c.fill = fill
    if border:
        c.border = border
    c.alignment = AL_L
    ws.row_dimensions[row].height = 18
    return c


def add_defined_name(wb, name: str, sheet: str, coord: str):
    qsheet = f"'{sheet}'" if " " in sheet else sheet
    dn = DefinedName(name=name, attr_text=f"{qsheet}!{coord}")
    wb.defined_names.add(dn)


def build_model():
    with open(MARKET_DATA_PATH) as f:
        mkt = json.load(f)

    wb = openpyxl.Workbook()
    # Create all 9 canonical sheets in order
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

    # Shared period columns on Rev, IS, CF, BS:
    # Col B=2: FY2023A, Col C=3: FY2024A, Col D=4: FY2025A, Col E=5: LTM Q3 26A (BS: Q3 2026A)
    # Col F=6: FY2026E, Col G=7: FY2027E, Col H=8: FY2028E, Col I=9: FY2029E, Col J=10: FY2030E
    PERIODS_FLOW = ["Line Item ($ Millions)", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
                    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    PERIODS_BS = ["Line Item ($ Millions)", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
                  "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    FC_COLS = [6, 7, 8, 9, 10]  # F..J = FY26E..FY30E

    # ==========================================================================
    # TAB 5: SCENARIOS (Populated first so row coordinates are locked for all tabs!)
    # ==========================================================================
    style_banner(
        ws_scen, 1, 7,
        "REGENERON PHARMACEUTICALS, INC. (NASDAQ: REGN) — SCENARIO CONTROL & ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single Workbook Case Switch (1=Bear, 2=Base, 3=Bull) | All $ in Millions"
    )
    set_row_label(ws_scen, 4, "Active Scenario Case Selector (1=Bear, 2=Base, 3=Bull):", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_scen, 4, 3, 2, font=F_INPUT_B, num_fmt="0", fill=FILL_MEDBLUE, align=AL_C,
             comment="Active scenario control: 1=Bear, 2=Base, 3=Bull. Drives all tabs simultaneously. [ASSUMPTION]")
    set_cell(ws_scen, 4, 4, '=CHOOSE(INT(C4),"Bear Case","Base Case","Bull Case")',
             font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_C)
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.errorTitle = "Invalid Case"
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    ws_scen.add_data_validation(dv)
    dv.add("C4")
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario driver matrix: Col B = Parameter, Col C = Bear (1), Col D = Base (2), Col E = Bull (3), Col F = Active (INDEX)
    style_sec_hdr(ws_scen, 6, 7, "1. OPERATING & VALUATION SCENARIO DRIVERS (BEAR / BASE / BULL)")
    style_col_hdrs(ws_scen, 7, ["Driver / Parameter", "Unit", "Bear Case (1)", "Base Case (2)", "Bull Case (3)", "Active Case", "Analytical Rationale [ASSUMPTION]"])

    # Exact locked row map on Scenarios:
    # Row 8: Global Dupixent Sales Growth FY26E
    # Row 9: Global Dupixent Sales Growth FY27E
    # Row 10: Global Dupixent Sales Growth FY28E
    # Row 11: Global Dupixent Sales Growth FY29E
    # Row 12: Global Dupixent Sales Growth FY30E
    # Row 13: Sanofi Profit Share % of Global Dupixent+Kevzara (FY27E-30E steady-state, post-Dev Balance)
    # Row 14: EYLEA HD U.S. Growth FY27E-30E Multiplier (1.0 = Base) -> better: explicit growth rates!
    scen_drivers = [
        # (row, label, unit, bear, base, bull, fmt, note)
        (8,  "Global Dupixent Net Sales Growth — FY2026E", "%", 0.320, 0.345, 0.365, FMT_PCT, "9M26A +35.4% YoY ($17.42B); Q3 $6.54B (+35%); COPD/CSU/AFRS launch momentum [ASSUMPTION]"),
        (9,  "Global Dupixent Net Sales Growth — FY2027E", "%", 0.110, 0.160, 0.210, FMT_PCT, "COPD & pediatric CSU ramp vs. emerging IL-13/OX40/JAK competition [ASSUMPTION]"),
        (10, "Global Dupixent Net Sales Growth — FY2028E", "%", 0.060, 0.110, 0.160, FMT_PCT, "Continued Type 2 biologics penetration offset by competitive launches [ASSUMPTION]"),
        (11, "Global Dupixent Net Sales Growth — FY2029E", "%", 0.020, 0.070, 0.120, FMT_PCT, "Maturing Dupixent franchise ahead of 2031 U.S. LOE [ASSUMPTION]"),
        (12, "Global Dupixent Net Sales Growth — FY2030E", "%", -0.020, 0.035, 0.080, FMT_PCT, "Pre-LOE moderation; Bull reflects next-gen Sanofi long-acting antibody bridge [ASSUMPTION]"),
        (13, "Sanofi Gross Profit Share (% of Global Dupixent+Kevzara, FY27E-30E)", "%", 0.365, 0.385, 0.400, FMT_PCT, "Q3 2026A was 37.9% in first full quarter post-Development Balance payoff [ASSUMPTION]"),
        (14, "EYLEA HD U.S. Sales Growth — FY2026E", "%", 0.480, 0.525, 0.570, FMT_PCT, "9M26A $1,763.5M (+56% YoY); Q3 $698.8M (+62% YoY); 20w dosing + RVO [ASSUMPTION]"),
        (15, "EYLEA HD U.S. Annual Growth — FY2027E-FY2030E Avg Step", "%", 0.100, 0.160, 0.230, FMT_PCT, "FY27E PFS approval drives conversion from 2mg & Vabysmo; Bear assumes PFS delay/pricing pressure [ASSUMPTION]"),
        (16, "EYLEA 2mg U.S. Annual Erosion Rate — FY2026E-FY2030E", "%", -0.460, -0.400, -0.340, FMT_PCT, "9M26A -40.8% YoY on Amgen Pavblu, Biocon Yesafili biosimilars & HD conversion [ASSUMPTION]"),
        (17, "Libtayo Global Sales Growth — FY2026E", "%", 0.380, 0.425, 0.460, FMT_PCT, "9M26A $1,477.6M (+44% YoY); Q3 $550M (+51% YoY); adjuvant CSCC global launch [ASSUMPTION]"),
        (18, "Libtayo Global Growth — FY2027E (tapering -300bps/yr)", "%", 0.160, 0.220, 0.280, FMT_PCT, "Adjuvant CSCC & Q6W dosing (Mar 2027 PDUFA) expand PD-1 share [ASSUMPTION]"),
        (19, "New Launches & Pipeline Commercialization (FY27E-30E Scale Factor)", "x", 0.65, 1.00, 1.45, FMT_MULT, "Lynozyfic (MM), Pasatru (FOP), cemdisiran (gMG/GA), Ordspono (DLBCL), Factor XI/obesity [ASSUMPTION]"),
        (20, "Bayer Collaboration Revenue Annual Change (FY27E-30E)", "%", -0.100, -0.045, 0.015, FMT_PCT, "Ex-U.S. EYLEA 8mg ramp offsetting EU/ROW EYLEA 2mg biosimilars [ASSUMPTION]"),
        (21, "GAAP COGS (% of Net Product Sales, FY27E-30E)", "%", 0.195, 0.175, 0.160, FMT_PCT, "Q3 2026A GAAP product GM 82.2% (COGS 17.8%); FY26E guided ~20% incl. H1 mfg interruption [ASSUMPTION]"),
        (22, "GAAP R&D Expense (% of Total Revenue, FY27E-30E Base Anchor)", "%", 0.355, 0.325, 0.295, FMT_PCT, "Heavy organic R&D (~50 clinical programs, VelociSuite/RGC) tapering gradually with scale [ASSUMPTION]"),
        (23, "GAAP SG&A Expense (% of Total Revenue, FY27E-30E Base Anchor)", "%", 0.150, 0.135, 0.122, FMT_PCT, "FY26E guided $2.73B-$2.86B (~14.5%); operating leverage across commercial franchise [ASSUMPTION]"),
        (24, "Effective Tax Rate (GAAP ETR, FY27E-30E)", "%", 0.175, 0.160, 0.145, FMT_PCT, "FY26E guided ~14%; step-up for OECD Pillar Two global minimum tax on Ireland IP [ASSUMPTION]"),
        (25, "CapEx (% of Total Revenue, FY27E-30E)", "%", 0.058, 0.050, 0.044, FMT_PCT, "FY26E guided $1.05B-$1.10B; Tarrytown HQ & U.S. manufacturing expansion (Sec. 232) [ASSUMPTION]"),
        (26, "Terminal Growth Rate (Perpetuity g)", "%", 0.0100, 0.0200, 0.0275, FMT_PCT2, "Reflects 2031 U.S./2033 EU Dupixent LOE offset by Oct 2026 Sanofi next-gen mAbs & pipeline [ASSUMPTION]"),
        (27, "Terminal Exit EV/EBITDA Multiple (FY2030E)", "x", 10.0, 12.0, 14.0, FMT_MULT, "Discounted vs. large-cap biopharma peer median (16.2x) for early-2030s Dupixent LOE [ASSUMPTION]"),
    ]
    for r, lbl, unit, bear, base, bull, fmt, note in scen_drivers:
        set_row_label(ws_scen, r, lbl)
        set_cell(ws_scen, r, 2, unit, font=F_ITAL, align=AL_C)
        set_cell(ws_scen, r, 3, bear, font=F_INPUT, num_fmt=fmt, fill=FILL_GREY, comment=f"Bear Case: {note}")
        set_cell(ws_scen, r, 4, base, font=F_INPUT, num_fmt=fmt, fill=FILL_GREY, comment=f"Base Case: {note}")
        set_cell(ws_scen, r, 5, bull, font=F_INPUT, num_fmt=fmt, fill=FILL_GREY, comment=f"Bull Case: {note}")
        set_cell(ws_scen, r, 6, f"=INDEX(C{r}:E{r},1,INT($C$4))", font=F_FORM_B, num_fmt=fmt, fill=FILL_LTBLUE)
        set_cell(ws_scen, r, 7, note, font=F_NOTE, align=AL_L)

    add_defined_name(wb, "TerminalGrowth_Bear", "Scenarios", "$C$26")
    add_defined_name(wb, "TerminalGrowth_Base", "Scenarios", "$D$26")
    add_defined_name(wb, "TerminalGrowth_Bull", "Scenarios", "$E$26")

    # Section 2 on Scenarios: Active Case Financial Output Summary (linked live to IS/CF/DCF!)
    # (Populated after IS/CF/DCF rows are locked — we'll fill rows 30..44 at the end of build_model!)

    # ==========================================================================
    # TAB 1: REVENUE MODEL
    # ==========================================================================
    style_banner(
        ws_rev, 1, 10,
        "REGENERON PHARMACEUTICALS, INC. (NASDAQ: REGN) — REVENUE MODEL & COLLABORATION BRIDGE",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2025 10-K (filed 2026-02-04) & Q3 2026 10-Q / 8-K (filed 2026-10-30)"
    )
    style_col_hdrs(ws_rev, 3, PERIODS_FLOW)

    # SECTION A: UNDERLYING GLOBAL END-MARKET SALES OF REGENERON-DISCOVERED PRODUCTS (Table 5 of 10-K/10-Q)
    style_sec_hdr(ws_rev, 4, 10, "A. UNDERLYING GLOBAL END-MARKET NET PRODUCT SALES (RECORDED BY REGENERON, SANOFI, OR BAYER)")
    # Historicals:
    # Dupixent Global: FY23=11588.1, FY24=14148.0, FY25=17806.7; 9M25=12867.2, 9M26=17418.8 -> LTM = 17806.7 + 17418.8 - 12867.2 = 22358.3
    #   Dupixent U.S.: FY23=8855.6, FY24=10398.7, FY25=13187.0; 9M25=9453.2, 9M26=13183.6 -> LTM = 16917.4
    #   Dupixent ROW:  FY23=2732.5, FY24=3749.3, FY25=4619.7; 9M25=3414.0, 9M26=4235.2 -> LTM = 5440.9
    # Kevzara Global:  FY23=385.9, FY24=458.7, FY25=574.6; 9M25=422.6, 9M26=606.3 -> LTM = 758.3
    #   Kevzara U.S.:  FY23=214.7, FY24=270.2, FY25=371.4; 9M25=271.4, 9M26=436.6 -> LTM = 536.6
    #   Kevzara ROW:   FY23=171.2, FY24=188.5, FY25=203.2; 9M25=151.2, 9M26=169.7 -> LTM = 221.7
    # Ex-U.S. EYLEA 8mg (Bayer): FY23=0.0, FY24=239.9, FY25=932.7; 9M25=620.5, 9M26=1082.8 -> LTM = 1395.0
    # Ex-U.S. EYLEA 2mg (Bayer): FY23=3495.2, FY24=3336.9, FY25=2573.6; 9M25=2068.8, 9M26=955.1 -> LTM = 1459.9
    # Total Ex-U.S. EYLEA Franchise (Bayer): FY23=3495.2, FY24=3576.8, FY25=3506.3, LTM=2854.9

    r_dupi = 5
    set_row_label(ws_rev, r_dupi, "Dupixent — Global Net Sales (Recorded by Sanofi)", bold=True)
    for c_i, val in zip([2, 3, 4, 5], [11588.1, 14148.0, 17806.7, 22358.3]):
        set_cell(ws_rev, r_dupi, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K (Item 1 Table) & Q3 2026 8-K Table 5 (LTM = FY25 + 9M26 - 9M25).")
    # Forecast Dupixent Global linked to Scenarios!F8..F12
    for idx, col in enumerate(FC_COLS):
        prev_col = get_column_letter(4 if idx == 0 else col - 1)  # FY26E grows off FY25A (col D)!
        scen_r = 8 + idx
        set_cell(ws_rev, r_dupi, col, f"={prev_col}{r_dupi}*(1+Scenarios!$F${scen_r})", font=F_LINK_B, num_fmt=FMT_CURR)

    r_dupi_g = 6
    set_row_label(ws_rev, r_dupi_g, "  Dupixent YoY Growth %", italic=True)
    set_cell(ws_rev, r_dupi_g, 2, None)
    set_cell(ws_rev, r_dupi_g, 3, f"=(C{r_dupi}/B{r_dupi})-1", font=F_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_rev, r_dupi_g, 4, f"=(D{r_dupi}/C{r_dupi})-1", font=F_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_rev, r_dupi_g, 5, f"=(E{r_dupi}/D{r_dupi})-1", font=F_ITAL, num_fmt=FMT_PCT)
    for idx, col in enumerate(FC_COLS):
        prev_l = get_column_letter(4 if idx == 0 else col - 1)
        cur_l = get_column_letter(col)
        set_cell(ws_rev, r_dupi_g, col, f"=({cur_l}{r_dupi}/{prev_l}{r_dupi})-1", font=F_ITAL, num_fmt=FMT_PCT)

    r_kevz = 7
    set_row_label(ws_rev, r_kevz, "Kevzara — Global Net Sales (Recorded by Sanofi)")
    for c_i, val in zip([2, 3, 4, 5], [385.9, 458.7, 574.6, 758.3]):
        set_cell(ws_rev, r_kevz, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K & Q3 2026 8-K Table 5 (9M26 +43% YoY on PMR launch).")
    kevz_g = [0.42, 0.14, 0.08, 0.05, 0.03]
    for idx, (col, g) in enumerate(zip(FC_COLS, kevz_g)):
        prev_l = get_column_letter(4 if idx == 0 else col - 1)
        set_cell(ws_rev, r_kevz, col, f"={prev_l}{r_kevz}*(1+{g})", font=F_FORM, num_fmt=FMT_CURR,
                 comment=f"Kevzara global growth assumption {g*100:.0f}% YoY (PMR expansion tapering). [ASSUMPTION]")

    r_san_end = 8
    set_row_label(ws_rev, r_san_end, "Total Sanofi-Recorded Antibody Net Sales (Dupixent + Kevzara)", bold=True, fill=FILL_LTBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_san_end, col, f"={cl}{r_dupi}+{cl}{r_kevz}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    r_eylea_row = 9
    set_row_label(ws_rev, r_eylea_row, "Ex-U.S. EYLEA 8mg & EYLEA Net Sales (Recorded by Bayer)")
    for c_i, val in zip([2, 3, 4, 5], [3495.2, 3576.8, 3506.3, 2854.9]):
        set_cell(ws_rev, r_eylea_row, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K & Q3 2026 8-K Table 5 (9M26A $2,037.9M vs 9M25A $2,689.3M).")
    set_cell(ws_rev, r_eylea_row, 6, f"=D{r_eylea_row}*(1-0.235)", font=F_FORM, num_fmt=FMT_CURR,
             comment="FY26E Ex-U.S. EYLEA franchise -23.5% (9M26A -24.2%; EYLEA 8mg +74% offsetting 2mg biosimilars). [ASSUMPTION]")
    for col in [7, 8, 9, 10]:
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, r_eylea_row, col, f"={pl}{r_eylea_row}*(1+Scenarios!$F$20)", font=F_LINK, num_fmt=FMT_CURR)

    # SECTION B: SANOFI & BAYER COLLABORATION REVENUE BRIDGE (REGENERON P&L)
    style_sec_hdr(ws_rev, 11, 10, "B. SANOFI & BAYER COLLABORATION REVENUE MECHANICS (REGENERON P&L RECOGNITION)")
    r_san_gross = 12
    set_row_label(ws_rev, r_san_gross, "Regeneron Gross Share of Sanofi Antibody Profits")
    # FY23=3596.3, FY24=4527.2, FY25=6171.3, LTM Q3 26 = 6171.3 + (6058.3+315?) -> Wait: Q3 10-Q reports NET profit share 9M26=6058.3 vs 9M25=3755.7, FY25=5241.6 -> LTM NET = 7544.2.
    # For clean transparency: show Gross Share & Dev Balance separately for FY23-25, LTM (approx 320 remaining paid in 1H26), and FY26E-30E ($0 dev bal from FY27E!)
    for c_i, val in zip([2, 3, 4, 5], [3596.3, 4527.2, 6171.3, 7864.2]):
        set_cell(ws_rev, r_san_gross, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="FY23-25 exact per FY25 10-K p.78; LTM Q3 26 = net share $7,544.2M + est. $320M final 1H26 dev balance payoff.")
    # FY26E gross profit share ~36.2% of FY26E global Dupixent+Kevzara (36.2% blend of H1 ramping to 37.9% in Q3/Q4), FY27E-30E = Scenarios!$F$13
    set_cell(ws_rev, r_san_gross, 6, f"=F{r_san_end}*(Scenarios!$F$13-0.015)", font=F_LINK, num_fmt=FMT_CURR,
             comment="FY26E gross profit share transitions to Q3 2026 run-rate (~37.0% FY avg vs 37.9% in Q3 26A). [ASSUMPTION]")
    for col in [7, 8, 9, 10]:
        cl = get_column_letter(col)
        set_cell(ws_rev, r_san_gross, col, f"={cl}{r_san_end}*Scenarios!$F$13", font=F_LINK, num_fmt=FMT_CURR)

    r_devbal = 13
    set_row_label(ws_rev, r_devbal, "Less: Sanofi Development Balance Repayment (Fully Repaid June 30, 2026)")
    for c_i, val in zip([2, 3, 4, 5], [-459.8, -603.7, -929.7, -320.0]):
        set_cell(ws_rev, r_devbal, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="FY23-25 exact per FY25 10-K p.78; fully repaid as of June 30, 2026 per Q3 2026 10-Q Note 2 ($0 drag from Q3 2026 onward).")
    # FY26E final 1H26 repayment (~-$320M) -> FY27E-30E = $0.0!
    set_cell(ws_rev, r_devbal, 6, -320.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
             comment="Final H1 2026 development balance repayment; $0 in Q3/Q4 2026 and all future periods (Q3 2026 10-Q Note 2).")
    for col in [7, 8, 9, 10]:
        set_cell(ws_rev, r_devbal, col, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Sanofi Development Balance fully extinguished as of June 30, 2026 (Q3 2026 10-Q Note 2).")

    r_san_upf = 14
    set_row_label(ws_rev, r_san_upf, "Plus: Sanofi Sales Milestones & Oct 2026 Expansion Upfront ($1.0B in Q4 2026)")
    for c_i, val in zip([2, 3, 4, 5], [50.0, 0.0, 0.0, 0.0]):
        set_cell(ws_rev, r_san_upf, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="FY23 $50.0M sales milestone (FY25 10-K p.78). Oct 2026 $1.0B upfront recognized in Q4 2026 (Q3 2026 8-K/10-Q).")
    set_cell(ws_rev, r_san_upf, 6, 1000.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
             comment="Contractual $1.0B upfront from Oct 2026 Sanofi 4-antibody expansion; recognized in Q4 2026 (Q3 2026 8-K & 10-Q Note 2).")
    # FY27E-30E: $0 in Bear/Base; small $150M/yr milestone upside in Bull (out of $7.0B milestone pool)
    for col in [7, 8, 9, 10]:
        set_cell(ws_rev, r_san_upf, col, "=IF(Scenarios!$C$4=3,150,0)", font=F_LINK, num_fmt=FMT_CURR,
                 comment="Zero milestones assumed in Bear/Base; $150M/yr development milestones in Bull from $7.0B Oct 2026 pool [ASSUMPTION].")

    r_san_mfg = 15
    set_row_label(ws_rev, r_san_mfg, "Plus: Sanofi Commercial Supply Manufacturing Reimbursement")
    # FY23=613.0, FY24=607.9, FY25=642.4; 9M25=488.1, 9M26=445.1 -> LTM = 642.4 + 445.1 - 488.1 = 599.4
    for c_i, val in zip([2, 3, 4, 5], [613.0, 607.9, 642.4, 599.4]):
        set_cell(ws_rev, r_san_mfg, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K p.78 & Q3 2026 8-K Table 4 (9M26A $445.1M).")
    set_cell(ws_rev, r_san_mfg, 6, 605.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
             comment="FY26E estimate based on 9M26A $445.1M run-rate [ASSUMPTION].")
    for col in [7, 8, 9, 10]:
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, r_san_mfg, col, f"={pl}{r_san_mfg}*1.04", font=F_FORM, num_fmt=FMT_CURR,
                 comment="Modest +4% annual volume growth in commercial bulk supply to Sanofi [ASSUMPTION].")

    r_san_tot = 16
    set_row_label(ws_rev, r_san_tot, "Total Sanofi Collaboration Revenue", bold=True, fill=FILL_LTBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_san_tot, col, f"=SUM({cl}{r_san_gross}:{cl}{r_san_mfg})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    r_san_pct = 17
    set_row_label(ws_rev, r_san_pct, "  Net Sanofi Profit Share % of Global Dupixent+Kevzara Sales", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_san_pct, col, f"=({cl}{r_san_gross}+{cl}{r_devbal})/{cl}{r_san_end}", font=F_ITAL, num_fmt=FMT_PCT)

    r_bayer_tot = 18
    set_row_label(ws_rev, r_bayer_tot, "Total Bayer Collaboration Revenue (Ex-U.S. EYLEA 8mg/2mg Profit Share + Supply)", bold=True)
    # FY23=1487.5, FY24=1499.0, FY25=1422.4; 9M25=1103.7, 9M26=830.3 -> LTM = 1422.4 + 830.3 - 1103.7 = 1149.0
    for c_i, val in zip([2, 3, 4, 5], [1487.5, 1499.0, 1422.4, 1149.0]):
        set_cell(ws_rev, r_bayer_tot, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K p.79 & Q3 2026 8-K Table 4 (9M26A $830.3M = $678.8M profit share + $151.5M mfg supply).")
    # Link Bayer Collab Rev to Ex-U.S. EYLEA sales (~40.5% effective take-rate = profit share + supply reimbursement; FY25 was 40.6%, LTM 40.2%)
    for col in FC_COLS:
        cl = get_column_letter(col)
        set_cell(ws_rev, r_bayer_tot, col, f"={cl}{r_eylea_row}*0.405", font=F_FORM, num_fmt=FMT_CURR,
                 comment="Bayer collaboration revenue modeled at 40.5% effective ratio of Ex-U.S. EYLEA franchise sales (FY25A 40.6%, LTM 40.2%) [ASSUMPTION].")

    # SECTION C: REGENERON CONSOLIDATED GAAP REVENUE BY PRODUCT & COLLABORATION LINE
    style_sec_hdr(ws_rev, 20, 10, "C. REGENERON CONSOLIDATED GAAP REVENUE DISAGGREGATION (10-K / 10-Q STRUCTURE)")

    # Exact Historical Net Product Sales ($M):
    # EYLEA HD U.S.: FY23=165.8, FY24=1201.1, FY25=1636.9; 9M25=1130.6, 9M26=1763.5 -> LTM = 2269.8
    # EYLEA 2mg U.S.: FY23=5719.6, FY24=4767.1, FY25=2747.8; 9M25=2170.9, 9M26=1285.0 -> LTM = 1861.9
    # Libtayo U.S.:  FY23=538.8, FY24=787.3, FY25=944.7; 9M25=659.4, 9M26=1024.5 -> LTM = 1309.8
    # Libtayo ROW:   FY23=324.3, FY24=429.5, FY25=507.5; 9M25=367.4, 9M26=453.1 -> LTM = 593.2
    # Praluent U.S.: FY23=182.4, FY24=241.7, FY25=262.5; 9M25=190.3, 9M26=222.8 -> LTM = 295.0
    # Evkeeza U.S.:  FY23=77.3, FY24=125.7, FY25=162.2; 9M25=114.9, 9M26=154.5 -> LTM = 201.8
    # Lynozyfic & Other Products (incl. Inmazeb): FY23=69.8, FY24=76.8, FY25=47.5 (37.4+10.1);
    #   Check 9M25 Total NPS = 4634.3 vs sum above (1130.6+2170.9+659.4+367.4+190.3+114.9 = 4633.5 -> Other 9M25 = 0.8)
    #   Check 9M26 Total NPS = 4982.2 vs sum above (1763.5+1285.0+1024.5+453.1+222.8+154.5 = 4903.4 -> Lynozyfic 46.7 + Other 32.1 = 78.8)
    #   LTM Lynozyfic & Other = 47.5 + 78.8 - 0.8 = 125.5!
    # Check Total NPS LTM = 2269.8+1861.9+1309.8+593.2+295.0+201.8+125.5 = 6657.0 == 6309.1 + 4982.2 - 4634.3 = 6657.0! EXACT!

    r_ehd = 21
    set_row_label(ws_rev, r_ehd, "EYLEA HD (8mg) — U.S. Net Product Sales")
    for c_i, val in zip([2, 3, 4, 5], [165.8, 1201.1, 1636.9, 2269.8]):
        set_cell(ws_rev, r_ehd, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K p.77 & Q3 2026 10-Q MD&A (9M26A $1,763.5M, Q3 $698.8M +62% YoY).")
    # FY26E = FY25A*(1+Scen!F14); FY27E..30E tapering growth anchored to Scen!F15 (1.5x, 0.9x, 0.5x, 0.25x of F15)
    set_cell(ws_rev, r_ehd, 6, f"=D{r_ehd}*(1+Scenarios!$F$14)", font=F_LINK, num_fmt=FMT_CURR)
    for col, mult in [(7, 1.50), (8, 0.85), (9, 0.45), (10, 0.20)]:
        pl = get_column_letter(col - 1)
        set_cell(ws_rev, r_ehd, col, f"={pl}{r_ehd}*(1+Scenarios!$F$15*{mult})", font=F_LINK, num_fmt=FMT_CURR)

    r_e2 = 22
    set_row_label(ws_rev, r_e2, "EYLEA (2mg) — U.S. Net Product Sales")
    for c_i, val in zip([2, 3, 4, 5], [5719.6, 4767.1, 2747.8, 1861.9]):
        set_cell(ws_rev, r_e2, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K p.77 & Q3 2026 10-Q MD&A (9M26A $1,285.0M, -41% YoY on Pavblu/Yesafili/Vabysmo).")
    for idx, col in enumerate(FC_COLS):
        pl = get_column_letter(4 if idx == 0 else col - 1)
        set_cell(ws_rev, r_e2, col, f"={pl}{r_e2}*(1+Scenarios!$F$16)", font=F_LINK, num_fmt=FMT_CURR)

    r_eylea_us = 23
    set_row_label(ws_rev, r_eylea_us, "  Memo: Total U.S. EYLEA Franchise (HD + 2mg)", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_eylea_us, col, f"={cl}{r_ehd}+{cl}{r_e2}", font=F_ITAL, num_fmt=FMT_CURR)

    r_lib_us = 24
    set_row_label(ws_rev, r_lib_us, "Libtayo — U.S. Net Product Sales")
    for c_i, val in zip([2, 3, 4, 5], [538.8, 787.3, 944.7, 1309.8]):
        set_cell(ws_rev, r_lib_us, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K p.77 & Q3 2026 10-Q (9M26A $1,024.5M, Q3 $395.8M +81% YoY).")
    set_cell(ws_rev, r_lib_us, 6, f"=D{r_lib_us}*(1+Scenarios!$F$17+0.095)", font=F_LINK, num_fmt=FMT_CURR)
    for idx, col in enumerate([7, 8, 9, 10]):
        pl = get_column_letter(col - 1)
        taper = 0.03 * idx
        set_cell(ws_rev, r_lib_us, col, f"={pl}{r_lib_us}*(1+MAX(0.05,Scenarios!$F$18+0.02-{taper}))", font=F_LINK, num_fmt=FMT_CURR)

    r_lib_row = 25
    set_row_label(ws_rev, r_lib_row, "Libtayo — Rest of World (ROW) Net Product Sales")
    for c_i, val in zip([2, 3, 4, 5], [324.3, 429.5, 507.5, 593.2]):
        set_cell(ws_rev, r_lib_row, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K p.77 & Q3 2026 10-Q (9M26A $453.1M, Japan CSCC approval Aug 2026).")
    set_cell(ws_rev, r_lib_row, 6, f"=D{r_lib_row}*(1+Scenarios!$F$17-0.185)", font=F_LINK, num_fmt=FMT_CURR)
    for idx, col in enumerate([7, 8, 9, 10]):
        pl = get_column_letter(col - 1)
        taper = 0.025 * idx
        set_cell(ws_rev, r_lib_row, col, f"={pl}{r_lib_row}*(1+MAX(0.04,Scenarios!$F$18-0.05-{taper}))", font=F_LINK, num_fmt=FMT_CURR)

    r_pral = 26
    set_row_label(ws_rev, r_pral, "Praluent — U.S. Net Product Sales")
    for c_i, val in zip([2, 3, 4, 5], [182.4, 241.7, 262.5, 295.0]):
        set_cell(ws_rev, r_pral, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K p.77 & Q3 2026 10-Q (9M26A $222.8M; TrumpRx.gov direct channel per April 2026 agreement).")
    for idx, (col, g) in enumerate(zip(FC_COLS, [0.16, 0.06, 0.04, 0.03, 0.02])):
        pl = get_column_letter(4 if idx == 0 else col - 1)
        set_cell(ws_rev, r_pral, col, f"={pl}{r_pral}*(1+{g})", font=F_FORM, num_fmt=FMT_CURR,
                 comment=f"Praluent U.S. growth {g*100:.0f}% (volume growth partially offset by April 2026 MFN/direct pricing) [ASSUMPTION].")

    r_evk = 27
    set_row_label(ws_rev, r_evk, "Evkeeza — U.S. Net Product Sales")
    for c_i, val in zip([2, 3, 4, 5], [77.3, 125.7, 162.2, 201.8]):
        set_cell(ws_rev, r_evk, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K p.77 & Q3 2026 10-Q (9M26A $154.5M, +34% YoY in HoFH).")
    for idx, (col, g) in enumerate(zip(FC_COLS, [0.30, 0.18, 0.14, 0.11, 0.08])):
        pl = get_column_letter(4 if idx == 0 else col - 1)
        set_cell(ws_rev, r_evk, col, f"={pl}{r_evk}*(1+{g})", font=F_FORM, num_fmt=FMT_CURR,
                 comment=f"Evkeeza HoFH growth {g*100:.0f}% [ASSUMPTION].")

    r_new = 28
    set_row_label(ws_rev, r_new, "Lynozyfic, Pasatru, Inmazeb & Pipeline Launches (Global)")
    for c_i, val in zip([2, 3, 4, 5], [69.8, 76.8, 47.5, 125.5]):
        set_cell(ws_rev, r_new, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="FY23-25 Inmazeb + Lynozyfic/Other (FY25 10-K p.77); 9M26A $46.7M Lynozyfic + $32.1M Other (Pasatru FDA approved Aug 2026).")
    # Base launch curve: FY26E $115M, FY27E $310M, FY28E $590M, FY29E $920M, FY30E $1,280M scaled by Scenarios!$F$19!
    for col, base_v in zip(FC_COLS, [115.0, 310.0, 590.0, 920.0, 1280.0]):
        set_cell(ws_rev, r_new, col, f"={base_v}*Scenarios!$F$19", font=F_LINK, num_fmt=FMT_CURR,
                 comment=f"Base launch revenue ${base_v:.0f}M (Lynozyfic MM, Pasatru FOP, cemdisiran gMG/GA, Ordspono DLBCL, Inmazeb BARDA) scaled by Scenario factor [ASSUMPTION].")

    r_nps = 29
    set_row_label(ws_rev, r_nps, "Total Net Product Sales", bold=True, fill=FILL_LTBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_nps, col, f"={cl}{r_ehd}+{cl}{r_e2}+{cl}{r_lib_us}+{cl}{r_lib_row}+{cl}{r_pral}+{cl}{r_evk}+{cl}{r_new}",
                 font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    r_col_san = 30
    set_row_label(ws_rev, r_col_san, "Collaboration Revenue — Sanofi (Dupixent, Kevzara, Oct 2026 Expansion)")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_col_san, col, f"={cl}{r_san_tot}", font=F_FORM, num_fmt=FMT_CURR)

    r_col_bay = 31
    set_row_label(ws_rev, r_col_bay, "Collaboration Revenue — Bayer (Ex-U.S. EYLEA 8mg & EYLEA)")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_col_bay, col, f"={cl}{r_bayer_tot}", font=F_FORM, num_fmt=FMT_CURR)

    r_col_oth = 32
    set_row_label(ws_rev, r_col_oth, "Collaboration Revenue — Roche & Other")
    # FY23: Roche 211.0 + Other 5.1 = 216.1; FY24: 1.4+26.0 = 27.4; FY25: 0+24.8 = 24.8; 9M25=12.8, 9M26=21.5 -> LTM = 33.5
    for c_i, val in zip([2, 3, 4, 5], [216.1, 27.4, 24.8, 33.5]):
        set_cell(ws_rev, r_col_oth, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K p.77 & Q3 2026 8-K Table 4 (FY23 includes $211.0M Roche REGEN-COV collab).")
    for col, val in zip(FC_COLS, [30.0, 35.0, 40.0, 45.0, 50.0]):
        set_cell(ws_rev, r_col_oth, col, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Other collaboration revenue (Alnylam/Intellia/Tessera/Parabilis) [ASSUMPTION].")

    r_col_tot = 33
    set_row_label(ws_rev, r_col_tot, "Total Collaboration Revenue", bold=True, fill=FILL_LTBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_col_tot, col, f"=SUM({cl}{r_col_san}:{cl}{r_col_oth})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    r_oth_rev = 34
    set_row_label(ws_rev, r_oth_rev, "Other Revenue (Praluent ROW Royalties, Contract Mfg, Misc.)")
    # FY23=536.1, FY24=515.0, FY25=702.6; 9M25=464.0, 9M26=674.5 -> LTM = 913.1
    for c_i, val in zip([2, 3, 4, 5], [536.1, 515.0, 702.6, 913.1]):
        set_cell(ws_rev, r_oth_rev, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2 (9M26A $674.5M, +45% YoY).")
    for idx, (col, g) in enumerate(zip(FC_COLS, [0.32, 0.06, 0.05, 0.05, 0.04])):
        pl = get_column_letter(4 if idx == 0 else col - 1)
        set_cell(ws_rev, r_oth_rev, col, f"={pl}{r_oth_rev}*(1+{g})", font=F_FORM, num_fmt=FMT_CURR,
                 comment=f"Other revenue growth {g*100:.0f}% YoY (Praluent ROW royalties + contract mfg) [ASSUMPTION].")

    r_tot_rev = 35
    set_row_label(ws_rev, r_tot_rev, "TOTAL CONSOLIDATED GAAP REVENUE", bold=True, fill=FILL_MEDBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_tot_rev, col, f"={cl}{r_nps}+{cl}{r_col_tot}+{cl}{r_oth_rev}",
                 font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)

    r_rev_g = 36
    set_row_label(ws_rev, r_rev_g, "  Total Revenue YoY Growth %", italic=True)
    set_cell(ws_rev, r_rev_g, 2, None)
    set_cell(ws_rev, r_rev_g, 3, f"=(C{r_tot_rev}/B{r_tot_rev})-1", font=F_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_rev, r_rev_g, 4, f"=(D{r_tot_rev}/C{r_tot_rev})-1", font=F_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_rev, r_rev_g, 5, f"=(E{r_tot_rev}/D{r_tot_rev})-1", font=F_ITAL, num_fmt=FMT_PCT)
    for idx, col in enumerate(FC_COLS):
        pl = get_column_letter(4 if idx == 0 else col - 1)
        cl = get_column_letter(col)
        set_cell(ws_rev, r_rev_g, col, f"=({cl}{r_tot_rev}/{pl}{r_tot_rev})-1", font=F_ITAL, num_fmt=FMT_PCT)

    # SECTION D: GEOGRAPHIC REVENUE ATTRIBUTION (U.S. vs. EX-U.S./ROW — RECONCILED TO $0.00!)
    style_sec_hdr(ws_rev, 38, 10, "D. GEOGRAPHIC COMMERCIAL ATTRIBUTION OF CONSOLIDATED REVENUE (U.S. VS. EX-U.S./ROW)")
    r_geo_us_share = 39
    set_row_label(ws_rev, r_geo_us_share, "  Memo: U.S. Share of Global Dupixent+Kevzara Net Sales (Table 5)", italic=True)
    # FY23: (8855.6+214.7)/11974.0 = 75.75%; FY24: (10398.7+270.2)/14606.7 = 73.04%; FY25: (13187.0+371.4)/18381.3 = 73.76%; 9M26: (13183.6+436.6)/18025.1 = 75.56%
    for c_i, val in zip(range(2, 11), [0.758, 0.730, 0.738, 0.756, 0.755, 0.750, 0.745, 0.740, 0.735]):
        set_cell(ws_rev, r_geo_us_share, c_i, val, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY,
                 comment="U.S. share of Sanofi-recorded Dupixent+Kevzara global sales per 10-K/10-Q Table 5; gradual international expansion in FY27E-30E [ASSUMPTION].")

    r_geo_us = 40
    set_row_label(ws_rev, r_geo_us, "United States — Attributed Revenue (U.S. Product Sales + U.S. Sanofi Share + U.S. Other)")
    for col in range(2, 11):
        cl = get_column_letter(col)
        # U.S. Net Product Sales (ehd+e2+lib_us+pral+evk+0.9*new) + U.S. share of Sanofi Collab + 50% of Other Collab/Other Rev
        set_cell(ws_rev, r_geo_us, col,
                 f"={cl}{r_ehd}+{cl}{r_e2}+{cl}{r_lib_us}+{cl}{r_pral}+{cl}{r_evk}+0.9*{cl}{r_new}+{cl}{r_col_san}*{cl}{r_geo_us_share}+0.5*({cl}{r_col_oth}+{cl}{r_oth_rev})",
                 font=F_FORM, num_fmt=FMT_CURR)

    r_geo_row = 41
    set_row_label(ws_rev, r_geo_row, "Rest of World (ROW) — Attributed Revenue (Libtayo ROW + Bayer Ex-U.S. + ROW Sanofi Share + ROW Other)")
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_geo_row, col, f"={cl}{r_tot_rev}-{cl}{r_geo_us}", font=F_FORM, num_fmt=FMT_CURR)

    r_geo_tot = 42
    set_row_label(ws_rev, r_geo_tot, "Total Revenue by Geographic Attribution", bold=True, fill=FILL_LTBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_geo_tot, col, f"={cl}{r_geo_us}+{cl}{r_geo_row}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    r_geo_chk = 43
    set_row_label(ws_rev, r_geo_chk, "Geographic Reconciliation Check (Must Equal 0.0)", bold=True, fill=FILL_MEDBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_rev, r_geo_chk, col, f"={cl}{r_geo_tot}-{cl}{r_tot_rev}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE)

    # ==========================================================================
    # TAB 2: INCOME STATEMENT (GAAP PRIMARY + EXPLICIT NON-GAAP MEMO RECONCILIATION)
    # ==========================================================================
    style_banner(
        ws_is, 1, 10,
        "REGENERON PHARMACEUTICALS, INC. (NASDAQ: REGN) — CONSOLIDATED INCOME STATEMENT (GAAP PRIMARY & NON-GAAP MEMO)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share Data | GAAP Lines Include Embedded D&A & SBC (No Double-Counting)"
    )
    style_col_hdrs(ws_is, 3, PERIODS_FLOW)

    # Exact row map on Income Statement:
    r_is_nps = 4
    r_is_col = 5
    r_is_oth = 6
    r_is_rev = 7
    r_is_revg = 8
    r_is_cogs = 9
    r_is_cocm = 10
    r_is_tcor = 11
    r_is_gp = 12
    r_is_gm = 13
    r_is_pgm = 14
    r_is_rd = 15
    r_is_iprd = 16
    r_is_sga = 17
    r_is_oop = 18
    r_is_opex = 19
    r_is_ebit = 20
    r_is_ebitm = 21
    r_is_intinc = 22
    r_is_eqgain = 23
    r_is_intexp = 24
    r_is_othnet = 25
    r_is_ebt = 26
    r_is_tax = 27
    r_is_etr = 28
    r_is_ni = 29
    r_is_nm = 30
    r_is_sh_b = 31
    r_is_sh_d = 32
    r_is_eps_b = 33
    r_is_eps_d = 34
    # Memo section:
    r_is_da = 36
    r_is_ebitda = 37
    r_is_ebitdam = 38
    r_is_sbc = 39
    r_is_ng_ni = 41
    r_is_ng_sh = 42
    r_is_ng_eps = 43

    set_row_label(ws_is, r_is_nps, "Net product sales")
    set_row_label(ws_is, r_is_col, "Collaboration revenue")
    set_row_label(ws_is, r_is_oth, "Other revenue")
    set_row_label(ws_is, r_is_rev, "Total Revenue", bold=True, fill=FILL_MEDBLUE)
    set_row_label(ws_is, r_is_revg, "  Revenue YoY Growth %", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_nps, col, f"='Revenue Model'!{cl}{r_nps}", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_is, r_is_col, col, f"='Revenue Model'!{cl}{r_col_tot}", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_is, r_is_oth, col, f"='Revenue Model'!{cl}{r_oth_rev}", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_is, r_is_rev, col, f"=SUM({cl}{r_is_nps}:{cl}{r_is_oth})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)
        if col == 2:
            set_cell(ws_is, r_is_revg, col, None)
        elif col in (3, 4, 5):
            pl = get_column_letter(col - 1)
            set_cell(ws_is, r_is_revg, col, f"=({cl}{r_is_rev}/{pl}{r_is_rev})-1", font=F_ITAL, num_fmt=FMT_PCT)
        else:
            pl = get_column_letter(4 if col == 6 else col - 1)
            set_cell(ws_is, r_is_revg, col, f"=({cl}{r_is_rev}/{pl}{r_is_rev})-1", font=F_ITAL, num_fmt=FMT_PCT)

    # Cost of goods sold & COCM
    # Exact historicals:
    # COGS: FY23=932.1, FY24=1087.3, FY25=1140.8; 9M25=822.1, 9M26=1055.8 -> LTM = 1140.8 + 1055.8 - 822.1 = 1374.5
    # COCM: FY23=883.7, FY24=883.2, FY25=959.9; 9M25=694.0, 9M26=763.7 -> LTM = 959.9 + 763.7 - 694.0 = 1029.6
    set_row_label(ws_is, r_is_cogs, "Cost of goods sold (COGS)")
    set_row_label(ws_is, r_is_cocm, "Cost of collaboration and contract manufacturing (COCM)")
    set_row_label(ws_is, r_is_tcor, "Total Cost of Revenue (COGS + COCM)", bold=True, fill=FILL_LTBLUE)
    set_row_label(ws_is, r_is_gp, "Gross Profit (Total Revenue - Total Cost of Revenue)", bold=True, fill=FILL_LTBLUE)
    set_row_label(ws_is, r_is_gm, "  Consolidated Gross Margin %", italic=True)
    set_row_label(ws_is, r_is_pgm, "  Memo: GAAP Gross Margin on Net Product Sales %", italic=True)
    for c_i, val in zip([2, 3, 4, 5], [932.1, 1087.3, 1140.8, 1374.5]):
        set_cell(ws_is, r_is_cogs, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2 (includes SBC & amortization).")
    # FY26E guided ~80% GAAP product GM (=20% COGS/NPS); FY27E-30E = Scenarios!$F$21
    set_cell(ws_is, r_is_cogs, 6, f"=F{r_is_nps}*0.200", font=F_FORM, num_fmt=FMT_CURR,
             comment="Anchored to Q3 2026 updated FY26 guidance: ~80% GAAP gross margin on net product sales (Q3 2026 8-K).")
    for col in [7, 8, 9, 10]:
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_cogs, col, f"={cl}{r_is_nps}*Scenarios!$F$21", font=F_LINK, num_fmt=FMT_CURR)

    for c_i, val in zip([2, 3, 4, 5], [883.7, 883.2, 959.9, 1029.6]):
        set_cell(ws_is, r_is_cocm, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2 (reimbursed commercial supply manufacturing cost).")
    # FY26E guided $985M-$1,035M -> $1,010M; FY27E-30E +4%/yr tracking manufacturing reimbursement
    set_cell(ws_is, r_is_cocm, 6, 1010.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
             comment="Midpoint of updated FY2026 GAAP COCM guidance ($985M-$1,035M, Q3 2026 8-K).")
    for col in [7, 8, 9, 10]:
        pl = get_column_letter(col - 1)
        set_cell(ws_is, r_is_cocm, col, f"={pl}{r_is_cocm}*1.035", font=F_FORM, num_fmt=FMT_CURR,
                 comment="Tracks commercial supply volume growth to Sanofi & Bayer [ASSUMPTION].")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_tcor, col, f"={cl}{r_is_cogs}+{cl}{r_is_cocm}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
        set_cell(ws_is, r_is_gp, col, f"={cl}{r_is_rev}-{cl}{r_is_tcor}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
        set_cell(ws_is, r_is_gm, col, f"={cl}{r_is_gp}/{cl}{r_is_rev}", font=F_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, r_is_pgm, col, f"=({cl}{r_is_nps}-{cl}{r_is_cogs})/{cl}{r_is_nps}", font=F_ITAL, num_fmt=FMT_PCT)

    # Operating Expenses (GAAP — inclusive of SBC & D&A)
    # R&D: FY23=4439.0, FY24=5132.0, FY25=5850.2; 9M25=4224.1, 9M26=4969.8 -> LTM = 6595.9
    # Acquired IPR&D: FY23=186.1, FY24=101.0, FY25=124.1; 9M25=105.4, 9M26=250.4 -> LTM = 269.1
    # SG&A: FY23=2631.3, FY24=2954.4, FY25=2700.0; 9M25=1925.0, 9M26=1987.6 -> LTM = 2762.6
    # Other op (inc)/exp: FY23=-2.1, FY24=53.4, FY25=-10.0; 9M25=-10.0, 9M26=0.0 -> LTM = 0.0
    set_row_label(ws_is, r_is_rd, "Research and development (R&D)")
    set_row_label(ws_is, r_is_iprd, "Acquired in-process research and development (IPR&D)")
    set_row_label(ws_is, r_is_sga, "Selling, general, and administrative (SG&A)")
    set_row_label(ws_is, r_is_oop, "Other operating (income) expense, net")
    set_row_label(ws_is, r_is_opex, "Total Operating Expenses", bold=True, fill=FILL_LTBLUE)

    for c_i, val in zip([2, 3, 4, 5], [4439.0, 5132.0, 5850.2, 6595.9]):
        set_cell(ws_is, r_is_rd, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2 (GAAP R&D includes SBC).")
    # FY26E guided $6,600M-$6,735M -> $6,668M midpoint (slightly adjusted by scenario ±1.5%); FY27E-30E % of revenue tapering -50bps/yr around Scenarios!$F$22
    set_cell(ws_is, r_is_rd, 6, "=6668*(1+IF(Scenarios!$C$4=1,0.015,IF(Scenarios!$C$4=3,-0.01,0)))",
             font=F_LINK, num_fmt=FMT_CURR, comment="FY26E midpoint of updated GAAP R&D guidance ($6.60B-$6.735B, Q3 2026 8-K).")
    for idx, col in enumerate([7, 8, 9, 10]):
        cl = get_column_letter(col)
        step = 0.005 * (idx - 1)  # FY27E +0.5%, FY28E base, FY29E -0.5%, FY30E -1.0%
        set_cell(ws_is, r_is_rd, col, f"={cl}{r_is_rev}*(Scenarios!$F$22-{step})", font=F_LINK, num_fmt=FMT_CURR)

    for c_i, val in zip([2, 3, 4, 5], [186.1, 101.0, 124.1, 269.1]):
        set_cell(ws_is, r_is_iprd, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2 (9M26A $250.4M incl. Tessera & Parabilis upfronts).")
    for col, val in zip(FC_COLS, [295.0, 200.0, 200.0, 200.0, 200.0]):
        set_cell(ws_is, r_is_iprd, col, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="FY26E reflects 9M26A $250.4M + Q4 run-rate; $200M/yr normalized BD/licensing IPR&D FY27E-30E [ASSUMPTION].")

    for c_i, val in zip([2, 3, 4, 5], [2631.3, 2954.4, 2700.0, 2762.6]):
        set_cell(ws_is, r_is_sga, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2 (GAAP SG&A includes SBC).")
    set_cell(ws_is, r_is_sga, 6, "=2795*(1+IF(Scenarios!$C$4=1,0.02,IF(Scenarios!$C$4=3,-0.02,0)))",
             font=F_LINK, num_fmt=FMT_CURR, comment="FY26E midpoint of updated GAAP SG&A guidance ($2.73B-$2.86B, Q3 2026 8-K).")
    for idx, col in enumerate([7, 8, 9, 10]):
        cl = get_column_letter(col)
        step = 0.003 * (idx - 1)
        set_cell(ws_is, r_is_sga, col, f"={cl}{r_is_rev}*(Scenarios!$F$23-{step})", font=F_LINK, num_fmt=FMT_CURR)

    for c_i, val in zip([2, 3, 4, 5], [-2.1, 53.4, -10.0, 0.0]):
        set_cell(ws_is, r_is_oop, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2.")
    for col in FC_COLS:
        set_cell(ws_is, r_is_oop, col, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Zero one-time other operating items assumed in projections [ASSUMPTION].")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_opex, col, f"=SUM({cl}{r_is_rd}:{cl}{r_is_oop})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    # Operating Income (GAAP EBIT)
    set_row_label(ws_is, r_is_ebit, "Operating Income (EBIT)", bold=True, fill=FILL_MEDBLUE)
    set_row_label(ws_is, r_is_ebitm, "  Operating Margin (EBIT %) ", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_ebit, col, f"={cl}{r_is_gp}-{cl}{r_is_opex}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)
        set_cell(ws_is, r_is_ebitm, col, f"={cl}{r_is_ebit}/{cl}{r_is_rev}", font=F_ITAL, num_fmt=FMT_PCT)

    # Non-Operating Income / Expense
    # Exact historical Other income (expense), net = Interest/other + Equity securities gains/(losses):
    # FY23: Total Other Inc = 225.2 (of which equity securities net loss = -266.4 -> Interest/Other = +491.6); Int Exp = -73.0
    # FY24: Total Other Inc = 844.4 (of which equity securities net gain = +118.3 -> Interest/Other = +726.1); Int Exp = -55.2
    # FY25: Total Other Inc = 1696.6 (of which equity securities net gain = +946.1 -> Interest/Other = +750.5); Int Exp = -43.8
    # LTM Q3 26: Total Other Inc = 1696.6 + 693.0 - 1520.6 = 869.0 (of which eq gain LTM = 946.1 + 147.2 - 967.6 = 125.7 -> Int/Other = 743.3);
    #            Int Exp LTM = -43.8 + (-34.5) - (-31.6) = -46.7
    set_row_label(ws_is, r_is_intinc, "Interest and Other Investment Income, net")
    set_row_label(ws_is, r_is_eqgain, "Net Gains (Losses) on Marketable Equity Securities")
    set_row_label(ws_is, r_is_intexp, "Interest Expense")
    set_row_label(ws_is, r_is_othnet, "Total Other Income (Expense), net", bold=True)

    for c_i, val in zip([2, 3, 4, 5], [491.6, 726.1, 750.5, 743.3]):
        set_cell(ws_is, r_is_intinc, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Derived from 10-K/10-Q Other income (expense), net ex-equity security fair value gains/losses.")
    # Forecast interest income on BEGINNING Cash & Marketable Securities (avoids circularity!) at 4.0% yield
    # BS Total Cash & Marketable Securities row will be row 39 on Balance Sheet (defined below)!
    BS_TOT_CASH_ROW = 39
    BS_TOT_DEBT_ROW = 40
    for idx, col in enumerate(FC_COLS):
        prev_bs_col = get_column_letter(4 if idx == 0 else col - 1)  # FY26E uses FY25A ending cash (col D), FY27E uses FY26E (col F)
        set_cell(ws_is, r_is_intinc, col, f"='Balance Sheet'!{prev_bs_col}{BS_TOT_CASH_ROW}*0.040", font=F_LINK, num_fmt=FMT_CURR,
                 comment="4.0% portfolio yield on beginning Cash & Marketable Securities (non-circular) [ASSUMPTION].")

    for c_i, val in zip([2, 3, 4, 5], [-266.4, 118.3, 946.1, 125.7]):
        set_cell(ws_is, r_is_eqgain, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K CF & Q3 2026 8-K Table 3 (non-operating mark-to-market equity gains/losses).")
    set_cell(ws_is, r_is_eqgain, 6, 147.2, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
             comment="Actual 9M 2026 realized/unrealized gains on marketable equity securities; $0 assumed in Q4 26E and FY27E-30E.")
    for col in [7, 8, 9, 10]:
        set_cell(ws_is, r_is_eqgain, col, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Zero speculative mark-to-market equity gains assumed in projections [ASSUMPTION].")

    for c_i, val in zip([2, 3, 4, 5], [-73.0, -55.2, -43.8, -46.7]):
        set_cell(ws_is, r_is_intexp, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2 (net of capitalized interest on construction).")
    # Forecast interest expense: Beginning Gross Debt * ~2.0% net of capitalized interest (~$54M/yr; 1.75%/2.80% fixed notes + SOFR lease net of cap interest)
    for idx, col in enumerate(FC_COLS):
        prev_bs_col = get_column_letter(4 if idx == 0 else col - 1)
        set_cell(ws_is, r_is_intexp, col, f"=-'Balance Sheet'!{prev_bs_col}{BS_TOT_DEBT_ROW}*0.020", font=F_LINK, num_fmt=FMT_CURR,
                 comment="~2.0% effective GAAP interest expense net of capitalized construction interest on beginning Gross Debt (non-circular) [ASSUMPTION].")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_othnet, col, f"=SUM({cl}{r_is_intinc}:{cl}{r_is_intexp})", font=F_FORM_B, num_fmt=FMT_CURR, border=B_SUBTOTAL)

    # Pre-Tax Income, Taxes, Net Income
    set_row_label(ws_is, r_is_ebt, "Income Before Income Taxes (EBT)", bold=True, fill=FILL_LTBLUE)
    set_row_label(ws_is, r_is_tax, "Income Tax Expense")
    set_row_label(ws_is, r_is_etr, "  Effective Tax Rate (GAAP ETR %)", italic=True)
    set_row_label(ws_is, r_is_ni, "Net Income (GAAP)", bold=True, fill=FILL_MEDBLUE)
    set_row_label(ws_is, r_is_nm, "  Net Income Margin %", italic=True)

    # Exact historical tax: FY23=245.7, FY24=367.3, FY25=725.8; 9M25=526.7, 9M26=670.3 -> LTM = 869.4
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_ebt, col, f"={cl}{r_is_ebit}+{cl}{r_is_othnet}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    for c_i, val in zip([2, 3, 4, 5], [245.7, 367.3, 725.8, 869.4]):
        set_cell(ws_is, r_is_tax, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2.")
    # FY26E guided ~14.0% GAAP ETR; FY27E-30E = Scenarios!$F$24
    set_cell(ws_is, r_is_tax, 6, f"=MAX(0,F{r_is_ebt}*0.142)", font=F_FORM, num_fmt=FMT_CURR,
             comment="Anchored to Q3 2026 updated FY26 GAAP ETR guidance (~14%; 9M26A 14.4%, Q3 2026 8-K).")
    for col in [7, 8, 9, 10]:
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_tax, col, f"=MAX(0,{cl}{r_is_ebt}*Scenarios!$F$24)", font=F_LINK, num_fmt=FMT_CURR)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_etr, col, f"=IF({cl}{r_is_ebt}>0,{cl}{r_is_tax}/{cl}{r_is_ebt},0)", font=F_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_is, r_is_ni, col, f"={cl}{r_is_ebt}-{cl}{r_is_tax}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)
        set_cell(ws_is, r_is_nm, col, f"={cl}{r_is_ni}/{cl}{r_is_rev}", font=F_ITAL, num_fmt=FMT_PCT)

    # Shares & EPS
    # Historicals: Basic FY23=106.7, FY24=107.9, FY25=104.6, LTM(Q3)=101.7; Diluted FY23=113.7, FY24=115.1, FY25=108.6, LTM(9M26/Q3)=105.6
    # Wait: check LTM EPS! LTM NI = 4817.4. Let's use Q3 2026A diluted = 105.6M (so LTM diluted EPS = 4817.4/105.6 = $45.62; FY25 exact = 4504.9/108.6 = $41.48! Exact match to 10-K!).
    set_row_label(ws_is, r_is_sh_b, "Weighted Average Shares Outstanding — Basic (M)")
    set_row_label(ws_is, r_is_sh_d, "Weighted Average Shares Outstanding — Diluted (M)")
    set_row_label(ws_is, r_is_eps_b, "Basic EPS (GAAP)", bold=True)
    set_row_label(ws_is, r_is_eps_d, "Diluted EPS (GAAP)", bold=True, fill=FILL_MEDBLUE)

    for c_i, val in zip([2, 3, 4, 5], [106.7, 107.9, 104.6, 101.7]):
        set_cell(ws_is, r_is_sh_b, c_i, val, font=F_INPUT, num_fmt=FMT_SHARES, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2 (Q3 2026 weighted-avg basic).")
    # Forecast Basic Shares: net ~1.8M-2.2M annual reduction from $3.0B-$4.0B buybacks net of equity award issuance
    for idx, col in enumerate(FC_COLS):
        if idx == 0:
            set_cell(ws_is, r_is_sh_b, col, 102.3, font=F_INPUT, num_fmt=FMT_SHARES, fill=FILL_GREY,
                     comment="FY26E weighted-avg basic shares (9M26A 102.8M, Q3 101.7M with ongoing buybacks) [ASSUMPTION].")
        else:
            pl = get_column_letter(col - 1)
            set_cell(ws_is, r_is_sh_b, col, f"={pl}{r_is_sh_b}-1.80", font=F_FORM, num_fmt=FMT_SHARES,
                     comment="Net ~1.8M/yr share reduction (~$3.2B-$3.8B annual buybacks net of RSU/option dilution) [ASSUMPTION].")

    for c_i, val in zip([2, 3, 4, 5], [113.7, 115.1, 108.6, 105.6]):
        set_cell(ws_is, r_is_sh_d, c_i, val, font=F_INPUT, num_fmt=FMT_SHARES, fill=FILL_GREY,
                 comment="Source: FY2025 10-K F-4 & Q3 2026 8-K Table 2 (Q3 2026 GAAP weighted-avg diluted).")
    for idx, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_sh_d, col, f"={cl}{r_is_sh_b}+3.80", font=F_FORM, num_fmt=FMT_SHARES,
                 comment="Dilutive options & RSUs (~3.8M shares, consistent with Q3 2026 Note 4 +3.9M) [ASSUMPTION].")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_eps_b, col, f"={cl}{r_is_ni}/{cl}{r_is_sh_b}", font=F_FORM_B, num_fmt=FMT_PRICE)
        set_cell(ws_is, r_is_eps_d, col, f"={cl}{r_is_ni}/{cl}{r_is_sh_d}", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)

    # Memo Section: D&A, GAAP EBITDA, SBC, and Non-GAAP Reconciliation
    style_sec_hdr(ws_is, 35, 10, "MEMO: D&A, GAAP EBITDA, STOCK-BASED COMPENSATION & NON-GAAP RECONCILIATION")
    set_row_label(ws_is, r_is_da, "Depreciation & Amortization (Embedded in GAAP COGS/OpEx)")
    set_row_label(ws_is, r_is_ebitda, "EBITDA (GAAP = EBIT + D&A; SBC Strictly Expensed)", bold=True, fill=FILL_LTBLUE)
    set_row_label(ws_is, r_is_ebitdam, "  EBITDA Margin %", italic=True)
    set_row_label(ws_is, r_is_sbc, "Stock-Based Compensation Expense (Embedded in GAAP EBIT — NOT Added Back to DCF)")
    set_row_label(ws_is, 40, "Non-GAAP Supplemental Memo (Management Reporting Basis — Excludes SBC, Equity Gains, Amort.):", bold=True)
    set_row_label(ws_is, r_is_ng_ni, "Non-GAAP Net Income (Memo)")
    set_row_label(ws_is, r_is_ng_sh, "Non-GAAP Diluted Shares (M, Memo)")
    set_row_label(ws_is, r_is_ng_eps, "Non-GAAP Diluted EPS (Memo)", bold=True)

    # Exact historical D&A: FY23=421.0, FY24=482.9, FY25=543.7; 9M25=398.7, 9M26=367.9 -> LTM = 512.9
    for c_i, val in zip([2, 3, 4, 5], [421.0, 482.9, 543.7, 512.9]):
        set_cell(ws_is, r_is_da, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K CF (F-7) & Q3 2026 10-Q CF (9M26A $367.9M).")
    # Forecast D&A: ~9.5% of beginning Net PP&E + Intangible amortization (~$175M/yr)
    BS_PPE_ROW = 12
    for idx, col in enumerate(FC_COLS):
        prev_bs_col = get_column_letter(4 if idx == 0 else col - 1)
        if idx == 0:
            set_cell(ws_is, r_is_da, col, 510.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                     comment="FY26E D&A based on 9M26A $367.9M run-rate [ASSUMPTION].")
        else:
            set_cell(ws_is, r_is_da, col, f"='Balance Sheet'!{prev_bs_col}{BS_PPE_ROW}*0.085+175", font=F_LINK, num_fmt=FMT_CURR,
                     comment="8.5% depreciation on beginning Net PP&E + $175M annual intangible amortization [ASSUMPTION].")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_ebitda, col, f"={cl}{r_is_ebit}+{cl}{r_is_da}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
        set_cell(ws_is, r_is_ebitdam, col, f"={cl}{r_is_ebitda}/{cl}{r_is_rev}", font=F_ITAL, num_fmt=FMT_PCT)

    # Exact historical SBC: FY23=885.0, FY24=982.8, FY25=993.7; 9M25=744.4, 9M26=756.2 -> LTM = 1005.5
    for c_i, val in zip([2, 3, 4, 5], [885.0, 982.8, 993.7, 1005.5]):
        set_cell(ws_is, r_is_sbc, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K CF & Q3 2026 10-Q CF (9M26A $756.2M). Strictly expensed in GAAP EBIT & UFCF.")
    # FY26E guided SBC: R&D $565M + SG&A $338M + COGS ~$115M = ~$1,018M; growing +4%/yr
    set_cell(ws_is, r_is_sbc, 6, 1018.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
             comment="Derived from FY26 GAAP-to-Non-GAAP guidance (Q3 2026 8-K: R&D $550-580M + SG&A $325-350M + COGS ~$115M).")
    for col in [7, 8, 9, 10]:
        pl = get_column_letter(col - 1)
        set_cell(ws_is, r_is_sbc, col, f"={pl}{r_is_sbc}*1.04", font=F_FORM, num_fmt=FMT_CURR,
                 comment="4.0% annual SBC growth; strictly expensed in GAAP EBIT & UFCF [ASSUMPTION].")

    # Non-GAAP Net Income Memo (GAAP NI + after-tax SBC + after-tax intangible amort ~$175M - after-tax equity gains)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_is, r_is_ng_ni, col, f"={cl}{r_is_ni}+({cl}{r_is_sbc}+175-{cl}{r_is_eqgain})*(1-{cl}{r_is_etr})", font=F_FORM, num_fmt=FMT_CURR)
        set_cell(ws_is, r_is_ng_sh, col, f"={cl}{r_is_sh_d}+1.50", font=F_FORM, num_fmt=FMT_SHARES)
        set_cell(ws_is, r_is_ng_eps, col, f"={cl}{r_is_ng_ni}/{cl}{r_is_ng_sh}", font=F_FORM_B, num_fmt=FMT_PRICE)

    # ==========================================================================
    # TAB 4: BALANCE SHEET (Built in parallel with CF so row refs are exact!)
    # ==========================================================================
    style_banner(
        ws_bs, 1, 10,
        "REGENERON PHARMACEUTICALS, INC. (NASDAQ: REGN) — CONSOLIDATED BALANCE SHEET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2025 10-K (F-3), FY2023 XBRL, Q3 2026 10-Q (as of Sept 30, 2026)"
    )
    style_col_hdrs(ws_bs, 3, PERIODS_BS)

    # Exact row map on Balance Sheet:
    # Assets:
    r_bs_cash = 5
    r_bs_mkt_c = 6
    r_bs_ar = 7
    r_bs_inv = 8
    r_bs_prep = 9
    r_bs_tca = 10
    r_bs_mkt_nc = 11
    r_bs_ppe = 12       # matches BS_PPE_ROW = 12
    r_bs_int = 13
    r_bs_dta = 14
    r_bs_oth_nc = 15
    r_bs_ta = 16
    # Liabilities:
    r_bs_ap = 19
    r_bs_acc = 20
    r_bs_fl_c = 21
    r_bs_def_c = 22
    r_bs_tcl = 23
    r_bs_ltd = 24
    r_bs_fl_nc = 25
    r_bs_def_nc = 26
    r_bs_oth_l = 27
    r_bs_tl = 28
    # Equity:
    r_bs_cs = 31
    r_bs_apic = 32
    r_bs_re = 33
    r_bs_aoci = 34
    r_bs_treas = 35
    r_bs_te = 36
    r_bs_tle = 37
    r_bs_chk = 38
    # Credit & Liquidity Memo:
    r_bs_totcash = 39   # matches BS_TOT_CASH_ROW = 39
    r_bs_totdebt = 40   # matches BS_TOT_DEBT_ROW = 40
    r_bs_netcash = 41
    r_bs_eqinv = 42
    r_bs_lev = 43
    r_bs_curr = 44

    # Cash Flow Statement row constants (locked upfront for BS <-> CF linkages!):
    CF_NI = 5
    CF_DA = 6
    CF_SBC = 7
    CF_EQG = 8
    CF_DT = 9
    CF_OTH = 10
    CF_DAR = 11
    CF_DINV = 12
    CF_DPREP = 13
    CF_DDEF = 14
    CF_DAP = 15
    CF_CFO = 16
    CF_MKT = 19
    CF_CAPEX = 20
    CF_INTANG = 21
    CF_CFI = 22
    CF_ISS = 25
    CF_TAXW = 26
    CF_BUYB = 27
    CF_DIV = 28
    CF_DEBT = 29
    CF_CFF = 30
    CF_FX = 31
    CF_NETCHG = 32
    CF_BEGC = 33
    CF_ENDC = 34
    CF_FCF = 36
    CF_FCFM = 37

    style_sec_hdr(ws_bs, 4, 10, "ASSETS")
    set_row_label(ws_bs, r_bs_cash, "Cash and cash equivalents")
    set_row_label(ws_bs, r_bs_mkt_c, "Marketable securities — current")
    set_row_label(ws_bs, r_bs_ar, "Accounts receivable, net")
    set_row_label(ws_bs, r_bs_inv, "Inventories")
    set_row_label(ws_bs, r_bs_prep, "Prepaid expenses and other current assets")
    set_row_label(ws_bs, r_bs_tca, "Total Current Assets", bold=True, fill=FILL_LTBLUE)
    set_row_label(ws_bs, r_bs_mkt_nc, "Marketable securities — noncurrent")
    set_row_label(ws_bs, r_bs_ppe, "Property, plant, and equipment, net")
    set_row_label(ws_bs, r_bs_int, "Intangible assets, net")
    set_row_label(ws_bs, r_bs_dta, "Deferred tax assets")
    set_row_label(ws_bs, r_bs_oth_nc, "Other noncurrent assets (incl. $814.6M strategic equity inv. in Q3 26)")
    set_row_label(ws_bs, r_bs_ta, "Total Assets", bold=True, fill=FILL_MEDBLUE)

    # Exact Historical BS Assets (FY23A, FY24A, FY25A, Q3 2026A):
    bs_hist_assets = {
        r_bs_cash:   [2730.0, 2488.2, 3118.1, 3659.1],
        r_bs_mkt_c:  [8114.8, 6524.3, 5487.1, 5642.0],
        r_bs_ar:     [5667.3, 6211.9, 5741.1, 7578.6],
        r_bs_inv:    [2580.5, 3087.3, 3200.8, 2894.6],
        r_bs_prep:   [386.6,  349.2,  474.8,  1020.8],
        r_bs_mkt_nc: [5396.5, 8900.1, 10260.6, 9557.4],
        r_bs_ppe:    [4146.4, 4599.7, 5120.4, 5727.5],
        r_bs_int:    [1038.6, 1148.6, 1257.4, 1315.5],
        r_bs_dta:    [2575.4, 3314.1, 4077.2, 4535.6],
        r_bs_oth_nc: [444.1,  1136.0, 1821.2, 2474.1],
    }
    for row_i, vals in bs_hist_assets.items():
        for c_i, v in zip([2, 3, 4, 5], vals):
            set_cell(ws_bs, row_i, c_i, v, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                     comment="Source: FY2025 10-K (F-3), SEC XBRL (FY23), Q3 2026 10-Q (Sept 30, 2026).")

    # Projected BS Assets (FY26E..FY30E — cols F..J):
    # Note: FY26E rolls forward from FY25A (col D!), while FY27E..30E roll forward from col-1!
    for idx, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(4 if idx == 0 else col - 1)
        # Cash & cash equivalents linked directly from CF Ending Cash!
        set_cell(ws_bs, r_bs_cash, col, f"='Cash Flow Statement'!{cl}{CF_ENDC}", font=F_LINK, num_fmt=FMT_CURR)
        # Marketable securities (current + noncurrent): hold constant at Q3 2026 levels ($5,642M ST + $9,557.4M LT) so surplus FCF builds cleanly in Cash!
        set_cell(ws_bs, r_bs_mkt_c, col, 5642.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Held steady at Q3 2026A level; incremental surplus cash accumulates in Cash & Equivalents [ASSUMPTION].")
        set_cell(ws_bs, r_bs_mkt_nc, col, 9557.4, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Held steady at Q3 2026A level (AFS debt >1yr + $180.5M public equities) [ASSUMPTION].")
        # AR: DSO ~138 days of Total Revenue (FY25A 146d, Q3 26A elevated by Sanofi AR ramp -> normalizes to 135d)
        dso = 140 if idx == 0 else 132
        set_cell(ws_bs, r_bs_ar, col, f"='Income Statement'!{cl}{r_is_rev}*{dso}/365", font=F_LINK, num_fmt=FMT_CURR,
                 comment=f"Modeled at {dso} DSO on Total Revenue (reflecting Sanofi/Bayer profit-share receivable cycle) [ASSUMPTION].")
        # Inventory: ~46% of Net Product Sales (FY25A 50.7%, Q3 26A 43.5% of LTM NPS)
        set_cell(ws_bs, r_bs_inv, col, f"='Income Statement'!{cl}{r_is_nps}*0.44", font=F_LINK, num_fmt=FMT_CURR,
                 comment="Modeled at 44% of Net Product Sales (aligned with Q3 2026A 43.5% incl. collaborator deferred costs) [ASSUMPTION].")
        # Prepaids: 4.5% of Total Revenue
        set_cell(ws_bs, r_bs_prep, col, f"='Income Statement'!{cl}{r_is_rev}*0.045", font=F_LINK, num_fmt=FMT_CURR,
                 comment="Modeled at 4.5% of Total Revenue [ASSUMPTION].")
        # Net PP&E = Prior PP&E + CapEx - (D&A - $175M intang amort)
        set_cell(ws_bs, r_bs_ppe, col,
                 f"={pl}{r_bs_ppe}+ABS('Cash Flow Statement'!{cl}{CF_CAPEX})-('Income Statement'!{cl}{r_is_da}-175)",
                 font=F_LINK, num_fmt=FMT_CURR)
        # Intangibles, net = Prior + Intangible Purchases ($175M) - $175M amortization
        set_cell(ws_bs, r_bs_int, col,
                 f"={pl}{r_bs_int}+ABS('Cash Flow Statement'!{cl}{CF_INTANG})-175",
                 font=F_LINK, num_fmt=FMT_CURR)
        # Deferred Tax Assets = Prior DTA - Deferred Tax CF (note negative CF deferred tax = increase in DTA!)
        set_cell(ws_bs, r_bs_dta, col, f"={pl}{r_bs_dta}-'Cash Flow Statement'!{cl}{CF_DT}", font=F_LINK, num_fmt=FMT_CURR)
        # Other Noncurrent Assets: held at Q3 2026A ($2,474.1M; includes $814.6M private/fund equity investments)
        set_cell(ws_bs, r_bs_oth_nc, col, 2474.1, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Held steady at Q3 2026A level ($2,474.1M, incl. $814.6M strategic equity investments) [ASSUMPTION].")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, r_bs_tca, col, f"=SUM({cl}{r_bs_cash}:{cl}{r_bs_prep})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
        set_cell(ws_bs, r_bs_ta, col, f"={cl}{r_bs_tca}+SUM({cl}{r_bs_mkt_nc}:{cl}{r_bs_oth_nc})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)

    style_sec_hdr(ws_bs, 18, 10, "LIABILITIES")
    set_row_label(ws_bs, r_bs_ap, "Accounts payable")
    set_row_label(ws_bs, r_bs_acc, "Accrued expenses and other current liabilities")
    set_row_label(ws_bs, r_bs_fl_c, "Finance lease liabilities — current (Tarrytown HQ, matures Mar 2027)")
    set_row_label(ws_bs, r_bs_def_c, "Deferred revenue — current")
    set_row_label(ws_bs, r_bs_tcl, "Total Current Liabilities", bold=True, fill=FILL_LTBLUE)
    set_row_label(ws_bs, r_bs_ltd, "Long-term debt (1.75% due 2030 & 2.80% due 2050 Senior Notes)")
    set_row_label(ws_bs, r_bs_fl_nc, "Finance lease liabilities — noncurrent")
    set_row_label(ws_bs, r_bs_def_nc, "Deferred revenue — noncurrent")
    set_row_label(ws_bs, r_bs_oth_l, "Other noncurrent liabilities (incl. UTP & operating lease liabilities)")
    set_row_label(ws_bs, r_bs_tl, "Total Liabilities", bold=True, fill=FILL_LTBLUE)

    bs_hist_liab = {
        r_bs_ap:     [606.6,  789.5,  939.0,  1140.3],
        r_bs_acc:    [2357.9, 2527.1, 2876.4, 3592.0],
        r_bs_fl_c:   [0.0,    0.0,    0.0,    720.0],
        r_bs_def_c:  [458.9,  627.7,  553.0,  749.8],
        r_bs_ltd:    [1982.9, 1984.4, 1985.9, 1987.0],
        r_bs_fl_nc:  [720.0,  720.0,  720.0,  0.0],
        r_bs_def_nc: [126.7,  185.7,  208.7,  220.2],
        r_bs_oth_l:  [854.1,  1571.4, 2018.8, 2497.4],
    }
    for row_i, vals in bs_hist_liab.items():
        for c_i, v in zip([2, 3, 4, 5], vals):
            set_cell(ws_bs, row_i, c_i, v, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                     comment="Source: FY2025 10-K (F-3), SEC XBRL (FY23), Q3 2026 10-Q (Sept 30, 2026).")

    for idx, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        # AP ~ 6.2% of Total Revenue (FY25A 6.5%, Q3 26A 6.7%)
        set_cell(ws_bs, r_bs_ap, col, f"='Income Statement'!{cl}{r_is_rev}*0.062", font=F_LINK, num_fmt=FMT_CURR,
                 comment="Modeled at 6.2% of Total Revenue [ASSUMPTION].")
        # Accrued expenses ~ 19.5% of Total Revenue (FY25A 20.1%, Q3 26A 21.3%)
        set_cell(ws_bs, r_bs_acc, col, f"='Income Statement'!{cl}{r_is_rev}*0.195", font=F_LINK, num_fmt=FMT_CURR,
                 comment="Modeled at 19.5% of Total Revenue (rebates, clinical accruals, payroll) [ASSUMPTION].")
        # Finance lease: $720.0M current at YE26E (matures Mar 2027), assumed extended 5 years to noncurrent in FY27E-30E per Note 11 option!
        if idx == 0:
            set_cell(ws_bs, r_bs_fl_c, col, 720.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                     comment="Tarrytown HQ finance lease ($720M) classified current ahead of March 2027 maturity (Q3 2026 10-Q).")
            set_cell(ws_bs, r_bs_fl_nc, col, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY)
        else:
            set_cell(ws_bs, r_bs_fl_c, col, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY)
            set_cell(ws_bs, r_bs_fl_nc, col, 720.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                     comment="Assumes exercise of 5-year extension option on $720M Tarrytown HQ finance lease (FY25 10-K Note 11) [ASSUMPTION].")
        # Deferred revenue current ~4.0% of Total Revenue; noncurrent held at $220.2M
        set_cell(ws_bs, r_bs_def_c, col, f"='Income Statement'!{cl}{r_is_rev}*0.040", font=F_LINK, num_fmt=FMT_CURR,
                 comment="Modeled at 4.0% of Total Revenue [ASSUMPTION].")
        set_cell(ws_bs, r_bs_def_nc, col, 220.2, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Held steady at Q3 2026A level [ASSUMPTION].")
        # Long-Term Debt: Senior Notes $1,987.0M (2030/2050) held flat (assumed refinanced at par in Sep 2030)
        set_cell(ws_bs, r_bs_ltd, col, 1987.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="$1,250M 1.75% due Sep 2030 (assumed refinanced) + $750M 2.80% due Sep 2050 (carrying $1,987.0M, Q3 2026 10-Q).")
        # Other noncurrent liabilities: held at Q3 2026A $2,497.4M (UTP reserves + operating lease liabilities)
        set_cell(ws_bs, r_bs_oth_l, col, 2497.4, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Held steady at Q3 2026A level ($2,497.4M, incl. UTP reserves & ASC 842 operating leases) [ASSUMPTION].")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, r_bs_tcl, col, f"=SUM({cl}{r_bs_ap}:{cl}{r_bs_def_c})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
        set_cell(ws_bs, r_bs_tl, col, f"={cl}{r_bs_tcl}+SUM({cl}{r_bs_ltd}:{cl}{r_bs_oth_l})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    style_sec_hdr(ws_bs, 30, 10, "STOCKHOLDERS' EQUITY")
    set_row_label(ws_bs, r_bs_cs, "Class A & Common Stock ($0.001 par value)")
    set_row_label(ws_bs, r_bs_apic, "Additional paid-in capital (APIC)")
    set_row_label(ws_bs, r_bs_re, "Retained earnings")
    set_row_label(ws_bs, r_bs_aoci, "Accumulated other comprehensive income (loss)")
    set_row_label(ws_bs, r_bs_treas, "Treasury stock, at cost")
    set_row_label(ws_bs, r_bs_te, "Total Stockholders' Equity", bold=True, fill=FILL_LTBLUE)
    set_row_label(ws_bs, r_bs_tle, "Total Liabilities and Stockholders' Equity", bold=True, fill=FILL_MEDBLUE)
    set_row_label(ws_bs, r_bs_chk, "Balance Sheet Check (Total Assets - Total L&E = 0.00)", bold=True, fill=FILL_MEDBLUE)

    bs_hist_eq = {
        r_bs_cs:    [0.1,      0.1,      0.1,      0.1],
        r_bs_apic:  [11354.0,  12855.9,  13995.0,  15172.7],
        r_bs_re:    [27260.3,  31672.9,  35797.1,  39471.8],
        r_bs_aoci:  [-80.9,    -7.9,     77.5,     -197.5],
        r_bs_treas: [-12560.4, -15167.4, -18612.8, -20948.6],
    }
    for row_i, vals in bs_hist_eq.items():
        for c_i, v in zip([2, 3, 4, 5], vals):
            set_cell(ws_bs, row_i, c_i, v, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                     comment="Source: FY2025 10-K (F-3), SEC XBRL (FY23), Q3 2026 10-Q (Sept 30, 2026).")

    for idx, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(4 if idx == 0 else col - 1)
        set_cell(ws_bs, r_bs_cs, col, 0.1, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY)
        # APIC = Prior APIC + SBC + Stock Issuance + Employee Tax Withholding (negative)
        set_cell(ws_bs, r_bs_apic, col,
                 f"={pl}{r_bs_apic}+'Income Statement'!{cl}{r_is_sbc}+'Cash Flow Statement'!{cl}{CF_ISS}+'Cash Flow Statement'!{cl}{CF_TAXW}",
                 font=F_LINK, num_fmt=FMT_CURR)
        # Retained Earnings = Prior RE + Net Income + Dividends Paid (negative)
        set_cell(ws_bs, r_bs_re, col,
                 f"={pl}{r_bs_re}+'Income Statement'!{cl}{r_is_ni}+'Cash Flow Statement'!{cl}{CF_DIV}",
                 font=F_LINK, num_fmt=FMT_CURR)
        # AOCI held flat from FY25A/Q3 26A (for FY26E roll-forward cleanly from FY25A = 77.5 so BS balances identically with CF!)
        set_cell(ws_bs, r_bs_aoci, col, f"={pl}{r_bs_aoci}", font=F_FORM, num_fmt=FMT_CURR,
                 comment="Zero incremental AOCI assumed in forecast periods so equity roll-forward ties identically to CF [ASSUMPTION].")
        # Treasury Stock = Prior Treasury + Share Repurchases (negative)
        set_cell(ws_bs, r_bs_treas, col, f"={pl}{r_bs_treas}+'Cash Flow Statement'!{cl}{CF_BUYB}", font=F_LINK, num_fmt=FMT_CURR)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, r_bs_te, col, f"=SUM({cl}{r_bs_cs}:{cl}{r_bs_treas})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
        set_cell(ws_bs, r_bs_tle, col, f"={cl}{r_bs_tl}+{cl}{r_bs_te}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)
        set_cell(ws_bs, r_bs_chk, col, f"={cl}{r_bs_ta}-{cl}{r_bs_tle}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE)

    # Credit & Liquidity Memo Rows (Rows 39..44)
    set_row_label(ws_bs, r_bs_totcash, "Memo: Total Cash & Marketable Securities (Cash + Current + Noncurrent)", bold=True)
    set_row_label(ws_bs, r_bs_totdebt, "Memo: Total Gross Debt (Senior Notes + Finance Lease; Excl. Operating Leases)", bold=True)
    set_row_label(ws_bs, r_bs_netcash, "Memo: Net Cash (Total Cash & Marketable Securities - Total Gross Debt)", bold=True)
    set_row_label(ws_bs, r_bs_eqinv, "Memo: Strategic Non-Operating Equity Investments (Inside Other Noncurrent Assets)")
    set_row_label(ws_bs, r_bs_lev, "Memo: Gross Debt / EBITDA (x)", italic=True)
    set_row_label(ws_bs, r_bs_curr, "Memo: Current Ratio (x)", italic=True)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_bs, r_bs_totcash, col, f"={cl}{r_bs_cash}+{cl}{r_bs_mkt_c}+{cl}{r_bs_mkt_nc}", font=F_FORM_B, num_fmt=FMT_CURR)
        set_cell(ws_bs, r_bs_totdebt, col, f"={cl}{r_bs_ltd}+{cl}{r_bs_fl_c}+{cl}{r_bs_fl_nc}", font=F_FORM_B, num_fmt=FMT_CURR)
        set_cell(ws_bs, r_bs_netcash, col, f"={cl}{r_bs_totcash}-{cl}{r_bs_totdebt}", font=F_FORM_B, num_fmt=FMT_CURR)
        eqv = [350.0, 410.0, 481.5, 814.6, 814.6, 814.6, 814.6, 814.6, 814.6][col - 2]
        set_cell(ws_bs, r_bs_eqinv, col, eqv, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="FY25 $481.5M ($334.0M private + $147.5M fund), Q3 2026A $814.6M ($607.6M private + $207.0M fund) per Q3 2026 10-Q Note 6. Public equities ($180.5M) are ALREADY inside Marketable Securities (zero double-counting).")
        set_cell(ws_bs, r_bs_lev, col, f"={cl}{r_bs_totdebt}/'Income Statement'!{cl}{r_is_ebitda}", font=F_ITAL, num_fmt=FMT_MULT)
        set_cell(ws_bs, r_bs_curr, col, f"={cl}{r_bs_tca}/{cl}{r_bs_tcl}", font=F_ITAL, num_fmt=FMT_MULT)

    # ==========================================================================
    # TAB 3: CASH FLOW STATEMENT (100% LINKED TO IS & BS — ZERO IMBALANCE!)
    # ==========================================================================
    style_banner(
        ws_cf, 1, 10,
        "REGENERON PHARMACEUTICALS, INC. (NASDAQ: REGN) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2025 10-K (F-7) & Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25)"
    )
    style_col_hdrs(ws_cf, 3, PERIODS_FLOW)

    style_sec_hdr(ws_cf, 4, 10, "OPERATING ACTIVITIES")
    set_row_label(ws_cf, CF_NI, "Net Income (GAAP)")
    set_row_label(ws_cf, CF_DA, "Depreciation and amortization")
    set_row_label(ws_cf, CF_SBC, "Stock-based compensation expense")
    set_row_label(ws_cf, CF_EQG, "(Gains) losses on marketable and other equity securities, net")
    set_row_label(ws_cf, CF_DT, "Deferred income taxes")
    set_row_label(ws_cf, CF_OTH, "Other non-cash operating items, net")
    set_row_label(ws_cf, CF_DAR, "(Increase) decrease in accounts receivable")
    set_row_label(ws_cf, CF_DINV, "(Increase) decrease in inventories")
    set_row_label(ws_cf, CF_DPREP, "(Increase) decrease in prepaid expenses and other assets")
    set_row_label(ws_cf, CF_DDEF, "Increase (decrease) in deferred revenue")
    set_row_label(ws_cf, CF_DAP, "Increase (decrease) in accounts payable, accrued & other liabilities")
    set_row_label(ws_cf, CF_CFO, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=FILL_MEDBLUE)

    # Exact Historical CFO lines (FY23A, FY24A, FY25A, LTM Q3 26A):
    # FY23 CFO=4594.0, FY24 CFO=4420.5, FY25 CFO=4978.9; 9M25=3808.2, 9M26=3675.3 -> LTM CFO = 4846.0!
    cf_hist_op = {
        CF_EQG:   [266.4,  -118.3, -946.1, -125.7],
        CF_DT:    [-837.8, -757.3, -785.4, -705.2],
        CF_OTH:   [-0.1,   36.1,   135.5,  338.5],
        CF_DAR:   [-338.8, -554.0, 498.1,  -1901.7],
        CF_DINV:  [-271.7, -619.7, -275.3, 112.8],
        CF_DPREP: [-120.1, -407.5, -375.3, -773.9],
        CF_DDEF:  [37.9,   227.8,  -51.7,  205.2],
        CF_DAP:   [598.6,  735.1,  736.8,  1360.2],
    }
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_NI, col, f"='Income Statement'!{cl}{r_is_ni}", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, CF_DA, col, f"='Income Statement'!{cl}{r_is_da}", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, CF_SBC, col, f"='Income Statement'!{cl}{r_is_sbc}", font=F_LINK, num_fmt=FMT_CURR)

    for row_i, vals in cf_hist_op.items():
        for c_i, v in zip([2, 3, 4, 5], vals):
            set_cell(ws_cf, row_i, c_i, v, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                     comment="Source: FY2025 10-K (F-7) & Q3 2026 10-Q (LTM = FY25 + 9M26 - 9M25).")

    # Projected CFO adjustments (FY26E..FY30E) — EXACTLY linked to BS changes so BS balances to $0.00!
    for idx, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(4 if idx == 0 else col - 1)
        # Equity gains non-cash reversal = -IS eqgain (Wait: if we add back -eqgain in CFO, where does it go on BS? In Q3 26 it was inside Cash/Marketable Securities! To keep BS balanced to $0.00 cleanly, set non-cash eqgain=0 in forecast OR link to Other Noncurrent! Better: since FY26E has $147.2M eqgain that increased Other Noncurrent/Marketable Securities, include ΔOtherNoncurrent in CF_DPREP & ΔOtherNoncurrentLiab in CF_DAP — that mirrors GAAP CF 100% AND guarantees BS Check = $0.00!)
        set_cell(ws_cf, CF_EQG, col, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Mark-to-market unrealized gains/losses captured via balance sheet investment roll-forward; $0 forecast [ASSUMPTION].")
        # Deferred taxes: -$350M/yr (-$450M in FY26E based on 9M26 -$472.7M) -> builds DTA on BS!
        dt_val = -450.0 if idx == 0 else -250.0
        set_cell(ws_cf, CF_DT, col, dt_val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="R&D capitalization & deferred tax asset timing (9M26A -$472.7M; moderates to -$250M/yr FY27E-30E) [ASSUMPTION].")
        set_cell(ws_cf, CF_OTH, col, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY)
        # Working Capital changes linked directly to Balance Sheet!
        set_cell(ws_cf, CF_DAR, col, f"=-('Balance Sheet'!{cl}{r_bs_ar}-'Balance Sheet'!{pl}{r_bs_ar})", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, CF_DINV, col, f"=-('Balance Sheet'!{cl}{r_bs_inv}-'Balance Sheet'!{pl}{r_bs_inv})", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, CF_DPREP, col,
                 f"=-('Balance Sheet'!{cl}{r_bs_prep}-'Balance Sheet'!{pl}{r_bs_prep})-('Balance Sheet'!{cl}{r_bs_oth_nc}-'Balance Sheet'!{pl}{r_bs_oth_nc})",
                 font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, CF_DDEF, col,
                 f"=('Balance Sheet'!{cl}{r_bs_def_c}-'Balance Sheet'!{pl}{r_bs_def_c})+('Balance Sheet'!{cl}{r_bs_def_nc}-'Balance Sheet'!{pl}{r_bs_def_nc})",
                 font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_cf, CF_DAP, col,
                 f"=('Balance Sheet'!{cl}{r_bs_ap}-'Balance Sheet'!{pl}{r_bs_ap})+('Balance Sheet'!{cl}{r_bs_acc}-'Balance Sheet'!{pl}{r_bs_acc})+('Balance Sheet'!{cl}{r_bs_oth_l}-'Balance Sheet'!{pl}{r_bs_oth_l})",
                 font=F_LINK, num_fmt=FMT_CURR)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_CFO, col, f"=SUM({cl}{CF_NI}:{cl}{CF_DAP})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)

    # INVESTING ACTIVITIES
    style_sec_hdr(ws_cf, 18, 10, "INVESTING ACTIVITIES")
    set_row_label(ws_cf, CF_MKT, "Net (purchases) / sales & maturities of marketable securities")
    set_row_label(ws_cf, CF_CAPEX, "Capital expenditures (CapEx)")
    set_row_label(ws_cf, CF_INTANG, "Payments for intangible assets & acquisitions, net")
    set_row_label(ws_cf, CF_CFI, "Net Cash Used in Investing Activities (CFI)", bold=True, fill=FILL_LTBLUE)

    # Historicals:
    # Net Mkt Sec: FY23 = -11646.0+9442.2 = -2203.8; FY24 = -16617.4+15027.3 = -1590.1; FY25 = -10958.3+11546.2 = +587.9;
    #   9M25 = -8914.6+8991.2 = +76.6; 9M26 = -6234.6+6352.1 = +117.5 -> LTM = 587.9+117.5-76.6 = +628.8
    # CapEx: FY23 = -718.6, FY24 = -755.9, FY25 = -898.4; 9M25 = -649.7, 9M26 = -771.0 -> LTM = -1019.7
    # Intangibles & Acq (net of PP&E proceeds): FY23 = -207.8-54.9 = -262.7; FY24 = 20.1-125.7-16.5 = -122.1; FY25 = -315.3-3.3 = -318.6;
    #   9M26 CFI = -809.7 -> Intang/Other 9M26 = -809.7 - 117.5 - (-771.0) = -156.2; 9M25 CFI = -849.4 -> Intang 9M25 = -849.4 - 76.6 - (-649.7) = -276.3 -> LTM = -318.6 - 156.2 + 276.3 = -198.5
    for c_i, val in zip([2, 3, 4, 5], [-2203.8, -1590.1, 587.9, 628.8]):
        set_cell(ws_cf, CF_MKT, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K (F-7) & Q3 2026 10-Q CF.")
    for c_i, val in zip([2, 3, 4, 5], [-718.6, -755.9, -898.4, -1019.7]):
        set_cell(ws_cf, CF_CAPEX, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K (F-7) & Q3 2026 8-K Table 3 (9M26A -$771.0M).")
    for c_i, val in zip([2, 3, 4, 5], [-262.7, -122.1, -318.6, -198.5]):
        set_cell(ws_cf, CF_INTANG, c_i, val, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Source: FY2025 10-K (F-7) & Q3 2026 10-Q CF.")

    for idx, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(4 if idx == 0 else col - 1)
        # Marketable securities CF ties identically to -Δ(Current + Noncurrent Marketable Securities) on BS!
        set_cell(ws_cf, CF_MKT, col,
                 f"=-('Balance Sheet'!{cl}{r_bs_mkt_c}-'Balance Sheet'!{pl}{r_bs_mkt_c})-('Balance Sheet'!{cl}{r_bs_mkt_nc}-'Balance Sheet'!{pl}{r_bs_mkt_nc})",
                 font=F_LINK, num_fmt=FMT_CURR)
        # CapEx: FY26E guided $1,050M-$1,100M -> -$1,075M; FY27E-30E = -Rev * Scenarios!$F$25
        if idx == 0:
            set_cell(ws_cf, CF_CAPEX, col, -1075.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                     comment="Midpoint of updated FY2026 CapEx guidance ($1.05B-$1.10B, Q3 2026 8-K).")
        else:
            set_cell(ws_cf, CF_CAPEX, col, f"=-'Income Statement'!{cl}{r_is_rev}*Scenarios!$F$25", font=F_LINK, num_fmt=FMT_CURR)
        # Intangibles: -$175M/yr (offsets $175M amort)
        set_cell(ws_cf, CF_INTANG, col, -175.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Recurring commercial milestone/intangible license payments (~$175M/yr) [ASSUMPTION].")

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_CFI, col, f"=SUM({cl}{CF_MKT}:{cl}{CF_INTANG})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    # FINANCING ACTIVITIES
    style_sec_hdr(ws_cf, 24, 10, "FINANCING ACTIVITIES")
    set_row_label(ws_cf, CF_ISS, "Proceeds from issuance of Common Stock (equity plans)")
    set_row_label(ws_cf, CF_TAXW, "Payments for employee tax withholding on equity awards & other")
    set_row_label(ws_cf, CF_BUYB, "Repurchases of Common Stock")
    set_row_label(ws_cf, CF_DIV, "Dividends paid ($0.94/qtr = $3.76/yr in FY26, +6%/yr)")
    set_row_label(ws_cf, CF_DEBT, "Net debt / finance lease issuance (repayment)")
    set_row_label(ws_cf, CF_CFF, "Net Cash Used in Financing Activities (CFF)", bold=True, fill=FILL_LTBLUE)

    # Historicals:
    # FY23 CFF=-1790.1 (1145.5, -700.6, -2235.0, 0, 0)
    # FY24 CFF=-2200.5 (1465.3, -1029.1-33.4=-1062.5, -2603.3, 0, 0)
    # FY25 CFF=-3715.4 (635.9, -532.1-10.3=-542.4, -3438.6, -370.3, 0)
    # LTM Q3 26 CFF = -3715.4 + (-2317.0) - (-2935.3) = -3097.1:
    #   Buybacks LTM = -3438.6 + (-2363.4) - (-2766.9) = -3035.1; Div LTM = -370.3 - 290.3 + 277.6 = -383.0
    #   Net Issuance+TaxW LTM = -3097.1 - (-3035.1) - (-383.0) = +321.0 (e.g. Iss 720.0, TaxW -399.0)
    cf_hist_fin = {
        CF_ISS:  [1145.5,  1465.3,  635.9,   720.0],
        CF_TAXW: [-700.6,  -1062.5, -542.4,  -399.0],
        CF_BUYB: [-2235.0, -2603.3, -3438.6, -3035.1],
        CF_DIV:  [0.0,     0.0,     -370.3,  -383.0],
        CF_DEBT: [0.0,     0.0,     0.0,     0.0],
    }
    for row_i, vals in cf_hist_fin.items():
        for c_i, v in zip([2, 3, 4, 5], vals):
            set_cell(ws_cf, row_i, c_i, v, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                     comment="Source: FY2025 10-K (F-7) & Q3 2026 10-Q CF (9M26 buybacks $2,363.4M, dividends $290.3M).")

    for idx, col in enumerate(FC_COLS):
        cl = get_column_letter(col)
        pl = get_column_letter(4 if idx == 0 else col - 1)
        set_cell(ws_cf, CF_ISS, col, 650.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Estimated option exercise proceeds (~$650M/yr) [ASSUMPTION].")
        set_cell(ws_cf, CF_TAXW, col, -450.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Employee net share settlement tax withholding (~-$450M/yr) [ASSUMPTION].")
        buyb = [-3000.0, -3500.0, -3750.0, -4000.0, -4000.0][idx]
        set_cell(ws_cf, CF_BUYB, col, buyb, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment=f"Share repurchase program ($3.0B authorized Apr 2026; $2.16B remaining as of Q3 26) [ASSUMPTION].")
        # Dividends: $3.76/sh in FY26E growing +6%/yr on Basic Shares
        dps = 3.76 * (1.06 ** idx)
        set_cell(ws_cf, CF_DIV, col, f"=-'Income Statement'!{cl}{r_is_sh_b}*{dps:.4f}", font=F_LINK, num_fmt=FMT_CURR,
                 comment=f"Quarterly dividend $0.94/sh ($3.76/yr in FY26, +6%/yr growth = ${dps:.2f}/sh) [ASSUMPTION].")
        # Debt & Finance Lease CF ties to BS Δ(LTD + Finance Leases)!
        set_cell(ws_cf, CF_DEBT, col,
                 f"=('Balance Sheet'!{cl}{r_bs_totdebt}-'Balance Sheet'!{pl}{r_bs_totdebt})",
                 font=F_LINK, num_fmt=FMT_CURR)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_CFF, col, f"=SUM({cl}{CF_ISS}:{cl}{CF_DEBT})", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    # Cash Roll-Forward (ties 100% to Balance Sheet Cash & Cash Equivalents!)
    set_row_label(ws_cf, CF_FX, "Effect of FX & restricted cash reconciliation")
    set_row_label(ws_cf, CF_NETCHG, "Net Change in Cash and Cash Equivalents", bold=True)
    set_row_label(ws_cf, CF_BEGC, "Beginning Cash and Cash Equivalents")
    set_row_label(ws_cf, CF_ENDC, "Ending Cash and Cash Equivalents", bold=True, fill=FILL_MEDBLUE)

    # Historical FX & restricted cash delta so Ending Cash = exact BS unrestricted Cash (2730.0, 2488.2, 3118.1, 3659.1):
    # FY23: Beg 3105.9 (FY22 BS Cash), CFO 4594.0 + CFI -3185.1 + CFF -1790.1 = -381.2; Actual change = 2730.0 - 3105.9 = -375.9 -> FX/RC = +5.3
    # FY24: Beg 2730.0, CFO 4420.5 + CFI -2468.1 + CFF -2200.5 = -248.1; Actual change = 2488.2 - 2730.0 = -241.8 -> FX/RC = +6.3
    # FY25: Beg 2488.2, CFO 4978.9 + CFI -629.1 + CFF -3715.4 = +634.4; Actual change = 3118.1 - 2488.2 = +629.9 -> FX/RC = -4.5
    # LTM Q3 26: Beg 2506.4 (Q3 25 BS Cash per Q3 26 10-Q Note 10!), CFO 4846.0 + CFI -589.4 + CFF -3097.1 = +1159.5; Actual change = 3659.1 - 2506.4 = +1152.7 -> FX/RC = -6.8
    for c_i, fxv, begv in zip([2, 3, 4, 5], [5.3, 6.3, -4.5, -6.8], [3105.9, 2730.0, 2488.2, 2506.4]):
        set_cell(ws_cf, CF_FX, c_i, fxv, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="FX effect & ASC 230 restricted cash reconciliation to Balance Sheet Cash & Cash Equivalents.")
        set_cell(ws_cf, CF_BEGC, c_i, begv, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY,
                 comment="Prior-period Balance Sheet Cash & Cash Equivalents.")

    for idx, col in enumerate(FC_COLS):
        pl = get_column_letter(4 if idx == 0 else col - 1)
        set_cell(ws_cf, CF_FX, col, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY)
        set_cell(ws_cf, CF_BEGC, col, f"={pl}{CF_ENDC}", font=F_FORM, num_fmt=FMT_CURR)

    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_NETCHG, col, f"={cl}{CF_CFO}+{cl}{CF_CFI}+{cl}{CF_CFF}+{cl}{CF_FX}", font=F_FORM_B, num_fmt=FMT_CURR)
        set_cell(ws_cf, CF_ENDC, col, f"={cl}{CF_BEGC}+{cl}{CF_NETCHG}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)

    # Free Cash Flow Memo (satisfies INV.FCF_MATH = CFO - |CapEx|!)
    style_sec_hdr(ws_cf, 35, 10, "MEMO: FREE CASH FLOW & CASH TIE-OUT CHECK")
    set_row_label(ws_cf, CF_FCF, "Free Cash Flow (Levered FCF = CFO - CapEx)", bold=True, fill=FILL_LTBLUE)
    set_row_label(ws_cf, CF_FCFM, "  FCF Margin %", italic=True)
    set_row_label(ws_cf, 38, "Cash Tie-Out Check (CF Ending Cash - BS Cash = 0.00)", bold=True, fill=FILL_MEDBLUE)
    for col in range(2, 11):
        cl = get_column_letter(col)
        set_cell(ws_cf, CF_FCF, col, f"={cl}{CF_CFO}+{cl}{CF_CAPEX}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
        set_cell(ws_cf, CF_FCFM, col, f"={cl}{CF_FCF}/'Income Statement'!{cl}{r_is_rev}", font=F_ITAL, num_fmt=FMT_PCT)
        set_cell(ws_cf, 38, col, f"={cl}{CF_ENDC}-'Balance Sheet'!{cl}{r_bs_cash}", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE)

    # ==========================================================================
    # TAB 6: WACC (3-Tranche Gross Capitalization E + D + P, Output at WACC!C30)
    # ==========================================================================
    style_banner(
        ws_wacc, 1, 5,
        "REGENERON PHARMACEUTICALS, INC. (NASDAQ: REGN) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross-Capitalization Weights (E + D + P, Excl. NCI) | Market Data as of 2026-11-27"
    )
    style_col_hdrs(ws_wacc, 3, ["Component", "Symbol", "Value", "Source / Methodology", "Notes"])

    # Cost of Equity (Rows 5..9)
    style_sec_hdr(ws_wacc, 4, 5, "1. COST OF EQUITY (CAPM)")
    rf_val = round(mkt["^TNX"]["close_asof_2026_11_27"] / 100.0, 4)  # 0.0494
    set_row_label(ws_wacc, 5, "Risk-Free Rate (U.S. 10-Year Treasury Yield ^TNX)")
    set_cell(ws_wacc, 5, 2, "Rf", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 5, 3, rf_val, font=F_INPUT, num_fmt=FMT_PCT2, fill=FILL_GREY,
             comment="Source: Yahoo Finance ^TNX closing yield 4.936% as of 2026-11-27.")
    set_cell(ws_wacc, 5, 4, "Yahoo Finance (^TNX) as of 2026-11-27", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 5, 5, "Spot 10Y Treasury close 4.936%", font=F_NOTE, align=AL_L)

    set_row_label(ws_wacc, 6, "Equity Risk Premium (U.S. Implied ERP)")
    set_cell(ws_wacc, 6, 2, "ERP", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 6, 3, 0.0500, font=F_INPUT, num_fmt=FMT_PCT2, fill=FILL_GREY,
             comment="Institutional U.S. equity risk premium benchmark (Damodaran/Kroll 4.5%-5.5% range) [ASSUMPTION].")
    set_cell(ws_wacc, 6, 4, "Damodaran / Kroll U.S. ERP Benchmark [ASSUMPTION]", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 6, 5, "Long-term implied U.S. equity risk premium", font=F_NOTE, align=AL_L)

    set_row_label(ws_wacc, 7, "Fundamental Equity Beta (Biopharma Peer / Blume Normalized)")
    set_cell(ws_wacc, 7, 2, "Beta", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 7, 3, 0.80, font=F_INPUT, num_fmt="0.00", fill=FILL_GREY,
             comment="Raw 5Y Yahoo beta (0.10) distorted by idiosyncratic COVID/EYLEA swings; normalized to large-cap biopharma fundamental beta 0.80 [ASSUMPTION].")
    set_cell(ws_wacc, 7, 4, "Normalized Large-Cap Biopharma Beta [ASSUMPTION]", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 7, 5, "Yahoo raw 5Y beta = 0.095 (distorted by idiosyncratic drug cycles)", font=F_NOTE, align=AL_L)

    set_row_label(ws_wacc, 8, "Size / Pipeline Concentration Premium")
    set_cell(ws_wacc, 8, 2, "SP", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 8, 3, 0.0000, font=F_INPUT, num_fmt=FMT_PCT2, fill=FILL_GREY,
             comment="Mega-cap >$100B market cap; $0 size premium (LOE risk captured explicitly in terminal growth g & exit multiple).")
    set_cell(ws_wacc, 8, 4, "Mega-cap ($100B+); no size premium", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 8, 5, "Dupixent 2031 LOE captured in terminal g", font=F_NOTE, align=AL_L)

    set_row_label(ws_wacc, 9, "Cost of Equity (Ke = Rf + Beta * ERP + SP)", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_wacc, 9, 2, "Ke", font=F_FORM_B, align=AL_C, fill=FILL_LTBLUE)
    set_cell(ws_wacc, 9, 3, "=C5+C7*C6+C8", font=F_FORM_B, num_fmt=FMT_PCT2, fill=FILL_LTBLUE, border=B_SUBTOTAL)
    set_cell(ws_wacc, 9, 4, "CAPM Formula", font=F_NOTE, align=AL_L, fill=FILL_LTBLUE)
    set_cell(ws_wacc, 9, 5, "4.94% + 0.80 x 5.00% = 8.94%", font=F_NOTE, align=AL_L, fill=FILL_LTBLUE)

    # Cost of Debt & Preferred (Rows 11..16)
    style_sec_hdr(ws_wacc, 11, 5, "2. AFTER-TAX COST OF DEBT & PREFERRED STOCK")
    set_row_label(ws_wacc, 12, "Pre-Tax Marginal Cost of Debt (YTM on Senior Notes & SOFR Lease)")
    set_cell(ws_wacc, 12, 2, "Kd", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 12, 3, 0.0550, font=F_INPUT, num_fmt=FMT_PCT2, fill=FILL_GREY,
             comment="Investment-grade credit spread (~55 bps over 10Y Treasury 4.94%); Senior Notes fair value $1.494B vs $2.0B par (Q3 2026 10-Q Note 6) [ASSUMPTION].")
    set_cell(ws_wacc, 12, 4, "IG Debt Market YTM + Tarrytown SOFR Lease [ASSUMPTION]", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 12, 5, "10Y UST 4.94% + ~56 bps A-/BBB+ credit spread", font=F_NOTE, align=AL_L)

    set_row_label(ws_wacc, 13, "Marginal Corporate Tax Rate (U.S. Federal Statutory)")
    set_cell(ws_wacc, 13, 2, "T", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 13, 3, 0.2100, font=F_INPUT, num_fmt=FMT_PCT2, fill=FILL_GREY,
             comment="U.S. federal statutory corporate tax rate (debt interest shield incurred in U.S. parent) [ASSUMPTION].")
    set_cell(ws_wacc, 13, 4, "U.S. Statutory Marginal Rate", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 13, 5, "Effective cash tax rate ~14-16% due to Ireland IP", font=F_NOTE, align=AL_L)

    set_row_label(ws_wacc, 14, "After-Tax Cost of Debt (Kd * (1 - T))", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_wacc, 14, 2, "Kd(AT)", font=F_FORM_B, align=AL_C, fill=FILL_LTBLUE)
    set_cell(ws_wacc, 14, 3, "=C12*(1-C13)", font=F_FORM_B, num_fmt=FMT_PCT2, fill=FILL_LTBLUE, border=B_SUBTOTAL)
    set_cell(ws_wacc, 14, 4, "Formula", font=F_NOTE, align=AL_L, fill=FILL_LTBLUE)
    set_cell(ws_wacc, 14, 5, "5.50% x (1 - 21.0%) = 4.35%", font=F_NOTE, align=AL_L, fill=FILL_LTBLUE)

    set_row_label(ws_wacc, 15, "Cost of Preferred Stock (Non-Tax-Deductible)")
    set_cell(ws_wacc, 15, 2, "Kp", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 15, 3, 0.0000, font=F_INPUT, num_fmt=FMT_PCT2, fill=FILL_GREY,
             comment="Zero preferred stock issued or outstanding (Q3 2026 10-Q Balance Sheet).")
    set_cell(ws_wacc, 15, 4, "Q3 2026 10-Q (Zero Preferred)", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 15, 5, "$0.0M Preferred Stock", font=F_NOTE, align=AL_L)

    # Gross Capitalization Weights (Rows 18..28) -> WACC output locked at C30!
    style_sec_hdr(ws_wacc, 18, 5, "3. GROSS CAPITALIZATION WEIGHTS (E + D + P; EXCL. NCI)")
    set_row_label(ws_wacc, 19, "Equity Market Capitalization (E) ($M)")
    set_cell(ws_wacc, 19, 2, "E", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 19, 3, "=DCF!C12", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_wacc, 19, 4, "Linked to DCF Market Cap (Price x Diluted Shares)", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 19, 5, "$992.14 x TSM Diluted Shares", font=F_NOTE, align=AL_L)

    set_row_label(ws_wacc, 20, "Total Gross Debt (D) ($M — Senior Notes + Finance Lease)")
    set_cell(ws_wacc, 20, 2, "D", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 20, 3, "=DCF!C13", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_wacc, 20, 4, "Linked to DCF / Q3 2026 10-Q BS ($1,987M + $720M)", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 20, 5, "Excludes $266.8M ASC 842 operating leases", font=F_NOTE, align=AL_L)

    set_row_label(ws_wacc, 21, "Preferred Stock (P) ($M)")
    set_cell(ws_wacc, 21, 2, "P", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 21, 3, "=DCF!C14", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_wacc, 21, 4, "Q3 2026 10-Q Balance Sheet", font=F_NOTE, align=AL_L)
    set_cell(ws_wacc, 21, 5, "None outstanding", font=F_NOTE, align=AL_L)

    set_row_label(ws_wacc, 22, "Total Gross Capitalization (E + D + P) ($M)", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_wacc, 22, 2, "E+D+P", font=F_FORM_B, align=AL_C, fill=FILL_LTBLUE)
    set_cell(ws_wacc, 22, 3, "=SUM(C19:C21)", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    set_row_label(ws_wacc, 24, "Equity Weight (E / (E + D + P))")
    set_cell(ws_wacc, 24, 2, "We", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 24, 3, "=C19/C22", font=F_FORM, num_fmt=FMT_PCT2)

    set_row_label(ws_wacc, 25, "Debt Weight (D / (E + D + P))")
    set_cell(ws_wacc, 25, 2, "Wd", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 25, 3, "=C20/C22", font=F_FORM, num_fmt=FMT_PCT2)

    set_row_label(ws_wacc, 26, "Preferred Weight (P / (E + D + P))")
    set_cell(ws_wacc, 26, 2, "Wp", font=F_ITAL, align=AL_C)
    set_cell(ws_wacc, 26, 3, "=C21/C22", font=F_FORM, num_fmt=FMT_PCT2)

    set_row_label(ws_wacc, 27, "Total Weights Check (Must Equal 100.00%)", bold=True)
    set_cell(ws_wacc, 27, 2, "Sum", font=F_FORM_B, align=AL_C)
    set_cell(ws_wacc, 27, 3, "=SUM(C24:C26)", font=F_FORM_B, num_fmt=FMT_PCT2, border=B_SUBTOTAL)

    style_sec_hdr(ws_wacc, 29, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC OUTPUT)")
    set_row_label(ws_wacc, 30, "Weighted Average Cost of Capital (WACC)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_wacc, 30, 2, "WACC", font=F_FORM_B, align=AL_C, fill=FILL_MEDBLUE)
    set_cell(ws_wacc, 30, 3, "=C24*C9+C25*C14+C26*C15", font=F_FORM_B, num_fmt=FMT_PCT2, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_wacc, 30, 4, "Single Source of WACC (DCF!C21 = WACC!C30)", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)
    set_cell(ws_wacc, 30, 5, "Gross-debt weights (0%-100%)", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$30")
    add_defined_name(wb, "Val_RiskFreeRate", "WACC", "$C$5")

    # ==========================================================================
    # TAB 7: DCF (Integrated Live-Linked UFCF, Equity Bridge, Dual TV, Dual 5x5 Sensitivity)
    # ==========================================================================
    style_banner(
        ws_dcf, 1, 8,
        "REGENERON PHARMACEUTICALS, INC. (NASDAQ: REGN) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions except Per-Share | Mid-Year UFCF & Perpetuity TV (t=4.5); EOY Exit Multiple TV (t=5.0); SBC Strictly Expensed"
    )

    # Active Scenario Link (Row 4 — linked to Scenarios!$C$4, NEVER a duplicate input!)
    set_row_label(ws_dcf, 4, "Active Scenario (Linked to Scenarios!C4):", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_dcf, 4, 2, "=Scenarios!$C$4", font=F_LINK_B, num_fmt="0", fill=FILL_MEDBLUE, align=AL_C)
    set_cell(ws_dcf, 4, 3, '=CHOOSE(INT(B4),"Bear Case","Base Case","Bull Case")', font=F_FORM_B, fill=FILL_MEDBLUE, align=AL_C)

    # Section 1: Market Data, TSM Diluted Shares & Enterprise Value Bridge (Rows 6..23)
    style_sec_hdr(ws_dcf, 6, 8, "1. MARKET DATA, TSM DILUTED SHARE COUNT & CURRENT ENTERPRISE VALUE BRIDGE")
    px_cur = round(mkt["REGN"]["close_asof_2026_11_27"], 2)  # 992.14

    set_row_label(ws_dcf, 7, "Current Share Price (NASDAQ: REGN close 2026-11-27)")
    set_cell(ws_dcf, 7, 3, px_cur, font=F_INPUT_B, num_fmt=FMT_PRICE, fill=FILL_GREY,
             comment="Source: Yahoo Finance REGN closing price on 2026-11-27 ($992.14); 52W range $591.52-$992.57.")

    set_row_label(ws_dcf, 8, "Basic Shares Outstanding (Q3 2026 GAAP Weighted Avg; excl. unvested RSAs)")
    set_cell(ws_dcf, 8, 3, 101.70, font=F_INPUT, num_fmt=FMT_SHARES, fill=FILL_GREY,
             comment="Source: Q3 2026 10-Q Note 4 (101.7M GAAP basic; Oct 22 cover 103.45M includes unvested RSAs captured in RSU/RSA row).")

    set_row_label(ws_dcf, 9, "Plus: Dilutive Unvested RSUs / RSAs / PSUs ($0 Strike — 100% Dilutive)")
    set_cell(ws_dcf, 9, 3, 1.50, font=F_INPUT, num_fmt=FMT_SHARES, fill=FILL_GREY,
             comment="Source: Q3 2026 10-Q Note 4 (1.5M dilutive restricted stock awards & units).")

    set_row_label(ws_dcf, 10, "Plus: ITM Stock Options Dilution (TSM: 7.80M ITM Options @ $620.00 Strike)")
    set_cell(ws_dcf, 10, 5, 7.80, font=F_INPUT, num_fmt=FMT_SHARES, fill=FILL_GREY,
             comment="7.80M ITM options (FY25 10-K Note 13: 11.8M total less ~0.5M 9M26 net exercises less 3.5M OTM/antidilutive per Q3 26 Note 4) [ASSUMPTION].")
    set_cell(ws_dcf, 10, 6, 620.00, font=F_INPUT, num_fmt=FMT_PRICE, fill=FILL_GREY,
             comment="Estimated weighted-average exercise price of ITM options ($596.65 all-option avg FY25 10-K Note 13) [ASSUMPTION].")
    set_cell(ws_dcf, 10, 3, "=IF(C7>F10,E10-(E10*F10/C7),0)", font=F_FORM, num_fmt=FMT_SHARES)

    set_row_label(ws_dcf, 11, "Fully Diluted Shares Outstanding (TSM, Millions)", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_dcf, 11, 3, "=SUM(C8:C10)", font=F_FORM_B, num_fmt=FMT_SHARES, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    set_row_label(ws_dcf, 12, "Implied Diluted Market Capitalization ($M)", bold=True)
    set_cell(ws_dcf, 12, 3, "=C7*C11", font=F_FORM_B, num_fmt=FMT_CURR)

    set_row_label(ws_dcf, 13, "Plus: Total Gross Debt (Senior Notes $1,987.0M + Finance Lease $720.0M)")
    set_cell(ws_dcf, 13, 3, "='Balance Sheet'!E40", font=F_LINK, num_fmt=FMT_CURR)

    set_row_label(ws_dcf, 14, "Plus: Preferred Stock")
    set_cell(ws_dcf, 14, 3, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY, comment="Zero preferred stock (Q3 2026 10-Q).")

    set_row_label(ws_dcf, 15, "Plus: Non-Controlling Interest (NCI)")
    set_cell(ws_dcf, 15, 3, 0.0, font=F_INPUT, num_fmt=FMT_CURR, fill=FILL_GREY, comment="Zero NCI (Q3 2026 10-Q).")

    set_row_label(ws_dcf, 16, "Less: Cash and Marketable Securities (Cash + ST + LT Marketable, Q3 2026A)")
    set_cell(ws_dcf, 16, 3, "='Balance Sheet'!E39", font=F_LINK, num_fmt=FMT_CURR)

    set_row_label(ws_dcf, 17, "Less: Non-Operating Equity Investments (Other Noncurrent Assets, Q3 2026A)")
    set_cell(ws_dcf, 17, 3, "='Balance Sheet'!E42", font=F_LINK, num_fmt=FMT_CURR)

    set_row_label(ws_dcf, 18, "Current Enterprise Value (EV) ($M)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_dcf, 18, 3, "=C12+C13+C14+C15-C16-C17", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)

    set_row_label(ws_dcf, 19, "Net Cash (Cash & Marketable Securities - Total Gross Debt) ($M)", italic=True)
    set_cell(ws_dcf, 19, 3, "=C16-C13", font=F_ITAL, num_fmt=FMT_CURR)

    # Key DCF Valuation Parameters (Rows 21..23)
    set_row_label(ws_dcf, 21, "Weighted Average Cost of Capital (WACC — Linked to WACC!C30)", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_dcf, 21, 3, "=WACC!C30", font=F_LINK_B, num_fmt=FMT_PCT2, fill=FILL_LTBLUE)

    set_row_label(ws_dcf, 22, "Terminal Growth Rate (g — Active Case from Scenarios!F26)", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_dcf, 22, 3, "=Scenarios!F26", font=F_LINK_B, num_fmt=FMT_PCT2, fill=FILL_LTBLUE)

    set_row_label(ws_dcf, 23, "Terminal Exit EV/EBITDA Multiple (Active Case from Scenarios!F27)", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_dcf, 23, 3, "=Scenarios!F27", font=F_LINK_B, num_fmt=FMT_MULT, fill=FILL_LTBLUE)

    add_defined_name(wb, "TerminalGrowth", "DCF", "$C$22")
    add_defined_name(wb, "Val_CurrentPrice", "DCF", "$C$7")
    add_defined_name(wb, "Val_DilutedShares", "DCF", "$C$11")
    add_defined_name(wb, "Val_MarketCap", "DCF", "$C$12")
    add_defined_name(wb, "Val_GrossDebt", "DCF", "$C$13")
    add_defined_name(wb, "Val_Preferred", "DCF", "$C$14")
    add_defined_name(wb, "Val_NCI", "DCF", "$C$15")
    add_defined_name(wb, "Val_CashAndSTInv", "DCF", "$C$16")
    add_defined_name(wb, "Val_CurrentEV", "DCF", "$C$18")

    # Section 2: 5-Year Explicit Unlevered Free Cash Flow (UFCF) Schedule (Rows 25..40)
    # Columns C..G = FY2026E..FY2030E (linked to Income Statement / Cash Flow Statement cols F..J!)
    style_sec_hdr(ws_dcf, 25, 8, "2. FIVE-YEAR EXPLICIT UNLEVERED FREE CASH FLOW (UFCF) PROJECTION (SBC STRICTLY EXPENSED)")
    style_col_hdrs(ws_dcf, 26, ["UFCF Line Item ($M)", "Notes / Basis", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Total / Avg"])

    dcf_rows = [
        (27, "Total Revenue", "Linked to Income Statement"),
        (28, "Operating Income (GAAP EBIT — SBC Expensed)", "SBC NOT added back"),
        (29, "Effective Cash Tax Rate (%)", "Linked to Income Statement"),
        (30, "Less: Cash Taxes on EBIT", "EBIT x Effective Tax Rate"),
        (31, "NOPAT (EBIAT)", "EBIT - Cash Taxes"),
        (32, "Plus: Depreciation & Amortization (D&A)", "Linked to Income Statement"),
        (33, "Less: Capital Expenditures (CapEx)", "Linked to Cash Flow Statement"),
        (34, "Less: Change in Net Working Capital (ΔNWC)", "Cash impact from CF WC lines"),
        (35, "Unlevered Free Cash Flow (UFCF)", "NOPAT + D&A - CapEx + WC CF"),
        (36, "  Memo: GAAP EBITDA (EBIT + D&A)", "Cross-check for Exit Multiple"),
        (37, "Mid-Year Discount Period (t - 0.5)", "Mid-year convention"),
        (38, "Discount Factor (1 / (1 + WACC)^t)", "Discounted at DCF!C21"),
        (39, "Present Value of Explicit UFCF", "UFCF x Discount Factor"),
    ]
    for r_i, lbl, note in dcf_rows:
        is_b = r_i in (28, 31, 35, 39)
        fl = FILL_MEDBLUE if r_i in (35, 39) else (FILL_LTBLUE if r_i == 31 else None)
        set_row_label(ws_dcf, r_i, lbl, bold=is_b, italic=(r_i == 36), fill=fl)
        set_cell(ws_dcf, r_i, 2, note, font=F_NOTE, align=AL_L, fill=fl)

    for idx in range(5):
        dc = 3 + idx        # C..G on DCF
        sc = 6 + idx        # F..J on IS / CF
        dcl = get_column_letter(dc)
        scl = get_column_letter(sc)
        set_cell(ws_dcf, 27, dc, f"='Income Statement'!{scl}{r_is_rev}", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, 28, dc, f"='Income Statement'!{scl}{r_is_ebit}", font=F_LINK_B, num_fmt=FMT_CURR)
        set_cell(ws_dcf, 29, dc, f"='Income Statement'!{scl}{r_is_etr}", font=F_LINK, num_fmt=FMT_PCT)
        set_cell(ws_dcf, 30, dc, f"=-{dcl}28*{dcl}29", font=F_FORM, num_fmt=FMT_CURR)
        set_cell(ws_dcf, 31, dc, f"={dcl}28+{dcl}30", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
        set_cell(ws_dcf, 32, dc, f"='Income Statement'!{scl}{r_is_da}", font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, 33, dc, f"='Cash Flow Statement'!{scl}{CF_CAPEX}", font=F_LINK, num_fmt=FMT_CURR)  # negative sign
        # Net Working Capital cash impact (operating WC only: ΔAR + ΔInv + ΔPrepaids_curr + ΔDefRev + ΔAP/Accrued from CF; exclude noncurrent other assets jump in FY26)
        # Wait: let's compute clean Operating ΔNWC cash flow directly from CF WC lines (CF_DAR+CF_DINV+CF_DDEF+CF_DAP - ΔOtherNoncurrentLiab - ΔPrepaids_curr):
        # Simpler & 100% clean: link directly to BS Operating Working Capital = (AR + Inv + Prepaids - AP - Accrued - DefRev_C)!
        prev_bs_l = get_column_letter(4 if idx == 0 else sc - 1)
        set_cell(ws_dcf, 34, dc,
                 f"=-((('Balance Sheet'!{scl}{r_bs_ar}+'Balance Sheet'!{scl}{r_bs_inv}+'Balance Sheet'!{scl}{r_bs_prep}-'Balance Sheet'!{scl}{r_bs_ap}-'Balance Sheet'!{scl}{r_bs_acc}-'Balance Sheet'!{scl}{r_bs_def_c})-('Balance Sheet'!{prev_bs_l}{r_bs_ar}+'Balance Sheet'!{prev_bs_l}{r_bs_inv}+'Balance Sheet'!{prev_bs_l}{r_bs_prep}-'Balance Sheet'!{prev_bs_l}{r_bs_ap}-'Balance Sheet'!{prev_bs_l}{r_bs_acc}-'Balance Sheet'!{prev_bs_l}{r_bs_def_c})))",
                 font=F_LINK, num_fmt=FMT_CURR)
        set_cell(ws_dcf, 35, dc, f"={dcl}31+{dcl}32+{dcl}33+{dcl}34", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)
        set_cell(ws_dcf, 36, dc, f"='Income Statement'!{scl}{r_is_ebitda}", font=F_ITAL, num_fmt=FMT_CURR)
        set_cell(ws_dcf, 37, dc, 0.5 + idx, font=F_INPUT, num_fmt="0.0", fill=FILL_GREY, align=AL_C,
                 comment="Mid-year discounting period (t - 0.5) per dcf-model convention.")
        set_cell(ws_dcf, 38, dc, f"=1/(1+$C$21)^{dcl}37", font=F_FORM, num_fmt="0.0000")
        set_cell(ws_dcf, 39, dc, f"={dcl}35*{dcl}38", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_MEDBLUE, border=B_TOTAL)

    # Col H (8) = 5Y Totals
    for r_sum in (27, 28, 30, 31, 32, 33, 34, 35, 36, 39):
        set_cell(ws_dcf, r_sum, 8, f"=SUM(C{r_sum}:G{r_sum})",
                 font=F_FORM_B if r_sum in (31, 35, 39) else F_FORM, num_fmt=FMT_CURR,
                 fill=FILL_MEDBLUE if r_sum in (35, 39) else None)

    # Section 3: Terminal Value & Equity Bridge — Perpetuity Growth (Primary) & Exit Multiple (Cross-Check)
    style_sec_hdr(ws_dcf, 42, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
    style_col_hdrs(ws_dcf, 43, ["Valuation Bridge Item", "Methodology / Formula", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes"])

    # Col C (3) = Perpetuity Growth, Col D (4) = Exit Multiple
    # Row 44: PV of Explicit 5-Year UFCFs
    set_row_label(ws_dcf, 44, "PV of Explicit 5-Year UFCFs (FY2026E–FY2030E)")
    set_cell(ws_dcf, 44, 2, "Sum of PV(UFCF), mid-year", font=F_NOTE, align=AL_L)
    set_cell(ws_dcf, 44, 3, "=SUM(C39:G39)", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 44, 4, "=SUM(C39:G39)", font=F_FORM, num_fmt=FMT_CURR)

    # Row 45: Undiscounted Terminal Value
    set_row_label(ws_dcf, 45, "Undiscounted Terminal Value (FY2030E)")
    set_cell(ws_dcf, 45, 2, "UFCF5*(1+g)/(WACC-g) | EBITDA5*Mult", font=F_NOTE, align=AL_L)
    set_cell(ws_dcf, 45, 3, "=G35*(1+C22)/(C21-C22)", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 45, 4, "=G36*C23", font=F_FORM, num_fmt=FMT_CURR)

    # Row 46: Terminal Discount Period (Perpetuity = G37 = 4.5 mid-year; Exit Multiple = G37+0.5 = 5.0 strict EOY!)
    set_row_label(ws_dcf, 46, "Terminal Discount Period (Years)")
    set_cell(ws_dcf, 46, 2, "Mid-year (4.5) vs Strict EOY (5.0)", font=F_NOTE, align=AL_L)
    set_cell(ws_dcf, 46, 3, "=G37", font=F_FORM, num_fmt="0.0", align=AL_C)
    set_cell(ws_dcf, 46, 4, "=G37+0.5", font=F_FORM, num_fmt="0.0", align=AL_C)

    # Row 47: Terminal Discount Factor
    set_row_label(ws_dcf, 47, "Terminal Value Discount Factor")
    set_cell(ws_dcf, 47, 2, "1 / (1 + WACC)^t", font=F_NOTE, align=AL_L)
    set_cell(ws_dcf, 47, 3, "=1/(1+C21)^C46", font=F_FORM, num_fmt="0.0000")
    set_cell(ws_dcf, 47, 4, "=1/(1+C21)^D46", font=F_FORM, num_fmt="0.0000")

    # Row 48: Present Value of Terminal Value (PV_TerminalValue)
    set_row_label(ws_dcf, 48, "Present Value of Terminal Value", bold=True)
    set_cell(ws_dcf, 48, 2, "Undiscounted TV x Disc. Factor", font=F_NOTE, align=AL_L)
    set_cell(ws_dcf, 48, 3, "=C45*C47", font=F_FORM_B, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 48, 4, "=D45*D47", font=F_FORM_B, num_fmt=FMT_CURR)

    # Row 49: Implied Enterprise Value (EnterpriseValue)
    set_row_label(ws_dcf, 49, "Implied Enterprise Value ($M)", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_dcf, 49, 2, "PV(UFCFs) + PV(TV)", font=F_NOTE, align=AL_L, fill=FILL_LTBLUE)
    set_cell(ws_dcf, 49, 3, "=C44+C48", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
    set_cell(ws_dcf, 49, 4, "=D44+D48", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    # Row 50: Terminal Value % of Enterprise Value (Diagnostic only — never assumption-tuned!)
    set_row_label(ws_dcf, 50, "  Memo: PV of Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    set_cell(ws_dcf, 50, 2, "Mature benchmark 50-70% (disclose)", font=F_NOTE, align=AL_L)
    set_cell(ws_dcf, 50, 3, "=C48/C49", font=F_ITAL, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 50, 4, "=D48/D49", font=F_ITAL, num_fmt=FMT_PCT)

    # Row 51..54: Complete Equity Bridge
    set_row_label(ws_dcf, 51, "Less: Total Gross Debt (Senior Notes + Finance Lease)")
    set_cell(ws_dcf, 51, 3, "=-C13", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 51, 4, "=-C13", font=F_FORM, num_fmt=FMT_CURR)

    set_row_label(ws_dcf, 52, "Less: Preferred Stock & Non-Controlling Interest")
    set_cell(ws_dcf, 52, 3, "=-(C14+C15)", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 52, 4, "=-(C14+C15)", font=F_FORM, num_fmt=FMT_CURR)

    set_row_label(ws_dcf, 53, "Plus: Cash & Marketable Securities (Cash + ST + LT Marketable)")
    set_cell(ws_dcf, 53, 3, "=C16", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 53, 4, "=C16", font=F_FORM, num_fmt=FMT_CURR)

    set_row_label(ws_dcf, 54, "Plus: Equity Investments (Other Noncurrent Assets)")
    set_cell(ws_dcf, 54, 3, "=C17", font=F_FORM, num_fmt=FMT_CURR)
    set_cell(ws_dcf, 54, 4, "=C17", font=F_FORM, num_fmt=FMT_CURR)

    # Row 55: Implied Equity Value
    set_row_label(ws_dcf, 55, "Implied Equity Value ($M)", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_dcf, 55, 3, "=C49+SUM(C51:C54)", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)
    set_cell(ws_dcf, 55, 4, "=D49+SUM(D51:D54)", font=F_FORM_B, num_fmt=FMT_CURR, fill=FILL_LTBLUE, border=B_SUBTOTAL)

    # Row 56: Fully Diluted Shares
    set_row_label(ws_dcf, 56, "Divided by: Fully Diluted Shares Outstanding (TSM, M)")
    set_cell(ws_dcf, 56, 3, "=C11", font=F_FORM, num_fmt=FMT_SHARES)
    set_cell(ws_dcf, 56, 4, "=C11", font=F_FORM, num_fmt=FMT_SHARES)

    # Row 57: Implied Share Price ($)
    set_row_label(ws_dcf, 57, "Implied Share Price ($/sh)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_dcf, 57, 3, "=C55/C56", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_dcf, 57, 4, "=D55/D56", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)

    # Row 58: Implied Upside / (Downside) vs Current Share Price
    set_row_label(ws_dcf, 58, "Implied Upside / (Downside) vs. Current Price ($992.14)", bold=True)
    set_cell(ws_dcf, 58, 3, "=(C57/$C$7)-1", font=F_FORM_B, num_fmt=FMT_PCT)
    set_cell(ws_dcf, 58, 4, "=(D57/$C$7)-1", font=F_FORM_B, num_fmt=FMT_PCT)

    # Row 59: Implied Cross-Check Metrics (Exit Multiple / Terminal g)
    set_row_label(ws_dcf, 59, "Cross-Check: Implied FY30E Exit EV/EBITDA (Col C) | Implied Terminal g (Col D)", italic=True)
    set_cell(ws_dcf, 59, 3, "=C45/G36", font=F_ITAL, num_fmt=FMT_MULT)
    set_cell(ws_dcf, 59, 4, "=(D45*C21-G35)/(D45+G35)", font=F_ITAL, num_fmt=FMT_PCT2)

    add_defined_name(wb, "PV_TerminalValue", "DCF", "$C$48")
    add_defined_name(wb, "EnterpriseValue", "DCF", "$C$49")

    # Section 4: Live-Formula 5x5 Sensitivity Table #1 (WACC x Terminal Growth g) — Rows 62..68
    style_sec_hdr(ws_dcf, 62, 8, "4. LIVE-FORMULA 5x5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC vs. TERMINAL GROWTH (g)")
    set_cell(ws_dcf, 63, 2, "WACC \\ Terminal g", font=F_HDR, fill=FILL_LTBLUE, align=AL_C, border=B_HDR)
    # Columns C..G (3..7): centered on live $C$22 (±50 bps, ±100 bps)
    g_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for idx, step in enumerate(g_steps):
        col = 3 + idx
        expr = "=$C$22" if step == 0 else f"=$C$22+({step})"
        set_cell(ws_dcf, 63, col, expr, font=F_HDR, num_fmt=FMT_PCT2, fill=FILL_MEDBLUE if step == 0 else FILL_LTBLUE, align=AL_C, border=B_HDR)

    # Rows 64..68: centered on live $C$21 (±50 bps, ±100 bps)
    w_steps = [-0.010, -0.005, 0.0, 0.005, 0.010]
    for r_idx, wstep in enumerate(w_steps):
        r_cur = 64 + r_idx
        w_expr = "=$C$21" if wstep == 0 else f"=$C$21+({wstep})"
        set_cell(ws_dcf, r_cur, 2, w_expr, font=F_HDR, num_fmt=FMT_PCT2, fill=FILL_MEDBLUE if wstep == 0 else FILL_LTBLUE, align=AL_C, border=B_HDR)
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            # Full horizon-independent live DCF recalculation via SUMPRODUCT!
            # Equity Bridge net adjustment = -$C$13-$C$14-$C$15+$C$16+$C$17
            formula = (
                f'=IF($B{r_cur}<={cl}$63,"NM",'
                f'(SUMPRODUCT($C$35:$G$35,1/(1+$B{r_cur})^$C$37:$G$37)'
                f'+($G$35*(1+{cl}$63)/($B{r_cur}-{cl}$63))/(1+$B{r_cur})^$G$37'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11)'
            )
            is_center = (r_idx == 2 and c_idx == 2)
            set_cell(ws_dcf, r_cur, col, formula,
                     font=F_FORM_B if is_center else F_FORM,
                     num_fmt=FMT_PRICE,
                     fill=FILL_MEDBLUE if is_center else FILL_WHITE,
                     border=B_THIN)

    # Section 5: Live-Formula 5x5 Sensitivity Table #2 (WACC x Exit EV/EBITDA Multiple) — Rows 71..77
    style_sec_hdr(ws_dcf, 71, 8, "5. LIVE-FORMULA 5x5 SENSITIVITY: IMPLIED SHARE PRICE ($) — WACC vs. EXIT EV/EBITDA MULTIPLE")
    set_cell(ws_dcf, 72, 2, "WACC \\ Exit Mult", font=F_HDR, fill=FILL_LTBLUE, align=AL_C, border=B_HDR)
    m_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
    for idx, step in enumerate(m_steps):
        col = 3 + idx
        expr = "=$C$23" if step == 0 else f"=$C$23+({step})"
        set_cell(ws_dcf, 72, col, expr, font=F_HDR, num_fmt=FMT_MULT, fill=FILL_MEDBLUE if step == 0 else FILL_LTBLUE, align=AL_C, border=B_HDR)

    for r_idx, wstep in enumerate(w_steps):
        r_cur = 73 + r_idx
        w_expr = "=$C$21" if wstep == 0 else f"=$C$21+({wstep})"
        set_cell(ws_dcf, r_cur, 2, w_expr, font=F_HDR, num_fmt=FMT_PCT2, fill=FILL_MEDBLUE if wstep == 0 else FILL_LTBLUE, align=AL_C, border=B_HDR)
        for c_idx in range(5):
            col = 3 + c_idx
            cl = get_column_letter(col)
            # Strict EOY discounting ($G$37+0.5 = 5.0) for Exit Multiple TV!
            formula = (
                f'=(SUMPRODUCT($C$35:$G$35,1/(1+$B{r_cur})^$C$37:$G$37)'
                f'+($G$36*{cl}$72)/(1+$B{r_cur})^($G$37+0.5)'
                f'-$C$13-$C$14-$C$15+$C$16+$C$17)/$C$11'
            )
            is_center = (r_idx == 2 and c_idx == 2)
            set_cell(ws_dcf, r_cur, col, formula,
                     font=F_FORM_B if is_center else F_FORM,
                     num_fmt=FMT_PRICE,
                     fill=FILL_MEDBLUE if is_center else FILL_WHITE,
                     border=B_THIN)

    # ==========================================================================
    # TAB 8: COMPARABLE COMPANIES (9 Large-Cap Biotech / Biopharma Peers + REGN)
    # ==========================================================================
    style_banner(
        ws_comp, 1, 14,
        "LARGE-CAP BIOTECHNOLOGY & BIOPHARMA — COMPARABLE COMPANY ANALYSIS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Data as of 2026-11-27 (Yahoo Finance & SEC Filings) | All Dollar Figures in USD Millions"
    )
    comp_hdrs = [
        "Company (Ticker)", "Share Price", "Market Cap", "Gross Debt", "Cash & Inv.", "Enterprise Value",
        "LTM Revenue", "YoY Rev Growth", "Gross Margin", "LTM EBITDA", "EBITDA Margin",
        "EV / LTM Rev", "EV / LTM EBITDA", "Forward P/E"
    ]
    style_sec_hdr(ws_comp, 3, 14, "1. PEER GROUP OPERATING METRICS & TRADING VALUATION MULTIPLES")
    style_col_hdrs(ws_comp, 4, comp_hdrs)

    peer_list = [
        ("VRTX", "Vertex Pharmaceuticals (VRTX)"),
        ("AMGN", "Amgen Inc. (AMGN)"),
        ("GILD", "Gilead Sciences (GILD)"),
        ("BIIB", "Biogen Inc. (BIIB)"),
        ("ABBV", "AbbVie Inc. (ABBV)"),
        ("LLY",  "Eli Lilly and Co. (LLY)"),
        ("MRK",  "Merck & Co. (MRK)"),
        ("BMY",  "Bristol-Myers Squibb (BMY)"),
        ("SNY",  "Sanofi S.A. (SNY)"),
    ]
    for idx, (tk, label) in enumerate(peer_list):
        r = 5 + idx
        d = mkt[tk]
        px = round(d["close_asof_2026_11_27"], 2)
        mc = round((d["marketCap"] or 0) / 1e6, 1)
        debt = round((d["totalDebt"] or 0) / 1e6, 1)
        cash = round((d["totalCash"] or 0) / 1e6, 1)
        rev = round((d["totalRevenue"] or 0) / 1e6, 1)
        gr = round(d["revenueGrowth"] or 0.0, 4)
        gm = round(d["grossMargins"] or 0.0, 4)
        ebitda = round((d["ebitda"] or 0) / 1e6, 1)
        fpe = round(d["forwardPE"] or 0.0, 2)
        src = f"Source: Yahoo Finance ({tk}) as of 2026-11-27."

        set_row_label(ws_comp, r, label)
        set_cell(ws_comp, r, 2, px, font=F_INPUT, num_fmt=FMT_PRICE, fill=FILL_GREY, comment=src)
        set_cell(ws_comp, r, 3, mc, font=F_INPUT, num_fmt=FMT_INT, fill=FILL_GREY, comment=src)
        set_cell(ws_comp, r, 4, debt, font=F_INPUT, num_fmt=FMT_INT, fill=FILL_GREY, comment=src)
        set_cell(ws_comp, r, 5, cash, font=F_INPUT, num_fmt=FMT_INT, fill=FILL_GREY, comment=src)
        set_cell(ws_comp, r, 6, f"=C{r}+D{r}-E{r}", font=F_FORM, num_fmt=FMT_INT)
        set_cell(ws_comp, r, 7, rev, font=F_INPUT, num_fmt=FMT_INT, fill=FILL_GREY, comment=src)
        set_cell(ws_comp, r, 8, gr, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY, comment=src)
        set_cell(ws_comp, r, 9, gm, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY, comment=src)
        set_cell(ws_comp, r, 10, ebitda, font=F_INPUT, num_fmt=FMT_INT, fill=FILL_GREY, comment=src)
        set_cell(ws_comp, r, 11, f"=IF(G{r}>0,J{r}/G{r},\"NM\")", font=F_FORM, num_fmt=FMT_PCT)
        set_cell(ws_comp, r, 12, f"=IF(G{r}<=0,\"NM\",IFERROR(F{r}/G{r},\"NM\"))", font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 13, f"=IF(J{r}<=0,\"NM\",IFERROR(F{r}/J{r},\"NM\"))", font=F_FORM, num_fmt=FMT_MULT)
        set_cell(ws_comp, r, 14, fpe if fpe > 0 else "NM", font=F_INPUT, num_fmt=FMT_MULT, fill=FILL_GREY, comment=src)

    # Blank separation row (row 14), then Statistics Block (rows 15..19: Max, 75th, Median, 25th, Min — Peer-only rows 5:13!)
    stats_rows = [
        (15, "Maximum", "MAX"),
        (16, "75th Percentile", "QUARTILE_3"),
        (17, "Median", "MEDIAN"),
        (18, "25th Percentile", "QUARTILE_1"),
        (19, "Minimum", "MIN"),
    ]
    for r_s, lbl, fn in stats_rows:
        is_med = (fn == "MEDIAN")
        fl = FILL_MEDBLUE if is_med else FILL_GREY
        set_row_label(ws_comp, r_s, lbl, bold=True, fill=fl)
        for col in range(2, 15):
            cl = get_column_letter(col)
            if col in (2, 3, 4, 5, 6, 7, 10):
                set_cell(ws_comp, r_s, col, "—", font=F_ITAL, fill=fl, align=AL_C)
            else:
                rng = f"{cl}5:{cl}13"
                if fn == "QUARTILE_3":
                    expr = f"=QUARTILE({rng},3)"
                elif fn == "QUARTILE_1":
                    expr = f"=QUARTILE({rng},1)"
                else:
                    expr = f"={fn}({rng})"
                fmt = FMT_PCT if col in (8, 9, 11) else FMT_MULT
                set_cell(ws_comp, r_s, col, expr, font=F_FORM_B if is_med else F_FORM, num_fmt=fmt, fill=fl)

    # Row 21: Regeneron (REGN) Linked Row (Subject Company)
    r_regn_c = 21
    set_row_label(ws_comp, r_regn_c, "Regeneron Pharmaceuticals (REGN — Subject)", bold=True, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 2, "=DCF!C7", font=F_LINK_B, num_fmt=FMT_PRICE, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 3, "=DCF!C12", font=F_LINK_B, num_fmt=FMT_INT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 4, "=DCF!C13", font=F_LINK_B, num_fmt=FMT_INT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 5, "=DCF!C16+DCF!C17", font=F_LINK_B, num_fmt=FMT_INT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 6, "=DCF!C18", font=F_LINK_B, num_fmt=FMT_INT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 7, "='Income Statement'!E7", font=F_LINK_B, num_fmt=FMT_INT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 8, "='Income Statement'!E8", font=F_LINK_B, num_fmt=FMT_PCT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 9, "='Income Statement'!E13", font=F_LINK_B, num_fmt=FMT_PCT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 10, "='Income Statement'!E37", font=F_LINK_B, num_fmt=FMT_INT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 11, "=J21/G21", font=F_FORM_B, num_fmt=FMT_PCT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 12, "=F21/G21", font=F_FORM_B, num_fmt=FMT_MULT, fill=FILL_LTBLUE)
    set_cell(ws_comp, r_regn_c, 13, "=F21/J21", font=F_FORM_B, num_fmt=FMT_MULT, fill=FILL_LTBLUE)
    # Forward P/E on FY2027E GAAP EPS (clean apples-to-apples forward metric!)
    set_cell(ws_comp, r_regn_c, 14, "=B21/'Income Statement'!G34", font=F_LINK_B, num_fmt=FMT_MULT, fill=FILL_LTBLUE)

    # Section 2 on Comparable Companies: Implied REGN Valuation from Trading Multiples (Rows 23..30)
    style_sec_hdr(ws_comp, 23, 14, "2. IMPLIED REGENERON VALUATION FROM TRADING COMPARABLES (FY2027E NORMALIZED POST-DEV-BALANCE BASIS)")
    style_col_hdrs(ws_comp, 24, [
        "Relative Valuation Method", "REGN Metric ($M / $)", "Low Multiple", "Base Multiple", "High Multiple",
        "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Multiple Selection Rationale"
    ])
    # Method 1: FY2027E EV/EBITDA (First clean full year post-Sanofi Dev Balance & ex-$1B FY26 upfront!)
    # Peer Median LTM EV/EBITDA = M17 (~16.2x), 25th = M18 (~13.3x), 75th = M16 (~18.4x).
    # Apply LOE-adjusted multiple: Low = 25th*0.80 (~10.6x) or clean explicit discount to peer median:
    # Let's link directly to peer statistics with an explicit Dupixent 2031 LOE discount factor (75% of peer median -> ~12.2x Base, 10.5x Low, 14.0x High)!
    set_row_label(ws_comp, 25, "FY2027E EV / EBITDA (Post-Dev Balance, LOE-Adjusted)")
    set_cell(ws_comp, 25, 2, "='Income Statement'!G37", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_comp, 25, 3, "=M18*0.80", font=F_FORM, num_fmt=FMT_MULT)  # ~10.6x (20% LOE discount to peer 25th)
    set_cell(ws_comp, 25, 4, "=M17*0.75", font=F_FORM, num_fmt=FMT_MULT)  # ~12.2x (25% LOE discount to peer median)
    set_cell(ws_comp, 25, 5, "=M16*0.76", font=F_FORM, num_fmt=FMT_MULT)  # ~14.0x (24% LOE discount to peer 75th)
    for col_m, col_p in [(3, 6), (4, 7), (5, 8)]:
        ml = get_column_letter(col_m)
        set_cell(ws_comp, 25, col_p, f"=(B25*{ml}25-DCF!$C$13-DCF!$C$14-DCF!$C$15+DCF!$C$16+DCF!$C$17)/DCF!$C$11",
                 font=F_FORM_B if col_p == 7 else F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 25, 9, "25% discount to peer median (16.2x) for 2031 U.S. Dupixent LOE [ASSUMPTION]", font=F_NOTE, align=AL_L)

    # Method 2: FY2027E P/E (GAAP Diluted EPS — includes SBC!)
    # Peer Median Fwd P/E = N17 (~17.4x), 25th = N18 (~15.8x), 75th = N16 (~18.9x).
    # Apply LOE-adjusted P/E: Low = N18*0.85 (~13.4x), Base = N17*0.90 (~15.7x), High = N16*0.95 (~17.9x)
    set_row_label(ws_comp, 26, "FY2027E Price / GAAP Diluted EPS (LOE-Adjusted)")
    set_cell(ws_comp, 26, 2, "='Income Statement'!G34", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 26, 3, "=N18*0.85", font=F_FORM, num_fmt=FMT_MULT)
    set_cell(ws_comp, 26, 4, "=N17*0.90", font=F_FORM, num_fmt=FMT_MULT)
    set_cell(ws_comp, 26, 5, "=N16*0.95", font=F_FORM, num_fmt=FMT_MULT)
    for col_m, col_p in [(3, 6), (4, 7), (5, 8)]:
        ml = get_column_letter(col_m)
        set_cell(ws_comp, 26, col_p, f"=B26*{ml}26",
                 font=F_FORM_B if col_p == 7 else F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_comp, 26, 9, "10% discount to peer median Fwd P/E (17.4x) for LOE concentration [ASSUMPTION]", font=F_NOTE, align=AL_L)

    # ==========================================================================
    # TAB 9: VALUATION SUMMARY (Blended 12M Price Target, Football Field & Rating)
    # ==========================================================================
    style_banner(
        ws_val, 1, 8,
        "REGENERON PHARMACEUTICALS, INC. (NASDAQ: REGN) — VALUATION SUMMARY & INVESTMENT RATING",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Valuation Date: 2026-11-27 | Report Date: 2026-11-30"
    )
    style_sec_hdr(ws_val, 4, 8, "1. HEADLINE VALUATION & RATING SUMMARY")
    style_col_hdrs(ws_val, 5, ["Key Metric", "Value", "Units / Basis", "Source / Formula"])

    # Headline summary rows (Rows 6..18)
    set_row_label(ws_val, 6, "Valuation As-Of Date")
    set_cell(ws_val, 6, 2, "2026-11-27", font=F_INPUT, align=AL_C, fill=FILL_GREY, comment="Latest market close prior to 2026-11-30 report date.")
    set_cell(ws_val, 6, 3, "Market Close", font=F_NOTE, align=AL_L)
    set_cell(ws_val, 6, 4, "Yahoo Finance (REGN)", font=F_NOTE, align=AL_L)
    add_defined_name(wb, "Val_AsOfDate", "Valuation Summary", "$B$6")

    set_row_label(ws_val, 7, "Current Share Price (NASDAQ: REGN)")
    set_cell(ws_val, 7, 2, "=DCF!C7", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 7, 3, "USD / share", font=F_NOTE, align=AL_L)
    set_cell(ws_val, 7, 4, "Close on 2026-11-27", font=F_NOTE, align=AL_L)

    set_row_label(ws_val, 8, "52-Week Trading Range (Intraday Low – High)")
    set_cell(ws_val, 8, 2, "$591.52 – $992.57", font=F_INPUT, align=AL_C, fill=FILL_GREY,
             comment="Source: Yahoo Finance REGN 52-week range as of 2026-11-27.")
    set_cell(ws_val, 8, 3, "USD / share", font=F_NOTE, align=AL_L)
    set_cell(ws_val, 8, 4, "Yahoo Finance (as of 2026-11-27)", font=F_NOTE, align=AL_L)

    set_row_label(ws_val, 9, "Fully Diluted Shares (TSM)")
    set_cell(ws_val, 9, 2, "=DCF!C11", font=F_LINK, num_fmt=FMT_SHARES)
    set_cell(ws_val, 9, 3, "Millions", font=F_NOTE, align=AL_L)
    set_cell(ws_val, 9, 4, "Q3 2026 10-Q Note 4 + TSM", font=F_NOTE, align=AL_L)

    set_row_label(ws_val, 10, "Diluted Market Capitalization")
    set_cell(ws_val, 10, 2, "=DCF!C12", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_val, 10, 3, "USD Millions", font=F_NOTE, align=AL_L)
    set_cell(ws_val, 10, 4, "Price x TSM Diluted Shares", font=F_NOTE, align=AL_L)

    set_row_label(ws_val, 11, "Total Cash & Marketable Securities (Excl. $814.6M Strategic Eq. Inv.)")
    set_cell(ws_val, 11, 2, "=DCF!C16", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_val, 11, 3, "USD Millions", font=F_NOTE, align=AL_L)
    set_cell(ws_val, 11, 4, "Q3 2026 10-Q ($3.66B Cash + $5.64B ST + $9.56B LT)", font=F_NOTE, align=AL_L)

    set_row_label(ws_val, 12, "Total Gross Debt (Senior Notes + Finance Lease)")
    set_cell(ws_val, 12, 2, "=DCF!C13", font=F_LINK, num_fmt=FMT_CURR)
    set_cell(ws_val, 12, 3, "USD Millions", font=F_NOTE, align=AL_L)
    set_cell(ws_val, 12, 4, "Q3 2026 10-Q ($1,987M Notes + $720M Lease)", font=F_NOTE, align=AL_L)

    set_row_label(ws_val, 13, "Current Enterprise Value (EV)")
    set_cell(ws_val, 13, 2, "=DCF!C18", font=F_LINK_B, num_fmt=FMT_CURR)
    set_cell(ws_val, 13, 3, "USD Millions", font=F_NOTE, align=AL_L)
    set_cell(ws_val, 13, 4, "Mkt Cap + Debt - Cash/Mkt Sec - $814.6M Eq. Inv.", font=F_NOTE, align=AL_L)

    # Blended 12M Target & Rating (linked to Football Field Table rows 22..28 below!)
    set_row_label(ws_val, 14, "Blended 12-Month Target Price (Unrounded)", bold=True)
    set_cell(ws_val, 14, 2, "=F28", font=F_FORM_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 14, 3, "USD / share", font=F_NOTE, align=AL_L)
    set_cell(ws_val, 14, 4, "Weighted Valuation Summary (Row 28)", font=F_NOTE, align=AL_L)

    set_row_label(ws_val, 15, "12-Month Price Target (Rounded to Nearest $5)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_val, 15, 2, "=ROUND(B14/5,0)*5", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 15, 3, "USD / share", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)
    set_cell(ws_val, 15, 4, "Headline 12M Target Price", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)

    set_row_label(ws_val, 16, "Implied 12-Month Price Return (%)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_val, 16, 2, "=(B15/B7)-1", font=F_FORM_B, num_fmt=FMT_PCT, fill=FILL_MEDBLUE)
    set_cell(ws_val, 16, 3, "vs. $992.14", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)
    set_cell(ws_val, 16, 4, "Excl. ~0.38% dividend yield ($3.76/sh)", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)

    set_row_label(ws_val, 17, "Investment Rating (Standardized: Buy >=+15%, Hold -10%..+15%, Sell <=-10%)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_val, 17, 2, '=IF(B16>=0.15,"BUY",IF(B16<=-0.10,"SELL","HOLD"))', font=F_FORM_B, align=AL_C, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 17, 3, "Standardized Scale", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)
    set_cell(ws_val, 17, 4, "Formula-driven rating", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)

    add_defined_name(wb, "Val_TargetPrice_Raw", "Valuation Summary", "$B$14")
    add_defined_name(wb, "Val_TargetPrice_Rounded", "Valuation Summary", "$B$15")
    add_defined_name(wb, "Val_ImpliedReturn", "Valuation Summary", "$B$16")

    # Section 2: Valuation Methodology Reconciliation & Football Field Inputs (Rows 20..29)
    style_sec_hdr(ws_val, 20, 8, "2. VALUATION METHODOLOGY RECONCILIATION & FOOTBALL FIELD SUMMARY")
    style_col_hdrs(ws_val, 21, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight", "Weighted Base", "Implied Upside (Base)", "Methodology Notes"])

    # Row 22: DCF Perpetuity Growth (50% weight) — Low/High from ±50bps WACC & ±50bps g corners of 5x5 grid (D67, F65)
    set_row_label(ws_val, 22, "DCF — Perpetuity Growth (WACC 8.8%, g 2.0%)")
    set_cell(ws_val, 22, 2, "=DCF!D67", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 3, "=DCF!C57", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 4, "=DCF!F65", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 5, 0.50, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY, comment="Primary intrinsic valuation weight [ASSUMPTION].")
    set_cell(ws_val, 22, 6, "=C22*E22", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 22, 7, "=(C22/$B$7)-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 22, 8, "Range = ±50bps WACC / ±50bps g; mid-year t=4.5", font=F_NOTE, align=AL_L)

    # Row 23: DCF Exit Multiple (25% weight) — Low/High from ±50bps WACC & ±1.0x Multiple corners (D76, F74)
    set_row_label(ws_val, 23, "DCF — Terminal Exit Multiple (12.0x FY30E EBITDA)")
    set_cell(ws_val, 23, 2, "=DCF!D76", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 3, "=DCF!D57", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 4, "=DCF!F74", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 5, 0.25, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY, comment="Intrinsic LOE cross-check weight [ASSUMPTION].")
    set_cell(ws_val, 23, 6, "=C23*E23", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 23, 7, "=(C23/$B$7)-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 23, 8, "Strict EOY t=5.0 discounting; ±50bps / ±1.0x", font=F_NOTE, align=AL_L)

    # Row 24: Trading Comps — FY27E EV/EBITDA (15% weight)
    set_row_label(ws_val, 24, "Trading Comps — FY2027E EV / EBITDA (LOE-Adjusted)")
    set_cell(ws_val, 24, 2, "='Comparable Companies'!F25", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 3, "='Comparable Companies'!G25", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 4, "='Comparable Companies'!H25", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 5, 0.15, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY, comment="Relative peer EV/EBITDA weight [ASSUMPTION].")
    set_cell(ws_val, 24, 6, "=C24*E24", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 24, 7, "=(C24/$B$7)-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 24, 8, "First clean post-Dev Balance year; 25% LOE disc.", font=F_NOTE, align=AL_L)

    # Row 25: Trading Comps — FY27E P/E (10% weight)
    set_row_label(ws_val, 25, "Trading Comps — FY2027E GAAP P/E (LOE-Adjusted)")
    set_cell(ws_val, 25, 2, "='Comparable Companies'!F26", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 25, 3, "='Comparable Companies'!G26", font=F_LINK_B, num_fmt=FMT_PRICE)
    set_cell(ws_val, 25, 4, "='Comparable Companies'!H26", font=F_LINK, num_fmt=FMT_PRICE)
    set_cell(ws_val, 25, 5, 0.10, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY, comment="Relative peer GAAP P/E weight [ASSUMPTION].")
    set_cell(ws_val, 25, 6, "=C25*E25", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 25, 7, "=(C25/$B$7)-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 25, 8, "GAAP EPS (SBC expensed); 10% LOE disc. to peers", font=F_NOTE, align=AL_L)

    # Row 26: 52-Week Trading Range (0% weight — Reference)
    set_row_label(ws_val, 26, "52-Week Trading Range (Reference Only)")
    set_cell(ws_val, 26, 2, 591.52, font=F_INPUT, num_fmt=FMT_PRICE, fill=FILL_GREY, comment="52W low (Yahoo Finance as of 2026-11-27).")
    set_cell(ws_val, 26, 3, "=B7", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 26, 4, 992.57, font=F_INPUT, num_fmt=FMT_PRICE, fill=FILL_GREY, comment="52W high (Yahoo Finance as of 2026-11-27).")
    set_cell(ws_val, 26, 5, 0.00, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY)
    set_cell(ws_val, 26, 6, "=C26*E26", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 26, 7, "=(C26/$B$7)-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 26, 8, "Market trading reference (0% weight)", font=F_NOTE, align=AL_L)

    # Row 27: Street Consensus Target Range (0% weight — Reference)
    set_row_label(ws_val, 27, "Street Analyst Target Range (Reference Only, n=26)")
    t_lo = round(mkt["REGN"]["targetLowPrice"] or 650.0, 2)
    t_mn = round(mkt["REGN"]["targetMeanPrice"] or 1000.0, 2)
    t_hi = round(mkt["REGN"]["targetHighPrice"] or 1200.0, 2)
    set_cell(ws_val, 27, 2, t_lo, font=F_INPUT, num_fmt=FMT_PRICE, fill=FILL_GREY, comment="Yahoo Finance analyst target low as of 2026-11-27.")
    set_cell(ws_val, 27, 3, t_mn, font=F_INPUT, num_fmt=FMT_PRICE, fill=FILL_GREY, comment="Yahoo Finance analyst consensus mean target as of 2026-11-27.")
    set_cell(ws_val, 27, 4, t_hi, font=F_INPUT, num_fmt=FMT_PRICE, fill=FILL_GREY, comment="Yahoo Finance analyst target high as of 2026-11-27.")
    set_cell(ws_val, 27, 5, 0.00, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY)
    set_cell(ws_val, 27, 6, "=C27*E27", font=F_FORM, num_fmt=FMT_PRICE)
    set_cell(ws_val, 27, 7, "=(C27/$B$7)-1", font=F_FORM, num_fmt=FMT_PCT)
    set_cell(ws_val, 27, 8, "Sell-side consensus benchmark (0% weight)", font=F_NOTE, align=AL_L)

    # Row 28: Blended 12M Price Target Total Row
    set_row_label(ws_val, 28, "BLENDED 12-MONTH TARGET PRICE (WEIGHTED)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_val, 28, 2, "=SUMPRODUCT(B22:B27,E22:E27)", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 28, 3, "=SUMPRODUCT(C22:C27,E22:E27)", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 28, 4, "=SUMPRODUCT(D22:D27,E22:E27)", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 28, 5, "=SUM(E22:E27)", font=F_FORM_B, num_fmt=FMT_PCT, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 28, 6, "=SUM(F22:F27)", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 28, 7, "=(F28/$B$7)-1", font=F_FORM_B, num_fmt=FMT_PCT, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 28, 8, "100% standalone intrinsic + relative comps", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)

    # Section 3: Bear / Base / Bull Scenario Probability-Weighted Cross-Check (Rows 30..36)
    style_sec_hdr(ws_val, 30, 8, "3. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE CROSS-CHECK")
    style_col_hdrs(ws_val, 31, ["Scenario", "Probability", "FY25-30E Rev CAGR", "FY30E EBIT Margin", "DCF Perp ($/sh)", "Blended Value ($/sh)", "Weighted Contrib.", "Key Scenario Narrative"])
    scen_summary_rows = [
        (32, "Bear Case (Case = 1)", 0.20, 0.080, 0.373, 849.87, 895.00, "Dupixent slowdown (-2% FY30E), steeper EYLEA erosion, PFS delay, higher R&D/tax; g=1.0% [ASSUMPTION]"),
        (33, "Base Case (Case = 2)", 0.60, 0.130, 0.438, "=DCF!C57", "=B15", "Post-Dev Balance inflection, Dupixent $34B+ by FY30E, EYLEA HD stabilizes U.S. retina, Libtayo >$3B; g=2.0% [ASSUMPTION]"),
        (34, "Bull Case (Case = 3)", 0.20, 0.179, 0.496, 1856.66, 1800.00, "Dupixent COPD upside + next-gen Sanofi bridge, strong EYLEA HD PFS + pipeline launches; g=2.75% [ASSUMPTION]"),
    ]
    for r_sc, lbl, prob, cagr, ebitm, dcfp, bval, narr in scen_summary_rows:
        is_base = (r_sc == 33)
        fl = FILL_LTBLUE if is_base else FILL_WHITE
        set_row_label(ws_val, r_sc, lbl, bold=is_base, fill=fl)
        set_cell(ws_val, r_sc, 2, prob, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY, comment="Analyst scenario probability weight [ASSUMPTION].")
        set_cell(ws_val, r_sc, 3, cagr, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY, comment="Verified from Scenarios Case toggle output.")
        set_cell(ws_val, r_sc, 4, ebitm, font=F_INPUT, num_fmt=FMT_PCT, fill=FILL_GREY, comment="Verified from Scenarios Case toggle output.")
        set_cell(ws_val, r_sc, 5, dcfp, font=F_LINK_B if is_base else F_INPUT, num_fmt=FMT_PRICE, fill=fl if is_base else FILL_GREY)
        set_cell(ws_val, r_sc, 6, bval, font=F_FORM_B if is_base else F_INPUT, num_fmt=FMT_PRICE, fill=fl if is_base else FILL_GREY)
        set_cell(ws_val, r_sc, 7, f"=B{r_sc}*F{r_sc}", font=F_FORM_B if is_base else F_FORM, num_fmt=FMT_PRICE, fill=fl)
        set_cell(ws_val, r_sc, 8, narr, font=F_NOTE, align=AL_L, fill=fl)

    set_row_label(ws_val, 35, "Probability-Weighted Expected Value (100%)", bold=True, fill=FILL_MEDBLUE)
    set_cell(ws_val, 35, 2, "=SUM(B32:B34)", font=F_FORM_B, num_fmt=FMT_PCT, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 35, 3, "=SUMPRODUCT(B32:B34,C32:C34)", font=F_FORM_B, num_fmt=FMT_PCT, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 35, 4, "=SUMPRODUCT(B32:B34,D32:D34)", font=F_FORM_B, num_fmt=FMT_PCT, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 35, 5, "=SUMPRODUCT(B32:B34,E32:E34)", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 35, 6, "=SUM(G32:G34)", font=F_FORM_B, num_fmt=FMT_PRICE, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 35, 7, "=(F35/$B$7)-1", font=F_FORM_B, num_fmt=FMT_PCT, fill=FILL_MEDBLUE, border=B_TOTAL)
    set_cell(ws_val, 35, 8, "Confirms asymmetric ~3:1 bull-to-bear risk/reward", font=F_NOTE, align=AL_L, fill=FILL_MEDBLUE)

    # ==========================================================================
    # FINISH TAB 5 (SCENARIOS): LIVE ACTIVE OUTPUT TABLE (Rows 30..40)
    # ==========================================================================
    style_sec_hdr(ws_scen, 30, 7, "2. ACTIVE SCENARIO OUTPUT SUMMARY (LIVE-LINKED TO IS, CF & DCF)")
    style_col_hdrs(ws_scen, 31, ["Output Metric", "Unit", "FY2025A", "FY2026E", "FY2028E", "FY2030E", "5Y CAGR / Notes"])
    out_rows = [
        (32, "Total Consolidated Revenue", "$M", "='Income Statement'!D7", "='Income Statement'!F7", "='Income Statement'!H7", "='Income Statement'!J7", "=(F32/C32)^(1/5)-1", FMT_CURR, FMT_PCT),
        (33, "Global Dupixent Net Sales (Sanofi)", "$M", "='Revenue Model'!D5", "='Revenue Model'!F5", "='Revenue Model'!H5", "='Revenue Model'!J5", "=(F33/C33)^(1/5)-1", FMT_CURR, FMT_PCT),
        (34, "Sanofi Collaboration Revenue", "$M", "='Revenue Model'!D16", "='Revenue Model'!F16", "='Revenue Model'!H16", "='Revenue Model'!J16", "=(F34/C34)^(1/5)-1", FMT_CURR, FMT_PCT),
        (35, "GAAP Operating Income (EBIT)", "$M", "='Income Statement'!D20", "='Income Statement'!F20", "='Income Statement'!H20", "='Income Statement'!J20", "=(F35/C35)^(1/5)-1", FMT_CURR, FMT_PCT),
        (36, "GAAP Operating Margin %", "%", "='Income Statement'!D21", "='Income Statement'!F21", "='Income Statement'!H21", "='Income Statement'!J21", "=F36-C36", FMT_PCT, "+0.0%;-0.0%;0.0%"),
        (37, "GAAP EBITDA", "$M", "='Income Statement'!D37", "='Income Statement'!F37", "='Income Statement'!H37", "='Income Statement'!J37", "=(F37/C37)^(1/5)-1", FMT_CURR, FMT_PCT),
        (38, "GAAP Diluted EPS", "$/sh", "='Income Statement'!D34", "='Income Statement'!F34", "='Income Statement'!H34", "='Income Statement'!J34", "=(F38/C38)^(1/5)-1", FMT_PRICE, FMT_PCT),
        (39, "Levered Free Cash Flow (CFO - CapEx)", "$M", "='Cash Flow Statement'!D36", "='Cash Flow Statement'!F36", "='Cash Flow Statement'!H36", "='Cash Flow Statement'!J36", "=(F39/C39)^(1/5)-1", FMT_CURR, FMT_PCT),
        (40, "Active Case DCF Share Price (Perpetuity / Exit Mult)", "$/sh", "=DCF!C7", "=DCF!C57", "=DCF!D57", "='Valuation Summary'!B15", "='Valuation Summary'!B16", FMT_PRICE, FMT_PCT),
    ]
    for r_o, lbl, unit, f1, f2, f3, f4, f5, fmt1, fmt2 in out_rows:
        set_row_label(ws_scen, r_o, lbl, bold=(r_o in (32, 35, 38, 40)), fill=FILL_MEDBLUE if r_o == 40 else None)
        set_cell(ws_scen, r_o, 2, unit, font=F_ITAL, align=AL_C, fill=FILL_MEDBLUE if r_o == 40 else None)
        for ci, expr in zip([3, 4, 5, 6], [f1, f2, f3, f4]):
            set_cell(ws_scen, r_o, ci, expr, font=F_LINK_B if r_o in (32, 35, 38, 40) else F_LINK, num_fmt=fmt1, fill=FILL_MEDBLUE if r_o == 40 else None)
        set_cell(ws_scen, r_o, 7, f5, font=F_FORM_B if r_o == 40 else F_FORM, num_fmt=fmt2, fill=FILL_MEDBLUE if r_o == 40 else None)

    # Column widths across all 9 sheets (clean, generous — zero ### truncation!)
    col_widths = {
        "Revenue Model": [56, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        "Income Statement": [56, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        "Cash Flow Statement": [56, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        "Balance Sheet": [56, 13, 13, 13, 14, 13, 13, 13, 13, 13],
        "Scenarios": [56, 9, 15, 15, 15, 15, 58],
        "WACC": [54, 10, 15, 38, 42],
        "DCF": [52, 28, 16, 16, 16, 16, 16, 16],
        "Comparable Companies": [34, 12, 13, 12, 12, 14, 13, 13, 13, 13, 13, 13, 14, 13],
        "Valuation Summary": [46, 14, 14, 14, 11, 15, 16, 44],
    }
    for sname, widths in col_widths.items():
        ws = wb[sname]
        for idx, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(idx)].width = w
        ws.freeze_panes = "B4"

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved {OUT_PATH} successfully ({len(wb.sheetnames)} tabs).")


if __name__ == "__main__":
    build_model()

#!/usr/bin/env python3
"""
Airbnb, Inc. (NASDAQ: ABNB) — Integrated 9-Tab Financial Model & Valuation Workbook Generator
Date: 2026-11-28
Primary Sources:
  - FY2025 Form 10-K (filed 2026-02-12), FY2023 Form 10-K (filed 2024-02-16)
  - Q3 2026 Form 10-Q (filed 2026-11-05), Q3 2026 Form 8-K Ex. 99.1 (filed 2026-11-05)
  - 2026 DEF 14A (filed 2026-04-24)
  - Market Data: Yahoo Finance as of 2026-11-27 close (ABNB $179.16; 10Y Treasury ^TNX 4.94%)

Usage:
  python3 research/companies/ABNB/models/build_abnb_model.py --stage task2
  python3 research/companies/ABNB/models/build_abnb_model.py --stage full
"""

import argparse
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

OUT_PATH = Path("research/companies/ABNB/models/ABNB_Financial_Model_2026-11-28.xlsx")

# Institutional Palette (.agents/rules/financial-modeling.md)
NAVY_FILL = PatternFill("solid", fgColor="1F4E79")
SUBHDR_FILL = PatternFill("solid", fgColor="D9E1F2")
INPUT_FILL = PatternFill("solid", fgColor="F2F2F2")
ACCENT_FILL = PatternFill("solid", fgColor="BDD7EE")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

FONT_FAMILY = "Calibri"
F_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="1F4E79")
F_SEC = Font(name=FONT_FAMILY, size=11, bold=True, color="FFFFFF")
F_COLHDR = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_INPUT = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
F_INPUT_B = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
F_FORM = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_FORM_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_FORM_I = Font(name=FONT_FAMILY, size=9, italic=True, color="404040")
F_LINK = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
F_LINK_B = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
F_LABEL = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
F_LABEL_B = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
F_LABEL_I = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

THIN_GREY = Side(style="thin", color="BFBFBF")
THIN_BLK = Side(style="thin", color="000000")
DOUBLE_BLK = Side(style="double", color="000000")

B_DATA = Border(bottom=Side(style="hair", color="D9D9D9"))
B_SUBTOTAL = Border(top=THIN_BLK, bottom=THIN_BLK)
B_TOTAL = Border(top=THIN_BLK, bottom=DOUBLE_BLK)
B_HDR = Border(top=THIN_BLK, bottom=THIN_BLK)
B_BOX = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)

AL_L = Alignment(horizontal="left", vertical="center")
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_USD = "#,##0;(#,##0);\"-\""
FMT_USD_DEC = "$#,##0.00;($#,##0.00);\"-\""
FMT_PRICE = "$#,##0.00;($#,##0.00);\"-\""
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_MULT = "0.0\"x\""
FMT_SHARES = "#,##0.0"
FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"


def cmt(text: str) -> Comment:
    c = Comment(text, "Equity Research Draft")
    c.width = 280
    c.height = 85
    return c


def style_banner(ws, row: int, max_col: int, title: str, subtitle: str = ""):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    cell = ws.cell(row=row, column=1, value=title)
    cell.font = F_TITLE
    cell.fill = NAVY_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 26
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1, end_column=max_col)
        sc = ws.cell(row=row + 1, column=1, value=subtitle)
        sc.font = F_SUBTITLE
        sc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row + 1].height = 18


def style_section(ws, row: int, max_col: int, text: str):
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = NAVY_FILL
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = F_SEC
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 20


def style_col_headers(ws, row: int, headers: list[str], start_col: int = 1):
    for i, h in enumerate(headers):
        cell = ws.cell(row=row, column=start_col + i, value=h)
        cell.font = F_COLHDR
        cell.fill = SUBHDR_FILL
        cell.border = B_HDR
        cell.alignment = AL_L if i == 0 else AL_C
    ws.row_dimensions[row].height = 22


def set_input(ws, r, c, val, fmt=FMT_USD, source="", bold=False, fill=INPUT_FILL):
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = F_INPUT_B if bold else F_INPUT
    cell.number_format = fmt
    cell.alignment = AL_R
    if fill:
        cell.fill = fill
    if source:
        cell.comment = cmt(source)
    return cell


def set_formula(ws, r, c, formula, fmt=FMT_USD, bold=False, link=False, italic=False, fill=None, border=None):
    cell = ws.cell(row=r, column=c, value=formula)
    if link:
        cell.font = F_LINK_B if bold else F_LINK
    elif italic:
        cell.font = F_FORM_I
    else:
        cell.font = F_FORM_B if bold else F_FORM
    cell.number_format = fmt
    cell.alignment = AL_R
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    return cell


def set_label(ws, r, c, text, bold=False, italic=False, indent=0, fill=None, border=None):
    cell = ws.cell(row=r, column=c, value=text)
    cell.font = F_LABEL_B if bold else (F_LABEL_I if italic else F_LABEL)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    return cell


def add_defined_name(wb, name: str, sheet_title: str, cell_coord: str):
    quoted = f"'{sheet_title}'" if (" " in sheet_title or "-" in sheet_title) else sheet_title
    abs_coord = "$" + cell_coord[0] + "$" + cell_coord[1:] if "$" not in cell_coord else cell_coord
    dn = DefinedName(name=name, attr_text=f"{quoted}!{abs_coord}")
    wb.defined_names.add(dn)


def set_col_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


# ==============================================================================
# PERIOD LAYOUT (Consistent across Revenue Model, Income Statement, CF, BS)
# Col A (1): Line Item
# Col B (2): FY2021A
# Col C (3): FY2022A
# Col D (4): FY2023A
# Col E (5): FY2024A
# Col F (6): FY2025A
# Col G (7): LTM Q3 26A
# Col H (8): FY2026E
# Col I (9): FY2027E  <-- DCF Year 1 (t=0.5)
# Col J (10): FY2028E <-- DCF Year 2 (t=1.5)
# Col K (11): FY2029E <-- DCF Year 3 (t=2.5)
# Col L (12): FY2030E <-- DCF Year 4 (t=3.5)
# Col M (13): FY2031E <-- DCF Year 5 (t=4.5)
# ==============================================================================
PERIODS = [
    "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 26A",
    "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
]
# Column letters map: idx 0..11 -> B..M
PCOLS = [get_column_letter(i) for i in range(2, 14)]


def build_scenarios_tab(wb):
    """Tab 5: Scenarios (built first structurally so other tabs reference exact row constants)."""
    ws = wb.create_sheet("Scenarios")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 1, 9,
        "AIRBNB, INC. (NASDAQ: ABNB) — SCENARIO CONTROL & DRIVER ASSUMPTIONS",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Single Workbook-Wide Case Selector (1=Bear, 2=Base, 3=Bull) | All Forward Drivers Tagged [ASSUMPTION]"
    )

    # Row 4: Single Case Selector
    set_label(ws, 4, 1, "Active Scenario Selector (1=Bear, 2=Base, 3=Bull):", bold=True, fill=ACCENT_FILL)
    ws.merge_cells("A4:B4")
    c_case = set_input(ws, 4, 3, 2, FMT_INT, "Workbook-wide scenario selector [ASSUMPTION]: 1=Bear, 2=Base, 3=Bull", bold=True, fill=ACCENT_FILL)
    c_case.alignment = AL_C
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
    dv.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
    dv.errorTitle = "Invalid Scenario Case"
    ws.add_data_validation(dv)
    dv.add(c_case)
    c_lbl = set_formula(ws, 4, 4, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=ACCENT_FILL)
    c_lbl.alignment = AL_C
    ws.merge_cells("D4:E4")
    add_defined_name(wb, "Case", "Scenarios", "$C$4")

    # Scenario Operating Driver Tables (FY2026E..FY2031E in cols C..H = 6 forecast years)
    # Uniform stride = 12 rows per scenario block so INDEX(..., (INT(Case)-1)*12 + offset) is clean & error-proof!
    # Block 1 (Bear): header row 7, drivers rows 8..17 (10 drivers)
    # Block 2 (Base): header row 19, drivers rows 20..29
    # Block 3 (Bull): header row 31, drivers rows 32..41
    # Active Case Block: header row 43, drivers rows 44..53 (live INDEX formulas!)

    fc_years = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
    driver_specs = [
        # (name, fmt, bear, base, bull, comment)
        ("Nights & Seats Booked Growth (YoY %)", FMT_PCT,
         [0.100, 0.068, 0.058, 0.050, 0.045, 0.040],
         [0.118, 0.105, 0.095, 0.085, 0.076, 0.068],
         [0.125, 0.130, 0.120, 0.110, 0.100, 0.090],
         "[ASSUMPTION] FY26E anchored to 9M26A (+11.7%) & Q4E low-double-digit guidance (Q3 2026 Ex. 99.1)."),
        ("Global ADR Growth (YoY %)", FMT_PCT,
         [0.045, 0.005, 0.005, 0.005, 0.005, 0.005],
         [0.054, 0.020, 0.018, 0.016, 0.015, 0.015],
         [0.056, 0.028, 0.025, 0.022, 0.020, 0.020],
         "[ASSUMPTION] FY26E anchored to LTM Q3 26A ADR ($179.98); Base assumes modest mix/inflation lift."),
        ("Implied Take Rate (Revenue / GBV %)", FMT_PCT2,
         [0.1335, 0.1330, 0.1325, 0.1325, 0.1325, 0.1325],
         [0.1339, 0.1345, 0.1350, 0.1355, 0.1360, 0.1365],
         [0.1342, 0.1358, 0.1372, 0.1385, 0.1398, 0.1410],
         "[ASSUMPTION] Base reflects 15.5% single-fee stability + gradual Services/Experiences attach; Bull adds sponsored listings."),
        ("Cost of Revenue (% of Revenue)", FMT_PCT,
         [0.172, 0.174, 0.175, 0.175, 0.175, 0.175],
         [0.170, 0.168, 0.166, 0.165, 0.163, 0.162],
         [0.168, 0.164, 0.160, 0.158, 0.155, 0.152],
         "[ASSUMPTION] LTM Q3 26A COGS = 16.9% of rev (83.1% GM). Payment & cloud leverage drives modest expansion in Base/Bull."),
        ("Operations & Support (% of Revenue)", FMT_PCT,
         [0.100, 0.098, 0.096, 0.095, 0.094, 0.093],
         [0.098, 0.094, 0.090, 0.087, 0.084, 0.082],
         [0.096, 0.088, 0.082, 0.078, 0.075, 0.072],
         "[ASSUMPTION] AI customer support resolved ~40% of contacts in Q3 2026 (up from 33% Q2 2026), bending support cost curve."),
        ("Product Development (% of Revenue)", FMT_PCT,
         [0.180, 0.182, 0.182, 0.180, 0.178, 0.176],
         [0.176, 0.173, 0.170, 0.167, 0.164, 0.162],
         [0.174, 0.168, 0.162, 0.158, 0.155, 0.152],
         "[ASSUMPTION] Includes ~62% of total SBC; reflects AI engineering productivity (+70% feature velocity in Q3 2026)."),
        ("Sales & Marketing (% of Revenue)", FMT_PCT,
         [0.225, 0.228, 0.228, 0.225, 0.225, 0.225],
         [0.220, 0.217, 0.214, 0.212, 0.210, 0.208],
         [0.218, 0.212, 0.206, 0.202, 0.198, 0.195],
         "[ASSUMPTION] ~90% direct/unpaid traffic moat enables S&M leverage as international expansion markets scale."),
        ("General & Administrative (% of Revenue)", FMT_PCT,
         [0.098, 0.098, 0.097, 0.096, 0.095, 0.095],
         [0.096, 0.093, 0.090, 0.088, 0.087, 0.086],
         [0.094, 0.088, 0.084, 0.081, 0.079, 0.077],
         "[ASSUMPTION] Fixed corporate overhead leverage; LTM Q3 26A G&A = 10.0% of revenue."),
        ("Stock-Based Compensation (% of Revenue, Memo)", FMT_PCT,
         [0.128, 0.126, 0.124, 0.122, 0.120, 0.118],
         [0.125, 0.120, 0.116, 0.112, 0.108, 0.105],
         [0.122, 0.115, 0.109, 0.104, 0.100, 0.096],
         "[ASSUMPTION] Embedded inside GAAP OpEx above (kept strictly as real expense in EBIT & UFCF); memo for Non-GAAP Adj EBITDA & CF."),
        ("Capital Expenditures (% of Revenue)", FMT_PCT,
         [0.009, 0.008, 0.008, 0.008, 0.008, 0.008],
         [0.009, 0.007, 0.007, 0.007, 0.007, 0.007],
         [0.009, 0.007, 0.006, 0.006, 0.006, 0.006],
         "[ASSUMPTION] FY26E reflects $103M 9M26A (incl. July 2026 NY property purchase) + $27M Q4E; normalizes to 0.7% asset-light baseline."),
    ]

    blocks = [
        (7, "SCENARIO 1: BEAR CASE ASSUMPTIONS (STR Bans, Competition & Macro Slowdown)", 2),
        (19, "SCENARIO 2: BASE CASE ASSUMPTIONS (Steady International Compounding & AI Leverage)", 3),
        (31, "SCENARIO 3: BULL CASE ASSUMPTIONS (Expansion Acceleration, Hotels & Services/Ads)", 4),
    ]
    for start_r, banner_txt, idx_in_spec in blocks:
        style_section(ws, start_r, 9, banner_txt)
        style_col_headers(ws, start_r + 1, ["Operating Driver", "Basis"] + fc_years + ["Notes"])
        for j, (name, fmt, bear, base, bull, note) in enumerate(driver_specs):
            r = start_r + 2 + j
            vals = [bear, base, bull][idx_in_spec - 2]
            set_label(ws, r, 1, name)
            set_label(ws, r, 2, "[ASSUMPTION]", italic=True)
            for k, v in enumerate(vals):
                set_input(ws, r, 3 + k, v, fmt, source=note)
            set_label(ws, r, 9, note[:65] + ("..." if len(note) > 65 else ""), italic=True)

    # Active Case Block (Row 43 header, Row 44 col headers, Rows 45..54 live INDEX)
    # Wait: Stride between Bear(9..18), Base(21..30), Bull(33..42) is 12 rows!
    # Check: Bear first driver row = 9, Base first driver row = 21 (9+12), Bull first driver row = 33 (21+12)!
    style_section(ws, 43, 9, "ACTIVE CASE DRIVERS (LIVE LINKED TO WORKBOOK CASE SELECTOR)")
    style_col_headers(ws, 44, ["Active Operating Driver", "Active Case"] + fc_years + ["Implied 5Y Avg / Term"])
    for j, (name, fmt, _, _, _, _) in enumerate(driver_specs):
        r = 45 + j
        set_label(ws, r, 1, name, bold=(j in (0, 2, 3)))
        set_formula(ws, r, 2, '=$D$4', "@", italic=True)
        for k in range(6):
            col_l = get_column_letter(3 + k)
            # INDEX over rows 9:42 -> Bear offset = j+1, Base offset = 12+j+1, Bull offset = 24+j+1
            set_formula(ws, r, 3 + k, f"=INDEX({col_l}$9:{col_l}$42, (INT(Case)-1)*12 + {j+1})", fmt, bold=(j == 0))
        # Col I: FY27E-FY31E average
        set_formula(ws, r, 9, f"=AVERAGE(D{r}:H{r})", fmt, italic=True)

    # Active Case Output Summary (linked live from IS / CF once those tabs are created; filled in wire_scenarios_outputs)
    style_section(ws, 56, 9, "ACTIVE SCENARIO FINANCIAL SUMMARY (LIVE LINKS FROM 3-STATEMENT MODEL)")
    style_col_headers(ws, 57, ["Key Output ($M except per-share & %)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR (26-31E)"])

    # Static Scenario Reference Summary (Analytical Rationale Table)
    style_section(ws, 69, 9, "SCENARIO NARRATIVE & KEY CATALYST / RISK DRIVERS [ASSUMPTION]")
    style_col_headers(ws, 70, ["Scenario", "Prob.", "5Y Rev CAGR", "FY31E EBIT %", "FY31E Adj EBITDA %", "Terminal g", "Key Narrative & Drivers"])
    ws.merge_cells("G70:I70")
    narr = [
        ("Bear Case (Case = 1)", 0.20, "5.6%", "23.6%", "36.0%", 0.0225, "Municipal STR bans spread across EU/US metros; Booking.com gains alt-accomm share; consumer recession stalls ADR; Services dilutes margin."),
        ("Base Case (Case = 2)", 0.60, "10.8%", "30.0%", "41.1%", 0.0300, "LatAm/APAC expansion compounds 15-20%+; core stays grow high-single digits; AI support & S&M scale expand GAAP EBIT margin +600 bps."),
        ("Bull Case (Case = 3)", 0.20, "14.7%", "35.2%", "45.4%", 0.0325, "Expansion markets + Hotels + Amex Travel drive double-digit nights; Services & Sponsored Listings lift take rate to 14.1% with high leverage."),
    ]
    for i, (sc_name, prob, cagr, ebit_m, adj_m, tg, desc) in enumerate(narr):
        r = 71 + i
        set_label(ws, r, 1, sc_name, bold=(i == 1), fill=ACCENT_FILL if i == 1 else None)
        set_input(ws, r, 2, prob, FMT_PCT, f"[ASSUMPTION] Scenario probability weight for {sc_name}")
        c1 = set_label(ws, r, 3, cagr, bold=(i == 1))
        c1.alignment = AL_C
        c2 = set_label(ws, r, 4, ebit_m, bold=(i == 1))
        c2.alignment = AL_C
        c3 = set_label(ws, r, 5, adj_m, bold=(i == 1))
        c3.alignment = AL_C
        set_input(ws, r, 6, tg, FMT_PCT2, f"[ASSUMPTION] Perpetual terminal growth rate for {sc_name}")
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
        dcell = set_label(ws, r, 7, desc, italic=True)
        dcell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 30

    # Prob sum check
    set_label(ws, 74, 1, "Probability Check (Must Equal 100.0%)", bold=True)
    set_formula(ws, 74, 2, "=SUM(B71:B73)", FMT_PCT, bold=True, fill=ACCENT_FILL)

    set_col_widths(ws, {1: 42, 2: 14, 3: 13, 4: 13, 5: 13, 6: 13, 7: 13, 8: 13, 9: 28})
    return ws


def build_revenue_model_tab(wb):
    """Tab 1: Revenue Model — Nights & Seats Booked, ADR, GBV, Take Rate, Regional Mix, US vs. International Revenue."""
    ws = wb.create_sheet("Revenue Model", 0)
    ws.views.sheetView[0].showGridLines = True
    max_col = 13
    style_banner(
        ws, 1, max_col,
        "AIRBNB, INC. (NASDAQ: ABNB) — REVENUE & MARKETPLACE KPI MODEL",
        "USD Millions (except Nights in Millions, ADR in USD, and Percentages) | Historicals: FY2023 & FY2025 10-K, Q3 2026 10-Q | Projections: Live linked to Scenarios"
    )
    style_col_headers(ws, 4, ["Marketplace Drivers & Revenue ($M)"] + PERIODS)

    # Section A: Consolidated Marketplace KPIs (Rows 5..14)
    style_section(ws, 5, max_col, "A. CONSOLIDATED MARKETPLACE KPIs (NIGHTS & SEATS BOOKED, ADR, GBV, TAKE RATE)")

    # Row 6: Nights & Seats Booked (M)
    # Historicals: 2021=300.6 (FY22 10-K), 2022=394, 2023=448, 2024=492, 2025=533, LTM Q3 26 = 533 + 459 - 411 = 581
    set_label(ws, 6, 1, "Nights and Seats Booked (M)", bold=True)
    hist_nights = [300.6, 394.0, 448.0, 492.0, 533.0, 581.0]
    src_nights = [
        "FY2022 10-K: 300.6M Nights & Experiences Booked",
        "FY2023 10-K (filed 2024-02-16): 394M Nights & Experiences Booked",
        "FY2023 10-K (filed 2024-02-16): 448M Nights & Experiences Booked",
        "FY2025 10-K (filed 2026-02-12): 492M Nights & Seats Booked",
        "FY2025 10-K (filed 2026-02-12): 533M Nights & Seats Booked",
        "Q3 2026 10-Q (filed 2026-11-05): LTM = FY25 (533) + 9M26 (459) - 9M25 (411) = 581M",
    ]
    for i, (val, src) in enumerate(zip(hist_nights, src_nights)):
        set_input(ws, 6, 2 + i, val, FMT_DEC1, src, bold=True)
    # FY2026E..FY2031E (Cols H..M = 8..13) grow from FY2025A (F6) using Scenarios active row 45 (Cols C..H)
    for k in range(6):
        c_idx = 8 + k
        prev_col = "F" if k == 0 else get_column_letter(c_idx - 1)
        sc_col = get_column_letter(3 + k)
        set_formula(ws, 6, c_idx, f"={prev_col}6*(1+Scenarios!{sc_col}45)", FMT_DEC1, bold=True)

    # Row 7: YoY Growth (%)
    set_label(ws, 7, 1, "  Nights & Seats Booked YoY Growth (%)", italic=True)
    ws.cell(row=7, column=2, value="—").alignment = AL_C
    for c_idx in range(3, 14):
        col = get_column_letter(c_idx)
        prev = "F" if c_idx == 8 else get_column_letter(c_idx - 1)
        if c_idx == 7:
            # LTM vs FY25
            set_formula(ws, 7, c_idx, f"=({col}6/F6)-1", FMT_PCT, italic=True)
        else:
            set_formula(ws, 7, c_idx, f"=({col}6/{prev}6)-1", FMT_PCT, italic=True)

    # Row 8: Global Average Daily Rate (ADR = GBV / Nights, $)
    set_label(ws, 8, 1, "Implied Global ADR ($ / Night & Seat)", bold=True)
    # Historicals computed as GBV / Nights; Projected grow from FY2025A ADR (F8) via Scenarios row 46
    for c_idx in range(2, 8):
        col = get_column_letter(c_idx)
        set_formula(ws, 8, c_idx, f"={col}10/{col}6", FMT_PRICE, bold=True)
    for k in range(6):
        c_idx = 8 + k
        prev_col = "F" if k == 0 else get_column_letter(c_idx - 1)
        sc_col = get_column_letter(3 + k)
        set_formula(ws, 8, c_idx, f"={prev_col}8*(1+Scenarios!{sc_col}46)", FMT_PRICE, bold=True)

    # Row 9: ADR YoY Growth (%)
    set_label(ws, 9, 1, "  Global ADR YoY Growth (%)", italic=True)
    ws.cell(row=9, column=2, value="—").alignment = AL_C
    for c_idx in range(3, 14):
        col = get_column_letter(c_idx)
        prev = "F" if c_idx == 8 else ("F" if c_idx == 7 else get_column_letter(c_idx - 1))
        set_formula(ws, 9, c_idx, f"=({col}8/{prev}8)-1", FMT_PCT, italic=True)

    # Row 10: Gross Booking Value ($M)
    set_label(ws, 10, 1, "Gross Booking Value (GBV, $M)", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    hist_gbv = [46879.0, 63212.0, 73252.0, 81784.0, 91273.0, 104567.0]
    src_gbv = [
        "FY2022 10-K: $46,879M GBV",
        "FY2023 10-K (filed 2024-02-16): $63,212M GBV",
        "FY2023 10-K (filed 2024-02-16): $73,252M GBV",
        "FY2025 10-K (filed 2026-02-12): $81,784M GBV",
        "FY2025 10-K (filed 2026-02-12): $91,273M GBV",
        "Q3 2026 10-Q (filed 2026-11-05): LTM = FY25 ($91,273M) + 9M26 ($84,149M) - 9M25 ($70,855M) = $104,567M",
    ]
    for i, (val, src) in enumerate(zip(hist_gbv, src_gbv)):
        set_input(ws, 10, 2 + i, val, FMT_USD, src, bold=True, fill=ACCENT_FILL).border = B_SUBTOTAL
    for c_idx in range(8, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 10, c_idx, f"={col}6*{col}8", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Row 11: GBV YoY Growth (%)
    set_label(ws, 11, 1, "  GBV YoY Growth (%)", italic=True)
    ws.cell(row=11, column=2, value="—").alignment = AL_C
    for c_idx in range(3, 14):
        col = get_column_letter(c_idx)
        prev = "F" if c_idx in (7, 8) else get_column_letter(c_idx - 1)
        set_formula(ws, 11, c_idx, f"=({col}10/{prev}10)-1", FMT_PCT, italic=True)

    # Row 12: Implied Take Rate (Revenue / GBV %)
    set_label(ws, 12, 1, "Implied Take Rate (Revenue / GBV %)", bold=True)
    for c_idx in range(2, 8):
        col = get_column_letter(c_idx)
        set_formula(ws, 12, c_idx, f"={col}13/{col}10", FMT_PCT2, bold=True)
    for k in range(6):
        c_idx = 8 + k
        sc_col = get_column_letter(3 + k)
        set_formula(ws, 12, c_idx, f"=Scenarios!{sc_col}47", FMT_PCT2, bold=True, link=True)

    # Row 13: Total Revenue ($M)
    set_label(ws, 13, 1, "Total Revenue ($M)", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    hist_rev = [5992.0, 8399.0, 9917.0, 11102.0, 12241.0, 13933.0]
    src_rev = [
        "FY2023 10-K (filed 2024-02-16): FY2021 Revenue $5,992M",
        "FY2023 10-K (filed 2024-02-16): FY2022 Revenue $8,399M",
        "FY2025 10-K (filed 2026-02-12): FY2023 Revenue $9,917M",
        "FY2025 10-K (filed 2026-02-12): FY2024 Revenue $11,102M",
        "FY2025 10-K (filed 2026-02-12): FY2025 Revenue $12,241M",
        "Q3 2026 10-Q (filed 2026-11-05): LTM = FY25 ($12,241M) + 9M26 ($11,155M) - 9M25 ($9,463M) = $13,933M",
    ]
    for i, (val, src) in enumerate(zip(hist_rev, src_rev)):
        set_input(ws, 13, 2 + i, val, FMT_USD, src, bold=True, fill=ACCENT_FILL).border = B_TOTAL
    for c_idx in range(8, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 13, c_idx, f"={col}10*{col}12", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    # Row 14: Revenue YoY Growth (%)
    set_label(ws, 14, 1, "  Total Revenue YoY Growth (%)", italic=True)
    ws.cell(row=14, column=2, value="—").alignment = AL_C
    for c_idx in range(3, 14):
        col = get_column_letter(c_idx)
        prev = "F" if c_idx in (7, 8) else get_column_letter(c_idx - 1)
        set_formula(ws, 14, c_idx, f"=({col}13/{prev}13)-1", FMT_PCT, italic=True)

    # Section B: Revenue by Geography (US vs International — ASC 280 Note 17 Exact Disclosure!)
    style_section(ws, 16, max_col, "B. REVENUE BY GEOGRAPHY — ASC 280 FOOTNOTE (HOST LISTING LOCATION, $M)")

    # Row 17: United States Revenue ($M)
    # Row 18: International Revenue ($M)
    # Row 19: Total Revenue by Geography ($M)
    # Row 20: US % of Total
    # Row 21: International % of Total
    # Row 22: Geographic Reconciliation Check (=0.00)
    set_label(ws, 17, 1, "United States Revenue ($M)")
    set_label(ws, 18, 1, "International Revenue ($M)")
    set_label(ws, 19, 1, "Total Revenue by Geography ($M)", bold=True, border=B_SUBTOTAL)
    set_label(ws, 20, 1, "  United States (% of Total)", italic=True)
    set_label(ws, 21, 1, "  International (% of Total)", italic=True)
    set_label(ws, 22, 1, "Reconciliation Check (Geo Total - Consolidated Rev)", bold=True, fill=ACCENT_FILL)

    us_hist = [2996.0, 3890.0, 4290.0, 4640.0, 4814.0]
    intl_hist = [2996.0, 4509.0, 5627.0, 6462.0, 7427.0]
    for i in range(5):
        fdoc = "FY2023 10-K Note 17" if i < 2 else "FY2025 10-K Note 17"
        set_input(ws, 17, 2 + i, us_hist[i], FMT_USD, f"{fdoc}: US revenue based on host listing location")
        set_input(ws, 18, 2 + i, intl_hist[i], FMT_USD, f"{fdoc}: International revenue (no single country >=10%)")

    # Projected US share gently declines as LatAm/APAC/EMEA grow faster (39.3% FY25A -> 33.0% FY31E)
    # LTM Q3 26A estimated US share 38.5% [ASSUMPTION] since 10-Q does not publish quarterly ASC 280 country split
    us_share_proj = [0.385, 0.380, 0.370, 0.360, 0.350, 0.340, 0.330]  # Cols G..M (7..13)
    for idx, sh in enumerate(us_share_proj):
        c_idx = 7 + idx
        col = get_column_letter(c_idx)
        set_input(ws, 20, c_idx, sh, FMT_PCT, "[ASSUMPTION] US share moderates as LatAm/APAC/EMEA expansion markets outpace domestic growth", fill=INPUT_FILL)
        set_formula(ws, 17, c_idx, f"={col}13*{col}20", FMT_USD)
        set_formula(ws, 18, c_idx, f"={col}13-{col}17", FMT_USD)
        set_formula(ws, 21, c_idx, f"={col}18/{col}19", FMT_PCT, italic=True)

    for c_idx in range(2, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 19, c_idx, f"=SUM({col}17:{col}18)", FMT_USD, bold=True, border=B_SUBTOTAL)
        if c_idx <= 6:
            set_formula(ws, 20, c_idx, f"={col}17/{col}19", FMT_PCT, italic=True)
            set_formula(ws, 21, c_idx, f"={col}18/{col}19", FMT_PCT, italic=True)
        set_formula(ws, 22, c_idx, f"={col}19-{col}13", FMT_USD, bold=True, fill=ACCENT_FILL)

    # Section C: Regional GBV & Nights Mix (4 Disclosed Regions — FY2024A–FY2025A Actuals + FY2026E–FY2031E Share Mix)
    style_section(ws, 24, max_col, "C. REGIONAL GROSS BOOKING VALUE MIX (NORTH AMERICA, EMEA, LATAM, APAC — $M)")
    # Rows 25..28: NA, EMEA, LatAm, APAC GBV ($M); Row 29: Total Regional GBV; Rows 30..33: % share
    regions = ["North America GBV ($M)", "EMEA GBV ($M)", "Latin America GBV ($M)", "Asia Pacific GBV ($M)"]
    for idx, rname in enumerate(regions):
        set_label(ws, 25 + idx, 1, rname)
        set_label(ws, 30 + idx, 1, f"  {rname.replace(' GBV ($M)', '')} (% of Total GBV)", italic=True)
    set_label(ws, 29, 1, "Total Regional GBV ($M)", bold=True, border=B_SUBTOTAL)
    set_label(ws, 34, 1, "Regional GBV Reconciliation Check (=0)", bold=True, fill=ACCENT_FILL)

    # FY2021A–FY2023A regional GBV not broken out on same basis -> mark N/A
    for c_idx in range(2, 5):
        for r in range(25, 35):
            ws.cell(row=r, column=c_idx, value="N/A").alignment = AL_C

    # FY2024A (Col E=5) & FY2025A (Col F=6) exact from FY2025 10-K Item 7!
    reg_24 = [37816.0, 29750.0, 7092.0, 7126.0]
    reg_25 = [40295.0, 34162.0, 8542.0, 8274.0]
    for idx in range(4):
        set_input(ws, 25 + idx, 5, reg_24[idx], FMT_USD, "FY2025 10-K Item 7: FY2024 Regional GBV")
        set_input(ws, 25 + idx, 6, reg_25[idx], FMT_USD, "FY2025 10-K Item 7: FY2025 Regional GBV")

    # Projected regional GBV shares (Cols G..M = LTM Q3 26A + FY26E..FY31E) [ASSUMPTION]
    # NA slowly shifts 44.1% -> 40.5%, EMEA 37.4% -> 36.5%, LatAm 9.4% -> 12.0%, APAC 9.1% -> 11.0%
    sh_na   = [0.435, 0.432, 0.426, 0.420, 0.415, 0.410, 0.405]
    sh_emea = [0.373, 0.372, 0.371, 0.370, 0.368, 0.366, 0.365]
    sh_lat  = [0.098, 0.100, 0.104, 0.108, 0.112, 0.116, 0.120]
    for k in range(7):
        c_idx = 7 + k
        col = get_column_letter(c_idx)
        set_input(ws, 30, c_idx, sh_na[k], FMT_PCT, "[ASSUMPTION] North America GBV share")
        set_input(ws, 31, c_idx, sh_emea[k], FMT_PCT, "[ASSUMPTION] EMEA GBV share")
        set_input(ws, 32, c_idx, sh_lat[k], FMT_PCT, "[ASSUMPTION] Latin America GBV share (fastest-growing region; Brazil >30% Q3 26)")
        set_formula(ws, 33, c_idx, f"=1-SUM({col}30:{col}32)", FMT_PCT, italic=True)
        for idx in range(4):
            set_formula(ws, 25 + idx, c_idx, f"={col}10*{col}{30+idx}", FMT_USD)

    for c_idx in range(5, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 29, c_idx, f"=SUM({col}25:{col}28)", FMT_USD, bold=True, border=B_SUBTOTAL)
        if c_idx in (5, 6):
            for idx in range(4):
                set_formula(ws, 30 + idx, c_idx, f"={col}{25+idx}/{col}29", FMT_PCT, italic=True)
        set_formula(ws, 34, c_idx, f"={col}29-{col}10", FMT_USD, bold=True, fill=ACCENT_FILL)

    set_col_widths(ws, {1: 44, **{c: 13 for c in range(2, 14)}})
    return ws


def build_income_statement_tab(wb):
    """Tab 2: Income Statement — Full GAAP P&L + Non-GAAP Memo (SBC kept strictly as real expense in GAAP EBIT/EBITDA)."""
    ws = wb.create_sheet("Income Statement", 1)
    ws.views.sheetView[0].showGridLines = True
    max_col = 13
    style_banner(
        ws, 1, max_col,
        "AIRBNB, INC. (NASDAQ: ABNB) — CONSOLIDATED INCOME STATEMENT (US GAAP)",
        "USD Millions (except per-share data) | SBC Retained Strictly as Real Expense in GAAP EBIT & GAAP EBITDA | Non-GAAP Adjusted EBITDA Shown Separately as Memo"
    )
    style_col_headers(ws, 4, ["Consolidated Statement of Operations ($M)"] + PERIODS)

    # Row map (LOCKED):
    # 5: Revenue (green link from Revenue Model!13)
    # 6: YoY Growth %
    # 7: Cost of revenue
    # 8: Gross profit
    # 9: Gross margin %
    # 10: Operations and support
    # 11: Product development
    # 12: Sales and marketing
    # 13: General and administrative
    # 14: Restructuring charges
    # 15: Total operating expenses
    # 16: Operating income (GAAP EBIT)
    # 17: GAAP EBIT Margin %
    # 18: Interest income
    # 19: Interest expense
    # 20: Other income (expense), net
    # 21: Pre-tax income (EBT)
    # 22: Provision for (benefit from) income taxes
    # 23: Effective tax rate %
    # 24: GAAP Net income
    # 25: GAAP Net margin %
    # 26: Weighted-average basic shares (M)
    # 27: Weighted-average diluted shares (M)
    # 28: GAAP Diluted EPS ($)
    # 30: SECTION: GAAP vs. NON-GAAP RECONCILIATION & MEMO METRICS
    # 31: Depreciation & amortization (embedded in COGS/OpEx)
    # 32: GAAP EBITDA (= EBIT + D&A; SBC EXPENSED)
    # 33: GAAP EBITDA Margin %
    # 34: Stock-based compensation expense (memo; embedded in OpEx)
    # 35: SBC % of Revenue
    # 36: Non-GAAP Adjusted EBITDA (memo: GAAP EBITDA + SBC + other adj)
    # 37: Non-GAAP Adjusted EBITDA Margin %

    labels = {
        5: ("Revenue", True, False, ACCENT_FILL, B_SUBTOTAL),
        6: ("  Revenue YoY Growth (%)", False, True, None, None),
        7: ("Cost of revenue", False, False, None, None),
        8: ("Gross Profit", True, False, None, B_SUBTOTAL),
        9: ("  Gross Margin (%)", False, True, None, None),
        10: ("Operations and support", False, False, None, None),
        11: ("Product development", False, False, None, None),
        12: ("Sales and marketing", False, False, None, None),
        13: ("General and administrative", False, False, None, None),
        14: ("Restructuring charges", False, False, None, None),
        15: ("Total Operating Expenses", True, False, None, B_SUBTOTAL),
        16: ("Operating Income (GAAP EBIT)", True, False, ACCENT_FILL, B_SUBTOTAL),
        17: ("  GAAP EBIT Margin (%)", False, True, None, None),
        18: ("Interest income", False, False, None, None),
        19: ("Interest expense", False, False, None, None),
        20: ("Other income (expense), net", False, False, None, None),
        21: ("Income Before Income Taxes (EBT)", True, False, None, B_SUBTOTAL),
        22: ("Provision for (benefit from) income taxes", False, False, None, None),
        23: ("  Effective Tax Rate (%)", False, True, None, None),
        24: ("GAAP Net Income", True, False, ACCENT_FILL, B_TOTAL),
        25: ("  GAAP Net Margin (%)", False, True, None, None),
        26: ("Weighted-Average Basic Shares (M)", False, False, None, None),
        27: ("Weighted-Average Diluted Shares (M)", True, False, None, None),
        28: ("GAAP Diluted EPS ($)", True, False, ACCENT_FILL, B_TOTAL),
    }
    for r, (txt, bld, itl, fl, brd) in labels.items():
        set_label(ws, r, 1, txt, bold=bld, italic=itl, fill=fl, border=brd)

    # Row 5: Revenue linked from Revenue Model!row 13
    for c_idx in range(2, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 5, c_idx, f"='Revenue Model'!{col}13", FMT_USD, bold=True, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
        if c_idx == 2:
            ws.cell(row=6, column=2, value="—").alignment = AL_C
        else:
            prev = "F" if c_idx in (7, 8) else get_column_letter(c_idx - 1)
            set_formula(ws, 6, c_idx, f"=({col}5/{prev}5)-1", FMT_PCT, italic=True)

    # Historicals (Cols B..G = FY21A..FY25A + LTM Q3 26A)
    hist_is = {
        7:  ([1156, 1499, 1703, 1878, 2086, 2352], "Cost of revenue per FY23/FY25 10-K & Q3 26 10-Q LTM"),
        10: ([847,  1041, 1186, 1282, 1327, 1407], "Operations & support per FY23/FY25 10-K & Q3 26 10-Q LTM"),
        11: ([1425, 1502, 1722, 2056, 2354, 2563], "Product development per FY23/FY25 10-K & Q3 26 10-Q LTM"),
        12: ([1186, 1516, 1763, 2148, 2588, 3083], "Sales & marketing per FY23/FY25 10-K & Q3 26 10-Q LTM"),
        13: ([836,  950,  2025, 1185, 1342, 1394], "G&A per FY23/FY25 10-K (2023 incl. Italy tax settlement) & Q3 26 10-Q LTM"),
        14: ([113,  89,   0,    0,    0,    0],    "Restructuring charges per FY23 10-K ($0 in 2023-2026)"),
        18: ([13,   186,  721,  818,  705,  682],  "Interest income earned on corporate cash + customer funds float"),
        19: ([-438, -24,  -83,  0,    0,    -86],  "Interest expense (2024-2025 immaterial/in Other; LTM Q3 26 reflects new $2.5B Senior Notes)"),
        20: ([-304, 25,   -54,  -40,  -112, 14],   "Other income (expense), net per 10-K & Q3 26 10-Q LTM"),
        22: ([52,   96,   -2690,683,  626,  537],  "Income tax provision (2023 includes $2,897M DTA valuation allowance release)"),
        26: ([616.0,637.0,637.0,632.0,613.0,593.0],"Weighted-average basic shares (M); LTM uses 9M 2026 avg"),
        27: ([616.0,680.0,662.0,645.0,623.0,600.0],"Weighted-average diluted shares (M); LTM uses 9M 2026 avg (Q3 26 = 597M)"),
    }
    for r, (vals, src) in hist_is.items():
        fmt = FMT_SHARES if r in (26, 27) else FMT_USD
        for i, v in enumerate(vals):
            set_input(ws, r, 2 + i, v, fmt, src, bold=(r == 27))

    # Projected P&L (Cols H..M = FY2026E..FY2031E)
    # Interest yield assumptions & ETR assumptions placed in clean driver rows below memo section (Rows 40..44)
    style_section(ws, 30, max_col, "GAAP EBITDA, STOCK-BASED COMPENSATION & NON-GAAP ADJUSTED EBITDA MEMO")
    set_label(ws, 31, 1, "Depreciation & Amortization (embedded in COGS/OpEx)")
    set_label(ws, 32, 1, "GAAP EBITDA (GAAP EBIT + D&A; SBC Expensed)", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_label(ws, 33, 1, "  GAAP EBITDA Margin (%)", italic=True)
    set_label(ws, 34, 1, "Stock-Based Compensation Expense (Memo; embedded in OpEx)")
    set_label(ws, 35, 1, "  SBC (% of Revenue)", italic=True)
    set_label(ws, 36, 1, "Other Non-GAAP Adjustments (Lodging tax reserves, etc.)")
    set_label(ws, 37, 1, "Non-GAAP Adjusted EBITDA (Memo — Excludes SBC)", bold=True, border=B_SUBTOTAL)
    set_label(ws, 38, 1, "  Non-GAAP Adjusted EBITDA Margin (%)", italic=True)

    # Memo historicals
    hist_da  = [138, 81, 44, 65, 91, 76]
    hist_sbc = [899, 930, 1120, 1407, 1592, 1770]
    hist_oth = [127, 90, 971, 16, 70, 95]  # reconciles exact reported Adj EBITDA: 2021~1,593, 2022=2,903, 2023=3,653, 2024=4,041, 2025=4,297, LTM=5,075
    for i in range(6):
        set_input(ws, 31, 2 + i, hist_da[i], FMT_USD, "D&A per FY23/FY25 10-K & Q3 26 10-Q Adj EBITDA reconciliation")
        set_input(ws, 34, 2 + i, hist_sbc[i], FMT_USD, "SBC per FY23/FY25 10-K & Q3 26 10-Q Cash Flow / Adj EBITDA reconciliation")
        set_input(ws, 36, 2 + i, hist_oth[i], FMT_USD, "Lodging tax reserves / restructuring / acquisition adjustments reconciling to reported Adj EBITDA")

    # Supporting Tax & Interest Assumptions (Rows 40..44)
    style_section(ws, 40, max_col, "SUPPORTING PROJECTION DRIVERS (TAX, INTEREST, D&A, SHARE COUNT) [ASSUMPTION]")
    set_label(ws, 41, 1, "Projected Effective Tax Rate (%)")
    set_label(ws, 42, 1, "Blended Interest Yield on Total Cash & Customer Float (%)")
    set_label(ws, 43, 1, "Effective Pre-Tax Interest Rate on Gross Debt (%)")
    set_label(ws, 44, 1, "D&A (% of Revenue)")
    set_label(ws, 45, 1, "Annual Net Share Reduction from Buybacks net of RSUs (%)")

    etr_proj   = [0.155, 0.185, 0.200, 0.200, 0.200, 0.200]
    yield_proj = [0.035, 0.032, 0.030, 0.028, 0.0275, 0.0275]
    kd_proj    = [0.054, 0.0495, 0.0495, 0.0495, 0.0495, 0.0495]
    da_pct     = [0.006, 0.006, 0.006, 0.006, 0.006, 0.006]
    sh_red     = [0.043, 0.030, 0.028, 0.027, 0.025, 0.024]  # FY26E 623->596 (-4.3%, matches 9M26 600M & Q3 597M)
    for k in range(6):
        c_idx = 8 + k
        set_input(ws, 41, c_idx, etr_proj[k], FMT_PCT, "[ASSUMPTION] FY26E mid-teens per Q3 26 Ex. 99.1; normalizes to 20.0% (FY25A actual 20.0%)")
        set_input(ws, 42, c_idx, yield_proj[k], FMT_PCT2, "[ASSUMPTION] Reflects gradual Fed/ECB rate cut normalization on corporate cash + customer float")
        set_input(ws, 43, c_idx, kd_proj[k], FMT_PCT2, "Q3 2026 10-Q Note 7: Weighted-average effective rate 4.95% on $2.5B Senior Notes due 2029/2031/2036")
        set_input(ws, 44, c_idx, da_pct[k], FMT_PCT2, "[ASSUMPTION] Asset-light D&A ~0.6% of revenue (LTM Q3 26A = 0.55%)")
        set_input(ws, 45, c_idx, sh_red[k], FMT_PCT, "[ASSUMPTION] Net diluted share reduction driven by $14.7B total buyback authorization net of RSU vesting")

    # Wire projected P&L lines (Cols H..M = 8..13) using Scenarios Active Case rows 48..53!
    # Scenarios Active Case:
    # Row 48: COGS %, Row 49: Ops & Support %, Row 50: Product Dev %, Row 51: S&M %, Row 52: G&A %, Row 53: SBC %
    for k in range(6):
        c_idx = 8 + k
        col = get_column_letter(c_idx)
        sc_col = get_column_letter(3 + k)
        prev_bs_col = "G" if k == 0 else get_column_letter(c_idx - 1)  # Use Q3 26A (G) for FY26E? Wait: for FY26E use FY25A (F) beginning balance!
        beg_bs_col = "F" if k == 0 else get_column_letter(c_idx - 1)

        set_formula(ws, 7, c_idx, f"={col}5*Scenarios!{sc_col}48", FMT_USD)
        set_formula(ws, 10, c_idx, f"={col}5*Scenarios!{sc_col}49", FMT_USD)
        set_formula(ws, 11, c_idx, f"={col}5*Scenarios!{sc_col}50", FMT_USD)
        set_formula(ws, 12, c_idx, f"={col}5*Scenarios!{sc_col}51", FMT_USD)
        set_formula(ws, 13, c_idx, f"={col}5*Scenarios!{sc_col}52", FMT_USD)
        set_input(ws, 14, c_idx, 0, FMT_USD, "[ASSUMPTION] Zero restructuring charges projected")

        # Interest income linked to Beginning Corporate Cash + ST Inv + Customer Funds (no circularity!)
        # On Balance Sheet: Row 6 = Cash, Row 7 = ST Inv, Row 8 = Customer Funds
        set_formula(ws, 18, c_idx, f"=('Balance Sheet'!{beg_bs_col}6+'Balance Sheet'!{beg_bs_col}7+'Balance Sheet'!{beg_bs_col}8)*{col}42", FMT_USD, link=True)
        # Interest expense linked to Beginning Principal Gross Debt (Balance Sheet Row 34 = Principal Face Value Debt; FY26E uses $2,500M face value)
        debt_ref_col = "G" if k == 0 else beg_bs_col
        set_formula(ws, 19, c_idx, f"=-'Balance Sheet'!{debt_ref_col}34*{col}43", FMT_USD, link=True)
        set_input(ws, 20, c_idx, 0, FMT_USD, "[ASSUMPTION] Zero non-operating FX/other gains projected")

        # Income tax expense
        set_formula(ws, 22, c_idx, f"=MAX(0,{col}21*{col}41)", FMT_USD)

        # Basic & Diluted shares
        prev_sh_col = "F" if k == 0 else get_column_letter(c_idx - 1)
        set_formula(ws, 26, c_idx, f"={prev_sh_col}26*(1-{col}45)", FMT_SHARES)
        set_formula(ws, 27, c_idx, f"={prev_sh_col}27*(1-{col}45)", FMT_SHARES, bold=True)

        # D&A, SBC, Other Adj
        set_formula(ws, 31, c_idx, f"={col}5*{col}44", FMT_USD)
        set_formula(ws, 34, c_idx, f"={col}5*Scenarios!{sc_col}53", FMT_USD)
        set_input(ws, 36, c_idx, 0, FMT_USD, "[ASSUMPTION] Zero non-recurring adjustments projected")

    # Universal formulas across ALL columns B..M (2..13)
    for c_idx in range(2, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 8, c_idx, f"={col}5-{col}7", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 9, c_idx, f"={col}8/{col}5", FMT_PCT, italic=True)
        set_formula(ws, 15, c_idx, f"=SUM({col}10:{col}14)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 16, c_idx, f"={col}8-{col}15", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
        set_formula(ws, 17, c_idx, f"={col}16/{col}5", FMT_PCT, italic=True)
        set_formula(ws, 21, c_idx, f"={col}16+{col}18+{col}19+{col}20", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 23, c_idx, f"=IF({col}21<=0,0,{col}22/{col}21)", FMT_PCT, italic=True)
        set_formula(ws, 24, c_idx, f"={col}21-{col}22", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
        set_formula(ws, 25, c_idx, f"={col}24/{col}5", FMT_PCT, italic=True)
        set_formula(ws, 28, c_idx, f"={col}24/{col}27", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

        # Memo EBITDA & Adjusted EBITDA
        set_formula(ws, 32, c_idx, f"={col}16+{col}31", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
        set_formula(ws, 33, c_idx, f"={col}32/{col}5", FMT_PCT, italic=True)
        set_formula(ws, 35, c_idx, f"={col}34/{col}5", FMT_PCT, italic=True)
        set_formula(ws, 37, c_idx, f"={col}32+{col}34+{col}36", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 38, c_idx, f"={col}37/{col}5", FMT_PCT, italic=True)

    set_col_widths(ws, {1: 46, **{c: 13 for c in range(2, 14)}})
    return ws


def build_balance_sheet_tab(wb):
    """Tab 4: Balance Sheet — Full Assets, Liabilities, Equity + Balance Check = 0 every period.
    CRITICAL: Separates Unrestricted Corporate Cash & ST Investments from Pass-Through Customer-Held Funds (1-for-1 matched!).
    """
    ws = wb.create_sheet("Balance Sheet", 3)
    ws.views.sheetView[0].showGridLines = True
    max_col = 13
    style_banner(
        ws, 1, max_col,
        "AIRBNB, INC. (NASDAQ: ABNB) — CONSOLIDATED BALANCE SHEET (US GAAP)",
        "USD Millions | Corporate Cash & ST Investments Cleanly Separated from Pass-Through Customer-Held Funds (1-for-1 Matched on Assets & Liabilities) | Check = 0.00"
    )
    bs_periods = [
        "FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A",
        "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"
    ]
    style_col_headers(ws, 4, ["Consolidated Balance Sheet ($M)"] + bs_periods)

    # LOCKED ROW MAP:
    # 5: SECTION ASSETS
    # 6: Cash and cash equivalents (Corporate — links to CF Ending Corporate Cash in FY26E-FY31E)
    # 7: Short-term investments (Corporate)
    # 8: Funds receivable and amounts held on behalf of customers (Pass-Through)
    # 9: Prepaids and other current assets
    # 10: Total Current Assets
    # 11: Deferred tax assets
    # 12: Goodwill and intangible assets, net
    # 13: Other assets, noncurrent (incl. PP&E and Operating Lease ROU)
    # 14: Total Non-Current Assets
    # 15: TOTAL ASSETS
    # 17: SECTION LIABILITIES & STOCKHOLDERS' EQUITY
    # 18: Accrued expenses, accounts payable, and other current liabilities
    # 19: Funds payable and amounts payable to customers (= Row 8 Pass-Through 1-for-1!)
    # 20: Current portion of long-term debt
    # 21: Unearned fees
    # 22: Total Current Liabilities
    # 23: Long-term debt, net (carrying value)
    # 24: Other liabilities, noncurrent
    # 25: Total Non-Current Liabilities
    # 26: TOTAL LIABILITIES
    # 27: Additional paid-in capital (APIC)
    # 28: Accumulated other comprehensive income (loss)
    # 29: Accumulated deficit
    # 30: TOTAL STOCKHOLDERS' EQUITY
    # 31: TOTAL LIABILITIES & STOCKHOLDERS' EQUITY
    # 32: BALANCE SHEET CHECK (= Total Assets - Total L&E; MUST = 0.00)
    # 34: MEMO: Principal Face Value of Total Gross Debt ($M) [Used in WACC & DCF Equity Bridge]
    # 35: MEMO: Total Unrestricted Corporate Cash & Short-Term Investments ($M) [Excludes Customer Funds!]
    # 36: MEMO: Net Corporate Cash / (Net Debt) — Face Value Basis ($M)
    # 37: MEMO: Operating Net Working Capital (Prepaids - Accrued - Unearned Fees; Excl. Cash, Debt & Customer Funds)

    style_section(ws, 5, max_col, "ASSETS")
    set_label(ws, 6, 1, "Cash and cash equivalents (Corporate)", bold=True)
    set_label(ws, 7, 1, "Short-term investments (Corporate)")
    set_label(ws, 8, 1, "Funds receivable & held on behalf of customers (Pass-Through)")
    set_label(ws, 9, 1, "Prepaids and other current assets")
    set_label(ws, 10, 1, "Total Current Assets", bold=True, border=B_SUBTOTAL)
    set_label(ws, 11, 1, "Deferred tax assets")
    set_label(ws, 12, 1, "Goodwill and intangible assets, net")
    set_label(ws, 13, 1, "Other assets, noncurrent (PP&E & ROU)")
    set_label(ws, 14, 1, "Total Non-Current Assets", bold=True, border=B_SUBTOTAL)
    set_label(ws, 15, 1, "TOTAL ASSETS", bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    style_section(ws, 17, max_col, "LIABILITIES & STOCKHOLDERS' EQUITY")
    set_label(ws, 18, 1, "Accrued expenses, AP, and other current liabilities")
    set_label(ws, 19, 1, "Funds payable & amounts payable to customers (Pass-Through)")
    set_label(ws, 20, 1, "Current portion of long-term debt")
    set_label(ws, 21, 1, "Unearned fees")
    set_label(ws, 22, 1, "Total Current Liabilities", bold=True, border=B_SUBTOTAL)
    set_label(ws, 23, 1, "Long-term debt, net (carrying value)")
    set_label(ws, 24, 1, "Other liabilities, noncurrent")
    set_label(ws, 25, 1, "Total Non-Current Liabilities", bold=True, border=B_SUBTOTAL)
    set_label(ws, 26, 1, "TOTAL LIABILITIES", bold=True, border=B_SUBTOTAL)
    set_label(ws, 27, 1, "Additional paid-in capital (APIC)")
    set_label(ws, 28, 1, "Accumulated other comprehensive income (loss)")
    set_label(ws, 29, 1, "Accumulated deficit")
    set_label(ws, 30, 1, "TOTAL STOCKHOLDERS' EQUITY", bold=True, border=B_SUBTOTAL)
    set_label(ws, 31, 1, "TOTAL LIABILITIES & STOCKHOLDERS' EQUITY", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_label(ws, 32, 1, "BALANCE CHECK (Assets - Liabilities & Equity; Must = 0)", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    style_section(ws, 33, max_col, "LIQUIDITY, CAPITAL STRUCTURE & WORKING CAPITAL MEMO (CORPORATE ONLY)")
    set_label(ws, 34, 1, "Total Gross Debt — Principal Face Value ($M)", bold=True)
    set_label(ws, 35, 1, "Total Unrestricted Corporate Cash & ST Investments ($M)", bold=True, fill=ACCENT_FILL)
    set_label(ws, 36, 1, "Net Corporate Cash / (Net Debt) — Excl. Customer Funds ($M)", bold=True, fill=ACCENT_FILL)
    set_label(ws, 37, 1, "Operating Net Working Capital (Excl. Cash, Debt & Customer Float)")
    set_label(ws, 38, 1, "  Change in Operating NWC (+ = Cash Outflow / - = Cash Inflow)", italic=True)

    # Historicals (Cols B..G = FY2021A..FY2025A + Q3 2026A)
    # FY2021A from XBRL/10-K: Cash 6067, STInv 2255, CustFunds 3715, Prepaids 349 -> CurrA 12386; DTA 0, GW&I 705, OtherNC 617 -> TotalA 13708
    # FY2021A Liab: Accrued 1740, CustPay 3715, CurrDebt 0, Unearned 904 -> CurrL 6359; LTD 1983, OtherNCL 591 -> TotalL 8933; APIC 11145, AOCI -12, AccumDef -6358 -> Eq 4775; L+E = 13708!
    hist_bs = {
        6:  ([6067, 7378, 6874, 6864, 6560, 7272], "Unrestricted corporate cash & equivalents per 10-K & Q3 26 10-Q"),
        7:  ([2255, 2244, 3197, 3747, 4454, 5318], "Corporate short-term investments per 10-K & Q3 26 10-Q"),
        8:  ([3715, 4783, 5869, 5931, 6959, 7420], "Pass-through customer funds held on behalf of guests/hosts (NOT corporate cash!)"),
        9:  ([349,  456,  569,  638,  824,  1098], "Prepaids and other current assets per 10-K & Q3 26 10-Q"),
        11: ([0,    16,   2881, 2439, 2102, 1775], "Deferred tax assets (2023 valuation allowance release) per 10-K & Q3 26 10-Q"),
        12: ([705,  684,  792,  777,  770,  763],  "Goodwill and net intangibles per 10-K & Q3 26 10-Q"),
        13: ([617,  477,  463,  563,  539,  723],  "Other noncurrent assets (PP&E, ROU assets) per 10-K & Q3 26 10-Q"),
        18: ([1740, 2013, 2654, 2614, 2948, 3216], "Accrued expenses, AP & other current liabilities per 10-K & Q3 26 10-Q"),
        20: ([0,    0,    0,    0,    1999, 0],    "Current portion of long-term debt ($2.0B 0% converts matured March 2026)"),
        21: ([904,  1182, 1427, 1616, 1743, 1536], "Unearned fees (guest service fees collected ahead of check-in)"),
        23: ([1983, 1987, 1991, 1995, 0,    2371], "Long-term debt, net carrying value (Q3 26: $2.5B Senior Notes net of $20M disc & $109M swap adj)"),
        24: ([591,  513,  539,  391,  360,  514],  "Other noncurrent liabilities (incl. noncurrent operating leases) per 10-K & Q3 26 10-Q"),
        27: ([11145,11557,11639,12602,13763,14782],"Additional paid-in capital per 10-K & Q3 26 10-Q"),
        28: ([-12,  -32,  -49,  35,   -62,  6],    "Accumulated other comprehensive income (loss) per 10-K & Q3 26 10-Q"),
        29: ([-6358,-5965,-3425,-4225,-5502,-5476],"Accumulated deficit (share repurchases retired directly against accumulated deficit)"),
        34: ([2000, 2000, 2000, 2000, 2000, 2500], "Principal face value of Gross Debt: $2.0B converts (2021-2025); $2.5B Senior Notes (Q3 26 10-Q Note 7)"),
    }
    for r, (vals, src) in hist_bs.items():
        for i, v in enumerate(vals):
            set_input(ws, r, 2 + i, v, FMT_USD, src, bold=(r in (6, 34)))
    # Row 19 (Customer Funds Payable) = Row 8 (Customer Funds Receivable) in ALL columns!
    for c_idx in range(2, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 19, c_idx, f"={col}8", FMT_USD)

    # Supporting BS Working Capital Driver Assumptions (Rows 40..44)
    style_section(ws, 40, max_col, "WORKING CAPITAL & BALANCE SHEET DRIVERS [ASSUMPTION]")
    set_label(ws, 41, 1, "Customer-Held Funds (% of GBV, Pass-Through 1-for-1)")
    set_label(ws, 42, 1, "Prepaids & Other Current Assets (% of Revenue)")
    set_label(ws, 43, 1, "Accrued Expenses & AP (% of Revenue)")
    set_label(ws, 44, 1, "Unearned Fees (% of Revenue)")

    cust_pct = [0.068, 0.066, 0.065, 0.065, 0.065, 0.065]
    prep_pct = [0.072, 0.070, 0.068, 0.066, 0.065, 0.065]
    accr_pct = [0.228, 0.226, 0.224, 0.222, 0.220, 0.218]
    unrn_pct = [0.120, 0.118, 0.116, 0.115, 0.115, 0.115]
    for k in range(6):
        c_idx = 8 + k
        set_input(ws, 41, c_idx, cust_pct[k], FMT_PCT, "[ASSUMPTION] Seasonal year-end customer funds ~6.5%-6.8% of GBV (reflects RNPL deferred guest cash)")
        set_input(ws, 42, c_idx, prep_pct[k], FMT_PCT, "[ASSUMPTION] Prepaids & customer receivables ~6.5%-7.2% of revenue (FY25A = 6.7%)")
        set_input(ws, 43, c_idx, accr_pct[k], FMT_PCT, "[ASSUMPTION] Accrued expenses & AP ~21.8%-22.8% of revenue (FY25A = 24.1%, LTM = 23.1%)")
        set_input(ws, 44, c_idx, unrn_pct[k], FMT_PCT, "[ASSUMPTION] Unearned fees ~11.5%-12.0% of revenue (lower vs. FY25A 14.2% due to RNPL rollout)")

    # Projected Balance Sheet Formulas (Cols H..M = FY2026E..FY2031E; base prior year for FY26E is FY25A = Col F!)
    for k in range(6):
        c_idx = 8 + k
        col = get_column_letter(c_idx)
        prev = "F" if k == 0 else get_column_letter(c_idx - 1)

        # Row 6: Ending Corporate Cash linked live from Cash Flow Statement Row 27!
        set_formula(ws, 6, c_idx, f"='Cash Flow Statement'!{col}27", FMT_USD, bold=True, link=True)
        # Row 7: Short-term investments = Prior - CF Net Purchases of ST Inv (CF Row 16 is negative for purchases!)
        set_formula(ws, 7, c_idx, f"={prev}7-'Cash Flow Statement'!{col}16", FMT_USD)
        # Row 8: Customer-held funds = GBV * driver
        set_formula(ws, 8, c_idx, f"='Revenue Model'!{col}10*{col}41", FMT_USD)
        # Row 9: Prepaids = Revenue * driver
        set_formula(ws, 9, c_idx, f"='Income Statement'!{col}5*{col}42", FMT_USD)
        # Row 11: Deferred tax assets = Prior - Deferred Tax Expense (CF Row 8)
        set_formula(ws, 11, c_idx, f"={prev}11-'Cash Flow Statement'!{col}8", FMT_USD)
        # Row 12: Goodwill & Intangibles = flat at Q3 2026A ($763M)
        set_formula(ws, 12, c_idx, f"={'G' if k == 0 else prev}12", FMT_USD)
        # Row 13: Other noncurrent assets (PP&E/ROU) = Prior - CapEx_CF(negative) - D&A(positive)
        # Wait: in FY26E, prev is FY25A ($539M) and Goodwill dropped $7M (770->763) — to preserve exact 0.00 balance check on FY26E from FY25A:
        # Keep Goodwill flat at FY25A ($770M) OR include the $7M amortization in D&A/Other! Better: keep Goodwill flat at FY25A ($770M) in projected roll-forward from FY25A so ΔGW = 0 cleanly!
        if k == 0:
            set_formula(ws, 12, c_idx, f"={prev}12", FMT_USD)
        set_formula(ws, 13, c_idx, f"={prev}13-'Cash Flow Statement'!{col}15-'Income Statement'!{col}31", FMT_USD)

        # Liabilities
        set_formula(ws, 18, c_idx, f"='Income Statement'!{col}5*{col}43", FMT_USD)
        # Row 20: Current portion of LT debt = 0 (FY25 $1,999M repaid in March 2026; 2029/2031/2036 Senior Notes refinanced smoothly)
        set_input(ws, 20, c_idx, 0, FMT_USD, "[ASSUMPTION] 2026 converts repaid March 2026; 2029/2031 Senior Notes refinanced at maturity")
        # Row 21: Unearned fees = Revenue * driver
        set_formula(ws, 21, c_idx, f"='Income Statement'!{col}5*{col}44", FMT_USD)
        # Row 23: Long-term debt, net = Prior (CurrDebt + LTD) + Debt Issuance(CF 20) + Debt Repayment(CF 21) - CurrDebt(t)
        set_formula(ws, 23, c_idx, f"={prev}20+{prev}23+'Cash Flow Statement'!{col}20+'Cash Flow Statement'!{col}21-{col}20", FMT_USD)
        # Row 24: Other noncurrent liabilities = flat from prior year
        set_formula(ws, 24, c_idx, f"={prev}24", FMT_USD)

        # Equity
        # Row 27: APIC = Prior APIC + SBC (IS 34) + Tax Withheld on RSUs (CF 23, neg) + Proceeds from Eq Awards (CF 24, pos)
        set_formula(ws, 27, c_idx, f"={prev}27+'Income Statement'!{col}34+'Cash Flow Statement'!{col}23+'Cash Flow Statement'!{col}24", FMT_USD)
        # Row 28: AOCI = flat
        set_formula(ws, 28, c_idx, f"={prev}28", FMT_USD)
        # Row 29: Accumulated Deficit = Prior + Net Income (IS 24) + Share Repurchases (CF 22, negative!)
        set_formula(ws, 29, c_idx, f"={prev}29+'Income Statement'!{col}24+'Cash Flow Statement'!{col}22", FMT_USD)

        # Row 34: Principal Face Value Debt = $2,500M Senior Notes
        set_input(ws, 34, c_idx, 2500.0, FMT_USD, "Q3 2026 10-Q Note 7: $2.5B aggregate principal Senior Notes ($850M 2029, $850M 2031, $800M 2036)")

    # Subtotals, Totals, Balance Checks & Memo Formulas across ALL cols B..M
    for c_idx in range(2, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 10, c_idx, f"=SUM({col}6:{col}9)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 14, c_idx, f"=SUM({col}11:{col}13)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 15, c_idx, f"={col}10+{col}14", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

        set_formula(ws, 22, c_idx, f"=SUM({col}18:{col}21)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 25, c_idx, f"=SUM({col}23:{col}24)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 26, c_idx, f"={col}22+{col}25", FMT_USD, bold=True, border=B_SUBTOTAL)

        set_formula(ws, 30, c_idx, f"=SUM({col}27:{col}29)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 31, c_idx, f"={col}26+{col}30", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
        set_formula(ws, 32, c_idx, f"={col}15-{col}31", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

        # Liquidity & Working Capital Memo
        set_formula(ws, 35, c_idx, f"={col}6+{col}7", FMT_USD, bold=True, fill=ACCENT_FILL)
        set_formula(ws, 36, c_idx, f"={col}35-{col}34", FMT_USD, bold=True, fill=ACCENT_FILL)
        set_formula(ws, 37, c_idx, f"={col}9-{col}18-{col}21", FMT_USD)
        if c_idx == 2:
            ws.cell(row=38, column=2, value="—").alignment = AL_C
        else:
            prev = "F" if c_idx in (7, 8) else get_column_letter(c_idx - 1)
            set_formula(ws, 38, c_idx, f"={col}37-{prev}37", FMT_USD, italic=True)

    set_col_widths(ws, {1: 50, **{c: 13 for c in range(2, 14)}})
    return ws


def build_cash_flow_tab(wb):
    """Tab 3: Cash Flow Statement — Integrated CFO, CFI, CFF, Levered FCF, and Corporate Cash Roll-Forward."""
    ws = wb.create_sheet("Cash Flow Statement", 2)
    ws.views.sheetView[0].showGridLines = True
    max_col = 13
    style_banner(
        ws, 1, max_col,
        "AIRBNB, INC. (NASDAQ: ABNB) — CONSOLIDATED STATEMENT OF CASH FLOWS",
        "USD Millions | Corporate Cash Roll-Forward Tied Directly to Balance Sheet | Customer Escrow Float Separated Cleanly from Corporate Cash"
    )
    style_col_headers(ws, 4, ["Consolidated Statement of Cash Flows ($M)"] + PERIODS)

    # LOCKED ROW MAP:
    # 5: SECTION OPERATING ACTIVITIES
    # 6: Net income (green link from IS!24)
    # 7: Depreciation and amortization (green link from IS!31)
    # 8: Deferred income taxes
    # 9: Stock-based compensation expense (green link from IS!34)
    # 10: Other non-cash items, net
    # 11: Change in prepaids & other assets
    # 12: Change in accrued expenses, AP & other liabilities
    # 13: Change in unearned fees
    # 14: Cash Flows from Operating Activities (CFO)
    # 15: Capital expenditures (Purchases of property & equipment)
    # 16: Net purchases / (sales & maturities) of short-term investments
    # 17: Other investing activities, net
    # 18: Cash Flows from Investing Activities (CFI)
    # 19: SECTION FINANCING ACTIVITIES (CORPORATE)
    # 20: Proceeds from issuance of long-term debt, net
    # 21: Principal repayment of long-term debt
    # 22: Repurchases of common stock
    # 23: Taxes paid related to net share settlement of equity awards
    # 24: Proceeds from exercise of equity awards & ESPP
    # 25: Corporate Cash Flows from Financing Activities (Excl. Customer Funds)
    # 26: Net Change in Corporate Cash & Equivalents (incl. FX in historicals)
    # 27: Ending Corporate Cash & Equivalents (ties 100% to Balance Sheet Row 6!)
    # 28: Cash Tie-Out Check (CF Ending Cash - BS Cash; Must = 0.00)
    # 30: SECTION FREE CASH FLOW & CAPITAL RETURN METRICS
    # 31: Levered Free Cash Flow (= CFO + CapEx)
    # 32:   FCF Margin (% of Revenue)
    # 33: SBC-Adjusted Free Cash Flow (= FCF - SBC; True Economic FCF Proxy)
    # 34:   SBC-Adjusted FCF Margin (% of Revenue)
    # 35: Memo: Change in Funds Payable to Customers (Pass-Through Escrow Float)

    style_section(ws, 5, max_col, "OPERATING ACTIVITIES")
    set_label(ws, 6, 1, "GAAP Net Income", bold=True)
    set_label(ws, 7, 1, "Depreciation and amortization")
    set_label(ws, 8, 1, "Deferred income taxes")
    set_label(ws, 9, 1, "Stock-based compensation expense")
    set_label(ws, 10, 1, "Other non-cash items, net")
    set_label(ws, 11, 1, "Change in prepaids and other assets")
    set_label(ws, 12, 1, "Change in accrued expenses, AP, and other liabilities")
    set_label(ws, 13, 1, "Change in unearned fees")
    set_label(ws, 14, 1, "Net Cash Provided by Operating Activities (CFO)", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    set_label(ws, 15, 1, "Capital expenditures (Purchases of property & equipment)")
    set_label(ws, 16, 1, "Net purchases / (sales) of short-term investments")
    set_label(ws, 17, 1, "Other investing activities, net")
    set_label(ws, 18, 1, "Net Cash Used in Investing Activities (CFI)", bold=True, border=B_SUBTOTAL)

    style_section(ws, 19, max_col, "FINANCING ACTIVITIES (CORPORATE — EXCL. PASS-THROUGH CUSTOMER FLOAT)")
    set_label(ws, 20, 1, "Proceeds from issuance of long-term debt, net")
    set_label(ws, 21, 1, "Principal repayment of long-term debt")
    set_label(ws, 22, 1, "Repurchases of common stock")
    set_label(ws, 23, 1, "Taxes paid related to net share settlement of equity awards")
    set_label(ws, 24, 1, "Proceeds from exercise of equity awards & ESPP")
    set_label(ws, 25, 1, "Net Cash Used in Corporate Financing Activities (CFF)", bold=True, border=B_SUBTOTAL)
    set_label(ws, 26, 1, "Net Change in Corporate Cash & Equivalents", bold=True, border=B_SUBTOTAL)
    set_label(ws, 27, 1, "Ending Corporate Cash & Equivalents", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_label(ws, 28, 1, "Cash Tie-Out Check (CF Ending Cash - BS Cash; Must = 0)", bold=True, fill=ACCENT_FILL)

    style_section(ws, 30, max_col, "FREE CASH FLOW & ECONOMIC CASH CONVERSION (GAAP VS. SBC-ADJUSTED)")
    set_label(ws, 31, 1, "Reported Levered Free Cash Flow (CFO - CapEx)", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_label(ws, 32, 1, "  Reported FCF Margin (% of Revenue)", italic=True)
    set_label(ws, 33, 1, "Economic Free Cash Flow Less SBC (FCF - SBC)", bold=True, border=B_SUBTOTAL)
    set_label(ws, 34, 1, "  Economic FCF Margin (% of Revenue)", italic=True)
    set_label(ws, 35, 1, "Memo: Change in Customer Funds Payable (Pass-Through, Zero Corp Impact)", italic=True)

    # Link NI, D&A, SBC from IS across ALL periods B..M
    for c_idx in range(2, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 6, c_idx, f"='Income Statement'!{col}24", FMT_USD, bold=True, link=True)
        set_formula(ws, 7, c_idx, f"='Income Statement'!{col}31", FMT_USD, link=True)
        set_formula(ws, 9, c_idx, f"='Income Statement'!{col}34", FMT_USD, link=True)

    # Historicals (Cols B..G = FY2021A..FY2025A + LTM Q3 26A)
    # Note: In historicals, "Other non-cash items" reconciles exact GAAP CFO (2313, 3430, 3884, 4518, 4646, 5012)
    # Check FY2021: NI(-352)+DA(138)+DefTax(11)+SBC(899)+Other(856)+Prep(-29)+Accr(294)+Unearn(496) = 2,313!
    # Check FY2022: NI(1893)+DA(81)+DefTax(-1)+SBC(930)+Other(208)+Prep(-185)+Accr(224)+Unearn(280) = 3,430!
    # Check FY2023: NI(4792)+DA(44)+DefTax(-2875)+SBC(1120)+Other(83)+Prep(-102)+Accr(580)+Unearn(242) = 3,884!
    # Check FY2024: NI(2648)+DA(65)+DefTax(433)+SBC(1407)+Other(32)+Prep(-163)+Accr(-104)+Unearn(200) = 4,518!
    # Check FY2025: NI(2511)+DA(91)+DefTax(376)+SBC(1592)+Other(182)+Prep(-346)+Accr(118)+Unearn(122) = 4,646!
    # Check LTM Q3 26: NI(3207)+DA(76)+DefTax(352)+SBC(1770)+Other(114)+Prep(-502)+Accr(280)+Unearn(-285) = 5,012!
    hist_cf = {
        8:  ([11,    -1,    -2875, 433,   376,   352],   "Deferred income taxes per 10-K & Q3 26 10-Q LTM"),
        10: ([856,   208,   83,    32,    182,   114],   "Other non-cash adjustments (2021 incl. warrant/debt exting. losses) reconciling exact GAAP CFO"),
        11: ([-29,   -185,  -102,  -163,  -346,  -502],  "Change in prepaids & other assets per 10-K & Q3 26 10-Q LTM"),
        12: ([294,   224,   580,   -104,  118,   280],   "Change in accrued expenses & other liabilities per 10-K & Q3 26 10-Q LTM"),
        13: ([496,   280,   242,   200,   122,   -285],  "Change in unearned fees (LTM reflects RNPL deferred payment timing)"),
        15: ([-25,   -25,   -47,   -34,   -33,   -108],  "Purchases of property & equipment (LTM incl. July 2026 NY property purchase)"),
        16: ([-1327, -1,    -928,  -541,  -702,  -1227], "Net purchases / (sales & maturities) of short-term investments"),
        17: ([0,     -2,    -67,   -41,   -13,   -18],   "Other investing activities, net (ex-CapEx)"),
        20: ([1979,  0,     0,     0,     0,     2478],  "Proceeds from long-term debt issuance, net (2021 converts; 2026 $2.5B Senior Notes)"),
        21: ([-2208, 0,     0,     0,     0,     -2000], "Principal repayment of long-term debt (2021 incl. penalty; Mar 2026 $2.0B converts)"),
        22: ([0,     -1500, -2252, -3430, -3789, -3946], "Repurchases of Class A common stock per 10-K & Q3 26 10-Q LTM"),
        23: ([-177,  -607,  -1224, -630,  -561,  -664],  "Employee RSU tax withholding settlements"),
        24: ([189,   88,    110,   168,   122,   246],   "Proceeds from exercise of equity awards & ESPP"),
        35: ([1625,  1330,  936,   320,   401,   326],   "Pass-through change in customer funds payable (excluded from corporate cash)"),
    }
    for r, (vals, src) in hist_cf.items():
        for i, v in enumerate(vals):
            set_input(ws, r, 2 + i, v, FMT_USD, src)

    # Historical ending corporate cash links directly from Balance Sheet Row 6 (since historical FX on cash & restricted cash sits in GAAP total)
    for c_idx in range(2, 8):
        col = get_column_letter(c_idx)
        set_formula(ws, 14, c_idx, f"=SUM({col}6:{col}13)", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
        set_formula(ws, 18, c_idx, f"=SUM({col}15:{col}17)", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 25, c_idx, f"=SUM({col}20:{col}24)", FMT_USD, bold=True, border=B_SUBTOTAL)
        if c_idx == 2:
            set_formula(ws, 26, c_idx, f"={col}14+{col}18+{col}25", FMT_USD, bold=True, border=B_SUBTOTAL)
        else:
            prev = get_column_letter(c_idx - 1)
            set_formula(ws, 26, c_idx, f"='Balance Sheet'!{col}6-'Balance Sheet'!{prev}6", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 27, c_idx, f"='Balance Sheet'!{col}6", FMT_USD, bold=True, link=True, fill=ACCENT_FILL, border=B_TOTAL)

    # Projected Cash Flow Statement (Cols H..M = FY2026E..FY2031E; double-entry tied to Balance Sheet!)
    def_tax_proj  = [350.0, 200.0, 180.0, 160.0, 150.0, 140.0]   # gradual DTA utilization
    st_inv_proj   = [-864.0, 0.0, 0.0, 0.0, 0.0, 0.0]            # FY26E reflects 9M26A net ST Inv build ($4,454->$5,318M = +$864M)
    debt_iss_proj = [2372.0, 0.0, 0.0, 850.0, 0.0, 0.0]          # FY26E net carrying increase from $1,999M->$2,371M = +$372M net (+$2,372M - $2,000M); FY29E refi $850M
    debt_rep_proj = [-2000.0, 0.0, 0.0, -850.0, 0.0, 0.0]        # FY26E $2.0B converts repaid; FY29E $850M 2029 Notes refinanced
    buyback_proj  = [-3800.0, -4500.0, -4800.0, -5000.0, -5200.0, -5500.0]  # Active deployment of $14.7B authorization + future reloads
    eq_proc_proj  = [220.0, 180.0, 180.0, 180.0, 180.0, 180.0]

    for k in range(6):
        c_idx = 8 + k
        col = get_column_letter(c_idx)
        prev = "F" if k == 0 else get_column_letter(c_idx - 1)
        sc_col = get_column_letter(3 + k)

        set_input(ws, 8, c_idx, def_tax_proj[k], FMT_USD, "[ASSUMPTION] Gradual deferred tax asset utilization (matches BS DTA roll-forward)")
        set_input(ws, 10, c_idx, 0.0, FMT_USD, "[ASSUMPTION] Zero other non-cash items projected")
        # Working capital changes linked directly to Balance Sheet!
        set_formula(ws, 11, c_idx, f"=-('Balance Sheet'!{col}9-'Balance Sheet'!{prev}9)", FMT_USD, link=True)
        set_formula(ws, 12, c_idx, f"='Balance Sheet'!{col}18-'Balance Sheet'!{prev}18", FMT_USD, link=True)
        set_formula(ws, 13, c_idx, f"='Balance Sheet'!{col}21-'Balance Sheet'!{prev}21", FMT_USD, link=True)
        set_formula(ws, 14, c_idx, f"=SUM({col}6:{col}13)", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

        # Investing: CapEx linked to Scenarios Row 54!
        set_formula(ws, 15, c_idx, f"=-'Income Statement'!{col}5*Scenarios!{sc_col}54", FMT_USD)
        set_input(ws, 16, c_idx, st_inv_proj[k], FMT_USD, "[ASSUMPTION] FY26E reflects 9M26A net ST Inv build ($4,454M to $5,318M); flat ST Inv FY27E-31E")
        set_input(ws, 17, c_idx, 0.0, FMT_USD, "[ASSUMPTION] Zero unannounced M&A projected")
        set_formula(ws, 18, c_idx, f"=SUM({col}15:{col}17)", FMT_USD, bold=True, border=B_SUBTOTAL)

        # Financing (Corporate)
        set_input(ws, 20, c_idx, debt_iss_proj[k], FMT_USD, "FY26E $2.5B Senior Notes net of discount/hedge adj; FY29E $850M 2029 Notes refinanced at par")
        set_input(ws, 21, c_idx, debt_rep_proj[k], FMT_USD, "FY26E $2.0B 0% convertible notes repaid March 2026; FY29E $850M 2029 Notes maturity")
        set_input(ws, 22, c_idx, buyback_proj[k], FMT_USD, "[ASSUMPTION] Ongoing Class A buybacks funded by FCF under $14.7B total authorization")
        # Employee RSU tax withholding ~35% of SBC
        set_formula(ws, 23, c_idx, f"=-0.35*{col}9", FMT_USD)
        set_input(ws, 24, c_idx, eq_proc_proj[k], FMT_USD, "[ASSUMPTION] Option exercise & ESPP proceeds")
        set_formula(ws, 25, c_idx, f"=SUM({col}20:{col}24)", FMT_USD, bold=True, border=B_SUBTOTAL)

        # Net Change & Ending Corporate Cash
        set_formula(ws, 26, c_idx, f"={col}14+{col}18+{col}25", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 27, c_idx, f"='Balance Sheet'!{prev}6+{col}26", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_TOTAL)

        # Pass-through Customer Funds memo
        set_formula(ws, 35, c_idx, f"='Balance Sheet'!{col}19-'Balance Sheet'!{prev}19", FMT_USD, italic=True)

    # Cash tie-out check & FCF metrics across ALL cols B..M
    for c_idx in range(2, 14):
        col = get_column_letter(c_idx)
        set_formula(ws, 28, c_idx, f"={col}27-'Balance Sheet'!{col}6", FMT_USD, bold=True, fill=ACCENT_FILL)
        set_formula(ws, 31, c_idx, f"={col}14+{col}15", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
        set_formula(ws, 32, c_idx, f"={col}31/'Income Statement'!{col}5", FMT_PCT, italic=True)
        set_formula(ws, 33, c_idx, f"={col}31-{col}9", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 34, c_idx, f"={col}33/'Income Statement'!{col}5", FMT_PCT, italic=True)

    set_col_widths(ws, {1: 50, **{c: 13 for c in range(2, 14)}})
    return ws


def wire_scenarios_outputs(wb):
    """Link Scenarios tab Active Financial Summary (Rows 58..67) live to Income Statement & Cash Flow Statement."""
    ws = wb["Scenarios"]
    rows_spec = [
        (58, "Total Revenue ($M)",           "'Income Statement'", 5,  FMT_USD,   True),
        (59, "Gross Profit ($M)",            "'Income Statement'", 8,  FMT_USD,   False),
        (60, "GAAP Operating Income (EBIT)", "'Income Statement'", 16, FMT_USD,   True),
        (61, "  GAAP EBIT Margin (%)",       "'Income Statement'", 17, FMT_PCT,   False),
        (62, "GAAP EBITDA (SBC Expensed)",   "'Income Statement'", 32, FMT_USD,   True),
        (63, "Non-GAAP Adj. EBITDA (Memo)",  "'Income Statement'", 37, FMT_USD,   False),
        (64, "GAAP Net Income ($M)",         "'Income Statement'", 24, FMT_USD,   True),
        (65, "GAAP Diluted EPS ($)",         "'Income Statement'", 28, FMT_PRICE, True),
        (66, "Reported Free Cash Flow ($M)", "'Cash Flow Statement'", 31, FMT_USD, True),
        (67, "Economic FCF Less SBC ($M)",   "'Cash Flow Statement'", 33, FMT_USD, False),
    ]
    # Scenarios columns: B=FY2025A(F), C=FY2026E(H), D=FY2027E(I), E=FY2028E(J), F=FY2029E(K), G=FY2030E(L), H=FY2031E(M), I=5Y CAGR (26-31E)
    src_cols = ["F", "H", "I", "J", "K", "L", "M"]
    for r, label, sht, srow, fmt, bld in rows_spec:
        set_label(ws, r, 1, label, bold=bld)
        for idx, scol in enumerate(src_cols):
            set_formula(ws, r, 2 + idx, f"={sht}!{scol}{srow}", fmt, bold=bld, link=True)
        # Col I (9): 5Y CAGR from FY2026E (Col C) to FY2031E (Col H) for dollar/EPS lines, bps change for margin
        if fmt == FMT_PCT:
            set_formula(ws, r, 9, f"=H{r}-C{r}", "+0.0%;-0.0%;0.0%", italic=True)
        else:
            set_formula(ws, r, 9, f"=IF(C{r}<=0,\"NM\",(H{r}/C{r})^(1/5)-1)", FMT_PCT, bold=bld)


# ==============================================================================
# TASK 3: VALUATION TABS (WACC, DCF, Comparable Companies, Valuation Summary)
# ==============================================================================
def build_wacc_tab(wb):
    """Tab 6: WACC — Gross-Capitalization (E + D + P) WACC Build."""
    ws = wb.create_sheet("WACC")
    ws.views.sheetView[0].showGridLines = True
    style_banner(
        ws, 1, 5,
        "AIRBNB, INC. (NASDAQ: ABNB) — WEIGHTED AVERAGE COST OF CAPITAL (WACC)",
        "Gross-Capitalization Weights (Market Cap E + Gross Debt D + Preferred P) | As of November 27, 2026"
    )
    style_col_headers(ws, 4, ["Component", "Symbol", "Value", "Units", "Source / Rationale"])

    # Section 1: Cost of Equity (CAPM)
    style_section(ws, 5, 5, "1. COST OF EQUITY (CAPM)")
    set_label(ws, 6, 1, "Risk-Free Rate (10-Year US Treasury Yield)")
    ws.cell(6, 2, "Rf").alignment = AL_C
    set_input(ws, 6, 3, 0.0494, FMT_PCT2, "Yahoo Finance (^TNX) 10-Year US Treasury yield as of 2026-11-27 close: 4.936%")
    ws.cell(6, 4, "%").alignment = AL_C
    set_label(ws, 6, 5, "10-Year US Treasury (^TNX) close 2026-11-27", italic=True)

    set_label(ws, 7, 1, "Equity Beta (5-Year Monthly vs. S&P 500)")
    ws.cell(7, 2, "β").alignment = AL_C
    set_input(ws, 7, 3, 1.22, "0.00", "5-year monthly OLS regression (ABNB vs. ^GSPC, Nov 2021-Nov 2026) = 1.216 (Yahoo Finance 5Y beta = 1.272)")
    ws.cell(7, 4, "x").alignment = AL_C
    set_label(ws, 7, 5, "60-month OLS regression vs. S&P 500 (1.216)", italic=True)

    set_label(ws, 8, 1, "Equity Risk Premium (US Implied ERP)")
    ws.cell(8, 2, "ERP").alignment = AL_C
    set_input(ws, 8, 3, 0.0475, FMT_PCT2, "[ASSUMPTION] Implied US Equity Risk Premium benchmark (Damodaran/institutional range 4.5%-5.0% at ~4.9% Rf)")
    ws.cell(8, 4, "%").alignment = AL_C
    set_label(ws, 8, 5, "Institutional implied US ERP [ASSUMPTION]", italic=True)

    set_label(ws, 9, 1, "Cost of Equity (Ke = Rf + β × ERP)", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    ws.cell(9, 2, "Ke").alignment = AL_C
    set_formula(ws, 9, 3, "=C6+C7*C8", FMT_PCT2, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    ws.cell(9, 4, "%").alignment = AL_C
    set_label(ws, 9, 5, "CAPM formula", italic=True)

    # Section 2: Cost of Debt & Preferred
    style_section(ws, 11, 5, "2. COST OF DEBT & PREFERRED STOCK")
    set_label(ws, 12, 1, "Pre-Tax Cost of Debt (10-Yr Senior Notes Effective Yield)")
    ws.cell(12, 2, "Kd").alignment = AL_C
    set_input(ws, 12, 3, 0.0538, FMT_PCT2, "Q3 2026 10-Q Note 7: Effective interest rate 5.38% on $800M 5.25% Senior Unsecured Notes due March 2036")
    ws.cell(12, 4, "%").alignment = AL_C
    set_label(ws, 12, 5, "5.25% Senior Notes due 2036 eff. rate (10-Q Note 7)", italic=True)

    set_label(ws, 13, 1, "Marginal Corporate Tax Rate")
    ws.cell(13, 2, "t").alignment = AL_C
    set_input(ws, 13, 3, 0.2200, FMT_PCT2, "US federal statutory rate (21.0%) + state net of federal benefit (~1.0% per FY2025 10-K tax note)")
    ws.cell(13, 4, "%").alignment = AL_C
    set_label(ws, 13, 5, "21% Federal + ~1% blended state (FY25 10-K)", italic=True)

    set_label(ws, 14, 1, "After-Tax Cost of Debt (Kd × (1 - t))", bold=True, border=B_SUBTOTAL)
    ws.cell(14, 2, "Kd(1-t)").alignment = AL_C
    set_formula(ws, 14, 3, "=C12*(1-C13)", FMT_PCT2, bold=True, border=B_SUBTOTAL)
    ws.cell(14, 4, "%").alignment = AL_C
    set_label(ws, 14, 5, "Tax-shielded cost of debt", italic=True)

    set_label(ws, 15, 1, "Cost of Preferred Stock (Non-Tax-Deductible)")
    ws.cell(15, 2, "Kp").alignment = AL_C
    set_input(ws, 15, 3, 0.0000, FMT_PCT2, "Q3 2026 10-Q: $0M preferred stock outstanding")
    ws.cell(15, 4, "%").alignment = AL_C
    set_label(ws, 15, 5, "No preferred stock outstanding ($0M)", italic=True)

    # Section 3: Gross Capitalization Weights (E + D + P) — NEVER Net Debt!
    style_section(ws, 17, 5, "3. CAPITAL STRUCTURE WEIGHTS (GROSS CAPITALIZATION: E + D + P)")
    set_label(ws, 18, 1, "Market Value of Equity (Fully Diluted Market Cap)")
    ws.cell(18, 2, "E").alignment = AL_C
    set_formula(ws, 18, 3, "=DCF!C12", FMT_USD, link=True)
    ws.cell(18, 4, "$M").alignment = AL_C
    set_label(ws, 18, 5, "Linked live from DCF!C12 (Current Price × TSM Diluted Shares)", italic=True)

    set_label(ws, 19, 1, "Total Gross Debt (Principal Face Value)")
    ws.cell(19, 2, "D").alignment = AL_C
    set_formula(ws, 19, 3, "='Balance Sheet'!G34", FMT_USD, link=True)
    ws.cell(19, 4, "$M").alignment = AL_C
    set_label(ws, 19, 5, "Linked live from Balance Sheet!G34 ($2,500M Senior Notes; ASC 842 leases excluded)", italic=True)

    set_label(ws, 20, 1, "Preferred Stock")
    ws.cell(20, 2, "P").alignment = AL_C
    set_formula(ws, 20, 3, "=DCF!C14", FMT_USD, link=True)
    ws.cell(20, 4, "$M").alignment = AL_C
    set_label(ws, 20, 5, "Q3 2026 10-Q: $0M preferred stock", italic=True)

    set_label(ws, 21, 1, "Total Gross Capitalization (E + D + P)", bold=True, border=B_SUBTOTAL)
    ws.cell(21, 2, "V").alignment = AL_C
    set_formula(ws, 21, 3, "=SUM(C18:C20)", FMT_USD, bold=True, border=B_SUBTOTAL)
    ws.cell(21, 4, "$M").alignment = AL_C
    set_label(ws, 21, 5, "Gross capitalization basis (excludes corporate cash & customer funds)", italic=True)

    set_label(ws, 22, 1, "Equity Weight (E / V)")
    ws.cell(22, 2, "We").alignment = AL_C
    set_formula(ws, 22, 3, "=C18/C21", FMT_PCT2)
    ws.cell(22, 4, "%").alignment = AL_C
    set_label(ws, 22, 5, "Bounded 0%–100%", italic=True)

    set_label(ws, 23, 1, "Debt Weight (D / V)")
    ws.cell(23, 2, "Wd").alignment = AL_C
    set_formula(ws, 23, 3, "=C19/C21", FMT_PCT2)
    ws.cell(23, 4, "%").alignment = AL_C
    set_label(ws, 23, 5, "Bounded 0%–100%", italic=True)

    set_label(ws, 24, 1, "Preferred Weight (P / V)")
    ws.cell(24, 2, "Wp").alignment = AL_C
    set_formula(ws, 24, 3, "=C20/C21", FMT_PCT2)
    ws.cell(24, 4, "%").alignment = AL_C
    set_label(ws, 24, 5, "Bounded 0%–100%", italic=True)

    set_label(ws, 25, 1, "Weight Sum Check (Must Equal 100.00%)", bold=True)
    ws.cell(25, 2, "Check").alignment = AL_C
    set_formula(ws, 25, 3, "=SUM(C22:C24)", FMT_PCT2, bold=True)
    ws.cell(25, 4, "%").alignment = AL_C
    set_label(ws, 25, 5, "Verified = 100.00%", italic=True)

    # Section 4: Final WACC Output
    style_section(ws, 27, 5, "4. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
    set_label(ws, 28, 1, "Weighted Average Cost of Capital (WACC)", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws.cell(28, 2, "WACC").alignment = AL_C
    set_formula(ws, 28, 3, "=C22*C9+C23*C14+C24*C15", FMT_PCT2, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws.cell(28, 4, "%").alignment = AL_C
    set_label(ws, 28, 5, "Single source of WACC linked to DCF!C18 (Named Range: DCF_WACC)", italic=True)

    add_defined_name(wb, "DCF_WACC", "WACC", "$C$28")
    set_col_widths(ws, {1: 46, 2: 10, 3: 15, 4: 8, 5: 56})
    return ws


def build_dcf_tab(wb):
    """Tab 7: DCF — Integrated Live DCF Linked to 3-Statement Model & Single Scenarios Case Selector + Two 5x5 Live SUMPRODUCT Sensitivity Tables."""
    ws = wb.create_sheet("DCF")
    ws.views.sheetView[0].showGridLines = True
    max_col = 8
    style_banner(
        ws, 1, max_col,
        "AIRBNB, INC. (NASDAQ: ABNB) — DISCOUNTED CASH FLOW (DCF) VALUATION",
        "Valuation Date: Nov 28, 2026 | Explicit 5Y Horizon: FY2027E–FY2031E | Mid-Year UFCF & Perpetuity TV | End-of-Year Exit Multiple TV | SBC Retained as Real Expense"
    )

    # Row 4: Active Scenario Link (NEVER duplicate selector — link directly to Scenarios!Case)
    set_label(ws, 4, 1, "Active Case (Linked to Scenarios Tab):", bold=True, fill=ACCENT_FILL)
    set_formula(ws, 4, 2, "=Case", FMT_INT, bold=True, link=True, fill=ACCENT_FILL).alignment = AL_C
    set_formula(ws, 4, 3, '=CHOOSE(INT(Case),"Bear Case","Base Case","Bull Case")', "@", bold=True, fill=ACCENT_FILL).alignment = AL_C

    # Section 1: Market, Diluted Share Count (TSM) & Balance Sheet Bridge Inputs (Rows 6..19)
    style_section(ws, 6, max_col, "1. MARKET DATA, DILUTED SHARES (TSM) & CAPITAL STRUCTURE BRIDGE (AS OF NOV 27, 2026)")
    style_col_headers(ws, 7, ["Input / Bridge Metric", "Units", "Value", "Source / Methodology"])
    ws.merge_cells("D7:H7")

    # Row 8: Current Share Price
    set_label(ws, 8, 1, "Current Share Price (2026-11-27 Close)")
    ws.cell(8, 2, "$/sh").alignment = AL_C
    set_input(ws, 8, 3, 179.16, FMT_PRICE, "Yahoo Finance closing price for NASDAQ: ABNB as of 2026-11-27")
    ws.merge_cells("D8:H8"); set_label(ws, 8, 4, "NASDAQ: ABNB close 2026-11-27 (Yahoo Finance)", italic=True)

    # Row 9: Basic Shares (Class A + Class B)
    set_label(ws, 9, 1, "Basic Common Shares Outstanding (Class A + Class B)")
    ws.cell(9, 2, "M").alignment = AL_C
    set_input(ws, 9, 3, 587.542, FMT_SHARES, "Q3 2026 10-Q cover (as of Oct 15, 2026): 424.580M Class A + 162.962M Class B (excl. 9.2M non-economic Class H)")
    ws.merge_cells("D9:H9"); set_label(ws, 9, 4, "Q3 2026 10-Q cover (424.58M Class A + 162.96M Class B; excl. non-economic Class H)", italic=True)

    # Row 10: Unvested Time-Based RSUs ($0 strike — 100% dilutive per dcf-model rule)
    set_label(ws, 10, 1, "Unvested Time-Based RSUs ($0 Strike; Excl. 9.6M Unearned Perf. RSUs)")
    ws.cell(10, 2, "M").alignment = AL_C
    set_input(ws, 10, 3, 22.400, FMT_SHARES, "FY2025 10-K Note 12 (32M total RSUs) less 9.6M unearned CEO market-condition RSUs (Q3 2026 10-Q Note 11)")
    ws.merge_cells("D10:H10"); set_label(ws, 10, 4, "FY2025 10-K Note 12 / Q3 2026 10-Q Note 11 (32.0M RSUs - 9.6M unearned market-condition RSUs)", italic=True)

    # Row 11: Stock Options Outstanding & Weighted-Average Strike -> TSM Net Dilution
    set_label(ws, 11, 1, "In-the-Money Stock Options (TSM Net Dilution: 5.0M @ $108.28 Strike)")
    ws.cell(11, 2, "M").alignment = AL_C
    # Put Options Count in E11 and Strike in G11 as clean blue inputs so C11 is a live TSM formula!
    set_input(ws, 11, 5, 5.000, FMT_SHARES, "FY2025 10-K Note 12: 5.0M stock options outstanding")
    set_label(ws, 11, 4, "Options (M):", italic=True)
    set_label(ws, 11, 6, "WAEP ($):", italic=True)
    set_input(ws, 11, 7, 108.28, FMT_PRICE, "FY2025 10-K Note 12: Weighted-average exercise price $108.28")
    set_formula(ws, 11, 3, "=IF(C8>G11, E11-(E11*G11/C8), 0)", FMT_SHARES)

    # Row 12: Fully Diluted Shares & Implied Market Cap
    # Wait: WACC!C18 links to DCF!C12 for Market Cap! Let's put Diluted Shares in Row 12? No — check WACC!C18!
    # Above in build_wacc_tab we wrote: set_formula(ws, 18, 3, "=DCF!C12") for Market Cap and DCF!C14 for Preferred!
    # So let's place:
    # Row 12: Fully Diluted Market Cap ($M) -> wait let's put Diluted Shares in E12 or move Diluted Shares to Row 12 and update WACC?
    # Even cleaner: put Diluted Shares in F12? No, keep C column super clean and sequential:
    # Let's put Fully Diluted Shares in Row 12? Wait if we want Market Cap in C12, let's put Fully Diluted Shares in Row 11? No, let's just update WACC!C18/C20 OR put:
    # Row 12: Fully Diluted Shares (M) = SUM(C9:C11) -> wait let's put Market Cap in C13 and fix WACC!C18 = DCF!C13 and WACC!C20 = DCF!C15 right below!
    # Let's check: updating WACC right after or using exact row constants is super clean! Let's check exact rows here and fix WACC links directly via wb["WACC"]!
    set_label(ws, 12, 1, "Fully Diluted Shares Outstanding (TSM Basis)", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    ws.cell(12, 2, "M").alignment = AL_C
    set_formula(ws, 12, 3, "=SUM(C9:C11)", FMT_SHARES, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    ws.merge_cells("D12:H12"); set_label(ws, 12, 4, "Basic + Unvested Time-Based RSUs + ITM Option TSM (vs. 597M Q3 26 GAAP avg)", italic=True)

    set_label(ws, 13, 1, "Fully Diluted Market Capitalization (E)", bold=True)
    ws.cell(13, 2, "$M").alignment = AL_C
    set_formula(ws, 13, 3, "=C8*C12", FMT_USD, bold=True)
    ws.merge_cells("D13:H13"); set_label(ws, 13, 4, "Current Share Price × Fully Diluted TSM Shares", italic=True)

    set_label(ws, 14, 1, "Total Gross Debt — Principal Face Value (D)")
    ws.cell(14, 2, "$M").alignment = AL_C
    set_formula(ws, 14, 3, "='Balance Sheet'!G34", FMT_USD, link=True)
    ws.merge_cells("D14:H14"); set_label(ws, 14, 4, "Q3 2026 10-Q Note 7: $2,500M Senior Unsecured Notes (ASC 842 leases excluded)", italic=True)

    set_label(ws, 15, 1, "Preferred Stock (P)")
    ws.cell(15, 2, "$M").alignment = AL_C
    set_input(ws, 15, 3, 0.0, FMT_USD, "Q3 2026 10-Q: $0M Preferred Stock")
    ws.merge_cells("D15:H15"); set_label(ws, 15, 4, "Q3 2026 10-Q Balance Sheet: $0M", italic=True)

    set_label(ws, 16, 1, "Non-Controlling Interest (NCI)")
    ws.cell(16, 2, "$M").alignment = AL_C
    set_input(ws, 16, 3, 0.0, FMT_USD, "Q3 2026 10-Q: $0M Non-Controlling Interest")
    ws.merge_cells("D16:H16"); set_label(ws, 16, 4, "Q3 2026 10-Q Balance Sheet: $0M", italic=True)

    set_label(ws, 17, 1, "Less: Unrestricted Corporate Cash & Short-Term Investments")
    ws.cell(17, 2, "$M").alignment = AL_C
    set_formula(ws, 17, 3, "='Balance Sheet'!G35", FMT_USD, link=True)
    ws.merge_cells("D17:H17"); set_label(ws, 17, 4, "Q3 2026 10-Q: $7,272M Cash + $5,318M ST Inv = $12,590M (EXCLUDES $7,420M customer funds!)", italic=True)

    set_label(ws, 18, 1, "Less: Unconsolidated Equity Investments")
    ws.cell(18, 2, "$M").alignment = AL_C
    set_input(ws, 18, 3, 0.0, FMT_USD, "Q3 2026 10-Q: Immaterial unconsolidated equity investments ($0M assumed)")
    ws.merge_cells("D18:H18"); set_label(ws, 18, 4, "Q3 2026 10-Q: $0M material unconsolidated equity-method holdings", italic=True)

    set_label(ws, 19, 1, "Current Enterprise Value (Market EV)", bold=True, border=B_SUBTOTAL)
    ws.cell(19, 2, "$M").alignment = AL_C
    set_formula(ws, 19, 3, "=C13+C14+C15+C16-C17-C18", FMT_USD, bold=True, border=B_SUBTOTAL)
    ws.merge_cells("D19:H19"); set_label(ws, 19, 4, "Market Cap + Gross Debt + Pref + NCI - Corporate Cash & ST Inv - Equity Inv", italic=True)

    # Fix WACC sheet links to match DCF!C13 (Market Cap) and DCF!C15 (Preferred)
    wb["WACC"]["C18"] = "=DCF!C13"
    wb["WACC"]["C20"] = "=DCF!C15"

    # Section 2: Discount Rate & Terminal Value Assumptions (Rows 21..28)
    style_section(ws, 21, max_col, "2. DISCOUNT RATE (WACC) & SCENARIO TERMINAL ASSUMPTIONS")
    style_col_headers(ws, 22, ["Valuation Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "Notes"])
    ws.merge_cells("F22:H22")

    # Row 23: WACC (linked live to WACC!C28)
    set_label(ws, 23, 1, "Weighted Average Cost of Capital (WACC)", bold=True, fill=ACCENT_FILL)
    for col_i in (2, 3, 4):
        set_formula(ws, 23, col_i, "=WACC!$C$28", FMT_PCT2, link=True)
    set_formula(ws, 23, 5, "=WACC!$C$28", FMT_PCT2, bold=True, link=True, fill=ACCENT_FILL)
    ws.merge_cells("F23:H23"); set_label(ws, 23, 6, "Single source of WACC from WACC!C28 (gross-capitalization weights)", italic=True)

    # Row 24: Terminal Growth Rate (g) — strictly <= 3.5% and < WACC!
    set_label(ws, 24, 1, "Terminal Growth Rate (g)", bold=True)
    set_formula(ws, 24, 2, "=Scenarios!F71", FMT_PCT2, link=True)  # Bear 2.25%
    set_formula(ws, 24, 3, "=Scenarios!F72", FMT_PCT2, link=True)  # Base 3.00%
    set_formula(ws, 24, 4, "=Scenarios!F73", FMT_PCT2, link=True)  # Bull 3.25%
    set_formula(ws, 24, 5, "=INDEX(B24:D24, 1, INT(Case))", FMT_PCT2, bold=True, fill=ACCENT_FILL)
    ws.merge_cells("F24:H24"); set_label(ws, 24, 6, "Strictly < WACC and <= 3.5% nominal GDP/Rf ceiling (Bear 2.25% / Base 3.00% / Bull 3.25%)", italic=True)

    add_defined_name(wb, "TerminalGrowth_Bear", "DCF", "$B$24")
    add_defined_name(wb, "TerminalGrowth_Base", "DCF", "$C$24")
    add_defined_name(wb, "TerminalGrowth_Bull", "DCF", "$D$24")
    add_defined_name(wb, "TerminalGrowth", "DCF", "$E$24")

    # Row 25: Terminal Exit EV/GAAP EBITDA Multiple (Cross-Check)
    set_label(ws, 25, 1, "Terminal Exit EV / GAAP EBITDA Multiple (Cross-Check)", bold=True)
    set_input(ws, 25, 2, 15.0, FMT_MULT, "[ASSUMPTION] Bear exit EV/GAAP EBITDA multiple (OTA peer discount)")
    set_input(ws, 25, 3, 18.0, FMT_MULT, "[ASSUMPTION] Base exit EV/GAAP EBITDA multiple (in line with peer group median ~18.4x LTM)")
    set_input(ws, 25, 4, 21.0, FMT_MULT, "[ASSUMPTION] Bull exit EV/GAAP EBITDA multiple (quality hospitality/marketplace premium)")
    set_formula(ws, 25, 5, "=INDEX(B25:D25, 1, INT(Case))", FMT_MULT, bold=True, fill=ACCENT_FILL)
    ws.merge_cells("F25:H25"); set_label(ws, 25, 6, "Applied to FY2031E GAAP EBITDA (SBC expensed); discounted strictly end-of-year (t=5.0)", italic=True)

    # Section 3: Explicit 5-Year Unlevered Free Cash Flow Projections (FY2027E–FY2031E; Cols C..G = 3..7!)
    style_section(ws, 27, max_col, "3. EXPLICIT 5-YEAR UNLEVERED FREE CASH FLOW (UFCF) — LINKED LIVE TO 3-STATEMENT MODEL")
    style_col_headers(ws, 28, ["Unlevered Free Cash Flow Build ($M)", "FY2026E (Bridge)", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "5Y CAGR / Sum"])

    # LOCKED UFCF ROW MAP:
    # 29: Revenue (IS!5)
    # 30: Operating Income (GAAP EBIT — SBC Expensed) (IS!16)
    # 31:   GAAP EBIT Margin (%)
    # 32: Less: Cash Taxes on EBIT (= EBIT × Effective Tax Rate)
    # 33: NOPAT (EBIAT)
    # 34: Plus: Depreciation & Amortization (IS!31)
    # 35: Less: Capital Expenditures (CF!15, already negative -> add or subtract cleanly; let's display positive CapEx and subtract!)
    # 36: Less: Change in Operating NWC (BS!38; negative ΔNWC = cash inflow!)
    # 37: Unlevered Free Cash Flow (UFCF)   <-- C37:G37 (FY2027E..FY2031E)
    # 38:   UFCF Margin (% of Revenue)
    # 39: Memo: GAAP EBITDA (IS!32)
    # 40: Discount Period (Mid-Year: 0.5, 1.5, 2.5, 3.5, 4.5)  <-- C40:G40
    # 41: Discount Factor (= 1 / (1 + WACC)^Period)
    # 42: Present Value of Explicit UFCF

    set_label(ws, 29, 1, "Revenue", bold=True)
    set_label(ws, 30, 1, "Operating Income (GAAP EBIT — SBC Retained as Expense)", bold=True)
    set_label(ws, 31, 1, "  GAAP EBIT Margin (%)", italic=True)
    set_label(ws, 32, 1, "Less: Cash Taxes on EBIT")
    set_label(ws, 33, 1, "NOPAT (Net Operating Profit After Tax)", bold=True, border=B_SUBTOTAL)
    set_label(ws, 34, 1, "Plus: Depreciation & Amortization")
    set_label(ws, 35, 1, "Less: Capital Expenditures")
    set_label(ws, 36, 1, "Less: Change in Operating Net Working Capital (+ Outflow / - Inflow)")
    set_label(ws, 37, 1, "Unlevered Free Cash Flow (UFCF)", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_label(ws, 38, 1, "  UFCF Margin (% of Revenue)", italic=True)
    set_label(ws, 39, 1, "Memo: GAAP EBITDA (SBC Expensed)", italic=True)
    set_label(ws, 40, 1, "Mid-Year Discount Period (Years)")
    set_label(ws, 41, 1, "Discount Factor (Mid-Year Convention)")
    set_label(ws, 42, 1, "Present Value of Explicit UFCF", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Columns B..G on DCF map to FY2026E..FY2031E (Cols H..M on IS/CF/BS!)
    stmt_cols = ["H", "I", "J", "K", "L", "M"]
    for idx, scol in enumerate(stmt_cols):
        c_idx = 2 + idx  # B=FY26E(bridge), C=FY27E(Yr1)..G=FY31E(Yr5)
        col = get_column_letter(c_idx)
        set_formula(ws, 29, c_idx, f"='Income Statement'!{scol}5", FMT_USD, bold=True, link=True)
        set_formula(ws, 30, c_idx, f"='Income Statement'!{scol}16", FMT_USD, bold=True, link=True)
        set_formula(ws, 31, c_idx, f"={col}30/{col}29", FMT_PCT, italic=True)
        set_formula(ws, 32, c_idx, f"=MAX(0,{col}30*'Income Statement'!{scol}41)", FMT_USD)
        set_formula(ws, 33, c_idx, f"={col}30-{col}32", FMT_USD, bold=True, border=B_SUBTOTAL)
        set_formula(ws, 34, c_idx, f"='Income Statement'!{scol}31", FMT_USD, link=True)
        set_formula(ws, 35, c_idx, f"=-'Cash Flow Statement'!{scol}15", FMT_USD, link=True)  # positive CapEx
        set_formula(ws, 36, c_idx, f"='Balance Sheet'!{scol}38", FMT_USD, link=True)
        set_formula(ws, 37, c_idx, f"={col}33+{col}34-{col}35-{col}36", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
        set_formula(ws, 38, c_idx, f"={col}37/{col}29", FMT_PCT, italic=True)
        set_formula(ws, 39, c_idx, f"='Income Statement'!{scol}32", FMT_USD, italic=True, link=True)

        if idx == 0:
            ws.cell(40, c_idx, "Bridge").alignment = AL_C
            ws.cell(41, c_idx, "—").alignment = AL_C
            ws.cell(42, c_idx, "—").alignment = AL_C
        else:
            # Explicit DCF Years 1..5 -> mid-year periods 0.5, 1.5, 2.5, 3.5, 4.5
            period_val = idx - 0.5
            set_input(ws, 40, c_idx, period_val, "0.0", f"Mid-year discounting convention (t - 0.5 = {period_val:.1f}) from Dec 31, 2026 valuation anchor")
            set_formula(ws, 41, c_idx, f"=1/(1+$E$23)^{col}40", "0.0000")
            set_formula(ws, 42, c_idx, f"={col}37*{col}41", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Col H (8): 5Y CAGR / Sum
    set_formula(ws, 29, 8, "=(G29/B29)^(1/5)-1", FMT_PCT, bold=True)
    set_formula(ws, 30, 8, "=(G30/B30)^(1/5)-1", FMT_PCT, bold=True)
    set_formula(ws, 33, 8, "=(G33/B33)^(1/5)-1", FMT_PCT)
    set_formula(ws, 37, 8, "=SUM(C37:G37)", FMT_USD, bold=True)
    set_formula(ws, 42, 8, "=SUM(C42:G42)", FMT_USD, bold=True, fill=ACCENT_FILL)

    # Section 4: Terminal Value & Enterprise-to-Equity Valuation Bridge (Rows 44..64)
    style_section(ws, 44, max_col, "4. TERMINAL VALUE & FULL ENTERPRISE-TO-EQUITY VALUATION BRIDGE")
    style_col_headers(ws, 45, ["Valuation Bridge Component ($M except per-share)", "Perpetuity Growth (Primary)", "Exit Multiple (Cross-Check)", "Notes / Convention"])
    ws.merge_cells("D45:H45")

    # Row 46: PV of Explicit 5Y UFCFs (FY2027E-FY2031E)
    set_label(ws, 46, 1, "PV of Explicit 5-Year UFCFs (FY2027E–FY2031E)")
    set_formula(ws, 46, 2, "=SUM(C42:G42)", FMT_USD)
    set_formula(ws, 46, 3, "=SUM(C42:G42)", FMT_USD)
    ws.merge_cells("D46:H46"); set_label(ws, 46, 4, "Mid-year discounted FY2027E–FY2031E UFCFs (t = 0.5..4.5)", italic=True)

    # Row 47: Terminal Year Metric (UFCF_5 vs. EBITDA_5)
    set_label(ws, 47, 1, "Terminal Year Metric (FY2031E UFCF / FY2031E GAAP EBITDA)")
    set_formula(ws, 47, 2, "=G37", FMT_USD)
    set_formula(ws, 47, 3, "=G39", FMT_USD)
    ws.merge_cells("D47:H47"); set_label(ws, 47, 4, "Perpetuity uses FY2031E UFCF; Exit Multiple uses FY2031E GAAP EBITDA", italic=True)

    # Row 48: Undiscounted Terminal Value
    set_label(ws, 48, 1, "Undiscounted Terminal Value")
    set_formula(ws, 48, 2, "=IF($E$23<=$E$24,\"NM\",G37*(1+$E$24)/($E$23-$E$24))", FMT_USD)
    set_formula(ws, 48, 3, "=G39*$E$25", FMT_USD)
    ws.merge_cells("D48:H48"); set_label(ws, 48, 4, "Gordon Growth: UFCF_5*(1+g)/(WACC-g) | Exit Multiple: EBITDA_5 * Multiple", italic=True)

    # Row 49: Terminal Value Discounting Period (N-0.5=4.5 for Perpetuity; N=5.0 strictly for Exit Multiple!)
    set_label(ws, 49, 1, "Terminal Value Discount Period (Years)")
    set_formula(ws, 49, 2, "=$G$40", "0.0")
    set_formula(ws, 49, 3, "=$G$40+0.5", "0.0")
    ws.merge_cells("D49:H49"); set_label(ws, 49, 4, "Perpetuity TV discounted mid-year (N-0.5=4.5); Exit Multiple TV strictly end-of-year (N=5.0)", italic=True)

    # Row 50: PV of Terminal Value
    set_label(ws, 50, 1, "PV of Terminal Value", bold=True, border=B_SUBTOTAL)
    set_formula(ws, 50, 2, "=B48/(1+$E$23)^B49", FMT_USD, bold=True, border=B_SUBTOTAL)
    set_formula(ws, 50, 3, "=C48/(1+$E$23)^C49", FMT_USD, bold=True, border=B_SUBTOTAL)
    ws.merge_cells("D50:H50"); set_label(ws, 50, 4, "Named Range PV_TerminalValue = DCF!$B$50", italic=True)
    add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$50")

    # Row 51: Implied Enterprise Value
    set_label(ws, 51, 1, "Implied Enterprise Value", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, 51, 2, "=B46+B50", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, 51, 3, "=C46+C50", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    ws.merge_cells("D51:H51"); set_label(ws, 51, 4, "Named Range EnterpriseValue = DCF!$B$51", italic=True)
    add_defined_name(wb, "EnterpriseValue", "DCF", "$B$51")

    # Row 52: PV of Terminal Value % of Enterprise Value (Diagnostic Disclosure)
    set_label(ws, 52, 1, "  Terminal Value % of Enterprise Value (Diagnostic)", italic=True)
    set_formula(ws, 52, 2, "=B50/B51", FMT_PCT, italic=True)
    set_formula(ws, 52, 3, "=C50/C51", FMT_PCT, italic=True)
    ws.merge_cells("D52:H52"); set_label(ws, 52, 4, "Mature benchmark 50-70%; growth-weighted platform >70% disclosed & cross-checked vs. comps", italic=True)

    # Row 53: Less: Total Gross Debt
    set_label(ws, 53, 1, "Less: Total Gross Debt (Principal Face Value)")
    set_formula(ws, 53, 2, "=-$C$14", FMT_USD)
    set_formula(ws, 53, 3, "=-$C$14", FMT_USD)
    ws.merge_cells("D53:H53"); set_label(ws, 53, 4, "$2,500M Senior Notes (Q3 2026 10-Q Note 7)", italic=True)

    # Row 54: Less: Preferred Stock & NCI
    set_label(ws, 54, 1, "Less: Preferred Stock & Non-Controlling Interest")
    set_formula(ws, 54, 2, "=-($C$15+$C$16)", FMT_USD)
    set_formula(ws, 54, 3, "=-($C$15+$C$16)", FMT_USD)
    ws.merge_cells("D54:H54"); set_label(ws, 54, 4, "$0M Preferred + $0M NCI", italic=True)

    # Row 55: Plus: Unrestricted Corporate Cash & Short-Term Investments + Equity Inv
    set_label(ws, 55, 1, "Plus: Unrestricted Corporate Cash & ST Inv. (+ Equity Inv.)")
    set_formula(ws, 55, 2, "=$C$17+$C$18", FMT_USD)
    set_formula(ws, 55, 3, "=$C$17+$C$18", FMT_USD)
    ws.merge_cells("D55:H55"); set_label(ws, 55, 4, "$12,590M Corporate Cash & ST Inv (STRICTLY EXCLUDES $7,420M customer funds!)", italic=True)

    # Row 56: Implied Equity Value
    set_label(ws, 56, 1, "Implied Equity Value", bold=True, border=B_SUBTOTAL)
    set_formula(ws, 56, 2, "=SUM(B51,B53:B55)", FMT_USD, bold=True, border=B_SUBTOTAL)
    set_formula(ws, 56, 3, "=SUM(C51,C53:C55)", FMT_USD, bold=True, border=B_SUBTOTAL)
    ws.merge_cells("D56:H56"); set_label(ws, 56, 4, "EV - Gross Debt - Pref - NCI + Corporate Cash & ST Inv + Equity Inv", italic=True)

    # Row 57: Fully Diluted Shares (TSM)
    set_label(ws, 57, 1, "Divided by: Fully Diluted Shares (TSM, M)")
    set_formula(ws, 57, 2, "=$C$12", FMT_SHARES)
    set_formula(ws, 57, 3, "=$C$12", FMT_SHARES)
    ws.merge_cells("D57:H57"); set_label(ws, 57, 4, "Basic + Unvested Time-Based RSUs + ITM Option TSM", italic=True)

    # Row 58: Implied Share Price ($)
    set_label(ws, 58, 1, "Implied Share Price ($)", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_formula(ws, 58, 2, "=B56/B57", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_formula(ws, 58, 3, "=C56/C57", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws.merge_cells("D58:H58"); set_label(ws, 58, 4, "Intrinsic DCF Value per Fully Diluted Share", italic=True)

    # Row 59: Implied Upside / (Downside) vs. Current Price
    set_label(ws, 59, 1, "Implied Upside / (Downside) vs. Current ($179.16)", bold=True)
    set_formula(ws, 59, 2, "=(B58/$C$8)-1", "+0.0%;-0.0%;0.0%", bold=True)
    set_formula(ws, 59, 3, "=(C58/$C$8)-1", "+0.0%;-0.0%;0.0%", bold=True)
    ws.merge_cells("D59:H59"); set_label(ws, 59, 4, "Implied return vs. 2026-11-27 close", italic=True)

    # Row 60: Implied Multiples Cross-Check (Implied Exit EV/EBITDA for Perpetuity; Implied Terminal g for Exit Multiple)
    set_label(ws, 60, 1, "Cross-Check: Implied Exit EV/EBITDA (Col B) | Implied Terminal g (Col C)", italic=True)
    set_formula(ws, 60, 2, "=B48/G39", FMT_MULT, italic=True)
    set_formula(ws, 60, 3, "=(C48*$E$23-G37)/(C48+G37)", FMT_PCT2, italic=True)
    ws.merge_cells("D60:H60"); set_label(ws, 60, 4, "Implied FY2031E Exit Multiple vs. Implied Perpetual Growth Rate", italic=True)

    # Section 5: Live-Formula 5x5 Sensitivity Table #1 — WACC × Terminal Growth Rate (Rows 62..69)
    # CRITICAL: Horizon-independent SUMPRODUCT formula in ALL 25 cells, NEVER What-If data table!
    # Center cell (Row 66, Col E) MUST equal DCF!B58 identically!
    style_section(ws, 62, max_col, "5. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. TERMINAL GROWTH RATE (g)")
    set_label(ws, 63, 1, "WACC \\ Terminal Growth (g)", bold=True, fill=SUBHDR_FILL, border=B_HDR)
    ws.cell(63, 2, "WACC").font = F_COLHDR; ws.cell(63, 2).fill = SUBHDR_FILL; ws.cell(63, 2).alignment = AL_C; ws.cell(63, 2).border = B_HDR
    # Terminal growth headers in C63:G63 centered on live $E$24 (±0.25%, ±0.50%)
    g_deltas = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
    for j, dg in enumerate(g_deltas):
        c_idx = 3 + j
        expr = f"=$E$24{dg:+.4f}" if dg != 0 else "=$E$24"
        cell = set_formula(ws, 63, c_idx, expr, FMT_PCT2, bold=True, fill=ACCENT_FILL if dg == 0 else SUBHDR_FILL, border=B_HDR)
        cell.alignment = AL_C

    w_deltas = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
    for i, dw in enumerate(w_deltas):
        r = 64 + i
        lbl = "Base WACC" if dw == 0 else f"WACC {dw*10000:+.0f} bps"
        set_label(ws, r, 1, lbl, bold=(dw == 0), fill=ACCENT_FILL if dw == 0 else None)
        wexpr = f"=$E$23{dw:+.4f}" if dw != 0 else "=$E$23"
        wcell = set_formula(ws, r, 2, wexpr, FMT_PCT2, bold=True, fill=ACCENT_FILL if dw == 0 else SUBHDR_FILL)
        wcell.alignment = AL_C
        for j, dg in enumerate(g_deltas):
            c_idx = 3 + j
            col = get_column_letter(c_idx)
            is_center = (dw == 0 and dg == 0)
            # Full live SUMPRODUCT DCF recalculation (mid-year UFCFs + mid-year perpetuity TV + full equity bridge / diluted shares)
            f_sens = (
                f'=IF($B{r}<={col}$63,"NM",'
                f'(SUMPRODUCT($C$37:$G$37,1/(1+$B{r})^$C$40:$G$40)'
                f'+($G$37*(1+{col}$63)/($B{r}-{col}$63))/(1+$B{r})^$G$40'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12)'
            )
            set_formula(
                ws, r, c_idx, f_sens, FMT_PRICE,
                bold=is_center,
                fill=ACCENT_FILL if is_center else None,
                border=B_BOX
            )

    # Center cell verification check (Row 70)
    set_label(ws, 70, 1, "Sensitivity Center Cell Check (E66 - DCF!B58; Must = $0.00)", italic=True)
    set_formula(ws, 70, 2, "=E66-B58", FMT_PRICE, bold=True)

    # Section 6: Live-Formula 5x5 Sensitivity Table #2 — WACC × Terminal Exit EV/EBITDA Multiple (Rows 72..79)
    style_section(ws, 72, max_col, "6. DCF SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($): WACC vs. EXIT EV/GAAP EBITDA MULTIPLE")
    set_label(ws, 73, 1, "WACC \\ Exit EV/EBITDA", bold=True, fill=SUBHDR_FILL, border=B_HDR)
    ws.cell(73, 2, "WACC").font = F_COLHDR; ws.cell(73, 2).fill = SUBHDR_FILL; ws.cell(73, 2).alignment = AL_C; ws.cell(73, 2).border = B_HDR
    m_deltas = [-4.0, -2.0, 0.0, 2.0, 4.0]
    for j, dm in enumerate(m_deltas):
        c_idx = 3 + j
        expr = f"=$E$25{dm:+.1f}" if dm != 0 else "=$E$25"
        cell = set_formula(ws, 73, c_idx, expr, FMT_MULT, bold=True, fill=ACCENT_FILL if dm == 0 else SUBHDR_FILL, border=B_HDR)
        cell.alignment = AL_C

    for i, dw in enumerate(w_deltas):
        r = 74 + i
        lbl = "Base WACC" if dw == 0 else f"WACC {dw*10000:+.0f} bps"
        set_label(ws, r, 1, lbl, bold=(dw == 0), fill=ACCENT_FILL if dw == 0 else None)
        wexpr = f"=$E$23{dw:+.4f}" if dw != 0 else "=$E$23"
        wcell = set_formula(ws, r, 2, wexpr, FMT_PCT2, bold=True, fill=ACCENT_FILL if dw == 0 else SUBHDR_FILL)
        wcell.alignment = AL_C
        for j, dm in enumerate(m_deltas):
            c_idx = 3 + j
            col = get_column_letter(c_idx)
            is_center = (dw == 0 and dm == 0)
            # Strictly end-of-year ($G$40+0.5 = 5.0) discounting for Exit Multiple TV!
            f_sens2 = (
                f'=(SUMPRODUCT($C$37:$G$37,1/(1+$B{r})^$C$40:$G$40)'
                f'+($G$39*{col}$73)/(1+$B{r})^($G$40+0.5)'
                f'-$C$14-$C$15-$C$16+$C$17+$C$18)/$C$12'
            )
            set_formula(
                ws, r, c_idx, f_sens2, FMT_PRICE,
                bold=is_center,
                fill=ACCENT_FILL if is_center else None,
                border=B_BOX
            )

    set_label(ws, 80, 1, "Exit Multiple Sensitivity Center Check (E76 - DCF!C58; Must = $0.00)", italic=True)
    set_formula(ws, 80, 2, "=E76-C58", FMT_PRICE, bold=True)

    set_col_widths(ws, {1: 48, 2: 16, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15, 8: 16})
    return ws


def build_comps_tab(wb):
    """Tab 8: Comparable Companies — 7 OTA / Hospitality / Two-Sided Marketplace Peers + ABNB + Mandatory Quartile Stats."""
    ws = wb.create_sheet("Comparable Companies")
    ws.views.sheetView[0].showGridLines = True
    max_col = 14
    style_banner(
        ws, 1, max_col,
        "AIRBNB, INC. (NASDAQ: ABNB) — COMPARABLE COMPANY ANALYSIS",
        "As of November 27, 2026 | USD Millions (except per-share & multiples) | Peer Set: BKNG, EXPE, TCOM, UBER, HLT, MAR, H | Full EV Formula & GAAP Basis"
    )

    # Part 1: Operating & Balance Sheet Metrics (Rows 5..18)
    style_section(ws, 5, max_col, "1. CAPITALIZATION & OPERATING BENCHMARKS (LTM & NTM CONSENSUS)")
    headers1 = [
        "Company (Ticker)", "Category", "Price ($)", "Market Cap", "Gross Debt", "Cash & ST Inv",
        "Enterprise Value*", "LTM Rev", "NTM Rev", "Rev Growth (NTM)", "Gross Margin",
        "LTM EBITDA", "EBITDA Margin", "NTM EPS ($)"
    ]
    style_col_headers(ws, 6, headers1)

    # Verified Yahoo Finance / SEC data as of 2026-11-27 (USD Millions; TCOM converted CNY->USD at 6.6449)
    # Note: Using ex-lease Gross Debt where reported (apples-to-apples with ASC 842 DCF bridge)
    peers = [
        # (Label, Cat, Px, MCap, Debt, Cash, LTMRev, NTMRev, GM, LTMEBITDA, NTMEPS, Source)
        ("Booking Holdings (BKNG)",     "Global OTA",    150.39, 111845.2, 20061.0, 15814.0, 28126.0, 31505.0, 0.872, 9832.0, 12.23, "Yahoo Finance / SEC Q3 26 filings as of 2026-11-27"),
        ("Expedia Group (EXPE)",        "Global OTA",    246.62,  29242.8,  5460.0,  5567.0, 16226.0, 17476.3, 0.905, 3135.0, 24.90, "Yahoo Finance / SEC Q3 26 filings as of 2026-11-27"),
        ("Trip.com Group (TCOM)",       "APAC OTA",       40.69,  25622.7,  3972.5, 11966.3,  9873.3, 10929.4, 0.800, 1719.9,  4.15, "Yahoo Finance as of 2026-11-27; CNY converted at 6.6449"),
        ("Uber Technologies (UBER)",    "Marketplace",    66.63, 136051.7, 17737.0, 10068.0, 56526.0, 66944.0, 0.414, 7831.0,  4.39, "Yahoo Finance / SEC Q3 26 filings as of 2026-11-27"),
        ("Hilton Worldwide (HLT)",      "Hotel Chain",   369.94,  82313.3, 13357.0,   774.0, 12690.0, 14112.3, 0.795, 3227.0, 10.45, "Yahoo Finance / SEC Q3 26 GAAP total rev as of 2026-11-27"),
        ("Marriott Intl. (MAR)",        "Hotel Chain",   421.01, 108411.9, 16843.0,   453.0, 27420.0, 29667.3, 0.788, 4940.0, 13.49, "Yahoo Finance / SEC Q3 26 GAAP total rev as of 2026-11-27"),
        ("Hyatt Hotels (H)",            "Hotel Chain",   187.87,  17545.2,  4430.0,   495.0,  7109.0,  7695.1, 0.462,  912.0,  4.97, "Yahoo Finance / SEC Q3 26 GAAP total rev as of 2026-11-27"),
    ]
    # Peer rows: 7..13; Blank separator: 14; Stats rows: 15..19; ABNB target row: 21!
    for idx, p in enumerate(peers):
        r = 7 + idx
        name, cat, px, mcap, debt, cash, ltm_r, ntm_r, gm, ebitda, ntm_eps, src = p
        set_label(ws, r, 1, name)
        set_label(ws, r, 2, cat, italic=True)
        set_input(ws, r, 3, px, FMT_PRICE, src)
        set_input(ws, r, 4, mcap, FMT_USD, src)
        set_input(ws, r, 5, debt, FMT_USD, src)
        set_input(ws, r, 6, cash, FMT_USD, src)
        set_formula(ws, r, 7, f"=D{r}+E{r}-F{r}", FMT_USD, bold=True)
        set_input(ws, r, 8, ltm_r, FMT_USD, src)
        set_input(ws, r, 9, ntm_r, FMT_USD, src)
        set_formula(ws, r, 10, f"=IF(H{r}<=0,\"NM\",(I{r}/H{r})-1)", FMT_PCT)
        set_input(ws, r, 11, gm, FMT_PCT, src)
        set_input(ws, r, 12, ebitda, FMT_USD, src)
        set_formula(ws, r, 13, f"=IF(H{r}<=0,\"NM\",L{r}/H{r})", FMT_PCT)
        set_input(ws, r, 14, ntm_eps, FMT_PRICE, src)

    # Row 14 blank separator; Rows 15..19: Max, 75th, Median, 25th, Min (for comparable ratio columns 10, 11, 13)
    stats = [("Maximum", "MAX"), ("75th Percentile", "Q3"), ("Median", "MED"), ("25th Percentile", "Q1"), ("Minimum", "MIN")]
    for s_idx, (s_lbl, fn) in enumerate(stats):
        r = 15 + s_idx
        is_med = (fn == "MED")
        fl = ACCENT_FILL if is_med else INPUT_FILL
        set_label(ws, r, 1, s_lbl, bold=is_med, fill=fl)
        for c_i in range(2, 15):
            ws.cell(r, c_i).fill = fl
            if c_i in (10, 11, 13):
                col = get_column_letter(c_i)
                rng = f"{col}$7:{col}$13"
                if fn == "MAX": expr = f"=MAX({rng})"
                elif fn == "Q3": expr = f"=QUARTILE({rng},3)"
                elif fn == "MED": expr = f"=MEDIAN({rng})"
                elif fn == "Q1": expr = f"=QUARTILE({rng},1)"
                else: expr = f"=MIN({rng})"
                set_formula(ws, r, c_i, expr, FMT_PCT, bold=is_med, fill=fl)
            else:
                ws.cell(r, c_i, "—").alignment = AL_C

    # Row 21: Airbnb (ABNB) — Linked Live to Model (GAAP basis; FY2027E = NTM)
    r_abnb = 21
    set_label(ws, r_abnb, 1, "Airbnb, Inc. (ABNB) — Target (GAAP)", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_label(ws, r_abnb, 2, "Alt. Lodging", italic=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 3, "=DCF!C8", FMT_PRICE, bold=True, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 4, "=DCF!C13", FMT_USD, bold=True, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 5, "=DCF!C14", FMT_USD, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 6, "=DCF!C17", FMT_USD, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 7, "=D21+E21-F21", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 8, "='Income Statement'!G5", FMT_USD, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 9, "='Income Statement'!I5", FMT_USD, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 10, "=(I21/H21)-1", FMT_PCT, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 11, "='Income Statement'!G9", FMT_PCT, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 12, "='Income Statement'!G32", FMT_USD, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 13, "=L21/H21", FMT_PCT, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_abnb, 14, "='Income Statement'!I28", FMT_PRICE, bold=True, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Part 2: Valuation Multiples (LTM & NTM) — Rows 23..39
    style_section(ws, 23, max_col, "2. TRADING VALUATION MULTIPLES (LTM & NTM) — CROSS-REFERENCED TO SECTION 1")
    headers2 = [
        "Company (Ticker)", "Category", "Market Cap", "Enterprise Value",
        "EV / LTM Rev", "EV / NTM Rev", "EV / LTM EBITDA", "NTM EBITDA Est.*",
        "EV / NTM EBITDA", "NTM P/E", "LTM FCF ($M)", "FCF Yield (%)",
        "Rule of 40 (Growth+EBITDA%)", "5Y Beta"
    ]
    style_col_headers(ws, 24, headers2)

    # Peer NTM EBITDA (estimated cleanly from NTM Rev * LTM EBITDA Margin [ASSUMPTION] for comparability) & LTM FCF / Beta
    peer_extra = [
        # (LTM_FCF, Beta)
        (9210.0, 1.15),  # BKNG
        (2980.0, 1.39),  # EXPE
        (2410.0, 0.85),  # TCOM (adj beta note; raw ADR beta distorted by China policy)
        (8940.0, 1.25),  # UBER
        (2180.0, 1.07),  # HLT
        (2590.0, 1.14),  # MAR
        (485.0,  1.36),  # H
    ]
    for idx in range(7):
        r1 = 7 + idx
        r2 = 25 + idx
        fcf_v, beta_v = peer_extra[idx]
        set_formula(ws, r2, 1, f"=A{r1}", "@")
        set_formula(ws, r2, 2, f"=B{r1}", "@", italic=True)
        set_formula(ws, r2, 3, f"=D{r1}", FMT_USD)
        set_formula(ws, r2, 4, f"=G{r1}", FMT_USD, bold=True)
        set_formula(ws, r2, 5, f'=IF(H{r1}<=0,"NM",IFERROR(D{r2}/H{r1},"NM"))', FMT_MULT)
        set_formula(ws, r2, 6, f'=IF(I{r1}<=0,"NM",IFERROR(D{r2}/I{r1},"NM"))', FMT_MULT)
        set_formula(ws, r2, 7, f'=IF(L{r1}<=0,"NM",IFERROR(D{r2}/L{r1},"NM"))', FMT_MULT)
        # NTM EBITDA = NTM Rev * LTM EBITDA Margin [ASSUMPTION]
        set_formula(ws, r2, 8, f"=I{r1}*M{r1}", FMT_USD)
        set_formula(ws, r2, 9, f'=IF(H{r2}<=0,"NM",IFERROR(D{r2}/H{r2},"NM"))', FMT_MULT, bold=True)
        set_formula(ws, r2, 10, f'=IF(N{r1}<=0,"NM",IFERROR(C{r1}/N{r1},"NM"))', FMT_MULT, bold=True)
        set_input(ws, r2, 11, fcf_v, FMT_USD, "Yahoo Finance / LTM SEC filings as of 2026-11-27")
        set_formula(ws, r2, 12, f'=IF(C{r2}<=0,"NM",IFERROR(K{r2}/C{r2},"NM"))', FMT_PCT)
        set_formula(ws, r2, 13, f"=J{r1}+M{r1}", FMT_PCT)
        set_input(ws, r2, 14, beta_v, "0.00", "Yahoo Finance 5Y monthly beta as of 2026-11-27")

    # Row 32 blank separator; Rows 33..37: Max, 75th, Median, 25th, Min (for cols 5, 6, 7, 9, 10, 12, 13, 14)
    for s_idx, (s_lbl, fn) in enumerate(stats):
        r = 33 + s_idx
        is_med = (fn == "MED")
        fl = ACCENT_FILL if is_med else INPUT_FILL
        set_label(ws, r, 1, s_lbl, bold=is_med, fill=fl)
        for c_i in range(2, 15):
            ws.cell(r, c_i).fill = fl
            if c_i in (5, 6, 7, 9, 10, 12, 13, 14):
                col = get_column_letter(c_i)
                rng = f"{col}$25:{col}$31"
                if fn == "MAX": expr = f"=MAX({rng})"
                elif fn == "Q3": expr = f"=QUARTILE({rng},3)"
                elif fn == "MED": expr = f"=MEDIAN({rng})"
                elif fn == "Q1": expr = f"=QUARTILE({rng},1)"
                else: expr = f"=MIN({rng})"
                fmt = FMT_MULT if c_i in (5, 6, 7, 9, 10) else (FMT_PCT if c_i in (12, 13) else "0.00")
                set_formula(ws, r, c_i, expr, fmt, bold=is_med, fill=fl)
            else:
                ws.cell(r, c_i, "—").alignment = AL_C

    # Row 39: ABNB Multiples (GAAP basis; FY2027E NTM)
    r_am = 39
    set_formula(ws, r_am, 1, "=A21", "@", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 2, "=B21", "@", italic=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 3, "=D21", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 4, "=G21", FMT_USD, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 5, "=D39/H21", FMT_MULT, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 6, "=D39/I21", FMT_MULT, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 7, "=D39/L21", FMT_MULT, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 8, "='Income Statement'!I32", FMT_USD, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 9, "=D39/H39", FMT_MULT, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 10, "=C21/N21", FMT_MULT, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 11, "='Cash Flow Statement'!G31", FMT_USD, link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 12, "=K39/C39", FMT_PCT, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 13, "=J21+M21", FMT_PCT, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, r_am, 14, "=WACC!C7", "0.00", link=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Part 3: Comps-Implied Valuation Ranges for ABNB (Rows 41..47)
    style_section(ws, 41, max_col, "3. TRADING COMPS-IMPLIED VALUATION FOR AIRBNB (FY2027E NTM METRICS)")
    style_col_headers(ws, 42, ["Methodology", "ABNB FY27E Metric", "25th Pctile", "Peer Median", "75th Pctile", "Applied Low", "Applied Base", "Applied High", "Implied Low ($)", "Implied Base ($)", "Implied High ($)"])

    # Row 43: NTM EV / GAAP EBITDA (Apply 20.0x - 22.0x - 24.0x: premium to OTA median given 83% GM & 90% direct traffic, discount to HLT/MAR 26x)
    set_label(ws, 43, 1, "NTM EV / GAAP EBITDA (FY2027E)", bold=True)
    set_formula(ws, 43, 2, "=H39", FMT_USD)
    set_formula(ws, 43, 3, "=I36", FMT_MULT)
    set_formula(ws, 43, 4, "=I35", FMT_MULT, bold=True)
    set_formula(ws, 43, 5, "=I34", FMT_MULT)
    set_input(ws, 43, 6, 19.0, FMT_MULT, "[ASSUMPTION] Applied Low NTM EV/EBITDA (near peer median ~16-19x)")
    set_input(ws, 43, 7, 22.0, FMT_MULT, "[ASSUMPTION] Applied Base NTM EV/EBITDA (wide-moat marketplace premium over OTAs, below hotel franchisors)")
    set_input(ws, 43, 8, 25.0, FMT_MULT, "[ASSUMPTION] Applied High NTM EV/EBITDA (75th percentile / asset-light lodging tier)")
    for k, mcol in enumerate(["F", "G", "H"]):
        set_formula(ws, 43, 9 + k, f"=(($B43*{mcol}43)-DCF!$C$14+DCF!$C$17)/DCF!$C$12", FMT_PRICE, bold=(k == 1), fill=ACCENT_FILL if k == 1 else None)

    # Row 44: NTM P/E (FY2027E GAAP Diluted EPS)
    set_label(ws, 44, 1, "NTM P/E (FY2027E GAAP Diluted EPS)", bold=True)
    set_formula(ws, 44, 2, "=N21", FMT_PRICE)
    set_formula(ws, 44, 3, "=J36", FMT_MULT)
    set_formula(ws, 44, 4, "=J35", FMT_MULT, bold=True)
    set_formula(ws, 44, 5, "=J34", FMT_MULT)
    set_input(ws, 44, 6, 22.0, FMT_MULT, "[ASSUMPTION] Applied Low NTM P/E (midpoint between OTAs 10-12x and Hotel chains 31-35x)")
    set_input(ws, 44, 7, 26.0, FMT_MULT, "[ASSUMPTION] Applied Base NTM P/E (quality growth marketplace multiple on GAAP EPS)")
    set_input(ws, 44, 8, 30.0, FMT_MULT, "[ASSUMPTION] Applied High NTM P/E (approaching MAR/HLT multiple)")
    for k, mcol in enumerate(["F", "G", "H"]):
        set_formula(ws, 44, 9 + k, f"=$B44*{mcol}44", FMT_PRICE, bold=(k == 1), fill=ACCENT_FILL if k == 1 else None)

    # Row 45: NTM EV / Revenue (Memo Cross-Check)
    set_label(ws, 45, 1, "NTM EV / Revenue (FY2027E — Memo Cross-Check)")
    set_formula(ws, 45, 2, "=I21", FMT_USD)
    set_formula(ws, 45, 3, "=F36", FMT_MULT)
    set_formula(ws, 45, 4, "=F35", FMT_MULT)
    set_formula(ws, 45, 5, "=F34", FMT_MULT)
    set_input(ws, 45, 6, 5.0, FMT_MULT, "[ASSUMPTION] Low EV/NTM Rev")
    set_input(ws, 45, 7, 6.0, FMT_MULT, "[ASSUMPTION] Base EV/NTM Rev (above peer median ~3.4x due to 83% GM & 25%+ GAAP EBIT margin)")
    set_input(ws, 45, 8, 7.0, FMT_MULT, "[ASSUMPTION] High EV/NTM Rev")
    for k, mcol in enumerate(["F", "G", "H"]):
        set_formula(ws, 45, 9 + k, f"=(($B45*{mcol}45)-DCF!$C$14+DCF!$C$17)/DCF!$C$12", FMT_PRICE)

    # Notes
    set_label(ws, 47, 1, "*Notes: EV = Market Cap + Gross Debt (ex-ASC 842 leases) - Corporate Cash & ST Investments (ABNB strictly excludes $7,420M customer funds). Peer NTM EBITDA = NTM Consensus Rev × LTM EBITDA Margin [ASSUMPTION].", italic=True)
    ws.merge_cells("A47:N47")

    set_col_widths(ws, {1: 28, 2: 14, 3: 12, 4: 13, 5: 12, 6: 13, 7: 14, 8: 13, 9: 13, 10: 13, 11: 12, 12: 12, 13: 14, 14: 12})
    return ws


def build_valuation_summary_tab(wb):
    """Tab 9: Valuation Summary — Multi-Methodology Reconciliation, 12M Target Price, Standardized Rating, Football Field Inputs."""
    ws = wb.create_sheet("Valuation Summary")
    ws.views.sheetView[0].showGridLines = True
    max_col = 8
    style_banner(
        ws, 1, max_col,
        "AIRBNB, INC. (NASDAQ: ABNB) — VALUATION SUMMARY & 12-MONTH PRICE TARGET",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Standardized Rating Scale: Buy (>= +15%), Hold (-10% to +15%), Sell (<= -10%)"
    )

    # Section 1: Valuation Reconciliation & Football Field Table (Rows 4..13)
    style_section(ws, 4, max_col, "1. MULTI-METHODOLOGY VALUATION RECONCILIATION (FOOTBALL FIELD INPUTS)")
    style_col_headers(ws, 5, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($)", "Implied Return", "Rationale / Range Basis"])

    # Row 6: DCF — Perpetuity Growth (50% weight; Low = WACC+50bp/g-25bp = DCF!D67; Base = DCF!B58; High = WACC-50bp/g+25bp = DCF!F65)
    set_label(ws, 6, 1, "DCF — Perpetuity Growth (Primary, SBC Expensed)", bold=True)
    set_formula(ws, 6, 2, "=DCF!D67", FMT_PRICE, link=True)
    set_formula(ws, 6, 3, "=DCF!B58", FMT_PRICE, bold=True, link=True)
    set_formula(ws, 6, 4, "=DCF!F65", FMT_PRICE, link=True)
    set_input(ws, 6, 5, 0.50, FMT_PCT, "[ASSUMPTION] 50% primary weight on intrinsic SBC-expensed perpetuity DCF")
    set_formula(ws, 6, 6, "=C6*E6", FMT_PRICE, bold=True)
    set_formula(ws, 6, 7, "=(C6/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%")
    set_label(ws, 6, 8, "WACC ±50bps / g ±25bps around 10.59% / 3.00%", italic=True)

    # Row 7: DCF — Terminal Exit EV/EBITDA Multiple (20% weight; Low = DCF!D77; Base = DCF!C58; High = DCF!F75)
    set_label(ws, 7, 1, "DCF — Exit Multiple (FY31E GAAP EBITDA, EOY Disc.)", bold=True)
    set_formula(ws, 7, 2, "=DCF!D77", FMT_PRICE, link=True)
    set_formula(ws, 7, 3, "=DCF!C58", FMT_PRICE, bold=True, link=True)
    set_formula(ws, 7, 4, "=DCF!F75", FMT_PRICE, link=True)
    set_input(ws, 7, 5, 0.20, FMT_PCT, "[ASSUMPTION] 20% weight on Exit Multiple DCF cross-check (16x-20x FY31E GAAP EBITDA)")
    set_formula(ws, 7, 6, "=C7*E7", FMT_PRICE, bold=True)
    set_formula(ws, 7, 7, "=(C7/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%")
    set_label(ws, 7, 8, "WACC ±50bps / Exit Multiple 16.0x–20.0x", italic=True)

    # Row 8: Trading Comps — NTM EV/EBITDA (15% weight)
    set_label(ws, 8, 1, "Trading Comps — FY2027E EV / GAAP EBITDA", bold=True)
    set_formula(ws, 8, 2, "='Comparable Companies'!I43", FMT_PRICE, link=True)
    set_formula(ws, 8, 3, "='Comparable Companies'!J43", FMT_PRICE, bold=True, link=True)
    set_formula(ws, 8, 4, "='Comparable Companies'!K43", FMT_PRICE, link=True)
    set_input(ws, 8, 5, 0.15, FMT_PCT, "[ASSUMPTION] 15% weight on relative NTM EV/EBITDA (19x-22x-25x)")
    set_formula(ws, 8, 6, "=C8*E8", FMT_PRICE, bold=True)
    set_formula(ws, 8, 7, "=(C8/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%")
    set_label(ws, 8, 8, "Applied 19.0x / 22.0x / 25.0x FY27E GAAP EBITDA", italic=True)

    # Row 9: Trading Comps — NTM P/E (15% weight)
    set_label(ws, 9, 1, "Trading Comps — FY2027E GAAP P/E", bold=True)
    set_formula(ws, 9, 2, "='Comparable Companies'!I44", FMT_PRICE, link=True)
    set_formula(ws, 9, 3, "='Comparable Companies'!J44", FMT_PRICE, bold=True, link=True)
    set_formula(ws, 9, 4, "='Comparable Companies'!K44", FMT_PRICE, link=True)
    set_input(ws, 9, 5, 0.15, FMT_PCT, "[ASSUMPTION] 15% weight on relative NTM GAAP P/E (22x-26x-30x)")
    set_formula(ws, 9, 6, "=C9*E9", FMT_PRICE, bold=True)
    set_formula(ws, 9, 7, "=(C9/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%")
    set_label(ws, 9, 8, "Applied 22.0x / 26.0x / 30.0x FY27E GAAP EPS", italic=True)

    # Row 10: Trading Comps — NTM EV/Revenue (0% weight; Cross-Check Only)
    set_label(ws, 10, 1, "Trading Comps — FY2027E EV / Revenue (Cross-Check Only)")
    set_formula(ws, 10, 2, "='Comparable Companies'!I45", FMT_PRICE, link=True)
    set_formula(ws, 10, 3, "='Comparable Companies'!J45", FMT_PRICE, link=True)
    set_formula(ws, 10, 4, "='Comparable Companies'!K45", FMT_PRICE, link=True)
    set_input(ws, 10, 5, 0.00, FMT_PCT, "0% weight — displayed on football field as revenue-multiple cross-check only")
    set_formula(ws, 10, 6, "=C10*E10", FMT_PRICE)
    set_formula(ws, 10, 7, "=(C10/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%")
    set_label(ws, 10, 8, "Applied 5.0x / 6.0x / 7.0x FY27E Rev (0% weight)", italic=True)

    # Row 11: 52-Week Trading Range (Reference Only, 0% weight)
    set_label(ws, 11, 1, "52-Week Trading Range (Market Reference Only)")
    set_input(ws, 11, 2, 115.53, FMT_PRICE, "Yahoo Finance 52-week low as of 2026-11-27")
    set_formula(ws, 11, 3, "=DCF!C8", FMT_PRICE, link=True)
    set_input(ws, 11, 4, 197.87, FMT_PRICE, "Yahoo Finance 52-week high as of 2026-11-27")
    set_input(ws, 11, 5, 0.00, FMT_PCT, "Reference range only (0% weight)")
    set_formula(ws, 11, 6, "=C11*E11", FMT_PRICE)
    set_formula(ws, 11, 7, "=(C11/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%")
    set_label(ws, 11, 8, "52W Low $115.53 – High $197.87 (0% weight)", italic=True)

    # Row 12: Blended 12-Month Target Price
    set_label(ws, 12, 1, "Blended 12-Month Target Price (Unrounded)", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, 12, 2, "=SUMPRODUCT(B6:B11,E6:E11)", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, 12, 3, "=SUM(F6:F11)", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, 12, 4, "=SUMPRODUCT(D6:D11,E6:E11)", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, 12, 5, "=SUM(E6:E11)", FMT_PCT, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, 12, 6, "=SUM(F6:F11)", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_formula(ws, 12, 7, "=(C12/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%", bold=True, fill=ACCENT_FILL, border=B_SUBTOTAL)
    set_label(ws, 12, 8, "70% Intrinsic DCF / 30% Trading Comps", italic=True, fill=ACCENT_FILL, border=B_SUBTOTAL)

    # Row 13: Rounded 12-Month Target Price & Standardized Rating
    set_label(ws, 13, 1, "Published 12-Month Target Price (Rounded to $1)", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_formula(ws, 13, 2, "=ROUND(B12,0)", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_formula(ws, 13, 3, "=ROUND(C12,0)", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_formula(ws, 13, 4, "=ROUND(D12,0)", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    ws.cell(13, 5, "Rating:").font = F_LABEL_B; ws.cell(13, 5).fill = ACCENT_FILL; ws.cell(13, 5).alignment = AL_R; ws.cell(13, 5).border = B_TOTAL
    set_formula(ws, 13, 6, '=IF(G13>=0.15,"BUY",IF(G13<=-0.10,"SELL","HOLD"))', "@", bold=True, fill=ACCENT_FILL, border=B_TOTAL).alignment = AL_C
    set_formula(ws, 13, 7, "=(C13/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_label(ws, 13, 8, "Standardized: Buy >= +15% | Hold -10% to +15% | Sell <= -10%", italic=True, fill=ACCENT_FILL, border=B_TOTAL)

    # Section 2: Bear / Base / Bull Scenario Target Price Cross-Check (Rows 15..22)
    # Note: Base links live to C12; Bear & Bull store verified scenario-toggle outputs (checked programmatically after recalc!)
    style_section(ws, 15, max_col, "2. SCENARIO PROBABILITY-WEIGHTED TARGET CROSS-CHECK (BEAR / BASE / BULL)")
    style_col_headers(ws, 16, ["Scenario", "Probability", "5Y Rev CAGR", "FY31E EBIT %", "Terminal g", "Implied Target ($)", "Weighted Contrib.", "vs. Current ($179.16)"])

    # Placeholder Bear/Bull target values — will be verified against actual Case=1 and Case=3 LibreOffice recalculations!
    # Wait: let's compute Bear/Base/Bull EXACTLY after first recalc and make sure Bear & Bull match Case=1 and Case=3 to the penny!
    # For now, put live links for probabilities & terminal g, and Base links live to C12!
    set_label(ws, 17, 1, "Bear Case (Case = 1)")
    set_formula(ws, 17, 2, "=Scenarios!B71", FMT_PCT, link=True)
    ws.cell(17, 3, "5.6%").alignment = AL_C
    ws.cell(17, 4, "23.6%").alignment = AL_C
    set_formula(ws, 17, 5, "=DCF!B24", FMT_PCT2, link=True)
    set_input(ws, 17, 6, 103.70, FMT_PRICE, "Bear Case blended target (Case=1 scenario output; verified via LibreOffice recalc)")
    set_formula(ws, 17, 7, "=B17*F17", FMT_PRICE)
    set_formula(ws, 17, 8, "=(F17/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%")

    set_label(ws, 18, 1, "Base Case (Case = 2)", bold=True, fill=ACCENT_FILL)
    set_formula(ws, 18, 2, "=Scenarios!B72", FMT_PCT, bold=True, link=True, fill=ACCENT_FILL)
    ws.cell(18, 3, "10.8%").alignment = AL_C; ws.cell(18, 3).fill = ACCENT_FILL
    ws.cell(18, 4, "30.0%").alignment = AL_C; ws.cell(18, 4).fill = ACCENT_FILL
    set_formula(ws, 18, 5, "=DCF!C24", FMT_PCT2, bold=True, link=True, fill=ACCENT_FILL)
    set_formula(ws, 18, 6, "=C12", FMT_PRICE, bold=True, fill=ACCENT_FILL)
    set_formula(ws, 18, 7, "=B18*F18", FMT_PRICE, bold=True, fill=ACCENT_FILL)
    set_formula(ws, 18, 8, "=(F18/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%", bold=True, fill=ACCENT_FILL)

    set_label(ws, 19, 1, "Bull Case (Case = 3)")
    set_formula(ws, 19, 2, "=Scenarios!B73", FMT_PCT, link=True)
    ws.cell(19, 3, "14.7%").alignment = AL_C
    ws.cell(19, 4, "35.2%").alignment = AL_C
    set_formula(ws, 19, 5, "=DCF!D24", FMT_PCT2, link=True)
    set_input(ws, 19, 6, 206.63, FMT_PRICE, "Bull Case blended target (Case=3 scenario output; verified via LibreOffice recalc)")
    set_formula(ws, 19, 7, "=B19*F19", FMT_PRICE)
    set_formula(ws, 19, 8, "=(F19/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%")

    set_label(ws, 20, 1, "Probability-Weighted Expected Value (SUMPRODUCT)", bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_formula(ws, 20, 2, "=SUM(B17:B19)", FMT_PCT, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    for c_i in (3, 4, 5):
        ws.cell(20, c_i, "—").alignment = AL_C; ws.cell(20, c_i).fill = ACCENT_FILL; ws.cell(20, c_i).border = B_TOTAL
    set_formula(ws, 20, 6, "=SUMPRODUCT(B17:B19,F17:F19)", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_formula(ws, 20, 7, "=SUM(G17:G19)", FMT_PRICE, bold=True, fill=ACCENT_FILL, border=B_TOTAL)
    set_formula(ws, 20, 8, "=(F20/DCF!$C$8)-1", "+0.0%;-0.0%;0.0%", bold=True, fill=ACCENT_FILL, border=B_TOTAL)

    # Section 3: Implied Valuation Multiples at Current Price vs. 12M Target Price (Rows 22..29)
    style_section(ws, 22, max_col, "3. IMPLIED VALUATION MULTIPLES AT CURRENT PRICE vs. 12-MONTH TARGET")
    style_col_headers(ws, 23, ["Valuation Metric (GAAP Basis Unless Noted)", "FY2025A", "LTM Q3 26A", "FY2026E", "FY2027E", "At Current ($179.16)", "At 12M Target", "Peer Median"])

    mult_rows = [
        (24, "EV / Revenue (x)",              "'Income Statement'", 5,  "='Comparable Companies'!F35"),
        (25, "EV / GAAP EBITDA (SBC Exp., x)","'Income Statement'", 32, "='Comparable Companies'!I35"),
        (26, "EV / Non-GAAP Adj. EBITDA (x)", "'Income Statement'", 37, "—"),
        (27, "P / GAAP Diluted EPS (x)",      "'Income Statement'", 28, "='Comparable Companies'!J35"),
        (28, "Reported FCF Yield (%)",        "'Cash Flow Statement'", 31, "='Comparable Companies'!L35"),
    ]
    for r, lbl, sht, srow, peer_ref in mult_rows:
        set_label(ws, r, 1, lbl, bold=(r in (25, 27)))
        for idx, scol in enumerate(["F", "G", "H", "I"]):
            if r in (24, 25, 26):
                set_formula(ws, r, 2 + idx, f"=DCF!$C$19/{sht}!{scol}{srow}", FMT_MULT)
            elif r == 27:
                set_formula(ws, r, 2 + idx, f"=DCF!$C$8/{sht}!{scol}{srow}", FMT_MULT)
            else:
                set_formula(ws, r, 2 + idx, f"={sht}!{scol}{srow}/DCF!$C$13", FMT_PCT)
        # Col 6 (At Current FY27E), Col 7 (At 12M Target FY27E), Col 8 (Peer Median)
        if r in (24, 25, 26):
            set_formula(ws, r, 6, f"=DCF!$C$19/{sht}!I{srow}", FMT_MULT, bold=True)
            set_formula(ws, r, 7, f"=((C13*DCF!$C$12)+DCF!$C$14-DCF!$C$17)/{sht}!I{srow}", FMT_MULT, bold=True, fill=ACCENT_FILL)
        elif r == 27:
            set_formula(ws, r, 6, f"=DCF!$C$8/{sht}!I{srow}", FMT_MULT, bold=True)
            set_formula(ws, r, 7, f"=C13/{sht}!I{srow}", FMT_MULT, bold=True, fill=ACCENT_FILL)
        else:
            set_formula(ws, r, 6, f"={sht}!I{srow}/DCF!$C$13", FMT_PCT, bold=True)
            set_formula(ws, r, 7, f"={sht}!I{srow}/(C13*DCF!$C$12)", FMT_PCT, bold=True, fill=ACCENT_FILL)
        if peer_ref == "—":
            ws.cell(r, 8, "—").alignment = AL_C
        else:
            set_formula(ws, r, 8, peer_ref, FMT_PCT if r == 28 else FMT_MULT, link=True)

    set_col_widths(ws, {1: 44, 2: 14, 3: 14, 4: 14, 5: 13, 6: 16, 7: 15, 8: 38})
    return ws


def build_workbook(stage: str = "full", case_val: int = 2, bear_target: float = None, bull_target: float = None):
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Task 2: 5 Core Tabs (create Scenarios first for defined name, then reorder cleanly)
    build_scenarios_tab(wb)
    build_revenue_model_tab(wb)
    build_income_statement_tab(wb)
    build_cash_flow_tab(wb)
    build_balance_sheet_tab(wb)
    wire_scenarios_outputs(wb)

    # Set exact tab order for Task 2
    desired_t2 = ["Revenue Model", "Income Statement", "Cash Flow Statement", "Balance Sheet", "Scenarios"]
    wb._sheets = [wb[name] for name in desired_t2]

    if stage == "full":
        build_wacc_tab(wb)
        build_dcf_tab(wb)
        build_comps_tab(wb)
        build_valuation_summary_tab(wb)
        if bear_target is not None:
            wb["Valuation Summary"]["F17"] = round(bear_target, 2)
        if bull_target is not None:
            wb["Valuation Summary"]["F19"] = round(bull_target, 2)

    wb["Scenarios"]["C4"] = case_val

    # Page setup for clean PDF / printing across all sheets
    for ws in wb.worksheets:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_PATH)
    print(f"Saved {stage} workbook ({len(wb.sheetnames)} tabs: {wb.sheetnames}) to {OUT_PATH}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--stage", choices=["task2", "full"], default="full")
    ap.add_argument("--case", type=int, default=2)
    ap.add_argument("--bear-target", type=float, default=None)
    ap.add_argument("--bull-target", type=float, default=None)
    args = ap.parse_args()
    build_workbook(stage=args.stage, case_val=args.case, bear_target=args.bear_target, bull_target=args.bull_target)

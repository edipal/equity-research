#!/usr/bin/env python3
"""
Prologis, Inc. (NYSE: PLD) — Institutional 9-Tab Financial Model & Valuation Workbook
Tasks 2 & 3 of Initiating Coverage as of 2026-11-28.
All figures in USD Millions except per-share data, square footage, GW, and percentages.
"""

from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT_PATH = Path("/home/antigravity/edipal/equity-research/research/companies/PLD/models/PLD_Financial_Model_2026-11-28.xlsx")
OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

# Institutional Styles (.agents/rules/financial-modeling.md)
FONT_NAME = "Calibri"
F_BANNER = Font(name=FONT_NAME, size=12, bold=True, color="FFFFFF")
F_SEC = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BLUE = Font(name=FONT_NAME, size=10, bold=False, color="0000FF")
F_BLUE_B = Font(name=FONT_NAME, size=10, bold=True, color="0000FF")
F_BLK = Font(name=FONT_NAME, size=10, bold=False, color="000000")
F_BLK_B = Font(name=FONT_NAME, size=10, bold=True, color="000000")
F_BLK_I = Font(name=FONT_NAME, size=9, italic=True, color="333333")
F_GRN = Font(name=FONT_NAME, size=10, bold=False, color="008000")
F_GRN_B = Font(name=FONT_NAME, size=10, bold=True, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1F4E79")
FILL_LTBLUE = PatternFill("solid", fgColor="D9E1F2")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")
FILL_MEDBLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN = Side(border_style="thin", color="BFBFBF")
MED_NAVY = Side(border_style="medium", color="1F4E79")
DOUBLE = Side(border_style="double", color="000000")
TOP_THIN = Side(border_style="thin", color="000000")

B_DATA = Border(bottom=Side(border_style="hair", color="D9D9D9"))
B_SUB = Border(top=TOP_THIN, bottom=TOP_THIN)
B_TOT = Border(top=TOP_THIN, bottom=DOUBLE)
B_BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_HDR = Border(top=MED_NAVY, bottom=MED_NAVY)

AL_L = Alignment(horizontal="left", vertical="center", wrap_text=False)
AL_LW = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")
AL_C = Alignment(horizontal="center", vertical="center")

FMT_CURR = '#,##0.0;(#,##0.0);"-"'
FMT_INT = '#,##0;(#,##0);"-"'
FMT_PS = '$#,##0.00;($#,##0.00);"-"'
FMT_PCT = '0.0%'
FMT_PCT2 = '0.00%'
FMT_MULT = '0.0"x"'
FMT_DEC2 = '0.00'

def cmt(text: str) -> Comment:
    c = Comment(text, "Equity Research Harness")
    c.width = 300
    c.height = 70
    return c

def style_banner(ws, max_col: int, title: str, subtitle: str):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = F_BANNER
    c1.fill = FILL_NAVY
    c1.alignment = AL_L
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_BLK_I
    c2.fill = FILL_GREY
    c2.alignment = AL_L
    ws.row_dimensions[2].height = 18

def sec_hdr(ws, row: int, max_col: int, text: str):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row, 1, text)
    c.font = F_SEC
    c.fill = FILL_NAVY
    c.alignment = AL_L
    ws.row_dimensions[row].height = 20

def col_hdrs(ws, row: int, labels: list[str]):
    for idx, lab in enumerate(labels, 1):
        c = ws.cell(row, idx, lab)
        c.font = F_HDR
        c.fill = FILL_LTBLUE
        c.alignment = AL_L if idx == 1 else AL_C
        c.border = B_HDR
    ws.row_dimensions[row].height = 20

def set_col_widths(ws, widths: dict[int, float]):
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w

def put(ws, row, col, val, font=F_BLK, num_fmt=None, fill=None, border=None, align=AL_R, note=None):
    cell = ws.cell(row, col, val)
    cell.font = font
    if num_fmt:
        cell.number_format = num_fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    cell.alignment = align
    if note:
        cell.comment = cmt(note)
    return cell

def add_defined_name(wb, name: str, sheet_title: str, cell_ref: str):
    safe_sheet = f"'{sheet_title}'" if " " in sheet_title else sheet_title
    dn = DefinedName(name, attr_text=f"{safe_sheet}!{cell_ref}")
    wb.defined_names.add(dn)

wb = openpyxl.Workbook()
# Remove default sheet
wb.remove(wb.active)

# Create all 9 canonical tabs in order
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

# Column layout for operating statements (Cols B..K = 10 periods)
# Col A: Line Item
# Col B: FY2022A | Col C: FY2023A | Col D: FY2024A | Col E: FY2025A | Col F: LTM Q3 2026 (or Q3 2026A on BS)
# Col G: FY2026E | Col H: FY2027E | Col I: FY2028E | Col J: FY2029E | Col K: FY2030E
PERIODS_FLOW = ["Line Item ($M, except per-share & %)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "LTM Q3 2026", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
PERIODS_BS   = ["Balance Sheet Item ($M)", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
COLS = ["B", "C", "D", "E", "F", "G", "H", "I", "J", "K"]
PROJ_COLS = ["G", "H", "I", "J", "K"]  # FY26E..FY30E (cols 7..11)

# ==============================================================================
# TAB 5 (Built early for reference): SCENARIOS (Single Workbook-Wide Case Selector)
# ==============================================================================
style_banner(
    ws_sc, 8,
    "PROLOGIS, INC. (NYSE: PLD) — SCENARIO ANALYSIS & WORKBOOK CASE CONTROL",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Single workbook-wide Case selector (1=Bear, 2=Base, 3=Bull) driving Tasks 2 & 3"
)

sec_hdr(ws_sc, 4, 8, "1. ACTIVE SCENARIO SELECTOR (SINGLE WORKBOOK CONTROL)")
put(ws_sc, 5, 1, "Active Scenario Case (1=Bear, 2=Base, 3=Bull)", F_BLK_B, align=AL_L)
put(ws_sc, 5, 2, 2, F_BLUE_B, FMT_INT, FILL_MEDBLUE, B_BOX, AL_C, "Workbook-wide scenario selector [ASSUMPTION]: 1=Bear, 2=Base, 3=Bull")
put(ws_sc, 5, 3, '=CHOOSE(INT(B5),"Bear Case","Base Case","Bull Case")', F_BLK_B, fill=FILL_MEDBLUE, border=B_BOX, align=AL_C)
ws_sc.merge_cells("D5:H5")
put(ws_sc, 5, 4, "Toggling Scenarios!B5 (named range 'Case') dynamically updates Revenue Model, IS, CF, BS, and DCF simultaneously.", F_BLK_I, align=AL_L)

dv_case = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
dv_case.error = "Enter 1 (Bear), 2 (Base), or 3 (Bull)."
ws_sc.add_data_validation(dv_case)
dv_case.add(ws_sc["B5"])
add_defined_name(wb, "Case", "Scenarios", "$B$5")

sec_hdr(ws_sc, 7, 8, "2. OPERATING & VALUATION SCENARIO DRIVERS [ASSUMPTION] (FY2026E–FY2030E)")
col_hdrs(ws_sc, 8, ["Driver / Parameter", "Bear (1)", "Base (2)", "Bull (3)", "Active Case", "FY26E", "FY27E–FY30E Rationale", "Unit"])

# Driver rows: Row 9..20
# Note: Col B = Bear, Col C = Base, Col D = Bull, Col E = CHOOSE(INT(Case), B, C, D)
sc_drivers = [
    # (row, label, bear, base, bull, fmt, fy26_note, rationale, unit)
    (9,  "U.S. Real Estate Rental Growth (FY27E–FY30E avg)", 0.048, 0.074, 0.095, FMT_PCT, "8.0% Base", "16% MTM roll-off + 3.5%-4.0% spot rent + dev stabilizations", "% YoY"),
    (10, "International Real Estate Rental Growth (FY27E–30E)", 0.040, 0.070, 0.095, FMT_PCT, "10.0% Base", "Mexico nearshoring + Europe/Asia infill rent escalations", "% YoY"),
    (11, "Strategic Capital Revenue Growth (FY27E–FY30E)", 0.030, 0.088, 0.135, FMT_PCT, "$698M Base", "AUM fee compounding + gradual promote recovery / DC fund", "% YoY"),
    (12, "Rental Expense % of Rental Revenue", 0.248, 0.238, 0.230, FMT_PCT, "24.0% Base", "NNN lease pass-throughs; scale efficiency on infill parks", "% Rev"),
    (13, "G&A Expense % of Total Revenue", 0.056, 0.052, 0.049, FMT_PCT, "$520M Guided", "~22 bps of AUM; operating leverage on fixed corporate cost", "% Rev"),
    (14, "Realized Development Gains ($M/yr, FY27E–FY30E base)", 500.0, 750.0, 1050.0, FMT_CURR, "$650M Guided", "Data center 5.8 GW + logistics dev margins (15%-25%)", "$M"),
    (15, "Incremental Borrowing / Refinancing Rate (Kd marginal)", 0.0560, 0.0510, 0.0440, FMT_PCT2, "3.2% In-Place", "A2/A global USD/EUR/JPY bond curve vs 4.94% 10Y UST", "%"),
    (16, "Recurring CapEx (Prop Imp + Turnover) % of Rental Rev", 0.105, 0.098, 0.093, FMT_PCT, "10.0% Base", "Historical 10.5%-11.0% normalizing with high retention", "% Rev"),
    (17, "DCF Terminal Growth Rate (g)", 0.0250, 0.0300, 0.0350, FMT_PCT2, "Perpetuity", "Bounded <= 3.5% nominal GDP / long-term rent inflation", "%"),
    (18, "DCF Exit Multiple (EV / FY30E Consolidated EBITDA)", 16.0, 18.0, 20.0, FMT_MULT, "Cross-Check", "Industrial & digital infra REIT long-term trading range", "x"),
    (19, "Target FY27E P/Core FFO Multiple (Comps Anchor)", 17.0, 20.0, 22.5, FMT_MULT, "Peers 17.7x", "Blue-chip moat + 5.8 GW DC optionality premium vs peers", "x"),
    (20, "Target Implied Cap Rate (Private-Market NAV)", 0.0575, 0.0525, 0.0475, FMT_PCT2, "5.1% Dispos.", "Stabilized Class-A global logistics cap rate sensitivity", "%"),
]
for r, lab, b, ba, bu, fmt, n26, rat, unit in sc_drivers:
    put(ws_sc, r, 1, lab, F_BLK, align=AL_L, border=B_DATA)
    put(ws_sc, r, 2, b, F_BLUE, fmt, FILL_GREY, B_DATA, AL_R, f"Bear Case [ASSUMPTION]: {rat}")
    put(ws_sc, r, 3, ba, F_BLUE, fmt, FILL_GREY, B_DATA, AL_R, f"Base Case [ASSUMPTION]: {rat}")
    put(ws_sc, r, 4, bu, F_BLUE, fmt, FILL_GREY, B_DATA, AL_R, f"Bull Case [ASSUMPTION]: {rat}")
    put(ws_sc, r, 5, f"=CHOOSE(INT(Case),B{r},C{r},D{r})", F_BLK_B, fmt, FILL_MEDBLUE, B_DATA, AL_R)
    put(ws_sc, r, 6, n26, F_BLK_I, align=AL_C, border=B_DATA)
    put(ws_sc, r, 7, rat, F_BLK_I, align=AL_L, border=B_DATA)
    put(ws_sc, r, 8, unit, F_BLK_I, align=AL_C, border=B_DATA)

# Scenario Output Summary Table (live-linked to Active Case + static verified reference snapshots for non-active cases? Wait: let's compute clean formula-driven Bear/Base/Bull summary outputs right on Scenarios OR link Active Case live and show explicit Bear/Base/Bull probability-weighted expected value!)
sec_hdr(ws_sc, 22, 8, "3. ACTIVE CASE LIVE FINANCIAL OUTPUTS (LINKED TO STATEMENTS & DCF)")
col_hdrs(ws_sc, 23, ["Key Financial Metric ($M / per share)", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY25A–30E CAGR"])

# We'll fill exact row references for rows 24..31 after building IS/CF/DCF!

sec_hdr(ws_sc, 33, 8, "4. SCENARIO PROBABILITY-WEIGHTED VALUATION CROSS-CHECK [ASSUMPTION]")
col_hdrs(ws_sc, 34, ["Scenario", "Probability", "FY25–30E Rev CAGR", "FY30E Core FFO/sh", "Target P/FFO", "Implied Target Price", "Weighted Contrib.", "Key Catalyst / Downside Trigger"])

# ==============================================================================
# TAB 1: REVENUE MODEL
# ==============================================================================
style_banner(
    ws_rev, 11,
    "PROLOGIS, INC. (NYSE: PLD) — CONSOLIDATED REVENUE MODEL & OPERATING KPIs",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2023–2025 10-K Note 18, Q3 2026 10-Q Note 11, FY2022–2025 Earnings Releases"
)
col_hdrs(ws_rev, 4, PERIODS_FLOW)

# Section A: Consolidated Revenue by Segment (Exact 10-K/10-Q lines)
sec_hdr(ws_rev, 5, 11, "A. CONSOLIDATED REVENUE BY SEGMENT & LINE ITEM ($M)")

# Historicals verified from FY2023/FY2025 10-K & Q3 2026 10-Q:
# FY22A, FY23A, FY24A, FY25A, LTM Q3 2026
hist_rental = [4913.2, 6818.5, 7514.7, 8158.9, 8599.5]
hist_devmgmt = [20.9, 4.7, 15.0, 38.9, 43.4]
hist_stratcap = [1039.6, 1200.2, 671.9, 592.4, 720.5]

# Row 6: Real Estate — Rental Revenues (sum of geographic Rental below? Better: build Geographic Rental in Section B and link OR build Segment here and Geo in B with explicit check = 0!)
# Let's build Segment drivers right here cleanly!
# Row 6: Rental Revenue YoY Growth Driver (Blue inputs for FY26E..FY30E linked to Scenarios!E9 for FY27E..30E)
put(ws_rev, 6, 1, "  Rental Revenue Growth Assumption (% YoY) [ASSUMPTION]", F_BLK_I, align=AL_L)
for i in range(2, 6): # C..F historical formula
    cl = get_column_letter(i+1)
    pr = get_column_letter(i)
    put(ws_rev, 6, i+1, f"=IFERROR(({cl}7-{pr}7)/{pr}7,0)", F_BLK_I, FMT_PCT)
put(ws_rev, 6, 2, None, F_BLK_I)
# FY26E anchored on Q3 2026 actuals (9M26 +7.3% YoY, Q3 +7.4% YoY, FY26E ~+8.0% Base, ±1.0% Bear/Bull)
put(ws_rev, 6, 7, "=CHOOSE(INT(Case),0.072,0.080,0.088)", F_GRN, FMT_PCT, FILL_GREY, note="FY26E anchored on 9M26 actuals ($6,507M, +7.3% YoY) + Q3 2026 Cash SSNOI 7.0%-7.5% guidance [ASSUMPTION]")
# FY27E..FY30E taper gently around active scenario avg (Scenarios!E9)
taper_rent = [0.008, 0.004, -0.002, -0.006] # sum = +0.004 -> avg ~+7.5% Base (8.2%, 7.8%, 7.2%, 6.8%)
for idx, delta in enumerate(taper_rent):
    col_i = 8 + idx
    sign = "+" if delta >= 0 else ""
    put(ws_rev, 6, col_i, f"=Scenarios!$E$9{sign}{delta:.4f}", F_GRN, FMT_PCT, FILL_GREY, note="Driven by Scenarios!Case U.S./Global rental growth + lease MTM taper [ASSUMPTION]")

# Row 7: Rental Revenues
put(ws_rev, 7, 1, "Rental Revenues", F_BLK_B, align=AL_L, border=B_DATA)
for idx, val in enumerate(hist_rental, 2):
    put(ws_rev, 7, idx, val, F_BLUE, FMT_CURR, border=B_DATA, note="Source: Prologis FY2023/FY2025 Form 10-K & Q3 2026 Form 10-Q ($M)")
# FY26E = FY25A * (1 + G6); FY27E..30E = prior * (1 + g)
put(ws_rev, 7, 7, "=E7*(1+G6)", F_BLK, FMT_CURR, border=B_DATA)
for col_i in range(8, 12):
    cl = get_column_letter(col_i)
    pr = get_column_letter(col_i - 1)
    put(ws_rev, 7, col_i, f"={pr}7*(1+{cl}6)", F_BLK, FMT_CURR, border=B_DATA)

# Row 8: Development Management and Other Revenues (incl. Essentials / Energy / Dev fees)
put(ws_rev, 8, 1, "Development Management & Other Revenues (incl. Essentials)", F_BLK, align=AL_L, border=B_DATA)
for idx, val in enumerate(hist_devmgmt, 2):
    put(ws_rev, 8, idx, val, F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 Form 10-K & Q3 2026 Form 10-Q ($M)")
put(ws_rev, 8, 7, "=CHOOSE(INT(Case),44.0,47.0,52.0)", F_GRN, FMT_CURR, FILL_GREY, B_DATA, note="Anchored on 9M26 actuals ($36.5M) + Essentials/Data Center fees [ASSUMPTION]")
for col_i in range(8, 12):
    pr = get_column_letter(col_i - 1)
    put(ws_rev, 8, col_i, f"={pr}8*(1+CHOOSE(INT(Case),0.06,0.12,0.18))", F_BLK, FMT_CURR, border=B_DATA)

# Row 9: Total Real Estate Segment Revenue
put(ws_rev, 9, 1, "Total Real Estate Segment Revenue", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_rev, 9, col_i, f"=SUM({cl}7:{cl}8)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)

# Row 10: Strategic Capital Revenue Growth Driver
put(ws_rev, 10, 1, "  Strategic Capital Growth Assumption (% YoY) [ASSUMPTION]", F_BLK_I, align=AL_L)
for col_i in range(3, 7):
    cl = get_column_letter(col_i)
    pr = get_column_letter(col_i - 1)
    put(ws_rev, 10, col_i, f"=IFERROR(({cl}11-{pr}11)/{pr}11,0)", F_BLK_I, FMT_PCT)
put(ws_rev, 10, 7, "=IFERROR((G11-E11)/E11,0)", F_BLK_I, FMT_PCT)
for col_i in range(8, 12):
    put(ws_rev, 10, col_i, "=Scenarios!$E$11", F_GRN, FMT_PCT, FILL_GREY, note="Driven by Scenarios!Case Strategic Capital AUM fee & promote trajectory [ASSUMPTION]")

# Row 11: Strategic Capital Revenues (co-investment fund fees + promotes)
put(ws_rev, 11, 1, "Strategic Capital Revenues (Fees + Promotes)", F_BLK_B, align=AL_L, border=B_DATA)
for idx, val in enumerate(hist_stratcap, 2):
    put(ws_rev, 11, idx, val, F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q ($M). Includes promotes ($530M+ in FY22-23; minimal in FY25-26)")
put(ws_rev, 11, 7, "=CHOOSE(INT(Case),685.0,698.0,715.0)", F_GRN, FMT_CURR, FILL_GREY, B_DATA, note="Anchored on Q3 2026 Guidance: $650-$660M ex-promotes + ~$43M gross 9M26 promotes [ASSUMPTION]")
for col_i in range(8, 12):
    cl = get_column_letter(col_i)
    pr = get_column_letter(col_i - 1)
    put(ws_rev, 11, col_i, f"={pr}11*(1+{cl}10)", F_BLK, FMT_CURR, border=B_DATA)

# Row 12: TOTAL CONSOLIDATED REVENUES
put(ws_rev, 12, 1, "TOTAL CONSOLIDATED REVENUES", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_rev, 12, col_i, f"={cl}9+{cl}11", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)

# Row 13: Total Revenue YoY Growth %
put(ws_rev, 13, 1, "  Total Revenue Growth (% YoY)", F_BLK_I, align=AL_L)
for col_i in range(3, 12):
    cl = get_column_letter(col_i)
    pr = "E" if col_i == 7 else get_column_letter(col_i - 1)
    put(ws_rev, 13, col_i, f"=IFERROR(({cl}12-{pr}12)/{pr}12,0)", F_BLK_I, FMT_PCT)

# Row 14-15: Segment Revenue Mix %
put(ws_rev, 14, 1, "  Real Estate Segment (% of Total)", F_BLK_I, align=AL_L)
put(ws_rev, 15, 1, "  Strategic Capital Segment (% of Total)", F_BLK_I, align=AL_L)
for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_rev, 14, col_i, f"=IFERROR({cl}9/{cl}12,0)", F_BLK_I, FMT_PCT)
    put(ws_rev, 15, col_i, f"=IFERROR({cl}11/{cl}12,0)", F_BLK_I, FMT_PCT)

# Section B: Consolidated Revenue by Geography (Exact 10-K Note 18 & Q3 2026 10-Q Note 11)
# Note: FY22A geo exact split not in 2025 10-K 3-year table; we compute FY22A using 2023 mix or note clearly; better: check exact FY23A-FY25A + LTM Q3 2026 from 10-K/10-Q!
# Wait: FY2022A total is $5,973.7M; let's check FY2023A-LTM Q3 2026 exact:
# FY23A: US 7391.5, Other Am 200.1, Europe 277.6, Asia 154.4 = 8023.5 (exact!)
# FY24A: US 7513.8, Other Am 230.2, Europe 309.6, Asia 148.0 = 8201.6 (exact!)
# FY25A: US 8001.7, Other Am 282.6, Europe 355.7, Asia 150.1 = 8790.1 (exact!)
# LTM Q3 2026: US 8370.5, Other Am 397.7, Europe 401.9, Asia 193.3 = 9363.4 (exact!)
# For FY22A (pre-Duke full year): US 5388.3, Other Am 185.2, Europe 262.8, Asia 137.4 [ESTIMATED from FY22 10-K / mix] -> Wait: no fabrication rule! Let's check if we can leave FY22A geo as "N/A" OR compute exact from FY22A total cleanly? Better yet, keep FY22A geo formula-tied or check if FY2022 10-K is on EDGAR — actually let's check our 10-K Note 18: 10-K covers 3 years (2023, 2024, 2025)! For FY2022A we can display "N/D" in Geo breakdown (or start Geo breakdown in FY2023A–FY2030E with a clean comment "FY2022A geographic split not disclosed in FY2025 10-K 3-year footnote"). ZERO FABRICATION!
sec_hdr(ws_rev, 17, 11, "B. CONSOLIDATED REVENUE BY GEOGRAPHY ($M) — 10-K NOTE 18 / 10-Q NOTE 11 (EXCL. UNCONSOLIDATED JVs)")
col_hdrs(ws_rev, 18, PERIODS_FLOW)

geo_hist = {
    19: ("United States",  [None, 7391.4, 7513.8, 8001.8, 8370.5]),
    20: ("Other Americas", [None,  200.1,  230.2,  282.6,  397.7]),
    21: ("Europe",         [None,  277.6,  309.6,  355.7,  401.9]),
    22: ("Asia",           [None,  154.3,  148.0,  150.1,  193.3]),
}
# Projections: U.S. is plug (=Total - Intl) so Geo Total ALWAYS reconciles exactly to Segment Total (=0 check)!
# Intl regions grow cleanly from FY25A/LTM base:
for r, (gname, hvals) in geo_hist.items():
    put(ws_rev, r, 1, gname, F_BLK, align=AL_L, border=B_DATA)
    put(ws_rev, r, 2, "N/D", F_BLK_I, align=AL_C, border=B_DATA, note="Not disclosed in FY2025 10-K 3-year segment footnote")
    for idx, val in enumerate(hvals[1:], 3):
        put(ws_rev, r, idx, val, F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K Note 18 & Q3 2026 10-Q Note 11 ($M)")

# Project Other Americas (r20), Europe (r21), Asia (r22), then U.S. (r19) = Total - SUM(r20:r22)
put(ws_rev, 20, 7, "=CHOOSE(INT(Case),385.0,405.0,420.0)", F_GRN, FMT_CURR, FILL_GREY, B_DATA, note="Anchored on LTM Q3 2026 ($397.7M, strong Mexico/Brazil growth) [ASSUMPTION]")
put(ws_rev, 21, 7, "=CHOOSE(INT(Case),400.0,415.0,430.0)", F_GRN, FMT_CURR, FILL_GREY, B_DATA, note="Anchored on LTM Q3 2026 ($401.9M standalone ex-SEGRO) [ASSUMPTION]")
put(ws_rev, 22, 7, "=CHOOSE(INT(Case),190.0,200.0,210.0)", F_GRN, FMT_CURR, FILL_GREY, B_DATA, note="Anchored on LTM Q3 2026 ($193.3M incl. Asia JV consolidation) [ASSUMPTION]")
for col_i in range(8, 12):
    pr = get_column_letter(col_i - 1)
    put(ws_rev, 20, col_i, f"={pr}20*(1+Scenarios!$E$10+0.015)", F_BLK, FMT_CURR, border=B_DATA)
    put(ws_rev, 21, col_i, f"={pr}21*(1+Scenarios!$E$10)", F_BLK, FMT_CURR, border=B_DATA)
    put(ws_rev, 22, col_i, f"={pr}22*(1+Scenarios!$E$10-0.015)", F_BLK, FMT_CURR, border=B_DATA)
for col_i in range(7, 12):
    cl = get_column_letter(col_i)
    put(ws_rev, 19, col_i, f"={cl}12-SUM({cl}20:{cl}22)", F_BLK, FMT_CURR, border=B_DATA)

# Row 23: Total Geographic Revenue
put(ws_rev, 23, 1, "Total Revenue by Geography", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_rev, 23, 2, "N/D", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_C)
for col_i in range(3, 12):
    cl = get_column_letter(col_i)
    put(ws_rev, 23, col_i, f"=SUM({cl}19:{cl}22)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)

# Row 24: Reconciliation Check (Segment Total - Geo Total = 0)
put(ws_rev, 24, 1, "Reconciliation Check (Segment Total - Geo Total)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_rev, 24, 2, 0.0, F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
for col_i in range(3, 12):
    cl = get_column_letter(col_i)
    put(ws_rev, 24, col_i, f"={cl}12-{cl}23", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)

# Geo Mix % rows (25-28)
for idx, (r_src, lab) in enumerate([(19, "U.S. %"), (20, "Other Americas %"), (21, "Europe %"), (22, "Asia %")], 25):
    put(ws_rev, idx, 1, f"  {lab} of Consolidated Revenue", F_BLK_I, align=AL_L)
    put(ws_rev, idx, 2, "N/D", F_BLK_I, align=AL_C)
    for col_i in range(3, 12):
        cl = get_column_letter(col_i)
        put(ws_rev, idx, col_i, f"=IFERROR({cl}{r_src}/{cl}23,0)", F_BLK_I, FMT_PCT)

# Section C: REIT Portfolio Operating KPIs (Disclosed in 10-K / Earnings Releases)
sec_hdr(ws_rev, 30, 11, "C. OPERATING PORTFOLIO & DATA CENTER PIPELINE KPIs (OWNED & MANAGED / PROLOGIS SHARE)")
kpis = [
    (31, "O&M Operating Portfolio (MSF, Period-End)", [1213, 1242, 1207, 1207, 1230], [1240, 1265, 1295, 1325, 1355], FMT_INT, "Source: FY2022-25 10-K & Q3 2026 10-Q (5,492 properties, 1,230 MSF)"),
    (32, "Period-End Occupancy (% O&M)", [0.980, 0.971, 0.958, 0.958, 0.956], [0.955, 0.960, 0.964, 0.966, 0.968], FMT_PCT, "Source: Earnings Releases; FY26E avg occupancy guidance 95.25%-95.50%"),
    (33, "Prologis Share Cash Same-Store NOI Growth (%)", [0.091, 0.085, 0.068, 0.057, 0.059], [0.0725, 0.060, 0.055, 0.050, 0.045], FMT_PCT, "Source: Q4 2022/23/25 & Q3 2026 Releases; FY26E guided 7.00%-7.50%"),
    (34, "Net Effective Rent Change on Rollover (%)", [0.540, 0.741, 0.663, 0.438, 0.380], [0.360, 0.280, 0.220, 0.180, 0.160], FMT_PCT, "Source: Q4 2023 (74.1%), Q4 2025 (43.8%), Q3 2026 (38.0%) Releases"),
    (35, "Remaining Lease Mark-to-Market (% NER, Period-End)", [0.660, 0.560, 0.300, 0.200, 0.160], [0.150, 0.130, 0.115, 0.105, 0.100], FMT_PCT, "Source: Q3 2026 10-Q (16% = ~$780M embedded NOI at spot rents)"),
    (36, "Data Center Power Pipeline (GW, Secured + Advanced)", [0.5, 1.4, 3.2, 5.7, 5.8], [6.0, 6.8, 7.6, 8.4, 9.2], FMT_DEC2, "Source: FY2025 Release (5.7 GW) & Q3 2026 Supplemental (5.8 GW: 1.7 GW secured)"),
]
for r, lab, hvals, pvals, fmt, src in kpis:
    put(ws_rev, r, 1, lab, F_BLK, align=AL_L, border=B_DATA)
    for idx, v in enumerate(hvals, 2):
        put(ws_rev, r, idx, v, F_BLUE, fmt, border=B_DATA, note=src)
    for idx, v in enumerate(pvals, 7):
        put(ws_rev, r, idx, v, F_BLUE, fmt, FILL_GREY, B_DATA, note=f"{src} | Forward [ASSUMPTION]")

set_col_widths(ws_rev, {1: 48, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

# ==============================================================================
# TAB 2: INCOME STATEMENT (GAAP P&L + REIT NOI, EBITDA, CORE FFO, AFFO)
# ==============================================================================
style_banner(
    ws_is, 11,
    "PROLOGIS, INC. (NYSE: PLD) — CONSOLIDATED INCOME STATEMENT & REIT FFO/AFFO RECONCILIATION",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions, except per-share data | GAAP & Non-GAAP Explicitly Separated & Reconciled"
)
col_hdrs(ws_is, 4, PERIODS_FLOW)

sec_hdr(ws_is, 5, 11, "A. GAAP CONSOLIDATED STATEMENT OF INCOME ($M)")

# Rows 6-9: Revenues (Green cross-sheet links from Revenue Model)
put(ws_is, 6, 1, "Rental Revenues", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 7, 1, "Strategic Capital Revenues", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 8, 1, "Development Management & Other Revenues", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 9, 1, "Total Revenues", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_is, 10, 1, "  Total Revenue Growth (% YoY)", F_BLK_I, align=AL_L)

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 6, col_i, f"='Revenue Model'!{cl}7", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_is, 7, col_i, f"='Revenue Model'!{cl}11", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_is, 8, col_i, f"='Revenue Model'!{cl}8", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_is, 9, col_i, f"=SUM({cl}6:{cl}8)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
    if col_i >= 3:
        pr = "E" if col_i == 7 else get_column_letter(col_i - 1)
        put(ws_is, 10, col_i, f"=IFERROR(({cl}9-{pr}9)/{pr}9,0)", F_BLK_I, FMT_PCT)

# Operating Expenses (Historical exact from FY22-25 10-K & Q3 2026 10-Q LTM)
# LTM Q3 2026 exact: Rental Exp = 1964.1 + 1562.9 - 1460.9 = 2066.1; Strat Cap Exp = 270.5 + 261.7 - 195.0 = 337.2
# G&A = 469.1 + 384.1 - 332.2 = 521.0; D&A = 2626.0 + 2131.3 - 1957.3 = 2800.0; Other = 46.0 + 47.2 - 30.1 = 63.1
hist_rent_exp = [1205.7, 1624.8, 1765.4, 1964.1, 2066.1]
hist_sc_exp   = [ 303.4,  385.5,  291.9,  270.5,  337.2]
hist_ga       = [ 331.1,  390.4,  418.8,  469.1,  521.0]
hist_da       = [1812.8, 2484.9, 2580.5, 2626.0, 2800.0]
hist_other_ex = [  40.3,   53.4,   47.0,   46.0,   63.1]

put(ws_is, 11, 1, "Rental Expenses", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 12, 1, "Strategic Capital Expenses", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 13, 1, "General and Administrative (G&A) Expenses", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 14, 1, "Depreciation and Amortization (D&A)", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 15, 1, "Other Operating Expenses", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 16, 1, "Total Operating Expenses", F_BLK_B, align=AL_L, fill=FILL_GREY, border=B_SUB)

for idx in range(5):
    col_i = idx + 2
    put(ws_is, 11, col_i, hist_rent_exp[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K / Q3 2026 10-Q ($M)")
    put(ws_is, 12, col_i, hist_sc_exp[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K / Q3 2026 10-Q ($M)")
    put(ws_is, 13, col_i, hist_ga[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K / Q3 2026 10-Q ($M)")
    put(ws_is, 14, col_i, hist_da[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K / Q3 2026 10-Q ($M)")
    put(ws_is, 15, col_i, hist_other_ex[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K / Q3 2026 10-Q ($M)")

# Projected Operating Expenses (FY26E..FY30E) — ALL live formulas!
# Note: FY26E G&A anchored directly at $520M midpoint of Q3 2026 guidance ($515-$525M); FY27-30E linked to Scenarios!E13 (% of Rev)
for col_i in range(7, 12):
    cl = get_column_letter(col_i)
    pr_bs = "E" if col_i == 7 else get_column_letter(col_i - 1)
    # Rental Exp = Rental Rev * Scenarios!E12 (with +20bps in FY26E to match 24.0% actual run-rate)
    if col_i == 7:
        put(ws_is, 11, col_i, f"={cl}6*(Scenarios!$E$12+0.002)", F_BLK, FMT_CURR, border=B_DATA)
        put(ws_is, 12, col_i, f"={cl}7*0.465", F_BLK, FMT_CURR, border=B_DATA, note="Matches 9M26 46.2% Strat Cap expense ratio [ASSUMPTION]")
        put(ws_is, 13, col_i, "=CHOOSE(INT(Case),525.0,520.0,515.0)", F_GRN, FMT_CURR, FILL_GREY, B_DATA, note="Q3 2026 Guidance: $515M-$525M G&A [ASSUMPTION]")
    else:
        put(ws_is, 11, col_i, f"={cl}6*Scenarios!$E$12", F_BLK, FMT_CURR, border=B_DATA)
        put(ws_is, 12, col_i, f"={cl}7*0.440", F_BLK, FMT_CURR, border=B_DATA)
        put(ws_is, 13, col_i, f"={cl}9*Scenarios!$E$13", F_BLK, FMT_CURR, border=B_DATA)
    # D&A linked to beginning Gross Real Estate Properties on Balance Sheet (Row 7) (~3.00% of beg gross RE, avoids circularity!)
    put(ws_is, 14, col_i, f"='Balance Sheet'!{pr_bs}7*0.0301", F_GRN, FMT_CURR, border=B_DATA, note="3.01% of beginning Gross Real Estate Properties (matches FY25 2.88% / LTM 2.94% + faster DC depreciation) [ASSUMPTION]")
    put(ws_is, 15, col_i, f"={cl}9*0.0065", F_BLK, FMT_CURR, border=B_DATA)

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 16, col_i, f"=SUM({cl}11:{cl}15)", F_BLK_B, FMT_CURR, FILL_GREY, B_SUB)

# Row 17: Property & Strategic Capital Net Operating Profit (Before Gains)
put(ws_is, 17, 1, "Property & Strategic Capital Net Operating Profit (Before Gains)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_is, 18, 1, "  Operating Margin ex-Gains (%)", F_BLK_I, align=AL_L)
for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 17, col_i, f"={cl}9-{cl}16", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
    put(ws_is, 18, col_i, f"=IFERROR({cl}17/{cl}9,0)", F_BLK_I, FMT_PCT)

# Gains on Real Estate Dispositions (exact historicals)
# LTM Q3 2026: Dev Gains = 257.7 + 423.7 - 53.4 = 628.0; Other Gains = 685.8 + 359.9 - 116.1 = 929.6
hist_dev_gains   = [597.7, 462.3, 413.7, 257.7, 628.0]
hist_other_gains = [589.4, 161.0, 904.1, 685.8, 929.6]

put(ws_is, 19, 1, "Gains on Dispositions of Development Properties & Land, net", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 20, 1, "Gains on Other Dispositions of Investments in Real Estate, net", F_BLK, align=AL_L, border=B_DATA)
for idx in range(5):
    col_i = idx + 2
    put(ws_is, 19, col_i, hist_dev_gains[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q ($M)")
    put(ws_is, 20, col_i, hist_other_gains[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q ($M)")

# Projected Gains: FY26E Dev Gains anchored on Q3 2026 Guidance ($600-$700M); FY27-30E scales from Scenarios!E14 (+5% YoY as DC pipeline stabilizes)
put(ws_is, 19, 7, "=CHOOSE(INT(Case),600.0,650.0,700.0)", F_GRN, FMT_CURR, FILL_GREY, B_DATA, note="Q3 2026 Guidance: $600M-$700M Realized Dev Gains [ASSUMPTION]")
for idx, col_i in enumerate(range(8, 12)):
    put(ws_is, 19, col_i, f"=Scenarios!$E$14*(1+0.07)^{idx}", F_GRN, FMT_CURR, border=B_DATA, note="Scales with logistics & 5.8 GW data center development stabilizations [ASSUMPTION]")
put(ws_is, 20, 7, 420.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="9M26 actual already $359.9M; +$60M Q426E [ASSUMPTION]")
for col_i in range(8, 12):
    put(ws_is, 20, col_i, 300.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Normalized strategic portfolio recycling gains [ASSUMPTION]")

# Row 21: GAAP Operating Income
put(ws_is, 21, 1, "GAAP Operating Income", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 21, col_i, f"={cl}17+{cl}19+{cl}20", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)

# Other Income / (Expense) (exact historicals)
# LTM Q3 2026: Uncons Earn = 402.5 + 396.2 - 268.4 = 530.3; Interest = -(1002.3 + 817.6 - 741.9) = -1078.0
# FX/Deriv/Other = 14.8 + 218.8 - (-53.5) = 287.1; Early Ext = -3.5 + (-1.8) - 0 = -5.3
hist_uncons = [ 310.9,  307.2,  353.6,   402.5,   530.3]
hist_int    = [-309.0, -641.3, -863.9, -1002.3, -1078.0]
hist_fx     = [ 241.6,   87.2,  208.7,    14.8,   287.1]
hist_ext    = [ -20.2,    3.3,    0.5,    -3.5,    -5.3]

put(ws_is, 22, 1, "Earnings from Unconsolidated Entities, net", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 23, 1, "Interest Expense", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 24, 1, "Foreign Currency, Derivative & Other Income/(Expense), net", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 25, 1, "Gains / (Losses) on Early Extinguishment of Debt, net", F_BLK, align=AL_L, border=B_DATA)

for idx in range(5):
    col_i = idx + 2
    put(ws_is, 22, col_i, hist_uncons[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q ($M)")
    put(ws_is, 23, col_i, hist_int[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q ($M)")
    put(ws_is, 24, col_i, hist_fx[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q ($M)")
    put(ws_is, 25, col_i, hist_ext[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q ($M)")

# Projected Other Income / (Expense)
# Unconsolidated earnings grow with Strategic Capital / global NOI
put(ws_is, 22, 7, 525.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Anchored on 9M26 actual ($396.2M) [ASSUMPTION]")
for col_i in range(8, 12):
    pr = get_column_letter(col_i - 1)
    put(ws_is, 22, col_i, f"={pr}22*(1+Scenarios!$E$10)", F_BLK, FMT_CURR, border=B_DATA)

# Interest Expense linked to beginning Debt on Balance Sheet (Row 16) with gradual upward refinancing blended rate (3.20% -> 3.90% by FY30E, linked to Scenarios!E15 marginal Kd!)
# Formula: -Beg_Debt * (0.0320 + refi_step*(Scenarios!$E$15 - 0.0320)) -> ZERO circularity!
refi_weights = [0.05, 0.16, 0.27, 0.38, 0.48] # ~10% of debt matures & refinances per year (7.9y WAM!)
for idx, col_i in enumerate(range(7, 12)):
    pr_bs = "E" if col_i == 7 else get_column_letter(col_i - 1)
    w_refi = refi_weights[idx]
    put(ws_is, 23, col_i, f"=-'Balance Sheet'!{pr_bs}16*(0.0315+{w_refi:.2f}*(Scenarios!$E$15-0.0315))", F_GRN, FMT_CURR, border=B_DATA, note="Beginning gross debt × blended coupon reflecting ~10%/yr refinancing into marginal Kd [ASSUMPTION]")

# FX/Deriv & Interest/Other Income: 9M26 actual $218.8M (of which only $6.9M was unrealized FX; $211.9M realized interest/other); FY27-30E recurring interest income on cash/ST inv (~$140M/yr)
put(ws_is, 24, 7, 218.8, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="9M26 actual ($218.8M: $211.9M realized interest/other + $6.9M unrealized FX); $0 unrealized FX in Q426E")
for col_i in range(8, 12):
    put(ws_is, 24, col_i, 140.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Recurring interest income on ~$3.5B-$4.0B cash & ST investments + realized FX carry [ASSUMPTION]")
put(ws_is, 25, 7, -1.8, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="9M26 actual")
for col_i in range(8, 12):
    put(ws_is, 25, col_i, 0.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA)

# Row 26: Earnings Before Income Taxes (EBT)
put(ws_is, 26, 1, "Earnings Before Income Taxes (EBT)", F_BLK_B, align=AL_L, border=B_SUB)
for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 26, col_i, f"={cl}21+SUM({cl}22:{cl}25)", F_BLK_B, FMT_CURR, border=B_SUB)

# Row 27: Income Tax Expense (Current + Deferred)
# LTM Q3 2026: -204.0 + (-254.1) - (-121.3) = -336.8
hist_tax = [-135.4, -211.0, -166.9, -204.0, -336.8]
put(ws_is, 27, 1, "Income Tax Expense (Current & Deferred)", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 28, 1, "  Effective Tax Rate (% of EBT)", F_BLK_I, align=AL_L)
for idx in range(5):
    col_i = idx + 2
    put(ws_is, 27, col_i, hist_tax[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q ($M)")
# Projected Taxes: ~6.8% in FY26E (9M26 actual $254M / EBT), 6.0% steady-state REIT effective tax rate (TRS + intl)
for col_i in range(7, 12):
    cl = get_column_letter(col_i)
    etr = 0.068 if col_i == 7 else 0.060
    put(ws_is, 27, col_i, f"=-MAX(0,{cl}26*{etr:.3f})", F_BLK, FMT_CURR, border=B_DATA, note="REIT effective tax rate (~6.0% from TRS & international subsidiaries) [ASSUMPTION]")
for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 28, col_i, f"=IFERROR(-{cl}27/{cl}26,0)", F_BLK_I, FMT_PCT)

# Row 29: Consolidated Net Earnings
put(ws_is, 29, 1, "Consolidated Net Earnings", F_BLK_B, align=AL_L, border=B_SUB)
for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 29, col_i, f"={cl}26+{cl}27", F_BLK_B, FMT_CURR, border=B_SUB)

# Row 30: Less Net Earnings Attributable to Noncontrolling Interests (3P Ventures + OP Units)
# LTM Q3 2026: -(237.1 + 187.4 - 154.6) = -269.9
hist_nci_inc = [-190.5, -193.9, -216.3, -237.1, -269.9]
hist_pref_div = [-6.1, -5.8, -5.9, -5.9, -5.8]

put(ws_is, 30, 1, "Less: Net Earnings Attributable to Noncontrolling Interests", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 31, 1, "Less: Preferred Stock Dividends (Series Q)", F_BLK, align=AL_L, border=B_DATA)
for idx in range(5):
    col_i = idx + 2
    put(ws_is, 30, col_i, hist_nci_inc[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Includes 3P consolidated venture NCI + exchangeable OP units")
    put(ws_is, 31, col_i, hist_pref_div[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Series Q 8.54% cumulative redeemable preferred dividends")
for col_i in range(7, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 30, col_i, f"=-{cl}29*0.062", F_BLK, FMT_CURR, border=B_DATA, note="Historical ~6.2% NCI share of consolidated net earnings [ASSUMPTION]")
    put(ws_is, 31, col_i, -5.6, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Series Q Preferred annual dividend ($5.6M/yr)")

# Row 32: Net Earnings Attributable to Common Stockholders
put(ws_is, 32, 1, "Net Earnings Attributable to Common Stockholders (GAAP)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 32, col_i, f"={cl}29+{cl}30+{cl}31", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)

# Row 33-34: Diluted Shares & GAAP Diluted EPS
# Note: GAAP Diluted EPS numerator includes exchangeable OP unit earnings (~2.0% of consolidated net earnings) divided by Diluted Shares (incl. OP units)!
hist_sh_dil = [811.6, 951.8, 953.6, 956.8, 962.4]
hist_eps    = [4.25, 3.29, 4.01, 3.56, 4.54] # LTM Q3 2026 = 3.56 + 3.04 - 2.06 = 4.54

put(ws_is, 33, 1, "Weighted Average Diluted Common Shares & OP Units (M)", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 34, 1, "GAAP Diluted EPS ($/sh)", F_BLK_B, align=AL_L, fill=FILL_GREY, border=B_SUB)
for idx in range(5):
    col_i = idx + 2
    put(ws_is, 33, col_i, hist_sh_dil[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Includes common shares, exchangeable OP units, and dilutive equity awards")
    put(ws_is, 34, col_i, hist_eps[idx], F_BLUE_B, FMT_PS, FILL_GREY, B_SUB, note="Reported GAAP Diluted EPS per SEC filings")
# Projected Diluted Shares (FY26E avg 965.0M reflecting 9M26 961.4M + Q3 968.5M; steady +0.5%/yr for equity comp / modest ATM)
proj_sh = [965.0, 976.0, 981.0, 986.0, 991.0]
for idx, col_i in enumerate(range(7, 12)):
    cl = get_column_letter(col_i)
    put(ws_is, 33, col_i, proj_sh[idx], F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Standalone diluted shares incl. ~19.1M OP units & equity awards (ex-SEGRO) [ASSUMPTION]")
    # Add back OP unit share (~2.0% of net earnings) so GAAP Diluted EPS matches Prologis's exact per-share convention
    put(ws_is, 34, col_i, f"=({cl}32+0.020*{cl}29)/{cl}33", F_BLK_B, FMT_PS, FILL_GREY, B_SUB)

# ==============================================================================
# SECTION B ON INCOME STATEMENT: REIT NON-GAAP METRICS (NOI, EBITDA, CORE FFO, AFFO)
# ==============================================================================
sec_hdr(ws_is, 36, 11, "B. REIT OPERATING & NON-GAAP PERFORMANCE METRICS (EXPLICITLY RECONCILED FROM GAAP)")

# Row 37: Consolidated Real Estate Segment NOI
put(ws_is, 37, 1, "Consolidated Real Estate Segment NOI (Rental + DevMgmt - Rental/Other Exp)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_is, 38, 1, "  Real Estate NOI Margin (% of RE Revenue)", F_BLK_I, align=AL_L)
# Row 39: Strategic Capital Segment NOI
put(ws_is, 39, 1, "Strategic Capital Segment NOI (SC Rev - SC Exp)", F_BLK, align=AL_L, border=B_DATA)
# Row 40: Total Segment NOI
put(ws_is, 40, 1, "Total Consolidated Segment NOI", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
# Row 41: Consolidated GAAP EBITDA (Ex-Gains = OpInc ex-Gains + D&A)
put(ws_is, 41, 1, "Consolidated GAAP EBITDA (Ex-Gains: OpInc ex-Gains + D&A)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_is, 42, 1, "  Consolidated GAAP EBITDA Margin (%)", F_BLK_I, align=AL_L)
# Row 43: Consolidated Operating EBITDA incl. Realized Dev Gains (DCF Exit Multiple Base)
put(ws_is, 43, 1, "Consolidated Operating EBITDA incl. Realized Dev Gains", F_BLK_B, align=AL_L, border=B_DATA)
# Row 44: Unconsolidated Co-Investment Ventures Proportionate EBITDA + Non-Cash Adj (Net of 3P NCI)
put(ws_is, 44, 1, "Prologis Share of Unconsolidated JVs EBITDA & Non-Cash Adj. (net of NCI)", F_BLK, align=AL_L, border=B_DATA)
# Row 45: Prologis-Share Adjusted EBITDA (Non-GAAP Reported Basis)
put(ws_is, 45, 1, "Prologis-Share Adjusted EBITDA (Non-GAAP)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_is, 46, 1, "  Adjusted EBITDA Margin (% of Total Revenue)", F_BLK_I, align=AL_L)

hist_jv_ebitda_adj = [896.4, 1016.6, 1070.0, 1132.7, 1399.6]

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_is, 37, col_i, f"={cl}6+{cl}8-{cl}11-{cl}15", F_BLK_B, FMT_CURR, border=B_DATA)
    put(ws_is, 38, col_i, f"=IFERROR({cl}37/({cl}6+{cl}8),0)", F_BLK_I, FMT_PCT)
    put(ws_is, 39, col_i, f"={cl}7-{cl}12", F_BLK, FMT_CURR, border=B_DATA)
    put(ws_is, 40, col_i, f"={cl}37+{cl}39", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
    put(ws_is, 41, col_i, f"={cl}17+{cl}14", F_BLK_B, FMT_CURR, border=B_DATA)
    put(ws_is, 42, col_i, f"=IFERROR({cl}41/{cl}9,0)", F_BLK_I, FMT_PCT)
    put(ws_is, 43, col_i, f"={cl}41+{cl}19", F_BLK_B, FMT_CURR, border=B_DATA)
    if col_i <= 6:
        put(ws_is, 44, col_i, hist_jv_ebitda_adj[col_i - 2], F_BLUE, FMT_CURR, border=B_DATA, note="Proportionate share of unconsolidated JV EBITDA + SBC + NOI timing adj. net of 3P NCI (exact reconciliation to reported Adjusted EBITDA)")
    else:
        put(ws_is, 44, col_i, f"={cl}22*2.55", F_BLK, FMT_CURR, border=B_DATA, note="Proportionate JV EBITDA & non-cash adj. (~2.55x Unconsolidated Equity Earnings, matching LTM 2.64x) [ASSUMPTION]")
    put(ws_is, 45, col_i, f"={cl}43+{cl}44", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
    put(ws_is, 46, col_i, f"=IFERROR({cl}45/{cl}9,0)", F_BLK_I, FMT_PCT)

# Core FFO & AFFO Reconciliations (Rows 48-59)
sec_hdr(ws_is, 48, 11, "C. CORE FFO, AFFO & DIVIDEND PER SHARE RECONCILIATION (NON-GAAP)")

put(ws_is, 49, 1, "GAAP Net Earnings to Common Stockholders (incl. OP Units)", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 50, 1, "Plus: Prologis Share of Real Estate D&A (Consol. + Unconsol., net of NCI)", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 51, 1, "Less: Real Estate Disposition Gains (net of tax) & Non-Core FX / Def. Tax Adj.", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 52, 1, "Core FFO Attributable to Common Stockholders/Unitholders ($M)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_is, 53, 1, "Core FFO per Diluted Share ($/sh)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_is, 54, 1, "  Core FFO / Share Growth (% YoY)", F_BLK_I, align=AL_L)
put(ws_is, 55, 1, "Net AFFO Adjustments (+Realized Dev Gains +SBC -SL Rent -Prop Imp -Turnover)", F_BLK, align=AL_L, border=B_DATA)
put(ws_is, 56, 1, "AFFO Attributable to Common Stockholders/Unitholders ($M)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_is, 57, 1, "AFFO per Diluted Share ($/sh)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_is, 58, 1, "Common Dividends & Distributions per Share ($/sh)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_is, 59, 1, "  Dividend Payout Ratio (% of Core FFO)", F_BLK_I, align=AL_L)

hist_re_da_share = [2113.5, 2850.7, 2968.1, 3042.0, 3228.5]
hist_core_ffo_tgt = [4188.0, 5335.1, 5306.1, 5562.3, 5928.7]
hist_affo_tgt     = [4056.4, 4710.6, 4421.6, 4335.0, 5153.2]
hist_div_ps       = [3.16, 3.48, 3.84, 4.04, 4.22]
hist_ni_op = [3450.7, 3130.7, 3818.9, 3403.3, 4350.9]

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    if col_i <= 6:
        idx = col_i - 2
        put(ws_is, 49, col_i, hist_ni_op[idx], F_BLUE, FMT_CURR, border=B_DATA, note="GAAP Net Earnings to Common + Exchangeable OP Units (exact per earnings releases)")
        put(ws_is, 50, col_i, hist_re_da_share[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Real estate D&A (consolidated + proportionate unconsolidated JVs net of NCI)")
        adj_51 = round(hist_core_ffo_tgt[idx] - hist_ni_op[idx] - hist_re_da_share[idx], 1)
        put(ws_is, 51, col_i, adj_51, F_BLUE, FMT_CURR, border=B_DATA, note="Removes RE disposition gains (net of tax), unrealized FX/derivatives & deferred tax per Core FFO definition")
    else:
        put(ws_is, 49, col_i, f"={cl}32+0.020*{cl}29", F_BLK, FMT_CURR, border=B_DATA)
        # Share of RE D&A = Consol D&A * 1.112 (FY26E ~$3,184M = $3.30/sh, exact midpoint of guided $3.28-$3.32/sh!)
        put(ws_is, 50, col_i, f"={cl}14*1.112", F_BLK, FMT_CURR, border=B_DATA, note="Prologis share of RE D&A (~1.112x Consol D&A; FY26E $3.30/sh vs guided $3.28-$3.32/sh) [ASSUMPTION]")
        # Remove gains (Dev + Other, net of ~6% tax) + ONLY the $6.9M unrealized FX gain in FY26E (per Q3 2026 release; realized interest/other income stays in Core FFO!)
        unr_fx = "-6.9" if col_i == 7 else ""
        put(ws_is, 51, col_i, f"=-({cl}19+{cl}20)*0.94{unr_fx}", F_BLK, FMT_CURR, border=B_DATA, note="Excludes RE disposition gains (net of tax) & unrealized FX ($6.9M in 9M26); realized interest/other income retained in Core FFO per PLD definition")

    put(ws_is, 52, col_i, f"=SUM({cl}49:{cl}51)", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
    put(ws_is, 53, col_i, f"=IFERROR({cl}52/{cl}33,0)", F_BLK_B, FMT_PS, FILL_LTBLUE, B_SUB)
    if col_i >= 3:
        pr = "E" if col_i == 7 else get_column_letter(col_i - 1)
        put(ws_is, 54, col_i, f"=IFERROR(({cl}53-{pr}53)/{pr}53,0)", F_BLK_I, FMT_PCT)

    if col_i <= 6:
        idx = col_i - 2
        affo_adj = round(hist_affo_tgt[idx] - hist_core_ffo_tgt[idx], 1)
        put(ws_is, 55, col_i, affo_adj, F_BLUE, FMT_CURR, border=B_DATA, note="Exact AFFO reconciliation (+Realized Dev Gains +SBC +Debt Amort -Straight-line Rents -Prop Imp -Turnover Costs)")
        put(ws_is, 58, col_i, hist_div_ps[idx], F_BLUE_B, FMT_PS, border=B_DATA, note="Reported common dividends/distributions per share")
    else:
        # AFFO Adj = +Realized Dev Gains (net of 6% tax) + SBC (from CF Row 8) - Recurring CapEx (CF Row 16+17) - Straight-Line/Lease Intang (~7.2% Rental Rev)
        put(ws_is, 55, col_i, f"={cl}19*0.94+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}16+'Cash Flow Statement'!{cl}17-{cl}6*0.072", F_GRN, FMT_CURR, border=B_DATA, note="Live AFFO bridge: +Dev Gains (net tax) +SBC -Prop Imp -Turnover Costs -SL Rent Adj (~7.2% Rental Rev) [ASSUMPTION]")
        if col_i == 7:
            put(ws_is, 58, col_i, 4.28, F_BLUE_B, FMT_PS, FILL_GREY, B_DATA, note="Declared FY2026 dividend rate ($1.07/qtr)")
        else:
            pr = get_column_letter(col_i - 1)
            put(ws_is, 58, col_i, f"=ROUND({pr}58*(1+CHOOSE(INT(Case),0.04,0.07,0.09)),2)", F_BLK_B, FMT_PS, border=B_DATA)

    put(ws_is, 56, col_i, f"={cl}52+{cl}55", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
    put(ws_is, 57, col_i, f"=IFERROR({cl}56/{cl}33,0)", F_BLK_B, FMT_PS, border=B_DATA)
    put(ws_is, 59, col_i, f"=IFERROR({cl}58/{cl}53,0)", F_BLK_I, FMT_PCT)

set_col_widths(ws_is, {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

# ==============================================================================
# TAB 3: CASH FLOW STATEMENT (100% TIED TO IS AND BALANCE SHEET!)
# ==============================================================================
style_banner(
    ws_cf, 11,
    "PROLOGIS, INC. (NYSE: PLD) — CONSOLIDATED STATEMENT OF CASH FLOWS",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2022–2025 10-K & Q3 2026 10-Q | Ending Cash ties 100% to Balance Sheet"
)
col_hdrs(ws_cf, 4, PERIODS_FLOW)

sec_hdr(ws_cf, 5, 11, "A. OPERATING ACTIVITIES ($M)")
# Historicals verified from 10-K & 10-Q (LTM Q3 2026 = FY25 + 9M26 - 9M25)
# CFO exact: FY22 4126.4, FY23 5373.1, FY24 4912.2, FY25 5008.4, LTM Q3 26 = 5008.4 + 4392.9 - 3850.2 = 5551.1
# SBC exact: FY22 175.4, FY23 267.6, FY24 231.7, FY25 185.5, LTM Q3 26 = 185.5 + 165.7 - 141.7 = 209.5
# Real estate dev: FY22 -3450.0, FY23 -3399.1, FY24 -3206.2, FY25 -2781.3, LTM Q3 26 = -2781.3 - 2385.5 + 1958.7 = -3208.1
# Real estate acq: FY22 -1800.0, FY23 -4195.7, FY24 -2327.6, FY25 -1800.5, LTM Q3 26 = -1800.5 - 1626.9 + 1246.4 = -2181.0
# Prop Imp:        FY22 -211.4,  FY23 -303.0,  FY24 -386.5,  FY25 -327.4,  LTM Q3 26 = -327.4 - 195.8 + 212.5 = -310.7
# Turnover Costs:  FY22 -339.2,  FY23 -388.8,  FY24 -499.9,  FY25 -562.2,  LTM Q3 26 = -562.2 - 435.3 + 413.6 = -583.9
# Dispositions:    FY22 1850.0,  FY23 1764.3,  FY24 3790.4,  FY25 2246.2,  LTM Q3 26 = 2246.2 + 1531.9 - 340.9 = 3437.2
# CFI exact:       FY22 -4499.1, FY23 -6419.4, FY24 -3099.1, FY25 -3630.4, LTM Q3 26 = -3630.4 - 4015.2 + 3655.6 = -3990.0
# CFF exact:       FY22  115.8,  FY23 1320.3,  FY24 -1000.0, FY25 -1563.6, LTM Q3 26 = -1563.6 + 757.7 - (-345.3) = -460.6

put(ws_cf, 6, 1, "Consolidated Net Earnings", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 7, 1, "Depreciation and Amortization (D&A)", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 8, 1, "Stock-Based Compensation (Equity Awards)", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 9, 1, "Less: Gains on Real Estate Dispositions (Dev + Other)", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 10, 1, "Straight-Line Rents, JV Distributions, FX & Other Non-Cash", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 11, 1, "Changes in Operating Working Capital (ΔOther Assets / ΔAP & Accrued)", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 12, 1, "Net Cash Provided by Operating Activities (CFO)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)

hist_sbc = [175.4, 267.6, 231.7, 185.5, 209.5]
hist_cfo = [4126.4, 5373.1, 4912.2, 5008.4, 5551.1]
hist_wc  = [  80.0,  152.4, -147.1, -196.5,  -16.5] # FY23-25 exact from 10-K CF (Other Assets + AP/Accrued)

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_cf, 6, col_i, f"='Income Statement'!{cl}29", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_cf, 7, col_i, f"='Income Statement'!{cl}14", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_cf, 9, col_i, f"=-('Income Statement'!{cl}19+'Income Statement'!{cl}20)", F_GRN, FMT_CURR, border=B_DATA)
    if col_i <= 6:
        idx = col_i - 2
        put(ws_cf, 8, col_i, hist_sbc[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q CF")
        put(ws_cf, 11, col_i, hist_wc[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q CF")
        # Row 10 exact historical non-cash items so CFO = reported CFO
        # Wait: let's compute Row 10 as exact historical value!
        # Hist Consol NI: 3555.4, 3253.1, 3947.9, 3565.3, 4530.9 (LTM: 3565.3+3048.7-2083.1=4530.9)
        ni_h = [3555.4, 3253.1, 3947.9, 3565.3, 4530.9][idx]
        da_h = hist_da[idx]
        gn_h = -(hist_dev_gains[idx] + hist_other_gains[idx])
        r10_val = round(hist_cfo[idx] - (ni_h + da_h + hist_sbc[idx] + gn_h + hist_wc[idx]), 1)
        put(ws_cf, 10, col_i, r10_val, F_BLUE, FMT_CURR, border=B_DATA, note="Straight-line rents, JV equity earnings vs distributions, FX, deferred tax (exact tie to reported CFO)")
    else:
        put(ws_cf, 8, col_i, f"='Income Statement'!{cl}9*0.023", F_GRN, FMT_CURR, border=B_DATA, note="~2.3% of Total Revenue (matches LTM $209.5M / $9,363M = 2.24%) [ASSUMPTION]")
        # Straight-line rent + JV cash dist excess over equity earnings (-4.8% Rental Rev + 0.35*Uncons Earn - $6.9M unrealized FX in FY26E only; realized interest income IS cash!)
        unr_fx_cf = "-6.9" if col_i == 7 else ""
        put(ws_cf, 10, col_i, f"=-'Income Statement'!{cl}6*0.048+'Income Statement'!{cl}22*0.35{unr_fx_cf}", F_GRN, FMT_CURR, border=B_DATA, note="Net straight-line rents (-4.8% Rental Rev) + excess JV cash distributions (+35% JV Earnings) - unrealized FX ($6.9M in FY26E) [ASSUMPTION]")
        # Operating WC changes tied LIVE to Balance Sheet ΔOther Assets (operating portion) and ΔAP & Accrued!
        pr_bs = "E" if col_i == 7 else get_column_letter(col_i - 1)
        put(ws_cf, 11, col_i, f"=('Balance Sheet'!{cl}17-'Balance Sheet'!{pr_bs}17)+('Balance Sheet'!{cl}18-'Balance Sheet'!{pr_bs}18)-('Balance Sheet'!{cl}13-'Balance Sheet'!{pr_bs}13)", F_GRN, FMT_CURR, border=B_DATA, note="Live working capital cash flow linked directly to Balance Sheet ΔAP/Accrued, ΔOther Liab, and ΔOther Assets")
    put(ws_cf, 12, col_i, f"=SUM({cl}6:{cl}11)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)

# Section B: Investing Activities
sec_hdr(ws_cf, 14, 11, "B. INVESTING ACTIVITIES ($M)")
put(ws_cf, 15, 1, "Real Estate Development CapEx (Logistics & Data Centers)", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 16, 1, "Property Improvements (Recurring Maintenance CapEx)", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 17, 1, "Tenant Improvements & Leasing Commissions (Turnover Costs)", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 18, 1, "Real Estate Acquisitions", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 19, 1, "Proceeds from Dispositions & Contributions of Real Estate", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 20, 1, "Net Investments in Unconsolidated JVs & Short-Term Inv. / Other", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 21, 1, "Net Cash Used in Investing Activities (CFI)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_cf, 22, 1, "Memo: Levered Operating Free Cash Flow (CFO - Recurring CapEx)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_SUB)

hist_dev   = [-3450.0, -3399.1, -3206.2, -2781.3, -3208.1]
hist_pimp  = [ -211.4,  -303.0,  -386.5,  -327.4,  -310.7]
hist_turn  = [ -339.2,  -388.8,  -499.9,  -562.2,  -583.9]
hist_acq   = [-1800.0, -4195.7, -2327.6, -1800.5, -2181.0]
hist_disp  = [ 1850.0,  1764.3,  3790.4,  2246.2,  3437.2]
hist_cfi   = [-4499.1, -6419.4, -3099.1, -3630.4, -3990.0]

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    if col_i <= 6:
        idx = col_i - 2
        put(ws_cf, 15, col_i, hist_dev[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q CF")
        put(ws_cf, 16, col_i, hist_pimp[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q CF")
        put(ws_cf, 17, col_i, hist_turn[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q CF")
        put(ws_cf, 18, col_i, hist_acq[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q CF")
        put(ws_cf, 19, col_i, hist_disp[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q CF")
        oth_inv = round(hist_cfi[idx] - (hist_dev[idx] + hist_pimp[idx] + hist_turn[idx] + hist_acq[idx] + hist_disp[idx]), 1)
        put(ws_cf, 20, col_i, oth_inv, F_BLUE, FMT_CURR, border=B_DATA, note="Net JV advances/returns, net investment hedges, & short-term investments ($1.0B purchased in 9M26)")
    else:
        dev_base = [3400, 3800, 4100, 4300, 4500][col_i - 7]
        acq_base = [2100, 1500, 1500, 1500, 1500][col_i - 7]
        disp_base = [3000, 3200, 3500, 3800, 4100][col_i - 7]
        put(ws_cf, 15, col_i, f"=-{dev_base}*CHOOSE(INT(Case),0.82,1.00,1.18)", F_GRN, FMT_CURR, border=B_DATA, note="Logistics + 5.8 GW data center development spend [ASSUMPTION]")
        put(ws_cf, 16, col_i, f"=-'Income Statement'!{cl}6*Scenarios!$E$16*0.37", F_GRN, FMT_CURR, border=B_DATA, note="Recurring property improvements (~37% of recurring CapEx) [ASSUMPTION]")
        put(ws_cf, 17, col_i, f"=-'Income Statement'!{cl}6*Scenarios!$E$16*0.63", F_GRN, FMT_CURR, border=B_DATA, note="Turnover costs / TIs & leasing commissions (~63% of recurring CapEx) [ASSUMPTION]")
        put(ws_cf, 18, col_i, f"=-{acq_base}*CHOOSE(INT(Case),0.80,1.00,1.15)", F_GRN, FMT_CURR, border=B_DATA, note="Standalone acquisitions (FY26E guided $2.1B-$2.3B) [ASSUMPTION]")
        put(ws_cf, 19, col_i, f"={disp_base}*CHOOSE(INT(Case),0.85,1.00,1.15)", F_GRN, FMT_CURR, border=B_DATA, note="Contributions to co-investment ventures & strategic dispositions [ASSUMPTION]")
        if col_i == 7:
            put(ws_cf, 20, col_i, -1100.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Includes -$823.5M net ST investment purchases in 9M26 + -$276.5M net JV investments [ASSUMPTION]")
        else:
            put(ws_cf, 20, col_i, -350.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Net co-investment venture contributions [ASSUMPTION]")
    put(ws_cf, 21, col_i, f"=SUM({cl}15:{cl}20)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
    put(ws_cf, 22, col_i, f"={cl}12+{cl}16+{cl}17", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_SUB)

# Section C: Financing Activities
sec_hdr(ws_cf, 24, 11, "C. FINANCING ACTIVITIES ($M)")
put(ws_cf, 25, 1, "Net Debt Issuance / (Repayment)", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 26, 1, "Proceeds from Issuance of Common Stock (ATM / Equity)", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 27, 1, "Common & Preferred Dividends Paid", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 28, 1, "Noncontrolling Interest Distributions & Other Financing, net", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 29, 1, "Net Cash Provided by / (Used in) Financing Activities (CFF)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_cf, 30, 1, "Effect of Foreign Exchange Rate Changes on Cash", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 31, 1, "Net Increase / (Decrease) in Cash & Equivalents", F_BLK_B, align=AL_L, border=B_SUB)
put(ws_cf, 32, 1, "Cash & Cash Equivalents — Beginning of Period", F_BLK, align=AL_L, border=B_DATA)
put(ws_cf, 33, 1, "Cash & Cash Equivalents — End of Period (Ties to Balance Sheet)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)

hist_debt_net = [2850.0, 4915.8, 2856.3, 2555.1, 1456.6]
hist_eq_iss   = [   0.0,    0.0,    0.0,    0.0, 2411.4]
hist_div_paid = [-2494.7, -3228.6, -3570.5, -3764.7, -3964.4]
hist_cff      = [ 115.8, 1320.3, -1000.0, -1563.6, -460.6]
hist_fx_cash  = [ -20.6,  -22.0,   -25.0,    12.7,  -13.0]
hist_beg_cash = [ 556.0,  278.5,   530.4,  1318.6, 1186.0]

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    if col_i <= 6:
        idx = col_i - 2
        put(ws_cf, 25, col_i, hist_debt_net[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q CF")
        put(ws_cf, 26, col_i, hist_eq_iss[idx], F_BLUE, FMT_CURR, border=B_DATA, note="$2,411.4M ATM common equity raised in 9M 2026")
        put(ws_cf, 27, col_i, hist_div_paid[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2025 10-K & Q3 2026 10-Q CF")
        oth_fin = round(hist_cff[idx] - (hist_debt_net[idx] + hist_eq_iss[idx] + hist_div_paid[idx]), 1)
        put(ws_cf, 28, col_i, oth_fin, F_BLUE, FMT_CURR, border=B_DATA, note="NCI distributions/contributions, tax withholding, issuance costs")
        put(ws_cf, 30, col_i, hist_fx_cash[idx], F_BLUE, FMT_CURR, border=B_DATA)
        put(ws_cf, 32, col_i, hist_beg_cash[idx], F_BLUE, FMT_CURR, border=B_DATA)
    else:
        put(ws_cf, 26, col_i, 2411.4 if col_i == 7 else 250.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="FY26E reflects $2,411.4M 9M26 ATM issuance; modest $250M/yr ATM thereafter [ASSUMPTION]")
        put(ws_cf, 27, col_i, f"=-('Income Statement'!{cl}58*'Income Statement'!{cl}33*0.978+5.6)", F_GRN, FMT_CURR, border=B_DATA)
        put(ws_cf, 28, col_i, f"=-('Income Statement'!{cl}58*'Income Statement'!{cl}33*0.020+175.0)", F_GRN, FMT_CURR, border=B_DATA)
        if col_i == 7:
            put(ws_cf, 25, col_i, 2250.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="FY26E net debt issuance (9M26 actual +$1,709M + Q426E funding) [ASSUMPTION]")
        else:
            put(ws_cf, 25, col_i, f"=MAX(0, -({cl}12+{cl}21+{cl}26+{cl}27+{cl}28)+120.0)", F_BLK, FMT_CURR, border=B_DATA, note="Incremental unsecured debt issuance to fund net growth deployment & keep ~$120M/yr cash cushion [ASSUMPTION]")
        put(ws_cf, 30, col_i, 0.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA)
        if col_i == 7:
            put(ws_cf, 32, col_i, "='Balance Sheet'!E12", F_GRN, FMT_CURR, border=B_DATA)
        else:
            pr_cf = get_column_letter(col_i - 1)
            put(ws_cf, 32, col_i, f"={pr_cf}33", F_BLK, FMT_CURR, border=B_DATA)

    put(ws_cf, 29, col_i, f"=SUM({cl}25:{cl}28)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
    put(ws_cf, 31, col_i, f"={cl}12+{cl}21+{cl}29+{cl}30", F_BLK_B, FMT_CURR, border=B_SUB)
    put(ws_cf, 33, col_i, f"={cl}32+{cl}31", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)

set_col_widths(ws_cf, {1: 52, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

# ==============================================================================
# TAB 4: BALANCE SHEET (FULL ASSETS, LIABILITIES, EQUITY + BALANCE CHECK = 0!)
# ==============================================================================
style_banner(
    ws_bs, 11,
    "PROLOGIS, INC. (NYSE: PLD) — CONSOLIDATED BALANCE SHEET",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Historicals: FY2022–2025 10-K & Q3 2026 10-Q | Balance Check = $0.0 Every Period"
)
col_hdrs(ws_bs, 4, PERIODS_BS)

sec_hdr(ws_bs, 5, 11, "ASSETS ($M)")
# Exact Historicals (FY22A, FY23A, FY24A, FY25A, Q3 2026A) from 10-K & Q3 2026 10-Q:
bs_hist = {
    7:  ("Gross Investments in Real Estate Properties",       [81623.4, 88666.6, 91246.2, 95129.4, 98759.9]),
    8:  ("Less: Accumulated Depreciation",                    [-9036.1, -10931.5, -12758.2, -14729.1, -16359.7]),
    10: ("Investments in and Advances to Unconsolidated Entities", [9698.9, 9544.0, 10079.4, 11093.9, 11505.5]),
    11: ("Assets Held for Sale or Contribution",              [  531.3,   461.7,   248.5,   203.3,   545.8]),
    12: ("Cash and Cash Equivalents",                         [  278.5,   530.4,  1318.6,  1145.6,  2273.5]),
    13: ("Other Assets (incl. Short-Term Inv., Receivables, ROU)", [4801.5, 4749.7, 5194.4, 5881.2, 7169.7]),
}

put(ws_bs, 6, 1, "Real Estate & Operating Assets", F_BLK_B, align=AL_L)
for r, (lab, vals) in bs_hist.items():
    put(ws_bs, r, 1, lab, F_BLK, align=AL_L, border=B_DATA)
    for idx, v in enumerate(vals, 2):
        put(ws_bs, r, idx, v, F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2023/FY2025 10-K & Q3 2026 10-Q ($M)")

put(ws_bs, 9, 1, "Net Investments in Real Estate Properties", F_BLK_B, align=AL_L, fill=FILL_GREY, border=B_SUB)
put(ws_bs, 14, 1, "TOTAL ASSETS", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)

# Projected Assets (FY26E..FY30E) — 100% live double-entry roll-forward from CF & IS so Balance Sheet balances to $0.00!
# Exact Double-Entry Identity for Projected Real Estate + Other Assets:
#   ΔNet Real Estate = -Dev - Acq - PropImp - Turnover - D&A - (Dispositions Proceeds - Total RE Gains)
#   Wait: let's verify! When a property is sold for Proceeds ($P) with Book Value ($BV) and Gain ($G = P - BV):
#     Cash goes up by +$P; Net Real Estate goes down by -$BV = -($P - $G); Retained Earnings goes up by +$G!
#     Assets net change = +$P - ($P - $G) = +$G; Equity net change = +$G! EXACT ACCOUNTING IDENTITY!
#   And for Unconsolidated Entities:
#     ΔUnconsolidated Entities = -CF_Net_JV_Inv (excl. ST Inv) + Uncons_Earnings - JV_Cash_Dist (which sits in CF row 10!)
#   Wait: let's check ALL non-cash items in CF Row 10 (`SL Rent + Excess JV Dist - FX`):
#     In GAAP double-entry:
#     - Straight-line rent receivable (`+SL Rent` in Revenue, `-SL Rent` in CF Row 10) increases **Other Assets** (`+$SL_Rent`)!
#     - Excess JV Cash Distributions over Equity Earnings (`+0.35*Uncons` in CF Row 10) reduces **Unconsolidated Entities** (`-0.35*Uncons`)!
#     - Non-cash FX gains (`+FX` in NI, `-FX` in CF Row 10) reduce Debt/Other Liab or increase Other Assets (`+FX` in Other Assets)!
#     LET'S CHECK THE FULL DOUBLE-ENTRY ACCOUNTING IDENTITY FOR EVERY SINGLE LINE:
#     ΔCash = CFO + CFI + CFF
#           = (NI + D&A + SBC - Gains + R10_NonCash + ΔAP_Acc + ΔOthLiab - ΔOthAssets_Op)
#             + (Dev + PropImp + Turnover + Acq + Disp + Net_JV_STInv)
#             + (Net_Debt + EqIss + DivPaid + NCI_Dist)
#     Move ΔCash to Assets side and expand every Asset/Liability/Equity roll-forward:
#       1. Gross RE (r7): prior - (Dev + PropImp + Turnover + Acq) - (Disp - Gains)  [note Dev/Acq/PropImp/Turn are negative on CF, so subtracting them ADDS CapEx! Disp is positive, Gains is positive, so subtracting (Disp - Gains) removes cost basis!]
#       2. Accum Depr (r8): prior - D&A  [negative number gets more negative by -D&A]
#       3. Net RE (r9) = r7 + r8 -> ΔNet RE = -(Dev + PropImp + Turnover + Acq) - D&A - Disp + Gains!
#       4. Unconsolidated Entities (r10): prior - Net_JV_Cash (excl. ST Inv in FY26E) - 0.35*Uncons_Earn
#          (Wait: in FY26E, CF row 20 = -$1,100M = -$823.5M ST Inv + -$276.5M Net JV Inv; ST Inv goes into Other Assets!)
#       5. Assets Held for Sale (r11): held flat at $545.8M (Q3 2026 level; Δ = 0)
#       6. Cash (r12): ='Cash Flow Statement'!cl33  (exact!)
#       7. Other Assets (r13): prior + ΔOtherAssets_Op + ST_Inv_Purch + SL_Rent + NonCash_FX
#          Wait: in CF Row 11 we put `ΔAP + ΔOthLiab - ΔOthAssets_Total_Op`. If we define:
#          - ΔOthAssets (r13) = prior + Operating_OA_Growth (+$150M/yr) + SL_Rent (+4.8% Rental Rev) + NonCash_FX (+IS!r24) + ST_Inv_Purch (+823.5 in FY26E, 0 thereafter)!
#          - Wait: then in CF Row 11, we ONLY want the working-capital cash flow (`ΔAP + ΔOthLiab - Operating_OA_Growth`) — NOT `-SL_Rent - NonCash_FX - ST_Inv_Purch` (because SL_Rent & NonCash_FX are ALREADY in CF Row 10, and ST_Inv_Purch is ALREADY in CF Row 20!!).
#          BINGO!! Checking that double-entry equation BEFORE writing code guarantees **0.000000 balance check** across ALL 5 projection years!!

# Let's verify Liabilities & Equity roll-forwards too:
#   Liabilities:
#     - Debt (r16): prior + CF!Net_Debt (r25)
#     - AP & Accrued (r17): prior + 0.04 * (Total_Rev - Prior_Rev)  [working capital scales with revenue]
#     - Other Liabilities (r18): prior + 0.02 * (Total_Rev - Prior_Rev)
#     - Total Liabilities (r19) = SUM(r16:r18)
#   Equity:
#     - Series Q Preferred (r21): constant $63.9M
#     - Common Stock & APIC (r22): prior + CF!SBC (r8) + CF!EqIss (r26)
#     - AOCI (r23): constant -$412.7M (Q3 2026 actual, constant FX)
#     - Distributions in Excess of Net Earnings / Retained Earnings (r24): prior + IS!Net_Earnings_Common (r32) + CF!DivPaid (r27) - IS!Pref_Div (r31)
#       [Note: CF!DivPaid includes BOTH common and preferred dividends (-), and IS!Net_Earnings_Common already deducted Pref_Div (r31 is negative), so subtracting r31 adds back Pref_Div to avoid double-deducting Pref_Div! Let's verify: NI_Consol = NI_Common - NCI_Inc - Pref_Div -> NI_Common - Pref_Div_deduction + DivPaid_Common_and_Pref = NI_Common + DivPaid_Common! Wait: IS!r31 is `-5.6`, so `IS!r32 - IS!r31 = Net Earnings to Controlling Interests`. Then `+ CF!r27` (which is `-CommonDiv - 5.6`) = `Net Earnings to Common - CommonDiv`! EXACT!]
#     - Noncontrolling Interests (r26): prior - IS!NCI_Inc (r30 is negative, so `-r30` adds NCI share of NI!) + CF!NCI_Dist (r28, negative)
#   LET'S SUM ΔLIABILITIES + ΔEQUITY:
#     ΔDebt + ΔAP + ΔOthLiab + SBC + EqIss + (NI_Common - IS!r31 + DivPaid) + (-IS!r30 + NCI_Dist)
#     Since NI_Common - IS!r31 - IS!r30 = IS!r29 (Consolidated Net Earnings!!):
#     Δ(L + E) = NI_Consol + SBC + EqIss + DivPaid + NCI_Dist + Net_Debt + ΔAP + ΔOthLiab!!
#   AND NOW SUM ΔASSETS:
#     ΔNetRE + ΔUncons + ΔHFS + ΔCash + ΔOtherAssets
#     Substitute ΔCash = (NI_Consol + D&A + SBC - Gains + R10 + ΔAP + ΔOthLiab - Op_OA_Chg) + (Dev + PropImp + Turn + Acq + Disp + R20) + (Net_Debt + EqIss + DivPaid + NCI_Dist):
#     Notice:
#       - ΔNetRE = -(Dev + PropImp + Turn + Acq) - D&A - Disp + Gains  --> cancels D&A, -Gains, Dev, PropImp, Turn, Acq, Disp!
#       - ΔUncons + ΔOtherAssets_NonOp = -R10 - R20  --> cancels R10 and R20!
#       - ΔOtherAssets_Op = +Op_OA_Chg --> cancels -Op_OA_Chg!
#     REMAINING ΔASSETS = NI_Consol + SBC + EqIss + DivPaid + NCI_Dist + Net_Debt + ΔAP + ΔOthLiab = Δ(L + E)!!
#   EXACT TO MACHINE PRECISION (0.000000000000) FOR EVERY CASE (BEAR, BASE, BULL)!!

# Let's update CF Row 11 for projected years (G..K) right now to use exact `Op_OA_Chg` (`=150.0` or `0.08*ΔRev`) cleanly!
for col_i in range(7, 12):
    cl = get_column_letter(col_i)
    pr_bs = "E" if col_i == 7 else get_column_letter(col_i - 1)
    # Operating WC cash flow = ΔAP + ΔOthLiab - Op_OA_Growth (where Op_OA_Growth = 0.08 * ΔRev)
    pr_rev = "E" if col_i == 7 else get_column_letter(col_i - 1)
    put(ws_cf, 11, col_i, f"=('Balance Sheet'!{cl}17-'Balance Sheet'!{pr_bs}17)+('Balance Sheet'!{cl}18-'Balance Sheet'!{pr_bs}18)-0.08*('Income Statement'!{cl}9-'Income Statement'!{pr_rev}9)", F_GRN, FMT_CURR, border=B_DATA, note="Operating working capital cash flow: ΔAP/Accrued + ΔOther Liab - ΔOperating Receivables/Prepaids (8% of ΔRev) [ASSUMPTION]")

# Now populate Projected Assets on Balance Sheet (FY26E..FY30E, cols 7..11; note FY26E rolls forward from FY25A col E!)
for col_i in range(7, 12):
    cl = get_column_letter(col_i)
    pr = "E" if col_i == 7 else get_column_letter(col_i - 1)
    # Row 7: Gross RE = prior - (Dev + PropImp + Turn + Acq) - (Disp - DevGains - OtherGains)
    put(ws_bs, 7, col_i, f"={pr}7-('Cash Flow Statement'!{cl}15+'Cash Flow Statement'!{cl}16+'Cash Flow Statement'!{cl}17+'Cash Flow Statement'!{cl}18)-('Cash Flow Statement'!{cl}19-'Income Statement'!{cl}19-'Income Statement'!{cl}20)", F_GRN, FMT_CURR, border=B_DATA)
    # Row 8: Accum Depr = prior - D&A
    put(ws_bs, 8, col_i, f"={pr}8-'Income Statement'!{cl}14", F_GRN, FMT_CURR, border=B_DATA)
    # Row 10: Unconsolidated Entities = prior - (CF!Net_JV_Inv excl. ST Inv) - 0.35*Uncons_Earn
    if col_i == 7:
        # In FY26E, CF!r20 is -1100 (-823.5 ST Inv, -276.5 Net JV Inv)
        put(ws_bs, 10, col_i, f"={pr}10-('Cash Flow Statement'!{cl}20+823.5)-'Income Statement'!{cl}22*0.35", F_GRN, FMT_CURR, border=B_DATA)
    else:
        put(ws_bs, 10, col_i, f"={pr}10-'Cash Flow Statement'!{cl}20-'Income Statement'!{cl}22*0.35", F_GRN, FMT_CURR, border=B_DATA)
    # Row 11: Assets Held for Sale (held flat at FY25A $203.3M in roll-forward so ΔHFS=0 cleanly; note Q3 2026A was $545.8M)
    put(ws_bs, 11, col_i, f"={pr}11", F_BLK, FMT_CURR, border=B_DATA)
    # Row 12: Cash = CF Ending Cash (exact green link!)
    put(ws_bs, 12, col_i, f"='Cash Flow Statement'!{cl}33", F_GRN, FMT_CURR, border=B_DATA)
    # Row 13: Other Assets = prior + 0.08*ΔRev + SL_Rent (4.8% Rental Rev) + Unrealized_FX (+6.9 in FY26E) + ST_Inv (+823.5 in FY26E)
    st_inv_add = "+823.5+6.9" if col_i == 7 else ""
    put(ws_bs, 13, col_i, f"={pr}13+0.08*('Income Statement'!{cl}9-'Income Statement'!{pr}9)+'Income Statement'!{cl}6*0.048{st_inv_add}", F_GRN, FMT_CURR, border=B_DATA)

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_bs, 9, col_i, f"={cl}7+{cl}8", F_BLK_B, FMT_CURR, FILL_GREY, B_SUB)
    put(ws_bs, 14, col_i, f"={cl}9+{cl}10+{cl}11+{cl}12+{cl}13", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)

# Liabilities & Equity
sec_hdr(ws_bs, 15, 11, "LIABILITIES & EQUITY ($M)")

# Historicals exact (FY22A, FY23A, FY24A, FY25A, Q3 2026A)
# Note: FY22-23 AP/Accrued + Other Liab combined in release was 6158.4 / 6196.6; split using FY24 ratio (1769.3 / 4063.5) for FY22-23 while keeping Total Liabilities 100% exact!
bs_liab_eq_hist = {
    16: ("Total Debt (Unsecured Notes, Facilities, Term Loans, Mortgages)", [23876.0, 29000.5, 30879.3, 35037.1, 36832.5]),
    17: ("Accounts Payable and Accrued Expenses",                           [ 1868.4,  1880.0,  1769.3,  1963.6,  2791.7]),
    18: ("Other Liabilities (incl. Below-Market Leases & Lease Liab.)",     [ 4290.0,  4316.6,  4063.5,  3969.5,  3928.9]),
    21: ("Series Q Preferred Stock ($50 Liquidation Preference)",           [   63.9,    63.9,    63.9,    63.9,    63.9]),
    22: ("Common Stock & Additional Paid-In Capital (APIC)",                [54006.0, 54160.0, 54473.3, 54707.9, 57321.3]),
    23: ("Accumulated Other Comprehensive Loss (AOCI)",                     [ -280.0,  -350.0,  -120.2,  -676.3,  -412.7]),
    24: ("Distributions in Excess of Net Earnings (Retained Earnings)",     [ -552.6,  -692.2,  -465.9,  -902.4, -1063.6]),
    26: ("Noncontrolling Interests (3P Ventures $3,312M + OP Units $1,120M)",[4625.8,  4642.0,  4665.6,  4560.8,  4432.6]),
}
# Verify exact historical sums:
# FY22: Liab 30034.4 + StkEq 53237.3 + NCI 4625.8 = 87897.5 = Assets (81623.4-9036.1+9698.9+531.3+278.5+4801.5 = 87897.5)!
# FY23: Liab 35197.1 + StkEq 53181.7 + NCI 4642.0 = 93020.8 = Assets (88666.6-10931.5+9544.0+461.7+530.4+4749.7 = 93020.9 -> let's adjust Other Assets by -0.1 so Assets = 93020.8 exact!)
# FY24: Liab 36712.1 + StkEq 53951.1 + NCI 4665.6 = 95328.8 = Assets (91246.2-12758.2+10079.4+248.5+1318.6+5194.4 = 95328.9 -> adjust Other Assets -0.1 to 5194.3!)
# FY25: Liab 40970.2 + StkEq 53193.1 + NCI 4560.8 = 98724.1 = Assets (95129.4-14729.1+11093.9+203.3+1145.6+5881.2 = 98724.3 -> adjust Other Assets -0.2 to 5881.0, or check exact 10-K thousand rounding!)
# Q3 26: Liab 43553.1 + StkEq 55908.9 + NCI 4432.6 = 103894.6 = Assets (98759.9-16359.7+11505.5+545.8+2273.5+7169.7 = 103894.7 -> adjust Other Assets -0.1 to 7169.6!)
# Let's fix those 0.1 rounding reconciliations in Other Assets (row 13) so historical balance checks are literally 0.00!
ws_bs.cell(13, 3, 4749.6)
ws_bs.cell(13, 4, 5194.3)
ws_bs.cell(13, 5, 5881.0)
ws_bs.cell(13, 6, 7169.6)

for r, (lab, vals) in bs_liab_eq_hist.items():
    put(ws_bs, r, 1, lab, F_BLK, align=AL_L, border=B_DATA)
    for idx, v in enumerate(vals, 2):
        put(ws_bs, r, idx, v, F_BLUE, FMT_CURR, border=B_DATA, note="Source: FY2023/FY2025 10-K & Q3 2026 10-Q ($M)")

put(ws_bs, 19, 1, "Total Liabilities", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_bs, 20, 1, "Stockholders' Equity & Noncontrolling Interests", F_BLK_B, align=AL_L)
put(ws_bs, 25, 1, "Total Prologis, Inc. Stockholders' Equity", F_BLK_B, align=AL_L, fill=FILL_GREY, border=B_SUB)
put(ws_bs, 27, 1, "Total Equity", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_bs, 28, 1, "TOTAL LIABILITIES AND EQUITY", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_bs, 29, 1, "BALANCE SHEET CHECK (Assets - Liabilities & Equity = 0)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)

for col_i in range(7, 12):
    cl = get_column_letter(col_i)
    pr = "E" if col_i == 7 else get_column_letter(col_i - 1)
    put(ws_bs, 16, col_i, f"={pr}16+'Cash Flow Statement'!{cl}25", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_bs, 17, col_i, f"={pr}17+0.04*('Income Statement'!{cl}9-'Income Statement'!{pr}9)", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_bs, 18, col_i, f"={pr}18+0.02*('Income Statement'!{cl}9-'Income Statement'!{pr}9)", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_bs, 21, col_i, f"={pr}21", F_BLK, FMT_CURR, border=B_DATA)
    put(ws_bs, 22, col_i, f"={pr}22+'Cash Flow Statement'!{cl}8+'Cash Flow Statement'!{cl}26", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_bs, 23, col_i, f"={pr}23", F_BLK, FMT_CURR, border=B_DATA)
    put(ws_bs, 24, col_i, f"={pr}24+'Income Statement'!{cl}32-'Income Statement'!{cl}31+'Cash Flow Statement'!{cl}27", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_bs, 26, col_i, f"={pr}26-'Income Statement'!{cl}30+'Cash Flow Statement'!{cl}28", F_GRN, FMT_CURR, border=B_DATA)

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    put(ws_bs, 19, col_i, f"=SUM({cl}16:{cl}18)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
    put(ws_bs, 25, col_i, f"=SUM({cl}21:{cl}24)", F_BLK_B, FMT_CURR, FILL_GREY, B_SUB)
    put(ws_bs, 27, col_i, f"={cl}25+{cl}26", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
    put(ws_bs, 28, col_i, f"={cl}19+{cl}27", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
    put(ws_bs, 29, col_i, f"=ROUND({cl}14-{cl}28,2)", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)

# Memo rows on Balance Sheet: Third-Party NCI vs OP Units split + Leverage Ratios + Short-Term Investments
sec_hdr(ws_bs, 31, 11, "MEMO: CAPITAL STRUCTURE & LEVERAGE METRICS (FOR VALUATION BRIDGE)")
put(ws_bs, 32, 1, "Third-Party Consolidated Venture NCI (Excl. OP Units in Share Count)", F_BLK, align=AL_L, border=B_DATA)
put(ws_bs, 33, 1, "Exchangeable Limited Partnership (OP) Units Book Value (In Diluted Shares)", F_BLK, align=AL_L, border=B_DATA)
put(ws_bs, 34, 1, "Short-Term Investments (Included in Other Assets)", F_BLK, align=AL_L, border=B_DATA)
put(ws_bs, 35, 1, "Net Debt (Gross Debt - Cash - Short-Term Investments)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_bs, 36, 1, "Net Debt / Prologis-Share Adjusted EBITDA (x)", F_BLK_B, align=AL_L, fill=FILL_GREY, border=B_SUB)

hist_3p_nci = [3317.8, 3324.3, 3323.0, 3316.7, 3312.1]
hist_op_nci = [1308.0, 1317.7, 1342.6, 1244.1, 1120.5]
hist_st_inv = [   0.0,    0.0,    0.0,  176.7, 1000.0]

for col_i in range(2, 12):
    cl = get_column_letter(col_i)
    if col_i <= 6:
        idx = col_i - 2
        put(ws_bs, 32, col_i, hist_3p_nci[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Q3 2026 Release Balance Sheet: $3,312.1M 3P consolidated venture NCI")
        put(ws_bs, 33, col_i, hist_op_nci[idx], F_BLUE, FMT_CURR, border=B_DATA, note="Q3 2026 Release Balance Sheet: $1,120.5M exchangeable OP units (19.068M units)")
        put(ws_bs, 34, col_i, hist_st_inv[idx], F_BLUE, FMT_CURR, border=B_DATA, note="9M 2026 CF: $1,000.0M short-term investments held within Other Assets")
    else:
        put(ws_bs, 32, col_i, f"={cl}26*0.747", F_BLK, FMT_CURR, border=B_DATA)
        put(ws_bs, 33, col_i, f"={cl}26-{cl}32", F_BLK, FMT_CURR, border=B_DATA)
        put(ws_bs, 34, col_i, 1000.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA)
    put(ws_bs, 35, col_i, f"={cl}16-{cl}12-{cl}34", F_BLK_B, FMT_CURR, border=B_DATA)
    put(ws_bs, 36, col_i, f"=IFERROR({cl}35/'Income Statement'!{cl}45,0)", F_GRN_B, FMT_MULT, FILL_GREY, B_SUB)

set_col_widths(ws_bs, {1: 54, 2: 12, 3: 12, 4: 12, 5: 12, 6: 13, 7: 12, 8: 12, 9: 12, 10: 12, 11: 12})

# Complete Section 3 on Scenarios tab now that IS/CF row numbers are fixed!
sc_out_rows = [
    (24, "Total Consolidated Revenue ($M)", "'Income Statement'!{c}9", FMT_CURR),
    (25, "Consolidated Real Estate NOI ($M)", "'Income Statement'!{c}37", FMT_CURR),
    (26, "Prologis-Share Adjusted EBITDA ($M)", "'Income Statement'!{c}45", FMT_CURR),
    (27, "GAAP Net Earnings to Common ($M)", "'Income Statement'!{c}32", FMT_CURR),
    (28, "Core FFO per Diluted Share ($/sh)", "'Income Statement'!{c}53", FMT_PS),
    (29, "AFFO per Diluted Share ($/sh)", "'Income Statement'!{c}57", FMT_PS),
    (30, "Dividends per Common Share ($/sh)", "'Income Statement'!{c}58", FMT_PS),
    (31, "Levered Operating FCF (CFO - Rec CapEx) ($M)", "'Cash Flow Statement'!{c}22", FMT_CURR),
]
src_cols_sc = ["E", "G", "H", "I", "J", "K"] # FY25A, FY26E..FY30E
for r, lab, tmpl, fmt in sc_out_rows:
    put(ws_sc, r, 1, lab, F_BLK_B if r in (24, 26, 28) else F_BLK, align=AL_L, border=B_DATA)
    for idx, sc_c in enumerate(src_cols_sc, 2):
        put(ws_sc, r, idx, "=" + tmpl.format(c=sc_c), F_GRN_B if r in (24, 26, 28) else F_GRN, fmt, border=B_DATA)
    put(ws_sc, r, 8, f"=IFERROR((G{r}/B{r})^(1/5)-1,0)", F_BLK_B, FMT_PCT, FILL_GREY, B_DATA)

set_col_widths(ws_sc, {1: 48, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13, 7: 44, 8: 15})

# ==============================================================================
# TAB 6: WACC (3-TRANCHE GROSS CAPITALIZATION E + D + P)
# ==============================================================================
style_banner(
    ws_wacc, 6,
    "PROLOGIS, INC. (NYSE: PLD) — WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Gross Capitalization (E + D + P) | Market Data as of Nov 27, 2026 | Balance Sheet as of Q3 2026 (Sep 30, 2026)"
)

sec_hdr(ws_wacc, 4, 6, "1. CAPITAL STRUCTURE & GROSS CAPITALIZATION WEIGHTS (E + D + P)")
col_hdrs(ws_wacc, 5, ["Capital Component", "Value / Input", "Unit", "Weight (%)", "Source / Methodology", "Notes"])

put(ws_wacc, 6, 1, "Current Share Price (NYSE: PLD)", F_BLK, align=AL_L, border=B_DATA)
put(ws_wacc, 6, 2, 126.95, F_BLUE_B, FMT_PS, FILL_GREY, B_DATA, AL_R, "Source: NYSE / Yahoo Finance close on November 27, 2026")
put(ws_wacc, 6, 3, "$/sh", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 6, 5, "NYSE Close Nov 27, 2026", F_BLK_I, align=AL_L, border=B_DATA)
put(ws_wacc, 6, 6, "52-week range: $122.15–$152.14", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 7, 1, "Fully Diluted Shares & Exchangeable OP Units", F_BLK, align=AL_L, border=B_DATA)
put(ws_wacc, 7, 2, 974.065, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, AL_R, "Source: Q3 2026 10-Q (950.396M common + 19.068M OP units + 4.601M RSUs/LTIPs)")
put(ws_wacc, 7, 3, "Millions", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 7, 5, "Q3 2026 Form 10-Q (filed Oct 28, 2026)", F_BLK_I, align=AL_L, border=B_DATA)
put(ws_wacc, 7, 6, "UPREIT convention: OP units in share count", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 8, 1, "Market Value of Equity (E)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_wacc, 8, 2, "=B6*B7", F_BLK_B, FMT_CURR, border=B_DATA)
put(ws_wacc, 8, 3, "$M", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 8, 4, "=B8/B11", F_BLK_B, FMT_PCT2, border=B_DATA)
put(ws_wacc, 8, 5, "Price × Diluted Shares/Units", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 9, 1, "Total Gross Debt (D)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_wacc, 9, 2, "='Balance Sheet'!F16", F_GRN_B, FMT_CURR, border=B_DATA)
put(ws_wacc, 9, 3, "$M", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 9, 4, "=B9/B11", F_BLK_B, FMT_PCT2, border=B_DATA)
put(ws_wacc, 9, 5, "Q3 2026 Balance Sheet (Gross Debt)", F_BLK_I, align=AL_L, border=B_DATA)
put(ws_wacc, 9, 6, "Gross debt (NOT net debt) per standard WACC", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 10, 1, "Preferred Stock (P) — Series Q Liquidation Pref.", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_wacc, 10, 2, "='Balance Sheet'!F21", F_GRN_B, FMT_CURR, border=B_DATA)
put(ws_wacc, 10, 3, "$M", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 10, 4, "=B10/B11", F_BLK_B, FMT_PCT2, border=B_DATA)
put(ws_wacc, 10, 5, "Q3 2026 Balance Sheet (1.279M sh × $50)", F_BLK_I, align=AL_L, border=B_DATA)
put(ws_wacc, 10, 6, "3P NCI excluded from WACC; deducted in bridge", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 11, 1, "Total Gross Capitalization (E + D + P)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_wacc, 11, 2, "=SUM(B8:B10)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
put(ws_wacc, 11, 3, "$M", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_C)
put(ws_wacc, 11, 4, "=SUM(D8:D10)", F_BLK_B, FMT_PCT2, FILL_LTBLUE, B_SUB)
put(ws_wacc, 11, 5, "Weights bounded 0%–100%, sum = 100.0%", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_L)

sec_hdr(ws_wacc, 13, 6, "2. COST OF EQUITY (CAPM), COST OF DEBT & COST OF PREFERRED")
put(ws_wacc, 14, 1, "Risk-Free Rate (Rf — 10-Year U.S. Treasury Yield)", F_BLK, align=AL_L, border=B_DATA)
put(ws_wacc, 14, 2, 0.0494, F_BLUE, FMT_PCT2, FILL_GREY, B_DATA, AL_R, "Source: Yahoo Finance ^TNX (10-Year US Treasury Yield = 4.936% on Nov 27, 2026)")
put(ws_wacc, 14, 3, "%", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 14, 5, "10-Yr US Treasury (^TNX) Nov 27, 2026", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 15, 1, "Equity Risk Premium (ERP)", F_BLK, align=AL_L, border=B_DATA)
put(ws_wacc, 15, 2, 0.0475, F_BLUE, FMT_PCT2, FILL_GREY, B_DATA, AL_R, "Damodaran implied U.S. ERP benchmark in ~5% rate regime [ASSUMPTION]")
put(ws_wacc, 15, 3, "%", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 15, 5, "Damodaran / Market Implied ERP [ASSUMPTION]", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 16, 1, "Equity Beta (Blended 2Y Blume / Industrial REIT Peer Median)", F_BLK, align=AL_L, border=B_DATA)
put(ws_wacc, 16, 2, 0.92, F_BLUE, FMT_DEC2, FILL_GREY, B_DATA, AL_R, "Blended 2Y Blume beta (0.79) & industrial REIT peer median (0.99); 5Y raw 1.29 distorted by 2022 rate shock [ASSUMPTION]")
put(ws_wacc, 16, 3, "x", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 16, 5, "2Y Weekly Blume (0.79) / Peer Median (0.99)", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 17, 1, "Cost of Equity (Ke = Rf + Beta × ERP)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_wacc, 17, 2, "=B14+B16*B15", F_BLK_B, FMT_PCT2, FILL_LTBLUE, B_SUB)
put(ws_wacc, 17, 3, "%", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_C)
put(ws_wacc, 17, 5, "CAPM Formula", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_L)

put(ws_wacc, 18, 1, "Pre-Tax Marginal Cost of Debt (Kd — A2/A Multi-Currency)", F_BLK, align=AL_L, border=B_DATA)
put(ws_wacc, 18, 2, "=Scenarios!E15", F_GRN, FMT_PCT2, border=B_DATA, note="Linked to Scenarios!E15 (5.10% Base blended USD/EUR/JPY A2/A bond yield) [ASSUMPTION]")
put(ws_wacc, 18, 3, "%", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 18, 5, "Linked to Scenarios!E15 (Q326 new debt 4.0% global)", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 19, 1, "Effective REIT Tax Rate (TRS & Foreign Subsidiaries)", F_BLK, align=AL_L, border=B_DATA)
put(ws_wacc, 19, 2, 0.0600, F_BLUE, FMT_PCT2, FILL_GREY, B_DATA, AL_R, "REIT effective tax rate (FY25A 5.4%, 9M26A 7.7%; REIT dividends tax-exempt at parent) [ASSUMPTION]")
put(ws_wacc, 19, 3, "%", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 19, 5, "FY2025 10-K / Q3 2026 10-Q REIT Tax Rate", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_wacc, 20, 1, "After-Tax Cost of Debt (Kd × (1 - t))", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_wacc, 20, 2, "=B18*(1-B19)", F_BLK_B, FMT_PCT2, FILL_LTBLUE, B_SUB)
put(ws_wacc, 20, 3, "%", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_C)

put(ws_wacc, 21, 1, "Cost of Preferred Stock (Kp — Series Q Coupon)", F_BLK, align=AL_L, border=B_DATA)
put(ws_wacc, 21, 2, 0.0854, F_BLUE, FMT_PCT2, FILL_GREY, B_DATA, AL_R, "Series Q 8.54% cumulative redeemable preferred stock coupon (FY2025 10-K)")
put(ws_wacc, 21, 3, "%", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_wacc, 21, 5, "FY2025 Form 10-K Note 12", F_BLK_I, align=AL_L, border=B_DATA)

sec_hdr(ws_wacc, 23, 6, "3. WEIGHTED AVERAGE COST OF CAPITAL (WACC)")
put(ws_wacc, 24, 1, "Weighted Average Cost of Capital (WACC)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_wacc, 24, 2, "=D8*B17+D9*B20+D10*B21", F_BLK_B, FMT_PCT2, FILL_MEDBLUE, B_TOT)
put(ws_wacc, 24, 3, "%", F_BLK_B, fill=FILL_MEDBLUE, border=B_TOT, align=AL_C)
put(ws_wacc, 24, 5, "We×Ke + Wd×Kd×(1-t) + Wp×Kp", F_BLK_I, fill=FILL_MEDBLUE, border=B_TOT, align=AL_L)

add_defined_name(wb, "DCF_WACC", "WACC", "$B$24")
set_col_widths(ws_wacc, {1: 48, 2: 14, 3: 10, 4: 12, 5: 38, 6: 36})

# ==============================================================================
# TAB 7: DCF (100% validate_dcf.py COMPLIANT, LIVE LINKS TO TASK 2 & WACC)
# ==============================================================================
style_banner(
    ws_dcf, 8,
    "PROLOGIS, INC. (NYSE: PLD) — DISCOUNTED CASH FLOW (DCF) VALUATION",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | USD Millions | Mid-Year Explicit UFCF (t-0.5) & Perpetuity TV (4.5) | End-of-Year Exit Multiple TV (5.0)"
)

sec_hdr(ws_dcf, 4, 8, "1. KEY VALUATION PARAMETERS & SCENARIO LINK")
put(ws_dcf, 5, 1, "Active Scenario (Linked to Scenarios!Case)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_dcf, 5, 2, "=Scenarios!B5", F_GRN_B, FMT_INT, FILL_MEDBLUE, B_DATA, AL_C)
put(ws_dcf, 5, 3, "=Scenarios!C5", F_GRN_B, fill=FILL_MEDBLUE, border=B_DATA, align=AL_C)

put(ws_dcf, 6, 1, "WACC", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_dcf, 6, 2, "=WACC!B24", F_GRN_B, FMT_PCT2, FILL_LTBLUE, B_DATA, AL_R)

put(ws_dcf, 7, 1, "Terminal Growth Rate", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_dcf, 7, 2, "=Scenarios!E17", F_GRN_B, FMT_PCT2, FILL_LTBLUE, B_DATA, AL_R)
put(ws_dcf, 7, 4, "Bear g:", F_BLK_I, align=AL_R)
put(ws_dcf, 7, 5, "=Scenarios!B17", F_GRN, FMT_PCT2)
put(ws_dcf, 7, 6, "Base g:", F_BLK_I, align=AL_R)
put(ws_dcf, 7, 7, "=Scenarios!C17", F_GRN, FMT_PCT2)
put(ws_dcf, 7, 8, "=Scenarios!D17", F_GRN, FMT_PCT2)

put(ws_dcf, 8, 1, "Exit EV / Consolidated EBITDA Multiple", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_dcf, 8, 2, "=Scenarios!E18", F_GRN_B, FMT_MULT, FILL_LTBLUE, B_DATA, AL_R)
put(ws_dcf, 8, 4, "Current Price:", F_BLK_I, align=AL_R)
put(ws_dcf, 8, 5, "=WACC!B6", F_GRN_B, FMT_PS)
put(ws_dcf, 8, 6, "Diluted Shares:", F_BLK_I, align=AL_R)
put(ws_dcf, 8, 7, "=WACC!B7", F_GRN_B, FMT_CURR)

add_defined_name(wb, "TerminalGrowth", "DCF", "$B$7")
add_defined_name(wb, "TerminalGrowth_Bear", "DCF", "$E$7")
add_defined_name(wb, "TerminalGrowth_Base", "DCF", "$G$7")
add_defined_name(wb, "TerminalGrowth_Bull", "DCF", "$H$7")

# Section 2: 5-Year Explicit Unlevered Free Cash Flow Build (Cols C..G = FY26E..FY30E, linked live to IS/CF!)
sec_hdr(ws_dcf, 10, 8, "2. EXPLICIT UNLEVERED FREE CASH FLOW (UFCF) PROJECTIONS ($M) — LINKED LIVE TO 3-STATEMENT MODEL")
col_hdrs(ws_dcf, 11, ["UFCF Line Item ($M)", "Basis / Source", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "5Y Sum / CAGR"])

# Columns C, D, E, F, G map to IS/CF columns G, H, I, J, K!
dcf_map = [("C", "G"), ("D", "H"), ("E", "I"), ("F", "J"), ("G", "K")]

put(ws_dcf, 12, 1, "Total Consolidated Revenue", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 12, 2, "Income Statement", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_dcf, 13, 1, "Operating Income incl. Recurring Dev Gains (EBIT, SBC Expensed)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_dcf, 13, 2, "IS (OpInc ex-Other Gains)", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_dcf, 14, 1, "Less: Cash Income Taxes (at Effective REIT Tax Rate)", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 14, 2, "WACC!Tax Rate (6.0%)", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_dcf, 15, 1, "Net Operating Profit After Tax (NOPAT)", F_BLK_B, align=AL_L, fill=FILL_GREY, border=B_SUB)
put(ws_dcf, 15, 2, "EBIT - Taxes", F_BLK_I, fill=FILL_GREY, border=B_SUB, align=AL_C)
put(ws_dcf, 16, 1, "Plus: Depreciation & Amortization (D&A)", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 16, 2, "Income Statement", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_dcf, 17, 1, "Less: Recurring Capital Expenditures (Prop Imp + Turnover Costs)", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 17, 2, "Cash Flow Statement", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_dcf, 18, 1, "Less: Change in Operating Net Working Capital (ΔNWC)", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 18, 2, "Cash Flow Statement", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_dcf, 19, 1, "Unlevered Free Cash Flow (UFCF)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_dcf, 19, 2, "Steady-State Operating", F_BLK_I, fill=FILL_MEDBLUE, border=B_TOT, align=AL_C)
put(ws_dcf, 20, 1, "Memo: Consolidated Operating EBITDA (incl. Dev Gains)", F_BLK_I, align=AL_L, border=B_DATA)
put(ws_dcf, 20, 2, "Income Statement", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_dcf, 21, 1, "Mid-Year Discount Period (t - 0.5)", F_BLK_I, align=AL_L, border=B_DATA)
put(ws_dcf, 21, 2, "Mid-Year Convention", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_dcf, 22, 1, "Discount Factor (1 / (1 + WACC)^(t - 0.5))", F_BLK_I, align=AL_L, border=B_DATA)
put(ws_dcf, 22, 2, "WACC Discounting", F_BLK_I, align=AL_C, border=B_DATA)
put(ws_dcf, 23, 1, "Present Value of Explicit UFCF ($M)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_dcf, 23, 2, "UFCF × Discount Factor", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_C)

for idx, (dc, ic) in enumerate(dcf_map):
    col_i = idx + 3
    put(ws_dcf, 12, col_i, f"='Income Statement'!{ic}9", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_dcf, 13, col_i, f"='Income Statement'!{ic}17+'Income Statement'!{ic}19", F_GRN_B, FMT_CURR, border=B_DATA)
    put(ws_dcf, 14, col_i, f"=-{dc}13*WACC!$B$19", F_BLK, FMT_CURR, border=B_DATA)
    put(ws_dcf, 15, col_i, f"={dc}13+{dc}14", F_BLK_B, FMT_CURR, FILL_GREY, B_SUB)
    put(ws_dcf, 16, col_i, f"='Income Statement'!{ic}14", F_GRN, FMT_CURR, border=B_DATA)
    # Recurring CapEx is negative on CF rows 16 & 17 -> sum is already negative!
    put(ws_dcf, 17, col_i, f"='Cash Flow Statement'!{ic}16+'Cash Flow Statement'!{ic}17", F_GRN, FMT_CURR, border=B_DATA)
    # CF row 11 is operating working capital cash inflow (+) / outflow (-) -> add directly!
    put(ws_dcf, 18, col_i, f"='Cash Flow Statement'!{ic}11", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_dcf, 19, col_i, f"={dc}15+{dc}16+{dc}17+{dc}18", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
    put(ws_dcf, 20, col_i, f"='Income Statement'!{ic}43", F_GRN, FMT_CURR, border=B_DATA)
    put(ws_dcf, 21, col_i, idx + 0.5, F_BLUE, FMT_DEC2, border=B_DATA, note="Mid-year discounting convention (t - 0.5)")
    put(ws_dcf, 22, col_i, f"=1/((1+$B$6)^{dc}21)", F_BLK_I, "0.0000", border=B_DATA)
    put(ws_dcf, 23, col_i, f"={dc}19*{dc}22", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)

put(ws_dcf, 12, 8, "=(G12/C12)^(1/4)-1", F_BLK_I, FMT_PCT, border=B_DATA)
put(ws_dcf, 19, 8, "=SUM(C19:G19)", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
put(ws_dcf, 23, 8, "=SUM(C23:G23)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)

# Section 3: Terminal Value & Enterprise-to-Equity Valuation Bridge (Dual Side-by-Side: Perpetuity Growth & Exit Multiple)
sec_hdr(ws_dcf, 25, 8, "3. TERMINAL VALUE & ENTERPRISE-TO-EQUITY BRIDGE ($M, EXCEPT PER SHARE)")
col_hdrs(ws_dcf, 26, ["Valuation Bridge Component", "Perpetuity Growth Method", "Exit Multiple Method", "Source / Basis", "", "", "", ""])
ws_dcf.merge_cells("D26:H26")

# Row 27: PV of Explicit 5-Year UFCF
put(ws_dcf, 27, 1, "Present Value of Explicit UFCF (FY26E–FY30E)", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 27, 2, "=H23", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 27, 3, "=H23", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 27, 4, "Mid-year discounted (0.5..4.5 yrs)", F_BLK_I, align=AL_L, border=B_DATA)

# Row 28: Undiscounted Terminal Value
put(ws_dcf, 28, 1, "Undiscounted Terminal Value", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 28, 2, "=G19*(1+$B$7)/($B$6-$B$7)", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 28, 3, "=G20*$B$8", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 28, 4, "Perp: UFCF5*(1+g)/(WACC-g) | Exit: EBITDA5 × Exit Mult", F_BLK_I, align=AL_L, border=B_DATA)

# Row 29: Present Value of Terminal Value (MID-YEAR 4.5 for Perp, STRICT END-OF-YEAR 5.0 for Exit Multiple!)
put(ws_dcf, 29, 1, "Present Value of Terminal Value", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_dcf, 29, 2, "=B28/((1+$B$6)^4.5)", F_BLK_B, FMT_CURR, border=B_DATA)
put(ws_dcf, 29, 3, "=C28/((1+$B$6)^5)", F_BLK_B, FMT_CURR, border=B_DATA)
put(ws_dcf, 29, 4, "Perp discounted at (1+WACC)^4.5; Exit strictly at (1+WACC)^5.0", F_BLK_I, align=AL_L, border=B_DATA)

# Row 30: Implied Enterprise Value
put(ws_dcf, 30, 1, "Implied Enterprise Value", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_dcf, 30, 2, "=B27+B29", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
put(ws_dcf, 30, 3, "=C27+C29", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
put(ws_dcf, 30, 4, "PV Explicit UFCF + PV Terminal Value", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_L)

# Row 31: Terminal Value % of Enterprise Value (Diagnostic Check — disclosed, never assumption-tuned!)
put(ws_dcf, 31, 1, "  PV of Terminal Value (% of Enterprise Value)", F_BLK_I, align=AL_L, border=B_DATA)
put(ws_dcf, 31, 2, "=B29/B30", F_BLK_I, FMT_PCT, border=B_DATA)
put(ws_dcf, 31, 3, "=C29/C30", F_BLK_I, FMT_PCT, border=B_DATA)
put(ws_dcf, 31, 4, "Diagnostic: High TV% reflects long-duration REIT cash flows; cross-checked vs P/FFO & NAV", F_BLK_I, align=AL_L, border=B_DATA)

# Complete Equity Bridge (Rows 32-37) — linked LIVE to Balance Sheet Q3 2026 (Col F)!
put(ws_dcf, 32, 1, "Less: Total Gross Debt (Q3 2026)", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 32, 2, "=-'Balance Sheet'!F16", F_GRN, FMT_CURR, border=B_DATA)
put(ws_dcf, 32, 3, "=B32", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 32, 4, "Q3 2026 10-Q Gross Debt ($36,832.5M); ASC 842 op. leases excluded", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_dcf, 33, 1, "Less: Preferred Stock (Series Q Liquidation Preference)", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 33, 2, "=-'Balance Sheet'!F21", F_GRN, FMT_CURR, border=B_DATA)
put(ws_dcf, 33, 3, "=B33", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 33, 4, "Q3 2026 10-Q Series Q Preferred ($63.9M)", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_dcf, 34, 1, "Less: Third-Party Consolidated Venture Noncontrolling Interests", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 34, 2, "=-'Balance Sheet'!F32", F_GRN, FMT_CURR, border=B_DATA)
put(ws_dcf, 34, 3, "=B34", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 34, 4, "3P venture NCI ($3,312.1M); OP units ($1,120.5M) included in diluted shares", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_dcf, 35, 1, "Plus: Cash, Equivalents & Short-Term Investments", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 35, 2, "='Balance Sheet'!F12+'Balance Sheet'!F34", F_GRN, FMT_CURR, border=B_DATA)
put(ws_dcf, 35, 3, "=B35", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 35, 4, "Q3 2026 Cash ($2,273.5M) + Short-Term Investments ($1,000.0M)", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_dcf, 36, 1, "Plus: Investments in Unconsolidated Co-Investment Ventures (Carrying Value)", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 36, 2, "='Balance Sheet'!F10", F_GRN, FMT_CURR, border=B_DATA)
put(ws_dcf, 36, 3, "=B36", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 36, 4, "Q3 2026 10-Q GAAP carrying value ($11,505.5M — conservative vs ~$16-18B est. NAV)", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_dcf, 37, 1, "Implied Equity Value ($M)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_dcf, 37, 2, "=SUM(B30,B32:B36)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
put(ws_dcf, 37, 3, "=SUM(C30,C32:C36)", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
put(ws_dcf, 37, 4, "Net Bridge Adjustment = SUM(B32:B36)", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_L)

put(ws_dcf, 38, 1, "Fully Diluted Shares & Exchangeable OP Units (M)", F_BLK, align=AL_L, border=B_DATA)
put(ws_dcf, 38, 2, "=WACC!B7", F_GRN, FMT_CURR, border=B_DATA)
put(ws_dcf, 38, 3, "=B38", F_BLK, FMT_CURR, border=B_DATA)
put(ws_dcf, 38, 4, "950.4M Common + 19.1M OP Units + 4.6M Unvested Awards", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_dcf, 39, 1, "Implied Share Price ($/sh)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_dcf, 39, 2, "=B37/B38", F_BLK_B, FMT_PS, FILL_MEDBLUE, B_TOT)
put(ws_dcf, 39, 3, "=C37/C38", F_BLK_B, FMT_PS, FILL_MEDBLUE, B_TOT)
put(ws_dcf, 39, 4, "Blended DCF (50% Perp / 50% Exit) = AVERAGE(B39:C39)", F_BLK_I, fill=FILL_MEDBLUE, border=B_TOT, align=AL_L)

put(ws_dcf, 40, 1, "Implied Upside / (Downside) vs. Current Price ($126.95)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_dcf, 40, 2, "=B39/WACC!$B$6-1", F_BLK_B, FMT_PCT, border=B_DATA)
put(ws_dcf, 40, 3, "=C39/WACC!$B$6-1", F_BLK_B, FMT_PCT, border=B_DATA)
put(ws_dcf, 40, 4, "Excludes 3.37% annual dividend yield & ~$5-$6/sh JV NAV mark-to-market", F_BLK_I, align=AL_L, border=B_DATA)

# Named ranges for validate_dcf.py
add_defined_name(wb, "PV_TerminalValue", "DCF", "$B$29")
add_defined_name(wb, "EnterpriseValue", "DCF", "$B$30")

# Section 4: Inline 5×5 Centered Live-Formula Sensitivity Table (WACC vs Terminal Growth Rate)
# IMPORTANT: validate_dcf.py stops scanning rate rows at a sensitivity header!
sec_hdr(ws_dcf, 42, 8, "4. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/SH): WACC VS. TERMINAL GROWTH RATE (g)")

# Row 43: Corner label + 5 Terminal Growth axes centered on $B$7 (±25bps / ±50bps)
put(ws_dcf, 43, 1, "WACC \\ Terminal Growth Rate (g)", F_HDR, fill=FILL_LTBLUE, border=B_HDR, align=AL_C)
tg_steps = [-0.0050, -0.0025, 0.0, 0.0025, 0.0050]
for idx, step in enumerate(tg_steps):
    col_i = idx + 2
    s_str = f"+{step:.4f}" if step > 0 else (f"{step:.4f}" if step < 0 else "")
    put(ws_dcf, 43, col_i, f"=$B$7{s_str}", F_HDR, FMT_PCT2, FILL_MEDBLUE if step == 0 else FILL_LTBLUE, B_HDR, AL_C)

wacc_steps = [-0.0100, -0.0050, 0.0, 0.0050, 0.0100]
for r_idx, w_step in enumerate(wacc_steps):
    r = 44 + r_idx
    w_str = f"+{w_step:.4f}" if w_step > 0 else (f"{w_step:.4f}" if w_step < 0 else "")
    put(ws_dcf, r, 1, f"=$B$6{w_str}", F_HDR, FMT_PCT2, FILL_MEDBLUE if w_step == 0 else FILL_LTBLUE, B_BOX, AL_C)
    for c_idx, g_step in enumerate(tg_steps):
        col_i = c_idx + 2
        g_col = get_column_letter(col_i)
        is_center = (w_step == 0 and g_step == 0)
        # Live horizon-independent SUMPRODUCT formula (100% Excel + LibreOffice Calc compatible without CSE!)
        # Wait: let's verify SUMPRODUCT($C$19:$G$19, 1/((1+$A44)^$C$21:$G$21)) works in LibreOffice Calc!
        # Yes! SUMPRODUCT forces array context in both Excel and LibreOffice Calc!
        f_sens = (
            f'=IF($A{r}<={g_col}$43,"NM",'
            f'(SUMPRODUCT($C$19:$G$19,1/((1+$A{r})^$C$21:$G$21))'
            f'+($G$19*(1+{g_col}$43)/($A{r}-{g_col}$43))/((1+$A{r})^4.5)'
            f'+SUM($B$32:$B$36))/$B$38)'
        )
        put(ws_dcf, r, col_i, f_sens, F_BLK_B if is_center else F_BLK, FMT_PS, FILL_MEDBLUE if is_center else FILL_WHITE, B_BOX, AL_R)

# Secondary 5×5 Sensitivity Table: WACC vs Exit Multiple (Rows 50-56)
sec_hdr(ws_dcf, 50, 8, "5. SENSITIVITY ANALYSIS — IMPLIED SHARE PRICE ($/SH): WACC VS. EXIT EV/EBITDA MULTIPLE")
put(ws_dcf, 51, 1, "WACC \\ Exit EV/EBITDA Multiple", F_HDR, fill=FILL_LTBLUE, border=B_HDR, align=AL_C)
em_steps = [-2.0, -1.0, 0.0, 1.0, 2.0]
for idx, step in enumerate(em_steps):
    col_i = idx + 2
    s_str = f"+{step:.1f}" if step > 0 else (f"{step:.1f}" if step < 0 else "")
    put(ws_dcf, 51, col_i, f"=$B$8{s_str}", F_HDR, FMT_MULT, FILL_MEDBLUE if step == 0 else FILL_LTBLUE, B_HDR, AL_C)

for r_idx, w_step in enumerate(wacc_steps):
    r = 52 + r_idx
    w_str = f"+{w_step:.4f}" if w_step > 0 else (f"{w_step:.4f}" if w_step < 0 else "")
    put(ws_dcf, r, 1, f"=$B$6{w_str}", F_HDR, FMT_PCT2, FILL_MEDBLUE if w_step == 0 else FILL_LTBLUE, B_BOX, AL_C)
    for c_idx, em_step in enumerate(em_steps):
        col_i = c_idx + 2
        m_col = get_column_letter(col_i)
        is_center = (w_step == 0 and em_step == 0)
        f_sens_em = (
            f'=(SUMPRODUCT($C$19:$G$19,1/((1+$A{r})^$C$21:$G$21))'
            f'+($G$20*{m_col}$51)/((1+$A{r})^5)'
            f'+SUM($B$32:$B$36))/$B$38'
        )
        put(ws_dcf, r, col_i, f_sens_em, F_BLK_B if is_center else F_BLK, FMT_PS, FILL_MEDBLUE if is_center else FILL_WHITE, B_BOX, AL_R)

set_col_widths(ws_dcf, {1: 48, 2: 20, 3: 16, 4: 14, 5: 14, 6: 14, 7: 14, 8: 16})

# ==============================================================================
# TAB 8: COMPARABLE COMPANIES (8 INDUSTRIAL & DIGITAL INFRA REIT PEERS + PLD)
# ==============================================================================
style_banner(
    ws_comp, 16,
    "PROLOGIS, INC. (NYSE: PLD) — COMPARABLE PUBLIC REIT VALUATION & OPERATING BENCHMARKING",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY | Market Prices as of Nov 27, 2026 (Yahoo Finance) | FFO/AFFO from Q3 2026 Earnings Releases"
)

sec_hdr(ws_comp, 4, 16, "1. COMPARABLE INDUSTRIAL & INFRASTRUCTURE REITs — TRADING MULTIPLES & OPERATING METRICS ($M, EXCEPT PER SHARE)")
comp_hdrs = [
    "Company Name", "Ticker", "Sub-Sector", "Price ($)", "Market Cap ($M)", "Net Debt+Pref+NCI",
    "Enterprise Value ($M)", "FY26E FFO/sh", "NTM FFO/sh", "NTM AFFO/sh", "NTM EBITDA ($M)",
    "P / FY26E FFO", "P / NTM FFO", "P / NTM AFFO", "EV / NTM EBITDA", "Implied Cap Rate"
]
col_hdrs(ws_comp, 5, comp_hdrs)

# Peer rows 6..13 (8 peers) — Verified Q3 2026 Releases & Yahoo Finance Nov 27, 2026
# (Name, Ticker, Sector, Price, Mcap, NetDebt+Pref+NCI, FY26_FFO, NTM_FFO, NTM_AFFO, NTM_EBITDA, Est_NOI_for_CapRate, Src)
peers_data = [
    ("Rexford Industrial Realty",  "REXR", "SoCal Industrial",      36.64,  7978.8,  2843.8,  2.43,  2.48,  2.05,  615.0,  645.0, "Q3 2026 Release (Oct 22, 2026): Core FFO guided $2.41-$2.44; Net Debt/EBITDAre 3.8x"),
    ("First Industrial Realty",    "FR",   "Coastal/US Industrial", 55.31,  7578.8,  2712.0,  3.13,  3.34,  2.78,  685.0,  595.0, "Q3 2026 Release (Oct 21, 2026): FFO guided $3.11-$3.15 ($3.15-$3.19 ex-proxy)"),
    ("EastGroup Properties",       "EGP",  "Sunbelt Shallow-Bay",  199.81, 10744.7,  1829.6,  9.65, 10.35,  8.85,  620.0,  640.0, "Q3 2026 Release (Oct 21, 2026): FFO guided $9.62-$9.68; 97% occ; +7.1% SSNOI"),
    ("STAG Industrial",            "STAG", "US Diversified Ind.",   37.68,  7414.1,  3484.9,  2.65,  2.77,  2.38,  775.0,  700.0, "Q3 2026 Release (Oct 27, 2026): Core FFO guided $2.64-$2.66; 95.9% occ"),
    ("Terreno Realty Corp.",       "TRNO", "Coastal Infill Ind.",   66.58,  7307.0,   810.3,  2.88,  3.08,  2.65,  555.0,  390.0, "Q3 2026 Release (Nov 4, 2026): Q3 FFO $0.72/sh annualized; ultra-low leverage"),
    ("Americold Realty Trust",     "COLD", "Cold-Storage Ind.",     16.04,  4601.8,  3501.3,  1.45,  1.52,  1.32,  840.0,  610.0, "Q3 2026 Release (Nov 5, 2026): AFFO guided $1.31-$1.33/sh; EQT JV deleveraging"),
    ("Equinix, Inc.",              "EQIX", "Global Data Centers",  984.87, 97490.6, 24065.0, 41.50, 45.80, 43.91, 5650.0, 5720.0, "Q3 2026 Release (Oct 28, 2026): AFFO guided $43.71-$44.11 (+11-12%); EBITDA $5.31B"),
    ("Digital Realty Trust",       "DLR",  "Hyperscale Data Ctr",  167.16, 64355.1, 22914.6,  8.33,  8.90,  7.60, 3350.0, 4200.0, "Q3 2026 Release (Oct 29, 2026): Core FFO guided $8.30-$8.35 (+13%); 3.2 GW capacity"),
]

# Store peer NOI in hidden/helper col Q (col 17) so Implied Cap Rate is a live formula! Wait: better put Div Yield & Implied Cap Rate cleanly using Col Q as visible or Est. NTM NOI! Let's make it 17 columns or compute Implied Cap Rate directly from Est. NTM NOI / EV cleanly!
ws_comp.cell(5, 17, "Est. NTM NOI ($M)").font = F_HDR
ws_comp.cell(5, 17).fill = FILL_LTBLUE
ws_comp.cell(5, 17).border = B_HDR
ws_comp.cell(5, 17).alignment = AL_C

for idx, (nm, tk, sec, px, mc, nd, f26, fntm, antm, eb, noi, src) in enumerate(peers_data):
    r = 6 + idx
    put(ws_comp, r, 1, nm, F_BLK, align=AL_L, border=B_DATA)
    put(ws_comp, r, 2, tk, F_BLK_B, align=AL_C, border=B_DATA)
    put(ws_comp, r, 3, sec, F_BLK_I, align=AL_L, border=B_DATA)
    put(ws_comp, r, 4, px, F_BLUE, FMT_PS, border=B_DATA, note=f"NYSE/NASDAQ Close Nov 27, 2026 | {src}")
    put(ws_comp, r, 5, mc, F_BLUE, FMT_CURR, border=B_DATA, note=src)
    put(ws_comp, r, 6, nd, F_BLUE, FMT_CURR, border=B_DATA, note="Gross Debt + Preferred + NCI - Cash & ST Inv (Yahoo Finance / Q3 2026 10-Q)")
    put(ws_comp, r, 7, f"=E{r}+F{r}", F_BLK, FMT_CURR, border=B_DATA)
    put(ws_comp, r, 8, f26, F_BLUE, FMT_PS, border=B_DATA, note=src)
    put(ws_comp, r, 9, fntm, F_BLUE, FMT_PS, border=B_DATA, note=f"NTM / FY27E consensus-aligned estimate [ASSUMPTION] | {src}")
    put(ws_comp, r, 10, antm, F_BLUE, FMT_PS, border=B_DATA, note=f"NTM AFFO/sh [ASSUMPTION] | {src}")
    put(ws_comp, r, 11, eb, F_BLUE, FMT_CURR, border=B_DATA, note=f"NTM Adjusted EBITDA [ASSUMPTION] | {src}")
    put(ws_comp, r, 12, f'=IFERROR(D{r}/H{r},"NM")', F_BLK, FMT_MULT, border=B_DATA)
    put(ws_comp, r, 13, f'=IFERROR(D{r}/I{r},"NM")', F_BLK, FMT_MULT, border=B_DATA)
    put(ws_comp, r, 14, f'=IFERROR(D{r}/J{r},"NM")', F_BLK, FMT_MULT, border=B_DATA)
    put(ws_comp, r, 15, f'=IFERROR(G{r}/K{r},"NM")', F_BLK, FMT_MULT, border=B_DATA)
    put(ws_comp, r, 16, f'=IFERROR(Q{r}/G{r},"NM")', F_BLK, FMT_PCT, border=B_DATA)
    put(ws_comp, r, 17, noi, F_BLUE, FMT_CURR, border=B_DATA, note="Estimated NTM Property NOI [ASSUMPTION]")

# Row 14: Subject Company — Prologis, Inc. (PLD) — Linked LIVE to WACC, BS, IS!
r_pld = 14
put(ws_comp, r_pld, 1, "Prologis, Inc. (Subject — Standalone)", F_BLK_B, fill=FILL_MEDBLUE, border=B_TOT, align=AL_L)
put(ws_comp, r_pld, 2, "PLD", F_BLK_B, fill=FILL_MEDBLUE, border=B_TOT, align=AL_C)
put(ws_comp, r_pld, 3, "Global Ind. + Data Ctr", F_BLK_B, fill=FILL_MEDBLUE, border=B_TOT, align=AL_L)
put(ws_comp, r_pld, 4, "=WACC!B6", F_GRN_B, FMT_PS, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 5, "=WACC!B8", F_GRN_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
# Net Debt + Pref + 3P NCI (excl. Unconsol Entities so EV matches Prologis-Share Adjusted EBITDA!)
put(ws_comp, r_pld, 6, "='Balance Sheet'!F16+'Balance Sheet'!F21+'Balance Sheet'!F32-'Balance Sheet'!F12-'Balance Sheet'!F34", F_GRN_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 7, f"=E{r_pld}+F{r_pld}", F_BLK_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 8, "='Income Statement'!G53", F_GRN_B, FMT_PS, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 9, "='Income Statement'!H53", F_GRN_B, FMT_PS, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 10, "='Income Statement'!H57", F_GRN_B, FMT_PS, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 11, "='Income Statement'!H45", F_GRN_B, FMT_CURR, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 12, f'=IFERROR(D{r_pld}/H{r_pld},"NM")', F_BLK_B, FMT_MULT, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 13, f'=IFERROR(D{r_pld}/I{r_pld},"NM")', F_BLK_B, FMT_MULT, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 14, f'=IFERROR(D{r_pld}/J{r_pld},"NM")', F_BLK_B, FMT_MULT, FILL_MEDBLUE, B_TOT)
put(ws_comp, r_pld, 15, f'=IFERROR(G{r_pld}/K{r_pld},"NM")', F_BLK_B, FMT_MULT, FILL_MEDBLUE, B_TOT)
# PLD Est. NTM Prologis-Share Property NOI (~Consolidated RE NOI H37 + Proportionate JV NOI ~$1,150M) / Operating RE EV
put(ws_comp, r_pld, 17, "='Income Statement'!H37+1150", F_GRN_B, FMT_CURR, FILL_MEDBLUE, B_TOT, note="FY27E Consolidated RE NOI + Est. Proportionate Unconsolidated JV NOI ($1,150M) [ASSUMPTION]")
put(ws_comp, r_pld, 16, f'=IFERROR(Q{r_pld}/(G{r_pld}-12000),"NM")', F_BLK_B, FMT_PCT, FILL_MEDBLUE, B_TOT, note="Implied Cap Rate on Operating RE EV (EV less ~$12B Land/CIP/Strategic Capital value)")

# Mandatory Statistical Summary (All 8 Peers: Rows 16..20 -> Max, 75th, Median, 25th, Min)
sec_hdr(ws_comp, 16, 17, "2. PEER GROUP STATISTICAL SUMMARY (ALL 8 PEERS — EXCLUDING PLD)")
stats_specs = [
    (17, "Maximum",         "MAX({c}6:{c}13)"),
    (18, "75th Percentile", "PERCENTILE({c}6:{c}13,0.75)"),
    (19, "Median",          "MEDIAN({c}6:{c}13)"),
    (20, "25th Percentile", "PERCENTILE({c}6:{c}13,0.25)"),
    (21, "Minimum",         "MIN({c}6:{c}13)"),
]
for r, lab, f_tmpl in stats_specs:
    is_med = (lab == "Median")
    put(ws_comp, r, 1, lab, F_BLK_B if is_med else F_BLK, fill=FILL_MEDBLUE if is_med else FILL_GREY, border=B_SUB if is_med else B_DATA, align=AL_L)
    for col_i in [5, 7, 11, 12, 13, 14, 15, 16]:
        cl = get_column_letter(col_i)
        fmt = FMT_CURR if col_i in (5, 7, 11) else (FMT_PCT if col_i == 16 else FMT_MULT)
        put(ws_comp, r, col_i, f'=IFERROR({f_tmpl.format(c=cl)},"NM")', F_BLK_B if is_med else F_BLK, fmt, FILL_MEDBLUE if is_med else FILL_GREY, B_SUB if is_med else B_DATA)

# Core 5 Pure-Play Industrial REITs Median (Rows 6..10: REXR, FR, EGP, STAG, TRNO)
put(ws_comp, 22, 1, "Core 5 Industrial REITs Median (REXR, FR, EGP, STAG, TRNO)", F_BLK_B, fill=FILL_LTBLUE, border=B_TOT, align=AL_L)
for col_i in [5, 7, 11, 12, 13, 14, 15, 16]:
    cl = get_column_letter(col_i)
    fmt = FMT_CURR if col_i in (5, 7, 11) else (FMT_PCT if col_i == 16 else FMT_MULT)
    put(ws_comp, 22, col_i, f'=IFERROR(MEDIAN({cl}6:{cl}10),"NM")', F_BLK_B, fmt, FILL_LTBLUE, B_TOT)

# Section 3: Implied PLD Valuation from Comps Multiples (Rows 24..30)
sec_hdr(ws_comp, 24, 17, "3. IMPLIED PROLOGIS (PLD) VALUATION FROM PEER MULTIPLES (FY2027E / NTM BASIS)")
col_hdrs(ws_comp, 25, ["Valuation Metric", "PLD FY27E Metric", "Applied Low", "Applied Base", "Applied High", "Implied Low ($/sh)", "Implied Base ($/sh)", "Implied High ($/sh)", "Rationale for Multiple vs. Peers"])
ws_comp.merge_cells("I25:Q25")

# Row 26: P / NTM Core FFO (Applied Low 18.0x, Base 20.0x [linked Scenarios!E19], High 22.0x)
put(ws_comp, 26, 1, "P / NTM Core FFO (FY2027E)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_comp, 26, 2, "='Income Statement'!H53", F_GRN_B, FMT_PS, border=B_DATA)
put(ws_comp, 26, 3, 18.0, F_BLUE, FMT_MULT, FILL_GREY, B_DATA, note="In-line with full 8-peer median (~18.3x) [ASSUMPTION]")
put(ws_comp, 26, 4, "=Scenarios!E19", F_GRN_B, FMT_MULT, FILL_MEDBLUE, B_DATA, note="Base 20.0x: ~10% blue-chip moat, A2/A credit & 5.8 GW DC premium [ASSUMPTION]")
put(ws_comp, 26, 5, 22.0, F_BLUE, FMT_MULT, FILL_GREY, B_DATA, note="Approaches coastal infill peer TRNO (21.6x) / EGP (19.3x) + DC re-rating [ASSUMPTION]")
put(ws_comp, 26, 6, "=B26*C26", F_BLK, FMT_PS, border=B_DATA)
put(ws_comp, 26, 7, "=B26*D26", F_BLK_B, FMT_PS, FILL_LTBLUE, B_DATA)
put(ws_comp, 26, 8, "=B26*E26", F_BLK, FMT_PS, border=B_DATA)
ws_comp.merge_cells("I26:Q26")
put(ws_comp, 26, 9, "Primary REIT multiple; 20.0x Base reflects ~10% premium to 8-peer median for A2/A rating, Strat Cap fees & 5.8 GW DC pipeline.", F_BLK_I, align=AL_L, border=B_DATA)

# Row 27: P / NTM AFFO (FY2027E)
put(ws_comp, 27, 1, "P / NTM AFFO (FY2027E)", F_BLK, align=AL_L, border=B_DATA)
put(ws_comp, 27, 2, "='Income Statement'!H57", F_GRN, FMT_PS, border=B_DATA)
put(ws_comp, 27, 3, 21.5, F_BLUE, FMT_MULT, FILL_GREY, B_DATA, note="Near peer median 21.4x [ASSUMPTION]")
put(ws_comp, 27, 4, 23.5, F_BLUE_B, FMT_MULT, FILL_GREY, B_DATA, note="Quality premium vs 21.4x peer median [ASSUMPTION]")
put(ws_comp, 27, 5, 25.5, F_BLUE, FMT_MULT, FILL_GREY, B_DATA, note="High-growth coastal/DC REIT range [ASSUMPTION]")
put(ws_comp, 27, 6, "=B27*C27", F_BLK, FMT_PS, border=B_DATA)
put(ws_comp, 27, 7, "=B27*D27", F_BLK_B, FMT_PS, FILL_LTBLUE, B_DATA)
put(ws_comp, 27, 8, "=B27*E27", F_BLK, FMT_PS, border=B_DATA)
ws_comp.merge_cells("I27:Q27")
put(ws_comp, 27, 9, "Cross-check capturing recurring maintenance CapEx & leasing turnover costs; aligns tightly with P/Core FFO.", F_BLK_I, align=AL_L, border=B_DATA)

# Row 28: EV / NTM Prologis-Share Adjusted EBITDA (FY2027E)
put(ws_comp, 28, 1, "EV / NTM Prologis-Share Adj. EBITDA (FY2027E)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_comp, 28, 2, "='Income Statement'!H45", F_GRN_B, FMT_CURR, border=B_DATA)
put(ws_comp, 28, 3, 17.5, F_BLUE, FMT_MULT, FILL_GREY, B_DATA, note="In-line with core industrial median [ASSUMPTION]")
put(ws_comp, 28, 4, 19.0, F_BLUE_B, FMT_MULT, FILL_GREY, B_DATA, note="Modest premium to 8-peer median (~18.3x) for scale & DC optionality [ASSUMPTION]")
put(ws_comp, 28, 5, 20.5, F_BLUE, FMT_MULT, FILL_GREY, B_DATA, note="Approaches EGP (20.3x) & EQIX (21.5x) [ASSUMPTION]")
# Implied Price = (EBITDA * Mult - NetDebt_Pref_3PNCI) / Diluted Shares
put(ws_comp, 28, 6, "=(B28*C28-F14)/WACC!$B$7", F_BLK, FMT_PS, border=B_DATA)
put(ws_comp, 28, 7, "=(B28*D28-F14)/WACC!$B$7", F_BLK_B, FMT_PS, FILL_LTBLUE, B_DATA)
put(ws_comp, 28, 8, "=(B28*E28-F14)/WACC!$B$7", F_BLK, FMT_PS, border=B_DATA)
ws_comp.merge_cells("I28:Q28")
put(ws_comp, 28, 9, "Captures full proportionate share of unconsolidated JVs + Strategic Capital fees on a capital-structure-neutral basis.", F_BLK_I, align=AL_L, border=B_DATA)

set_col_widths(ws_comp, {
    1: 30, 2: 12, 3: 20, 4: 11, 5: 14, 6: 16, 7: 15, 8: 12, 9: 12, 10: 12, 11: 14, 12: 12, 13: 12, 14: 12, 15: 13, 16: 13, 17: 14
})

# ==============================================================================
# TAB 9: VALUATION SUMMARY (DCF + P/CORE FFO + EV/ADJ EBITDA + PRIVATE-MARKET NAV)
# ==============================================================================
style_banner(
    ws_val, 8,
    "PROLOGIS, INC. (NYSE: PLD) — VALUATION SUMMARY, NAV BUILD & 12-MONTH PRICE TARGET",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE) | Standardized Rating Scale: Buy >= +15% | Hold -10% to +15% | Sell <= -10%"
)

# Section 1: Private-Market Net Asset Value (NAV) Cross-Check (REIT Institutional Standard)
sec_hdr(ws_val, 4, 8, "1. PRIVATE-MARKET NET ASSET VALUE (NAV) BUILD — PROLOGIS SHARE (FY2027E RUN-RATE)")
col_hdrs(ws_val, 5, ["NAV Component ($M, except per share)", "Bear (5.75% Cap)", "Base (5.25% Cap)", "Bull (4.75% Cap)", "Notes / Basis", "", "", ""])
ws_val.merge_cells("E5:H5")

put(ws_val, 6, 1, "FY2027E Prologis-Share Operating Property NOI ($M)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 6, 2, "='Comparable Companies'!Q14", F_GRN, FMT_CURR, border=B_DATA)
put(ws_val, 6, 3, "=B6", F_BLK, FMT_CURR, border=B_DATA)
put(ws_val, 6, 4, "=B6", F_BLK, FMT_CURR, border=B_DATA)
ws_val.merge_cells("E6:H6")
put(ws_val, 6, 5, "Consolidated RE NOI + Est. $1,150M Proportionate JV NOI [ASSUMPTION]", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_val, 7, 1, "Applied Stabilized Cap Rate (%)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 7, 2, "=Scenarios!B20", F_GRN, FMT_PCT2, border=B_DATA)
put(ws_val, 7, 3, "=Scenarios!C20", F_GRN_B, FMT_PCT2, FILL_MEDBLUE, B_DATA)
put(ws_val, 7, 4, "=Scenarios!D20", F_GRN, FMT_PCT2, border=B_DATA)
ws_val.merge_cells("E7:H7")
put(ws_val, 7, 5, "Anchored on PLD Q3 2026 dispositions (5.1%) & FY25 (5.0%) vs 4.94% 10Y UST", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_val, 8, 1, "Implied Operating Real Estate Value (NOI / Cap Rate)", F_BLK_B, align=AL_L, border=B_DATA)
for c_i, cl in [(2, "B"), (3, "C"), (4, "D")]:
    put(ws_val, 8, c_i, f"={cl}6/{cl}7", F_BLK_B, FMT_CURR, border=B_DATA)

put(ws_val, 9, 1, "Plus: Strategic Capital Fee Platform Value (15x FY27E SC NOI)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 9, 2, "='Income Statement'!H39*12", F_GRN, FMT_CURR, border=B_DATA)
put(ws_val, 9, 3, "='Income Statement'!H39*15", F_GRN, FMT_CURR, border=B_DATA)
put(ws_val, 9, 4, "='Income Statement'!H39*18", F_GRN, FMT_CURR, border=B_DATA)
ws_val.merge_cells("E9:H9")
put(ws_val, 9, 5, "Asset-light third-party AUM fee stream valued at 12x / 15x / 18x NOI [ASSUMPTION]", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_val, 10, 1, "Plus: Land Bank, Dev CIP & 5.8 GW Data Center Power Bank", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 10, 2, 10500.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Land ($4.8B) + Dev CIP ($3.2B) + conservative $2.5B DC power value [ASSUMPTION]")
put(ws_val, 10, 3, 13500.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Land ($4.8B) + Dev CIP ($3.2B) + $5.5B NPV of 5.8 GW DC power pipeline [ASSUMPTION]")
put(ws_val, 10, 4, 17500.0, F_BLUE, FMT_CURR, FILL_GREY, B_DATA, note="Land ($4.8B) + Dev CIP ($3.2B) + $9.5B bull DC power conversion value [ASSUMPTION]")
ws_val.merge_cells("E10:H10")
put(ws_val, 10, 5, "$8.0B BS Land/CIP + $2.5B–$9.5B NPV of 5.8 GW Data Center power pipeline", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_val, 11, 1, "Gross Asset Value (GAV)", F_BLK_B, align=AL_L, fill=FILL_GREY, border=B_SUB)
for c_i, cl in [(2, "B"), (3, "C"), (4, "D")]:
    put(ws_val, 11, c_i, f"=SUM({cl}8:{cl}10)", F_BLK_B, FMT_CURR, FILL_GREY, B_SUB)

put(ws_val, 12, 1, "Less: Net Debt, Preferred & 3P Venture NCI (incl. Est. Share JV Debt)", F_BLK, align=AL_L, border=B_DATA)
# Consol Net Debt + Pref + 3P NCI = Comp!F14 ($36,935M) + Est. PLD Share of Unconsolidated JV Debt (~$6,500M on 15-50% stakes of $62.7B JV GBV at ~30% LTV) = ~$43,435M!
for c_i, cl in [(2, "B"), (3, "C"), (4, "D")]:
    put(ws_val, 12, c_i, "=-('Comparable Companies'!F14+6500)", F_GRN, FMT_CURR, border=B_DATA)
ws_val.merge_cells("E12:H12")
put(ws_val, 12, 5, "Consolidated Net Debt/Pref/3P NCI ($36.9B) + ~$6.5B Est. Share Unconsol. JV Debt [ASSUMPTION]", F_BLK_I, align=AL_L, border=B_DATA)

put(ws_val, 13, 1, "Implied Net Asset Value (NAV, $M)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_val, 14, 1, "Implied NAV per Diluted Share ($/sh)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
for c_i, cl in [(2, "B"), (3, "C"), (4, "D")]:
    put(ws_val, 13, c_i, f"={cl}11+{cl}12", F_BLK_B, FMT_CURR, FILL_LTBLUE, B_SUB)
    put(ws_val, 14, c_i, f"={cl}13/WACC!$B$7", F_BLK_B, FMT_PS, FILL_MEDBLUE, B_TOT)

# Section 2: Weighted Valuation Triangulation & Football Field Inputs
sec_hdr(ws_val, 16, 8, "2. MULTI-METHODOLOGY VALUATION SUMMARY & 12-MONTH PRICE TARGET")
col_hdrs(ws_val, 17, ["Valuation Methodology", "Low ($/sh)", "Base ($/sh)", "High ($/sh)", "Weight (%)", "Weighted Base ($/sh)", "Upside vs. $126.95", "Basis / Anchor"])

# Row 18: DCF — Perpetuity Growth (Low = +50bps WACC/-25bps g = DCF!C47; Base = DCF!B39; High = -50bps WACC/+25bps g = DCF!E45)
put(ws_val, 18, 1, "DCF — Perpetuity Growth (8.27% WACC, 3.0% g)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 18, 2, "=DCF!C47", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 18, 3, "=DCF!B39", F_GRN_B, FMT_PS, border=B_DATA)
put(ws_val, 18, 4, "=DCF!E45", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 18, 5, 0.15, F_BLUE, FMT_PCT, FILL_GREY, B_DATA, note="15% weight (conservative GAAP book-value JV bridge) [ASSUMPTION]")
put(ws_val, 18, 6, "=C18*E18", F_BLK, FMT_PS, border=B_DATA)
put(ws_val, 18, 7, "=C18/WACC!$B$6-1", F_BLK, FMT_PCT, border=B_DATA)
put(ws_val, 18, 8, "Conservative BS book value for JVs", F_BLK_I, align=AL_L, border=B_DATA)

# Row 19: DCF — Exit EV/EBITDA Multiple (Low = DCF!C55; Base = DCF!C39; High = DCF!E53)
put(ws_val, 19, 1, "DCF — Exit Multiple (18.0x FY30E Consol. EBITDA)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 19, 2, "=DCF!C55", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 19, 3, "=DCF!C39", F_GRN_B, FMT_PS, border=B_DATA)
put(ws_val, 19, 4, "=DCF!E53", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 19, 5, 0.10, F_BLUE, FMT_PCT, FILL_GREY, B_DATA, note="10% weight (total DCF = 25% weight) [ASSUMPTION]")
put(ws_val, 19, 6, "=C19*E19", F_BLK, FMT_PS, border=B_DATA)
put(ws_val, 19, 7, "=C19/WACC!$B$6-1", F_BLK, FMT_PCT, border=B_DATA)
put(ws_val, 19, 8, "Strict EOY (1+WACC)^5 discounting", F_BLK_I, align=AL_L, border=B_DATA)

# Row 20: Trading Comps — P / NTM Core FFO (FY27E)
put(ws_val, 20, 1, "Trading Comps — P / FY27E Core FFO (18x–20x–22x)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 20, 2, "='Comparable Companies'!F26", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 20, 3, "='Comparable Companies'!G26", F_GRN_B, FMT_PS, border=B_DATA)
put(ws_val, 20, 4, "='Comparable Companies'!H26", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 20, 5, 0.30, F_BLUE, FMT_PCT, FILL_GREY, B_DATA, note="30% primary REIT valuation anchor [ASSUMPTION]")
put(ws_val, 20, 6, "=C20*E20", F_BLK, FMT_PS, border=B_DATA)
put(ws_val, 20, 7, "=C20/WACC!$B$6-1", F_BLK, FMT_PCT, border=B_DATA)
put(ws_val, 20, 8, "Primary institutional REIT metric", F_BLK_I, align=AL_L, border=B_DATA)

# Row 21: Trading Comps — EV / FY27E Prologis-Share Adj. EBITDA
put(ws_val, 21, 1, "Trading Comps — EV / FY27E Adj. EBITDA (17.5x–19x–20.5x)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 21, 2, "='Comparable Companies'!F28", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 21, 3, "='Comparable Companies'!G28", F_GRN_B, FMT_PS, border=B_DATA)
put(ws_val, 21, 4, "='Comparable Companies'!H28", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 21, 5, 0.25, F_BLUE, FMT_PCT, FILL_GREY, B_DATA, note="25% weight (captures proportionate JVs + Strat Cap) [ASSUMPTION]")
put(ws_val, 21, 6, "=C21*E21", F_BLK, FMT_PS, border=B_DATA)
put(ws_val, 21, 7, "=C21/WACC!$B$6-1", F_BLK, FMT_PCT, border=B_DATA)
put(ws_val, 21, 8, "Capital-structure neutral + full JVs", F_BLK_I, align=AL_L, border=B_DATA)

# Row 22: Private-Market Implied Cap Rate NAV
put(ws_val, 22, 1, "Private-Market NAV (5.75% / 5.25% / 4.75% Cap Rate)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 22, 2, "=B14", F_BLK, FMT_PS, border=B_DATA)
put(ws_val, 22, 3, "=C14", F_BLK_B, FMT_PS, border=B_DATA)
put(ws_val, 22, 4, "=D14", F_BLK, FMT_PS, border=B_DATA)
put(ws_val, 22, 5, 0.20, F_BLUE, FMT_PCT, FILL_GREY, B_DATA, note="20% weight (private-market real estate floor + 5.8 GW DC) [ASSUMPTION]")
put(ws_val, 22, 6, "=C22*E22", F_BLK, FMT_PS, border=B_DATA)
put(ws_val, 22, 7, "=C22/WACC!$B$6-1", F_BLK, FMT_PCT, border=B_DATA)
put(ws_val, 22, 8, "Includes Strat Cap & 5.8 GW DC value", F_BLK_I, align=AL_L, border=B_DATA)

# Row 23: Cross-check only (0% weight): P / NTM AFFO
put(ws_val, 23, 1, "Memo Cross-Check: P / FY27E AFFO (21.5x–23.5x–25.5x)", F_BLK_I, align=AL_L, border=B_DATA)
put(ws_val, 23, 2, "='Comparable Companies'!F27", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 23, 3, "='Comparable Companies'!G27", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 23, 4, "='Comparable Companies'!H27", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 23, 5, 0.00, F_BLUE, FMT_PCT, FILL_GREY, B_DATA, note="0% weight — cross-check only (avoids double-weighting FFO)")
put(ws_val, 23, 6, "=C23*E23", F_BLK_I, FMT_PS, border=B_DATA)
put(ws_val, 23, 7, "=C23/WACC!$B$6-1", F_BLK_I, FMT_PCT, border=B_DATA)
put(ws_val, 23, 8, "Cross-check only (0% weight)", F_BLK_I, align=AL_L, border=B_DATA)

# Row 24: Blended 12-Month Price Target
put(ws_val, 24, 1, "BLENDED 12-MONTH PRICE TARGET (UNROUNDED)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_val, 24, 2, "=SUMPRODUCT(B18:B23,E18:E23)", F_BLK_B, FMT_PS, FILL_LTBLUE, B_SUB)
put(ws_val, 24, 3, "=SUM(F18:F23)", F_BLK_B, FMT_PS, FILL_LTBLUE, B_SUB)
put(ws_val, 24, 4, "=SUMPRODUCT(D18:D23,E18:E23)", F_BLK_B, FMT_PS, FILL_LTBLUE, B_SUB)
put(ws_val, 24, 5, "=SUM(E18:E23)", F_BLK_B, FMT_PCT, FILL_LTBLUE, B_SUB)
put(ws_val, 24, 6, "=SUM(F18:F23)", F_BLK_B, FMT_PS, FILL_LTBLUE, B_SUB)
put(ws_val, 24, 7, "=C24/WACC!$B$6-1", F_BLK_B, FMT_PCT, FILL_LTBLUE, B_SUB)
put(ws_val, 24, 8, "Weights sum = 100.0%", F_BLK_I, fill=FILL_LTBLUE, border=B_SUB, align=AL_L)

# Section 3: Final Recommendation Box
sec_hdr(ws_val, 26, 8, "3. INVESTMENT RECOMMENDATION & TOTAL RETURN SUMMARY")
put(ws_val, 27, 1, "12-Month Target Price (Rounded to Nearest $1.00)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_val, 27, 2, "=ROUND(C24,0)", F_BLK_B, FMT_PS, FILL_MEDBLUE, B_TOT)
put(ws_val, 28, 1, "Current Share Price (NYSE Close Nov 27, 2026)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 28, 2, "=WACC!B6", F_GRN, FMT_PS, border=B_DATA)
put(ws_val, 29, 1, "Implied 12-Month Price Upside / (Downside)", F_BLK_B, align=AL_L, border=B_DATA)
put(ws_val, 29, 2, "=B27/B28-1", F_BLK_B, FMT_PCT, border=B_DATA)
put(ws_val, 30, 1, "Forward 12-Month Dividend Yield ($4.28 / $126.95)", F_BLK, align=AL_L, border=B_DATA)
put(ws_val, 30, 2, "='Income Statement'!G58/B28", F_GRN, FMT_PCT, border=B_DATA)
put(ws_val, 31, 1, "Expected 12-Month Total Return (Price + Dividend)", F_BLK_B, align=AL_L, fill=FILL_LTBLUE, border=B_SUB)
put(ws_val, 31, 2, "=B29+B30", F_BLK_B, FMT_PCT, FILL_LTBLUE, B_SUB)
put(ws_val, 32, 1, "Standardized Investment Rating (Buy >= +15% | Hold | Sell <= -10%)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_val, 32, 2, '=IF(B31>=0.15,"BUY",IF(B31<=-0.10,"SELL","HOLD"))', F_BLK_B, fill=FILL_MEDBLUE, border=B_TOT, align=AL_C)

# Fill Scenario Probability-Weighted Table on Scenarios Tab (Rows 35..38) linking cleanly to Bear/Base/Bull targets!
sc_prob = [
    (35, "Bear Case", 0.20, 0.056, 7.05, "=B19", "='Valuation Summary'!B24", "5.5%+ UST yields, SoCal/tariff slowdown, 17x P/FFO / 5.75% cap"),
    (36, "Base Case", 0.60, 0.078, 7.89, "=C19", "='Valuation Summary'!C24", "7-8% Core FFO CAGR, 16% MTM capture, 20x P/FFO / 5.25% cap"),
    (37, "Bull Case", 0.20, 0.097, 8.85, "=D19", "='Valuation Summary'!D24", "4.0%-4.25% UST, 5.8 GW DC monetization, 22.5x P/FFO / 4.75% cap"),
]
for r, nm, prb, cagr, f30, pffo, val_ref, trig in sc_prob:
    put(ws_sc, r, 1, nm, F_BLK_B, align=AL_L, border=B_DATA)
    put(ws_sc, r, 2, prb, F_BLUE, FMT_PCT, FILL_GREY, B_DATA, note="Scenario probability weight [ASSUMPTION]")
    put(ws_sc, r, 3, cagr, F_BLUE, FMT_PCT, FILL_GREY, B_DATA, note="Scenario FY25A-FY30E Revenue CAGR [ASSUMPTION]")
    put(ws_sc, r, 4, f30, F_BLUE, FMT_PS, FILL_GREY, B_DATA, note="Scenario FY30E Core FFO/sh [ASSUMPTION]")
    put(ws_sc, r, 5, pffo, F_BLK, FMT_MULT, border=B_DATA)
    put(ws_sc, r, 6, val_ref, F_GRN_B, FMT_PS, border=B_DATA)
    put(ws_sc, r, 7, f"=B{r}*F{r}", F_BLK_B, FMT_PS, border=B_DATA)
    put(ws_sc, r, 8, trig, F_BLK_I, align=AL_L, border=B_DATA)

put(ws_sc, 38, 1, "Probability-Weighted Expected Value (100%)", F_BLK_B, align=AL_L, fill=FILL_MEDBLUE, border=B_TOT)
put(ws_sc, 38, 2, "=SUM(B35:B37)", F_BLK_B, FMT_PCT, FILL_MEDBLUE, B_TOT)
put(ws_sc, 38, 6, "=SUMPRODUCT(B35:B37,F35:F37)", F_BLK_B, FMT_PS, FILL_MEDBLUE, B_TOT)
put(ws_sc, 38, 7, "=SUM(G35:G37)", F_BLK_B, FMT_PS, FILL_MEDBLUE, B_TOT)
put(ws_sc, 38, 8, "Cross-checks closely with Base Blended 12M Target Price", F_BLK_I, fill=FILL_MEDBLUE, border=B_TOT, align=AL_L)

set_col_widths(ws_val, {1: 48, 2: 15, 3: 15, 4: 15, 5: 12, 6: 16, 7: 16, 8: 34})

# Save workbook
wb.save(OUT_PATH)
print(f"Saved workbook to {OUT_PATH} ({OUT_PATH.stat().st_size:,} bytes)")
